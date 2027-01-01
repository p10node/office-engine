/**
 * The shapes and pictures of a document, read as a slide's are and laid out as pages (#780 #781 #782 #783). Text is set
 * in a test font whose characters are all one em wide and whose lines are one em high (12 pt: 16 px).
 */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import type { SlideEl } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'
import { at, documentXml, EMU_CM as CM, geom, group, inline, ln, pic, picture, redBlue, shape, solid, txbx, wsp } from './shapes-fixtures'
import { docxBodyHtml, docxToMarkdown, docxToText, pictureData } from '../src/react/file/text'
import { groupPictures } from '../src/core/docx/shapes'
import { paraSpec } from '../src/core/docx/spec'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'

async function open(body: string, parts: DocxParts = {}) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, ...parts }))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return { pkg, input: await readDocx(doc) }
}

/** the objects of the body's paragraphs, in order */
async function objects(body: string, parts: DocxParts = {}) {
  const { input } = await open(body, parts)
  return input.blocks.flatMap((b: Block) => (b.t === 'p' ? b.runs : [])).filter((r): r is Extract<Inline, { t: 'img' | 'box' | 'shape' }> => r.t === 'img' || r.t === 'box' || r.t === 'shape')
}

async function layout(body: string, parts: DocxParts = {}) {
  const { pkg, input } = await open(body, parts)
  return docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (n) => (pkg.has(n) ? new Uint8Array(await (await pkg.blob(n)).arrayBuffer()) : null) })
}

/** the items of a page, groups looked into, each with what its groups do to it */
function flat(items: DrawItem[], m: Matrix = [1, 0, 0, 1, 0, 0], clipped = false): { it: Exclude<DrawItem, { t: 'group' }>; m: Matrix; clipped: boolean }[] {
  return items.flatMap((it) => {
    if (it.t !== 'group') return [{ it, m, clipped }]
    const [a, b, c, d, e, f] = it.transform ?? [1, 0, 0, 1, 0, 0]
    const n: Matrix = [m[0] * a + m[2] * b, m[1] * a + m[3] * b, m[0] * c + m[2] * d, m[1] * c + m[3] * d, m[0] * e + m[2] * f + m[4], m[1] * e + m[3] * f + m[5]]
    return flat(it.items, n, clipped || !!it.clip)
  })
}

const texts = (items: DrawItem[]) => flat(items).flatMap((x) => (x.it.t === 'text' ? [{ ...x, text: x.it.text, y: x.m[1] * x.it.x + x.m[3] * x.it.y + x.m[5] }] : []))
/** what is drawn on the page as paths; the first one is the page's own paper */
const paths = (items: DrawItem[]) => flat(items).flatMap((x) => (x.it.t === 'path' ? [x.it] : [])).slice(1)
const els = (x: Inline): SlideEl[] => ((x.t === 'shape' ? x.diagram : x.t === 'box' ? x.drawing : undefined)?.els ?? [])
const p = (run: string) => `<w:p>${run}</w:p>`
const rect = geom('rect') + solid('FFFFCC') + ln('000000')
const seven = txbx(...[1, 2, 3, 4, 5, 6, 7].map((i) => `l${i}`))

describe('text boxes (#780)', () => {
  test('vert270: the text runs from bottom to top', async () => {
    const run = shape(2 * CM, 4 * CM, rect, txbx('turned'), '<wps:bodyPr vert="vert270"/>')
    const [box] = await objects(p(run))
    expect(box.t === 'box' && box.frames![0].vert).toBe('vert270')
    const [page] = await layout(p(run))
    const [t] = texts(page.items)
    // the reading direction points up the page
    expect([t.m[0], t.m[1]].map(Math.round)).toEqual([0, -1])
  })

  test('vert: from top to bottom; a box of upright text is not turned', async () => {
    const [page] = await layout(p(shape(2 * CM, 4 * CM, rect, txbx('down'), '<wps:bodyPr vert="vert"/>')) + p(shape(4 * CM, 2 * CM, rect, txbx('flat'))))
    const [down, flatText] = texts(page.items)
    expect([down.m[0], down.m[1]].map(Math.round)).toEqual([0, 1])
    expect([flatText.m[0], flatText.m[1]]).toEqual([1, 0])
  })

  for (const [name, bodyPr] of [['noAutofit', '<wps:bodyPr><a:noAutofit/></wps:bodyPr>'], ['no autofit said', '<wps:bodyPr/>']])
    test(`${name}: the box keeps its height, its text is cut and what follows does not move`, async () => {
      const body = p(shape(4 * CM, 1.5 * CM, rect, seven, bodyPr)) + para('after')
      const [page] = await layout(body)
      const [short] = await layout(p(shape(4 * CM, 1.5 * CM, rect, txbx('l1'), bodyPr)) + para('after'))
      const after = (items: DrawItem[]) => texts(items).find((t) => t.text === 'after')!.y
      expect(after(page.items)).toBe(after(short.items))
      expect(texts(page.items).find((t) => t.text === 'l7')!.clipped).toBe(true)
      // text that fits is not cut
      expect(texts(short.items)[0].clipped).toBe(false)
    })

  test('spAutoFit: the box and its outline grow with the text', async () => {
    const [page] = await layout(p(shape(4 * CM, 1.5 * CM, rect, seven, '<wps:bodyPr><a:spAutoFit/></wps:bodyPr>')) + para('after'))
    // seven lines of 16 px and the insets
    const [filled] = paths(page.items)
    expect(Math.max(...filled.d.map((s) => ('y' in s ? s.y : 0)))).toBeCloseTo(7 * 16 + 9.6)
    expect(texts(page.items).find((t) => t.text === 'l7')!.clipped).toBe(false)
  })

  test('anchored at the middle and at the bottom', async () => {
    const box = (anchor: string) => p(shape(4 * CM, 3 * CM, rect, txbx('x'), `<wps:bodyPr anchor="${anchor}"/>`))
    const y = async (a: string) => texts((await layout(box(a)))[0].items)[0].y
    const room = 3 * (96 / 2.54) - 9.6 - 16
    expect((await y('ctr')) - (await y('t'))).toBeCloseTo(room / 2, 1)
    expect((await y('b')) - (await y('t'))).toBeCloseTo(room, 1)
  })
})

describe('fills of text boxes (#320)', () => {
  test('a theme color, a gradient and a picture', async () => {
    const boxed = (fill: string) => p(shape(4 * CM, 2 * CM, geom('rect') + fill, txbx('x')))
    const [theme] = await objects(boxed('<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'))
    expect(els(theme)[0]).toMatchObject({ fill: { t: 'solid' } })
    const [grad] = await objects(boxed('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'))
    expect(els(grad)[0]).toMatchObject({ fill: { t: 'grad' } })
    const [pictured] = await objects(boxed('<a:blipFill><a:blip r:embed="rImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'), await redBlue())
    expect(els(pictured)[0]).toMatchObject({ fill: { t: 'img' } })
  })
})

describe('lines (#781)', () => {
  test('an arrow keeps its head, a dashed line its dashes', async () => {
    const line = (inner: string) => p(shape(8 * CM, 0, geom('straightConnector1') + ln('FF0000', inner)))
    const [head] = await layout(line('<a:tailEnd type="triangle"/>'))
    expect(paths(head.items).filter((x) => x.fill)).toHaveLength(1)
    const [dashed] = await layout(line('<a:prstDash val="dash"/>'))
    expect(paths(dashed.items)[0].stroke?.dash?.length).toBeGreaterThan(1)
    const [plain] = await layout(line(''))
    expect(paths(plain.items)).toHaveLength(1)
    expect(paths(plain.items)[0].stroke?.dash).toBeUndefined()
  })
})

describe('VML shapes (#782)', () => {
  const vml = (s: string) => p(`<w:r><w:pict>${s}</w:pict></w:r>`)
  const first = async (s: string) => (await objects(vml(s)))[0]

  test('a rectangle with text has its fill and outline', async () => {
    const box = await first('<v:rect style="width:200pt;height:40pt" fillcolor="#ffff00" strokecolor="#0000ff" strokeweight="2pt"><v:textbox><w:txbxContent>' + para('Text in a box') + '</w:txbxContent></v:textbox></v:rect>')
    expect(els(box)[0]).toMatchObject({ geom: 'rect', fill: { t: 'solid', c: '#ffff00' }, stroke: { c: '#0000ff' } })
    expect((els(box)[0] as { stroke: { w: number } }).stroke.w).toBeCloseTo((2 * 96) / 72)
    expect(box.t === 'box' && box.frames![0].grow).toBeUndefined()
  })

  test('ovals, rounded rectangles and lines take their room and are drawn', async () => {
    const oval = await first('<v:oval style="width:100pt;height:40pt" fillcolor="#00b050" strokecolor="#ff0000"/>')
    expect(oval).toMatchObject({ w: 100, h: 40 })
    expect(els(oval)[0]).toMatchObject({ geom: 'ellipse', fill: { c: '#00b050' }, stroke: { c: '#ff0000' } })
    expect(els(await first('<v:roundrect style="width:100pt;height:40pt" fillcolor="#c0504d [3205]" arcsize="10923f"/>'))[0]).toMatchObject({ geom: 'roundRect', fill: { c: '#c0504d' } })
    const line = await first('<v:line from="0,0" to="200pt,0" strokecolor="red" strokeweight="2pt" style="position:absolute"/>')
    expect(line).toMatchObject({ w: 200, h: 0, fl: { wrap: 'none', hRel: 'column', vRel: 'paragraph' } })
    const [page] = await layout(vml('<v:line from="0,0" to="200pt,0" strokecolor="red" style="position:absolute"/>'))
    expect(paths(page.items)[0].stroke?.paint).toEqual({ t: 'color', color: { r: 255, g: 0, b: 0, a: 1 } })
  })

  test('dashes, arrow heads, a mirrored line, unfilled and unstroked shapes', async () => {
    const line = els(await first('<v:line from="100pt,20pt" to="0,0"><v:stroke dashstyle="dash" endarrow="block" startarrow="open" endarrowwidth="wide"/></v:line>'))[0]
    expect(line).toMatchObject({ box: { flipH: true, flipV: true }, stroke: { tail: 'triangle', head: 'arrow', tailW: 'lg' } })
    expect((line as { stroke: { dash?: string } }).stroke.dash).toBeTruthy()
    expect(await first('<v:rect style="width:10pt;height:10pt" filled="f" stroked="f"/>')).toMatchObject({ t: 'shape', w: 10, h: 10 })
  })

  test('a shape of a type: its preset, and what its v:shapetype says of its paint', async () => {
    expect(els(await first('<v:shape type="#_x0000_t13" style="width:100pt;height:40pt"/>'))[0]).toMatchObject({ geom: 'rightArrow' })
    const typed = els(await first('<v:shapetype id="t" o:spt="3" filled="f"/><v:shape type="#t" style="width:10pt;height:10pt"/>'))[0]
    expect(typed).toMatchObject({ geom: 'ellipse' })
    expect((typed as { fill?: { t: string } }).fill?.t).toBe('none')
  })

  test('a group: its shapes at their places, each text on its own', async () => {
    const rectAt = (left: number, text: string) => `<v:rect style="position:absolute;left:${left};top:0;width:1500;height:1000"><v:textbox><w:txbxContent>${para(text)}</w:txbxContent></v:textbox></v:rect>`
    const box = await first(`<v:group style="width:200pt;height:50pt" coordsize="4000,1000">${rectAt(0, 'left')}${rectAt(2500, 'right')}</v:group>`)
    expect(box.t).toBe('box')
    const got = els(box).map((e) => [Math.round(e.box.x), Math.round(e.box.w)])
    expect(got).toEqual([[0, 100], [167, 100]])
    expect(box.t === 'box' && box.frames!.map((f) => f.n)).toEqual([1, 1])
  })

  test('vertical text, insets and the anchor of a VML text box', async () => {
    const box = await first('<v:rect style="width:40pt;height:100pt;v-text-anchor:middle"><v:textbox inset="0,1pt" style="layout-flow:vertical;mso-layout-flow-alt:bottom-to-top"><w:txbxContent>' + para('up') + '</w:txbxContent></v:textbox></v:rect>')
    expect(box.t === 'box' && box.frames![0]).toMatchObject({ vert: 'vert270', anchor: 'ctr', ins: [0, expect.closeTo(96 / 72, 3), 9.6, 4.8] })
  })

  test('a horizontal rule takes its share of the line', async () => {
    const rule = '<v:rect style="width:0;height:1.5pt" o:hr="t" o:hrpct="500" fillcolor="#a0a0a0" stroked="f"/>'
    expect(await first(rule)).toMatchObject({ t: 'shape', rule: { share: 0.5, color: '#a0a0a0' } })
    const [page] = await layout(vml(rule))
    const xs = paths(page.items)[0].d.flatMap((s) => ('x' in s ? [s.x] : []))
    expect(Math.max(...xs) - Math.min(...xs)).toBeCloseTo(624 / 2)
  })

  test('colors are hex digits or nothing; numbers are bounded', async () => {
    const bad = els(await first('<v:rect style="width:99999999999pt;height:10pt" fillcolor="url(http://x/)" strokecolor="red;}" strokeweight="1e99pt"/>'))[0]
    expect(bad).toMatchObject({ fill: { c: '#ffffff' }, stroke: { c: '#000000' } })
    expect((await first('<v:rect style="width:99999999999pt;height:10pt"/>') as { w: number }).w).toBe(100000)
    expect(JSON.stringify(bad)).not.toContain('url')
  })

  test('groups deeper or larger than any real one are not drawn, and cost no more than reading them', async () => {
    const nest = (n: number) => `${'<v:group style="width:10pt;height:10pt">'.repeat(n)}<v:rect style="width:10;height:10"/>${'</v:group>'.repeat(n)}`
    expect(els(await first(nest(3)))).toHaveLength(1)
    expect(els(await first(nest(200)))).toHaveLength(0)
    const many = `<v:group style="width:10pt;height:10pt">${'<v:rect style="width:1;height:1"/>'.repeat(5000)}</v:group>`
    expect(els(await first(many)).length).toBeLessThanOrEqual(2000)
  })
})

describe('pictures (#783)', () => {
  const look = async (spPr: string | undefined, blip?: string) => {
    const [x] = await objects(p(picture(spPr, blip)), await redBlue())
    return x.t === 'img' ? x.look : undefined
  }

  test('outline, crop shape, grayscale and washout are read', async () => {
    expect((await look(geom('rect') + ln('00B050', '', 57150)))?.stroke).toEqual({ c: '#00b050', w: 6 })
    expect((await look(geom('ellipse')))?.geom).toBe('ellipse')
    expect((await look(undefined, '<a:grayscl/>'))?.fx).toEqual({ gray: true })
    expect((await look(undefined, '<a:lum bright="70000" contrast="-70000"/>'))?.fx).toEqual({ lum: { bright: 0.7, contrast: -0.7 } })
    // a picture that has none of them is drawn as it was
    expect(await look(geom('rect') + '<a:ln><a:noFill/></a:ln>')).toBeUndefined()
  })

  test('the PDF cuts the picture to its shape and draws the line round it', async () => {
    const [page] = await layout(p(picture(geom('ellipse') + ln('00B050', '', 57150))), await redBlue())
    const image = flat(page.items).find((x) => x.it.t === 'image')!
    expect(image.clipped).toBe(true)
    if (image.it.t !== 'image') throw new Error('no picture')
    const [line] = paths(page.items)
    // (6 px outside of the ellipse everywhere, as PowerPoint has it, and 1 px over the edge of the picture)
    expect(line.stroke?.width).toBe(7)
    const at = line.d.flatMap((s) => (s.k === 'Z' ? [] : [[s.x, s.y]]))
    const [xs, ys] = [at.map((q) => q[0]), at.map((q) => q[1])]
    const [w, h] = [Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys)]
    expect([w, h].map(Math.round)).toEqual([image.it.w + 5, image.it.h + 5].map(Math.round))
    expect(at.length).toBeGreaterThan(40)
  })

  test('a group of pictures is each of them at its place, not the first over all', async () => {
    const two = pic(3 * CM, 2 * CM) + pic(3 * CM, 2 * CM).replace(at(0, 0, 3 * CM, 2 * CM), at(4 * CM, 0, 3 * CM, 2 * CM))
    const [x] = await objects(p(group(8 * CM, 2 * CM, two)), await redBlue())
    // the run is its first picture's, as it was; the group is what is drawn of it
    expect(x.t === 'img' && x.group!.drawing.els.map((e) => [e.t, Math.round(e.box.x)])).toEqual([['pic', 0], ['pic', 151]])
  })

  test('a group of a picture and a text box keeps both', async () => {
    const children = pic(3 * CM, 2 * CM) + wsp(at(4 * CM, 0, 4 * CM, 2 * CM) + rect, txbx('caption'))
    const [x] = await objects(p(group(8 * CM, 2 * CM, children)), await redBlue())
    expect(x.t).toBe('box')
    expect(els(x).map((e) => e.t)).toEqual(['pic', 'shape'])
    expect(x.t === 'box' && (x.blocks[0] as Paragraph).runs[0]).toMatchObject({ text: 'caption' })
  })
})

describe('hostile drawings', () => {
  test('groups deeper or larger than any real one are not read', async () => {
    let nest = wsp(at(0, 0, CM, CM) + rect)
    for (let i = 0; i < 100; i++) nest = `<wpg:grpSp><wpg:grpSpPr/>${nest}</wpg:grpSp>`
    const [deep] = await objects(p(group(CM, CM, nest)))
    expect(els(deep)).toHaveLength(0)
    const [wide] = await objects(p(group(CM, CM, wsp(at(0, 0, CM, CM) + rect).repeat(3000))))
    expect(els(wide).length).toBeLessThanOrEqual(2000)
  })
})

const WPC = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas'
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
const canvas = (children: string) => inline(3 * CM, 2 * CM, WPC, `<wpc:wpc xmlns:wpc="${WPC}">${children}</wpc:wpc>`)
const named = (run: string, descr = 'A seal') => run.replace('name="D"/>', `name="D" descr="${descr}"/>`)
const vmlRun = (s: string) => p(`<w:r><w:pict>${s}</w:pict></w:r>`)
const DATA = '<v:imagedata r:id="rImg"/>'
const vmlPic = `<v:shape style="width:100pt;height:60pt" alt="A seal">${DATA}</v:shape>`

describe('what was shown and could be edited stays so', () => {
  test('a group or a canvas of one picture is that picture, as before', async () => {
    const parts = await redBlue()
    const cases = [named(group(3 * CM, 2 * CM, pic(3 * CM, 2 * CM))), named(canvas(pic(3 * CM, 2 * CM)))].map(p)
    cases.push(vmlRun(`<v:group style="width:100pt;height:60pt" coordsize="1000,600"><v:shape style="width:1000;height:600" alt="A seal">${DATA}</v:shape></v:group>`))
    for (const body of cases) {
      const [x, more] = await objects(body, parts)
      expect(more).toBeUndefined()
      expect(x).toMatchObject({ t: 'img', target: 'word/media/rb.png' })
      expect(x.t === 'img' && [x.group, x.beside, x.rid]).toEqual([undefined, undefined, 'rImg'])
    }
    const [x] = await objects(cases[0], parts)
    expect(x).toMatchObject({ alt: 'A seal' })
  })

  test('the alternative texts of a group and of its pictures go into what is downloaded', async () => {
    const two = pic(3 * CM, 2 * CM).replace('<pic:blipFill>', '<pic:nvPicPr><pic:cNvPr id="2" name="a" descr="left one"/></pic:nvPicPr><pic:blipFill>') +
      wsp(at(4 * CM, 0, 3 * CM, 2 * CM) + geom('ellipse') + '<a:blipFill><a:blip r:embed="rImg"/></a:blipFill>').replace('<wps:spPr>', '<wps:cNvPr id="3" name="b" descr="right one"/><wps:spPr>')
    const { input } = await open(p(named(group(8 * CM, 2 * CM, two), 'both of them')), await redBlue())
    const images = new Map([['word/media/rb.png', 'data:image/png;base64,AA==']])
    const html = docxBodyHtml(input.blocks, images)
    expect([...html.matchAll(/alt="([^"]*)"/g)].map((m) => m[1])).toEqual(['both of them', 'right one'])
    expect(docxToMarkdown(input.blocks, images)).toContain('![right one]')
    // and a group beside a text: its pictures are in the downloads too
    const captioned = await open(p(group(8 * CM, 2 * CM, two + wsp(at(0, 0, CM, CM) + rect, txbx('caption')))), await redBlue())
    const runs = captioned.input.blocks.flatMap((b) => (b.t === 'p' ? groupPictures(b.runs) : []))
    expect(runs.flatMap((r) => (r.t === 'img' ? [r.alt] : []))).toEqual(['left one', 'right one'])
  })

  test('a chart in a canvas or a group is drawn in its frame', async () => {
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
    const chart = `<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numLit><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`
    const parts: DocxParts = { files: { 'word/charts/chart1.xml': chart }, rels: '<Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>', types: '<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' }
    const frame = `<wpg:graphicFrame xmlns:wpg="${WPG}"><wpg:xfrm><a:off x="0" y="0"/><a:ext cx="${2 * CM}" cy="${CM}"/></wpg:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rChart"/></a:graphicData></a:graphic></wpg:graphicFrame>`
    for (const run of [canvas(frame), group(3 * CM, 2 * CM, frame)]) {
      const [x] = await objects(p(run), parts)
      expect(els(x).map((e) => [e.t, Math.round(e.box.w)])).toEqual([['chart', 76]])
      expect(paths((await layout(p(run), parts))[0].items).length).toBeGreaterThan(0)
    }
    // one that says no frame of its own is the drawing's chart, as before
    const [bare] = await objects(p(canvas(frame.replace(/<wpg:xfrm>.*<\/wpg:xfrm>/, ''))), parts)
    expect(bare).toMatchObject({ t: 'shape', label: 'Chart' })
  })

  test('every element of a w:pict counts: a picture beside a shape is shown with it', async () => {
    const [x] = await objects(vmlRun('<v:rect style="width:10pt;height:10pt" fillcolor="red"/>' + vmlPic), await redBlue())
    expect(x).toMatchObject({ t: 'img', alt: 'A seal', w: 100, h: 60 })
    expect(x.t === 'img' && x.beside!.before!.els.map((e) => e.t)).toEqual(['shape'])
    const [page] = await layout(vmlRun('<v:rect style="width:10pt;height:10pt" fillcolor="red"/>' + vmlPic), await redBlue())
    expect(flat(page.items).filter((i) => i.it.t === 'image')).toHaveLength(1)
    expect(paths(page.items).length).toBeGreaterThan(0)
    // two shapes of no picture are both drawn
    const [two] = await objects(vmlRun('<v:rect style="width:10pt;height:10pt"/><v:oval style="width:20pt;height:10pt"/>'))
    expect(two).toMatchObject({ w: 30, h: 10 })
    expect(els(two).map((e) => [(e as { geom: string }).geom, Math.round(e.box.x)])).toEqual([['rect', 0], ['ellipse', 13]])
  })

  test('a VML text box of no width keeps its text', async () => {
    const body = vmlRun('<v:rect style="height:40pt;mso-width-percent:500"><v:textbox><w:txbxContent>' + para('percent') + '</w:txbxContent></v:textbox></v:rect>')
    const [box] = await objects(body)
    expect(box.t === 'box' && box.frames![0].grow).toBe(true)
    const [page] = await layout(body)
    expect(texts(page.items).map((t) => t.text)).toEqual(['percent'])
  })

  test('a VML fill that is a picture is that picture, not a white box', async () => {
    const [x] = await objects(vmlRun('<v:rect style="width:60pt;height:40pt"><v:fill r:id="rImg" type="frame"/></v:rect>'), await redBlue())
    expect(els(x)[0]).toMatchObject({ fill: { t: 'img', target: 'word/media/rb.png' } })
  })

  test('the groups of a document hold 20,000 shapes and no more; their texts are still shown', async () => {
    const many = p(group(CM, CM, wsp(at(0, 0, CM, CM) + rect).repeat(1900)))
    const drawings = await objects(many.repeat(12) + p(group(CM, CM, wsp(at(0, 0, CM, CM) + rect, txbx('still here')).repeat(1900))))
    expect(drawings.map((x) => els(x).length).reduce((n, k) => n + k, 0)).toBe(19_000)
    const last = drawings[drawings.length - 1]
    expect(last.t === 'box' && last.blocks.length).toBe(1900)
  })
})

/** a document open for editing, and the picture its first paragraph has */
async function editing(body: string) {
  const blob = await bareDocx(body, { rPrDefault: RPR, ...(await redBlue()) })
  const client = await DocumentClient.open(blob, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const para = st.blocks[0] as Paragraph
  const img = para.runs.find((r): r is Extract<Inline, { t: 'img' }> => r.t === 'img')!
  /** write the picture changed by `set`, and give the saved document.xml */
  const write = async (set: Partial<Extract<Inline, { t: 'img' }>>) => {
    const runs = para.runs.map((r): Inline => (r === img ? { ...img, ...set } : r))
    await client.call('docx.edit', { anchor: para.pid!, list: [paraSpec([{ ...para, runs, edited: true }])] })
    return documentXml(await client.call('save'))
  }
  return { client, st, img, write, was: await documentXml(blob) }
}

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const described = (xml: string, name: string) => xml.replace('<pic:blipFill>', `<pic:nvPicPr><pic:cNvPr id="2" name="${name}" descr="${name}"/></pic:nvPicPr><pic:blipFill>`)
const members = described(pic(3 * CM, 2 * CM, undefined, '', '<a:srcRect r="1000"/>'), 'first') + described(pic(3 * CM, 2 * CM, undefined, '', '<a:srcRect r="2000"/>'), 'second') +
  wsp(at(0, 0, CM, CM) + geom('ellipse') + solid('00FF00'))
const sizes = (xml: string, tag: string) => [...xml.matchAll(new RegExp(`<${tag} cx="(\\d+)" cy="(\\d+)"`, 'g'))].map((m) => `${m[1]}x${m[2]}`)
const own = `${6 * CM}x${2 * CM}`
const member = `${3 * CM}x${2 * CM}`

describe('a group, a canvas and a VML group take only what the file can hold', () => {
  test('a size of a group is the size of the group: its members keep theirs', async () => {
    const e = await editing(p(group(6 * CM, 2 * CM, members)))
    expect(e.img.held).toBe('group')
    const xml = await e.write({ w: 200, h: 100, resized: true })
    const now = `${200 * 12700}x${100 * 12700}`
    expect(sizes(xml, 'wp:extent')).toEqual([now])
    // the group's own xfrm, then each member's
    expect(sizes(xml, 'a:ext')).toEqual([now, member, member, `${CM}x${CM}`])
    expect(sizes(xml, 'a:chExt')).toEqual([own])
  })

  test('an alternative text of a group is the drawing\'s: its members keep theirs', async () => {
    const e = await editing(p(group(6 * CM, 2 * CM, members)))
    const xml = await e.write({ alt: 'all of it', altSet: true })
    expect([...xml.matchAll(/descr="([^"]*)"/g)].map((m) => m[1])).toEqual(['all of it', 'first', 'second'])
  })

  test('a new picture for a group changes the first only, and its cut only', async () => {
    const e = await editing(p(group(6 * CM, 2 * CM, members)))
    const added = await e.client.call('docx.image', PNG.slice().buffer, 'png')
    const xml = await e.write({ target: added.path, rid: added.rid, repl: true })
    expect([...xml.matchAll(/<a:blip r:embed="([^"]+)"/g)].map((m) => m[1])).toEqual([added.rid, 'rImg'])
    expect(xml.match(/<a:srcRect r="\d+"\/>/g)).toEqual(['<a:srcRect r="2000"/>'])
  })

  test('a canvas of several shapes keeps its size and its members their names', async () => {
    const e = await editing(p(canvas(members)))
    expect(e.img.held).toBe('canvas')
    const xml = await e.write({ w: 200, h: 100, resized: true, alt: 'all of it', altSet: true })
    expect(sizes(xml, 'wp:extent')).toEqual(sizes(e.was, 'wp:extent'))
    expect(sizes(xml, 'a:ext')).toEqual(sizes(e.was, 'a:ext'))
    expect([...xml.matchAll(/descr="([^"]*)"/g)].map((m) => m[1])).toEqual(['all of it', 'first', 'second'])
  })

  test('the commands that cannot be written do nothing and say why', async () => {
    const vmlGroup = `<w:r><w:pict><v:group style="width:200pt;height:100pt" coordsize="4000,2000"><v:shape style="width:2000;height:2000">${DATA}</v:shape><v:oval style="left:2000;width:2000;height:2000"/></v:group></w:pict></w:r>`
    for (const [run, held, refused] of [
      [group(6 * CM, 2 * CM, members), 'group', ['replace']],
      [canvas(members), 'canvas', ['size', 'replace']],
      [vmlGroup, 'vmlGroup', ['size', 'alt', 'replace']],
    ] as const) {
      const e = await editing(p(run))
      expect(e.img.held).toBe(held)
      const editor = new DocxEditor(e.client, e.st, () => {})
      const said: string[] = []
      editor.onRefused = (why) => said.push(why)
      for (const what of ['size', 'alt', 'replace'] as const) expect(editor.refused(e.img, what)).toBe((refused as readonly string[]).includes(what))
      expect(said).toEqual(refused.map(() => held))
      const a = { pa: '0', o: 0 }
      editor.input.lastSel = { a, f: { pa: '0', o: 1 } }
      const shown = () => (e.st.blocks[0] as Paragraph).runs.find((r) => r.t === 'img') as Extract<Inline, { t: 'img' }>
      if ((refused as readonly string[]).includes('size')) editor.setImageSize(20, 20)
      if ((refused as readonly string[]).includes('alt')) editor.setAltText('lost')
      await editor.replaceImage(new Blob([PNG.slice()], { type: 'image/png' }))
      expect([shown().w, shown().alt, shown().target]).toEqual([e.img.w, e.img.alt, e.img.target])
    }
  })
})

describe('a hidden object is drawn nowhere and stays in the file (ECMA-376 docPr/@hidden)', () => {
  const hide = (run: string) => run.replace('name="D"/>', 'name="D" hidden="1"/>')
  const cases = () => [
    p(hide(shape(CM, CM, rect))),
    p(hide(shape(4 * CM, 2 * CM, rect, txbx('secret')))),
    p(hide(picture())),
    p(hide(group(6 * CM, 2 * CM, pic(3 * CM, 2 * CM) + wsp(at(0, 0, CM, CM) + rect, txbx('secret'))))),
    vmlRun('<v:rect style="width:60pt;height:40pt;visibility:hidden" fillcolor="red"><v:textbox><w:txbxContent>' + para('secret') + '</w:txbxContent></v:textbox></v:rect>'),
    vmlRun(`<v:shape style="width:100pt;height:60pt;visibility:hidden" alt="secret">${DATA}</v:shape>`),
    p(group(6 * CM, 2 * CM, wsp(at(0, 0, CM, CM) + rect, txbx('secret')).replace('<wps:spPr>', '<wps:cNvPr id="4" name="b" hidden="1"/><wps:spPr>'))),
  ]

  test('on the pages of the PDF and in what is downloaded', async () => {
    const parts = await redBlue()
    for (const body of cases()) {
      const [page] = await layout(body, parts)
      expect(texts(page.items)).toEqual([])
      expect(paths(page.items)).toEqual([])
      expect(flat(page.items).filter((i) => i.it.t === 'image')).toEqual([])
      const { input } = await open(body, parts)
      let asked = 0
      const images = await pictureData(input.blocks, async () => (asked++, new Blob([PNG.slice()], { type: 'image/png' })))
      const out = docxBodyHtml(input.blocks, images) + docxToMarkdown(input.blocks, images) + docxToText(input.blocks)
      expect(out).not.toContain('secret')
      expect(out).not.toContain('<img')
      expect(out).not.toContain('![')
      expect(asked).toBe(0)
    }
  })

  test('its paragraph saved anew has it still', async () => {
    const blob = await bareDocx(`<w:p>${hide(picture())}<w:r><w:t>a</w:t></w:r></w:p>`, await redBlue())
    const client = await DocumentClient.open(blob, { worker: false })
    const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    const done = new Promise<void>((r) => client.on('docx:done', () => r()))
    void client.call('docx.start')
    await done
    const x = st.blocks[0] as Paragraph
    const runs = x.runs.map((r): Inline => (r.t === 'text' ? { ...r, text: 'b' } : r))
    await client.call('docx.edit', { anchor: x.pid!, list: [paraSpec([{ ...x, runs, edited: true }])] })
    const drawing = /<w:drawing>.*<\/w:drawing>/
    expect((await documentXml(await client.call('save'))).match(drawing)![0]).toBe((await documentXml(blob)).match(drawing)![0])
  })
})

describe('in a table cell, and cuts that are junk', () => {
  const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
  const table = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(inner)}${cell(para('n'))}</w:tr></w:tbl>`
  const side = (run: string, wrap: string) =>
    run.replace('<wp:inline>', '<wp:anchor behindDoc="0" simplePos="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>').replace('<wp:docPr', `${wrap}<wp:docPr`).replace('</wp:inline>', '</wp:anchor>')

  test('a shape wider than its cell is cut at its edge in the PDF, as on screen: not over the next one', async () => {
    const wide = shape(12 * CM, CM, rect)
    for (const run of [wide, side(wide, '<wp:wrapSquare wrapText="bothSides"/>')]) {
      const [page] = await layout(table(p(run)))
      const clips: number[] = []
      const walk = (items: DrawItem[]) => items.forEach((it) => it.t === 'group' && (it.clip && clips.push(Math.max(...it.clip.flatMap((s) => ('x' in s ? [s.x] : [])))), walk(it.items)))
      walk(page.items)
      // the cell's content ends 100 pt less its padding from the text margin (96 px); 6 px of a line may reach past
      expect(Math.min(...clips)).toBeLessThanOrEqual(96 + (100 * 4) / 3 + 6)
    }
    const [free] = await layout(table(p(side(wide, '<wp:wrapNone/>'))))
    expect(flat(free.items).some((i) => i.clipped)).toBe(false)
  })

  test('a cut that leaves nothing of a picture is no cut', async () => {
    const parts = await redBlue()
    for (const crop of ['<a:srcRect r="100000"/>', '<a:srcRect l="60000" r="60000"/>', '<a:srcRect t="1e999" b="9999999"/>']) {
      const [x] = await objects(p(picture(undefined, '', crop)), parts)
      expect(x.t === 'img' && x.crop).toBeFalsy()
    }
    const [vml] = await objects(vmlRun('<v:shape style="width:60pt;height:40pt"><v:imagedata r:id="rImg" cropleft="1e999" cropright="9999999f"/></v:shape>'), parts)
    expect(vml.t === 'img' && vml.crop).toBeFalsy()
    const [kept] = await objects(p(picture(undefined, '', '<a:srcRect r="50000"/>')), parts)
    expect(kept.t === 'img' && kept.crop).toEqual([0, 0, 0.5, 0])
  })
})

test('a group with a shadow casts one for all it holds', async () => {
  const shadow = `<a:effectLst><a:outerShdw dist="95250" dir="0"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>`
  const fx = (g: string) => g.replace('</a:xfrm></wpg:grpSpPr>', `</a:xfrm>${shadow}</wpg:grpSpPr>`)
  const two = group(4 * CM, 2 * CM, wsp(at(0, 0, 2 * CM, 2 * CM) + geom('rect') + solid('00FF00')) + wsp(at(CM, 0, 3 * CM, 2 * CM) + geom('rect') + solid('0000FF')))
  const [drawn] = await objects(`<w:p>${fx(two)}</w:p>`)
  expect(drawn.t === 'shape' && drawn.diagram!.els.map((e) => e.grpFx?.[0].shadow?.dx)).toEqual([10, 10])
  const reds = async (body: string) => JSON.stringify((await layout(`<w:p>${body}</w:p>`, await redBlue()))[0].items).split('"r":255,"g":0,"b":0').length - 1
  expect([await reds(two), await reds(fx(two))]).toEqual([0, 2])
})

test('the shadow of a flipped shape is mirrored with it, unless it is not to turn with the shape', async () => {
  const cast = (more: string) => `<a:effectLst><a:outerShdw dist="95250" dir="0"${more}><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>`
  const box = (fx: string) => group(4 * CM, 2 * CM, wsp(at(0, 0, 2 * CM, 2 * CM) + geom('rect') + solid('00FF00') + fx)).replace(/<a:xfrm>/, '<a:xfrm flipH="1">')
  const inner = (fx: string) => fx.replace(/outerShdw/g, 'innerShdw')
  const dx = async (fx: string) => {
    const [drawn] = await objects(`<w:p>${box(fx)}</w:p>`)
    const [el] = drawn.t === 'shape' ? (drawn.diagram?.els ?? []) : []
    return el?.t === 'shape' && [el.box.flipH, (el.shadow ?? el.effects?.inner)?.dx]
  }
  expect([await dx(cast('')), await dx(cast(' rotWithShape="0"')), await dx(inner(cast('')))]).toEqual([[true, -10], [true, 10], [true, -10]])
})
