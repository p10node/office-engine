/** What a slide's file says of lines, shadows, fills and colors, as the screen and a PDF draw it */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import { shapeParts } from '../src/core/pptx/geometry'
import { readSavedChart } from '../src/core/xlsx/chart'
import { renderChart } from '../src/core/xlsx/chart-svg'
import { parseXml, type XEl } from '../src/core/xml'
import { symbolShown } from '../src/core/symbol'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { shadowMatrix } from '../src/core/pptx/shadow'
import { dashArray, withEnds } from '../src/core/pptx/lines'
import type { SlideEl, SlideModel, Stroke } from '../src/core/pptx/types'
import type { DrawItem, Seg } from '../src/core/draw/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

const EMU = 9525
const xfrm = (x: number, y: number, w: number, h: number, attrs = '') => `<a:xfrm${attrs}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`
const solid = (c: string, mods = '') => `<a:solidFill><a:srgbClr val="${c}">${mods}</a:srgbClr></a:solidFill>`
const sp = (id: number, spPr: string, more = '', attrs = '') => `<p:sp${attrs}><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr>${more}</p:sp>`
const prst = (name: string, av = '') => `<a:prstGeom prst="${name}"><a:avLst>${av}</a:avLst></a:prstGeom>`
const ln = (w: number, inner: string, attrs = '') => `<a:ln w="${w * EMU}"${attrs}>${solid('1F4E79')}${inner}</a:ln>`

/** the sample with `tree` for the shapes of its first slide, and `bg` for its background */
function deck(tree: string, bg = '', more: Record<string, Uint8Array> = {}, rels = '') {
  const z = { ...SAMPLE, ...more }
  let xml = strFromU8(z['ppt/slides/slide1.xml'])
  xml = xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>'))
  if (bg) xml = xml.replace('<p:spTree>', `${bg}<p:spTree>`)
  z['ppt/slides/slide1.xml'] = strToU8(xml)
  if (rels) z['ppt/slides/_rels/slide1.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', `${rels}</Relationships>`))
  return new Blob([zipSync(z) as BlobPart])
}

async function slide(tree: string, bg = '', more: Record<string, Uint8Array> = {}, rels = ''): Promise<SlideModel> {
  const engine = new Engine(() => {})
  await engine.open(deck(tree, bg, more, rels), { name: 'a.pptx' })
  return (await engine.call('pptx.slide', [0])) as SlideModel
}

const shapes = (m: SlideModel) => m.els.filter((e): e is Extract<SlideEl, { t: 'shape' }> => e.t === 'shape')
const html = (m: SlideModel) => renderToStaticMarkup(<SlideView model={m} client={{} as DocumentClient} scale={1} live={false} />)

/** the items of the PDF's page, groups opened */
async function pdfItems(m: SlideModel) {
  const page = await slidePage(m, { fonts: new FontBook([]), part: async () => null })
  const out: DrawItem[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      out.push(it)
      if (it.t === 'group') walk(it.items)
    }
  }
  walk(page.items)
  return out
}
const stroked = async (m: SlideModel) => (await pdfItems(m)).flatMap((i) => (i.t === 'path' && i.stroke ? [i.stroke] : []))

describe('lines', () => {
  const line = (inner: string, attrs = '') => sp(2, xfrm(100, 100, 300, 0) + prst('line') + ln(8, inner, attrs))

  test('custom dashes, caps and corners of a line are read (#1388)', async () => {
    const m = await slide(
      line('<a:custDash><a:ds d="800000" sp="300000"/><a:ds d="100000" sp="300000"/></a:custDash>') +
        line('<a:prstDash val="sysDot"/>', ' cap="rnd"') +
        sp(3, xfrm(100, 200, 90, 80) + prst('triangle') + ln(8, '<a:miter lim="800000"/>')) +
        sp(4, xfrm(200, 200, 90, 80) + prst('triangle') + ln(8, '<a:bevel/>', ' cap="sq"')) +
        sp(5, xfrm(300, 200, 90, 80) + prst('triangle') + ln(8, '<a:round/>')),
    )
    expect(shapes(m).map((s) => [s.stroke!.dash, s.stroke!.cap, s.stroke!.join, s.stroke!.miter])).toEqual([
      ['64 24 8 24', undefined, undefined, undefined],
      ['8 8', 'round', undefined, undefined],
      [undefined, undefined, 'miter', 8],
      [undefined, 'square', 'bevel', undefined],
      [undefined, undefined, undefined, undefined],
    ])
    const pdf = await stroked(m)
    expect(pdf.map((s) => [s.dash, s.cap, s.join, s.miter])).toEqual([
      [[64, 24, 8, 24], 'butt', 'round', undefined],
      // (the caps are in PowerPoint's dashes: a dot as long as the line is wide is one round cap on each side of nothing)
      [[0.01, 16], 'round', 'round', undefined],
      [undefined, 'butt', 'miter', 8],
      [undefined, 'square', 'bevel', undefined],
      [undefined, 'butt', 'round', undefined],
    ])
    const out = html(m)
    for (const want of ['stroke-dasharray="64 24 8 24"', 'stroke-dasharray="0.01 16" stroke-linecap="round"', 'stroke-linejoin="miter" stroke-miterlimit="8"', 'stroke-linecap="square" stroke-linejoin="bevel"']) expect(out).toContain(want)
  })

  test('the dashes of the standard: a dot is one width on, three off', async () => {
    const m = await slide(line('<a:prstDash val="dot"/>') + line('<a:prstDash val="dash"/>', ' cap="rnd"') + line('<a:prstDash val="solid"/>'))
    expect(shapes(m).map((s) => dashArray(s.stroke!))).toEqual([[8, 24], [24, 32], undefined])
  })

  test('a style and a table border give their dashes too, in a PDF as well (#1394)', async () => {
    const side = (tag: string, dash: string) => `<a:${tag} w="${2 * EMU}">${solid('000000')}<a:prstDash val="${dash}"/></a:${tag}>`
    const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${40 * EMU}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${200 * EMU}"/></a:tblGrid><a:tr h="${40 * EMU}"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr>${side('lnL', 'dash')}${side('lnR', 'dash')}${side('lnT', 'sysDot')}${side('lnB', 'sysDot')}</a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    const m = await slide(table)
    expect((await stroked(m)).map((s) => s.dash)).toEqual([[2, 2], [2, 2], [8, 6], [8, 6]])
  })

  const ends = (d: Seg[]) => d.flatMap((s) => (s.k === 'Z' ? [] : [[+s.x.toFixed(2), +s.y.toFixed(2)]]))
  const heads: Partial<Stroke> = { head: 'triangle', tail: 'triangle' }

  test('a thick line stops short under its heads: straight, bent and curved, both ends (#1392)', () => {
    const s = { c: '#000000', w: 10, ...heads } as Stroke
    // (a triangle of the middle size is 3 widths long: the line stops at nine tenths of that)
    expect(ends(withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'L', x: 200, y: 0 }], s).line)).toEqual([[27, 0], [173, 0]])
    // a bent connector whose last piece is shorter than the head: it goes, and the line runs on to the corner
    const bent = withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'L', x: 100, y: 0 }, { k: 'L', x: 100, y: 100 }, { k: 'L', x: 110, y: 100 }], s)
    expect(ends(bent.line).at(-1)).toEqual([100, 100])
    // a curve: stopped on itself, 27 from its tip
    const curve = withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'C', x1: 100, y1: 0, x2: 100, y2: 100, x: 200, y: 100 }], s)
    const [a, b] = ends(curve.line)
    expect(Math.hypot(a[0], a[1])).toBeCloseTo(27, 1)
    expect(Math.hypot(b[0] - 200, b[1] - 100)).toBeCloseTo(27, 1)
    expect(curve.heads).toHaveLength(2)
    // a curve whose control point is on its end still has a head
    expect(withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'C', x1: 50, y1: 0, x2: 200, y2: 0, x: 200, y: 0 }], s).heads).toHaveLength(2)
    // no further than half of the line; an oval or a diamond is centred on the end, the line runs to it
    expect(ends(withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'L', x: 20, y: 0 }], { ...s, head: undefined }).line)).toEqual([[0, 0], [10, 0]])
    expect(ends(withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'L', x: 200, y: 0 }], { c: '#000000', w: 10, head: 'oval', tail: 'diamond' }).line)).toEqual([[0, 0], [200, 0]])
    // a round cap reaches half a width further: the line stops sooner, not past the head's base
    expect(ends(withEnds([{ k: 'M', x: 0, y: 0 }, { k: 'L', x: 200, y: 0 }], { ...s, head: undefined, cap: 'round' }).line)).toEqual([[0, 0], [170, 0]])
  })

  test('the screen draws the shortened line and its ends as the PDF does, a see-through one as a whole', async () => {
    const arrow = `<a:ln w="${10 * EMU}">${solid('000000', '<a:alpha val="50000"/>')}<a:headEnd type="oval"/><a:tailEnd type="stealth" w="lg" len="lg"/></a:ln>`
    const m = await slide(sp(2, xfrm(100, 100, 300, 0) + prst('line') + arrow))
    const out = html(m)
    expect(out).not.toContain('<marker')
    expect(out).toContain('<g opacity="0.5">')
    // (5 widths long, the line stops at 0.55 of that)
    expect(out).toContain('d="M0 0 L272.5 0"')
    const group = (await pdfItems(m)).find((i): i is Extract<DrawItem, { t: 'group' }> => i.t === 'group' && i.opacity === 0.5)!
    expect(group.items).toHaveLength(3)
    expect(ends((group.items[0] as Extract<DrawItem, { t: 'path' }>).d)).toEqual([[0, 0], [272.5, 0]])
  })
})

describe('shadows', () => {
  const slant = (attrs: string) => `<a:effectLst><a:outerShdw ${attrs}>${'<a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr>'}</a:outerShdw></a:effectLst>`
  const rect = (id: number, attrs: string, more = '', xf = '') => sp(id, xfrm(100, 200, 200, 100, xf) + prst('rect') + solid('4472C4') + slant(attrs), more)

  test('a slanted shadow is the shape scaled and slanted about the point it names (#1389)', async () => {
    const [el] = shapes(await slide(rect(2, 'sy="23000" kx="-1200000" algn="bl"')))
    expect(el.shadow).toMatchObject({ sy: 0.23, kx: -20, algn: 'bl', dx: 0, dy: 0 })
    const m = shadowMatrix(el.shadow!, el.box)
    const at = (x: number, y: number) => [+(m[0] * x + m[2] * y + m[4]).toFixed(1), +(m[1] * x + m[3] * y + m[5]).toFixed(1)]
    // the bottom left corner stays; the top leans right by the height times tan 20°, and comes down to 23 %
    expect(at(0, 100)).toEqual([0, 100])
    expect(at(0, 0)).toEqual([36.4, 77])
    const path = (await pdfItems({ index: 0, w: 960, h: 540, els: [el] })).find((i): i is Extract<DrawItem, { t: 'path' }> => i.t === 'path' && i.fill?.t === 'color' && i.fill.color.b === 0 && !i.stroke)!
    expect(path.d.flatMap((p) => (p.k === 'Z' ? [] : [[+p.x.toFixed(1), +p.y.toFixed(1)]]))).toEqual([[36.4, 77], [236.4, 77], [200, 100], [0, 100]])
    expect(html({ index: 0, w: 960, h: 540, els: [el] })).toContain('transform:matrix(1,0,-0.364,0.23,36.397,77)')
  })

  test('one that does not turn with its shape is laid out as the slide is', async () => {
    const [el] = shapes(await slide(rect(2, 'sx="50000" algn="l" rotWithShape="0"', '', ' rot="5400000"')))
    expect(el.shadow).toMatchObject({ sx: 0.5, still: true })
    const m = shadowMatrix(el.shadow!, el.box)
    // turned a quarter, the slide's width is the shape's height: half of that from the left side of the box around it,
    // which is the foot of the shape
    expect(m.map((v) => +v.toFixed(2) + 0)).toEqual([1, 0, 0, 0.5, 0, 50])
  })

  test('a shape with no fill casts the shadow of its text, once in what a PDF gives to copy', async () => {
    const text = '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" sz="4000"/><a:t>cast</a:t></a:r></a:p></p:txBody>'
    const m = await slide(sp(2, xfrm(100, 100, 300, 100) + prst('rect') + slant('dist="190500" sx="110000" sy="110000" algn="tl"'), text))
    const texts = (await pdfItems(m)).flatMap((i) => (i.t === 'text' ? [i] : []))
    expect(texts.map((t) => [t.text, !!t.echo, t.fill.r])).toEqual([['cast', true, 0], ['cast', false, texts[1].fill.r]])
    const out = html(m)
    expect(out.match(/>cast</g)).toHaveLength(2)
    // (the copy is no run that a link, a search or a copy goes by)
    expect(out.match(/data-r="0"/g)).toHaveLength(1)
  })
})

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAD0lEQVR4nGP4z8AAQv8ZAA/0A/3dlTCXAAAAAElFTkSuQmCC'), (c) => c.charCodeAt(0))
const IMAGE = '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/>'

describe('fills', () => {
  const RED_BG = `<p:bg><p:bgPr>${solid('FF0000')}<a:effectLst/></p:bgPr></p:bg>`
  const style = '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="3"><a:schemeClr val="accent2"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/></p:style>'
  const panel = sp(2, xfrm(100, 100, 200, 80, ' rot="5400000" flipH="1"') + prst('rect'), style, ' useBgFill="1"')

  test('Slide background fill is the background under the shape, not the fill of its style (#1352)', async () => {
    const m = await slide(panel, RED_BG)
    expect(shapes(m)[0].fill).toEqual({ t: 'solid', c: '#ff0000', under: true })
    const group = (await pdfItems(m)).find((i): i is Extract<DrawItem, { t: 'group' }> => i.t === 'group' && !!i.transform && i.items.length === 2 && i.items.every((x) => x.t === 'path'))!
    const [a, b, c, d, e, f] = group.transform!
    // the outline is drawn where the slide has it, and put back into the shape's space
    const path = group.items[1] as Extract<DrawItem, { t: 'path' }>
    expect(path.fill).toEqual({ t: 'color', color: { r: 255, g: 0, b: 0, a: 1 } })
    const local = path.d.flatMap((p) => (p.k === 'Z' ? [] : [[Math.round(a * p.x + c * p.y + e) + 0, Math.round(b * p.x + d * p.y + f) + 0]]))
    expect(local).toEqual([[0, 0], [200, 0], [200, 80], [0, 80]])
    const out = html(m)
    expect(out).toContain('rotate(-90deg)')
    expect(out).toContain('width:1279.9679790026246px;height:720px')
  })

  test('a picture fill is placed by lengths, also where it is as wide as its box (#1393)', async () => {
    const fill = (rect: string) => `<a:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect ${rect}/></a:stretch></a:blipFill>`
    const m = await slide(sp(2, xfrm(0, 0, 200, 100) + prst('rect') + fill('l="20000" r="-20000"')) + sp(3, xfrm(0, 200, 200, 100) + prst('ellipse') + fill('l="-25000" t="-50000"')), '', { 'ppt/media/p.png': PNG }, IMAGE)
    const size = shapes(m).map((s) => (s.fill as { at?: number[] }).at!.map((v) => +v.toFixed(3)))
    expect(size).toEqual([[0.2, 0, 1, 1], [-0.25, -0.5, 1.25, 1.5]])
    // (the address of the picture is read in the browser: here only the model and the PDF)
    const images = (await slidePage(m, { fonts: new FontBook([]), part: async () => PNG })).items
    expect(JSON.stringify(images, (k, v) => (k === 'bytes' ? 0 : v))).toContain('"x":40,"y":0,"w":200,"h":100')
  })

  test('a fill given to such a shape takes its place, in the file too', async () => {
    const engine = new Engine(() => {})
    await engine.open(deck(panel, RED_BG), { name: 'a.pptx' })
    const m = (await engine.call('pptx.shapes', [0, [{ op: 'fill', top: 2, color: '#00ff00' }]])) as SlideModel
    expect(shapes(m)[0].fill).toEqual({ t: 'solid', c: '#00ff00' })
    const saved = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
    expect(await saved.text('ppt/slides/slide1.xml')).not.toContain('useBgFill')
    await engine.call('pptx.undo', [false])
    expect(shapes((await engine.call('pptx.slide', [0])) as SlideModel)[0].fill).toMatchObject({ under: true })
  })
})

describe('pictures and signs', () => {
  const svg = strToU8('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><path d="M0 0h10v10z"/></svg>')
  const rel = '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/i.svg"/>'
  const blip = '<a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdS"/></a:ext></a:extLst></a:blip>'

  test('a picture that is only there as SVG is drawn: as a picture, a fill and a bullet (#1398)', async () => {
    const pic = `<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(0, 0, 50, 50)}${prst('rect')}</p:spPr></p:pic>`
    const filled = sp(3, xfrm(100, 0, 50, 50) + prst('rect') + `<a:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></a:blipFill>`)
    const listed = sp(4, xfrm(200, 0, 200, 50) + prst('rect'), `<p:txBody><a:bodyPr/><a:p><a:pPr marL="100" indent="-100"><a:buBlip>${blip}</a:buBlip></a:pPr><a:r><a:t>item</a:t></a:r></a:p></p:txBody>`)
    const m = await slide(pic + filled + listed, '', { 'ppt/media/i.svg': svg }, rel)
    expect(m.els.map((e) => (e.t === 'pic' ? e.target : e.t === 'shape' ? ((e.fill as { target?: string })?.target ?? e.text?.paras[0].bullet?.img) : ''))).toEqual(['ppt/media/i.svg', 'ppt/media/i.svg', 'ppt/media/i.svg'])
  })

  test('the small square of Wingdings 2 is a sign of text, not an emoji (#1399)', async () => {
    const list = `<p:txBody><a:bodyPr/><a:p><a:pPr marL="342900" indent="-342900"><a:buClr><a:srgbClr val="903163"/></a:buClr><a:buFont typeface="Wingdings 2"/><a:buChar char="&#xF0A1;"/></a:pPr><a:r><a:t>item</a:t></a:r></a:p></p:txBody>`
    const m = await slide(sp(2, xfrm(0, 0, 200, 50) + prst('rect'), list))
    expect(shapes(m)[0].text!.paras[0].bullet).toMatchObject({ text: '\u25AA', color: '#903163' })
    expect(html(m)).toContain('font-variant-emoji:text')
    for (const font of ['Symbol', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings'])
      for (let c = 0x21; c <= 0xff; c++) {
        const sign = symbolShown(String.fromCharCode(0xf000 + c), font)
        // (the hourglass and the signs of the zodiac have no other character: they are marked as text where drawn)
        if (/\p{Emoji_Presentation}/u.test(sign)) expect([font, c.toString(16), /[\u231B\u2648-\u2653]/.test(sign)]).toEqual([font, c.toString(16), true])
      }
  })
})

test('a picture of a Word document that is only there as SVG is drawn too', async () => {
  const doc = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.docx`)))
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const drawing = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="952500" cy="952500"/><wp:docPr id="9" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" xmlns:r="${R}" r:embed="rIdS"/></a:ext></a:extLst></a:blip></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  doc['word/document.xml'] = strToU8(strFromU8(doc['word/document.xml']).replace('<w:body>', `<w:body>${drawing}`))
  doc['word/_rels/document.xml.rels'] = strToU8(strFromU8(doc['word/_rels/document.xml.rels']).replace('</Relationships>', `<Relationship Id="rIdS" Type="${R}/image" Target="media/i.svg"/></Relationships>`))
  doc['word/media/i.svg'] = strToU8('<svg xmlns="http://www.w3.org/2000/svg"/>')
  const told: unknown[] = []
  const engine = new Engine((...m) => void told.push(m))
  await engine.open(new Blob([zipSync(doc) as BlobPart]), { name: 'a.docx' })
  await engine.call('docx.start', [])
  expect(JSON.stringify(told)).toContain('"target":"word/media/i.svg"')
})

describe('charts', () => {
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
  const ser = (i: number) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>-3</c:v></c:pt></c:numLit></c:val></c:ser>`
  const chart = (series: string, said = '') =>
    parseXml(`<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${said}${series}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`)
  const theme = { colors: { accent1: '#4472c4', accent2: '#ed7d31', tx1: '#000000', dk1: '#000000' }, major: '', minor: '', fillStyles: [], bgFillStyles: [], lineStyles: [] } as never
  const read = async (root: XEl, left: boolean) => (await readSavedChart(root, { theme, slides: true, left }))!

  test('a bar chart that says nothing varies the colors of its one series and inverts negative bars on a slide (#1344)', async () => {
    const on = await read(chart(ser(0)), true)
    expect([on.groups[0].varyColors, on.groups[0].series[0].invertIfNegative]).toEqual([true, true])
    expect(renderChart(on, 400, 300)).toContain('fill="#ffffff" stroke="#000000"')
    const said = ser(0).replace('<c:val>', '<c:invertIfNegative val="0"/><c:val>')
    // (in a file of Office 2007 neither is on; of several series the colors are one for each)
    const cases: [XEl, boolean, boolean][] = [[chart(ser(0)), false, false], [chart(ser(0) + ser(1)), true, true], [chart(said, '<c:varyColors val="0"/>'), true, false]]
    for (const [root, left, inverts] of cases) {
      const { varyColors, series } = (await read(root, left)).groups[0]
      expect([varyColors, series[0].invertIfNegative]).toEqual([false, inverts])
    }
  })
})

describe('speech bubbles', () => {
  const bubble = (geom: string, adj1: number, adj2: number) => shapeParts({ geom, adj: { adj1, adj2 } }, 200, 100).map((p) => p.d).join()
  const plain = (geom: string) => shapeParts({ geom }, 200, 100).map((p) => p.d).join()

  test('one whose tail ends in its body is its body alone (#1391)', () => {
    expect(bubble('wedgeRectCallout', 0, 0)).toBe(plain('rect'))
    expect(bubble('wedgeRectCallout', 50000, -50000)).toBe(plain('rect'))
    expect(bubble('wedgeEllipseCallout', 0, 0)).toBe(plain('ellipse'))
    expect(bubble('wedgeRoundRectCallout', 20000, 20000)).toBe(plain('roundRect'))
    // a tail that comes out keeps its tail: below, past the ellipse's side, in what a rounded corner leaves out
    const tails = [['wedgeRectCallout', 'rect', 0, 62500], ['wedgeEllipseCallout', 'ellipse', 40000, 40000], ['wedgeRoundRectCallout', 'roundRect', 49500, 49500], ['wedgeRoundRectCallout', 'roundRect', -60000, 0]] as const
    for (const [geom, body, x, y] of tails) expect(bubble(geom, x, y)).not.toBe(plain(body))
    // the formulas of the file are untouched: its default tail is drawn
    expect(plain('wedgeRectCallout')).not.toBe(plain('rect'))
  })
})

describe('found in review', () => {
  test('a last leg shorter than the arrow is left out: the line does not end away from its head', () => {
    const d: Seg[] = [{ k: 'M', x: 0, y: 0 }, { k: 'L', x: 190, y: 0 }, { k: 'L', x: 190, y: 200 }, { k: 'L', x: 200, y: 200 }]
    const { line } = withEnds(d, { c: '#000000', w: 8, tail: 'triangle' })
    expect(line[line.length - 1]).toEqual({ k: 'L', x: 190, y: 200 })
  })

  test('the shadow of a see-through shape is see-through too', async () => {
    const sh = '<a:effectLst><a:outerShdw dist="95250" dir="2700000" sy="50000" algn="bl"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>'
    const m = await slide(sp(2, xfrm(10, 10, 100, 50) + prst('rect') + solid('0000FF', '<a:alpha val="20000"/>') + sh))
    expect(html(m)).toContain('fill="rgba(0,0,0,0.2)"')
  })
})
