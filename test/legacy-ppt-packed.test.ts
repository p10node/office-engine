import { afterEach, describe, expect, test } from 'bun:test'
import { Cfb } from '../src/core/legacy/cfb'
import { pptToPptx } from '../src/core/legacy/ppt'
import { SHAPE_LIMITS } from '../src/core/limits'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { box, cat, defaultMaster, fixed, group, P, png, PptBuilder, rec, SCHEME, shape, TX, type ShapeSpec } from './ppt-builder'
import { assertPresentationValid } from './pptx-valid'

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const NS = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MS = 'http://schemas.microsoft.com/office/2006/relationships'
const METRO_BLOB = 0x03a9
/** EMU in a master unit */
const MU = 1587.5

interface Box {
  bodyPr?: string
  text?: string
  /** what stands before the text in its run */
  rPr?: string
  fill?: string
  xfrm?: string
  root?: string
  /** `n` and `d` of the left, top, right and bottom offsets */
  room?: [number, number][]
  rels?: string
  files?: [string, Uint8Array | string][]
}

const relsXml = (list: string) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list}</Relationships>`

/** a text box as PowerPoint packs it: the namespace of DrawingML said again on each of its elements */
const boxXml = (b: Box) =>
  b.root ??
  `<p:sp ${NS}><p:nvSpPr><p:cNvPr id="2" name="Packed"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm ${A}${b.xfrm ?? '><a:off x="600000" y="600000"/><a:ext cx="4000000" cy="1000000"/>'}</a:xfrm><a:prstGeom ${A} prst="rect"><a:avLst/></a:prstGeom>${b.fill ?? `<a:noFill ${A}/>`}</p:spPr>` +
    `<p:txBody><a:bodyPr ${A} ${b.bodyPr ?? 'numCol="2" spcCol="360000"'}><a:spAutoFit/></a:bodyPr><a:lstStyle ${A}/><a:p ${A}><a:r>${b.rPr ?? '<a:rPr lang="en-US" sz="1800"/>'}<a:t>${b.text ?? 'Text of the box'}</a:t></a:r></a:p></p:txBody></p:sp>`

async function packed(b: Box = {}): Promise<Uint8Array> {
  const off = b.room && ['l', 't', 'r', 'b'].map((n, i) => `<a:${n} n="${b.room![i][0]}" d="${b.room![i][1]}"/>`).join('')
  const files = new Map<string, Uint8Array | string>([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'],
    ['_rels/.rels', relsXml(`<Relationship Id="rId2" Type="${MS}/downRev" Target="drs/downrev.xml"/><Relationship Id="rId1" Type="${MS}/shapeXml" Target="drs/shapexml.xml"/>`)],
    ['drs/shapexml.xml', boxXml(b)],
    ['drs/downrev.xml', `<a:downRevStg ${A} ver="1">${off ? `<a:preciseEffectOffsets>${off}</a:preciseEffectOffsets>` : ''}</a:downRevStg>`],
    ...(b.rels ? [['drs/_rels/shapexml.xml.rels', relsXml(b.rels)] as [string, string]] : []),
    ...(b.files ?? []),
  ])
  return new Uint8Array(await (await writeZip(files)).arrayBuffer())
}

/** the picture PowerPoint saves for a box, with the box beside it */
const picture = (blob: Uint8Array, spec: Partial<ShapeSpec> = {}) =>
  shape({ spt: 75, at: [378, 378, 2520, 630], ...spec, props: [[P.pib, 1], ...(spec.props ?? [])], complex: [[P.shapeName, utf16('My box')], [METRO_BLOB, blob]] })
const utf16 = (s: string) => new Uint8Array(new Uint16Array([...s, '\0'].map((c) => c.charCodeAt(0))).buffer)

const deck = (shapes: Uint8Array[], master = defaultMaster()) => {
  const b = new PptBuilder()
  b.picture(png(8, 8))
  b.master(master)
  b.slide({ shapes, layout: 16 })
  return b.build()
}

async function open(file: Uint8Array<ArrayBuffer>) {
  const saved = await pptToPptx(Cfb.open(file))
  await assertPresentationValid(saved)
  const zip = await ZipArchive.open(new BlobSource(saved))
  const engine = new Engine(() => {})
  await engine.open(new Blob([file]), { name: 'deck.ppt' })
  const slide = (await engine.call('pptx.slide', [0])) as SlideModel
  return { zip, slide, xml: await zip.text('ppt/slides/slide1.xml'), rels: zip.has('ppt/slides/_rels/slide1.xml.rels') ? await zip.text('ppt/slides/_rels/slide1.xml.rels') : '' }
}

const kinds = (s: SlideModel) => s.els.map((e) => e.t)
const textOf = (e: SlideEl) => (e.t === 'shape' ? (e.text?.paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n') ?? '') : '')
const xfrmOf = (xml: string) => /<p:sp>(?:(?!<a:xfrm).)*<a:xfrm([^>]*)><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml)!.slice(1)
const frame = (xml: string) => xfrmOf(xml).slice(1).map(Number)

const limits = { ...SHAPE_LIMITS }
afterEach(() => void Object.assign(SHAPE_LIMITS, limits))

describe('PPT: a box saved as a picture, and beside it as a package', () => {
  test('text in columns and turned text are text, called as in the .ppt, and the picture is gone', async () => {
    const { slide, xml, zip } = await open(deck([picture(await packed()), picture(await packed({ bodyPr: 'vert="vert270" wrap="none"', text: 'Turned' }))]))
    expect(kinds(slide)).toEqual(['shape', 'shape'])
    expect(slide.els.map(textOf)).toEqual(['Text of the box', 'Turned'])
    expect(slide.els[0]).toMatchObject({ text: { cols: { n: 2 } } })
    expect(slide.els[1]).toMatchObject({ text: { vert: 'vert270' } })
    expect(xml).toContain('<p:cNvPr id="2" name="My box"/><p:cNvSpPr txBox="1"/>')
    expect(xml).toContain('<p:cNvPr id="3" name="My box"/>')
    expect(xml).not.toContain('<p:pic>')
    expect(zip.list().some((e) => e.name.startsWith('ppt/media/'))).toBe(false)
  })

  test('it stands where the .ppt has its picture, less the room PowerPoint left around it', async () => {
    // a box of 4,000,000 x 1,000,000 at 600,000, 600,000, whose picture is 100,000 larger to the left and 25,000 to the top
    const room: Box['room'] = [[-100000, 4000000], [-25000, 1000000], [60000, 4000000], [15000, 1000000]]
    const at = (l: number, t: number, w: number, h: number) => [l, t, w, h].map((v) => Math.round(v / MU)) as [number, number, number, number]
    const blob = await packed({ room })
    const near = (got: number[], want: number[]) => got.forEach((v, i) => expect(Math.abs(v - want[i])).toBeLessThan(2 * MU))
    near(frame((await open(deck([picture(blob, { at: at(500000, 575000, 4160000, 1040000) })]))).xml), [600000, 600000, 4000000, 1000000])
    // moved and made twice as large in PowerPoint 2003
    near(frame((await open(deck([picture(blob, { at: at(1000000, 2000000, 8320000, 2080000) })]))).xml), [1200000, 2050000, 8000000, 2000000])
    // no word of the room: the picture's own frame
    near(frame((await open(deck([picture(await packed(), { at: at(500000, 575000, 4160000, 1040000) })]))).xml), [500000, 575000, 4160000, 1040000])
    // a nonsense of it, too
    near(frame((await open(deck([picture(await packed({ room: [[4000000, 4000000], [0, 1], [0, 1], [0, 0]] }), { at: at(500000, 575000, 4160000, 1040000) })]))).xml), [500000, 575000, 4160000, 1040000])
  })

  test('a box that is turned: by the .ppt, or drawn turned in its picture', async () => {
    const turned = await open(deck([picture(await packed(), { props: [[P.rotation, fixed(30)]] })]))
    expect(xfrmOf(turned.xml)).toEqual([' rot="1800000"', '600075', '600075', '4000500', '1000125'])
    // a quarter turn: the picture of a box 4,000,000 wide and 1,000,000 high is 1,000,000 wide and 4,000,000 high
    const drawn = await open(deck([picture(await packed({ xfrm: ' rot="5400000"><a:off x="0" y="0"/><a:ext cx="4000000" cy="1000000"/>' }), { at: [1000, 200, 630, 2520] })]))
    const [rot, x, y, w, h] = xfrmOf(drawn.xml)
    expect(rot).toBe(' rot="5400000"')
    expect([Number(x) + Number(w) / 2, Number(y) + Number(h) / 2, Number(w), Number(h)].map((v) => Math.round(v / MU))).toEqual([1315, 1460, 2520, 630])
  })

  test('in a group it takes the place of its picture in the group', async () => {
    const { slide, xml } = await open(deck([group([1000, 1000, 2000, 1000], [0, 0, 4000, 2000], [picture(await packed(), { child: true, at: [2000, 1000, 1000, 500] }), shape({ spt: 1, child: true, at: [0, 0, 500, 500] })])]))
    expect(textOf(slide.els[0])).toBe('Text of the box')
    const { x, y, w, h } = slide.els[0].box
    expect([x, y, w, h].map((v) => Math.round(v * 6))).toEqual([2000, 1500, 500, 250])
    expect(frame(xml)).toEqual([2000 * MU, 1000 * MU, 1000 * MU, 500 * MU])
  })

  test('on a master, and as a placeholder of the slide', async () => {
    const { zip, xml } = await open(deck([picture(await packed({ text: 'In a placeholder' }), { ph: [14, 2] })], defaultMaster([picture(await packed({ text: 'On every slide' }))])))
    const master = await zip.text('ppt/slideMasters/slideMaster1.xml')
    expect(master).toContain('On every slide')
    expect(master).toContain('numCol="2"')
    expect(xml).toContain('<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="2"/></p:nvPr>')
    expect(xml).toContain('In a placeholder')
  })

  test('its pictures and links are taken over, with ids of the slide; a link to a slide is not', async () => {
    const fill = `<a:blipFill ${A}><a:blip r:embed="rId7"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
    const link = (id: string, more = '') => `<a:rPr lang="en-US"><a:hlinkClick r:id="${id}"${more}/></a:rPr>`
    const rels = `<Relationship Id="rId7" Type="${OFFICE}/image" Target="../media/image9.jpeg"/><Relationship Id="rId8" Type="${OFFICE}/hyperlink" Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"/><Relationship Id="rId9" Type="${OFFICE}/slide" Target="../slides/slide4.xml"/>`
    const files: Box['files'] = [['media/image9.jpeg', png(4, 4)]]
    const { slide, xml, rels: out, zip } = await open(
      deck([
        picture(await packed({ fill, rPr: link('rId8'), rels, files })),
        picture(await packed({ rPr: link('rId9', ' action="ppaction://hlinksldjump"'), rels, files, text: 'To a slide' })),
        picture(await packed({ rPr: link('', ' action="ppaction://hlinkshowjump?jump=nextslide"'), text: 'Next' })),
      ]),
    )
    expect(slide.els.map((e) => e.t)).toEqual(['shape', 'shape', 'shape'])
    expect(slide.els[0]).toMatchObject({ fill: { t: 'img' } })
    expect(out).toContain('Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"')
    expect(out).not.toContain('slide4')
    const id = /<Relationship Id="(rId\d+)"[^>]*Target="\.\.\/media\/shape1\.jpg"/.exec(out)![1]
    expect(xml).toContain(`<a:blip r:embed="${id}"`)
    expect(zip.list().filter((e) => e.name.startsWith('ppt/media/')).map((e) => e.name)).toEqual(['ppt/media/shape1.jpg'])
    expect(xml).toContain('<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>')
  })

  test('the accents a .ppt has no scheme color for are those of its theme', async () => {
    const theme = `<a:theme ${A} name="T"><a:themeElements><a:clrScheme name="T"><a:accent4><a:srgbClr val="7030A0"/></a:accent4></a:clrScheme></a:themeElements></a:theme>`
    const zip = new Uint8Array(await (await writeZip(new Map([['theme/theme/theme1.xml', theme]]))).arrayBuffer())
    const color = (c: string) => `<a:rPr lang="en-US"><a:solidFill><a:schemeClr val="${c}"><a:lumMod val="100000"/></a:schemeClr></a:solidFill></a:rPr>`
    const b = new PptBuilder()
    b.picture(png(8, 8))
    b.master(defaultMaster())
    b.slide({ shapes: [picture(await packed({ rPr: color('accent4') })), picture(await packed({ rPr: color('accent1') }))], layout: 16 })
    // the theme is a record of the master
    const file = withMasterRecord(b, rec(0x040e, zip))
    const { slide } = await open(file)
    const colors = slide.els.map((e) => (e.t === 'shape' ? e.text!.paras[0].runs[0] : undefined)).map((r) => (r as { color?: string }).color)
    expect(colors).toEqual(['#7030a0', `#${SCHEME[4].toLowerCase()}`])
  })

  test('a shape with text of its own is what the .ppt says, and a picture stays one', async () => {
    const pic = `<p:pic ${NS}><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr></p:pic>`
    const own = shape({ spt: 202, at: [378, 1500, 2520, 630], props: [[P.pib, 1]], complex: [[METRO_BLOB, await packed()]], text: { type: TX.other, paras: ['As changed since'] } })
    const { slide } = await open(deck([own, picture(await packed({ root: pic })), picture(await packed({ text: '' }))]))
    expect(kinds(slide).slice(1)).toEqual(['pic', 'pic'])
    expect(slide.els.map(textOf).join()).not.toContain('Text of the box')
  })

  test('a package that is damaged, or asks for more than a shape needs, leaves the picture', async () => {
    const whole = await packed()
    const deep = boxXml({}).replace('<a:spAutoFit/>', '<a:x>'.repeat(5000) + '</a:x>'.repeat(5000))
    const bad: Record<string, Uint8Array> = {
      'not a ZIP': cat([1, 2, 3, 4], new Uint8Array(200)),
      'cut off': whole.slice(0, whole.length - 60),
      empty: new Uint8Array(0),
      'no shape in it': await packed({ root: '<x/>' }),
      'not XML': await packed({ root: 'PK' }),
      'nested deep': await packed({ root: deep }),
      'an element of another program': await packed({ root: boxXml({}).replace('<a:spAutoFit/>', '<x:script xmlns:x="urn:x"/>') }),
      'a prefix that says something else': await packed({ root: boxXml({}).replace(/xmlns:a="[^"]*"/g, 'xmlns:a="urn:x"') }),
      'a picture it does not have': await packed({ fill: `<a:blipFill ${A}><a:blip r:embed="rId7"/></a:blipFill>` }),
      'a picture from elsewhere': await packed({ fill: `<a:blipFill ${A}><a:blip r:link="rId7"/></a:blipFill>`, rels: `<Relationship Id="rId7" Type="${OFFICE}/image" Target="https://example.com/x.png" TargetMode="External"/>` }),
    }
    for (const [what, blob] of Object.entries(bad)) {
      const { slide, rels, zip } = await open(deck([picture(blob)]))
      expect([what, ...kinds(slide)]).toEqual([what, 'pic'])
      expect(rels).not.toContain('example.com')
      expect(zip.list().filter((e) => /media\/shape/.test(e.name))).toEqual([])
    }
  })

  test('what they unpack to is counted together, XML and pictures: the shapes past the limit stay pictures', async () => {
    const one = boxXml({ text: 'x'.repeat(100_000) })
    SHAPE_LIMITS.xml = 250_000
    const { slide } = await open(deck([picture(await packed({ root: one })), picture(await packed({ root: one })), picture(await packed({ root: one }))]))
    expect(kinds(slide)).toEqual(['shape', 'shape', 'pic'])
    SHAPE_LIMITS.pictures = 250_000
    const filled = await packed({ fill: `<a:blipFill ${A}><a:blip r:embed="rId7"/></a:blipFill>`, rels: `<Relationship Id="rId7" Type="${OFFICE}/image" Target="big.png"/>`, files: [['drs/big.png', new Uint8Array(100_000)]] })
    expect(kinds((await open(deck([picture(filled), picture(filled), picture(filled)]))).slide)).toEqual(['shape', 'shape', 'pic'])
  })

  test('a part that is longer than its package says is counted as well, and not unpacked again for each shape', async () => {
    const long = await packed({ root: boxXml({ text: 'x'.repeat(1_000_000) }) })
    const v = new DataView(long.buffer)
    for (let i = 0; i + 30 < long.length; i++) {
      const at = i + ({ 0x02014b50: 24, 0x04034b50: 22 }[v.getUint32(i, true)] ?? Infinity)
      if (at < long.length && v.getUint32(at, true) > 1_000_000) v.setUint32(at, 5000, true)
    }
    SHAPE_LIMITS.xml = 250_000
    const honest = picture(await packed({ text: 'x'.repeat(100_000) }))
    expect(kinds((await open(deck([honest]))).slide)).toEqual(['shape'])
    expect(kinds((await open(deck([...Array.from({ length: 20 }, () => picture(long)), honest]))).slide)).toEqual(Array(21).fill('pic'))
  })
})

/** the file with one more record in its first master */
function withMasterRecord(b: PptBuilder, record: Uint8Array): Uint8Array<ArrayBuffer> {
  const id = b.ids.masters[0]
  const plain = Cfb.open(b.build()).stream('PowerPoint Document')!
  // the master's container: found by its type, its records taken as they are
  for (let at = 0; at + 8 <= plain.length; ) {
    const dv = new DataView(plain.buffer, plain.byteOffset + at, 8)
    const len = dv.getUint32(4, true)
    if (dv.getUint16(2, true) === 0x03f8) {
      b.edit(new Map([[id, box(0x03f8, [plain.slice(at + 8, at + 8 + len), record])]]))
      return b.build()
    }
    at += 8 + len
  }
  throw new Error('no master')
}
