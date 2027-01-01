import { describe, expect, test } from 'bun:test'
import type { Block, DocxMeta, Paragraph } from '../src/core/docx/types'
import { Cfb } from '../src/core/legacy/cfb'
import { colorRef, P, Props, shapeColors } from '../src/core/legacy/art/props'
import { docToDocx } from '../src/core/legacy/doc'
import { convertRtf } from '../src/core/legacy'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { FIT_LEAST } from '../src/core/ooxml'
import { Engine } from '../src/core/worker/engine'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { DocBuilder, type ShapeSpec } from './doc-builder'

/** a 2x2 red PNG */
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

/** the parts of the converted DOCX, which the library opens again */
async function parts(d: DocBuilder) {
  const blob = await docToDocx(Cfb.open(d.build()))
  const zip = await ZipArchive.open(new BlobSource(blob))
  const text = async (p: string) => (zip.has(p) ? new TextDecoder().decode(await zip.bytes(p)) : '')
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(blob, { name: 'doc.docx' })
  await engine.call('docx.start', [])
  expect(events.find((e) => e.event === 'docx:done')?.data?.error).toBeUndefined()
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const meta = events.filter((e) => e.event === 'docx:meta').at(-1)?.data as DocxMeta
  return { zip, text, meta, document: await text('word/document.xml'), paras: blocks.filter((b): b is Paragraph => b.t === 'p') }
}

/** the w:drawing elements of a part, in order */
const drawings = (xml: string): string[] => xml.match(/<w:drawing>.*?<\/w:drawing>/g) ?? []

/** a document with one paragraph per shape, and the drawing of each */
async function convert(...specs: ShapeSpec[]) {
  const d = new DocBuilder()
  for (const s of specs) d.p([d.shape(s), { text: 'x' }])
  const out = await parts(d)
  return { ...out, drawn: drawings(out.document) }
}

const RECT: [number, number, number, number] = [0, 0, 2880, 1440]
/** boolean properties with their "use" bits */
const on = (...bits: number[]) => bits.reduce((v, b) => v | (1 << b) | (1 << (b + 16)), 0) >>> 0
const off = (...bits: number[]) => bits.reduce((v, b) => v | (1 << (b + 16)), 0) >>> 0
const utf16 = (s: string) => [...s, '\0'].flatMap((c) => [c.charCodeAt(0) & 0xff, c.charCodeAt(0) >> 8])
/** an IMsoArray of elements of `size` bytes */
const array = (size: number, elems: number[][]) => [...u16(elems.length), ...u16(elems.length), size, 0, ...elems.flat()]
const u16 = (v: number) => [v & 0xff, (v >> 8) & 0xff]
const u32 = (v: number) => [...u16(v), ...u16(v >>> 16)]

describe('DOC drawings', () => {
  test('lines and connectors are drawn, with their flips and arrowheads (#680)', async () => {
    const red = 0x0000ff
    const { drawn } = await convert(
      { spt: 20, rect: [0, 0, 2835, 1], props: [[0x1c0, red], [0x1cb, 19050]] },
      { spt: 32, rect: RECT, flags: 0x80, props: [[0x1d0, 1], [0x1d1, 2]] },
      { spt: 34, rect: RECT, flags: 0x40 },
      { spt: 38, rect: RECT },
      { spt: 20, rect: RECT, props: [[0x1ff, off(3)]] },
    )
    expect(drawn).toHaveLength(4)
    expect(drawn[0]).toContain('<wps:cNvCnPr/>')
    expect(drawn[0]).toContain('<a:prstGeom prst="line">')
    expect(drawn[0]).toContain('<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/>')
    expect(drawn[1]).toContain('prst="straightConnector1"')
    expect(drawn[1]).toContain('<a:xfrm flipV="1">')
    expect(drawn[1]).toContain('<a:headEnd type="triangle" w="med" len="med"/><a:tailEnd type="stealth" w="med" len="med"/>')
    expect(drawn[2]).toContain('prst="bentConnector3"')
    expect(drawn[2]).toContain('<a:xfrm flipH="1">')
    expect(drawn[3]).toContain('prst="curvedConnector3"')
  })

  test('a cropped picture is cropped, floating and in the line (#682)', async () => {
    // top 12.5%, bottom 25%, left 5%, right 50% (16.16)
    const crop: [number, number][] = [[0x100, 0x2000], [0x101, 0x4000], [0x102, 0x0ccd], [0x103, 0x8000]]
    const d = new DocBuilder()
    d.p([d.picture(PNG, 1440, 720, { props: crop })])
    d.p([d.shape({ spt: 75, rect: RECT, png: PNG, props: crop })])
    const drawn = drawings((await parts(d)).document)
    for (const x of drawn) expect(x).toContain('<a:srcRect l="5000" t="12500" r="50000" b="25000"/><a:stretch>')
    expect(drawn).toHaveLength(2)
  })

  test('a shape in line with the text is written in the line (#688)', async () => {
    const { drawn, paras } = await convert({ spt: 202, rect: RECT, tertiary: [[0x390, 3], [0x392, 3], [0x53f, on(0)]] })
    expect(drawn[0]).toStartWith('<w:drawing><wp:inline ')
    expect(drawn[0]).toContain('<wp:extent cx="1828800" cy="914400"/>')
    expect(paras[0].runs.some((r) => r.t === 'box' && !r.fl)).toBe(true)
  })

  test('a shape is placed from the page or the margin as its second property table says (#688)', async () => {
    const at: [number, number, number, number] = [1134, 5669, 2268, 6803]
    const { drawn } = await convert(
      { rect: at, tertiary: [[0x390, 1], [0x392, 1]] },
      { rect: at, tertiary: [[0x38f, 2], [0x390, 0], [0x391, 3], [0x392, 0]] },
      { rect: at },
    )
    expect(drawn[0]).toContain('<wp:positionH relativeFrom="page"><wp:posOffset>720090</wp:posOffset>')
    expect(drawn[0]).toContain('<wp:positionV relativeFrom="page"><wp:posOffset>3599815</wp:posOffset>')
    expect(drawn[1]).toContain('<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align>')
    expect(drawn[2]).toContain('<wp:positionH relativeFrom="column">')
  })

  test('rotation, vertical text and geometry (#689)', async () => {
    const triangle = array(4, [[...u16(0), ...u16(21600)], [...u16(10800), ...u16(0)], [...u16(21600), ...u16(21600)]])
    const { drawn } = await convert(
      { rect: RECT, props: [[0x04, 30 << 16]] },
      // turned by a quarter: the anchor holds the turned box
      { rect: RECT, props: [[0x04, 90 << 16]] },
      { spt: 202, rect: RECT, props: [[0x88, 2]] },
      { spt: 88, rect: RECT },
      { spt: 103, rect: RECT },
      { spt: 0, rect: RECT, complex: [[0x145, triangle], [0x146, array(2, [u16(0x4000), u16(0x0002), u16(0x8000)])]] },
    )
    expect(drawn[0]).toContain('<a:xfrm rot="1800000">')
    expect(drawn[0]).toContain('<wp:effectExtent l="106094" t="395947"')
    expect(drawn[1]).toContain('<wp:extent cx="914400" cy="1828800"/>')
    expect(drawn[1]).toContain('<wp:positionH relativeFrom="column"><wp:posOffset>457200</wp:posOffset>')
    expect(drawn[1]).toContain('<wp:positionV relativeFrom="paragraph"><wp:posOffset>-457200</wp:posOffset>')
    expect(drawn[2]).toContain('vert="vert270"')
    expect(drawn[3]).toContain('prst="rightBrace"')
    expect(drawn[4]).toContain('prst="curvedLeftArrow"')
    expect(drawn[5]).toContain('<a:custGeom>')
    expect(drawn[5]).toContain('<a:path w="21600" h="21600"><a:moveTo><a:pt x="0" y="21600"/></a:moveTo><a:lnTo><a:pt x="10800" y="0"/></a:lnTo>')
  })

  test('a shape behind the text stays, behind it (#689)', async () => {
    const { drawn, paras } = await convert({ rect: RECT, wr: 3, below: true, props: [[0x181, 0x00ffff]] })
    expect(drawn[0]).toContain('behindDoc="1"')
    expect(drawn[0]).toContain('<a:srgbClr val="FFFF00"/>')
    // without a text box, which a view would show in the line
    expect(drawn[0]).not.toContain('<wps:txbx>')
    expect(paras[0].runs.some((r) => r.t === 'box')).toBe(false)
  })

  test('gradient, pattern, picture fill, transparency, dashes, margins and anchor (#787)', async () => {
    // an 8 × 8 pattern of two colors, as a bitmap without its file header
    const dib = [...u32(40), ...u32(8), ...u32(8), ...u16(1), ...u16(1), ...new Array(24).fill(0), ...u32(0), ...u32(0x00ffffff), ...new Array(8).fill(0).flatMap((_, i) => [i & 1 ? 0xaa : 0x55, 0, 0, 0])]
    const { drawn, zip } = await convert(
      { spt: 202, rect: RECT, props: [[0x180, 7], [0x181, 0xff0000], [0x183, 0xffffff]] },
      { spt: 202, rect: RECT, props: [[0x180, 1], [0x181, 0x0000ff], [0x183, 0x00ffff]], blipProp: [0x186, Uint8Array.from(dib)] },
      { spt: 202, rect: RECT, props: [[0x180, 3]], blipProp: [0x186, PNG] },
      { spt: 202, rect: RECT, props: [[0x181, 0x00ffff], [0x182, 0x5999], [0x1ce, 6]] },
      { spt: 202, rect: RECT, props: [[0x81, 540000], [0x82, 360000], [0x87, 1]] },
      { spt: 202, rect: RECT, props: [[0x1bf, off(4)]] },
    )
    expect(drawn[0]).toContain('<a:gradFill rotWithShape="0"><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/>')
    expect(drawn[1]).toContain('<a:tile ')
    expect(drawn[2]).toContain('<a:stretch><a:fillRect/></a:stretch></a:blipFill>')
    expect(drawn[3]).toContain('<a:srgbClr val="FFFF00"><a:alpha val="34999"/>')
    expect(drawn[3]).toContain('<a:prstDash val="dash"/>')
    expect(drawn[4]).toContain('lIns="540000" tIns="360000" rIns="91440" bIns="45720" anchor="ctr"')
    expect(drawn[5]).toContain('<a:noFill/>')
    expect((await zip.bytes('word/media/image2.png')).slice(0, 4)).toEqual(PNG.slice(0, 4))
  })

  test('mirroring, border, brightness, contrast and alternative text of a picture (#788)', async () => {
    const props: [number, number][] = [[0x108, 0x4ccd], [0x109, 0x599a], [0x1cb, 38100], [0x1ff, on(3)]]
    const complex: [number, number[]][] = [[0x381, utf16('A red "square"')]]
    const d = new DocBuilder()
    d.p([d.picture(PNG, 1440, 720, { props, complex, flags: 0xc0 })])
    d.p([d.shape({ spt: 75, rect: RECT, png: PNG, props, complex, flags: 0xc0 })])
    const drawn = drawings((await parts(d)).document)
    expect(drawn).toHaveLength(2)
    for (const x of drawn) {
      expect(x).toContain('descr="A red &quot;square&quot;"')
      expect(x).toContain('<a:lum bright="70000" contrast="-70000"/></a:blip>')
      expect(x).toContain('<a:xfrm flipH="1" flipV="1">')
      expect(x).toContain('</a:prstGeom><a:ln w="38100"><a:solidFill><a:srgbClr val="000000"/>')
    }
  })

  test('horizontal lines and WordArt that stand in the text (#789)', async () => {
    const rule = (share?: number) => ({ spt: 1, props: [[0x181, 0xa0a0a0], [0x1bf, on(4)], [0x1ff, off(3)]] as [number, number][], tertiary: [...(share ? [[0x393, share]] : []), [0x395, 30], [0x3bf, on(11)]] as [number, number][] })
    const d = new DocBuilder()
    d.p([d.inlineShape(rule(), [4320, 30])])
    d.p([d.inlineShape(rule(500), [4320, 30])])
    d.p([d.inlineShape({ spt: 136, complex: [[0xc0, utf16('Caption')], [0xc5, utf16('Arial')]] }, [2880, 720])])
    const out = await parts(d)
    const drawn = drawings(out.document)
    expect(drawn).toHaveLength(3)
    // (the text of the section is 12240 - 2 × 1800 twips wide by default)
    const full = Number(/<wp:extent cx="(\d+)" cy="19050"/.exec(drawn[0])![1])
    expect(drawn[1]).toContain(`<wp:extent cx="${Math.round(full / 2)}" cy="19050"/>`)
    expect(full).toBeGreaterThan(4320 * 635)
    expect(drawn[0]).toContain('<a:srgbClr val="A0A0A0"/>')
    expect(drawn[0]).not.toContain('<wps:txbx>')
    expect(drawn[2]).toContain('name="WordArt 3"')
    expect(drawn[2]).toContain('>Caption</w:t>')
    expect(drawn[2]).toContain('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>')
    // bent as Word bends it, and no room taken from its frame
    expect(drawn[2]).toContain('fromWordArt="1"><a:prstTxWarp prst="textPlain">')
  })

  test('a drawing canvas in the line stays one drawing (#789)', async () => {
    const { drawn } = await convert({
      rect: [0, 0, 4000, 2000],
      space: [0, 0, 400, 200],
      tertiary: [[0x53f, on(0)]],
      kids: [
        { spt: 20, rect: [0, 0, 100, 100] },
        { spt: 1, rect: [200, 100, 400, 200] },
      ],
    })
    expect(drawn).toHaveLength(1)
    expect(drawn[0]).toStartWith('<w:drawing><wp:inline ')
    expect(drawn[0]).toContain('<wpg:wgp ')
    expect(drawn[0]).toContain('<a:off x="1270000" y="635000"/><a:ext cx="1270000" cy="635000"/>')
    const ids = [...drawn[0].matchAll(/<(?:wp:docPr|wps:cNvPr) id="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(3)
  })

  test('shapes are stacked in the order of the drawing, not of their anchors (#790)', async () => {
    const d = new DocBuilder()
    d.p([d.shape({ spt: 202, rect: RECT, z: 2 }), d.shape({ spt: 202, rect: RECT, z: 3 }), d.shape({ spt: 1, rect: RECT, z: 1 })])
    const heights = [...(await parts(d)).document.matchAll(/relativeHeight="(\d+)"/g)].map((m) => Number(m[1]))
    expect(heights[2]).toBeLessThan(heights[0])
    expect(heights[0]).toBeLessThan(heights[1])
  })

  test('a text watermark is written as Word writes one, and read again (#681)', async () => {
    const d = new DocBuilder()
    d.p('Body')
    const mark: ShapeSpec = {
      spt: 136,
      rect: [0, 0, 9360, 2340],
      bx: 0,
      by: 0,
      wr: 3,
      below: true,
      props: [[0x04, 315 << 16], [0x181, 0xc0c0c0], [0x182, 0x8000], [0x1ff, off(3)]],
      complex: [[0xc0, utf16('DRAFT')], [0xc5, utf16('Arial')]],
      tertiary: [[0x38f, 2], [0x390, 0], [0x391, 2], [0x392, 0]],
    }
    d.headers([undefined, [{ text: 'Header ' }, d.shape(mark)]])
    const out = await parts(d)
    const header = await out.text('word/header1.xml')
    expect(header).toContain('<v:shape id="PowerPlusWaterMarkObject1"')
    expect(header).toContain('rotation:315;')
    expect(header).toContain('mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin')
    expect(header).toContain('fillcolor="#C0C0C0" stroked="f"><v:fill opacity="0.5"/>')
    expect(header).toContain('string="DRAFT"')
    // the library reads it back, for its PDF
    expect(JSON.stringify(out.meta)).toContain('"wm":{"text":"DRAFT"')
  })
})

// ---------------------------------------------------------------- RTF

async function rtf(body: string) {
  const bytes = new TextEncoder().encode(String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}` + body + '}')
  const blob = await rtfToDocx(bytes)
  const zip = await ZipArchive.open(new BlobSource(blob))
  const text = async (p: string) => (zip.has(p) ? new TextDecoder().decode(await zip.bytes(p)) : '')
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(blob, { name: 'a.docx' })
  await engine.call('docx.start', [])
  expect(events.find((e) => e.event === 'docx:done')?.data?.error).toBeUndefined()
  const document = await text('word/document.xml')
  const meta = events.filter((e) => e.event === 'docx:meta').at(-1)?.data as DocxMeta
  return { text, meta, document, drawn: drawings(document) }
}

const sp = (props: Record<string, string | number>) => Object.entries(props).map(([n, v]) => `{\\sp{\\sn ${n}}{\\sv ${v}}}`).join('')
const hex = (b: Uint8Array) => [...b].map((x) => x.toString(16).padStart(2, '0')).join('')
const PICT = `\\pngblip\\picw2\\pich2\\picwgoal3000\\pichgoal1500 ${hex(PNG)}`
const place = String.raw`\shpleft1000\shptop1000\shpright4000\shpbottom2500\shpbxcolumn\shpbypara\shpwr3`

describe('RTF drawings', () => {
  test('a text watermark is written as Word writes one (#681)', async () => {
    const mark = sp({ shapeType: 136, gtextUNICODE: 'DRAFT', gtextFont: 'Arial', fillColor: 12632256, fLine: 0, fBehindDocument: 1 })
    const out = await rtf(String.raw`{\header\pard\plain Header{\shp{\*\shpinst\shpleft0\shptop0\shpright8000\shpbottom2400\shpfhdr1\shpbxmargin\shpbymargin\shpwr3\shpfblwtxt1` + mark + String.raw`}}\par}\pard\plain Body text.\par`)
    const header = await out.text('word/header1.xml')
    expect(header).toContain('<v:shape id="PowerPlusWaterMarkObject1"')
    expect(header).toContain('width:400pt;height:120pt;')
    expect(header).toContain('mso-position-horizontal-relative:margin')
    expect(header).toContain('fillcolor="#C0C0C0"')
    expect(header).toContain('string="DRAFT"')
    expect(JSON.stringify(out.meta)).toContain('"wm":{"text":"DRAFT"')
  })

  test('a text box keeps its shape, turn, direction, anchor, gradient, transparency and dashes (#799)', async () => {
    const props = sp({ shapeType: 3, rotation: 1966080, txflTextFlow: 2, anchorText: 1, fillType: 7, fillColor: 65535, fillBackColor: 255, fillOpacity: 32768, lineDashing: 6, lineWidth: 38100 })
    const { drawn } = await rtf(String.raw`\pard\plain Text{\shp{\*\shpinst` + place + props + String.raw`{\shptxt\pard\plain Box\par}}}\par`)
    expect(drawn[0]).toContain('<a:xfrm rot="1800000">')
    expect(drawn[0]).toContain('prst="ellipse"')
    expect(drawn[0]).toContain('<a:gradFill')
    expect(drawn[0]).toContain('<a:srgbClr val="FFFF00"><a:alpha val="50000"/>')
    expect(drawn[0]).toContain('<a:srgbClr val="FF0000"/>')
    expect(drawn[0]).toContain('<a:ln w="38100">')
    expect(drawn[0]).toContain('<a:prstDash val="dash"/>')
    expect(drawn[0]).toContain('anchor="ctr" vert="vert270"')
    expect(drawn[0]).toContain('>Box</w:t>')
  })

  test('a text box grows with its text unless the file says it keeps its size', async () => {
    const box = (props: string) => rtf(String.raw`\pard\plain Text{\shp{\*\shpinst` + place + props + String.raw`{\shptxt\pard\plain Box\par}}}\par`)
    // (one that says nothing is never lower than its own height; one that fits its text is as high as that)
    expect((await box(sp({ shapeType: 202 }))).drawn[0]).toContain(FIT_LEAST)
    expect((await box(sp({ shapeType: 202, fFitShapeToText: 1 }))).drawn[0]).toContain('<a:spAutoFit/></wps:bodyPr>')
    expect((await box(sp({ shapeType: 202, fFitShapeToText: 0 }))).drawn[0]).toContain('<a:noAutofit/>')
  })

  test('a floating picture and one in the line are cropped, mirrored and turned (#801)', async () => {
    const floating = sp({ shapeType: 75, cropFromRight: 32768, fFlipH: 1, rotation: 5898240, pib: `{\\pict${PICT}}` })
    const inline = String.raw`{\pict{\*\picprop` + sp({ fFlipH: 1, rotation: 5898240, wzDescription: 'Red' }) + '}' + PICT + '}'
    const { drawn } = await rtf(String.raw`\pard\plain Text{\shp{\*\shpinst\shpleft0\shptop600\shpright1500\shpbottom2100\shpbxcolumn\shpbypara\shpwr3` + floating + String.raw`}}\par\pard\plain ` + inline + String.raw`\par`)
    expect(drawn).toHaveLength(2)
    expect(drawn[0]).toContain('<a:srcRect l="0" t="0" r="50000" b="0"/>')
    // (turned before it is mirrored)
    for (const x of drawn) expect(x).toContain('<a:xfrm rot="16200000" flipH="1">')
    expect(drawn[1]).toContain('<wp:inline ')
    expect(drawn[1]).toContain('<wp:extent cx="1905000" cy="952500"/>')
    expect(drawn[1]).toContain('descr="Red"')
  })

  test('the shapes of a group, and of a group in it, keep their places and sizes (#803)', async () => {
    const area = (l: number, t: number, r: number, b: number) => sp({ relLeft: l, relTop: t, relRight: r, relBottom: b })
    const space = (l: number, t: number, r: number, b: number) => sp({ groupLeft: l, groupTop: t, groupRight: r, groupBottom: b })
    const box = (at: string, text: string) => `{\\shp{\\*\\shpinst${sp({ shapeType: 1 })}${at}{\\shptxt\\pard\\plain ${text}\\par}}}`
    const inner = `{\\shpgrp{\\*\\shpinst${area(1000, 2000, 3000, 3000)}${space(0, 0, 200, 100)}${box(area(100, 0, 200, 50), 'Inner')}}}`
    const group = (extra: string) =>
      `{\\shpgrp{\\*\\shpinst\\shpleft1000\\shptop1000\\shpright7000\\shpbottom3000\\shpbxcolumn\\shpbypara\\shpwr3\\shpz5${space(1000, 1000, 7000, 3000)}${extra}` +
      `${box(area(1000, 1000, 3000, 2000), 'Left')}${box(area(5000, 2000, 7000, 3000), 'Right')}${inner}}{\\shprslt\\pard fallback\\par}}`
    const { drawn, document } = await rtf(`\\pard\\plain Text${group('')}\\par`)
    const at = drawn.map((x) => [...x.matchAll(/<wp:posOffset>(-?\d+)|<wp:extent cx="(\d+)" cy="(\d+)"/g)].flatMap((m) => m.slice(1).filter(Boolean).map(Number)))
    expect(at).toEqual([
      [635000, 635000, 1270000, 635000],
      [3175000, 1270000, 1270000, 635000],
      [1270000, 1270000, 635000, 317500],
    ])
    expect(drawn.every((x) => x.startsWith('<w:drawing><wp:anchor ') && x.includes('relativeHeight="5"'))).toBe(true)
    expect(document).not.toContain('fallback')

    // in the line, the group is one drawing
    const canvas = await rtf(`\\pard\\plain Text${group(sp({ fPseudoInline: 1 }))}\\par`)
    expect(canvas.drawn).toHaveLength(1)
    expect(canvas.drawn[0]).toContain('<wp:extent cx="3810000" cy="1270000"/>')
    expect(canvas.drawn[0]).toContain('<a:off x="2540000" y="635000"/><a:ext cx="1270000" cy="635000"/>')
    for (const word of ['Left', 'Right', 'Inner']) expect(canvas.drawn[0]).toContain(`>${word}</w:t>`)
  })

  test('a shape without text or picture is drawn, and its fallback is not read', async () => {
    const line = sp({ shapeType: 20, fFlipV: 1, lineEndArrowhead: 1 })
    const free = sp({ shapeType: 0, geoRight: 100, geoBottom: 100, pVertices: '8;3;(0,100);(50,0);(100,100)', pSegmentInfo: '2;3;16384;2;32768' })
    const { drawn, document } = await rtf(`\\pard\\plain Text{\\shp{\\*\\shpinst${place}${line}}{\\shprslt\\pard fallback\\par}}{\\shp{\\*\\shpinst${place}${free}}}\\par`)
    expect(drawn).toHaveLength(2)
    expect(drawn[0]).toContain('<a:xfrm flipV="1">')
    expect(drawn[0]).toContain('prst="line"')
    expect(drawn[1]).toContain('<a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:lnTo><a:pt x="50" y="0"/></a:lnTo>')
    expect(document).not.toContain('fallback')
  })

  test('the text boxes and simple shapes of Word 6/95 drawing objects (#814)', async () => {
    const boxed = String.raw`{\*\do\dobxcolumn\dobypara\dodhgt1\dptxbx\dptxbxmar100{\dptxbxtext\pard Reference 125\par}\dpx5000\dpy0\dpxsize3000\dpysize600\dpfillfgcr255\dpfillfgcg255\dpfillfgcb255\dpfillpat1\dplinew15}`
    const line = String.raw`{\*\do\dobxpage\dobypage\dodhgt2\dpline\dpptx0\dppty500\dpptx1000\dppty0\dpx100\dpy200\dpxsize1000\dpysize500\dplinecor255\dplinew30}`
    const oval = String.raw`{\*\do\dobxmargin\dobymargin\dpellipse\dpx0\dpy0\dpxsize500\dpysize500\dpfillpat1\dpfillfgcg255\dplinehollow}`
    const { drawn, document } = await rtf(String.raw`Body text.` + boxed + line + oval + String.raw`\par`)
    expect(drawn).toHaveLength(3)
    expect(drawn[0]).toContain('>Reference 125</w:t>')
    expect(drawn[0]).toContain('<wp:positionH relativeFrom="column"><wp:posOffset>3175000</wp:posOffset>')
    expect(drawn[0]).toContain('lIns="63500"')
    expect(drawn[1]).toContain('<a:xfrm flipV="1">')
    expect(drawn[1]).toContain('relativeFrom="page"><wp:posOffset>63500<')
    expect(drawn[1]).toContain('<a:srgbClr val="FF0000"/>')
    expect(drawn[2]).toContain('prst="ellipse"')
    expect(drawn[2]).toContain('<a:srgbClr val="00FF00"/>')
    expect(drawn[2]).toContain('<a:ln><a:noFill/></a:ln>')
    expect(document).toContain('Body text.')

    // where a \shp stands for it, the copy in \shprslt is not read
    const both = await rtf(`\\pard{\\shp{\\*\\shpinst${place}${sp({ shapeType: 202 })}{\\shptxt\\pard Once\\par}}{\\shprslt${boxed}}}\\par`)
    expect(both.drawn).toHaveLength(1)
    expect(both.document).not.toContain('Reference 125')
  })
})

describe('what stays as it was', () => {
  test('a picture frame without a readable picture, or a control, leaves its fallback to be read', async () => {
    for (const type of [75, 201]) {
      const { drawn, document } = await rtf(`\\pard{\\shp{\\*\\shpinst${place}${sp({ shapeType: type, fLine: 1 })}}{\\shprslt\\pard fallback\\par}}\\par`)
      expect(drawn).toHaveLength(0)
      expect(document).toContain('fallback')
    }
  })

  test('the alignment of a group does not center each of its shapes', async () => {
    const { drawn } = await convert({
      rect: [0, 0, 4000, 2000],
      space: [0, 0, 400, 200],
      tertiary: [[0x38f, 2], [0x390, 0]],
      kids: [{ rect: [0, 0, 100, 100] }, { rect: [200, 100, 400, 200] }],
    })
    expect(drawn).toHaveLength(2)
    expect(drawn[0]).toContain('<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset>')
    expect(drawn[1]).toContain('<wp:positionH relativeFrom="margin"><wp:posOffset>1270000</wp:posOffset>')
  })
})

/** how long `run` takes, in ms */
async function ms(run: () => unknown) {
  const t = performance.now()
  await run()
  return performance.now() - t
}

/** a freeform of `n` points, as RTF writes its properties */
const freeform = (n: number) => sp({ shapeType: 0, geoRight: 1000, geoBottom: 1000, pVertices: `8;${n};` + Array(n).fill('(1,2)').join(';'), pSegmentInfo: '2;3;16384;1;32768' })

describe('text that looks like a mark', () => {
  const said = 'hello %ID% and %ID% $& end'

  test('in a text box, alone and in a group, stays as it is typed (RTF)', async () => {
    const box = (at: string) => `{\\shp{\\*\\shpinst${at}${sp({ shapeType: 202 })}{\\shptxt\\pard ${said}\\par}}}`
    const rel = sp({ relLeft: 0, relTop: 0, relRight: 100, relBottom: 100 })
    const group = `{\\shpgrp{\\*\\shpinst${place}${sp({ groupLeft: 0, groupTop: 0, groupRight: 100, groupBottom: 100, fPseudoInline: 1 })}${box(rel)}}}`
    const { drawn } = await rtf(`\\pard A${box(place)}${group}B\\par`)
    expect(drawn).toHaveLength(2)
    for (const x of drawn) expect(x).toContain(`>${said.replace('&', '&amp;')}</w:t>`)
  })

  test('in a text box, alone and in a canvas, stays as it is typed (DOC)', async () => {
    const d = new DocBuilder()
    const id = d.textbox(said)
    const other = d.textbox(said)
    d.p([d.shape({ spt: 202, rect: RECT, props: [[0x80, id]] }), d.shape({ rect: RECT, space: [0, 0, 100, 100], tertiary: [[0x53f, on(0)]], kids: [{ spt: 202, rect: [0, 0, 100, 100], props: [[0x80, other]] }] })])
    const drawn = drawings((await parts(d)).document)
    expect(drawn).toHaveLength(2)
    for (const x of drawn) expect(x).toContain(`>${said.replace('&', '&amp;')}</w:t>`)
  })
})

describe('what a file can make the converter do', () => {
  test('a text box whose text names its own box is written once', async () => {
    const d = new DocBuilder()
    const id = 0x10000
    const self = () => d.inlineShape({ spt: 202, props: [[0x80, id]] }, [1440, 720])
    d.textbox([{ text: 'inside' }, ...Array.from({ length: 8 }, self)])
    d.p([self()])
    const { document } = await parts(d)
    expect(document.split('>inside</w:t>')).toHaveLength(2)
  })

  test('forty linked boxes all show their text', async () => {
    const d = new DocBuilder()
    const text = 'a long chain of boxes. '.repeat(400)
    const t = d.textbox(text)
    d.p(Array.from({ length: 40 }, (_, k) => d.shape({ spt: 202, rect: RECT, props: [[0x80, t + k]] })))
    expect((await parts(d)).document.split(text)).toHaveLength(41)
  })

  test('a shape with many anchors is drawn at each', async () => {
    const d = new DocBuilder()
    const points = array(4, [[0, 0, 0, 0], [100, 0, 100, 0]])
    const first = d.shape({ spt: 0, rect: RECT, props: [[0x142, 1000], [0x143, 1000]], complex: [[0x145, points], [0x146, array(2, [u16(0x4000), u16(1), u16(0x8000)])]] })
    d.p([first, ...Array.from({ length: 11 }, () => ({ text: '\u0008', c: [0x55, 0x08, 1], anchorOf: 1026 }))])
    const drawn = drawings((await parts(d)).document)
    expect(drawn).toHaveLength(12)
    for (const x of drawn) expect(x).toContain('<a:custGeom>')
  })

  test('copies of one large shape, past a bound, are plain boxes', async () => {
    const points = array(4, Array.from({ length: 8000 }, () => [1, 0, 2, 0]))
    const free = { spt: 0, props: [[0x142, 1000], [0x143, 1000]] as [number, number][], complex: [[0x145, points], [0x146, array(2, [u16(0x4000), u16(7999), u16(0x8000)])]] as [number, number[]][] }
    const d = new DocBuilder()
    const inline = d.inlineShape(free, [1440, 720])
    d.p([d.shape({ ...free, rect: RECT }), ...Array.from({ length: 200 }, () => ({ text: '\u0008', c: [0x55, 0x08, 1], anchorOf: 1026 }))])
    d.p(Array(200).fill(inline))
    const zip = await ZipArchive.open(new BlobSource(await docToDocx(Cfb.open(d.build()))))
    const document = new TextDecoder().decode(await zip.bytes('word/document.xml'))
    expect(drawings(document)).toHaveLength(401)
    // (about 400 KB each: all 402 would be some 160 MB)
    expect(document.length).toBeLessThan(16e6)
    expect(document).toContain('<a:custGeom>')
    expect(document).toContain('prst="rect"')
  })

  test('copies of a shape that cannot be seen are bounded by what they read', async () => {
    const file = (n: number) => {
      const points = array(4, Array.from({ length: n }, () => [1, 0, 2, 0]))
      // (no fill and no line: a freeform that writes nothing)
      const free = { spt: 0, props: [[0x1bf, off(4)], [0x1ff, off(3)]] as [number, number][], complex: [[0x145, points], [0x146, array(2, [u16(0x4000), u16(n - 1), u16(0x8000)])]] as [number, number[]][] }
      const d = new DocBuilder()
      d.p([d.shape({ ...free, rect: RECT }), ...Array.from({ length: 2000 }, () => ({ text: '\u0008', c: [0x55, 0x08, 1], anchorOf: 1026 }))])
      d.p(Array(2000).fill(d.inlineShape(free, [1440, 720])))
      return d.build()
    }
    const [few, many] = [file(4), file(8000)]
    const read = (b: Uint8Array) => () => docToDocx(Cfb.open(b))
    await read(few)()
    const small = await ms(read(few))
    expect(await ms(read(many))).toBeLessThan(small * 5 + 700)
  }, 60000)

  test('copies of one long text, past a bound, are empty boxes', async () => {
    const d = new DocBuilder()
    const id = d.textbox('y'.repeat(200_000))
    d.p(Array.from({ length: 600 }, () => d.shape({ spt: 202, rect: RECT, props: [[0x80, id]] })))
    const zip = await ZipArchive.open(new BlobSource(await docToDocx(Cfb.open(d.build()))))
    const document = new TextDecoder().decode(await zip.bytes('word/document.xml'))
    expect(drawings(document)).toHaveLength(600)
    // (unbounded: 120 million characters)
    expect(document.length).toBeLessThan(40e6)
    expect(document).toContain('y'.repeat(200_000))
  }, 60000)

  test('a group of many shapes reads its own properties once (RTF)', async () => {
    const rel = sp({ shapeType: 1, relLeft: 0, relTop: 0, relRight: 10, relBottom: 10 })
    const space = sp({ groupLeft: 0, groupTop: 0, groupRight: 100, groupBottom: 100 })
    const file = (points: number) => `{\\rtf1 \\pard A{\\shpgrp{\\*\\shpinst${place}${space}${freeform(points)}${`{\\shp{\\*\\shpinst${rel}}}`.repeat(1000)}}}B\\par}`
    const convertRtf = (points: number) => () => rtfToDocx(new TextEncoder().encode(file(points)))
    await convertRtf(10)()
    const small = await ms(convertRtf(10))
    expect(await ms(convertRtf(20000))).toBeLessThan(small * 5 + 700)
  }, 60000)

  test('a shape with many fallbacks reads its properties once (RTF)', async () => {
    const file = (points: number) => `{\\rtf1 \\pard A{\\shp{\\*\\shpinst${place}${freeform(points)}}${'{\\shprslt x}'.repeat(1000)}}B\\par}`
    const convertRtf = (points: number) => () => rtfToDocx(new TextEncoder().encode(file(points)))
    await convertRtf(10)()
    const small = await ms(convertRtf(10))
    expect(await ms(convertRtf(20000))).toBeLessThan(small * 5 + 700)
  }, 60000)
})

describe('shapes of no text take no room in the view', () => {
  const rule = sp({ shapeType: 20 })
  const frame = sp({ shapeType: 1, fFilled: 0 })
  const boxes = (xml: string) => drawings(xml).filter((x) => x.includes('<wps:txbx')).length

  test('RTF: a form keeps its frame, fields and lines in the document, none as a box', async () => {
    const shp = (props: string, wr: string) => `{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright9000\\shpbottom7000\\shpbxcolumn\\shpbypara${wr}${props}}}`
    const rel = sp({ relLeft: 0, relTop: 0, relRight: 100, relBottom: 100 })
    const space = sp({ groupLeft: 0, groupTop: 0, groupRight: 100, groupBottom: 100, fPseudoInline: 1 })
    const group = `{\\shpgrp{\\*\\shpinst\\shpleft0\\shptop0\\shpright3000\\shpbottom1000${space}{\\shp{\\*\\shpinst${frame}${rel}}}}}`
    const old = String.raw`{\*\do\dobxcolumn\dobypara\dprect\dpx0\dpy0\dpxsize9000\dpysize300}`
    const { drawn, document, meta } = await rtf(`\\pard ${shp(frame, '\\shpwr3')}Details\\par\\pard ${shp(frame, '\\shpwr2')}${shp(rule, '\\shpwr1')}${old}Name:${group}\\par`)
    expect(drawn).toHaveLength(5)
    expect(document).not.toContain('<wps:txbx')
    expect(meta).toBeDefined()
  })

  test('DOC: a canvas in the line holds a box only for what has text or a picture', async () => {
    const canvas = (kids: ShapeSpec[]): ShapeSpec => ({ rect: [0, 0, 4000, 2000], space: [0, 0, 400, 200], tertiary: [[0x53f, on(0)]], kids })
    const plain: ShapeSpec[] = [{ spt: 1, rect: [0, 0, 100, 100] }, { spt: 3, rect: [200, 100, 400, 200] }]
    const none = await convert(canvas(plain))
    expect(none.drawn).toHaveLength(1)
    expect(boxes(none.document)).toBe(0)
    expect(JSON.stringify(none.paras)).not.toContain('"t":"box"')

    const d = new DocBuilder()
    d.p([d.shape(canvas([...plain, { spt: 202, rect: [0, 100, 100, 200], props: [[0x80, d.textbox('label')]] }]))])
    const some = await parts(d)
    expect(some.document.split('<wps:txbx')).toHaveLength(2)
    expect(JSON.stringify(some.paras)).toContain('"t":"box"')
  })
})

describe('a group in the line that is turned or flipped', () => {
  test('RTF', async () => {
    const rel = sp({ shapeType: 1, relLeft: 0, relTop: 0, relRight: 100, relBottom: 100 })
    const space = sp({ groupLeft: 0, groupTop: 0, groupRight: 100, groupBottom: 100, fPseudoInline: 1, rotation: 5898240, fFlipH: 1 })
    const { drawn } = await rtf(`\\pard A{\\shpgrp{\\*\\shpinst\\shpleft0\\shptop0\\shpright1000\\shpbottom2000${space}{\\shp{\\*\\shpinst${rel}}}}}B\\par`)
    // (the file has the turned box, 1000 by 2000 twips)
    expect(drawn[0]).toContain('<wp:extent cx="1270000" cy="635000"/>')
    expect(drawn[0]).toContain('<wpg:grpSpPr><a:xfrm rot="16200000" flipH="1">')
    expect(drawn[0]).toContain('<a:chExt cx="1270000" cy="635000"/>')
  })

  test('DOC', async () => {
    const { drawn } = await convert({ rect: [0, 0, 1000, 2000], space: [0, 0, 100, 100], flags: 0x80, props: [[0x0004, 90 << 16]], tertiary: [[0x53f, on(0)]], kids: [{ spt: 1, rect: [0, 0, 100, 100] }] })
    expect(drawn[0]).toContain('<wp:extent cx="1270000" cy="635000"/>')
    expect(drawn[0]).toContain('<wpg:grpSpPr><a:xfrm rot="16200000" flipV="1">')
    expect(drawn[0]).toContain('<a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>')
  })
})

describe('the gray colors of Word 6/95 drawing objects', () => {
  test('are read, in half percents', async () => {
    const { drawn } = await rtf(String.raw`Text{\*\do\dobxcolumn\dobypara\dprect\dpx0\dpy0\dpxsize900\dpysize300\dpfillfggray50\dpfillbggray0\dpfillpat1\dplinegray100}\par`)
    expect(drawn[0]).toContain('<a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill>')
    expect(drawn[0]).toContain('<a:srgbClr val="808080"/></a:solidFill>')
  })
})

describe('the look of a shape is read by one rule in DOC and RTF (#833)', () => {
  const doc: ShapeSpec[] = [
    { spt: 13, rect: RECT, flags: 0x80, props: [[0x04, 30 << 16], [0x180, 7], [0x181, 0x0000ff], [0x183, 0xff0000], [0x18b, 90 << 16], [0x18c, 100], [0x1bf, on(4, 5)]] },
    { spt: 75, rect: RECT, png: PNG, props: [[0x13f, on(2)], [0x109, 13107]] },
    { spt: 75, rect: RECT, png: PNG, props: [[0x13f, on(1, 2)]] },
    { spt: 1, rect: RECT, props: [[0x180, 5], [0x181, 0x0000ff], [0x183, 0xff0000], [0x18c, 100], [0x18d, 0x4000], [0x18e, 0x8000], [0x18f, 0xc000], [0x190, 0x10000]] },
  ]
  const check = (drawn: string[]) => {
    expect(drawn[0]).toContain('<a:xfrm rot="19800000" flipV="1">')
    expect(drawn[0]).toContain('<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0" scaled="1"/>')
    expect(drawn[1]).toContain('<a:grayscl/><a:lum bright="40000"/></a:blip>')
    expect(drawn[2]).toContain('<a:biLevel thresh="50000"/></a:blip>')
    expect(drawn[3]).toContain('<a:path path="rect"><a:fillToRect l="25000" t="50000" r="25000" b="0"/></a:path>')
  }

  test('DOC', async () => check((await convert(...doc)).drawn))

  test('RTF', async () => {
    const shp = (props: string) => `{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright2880\\shpbottom1440\\shpwr3${props}}}\\par `
    const pic = (more: Record<string, string | number>) => shp(sp({ shapeType: 75, ...more, pib: `{\\pict${PICT}}` }))
    const { drawn } = await rtf(
      shp(sp({ shapeType: 13, rotation: 30 << 16, fFlipV: 1, fillType: 7, fillColor: 0x0000ff, fillBackColor: 0xff0000, fillAngle: 90 << 16, fillFocus: 100, fUseShapeAnchor: 1 })) +
        pic({ pictureGray: 1, pictureBrightness: 13107 }) + pic({ pictureGray: 1, pictureBiLevel: 1 }) +
        shp(sp({ shapeType: 1, fillType: 5, fillColor: 0x0000ff, fillBackColor: 0xff0000, fillFocus: 100, fillToLeft: 0x4000, fillToTop: 0x8000, fillToRight: 0xc000, fillToBottom: 0x10000 })),
    )
    check(drawn)
  })
})

// The values are worked out from [MS-ODRAW] 2.2.2: red is the color, green the function, blue its parameter.
describe('a color made of another one of the shape', () => {
  // 51, 102, 153
  const of = (fn: number, param: number) => colorRef((0x100000f0 | (fn << 8) | (param << 16)) >>> 0, { scheme: [], fill: '336699' })

  test('0x10cc01f0: the fill color at 204 of 255', () => {
    expect(colorRef(0x10cc01f0, { scheme: [], fill: 'FFFFFF' })).toBe('CCCCCC')
    expect(colorRef(0x10cc01f0, { scheme: [], fill: '336699' })).toBe('29527A')
  })
  test('1 darkens: 255 leaves it, 0 is black', () => expect([of(1, 0xff), of(1, 0x80), of(1, 0)]).toEqual(['336699', '1A334D', '000000']))
  test('2 lightens: 255 leaves it, 0 is white', () => expect([of(2, 0xff), of(2, 0x80), of(2, 0)]).toEqual(['336699', '99B2CC', 'FFFFFF']))
  test('3 adds a gray', () => expect(of(3, 0x80)).toBe('B3E6FF'))
  test('4 takes a gray away', () => expect(of(4, 0x40)).toBe('002659'))
  test('5 takes it away from a gray', () => expect(of(5, 0x80)).toBe('4D1A00'))
  test('6 is nothing below the parameter and all from it on', () => expect(of(6, 0x66)).toBe('00FFFF'))
  test('0x20 inverts, after the function', () => expect([of(0x20, 0), of(0x21, 0xcc), of(0x23, 0x80)]).toEqual(['CC9966', 'D6AD85', '4C1900']))
  test('0x40 inverts the high bit, after the function; with 0x20 both are done', () => expect([of(0x40, 0), of(0x43, 0x80), of(0x60, 0)]).toEqual(['B3E619', '33667F', '4C19E6']))
  test('0x80 makes it gray, before the function', () => expect([of(0x80, 0), of(0x86, 0x60), of(0x81, 0)]).toEqual(['5D5D5D', '000000', '000000']))

  test('the colors it can be made of', () => {
    const colors = (more: [number, number][]) => shapeColors(new Props(new Map([[P.fillColor, 0x0000ff], [P.lineColor, 0x00ff00], [P.lineBackColor, 0x00ffff], [P.shadowColor, 0x332211], ...more].map(([k, value]) => [k, { value }]))))
    const back = (v: number, ...more: [number, number][]) => colors([[P.fillBackColor, v], ...more]).fillBack
    expect([0xf0, 0xf1, 0xf2, 0xf3, 0xf4, 0xf6, 0xf7].map((k) => back(0x10000000 | k))).toEqual(['FF0000', '00FF00', '00FF00', '112233', 'FF0000', 'FFFF00', 'FF0000'])
    // 0xF1 without a line is the fill's, 0xF7 without a fill the line's
    expect([back(0x100000f1, [P.lineBooleans, 0x80000]), back(0x100000f7, [P.fillBooleans, 0x100000])]).toEqual(['FF0000', '00FF00'])
    // any of them: the line and the shadow made of the fill, the fill of its back color, that of the line
    expect(colors([[P.lineColor, 0x108001f0], [P.shadowColor, 0x108002f0]])).toMatchObject({ line: '800000', shadow: 'FF7F7F' })
    expect(colors([[P.fillColor, 0x10cc01f5], [P.fillBackColor, 0x100000f2]])).toMatchObject({ fill: '00CC00', fillBack: '00FF00' })
    // of itself, or of each other: there is an end to it
    expect(colors([[P.fillColor, 0x108001f0], [P.lineColor, 0x100000f6], [P.lineBackColor, 0x100000f2]])).toMatchObject({ fill: '808080', line: '000000', lineBack: 'FFFFFF' })
    // a system color, changed too; one to be ignored is the default
    expect([back(0x1000000d), back(0x1080020d), back(0xff0000ff)]).toEqual(['000080', '7F7FBF', 'FFFFFF'])
  })

  test('in a DOC and in an RTF', async () => {
    const red = '<a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="CC0000"/></a:gs>'
    const doc = await convert({ spt: 1, rect: RECT, props: [[0x180, 7], [0x181, 0x0000ff], [0x183, 0x10cc01f0], [0x18c, 100], [0x1c0, 0x108001f0]] })
    const text = await rtf(`{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright2880\\shpbottom1440\\shpwr3${sp({ shapeType: 1, fillType: 7, fillColor: 0x0000ff, fillBackColor: 0x10cc01f0, fillFocus: 100, lineColor: 0x108001f0 })}}}\\par `)
    for (const { drawn } of [doc, text]) {
      expect(drawn[0]).toContain(red)
      expect(drawn[0]).toMatch(/<a:ln [^>]*><a:solidFill><a:srgbClr val="800000"\/>/)
    }
  })
})

describe('freeforms without segment information (#1164)', () => {
  const points = (...p: [number, number][]) => `8;${p.length};${p.map(([x, y]) => `(${x},${y})`).join(';')}`
  const drawn = async (props: Record<string, string | number>) => (await rtf(`\\pard{\\shp{\\*\\shpinst${place}${sp({ shapeType: 0, geoRight: 100, geoBottom: 100, ...props })}}}\\par`)).drawn[0]
  const at = (tag: string, x: number, y: number) => `<a:${tag}><a:pt x="${x}" y="${y}"/></a:${tag}>`

  test('are straight lines through the points, closed unless the shape says its path is open', async () => {
    const open = await drawn({ shapePath: 0, pVertices: points([0, 100], [50, 0], [100, 100]) })
    expect(open).toContain(at('moveTo', 0, 100) + at('lnTo', 50, 0) + at('lnTo', 100, 100) + '</a:path>')
    const unsaid = await drawn({ pVertices: points([0, 100], [50, 0], [100, 100]) })
    expect(unsaid).toContain(at('lnTo', 100, 100) + '<a:close/></a:path>')
    const five = await drawn({ pVertices: points([0, 0], [100, 0], [100, 100], [0, 100], [0, 0]) })
    expect(five).toContain(at('moveTo', 0, 0) + at('lnTo', 100, 0) + at('lnTo', 100, 100) + at('lnTo', 0, 100) + at('lnTo', 0, 0) + '<a:close/></a:path>')
    expect(five).not.toContain('cubicBezTo')
    expect(five).not.toContain('<a:noFill/></wps:spPr>')
  })

  test('are curves, or closed, where the shape says that of its path', async () => {
    const curve = await drawn({ shapePath: 2, pVertices: points([0, 0], [30, 0], [60, 0], [100, 100]) })
    expect(curve).toContain('<a:cubicBezTo>')
    const shut = await drawn({ shapePath: 1, pVertices: points([0, 100], [50, 0], [100, 100]) })
    expect(shut).toContain(at('lnTo', 100, 100) + '<a:close/></a:path>')
  })
})

describe('the shapes newer than the format, as Word writes them (#1549)', () => {
  const star = '8;4;(500,1000);(0,300);(500,200);(1000,300)'
  const path = { geoRight: 1000, geoBottom: 1000, pSegmentInfo: '2;4;16384;3;24577;32768' }
  const shp = (props: Record<string, string | number>, more = '') => `{\\shp{\\*\\shpinst${place}${sp(props)}${more}}}`
  const drawn = async (props: Record<string, string | number>, more?: string) => (await rtf(`\\pard${shp(props, more)}\\par`)).drawn[0]
  const start = '<a:moveTo><a:pt x="500" y="1000"/></a:moveTo><a:lnTo><a:pt x="0" y="300"/></a:lnTo><a:lnTo><a:pt x="500" y="200"/></a:lnTo><a:lnTo><a:pt x="1000" y="300"/></a:lnTo><a:close/>'

  test('are drawn from their vertices, under the name Word gives these', async () => {
    for (const shapeType of [0, 100]) expect(await drawn({ shapeType, ...path, pVerticies: star })).toContain(start)
    // (and under the name the format has for them)
    expect(await drawn({ shapeType: 0, ...path, pVertices: star })).toContain(start)
  })

  test('turned, flipped and with a text', async () => {
    const x = await drawn({ shapeType: 0, rotation: 1966080, fFlipH: 1, ...path, pVerticies: star }, '{\\shptxt\\pard Inside\\par}')
    expect(x).toContain(start)
    expect(x).toContain('<a:xfrm rot="19800000" flipH="1">')
    expect(x).toContain('>Inside</w:t>')
  })

  test('in a group, where flips have names of their own', async () => {
    const at = { relLeft: 0, relTop: 0, relRight: 100, relBottom: 100 }
    const kid = (flip: Record<string, number>) => `{\\shp{\\*\\shpinst${sp({ ...at, ...flip, shapeType: 0, ...path, pVerticies: star })}}}`
    const group = `{\\shpgrp{\\*\\shpinst${place}${sp({ groupLeft: 0, groupTop: 0, groupRight: 200, groupBottom: 100 })}${kid({ fRelFlipH: 1 })}${kid({ fRelFlipV: 1 })}${kid({ fRelFlipH: 0 })}}}`
    const out = (await rtf(`\\pard${group}\\par`)).drawn
    for (const x of out) expect(x).toContain(start)
    expect(out.map((x) => /<a:xfrm([^>]*)>/.exec(x)![1])).toEqual([' flipH="1"', ' flipV="1"', ''])
  })

  test('guides and the text rectangle, which Word writes as bytes', async () => {
    // one guide: 700; the text from (100, 200) to (900, guide 0)
    const x = await drawn({ shapeType: 0, ...path, pVerticies: star, pGuides: '8;1;0100010008000000bc0200000000', pInscribe: '16;1;01000100100064000000c80000008403000000000080' })
    expect(x).toContain('<a:gd name="il" fmla="*/ w 2160 21600"/><a:gd name="it" fmla="*/ h 4320 21600"/><a:gd name="ir" fmla="*/ w 19440 21600"/><a:gd name="ib" fmla="*/ h 15120 21600"/>')
  })

  test('the text stands where that of the preset does which Word names beside the outline', async () => {
    const shape = '<wps:wsp><wps:spPr><a:prstGeom prst="frame"><a:avLst><a:gd name="adj1" fmla="val 25000"/></a:avLst></a:prstGeom></wps:spPr></wps:wsp>'
    const zip = hex(new Uint8Array(await (await writeZip(new Map([['drs/e2oDoc.xml', shape]]))).arrayBuffer()))
    // (in lines, as Word breaks its bytes)
    const blob = (text: string) => `{\\sp{\\sn metroBlob}{\\sv {\\*\\svb ${text.replace(/.{128}/g, '$&\r\n')}}}}`
    const insets = async (more: string) => [...(await drawn({ shapeType: 0, ...path, pVerticies: star }, more)).matchAll(/fmla="\*\/ [wh] (\d+) 21600"/g)].map((m) => Number(m[1]))
    // (of a frame 3000 by 1500 twips: a quarter of its height on each side)
    expect(await insets(blob(zip))).toEqual([2700, 5400, 18900, 16200])
    for (const other of ['', blob(zip.slice(0, 80)), blob('xyz'), `{\\sp{\\sn other}{\\sv {\\*\\svb ${zip}}}}`]) expect(await insets(other)).toEqual([])
  })

  test('adjust values below 0 are read', async () => {
    // (the point of a callout to the left of it)
    const of = async (v: number) => /name="adj1" fmla="val (-?\d+)"/.exec(await drawn({ shapeType: 61, adjustValue: v, adjust2Value: -4000 }))![1]
    expect(await of(-10800)).toBe('-100000')
    const second = (await drawn({ shapeType: 61, adjustValue: 1400, adjust2Value: -10800 })).match(/name="adj2" fmla="val (-?\d+)"/)![1]
    expect(second).toBe('-100000')
  })

  test('the save says so when one cannot be drawn', async () => {
    const lost = async (body: string) => (await convertRtf(new TextEncoder().encode(`{\\rtf1\\pard x${body}\\par}`))).lost
    expect(await lost(shp({ shapeType: 0, ...path, pVerticies: star }))).toBeUndefined()
    // a control without its picture, and vertices that cannot be read
    expect(await lost(shp({ shapeType: 0, ...path, pVerticies: '3;1;x' }))).toContain('drawings')
    expect(await lost(shp({ shapeType: 201 }))).toContain('drawings')
    // an object of the time before shapes, of a kind that is not drawn
    expect(await lost(String.raw`{\*\do\dobxcolumn\dobypara\dparc\dpx0\dpy0\dpxsize900\dpysize900}`)).toContain('drawings')
    // what shows nothing in Word, or stands there as its fallback, is not missed
    expect(await lost(shp({ shapeType: 0 }))).toBeUndefined()
    expect(await lost(shp({ shapeType: 201, fHidden: 1 }))).toBeUndefined()
    expect(await lost(`{\\shp{\\*\\shpinst${place}${sp({ shapeType: 201 })}}{\\shprslt\\pard y\\par}}`)).toBeUndefined()
  })
})
