/**
 * A file in the strict form of Open XML writes percentages with their sign (`val="90%"`, ECMA-376-1 22.9.2.9), where
 * others have thousandths of a percent: both are read as the same, and an edit writes those of the file's own form.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { compact, startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Paragraph } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import type { LayoutInfo, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DEFAULT_THEME } from '../src/core/theme'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { readChart } from '../src/core/xlsx/chart'
import { parseXml } from '../src/core/xml'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { geom, picture, redBlue } from './shapes-fixtures'

/** the attributes of these elements that are percentages, in thousandths of a percent in an ordinary file */
const PARTS: Record<string, string> = {
  spcPct: 'val', buSzPct: 'val', alpha: 'val', lumMod: 'val', normAutofit: 'fontScale|lnSpcReduction', srcRect: 'l|t|r|b', fillRect: 'l|t|r|b', fillToRect: 'l|t|r|b', tileRect: 'l|t|r|b',
  gs: 'pos', tile: 'sx|sy', outerShdw: 'sx|sy', alphaModFix: 'amt', rPr: 'baseline', endParaRPr: 'baseline', ds: 'd|sp', miter: 'lim',
}
const percents = (xml: string, to: (v: string) => string) =>
  xml.replace(/<a:(\w+)\b[^>]*>/g, (tag, name: string) => (PARTS[name] ? tag.replace(new RegExp(` (${PARTS[name]})="([^"]*)"`, 'g'), (_, k, v) => ` ${k}="${to(v)}"`) : tag))
/** a part as a program that writes the strict form has it: its namespaces, and the sign */
const strict = (xml: string) =>
  percents(xml, (v) => `${Number(v) / 1000}%`)
    .replace(/http:\/\/schemas\.openxmlformats\.org\/(officeDocument|drawingml|presentationml|wordprocessingml)\/2006\//g, 'http://purl.oclc.org/ooxml/$1/')
    .replace(/(<c:(?:gapWidth|overlap|holeSize|bubbleScale|secondPieSize|gapDepth|depthPercent|hPercent) val="-?\d+)"/g, '$1%"')
    .replace(/(<wp14:pct\w+>)(-?\d+)</g, (_, a, v) => `${a}${Number(v) / 1000}%<`)
const everyPart = (z: Record<string, Uint8Array>, f: (xml: string) => string) =>
  Object.fromEntries(Object.entries(z).map(([n, b]) => [n, /\.(xml|rels)$/.test(n) && n !== '[Content_Types].xml' ? strToU8(f(strFromU8(b))) : b]))

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml'
const xfrm = (x: number, y: number, w: number, h: number) => `<a:xfrm><a:off x="${x * 9525}" y="${y * 9525}"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm>`
const sp = (id: number, x: number, look: string, text = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, 100, 200, 200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}</p:spPr>${text}</p:sp>`
const red = '<a:srgbClr val="FF0000"/>'
const stops = `<a:gsLst><a:gs pos="0">${red}</a:gs><a:gs pos="30000"><a:schemeClr val="accent1"><a:lumMod val="75000"/><a:alpha val="50000"/></a:schemeClr></a:gs><a:gs pos="100000">${red}</a:gs></a:gsLst>`
const TEXT =
  `<p:txBody><a:bodyPr><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL="285750" indent="-285750"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="50000"/></a:spcBef><a:spcAft><a:spcPct val="25000"/></a:spcAft>` +
  `<a:buSzPct val="150000"/><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US" sz="2800"/><a:t>mc</a:t></a:r><a:r><a:rPr lang="en-US" sz="2800" baseline="30000"/><a:t>2</a:t></a:r></a:p></p:txBody>`
const SHAPES =
  sp(50, 20, '', TEXT) +
  sp(51, 240, `<a:gradFill>${stops}<a:path path="circle"><a:fillToRect l="20000" t="30000" r="80000" b="70000"/></a:path><a:tileRect l="-50000"/></a:gradFill><a:ln w="38100"><a:solidFill>${red}</a:solidFill><a:custDash><a:ds d="300000" sp="100000"/></a:custDash><a:miter lim="800000"/></a:ln>`) +
  sp(52, 460, '<a:blipFill><a:blip r:embed="rId99"/><a:tile tx="0" ty="0" sx="50000" sy="25000" flip="none" algn="tl"/></a:blipFill>') +
  `<p:pic><p:nvPicPr><p:cNvPr id="53" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId99"><a:alphaModFix amt="40000"/></a:blip><a:srcRect l="25000" t="10000" r="25000" b="10000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr>${xfrm(680, 100, 200, 200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" sx="105000" sy="90000">${red}</a:outerShdw></a:effectLst></p:spPr></p:pic>`
const PNG = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'))

/** a deck whose first slide has the layout *Title and Content* and these shapes, in the strict form or the ordinary one */
function deck(shapes: string, form: (xml: string) => string = (xml) => xml): Blob {
  const z: Record<string, Uint8Array> = { ...SAMPLE, 'ppt/media/one.png': PNG }
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  const s = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(`${s.slice(0, s.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${shapes}${s.slice(s.indexOf('</p:spTree>'))}`)
  z[rels] = strToU8(strFromU8(z[rels]).replace(/slideLayout\d+\.xml/, 'slideLayout2.xml').replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/one.png"/></Relationships>'))
  return new Blob([zipSync(everyPart(z, form)) as Uint8Array<ArrayBuffer>])
}
async function open(file: Blob) {
  const engine = new Engine(() => undefined)
  await engine.open(file, { name: 'a.pptx' })
  const call = (method: string, ...args: unknown[]) => engine.call(method as never, args as never) as Promise<any>
  const save = async () => (await call('save')) as Blob
  return { call, save, slide: async () => strFromU8(unzipSync(new Uint8Array(await (await save()).arrayBuffer()))[SLIDE]) }
}
/** a slide's elements without the marks and the references of their source, which are of this copy of the file */
const look = (m: SlideModel) => JSON.parse(JSON.stringify(m.els, (k, v) => (['rp', 'key', 'sig', 'k', 'src'].includes(k) ? undefined : v)))
/** a slide with its percentages all said as thousandths of a percent: what the two forms have in common */
const same = (xml: string) => percents(xml.replace(/ xmlns(:\w+)?="[^"]*"/g, ''), (v) => (v.endsWith('%') ? String(Math.round(Number(v.slice(0, -1)) * 1000)) : v))

describe('a presentation', () => {
  test('in the strict form looks as the ordinary one', async () => {
    const plain = look((await (await open(deck(SHAPES))).call('pptx.slide', 0)) as SlideModel)
    const signed = look((await (await open(deck(SHAPES, strict))).call('pptx.slide', 0)) as SlideModel)
    expect(signed).toEqual(plain)
    // (and that is what the file says)
    const [text, , tiled, pic] = signed
    expect(text.text).toMatchObject({ fontScale: 0.625, lnReduce: 0.2 })
    expect(text.text.paras[0].runs[1].baseline).toBe(30)
    expect(tiled.fill.tiling).toMatchObject({ sx: 0.5, sy: 0.25 })
    expect(pic.crop).toEqual([0.25, 0.1, 0.25, 0.1])
  })

  /** what each of the operations of the editor that writes a percentage makes of it, in a deck of this form */
  async function edited(form?: (xml: string) => string) {
    const d = await open(deck(SHAPES + sp(54, 20, '', '<p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:t>one</a:t></a:r></a:p></p:txBody>'), form))
    const before = await d.slide()
    await d.call('pptx.shapes', 0, [{ op: 'format', top: 54, set: { baseline: -25 }, para: { lnPct: 1.5 } }])
    await d.call('pptx.setText', 0, 50, [{ k: 0, lnPct: 1.15, runs: [{ text: 'mc', src: [0, 0] }, { text: '3', src: [0, 1], set: { baseline: 40 } }] }], undefined, true, { shrink: [0.7, 0.1] })
    const xml = await d.slide()
    const again = await open(await d.save())
    const shown = look((await d.call('pptx.slide', 0)) as SlideModel)
    expect(look((await again.call('pptx.slide', 0)) as SlideModel)).toEqual(shown)
    await d.call('pptx.undo', false)
    await d.call('pptx.undo', false)
    expect(await d.slide()).toBe(before)
    return { xml, shown }
  }

  test('is edited in its own form: line spacing, a raised text, the scale of a text that shrinks', async () => {
    const [plain, signed] = [await edited(), await edited(strict)]
    for (const s of ['<a:spcPct val="150%"/>', 'baseline="-25%"', '<a:spcPct val="115%"/>', 'baseline="40%"', '<a:normAutofit fontScale="70%" lnSpcReduction="10%"/>']) expect(signed.xml).toContain(s)
    for (const s of ['<a:spcPct val="150000"/>', 'baseline="-25000"', '<a:spcPct val="115000"/>', 'baseline="40000"', '<a:normAutofit fontScale="70000" lnSpcReduction="10000"/>']) expect(plain.xml).toContain(s)
    // (no other attribute differs, and both look the same)
    expect(same(signed.xml)).toBe(same(plain.xml))
    expect(signed.shown).toEqual(plain.shown)
  })

  test('is edited in its own form: the crop of a picture for its place in another layout', async () => {
    const shape = (crop: string) => `<p:pic><p:nvPicPr><p:cNvPr id="50" name="P"/><p:cNvPicPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId99"/>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
    const cropped = async (crop: string, form?: (xml: string) => string) => {
      const d = await open(deck(shape(crop), form))
      const { layouts } = (await d.call('pptx.layouts', 0)) as { layouts: LayoutInfo[] }
      await d.call('pptx.shapes', 0, [{ op: 'layout', layout: layouts.find((l) => l.type === 'picTx')!.path }])
      return /<a:srcRect[^>]*>/.exec(await d.slide())![0]
    }
    expect(await cropped('')).toBe('<a:srcRect t="12500" b="12500"/>')
    expect(await cropped('', strict)).toBe('<a:srcRect t="12.5%" b="12.5%"/>')
    // (a crop by hand is added to)
    const [plain, signed] = [await cropped('<a:srcRect l="20000" r="5000"/>'), await cropped('<a:srcRect l="20000" r="5000"/>', strict)]
    expect(signed).toContain('l="20%"')
    expect(same(signed)).toBe(plain)
  })

  test('in the strict form is one document for all who share it, also for one who joins later', async () => {
    const hub = new CollabHub()
    const file = deck(SHAPES, strict)
    const join = async (src: Blob, base = 0) => {
      const client = await DocumentClient.open(src, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'u' }, base })
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await Bun.sleep(5)
      expect(collab.status).toBe('live')
      return { client, collab }
    }
    const [a, b] = [await join(file), await join(file)]
    await a.client.call('pptx.shapes', 0, [{ op: 'format', top: 50, set: { baseline: 30 }, para: { lnPct: 1.5 } }])
    for (let i = 0; i < 300 && !(b.collab.session.rev === 1 && a.collab.pending === 0); i++) await Bun.sleep(5)
    await Promise.all([a, b].map((c) => c.collab.session.idle()))
    const server = await DocumentClient.open(file, { worker: false })
    const snap = await compact(server, { batches: hub.rooms.get('r')!.log })
    const held = (await server.call('save')) as Blob
    expect(hub.snapshot('r', snap)).toBe(true)
    const c = await join(held, snap.seq)
    const digests = await Promise.all([a, b, c].map((x) => x.client.direct('collab.digest')))
    expect(digests[0]).toBeTruthy()
    expect(new Set(digests).size).toBe(1)
    for (const x of [a, b, c]) (x.collab.close(), x.client.destroy())
    server.destroy()
  })
})

describe('a chart', () => {
  const pts = (xs: number[]) => `<c:ptCount val="${xs.length}"/>${xs.map((x, i) => `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`).join('')}`
  const ser = (spPr = '') => `<c:ser><c:idx val="0"/><c:order val="0"/>${spPr}<c:val><c:numLit>${pts([3, 5, 4])}</c:numLit></c:val><c:bubbleSize><c:numLit>${pts([3, 5, 4])}</c:numLit></c:bubbleSize></c:ser>`
  const axes = '<c:axId val="1"/><c:axId val="2"/>'
  const chart = (plot: string, view = '') =>
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${view}<c:plotArea>${plot}<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
  const read = (xml: string) => readChart(parseXml(xml), { theme: DEFAULT_THEME, date1904: false, read: async () => null })
  const shaded = `<c:spPr><a:gradFill>${stops}<a:lin ang="0"/></a:gradFill></c:spPr>`

  test.each([
    ['bars, their gaps and colors', chart(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(shaded)}<c:gapWidth val="50"/><c:overlap val="-20"/>${axes}</c:barChart>`), { gapWidth: 50, overlap: -20 }],
    ['a ring', chart(`<c:doughnutChart>${ser()}<c:holeSize val="75"/></c:doughnutChart>`), { holeSize: 75 }],
    ['bubbles', chart(`<c:bubbleChart>${ser()}<c:bubbleScale val="40"/>${axes}</c:bubbleChart>`), { bubbleScale: 40 }],
    ['a pie with a second one', chart(`<c:ofPieChart><c:ofPieType val="pie"/>${ser()}<c:gapWidth val="60"/><c:secondPieSize val="35"/></c:ofPieChart>`), { gapWidth: 60 }],
    ['bars in depth', chart(`<c:bar3DChart><c:barDir val="col"/><c:grouping val="standard"/>${ser()}<c:gapDepth val="30"/>${axes}</c:bar3DChart>`, '<c:view3D><c:hPercent val="45"/><c:depthPercent val="300"/></c:view3D>'), { gapDepth: 30 }],
    ['up and down bars', chart(`<c:lineChart><c:grouping val="standard"/>${ser()}<c:upDownBars><c:gapWidth val="80"/></c:upDownBars>${axes}</c:lineChart>`), {}],
  ])('of a strict file is the ordinary one: %s', async (_, xml, says) => {
    const plain = await read(xml)
    expect(plain!.groups[0]).toMatchObject(says)
    expect(await read(strict(xml))).toEqual(plain!)
    // (Office writes the numbers of a chart without a sign in a strict file too)
    expect(await read(strict(xml).replace(/(<c:\w+ val="-?\d+)%"/g, '$1"'))).toEqual(plain!)
  })
})

describe('a document', () => {
  const object = async (body: string) => {
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, await redBlue()))))
    const { blocks } = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
    return JSON.parse(JSON.stringify((blocks[0] as Paragraph).runs[0], (k, v) => (k === 'src' ? undefined : v)))
  }
  const cropped = `<w:p>${picture(geom('rect'), '', '<a:srcRect l="25000" r="50000"/>')}</w:p>`

  test('the crop of a picture, its place and its size as shares of the page', async () => {
    const plain = await object(cropped)
    expect(plain.crop).toEqual([0.25, 0, 0.5, 0])
    expect(await object(strict(cropped))).toEqual(plain)

    const NS = 'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"'
    const floating = cropped
      .replace('<wp:inline>', `<wp:anchor ${NS} distT="0" distB="0" distL="0" distR="0" behindDoc="0"><wp:positionH relativeFrom="page"><wp14:pctPosHOffset>25000</wp14:pctPosHOffset></wp:positionH><wp:positionV relativeFrom="page"><wp14:pctPosVOffset>10000</wp14:pctPosVOffset></wp:positionV>`)
      .replace('</wp:inline>', '<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH><wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>20000</wp14:pctHeight></wp14:sizeRelV></wp:anchor>')
    const anchored = await object(floating)
    expect(anchored).toMatchObject({ w: 234, h: 158.4, fl: { xPct: 0.25, yPct: 0.1 } })
    expect(await object(strict(floating))).toEqual(anchored)
  })
})
