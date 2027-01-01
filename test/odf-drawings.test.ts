// OpenDocument drawings in text: turned frames, shapes and groups, and the objects (charts) a frame holds.
import { describe, expect, test } from 'bun:test'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { convertFlatOdf, convertOdfZip } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { odtFile, PNG } from './odt-builder'

async function open(file: Blob, name: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(file, { name })
  await engine.call('docx.start', [])
  const done = events.find((e) => e.event === 'docx:done')?.data
  if (done?.error) throw new Error(done.error)
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const runs: Inline[] = blocks.filter((b): b is Paragraph => b.t === 'p').flatMap((p) => p.runs)
  const warnings = () => events.filter((e) => e.event === 'warning').map((e) => e.data.text as string)
  return { engine, runs, warnings }
}

const convertedXml = async (file: Blob, part = 'word/document.xml') => {
  const converted = await convertOdfZip(await ZipArchive.open(new BlobSource(file)))
  const zip = await ZipArchive.open(new BlobSource(converted!.file))
  return zip.text(part)
}

const NS = ['office:office', 'style:style', 'text:text', 'draw:drawing', 'svg:svg-compatible', 'fo:xsl-fo-compatible', 'chart:chart', 'table:table']
  .map((n) => `xmlns:${n.split(':')[0]}="urn:oasis:names:tc:opendocument:xmlns:${n.split(':')[1]}:1.0"`)
  .concat('xmlns:xlink="http://www.w3.org/1999/xlink"')
  .join(' ')
const flat = (body: string) => `<?xml version="1.0"?><office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text>${body}</office:text></office:body></office:document>`

const image = '<draw:image xlink:href="Pictures/dot.png"/>'
const files = { 'Pictures/dot.png': PNG }
const inch = 914400

describe('odt: turned frames (#1167)', () => {
  // as LibreOffice writes a turned frame: no svg:x, the place in the transform (radians, counterclockwise, about the origin)
  const turned = (inner: string, anchor = 'paragraph', name = 'draw:frame') =>
    `<${name} text:anchor-type="${anchor}" svg:width="2in" svg:height="1in" draw:transform="rotate (${Math.PI / 6}) translate(3in 2in)">${inner}</${name}>`
  // the middle of the box turned 30 degrees counterclockwise about the origin, then moved
  const [c, s] = [Math.cos(Math.PI / 6), Math.sin(Math.PI / 6)]
  const cx = 1 * c + 0.5 * s + 3
  const cy = -1 * s + 0.5 * c + 2

  for (const [what, frame] of [
    ['a picture', turned(image)],
    ['a text box', turned('<draw:text-box><text:p>box</text:p></draw:text-box>')],
    ['a shape', turned('<draw:enhanced-geometry draw:type="rectangle"/><text:p>shape</text:p>', 'paragraph', 'draw:custom-shape')],
    ['a picture anchored to a character', turned(image, 'char')],
    ['a picture anchored to the page', turned(image, 'page')],
  ]) {
    test(`${what} keeps its angle and its place`, async () => {
      const xml = await convertedXml(await odtFile({ body: `<text:p>a${frame}</text:p>`, files }))
      expect(xml).toContain('<a:xfrm rot="19800000">')
      const at = [...xml.matchAll(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/g)].map((m) => Number(m[1]))
      expect(Math.abs(at[0] - (cx - 1) * inch)).toBeLessThan(20)
      expect(Math.abs(at[1] - (cy - 0.5) * inch)).toBeLessThan(20)
      // the room the turned frame takes beyond its own box
      expect(Number(/<wp:effectExtent l="(\d+)" t="(\d+)"/.exec(xml)![2])).toBeGreaterThan(0.4 * inch)
    })
  }

  test('one in its line is turned too, and the view draws it so', async () => {
    const file = await odtFile({ body: `<text:p>a${turned(image, 'as-char')}</text:p>`, files })
    const { runs } = await open(file, 'turned.odt')
    const img = runs.find((r) => r.t === 'img')!
    expect(img.t === 'img' && img.look?.rot).toBe(330)
  })

  test('the shapes of an anchored group float where the group has them', async () => {
    const shape = (x: number) => `<draw:rect svg:x="${x}in" svg:y="1in" svg:width="1in" svg:height="1in"><text:p>r</text:p></draw:rect>`
    const xml = await convertedXml(await odtFile({ body: `<text:p>a<draw:g text:anchor-type="paragraph" draw:z-index="3">${shape(1)}<draw:g>${shape(4)}</draw:g></draw:g></text:p>` }))
    expect(xml).not.toContain('<wp:inline')
    expect([...xml.matchAll(/<wp:positionH relativeFrom="column"><wp:posOffset>(\d+)/g)].map((m) => Number(m[1]))).toEqual([inch, 4 * inch])
  })

  test('a hostile transform neither throws nor hangs', async () => {
    const frame = (t: string) => `<draw:frame svg:width="1in" svg:height="1in" draw:transform="${t}">${image}</draw:frame>`
    const bad = ['a'.repeat(1 << 20), `rotate${' '.repeat(1 << 20)}`, `translate(${' '.repeat(1 << 20)}1cm x`, 'scale(1e308) scale(1e308) translate(1e308cm 1e308in)', 'matrix(1e308 1e308 1e308 1e308 1cm 1cm) rotate(1e308)', 'rotate(x) skewX(NaN) '.repeat(5000)]
    const xml = await convertedXml(await odtFile({ body: `<text:p>${bad.map(frame).join('')}</text:p>`, files }))
    expect(xml.match(/<w:drawing>/g)!.length).toBe(bad.length)
    expect(xml).not.toMatch(/NaN|Infinity|e\+/)
  }, 10000)
})

describe('odt: charts and other objects (#1263)', () => {
  const chartDoc = `<?xml version="1.0"?><office:document-content ${NS}><office:automatic-styles>${'<style:style style:name="s"/>'.repeat(400)}</office:automatic-styles><office:body><office:chart/></office:body></office:document-content>`
  const frame = (inner: string) => `<draw:frame text:anchor-type="as-char" svg:width="3in" svg:height="2in">${inner}</draw:frame>`
  // LibreOffice's replacement picture: a StarView metafile, which nothing here shows
  const chart = frame('<draw:object xlink:href="./Object 1"/><draw:image xlink:href="./ObjectReplacements/Object 1"/>')
  const objectFiles = { 'Object 1/content.xml': chartDoc, 'ObjectReplacements/Object 1': new TextEncoder().encode('VCLMTF\u0001\u0000' + 'x'.repeat(40)) }

  test('a chart without a picture that can be shown is a box of its size, and the save says so', async () => {
    const file = await odtFile({ body: `<text:p>Chart 1:</text:p><text:p>${chart}</text:p>`, files: objectFiles })
    const xml = await convertedXml(file)
    expect(xml).toContain('<wp:extent cx="2743200" cy="1828800"/>')
    expect(xml).toContain('<w:t>Chart</w:t>')
    const { engine, warnings } = await open(file, 'chart.odt')
    expect(warnings()).toEqual([])
    await engine.call('save', [])
    expect(warnings()[0]).toContain('Charts and other objects')
  })

  test('with a picture that can be shown, the picture stands for it, and the save says so', async () => {
    const file = await odtFile({ body: `<text:p>${chart}</text:p>`, files: { ...objectFiles, 'ObjectReplacements/Object 1': PNG } })
    const { engine, runs, warnings } = await open(file, 'chart.odt')
    expect(runs.some((r) => r.t === 'img')).toBe(true)
    await engine.call('save', [])
    expect(warnings().length).toBe(1)
  })

  test('saved as the .odt itself, nothing is lost and nothing said', async () => {
    const file = await odtFile({ body: `<text:p>Chart 1:</text:p><text:p>${chart}</text:p>`, files: objectFiles })
    const events: string[] = []
    const engine = new Engine((event) => events.push(event))
    await engine.open(file, { name: 'chart.odt', nativeOdf: true })
    await engine.call('docx.start', [])
    const saved = (await engine.call('save', [])) as Blob
    expect(events).not.toContain('warning')
    expect(new Uint8Array(await saved.arrayBuffer())).toEqual(new Uint8Array(await file.arrayBuffer()))
  })

  test('a chart inside a flat file, an OLE object, a plug-in', async () => {
    const text = flat(
      `<text:p>${frame('<draw:object><office:document><office:body><office:chart/></office:body></office:document></draw:object>')}${frame('<draw:object-ole xlink:href="./Object 2"/>')}${frame('<draw:plugin xlink:href="a.avi"/>')}</text:p>`,
    )
    const converted = await convertFlatOdf(new TextEncoder().encode(text))
    const xml = await (await ZipArchive.open(new BlobSource(converted.file))).text('word/document.xml')
    expect([...xml.matchAll(/<w:t>(\w+)<\/w:t>/g)].map((m) => m[1])).toEqual(['Chart', 'Object', 'Media'])
    expect(converted.lost).toBeDefined()
  })
})

describe('odt: shapes keep their form and fill (#1550)', () => {
  const gr = (props: string) => `<style:style style:name="gr" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#112233" ${props}/></style:style>`
  const plain = gr('draw:fill="solid" draw:fill-color="#abcdef"')
  const at = 'draw:style-name="gr" text:anchor-type="as-char" svg:width="2in" svg:height="1in"'
  const custom = (geometry: string, more = '') => `<draw:custom-shape ${at}>${more}<draw:enhanced-geometry ${geometry}</draw:custom-shape>`
  const xmlOf = async (shape: string, auto = plain, styles?: string, extra?: Record<string, Uint8Array>) => convertedXml(await odtFile({ body: `<text:p>a${shape}</text:p>`, auto, styles, files: { ...files, ...extra } }))
  /** the points of a shape's outline, in parts of 1000 of its frame */
  const points = (xml: string) => [...xml.matchAll(/<a:pt x="(-?\d+)" y="(-?\d+)"\/>/g)].map((m) => [Math.round((Number(m[1]) / (2 * inch)) * 1000), Math.round((Number(m[2]) / inch) * 1000)])

  test('the path of a custom shape, with its equations and adjust values', async () => {
    const xml = await xmlOf(
      custom('svg:viewBox="0 0 21600 21600" draw:type="star5" draw:modifiers="5400" draw:text-areas="?f0 10800 16200 16200" draw:enhanced-path="M 10800 0 L ?f0 21600 ?f1 $0 Z N"><draw:equation draw:name="f0" draw:formula="$0"/><draw:equation draw:name="f1" draw:formula="right-?f0"/></draw:enhanced-geometry>', '<text:p>in it</text:p>'),
    )
    expect(points(xml)).toEqual([[500, 0], [250, 1000], [750, 250]])
    expect(xml).toContain('<a:srgbClr val="ABCDEF"/>')
    // the text stands in its area, with the room Word leaves at the edges
    expect(xml).toContain(`lIns="${inch / 2 + 91440}" tIns="${inch / 2 + 45720}" rIns="${inch / 2 + 91440}" bIns="${inch / 4 + 45720}"`)
    expect(xml).toContain('>in it</w:t>')
  })

  test('adjust values with a decimal comma, and arcs written once each way, as Word writes them', async () => {
    const comma = await xmlOf(custom('svg:viewBox="0 0 1000 1000" draw:type="non-primitive" draw:modifiers="250,9 0" draw:enhanced-path="M $0 0 L 0 1000 1000 1000 Z N"/>'))
    expect(points(comma)[0]).toEqual([251, 0])
    const arc = await xmlOf(custom('svg:viewBox="0 0 1000 1000" draw:type="non-primitive" draw:enhanced-path="M 1000 500 A 0 0 1000 1000 1000 500 0 500 W 0 0 0 0 1000 500 0 500 Z N"/>'))
    // (the upper half alone)
    expect(Math.max(...points(arc).map((p) => p[1]))).toBe(500)
  })

  test('the text area of a shape of Office, whose paths have sizes of their own, is measured by the shape', async () => {
    // (as LibreOffice writes them: no view box, the text area in 1/100 mm of a shape of 2 by 1 inches)
    const xml = await xmlOf(custom('drawooo:sub-view-size="100 100" svg:viewBox="0 0 0 0" draw:type="ooxml-non-primitive" draw:text-areas="1270 0 5080 2540" draw:enhanced-path="M 0 0 L 100 0 50 100 Z N"/>', '<text:p>t</text:p>'))
    expect(points(xml)).toEqual([[0, 0], [1000, 0], [500, 1000]])
    expect(xml).toContain(`lIns="${inch / 2 + 91440}" tIns="45720" rIns="91440" bIns="45720"`)
  })

  test('other shapes: ellipse, sector, rounded rectangle, polygon, regular polygon, a named type without a path', async () => {
    expect(await xmlOf(`<draw:ellipse ${at}/>`)).toContain('prst="ellipse"')
    expect(points(await xmlOf(`<draw:circle ${at} draw:kind="section" draw:start-angle="0" draw:end-angle="90"/>`))[0]).toEqual([500, 500])
    expect(await xmlOf(`<draw:rect ${at} draw:corner-radius="0.25in"/>`)).toContain('prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/>')
    expect(points(await xmlOf(`<draw:polygon ${at} svg:viewBox="0 0 100 100" draw:points="0,0 100,50 0,100"/>`))).toEqual([[0, 0], [1000, 500], [0, 1000]])
    expect(points(await xmlOf(`<draw:regular-polygon ${at} draw:corners="6"/>`))).toHaveLength(6)
    expect(await xmlOf(custom('draw:type="cloud"/>'))).toContain('prst="cloud"')
  })

  test('mirrored shapes; the text of one mirrored top to bottom is half a turn round', async () => {
    const flip = (axis: string) => xmlOf(custom(`svg:viewBox="0 0 100 100" draw:type="right-triangle" draw:mirror-${axis}="true"/>`, '<text:p>t</text:p>'))
    const [h, v] = [await flip('horizontal'), await flip('vertical')]
    expect(h).toContain('<a:xfrm flipH="1">')
    expect(h).toContain('<wps:bodyPr rot="0"')
    expect(v).toContain('<a:xfrm flipV="1">')
    // (a path is written as it is mirrored, so the text alone is turned)
    const path = await xmlOf(custom('svg:viewBox="0 0 100 100" draw:type="non-primitive" draw:mirror-vertical="true" draw:enhanced-path="M 0 0 L 0 100 100 100 Z N"/>', '<text:p>t</text:p>'))
    expect(points(path)).toEqual([[0, 1000], [0, 0], [1000, 0]])
    expect(path).toContain('<a:xfrm>')
    expect(path).toContain('<wps:bodyPr rot="10800000"')
  })

  const PATH = 'svg:viewBox="0 0 100 100" draw:enhanced-path="M 0 0 L 100 0 100 100 Z N"'

  test('one that is mirrored on one axis and turned turns the other way, as LibreOffice mirrors after it turns', async () => {
    const rot = async (mirror: string, before = '') => {
      const place = `draw:style-name="gr" text:anchor-type="paragraph" svg:width="2in" svg:height="1in" draw:transform="${before}rotate(${Math.PI / 6}) translate(1in 2in)"`
      return /<a:xfrm([^>]*)>/.exec(await xmlOf(`<draw:custom-shape ${place}><draw:enhanced-geometry draw:type="right-triangle" ${mirror} ${PATH}/></draw:custom-shape>`))![1]
    }
    expect(await rot('')).toBe(' rot="19800000"')
    expect(await rot('draw:mirror-horizontal="true"')).toBe(' rot="1800000" flipH="1"')
    expect(await rot('draw:mirror-horizontal="true" draw:mirror-vertical="true"')).toBe(' rot="19800000" flipH="1" flipV="1"')
    // mirrored by its transform and by its geometry: not at all
    expect(await rot('draw:mirror-vertical="true"', 'scale(1 -1) ')).not.toContain('flipV')
  })

  test('Fontwork is its text in a box', async () => {
    for (const kind of ['draw:type="fontwork-wave"', 'draw:type="non-primitive" draw:text-path="true"']) expect(await xmlOf(custom(`${kind} ${PATH}/>`, '<text:p>t</text:p>'))).toContain('prst="rect"')
  })

  test('an open curve has no fill, and a line of the color LibreOffice gives it', async () => {
    const arc = await xmlOf(`<draw:ellipse ${at} draw:kind="arc" draw:start-angle="0" draw:end-angle="90"/>`, '<style:style style:name="gr" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000"/></style:style>')
    expect(arc).toContain('<a:noFill/><a:ln')
    expect(arc).toContain('<a:srgbClr val="3465A4"/>')
  })

  test('the text of a shape: the room at the edges its style says, and its own turn', async () => {
    const area = `draw:type="non-primitive" draw:text-areas="50 0 100 100" ${PATH}`
    const text = '<text:p>t</text:p>'
    expect(await xmlOf(custom(`${area}/>`, text), gr('fo:padding="0.1in" fo:padding-top="0.2in"'))).toContain(`lIns="${inch + 91440}" tIns="${2 * 91440}" rIns="91440" bIns="91440"`)
    expect(await xmlOf(custom(`${area} draw:text-rotate-angle="90"/>`, text))).toContain('<wps:bodyPr rot="16200000"')
  })

  const GRADIENT = '<draw:gradient draw:name="G" draw:style="linear" draw:start-color="#ff0000" draw:end-color="#0000ff" draw:angle="0" draw:border="0%"/>'
  const HATCH = '<draw:hatch draw:name="H" draw:style="single" draw:color="#000000" draw:distance="0.1in" draw:rotation="450"/>'
  const PICTURE = '<draw:fill-image draw:name="I" xlink:href="Pictures/dot.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>'
  const DASH = '<draw:stroke-dash draw:name="D" draw:style="rect" draw:dots1="1" draw:dots1-length="0.1in" draw:distance="0.1in"/>'
  const named = `<office:styles>${GRADIENT}${HATCH}${PICTURE}${DASH}</office:styles>`
  const filled = (props: string) => xmlOf(`<draw:rect ${at}/>`, gr(props), named)

  test('gradient, hatch, picture, transparency and dashes', async () => {
    const gradient = await filled('draw:fill="gradient" draw:fill-color="#729fcf" draw:fill-gradient-name="G"')
    expect(gradient).toContain('<a:gradFill')
    for (const c of ['FF0000', '0000FF']) expect(gradient).toContain(`<a:srgbClr val="${c}"/>`)
    // (a hatch is the shade its lines make: here their color, as thin as they are)
    expect(await filled('draw:fill="hatch" draw:fill-hatch-name="H"')).toMatch(/<a:solidFill><a:srgbClr val="000000"><a:alpha val="1\d{4}"/)
    expect(await filled('draw:fill="solid" draw:fill-color="#abcdef" draw:opacity="40%"')).toContain('<a:srgbClr val="ABCDEF"><a:alpha val="40000"/>')
    expect(await filled('draw:fill="none" draw:stroke="dash" draw:stroke-dash="D"')).toMatch(/<a:noFill\/><a:ln.*?<a:(prstDash|custDash)/)
    const file = await odtFile({ body: `<text:p><draw:rect ${at}/></text:p>`, auto: gr('draw:fill="bitmap" draw:fill-image-name="I" style:repeat="stretch"'), styles: named, files })
    const id = /<a:blipFill[^>]*><a:blip r:embed="(\w+)"/.exec(await convertedXml(file))![1]
    const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${id}"`).exec(await convertedXml(file, 'word/_rels/document.xml.rels'))!
    const zip = await ZipArchive.open(new BlobSource((await convertOdfZip(await ZipArchive.open(new BlobSource(file))))!.file))
    expect(await zip.bytes(`word/${target[1] ?? target[2]}`)).toEqual(PNG)
  })

  test('a picture that is repeated has the size its fill says; a text box has its dashes and its background', async () => {
    // (the picture is a pixel, and says no resolution: 1 point as a tile, as PowerPoint has it, see `tileUnit`)
    expect(await filled('draw:fill="bitmap" draw:fill-image-name="I" draw:fill-image-width="0.75in" draw:fill-image-height="1.5in"')).toContain('sx="5400000" sy="10800000"')
    const box = (props: string) => xmlOf(`<draw:frame ${at}><draw:text-box><text:p>t</text:p></draw:text-box></draw:frame>`, gr(props), named)
    expect(await box('draw:stroke="dash" draw:stroke-dash="D"')).toMatch(/<a:ln [^>]*>.*?<a:(prstDash|custDash)/)
    // (a fill without a color does not hide it)
    expect(await box('draw:fill="solid" fo:background-color="#00ff00"')).toContain('<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln')
  })

  test('one without a fill is its outline, one whose style does not say is filled, one with neither is not there', async () => {
    expect(await xmlOf(`<draw:rect ${at}/>`, gr('draw:fill="none"'))).toContain('<a:noFill/><a:ln')
    expect(await xmlOf(`<draw:rect ${at}/>`, gr(''))).toContain('<a:srgbClr val="729FCF"/>')
    expect(await filled('draw:fill="none" draw:stroke="none"')).not.toContain('<w:drawing>')
  })

  test('adjust values that are no numbers are the default of the shape, or 0', async () => {
    const adj = async (type: string, modifiers: string) => /<a:avLst>(.*?)<\/a:avLst>/.exec(await xmlOf(custom(`draw:type="${type}" draw:modifiers="${modifiers}"/>`)))![1]
    for (const v of ['NaN', 'Infinity', 'x']) {
      expect(await adj('round-rectangle', v)).toBe('<a:gd name="adj" fmla="val 16667"/>')
      expect(await adj('isosceles-triangle', v)).toBe('<a:gd name="adj" fmla="val 50000"/>')
      // (the ones beside it stay)
      expect(points(await xmlOf(custom(`svg:viewBox="0 0 100 100" draw:type="non-primitive" draw:modifiers="${v} 25" draw:enhanced-path="M $0 $1 L 100 0 100 100 Z N"/>`)))[0]).toEqual([0, 250])
    }
    expect(await adj('round-rectangle', '5400')).toBe('<a:gd name="adj" fmla="val 25000"/>')
  })

  test('a very large drawing: its shapes are rectangles once the document holds as many outlines as it can, the same ones each time', async () => {
    // 700 whole ellipses, each as four curves
    const shape = custom(`svg:viewBox="0 0 100 100" draw:type="non-primitive" draw:enhanced-path="${'U 50 50 50 50 0 360 '.repeat(700)}N"/>`)
    const body = shape.repeat(80) + custom('draw:type="heart"/>')
    const [one, two] = [await xmlOf(body), await xmlOf(body)]
    expect(one.length).toBeLessThan(25e6)
    expect(one).toBe(two)
    const kinds = one.match(/<a:(custGeom>|prstGeom prst="\w+")/g)!
    expect(kinds).toHaveLength(81)
    const drawn = kinds.indexOf('<a:prstGeom prst="rect"')
    expect(drawn).toBeGreaterThan(40)
    expect(kinds.slice(0, drawn).every((k) => k === '<a:custGeom>')).toBe(true)
    expect(kinds.slice(drawn, 80).every((k) => k === '<a:prstGeom prst="rect"')).toBe(true)
    // (a preset takes no room)
    expect(kinds[80]).toBe('<a:prstGeom prst="heart"')
  })

  test('geometry and fills that cannot be read, or name what is not there', async () => {
    const bad = [
      `svg:viewBox="0 0 21600 21600" draw:enhanced-path="M 0 0 L ${'1 2 '.repeat(500000)}Z N"/>`,
      `svg:viewBox="0 0 1e-300 1" draw:enhanced-path="M 1e300 0 L 1e200 5 5 5 Z N"/>`,
      `svg:viewBox="0 0 1 1" draw:enhanced-path="M 1e9 0 L -1e30 5 5 5 Z N"/>`,
      `svg:viewBox="0 0 9 9" draw:enhanced-path="M ?f0 0 L 5 5 9 9 Z N"><draw:equation draw:name="f0" draw:formula="${'('.repeat(200000)}1"/></draw:enhanced-geometry>`,
      `svg:viewBox="0 0 9 9" draw:enhanced-path="M ?f0 0 L 5 5 9 9 Z N"><draw:equation draw:name="f0" draw:formula="?f1"/><draw:equation draw:name="f1" draw:formula="?f0+1"/></draw:enhanced-geometry>`,
      'svg:viewBox="NaN 0 x" draw:modifiers="x , ,," draw:enhanced-path="M $0 $9 L ?none Q 1"/>',
    ]
    const t0 = performance.now()
    const xml = await xmlOf(bad.map((g) => custom(g)).join(''))
    expect(performance.now() - t0).toBeLessThan(10000)
    expect(xml.match(/<w:drawing>/g)).toHaveLength(bad.length)
    expect(xml).not.toMatch(/NaN|Infinity|="[^"]*e\+/)
    expect([...xml.matchAll(/<a:pt x="(-?\d+)" y="(-?\d+)"\/>/g)].filter((m) => Math.max(Math.abs(Number(m[1])), Math.abs(Number(m[2]))) >= 2 ** 31)).toEqual([])
    // a gradient, a hatch and a picture that are not there
    for (const [kind, name] of [['gradient', 'gradient'], ['hatch', 'hatch'], ['bitmap', 'image']]) expect(await filled(`draw:fill="${kind}" draw:fill-${name}-name="gone" draw:fill-color="#abcdef"`)).toContain('<a:srgbClr val="ABCDEF"/>')
  }, 20000)
})
