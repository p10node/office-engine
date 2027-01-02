import { describe, expect, test } from 'bun:test'
import { convertCfb } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { ZipArchive } from '../src/core/zip'
import { packageProblems, unzipBlob } from './package-closed'
import { BOF, cat, chars, colInfo, EOF, f64, label, number, ptg, rec, str16, u16, u32, u8, xlsFile, type BookSpec, type Bytes } from './xls-builder'

// ---- records of a chart ([MS-XLS] 2.4) ----

/** a record with others nested in it (Begin … End) */
const nest = (head: Bytes, ...inner: Bytes[]) => cat(head, rec(0x1033), ...inner, rec(0x1034))
const brai = (part: number, rgce?: Bytes) => rec(0x1051, u8(part), u8(rgce ? 2 : 1), u16(0), u16(0), u16(rgce?.length ?? 0), rgce ?? [])
const seriesText = (s: string) => rec(0x100d, u16(0), u8(s.length), chars(s))
const rgb = (hex: string) => [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16))
const area = (hex: string, auto = false) => rec(0x100a, rgb(hex), u8(0), u32(0xffffff), u16(1), u16(auto ? 1 : 0), u16(0), u16(0))
/** flags: 1 automatic, 4 the axis is shown */
const line = (hex: string, style = 0, flags = 0) => rec(0x1007, rgb(hex), u8(0), u16(style), u16(0xffff), u16(flags), u16(0))
const dataFormat = (point: number, order: number, ...inner: Bytes[]) => nest(rec(0x1006, u16(point), u16(order), u16(order), u16(0)), ...inner)
const text = (s: string, link: number) => nest(rec(0x1025, new Array(32).fill(0)), rec(0x1026, u16(0)), brai(0), seriesText(s), rec(0x1027, u16(link), u16(0), u16(0)))
const bar = (o: { overlap?: number; gap?: number; flags?: number } = {}) => rec(0x1017, u16(o.overlap ?? 0), u16(o.gap ?? 150), u16(o.flags ?? 0))
const group = (...inner: Bytes[]) => nest(rec(0x1014, new Array(16).fill(0), u16(0), u16(0)), ...inner)
const legend = (x: number, y: number, w: number, h: number, type = 7) => rec(0x1015, u32(x), u32(y), u32(w), u32(h), u8(type), u8(1), u16(0))
const catAxis = (flags = 1, ...more: Bytes[]) => nest(rec(0x101d, u16(0), new Array(16).fill(0)), rec(0x1020, u16(1), u16(1), u16(1), u16(flags)), ...more)
const valAxis = (nums = [0, 0, 0, 0, 0], flags = 0x1f, ...more: Bytes[]) => nest(rec(0x101d, u16(1), new Array(16).fill(0)), rec(0x101f, ...nums.map(f64), u16(flags)), ...more)
const axes = (set: number, ...inner: Bytes[]) => nest(rec(0x1041, u16(set), new Array(16).fill(0)), ...inner)

/** a series: its name, values and categories as tokens (none: only what the chart's cache holds) */
const series = (o: { name?: Bytes; text?: string; val?: Bytes; cat?: Bytes; group?: number; formats?: Bytes[] }) =>
  nest(
    rec(0x1003, u16(3), u16(1), u16(3), u16(3), u16(1), u16(0)),
    brai(0, o.name), ...(o.text ? [seriesText(o.text)] : []), brai(1, o.val), brai(2, o.cat), brai(3),
    ...(o.formats ?? []), rec(0x1045, u16(o.group ?? 0)),
  )

const chart = (inner: Bytes[], cache: Bytes[] = []) => cat(BOF(0x0020), nest(rec(0x1002, new Array(16).fill(0)), ...inner), ...cache, EOF())

/** the shape and object records of chart `id`, placed at [column, dx, row, dy, column, dx, row, dy]; `drawing`: the shape's record */
const placed = (body: Bytes, at: number[], id = 1, flags = 0, drawing = 0x00ec) =>
  cat(
    rec(drawing, u16(0x000f), u16(0xf004), u32(26), u16(0), u16(0xf010), u32(18), u16(flags), ...at.map(u16)),
    rec(0x005d, u16(0x15), u16(18), u16(5), u16(id), new Array(14).fill(0), u32(0)),
    body,
  )
const AT = [3, 512, 1, 128, 8, 0, 12, 0]

const CELLS = [label(0, 1, 'East'), label(0, 2, 'West'), ...['Jan', 'Feb', 'Mar'].flatMap((m, i) => [label(i + 1, 0, m), number(i + 1, 1, (i + 2) * 10), number(i + 1, 2, i + 3)])]
const abs = (r0: number, r1: number, c: number) => ptg.area3d(0, r0, r1, c, c, false)
const EAST = { name: abs(0, 0, 1), val: abs(1, 3, 1), cat: abs(1, 3, 0) }
const WEST = { name: abs(0, 0, 2), val: abs(1, 3, 2), cat: abs(1, 3, 0) }
/** 3-D references: entry 0 is this workbook's first sheet, entry 1 another workbook's */
const LINKS = [
  rec(0x01ae, u16(1), u16(0x0401)),
  rec(0x01ae, u16(1), str16('other.xls'), str16('Sheet1')),
  rec(0x0017, u16(2), u16(0), u16(0), u16(0), u16(1), u16(0), u16(0)),
]
const book = (records: Bytes[], more: Partial<BookSpec> = {}) => xlsFile({ extra: LINKS, sheets: [{ name: 'Data 1', records: [...CELLS, ...records] }], ...more })
const simple = (...inner: Bytes[]) => chart([series(EAST), series(WEST), axes(0, catAxis(), valAxis(), group(bar())), ...inner])

async function parts(bytes: Uint8Array) {
  const { file } = await convertCfb(bytes)
  const zip = await ZipArchive.open(new BlobSource(file))
  return { names: zip.list().map((e) => e.name), text: (path: string) => zip.text(path) }
}
const chartOf = async (body: Bytes) => (await parts(book([placed(body, AT)]))).text('xl/charts/chart1.xml')

async function drawings(bytes: Uint8Array<ArrayBuffer>) {
  const engine = new Engine(() => {})
  await engine.open(new Blob([bytes]), { name: 'book.xls' })
  return (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
}

describe('xls: charts', () => {
  test('a column chart is drawn from the cells, at its place', async () => {
    const [d, ...rest] = await drawings(book([placed(simple(text('Sales', 1)), AT)]))
    expect(rest).toEqual([])
    expect(d.kind).toBe('chart')
    expect(d.chart).toBe('column')
    expect(d.title).toBe('Sales')
    // half of a default column (64 px), half of a default row (12.75 pt)
    expect(d.from).toMatchObject({ c: 3, r: 1, dx: 32 })
    expect(d.from!.dy).toBeCloseTo(8.5, 3)
    expect(d.to).toEqual({ c: 8, r: 12, dx: 0, dy: 0 })
    const g = d.model!.groups[0]
    expect(g.series.map((s) => s.name)).toEqual(['East', 'West'])
    expect(g.series.map((s) => s.values)).toEqual([[20, 30, 40], [3, 4, 5]])
  })

  test('a number format longer than Excel allows is left out', async () => {
    const body = chart([series(EAST), axes(0, catAxis(), valAxis(undefined, undefined, rec(0x104e, u16(200))), group(bar()))])
    const axis = async (code: string) => /<c:valAx>.*?<c:numFmt ([^>]*)\/>/.exec(await (await parts(book([placed(body, AT)], { formats: [[200, code]] }))).text('xl/charts/chart1.xml'))![1]
    expect(await axis('0'.repeat(255))).toBe(`formatCode="${'0'.repeat(255)}" sourceLinked="0"`)
    expect(await axis('0'.repeat(256))).toBe('formatCode="General" sourceLinked="1"')
  })

  test('the chart, its drawing and the comments are parts of the package, in the order a worksheet has them', async () => {
    const note = cat(rec(0x005d, u16(0x15), u16(18), u16(0x19), u16(9), new Array(14).fill(0)), rec(0x001c, u16(0), u16(0), u16(0), u16(9), str16('Ann')))
    const x = await parts(book([placed(simple(), AT), note]))
    expect(await x.text('xl/worksheets/sheet1.xml')).toMatch(/<drawing r:id="rId1"\/><legacyDrawing r:id="rId3"\/><\/worksheet>$/)
    expect(await x.text('xl/worksheets/_rels/sheet1.xml.rels')).toContain('Target="../drawings/drawing1.xml"')
    expect(await x.text('xl/drawings/_rels/drawing1.xml.rels')).toContain('Target="../charts/chart1.xml"')
    const types = await x.text('[Content_Types].xml')
    expect(types).toContain('PartName="/xl/drawings/drawing1.xml"')
    expect(types).toContain('PartName="/xl/charts/chart1.xml"')
  })

  test('direction, grouping, gap and overlap', async () => {
    const kind = async (o: Parameters<typeof bar>[0]) => {
      const xml = await chartOf(chart([series(EAST), axes(0, catAxis(), valAxis(), group(bar(o)))]))
      return ['barDir', 'grouping', 'gapWidth', 'overlap'].map((t) => new RegExp(`<c:${t} val="([^"]*)"`).exec(xml)![1])
    }
    expect(await kind({})).toEqual(['col', 'clustered', '150', '0'])
    expect(await kind({ flags: 1, overlap: 25, gap: 80 })).toEqual(['bar', 'clustered', '80', '-25'])
    expect(await kind({ flags: 2, overlap: -100 })).toEqual(['col', 'stacked', '150', '100'])
    expect(await kind({ flags: 7, overlap: -100 })).toEqual(['bar', 'percentStacked', '150', '100'])
  })

  test('titles, axis bounds, a number format, a reversed axis', async () => {
    const xml = await chartOf(
      chart([
        series(EAST),
        axes(0, catAxis(5), valAxis([-10, 60, 10, 0, 0], 0x18, rec(0x104e, u16(2))), text('Units', 2), text('Months', 3), group(bar())),
        text('A & B\n<1>', 1),
      ]),
    )
    expect([...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])).toEqual(['A &amp; B', '&lt;1&gt;', 'Months', 'Units'])
    expect(xml).toContain('<c:orientation val="minMax"/><c:max val="60"/><c:min val="-10"/>')
    expect(xml).toContain('<c:majorUnit val="10"/>')
    expect(xml).toContain('<c:numFmt formatCode="0.00" sourceLinked="0"/>')
    expect(xml).toMatch(/<c:catAx>.*<c:orientation val="maxMin"\/>.*<\/c:catAx>/)
  })

  test('a logarithmic axis has its bounds as exponents', async () => {
    const xml = await chartOf(chart([series(EAST), axes(0, catAxis(), valAxis([0, 3, 0, 0, 1], 0x2c), group(bar()))]))
    expect(xml).toContain('<c:logBase val="10"/><c:orientation val="minMax"/><c:max val="1000"/><c:min val="1"/>')
    expect(xml).toMatch(/<c:catAx>.*<c:crossesAt val="10"\/>.*<\/c:catAx>/)
  })

  test('an axis not shown is deleted; no title stays none', async () => {
    const hidden = cat(rec(0x1021, u16(0)), line('000000', 5))
    const xml = await chartOf(chart([series(EAST), axes(0, catAxis(), valAxis(undefined, undefined, hidden), group(bar()))]))
    expect(xml).toMatch(/<c:catAx>.*<c:delete val="0"\/>.*<c:valAx>.*<c:delete val="1"\/>/)
    expect(xml).toContain('<c:autoTitleDeleted val="1"/>')
  })

  test('an axis whose line is none keeps its labels', async () => {
    const none = cat(rec(0x1021, u16(0)), line('000000', 5, 4))
    const xml = await chartOf(chart([series(EAST), axes(0, catAxis(), valAxis(undefined, undefined, none), group(bar()))]))
    expect(xml).toMatch(/<c:valAx>.*<c:delete val="0"\/>.*<c:tickLblPos val="nextTo"\/><c:spPr><a:ln><a:noFill\/><\/a:ln><\/c:spPr>.*<\/c:valAx>/)
  })

  test('the legend is at the edge it is nearest to, or where an older file says', async () => {
    const pos = async (...at: [number, number, number, number, number?]) => {
      const xml = await chartOf(chart([series(EAST), axes(0, catAxis(), valAxis(), group(bar(), legend(...at)))]))
      return /<c:legendPos val="(\w+)"/.exec(xml)![1]
    }
    expect(await pos(3437, 1558, 522, 814)).toBe('r')
    expect(await pos(31, 1558, 522, 814)).toBe('l')
    expect(await pos(1494, 52, 982, 398)).toBe('t')
    expect(await pos(1494, 3515, 982, 398)).toBe('b')
    expect(await pos(1494, 3515, 982, 398, 1)).toBe('tr')
    expect(await chartOf(simple())).not.toContain('<c:legend>')
  })

  test('fills: a series, one point of it, the full color next to the palette one, the automatic color', async () => {
    const gel = rec(0x1066, u16(0x23), u16(0xf00b), u32(12), u16(0x0180), u32(0), u16(0x0181), rgb('4472C4'), u8(2))
    const xml = await chartOf(
      chart([
        series({ ...EAST, formats: [dataFormat(0xffff, 0, line('000000', 5), area('FF0000')), dataFormat(1, 0, area('00FF00'))] }),
        series({ ...WEST, formats: [dataFormat(0xffff, 1, area('0066CC'), gel)] }),
        series(EAST),
        axes(0, catAxis(), valAxis(), group(bar())),
      ]),
    )
    const [a, b, c] = xml.split('<c:ser>').slice(1)
    expect(a).toContain('<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>')
    expect(a).toMatch(/<c:dPt><c:idx val="1"\/>.*<a:srgbClr val="00FF00"\/>/)
    expect(b).toContain('<a:srgbClr val="4472C4"/>')
    // the palette's third chart fill
    expect(c).toContain('<a:srgbClr val="FFFFCC"/>')
  })

  test('a series without cells of this workbook shows the values saved with the chart', async () => {
    const cache = [
      rec(0x1065, u16(2)), ...['p', 'q', 'r'].map((s, i) => rec(0x0204, u16(i), u16(0), u16(0), str16(s))),
      rec(0x1065, u16(1)), ...[7, 8, 9].map((v, i) => rec(0x0203, u16(i), u16(0), u16(0), f64(v))),
      rec(0x1065, u16(3)),
    ]
    for (const val of [undefined, ptg.area3d(1, 1, 3, 1, 1, false)]) {
      const [d] = await drawings(book([placed(chart([series({ text: 'Fixed', val }), axes(0, catAxis(), valAxis(), group(bar()))], cache), AT)]))
      const s = d.model!.groups[0].series[0]
      expect(s.name).toBe('Fixed')
      expect(s.values).toEqual([7, 8, 9])
    }
  })

  test('the saved values go with the references, so a series on a defined name is drawn', async () => {
    const cache = [rec(0x1065, u16(1)), ...[7, 8, 9].map((v, i) => rec(0x0203, u16(i), u16(0), u16(0), f64(v))), rec(0x1065, u16(3))]
    const xml = await chartOf(cat(chart([series(EAST), axes(0, catAxis(), valAxis(), group(bar()))], cache)))
    expect(xml).toMatch(/<c:val><c:numRef><c:f>[^<]+<\/c:f><c:numCache><c:formatCode>General<\/c:formatCode><c:ptCount val="3"\/><c:pt idx="0"><c:v>7<\/c:v>/)
  })

  test('a series on a defined name shows the cells it stands for, on one of no cells the values saved with the chart', async () => {
    const nameRec = (name: string, rgce: Bytes) => rec(0x0018, u16(0), u8(0), u8(name.length), u16(rgce.length), u16(0), u16(0), u32(0), chars(name), rgce)
    const cache = [rec(0x1065, u16(1)), ...[7, 8, 9].map((v, i) => rec(0x0203, u16(i), u16(0), u16(0), f64(v))), rec(0x1065, u16(3))]
    const body = chart([series({ text: 'Fixed', val: ptg.nameX(0, 1), cat: EAST.cat }), axes(0, catAxis(), valAxis(), group(bar()))], cache)
    const [d] = await drawings(book([placed(body, AT)], { extra: [...LINKS, nameRec('Vals', abs(1, 3, 1))] }))
    expect(d.model!.groups[0].series[0].values).toEqual([20, 30, 40])
    const [none] = await drawings(book([placed(body, AT)], { extra: [...LINKS, nameRec('Vals', [...u8(0x1e), ...u16(5)])] }))
    expect(none.model!.groups[0].series[0].values).toEqual([7, 8, 9])
    const x = await parts(book([placed(body, AT)], { extra: [...LINKS, nameRec('Vals', abs(1, 3, 1))] }))
    expect(await x.text('xl/charts/chart1.xml')).toContain('<c:f>[0]!Vals</c:f>')
  })

  test('series go by their plot order (yi), automatic colors by their format number (iss)', async () => {
    const format = (order: number, iss: number) => nest(rec(0x1006, u16(0xffff), u16(order), u16(iss), u16(0)))
    const xml = await chartOf(
      chart([series({ ...EAST, formats: [format(1, 0)] }), series({ ...WEST, formats: [format(0, 1)] }), axes(0, catAxis(), valAxis(), group(bar()))]),
    )
    expect([...xml.matchAll(/<c:idx val="(\d)"\/><c:order val="(\d)"\/>/g)].map((m) => m[1] + m[2])).toEqual(['10', '01'])
    // West (written first) has format 1, East format 0
    expect([...xml.matchAll(/<c:spPr><a:solidFill><a:srgbClr val="(9999FF|993366)"/g)].map((m) => m[1])).toEqual(['993366', '9999FF'])
  })

  test('a text axis of dates does not become a date axis', async () => {
    const auto = async (flags: number) => {
      const ext = rec(0x1062, new Array(8).fill(u16(0)).flat(), u16(flags))
      const xml = await chartOf(chart([series(EAST), axes(0, catAxis(1, ext), valAxis(), group(bar()))]))
      return /<c:auto val="(\d)"/.exec(xml)![1]
    }
    expect(await auto(0x6f)).toBe('0')
    expect(await auto(0xef)).toBe('1')
  })

  test('an automatic title stays, a deleted one does not come back', async () => {
    const title = (flags: number, s = '') =>
      nest(rec(0x1025, new Array(24).fill(0), u16(flags), new Array(6).fill(0)), brai(0), ...(s ? [seriesText(s)] : []), rec(0x1027, u16(1), u16(0), u16(0)))
    const auto = await chartOf(simple(title(0x10)))
    expect(auto).toContain('<c:autoTitleDeleted val="0"/>')
    const gone = await chartOf(simple(title(0x40, 'Old')))
    expect(gone).not.toContain('<c:title>')
  })

  test("a text's own color and rotation", async () => {
    // fAutoColor (bit 0) off; 90 degrees to the left
    const title = nest(rec(0x1025, [0, 0, 0, 0], rgb('FF0000'), u8(0), new Array(16).fill(0), u16(0), u16(0), u16(0), u16(90)), brai(0), seriesText('Red'), rec(0x1027, u16(2), u16(0), u16(0)))
    const tick = rec(0x101e, u8(2), u8(0), u8(3), u8(1), rgb('00FF00'), u8(0), new Array(16).fill(0), u16(0), u16(0), u16(135))
    const xml = await chartOf(chart([series(EAST), axes(0, catAxis(1, tick), valAxis(), title, group(bar()))]))
    expect(xml).toContain('<c:rich><a:bodyPr rot="-5400000" vert="horz"/>')
    expect(xml).toContain('<a:srgbClr val="FF0000"/>')
    expect(xml).toMatch(/<c:catAx>.*<c:txPr><a:bodyPr rot="2700000" vert="horz"\/>.*<a:srgbClr val="00FF00"\/>.*<\/c:catAx>/)
    const flat = rec(0x101e, u8(2), u8(0), u8(3), u8(1), new Array(20).fill(0), u16(0x23), u16(0), u16(0))
    expect(await chartOf(chart([series(EAST), axes(0, catAxis(1, flat), valAxis(), group(bar()))]))).toContain('<a:bodyPr rot="0" vert="horz"/>')
  })

  test('colors varied by point: with a second series, and in a line, the colors are those of any other chart (#1379)', async () => {
    const flagged = (vary: number, ...inner: Bytes[]) => nest(rec(0x1014, new Array(16).fill(0), u16(vary), u16(0)), ...inner)
    const xml = (vary: number, ...more: Bytes[]) => chartOf(chart([series(EAST), ...more, axes(0, catAxis(), valAxis(), flagged(vary, bar()))]))
    const lined = (vary: number) => chartOf(chart([series(EAST), axes(0, catAxis(), valAxis(), flagged(vary, rec(0x1018, u16(0))))]))
    const said = (x: string) => x.replace('<c:varyColors val="1"/>', '<c:varyColors val="0"/>')
    expect(await xml(1, series(WEST))).toContain('<c:varyColors val="1"/>')
    expect(said(await xml(1, series(WEST)))).toBe(await xml(0, series(WEST)))
    expect(said(await lined(1))).toBe(await lined(0))
    // (one series of columns: no color is written, each has its own)
    expect(said(await xml(1))).not.toBe(await xml(0))
  })

  test('trend lines are not series; hidden cells, blanks, varied colors and label place are read', async () => {
    const trend = nest(rec(0x1003, u16(3), u16(1), u16(3), u16(3), u16(1), u16(0)), brai(1), rec(0x104a, u16(1)), rec(0x1045, u16(0)))
    const varied = nest(rec(0x1014, new Array(16).fill(0), u16(1), u16(0)), bar())
    const tick = rec(0x101e, u8(2), u8(0), u8(1), u8(1), new Array(4).fill(0), new Array(16).fill(0), u16(0x21), u16(0), u16(0))
    const xml = await chartOf(chart([series(EAST), trend, axes(0, catAxis(1, tick), valAxis(), varied), rec(0x1044, u16(0), u8(1), u8(0))]))
    expect(xml.split('<c:ser>')).toHaveLength(2)
    expect(xml).toContain('<c:plotVisOnly val="0"/><c:dispBlanksAs val="zero"/>')
    expect(xml).toContain('<c:varyColors val="1"/>')
    expect(xml).not.toContain('<c:spPr><a:solidFill><a:srgbClr val="9999FF"/>')
    expect(xml).toContain('<c:tickLblPos val="low"/>')
  })

  test('a chart after a text box, its shape in a CONTINUE record', async () => {
    const txo = (cch: number) => rec(0x01b6, u16(0), u16(0), new Array(6).fill(0), u16(cch), u16(cch ? 16 : 0), u32(0))
    const body = [rec(0x003c, u8(0), chars('hi')), rec(0x003c, new Array(16).fill(0))]
    for (const textbox of [cat(txo(2), ...body), txo(0)]) {
      const x = await parts(book([textbox, placed(simple(), AT, 1, 0, 0x003c)]))
      expect(x.names).toContain('xl/charts/chart1.xml')
    }
  })

  test('a second pair of axes', async () => {
    const xml = await chartOf(
      chart([series(EAST), series({ ...WEST, group: 1 }), axes(0, catAxis(), valAxis(), group(bar())), axes(1, catAxis(3), valAxis(), group(bar()))]),
    )
    expect(xml.match(/<c:barChart>/g)).toHaveLength(2)
    expect([...xml.matchAll(/<c:axId val="(\d)"\/><c:axId val="(\d)"\/><\/c:barChart>/g)].map((m) => m[1] + m[2])).toEqual(['12', '34'])
    expect(xml).toMatch(/<c:valAx><c:axId val="4"\/>.*<c:axPos val="r"\/>.*<c:crosses val="max"\/>/)
  })

  const LINE = rec(0x1018, u16(0))
  const pieRec = (start = 0, hole = 0) => rec(0x1019, u16(start), u16(hole), u16(0))
  const three = (rot = 20, tilt = 15, flags = 0) => rec(0x103a, u16(rot), u16(tilt), u16(30), u16(100), u16(100), u16(150), u16(flags))
  const xAxis = nest(rec(0x101d, u16(0), new Array(16).fill(0)), rec(0x101f, ...[0, 0, 0, 0, 0].map(f64), u16(0x1f)))
  const plain = (...groups: Bytes[]) => chart([series(EAST), axes(0, catAxis(), valAxis(), ...groups)])
  const scattered = (flags: number, ...more: Bytes[]) =>
    chart([series({ ...EAST, cat: WEST.val }), axes(0, xAxis, valAxis(), group(rec(0x101b, u16(100), u16(1), u16(flags)))), ...more])
  /** the chart as the viewer reads it */
  const read = async (body: Bytes) => {
    const [d] = await drawings(book([placed(body, AT)]))
    expect(d.model).toBeTruthy()
    return d.model!
  }

  test('lines, areas, radars, pies and doughnuts', async () => {
    const kinds: [Bytes, string][] = [[LINE, 'line'], [rec(0x101a, u16(0)), 'area'], [rec(0x103e, u16(0), u16(0)), 'radar'], [pieRec(), 'pie'], [pieRec(90, 40), 'doughnut']]
    for (const [kind, type] of kinds) {
      const m = await read(plain(group(kind)))
      expect(m.groups.map((g) => g.type)).toEqual([type as 'line'])
      expect(m.groups[0].series[0].values).toEqual([20, 30, 40])
      expect(m.groups[0].series[0].cats).toEqual(['Jan', 'Feb', 'Mar'])
    }
    const ring = (await read(plain(group(pieRec(90, 40))))).groups[0]
    expect([ring.holeSize, ring.firstSliceAng]).toEqual([40, 90])
    expect((await read(plain(group(rec(0x1040, u16(0), u16(0)))))).groups[0].radarStyle).toBe('filled')
    expect((await read(plain(group(rec(0x1018, u16(3)))))).groups[0].grouping).toBe('percentStacked')
    expect((await read(plain(group(rec(0x101a, u16(1)))))).groups[0].grouping).toBe('stacked')
  })

  test('a line series: its line, markers and smoothing; drop lines, high-low lines and up-down bars', async () => {
    const marker = rec(0x1009, rgb('FF0000'), u8(0), rgb('00FF00'), u8(0), u16(8), u16(0), u16(0), u16(0), u32(140))
    const smooth = rec(0x105d, u16(1))
    const crt = (id: number) => cat(rec(0x101c, u16(id)), line('112233'))
    const drop = nest(rec(0x103d, u16(150)), line('000000'), area('FFFFFF'))
    const body = chart([
      series({ ...EAST, formats: [dataFormat(0xffff, 0, line('0000FF'), marker, smooth)] }),
      series(WEST),
      axes(0, catAxis(), valAxis(), group(LINE, crt(0), crt(1), drop, drop)),
    ])
    const xml = await chartOf(body)
    expect(xml).toContain('<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="FF0000"/>')
    expect(xml).toContain('<c:smooth val="1"/>')
    expect(xml).toMatch(/<\/c:ser><c:dropLines>.*<\/c:dropLines><c:hiLowLines>.*<\/c:hiLowLines><c:upDownBars>/)
    const g = (await read(body)).groups[0]
    expect(g.series[0].line?.color.toLowerCase()).toBe('#0000ff')
    expect(g.series[0].marker?.symbol).toBe('circle')
    // the second series' automatic line: the palette's chart lines
    expect(g.series[1].line).toBeTruthy()
    expect(g.upDown).toBeTruthy()
  })

  test('scatter and bubble charts have their x values and two value axes', async () => {
    const m = await read(scattered(0))
    expect(m.groups[0].type).toBe('scatter')
    expect(m.groups[0].series[0].xs).toEqual([3, 4, 5])
    expect(m.groups[0].series[0].values).toEqual([20, 30, 40])
    expect(m.axes.map((a) => [a.kind, a.pos])).toEqual([['val', 'b'], ['val', 'l']])
    // a series line of style "none": markers alone
    const dots = chart([series({ ...EAST, formats: [dataFormat(0xffff, 0, line('000000', 5))] }), axes(0, xAxis, valAxis(), group(rec(0x101b, u16(100), u16(1), u16(0))))])
    expect((await read(dots)).groups[0].series[0].line).toBeNull()
    const sizes = nest(rec(0x1003, u16(1), u16(1), u16(3), u16(3), u16(1), u16(3)), brai(1, abs(1, 3, 1)), brai(2, abs(1, 3, 2)), brai(3, abs(1, 3, 2)), rec(0x1045, u16(0)))
    const bubbles = (await read(chart([sizes, axes(0, xAxis, valAxis(), group(rec(0x101b, u16(100), u16(1), u16(1))))]))).groups[0]
    expect(bubbles.type).toBe('bubble')
    expect(bubbles.series[0].sizes).toEqual([3, 4, 5])
  })

  test('pie of pie and bar of pie', async () => {
    const pop = (pst: number, auto: number, how: number, n = 2) => rec(0x1061, u8(pst), u8(auto), u16(how), u16(n), u16(10), u16(60), u16(80), f64(25), u16(0))
    const of = async (kind: Bytes, ...more: Bytes[]) => (await read(plain(group(kind, ...more)))).groups[0].ofPie!
    expect(await of(pop(2, 0, 0))).toMatchObject({ bar: true, split: 'pos', at: 2, size: 60, lines: null })
    expect(await of(pop(1, 1, 0))).toMatchObject({ bar: false, split: 'auto' })
    expect(await of(pop(1, 0, 1))).toMatchObject({ split: 'val', at: 25 })
    expect(await of(pop(1, 0, 2), cat(rec(0x101c, u16(2)), line('000000')))).toMatchObject({ split: 'percent', at: 10, lines: { color: expect.anything() } })
    const named = await read(plain(group(pop(1, 0, 3), rec(0x1067, u16(3), u8(0b101)))))
    expect([0, 1, 2].map((k) => !!named.groups[0].series[0].points[k]?.second)).toEqual([true, false, true])
  })

  test('3D charts keep their view', async () => {
    for (const [kind, flags, grouping] of [[bar(), 2, 'clustered'], [bar(), 0, 'standard'], [LINE, 0, 'standard'], [rec(0x101a, u16(0)), 0, 'standard'], [pieRec(), 0, undefined]] as const) {
      const m = await read(plain(group(kind, three(20, 25, flags))))
      expect(m.view3d).toMatchObject({ rotX: 25, rotY: 20 })
      expect(m.groups[0].three).toBe(true)
      if (grouping) expect(m.groups[0].grouping).toBe(grouping)
    }
  })

  test('combinations: columns with a line on a second axis', async () => {
    const m = await read(chart([series(EAST), series({ ...WEST, group: 1 }), axes(0, catAxis(), valAxis(), group(bar())), axes(1, catAxis(), valAxis(), group(LINE))]))
    expect(m.groups.map((g) => g.type)).toEqual(['bar', 'line'])
    expect(m.axes).toHaveLength(4)
  })

  test('data labels, of a series and of one point', async () => {
    const attached = (flags: number) => rec(0x100c, u16(flags))
    const own = nest(rec(0x1025, new Array(24).fill(0), u16(0x40), new Array(6).fill(0)), brai(0), rec(0x1027, u16(4), u16(0), u16(1)))
    const body = chart([series({ ...EAST, formats: [dataFormat(0xffff, 0, attached(2 | 0x10))] }), axes(0, catAxis(), valAxis(), group(pieRec())), own])
    const s = (await read(body)).groups[0].series[0]
    expect(s.labels).toMatchObject({ percent: true, category: true, value: false })
    expect(s.labels?.points?.[1]).toBeNull()
    expect(await chartOf(plain(group(bar())))).not.toContain('<c:dLbls>')
  })

  test('a chart that cannot be written keeps its place as a box, the ones next to it are not touched', async () => {
    const surface = plain(group(rec(0x103f, u16(1))))
    const x = await drawings(book([placed(surface, AT, 1), placed(chart([axes(0, catAxis(), valAxis(), group(bar()))]), AT, 2), placed(simple(), AT, 3)]))
    expect(x.map((d) => [d.kind, !!d.model])).toEqual([['chart', false], ['chart', false], ['chart', true]])
  })

  test('a chart sheet opens as a sheet with its chart, at its size', async () => {
    const points = (v: number) => u32(v * 65536)
    const body = cat(nest(rec(0x1002, u32(0), u32(0), points(600), points(300)), series(EAST), axes(0, catAxis(), valAxis(), group(LINE))))
    const bytes = xlsFile({ extra: LINKS, sheets: [{ name: 'Data 1', records: CELLS }, { name: 'Plot', type: 2, records: [body] }] })
    const engine = new Engine(() => {})
    await engine.open(new Blob([bytes]), { name: 'book.xls' })
    const [d] = (await engine.call('xlsx.drawings', [1])) as SheetDrawing[]
    expect(d.model!.groups[0].series[0].values).toEqual([20, 30, 40])
    expect(d.size).toEqual({ w: 800, h: 400 })
  })

  test('charts inside a group of shapes are at their parts of the group', async () => {
    // [MS-ODRAW]: a container's length counts the records of the shapes that follow in later pieces
    const art = (type: number, body: number[], ver = 0, len = body.length) => cat(u16(ver), u16(type), u32(len), body)
    const coords = (...r: number[]) => r.flatMap(u32)
    const obj = (kind: number, id: number) => rec(0x005d, u16(0x15), u16(18), u16(kind), u16(id), new Array(14).fill(0), u32(0))
    const head = art(0xf004, cat(art(0xf009, coords(0, 0, 1000, 1000), 1), art(0xf010, cat(u16(0), ...[1, 0, 2, 0, 5, 0, 12, 0].map(u16)))), 0xf)
    const child = (...r: number[]) => art(0xf004, art(0xf00f, coords(...r)), 0xf)
    const first = child(0, 0, 500, 1000)
    const second = child(500, 500, 1000, 1000)
    const group = art(0xf003, [...head], 0xf, head.length + first.length + second.length)
    const records = [
      rec(0x00ec, group), obj(0, 1),
      rec(0x00ec, first), obj(5, 2), simple(),
      rec(0x00ec, second), obj(5, 3), simple(),
      // and one after the group, on its own
      placed(simple(), AT, 4),
    ]
    const d = await drawings(book(records))
    expect(d.map((x) => [x.from!.c, x.from!.r, x.to!.c, x.to!.r])).toEqual([
      [1, 2, 3, 12],
      [3, 7, 5, 12],
      [3, 1, 8, 12],
    ])
  })

  test('a date axis: bounds and the crossing counted in months or years are the dates', async () => {
    const ext = (min: number, max: number, base: number, cross: number) => rec(0x1062, ...[min, max, 1, base, 1, 0, base, cross, 0x10 | 0x80 | 8].map(u16))
    const of = async (axis: Bytes, date1904 = false) => {
      const bytes = xlsFile({ extra: LINKS, date1904, sheets: [{ name: 'Data 1', records: [...CELLS, placed(chart([series(EAST), axes(0, catAxis(1, axis), valAxis(), group(bar()))]), AT)] }] })
      const xml = await (await parts(bytes)).text('xl/charts/chart1.xml')
      return ['max', 'min', 'crossesAt'].map((t) => Number(new RegExp(`<c:${t} val="([^"]*)"`).exec(xml)?.[1]))
    }
    const month = (year: number, m: number, base = 1900) => (year - base) * 12 + m
    // 1 January 2024 is serial 45292, 1 March 45352
    expect(await of(ext(month(2024, 0), month(2024, 2), 1, month(2024, 1)))).toEqual([45352, 45292, 45323])
    expect(await of(ext(124, 125, 2, 124))).toEqual([45658, 45292, 45292])
    expect(await of(ext(month(2024, 0, 1904), month(2024, 2, 1904), 1, month(2024, 1, 1904)), true)).toEqual([45352 - 1462, 45292 - 1462, 45323 - 1462])
    // days, and the days Excel 2007 writes under a month unit
    for (const base of [0, 1]) expect(await of(ext(45292, 45352, base, 45323))).toEqual([45352, 45292, 45323])
  })

  test('an object embedded in a chart sheet does not end the chart', async () => {
    const inner = cat(BOF(0x0020), nest(rec(0x1002, new Array(16).fill(0))), EOF())
    const body = cat(inner, nest(rec(0x1002, new Array(16).fill(0)), series(EAST), axes(0, catAxis(), valAxis(), group(bar()))))
    const bytes = xlsFile({ extra: LINKS, sheets: [{ name: 'Data 1', records: CELLS }, { name: 'Plot', type: 2, records: [body] }] })
    const engine = new Engine(() => {})
    await engine.open(new Blob([bytes]), { name: 'book.xls' })
    const [d] = (await engine.call('xlsx.drawings', [1])) as SheetDrawing[]
    expect(d.model?.groups[0].series[0].values).toEqual([20, 30, 40])
  })

  test('a chart sheet keeps its tab color, zoom and page, and is printed on one page', async () => {
    const setup = (paper: number, flags: number) => rec(0x00a1, u16(paper), u16(100), u16(1), u16(0), u16(0), u16(flags), u16(600), u16(600), f64(0.3), f64(0.4), u16(1))
    const plot = (name: string, ...page: Bytes[]) => ({
      name,
      type: 2,
      // (the values the chart keeps are records of cells, and WINDOW2 names a first row)
      records: [...page, nest(rec(0x1002, new Array(16).fill(0)), series(EAST), axes(0, catAxis(), valAxis(), group(bar()))), number(4, 1, 99), rec(0x023e, u16(4), u16(1), u16(0), u32(0))],
    })
    const looks = [
      rec(0x0862, u16(0x0862), u16(0), u32(0), u32(0), u32(20), u32(10)),
      rec(0x0014, str16('&CSales')),
      rec(0x0026, f64(0.5)),
      rec(0x0012, u16(1)),
      rec(0x00a0, u16(3), u16(4)),
    ]
    const sheets = [{ name: 'Data 1', records: CELLS }, plot('Look', ...looks, setup(9, 0)), plot('Upright', setup(9, 2)), plot('Unsaid', setup(0, 4)), plot('Unturned', setup(9, 0x40)), plot('None')]
    const engine = new Engine(() => {})
    await engine.open(new Blob([xlsFile({ extra: LINKS, sheets })]), { name: 'book.xls' })
    const z = await unzipBlob((await engine.call('save', [])) as Blob)
    expect(packageProblems(z)).toEqual([])
    const xml = [2, 3, 4, 5, 6].map((k) => new TextDecoder().decode(z[`xl/worksheets/sheet${k}.xml`]))
    expect(xml[0]).toContain('<sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr>')
    expect(xml[0]).toContain('<sheetView showGridLines="0" zoomScale="75" zoomScaleNormal="75" workbookViewId="0"/>')
    expect(xml[0]).toContain('<pageMargins left="0.5" right="0.75" top="1" bottom="1" header="0.3" footer="0.4"/><pageSetup paperSize="9" orientation="landscape"/><headerFooter><oddHeader>&amp;CSales</oddHeader></headerFooter>')
    expect(xml[0]).not.toContain('<sheetProtection')
    const pages = xml.map((x) => /<pageSetup [^>]*>/.exec(x)?.[0])
    expect(pages.slice(1)).toEqual(['<pageSetup paperSize="9" orientation="portrait"/>', '<pageSetup orientation="landscape"/>', '<pageSetup orientation="landscape" paperSize="9"/>', '<pageSetup orientation="landscape"/>'])
    for (const x of xml) {
      expect(x).toContain('<pageSetUpPr fitToPage="1"/>')
      expect(x).toContain('<sheetData></sheetData>')
    }
    // a page each
    const pdf = new TextDecoder('latin1').decode(await ((await engine.call('pdf', [])) as Blob).arrayBuffer())
    expect(pdf.match(/\/Type\s*\/Page\b/g)).toHaveLength(6)
  })

  test('a workbook with chart sheets is saved whole, also after its sheets changed (#1547)', async () => {
    const plot = (name: string, state = 0) => ({ name, state, type: 2, records: [cat(nest(rec(0x1002, new Array(16).fill(0)), series(EAST), axes(0, catAxis(), valAxis(), group(bar()))))] })
    // first, between the other sheets, hidden and last; a macro sheet, and a module, which has no cells
    const module = { name: 'Module1', type: 6, records: [] }
    const extra = [LINKS[0], rec(0x0017, u16(1), u16(0), u16(1), u16(1))]
    const bytes = xlsFile({ extra, sheets: [plot('Plot'), { name: 'Data 1', records: CELLS }, plot('Hidden', 1), { name: 'Macro1', type: 1, records: [label(0, 0, 'Go')] }, module, plot('Last')] })
    const saved = async (...ops: [string, ...unknown[]][]) => {
      const engine = new Engine(() => {})
      await engine.open(new Blob([bytes]), { name: 'book.xls' })
      for (const [name, ...args] of ops) await engine.call(name as 'xlsx.bookOp', args as never)
      const z = await unzipBlob((await engine.call('save', [])) as Blob)
      expect(packageProblems(z)).toEqual([])
      return z
    }
    const sheetsOf = (z: Record<string, Uint8Array>) => Object.keys(z).filter((p) => p.startsWith('xl/worksheets/sheet')).map((p) => new TextDecoder().decode(z[p]))
    const opened = sheetsOf(await saved())
    expect(opened).toHaveLength(6)
    for (const xml of opened) expect(xml).toMatch(/^<\?xml [^>]*>\s*<worksheet [^>]*>.*<\/worksheet>$/s)
    expect(opened.filter((xml) => xml.endsWith('<drawing r:id="rId1"/></worksheet>'))).toHaveLength(3)
    // what is typed beside the chart is saved, and so is a copy of the sheet with it
    const typed = await saved(['xlsx.set', 0, [{ r: 40, c: 1, input: 'typed' }]], ['xlsx.bookOp', { op: 'duplicate', index: 0 }])
    expect(sheetsOf(typed).filter((xml) => /<c r="B41"/.test(xml) && xml.includes('<drawing '))).toHaveLength(2)
    await saved(['xlsx.bookOp', { op: 'rename', index: 5, name: 'End' }], ['xlsx.bookOp', { op: 'move', from: 5, to: 0 }], ['xlsx.bookOp', { op: 'delete', index: 1 }])
  })

  test('places: hidden columns and tall rows, how the chart moves, a shape in a CONTINUE record', async () => {
    const x = await parts(book([colInfo(3, 3, 30, true), placed(simple(), AT, 1, 2), placed(simple(), [0, 0, 0, 0, 1, 1024, 1, 256], 2, 3, 0x003c)]))
    const xml = await x.text('xl/drawings/drawing1.xml')
    const [a, b] = xml.split('<xdr:twoCellAnchor ').slice(1)
    expect(a).toStartWith('editAs="oneCell"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>')
    expect(b).toStartWith('editAs="absolute">')
    expect(b).toContain('<xdr:to><xdr:col>1</xdr:col><xdr:colOff>609600</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>161925</xdr:rowOff></xdr:to>')
    // (a column is as wide as eight digits of the workbook's font ask: 80 px in Times New Roman 14, #1540)
    const times = await parts(book([placed(simple(), [0, 0, 0, 0, 1, 1024, 1, 256])], { fonts: [{ name: 'Times New Roman', size: 14 }, {}, {}, {}] }))
    expect(await times.text('xl/drawings/drawing1.xml')).toContain('<xdr:to><xdr:col>1</xdr:col><xdr:colOff>762000</xdr:colOff>')
  })

  test('a damaged chart does not keep the workbook from opening', async () => {
    const good = placed(simple(text('Sales', 1)), AT)
    for (let cut = 1; cut < good.length; cut += 7) {
      const x = await parts(book([good.slice(0, cut)]))
      expect(x.names).toContain('xl/worksheets/sheet1.xml')
    }
  })
})
