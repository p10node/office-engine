import { describe, expect, test } from 'bun:test'
import { convertCfb } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { ZipArchive } from '../src/core/zip'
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

  test('a second pair of axes', async () => {
    const xml = await chartOf(
      chart([series(EAST), series({ ...WEST, group: 1 }), axes(0, catAxis(), valAxis(), group(bar())), axes(1, catAxis(3), valAxis(), group(bar()))]),
    )
    expect(xml.match(/<c:barChart>/g)).toHaveLength(2)
    expect([...xml.matchAll(/<c:axId val="(\d)"\/><c:axId val="(\d)"\/><\/c:barChart>/g)].map((m) => m[1] + m[2])).toEqual(['12', '34'])
    expect(xml).toMatch(/<c:valAx><c:axId val="4"\/>.*<c:axPos val="r"\/>.*<c:crosses val="max"\/>/)
  })

  test('other kinds of charts are left out, the ones next to them are not', async () => {
    const other = (...kinds: Bytes[]) => chart([series(EAST), axes(0, catAxis(), valAxis(), ...kinds.map((k) => group(k)))])
    const lines = rec(0x1018, u16(0))
    const three = cat(bar(), rec(0x103a, new Array(14).fill(0)))
    const x = await parts(book([placed(other(lines), AT, 1), placed(other(bar(), lines), AT, 2), placed(other(three), AT, 3), placed(simple(), AT, 4)]))
    expect(x.names.filter((n) => n.startsWith('xl/charts/'))).toEqual(['xl/charts/chart1.xml'])
    const none = await parts(book([placed(other(lines), AT)]))
    expect(none.names.some((n) => /drawing|chart/.test(n))).toBe(false)
  })

  test('places: hidden columns and tall rows, how the chart moves, a shape in a CONTINUE record', async () => {
    const x = await parts(book([colInfo(3, 3, 30, true), placed(simple(), AT, 1, 2), placed(simple(), [0, 0, 0, 0, 1, 1024, 1, 256], 2, 3, 0x003c)]))
    const xml = await x.text('xl/drawings/drawing1.xml')
    const [a, b] = xml.split('<xdr:twoCellAnchor ').slice(1)
    expect(a).toStartWith('editAs="oneCell"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>')
    expect(b).toStartWith('editAs="absolute">')
    expect(b).toContain('<xdr:to><xdr:col>1</xdr:col><xdr:colOff>609600</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>161925</xdr:rowOff></xdr:to>')
  })

  test('a damaged chart does not keep the workbook from opening', async () => {
    const good = placed(simple(text('Sales', 1)), AT)
    for (let cut = 1; cut < good.length; cut += 7) {
      const x = await parts(book([good.slice(0, cut)]))
      expect(x.names).toContain('xl/worksheets/sheet1.xml')
    }
  })
})
