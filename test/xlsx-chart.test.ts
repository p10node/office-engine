import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { rowsToXlsx } from '../src/core/convert'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import type { ChartModel } from '../src/core/xlsx/chart'
import { niceScale, renderChart } from '../src/core/xlsx/chart-svg'
import { labelsAt } from '../src/core/xlsx/chart'
import { textWidth } from '../src/core/diagram/svg'
import { of2007 } from './office-2007'

const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

const ROWS = [
  ['Quarter', 'Sales', 'Cost'],
  ['Q1', '10', '4'],
  ['Q2', '20', '8'],
  ['Q3', '15', '9'],
]

/** a numeric data source: a reference and a cache whose values differ from the cells (so the test tells them apart) */
const numRef = (f: string, cache: number[], fmt = 'General') =>
  `<c:numRef><c:f>${f}</c:f><c:numCache><c:formatCode>${fmt}</c:formatCode><c:ptCount val="${cache.length}"/>${cache.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef>`
const strRef = (f: string, cache: string[]) =>
  `<c:strRef><c:f>${f}</c:f><c:strCache><c:ptCount val="${cache.length}"/>${cache.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:strCache></c:strRef>`
const ser = (i: number, name: string, val: string, extra = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${strRef(`Data!$${name}$1`, ['cached name'])}</c:tx>${extra}<c:cat>${strRef('Data!$A$2:$A$4', ['x', 'y', 'z'])}</c:cat><c:val>${val}</c:val></c:ser>`
const AXES = '<c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>'

/** a workbook whose sheet "Data" holds ROWS and one chart (its `plotArea` body given); `hideRow` hides a row (1-based); `visOnly`: its `c:plotVisOnly` */
async function withChart(plot: string, opts: { hideRow?: number; visOnly?: string; title?: string; titleXml?: string; style?: number; anchors?: number; view?: string } = {}): Promise<Blob> {
  const base = await rowsToXlsx(ROWS, 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const files = new Map<string, string>()
  let sheet = (await zip.text('xl/worksheets/sheet1.xml')).replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>')
  if (!sheet.includes('xmlns:r=')) sheet = sheet.replace('<worksheet ', `<worksheet xmlns:r="${R}" `)
  if (opts.hideRow) sheet = sheet.replace(`<row r="${opts.hideRow}">`, `<row r="${opts.hideRow}" hidden="1">`)
  files.set('xl/worksheets/sheet1.xml', sheet)
  files.set('xl/worksheets/_rels/sheet1.xml.rels', `${HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`)
  files.set('xl/drawings/_rels/drawing1.xml.rels', `${HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/chart" Target="../charts/chart1.xml"/></Relationships>`)
  files.set(
    'xl/drawings/drawing1.xml',
    `${HEAD}<xdr:wsDr ${NS}>${Array.from({ length: opts.anchors ?? 1 }, (_, k) => `<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${1 + k * 20}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${16 + k * 20}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${2 + k}" name="Chart ${1 + k}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`).join('')}</xdr:wsDr>`,
  )
  const title = opts.titleXml ?? (opts.title ? `<c:title><c:tx><c:rich><a:p><a:r><a:t>${opts.title}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : '')
  files.set('xl/charts/chart1.xml', `${HEAD}<c:chartSpace ${NS}>${opts.style ? `<c:style val="${opts.style}"/>` : ''}<c:chart>${title}${opts.view ?? ''}<c:plotArea><c:layout/>${plot}</c:plotArea><c:legend><c:legendPos val="b"/></c:legend>${opts.visOnly ?? '<c:plotVisOnly val="1"/>'}</c:chart></c:chartSpace>`)
  const ct = (await zip.text('[Content_Types].xml')).replace(
    '</Types>',
    '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
  )
  files.set('[Content_Types].xml', ct)
  return of2007(await rebuildZip(zip, files, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'))
}

async function modelOf(book: Blob, engine = new Engine(() => {})): Promise<{ model: ChartModel | undefined; engine: Engine; drawing: SheetDrawing }> {
  if (!(engine as unknown as { xlsx?: unknown }).xlsx) await engine.open(book, {})
  const [drawing] = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
  return { model: drawing?.model, engine, drawing }
}

const CLUSTERED = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${ser(1, 'C', numRef('Data!$C$2:$C$4', [2, 2, 2]))}<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart>${AXES}`

describe('xlsx charts: model', () => {
  test('series read from the cells, not the saved cache; names, categories, theme colors', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED, { title: 'Revenue' }))
    expect(model).toBeDefined()
    const g = model!.groups[0]
    expect(g).toMatchObject({ type: 'bar', dir: 'col', grouping: 'clustered', gapWidth: 150, axIds: ['1', '2'] })
    expect(g.series.map((s) => s.name)).toEqual(['Sales', 'Cost'])
    expect(g.series[0].cats).toEqual(['Q1', 'Q2', 'Q3'])
    expect(g.series[0].values).toEqual([10, 20, 15])
    expect(g.series[1].values).toEqual([4, 8, 9])
    // no spPr: the theme's first two accents
    expect(g.series[0].fill).toMatch(/^#[0-9a-f]{6}$/i)
    expect(g.series[0].fill).not.toBe(g.series[1].fill)
    expect(model!.title?.text).toBe('Revenue')
    expect(model!.legend?.pos).toBe('b')
    expect(model!.axes.map((a) => [a.id, a.kind, a.gridlines])).toEqual([['1', 'cat', false], ['2', 'val', true]])
  })

  test('a defined name or another workbook: the saved cache stands in', async () => {
    const plot = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('SalesRange', [7, 8, 9]))}${ser(1, 'C', numRef('[1]Data!$C$2:$C$4', [3, 2, 1]))}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].series.map((s) => s.values)).toEqual([[7, 8, 9], [3, 2, 1]])
    expect(model!.groups[0].series[0].marker).not.toBeNull()
  })

  test('hidden rows are left out of a chart of visible cells', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED, { hideRow: 3 }))
    expect(model!.groups[0].series[0].values).toEqual([10, 15])
    expect(model!.groups[0].series[0].cats).toEqual(['Q1', 'Q3'])
  })

  test('hidden rows are in a chart that does not ask for visible cells only', async () => {
    for (const visOnly of ['', '<c:plotVisOnly val="0"/>']) {
      const { model } = await modelOf(await withChart(CLUSTERED, { hideRow: 3, visOnly }))
      expect(model!.groups[0].series[0].values).toEqual([10, 20, 15])
      expect(model!.groups[0].series[0].cats).toEqual(['Q1', 'Q2', 'Q3'])
    }
    // (the element without a value says yes)
    const { model } = await modelOf(await withChart(CLUSTERED, { hideRow: 3, visOnly: '<c:plotVisOnly/>' }))
    expect(model!.groups[0].series[0].values).toEqual([10, 15])
  })

  describe('data labels taken from cells', () => {
    const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'
    /** a line of the sales, each point labelled with the cell beside it (the texts saved are others) */
    const labelled = (after = '') =>
      `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), `<c:dLbls>${[0, 1, 2]
        .map((i) => `<c:dLbl><c:idx val="${i}"/><c:tx><c:rich><a:bodyPr/><a:p><a:fld id="{00000000-0000-4000-8000-00000000000${i}}" type="CELLRANGE"><a:rPr/><a:t>[CELLRANGE]</a:t></a:fld></a:p></c:rich></c:tx><c:showVal val="0"/><c:extLst><c:ext ${C15}><c15:showDataLabelsRange val="1"/></c:ext></c:extLst></c:dLbl>`)
        .join('')}<c:showVal val="0"/><c:extLst><c:ext ${C15}><c15:showDataLabelsRange val="1"/></c:ext></c:extLst></c:dLbls>`).replace(
        '</c:ser>',
        `<c:extLst><c:ext ${C15}><c15:datalabelsRange><c15:f>Data!$C$2:$C$4</c15:f><c15:dlblRangeCache><c:ptCount val="3"/><c:pt idx="0"><c:v>old</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst></c:ser>`,
      )}${after}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const range = (m: ChartModel | undefined) => m!.groups[0].series[0].labelRange
    const partOf = async (engine: Engine) => {
      const blob = (await engine.call('save', [])) as Blob
      return { blob, xml: await (await ZipArchive.open(new BlobSource(blob))).text('xl/charts/chart1.xml') }
    }

    test('are what the cells say now, drawn at their points; an emptied cell has none', async () => {
      const { model, engine } = await modelOf(await withChart(labelled()))
      expect(range(model)).toEqual(['4', '8', '9'])
      const svg = renderChart(model!, 480, 300)
      expect(svg).not.toContain('CELLRANGE')
      await engine.call('xlsx.set', [0, [{ r: 2, c: 2, input: 'busy' }, { r: 3, c: 2, input: '' }]])
      const after = (await modelOf(new Blob(), engine)).model
      expect(range(after)).toEqual(['4', 'busy', ''])
      expect(renderChart(after!, 480, 300)).toContain('>busy</')
      expect(after!.groups[0].series[0].values).toEqual([10, 20, 15])
    })

    test('a text is in the number format of its cell too, as the cell shows it', async () => {
      const { engine } = await modelOf(await withChart(labelled()))
      await engine.call('xlsx.set', [0, [{ r: 1, c: 2, input: 'five' }, { r: 2, c: 2, input: 'secret' }, { r: 3, c: 2, input: '' }]])
      await engine.call('xlsx.format', [0, { r0: 1, c0: 2, r1: 3, c1: 2 }, { numFmt: '0;0;0;"n/a: "@' }])
      expect(range((await modelOf(new Blob(), engine)).model)).toEqual(['n/a: five', 'n/a: secret', ''])
      await engine.call('xlsx.format', [0, { r0: 2, c0: 2, r1: 2, c1: 2 }, { numFmt: ';;;' }])
      expect(range((await modelOf(new Blob(), engine)).model)).toEqual(['n/a: five', '', ''])
    })

    test('stay with their cells: rows above, taken back and made again, the sheet renamed, saved and opened again', async () => {
      const { engine } = await modelOf(await withChart(labelled()))
      await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
      expect((await partOf(engine)).xml).toContain('<c15:f>Data!$C$4:$C$6</c15:f>')
      await engine.call('xlsx.undo', [])
      expect((await partOf(engine)).xml).toContain('<c15:f>Data!$C$2:$C$4</c15:f>')
      expect(range((await modelOf(new Blob(), engine)).model)).toEqual(['4', '8', '9'])
      await engine.call('xlsx.redo', [])
      await engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: "It's new" }])
      expect(range((await modelOf(new Blob(), engine)).model)).toEqual(['4', '8', '9'])
      const { blob, xml } = await partOf(engine)
      expect(xml).toContain("<c15:f>'It''s new'!$C$4:$C$6</c15:f>")
      expect(xml.match(/type="CELLRANGE"/g)).toHaveLength(3)
      expect(range((await modelOf(blob)).model)).toEqual(['4', '8', '9'])
    })

    test('a copy of the sheet has those of its own cells', async () => {
      const { engine } = await modelOf(await withChart(labelled()))
      await engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
      await engine.call('xlsx.set', [1, [{ r: 1, c: 2, input: 'copy' }]])
      const of = async (sheet: number) => range(((await engine.call('xlsx.drawings', [sheet])) as SheetDrawing[])[0].model)
      expect(await of(0)).toEqual(['4', '8', '9'])
      expect(await of(1)).toEqual(['copy', '8', '9'])
    })

    test('hidden cells of the range give no text where only visible cells are shown', async () => {
      const { model } = await modelOf(await withChart(labelled(), { hideRow: 3 }))
      expect([range(model), model!.groups[0].series[0].values]).toEqual([['4', '9'], [10, 15]])
      const all = await modelOf(await withChart(labelled(), { hideRow: 3, visOnly: '<c:plotVisOnly val="0"/>' }))
      expect(range(all.model)).toEqual(['4', '8', '9'])
    })
  })

  test('an edited cell is in the chart read after the edit', async () => {
    const book = await withChart(CLUSTERED)
    const events: { event: string; data: { sheet?: number; done?: boolean } }[] = []
    const engine = new Engine((event, data) => events.push({ event, data: data as { sheet?: number; done?: boolean } }))
    await engine.open(book, {})
    await engine.call('xlsx.load', [0])
    while (!events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === 0 && e.data.done)) await new Promise((r) => setTimeout(r, 5))
    await engine.call('xlsx.set', [0, [{ r: 2, c: 1, input: '42' }]])
    const { model } = await modelOf(book, engine)
    expect(model!.groups[0].series[0].values).toEqual([10, 42, 15])
  })

  test('pie: one series, a color per slice; a single series titles the chart', async () => {
    const plot = `<c:pieChart><c:varyColors val="1"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), '<c:dPt><c:idx val="1"/><c:explosion val="20"/></c:dPt>')}<c:firstSliceAng val="90"/></c:pieChart>`
    const { model } = await modelOf(await withChart(plot))
    const s = model!.groups[0].series[0]
    expect(model!.groups[0].type).toBe('pie')
    expect(model!.groups[0].firstSliceAng).toBe(90)
    expect(Object.keys(s.points)).toEqual(['0', '1', '2'])
    expect(new Set(Object.values(s.points).map((p) => p.color)).size).toBe(3)
    expect(s.points[1].explosion).toBe(20)
    expect(model!.title?.text).toBe('Sales')
  })

  test('radar: read and drawn, a spoke per category, markers for style "marker"', async () => {
    const plot = `<c:radarChart><c:radarStyle val="marker"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}<c:axId val="1"/><c:axId val="2"/></c:radarChart>${AXES}`
    const { model, drawing } = await modelOf(await withChart(plot))
    expect(drawing.chart).toBe('radar')
    expect(model!.groups[0]).toMatchObject({ type: 'radar', radarStyle: 'marker' })
    expect(model!.groups[0].series[0].marker).not.toBeNull()
    const svg = renderChart(model!, 400, 300)
    for (const t of ['Q1', 'Q2', 'Q3']) expect(svg).toContain(`>${t}<`)
    expect(svg).toContain('<polygon')
    expect(svg).not.toContain('NaN')
  })

  test('bubble: sizes read from the cells, larger values drawn as larger bubbles', async () => {
    const bub = `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${strRef('Data!$B$1', ['x'])}</c:tx><c:xVal>${numRef('Data!$B$2:$B$4', [0, 0, 0])}</c:xVal><c:yVal>${numRef('Data!$C$2:$C$4', [0, 0, 0])}</c:yVal><c:bubbleSize>${numRef('Data!$B$2:$B$4', [1, 1, 1])}</c:bubbleSize></c:ser>`
    const plot = `<c:bubbleChart><c:varyColors val="0"/>${bub}<c:bubbleScale val="100"/><c:axId val="1"/><c:axId val="2"/></c:bubbleChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>`
    const { model } = await modelOf(await withChart(plot))
    const s = model!.groups[0].series[0]
    expect(s.sizes).toEqual([10, 20, 15])
    expect(s.xs).toEqual([10, 20, 15])
    const svg = renderChart(model!, 400, 300)
    const radii = [...svg.matchAll(/<circle [^>]*r="([\d.]+)"[^>]*fill="(?!none)/g)].map((m) => Number(m[1]))
    expect(radii.length).toBe(3)
    // drawn largest first: 20, 15, 10
    expect(radii[0]).toBeGreaterThan(radii[1])
    expect(radii[1]).toBeGreaterThan(radii[2])
  })

  test('stock: high-low lines and up-down bars between the first and last series', async () => {
    const plot = `<c:stockChart>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${ser(1, 'C', numRef('Data!$C$2:$C$4', [1, 1, 1]))}<c:hiLowLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln></c:spPr></c:hiLowLines><c:upDownBars><c:gapWidth val="100"/><c:upBars><c:spPr><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></c:spPr></c:upBars><c:downBars><c:spPr><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></c:spPr></c:downBars></c:upDownBars><c:axId val="1"/><c:axId val="2"/></c:stockChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].hiLow).toMatchObject({ color: '#112233' })
    const svg = renderChart(model!, 400, 300)
    // every quarter falls (Sales to Cost): three falling bars, three high-low lines
    expect(svg.match(/fill="#aa0000"/gi)?.length).toBe(3)
    expect(svg.match(/stroke="#112233"/gi)?.length).toBe(3)
  })

  test('surface: value bands in the legend and the plot filled by band', async () => {
    const plot = `<c:surfaceChart><c:wireframe val="0"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${ser(1, 'C', numRef('Data!$C$2:$C$4', [1, 1, 1]))}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surfaceChart>${AXES}<c:serAx><c:axId val="3"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].type).toBe('surface')
    expect(model!.axes.some((a) => a.kind === 'ser')).toBe(true)
    const svg = renderChart(model!, 400, 300)
    expect(svg).toContain('>0-5<')
    expect(svg).toContain('>15-20<')
    expect(svg).not.toContain('>20-25<')
    const colors = new Set([...svg.matchAll(/<rect [^>]*fill="(#[0-9a-f]{6})"/gi)].map((m) => m[1].toLowerCase()))
    expect(colors.size).toBeGreaterThanOrEqual(4)
    expect(svg).not.toContain('NaN')
  })
})

describe('xlsx charts: the legend of horizontal bars (#1724)', () => {
  const BARS = CLUSTERED.replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')
  const TREND = '<c:trendline><c:spPr><a:ln><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr><c:trendlineType val="linear"/></c:trendline>'
  /** the names of the legend from the left, or from the top */
  const legend = async (plot: string, change: (m: ChartModel) => void = () => {}) => {
    const { model } = await modelOf(await withChart(plot))
    change(model!)
    const at = [...renderChart(model!, 500, 300).matchAll(/<text x="([\d.-]+)" y="([\d.-]+)"[^>]*>(Sales|Cost|Linear \(\w+\))<\/text>/g)].map((m) => ({ x: Number(m[1]), y: Number(m[2]), t: m[3] }))
    return at.sort((a, b) => a.y - b.y || a.x - b.x).map((t) => t.t)
  }

  test('is from the top bar of a cluster down, wherever it stands', async () => {
    for (const pos of ['t', 'b', 'r', 'l', 'tr'] as const) expect(await legend(BARS, (m) => (m.legend!.pos = pos))).toEqual(['Cost', 'Sales'])
    expect(await legend(BARS.replace('<c:catAx><c:axId val="1"/>', '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="maxMin"/></c:scaling>'))).toEqual(['Sales', 'Cost'])
    // (a value axis from right to left leaves the bars where they are)
    expect(await legend(BARS.replace('<c:valAx><c:axId val="2"/>', '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="maxMin"/></c:scaling>'))).toEqual(['Cost', 'Sales'])
  })

  test('columns, stacked bars and trend lines are as they were; an entry taken out is that of its series', async () => {
    expect(await legend(CLUSTERED)).toEqual(['Sales', 'Cost'])
    for (const g of ['stacked', 'percentStacked']) expect(await legend(BARS.replace('<c:grouping val="clustered"/>', `<c:grouping val="${g}"/><c:overlap val="100"/>`))).toEqual(['Sales', 'Cost'])
    expect(await legend(BARS.replaceAll('<c:cat>', `${TREND}<c:cat>`))).toEqual(['Cost', 'Sales', 'Linear (Sales)', 'Linear (Cost)'])
    expect(await legend(BARS, (m) => (m.legend!.deleted = [0]))).toEqual(['Cost'])
  })
})

describe('xlsx charts: looks', () => {
  const colored = (spPr: string) => CLUSTERED.replace('<c:tx>', `<c:spPr>${spPr}</c:spPr><c:tx>`).replace(`${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}`, ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), `<c:spPr>${spPr}</c:spPr>`))

  test('a gradient fill is drawn as a gradient, a pattern fill as a pattern', async () => {
    const grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="1F4E79"/></a:gs><a:gs pos="100000"><a:srgbClr val="9DC3E6"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>'
    const { model } = await modelOf(await withChart(colored(grad)))
    const s = model!.groups[0].series[0]
    expect(s.fill?.toLowerCase()).toBe('#1f4e79')
    expect(s.look).toMatchObject({ kind: 'gradient', angle: 90, radial: false })
    const svg = renderChart(model!, 400, 300)
    expect(svg).toMatch(/<linearGradient id="de-fill\d+"[^>]*>.*stop-color="#9DC3E6"/i)
    expect(svg).toMatch(/<rect [^>]*fill="url\(#de-fill\d+\)"/)

    const patt = '<a:pattFill prst="dkDnDiag"><a:fgClr><a:srgbClr val="C55A11"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>'
    const { model: pm } = await modelOf(await withChart(colored(patt)))
    expect(pm!.groups[0].series[0].look).toMatchObject({ kind: 'pattern', preset: 'dkDnDiag', fg: '#c55a11', bg: '#ffffff' })
    // dkDnDiag: 2-cell runs stepping right a cell a row, in an 8 pt tile
    const tile = /<pattern id="de-fill\d+" width="10.667" height="10.667" viewBox="0 0 8 8"[^>]*><rect[^>]*fill="#ffffff"\/><path d="([^"]*)" fill="#c55a11"\/>/i.exec(renderChart(pm!, 400, 300))
    expect(tile?.[1].startsWith('M0 0h2v1h-2zM4 0h2v1h-2zM1 1h2v1h-2zM5 1h2v1h-2z')).toBe(true)
  })

  test('axis and legend text, gridlines and the plot area in the colors the file gives', async () => {
    const tx = (c: string) => `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>`
    const axes = `<c:catAx><c:axId val="1"/><c:axPos val="b"/>${tx('AA0001')}<c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="4B5563"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:majorGridlines>${tx('AA0002')}<c:crossAx val="1"/></c:valAx><c:spPr><a:solidFill><a:srgbClr val="374151"/></a:solidFill></c:spPr>`
    const plot = CLUSTERED.replace(AXES, axes)
    const book = await withChart(plot)
    const { model } = await modelOf(book)
    model!.legend!.text = { color: '#aa0003' }
    const svg = renderChart(model!, 400, 300)
    expect(svg).toMatch(/fill="#AA0001"[^>]*>Q1</i)
    expect(svg).toMatch(/fill="#AA0002"[^>]*>25</i)
    expect(svg).toMatch(/fill="#aa0003"[^>]*>Sales</)
    expect(svg).toMatch(/<line [^>]*stroke="#4B5563"[^>]*stroke-dasharray/i)
    expect(model!.plotFill?.toLowerCase()).toBe('#374151')
    expect(svg).toContain('fill="#374151"')
  })

  test('the theme gives the default grays; a dark built-in style a dark chart with light text', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    expect(model!.gridColor.toLowerCase()).toBe('#d9d9d9')
    expect(model!.textColor.toLowerCase()).toBe('#595959')
    const dark = await withChart(CLUSTERED, { style: 42 })
    const { model: dm } = await modelOf(dark)
    expect(dm!.bg).toBeTruthy()
    expect(dm!.textColor.toLowerCase()).toBe('#ffffff')
    // style 42 is the second of the dark row: the theme's accents in turn
    expect(dm!.groups[0].series.map((s) => s.fill)).toEqual(model!.groups[0].series.map((s) => s.fill))
    // style 3, one accent's shades: two series, two shades of accent 1
    const { model: mono } = await modelOf(await withChart(CLUSTERED, { style: 3 }))
    const [a, b] = mono!.groups[0].series.map((s) => s.fill)
    expect(a).not.toBe(b)
  })
})

describe('xlsx charts: drawing', () => {
  test('axis bounds as Excel picks them', () => {
    expect(niceScale(4, 20, { ticks: 6 })).toMatchObject({ min: 0, max: 25, ticks: [0, 5, 10, 15, 20, 25] })
    expect(niceScale(95, 100, { ticks: 5 }).min).toBeGreaterThan(80)
    expect(niceScale(-3, 8, { ticks: 6 }).ticks[0]).toBeLessThan(-2)
    expect(niceScale(0, 1, { min: 0, max: 1, major: 0.25 }).ticks).toEqual([0, 0.25, 0.5, 0.75, 1])
  })

  test('a clustered column chart: a bar per value, the categories, gridlines and the legend', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED, { title: 'Revenue' }))
    const svg = renderChart(model!, 480, 300)
    expect(svg.startsWith('<svg')).toBe(true)
    // nothing that runs or loads: url() only names the picture's own clip path, gradients and patterns
    expect(svg).not.toMatch(/<script|href=|url\((?!#de-)/i)
    const fills = new Set(model!.groups[0].series.map((s) => s.fill))
    const bars = [...svg.matchAll(/<rect [^>]*fill="([^"]+)"/g)].filter((m) => fills.has(m[1]))
    // 3 categories × 2 series, plus a legend swatch each
    expect(bars.length).toBe(8)
    for (const t of ['Revenue', 'Q1', 'Q2', 'Q3', 'Sales', 'Cost', '25']) expect(svg).toContain(`>${t}<`)
  })

  test('stacked bars, lines and pies draw without errors and with their values', async () => {
    const stacked = CLUSTERED.replace('<c:grouping val="clustered"/>', '<c:grouping val="stacked"/><c:overlap val="100"/>').replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')
    const line = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), '<c:dLbls><c:showVal val="1"/></c:dLbls>')}<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const doughnut = `<c:doughnutChart><c:varyColors val="1"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), '<c:dLbls><c:showPercent val="1"/></c:dLbls>')}<c:holeSize val="60"/></c:doughnutChart>`
    for (const plot of [stacked, line, doughnut]) {
      const { model } = await modelOf(await withChart(plot))
      const svg = renderChart(model!, 400, 260)
      expect(svg).toMatch(/^<svg[\s\S]*<\/svg>$/)
      expect(svg).not.toContain('NaN')
    }
    const { model: lm } = await modelOf(await withChart(line))
    expect(renderChart(lm!, 400, 260)).toContain('>20<')
    const { model: dm } = await modelOf(await withChart(doughnut))
    expect(renderChart(dm!, 400, 260)).toContain('>44%<')
  })

  test('100% stacked: the axis ends at 100%, with no step above', async () => {
    const pct = CLUSTERED.replace('<c:grouping val="clustered"/>', '<c:grouping val="percentStacked"/><c:overlap val="100"/>')
    const { model } = await modelOf(await withChart(pct))
    const svg = renderChart(model!, 400, 300)
    expect(svg).toContain('>100%<')
    expect(svg).not.toContain('>120%<')
    expect(svg).not.toContain('>110%<')
  })

  test('a title from a cell: the cell text, not the automatic one', async () => {
    const titleXml = `<c:title><c:tx>${strRef('Data!$C$1', ['cached title'])}</c:tx></c:title>`
    const { model } = await modelOf(await withChart(CLUSTERED, { titleXml }))
    expect(model!.title?.text).toBe('Cost')
  })

  test('pie: a negative value is a slice of its magnitude, its label keeps the sign', async () => {
    const plot = `<c:pieChart><c:varyColors val="1"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}</c:pieChart>`
    const { model } = await modelOf(await withChart(plot))
    const s = model!.groups[0].series[0]
    s.values = [-10, 20, 30]
    s.labels = { value: true, percent: false, category: false, series: false }
    const svg = renderChart(model!, 400, 260)
    expect(svg.match(/<path d="M[^"]* A/g)?.length).toBe(3)
    expect(svg).toContain('>-10<')
  })

  const SCATTER = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/><c:xVal>${numRef('Data!$B$2:$B$4', [1, 2, 3])}</c:xVal><c:yVal>${numRef('Data!$C$2:$C$4', [1, 2, 3])}</c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
  /** the x position of each value label in a rendered chart, by its text */
  const labelX = (svg: string) => Object.fromEntries([...svg.matchAll(/<text x="([\d.]+)"[^>]*>(\d+)</g)].map((m) => [m[2], Number(m[1])]))

  test('scatter: a point missing its X is not drawn; labels stay with their points', async () => {
    const { model } = await modelOf(await withChart(SCATTER))
    const s = model!.groups[0].series[0]
    s.labels = { value: true, percent: false, category: false, series: false }
    // values no axis shows as a tick label
    s.xs = [1, null, 3]
    s.values = [517, 733, 951]
    let at = labelX(renderChart(model!, 400, 260))
    expect('733' in at).toBe(false)
    expect(at['517'] < at['951']).toBe(true)
    // a missing Y: the next points keep their own labels
    s.xs = [1, 2, 3]
    s.values = [null, 733, 951]
    at = labelX(renderChart(model!, 400, 260))
    expect(at['733'] < at['951']).toBe(true)
  })

  test('series stop at the plot area when the axis range leaves values outside it', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    const val = model!.axes.find((a) => a.kind === 'val')!
    val.max = 5
    const svg = renderChart(model!, 400, 260)
    expect(svg).toContain('<clipPath id="de-plot">')
    expect(svg).toMatch(/<g clip-path="url\(#de-plot\)">[\s\S]*<\/g>/)
  })
})

describe('xlsx charts: scatter points on the category axis of lines or columns (#1605)', () => {
  const DOT = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="12"/></c:marker>'
  const scatter = (x: string, y: number[], ids = ['1', '2'], more = '') =>
    `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="5"/><c:order val="5"/>${DOT}${more}${x && `<c:xVal>${x}</c:xVal>`}<c:yVal><c:numLit><c:ptCount val="${y.length}"/>${y.map((v, k) => (Number.isNaN(v) ? '' : `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numLit></c:yVal></c:ser><c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:scatterChart>`
  const lit = (x: number[]) => `<c:numLit><c:ptCount val="${x.length}"/>${x.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit>`
  const COLS = CLUSTERED.replace(AXES, '')
  const LINES = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`
  const draw = async (plot: string, change: (m: ChartModel) => void = () => {}) => {
    const { model } = await modelOf(await withChart(plot))
    model!.legend = undefined
    change(model!)
    const svg = renderChart(model!, 500, 300)
    const name = (t: string) => Number(svg.match(new RegExp(`<text x="([\\d.]+)"[^>]*>${t}</text>`))?.[1])
    return { svg, dots: [...svg.matchAll(/<circle cx="([\d.-]+)"/g)].map((m) => Number(m[1])), names: ['Q1', 'Q2', 'Q3'].map(name) }
  }

  test('the axis keeps the names; a point without an X value stands at the category of its number', async () => {
    for (const first of [LINES, COLS]) {
      const { svg, dots, names } = await draw(first + scatter('', [NaN, 6]) + AXES)
      expect(names.every(Number.isFinite)).toBe(true)
      expect(dots).toHaveLength(1)
      expect(dots[0]).toBeCloseTo(names[1], 1)
      expect(svg).not.toMatch(/>0\.5</)
    }
  })

  test('X values count the categories from 1, also between two of them, and the other way round on a reversed axis', async () => {
    const plot = LINES + scatter(lit([1, 2.5, 3]), [5, 6, 7]) + AXES
    for (const reverse of [false, true]) {
      const { dots, names } = await draw(plot, (m) => (m.axes.find((a) => a.kind !== 'val')!.reverse = reverse))
      expect(dots[0]).toBeCloseTo(names[0], 1)
      expect(dots[1]).toBeCloseTo((names[1] + names[2]) / 2, 1)
      expect(dots[2]).toBeCloseTo(names[2], 1)
      expect(names[0] < names[2]).toBe(!reverse)
    }
  })

  test('one past the categories is not drawn, nor is its label; more points than names make more places', async () => {
    const labels = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
    const far = await draw(LINES + scatter(lit([2, 40, -7]), [5, 6789, 6788], ['1', '2'], labels) + AXES, (m) => (m.axes.find((a) => a.kind === 'val')!.max = 7000))
    expect(far.dots).toHaveLength(1)
    expect(far.svg).not.toMatch(/>678\d</)
    const more = await draw(LINES + scatter('', [5, 6, 7, 8, 9]) + AXES)
    expect(more.dots).toHaveLength(5)
    expect(more.dots.slice(0, 3).map(Math.round)).toEqual(more.names.map(Math.round))
  })

  test('one at a name that the line has no value for keeps its place', async () => {
    for (const left of [2, 0]) {
      const { dots, names } = await draw(LINES + scatter(lit([1, 3]), [5, 6]) + AXES, (m) => (m.groups[0].series[0].values = m.groups[0].series[0].values.slice(0, left)))
      expect(dots.map(Math.round)).toEqual([names[0], names[2]].map(Math.round))
    }
  })

  test('error bars and a trend line of theirs go with the points', async () => {
    const extra = '<c:trendline><c:spPr><a:ln><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln></c:spPr><c:trendlineType val="linear"/></c:trendline><c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:val val="1"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="654321"/></a:solidFill></a:ln></c:spPr></c:errBars>'
    const { svg, dots } = await draw(LINES + scatter(lit([1, 3]), [5, 7], ['1', '2'], extra) + AXES)
    const trend = svg.match(/<path d="M([\d.]+) [\d.]+ L([\d.]+) [\d.]+"[^>]*stroke="#123456"/)!
    expect([Number(trend[1]), Number(trend[2])].map(Math.round)).toEqual(dots.map(Math.round))
    const bars = [...svg.matchAll(/<line x1="([\d.]+)" y1="[\d.]+" x2="\1"[^>]*stroke="#654321"/g)].map((m) => Math.round(Number(m[1])))
    expect(bars).toEqual(dots.map(Math.round))
  })

  test('on a date axis an X value is a date; without them the points have the dates of the categories', async () => {
    const plot = (x: string) => LINES + scatter(x, [5, 6, 7]) + AXES
    const dates = [45000, 45001, 45010]
    const at = async (x: string) =>
      draw(plot(x), (m) => {
        m.axes.find((a) => a.kind !== 'val')!.kind = 'date'
        for (const s of m.groups[0].series) (s.catValues = dates), (s.marker = { ...m.groups[1].series[0].marker! })
      })
    for (const x of ['', lit(dates)]) {
      const { dots } = await at(x)
      expect(dots).toHaveLength(6)
      expect(dots.slice(3).map(Math.round)).toEqual(dots.slice(0, 3).map(Math.round))
      expect((dots[2] - dots[1]) / (dots[1] - dots[0])).toBeCloseTo(9, 0)
    }
  })

  test('on an axis of months the ends of months stand over the values of the line, error bars too', async () => {
    const bars = '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:noEndCap val="1"/><c:val val="1"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="654321"/></a:solidFill></a:ln></c:spPr></c:errBars>'
    // 31 January, 28 February and 30 April
    const dates = [46053, 46081, 46142]
    const { svg, dots } = await draw(LINES.replace('<c:cat>', `${bars}<c:cat>`) + scatter(lit(dates), [5, 6, 7], ['1', '2'], bars) + AXES, (m) => {
      const [cat, value] = [m.axes.find((a) => a.kind !== 'val')!, m.axes.find((a) => a.kind === 'val')!]
      ;(cat.kind = 'date'), (value.onTicks = true)
      for (const s of m.groups[0].series) (s.catValues = dates), (s.marker = { ...m.groups[1].series[0].marker! })
    })
    expect(dots).toHaveLength(6)
    expect(dots.slice(3)).toEqual(dots.slice(0, 3))
    const at = [...svg.matchAll(/<line x1="([\d.]+)" y1="[\d.]+" x2="\1"[^>]*stroke="#654321"/g)].map((m) => Math.round(Number(m[1])))
    expect(at).toEqual(dots.map(Math.round))
  })

  test('with bubbles on the same axis it stays one of numbers', async () => {
    const both = LINES + scatter(lit([1, 3]), [5, 6]) + scatter(lit([2, 4]), [5, 6]).replaceAll('scatterChart', 'bubbleChart').replace('<c:scatterStyle val="lineMarker"/>', '').replaceAll('<c:idx val="5"/><c:order val="5"/>', '<c:idx val="6"/><c:order val="6"/>')
    const { names, dots, svg } = await draw(both + AXES)
    expect(names.some(Number.isFinite)).toBe(false)
    const at = (t: number) => Number(svg.match(new RegExp(`<text x="([\\d.]+)"[^>]*text-anchor="middle"[^>]*>${t}</text>`))?.[1])
    expect(dots.slice(-2).map(Math.round)).toEqual([at(1), at(3)].map(Math.round))
  })

  test('one on axes of its own has its own numbers, as before', async () => {
    const own = '<c:valAx><c:axId val="3"/><c:axPos val="b"/><c:crossAx val="4"/></c:valAx><c:valAx><c:axId val="4"/><c:axPos val="r"/><c:crossAx val="3"/><c:crosses val="max"/></c:valAx>'
    const { names, dots } = await draw(LINES + scatter(lit([10, 20, 30]), [5, 6, 7], ['3', '4']) + AXES + own)
    expect(names.some(Number.isFinite)).toBe(false)
    expect(dots).toHaveLength(3)
  })
})

describe('xlsx charts: files that ask for more than they hold', () => {
  test('a saved point count is capped before anything is allocated for it', async () => {
    const huge = `<c:numRef><c:f>SalesRange</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1000000000"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="999999999"><c:v>8</c:v></c:pt></c:numCache></c:numRef>`
    const plot = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', huge)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    const values = model!.groups[0].series[0].values
    expect(values.length).toBeLessThanOrEqual(100_000)
    expect(values[0]).toBe(7)
  })

  test('a scatter series without X values numbers its points', async () => {
    const yOnly = `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${strRef('Data!$B$1', ['y'])}</c:tx><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/></c:marker><c:yVal>${numRef('Data!$B$2:$B$4', [0, 0, 0])}</c:yVal></c:ser>`
    const plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/>${yOnly}<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].series[0].xs).toBeUndefined()
    // three markers, plus the legend's
    expect(renderChart(model!, 400, 260).match(/<circle /g)?.length).toBe(4)
  })

  test('a doughnut of two series draws two rings', async () => {
    const plot = `<c:doughnutChart><c:varyColors val="1"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${ser(1, 'C', numRef('Data!$C$2:$C$4', [1, 1, 1]))}<c:holeSize val="50"/></c:doughnutChart>`
    const { model } = await modelOf(await withChart(plot))
    // three slices a ring
    expect(renderChart(model!, 400, 300).match(/<path d="M[^"]* A[^"]* L[^"]* A[^"]*Z"/g)?.length).toBe(6)
  })

  test('bars on an axis of negative values only start at its top, the bound nearest zero', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    const s = model!.groups[0].series
    s[0].values = [-95, -92, -95]
    s[1].values = [-95, -95, -95]
    const val = model!.axes.find((a) => a.kind === 'val')!
    val.min = -100
    val.max = -90
    const fills = new Set(s.map((x) => x.fill))
    // the bars, inside the plot area (the legend's swatches come before it): per category the first series, then the second
    const plotted = renderChart(model!, 400, 260).split('<g clip-path')[1]
    const heights = [...plotted.matchAll(/<rect [^>]*height="([\d.]+)"[^>]*fill="([^"]+)"/g)].filter((m) => fills.has(m[2])).map((m) => Number(m[1]))
    // -95 reaches further from -90 than -92 does
    expect(heights[0]).toBeGreaterThan(heights[2])
  })
})

describe('xlsx charts: large series, log axes, hidden points, markers', () => {
  const LINE = (extra = '') => `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${extra}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`

  test('three series of 50,000 points each are drawn (no spread past the argument limit)', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    const g = model!.groups[0]
    const big = Array.from({ length: 50_000 }, (_, k) => k % 97)
    g.series = [0, 1, 2].map((i) => ({ ...g.series[i % g.series.length], values: big, cats: big.map(String) }))
    // (without the limit on a picture's size, which 150,000 bars are past: what is tested is that they are not spread
    // into arguments)
    expect(() => renderChart(model!, 400, 260, Infinity)).not.toThrow()
  })

  test('a log X axis places 10 halfway between 1 and 100', async () => {
    const xy = `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${strRef('Data!$B$1', ['y'])}</c:tx><c:marker><c:symbol val="circle"/></c:marker><c:xVal>${numRef('Data!$B$2:$B$4', [0, 0, 0])}</c:xVal><c:yVal>${numRef('Data!$C$2:$C$4', [0, 0, 0])}</c:yVal></c:ser>`
    const plot = `<c:scatterChart><c:scatterStyle val="marker"/>${xy}<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:scaling><c:logBase val="10"/></c:scaling><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    const { model } = await modelOf(await withChart(plot))
    model!.groups[0].series[0].xs = [1, 10, 100]
    model!.legend = undefined
    const xs = [...renderChart(model!, 400, 260).matchAll(/<circle cx="([\d.]+)"/g)].map((m) => Number(m[1]))
    expect(xs.length).toBe(3)
    expect(Math.abs(xs[1] - (xs[0] + xs[2]) / 2)).toBeLessThan(1)
  })

  test('a log value axis takes its bounds from the positive values; zero is left out', async () => {
    const { model } = await modelOf(await withChart(LINE()))
    model!.groups[0].series[0].values = [0, 10, 100]
    model!.axes.find((a) => a.kind === 'val')!.logBase = 10
    const svg = renderChart(model!, 400, 260)
    expect(svg).not.toMatch(/E-1[0-2]</)
    expect(svg).toContain('>10<')
  })

  test('the points\' own colors and labels are counted among the points shown, as in Excel', async () => {
    const own = (k: number) => `<c:dPt><c:idx val="${k}"/><c:spPr><a:solidFill><a:srgbClr val="${['FF0000', '00FF00', '0000FF'][k]}"/></a:solidFill></c:spPr></c:dPt>`
    const said = (k: number) => `<c:dLbl><c:idx val="${k}"/><c:tx><c:rich><a:p><a:r><a:t>text ${k}</a:t></a:r></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl>`
    const more = `${own(1)}${own(2)}<c:dLbls>${said(1)}${said(2)}<c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`
    const plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), more)}<c:axId val="1"/><c:axId val="2"/></c:barChart>${AXES}`
    const shown = async (hideRow?: number) => {
      const { model } = await modelOf(await withChart(plot, { hideRow }))
      const s = model!.groups[0].series[0]
      const texts = [...renderChart(model!, 400, 260).matchAll(/>(text \d|10|20|15)</g)].map((x) => x[1]).filter((t) => t.startsWith('text'))
      return [s.values.map((v, k) => [v, s.points[k]?.color?.toLowerCase()]), texts]
    }
    expect(await shown()).toEqual([[[10, undefined], [20, '#00ff00'], [15, '#0000ff']], ['text 1', 'text 2']])
    // without Q2 (row 3) the second point shown is Q3, without Q1 it is Q3 too
    expect(await shown(3)).toEqual([[[10, undefined], [15, '#00ff00']], ['text 1']])
    expect(await shown(2)).toEqual([[[20, undefined], [15, '#00ff00']], ['text 1']])
  })

  test('a line chart that turns its markers off has none on series without their own', async () => {
    const { model } = await modelOf(await withChart(LINE('<c:marker val="0"/>')))
    expect(model!.groups[0].series[0].marker).toBeNull()
    const { model: on } = await modelOf(await withChart(LINE()))
    expect(on!.groups[0].series[0].marker).not.toBeNull()
  })
})

describe('xlsx charts: labels inside the end of a bar (#1723)', () => {
  /** the bars of 100, 1 and `last`, the label of each saying `label 100` and so on, with its width measured as drawn */
  const draw = async (dir: 'bar' | 'col', last = 0, of: { reverse?: boolean; crosses?: 'max' } = {}) => {
    const plot = CLUSTERED.replace('<c:barDir val="col"/>', `<c:barDir val="${dir}"/>`)
    const { model } = await modelOf(await withChart(plot))
    const g = model!.groups[0]
    g.series = [{ ...g.series[0], values: [100, 1, last], labels: { value: true, category: false, series: false, percent: false, pos: 'inEnd', format: '"label "0' } }]
    model!.legend = undefined
    model!.axes.find((a) => a.id === g.axIds[1])!.reverse = !!of.reverse
    if (of.crosses) model!.axes.find((a) => a.id === g.axIds[0])!.crosses = of.crosses
    const svg = renderChart(model!, 500, 300)
    const bars = [...svg.split('clip-path="url(#de-plot)"')[1].matchAll(/<rect x="([\d.-]+)" y="([\d.-]+)" width="([\d.-]+)" height="([\d.-]+)"/g)].map((m) => m.slice(1).map(Number))
    const labels = [...svg.matchAll(/<text x="([\d.-]+)" y="([\d.-]+)"[^>]*>(-?label \d+)<\/text>/g)].map((m) => ({ x: Number(m[1]), y: Number(m[2]), half: textWidth(m[3], 12) / 2 }))
    return { bars, labels }
  }

  test('one longer than its bar begins at the base, not over the names; a longer bar has it at its end', async () => {
    const { bars, labels } = await draw('bar')
    const base = bars[0][0]
    const starts = labels.map((l) => l.x - l.half)
    expect(starts[0]).toBeGreaterThan(base + bars[0][2] / 2)
    for (const s of starts.slice(1)) {
      expect(s).toBeGreaterThan(base)
      expect(s).toBeLessThan(base + 12)
    }
  })

  test('the same upright', async () => {
    const up = await draw('col')
    const foot = up.bars[0][1] + up.bars[0][3]
    // (the labels of 1 and 0 stand on the axis: their middle is above it)
    for (const l of up.labels.slice(1)) expect(l.y).toBeLessThan(foot)
    expect(up.labels[0].y).toBeLessThan(foot - up.bars[0][3] / 2)
  })

  test('in a stack only one at the axis moves: one of a later part reaches back over the part before it', async () => {
    const plot = CLUSTERED.replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>').replace('<c:grouping val="clustered"/>', '<c:grouping val="percentStacked"/><c:overlap val="100"/>')
    const { model } = await modelOf(await withChart(plot))
    const g = model!.groups[0]
    const labels = { value: true, category: false, series: false, percent: false, pos: 'inEnd' as const, format: '"label "0' }
    g.series = [1, 98, 2].map((v) => ({ ...g.series[0], values: [v], labels }))
    model!.legend = undefined
    const svg = renderChart(model!, 500, 300)
    const [x, , w] = svg.match(/<clipPath id="de-plot"><rect x="([\d.-]+)" y="([\d.-]+)" width="([\d.-]+)"/)!.slice(1).map(Number)
    const at = (v: number) => { const m = Number(svg.match(new RegExp(`<text x="([\\d.-]+)"[^>]*>label ${v}</text>`))![1]); const half = textWidth(`label ${v}`, 12) / 2; return [m - half, m + half] }
    // (the clip has a margin of 6 px)
    expect(at(1)[0]).toBeGreaterThan(x + 6)
    for (const v of [98, 2]) expect(at(v)[1]).toBeLessThan(x + w - 6)
  })

  test('none goes to the side the names are on: a zero on a reversed axis, a negative value, bars from the highest value', async () => {
    const back = await draw('bar', 0, { reverse: true })
    const right = back.bars[0][0] + back.bars[0][2]
    for (const l of back.labels.slice(1)) expect(l.x + l.half).toBeLessThan(right)
    const down = await draw('col', 0, { reverse: true })
    for (const l of down.labels.slice(1)) expect(l.y).toBeGreaterThan(down.bars[0][1])
    // (at the end of its bar, and past the axis to the free side)
    const less = await draw('bar', -2)
    expect(less.labels[2].x - less.labels[2].half).toBeGreaterThan(less.bars[2][0])
    expect(less.labels[2].x + less.labels[2].half).toBeGreaterThan(less.bars[0][0])
    // (the names are at the right of the highest value, the bars go from there to the left)
    const from = await draw('bar', 99, { crosses: 'max' })
    expect(from.labels[2].x + from.labels[2].half).toBeLessThan(from.bars[2][0] + from.bars[2][2])
  })
})

describe('xlsx charts: axis formats, labels at the edge, empty cells, date axes, axis crossings', () => {
  const LINE = (extra = '') => `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), extra)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
  /** the points of the first line path drawn in the plot */
  const linePoints = (svg: string) => {
    const d = /<path d="(M[^"]*)"[^>]*stroke=/.exec(svg.split('<g clip-path')[1])?.[1] ?? ''
    return [...d.matchAll(/[ML]([\d.]+) ([\d.]+)/g)].map((m) => ({ x: Number(m[1]), y: Number(m[2]) }))
  }

  test('a scatter X axis linked to its source is written in the X values\' format, not the Y values\'', async () => {
    const xy = `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx>${strRef('Data!$B$1', ['y'])}</c:tx><c:xVal>${numRef('Data!$B$2:$B$4', [0, 0, 0])}</c:xVal><c:yVal>${numRef('Data!$C$2:$C$4', [0, 0, 0], '0%')}</c:yVal></c:ser>`
    const plot = `<c:scatterChart><c:scatterStyle val="marker"/>${xy}<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    const { model } = await modelOf(await withChart(plot))
    const s = model!.groups[0].series[0]
    s.xs = [1, 2, 3]
    s.values = [0.1, 0.2, 0.3]
    s.format = '0%'
    const svg = renderChart(model!, 400, 260)
    expect(svg).toContain('>20%<')
    expect(svg).not.toMatch(/>[123]00%</)
  })

  test('a data label beside a point on the plot\'s edge is drawn outside the plot\'s clipping', async () => {
    const { model } = await modelOf(await withChart(LINE('<c:dLbls><c:showVal val="1"/></c:dLbls>')))
    model!.axes.find((a) => a.kind === 'val')!.max = 20
    const svg = renderChart(model!, 400, 260)
    const clip = svg.indexOf('<g clip-path')
    const closed = svg.indexOf('</g>', clip)
    // Q2 is 20, the axis maximum: its label sits above the plot
    expect(svg.lastIndexOf('>20<')).toBeGreaterThan(closed)
  })

  test('empty cells in a line: a gap, zero or spanned, as the chart says', async () => {
    const { model } = await modelOf(await withChart(LINE()))
    model!.groups[0].series[0].values = [10, null, 15]
    model!.blanks = 'gap'
    expect(linePoints(renderChart(model!, 400, 260)).length).toBe(0)
    model!.blanks = 'span'
    expect(linePoints(renderChart(model!, 400, 260)).length).toBe(2)
    model!.blanks = 'zero'
    expect(linePoints(renderChart(model!, 400, 260)).length).toBe(3)
  })

  test('a date axis places its points by date: a gap of eight days is eight times one of a day', async () => {
    const { model } = await modelOf(await withChart(LINE()))
    model!.axes.find((a) => a.kind === 'cat')!.kind = 'date'
    model!.groups[0].series[0].catValues = [46000, 46001, 46009]
    const [a, b, c] = linePoints(renderChart(model!, 400, 260))
    expect(Math.abs((c.x - b.x) / (b.x - a.x) - 8)).toBeLessThan(0.05)
  })

  test('columns grow from where the category axis crosses: at the top when it crosses at the maximum', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    const fills = new Set(model!.groups[0].series.map((s) => s.fill))
    const tops = (svg: string) => [...svg.split('<g clip-path')[1].matchAll(/<rect [^>]*y="([\d.]+)"[^>]*fill="([^"]+)"/g)].filter((m) => fills.has(m[2])).map((m) => Number(m[1]))
    const atZero = tops(renderChart(model!, 400, 260))
    model!.axes.find((a) => a.kind === 'cat')!.crosses = 'max'
    const atMax = tops(renderChart(model!, 400, 260))
    // from the top every column starts at the same place, the axis maximum
    expect(new Set(atMax).size).toBe(1)
    expect(atMax[0]).toBeLessThan(Math.min(...atZero))
  })

  test('a range given in full keeps its empty cells at the end as points', async () => {
    // B2:B6 reaches two rows past the filled ones
    const plot = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$6', [1, 1, 1, 1, 1]))}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].series[0].values).toEqual([10, 20, 15, null, null])
  })

  test('empty cells shown as zero are inside the axis range', async () => {
    const { model } = await modelOf(await withChart(LINE()))
    model!.groups[0].series[0].values = [90, null, 100]
    model!.blanks = 'zero'
    const svg = renderChart(model!, 400, 260)
    // the axis reaches down to the zero, and the line's three points are all inside the plot
    expect(svg).toContain('>0<')
    const plot = /<clipPath id="de-plot"><rect x="[\d.]+" y="([\d.]+)" width="[\d.]+" height="([\d.]+)"/.exec(svg)!
    const bottom = Number(plot[1]) + Number(plot[2])
    expect(linePoints(svg).every((p) => p.y <= bottom)).toBe(true)
  })

  test('values all alike keep zero in view; a bound fixed past the values still gives the axis a span', () => {
    expect(niceScale(10, 10)).toMatchObject({ min: 0 })
    const above = niceScale(4, 20, { min: 30 })
    expect(above.min).toBe(30)
    expect(above.max).toBeGreaterThan(30)
    expect(above.ticks.length).toBeGreaterThan(1)
    const below = niceScale(4, 20, { max: 2 })
    expect(below.max).toBe(2)
    expect(below.min).toBeLessThan(2)
  })

  test('columns of equal values have a height', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    for (const s of model!.groups[0].series) s.values = [10, 10, 10]
    const fills = new Set(model!.groups[0].series.map((s) => s.fill))
    const heights = [...renderChart(model!, 400, 260).split('<g clip-path')[1].matchAll(/<rect [^>]*height="([\d.]+)"[^>]*fill="([^"]+)"/g)].filter((m) => fills.has(m[2])).map((m) => Number(m[1]))
    expect(heights.length).toBe(6)
    expect(heights.every((h) => h > 10)).toBe(true)
  })

  test('an Excel 2010 style number (142) the XML reader already took out of its AlternateContent is style 42', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED, { style: 142 }))
    expect(model!.textColor.toLowerCase()).toBe('#ffffff')
  })
})

describe('xlsx charts: hostile input', () => {
  const cached = (n: number, ptCount: number | string = n) =>
    `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${ptCount}"/>${Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>${i}</c:v></c:pt>`).join('')}</c:numLit>`

  test('a dash named after an inherited key ("constructor") is drawn solid', async () => {
    const dashed = `<c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="constructor"/></a:ln></c:spPr>`
    const plot = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 2, 3]), dashed)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    const svg = renderChart(model!, 400, 260)
    expect(svg).toContain('<path')
    expect(svg).not.toContain('stroke-dasharray')
  })

  test('a group named after an inherited key (<c:constructor>) is skipped, and the chart beside it kept', async () => {
    const { model } = await modelOf(await withChart(`<c:constructor>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}</c:constructor>${CLUSTERED}`))
    expect(model!.groups.map((g) => g.type)).toEqual(['bar'])
    // a model of plain data: what the worker posts
    expect(() => structuredClone(model)).not.toThrow()
  })

  test('an empty pie group beside a bar group draws the bars', async () => {
    const { model } = await modelOf(await withChart(`<c:pieChart><c:varyColors val="1"/></c:pieChart>${CLUSTERED}`))
    expect(model!.groups.map((g) => g.type)).toEqual(['bar'])
    expect(renderChart(model!, 400, 260)).toContain('<rect')
    // a model made elsewhere with the empty group still draws
    model!.groups.unshift({ ...model!.groups[0], type: 'pie', series: [] })
    expect(() => renderChart(model!, 400, 260)).not.toThrow()
  })

  test('a point count that is not a whole number is read as the whole part', async () => {
    const plot = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', `<c:numRef><c:f>SalesRange</c:f>${cached(3, '3.5').replace(/c:numLit/g, 'c:numCache')}</c:numRef>`)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].series[0].values).toEqual([0, 1, 2])
  })

  test('more series than Excel allows: the placeholder', async () => {
    const many = Array.from({ length: 256 }, (_, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val>${cached(1)}</c:val></c:ser>`).join('')
    const { model, drawing } = await modelOf(await withChart(`<c:lineChart><c:grouping val="standard"/>${many}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`))
    expect(model).toBeUndefined()
    expect(drawing.chart).toBe('line')
  })

  test('saved values past the chart-wide budget: the placeholder, not a chart of millions of points', async () => {
    // 30 series of a saved count of 100 000 each: within the cap of one cache, past the chart's
    const many = Array.from({ length: 30 }, (_, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val>${cached(1, 100_000)}</c:val></c:ser>`).join('')
    const { model } = await modelOf(await withChart(`<c:lineChart><c:grouping val="standard"/>${many}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`))
    expect(model).toBeUndefined()
  })

  test('a reference of many areas counts its cells together: its saved values stand in', async () => {
    // 200 areas of 300 cells: each is small, together they are past the cap of one reference
    const areas = Array.from({ length: 200 }, () => 'Data!$B$1:$B$300').join(',')
    const plot = `<c:lineChart><c:grouping val="standard"/>${ser(0, 'B', numRef(`(${areas})`, [5, 6, 7]))}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${AXES}`
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].series[0].values).toEqual([5, 6, 7])
  })

  test('a chart shown by several anchors is read once, each anchor with a model of its own', async () => {
    const engine = new Engine(() => {})
    await engine.open(await withChart(CLUSTERED, { anchors: 3 }), {})
    const pkg = (engine as unknown as { xlsx: { pkg: { xml: (part: string) => Promise<unknown> } } }).xlsx.pkg
    const xml = pkg.xml.bind(pkg)
    let reads = 0
    pkg.xml = (part) => ((reads += part.endsWith('chart1.xml') ? 1 : 0), xml(part))
    const drawings = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
    expect(drawings.length).toBe(3)
    expect(reads).toBe(1)
    expect(drawings.every((d) => d.model?.groups[0].series.length === 2)).toBe(true)
    expect(new Set(drawings.map((d) => d.model)).size).toBe(3)
  })

  test('a gap width, overlap and hole size outside what Excel takes are kept to it', async () => {
    const plot = CLUSTERED.replace('<c:gapWidth val="150"/>', '<c:gapWidth val="-100"/><c:overlap val="-400"/>')
    const { model } = await modelOf(await withChart(plot))
    expect(model!.groups[0].gapWidth).toBe(0)
    expect(model!.groups[0].overlap).toBe(-100)
    expect(renderChart(model!, 400, 260)).not.toContain('NaN')
    const ring = `<c:doughnutChart><c:varyColors val="1"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}<c:holeSize val="5000"/></c:doughnutChart>`
    expect((await modelOf(await withChart(ring))).model!.groups[0].holeSize).toBe(90)
  })

  test('a control character in a title is left out, so the picture stays well-formed XML', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED, { title: 'Sales&#1;\u{1F4C8} 2026' }))
    const svg = renderChart(model!, 400, 260)
    expect(svg).toContain('Sales\u{1F4C8} 2026')
    expect(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(svg)).toBe(false)
    expect(renderChart({ ...model!, title: { ...model!.title!, text: 'a\uD800b' } }, 400, 260)).toContain('>ab<')
  })

  test('fixed bounds the wrong way round or a step of zero still give a scale', () => {
    for (const opts of [{ min: 10, max: 2 }, { major: 0 }, { min: 0, max: 0 }, { major: Infinity }, { min: NaN, max: Infinity }]) {
      const s = niceScale(1, 9, opts)
      expect(Number.isFinite(s.min) && Number.isFinite(s.max) && s.max > s.min).toBe(true)
      expect(s.ticks.length).toBeGreaterThan(1)
      expect(s.ticks.every(Number.isFinite)).toBe(true)
    }
  })
})

describe('xlsx charts: capitals, and turned labels of a value axis (#1726)', () => {
  const texts = (svg: string) => [...svg.matchAll(/<text [^>]*>(.*?)<\/text>/g)].map((m) => m[1].replace(/<[^>]*>/g, ''))
  const tx = (rPr: string, body = '') => `<c:txPr><a:bodyPr${body}/><a:p><a:pPr><a:defRPr${rPr}/></a:pPr></a:p></c:txPr>`
  const rich = (rPr: string, text: string, def = '') => `<c:title><c:tx><c:rich><a:p><a:pPr><a:defRPr${def}/></a:pPr><a:r><a:rPr${rPr}/><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:title>`
  const axes = (cat: string, value: string) => AXES.replace('<c:axPos val="b"/>', `<c:axPos val="b"/>${cat}`).replace('<c:axPos val="l"/>', `<c:axPos val="l"/>${value}`)
  const withAxes = (cat: string, value: string, dir = 'col') => CLUSTERED.replace(AXES, axes(cat, value)).replace('<c:barDir val="col"/>', `<c:barDir val="${dir}"/>`)

  test('titles, axis labels and data labels are in capitals where their text says so', async () => {
    const labels = `<c:dLbls>${tx(' cap="all"')}<c:showSerName val="1"/></c:dLbls>`
    const { model } = await modelOf(await withChart(withAxes(rich(' cap="all"', 'Forecast revenue') + tx(' cap="all"'), rich('', 'In euros', ' cap="all"')).replace('<c:cat>', `${labels}<c:cat>`), { titleXml: rich(' cap="none"', 'Kept', ' cap="all"') }))
    model!.legend!.text = { cap: 'all' }
    model!.groups[0].series[0].cats = ['Jan', 'straße', 'Mar']
    const all = texts(renderChart(model!, 600, 400))
    for (const t of ['FORECAST REVENUE', 'IN EUROS', 'Kept', 'JAN', 'STRASSE', 'SALES', 'COST']) expect(all).toContain(t)
    expect(all.filter((t) => t === 'SALES')).toHaveLength(4)
    expect(all).not.toContain('Sales')
  })

  test('small capitals of a title and of a data label are smaller than the others', async () => {
    const labels = `<c:dLbls>${tx(' cap="small" sz="1000"')}<c:showSerName val="1"/></c:dLbls>`
    const { model } = await modelOf(await withChart(CLUSTERED.replace('<c:cat>', `${labels}<c:cat>`), { titleXml: rich(' cap="small" sz="2000"', 'Net Income 2026') }))
    expect(model!.title!.runs!.flat().map((r) => [r.text, r.size])).toEqual([['N', 20], ['ET', 16], [' I', 20], ['NCOME', 16], [' 2026', 20]])
    const all = texts(renderChart(model!, 600, 400))
    expect(all).toContain('NET INCOME 2026')
    expect(all.filter((t) => t === 'SALES')).toHaveLength(3)
  })

  const turned = (svg: string) => [...svg.matchAll(/<g transform="rotate\((-?[\d.]+) (\d+) (\d+)\)"><text x="([\d.]+)" y="[\d.]+"([^>]*)>([\d.]+)</g)].map((m) => ({ by: Number(m[1]), x: Number(m[2]), y: Number(m[3]), anchor: m[5].match(/text-anchor="(\w+)"/)?.[1] ?? 'start', text: m[6] }))

  test('the numbers under horizontal bars are turned as the file says, each at its gridline, and the plot leaves them room', async () => {
    const plain = await modelOf(await withChart(withAxes('', '', 'bar')))
    const foot = (svg: string) => {
      const b = svg.match(/<clipPath id="de-plot"><rect x="[\d.-]+" y="([\d.-]+)" width="[\d.]+" height="([\d.]+)"/)!
      return Number(b[1]) + Number(b[2])
    }
    for (const by of [-90, 90, -45]) {
      const { model } = await modelOf(await withChart(withAxes('', tx('', ` rot="${by * 60000}"`), 'bar')))
      model!.axes.find((a) => a.kind === 'val')!.format = '0000'
      const svg = renderChart(model!, 500, 300)
      const at = turned(svg)
      expect(at.length).toBeGreaterThan(3)
      expect(at.map((t) => t.by)).toEqual(at.map(() => by))
      expect(at[0].anchor).toBe(by < 0 ? 'end' : 'start')
      const grid = [...svg.matchAll(/<line x1="([\d.]+)" y1="[\d.]+" x2="\1"/g)].map((m) => Number(m[1]))
      for (const t of at) expect(grid.some((x) => Math.abs(x - t.x) <= 1)).toBe(true)
      expect(foot(svg)).toBeLessThan(foot(renderChart(plain.model!, 500, 300)) - 5)
    }
  })

  test('those beside columns too: fewer where they would lie over each other; none are turned without an angle', async () => {
    const { model } = await modelOf(await withChart(withAxes('', tx('', ' rot="-5400000"'))))
    const v = model!.axes.find((a) => a.kind === 'val')!
    Object.assign(v, { min: 0, max: 20, major: 1, format: '0000.00' })
    const at = turned(renderChart(model!, 500, 260))
    expect(at.length).toBeGreaterThan(1)
    for (const [k, t] of at.entries()) if (k) expect(at[k - 1].y - t.y).toBeGreaterThan(textWidth(t.text, (model!.fontSize * 96) / 72))
    v.rot = 0
    expect(turned(renderChart(model!, 500, 260))).toEqual([])
  })

  test('X values of a scatter chart are turned as well', async () => {
    const xy = `<c:scatterChart><c:scatterStyle val="marker"/><c:ser><c:idx val="0"/><c:order val="0"/><c:marker><c:symbol val="circle"/></c:marker><c:xVal>${numRef('Data!$B$2:$B$4', [0, 0, 0])}</c:xVal><c:yVal>${numRef('Data!$C$2:$C$4', [0, 0, 0])}</c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:numFmt formatCode="0000" sourceLinked="0"/>${tx('', ' rot="-5400000"')}<c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    const { model } = await modelOf(await withChart(xy))
    const at = turned(renderChart(model!, 500, 300))
    expect(at.length).toBeGreaterThan(2)
    for (const t of at) expect([t.by, t.anchor, t.text.length]).toEqual([-90, 'end', 4])
  })

  test('a number is never cut: a long one has its room, and where the plot would have too little left none is turned', async () => {
    for (const dir of ['col', 'bar'])
      for (const by of [-90, -45, 60]) {
        const { model } = await modelOf(await withChart(withAxes('', tx('', ` rot="${by * 60000}"`), dir)))
        const v = model!.axes.find((a) => a.kind === 'val')!
        Object.assign(v, { min: 0, max: 20, format: '0000000000.00' })
        const at = turned(renderChart(model!, 480, 320))
        expect(at.length).toBeGreaterThan(1)
        for (const t of at) expect(t.text).toHaveLength(13)
        v.format = '0" kilograms of apples and of pears, sold in all the shops of the year"'
        const svg = renderChart(model!, 480, 320)
        expect(svg).not.toContain('…')
        expect(svg).not.toContain('rotate(')
      }

    // (under horizontal bars, where level ones would lie over each other, they may take more of the chart)
    const { model } = await modelOf(await withChart(withAxes('', tx('', ' rot="-5400000"'), 'bar')))
    model!.axes.find((a) => a.kind === 'val')!.format = '0,000.00" dollars a year"'
    expect(renderChart(model!, 480, 280)).toMatch(/rotate\(-90 \d+ \d+\)"><text [^>]*>[\d,.]+ dollars a year</)
  })

  test('beside an upright axis a slanted label ends at its tick, whatever its length', async () => {
    for (const by of [-45, 45]) {
      const { model } = await modelOf(await withChart(withAxes('', tx('', ` rot="${by * 60000}"`))))
      const v = model!.axes.find((a) => a.kind === 'val')!
      Object.assign(v, { min: 0, max: 20, format: '[=0]0;00000.00' })
      const at = turned(renderChart(model!, 500, 300))
      expect(at.length).toBeGreaterThan(3)
      expect(new Set(at.map((t) => t.text.length)).size).toBe(2)
      for (const t of at) expect([t.anchor, t.x]).toEqual(['end', at[0].x])
    }
  })
})

describe('xlsx charts: as Excel draws them', () => {
  test('automatic bounds leave 5 % of the span past the values, in as many steps as the axis has room for', () => {
    expect(niceScale(1, 4, { ticks: 10 })).toMatchObject({ min: 0, max: 4.5 })
    expect(niceScale(1, 4, { ticks: 10 }).ticks).toHaveLength(10)
    expect(niceScale(-0.185, 0.194, { ticks: 10 })).toMatchObject({ min: -0.25, max: 0.25 })
    expect(niceScale(0, 13, { ticks: 7 })).toMatchObject({ min: 0, max: 14, ticks: [0, 2, 4, 6, 8, 10, 12, 14] })
    // values close together far from zero: the axis starts below them, not at zero
    expect(niceScale(95, 100, { ticks: 10 }).min).toBeGreaterThan(90)
  })

  test("a title's size, weight and color from its paragraph's defaults, under the run's own", async () => {
    const titleXml = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1600" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="en-US" sz="1100"/><a:t>Big</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    const { model } = await modelOf(await withChart(CLUSTERED, { titleXml }))
    expect(model!.title).toMatchObject({ text: 'Big', size: 11, bold: true, color: '#ff0000' })
  })

  test('an automatic title is a lone series\' own name, else "Chart Title"; none without a title element', async () => {
    const lone = (tx: string) => `<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>${tx}<c:val>${numRef('Data!$B$2:$B$4', [1, 1, 1])}</c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>${AXES}`
    const titleXml = '<c:title><c:overlay val="0"/></c:title>'
    expect((await modelOf(await withChart(lone(''), { titleXml }))).model!.title?.text).toBe('Chart Title')
    expect((await modelOf(await withChart(lone(`<c:tx>${strRef('Data!$B$1', ['x'])}</c:tx>`), { titleXml }))).model!.title?.text).toBe('Sales')
    expect((await modelOf(await withChart(lone('')))).model!.title).toBeUndefined()
  })

  test('a scatter series whose X values are text is numbered 1, 2, 3', async () => {
    const plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/><c:xVal>${strRef('Data!$A$2:$A$4', ['x', 'y', 'z'])}</c:xVal><c:yVal>${numRef('Data!$B$2:$B$4', [1, 2, 3])}</c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
    const { model } = await modelOf(await withChart(plot))
    const s = model!.groups[0].series[0]
    expect(s.xs).toBeUndefined()
    expect(s.values).toEqual([10, 20, 15])
    // three markers on the line
    expect(renderChart(model!, 400, 300).match(/<polygon /g)?.length).toBeGreaterThanOrEqual(3)
  })

  test('a point with a label of its own: shown elsewhere, or hidden', async () => {
    const dLbls = '<c:dLbls><c:dLbl><c:idx val="0"/><c:dLblPos val="outEnd"/><c:showVal val="1"/></c:dLbl><c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl><c:dLblPos val="ctr"/><c:showVal val="1"/></c:dLbls>'
    const plot = CLUSTERED.replace(ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1])), ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), dLbls))
    const { model } = await modelOf(await withChart(plot))
    const s = model!.groups[0].series[0]
    expect(labelsAt(s, 0)?.pos).toBe('outEnd')
    expect(labelsAt(s, 1)?.pos).toBe('ctr')
    expect(labelsAt(s, 2)).toBeUndefined()
    const svg = renderChart(model!, 400, 300)
    // the data labels are drawn after the clipped series
    const layer = svg.slice(svg.lastIndexOf('</g>'))
    expect(layer).toMatch(/>10</)
    expect(layer).toMatch(/>20</)
    expect(layer).not.toMatch(/>15</)
    // the label past its bar's end sits above it; the centered one inside its bar
    const textY = (t: string) => Number(new RegExp(`<text [^>]*y="([\\d.]+)"[^>]*>${t}<`).exec(layer)![1])
    const bars = [...svg.matchAll(/<rect x="[\d.]+" y="([\d.]+)" width="[\d.]+" height="([\d.]+)" fill="([^"]+)"/g)].filter((m) => m[3] === s.fill)
    expect(textY('10')).toBeLessThan(Number(bars[0][1]))
    expect(textY('20')).toBeGreaterThan(Number(bars[1][1]))
  })

  test('a date axis gives each month (or year) a band where the dates fall on the firsts, as its base unit says', async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    const cat = model!.axes.find((a) => a.kind === 'cat')!
    cat.kind = 'date'
    // 1 Jan, 1 Feb and 1 Mar 2020: a month apart, a band each, not 31 and 29 days apart
    for (const s of model!.groups[0].series) s.catValues = [43831, 43862, 43891]
    const widths = (svg: string) => [...svg.split('clip-path="url(#de-plot)"')[1].matchAll(/<rect [^>]*width="([\d.]+)"/g)].map((m) => Number(m[1]))
    const monthly = widths(renderChart(model!, 480, 300))
    expect(Math.min(...monthly)).toBeGreaterThan(30)
    // told to count days, they are days apart: much narrower bars
    cat.baseUnit = 'days'
    expect(Math.max(...widths(renderChart(model!, 480, 300)))).toBeLessThan(Math.min(...monthly) / 10)
  })

  test("categories in the axis' own format; a combination's labels from the category axis it shows", async () => {
    const { model } = await modelOf(await withChart(CLUSTERED))
    const cat = model!.axes.find((a) => a.kind === 'cat')!
    for (const s of model!.groups[0].series) s.catValues = [43831, 43862, 43891]
    cat.format = 'mmm'
    const svg = renderChart(model!, 480, 300)
    for (const m of ['Jan', 'Feb', 'Mar']) expect(svg).toContain(`>${m}<`)
    // the first group's axis deleted, a second group's shown: its labels are drawn
    cat.deleted = true
    model!.axes.push({ ...cat, id: '9', deleted: false })
    model!.groups.push({ ...model!.groups[0], type: 'line', axIds: ['9', '2'], series: [model!.groups[0].series[1]] })
    expect(renderChart(model!, 480, 300)).toContain('>Feb<')
  })

  test("a horizontal bar chart's clusters run from the bottom up: the first series lowest", async () => {
    const { model } = await modelOf(await withChart(CLUSTERED.replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')))
    const [a, b] = model!.groups[0].series
    // the bars, not the legend's keys
    const svg = renderChart(model!, 400, 300).split('clip-path="url(#de-plot)"')[1]
    const firstY = (fill: string) => Number([...svg.matchAll(/<rect x="[\d.]+" y="([\d.]+)"[^>]*fill="([^"]+)"/g)].find((m) => m[2] === fill)![1])
    expect(firstY(a.fill!)).toBeGreaterThan(firstY(b.fill!))
  })

  test('category labels at the angle the file fixes; wrapped at their spaces where they do not fit flat', async () => {
    const turned = AXES.replace('<c:axPos val="b"/>', '<c:axPos val="b"/><c:txPr><a:bodyPr rot="-5400000"/><a:p><a:pPr><a:defRPr/></a:pPr></a:p></c:txPr>')
    const { model } = await modelOf(await withChart(CLUSTERED.replace(AXES, turned)))
    expect(model!.axes[0].rot).toBe(-90)
    expect(renderChart(model!, 400, 300)).toContain('rotate(-90 ')
    const auto = AXES.replace('<c:axPos val="b"/>', '<c:axPos val="b"/><c:txPr><a:bodyPr rot="-60000000"/><a:p><a:pPr><a:defRPr/></a:pPr></a:p></c:txPr>')
    const { model: m2 } = await modelOf(await withChart(CLUSTERED.replace(AXES, auto)))
    expect(m2!.axes[0].rot).toBeUndefined()
    m2!.groups[0].series[0].cats = ['A long axis label, which has multiple line 1', 'A long axis label, which has multiple line 2', 'A long axis label, which has multiple line 3']
    const svg = renderChart(m2!, 480, 300)
    expect(svg).not.toContain('rotate(')
    // each label in lines of its words
    expect(svg).toContain('>A long axis label,<')
    expect(svg).toContain('>line 3<')
  })
})

describe('xlsx charts: 3D', () => {
  const VIEW = '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:depthPercent val="100"/><c:rAngAx val="1"/></c:view3D>'
  const bar3d = (shape = 'box', grouping = 'clustered') =>
    `<c:bar3DChart><c:barDir val="col"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${ser(1, 'C', numRef('Data!$C$2:$C$4', [2, 2, 2]))}<c:gapWidth val="150"/><c:shape val="${shape}"/><c:axId val="1"/><c:axId val="2"/>${grouping === 'standard' ? '<c:axId val="3"/>' : ''}</c:bar3DChart>${AXES}${grouping === 'standard' ? '<c:serAx><c:axId val="3"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>' : ''}`
  const polys = (svg: string, fill: string) => [...svg.matchAll(/<polygon [^>]*fill="([^"]+)"/g)].filter((m) => m[1].toLowerCase() === fill.toLowerCase()).length

  test('the view, walls and shape are read; a 3D chart says it is one', async () => {
    const { model } = await modelOf(await withChart(bar3d('cylinder'), { view: VIEW.replace('<c:rAngAx val="1"/>', '<c:rAngAx val="0"/><c:perspective val="40"/>') + '<c:backWall><c:spPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></c:spPr></c:backWall>' }))
    expect(model!.view3d).toMatchObject({ rotX: 15, rotY: 20, rightAngle: false, perspective: 40, depthPercent: 100 })
    expect(model!.view3d!.back?.fill?.toLowerCase()).toBe('#eeeeee')
    expect(model!.groups[0]).toMatchObject({ three: true, shape: 'cylinder', gapDepth: 150 })
  })

  test('3D columns: a box per value, its front in the series color and its top and side shaded darker', async () => {
    const { model } = await modelOf(await withChart(bar3d(), { view: VIEW }))
    const svg = renderChart(model!, 480, 300)
    expect(svg).not.toContain('NaN')
    const [a, b] = model!.groups[0].series
    // the fronts (a polygon each, three categories) and the legend's keys (rects)
    expect(polys(svg, a.fill!)).toBe(3)
    expect(polys(svg, b.fill!)).toBe(3)
    // tops and right sides: shades of the series colors, no lighter than them
    const shaded = [...svg.matchAll(/<polygon [^>]*fill="(#[0-9a-f]{6})"/gi)].map((m) => m[1].toLowerCase()).filter((c) => c !== a.fill && c !== b.fill)
    expect(shaded.length).toBeGreaterThanOrEqual(12)
  })

  test('cylinders, cones and pyramids: round sides shaded along a gradient, a cone narrowing to its tip', async () => {
    for (const shape of ['cylinder', 'cone', 'coneToMax', 'pyramid', 'pyramidToMax']) {
      const { model } = await modelOf(await withChart(bar3d(shape), { view: VIEW }))
      const svg = renderChart(model!, 480, 300)
      expect(svg).not.toContain('NaN')
      if (shape.startsWith('c')) expect(svg).toMatch(/<linearGradient id="de-3d\d+" gradientUnits="userSpaceOnUse"/)
      else expect(svg).not.toContain('de-3d')
    }
  })

  test('series one behind another: a row each along the depth, labeled by the series axis, in perspective', async () => {
    const { model } = await modelOf(await withChart(bar3d('box', 'standard'), { view: VIEW.replace('<c:rAngAx val="1"/>', '<c:rAngAx val="0"/>') }))
    const svg = renderChart(model!, 480, 300)
    expect(svg).not.toContain('NaN')
    expect(svg).toMatch(/>Sales</)
    expect(svg).toMatch(/>Cost</)
  })

  test('a 3D line is a ribbon in its fill even where its line is none', async () => {
    const look = '<c:spPr><a:solidFill><a:srgbClr val="2E7D32"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'
    const plot = `<c:line3DChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]), look)}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:line3DChart>${AXES}<c:serAx><c:axId val="3"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>`
    const { model } = await modelOf(await withChart(plot, { view: VIEW }))
    const s = model!.groups[0].series[0]
    expect(s.fill?.toLowerCase()).toBe('#2e7d32')
    const svg = renderChart(model!, 480, 300)
    // two stretches of ribbon, each with its front in the series color
    expect(polys(svg, '#2e7d32')).toBe(2)
  })

  test('a 3D pie: its slices as thick wedges, their tops in their colors and their rims darker', async () => {
    const plot = `<c:pie3DChart><c:varyColors val="1"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}</c:pie3DChart>`
    const { model } = await modelOf(await withChart(plot, { view: '<c:view3D><c:rotX val="30"/><c:rotY val="0"/><c:rAngAx val="0"/></c:view3D>' }))
    expect(model!.view3d).toMatchObject({ rotX: 30, rotY: 0, rightAngle: false })
    const svg = renderChart(model!, 400, 300)
    expect(svg).not.toContain('NaN')
    const s = model!.groups[0].series[0]
    for (const k of [0, 1, 2]) expect(polys(svg, s.points[k].color!)).toBeGreaterThanOrEqual(1)
    expect(svg).toMatch(/<linearGradient id="de-3d\d+"/)
  })

  test('a 3D surface: pieces of its cells in the colors of the bands they fall in', async () => {
    const plot = `<c:surface3DChart><c:wireframe val="0"/>${ser(0, 'B', numRef('Data!$B$2:$B$4', [1, 1, 1]))}${ser(1, 'C', numRef('Data!$C$2:$C$4', [2, 2, 2]))}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surface3DChart>${AXES}<c:serAx><c:axId val="3"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>`
    const { model } = await modelOf(await withChart(plot, { view: VIEW.replace('<c:rAngAx val="1"/>', '<c:rAngAx val="0"/>') }))
    const svg = renderChart(model!, 480, 300)
    expect(svg).not.toContain('NaN')
    expect([...svg.matchAll(/<polygon /g)].length).toBeGreaterThan(4)
  })

  test('a view out of range is kept to Excel\'s; values on the floor or empty draw nothing', async () => {
    const odd = '<c:view3D><c:rotX val="9999"/><c:rotY val="-40"/><c:depthPercent val="0"/><c:hPercent val="100000"/><c:rAngAx val="0"/><c:perspective val="999"/></c:view3D>'
    const { model } = await modelOf(await withChart(bar3d('cone'), { view: odd }))
    expect(model!.view3d).toMatchObject({ rotX: 90, rotY: 0, depthPercent: 20, hPercent: 500, perspective: 240 })
    expect(renderChart(model!, 480, 300)).not.toContain('NaN')
    model!.groups[0].series.forEach((s) => (s.values = s.values.map(() => 0)))
    expect(renderChart(model!, 480, 300)).not.toContain('NaN')
  })
})
