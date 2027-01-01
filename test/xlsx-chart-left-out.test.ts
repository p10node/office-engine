/**
 * What a chart's elements that say yes or no mean where the file leaves them out. What would hide a part of the chart or
 * change what it shows is a no in every file; the rest is a no in a file of Office 2007 and a yes in any other.
 */
import { describe, expect, test } from 'bun:test'
import { readSavedChart, type ChartModel } from '../src/core/xlsx/chart'
import { renderChart } from '../src/core/xlsx/chart-svg'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { parseTheme } from '../src/core/theme'
import { parseXml } from '../src/core/xml'
import { ofVersion } from './office-2007'
import { book, openBook, rows } from './xlsx-builder'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"`
const pts = (v: (string | number | null)[]) => `<c:ptCount val="${v.length}"/>${v.map((x, i) => (x === null ? '' : `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`)).join('')}`
const nums = (v: (number | null)[]) => `<c:numLit>${pts(v)}</c:numLit>`

interface Parts {
  kind?: string
  values?: (number | null)[]
  /** in the series, before and after its values; in its group; on both axes; in the chart after its plot; before the chart */
  mid?: string
  end?: string
  group?: string
  axis?: string
  after?: string
  before?: string
  title?: string
}
/** a chart that leaves out every element that says yes or no, but those given */
const chart = ({ kind = 'bar', values = [10, 14, 18, 12], mid = '', end = '', group = '', axis = '', after = '', before = '', title = '' }: Parts) => {
  const xy = kind === 'scatter' || kind === 'bubble'
  const sizes = kind === 'bubble' ? `<c:bubbleSize>${nums([1, -2, 3, 4])}</c:bubbleSize>` : ''
  const data = xy ? `<c:xVal>${nums([1, 2, 3, 4])}</c:xVal><c:yVal>${nums(values)}</c:yVal>${sizes}` : `<c:cat><c:strLit>${pts(['A', 'B', 'C', 'D'])}</c:strLit></c:cat><c:val>${nums(values)}</c:val>`
  const ax = (el: string, id: number, other: number, pos: string) => `<c:${el}><c:axId val="${id}"/>${axis}<c:axPos val="${pos}"/><c:crossAx val="${other}"/></c:${el}>`
  const axes = kind === 'pie' ? '' : ax(xy ? 'valAx' : 'catAx', 1, 2, 'b') + ax('valAx', 2, 1, 'l')
  return `<c:chartSpace ${NS}>${before}<c:chart>${title}<c:plotArea><c:layout/><c:${kind}Chart>${kind === 'bar' ? '<c:barDir val="col"/>' : ''}${group}<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>S</c:v></c:tx>${mid}${data}${end}</c:ser><c:axId val="1"/><c:axId val="2"/></c:${kind}Chart>${axes}</c:plotArea>${after}</c:chart></c:chartSpace>`
}
const read = async (p: Parts, left: boolean): Promise<ChartModel> => (await readSavedChart(parseXml(chart(p)), { theme: parseTheme(undefined), left }))!
const texts = (m: ChartModel) => [...renderChart(m, 480, 288).matchAll(/<text\b[^>]*>([\s\S]*?)<\/text>/g)].map((x) => x[1].replace(/<[^>]*>/g, ''))
/** what `see` finds in a file of Office 2007 and in a later one */
const both = async <T>(p: Parts, see: (m: ChartModel) => T): Promise<[T, T]> => [see(await read(p, false)), see(await read(p, true))]
const SHOWN = '<c:delete val="0"/>'
const labels = (inside: string) => ({ title: '<c:autoTitleDeleted val="1"/>', axis: '<c:delete val="1"/>', mid: `<c:dLbls>${inside}</c:dLbls>` })
const ALL_OFF = ['showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize'].map((n) => `<c:${n} val="0"/>`).join('')
const VALUE = ALL_OFF.replace('showVal val="0"', 'showVal val="1"')

describe('what a chart leaves out', () => {
  test('data labels show the parts they say yes to, and every other one where they only say no to some', async () => {
    const values = ['10', '14', '18', '12']
    expect(await both(labels('<c:showVal val="1"/>'), texts)).toEqual([values, values])
    expect(await both(labels('<c:showVal val="1"/><c:showCatName val="1"/>'), texts)).toEqual([['A, 10', 'B, 14', 'C, 18', 'D, 12'], ['A, 10', 'B, 14', 'C, 18', 'D, 12']])
    expect(await both(labels('<c:showSerName val="0"/>'), texts)).toEqual([[], ['A, 10', 'B, 14', 'C, 18', 'D, 12']])
    expect(await both(labels(ALL_OFF.replace('<c:showSerName val="0"/>', '')), texts)).toEqual([[], ['S', 'S', 'S', 'S']])
    expect(await both(labels('<c:dLblPos val="ctr"/>'), (m) => texts(m).length)).toEqual([0, 4])
    expect(await both({ kind: 'pie', ...labels(ALL_OFF.replace('<c:showPercent val="0"/>', '')) }, texts)).toEqual([[], ['19%', '26%', '33%', '22%']])
    expect(await both({ kind: 'bubble', ...labels(ALL_OFF.replace('<c:showBubbleSize val="0"/>', '')) }, (m) => texts(m).sort())).toEqual([[], ['-2', '1', '3', '4']])
    // said in full both are the same
    expect(await both(labels(VALUE), texts)).toEqual([['10', '14', '18', '12'], ['10', '14', '18', '12']])
  })

  test("a point's own label that names no part shows what its series' do", async () => {
    const own = (inside: string) => both(labels(`<c:dLbl><c:idx val="1"/>${inside}</c:dLbl>${VALUE}`), (m) => texts(m).filter((t) => !['10', '18', '12'].includes(t)))
    expect(await own('<c:numFmt formatCode="0" sourceLinked="0"/>')).toEqual([['14'], ['14']])
    // (in a file of Office 2007 only where it is no more than a look)
    expect(await own('<c:dLblPos val="inEnd"/>')).toEqual([[], ['14']])
    expect(await own('<c:showLegendKey val="0"/>')).toEqual([[], ['14']])
    expect(await own('<c:showCatName val="1"/>')).toEqual([['B'], ['B']])
    expect(await own('<c:showVal val="0"/>')).toEqual([[], ['S, B']])
  })

  test('the axes are shown, the legend and the title have their own room', async () => {
    expect(await both({}, (m) => m.axes.map((a) => a.deleted))).toEqual([[false, false], [false, false]])
    expect(await both({ axis: '<c:delete val="1"/>' }, (m) => m.axes.map((a) => a.deleted))).toEqual([[true, true], [true, true]])
    expect(await both({ title: '<c:autoTitleDeleted val="1"/>' }, (m) => ['A', 'B', 'C', 'D', '0', '10', '20'].every((t) => texts(m).includes(t)))).toEqual([true, true])
    const legend = (more = '') => ({ axis: SHOWN, after: `<c:legend><c:legendPos val="r"/>${more}</c:legend>` })
    expect(await both(legend(), (m) => m.legend!.overlay)).toEqual([false, false])
    expect(await both(legend('<c:overlay val="1"/>'), (m) => m.legend!.overlay)).toEqual([true, true])
    const title = (more = '') => ({ axis: SHOWN, title: `<c:title><c:tx><c:rich><a:p><a:r><a:t>Given</a:t></a:r></a:p></c:rich></c:tx>${more}</c:title><c:autoTitleDeleted val="0"/>` })
    expect(await both(title(), (m) => !!m.title!.overlay)).toEqual([false, false])
    // the plot has the room under such a title, and the title is drawn over the columns
    const top = (m: ChartModel) => Number(/<clipPath[^>]*><rect x="[\d.]+" y="([\d.]+)"/.exec(renderChart(m, 480, 288))![1])
    const [beside, over] = [await read(title('<c:overlay val="0"/>'), true), await read(title('<c:overlay val="1"/>'), true)]
    expect(top(beside) - top(over)).toBeGreaterThan(20)
    const svg = renderChart(over, 480, 288)
    expect(svg.indexOf('Given')).toBeGreaterThan(svg.lastIndexOf('<rect'))
    expect(await both({ axis: SHOWN }, (m) => m.title?.text)).toEqual(['S', undefined])
  })

  test('the legend that lies over the plot is drawn on top of it', async () => {
    const legend = { title: '<c:autoTitleDeleted val="1"/>', group: '<c:varyColors val="0"/>', axis: SHOWN, after: '<c:legend><c:legendPos val="r"/></c:legend>' }
    const over = { ...legend, after: legend.after.replace('</c:legend>', '<c:overlay val="1"/></c:legend>') }
    const onTop = (m: ChartModel) => ((svg) => svg.indexOf('>S<') > svg.lastIndexOf('clip-path'))(renderChart(m, 480, 288))
    expect([await both(legend, onTop), await both(over, onTop)]).toEqual([[false, false], [true, true]])
  })

  test('a category axis is one of dates where its categories are', async () => {
    expect(await both({ axis: SHOWN }, (m) => [m.axes[0].auto, m.axes[1].auto])).toEqual([[undefined, undefined], [true, undefined]])
  })

  test('lines are straight, bars have one color and are filled below zero; corners are round, empty cells zero', async () => {
    for (const kind of ['line', 'scatter']) expect([kind, ...(await both({ kind, axis: SHOWN }, (m) => / C/.test(renderChart(m, 480, 288))))]).toEqual([kind, false, false])
    expect(await both({ kind: 'line', end: '<c:smooth val="1"/>' }, (m) => m.groups[0].series[0].smooth)).toEqual([true, true])
    expect(await both({}, (m) => [m.groups[0].varyColors, m.groups[0].series[0].invertIfNegative, !!m.rounded, m.blanks])).toEqual([[false, false, false, 'gap'], [false, false, true, 'zero']])
    // a point that does not say it is inverted goes by its series, and is not in a file of Office 2007
    const point = (invert: number) => ({ mid: `<c:invertIfNegative val="${invert}"/><c:dPt><c:idx val="1"/></c:dPt>` })
    for (const invert of [0, 1]) expect(await both(point(invert), (m) => m.groups[0].series[0].points[1].invertIfNegative)).toEqual([false, !!invert])
  })

  test('trend lines have no equation, error bars their caps; the table has its lines and keys, bubbles below zero show', async () => {
    const trend = { mid: '<c:trendline><c:trendlineType val="linear"/></c:trendline>' }
    expect(await both(trend, (m) => m.groups[0].series[0].trends!.map((t) => [t.equation, t.rSquared])[0])).toEqual([[false, false], [false, false]])
    expect(await both({ mid: '<c:errBars><c:errValType val="fixedVal"/><c:val val="1"/></c:errBars>' }, (m) => m.groups[0].series[0].errors![0].cap)).toEqual([true, true])
    const table = (left: boolean) => readSavedChart(parseXml(chart({}).replace('</c:plotArea>', '<c:dTable/></c:plotArea>')), { theme: parseTheme(undefined), left })
    expect([(await table(false))!.table, (await table(true))!.table].map((t) => [t!.horizontal, t!.vertical, t!.outline, t!.keys])).toEqual([[false, false, false, false], [true, true, true, true]])
    expect(await both({ kind: 'bubble' }, (m) => m.groups[0].showNegBubbles)).toEqual([false, true])
  })
})

/** a workbook with the chart `xml` over its cells, of which row 3 is hidden */
function withChart(xml: string): Promise<Blob> {
  const sheet = { name: 'S', rows: rows([['k', 'v'], ['A', 10], ['B', 14]]).replace('<row r="3"', '<row r="3" hidden="1"'), tail: `<drawing xmlns:r="${REL}" r:id="rId1"/>` }
  const rel = (type: string, target: string) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`
  return book({
    sheets: [sheet],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rel('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/_rels/drawing1.xml.rels': rel('chart', '../charts/chart1.xml'),
      'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr ${NS}><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="3000000" cy="2000000"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
      'xl/charts/chart1.xml': HEAD + xml,
    },
    types:
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
  })
}
const first = async (file: Blob) => ((await (await openBook(file)).engine.call('xlsx.drawings', [0])) as SheetDrawing[])[0].model!

test('the name and the version of the program in the file say it', async () => {
  const plain = await withChart(chart({}))
  const later = async (file: Blob) => (await first(file)).blanks === 'zero'
  expect(await later(plain)).toBe(true)
  for (const [version, left] of [['12.0000', false], ['12.9999', false], ['3.1', false], ['13.0', true], ['14.0300', true], ['16.0300', true], [undefined, true]] as const)
    expect([version, await later(await ofVersion(plain, version))]).toEqual([version, left])
  // by the very names of the programs of Office, and of no other
  for (const app of ['Microsoft Macintosh Excel', 'Microsoft Office Word', 'Microsoft Macintosh Word', 'Microsoft Office PowerPoint', 'Microsoft Macintosh PowerPoint', 'Microsoft PowerPoint'])
    expect([app, await later(await ofVersion(plain, '12.0000', app))]).toEqual([app, false])
  for (const app of ['Microsoft Excel Compatible / Openpyxl 3.1.5', 'Microsoft Office Excel', 'Microsoft Word', 'microsoft excel', 'Microsoft Excel ', 'LibreOffice', ''])
    expect([app, await later(await ofVersion(plain, '3.1', app))]).toEqual([app, true])
})

test('cells of hidden rows are left out of a chart that does not say so, and are in it in a file of Office 2007', async () => {
  const file = await withChart(chart({}).replace(nums([10, 14, 18, 12]), '<c:numRef><c:f>S!$B$2:$B$3</c:f></c:numRef>'))
  const values = async (version: string) => (await first(await ofVersion(file, version))).groups[0].series[0].values
  expect([await values('12.0000'), await values('16.0300')]).toEqual([[10, 14], [10]])
})

test('in a workbook a legend that names the points of the one series shown has its own room, in Word and PowerPoint it lies over the plot', async () => {
  const at = { axis: SHOWN, after: '<c:legend><c:legendPos val="r"/><c:overlay val="1"/></c:legend>' }
  const over = async (p: Parts) => (await first(await ofVersion(await withChart(chart({ ...at, ...p })), '16.0300'))).legend!.overlay
  const vary = (on: number) => `<c:varyColors val="${on}"/>`
  for (const kind of ['bar', 'line', 'scatter', 'bubble', 'radar']) expect([kind, await over({ kind }), await over({ kind, group: vary(1) }), await over({ kind, group: vary(0) })]).toEqual([kind, true, false, true])
  for (const p of [{ kind: 'area' }, { kind: 'pie' }, { kind: 'doughnut' }, { kind: 'radar', group: '<c:radarStyle val="filled"/>' }]) expect([p, await over(p)]).toEqual([p, true])
  // one with a trend line names the series, as that of several series does; a hidden one does not count
  expect(await over({ group: vary(1), mid: '<c:trendline><c:trendlineType val="linear"/></c:trendline>' })).toBe(true)
  const two = (f: string) => over({ group: vary(1), end: `</c:ser><c:ser><c:idx val="1"/><c:order val="1"/><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val>` })
  expect([await two('S!$B$2:$B$2'), await two('S!$B$3:$B$3')]).toEqual([true, false])
  // nor are two groups one, when the second is hidden
  const line = '<c:lineChart><c:ser><c:idx val="1"/><c:order val="1"/><c:val><c:numRef><c:f>S!$B$3:$B$3</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>'
  const combined = chart({ ...at, group: vary(1) }).replace('</c:barChart>', `</c:barChart>${line}`)
  expect((await first(await ofVersion(await withChart(combined), '16.0300'))).legend!.overlay).toBe(true)
  expect((await read(at, true)).legend!.overlay).toBe(true)
})
