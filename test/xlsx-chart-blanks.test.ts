/** Empty cells in charts: a gap, zero or passed over, as the chart says. Every expectation is what Excel draws. */
import { expect, test } from 'bun:test'
import { readSavedChart, type ChartModel } from '../src/core/xlsx/chart'
import { renderChart } from '../src/core/xlsx/chart-svg'
import { parseTheme } from '../src/core/theme'
import { parseXml } from '../src/core/xml'
import { chartBook, chartOf, columns } from './chart-book'

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
/** the values of a series' cells; a text is what one of no number says */
type Values = (number | string | null)[]
const pts = (v: (string | number | null)[]) => `<c:ptCount val="${v.length}"/>${v.map((x, i) => (x === null ? '' : `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`)).join('')}`
const lit = (v: Values) => `<c:numLit>${pts(v)}</c:numLit>`
interface Drawn {
  kind: string
  grouping?: string
  blanks: 'gap' | 'zero' | 'span'
  /** in each series, before its values; in the group after them; in the plot area after the axes */
  mid?: string
  group?: string
  table?: boolean
}
const LABELS = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
async function draw(values: Values[], o: Drawn): Promise<{ svg: string; m: ChartModel }> {
  const xy = o.kind === 'bubble'
  const cats = `<c:cat><c:strLit>${pts([...'ABCDE'].slice(0, values[0].length))}</c:strLit></c:cat>`
  const ser = (v: Values, i: number) =>
    `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i}</c:v></c:tx>${o.mid ?? LABELS}${xy ? `<c:xVal>${lit(v.map((_, k) => k + 1))}</c:xVal><c:yVal>${lit(v)}</c:yVal><c:bubbleSize>${lit(v.map(() => 1))}</c:bubbleSize>` : `${cats}<c:val>${lit(v)}</c:val>`}</c:ser>`
  const ax = (el: string, id: number, pos: string) => `<c:${el}><c:axId val="${id}"/><c:axPos val="${pos}"/><c:crossAx val="${3 - id}"/></c:${el}>`
  const grouping = o.grouping ? `<c:grouping val="${o.grouping}"/>` : ''
  const table = o.table ? '<c:dTable><c:showKeys val="0"/></c:dTable>' : ''
  const xml = `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:${o.kind}Chart>${o.kind === 'bar' ? '<c:barDir val="col"/>' : ''}${grouping}${values.map(ser).join('')}${o.group ?? ''}<c:axId val="1"/><c:axId val="2"/></c:${o.kind}Chart>${ax(xy ? 'valAx' : 'catAx', 1, 'b')}${ax('valAx', 2, 'l')}${table}</c:plotArea><c:dispBlanksAs val="${o.blanks}"/></c:chart></c:chartSpace>`
  const m = (await readSavedChart(parseXml(xml), { theme: parseTheme(undefined) }))!
  const svg = renderChart(m, 480, 320)
  expect(svg).not.toMatch(/NaN|Infinity/)
  return { svg, m }
}
const texts = (svg: string) => [...svg.matchAll(/<text x="([-\d.]+)" y="([-\d.]+)"[^>]*>([^<]*)<\/text>/g)].map((x) => ({ x: +x[1], y: +x[2], text: x[3] }))
/** how many labels of the plot say `text` (those of the axis stand at its left) */
const labels = (svg: string, text: string) => texts(svg).filter((t) => t.text === text && t.x > 40).length
/** the points of each line drawn */
const paths = (svg: string) => [...svg.matchAll(/<path d="M([-\d. L]+)"/g)].map((m) => m[1].split('L').map((p) => p.trim().split(/\s+/).map(Number)))
const polygons = (svg: string) => [...svg.matchAll(/<polygon points="([^"]+)"/g)].map((m) => m[1].trim().split(/\s+/).map((p) => p.split(',').map(Number)))

test('in stacked lines an empty cell adds nothing, whatever the chart says', async () => {
  for (const blanks of ['gap', 'zero', 'span'] as const) {
    const { svg } = await draw([[10, 14, null, 12], [5, null, 7, 8]], { kind: 'line', grouping: 'stacked', blanks })
    const [lower, upper] = paths(svg)
    expect([blanks, lower.length, upper.length]).toEqual([blanks, 4, 4])
    // the second series lies on the first at B, and at C it stands on the axis
    expect(upper[1]).toEqual(lower[1])
    expect(lower[2][1]).toBeGreaterThan(lower[0][1])
    expect(labels(svg, '0')).toBe(2)
  }
})

test('an area stacked on others goes on at an empty cell, on top of them', async () => {
  const { svg } = await draw([[10, 14, 16, 12], [5, null, 7, 8]], { kind: 'area', grouping: 'stacked', blanks: 'gap' })
  const [lower, upper] = polygons(svg)
  expect(upper[1]).toEqual(lower[1])
})

test('bubbles and the marks of a stock chart are at zero where the chart says so', async () => {
  const circles = (svg: string) => [...svg.matchAll(/<circle /g)].length
  const bubbles = async (blanks: 'gap' | 'zero') => circles((await draw([[110, 114, null, 118]], { kind: 'bubble', blanks })).svg)
  expect([await bubbles('gap'), await bubbles('zero')]).toEqual([3, 4])
  const none = '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
  const stock = async (blanks: 'gap' | 'zero') => labels((await draw([[120, null, 122], [110, null, 109], [115, null, 112]], { kind: 'stock', blanks, mid: none + LABELS })).svg, '0')
  expect([await stock('gap'), await stock('zero')]).toEqual([0, 3])
})

test('columns, trend lines and error bars take an empty cell shown as zero for one, the data table leaves it empty', async () => {
  const zeros = async (blanks: 'gap' | 'zero', grouping = 'clustered') => labels((await draw([[120, null, 124], [110, 112, null]], { kind: 'bar', grouping, blanks })).svg, '0')
  expect([await zeros('gap'), await zeros('zero'), await zeros('gap', 'stacked'), await zeros('zero', 'stacked')]).toEqual([0, 2, 0, 2])
  const trend = '<c:trendline><c:trendlineType val="linear"/><c:dispEq val="1"/></c:trendline>'
  const equation = async (blanks: 'gap' | 'zero') => texts((await draw([[120, null, 124, 122, 121]], { kind: 'bar', blanks, mid: trend })).svg).find((t) => t.text.startsWith('y'))!.text
  expect([await equation('gap'), await equation('zero')]).toEqual(['y = 0.25714x + 120.9143', 'y = 12.4x + 60.2'])
  const table = (await draw([[120, null, 124]], { kind: 'bar', blanks: 'zero', mid: '<c:spPr/>', table: true })).svg
  expect(labels(table, '0')).toBe(0)
  expect(labels(table, '124')).toBe(1)
})

test('a radar is broken at an empty cell, passes over it, or goes to the middle', async () => {
  /** the points of each open line of the series, and how many closed ones it has */
  const shown = async (values: Values, blanks: Drawn['blanks']) => {
    const { svg, m } = await draw([values], { kind: 'radar', blanks, mid: '<c:marker><c:symbol val="none"/></c:marker>' })
    return [paths(svg).map((p) => p.length), [...svg.matchAll(/<polygon [^>]*>/g)].filter((x) => x[0].includes(`stroke="${m.groups[0].series[0].line!.color}"`)).length]
  }
  // C to D to E and on to A
  expect(await shown([3, null, 5, 4, 3], 'gap')).toEqual([[4], 0])
  expect(await shown([null, 4, 5, 3, null], 'gap')).toEqual([[3], 0])
  expect(await shown([3, null, 5, 4, 3], 'span')).toEqual([[], 1])
  // not over the end of the row
  expect(await shown([null, 4, 5, 3, null], 'span')).toEqual([[3], 0])
  expect(await shown([3, null, 5, 4, 3], 'zero')).toEqual([[], 1])
})

const NA = '#N/A'

test('#N/A is zero in stacks and areas as an empty cell is; elsewhere nothing is drawn for it and a line passes over it', async () => {
  const mid = '<c:marker><c:symbol val="none"/></c:marker>'
  const points = async (kind: string, blanks: Drawn['blanks'], values: Values, grouping?: string) => paths((await draw([values], { kind, blanks, grouping, mid })).svg).map((p) => p.length)
  expect(await points('line', 'zero', [12, NA, 14, null, 9])).toEqual([4])
  expect(await points('line', 'gap', [12, NA, 14, 13, 9], 'stacked')).toEqual([5])
  // (another error is zero)
  expect(await points('line', 'zero', [12, '#DIV/0!', 14, 13, 9])).toEqual([5])
  // an area goes down to the axis: as many corners as without
  const corners = async (kind: string, values: Values, blanks: Drawn['blanks'], group?: string) => polygons((await draw([values], { kind, blanks, mid, group })).svg).at(-1)!.length
  expect([await corners('area', [12, NA, 14], 'zero'), await corners('area', [12, 13, 14], 'zero')]).toEqual([6, 6])
  // a radar passes over it, whatever the chart says of empty cells; a filled one where they are zero
  for (const blanks of ['gap', 'zero', 'span'] as const) expect([blanks, await corners('radar', [3, NA, 5, 4, 3], blanks)]).toEqual([blanks, 4])
  const filled = '<c:radarStyle val="filled"/>'
  expect([await corners('radar', [3, NA, 5, 4, 3], 'zero', filled), await corners('radar', [3, null, 5, 4, 3], 'zero', filled)]).toEqual([4, 5])
  // no bubble, no column's label; the axis has zero on it all the same
  const bubbles = (await draw([[110, NA, 114, 118]], { kind: 'bubble', blanks: 'zero' })).svg
  expect([...bubbles.matchAll(/<circle /g)].length).toBe(3)
  expect(texts(bubbles).some((t) => t.text === '0')).toBe(true)
  expect(labels((await draw([[12, NA, 14]], { kind: 'bar', blanks: 'zero' })).svg, '0')).toBe(0)
})

test('a trend line leaves #N/A out, as a cell says it now too, in a hidden row or not', async () => {
  const trend = '<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="1"/></c:trendline>'
  const o = await chartBook({
    data: [['k', 'v'], ['A', 15], ['B', 25], ['C', null], ['D', 45]],
    chart: `${columns(`<c:ser><c:idx val="0"/><c:order val="0"/>${trend}<c:val><c:numRef><c:f>Data!$B$2:$B$5</c:f></c:numRef></c:val></c:ser>`)}<c:dispBlanksAs val="zero"/>`,
  })
  const equation = async () => texts(renderChart(await chartOf(o), 480, 288)).find((t) => t.text.startsWith('y'))!.text
  expect(await equation()).toBe('y = 6.5x + 5')
  await o.engine.call('xlsx.set', [0, [{ r: 3, c: 1, input: '=NA()' }]])
  expect(await equation()).toBe('y = 10x + 5')
  await o.engine.call('xlsx.sheetOp', [0, { op: 'hideRows', a: 1, b: 1, hidden: true }])
  expect((await chartOf(o)).groups[0].series[0].missing).toEqual({ 1: true })
})

test('no label stands at #N/A, in stacks and areas that have it as zero too', async () => {
  const zeros = async (kind: string, values: Values, grouping?: string) => labels((await draw([values], { kind, blanks: 'zero', grouping })).svg, '0')
  for (const [kind, grouping] of [['line', 'stacked'], ['area', 'stacked'], ['area', 'standard'], ['line', 'standard']])
    expect([kind, grouping, await zeros(kind, [12, NA, 14], grouping), await zeros(kind, [12, null, 14], grouping)]).toEqual([kind, grouping, 0, 1])
})

test('#N/A is zero in surfaces and in the ribbons of 3D lines where empty cells are', async () => {
  const svg = async (kind: string, x: number | string | null, blanks: Drawn['blanks']) => (await draw([[12, x, 14, 13], [8, 9, 7, 6]], { kind, blanks, grouping: 'standard', mid: '<c:spPr/>' })).svg
  for (const kind of ['surface', 'surface3D', 'line3D']) expect([kind, (await svg(kind, NA, 'zero')) === (await svg(kind, 0, 'zero'))]).toEqual([kind, true])
  // (a ribbon is broken where they are gaps)
  expect(await svg('line3D', NA, 'gap')).toBe(await svg('line3D', null, 'gap'))
  expect(await svg('line3D', NA, 'gap')).not.toBe(await svg('line3D', 0, 'gap'))
})

test('the value axis counts #N/A as zero where empty cells are, the curve of a smooth line passes over it', async () => {
  const mid = '<c:smooth val="1"/>'
  const ticks = async (v: Values) => texts((await draw([v], { kind: 'line', blanks: 'zero', mid })).svg).map((t) => t.text).filter((t) => /^-?\d+$/.test(t)).map(Number)
  expect(Math.min(...(await ticks([492, '#N/A', 500, 497, 494])))).toBe(0)
  // (a curve through a zero at B would go below the axis)
  expect(Math.min(...(await ticks([20, '#N/A', 24, 23, 19])))).toBe(0)
})
