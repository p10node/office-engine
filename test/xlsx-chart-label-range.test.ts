import { expect, test } from 'bun:test'
import { chartBook, chartOf, columns } from './chart-book'

const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'
/** the categories by default: the names beside the values, or over them */
const CATS = 'Data!$A$2:$A$5'
const catOf = (f: string) => `<c:cat><c:strRef><c:f>${f}</c:f></c:strRef></c:cat>`
const labelled = (values: string, labels: string, cat: string) =>
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:extLst><c:ext ${C15}><c15:showDataLabelsRange val="1"/></c:ext></c:extLst></c:dLbls>${cat}<c:val><c:numRef><c:f>${values}</c:f></c:numRef></c:val><c:extLst><c:ext ${C15}><c15:datalabelsRange><c15:f>${labels}</c15:f></c15:datalabelsRange></c:ext></c:extLst></c:ser>`
const DATA: (string | number | null)[][] = [
  ['k', 'v', 'left', 'right'],
  ['A', 10, 'a1', 'a2'],
  ['B', 14, 'b1', 'b2'],
  ['C', 18, 'c1', 'c2'],
  ['D', 12, 'd1', 'd2'],
]
interface Options {
  hide?: number[]
  /** the columns of these places hidden */
  hideCols?: number[]
  all?: boolean
  cat?: string
  data?: typeof DATA
}
const texts = async (values: string, labels: string, o: Options = {}) => {
  const book = await chartBook({ data: o.data ?? DATA, hide: o.hide, chart: columns(labelled(values, labels, o.cat ?? catOf(CATS)), !o.all) })
  for (const c of o.hideCols ?? []) await book.engine.call('xlsx.sheetOp', [0, { op: 'hideCols', a: c, b: c, hidden: true }])
  return (await chartOf(book)).groups[0].series[0].labelRange
}

test('labels from a range of two columns are those of the first, a point each', async () => {
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5')).toEqual(['a1', 'b1', 'c1', 'd1'])
  // too short a range leaves the last points without
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$3')).toEqual(['a1', 'b1'])
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { hide: [3] })).toEqual(['a1', 'c1', 'd1'])
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { hide: [3], all: true })).toEqual(['a1', 'b1', 'c1', 'd1'])
})

test('those of a series in a row are in the first row of the range', async () => {
  expect(await texts('Data!$A$2:$D$2', 'Data!$A$3:$D$4')).toEqual(['B', '14', 'b1', 'b2'])
})

test('a range of one row or one column is taken whole, whichever way the series runs', async () => {
  expect(await texts('Data!$B$2:$B$5', 'Data!$A$1:$D$1')).toEqual(['k', 'v', 'left', 'right'])
  expect(await texts('Data!$A$2:$D$2', 'Data!$C$2:$C$5')).toEqual(['a1', 'b1', 'c1', 'd1'])
  // several areas one after the other
  expect(await texts('Data!$B$2:$B$5', '(Data!$C$2:$C$3,Data!$D$4:$D$5)')).toEqual(['a1', 'b1', 'c2', 'd2'])
})

test('with the first column hidden they are in the next one that is shown, and so in rows', async () => {
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { hideCols: [2] })).toEqual(['a2', 'b2', 'c2', 'd2'])
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { hideCols: [2], all: true })).toEqual(['a1', 'b1', 'c1', 'd1'])
  expect(await texts('Data!$A$2:$D$2', 'Data!$A$3:$D$4', { hide: [3], cat: catOf('Data!$A$1:$D$1') })).toEqual(['C', '18', 'c1', 'c2'])
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { hideCols: [2, 3] })).toEqual([])
})

test('of several areas each has its own first column', async () => {
  expect(await texts('Data!$B$2:$B$5', '(Data!$C$2:$D$3,Data!$C$4:$D$5)')).toEqual(['a1', 'b1', 'c1', 'd1'])
  expect(await texts('Data!$B$2:$B$5', '(Data!$C$2:$C$3,Data!$C$4:$D$5)', { hideCols: [2] })).toEqual(['c2', 'd2'])
})

test('where the categories are not one row or column of cells, all the columns make the text', async () => {
  const both = ['a1 a2', 'b1 b2', 'c1 c2', 'd1 d2']
  const two = '<c:cat><c:multiLvlStrRef><c:f>Data!$A$2:$B$5</c:f></c:multiLvlStrRef></c:cat>'
  for (const cat of ['', two, catOf('Data!$A$2:$B$5'), '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>'])
    expect([cat, await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { cat })]).toEqual([cat, both])
  expect(await texts('Data!$B$2:$B$5', 'Data!$B$2:$D$5', { cat: '', hideCols: [2], hide: [3] })).toEqual(['10 a2', '18 c2', '12 d2'])
  expect(await texts('Data!$A$2:$D$2', 'Data!$A$3:$D$4', { cat: '' })).toEqual(['B C', '14 18', 'b1 c1', 'b2 c2'])
  // one value: the texts run across, as its range may be a row
  expect(await texts('Data!$B$2', 'Data!$C$2:$D$3', { cat: '' })).toEqual(['a1 b1', 'a2 b2'])
  // an empty cell before another stands for the text above it
  const data = [['k', 'v', 'left', 'right'], ['A', 10, 'a1', null], ['B', 14, null, 'b2'], ['C', 18, null, null], ['D', 12, 'd1', 'd2']]
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { cat: '', data })).toEqual(['a1', 'a1 b2', '', 'd1 d2'])
  // (not for one in a hidden row)
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { cat: '', data, hide: [2] })).toEqual(['b2', '', 'd1 d2'])
  expect(await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { data })).toEqual(['a1', '', '', 'd1'])
})

test('the categories are those of the first series that has any', async () => {
  const [plain, named] = ['', catOf(CATS)].map((cat) => labelled('Data!$B$2:$B$5', 'Data!$C$2:$D$5', cat))
  const m = await chartOf(await chartBook({ data: DATA, chart: columns(plain + named) }))
  expect(m.groups[0].series.map((s) => s.labelRange![0])).toEqual(['a1', 'a1'])
})

test('categories in a row, of several areas and X values are of one level; of another workbook, the levels saved say it', async () => {
  const first = ['a1', 'b1', 'c1', 'd1']
  const both = ['a1 a2', 'b1 b2', 'c1 c2', 'd1 d2']
  const lvl = '<c:lvl><c:pt idx="0"><c:v>x</c:v></c:pt></c:lvl>'
  const away = (levels: number) => `<c:cat><c:multiLvlStrRef><c:f>[1]Sheet1!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/>${lvl.repeat(levels)}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`
  const cases: [string, string[]][] = [
    [catOf('Data!$A$1:$D$1'), first],
    [catOf('(Data!$A$2:$A$3,Data!$A$4:$A$5)'), first],
    [catOf('Data!$A$2:$A$5').replaceAll('c:cat>', 'c:xVal>'), first],
    [catOf('Data!$A$2:$B$5').replaceAll('c:cat>', 'c:xVal>'), both],
    [away(1), first],
    [away(2), both],
  ]
  for (const [cat, want] of cases) expect([cat, await texts('Data!$B$2:$B$5', 'Data!$C$2:$D$5', { cat })]).toEqual([cat, want])
})
