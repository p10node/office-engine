import { expect, test } from 'bun:test'
import { chartBook, chartOf, columns } from './chart-book'
import type { Opened } from './xlsx-builder'

const DATA = [
  ['k', 'v', 'note'],
  ['A', 10, 'a'],
  ['B', 14, 'b'],
  ['C', 18, 'c'],
]
const def = (name: string, of: string, local?: number) => `<definedName name="${name}"${local === undefined ? '' : ` localSheetId="${local}"`}>${of}</definedName>`
const NAMES =
  def('Vals', 'Data!$B$2:$B$4') + def('Title', 'Data!$B$1') + def('Notes', 'Data!$C$2:$C$4') +
  def('Many', 'COUNTA(Data!$A$2:$A$50)') + def('Grown', 'OFFSET(Data!$B$2,0,0,Many,1)') + def('Months', 'OFFSET(Data!$A$2,0,0,Many,1)') +
  def('Here', 'Data!$B$2:$B$3', 0) + def('There', 'OFFSET(Far!$A$1,0,0,COUNT(Far!$A$1:$A$20),1)') + def('Gone', 'Data!#REF!')
const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'
const saved = (kind: string, v: (string | number)[]) => `<c:${kind}Cache><c:ptCount val="${v.length}"/>${v.map((x, i) => `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`).join('')}</c:${kind}Cache>`
const series = (values: string, cats = 'Data!$A$2:$A$4', o: { name?: string; labels?: string } = {}) =>
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>${o.name ?? 'Data!$B$1'}</c:f>${saved('str', ['was'])}</c:strRef></c:tx><c:cat><c:strRef><c:f>${cats}</c:f>${saved('str', ['x', 'y'])}</c:strRef></c:cat><c:val><c:numRef><c:f>${values}</c:f>${saved('num', [1, 2])}</c:numRef></c:val>` +
  `${o.labels ? `<c:extLst><c:ext ${C15}><c15:datalabelsRange><c15:f>${o.labels}</c15:f></c15:datalabelsRange></c:ext></c:extLst>` : ''}</c:ser>`
const of = async (o: Opened) => {
  const s = (await chartOf(o)).groups[0].series[0]
  return { name: s.name, cats: s.cats, values: s.values }
}
const open = (xml: string, hide?: number[]) => chartBook({ data: DATA, far: [[3], [5], [7]], names: NAMES, hide, chart: columns(xml) })

test('a series, its name and its categories by defined names are what the cells hold now', async () => {
  const now = { name: 'v', cats: ['A', 'B', 'C'], values: [10, 14, 18] }
  expect(await of(await open(series('[0]!Vals', '[0]!Months', { name: '[0]!Title' })))).toEqual(now)
  expect(await of(await open(series('Grown', 'Months')))).toEqual(now)
  // one of the sheet's own
  expect((await of(await open(series('Data!Here')))).values).toEqual([10, 14])
  // hidden rows are left out as they are of a range
  expect(await of(await open(series('[0]!Vals', '[0]!Months'), [3]))).toEqual({ name: 'v', cats: ['A', 'C'], values: [10, 18] })
  expect((await chartOf(await open(series('[0]!Vals', '[0]!Months', { labels: '[0]!Notes' })))).groups[0].series[0].labelRange).toEqual(['a', 'b', 'c'])
})

test('a computed name grows with the cells', async () => {
  const o = await open(series('[0]!Grown', '[0]!Months'))
  await o.engine.call('xlsx.set', [0, [{ r: 4, c: 0, input: 'D' }, { r: 4, c: 1, input: '12' }]])
  expect(await of(o)).toEqual({ name: 'v', cats: ['A', 'B', 'C', 'D'], values: [10, 14, 18, 12] })
})

test('a name computed from a sheet not shown yet', async () => {
  expect((await of(await open(series('[0]!There')))).values).toEqual([3, 5, 7])
})

test('a name of no cells, one that is not there and one of another workbook leave the values saved with the chart', async () => {
  for (const f of ['[0]!Gone', '[0]!Nowhere', '[1]!Vals', "'Other.xlsx'!Vals", '[0]!Many']) expect([f, (await of(await open(series(f)))).values]).toEqual([f, [1, 2]])
})
