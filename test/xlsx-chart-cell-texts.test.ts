/** The words of a chart that come from cells (series, categories, titles, labels) are what the cells show, as in Excel. */
import { expect, test } from 'bun:test'
import { AXES, chartBook, chartOf, columns } from './chart-book'

const ref = (tag: string, f: string) => `<c:${tag}><c:strRef><c:f>${f}</c:f></c:strRef></c:${tag}>`
const series = (cats: string) => `<c:ser><c:idx val="0"/><c:order val="0"/>${ref('tx', 'Data!$C$1')}${ref('cat', cats)}<c:val><c:numRef><c:f>Data!$C$2:$C$5</c:f></c:numRef></c:val></c:ser>`
const DATA = [
  ['g', 'k', 45292],
  ['P', 'A', 10],
  [null, 'B', 14],
  ['Q', 5, 18],
  [null, 45293, 12],
]
/** the first series and the title, with number formats given to cells (row, column) */
const shown = async (cats: string, formats: [number, number, string][], chart = columns(series(cats))) => {
  const o = await chartBook({ data: DATA, chart })
  for (const [r, c, numFmt] of formats) await o.engine.call('xlsx.format', [0, { r0: r, c0: c, r1: r, c1: c }, { numFmt }])
  const m = await chartOf(o)
  return { ...m.groups[0].series[0], title: m.title?.text }
}

test('the name of a series that is a date or a number, or has a format for texts', async () => {
  const name = async (numFmt: string) => (await shown('Data!$B$2:$B$5', [[0, 2, numFmt]])).name
  expect([await name('yyyy-mm-dd'), await name('0.0" n"'), await name('General')]).toEqual(['2024-01-01', '45292.0 n', '45292'])
})

test('categories, each in the format of its own cell', async () => {
  const own: [number, number, string][] = [[1, 1, '@" t"'], [3, 1, '0.0'], [4, 1, 'yyyy-mm-dd']]
  expect((await shown('Data!$B$2:$B$5', own)).cats).toEqual(['A t', 'B', '5.0', '2024-01-02'])
  // the outer ones of two levels too
  const two = await shown('Data!$A$2:$B$5', [...own, [3, 0, '0;-0;0;"("@")"']])
  expect([two.cats, two.catLevels]).toEqual([['A t', 'B', '5.0', '2024-01-02'], [['P', '', '(Q)', '']]])
})

test('titles from a cell, of the chart and of an axis', async () => {
  const title = `<c:title>${ref('tx', 'Data!$C$1')}</c:title>`
  const chart = columns(series('Data!$B$2:$B$5')).replace('<c:autoTitleDeleted val="1"/>', title).replace(AXES, AXES.replace('<c:axPos val="l"/>', `<c:axPos val="l"/>${title}`))
  const o = await chartBook({ data: DATA, chart })
  await o.engine.call('xlsx.format', [0, { r0: 0, c0: 2, r1: 0, c1: 2 }, { numFmt: 'mmm yyyy' }])
  const m = await chartOf(o)
  expect([m.title!.text, m.axes[1].title!.text]).toEqual(['Jan 2024', 'Jan 2024'])
})

test("a point's label whose text is a cell", async () => {
  const label = `<c:dLbls><c:dLbl><c:idx val="1"/>${ref('tx', 'Data!$C$1')}<c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>`
  const chart = columns(series('Data!$B$2:$B$5').replace('<c:cat>', `${label}<c:cat>`))
  const text = async (numFmt: string) => (await shown('', [[0, 2, numFmt]], chart)).labels!.points![1]!.rich
  expect([await text('yyyy-mm-dd'), await text('General')]).toEqual([[[{ text: '2024-01-01' }]], [[{ text: '45292' }]]])
})
