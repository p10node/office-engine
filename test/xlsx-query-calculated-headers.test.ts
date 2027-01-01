/**
 * The header QUERY gives a calculated column, as Google Sheets does (#1572). The first three are results of the report;
 * the others follow the query engine Google has published (google-visualization-java, getColumnDescriptionLabel).
 */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

const LIST = [['Dept', 'Item', 'Start', 'Sales'], ['East', 'Pens', 46037, 100], ['West', 'Ink', 46073, 250.5], ['East', 'Paper', 46081, 300], ['North', 'Clips', 46022, -40]]

/** the rows of the query over LIST in A1:D5, typed in F1; the file, which holds it in F11, says the same after an edit */
async function result(query: string, headers = 1, range = 'A1:D5'): Promise<string[]> {
  const f = `QUERY(${range},"${query}",${headers})`
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([...LIST, [], [], [], [], [], [null, null, null, null, null, { f }]]) }] }))
  await o.set(0, 'F1', '=' + f)
  const read = async (from: number) => (await Promise.all(Array.from({ length: 6 }, async (_, r) => (await Promise.all([5, 6, 7].map((c) => o.shown(0, from + r, c)))).join('|').replace(/\|+$/, '')))).filter(Boolean)
  const typed = await read(0)
  await o.set(0, 'A2', 'x')
  await o.set(0, 'A2', 'East')
  expect(await read(0)).toEqual(typed)
  expect(await o.shown(0, 10, 5)).toBe(typed[0].split('|')[0])
  return typed
}
const head = async (query: string, headers = 1) => (await result(query, headers))[0]

test('the queries of the report', async () => {
  expect(await result('select upper(A), lower(B) limit 2')).toEqual(['upper(Dept)|lower(Item)', 'EAST|pens', 'WEST|ink'])
  expect(await result('select year(C), sum(D) group by year(C)')).toEqual(['year(Start)|sum Sales', '2025|-40', '2026|650.5'])
  expect(await result('select B, D*2 limit 1')).toEqual(['Item|product(Sales2())', 'Pens|200'])
})

test('operators, constants, and one in another', async () => {
  expect(await head('select D+1, D-0.15, D/-5')).toBe('sum(Sales1())|difference(Sales0.15())|quotient(Sales-5())')
  expect(await head('select (D+1)*2, sum(D)/count(D) group by (D+1)*2')).toBe('product(sum(Sales1())2())|quotient(sum Salescount Sales)')
  expect(await head("select toDate(C), dateDiff(C,date '2025-12-05'), 'x'")).toBe(`toDate(Start)|dateDiff(StartDATE '2025-12-5'())|"x"()`)
})

test('a label goes first, no header is no word; plain columns without a header get no row', async () => {
  expect(await result("select B, D*2 limit 1 label D*2 'Twice'")).toEqual(['Item|Twice', 'Pens|200'])
  expect(await result("select D*2 limit 1 label D*2 ''")).toEqual(['200'])
  expect(await result('select D*2 limit 1', 0, 'A2:D5')).toEqual(['product(2())', '200'])
  expect(await result('select B, D limit 1', 0, 'A2:D5')).toEqual(['Pens|100'])
  // no row matches: the headers alone
  expect(await result("select upper(A) where A = 'none'")).toEqual(['upper(Dept)'])
  expect(await result("select half(A) where A = 'none'")).toEqual(['#VALUE!'])
})
