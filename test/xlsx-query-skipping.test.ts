/**
 * QUERY with `skipping n` gives every nth row of the result, as Google Sheets does (#1688). Which clause comes first is
 * taken from the engine Google published (google-visualization-java): order by, skipping, offset, limit.
 */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

const LIST = [['Dept', 'Item', 'Sales'], ['East', 'Pens', 100], ['West', 'Ink', 250], ['East', 'Paper', 300], ['North', 'Clips', 40], ['West', 'Glue', 5], ['East', 'Tape', 175]]

/** the cells the query gives in E1:F8, row by row; typed, and again after an edit of the list */
async function result(query: string, headers = 1): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(LIST) }] }))
  const read = async () => (await Promise.all(Array.from({ length: 8 }, async (_, r) => (await Promise.all([4, 5].map((c) => o.shown(0, r, c)))).join(' ').trim()))).filter(Boolean)
  await o.set(0, 'E1', `=QUERY(A1:C7,"${query}",${headers})`)
  const first = await read()
  await o.set(0, 'C2', '1')
  await o.set(0, 'C2', '100')
  expect(await read()).toEqual(first)
  return first
}

test('every third row, with the header above', async () => {
  expect(await result('select A skipping 3')).toEqual(['Dept', 'East', 'North'])
  expect(await result('select A, B skipping 3')).toEqual(['Dept Item', 'East Pens', 'North Clips'])
  expect(await result('SKIPPING 2', 1)).toEqual(['Dept Item', 'East Pens', 'East Paper', 'West Glue'])
  expect(await result('select B skipping 9')).toEqual(['Item', 'Pens'])
})

test('0 and 1 keep all rows', async () => {
  const all = ['Item', 'Pens', 'Ink', 'Paper', 'Clips', 'Glue', 'Tape']
  for (const n of [0, 1]) expect(await result(`select B skipping ${n}`)).toEqual(all)
})

test('after where, group by and order by, before offset and limit, and with a label', async () => {
  expect(await result('select B where C > 50 skipping 2')).toEqual(['Item', 'Pens', 'Paper'])
  expect(await result('select B order by C desc skipping 2')).toEqual(['Item', 'Paper', 'Tape', 'Clips'])
  expect(await result('select A, sum(C) group by A skipping 2')).toEqual(['Dept sum Sales', 'East 575', 'West 255'])
  expect(await result('select B skipping 2 limit 2')).toEqual(['Item', 'Pens', 'Paper'])
  expect(await result('select B skipping 2 offset 1')).toEqual(['Item', 'Paper', 'Glue'])
  expect(await result("select B skipping 2 limit 1 offset 1 label B 'What'")).toEqual(['What', 'Paper'])
})

test('no number, or in another place: an error', async () => {
  for (const q of ['select B skipping', 'select B skipping x', 'select B skipping -2', 'select B limit 2 skipping 2', 'select B skipping 2 order by C']) expect([q, await result(q)]).toEqual([q, ['#VALUE!']])
})
