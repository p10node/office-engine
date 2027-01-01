/**
 * SORTN with the modes 2 and 3 takes rows for duplicates when their sort columns are equal, as Google Sheets does (#1570).
 * The results are those of the report and the examples of Google's help page of SORTN.
 */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

const DEPT = [['East', 'Pens', 100], ['West', 'Ink', 250.5], ['East', 'Paper', 300], ['North', 'Clips', -40], ['West', 'Glue', 0], ['East', 'Pens', 175], ['North', 'Tape', 410]]
const TESTS = [['Alice', 100, 90], ['Bob', 75, 85], ['Carol', 80, 85], ['Devon', 100, 95], ['Eloise', 80, 90]]
type List = (string | number | null)[][]

/** the rows the formula gives over `list` in A1:C…, their cells joined by a blank; typed, and again after an edit of the list */
async function result(list: List, formula: string): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(list.map((r) => [...r])) }] }))
  const read = async () => {
    const all = await Promise.all(Array.from({ length: 8 }, async (_, r) => (await Promise.all([4, 5, 6].map((c) => o.shown(0, r, c)))).join(' ').trim()))
    return all.filter(Boolean)
  }
  await o.set(0, 'E1', `=${formula}`)
  const first = await read()
  await o.set(0, 'C1', '1')
  await o.set(0, 'C1', String(list[0][2]))
  expect(await read()).toEqual(first)
  return first
}

test('the issue: the first row of each department, and all rows of the first two', async () => {
  expect(await result(DEPT, 'SORTN(A1:C7,3,2,1,TRUE)')).toEqual(['East Pens 100', 'North Clips -40', 'West Ink 250.5'])
  expect(await result(DEPT, 'SORTN(A1:C7,2,3,1,TRUE)')).toEqual(['East Pens 100', 'East Paper 300', 'East Pens 175', 'North Clips -40', 'North Tape 410'])
  expect(await result(DEPT, 'SORTN(A1:C7,1,2,A1:A7,FALSE)')).toEqual(['West Ink 250.5'])
  // two sort columns: a duplicate is equal in both
  expect(await result(DEPT, 'SORTN(A1:C7,3,2,1,TRUE,2,TRUE)')).toEqual(['East Paper 300', 'East Pens 100', 'North Clips -40'])
  expect(await result(DEPT, 'SORTN(A1:C7,9,2,1,TRUE)')).toEqual(['East Pens 100', 'North Clips -40', 'West Ink 250.5'])
  expect(await result(DEPT, 'SORTN(A1:C7,9,3,2,FALSE)')).toHaveLength(7)
  expect(await result(DEPT, 'SORTN(A1:C7,0,3,1,TRUE)')).toEqual(['#N/A'])
})

test("the examples of Google's help page", async () => {
  const row = (i: number) => TESTS[i].join(' ')
  const cases: [string, number[]][] = [
    ['SORTN(A1:C5)', [0]],
    ['SORTN(A1:C5,2)', [0, 1]],
    ['SORTN(A1:C5,3,0,B1:B5,FALSE)', [0, 3, 2]],
    ['SORTN(A1:C5,3,1,B1:B5,FALSE)', [0, 3, 2, 4]],
    ['SORTN(A1:C5,3,2,B1:B5,FALSE)', [0, 2, 1]],
    ['SORTN(A1:C5,3,3,B1:B5,FALSE)', [0, 3, 2, 4, 1]],
    ['SORTN(A1:C5,3,3,2,FALSE,3,FALSE)', [3, 0, 4]],
  ]
  for (const [f, w] of cases) expect([f, await result(TESTS, f)]).toEqual([f, w.map(row)])
})

test('no sort column: by the first column, then by the others; only rows that are equal in all are duplicates', async () => {
  const list: List = [['b', 2, 1], ['a', 9, 1], ['b', 1, 1], ['a', 9, 1], ['A', 3, 1]]
  expect(await result(list, 'SORTN(A1:C5,5)')).toEqual(['A 3 1', 'a 9 1', 'a 9 1', 'b 1 1', 'b 2 1'])
  expect(await result(list, 'SORTN(A1:C5,2,2)')).toEqual(['A 3 1', 'a 9 1'])
  expect(await result(list, 'SORTN(A1:C5,2,3)')).toEqual(['A 3 1', 'a 9 1', 'a 9 1'])
  expect(await result(list, 'SORTN(A1:C5,2,1)')).toEqual(['A 3 1', 'a 9 1', 'a 9 1'])
})

test('different errors are different values, an empty cell and an empty text are one', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[{ f: 'NA()' }, 1, null], [{ f: '1/0' }, 2, { f: '""' }], [{ f: 'NA()' }, 3, 'x'], [5, 4, null]]) }] }))
  const cases: [string, string][] = [
    ['ROWS(SORTN(A1:A3,5,2))', '2'],
    ['TEXTJOIN(" ",TRUE,SORTN(B1:B4,9,2,A1:A4,TRUE))', '4 1 2'],
    ['TEXTJOIN(" ",TRUE,SORTN(B1:B4,2,3,A1:A4,TRUE))', '4 1 3'],
    ['ROWS(SORTN(C1:C4,5,2))', '2'],
  ]
  for (const [i, [f, w]] of cases.entries()) {
    await o.set(0, `F${i + 1}`, `=${f}`)
    expect([f, await o.shown(0, i, 5)]).toEqual([f, w])
  }
})
