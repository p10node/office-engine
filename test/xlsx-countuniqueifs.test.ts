/** COUNTUNIQUEIFS of Google Sheets: the different values of the rows that meet the conditions (#1686) */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

type Cell = string | number | boolean | null
const LIST: Cell[][] = [
  ['East', 'Pens', 120, 1], ['West', 'Ink', 250, 2], ['East', 'Paper', 300, 3], ['North', 'Clips', 40, 4], ['West', 'Pens', 175, 5],
  ['East', 'pens', 500, 6], ['North', 'Tape', 410, 7], ['East', null, 900, 8], ['East', 7, 800, 9], ['East', '7', 801, 10],
]

/** the results of `formulas` over LIST in A1:D10: held by the file and computed after an edit, then typed */
async function results(formulas: string[]): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: Math.max(formulas.length, LIST.length) }, (_, i) => [...(LIST[i] ?? [null, null, null, null]), null, formulas[i] ? { f: formulas[i] } : null])) }] }))
  await o.set(0, 'C1', '1')
  await o.set(0, 'C1', '120')
  const held = await Promise.all(formulas.map((_, i) => o.shown(0, i, 5)))
  for (let i = 0; i < formulas.length; i++) await o.set(0, `G${i + 1}`, '=' + formulas[i])
  expect(await Promise.all(formulas.map((_, i) => o.shown(0, i, 6)))).toEqual(held)
  return held
}
const same = async (cases: [formula: string, value: string][]) => expect(await results(cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))

test('how many different values the rows have that match', () =>
  same([
    ['COUNTUNIQUEIFS(B1:B7,C1:C7,">100")', '5'],
    ['COUNTUNIQUEIFS(A1:A10,C1:C10,">100")', '3'],
    ['COUNTUNIQUEIFS(B1:B7,A1:A7,"East")', '3'],
    ['COUNTUNIQUEIFS(B1:B7,A1:A7,"East",C1:C7,"<400")', '2'],
    ['COUNTUNIQUEIFS(B:B,B:B,"pen*")', '2'],
    ['COUNTUNIQUEIFS(A1:B2,C1:D2,">0")', '4'],
    // nothing matches: 0, as Google's help page says
    ['COUNTUNIQUEIFS(B1:B7,C1:C7,">1000")', '0'],
    // an empty cell is no value; a number and its text are two
    ['COUNTUNIQUEIFS(B8:B10,C8:C10,">0")', '2'],
    ['SUM(COUNTUNIQUEIFS(B1:B7,A1:A7,{"East","West"}))', '5'],
    // the way around it of the report
    ['COUNTUNIQUE(FILTER(B1:B7,C1:C7>100))', '5'],
  ]))

test('sizes that differ and half a pair', () =>
  same([
    ['COUNTUNIQUEIFS(B1:B7,C1:C6,">100")', '#VALUE!'],
    ['COUNTUNIQUEIFS(B1:B7,C1:C7,">100",A1:A3,"East")', '#VALUE!'],
    ['COUNTUNIQUEIFS(B1:B7,C1:C7,">100",A1:A7)', '#VALUE!'],
  ]))

test('many formulas over one range, which share what they read of it, and an edit of it', async () => {
  const N = 200
  const list = Array.from({ length: N }, (_, i): Cell[] => [`g${i % 4}`, `v${(i * 7) % 23}`])
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(list.map((r, i) => [...r, null, i < 40 ? { f: `COUNTUNIQUEIFS($B$1:$B$${N},$A$1:$A$${N},"g${i % 5}")` } : null, i < 40 ? { f: `COUNTIFS($A$1:$A$${N},"g${i % 5}")` } : null])) }] }))
  const wanted = (g: string) => String(new Set(list.filter((r) => r[0] === g).map((r) => r[1])).size)
  for (const [ref, r, c, v] of [['B1', 0, 1, 'new'], ['A2', 1, 0, 'g0'], ['B6', 5, 1, 'new']] as const) {
    list[r][c] = v
    await o.set(0, ref, v)
    expect(await Promise.all(Array.from({ length: 40 }, (_, i) => o.shown(0, i, 3)))).toEqual(Array.from({ length: 40 }, (_, i) => wanted(`g${i % 5}`)))
  }
})
