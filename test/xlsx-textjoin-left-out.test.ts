/** TEXTJOIN with its second argument left out passes over empty texts, as Excel does (#1574) */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

/** A1:A5 holds Ann, Ben, an empty cell, Cleo and an empty cell; the results of `formulas`, held by a file and computed after an edit, then typed */
async function results(formulas: string[]): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['Ann'], ['Ben'], [null], ['Cleo'], [null], ...formulas.map((f) => [null, null, { f: `_xlfn.${f}` }])]) }] }))
  await o.set(0, 'A1', 'Joe')
  await o.set(0, 'A1', 'Ann')
  const held = await Promise.all(formulas.map((_, i) => o.shown(0, i + 5, 2)))
  for (let i = 0; i < formulas.length; i++) await o.set(0, `D${i + 6}`, '=' + formulas[i])
  expect(await Promise.all(formulas.map((_, i) => o.shown(0, i + 5, 3)))).toEqual(held)
  return held
}
const same = async (cases: [formula: string, value: string][]) => expect(await results(cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))

test('left out, the empty ones are left out', () =>
  same([
    ['TEXTJOIN(", ",,A1:A5)', 'Ann, Ben, Cleo'],
    ['TEXTJOIN(", ",,"a","","b")', 'a, b'],
    ['TEXTJOIN(", ",,A3,A5)', ''],
    ['TEXTJOIN({"-","+"},,A1:A5,"x")', 'Ann-Ben+Cleo-x'],
    ['TEXTJOIN(,,A1:A2)', 'AnnBen'],
  ]))

test('said, it is as said; an empty cell says FALSE', () =>
  same([
    ['TEXTJOIN(", ",TRUE,A1:A5)', 'Ann, Ben, Cleo'],
    ['TEXTJOIN(", ",FALSE,A1:A5)', 'Ann, Ben, , Cleo, '],
    ['TEXTJOIN(", ",0,"a","","b")', 'a, , b'],
    ['TEXTJOIN(", ",A3,A1:A5)', 'Ann, Ben, , Cleo, '],
    ['TEXTJOIN(", ",VLOOKUP("Ben",A1:B5,2,FALSE),"a","","b")', 'a, , b'],
    // (only the second argument: a text left out is an empty text)
    ['TEXTJOIN("-",FALSE,"a",,"b")', 'a--b'],
    ['TEXTJOIN("-",,"a",,"b")', 'a-b'],
  ]))
