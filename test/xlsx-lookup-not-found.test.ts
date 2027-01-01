/** VLOOKUP and HLOOKUP look for the value before they look at the column number, as Excel does (#1713) */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

const DATA = [
  ['Item', 'Price', 1, 5, 9],
  ['pen', 2, 'a', 'b', 'c'],
  ['ink', 5, null, null, null],
]
/** the results of `formulas`: held by a file and computed after an edit, then typed */
async function results(formulas: string[]): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([...DATA, ...formulas.map((f) => [null, null, null, null, null, null, { f }])]) }] }))
  await o.set(0, 'A3', 'cup')
  await o.set(0, 'A3', 'ink')
  const held = await Promise.all(formulas.map((_, i) => o.shown(0, i + 3, 6)))
  for (let i = 0; i < formulas.length; i++) await o.set(0, `H${i + 4}`, '=' + formulas[i])
  expect(await Promise.all(formulas.map((_, i) => o.shown(0, i + 3, 7)))).toEqual(held)
  return held
}
const same = async (cases: [formula: string, value: string][]) => expect(await results(cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))

test('a value that is not in the list is #N/A, whatever the column number', () =>
  same([
    ['VLOOKUP("cap",A2:B3,5,FALSE)', '#N/A'],
    ['_xlfn.IFNA(VLOOKUP("cap",A2:B3,5,FALSE),"none")', 'none'],
    ['HLOOKUP("Qty",A1:B3,5,FALSE)', '#N/A'],
    ['_xlfn.IFNA(HLOOKUP("Qty",A1:B3,5,FALSE),"none")', 'none'],
    // the approximate match, smaller than all
    ['VLOOKUP(1,B2:B3,2)', '#N/A'],
    ['HLOOKUP(0,C1:E2,3,TRUE)', '#N/A'],
    ['VLOOKUP("cap",{"pen",2;"ink",5},3,FALSE)', '#N/A'],
  ]))

test('one that is in the list is #REF! past the last column, and a number under 1 is #VALUE! first', () =>
  same([
    ['VLOOKUP("pen",A2:B3,5,FALSE)', '#REF!'],
    ['_xlfn.IFNA(VLOOKUP("pen",A2:B3,5,FALSE),"none")', '#REF!'],
    ['VLOOKUP("pen",A2:B3,3,FALSE)', '#REF!'],
    ['HLOOKUP("Item",A1:B3,4,FALSE)', '#REF!'],
    ['HLOOKUP(6,C1:E2,3)', '#REF!'],
    ['VLOOKUP("cap",A2:B3,0,FALSE)', '#VALUE!'],
    ['HLOOKUP("Qty",A1:B3,-1,FALSE)', '#VALUE!'],
    ['VLOOKUP(NA(),A2:B3,5,FALSE)', '#N/A'],
    ['VLOOKUP("cap",A2:B3,1/0,FALSE)', '#DIV/0!'],
    ['VLOOKUP("pen",A2:B3,2,FALSE)', '2'],
    ['VLOOKUP("ink",A2:B3,2.9,FALSE)', '5'],
    ['HLOOKUP(6,C1:E2,2)', 'b'],
  ]))
