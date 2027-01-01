/**
 * An argument left out (`IF(TRUE,,1)`) is an empty value, as a reference to an empty cell is: no text, and 0 where a
 * number is needed (#1704). The results are Excel's: those of the report, and recorded ones from the tests of XLibur.
 */
import { describe, expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

/** the results of `formulas`: held by a file, then typed */
async function results(formulas: string[]): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5, 'x', null], ...formulas.map((f) => [null, null, null, { f }])]) }] }))
  for (let i = 0; i < formulas.length; i++) await o.set(0, `F${i + 2}`, '=' + formulas[i])
  const typed = await Promise.all(formulas.map((_, i) => o.shown(0, i + 1, 5)))
  // (typed again where the file had them: a value a file brings is computed too)
  await o.set(0, 'A1', '5')
  for (let i = 0; i < formulas.length; i++) await o.set(0, `D${i + 2}`, '=' + formulas[i])
  expect(await Promise.all(formulas.map((_, i) => o.shown(0, i + 1, 3)))).toEqual(typed)
  return typed.map((v) => v ?? '')
}
const same = async (cases: [formula: string, value: string][]) => expect(await results(cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))

describe('an argument left out', () => {
  test('is an empty value where IF, CHOOSE, IFERROR and IFNA hand it on', () =>
    same([
      ['IF(TRUE,,1)&"|"', '|'],
      ['IF(FALSE,1,)&"|"', '|'],
      ['LEN(IF(TRUE,,1)&"")', '0'],
      ['CHOOSE(1,,"b")&"|"', '|'],
      ['IFERROR(1/0,)&"|"', '|'],
      ['IFNA(NA(),)&"|"', '|'],
      ['IF(TRUE,,1)=""', 'TRUE'],
      ['ISBLANK(IF(TRUE,IF(TRUE,,1)))', 'TRUE'],
    ]))

  test('is 0 where a number is needed, and alone in a cell', () =>
    same([
      ['IF(TRUE,,1)', '0'],
      ['CHOOSE(1,,2)', '0'],
      ['IFERROR(1/0,)', '0'],
      ['IF(TRUE,,1)+1', '1'],
      ['IF(TRUE,,1)=0', 'TRUE'],
      ['SUM(,5)', '5'],
      ['AVERAGE(IF(TRUE,,1),4)', '2'],
      ['MAX(IF(TRUE,,1),-4)', '0'],
    ]))

  test('COUNT counts it, PRODUCT leaves it out', () =>
    same([
      ['COUNT(,1)', '2'],
      ['COUNT(,)', '2'],
      ['COUNT(4,,6,7,9)', '5'],
      ['PRODUCT(,5)', '5'],
      ['PRODUCT(,)', '0'],
    ]))

  test('SWITCH takes an empty cell for 0, not for a text of no characters', () =>
    same([
      ['SWITCH(C1,"","empty",0,"zero")', 'zero'],
      ['SWITCH(C1,"","empty","other")', 'other'],
      ['SWITCH(,"","empty",0,"zero")', 'zero'],
      ['SWITCH("","","empty",0,"zero")', 'empty'],
      ['SWITCH(C1&"",0,"zero","","empty")', 'empty'],
      ['SWITCH(C1,C2,"same","other")', 'same'],
      ['SWITCH(C1,FALSE,"no","other")', 'no'],
    ]))

  test('what was right stays: IFS and SWITCH give 0, so does an array, and an empty cell is no argument left out', () =>
    same([
      ['IFS(TRUE,)&"x"', '0x'],
      ['IFS(TRUE,IF(TRUE,,1))&"x"', '0x'],
      ['SWITCH(1,1,)&"x"', '0x'],
      ['SWITCH(1,2,3,IF(TRUE,,1))&"x"', '0x'],
      ['IFNA({#N/A},)&"x"', '0x'],
      ['TRANSPOSE(IF(TRUE,,1))&"x"', '0x'],
      ['HYPERLINK("a",IF(TRUE,,1))&"x"', '0x'],
      ['COUNT(IF({1;0},,7))', '2'],
      ['COUNT(CHOOSE({1;2},,7))', '2'],
      ['COUNT(C1,1)', '1'],
      ['COUNT(VLOOKUP(5,A1:C1,3,FALSE),1)', '1'],
      ['PRODUCT(C1,5)', '5'],
      // (what IF hands on is 0 to what counts or has a value of its own for an argument left out)
      ['COUNT(IF(TRUE,,1),4)', '2'],
      ['PRODUCT(IF(TRUE,,1),4)', '0'],
      ['SUM(SEQUENCE(2,1,IF(TRUE,,5)))', '1'],
      ['XLOOKUP(9,A1:A2,A1:A2,IF(TRUE,,1))', '0'],
      // (the empty value of a cell, beside an argument left out that was not taken)
      ['COUNT(IFERROR(VLOOKUP(5,A1:C1,3,FALSE),))', '0'],
      ['COUNT(IF(TRUE,VLOOKUP(5,A1:C1,3,FALSE),))', '0'],
      ['IFS(TRUE,IF(TRUE,VLOOKUP(5,A1:C1,3,FALSE),))&"x"', 'x'],
      ['LAMBDA(x,COUNT(x))(IF(TRUE,,2))', '1'],
      ['LET(x,IF(TRUE,,2),COUNT(x))', '1'],
      ['COUNT(ARRAYFORMULA(IF(TRUE,,1)))', '1'],
      ['ARRAYFORMULA(IF(TRUE,,1))&"x"', 'x'],
    ]))
})
