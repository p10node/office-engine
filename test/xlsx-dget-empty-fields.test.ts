/** DGET where the field is empty in some of the records, or in all of them (results of Excel) */
import { describe, expect, test } from 'bun:test'
import { evaluate, FormulaError, parseFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { ERR } from '../src/core/xlsx/formula/types'

const CELLS: Value[][] = [
  ['Item', 'Phone', 'Left', 'Note'],
  ['Pen', null, '', 'a'],
  ['Pen', '555-1', null, 'b'],
  ['Ink', '555-2', 3, ERR.DIV0],
  ['Ink', null, null, null],
  ['Cap', null, null, ERR.DIV0],
  ['Map', '', 0, false],
  ['Nib', null, null, null],
  ['Nib', 'q', ERR.DIV0, 'z'],
  ['Ox', '', null, 5],
  ['Ox', 'w', null, ERR.NA],
  ['Item', 'Item', 'Item', 'Item'],
  ['Pen', 'Ink', 'Cap', 'Map'],
  ['Item', 'Item', 'Item', null],
  ['Nib', 'Ox', 'Zed', null],
]
const provider: CellProvider = { value: (_s, r, c) => CELLS[r]?.[c] ?? null, bounds: () => ({ rows: CELLS.length, cols: 4 }) }
const calc = (f: string): unknown => {
  const v = evaluate(parseFormula(f), { provider, r: 30, c: 10 })
  return v instanceof FormulaError ? v.code : v
}
const AT: Record<string, string> = { Pen: 'A12:A13', Ink: 'B12:B13', Cap: 'C12:C13', Map: 'D12:D13', Nib: 'A14:A15', Ox: 'B14:B15', Zed: 'C14:C15' }

describe('DGET passes over records whose field is empty', () => {
  for (const [item, phone, left, note] of [
    // two records: the one with something in the field is the result, also an error or the empty text of a formula
    ['Pen', '555-1', '', '#NUM!'],
    ['Ink', '555-2', 3, '#DIV/0!'],
    ['Nib', 'q', '#DIV/0!', 'z'],
    // nothing in any of them
    ['Cap', '#VALUE!', '#VALUE!', '#DIV/0!'],
    ['Ox', '#NUM!', '#VALUE!', '#NUM!'],
    // one record with an empty text, 0 and FALSE: those are values
    ['Map', '', 0, false],
    ['Zed', '#VALUE!', '#VALUE!', '#VALUE!'],
  ] as const)
    test(item, () => expect<unknown>(['Phone', 'Left', 'Note'].map((f) => calc(`DGET(A1:D11,"${f}",${AT[item]})`))).toEqual([phone, left, note]))

  test('an empty field is no blank to go on with', () => {
    expect(calc(`IFERROR(DGET(A1:D11,"Phone",${AT.Cap}),"none")`)).toBe('none')
    expect(calc(`ISBLANK(DGET(A1:D11,"Phone",${AT.Cap}))`)).toBe(false)
  })
})
