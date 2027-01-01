/**
 * AND, OR and XOR leave out a text among their conditions, as Excel does (#1694). The results are those of the report and
 * recorded ones from the tests of XLibur.
 */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

/** the results of `formulas`: held by a file and computed after an edit, then typed */
async function results(formulas: string[]): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['open', 'x', 'TRUE', true, null], ...formulas.map((f) => [null, null, null, null, null, { f }])]) }] }))
  await o.set(0, 'A1', 'done')
  await o.set(0, 'A1', 'open')
  const held = await Promise.all(formulas.map((_, i) => o.shown(0, i + 1, 5)))
  for (let i = 0; i < formulas.length; i++) await o.set(0, `G${i + 2}`, '=' + formulas[i])
  expect(await Promise.all(formulas.map((_, i) => o.shown(0, i + 1, 6)))).toEqual(held)
  return held
}
const same = async (cases: [formula: string, value: string][]) => expect(await results(cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))

test('a text beside a condition is left out', () =>
  same([
    ['OR(A1="done","closed")', 'FALSE'],
    ['IF(OR(A1="done","closed"),"yes","no")', 'no'],
    ['AND(A1="open","new")', 'TRUE'],
    ['_xlfn.XOR(A1="open","new")', 'TRUE'],
    ['OR(FALSE,"")', 'FALSE'],
    ['OR(FALSE,"5")', 'FALSE'],
    ['AND("x",TRUE)', 'TRUE'],
    ['_xlfn.XOR(TRUE,"a",FALSE)', 'TRUE'],
    ['OR(A1&"",FALSE)', 'FALSE'],
    ['LET(f,OR,f(FALSE,"x"))', 'FALSE'],
  ]))

test('what stays: texts alone, TRUE and FALSE as texts, errors, cells, NOT and IF', () =>
  same([
    ['OR("closed")', '#VALUE!'],
    ['AND("","5")', '#VALUE!'],
    ['OR("TRUE",FALSE)', 'TRUE'],
    ['AND("false",TRUE)', 'FALSE'],
    ['OR(FALSE,"x",1/0)', '#DIV/0!'],
    ['OR(A1:C1)', '#VALUE!'],
    ['AND(A1:D1)', 'TRUE'],
    ['OR(FALSE,A1)', 'FALSE'],
    ['AND(TRUE,E1)', 'TRUE'],
    ['AND(TRUE,)', 'FALSE'],
    ['NOT("x")', '#VALUE!'],
    ['IF("x",1,2)', '#VALUE!'],
  ]))
