/** results that Excel does not give, because of how it keeps numbers, and that are right and of use: they are given here (#1907, #1406) */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError, type CellProvider } from '../src/core/xlsx/formula'

const provider: CellProvider = { value: (_s, r, c) => (c === 0 ? ([45000, 32768][r] ?? null) : null), bounds: () => ({ rows: 2, cols: 1 }) }
const calc = (f: string): unknown => {
  const v = evaluateFormula(f, { provider, r: 9, c: 9 })
  return v instanceof FormulaError ? v.code : v
}

describe('beyond the limits of Excel', () => {
  test('TIME takes any number of hours, minutes and seconds', () => {
    const at = (h: number, m = 0, s = 0) => h * 3600 + m * 60 + s
    const list: [string, number][] = [
      ['TIME(0,0,A1)', at(12, 30)],
      ['TIME(0,0,A2)', at(9, 6, 8)],
      ['TIME(0,40000,0)', at(18, 40)],
      ['TIME(40000,0,0)', at(16)],
      ['TIME(20,0,-40000)', at(8, 53, 20)],
      ['TIME(25,0,0)', at(1)],
    ]
    expect(list.map(([f]) => [f, Math.round((calc(f) as number) * 86400)])).toEqual(list)
    expect(calc('TIME(0,0,-1)')).toBe('#NUM!')
  })

  test('MOD takes a number of any size', () => {
    const list: [string, unknown][] = [
      ['MOD(1E+15,7)', 6],
      ['MOD(1E+15,1)', 0],
      ['MOD(1E+16,7)', 4],
      ['MOD(1E+20,7)', 2],
      ['MOD(-1E+15,7)', 1],
      ['MOD(1234567890123456,97)', Number(1234567890123456n % 97n)],
      ['MOD(5,0)', '#DIV/0!'],
    ]
    expect(list.map(([f]) => [f, calc(f)])).toEqual(list)
  })

  test('a text longer than a cell holds is all there inside a formula', () => {
    const list: [string, unknown][] = [
      ['LEN(REPT("a",32767)&"bcd")', 32770],
      ['RIGHT(REPT("a",32767)&"bcd",4)', 'abcd'],
      ['LEN(REPT("a",32767)&REPT("b",32767)&"c")', 65535],
      ['MATCH(REPT("a",300)&"b",REPT("a",300)&{"a","b"},0)', 2],
      ['COUNTIF(A1:A2,REPT("a",300))', 0],
    ]
    expect(list.map(([f]) => [f, calc(f)])).toEqual(list)
    // (there is an end to it: this would take the memory of the page)
    expect(calc('LEN(REDUCE("ab",SEQUENCE(40),LAMBDA(a,x,a&a)))')).toBe('#VALUE!')
  })

  test('decimals that go in evenly leave no remainder', () => {
    const list: [string, unknown][] = [
      ['MOD(0.7,0.1)', 0],
      ['MOD(-0.7,0.1)', 0],
      ['MOD(0.3,-0.1)', 0],
      ['MOD(6.3,2.1)', 0],
      ['MOD(1000000.3,0.1)', 0],
      ['QUOTIENT(0.3,0.1)', 3],
      ['QUOTIENT(-0.7,0.1)', -7],
      ['QUOTIENT(0.29*100,1)', 29],
      // what is left over is left over
      ['MOD(0.75,0.1)<0.06', true],
      ['QUOTIENT(0.39,0.1)', 3],
      ['ROUND(MOD(46146.25,1),10)', 0.25],
      ['MOD(1000000000000.5,1)', 0.5],
      ['QUOTIENT(7,2)', 3],
    ]
    expect(list.map(([f]) => [f, calc(f)])).toEqual(list)
  })
})
