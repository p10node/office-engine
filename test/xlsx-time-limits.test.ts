/** TIME with more than 32767 hours, minutes or seconds (results of Excel) */
import { describe, expect, test } from 'bun:test'
import { evaluate, FormulaError, parseFormula, type CellProvider } from '../src/core/xlsx/formula'

const provider: CellProvider = { value: (_s, r, c) => (c === 0 ? ([40000, 32767][r] ?? null) : null), bounds: () => ({ rows: 2, cols: 1 }) }
const calc = (f: string): unknown => {
  const v = evaluate(parseFormula(f), { provider, r: 9, c: 9 })
  return v instanceof FormulaError ? v.code : v
}

describe('TIME takes up to 32767 of each', () => {
  for (const f of ['TIME(32768,0,0)', 'TIME(0,32768,0)', 'TIME(0,0,32768)', 'TIME(0,0,A1)', 'TIME(8,0,A1)', 'TIME("32768",0,0)', 'TIME(20,0,-32769)', 'TIME(20000,-32769,0)', 'TIME(32767,0,-40000)'])
    test(`${f} is #NUM!`, () => expect(calc(f)).toBe('#NUM!'))
  for (const [f, seconds] of [
    ['TIME(32767,0,0)', 7 * 3600],
    ['TIME(0,32767,0)', 18 * 3600 + 7 * 60],
    ['TIME(0,0,A2)', 32767],
    ['TIME(0,0,32767.9)', 32767],
    ['TIME(20,0,-32768)', 72000 - 32768],
    ['TIME(20000,-32768,0)', 13 * 3600 + 52 * 60],
  ] as const)
    test(`${f} is a time`, () => expect(Math.round((calc(f) as number) * 86400)).toBe(seconds))

  test('a time past a day has the last digits it has in Excel', () => {
    expect(['TIME(25,0,0)', 'TIME(30,10,0)', 'TIME(49,7,3)', 'TIME(0,1500,0)', 'TIME(24,0,0)', 'TIME(23,10,0)'].map(calc)).toEqual([0.04166666666666674, 0.2569444444444444, 0.04656249999999984, 0.04166666666666674, 0, 0.9652777777777778])
  })
})
