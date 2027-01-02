/** what Excel makes of the last binary digits of a result (#1523, #1525, #1676): the values of the tables are those Excel gave */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError, type Value } from '../src/core/xlsx/formula'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

/** the value of a formula over the numbers of column A */
function calc(f: string, a: Value[] = []): Value {
  const provider = { value: (_: unknown, r: number, c: number) => (c === 0 ? (a[r] ?? null) : null), bounds: () => ({ rows: a.length, cols: 1 }), hasSheet: () => true }
  const v = evaluateFormula(f, { provider, r: 50, c: 5 })
  return v instanceof FormulaError ? v.code : v
}
const table = (cases: [string, Value][], a?: Value[]) => expect(cases.map(([f]) => [f, calc(f, a)])).toEqual(cases)

/** three amounts that balance: what is left of their sum is -1.13686837721616E-13 */
const BALANCED = [1200.35, -800.1, -400.25]
const REST = -1.1368683772161603e-13

describe('the last + or - of a formula (#1676)', () => {
  test('a difference of long whole numbers is kept', () => {
    table([
      ['1000000000000000-999999999999999', 1],
      ['1E+15+1-1E+15', 1],
      ['2E+15+2-2E+15', 2],
      ['1E+15+3-(1E+15+2)', 1],
      ['999999999999999-999999999999998', 1],
      ['1E+14+1-1E+14', 1],
      ['4.1-4', 0.09999999999999964],
    ])
  })
  test('what is left is 0 from 50 powers of 2 below the first number on', () => {
    // steps of 2^-53 below 1, of 2^-52 below 1.5
    const below = (x: number, steps: number, step: number) => calc('A1-A2', [x, x - steps * step])
    expect([1, 2, 7, 8, 15].map((k) => below(1, k, 2 ** -53))).toEqual([0, 0, 0, 0, 0])
    expect(below(1, 16, 2 ** -53)).toBe(2 ** -49)
    expect([1, 3, 7].map((k) => below(1.5, k, 2 ** -52))).toEqual([0, 0, 0])
    expect(below(1.5, 8, 2 ** -52)).toBe(2 ** -49)
    // the first number counts, not the larger one
    expect(calc('A1-A2', [2 - 2 ** -49, 2])).toBe(-(2 ** -49))
    expect(calc('A1-A2', [2, 2 - 2 ** -49])).toBe(0)
  })
  test('only the last one, and not in parentheses', () => {
    table([
      ['0.5-0.4-0.1', 0],
      ['(0.5-0.4-0.1)', -2.7755575615628914e-17],
      ['(0.5-0.4)-0.1', 0],
      ['(0.5-0.4-0.1)*1', -2.7755575615628914e-17],
      ['IF(TRUE,0.5-0.4-0.1)', -2.7755575615628914e-17],
      ['SUM(0.5-0.4-0.1)', -2.7755575615628914e-17],
      ['LAMBDA(x,x-0.4-0.1)(0.5)', 0],
      ['LAMBDA(x,(x-0.4-0.1))(0.5)', -2.7755575615628914e-17],
    ])
  })
  test('the definition of a name ends as a formula does', async () => {
    const names = '<definedName name="Off">0.5-0.4-0.1</definedName><definedName name="Kept">(0.5-0.4-0.1)</definedName>'
    const o = await openBook(await book({ names, sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B1', '=IF(Off=0,"zero","not")')
    await o.set(0, 'B2', '=IF(Kept*1E+20<-1,"kept","zero")')
    expect([await o.shown(0, 0, 1), await o.shown(0, 1, 1)]).toEqual(['zero', 'kept'])
  })
  test('a number is read with all its digits', () => {
    table([
      ['1000000000000001-1000000000000000', 1],
      ['1234567890123456-1234567890123450', 6],
      ['9007199254740991-9007199254740990', 1],
      ['9007199254740990-9007199254740991', -1],
      ['1234567890123456', 1234567890123456],
      ['-1234567890123459', -1234567890123459],
      ['12345678901234567890', 12345678901234567890],
      ['0.00012345678901234567', 0.00012345678901234567],
      ['123456789012345678E-10', 12345678.9012345678],
      ['SUM({1234567890123456})', 1234567890123456],
      ['"1234567890123456"+0', 1234567890123456],
      ['VALUE("0001234567890123456")', 1234567890123456],
      ['NUMBERVALUE("1000000000000009")', 1000000000000009],
      // (numbers with a fraction that balance are 0 still, and so are whole ones past the last a number holds to the unit)
      ['1.1-1-0.1', 0],
      ['9007199254740993-9007199254740992', 0],
      ['0.1+0.2', 0.30000000000000004],
    ])
  })
  // a file can hold a number of 16 digits, and Excel's formulas find it by those they read of it
  test('a longer number in a cell equals the same one in a formula', () => {
    const long = [1111222233334444, 1.111222233334444, -1111222233334444]
    table([
      ['A1=1111222233334444', true],
      ['A1<=1111222233334444', true],
      ['A1>1111222233334444', false],
      ['VALUE("1111222233334444")=A1', true],
      ['COUNTIF(A1:A3,1111222233334444)', 1],
      ['SUMIF(A1:A3,1111222233334444)', 1111222233334444],
      ['SWITCH(A1,1111222233334444,"yes","no")', 'yes'],
      ['A2=1.111222233334444', true],
      ['COUNTIF(A1:A3,-1111222233334444)', 1],
      ['A1=1111222233334450', false],
      ['A1=1111222233334430', false],
      ['A2=1.11122223333445', false],
    ], long)
    expect(calc('A1=1111222233334456', [1111222233334456])).toBe(true)
  })
})

describe('sums of numbers that balance (#1523)', () => {
  test('are 0 in SUM, AVERAGE, SUBTOTAL and AGGREGATE', () => {
    table(
      [
        ['SUM(A1:A3)', 0],
        ['IF(SUM(A1:A3)=0,"OK","Off")', 'OK'],
        ['SUBTOTAL(9,A1:A3)', 0],
        ['SUBTOTAL(109,A1:A3)', 0],
        ['SUBTOTAL(1,A1:A3)', 0],
        ['AVERAGE(A1:A3)', 0],
        ['AVERAGEA(A1:A3)', 0],
        ['AGGREGATE(9,6,A1:A3)', 0],
        ['AGGREGATE(1,6,A1:A3)', 0],
        ['IFERROR(100/SUM(A1:A3),"divided by 0")', 'divided by 0'],
        ['SIGN(SUM(A1:A3))', 0],
        ['REDUCE(0,A1:A3,LAMBDA(a,b,a+b))', 0],
        ['SUM(A1,A2,A3)', 0],
        ['A1+A2+A3', 0],
      ],
      BALANCED,
    )
  })
  test('keep what is left in the functions that do in Excel', () => {
    table(
      [
        ['SUMIF(A1:A3,"<>x")', REST],
        ['SUMIFS(A1:A3,A1:A3,"<>x")', REST],
        ['AVERAGEIF(A1:A3,"<>x")', REST / 3],
        ['SUMPRODUCT(A1:A3)', REST],
        ['(A1+A2+A3)', REST],
      ],
      BALANCED,
    )
  })
  test('the last number added decides', () => {
    // (a 0 after them: nothing was taken from a larger number any more)
    table([['SUM(A1:A3,0)', REST], ['SUM(A1:A3)', 0], ['SUM(A1:A4)', REST]], [...BALANCED, 0])
  })
  test('running totals and the totals of the status bar', async () => {
    const n = 600
    const grid: (CellSpec | null)[][] = Array.from({ length: n }, (_, r) => [BALANCED[r % 3], { f: `SUM(A$1:A${r + 1})` }, { f: `AVERAGE(A$1:A${r + 1})` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    await o.set(0, 'E1', '=1')
    // the same sum, added up here number by number
    let sum = 0
    const want = grid.map((_, r) => {
      const before = sum
      sum += BALANCED[r % 3]
      const exp = (x: number) => Math.floor(Math.log2(Math.abs(x)))
      return sum !== 0 && exp(sum) <= exp(before) - 50 ? 0 : sum
    })
    expect(want[2]).toBe(0)
    for (const r of [2, 3, 5, 299, 599]) {
      await o.set(0, 'E1', `=B${r + 1}=0`)
      expect([r, await o.shown(0, 0, 4)]).toEqual([r, want[r] === 0 ? 'TRUE' : 'FALSE'])
    }
    const s: any = await o.engine.call('xlsx.stats', [0, { r0: 0, c0: 0, r1: 2, c1: 0 }])
    expect([s.sum, s.count]).toEqual([0, 3])
  })
})

describe('a number cut down to a whole one (#1525)', () => {
  test('INT', () => {
    table([
      ['INT(0.29*100)', 29],
      ['INT(1.15*100)', 115],
      ['INT(19.99*100)', 1999],
      ['INT(8.7*100)', 870],
      ['INT(0.57*100)', 57],
      ['INT(4.8/0.4)', 12],
      ['INT(0.3/0.1)', 3],
      ['INT(-0.29*100)', -29],
      ['INT(-2.5)', -3],
      ['INT(28.99999999999)', 28],
    ])
  })
  test('counts, places and parts of dates', () => {
    table([
      ['LEFT("abcdefgh",0.29*100-24)', 'abcde'],
      ['RIGHT("abcdefgh",0.29*100-24)', 'defgh'],
      ['LEFT("abcdefgh",4.9999)', 'abcd'],
      ['LEFT("abc",-0.1)', '#VALUE!'],
      ['DATE(2026,1,0.29*100)', 46051],
      ['INDEX({1,2,3,4,5},0.29*100-24)', 5],
      ['VLOOKUP(1,{1,2,3,4,5},0.29*100-24,FALSE)', 5],
      ['ADDRESS(0.29*100,1)', '$A$29'],
      ['FACT(0.29*100-24)', 120],
      ['CHAR(0.29*100+36)', 'A'],
      ['ROUND(1.23456789,0.29*100-24)', 1.23457],
      // these cut it off as it is
      ['MID("abcdefgh",0.29*100-24,1)', 'd'],
      ['REPT("x",0.29*100-24)', 'xxxx'],
      ['CHOOSE(0.29*100-24,1,2,3,4,5)', 4],
      ['TRUNC(0.29*100)', 29],
    ])
  })
  test('MOD, QUOTIENT, LARGE and SMALL', () => {
    table([
      ['MOD(0.7,0.1)', 0],
      ['MOD(-3,2)', 1],
      ['MOD(3,-2)', -1],
      ['MOD(-1E-20,3)', 0],
      ['MOD(1E+15,1)', 0],
      ['QUOTIENT(0.3,0.1)', 3],
      ['QUOTIENT(-7,2)', -3],
      ['SMALL({1,2,3,4,5},2.5)', 2],
      ['LARGE({1,2,3,4,5},2.5)', 3],
      ['SMALL({1,2,3,4,5},0.9)', '#NUM!'],
      ['ISODD(2.9999999)', false],
      ['ISODD(2.99999999999)', true],
    ])
  })
  test('a date and time a moment before midnight is the next day', () => {
    table([
      ['DAY(46051-0.4/86400)', calc('DAY(46051)')],
      ['DAY(46051-0.6/86400)', calc('DAY(46050)')],
    ])
  })
})
