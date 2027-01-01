/** AGGREGATE 14 to 19 with several ranks: the three largest, the smallest ones that meet a condition (results of Excel) */
import { describe, expect, test } from 'bun:test'
import { evaluate, evaluateDynamic, FormulaError, parseFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { ERR } from '../src/core/xlsx/formula/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const A: Value[] = [5, 'n/a', 8, 1, ERR.DIV0, 3]
const B: Value[] = [3, 2, 1]
const C: Value[] = ['a', 'b', 'a', 'a', 'b', 'a']
const provider: CellProvider = { value: (_s, r, c) => [A, B, C][c]?.[r] ?? null, bounds: () => ({ rows: 6, cols: 3 }) }
const calc = (f: string) => evaluateDynamic(parseFormula(f), { provider, r: 20, c: 20 }).map((row) => row.map((v) => (v instanceof FormulaError ? v.code : v)))

describe('AGGREGATE with an array of ranks', () => {
  for (const [f, want] of [
    ['AGGREGATE(14,6,A1:A6,{1,2,3})', [[8, 5, 3]]],
    ['AGGREGATE(14,6,A1:A6,{1;2;3})', [[8], [5], [3]]],
    ['AGGREGATE(14,6,A1:A6,{1,2;3,4})', [[8, 5], [3, 1]]],
    ['SUM(AGGREGATE(14,6,A1:A6,{1,2,3}))', [[16]]],
    ['AVERAGE(AGGREGATE(14,6,A1:A6,{1,2}))', [[6.5]]],
    ['SUMPRODUCT(AGGREGATE(14,6,A1:A6,ROW(A1:A3)))', [[16]]],
    ['AGGREGATE(15,6,A1:A6/(C1:C6="a"),ROW(A1:A3))', [[1], [3], [5]]],
    ['IFERROR(INDEX(C1:C6,AGGREGATE(15,6,ROW(A1:A6)/(C1:C6="b"),ROW(A1:A3))),"")', [['b'], ['b'], ['']]],
    ['AGGREGATE(14,6,A1:A6,{5,1})', [['#NUM!', 8]]],
    ['COUNT(AGGREGATE(14,6,A1:A6,{1,2,9}))', [[2]]],
    ['AGGREGATE(17,6,A1:A6,{1,2,3})', [[2.5, 4, 5.75]]],
    ['AGGREGATE(18,6,A1:A6,{0.3,0.5})', [[2, 4]]],
    ['AGGREGATE(19,6,A1:A6,{1,2,3})', [[1.5, 4, 7.25]]],
    ['SUM(AGGREGATE(14,4,A1:A6,{1,2}))', [['#DIV/0!']]],
    // of a range of ranks it takes the first cell, of what is worked out of one each
    ['SUM(AGGREGATE(15,6,A1:A6,B1:B3))', [[5]]],
    ['SUM(AGGREGATE(15,6,A1:A6,B2:B3))', [[3]]],
    ['SUM(AGGREGATE(15,6,A1:A6,B1:B3+0))', [[9]]],
    // the other forms take cells there
    ['AGGREGATE(9,6,A1:A6,B1:B3)', [[23]]],
  ] as const)
    test(f, () => expect<unknown>(calc(f)).toEqual(want))

  test('fills the cells beside it, and is saved as a formula that does', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [8], [1], [3]]) }] }))
    await o.load(0)
    await o.set(0, 'C1', '=AGGREGATE(14,6,A1:A4,{1;2;3})')
    await o.set(0, 'E1', '=AGGREGATE(14,6,A1:A4,ROW(A1:A2))')
    await o.set(0, 'G1', '=AGGREGATE(9,6,A1:A4,A1:A2)')
    const column = (c: number) => Promise.all([0, 1, 2].map((r) => o.shown(0, r, c)))
    expect([await column(2), await column(4), await column(6)]).toEqual([['8', '5', '3'], ['8', '5', ''], ['30', '', '']])
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml).toContain('<f t="array" ref="C1:C3">_xlfn.AGGREGATE(14,6,A1:A4,{1;2;3})</f>')
    expect(xml).toContain('<f t="array" ref="E1:E2">_xlfn.AGGREGATE(14,6,A1:A4,ROW(A1:A2))</f>')
    expect(xml).toContain('<f>_xlfn.AGGREGATE(9,6,A1:A4,A1:A2)</f>')
  })

  test('in a file without the mark of dynamic arrays', async () => {
    const f = (f: string): CellSpec => ({ f })
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5, f('SUM(_xlfn.AGGREGATE(14,6,A1:A4,{1,2,3}))')], [8, f('_xlfn.AGGREGATE(14,6,A1:A4,{1,2,3})')], [1, f('SUMPRODUCT(_xlfn.AGGREGATE(15,6,A1:A4,ROW(A1:A3)))')], [3]]) }] }))
    await o.load(0)
    await o.set(0, 'A4', '4')
    expect(await Promise.all([0, 1, 2].map((r) => o.shown(0, r, 1)))).toEqual(['17', '8', '10'])
  })

  test('a range of ranks gives its first cell, and that of the own row in a formula of the older language', async () => {
    const f = (text: string): CellSpec => ({ f: text.replace('AGGREGATE', '_xlfn.AGGREGATE') })
    const list = [5, 8, 1, 3, 2, 12]
    const ranks = [3, 2, 1]
    const grid: CellSpec[][] = list.map((v, r) => [v, ranks[r] ?? null, f('AGGREGATE(14,6,$A$1:$A$6,$B$1:$B$3)'), f('AGGREGATE(14,6,$A$1:$A$6,$B$1:$B$3)'), f('SUMPRODUCT(AGGREGATE(14,6,$A$1:$A$6,$B$1:$B$3))')])
    // (those of column C are array formulas of one cell)
    const xml = rows(grid).replace(/(<c r="(C\d)"[^>]*>)<f>/g, '$1<f t="array" ref="$2">')
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: xml }] }))
    await o.load(0)
    await o.set(0, 'A6', '9')
    const row = (r: number) => Promise.all([2, 3, 4].map((c) => o.shown(0, r, c)))
    expect([await row(0), await row(1), await row(2), await row(3)]).toEqual([['5', '5', '5'], ['5', '8', '8'], ['5', '9', '9'], ['5', '#VALUE!', '#VALUE!']])
    // (and where a formula gives one value, as that of a rule does)
    expect(evaluate(parseFormula('AGGREGATE(14,6,A1:A6,B1:B3)'), { provider, r: 1, c: 20 })).toBe(5)
  })

  test('with IFERROR or IFNA around it the formula is saved with the mark, so that Excel works on each rank', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [8], [1], [3]]) }] }))
    await o.load(0)
    await o.set(0, 'C1', '=SUM(IFERROR(AGGREGATE(14,6,A1:A4,{1,2,90}),0))')
    await o.set(0, 'C2', '=COUNT(IFNA(LARGE(A1:A4,{1,2}),0))')
    await o.set(0, 'C3', '=SUMPRODUCT(IFERROR(LARGE(A1:A4,{1,2,90}),0))')
    expect(await Promise.all([0, 1, 2].map((r) => o.shown(0, r, 2)))).toEqual(['13', '2', '13'])
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect([...xml.matchAll(/<c r="(C\d)"[^>]* cm="1"[^>]*><f t="array"/g)].map((m) => m[1])).toEqual(['C1', 'C2', 'C3'])
  })
})
