/** GROUPBY and PIVOTBY laid out and computed as Excel does (#1582, #1583), and functions kept side by side for them */
import { describe, expect, test } from 'bun:test'
import { evaluateDynamic, FormulaError, parseFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'

const table: Value[][] = [
  ['Region', 'Year', 'Sales', 'Boxes'],
  ['North', 2024, 10, 1],
  ['South', 2025, 20, 2],
  ['North', 2024, 30, 3],
  ['North', 2025, 40, 4],
  ['South', 2024, 50, 5],
  ['West', 2025, 60, 6],
  ['West', 2024, 70, 7],
]
const P: CellProvider = { value: (_s, r, c) => table[r]?.[c] ?? null, bounds: () => ({ rows: 8, cols: 4 }), hasSheet: () => true }
const grid = (f: string) => evaluateDynamic(parseFormula(f), { provider: P, sheet: 'S', r: 20, c: 9 })
/** the rows of a result, one text each: what is empty is `-`, shares have three digits */
const seen = (f: string) => grid(f).map((row) => row.map((v) => (v instanceof FormulaError ? v.code : v === '' ? '-' : typeof v === 'number' ? String(Math.round(v * 1000) / 1000) : String(v))).join(' '))
const one = (f: string) => seen(f).join('; ')

describe('GROUPBY', () => {
  test('headers: found and not shown when nothing is said of them, shown or made up when asked for', () => {
    const plain = ['North 80', 'South 70', 'West 130', 'Total 280']
    expect(seen('GROUPBY(A2:A8,C2:C8,SUM)')).toEqual(plain)
    expect(seen('GROUPBY(A1:A8,C1:C8,LAMBDA(a,SUM(a)))')).toEqual(plain)
    expect(seen('GROUPBY(A1:A8,C1:C8,SUM,1)')).toEqual(plain)
    expect(seen('GROUPBY(A1:A8,C1:C8,SUM,3)')).toEqual(['Region Sales', ...plain])
    expect(seen('GROUPBY(A2:A8,C2:C8,SUM,2)')).toEqual(['Row Field 1 Value 1', ...plain])
    // (said to have none: the first row is one of the data)
    expect(seen('GROUPBY(A1:A8,C1:C8,COUNT,0,0)')).toEqual(['North 3', 'Region 0', 'South 2', 'West 2'])
    expect(one('GROUPBY(A2:A8,C2:C8,SUM,4)')).toBe('#VALUE!')
    // (a filter as long as the data, or with the row of the headers)
    for (const f of ['A1:A8<>"West"', 'A2:A8<>"West"']) expect(seen(`GROUPBY(A1:A8,C1:C8,SUM,3,,,${f})`)).toEqual(['Region Sales', 'North 80', 'South 70', 'Total 150'])
    expect(one('GROUPBY(A2:A8,C2:C8,SUM,,,,A2:A8="East")')).toBe('#CALC!')
  })

  test('totals: of all, of the groups of the first field, above or below; as many fields as they need', () => {
    expect(seen('GROUPBY(A2:B8,C2:C8,SUM,,2)')).toEqual(['North 2024 40', 'North 2025 40', 'North - 80', 'South 2024 50', 'South 2025 20', 'South - 70', 'West 2024 70', 'West 2025 60', 'West - 130', 'Grand Total - 280'])
    expect(seen('GROUPBY(A2:B8,C2:C8,SUM,,-2)')).toEqual(['Grand Total - 280', 'North - 80', 'North 2024 40', 'North 2025 40', 'South - 70', 'South 2024 50', 'South 2025 20', 'West - 130', 'West 2024 70', 'West 2025 60'])
    expect(seen('GROUPBY(A2:A8,C2:C8,SUM,,-1)')[0]).toBe('Total 280')
    expect(seen('GROUPBY(A2:A8,C2:C8,SUM,,0)')).toEqual(['North 80', 'South 70', 'West 130'])
    expect(one('GROUPBY(A2:A8,C2:C8,SUM,,2)')).toBe('#VALUE!')
  })

  test('order: the groups of a field stay together, in the order of their totals; as a table the rows go on their own', () => {
    expect(seen('GROUPBY(A2:B8,C2:C8,SUM,,,-3)')).toEqual(['West 2024 70', 'West 2025 60', 'North 2024 40', 'North 2025 40', 'South 2024 50', 'South 2025 20', 'Total - 280'])
    expect(seen('GROUPBY(A2:B8,C2:C8,SUM,,0,{-1,2})')).toEqual(['West 2024 70', 'West 2025 60', 'South 2024 50', 'South 2025 20', 'North 2024 40', 'North 2025 40'])
    expect(seen('GROUPBY(A2:B8,C2:C8,SUM,,0,-2)')).toEqual(['North 2025 40', 'North 2024 40', 'South 2025 20', 'South 2024 50', 'West 2025 60', 'West 2024 70'])
    expect(seen('GROUPBY(A2:B8,C2:C8,SUM,,0,-3,,1)')).toEqual(['West 2024 70', 'West 2025 60', 'South 2024 50', 'North 2024 40', 'North 2025 40', 'South 2025 20'])
    for (const f of ['GROUPBY(A2:A8,C2:C8,SUM,,,3)', 'GROUPBY(A2:A8,C2:C8,SUM,,,0)', 'GROUPBY(A2:B8,C2:C8,SUM,,2,,,1)', 'GROUPBY(A2:B8,C2:C8,SUM,,,,,2)']) expect(one(f)).toBe('#VALUE!')
  })

  test('several columns of values, and several functions beside each other or below', () => {
    expect(seen('GROUPBY(A1:A8,C1:D8,SUM,3)')).toEqual(['Region Sales Boxes', 'North 80 8', 'South 70 7', 'West 130 13', 'Total 280 28'])
    expect(seen('GROUPBY(A2:A8,C2:C8,HSTACK(SUM,AVERAGE,PERCENTOF))')).toEqual(['- SUM AVERAGE PERCENTOF', 'North 80 26.667 0.286', 'South 70 35 0.25', 'West 130 65 0.464', 'Total 280 40 1'])
    expect(seen('GROUPBY(A2:A8,C2:C8,VSTACK(MIN,MAX),,0)')).toEqual(['North MIN 10', 'North MAX 40', 'South MIN 20', 'South MAX 50', 'West MIN 60', 'West MAX 70'])
    // as many functions as columns: one for each
    expect(seen('GROUPBY(A2:A8,C2:D8,HSTACK(SUM,MAX),,0)')).toEqual(['- SUM MAX', 'North 80 4', 'South 70 5', 'West 130 7'])
    // names of one's own; a LAMBDA; kept in a name
    expect(seen('LET(f,VSTACK(HSTACK(SUM,LAMBDA(x,MAX(x))),{"All","Most"}),GROUPBY(A2:A8,C2:C8,f,,0))')).toEqual(['- All Most', 'North 80 40', 'South 70 50', 'West 130 70'])
    expect(seen('GROUPBY(A2:A8,C2:C8,HSTACK(HSTACK(SUM,MIN),MAX),,0)')[1]).toBe('North 80 10 40')
    // (functions are no values: alone, for another function, among cells)
    expect(one('HSTACK(SUM,COUNT)')).toBe('#CALC!')
    for (const f of ['GROUPBY(A2:A8,C2:C8,VSTACK(HSTACK(SUM,MIN),HSTACK(MAX,COUNT)))', 'GROUPBY(A2:A8,C2:C8,HSTACK(SUM,A2))', 'SUM(MAP(A2:A8,HSTACK(SUM,COUNT)))', 'HSTACK(SUM,COUNT)(1)', 'GROUPBY(A2:A8,C2:C8,"SUM")']) expect(one(f)).toBe('#VALUE!')
    expect(one('IFERROR(HSTACK(SUM,COUNT)&"x","none")')).toBe('none')
  })
})

describe('PIVOTBY', () => {
  test('a function of two values is given those of the column, or what relative_to names', () => {
    const part = (rel: string) => seen(`PIVOTBY(A2:A8,B2:B8,C2:C8,LAMBDA(a,b,SUM(a)/SUM(b))${rel})`)
    const ofColumn = ['- 2024 2025 Total', 'North 0.25 0.333 0.286', 'South 0.313 0.167 0.25', 'West 0.438 0.5 0.464', 'Total 1 1 1']
    expect(part('')).toEqual(ofColumn)
    expect(part(',,,,,,,0')).toEqual(ofColumn)
    expect(part(',,,,,,,1')).toEqual(['- 2024 2025 Total', 'North 0.5 0.5 1', 'South 0.714 0.286 1', 'West 0.538 0.462 1', 'Total 0.571 0.429 1'])
    expect(part(',,,,,,,2')).toEqual(['- 2024 2025 Total', 'North 0.143 0.143 0.286', 'South 0.179 0.071 0.25', 'West 0.25 0.214 0.464', 'Total 0.571 0.429 1'])
    expect(part(',,,,,,,5')).toEqual(['#VALUE!'])
    // the group a row is in, and the one a column is in
    expect(seen('PIVOTBY(A2:B8,D2:D8>4,C2:C8,PERCENTOF,,0,,0,,A2:A8<>"West",4)')).toEqual(['- - false true', 'North 2024 0.5 -', 'North 2025 0.5 -', 'South 2024 - 1', 'South 2025 1 -'])
    expect(seen('PIVOTBY(D2:D8>4,A2:B8,C2:C8,PERCENTOF,,0,,0,,A2:A8<>"West",3)')).toEqual(['- North North South South', '- 2024 2025 2024 2025', 'false 0.5 0.5 - 1', 'true - - 1 -'])
  })

  test('names, totals and order of rows and columns', () => {
    expect(seen('PIVOTBY(A1:A8,B1:B8,C1:C8,SUM,3)')).toEqual(['- Year - -', '- 2024 2025 Total', 'Region Sales Sales Sales', 'North 40 40 80', 'South 50 20 70', 'West 70 60 130', 'Total 160 120 280'])
    expect(seen('PIVOTBY(A1:A8,B1:B8,C1:C8,SUM)')[0]).toBe('- 2024 2025 Total')
    // rows by their totals, columns by theirs
    expect(seen('PIVOTBY(A2:A8,B2:B8,C2:C8,SUM,,0,-2,0,2)')).toEqual(['- 2025 2024', 'West 60 70', 'North 40 40', 'South 20 50'])
    // totals first; those of the rows' and the columns' first field
    expect(seen('PIVOTBY(A2:A8,B2:B8,C2:C8,SUM,,-1,,-1)')).toEqual(['- Total 2024 2025', 'Total 280 160 120', 'North 80 40 40', 'South 70 50 20', 'West 130 70 60'])
    expect(seen('PIVOTBY(A2:B8,D2:D8>3,C2:C8,SUM,,2,,0)')).toEqual(['- - false true', 'North 2024 40 -', 'North 2025 - 40', 'North - 40 40', 'South 2024 - 50', 'South 2025 20 -', 'South - 20 50', 'West 2024 - 70', 'West 2025 - 60', 'West - - 130', 'Grand Total - 60 220'])
    expect(seen('PIVOTBY(D2:D8>3,A2:B8,C2:C8,SUM,,0,,2,,A2:A8<>"West")')).toEqual(['- North North North South South South Grand Total', '- 2024 2025 - 2024 2025 - -', 'false 40 - 40 - 20 20 60', 'true - 40 40 50 - 50 90'])
  })

  test('rows or columns left out; several columns of values; several functions', () => {
    expect(seen('PIVOTBY(A1:A8,,C1:C8,SUM,3)')).toEqual(['Region Sales', 'North 80', 'South 70', 'West 130', 'Total 280'])
    expect(seen('PIVOTBY(,A2:A8,C2:C8,SUM)')).toEqual(['North South West Total', '80 70 130 280'])
    expect(one('PIVOTBY(,,C2:C8,SUM)')).toBe('#VALUE!')
    expect(seen('PIVOTBY(A1:A8,B1:B8,C1:D8,SUM,3,0,,0)')).toEqual(['- Year - - -', '- 2024 2024 2025 2025', 'Region Sales Boxes Sales Boxes', 'North 40 4 40 4', 'South 50 5 20 2', 'West 70 7 60 6'])
    expect(seen('PIVOTBY(A2:A8,B2:B8,C2:C8,HSTACK(SUM,COUNT),,0,,0)')).toEqual(['- 2024 2024 2025 2025', '- SUM COUNT SUM COUNT', 'North 40 2 40 1', 'South 50 1 20 1', 'West 70 1 60 1'])
    expect(seen('PIVOTBY(A2:A8,B2:B8,C2:C8,VSTACK(SUM,COUNT),,,,0,,A2:A8="North")')).toEqual(['- - 2024 2025', 'North SUM 40 40', 'North COUNT 2 1', 'Total SUM 40 40', 'Total COUNT 2 1'])
    // (names are shown with several functions, as the row of the functions needs them)
    expect(seen('PIVOTBY(A1:A8,,C1:C8,HSTACK(COUNT,SUM),,0)')).toEqual(['- COUNT SUM', 'Region Sales Sales', 'North 3 80', 'South 2 70', 'West 2 130'])
  })

  test('thousands of fields: a group keeps what it has more than the one it is in', () => {
    expect(one('SUM(TAKE(GROUPBY(SEQUENCE(40,4000),SEQUENCE(40),SUM),,-1))')).toBe('1640')
    expect(one('SUM(TAKE(PIVOTBY(SEQUENCE(40),SEQUENCE(40,2000),SEQUENCE(40),SUM),-1,-1))')).toBe('820')
  })

  test('texts are joined in the order of the data, in a total over columns too', () => {
    expect(seen('PIVOTBY(A2:A8,B2:B8,C2:C8,LAMBDA(x,TEXTJOIN(",",TRUE,x)))')).toEqual(['- 2024 2025 Total', 'North 10,30 40 10,30,40', 'South 50 20 20,50', 'West 70 60 60,70', 'Total 10,30,50,70 20,40,60 10,20,30,40,50,60,70'])
  })
})
