/** Criteria of DSUM, DCOUNT… that are formulas: worked out again for every record of the list (#1524). The results are those of Excel. */
import { describe, expect, test } from 'bun:test'
import type { FnDef } from '../src/core/xlsx/formula/fn'
import { FUNCTIONS } from '../src/core/xlsx/formula/functions'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

type Grid = (CellSpec | null)[][]
const f = (text: string) => ({ f: text })

/** the list is A1:D7 of the sheet S, the criteria stand from F1 on, the formula in F10; O has cells of another sheet */
const LIST: Grid = [['Tree', 'Age', 'Yield', 'Profit'], ['Apple', 20, 14, 105], ['Pear', 12, 10, 96], ['Cherry', 14, 9, 105], ['Apple', 15, 10, 75], ['Pear', 8, 8, 77], ['Apple', 9, 6, 45]]
const OTHER: Grid = [[13], [1], [1], [0], [1], [0], [1]]
const NAMES = '<definedName name="Old">S!$A$2:$A$2</definedName><definedName name="Limit">O!$A$1</definedName><definedName name="Age">O!$A$2</definedName><definedName name="Double">S!B2*2</definedName><definedName name="Nest">Double+0</definedName>'
const COUNT = 'DCOUNT($A$1:$D$7,,$F$1:$F$2)'

type Case = [criteria: Grid, result: CellSpec, formula?: string]
const CASES: Record<string, Case[]> = {
  'moves its relative rows with the records, not the fixed ones': [
    [[['Above'], [f('B2>AVERAGE($B$2:$B$7)')]], 33, 'DSUM($A$1:$D$7,"Yield",$F$1:$F$2)'],
    [[['Above'], [f('B2>AVERAGE($B$2:$B$7)')]], 95, 'DAVERAGE($A$1:$D$7,"Profit",$F$1:$F$2)'],
    [[['Over'], [f('D2>B2*8')]], 1],
    [[[null], [f('$B2>B$2-6')]], 2],
    [[['x'], [f('$B$2>10')]], 6],
    [[['x'], [f('$B$7>10')]], 0],
    // written for the first record: a formula written for the second is off by one, and out of the list for the last
    [[['x'], [f('B3>10')]], 3],
    [[['x'], [f('ISERROR(B3)')]], 1],
    [[['x'], [f('ISERROR(B3)')]], 0, 'DSUM($A$1:$D$20,"Yield",$F$1:$F$2)'],
    // the header is no cell of a record
    [[['x'], [f('ISERROR(B1)')]], 1],
    [[['x'], [f('ROWS($B$2:B2)=3')]], 1],
    [[['x'], [f('COUNTIF($A$2:$A$7,A2)=2')]], 2],
    [[['x'], [f('COUNTIF(A$2:A2,A2)=1')]], 3],
    [[['x'], [f('ROW(B2)=4')]], 1],
    // the row of a record ends with the list, though the criterion stands beside it
    [[['x'], [f('COLUMNS(B2:G2)=3')]], 6],
    [[['x'], [f('SUM(B2:$XFD2)>130')]], 1],
  ],
  'of another sheet: its cells stay': [
    [[['x'], [f('B2>O!$A$1')]], 3],
    [[['x'], [f('B2>O!A1')]], 3],
    [[['x'], [f('O!A2=1')]], 6],
    [[['x'], [f('S!B2>10')]], 4],
  ],
  'by the label of a column, and by names': [
    [[['x'], [f('Age>10')]], 4],
    [[['x'], [f('AND(yield>8,Profit<100)')]], 2],
    [[['x'], [f('B2>Limit')]], 3],
    [[['x'], [f('A2=Old')]], 3],
    [[['x'], [f('Double>24')]], 3],
    [[['x'], [f('_xlfn.LET(_xlpm.Age,1,_xlpm.Age>10)')]], 0],
  ],
  'takes TRUE and a number other than 0': [
    [[['x'], [f('B2-20')]], 5],
    [[['x'], [f('IF(B2>10,"TRUE","no")')]], 4],
    [[['x'], [f('IF(B2>10,"","yes")')]], 0],
    [[['x'], [f('1/(B2-20)')]], 5],
    [[['x'], [f('NA()')]], 0],
    [[['x'], [true]], 6],
    [[['x'], [3]], 6],
    [[['x'], [0]], 0],
    [[['x'], ['Apple']], 0],
    [[['x'], [null]], 6],
  ],
  'beside others: all of a row, any of the rows': [
    [[['a', 'Tree'], [f('B2>10'), 'Pear']], 1, 'DCOUNT($A$1:$D$7,,$F$1:$G$2)'],
    [[['a', 'b'], [f('B2>10'), f('C2<10')]], 1, 'DCOUNT($A$1:$D$7,,$F$1:$G$2)'],
    [[['a', 'b'], [f('B2>14'), null], [null, f('C2<9')]], 4, 'DCOUNT($A$1:$D$7,,$F$1:$G$3)'],
    [[['a', 'Tree'], [f('B2>14'), 'Apple'], [null, '=Cherry']], 3, 'DCOUNT($A$1:$D$7,,$F$1:$G$3)'],
    [[['a', 'a'], [f('B2>8'), f('B2<15')]], 3, 'DCOUNT($A$1:$D$7,,$F$1:$G$2)'],
    [[['a', 'Tree'], [f('B2>14'), null], [null, null]], 6, 'DCOUNT($A$1:$D$7,,$F$1:$G$3)'],
  ],
  'under the header of a column its result is a criterion like another': [
    [[['Tree'], [f('"Pe"&"ar"')]], 2],
    [[['Age'], [f('">"&O!A1')]], 3],
    [[['Age'], [f('B3')]], 1],
    [[['Age'], [f('B2>10')]], 0],
    [[['Tree'], [f('""')]], 6],
    [[['AGE'], ['>=14']], 3],
    [[[f('"Age "')], ['>=14']], 0],
    // labels are equal as texts are: a full-width letter is the letter
    [[['\uff21ge'], ['>=14']], 3],
    [[['\uff21ge'], [f('B2>10')]], 0],
    [[['x'], [f('\uff21ge>10')]], 4],
    [[['Tree'], ['Ap']], 3],
    [[['Tree'], ['=Ap']], 0],
  ],
  'in every database function': (
    [['SUM', 34], ['COUNT', 3], ['COUNTA', 3], ['MAX', 14], ['MIN', 10], ['GET', '#NUM!'], ['AVERAGE', 34 / 3], ['PRODUCT', 1400], ['STDEV', Math.sqrt(16 / 3)], ['STDEVP', Math.sqrt(32 / 9)], ['VAR', 16 / 3], ['VARP', 32 / 9]] as [string, CellSpec][]
  ).map(([name, v]): Case => [[['x'], [f('OR(B2>14,B2=12)')]], v, `D${name}($A$1:$D$7,"Yield",$F$1:$F$2)`]),
  'the field': [
    [[['x'], [f('B2=14')]], 9, 'DGET($A$1:$D$7,"yield",$F$1:$F$2)'],
    [[['x'], [f('B2=14')]], 'Cherry', 'DGET($A$1:$D$7,TRUE,$F$1:$F$2)'],
    [[['x'], [f('B2=14')]], '#VALUE!', 'DGET($A$1:$D$7,"Yield ",$F$1:$F$2)'],
    [[['x'], [f('B2=14')]], '#VALUE!', 'DCOUNT($A$1:$D$7,"",$F$1:$F$2)'],
    [[['x'], [f('B2=14')]], '#VALUE!', 'DCOUNT($A$1:$D$7,$Z$99,$F$1:$F$2)'],
    [[['x'], [f('B2=14')]], '#VALUE!', 'DCOUNT($A$1:$D$1,,$F$1:$F$2)'],
  ],
}
/** the rows of S with the criteria and the formula */
function sheet(criteria: Grid, formula: string): Grid {
  const grid: Grid = Array.from({ length: 10 }, (_, r) => [...(LIST[r] ?? [null, null, null, null]), null, ...(criteria[r] ?? [])])
  grid[9] = [null, null, null, null, null, f(formula)]
  return grid
}
// (end of the cases)

const open = async (grid: Grid) => openBook(await book({ names: NAMES, sheets: [{ name: 'S', rows: rows(grid) }, { name: 'O', rows: rows(OTHER) }] }))

/** the text of a cell, once it is computed (after the sheets behind the first are read) */
async function shown(o: Opened, ref = 'F10') {
  const { r, c } = at(ref)
  for (let i = 0; i < 400 && !(await o.shown(0, r, c)); i++) await new Promise((done) => setTimeout(done, 5))
  return o.shown(0, r, c)
}

describe('a criterion that is a formula', () => {
  for (const [name, cases] of Object.entries(CASES))
    test(name, async () => {
      for (const [criteria, result, formula = COUNT] of cases) {
        const got = await shown(await open(sheet(criteria, formula)))
        const note = `${formula} ${JSON.stringify(criteria)}`
        if (typeof result === 'number') expect([note, Number(got).toFixed(6)]).toEqual([note, result.toFixed(6)])
        else expect([note, got]).toEqual([note, result as string])
      }
    })
})

describe('how far the list and the criteria go', () => {
  const HEAD: Grid = [['Tree', 'Age', 'Yield']]
  const opened = (formula: string, data: Grid, criteria: Grid) =>
    book({ sheets: [{ name: 'S', rows: rows([[f(formula)]]) }, { name: 'Data', rows: rows(data) }, { name: 'K', rows: rows(criteria) }] }).then((b) => openBook(b))
  test('a list with nothing below its header has no records; one that is a row high is no list', async () => {
    for (const [formula, result] of [
      ['DSUM(Data!A:C,2,K!A1:A2)', '0'], ['DCOUNT(Data!A1:C500,,K!A1:A2)', '0'], ['DCOUNTA(Data!A1:C2,"Tree",K!A1:A2)', '0'], ['DAVERAGE(Data!A:C,"Age",K!A1:A2)', '#DIV/0!'], ['DGET(Data!A:C,2,K!A1:A2)', '#VALUE!'], ['DCOUNT(Data!A1:C1,,K!A1:A2)', '#VALUE!'],
    ])
      expect([formula, await shown(await opened(formula, HEAD, [['Tree'], ['=Pear']]), 'A1')]).toEqual([formula, result])
  })
  test('rows without a cell below the last record are none, those between records are', async () => {
    const data: Grid = [...HEAD, ['Pear', 1, 2], [null], ['Apple', 3, 4], ['Fig', 5, 6]]
    for (const range of ['A:C', 'A1:C5', 'A1:C500', '$A$1:$C$1048576']) expect([range, await shown(await opened(`DCOUNT(Data!${range},,K!A1:A2)`, data, [['Tree'], ['<>Apple']]), 'A1')]).toEqual([range, '3'])
  })
  test('a cell beside the list, below its last record, makes no more of them', async () => {
    const data: Grid = [...HEAD, ['Pear', 1, 2], ['Fig', 5, 6], ...Array.from({ length: 80 }, (): Grid[number] => []), [null, null, null, null, 'note']]
    for (const formula of ['DCOUNT(Data!A1:C500,,K!A1:A2)', 'DCOUNTA(Data!A:C,,K!A1:A2)', 'DCOUNT(Data!A1:C60,,K!A1:A2)']) expect([formula, await shown(await opened(formula, data, [['Tree'], ['<>Apple']]), 'A1')]).toEqual([formula, '2'])
  })
  test('a whole column of criteria has rows without a condition: every record is taken', async () => {
    const data: Grid = [...HEAD, ['Pear', 1, 2], ['Apple', 3, 4]]
    for (const [range, result] of [['A1:A2', '1'], ['A1:A3', '2'], ['A:A', '2'], ['A1:A1', '#VALUE!']]) expect([range, await shown(await opened(`DCOUNT(Data!A1:C3,,K!${range})`, data, [['Tree'], ['Pear']]), 'A1')]).toEqual([range, result])
    expect(await shown(await opened('DCOUNT(Data!A1:C3,,K!A:A)', data, [['Tree']]), 'A1')).toBe('2')
  })
})

describe('the result is computed again', () => {
  test('when a cell of the list changes, one the criterion reads elsewhere, or the criterion', async () => {
    const o = await open(sheet([['x'], [f('B2>$H$1')]], COUNT))
    expect(await shown(o)).toBe('6')
    await o.set(0, 'H1', '13')
    expect(await shown(o)).toBe('3')
    await o.set(0, 'B7', '30')
    expect(await shown(o)).toBe('4')
    await o.set(0, 'F2', '=B2>O!$A$1+5')
    expect(await shown(o)).toBe('2')
    await o.load(1)
    await o.set(1, 'A1', '1')
    expect(await shown(o)).toBe('6')
    await o.set(0, 'F2', '=Age>Limit*10')
    expect(await shown(o)).toBe('5')
    await o.set(1, 'A1', '2')
    expect(await shown(o)).toBe('1')
    for (let i = 0; i < 3; i++) await o.engine.call('xlsx.undo', [])
    expect(await shown(o)).toBe('2')
  })
  test('with rows put into the list, and a criterion that is computed in the same recalculation', async () => {
    // (H1 counts the rows of the list above 10, the second criterion reads it)
    const o = await open(sheet([['x', 'y', f('DCOUNT($A$1:$D$7,,$F$1:$F$2)')], [f('B2>10'), f('B2>$H$1*4')]], 'DCOUNT($A$1:$D$7,,$G$1:$G$2)'))
    expect([await shown(o, 'H1'), await shown(o)]).toEqual(['4', '1'])
    await o.set(0, 'B2', '1')
    expect([await shown(o, 'H1'), await shown(o)]).toEqual(['3', '2'])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 3, n: 1 }])
    await o.set(0, 'B4', '50')
    expect([await shown(o, 'H1'), await shown(o, 'F11')]).toEqual(['4', '1'])
  })
  test('a criterion that reads the result is a circle, not an endless one', async () => {
    const o = await open(sheet([['x'], [f('B2>$F$10')]], COUNT))
    expect(await shown(o)).toBe('0')
    await o.set(0, 'F2', '=B2>10')
    expect(await shown(o)).toBe('4')
  })
})

test('the functions that ask for one choice of records choose them once', async () => {
  const n = 2000
  const list: Grid = [['Tree', 'Age', null, 'x', 'y'], ...Array.from({ length: n }, (_, i): Grid[number] => ['Pear', i % 100, null, ...(i ? [] : [f('B2>AVERAGE($B$2:$B$2001)'), f('MOD(B2,7)=1')])])]
  for (let k = 0; k < 40; k++) list[k + 9][6] = f(`D${k % 2 ? 'SUM' : 'COUNT'}($A$1:$B$${n + 1},"Age",$D$1:$E$2)`)
  for (const row of list) for (let c = 0; c < row.length; c++) row[c] ??= null
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(list) }] }))
  const calc = (o.engine as any).xlsx.calc
  const before = calc.singles
  await o.set(0, 'B3', '99')
  expect([await o.shown(0, 9, 6), await o.shown(0, 10, 6)]).toEqual(['161', '12019'])
  // (a cell or two a record for each of the two criteria, not for each of the 40 functions too)
  expect(calc.singles - before).toBeLessThan(10 * n)
})

test('what is the same for every record is worked out once', async () => {
  const n = 300
  const stdev = FUNCTIONS.STDEV as Extract<FnDef, { kind: 'eager' }>
  const real = stdev.fn
  let calls = 0
  stdev.fn = (...args) => (calls++, real(...args))
  for (const criterion of ['B2>AVERAGE($B$2:$B$301)+STDEV($B$2:$B$301)', 'AND(B2>Mean,Age<99)', 'STDEV($B$2:$B$301)>1']) {
    const list: Grid = [['Tree', 'Age', null, 'x'], ...Array.from({ length: n }, (_, i): Grid[number] => ['Pear', i % 100, null, i ? null : f(criterion)])]
    list[5][3] = f(`DCOUNT($A$1:$B$${n + 1},,$D$1:$D$2)`)
    const o = await openBook(await book({ names: `<definedName name="Mean">STDEV(S!$B$2:$B$${n + 1})</definedName>`, sheets: [{ name: 'S', rows: rows(list) }] }))
    calls = 0
    await o.set(0, 'B3', '98')
    expect([criterion, Number(await o.shown(0, 5, 3)) > 50]).toEqual([criterion, true])
    // (by the criterion's own cell, and by the function)
    expect(calls).toBeLessThanOrEqual(2)
  }
  stdev.fn = real
  // but not a part that a name of LET, or chance, makes another
  const cases: [string, string][] = [
    ['_xlfn.LET(_xlpm.Limit,B2,_xlpm.Limit*1>10)', '4'], ['_xlfn.LET(_xlpm.q,B2,SUM(_xlpm.q)>10)', '4'], ['SUM(B2,$B$2)>30', '4'], ['SUM($B$2:$B$3,Limit)=45', '6'],
    ['_xlfn.LET(_xlpm.Limit,B2,_xlpm.Limit>10)', '4'], ['_xlfn.LAMBDA(_xlpm.Limit,_xlpm.Limit>10)(B2)', '4'], ['_xlfn.LET(Limit,B2,Limit>10)', '4'], ['Nest>24', '3'],
    // (what a text names stays where it is, and is the name of the workbook)
    ['INDIRECT("B2")>10', '6'], ['INDIRECT("Age")>10', '0'],
  ]
  for (const [criterion, count] of cases) expect([criterion, await shown(await open(sheet([['x'], [f(criterion)]], COUNT)))]).toEqual([criterion, count])
})

test('chance is asked anew for every record', async () => {
  const n = 200
  for (const criterion of ['RAND()<0.5', 'Luck<0.5', 'IF(TRUE,Luck)+0<0.5']) {
    const list: Grid = [['Age', null, 'x'], ...Array.from({ length: n }, (_, i): Grid[number] => [i, null, i ? null : f(criterion)])]
    list[5][2] = f(`DCOUNT($A$1:$A$${n + 1},,$C$1:$C$2)`)
    const o = await openBook(await book({ names: '<definedName name="Luck">RAND()</definedName>', sheets: [{ name: 'S', rows: rows(list) }] }))
    await o.set(0, 'A2', '1')
    const taken = Number(await shown(o, 'C6'))
    // (none or all of 200: once in 10^60)
    expect([criterion, taken > 0 && taken < n]).toEqual([criterion, true])
  }
})

test('each row of a data table chooses its own records', async () => {
  const list: Grid = [['Age', 'x', 5], ...Array.from({ length: 20 }, (_, i): Grid[number] => [i, i ? null : f('A2>$C$1')])]
  list[1].push(null, null, f('DCOUNT($A$1:$A$21,,$B$1:$B$2)'))
  for (let i = 0; i < 3; i++) list[2 + i].push(null, i * 7, 0)
  const table = rows(list).replace('<c r="E3"><v>0</v></c>', '<c r="E3"><f t="dataTable" ref="E3:E5" dt2D="0" dtr="0" r1="C1"/><v>0</v></c>')
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: table }] }))
  await o.set(0, 'C1', '15')
  expect(await Promise.all([1, 2, 3, 4].map((r) => o.shown(0, r, 4)))).toEqual(['4', '19', '12', '5'])
})

test('the steps a formula may take are those of all its records: past them it is #NUM!', async () => {
  const n = 2500
  const list: Grid = [['Age', null, 'x'], ...Array.from({ length: n }, (_, i): Grid[number] => [i, null, i ? null : f('_xlfn.REDUCE(A2,_xlfn.SEQUENCE(5000),_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))>0')])]
  list[5][2] = f(`DCOUNT($A$1:$A$${n + 1},,$C$1:$C$2)`)
  list[6][2] = f('DCOUNT($A$1:$A$11,,$C$1:$C$2)')
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(list) }] }))
  expect([await shown(o, 'C6'), await shown(o, 'C7')]).toEqual(['#NUM!', '10'])
}, 30_000)

test('a part that is the same for every record is an argument left out for each of them', async () => {
  // ($H$1 is empty, so IF hands on the argument left out: the number 0 to COUNT, empty to a text, see #1704)
  for (const [criterion, count] of [['COUNT(IF($H$1,1,),B2)=2', '6'], ['COUNT(,B2)=2', '6'], ['IF($H$1,1,)&B2="20"', '1'], ['LEN(IF($H$1,1,))=0', '6']]) {
    expect([criterion, await shown(await open(sheet([['x'], [f(criterion)]], COUNT)))]).toEqual([criterion, count])
  }
})
