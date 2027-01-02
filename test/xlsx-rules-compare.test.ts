/**
 * Rules and filters compare numbers as the formulas of the same sheet do: 0.7+0.1 is 0.8 for an icon, a top 10, a color
 * scale, a list of values and a filter of the file, as it is for `=A2>=0.8`. Two whole numbers that differ stay two.
 */
import { describe, expect, test } from 'bun:test'
import { criterionTest, limits } from '../src/core/xlsx/criteria'
import { compareNumbers, hasLike } from '../src/core/xlsx/formula/values'
import type { BlockOut, CondLook } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="2"><xf/><xf numFmtId="2" applyNumberFormat="1"/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
const f = (text: string, s?: number): CellSpec => ({ f: text, ...(s !== undefined ? { s } : {}) })

/** the values in column A under one rule, and beside them, in column B, the formula of the same sheet that says the same */
async function ruled(values: CellSpec[], rule: string, formula?: (cell: string, all: string) => string): Promise<{ o: Opened; looks: (CondLook | undefined)[]; says: string[] }> {
  const all = `$A$1:$A$${values.length}`
  const grid = values.map((v, i) => [v, ...(formula ? [f(formula(`A${i + 1}`, all))] : [])])
  const o = await openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(grid), tail: `<conditionalFormatting sqref="${all.replace(/\$/g, '')}">${rule}</conditionalFormatting>` }] }))
  // (the formulas have no values in the file: a change has them computed)
  await o.set(0, 'D1', '1')
  const b = (await o.engine.call('xlsx.block', [0, 0, values.length, true])) as BlockOut
  const row = (i: number) => b.rows.find((r) => r.r === i)
  return { o, looks: values.map((_, i) => row(i)?.cf?.find(([c]) => c === 0)?.[2]), says: values.map((_, i) => row(i)?.cells.find((c) => c[0] === 1)?.[1] ?? '') }
}
const yes = (marked: unknown): string => (marked ? 'TRUE' : 'FALSE')
const icons = (at: string[], gte = '') => `<cfRule type="iconSet" priority="1"><iconSet iconSet="${at.length}TrafficLights${at.length === 3 ? 1 : ''}">${at.map((a) => `<cfvo ${a}${gte}/>`).join('')}</iconSet></cfRule>`
const plain = (attrs: string) => `<cfRule priority="1" dxfId="0" ${attrs}/>`

/** cells that are 0.8, each another number in its last binary digit or the typed one */
const EIGHT = [0.8, f('0.7+0.1'), f('0.9-0.1'), f('0.1*8'), f('1-0.2'), f('SUM(0.1,0.7)')]

describe('conditional formats', () => {
  test('an icon begins at its limit for every cell that is equal to it', async () => {
    const values = [...EIGHT, 0.79, 0.81]
    const atLeast = await ruled(values, icons(['type="num" val="0"', 'type="num" val="0.5"', 'type="num" val="0.8"']), (c) => `${c}>=0.8`)
    expect(atLeast.looks.map((x) => x?.icon?.level)).toEqual([3, 3, 3, 3, 3, 3, 2, 3])
    expect(atLeast.looks.map((x) => yes(x?.icon?.level === 3))).toEqual(atLeast.says)
    const above = await ruled([0.3, f('0.1+0.2'), 0.31], icons(['type="num" val="0"', 'type="num" val="0.1"', 'type="num" val="0.3"'], ' gte="0"'), (c) => `${c}>0.3`)
    expect(above.looks.map((x) => x?.icon?.level)).toEqual([2, 2, 3])
    expect(above.looks.map((x) => yes(x?.icon?.level === 3))).toEqual(above.says)
  })

  test('so does one whose limit is a formula, a share of the range or a percentile', async () => {
    const formula = await ruled([0.8, 0.79, 1], icons(['type="num" val="0"', 'type="num" val="0.5"', 'type="formula" val="1-0.3+0.1"']), (c) => `${c}>=1-0.3+0.1`)
    expect(formula.looks.map((x) => x?.icon?.level)).toEqual([3, 2, 3])
    expect(formula.looks.map((x) => yes(x?.icon?.level === 3))).toEqual(formula.says)
    // (33 % of the way from 0.1 to 0.7 is 0.298, and comes out a hair above)
    const percent = await ruled([0.1, 0.298, 0.297, 0.7], icons(['type="percent" val="0"', 'type="percent" val="33"', 'type="percent" val="67"']), (c, all) => `${c}>=MIN(${all})+(MAX(${all})-MIN(${all}))*33/100`)
    expect(percent.looks.map((x) => x?.icon?.level)).toEqual([1, 2, 1, 3])
    expect(percent.looks.map((x) => yes(x!.icon!.level > 1))).toEqual(percent.says)
    const middle = await ruled([0.3, f('0.1+0.2'), 0.2, 0.9, f('0.4-0.1')], icons(['type="percentile" val="0"', 'type="percentile" val="50"', 'type="percentile" val="100"']), (c, all) => `${c}>=PERCENTILE(${all},0.5)`)
    expect(middle.looks.map((x) => x?.icon?.level)).toEqual([2, 2, 1, 3, 2])
    expect(middle.looks.map((x) => yes(x!.icon!.level > 1))).toEqual(middle.says)
  })

  test('the first and the last ones take all that are equal to the last of them', async () => {
    const top = await ruled([0.3, f('0.1+0.2'), 0.2], plain('type="top10" rank="1"'), (c, all) => `${c}>=LARGE(${all},1)`)
    expect(top.looks.map((x) => !!x)).toEqual([true, true, false])
    expect(top.looks.map(yes)).toEqual(top.says)
    const bottom = await ruled([...EIGHT, 0.9], plain('type="top10" rank="1" bottom="1"'), (c, all) => `${c}<=SMALL(${all},1)`)
    expect(bottom.looks.map((x) => !!x)).toEqual([true, true, true, true, true, true, false])
    expect(bottom.looks.map(yes)).toEqual(bottom.says)
    // (half of four: 0.9 and one of the three that are 0.3)
    const half = await ruled([0.3, f('0.1+0.2'), f('0.4-0.1'), 0.9], plain('type="top10" rank="50" percent="1"'), (c, all) => `${c}>=LARGE(${all},2)`)
    expect(half.looks.map((x) => !!x)).toEqual([true, true, true, true])
    expect(half.looks.map(yes)).toEqual(half.says)
  })

  test('what follows the formulas already: a comparison, an average', async () => {
    const atMost = await ruled([0.3, f('0.1+0.2'), 0.31], '<cfRule type="cellIs" priority="1" dxfId="0" operator="lessThanOrEqual"><formula>0.3</formula></cfRule>', (c) => `${c}<=0.3`)
    expect(atMost.looks.map(yes)).toEqual(atMost.says)
    const above = await ruled([...EIGHT], plain('type="aboveAverage"'), (c, all) => `${c}>AVERAGE(${all})`)
    expect(above.looks.map(yes)).toEqual(above.says)
    expect(above.says).not.toContain('TRUE')
  })

  test('Duplicate Values counts two numbers next to each other whose 15th digits are rounded apart', async () => {
    // (7/13 is 0.5384615384615384, seven times 1/13 ends in ...385)
    const values = [f('7/13'), f('7*(1/13)'), 0.5, f('0.1+0.2'), 0.3, 0.538461538461]
    const twice = await ruled(values, plain('type="duplicateValues"'), (c, all) => `COUNTIF(${all},${c})>1`)
    expect(twice.looks.map((x) => !!x)).toEqual([true, true, false, true, true, false])
    expect(twice.looks.map(yes)).toEqual(twice.says)
    const once = await ruled(values, plain('type="uniqueValues"'), (c, all) => `COUNTIF(${all},${c})=1`)
    expect(once.looks.map((x) => !!x)).toEqual([false, false, true, false, false, true])
    expect(once.looks.map(yes)).toEqual(once.says)
  })

  test('a color scale and bars give one look to cells that are all equal', async () => {
    const scale = await ruled(EIGHT, '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>')
    expect(new Set(scale.looks.map((x) => x?.css?.background))).toEqual(new Set(['#00ff00']))
    // (the value at the limit in the middle has its color, the one beside the limit above too)
    const three = '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="num" val="0"/><cfvo type="num" val="0.8"/><cfvo type="num" val="0.8"/><color rgb="FFFF0000"/><color rgb="FFFFFF00"/><color rgb="FF00FF00"/></colorScale></cfRule>'
    const step = await ruled([0.8, f('0.7+0.1'), 0], three)
    expect(step.looks.map((x) => x?.css?.background)).toEqual(['#00ff00', '#00ff00', '#ff0000'])
    // (the least of them and the one in the middle are both 0.8: its cells have the color of the lower end)
    const low = '<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FFFFFF00"/><color rgb="FF00FF00"/></colorScale></cfRule>'
    const lower = await ruled([0.8, f('0.7+0.1'), 0.8, 1], low)
    expect(lower.looks.map((x) => x?.css?.background)).toEqual(['#ff0000', '#ff0000', '#ff0000', '#00ff00'])
    const bars = await ruled(EIGHT, '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>')
    expect(new Set(bars.looks.map((x) => x?.bar?.to))).toEqual(new Set([0.9]))
  })

  test('whole numbers of 16 digits that differ are two', async () => {
    const ids = [1234567890123456, 1234567890123457, 1234567890123458]
    const lit = await ruled(ids, icons(['type="num" val="0"', 'type="num" val="1"', 'type="num" val="1234567890123457"']))
    expect(lit.looks.map((x) => x?.icon?.level)).toEqual([2, 3, 3])
    const top = await ruled(ids, plain('type="top10" rank="1"'))
    expect(top.looks.map((x) => !!x)).toEqual([false, false, true])
    // (their 15 digits are rounded apart: they were no duplicates, and are none)
    const once = await ruled([1234567890123454, 1234567890123455], plain('type="duplicateValues"'))
    expect(once.looks.map((x) => !!x)).toEqual([false, false])
  })

  test('so are those above 2^53, as card numbers that begin with 9', async () => {
    const cards = [9876543210987652, 9876543210987654, 9876543210987656]
    const lit = await ruled(cards, icons(['type="num" val="0"', 'type="num" val="1"', 'type="num" val="9876543210987654"']))
    expect(lit.looks.map((x) => x?.icon?.level)).toEqual([2, 3, 3])
    const top = await ruled(cards, plain('type="top10" rank="1"'))
    expect(top.looks.map((x) => !!x)).toEqual([false, false, true])
    // (rounded apart at their 15th digit)
    const twice = await ruled(cards.slice(1), plain('type="duplicateValues"'))
    expect(twice.looks.map((x) => !!x)).toEqual([false, false])
  })
})

/** the numbers of column A beside a second column, with `criterion` on the first and `hidden` what the file hides (rows from 1) */
const LIST: CellSpec[][] = [[0.3, 1], [f('0.1+0.2'), 2], [f('0.7+0.1-0.5'), 2], [f('1-0.7'), 2], [0.31, 2], [0.29, 2]]
async function filtered(criterion: string, hidden: number[], list: CellSpec[][] = LIST): Promise<Opened> {
  let xml = rows([['Share', 'Kind'], ...list])
  for (const r of hidden) xml = xml.replace(`<row r="${r}"`, `<row r="${r}" hidden="1"`)
  const second = '<filterColumn colId="1"><filters><filter val="1"/></filters></filterColumn>'
  return openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: xml, tail: `<autoFilter ref="A1:B${list.length + 1}"><filterColumn colId="0">${criterion}</filterColumn>${second}</autoFilter>` }] }))
}
const hiddenRows = (res: any) => (res.layout.rowSizes as [number, number][]).filter(([, px]) => px === 0).map(([r]) => r + 1).sort((a, b) => a - b)
/** the filter of the second column cleared: the rows it alone hid are judged by the first */
const clear = async (o: Opened) => hiddenRows(await o.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 1, shown: null }]))
const custom = (op: string, val: string) => `<customFilters><customFilter operator="${op}" val="${val}"/></customFilters>`

describe('the filters of a file', () => {
  const SIGNS: [string, string][] = [['equal', '='], ['notEqual', '<>'], ['greaterThan', '>'], ['greaterThanOrEqual', '>='], ['lessThan', '<'], ['lessThanOrEqual', '<=']]
  test('a comparison shows the rows for which the formula is TRUE, also after undo, redo and in the saved file', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(LIST.map(([v]) => [v])) }] }))
    for (const [name, sign] of SIGNS) {
      await o.engine.call('xlsx.set', [0, LIST.map((_, i) => ({ r: i, c: 1, input: `=A${i + 1}${sign}0.3` }))])
      const says: string[] = []
      for (let i = 0; i < LIST.length; i++) says.push(await o.shown(0, i, 1))
      const want = says.flatMap((x, i) => (x === 'TRUE' ? [] : [i + 2]))
      // (the first row is the one the second column lets through: the file hides it where the comparison does)
      const a = await filtered(custom(name, '0.3'), [...(want[0] === 2 ? [2] : []), 3, 4, 5, 6, 7])
      expect([name, await clear(a)]).toEqual([name, want])
      await a.engine.call('xlsx.undo', [])
      expect(hiddenRows(await a.engine.call('xlsx.redo', []))).toEqual(want)
      // saved and opened again: the same rows, and the same answer once the second column is filtered and cleared
      const again = await openBook((await a.save()).blob)
      await again.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 1, shown: ['1'] }])
      expect([name, await clear(again)]).toEqual([name, want])
    }
  })

  test('a cell is equal by its number, also where it shows more decimals than the criterion has', async () => {
    const list: CellSpec[][] = LIST.map(([v, kind]) => [typeof v === 'object' && v && 'f' in v ? f(v.f, 1) : { s: 1, v: v as number }, kind])
    expect(await clear(await filtered(custom('equal', '0.3'), [3, 4, 5, 6, 7], list))).toEqual([6, 7])
    expect(await clear(await filtered(custom('notEqual', '0.3'), [2, 3, 4, 5, 6, 7], list))).toEqual([2, 3, 4, 5])
  })

  test('a top 10, and above average', async () => {
    // (the last of the first four is the typed 0.3)
    expect(await clear(await filtered('<top10 val="4" filterVal="0.3"/>', [3, 4, 5, 6, 7]))).toEqual([7])
    expect(await clear(await filtered('<top10 top="0" val="3" filterVal="0.3"/>', [3, 4, 5, 6, 7]))).toEqual([6])
    // (0.1+0.2 is the average, and not above it)
    expect(await clear(await filtered('<dynamicFilter type="aboveAverage" val="0.3"/>', [2, 3, 4, 5, 6, 7]))).toEqual([2, 3, 4, 5, 7])
    expect(await clear(await filtered('<dynamicFilter type="belowAverage" val="0.3"/>', [2, 3, 4, 5, 6, 7]))).toEqual([2, 3, 4, 5, 6])
  })

  test('a day begins at its midnight, and a month too, however that was computed', () => {
    const before = 46053.99999999999 // 1 February 2026 less the last binary digit
    expect(before).toBeLessThan(46054)
    const day = criterionTest(limits('dynamicFilter', { type: 'today', val: '46054', maxVal: '46055' })!, false)
    expect([before, 46054, 46054.5, 46055, 46053.5].map((n) => day('', n))).toEqual([true, true, true, false, false])
    const month = criterionTest({ months: [2] }, false)
    expect([before, 46054, 46053.5, NaN].map((n) => month('', n))).toEqual([true, true, false, false])
  })

  test('a cell that is no number is in no range', () => {
    for (const c of [{ min: 1 }, { max: 1 }, { min: 1, open: true }, {}]) expect(criterionTest(c, false)('ten', NaN)).toBe(false)
  })

  test('whole numbers of 16 digits that differ are two', async () => {
    const list = [[1234567890123456, 1], [1234567890123457, 2], [1234567890123458, 2]]
    expect(await clear(await filtered(custom('equal', '1234567890123457'), [2, 3, 4], list))).toEqual([2, 4])
    expect(await clear(await filtered(custom('greaterThan', '1234567890123456'), [2, 3, 4], list))).toEqual([2])
    expect(await clear(await filtered(custom('notEqual', '1234567890123457'), [3, 4], list))).toEqual([3])
    const cards = [[9876543210987652, 1], [9876543210987654, 2], [9876543210987656, 2]]
    expect(await clear(await filtered(custom('equal', '9876543210987654'), [2, 3, 4], cards))).toEqual([2, 4])
    expect(await clear(await filtered(custom('lessThan', '9876543210987654'), [3, 4], cards))).toEqual([3, 4])
  })

  test('the filter of a table decides in the same way which rows a group that opens leaves hidden', async () => {
    const table = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B5"><autoFilter ref="A1:B5"><filterColumn colId="0">${custom('greaterThanOrEqual', '0.8')}</filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="Share"/><tableColumn id="2" name="Kind"/></tableColumns></table>`
    let xml = rows([['Share', 'Kind'], [0.8, 1], [f('0.7+0.1'), 1], [0.7, 1], [f('0.9-0.1'), 1]])
    for (const r of [2, 3, 4, 5]) xml = xml.replace(`<row r="${r}"`, `<row r="${r}" outlineLevel="1" hidden="1"`)
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: xml, tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
        parts: { 'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>' },
        types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      }),
    )
    const res = (await o.engine.call('xlsx.outline', [0])) as { rows: { i: number; filtered?: boolean }[] }
    expect(res.rows.map((l) => [l.i + 1, !!l.filtered])).toEqual([[2, false], [3, false], [4, true], [5, false]])
  })

  test('the values of a column are listed as they show: 0.8 once, and its tick is for all that show it', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['Share'], ...EIGHT.map((v) => [v]), [0.7]]), tail: '<autoFilter ref="A1:A8"/>' }] }))
    await o.set(0, 'D1', '1')
    expect(((await o.engine.call('xlsx.filterValues', [0, 0])) as any).values).toEqual(['0.7', '0.8'])
    expect(hiddenRows(await o.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['0.8'] }]))).toEqual([8])
  })
})

describe('a list of values a cell may take', () => {
  test('takes a typed number that is equal to one of its cells', async () => {
    const o = await openBook(
      await book({
        styles: STYLES,
        sheets: [{ name: 'S', rows: rows([[f('0.7+0.1', 1), null, f('A1=0.8')], [f('0.1+0.2', 1)], [1234567890123456]]), tail: '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="B1:B9"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>' }],
      }),
    )
    await o.set(0, 'D1', '1')
    expect([await o.shown(0, 0, 0), await o.shown(0, 0, 2)]).toEqual(['0.80', 'TRUE'])
    const refused = async (input: string) => !!(await o.engine.call('xlsx.refused', [0, [{ r: 0, c: 1, input }], { validate: true }]))
    expect([await refused('0.8'), await refused('0.3'), await refused('0.81'), await refused('0.7999')]).toEqual([false, false, true, true])
    expect([await refused('1234567890123456'), await refused('1234567890123457')]).toEqual([false, true])
  })
})

test('Sort leaves the rows of values that are equal in their order, up and down, as SORT does', async () => {
  for (const desc of [false, true]) {
    const list = [[0.8, 'a'], [f('0.7+0.1'), 'b'], [0.9, 'c'], [f('0.9-0.1'), 'd'], [f('0.1*8'), 'e'], [0.1, 'f']] as CellSpec[][]
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(list) }] }))
    await o.set(0, 'D1', `=TEXTJOIN("",TRUE,INDEX(SORT(A1:B6,1,${desc ? -1 : 1}),0,2))`)
    const says = await o.shown(0, 0, 3)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 5, c1: 1 }, col: 0, desc }])
    const got: string[] = []
    for (let r = 0; r < 6; r++) got.push(await o.shown(0, r, 1))
    expect(got.join('')).toBe(desc ? 'cabdef' : 'fabdec')
    expect(got.join('')).toBe(says)
  }
})

test('numbers that count as equal', () => {
  expect([compareNumbers(0.7 + 0.1, 0.8), compareNumbers(0.1 + 0.2, 0.3), compareNumbers(0.79, 0.8), compareNumbers(1, 0.9999999999999999)]).toEqual([0, 0, -1, 0])
  expect([compareNumbers(1234567890123456, 1234567890123457), compareNumbers(9007199254740991, 9007199254740990)]).toEqual([-1, 1])
  expect([compareNumbers(9876543210987654, 9876543210987656), compareNumbers(-9876543210987654, -9876543210987656), compareNumbers(6.02e23, 0.1 * 6.02e24), compareNumbers(-6.02e23, -0.1 * 6.02e24)]).toEqual([-1, 1, 0, 0])
  const list = Float64Array.from([0.1, 0.3, 0.5, 0.5])
  expect([0.1 + 0.2, 0.3, 0.5, 0.4, 0, 1].map((x) => hasLike(list, x))).toEqual([true, false, false, false, false, false])
  expect(hasLike(new Float64Array(0), 1)).toBe(false)
})
