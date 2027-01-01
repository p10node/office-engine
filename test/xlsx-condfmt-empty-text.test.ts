/** Conditional formats and empty texts (#1292): a cell whose formula gives "" holds a text, a cell that holds nothing does not. */
import { describe, expect, test } from 'bun:test'
import type { BlockOut } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>` +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
const f = (...texts: string[]) => texts.map((t) => `<formula>${esc(t)}</formula>`).join('')
const rule = (type: string, attrs = '', body = '') => `<cfRule type="${type}" priority="1" dxfId="0" ${attrs}>${body}</cfRule>`
const is = (operator: string, ...values: string[]) => rule('cellIs', `operator="${operator}"`, f(...values))

/** a formula that gives `v` */
const gives = (v: string): CellSpec => ({ f: `"${v}"`, v })
/** column A holds `values`, under `r`; the shared text 0 is empty (`{ s: 0, v: 'SST' }` is that one) */
async function open(values: (CellSpec | null)[], r: string, more: (CellSpec | null)[] = []): Promise<Opened> {
  const grid = values.map((v, i) => [v, more[i] ?? null])
  const xml = rows(grid).replace(/ t="inlineStr"><is><t>SST<\/t><\/is>/g, ' t="s"><v>0</v>')
  const SST = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings'
  return openBook(
    await book({
      styles: STYLES,
      sheets: [{ name: 'S', rows: xml, tail: `<conditionalFormatting sqref="A1:A${values.length}">${r}</conditionalFormatting>` }],
      parts: { 'xl/sharedStrings.xml': `<sst xmlns="${NS}" count="1" uniqueCount="1"><si><t/></si></sst>` },
      types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
      rels: `<Relationship Id="rIdT" Type="${SST}" Target="sharedStrings.xml"/>`,
    }),
  )
}
/** the rows (from 1) whose cell in column A has the fill of the rule */
async function hit(o: Opened, n = 40): Promise<number[]> {
  const b = (await o.engine.call('xlsx.block', [0, 0, n, true])) as BlockOut
  return b.rows.filter((r) => (r.cf ?? []).some(([c0, c1, look]) => c0 <= 0 && c1 >= 0 && look.css?.background)).map((r) => r.r + 1)
}
const hits = async (values: (CellSpec | null)[], r: string) => hit(await open(values, r))

describe('a formula that gives an empty text', () => {
  // 1: 2, 2: "" of a formula, 3: nothing, 4: 30, 5: a text, 6: "" as a shared text, 7: "" in the cell
  const values = [2, gives(''), null, 30, 'abc', { s: 0, v: 'SST' }, '']

  test('is above every number, and a cell that holds nothing is 0', async () => {
    expect(await hits(values, is('lessThan', '10'))).toEqual([1, 3])
    expect(await hits(values, is('lessThanOrEqual', '10'))).toEqual([1, 3])
    expect(await hits(values, is('equal', '0'))).toEqual([3])
    expect(await hits(values, is('notEqual', '0'))).toEqual([1, 2, 4, 5, 6, 7])
    expect(await hits(values, is('greaterThan', '10'))).toEqual([2, 4, 5, 6, 7])
    expect(await hits(values, is('greaterThanOrEqual', '10'))).toEqual([2, 4, 5, 6, 7])
    expect(await hits(values, is('between', '0', '5'))).toEqual([1, 3])
    expect(await hits(values, is('notBetween', '0', '5'))).toEqual([2, 4, 5, 6, 7])
  })

  test('is equal to an empty text, as a cell that holds nothing is', async () => {
    expect(await hits(values, is('equal', '""'))).toEqual([2, 3, 6, 7])
    expect(await hits(values, is('notEqual', '""'))).toEqual([1, 4, 5])
    expect(await hits(values, is('equal', '$Z$1'))).toEqual([2, 3, 6, 7])
  })

  test('counts for duplicate and unique values, and a cell that holds nothing is coloured by neither', async () => {
    expect(await hits(values, rule('duplicateValues'))).toEqual([2, 6, 7])
    expect(await hits(values, rule('uniqueValues'))).toEqual([1, 4, 5])
    // (it is counted, as in Excel: the text is there twice then)
    expect(await hits([gives(''), null, 4], rule('uniqueValues'))).toEqual([3])
    expect(await hits([gives(''), null, 4], rule('duplicateValues'))).toEqual([1])
  })

  test('is a blank for the rules about blanks, and no number for those that rank', async () => {
    expect(await hits(values, rule('containsBlanks', '', f('LEN(TRIM(A1))=0')))).toEqual([2, 3, 6, 7])
    expect(await hits(values, rule('notContainsBlanks', '', f('LEN(TRIM(A1))>0')))).toEqual([1, 4, 5])
    expect(await hits(values, rule('top10', 'rank="1" bottom="1"'))).toEqual([1])
    expect(await hits(values, rule('aboveAverage', 'aboveAverage="0"'))).toEqual([1])
  })

  test('follows the formula: a value typed, taken away, undone, a cell cleared', async () => {
    const o = await open([5, null].map((_, i) => ({ f: `IF(B${i + 1}="","",B${i + 1})`, v: i ? '' : 5 })), is('lessThan', '10'), [5, null])
    expect(await hit(o)).toEqual([1])
    await o.set(0, 'B2', '3')
    expect(await hit(o)).toEqual([1, 2])
    await o.set(0, 'B1', '')
    expect(await hit(o)).toEqual([2])
    await o.engine.call('xlsx.undo', [])
    expect(await hit(o)).toEqual([1, 2])
    // (the formula is gone: the cell holds nothing now, which is 0)
    await o.set(0, 'B1', '')
    await o.set(0, 'A1', '')
    expect(await hit(o)).toEqual([1, 2])
  })
})

test('a rule of a comparison is what the same comparison is as a formula, for all kinds of cells', async () => {
  let seed = 1292
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const signs = { lessThan: '<', lessThanOrEqual: '<=', equal: '=', notEqual: '<>', greaterThanOrEqual: '>=', greaterThan: '>' }
  let empty = 0
  for (let round = 0; round < 60; round++) {
    const values = Array.from({ length: 12 }, (): CellSpec | null => {
      const v = [null, gives(''), '', { s: 0, v: 'SST' }, 0, -3, 7, 'abc', gives('x'), ' ', true, { f: '3+4', v: 7 }][rnd(12)]
      if (v !== null && v !== 0 && (v === '' || JSON.stringify(v).includes('"v":""') || JSON.stringify(v).includes('SST'))) empty++
      return v
    })
    const operand = ['0', '7', '""', '"abc"', 'TRUE', '$Z$9', '$A$1', '-2'][rnd(8)]
    const [name, sign] = Object.entries(signs)[rnd(6)]
    const [asRule, asFormula] = [await hits(values, is(name, operand)), await hits(values, rule('expression', '', f(`A1${sign}${operand}`)))]
    expect({ round, name, operand, hit: asRule }).toEqual({ round, name, operand, hit: asFormula })
  }
  expect(empty).toBeGreaterThan(100)
})
