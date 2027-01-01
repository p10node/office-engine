/**
 * Which cells a rule reads (a conditional format, a validation). Its formulas are written for one cell, the top left
 * corner of the box around all its ranges (#1608), and what they read past an end of the sheet is at the other end
 * (#1716). What is expected here was measured in Excel.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { moveRefsInFormula, translateRule } from '../src/core/xlsx/formula'
import type { BlockOut, XlsxClip } from '../src/core/xlsx/types'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
const cf = (sqref: string, formula: string, kind = 'type="expression"') => `<conditionalFormatting sqref="${sqref}"><cfRule ${kind} dxfId="0" priority="1"><formula>${esc(formula)}</formula></cfRule></conditionalFormatting>`
const dv = (sqref: string, formula: string) => `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="${sqref}"><formula1>${esc(formula)}</formula1></dataValidation></dataValidations>`
const x14 = (body: string, uri: string) => `<extLst><ext xmlns:x14="${X14}" uri="${uri}">${body}</ext></extLst>`
const cf14 = (sqref: string, formula: string) =>
  x14(`<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000001}"><xm:f>${esc(formula)}</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>`, '{78C0D931-6437-407d-A8EE-F0AAD7539E65}')
const dv14 = (sqref: string, formula: string) =>
  x14(`<x14:dataValidations count="1" xmlns:xm="${XM}"><x14:dataValidation type="list" showErrorMessage="1"><x14:formula1><xm:f>${esc(formula)}</xm:f></x14:formula1><xm:sqref>${sqref}</xm:sqref></x14:dataValidation></x14:dataValidations>`, '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}')

const make = (grid: (CellSpec | null)[][], tail: string, names?: string) => book({ styles: STYLES, names, sheets: [{ name: 'S', rows: rows(grid), tail }, { name: 'T', rows: rows([[7], [8], [9]]) }] })
const open = async (...a: Parameters<typeof make>) => openBook(await make(...a))
/** the cells a rule colours, row by row */
const pink = async (o: Opened, sheet = 0, n = 20) => {
  const b = (await o.engine.call('xlsx.block', [sheet, 0, n, true])) as BlockOut
  return b.rows.flatMap((r) => (r.cf ?? []).flatMap(([a, z, look]) => (look.css?.background ? Array.from({ length: Math.min(z, 25) - a + 1 }, (_, i) => String.fromCharCode(65 + a + i) + (r.r + 1)) : []))).join(' ')
}
const op = (o: Opened, x: unknown, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, x])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [] as never)
const plain = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')
/** the rules of a sheet as saved */
const rulesIn = (xml: string) => [
  ...[...xml.matchAll(/<conditionalFormatting sqref="([^"]*)".*?<formula>(.*?)<\/formula>/g)].map((m) => `${m[1]}: ${plain(m[2])}`),
  ...[...xml.matchAll(/<dataValidation [^>]*sqref="([^"]*)"[^>]*><formula1>(.*?)<\/formula1>/g)].map((m) => `${m[1]}: ${plain(m[2])}`),
  ...[...xml.matchAll(/<xm:f>([^<]*)<.*?<xm:sqref>([^<]*)</g)].map((m) => `${m[2]}: ${plain(m[1])}`),
]
const saved = async (o: Opened, sheet = 1) => rulesIn(await (await o.save()).text(`xl/worksheets/sheet${sheet}.xml`))
const again = async (o: Opened) => openBook((await o.save()).blob)
/** what a cell with a list takes */
const list = async (o: Opened, ref: string) => ((await o.engine.call('xlsx.listValues', [0, at(ref).r, at(ref).c])) as { values: string[] }).values.join()

/** a cell holds its row: 1, 2, 3… */
const numbered = (n: number, cols: number) => Array.from({ length: n }, (_, r) => Array.from({ length: cols }, () => r + 1))

/** Ctrl+X, Ctrl+V as the view does them */
const cut = async (o: Opened, from: string, to: string, sheet = 0) => {
  const [a, b] = from.split(':').map(at)
  const clip = (await o.engine.call('xlsx.copy', [0, { r0: a.r, c0: a.c, r1: b.r, c1: b.c }, true])) as XlsxClip
  const p = at(to)
  await op(o, { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r + b.r - a.r, c1: p.c + b.c - a.c }, cells: clip.cells, from: { sheet: clip.sheet, r0: a.r, c0: a.c }, moved: true, clears: true }, sheet)
}

describe('the cell the formulas of a rule are written for (#1608)', () => {
  test('is the corner of the box around its ranges, also where none of them is on it, in any order', async () => {
    // (B3 is on neither of them: each cell is compared with 5)
    for (const sqref of ['D3:D9 B6:B12', 'B6:B12 D3:D9']) expect(await pink(await open(numbered(12, 5), cf(sqref, 'B3>5')))).toBe('B6 D6 B7 D7 B8 D8 B9 D9 B10 B11 B12')
    // three of them: A2 is the corner
    expect(await pink(await open(numbered(9, 5), cf('E2:E3 A8 C5', 'A2=5')))).toBe('C5')
    // two that share a corner of the sheet's first row, one below the other
    expect(await pink(await open(numbered(9, 3), cf('B6:B7 A1', 'A1<7')))).toBe('A1 B6')
  })

  test('in every kind of rule that has a formula, those of the extension list too', async () => {
    const grid = numbered(9, 4)
    expect(await pink(await open(grid, cf14('C2:C3 A8:A9', 'A2>2')))).toBe('C3 A8 A9')
    // greater than the cell to the right
    grid[7][1] = 1
    expect(await pink(await open(grid, cf('C2:C3 A8:A9', 'B2', 'type="cellIs" operator="greaterThan"')))).toBe('A8')
  })

  test('whole columns, and whole rows', async () => {
    const o = await open(numbered(6, 6), cf('D1:D1048576 A3:F3', 'A1=3'))
    expect(await pink(o)).toBe('A3 B3 C3 D3 E3 F3')
  })

  test('the list of a validation is that of the cell too', async () => {
    // (written for B2, which has none: the value is four columns to the right)
    const grid = Array.from({ length: 9 }, (_, r) => ['', '', '', '', '', `f${r + 1}`, '', `h${r + 1}`])
    for (const tail of [dv('D2:D3 B6:B7', 'F2'), dv('B6:B7 D2:D3', 'F2'), dv14('B6:B7 D2:D3', 'F2')]) {
      const o = await open(grid, tail)
      expect(await Promise.all(['D2', 'D3', 'B6', 'B7'].map((ref) => list(o, ref)))).toEqual(['h2', 'h3', 'f6', 'f7'])
    }
  })

  /** greater than 5, on two ranges, written for B3 */
  const two = cf('D3:D9 B6:B12', 'B3>5')
  /** what it colours once `f` has made an edit, the rules as saved, and that the saved file and Undo say the same */
  const edited = async (tail: string, edit: (o: Opened) => Promise<unknown>) => {
    const o = await open(numbered(12, 5), tail)
    const before = await pink(o)
    await edit(o)
    const now = await pink(o)
    expect(await pink(await again(o))).toBe(now)
    const rules = await saved(o)
    await undo(o)
    expect(await pink(o)).toBe(before)
    return [now, ...rules]
  }

  test('rows and columns inserted or deleted', async () => {
    expect(await edited(two, (o) => op(o, { op: 'insertRows', at: 0, n: 2 }))).toEqual(['B8 D8 B9 D9 B10 D10 B11 D11 B12 B13 B14', 'D5:D11 B8:B14: B5>5'])
    // the row of the corner goes, then the column of it: written for another corner, which reads as this one did
    expect(await edited(two, (o) => op(o, { op: 'deleteRows', at: 2, n: 1 }))).toEqual(['B5 D5 B6 D6 B7 D7 B8 D8 B9 B10 B11', 'D3:D8 B5:B11: B3>5'])
    expect(await edited(two, (o) => op(o, { op: 'deleteCols', at: 1, n: 1 }))).toEqual(['C6 C7 C8 C9', 'C3:C9: C3>5'])
    expect(await edited(two, (o) => op(o, { op: 'deleteCols', at: 3, n: 1 }))).toEqual(['B6 B7 B8 B9 B10 B11 B12', 'B6:B12: B6>5'])
    // the first row of one of them goes, the other one's stays
    expect(await edited(cf('A3:A4 C1:C3', '$E1=2'), (o) => op(o, { op: 'deleteRows', at: 0, n: 1 }))).toEqual(['C1', 'A2:A3 C1:C2: $E1=2'])
  })

  test('cells of one of them cut and pasted: one rule still, for the corner of what it is on then', async () => {
    expect(await edited(two, (o) => cut(o, 'B6:B12', 'F1'))).toEqual(['F1 F2 F3 F4 F5 D6 F6 D7 F7 D8 D9', 'F1:F7 D3:D9: D1>5'])
    // to another sheet: two rules, each for its own
    const o = await open(numbered(12, 5), two)
    await cut(o, 'B6:B12', 'F1', 1)
    expect([await pink(o), ...(await saved(o))]).toEqual(['D6 D7 D8 D9', 'D3:D9: D3>5'])
    expect([await pink(o, 1), ...(await saved(o, 2))]).toEqual(['F1 F2 F3 F4 F5 F6 F7', 'F1:F7: F1>5'])
  })

  test('a list given to some of its cells: the others keep theirs', async () => {
    const grid = Array.from({ length: 9 }, (_, r) => ['', '', '', '', '', `f${r + 1}`, '', `h${r + 1}`])
    const o = await open(grid, dv('B6:B7 D2:D3', 'F2'))
    const lists = () => Promise.all(['D2', 'D3', 'B6', 'B7'].map((ref) => list(o, ref)))
    await op(o, { op: 'validate', range: { r0: 1, c0: 3, r1: 2, c1: 3 }, rule: { values: ['x'] } })
    expect(await lists()).toEqual(['x', 'x', 'f6', 'f7'])
    expect(await saved(o)).toContain('B6:B7: F6')
    await undo(o)
    expect(await lists()).toEqual(['h2', 'h3', 'f6', 'f7'])
    // and through rows and columns, a cut and a sort
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect(await saved(o)).toEqual(['B5:B6 D2: F2'])
    await op(o, { op: 'deleteCols', at: 1, n: 1 })
    expect(await saved(o)).toEqual(['C2: G2'])
    await undo(o)
    await undo(o)
    await cut(o, 'D2:D3', 'D8')
    expect(await Promise.all(['D8', 'D9', 'B6', 'B7'].map((ref) => list(o, ref)))).toEqual(['h2', 'h3', 'f6', 'f7'])
    // (each reads itself: one rule after the cut too, for another corner)
    const self = await open(grid, dv('B6:B7 D3:D4', 'B3'))
    await cut(self, 'B6:B7', 'F1')
    expect(await saved(self)).toEqual(['F1:F2 D3:D4: D1'])
  })

  test('a sort of the cells of one of them', async () => {
    const grid: CellSpec[][] = [['d', 4], ['z', 99], ['b', 2], ['a', 1]]
    const o = await open(grid, cf('A1 D4', '$B1>3'))
    expect(await pink(o)).toBe('A1')
    await op(o, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 1 }, col: 0, desc: false })
    // (d is in A3; D4 is none of the cells sorted, and reads row 4 as before, where z is now)
    expect([await pink(o), ...(await saved(o))]).toEqual(['A3 D4', 'A3 D4: $B3>3'])
  })
})

describe('what a rule reads past an end of the sheet (#1716)', () => {
  /** a rule that compares with the cell above, on a range that starts in row 1 */
  const above = cf('A1:A6', 'A1>A1048576')
  const NUMBERS = [[3], [5], [4], [6], [6], [7]]

  test('is at the other end: the cell above, from row 1', async () => {
    const o = await open(NUMBERS, above)
    expect(await pink(o)).toBe('A1 A2 A4 A6')
    // what is typed recolours the cell and the one that reads it, the last row's too
    await o.set(0, 'A3', '9')
    expect(await pink(o)).toBe('A1 A2 A3 A6')
    await o.set(0, 'A1048576', '8')
    expect(await pink(o)).toBe('A2 A3 A6')
  })

  test('to the left of column A, and a rule of the extension list', async () => {
    const grid = [[1, 2, 2, 5]]
    expect(await pink(await open(grid, cf('A1:D1', 'A1=XFD1')))).toBe('C1')
    expect(await pink(await open(NUMBERS, cf14('A1:A6', 'A1>A1048576')))).toBe('A1 A2 A4 A6')
  })

  test('below the last row: the cell after it', async () => {
    const o = await open([[1], [2]], cf('B1048575:B1048576', 'AND(B1048576=4,A1048574=4)'))
    await o.set(0, 'B1', '4')
    await o.set(0, 'A1048575', '4')
    const b = (await o.engine.call('xlsx.block', [0, 1048574, 1048576, true])) as BlockOut
    // (B1048576 reads B1, and beside it A1048575)
    expect(b.rows.filter((r) => r.cf?.length).map((r) => r.r + 1)).toEqual([1048576])
  })

  test('in the value of a comparison; a `$` part stays; of another sheet too', async () => {
    expect(await pink(await open(NUMBERS, cf('A1:A6', 'A1048576', 'type="cellIs" operator="greaterThan"')))).toBe('A1 A2 A4 A6')
    // (A$1048576 is the last row for all of them, which is empty)
    expect(await pink(await open(NUMBERS, cf('A1:A6', 'A1>A$1048576')))).toBe('A1 A2 A3 A4 A5 A6')
    // T has 7, 8, 9: each is one more than the row above
    expect(await pink(await open([[1], [2], [3], [4]], cf('A1:A4', 'T!A1048576=8')))).toBe('A3')
  })

  test('the list of a validation', async () => {
    const o = await open([['a'], ['b'], ['c']], dv('B1:B3', 'A1048576'))
    expect(await Promise.all(['B2', 'B3'].map((ref) => list(o, ref)))).toEqual(['a', 'b'])
  })

  const after = async (tail: string, ...edits: ((o: Opened) => Promise<unknown>)[]) => {
    const o = await open(NUMBERS, tail)
    for (const edit of edits) await edit(o)
    const rules = await saved(o)
    expect(await pink(await again(o))).toBe(await pink(o))
    return rules
  }
  const rowsIn = (at: number, n = 1) => (o: Opened) => op(o, { op: 'insertRows', at, n })
  const rowsOut = (at: number, n = 1) => (o: Opened) => op(o, { op: 'deleteRows', at, n })

  test('stays the cell above through rows inserted and deleted', async () => {
    // row 1 is A3 then, which has a cell above
    expect(await after(above, rowsIn(0, 2))).toEqual(['A3:A8: A3>A2'])
    expect(await after(above, rowsIn(3))).toEqual(['A1:A7: A1>A1048576'])
    expect(await after(above, rowsIn(9))).toEqual(['A1:A6: A1>A1048576'])
    // (two above: what row 3 reads is on the other side of the row put in, row 4 has both below it)
    expect(await after(cf('A1:A6', 'A1>A1048575'), rowsIn(2))).toEqual(['A1:A7: A1>A1048575'])
    expect(await after(above, rowsOut(0))).toEqual(['A1:A5: A1>A1048576'])
    expect(await after(above, rowsOut(2, 2))).toEqual(['A1:A4: A1>A1048576'])
    // (A2 loses the cell below, and says what is above; A1 has that round the end, which would be another row for A2)
    expect(await after(cf('A1:A2', 'AND(A1>A1048576,A2=1)'), rowsOut(2))).toEqual(['A1:A2: AND(A1>A1048576,#REF!=1)'])
    // the rows of the sheet it reads
    expect(await after(cf('A1:A6', 'T!A1=8'), (o) => op(o, { op: 'deleteRows', at: 0, n: 1 }, 1))).toEqual(['A1:A6: T!A1048576=8'])
    // there and back again
    expect(await after(above, rowsIn(0, 2), rowsOut(0, 2))).toEqual(['A1:A6: A1>A1048576'])
    expect(await after(cf('A2:A6', 'A2>A1'), rowsOut(0))).toEqual(['A1:A5: A1>A1048576'])
    expect(await after(dv('A1:A6', 'A1048576'), rowsIn(0))).toEqual(['A2:A7: A1'])
    // (a rule on row 1 alone does mean the last row, which goes off the sheet)
    expect(await after(cf('A1', 'A1>A1048576'), rowsIn(0))).toEqual(['A2: A2>#REF!'])
    expect(await after(cf('A1:A2', 'A1>A1048576'), rowsIn(0))).toEqual(['A2:A3: A2>A1'])
    const cols = await open([[1, 2, 2]], cf('A1:C1', 'A1=XFD1'))
    await op(cols, { op: 'insertCols', at: 0, n: 1 })
    expect([await pink(cols), ...(await saved(cols))]).toEqual(['D1', 'B1:D1: B1=A1'])
  })

  // each formula goes on reading as it did: from a cell of the rule that does not read round the end, where there is one
  const cols = (kind: 'insert' | 'delete', at: number, n: number, sheet = 0) => (o: Opened) => op(o, { op: `${kind}Cols`, at, n }, sheet)
  for (const [what, rule, edit, right] of [
    ['whole rows have no column', ['E5:F6', '4:4>F5'], cols('insert', 6, 1), 'E5:G6: 4:4>F5'],
    ['what is on another sheet is not moved', ['B4:D8', 'C3>T!XFC5'], cols('insert', 2, 3), 'B4:G8: F3>T!XFC5'],
    ['a fixed column does not go round', ['B6:D7', 'C3>$XFD6'], cols('insert', 2, 1), 'B6:E7: D3>#REF!'],
    ['only what is past all the deleted rows tells', ['E2:E4', 'G:G>F1048576'], rowsOut(0), 'E1:E3: G:G>F1048575'],
    ['columns put in on another sheet do not move the rule', ['C4:E6', 'F7>D7'], cols('insert', 0, 1, 1), 'C4:E6: F7>D7'],
    ['nor do rows deleted there take cells from it', ['D6:D10', 'A6>T!5:5'], (o: Opened) => op(o, { op: 'deleteRows', at: 5, n: 3 }, 1), 'D6:D10: A6>T!5:5'],
    ['a cut of cells under one corner', ['E2:G3', 'H1>D5'], (o: Opened) => cut(o, 'A2:B3', 'E1'), 'G2 E3:G3: H1>D5'],
    ['a cut of columns that some cells read round the end', ['C4:E4', 'XFD4>E6'], (o: Opened) => cut(o, 'A3:F6', 'B7'), 'D8:F8: A8>E6'],
    ['a cut that takes them to other columns', ['B4:D6', 'B6>XFD$7'], (o: Opened) => cut(o, 'A4:D7', 'H6'), 'I6:K8: B6>G$9'],
  ] as [string, [string, string], (o: Opened) => Promise<unknown>, string][]) {
    test(`after an edit: ${what}`, async () => {
      const o = await open(numbered(9, 9), cf(...rule))
      await edit(o)
      expect(await saved(o)).toEqual([right])
    })
  }

  test('after a sort: written for the corner of ranges that begin at other ones', async () => {
    const o = await open([[1], [2], [3], [5], [4], [6]], cf('D5:F7 D4:F8', 'B6>C7'))
    await op(o, { op: 'sort', range: { r0: 0, c0: 0, r1: 5, c1: 8 }, col: 0, desc: false })
    expect(await saved(o)).toEqual(['D4:F8: B6>C7'])
  })

  test('two pieces that read as far above are one rule, also where only one of them goes round', async () => {
    const o = await open(numbered(12, 5), cf('D3:D9 B6:B12', 'B3>B1048574'))
    await cut(o, 'B1:B12', 'F8')
    expect(await saved(o)).toEqual(['D3:D9 F13:F19: D3>D1048574'])
  })

  test('a row past the last one of Excel is none that goes round', () => {
    expect(translateRule('A2000000', 1, 0)).toBe('A2000001')
    const cells = { r0: 0, c0: 0, r1: 3, c1: 0 }
    expect(moveRefsInFormula('A2000000', { from: 'S', to: 'T', ...cells, dr: 0, dc: 0 }, 'T', 'S', false, cells)).toBe('S!A2000000')
  })

  test('goes with the cells that are cut, and with a cell that a sort takes to row 1', async () => {
    const o = await open(NUMBERS, above)
    await cut(o, 'A1:A6', 'C1')
    expect([await pink(o), ...(await saved(o))]).toEqual(['C1 C2 C4 C6', 'C1:C6: C1>C1048576'])
    await undo(o)
    await cut(o, 'A1:A6', 'C11')
    expect([await pink(o), ...(await saved(o))]).toEqual(['C11 C12 C14 C16', 'C11:C16: C11>C10'])
    // a rule at the end of the sheet that reads the row below: the last one of it reads row 1
    const end = await open(NUMBERS, cf('B1048571:B1048576', 'A1048572=1'))
    for (let r = 1048571; r <= 1048576; r++) await end.set(0, `A${r}`, '1')
    await cut(end, 'A1048571:A1048576', 'C1048571')
    expect(await saved(end)).toEqual(['B1048571:B1048576: C1048572=1'])
    const s = await open([['c'], ['a']], cf('A2', 'A1<>""'))
    await op(s, { op: 'sort', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, col: 0, desc: false })
    expect([await pink(s), ...(await saved(s))]).toEqual(['', 'A1: A1048576<>""'])
  })

  test('a rule on a whole column of many rows is as fast as one that starts in row 2', async () => {
    const grid = Array.from({ length: 20_000 }, (_, i) => [i % 7])
    const time = async (tail: string) => {
      const o = await open(grid, tail)
      const t = performance.now()
      const b = (await o.engine.call('xlsx.block', [0, 0, 20_000, true])) as BlockOut
      return { ms: performance.now() - t, n: b.rows.filter((r) => r.cf).length }
    }
    const [whole, second] = [await time(cf('A1:A1048576', 'A1>A1048576')), await time(cf('A2:A1048576', 'A2>A1'))]
    expect([whole.n, second.n]).toEqual([17142, 17142])
    expect(whole.ms).toBeLessThan(second.ms * 4 + 500)
  })
})

describe('a row put in beside the first cell of a rule', () => {
  const grid = ['n', 1, 1, 2, 2, 3].map((v) => [v])
  const rowsIn = (at: number) => (o: Opened) => op(o, { op: 'insertRows', at, n: 1 })
  for (const [what, tail] of [['a conditional format', cf], ['one kept in the other form', cf14], ['a validation', dv], ['one of those kept so', dv14]] as const) {
    test(`leaves ${what} as it reads for all its cells`, async () => {
      const o = await open(grid, tail('A2:A6', 'A2<>A1'))
      await rowsIn(1)(o)
      expect(await saved(o)).toEqual(['A3:A7: A3<>A2'])
      await undo(o)
      expect(await saved(o)).toEqual(['A2:A6: A2<>A1'])
      await o.engine.call('xlsx.redo', [] as never)
      expect(await saved(o)).toEqual(['A3:A7: A3<>A2'])
      const next = await open(grid, tail('A2:A6', 'A2<>A3'))
      await rowsIn(2)(next)
      expect(await saved(next)).toEqual(['A2:A7: A2<>A3'])
    })
  }

  test('the same cells are colored as before', async () => {
    const o = await open(grid, cf('A2:A6', 'A2<>A1'))
    expect(await pink(o)).toBe('A2 A4 A6')
    await rowsIn(1)(o)
    expect(await pink(o)).toBe('A3 A5 A7')
    expect(await pink(await again(o))).toBe('A3 A5 A7')
  })

  test('in a room too, and a copy that joins later holds the same', async () => {
    const { all, hub, join, same, close } = await room(await make(grid, cf('A2:A6', 'A2<>A1') + dv('C2:C6', 'C2>=C1')), 'Ann', 'Bob')
    await Promise.all([all[0].client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 }), all[1].client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 2 })])
    expect(await same()).toEqual(['A3:A9: A3<>A2', 'C3:C9: C3>=C2'])
    await join('Eve')
    expect(await same()).toEqual(['A3:A9: A3<>A2', 'C3:C9: C3>=C2'])
    await all[1].client.call('xlsx.undo')
    await all[0].client.call('xlsx.undo')
    expect(await same()).toEqual(['A2:A6: A2<>A1', 'C2:C6: C2>=C1'])
    expect(hub.rooms.get('rules')!.log.length).toBeGreaterThan(3)
    close()
  })
})

/** people in one room, all with `file`; `same`: the rules each of them saves, which are the same */
async function room(file: Blob, ...names: string[]) {
  const hub = new CollabHub()
  const all: { client: DocumentClient; collab: ReturnType<typeof startCollab> }[] = []
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    all.push({ client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 2), room: 'rules', user: { name } }) })
  }
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && new Set(all.map((x) => x.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const same = async () => {
    await settle()
    expect(new Set(await Promise.all(all.map((x) => x.client.direct('collab.digest')))).size).toBe(1)
    const found = await Promise.all(all.map(async (x) => saved(await openBook((await x.client.call('save')) as Blob))))
    expect(new Set(found.map((f) => f.join())).size).toBe(1)
    return found[0]
  }
  const cutBy = async (who: number, from: string, to: string) => {
    const [a, b] = from.split(':').map(at)
    const clip = await all[who].client.call('xlsx.copy', 0, { r0: a.r, c0: a.c, r1: b.r, c1: b.c }, true)
    const p = at(to)
    await all[who].client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r + b.r - a.r, c1: p.c + b.c - a.c }, cells: clip.cells, from: { sheet: clip.sheet, r0: a.r, c0: a.c }, moved: true, clears: true })
  }
  for (const name of names) await join(name)
  await settle()
  return { all, hub, join, same, cutBy, close: () => all.forEach((x) => x.collab.close()) }
}

test('in a shared room both copies save the same rules, and so does one that comes later', async () => {
  const { all, join, same, cutBy, close } = await room(await make(numbered(12, 5), cf('D3:D9 B6:B12', 'B3>5') + cf('A1:A6', 'A1>A1048576')), 'Ann', 'Bob')
  // (at one moment)
  await Promise.all([all[0].client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 2, n: 1 }), all[1].client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })])
  expect(await same()).toEqual(['D4:D9 B6:B12: B4>5', 'A2:A6: A2>A1'])
  await join('Eve')
  expect(await same()).toEqual(['D4:D9 B6:B12: B4>5', 'A2:A6: A2>A1'])
  await all[2].client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 0, n: 2 })
  expect(await same()).toEqual(['D2:D7 B4:B10: B2>5', 'A1:A4: A1>A1048576'])
  await cutBy(0, 'A1:A4', 'E1')
  expect(await same()).toEqual(['D2:D7 B4:B10: B2>5', 'E1:E4: E1>E1048576'])
  await all[0].client.call('xlsx.undo')
  expect(await same()).toEqual(['D2:D7 B4:B10: B2>5', 'A1:A4: A1>A1048576'])
  close()
})

test('a cut taken back after somebody else gave a list to other cells: the lists are as they were', async () => {
  const { all, same, cutBy, close } = await room(await make(numbered(9, 8), dv('D2:D3 B6:B7', 'F2')), 'Ann', 'Bob')
  await cutBy(0, 'D2:D3', 'D8')
  expect((await same()).sort()).toEqual(['B6:B7: F6', 'D8:D9: H2'])
  await all[1].client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 0, c0: 10, r1: 0, c1: 10 }, rule: { values: ['x'] } })
  await same()
  await all[0].client.call('xlsx.undo')
  expect((await same()).sort()).toEqual(['B6:B7 D2:D3: F2', 'K1: "x"'])
  close()
})

test('and one that reads round the end of the sheet from its corner', async () => {
  const { all, same, cutBy, close } = await room(await make(numbered(9, 8), dv('D2:D3 B6:B7', 'A1048575')), 'Ann', 'Bob')
  await cutBy(0, 'D2:D3', 'D8')
  expect((await same()).sort()).toEqual(['B6:B7: A3', 'D8:D9: C1048575'])
  await all[1].client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 0, c0: 10, r1: 0, c1: 10 }, rule: { values: ['x'] } })
  await same()
  await all[0].client.call('xlsx.undo')
  expect((await same()).sort()).toEqual(['B6:B7 D2:D3: A1048575', 'K1: "x"'])
  close()
})

test('a copy that joins from a snapshot, the file saved at some point, goes on as the others do', async () => {
  const file = await make(numbered(12, 5), cf('D3:D9 B6:B12', 'B3>5') + cf('A1:A6', 'A1>A1048576') + dv('E8:E9 C2:C3', 'A2'))
  const { all, hub, same, cutBy, close } = await room(file, 'Ann', 'Bob')
  await cutBy(0, 'B6:B12', 'F1')
  await all[1].client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 0, n: 2 })
  await same()
  const server = await DocumentClient.open(file, { worker: false })
  await server.call('xlsx.load', 0)
  const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('rules')!.log })))
  const from = await server.call('save')
  expect(hub.snapshot('rules', snap)).toBe(true)
  const client = await DocumentClient.open(from, { worker: false })
  await client.call('xlsx.load', 0)
  all.push({ client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 2), room: 'rules', user: { name: 'Eve' }, base: snap.seq }) })
  expect(await same()).toEqual(['F1:F5 D1:D7: D1>5', 'A1:A4: A1>A1048576', 'E6:E7 C1: A1'])
  await all[2].client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
  await cutBy(1, 'A2:A5', 'H1')
  expect(await same()).toEqual(['F2:F6 D2:D8: D2>5', 'H1:H4: H1>A1', 'E7:E8 C2: A2'])
  close()
})
