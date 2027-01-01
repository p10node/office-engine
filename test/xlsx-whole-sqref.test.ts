/** Rules whose cells are whole columns or rows without their corners (`B:B`, `3:3`), as some programs write them */
import { describe, expect, test } from 'bun:test'
import { shiftSqref } from '../src/core/xlsx/follow'
import type { BlockOut, UnlockedRows, XlsxClip } from '../src/core/xlsx/types'
import { parseSqref, sqrefOf } from '../src/core/xlsx/validation'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills>' +
  '<borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
const GRID = rows([['Item', 'Pieces', 'Size'], ['Pens', 4, 'S'], ['Paper', 12, 'M'], ['Ink', 3, 'L']])
const low = (sqref: string) => `<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula>1</formula><formula>10</formula></cfRule></conditionalFormatting>`
const sizes = (sqref: string) => `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="${sqref}"><formula1>"S,M,L"</formula1></dataValidation></dataValidations>`
const open = async (tail: string) => openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: GRID, tail }] }))

/** the cells of the first rows with the fill of the rule */
async function filled(o: Opened): Promise<string[]> {
  const b = (await o.engine.call('xlsx.block', [0, 0, 8, true])) as BlockOut
  return b.rows.flatMap((row) => (row.cf ?? []).flatMap(([c0, c1, look]) => (look.css?.background ? Array.from({ length: Math.min(c1, 5) - c0 + 1 }, (_, i) => String.fromCharCode(65 + c0 + i) + (row.r + 1)) : [])))
}
const rule = async (o: Opened, ref: string) => ((await o.engine.call('xlsx.cell', [0, at(ref).r, at(ref).c])) as { validation?: { type: string } } | null)?.validation?.type
const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x] as never)
const sqrefs = async (o: Opened) => [...(await (await o.save()).text('xl/worksheets/sheet1.xml')).matchAll(/sqref="([^"]*)"/g)].map((m) => m[1])

describe('rules on whole columns or rows written without their corners', () => {
  test('are read as Excel reads them', () => {
    expect(['B:B', '$B:$C', '3:3', '$3:5', 'A1:B2', 'A1', 'B2:B', 'B', '3', 'S!B:B'].map((x) => sqrefOf(parseSqref(x)))).toEqual(['B1:B1048576', 'B1:C1048576', 'A3:XFD3', 'A3:XFD5', 'A1:B2', 'A1', '', '', '', ''])
    expect(parseSqref('A5 b:c 7:8')).toEqual([{ r0: 4, c0: 0, r1: 4, c1: 0 }, { r0: 0, c0: 1, r1: 1048575, c1: 2 }, { r0: 6, c0: 0, r1: 7, c1: 16383 }])
    // no columns or rows of a sheet
    expect(parseSqref('XFE:XFE 0:0 1048577:1048577 C:B')).toEqual([])
    expect(shiftSqref('B:B 3:3', [{ axis: 'col', at: 0, delta: 1 }])).toBe('C1:C1048576 B3:XFD3')
    expect(shiftSqref('B:B', [{ axis: 'col', at: 1, delta: -1 }])).toBeNull()
  })

  test('a conditional format colors its cells', async () => {
    expect(await filled(await open(low('B:B')))).toEqual(['B2', 'B4'])
    expect(await filled(await open(low('4:4')))).toEqual(['B4'])
    expect(await filled(await open(low('A1 B:C')))).toEqual(['B2', 'B4'])
  })

  test('a list is offered in each cell of its column, and stops what is not in it', async () => {
    const o = await open(sizes('C:C'))
    expect(await Promise.all(['C2', 'C900', 'B2'].map((c) => rule(o, c)))).toEqual(['list', 'list', undefined])
    const type = (input: string) => o.engine.call('xlsx.set', [0, [{ r: 5, c: 2, input }], { validate: true }]).then(() => 'taken', () => 'refused')
    expect([await type('XL'), await type('M')]).toEqual(['refused', 'taken'])
  })

  test('they follow their cells, are saved so, and come back with undo', async () => {
    const o = await open(low('B:B') + sizes('C:C'))
    expect(await sqrefs(o)).toEqual(['B:B', 'C:C'])
    await op(o, { op: 'insertCols', at: 0, n: 1 })
    expect(await filled(o)).toEqual(['C2', 'C4'])
    expect([await rule(o, 'D2'), await rule(o, 'C2')]).toEqual(['list', undefined])
    expect(await sqrefs(o)).toEqual(['C1:C1048576', 'D1:D1048576'])
    await o.engine.call('xlsx.undo', [])
    expect(await filled(o)).toEqual(['B2', 'B4'])
    expect(await rule(o, 'C2')).toBe('list')
    // gone with their columns
    await op(o, { op: 'deleteCols', at: 1, n: 2 })
    expect(await sqrefs(o)).toEqual([])
  })

  test('cells cut from the column take their rule along', async () => {
    const o = await open(low('B:B') + sizes('C:C'))
    const range = { r0: 1, c0: 1, r1: 1, c1: 2 }
    const clip = (await o.engine.call('xlsx.copy', [0, range, true])) as XlsxClip
    await op(o, { op: 'paste', range: { r0: 1, c0: 4, r1: 1, c1: 5 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 1, c0: 1 }, moved: true, clears: true })
    expect(await filled(o)).toEqual(['E2', 'B4'])
    expect([await rule(o, 'F2'), await rule(o, 'C2'), await rule(o, 'C3')]).toEqual(['list', undefined, 'list'])
    expect((await sqrefs(o)).map((x) => x.split(' ').sort())).toEqual([['B1', 'B3:B1048576', 'E2'], ['C1', 'C3:C1048576', 'F2']])
  })

  test('a column that everyone may edit is not locked', async () => {
    const o = await open('<sheetProtection sheet="1"/><protectedRanges><protectedRange sqref="B:B" name="Pieces"/></protectedRanges>')
    expect((await o.engine.call('xlsx.unlocked', [0])) as UnlockedRows[]).toEqual([{ r0: 0, r1: 1048575, cols: [[1, 1]] }])
  })
})
