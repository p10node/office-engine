/** The lines of a conditional format show on all their edges, also where the cell on the other side has a border */
import { describe, expect, test } from 'bun:test'
import { edgeBorder, lineOf } from '../src/core/xlsx/borders'
import type { CellCss } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'
import { drawing, type Drawing } from './xlsx-lines'

const SIDES = ['left', 'right', 'top', 'bottom'] as const
type Name = (typeof SIDES)[number]
const box = (style: string, rgb: string, sides: readonly Name[] = SIDES) => `<border>${SIDES.map((s) => (sides.includes(s) ? `<${s} style="${style}"><color rgb="FF${rgb}"/></${s}>` : `<${s}/>`)).join('')}</border>`
/** formats: 0 plain, 1 thin gray lines, 2 thick gray lines, 3 a blue line at the left; of a rule: 0 a red box, 1 red at the left and right, 2 a green box, 3 a dotted red box, 4 a fill */
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  `<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="4"><border/>${box('thin', 'BFBFBF')}${box('thick', 'BFBFBF')}${box('thin', '0000FF', ['left'])}</borders>` +
  `<cellXfs count="4">${[0, 1, 2, 3].map((b) => `<xf numFmtId="0" fontId="0" fillId="0" borderId="${b}"/>`).join('')}</cellXfs>` +
  `<dxfs count="5">${[box('thin', 'FF0000'), box('thin', 'FF0000', ['left', 'right']), box('thin', '00AA00'), box('dotted', 'FF0000'), '<fill><patternFill><bgColor rgb="FF9DC3E6"/></patternFill></fill>'].map((x) => `<dxf>${x}</dxf>`).join('')}</dxfs></styleSheet>`

const rule = (ref: string, dxf: number, f = 'TRUE', priority = dxf + 1) => `<conditionalFormatting sqref="${ref}"><cfRule type="expression" dxfId="${dxf}" priority="${priority}"><formula>${f}</formula></cfRule></conditionalFormatting>`
const grid = (s: number, n = 5): (CellSpec | null)[][] => Array.from({ length: n }, (_, r) => Array.from({ length: n }, (_, c) => ({ s, v: r * 10 + c })))

const draw = async (cells: (CellSpec | null)[][], tail: string, more: { head?: string; merges?: Parameters<typeof drawing>[1]['merges']; hiddenCols?: number[] } = {}) =>
  drawing(await openBook(await book({ sheets: [{ name: 'S', rows: rows(cells), head: more.head, tail: (more.merges ? '<mergeCells count="1"><mergeCell ref="C2:D3"/></mergeCells>' : '') + tail }], styles: STYLES })), { rows: 5, cols: 5, merges: more.merges, hiddenCols: more.hiddenCols })

/** the lines of the `<td>` in place (r, c), the color by its first letter */
const COLORS: Record<string, string> = { '#ff0000': 'red', '#bfbfbf': 'gray', '#00aa00': 'green', '#0000ff': 'blue' }
const cellOf = (d: Drawing, r: number, c: number) => SIDES.map((s) => COLORS[/#\w+/.exec(d.web.get(`row ${r} td ${c} border-${s}`) ?? '')?.[0].toLowerCase() ?? ''] ?? '-').join(' ')

/** the lines on the page of one color: how many, and that no other lies where one of them does */
function inked(d: Drawing, r: number, g: number, b: number) {
  const mine = d.pdf.filter((s) => s.as.includes(`"r":${r},"g":${g},"b":${b}`))
  const under = d.pdf.filter((s) => !mine.includes(s) && mine.some((m) => m.flat === s.flat && Math.abs(m.x - s.x) < 1 && Math.abs(m.y - s.y) < 1))
  return [mine.length, under.length]
}

describe('a line of a conditional format', () => {
  test('a box around a cell in a sheet of thin gray lines is closed, on the page and in print', async () => {
    const d = await draw(grid(1), rule('A1:E5', 0, 'A1=22'))
    expect(cellOf(d, 2, 2)).toBe('red red red red')
    // (the cells around it say the same of the edges they share with it, and keep their others)
    expect([cellOf(d, 2, 1), cellOf(d, 2, 3), cellOf(d, 1, 2), cellOf(d, 3, 2)]).toEqual(['gray red gray gray', 'red gray gray gray', 'gray gray gray red', 'gray gray red gray'])
    expect(inked(d, 255, 0, 0)).toEqual([4, 0])
  })

  test('lines at the left and right of a column, beside thick lines too', async () => {
    for (const s of [1, 2]) {
      const d = await draw(grid(s), rule('A1:E5', 1, 'A$1=2'))
      for (let r = 0; r < 5; r++) expect([cellOf(d, r, 1), cellOf(d, r, 2), cellOf(d, r, 3)].map((x) => x.split(' ').slice(0, 2).join(' '))).toEqual(['gray red', 'red red', 'red gray'])
      expect(inked(d, 255, 0, 0)).toEqual([10, 0])
    }
  })

  test('a dotted line is weaker than a solid one, a rule\'s is not', async () => {
    const d = await draw(grid(1), rule('A1:E5', 3, 'A1=22'))
    expect(cellOf(d, 2, 2)).toBe('red red red red')
    expect(inked(d, 255, 0, 0)).toEqual([4, 0])
  })

  test('past a hidden column, and around a merged cell', async () => {
    const hidden = await draw(grid(1), rule('A1:E5', 1, 'A$1=1'), { head: '<cols><col min="3" max="3" width="9" hidden="1" customWidth="1"/></cols>', hiddenCols: [2] })
    expect(inked(hidden, 255, 0, 0)).toEqual([10, 0])
    const merged = await draw(grid(1), rule('B1:B5', 1) + rule('E1:E5', 0), { merges: [{ r0: 1, c0: 2, r1: 2, c1: 3 }] })
    // (B2:B3 at its left, E2:E3 at its right)
    expect(cellOf(merged, 1, 2)).toBe('red red gray gray')
  })

  test('under the title rows repeated on every page, whichever of the two has the rule', async () => {
    const names = `<definedName name="_xlnm.Print_Titles" localSheetId="0">S!$1:$1</definedName>`
    for (const ref of ['A1:E1', 'A4:E4']) {
      const cells = grid(2)
      const file = await book({ sheets: [{ name: 'S', rows: rows(cells), tail: `${rule(ref, 0)}<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>` }], names, styles: STYLES })
      const d = await drawing(await openBook(file), { rows: 5, cols: 5 })
      const page2 = (s: Drawing['pdf'][number]) => s.flat && s.x >= 1e5
      const y = [...new Set(d.pdf.filter(page2).map((s) => Math.round(s.y)))].sort((a, b) => a - b)[1]
      // (the second line of page 2: under the title row, over row 4)
      const colors = d.pdf.filter((s) => page2(s) && Math.abs(s.y - y) < 2).map((s) => /"r":(\d+)/.exec(s.as)![1])
      expect(`${ref} ${colors.join(' ')}`).toBe(`${ref} 255 255 255 255 255`)
    }
  })

  test('two rules side by side: as two borders of cells, the right one\'s and the lower one\'s', async () => {
    const d = await draw(grid(1), rule('B2', 0) + rule('C2', 2) + rule('B3', 2))
    expect([cellOf(d, 1, 1), cellOf(d, 1, 2), cellOf(d, 2, 1)]).toEqual(['red green red green', 'green green green green', 'green green green green'])
    const other = await draw(grid(1), rule('B2', 2) + rule('C2', 0) + rule('B3', 0))
    expect(cellOf(other, 1, 1)).toBe('green red green red')
  })

  test('what says nothing of a side leaves the edge to the cells', async () => {
    const [plain, filled] = [await draw(grid(1), ''), await draw(grid(1), rule('A1:E5', 4))]
    expect(filled.web).toEqual(plain.web)
    // (no line above and below the column: the gray ones stay)
    const d = await draw(grid(1), rule('A1:E5', 1, 'A$1=2'))
    expect(cellOf(d, 2, 2)).toBe('red red gray gray')
    // a line the cell has itself on a side the rule does not name is no rule's
    const cells = grid(1)
    cells[2][2] = { s: 3, v: 22 }
    const own: CellCss = { borderLeft: '1px solid #0000ff', borderRight: '1px solid #ff0000', ruleSides: 8 }
    expect([lineOf(own, 'borderLeft')?.rule, lineOf(own, 'borderRight')?.rule]).toEqual([undefined, true])
    expect(cellOf(await draw(cells, rule('B3', 0)), 2, 1)).toBe('red red red red')
  })

  test('the rule of an edge, from both sides', () => {
    const css = (line: string, bits: { ruleSides?: number; weakSides?: number } = {}) => lineOf({ borderLeft: line, ...bits }, 'borderLeft')
    const [rule, thick, table] = [css('1px dotted #f00', { ruleSides: 4 }), css('3px double #000'), css('3px double #00f', { weakSides: 4 })]
    for (const other of [thick, table]) {
      expect(edgeBorder(rule, other)?.color).toBe('#f00')
      expect(edgeBorder(other, rule)?.color).toBe('#f00')
    }
    expect(edgeBorder(thick, table)?.color).toBe('#000')
    expect(edgeBorder(table, thick)?.color).toBe('#000')
    // one line for all the cells that have it, as before
    expect(css('1px dotted #f00', { ruleSides: 4 })).toBe(rule)
  })
})
