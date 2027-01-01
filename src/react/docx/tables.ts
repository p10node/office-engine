import { headerRows } from '../../core/docx/structure'
import { isHidden } from '../../core/docx/table-look'
import type { Block, Paragraph, Table, TableCell, TableRow } from '../../core/docx/types'

export interface GridCell {
  ri: number
  ci: number
  g: number
  cell: TableCell
}

/** Grid positions of every cell (row spans occupy following rows). */
export function gridOf(t: Table): { cells: GridCell[]; nCols: number; at: (ri: number, g: number) => GridCell | undefined } {
  const occ: boolean[][] = []
  const cells: GridCell[] = []
  t.rows.forEach((row, ri) => {
    let g = row.before ?? 0
    row.cells.forEach((cell, ci) => {
      while (occ[ri]?.[g]) g++
      for (let r = ri; r < ri + Math.max(1, cell.rowSpan); r++) for (let k = g; k < g + Math.max(1, cell.colSpan); k++) (occ[r] ??= [])[k] = true
      cells.push({ ri, ci, g, cell })
      g += Math.max(1, cell.colSpan)
    })
  })
  const nCols = Math.max(t.cols.length, ...cells.map((c) => c.g + c.cell.colSpan))
  const at = (ri: number, g: number) => cells.find((c) => ri >= c.ri && ri < c.ri + c.cell.rowSpan && g >= c.g && g < c.g + c.cell.colSpan)
  return { cells, nCols, at }
}

/** columns side by side: the first, and how many */
export type Gap = [g: number, n: number]

/** the columns of `[from, to)` that none of `over` covers */
function openColumns(from: number, to: number, over: GridCell[]): Gap[] {
  const out: Gap[] = []
  for (let g = from; g < to; ) {
    const c = over.find((x) => x.g <= g && g < x.g + x.cell.colSpan)
    if (c) g = c.g + c.cell.colSpan
    else {
      const last = out[out.length - 1]
      if (last && last[0] + last[1] === g) last[1]++
      else out.push([g, 1])
      g++
    }
  }
  return out
}

/** the cells of rows before `ri` that go on in it */
const overRow = (cells: GridCell[], ri: number) => cells.filter((c) => c.ri < ri && c.ri + c.cell.rowSpan > ri)

/** for each row, the empty places before its first cell (`before`, less what merged cells from above cover) */
export function gapsOf(t: Table): Gap[][] {
  const most = t.rows.reduce((n, r) => Math.max(n, r.before ?? 0), 0)
  if (!most) return t.rows.map(() => [])
  // (one pass: per column, the row after the last that a merged cell covers. A table of thousands of rows is drawn with this)
  const until = new Array<number>(most).fill(0)
  return t.rows.map(({ before = 0, cells }, ri) => {
    const gaps: Gap[] = []
    for (let g = 0; g < before; g++) {
      if (until[g] > ri) continue
      const last = gaps[gaps.length - 1]
      if (last && last[0] + last[1] === g) last[1]++
      else gaps.push([g, 1])
    }
    let g = before
    for (const c of cells) {
      while (until[g] > ri) g++
      if (g >= most) break
      if (c.rowSpan > 1) for (let k = g; k < Math.min(most, g + c.colSpan); k++) until[k] = ri + c.rowSpan
      g += Math.max(1, c.colSpan)
    }
    return gaps
  })
}

export type NewPara = (template: TableCell) => Paragraph

/** the names of the rows of `t`, and of its first `n` columns: see `named` */
export const rowIds = (t: { rows: { id?: number }[] }): number[] => t.rows.map((r, i) => r.id ?? -1 - i)
export const colIds = (t: { cols: number[]; ids?: number[] }, n = t.cols.length): number[] => Array.from({ length: n }, (_, g) => t.ids?.[g] ?? -1 - g)

/**
 * `t` with a name for each row and column, as a command that puts some in or takes some out starts from. Two people who
 * change a table at once mean the same row by it, wherever it stands by then (see `mergeTable`). While none was put in or
 * taken out, their places name them, the same on every copy; a new one has the id of a paragraph made for it.
 */
export function named(t: Table): Table {
  if (t.ids && t.rows.every((r) => r.id !== undefined)) return t
  const ids = rowIds(t)
  return { ...t, ids: colIds(t, gridOf(t).nCols), rows: t.rows.map((r, i) => (r.id === undefined ? { ...r, id: ids[i] } : r)) }
}

/** the name of a row or column made of the cells `made` (none: under merged cells alone) */
const newId = (made: TableCell[], tpl: TableCell, mk: NewPara) => (made[0]?.blocks[0] as Paragraph | undefined ?? mk(tpl)).pid

function blankCell(tpl: TableCell, mk: NewPara, colSpan = 1): TableCell {
  return { ...tpl, blocks: [mk(tpl)], colSpan, rowSpan: 1, made: true, tc: undefined }
}

export function scaleCols(cols: number[], total: number): number[] {
  const sum = cols.reduce((a, b) => a + b, 0) || 1
  return cols.map((w) => +((w * total) / sum).toFixed(2))
}

/**
 * A row that was shown stays so: one the file hides is, for a merged cell that begins in it (see `isHidden`), and it is no
 * longer hidden once that cell is split, or taken out, with text still in it. `rows`: those of `t`, changed.
 */
export function keepShown(t: Table, rows: TableRow[]) {
  rows.forEach((r, i) => {
    if (isHidden(r) && !isHidden(t.rows[i])) r.hidden = false
  })
}

/**
 * Where a row put in at row `ri` goes. Below it, that is after the hidden rows a merged cell goes on in: the cell is seen
 * to end above them, and would take the new row in.
 */
export function newRowAt(t: Table, ri: number, below: boolean): number {
  if (!below) return ri
  let to = ri + 1
  if (!t.rows[to] || !isHidden(t.rows[to])) return to
  const { cells } = gridOf(t)
  while (t.rows[to] && isHidden(t.rows[to]) && cells.some((c) => c.ri < to && c.ri + c.cell.rowSpan > to)) to++
  return to
}

export function insertRow(t: Table, ri: number, below: boolean, mk: NewPara): Table {
  t = named(t)
  const { cells, nCols, at } = gridOf(t)
  const target = newRowAt(t, ri, below)
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  const newCells: TableCell[] = []
  /** the columns the new row leaves out before its first cell */
  let before = 0
  /** holes the row at its side has further on: filled, for the new cells after them to stay in their columns */
  let holes: Gap[] = []
  for (let g = 0; g < nCols; ) {
    const above = at(ri, g)
    if (!above) {
      const last = holes[holes.length - 1]
      if (last && last[0] + last[1] === g) last[1]++
      else holes.push([g, 1])
      g++
      continue
    }
    if (!newCells.length && holes.length) before = g
    const spansInto = above.ri < target && above.ri + above.cell.rowSpan > target
    if (spansInto) {
      const r = rows[above.ri]
      r.cells[above.ci] = { ...r.cells[above.ci], rowSpan: r.cells[above.ci].rowSpan + 1 }
    } else {
      if (newCells.length) for (const [, n] of holes) newCells.push(blankCell(above.cell, mk, n))
      holes = []
      // (a column put in, or deleted, as a tracked change is so in the new row too)
      const { tc } = above.cell
      const all = tc && cells.every((c) => c.g + c.cell.colSpan <= g || c.g >= g + above.cell.colSpan || c.cell.tc?.k === tc.k)
      newCells.push({ ...blankCell(above.cell, mk, above.cell.colSpan), ...(all ? { tc } : {}) })
    }
    g += above.cell.colSpan
  }
  const tplRow = t.rows[ri]
  // (a new row is not the deleted one it stands beside)
  const row: TableRow = { ...tplRow, ...(tplRow.before !== undefined ? { before } : {}), cells: newCells, id: newId(newCells, cells[0].cell, mk), tc: undefined, made: true }
  // (nor a hidden one: one that is shown for its merged cell, see `isHidden`)
  if (row.hidden) row.hidden = false
  // (nor a header row, put in below them all: it is the first one of what they are the header of)
  if (row.header && target >= headerRows(t.rows)) row.header = false
  rows.splice(target, 0, row)
  return { ...t, rows }
}

/**
 * A cell like `tpl` was put at column `g` of `row`: among the columns the row leaves out, it starts there now, and the
 * empty cells returned take what is left between it and the cells of the row (`over`: the merged cells from above).
 */
function fillBefore(row: TableRow, g: number, tpl: TableCell, over: GridCell[], mk: NewPara): TableCell[] {
  const { before = 0 } = row
  if (g >= before) return []
  row.before = g
  return openColumns(g + tpl.colSpan, before, over).map(([, n]) => blankCell(tpl, mk, n))
}

export function deleteRow(t: Table, ri: number, mk: NewPara): Table | null {
  if (t.rows.length <= 1) return null
  t = named(t)
  const { cells } = gridOf(t)
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  // (no further than the table's last row: a span an older editor, or a collaborator's, left may pass it)
  const spanOf = (c: GridCell) => Math.min(c.cell.rowSpan, t.rows.length - c.ri)
  for (const c of cells) {
    if (c.ri < ri && c.ri + spanOf(c) > ri) rows[c.ri].cells[c.ci] = { ...rows[c.ri].cells[c.ci], rowSpan: spanOf(c) - 1 }
  }
  // a merged cell that starts in the row goes on in the next one that is shown (alone there when one row of it is left),
  // with an empty cell in each hidden row before that: else those rows lose their column. Where none of the others is
  // shown the cell was in this row alone, for who sees the page: it goes with it
  const starts = cells.filter((c) => c.ri === ri && spanOf(c) > 1).sort((a, b) => b.g - a.g)
  const own: GridCell[][] = rows.map(() => [])
  if (starts.length) for (const c of cells) own[c.ri].push(c)
  for (const c of starts) {
    const end = ri + spanOf(c)
    for (let next = ri + 1; next < end; next++) {
      const seen = !isHidden(t.rows[next])
      const cell = seen ? { ...c.cell, rowSpan: end - next } : blankCell(c.cell, mk, c.cell.colSpan)
      const before = own[next].filter((x) => x.g < c.g).length
      const over = rows[next].before ? cells.filter((x) => x.ri < ri && x.ri + x.cell.rowSpan > next) : []
      rows[next].cells.splice(before, 0, cell, ...fillBefore(rows[next], c.g, cell, over, mk))
      if (seen) break
    }
  }
  keepShown(t, rows)
  rows.splice(ri, 1)
  return { ...t, rows }
}

export function insertCol(t: Table, g0: number, right: boolean, mk: NewPara): Table {
  t = named(t)
  const { cells, nCols, at } = gridOf(t)
  const made: TableCell[] = []
  const g = right ? g0 + 1 : g0
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  const total = t.cols.reduce((a, b) => a + b, 0)
  t.rows.forEach(({ before: left = 0 }, ri) => {
    // (among the columns the row leaves out: one more of them)
    if (g0 < left) rows[ri].before = left + 1
    const rowCells = cells.filter((c) => c.ri === ri)
    const crossing = cells.find((c) => c.ri <= ri && ri < c.ri + c.cell.rowSpan && c.g < g && c.g + c.cell.colSpan > g)
    if (crossing) {
      if (crossing.ri === ri) rows[ri].cells[crossing.ci] = { ...rows[ri].cells[crossing.ci], colSpan: crossing.cell.colSpan + 1 }
      return
    }
    if (g0 < left) return
    const before = rowCells.filter((c) => c.g < g).length
    // (a row that merged cells from above cover whole has none of its own: made from the one beside the new column, or
    // the column would have a hole in that row)
    const tpl = (rowCells[Math.max(0, before - 1)] ?? at(ri, g - 1) ?? at(ri, g))?.cell
    if (!tpl) return
    made.push(blankCell(tpl, mk))
    rows[ri].cells.splice(before, 0, made[made.length - 1])
  })
  const cols = [...(t.cols.length ? t.cols : new Array(nCols).fill(total / Math.max(1, nCols)))]
  cols.splice(g, 0, cols[Math.min(g0, cols.length - 1)] ?? 72)
  const ids = [...t.ids!]
  ids.splice(g, 0, newId(made, cells[0].cell, mk)!)
  return { ...t, rows, cols: total ? scaleCols(cols, total) : cols, ids }
}

export function deleteCol(t: Table, g: number): Table | null {
  t = named(t)
  const { cells, nCols } = gridOf(t)
  if (nCols <= 1) return null
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  const remove = new Set<string>()
  for (const c of cells) {
    if (g < c.g || g >= c.g + c.cell.colSpan) continue
    if (c.cell.colSpan > 1) rows[c.ri].cells[c.ci] = { ...rows[c.ri].cells[c.ci], colSpan: c.cell.colSpan - 1 }
    else remove.add(`${c.ri}:${c.ci}`)
  }
  rows.forEach((r, ri) => {
    r.cells = r.cells.filter((_, ci) => !remove.has(`${ri}:${ci}`))
    if (r.before && g < r.before) r.before--
  })
  // a row left without cells of its own goes: the merged cells over it cover that much less, else they would reach into
  // the rows after it, or past the last one
  rows.forEach((r, ri) => {
    r.cells = r.cells.map((c) => {
      const rowSpan = rows.slice(ri, ri + c.rowSpan).filter((x) => x.cells.length).length
      return rowSpan === c.rowSpan ? c : { ...c, rowSpan }
    })
  })
  keepShown(t, rows)
  const left = rows.filter((r) => r.cells.length)
  // (short rows: no cell stood in another column)
  if (!left.length) return null
  const total = t.cols.reduce((a, b) => a + b, 0)
  const cols = [...t.cols]
  cols.splice(g, 1)
  return { ...t, rows: left, cols: total && cols.length ? scaleCols(cols, total) : cols, ids: t.ids!.filter((_, k) => k !== g) }
}

/** whether two top-level blocks are the same one: a paragraph by its id, a table by its id or its body item, a section break by the paragraph of the file that has it */
export function sameBlock(a: Block, b: Block): boolean {
  if (a.t === 'p') return b.t === 'p' && a.pid !== undefined && a.pid === b.pid
  if (a.t === 'tbl') return b.t === 'tbl' && ((a.tid !== undefined && a.tid === b.tid) || (a.item !== undefined && a.item === b.item))
  return b.t === 'sect' && a.from !== undefined && a.from === b.from
}

/**
 * `next`, to take the place of `body[bi, bi + count)`, without the blocks the body already holds elsewhere: a table, or a
 * paragraph none of whose parts is in that range. An undo, a redo or a collaborator's table edit brings back blocks it
 * saw taken away; when another edit kept them meanwhile (a collaborator's table put between them), they would be there
 * twice: two tables in the editor and one in the file. Nor one block of `next` two times: of a paragraph a page break cut
 * in two when the step saw it, and that is whole by now, it holds the whole one for each part.
 */
export function notElsewhere(body: Block[], bi: number, count: number, next: Block[]): Block[] {
  const range = body.slice(bi, bi + count)
  const outside = [...body.slice(0, bi), ...body.slice(bi + count)]
  return next.filter((b, i) => next.indexOf(b) === i && (!outside.some((x) => sameBlock(x, b)) || (b.t === 'p' && range.some((x) => sameBlock(x, b)))))
}

/** New table model (rows × cols) with simple single borders. */
export function newTable(rowsN: number, colsN: number, width: number, mk: () => Paragraph): Table {
  const border = '0.5pt solid #000000'
  const w = +(width / colsN).toFixed(2)
  return {
    t: 'tbl',
    cols: new Array(colsN).fill(w),
    rows: Array.from({ length: rowsN }, () => ({
      cells: Array.from({ length: colsN }, () => ({ blocks: [mk()], colSpan: 1, rowSpan: 1, borders: { t: border, r: border, b: border, l: border }, pad: [0, 5.4, 0, 5.4] as [number, number, number, number] })),
    })),
  }
}

/** a cell of a table to build: what it holds and how many grid cells it covers */
export interface CellSeed {
  blocks: Block[]
  colSpan: number
  rowSpan: number
  /** the cell's own background */
  fill?: string
}

/**
 * The widths (pt) of `n` columns that take `width` together, from those a pasted table gives its own: a column without
 * one gets an equal share of what the others leave (or, when they leave too little, as much as they have on average).
 */
export function shareWidth(n: number, width: number, said: { pt?: number; part?: number }[] = []): number[] {
  const given = Array.from({ length: n }, (_, i) => said[i]?.pt ?? (said[i]?.part ?? 0) * width)
  const none = given.filter((w) => !w).length
  if (none === n) return new Array(n).fill(+(width / n).toFixed(2))
  const sum = given.reduce((a, b) => a + b, 0)
  const rest = none && width - sum >= none * LEAST ? (width - sum) / none : sum / Math.max(1, n - none)
  const all = given.map((w) => w || rest)
  const total = all.reduce((a, b) => a + b, 0)
  // (no column too narrow for a letter, the others giving what it lacks)
  const least = Math.min(LEAST, width / n)
  const wide = all.map((w) => Math.max(least, (w * width) / total))
  const over = wide.reduce((a, b) => a + b, 0) - width
  const room = wide.reduce((a, w) => a + w - least, 0)
  return wide.map((w) => +(w - (over > 0 && room > 0 ? (over * (w - least)) / room : 0)).toFixed(2))
}

/** pt a column of a pasted table has at least, where there is room */
const LEAST = 18

/** every cell of `rows` (as HTML has them) with the column it starts in */
export function placedCells<C extends { colSpan: number; rowSpan: number }>(rows: C[][], each: (cell: C, column: number) => void) {
  const taken: boolean[][] = []
  rows.forEach((row, r) => {
    let g = 0
    for (const c of row) {
      while (taken[r]?.[g]) g++
      for (let y = r; y < Math.min(rows.length, r + c.rowSpan); y++) for (let x = g; x < g + c.colSpan; x++) (taken[y] ??= [])[x] = true
      each(c, g)
      g += c.colSpan
    }
  })
}

/** how many columns `rows` are: a row with fewer cells than another can reach further, beside a cell from above (a column span alone does not) */
export function columnsIn(rows: { colSpan: number; rowSpan: number }[][]): number {
  let n = Math.max(1, ...rows.map((row) => row.reduce((sum, c) => sum + c.colSpan, 0)))
  placedCells(rows, (_, g) => (n = Math.max(n, g + 1)))
  return n
}

/**
 * A table from rows of cells as HTML has them (a cell with a row span is left out of the rows it covers; short rows are
 * filled up with empty cells), `width` pt wide, with the grid of a table the toolbar inserts; `said`: what its columns say of their widths.
 */
export function tableFromRows(seeds: CellSeed[][], width: number, mk: () => Paragraph, said?: { pt?: number; part?: number }[]): Table {
  const border = '0.5pt solid #000000'
  const occ: boolean[][] = []
  const rows: Table['rows'] = []
  const nCols = columnsIn(seeds)
  const cell = (c: CellSeed): TableCell => ({ blocks: c.blocks.length ? c.blocks : [mk()], colSpan: c.colSpan, rowSpan: c.rowSpan, borders: { t: border, r: border, b: border, l: border }, pad: [0, 5.4, 0, 5.4], ...(c.fill ? { shd: c.fill, set: { shd: true } } : {}) })
  seeds.forEach((row, ri) => {
    const cells: TableCell[] = []
    let g = 0
    const place = (c: CellSeed) => {
      while (occ[ri]?.[g]) g++
      // a column span that would pass the last column is cut
      const colSpan = Math.max(1, Math.min(c.colSpan, nCols - g))
      const rowSpan = Math.max(1, Math.min(c.rowSpan, seeds.length - ri))
      for (let r = ri; r < ri + rowSpan; r++) for (let k = g; k < g + colSpan; k++) (occ[r] ??= [])[k] = true
      cells.push(cell({ ...c, colSpan, rowSpan }))
      g += colSpan
    }
    for (const c of row) place(c)
    // what the row lacks of the grid
    for (;;) {
      while (occ[ri]?.[g]) g++
      if (g >= nCols) break
      place({ blocks: [], colSpan: 1, rowSpan: 1 })
    }
    rows.push({ cells })
  })
  return { t: 'tbl', cols: shareWidth(nCols, width, said), rows }
}

/** the most columns a table of Word has */
const MOST_COLUMNS = 63

/**
 * `t` with the cells of `seeds` (rows of cells as HTML has them) in place of what its cells hold, the first in the cell
 * at column `g0` of row `r0`. Rows it has too few of are added at its end, columns at its right, its width kept. All that
 * lands in a merged cell is in that one, in reading order; what lands where a row has no cell, in the one beside it.
 * Hidden rows are passed over: nothing goes into them, and they do not count.
 * `put` gives what a cell holds from now on (nothing lands in it: an empty list); `at` is the last cell of the block.
 * Null: more columns than a table can have.
 */
export function fillCells(t: Table, r0: number, g0: number, seeds: CellSeed[][], mk: NewPara, put: (cell: TableCell, blocks: Block[]) => Block[]): { t: Table; at: [ri: number, ci: number] } | null {
  // where each cell of the block is in it
  const taken: boolean[][] = []
  const block: { r: number; g: number; blocks: Block[] }[] = []
  let wide = 0
  seeds.forEach((row, r) => {
    let g = 0
    for (const c of row) {
      while (taken[r]?.[g]) g++
      // (the other places of a merged cell of the block are emptied)
      for (let y = r; y < Math.min(seeds.length, r + c.rowSpan); y++)
        for (let x = g; x < g + c.colSpan; x++) {
          ;(taken[y] ??= [])[x] = true
          block.push({ r: y, g: x, blocks: y === r && x === g ? c.blocks : [] })
        }
      g += c.colSpan
    }
    wide = Math.max(wide, taken[r]?.length ?? 0)
  })
  if (!wide || g0 + wide > MOST_COLUMNS) return null
  let next = t
  for (let n = gridOf(next).nCols; n < g0 + wide; n++) next = insertCol(next, n - 1, true, mk)
  /** the rows of the table that those of the block go into */
  const into = () => next.rows.flatMap((row, ri) => (ri >= r0 && !isHidden(row) ? [ri] : []))
  let to = into()
  if (!to.length) return null
  if (to.length < seeds.length) {
    const low = to[to.length - 1]
    const at = newRowAt(next, low, true)
    next = insertRow(next, low, true, mk)
    const made = next.rows[at]
    const more = Array.from({ length: seeds.length - to.length - 1 }, () => {
      const cells = made.cells.map((c) => ({ ...c, blocks: [mk(c)] }))
      return { ...made, cells, id: newId(cells, next.rows[low].cells[0], mk) }
    })
    next.rows.splice(at + 1, 0, ...more)
    to = into()
  }
  // the cell at each place of the table
  const { cells } = gridOf(next)
  const over: GridCell[][] = []
  for (const c of cells) for (let r = Math.max(r0, c.ri); r < Math.min(to[seeds.length - 1] + 1, c.ri + c.cell.rowSpan); r++) for (let g = c.g; g < c.g + c.cell.colSpan; g++) (over[r] ??= [])[g] = c
  const get = new Map<GridCell, Block[]>()
  let end: GridCell | undefined
  for (const { r, g, blocks } of block.sort((a, b) => a.r - b.r || a.g - b.g)) {
    const row = over[to[r]] ?? []
    let c = row[g0 + g]
    if (!c) {
      if (!blocks.length) continue
      // (columns the row leaves out)
      for (let k = g0 + g - 1; k >= 0 && !c; k--) c = row[k]
      c ??= row.find((x) => x)!
      if (!c) continue
    }
    const held = get.get(c)
    if (!held) get.set(c, [...blocks])
    else for (const b of blocks) held.push(b)
    end = c
  }
  if (!end) return null
  const rows = [...next.rows]
  for (const [c, blocks] of get) {
    if (rows[c.ri] === next.rows[c.ri]) rows[c.ri] = { ...rows[c.ri], cells: [...rows[c.ri].cells] }
    rows[c.ri].cells[c.ci] = { ...c.cell, blocks: put(c.cell, blocks) }
  }
  return { t: { ...next, rows }, at: [end.ri, end.ci] }
}

// ---------------------------------------------------------------- cell ranges (merge, borders, shading)

/** a rectangle of grid positions, inclusive */
export interface CellRect {
  r0: number
  g0: number
  r1: number
  g1: number
}

/** The rectangle spanned by two cells, grown until no merged cell sticks out of it. */
export function rectOf(t: Table, a: [number, number], b: [number, number]): CellRect | null {
  const { cells } = gridOf(t)
  const ca = cells.find((c) => c.ri === a[0] && c.ci === a[1])
  const cb = cells.find((c) => c.ri === b[0] && c.ci === b[1])
  if (!ca || !cb) return null
  const r: CellRect = {
    r0: Math.min(ca.ri, cb.ri),
    g0: Math.min(ca.g, cb.g),
    r1: Math.max(ca.ri + ca.cell.rowSpan, cb.ri + cb.cell.rowSpan) - 1,
    g1: Math.max(ca.g + ca.cell.colSpan, cb.g + cb.cell.colSpan) - 1,
  }
  for (let grown = true; grown; ) {
    grown = false
    for (const c of cells) {
      const cr1 = c.ri + c.cell.rowSpan - 1
      const cg1 = c.g + c.cell.colSpan - 1
      if (c.ri > r.r1 || cr1 < r.r0 || c.g > r.g1 || cg1 < r.g0) continue
      if (c.ri < r.r0 || cr1 > r.r1 || c.g < r.g0 || cg1 > r.g1) {
        r.r0 = Math.min(r.r0, c.ri)
        r.r1 = Math.max(r.r1, cr1)
        r.g0 = Math.min(r.g0, c.g)
        r.g1 = Math.max(r.g1, cg1)
        grown = true
      }
    }
  }
  return r
}

/**
 * cells whose top-left corner lies in the rectangle, in reading order. Not those of hidden rows: what is done to the cells
 * selected is done to what is seen selected; a look alone (`hidden`) goes to them too, for a range that is shown later
 * to look as one.
 */
export function cellsIn(t: Table, r: CellRect, hidden = false): GridCell[] {
  return gridOf(t).cells.filter((c) => c.ri >= r.r0 && c.ri <= r.r1 && c.g >= r.g0 && c.g <= r.g1 && (hidden || !isHidden(t.rows[c.ri])))
}

/** what a copy of `t` is written like, or of a part of it (see `Table.like`), and what shows it as that */
const asCopy = ({ item, like = item, look, align, indL, bidi, fl }: Table): Partial<Table> =>
  like === undefined ? {} : { like, look, ...(align ? { align } : {}), ...(indL !== undefined ? { indL } : {}), ...(bidi ? { bidi } : {}), ...(fl ? { fl } : {}) }

/** the cells of a rectangle as a table of their own (to be written out: its cells are those of `t`) */
export function tableOfCells(t: Table, r: CellRect): Table {
  const rows: TableRow[] = []
  for (let ri = r.r0; ri <= r.r1; ri++) {
    const { before, id: _, ...row } = t.rows[ri]
    // (one shown for a merged cell that is not among these is shown here too)
    const hidden = isHidden(t.rows[ri]) || (row.hidden === undefined ? undefined : false)
    rows.push({ ...row, hidden, ...(before === undefined ? {} : { before: Math.max(0, Math.min(before, r.g1 + 1) - r.g0) }), cells: [] })
  }
  for (const c of cellsIn(t, r)) rows[c.ri - r.r0].cells.push(c.cell)
  return { t: 'tbl', ...asCopy(t), cols: t.cols.slice(r.g0, r.g1 + 1), rows }
}

/**
 * The rows of a table made of some columns of another, without those that had no cell there: Word opens no file with one.
 * (Put over cells, such a row takes its place still: see `fillCells`.)
 */
export const rowsWithCells = (rows: TableRow[]): TableRow[] => rows.filter((row, i) => row.cells.length || rows.slice(0, i).some((above, k) => above.cells.some((c) => k + c.rowSpan > i)))

/**
 * Rows `from` to `to` of `t` as a table of their own, as Word copies them: a merged cell covers those of its rows that are
 * among them, and one that begins above them is an empty cell there.
 */
export function tableOfRows(t: Table, from: number, to: number, mk: NewPara): Table {
  const { cells, nCols } = gridOf(t)
  const out = tableOfCells(t, { r0: from, g0: 0, r1: to, g1: nCols - 1 })
  const [first] = out.rows
  const own = cells.filter((c) => c.ri === from)
  // (from the right: the places of those before stay as they are)
  for (const c of overRow(cells, from).sort((a, b) => b.g - a.g)) {
    const cell = { ...c.cell, blocks: [mk(c.cell)], rowSpan: c.ri + c.cell.rowSpan - from }
    first.cells.splice(own.filter((x) => x.g < c.g).length, 0, cell, ...fillBefore(first, c.g, cell, [], mk))
  }
  out.rows.forEach((row, ri) => (row.cells = row.cells.map((c) => (c.rowSpan > out.rows.length - ri ? { ...c, rowSpan: out.rows.length - ri } : c))))
  return out
}

export const blankPara = (p: Block) => p.t === 'p' && !p.runs.some((x) => x.t !== 'text' || x.text.length > 0)

/**
 * Merges every cell of the rectangle into its top-left one (contents kept, in reading order). Null: nothing to merge.
 * The cells of hidden rows in it go too, as a merged cell covers all rows, and what they hold with them: it was not on the
 * page, and would be.
 */
export function mergeCells(t: Table, r: CellRect): Table | null {
  const inside = cellsIn(t, r)
  if (inside.length < 2) return null
  const first = inside[0]
  if (first.ri !== r.r0 || first.g !== r.g0) return null
  const filled = inside.filter((c) => !c.cell.blocks.every(blankPara))
  const blocks = filled.length ? filled.flatMap((c) => c.cell.blocks) : first.cell.blocks
  const drop = new Set(cellsIn(t, r, true).slice(1).map((c) => `${c.ri}:${c.ci}`))
  const low = lastShown(t, r.r1)
  const rows = t.rows.map((row, ri) => ({
    ...row,
    cells: row.cells.flatMap((cell, ci) => {
      if (drop.has(`${ri}:${ci}`)) return []
      if (ri === first.ri && ci === first.ci) {
        const last = inside.find((c) => c.ri === r.r0 && c.g + c.cell.colSpan - 1 === r.g1)?.cell ?? cell
        const bottom = inside.find((c) => c.ri + c.cell.rowSpan - 1 >= low)?.cell ?? cell
        // (lines set here are written as the cell's own: those of the sides the merged cell now has)
        const own = cell.set?.borders ? { own: { ...cell.own, borders: { ...cell.own?.borders, r: last.own?.borders?.r, b: bottom.own?.borders?.b } } } : {}
        return [{ ...cell, blocks, colSpan: r.g1 - r.g0 + 1, rowSpan: r.r1 - r.r0 + 1, borders: { ...cell.borders, r: last.borders.r, b: bottom.borders.b }, ...own }]
      }
      return [cell]
    }),
  }))
  keepShown(t, rows)
  return { ...t, rows }
}

/** the last row that is shown of those up to row `ri` */
function lastShown(t: Table, ri: number): number {
  let r = Math.min(ri, t.rows.length - 1)
  while (r > 0 && isHidden(t.rows[r])) r--
  return r
}

/** Splits a merged cell back into single cells (the content stays in the top-left one). Null: the cell isn't merged. */
export function unmergeCell(t: Table, ri: number, ci: number, mk: NewPara): Table | null {
  const { cells } = gridOf(t)
  const gc = cells.find((c) => c.ri === ri && c.ci === ci)
  if (!gc || (gc.cell.colSpan <= 1 && gc.cell.rowSpan <= 1)) return null
  const { colSpan, rowSpan } = gc.cell
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  // the new cells look like the merged one (its properties as template, its changes marked to be written)
  const blank = (): TableCell => ({ ...gc.cell, blocks: [mk(gc.cell)], colSpan: 1, rowSpan: 1, made: true, tc: undefined })
  rows[ri].cells.splice(ci, 1, { ...gc.cell, colSpan: 1, rowSpan: 1 }, ...Array.from({ length: colSpan - 1 }, blank))
  for (let r = ri + 1; r < ri + rowSpan && r < rows.length; r++) {
    const at = cells.filter((c) => c.ri === r && c.g < gc.g).length
    rows[r].cells.splice(at, 0, ...Array.from({ length: colSpan }, blank), ...fillBefore(rows[r], gc.g, gc.cell, overRow(cells, r).filter((x) => x !== gc), mk))
  }
  keepShown(t, rows)
  return { ...t, rows }
}

export type BorderPreset = 'all' | 'outer' | 'inner' | 'none' | 'top' | 'bottom' | 'left' | 'right'

const SIDES = ['t', 'r', 'b', 'l'] as const
type Side = (typeof SIDES)[number]
const OPP: Record<Side, Side> = { t: 'b', b: 't', l: 'r', r: 'l' }

/**
 * Sets the borders of the cells in the rectangle. `css`: the line drawn ('0.5pt solid #000000').
 * Lines on the edge of the rectangle are also set on the neighbouring cells, so both sides agree. Rows with hidden ones
 * between them stand next to each other on the page: a line between them is one of both.
 */
export function setBorders(t: Table, r: CellRect, preset: BorderPreset, css: string): Table {
  const { cells } = gridOf(t)
  const rows = t.rows.map((row) => ({ ...row, cells: [...row.cells] }))
  const put = (gc: GridCell, side: Side, v: string) => {
    const c = rows[gc.ri].cells[gc.ci]
    rows[gc.ri].cells[gc.ci] = { ...c, borders: { ...c.borders, [side]: v }, own: { ...c.own, borders: { ...c.own?.borders, [side]: v } }, set: { ...c.set, borders: true } }
  }
  /** how many of the rows before row `ri` are shown */
  const seen = [0]
  for (const row of t.rows) seen.push(seen[seen.length - 1] + (isHidden(row) ? 0 : 1))
  const upTo = (ri: number) => seen[Math.min(ri, t.rows.length)]
  const shown = (c: GridCell) => !isHidden(t.rows[c.ri])
  /** whether nothing that is shown is between row `a`, the one after the upper of two cells, and row `b`, the lower one's first */
  const next = (a: number, b: number) => a === b || (a < b && upTo(a) === upTo(b))
  for (const gc of cellsIn(t, r, true)) {
    const after = gc.ri + gc.cell.rowSpan
    const edge: Record<Side, boolean> = {
      t: gc.ri === r.r0,
      b: after === r.r1 + 1 || (shown(gc) && next(after, r.r1 + 1)),
      l: gc.g === r.g0,
      r: gc.g + gc.cell.colSpan - 1 === r.g1,
    }
    for (const side of SIDES) {
      let v: string | undefined
      if (preset === 'all') v = css
      else if (preset === 'none') v = 'none'
      else if (preset === 'outer') v = edge[side] ? css : undefined
      else if (preset === 'inner') v = edge[side] ? undefined : css
      else v = side === preset[0] && edge[side] ? css : undefined
      if (v === undefined) continue
      put(gc, side, v)
      if (!edge[side]) continue
      // the cells across that edge
      for (const n of cells) {
        const nr1 = n.ri + n.cell.rowSpan - 1
        const ng1 = n.g + n.cell.colSpan - 1
        const rowsMeet = n.ri <= gc.ri + gc.cell.rowSpan - 1 && nr1 >= gc.ri
        const colsMeet = n.g <= gc.g + gc.cell.colSpan - 1 && ng1 >= gc.g
        const touches =
          (side === 't' && next(nr1 + 1, gc.ri) && colsMeet) ||
          (side === 'b' && next(after, n.ri) && colsMeet) ||
          (side === 'l' && ng1 === gc.g - 1 && rowsMeet) ||
          (side === 'r' && n.g === gc.g + gc.cell.colSpan && rowsMeet)
        if (touches) put(n, OPP[side], v)
      }
    }
  }
  return { ...t, rows }
}

/** Gives every cell of the rectangle the change `patch` (shading, vertical alignment), those of hidden rows in it too. */
export function patchCells(t: Table, r: CellRect, patch: (c: TableCell) => TableCell): Table {
  const hit = new Set(cellsIn(t, r, true).map((c) => `${c.ri}:${c.ci}`))
  return { ...t, rows: t.rows.map((row, ri) => ({ ...row, cells: row.cells.map((c, ci) => (hit.has(`${ri}:${ci}`) ? patch(c) : c)) })) }
}

/** Same total width, columns of the rectangle (or all) made equal. */
export function distributeCols(t: Table, r?: CellRect): Table {
  const { nCols } = gridOf(t)
  const cols = t.cols.length === nCols ? [...t.cols] : new Array(nCols).fill(t.cols.reduce((a, b) => a + b, 0) / Math.max(1, nCols))
  const g0 = r && r.g1 > r.g0 ? r.g0 : 0
  const g1 = r && r.g1 > r.g0 ? r.g1 : nCols - 1
  const sum = cols.slice(g0, g1 + 1).reduce((a, b) => a + b, 0)
  for (let g = g0; g <= g1; g++) cols[g] = +(sum / (g1 - g0 + 1)).toFixed(2)
  return { ...t, cols }
}
