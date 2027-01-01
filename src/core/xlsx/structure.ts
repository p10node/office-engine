/**
 * Structural sheet edits on the in-memory SheetData: insert/delete rows & columns,
 * merges, sizes. Formulas (this sheet and others pointing at it) are shifted.
 */
import { shiftFormula, translateFormula, translator } from './formula'
import type { ColInfo, FrozenPanes, Merge, Range, RowAttrs } from './types'
import { shiftPanes } from './panes'
import type { Shift } from './follow'
import type { Measure } from './anchors'
import { type CellXtra, XtraMap } from './cellxtra'
import { colAt, MAX_COL, MAX_ROWS, MAX_TEXT_ROWS, RowAttrMap, T_EMPTY, type FilterCol, type SheetData, wrote } from './workbook'
import { shiftValidations, type DataValidation } from './validation'
import { joinCols } from './layout'
import { levelOf } from './outline'

export interface Snapshot {
  rows: (unknown[] | undefined)[]
  formulas: Map<number, string>
  arrays: Map<number, Merge>
  dynamic: Set<number>
  uncomputed: Set<number>
  xtra: Map<number, CellXtra>
  measure?: Measure
  shifts: Shift[]
  merges: Merge[]
  colInfo: ColInfo[]
  rowAttrs: Map<number, RowAttrs>
  autoRowH: Map<number, number>
  maxRow: number
  maxCol: number
  frozen: FrozenPanes
  validations: DataValidation[]
  filter?: Merge
  filterCols: Map<number, FilterCol>
}

/**
 * The state of a sheet, to go back to. The rows are the sheet's own, not copies (a sheet of 300 000 rows was copied
 * twice per inserted row, for Undo): they are marked as held, and what changes a row in place copies a held one
 * first (`ownRow`).
 */
export function snapshot(d: SheetData): Snapshot {
  const held = (d.held ??= new WeakSet())
  for (const row of d.rows) if (row) held.add(row)
  return {
    rows: d.rows.slice(),
    formulas: new Map(d.formulas),
    uncomputed: new Set(d.uncomputed),
    arrays: new Map(d.arrays),
    dynamic: new Set(d.dynamic),
    // (an entry is never changed in place)
    xtra: new XtraMap(d.xtra),
    measure: d.measure,
    shifts: d.shifts.slice(),
    merges: d.merges.map((m) => ({ ...m })),
    colInfo: d.colInfo.map((c) => ({ ...c })),
    rowAttrs: new Map([...d.rowAttrs].map(([k, v]) => [k, { ...v }])),
    autoRowH: new Map(d.autoRowH),
    maxRow: d.maxRow,
    maxCol: d.maxCol,
    frozen: { ...d.frozen },
    // (a validation is never changed in place: the list is)
    validations: d.validations,
    filter: d.filter && { ...d.filter },
    filterCols: new Map(d.filterCols),
  }
}

export function restore(d: SheetData, s: Snapshot) {
  wrote(d)
  // (the rows of the snapshot themselves: they are held, a change copies them)
  d.rows = s.rows.slice()
  d.formulas = new Map(s.formulas)
  d.uncomputed = new Set(s.uncomputed)
  d.arrays = new Map(s.arrays)
  d.dynamic = new Set(s.dynamic)
  d.xtra = new XtraMap(s.xtra)
  d.measure = s.measure
  d.shifts = s.shifts.slice()
  d.merges = s.merges.map((m) => ({ ...m }))
  d.colInfo = joinCols(s.colInfo.map((c) => ({ ...c })))
  d.rowAttrs = new RowAttrMap([...s.rowAttrs].map(([k, v]) => [k, { ...v }]))
  d.autoRowH = new Map(s.autoRowH)
  d.maxRow = s.maxRow
  d.maxCol = s.maxCol
  d.frozen = { ...s.frozen }
  if (d.validations !== s.validations) d.dirtyValidations = true
  d.validations = s.validations
  d.filter = s.filter && { ...s.filter }
  d.filterCols = new Map(s.filterCols)
  d.structural = true
  d.dirtyCols = d.dirtyMerges = d.dirtyView = d.dirtyFilter = true
}

/**
 * The cells of the shared formulas each get their own text in `formulas` (in the file only the first cell of a group
 * has it): what computes, fills, sorts or rewrites formulas sees them all. The groups stay known, so that a cell
 * nothing edited is saved as it was. Done once per sheet, before anything edits it: later a cell without a formula
 * is one the user took it from.
 */
export function expandShared(d: SheetData) {
  if (d.sharedExpanded || !d.depOf.size) return
  const by = new Map<number, (dr: number, dc: number) => string>()
  for (const [key, si] of d.depOf) {
    const g = d.shared.get(si)
    if (!g || d.formulas.has(key)) continue
    let tr = by.get(si)
    if (!tr) by.set(si, (tr = translator(g.text)))
    d.formulas.set(key, tr(Math.floor(key / MAX_COL) - Math.floor(g.master / MAX_COL), (key % MAX_COL) - (g.master % MAX_COL)))
  }
  // a sheet still being read has more to come
  if (d.done) d.sharedExpanded = true
}

/** formula of a cell, that of a shared formula's cell included (not expanded yet), without its "=" */
export function formulaAt(d: SheetData, key: number): string | undefined {
  const f = d.formulas.get(key)
  if (f !== undefined || d.sharedExpanded) return f
  const g = d.shared.get(d.depOf.get(key) ?? -1)
  if (!g) return undefined
  return translateFormula(g.text, Math.floor(key / MAX_COL) - Math.floor(g.master / MAX_COL), (key % MAX_COL) - (g.master % MAX_COL))
}

/** shared formulas → explicit per-cell formulas, the groups forgotten (before rows/cols move: every cell is written anew) */
export function materializeShared(d: SheetData) {
  expandShared(d)
  d.depOf.clear()
  d.shared.clear()
}

const holds = (row: unknown[] | undefined, from: number) => {
  if (row) for (let k = 0; k < row.length; k += 4) if ((row[k] as number) >= from && row[k + 1] !== T_EMPTY) return true
  return false
}

/**
 * Whether inserting `n` rows / columns at `at` would push cells that hold something off the sheet (Excel refuses
 * then too). Cells that only hold a format do not count: they fall off.
 */
export function overflows(d: SheetData, axis: 'row' | 'col', at: number, n: number): boolean {
  if (axis === 'row') {
    // (a sheet longer than Excel's already loses nothing to an insert)
    if (d.maxRow >= MAX_ROWS) return false
    const from = Math.max(at, MAX_ROWS - n)
    for (let r = from; r < d.rows.length; r++) if (holds(d.rows[r], 0)) return true
    for (const key of d.formulas.keys()) if (Math.floor(key / MAX_COL) >= from) return true
    return false
  }
  const from = Math.max(at, MAX_COL - n)
  if (d.maxCol < from) return false
  for (const row of d.rows) if (holds(row, from)) return true
  for (const key of d.formulas.keys()) if (key % MAX_COL >= from) return true
  return false
}

/** a formula of another sheet rewritten because rows / columns moved in the sheet it reads */
export interface FormulaEdit {
  d: SheetData
  key: number
  prev: string
  next: string
}

export function shiftMerges(ms: Merge[], axis: 'row' | 'col', at: number, delta: number): Merge[] {
  const out: Merge[] = []
  for (const m of ms) {
    let [a0, a1] = axis === 'row' ? [m.r0, m.r1] : [m.c0, m.c1]
    if (delta > 0) {
      if (a0 >= at) a0 += delta
      if (a1 >= at) a1 += delta
    } else {
      const end = at - delta // exclusive end of deleted band
      const cut = (v: number) => (v < at ? v : v >= end ? v + delta : at)
      if (a0 >= at && a1 < end) continue
      a0 = cut(a0)
      a1 = a1 >= end ? a1 + delta : a1 >= at ? at - 1 : a1
      if (a1 < a0) continue
    }
    const n = axis === 'row' ? { ...m, r0: a0, r1: a1 } : { ...m, c0: a0, c1: a1 }
    if (n.r0 === n.r1 && n.c0 === n.c1) continue
    out.push(n)
  }
  return out
}

/** the `<col>`s (or anything else said of runs of columns) after columns moved: each on the columns it has left */
export function shiftCols<T extends { min: number; max: number }>(list: T[], at: number, delta: number): T[] {
  const end = at - delta
  const cols: T[] = []
  for (const ci of list) {
    let { min, max } = ci
    if (delta > 0) {
      if (min >= at) min += delta
      if (max >= at) max += delta
      if (min >= MAX_COL) continue
      max = Math.min(max, MAX_COL - 1)
    } else {
      if (min >= at && max < end) continue
      min = min < at ? min : min >= end ? min + delta : at
      max = max >= end ? max + delta : max >= at ? at - 1 : max
      if (max < min) continue
    }
    cols.push({ ...ci, min, max })
  }
  return cols
}

/**
 * The last row / column in use after a shift. One inside the rows deleted is gone with them: the last is then the
 * row before them (not `last + delta`, which left the rows from there to the deleted ones out of every whole-column
 * reference and of the sheet's dimension).
 */
function shiftedLast(last: number, at: number, delta: number, limit: number): number {
  const end = at - delta
  const to = delta > 0 ? (last >= at ? last + delta : last) : last >= end ? last + delta : Math.min(last, at - 1)
  return Math.min(last >= limit ? Infinity : limit - 1, Math.max(-1, to))
}

/**
 * Moves rows or columns; delta > 0 inserts at `at`, delta < 0 deletes -delta starting at `at`. What an insert pushes
 * past the last row / column is dropped (the caller checks `overflows` first). Returns the formulas of the other
 * sheets it rewrote: undoing puts them back.
 */
export function shiftSheet(d: SheetData, sheetName: string, axis: 'row' | 'col', at: number, delta: number, others: { name: string; d: SheetData }[], heads?: [number, number][]): FormulaEdit[] {
  materializeShared(d)
  wrote(d)
  d.shifts.push({ axis, at, delta })
  const end = at - delta
  // (a sheet with more rows than Excel's, read from a large text file, has no last row: nothing of it is dropped)
  const overLimit = axis === 'row' ? d.rows.length > MAX_ROWS || d.maxRow >= MAX_ROWS : d.maxRow >= MAX_ROWS
  const maxRows = overLimit ? Infinity : MAX_ROWS
  if (overLimit) d.longer = true
  if (axis === 'row') {
    if (delta > 0) d.rows.splice(at, 0, ...new Array<undefined>(delta).fill(undefined))
    else d.rows.splice(at, -delta)
    if (delta > 0 && !overLimit && d.rows.length > MAX_ROWS) d.rows.length = MAX_ROWS
    d.maxRow = shiftedLast(d.maxRow, at, delta, MAX_ROWS)
    const attrs = new RowAttrMap()
    for (const [r, v] of d.rowAttrs) {
      if (delta < 0 && r >= at && r < end) continue
      const to = r >= at ? r + delta : r
      if (to < maxRows) attrs.set(to, v)
    }
    // (rows put in are seen, also where a row is seen by having an element)
    if (d.zeroHeight) for (let r = at; r < Math.min(at + delta, maxRows); r++) attrs.set(r, { shown: true })
    d.rowAttrs = attrs
    const auto = new Map<number, number>()
    for (const [r, px] of d.autoRowH) {
      if (delta < 0 && r >= at && r < end) continue
      const to = r >= at ? r + delta : r
      if (to < maxRows) auto.set(to, px)
    }
    d.autoRowH = auto
  } else {
    for (let r = 0; r < d.rows.length; r++) {
      const row = d.rows[r]
      if (!row) continue
      const out: unknown[] = []
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if (delta < 0 && c >= at && c < end) continue
        const to = c >= at ? c + delta : c
        if (to < MAX_COL) out.push(to, row[k + 1], row[k + 2], row[k + 3])
      }
      d.rows[r] = out.length ? out : undefined
    }
    d.maxCol = shiftedLast(d.maxCol, at, delta, MAX_COL)
    d.colInfo = joinCols(shiftCols(d.colInfo, at, delta))
    d.dirtyCols = true
  }
  // formulas of this sheet: move keys + rewrite references
  const op = { sheet: sheetName, formulaSheet: sheetName, axis, at, delta, rows: overLimit ? MAX_TEXT_ROWS : undefined }
  const formulas = new Map<number, string>()
  for (const [key, f] of d.formulas) {
    let r = Math.floor(key / MAX_COL)
    let c = key % MAX_COL
    const v = axis === 'row' ? r : c
    if (delta < 0 && v >= at && v < end) continue
    if (v >= at) {
      if (axis === 'row') r += delta
      else c += delta
    }
    formulas.set(r * MAX_COL + c, shiftFormula(f, op))
  }
  d.formulas = formulas
  const uncomputed = new Set<number>()
  for (const key of d.uncomputed) {
    let r = Math.floor(key / MAX_COL)
    let c = key % MAX_COL
    const v = axis === 'row' ? r : c
    if (delta < 0 && v >= at && v < end) continue
    if (v >= at) {
      if (axis === 'row') r += delta
      else c += delta
    }
    uncomputed.add(r * MAX_COL + c)
  }
  d.uncomputed = uncomputed
  // array formulas: with their first cell, over the cells they still fill
  const arrays = new Map<number, Merge>()
  const dynamic = new Set<number>()
  for (const key of d.dynamic) {
    let r = Math.floor(key / MAX_COL)
    let c = key % MAX_COL
    const v = axis === 'row' ? r : c
    if (delta < 0 && v >= at && v < end) continue
    if (v >= at) {
      if (axis === 'row') r += delta
      else c += delta
    }
    if (r < maxRows && c < MAX_COL) dynamic.add(r * MAX_COL + c)
  }
  d.dynamic = dynamic
  // what the file holds of the cells besides their value (rich value metadata, runs, data tables) goes with them
  if (d.xtra.size) {
    const xtra = new XtraMap()
    for (const [key, x] of d.xtra) {
      let r = Math.floor(key / MAX_COL)
      let c = key % MAX_COL
      const v = axis === 'row' ? r : c
      if (delta < 0 && v >= at && v < end) continue
      if (v >= at) {
        if (axis === 'row') r += delta
        else c += delta
      }
      if (r < maxRows && c < MAX_COL) xtra.set(r * MAX_COL + c, x)
    }
    d.xtra = xtra
  }
  for (const [key, rg] of d.arrays) {
    let r = Math.floor(key / MAX_COL)
    let c = key % MAX_COL
    const v = axis === 'row' ? r : c
    if (delta < 0 && v >= at && v < end) continue
    if (v >= at) {
      if (axis === 'row') r += delta
      else c += delta
    }
    if (r >= maxRows || c >= MAX_COL) continue
    // its last row / column: moved with the rest, or the last one left of those deleted
    let last = axis === 'row' ? rg.r1 : rg.c1
    if (delta > 0) last += last >= at ? delta : 0
    else last = last >= end ? last + delta : last >= at ? at - 1 : last
    arrays.set(r * MAX_COL + c, axis === 'row' ? { r0: r, c0: c, r1: Math.min(Math.max(r, last), maxRows - 1), c1: rg.c1 } : { r0: r, c0: c, r1: rg.r1, c1: Math.min(Math.max(c, last), MAX_COL - 1) })
  }
  d.arrays = arrays
  const edits: FormulaEdit[] = []
  for (const o of others) {
    if (o.d === d) continue
    // the cells of a shared formula each get the text that follows the move (the first cell's alone would not say theirs)
    expandShared(o.d)
    for (const [key, f] of o.d.formulas) {
      const g = shiftFormula(f, { ...op, formulaSheet: o.name })
      if (g !== f) edits.push({ d: o.d, key, prev: f, next: g })
    }
  }
  for (const e of edits) setFormula(e.d, e.key, e.next)
  d.merges = shiftMerges(d.merges, axis, at, delta).filter((m) => m.r0 < maxRows && m.c0 < MAX_COL).map((m) => ({ ...m, r1: Math.min(m.r1, maxRows - 1), c1: Math.min(m.c1, MAX_COL - 1) })).filter((m) => m.r0 !== m.r1 || m.c0 !== m.c1)
  d.frozen = shiftPanes(d.frozen, axis, at, delta)
  if (d.validations.length) {
    d.validations = shiftValidations(d.validations, sheetName, { axis, at, delta, ...(overLimit ? { rows: MAX_TEXT_ROWS } : {}), ...(heads?.length ? { heads } : {}) })
    d.dirtyValidations = true
  }
  if (d.filter) shiftFilter(d, axis, at, delta, maxRows)
  d.structural = true
  d.dirtyMerges = true
  d.dirtyView = true
  return edits
}

/** how many cells an insert gives a format at once: rows / columns past that many are inserted bare (their height, width and own format they get) */
const DRESSED_MAX = 500_000

/** the format of a cell the row does not hold: the row's own, else the column's */
export function defaultStyle(d: SheetData, r: number, colStyle: string | undefined): number {
  const x = d.rowAttrs.get(r)?.x
  if (x && (x.customFormat === '1' || x.customFormat === 'true')) return Number(x.s ?? 0) || 0
  return Number(colStyle ?? 0) || 0
}

/**
 * Whether an empty cell with no format says nothing at a place: neither its row nor its column has a format, which shows
 * without the cell (as the reader has it, `dressed`: the column's counts under a row whose own format is the plain one).
 * No file gives such a cell back.
 */
export const plainAt = (d: SheetData, r: number, colStyle: string | undefined): boolean => !defaultStyle(d, r, colStyle) && !(Number(colStyle ?? 0) || 0)

/**
 * Rows / columns just inserted at `at` (`shiftSheet`) take the formats of the row above / the column to their left, and
 * its height / width, as in Excel; hidden they are not. A cell is put in only where its format is another one than its
 * row and column give it: whole rows and columns cost none. Under the header row of a table the row takes the height and
 * the format of the row below, the first one of its data, and so do the cells in the columns of the table. `tables`: those of the sheet, where they were before the insert.
 * Between two rows (columns) of a group they are of it too: at the lower of the two levels of the outline.
 */
export function dressInserted(d: SheetData, axis: 'row' | 'col', at: number, n: number, tables: readonly (Range & { headers: number })[]) {
  if (at < 1) return
  const end = Math.min(at + n, axis === 'row' ? Math.max(MAX_ROWS, d.maxRow + 1) : MAX_COL)
  const colStyle = (c: number) => d.colInfo.find((ci) => ci.min <= c && c <= ci.max)?.x?.style
  if (axis === 'row') {
    const heads = tables.filter((t) => t.headers && t.r0 === at - 1 && t.r1 >= at)
    const like = d.rowAttrs.get(heads.length ? end : at - 1)
    const level = Math.min(levelOf(d.rowAttrs.get(at - 1)?.x), levelOf(d.rowAttrs.get(end)?.x))
    const own = like?.x?.customFormat === '1' || like?.x?.customFormat === 'true'
    const x = own || level ? { ...(own && { s: like!.x!.s ?? '0', customFormat: '1' }), ...(level && { outlineLevel: String(level) }) } : undefined
    // (a height Excel measured for what that row holds is not that of an empty one)
    const ht = like?.auto ? undefined : like?.ht
    const cells: unknown[] = []
    const plain = (c: number) => defaultStyle(d, at, colStyle(c))
    if (x || ht !== undefined) d.rowAttrs.set(at, { ...(ht !== undefined && { ht }), ...(x && { x }), ...(d.zeroHeight && { shown: true as const }) })
    const styles = new Map<number, number>()
    const row = d.rows[at - 1]
    if (row) for (let k = 0; k < row.length; k += 4) styles.set(row[k] as number, row[k + 3] as number)
    for (const t of heads) {
      const data = d.rows[end] ?? []
      for (let c = t.c0; c <= t.c1; c++) {
        const k = colAt(data, c)
        styles.set(c, data[k] === c ? (data[k + 3] as number) : defaultStyle(d, end, colStyle(c)))
      }
    }
    for (const [c, st] of [...styles].sort((a, b) => a[0] - b[0])) if (st !== plain(c)) cells.push(c, T_EMPTY, '', st)
    const attrs = d.rowAttrs.get(at)
    const last = Math.min(end, at + Math.max(1, Math.floor(DRESSED_MAX / Math.max(1, cells.length >> 2))))
    // (the rows are one, held as those of a snapshot are: what changes one of them copies it first)
    if (cells.length) (d.held ??= new WeakSet()).add(cells)
    if (attrs) for (let r = at + 1; r < end; r++) d.rowAttrs.set(r, { ...attrs })
    if (cells.length) for (let r = at; r < last; r++) d.rows[r] = cells
    if (cells.length) d.maxRow = Math.max(d.maxRow, last - 1)
    return
  }
  // (columns inserted within a run of columns alike are of it already)
  const left = d.colInfo.find((ci) => ci.min <= at - 1 && at - 1 <= ci.max)
  if (left && left.max < at) {
    const w = left.w || left.prevW || d.defaultColW
    const level = Math.min(levelOf(left.x), levelOf(d.colInfo.find((ci) => ci.min <= end && end <= ci.max)?.x))
    if (w !== d.defaultColW || left.x?.style || level) d.colInfo = joinCols([...d.colInfo, { min: at, max: end - 1, w, ...((left.x?.style || level) && { x: { ...(left.x?.style && { style: left.x.style }), ...(level && { outlineLevel: String(level) }) } }) }])
  }
  const style = colStyle(at)
  const found: [number, number][] = []
  for (let r = 0; r < d.rows.length; r++) {
    const row = d.rows[r]
    if (!row) continue
    const k = colAt(row, at - 1)
    if (row[k] === at - 1 && row[k + 3] !== defaultStyle(d, r, style)) found.push([r, row[k + 3] as number])
  }
  if (!found.length) return
  const last = Math.min(end, at + Math.max(1, Math.floor(DRESSED_MAX / found.length)))
  for (const [r, st] of found) {
    const row = d.rows[r]!
    const cells: unknown[] = []
    for (let c = at; c < last; c++) cells.push(c, T_EMPTY, '', st)
    const k = colAt(row, at)
    d.rows[r] = row.slice(0, k).concat(cells, row.slice(k))
  }
  d.maxCol = Math.max(d.maxCol, last - 1)
}

/**
 * A filter after rows / columns moved (its range, and the criteria of its columns); null: without its header row, or
 * without a column left, there is none.
 */
export function shiftedFilter(f: Merge, criteria: Iterable<[number, FilterCol]>, axis: 'row' | 'col', at: number, delta: number, maxRows = MAX_ROWS): { range: Merge; cols: [number, FilterCol][] } | null {
  const end = at - delta
  // a span of rows / columns after the move; null when all of it was deleted
  const span = (a0: number, a1: number): [number, number] | null => {
    if (delta > 0) return [a0 >= at ? a0 + delta : a0, a1 >= at ? a1 + delta : a1]
    if (a0 >= at && a1 < end) return null
    return [a0 < at ? a0 : a0 >= end ? a0 + delta : at, a1 >= end ? a1 + delta : a1 >= at ? at - 1 : a1]
  }
  const headerGone = axis === 'row' && delta < 0 && f.r0 >= at && f.r0 < end
  const to = headerGone ? null : axis === 'row' ? span(f.r0, f.r1) : span(f.c0, f.c1)
  if (!to || to[0] >= (axis === 'row' ? maxRows : MAX_COL)) return null
  if (axis === 'row') return { range: { ...f, r0: to[0], r1: Math.min(to[1], maxRows - 1) }, cols: [...criteria] }
  const range = { ...f, c0: to[0], c1: Math.min(to[1], MAX_COL - 1) }
  const cols: [number, FilterCol][] = []
  for (const [c, v] of criteria) {
    if (delta < 0 && c >= at && c < end) continue
    const now = c >= at ? c + delta : c
    if (now >= range.c0 && now <= range.c1) cols.push([now, v])
  }
  return { range, cols }
}

/**
 * The sheet's filter follows its rows and columns: it grows with those inserted in it, a deleted column takes its
 * criterion with it. Without its header row, or without a column left, there is no filter: the rows it hid show
 * again. (The rows are not filtered again: the ones a deleted column's criterion hid stay hidden until the filter
 * is set or cleared.)
 */
function shiftFilter(d: SheetData, axis: 'row' | 'col', at: number, delta: number, maxRows: number) {
  const f = d.filter!
  d.dirtyFilter = true
  const to = shiftedFilter(f, d.filterCols, axis, at, delta, maxRows)
  if (!to) {
    // the rows that were under its header, where they are now
    const [r0, r1] = axis === 'row' ? [at, f.r1 + delta] : [f.r0 + 1, f.r1]
    for (const [r, a] of d.rowAttrs) {
      if (r < r0 || r > r1 || !a.hidden) continue
      d.showRow(r)
    }
    d.filter = undefined
    d.filterCols = new Map()
    return
  }
  d.filter = to.range
  d.filterCols = new Map(to.cols)
}

/** gives a formula cell another text (a reference in it moved, its sheet was renamed…): saved with the sheet */
export function setFormula(d: SheetData, key: number, text: string) {
  d.formulas.set(key, text)
  d.edited.add(key)
  d.formulaChanged = true
}

export function setMerge(d: SheetData, range: Range, merge: boolean) {
  const hit = (m: Merge) => m.r1 >= range.r0 && m.r0 <= range.r1 && m.c1 >= range.c0 && m.c0 <= range.c1
  d.merges = d.merges.filter((m) => !hit(m))
  if (merge && (range.r0 !== range.r1 || range.c0 !== range.c1)) d.merges.push({ ...range })
  d.dirtyMerges = true
}

/** (as far as the sheet reaches, here and in `setRowHeight`: in a room others may have put in columns or rows before them) */
export function setColWidth(d: SheetData, c0: number, c1: number, px: number) {
  c1 = Math.min(c1, MAX_COL - 1)
  const w = Math.max(0, Math.round(px))
  const out: ColInfo[] = []
  const covered: [number, number][] = []
  for (const ci of d.colInfo) {
    if (ci.max < c0 || ci.min > c1) out.push(ci)
    else {
      if (ci.min < c0) out.push({ ...ci, max: c0 - 1 })
      if (ci.max > c1) out.push({ ...ci, min: c1 + 1 })
      // the columns keep their style, outline level…: only their width is new
      const { prevW: _p, fit: _f, ...rest } = ci
      const lo = Math.max(ci.min, c0)
      const hi = Math.min(ci.max, c1)
      covered.push([lo, hi])
      out.push({ ...rest, min: lo, max: hi, w })
    }
  }
  covered.sort((x, y) => x[0] - y[0])
  let from = c0
  for (const [lo, hi] of [...covered, [c1 + 1, c1 + 1] as [number, number]]) {
    if (lo > from) out.push({ min: from, max: Math.min(lo - 1, c1), w })
    from = Math.max(from, hi + 1)
  }
  d.colInfo = joinCols(out)
  d.dirtyCols = true
}

/** marks column `c` as the one that stands for a collapsed group, or no longer */
export function setColCollapsed(d: SheetData, c: number, on: boolean) {
  const at = d.colInfo.findIndex((ci) => ci.min <= c && c <= ci.max)
  const ci: ColInfo = at < 0 ? { min: c, max: c, w: d.defaultColW } : d.colInfo[at]
  const { collapsed: was, ...rest } = ci.x ?? {}
  if (!!was === on) return
  const x = on ? { ...rest, collapsed: '1' } : rest
  const { x: _x, ...bare } = ci
  const one = { ...(Object.keys(x).length ? { ...bare, x } : bare), min: c, max: c }
  const parts = [...(ci.min < c ? [{ ...ci, max: c - 1 }] : []), one, ...(ci.max > c ? [{ ...ci, min: c + 1 }] : [])]
  const out = [...d.colInfo]
  if (at < 0) out.push(...parts)
  else out.splice(at, 1, ...parts)
  d.colInfo = joinCols(out.sort((a, b) => a.min - b.min))
  d.dirtyCols = true
}

/** gives columns c0..c1 the format `style` makes of the one they have (0: none), keeping their widths */
export function setColStyle(d: SheetData, c0: number, c1: number, style: (st: number) => number) {
  const out: ColInfo[] = []
  const covered: [number, number][] = []
  const withStyle = (ci: ColInfo): ColInfo => {
    const st = style(Number(ci.x?.style ?? 0) || 0)
    const { style: _s, ...rest } = ci.x ?? {}
    const x = st ? { ...rest, style: String(st) } : rest
    const { x: _x, ...bare } = ci
    return Object.keys(x).length ? { ...bare, x } : bare
  }
  for (const ci of d.colInfo) {
    if (ci.max < c0 || ci.min > c1) out.push(ci)
    else {
      if (ci.min < c0) out.push({ ...ci, max: c0 - 1 })
      if (ci.max > c1) out.push({ ...ci, min: c1 + 1 })
      const lo = Math.max(ci.min, c0)
      const hi = Math.min(ci.max, c1)
      covered.push([lo, hi])
      out.push(withStyle({ ...ci, min: lo, max: hi }))
    }
  }
  // the columns without a record: one of the default width
  covered.sort((x, y) => x[0] - y[0])
  let from = c0
  for (const [lo, hi] of [...covered, [c1 + 1, c1 + 1] as [number, number]]) {
    if (lo > from) {
      const ci = withStyle({ min: from, max: Math.min(lo - 1, c1), w: d.defaultColW })
      if (ci.x) out.push(ci)
    }
    from = Math.max(from, hi + 1)
  }
  d.colInfo = joinCols(out)
  d.dirtyCols = true
}

/**
 * The rows of r0 to r1 that are shown (`SheetData.rowHidden`) and have a height of their own to lose. Where the sheet
 * hides the rows its file has no element for (`zeroHeight`), a row that holds nothing but its height keeps it: the
 * height is what makes sure the row is written, and so shown by every reader.
 */
export function rowsWithHeight(d: SheetData, r0: number, r1: number): number[] {
  const out: number[] = []
  for (const [r, a] of d.rowAttrs) {
    if (r < r0 || r > r1 || d.rowHidden(r, a) || a.ht === undefined || Math.round((a.ht * 4) / 3) === 0) continue
    if (d.zeroHeight && !d.rows[r]?.length && !a.x && !a.kept) continue
    out.push(r)
  }
  return out
}

/** takes the heights of `rows` away (see `rowsWithHeight`) */
export function clearRowHeights(d: SheetData, rows: number[]) {
  for (const r of rows) {
    const { ht: _, auto: __, ...rest } = d.rowAttrs.get(r)!
    d.keepRow(r, rest)
    d.dirtyRows.add(r)
  }
}

export function setRowHeight(d: SheetData, r0: number, r1: number, px: number) {
  const last = Math.min(r1, d.rowLimit - 1)
  for (let r = r0; r <= last; r++) {
    const cur = d.rowAttrs.get(r)
    d.rowAttrs.set(r, px > 0 ? { ht: +(px * 0.75).toFixed(2), ...(cur?.x && { x: cur.x }), ...(d.zeroHeight && { shown: true as const }) } : { ...(cur ?? {}), hidden: true })
    d.dirtyRows.add(r)
  }
}
