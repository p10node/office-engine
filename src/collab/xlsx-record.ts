/**
 * What a change did, as content (`XRec`), after a structural change made since: rows / columns inserted or deleted, a
 * sheet renamed or deleted. A record is content with places, and follows as the sheet's own content does (with the
 * same functions): what stood in deleted rows / columns or on a deleted sheet leaves it, formulas are rewritten as the
 * sheet's formulas are. So a shared undo still finds what it takes back. (A sheet added, moved or duplicated changes
 * nothing in a record: sheets are named by their parts.)
 */
import { MAX_RESTYLED, packRuns, unpackRuns, type Grown, type Spans, type TableMove, type XEntry, type XRec } from '../core/xlsx/editor'
import { columnRenamer, dropSheetInFormula, followFormulas, followsOneByOne, growRanges, renameSheetInFormula, shiftFormula, wholeColumns, type ColumnRename, type GrowOp } from '../core/xlsx/formula'
import { samePanes, shiftPanes } from '../core/xlsx/panes'
import { shiftCols, shiftedFilter, shiftMerges } from '../core/xlsx/structure'
import { mapValidations, shiftValidations, type DataValidation } from '../core/xlsx/validation'
import type { LayoutDelta } from '../core/xlsx/layout'
import type { HeaderRename, Range } from '../core/xlsx/types'
import { MAX_COL, MAX_ROWS, MAX_TEXT_ROWS, T_EMPTY, T_STR } from '../core/xlsx/workbook'
import { checkedComment, type DocComment } from '../core/comments'

/** a structural change as what follows it needs it; sheets by their part, `name` as they were called when it was made */
export type SheetChange =
  /** `renames`: the tables and table columns that went with the rows / columns deleted */
  /** `rows`: the sheet's `rowLimit`, where it is not Excel's; `grows`: tables whose ranges took the rows inserted in (see `growRanges`) */
  | { kind: 'shift'; path: string; name: string; axis: 'row' | 'col'; at: number; n: number; renames?: HeaderRename[]; rows?: number; grows?: GrowOp[] }
  | { kind: 'rename'; path: string; name: string; to: string }
  /** `order`: the sheets' names before (for 3-D references), `tables`: the names of the tables the sheet held */
  | { kind: 'drop'; path: string; name: string; order: string[]; tables: string[] }

// ---------------------------------------------------------------- index shifting

/** index after `n` items were inserted (n > 0) or deleted (n < 0) at `at`; null when deleted */
export function shiftIdx(x: number, at: number, n: number): number | null {
  if (n >= 0) return x >= at ? x + n : x
  const d = -n
  return x < at ? x : x < at + d ? null : x - d
}

/** inclusive span [a, b] after an insert / delete; null when entirely deleted */
export function shiftSpan(a: number, b: number, at: number, n: number): [number, number] | null {
  if (n >= 0) return [a >= at ? a + n : a, b >= at ? b + n : b]
  const d = -n
  if (b < at) return [a, b]
  if (a >= at + d) return [a - d, b - d]
  const na = a < at ? a : at
  const nb = b < at + d ? at - 1 : b - d
  return nb < na ? null : [na, nb]
}

/** `rows`: whole rows stay whole ones (see below) */
export function shiftRange(r: Range, axis: 'row' | 'col', at: number, n: number, rows = true): Range | null {
  // (whole columns stay whole ones, whatever rows come or go in them, and whole rows likewise. The whole sheet is its columns)
  if (axis === 'row' ? wholeColumns(r) : rows && r.c0 === 0 && r.c1 >= MAX_COL - 1 && !wholeColumns(r)) return r
  const s = axis === 'row' ? shiftSpan(r.r0, r.r1, at, n) : shiftSpan(r.c0, r.c1, at, n)
  if (!s) return null
  return axis === 'row' ? { ...r, r0: s[0], r1: s[1] } : { ...r, c0: s[0], c1: s[1] }
}

/** whether rows / columns go in among those of `r`, or some of them (not all) are deleted: the block is no more one */
export function cuts(r: Range, axis: 'row' | 'col', at: number, n: number): boolean {
  const [a, b] = axis === 'row' ? [r.r0, r.r1] : [r.c0, r.c1]
  if (n >= 0) return at > a && at <= b
  return at <= b && at - n > a && (at > a || at - n <= b)
}

// ---------------------------------------------------------------- records

/** how many rows or columns the sheet of a shift has: what moves past the last is gone */
export const limit = (c: { axis: 'row' | 'col'; rows?: number }) => (c.axis === 'col' ? MAX_COL : c.rows ?? MAX_ROWS)

// ---------------------------------------------------------------- what a peer says is a record

type Obj = Record<string, unknown>
const obj = (v: unknown): v is Obj => !!v && typeof v === 'object' && !Array.isArray(v)
const str = (v: unknown): v is string => typeof v === 'string'
const int = (v: unknown, max: number): v is number => Number.isInteger(v) && (v as number) >= 0 && (v as number) < max
/** absent, or what `is` takes */
const opt = (v: unknown, is: (v: unknown) => boolean) => v === undefined || is(v)
/** a list, each entry as `is` says (`every` passes over the holes of a sparse one, which the codec carries) */
const list = (v: unknown, is: (v: unknown) => boolean): boolean => {
  if (!Array.isArray(v)) return false
  for (const x of v) if (!is(x)) return false
  return true
}
/** a `[before, after]` of a record, each as `is` says */
const sides = (v: unknown, is: (v: unknown) => boolean) => obj(v) && is(v.before) && is(v.after)
const orNull = (is: (v: unknown) => boolean) => (v: unknown) => v === null || is(v)
const range = (g: unknown) => obj(g) && int(g.r0, MAX_TEXT_ROWS) && int(g.r1, MAX_TEXT_ROWS) && int(g.c0, MAX_COL) && int(g.c1, MAX_COL)
// (the shape only: which rows a sheet has is for `adopted` to say)
const CELLS = MAX_TEXT_ROWS * MAX_COL
const cellKey = (v: unknown) => int(v, CELLS)
const entry = orNull((e) => Array.isArray(e) && int(e[0], T_EMPTY + 1))
const pair = (a: (v: unknown) => boolean, b: (v: unknown) => boolean) => (p: unknown) => Array.isArray(p) && a(p[0]) && b(p[1])

/** how many numbers `packRuns` packed as `p`, each from `min` to below `max`, told without unpacking them (-1: not that) */
function runs(p: unknown, min: number, max: number): number {
  if (!Array.isArray(p) || p.length % 3) return -1
  let total = 0
  for (let i = 0; i < p.length; i += 3) {
    const [first, step, count] = [p[i], p[i + 1], p[i + 2]] as number[]
    if (!Number.isInteger(first) || !Number.isInteger(step) || !Number.isInteger(count) || count < 1) return -1
    total += count
    const last = first + (count - 1) * step
    if (total > MAX_RESTYLED || Math.min(first, last) < min || Math.max(first, last) >= max) return -1
  }
  return total
}

const restyled = (v: unknown) => {
  if (!obj(v)) return false
  const n = runs(v.keys, 0, CELLS)
  return n >= 0 && runs(v.before, -2, Number.MAX_SAFE_INTEGER) === n && runs(v.after, -2, Number.MAX_SAFE_INTEGER) === n
}

const layout = (v: unknown) => {
  if (!obj(v)) return false
  const attrs = orNull(obj)
  const panes = (p: unknown) => obj(p) && int(p.rows, MAX_TEXT_ROWS + 1) && int(p.cols, MAX_COL + 1) && opt(p.top, (n) => int(n, MAX_TEXT_ROWS)) && opt(p.left, (n) => int(n, MAX_COL))
  const column = (e: unknown) => Array.isArray(e) && int(e[0], MAX_COL) && obj(e[1]) && ('kept' in e[1] || list(e[1].shown, str))
  const filter = orNull((f) => obj(f) && range(f.range) && list(f.cols, column))
  return (
    opt(v.merges, (m) => obj(m) && list(m.gone, range) && list(m.made, range)) &&
    opt(v.cols, (l) => list(l, (c) => obj(c) && int(c.min, MAX_COL) && int(c.max, MAX_COL) && attrs(c.before) && attrs(c.after))) &&
    opt(v.rows, (l) => list(l, (r) => obj(r) && int(r.r, MAX_TEXT_ROWS) && attrs(r.before) && attrs(r.after))) &&
    opt(v.frozen, (f) => sides(f, panes)) &&
    opt(v.grid, (g) => sides(g, (b) => typeof b === 'boolean')) &&
    opt(v.zero, (g) => sides(g, (b) => typeof b === 'boolean')) &&
    opt(v.filter, (f) => sides(f, filter))
  )
}

const rule = (r: unknown) => obj(r) && list(r.ranges, range) && obj(r.a) && list(Object.values(r.a), str) && opt(r.f1, str) && opt(r.f2, str)
/** (its cell is looked at here: `checkedComment` leaves out one it cannot read, and following reads the comment as it came) */
const cellAt = (a: unknown) => obj(a) && str(a.sheet) && Number.isInteger(a.r) && Number.isInteger(a.c)
const thread = orNull((c) => obj(c) && !!checkedComment(c) && (!c.at || cellAt(c.at)))
const spec = (s: unknown) => obj(s) && str(s.xf) && [s.font, s.fill, s.border, s.numFmt].every((x) => opt(x, str))

/**
 * Whether `x` (it comes from the room) has the shape of a record (see `XlsxEditor.portable`), with counts and places a
 * sheet has: what follows one and what takes it back read it without looking again. Told by the operation alone, so
 * every copy answers alike. Which sheets there are, and what they hold, is for `adopted` to say.
 */
export function readableRecord(x: unknown): x is XRec {
  if (!obj(x) || !str(x.sheet) || !range(x.range) || !obj(x.styles) || !list(Object.values(x.styles), spec)) return false
  const cell = (c: unknown) => obj(c) && cellKey(c.key) && entry(c.prev) && entry(c.next) && opt(c.prevF, str) && opt(c.nextF, str) && opt(c.prevA, range) && opt(c.nextA, range) && opt(c.x, obj)
  const rename = (r: unknown) => obj(r) && str(r.table) && str(r.from) && str(r.to) && str(r.sheet) && range(r.area)
  const grownSpans = (l: unknown, max: number) => list(l, (e) => Array.isArray(e) && int(e[0], max) && int(e[1], max) && e[0] <= e[1])
  // (runs of a table's own rows or columns: which they are, and where)
  const own = (v: unknown, max: number) => list(v, (e) => Array.isArray(e) && int(e[0], max) && int(e[1], max) && e[0] <= e[1] && int(e[2], max))
  const spans = (v: unknown) => obj(v) && own(v.rows, MAX_TEXT_ROWS) && own(v.cols, MAX_COL)
  const move = (m: unknown) => obj(m) && str(m.part) && str(m.from) && str(m.to) && (m.was === undefined || (range(m.was) && range(m.is) && obj(m.own) && spans(m.own.was) && spans(m.own.is)))
  const columns = (e: unknown) => obj(e) && str(e.part) && list(e.names, str) && list(e.ids, Number.isInteger) && range(e.area)
  return (
    opt(x.tables, (l) => list(l, move)) &&
    opt(x.columns, (l) => list(l, columns)) &&
    list(x.cells, cell) &&
    opt(x.links, (l) => list(l, (v) => obj(v) && cellKey(v.key))) &&
    opt(x.lay, layout) &&
    opt(x.rules, (l) => list(l, (v) => obj(v) && str(v.sheet) && opt(v.range, range) && list(v.before, rule) && list(v.after, rule))) &&
    opt(x.parts, Array.isArray) &&
    opt(x.grown, (g) => obj(g) && str(g.table) && grownSpans(g.rows, MAX_TEXT_ROWS) && grownSpans(g.cols, MAX_COL) && list(g.names, (e) => Array.isArray(e) && int(e[0], MAX_COL) && str(e[1])) && list(g.calc, (e) => Array.isArray(e) && int(e[0], MAX_COL) && orNull(str)(e[1]) && orNull(str)(e[2]))) &&
    opt(x.tails, Array.isArray) &&
    opt(x.renamed, (l) => list(l, rename)) &&
    opt(x.moved, (m) => obj(m) && (m.kind !== 'move' || (str(m.from) && str(m.to) && Number.isInteger(m.dr) && Number.isInteger(m.dc) && range(m.range)))) &&
    opt(x.others, (l) => list(l, (o) => obj(o) && str(o.sheet) && cellKey(o.key) && str(o.prev) && str(o.next))) &&
    opt(x.restyle, restyled) &&
    opt(x.sort, (v) => obj(v) && list(v.order, Number.isInteger) && list(v.before, pair(cellKey, str)) && list(v.after, pair(cellKey, str))) &&
    opt(x.cm, (v) => sides(v, (l) => list(l, pair(str, thread))))
  )
}

// ---------------------------------------------------------------- following

/** where the cell of `key` is after `c` moved the rows / columns of its sheet (null: it is gone) */
function movedKey(key: number, c: Extract<SheetChange, { kind: 'shift' }>): number | null {
  const row = Math.floor(key / MAX_COL)
  const col = key % MAX_COL
  const to = shiftIdx(c.axis === 'row' ? row : col, c.at, c.n)
  if (to === null || to >= limit(c)) return null
  return c.axis === 'row' ? to * MAX_COL + col : row * MAX_COL + to
}

/** the formulas of cells of sheet `home` as `c` rewrites them */
export function rewriter(c: SheetChange): (f: string, home: string, key?: number) => string {
  if (c.kind === 'rename') return (f) => renameSheetInFormula(f, c.name, c.to)
  if (c.kind === 'drop') {
    const lost = columnRenamer(c.tables.map((table): ColumnRename => ({ table, from: null, to: null })))
    return (f) => lost(dropSheetInFormula(f, c.name, c.order))
  }
  const rename = c.renames?.length ? columnRenamer(c.renames) : undefined
  return (f, home, key) => {
    const on = home === c.path ? c.name : '\u0000'
    let g = shiftFormula(f, { sheet: c.name, formulaSheet: on, axis: c.axis, at: c.at, delta: c.n, rows: c.rows })
    if (c.grows) {
      const to = key === undefined || home !== c.path ? key : (movedKey(key, c) ?? undefined)
      for (const op of c.grows) g = growRanges(g, op, on, to === undefined ? undefined : { r: Math.floor(to / MAX_COL), c: to % MAX_COL })
    }
    if (!rename) return g
    const [r, col] = key === undefined ? [-1, -1] : [Math.floor(key / MAX_COL), key % MAX_COL]
    return rename(g, c.renames!.find((x) => x.sheet === home && r >= x.area.r0 && r <= x.area.r1 && col >= x.area.c0 && col <= x.area.c1)?.table)
  }
}

/**
 * Spans of rows or columns after `n` were inserted (`n < 0`: deleted) at `at`: what is inserted among them is none of
 * them, where `shiftSpan` takes it into the span.
 */
function shiftOwn(spans: [number, number][], at: number, n: number): [number, number][] {
  return spans.flatMap(([a, b]): [number, number][] => {
    if (n > 0) return b < at ? [[a, b]] : a >= at ? [[a + n, b + n]] : [[a, at - 1], [at + n, b + n]]
    const s = shiftSpan(a, b, at, n)
    return s ? [s] : []
  })
}

// ---------------------------------------------------------------- tables a cut took

/** which of the table's own rows or columns are left, as runs */
const left1 = (spans: Spans['rows']) => {
  const out: [number, number][] = []
  for (const [a, b, at] of spans) {
    const last = out[out.length - 1]
    if (last && last[1] + 1 === at) last[1] = at + b - a
    else out.push([at, at + b - a])
  }
  return JSON.stringify(out)
}

/** `shiftOwn` of runs that say which of the table's own they are */
function shiftTable(spans: Spans['rows'], at: number, n: number): Spans['rows'] {
  return spans.flatMap(([a, b, i]): Spans['rows'] => {
    if (n > 0) return b < at ? [[a, b, i]] : a >= at ? [[a + n, b + n, i]] : [[a, at - 1, i], [at + n, b + n, i + at - a]]
    const s = shiftSpan(a, b, at, n)
    if (!s) return []
    // (what is left of a run is what was before the deleted and what was after them: two, where it was in their midst)
    const before: Spans['rows'] = a < at ? [[a, Math.min(b, at - 1), i]] : []
    const from = Math.max(a, at - n)
    return b >= from ? [...before, [from + n, b + n, i + from - a]] : before
  })
}

/**
 * A table move after a change of rows, columns or sheets (none: the change deleted the table, on both sides). Null: the
 * sheet it would go back to is gone.
 */
function followMove(m: TableMove, c: SheetChange): TableMove[] | null {
  if (!m.was || !m.is || !m.own) return [m]
  if (c.kind === 'drop') return c.path === m.from ? null : [m]
  if (c.kind !== 'shift' || (c.path !== m.from && c.path !== m.to)) return [m]
  const axis = c.axis === 'row' ? 'rows' : 'cols'
  const side = (g: Range, own: Spans, path: string): [Range, Spans] => (path !== c.path ? [g, own] : [shiftRange(g, c.axis, c.at, c.n) ?? g, { ...own, [axis]: shiftTable(own[axis], c.at, c.n) }])
  const [was, ownWas] = side(m.was, m.own.was, m.from)
  const [is, ownIs] = side(m.is, m.own.is, m.to)
  if (![ownWas, ownIs].some((o) => o.rows.length && o.cols.length)) return []
  return [{ ...m, was, is, own: { was: ownWas, is: ownIs } }]
}

/**
 * Whether the tables a record took can still be given back, and taken again: the two places have the same ones of the
 * rows and columns they had (a row deleted on one side only would be lost, or come back), and are as wide as each other
 * (the table's part has one list of columns).
 */
function holds(x: XRec): boolean {
  return !x.tables?.some((m) => {
    if (!m.was || !m.is || !m.own) return false
    return left1(m.own.was.rows) !== left1(m.own.is.rows) || left1(m.own.was.cols) !== left1(m.own.is.cols) || m.was.c1 - m.was.c0 !== m.is.c1 - m.is.c0
  })
}

// ---------------------------------------------------------------- which changes are a record's business

/** every name the sheets of `changes` have had, by their part */
function namesOf(changes: readonly SheetChange[]): Map<string, Set<string>> {
  const out = new Map<string, Set<string>>()
  for (const c of changes) {
    const had = out.get(c.path) ?? new Set<string>()
    out.set(c.path, had.add(c.name))
    if (c.kind === 'rename') had.add(c.to)
  }
  return out
}

/**
 * Whether `c` has anything to do with `x`: `x` holds something of its sheet, or names it (or a table or column that
 * went with it). A change of a sheet that a record does not touch leaves it as it is, whatever it holds: also what is
 * kept as text of the file, which cannot follow.
 */
function touches(x: XRec, c: SheetChange, names: Map<string, Set<string>>, said: () => string): boolean {
  const on = (sheet: string) => sheet === c.path
  if (
    on(x.sheet) ||
    x.others?.some((o) => on(o.sheet)) ||
    x.rules?.some((v) => on(v.sheet)) ||
    x.tables?.some((m) => on(m.from) || on(m.to)) ||
    x.tails?.some((e) => on(e.path)) ||
    x.parts?.some((p) => on(p.path)) ||
    x.renamed?.some((r) => on(r.sheet)) ||
    (x.moved?.kind === 'move' && (on(x.moved.from) || on(x.moved.to))) ||
    [...(x.cm?.before ?? []), ...(x.cm?.after ?? [])].some(([, t]) => !!t?.at && 'sheet' in t.at && on(t.at.sheet))
  )
    return true
  const text = said()
  const tables = c.kind === 'drop' ? c.tables : c.kind === 'shift' ? (c.renames ?? []).map((r) => r.table) : []
  if (tables.some((t) => text.includes(t.toLowerCase()))) return true
  // (a formula names a sheet before `!`, `:` or a closing quote; a part may in an attribute)
  return [...names.get(c.path)!].some((name) => {
    const n = name.toLowerCase()
    return [n, n.replace(/'/g, "''"), n.replace(/&/g, '&amp;').replace(/'/g, '&apos;')].some((v) => [`${v}!`, `${v}'`, `${v}:`, `sheet=\\"${v}\\"`].some((w) => text.includes(w)))
  })
}

/** `changes` without those that are none of `x`'s business */
function relevant(x: XRec, changes: readonly SheetChange[]): readonly SheetChange[] {
  const names = namesOf(changes)
  let text: string | undefined
  const said = () => (text ??= JSON.stringify([x.cells.map((c) => [c.prevF, c.nextF]), x.others, x.parts, x.tails, x.rules, x.sort, x.grown, x.renamed]).toLowerCase())
  const out = changes.filter((c) => touches(x, c, names, said))
  // (a range of sheets, `'A:C'!x`, names others once one of its ends goes: every change is looked at then)
  return out.length && /(?:'[^'"\[\]]*:[^'"\[\]]*'|[\p{L}\p{N}_.]+:[\p{L}\p{N}_.]+)!/u.test(said()) ? changes : out
}

/** why a record could not be followed: `stuck`, it cannot be moved (else nothing of it is left) */
export interface Why {
  stuck?: boolean
}

/**
 * What a record says of the tables it took and of what cannot follow, followed by `c` (for the other operations of the
 * same step, which are taken back or not as this one is). 'stuck': it cannot be; 'gone': its sheet is.
 */
export function followPeer(x: XRec, c: SheetChange): XRec | 'stuck' | 'gone' {
  if (!relevant(x, [c]).length) return x
  if (c.kind === 'drop' && c.path === x.sheet) return 'gone'
  const out = step(x, c)
  return out && holds(out) ? out : 'stuck'
}

/**
 * The record `x` after `c`. Null: nothing of it is left, or part of it cannot be moved as it is (an array or a sorted
 * block cut through; what a change wrote into other parts of the file), and nothing of it is taken back: better that
 * than something wrong. `x` itself is not changed.
 */
export function followRecord(x: XRec, c: SheetChange, why?: Why): XRec | null {
  if (!relevant(x, [c]).length) return x
  const out = step(x, c)
  if (!out || !holds(out)) return cannot(x, [c], why)
  return left(out) ? out : null
}

/** a record that could not be followed: stuck, unless its sheet went, and all of it with it */
function cannot(x: XRec, changes: readonly SheetChange[], why: Why | undefined): null {
  if (why && !changes.some((c) => c.kind === 'drop' && c.path === x.sheet)) why.stuck = true
  return null
}

/** whether anything of a record is there to be taken back */
const left = (x: XRec) => !!(x.cells.length || x.links?.length || x.others?.length || x.sort || x.restyle || x.lay || x.rules || x.cm || x.grown || x.tables?.length)

/** `followRecord`, whether or not anything is left */
function step(x: XRec, c: SheetChange): XRec | null {
  // (what was rewritten in parts and after the rows of sheets — a cut and paste through charts, conditional formats,
  // links — is kept as text of the file, which this change rewrote too)
  // (not of a sort: its order says where they go back to, and the text was only what they were word for word)
  if (x.parts?.length || (x.tails?.length && !x.sort)) return null
  const shift = c.kind === 'shift' ? c : undefined
  const dropped = (path: string) => c.kind === 'drop' && path === c.path
  if (dropped(x.sheet)) return null
  const here = shift && x.sheet === c.path ? shift : undefined
  const rewrite = rewriter(c)
  const out: XRec = { ...x }
  delete out.tails
  // ---- cells
  let cut = false
  const area = (g: Range | undefined): Range | undefined => {
    if (!g || !here) return g
    if (cuts(g, here.axis, here.at, here.n)) cut = true
    return shiftRange(g, here.axis, here.at, here.n) ?? g
  }
  const cells: XRec['cells'] = []
  for (const cell of x.cells) {
    const key = here ? movedKey(cell.key, here) : cell.key
    if (key === null) continue
    const prevF = cell.prevF === undefined ? undefined : rewrite(cell.prevF, x.sheet, cell.key)
    const nextF = cell.nextF === undefined ? undefined : rewrite(cell.nextF, x.sheet, cell.key)
    // (a formula typed and not computed yet holds its own text)
    const entry = (e: XEntry | null, was: string | undefined, now: string | undefined): XEntry | null => (e && was !== now && e[0] === T_STR && e[1] === '=' + was ? [e[0], '=' + now, e[2]] : e)
    cells.push({
      ...cell,
      key,
      prev: entry(cell.prev, cell.prevF, prevF),
      next: entry(cell.next, cell.nextF, nextF),
      ...(prevF !== undefined ? { prevF } : {}),
      ...(nextF !== undefined ? { nextF } : {}),
      ...(cell.prevA ? { prevA: area(cell.prevA) } : {}),
      ...(cell.nextA ? { nextA: area(cell.nextA) } : {}),
    })
  }
  if (cut) return null
  out.cells = cells
  // (the links of cells go where the cells go)
  if (x.links && here) {
    out.links = x.links.flatMap((l) => {
      const key = movedKey(l.key, here)
      return key === null ? [] : [{ ...l, key }]
    })
  }
  if (here) {
    // (gone with the rows / columns: a place where they were, which only says where to look)
    const a = here.axis === 'row' ? 'r' : 'c'
    const at = Math.min(here.at, limit(here) - 1)
    const to = shiftRange(x.range, here.axis, here.at, here.n) ?? { ...x.range, [`${a}0`]: at, [`${a}1`]: at }
    out.range = { r0: to.r0, c0: to.c0, r1: here.axis === 'row' ? Math.min(to.r1, limit(here) - 1) : to.r1, c1: Math.min(to.c1, MAX_COL - 1) }
  }
  // ---- a table that grew: its rows and columns where they are now
  if (x.grown && here) {
    const g = x.grown
    const rows = here.axis === 'row' ? shiftOwn(g.rows, here.at, here.n) : g.rows
    const cols = here.axis === 'col' ? shiftOwn(g.cols, here.at, here.n) : g.cols
    const moved = <T,>(list: T[], col: (e: T) => number, at: (e: T, col: number) => T) =>
      list.flatMap((e): T[] => {
        const to = here.axis === 'col' ? shiftIdx(col(e), here.at, here.n) : col(e)
        return to === null ? [] : [at(e, to)]
      })
    const calc = moved<Grown['calc'][number]>(g.calc, (e) => e[0], (e, c) => [c, e[1], e[2]])
    const names = moved<Grown['names'][number]>(g.names, (e) => e[0], (e, c) => [c, e[1]])
    if (rows.length || cols.length || calc.length) out.grown = { ...g, rows, cols, calc, names }
    else delete out.grown
  }
  if (out.grown) {
    // (the formulas of a table's part are rewritten as those of cells are)
    const of = (f: string | null) => (f === null ? null : rewrite(f, x.sheet))
    out.grown = { ...out.grown, calc: out.grown.calc.map(([col, prev, next]) => [col, of(prev), of(next)]) }
  }
  // ---- tables a cut took, and the columns they had
  if (x.tables) {
    const moves: TableMove[] = []
    for (const m of x.tables) {
      const next = followMove(m, c)
      if (!next) return null
      moves.push(...next)
    }
    out.tables = moves
  }
  if (x.columns && here) out.columns = x.columns.map((e) => ({ ...e, area: shiftRange(e.area, here.axis, here.at, here.n) ?? e.area }))
  // ---- formulas the change rewrote elsewhere
  if (x.others) {
    out.others = []
    for (const o of x.others) {
      if (dropped(o.sheet)) continue
      const key = shift && o.sheet === shift.path ? movedKey(o.key, shift) : o.key
      if (key !== null) out.others.push({ sheet: o.sheet, key, prev: rewrite(o.prev, o.sheet, o.key), next: rewrite(o.next, o.sheet, o.key) })
    }
  }
  // ---- a sort: rows in another order
  if (x.sort) {
    // (its rows in one block, and no new column among those it moved: else the order says nothing of what is there now)
    if (here && (here.axis === 'row' || here.n > 0) && cuts(x.range, here.axis, here.at, here.n)) return null
    if (here && !shiftRange(x.range, here.axis, here.at, here.n)) delete out.sort
    else {
      const pairs = (list: [number, string][]) =>
        list.flatMap(([k, f]): [number, string][] => {
          const key = here ? movedKey(k, here) : k
          return key === null ? [] : [[key, rewrite(f, x.sheet, k)]]
        })
      out.sort = { order: x.sort.order, before: pairs(x.sort.before), after: pairs(x.sort.after) }
    }
  }
  // ---- formats of cells
  if (x.restyle && here) {
    const keys = unpackRuns(x.restyle.keys, MAX_RESTYLED) ?? []
    const before = unpackRuns(x.restyle.before, keys.length) ?? []
    const after = unpackRuns(x.restyle.after, keys.length) ?? []
    const kept: [number[], number[], number[]] = [[], [], []]
    keys.forEach((k, i) => {
      const key = movedKey(k, here)
      if (key === null) return
      kept[0].push(key)
      kept[1].push(before[i])
      kept[2].push(after[i])
    })
    if (kept[0].length) out.restyle = { keys: packRuns(kept[0]), before: packRuns(kept[1]), after: packRuns(kept[2]) }
    else delete out.restyle
  }
  if (x.lay && here) {
    const lay = followLayout(x.lay, here)
    if (lay) out.lay = lay
    else delete out.lay
  }
  // ---- data validations
  if (x.rules) {
    out.rules = []
    for (const v of x.rules) {
      if (dropped(v.sheet)) continue
      const on = shift && v.sheet === shift.path ? shift : undefined
      const moved = (rules: DataValidation[]) => (on ? shiftValidations(rules, on.name, { axis: on.axis, at: on.at, delta: on.n, rows: on.rows }) : mapValidations(rules, (f) => rewrite(f, v.sheet)))
      const list = (rules: DataValidation[]) => (shift?.grows ?? []).reduce((all, g) => mapValidations(all, (f) => growRanges(f, g, on ? on.name : '\u0000', undefined, true)), moved(rules))
      const range = v.range && on ? shiftRange(v.range, on.axis, on.at, on.n) : v.range
      if (range === null) continue
      const [before, after] = [list(v.before), list(v.after)]
      if (JSON.stringify(before) !== JSON.stringify(after)) out.rules.push({ ...v, ...(range ? { range } : {}), before, after })
    }
    if (!out.rules.length) delete out.rules
  }
  // ---- comments the change moved
  if (x.cm) {
    const gone = new Set<string>()
    const place = (id: string, t: DocComment | null): DocComment | null => {
      const a = t?.at
      if (!a || !('sheet' in a)) return t
      if (dropped(a.sheet)) gone.add(id)
      if (!shift || a.sheet !== shift.path) return t
      const to = shiftIdx(shift.axis === 'row' ? a.r : a.c, shift.at, shift.n)
      if (to === null || to >= limit(shift)) {
        gone.add(id)
        return t
      }
      return { ...t, at: shift.axis === 'row' ? { ...a, r: to } : { ...a, c: to } }
    }
    const side = (list: [string, DocComment | null][]) => list.map(([id, t]): [string, DocComment | null] => [id, place(id, t)])
    const [before, after] = [side(x.cm.before), side(x.cm.after)]
    // (a thread whose cell is gone went with it, its replies too: nothing of them comes back)
    const stays = ([id, t]: [string, DocComment | null]) => !gone.has(id) && !(t?.parent && gone.has(t.parent))
    // (both sides of a comment or neither: a reply that went has nothing on the other side to say whose it was)
    const went = new Set([...before, ...after].filter((p) => !stays(p)).map(([id]) => id))
    out.cm = { before: before.filter(([id]) => !went.has(id)), after: after.filter(([id]) => !went.has(id)) }
    if (!out.cm.before.length && !out.cm.after.length) delete out.cm
  }
  // ---- the block a cut moved, for a cut waiting to be pasted: said only while it is still one block
  if (x.moved?.kind === 'move') {
    const m = x.moved
    let range: Range | null = m.range
    let to: Range | null = { r0: m.range.r0 + m.dr, c0: m.range.c0 + m.dc, r1: m.range.r1 + m.dr, c1: m.range.c1 + m.dc }
    if (dropped(m.from) || dropped(m.to)) range = null
    else if (shift) {
      const follow = (g: Range, path: string) => (path !== shift.path ? g : cuts(g, shift.axis, shift.at, shift.n) ? null : shiftRange(g, shift.axis, shift.at, shift.n))
      range = follow(range, m.from)
      to = follow(to, m.to)
    }
    if (range && to) out.moved = { ...m, range, dr: to.r0 - range.r0, dc: to.c0 - range.c0 }
    else delete out.moved
  }
  if (x.renamed) {
    const gone = new Set([...(c.kind === 'drop' ? c.tables : []), ...(shift?.renames?.filter((r) => r.from === null).map((r) => r.table) ?? [])])
    out.renamed = x.renamed.filter((r) => !dropped(r.sheet) && !gone.has(r.table)).map((r) => (shift && r.sheet === shift.path ? { ...r, area: shiftRange(r.area, shift.axis, shift.at, shift.n) ?? r.area } : r))
    if (!out.renamed.length) delete out.renamed
  }
  return out
}

/** where each of `values` (rows, or columns) of the sheet at `path` is after `changes`: -1 for one that is gone */
function positions(values: Iterable<number>, changes: readonly SheetChange[], path: string, axis: 'row' | 'col'): Map<number, number> {
  const was = [...new Set(values)]
  const now = Int32Array.from(was)
  for (const c of changes) {
    if (c.kind !== 'shift' || c.path !== path || c.axis !== axis) continue
    const max = limit(c)
    for (let i = 0; i < now.length; i++) {
      const v = now[i]
      if (v < c.at) continue
      const to = c.n >= 0 ? v + c.n : v < c.at - c.n ? -1 : v + c.n
      now[i] = to < max ? to : -1
    }
  }
  return new Map(was.map((v, i) => [v, now[i]]))
}

/** where the cells of `keys` of the sheet at `path` are after `changes` (null: gone) */
function mover(keys: readonly number[], changes: readonly SheetChange[], path: string): (key: number) => number | null {
  const rows = positions(keys.map((k) => Math.floor(k / MAX_COL)), changes, path, 'row')
  const cols = positions(keys.map((k) => k % MAX_COL), changes, path, 'col')
  return (key) => {
    const r = rows.get(Math.floor(key / MAX_COL))!
    const c = cols.get(key % MAX_COL)!
    return r < 0 || c < 0 ? null : r * MAX_COL + c
  }
}

/** a formula of the cell `key` of sheet `home`, as the record holds it */
interface Held {
  text: string
  home: string
  key: number
}

/**
 * The formulas after all of `changes`. Those `followsOneByOne` names are rewritten change by change: which table's
 * column one means is told by the cell it is on then.
 */
function followed(held: readonly Held[], changes: readonly SheetChange[]): string[] {
  const tables = changes.some((c) => (c.kind === 'drop' ? c.tables.length : c.kind === 'shift' && c.renames?.length))
  // (which ranges a table that grew takes along is told by the cell they are in, too)
  const grows = changes.some((c) => c.kind === 'shift' && c.grows)
  const single = held.map((h) => (grows && h.text.includes(':')) || followsOneByOne(h.text, tables))
  const together = followFormulas(held.filter((_, i) => !single[i]), changes)
  const rewriters = single.includes(true) ? changes.map(rewriter) : []
  let next = 0
  return held.map((h, i) => (single[i] ? oneByOne(h, changes, rewriters) : together[next++]))
}

function oneByOne(h: Held, changes: readonly SheetChange[], rewriters: ReturnType<typeof rewriter>[]): string {
  let { text, key } = h
  for (let i = 0; i < changes.length; i++) {
    const c = changes[i]
    text = rewriters[i](text, h.home, key)
    if (c.kind === 'shift' && c.path === h.home) key = movedKey(key, c) ?? key
  }
  return text
}

/**
 * `followRecord` after each of `changes` in turn, at the cost of the record plus the changes rather than one times the
 * other: rows, columns and references go through the changes as numbers, a formula is read and written once. What a
 * record holds little of (rules, merges, comments) goes change by change.
 */
export function followAll(x: XRec, all: readonly SheetChange[], why?: Why): XRec | null {
  const changes = relevant(x, all)
  if (changes.length < 2) return changes.length ? followRecord(x, changes[0], why) : x
  // ---- what goes change by change: the record without its cells
  const rows = x.lay?.rows
  let rest: XRec = { ...x, cells: [] }
  if (x.others) rest.others = []
  delete rest.links
  if (x.sort) rest.sort = { order: x.sort.order, before: [], after: [] }
  delete rest.restyle
  if (rows) {
    const { rows: _, ...lay } = x.lay!
    rest.lay = lay
  }
  for (const c of changes) {
    const next = step(rest, c)
    if (!next) return cannot(x, changes, why)
    rest = next
  }
  const out = rest
  // (looked at when all are made: a column inserted into a table and taken out again leaves it as it was)
  if (!holds(out)) return cannot(x, changes, why)
  const here = changes.filter((c): c is Extract<SheetChange, { kind: 'shift' }> => c.kind === 'shift' && c.path === x.sheet)
  const gone = new Set(changes.flatMap((c) => (c.kind === 'drop' ? [c.path] : [])))
  const move = mover(x.cells.map((c) => c.key), here, x.sheet)
  // ---- cells, and the formulas of all that has any
  const held: Held[] = []
  const hold = (text: string, home: string, key: number) => held.push({ text, home, key }) - 1
  const cells: { cell: XRec['cells'][number]; key: number; prev?: number; next?: number; areas: Partial<Record<'prevA' | 'nextA', Range>> }[] = []
  for (const cell of x.cells) {
    const key = move(cell.key)
    // (an array cut through while its cell was there leaves nothing of the record)
    const areas: Partial<Record<'prevA' | 'nextA', Range>> = {}
    if (cell.prevA || cell.nextA) {
      let at: number | null = cell.key
      for (const side of ['prevA', 'nextA'] as const) if (cell[side]) areas[side] = cell[side]
      for (const c of here) {
        at = movedKey(at, c)
        if (at === null) break
        for (const side of ['prevA', 'nextA'] as const) {
          const g = areas[side]
          if (!g) continue
          if (cuts(g, c.axis, c.at, c.n)) return null
          areas[side] = shiftRange(g, c.axis, c.at, c.n) ?? g
        }
      }
    }
    if (key === null) continue
    cells.push({ cell, key, areas, ...(cell.prevF !== undefined ? { prev: hold(cell.prevF, x.sheet, cell.key) } : {}), ...(cell.nextF !== undefined ? { next: hold(cell.nextF, x.sheet, cell.key) } : {}) })
  }
  const others: { sheet: string; key: number; prev: number; next: number }[] = []
  for (const o of x.others ?? []) {
    if (gone.has(o.sheet)) continue
    const key = mover([o.key], changes, o.sheet)(o.key)
    if (key !== null) others.push({ sheet: o.sheet, key, prev: hold(o.prev, o.sheet, o.key), next: hold(o.next, o.sheet, o.key) })
  }
  const sorted = (list: [number, string][]) => {
    const to = mover(list.map(([k]) => k), here, x.sheet)
    return list.flatMap(([k, f]): [number, number][] => {
      const key = to(k)
      return key === null ? [] : [[key, hold(f, x.sheet, k)]]
    })
  }
  const sort = out.sort && x.sort ? { before: sorted(x.sort.before), after: sorted(x.sort.after) } : undefined
  const now = followed(held, changes)
  out.cells = cells.map(({ cell, key, prev, next, areas }) => {
    const prevF = prev === undefined ? undefined : now[prev]
    const nextF = next === undefined ? undefined : now[next]
    // (a formula typed and not computed yet holds its own text)
    const entry = (e: XEntry | null, was: string | undefined, is: string | undefined): XEntry | null => {
      if (!e || was === undefined || e[0] !== T_STR || typeof e[1] !== 'string' || !e[1].startsWith('=')) return e
      // (a text that is another formula than the cell's: what it is after each change, not only after the last)
      if (e[1] === '=' + was) return was === is ? e : [e[0], '=' + is, e[2]]
      // (a text that is another formula than the cell's: what it is after each change, not only after the last)
      let [v, f, at] = [e, was, cell.key]
      for (const c of changes) {
        const g = rewriter(c)(f, x.sheet, at)
        if (g !== f && v[1] === '=' + f) v = [v[0], '=' + g, v[2]]
        ;[f, at] = [g, c.kind === 'shift' && c.path === x.sheet ? (movedKey(at, c) ?? at) : at]
      }
      return v
    }
    return {
      ...cell,
      key,
      prev: entry(cell.prev, cell.prevF, prevF),
      next: entry(cell.next, cell.nextF, nextF),
      ...(prevF !== undefined ? { prevF } : {}),
      ...(nextF !== undefined ? { nextF } : {}),
      ...areas,
    }
  })
  if (x.links) {
    const to = mover(x.links.map((l) => l.key), here, x.sheet)
    out.links = x.links.flatMap((l) => {
      const key = to(l.key)
      return key === null ? [] : [{ ...l, key }]
    })
  }
  if (x.others) out.others = others.map((o) => ({ ...o, prev: now[o.prev], next: now[o.next] }))
  if (out.sort && sort) out.sort = { order: out.sort.order, before: sort.before.map(([k, i]) => [k, now[i]]), after: sort.after.map(([k, i]) => [k, now[i]]) }
  // ---- formats of cells and rows, which there may be as many of as cells
  if (!here.length) {
    if (x.restyle) out.restyle = x.restyle
    if (rows) out.lay = x.lay
  } else {
    if (x.restyle) {
      const keys = unpackRuns(x.restyle.keys, MAX_RESTYLED) ?? []
      const before = unpackRuns(x.restyle.before, keys.length) ?? []
      const after = unpackRuns(x.restyle.after, keys.length) ?? []
      const to = mover(keys, here, x.sheet)
      const kept: [number[], number[], number[]] = [[], [], []]
      keys.forEach((k, i) => {
        const key = to(k)
        if (key === null) return
        kept[0].push(key)
        kept[1].push(before[i])
        kept[2].push(after[i])
      })
      if (kept[0].length) out.restyle = { keys: packRuns(kept[0]), before: packRuns(kept[1]), after: packRuns(kept[2]) }
    }
    if (rows) {
      const to = positions(rows.map((r) => r.r), here, x.sheet, 'row')
      const kept = rows.flatMap((row) => (to.get(row.r)! < 0 ? [] : [{ ...row, r: to.get(row.r)! }]))
      if (kept.length || !here.some((c) => c.axis === 'row')) out.lay = { ...out.lay, rows: kept }
    }
  }
  return left(out) ? out : null
}

/**
 * Whether something of `x` is left after `changes`, told from one cell of it. Undefined: that does not tell (follow
 * the record to see).
 */
export function lives(x: XRec, changes: readonly SheetChange[]): boolean | undefined {
  if (!changes.length) return true
  if (x.parts?.length || (x.tails?.length && !x.sort) || changes.some((c) => c.kind === 'drop' && c.path === x.sheet)) return false
  if (x.sort || x.cells.some((c) => c.prevA || c.nextA)) return undefined
  const first = x.restyle?.keys[0]
  for (const key of [x.cells[0]?.key, x.cells.at(-1)?.key, x.links?.[0]?.key, first]) {
    if (key === undefined) continue
    let at: number | null = key
    for (const c of changes) if (at !== null && c.kind === 'shift' && c.path === x.sheet) at = movedKey(at, c)
    if (at !== null) return true
  }
  return undefined
}

/** a layout delta after rows / columns of its sheet moved; undefined: nothing is left of it */
function followLayout(lay: LayoutDelta, c: Extract<SheetChange, { kind: 'shift' }>): LayoutDelta | undefined {
  const out: LayoutDelta = { ...lay }
  const { axis, at, n } = c
  if (lay.merges) {
    const merges = (list: Range[]) =>
      list.flatMap((g) => {
        // (a change of columns leaves the rows as they are)
        const rows = axis === 'row' ? limit(c) : MAX_TEXT_ROWS
        return shiftMerges([g], axis, at, n)
          .filter((m) => m.r0 < rows && m.c0 < MAX_COL)
          .map((m) => ({ ...m, r1: Math.min(m.r1, rows - 1), c1: Math.min(m.c1, MAX_COL - 1) }))
      })
    out.merges = { gone: merges(lay.merges.gone), made: merges(lay.merges.made) }
    if (!out.merges.gone.length && !out.merges.made.length) delete out.merges
  }
  if (lay.cols && axis === 'col') {
    out.cols = shiftCols(lay.cols, at, n)
    if (!out.cols.length) delete out.cols
  }
  if (lay.rows && axis === 'row') {
    out.rows = lay.rows.flatMap((row) => {
      const r = shiftIdx(row.r, at, n)
      return r === null || r >= limit(c) ? [] : [{ ...row, r }]
    })
    if (!out.rows.length) delete out.rows
  }
  if (lay.frozen) {
    out.frozen = { before: shiftPanes(lay.frozen.before, axis, at, n), after: shiftPanes(lay.frozen.after, axis, at, n) }
    if (samePanes(out.frozen.before, out.frozen.after)) delete out.frozen
  }
  if (lay.filter) {
    const state = (f: NonNullable<LayoutDelta['filter']>['before']) => (f ? shiftedFilter(f.range, f.cols, axis, at, n, axis === 'row' ? limit(c) : MAX_TEXT_ROWS) : null)
    out.filter = { before: state(lay.filter.before), after: state(lay.filter.after) }
    if (JSON.stringify(out.filter.before) === JSON.stringify(out.filter.after)) delete out.filter
  }
  return Object.keys(out).length ? out : undefined
}
