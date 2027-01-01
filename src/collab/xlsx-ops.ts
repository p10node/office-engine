/** XLSX collaboration operations (shared by the main-thread adapter and the worker) + their transforms. */
import { columnRenamer, growRanges, renameSheetInFormula, shiftFormula, sortedFormula, type GrowOp } from '../core/xlsx/formula'
import { outerEdges } from '../core/xlsx/borders'
import type { CellInput, ClipCell, FindOptions, Range, Relocation, SetOptions, SheetOp, SkipRows } from '../core/xlsx/types'
import { MAX_COL, MAX_TEXT_ROWS } from '../core/xlsx/limits'
import { isRuns, rowsFrom } from '../core/xlsx/filtered'
import { blockSize, carryCut, cutBlock, cutFrom, lineRow, mappedClip, pasteCut, pendingCut } from '../core/xlsx/clip'
import type { EnterOptions, FmtPatchX, HeaderRename, XRec } from '../core/xlsx/editor'
import { numberSyntax } from '../core/number-input'
import { findLinks } from '../core/url'
import type { CommentOp } from './comments'
import { cuts, followPeer, followRecord, readableRecord, shiftIdx, shiftRange, shiftSpan, type SheetChange } from './xlsx-record'

/**
 * Records kept per site (the ones a shared undo can still name). Undo and redo take the last 200 ops of the one who
 * made them, so 300 of a site are never short; records are not kept by the order they were made *here*: that order
 * differs between replicas (an op that commuted with a remote one was applied before it here and after it there), and
 * with it which record a global limit drops, so a shared revert was applied by one replica and skipped by another.
 * The ops of one site are applied in the order of their ids everywhere, so the last `MAX_RECS` of each are the same
 * on every replica.
 */
export const MAX_RECS = 300

export { shiftIdx, shiftSpan }

/** sheets are addressed by part path: indexes move when sheets are added / reordered */
export type PBookOp =
  | { op: 'add'; name?: string; after?: string }
  /** `was`: the name it had where the rename was made (formulas typed meanwhile elsewhere still say it) */
  | { op: 'rename'; path: string; name: string; was?: string }
  | { op: 'delete'; path: string }
  | { op: 'move'; path: string; to: number }
  | { op: 'hide'; path: string; hidden: boolean }
  | { op: 'duplicate'; path: string }

/**
 * `renamed`: the operation wrote header cells of tables where it was made, which name these columns (`from` as `to`:
 * the name stayed). Formulas typed meanwhile elsewhere still say the old names (see `transformX`).
 */
export type XOp = Operation & { renamed?: HeaderRename[]; did?: Did }

/**
 * What a change of the sheet list or of rows / columns found where it was applied, and does not say itself: the name the
 * sheet went by (`to`: a rename, the one it has now; `order` and `tables`: a sheet deleted, the sheets' names before and
 * the tables it held; `rows`: rows moved in a sheet longer than Excel's, its `rowLimit`). Written on the operation by
 * every copy that applies it (see `changeOf`). `kept`: rows were deleted but for the first, which a table emptied
 * keeps (see `XlsxEditResult.keptRow`). `grows`: the tables that took the rows inserted in at their end, with the ranges
 * over their columns (see `XlsxEditResult.grows`).
 */
export interface Did {
  name: string
  to?: string
  order?: string[]
  tables?: string[]
  rows?: number
  kept?: boolean
  grows?: GrowOp[]
}

/** the rows / columns an insert or delete made come or go: where, and how many */
export function shiftOf(op: Extract<XOp, { t: 'sheet' }>): { at: number; n: number } {
  const o = op.op as { at: number; n: number }
  // (a peer may send anything: such an operation is refused by every copy, so nothing moves by it)
  if (![o.at, o.n].every((x) => Number.isSafeInteger(x) && x >= 0)) return { at: 0, n: 0 }
  return op.did?.kept === true ? { at: o.at + 1, n: o.n - 1 } : o
}

type Operation =
  /**
   * Each cell says what it was read as where it was typed (`CellInput.read`), and every replica applies that. `locale`
   * and `year` are what it was typed with: they decide nothing for a cell that carries its reading; a cell without one
   * is read with `locale` as versions before did. `validate`, `around` (see `SetOptions`): to be checked here before it is shared, never sent.
   * `ordered`: a part of a file imported. The copy that sends it applies it, as the others do, once the hub has ordered
   * it: each part goes in a message of its own, and until then its cells follow the rows and columns others change.
   */
  | { t: 'set'; id: string; sheet: string; cells: CellInput[]; locale?: string; year?: number; validate?: boolean; around?: boolean; grow?: boolean; ordered?: true }
  /**
   * `patch.style`: a paint-format op names its format as content (see `XfSpec`); `patch.xf` is what versions before sent, an index of the sender's table.
   * `patch.skip` (as `skip` of `replace` and of a `clear`, `fill` or `paste`): the rows a filter hid where it was made, which every copy leaves as they are
   */
  | { t: 'fmt'; id: string; sheet: string; range: Range; patch: FmtPatchX }
  /** `name`: the sheet's name where the operation was made, for rows / columns inserted or deleted (formulas typed meanwhile elsewhere read it by that name) */
  | {
      t: 'sheet'
      id: string
      sheet: string
      op: SheetOp
      name?: string
      /**
       * Never sent: this op takes back the rows / columns op of that id (or makes it again), which still waits for the
       * hub's order. It is of the same rows, wherever that one puts them, and nothing moves it until then.
       */
      after?: string
      /** Never sent: this op takes back an insert, and only if nothing was entered in its rows / columns since. */
      ifEmpty?: true
    }
  | { t: 'replace'; id: string; sheet: string; query: string; by: string; opts?: FindOptions; at?: { r: number; c: number }; skip?: SkipRows }
  | { t: 'book'; id: string; op: PBookOp }
  /**
   * Sets the cells changed by op `target` back to their state before (`prev`) or after (`next`) it. `rec`: what
   * `target` changed, as content, said by the copy that takes it back: a copy that joined after `target` (from a
   * snapshot) holds no record of it, and does what the others do. Null: the copy that takes it back holds no record
   * of it, and nothing is taken back anywhere. Without it (an operation from before it was sent) each copy looks its
   * own record up.
   * `follows`: `rec` is moved past rows, columns and sheets changed meanwhile (see `followRecord`). One without it (from
   * before revision 12) is dropped by them, as it was then. `block`: `target` wrote its cells as one block (a paste, a
   * fill, a sort).
   */
  | { t: 'revert'; id: string; target: string; which: 'prev' | 'next'; rec?: XRec | null; follows?: true; block?: true; peers?: Peer[]; move?: Move }
  /** a comment set / deleted; a thread's cell moves with inserted / deleted rows and columns */
  | (CommentOp & { id: string })

/**
 * Of another operation of the same step, what tells whether a change of rows, columns or sheets made at the same moment
 * leaves it to be taken back: with it, one that cannot be takes the whole step along (`need`: also one whose sheet went,
 * as the clear of cells cut, without which they would be nowhere).
 */
export interface Peer {
  rec: XRec
  block?: true
  need?: true
  /** of cells cut and pasted: which of the two it is (`rec` holds its cells then), and the operation that takes it back */
  move?: Move
  op?: string
}

/** of a step that cut cells and pasted them: the operation that cleared them, or the one that pasted them */
export type Move = 'cut' | 'paste'

export const STRUCTURAL = new Set<SheetOp['op']>(['insertRows', 'deleteRows', 'insertCols', 'deleteCols'])

export const isStructural = (o: XOp) => o.t === 'book' || (o.t === 'sheet' && STRUCTURAL.has(o.op.op))

// ---------------------------------------------------------------- index shifting

/**
 * where an insert at `at` goes after `n` items were inserted (n > 0) or deleted (n < 0) at `p`: an insert at the same place
 * goes after the one before it, one into deleted items goes where they were
 */
export function shiftInsert(at: number, p: number, n: number): number {
  return n >= 0 ? (at >= p ? at + n : at) : at < p ? at : at < p - n ? p : at + n
}

/** the rows left out, where they are after rows were inserted or deleted; the same list when none of them moved */
function shiftSkip(skip: SkipRows, at: number, n: number): SkipRows {
  // (a peer sent something else in its place: the editor leaves it aside too)
  if (!isRuns(skip, MAX_TEXT_ROWS)) return skip
  const out = skip.flatMap(([a, b]) => {
    const s = shiftSpan(a, b, at, n)
    return s ? [s] : []
  })
  return out.length === skip.length && out.every((s, i) => s[0] === skip[i][0] && s[1] === skip[i][1]) ? skip : out
}

function shiftSheetOp(op: SheetOp, axis: 'row' | 'col', at: number, n: number): SheetOp | null {
  const span = (a: number, b: number, ax: 'row' | 'col') => (ax === axis ? shiftSpan(a, b, at, n) : ([a, b] as [number, number]))
  switch (op.op) {
    case 'insertRows':
    case 'insertCols': {
      if ((op.op === 'insertRows') !== (axis === 'row')) return op
      // concurrent insert at the same place: the one sequenced first stays first
      const x = shiftInsert(op.at, at, n)
      return x === op.at ? op : { ...op, at: x }
    }
    case 'deleteRows':
    case 'deleteCols': {
      if ((op.op === 'deleteRows') !== (axis === 'row')) return op
      const s = shiftSpan(op.at, op.at + op.n - 1, at, n)
      return s ? { ...op, at: s[0], n: s[1] - s[0] + 1 } : null
    }
    case 'clear':
    case 'merge':
    case 'unmerge':
    case 'link':
    case 'validate': {
      const range = shiftRange(op.range, axis, at, n)
      if (!range) return null
      return op.op === 'clear' && op.cut ? { ...op, range, cut: shiftRange(op.cut, axis, at, n) ?? range } : { ...op, range }
    }
    case 'fill': {
      const range = shiftRange(op.range, axis, at, n)
      if (!range) return null
      if (!op.src) return { ...op, range }
      // a series is extrapolated from its source: with every source row gone there is nothing left to continue
      const src = shiftRange(op.src, axis, at, n)
      return src ? { ...op, range, src } : null
    }
    case 'paste': {
      // the cells go where their top left cell went (they keep their shape)
      const r = axis === 'row' ? shiftIdx(op.range.r0, at, n) : op.range.r0
      const c = axis === 'col' ? shiftIdx(op.range.c0, at, n) : op.range.c0
      if (r === null || c === null) return null
      if (r === op.range.r0 && c === op.range.c0) return op
      return { ...op, range: { r0: r, c0: c, r1: r + (op.range.r1 - op.range.r0), c1: c + (op.range.c1 - op.range.c0) } }
    }
    case 'sort': {
      const range = shiftRange(op.range, axis, at, n)
      if (!range) return null
      const col = axis === 'col' ? shiftIdx(op.col, at, n) : op.col
      if (col === null) return null
      // the order it carries is of the rows it had: with rows added or taken inside the range it is sorted again
      const order = op.order && range.r1 - range.r0 === op.range.r1 - op.range.r0 ? op.order : undefined
      return { ...op, range, col, order }
    }
    case 'filter': {
      if (!op.range) return op
      const range = shiftRange(op.range, axis, at, n)
      // (without its header row it is no filter)
      if (!range || (axis === 'row' && n < 0 && op.range.r0 >= at && op.range.r0 < at - n)) return null
      return { ...op, range }
    }
    case 'filterBy': {
      const col = axis === 'col' ? shiftIdx(op.col, at, n) : op.col
      if (col === null) return null
      // the rows it says to hide are counted in the filter as it was: with rows added or taken, the cells say which
      const { hidden: _h, ...rest } = op
      return axis === 'row' ? { ...rest, col } : { ...op, col }
    }
    case 'table': {
      const down = op.down && (axis === 'row' ? shiftSpan(op.down[0], op.down[1], at, n) : op.down)
      const right = op.right && (axis === 'col' ? shiftSpan(op.right[0], op.right[1], at, n) : op.right)
      const rows = op.rows && (axis === 'row' ? shiftSpan(op.rows[0], op.rows[1], at, n) : op.rows)
      const x = op.calc && shiftIdx(axis === 'row' ? op.calc.r : op.calc.c, at, n)
      const calc = op.calc && x !== null ? { ...op.calc, [axis === 'row' ? 'r' : 'c']: x } : undefined
      const { down: _d, right: _g, rows: _r, calc: _c, ...rest } = op
      return down || right || rows || calc ? { ...rest, ...(down ? { down } : {}), ...(right ? { right } : {}), ...(rows ? { rows } : {}), ...(calc ? { calc } : {}) } : null
    }
    case 'outline': {
      const axis = op.axis === 'rows' ? 'row' : 'col'
      const moved = (runs: [number, number][]) => runs.flatMap(([a, b]) => { const s = span(a, b, axis); return s ? [s] : [] })
      const marks = op.marks.flatMap(([i, on]): [number, boolean][] => { const s = span(i, i, axis); return s ? [[s[0], on]] : [] })
      const next = { ...op, hide: moved(op.hide), show: moved(op.show), marks }
      return next.hide.length || next.show.length || marks.length ? next : null
    }
    case 'hideRows':
    case 'hideCols': {
      const s = span(op.a, op.b, op.op === 'hideRows' ? 'row' : 'col')
      return s ? { ...op, a: s[0], b: s[1] } : null
    }
    case 'colWidth': {
      const s = span(op.c0, op.c1, 'col')
      return s ? { ...op, c0: s[0], c1: s[1] } : null
    }
    case 'widen': {
      const cols = op.cols.flatMap(({ c, px }) => {
        const s = span(c, c, 'col')
        return s ? [{ c: s[0], px }] : []
      })
      return cols.length ? { ...op, cols } : null
    }
    case 'rowHeight': {
      const s = span(op.r0, op.r1, 'row')
      return s ? { ...op, r0: s[0], r1: s[1] } : null
    }
    case 'rowHeights': {
      const rows = op.rows.flatMap(([r0, r1, px]): [number, number, number][] => {
        const s = span(r0, r1, 'row')
        return s ? [[s[0], s[1], px]] : []
      })
      return rows.length ? { ...op, rows } : null
    }
    default:
      return op
  }
}

/**
 * The formulas an operation carries (typed ones, pasted ones), each rewritten by `fn`: what was typed while rows
 * moved or a sheet was renamed elsewhere reads the cells meant, where they are and as they are called now.
 */
function mapFormulas(op: XOp, fn: (f: string, r?: number, c?: number) => string): XOp {
  if (op.t === 'set') {
    let changed = false
    const cells = op.cells.map((c) => {
      if (!isFormula(c)) return c
      const f = fn(c.input.slice(1), c.r, c.c)
      if ('=' + f === c.input) return c
      changed = true
      return { ...c, input: '=' + f }
    })
    return changed ? { ...op, cells } : op
  }
  if (op.t === 'sheet' && op.op.op === 'paste') {
    let changed = false
    const { r0, c0 } = op.op.range
    // (the rows its lines go to: around those a filter hid)
    const to = isRuns(op.op.skip, MAX_TEXT_ROWS) && !op.op.moved && !op.op.kept ? rowsFrom(r0, op.op.cells.length, op.op.skip) : undefined
    const cells = op.op.cells.map((row, i) =>
      row.map((cell, j): ClipCell => {
        const out = mappedClip(cell, (f) => fn(f, to?.[i] ?? r0 + i, c0 + j))
        if (out !== cell) changed = true
        return out
      }),
    )
    return changed ? { ...op, op: { ...op.op, cells } } : op
  }
  if (op.t === 'sheet' && op.op.op === 'table' && typeof op.op.calc?.f === 'string') {
    const { r, c, f, ...rest } = op.op.calc
    const g = fn(f, r, c)
    return g === f ? op : { ...op, op: { ...op.op, calc: { r, c, f: g, ...rest } } }
  }
  // the cells a list names
  if (op.t === 'sheet' && op.op.op === 'validate' && op.op.rule?.source !== undefined) {
    const source = fn(op.op.rule.source.replace(/^\s*=/, ''))
    return source === op.op.rule.source ? op : { ...op, op: { ...op.op, rule: { ...op.op.rule, source } } }
  }
  // the place in the workbook a link leads to
  if (op.t === 'sheet' && op.op.op === 'link' && typeof op.op.link?.at === 'string') {
    const at = fn(op.op.link.at)
    return at === op.op.link.at ? op : { ...op, op: { ...op.op, link: { ...op.op.link, at } } }
  }
  return op
}

/** where row `r` goes when the rows of `range` are sorted as `order` says (a cell outside the range, or `c0..c1` not inside its columns, stays) */
function sortedRow(range: Range, order: number[]): (r: number, c0: number, c1?: number) => number {
  let to: number[] | undefined
  return (r, c0, c1 = c0) => {
    if (r < range.r0 || r > range.r1 || c0 < range.c0 || c1 > range.c1) return r
    if (!to) {
      to = new Array<number>(order.length)
      for (let i = 0; i < order.length; i++) to[order[i]] = i
    }
    return range.r0 + (to[r - range.r0] ?? r - range.r0)
  }
}

/**
 * `op` after a sort that moved the rows of `range` as `order` says (row i of the range now holds the row that was
 * `order[i]`): what it writes to a cell of one of those rows goes where the row went, a formula it types reading the
 * cells it read. Typed at the same moment as the sort, it was meant for the row, not for the place.
 */
function overSort(op: XOp, range: Range, order: number[], name?: string): XOp {
  if (order.length !== range.r1 - range.r0 + 1) return op
  const row = sortedRow(range, order)
  if (op.t === 'set') {
    let changed = false
    const cells = op.cells.map((c) => {
      const r = row(c.r, c.c)
      if (r === c.r) return c
      changed = true
      const input = isFormula(c) ? '=' + sortedFormula(c.input.slice(1), r - c.r, name) : c.input
      return { ...c, r, input }
    })
    return changed ? { ...op, cells } : op
  }
  if (op.t === 'fmt' && op.range.r0 === op.range.r1) {
    const r = row(op.range.r0, op.range.c0, op.range.c1)
    return r === op.range.r0 ? op : { ...op, range: { ...op.range, r0: r, r1: r } }
  }
  if (op.t === 'sheet' && op.op.op === 'link' && op.op.range.r0 === op.op.range.r1) {
    const g = op.op.range
    const r = row(g.r0, g.c0, g.c1)
    return r === g.r0 ? op : { ...op, op: { ...op.op, range: { ...g, r0: r, r1: r } } }
  }
  if (op.t === 'replace' && op.at) {
    const r = row(op.at.r, op.at.c)
    return r === op.at.r ? op : { ...op, at: { ...op.at, r } }
  }
  return op
}

const refilters = (o: SheetOp) => o.op === 'filter' || o.op === 'filterBy' || o.op === 'sort'

/** how an operation changes where cells are (undefined: it moves none) */
function relocationOf(o: XOp): Relocation | undefined {
  if (o.t === 'book') return o.op.op === 'delete' ? { kind: 'drop', sheet: o.op.path } : undefined
  if (o.t !== 'sheet') return undefined
  const op = o.op
  if (STRUCTURAL.has(op.op)) {
    const p = { op: op.op, ...shiftOf(o) }
    return { kind: 'shift', sheet: o.sheet, axis: p.op.endsWith('Rows') ? 'row' : 'col', at: p.at, n: p.op.startsWith('insert') ? p.n : -p.n }
  }
  if (op.op === 'sort') return { kind: 'sort', sheet: o.sheet, range: op.range }
  const cut = cutRange(o)
  return cut && (cut.dr || cut.dc || cut.sheet !== o.sheet) ? { kind: 'move', from: cut.sheet, to: o.sheet, range: cut.range, dr: cut.dr, dc: cut.dc, over: true } : undefined
}

/**
 * A cut and paste after `prior` moved cells by `change`: its block and formulas carried along as those of a cut
 * waiting to be pasted are (`carryCut`); where that ends the move, the cells go in as they were cut.
 */
function followCutOf(o: Extract<XOp, { t: 'sheet' }>, op: Extract<SheetOp, { op: 'paste' }>, prior: XOp, change: Relocation): XOp | null {
  const cut = cutRange(o)
  if (!cut) return o
  let range = op.range
  if (change.kind === 'shift' && change.sheet === o.sheet) {
    const moved = shiftSheetOp(op, change.axis, change.at, change.n)
    if (!moved) return null
    range = (moved as typeof op).range
  }
  // (an op that does not say its sheet's name: a stand-in, which only references without a sheet go by)
  const said = prior.t === 'sheet' ? prior.name : undefined
  const name = op.from.name ?? (prior.t === 'sheet' && prior.sheet === cut.sheet ? said : undefined) ?? '?'
  const nameOf = (path: string) => (prior.t === 'sheet' && path === prior.sheet ? said : undefined)
  const at = carryCut({ ...pendingCut(op.cells, cut.sheet, name, op.from.r0, op.from.c0), ...(op.from.names !== undefined ? { names: op.from.names } : {}) }, change, nameOf)
  if (at.at) {
    const cells = pasteCut(at, at.at, at.name)
    const { sheet, r0, c0 } = at.at
    // (the same op where nothing of it changed: nothing to apply again then)
    if (range === op.range && sheet === cut.sheet && r0 === op.from.r0 && c0 === op.from.c0 && cells.every((row, i) => row.every((x, j) => x?.[3] === op.cells[i][j]?.[3] && x?.[5]?.link?.at === op.cells[i][j]?.[5]?.link?.at))) return o
    return { ...o, op: { ...op, range, cells, from: { ...op.from, sheet, r0, c0, ...(op.from.name !== undefined ? { name: at.name } : {}), ...(at.names !== undefined ? { names: at.names } : {}) } } }
  }
  const { moved: _, ...plain } = op
  const names = at.names ?? (at.sheet === op.from.sheet ? undefined : at.sheet)
  // (a name no sheet has stands for the sheet pasted on, where that is not the one cut from)
  return { ...o, op: { ...plain, range, cells: pasteCut(at, range, o.sheet === cut.sheet ? at.name : '?'), ...(names !== undefined ? { from: { ...op.from, names } } : {}), kept: true } }
}

/** the columns `op` renamed; none where a peer sent something else in their place */
function renamesOf(op: XOp): HeaderRename[] {
  const text = (v: unknown) => v === null || typeof v === 'string'
  const known = (x: HeaderRename) => !!x && typeof x.table === 'string' && text(x.from) && text(x.to) && typeof x.sheet === 'string' && !!x.area && [x.area.r0, x.area.c0, x.area.r1, x.area.c1].every(Number.isInteger)
  return Array.isArray(op.renamed) && Array.from(op.renamed).every(known) ? op.renamed : []
}

/**
 * `op` after `prior` renamed columns of tables: the formulas it types name them as they are called now (the same as
 * for a sheet renamed meanwhile), and a column it renames again is renamed from that name. `seen`: `op` came first, and
 * a column renamed again after it has the later name: its own rename of that column is no more.
 */
function overColumns(op: XOp, renamed: HeaderRename[], seen?: boolean): XOp {
  const rename = columnRenamer(renamed)
  const on = 'sheet' in op ? op.sheet : undefined
  const next = mapFormulas(op, (f, r, c) => rename(f, renamed.find((x) => x.sheet === on && r! >= x.area.r0 && r! <= x.area.r1 && c! >= x.area.c0 && c! <= x.area.c1)?.table))
  const own = renamesOf(next)
  if (!own.length) return next
  const became = new Map(renamed.map((x) => [`${x.table}\n${x.from}`, x.to]))
  if (seen) return { ...next, renamed: own.filter((x) => !became.has(`${x.table}\n${x.from}`)) }
  return { ...next, renamed: own.map((x) => ({ ...x, from: became.get(`${x.table}\n${x.from}`) ?? x.from })) }
}

/** the structural change `op` made, as what was recorded before it follows it (undefined: it moved nothing, or did nothing) */
export function changeOf(op: XOp): SheetChange | undefined {
  const did = op.did
  const names = (v: unknown): v is string[] => Array.isArray(v) && Array.from(v).every((x) => typeof x === 'string')
  // (every copy writes it on the operation it applies; what a peer sent in its place is not that)
  if (!did || typeof did.name !== 'string') return undefined
  if (op.t === 'sheet' && STRUCTURAL.has(op.op.op)) {
    const o = { op: op.op.op, ...shiftOf(op) }
    if (!Number.isInteger(o.at) || !Number.isInteger(o.n)) return undefined
    return { kind: 'shift', path: op.sheet, name: did.name, axis: o.op.endsWith('Rows') ? 'row' : 'col', at: o.at, n: o.op.startsWith('insert') ? o.n : -o.n, renames: renamesOf(op), ...(did.rows === MAX_TEXT_ROWS ? { rows: MAX_TEXT_ROWS } : {}), ...(did.grows?.length ? { grows: did.grows } : {}) }
  }
  if (op.t !== 'book') return undefined
  if (op.op.op === 'rename' && typeof did.to === 'string') return { kind: 'rename', path: op.op.path, name: did.name, to: did.to }
  if (op.op.op === 'delete' && names(did.order) && names(did.tables)) return { kind: 'drop', path: op.op.path, name: did.name, order: did.order, tables: did.tables }
  return undefined
}

/**
 * An operation taking another back, after a change of rows, columns or sheets made at the same moment: what it takes
 * back is where that change put it. A block written as one (a paste, a fill, a sort), cut through by the change, is not:
 * its cells may be where the block went in whole rather than where its record would move to, and it is left.
 */
function transformRevert(op: Extract<XOp, { t: 'revert' }>, prior: XOp): XOp | null {
  if (!op.follows) return null
  const change = changeOf(prior)
  if (!change || op.rec === undefined || op.rec === null) return op
  if (!readableRecord(op.rec)) return null
  const cutThrough = (x: XRec, block: boolean | undefined) => !!block && change.kind === 'shift' && change.path === x.sheet && cuts(x.range, change.axis, change.at, change.n)
  if (cutThrough(op.rec, op.block)) return null
  const rec = followRecord(op.rec, change)
  if (!rec) return null
  if (op.peers === undefined) return { ...op, rec }
  if (!Array.isArray(op.peers)) return null
  const peers: Peer[] = []
  for (const p of op.peers) {
    if (!p || !readableRecord(p.rec) || cutThrough(p.rec, p.block)) return null
    const next = followPeer(p.rec, change)
    if (next === 'stuck' || (next === 'gone' && p.need)) return null
    if (next !== 'gone') peers.push({ ...p, rec: next })
  }
  return { ...op, rec, peers }
}

/** `op` adjusted to apply after `prior` (deterministic) */
export function transformX(op: XOp, prior: XOp, seen?: boolean): XOp | null {
  if (op.t === 'comment') return transformComment(op, prior)
  if (op.t === 'sheet' && op.after !== undefined) {
    if (prior.t !== 'sheet' || prior.id !== op.after) return op
    const { after: _, ...rest } = op
    const { at, n } = prior.op as { at: number; n: number }
    return { ...rest, op: { ...op.op, at, n } as SheetOp }
  }
  if (op.t === 'revert' && isStructural(prior)) return transformRevert(op, prior)
  if (prior.renamed) op = overColumns(op, renamesOf(prior), seen)
  // The rows a filter hid where it was made are not those of both filters, nor of the rows sorted: every replica works them
  // out from the cells.
  if (prior.t === 'sheet' && refilters(prior.op) && op.t === 'sheet' && op.sheet === prior.sheet && op.op.op === 'filterBy' && op.op.hidden) {
    const { hidden: _h, ...rest } = op.op
    op = { ...op, op: rest }
  }
  // the block a cut is to move is where `prior` put it (the same rule as for a cut waiting to be pasted: `carryCut`)
  const change = relocationOf(prior)
  if (change && op.t === 'sheet' && op.op.op === 'paste' && op.op.moved && !(change.kind === 'drop' && change.sheet === op.sheet)) return followCutOf(op, op.op, prior, change)
  if (prior.t === 'sheet' && prior.op.op === 'sort' && prior.op.order && 'sheet' in op && op.sheet === prior.sheet) return overSort(op, prior.op.range, prior.op.order, prior.name)
  if (prior.t === 'book') {
    if (prior.op.op === 'delete') {
      // What was asked of the sheet is asked of nothing: a sheet added since may have its file name. (A sheet added
      // after it is still added: only its place was said by it.)
      const gone = prior.op.path
      if (('sheet' in op && op.sheet === gone) || (op.t === 'book' && op.op.op !== 'add' && op.op.path === gone)) return null
    }
    if (prior.op.op === 'rename' && prior.op.was !== undefined) {
      const { was, name } = prior.op
      // (a cut says the name of the sheet it is from)
      if (op.t === 'sheet' && op.op.op === 'paste' && op.op.from.name === was) op = { ...op, op: { ...op.op, from: { ...op.op.from, name } } }
      return mapFormulas(op, (f) => renameSheetInFormula(f, was, name))
    }
    return op
  }
  if (prior.t !== 'sheet' || !STRUCTURAL.has(prior.op.op) || !('sheet' in op)) return op
  const p = { op: prior.op.op, ...shiftOf(prior) }
  const axis = p.op.endsWith('Rows') ? 'row' : 'col'
  const n = p.op.startsWith('insert') ? p.n : -p.n
  // (the ranges over a table that took the rows in, see `Did.grows`)
  const grown = (f: string, home: string, r?: number, c?: number) => (prior.did?.grows ?? []).reduce((g, x) => growRanges(g, x, home, r === undefined || c === undefined ? undefined : { r, c }), f)
  if (op.sheet !== prior.sheet) {
    // on another sheet: its formulas that read the sheet by name follow the rows / columns that moved there
    const name = prior.name
    return name === undefined ? op : mapFormulas(op, (f) => grown(shiftFormula(f, { sheet: name, formulaSheet: '\u0000', axis, at: p.at, delta: n }), '\u0000'))
  }
  // on the sheet itself: the tables whose columns it renames are where the rows / columns left them
  if (op.renamed) op = { ...op, renamed: renamesOf(op).map((x) => ({ ...x, area: shiftRange(x.area, axis, p.at, n) ?? x.area })) }
  // the references without a sheet too
  op = mapFormulas(op, (f, r, c) =>
    grown(shiftFormula(f, prior.name === undefined ? { axis, at: p.at, delta: n } : { sheet: prior.name, formulaSheet: prior.name, axis, at: p.at, delta: n }), prior.did?.name ?? '', r === undefined ? r : (shiftIdx(r, p.at, n) ?? r), c),
  )
  switch (op.t) {
    case 'set': {
      const cells: CellInput[] = []
      for (const c of op.cells) {
        const x = shiftIdx(axis === 'row' ? c.r : c.c, p.at, n)
        // (pushed past the last column: dropped, as the insert drops what is there. Where the rows of the sheet end is
        // known where the operation is applied: a cell past the last one is dropped there)
        if (x !== null && x < (axis === 'row' ? MAX_TEXT_ROWS : MAX_COL)) cells.push(axis === 'row' ? { ...c, r: x } : { ...c, c: x })
      }
      return cells.length ? { ...op, cells } : null
    }
    case 'fmt': {
      const range = shiftRange(op.range, axis, p.at, n)
      const skip = op.patch.skip
      return range ? { ...op, range, ...(skip && axis === 'row' ? { patch: { ...op.patch, skip: shiftSkip(skip, p.at, n) } } : {}) } : null
    }
    case 'sheet': {
      let next = shiftSheetOp(op.op, axis, p.at, n)
      if (next && axis === 'row' && 'skip' in next && next.skip) {
        const skip = shiftSkip(next.skip, p.at, n)
        if (skip !== next.skip) next = { ...next, skip }
      }
      return next === op.op ? op : next ? { ...op, op: next } : null
    }
    case 'replace': {
      if (op.skip && axis === 'row') op = { ...op, skip: shiftSkip(op.skip, p.at, n) }
      if (!op.at) return op
      const x = shiftIdx(axis === 'row' ? op.at.r : op.at.c, p.at, n)
      return x === null ? null : { ...op, at: axis === 'row' ? { ...op.at, r: x } : { ...op.at, c: x } }
    }
  }
  return op
}

/** the cells a cut and paste took, and where it put their top left one */
function cutRange(o: Extract<XOp, { t: 'sheet' }>): { sheet: string; range: Range; dr: number; dc: number } | undefined {
  const op = o.op
  if (op.op !== 'paste' || !op.moved || !op.from) return undefined
  // (the cells carried: what is past them, `size` or not, was not taken)
  const range = cutFrom(op)
  if (range.r1 < range.r0 || range.c1 < range.c0) return undefined
  return { sheet: op.from.sheet, range, dr: op.range.r0 - range.r0, dc: op.range.c0 - range.c0 }
}

/** where cell `at` went with the cells of the cut and paste `o` (undefined: it was not among them) */
function movedTo(o: Extract<XOp, { t: 'sheet' }>, at: { sheet: string; r: number; c: number }) {
  const cut = cutRange(o)
  if (!cut || cut.sheet !== at.sheet) return undefined
  const g = cut.range
  if (at.r < g.r0 || at.r > g.r1 || at.c < g.c0 || at.c > g.c1) return undefined
  return { ...at, sheet: o.sheet, r: at.r + cut.dr, c: at.c + cut.dc }
}

/** a comment op after `prior`: its cell moved by inserted / deleted rows and columns; dropped with its cell or sheet */
function transformComment(op: Extract<XOp, { t: 'comment' }>, prior: XOp): XOp | null {
  const at = op.c?.at
  if (!at || !('sheet' in at)) return op
  if (prior.t === 'book') return prior.op.op === 'delete' && prior.op.path === at.sheet ? null : op
  // cells cut and pasted take their threads with them: a comment set meanwhile was meant for the thread
  if (prior.t === 'sheet' && prior.op.op === 'paste' && prior.op.moved) {
    const to = movedTo(prior, at)
    return to ? { ...op, c: { ...op.c!, at: to } } : op
  }
  // a sort moves the threads of its cells with their rows (the editor does): a comment set meanwhile was meant for the thread
  if (prior.t === 'sheet' && prior.op.op === 'sort' && prior.op.order && prior.sheet === at.sheet) {
    const { range, order } = prior.op
    if (order.length !== range.r1 - range.r0 + 1) return op
    const r = sortedRow(range, order)(at.r, at.c)
    return r === at.r ? op : { ...op, c: { ...op.c!, at: { ...at, r } } }
  }
  if (prior.t !== 'sheet' || !STRUCTURAL.has(prior.op.op) || prior.sheet !== at.sheet) return op
  const p = { op: prior.op.op, ...shiftOf(prior) }
  const row = p.op.endsWith('Rows')
  const x = shiftIdx(row ? at.r : at.c, p.at, p.op.startsWith('insert') ? p.n : -p.n)
  if (x === null) return null
  if (x === (row ? at.r : at.c)) return op
  return { ...op, c: { ...op.c!, at: row ? { ...at, r: x } : { ...at, c: x } } }
}

/** how a cell edit is read where it was typed (`year`: left out, not typed by a person, see `SetOptions.year`) */
export const readOptions = (op: Extract<XOp, { t: 'set' }>): SetOptions => ({ ...(op.locale ? { locale: op.locale } : {}), year: op.year ?? 0 })

/** how a shared cell edit is applied: as its cells say they were read; a cell that says nothing, as before */
export const setOptions = (op: Extract<XOp, { t: 'set' }>): EnterOptions => ({ ...(op.locale ? { locale: op.locale } : {}), given: true })

/** whether an input of a cell edit is a formula: what its reading says, where it has one ("=x" may be text) */
const isFormula = (c: CellInput) => c.input.length > 1 && c.input[0] === '=' && (c.read === undefined || c.read[0] === 'f')

// ---------------------------------------------------------------- footprint (for conflict detection)

const ALL: Range = { r0: 0, c0: 0, r1: Number.MAX_SAFE_INTEGER, c1: Number.MAX_SAFE_INTEGER }

/** a cell edit that enters text with line breaks: the cell is set to wrap (derived style) and its row grows */
const multiline = (op: XOp) => op.t === 'set' && op.cells.some((c) => c.input.includes('\n'))

/** whether a cell typed may become a link of its own (`CellInput.link`) */
const address = (c: CellInput) => c.link === true && typeof c.input === 'string' && findLinks(c.input, 1).length > 0

/** a cell edit that may give its cell a number format (derived style): a date or a percentage typed into a cell without one */
const formats = (op: XOp) => {
  if (op.t !== 'set') return false
  // in a locale: its percent sign, and a number grouped by its separator (1.234, 1 234, 12,34,567)
  const s = op.locale ? numberSyntax(op.locale) : undefined
  const local = (input: string) => !!s && (s.percent.some((p) => input.includes(p)) || s.group.some((g) => input.includes(g)))
  const pattern = (input: string) => /^\s*[=+@-]|[$€£¥₫₩₹₽₱฿%]|^\s*\d{1,3}(,\d{3})+|^\s*\d{1,4}[-/]\d{1,2}[-/]\d{1,4}/.test(input) || local(input)
  // what a cell says it was read as tells: a number given a format, the mark of an apostrophe put on or taken off, a
  // formula given the format of what it reads. (The patterns stay beside it, for the cells that say nothing.)
  const says = (c: CellInput) => (c.read?.[0] === 'n' && !!c.read[2]) || c.read?.[0] === "'" || (c.read?.[0] === 'f' && !!c.fmt) || c.unquote === true || address(c)
  return op.cells.some((c) => says(c) || pattern(c.input))
}

export interface Foot {
  sheet: string
  range: Range
}

/**
 * Everything an operation reads or writes, as one place per sheet it touches: two operations whose places do not meet
 * give the same document in either order, and are not rebased over each other (see `conflictsX`). A place too small
 * would let two that do not commute pass; one too large costs a rebase only.
 */
export function footprints(op: XOp): Foot[] {
  switch (op.t) {
    case 'set': {
      let r0 = Infinity
      let c0 = Infinity
      let r1 = -1
      let c1 = -1
      for (const c of op.cells) {
        r0 = Math.min(r0, c.r)
        c0 = Math.min(c0, c.c)
        r1 = Math.max(r1, c.r)
        c1 = Math.max(c1, c.c)
      }
      // text with line breaks grows its row
      return [{ sheet: op.sheet, range: multiline(op) ? { ...ALL, r0, r1 } : { r0, c0, r1, c1 } }]
    }
    case 'fmt':
      // (lines on its outer edges are set on the cells beside it too, and along the side of a merged one there)
      return [{ sheet: op.sheet, range: Object.keys(outerEdges(op.patch)).length ? ALL : op.range }]
    case 'replace':
      return [{ sheet: op.sheet, range: op.at ? { r0: op.at.r, c0: op.at.c, r1: op.at.r, c1: op.at.c } : ALL }]
    case 'sheet': {
      const o = op.op
      // (it reads the cells beside its table, and whole columns of it)
      if (o.op === 'table') return [{ sheet: op.sheet, range: ALL }]
      if (o.op === 'paste') {
        // the cells it writes are those it carries, wherever its `range` says (a host may give a corner only); a cut one
        // also clears nothing itself, but its source is part of it, and the formulas it rewrites are told apart in `conflictsX`
        // (with the empty cells past those it carries: what they are pasted on goes too)
        const { h, w } = blockSize(o.cells, o.size, o.range.r0, o.range.c0, MAX_TEXT_ROWS)
        // (and past its rows where it goes around the ones a filter hid)
        const last = isRuns(o.skip, MAX_TEXT_ROWS) && o.skip.length && h ? lineRow(o.range.r0, h - 1, o.skip, MAX_TEXT_ROWS) : o.range.r0 + h - 1
        const dest: Range = { r0: o.range.r0, c0: o.range.c0, r1: Math.max(o.range.r1, last), c1: Math.max(o.range.c1, o.range.c0 + w - 1) }
        const out: Foot[] = [{ sheet: op.sheet, range: dest }]
        // (the cells cleared where they were: those carried, see `cutFrom`)
        // (and the empty ones at their end: a table that holds something there does not go)
        const g = o.moved && o.from ? cutBlock(o) : undefined
        if (g) out.push({ sheet: o.from.sheet, range: { ...g, r1: Math.max(g.r0, g.r1), c1: Math.max(g.c0, g.c1) } })
        return out
      }
      // (it reads its key column, which may lie outside the cells it moves)
      if (o.op === 'sort') return [{ sheet: op.sheet, range: { ...o.range, c0: Math.min(o.range.c0, o.col), c1: Math.max(o.range.c1, o.col) } }]
      // (it takes apart the merged cells it meets, past its own cells: where a link is put, a text is cleared or rows are sorted follows them)
      if (o.op === 'merge' || o.op === 'unmerge') return [{ sheet: op.sheet, range: ALL }]
      // (a filter operation shows and hides rows of the sheet's filter, wherever it is: the whole sheet)
      if ('range' in o && o.range && o.op !== 'filter') return [{ sheet: op.sheet, range: o.range }]
      if (o.op === 'hideRows') return [{ sheet: op.sheet, range: { ...ALL, r0: o.a, r1: o.b } }]
      if (o.op === 'hideCols') return [{ sheet: op.sheet, range: { ...ALL, c0: o.a, c1: o.b } }]
      if (o.op === 'colWidth') return [{ sheet: op.sheet, range: { ...ALL, c0: o.c0, c1: o.c1 } }]
      if (o.op === 'widen') return o.cols.map(({ c }) => ({ sheet: op.sheet, range: { ...ALL, c0: c, c1: c } }))
      if (o.op === 'rowHeight') return [{ sheet: op.sheet, range: { ...ALL, r0: o.r0, r1: o.r1 } }]
      if (o.op === 'rowHeights') return o.rows.map(([r0, r1]) => ({ sheet: op.sheet, range: { ...ALL, r0, r1 } }))
      return [{ sheet: op.sheet, range: ALL }]
    }
    default:
      return []
  }
}

/** the first place of `footprints` (null: the operation reads and writes no cells) */
export function footprint(op: XOp): Foot | null {
  return footprints(op)[0] ?? null
}

/** a cut and pasted block: every formula of the workbook that reads the cells cut is rewritten to read them where they went */
const cut = (o: XOp) => o.t === 'sheet' && o.op.op === 'paste' && !!o.op.moved

/**
 * An operation that writes formulas, or moves them, wherever they are read: what a cut and paste rewrites in them
 * goes before or after, with another result (the formula typed while the cells were cut reads them where they were
 * or where they went).
 */
const formulas = (o: XOp) => (o.t === 'set' && o.cells.some(isFormula)) || o.t === 'replace' || (o.t === 'sheet' && (o.op.op === 'paste' || o.op.op === 'fill' || o.op.op === 'sort' || o.op.op === 'table'))

/** what gives cells other content, or a table other names: what any formula may read */
export const writesCells = (o: XOp) => o.t === 'set' || o.t === 'replace' || (o.t === 'sheet' && ['paste', 'fill', 'clear', 'sort', 'merge', 'table'].includes(o.op.op))

/** whether one of `ops` may be over what a formula fills that another of them brings: no document has it yet */
export const bringsFormula = (ops: XOp[]) => ops.length > 1 && ops.some((o) => (o.t === 'set' && o.cells.some(isFormula)) || (o.t === 'sheet' && o.op.op === 'paste' && o.op.cells.some((row) => row.some((c) => typeof c?.[3] === 'string'))))

/** a comment set on a cell that a sort or a cut and paste of the pending / remote ops moves */
const commentMoved = (o: XOp, p: XOp) => {
  if (o.t !== 'comment' || p.t !== 'sheet') return false
  const at = o.c?.at
  if (!at || !('sheet' in at)) return false
  if (p.op.op === 'paste') return !!movedTo(p, at)
  if (p.op.op !== 'sort') return false
  const g = p.op.range
  return at.sheet === p.sheet && at.r >= g.r0 && at.r <= g.r1 && at.c >= g.c0 && at.c <= g.c1
}

export const overlap = (a: Range, b: Range) => a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1

/**
 * A filter or a sort that does not say its rows (there are too many to say), or a group opened where a filter may keep some shut: they are worked out from the cells where
 * it is applied, also from those of other sheets its formulas read.
 */
const fromCells = (o: XOp) => o.t === 'sheet' && ((o.op.op === 'filterBy' && !o.op.hidden) || (o.op.op === 'sort' && !o.op.order) || (o.op.op === 'outline' && o.op.axis === 'rows' && o.op.show.length > 0))

/**
 * An edit of a selection that names no runs of rows to leave out. The editors of this revision always name them (none
 * where nothing was hidden); one of a peer that sent something else in their place does not. Each copy then leaves out
 * the rows hidden when it applies it, so a filter on the other side goes before or after it, the same for all.
 */
const byFilter = (o: XOp) =>
  o.t === 'fmt' ? !isRuns(o.patch.skip, MAX_TEXT_ROWS) : o.t === 'replace' ? !isRuns(o.skip, MAX_TEXT_ROWS) : o.t === 'sheet' && (o.op.op === 'fill' || o.op.op === 'link' || (o.op.op === 'clear' && !o.op.hidden) || (o.op.op === 'paste' && !o.op.moved && !o.op.kept)) && !isRuns(o.op.skip, MAX_TEXT_ROWS)

/** what changes which rows the filter hides */
const hides = (o: XOp) => o.t === 'sheet' && (o.op.op === 'filter' || o.op.op === 'filterBy' || o.op.op === 'hideRows' || o.op.op === 'outline' || o.op.op === 'sort')

/** whether remote ops interact with pending local ones (→ rebase) */
export function conflictsX(pending: XOp[], remote: XOp[]): boolean {
  if (remote.some((o) => isStructural(o) || o.t === 'revert')) return true
  // the same cells everywhere: those the room has, without what is typed here and not sequenced yet
  if (pending.some(fromCells) || remote.some(fromCells)) return true
  // a fold remembers which rows it found hidden: before or after another change of that, it remembers other ones
  const folds = (o: XOp) => o.t === 'sheet' && o.op.op === 'outline' && o.op.axis === 'rows'
  if ((pending.some(folds) && remote.some(hides)) || (remote.some(folds) && pending.some(hides))) return true
  if ((pending.some(byFilter) && remote.some(hides)) || (remote.some(byFilter) && pending.some(hides))) return true
  // Comments set on both sides: the one sequenced first is applied first everywhere. Not only the same comment set
  // twice: a cell holds one thread, and a thread set on a cell that has one answers it (`XlsxComments.place`), so which
  // of two threads set on one cell is the thread and which the answer is the order they are applied in.
  if (pending.some((o) => o.t === 'comment') && remote.some((o) => o.t === 'comment')) return true
  // A sort moves the threads of its rows (a cut and paste those of its cells), and is taken back with them: a comment
  // set or deleted on the other side (which may be one of those threads: a deletion does not say where it was) is applied
  // in the hub's order too.
  const sorts = (o: XOp) => (o.t === 'sheet' && o.op.op === 'sort') || cut(o)
  if ((pending.some(sorts) && remote.some((o) => o.t === 'comment')) || (remote.some(sorts) && pending.some((o) => o.t === 'comment'))) return true
  if (pending.some((o) => o.t === 'revert' || isStructural(o))) return true
  // derived styles are appended to one table: keep its order identical everywhere (a paint format that carries its
  // format as content may append it too: it is adopted into each table; so may a merge, whose value brings its format)
  const styles = (o: XOp) =>
    (o.t === 'fmt' && !o.patch.clear && (o.patch.xf === undefined || o.patch.style !== undefined)) || (o.t === 'sheet' && (o.op.op === 'link' || o.op.op === 'merge' || (o.op.op === 'paste' && !!o.op.styles))) || multiline(o) || formats(o)
  if (pending.some(styles) && remote.some(styles)) return true
  // Links put in are none where the sheet has no room for them by then: what brings or takes links on the other side
  // goes before or after them, the same for all. (Not asked of the sheet: a cut and paste is of two.)
  const links = (o: XOp) => (o.t === 'sheet' && o.op.op === 'link') || (o.t === 'set' && o.cells.some(address))
  const counts = (o: XOp) =>
    o.t === 'replace' || (o.t === 'set' && o.cells.some((c) => c.input === '' || address({ ...c, link: true }))) || (o.t === 'sheet' && ['link', 'clear', 'fill', 'paste', 'merge', 'sort'].includes(o.op.op))
  if ((pending.some(links) && remote.some(counts)) || (remote.some(links) && pending.some(counts))) return true
  // The rules of a sheet (data validations) are one list, in order (a cell takes the first rule that has it), and a
  // rule some of whose cells a change takes is cut in pieces: two changes of the rules of one sheet give the same list
  // only in one order, even on cells apart (a rule put on B1 and one on B3, the rule A1:C3 had there cut in other
  // pieces). The one the hub sequenced first is applied first everywhere.
  // (a sort moves them with their rows: it changes the list too)
  const ruled = (o: XOp) => (o.t === 'sheet' && (o.op.op === 'validate' || o.op.op === 'sort') ? [o.sheet] : [])
  const rules = new Set(pending.flatMap(ruled))
  if (rules.size && remote.some((o) => ruled(o).some((s) => rules.has(s)))) return true
  // a cut and paste rewrites formulas outside its cells, and moves the rules of cells (data validations): whatever
  // writes formulas or rules on the other side meets it
  const meetsCut = (o: XOp) => cut(o) || formulas(o) || (o.t === 'sheet' && o.op.op === 'validate')
  if ((pending.some(cut) && remote.some(meetsCut)) || (remote.some(cut) && pending.some(meetsCut))) return true
  // a sort moves the threads of comments with their rows: a comment set on one of them is placed where the sort found it
  if (pending.some((p) => remote.some((r) => commentMoved(r, p)))) return true
  // A header cell written is a column renamed: all that names it follows (formulas typed on the other side, on any
  // cell), and which of two columns typed alike keeps the name is the order they are applied in.
  const headers = (o: XOp) => o.renamed !== undefined || (o.t === 'sheet' && o.op.op === 'table')
  const names = (o: XOp) => headers(o) || formulas(o) || (o.t === 'sheet' && o.op.op === 'validate')
  // (what a remote op renames is known once it is applied: a header edit waiting here meets every write of cells)
  const writes = (o: XOp) => o.t === 'set' || o.t === 'replace' || o.t === 'sheet'
  if ((pending.some(headers) && remote.some(writes)) || (remote.some(headers) && pending.some(names))) return true
  // A formula that may say how the workbook reads the dates in formulas does so when it is the first with such dates:
  // any write of cells on the other side may be of another, or take the last one away.
  const orders = (o: XOp) => o.t === 'set' && o.cells.some((c) => c.read?.[0] === 'f' && c.read[1] !== undefined)
  if ((pending.some(orders) && remote.some(writes)) || (remote.some(orders) && pending.some(writes))) return true
  const fp = remote.flatMap(footprints)
  return pending.some((p) => footprints(p).some((a) => fp.some((b) => b.sheet === a.sheet && overlap(a.range, b.range))))
}
