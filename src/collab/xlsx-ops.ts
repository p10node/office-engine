/** XLSX collaboration operations (shared by the main-thread adapter and the worker) + their transforms. */
import { renameSheetInFormula, shiftFormula, translateFormula } from '../core/xlsx/formula'
import type { CellInput, ClipCell, FindOptions, FmtPatch, Range, SheetOp } from '../core/xlsx/types'
import { numberSyntax } from '../core/number-input'
import type { CommentOp } from './comments'

/** sheets are addressed by part path: indexes move when sheets are added / reordered */
export type PBookOp =
  | { op: 'add'; name?: string; after?: string }
  /** `was`: the name it had where the rename was made (formulas typed meanwhile elsewhere still say it) */
  | { op: 'rename'; path: string; name: string; was?: string }
  | { op: 'delete'; path: string }
  | { op: 'move'; path: string; to: number }
  | { op: 'duplicate'; path: string }

export type XOp =
  /** `locale`: the tag numbers were typed in, for every replica to read them alike (left out: a decimal point) */
  | { t: 'set'; id: string; sheet: string; cells: CellInput[]; locale?: string }
  | { t: 'fmt'; id: string; sheet: string; range: Range; patch: FmtPatch }
  /** `name`: the sheet's name where the operation was made, for rows / columns inserted or deleted (formulas typed meanwhile elsewhere read it by that name) */
  | { t: 'sheet'; id: string; sheet: string; op: SheetOp; name?: string }
  | { t: 'replace'; id: string; sheet: string; query: string; by: string; opts?: FindOptions; at?: { r: number; c: number } }
  | { t: 'book'; id: string; op: PBookOp }
  /** sets the cells changed by op `target` back to their state before (`prev`) or after (`next`) it */
  | { t: 'revert'; id: string; target: string; which: 'prev' | 'next' }
  /** a comment set / deleted; a thread's cell moves with inserted / deleted rows and columns */
  | (CommentOp & { id: string })

export const STRUCTURAL = new Set<SheetOp['op']>(['insertRows', 'deleteRows', 'insertCols', 'deleteCols'])

export const isStructural = (o: XOp) => o.t === 'book' || (o.t === 'sheet' && STRUCTURAL.has(o.op.op))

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

function shiftRange(r: Range, axis: 'row' | 'col', at: number, n: number): Range | null {
  const s = axis === 'row' ? shiftSpan(r.r0, r.r1, at, n) : shiftSpan(r.c0, r.c1, at, n)
  if (!s) return null
  return axis === 'row' ? { ...r, r0: s[0], r1: s[1] } : { ...r, c0: s[0], c1: s[1] }
}

function shiftSheetOp(op: SheetOp, axis: 'row' | 'col', at: number, n: number): SheetOp | null {
  const span = (a: number, b: number, ax: 'row' | 'col') => (ax === axis ? shiftSpan(a, b, at, n) : ([a, b] as [number, number]))
  switch (op.op) {
    case 'insertRows':
    case 'insertCols': {
      if ((op.op === 'insertRows') !== (axis === 'row')) return op
      // concurrent insert at the same place: the one sequenced first stays first
      const x = n >= 0 ? (op.at >= at ? op.at + n : op.at) : op.at < at ? op.at : op.at < at - n ? at : op.at + n
      return x === op.at ? op : { ...op, at: x }
    }
    case 'deleteRows':
    case 'deleteCols': {
      if ((op.op === 'deleteRows') !== (axis === 'row')) return op
      const s = shiftSpan(op.at, op.at + op.n - 1, at, n)
      return s ? { ...op, at: s[0], n: s[1] - s[0] + 1 } : null
    }
    case 'merge':
    case 'unmerge':
    case 'clear':
    case 'fill': {
      const range = shiftRange(op.range, axis, at, n)
      return range ? { ...op, range } : null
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
    case 'hideRows':
    case 'hideCols': {
      const s = span(op.a, op.b, op.op === 'hideRows' ? 'row' : 'col')
      return s ? { ...op, a: s[0], b: s[1] } : null
    }
    case 'colWidth': {
      const s = span(op.c0, op.c1, 'col')
      return s ? { ...op, c0: s[0], c1: s[1] } : null
    }
    case 'rowHeight': {
      const s = span(op.r0, op.r1, 'row')
      return s ? { ...op, r0: s[0], r1: s[1] } : null
    }
    default:
      return op
  }
}

/**
 * The formulas an operation carries (typed ones, pasted ones), each rewritten by `fn`: what was typed while rows
 * moved or a sheet was renamed elsewhere reads the cells meant, where they are and as they are called now.
 */
function mapFormulas(op: XOp, fn: (f: string) => string): XOp {
  if (op.t === 'set') {
    let changed = false
    const cells = op.cells.map((c) => {
      if (c.input.length < 2 || c.input[0] !== '=') return c
      const f = fn(c.input.slice(1))
      if ('=' + f === c.input) return c
      changed = true
      return { ...c, input: '=' + f }
    })
    return changed ? { ...op, cells } : op
  }
  if (op.t === 'sheet' && op.op.op === 'paste') {
    let changed = false
    const cells = op.op.cells.map((row) =>
      row.map((cell): ClipCell => {
        if (!cell || cell[3] === undefined) return cell
        const f = fn(cell[3])
        if (f === cell[3]) return cell
        changed = true
        return [cell[0], cell[1], cell[2], f]
      }),
    )
    return changed ? { ...op, op: { ...op.op, cells } } : op
  }
  return op
}

/**
 * `op` after a sort that moved the rows of `range` as `order` says (row i of the range now holds the row that was
 * `order[i]`): what it writes to a cell of one of those rows goes where the row went, a formula it types reading the
 * cells it read. Typed at the same moment as the sort, it was meant for the row, not for the place.
 */
function overSort(op: XOp, range: Range, order: number[]): XOp {
  if (order.length !== range.r1 - range.r0 + 1) return op
  let to: number[] | undefined
  const row = (r: number, c0: number, c1 = c0) => {
    if (r < range.r0 || r > range.r1 || c0 < range.c0 || c1 > range.c1) return r
    if (!to) {
      to = new Array<number>(order.length)
      for (let i = 0; i < order.length; i++) to[order[i]] = i
    }
    return range.r0 + (to[r - range.r0] ?? r - range.r0)
  }
  if (op.t === 'set') {
    let changed = false
    const cells = op.cells.map((c) => {
      const r = row(c.r, c.c)
      if (r === c.r) return c
      changed = true
      const input = c.input.length > 1 && c.input[0] === '=' ? '=' + translateFormula(c.input.slice(1), r - c.r, 0) : c.input
      return { ...c, r, input }
    })
    return changed ? { ...op, cells } : op
  }
  if (op.t === 'fmt' && op.range.r0 === op.range.r1) {
    const r = row(op.range.r0, op.range.c0, op.range.c1)
    return r === op.range.r0 ? op : { ...op, range: { ...op.range, r0: r, r1: r } }
  }
  if (op.t === 'replace' && op.at) {
    const r = row(op.at.r, op.at.c)
    return r === op.at.r ? op : { ...op, at: { ...op.at, r } }
  }
  return op
}

const refilters = (o: SheetOp) => o.op === 'filter' || o.op === 'filterBy' || o.op === 'sort'

/** `op` adjusted to apply after `prior` (deterministic) */
export function transformX(op: XOp, prior: XOp): XOp | null {
  if (op.t === 'comment') return transformComment(op, prior)
  // The rows a filter hid where it was made are not those of both filters, nor of the rows sorted: every replica works them
  // out from the cells.
  if (prior.t === 'sheet' && refilters(prior.op) && op.t === 'sheet' && op.sheet === prior.sheet && op.op.op === 'filterBy' && op.op.hidden) {
    const { hidden: _h, ...rest } = op.op
    op = { ...op, op: rest }
  }
  if (prior.t === 'sheet' && prior.op.op === 'sort' && prior.op.order && 'sheet' in op && op.sheet === prior.sheet) return overSort(op, prior.op.range, prior.op.order)
  if (prior.t === 'book') {
    if (prior.op.op === 'delete' && 'sheet' in op && op.sheet === prior.op.path) return null
    if (prior.op.op === 'rename' && prior.op.was !== undefined) {
      const { was, name } = prior.op
      return mapFormulas(op, (f) => renameSheetInFormula(f, was, name))
    }
    return op
  }
  if (prior.t !== 'sheet' || !STRUCTURAL.has(prior.op.op) || !('sheet' in op)) return op
  const p = prior.op as { op: string; at: number; n: number }
  const axis = p.op.endsWith('Rows') ? 'row' : 'col'
  const n = p.op.startsWith('insert') ? p.n : -p.n
  if (op.sheet !== prior.sheet) {
    // on another sheet: its formulas that read the sheet by name follow the rows / columns that moved there
    const name = prior.name
    return name === undefined ? op : mapFormulas(op, (f) => shiftFormula(f, { sheet: name, formulaSheet: '\u0000', axis, at: p.at, delta: n }))
  }
  // on the sheet itself: the references without a sheet too
  op = mapFormulas(op, (f) => shiftFormula(f, prior.name === undefined ? { axis, at: p.at, delta: n } : { sheet: prior.name, formulaSheet: prior.name, axis, at: p.at, delta: n }))
  switch (op.t) {
    case 'set': {
      const cells: CellInput[] = []
      for (const c of op.cells) {
        const x = shiftIdx(axis === 'row' ? c.r : c.c, p.at, n)
        if (x !== null) cells.push(axis === 'row' ? { ...c, r: x } : { ...c, c: x })
      }
      return cells.length ? { ...op, cells } : null
    }
    case 'fmt': {
      const range = shiftRange(op.range, axis, p.at, n)
      return range ? { ...op, range } : null
    }
    case 'sheet': {
      const next = shiftSheetOp(op.op, axis, p.at, n)
      return next === op.op ? op : next ? { ...op, op: next } : null
    }
    case 'replace': {
      if (!op.at) return op
      const x = shiftIdx(axis === 'row' ? op.at.r : op.at.c, p.at, n)
      return x === null ? null : { ...op, at: axis === 'row' ? { ...op.at, r: x } : { ...op.at, c: x } }
    }
  }
  return op
}

/** a comment op after `prior`: its cell moved by inserted / deleted rows and columns; dropped with its cell or sheet */
function transformComment(op: Extract<XOp, { t: 'comment' }>, prior: XOp): XOp | null {
  const at = op.c?.at
  if (!at || !('sheet' in at)) return op
  if (prior.t === 'book') return prior.op.op === 'delete' && prior.op.path === at.sheet ? null : op
  if (prior.t !== 'sheet' || !STRUCTURAL.has(prior.op.op) || prior.sheet !== at.sheet) return op
  const p = prior.op as { op: string; at: number; n: number }
  const row = p.op.endsWith('Rows')
  const x = shiftIdx(row ? at.r : at.c, p.at, p.op.startsWith('insert') ? p.n : -p.n)
  if (x === null) return null
  if (x === (row ? at.r : at.c)) return op
  return { ...op, c: { ...op.c!, at: row ? { ...at, r: x } : { ...at, c: x } } }
}

// ---------------------------------------------------------------- footprint (for conflict detection)

const ALL: Range = { r0: 0, c0: 0, r1: Number.MAX_SAFE_INTEGER, c1: Number.MAX_SAFE_INTEGER }

/** a cell edit that enters text with line breaks: the cell is set to wrap (derived style) and its row grows */
const multiline = (op: XOp) => op.t === 'set' && op.cells.some((c) => c.input.includes('\n'))

/** a cell edit that may give its cell a number format (derived style): a date or a percentage typed into a cell without one */
const formats = (op: XOp) => {
  if (op.t !== 'set') return false
  // in a locale: its percent sign, and a number grouped by its separator (1.234, 1 234, 12,34,567)
  const s = op.locale ? numberSyntax(op.locale) : undefined
  const local = (input: string) => !!s && (s.percent.some((p) => input.includes(p)) || s.group.some((g) => input.includes(g)))
  return op.cells.some((c) => /^\s*[=+@-]|[$€£¥₫₩₹₽₱฿%]|^\s*\d{1,3}(,\d{3})+|^\s*\d{1,4}[-/]\d{1,2}[-/]\d{1,4}/.test(c.input) || local(c.input))
}

export function footprint(op: XOp): { sheet: string; range: Range } | null {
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
      return { sheet: op.sheet, range: multiline(op) ? { ...ALL, r0, r1 } : { r0, c0, r1, c1 } }
    }
    case 'fmt':
      return { sheet: op.sheet, range: op.range }
    case 'replace':
      return { sheet: op.sheet, range: op.at ? { r0: op.at.r, c0: op.at.c, r1: op.at.r, c1: op.at.c } : ALL }
    case 'sheet': {
      const o = op.op
      // (a filter operation shows and hides rows of the sheet's filter, wherever it is: the whole sheet)
      if ('range' in o && o.range && o.op !== 'filter') return { sheet: op.sheet, range: o.range }
      if (o.op === 'hideRows') return { sheet: op.sheet, range: { ...ALL, r0: o.a, r1: o.b } }
      if (o.op === 'hideCols') return { sheet: op.sheet, range: { ...ALL, c0: o.a, c1: o.b } }
      if (o.op === 'colWidth') return { sheet: op.sheet, range: { ...ALL, c0: o.c0, c1: o.c1 } }
      if (o.op === 'rowHeight') return { sheet: op.sheet, range: { ...ALL, r0: o.r0, r1: o.r1 } }
      return { sheet: op.sheet, range: ALL }
    }
    default:
      return null
  }
}

const overlap = (a: Range, b: Range) => a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1

/** whether remote ops interact with pending local ones (→ rebase) */
export function conflictsX(pending: XOp[], remote: XOp[]): boolean {
  if (remote.some((o) => isStructural(o) || o.t === 'revert')) return true
  // the same comment set on both sides: the one sequenced first is applied first everywhere
  const cids = new Set(pending.flatMap((o) => (o.t === 'comment' ? [o.cid] : [])))
  if (remote.some((o) => o.t === 'comment' && cids.has(o.cid))) return true
  if (pending.some((o) => o.t === 'revert' || isStructural(o))) return true
  // derived styles are appended to one table: keep its order identical everywhere
  const styles = (o: XOp) => (o.t === 'fmt' && o.patch.xf === undefined && !o.patch.clear) || multiline(o) || formats(o)
  if (pending.some(styles) && remote.some(styles)) return true
  const fp = remote.map(footprint)
  return pending.some((p) => {
    const a = footprint(p)
    return !!a && fp.some((b) => !!b && b.sheet === a.sheet && overlap(a.range, b.range))
  })
}
