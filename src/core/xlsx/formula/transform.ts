/** Formula text rewriting (fill/copy, row/col insert/delete, sheet rename) and dependency extraction. */
import { excelArity, MACRO_NAMES } from './excel-names'
import { bracketed, inBrackets, isLoose } from './structured'
import { tokenize, type Token } from './lexer'
import { parseFormula, type Ast, type WrittenOut } from './parser'
import { fmtRef, normalizeRef, quotePrefix, quoteSheet, refInBounds, sameSheet, THIS_BOOK, type RefAddr } from './refs'
import { MAX_COL, MAX_REF_ROW, MAX_ROW, type CellRef, type RangeRef } from './types'

/** a formula that is one already: what it calls was asked about when it was entered or read */
export const ANY_NAME = () => true

/** Re-emit `text`, replacing tokens for which `map` returns a string. Unlexable text is returned unchanged. */
function rewrite(text: string, map: (t: Token) => string | undefined): string {
  const lead = text.startsWith('=') ? '=' : ''
  const src = text.slice(lead.length)
  let toks: Token[]
  try {
    toks = tokenize(src)
  } catch {
    return text
  }
  let out = lead
  let pos = 0
  for (const t of toks) {
    const rep = map(t)
    if (rep === undefined) continue
    out += src.slice(pos, t.s) + rep
    pos = t.e
  }
  return out + src.slice(pos)
}

const refError = (t: Token & { t: 'ref' }) => (t.ref.sheet === undefined ? '' : `${t.sheetText ?? quoteSheet(t.ref.sheet)}!`) + '#REF!'

/** row / column `at` of a sheet, one past an end of it counted on from the other end */
const roundRow = (at: number) => (at + MAX_ROW + 1) % (MAX_ROW + 1)
const roundCol = (at: number) => (at + MAX_COL + 1) % (MAX_COL + 1)

/** `round`: what would leave the sheet goes round to its other end */
function translateRef(t: Token & { t: 'ref' }, dr: number, dc: number, round = false): string {
  const a: RefAddr = { ...t.ref }
  if (a.kind !== 'cols') {
    if (!a.ar0) a.r0 += dr
    if (!a.ar1) a.r1 += dr
  }
  if (a.kind !== 'rows') {
    if (!a.ac0) a.c0 += dc
    if (!a.ac1) a.c1 += dc
  }
  if (round && t.ref.r1 <= MAX_ROW) [a.r0, a.c0, a.r1, a.c1] = [roundRow(a.r0), roundCol(a.c0), roundRow(a.r1), roundCol(a.c1)]
  // (a reference past Excel's last row, to a row of a large text file, may move on past it)
  if (!refInBounds(a, t.ref.r1 > MAX_ROW ? MAX_REF_ROW : MAX_ROW)) return refError(t)
  return fmtRef(normalizeRef(a), t.sheetText)
}

/** Copy/fill: shift relative parts of every reference by (dr, dc). Out-of-sheet results become #REF!. */
export function translateFormula(text: string, dr: number, dc: number): string {
  if (!dr && !dc) return text
  return rewrite(text, (t) => (t.t === 'ref' ? translateRef(t, dr, dc) : undefined))
}

/**
 * The formula of a rule (conditional format, validation) as the cell (dr, dc) on from the one it is written for reads
 * it. What would leave the sheet goes round to its other end, as in Excel: "greater than the cell above" of `A1:A10`
 * is `A1>A1048576`, which `A2` reads as `A2>A1`.
 */
export function translateRule(text: string, dr: number, dc: number): string {
  if (!dr && !dc) return text
  return rewrite(text, (t) => (t.t === 'ref' ? translateRef(t, dr, dc, true) : undefined))
}

/**
 * A formula written for the cell at row `r`, column `c` as a defined name says it, for cell A1: what is above it or
 * left of it goes round the edge of the sheet (see `movedBy`).
 */
export function nameFrom(text: string, r: number, c: number): string {
  const row = (at: number, fixed: boolean) => (fixed ? at : roundRow(at - r))
  const col = (at: number, fixed: boolean) => (fixed ? at : roundCol(at - c))
  return rewrite(text, (t) => {
    if (t.t !== 'ref') return undefined
    const a = t.ref
    return fmtRef({ ...a, r0: row(a.r0, a.ar0), c0: col(a.c0, a.ac0), r1: row(a.r1, a.ar1), c1: col(a.c1, a.ac1) }, t.sheetText)
  })
}

/**
 * `translateFormula` of one text by many offsets (the cells of a shared formula): the text is read once.
 * Unlexable text is returned unchanged, as there. `round`: `translateRule`, for the cells of a rule.
 */
export function translator(text: string, round = false): (dr: number, dc: number) => string {
  const lead = text.startsWith('=') ? '=' : ''
  const src = text.slice(lead.length)
  let refs: (Token & { t: 'ref' })[]
  try {
    refs = tokenize(src).filter((t): t is Token & { t: 'ref' } => t.t === 'ref')
  } catch {
    return () => text
  }
  // the text between the references, kept as it is
  const between: string[] = []
  let pos = 0
  for (const t of refs) {
    between.push(src.slice(pos, t.s))
    pos = t.e
  }
  const tail = src.slice(pos)
  return (dr, dc) => {
    if (!dr && !dc) return text
    let out = lead
    for (let i = 0; i < refs.length; i++) out += between[i] + translateRef(refs[i], dr, dc, round)
    return out + tail
  }
}

/**
 * A formula after a sort took its cell `dr` rows on: as a copy of it, but, as in Excel, what it reads of another sheet
 * stays what it is. `home`: its own sheet, which it may name.
 */
export function sortedFormula(text: string, dr: number, home?: string): string {
  if (!dr) return text
  return rewrite(text, (t) => (t.t !== 'ref' || (t.ref.sheet !== undefined && !(home !== undefined && sameSheet(t.ref.sheet, home))) ? undefined : translateRef(t, dr, 0)))
}

/** New [lo, hi] after inserting (delta>0) / deleting (delta<0) at `at`; null when entirely deleted. */
function shiftSpan(lo: number, hi: number, at: number, delta: number, max: number): [number, number] | null {
  if (delta > 0) {
    if (lo >= at) lo += delta
    if (hi >= at) hi += delta
    if (lo > max) return null
    return [lo, Math.min(hi, max)]
  }
  const n = -delta
  const end = at + n
  if (hi < at) return [lo, hi]
  if (lo >= end) return [lo - n, hi - n]
  if (lo >= at && hi < end) return null
  return [lo < at ? lo : at, hi >= end ? hi - n : at - 1]
}

export interface ShiftOp {
  /** sheet whose rows/cols change (undefined: the formula's own sheet) */
  sheet?: string
  /** sheet the formula lives on (unqualified refs belong to it; undefined: same as `sheet`) */
  formulaSheet?: string
  axis: 'row' | 'col'
  /** 0-based index of the first inserted/deleted row/col */
  at: number
  /** >0 insert count, <0 delete count */
  delta: number
  /** the `rowLimit` of the sheet that moved, where it is not Excel's: a reference moved past the last of Excel's stays one */
  rows?: number
  /**
   * only the fixed (`$`) rows / columns follow: the formula of cells that are no more, whose relative references are
   * distances from where those were
   */
  fixed?: boolean
}

/** whether the sheet that moved holds more rows than Excel's */
const longSheet = (op: { rows?: number }) => (op.rows ?? 0) > MAX_ROW + 1

/** a reference after rows / columns moved: null when all it read is gone, undefined when it reads as before */
function shiftRef(ref: RefAddr, axis: 'row' | 'col', at: number, delta: number, long: boolean, fixed?: boolean): RefAddr | null | undefined {
  if (axis === 'row' ? ref.kind === 'cols' : ref.kind === 'rows') return undefined
  const a: RefAddr = { ...ref }
  if (axis === 'row') {
    const s = shiftSpan(a.r0, a.r1, at, delta, long || a.r1 > MAX_ROW ? MAX_REF_ROW : MAX_ROW)
    if (!s) return fixed && !a.ar0 && !a.ar1 ? undefined : null
    ;[a.r0, a.r1] = fixed ? [a.ar0 ? s[0] : a.r0, a.ar1 ? s[1] : a.r1] : s
  } else {
    const s = shiftSpan(a.c0, a.c1, at, delta, MAX_COL)
    if (!s) return fixed && !a.ac0 && !a.ac1 ? undefined : null
    ;[a.c0, a.c1] = fixed ? [a.ac0 ? s[0] : a.c0, a.ac1 ? s[1] : a.c1] : s
  }
  return a.r0 === ref.r0 && a.r1 === ref.r1 && a.c0 === ref.c0 && a.c1 === ref.c1 ? undefined : a
}

/**
 * `shiftFormula` for the text of a defined name: its relative parts say how far from the cell that uses it, which
 * rows and columns inserted or deleted do not change (see `movedBy`); only the `$` parts follow the cells.
 */
export function shiftName(text: string, op: ShiftOp): string {
  if (!op.delta) return text
  return rewrite(text, (t) => {
    if (t.t !== 'ref' || t.ref.sheet === undefined || op.sheet === undefined || !sameSheet(t.ref.sheet, op.sheet)) return undefined
    const [f0, f1] = op.axis === 'row' ? [t.ref.ar0, t.ref.ar1] : [t.ref.ac0, t.ref.ac1]
    if (!f0 && !f1) return undefined
    const a = shiftRef(t.ref, op.axis, op.at, op.delta, longSheet(op))
    if (!a) return a === null ? refError(t) : undefined
    if (op.axis === 'row') [a.r0, a.r1] = [f0 ? a.r0 : t.ref.r0, f1 ? a.r1 : t.ref.r1]
    else [a.c0, a.c1] = [f0 ? a.c0 : t.ref.c0, f1 ? a.c1 : t.ref.c1]
    return fmtRef(a, t.sheetText)
  })
}

/** Rewrite references after inserting/deleting rows or columns. */
export function shiftFormula(text: string, op: ShiftOp): string {
  if (!op.delta) return text
  const affects = (refSheet: string | undefined): boolean => {
    if (op.sheet === undefined) return refSheet === undefined || (op.formulaSheet !== undefined && sameSheet(refSheet, op.formulaSheet))
    const s = refSheet ?? op.formulaSheet
    return s === undefined || sameSheet(s, op.sheet)
  }
  return rewrite(text, (t) => {
    if (t.t !== 'ref' || !affects(t.ref.sheet)) return undefined
    const a = shiftRef(t.ref, op.axis, op.at, op.delta, longSheet(op), op.fixed)
    return a === undefined ? undefined : a === null ? refError(t) : fmtRef(a, t.sheetText)
  })
}

/**
 * `shiftFormula` through many changes one after another, the text read once. `fixed(k)`: whether only the `$` parts
 * follow the `k`th of them.
 */
export function shiftFormulaBy(text: string, ops: readonly ShiftOp[], fixed: (k: number) => boolean | undefined): string {
  return rewrite(text, (t) => {
    if (t.t !== 'ref') return undefined
    let a = t.ref
    // (as `shiftRef`, on numbers: the reference is made once, after the last of them)
    let { r0, c0, r1, c1 } = a
    let changed = false
    for (let k = 0; k < ops.length; k++) {
      const { axis, at, delta, sheet, formulaSheet } = ops[k]
      const row = axis === 'row'
      // (all of it before the place: as it was)
      if (!delta || (row ? r1 < at || a.kind === 'cols' : c1 < at || a.kind === 'rows')) continue
      const of = a.sheet ?? formulaSheet
      if (of !== undefined && of !== sheet && !sameSheet(of, sheet!)) continue
      const lo = row ? r0 : c0
      const hi = row ? r1 : c1
      const s = shiftSpan(lo, hi, at, delta, !row ? MAX_COL : hi > MAX_ROW || longSheet(ops[k]) ? MAX_REF_ROW : MAX_ROW)
      const only = fixed(k)
      const [absLo, absHi] = row ? [a.ar0, a.ar1] : [a.ac0, a.ac1]
      if (!s) {
        if (only && !absLo && !absHi) continue
        return refError(t)
      }
      const from = only && !absLo ? lo : s[0]
      const to = only && !absHi ? hi : s[1]
      if (from === lo && to === hi) continue
      changed = true
      if (row) [r0, r1] = [from, to]
      else [c0, c1] = [from, to]
      // (only its `$` end followed, past the other one: the ends in order, each with its `$`, as the text would be read)
      if (from > to) ({ r0, c0, r1, c1 } = a = normalizeRef({ ...a, r0, c0, r1, c1 }))
    }
    return changed ? fmtRef({ ...a, r0, c0, r1, c1 }, t.sheetText) : undefined
  })
}

/** the last row of a table's data is another one: the table took rows in at its end (`to` > `from`), or gave them back */
export interface GrowOp {
  sheet: string
  /** the row of its header cells (without one, as `first`), its first row of data, its columns */
  r0: number
  first: number
  c0: number
  c1: number
  /** the last row of its data before and after */
  from: number
  to: number
}

/**
 * Rewrite the ranges that take in whole columns of a table (its data, with or without the header) after the table took
 * rows in at its end: they end where it ends, as in Excel. A single cell, a range over part of the rows or past the
 * columns stays. `home`: the sheet the formula is on; `at`: the cell it is in (none: a name, a chart).
 * A range that only happens to reach the last row stays too: one with one end fixed and the other not, made to be filled
 * down wherever it stands (a running total `SUM(B$2:B5)`, what is left `SUM(B2:B$5)`); one of a single row, read from
 * that row; in the table, one that ends in the row of its own cell; and one that would come to hold its own cell (the
 * total typed right below). `fixed`: of a rule, whose relative ends are another row for each cell.
 */
export function growRanges(text: string, op: GrowOp, home: string, at?: { r: number; c: number }, fixed?: boolean): string {
  // (most formulas name no such row: they are not read)
  if (!text.includes(String(op.from + 1))) return text
  return rewrite(text, (t) => {
    if (t.t !== 'ref' || t.ref.kind !== 'area') return undefined
    const a = t.ref
    if (a.r1 !== op.from || (a.r0 !== op.r0 && a.r0 !== op.first) || a.c0 < op.c0 || a.c1 > op.c1 || !sameSheet(a.sheet ?? home, op.sheet)) return undefined
    if (a.ar0 !== a.ar1 || (fixed && !a.ar0)) return undefined
    if (at && !a.ar0 && a.r0 === a.r1 && at.r === a.r0) return undefined
    if (at && sameSheet(home, op.sheet)) {
      const inTable = at.c >= op.c0 && at.c <= op.c1
      if (!a.ar1 && at.r === a.r1 && inTable) return undefined
      if (at.r > op.from && at.r <= op.to && ((at.c >= a.c0 && at.c <= a.c1) || (inTable && !a.ar1))) return undefined
    }
    return fmtRef({ ...a, r1: op.to }, t.sheetText)
  })
}

/** cells moved from one place to another (cut and pasted): the block, as it was, and how far it went */
export interface MoveOp {
  from: string
  to: string
  r0: number
  c0: number
  r1: number
  c1: number
  dr: number
  dc: number
  /** only the fixed (`$`) rows / columns go along (see `ShiftOp.fixed`) */
  fixed?: boolean
  /**
   * the cells the block was put on were written over: what names them names them no more (see `landedOn`). `fixed`: only
   * what names them by fixed (`$`) rows, as a formula does that each row of a table reads in its own row
   */
  over?: boolean | 'fixed'
  /** the names local to the sheet `from`: a formula that leaves it with the block goes on using them (see `nameSheets`) */
  own?: LocalName
  /** the lines of the block that were pasted nowhere, which the others close up over */
  lost?: Lost
}

/**
 * The rows and the columns of a block of cells cut that went nowhere (in a room: those they were to go to were deleted at
 * the same moment), as runs of lines counted from the first of the block.
 */
export interface Lost {
  rows: [number, number][]
  cols: [number, number][]
  /** of a block lost whole: it went neither up or down only nor to one side only */
  bent?: true
}

/**
 * Where the cells `g` of the block of a move are now: from its first line that is left to its last one, which is the
 * line before that where none is. (A reference to cells that went nowhere reads what one to deleted cells does.)
 */
export function landing(op: Pick<MoveOp, 'r0' | 'c0' | 'dr' | 'dc' | 'lost'>, g: Block): Block {
  const before = (runs: [number, number][] = [], n: number) => runs.reduce((k, [a, b]) => k + Math.max(0, Math.min(b + 1, n) - a), 0)
  const { rows, cols } = op.lost ?? {}
  return {
    r0: g.r0 + op.dr - before(rows, g.r0 - op.r0),
    c0: g.c0 + op.dc - before(cols, g.c0 - op.c0),
    r1: g.r1 + op.dr - before(rows, g.r1 - op.r0 + 1),
    c1: g.c1 + op.dc - before(cols, g.c1 - op.c0 + 1),
  }
}

/** `landing`, null where none of the cells is left */
export function landed(op: Pick<MoveOp, 'r0' | 'c0' | 'dr' | 'dc' | 'lost'>, g: Block): Block | null {
  const to = landing(op, g)
  return to.r1 < to.r0 || to.c1 < to.c0 ? null : to
}

/**
 * Whether a move goes up or down only, or to one side only. (Lines lost across its way say that it does not: those of
 * a block that goes straight on are deleted where it was too, and are no lines of it any more. Of a block that is lost
 * whole they say nothing: `bent` does.)
 */
function straight(op: MoveOp): { down: boolean; aside: boolean } {
  if (op.lost?.bent) return { down: false, aside: false }
  const lost = op.lost && landed(op, op) ? op.lost : undefined
  return { down: !!op.dr && !op.dc && !lost?.cols.length, aside: !!op.dc && !op.dr && !lost?.rows.length }
}

/** whether a name (lower case) belongs to a sheet alone; `call`: it is called as a function */
export type LocalName = (name: string, call: boolean) => boolean

/**
 * `text` with `sheet` written before the names `own` says are that sheet's own: a formula taken to another sheet finds
 * them only so. A name that LET or LAMBDA gives in the formula is none of them.
 */
export function nameSheets(text: string, sheet: string, own: LocalName): string {
  const lead = text.startsWith('=') ? 1 : 0
  const of = (t: Token) => (t.t === 'func' || (t.t === 'name' && t.sheet === undefined) ? text.slice(t.s + lead, t.e + lead) : undefined)
  const is = (t: Token) => {
    const word = of(t)
    return word !== undefined && own(word.toLowerCase(), t.t === 'func')
  }
  let params: Set<string> | undefined
  return rewrite(text, (t) => {
    if (!is(t)) return undefined
    if (!params) {
      try {
        params = parameters(parseFormula(text, undefined, ANY_NAME))
      } catch {
        params = new Set()
      }
    }
    const word = of(t)!
    return params.has(word.toLowerCase()) ? undefined : `${quoteSheet(sheet)}!${word}`
  })
}

/** how far the cells a formula is read for are from the one it is written for: the first and last of them */
export interface Sweep {
  r0: number
  c0: number
  r1: number
  c1: number
}

const NO_SWEEP: Sweep = { r0: 0, c0: 0, r1: 0, c1: 0 }

/** the rows (columns) `lo` to `hi` the cells of a rule read: of those that go on from the other end past `last`, the longer part */
const moreOf = (sweep: Sweep | undefined, last: number, [lo, hi]: [number, number]): [number, number] =>
  !sweep || hi <= last ? [lo, hi] : hi - last > last - lo + 1 ? [0, hi - last - 1] : [lo, last]

/** the references a formula names */
export function refsIn(text: string): RefAddr[] {
  const out: RefAddr[] = []
  rewrite(text, (t) => {
    if (t.t === 'ref') out.push(t.ref)
    return undefined
  })
  return out
}

/**
 * Rewrite references after cells were moved: a reference to cells of the block (all of them inside it) follows them,
 * the others stay. `home`: the sheet the formula is on now; `was`: the sheet it was on, for a formula that moved with
 * the block to another sheet (what it read of its old sheet, it still reads there).
 * `keep`: a reference that names its sheet goes on naming it, on that sheet too: a series of a chart or the data of a
 * sparkline has to, and what does not move is left as written.
 * `sweep`: for the formula of a rule (conditional format, validation), which is written for one cell and read by
 * others: how far those are from it. A reference stands for every cell it reads for one of them (a `$` part does not
 * sweep), and follows only when all of those are in the block.
 * What some of them read past the end of the sheet is at its other end (`translateRule`): the side more of them read counts.
 * A range whose whole first or last row (column) is in the block takes that end along (see `stretched`). One the block
 * was put on loses the cells written over, where the move says so (`MoveOp.over`, see `landedOn`).
 */
export function moveRefsInFormula(text: string, op: MoveOp, home: string, was = home, keep = false, sweep?: Sweep, only?: (a: RefAddr) => boolean): string {
  return rewrite(op.own && !sameSheet(was, home) && sameSheet(was, op.from) ? nameSheets(text, op.from, op.own) : text, (t) => {
    if (t.t !== 'ref' || (only && !only(t.ref))) return undefined
    const a = t.ref
    const sheet = a.sheet ?? was
    const s = sweep ?? NO_SWEEP
    // the first and last row (column) read, by any of the cells the formula is read for
    const rows = moreOf(sweep, MAX_ROW, [Math.min(a.r0 + (a.ar0 ? 0 : s.r0), a.r1 + (a.ar1 ? 0 : s.r0)), Math.max(a.r0 + (a.ar0 ? 0 : s.r1), a.r1 + (a.ar1 ? 0 : s.r1))])
    const cols = moreOf(sweep, MAX_COL, [Math.min(a.c0 + (a.ac0 ? 0 : s.c0), a.c1 + (a.ac1 ? 0 : s.c0)), Math.max(a.c0 + (a.ac0 ? 0 : s.c1), a.c1 + (a.ac1 ? 0 : s.c1))])
    const here = sameSheet(sheet, op.from)
    // (whole columns / rows are in a block that reaches from the first row / column to the last)
    const inside =
      here && (a.kind === 'cols' ? op.r0 <= 0 && op.r1 >= MAX_ROW : rows[0] >= op.r0 && rows[1] <= op.r1) && (a.kind === 'rows' ? op.c0 <= 0 && op.c1 >= MAX_COL - 1 : cols[0] >= op.c0 && cols[1] <= op.c1)
    // (the cells of a rule read more than the reference says: an end is taken along only where each of them reads it)
    const swept = (!(a.ar0 && a.ar1) && s.r0 !== s.r1) || (!(a.ac0 && a.ac1) && s.c0 !== s.c1)
    const left = op.over && (op.over !== 'fixed' || (a.ar0 && a.ar1)) && !op.fixed && !inside && !swept && sameSheet(sheet, op.to) ? landedOn(a, op, here) : undefined
    if (left === null) return refError(t)
    const ends = !left && !inside && here && !swept && sameSheet(op.to, op.from) ? stretched(a, op) : undefined
    const target = inside ? op.to : sheet
    const local = sameSheet(target, home) && !(keep && a.sheet !== undefined)
    // as written: nothing of it moved, and it names its sheet as it has to
    if (!inside && !ends && !left && (a.sheet === undefined) === local) return undefined
    // (none of the cells it reads is left: it reads what it would once they were moved and deleted there)
    if (inside && op.lost && !landed(op, a)) return (local ? '' : `${quoteSheet(target)}!`) + '#REF!'
    const goes = (end: boolean | undefined, fixed: boolean) => !!end && (!op.fixed || fixed)
    const by = ends ?? (inside ? ALL_ENDS : NO_ENDS)
    const to = landing(op, a)
    const b: RefAddr = {
      ...a,
      r0: goes(by.r0, a.ar0) ? to.r0 : a.r0,
      r1: goes(by.r1, a.ar1) ? to.r1 : a.r1,
      c0: goes(by.c0, a.ac0) ? to.c0 : a.c0,
      c1: goes(by.c1, a.ac1) ? to.c1 : a.c1,
      ...left,
    }
    if (sweep && a.r1 <= MAX_ROW) [b.r0, b.c0, b.r1, b.c1] = [roundRow(b.r0), roundCol(b.c0), roundRow(b.r1), roundCol(b.c1)]
    // (whole columns have no row to move, whole rows no column)
    if (a.kind === 'cols') [b.r0, b.r1] = [a.r0, a.r1]
    if (a.kind === 'rows') [b.c0, b.c1] = [a.c0, a.c1]
    return fmtRef({ ...b, sheet: local ? undefined : target }, !local && a.sheet !== undefined && sameSheet(a.sheet, target) ? t.sheetText : undefined)
  })
}

/** which of the four bounds of a reference move */
type Ends = { r0?: boolean; r1?: boolean; c0?: boolean; c1?: boolean }
const ALL_ENDS: Ends = { r0: true, r1: true, c0: true, c1: true }
const NO_ENDS: Ends = {}

/**
 * The end of a range that a move takes along, as Excel does: the block holds that whole end (the last rows, across all
 * the range's columns) and goes further out, straight away from the other one. Moved inwards, past the other end, to
 * the side, or holding only a part of the end, the range stays what it is.
 */
export function stretched(a: Pick<RefAddr, 'r0' | 'c0' | 'r1' | 'c1' | 'kind'>, op: MoveOp): Ends | undefined {
  if (a.kind === 'cell') return undefined
  const { down, aside } = straight(op)
  const end = (dr: number, lo: number, hi: number, from: number, to: number): 'lo' | 'hi' | undefined =>
    dr > 0 && from <= hi && to >= hi && from > lo ? 'hi' : dr < 0 && from <= lo && to >= lo && to < hi ? 'lo' : undefined
  // (whole columns have no first or last row, whole rows no first or last column)
  if (down && a.kind !== 'cols' && (a.kind === 'rows' ? op.c0 <= 0 && op.c1 >= MAX_COL - 1 : op.c0 <= a.c0 && op.c1 >= a.c1)) {
    const e = end(op.dr, a.r0, a.r1, op.r0, op.r1)
    return e && (e === 'hi' ? { r1: true } : { r0: true })
  }
  if (aside && a.kind !== 'rows' && (a.kind === 'cols' ? op.r0 <= 0 && op.r1 >= MAX_ROW : op.r0 <= a.r0 && op.r1 >= a.r1)) {
    const e = end(op.dc, a.c0, a.c1, op.c0, op.c1)
    return e && (e === 'hi' ? { c1: true } : { c0: true })
  }
  return undefined
}

type Block = Pick<RefAddr, 'r0' | 'c0' | 'r1' | 'c1'>

/**
 * What a reference reads once the cut cells `op` moves were put on cells it reads, as Excel has it: the cells written
 * over are none of its own any more. A single cell, or a range all of whose cells were, is gone (null: `#REF!`). A range
 * is shorter by the rows (columns) written over at one end of it, across all of it; written over in the middle or in a
 * part of its width it stays what it is (undefined).
 * `here`: the block is of the same sheet, and may hold cells of the range itself. Where nothing of the range is left but
 * those, it is where they are now: `B1:B6`, of which B1:B5 went to B4, is `B4:B8`. Where its first part went over its
 * last one, or further, it goes from what is left to the end of that part: `B1:B6`, of which B1:B3 went to B5, is `B4:B7`.
 * Where its middle went over its end and past it, it ends with it, so that none of its cells is left out: `B2:B6`, of
 * which B3:B4 went to B6, is `B2:B7` (not measured in Excel).
 */
function landedOn(a: RefAddr, op: MoveOp, here: boolean): Block | null | undefined {
  const g: Block = { r0: a.kind === 'cols' ? 0 : a.r0, r1: a.kind === 'cols' ? MAX_ROW : a.r1, c0: a.kind === 'rows' ? 0 : a.c0, c1: a.kind === 'rows' ? MAX_COL - 1 : a.c1 }
  const { dr, dc } = op
  const { down, aside } = straight(op)
  const to = landing(op, op)
  const both = (x: Block, y: Block): Block | undefined => {
    const m = { r0: Math.max(x.r0, y.r0), c0: Math.max(x.c0, y.c0), r1: Math.min(x.r1, y.r1), c1: Math.min(x.c1, y.c1) }
    return m.r0 <= m.r1 && m.c0 <= m.c1 ? m : undefined
  }
  const within = (x: Block, y: Block) => x.r0 >= y.r0 && x.r1 <= y.r1 && x.c0 >= y.c0 && x.c1 <= y.c1
  if (!both(g, to)) return undefined
  const [high, wide] = [to.r0 <= g.r0 && to.r1 >= g.r1, to.c0 <= g.c0 && to.c1 >= g.c1]
  const took = here ? both(g, op) : undefined
  if (!took) {
    if (high && wide) return null
    if (wide && to.r0 <= g.r0) return { ...g, r0: to.r1 + 1 }
    if (wide && to.r1 >= g.r1) return { ...g, r1: to.r0 - 1 }
    if (high && to.c0 <= g.c0) return { ...g, c0: to.c1 + 1 }
    if (high && to.c1 >= g.c1) return { ...g, c1: to.c0 - 1 }
    return undefined
  }
  const beside: Block[] = [{ ...g, r1: took.r0 - 1 }, { ...g, r0: took.r1 + 1 }, { ...took, c0: g.c0, c1: took.c0 - 1 }, { ...took, c0: took.c1 + 1, c1: g.c1 }].filter((x) => x.r0 <= x.r1 && x.c0 <= x.c1)
  if (beside.every((x) => within(x, to))) return landed(op, took)
  // (its own cells are the first of the block: what else the block holds would come to lie among them)
  if (wide && down && dr > 0 && op.r0 === g.r0 && to.r1 >= g.r1) return { ...g, r0: op.r1 + 1, r1: to.r1 }
  if (wide && down && dr < 0 && op.r1 === g.r1 && to.r0 <= g.r0) return { ...g, r0: to.r0, r1: op.r0 - 1 }
  if (high && aside && dc > 0 && op.c0 === g.c0 && to.c1 >= g.c1) return { ...g, c0: op.c1 + 1, c1: to.c1 }
  if (high && aside && dc < 0 && op.c1 === g.c1 && to.c0 <= g.c0) return { ...g, c0: to.c0, c1: op.c0 - 1 }
  if (wide && down && op.r0 > g.r0 && op.r1 < g.r1) return dr > 0 && to.r1 > g.r1 ? { ...g, r1: to.r1 } : dr < 0 && to.r0 < g.r0 ? { ...g, r0: to.r0 } : undefined
  if (high && aside && op.c0 > g.c0 && op.c1 < g.c1) return dc > 0 && to.c1 > g.c1 ? { ...g, c1: to.c1 } : dc < 0 && to.c0 < g.c0 ? { ...g, c0: to.c0 } : undefined
  return undefined
}

/** whether a sheet qualifier names the sheet: alone, or as an end of a 3-D reference `First:Last` */
function namesSheet(q: string, name: string): boolean {
  if (sameSheet(q, name)) return true
  const at = q.indexOf(':')
  return at > 0 && (sameSheet(q.slice(0, at), name) || sameSheet(q.slice(at + 1), name))
}

/**
 * The sheets of a 3-D reference `First:Last` once `name`, one of its ends, is deleted: that end is the sheet next to
 * it towards the other one, in the order of the tabs (`order`, with the deleted one still in it). Undefined: no sheet
 * is left, or one of the ends is not a tab.
 */
function withoutEnd(q: string, name: string, order: readonly string[]): string | undefined {
  const at = q.indexOf(':')
  if (at < 0) return undefined
  const ends = [q.slice(0, at), q.slice(at + 1)]
  const gone = sameSheet(ends[0], name) ? 0 : 1
  const other = ends[1 - gone]
  const [i, j] = [name, other].map((x) => order.findIndex((s) => sameSheet(s, x)))
  if (i < 0 || j < 0 || i === j) return undefined
  const next = order[i + Math.sign(j - i)]
  if (sameSheet(next, other)) return other
  ends[gone] = next
  return ends.join(':')
}

/** the sheet qualifier a reference has once `name` is deleted (null: none is left of what it read, undefined: not of it) */
function withoutSheet(q: string, name: string, order: readonly string[]): string | null | undefined {
  return namesSheet(q, name) ? (withoutEnd(q, name, order) ?? null) : undefined
}

/**
 * References to a sheet that is no more (deleted): each becomes #REF!, as the names and errors qualified by it. A 3-D
 * reference that ends on it goes on over the sheets that are left of it (`order`: the sheets' names in the order of
 * the tabs, before the deletion; without it such a reference is #REF! too).
 */
export function dropSheetInFormula(text: string, name: string, order: readonly string[] = []): string {
  return rewrite(text, (t) => {
    if (t.t === 'ref' && t.ref.sheet !== undefined) {
      const left = withoutSheet(t.ref.sheet, name, order)
      if (left !== undefined) return left === null ? '#REF!' : fmtRef({ ...t.ref, sheet: left })
    }
    if ((t.t === 'err' || t.t === 'name') && t.sheet !== undefined && sameSheet(t.sheet, name)) return '#REF!'
    return undefined
  })
}

/** a column of a table is called otherwise (`to`) or is no more (`to` null); `from` null: the table is no more */
export interface ColumnRename {
  table: string
  from: string | null
  to: string | null
}

/** `'` is written before the characters a column name cannot hold as they are */
const escapeColumn = (s: string) => s.replace(/[[\]#']/g, "'$&")
/** a name that is bracketed on its own, also where it is the only column named: `T[[a.b]]` */
const SPECIAL = /^[\s@]|\s$|[\t\n\r,:.[\]#'"{}$^&*+=\-<>/]/

/**
 * Structured references after columns of tables got other names or went, and tables went: what names a column says
 * its name of now, what names something that is gone is #REF!. All names at once, so that two columns can swap
 * theirs. `here`: the table the formula's cell is in, which a reference without a table name is of.
 */
export function columnRenamer(renames: ColumnRename[]): (text: string, here?: string) => string {
  // by table: the new name of each column that has one (null: the table is gone)
  const tables = new Map<string, Map<string, string | null> | null>()
  for (const x of renames) {
    const key = x.table.toLowerCase()
    if (x.from === null) tables.set(key, null)
    else if (x.from !== x.to && tables.get(key) !== null) {
      let columns = tables.get(key)
      if (!columns) tables.set(key, (columns = new Map()))
      columns.set(x.from.toLowerCase(), x.to)
    }
  }
  return (text, here) => {
    if (!tables.size) return text
    let params: Set<string> | undefined
    return rewrite(text, (t) => {
      if (t.t !== 'name' || (t.sheet !== undefined && t.sheet !== THIS_BOOK)) return undefined
      const open = t.v.indexOf('[')
      const table = open < 0 ? t.v : open > 0 ? t.v.slice(0, open) : here
      const columns = table === undefined ? undefined : tables.get(table.toLowerCase())
      if (columns === undefined) return undefined
      // (an optional parameter of LAMBDA is written in brackets too: `[y]` is no column)
      if (open === 0 && /\bLAMBDA\s*\(/i.test(text)) {
        try {
          if ((params ??= parameters(parseFormula(text))).has(t.v.slice(1, -1).trim().toLowerCase())) return undefined
        } catch {
          return undefined
        }
      }
      if (columns === null) return '#REF!'
      if (open < 0 || !t.v.endsWith(']')) return undefined
      let changed = false
      let gone = false
      const renamed = (written: string): string | undefined => {
        const to = columns.get(written.replace(/'([\s\S])/g, '$1').toLowerCase())
        if (to === undefined) return undefined
        changed = true
        if (to === null) gone = true
        return to ?? ''
      }
      let inner = inBrackets(t.v).slice(open + 1, -1)
      if (bracketed(inner)) {
        inner = inner.replace(/\[((?:'[\s\S]|[^[\]'])*)\]/g, (all, name: string) => {
          const to = name.trim().startsWith('#') ? undefined : renamed(name)
          return to === undefined ? all : `[${escapeColumn(to)}]`
        })
      } else {
        const [, at, name] = /^\s*(@?)\s*([\s\S]*?)\s*$/.exec(inner)!
        const to = name && !name.startsWith('#') ? renamed(name) : undefined
        if (to !== undefined) inner = at + (SPECIAL.test(to) ? `[${escapeColumn(to)}]` : to)
      }
      return gone ? '#REF!' : changed ? `${t.v.slice(0, open + 1)}${inner}]` : undefined
    })
  }
}

/** formulas with the tables of `names` (by their names in lower case) called what it says: `SUM(Old)`, `Old[Qty]` */
export function tableRenamer(names: Map<string, string>): (text: string) => string {
  return (text) =>
    !names.size
      ? text
      : rewrite(text, (t) => {
          if (t.t !== 'name' || (t.sheet !== undefined && t.sheet !== THIS_BOOK)) return undefined
          const open = t.v.indexOf('[')
          const to = open === 0 ? undefined : names.get((open < 0 ? t.v : t.v.slice(0, open)).toLowerCase())
          return to === undefined ? undefined : to + (open < 0 ? '' : t.v.slice(open))
        })
}

/** the sheet qualifier a reference has once `oldName` is called `newName` (undefined: not of it) */
function renamedSheet(q: string, oldName: string, newName: string): string | undefined {
  if (sameSheet(q, oldName)) return newName
  if (!q.includes(':') || !namesSheet(q, oldName)) return undefined
  const at = q.indexOf(':')
  return [q.slice(0, at), q.slice(at + 1)].map((x) => (sameSheet(x, oldName) ? newName : x)).join(':')
}

/** Rename sheet qualifiers (`Old!A1`, `'Old'!A1:B2`, `Old!#REF!`, `Old!Name`, `Old:Last!A1`). */
export function renameSheetInFormula(text: string, oldName: string, newName: string): string {
  const pre = `${quoteSheet(newName)}!`
  return rewrite(text, (t) => {
    if (t.t === 'ref' && t.ref.sheet !== undefined) {
      const to = renamedSheet(t.ref.sheet, oldName, newName)
      if (to !== undefined) return fmtRef({ ...t.ref, sheet: to })
    }
    if ((t.t === 'err' || t.t === 'name') && t.sheet !== undefined && sameSheet(t.sheet, oldName)) return pre + t.v
    return undefined
  })
}

/** a change of rows, columns or sheets as references follow it: sheets by `path`, called `name` when it was made */
export type RefChange =
  | { kind: 'shift'; path: string; name: string; axis: 'row' | 'col'; at: number; n: number; rows?: number }
  | { kind: 'rename'; name: string; to: string }
  | { kind: 'drop'; name: string; order: readonly string[] }

/** what of a formula a change can rewrite: a reference, or a name or error that says its sheet */
interface Part {
  /** the path of the sheet the formula is on: its references without a sheet are of that one */
  home: string
  /** the reference, while it is one */
  ref?: RefAddr
  sheetText?: string
  /** else the error or name, and the sheet it says */
  word?: string
  sheet?: string
  /** `sheet`, or the sheet of `ref`, in lower case */
  key?: string
  /** as it reads now (undefined: as it was written) */
  now?: string
}

/**
 * The formulas after all of `changes`, as `shiftFormula`, `renameSheetInFormula` and `dropSheetInFormula` one after
 * the other give them, each formula read once and written once: a reference goes through the changes as numbers, and
 * one that many formulas name goes through them once. Not for every formula: see `followsOneByOne`.
 */
export function followFormulas(formulas: readonly { text: string; home: string }[], changes: readonly RefChange[]): string[] {
  const parts = new Map<string, Part>()
  const low = (x: string | undefined) => x?.toLowerCase()
  const read = formulas.map(({ text, home }) => {
    const lead = text.startsWith('=') ? '=' : ''
    const src = text.slice(lead.length)
    let toks: Token[]
    try {
      toks = tokenize(src)
    } catch {
      return undefined
    }
    const at: { s: number; e: number; part: Part }[] = []
    for (const t of toks) {
      if (t.t !== 'ref' && !((t.t === 'err' || t.t === 'name') && t.sheet !== undefined)) continue
      const id = `${home}\u0000${src.slice(t.s, t.e)}`
      let part = parts.get(id)
      if (!part) {
        part = t.t === 'ref' ? { home, ref: t.ref, sheetText: t.sheetText, key: low(t.ref.sheet) } : { home, word: t.v as string, sheet: (t as { sheet?: string }).sheet, key: low((t as { sheet?: string }).sheet) }
        parts.set(id, part)
      }
      at.push({ s: t.s, e: t.e, part })
    }
    return { lead, src, at }
  })
  const all = [...parts.values()]
  for (const c of changes) {
    const name = c.name.toLowerCase()
    for (const p of all) {
      const a = p.ref
      if (c.kind === 'shift') {
        if (!a || !c.n || (p.key === undefined ? p.home !== c.path : p.key !== name)) continue
        const to = shiftRef(a, c.axis, c.at, c.n, longSheet(c))
        if (to === undefined) continue
        if (to) [p.ref, p.now] = [to, fmtRef(to, p.sheetText)]
        else {
          // (as `refError` writes it: a later rename or deletion of its sheet finds an error that says a sheet)
          p.now = (a.sheet === undefined ? '' : `${p.sheetText ?? quoteSheet(a.sheet)}!`) + '#REF!'
          ;[p.ref, p.word, p.sheet] = [undefined, '#REF!', a.sheet]
        }
        continue
      }
      // (a 3-D reference names two sheets)
      if (p.key === undefined || (p.key !== name && !(a && p.key.includes(':')))) continue
      if (a) {
        const to = c.kind === 'rename' ? renamedSheet(a.sheet!, c.name, c.to) : withoutSheet(a.sheet!, c.name, c.order)
        if (to === undefined) continue
        if (to === null) [p.ref, p.word, p.sheet, p.key, p.now] = [undefined, '#REF!', undefined, undefined, '#REF!']
        else {
          p.ref = { ...a, sheet: to }
          ;[p.sheetText, p.key, p.now] = [undefined, to.toLowerCase(), fmtRef(p.ref)]
        }
      } else if (c.kind === 'rename') [p.sheet, p.key, p.now] = [c.to, c.to.toLowerCase(), `${quoteSheet(c.to)}!${p.word}`]
      else [p.word, p.sheet, p.key, p.now] = ['#REF!', undefined, undefined, '#REF!']
    }
  }
  return read.map((f, i) => {
    if (!f || f.at.every((x) => x.part.now === undefined)) return formulas[i].text
    let out = f.lead
    let pos = 0
    for (const { s, e, part } of f.at) {
      out += f.src.slice(pos, s) + (part.now ?? f.src.slice(s, e))
      pos = e
    }
    return out + f.src.slice(pos)
  })
}

/**
 * Whether a formula is one `followFormulas` does not do, and each change has to rewrite in turn: with `tables` (columns
 * of tables go), one that names something; and one with a spill (`A1#`) always, since `#REF!#`, which a deletion makes
 * of it, is not read again by the changes after.
 */
export function followsOneByOne(text: string, tables: boolean): boolean {
  let one = false
  rewrite(text, (t) => {
    if ((tables && t.t === 'name' && t.sheet === undefined) || (t.t === 'op' && t.v === '#')) one = true
    return undefined
  })
  return one
}

/**
 * Functions newer than the file format (Excel 2010 and later): a file names them with a prefix, and Excel takes one
 * written without for a name it does not know (#NAME?).
 */
const FUTURE = new Set(
  (
    'ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW ' +
    'CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH ' +
    'COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH ' +
    'FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE ' +
    'GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV ' +
    'MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC ' +
    'PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE ' +
    'SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW ' +
    'UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ' +
    'ANCHORARRAY GROUPBY PIVOTBY PERCENTOF TRIMRANGE REGEXTEST REGEXEXTRACT REGEXREPLACE TRANSLATE DETECTLANGUAGE STOCKHISTORY ENCODEURL ' +
    'IMPORTCSV IMPORTTEXT _TRO_ALL _TRO_LEADING _TRO_TRAILING'
  ).split(' '),
)
/** these are of the worksheet namespace as well */
const FUTURE_WS = new Set(['FILTER', 'SORT'])

/** for each `(` the place of the `)` that closes it, and the other way round (-1: none) */
function brackets(toks: Token[]): Int32Array {
  const match = new Int32Array(toks.length).fill(-1)
  const open: number[] = []
  toks.forEach((t, i) => {
    if (t.t !== 'punc') return
    if (t.v === '(') open.push(i)
    else if (t.v === ')' && open.length) {
      const k = open.pop()!
      match[k] = i
      match[i] = k
    }
  })
  return match
}

/**
 * `@x` and `x#` as a file writes them: `SINGLE(x)`, `ANCHORARRAY(x)`, of what the formula is read to apply them to. One
 * that cannot be read stays as it is.
 */
function withoutAt(text: string): string {
  if (!text.includes('@') && !text.includes('#')) return text
  const lead = text.startsWith('=') ? 1 : 0
  const written: WrittenOut[] = []
  try {
    // (an @ or # inside the brackets of a structured reference is part of its name, not an operator: not worth reading for)
    if (!tokenize(text.slice(lead)).some((t) => t.t === 'op' && (t.v === '@' || t.v === '#'))) return text
    parseFormula(text, written, ANY_NAME)
  } catch {
    return text
  }
  // (an operator is read after those inside what it applies to: at one place, the outer one opens first and closes last)
  const opens = new Map<number, string>()
  const closes = new Map<number, string>()
  const ops = new Map<number, string>()
  for (const { op, at, from, to } of written) {
    if (op === '@') {
      ops.set(at, '_xlfn.SINGLE(')
      closes.set(to, (closes.get(to) ?? '') + ')')
    } else {
      opens.set(from, '_xlfn.ANCHORARRAY(' + (opens.get(from) ?? ''))
      ops.set(at, ')')
    }
  }
  let out = text.slice(0, lead)
  let pos = 0
  const src = text.slice(lead)
  for (const p of [...new Set([...opens.keys(), ...ops.keys(), ...closes.keys()])].sort((x, y) => x - y)) {
    out += src.slice(pos, p) + (closes.get(p) ?? '') + (opens.get(p) ?? '') + (ops.get(p) ?? '')
    pos = ops.has(p) ? p + 1 : p
  }
  return out + src.slice(pos)
}

/** the names LET and LAMBDA give values and parameters in a formula (lower case) */
function parameters(ast: Ast, out = new Set<string>()): Set<string> {
  const name = (n: Ast | undefined) => {
    if (n?.type === 'name' && n.sheet === undefined) out.add(n.name.replace(/^\[|\]$/g, '').trim().replace(/^_xlpm\./i, '').toLowerCase())
  }
  switch (ast.type) {
    case 'call':
      if (ast.name === 'LET') for (let i = 0; i + 1 < ast.args.length; i += 2) name(ast.args[i])
      else if (ast.name === 'LAMBDA') ast.args.slice(0, -1).forEach(name)
      ast.args.forEach((a) => parameters(a, out))
      break
    case 'invoke':
      parameters(ast.fn, out)
      ast.args.forEach((a) => parameters(a, out))
      break
    case 'unary':
    case 'percent':
      parameters(ast.arg, out)
      break
    case 'binary':
    case 'range':
      parameters(ast.left, out)
      parameters(ast.right, out)
      break
    case 'union':
      ast.items.forEach((a) => parameters(a, out))
      break
  }
  return out
}

/** The names of LET and the parameters of LAMBDA as a file writes them: with the prefix `_xlpm.` (Excel takes one without for a defined name). */
function withParameterPrefixes(text: string): string {
  if (!/\b(?:LET|LAMBDA)\s*\(/i.test(text)) return text
  let params: Set<string>
  try {
    params = parameters(parseFormula(text, undefined, ANY_NAME))
  } catch {
    return text
  }
  if (!params.size) return text
  const lead = text.startsWith('=') ? 1 : 0
  return rewrite(text, (t) => {
    const src = text.slice(t.s + lead, t.e + lead)
    if (t.t === 'name' && t.sheet === undefined && !/^_xl(?:pm|op)\./i.test(src)) {
      // an optional parameter is declared `_xlop.y`, without the brackets it is typed with
      const optional = /^\[.*\]$/.test(src)
      const bare = (optional ? src.slice(1, -1).trim() : src).replace(/^_xlpm\./i, '')
      if (params.has(bare.toLowerCase())) return optional ? `_xlop.${bare}` : `_xlpm.${bare}`
    }
    // a name of LET called as a function
    if (t.t === 'func' && !src.startsWith('_') && params.has(src.toLowerCase())) return `_xlpm.${src}`
    return undefined
  })
}

/**
 * Structured references to the row of the formula as a file writes them: `Table[@Qty]` is `Table[[#This Row],[Qty]]`,
 * and one without a table (`[@Qty]`) names the table the formula is in (`table`).
 */
function withThisRow(text: string, table: string | undefined): string {
  if (!text.includes('[@') && !(table !== undefined && text.includes('['))) return text
  // (an optional parameter of LAMBDA is written in brackets too: `[y]` is no column)
  let params: Set<string> | undefined
  if (/\bLAMBDA\s*\(/i.test(text)) {
    try {
      params = parameters(parseFormula(text, undefined, ANY_NAME))
    } catch {
      return text
    }
  }
  return rewrite(text, (t) => {
    if (t.t !== 'name' || t.sheet !== undefined) return undefined
    const open = t.v.indexOf('[')
    if (open < 0 || !t.v.endsWith(']')) return undefined
    if (open === 0 && params?.has(t.v.slice(1, -1).trim().toLowerCase())) return undefined
    const name = open > 0 ? t.v.slice(0, open) : table
    if (name === undefined) return undefined
    const inner = t.v.slice(open + 1, -1).trim()
    if (!inner.startsWith('@')) return open > 0 ? undefined : `${name}[${inner}]`
    const rest = inner.slice(1).trim()
    return `${name}[${rest === '' ? '#This Row' : `[#This Row],${rest.startsWith('[') ? rest : `[${rest}]`}`}]`
  })
}

/** whether a file gives the function a prefix */
const isNew = (name: string): boolean => FUTURE.has(name.toUpperCase()) || FUTURE_WS.has(name.toUpperCase())

/** whether the text may call a function that has a prefix in a file, by the words before its brackets */
function callsNew(text: string): boolean {
  if (!text.includes('(')) return false
  // (a word that ends at no bracket is taken whole too: not looked at again from each of its letters)
  for (const [word] of text.matchAll(/[A-Za-z][\w.]*\(?/g)) {
    if (word.endsWith('(') && isNew(word.slice(0, -1))) return true
  }
  return false
}

/** a function a file names where a value goes: `BYROW(B2:C4,_xleta.SUM)` */
const ETA = /^(?:_xlfn\.|_xlws\.)*_xleta\.(?:_xlfn\.|_xlws\.)*/i
/** either mark, with its name: the function, or the table */
const MARKED = /(?<![\p{L}\p{N}_.\\])(?:(?:_xl(?:fn|ws)\.)*_xleta\.(?:_xl(?:fn|ws)\.)*([A-Za-z][A-Za-z\d.]*)|([\p{L}_\\][\p{L}\p{M}\p{N}_.\\?]*)\[\s*\])/giu
/** a sheet that may need quotes and has none (see `quotePrefix`) */
const BARE_SHEET = /(?<![\p{L}\p{N}_.$'\u00a1-\uffff])(?:R\d*(?:C\d*)?|C\d*|TRUE|FALSE|[\p{L}\p{N}_.]+:[\p{L}\p{N}_.]+)!/iu
/** the line ends between the parts of a formula as line feeds: Excel opens no file with a return there (those of a text or of a column's name are its own) */
const withLineFeeds = (text: string): string => (text.includes('\r') ? text.replace(/"[^"]*"|\[(?:'[\s\S]|[^\]'])*\]|\r\n?/g, (x) => (x[0] === '\r' ? '\n' : x)) : text)

/**
 * What programs write in more than one way, in the one way a sheet holds it. A table named alone and a function named
 * where a value goes stand here as they are typed: a file says what each is (`Stock[]`, `_xleta.SUM`: see
 * `formulaForFile`), which is a matter of the tables and names there are when it is written, and formulas must not
 * read otherwise in a copy that came to the workbook at another time. Only one that a name of the formula itself, or
 * of the workbook (`names`), would hide keeps its mark.
 */
function plainForms(text: string, names: { has(name: string): boolean } | undefined): string {
  const marked = text.includes('[]') || /_xleta\./i.test(text)
  if (!marked && !(text.includes('!') && (BARE_SHEET.test(text) || text.includes('[0]!'))) && !(text.includes('[') && isLoose(text))) return text
  const lead = text.startsWith('=') ? 1 : 0
  // (the most of them, as Excel writes them: one name after the other, with no text or other name around that may look so)
  if (marked && !/["'!]|\b(?:LET|LAMBDA)\s*\(/i.test(text) && !(text.includes('[') && isLoose(text))) {
    return text.replace(MARKED, (all, fn: string | undefined, table: string | undefined) => {
      const name = (fn ?? table)!
      return names?.has(name.toLowerCase()) || (fn && !excelArity(fn.toUpperCase())) ? all : name
    })
  }
  let params: Set<string> | undefined
  const hidden = (name: string) => {
    if (!params) {
      try {
        params = parameters(parseFormula(text, undefined, ANY_NAME))
      } catch {
        params = new Set()
      }
    }
    return params.has(name.toLowerCase()) || !!names?.has(name.toLowerCase())
  }
  return rewrite(text, (t) => {
    const src = text.slice(t.s + lead, t.e + lead)
    const sheet = t.t === 'ref' ? t.ref.sheet : t.t === 'err' || t.t === 'name' ? t.sheet : undefined
    if (sheet !== undefined) {
      const quoted = src.startsWith(`${sheet}!`) ? quotePrefix(sheet) : sheet
      return quoted === sheet ? undefined : quoted + src.slice(sheet.length)
    }
    if (t.t !== 'name') return undefined
    const fn = src.replace(ETA, '')
    if (fn !== src) return excelArity(fn.toUpperCase()) && !hidden(fn) ? fn : undefined
    if (/^[^[]+\[\s*\]$/.test(t.v)) {
      const name = t.v.slice(0, t.v.indexOf('['))
      return hidden(name) ? (src === t.v ? undefined : t.v) : name
    }
    const now = inBrackets(t.v)
    // (`[0]!Stock[Qty]`: the table is the workbook's without that)
    return now === src || (now === t.v && !src.startsWith('[0]!')) ? undefined : now
  })
}

/**
 * The formula as a sheet holds it (`SheetData.formulas`), whether it was typed or read: as a file does, with the
 * functions newer than the format given their prefix (one typed has none), and the operators and shorthands a file has
 * no word for written out; but for what `plainForms` leaves to the save. Copies that share a workbook compare the
 * formulas as text. `table`: the table the formula's cell is in; `names`: the defined names. What a person reads is
 * `stripFunctionPrefixes` of it.
 */
export function withFunctionPrefixes(text: string, table?: string, names?: { has(name: string): boolean }): string {
  text = plainForms(withParameterPrefixes(withoutAt(withThisRow(withLineFeeds(text), table))), names)
  if (!callsNew(text)) return text
  return rewrite(text, (t) => {
    if (t.t !== 'func') return undefined
    const src = text.slice(text.startsWith('=') ? t.s + 1 : t.s, text.startsWith('=') ? t.e + 1 : t.e)
    if (src.startsWith('_')) return undefined
    if (FUTURE.has(t.v)) return `_xlfn.${src}`
    if (FUTURE_WS.has(t.v)) return `_xlfn._xlws.${src}`
    return undefined
  })
}

/**
 * The operators a file writes as functions, as they are typed: `SINGLE(A1:A3)` is `@A1:A3`, `ANCHORARRAY(A1)` is
 * `A1#`. Only where the argument is one reference, name or call, and where all of them are read the same again
 * (`SINGLE(A1):B9` is not `@A1:B9`): else they stay words.
 */
function withOperators(text: string): string {
  if (!/(?:SINGLE|ANCHORARRAY)\(/i.test(text)) return text
  const src = text.startsWith('=') ? text.slice(1) : text
  let toks: Token[]
  try {
    toks = tokenize(src).filter((t) => t.t !== 'ws')
  } catch {
    return text
  }
  const match = brackets(toks)
  const edits = new Map<number, string>()
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.t !== 'func' || (t.v !== 'SINGLE' && t.v !== 'ANCHORARRAY')) continue
    const end = match[i + 1] ?? -1
    if (end < 0) continue
    const inner = toks[i + 2]
    const one = end === i + 3 && (inner.t === 'ref' || inner.t === 'name')
    const call = inner.t === 'func' && match[i + 3] === end - 1
    if (t.v === 'ANCHORARRAY' ? !one : !one && !call) continue
    edits.set(t.s, t.v === 'SINGLE' ? '@' : '')
    edits.set(toks[i + 1].s, '')
    edits.set(toks[end].s, t.v === 'SINGLE' ? '' : '#')
  }
  if (!edits.size) return text
  const typed = rewrite(text, (t) => edits.get(t.s))
  return stripPrefixes(withoutAt(typed)) === text ? typed : text
}

/**
 * The formula as it is typed: without the prefixes a file gives the newer functions, its operators and shorthands as
 * such. A function not known here keeps its prefix (as in Excel): typed without, it would be saved without.
 */
export function stripFunctionPrefixes(text: string): string {
  if (text.includes('[')) text = withAt(text)
  if (!text.includes('_xl') && !text.includes('_XL')) return text
  return withOperators(stripPrefixes(withTrims(text)))
}

/** `Table[[#This Row],[Qty]]` as it is typed: `Table[@Qty]` (see `withThisRow`), a name of more than letters, digits, `_` and `.` in brackets of its own */
function withAt(text: string): string {
  if (!/\[\s*#This Row\s*\]/i.test(text)) return text
  return rewrite(text, (t) => {
    if (t.t !== 'name') return undefined
    const src = text.startsWith('=') ? text.slice(t.s + 1, t.e + 1) : text.slice(t.s, t.e)
    if (/^[^[]*\[\s*#This Row\s*\]$/i.test(src)) return `${src.slice(0, src.indexOf('['))}[@]`
    const m = /^([^[]*)\[\s*\[\s*#This Row\s*\]\s*,\s*(\[(?:'.|[^'[\]])*\](?:\s*:\s*\[(?:'.|[^'[\]])*\])?)\s*\]$/i.exec(src)
    if (!m) return undefined
    const bare = /^\[([\p{L}\p{N}_.]+)\]$/u.exec(m[2])
    return `${m[1]}[@${bare ? bare[1] : m[2]}]`
  })
}

const TRIMS: Record<string, string> = { _TRO_ALL: '.:.', _TRO_LEADING: '.:', _TRO_TRAILING: ':.' }

/** `_TRO_TRAILING(A1:B9)` as it is typed: `A1:.B9` */
function withTrims(text: string): string {
  if (!/_TRO_/i.test(text)) return text
  const lead = text.startsWith('=') ? 1 : 0
  let toks: Token[]
  try {
    toks = tokenize(text.slice(lead))
  } catch {
    return text
  }
  const edits = new Map<number, string>()
  for (let i = 0; i + 3 < toks.length; i++) {
    const [f, open, ref, close] = toks.slice(i, i + 4)
    if (f.t !== 'func' || !Object.hasOwn(TRIMS, f.v) || open.t !== 'punc' || ref.t !== 'ref' || ref.ref.kind === 'cell' || close.t !== 'punc' || close.v !== ')') continue
    edits.set(f.s, '')
    edits.set(open.s, '')
    edits.set(ref.s, text.slice(ref.s + lead, ref.e + lead).replace(/:(?=[^!]*$)/, TRIMS[f.v]))
    edits.set(close.s, '')
  }
  return edits.size ? rewrite(text, (t) => edits.get(t.s)) : text
}

function stripPrefixes(text: string): string {
  return rewrite(text, (t) => {
    const src = text.slice(text.startsWith('=') ? t.s + 1 : t.s, text.startsWith('=') ? t.e + 1 : t.e)
    // (the names of LET and the parameters of LAMBDA have a prefix of their own)
    if (t.t === 'name' && t.sheet === undefined && /^_xlop\./i.test(src)) return `[${src.slice(6)}]`
    if (t.t === 'name' && t.sheet === undefined && /_xlpm\./i.test(src)) return src.replace(/^(\[?)_xlpm\./i, '$1')
    if (t.t !== 'func') return undefined
    if (/^_xlpm\./i.test(src)) return src.slice(6)
    // (what the save marks as a function of no program — a macro command, wrong arguments — it marks again: `xludf`)
    if (/^_xludf\./i.test(src)) return MACRO_NAMES.has(src.slice(7).toUpperCase()) || excelArity(src.slice(7).toUpperCase()) ? src.slice(7) : undefined
    const bare = src.replace(/^_xlfn\.(?:_xlws\.)?/i, '')
    return bare !== src && isNew(bare) ? bare : undefined
  })
}

/** functions computed at every change: what they read is known when they run, or what they give changes by itself */
// (what ANCHORARRAY — A1# — reads is known when its formula has spilled)
const VOLATILE = new Set(['INDIRECT', 'OFFSET', 'NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'ANCHORARRAY'])

/** functions whose value is of the order of the sheets */
const SHEET_ORDER = new Set(['SHEET', 'SHEETS'])

function callsAny(ast: Ast, names: Set<string>): boolean {
  switch (ast.type) {
    case 'call':
      return names.has(ast.name) || ast.args.some((a) => callsAny(a, names))
    case 'invoke':
      return callsAny(ast.fn, names) || ast.args.some((a) => callsAny(a, names))
    case 'unary':
    case 'percent':
      return callsAny(ast.arg, names)
    case 'binary':
    case 'range':
      return callsAny(ast.left, names) || callsAny(ast.right, names)
    case 'union':
      return ast.items.some((a) => callsAny(a, names))
    default:
      return false
  }
}

/** whether the formula calls a volatile function */
export const isVolatile = (ast: Ast): boolean => callsAny(ast, VOLATILE)

/** whether the formula calls a function that reads the order of the sheets */
export const readsSheetOrder = (ast: Ast): boolean => callsAny(ast, SHEET_ORDER)

/** functions that go on past a range of results shorter than the one they search: the arguments with the one searched and the results */
const READS_ON: Record<string, [number, number]> = { SUMIF: [0, 2], AVERAGEIF: [0, 2], LOOKUP: [1, 2] }
const READING_ON = new Set(Object.keys(READS_ON))

/** The calls of a formula that may read more cells than it names: `SUMIF(A1:A9,">2",B1)` adds up cells of B1:B9. */
export function readsOn(ast: Ast): { name: string; searched: Ast; results: Ast }[] {
  if (!callsAny(ast, READING_ON)) return []
  const out: { name: string; searched: Ast; results: Ast }[] = []
  const walk = (n: Ast): void => {
    if (n.type === 'call') {
      const at = READING_ON.has(n.name) && READS_ON[n.name]
      if (at && n.args.length > at[1]) out.push({ name: n.name, searched: n.args[at[0]], results: n.args[at[1]] })
    }
    if (n.type === 'invoke') walk(n.fn)
    if (n.type === 'call' || n.type === 'invoke') n.args.forEach(walk)
    else if (n.type === 'unary' || n.type === 'percent') walk(n.arg)
    else if (n.type === 'binary' || n.type === 'range') [n.left, n.right].forEach(walk)
    else if (n.type === 'union') n.items.forEach(walk)
  }
  walk(ast)
  return out
}

function toRef(a: RefAddr): CellRef | RangeRef {
  const sheet = a.sheet === undefined ? {} : { sheet: a.sheet }
  if (a.kind === 'cell') return { ...sheet, r: a.r0, c: a.c0, absR: a.ar0, absC: a.ac0 }
  return { ...sheet, r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1 }
}

/** Every cell/range the formula reads directly (static references; INDIRECT/OFFSET targets are dynamic). */
export function references(ast: Ast): (CellRef | RangeRef)[] {
  const out: (CellRef | RangeRef)[] = []
  const walk = (n: Ast): void => {
    switch (n.type) {
      case 'ref':
        out.push(toRef(n.ref))
        break
      case 'range':
        if (n.left.type === 'ref' && n.right.type === 'ref' && sameSheet(n.left.ref.sheet, n.right.ref.sheet)) {
          const l = n.left.ref
          const r = n.right.ref
          out.push(
            toRef({ ...l, kind: 'area', r0: Math.min(l.r0, r.r0), c0: Math.min(l.c0, r.c0), r1: Math.max(l.r1, r.r1), c1: Math.max(l.c1, r.c1) }),
          )
        } else {
          walk(n.left)
          walk(n.right)
        }
        break
      case 'unary':
      case 'percent':
        walk(n.arg)
        break
      case 'binary':
        walk(n.left)
        walk(n.right)
        break
      case 'union':
        n.items.forEach(walk)
        break
      case 'call':
        n.args.forEach(walk)
        break
      case 'invoke':
        walk(n.fn)
        n.args.forEach(walk)
        break
    }
  }
  walk(ast)
  return out
}

/** The names a formula uses that are not references: defined names, tables, structured references, and the functions it calls. */
export function namesIn(ast: Ast): { name: string; sheet?: string; call: boolean }[] {
  const out: { name: string; sheet?: string; call: boolean }[] = []
  const walk = (n: Ast): void => {
    switch (n.type) {
      case 'name':
        out.push({ name: n.name, sheet: n.sheet, call: false })
        break
      case 'unary':
      case 'percent':
        walk(n.arg)
        break
      case 'binary':
      case 'range':
        walk(n.left)
        walk(n.right)
        break
      case 'union':
        n.items.forEach(walk)
        break
      case 'call':
        out.push({ name: n.name, call: true })
        n.args.forEach(walk)
        break
      case 'invoke':
        walk(n.fn)
        n.args.forEach(walk)
        break
    }
  }
  walk(ast)
  return out
}
