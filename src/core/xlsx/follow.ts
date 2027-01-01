/**
 * What else in a workbook points at the cells of a sheet, besides formulas: filters, links, validations, conditional
 * formats and page breaks of the sheet itself (and, on the other sheets, the formulas of their conditional formats and
 * validations and the locations of their links, which may name it); the ones Excel 2010 and later keep in a sheet's
 * extension list (x14 validations, conditional formats, sparklines); defined names (named ranges, print areas),
 * tables, pivot tables and the source of their cache, the anchors of pictures and charts, the cells a chart draws, the
 * cells form controls and shapes are linked to.
 *
 * THIS FILE IS THE LIST OF THOSE PLACES for a move and a sort: `HOLDERS`, `REF_ATTR`, `FORMULAS` and the walk over a
 * sheet's XML (`followNodes`), and `followParts` for the other parts. What moves them is a `Transform` (rows / columns
 * inserted or deleted, a sheet renamed or deleted, a range moved, rows sorted), which `rewriteFor` turns into the few
 * questions the walk asks. A new place that holds references in a sheet or a part is one entry here.
 * Two things still go beside the walk: the validations the model holds are asked about by `followValidations` for a
 * move, but rows / columns inserted or deleted, renames and deletions rewrite them beside it (`shiftValidations`,
 * `mapValidations`); and a duplicated sheet's own name is rewritten by `duplicateXml`, which has its own list of
 * elements. Comments, which are the editor's, move with their cells there.
 *
 * Left as the file has it, on purpose: the references of other workbooks (`xl/externalLinks`: they name cells of
 * files we do not hold) and consolidation `dataRef`s (rare). Scenarios follow rows and columns inserted and deleted,
 * not a range moved.
 */
import { fitDrawing, type Measure } from './anchors'
import { byTop, originOf, type Corner } from './cond-area'
import { refsBack, sharedEnds } from './formula'
import { relsPathFor, type OpcPackage, type Rel } from '../opc'
import { decodeEntities } from '../xml'
import { escAttr, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, textContent, el, type RChild, type RNode, xText } from '../raw'
import { columnRenamer, dropSheetInFormula, growRanges, moveRefsInFormula, refsIn, renameSheetInFormula, shiftFormula, shiftName, stretched, translateFormula, translateRule, type ColumnRename, type GrowOp, type MoveOp } from './formula'
import { runsOf } from './filtered'
import type { Range } from './types'
import { colName, decodeColumn, decodeX, encodeColumn, MAX_COL, MAX_ROWS, parseRef } from './workbook'

/** rows or columns inserted (delta > 0) or deleted (delta < 0) at `at` */
export interface Shift {
  axis: 'row' | 'col'
  at: number
  delta: number
  /** the sheet's `rowLimit`, where it is not Excel's */
  rows?: number
  /** of rows inserted right under the header row of tables: their columns (what ends there takes no row, see `grown`) */
  heads?: [number, number][]
}

/** the last row / column of the sheet of a shift */
const lastOf = (s: Shift, axis = s.axis) => (axis === 'row' ? s.rows ?? MAX_ROWS : MAX_COL) - 1

/** a part rewritten by an edit: its text before and after (undoing puts the first back) */
export interface PartEdit {
  path: string
  prev: string
  next: string
}

/** index after the shift; null when it is among those deleted */
function shiftIndex(x: number, s: Shift): number | null {
  if (s.delta >= 0) return x >= s.at ? x + s.delta : x
  return x < s.at ? x : x < s.at - s.delta ? null : x + s.delta
}

/** inclusive span after the shift (an insert inside it widens it, a delete narrows it); null when all of it is deleted */
function shiftSpan(a: number, b: number, s: Shift, max: number): [number, number] | null {
  if (s.delta >= 0) {
    if (a >= s.at) a += s.delta
    if (b >= s.at) b += s.delta
    return a > max ? null : [a, Math.min(b, max)]
  }
  const end = s.at - s.delta
  if (b < s.at) return [a, b]
  if (a >= end) return [a + s.delta, b + s.delta]
  const na = a < s.at ? a : s.at
  const nb = b < end ? s.at - 1 : b + s.delta
  return nb < na ? null : [na, nb]
}

const RANGE = /^\$?([A-Za-z]{1,3})\$?(\d{1,10})(?::\$?([A-Za-z]{1,3})\$?(\d{1,10}))?$/
const WHOLE = /^\$?(?:([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})|(\d{1,10}):\$?(\d{1,10}))$/

/**
 * One range of a list with its corners: whole columns or rows may come without them (`B:C`, `3:3`), which Excel reads
 * as `B1:C1048576` and `A3:XFD3`, and writes so.
 */
export const withCorners = (text: string) =>
  text.replace(WHOLE, (_, c0?: string, c1?: string, r0?: string, r1?: string) => (c0 ? `${c0}1:${c1}${MAX_ROWS}` : `A${r0}:${colName(MAX_COL - 1)}${r1}`))

/**
 * A rule (validation, conditional format) on cells that end right before rows / columns inserted goes on over them, as
 * the format they take from there does (Excel). Under the header row of a table that format is the data's, not its.
 */
function grown(span: [number, number], s: Shift, cols: [number, number]): [number, number] {
  if (s.delta <= 0 || span[1] !== s.at - 1 || s.heads?.some(([a, b]) => cols[0] >= a && cols[1] <= b)) return span
  return [span[0], Math.min(s.at + s.delta - 1, lastOf(s))]
}

/** One range of a list (`A1`, `B2:C9`) after the shift; null when deleted; the text itself when it is not a range. */
function shiftRange(text: string, s: Shift, rule?: boolean): string | null {
  const m = RANGE.exec(withCorners(text))
  if (!m) return text
  const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
  const [r1, c1] = m[3] ? parseRef(`${m[3].toUpperCase()}${m[4]}`) : [r0, c0]
  let rows = s.axis === 'row' ? shiftSpan(r0, r1, s, lastOf(s)) : ([r0, r1] as [number, number])
  let cols = s.axis === 'col' ? shiftSpan(c0, c1, s, lastOf(s)) : ([c0, c1] as [number, number])
  if (!rows || !cols) return null
  if (rule && s.axis === 'row') rows = grown(rows, s, [c0, c1])
  else if (rule) cols = grown(cols, s, [-1, -1])
  const a = `${colName(cols[0])}${rows[0] + 1}`
  const b = `${colName(cols[1])}${rows[1] + 1}`
  return m[3] || a !== b ? `${a}:${b}` : a
}

/** A list of ranges (`sqref`, `ref`: space separated) after the shifts; null when none is left. */
export function shiftSqref(text: string, shifts: Shift[], rule?: boolean): string | null {
  let parts = text.trim().split(/\s+/)
  for (const s of shifts) parts = parts.flatMap((p) => shiftRange(p, s, rule) ?? [])
  return parts.length ? parts.join(' ') : null
}

/** a change of where cells are, or of what their sheet is called: what every place in the list follows */
export type Transform =
  /** rows / columns of `sheet`: what is on them when it is the one walked, and what names them wherever it is */
  | { kind: 'shift'; sheet: string; shift: Shift }
  | { kind: 'rename'; from: string; to: string }
  /** the sheet is deleted; `order`: the sheets' names in the order of the tabs, the deleted one among them */
  | { kind: 'drop'; sheet: string; order?: readonly string[] }
  /** a range cut and pasted */
  | { kind: 'move'; move: MoveOp }
  /** the rows of `range` of `sheet` sorted: row `i` of the range goes to row `to[i]` of it */
  | { kind: 'sort'; sheet: string; range: Range; to: number[] }
  /** columns of tables renamed or gone, tables gone: what names them follows (see `columnRenamer`) */
  | { kind: 'columns'; renames: ColumnRename[] }
  /** a table took rows in at its end, or gave them back: the ranges over whole columns of it end where it ends (see `growRanges`) */
  | { kind: 'grow'; op: GrowOp }

/**
 * How an element is on its cells, which is what decides whether it follows a move or a sort:
 * - `rule`: a property each cell has, whose formulas read relative to the first of them (conditional formats,
 *   validations): the cells that move take it along, those that stay keep it
 * - `cell`: a property each cell has, without such formulas (ignored errors, watches, sparklines)
 * - `link`: as `cell`, and a sort takes it with its row too (hyperlinks), as it does a `rule`
 * - `block`: said of a block as a whole (filters, sort states, protected ranges, tables…): it follows rows and columns
 *   inserted and deleted, and is left where it is by a move or a sort
 */
export type Kind = 'rule' | 'cell' | 'link' | 'block'

/** elements that say which cells they are on (by attribute `REF_ATTR`, or by a child `<xm:sqref>`): any other is a `block` */
const HOLDERS: Record<string, Kind> = {
  conditionalFormatting: 'rule', dataValidation: 'rule', hyperlink: 'link', ignoredError: 'cell', cellWatch: 'cell', sparkline: 'cell',
}
/** elements naming the cells they apply to, by the attribute that does */
const REF_ATTR: Record<string, string> = {
  autoFilter: 'ref', sortState: 'ref', sortCondition: 'ref', hyperlink: 'ref', dataValidation: 'sqref', conditionalFormatting: 'sqref', protectedRange: 'sqref',
  ignoredError: 'sqref', cellWatch: 'r', inputCells: 'r',
}
/**
 * lists that go when their last entry does (a list without one is not valid), and the attribute counting the entries.
 * (`conditionalFormattings`, `sparklines` and `sparklineGroups` are those of the extension list: x14.)
 */
const LISTS: Record<string, string | undefined> = {
  hyperlinks: undefined, dataValidations: 'count', protectedRanges: undefined, ignoredErrors: undefined, rowBreaks: 'count', colBreaks: 'count',
  cellWatches: undefined, scenarios: undefined, scenario: 'count', conditionalFormattings: undefined, sparklines: undefined, sparklineGroups: undefined,
}
/**
 * elements whose text is a formula. In the extension list (x14) a formula is `<xm:f>`, also inside `<x14:formula1>` and
 * `<x14:cfvo>`: an element that holds elements is not the formula, its `<xm:f>` is.
 */
const FORMULAS = new Set(['formula', 'formula1', 'formula2', 'f'])

/**
 * Where (a part of) an element is after a change: on which cells of which sheet, and how its formulas read there.
 * `first`: the cell its formulas are written for, where the change may have cut a rule in pieces.
 */
export interface Piece {
  sheet: string
  areas: string
  formula: (text: string) => string
  first?: Corner
  /** of an element cut in pieces, this one went with the cells moved: what names it gets a new one (`renew`) */
  renew?: (id: string) => string
}

/** what the walk asks of a change. `home`: the sheet that holds what is asked about, as it is called before the change */
export interface Rewrite {
  /** `at`: the cell the formula is written for, where it is one of a cell */
  formula(text: string, home: string, at?: { r: number; c: number }): string
  /** the text of a defined name, whose relative parts are not cells (`shiftName`) */
  name(text: string): string
  /** `leaves`: whether this element can go to another sheet (else it stays when its cells do) */
  place(areas: string, home: string, kind: Kind, leaves: boolean): Piece[]
  /** the location of a link to a place (`outside`: in another file, beside an address); null: the link goes */
  location(text: string, home: string, outside: boolean): string | null
  /** a page break above row / left of column `id` of `home` */
  brk(id: number, axis: 'row' | 'col', home: string): number
  /** the data of a pivot cache: cells of a sheet */
  source(sheet: string, ref: string): { sheet: string; ref: string }
  /** what an element that says its cells becomes, word for word, where that is known (a sort taken back, see `toldBy`) */
  told?(xml: string): string[] | undefined
  /** set when a rule stays on its cells though they move (see `sortedRule`): one who takes the change back is to know */
  stayed?: boolean
}

/** the cells a link is split into, at most: as many links as Excel keeps on a sheet */
export const MAX_SPLIT = 65_530

/**
 * The cells of `g`, each as a range of its own, row by row; undefined when they are over `MAX_SPLIT`. A link over
 * several cells that an edit reaches is split into all of them, not into the rectangles left around what was reached:
 * those would depend on the order of two edits that two copies of a room apply in either order.
 */
export function cellsOf(g: Range): Range[] | undefined {
  if ((g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1) > MAX_SPLIT) return undefined
  const out: Range[] = []
  for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) out.push({ r0: r, c0: c, r1: r, c1: c })
  return out
}

const sameName = (a: string, b: string) => a.toLowerCase() === b.toLowerCase()

const meets = (a: Range, b: Range) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0

/** what is left of `g` outside `cut`: above it, left and right of it, under it */
export function outside(g: Range, cut: Range): Range[] {
  if (!meets(g, cut)) return [g]
  const out: Range[] = []
  const r0 = Math.max(g.r0, cut.r0)
  const r1 = Math.min(g.r1, cut.r1)
  if (g.r0 < cut.r0) out.push({ r0: g.r0, c0: g.c0, r1: cut.r0 - 1, c1: g.c1 })
  if (g.c0 < cut.c0) out.push({ r0, c0: g.c0, r1, c1: cut.c0 - 1 })
  if (g.c1 > cut.c1) out.push({ r0, c0: cut.c1 + 1, r1, c1: g.c1 })
  if (g.r1 > cut.r1) out.push({ r0: cut.r1 + 1, c0: g.c0, r1: g.r1, c1: g.c1 })
  return out
}

/** the ranges of a list; undefined when one of them is not one (what cannot be read is left as it is) */
export function areasOf(text: string): Range[] | undefined {
  const out: Range[] = []
  for (const part of text.trim().split(/\s+/)) {
    const m = RANGE.exec(withCorners(part))
    if (!m) return undefined
    const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
    const [r1, c1] = m[3] ? parseRef(`${m[3].toUpperCase()}${m[4]}`) : [r0, c0]
    out.push({ r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) })
  }
  return out
}

const areaText = (g: Range) => {
  const a = `${colName(g.c0)}${g.r0 + 1}`
  const b = `${colName(g.c1)}${g.r1 + 1}`
  return a === b ? a : `${a}:${b}`
}

const as = (sheet: string, areas: string, formula: (text: string) => string): Piece => ({ sheet, areas, formula })

/** the cells rows / columns deleted take with them; inserted: none */
export function deletedBy(s: Shift): Range | undefined {
  if (s.delta >= 0) return undefined
  const end = s.at - s.delta - 1
  return s.axis === 'row' ? { r0: s.at, c0: 0, r1: end, c1: MAX_COL - 1 } : { r0: 0, c0: s.at, r1: lastOf(s, 'row'), c1: end }
}

/** a formula of a rule written for the cell `origin`, written for `first` */
const writtenFor = (text: string, origin: Corner, first: Corner) => translateRule(text, first.r0 - origin.r0, first.c0 - origin.c0)

/** the cells a rule on `areas` is read for, as distances from `first`, the one its formulas are written for */
const sweepOf = (areas: Range[], first: Corner) =>
  areas.reduce(
    (s, g) => ({ r0: Math.min(s.r0, g.r0 - first.r0), c0: Math.min(s.c0, g.c0 - first.c0), r1: Math.max(s.r1, g.r1 - first.r0), c1: Math.max(s.c1, g.c1 - first.c0) }),
    { r0: 0, c0: 0, r1: 0, c1: 0 },
  )

/** the ranges with those of the same columns that touch or overlap made one, top to bottom */
export function joined(ranges: Range[]): Range[] {
  const out: Range[] = []
  for (const g of ranges.sort((a, b) => a.c0 - b.c0 || a.c1 - b.c1 || a.r0 - b.r0)) {
    const last = out[out.length - 1]
    if (last && last.c0 === g.c0 && last.c1 === g.c1 && g.r0 <= last.r1 + 1) last.r1 = Math.max(last.r1, g.r1)
    else out.push({ ...g })
  }
  return out.sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0)
}

/** the ranges a sort may leave of a rule, at most: a file with a rule on more of them is slow to open, here and in Excel */
const SORTED_MAX = 1000

/**
 * A rule after the rows of `range` were sorted (row `i` of it went to row `to[i]`): each cell takes it along, as it
 * takes its format. Undefined where it is on the same cells as before, as a rule on whole columns of the range is, and
 * where it would be scattered over more than `SORTED_MAX` ranges: that one stays on the cells it is on (`stays`).
 */
function sortedRule(sheet: string, areas: string, range: Range, to: number[], stays: () => void): Piece | undefined {
  const list = areasOf(areas)
  if (!list) return undefined
  let moved = false
  const inside: Range[] = []
  for (const g of list) {
    if (!meets(g, range)) continue
    const [r0, r1] = [Math.max(g.r0, range.r0), Math.min(g.r1, range.r1)]
    // (on all the rows: in any order they are the same)
    if (r0 === range.r0 && r1 === range.r1) {
      inside.push({ r0, c0: Math.max(g.c0, range.c0), r1, c1: Math.min(g.c1, range.c1) })
      continue
    }
    const rows: number[] = []
    for (let r = r0; r <= r1; r++) rows.push(range.r0 + to[r - range.r0])
    const runs = runsOf(rows)
    if (runs.length !== 1 || runs[0][0] !== r0 || runs[0][1] !== r1) moved = true
    for (const [a, b] of runs) inside.push({ r0: a, c0: Math.max(g.c0, range.c0), r1: b, c1: Math.min(g.c1, range.c1) })
  }
  if (!moved) return undefined
  const next = joined([...list.flatMap((g) => outside(g, range)), ...inside])
  if (next.length > Math.max(SORTED_MAX, list.length)) {
    stays()
    return undefined
  }
  const [origin, first] = [originOf(list), originOf(next)]
  return { sheet, areas: next.map(areaText).join(' '), formula: (f) => writtenFor(f, origin, first), first }
}

/** whether `next` reads nowhere where `was` read somewhere */
export const lost = (was: string, next: string) => next.split('#REF!').length > was.split('#REF!').length

/**
 * A row (column) of a rule on the cells `ranges` from which none of the relative references of `was`, its formula as
 * row (column) `from` reads it, goes round the end of the sheet: `from` itself, or the first that has all it reads on
 * its own side of the change `s` (else the first there is). "Greater than the cell above" on `A1:A10` is
 * `A1>A1048576`: what becomes of it when rows move is told by `A2>A1`, or `A4>A3`. `from` too where there is none
 * (the rule is on row 1 only: it does mean the last row).
 */
function unwound(was: string, from: number, ranges: Range[], s: Shift, reads: (sheet?: string) => boolean): number {
  const row = s.axis === 'row'
  const size = row ? MAX_ROWS : MAX_COL
  let [round, low, high] = [false, 0, 0]
  for (const x of refsIn(was)) {
    if (!reads(x.sheet) || x.kind === (row ? 'cols' : 'rows')) continue
    for (const [at, fixed] of row ? [[x.r0, x.ar0], [x.r1, x.ar1]] as const : [[x.c0, x.ac0], [x.c1, x.ac1]] as const) {
      if (fixed) continue
      // (more than half a sheet below is above, the other way round. What the first row reads round the lower end tells
      // nothing: the rows after it go round there too)
      const far = at - from
      const by = far > size / 2 ? far - size : far
      if (by !== far) round = true
      low = Math.min(low, by)
      high = Math.max(high, by)
    }
  }
  if (!round) return from
  const end = s.delta < 0 ? s.at - s.delta : s.at
  /** the first of them from which nothing is read before row `top` */
  const first = (top: number) => {
    const spans = ranges.map((g) => (row ? [g.r0, g.r1] : [g.c0, g.c1])).filter(([, b]) => b >= top - low)
    return spans.reduce((i, [a]) => Math.min(i, Math.max(a, top - low)), Infinity)
  }
  const [near, past] = [first(0), first(end)]
  const at = near + high < s.at || past + high >= size ? near : past
  return at + high < size ? at : from
}

/**
 * How far from row (column) `from` of a rule another one may keep a reference that this one loses to the deletion
 * `s`. A relative reference to row `p` reads past the deleted rows from the cell on that is as far down as `p` is
 * before their end (or before them, as far up); the rule may have no cell there but in another range. First come the
 * cells that have all they read on their own side of the deletion, as most of a rule do: they read as far from
 * themselves as before; each kind nearest first. None: a reference that is the same for every cell is lost for all.
 * `was`: the formula as `from` reads it.
 */
function awayFrom(was: string, from: number, left: Range[], s: Shift, sheet: string, home: string): number[] {
  const row = s.axis === 'row'
  const end = s.at - s.delta
  /** the cell itself, and where it reads */
  const reads = [from]
  for (const x of refsIn(was)) {
    if (!sameName(x.sheet ?? home, sheet)) continue
    const [a, b, fixedA, fixedB] = row ? [x.r0, x.r1, x.ar0, x.ar1] : [x.c0, x.c1, x.ac0, x.ac1]
    if (fixedA && fixedB && a >= s.at && b < end) return []
    if (!fixedA) reads.push(a)
    if (!fixedB) reads.push(b)
  }
  const out = new Set(reads.flatMap((p) => [end - p, s.at - 1 - p]))
  let [low, high] = [0, 0]
  for (const g of left) {
    const [a, b] = row ? [g.r0 - from, g.r1 - from] : [g.c0 - from, g.c1 - from]
    out.add(a).add(b)
    low = Math.min(low, a)
    high = Math.max(high, b)
  }
  const [top, bottom] = [Math.min(...reads), Math.max(...reads)]
  // (one that reads round the end of the sheet tells nothing: see `unwound`)
  low = Math.max(low, -top)
  high = Math.min(high, (row ? MAX_ROWS : MAX_COL) - 1 - bottom)
  const apart = (d: number) => (top + d >= end || bottom + d < s.at ? 0 : 1)
  return [...out].filter((d) => d >= low && d <= high).sort((a, b) => apart(a) - apart(b) || Math.abs(a) - Math.abs(b))
}

/**
 * The formula most cells of a rule have after rows were inserted or deleted, as `formula` gives it for a row, written
 * for the first cell. They do not all have one: `A2<>A1` on `A2:A8` is `A3<>A1` for the first cell when a row is put in
 * above it, and `A4<>A3`, the row above as before, for the next. Excel makes a rule of its own for each kind; here the
 * others follow the most. Rows put in between two of the rule count as the one above them, whose rule Excel gives
 * them. `was`: the formula as row `from` reads it, whose kind is taken where two have as many.
 */
function mostRead(was: string, from: number, left: Range[], s: Shift, sheet: string, home: string, formula: (row: number) => string | undefined): string {
  const end = s.at - Math.min(s.delta, 0)
  // the rows at which another kind begins: the row itself, or one it reads, is past the change or round the end of the sheet
  const starts = new Set([s.at, end])
  const reads = [from]
  for (const x of refsIn(was)) if (sameName(x.sheet ?? home, sheet)) for (const [at, fixed] of [[x.r0, x.ar0], [x.r1, x.ar1]] as const) if (!fixed) reads.push(at)
  for (const at of reads) for (const edge of [0, s.at, end, MAX_ROWS]) starts.add(from + edge - at)
  const kinds = new Map<string, number>()
  const own = formula(from)!
  for (const g of left) {
    const width = g.c1 - g.c0 + 1
    const count = (row: number, n: number) => {
      const f = formula(row)
      if (f !== undefined) kinds.set(f, (kinds.get(f) ?? 0) + n * width)
    }
    const rows = [g.r0, ...[...starts].filter((r) => r > g.r0 && r <= g.r1).sort((a, b) => a - b), g.r1 + 1]
    for (let i = 0; i + 1 < rows.length; i++) count(rows[i], rows[i + 1] - rows[i])
    if (s.delta > 0 && g.r0 < s.at && s.at <= g.r1) count(s.at - 1, s.delta)
  }
  let most = own
  for (const [f, n] of kinds) if (n > (kinds.get(most) ?? 0)) most = f
  return most
}

/**
 * A formula of a rule of the sheet `home` after the rows or columns `s` of `sheet` were inserted or deleted. It is
 * written for the corner of `ranges` before it, and for `to`, the corner of the cells the rule is on then, after it;
 * `left`: those of its cells that are not deleted, where they were. A reference the first cell lost may be one that
 * other cells keep, as each reads its own: the formula is then that of such a cell (see `awayFrom`), written for the
 * first one. `A2<>A1` stays that when row 2 goes; where the rule then begins in row 1, it is `A1<>A1048576`. Where it
 * lost none, it is that of most of the rows (see `mostRead`). Of columns it is that of the first cell, as Excel has it.
 */
export function shiftRuleFormula(text: string, ranges: Range[], left: Range[], to: Corner, s: Shift, sheet: string, home: string): string {
  const row = s.axis === 'row'
  const own = sameName(sheet, home)
  const [origin, first] = [originOf(ranges), originOf(left)]
  const at = (r: number, c: number) => {
    const was = writtenFor(text, origin, { r0: r, c0: c })
    return { was, now: shiftFormula(was, { sheet, formulaSheet: home, ...s }) }
  }
  /** the formula `now` of the cell (r, c), which is not deleted, written for the first one */
  const written = (now: string, r: number, c: number) => translateRule(now, to.r0 - (own && row ? shiftIndex(r, s)! : r), to.c0 - (own && !row ? shiftIndex(c, s)! : c))
  const from = row ? first.r0 : first.c0
  const start = unwound(writtenFor(text, origin, first), from, left, s, (x) => sameName(x ?? home, sheet))
  const [r0, c0] = row ? [start, first.c0] : [first.r0, start]
  const { was, now } = at(r0, c0)
  // (on a sheet that is not its own the cells stay: no two of them read as far from themselves after it)
  if (!lost(was, now)) return own && row ? mostRead(was, start, left, s, sheet, home, (r) => {
    const g = left.find((g) => r >= g.r0 && r <= g.r1)!
    const c = Math.min(Math.max(first.c0, g.c0), g.c1)
    const other = at(r, c)
    return lost(other.was, other.now) ? undefined : written(other.now, r, c)
  }) : written(now, r0, c0)
  for (const d of awayFrom(was, start, left, s, sheet, home)) {
    const i = start + d
    // (in the column of the first cell where a range has it, else in the nearest of the range)
    const line = left.filter((g) => (row ? i >= g.r0 && i <= g.r1 : i >= g.c0 && i <= g.c1))
    const across = new Set(line.map((g) => (row ? Math.min(Math.max(first.c0, g.c0), g.c1) : Math.min(Math.max(first.r0, g.r0), g.r1))))
    const side = row ? first.c0 : first.r0
    for (const k of [...across].sort((a, b) => Math.abs(a - side) - Math.abs(b - side))) {
      const [r, c] = row ? [i, k] : [k, i]
      const other = at(r, c)
      if (!lost(other.was, other.now)) return written(other.now, r, c)
    }
  }
  return written(now, r0, c0)
}

/** an id made from `old` and the move, in the form of a GUID: the same on every copy that makes the move */
function renewed(old: string, seed: string): string {
  const hex = [1, 2, 3, 4].map((k) => {
    let h = 0x811c9dc5 ^ k
    for (const ch of `${k}\n${old}\n${seed}`) h = Math.imul(h ^ ch.charCodeAt(0), 0x01000193)
    return (h >>> 0).toString(16).padStart(8, '0')
  }).join('').toUpperCase()
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`
}

export function rewriteFor(t: Transform): Rewrite {
  const same: Rewrite = {
    formula: (text) => text,
    name: (text) => same.formula(text, ''),
    place: (areas, home) => [as(home, areas, (f) => same.formula(f, home))],
    location: (text, home) => same.formula(text, home),
    brk: (id) => id,
    source: (sheet, ref) => ({ sheet, ref }),
  }
  switch (t.kind) {
    case 'shift': {
      const { sheet, shift } = t
      same.formula = (text, home) => shiftFormula(text, { sheet, formulaSheet: home, ...shift })
      same.name = (text) => shiftName(text, { sheet, ...shift })
      same.place = (areas, home, kind) => {
        const own = sameName(home, sheet)
        const next = own ? shiftSqref(areas, [shift], kind === 'rule') : areas
        if (next === null) return []
        const [list, to] = kind === 'rule' ? [areasOf(areas), areasOf(next)] : []
        if (!list || !to) return [as(home, next, (f) => same.formula(f, home))]
        const gone = own ? deletedBy(shift) : undefined
        const left = gone ? list.flatMap((g) => outside(g, gone)) : list
        return [as(home, next, (f) => shiftRuleFormula(f, list, left, originOf(to), shift, sheet, home))]
      }
      same.brk = (id, axis, home) => (axis === shift.axis && sameName(home, sheet) ? (shiftIndex(id, shift) ?? shift.at) : id)
      same.source = (on, ref) => ({ sheet: on, ref: (sameName(on, sheet) ? shiftSqref(ref, [shift]) : null) ?? ref })
      return same
    }
    case 'rename': {
      same.formula = (text) => renameSheetInFormula(text, t.from, t.to)
      same.source = (on, ref) => ({ sheet: sameName(on, t.from) ? t.to : on, ref })
      return same
    }
    case 'drop': {
      same.formula = (text) => dropSheetInFormula(text, t.sheet, t.order)
      // a link to a place on the sheet that is gone leads nowhere: it goes (the text of its cell stays)
      same.location = (text, _home, out) => (out || same.formula(text, '') === text ? text : null)
      return same
    }
    case 'move': {
      const m = t.move
      const from: Range = { r0: m.r0, c0: m.c0, r1: m.r1, c1: m.c1 }
      const to: Range = { r0: m.r0 + m.dr, c0: m.c0 + m.dc, r1: m.r1 + m.dr, c1: m.c1 + m.dc }
      const carried = (g: Range): Range => ({ r0: g.r0 + m.dr, c0: g.c0 + m.dc, r1: g.r1 + m.dr, c1: g.c1 + m.dc })
      same.formula = (text, home) => moveRefsInFormula(text, m, home, home, true)
      // (the relative parts of a defined name say how far from the cell that uses it: cells moved change none of them)
      same.name = (text) => moveRefsInFormula(text, m, '', '', true, undefined, (a) => a.ar0 && a.ac0 && a.ar1 && a.ac1)
      // (a link goes on leading to the cells it named, also once others were put there)
      same.location = (text, home, out) => (out ? text : moveRefsInFormula(text, { ...m, over: false }, home, home, true))
      const seed = [m.from, m.to, m.r0, m.c0, m.r1, m.c1, m.dr, m.dc].join(',')
      same.place = (areas, home, kind, leaves) => {
        const list = areasOf(areas)
        // (a rule's formulas are read for every cell it is on: what they read is judged over all of them)
        // (the cell the rule's formulas are written for now)
        const origin = list && originOf(list)
        const rule = kind === 'rule' && list ? { list, sweep: sweepOf(list, origin!) } : undefined
        const stays = [as(home, areas, (f) => (rule ? moveRefsInFormula(f, m, home, home, true, rule.sweep) : same.formula(f, home)))]
        if (kind === 'block' || !list) return stays
        const here = sameName(home, m.from) && (leaves || sameName(m.from, m.to))
        const there = sameName(home, m.to)
        if (!(here && list.some((g) => meets(g, from))) && !(there && list.some((g) => meets(g, to)))) return stays
        // the cells cut take what is on them along; what was on the cells pasted over is gone with them
        const left = list.flatMap((g) => {
          let out = here ? outside(g, from) : [g]
          if (there) out = out.flatMap((x) => outside(x, to))
          return out
        })
        const taken = here ? list.filter((g) => meets(g, from)).map((g) => ({ r0: Math.max(g.r0, from.r0), c0: Math.max(g.c0, from.c0), r1: Math.min(g.r1, from.r1), c1: Math.min(g.c1, from.c1) })) : []
        // each piece on its own: its formulas written for the corner of its cells, and judged over them (where they were)
        const piece = (cells: Range[], sheet: string, after: Range[]): Piece => {
          const first = originOf(cells)
          const sweep = kind === 'rule' ? sweepOf(cells, first) : undefined
          const formula = (f: string) => moveRefsInFormula(kind === 'rule' ? writtenFor(f, origin!, first) : f, m, sheet, home, true, sweep)
          return { ...as(sheet, after.map(areaText).join(' '), formula), first: originOf(after) }
        }
        const out: Piece[] = []
        // (a link is on one range, never on a list of them: an element for each, of its cells: see `cellsOf`)
        const each = (cells: Range[]) => (kind === 'link' ? cells.flatMap((g) => cellsOf(g) ?? [g]).map((g) => [g]) : cells.length ? [cells] : [])
        for (const part of each(left)) {
          const cells = kind === 'rule' ? [...part].sort(byTop) : part
          out.push(piece(cells, home, cells))
        }
        for (const part of each(taken)) {
          const cells = kind === 'rule' ? [...part].sort(byTop) : part
          out.push({ ...piece(cells, m.to, cells.map(carried)), ...(left.length ? { renew: (id: string) => renewed(id, seed) } : {}) })
        }
        return out.sort((a, b) => a.first!.r0 - b.first!.r0 || a.first!.c0 - b.first!.c0)
      }
      same.source = (on, ref) => {
        const g = areasOf(ref)
        if (!sameName(on, m.from) || g?.length !== 1) return { sheet: on, ref }
        if (g[0].r0 >= from.r0 && g[0].r1 <= from.r1 && g[0].c0 >= from.c0 && g[0].c1 <= from.c1) return { sheet: m.to, ref: areaText(carried(g[0])) }
        const ends = sameName(m.from, m.to) ? stretched({ ...g[0], kind: 'area' }, m) : undefined
        const { r0, c0, r1, c1 } = g[0]
        return { sheet: on, ref: ends ? areaText({ r0: r0 + (ends.r0 ? m.dr : 0), c0: c0 + (ends.c0 ? m.dc : 0), r1: r1 + (ends.r1 ? m.dr : 0), c1: c1 + (ends.c1 ? m.dc : 0) }) : ref }
      }
      return same
    }
    case 'columns': {
      const rename = columnRenamer(t.renames)
      same.formula = (text) => rename(text)
      return same
    }
    case 'grow': {
      const { op } = t
      same.formula = (text, home, at) => growRanges(text, op, home, at)
      // (the relative parts of a defined name say how far from the cell that uses it)
      same.name = (text) => growRanges(text, op, '', undefined, true)
      same.place = (areas, home, kind) => [as(home, areas, (f) => growRanges(f, op, home, undefined, kind === 'rule'))]
      // (a link leads to the cells it named)
      same.location = (text) => text
      return same
    }
    case 'sort': {
      const { sheet, range, to } = t
      same.place = (areas, home, kind) => {
        const stays = () => void (same.stayed = true)
        if (kind === 'rule' && sameName(home, sheet)) return [sortedRule(home, areas, range, to, stays) ?? as(home, areas, (f) => f)]
        const list = kind === 'link' && sameName(home, sheet) ? areasOf(areas) : undefined
        const moves = (r: number) => r >= range.r0 && r <= range.r1 && to[r - range.r0] !== r - range.r0
        // (what is on a cell of the sorted ones goes with its row; what is beside them stays. A link over more cells,
        // one of which moves, is split into its cells: see `cellsOf`)
        let moved = false
        const next = list?.flatMap((g) => {
          const sorted = g.c0 <= range.c1 && g.c1 >= range.c0
          let any = false
          for (let r = Math.max(g.r0, range.r0); sorted && !any && r <= Math.min(g.r1, range.r1); r++) any = moves(r)
          const cells = any ? cellsOf(g) : undefined
          if (!cells) return [g]
          moved = true
          return cells.map((x) => (x.c0 >= range.c0 && x.c0 <= range.c1 && moves(x.r0) ? { ...x, r0: range.r0 + to[x.r0 - range.r0], r1: range.r0 + to[x.r0 - range.r0] } : x))
        })
        return moved ? next!.map((g) => as(home, areaText(g), (f) => f)) : [as(home, areas, (f) => f)]
      }
      return same
    }
  }
}

/** several shifts and renames as one change, in the order they were made (`own` tracks the name of the holding sheet) */
function composed(list: { t: Transform; own: boolean }[], name: string): { rw: Rewrite; home: string } {
  const steps: { rw: Rewrite; home: string }[] = []
  let home = name
  for (const { t, own } of list) {
    steps.push({ rw: rewriteFor(t), home })
    if (own && t.kind === 'rename') home = t.to
  }
  const rw: Rewrite = {
    formula: (text) => steps.reduce((f, s) => s.rw.formula(f, s.home), text),
    name: (text) => steps.reduce((f, s) => s.rw.name(f), text),
    place: (areas, _home, kind) => {
      let a = areas
      const formulas: Piece['formula'][] = []
      for (const s of steps) {
        const p = s.rw.place(a, s.home, kind, false)
        if (!p.length) return []
        a = p[0].areas
        formulas.push(p[0].formula)
      }
      // (each step on its own, in turn: what a rule's formulas are written for may change at any of them)
      return [as(name, a, (f) => formulas.reduce((x, step) => step(x), f))]
    },
    location: (text) => rw.formula(text, name),
    brk: (id, axis) => steps.reduce((x, s) => s.rw.brk(x, axis, s.home), id),
    source: (sheet, ref) => steps.reduce((x, s) => s.rw.source(x.sheet, x.ref), { sheet, ref }),
  }
  return { rw, home: name }
}

/** the corner of the cells of two pieces */
export const cornerOf = (a: Corner | undefined, b: Corner | undefined): Corner | undefined => a && b && originOf([a, b])

/** the formulas of piece `p` as they read from the cell `first` instead of its own */
export const anchoredAt = (p: Piece, first: Corner | undefined) => (text: string) => (p.first && first ? translateRule(p.formula(text), first.r0 - p.first.r0, first.c0 - p.first.c0) : p.formula(text))

const clone = (n: RNode): RNode => ({ ...n, c: n.c.map((k) => (isNode(k) ? clone(k) : k)) })

/** whether an element of a sheet can go to another one: a link, and a conditional format that says nothing in extensions */
const canLeave = (n: RNode) => (local(n.q) === 'hyperlink' || (local(n.q) === 'conditionalFormatting' && getAttr(n, 'sqref') !== undefined && !serialize([n]).includes('extLst')))

/**
 * Elements of a sheet (called `home`), as `rw` moves what they say. `left`: gets those that went to another sheet
 * (with the sheet), taken out of what is returned.
 */
export function followNodes(nodes: RChild[], rw: Rewrite, home: string, left?: { sheet: string; node: RNode }[]): RChild[] {
  const walk = (list: RChild[], formula: (text: string) => string, out: RChild[] = []): RChild[] => {
    for (const n of list) {
      if (!isNode(n)) {
        out.push(n)
        continue
      }
      const name = local(n.q)
      const attr = REF_ATTR[name]
      // x14 (extension list): the cells are an element, `<xm:sqref>`, not an attribute; with its cells gone the element is
      const sq = n.c.find((k): k is RNode => isNode(k) && local(k.q) === 'sqref')
      const areas = sq ? textContent(sq) : attr ? getAttr(n, attr) : undefined
      if (areas === undefined) {
        content(n, formula, out)
        continue
      }
      const told = rw.told?.(serialize([n]))
      if (told) {
        out.push(...told.map(nodeOf))
        continue
      }
      const kind = HOLDERS[name] ?? 'block'
      const pieces = rw.place(areas, home, kind, !!left && canLeave(n))
      const made: { sheet: string; node: RNode; areas: string; p: Piece; first?: Corner; renew?: Piece['renew'] }[] = []
      const worked = (formula: (text: string) => string) => {
        const node = pieces.length > 1 ? clone(n) : n
        const kept: RChild[] = []
        content(node, formula, kept)
        return kept.length ? node : undefined
      }
      for (const p of pieces) {
        // (two pieces whose formulas read the same from one cell are one element over both, written for the corner of
        // them all: a colour scale stays one scale. Only an element that may be on a list of ranges: a link is on one.)
        const like = (kind === 'rule' || name === 'ignoredError') && made.find((x) => x.sheet === p.sheet)
        if (like) {
          const node = worked(anchoredAt(p, like.first))
          if (node && serialize([node]) === serialize([like.node])) {
            like.areas += ' ' + p.areas
            like.first = cornerOf(like.first, p.first)
            like.node = worked(anchoredAt(like.p, like.first)) ?? like.node
            continue
          }
        }
        const node = worked(p.formula)
        if (node) made.push({ sheet: p.sheet, node, areas: p.areas, p, first: p.first, renew: p.renew })
      }
      for (const [k, x] of made.entries()) {
        // (an id of a link split is one element's)
        if (k && name === 'hyperlink') x.node.a = x.node.a.replace(/\sxr:uid\s*=\s*("[^"]*"|'[^']*')/, '')
        // (two elements of one rule now: they must not be known by one name)
        if (x.renew && made.length > 1) rename(x.node, x.renew)
        if (x.areas !== areas) {
          const k = x.node.c.find((k): k is RNode => isNode(k) && local(k.q) === 'sqref')
          if (k) k.c = [escText(x.areas)]
          else setAttr(x.node, attr, x.areas)
        }
        if (x.sheet === home) out.push(x.node)
        else left!.push({ sheet: x.sheet, node: x.node })
      }
    }
    return out
  }
  /** the names (`id`, `xr:uid`, the `<x14:id>` that pairs a rule with its extension) an element and what it holds go by */
  const rename = (n: RNode, renew: (id: string) => string) => {
    const name = local(n.q)
    // (not `r:id` of a link: that names a relationship)
    if (name !== 'hyperlink') n.a = n.a.replace(/(\s(?:xr:uid|id)\s*=\s*)"(\{[^"]*\})"/g, (_, pre: string, id: string) => `${pre}"${renew(id)}"`)
    if (name === 'id' && n.c.length && !n.c.some(isNode)) n.c = [escText(renew(textContent(n)))]
    for (const k of n.c) if (isNode(k)) rename(k, renew)
  }
  /**
   * What the list of scenarios says of them, some of `were` being gone with all the cells they set: which is the current
   * one and which was shown last, by their places in it, and the cells of the summary (`sqref`), without which the list stays.
   */
  const scenarios = (n: RNode, were: RNode[]) => {
    const areas = getAttr(n, 'sqref')
    if (areas !== undefined) setAttr(n, 'sqref', rw.place(areas, home, 'block', false)[0]?.areas)
    const now = kidsOf(n, 'scenario')
    if (now.length === were.length) return
    for (const attr of ['current', 'show']) {
      const one = were[Number(getAttr(n, attr) ?? NaN)]
      if (one) setAttr(n, attr, now.includes(one) ? String(now.indexOf(one)) : undefined)
    }
  }
  /** what an element says besides its cells */
  const content = (n: RNode, formula: (text: string) => string, out: RChild[]) => {
    const name = local(n.q)
    if (name === 'hyperlink') {
      // a link to a place in the workbook names its sheet
      const to = getAttr(n, 'location')
      if (to !== undefined) {
        const next = rw.location(to, home, getAttr(n, 'id', true) !== undefined)
        if (next === null) return
        if (next !== to) setAttr(n, 'location', next)
      }
    }
    // a value of a conditional format, which may name a cell whatever its type (`<cfvo type="num" val="$A$1"/>`)
    if (name === 'cfvo') {
      const val = getAttr(n, 'val')
      const next = val === undefined ? undefined : formula(val)
      if (next !== undefined && next !== val) setAttr(n, 'val', next)
    }
    if (FORMULAS.has(name) && n.c.length && !n.c.some(isNode)) {
      const text = textContent(n)
      const next = formula(text)
      if (next !== text) n.c = [escText(next)]
    } else {
      const held = n.c.some(isNode)
      const were = name === 'scenarios' ? kidsOf(n, 'scenario') : []
      n.c = walk(n.c, formula)
      if (name === 'scenarios') scenarios(n, were)
      // an extension (or the list of them) whose content all went with its cells
      if (held && (name === 'ext' || name === 'extLst') && !n.c.some(isNode)) return
      // a group of sparklines without one
      if (name === 'sparklineGroup' && !kidOf(n, 'sparklines')) return
      // A sparkline, or the date axis of a group, whose cells are gone reads nothing: Excel names no formula then, and
      // does not open a file with `Data!#REF!` there (it opens a sparkline of a deleted sheet, a bare `#REF!`, but no
      // date axis that says that).
      if (name === 'sparkline' || name === 'sparklineGroup') {
        const gone = n.c.find((k): k is RNode => isNode(k) && local(k.q) === 'f' && textContent(k).includes('#REF!') && (name === 'sparklineGroup' || textContent(k) !== '#REF!'))
        if (gone) {
          n.c = n.c.filter((k) => k !== gone)
          if (name === 'sparklineGroup') setAttr(n, 'dateAxis', undefined)
        }
      }
    }
    // where a form control or an embedded object stands on the sheet (`<anchor>` of its `<controlPr>` / `<objectPr>`)
    if (name === 'anchor') {
      for (const corner of [kidOf(n, 'from'), kidOf(n, 'to')]) {
        for (const axis of ['row', 'col'] as const) {
          const at = kidOf(corner, axis)
          if (!at) continue
          const was = textContent(at)
          const next = String(rw.brk(Number(was), axis, home))
          if (next !== was.trim()) at.c = [escText(next)]
        }
      }
    }
    if (name === 'rowBreaks' || name === 'colBreaks') {
      // a page break is above a row / left of a column (`id`, 0-based): it goes with it, or to the one that takes its place
      const axis = name === 'rowBreaks' ? 'row' : 'col'
      for (const b of kidsOf(n, 'brk')) {
        const id = Number(getAttr(b, 'id'))
        if (Number.isInteger(id)) setAttr(b, 'id', String(rw.brk(id, axis, home)))
      }
      if (getAttr(n, 'manualBreakCount') !== undefined) setAttr(n, 'manualBreakCount', String(kidsOf(n, 'brk').length))
    }
    if (name in LISTS || name === 'sortState') {
      const kids = kidsOf(n)
      if (name !== 'sortState' && !kids.length) return
      const count = LISTS[name]
      if (count && getAttr(n, count) !== undefined) setAttr(n, count, String(kids.length))
    }
    out.push(n)
  }
  return walk(nodes, (text) => rw.formula(text, home))
}

// ---------------------------------------------------------------- what follows the rows of a sheet, over the changes made

/**
 * A change made to the workbook that the sheets' XML follows when written (`followTail`), in the order made. Rows /
 * columns moved and sheets renamed are done then. What a move of a range, a sort or a deleted sheet changes is worked
 * out when the change is made and kept as the elements it changed (`SectionEdit`): two changes of other elements give
 * the same sheet in either order, and a copy that takes one back can, whether or not it made it itself.
 */
export type RefChange =
  | { kind: 'shift'; path: string; sheet: string; shift: Shift }
  | { kind: 'rename'; path: string; from: string; to: string }
  | { kind: 'sections'; edits: SectionEdit[] }

/**
 * The entries of section `name` (the links of `<hyperlinks>`, each `<conditionalFormatting>`…) of the sheet at `path`
 * that a change changed: each as it was and what it became (none: it went). `['', …]`: entries that came, put at place
 * `at` among them (-1: after the others).
 */
export interface SectionEdit {
  path: string
  name: string
  /** the namespace prefix of the sheet's elements, for a holding element that has to be made */
  prefix: string
  changes: [at: number, prev: string, next: string[]][]
  /** the attributes of the element holding the entries (a namespace they are written with may be declared there) */
  holder?: string
}

/** the ranges of `list` without the cells of `cut` */
const without = (list: Range[], cut: Range[]): Range[] => cut.reduce((rest, c) => rest.flatMap((g) => outside(g, c)), list)

/**
 * The cells `now` of a rule with what a change did to them (from `left` to `to`) done, cell by cell: those it took away
 * go, those it gave come, the others are as somebody else left them. Undefined: not lists of ranges.
 */
function areasBack(now: string, left: string, to: string): string | undefined {
  if (now === left) return to
  if (left === to) return now
  const [n, l, t] = [areasOf(now), areasOf(left), areasOf(to)]
  if (!n || !l || !t) return undefined
  const rest = without(n, without(l, t))
  const out = joined([...rest, ...without(without(t, l), rest)])
  if (!without(out, t).length && !without(t, out).length) return to
  return out.length ? out.sort(byTop).map(areaText).join(' ') : undefined
}

/** a place in an entry of a sheet that says cells: a list of ranges, or a formula ('': a sparkline that reads nothing) */
interface Slot {
  areas?: boolean
  text: string
  /** the ranges of the rule a formula is of: it is written for the corner of them (`originOf`) */
  rule?: { areas?: Slot }
  put(text: string, like: Slot): void
  /** the `<xm:f>` of a sparkline or of the dates of a group, which is left out where it reads nothing */
  f?: RNode
}

/** an entry as the places in it that say cells, and the rest of it (`frame`) */
function slotsOf(entry: RNode): { frame: string; slots: Slot[] } {
  const slots: Slot[] = []
  let frame = ''
  const walk = (n: RNode, rule?: Slot['rule']) => {
    const name = local(n.q)
    if (name === 'conditionalFormatting' || name === 'dataValidation') rule = {}
    const rest = { ...n }
    for (const [attr, areas] of [['sqref', true], ['val', false]] as const) {
      const text = (areas ? !!rule : name === 'cfvo') ? getAttr(n, attr) : undefined
      if (text === undefined) continue
      setAttr(rest, attr, undefined)
      slots.push({ areas, text, rule, put: (x) => setAttr(n, attr, x) })
      if (areas) rule!.areas = slots.at(-1)
    }
    const group = name === 'sparklineGroup'
    if (group) setAttr(rest, 'dateAxis', undefined)
    frame += `<${n.q}${rest.a}>`
    if (group || name === 'sparkline') {
      const f = kidOf(n, 'f')
      slots.push({
        text: f ? textContent(f) : '',
        f,
        put: (x, like) => {
          n.c = n.c.filter((k) => k !== f)
          const node = f ?? (like.f && clone(like.f))
          if (group) setAttr(n, 'dateAxis', x && node ? '1' : undefined)
          if (!x || !node) return
          node.c = [escText(x)]
          const at = n.c.findIndex((k) => isNode(k) && local(k.q) === (group ? 'sparklines' : 'sqref'))
          n.c.splice(at < 0 ? n.c.length : at, 0, node)
        },
      })
      for (const k of n.c) if (k !== f) isNode(k) ? walk(k, rule) : (frame += k)
    } else if ((FORMULAS.has(name) || name === 'sqref') && !n.c.some(isNode)) {
      const areas = name === 'sqref'
      slots.push({ areas, text: textContent(n), rule, put: (x) => (n.c = [escText(x)]) })
      if (areas && rule) rule.areas = slots.at(-1)
    } else for (const k of n.c) isNode(k) ? walk(k, rule) : (frame += k)
    frame += '>'
  }
  walk(entry)
  return { frame, slots }
}

/**
 * The entry `now` of a sheet with what a change did to it (from `left` to `to`) done, though somebody else's change has
 * rewritten a part of it since: each range and each reference of it by itself. Undefined where they differ in more.
 */
function entryBack(now: RNode, left: Slot[], to: { frame: string; slots: Slot[] }): RNode | undefined {
  const out = clone(now)
  const { frame, slots } = slotsOf(out)
  if (to.frame !== frame) return undefined
  const said = new Map<Slot, string>()
  for (const [i, s] of slots.entries()) {
    if (!s.areas) continue
    const next = areasBack(s.text, left[i].text, to.slots[i].text)
    if (next === undefined) return undefined
    said.set(s, next)
  }
  /** the corner of a rule, for which its formulas are written */
  const first = (s: Slot, text = s.rule?.areas?.text) => {
    const list = text === undefined ? undefined : areasOf(text)
    return list?.length ? originOf(list) : undefined
  }
  for (const [i, s] of slots.entries()) {
    if (s.areas) continue
    const [l, t] = [left[i], to.slots[i]]
    const own = s.rule?.areas && said.get(s.rule.areas)
    const at = [first(s), first(l), first(t), own === undefined ? undefined : first(s, own)]
    // (all of them as they would be written for the corner the rule had as the change left it)
    const from = (text: string, a: Corner | undefined, b: Corner | undefined) => (a && b ? writtenFor(text, a, b) : text)
    const [a, b] = [from(s.text, at[0], at[1]), from(t.text, at[2], at[1])]
    const back = a === l.text ? b : l.text === b || !a || !b || !l.text ? a : refsBack(a, l.text, b)
    const next = back === undefined ? undefined : from(back, at[1], at[3])
    if (next === undefined) return undefined
    if (next !== s.text) said.set(s, next)
  }
  for (const [i, s] of slots.entries()) {
    const next = said.get(s)
    if (next !== undefined && next !== s.text) s.put(next, to.slots[i])
  }
  return out
}

/** the entries of the extension list: what holds them is gone through one by one */
const LEAVES = new Set(['sparkline', 'conditionalFormatting', 'dataValidation'])

/** which of `b` each of `a` is: the same, else one on the same cells, else (one that moved) the next one that says the same */
function pairsOf(a: RNode[], b: RNode[]): Map<RNode, RNode> {
  const out = new Map<RNode, RNode>()
  const free = new Set(b)
  const cells = (n: RNode) => (LEAVES.has(local(n.q)) ? slotsOf(n).slots.flatMap((s) => (s.areas ? [s.text] : [])).join() : '')
  for (const says of [(n: RNode) => serialize([n]), (n: RNode) => cells(n) && n.q + cells(n), (n: RNode) => slotsOf(n).frame, (n: RNode) => (LEAVES.has(local(n.q)) ? '' : `${n.q} ${getAttr(n, 'uri') ?? ''}`)]) {
    const at = new Map<string, RNode[]>()
    for (const n of free) {
      const k = says(n)
      const had = at.get(k)
      if (had) had.push(n)
      else at.set(k, [n])
    }
    for (const n of a) {
      if (out.has(n)) continue
      const k = says(n)
      const found = k ? at.get(k)?.shift() : undefined
      if (!found) continue
      out.set(n, found)
      free.delete(found)
    }
  }
  return out
}

/**
 * `now`, an extension list or a part of it, with what a change did to it (from `left` to `to`) done entry by entry: a
 * sparkline whose cell was written over comes back though somebody else's change has rewritten the others since.
 */
function listBack(now: RNode, left: RNode, to: RNode): RNode {
  if (LEAVES.has(local(now.q))) return entryBack(now, slotsOf(left).slots, slotsOf(to)) ?? now
  const bare = (n: RNode): RNode => ({ ...n, c: n.c.map((k) => (isNode(k) && local(k.q) === 'sparklines' ? { ...k, c: [] } : k)) })
  let out = now
  if (local(now.q) === 'sparklineGroup') {
    // (the cells of its dates are its own)
    const own = slotsOf(bare(left)).frame === slotsOf(bare(now)).frame ? entryBack(bare(now), slotsOf(bare(left)).slots, slotsOf(bare(to))) : undefined
    const sparklines = kidOf(now, 'sparklines')
    if (own && sparklines) out = { ...own, c: own.c.map((k) => (isNode(k) && local(k.q) === 'sparklines' ? sparklines : k)) }
  }
  const [n, l, t] = [out, left, to].map((x) => x.c.filter(isNode))
  const [became, was] = [pairsOf(l, n), pairsOf(l, t)]
  const from = new Map<RNode, RNode>()
  for (const [a, b] of was) from.set(b, a)
  const kids = new Map<RNode, RNode[]>(n.map((k) => [k, [k]]))
  const first: RNode[] = []
  for (const [a, k] of became) kids.set(k, was.has(a) ? [listBack(k, a, was.get(a)!)] : [])
  let after = first
  for (const k of t) {
    const a = from.get(k)
    if (!a) after.push(k)
    else if (became.has(a)) after = kids.get(became.get(a)!)!
  }
  return { ...out, c: [...first, ...out.c.flatMap((k): RChild[] => (isNode(k) ? kids.get(k)! : [k]))] }
}

/** the sections whose entries hold several references: one of them rewritten since, the others still go back */
const MANY = new Set(['conditionalFormatting', 'extLst'])

const cellsKey = (slots: Slot[]) => slots.reduce((key, s) => (s.areas ? `${key}\0${s.text}` : key), '')

/** finds an entry that somebody else's change has rewritten since: it says the same but for the cells */
class Rewritten<K> {
  private byFrame?: Map<string, { at: K; slots: Slot[]; on?: Range[] }[]>
  /** the same, of those on the same cells */
  private byCells = new Map<string, { at: K; slots: Slot[] }[]>()
  constructor(private entries: () => Iterable<[K, RNode]>) {}

  add(at: K, x: RNode) {
    if (!this.byFrame) return
    const { frame, slots } = slotsOf(x)
    for (const [index, key] of [[this.byFrame, frame], [this.byCells, frame + cellsKey(slots)]] as const) {
      const had = index.get(key)
      if (had) had.push({ at, slots })
      else index.set(key, [{ at, slots }])
    }
  }

  /**
   * The entry that `prev` has become, of those `free` for it, and what `next` makes of it: the one that differs in the
   * fewest places, on cells `prev` was on unless it is the only one like it.
   */
  find(prev: string, next: string[], node: (at: K) => RNode, free: (at: K) => boolean): { at: K; became: RNode[] } | undefined {
    if (!this.byFrame) {
      this.byFrame = new Map()
      for (const [at, x] of this.entries()) this.add(at, x)
    }
    const left = slotsOf(nodeOf(prev))
    const same = (this.byCells.get(left.frame + cellsKey(left.slots)) ?? []).filter((x) => free(x.at))
    const like: { at: K; slots: Slot[]; on?: Range[] }[] = same.length ? same : (this.byFrame.get(left.frame) ?? []).filter((x) => free(x.at))
    const cells = (slots: Slot[]) => slots.flatMap((s) => (s.areas ? (areasOf(s.text) ?? []) : []))
    const on = cells(left.slots)
    let best: { at: K; n: number } | undefined
    for (const x of like) {
      if (like.length > 1 && on.length && !(x.on ??= cells(x.slots)).some((g) => on.some((h) => meets(g, h)))) continue
      const n = left.slots.reduce((n, s, i) => n + (s.text === x.slots[i].text ? 0 : s.areas ? left.slots.length : 1), 0)
      if (!best || n < best.n) best = { at: x.at, n }
    }
    const became = best && next.map((xml) => entryBack(node(best.at), left.slots, slotsOf(nodeOf(xml))))
    if (became?.every((x) => x !== undefined)) return { at: best!.at, became }
    // (the extension list is one entry: another one where either change took a part of it away, or gave it one)
    const whole = nodeOf(prev)
    const [only, more] = local(whole.q) === 'extLst' && next.length === 1 ? [...this.entries()].filter(([at]) => free(at)) : []
    return only && !more ? { at: only[0], became: [listBack(only[1], whole, nodeOf(next[0]))] } : undefined
  }
}

/**
 * `list` with `changes` made: an entry that reads as a change's `prev` (by `key`) gives way to what it became, one that
 * is not there any more is passed over. `made`: an entry from its text. `many`: the list is of entries with several
 * references each, and one that somebody else's change has rewritten since is found, too (`Rewritten`).
 */
function changed<T>(list: T[], changes: SectionEdit['changes'], key: (x: T) => string, made: (xml: string) => T, many?: boolean): T[] {
  const at = new Map<string, number[]>()
  list.forEach((x, i) => {
    const k = key(x)
    const found = at.get(k)
    if (found) found.push(i)
    else at.set(k, [i])
  })
  // (the places of each: taken from the first on)
  for (const found of at.values()) found.reverse()
  const became = new Map<number, T[]>()
  const came = new Map<number, T[]>()
  const missed: [string, string[]][] = []
  for (const [place, prev, next] of changes) {
    if (prev === '') {
      const to = place < 0 || place > list.length ? list.length : place
      came.set(to, [...(came.get(to) ?? []), ...next.map(made)])
      continue
    }
    const i = at.get(key(made(prev)))?.pop()
    if (i !== undefined) became.set(i, next.map(made))
    else if (many) missed.push([prev, next])
  }
  const others = missed.length ? new Rewritten(() => (list as RNode[]).entries()) : undefined
  for (const [prev, next] of missed) {
    const found = others!.find(prev, next, (i) => list[i] as RNode, (i) => !became.has(i))
    if (found) became.set(found.at, found.became as T[])
  }
  const out: T[] = []
  for (let i = 0; i <= list.length; i++) {
    for (const x of came.get(i) ?? []) out.push(x)
    if (i < list.length) for (const x of became.get(i) ?? [list[i]]) out.push(x)
  }
  return out
}

/** an entry in the list `changedAll` works on: the one before it and after it */
interface Link<T> {
  x: T
  prev?: Link<T>
  next?: Link<T>
  gone?: boolean
}

/**
 * `changed` for several sets of changes, one after the other, at the cost of the list once and of each change once: the
 * cost of following a sheet does not grow with the list times the changes made to it before. `keyOf`: the key of the
 * entry a change says was there.
 */
function changedAll<T>(list: T[], sets: SectionEdit['changes'][], key: (x: T) => string, made: (xml: string) => T, keyOf: (prev: string) => string, many?: boolean): T[] {
  if (sets.length < 2) return sets.length ? changed(list, sets[0], key, made, many) : list
  let head: Link<T> = { x: list[0] }
  let tail = head
  let index = new Map<string, { at: number; found: Link<T>[] }>()
  const links = function* (): Iterable<[Link<T>, RNode]> {
    for (let l = head.next; l; l = l.next) yield [l, l.x as RNode]
  }
  let others = new Rewritten(links)
  const known = (link: Link<T>) => {
    const k = key(link.x)
    const q = index.get(k)
    if (q) q.found.push(link)
    else index.set(k, { at: 0, found: [link] })
    if (many) others.add(link, link.x as RNode)
  }
  /** `x` before `before` (none: at the end) */
  const insert = (x: T, before?: Link<T>) => {
    const after = before ? before.prev! : tail
    const link: Link<T> = { x, prev: after, next: before }
    after.next = link
    if (before) before.prev = link
    else tail = link
    known(link)
  }
  // (`head` holds no entry: the list starts after it)
  const load = (items: T[]) => {
    head.next = undefined
    tail = head
    index = new Map()
    others = new Rewritten(links)
    for (const x of items) insert(x)
  }
  const items = () => {
    const out: T[] = []
    for (let l = head.next; l; l = l.next) out.push(l.x)
    return out
  }
  load(list)
  for (const set of sets) {
    // (entries put back at their places: counted in the list as it is)
    if (set.some(([at, prev]) => prev === '' && at >= 0)) {
      load(changed(items(), set, key, made, many))
      continue
    }
    // every one is found before any is changed: a change does not match what another of the same set made
    const found = set.map(([, prev]) => {
      if (prev === '') return undefined
      const q = index.get(keyOf(prev))
      while (q && q.at < q.found.length && q.found[q.at].gone) q.at++
      return q?.found[q.at++]
    })
    const became = new Map<number, T[]>()
    if (many && found.some((link, i) => !link && set[i][1] !== '')) {
      const taken = new Set(found)
      set.forEach(([, prev, next], i) => {
        if (found[i] || prev === '') return
        const other = others.find(prev, next, (link) => link.x as RNode, (link) => !link.gone && !taken.has(link))
        if (!other) return
        taken.add((found[i] = other.at))
        became.set(i, other.became as T[])
      })
    }
    set.forEach(([, prev, next], i) => {
      const link = found[i]
      if (prev === '') for (const xml of next) insert(made(xml))
      else if (link) {
        for (const x of became.get(i) ?? next.map(made)) insert(x, link)
        link.gone = true
        link.prev!.next = link.next
        if (link.next) link.next.prev = link.prev
        else tail = link.prev!
      }
    })
  }
  return items()
}

/** what takes `changes` back */
function inverted(changes: SectionEdit['changes']): SectionEdit['changes'] {
  return changes.flatMap(([at, prev, next]): SectionEdit['changes'] => {
    if (prev === '') return next.map((x) => [at, x, []])
    if (!next.length) return [[at, '', [prev]]]
    return next.map((x, i) => [at, x, i ? [] : [prev]])
  })
}

/** the sections a move, a sort or a deleted sheet changes (`dataValidations` is the model's) */
const SECTIONS = ['protectedRanges', 'conditionalFormatting', 'hyperlinks', 'cellWatches', 'ignoredErrors', 'extLst']
/** the elements after `<sheetData>`, in the order of the schema */
const TAIL_ORDER = (
  'sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting ' +
  'dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing ' +
  'legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst'
).split(' ')

/** sections whose entries are the elements of one that holds them; `extLst` is one entry, a `conditionalFormatting` one each */
const HELD = new Set(['protectedRanges', 'hyperlinks', 'cellWatches', 'ignoredErrors', 'tableParts'])

const named = (name: string) => (n: RChild): n is RNode => isNode(n) && local(n.q) === name

/** the entries of section `name` among `nodes` */
const entriesOf = (nodes: RChild[], name: string): RNode[] => (HELD.has(name) ? nodes.filter(named(name)).flatMap((n) => n.c.filter(isNode)) : nodes.filter(named(name)))

/** `nodes` with `entries` as the section `name`, where it is or where the schema has it (`prefix`: of an element made for them) */
function setSection(nodes: RChild[], name: string, entries: RNode[], prefix: string, attrs?: string): RChild[] {
  const at = nodes.findIndex(named(name))
  const rest = nodes.filter((n) => !named(name)(n))
  let to = at
  if (to < 0) {
    const rank = TAIL_ORDER.indexOf(name)
    to = rest.findIndex((n) => isNode(n) && TAIL_ORDER.indexOf(local(n.q)) > rank)
    if (to < 0) to = rest.length
  }
  let put = entries
  if (HELD.has(name) && entries.length) {
    let holder = at >= 0 ? (nodes[at] as RNode) : undefined
    if (!holder) {
      holder = el(prefix + name, {})
      if (attrs) holder.a = attrs
    }
    holder.c = entries
    holder.self = false
    // (the list of tables says it wherever a table was put, so that every copy of a room writes the same)
    if (getAttr(holder, 'count') !== undefined || name === 'tableParts') setAttr(holder, 'count', String(entries.length))
    put = [holder]
  }
  rest.splice(to, 0, ...put)
  return rest
}

const nodeOf = (xml: string) => parseRaw(xml).find(isNode)!

/** the changes `log` as they are for the sheet at `path`, called `name` now: what it was called then, and each step */
export function tailSteps(log: RefChange[], path: string, name: string): { run: { t: Transform; own: boolean }[]; home: string; edits: SectionEdit[] }[] {
  let home = log.find((c): c is Extract<RefChange, { kind: 'rename' }> => c.kind === 'rename' && c.path === path)?.from ?? name
  const out: { run: { t: Transform; own: boolean }[]; home: string; edits: SectionEdit[] }[] = []
  let run: { t: Transform; own: boolean }[] = []
  let was = home
  const flush = (edits: SectionEdit[]) => {
    if (run.length || edits.length) out.push({ run, home: was, edits })
    run = []
    was = home
  }
  for (const c of log) {
    if (c.kind === 'sections') {
      const edits = c.edits.filter((e) => e.path === path)
      if (edits.length) flush(edits)
      continue
    }
    const own = c.path === path
    run.push({ t: c.kind === 'shift' ? { kind: 'shift', sheet: c.sheet, shift: c.shift } : { kind: 'rename', from: c.from, to: c.to }, own })
    if (own && c.kind === 'rename') home = c.to
  }
  flush([])
  return out
}

/** what follows `</sheetData>` (without `</worksheet>`), parsed, after the changes of `log` */
function replay(nodes: RChild[], log: RefChange[], path: string, name: string): RChild[] {
  // (the edits of a section, made one after the other with no rows moved between them, are made in one go)
  const waiting = new Map<string, SectionEdit[]>()
  const flush = () => {
    for (const [section, edits] of waiting) {
      const list = changedAll(entriesOf(nodes, section), edits.map((e) => e.changes), (n) => serialize([n]), nodeOf, (prev) => prev, MANY.has(section))
      nodes = setSection(nodes, section, list, edits[0].prefix, edits.find((e) => e.holder !== undefined)?.holder)
    }
    waiting.clear()
  }
  for (const step of tailSteps(log, path, name)) {
    if (step.run.length) {
      flush()
      const { rw } = composed(step.run, step.home)
      nodes = followNodes(nodes, rw, step.home)
    }
    for (const e of step.edits) {
      const had = waiting.get(e.name)
      if (had) had.push(e)
      else waiting.set(e.name, [e])
    }
  }
  flush()
  return nodes
}

/**
 * The places in the workbook a sheet's links name by a relationship (`Target="#Other!A1"`, what openpyxl writes for
 * `cell.hyperlink = "#Other!A1"`), by its id: a link with one is read as one with that `location`.
 */
export function placeRels(rels: Map<string, Rel> | undefined): Map<string, string> {
  const out = new Map<string, string>()
  for (const r of rels?.values() ?? []) {
    if (!r.external || !/^\s*#\s*\S/.test(r.target)) continue
    const text = r.target.trim().slice(1)
    let place = text
    try {
      // (a target is an address: some write the space of a sheet's name as `%20`)
      place = decodeURIComponent(text)
    } catch {
      // (a `%` of the name itself)
    }
    out.set(r.id, /[\0-\x1f]/.test(place) ? text : place)
  }
  return out
}

/** `xml` with the links whose relationship is one of `places` saying the place themselves */
export function withPlaces(xml: string, places: Map<string, string>): string {
  if (!places.size) return xml
  return xml.replace(/<(?:[\w.-]+:)?hyperlink\b(?:[^>"']|"[^"]*"|'[^']*')*>/g, (el) => {
    const m = /\s[\w.-]+:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(el)
    const place = m ? places.get(decodeEntities(m[1] ?? m[2])) : undefined
    if (!m || place === undefined) return el
    // (one that says a place beside it goes to that)
    if (/\slocation\s*=\s*(?:"[^"]|'[^'])/.test(el)) return el.replace(m[0], '')
    return el.replace(/\slocation\s*=\s*(?:""|'')/, '').replace(m[0], () => ` location="${escAttr(place)}"`)
  })
}

/**
 * What follows `</sheetData>` in the sheet at `path` (called `name` now), after the changes of `log`; `places`: see
 * `placeRels`.
 */
export function followTail(xml: string, log: RefChange[], path: string, name: string, places: Map<string, string>): string {
  // (changes of other sheets' sections say nothing here: the text is written as it is, unparsed)
  if (!tailSteps(log, path, name).length) return xml
  xml = withPlaces(xml, places)
  // the tail ends with the tag that closes the sheet: not part of what is parsed
  const end = xml.lastIndexOf('</')
  if (end < 0) return xml
  let nodes: RChild[]
  try {
    nodes = parseRaw(xml.slice(0, end))
  } catch {
    return xml
  }
  return serialize(replay(nodes, log, path, name)) + xml.slice(end)
}

/** elements that follow the rows of the sheet at `path` that no move, sort or deletion reads: the model's lists (`followNodes` for them) */
export function followRest(nodes: RChild[], log: RefChange[], path: string, name: string): RChild[] {
  return replay(nodes, log.filter((c) => c.kind !== 'sections'), path, name)
}

/** a link of a sheet as its file or the changes made since give it */
export interface LinkAt {
  ref: string
  rid?: string
  location?: string
  tooltip?: string
}

/** the links of the file of the sheet at `path` (called `name` now) after the changes of `log` */
export function linksAfter(links: LinkAt[], log: RefChange[], path: string, name: string): LinkAt[] {
  const key = (l: LinkAt) => JSON.stringify([l.ref, l.rid ?? '', l.location ?? '', l.tooltip ?? ''])
  const made = (xml: string): LinkAt => {
    const n = nodeOf(xml)
    return { ref: getAttr(n, 'ref') ?? '', rid: getAttr(n, 'id', true) || undefined, location: getAttr(n, 'location') || undefined, tooltip: getAttr(n, 'tooltip') || undefined }
  }
  let waiting: SectionEdit['changes'][] = []
  const flush = () => {
    links = changedAll(links, waiting, key, made, (prev) => key(made(prev)))
    waiting = []
  }
  for (const step of tailSteps(log, path, name)) {
    if (step.run.length) {
      flush()
      const { rw } = composed(step.run, step.home)
      links = links.flatMap((l) => {
        const [p] = rw.place(l.ref, step.home, 'link', false)
        if (!p) return []
        const location = l.location === undefined ? undefined : rw.location(l.location, step.home, !!l.rid)
        return location === null ? [] : [p.areas === l.ref && location === l.location ? l : { ...l, ref: p.areas, location }]
      })
    }
    for (const e of step.edits) if (e.name === 'hyperlinks') waiting.push(e.changes)
  }
  flush()
  return links
}

/**
 * The cells the elements of a sheet are on, and those their formulas and locations name (`on`: the sheet, when they
 * say one). More than there are is no harm (it is asked whether a sheet needs to be looked at), fewer is.
 */
interface Named {
  /** each once, by what it says: an element written again and again adds nothing */
  on: Map<string, Range>
  refs: Map<string, { sheet?: string; g: Range }>
}

const addOn = (into: Named, g: Range) => into.on.set(`${g.r0},${g.c0},${g.r1},${g.c1}`, g)
const addRef = (into: Named, sheet: string | undefined, g: Range) => into.refs.set(`${sheet}!${g.r0},${g.c0},${g.r1},${g.c1}`, { sheet, g })

/** what the text of a sheet's elements names (`Named`), added to `into`: read without parsing it */
function scan(xml: string, into: Named = { on: new Map(), refs: new Map() }): Named {
  const areas = (text: string) => {
    for (const part of text.trim().split(/\s+/)) for (const g of areasOf(part) ?? []) addOn(into, g)
  }
  const formula = (text: string) => {
    for (const a of refsIn(textContent(text))) if (a.kind === 'cell' || a.kind === 'area') addRef(into, a.sheet, { r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1 })
  }
  for (const m of xml.matchAll(/\s(ref|sqref|r|location|val)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    const value = m[2] ?? m[3]
    if (m[1] === 'location' || m[1] === 'val') formula(value)
    else areas(value)
  }
  for (const m of xml.matchAll(/<(?:[\w.-]+:)?(sqref|formula|formula1|formula2|f)(?:\s[^>]*)?>([^<]+)</g)) {
    if (m[1] === 'sqref') areas(m[2])
    else formula(m[2])
  }
  return into
}

const some = <T,>(all: Map<string, T>, is: (x: T) => boolean) => {
  for (const x of all.values()) if (is(x)) return true
  return false
}

/** `named` after rows / columns moved or a sheet was renamed (`home`: the sheet the elements are on) */
function carried(named: Named, c: Extract<RefChange, { kind: 'shift' | 'rename' }>, own: boolean, home: string): Named {
  const out: Named = { on: new Map(), refs: new Map() }
  if (c.kind === 'rename') {
    out.on = named.on
    for (const x of named.refs.values()) addRef(out, x.sheet !== undefined && sameName(x.sheet, c.from) ? c.to : x.sheet, x.g)
    return out
  }
  const move = (g: Range): Range | undefined => {
    let rows = c.shift.axis === 'row' ? shiftSpan(g.r0, g.r1, c.shift, lastOf(c.shift)) : ([g.r0, g.r1] as [number, number])
    let cols = c.shift.axis === 'col' ? shiftSpan(g.c0, g.c1, c.shift, lastOf(c.shift)) : ([g.c0, g.c1] as [number, number])
    // (a rule may grow over what is inserted after it: more cells named than there are is no harm)
    if (rows && c.shift.axis === 'row') rows = grown(rows, c.shift, [-1, -1])
    else if (cols && c.shift.axis === 'col') cols = grown(cols, c.shift, [-1, -1])
    return rows && cols ? { r0: rows[0], c0: cols[0], r1: rows[1], c1: cols[1] } : undefined
  }
  if (own) for (const g of named.on.values()) {
    const next = move(g)
    if (next) addOn(out, next)
  }
  else out.on = named.on
  for (const x of named.refs.values()) {
    const next = sameName(x.sheet ?? home, c.sheet) ? move(x.g) : x.g
    if (next) addRef(out, x.sheet, next)
  }
  return out
}

/** what each sheet names, as far as the changes were taken in (`TailOf.memo`) */
const namedAt = new WeakMap<object, { log: RefChange[]; home: string; named: Named }>()

/** what the elements of `s` name now: read from the file's text once, then from what each change brought */
function namedBy(s: TailOf): Named {
  let had = namedAt.get(s.memo)
  if (!had || had.log.some((c, i) => s.log[i] !== c)) {
    const home = s.log.find((c): c is Extract<RefChange, { kind: 'rename' }> => c.kind === 'rename' && c.path === s.path)?.from ?? s.name
    had = { log: [], home, named: scan(s.tail) }
  }
  let { home, named } = had
  for (const c of s.log.slice(had.log.length)) {
    if (c.kind === 'sections') {
      for (const e of c.edits) if (e.path === s.path) for (const [, , next] of e.changes) for (const xml of next) scan(xml, named)
      continue
    }
    const own = c.path === s.path
    named = carried(named, c, own, home)
    if (own && c.kind === 'rename') home = c.to
  }
  namedAt.set(s.memo, { log: [...s.log], home, named })
  return named
}

/**
 * Whether a move or a sort can change elements of the sheet called `sheet` that name `named`: they are on cells that
 * move or are written over, or a formula of theirs names such cells. (Most sheets and most elements, after most
 * changes, do not: nothing of them is read or written then.)
 */
function concerns(named: Named, sheet: string, t: Transform): boolean {
  if (t.kind === 'sort') return sameName(sheet, t.sheet) && some(named.on, (g) => meets(g, t.range))
  // (rows inserted there before may count as named already: see `carried`)
  if (t.kind === 'grow') return some(named.refs, (x) => x.g.r1 >= Math.min(t.op.from, t.op.to) && sameName(x.sheet ?? sheet, t.op.sheet))
  if (t.kind !== 'move') return true
  const m = t.move
  const from: Range = { r0: m.r0, c0: m.c0, r1: m.r1, c1: m.c1 }
  const to: Range = { r0: m.r0 + m.dr, c0: m.c0 + m.dc, r1: m.r1 + m.dr, c1: m.c1 + m.dc }
  return (
    (sameName(sheet, m.from) && some(named.on, (g) => meets(g, from))) ||
    (sameName(sheet, m.to) && some(named.on, (g) => meets(g, to))) ||
    some(named.refs, (x) => (sameName(x.sheet ?? sheet, m.from) && meets(x.g, from)) || (!!m.over && sameName(x.sheet ?? sheet, m.to) && meets(x.g, to)))
  )
}

/** a sheet as `followChange` needs it */
export interface TailOf {
  path: string
  name: string
  /** what follows its rows, as the file (or the XML it was made with) has it */
  tail: string
  /** the changes made since that XML was (`RefChange`) */
  log: RefChange[]
  /** the same object for the same text each time it is asked about: what was read of it is kept by it */
  memo: object
}

const nameIn = (text: string, name: string) => text.includes(name.toLowerCase()) || text.includes(escText(name).toLowerCase()) || text.includes(name.replace(/'/g, "''").toLowerCase())

const MAIN_NS = new Set(['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'])
const REL_NS = new Set(['http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships'])

/** namespaces by the prefix they are declared with ('': the default one) */
export type Namespaces = Map<string, string>

const attributes = (a: string) => [...a.matchAll(/([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g)].map((m) => ({ name: m[1], value: m[2] }))

/** the namespaces the attribute text of an element declares, added to those in force around it */
export function declared(a: string, around: Namespaces = new Map()): Namespaces {
  const out = new Map(around)
  for (const x of attributes(a)) if (x.name === 'xmlns' || x.name.startsWith('xmlns:')) out.set(x.name.slice(6), textContent(x.value.slice(1, -1)))
  return out
}

/**
 * An element taken from one sheet to another, written for where it goes: a name is known by its namespace, not by the
 * prefix it had. `around`: the namespaces in force where it was; `root`: those of the sheet it goes to, `P` the prefix
 * of that sheet's elements. What the new place does not declare is declared on the element. Attributes of extensions
 * (which the sheet it was on may tell readers to pass over) are left behind. Returns the attribute naming its
 * relationship, when it has one, and the element it is on.
 */
function transplant(node: RNode, around: Namespaces, root: Namespaces, P: string): { at: RNode; name: string } | undefined {
  const need = new Map<string, string>()
  let rel: { at: RNode; name: string } | undefined
  const declare = (prefix: string, uri: string) => {
    if (root.get(prefix) !== uri) need.set(prefix, uri)
  }
  const walk = (n: RNode, around: Namespaces) => {
    const env = declared(n.a, around)
    const colon = n.q.indexOf(':')
    const prefix = colon < 0 ? '' : n.q.slice(0, colon)
    const uri = env.get(prefix)
    const foreign = uri !== undefined && !MAIN_NS.has(uri)
    if (foreign) declare(prefix, uri)
    else n.q = P + local(n.q)
    let a = ''
    for (const x of attributes(n.a)) {
      if (x.name === 'xmlns' || x.name.startsWith('xmlns:')) continue
      let name = x.name
      const at = name.indexOf(':')
      if (at >= 0 && name.slice(0, at) !== 'xml') {
        const space = env.get(name.slice(0, at))
        if (space === undefined) continue
        if (REL_NS.has(space)) {
          // (the sheet's own prefix for it; else `r`, which is what every reader knows, declared here)
          const as = [...root].find(([p, u]) => p && u === space)?.[0] ?? 'r'
          declare(as, space)
          name = as + name.slice(at)
          rel = { at: n, name }
        } else if (foreign) declare(name.slice(0, at), space)
        else continue
      }
      a += ` ${name}=${x.value}`
    }
    n.a = a
    for (const k of n.c) if (isNode(k)) walk(k, env)
  }
  walk(node, around)
  for (const [prefix, uri] of need) node.a += ` xmlns${prefix ? ':' + prefix : ''}="${escAttr(uri)}"`
  return rel
}

/** the priorities of the rules of conditional formats among `entries` */
const priorities = (entries: RNode[]) => entries.flatMap((n) => [...serialize([n]).matchAll(/\spriority\s*=\s*["'](\d+)["']/g)].map((m) => Number(m[1])))

/** what follows the rows of each sheet as last worked out (by `TailOf.memo`), and the changes taken into it */
const tails = new WeakMap<object, { log: RefChange[]; nodes: RChild[] }>()

/**
 * What follows the rows of `s` now, parsed: from what was last worked out and the changes made since, when those before
 * are still made (else from the text), so that a change costs no more for the changes made before it. Not to be changed.
 */
export function tailNow(s: TailOf): RChild[] | undefined {
  let had = tails.get(s.memo)
  if (had && had.log.some((c, i) => s.log[i] !== c)) had = undefined
  try {
    const end = s.tail.lastIndexOf('</')
    if (!had && end < 0) return undefined
    const nodes = replay(had ? had.nodes : parseRaw(s.tail.slice(0, end)), had ? s.log.slice(had.log.length) : s.log, s.path, s.name)
    tails.set(s.memo, { log: [...s.log], nodes })
    return nodes
  } catch {
    tails.delete(s.memo)
    return undefined
  }
}

/** the elements of `nodes` that say which cells they are on, each as it is written */
function placedIn(nodes: RChild[], out: string[] = []): string[] {
  for (const n of nodes) {
    if (!isNode(n)) continue
    const attr = REF_ATTR[local(n.q)]
    if ((attr && getAttr(n, attr) !== undefined) || n.c.some((k) => isNode(k) && local(k.q) === 'sqref')) out.push(serialize([n]))
    else placedIn(n.c, out)
  }
  return out
}

/**
 * What the elements of a sheet become when the sort that made the changes `made` is taken back (`which` 'next': made
 * again): by the text of each that reads as the sort left it (`Rewrite.told`). An entry may hold several (`extLst`):
 * each is on its own. One split by the sort (a link) comes back when all its parts are there. `stays`: told of one the
 * sort left where it was.
 */
function toldBy({ edits, which }: Made, nodes: RChild[], stays: () => void): NonNullable<Rewrite['told']> {
  const there = new Map<string, number>()
  for (const name of SECTIONS) for (const x of placedIn(entriesOf(nodes, name))) there.set(x, (there.get(x) ?? 0) + 1)
  const becomes = new Map<string, string[][]>()
  const pair = (was: string[], next: string[]) => {
    const [from, to] = which === 'prev' ? [next, was] : [was, next]
    if (from.some((x) => !there.get(x))) return
    from.forEach((x, i) => {
      there.set(x, there.get(x)! - 1)
      becomes.set(x, [...(becomes.get(x) ?? []), i ? [] : to])
    })
  }
  for (const e of edits) for (const [, was, next] of e.changes) {
    const [before, after] = [placedIn(parseRaw(was)), placedIn(next.flatMap((x) => parseRaw(x)))]
    if (before.length === 1 || after.length === 1) pair(before, after)
    else if (before.length === after.length) before.forEach((x, i) => pair([x], [after[i]]))
  }
  return (xml) => {
    const to = becomes.get(xml)?.shift()
    if (to?.[0] === xml) stays()
    return to
  }
}

/** a sort that is taken back (`prev`) or made again (`next`), by what it changed */
export interface Made {
  edits: SectionEdit[]
  which: 'prev' | 'next'
}

/**
 * What a move of a range, a sort or a deleted sheet changes in what follows the rows of the sheets: for each section
 * that changes, its text before and after. Elements that leave a sheet come to the one they went to (`relink` gives a
 * link with an address outside the file its relationship there; `rootOf`, the namespaces the root of a sheet declares).
 * `made`: the sort that `t` takes back or makes again: the elements that still read as it left them are as they were
 * before it, word for word. The others somebody changed since (another sort of cells they are on too), or put there:
 * they go with their cells, as the values do.
 */
export async function followChange(
  sheets: TailOf[],
  t: Transform,
  relink: (from: string, to: string, id: string) => Promise<string | undefined>,
  rootOf: (path: string) => Promise<Namespaces> = async () => new Map(),
  made?: Made,
): Promise<SectionEdit[]> {
  const rw = rewriteFor(t)
  const named = t.kind === 'move' ? t.move.from : t.kind === 'drop' ? t.sheet : t.kind === 'rename' ? t.from : undefined
  const edits: SectionEdit[] = []
  const arriving: { sheet: string; from: string; node: RNode; around: Namespaces }[] = []
  const prefixOfSheet = (s: TailOf) => prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(s.tail)?.[1] ?? '')
  const change = (s: TailOf, name: string, holder?: RNode): SectionEdit => {
    let e = edits.find((x) => x.path === s.path && x.name === name)
    if (!e) edits.push((e = { path: s.path, name, prefix: prefixOfSheet(s), changes: [], ...(holder?.a ? { holder: holder.a } : {}) }))
    return e
  }
  for (const s of sheets) {
    if (t.kind === 'move' || t.kind === 'sort' || t.kind === 'grow') {
      if (!concerns(namedBy(s), s.name, t)) continue
    } else {
      // (a sheet that is not the one the change is made on nor names it says nothing about it)
      const low = s.tail.toLowerCase()
      const names = t.kind === 'columns' ? t.renames.map((x) => x.table) : named === undefined ? [] : [named]
      if (!(names.length && (names.some((n) => nameIn(low, n)) || s.log.some((c) => c.kind !== 'shift')))) continue
    }
    const nodes = tailNow(s)
    if (!nodes) continue
    if (made) rw.told = toldBy(made, nodes, () => (rw.stayed = true))
    for (const name of SECTIONS) {
      const holder = HELD.has(name) ? nodes.find((n): n is RNode => isNode(n) && local(n.q) === name) : undefined
      entriesOf(nodes, name).forEach((entry, i) => {
        const was = serialize([entry])
        if (!concerns(scan(was), s.name, t)) return
        const left: { sheet: string; node: RNode }[] = []
        rw.stayed = false
        const now = followNodes([clone(entry)], rw, s.name, left).map((n) => serialize([n]))
        if (now.length !== 1 || now[0] !== was || rw.stayed) change(s, name, holder).changes.push([i, was, now])
        for (const x of left) arriving.push({ sheet: x.sheet, from: s.path, node: x.node, around: declared(holder?.a ?? '') })
      })
    }
  }
  /** the priorities taken on a sheet that rules come to, after what the change did there */
  const taken = new Map<string, Set<number>>()
  for (const a of arriving) {
    const to = sheets.find((x) => sameName(x.name, a.sheet))
    if (!to) continue
    const node = a.node
    const around = new Map([...(await rootOf(a.from)), ...a.around])
    const rel = transplant(node, around, await rootOf(to.path), prefixOfSheet(to))
    const section = local(node.q) === 'hyperlink' ? 'hyperlinks' : 'conditionalFormatting'
    if (rel && section === 'hyperlinks') {
      const id = attributes(rel.at.a).find((x) => x.name === rel.name)!.value.slice(1, -1)
      const next = await relink(a.from, to.path, id)
      if (next === undefined) continue
      setAttr(rel.at, rel.name, next)
    }
    if (section === 'conditionalFormatting') {
      // two rules of a sheet do not have one priority: one that comes to a sheet where its own is taken goes after all
      let used = taken.get(to.path)
      if (!used) {
        const nodes = tailNow(to) ?? []
        const after = (name: string) => changed(entriesOf(nodes, name), edits.find((e) => e.path === to.path && e.name === name)?.changes.filter((c) => c[1] !== '') ?? [], (n) => serialize([n]), nodeOf)
        taken.set(to.path, (used = new Set([...priorities(after('conditionalFormatting')), ...priorities(after('extLst'))])))
      }
      for (const rule of kidsOf(node, 'cfRule')) {
        let priority = Number(getAttr(rule, 'priority'))
        if (!priority) continue
        if (used.has(priority)) setAttr(rule, 'priority', String((priority = Math.max(...used) + 1)))
        used.add(priority)
      }
    }
    change(to, section).changes.push([-1, '', [serialize([node])]])
  }
  return edits
}

/** what takes `edits` back (`which` 'prev') or makes them again */
export const turned = (edits: SectionEdit[], which: 'prev' | 'next'): SectionEdit[] => (which === 'next' ? edits : edits.map((e) => ({ ...e, changes: inverted(e.changes) })).reverse())

/** the sheet of `s` without the entries of `<tableParts>` that name the relationships `ids`: its tables are gone */
export function dropTableParts(s: TailOf, ids: Set<string>): SectionEdit[] {
  const nodes = tailNow(s)
  if (!nodes) return []
  const changes: SectionEdit['changes'] = []
  entriesOf(nodes, 'tableParts').forEach((n, i) => {
    if (ids.has(getAttr(n, 'id', true) ?? '')) changes.push([i, serialize([n]), []])
  })
  const holder = nodes.find((n): n is RNode => isNode(n) && local(n.q) === 'tableParts')
  const prefix = prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(s.tail)?.[1] ?? '')
  return changes.length ? [{ path: s.path, name: 'tableParts', prefix, changes, ...(holder?.a ? { holder: holder.a } : {}) }] : []
}

/** the conditional formats of the sheet of `s` with their cells (`sqref`) as `fn` says */
export function resizeRules(s: TailOf, fn: (sqref: string) => string): SectionEdit[] {
  const nodes = tailNow(s)
  if (!nodes) return []
  const changes: SectionEdit['changes'] = []
  entriesOf(nodes, 'conditionalFormatting').forEach((n, i) => {
    const sqref = getAttr(n, 'sqref')
    if (sqref === undefined || fn(sqref) === sqref) return
    const next = clone(n)
    setAttr(next, 'sqref', fn(sqref))
    changes.push([i, serialize([n]), [serialize([next])]])
  })
  const prefix = prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(s.tail)?.[1] ?? '')
  return changes.length ? [{ path: s.path, name: 'conditionalFormatting', prefix, changes }] : []
}

// ---------------------------------------------------------------- the other parts

/** rewrites the text of every `<c:f>` (the cells a chart draws) of a chart part */
const chartFormulas = (xml: string, fn: (f: string) => string) =>
  xml.replace(/(<(?:[\w.-]+:)?f>)([^<]*)(<\/(?:[\w.-]+:)?f>)/g, (all, open: string, text: string, close: string) => {
    const f = textContent(text)
    const g = fn(f)
    return g === f ? all : open + escText(g) + close
  })

/**
 * A pivot chart whose PivotTable is on the sheet `from`, now on `to`. Excel finds the table by this name alone, written
 * without the quotes a formula has (`[Book1.xlsx]My sheet!PivotTable1`); a chart whose table it does not find stays as
 * it was saved.
 */
const pivotSource = (xml: string, from: string, to: string) =>
  !xml.includes('pivotSource') ? xml : xml.replace(/(<(?:[\w.-]+:)?pivotSource\b[^>]*>\s*<(?:[\w.-]+:)?name>\s*(?:\[[^\]<]*\])?)([^<]*)(![^!<]*<)/, (all, open: string, name: string, table: string) =>
    // (with the quotes, as it was once written here)
    [textContent(name), textContent(name).replace(/^'|'$/g, '').replace(/''/g, "'")].some((n) => sameName(n, from)) ? open + escText(to) + table : all,
  )

const isChart = (path: string) => /^xl\/charts\/[^/]+\.xml$/i.test(path)
const isPivotCache = (path: string) => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(path)
const isCtrlProp = (path: string) => /^xl\/ctrlProps\/[^/]+\.xml$/i.test(path)
const isDrawing = (path: string) => /^xl\/drawings\/[^/]+\.xml$/i.test(path)
/** the older drawing of a sheet: the shapes of its notes, form controls and embedded objects */
const isVml = (path: string) => /^xl\/drawings\/[^/]+\.vml$/i.test(path)

/** the attributes of a form control (`<formControlPr>`) that name the cells it is linked to */
const CONTROL_LINKS = ['fmlaLink', 'fmlaRange', 'fmlaGroup', 'fmlaTxbx']

/** the attributes `attrs` of the elements `tag` (a regular expression source, without prefix) of `xml`, their values passed through `fn` */
function mapAttrs(xml: string, tag: string, attrs: string[], fn: (value: string) => string): string {
  const open = new RegExp(`<(?:[\\w.-]+:)?${tag}\\b(?:[^>"']|"[^"]*"|'[^']*')*>`, 'g')
  return xml.replace(open, (el) =>
    el.replace(new RegExp(`(\\s(?:${attrs.join('|')})=)(?:"([^"]*)"|'([^']*)')`, 'g'), (all, pre: string, a: string | undefined, b: string | undefined) => {
      const v = textContent(a ?? b ?? '')
      const w = fn(v)
      return w === v ? all : `${pre}"${escAttr(w)}"`
    }),
  )
}

/** the elements of a shape of a VML drawing (`<x:ClientData>`) that name the cells it is linked to */
const VML_LINKS = /(<((?:[\w.-]+:)?Fmla(?:Link|Range|Group|Txbx|Pict))>)([^<]*)(<\/\2>)/g

/** the cells a form control or a shape of a drawing is linked to, by `fn` */
const links = (fn: (f: string) => string) => (xml: string, path: string) =>
  isVml(path) ? xml.replace(VML_LINKS, (all, open: string, _name: string, text: string, close: string) => {
    const was = textContent(text)
    const next = fn(was)
    return next === was ? all : `${open}${escText(next)}${close}`
  })
  : isCtrlProp(path) ? mapAttrs(xml, 'formControlPr', CONTROL_LINKS, fn) : mapAttrs(xml, '(?:sp|graphicFrame|cxnSp)', ['textlink'], fn)

/** A pivot cache whose data is cells of a sheet: `<worksheetSource ref sheet>`, moved as `rw` moves them. */
function cacheSources(xml: string, rw: Rewrite): string {
  if (!xml.includes('worksheetSource')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  const walk = (list: RChild[]) => {
    for (const n of list) {
      if (!isNode(n)) continue
      if (local(n.q) === 'worksheetSource') {
        const ref = getAttr(n, 'ref')
        const on = getAttr(n, 'sheet')
        if (on === undefined) continue
        const next = rw.source(on, ref ?? '')
        if (next.sheet !== on) {
          setAttr(n, 'sheet', next.sheet)
          changed = true
        }
        if (ref !== undefined && next.ref !== ref) {
          setAttr(n, 'ref', next.ref)
          changed = true
        }
      } else walk(n.c)
    }
  }
  walk(nodes)
  return changed ? serialize(nodes) : xml
}

/** the formulas of the columns of a table part (calculated, totals), by `formula` */
export function rewriteTable(xml: string, formula: (text: string) => string): string {
  return followTable(xml, undefined, formula, { parts: [], headers: [], gone: [], removed: [] })!
}

/**
 * The formulas of a drawing and what it shows, copied with their sheet: the cells its charts draw and the cells its
 * shapes are linked to, by `formula`. `names`: the defined names; a chart of the newer kind names its cells by hidden
 * ones, whose formulas the copy says itself. A pivot chart of a pivot table of the sheet is the copy's one.
 */
export async function rewriteDrawn(pkg: OpcPackage, parts: { path: string; type: string }[], formula: (text: string) => string, names: Map<string, string>, sheet: { from: string; to: string }): Promise<void> {
  const of = (test: (type: string) => boolean) => parts.filter((p) => test(p.type)).map((p) => p.path)
  const cells = (f: string) => {
    const named = /^_xlchart\./i.test(f) ? names.get(f.toLowerCase()) : undefined
    if (named === undefined) return formula(f)
    const next = formula(named)
    return next === named ? f : next
  }
  await editParts(pkg, of((t) => t === 'chart' || t === 'chartEx'), (xml) => pivotSource(chartFormulas(xml, cells), sheet.from, sheet.to))
  await editParts(pkg, of((t) => t === 'drawing' || t === 'chartUserShapes'), links(formula))
}

/** `fn` over the text of each part of `paths` that the package has: the parts it changed */
async function editParts(pkg: OpcPackage, paths: Iterable<string>, fn: (xml: string, path: string) => string): Promise<PartEdit[]> {
  const out: PartEdit[] = []
  for (const path of new Set(paths)) {
    if (!pkg.has(path)) continue
    let prev: string
    try {
      prev = await pkg.text(path)
    } catch {
      continue
    }
    const next = fn(prev, path)
    if (next === prev) continue
    pkg.setPart(path, next)
    out.push({ path, prev, next })
  }
  return out
}

/** the defined names of the workbook part, each rewritten by `fn` */
function definedNames(xml: string, fn: (f: string, name: string) => string): string {
  if (!xml.includes('definedName')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  for (const n of kidsOf(kidOf(rootEl(nodes), 'definedNames'), 'definedName')) {
    const f = decodeX(textContent(n))
    const g = fn(f, getAttr(n, 'name') ?? '')
    if (g === f) continue
    n.c = [escText(xText(g))]
    changed = true
  }
  return changed ? serialize(nodes) : xml
}

/** a header cell to write: a table got a column */
export interface NewHeader {
  r: number
  c: number
  text: string
}

/** what `followParts` did */
export interface FollowedParts {
  /** the parts rewritten (a part that went has no text after) */
  parts: PartEdit[]
  /** the header cells of the columns tables got (a table names each of its columns in its first row) */
  headers: NewHeader[]
  /** the columns and tables that are gone: what names them has to say so */
  gone: ColumnRename[]
  /** the relationships of the sheets that led to a table that is gone (their `<tablePart>` goes too) */
  removed: { path: string; id: string }[]
}

/** takes `paths` out of the package, with what only they held up: every part that changed for it, as it was and is */
export async function dropParts(pkg: OpcPackage, paths: string[]): Promise<PartEdit[]> {
  const plan = await pkg.planRemoval(paths)
  const touched = [...plan.dropped, ...plan.dropped.map(relsPathFor), ...plan.referrers.map((r) => relsPathFor(r.part)), '[Content_Types].xml']
  const had = await Promise.all([...new Set(touched)].filter((p) => pkg.has(p)).map(async (path) => ({ path, prev: await pkg.text(path) })))
  await pkg.removeParts(paths)
  const out: PartEdit[] = []
  for (const { path, prev } of had) {
    const next = pkg.has(path) ? await pkg.text(path) : ''
    if (next !== prev) out.push({ path, prev, next })
  }
  return out
}

/** gives columns of the table of `part` their names: `names` by place, left to right */
export async function renameTableColumns(pkg: OpcPackage, part: string, names: Map<number, string>): Promise<PartEdit[]> {
  return editParts(pkg, [part], (xml) => {
    const nodes = parseRaw(xml)
    const cols = kidsOf(kidOf(rootEl(nodes), 'tableColumns'), 'tableColumn')
    for (const [i, name] of names) if (cols[i]) setAttr(cols[i], 'name', encodeColumn(name))
    return serialize(nodes)
  })
}

/**
 * The parts of the workbook besides the sheets, after `t`: the defined names (`mainPath` given; a renamed or deleted
 * sheet's are done with the list of sheets), the cells charts draw and pivot caches read, the cells form controls and
 * shapes are linked to (those of `own`, the sheets whose controls follow cells that move; every one of them for a sheet
 * renamed or deleted), and, for rows / columns inserted or deleted, the tables, pictures, charts and pivot tables of
 * the sheet itself, which are on cells (`own`). The formulas of the tables of every sheet of `book` follow as those of
 * cells do, and a table with none of its cells left is taken out of the package. `carried`: the tables a cut takes
 * with it (their range, filter and sort move; which sheet holds one is the caller's).
 */
export async function followParts(pkg: OpcPackage, t: Transform, own: { path: string; name: string }[], mainPath?: string, book = own, measures?: { was: Measure; now: Measure }, carried?: ReadonlySet<string>): Promise<FollowedParts> {
  const parts: PartEdit[] = []
  const found: FollowedParts = { parts, headers: [], gone: [], removed: [] }
  // (a sort moves cells within a range: nothing outside the sheet refers to their places)
  if (t.kind === 'sort') return found
  const rw = rewriteFor(t)
  const formula = (f: string) => rw.formula(f, '')
  // (the names Excel keeps for itself, a print area, are no ranges of a formula: a table that grows does not take them along)
  if (mainPath) parts.push(...(await editParts(pkg, [mainPath], (xml) => definedNames(xml, (f, name) => (t.kind === 'grow' && name.startsWith('_xlnm.') ? f : rw.name(f))))))
  parts.push(...(await editParts(pkg, pkg.paths().filter(isChart), (xml) => {
    const next = chartFormulas(xml, formula)
    return t.kind === 'rename' ? pivotSource(next, t.from, t.to) : next
  })))
  const names = t.kind === 'move' && t.move.over ? parts.find((p) => p.path === mainPath) : undefined
  if (names && t.kind === 'move') {
    // (the names Excel keeps for cells of a sheet, its filter and its print area, are places as the target of a link is: they lose no cell)
    const place = rewriteFor({ kind: 'move', move: { ...t.move, over: false } }).name
    names.next = definedNames(names.prev, (f, name) => (/^_xlnm\./i.test(name) ? place(f) : rw.name(f)))
    pkg.setPart(names.path, names.next)
  }
  const everywhere = t.kind === 'rename' || t.kind === 'drop'
  const ownPaths = new Set(own.map((s) => s.path))
  const bookRels = await Promise.all(book.map(async (s) => ({ path: s.path, name: s.name, rels: [...((await pkg.rels(s.path).catch(() => undefined))?.values() ?? [])] })))
  const of = (type: string) => bookRels.filter((s) => ownPaths.has(s.path)).flatMap((s) => s.rels.filter((r) => r.type.endsWith('/' + type) && !r.external).map((r) => r.target))
  if (t.kind === 'shift') {
    parts.push(...(await editParts(pkg, of('drawing'), (xml) => followDrawing(xml, t.shift, measures))))
    // the pivot tables of the sheet (where they are)
    parts.push(...(await editParts(pkg, of('pivotTable'), (xml) => followPivotLocation(xml, t.shift))))
  }
  const rename = t.kind === 'columns' ? columnRenamer(t.renames) : undefined
  const dropped: string[] = []
  for (const s of book) {
    const shift = t.kind === 'shift' && own.some((o) => o.path === s.path) ? t.shift : undefined
    for (const rel of (await pkg.rels(s.path).catch(() => undefined))?.values() ?? []) {
      if (!rel.type.endsWith('/table') || rel.external) continue
      const table = (xml: string) => {
        if (t.kind === 'move') return carried?.has(rel.target) ? movedTable(xml, t.move) : besideMove(xml, t.move, s.name)
        // (a row inserted above the first one takes that place: the column formula is written for it as before)
        const anchored = shift && ((f: string) => shiftFormula(f, { sheet: (t as { sheet: string }).sheet, formulaSheet: s.name, ...shift, fixed: true }))
        const next = followTable(xml, shift, (f, name, at) => (rename ? rename(f, name) : rw.formula(f, s.name, at)), found, anchored)
        if (next !== null) return next
        dropped.push(rel.target)
        found.removed.push({ path: s.path, id: rel.id })
        return xml
      }
      parts.push(...(await editParts(pkg, [rel.target], table)))
    }
  }
  if (dropped.length) parts.push(...(await dropParts(pkg, dropped)))
  // the pivot caches that read the cells (what they read)
  parts.push(...(await editParts(pkg, pkg.paths().filter(isPivotCache), (xml) => cacheSources(xml, rw))))
  // the cells form controls and shapes are linked to
  if (everywhere) parts.push(...(await editParts(pkg, pkg.paths().filter((p) => isCtrlProp(p) || isDrawing(p) || isVml(p)), links(formula))))
  else
    for (const s of bookRels) {
      const mine = (f: string) => rw.formula(f, s.name)
      const at = (type: string) => s.rels.filter((r) => r.type.endsWith('/' + type) && !r.external).map((r) => r.target)
      const linked = links(mine)
      // (the VML drawing, one part, takes its links and its places in one edit;
      // only the shifted sheet's own VML shapes move)
      const vml = (xml: string, path: string) => linked(t.kind === 'shift' && ownPaths.has(s.path) ? followVml(xml, t.shift) : xml, path)
      parts.push(...(await editParts(pkg, [...at('ctrlProp'), ...at('drawing')], linked)), ...(await editParts(pkg, at('vmlDrawing'), vml)))
    }
  return found
}

// ---------------------------------------------------------------- parts changed, as content

/** what a `PartEdit` changed, as content that another copy's text of the part takes (see `patchPart`) */
export interface PartPatch {
  path: string
  /** [the token before, the token before the change, after it, which of the like pairs it is in each text] */
  edits: [before: string, prev: string, next: string, nPrev: number, nNext: number][]
}

const tokens = (xml: string) => xml.match(/<(?:[^>"']|"[^"]*"|'[^']*')*>|[^<]+/g) ?? []

/** the values changed between the two texts of a part (they differ in values only: nothing is added or taken out) */
export function partPatch(e: PartEdit): PartPatch {
  const [a, b] = [tokens(e.prev), tokens(e.next)]
  const out: PartPatch = { path: e.path, edits: [] }
  if (a.length !== b.length) return out
  const [na, nb] = [new Map<string, number>(), new Map<string, number>()]
  const count = (m: Map<string, number>, before: string, token: string) => {
    const key = before + '\n' + token
    const n = m.get(key) ?? 0
    m.set(key, n + 1)
    return n
  }
  for (let i = 0; i < a.length; i++) {
    const [p, q] = [count(na, a[i - 1] ?? '', a[i]), count(nb, a[i - 1] ?? '', b[i])]
    // (a hidden name that went to another sheet with its table: its sheet is a number, which another has once sheets are put
    // in or moved. It follows its table wherever a change puts that, see `fitQueryTables`)
    if (a[i] !== b[i] && !/^<(?:[\w.-]+:)?definedName\b/.test(a[i])) out.edits.push([a[i - 1] ?? '', a[i], b[i], p, q])
  }
  return out
}

/**
 * `xml` with the values of `patch` taken back (`which` 'prev') or made again, each where the part still holds what the
 * change left: found by the token before it and which of the like ones it is, so that a part that says more in other
 * places (a saved file's) takes the same change.
 */
export function patchPart(xml: string, patch: PartPatch, which: 'prev' | 'next'): string {
  const list = tokens(xml)
  const want = new Map<string, string>()
  for (const [before, prev, next, nPrev, nNext] of patch.edits) want.set(`${before}\n${which === 'prev' ? next : prev}\n${which === 'prev' ? nNext : nPrev}`, which === 'prev' ? prev : next)
  const seen = new Map<string, number>()
  const met = new Set<string>()
  const done = new Set<number>()
  let before = ''
  const out = list.map((token, i) => {
    const key = before + '\n' + token
    const n = seen.get(key) ?? 0
    seen.set(key, n + 1)
    before = token
    const at = `${key}\n${n}`
    const to = want.get(at)
    if (to === undefined) return token
    met.add(at)
    done.add(i)
    return to
  })
  // A name of several areas, or a formula of several references, that somebody else's change has rewritten since: those
  // of its references that are as the change left them. Only where it is plain which one it is: the one that follows
  // the same token (a name says which it is), of several the one that shares the most ends of references.
  let after: Map<string, number[]> | undefined
  for (const [at, next] of want) {
    if (met.has(at)) continue
    if (!after) {
      after = new Map()
      for (let i = 1; i < list.length; i++) {
        if (list[i].startsWith('<')) continue
        const had = after.get(list[i - 1])
        if (had) had.push(i)
        else after.set(list[i - 1], [i])
      }
    }
    const [before, left] = at.split('\n')
    if (left.startsWith('<') || next.startsWith('<')) continue
    const [was, to] = [textContent(left), textContent(next)]
    const like = (after.get(before) ?? []).flatMap((i) => {
      const now = textContent(list[i])
      const back = done.has(i) ? undefined : refsBack(now, was, to)
      return back === undefined || back === now ? [] : [{ i, now, back, n: sharedEnds(now, was) }]
    })
    const top = like.reduce((n, x) => Math.max(n, x.n), 0)
    const [most, ...equal] = like.filter((x) => x.n === top)
    // (the same twice, as the names of two series: one after the other)
    if (!most || equal.some((x) => x.now !== most.now)) continue
    out[most.i] = escText(most.back)
    done.add(most.i)
  }
  return out.join('')
}

/**
 * The table of `xml`, which a cut took from sheet `from` to sheet `to`, put back over `at` (or over it again): by
 * where it is wanted, not by what its part said then, so that it goes there whatever moved rows and columns since. It is
 * as large as `at`: rows somebody put into it where it was are left out, rows put where it goes are its own.
 */
export function placedTable(xml: string, at: Range, from: string, to: string): string {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)
  const ref = table && getAttr(table, 'ref')
  const now = ref ? areasOf(ref.replace(/\$/g, ''))?.[0] : undefined
  if (!table || !now) return xml
  const moved = parseRaw(movedTable(xml, { from, to, r0: now.r0, c0: now.c0, r1: now.r1, c1: now.c1, dr: at.r0 - now.r0, dc: at.c0 - now.c0 }))
  const root = rootEl(moved)!
  const say = (g: Range) => `${colName(g.c0)}${g.r0 + 1}:${colName(g.c1)}${g.r1 + 1}`
  setAttr(root, 'ref', say(at))
  const filter = root.c.find((k): k is RNode => isNode(k) && local(k.q) === 'autoFilter')
  if (filter) setAttr(filter, 'ref', say({ ...at, r1: at.r1 - (Number(getAttr(root, 'totalsRowCount')) || 0) }))
  return serialize(moved)
}

/** a table that a cut takes along, cells and all: what it says of its cells says where they are now */
function movedTable(xml: string, m: MoveOp): string {
  const nodes = parseRaw(xml)
  const walk = (n: RNode) => {
    const ref = getAttr(n, 'ref')
    const g = ref === undefined ? undefined : areasOf(ref.replace(/\$/g, ''))?.[0]
    if (g) setAttr(n, 'ref', `${colName(g.c0 + m.dc)}${g.r0 + m.dr + 1}:${colName(g.c1 + m.dc)}${g.r1 + m.dr + 1}`)
    const kind = local(n.q)
    if (kind === 'calculatedColumnFormula' || kind === 'totalsRowFormula') {
      const was = decodeX(textContent(n))
      // (a cell that the table lands on is gone for the row that read it, not for the others: see `besideMove`)
      const now = moveRefsInFormula(was, kind === 'calculatedColumnFormula' && m.over ? { ...m, over: 'fixed' } : m, m.to, m.from)
      if (now !== was) n.c = [escText(xText(now))]
    } else for (const k of n.c) if (isNode(k)) walk(k)
  }
  walk(rootEl(nodes)!)
  return serialize(nodes)
}

/**
 * A table of the sheet `home` that stays where it is, after a move of other cells. The formula of a calculated column is
 * written for its first row of data and read by each of them, and by those the table gets: what the move did to the
 * cells of one row is said by the formula of that row alone.
 */
function besideMove(xml: string, m: MoveOp, home: string): string {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)
  const at = areasOf((table && getAttr(table, 'ref')?.replace(/\$/g, '')) ?? '')?.[0]
  if (!table || !at) return xml
  const rows = at.r1 - at.r0 - (getAttr(table, 'headerRowCount') !== '0' ? 1 : 0) - (Number(getAttr(table, 'totalsRowCount')) || 0)
  let changed = false
  for (const f of kidsOf(kidOf(table, 'tableColumns'), 'tableColumn').flatMap((col) => kidsOf(col))) {
    const column = local(f.q) === 'calculatedColumnFormula'
    if (!column && local(f.q) !== 'totalsRowFormula') continue
    const was = decodeX(textContent(f))
    // (one row under the first at least: the next that is typed)
    const now = moveRefsInFormula(was, m, home, home, true, column ? { r0: 0, c0: 0, r1: Math.max(1, rows), c1: 0 } : undefined)
    if (now === was) continue
    f.c = [escText(xText(now))]
    changed = true
  }
  return changed ? serialize(nodes) : xml
}

/**
 * A table after a change. Its formulas (of a calculated column, of the totals row) read as `formula` says. Rows or
 * columns of its sheet (`s`): its range, filter and sort move; a header or totals row deleted is one it has no more;
 * columns inserted in it or deleted from it are its own. Null: none of its cells is left.
 */
function followTable(xml: string, s: Shift | undefined, formula: (text: string, table: string, at?: { r: number; c: number }) => string, found: FollowedParts, anchored?: (text: string) => string): string | null {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)
  const ref = table && getAttr(table, 'ref')
  const at = ref ? areasOf(ref.replace(/\$/g, ''))?.[0] : undefined
  if (!table || !at) return xml
  const name = getAttr(table, 'displayName') ?? getAttr(table, 'name') ?? ''
  const next = s ? shiftSqref(ref!, [s]) : ref!
  if (next === null) {
    found.gone.push({ table: name, from: null, to: null })
    return null
  }
  let changed = false
  const list = kidOf(table, 'tableColumns')
  const cols = kidsOf(list, 'tableColumn')
  const deleted = (i: number) => !!s && s.delta < 0 && i >= s.at && i < s.at - s.delta
  const header = getAttr(table, 'headerRowCount') !== '0'
  // (formulas of a column are written for its first row of data: with that row gone, for the first one left)
  const first = at.r0 + (header ? 1 : 0)
  const skip = s?.axis === 'row' && deleted(first) ? s.at - s.delta - first : 0
  for (const [i, col] of cols.entries()) {
    for (const f of kidsOf(col)) {
      const kind = local(f.q)
      if (kind !== 'calculatedColumnFormula' && kind !== 'totalsRowFormula') continue
      const was = decodeX(textContent(f))
      const from = kind === 'calculatedColumnFormula' && skip ? translateFormula(was, skip, 0) : was
      const now = kind === 'calculatedColumnFormula' && anchored && s?.axis === 'row' && s.delta > 0 && s.at === first ? anchored(from) : formula(from, name, kind === 'calculatedColumnFormula' ? { r: first, c: at.c0 + i } : undefined)
      if (now === was) continue
      f.c = [escText(xText(now))]
      changed = true
    }
  }
  if (!s) return changed ? serialize(nodes) : xml

  const to = areasOf(next)![0]
  const totals = Number(getAttr(table, 'totalsRowCount') ?? 0) > 0
  if (s.axis === 'row') {
    if (header && deleted(at.r0)) {
      setAttr(table, 'headerRowCount', '0')
      table.c = table.c.filter((c) => !(isNode(c) && local(c.q) === 'autoFilter'))
    }
    if (totals && deleted(at.r1)) {
      table.a = table.a.replace(/\s+totalsRowCount\s*=\s*("[^"]*"|'[^']*')/, '')
      // (as Excel does, what the columns say of it goes with it: a copy whose file was not saved since a total was typed says less of it)
      for (const c of cols) {
        for (const attr of ['totalsRowLabel', 'totalsRowFunction']) setAttr(c, attr, undefined)
        c.c = c.c.filter((k) => !(isNode(k) && local(k.q) === 'totalsRowFormula'))
        c.self = !c.c.length
      }
    }
  } else if (list && cols.length === at.c1 - at.c0 + 1) {
    const P = prefixOf(table.q)
    if (s.delta > 0 && s.at > at.c0 && s.at <= at.c1) {
      // columns inserted inside: each is a column of the table, named in its header row
      const names = new Set(cols.map((c) => (getAttr(c, 'name') ?? '').toLowerCase()))
      let id = Math.max(0, ...cols.map((c) => Number(getAttr(c, 'id')) || 0))
      const added: RNode[] = []
      for (let k = 0, n = cols.length + 1; k < s.delta; k++) {
        while (names.has(`column${n}`)) n++
        const column = `Column${n}`
        names.add(column.toLowerCase())
        added.push(el(P + 'tableColumn', { id: String(++id), name: column }))
        // (the sheet's own row, where the table moved to if rows moved before)
        if (header) found.headers.push({ r: at.r0, c: s.at + k, text: column })
      }
      list.c.splice(list.c.indexOf(cols[s.at - at.c0]), 0, ...added)
    } else if (s.delta < 0) {
      const gone = new Set<RChild>(cols.filter((_, i) => deleted(at.c0 + i)))
      for (const c of gone) found.gone.push({ table: name, from: decodeColumn(getAttr(c as RNode, 'name') ?? ''), to: null })
      if (gone.size) list.c = list.c.filter((c) => !gone.has(c))
    }
    if (getAttr(list, 'count') !== undefined) setAttr(list, 'count', String(kidsOf(list, 'tableColumn').length))
  }
  setAttr(table, 'ref', next.includes(':') ? next : `${next}:${next}`)

  const drop = (parent: RNode, child: RNode) => void parent.c.splice(parent.c.indexOf(child), 1)
  /** moves the `ref` of `n`; one with all its cells deleted goes from `parent` */
  const move = (parent: RNode, n: RNode): boolean => {
    const was = getAttr(n, 'ref')
    const now = was === undefined ? was : shiftSqref(was, [s])
    if (now === null) drop(parent, n)
    else if (now !== was) setAttr(n, 'ref', now!)
    return now !== null
  }
  const sorts = (parent: RNode) => {
    for (const st of kidsOf(parent, 'sortState')) {
      if (!move(parent, st)) continue
      const had = kidsOf(st, 'sortCondition')
      // (a sort by nothing is no sort)
      if (had.filter((c) => move(st, c)).length === 0 && had.length) drop(parent, st)
    }
  }
  sorts(table)
  const filter = kidOf(table, 'autoFilter')
  const had = filter && areasOf((getAttr(filter, 'ref') ?? '').replace(/\$/g, ''))?.[0]
  if (filter && move(table, filter)) {
    // (rows inserted above the totals row are rows of the table, below the last one its filter had)
    if (had && s.axis === 'row' && s.delta > 0 && s.at === at.r1 && had.r1 === at.r1 - 1 && totals) setAttr(filter, 'ref', areaText({ ...had, r1: to.r1 - 1 }))
    sorts(filter)
    // a filtered column is named by its place in the table: it keeps the column, wherever that is now
    for (const f of kidsOf(filter, 'filterColumn')) {
      const col = at.c0 + Number(getAttr(f, 'colId') ?? 0)
      const now = s.axis === 'col' ? shiftIndex(col, s) : col
      if (now === null) drop(filter, f)
      else setAttr(f, 'colId', String(now - to.c0))
    }
  }
  return serialize(nodes)
}

/** A pivot table after the shift: the cells it fills (`<location ref>`; the offsets of its header and data are relative to it). */
function followPivotLocation(xml: string, s: Shift): string {
  if (!xml.includes('location')) return xml
  const nodes = parseRaw(xml)
  const loc = kidOf(rootEl(nodes), 'location')
  const ref = loc && getAttr(loc, 'ref')
  if (!loc || !ref) return xml
  const next = shiftSqref(ref, [s])
  // all its cells deleted: left as it is (taking a pivot table out of a workbook is more than its part)
  if (next === null || next === ref) return xml
  setAttr(loc, 'ref', next)
  return serialize(nodes)
}

/**
 * A drawing after the shift: the cells its pictures and charts are anchored to moved. One that is to keep its size or
 * its place (`editAs`) gets the cells that keep it, by the sizes before and after (`measures`, see `anchors.ts`).
 */
function followDrawing(xml: string, s: Shift, measures?: { was: Measure; now: Measure }): string {
  if (measures) return fitDrawing(xml, measures.was, measures.now, s, (piece) => followDrawing(piece, s))
  const tag = s.axis === 'row' ? 'row' : 'col'
  const max = lastOf(s)
  // <xdr:row>12</xdr:row> inside <xdr:from> / <xdr:to>: a corner in a deleted row / column lands on the first one after
  return xml.replace(new RegExp(`(<((?:[\\w.-]+:)?)${tag}>)\\s*(\\d+)\\s*(</\\2${tag}>)`, 'g'), (all, open: string, _p: string, v: string, close: string) => {
    const x = Number(v)
    const y = Math.min(max, shiftIndex(x, s) ?? s.at)
    return y === x ? all : `${open}${y}${close}`
  })
}

/**
 * A VML drawing after the shift: the shapes of form controls and embedded objects moved (`<x:Anchor>`: column, offset,
 * row, offset of one corner, then of the other). The shapes of notes stay: they are written again from the notes.
 */
function followVml(xml: string, s: Shift): string {
  const corners = s.axis === 'row' ? [2, 6] : [0, 4]
  const max = lastOf(s)
  return xml.replace(/<((?:[\w.-]+:)?)ClientData\b[^>]*>[\s\S]*?<\/\1ClientData>/g, (data) =>
    /ObjectType\s*=\s*["']Note["']/.test(data)
      ? data
      : data.replace(/(<((?:[\w.-]+:)?Anchor)>)([^<]*)(<\/\2>)/g, (all, open: string, _name: string, text: string, close: string) => {
          const parts = text.split(',')
          if (parts.length !== 8) return all
          for (const i of corners) {
            const x = Number(parts[i])
            const y = Math.min(max, shiftIndex(x, s) ?? s.at)
            if (y !== x) parts[i] = parts[i].replace(/\d+/, String(y))
          }
          return `${open}${parts.join(',')}${close}`
        }),
  )
}

/** `sheetTail` of a sheet part held as text */
export function tailOfXml(xml: string): string {
  const m = /<\/(?:[\w.-]+:)?sheetData>|<(?:[\w.-]+:)?sheetData\s*\/>/.exec(xml)
  return m ? xml.slice(m.index + m[0].length) : ''
}

/**
 * The text of a sheet part from the end of its rows on (the filters, validations, conditional formats… after
 * `</sheetData>`), read without holding the rows.
 */
export async function sheetTail(pkg: OpcPackage, path: string): Promise<string> {
  const reader = (await pkg.plainStream(path)).getReader()
  const dec = new TextDecoder()
  let tail = ''
  let found = false
  for (;;) {
    const { done, value } = await reader.read()
    const text = done ? dec.decode() : dec.decode(value, { stream: true })
    if (found) tail += text
    else {
      // (the closing tag may straddle two reads: the end of the last one is kept)
      const s = tail + text
      const m = /<\/(?:[\w.-]+:)?sheetData>|<(?:[\w.-]+:)?sheetData\s*\/>/.exec(s)
      if (m) {
        found = true
        tail = s.slice(m.index + m[0].length)
      } else tail = s.slice(-32)
    }
    if (done) break
  }
  return found ? tail : ''
}
