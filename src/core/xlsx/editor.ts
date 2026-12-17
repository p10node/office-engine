/**
 * XLSX editing: cell values/formats live in the worker's SheetData; on save each
 * edited sheet is streamed through a rewriter that only touches edited rows.
 */
import { officeHex } from '../color'
import { relOfType, type OpcPackage } from '../opc'
import { checkedComment, type DocComment } from '../comments'
import { writeXlsxComments } from './comments'
import {
  clone, el, escAttr, escText, relIdAttrs, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, setOrdered, textContent,
  type RChild, type RNode,
} from '../raw'
import { decodeEntities, parseXml } from '../xml'
import { BUILTIN_FORMATS, isDateFormat } from './numfmt'
import { readTyped, type TypedNumber } from '../number-input'
import { parseSheetStyles } from './styles'
import { getDate1904, isoToSerial, serialSeconds, serialToYmd, setDate1904 } from './formula/dates'
import type { BookOp, BorderKind, CellInput, ClipCell, ColInfo, FilterValues, FindOptions, FmtPatch, ListRule, ListValues, Merge, Range, Refused, RowAttrs, SetOptions, SheetOp, SheetProgress, XfSpec, XlsxClip, XlsxEditResult } from './types'
import { LIST_REFUSED, listFormula, mapValidations, stops, validationAt, validationsXml, withinRange, withoutRange, type DataValidation } from './validation'
import { expandShared, overflows, restore, setColStyle, setColWidth, setFormula, setMerge, setRowHeight, shiftSheet, snapshot, type Snapshot } from './structure'
import { dropSheetInFormula, FormulaSyntaxError, moveRefsInFormula, parseFormula, renameSheetInFormula, shiftFormula, translateFormula, withFunctionPrefixes, type Ast, type MoveOp, type RefAddr } from './formula'
import { applyDelta, joinCols, layoutDelta, layoutState, restoreDelta, type LayoutDelta, type LayoutState } from './layout'
import { loadDelimited, type DelimitedImport } from './import'
import { tsvCell } from './clip'
import { compare } from './formula/values'
import type { Value } from './formula'
import { dataTableXml, isXml, xtraOf } from './cellxtra'
import { followNodes, followParts, followSheetTail, renameInCharts, sheetTail, type ForeignShift, type PartEdit } from './follow'
import {
  colAt, colName, DEFAULT_STYLES_PART, ownRow, MAX_COL, MAX_ROWS, parseRef, rowSizesOf, SheetData, sheetFilter, stylesPartOf, T_BOOL, T_DATE, T_EMPTY, T_ERR, T_NUM,
  T_SST, T_STR, XlsxWorkbook, type FilterCol, type ListItem, type ListRead,
} from './workbook'
import { quoteSheet } from './formula/refs'
import { MarkFlags, MarkTracker, type MarkOwner } from './marks'
import { TABLE_FILTER } from './types'

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

type Entry = [number, unknown, number]
interface CellChange {
  key: number
  prev: Entry | null
  prevF?: string
  next: Entry | null
  nextF?: string
  /**
   * Whether the formula before / after is a dynamic array formula. `nextD` left out: the formula says (one typed is
   * dynamic when it may give several values); a formula copied is what its source is. Both are known once the
   * change was applied: undoing and redoing put back what was.
   */
  prevD?: boolean
  nextD?: boolean
}
/** what the formulas know of the workbook besides its cells: the defined names and the tables */
interface BookState {
  names: XlsxWorkbook['names']
  tables: XlsxWorkbook['tables']
  pivots: XlsxWorkbook['pivots']
}

export interface Change {
  sheet: number
  cells: CellChange[]
  range: Range
  /**
   * what the change did to the layout (merges, sizes, hidden rows, panes, filter): only the keys it touched, each with its
   * value before and after (see `layout.ts`: undoing puts back those keys and leaves what others set on the others)
   */
  lay?: LayoutDelta
  /** whole-sheet snapshots (row/column insert/delete) */
  full?: { before: Snapshot; after: Snapshot }
  /** comments the change moved or took away (inserted / deleted rows and columns): their values before / after */
  cm?: { before: [string, DocComment | null][]; after: [string, DocComment | null][] }
  /** formulas of the other sheets the change rewrote (they read rows / columns that moved): their text before / after */
  others?: { sheet: number; key: number; prev: string; next: string }[]
  /** parts rewritten with it (defined names, tables, drawings, charts following rows / columns that moved) */
  parts?: PartEdit[]
  /** the defined names and the tables as the formulas see them, before and after (they follow the rows / columns too) */
  book?: { before: BookState; after: BookState }
  /**
   * The rows of `range` put in another order (a sort): row `i` of the range took the cells of row `order[i]`. The
   * cells are moved, not kept here; the formulas among them, as their text was before and is after (it follows the
   * move), by cell.
   */
  sort?: { order: number[]; before: [number, string][]; after: [number, string][] }
  /**
   * the data validations of sheets before and after. `range`: the cells they were set on (without it they followed
   * rows / columns); a validation is never changed in place, the list is
   */
  rules?: { sheet: number; range?: Range; before: DataValidation[]; after: DataValidation[] }[]
  /** the format (style index) of cells before and after, by cell key; -1: no cell (the change made one to hold a format) */
  restyle?: { keys: Float64Array; before: Int32Array; after: Int32Array }
  /** rows were hidden or shown by the sheet's filter: the formulas that leave filtered rows out are computed again */
  filtered?: boolean
}

/** a cell of a change as content: kind, value, format (an index into `XRec.styles`), and for a shared string its text */
export type XEntry = [type: number, value: unknown, style: number, text?: string]

/**
 * A recorded change as content, for an operation to carry (see `XlsxEditor.portable`): what a `Change` says, with the
 * formats as what they are (`styles`: by the index the cells name them with, which is the sender's), the sheets by
 * their part, and the cells whose format changed in runs (`packRuns`: a column formatted is three numbers).
 */
export interface XRec {
  sheet: string
  range: Range
  cells: { key: number; prev: XEntry | null; next: XEntry | null; prevF?: string; nextF?: string; prevD?: boolean; nextD?: boolean }[]
  lay?: LayoutDelta
  rules?: { sheet: string; range?: Range; before: DataValidation[]; after: DataValidation[] }[]
  others?: { sheet: string; key: number; prev: string; next: string }[]
  restyle?: { keys: number[]; before: number[]; after: number[] }
  sort?: { order: number[]; before: [number, string][]; after: [number, string][] }
  cm?: { before: [string, DocComment | null][]; after: [string, DocComment | null][] }
  filtered?: boolean
  styles: Record<number, XfSpec>
}

/** numbers as runs of equal steps: [first, step, count, …] */
function packRuns(xs: ArrayLike<number>): number[] {
  const out: number[] = []
  for (let i = 0; i < xs.length; ) {
    const step = i + 1 < xs.length ? xs[i + 1] - xs[i] : 0
    let j = i + 1
    while (j + 1 < xs.length && xs[j + 1] - xs[j] === step) j++
    j = Math.min(j, xs.length - 1)
    out.push(xs[i], step, j - i + 1)
    i = j + 1
  }
  return out
}

/** the numbers `packRuns` packed (undefined: not runs, or more than `max` numbers) */
function unpackRuns(p: unknown, max: number): number[] | undefined {
  if (!Array.isArray(p) || p.length % 3) return undefined
  const out: number[] = []
  for (let i = 0; i < p.length; i += 3) {
    const [first, step, count] = [p[i], p[i + 1], p[i + 2]]
    if (!Number.isFinite(first) || !Number.isFinite(step) || !Number.isInteger(count) || count < 1 || out.length + count > max) return undefined
    for (let k = 0; k < count; k++) out.push(first + k * step)
  }
  return out
}

/** the distinct values the list of a filter column holds at most (as Excel's) */
const FILTER_VALUES_MAX = 10_000

/** the runs of hidden rows a filter operation says at most (`XlsxEditResult.filtered`): past it, they are not said */
const FILTER_RUNS_MAX = 20_000

/** the functions that give a date: a cell without a format shows their result as one */
const DATE_FUNCTIONS = new Set(['TODAY', 'DATE', 'DATEVALUE', 'EDATE', 'EOMONTH', 'WORKDAY'])

/** cells a format of whole columns / rows may make where they cross rows / columns that have a format of their own */
const MAX_CELLS_MADE = 200_000

/** cells an edit may touch at once (each is kept for Undo) */
const MAX_CELLS_AT_ONCE = 2_000_000

/** the cell a copied one is pasted as: its value checked (the cells of a paste may come from anywhere), with format `st` */
function clipEntry(cell: NonNullable<ClipCell>, st: number): Entry | null {
  const [t, v] = cell
  switch (t) {
    case T_NUM:
      return typeof v === 'number' && Number.isFinite(v) ? [T_NUM, v, st] : null
    case T_STR:
    case T_ERR:
    case T_DATE:
      return typeof v === 'string' ? [t, v, st] : null
    case T_BOOL:
      return [T_BOOL, v ? 1 : 0, st]
    default:
      return st ? [T_EMPTY, '', st] : null
  }
}


const FONT_ORDER = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme']
const WB_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences',
  'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
  'fileRecoveryPr', 'webPublishObjects', 'extLst',
]
/** a style section's mark (`StyleEditor.mark`) when it was not there / was there empty, written `<x/>` */
const ABSENT = -1
const EMPTY = -2
const SS_ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']

// ---------------------------------------------------------------- cell storage helpers

function rowOf(d: SheetData, r: number, create: boolean): unknown[] | undefined {
  let row = ownRow(d, r)
  if (!row && create) d.rows[r] = row = []
  return row
}

export function getEntry(d: SheetData, r: number, c: number): Entry | null {
  const row = d.rows[r]
  if (!row) return null
  for (let k = 0; k < row.length; k += 4) if (row[k] === c) return [row[k + 1] as number, row[k + 2], row[k + 3] as number]
  return null
}

function setEntry(d: SheetData, r: number, c: number, e: Entry | null) {
  // the file does not have this row's edit: its page stays in memory (and must be there: a fresh row would lose the rest)
  if (d.pages && !d.pages.has(r)) throw new Error('Row not in memory')
  d.pages?.pin(r)
  const row = rowOf(d, r, !!e)
  if (!row) return
  let k = 0
  for (; k < row.length; k += 4) if ((row[k] as number) >= c) break
  const exists = k < row.length && row[k] === c
  if (!e) {
    if (exists) row.splice(k, 4)
    if (!row.length) d.rows[r] = undefined
    return
  }
  if (exists) {
    row[k + 1] = e[0]
    row[k + 2] = e[1]
    row[k + 3] = e[2]
  } else row.splice(k, 0, c, e[0], e[1], e[2])
  if (r > d.maxRow) d.maxRow = r
  if (c > d.maxCol) d.maxCol = c
}

/**
 * A date typed as 2024-01-15 or 15/01/2024 (day first; month first when only that reads as a date: 1/15/2024), with
 * an optional time: its serial number and the format that shows it as typed. Undefined for what is not a date of
 * the calendar (31/02/2024, 15/15/2024): it stays text, never another date.
 */
function dateInput(t: string, date1904: boolean): { serial: number; fmt: string } | undefined {
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t)
  let y: number, mo: number, d: number
  let fmt = 'yyyy-mm-dd'
  if (m) [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])]
  else {
    m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t)
    if (!m) return undefined
    ;[d, mo, y] = [Number(m[1]), Number(m[2]), Number(m[3])]
    fmt = 'dd/mm/yyyy'
    if (mo > 12 && d <= 12) {
      ;[d, mo] = [mo, d]
      fmt = 'mm/dd/yyyy'
    }
  }
  const [hh, mi, ss] = [Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0)]
  if (y < (date1904 ? 1904 : 1900) || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > new Date(Date.UTC(y, mo, 0)).getUTCDate() || hh > 23 || mi > 59 || ss > 59) return undefined
  const ms = Date.UTC(y, mo - 1, d, hh, mi, ss)
  // a workbook counting its dates from 1904 holds them 1462 days lower
  const serial = ms / 86400000 + 25569 - (date1904 ? 1462 : 0)
  // (the dates before March 1900 are off by the day Excel adds to February 1900: left as text)
  if (!date1904 && serial < 61) return undefined
  if (m[4] !== undefined) fmt += m[6] !== undefined ? ' hh:mm:ss' : ' hh:mm'
  return { serial, fmt }
}

/** what the cell typed into is formatted as, for reading what is typed */
interface InputContext {
  /** its number format ('' or "General": none) */
  fmt: string
  date1904: boolean
  /** the BCP 47 tag numbers are typed in (undefined: a decimal point) */
  locale?: string
}

const noQuotes = (fmt: string) => fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')

const ERROR_INPUT = /^#(?:N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!)$/i

/**
 * The format that shows an amount as typed ("1,234,567", "$50", "€1,200.50", "50 ₫"): grouped, with the decimals typed
 * (a currency shows cents when cents were typed), the currency where it was. A format code, the same in every locale.
 */
function amountFormat(n: TypedNumber): string {
  const digits = '#,##0' + (n.decimals ? '.' + '0'.repeat(n.currency ? Math.max(2, n.decimals) : n.decimals) : '')
  return !n.currency ? digits : n.after ? `${digits}" ${n.currency}"` : `"${n.currency}"${digits}`
}

/** whether text reads as a formula that reads a cell or calls a function (what makes "+A1+B1" one, and not "-5" or "- item") */
/**
 * A formula as it is entered: with the parentheses it leaves open closed ("=SUM(A1:A3" → "=SUM(A1:A3)", as Excel
 * does). Undefined when it ends where something must follow ("=1+", "=A1&", "=\"open text"): not a formula yet.
 * Anything else the reader does not understand is kept as typed: it may be a formula of a kind it does not know.
 */
function typedFormula(f: string): string | undefined {
  let text = f
  for (let closed = 0; closed <= 64; closed++) {
    try {
      parseFormula(text)
      return text
    } catch (e) {
      if (!(e instanceof FormulaSyntaxError)) return f
      if (e.message === 'unterminated string') return undefined
      // wrong before its end: as typed it is something the reader does not know; with parentheses closed, it was not finished
      if (e.pos !== -1) return closed ? undefined : f
      // (-1: the formula ended where more was expected: an argument list or a group left open, or an operator with nothing after it)
      text += ')'
    }
  }
  return undefined
}

function readsOrCalls(text: string): boolean {
  let ast: Ast
  try {
    ast = parseFormula(text)
  } catch {
    return false
  }
  const has = (n: Ast): boolean => {
    switch (n.type) {
      case 'ref':
      case 'range':
      case 'call':
        return true
      case 'unary':
      case 'percent':
        return has(n.arg)
      case 'binary':
        return has(n.left) || has(n.right)
      case 'union':
        return n.items.some(has)
      default:
        return false
    }
  }
  return has(ast)
}

/**
 * The cell for what was typed. `want`: the number format to give a cell that has none, so that what was typed as a
 * date or a percentage shows as one (as Excel does).
 */
function parseInput(input: string, style: number, ctx: InputContext = { fmt: '', date1904: false }): { e: Entry | null; f?: string; want?: string } {
  if (input === '') return { e: style ? [T_EMPTY, '', style] : null }
  // a cell formatted as Text holds what is typed as it is typed: a phone number keeps its zeros, a formula is its text
  if (ctx.fmt === '@') return { e: [T_STR, input, style] }
  if (input.startsWith('=') && input.length > 1) {
    const f = typedFormula(input.slice(1))
    // not a formula yet ("=1+"): the text typed, which a file can hold (a formula that does not read cannot: Excel repairs the file)
    return f === undefined ? { e: [T_STR, input, style] } : { e: [T_STR, '=' + f, style], f }
  }
  const t = input.trim()
  const general = !ctx.fmt || /^general$/i.test(ctx.fmt)
  // "+A1+B1", "-A1", "@SUM(A1:A3)": a formula as a numeric keypad (or Lotus) starts one. Only what reads a cell or
  // calls a function: "-5" is a number, "- item" and "+84 912 345 678" are text.
  if (t.length > 1 && (t[0] === '+' || t[0] === '-' || t[0] === '@')) {
    const f = t[0] === '@' ? t.slice(1) : t
    if (readsOrCalls(f)) return { e: [T_STR, '=' + f, style], f }
  }
  if (ERROR_INPUT.test(t)) return { e: [T_ERR, t.toUpperCase(), style] }
  // a number in the separators of the locale it is typed in (a number too large to be one, 1e999, stays the text
  // typed: the file has no way to say Infinity)
  const n = readTyped(t, ctx.locale)
  // more digits than a number holds (a card number, an id): kept as typed, where a number would end in zeros
  if (n?.kind === 'plain' && /^[-+]?\d{16,}$/.test(n.canon)) return { e: [T_STR, input, style] }
  // in a cell that shows percentages, 50 is 50% (as Excel reads it); a number under 1 is the fraction itself
  if (n?.kind === 'plain') return { e: [T_NUM, Math.abs(n.value) >= 1 && noQuotes(ctx.fmt).includes('%') ? n.value / 100 : n.value, style] }
  if (n?.kind === 'percent') return { e: [T_NUM, n.value / 100, style], want: general ? (n.decimals ? `0.${'0'.repeat(Math.min(n.decimals, 10))}%` : '0%') : undefined }
  if (/^(true|false)$/i.test(t)) return { e: [T_BOOL, /^true$/i.test(t) ? 1 : 0, style] }
  if (n) return { e: [T_NUM, n.value, style], want: general ? amountFormat(n) : undefined }
  if (general || isDateFormat(ctx.fmt)) {
    const date = dateInput(t, ctx.date1904)
    if (date) return { e: [T_NUM, date.serial, style], want: general ? date.fmt : undefined }
  }
  return { e: [T_STR, input, style] }
}

// ---------------------------------------------------------------- styles

export type { XfSpec }

/** a format patch that may carry its format as content (`style`) besides a style index (`xf`, what an older version sends) */
export type FmtPatchX = FmtPatch & { style?: XfSpec }

class StyleEditor {
  nodes: RChild[]
  root: RNode
  P: string
  private cache = new Map<string, number>()
  /**
   * per section: serialized entry → first index. Derived entries reuse identical ones, so derivation
   * depends only on the table's content — a saved and reopened workbook derives the same indexes
   * as the live one (collaboration snapshots rely on it).
   */
  private found = new Map<string, Map<string, number>>()
  changed = false

  constructor(xml: string) {
    this.nodes = parseRaw(xml)
    this.root = rootEl(this.nodes)!
    this.P = prefixOf(this.root.q)
  }

  private section(name: string): RNode {
    let n = kidOf(this.root, name)
    if (!n) {
      n = el(this.P + name, { count: '0' })
      setOrdered(this.root, n, name, SS_ORDER)
    }
    return n
  }

  private append(sectionName: string, node: RNode): number {
    const sec = this.section(sectionName)
    sec.c.push(node)
    sec.self = false
    const n = kidsOf(sec).length
    setAttr(sec, 'count', String(n))
    this.changed = true
    return n - 1
  }

  private lookup(sectionName: string): Map<string, number> {
    let m = this.found.get(sectionName)
    if (!m) {
      const idx = new Map<string, number>()
      kidsOf(kidOf(this.root, sectionName)).forEach((k, i) => {
        const s = serialize([k])
        if (!idx.has(s)) idx.set(s, i)
      })
      this.found.set(sectionName, (m = idx))
    }
    return m
  }

  /** index of an entry equal to `node`, appended when there is none */
  private intern(sectionName: string, node: RNode): number {
    const s = serialize([node])
    const m = this.lookup(sectionName)
    const hit = m.get(s)
    if (hit !== undefined) return hit
    const i = this.append(sectionName, node)
    m.set(s, i)
    return i
  }

  /** `own`: the table's own entry of that code first, when it has one (a format as content is the entry it was taken from) */
  private numFmtId(code: string, own = false): number {
    if (own) for (const f of kidsOf(kidOf(this.root, 'numFmts'), 'numFmt')) if (getAttr(f, 'formatCode') === code) return Number(getAttr(f, 'numFmtId'))
    // By its number, a format that is the same in every Excel only. The currency and accounting ones (5–8, 41–44)
    // are of the reader's own currency, and 23–36, 50–58 of an East Asian Excel alone: written by number, "$" would
    // show as "€" elsewhere, a Chinese date as m/d/yyyy.
    for (const [key, c] of Object.entries(BUILTIN_FORMATS)) {
      const id = Number(key)
      if (c === code && (id <= 4 || (id >= 9 && id <= 22) || (id >= 37 && id <= 40) || (id >= 45 && id <= 49))) return id
    }
    const sec = kidOf(this.root, 'numFmts')
    let max = 163
    for (const f of kidsOf(sec, 'numFmt')) {
      const id = Number(getAttr(f, 'numFmtId'))
      if (getAttr(f, 'formatCode') === code) return id
      max = Math.max(max, id)
    }
    this.append('numFmts', el(this.P + 'numFmt', { numFmtId: String(max + 1), formatCode: code }))
    return max + 1
  }

  /** the format `xfIndex` as content (see `XfSpec`) */
  spec(xfIndex: number): XfSpec {
    const xfs = kidsOf(this.section('cellXfs'), 'xf')
    const x = clone(xfs[xfIndex] ?? xfs[0] ?? el(this.P + 'xf', { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0' }))
    const of = (section: string, attr: string): string | undefined => {
      const k = kidsOf(kidOf(this.root, section))[Number(getAttr(x, attr) ?? 0) || 0]
      return k ? serialize([k]) : undefined
    }
    const out: XfSpec = { xf: '', font: of('fonts', 'fontId'), fill: of('fills', 'fillId'), border: of('borders', 'borderId') }
    const id = Number(getAttr(x, 'numFmtId') ?? 0) || 0
    if (id >= 164) {
      const f = kidsOf(kidOf(this.root, 'numFmts'), 'numFmt').find((n) => Number(getAttr(n, 'numFmtId')) === id)
      const code = f && getAttr(f, 'formatCode')
      if (code !== undefined && code !== null) out.numFmt = code
    }
    // the indexes are this table's: each is set to 0 where it is (not taken away), so that `adopt` puts the receiving
    // table's in the same place and an entry of the same content, attribute for attribute, is found as the same
    for (const a of ['fontId', 'fillId', 'borderId']) if (getAttr(x, a) !== undefined) setAttr(x, a, '0')
    if (out.numFmt !== undefined) setAttr(x, 'numFmtId', '0')
    out.xf = serialize([x])
    for (const k of ['font', 'fill', 'border'] as const) if (out[k] === undefined) delete out[k]
    return out
  }

  /** the index of the format `spec` says, in this workbook's table (appended when it has none like it) */
  adopt(spec: XfSpec): number {
    const x = parseRaw(spec.xf)[0] as RNode
    // (where the entry it was taken from had no such index, none is added: the same entry is the same text)
    const put = (section: string, attr: string, text: string | undefined) => {
      if (text !== undefined) setAttr(x, attr, String(this.intern(section, parseRaw(text)[0] as RNode)))
      else if (getAttr(x, attr) !== undefined) setAttr(x, attr, '0')
    }
    put('fonts', 'fontId', spec.font)
    put('fills', 'fillId', spec.fill)
    put('borders', 'borderId', spec.border)
    if (spec.numFmt !== undefined) setAttr(x, 'numFmtId', String(this.numFmtId(spec.numFmt, true)))
    return this.intern('cellXfs', x)
  }

  derive(xfIndex: number, patch: FmtPatch): number {
    const key = xfIndex + JSON.stringify(patch)
    const hit = this.cache.get(key)
    if (hit !== undefined) return hit
    const P = this.P
    const xfs = kidsOf(this.section('cellXfs'), 'xf')
    const xf = clone(xfs[xfIndex] ?? xfs[0] ?? el(P + 'xf', { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0' }))
    const fontKeys = ['b', 'i', 'u', 'strike', 'color', 'sz', 'font'] as const
    if (fontKeys.some((k) => k in patch)) {
      const fonts = kidsOf(this.section('fonts'), 'font')
      const font = clone(fonts[Number(getAttr(xf, 'fontId') ?? 0)] ?? fonts[0] ?? el(P + 'font'))
      const put = (l: string, n: RNode | undefined) => setOrdered(font, n, l, FONT_ORDER)
      if (patch.b !== undefined) put('b', patch.b ? el(P + 'b') : undefined)
      if (patch.i !== undefined) put('i', patch.i ? el(P + 'i') : undefined)
      if (patch.strike !== undefined) put('strike', patch.strike ? el(P + 'strike') : undefined)
      if (patch.u !== undefined) put('u', patch.u ? el(P + 'u') : undefined)
      if (patch.sz !== undefined) put('sz', el(P + 'sz', { val: String(patch.sz) }))
      const color = officeHex(patch.color)
      if ('color' in patch) put('color', color ? el(P + 'color', { rgb: 'FF' + color }) : undefined)
      if (patch.font) {
        put('name', el(P + 'name', { val: patch.font }))
        put('scheme', undefined)
      }
      setAttr(xf, 'fontId', String(this.intern('fonts', font)))
      setAttr(xf, 'applyFont', '1')
    }
    // a fill that is not a color (it would be written into the XML as it is) leaves the cell's fill alone
    const fillHex = officeHex(patch.fill)
    if ('fill' in patch && (!patch.fill || fillHex)) {
      if (!patch.fill) setAttr(xf, 'fillId', '0')
      else {
        const fill = parseRaw(
          `<${P}fill><${P}patternFill patternType="solid"><${P}fgColor rgb="FF${fillHex}"/><${P}bgColor indexed="64"/></${P}patternFill></${P}fill>`,
        )[0] as RNode
        setAttr(xf, 'fillId', String(this.intern('fills', fill)))
      }
      setAttr(xf, 'applyFill', '1')
    }
    if (patch.border) {
      const sides = (patch as FmtPatch & { sides?: Record<string, boolean> }).sides ?? {}
      const borders = kidsOf(this.section('borders'), 'border')
      const b = clone(borders[Number(getAttr(xf, 'borderId') ?? 0)] ?? borders[0] ?? el(P + 'border'))
      const color = officeHex(patch.borderColor) ?? '000000'
      const order = ['left', 'start', 'right', 'end', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal']
      for (const side of ['left', 'right', 'top', 'bottom']) {
        if (!(side in sides)) continue
        const node = sides[side] ? el(P + side, { style: patch.borderStyle ?? 'thin' }, [el(P + 'color', { rgb: 'FF' + color })]) : el(P + side)
        setOrdered(b, node, side, order)
      }
      if (!kidOf(b, 'diagonal')) setOrdered(b, el(P + 'diagonal'), 'diagonal', order)
      setAttr(xf, 'borderId', String(this.intern('borders', b)))
      setAttr(xf, 'applyBorder', '1')
    }
    if ('align' in patch || 'wrap' in patch || 'valign' in patch || 'rotate' in patch) {
      const al = clone(kidOf(xf, 'alignment') ?? el(P + 'alignment'))
      if ('align' in patch) setAttr(al, 'horizontal', patch.align ?? undefined)
      if ('valign' in patch) setAttr(al, 'vertical', patch.valign && patch.valign !== 'bottom' ? patch.valign : undefined)
      if ('wrap' in patch) setAttr(al, 'wrapText', patch.wrap ? '1' : undefined)
      if ('rotate' in patch) {
        const v = patch.rotate
        // OOXML: 1-90 counter-clockwise, 91-180 clockwise (90 + deg), 255 vertical
        setAttr(al, 'textRotation', !v ? undefined : v === 255 ? '255' : v > 0 ? String(Math.min(90, v)) : String(90 + Math.min(90, -v)))
      }
      setOrdered(xf, al.a.trim() ? al : undefined, 'alignment', ['alignment', 'protection', 'extLst'])
      setAttr(xf, 'applyAlignment', '1')
    }
    if (patch.numFmt !== undefined) {
      setAttr(xf, 'numFmtId', String(this.numFmtId(patch.numFmt)))
      setAttr(xf, 'applyNumberFormat', '1')
    }
    const idx = this.intern('cellXfs', xf)
    this.cache.set(key, idx)
    return idx
  }

  xml() {
    return serialize(this.nodes)
  }

  /**
   * Collaboration: sizes of the growing sections (to drop what a rolled-back operation derived), and how an empty one
   * stood: `ABSENT` (the operation made it), `EMPTY` (`<numFmts count="0"/>`); taken back to that, not to an empty
   * section of another shape (a replica that rolled back writes the styles one that never had the operation writes).
   */
  mark(): Record<string, number> {
    const out: Record<string, number> = {}
    for (const name of ['numFmts', 'fonts', 'fills', 'borders', 'cellXfs']) {
      const sec = kidOf(this.root, name)
      const n = kidsOf(sec).length
      out[name] = !sec ? ABSENT : !n && sec.self ? EMPTY : n
    }
    return out
  }

  truncate(m: Record<string, number>) {
    for (const [name, was] of Object.entries(m)) {
      const sec = kidOf(this.root, name)
      const len = Math.max(0, was)
      const kids = kidsOf(sec)
      if (!sec || kids.length < len || (kids.length === len && was >= 0)) continue
      const drop = new Set<RChild>(kids.slice(len))
      sec.c = sec.c.filter((c) => !drop.has(c))
      setAttr(sec, 'count', String(len))
      if (was === ABSENT) this.root.c = this.root.c.filter((c) => c !== sec)
      else if (was === EMPTY) sec.self = true
      const idx = this.found.get(name)
      if (idx) for (const [k, v] of idx) if (v >= len) idx.delete(k)
    }
    // a dropped index is given to another style later: forget what was derived from it too, not only what derived to it
    const xfs = Math.max(0, m.cellXfs)
    for (const [k, v] of this.cache) if (v >= xfs || parseInt(k) >= xfs) this.cache.delete(k)
  }
}

// ---------------------------------------------------------------- editor

export class XlsxEditor {
  private undoStack: Change[] = []
  private redoStack: Change[] = []

  /** the steps undo and redo can take back now */
  get history(): { undo: number; redo: number } {
    return { undo: this.undoStack.length, redo: this.redoStack.length }
  }
  private styleEd?: StyleEditor
  private stylesPath?: string
  /** while collaborating: what is told of the save marks set (see `MarkTracker`) */
  log?: MarkTracker
  private tracker?: MarkTracker
  /** the save marks of the workbook that are flags: `formulaTouched`, `bookChanged`, `recalcDue` */
  private bookMarks = new MarkFlags(this)
  /** a formula was typed, taken away or moved: the calculation chain goes (Excel makes it again) */
  private get formulaTouched() {
    return this.bookMarks.has(1)
  }
  private set formulaTouched(v: boolean) {
    this.bookMarks.set(1, v)
  }
  /** parts of the workbook besides its sheets changed (names, tables, charts that follow cells…) */
  private get bookChanged() {
    return this.bookMarks.has(2)
  }
  private set bookChanged(v: boolean) {
    this.bookMarks.set(2, v)
  }
  /**
   * A sheet that was to be written again is gone: the workbook still says to calculate it when opened
   * (`fullCalcOnLoad`), as the file saved while the sheet was there says, which a copy that joined a room since opened.
   */
  private get recalcDue() {
    return this.bookMarks.has(4)
  }
  private set recalcDue(v: boolean) {
    this.bookMarks.set(4, v)
  }

  constructor(private wb: XlsxWorkbook) {}

  get dirty() {
    return [...this.wb.sheetsData.values()].some(needsWrite) || !!this.styleEd?.changed || this.bookChanged || this.wb.comments.dirty
  }

  /**
   * Comments of sheet `path` after `n` rows / columns were inserted (n > 0) or deleted (n < 0) at `at`: they move with
   * their cell, and go with it. Returns what changed (for undo).
   */
  private shiftComments(path: string, axis: 'row' | 'col', at: number, n: number): Change['cm'] {
    const store = this.wb.comments
    const before: [string, DocComment | null][] = []
    const after: [string, DocComment | null][] = []
    const set = (id: string, c: DocComment | null) => {
      before.push([id, store.get(id) ?? null])
      after.push([id, c])
      store.set(id, c)
    }
    for (const t of store.threads()) {
      const a = t.root.at
      if (!a || !('sheet' in a) || a.sheet !== path) continue
      const x = axis === 'row' ? a.r : a.c
      const y = n >= 0 ? (x >= at ? x + n : x) : x < at ? x : x < at - n ? null : x + n
      if (y === x) continue
      if (y === null) {
        for (const r of t.replies) set(r.id, null)
        set(t.root.id, null)
      } else set(t.root.id, { ...t.root, at: axis === 'row' ? { ...a, r: y } : { ...a, c: y } })
    }
    return before.length ? { before, after } : undefined
  }

  /** a protected sheet refuses what `flag` of <sheetProtection> forbids (every flag used here is on unless the file says "0") */
  private denySheet(d: SheetData, flag: string, what: string) {
    const v = d.protection?.[flag]
    if (d.protection && v !== '0' && v !== 'false') throw new Error(`This sheet is protected: ${what} is not allowed. Unprotect the sheet (in Excel) to change it.`)
  }

  /** style of the cell at (r, c) as the format of a cell with no content: its row's if it has one of its own, else its column's */
  private lockStyleAt(d: SheetData, r: number, c: number): number {
    const e = getEntry(d, r, c)
    if (e) return e[2]
    return this.defaultStyle(d, r, d.colInfo.find((ci) => ci.min <= c && c <= ci.max)?.x?.style)
  }

  private defaultStyle(d: SheetData, r: number, colStyle: string | undefined): number {
    const x = d.rowAttrs.get(r)?.x
    if (x && (x.customFormat === '1' || x.customFormat === 'true')) return Number(x.s ?? 0) || 0
    return Number(colStyle ?? 0) || 0
  }

  /** a protected sheet refuses to change a locked cell of `range` (no cell in it is locked: the cell formats say so) */
  private denyLocked(d: SheetData, range: Range | undefined, what = 'changing it') {
    if (!d.protection || !range) return
    const xfs = this.wb.styles.xfs
    const locked = (st: number) => xfs[st]?.locked ?? true
    const fail = () => {
      throw new Error(`This sheet is protected and the cells ${what} include locked ones. Unprotect the sheet (in Excel) to change them.`)
    }
    if (range.r0 === range.r1 && range.c0 === range.c1) {
      if (locked(this.lockStyleAt(d, range.r0, range.c0))) fail()
      return
    }
    // columns in stretches of one format, each checked on the cells it has and on the ones it has not
    const segs: [number, number, string | undefined][] = []
    let at = range.c0
    for (const ci of [...d.colInfo].sort((x, y) => x.min - y.min)) {
      const lo = Math.max(ci.min, at)
      const hi = Math.min(ci.max, range.c1)
      if (hi < lo) continue
      if (lo > at) segs.push([at, lo - 1, undefined])
      segs.push([lo, hi, ci.x?.style])
      at = hi + 1
    }
    if (at <= range.c1) segs.push([at, range.c1, undefined])
    const last = Math.min(range.r1, d.rows.length - 1)
    const plain = (r: number) => segs.some(([a, b, st]) => locked(this.defaultStyle(d, r, st)) && b >= a)
    for (let r = range.r0; r <= last; r++) {
      const row = d.rows[r]
      const n = segs.map(() => 0)
      if (row)
        for (let k = 0; k < row.length; k += 4) {
          const c = row[k] as number
          if (c < range.c0 || c > range.c1) continue
          if (locked(row[k + 3] as number)) fail()
          const i = segs.findIndex(([a, b]) => a <= c && c <= b)
          if (i >= 0) n[i]++
        }
      for (const [i, [a, b, st]] of segs.entries()) if (n[i] < b - a + 1 && locked(this.defaultStyle(d, r, st))) fail()
    }
    // the rows past the last one the sheet holds: their cells are empty (those with a format of their own apart)
    if (range.r1 > last) {
      const from = Math.max(range.r0, last + 1)
      let formatted = 0
      for (const r of d.rowAttrs.keys()) {
        if (r < from || r > range.r1) continue
        formatted++
        if (plain(r)) fail()
      }
      if (range.r1 - from + 1 > formatted && segs.some(([a, b, st]) => b >= a && locked(this.defaultStyle(d, -1, st)))) fail()
    }
  }

  /** what a protected sheet allows, for each operation on it */
  private guardOp(d: SheetData, op: SheetOp) {
    if (op.op === 'paste' && op.moved) {
      // cells cut leave their place: the sheet they come from (it may be another one) has its say
      const from = this.wb.sheetsData.get(this.wb.sheets.findIndex((x) => x.path === op.from.sheet))
      const w = op.cells.reduce((m, row) => Math.max(m, row.length), 0)
      if (from?.protection && op.cells.length && w) this.denyLocked(from, { r0: op.from.r0, c0: op.from.c0, r1: op.from.r0 + op.cells.length - 1, c1: op.from.c0 + w - 1 }, 'cut')
    }
    if (!d.protection) return
    switch (op.op) {
      case 'insertRows':
        return this.denySheet(d, 'insertRows', 'inserting rows')
      case 'insertCols':
        return this.denySheet(d, 'insertColumns', 'inserting columns')
      case 'deleteRows':
        this.denySheet(d, 'deleteRows', 'deleting rows')
        return this.denyLocked(d, { r0: op.at, r1: op.at + op.n - 1, c0: 0, c1: MAX_COL - 1 }, 'of the rows')
      case 'deleteCols':
        this.denySheet(d, 'deleteColumns', 'deleting columns')
        return this.denyLocked(d, { r0: 0, r1: MAX_ROWS - 1, c0: op.at, c1: op.at + op.n - 1 }, 'of the columns')
      case 'merge':
      case 'unmerge':
        this.denySheet(d, 'formatCells', op.op === 'merge' ? 'merging cells' : 'unmerging cells')
        return op.op === 'merge' ? this.denyLocked(d, op.range) : undefined
      case 'hideCols':
      case 'colWidth':
        return this.denySheet(d, 'formatColumns', 'changing columns')
      case 'hideRows':
      case 'rowHeight':
        return this.denySheet(d, 'formatRows', 'changing rows')
      case 'clear':
        return this.denyLocked(d, op.range)
      case 'fill':
        return this.denyLocked(d, fillWritten(fillRange(op.range), op.dir, op.mode, op.src))
      case 'paste': {
        const w = op.cells.reduce((m, row) => Math.max(m, row.length), 0)
        if (!op.cells.length || !w) return
        return this.denyLocked(d, { r0: op.range.r0, c0: op.range.c0, r1: Math.min(MAX_ROWS - 1, op.range.r0 + op.cells.length - 1), c1: Math.min(MAX_COL - 1, op.range.c0 + w - 1) })
      }
      case 'sort':
        this.denySheet(d, 'sort', 'sorting')
        return this.denyLocked(d, op.range)
      // (a protected sheet has no flag that allows it: Excel takes Data Validation away on one)
      case 'validate':
        return this.denySheet(d, 'dataValidation', 'changing the data validation')
      case 'filterBy':
        return this.denySheet(d, 'autoFilter', 'filtering')
      case 'filter':
        // (as in Excel: what a protected sheet may allow is the use of the filter it has, not putting one on or taking it off)
        throw new Error('This sheet is protected: turning its filter on or off is not allowed. Unprotect the sheet (in Excel) to change it.')
    }
  }

  private sheet(i: number): SheetData {
    const d = this.wb.sheetsData.get(i)
    if (!d || !d.done) throw new Error('Sheet is still loading')
    return d
  }

  private lastRecalc: number[] = []
  /** the sheet reached further after the last change than before (a formula filled cells past its last row / column): how far */
  private lastGrown: { rows: number; cols: number } | undefined

  /**
   * Before anything is edited: every sheet is in memory (a formula may read any, and a sheet never shown may hold
   * formulas reading the cell edited: its values are saved too), the values a file left out are computed, and the
   * cells of the shared formulas have their text (an edit records the formula a cell had).
   */
  private async ready(): Promise<void> {
    const wb = this.wb
    if (!wb.sheets.every((s) => wb.sheetsData.get(s.index)?.done)) {
      await Promise.all(wb.sheets.map((s) => wb.loadSheet(s.index, () => {})))
      // the dependencies known so far are those of the sheets read then
      wb.calc.invalidate()
    }
    await wb.settled()
    for (const d of wb.sheetsData.values()) expandShared(d)
  }

  private apply(d: SheetData, cells: CellChange[], which: 'prev' | 'next') {
    const sheet = [...this.wb.sheetsData].find(([, x]) => x === d)?.[0] ?? 0
    const formulaKeys: { sheet: number; key: number }[] = []
    const reach = [d.maxRow, d.maxCol]
    // A value a dynamic array formula spilled into a cell is not the cell's own: what is typed over it replaces
    // nothing, and undoing leaves the cell empty for the formula to fill again.
    if (which === 'next' && d.dynamic.size) {
      for (const ch of cells) if (ch.prev && !ch.prevF && ch.prev[0] !== T_EMPTY && this.wb.calc.spilledAt(sheet, ch.key)) ch.prev = ch.prev[2] ? [T_EMPTY, '', ch.prev[2]] : null
    }
    if (which === 'next') for (const ch of cells) if (ch.prevD === undefined && ch.prevF !== undefined) ch.prevD = d.dynamic.has(ch.key)
    this.applyRaw(d, cells, which)
    for (const ch of cells) {
      const f0 = which === 'prev' ? ch.nextF : ch.prevF
      const f1 = which === 'prev' ? ch.prevF : ch.nextF
      if (f0 !== f1) {
        this.wb.calc.formulaChanged(sheet, ch.key, which === 'prev' ? ch.prevD : ch.nextD)
        if (which === 'next' && ch.nextD === undefined && f1 !== undefined) ch.nextD = d.dynamic.has(ch.key)
      }
      if (f1) formulaKeys.push({ sheet, key: ch.key })
    }
    // only value changes matter for dependents (formatting doesn't)
    const changed = cells.filter((c) => {
      if (which === 'prev' ? c.prevF : c.nextF) return false
      const a = c.prev
      const b = c.next
      return !a || !b || a[0] !== b[0] || a[1] !== b[1] || c.prevF !== c.nextF
    })
    this.lastRecalc = changed.length || formulaKeys.length ? [...this.wb.calc.recalc(changed.map((c) => ({ sheet, key: c.key })), formulaKeys)] : []
    this.lastGrown = d.maxRow > reach[0] || d.maxCol > reach[1] ? { rows: d.maxRow + 1, cols: d.maxCol + 1 } : undefined
  }

  private applyRaw(d: SheetData, cells: CellChange[], which: 'prev' | 'next') {
    for (const ch of cells) {
      const r = Math.floor(ch.key / MAX_COL)
      const c = ch.key % MAX_COL
      setEntry(d, r, c, which === 'prev' ? ch.prev : ch.next)
      const f = which === 'prev' ? ch.prevF : ch.nextF
      if (f) d.formulas.set(ch.key, f)
      else d.formulas.delete(ch.key)
      d.edited.add(ch.key)
      if (ch.prevF || ch.nextF) this.formulaTouched = true
    }
  }

  /** a new step of Undo: what could be redone goes, and the oldest step past the last 200 */
  private newStep(ch: Change) {
    this.undoStack.push(ch)
    if (this.undoStack.length > 200) this.undoStack.shift()
    this.redoStack = []
  }

  private record(sheet: number, cells: CellChange[], range: Range, lay?: Change['lay']): XlsxEditResult {
    this.newStep({ sheet, cells, range, lay })
    return { sheet, range, recalc: this.lastRecalc, layout: lay ? this.layout(sheet) : undefined, ...(this.lastGrown ? { grown: this.lastGrown } : {}) }
  }

  /** after rows/columns moved: rebuild the dependency graph and recompute every formula */
  private recalcAll(): number[] {
    this.wb.calc.invalidate()
    const all: { sheet: number; key: number }[] = []
    for (const [sheet, d] of this.wb.sheetsData) for (const key of d.formulas.keys()) all.push({ sheet, key })
    return [...this.wb.calc.recalc([], all)]
  }

  /**
   * The values of the list cell (r, c) takes, for its dropdown (none: it has no list). What to type for a number is
   * what it shows where that reads as the number (a date, a percentage: the cell then shows it so too).
   */
  async listValues(sheet: number, r: number, c: number): Promise<ListValues> {
    // (the cells that hold the values may be computed, and found by formulas reading any sheet)
    await this.ready()
    const l = await this.wb.listItems(sheet, r, c, LIST_VALUES_MAX)
    if (!l) return { values: [], inputs: [] }
    const st = this.lockStyleAt(this.sheet(sheet), r, c)
    const ctx = { fmt: this.wb.styles.xfs[st]?.numFmt ?? '', date1904: this.wb.date1904 }
    const input = (it: ListItem) => {
      if (it.num === undefined) return it.input
      const iso = it.date && it.num > 0 && it.num < 2958466 ? new Date((it.num - 25569 + (ctx.date1904 ? 1462 : 0)) * 86400000).toISOString().slice(0, 10) : ''
      return [it.text, iso, it.input].find((t) => {
        const { e, f } = parseInput(t, st, ctx)
        return f === undefined && e?.[0] === T_NUM && e[1] === it.num
      }) ?? it.input
    }
    return { values: l.items.map((i) => i.text), inputs: l.items.map(input), ...(l.capped ? { capped: true } : {}) }
  }

  /**
   * What the lists of a sheet refuse of `inputs` (null: nothing): the first input that is not a value of the list its
   * cell takes, when that list says to stop the others (its error alert is on, of the kind that stops), with the
   * message the file has for it. Read as `setCells` reads them. An empty input and a formula are let through (what a
   * formula gives is not checked); so is every input where the list cannot be read, or is longer than is compared.
   * The validations of the other kinds refuse nothing. `setCells` does not ask: what a person types is asked about
   * before (`SetOptions.validate`); a paste, a fill, a replace and what collaborators send are not checked.
   */
  async refused(sheet: number, inputs: CellInput[], opts: SetOptions = {}): Promise<Refused | null> {
    // (most sheets have no such list: nothing to wait for)
    const read = this.wb.sheetsData.get(sheet)
    if (read?.done && !read.validations.some(stops)) return null
    await this.ready()
    const d = this.sheet(sheet)
    const xfs = this.wb.styles.xfs
    // (cells that take the same list read it once: a value typed over a selection checks each of its cells)
    const lists = new Map<string, ListRead>()
    for (const { r, c, input } of inputs) {
      const v = validationAt(d.validations, r, c)
      if (!v || !stops(v) || input === '') continue
      // (every value of the cells, also two that show alike: either may be typed)
      const l = await this.wb.listItems(sheet, r, c, LIST_CHECK_MAX, 'value', lists)
      if (!l || l.capped || (!l.typed && !l.items.length)) continue
      const st = getEntry(d, r, c)?.[2] ?? this.lockStyleAt(d, r, c)
      const { e, f } = parseInput(input, st, { fmt: xfs[st]?.numFmt ?? '', date1904: this.wb.date1904, locale: opts.locale })
      if (f !== undefined || !e) continue
      // values typed in the rule are told apart by case, those held by cells are not (as Excel compares them)
      const same = (a: string, b: string) => (l.typed ? a === b : a.toLowerCase() === b.toLowerCase())
      const text = input.trim()
      const num = (s: string) => (s.trim() !== '' && Number.isFinite(Number(s)) ? Number(s) : undefined)
      const ok = l.items.some((it) => same(it.text, text) || same(it.input, text) || (e[0] === T_NUM && (it.num ?? num(it.input)) === e[1]) || (e[0] === T_BOOL && it.input.toUpperCase() === (e[1] ? 'TRUE' : 'FALSE')))
      if (!ok) return { r, c, ...(v.a.errorTitle ? { title: v.a.errorTitle } : {}), message: v.a.error || LIST_REFUSED }
    }
    return null
  }

  /** `opts.locale`: the BCP 47 tag the numbers among `inputs` were typed in (undefined: a decimal point; formulas are never read in it) */
  async setCells(sheet: number, inputs: CellInput[], opts: SetOptions = {}): Promise<XlsxEditResult> {
    await this.ready()
    const d = this.sheet(sheet)
    if (d.protection) for (const { r, c } of inputs) this.denyLocked(d, { r0: r, c0: c, r1: r, c1: c })
    await this.prepare(sheet, d, inputs)
    const changes: CellChange[] = []
    const range = { r0: Infinity, c0: Infinity, r1: -1, c1: -1 }
    // text with line breaks: the cell wraps and its row grows to show every line (as Excel does)
    const xfs = this.wb.styles.xfs
    let ed: StyleEditor | undefined
    let rowsBefore: LayoutState['rowAttrs']
    for (const { r, c, input, fmt } of inputs) {
      const key = r * MAX_COL + c
      const prev = getEntry(d, r, c)
      // (a cell typed into an empty place takes the format of its row, else of its column)
      const st = prev?.[2] ?? this.lockStyleAt(d, r, c)
      const { e, f, want: typed } = parseInput(input, st, { fmt: xfs[st]?.numFmt ?? '', date1904: this.wb.date1904, locale: opts?.locale })
      // a formula typed into a cell without a format shows as what it computes: a date, or as the cell it is (as resolved
      // where it was typed, when the input says)
      const want = typed ?? (e && f && !/[^\s]/.test((xfs[st]?.numFmt ?? '').replace(/^general$/i, '')) ? (fmt !== undefined ? fmt || undefined : this.formulaFormat(sheet, f)) : undefined)
      if (e && want) e[2] = (ed ??= await this.styles()).derive(st, { numFmt: want })
      if (e && e[0] === T_STR && !f && input.includes('\n')) {
        if (!xfs[st]?.wrap) e[2] = (ed ??= await this.styles()).derive(st, { wrap: true })
        const a = d.rowAttrs.get(r)
        const now = a?.ht !== undefined ? Math.round((a.ht * 4) / 3) : (d.autoRowH.get(r) ?? d.defaultRowH)
        const need = input.split('\n').length * Math.max(d.defaultRowH, Math.round((xfs[st]?.fontPt ?? 11) * 1.6 + 2))
        if (need > now && !a?.hidden && !d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1)) {
          rowsBefore ??= layoutState(d).rowAttrs
          setRowHeight(d, r, r, need)
        }
      }
      changes.push({ key, prev, prevF: d.formulas.get(key), next: e, nextF: f })
      range.r0 = Math.min(range.r0, r)
      range.c0 = Math.min(range.c0, c)
      range.r1 = Math.max(range.r1, r)
      range.c1 = Math.max(range.c1, c)
    }
    this.apply(d, changes, 'next')
    const styles = ed ? this.restyled(ed, xfs.length) : undefined
    const res = this.record(sheet, changes, range, rowsBefore && layoutDelta({ rowAttrs: rowsBefore }, { rowAttrs: layoutState(d).rowAttrs }))
    if (styles?.length) res.styles = styles
    return res
  }

  /**
   * `inputs` with the format each formula takes from the cells it reads resolved here (`CellInput.fmt`), for others to
   * apply them as they come out here.
   */
  async resolveInputs(sheet: number, inputs: CellInput[], opts: SetOptions = {}): Promise<CellInput[]> {
    await this.ready()
    const d = this.sheet(sheet)
    const xfs = this.wb.styles.xfs
    return inputs.map((x) => {
      if (x.fmt !== undefined || x.input.length < 2) return x
      const st = getEntry(d, x.r, x.c)?.[2] ?? this.lockStyleAt(d, x.r, x.c)
      const { e, f } = parseInput(x.input, st, { fmt: xfs[st]?.numFmt ?? '', date1904: this.wb.date1904, locale: opts.locale })
      return e && f ? { ...x, fmt: this.formulaFormat(sheet, f) ?? '' } : x
    })
  }

  /**
   * The number format a formula typed into a cell without one takes, as Excel gives it: a date for the functions
   * that give one, the format of the cell it reads for "=A1", a date for a date moved by a number ("=A1+30").
   * Undefined: none (the General format stays).
   */
  private formulaFormat(sheet: number, f: string): string | undefined {
    let ast: Ast
    try {
      ast = parseFormula(f)
    } catch {
      return undefined
    }
    const xfs = this.wb.styles.xfs
    const fmtOf = (ref: RefAddr): string => {
      const i = ref.sheet === undefined ? sheet : this.wb.sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet!.toLowerCase())
      const d = this.wb.sheetsData.get(i)
      const fmt = d ? (xfs[getEntry(d, ref.r0, ref.c0)?.[2] ?? 0]?.numFmt ?? '') : ''
      return /^general$/i.test(fmt) ? '' : fmt
    }
    const cellFmt = (n: Ast): string => (n.type === 'ref' && n.ref.kind === 'cell' ? fmtOf(n.ref) : '')
    const dateOf = (n: Ast): string => {
      const fmt = cellFmt(n)
      return fmt && isDateFormat(fmt) ? fmt : ''
    }
    while (ast.type === 'unary' && ast.op === '+') ast = ast.arg
    if (ast.type === 'ref') return cellFmt(ast) || undefined
    if (ast.type === 'call') {
      if (ast.name === 'NOW') return 'dd/mm/yyyy hh:mm'
      if (ast.name === 'TIME' || ast.name === 'TIMEVALUE') return 'hh:mm:ss'
      if (DATE_FUNCTIONS.has(ast.name)) return (ast.args[0] && dateOf(ast.args[0])) || 'dd/mm/yyyy'
      if ((ast.name === 'MIN' || ast.name === 'MAX') && ast.args.length) {
        // (the earliest / latest of some dates: the format of the first of them)
        const a = ast.args[0].type === 'range' ? ast.args[0].left : ast.args[0]
        const fmt = a.type === 'ref' && a.ref.kind === 'area' ? fmtOf(a.ref) : cellFmt(a)
        return fmt && isDateFormat(fmt) ? fmt : undefined
      }
      return undefined
    }
    // a date and some days is a date; the days between two dates are a number
    if (ast.type === 'binary' && (ast.op === '+' || ast.op === '-')) {
      const l = dateOf(ast.left)
      const r = dateOf(ast.right)
      if (l && !r) return l
      if (r && !l && ast.op === '+') return r
    }
    return undefined
  }

  /** the style table grew: stores it, re-derives its css and returns the entries added after the first `before` */
  private restyled(ed: StyleEditor, before: number): NonNullable<XlsxEditResult['styles']> {
    const xml = ed.xml()
    this.wb.pkg.setPart(this.stylesPath!, xml)
    this.wb.styles = parseSheetStyles(parseXml(xml), this.wb.theme)
    return this.wb.styles.xfs.slice(before).map((x, i) => ({ index: before + i, css: x.css, format: x.numFmt }))
  }

  /**
   * Sheets read from their file by pages: the rows an edit touches, and the rows read by the formulas it adds or
   * whose value it changes, are in memory first (throws when they cannot all be).
   */
  private async prepare(sheet: number, d: SheetData, inputs: CellInput[]): Promise<void> {
    let paged = false
    for (const x of this.wb.sheetsData.values()) if (x.pages) paged = true
    if (!paged) return
    // the rows edited, in runs (an edit far down and one at the top are two)
    const rows = [...new Set(inputs.map((i) => i.r))].sort((a, b) => a - b)
    const gap = d.pages?.size ?? 1
    for (let i = 0; i < rows.length; ) {
      let j = i
      while (j + 1 < rows.length && rows[j + 1] - rows[j] <= gap) j++
      await this.wb.ensure(d, rows[i], rows[j])
      i = j + 1
    }
    const changed = inputs.map((i) => ({ sheet, key: i.r * MAX_COL + i.c }))
    const added = inputs.filter((i) => i.input.length > 1 && i.input.startsWith('=')).map((i) => ({ sheet, key: i.r * MAX_COL + i.c, text: i.input.slice(1) }))
    for (const need of this.wb.calc.reads(changed, added)) {
      const x = this.wb.sheetsData.get(need.sheet)
      if (x?.pages) await this.wb.ensure(x, need.r0, need.r1)
    }
    // later rows may have pushed earlier ones out again
    if (d.pages) for (const r of rows) if (!d.pages.has(r)) throw new Error(`More rows at once than a sheet of ${(d.maxRow + 1).toLocaleString()} rows can hold in memory`)
  }

  private async styles(): Promise<StyleEditor> {
    if (!this.styleEd) {
      this.stylesPath = stylesPartOf(this.wb.pkg, this.wb.rels) ?? DEFAULT_STYLES_PART
      const xml = this.wb.pkg.has(this.stylesPath)
        ? await this.wb.pkg.text(this.stylesPath)
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>'
      this.styleEd = new StyleEditor(xml)
    }
    return this.styleEd
  }

  /**
   * Formats the cells of `range`. Whole columns (or the whole sheet) and whole rows take the format as their own,
   * as in Excel: the cells they have get it one by one, the rest through the column's / row's style, which a cell
   * typed there later takes. The format of every cell before and after is kept by cell (`Change.restyle`).
   */
  async format(sheet: number, range: Range, given: FmtPatchX): Promise<XlsxEditResult> {
    await this.ready()
    const d = this.sheet(sheet)
    this.denySheet(d, 'formatCells', 'formatting cells')
    const ed = await this.styles()
    const wholeCols = range.r0 === 0 && range.r1 >= MAX_ROWS - 1
    const wholeRows = !wholeCols && range.c0 === 0 && range.c1 >= MAX_COL - 1
    const R = wholeCols || wholeRows ? this.used(d, range) : range
    await this.wb.ensure(d, R.r0, R.r1)
    const before = this.wb.styles.xfs.length
    // (a format given as content is this workbook's entry for it: the index it has here, not the sender's)
    const { style, ...bare } = given
    const patch: FmtPatch = style ? { ...bare, xf: ed.adopt(style) } : bare
    const styled = (st: number, r: number, c: number): number => {
      if (patch.clear) return 0
      if (patch.xf !== undefined) return patch.xf
      if (!patch.border) return ed.derive(st, patch)
      const sides = borderSides(patch.border, range, r, c)
      return Object.keys(sides).length ? ed.derive(st, { ...patch, sides } as FmtPatch) : st
    }
    // the format of a column / row itself: no borders but those every cell gets
    const own = (st: number): number => {
      if (patch.clear) return 0
      if (patch.xf !== undefined) return patch.xf
      if (!patch.border) return ed.derive(st, patch)
      if (patch.border !== 'all' && patch.border !== 'none') return st
      const on = patch.border === 'all'
      return ed.derive(st, { ...patch, sides: { top: on, bottom: on, left: on, right: on } } as FmtPatch)
    }
    const keys: number[] = []
    const was: number[] = []
    const now: number[] = []
    const put = (r: number, c: number, st: number, exists: boolean) => {
      const s = styled(st, r, c)
      // (a place without a cell shows the format of its row / column: no cell is made to say the same)
      if (s === st) return
      keys.push(r * MAX_COL + c)
      was.push(exists ? st : -1)
      now.push(s)
    }
    const lay = wholeCols || wholeRows ? layoutState(d) : undefined
    if (!wholeCols && !wholeRows) {
      const count = (R.r1 - R.r0 + 1) * (R.c1 - R.c0 + 1)
      if (count > MAX_CELLS_AT_ONCE) throw new Error(`Too many cells to format at once (${count.toLocaleString()}): select whole columns or rows instead`)
      for (let r = R.r0; r <= R.r1; r++) {
        const row = d.rows[r]
        let k = row ? colAt(row, R.c0) : 0
        for (let c = R.c0; c <= R.c1; c++) {
          if (row && k < row.length && row[k] === c) {
            put(r, c, row[k + 3] as number, true)
            k += 4
          } else put(r, c, this.lockStyleAt(d, r, c), false)
        }
      }
    } else {
      // the cells there are
      for (let r = R.r0; r <= R.r1; r++) {
        const row = d.rows[r]
        if (!row) continue
        for (let k = colAt(row, R.c0); k < row.length && (row[k] as number) <= R.c1; k += 4) put(r, row[k] as number, row[k + 3] as number, true)
      }
      const rowStyle = (a: RowAttrs | undefined) => (a?.x && (a.x.customFormat === '1' || a.x.customFormat === 'true') ? Number(a.x.s ?? 0) || 0 : undefined)
      if (wholeCols) {
        const sheetWide = range.c0 === 0 && range.c1 >= MAX_COL - 1
        // where a row has a format of its own, that one shows in its empty cells: the whole sheet changes it too,
        // some columns get a cell there (as Excel writes them)
        let made = 0
        for (const [r, a] of d.rowAttrs) {
          const st = rowStyle(a)
          if (st === undefined) continue
          if (sheetWide) d.rowAttrs.set(r, { ...a, x: { ...a.x, s: String(own(st)), customFormat: '1' } })
          else for (let c = range.c0; c <= range.c1 && made < MAX_CELLS_MADE; c++) if (!getEntry(d, r, c)) (put(r, c, st, false), made++)
          d.dirtyRows.add(r)
        }
        setColStyle(d, range.c0, Math.min(range.c1, MAX_COL - 1), own)
      } else {
        const last = Math.min(range.r1, MAX_ROWS - 1)
        if (last - range.r0 + 1 > MAX_CELLS_MADE) throw new Error('Too many rows to format at once: select the whole sheet instead')
        // the columns with a format of their own keep it under the row's: a cell where they cross (not for a format of the whole sheet's width)
        const cols = d.colInfo.filter((ci) => ci.x?.style && ci.max - ci.min < 1024)
        let made = 0
        for (let r = range.r0; r <= last; r++) {
          const a = d.rowAttrs.get(r)
          const st = rowStyle(a)
          for (const ci of cols) for (let c = ci.min; c <= ci.max && made < MAX_CELLS_MADE; c++) if (st === undefined && !getEntry(d, r, c)) (put(r, c, Number(ci.x!.style) || 0, false), made++)
          d.rowAttrs.set(r, { ...(a ?? {}), x: { ...(a?.x ?? {}), s: String(own(st ?? 0)), customFormat: '1' } })
          d.dirtyRows.add(r)
        }
      }
    }
    if (keys.length > MAX_CELLS_AT_ONCE * 2) throw new Error(`Too many cells to format at once (${keys.length.toLocaleString()})`)
    const restyle = { keys: Float64Array.from(keys), before: Int32Array.from(was), after: Int32Array.from(now) }
    this.restyle(d, restyle, 'next')
    this.lastRecalc = []
    const res = this.record(sheet, [], range, lay && layoutDelta(lay, layoutState(d)))
    this.undoStack[this.undoStack.length - 1].restyle = restyle
    res.styles = this.restyled(ed, before)
    return res
  }

  /** gives the cells of a format change the format they had before it, or have after (a cell the change made goes with it) */
  private restyle(d: SheetData, x: NonNullable<Change['restyle']>, which: 'prev' | 'next') {
    const to = which === 'next' ? x.after : x.before
    // many cells: their rows are written whole, where a set of every cell would take more room than the cells
    const bulk = x.keys.length > 50_000
    for (let i = 0; i < x.keys.length; i++) {
      const key = x.keys[i]
      const r = Math.floor(key / MAX_COL)
      const c = key % MAX_COL
      if (d.pages && !d.pages.has(r)) throw new Error('Row not in memory')
      d.pages?.pin(r)
      let row = ownRow(d, r)
      let k = row ? colAt(row, c) : 0
      const exists = !!row && k < row.length && row[k] === c
      if (exists) {
        // An empty cell left with no format is no cell: one that was made to hold the format (`-1`), and one whose
        // value somebody cleared since (a file does not give such a cell back: a copy that read the saved file holds
        // none, and what it does next to that cell is not what a copy that kept it does).
        if (to[i] <= 0 && row![k + 1] === T_EMPTY && !d.formulas.has(key)) {
          row!.splice(k, 4)
          if (!row!.length) d.rows[r] = undefined
        } else row![k + 3] = Math.max(0, to[i])
      } else if (to[i] > 0) {
        if (!row) d.rows[r] = row = []
        k = colAt(row, c)
        row.splice(k, 0, c, T_EMPTY, '', to[i])
        if (r > d.maxRow) d.maxRow = r
        if (c > d.maxCol) d.maxCol = c
      }
      if (bulk) d.rewrite.add(r)
      else d.edited.add(key)
    }
  }

  private step(ch: Change, which: 'prev' | 'next'): XlsxEditResult {
    const d = this.sheet(ch.sheet)
    this.lastRecalc = []
    this.lastGrown = undefined
    if (ch.full) restore(d, which === 'prev' ? ch.full.before : ch.full.after)
    for (const o of ch.others ?? []) {
      const od = this.wb.sheetsData.get(o.sheet)
      if (!od) continue
      // A formula the change rewrote goes back only where the cell still holds what the change left there: one somebody
      // wrote since (a value, another formula: a change of theirs that commuted with this one, the cell not being in its
      // footprint) is theirs, as for the change's own cells.
      const [left, to] = which === 'prev' ? [o.next, o.prev] : [o.prev, o.next]
      if ((od.formulas.get(o.key) ?? '') === left) setFormula(od, o.key, to)
    }
    for (const v of ch.rules ?? []) {
      const vd = this.wb.sheetsData.get(v.sheet)
      if (!vd) continue
      const [left, to] = which === 'prev' ? [v.after, v.before] : [v.before, v.after]
      // A change of the rules of some cells puts back the rules of those cells only: a list somebody set on other cells
      // since (a change of theirs commuted with this one, see `footprint`) is not undone with it. The list as the
      // change left it (nothing set since): put back whole, as it was.
      setValidations(vd, !v.range || vd.validations === left ? to : [...withoutRange(vd.validations, v.range), ...withinRange(to, v.range)])
    }
    for (const p of ch.parts ?? []) this.wb.pkg.setPart(p.path, which === 'prev' ? p.prev : p.next)
    if (ch.book) {
      const b = which === 'prev' ? ch.book.before : ch.book.after
      this.wb.names = b.names
      this.wb.tables = b.tables
      this.wb.pivots = b.pivots
      this.wb.calc.namesChanged()
    }
    if (ch.cm) for (const [id, c] of which === 'prev' ? [...ch.cm.before].reverse() : ch.cm.after) this.wb.comments.set(id, c)
    if (ch.sort) {
      // (the record says from now on the formulas as they were moved: taking it back again moves those)
      if (which === 'next') {
        const m = this.moveRows(d, ch.range, ch.sort.order, ch.sort.before, ch.sort.after)
        ch.sort = { ...ch.sort, before: m.drop, after: m.put }
      } else {
        const m = this.moveRows(d, ch.range, inverse(ch.sort.order), ch.sort.after, ch.sort.before)
        ch.sort = { ...ch.sort, after: m.drop, before: m.put }
      }
    }
    if (ch.restyle) this.restyle(d, ch.restyle, which)
    this.apply(d, ch.cells, which)
    if (ch.lay) applyDelta(d, ch.lay, which)
    const recalc = ch.full || ch.others?.length || ch.sort ? this.recalcAll() : ch.filtered ? [...new Set([...this.lastRecalc, ...this.recalcFiltered()])] : this.lastRecalc
    return { sheet: ch.sheet, range: ch.range, layout: ch.full || ch.lay ? this.layout(ch.sheet) : undefined, recalc, ...(this.lastGrown ? { grown: this.lastGrown } : {}) }
  }

  undo(): XlsxEditResult | null {
    const ch = this.undoStack.pop()
    if (!ch) return null
    this.redoStack.push(ch)
    const res = this.step(ch, 'prev')
    // (threads put back where they were, on a cell another thread may have taken since: one thread a cell)
    if (ch.cm) this.wb.comments.join()
    return res
  }

  redo(): XlsxEditResult | null {
    const ch = this.redoStack.pop()
    if (!ch) return null
    this.undoStack.push(ch)
    const res = this.step(ch, 'next')
    if (ch.cm) this.wb.comments.join()
    return res
  }

  // ---------------------------------------------------------------- collaboration

  /** the workbook the editor works on (collaboration reads it for the digest of its state) */
  get workbook(): XlsxWorkbook {
    return this.wb
  }

  /** takes the change recorded by the last operation out of the (unused) undo history */
  takeRecord(): Change | undefined {
    const ch = this.undoStack.pop()
    this.undoStack = []
    this.redoStack = []
    return ch
  }

  /**
   * Exactly undoes a recorded change (rolling back an unconfirmed operation): with `owner` (see `markFor`), the save
   * marks it set too, but those that something not taken back needs.
   */
  revertRecord(ch: Change | undefined, owner?: MarkOwner): XlsxEditResult | null {
    let res: XlsxEditResult | null = null
    const undo = () => void (res = ch ? this.step(ch, 'prev') : null)
    if (owner && this.tracker) this.tracker.release(owner, true, undo)
    else undo()
    return res
  }

  /** sets the cells / layout touched by `ch` to its `which` state, recorded as a new change */
  restoreRecord(ch: Change, which: 'prev' | 'next'): XlsxEditResult {
    const d = this.sheet(ch.sheet)
    // Only the cells that still hold what this change left in them: one somebody changed since is theirs (undoing
    // a change of one's own does not take away what others typed after it).
    const cells: CellChange[] = []
    for (const c of ch.cells) {
      const cur = getEntry(d, Math.floor(c.key / MAX_COL), c.key % MAX_COL)
      const curF = d.formulas.get(c.key)
      const [left, leftF] = which === 'prev' ? [c.next, c.nextF] : [c.prev, c.prevF]
      // (a shared string is its text: a change said by another copy may hold the text where this one holds its number)
      const kind = (e: Entry | null) => (e?.[0] === T_SST ? T_STR : (e?.[0] ?? T_EMPTY))
      const value = (e: Entry | null) => (e?.[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : (e?.[1] ?? ''))
      const same = curF !== undefined || leftF !== undefined ? curF === leftF : kind(cur) === kind(left) && value(cur) === value(left)
      if (!same) continue
      const to = which === 'prev' ? c.prev : c.next
      // (a format given to the cell since stays)
      // (an empty cell with no format is no cell)
      const next: Entry | null = to && cur && left && cur[2] !== left[2] ? [to[0], to[1], cur[2]] : !to && cur && left && cur[2] !== left[2] ? (cur[2] ? [T_EMPTY, '', cur[2]] : null) : to
      cells.push({ key: c.key, prev: cur, prevF: curF, next, nextF: which === 'prev' ? c.prevF : c.nextF, nextD: which === 'prev' ? c.prevD : c.nextD })
    }
    // The threads the change moved go back where a cell is free for them: one that another thread took since (set on
    // the cell the change had vacated) keeps that thread, and the one that moved stays where it is (a cell holds one
    // thread: two on one would be one thread and its answer in the file, and not what the copies hold).
    const cm = ch.cm && this.placeable(which === 'prev' ? [...ch.cm.before].reverse() : ch.cm.after)
    const counter: Change = {
      sheet: ch.sheet,
      cells,
      range: ch.range,
      // (only the keys the change touched, and only those that still hold what it left there: see `restoreDelta`)
      lay: ch.lay && restoreDelta(d, ch.lay, which),
      full: ch.full ? { before: snapshot(d), after: which === 'prev' ? ch.full.before : ch.full.after } : undefined,
      // (the cells of the change as they were; what others set on other cells since is theirs, and so are the cells whose
      // rules somebody else changed since: as for a cell somebody typed over, they are left as they left them)
      rules: ch.rules?.map((v) => {
        const now = this.wb.sheetsData.get(v.sheet)?.validations ?? []
        const [left, to] = which === 'prev' ? [v.after, v.before] : [v.before, v.after]
        if (v.range && now !== left && rulesKey(now, v.range) !== rulesKey(left, v.range)) return { ...v, before: now, after: now }
        return { ...v, before: now, after: now === left || !v.range ? to : [...withoutRange(now, v.range), ...withinRange(to, v.range)] }
      }),
      // (a formula the change rewrote, where the cell still holds what it left: one somebody wrote since is theirs)
      others: ch.others
        ?.filter((o) => (this.wb.sheetsData.get(o.sheet)?.formulas.get(o.key) ?? '') === (which === 'prev' ? o.next : o.prev))
        .map((o) => ({ ...o, prev: this.wb.sheetsData.get(o.sheet)?.formulas.get(o.key) ?? '', next: which === 'prev' ? o.prev : o.next })),
      // (the cells as they are formatted now, given the format of then)
      restyle: ch.restyle && {
        keys: ch.restyle.keys,
        before: Int32Array.from(ch.restyle.keys, (key) => getEntry(d, Math.floor(key / MAX_COL), key % MAX_COL)?.[2] ?? -1),
        after: which === 'prev' ? ch.restyle.before : ch.restyle.after,
      },
      filtered: ch.filtered,
      // (the rows as they are now, put back in the order they had)
      sort: ch.sort && (which === 'prev' ? { order: inverse(ch.sort.order), before: ch.sort.after, after: ch.sort.before } : ch.sort),
      cm: cm?.length ? { before: cm.map(([id]) => [id, this.wb.comments.get(id) ?? null]), after: cm } : undefined,
    }
    const res = this.step(counter, 'next')
    this.undoStack.push(counter)
    return res
  }

  /** of the comments `list` sets, those whose cell is free once they are set: no thread that stays holds it, no other of them takes it */
  private placeable(list: [string, DocComment | null][]): [string, DocComment | null][] {
    const cellOf = (c: DocComment | null | undefined) => {
      const a = c && !c.parent ? c.at : undefined
      return a && 'sheet' in a ? `${a.sheet}\n${a.r}\n${a.c}` : undefined
    }
    const moving = new Map(list)
    for (let again = true; again; ) {
      again = false
      const held = new Set<string>()
      for (const c of this.wb.comments.list()) {
        const k = moving.has(c.id) ? undefined : cellOf(c)
        if (k) held.add(k)
      }
      for (const [id, c] of moving) {
        const k = cellOf(c)
        if (!k) continue
        // (a thread that does not move after all holds the cell it is on: the others are looked at again)
        if (held.has(k)) {
          moving.delete(id)
          again = true
        } else held.add(k)
      }
    }
    // (a reply goes back with its thread: where the thread stays out, so do its replies, as a file would have none)
    const root = (id: string) => {
      const c = moving.has(id) ? moving.get(id) : this.wb.comments.get(id)
      return !!c && !c.parent
    }
    return list.filter(([id, c]) => moving.has(id) && (!c?.parent || root(c.parent)))
  }

  /**
   * A recorded change as content: what an operation that takes it back carries to the room, for the copies that hold
   * no record of it (they joined since, from a snapshot). Undefined for a change that says more than cells, layout,
   * rules and comments (rows or columns that moved: nothing takes those back this way).
   */
  async portable(ch: Change): Promise<XRec | undefined> {
    if (ch.full || ch.parts || ch.book) return undefined
    const path = (i: number) => this.wb.sheets[i]?.path
    const sheet = path(ch.sheet)
    if (sheet === undefined) return undefined
    const ed = await this.styles()
    const styles: Record<number, XfSpec> = {}
    const st = (i: number) => {
      if (i >= 0 && !(i in styles)) styles[i] = ed.spec(i)
      return i
    }
    // (a number JSON has no word for, as a file with `1e999` in a cell gives one: said as text)
    const said = (v: unknown) => (typeof v === 'number' && !Number.isFinite(v) ? String(v) : v)
    const entry = (e: Entry | null): XEntry | null => (!e ? null : e[0] === T_SST ? [T_SST, e[1], st(e[2]), this.wb.sst[e[1] as number] ?? ''] : [e[0], said(e[1]), st(e[2])])
    const out: XRec = { sheet, range: ch.range, cells: ch.cells.map((c) => ({ ...c, prev: entry(c.prev), next: entry(c.next) })), styles }
    if (ch.lay) {
      out.lay = ch.lay
      for (const c of ch.lay.cols ?? []) for (const p of [c.before, c.after]) if (p?.x?.style !== undefined) st(Number(p.x.style))
      for (const r of ch.lay.rows ?? []) for (const a of [r.before, r.after]) if (a?.x?.s !== undefined) st(Number(a.x.s))
    }
    if (ch.rules) {
      out.rules = []
      // (a rule's place among those of the file, `n`, is a place in the file this copy opened: not said)
      const said = (list: DataValidation[]) => list.map(({ n: _n, ...v }) => v)
      for (const v of ch.rules) {
        const p = path(v.sheet)
        if (p === undefined) return undefined
        out.rules.push({ ...v, sheet: p, before: said(v.before), after: said(v.after) })
      }
    }
    if (ch.others) {
      out.others = []
      for (const o of ch.others) {
        const p = path(o.sheet)
        if (p === undefined) return undefined
        out.others.push({ ...o, sheet: p })
      }
    }
    if (ch.restyle) {
      ch.restyle.before.forEach(st)
      ch.restyle.after.forEach(st)
      out.restyle = { keys: packRuns(ch.restyle.keys), before: packRuns(ch.restyle.before), after: packRuns(ch.restyle.after) }
    }
    if (ch.sort) out.sort = ch.sort
    if (ch.cm) out.cm = ch.cm
    if (ch.filtered) out.filtered = true
    return out
  }

  /**
   * The change `x` says (see `portable`), in this workbook's terms: its formats are this table's entries for them
   * (added when it has none like them), its sheets the ones at those parts. `x` comes from the room: undefined when it
   * is not a change this workbook can take (a sheet that is gone, cells outside the sheet, something that is no
   * change at all). `styles`: the formats added to the table for it.
   */
  async adopted(x: XRec): Promise<{ ch: Change; styles?: XlsxEditResult['styles'] } | undefined> {
    if (!x || typeof x !== 'object' || !Array.isArray(x.cells) || !x.styles || typeof x.styles !== 'object') return undefined
    await this.ready()
    const index = (p: unknown) => (typeof p === 'string' ? this.wb.sheets.findIndex((s) => s.path === p) : -1)
    const sheet = index(x.sheet)
    const int = (n: unknown, max: number): n is number => Number.isInteger(n) && (n as number) >= 0 && (n as number) < max
    const R = x.range
    if (sheet < 0 || !R || ![R.r0, R.r1].every((n) => int(n, MAX_ROWS)) || ![R.c0, R.c1].every((n) => int(n, MAX_COL))) return undefined
    const CELLS = MAX_ROWS * MAX_COL
    const ed = await this.styles()
    const before = this.wb.styles.xfs.length
    const map = new Map<number, number>()
    const st = (i: unknown): number => {
      if (!Number.isInteger(i) || (i as number) < 0) return 0
      let k = map.get(i as number)
      if (k === undefined) {
        const spec = x.styles[i as number]
        k = spec && typeof spec.xf === 'string' ? ed.adopt(spec) : 0
        map.set(i as number, k)
      }
      return k
    }
    let ok = true
    const entry = (e: XEntry | null): Entry | null => {
      if (e === null || e === undefined) return null
      if (!Array.isArray(e) || !int(e[0], T_EMPTY + 1)) {
        ok = false
        return null
      }
      // a shared string by its number where this workbook's table says the same text at it, else as the text
      if (e[0] === T_SST) return int(e[1], this.wb.sst.length) && this.wb.sst[e[1]] === e[3] ? [T_SST, e[1], st(e[2])] : [T_STR, typeof e[3] === 'string' ? e[3] : '', st(e[2])]
      if (e[0] === T_NUM) {
        const n = e[1] === 'Infinity' || e[1] === '-Infinity' || e[1] === 'NaN' ? Number(e[1]) : e[1]
        if (typeof n !== 'number') ok = false
        return [T_NUM, n, st(e[2])]
      }
      if (e[0] !== T_EMPTY && typeof e[1] !== 'string' && typeof e[1] !== 'number' && typeof e[1] !== 'boolean') ok = false
      return [e[0], e[0] === T_EMPTY ? '' : e[1], st(e[2])]
    }
    const text = (v: unknown): string | undefined => (typeof v === 'string' ? v : undefined)
    const cells: CellChange[] = x.cells.map((c) => {
      if (!c || !int(c.key, CELLS)) ok = false
      return { key: c?.key, prev: entry(c?.prev), next: entry(c?.next), prevF: text(c?.prevF), nextF: text(c?.nextF), ...(c?.prevD !== undefined ? { prevD: !!c.prevD } : {}), ...(c?.nextD !== undefined ? { nextD: !!c.nextD } : {}) }
    })
    const ch: Change = { sheet, cells, range: { r0: R.r0, c0: R.c0, r1: R.r1, c1: R.c1 } }
    if (x.lay) {
      // (the formats a column or a row names are numbers of the sender's table too)
      const lay: LayoutDelta = JSON.parse(JSON.stringify(x.lay))
      for (const c of lay.cols ?? []) for (const p of [c.before, c.after]) if (p?.x?.style !== undefined) p.x.style = String(st(Number(p.x.style)))
      for (const r of lay.rows ?? []) for (const a of [r.before, r.after]) if (a?.x?.s !== undefined) a.x.s = String(st(Number(a.x.s)))
      if (lay.filter) {
        // A criterion kept as the file has it is named by its place in the file the sender opened: here it is the one
        // this workbook has on that column now (its own place in its own file), or none when it has none there (the
        // filter was taken off since: it comes back without that criterion, on every copy alike).
        const mine = this.sheet(sheet).filterCols
        const state = (f: NonNullable<LayoutDelta['filter']>['before']): typeof f | undefined => {
          if (f === null) return null
          const g = f?.range
          if (!g || ![g.r0, g.r1].every((n) => int(n, MAX_ROWS)) || ![g.c0, g.c1].every((n) => int(n, MAX_COL)) || !Array.isArray(f.cols)) return undefined
          const cols: typeof f.cols = []
          for (const e of f.cols) {
            if (!Array.isArray(e) || !int(e[0], MAX_COL) || !e[1] || typeof e[1] !== 'object') return undefined
            const crit = e[1]
            if ('kept' in crit) {
              const own = mine.get(e[0])
              if (own && 'kept' in own) cols.push([e[0], { ...own }])
            } else if (Array.isArray(crit.shown) && crit.shown.every((v) => typeof v === 'string')) cols.push([e[0], { shown: [...crit.shown] }])
            else return undefined
          }
          return { range: { r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }, cols: cols.sort((a, b) => a[0] - b[0]) }
        }
        const [was, now] = [state(lay.filter.before), state(lay.filter.after)]
        if (was === undefined || now === undefined) return undefined
        lay.filter = { before: was, after: now }
      }
      ch.lay = lay
    }
    if (x.rules) {
      ch.rules = []
      const area = (g: Range | undefined): g is Range => !!g && [g.r0, g.r1].every((n) => int(n, MAX_ROWS)) && [g.c0, g.c1].every((n) => int(n, MAX_COL))
      const what = (v: DataValidation) => JSON.stringify([Object.entries(v.a).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)), v.f1, v.f2])
      for (const v of x.rules) {
        const i = index(v?.sheet)
        if (i < 0 || !Array.isArray(v.before) || !Array.isArray(v.after) || (v.range !== undefined && !area(v.range))) return undefined
        // A rule is one of this workbook's file when it says what one of them says: it is written as that one's own
        // element (the place the sender's file had it at is nothing here).
        const mine = new Map<string, number>()
        for (const r of this.wb.sheetsData.get(i)?.validations ?? []) if (r.n !== undefined && !mine.has(what(r))) mine.set(what(r), r.n)
        const rules = (list: DataValidation[]): DataValidation[] | undefined => {
          const out: DataValidation[] = []
          for (const r of list) {
            if (!r || !Array.isArray(r.ranges) || !r.ranges.every(area) || !r.a || typeof r.a !== 'object' || !Object.values(r.a).every((a) => typeof a === 'string')) return undefined
            if ((r.f1 !== undefined && typeof r.f1 !== 'string') || (r.f2 !== undefined && typeof r.f2 !== 'string')) return undefined
            const rule: DataValidation = { ranges: r.ranges.map((g) => ({ r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 })), a: { ...r.a }, ...(r.f1 !== undefined ? { f1: r.f1 } : {}), ...(r.f2 !== undefined ? { f2: r.f2 } : {}) }
            const n = mine.get(what(rule))
            out.push(n === undefined ? rule : { ...rule, n })
          }
          return out
        }
        const [before, after] = [rules(v.before), rules(v.after)]
        if (!before || !after) return undefined
        ch.rules.push({ sheet: i, ...(v.range ? { range: v.range } : {}), before, after })
      }
    }
    if (x.others) {
      ch.others = []
      for (const o of x.others) {
        const i = index(o?.sheet)
        if (i < 0 || !int(o.key, CELLS) || typeof o.prev !== 'string' || typeof o.next !== 'string') return undefined
        ch.others.push({ sheet: i, key: o.key, prev: o.prev, next: o.next })
      }
    }
    if (x.restyle) {
      const keys = unpackRuns(x.restyle.keys, MAX_CELLS_AT_ONCE * 2)
      const was = keys && unpackRuns(x.restyle.before, keys.length)
      const now = keys && unpackRuns(x.restyle.after, keys.length)
      if (!keys || !was || !now || was.length !== keys.length || now.length !== keys.length || !keys.every((k) => int(k, CELLS))) return undefined
      // (-1: no cell)
      const of = (xs: number[]) => Int32Array.from(xs, (i) => (i < 0 ? -1 : st(i)))
      ch.restyle = { keys: Float64Array.from(keys), before: of(was), after: of(now) }
    }
    if (x.sort) {
      const n = R.r1 - R.r0 + 1
      const pairs = (v: unknown): v is [number, string][] => Array.isArray(v) && v.every((p) => Array.isArray(p) && int(p[0], CELLS) && typeof p[1] === 'string')
      if (!Array.isArray(x.sort.order) || x.sort.order.length !== n || !x.sort.order.every((i) => int(i, n)) || new Set(x.sort.order).size !== n || !pairs(x.sort.before) || !pairs(x.sort.after)) return undefined
      ch.sort = { order: [...x.sort.order], before: x.sort.before, after: x.sort.after }
    }
    if (x.cm) {
      const list = (v: unknown): [string, DocComment | null][] | undefined => {
        if (!Array.isArray(v)) return undefined
        const out: [string, DocComment | null][] = []
        for (const p of v) {
          if (!Array.isArray(p) || typeof p[0] !== 'string') return undefined
          const c = p[1] === null ? null : checkedComment(p[1])
          // (what is no comment is not a comment to take away)
          if (p[1] !== null && !c) return undefined
          out.push([p[0], c])
        }
        return out
      }
      const [was, now] = [list(x.cm.before), list(x.cm.after)]
      if (!was || !now) return undefined
      ch.cm = { before: was, after: now }
    }
    if (x.filtered) ch.filtered = true
    if (!ok) return undefined
    // (a sheet read by pages: the rows of the change are in memory before it is applied)
    const d = this.sheet(sheet)
    if (d.pages) {
      let [r0, r1] = [R.r0, R.r1]
      for (const k of [...cells.map((c) => c.key), ...(ch.restyle?.keys ?? [])]) {
        const r = Math.floor(k / MAX_COL)
        if (r < r0) r0 = r
        if (r > r1) r1 = r
      }
      await this.wb.ensure(d, r0, r1)
    }
    return { ch, ...(this.wb.styles.xfs.length !== before || [...map.values()].some((k) => k >= before) ? { styles: this.restyled(ed, before) } : {}) }
  }

  /**
   * The save marks set from now on are `owner`'s (null: nobody's, they stay): an operation of a collaboration starts
   * (see `MarkTracker`). The workbook is made ready to edit first: what that marks (values the file left out, computed
   * when the first operation comes) is the workbook's, not the operation's.
   */
  async markFor(owner: MarkOwner | null) {
    await this.ready()
    const t = (this.tracker ??= new MarkTracker())
    this.log = t
    for (const d of this.wb.sheetsData.values()) d.log = t
    t.run(owner)
  }

  /** the operation `markFor` started is done: what is marked from now on stays */
  markEnd() {
    this.tracker?.run(null)
  }

  /** `owner`'s marks are the workbook's for good: its operation is sequenced, it is never taken back */
  markKeep(owner: MarkOwner) {
    this.tracker?.release(owner, false)
  }

  /** style table sizes before an operation */
  async styleMark(): Promise<Record<string, number>> {
    return (await this.styles()).mark()
  }

  /** drops styles derived after `m` (the operations that used them were rolled back) */
  async styleTruncate(m: Record<string, number>) {
    const ed = await this.styles()
    const before = ed.xml()
    ed.truncate(m)
    const xml = ed.xml()
    if (xml === before) return
    this.wb.pkg.setPart(this.stylesPath!, xml)
    this.wb.styles = parseSheetStyles(parseXml(xml), this.wb.theme)
  }

  /** a format of this workbook as content, to send it to others (see `XfSpec`) */
  async xfSpec(xf: number): Promise<XfSpec> {
    return (await this.styles()).spec(xf)
  }

  /** style index of a cell (0 when empty) */
  styleAt(sheet: number, r: number, c: number): number {
    return this.lockStyleAt(this.sheet(sheet), r, c)
  }

  /** current layout of a sheet (after structural edits) */
  layout(sheet: number): SheetProgress {
    const d = this.sheet(sheet)
    const rowSizes = rowSizesOf(d)
    return {
      sheet, rows: d.maxRow + 1, cols: d.maxCol + 1, rowSizes, done: true, colInfo: d.colInfo, defaultColW: d.defaultColW,
      defaultRowH: d.defaultRowH, frozen: d.frozen, gridLines: d.gridLines, merges: d.merges, filter: sheetFilter(d),
    }
  }

  private indexOf(d: SheetData): number {
    for (const [i, x] of this.wb.sheetsData) if (x === d) return i
    return -1
  }

  private async allSheets(): Promise<{ name: string; d: SheetData }[]> {
    await Promise.all(this.wb.sheets.map((s) => this.wb.loadSheet(s.index, () => {})))
    return this.wb.sheets.map((s) => ({ name: s.name, d: this.wb.sheetsData.get(s.index)! }))
  }

  async sheetOp(sheet: number, op: SheetOp): Promise<XlsxEditResult> {
    await this.ready()
    const d = this.sheet(sheet)
    this.guardOp(d, op)
    const name = this.wb.sheets[sheet].name
    const all: Range = { r0: 0, c0: 0, r1: Math.max(0, d.maxRow + 50), c1: Math.max(0, d.maxCol + 10) }
    const lay = (fn: () => void, range = all): XlsxEditResult => {
      const before = layoutState(d)
      fn()
      const ch: Change = { sheet, cells: [], range, lay: layoutDelta(before, layoutState(d)) }
      this.newStep(ch)
      return { sheet, range, layout: this.layout(sheet) }
    }
    switch (op.op) {
      case 'insertRows':
      case 'deleteRows':
      case 'insertCols':
      case 'deleteCols': {
        if (d.pages) throw new Error(`Rows and columns cannot be inserted or deleted in a sheet of ${(d.maxRow + 1).toLocaleString()} rows (its rows are read from the file as they are shown)`)
        const others = await this.allSheets()
        const axis = op.op.endsWith('Rows') ? 'row' : 'col'
        if (op.op.startsWith('insert') && overflows(d, axis, op.at, op.n)) {
          throw new Error(
            axis === 'row'
              ? 'Rows cannot be inserted: the last row of the sheet holds data, which would be pushed off the sheet. Delete or move it first.'
              : 'Columns cannot be inserted: the last column of the sheet holds data, which would be pushed off the sheet. Delete or move it first.',
          )
        }
        const before = snapshot(d)
        const delta = op.op.startsWith('insert') ? op.n : -op.n
        const edits = shiftSheet(d, name, axis, op.at, delta, others)
        // what else points at the cells follows them: names, tables, pictures, charts (the sheet's own filters, links… when it is written)
        const followed = await followParts(this.wb.pkg, this.wb.mainPath, this.wb.sheets[sheet].path, name, { axis, at: op.at, delta })
        for (const h of followed.headers) setEntry(d, h.r, h.c, [T_STR, h.text, getEntry(d, h.r, h.c)?.[2] ?? 0])
        if (followed.parts.length) this.bookChanged = true
        // (the names and tables the formulas know are those of the parts as they are now)
        const book: BookState = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
        if (followed.parts.length) await this.wb.loadNames()
        const cm = this.shiftComments(this.wb.sheets[sheet].path, axis, op.at, delta)
        this.formulaTouched = true
        const recalc = this.recalcAll()
        const ch: Change = { sheet, cells: [], range: all, full: { before, after: snapshot(d) }, cm }
        // the lists of the other sheets that name cells of this one
        for (const o of others) {
          if (o.d === d || !o.d.validations.length) continue
          const moved = mapValidations(o.d.validations, (f) => shiftFormula(f, { sheet: name, formulaSheet: o.name, axis, at: op.at, delta }))
          if (moved.every((v, i) => v === o.d.validations[i])) continue
          ;(ch.rules ??= []).push({ sheet: this.indexOf(o.d), before: o.d.validations, after: moved })
          setValidations(o.d, moved)
        }
        // what the other sheets keep after their rows (conditional formats, links…) may name the cells that moved: they are written again,
        // with the rows / columns of this one counted (`RowPatcher.foreignShifts`)
        for (const o of others) if (o.d !== d) await this.markIfNames(o.d, name)
        if (edits.length) ch.others = edits.map((e) => ({ sheet: this.indexOf(e.d), key: e.key, prev: e.prev, next: e.next }))
        if (followed.parts.length) {
          ch.parts = followed.parts
          ch.book = { before: book, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
        }
        this.newStep(ch)
        return { sheet, range: all, layout: this.layout(sheet), recalc }
      }
      case 'merge':
      case 'unmerge': {
        const R = op.range
        const blocks: Range[] =
          op.op === 'unmerge' || !op.mode || op.mode === 'all'
            ? [R]
            : op.mode === 'across'
              ? Array.from({ length: R.r1 - R.r0 + 1 }, (_, i) => ({ r0: R.r0 + i, r1: R.r0 + i, c0: R.c0, c1: R.c1 }))
              : Array.from({ length: R.c1 - R.c0 + 1 }, (_, i) => ({ r0: R.r0, r1: R.r1, c0: R.c0 + i, c1: R.c0 + i }))
        const res = lay(() => {
          setMerge(d, R, false)
          if (op.op === 'merge') for (const b of blocks) setMerge(d, b, true)
        }, R)
        if (op.op === 'merge') {
          // like Excel: only the top-left value of each merged block survives
          const clear: CellInput[] = []
          for (const b of blocks)
            for (let r = b.r0; r <= b.r1; r++)
              for (let c = b.c0; c <= b.c1; c++) if ((r !== b.r0 || c !== b.c0) && getEntry(d, r, c) && getEntry(d, r, c)?.[1] !== '') clear.push({ r, c, input: '' })
          if (clear.length) {
            await this.setCells(sheet, clear)
            const last = this.undoStack.pop()!
            this.undoStack[this.undoStack.length - 1].cells = last.cells
          }
        }
        return res
      }
      case 'hideRows':
        return lay(() => {
          for (let r = op.a; r <= op.b; r++) {
            const cur = d.rowAttrs.get(r)
            if (op.hidden) d.rowAttrs.set(r, { ...(cur ?? {}), hidden: true })
            else if (cur) {
              const { hidden: _h, ...rest } = cur
              if (rest.ht !== undefined || rest.x) d.rowAttrs.set(r, rest)
              else d.rowAttrs.delete(r)
            }
            d.dirtyRows.add(r)
          }
        })
      case 'hideCols':
        return lay(() => hideCols(d, op.a, op.b, op.hidden))
      case 'gridlines':
        return lay(() => {
          d.gridLines = op.show
          d.dirtyView = true
        })
      case 'colWidth':
        return lay(() => setColWidth(d, op.c0, op.c1, op.px))
      case 'rowHeight':
        return lay(() => setRowHeight(d, op.r0, op.r1, op.px))
      case 'freeze':
        return lay(() => {
          d.frozen = { rows: op.rows, cols: op.cols }
          d.dirtyView = true
        })
      case 'clear':
        return this.clear(sheet, d, op.range, op.hidden)
      case 'paste':
        return this.paste(sheet, d, op)
      case 'fill': {
        const range = fillRange(op.range)
        await this.wb.ensure(d, range.r0, range.r1)
        return this.fill(sheet, d, range, op.dir, op.mode, op.src)
      }
      case 'sort':
        await this.wb.ensure(d, op.range.r0, op.range.r1)
        return this.sort(sheet, d, op.range, op.col, !!op.desc, op.order)
      case 'validate': {
        const R: Range = { r0: Math.max(0, op.range.r0), c0: Math.max(0, op.range.c0), r1: Math.min(op.range.r1, MAX_ROWS - 1), c1: Math.min(op.range.c1, MAX_COL - 1) }
        if (R.r1 < R.r0 || R.c1 < R.c0) throw new Error('No cells to validate')
        // (a whole column may be given a list: the view is told of the cells there are)
        const there = this.used(d, R)
        const range: Range = { ...R, r1: Math.max(R.r0, there.r1), c1: Math.max(R.c0, there.c1) }
        const next = withoutRange(d.validations, R)
        if (op.rule) {
          // the list these cells all had, edited: its messages are the file's own, and stay
          const had = validationAt(d.validations, R.r0, R.c0)
          next.push(listValidation(R, op.rule, had?.ranges.some((g) => g.r0 <= R.r0 && g.r1 >= R.r1 && g.c0 <= R.c0 && g.c1 >= R.c1) ? had : undefined))
        }
        // nothing to take away: nothing to undo either
        else if (next.length === d.validations.length && next.every((v, i) => v === d.validations[i])) return { sheet, range }
        // (the lists are kept whole, for the change to put back as they were when nothing was set since; it puts back the rules of `R` only otherwise)
        this.newStep({ sheet, cells: [], range, rules: [{ sheet, range: R, before: d.validations, after: next }] })
        setValidations(d, next)
        return { sheet, range }
      }
      case 'filter':
      case 'filterBy':
        return this.filter(sheet, d, op)
    }
  }

  /** formulas that leave filtered rows out (SUBTOTAL, AGGREGATE) are computed again when a filter hides or shows rows */
  private recalcFiltered(): number[] {
    for (const d of this.wb.sheetsData.values()) for (const f of d.formulas.values()) if (/\b(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(f)) return this.recalcAll()
    return []
  }

  /**
   * Which rows under the filter's header every criterion of values lets through (1) or not (0), by row from the
   * first one under the header. A row passes a column when what its cell shows is one of the column's values
   * (letter case apart, as in Excel; '' is a cell that shows nothing). `but`: a column left out.
   */
  private async filterPass(d: SheetData, f: Merge, cols: Map<number, FilterCol>, but = -1): Promise<Uint8Array> {
    const pass = new Uint8Array(Math.max(0, f.r1 - f.r0)).fill(1)
    for (const [c, crit] of cols) {
      if (c === but || !('shown' in crit)) continue
      const want = new Set(crit.shown.map((v) => v.toLowerCase()))
      const { text } = await this.wb.shownCol(d, c, f.r0 + 1, f.r1)
      for (let i = 0; i < pass.length; i++) if (pass[i] && !want.has(text[i].toLowerCase())) pass[i] = 0
    }
    return pass
  }

  /**
   * The sheet's filter put on, taken off, or the values of one of its columns set: the rows under its header are
   * hidden or shown by the criteria of all its columns. One step of Undo: the criteria and the rows together.
   */
  private async filter(sheet: number, d: SheetData, op: Extract<SheetOp, { op: 'filter' | 'filterBy' }>): Promise<XlsxEditResult> {
    const was = d.filter
    const last = Math.max(d.maxRow, d.rows.length - 1)
    let range: Range
    let next: Merge | undefined
    let cols = new Map(d.filterCols)
    if (op.op === 'filter') {
      const R = op.range
      if (R && !(R.r0 >= 0 && R.c0 >= 0 && R.r1 >= R.r0 && R.c1 >= R.c0 && R.r0 < MAX_ROWS && R.c0 < MAX_COL)) throw new Error('Not a range to filter')
      // (the rows and columns the sheet has: a whole column selected is filtered as far as its cells go)
      next = !R ? undefined : op.exact ? { r0: R.r0, c0: R.c0, r1: R.r1, c1: R.c1 } : { r0: R.r0, c0: R.c0, r1: Math.max(R.r0, Math.min(R.r1, last)), c1: Math.max(R.c0, Math.min(R.c1, Math.max(d.maxCol, R.c0))) }
      if (!was && !next) return { sheet, range: { r0: 0, c0: 0, r1: 0, c1: 0 } }
      // (a table's filter is its own part's: the cells of one cannot be under the sheet's too)
      const on = this.wb.sheets[sheet]?.name
      if (next && this.wb.tables.some((t) => t.sheet === on && t.r1 >= next!.r0 && t.r0 <= next!.r1 && t.c1 >= next!.c0 && t.c0 <= next!.c1)) throw new Error(TABLE_FILTER)
      cols = new Map()
      range = { r0: Math.min(was?.r0 ?? Infinity, next?.r0 ?? Infinity), c0: 0, r1: Math.max(was?.r1 ?? 0, next?.r1 ?? 0), c1: Math.max(d.maxCol, 0) }
    } else {
      // (a column that is not the filter's any more — the filter was taken off, its columns deleted — has no values to set)
      if (!was || op.col < was.c0 || op.col > was.c1) return { sheet, range: { r0: 0, c0: 0, r1: 0, c1: 0 } }
      next = was
      if (op.shown) cols.set(op.col, { shown: [...new Set(op.shown.map(String))] })
      else cols.delete(op.col)
      range = { r0: was.r0, c0: 0, r1: was.r1, c1: Math.max(d.maxCol, 0) }
    }
    // the rows to hide, by row under the header
    const n = op.op === 'filterBy' && next ? next.r1 - next.r0 : 0
    let hide = new Uint8Array(n)
    const given = op.op === 'filterBy' ? runsIn(op.hidden, n) : undefined
    if (given) for (const [a, b] of given) hide.fill(1, a - 1, b)
    else if (n && next && cols.size) {
      const pass = await this.filterPass(d, next, cols)
      hide = pass.map((p) => 1 - p)
      // Criteria that are not evaluated (a custom filter, a top 10…) hid rows too, which ones is not known here:
      // a hidden row the values of before let through was hidden by one of them, and stays so.
      if (was && [...cols.values()].some((c) => 'kept' in c && !c.bare)) {
        const before = await this.filterPass(d, was, d.filterCols)
        for (let i = 0; i < n; i++) if (before[i] && d.rowAttrs.get(next.r0 + 1 + i)?.hidden) hide[i] = 1
      }
    }
    const before = layoutState(d)
    if (op.op === 'filterBy') for (let i = 0; i < n; i++) hideRow(d, was!.r0 + 1 + i, !!hide[i])
    // the filter taken off, or put elsewhere: the rows it hid show again (a filter put on hides none yet, and shows none)
    else if (was) for (let r = was.r0 + 1; r <= was.r1; r++) hideRow(d, r, false)
    d.filter = next && { ...next }
    d.filterCols = cols
    d.dirtyFilter = true
    this.newStep({ sheet, cells: [], range, lay: layoutDelta(before, layoutState(d)), filtered: true })
    const filtered: [number, number][] = []
    for (let i = 0; i < n && filtered.length <= FILTER_RUNS_MAX; i++) {
      if (!hide[i]) continue
      const from = i
      while (i + 1 < n && hide[i + 1]) i++
      filtered.push([from + 1, i + 1])
    }
    const recalc = this.recalcFiltered()
    return { sheet, range, layout: this.layout(sheet), ...(filtered.length <= FILTER_RUNS_MAX ? { filtered } : {}), ...(recalc.length ? { recalc } : {}) }
  }

  /**
   * The values of a column of the sheet's filter, for its list: the distinct ones its cells show in the rows the
   * other columns let through, in order (numbers and dates by value, then texts as they sort, blank cells last),
   * and the ones whose rows are shown.
   */
  async filterValues(sheet: number, col: number): Promise<FilterValues> {
    const d = this.sheet(sheet)
    const f = d.filter
    if (!f || col < f.c0 || col > f.c1) return { values: [], shown: null }
    const crit = d.filterCols.get(col)
    const others = await this.filterPass(d, f, d.filterCols, col)
    // (a row the values let through that is hidden all the same: a criterion that is not evaluated hides it)
    const all = [...d.filterCols.values()].some((c) => 'kept' in c && !c.bare) ? await this.filterPass(d, f, d.filterCols) : undefined
    const { text, num } = await this.wb.shownCol(d, col, f.r0 + 1, f.r1)
    const seen = new Map<string, { text: string; num: number }>()
    let capped = false
    for (let i = 0; i < text.length; i++) {
      if (!others[i] || (all?.[i] && d.rowAttrs.get(f.r0 + 1 + i)?.hidden)) continue
      const key = text[i].toLowerCase()
      if (seen.has(key)) continue
      if (seen.size >= FILTER_VALUES_MAX) {
        capped = true
        break
      }
      seen.set(key, { text: text[i], num: num[i] })
    }
    const values = [...seen.values()]
      .sort((a, b) => {
        if (!a.text || !b.text) return a.text ? -1 : b.text ? 1 : 0
        const [x, y] = [Number.isNaN(a.num), Number.isNaN(b.num)]
        if (x !== y) return x ? 1 : -1
        return x ? compare(a.text, b.text) : a.num - b.num
      })
      .map((v) => v.text)
    return { values, shown: crit && 'shown' in crit ? crit.shown.slice() : null, ...(capped ? { capped } : {}), ...(crit && 'kept' in crit && !crit.bare ? { other: true } : {}) }
  }

  /** the cells of `range` that are in the sheet: it may run to the last row / column (a whole column, the whole sheet) */
  private used(d: SheetData, range: Range): Range {
    return { r0: range.r0, c0: range.c0, r1: Math.min(range.r1, Math.max(d.maxRow, d.rows.length - 1)), c1: Math.min(range.c1, d.maxCol) }
  }

  /**
   * The block of filled cells `range` is part of: grown on every side while the row / column next to it (corners
   * included) holds something, as Excel takes "the data around the selection". And whether its first row reads as
   * a header: text over values that are not, or bold over rows that are not. What sorting a selection sorts: whole
   * rows of the table (not the selected cells alone, which would part them from their rows), less its header.
   */
  async region(sheet: number, range: Range): Promise<{ range: Range; header: boolean }> {
    const d = this.sheet(sheet)
    const last = Math.max(d.maxRow, d.rows.length - 1)
    const R: Range = { r0: Math.min(range.r0, Math.max(0, last)), c0: Math.min(range.c0, Math.max(0, d.maxCol)), r1: Math.min(range.r1, Math.max(0, last)), c1: Math.min(range.c1, Math.max(0, d.maxCol)) }
    R.r1 = Math.max(R.r0, R.r1)
    R.c1 = Math.max(R.c0, R.c1)
    // a sheet read from its file by pages has no rows at hand to look around in
    if (d.pages) return { range: R, header: false }
    const filled = (r: number, c0: number, c1: number) => {
      const row = d.rows[r]
      if (row) for (let k = 0; k < row.length; k += 4) if ((row[k] as number) >= c0 && (row[k] as number) <= c1 && row[k + 1] !== T_EMPTY && row[k + 2] !== '') return true
      return false
    }
    const colFilled = (c: number, r0: number, r1: number) => {
      for (let r = Math.max(0, r0); r <= Math.min(last, r1); r++) if (filled(r, c, c)) return true
      return false
    }
    for (let grew = true; grew; ) {
      grew = false
      while (R.r0 > 0 && filled(R.r0 - 1, R.c0 - 1, R.c1 + 1)) [R.r0, grew] = [R.r0 - 1, true]
      while (R.r1 < last && filled(R.r1 + 1, R.c0 - 1, R.c1 + 1)) [R.r1, grew] = [R.r1 + 1, true]
      while (R.c0 > 0 && colFilled(R.c0 - 1, R.r0 - 1, R.r1 + 1)) [R.c0, grew] = [R.c0 - 1, true]
      while (R.c1 < d.maxCol && colFilled(R.c1 + 1, R.r0 - 1, R.r1 + 1)) [R.c1, grew] = [R.c1 + 1, true]
    }
    let header = false
    if (R.r1 > R.r0) {
      const xfs = this.wb.styles.xfs
      const text = (e: Entry | null) => !!e && (e[0] === T_STR || e[0] === T_SST)
      const bold = (e: Entry | null) => Number((xfs[e?.[2] ?? 0]?.css as { fontWeight?: number | string } | undefined)?.fontWeight ?? 400) >= 600
      let labels = 0
      let overValues = false
      let allBold = true
      let belowBold = false
      for (let c = R.c0; c <= R.c1; c++) {
        const top = getEntry(d, R.r0, c)
        const below = getEntry(d, R.r0 + 1, c)
        const topFilled = !!top && top[0] !== T_EMPTY && top[1] !== ''
        if (topFilled) {
          if (!text(top) || d.formulas.has(R.r0 * MAX_COL + c)) {
            labels = -Infinity
            break
          }
          labels++
          if (!bold(top)) allBold = false
        }
        if (below && below[0] !== T_EMPTY && below[1] !== '') {
          if (!text(below) || d.formulas.has((R.r0 + 1) * MAX_COL + c)) overValues = true
          if (bold(below)) belowBold = true
        }
      }
      header = labels > 0 && (overValues || (allBold && !belowBold))
    }
    return { range: R, header }
  }

  /**
   * Clears the contents of every cell of `range` (formats stay), in one undo step. Every cell: also those of rows
   * the view has not shown yet (a whole column selected, the whole sheet). Those the filter hides keep theirs, unless
   * `hidden` says so too.
   */
  private async clear(sheet: number, d: SheetData, range: Range, hidden = false): Promise<XlsxEditResult> {
    const R = this.used(d, range)
    const inputs: CellInput[] = []
    const scan = (r: number, row: unknown[] | undefined) => {
      if (!row || (!hidden && filteredOut(d, r))) return
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if (c < R.c0 || c > R.c1) continue
        if (row[k + 1] === T_EMPTY && !d.formulas.has(r * MAX_COL + c)) continue
        inputs.push({ r, c, input: '' })
      }
    }
    if (d.pages) {
      // a sheet read from its file by pages: each page read for the look
      const size = d.pages.size
      for (let p = Math.floor(R.r0 / size); p * size <= R.r1 && inputs.length <= MAX_CELLS_AT_ONCE; p++) {
        const rows = await d.pages.peek(p)
        for (let k = 0; k < rows.length; k++) if (p * size + k >= R.r0 && p * size + k <= R.r1) scan(p * size + k, rows[k])
      }
    } else for (let r = R.r0; r <= R.r1 && inputs.length <= MAX_CELLS_AT_ONCE; r++) scan(r, d.rows[r])
    if (inputs.length > MAX_CELLS_AT_ONCE) throw new Error(`Too many cells to clear at once (over ${MAX_CELLS_AT_ONCE.toLocaleString()}): clear fewer rows or columns at a time, or delete them`)
    return inputs.length ? this.setCells(sheet, inputs) : { sheet, range }
  }

  /**
   * The cells of `range` as they are now, for `paste` (values, formulas, formats), and as text for other programs
   * (the values as shown, tab separated). Up to the last cell the sheet has: a whole column selected is copied
   * whole, the rows not shown yet included.
   */
  async copy(sheet: number, range: Range): Promise<XlsxClip> {
    await this.ready()
    const d = this.sheet(sheet)
    const R = this.used(d, range)
    const h = Math.max(1, R.r1 - R.r0 + 1)
    const w = Math.max(1, R.c1 - R.c0 + 1)
    if (h * w > MAX_CELLS_AT_ONCE * 4) throw new Error(`Too many cells to copy at once (${(h * w).toLocaleString()})`)
    await this.wb.ensure(d, R.r0, R.r0 + h - 1)
    const cells: ClipCell[][] = []
    const lines: string[] = []
    let filled = 0
    for (let r0 = R.r0; r0 < R.r0 + h; r0 += 4096) {
      const r1 = Math.min(R.r0 + h, r0 + 4096)
      const shown = new Map<number, Map<number, string>>()
      for (const row of (await this.wb.block(sheet, r0, r1)).rows) shown.set(row.r, new Map(row.cells.map((c) => [c[0], c[1]])))
      for (let r = r0; r < r1; r++) {
        const line: ClipCell[] = []
        const text: string[] = []
        for (let c = R.c0; c < R.c0 + w; c++) {
          let e = getEntry(d, r, c)
          const key = r * MAX_COL + c
          const f = d.formulas.get(key)
          // a value a dynamic array formula spilled here, copied with its formula: the formula fills the cell again where it is pasted
          if (e && f === undefined && d.dynamic.size) {
            const owner = this.wb.calc.spillOwner(sheet, key)
            if (owner !== undefined && owner % MAX_COL >= R.c0 && owner % MAX_COL < R.c0 + w && Math.floor(owner / MAX_COL) >= R.r0 && Math.floor(owner / MAX_COL) < R.r0 + h) e = e[2] ? [T_EMPTY, '', e[2]] : null
          }
          // (a shared string by its text: its number means something in this workbook only)
          line.push(e || f !== undefined ? [e ? (e[0] === T_SST ? T_STR : e[0]) : T_EMPTY, e ? (e[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : e[1]) : '', e?.[2] ?? 0, ...(f !== undefined ? (d.dynamic.has(key) ? [f, true] : [f]) : [])] as ClipCell : null)
          if (e || f !== undefined) filled++
          text.push(tsvCell(shown.get(r)?.get(c) ?? ''))
        }
        cells.push(line)
        lines.push(text.join('\t'))
      }
    }
    if (filled > MAX_CELLS_AT_ONCE) throw new Error(`Too many cells to copy at once (${filled.toLocaleString()})`)
    return { text: lines.join('\n'), sheet: this.wb.sheets[sheet].path, range: { r0: R.r0, c0: R.c0, r1: R.r0 + h - 1, c1: R.c0 + w - 1 }, cells }
  }

  /**
   * Writes copied cells with their top left at `at`, in one undo step: values as they were, formats, formulas.
   * A copied formula reads the cells at the same distance from it as before. Cells that were cut (`moved`: they
   * are cleared where they were already): their formulas read the cells they read, and whatever read the cells
   * cut reads them where they are now.
   */
  private async paste(sheet: number, d: SheetData, op: Extract<SheetOp, { op: 'paste' }>): Promise<XlsxEditResult> {
    const { r0, c0 } = op.range
    const h = op.cells.length
    const w = Math.max(0, ...op.cells.map((row) => row.length))
    if (r0 + h > MAX_ROWS || c0 + w > MAX_COL) throw new Error('The cells copied do not fit there: they would run past the last row or column of the sheet')
    if (h * w > MAX_CELLS_AT_ONCE * 4) throw new Error(`Too many cells to paste at once (${(h * w).toLocaleString()})`)
    await this.wb.ensure(d, r0, r0 + h - 1)
    const dr = r0 - op.from.r0
    const dc = c0 - op.from.c0
    const here = this.wb.sheets[sheet].name
    const src = this.wb.sheets.find((x) => x.path === op.from.sheet)
    const move: MoveOp | undefined = op.moved && src ? { from: src.name, to: here, r0: op.from.r0, c0: op.from.c0, r1: op.from.r0 + h - 1, c1: op.from.c0 + w - 1, dr, dc } : undefined
    const styles = this.wb.styles.xfs.length
    // formats given as content are this workbook's entries for them (the index they have here, not the copy's)
    const given = op.styles
    const ed = given ? await this.styles() : undefined
    const adopted = new Map<number, number>()
    const styleOf = (s: number): number => {
      const spec = given?.[s]
      if (ed && spec) {
        let k = adopted.get(s)
        if (k === undefined) adopted.set(s, (k = ed.adopt(spec)))
        return k
      }
      // (a format this workbook does not have: one of another document, or a broken operation)
      return Number.isInteger(s) && s >= 0 && s < styles ? s : 0
    }
    const changes: CellChange[] = []
    for (let i = 0; i < h; i++) {
      for (let j = 0; j < w; j++) {
        const cell = op.cells[i][j] ?? null
        const r = r0 + i
        const c = c0 + j
        const key = r * MAX_COL + c
        const prev = getEntry(d, r, c)
        const prevF = d.formulas.get(key)
        if (!cell && !prev && prevF === undefined) continue
        const f = cell?.[3]
        const nextF = f === undefined ? undefined : move ? moveRefsInFormula(f, move, here, move.from) : translateFormula(f, dr, dc)
        const st = cell ? styleOf(cell[2]) : 0
        const next: Entry | null = !cell ? null : nextF !== undefined ? [T_STR, '=' + nextF, st] : clipEntry(cell, st)
        // (a formula copied is a dynamic array formula when the one it was copied from is)
        changes.push(nextF !== undefined ? { key, prev, prevF, next, nextF, nextD: cell?.[4] === true } : { key, prev, prevF, next, nextF })
      }
    }
    // what read the cells cut reads them here (the formulas pasted have theirs already)
    const others: NonNullable<Change['others']> = []
    if (move) {
      const pasted = new Set(changes.map((ch) => ch.key))
      for (const [i, od] of this.wb.sheetsData) {
        const name = this.wb.sheets[i]?.name
        if (name === undefined) continue
        for (const [key, f] of od.formulas) {
          if (od === d && pasted.has(key)) continue
          const g = moveRefsInFormula(f, move, name)
          if (g !== f) others.push({ sheet: i, key, prev: f, next: g })
        }
      }
      for (const o of others) setFormula(this.wb.sheetsData.get(o.sheet)!, o.key, o.next)
    }
    this.apply(d, changes, 'next')
    const res = this.record(sheet, changes, { r0, c0, r1: r0 + h - 1, c1: c0 + w - 1 })
    if (ed && [...adopted.values()].some((k) => k >= styles)) res.styles = this.restyled(ed, styles)
    if (others.length) {
      this.undoStack[this.undoStack.length - 1].others = others
      res.recalc = this.recalcAll()
    }
    return res
  }

  /** replaces `query` in matching cells (one undo step); `at` limits it to one cell */
  async replace(sheet: number, query: string, by: string, opts: FindOptions = {}, at?: { r: number; c: number }): Promise<XlsxEditResult | null> {
    await this.ready()
    const d = this.sheet(sheet)
    const re = new RegExp(opts.whole ? `^${escRe(query)}$` : escRe(query), opts.matchCase ? 'g' : 'gi')
    const inputs: CellInput[] = []
    const cells = at ? [at] : await this.wb.find(sheet, query, opts, 1e9)
    for (const { r, c } of cells) {
      const f = d.formulas.get(r * MAX_COL + c)
      const raw = opts.formulas && f ? '=' + f : (await this.wb.cell(sheet, r, c, false))?.value
      if (raw === undefined || (f && !opts.formulas)) continue
      // (the text to put, as it is: "$&" and "$1" mean nothing here)
      const next = raw.replace(re, () => by)
      if (next !== raw) inputs.push({ r, c, input: next })
    }
    return inputs.length ? this.setCells(sheet, inputs) : null
  }

  private fill(sheet: number, d: SheetData, range: Range, dir: 'down' | 'right', mode?: 'series' | 'auto', src?: Range): XlsxEditResult {
    if ((mode === 'series' || mode === 'auto') && src) return this.seriesFill(sheet, d, range, dir, src, mode === 'auto')
    expandShared(d)
    const changes: CellChange[] = []
    for (let r = range.r0; r <= range.r1; r++) {
      for (let c = range.c0; c <= range.c1; c++) {
        const sr = dir === 'down' ? range.r0 : r
        const sc = dir === 'right' ? range.c0 : c
        if (sr === r && sc === c) continue
        // a cell under a merged one is not shown: nothing is filled into it
        if (d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1 && (m.r0 !== r || m.c0 !== c))) continue
        const key = r * MAX_COL + c
        const src = getEntry(d, sr, sc)
        const sf = d.formulas.get(sr * MAX_COL + sc)
        const nf = sf ? translateFormula(sf, r - sr, c - sc) : undefined
        const ch: CellChange = { key, prev: getEntry(d, r, c), prevF: d.formulas.get(key), next: src ? [src[0], nf ? '=' + nf : src[1], src[2]] : null, nextF: nf }
        if (nf) ch.nextD = d.dynamic.has(sr * MAX_COL + sc)
        changes.push(ch)
      }
    }
    this.apply(d, changes, 'next')
    return this.record(sheet, changes, range)
  }

  /**
   * Excel's "Fill Series": extrapolate the values of `src` into the rest of `range` (which holds src) instead of
   * repeating them. Numbers (and dates, serial or `t="d"`) continue the least-squares line through the source values
   * (their difference when there are two, a step of 1 for one); text that ends in a whole number counts up; anything
   * else repeats the source block. Formulas keep relative references.
   * `auto` is the drag of the fill handle: every column (row) is decided on its own, as Excel does. Two or more
   * numbers continue, one number is copied, one date or one text with a number counts up; the rest is repeated.
   * The result says `filled`: `series` when at least one column continued.
   */
  private seriesFill(sheet: number, d: SheetData, range: Range, dir: 'down' | 'right', given: Range, auto = false): XlsxEditResult {
    // (the source comes from a peer or a host: it is checked before anything is read or changed)
    const src = seriesSource(range, dir, given)
    expandShared(d)
    const changes: CellChange[] = []
    const xfs = this.wb.styles.xfs
    const date1904 = this.wb.date1904
    const iso = (serial: number): string => {
      const prev = getDate1904()
      setDate1904(date1904)
      try {
        const p = serialToYmd(serial)
        const secs = serialSeconds(serial)
        const day = `${p.y.toString().padStart(4, '0')}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`
        if (!secs) return day
        const h = Math.floor(secs / 3600)
        const m = Math.floor((secs % 3600) / 60)
        const s = Math.round(secs % 60)
        return `${day}T${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
      } finally {
        setDate1904(prev)
      }
    }
    const numeric = (e: Entry | null): { n: number; date: boolean } | null => {
      if (!e) return null
      if (e[0] === T_NUM && Number.isFinite(e[1] as number)) return { n: e[1] as number, date: isDateFormat(xfs[e[2]]?.numFmt ?? '') }
      if (e[0] === T_DATE) {
        const n = isoToSerial(String(e[1]), date1904)
        if (n !== null && Number.isFinite(n)) return { n, date: true }
      }
      return null
    }
    const text = (e: Entry | null): string | null => (e && (e[0] === T_SST || e[0] === T_STR) ? (e[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : String(e[1])) : null)
    const len = dir === 'down' ? src.r1 - src.r0 + 1 : src.c1 - src.c0 + 1
    let continued = false
    for (let a = dir === 'down' ? range.c0 : range.r0; a <= (dir === 'down' ? range.c1 : range.r1); a++) {
      const at = (i: number): [number, number] => dir === 'down' ? [src.r0 + i, a] : [a, src.c0 + i]
      const samples: { e: Entry | null; n: number | null; date: boolean; f?: string; t: RegExpExecArray | null }[] = []
      for (let i = 0; i < len; i++) {
        const [r, c] = at(i)
        const e = getEntry(d, r, c)
        const f = d.formulas.get(r * MAX_COL + c)
        const v = f ? null : numeric(e)
        const t = f ? null : text(e)
        // (text that ends in a whole number: what comes before it, and the digits; more than 15 of them are no number)
        samples.push({ e, n: v?.n ?? null, date: v?.date ?? false, f, t: t === null ? null : /^(.*\D)?(\d{1,15})$/s.exec(t) })
      }
      const last = samples[len - 1]
      const isNum = samples.every((s) => s.n !== null)
      const stem = samples[0].t?.[1] ?? ''
      const isText = !isNum && samples.every((s) => s.t && (s.t[1] ?? '') === stem)
      // a lone number is copied by the drag, counted up by Fill Series; a lone date or text with a number goes on in both
      const series = isNum ? len >= 2 || !auto || last.date : isText
      // the values the line through the source takes at x = len - 1 + k: the last value plus k steps, for one value
      const nums = samples.map((s) => (isNum ? s.n! : Number(s.t?.[2])))
      let slope = 1
      let mean = nums[len - 1]
      let at0 = len - 1
      if (series && len >= 2) {
        const mx = (len - 1) / 2
        const my = nums.reduce((x, y) => x + y, 0) / len
        let sxy = 0
        let sxx = 0
        for (let i = 0; i < len; i++) {
          sxy += (i - mx) * (nums[i] - my)
          sxx += (i - mx) * (i - mx)
        }
        slope = sxy / sxx
        mean = my
        at0 = mx
      }
      const lane = series && slope !== 0
      if (lane) continued = true
      const digits = last.t?.[2] ?? ''
      // ("week 09": the zero padding is kept)
      const width = digits.length > 1 && digits[0] === '0' ? digits.length : 0
      for (let p = dir === 'down' ? range.r0 : range.c0; p <= (dir === 'down' ? range.r1 : range.c1); p++) {
        const r = dir === 'down' ? p : a
        const c = dir === 'down' ? a : p
        if (r >= src.r0 && r <= src.r1 && c >= src.c0 && c <= src.c1) continue
        if (d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1 && (m.r0 !== r || m.c0 !== c))) continue
        const key = r * MAX_COL + c
        const k = (dir === 'down' ? r - src.r1 : c - src.c1)
        const pickIndex = (k - 1) % len
        const pick = samples[pickIndex]
        let next: Entry | null = null
        let nf: string | undefined
        let dynamicFrom = -1
        if (pick.f) {
          // a formula is copied with its relative references, as Excel's fill does
          const [sr, sc] = at(pickIndex)
          nf = translateFormula(pick.f, r - sr, c - sc)
          dynamicFrom = sr * MAX_COL + sc
          if (pick.e) next = [...pick.e] as Entry
        } else if (lane && last.e) {
          const v = mean + slope * (len - 1 + k - at0)
          if (isNum) {
            // (as Excel stores it: 15 significant digits, so 0.2 + 0.1 is 0.3 and not 0.30000000000000004; a date-time
            // has no more than 11 of them, which this leaves as they are)
            const n = Number(v.toPrecision(15))
            if (Number.isFinite(n)) next = last.date && last.e[0] === T_DATE ? [T_DATE, iso(n), last.e[2]] : [last.e[0], n, last.e[2]]
          } else {
            // (below zero it is the number without its sign, as Excel writes it)
            const n = Math.abs(Math.round(v))
            if (n <= Number.MAX_SAFE_INTEGER) next = [T_STR, (samples[0].t![1] ?? '') + String(n).padStart(width, '0'), last.e[2]]
          }
        }
        // text, booleans, an unchanged number and what cannot be continued: repeat the source block
        if (!next && !pick.f && pick.e) next = [...pick.e] as Entry
        const ch: CellChange = { key, prev: getEntry(d, r, c), prevF: d.formulas.get(key), next: next ? [next[0], nf ? '=' + nf : next[1], next[2]] : null, nextF: nf }
        if (nf) ch.nextD = dynamicFrom >= 0 && d.dynamic.has(dynamicFrom)
        changes.push(ch)
      }
    }
    this.apply(d, changes, 'next')
    const res = this.record(sheet, changes, range)
    return auto ? { ...res, filled: continued ? 'series' : 'copy' } : res
  }

  /**
   * Sorts the rows of `range` by column `col`, in Excel's order: numbers, then text (as it compares in formulas: by
   * letters, not by character codes; "item10" before "item2"), then FALSE and TRUE, then errors; cells without
   * anything last, in either direction. The cells are moved (see `Change.sort`), formulas reading their own row
   * with them, comments with their cells. The rows the sheet's filter hides stay where they are.
   */
  private sort(sheet: number, d: SheetData, range: Range, col: number, desc: boolean, given?: number[]): XlsxEditResult {
    expandShared(d)
    // (Excel refuses too: "all the merged cells need to be the same size")
    if (d.merges.some((m) => m.r1 >= range.r0 && m.r0 <= range.r1 && m.c1 >= range.c0 && m.c0 <= range.c1)) {
      throw new Error('This range has merged cells: unmerge them to sort it.')
    }
    // (Excel refuses too: the cells a formula fills are not cells to move, and the formula moved would fill others)
    if (d.dynamic.size) {
      for (const key of d.dynamic) {
        const rg = d.arrays.get(key) ?? { r0: Math.floor(key / MAX_COL), c0: key % MAX_COL, r1: Math.floor(key / MAX_COL), c1: key % MAX_COL }
        if (rg.r1 >= range.r0 && rg.r0 <= range.r1 && rg.c1 >= range.c0 && rg.c0 <= range.c1) {
          throw new Error('This range has a formula that fills several cells (a dynamic array): it cannot be sorted. Sort the cells the formula reads, or use SORT.')
        }
      }
    }
    const n = range.r1 - range.r0 + 1
    const rank = new Uint8Array(n)
    const vals: Value[] = new Array(n)
    // (an order given is the sort already made, elsewhere: the rows are moved as it says)
    const fixed = given && isOrder(given, n) ? given.slice() : undefined
    for (let i = 0; i < n && !fixed; i++) {
      const e = getEntry(d, range.r0 + i, col)
      const t = e ? e[0] : T_EMPTY
      const v = e ? e[1] : ''
      if (t === T_EMPTY || v === '' || v === undefined) rank[i] = 4
      else if (t === T_NUM) [rank[i], vals[i]] = [0, v as number]
      else if (t === T_BOOL) [rank[i], vals[i]] = [2, !!v]
      else if (t === T_ERR) rank[i] = 3
      else [rank[i], vals[i]] = [1, t === T_SST ? (this.wb.sst[v as number] ?? '') : String(v)]
      if (rank[i] === 1 && vals[i] === '') rank[i] = 4
    }
    const order = fixed ?? Array.from({ length: n }, (_, i) => i)
    if (!fixed) {
      const shown = order.filter((i) => !filteredOut(d, range.r0 + i))
      const to = shown.slice()
      shown.sort((x, y) => {
        const a = rank[x]
        const b = rank[y]
        if (a !== b) return a === 4 ? 1 : b === 4 ? -1 : desc ? b - a : a - b
        if (a >= 3) return 0
        const k = compare(vals[x], vals[y])
        return desc ? -k : k
      })
      to.forEach((i, k) => (order[i] = shown[k]))
    }
    const sorted = n <= SORT_ORDER_MAX ? { sorted: order } : {}
    if (order.every((x, i) => x === i)) return { sheet, range, ...sorted }
    // the formulas of the range as they are, and as they are in the rows they go to
    const before: [number, string][] = []
    const after: [number, string][] = []
    const at = inverse(order)
    for (let i = 0; i < n; i++) {
      const row = d.rows[range.r0 + i]
      if (!row) continue
      for (let k = colAt(row, range.c0); k < row.length && (row[k] as number) <= range.c1; k += 4) {
        const c = row[k] as number
        const f = d.formulas.get((range.r0 + i) * MAX_COL + c)
        if (f === undefined) continue
        before.push([(range.r0 + i) * MAX_COL + c, f])
        after.push([(range.r0 + at[i]) * MAX_COL + c, translateFormula(f, at[i] - i, 0)])
      }
    }
    const cm = this.sortComments(this.wb.sheets[sheet].path, range, at)
    this.moveRows(d, range, order, before, after)
    const lay = this.sortHidden(d, range, order)
    const ch: Change = { sheet, cells: [], range, sort: { order, before, after }, cm, lay, filtered: !!lay }
    this.newStep(ch)
    if (before.length) this.formulaTouched = true
    return { sheet, range, recalc: this.recalcAll(), ...(lay ? { layout: this.layout(sheet) } : {}), ...sorted }
  }

  /**
   * An order made where the filter hid other rows (in a room, someone filtered at the same moment) moves rows that are
   * hidden here: the cells a criterion reads take with them whether their row is hidden.
   */
  private sortHidden(d: SheetData, range: Range, order: number[]): Change['lay'] {
    const was = order.map((_, i) => filteredOut(d, range.r0 + i))
    const f = d.filter
    if (!f || ![...d.filterCols.keys()].some((c) => c >= range.c0 && c <= range.c1) || order.every((x, i) => was[x] === was[i])) return undefined
    const before = layoutState(d)
    order.forEach((x, i) => {
      const r = range.r0 + i
      if (r > f.r0 && r <= f.r1) hideRow(d, r, was[x])
    })
    return layoutDelta(before, layoutState(d))
  }

  /**
   * Row `i` of `range` takes the cells row `order[i]` has in the columns of the range (the cells beside them stay);
   * the formulas of those cells are `drop` before and `put` after (pairs: `drop[k]` goes to `put[k]`). A formula that is
   * not what `drop` says (somebody wrote it since the change was recorded: a shared undo of a sort, made after others
   * typed in its rows) is theirs: it goes with its cell, as a sort moves it. Gives the formulas as it moved them, pair
   * by pair: what taking the move back puts back exactly.
   */
  private moveRows(d: SheetData, range: Range, order: number[], drop: [number, string][], put: [number, string][]): { drop: [number, string][]; put: [number, string][] } {
    const { r0, c0, c1 } = range
    const at = inverse(order)
    // the formulas of the range as they are
    const now = new Map<number, string>()
    for (let i = 0; i < order.length; i++) {
      const row = d.rows[r0 + i]
      if (!row) continue
      for (let k = colAt(row, c0); k < row.length && (row[k] as number) <= c1; k += 4) {
        const key = (r0 + i) * MAX_COL + (row[k] as number)
        const f = d.formulas.get(key)
        if (f !== undefined) now.set(key, f)
      }
    }
    const moved: { drop: [number, string][]; put: [number, string][] } = { drop: [], put: [] }
    drop.forEach(([key, f], k) => {
      if (now.get(key) !== f || !put[k]) return
      moved.drop.push([key, f])
      moved.put.push(put[k])
      now.delete(key)
    })
    for (const [key, f] of now) {
      const i = Math.floor(key / MAX_COL) - r0
      moved.drop.push([key, f])
      moved.put.push([(r0 + at[i]) * MAX_COL + (key % MAX_COL), translateFormula(f, at[i] - i, 0)])
    }
    // the cells of each row in the columns of the range, as they are
    const cut = (row: unknown[] | undefined): [number, number] => {
      if (!row) return [0, 0]
      const a = colAt(row, c0)
      return [a, colAt(row, c1 + 1)]
    }
    const taken: unknown[][] = order.map((_, i) => {
      const row = d.rows[r0 + i]
      const [a, b] = cut(row)
      return row ? row.slice(a, b) : []
    })
    for (let i = 0; i < order.length; i++) {
      const r = r0 + i
      if (d.pages && !d.pages.has(r)) throw new Error('Row not in memory')
      d.pages?.pin(r)
      const row = d.rows[r]
      const [a, b] = cut(row)
      const next = row ? [...row.slice(0, a), ...taken[order[i]], ...row.slice(b)] : taken[order[i]].slice()
      d.rows[r] = next.length ? next : undefined
      d.rewrite.add(r)
    }
    for (const [key] of moved.drop) d.formulas.delete(key)
    for (const [key, f] of moved.put) {
      d.formulas.set(key, f)
      // (a formula typed and not computed yet holds its own text: the text it has now)
      const row = d.rows[Math.floor(key / MAX_COL)]
      const k = row ? colAt(row, key % MAX_COL) : 0
      if (row && row[k] === key % MAX_COL && row[k + 1] === T_STR && String(row[k + 2]).startsWith('=')) row[k + 2] = '=' + f
    }
    return moved
  }

  /** the comments on the cells a sort moves go with them (`at[i]`: where row `i` of the range goes) */
  private sortComments(path: string, range: Range, at: number[]): Change['cm'] {
    const store = this.wb.comments
    const before: [string, DocComment | null][] = []
    const after: [string, DocComment | null][] = []
    for (const t of store.threads()) {
      const a = t.root.at
      if (!a || !('sheet' in a) || a.sheet !== path || a.r < range.r0 || a.r > range.r1 || a.c < range.c0 || a.c > range.c1) continue
      const r = range.r0 + at[a.r - range.r0]
      if (r === a.r) continue
      const moved = { ...t.root, at: { ...a, r } }
      before.push([t.root.id, t.root])
      after.push([t.root.id, moved])
    }
    for (const [id, c] of after) store.set(id, c)
    return before.length ? { before, after } : undefined
  }

  // ---------------------------------------------------------------- workbook (sheet list)

  async bookOp(op: BookOp): Promise<XlsxEditResult> {
    if (this.wb.lockStructure) throw new Error('The structure of this workbook is locked (protected): sheets cannot be added, renamed, deleted or moved. Unprotect the workbook (in Excel) to change it.')
    await this.ready()
    const pkg = this.wb.pkg
    const nodes = parseRaw(await pkg.text(this.wb.mainPath))
    const root = rootEl(nodes)!
    const P = prefixOf(root.q)
    const sheetsEl = kidOf(root, 'sheets')!
    // every sheet the workbook lists: among them the chart, dialog and macro sheets, which `sheets` does not hold
    const listed = kidsOf(sheetsEl, 'sheet')
    const rels = await pkg.rels(this.wb.mainPath)
    const sheets = this.wb.sheets
    /** the workbook's entry of worksheet `i` */
    const entry = (i: number): RNode => {
      const path = sheets[i]?.path
      const e = path === undefined ? undefined : listed.find((x) => rels.get(getAttr(x, 'id', true) ?? '')?.target === path)
      if (!e) throw new Error(`No sheet #${i}`)
      return e
    }
    const remap = (order: number[]) => {
      // order[newIndex] = oldIndex
      const data = new Map(this.wb.sheetsData)
      this.wb.sheetsData.clear()
      order.forEach((old, i) => {
        const d = data.get(old)
        if (d) this.wb.sheetsData.set(i, d)
      })
      const next = order.map((old, i) => ({ ...sheets[old], index: i }))
      sheets.splice(0, sheets.length, ...next)
    }
    const names = kidsOf(kidOf(root, 'definedNames'), 'definedName')
    /** rewrites the formulas of every sheet and of the defined names */
    const eachFormula = (fn: (f: string) => string) => {
      for (const d of this.wb.sheetsData.values()) {
        const edits: [number, string][] = []
        for (const [k, f] of d.formulas) {
          const g = fn(f)
          if (g !== f) edits.push([k, g])
        }
        for (const [k, g] of edits) setFormula(d, k, g)
        if (edits.length) this.formulaTouched = true
      }
      for (const n of names) {
        const f = textContent(n)
        const g = fn(f)
        if (g !== f) n.c = [escText(g)]
      }
    }
    let recalc: number[] | undefined
    switch (op.op) {
      case 'add': {
        const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>'
        const path = pkg.freeName('xl/worksheets', 'sheet', 'xml')
        this.newSheets.set(path, xml)
        pkg.setPart(path, xml)
        await pkg.setContentType(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        const rid = await pkg.addRel(this.wb.mainPath, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', path)
        const ids = listed.map((e) => Number(getAttr(e, 'sheetId') ?? 0))
        // no two sheets of the workbook by one name, the ones not shown here (chart sheets) included
        const taken = new Set(listed.map((e) => (getAttr(e, 'name') ?? '').toLowerCase()))
        let name = sheetName(op.name ?? '') || `Sheet${sheets.length + 1}`
        for (let n = 2; taken.has(name.toLowerCase()); n++) name = op.name ? `${sheetName(op.name).slice(0, 31 - String(n).length - 1)}_${n}` : `Sheet${sheets.length + n}`
        const node = el(P + 'sheet', { name, sheetId: String(Math.max(0, ...ids) + 1), ...relIdAttrs(root, 'id', rid) })
        const after = Math.max(-1, Math.min(op.after ?? sheets.length - 1, sheets.length - 1))
        // right after the worksheet it follows (chart sheets may stand between the worksheets of the list)
        const at = !sheets.length ? sheetsEl.c.length : after < 0 ? sheetsEl.c.indexOf(entry(0)) : sheetsEl.c.indexOf(entry(after)) + 1
        sheetsEl.c.splice(at, 0, node)
        sheetsEl.self = false
        const info = { name, index: after + 1, path, hidden: false }
        const order = sheets.map((_, i) => i)
        sheets.push({ ...info, index: sheets.length })
        order.splice(after + 1, 0, sheets.length - 1)
        remap(order)
        break
      }
      case 'duplicate': {
        const src = sheets[op.index]
        if (!src) throw new Error(`No sheet #${op.index}`)
        if (this.wb.loaders.has(src.path)) throw new Error('A sheet that is still being imported cannot be duplicated yet')
        // the sheet as it is now: its XML with the edits made here written in (what a save would write)
        const sd = this.wb.sheetsData.get(op.index)
        if (sd?.loading && !sd.done) await sd.loading
        // (its dynamic array formulas name a record of the workbook's metadata: there before they are written)
        if (sd?.dynamic.size) await this.linkDynamic(pkg, true)
        const source = sd && needsWrite(sd) ? await new Response(this.rewrite(src.path, sd)).text() : (this.newSheets.get(src.path) ?? (await pkg.text(src.path)))
        const taken = new Set(listed.map((e) => (getAttr(e, 'name') ?? '').toLowerCase()))
        let name = ''
        for (let n = 2; !name || taken.has(name.toLowerCase()); n++) name = `${src.name.slice(0, 31 - ` (${n})`.length)} (${n})`
        const xml = duplicateXml(source, src.name, name)
        const path = pkg.freeName('xl/worksheets', 'sheet', 'xml')
        this.newSheets.set(path, xml)
        pkg.setPart(path, xml)
        await pkg.setContentType(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        const rid = await pkg.addRel(this.wb.mainPath, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', path)
        const ids = listed.map((e) => Number(getAttr(e, 'sheetId') ?? 0))
        const node = el(P + 'sheet', { name, sheetId: String(Math.max(0, ...ids) + 1), ...relIdAttrs(root, 'id', rid) })
        const at = sheetsEl.c.indexOf(entry(op.index)) + 1
        sheetsEl.c.splice(at, 0, node)
        sheetsEl.self = false
        const order = sheets.map((_, i) => i)
        sheets.push({ name, index: sheets.length, path, hidden: false })
        order.splice(op.index + 1, 0, sheets.length - 1)
        remap(order)
        break
      }
      case 'rename': {
        const old = sheets[op.index]
        const name = sheetName(op.name)
        if (!old || !name) throw new Error('Invalid sheet name')
        const node = entry(op.index)
        if (listed.some((e) => e !== node && (getAttr(e, 'name') ?? '').toLowerCase() === name.toLowerCase())) throw new Error('Invalid sheet name')
        setAttr(node, 'name', name)
        // what reads the sheet names it as it is called now: the formulas, and the defined names (print areas, named ranges)
        eachFormula((f) => renameSheetInFormula(f, old.name, name))
        await renameInCharts(pkg, old.name, name)
        // validations and conditional formats naming it: the sheets that hold some are written again, with its name of now
        for (const s of sheets) {
          const d = this.wb.sheetsData.get(s.index)
          if (!d) continue
          d.renames.push([old.name, name])
          d.validations = mapValidations(d.validations, (f) => renameSheetInFormula(f, old.name, name))
          if (!this.newSheets.has(s.path) && !needsWrite(d) && (await sheetTail(pkg, s.path).catch(() => '')).toLowerCase().includes(old.name.toLowerCase())) d.formulaChanged = true
        }
        old.name = name
        break
      }
      case 'delete': {
        if (sheets.length <= 1) throw new Error('A workbook needs at least one sheet')
        const s = sheets[op.index]
        if (s && !s.hidden && !sheets.some((x, i) => i !== op.index && !x.hidden)) throw new Error('A workbook needs at least one sheet that is not hidden')
        const node = entry(op.index)
        // its comments go with it
        for (const t of this.wb.comments.threads()) {
          const a = t.root.at
          if (!a || !('sheet' in a) || a.sheet !== s.path) continue
          for (const r of t.replies) this.wb.comments.set(r.id, null)
          this.wb.comments.set(t.root.id, null)
        }
        sheetsEl.c.splice(sheetsEl.c.indexOf(node), 1)
        // the sheet, with what only it held up (its drawings and charts, pictures, tables, comments, threaded comments, pivot tables) and the relationship to it
        await pkg.removeParts([s.path])
        await dropUnusedPivotCaches(pkg, this.wb.mainPath, root)
        const gone = this.wb.sheetsData.get(op.index)
        if (gone && needsWrite(gone)) this.recalcDue = true
        this.wb.sheetsData.delete(op.index)
        remap(sheets.map((_, i) => i).filter((i) => i !== op.index))
        // what read the sheet reads #REF! from now on, as Excel has it: a reference to a sheet the workbook does not have is not a formula it opens
        eachFormula((f) => dropSheetInFormula(f, s.name))
        for (const d of this.wb.sheetsData.values()) {
          const left = mapValidations(d.validations, (f) => dropSheetInFormula(f, s.name))
          if (left.some((v, i) => v !== d.validations[i])) setValidations(d, left)
        }
        // the calculation chain lists its cells: it goes at the next save
        this.formulaTouched = true
        this.wb.calc.invalidate()
        recalc = this.recalcAll()
        break
      }
      case 'move': {
        const node = entry(op.from)
        sheetsEl.c.splice(sheetsEl.c.indexOf(node), 1)
        // before the worksheet that is at `to` once it is taken out, or after the last one
        const rest = sheets.filter((_, i) => i !== op.from).map((x) => listed.find((e) => rels.get(getAttr(e, 'id', true) ?? '')?.target === x.path)!)
        const to = Math.max(0, Math.min(op.to, rest.length))
        sheetsEl.c.splice(to < rest.length ? sheetsEl.c.indexOf(rest[to]) : rest.length ? sheetsEl.c.indexOf(rest[rest.length - 1]) + 1 : sheetsEl.c.length, 0, node)
        const order = sheets.map((_, i) => i)
        order.splice(op.from, 1)
        order.splice(to, 0, op.from)
        remap(order)
        break
      }
    }
    relist(root, listed)
    pkg.setPart(this.wb.mainPath, serialize(nodes))
    this.bookChanged = true
    this.undoStack = []
    this.redoStack = []
    // sheets are known to the formulas by their place in the list and by their name: both changed
    this.wb.calc.invalidate()
    // (so are the names local to a sheet, and the tables: each is of a sheet)
    await this.wb.loadNames().catch(() => {})
    return { sheet: 0, range: { r0: 0, c0: 0, r1: 0, c1: 0 }, sheets: sheets.map((s) => ({ ...s })), ...(recalc ? { recalc } : {}) }
  }

  /** what follows the rows of each sheet of the file (lowercased), read once: the file does not change */
  private tails = new Map<string, Promise<string>>()

  /** the sheet `d` is written again when what follows its rows names sheet `name` (the conditional formats and links there follow it) */
  private async markIfNames(d: SheetData, name: string): Promise<void> {
    const path = this.wb.sheets[this.indexOf(d)]?.path
    if (!path || needsWrite(d) || this.newSheets.has(path)) return
    let tail = this.tails.get(path)
    if (!tail) this.tails.set(path, (tail = sheetTail(this.wb.pkg, path).then((t) => t.toLowerCase(), () => '')))
    const text = await tail
    if (text.includes(name.toLowerCase()) || text.includes(escText(name).toLowerCase())) d.formulaChanged = true
  }

  /** XML of sheets created in this session (no original to stream from) */
  private newSheets = new Map<string, string>()

  /**
   * Adds a sheet after `after` holding the rows of a delimited text file (CSV / TSV): they stream into the sheet
   * when it is loaded, like a sheet's XML does. `name` defaults to the file's name.
   */
  async importText(after: number, imp: DelimitedImport, name?: string): Promise<XlsxEditResult> {
    const base = sheetName((name ?? imp.source.name ?? '').replace(/\.[^./\\]+$/, '')) || 'Imported'
    const res = await this.bookOp({ op: 'add', name: base, after })
    this.wb.loaders.set(this.wb.sheets[after + 1].path, (d, report) => loadDelimited(d, imp, report))
    return res
  }

  // ---------------------------------------------------------------- save

  /**
   * The workbook as a file. What a save adds to the package (the sheets written again from the model, the workbook
   * part's names and calculation flag, the comment parts, the record of dynamic arrays) goes into a copy of it: the
   * workbook goes on as it was, and what it saves later is what a copy that never saved does (a save is the document,
   * not the saves before it).
   */
  async save(): Promise<Blob> {
    // rows still to come from an import are in the model before the sheets are written
    await this.wb.loadPending()
    const pkg = this.wb.pkg.fork()
    let any = false
    await this.linkDynamic(pkg)
    for (const [index, d] of this.wb.sheetsData) {
      if (d.maxRow >= MAX_ROWS) {
        throw new Error(
          `Sheet “${this.wb.sheets[index].name}” has ${(d.maxRow + 1).toLocaleString()} rows: an Excel workbook holds at most ${MAX_ROWS.toLocaleString()}. Save the sheet as CSV instead.`,
        )
      }
      if (!needsWrite(d)) continue
      any = true
      const info = this.wb.sheets[index]
      pkg.setPart(info.path, () => this.rewrite(info.path, d))
    }
    if (any || this.recalcDue) {
      // stale cached values / calc chain: let Excel recalculate on open
      const wbNodes = parseRaw(await pkg.text(this.wb.mainPath))
      const root = rootEl(wbNodes)!
      const P = prefixOf(root.q)
      const calc = clone(kidOf(root, 'calcPr') ?? el(P + 'calcPr'))
      setAttr(calc, 'fullCalcOnLoad', '1')
      setOrdered(root, calc, 'calcPr', WB_ORDER)
      this.filterNames(root, P)
      pkg.setPart(this.wb.mainPath, serialize(wbNodes))
    }
    // the calculation chain names formula cells that may be gone (Excel repairs a file whose chain does): it builds it again
    const chain = relOfType(this.wb.rels, 'calcChain')
    if (chain && this.formulaTouched && pkg.has(chain.target)) {
      pkg.setPart(chain.target, null)
      await pkg.removeRelsTo(this.wb.mainPath, chain.target)
      await pkg.setContentType(chain.target, null)
    }
    // after the sheets: a sheet given comments here links its drawing of them
    if (this.wb.comments.dirty) await writeXlsxComments(pkg, this.wb.mainPath, this.wb.comments, this.wb.sheets)
    await this.linkStyles(pkg)
    return pkg.save(XLSX_MIME)
  }

  /**
   * The hidden name a workbook keeps for the filter of a sheet (`_xlnm._FilterDatabase`, local to the sheet) says the
   * filter's cells, as Excel writes it: set with a filter put on or moved here, taken away with one taken off.
   */
  private filterNames(root: RNode, P: string) {
    // (`localSheetId` counts the sheets the workbook lists, chart sheets too)
    const listed = kidsOf(kidOf(root, 'sheets'), 'sheet').map((s) => (getAttr(s, 'name') ?? '').toLowerCase())
    for (const [index, d] of this.wb.sheetsData) {
      if (!d.dirtyFilter) continue
      const local = String(listed.indexOf(this.wb.sheets[index].name.toLowerCase()))
      let dn = kidOf(root, 'definedNames')
      const own = kidsOf(dn, 'definedName').find((n) => getAttr(n, 'name') === '_xlnm._FilterDatabase' && getAttr(n, 'localSheetId') === local)
      const f = d.filter
      if (!f) {
        if (!dn || !own) continue
        dn.c.splice(dn.c.indexOf(own), 1)
        if (!kidsOf(dn).length) root.c.splice(root.c.indexOf(dn), 1)
        continue
      }
      const text = escText(`${quoteSheet(this.wb.sheets[index].name)}!$${colName(f.c0)}$${f.r0 + 1}:$${colName(f.c1)}$${f.r1 + 1}`)
      if (own) {
        own.c = [text]
        own.self = false
        continue
      }
      if (!dn) {
        dn = el(P + 'definedNames')
        setOrdered(root, dn, 'definedNames', WB_ORDER)
      }
      // In its place among the names (by name, then by sheet, as Excel lists them), not after the ones there are: the
      // list is the same whichever of two filters was written first (a file saved between them has the first already).
      const order = (n: RNode): [string, number] => [(getAttr(n, 'name') ?? '').toLowerCase(), Number(getAttr(n, 'localSheetId') ?? -1)]
      const mine: [string, number] = ['_xlnm._filterdatabase', Number(local)]
      const after = dn.c.findIndex((c) => isNode(c) && localName(c.q) === 'definedName' && (order(c)[0] > mine[0] || (order(c)[0] === mine[0] && order(c)[1] > mine[1])))
      dn.c.splice(after < 0 ? dn.c.length : after, 0, el(P + 'definedName', { name: '_xlnm._FilterDatabase', localSheetId: local, hidden: '1' }, [text]))
      dn.self = false
    }
  }

  /**
   * Dynamic array formulas are told from the array formulas of old by a record of the workbook's metadata part,
   * which their cells name (`cm`): the part gets that record (and is made, when the workbook has none) before the
   * sheets are written.
   */
  private async linkDynamic(pkg: OpcPackage, now = false): Promise<void> {
    const wb = this.wb
    if (!now && ![...wb.sheetsData.values()].some((d) => d.dynamic.size && needsWrite(d))) return
    // (the record the file has, or one made in the workbook's own package: when a sheet was copied)
    if (wb.dynamicCm.size) {
      wb.dynamicRecord = Math.min(...wb.dynamicCm)
      return
    }
    const TYPE = 'XLDAPR'
    const XDA = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray'
    const type = `<metadataType name="${TYPE}" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>`
    const future = `<futureMetadata name="${TYPE}" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties xmlns:xda="${XDA}" fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>`
    const rel = relOfType(await pkg.rels(wb.mainPath), 'sheetMetadata')
    if (rel && pkg.has(rel.target)) {
      // a metadata part without the record (it holds others: the pictures in cells…): the record is added to it
      const nodes = parseRaw(await pkg.text(rel.target))
      const root = rootEl(nodes)
      if (!root) return
      const P = prefixOf(root.q)
      const section = (name: string, before: string[]): RNode => {
        let n = kidOf(root, name)
        if (!n) {
          n = el(P + name, { count: '0' })
          const at = root.c.findIndex((c) => isNode(c) && before.includes(local(c.q)))
          root.c.splice(at < 0 ? root.c.length : at, 0, n)
          root.self = false
        }
        return n
      }
      const add = (n: RNode, xml: string) => {
        n.c.push(...parseRaw(P ? xml.replace(/<(\/?)(?!xda:)/g, `<$1${P}`) : xml))
        n.self = false
        const count = kidsOf(n).length
        setAttr(n, 'count', String(count))
        return count
      }
      const types = section('metadataTypes', ['metadataStrings', 'mdxMetadata', 'futureMetadata', 'cellMetadata', 'valueMetadata', 'extLst'])
      const t = add(types, type)
      const at = root.c.findIndex((c) => isNode(c) && ['cellMetadata', 'valueMetadata', 'extLst'].includes(local(c.q)))
      root.c.splice(at < 0 ? root.c.length : at, 0, ...parseRaw(P ? future.replace(/<(\/?)(?!xda:)/g, `<$1${P}`) : future))
      wb.dynamicRecord = add(section('cellMetadata', ['valueMetadata', 'extLst']), `<bk><rc t="${t}" v="0"/></bk>`)
      pkg.setPart(rel.target, serialize(nodes))
    } else {
      const path = 'xl/metadata.xml'
      pkg.setPart(
        path,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="1">${type}</metadataTypes>${future}<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`,
      )
      if (!rel) await pkg.addRel(wb.mainPath, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata', path)
      await pkg.setContentType(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml')
      wb.dynamicRecord = 1
    }
    // (made for one save, in its copy of the package: the next save makes it again, the same)
    if (pkg === wb.pkg) wb.dynamicCm.add(wb.dynamicRecord)
  }

  /**
   * A workbook that came without a styles part gets one when it is formatted: the workbook has to name it
   * (relationship + content type), or nothing that opens the saved file finds its formatting. Also links the part a
   * version before 0.14.2 left unnamed.
   */
  private async linkStyles(pkg: OpcPackage): Promise<void> {
    if (relOfType(await pkg.rels(this.wb.mainPath), 'styles')) return
    const path = this.stylesPath ?? DEFAULT_STYLES_PART
    if (!pkg.has(path)) return
    await pkg.addRel(this.wb.mainPath, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', path)
    await pkg.setContentType(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')
  }

  /** Streams the original sheet XML, patching only rows that contain edits. */
  private rewrite(path: string, d: SheetData): ReadableStream<Uint8Array> {
    const pkg = this.wb.pkg
    const wb = this.wb
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const self = this
    // shared formula groups whose master was overwritten → dependents get explicit formulas
    const fix = new Map<number, string>()
    const broken = new Set<number>()
    for (const [si, g] of d.shared) if (d.edited.has(g.master)) broken.add(si)
    if (broken.size) {
      for (const [key, si] of d.depOf) {
        if (!broken.has(si) || d.edited.has(key)) continue
        const g = d.shared.get(si)!
        const dr = Math.floor(key / MAX_COL) - Math.floor(g.master / MAX_COL)
        const dc = (key % MAX_COL) - (g.master % MAX_COL)
        fix.set(key, translateFormula(g.text, dr, dc))
      }
    }
    const rowCols = new Map<number, Set<number>>()
    for (const r of d.dirtyRows) if (!rowCols.has(r)) rowCols.set(r, new Set())
    for (const r of d.rewrite) if (!rowCols.has(r)) rowCols.set(r, new Set())
    // the cells edited, those whose shared formula lost its first cell, and those whose formula was computed again
    for (const key of [...d.edited, ...fix.keys(), ...d.revalued]) {
      const r = Math.floor(key / MAX_COL)
      let s = rowCols.get(r)
      if (!s) rowCols.set(r, (s = new Set()))
      s.add(key % MAX_COL)
    }
    const rows = [...rowCols.keys()].sort((a, b) => a - b)
    const enc = new TextEncoder()
    return new ReadableStream<Uint8Array>({
      async start(ctrl) {
        const rw = new RowPatcher(rows, rowCols, d, fix, wb, wb.sheets.find((s) => s.path === path)?.name ?? '')
        const base = self.newSheets.get(path)
        const reader = (base !== undefined ? new Blob([base]).stream() : await pkg.zip.stream(path)).getReader()
        const dec = new TextDecoder()
        for (;;) {
          const { done, value } = await reader.read()
          const text = done ? dec.decode() : dec.decode(value, { stream: true })
          for (const part of await rw.push(text, done)) if (part) ctrl.enqueue(enc.encode(part))
          if (done) break
        }
        ctrl.close()
      },
    })
  }
}

/**
 * A name a sheet can have: at most 31 characters, none of \ / ? * [ ] :, and no apostrophe at either end (Excel
 * refuses those; a name ending with one cannot be quoted in a formula, and other programs drop the sheet).
 */
function sheetName(raw: string): string {
  return raw.trim().slice(0, 31).replace(/[\\/?*[\]:]/g, '_').replace(/^'|'$/g, '_').trim()
}

/**
 * The XML of a copy of a sheet: it keeps the cells, formats, widths and merges, and formulas that name the sheet
 * itself name the copy. What a relationship of the original leads to (drawings, comments, tables, links) is left out:
 * the copy has no relationships of its own, and a reference to one that is not there makes the file unreadable.
 */
function duplicateXml(xml: string, from: string, to: string): string {
  const unesc = (s: string) => (s.indexOf('&') < 0 ? s : decodeEntities(s))
  return xml
    .replace(/<((?:\w+:)?)(drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|tableParts)\b(?:[^>]*\/>|[\s\S]*?<\/\1\2>)/g, '')
    .replace(/<(?:\w+:)?hyperlink\b[^>]*\br:id="[^"]*"[^>]*\/>/g, '')
    .replace(/(<(?:\w+:)?sheetView\b[^>]*?)\s+tabSelected="[^"]*"/, '$1')
    .replace(/(<(?:\w+:)?(?:worksheet|sheetPr)\b[^>]*?)\s+(?:codeName|xr:uid)="[^"]*"/g, '$1')
    .replace(/(<(?:\w+:)?f\b[^>]*>)([^<]+)(<\/(?:\w+:)?f>)/g, (m, a: string, f: string, b: string) => {
      const g = renameSheetInFormula(unesc(f), from, to)
      return g === unesc(f) ? m : a + escText(g) + b
    })
}

/**
 * After the list of sheets changed: `localSheetId` of the defined names, and `activeTab` / `firstSheet` of the
 * views, count the sheets of the list (`listed`: as it was). They follow their sheet to its new place; a name local
 * to a sheet that is gone goes with it, a view showing it shows the sheet that took its place.
 */
function relist(root: RNode, listed: RNode[]) {
  const now = kidsOf(kidOf(root, 'sheets'), 'sheet')
  const to = (old: number) => now.indexOf(listed[old])
  const dn = kidOf(root, 'definedNames')
  if (dn) {
    dn.c = dn.c.filter((c) => {
      if (!isNode(c)) return true
      const id = getAttr(c, 'localSheetId')
      if (id === undefined) return true
      const i = to(Number(id))
      if (i < 0) return false
      setAttr(c, 'localSheetId', String(i))
      return true
    })
    // The names one name has, one a sheet (the filters, the print areas), stand in the order of their sheets, as Excel
    // lists them: where a name written later is put in (`filterNames`), so the list is the same whether a name was
    // written before the sheets changed places or after.
    const runs = new Map<string, number[]>()
    dn.c.forEach((c, i) => {
      if (!isNode(c) || getAttr(c, 'localSheetId') === undefined) return
      const name = (getAttr(c, 'name') ?? '').toLowerCase()
      runs.set(name, [...(runs.get(name) ?? []), i])
    })
    for (const at of runs.values()) {
      if (at.length < 2) continue
      const sorted = at.map((i) => dn.c[i] as RNode).sort((a, b) => Number(getAttr(a, 'localSheetId')) - Number(getAttr(b, 'localSheetId')))
      at.forEach((i, k) => (dn.c[i] = sorted[k]))
    }
    if (!kidsOf(dn).length) root.c.splice(root.c.indexOf(dn), 1)
  }
  const shown = (i: number) => {
    const st = now[i] && getAttr(now[i], 'state')
    return !!now[i] && (!st || st === 'visible')
  }
  for (const v of kidsOf(kidOf(root, 'bookViews'), 'workbookView')) {
    for (const a of ['activeTab', 'firstSheet']) {
      const old = getAttr(v, a)
      if (old === undefined) continue
      let i = to(Number(old))
      if (i < 0) {
        i = Math.max(0, Math.min(Number(old) || 0, now.length - 1))
        // a sheet that shows, the nearest: first the ones after
        const near = [...now.keys()].filter(shown).sort((x, y) => Math.abs(x - i) - Math.abs(y - i) || y - x)[0]
        if (near !== undefined) i = near
      }
      setAttr(v, a, String(i))
    }
  }
}

/** attributes a rewritten <row> / <col> keeps from the file */
function attrsXml(x: Record<string, string> | undefined): string {
  let out = ''
  if (x) for (const k in x) out += ` ${k}="${escAttr(x[k])}"`
  return out
}

/** text as ST_Xstring (ECMA-376 §22.4.2.4): a literal _xHHHH_ is escaped, what XML cannot hold is written _xHHHH_ (reading decodes both) */
function xText(s: string): string {
  return s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replace(/[\u0000-\u0008\u000b-\u001f\uFFFE\uFFFF]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`)
}

/** the name of the table a cell is in (a structured reference without a table name is of that one) */
function tableAt(wb: XlsxWorkbook, d: SheetData, r: number, c: number): string | undefined {
  if (!wb.tables.length) return undefined
  const index = [...wb.sheetsData].find(([, x]) => x === d)?.[0]
  const on = index === undefined ? undefined : wb.sheets[index]?.name
  return wb.tables.find((t) => t.sheet === on && r >= t.r0 && r <= t.r1 && c >= t.c0 && c <= t.c1)?.name
}

/**
 * The pivot caches no pivot table uses any more (the tables went with a deleted sheet): out of the workbook's
 * `<pivotCaches>` (gone when it is empty), with their relationship, definition and records. A cache a table of another
 * sheet still uses stays, also when the sheet it was read from is gone: Excel keeps such a cache, and the table shows
 * what it holds. (The relationship from the workbook holds a cache up: removing the sheet alone left it.)
 */
async function dropUnusedPivotCaches(pkg: XlsxWorkbook['pkg'], main: string, root: RNode): Promise<void> {
  const list = kidOf(root, 'pivotCaches')
  if (!list) return
  const used = new Set<string>()
  for (const p of pkg.paths()) {
    if (p === main || /(^|\/)_rels\//.test(p) || !/\.xml$/i.test(p)) continue
    for (const r of (await pkg.rels(p)).values()) if (!r.external && r.type.endsWith('/pivotCacheDefinition')) used.add(r.target.toLowerCase())
  }
  const rels = await pkg.rels(main)
  const gone: string[] = []
  list.c = list.c.filter((c) => {
    if (!isNode(c) || local(c.q) !== 'pivotCache') return true
    const target = rels.get(getAttr(c, 'id', true) ?? '')?.target
    if (!target || used.has(target.toLowerCase())) return true
    gone.push(target)
    return false
  })
  if (!gone.length) return
  if (!kidsOf(list, 'pivotCache').length) root.c = root.c.filter((c) => c !== list)
  await pkg.removeParts(gone)
}

/**
 * A cell as the model has it. What the file held of it that the model has no place for (`d.xtra`: the metadata of a
 * rich value, the runs of an inline string, a data table, the always-calculate flags of a formula) is written back
 * with it, so that rows written again from the model (an inserted row, a sort, an edited cell) lose none of it:
 * - what describes the VALUE (`vm`, `ph`, the runs, a data table) stays only while the cell holds the value it was
 *   read with: a cell whose value was replaced (typed over, or computed to another one) keeps no rich value, no
 *   runs that say other words, no data table it is not the result of;
 * - what describes the FORMULA (`ca`, `aca`, `bx`) stays while the cell has a formula: forcing a formula to be
 *   computed on every pass costs a recomputation at most, and dropping it from a volatile one would leave Excel a
 *   value it never refreshes.
 */
function cellXml(d: SheetData, r: number, c: number, P: string, wb: XlsxWorkbook): string {
  const key = r * MAX_COL + c
  const e = getEntry(d, r, c)
  const f = d.formulas.get(key)
  if (!e && !f) return ''
  const ref = colName(c) + (r + 1)
  let s = e?.[2] ? ` s="${e[2]}"` : ''
  const x = d.xtra.size ? xtraOf(d.xtra, key, e?.[0] ?? T_EMPTY, e?.[1] ?? '') : undefined
  if (x?.c) s += x.c
  if (f) {
    const [t, v] = e ?? [T_EMPTY, '']
    // a dynamic array formula is an array formula over the cells it fills (its own alone when it gives one value),
    // marked as dynamic by the metadata record its cell names
    const dynamic = d.dynamic.has(key) && wb.dynamicRecord > 0
    const arr = d.arrays.get(key) ?? (dynamic ? { r0: r, c0: c, r1: r, c1: c } : undefined)
    if (dynamic) s += ` cm="${wb.dynamicRecord}"`
    // (one cell is named alone, as Excel names it)
    const cells = arr ? `${colName(arr.c0)}${arr.r0 + 1}${arr.r1 > arr.r0 || arr.c1 > arr.c0 ? `:${colName(arr.c1)}${arr.r1 + 1}` : ''}` : ''
    const fx = `<${P}f${arr ? ` t="array" ref="${cells}"` : ''}${d.xtra.get(key)?.f ?? ''}>${escText(withFunctionPrefixes(f, f.includes('[') ? tableAt(wb, d, r, c) : undefined))}</${P}f>`
    if (t === T_NUM) return `<${P}c r="${ref}"${s}>${fx}<${P}v>${String(v)}</${P}v></${P}c>`
    if (t === T_BOOL) return `<${P}c r="${ref}"${s} t="b">${fx}<${P}v>${v ? 1 : 0}</${P}v></${P}c>`
    if (t === T_ERR) return `<${P}c r="${ref}"${s} t="e">${fx}<${P}v>${escText(String(v))}</${P}v></${P}c>`
    // (a formula typed and not computed yet holds its own text as value; a result that starts with "=" is a result)
    if (t === T_STR && String(v) !== '=' + f) return `<${P}c r="${ref}"${s} t="str">${fx}<${P}v>${escText(xText(String(v)))}</${P}v></${P}c>`
    return `<${P}c r="${ref}"${s}>${fx}</${P}c>`
  }
  const [t, v] = e!
  // (a what-if data table: the element is the first cell's, the value is the one the table computed)
  const dt = x?.dt ? dataTableXml(x.dt, d.shifts, P) : ''
  switch (t) {
    case T_NUM:
      return `<${P}c r="${ref}"${s}>${dt}<${P}v>${String(v)}</${P}v></${P}c>`
    // a shared string stays one (its runs are rich text, which an inline string could not hold)
    case T_SST:
      return `<${P}c r="${ref}"${s} t="s"><${P}v>${String(v)}</${P}v></${P}c>`
    case T_STR:
      // (an inline string whose runs and phonetic guides the file gave: written as it had them)
      if (x?.is) return `<${P}c r="${ref}"${s} t="inlineStr"><${P}is>${isXml(x.is, P)}</${P}is></${P}c>`
      return `<${P}c r="${ref}"${s} t="inlineStr"><${P}is><${P}t xml:space="preserve">${escText(xText(String(v)))}</${P}t></${P}is></${P}c>`
    case T_BOOL:
      return `<${P}c r="${ref}"${s} t="b">${dt}<${P}v>${v ? 1 : 0}</${P}v></${P}c>`
    case T_ERR:
      return `<${P}c r="${ref}"${s} t="e">${dt}<${P}v>${escText(String(v))}</${P}v></${P}c>`
    case T_DATE:
      return `<${P}c r="${ref}"${s} t="d">${dt}<${P}v>${escText(String(v))}</${P}v></${P}c>`
    default:
      // (an empty cell that says nothing, no format and nothing kept of the file's, is not written: read again it
      // would be no cell)
      return s ? `<${P}c r="${ref}"${s}/>` : ''
  }
}

function needsWrite(d: SheetData): boolean {
  return d.edited.size > 0 || d.structural || d.dirtyCols || d.dirtyMerges || d.dirtyView || d.dirtyRows.size > 0 || d.dirtyFilter || d.formulaChanged || d.revalued.size > 0 || d.rewrite.size > 0 || d.dirtyValidations
}

/** the rules of the cells of `range` as a string, whatever their order (to tell whether somebody changed them) */
function rulesKey(list: DataValidation[], range: Range): string {
  return withinRange(list, range)
    .map((v) => JSON.stringify([v.a, v.f1, v.f2, v.ranges.map((g) => [g.r0, g.c0, g.r1, g.c1]).sort()]))
    .sort()
    .join('|')
}

function setValidations(d: SheetData, list: DataValidation[]) {
  d.validations = list
  d.dirtyValidations = true
}

/** values the dropdown of a list holds at most */
const LIST_VALUES_MAX = 2000
/** values of a list past which what is typed in its cells is not compared with them (it is let through) */
const LIST_CHECK_MAX = 100_000

/**
 * The validation that gives the cells of `range` a list. `had`: the list they had, whose messages and alert stay
 * (they are the file's own) where the rule does not say otherwise.
 */
function listValidation(range: Range, rule: ListRule, had: DataValidation | undefined): DataValidation {
  let f1: string
  if (rule.source !== undefined) {
    f1 = rule.source.trim().replace(/^=/, '')
    try {
      if (!f1) throw new Error('empty')
      parseFormula(f1)
    } catch {
      throw new Error('The cells of the list are not given as a range that reads: write them like $A$1:$A$9 or Sheet2!$A$1:$A$9, or as a defined name.')
    }
    f1 = withFunctionPrefixes(f1)
  } else f1 = listFormula(rule.values ?? [])
  const a: Record<string, string> = had?.a.type === 'list' ? { ...had.a } : { type: 'list', allowBlank: '1', showInputMessage: '1', showErrorMessage: '1' }
  const strict = rule.strict ?? true
  if (strict !== (had?.a.type === 'list' ? stops(had) : undefined)) {
    a.showErrorMessage = strict ? '1' : '0'
    if (strict) delete a.errorStyle
  }
  return { ranges: [range], a, f1 }
}

/** the order that puts back what `order` moved */
/** rows past which a sort does not say the order it made (the operation that carries it to a room would be megabytes) */
const SORT_ORDER_MAX = 20_000

/** whether `order` names each of `n` rows once */
function isOrder(order: unknown, n: number): order is number[] {
  if (!Array.isArray(order) || order.length !== n) return false
  const seen = new Uint8Array(n)
  for (const x of order) {
    if (!Number.isInteger(x) || x < 0 || x >= n || seen[x]) return false
    seen[x] = 1
  }
  return true
}

function inverse(order: number[]): number[] {
  const out = new Array<number>(order.length)
  for (let i = 0; i < order.length; i++) out[order[i]] = i
  return out
}

/** gives the cell of a file the value its formula has now (the formula, the format and the rest of it stay as they are) */
function revalue(cell: RNode, e: Entry | null, P: string, wb: XlsxWorkbook) {
  if (!e) return
  const [t, v] = e
  let type: string | undefined
  let text: string
  if (t === T_NUM) text = String(v)
  else if (t === T_BOOL) [type, text] = ['b', v ? '1' : '0']
  else if (t === T_ERR) [type, text] = ['e', String(v)]
  else if (t === T_SST || t === T_STR) [type, text] = ['str', t === T_SST ? (wb.sst[v as number] ?? '') : String(v)]
  else return
  setAttr(cell, 't', type)
  cell.c = cell.c.filter((c) => !(isNode(c) && (local(c.q) === 'v' || local(c.q) === 'is')))
  cell.c.splice(cell.c.findIndex((c) => isNode(c) && local(c.q) === 'f') + 1, 0, el(P + 'v', {}, [escText(text)]))
  cell.self = false
}

/**
 * The source of a series fill, as it must be: the first rows (columns) of the range along `dir`, across all its
 * columns (rows). Anything else is refused: the figures come from peers and hosts, and the fill reads them.
 */
function seriesSource(range: Range, dir: 'down' | 'right', src: Range): Range {
  const down = dir === 'down'
  const [a0, a1, b0, b1] = down ? [src.r0, src.r1, range.r0, range.r1] : [src.c0, src.c1, range.c0, range.c1]
  if (!Number.isInteger(a0) || !Number.isInteger(a1) || a0 !== b0 || a1 < a0 || a1 > b1) {
    throw new Error(`The cells a series is filled from must be the first ${down ? 'rows' : 'columns'} of the cells it fills.`)
  }
  return down ? { r0: src.r0, r1: src.r1, c0: range.c0, c1: range.c1 } : { c0: src.c0, c1: src.c1, r0: range.r0, r1: range.r1 }
}

/** the range of a fill, no further than the sheet's last row and column (an op of a peer or a host may name any) */
const fillRange = (range: Range): Range => ({ r0: Math.max(0, range.r0), c0: Math.max(0, range.c0), r1: Math.min(range.r1, MAX_ROWS - 1), c1: Math.min(range.c1, MAX_COL - 1) })

/**
 * the cells a fill writes: all but those it copies from (the first row / column), or reads the series from (`src`);
 * none when the range is no more than them
 */
function fillWritten(range: Range, dir: 'down' | 'right', mode?: 'series' | 'auto', src?: Range): Range | undefined {
  const from = (mode === 'series' || mode === 'auto') && src ? seriesSource(range, dir, src) : dir === 'down' ? { ...range, r1: range.r0 } : { ...range, c1: range.c0 }
  const written = dir === 'down' ? { ...range, r0: from.r1 + 1 } : { ...range, c0: from.c1 + 1 }
  return written.r0 <= written.r1 && written.c0 <= written.c1 ? written : undefined
}

/** whether the sheet's filter has row `r` hidden */
const filteredOut = (d: SheetData, r: number) => !!d.filter && r > d.filter.r0 && r <= d.filter.r1 && !!d.rowAttrs.get(r)?.hidden

function hideRow(d: SheetData, r: number, hidden: boolean) {
  const cur = d.rowAttrs.get(r)
  if (!!cur?.hidden === hidden) return
  if (hidden) d.rowAttrs.set(r, { ...(cur ?? {}), hidden: true })
  else {
    const { hidden: _h, ...rest } = cur!
    if (rest.ht !== undefined || rest.x) d.rowAttrs.set(r, rest)
    else d.rowAttrs.delete(r)
  }
  d.dirtyRows.add(r)
}

/** runs of rows [first, last] counted from 1 that fit `n` rows, in order and apart; undefined when they are not that */
function runsIn(runs: unknown, n: number): [number, number][] | undefined {
  if (!Array.isArray(runs)) return undefined
  let at = 0
  for (const r of runs) {
    if (!Array.isArray(r) || r.length !== 2 || !Number.isInteger(r[0]) || !Number.isInteger(r[1]) || r[0] <= at || r[1] < r[0] || r[1] > n) return undefined
    at = r[1]
  }
  return runs as [number, number][]
}

/**
 * Where, in what follows the rows of a sheet, the elements named (`a|b|c`, in the order of the schema) end: each is
 * skipped whole, with what it holds (a filter holds its sort state). What comes after them in the schema goes there.
 */
function tailAfter(tail: string, names: string): number {
  let at = 0
  const open = new RegExp(`\\s*<([\\w.-]+:)?(${names})\\b(?:[^>"']|"[^"]*"|'[^']*')*>`, 'y')
  for (;;) {
    open.lastIndex = at
    const m = open.exec(tail)
    if (!m) break
    at = m.index + m[0].length
    if (m[0].endsWith('/>')) continue
    const close = `</${m[1] ?? ''}${m[2]}>`
    const end = tail.indexOf(close, at)
    if (end < 0) break
    at = end + close.length
  }
  return at
}

/** hides / shows columns a..b (the width before hiding is kept for unhiding) */
function hideCols(d: SheetData, a: number, b: number, hidden: boolean) {
  const out: ColInfo[] = []
  const covered: [number, number][] = []
  for (const ci of d.colInfo) {
    if (ci.max < a || ci.min > b) {
      out.push(ci)
      continue
    }
    if (ci.min < a) out.push({ ...ci, max: a - 1 })
    if (ci.max > b) out.push({ ...ci, min: b + 1 })
    const lo = Math.max(ci.min, a)
    const hi = Math.min(ci.max, b)
    covered.push([lo, hi])
    if (hidden) out.push(ci.w ? { ...ci, min: lo, max: hi, w: 0, prevW: ci.w } : { ...ci, min: lo, max: hi })
    else if (ci.w) out.push({ ...ci, min: lo, max: hi })
    else {
      const { prevW, ...rest } = ci
      out.push({ ...rest, min: lo, max: hi, w: prevW || d.defaultColW })
    }
  }
  if (hidden) {
    // columns without an explicit width
    covered.sort((x, y) => x[0] - y[0])
    let at = a
    for (const [lo, hi] of [...covered, [b + 1, b + 1] as [number, number]]) {
      if (lo > at) out.push({ min: at, max: Math.min(lo - 1, b), w: 0, prevW: d.defaultColW })
      at = Math.max(at, hi + 1)
    }
  }
  d.colInfo = joinCols(out)
  d.dirtyCols = true
}

function borderSides(kind: BorderKind, R: Range, r: number, c: number): Record<string, boolean> {
  const out: Record<string, boolean> = {}
  const edge = { top: r === R.r0, bottom: r === R.r1, left: c === R.c0, right: c === R.c1 }
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    if (kind === 'all') out[side] = true
    else if (kind === 'none') out[side] = false
    else if (kind === 'outer') {
      if (edge[side]) out[side] = true
    } else if (kind === 'inner') {
      if (!edge[side]) out[side] = true
    } else if (kind === side && edge[side]) out[side] = true
  }
  return out
}

/**
 * Streaming sheet rewriter: finds <row> elements with plain string search and copies
 * everything verbatim except rows that contain edits (those are re-serialized).
 * Structural edits regenerate the whole <sheetData>; <cols>, panes and <mergeCells> are patched.
 */
class RowPatcher {
  private buf = ''
  private P = ''
  private next = 0
  private lastRow = -1
  private phase: 'head' | 'data' | 'skip' | 'tail' = 'head'
  private tail = ''

  constructor(
    private rows: number[],
    private rowCols: Map<number, Set<number>>,
    private d: SheetData,
    private fix: Map<number, string>,
    private wb: XlsxWorkbook,
    private sheetName: string,
  ) {}

  /** the cells the array formulas of the sheet fill (their own cell included), found once */
  private filled?: Set<number>

  /**
   * Whether the cell at `key` is written with the value computed here: it was computed again (`revalued`) and holds a
   * formula, or what an array formula fills, now. A cell computed while it held a formula that is no longer there
   * (one typed here and taken back, to put a collaborator's edit before it, which computed it meanwhile) is the cell
   * the file has: its bytes stay.
   */
  private computed(key: number): boolean {
    if (!this.d.revalued.has(key)) return false
    if (this.d.formulas.has(key)) return true
    if (!this.filled) {
      this.filled = new Set()
      for (const rg of this.d.arrays.values()) for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) this.filled.add(r * MAX_COL + c)
    }
    return this.filled.has(key)
  }

  /** the columns of the cells row `r` has in the model */
  private modelCols(r: number): number[] {
    const row = this.d.rows[r]
    const cols: number[] = []
    if (row) for (let k = 0; k < row.length; k += 4) cols.push(row[k] as number)
    return cols
  }

  private newRow(r: number): string {
    const cols = this.d.rewrite.has(r) ? this.modelCols(r) : [...(this.rowCols.get(r) ?? [])].sort((a, b) => a - b)
    const cells = cols.map((c) => cellXml(this.d, r, c, this.P, this.wb)).join('')
    const attrs = this.rowAttrXml(r)
    return cells || attrs ? `<${this.P}row r="${r + 1}"${attrs}>${cells}</${this.P}row>` : ''
  }

  private rowAttrXml(r: number): string {
    const a = this.d.rowAttrs.get(r)
    if (!a) return ''
    return (a.ht !== undefined ? ` ht="${a.ht}"${a.auto ? '' : ' customHeight="1"'}` : '') + (a.hidden ? ' hidden="1"' : '') + attrsXml(a.x)
  }

  private before(r: number): string {
    let out = ''
    while (this.next < this.rows.length && this.rows[this.next] < r) out += this.newRow(this.rows[this.next++])
    return out
  }

  /** every row of the sheet, regenerated from the model (structural edits); a paged sheet is read page by page */
  private async *allRows(): AsyncGenerator<string> {
    const d = this.d
    let last = Math.max(d.rows.length - 1, d.maxRow)
    for (const r of d.rowAttrs.keys()) if (r > last) last = r
    const size = d.pages?.size ?? Infinity
    let chunk = ''
    for (let r = 0; r <= last; r++) {
      if (d.pages && r % size === 0) await d.pages.ensure(r, r + size - 1)
      const row = d.rows[r]
      const attrs = this.rowAttrXml(r)
      if (!row?.length && !attrs) continue
      let cells = ''
      if (row) {
        const cols: number[] = []
        for (let k = 0; k < row.length; k += 4) cols.push(row[k] as number)
        for (const c of cols.sort((a, b) => a - b)) cells += cellXml(d, r, c, this.P, this.wb)
      }
      chunk += `<${this.P}row r="${r + 1}"${attrs}>${cells}</${this.P}row>`
      if (chunk.length > 1 << 16) {
        yield chunk
        chunk = ''
      }
    }
    if (chunk) yield chunk
  }

  private colsXml(): string {
    const P = this.P
    const cols = [...this.d.colInfo].sort((a, b) => a.min - b.min)
    if (!cols.length) return ''
    const width = (c: ColInfo) => +((c.w || c.prevW || this.d.defaultColW) / 7).toFixed(4)
    // Neighbours written alike are one `<col>`: the file says what the columns are, not how the list was cut by the edits
    // that made it (two replicas that reach the same columns by edits applied in another order, or rolled back and
    // applied again, write the same bytes).
    const runs: { min: number; max: number; body: string }[] = []
    for (const c of cols) {
      const body = ` width="${width(c)}" customWidth="1"${c.w ? '' : ' hidden="1"'}${attrsXml(c.x)}`
      const last = runs[runs.length - 1]
      if (last && last.max + 1 === c.min && last.body === body) last.max = c.max
      else runs.push({ min: c.min, max: c.max, body })
    }
    return `<${P}cols>${runs.map((c) => `<${P}col min="${c.min + 1}" max="${c.max + 1}"${c.body}/>`).join('')}</${P}cols>`
  }

  /** the rows / columns that moved in the other sheets: what this sheet's formulas read of them follows */
  private foreignShifts(): ForeignShift[] {
    const out: ForeignShift[] = []
    for (const s of this.wb.sheets) {
      const x = this.wb.sheetsData.get(s.index)
      if (x && x !== this.d) for (const shift of x.shifts) out.push({ sheet: s.name, shift })
    }
    return out
  }

  private headFix(head: string): string {
    const d = this.d
    const P = this.P
    let h = head
    if (d.dirtyCols || d.structural) {
      const re = new RegExp(`<${P}cols\\b[\\s\\S]*?<\\/${P}cols>|<${P}cols\\s*\\/>`)
      h = re.test(h) ? h.replace(re, this.colsXml()) : h + this.colsXml()
    }
    if (d.dirtyView || d.structural) {
      const { rows, cols } = d.frozen
      const pane = rows || cols
        ? `<${P}pane${cols ? ` xSplit="${cols}"` : ''}${rows ? ` ySplit="${rows}"` : ''} topLeftCell="${colName(cols)}${rows + 1}" activePane="${rows && cols ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight'}" state="frozen"/>`
        : ''
      const re = new RegExp(`<${P}sheetViews>[\\s\\S]*?<\\/${P}sheetViews>`)
      const m = re.exec(h)
      if (m) {
        const nodes = parseRaw(m[0])
        const view = kidOf(rootEl(nodes), 'sheetView')
        if (view) {
          // Only what the edit changed: the panes and selections of the view stay as the file has them, except where the
          // frozen panes are now other than the file's (a split pane that is not frozen, with the selection of each of
          // its panes, is the user's view and is not ours to take away).
          const old = kidOf(view, 'pane')
          const frozen = (n: RNode | undefined) => !!n && /^frozen/.test(getAttr(n, 'state') ?? '')
          const was = frozen(old) ? { rows: Number(getAttr(old!, 'ySplit') ?? 0) || 0, cols: Number(getAttr(old!, 'xSplit') ?? 0) || 0 } : { rows: 0, cols: 0 }
          if (was.rows !== rows || was.cols !== cols) {
            // (a selection that names a pane names one of the panes that were: with the panes changed it names none)
            const named = (c: RChild) => isNode(c) && local(c.q) === 'selection' && getAttr(c, 'pane') !== undefined && getAttr(c, 'pane') !== 'topLeft'
            const at = old ? view.c.indexOf(old) : 0
            // (a pane that is split, not frozen, goes only where a frozen one takes its place)
            if (old && (frozen(old) || pane)) view.c.splice(at, 1)
            view.c = view.c.filter((c) => !named(c))
            if (pane) view.c.splice(Math.min(at, view.c.length), 0, pane)
          }
          // (said first, wherever the file says it: where a view made here has it, below. A copy that wrote the view
          // anew and one that read it from a file written since then spell it alike.)
          setAttr(view, 'showGridLines', undefined)
          if (!d.gridLines) view.a = ` showGridLines="0"${/^\s/.test(view.a) || !view.a ? '' : ' '}${view.a}`
          view.self = view.c.length === 0
          // views that say nothing any more (the pane that was frozen here is not, the grid lines show) are not
          // written, as they are not for a sheet that never had any: the sheet is what it shows, whichever file it
          // was read from
          const now = serialize(nodes)
          h = h.replace(m[0], now === `<${P}sheetViews><${P}sheetView workbookViewId="0"/></${P}sheetViews>` ? '' : now)
        }
      } else if (pane || !d.gridLines) {
        // (written as a view read again from the file is: an empty one closes itself)
        const open = `<${P}sheetView${d.gridLines ? '' : ' showGridLines="0"'} workbookViewId="0"`
        const block = `<${P}sheetViews>${pane ? `${open}>${pane}</${P}sheetView>` : `${open}/>`}</${P}sheetViews>`
        const at = h.search(new RegExp(`<${P}(sheetFormatPr|cols)\\b`))
        h = at >= 0 ? h.slice(0, at) + block + h.slice(at) : h + block
      }
    }
    if (d.structural) {
      h = h.replace(new RegExp(`<${P}dimension\\b[^>]*\\/>`), `<${P}dimension ref="A1:${colName(Math.max(0, d.maxCol))}${Math.max(1, d.maxRow + 1)}"/>`)
    }
    return h
  }

  private tailFix(tail: string): string {
    const d = this.d
    // filters, links, validations, conditional formats: with the rows / columns that moved, the sheets that were renamed
    const source = tail
    tail = followSheetTail(tail, d.shifts, d.renames, this.sheetName, this.foreignShifts())
    if (d.dirtyFilter) tail = this.filterFix(tail)
    if (d.dirtyValidations) tail = this.validationsFix(tail, source)
    if (!d.dirtyMerges && !d.structural) return tail
    const P = this.P
    // in the sheet's order, not in the order they were made: two replicas that merged in another order (or rolled a
    // merge back and made it again) write the same list (merges do not overlap: the order is total)
    const ms = [...d.merges].sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0)
    const xml = ms.length ? `<${P}mergeCells count="${ms.length}">${ms.map((m) => `<${P}mergeCell ref="${colName(m.c0)}${m.r0 + 1}:${colName(m.c1)}${m.r1 + 1}"/>`).join('')}</${P}mergeCells>` : ''
    const re = new RegExp(`<${P}mergeCells\\b[\\s\\S]*?<\\/${P}mergeCells>|<${P}mergeCells\\b[^>]*\\/>`)
    if (re.test(tail)) return tail.replace(re, xml)
    // after the elements that precede mergeCells in the schema
    const at = tailAfter(tail, 'sheetCalcPr|sheetProtection|protectedRanges|scenarios|autoFilter|sortState|dataConsolidate|customSheetViews')
    return tail.slice(0, at) + xml + tail.slice(at)
  }

  /**
   * The sheet's <autoFilter> as the model has it: its cells, a <filterColumn> per criterion. A criterion kept as read
   * is the element of the file, at the column it is at now; what else the file's element holds (its sort state)
   * stays while the filter is over the same cells.
   */
  private filterFix(tail: string): string {
    const d = this.d
    // the sheet's own filter: the one before the custom views (each has a filter of its own)
    const views = tail.search(/<(?:[\w.-]+:)?customSheetViews\b/)
    const m = /<([\w.-]+:)?autoFilter\b((?:[^>"']|"[^"]*"|'[^']*')*?)(?:\/>|>([\s\S]*?)<\/\1autoFilter>)/.exec(tail)
    const had = m && (views < 0 || m.index < views) ? m : null
    let xml = ''
    const f = d.filter
    if (f) {
      const P = had ? (had[1] ?? '') : this.P
      const ref = `${colName(f.c0)}${f.r0 + 1}:${colName(f.c1)}${f.r1 + 1}`
      const was = had ? /\sref=(?:"([^"]*)"|'([^']*)')/.exec(had[2]) : null
      const attrs = had ? had[2].replace(/\sref=(?:"[^"]*"|'[^']*')/, '').trimEnd() : ''
      const kept = new Map<number, string>()
      const column = new RegExp(`<${P}filterColumn\\b((?:[^>"']|"[^"]*"|'[^']*')*?)(?:\\/>|>[\\s\\S]*?<\\/${P}filterColumn>)`, 'g')
      const rest = (had?.[3] ?? '').replace(column, (el: string, a: string) => {
        const id = /\scolId=["'](\d+)["']/.exec(a)
        if (id) kept.set(Number(id[1]), el)
        return ''
      })
      const cols = [...d.filterCols]
        .sort((a, b) => a[0] - b[0])
        .map(([c, crit]) => {
          const id = c - f.c0
          if ('kept' in crit) return (kept.get(crit.kept) ?? '').replace(/(\scolId=)(["'])\d+\2/, `$1"${id}"`)
          const vals = crit.shown.filter((v) => v !== '').map((v) => `<${P}filter val="${escAttr(v)}"/>`)
          return `<${P}filterColumn colId="${id}"><${P}filters${vals.length < crit.shown.length ? ' blank="1"' : ''}>${vals.join('')}</${P}filters></${P}filterColumn>`
        })
        .join('')
      // (a filter put over other cells is another filter: the sort state of the one before is not its own)
      const inner = cols + ((was?.[1] ?? was?.[2] ?? '').replace(/\$/g, '') === ref ? rest.trim() : '')
      xml = inner ? `<${P}autoFilter ref="${ref}"${attrs}>${inner}</${P}autoFilter>` : `<${P}autoFilter ref="${ref}"${attrs}/>`
    }
    if (had) return tail.slice(0, had.index) + xml + tail.slice(had.index + had[0].length)
    if (!xml) return tail
    const at = tailAfter(tail, 'sheetCalcPr|sheetProtection|protectedRanges|scenarios')
    return tail.slice(0, at) + xml + tail.slice(at)
  }

  /**
   * The sheet's <dataValidations> as the model has them, in the place of those of `tail`. `source`: the tail as the file
   * has it, whose elements the rules that were read keep. (The ones a newer Excel keeps in the extension list are not
   * read: they stay as they are.)
   */
  private validationsFix(tail: string, source: string): string {
    const find = (xml: string) => {
      const at = tailAfter(xml, 'sheetCalcPr|sheetProtection|protectedRanges|scenarios|autoFilter|sortState|dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting')
      return { at, text: /^\s*<([\w.-]+:)?dataValidations\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/\1dataValidations>)/.exec(xml.slice(at))?.[0] ?? '' }
    }
    const was = find(source).text
    const now = find(tail)
    const xml = validationsXml(this.d.validations, this.P, was ? rootEl(parseRaw(was)) : undefined, (n) => followNodes(n, this.d.shifts, this.d.renames, this.sheetName, this.foreignShifts()))
    return tail.slice(0, now.at) + xml + tail.slice(now.at + now.text.length)
  }

  /** feeds decoded text; returns what can be written so far */
  async push(text: string, final: boolean): Promise<string[]> {
    const s = this.buf + text
    this.buf = ''
    const out: string[] = []
    if (this.phase === 'tail') {
      this.tail += s
      if (final) out.push(this.tailFix(this.tail))
      return out
    }
    let i = 0
    if (this.phase === 'head') {
      const m = /<([\w.-]+:)?sheetData(\s[^>]*)?(\/?)>/.exec(s)
      if (!m) {
        if (final) out.push(this.headFix(s))
        else this.buf = s
        return out
      }
      this.P = m[1] ?? ''
      out.push(this.headFix(s.slice(0, m.index)))
      const end = m.index + m[0].length
      if (m[3] === '/') {
        out.push(`<${this.P}sheetData>`)
        if (this.d.structural) for await (const part of this.allRows()) out.push(part)
        else {
          let rows = ''
          while (this.next < this.rows.length) rows += this.newRow(this.rows[this.next++])
          out.push(rows)
        }
        out.push(`</${this.P}sheetData>`)
        this.phase = 'tail'
        return [...out, ...(await this.push(s.slice(end), final))]
      }
      out.push(m[0])
      i = end
      this.phase = this.d.structural ? 'skip' : 'data'
    }
    const dataClose = `</${this.P}sheetData>`
    if (this.phase === 'skip') {
      const dc = s.indexOf(dataClose, i)
      if (dc < 0) {
        this.buf = s.slice(Math.max(i, s.length - dataClose.length))
        return out
      }
      for await (const part of this.allRows()) out.push(part)
      out.push(dataClose)
      this.phase = 'tail'
      return [...out, ...(await this.push(s.slice(dc + dataClose.length), final))]
    }
    const rowOpen = `<${this.P}row`
    let chunk = ''
    let dc = s.indexOf(dataClose, i)
    while (i < s.length) {
      const ro = s.indexOf(rowOpen, i)
      if (dc >= 0 && dc < i) dc = s.indexOf(dataClose, i)
      if (dc >= 0 && (ro < 0 || dc < ro)) {
        chunk += s.slice(i, dc) + this.before(Infinity) + dataClose
        out.push(chunk)
        this.phase = 'tail'
        return [...out, ...(await this.push(s.slice(dc + dataClose.length), final))]
      }
      if (ro < 0) break
      const gt = s.indexOf('>', ro)
      if (gt < 0) {
        chunk += s.slice(i, ro)
        i = ro
        break
      }
      const tag = s.slice(ro, gt + 1)
      const after = tag.charCodeAt(rowOpen.length)
      if (after !== 32 && after !== 62 && after !== 47 && after !== 9 && after !== 10 && after !== 13) {
        chunk += s.slice(i, gt + 1)
        i = gt + 1
        continue
      }
      const m = /\sr="(\d+)"/.exec(tag)
      const r = m ? Number(m[1]) - 1 : this.lastRow + 1
      this.lastRow = r
      const self = tag.endsWith('/>')
      let end: number
      if (self) end = gt + 1
      else {
        const ce = s.indexOf(`</${this.P}row>`, gt)
        if (ce < 0) {
          chunk += s.slice(i, ro)
          i = ro
          this.lastRow = r - 1
          break
        }
        end = ce + this.P.length + 6
      }
      chunk += s.slice(i, ro) + this.before(r)
      if (this.next < this.rows.length && this.rows[this.next] === r) {
        this.next++
        chunk += this.patchRow(s.slice(ro, end), r)
      } else chunk += s.slice(ro, end)
      i = end
    }
    out.push(chunk)
    this.buf = s.slice(i)
    if (final) out.push(this.buf)
    return out
  }

  private patchRow(xml: string, r: number): string {
    const nodes = parseRaw(xml)
    const row = rootEl(nodes)
    if (!row) return xml
    const P = prefixOf(row.q)
    setAttr(row, 'spans', undefined)
    if (this.d.dirtyRows.has(r)) {
      const a = this.d.rowAttrs.get(r)
      setAttr(row, 'ht', a?.ht !== undefined ? String(a.ht) : undefined)
      setAttr(row, 'customHeight', a?.ht !== undefined && !a.auto ? '1' : undefined)
      setAttr(row, 'hidden', a?.hidden ? '1' : undefined)
      // (the format of the row itself, when it has one)
      if (a?.x?.s !== undefined) {
        setAttr(row, 's', a.x.s)
        setAttr(row, 'customFormat', a.x.customFormat)
      }
    }
    if (this.d.rewrite.has(r)) {
      // its cells moved as wholes: every cell is written from the model, what else the row holds stays
      const cells = this.modelCols(r).map((c) => cellXml(this.d, r, c, P, this.wb)).join('')
      row.c = row.c.filter((n) => !(isNode(n) && local(n.q) === 'c'))
      if (cells) row.c.unshift(cells)
      // (written as a row made here is, `newRow`: with an end tag also when it holds no cell)
      row.self = false
      return bare(row) ? '' : serialize(nodes)
    }
    const cols = [...(this.rowCols.get(r) ?? [])].sort((a, b) => a - b)
    // index existing cells by column (the cell read last of a column is the cell, as the reader has it)
    const pos = new Map<number, number>()
    let prev = -1
    let unordered = false
    row.c.forEach((n, i) => {
      if (!isNode(n) || local(n.q) !== 'c') return
      const ref = getAttr(n, 'r')
      const c = ref ? parseRef(ref)[1] : prev + 1
      if (c <= prev) unordered = true
      prev = Math.max(prev, c)
      pos.set(c, i)
    })
    const replacements = new Map<number, RChild>()
    const inserts: { c: number; node: string }[] = []
    for (const c of cols) {
      const key = r * MAX_COL + c
      const at = pos.get(c)
      if (this.d.edited.has(key)) {
        const xml = cellXml(this.d, r, c, P, this.wb)
        if (at !== undefined) replacements.set(at, xml)
        else if (xml) inserts.push({ c, node: xml })
      } else if (at !== undefined) {
        const cell = row.c[at] as RNode
        const f = kidOf(cell, 'f')
        if (f && this.fix.has(key)) {
          f.a = ''
          f.c = [escText(this.fix.get(key)!)]
          f.self = false
        }
        if (this.computed(key)) revalue(cell, getEntry(this.d, r, c), P, this.wb)
      } else if (this.computed(key)) {
        // a cell an array formula fills that the file did not have
        const xml = cellXml(this.d, r, c, P, this.wb)
        if (xml) inserts.push({ c, node: xml })
      }
    }
    for (const [i, x] of replacements) row.c[i] = x
    if (unordered) {
      // The file has the cells of this row out of column order, or a column twice (this engine wrote such rows before
      // 0.15.0): the row is written in order, each cell once, with the new ones in their place.
      const cells: [number, RChild][] = [...pos].map(([c, i]) => [c, row.c[i]])
      for (const ins of inserts) cells.push([ins.c, ins.node])
      row.c = cells.sort((a, b) => a[0] - b[0]).map((x) => x[1])
      row.self = false
      return bare(row) ? '' : serialize(nodes)
    }
    if (inserts.length) {
      // place new cells before the first existing cell with a greater column, in column order (cells out of order are not a workbook)
      const ordered = [...pos.entries()].sort((a, b) => a[0] - b[0])
      for (const ins of inserts) {
        const after = ordered.find(([c]) => c > ins.c)
        const idx = after ? after[1] : row.c.length
        row.c.splice(idx, 0, ins.node)
        for (const o of ordered) if (o[1] >= idx) o[1]++
      }
      row.self = false
    }
    return bare(row) ? '' : serialize(nodes)
  }
}

/**
 * A row that holds nothing and says nothing (its last cell went, it has no height, no format of its own): it is not
 * written, as a row the file never had is not (`newRow`). The sheet is then what its cells are, whichever file it
 * was read from: one that had the row with a cell in it, or one that had no such row. (A row that does not say its
 * number stays: the rows after it may count from it.)
 */
const bare = (row: RNode) => row.c.every((c) => !isNode(c) && !c.trim()) && /^\s*r="\d+"\s*$/.test(row.a)

const localName = (q: string) => q.slice(q.indexOf(':') + 1)

const escRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
