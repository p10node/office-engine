import { OpcPackage, relOfType, type Rels } from '../opc'
import { bandsOf, type Band } from './areas'
import { CONVERTED } from '../ooxml'
import { readXlsxComments, XlsxComments } from './comments'
import { readDateOrder } from './date-order'
import type { RefChange } from './follow'
import type { LoadReport, RowPages, SheetLoader, RowSink } from './import'
import { measureOf, type Measure } from './anchors'
import { fitQueryTables } from './fit-parts'
import { attrsOf, CELL_KEEP, FORMULA_KEEP, givesValue, openTag, type CellXtra, VALUE_FORMULA, XtraMap, xtraOf } from './cellxtra'
import { escText } from '../raw'
import { encoderOf, type Encoder } from '../textfile'
import { ofDateColumn, withTime } from '../date-columns'
import { everyDigit, plainDialect, separated, separatorCheck, topLines, writeField, type FormReader, type TextDialect } from './dialect'
import { comparable, searcher } from '../find'
import { percentText } from '../number-input'
import { parseTheme, type Theme } from '../theme'
import { Calc } from './calc'
import { readExternalLinks, type ExternalSheet } from './external'
import { desc, kid, kids, parseXml, parseXmlStream, SaxParser, type Attrs, type SaxHandler, type XEl, xmlEncoding } from '../xml'
import { joined, readable, ZIP_LIMITS } from '../limits'
import { customIndexed, sheetColor } from '../color'
import { criterionTest } from './criteria'
import { groupsOf, levelOf, shutRows, type OutlineLine, type SheetOutline } from './outline'
import { dateOf, elapsedFormat, formatText, formatValue, isDateFormat, isPercentFormat, readAsShown, replacedNumber, roundAsShown, shownBefore, signsOf, spaced, type Formatted, type ShownSigns } from './numfmt'
import { parseSheetStyles, type SheetStyles } from './styles'
import { checkboxComplements } from './checkbox'
import { quoteSheet, THIS_BOOK } from './formula/refs'
import type { Book } from './formula/excel'
import { expandShared, formulaAt } from './structure'
import { panesRead } from './panes'
import { filteredRow, inRuns } from './filtered'
import { EditRanges, unlockedCells } from './unlocked'
import { stripFunctionPrefixes, supportedFunctions, wholeColumns, withFunctionPrefixes, type LocalName, type PivotInfo, type TableInfo } from './formula'
import { readPivots } from './pivot'
import { hrefsIn, linksAt, readPlaces } from './links'
import { cellValidation, formulaFor, IN_EXT, literalList, MAX_VALIDATIONS, parseSqref, validationAt, type DataValidation } from './validation'
import { isoToSerial } from './formula/dates'
import { settled } from './formula/values'
import type { Shift } from './follow'
import type { PageRaw } from './pagesetup'
import { MarkFlags, MarkSet, type MarkHolder, type MarkTracker } from './marks'
import { watchDataTables } from './datatable'
import { joinCols } from './layout'
import { columnPx, defaultColumnPx, DIGIT_PX } from './digits'
import { MAX_COL, MAX_ROWS, MAX_TEXT_ROWS, MAX_COL_WIDTH, MAX_ROW_HEIGHT_PT, ooxmlCapped, ooxmlInt, ooxmlNumber } from './limits'
import { fontRowHeight, rowKeepsHeight } from './rowfit'
import { addLooks, mayHaveRules } from './condfmt'
import { addTableLooks } from './table-look'
import { totalsFor, type TotalAt } from './totals'
import type { TableEnd } from './types'
import type { TailOf } from './follow'
import { dateGroup, limits, type Criterion } from './criteria'
import type { BlockOut, BookName, CellDetail, CellOut, ColInfo, FindMatch, FindOptions, FindPart, FindResult, FrozenPanes, Merge, Range, RangeStats, RowAttrs, RowOut, CondRun, SheetFilter, ChartSheetInfo, SheetInfo, SheetProgress, TextRun, WorkbookMeta, CellText, UnlockedRows } from './types'

/** the most rows of a sheet read by pages that the status bar's figures read at once (the rest is said to be left out) */
export const STATS_PAGED_ROWS = 4_000_000

/** the last row of a range: a whole column runs on to the end of a sheet read from a text file longer than Excel's */
export const lastRowOf = (g: { r0: number; r1: number }): number => (wholeColumns(g) ? Infinity : g.r1)

export const T_NUM = 0
export const T_SST = 1
export const T_STR = 2
export const T_BOOL = 3
export const T_ERR = 4
export const T_DATE = 5
export const T_EMPTY = 6

export { MAX_COL, MAX_ROWS, MAX_TEXT_ROWS } from './limits'

/** text of a cell or a formula as the file has it (ST_Xstring, ECMA-376 §22.4.2.4): `_x000D_` is a return. Written by `xText` */
export const decodeX = (s: string) => (s.indexOf('_x') >= 0 ? s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16))) : s)

export function colIndex(letters: string): number {
  let c = 0
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i)
    if (code < 65) break
    c = c * 26 + ((code & ~32) - 64)
  }
  return c - 1
}

export function colName(c: number): string {
  let s = ''
  c++
  while (c > 0) {
    const m = (c - 1) % 26
    s = String.fromCharCode(65 + m) + s
    c = Math.floor((c - 1) / 26)
  }
  return s
}

export function parseRef(ref: string): [number, number] {
  let i = 0
  while (i < ref.length && ref.charCodeAt(i) >= 65) i++
  return [Number(ref.slice(i)) - 1, colIndex(ref.slice(0, i))]
}

export function parseRange(ref: string): Merge | undefined {
  const [a, b] = ref.replace(/\$/g, '').split(':')
  if (!a) return undefined
  const [r0, c0] = parseRef(a)
  const [r1, c1] = b ? parseRef(b) : [r0, c0]
  return { r0, c0, r1, c1 }
}

/** Validate file coordinates here, without restricting parseRef/parseRange used by CSV and editing. */
function worksheetRef(ref: string): [number, number] | undefined {
  // (a row number may come with leading zeros: A02)
  if (!/^\$?[A-Z]{1,3}\$?0*[1-9][0-9]{0,6}$/.test(ref)) return undefined
  const [r, c] = parseRef(ref.replace(/\$/g, ''))
  return r < MAX_ROWS && c < MAX_COL ? [r, c] : undefined
}

/** index in a row's entries (column, type, value, style: four slots each, by column) of the first at column `c` or after */
export function colAt(row: unknown[], c: number): number {
  // (the first cells of a row are the ones read most)
  if (!row.length || (row[0] as number) >= c) return 0
  let lo = 0
  let hi = row.length >> 2
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if ((row[mid << 2] as number) < c) lo = mid + 1
    else hi = mid
  }
  return lo << 2
}

/**
 * Row `r` of a sheet, to change in place: a row a snapshot holds (`SheetData.held`) is copied first, so that what
 * the snapshot was taken of stays as it was.
 */
export function ownRow(d: SheetData, r: number): unknown[] | undefined {
  const row = d.rows[r]
  if (!row || !d.held?.has(row)) return row
  const own = row.slice()
  d.rows[r] = own
  return own
}

/**
 * The criterion of a filter column. `shown`: the values (as the cells show them, '' for blank cells) whose rows are
 * shown. `kept`: a criterion of a kind that is not set here (custom, top 10, dynamic, color, icon, dates by group), by
 * the `colId` its element has in the file: it is written back as read. `test`: what it asks of a cell, where that can
 * be told (not of a color or an icon). `bare`: that element holds no criterion (it only hides the column's button).
 */
export type FilterCol = { shown: string[] } | { kept: number; bare?: boolean; test?: Criterion }

/** what has been read of a `<filterColumn>` */
interface FilterRead {
  id: number
  shown: string[]
  blank: boolean
  any: boolean
  other: boolean
  test?: Criterion
  dates?: (number[] | undefined)[]
}

const filterRead = (id: number): FilterRead => ({ id, shown: [], blank: false, any: false, other: false })

/** takes in an element of a `<filterColumn>`; true when it holds nothing more that is read */
function readCriterion(f: FilterRead, name: string, a: Record<string, string>): boolean {
  switch (name) {
    case 'filters':
      f.any = true
      if (a.blank === '1' || a.blank === 'true') f.blank = true
      return false
    case 'filter':
      if (a.val !== undefined) f.shown.push(a.val)
      return true
    // criteria that are not set here: their column keeps them as they are in the file
    case 'dateGroupItem':
      f.any = f.other = true
      ;(f.dates ??= []).push(dateGroup(a))
      return true
    case 'customFilters':
      f.any = f.other = true
      f.test = { custom: [], and: a.and === '1' || a.and === 'true' }
      return false
    case 'customFilter':
      if (f.test && 'custom' in f.test) f.test.custom.push({ op: a.operator ?? 'equal', val: a.val ?? '' })
      return true
    case 'top10':
    case 'dynamicFilter':
    case 'colorFilter':
    case 'iconFilter':
      f.any = f.other = true
      // (what a color or an icon asks is not looked at)
      if (name === 'top10' || name === 'dynamicFilter') f.test = limits(name, a)
      return true
  }
  return false
}

function filterColOf(f: FilterRead): FilterCol {
  const values = f.blank ? [...f.shown, ''] : f.shown
  // (a group of dates that cannot be read: nothing is known of the others either)
  const test: Criterion | undefined = !f.dates ? (f.test && 'custom' in f.test && !f.test.custom.length ? undefined : f.test) : f.dates.every((x) => !!x) ? { dates: f.dates as number[][], shown: values } : undefined
  return f.other ? { kept: f.id, ...(test ? { test } : {}) } : f.any ? { shown: values } : { kept: f.id, bare: true }
}

/** the criteria of the filter of a table part (its root `t`), by the sheet's columns; `f`: the cells it filters */
function tableCriteria(t: XEl, f: Merge): Map<number, FilterCol> {
  const out = new Map<number, FilterCol>()
  for (const col of kids(kid(t, 'autoFilter'), 'filterColumn')) {
    const id = ooxmlInt(col.a.colId, 0, MAX_COL - 1)
    if (id === undefined || f.c0 + id > f.c1) continue
    const read = filterRead(id)
    const walk = (e: XEl) => {
      for (const c of e.c) {
        if (typeof c === 'string') continue
        if (!readCriterion(read, c.n, c.a)) walk(c)
      }
    }
    walk(col)
    out.set(f.c0 + id, filterColOf(read))
  }
  return out
}

/** the filter of a sheet as the view shows it: its cells, the columns with a criterion */
export function sheetFilter(d: SheetData): SheetFilter | null {
  if (!d.filter) return null
  const cols: number[] = []
  for (const [c, f] of d.filterCols) if (!('bare' in f && f.bare)) cols.push(c)
  return { range: { ...d.filter }, cols: cols.sort((a, b) => a - b) }
}

/** the save marks of a sheet that are flags (bits of `SheetData.marks`) */
const F = { structural: 1, dirtyCols: 2, dirtyMerges: 4, dirtyView: 8, dirtyFilter: 16, formulaChanged: 32, dirtyValidations: 64 } as const

/**
 * Notes a write into the cells of column `c` (none: any of the sheet's), so that what was found over a range of them
 * (conditional formats) is found anew.
 */
export function wrote(d: SheetData, c?: number) {
  if (c === undefined) d.reshaped = ++d.writes
  else d.written.set(c, ++d.writes)
}

/**
 * A sheet read from its file by pages: a cell that has its column's format has the one the column has now. The cells
 * of the file are not kept (they are read again) and have no format of their own, so a whole column is formatted by
 * the column's format alone, whatever its length. `rows`: those to bring from the columns `before` to `after`.
 */
export function followColumns(rows: (unknown[] | undefined)[], before: ColInfo[], after: ColInfo[]): void {
  eachFollowing(rows, before, after, (row, k, to) => (row[k + 3] = to))
}

/** the same cells, by key, each with its format before and after: nothing is changed */
export function followingCells(rows: (unknown[] | undefined)[], before: ColInfo[], after: ColInfo[]): { keys: Float64Array; before: Int32Array; after: Int32Array } {
  const [keys, was, is]: number[][] = [[], [], []]
  eachFollowing(rows, before, after, (row, k, to, r) => {
    if (row[k + 3] === to) return
    keys.push(r * MAX_COL + (row[k] as number))
    was.push(row[k + 3] as number)
    is.push(to)
  })
  return { keys: Float64Array.from(keys), before: Int32Array.from(was), after: Int32Array.from(is) }
}

function eachFollowing(rows: (unknown[] | undefined)[], before: ColInfo[], after: ColInfo[], each: (row: unknown[], k: number, to: number, r: number) => void): void {
  if (![...before, ...after].some((ci) => ci.x?.style)) return
  const styles = (cols: ColInfo[]) => {
    const memo = new Map<number, number>()
    return (c: number) => {
      let st = memo.get(c)
      if (st === undefined) memo.set(c, (st = Number(cols.find((ci) => ci.min <= c && c <= ci.max)?.x?.style ?? 0) || 0))
      return st
    }
  }
  const was = styles(before)
  const is = styles(after)
  rows.forEach((row, r) => {
    if (row) for (let k = 0; k < row.length; k += 4) if (row[k + 3] === was(row[k] as number)) each(row, k, is(row[k] as number), r)
  })
}

/** what the rows of a sheet say of themselves, with a count of the changes: what is found over all of them is kept by it */
export class RowAttrMap extends Map<number, RowAttrs> {
  // (declared only: `Map`'s constructor already calls `set`)
  declare rev?: number
  override set(r: number, a: RowAttrs): this {
    this.rev = (this.rev ?? 0) + 1
    return super.set(r, a)
  }
  override delete(r: number): boolean {
    this.rev = (this.rev ?? 0) + 1
    return super.delete(r)
  }
  override clear() {
    this.rev = (this.rev ?? 0) + 1
    super.clear()
  }
}

/**
 * The values of a filter as a file names them, with what the cells of its column (`text`) show now for a number that is
 * less than 0 and shows as zero (`zeros`, see `shownCol`): up to 0.24.0 that had a minus (`-0`, `-0 m2`), and is named
 * so in the files saved then. Not where cells show it with the minus still, as with the format `0;-0`.
 *
 * So too for what a cell showed otherwise then (`before`: what that was, and what the cells show now): `3` for -3 in
 * `0;@`, `1E-05` for 0.00001. Not where another cell shows 3: the file does not say which of the two was meant.
 */
export function withZeros(shown: string[], text: string[], zeros: Set<string>, before?: Map<string, Set<string>>): string[] {
  if (!zeros.size && !before?.size) return shown
  const now = new Set(text)
  const more = (v: string) => (now.has(v) ? [] : [...(v[0] === '-' && zeros.has(v.slice(1)) ? [v.slice(1)] : []), ...(before?.get(v) ?? [])])
  return [...new Set(shown.flatMap((v) => [v, ...more(v)]))]
}

/**
 * Whether a row's entry says anything of the row, so that it is kept: the one answer for all that takes something out
 * of an entry. (Under `zeroHeight` an entry that only says the row is shown says much: without it the row is hidden.)
 */
export const rowSays = (a: RowAttrs): boolean => a.ht !== undefined || !!a.hidden || !!a.kept || !!a.shown || !!a.x

export class SheetData implements MarkHolder {
  /** `digit`: px of a digit of the workbook's font, the unit of its widths (`digits.ts`) */
  constructor(readonly digit = DIGIT_PX) {
    this.defaultColW = defaultColumnPx(digit)
  }
  /** the sheet's numbers came from a text file (opened or imported): an export writes them with every digit, as the file had them. A formula's result has 15 */
  fromText?: boolean
  /** of a workbook computed with "precision as displayed": the number a cell of style `style` holds for `v` */
  asShown?: (v: number, style: number) => number
  /** how the fields of the text file it is being read from are read (`RowSink.read`) */
  read?: RowSink['read']
  /** the form of the text file its rows were read from: a download as the same kind of file is written in it */
  form?: FormReader
  /** a count of the writes into cells (`wrote`): the last one of each column, and of the sheet as a whole */
  writes = 0
  readonly written = new Map<number, number>()
  reshaped = 0
  /** the sheet's XML has conditional formats, or extensions, which may hold some */
  ruled = false
  /** while collaborating: what is told of the save marks set on this sheet (see `MarkTracker`) */
  log?: MarkTracker
  /** the save marks that are flags (see the accessors below) */
  private marks = new MarkFlags(this)
  /** shared formula groups: si → master cell key + formula text */
  shared = new Map<number, { master: number; text: string }>()
  /** dependent cell key → shared formula si */
  depOf = new Map<number, number>()
  /** array formulas: first cell key → the cells the formula fills. One only while that cell has a formula. */
  arrays = new Map<number, Merge>()
  /**
   * The formulas that are dynamic arrays (by cell key): computed without implicit intersection, their values spill
   * over the cells next to them, as many as they give (`arrays` has the cells of each as it is now).
   */
  dynamic = new Set<number>()
  /** the cells of the sheet's filter (header row included): the rows hidden in it are filtered out */
  filter?: Merge
  /** the criteria of the filter's columns, by column of the sheet */
  filterCols = new Map<number, FilterCol>()
  /** the filter changed, or moved with rows / columns: its element is written from the model */
  get dirtyFilter() {
    return this.marks.has(F.dirtyFilter)
  }
  set dirtyFilter(v: boolean) {
    this.marks.set(F.dirtyFilter, v)
  }
  /** edited cell keys (r * MAX_COL + c) */
  edited = new MarkSet(this)
  /** what cells of the file hold that the model has no place for (rich value metadata, runs of inline text, data tables…), by cell key: see `CellXtra` */
  xtra: Map<number, CellXtra> = new XtraMap()
  /** of a sheet with a drawing: the sizes the corners of its anchors are written for (see `anchors.ts`) */
  measure?: Measure
  /** row heights in pt / hidden flags (from the file or the editor) */
  rowAttrs = new RowAttrMap()
  /**
   * px of the rows grown for a large font when the file was read (they say no height there): where the rows after them
   * are until their own cells are read, which the views fit them to (`rowfit.ts`)
   */
  autoRowH = new Map<number, number>()
  /** attributes of <sheetProtection> when the sheet is protected (`sheet="1"`) */
  protection?: Record<string, string>
  /** the ranges everyone may edit though the sheet is protected, as the file has them: see `EditRanges` */
  editRanges: string[] = []
  /** whole-sheet rewrite needed (rows/cols inserted or deleted) */
  get structural() {
    return this.marks.has(F.structural)
  }
  set structural(v: boolean) {
    this.marks.set(F.structural, v)
  }
  /** sections to regenerate on save */
  get dirtyCols() {
    return this.marks.has(F.dirtyCols)
  }
  set dirtyCols(v: boolean) {
    this.marks.set(F.dirtyCols, v)
  }
  get dirtyMerges() {
    return this.marks.has(F.dirtyMerges)
  }
  set dirtyMerges(v: boolean) {
    this.marks.set(F.dirtyMerges, v)
  }
  get dirtyView() {
    return this.marks.has(F.dirtyView)
  }
  set dirtyView(v: boolean) {
    this.marks.set(F.dirtyView, v)
  }
  /** rows whose height/visibility changed */
  dirtyRows = new MarkSet(this)
  /** rows whose cells moved as wholes (a sort): written again from the model, every cell of them */
  rewrite = new MarkSet(this)
  /** formulas rewritten because another sheet changed */
  get formulaChanged() {
    return this.marks.has(F.formulaChanged)
  }
  set formulaChanged(v: boolean) {
    this.marks.set(F.formulaChanged, v)
  }
  /**
   * formula cells computed anew since the sheet was read (whether or not their value is another: see `Calc.noted`):
   * their value is written from the model when the workbook is saved
   */
  revalued = new MarkSet(this)
  /** the cells of the shared formulas have their own text in `formulas` (`expandShared`) */
  sharedExpanded = false
  /** rows / columns inserted and deleted since the sheet was read, in order: what points at its cells in its XML follows when it is written */
  shifts: Shift[] = []
  /** those told how far the sheet is read, while it is (`loadSheet`), and whether its header has been told */
  hearing: { emit: (p: SheetProgress) => void; onBytes?: (phase: string, loaded: number, total: number) => void }[] = []
  headed = false
  /** formula cells stored without a cached value (to compute after load) */
  uncached: number[] = []
  /** the same cells, for as long as the sheet is read: the file has no value for them, and a save that writes the sheet gives them the one known by then */
  valueless: number[] = []
  /** formula cells with no value anywhere: a function the engine does not have, and no value in the file (they show #NAME?) */
  uncomputed = new Set<number>()
  /** where the file has cells that say nothing and are not in `rows` (`<c r="F1"/>`): a save that writes only some cells keeps them (`dropsBlank`) */
  blank?: Merge
  /** its formulas were computed after it was read (a workbook that says to compute on load) */
  calculated = false
  /** it has formulas whose value is of the moment they are computed (TODAY, NOW, RAND): computed when the file is read, as Excel does */
  clock = false
  rows: (unknown[] | undefined)[] = []
  /** rows that snapshots (Undo of inserted / deleted rows and columns) hold as they are: see `ownRow` */
  held?: WeakSet<unknown[]>
  /** a sheet too large for memory: its rows are read from the file by pages, those in memory being in `rows` */
  pages?: RowPages
  maxRow = -1
  /** it has had more rows than Excel's (kept: rows deleted may leave it fewer, and Undo brings them back) */
  longer = false
  /**
   * No row of the sheet is at or past this one, for whatever names a row of it: operations, what a revert says and what
   * others send. Excel's, but for a sheet read from a longer text file.
   */
  get rowLimit(): number {
    return this.longer || this.maxRow >= MAX_ROWS ? MAX_TEXT_ROWS : MAX_ROWS
  }
  maxCol = -1
  formulas = new Map<number, string>()
  merges: Merge[] = []
  /**
   * The links the file gives its cells (`<hyperlink>`), as read: where each is now is where the changes made since
   * (`followLog`: rows and columns, moves, sorts, deleted sheets) put it, as in the XML when it is saved (`linksAfter`).
   */
  links: FileLink[] = []
  /** the data validations of the sheet (the rules for what may be typed in its cells), on the cells they are on now */
  validations: DataValidation[] = []
  /** a validation was set or taken away: their element is written from the model */
  get dirtyValidations() {
    return this.marks.has(F.dirtyValidations)
  }
  set dirtyValidations(v: boolean) {
    this.marks.set(F.dirtyValidations, v)
  }
  colInfo: ColInfo[] = []
  /** px of a column that has no width of its own */
  defaultColW: number
  defaultRowH = 20
  /** the default row height was set by hand (`<sheetFormatPr customHeight>`): rows are not fitted to wrapped text */
  customRowH = false
  /** `<sheetFormatPr zeroHeight>`: Excel hides the rows the file has no element for */
  zeroHeight = false
  /** whether row `r` is hidden; `a`: what is said of it, or would be */
  rowHidden(r: number, a: RowAttrs | null | undefined = this.rowAttrs.get(r)): boolean {
    return !!a?.hidden || (this.zeroHeight && !a?.shown)
  }
  /** makes row `r` one that is shown: what was noted of hiding it goes */
  showRow(r: number) {
    const cur = this.rowAttrs.get(r)
    if (!cur && !this.zeroHeight) return
    const { hidden: _h, kept: _k, fold: _f, ...rest } = cur ?? {}
    if (this.zeroHeight) rest.shown = true
    this.keepRow(r, rest)
  }
  /** keeps `a` as what is said of row `r`, or nothing where it says nothing (see `rowSays`) */
  keepRow(r: number, a: RowAttrs) {
    if (rowSays(a)) this.rowAttrs.set(r, a)
    else this.rowAttrs.delete(r)
  }
  /**
   * Shows every row from `first` on of a sheet that hides the rows its file does not list: the sheet no longer does,
   * and those above that did not show are marked hidden instead.
   */
  showFrom(first: number) {
    const above: number[] = []
    for (let r = 0; r < first; r++) if (this.rowHidden(r)) above.push(r)
    this.zeroHeight = false
    for (const [r, a] of this.rowAttrs) {
      const { shown: _, ...rest } = a
      if (r >= first) {
        delete rest.hidden
        delete rest.kept
        delete rest.fold
      }
      this.keepRow(r, rest)
      this.dirtyRows.add(r)
    }
    for (const r of above) {
      this.rowAttrs.set(r, { ...this.rowAttrs.get(r), hidden: true })
      this.dirtyRows.add(r)
    }
    this.dirtyView = true
  }
  frozen: FrozenPanes = { rows: 0, cols: 0 }
  gridLines = true
  /** the sheet's view shows each formula in place of its value (`showFormulas`) */
  showFormulas = false
  /** what else the sheet's view says: its zoom (1: 100%), whether zeros and the row and column headings are shown */
  zoom = 1
  /** `<tabColor>` as the sheet's part says it */
  tabColor?: Record<string, string>
  /** whether a group's summary row is below it, its summary column to the right (`<outlinePr>`) */
  summaryBelow = true
  summaryRight = true
  zeros = true
  headings = true
  /** the columns run from the right: column A is at the right (`rightToLeft`) */
  rtl = false
  /** the file's sheet says its tab is selected (taken from it when the sheet is hidden) */
  tabSelected?: boolean
  /** what the sheet says of how it is printed (page setup, margins, header and footer, manual breaks), as read */
  page?: PageRaw
  done = false
  error?: string
  loading?: Promise<void>
}

/** a `<hyperlink>` of a sheet: the cells it is on, its relationship (an address outside the file), a place in the workbook */
export interface FileLink {
  ref: string
  rid?: string
  location?: string
  tooltip?: string
}

/** a value of a list: as shown, as typed to enter it (the number behind a formatted one), that number, and whether it shows as a date */
/** the values of a list, as `listItems` reads them */
export interface ListRead {
  items: ListItem[]
  typed: boolean
  capped: boolean
}

/** what one caller keeps over the cells it asks `listHit` about */
export interface ListCache {
  typed: Map<string, Map<string, ListItem> | null>
  lines: Map<string, LineTexts>
  ranges: Map<string, ListRead>
}

export const listCache = (): ListCache => ({ typed: new Map(), lines: new Map(), ranges: new Map() })

interface LineTexts {
  /** the places (rows of a column, columns of a row) read so far */
  from: number
  to: number
  /** the places that show a text, and the text cells that hold it, by it in lower case */
  label: Map<string, number[]>
  shown: Map<string, number[]>
  held: Map<string, number[]>
  items: Map<number, ListItem>
}

export interface ListItem {
  text: string
  input: string
  num?: number
  date?: boolean
  /** `text` with the reader's signs, where those were asked for: what a dropdown lists (`text` is what is matched) */
  label?: string
  /** a cell that holds it as text */
  str?: boolean
}

/** links of a sheet past which the rest are not read (Excel keeps 65,530 at most) */
const MAX_LINKS = 100_000
/** what a <protectedRange> says of who may edit it: with one of these not everyone may, unasked */
const EDIT_LIMITS = ['password', 'algorithmName', 'hashValue', 'saltValue', 'securityDescriptor']

/** attributes of <row> / <col> the model does not edit but a rewrite of the element must keep; a row is written with them in this order */
export const ROW_KEEP = ['s', 'customFormat', 'outlineLevel', 'collapsed', 'thickTop', 'thickBot', 'ph']
const COL_KEEP = ['style', 'outlineLevel', 'collapsed', 'bestFit', 'phonetic']
const keep = (a: Attrs, names: string[]): Record<string, string> | undefined => {
  let out: Record<string, string> | undefined
  for (const n of names) if (a[n] !== undefined) (out ??= {})[n] = a[n]
  return out
}

/** a text of the sheet read in pieces: the rows stream past however many they are, one text is held whole (a cell has 32,767 characters at most) */
const held = (a: string, b: string) => joined(a, b, 'A text of the sheet', ZIP_LIMITS.run)

class SheetHandler implements SaxHandler {
  private row = -1
  private rowCells: unknown[] | null = null
  private col = -1
  private cType = ''
  private cStyle = 0
  private val = ''
  private formula = ''
  private hasVal = false
  private capture = 0 // 1 v, 2 f, 3 inline t, 4 / 5 the formulas of a validation
  /** the <dataValidation> being read */
  private dv?: DataValidation
  /** the validations seen so far, those left out too */
  private dvs = 0
  /** inside the sheet's extension list, of which the validations are read; how many there were, and the cells of the one being read */
  private inExt = false
  private extDvs = 0
  private extSqref = ''
  private fShared = -1
  private fArray = ''
  private cm = 0
  private inIs = false
  /** inside a phonetic run (`<rPh>`) of an inline string: its text is not the cell's */
  private inPh = false
  /** the content of the `<is>` being read as the file has it, and whether it holds more than one plain `<t>` (runs, phonetic guides) */
  private isRaw = ''
  private isRich = false
  private isSelf = false
  /** what the cell being read holds that the model does not: attributes of `<c>`, of `<f>`, the content of `<is>`, a data table */
  private xc = ''
  private xf = ''
  private xis = ''
  private xdt?: Record<string, string>
  /** inside the sheet's <autoFilter>; the <filterColumn> being read */
  private inFilter = false
  private fcol?: FilterRead
  newSizes: [number, number][] = []
  headerReady = false
  /** the first cell in view (`<sheetView topLeftCell>`) */
  private topLeft?: string
  private rowHasHt = false
  private rowMaxPt = 0
  /** last column of the row so far, and whether a cell came before it (a row is kept in column order, one cell per column) */
  private rowLast = -1
  private rowUnordered = false
  /** the <protectedRange> being read lets everyone edit its cells */
  private forAll = false
  /** inside <rowBreaks> / <colBreaks>; the header or footer of <headerFooter> being read */
  private breaks: 'row' | 'col' | '' = ''
  private hf = ''

  /** fontPt: font size per cell format, used to auto-grow rows without explicit height */
  constructor(
    private d: SheetData,
    private fontPt: number[] = [],
    private basePt = 11,
    /** whether a cell's metadata (`cm`) says its array formula is a dynamic one */
    private dynamic: (cm: number) => boolean = () => false,
    /** the defined names of the workbook, by their names in lower case */
    private names?: { has(name: string): boolean },
  ) {}

  open(name: string, a: Attrs, selfClosing = false): boolean | void {
    // the content of an inline string is kept as written when it is more than text (rich runs, phonetic guides)
    if (this.inIs && name !== 'is') {
      this.isRaw += openTag(name, a, selfClosing)
      this.isSelf = selfClosing
      if (name === 'r' || name === 'rPh' || name === 'phoneticPr') this.isRich = true
    }
    if (this.inExt) return this.openExt(name, a)
    switch (name) {
      case 'c': {
        if (!this.rowCells) return true
        const r = a.r
        const ref = r === undefined ? [this.row, this.col + 1] : worksheetRef(r)
        // A reference naming another row than the one the cell is in (a file written wrong): the cell is kept, in the
        // row it is in, at the column named. Dropping it would lose its value.
        if (!ref || ref[1] >= MAX_COL) return true
        this.col = ref[1]
        this.cType = a.t ?? ''
        this.cStyle = a.s ? Number(a.s) : 0
        this.cm = a.cm ? Number(a.cm) : 0
        this.val = ''
        this.formula = ''
        this.hasVal = false
        this.xc = attrsOf(a, CELL_KEEP)
        this.xf = ''
        this.xis = ''
        this.xdt = undefined
        return
      }
      case 'autoFilter': {
        const rg = a.ref ? parseRange(a.ref.replace(/\$/g, '')) : undefined
        if (!rg || rg.r0 < 0 || rg.c0 < 0 || rg.r1 < rg.r0 || rg.c1 < rg.c0) return true
        this.d.filter = rg
        this.d.filterCols.clear()
        this.inFilter = true
        return
      }
      case 'filterColumn': {
        const id = this.inFilter ? ooxmlInt(a.colId, 0, MAX_COL - 1) : undefined
        if (id === undefined) return true
        this.fcol = filterRead(id)
        return
      }
      case 'filters':
      case 'filter':
      case 'dateGroupItem':
      case 'customFilters':
      case 'customFilter':
      case 'top10':
      case 'dynamicFilter':
      case 'colorFilter':
      case 'iconFilter':
        if (!this.fcol) return name !== 'filter'
        return readCriterion(this.fcol, name, a) || undefined
      // (the filter of a custom view is the view's, not the sheet's)
      case 'customSheetViews':
      case 'sortState':
        return true
      case 'v':
        this.capture = 1
        this.hasVal = true
        return
      case 'f':
        this.capture = 2
        this.fShared = a.t === 'shared' && a.si !== undefined ? Number(a.si) : -1
        this.fArray = a.t === 'array' && a.ref ? a.ref : ''
        this.xf = attrsOf(a, FORMULA_KEEP)
        // a what-if data table: the first cell of its cells holds the element, without a formula text
        if (a.t === 'dataTable') this.xdt = { ...a }
        return
      case 'is':
        this.inIs = true
        this.isRaw = ''
        this.isRich = false
        this.hasVal = true
        return
      case 't':
        if (this.inIs && !this.inPh) this.capture = 3
        return
      case 'rPh':
        if (!this.inIs) return true
        this.inPh = true
        return
      case 'row': {
        this.headerReady = true
        const row = a.r === undefined ? this.row + 1 : (ooxmlInt(a.r, 1, MAX_ROWS) ?? 0) - 1
        // Discard the whole record before sparse array lengths or progress counts can grow.
        if (row < 0 || row >= MAX_ROWS) return true
        this.row = row
        this.col = -1
        this.rowLast = -1
        this.rowUnordered = false
        this.rowCells = []
        const hidden = a.hidden === '1' || a.hidden === 'true'
        // (a height past Excel's largest: the largest, not the default)
        const ht = ooxmlCapped(a.ht, 0, MAX_ROW_HEIGHT_PT)
        const x = keep(a, ROW_KEEP)
        const auto = ht !== undefined && a.customHeight !== '1' && a.customHeight !== 'true'
        // (where rows without an element are hidden, being there is what shows one)
        const shown = this.d.zeroHeight && !hidden
        if (hidden || shown || ht !== undefined || x) this.d.rowAttrs.set(this.row, { ht, ...(auto ? { auto } : {}), hidden: hidden || undefined, x, ...(shown ? { shown: true as const } : {}) })
        this.rowHasHt = hidden || ht !== undefined
        this.rowMaxPt = 0
        if (hidden) this.newSizes.push([this.row, 0])
        else if (ht !== undefined || shown) {
          const px = ht !== undefined ? Math.round((ht * 4) / 3) : this.d.defaultRowH
          if (px !== this.d.defaultRowH || shown) this.newSizes.push([this.row, px])
        }
        return
      }
      case 'sheetFormatPr': {
        const h = ooxmlNumber(a.defaultRowHeight, 0, MAX_ROW_HEIGHT_PT)
        if (h) this.d.defaultRowH = Math.max(1, Math.round((h * 4) / 3))
        this.d.customRowH = a.customHeight === '1' || a.customHeight === 'true'
        this.d.zeroHeight = a.zeroHeight === '1' || a.zeroHeight === 'true'
        const w = ooxmlNumber(a.defaultColWidth, 0, MAX_COL_WIDTH)
        const base = ooxmlInt(a.baseColWidth, 0, MAX_COL_WIDTH)
        if (w) this.d.defaultColW = Math.max(1, columnPx(w, this.d.digit))
        else if (base !== undefined) this.d.defaultColW = defaultColumnPx(this.d.digit, base)
        return
      }
      case 'col': {
        const first = ooxmlInt(a.min, 1, MAX_COL)
        const last = ooxmlInt(a.max, 1, Number.MAX_SAFE_INTEGER)
        if (first === undefined || last === undefined || first > last) return
        const min = first - 1
        // columns past the last one, a width past the largest: kept as far as the sheet goes (the record may also say hidden)
        const max = Math.min(last, MAX_COL) - 1
        const hidden = a.hidden === '1' || a.hidden === 'true'
        const width = ooxmlCapped(a.width, 0, MAX_COL_WIDTH)
        if (a.width !== undefined && width === undefined) return
        const w = hidden ? 0 : width !== undefined ? columnPx(width, this.d.digit) : this.d.defaultColW
        const ci: ColInfo = { min, max, w }
        const x = keep(a, COL_KEEP)
        if (x) ci.x = x
        // the width a hidden column comes back with when shown
        if (hidden && width !== undefined) ci.prevW = columnPx(width, this.d.digit)
        this.d.colInfo.push(ci)
        return
      }
      case 'sheetProtection':
        if (a.sheet === '1' || a.sheet === 'true') this.d.protection = { ...a }
        return
      case 'protectedRange':
        this.forAll = a.sqref !== undefined && !EDIT_LIMITS.some((x) => a[x] !== undefined)
        if (this.forAll) this.d.editRanges.push(a.sqref!)
        return
      // (the people who may edit the range: written as an attribute, or as an element of it)
      case 'securityDescriptor':
        if (this.forAll) this.d.editRanges.pop()
        this.forAll = false
        return true
      case 'pane':
        if (a.state === 'frozen' || a.state === 'frozenSplit') {
          this.d.frozen = panesRead(a.ySplit, a.xSplit, this.topLeft)
        }
        return
      // how the sheet is printed (pagesetup.ts reads it)
      case 'pageSetup':
      case 'printOptions':
      case 'pageMargins':
      case 'pageSetUpPr':
        ;(this.d.page ??= {})[name === 'pageSetup' ? 'setup' : name === 'printOptions' ? 'options' : name === 'pageMargins' ? 'margins' : 'pr'] = { ...a }
        return true
      case 'rowBreaks':
      case 'colBreaks':
        this.breaks = name === 'rowBreaks' ? 'row' : 'col'
        return
      case 'brk': {
        // (a break Excel placed itself is not one the sheet asks for)
        const id = this.breaks && (a.man === '1' || a.man === 'true') ? ooxmlInt(a.id, 1, this.breaks === 'row' ? MAX_ROWS - 1 : MAX_COL - 1) : undefined
        if (id !== undefined) {
          const page = (this.d.page ??= {})
          ;(this.breaks === 'row' ? (page.rowBreaks ??= []) : (page.colBreaks ??= [])).push(id)
        }
        return true
      }
      case 'headerFooter':
        ;((this.d.page ??= {}).hf ??= {}).a = { ...a }
        return
      case 'oddHeader':
      case 'oddFooter':
      case 'evenHeader':
      case 'evenFooter':
      case 'firstHeader':
      case 'firstFooter':
        if (!this.d.page?.hf) return true
        this.hf = name
        this.d.page.hf[name] = ''
        this.capture = 6
        return
      case 'tabColor':
        this.d.tabColor = { ...a }
        return
      case 'outlinePr':
        if (a.summaryBelow === '0' || a.summaryBelow === 'false') this.d.summaryBelow = false
        if (a.summaryRight === '0' || a.summaryRight === 'false') this.d.summaryRight = false
        return
      case 'sheetView':
        if (a.tabSelected === '1' || a.tabSelected === 'true') this.d.tabSelected = true
        if (a.showGridLines === '0' || a.showGridLines === 'false') this.d.gridLines = false
        if (a.showFormulas === '1' || a.showFormulas === 'true') this.d.showFormulas = true
        if (a.showZeros === '0' || a.showZeros === 'false') this.d.zeros = false
        if (a.showRowColHeaders === '0' || a.showRowColHeaders === 'false') this.d.headings = false
        if (a.rightToLeft === '1' || a.rightToLeft === 'true') this.d.rtl = true
        // (Excel's zooms are 10% to 400%)
        this.d.zoom = (ooxmlInt(a.zoomScale, 10, 400) ?? 100) / 100
        this.topLeft = a.topLeftCell
        return
      case 'sheetData':
        this.headerReady = true
        return
      case 'mergeCell': {
        const parts = a.ref?.split(':') ?? []
        const start = worksheetRef(parts[0] ?? '')
        const end = parts.length === 1 ? start : worksheetRef(parts[1] ?? '')
        if (parts.length <= 2 && start && end && start[0] <= end[0] && start[1] <= end[1]) {
          this.d.merges.push({ r0: start[0], c0: start[1], r1: end[0], c1: end[1] })
        }
        return
      }
      case 'hyperlink':
        if (a.ref && this.d.links.length < MAX_LINKS) this.d.links.push({ ref: a.ref, rid: a['r:id'] || undefined, location: a.location || undefined, tooltip: a.tooltip || undefined })
        return true
      case 'dataValidation': {
        const n = this.dvs++
        const { sqref, ...rest } = a
        const ranges = sqref ? parseSqref(sqref) : []
        if (!ranges.length || this.d.validations.length >= MAX_VALIDATIONS) return true
        this.dv = { ranges, a: rest, n }
        return
      }
      case 'formula1':
      case 'formula2':
        if (!this.dv) return true
        this.capture = name === 'formula1' ? 4 : 5
        return
      // (read when asked for, from what follows the rows: `condfmt.ts`)
      case 'extLst':
        this.d.ruled = true
        // (that of a cell, inside the rows, holds no rule)
        if (this.rowCells) return true
        this.inExt = true
        return
      case 'conditionalFormatting':
        this.d.ruled = true
        return true
    }
  }

  private openExt(name: string, a: Attrs): boolean | void {
    switch (name) {
      case 'ext':
      case 'dataValidations':
        return
      case 'dataValidation':
        this.dv = { ranges: [], a: { ...a }, n: IN_EXT + this.extDvs++ }
        this.extSqref = ''
        return
      case 'formula1':
      case 'formula2':
        if (!this.dv) return true
        this.capture = name === 'formula1' ? 4 : 5
        return
      case 'f':
        return !this.dv
      case 'sqref':
        if (!this.dv) return true
        this.capture = 7
        return
      default:
        return true
    }
  }

  /** the columns with a format (1), known once the rows begin */
  private colStyled?: Uint8Array
  /** an empty cell of column `c` the model does not hold: the file still has it, and `<dimension>` names it (`usedRange`) */
  private blankAt(c: number) {
    const b = this.d.blank
    if (!b) this.d.blank = { r0: this.row, r1: this.row, c0: c, c1: c }
    else {
      b.r0 = Math.min(b.r0, this.row)
      b.r1 = Math.max(b.r1, this.row)
      b.c0 = Math.min(b.c0, c)
      b.c1 = Math.max(b.c1, c)
    }
  }

  /**
   * An empty cell of column `c` without a format says something: its row or its column has one, which shows without the
   * cell. The one of the column counts under a row whose own format is the plain one too: the cell may be sorted into
   * another row.
   */
  private dressed(c: number): boolean {
    const x = this.d.rowAttrs.get(this.row)?.x
    if (x && (x.customFormat === '1' || x.customFormat === 'true') && Number(x.s ?? 0)) return true
    if (!this.colStyled) {
      this.colStyled = new Uint8Array(MAX_COL)
      for (const ci of this.d.colInfo) if (Number(ci.x?.style ?? 0)) this.colStyled.fill(1, ci.min, ci.max + 1)
    }
    return this.colStyled[c] === 1
  }

  close(name: string): void {
    // (an element that closed itself, `<b/>`, was written so: its end comes right after its start)
    if (this.inIs && name !== 'is') this.isRaw += this.isSelf ? '' : `</${name}>`
    this.isSelf = false
    if (name === 'rPh') this.inPh = false
    switch (name) {
      case 'f':
        // (the `<xm:f>` of a rule of the extension list: its formula element goes on until it ends)
        if (this.inExt) return
        this.capture = 0
        return
      case 'v':
      case 't':
        this.capture = 0
        return
      case 'filterColumn': {
        const f = this.fcol
        const rg = this.d.filter
        this.fcol = undefined
        if (!f || !rg || rg.c0 + f.id > rg.c1) return
        this.d.filterCols.set(rg.c0 + f.id, filterColOf(f))
        return
      }
      case 'autoFilter':
        this.inFilter = false
        return
      case 'is':
        this.inIs = false
        this.xis = this.isRich ? this.isRaw : ''
        return
      case 'formula1':
      case 'formula2':
        this.capture = 0
        return
      case 'rowBreaks':
      case 'colBreaks':
        this.breaks = ''
        return
      case 'oddHeader':
      case 'oddFooter':
      case 'evenHeader':
      case 'evenFooter':
      case 'firstHeader':
      case 'firstFooter':
        this.hf = ''
        this.capture = 0
        return
      case 'sqref':
        this.capture = 0
        return
      case 'extLst':
        this.inExt = false
        return
      case 'dataValidation':
        if (this.dv && this.inExt) this.dv.ranges = parseSqref(this.extSqref)
        if (this.dv?.ranges.length && this.d.validations.length < MAX_VALIDATIONS) this.d.validations.push(this.dv)
        this.dv = undefined
        return
      case 'c': {
        const cells = this.rowCells
        if (!cells) return
        const c = this.col
        if (c > this.d.maxCol) this.d.maxCol = c
        const again = c <= this.rowLast
        if (again) this.rowUnordered = true
        else this.rowLast = c
        const key = this.row * MAX_COL + c
        // (a column read twice: the cell read last is the cell, with what it holds as well)
        if (again) this.d.xtra.delete(key)
        // (a value of a totals row, written as the formula that gives it)
        if (this.xf === VALUE_FORMULA && !this.fArray && this.fShared < 0 && givesValue(this.formula, this.cType, this.val)) this.formula = this.xf = ''
        if (this.formula) {
          // (another program may have left the prefixes of newer functions out)
          this.formula = withFunctionPrefixes(decodeX(this.formula), undefined, this.names)
          this.d.formulas.set(key, this.formula)
          if (!this.d.clock && CLOCK.test(this.formula)) this.d.clock = true
        }
        // (a column read twice: the cell read last is the cell, with its formula or without)
        else if (again) this.d.formulas.delete(key)
        if (this.fArray) {
          const rg = this.formula ? parseRange(this.fArray) : undefined
          if (rg && rg.r0 >= 0 && rg.c0 >= 0 && rg.r1 >= rg.r0 && rg.c1 >= rg.c0 && rg.r1 < MAX_ROWS && rg.c1 < MAX_COL) {
            const dynamic = this.cm > 0 && this.dynamic(this.cm)
            if (dynamic) this.d.dynamic.add(key)
            // (a dynamic array formula that fills its own cell only fills no cells: it gives one value, or cannot spill)
            if (!dynamic || rg.r1 > rg.r0 || rg.c1 > rg.c0) this.d.arrays.set(key, rg)
          }
          this.fArray = ''
        }
        if (this.fShared >= 0) {
          if (this.formula) this.d.shared.set(this.fShared, { master: key, text: this.formula })
          else this.d.depOf.set(key, this.fShared)
          this.fShared = -1
        }
        if (!this.hasVal || (this.formula && this.val === '' && this.cType !== 'str')) {
          if (this.formula) {
            this.d.uncached.push(key)
            this.d.valueless.push(key)
            cells.push(c, T_EMPTY, '', this.cStyle)
            this.keepXtra(key, T_EMPTY, '')
          } else if (this.cStyle || this.dressed(c)) cells.push(c, T_EMPTY, '', this.cStyle)
          else this.blankAt(c)
          return
        }
        let type = T_NUM
        let v: unknown
        switch (this.cType) {
          case 's':
            type = T_SST
            v = Number(this.val)
            break
          case 'str':
          case 'inlineStr':
            type = T_STR
            v = decodeX(this.val)
            break
          case 'b':
            type = T_BOOL
            v = this.val === '1' || this.val === 'true' ? 1 : 0
            break
          case 'e':
            type = T_ERR
            v = this.val
            break
          case 'd':
            type = T_DATE
            v = this.val
            break
          default: {
            const n = Number(this.val)
            if (this.val === '' || Number.isNaN(n)) {
              type = this.val === '' ? T_EMPTY : T_STR
              v = this.val
            } else v = n
          }
        }
        cells.push(c, type, v, this.cStyle)
        this.keepXtra(key, type, v)
        if (!this.rowHasHt) {
          const pt = this.fontPt[this.cStyle] ?? this.basePt
          if (pt > this.rowMaxPt) this.rowMaxPt = pt
        }
        return
      }
      case 'row':
        if (!this.rowHasHt) {
          const px = fontRowHeight((this.rowMaxPt * 4) / 3, (this.basePt * 4) / 3)
          if (px > this.d.defaultRowH) {
            this.newSizes.push([this.row, px])
            this.d.autoRowH.set(this.row, px)
          }
        }
        if (this.rowCells && this.rowUnordered) this.rowCells = ordered(this.rowCells)
        if (this.rowCells && this.rowCells.length) this.d.rows[this.row] = this.rowCells
        if (this.row > this.d.maxRow) this.d.maxRow = this.row
        this.rowCells = null
        return
    }
  }

  /** what the cell just read holds beyond its value (when it holds any), with the value it belongs to */
  private keepXtra(key: number, t: number, v: unknown) {
    const x: CellXtra = { t, v }
    if (this.xc) x.c = this.xc
    if (this.xf) x.f = this.xf
    // (the text of an inline string is what the runs say: the runs are kept with the cell only while it is that string)
    if (this.xis && this.cType === 'inlineStr') x.is = this.xis
    if (this.xdt && !this.formula) x.dt = this.xdt
    if (x.c || x.f || x.is || x.dt) this.d.xtra.set(key, x)
  }

  text(t: string): void {
    if (this.inIs) this.isRaw = held(this.isRaw, escText(t))
    if (this.capture === 1) this.val = held(this.val, t)
    else if (this.capture === 2) this.formula = held(this.formula, t)
    else if (this.capture === 3) this.val = held(this.val, t)
    else if (this.capture === 4 && this.dv) this.dv.f1 = held(this.dv.f1 ?? '', t)
    else if (this.capture === 5 && this.dv) this.dv.f2 = held(this.dv.f2 ?? '', t)
    else if (this.capture === 7) this.extSqref = held(this.extSqref, t)
    else if (this.capture === 6 && this.hf && this.d.page?.hf) this.d.page.hf[this.hf] = held(String(this.d.page.hf[this.hf] ?? ''), t)
  }
}

/**
 * The cells of a row in column order, the last one read of a column winning. Files hold them out of order (this
 * engine wrote such rows before 0.15.0), and what edits a row relies on the order.
 */
function ordered(cells: unknown[]): unknown[] {
  const at = new Map<number, number>()
  for (let k = 0; k < cells.length; k += 4) at.set(cells[k] as number, k)
  const out: unknown[] = []
  for (const k of [...at.entries()].sort((a, b) => a[0] - b[0]).map((e) => e[1])) out.push(cells[k], cells[k + 1], cells[k + 2], cells[k + 3])
  return out
}

/** a formula calling a function whose value is of the moment (what the file holds for it is of the day it was saved) */
export const CLOCK = /(?:^|[^A-Za-z0-9_.])(?:TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)\s*\(/i

class SstHandler implements SaxHandler {
  strings: string[] = []
  /** the strings that are rich text (parts with fonts of their own), by index */
  rich = new Map<number, TextRun[]>()
  private cur = ''
  private capture = false
  private runs: TextRun[] | null = null
  private run: TextRun | null = null
  private inPr = false
  /** the content of the strings of `keep`, by index, as the file has it (but for the phonetic guides) */
  kept = new Map<number, string>()
  private raw = ''
  private self = false
  constructor(
    private color: (a: Attrs) => string | undefined = () => undefined,
    private keep?: Set<number>,
  ) {}
  open(name: string, a: Attrs, selfClosing = false): boolean | void {
    if (this.keep?.has(this.strings.length) && name !== 'si' && name !== 'rPh' && name !== 'phoneticPr') {
      this.raw += openTag(name, a, selfClosing)
      this.self = selfClosing
    }
    if (name === 'si') {
      this.cur = ''
      this.raw = ''
      this.runs = null
    } else if (name === 't') {
      this.capture = true
      // (text outside a run, in a string that has runs: a part in the cell's font)
      if (!this.run && this.runs) this.runs.push({ t: '' })
    } else if (name === 'rPh' || name === 'phoneticPr') return true
    else if (name === 'r') {
      this.run = { t: '' }
      ;(this.runs ??= this.cur ? [{ t: this.cur }] : []).push(this.run)
    } else if (name === 'rPr') {
      this.inPr = true
      if (this.run) this.run.own = true
    } else if (this.inPr && this.run) {
      const r = this.run
      const on = a.val !== '0' && a.val !== 'false'
      if (name === 'b') r.b = on
      else if (name === 'i') r.i = on
      else if (name === 'strike') r.strike = on
      else if (name === 'u') r.u = a.val !== 'none'
      else if (name === 'color') r.color = this.color(a)
      else if (name === 'sz') r.sz = Number(a.val) > 0 && Number(a.val) <= 409 ? Number(a.val) : undefined
      else if (name === 'rFont') r.font = a.val
      else if (name === 'vertAlign') r.va = a.val === 'superscript' || a.val === 'subscript' ? a.val : undefined
    }
  }
  close(name: string): void {
    if (this.keep?.has(this.strings.length) && name !== 'si' && name !== 'rPh' && name !== 'phoneticPr') {
      this.raw += this.self ? '' : `</${name}>`
      this.self = false
    }
    if (name === 't') this.capture = false
    else if (name === 'rPr') this.inPr = false
    else if (name === 'r') this.run = null
    else if (name === 'si') {
      const runs = this.runs?.filter((r) => r.t)
      if (this.keep?.has(this.strings.length)) this.kept.set(this.strings.length, this.raw)
      // (a string of one font is a plain one)
      if (runs?.some((r) => r.own)) this.rich.set(this.strings.length, runs.map((r) => ({ ...r, t: decodeX(r.t) })))
      this.strings.push(decodeX(this.cur))
      this.runs = null
    }
  }
  text(t: string): void {
    if (this.keep?.has(this.strings.length)) this.raw = held(this.raw, escText(t))
    if (!this.capture) return
    this.cur = held(this.cur, t)
    if (this.runs?.length) this.runs[this.runs.length - 1].t += t
  }
}

/** where formatting a workbook that has no styles part puts one */
export const DEFAULT_STYLES_PART = 'xl/styles.xml'

/**
 * The workbook's styles part: the one its relationship names. A workbook that came without styles and was formatted
 * by a version before 0.14.2 holds them in a part no relationship names: it is read as well, or the file opens
 * without any of its formatting.
 */
export function stylesPartOf(pkg: OpcPackage, rels: Rels): string | undefined {
  return relOfType(rels, 'styles')?.target ?? (pkg.has(DEFAULT_STYLES_PART) ? DEFAULT_STYLES_PART : undefined)
}

/** a number of column `c` with style `s`, as its format shows it. `v`: the number, said where the text is not it (see `CellOut`) */
const numberCell = (c: number, s: number, f: Formatted, v?: number): CellOut =>
  v !== undefined && (f.text === '' || Number(f.text) !== v)
    ? [c, f.text, s, 1, f.color, undefined, undefined, f.fill, v]
    : f.fill ? [c, f.text, s, 1, f.color, undefined, undefined, f.fill] : f.color ? [c, f.text, s, 1, f.color] : [c, f.text, s, 1]

/**
 * The number a text file gets for `v`: itself, written with the fewest digits that read back as it (a whole number with
 * all of them, up to 21, as a program that reads a file of ids wants them). Not the noise of adding in binary: 0.1+0.2 is
 * 0.3, not 0.30000000000000004. So it is the number of 15 digits where those end in three zeros (one of a thousand
 * numbers of 17 digits does by chance). The result of a formula is it too where they end in one zero and it is no
 * further from it than a few roundings take it: 1/2049 has such a zero, and keeps its digits. From ten thousand million
 * on, where 15 digits have four decimals at most, one zero is enough, and from a million million on (two decimals)
 * none is asked for if it is the next number or the one after: 1078459557240.43, not 1078459557240.4299.
 */
function digitsOf(v: number, computed: boolean): number {
  if (Number.isInteger(v)) return v
  const short = Number(v.toPrecision(15))
  const digits = String(short).replace(/e.*$/, '').replace(/^[-0.]+|\./g, '')
  if (!computed) return digits.length < 13 ? short : v
  const size = Math.abs(v)
  const length = digits.replace(/0+$/, '').length
  /** whether it is within `n` roundings (half the step between two numbers, or the whole of it) */
  const near = (n: number) => Math.abs(v - short) <= n * Number.EPSILON * size
  return length < 13 || (length < 15 ? size >= 1e10 || near(2) : size >= 1e12 && near(1)) ? short : v
}

/**
 * What a cell is exported as (a CSV / TSV file holds text): the value as shown, except a number with no format to show
 * (General, or Text), which keeps its digits (what is shown is rounded to the column's width; see `digitsOf`), and a text another program would take for a formula (starting with = + - @, a tab or a
 * return), which gets an apostrophe in front (CSV injection: OWASP). Numbers, dates and booleans are not texts: `-5`
 * stays one.
 */
function csvField(c: CellOut, raw: number | undefined, numFmt: string | undefined, from: 'text' | 'cell' | 'formula', decimal: '.' | ','): string {
  const [, text, , kind] = c
  // (digits after a `+` are a phone number: no formula worth its name, and written as the file had it)
  if (kind === 0) return /^[=+\-@\t\r]/.test(text) && !/^\+\d+(?:[.,]\d+)*$/.test(text) ? `'${text}` : text
  if (raw !== undefined && Number.isFinite(raw) && (!numFmt || numFmt === '@' || numFmt.toLowerCase() === 'general')) {
    const digits = String(from === 'text' ? raw : digitsOf(raw, from === 'formula')).toUpperCase()
    return decimal === '.' ? digits : digits.replace('.', decimal)
  }
  return text
}

/** a defined name: the formula it stands for (without `=`), and the sheet (by index) it is local to */
export interface DefinedName {
  name: string
  text: string
  local?: number
  /** kept out of the lists of names (Excel's own, an add-in's) */
  hidden?: boolean
}

/** a table column's name as written in its part: `_x000a_` is a line break */
export const decodeColumn = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16)))

/** `s` as the name of a table column is written in its part (see `decodeColumn`) */
export const encodeColumn = (s: string) => s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replace(/[\u0000-\u001f\uFFFE\uFFFF]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).padStart(4, '0')}_`)

/**
 * The cell metadata records that mark dynamic array formulas: those of type XLDAPR whose properties say `fDynamic`.
 * A cell names its record by `cm` (counted from 1).
 */
async function readDynamicCm(pkg: OpcPackage, rels: Rels): Promise<Set<number>> {
  const out = new Set<number>()
  const rel = relOfType(rels, 'sheetMetadata')
  if (!rel || !pkg.has(rel.target)) return out
  // (the properties are in an extension list, which the cached reading of a part leaves out)
  const root = parseXml(await pkg.text(rel.target))
  const types = kids(kid(root, 'metadataTypes'), 'metadataType').map((t) => t.a.name)
  const future = kids(root, 'futureMetadata').find((f) => f.a.name === 'XLDAPR')
  const dynamic = kids(future, 'bk').map((bk) => {
    const p = desc(bk, 'dynamicArrayProperties')
    return !!p && (p.a.fDynamic === '1' || p.a.fDynamic === 'true')
  })
  kids(kid(root, 'cellMetadata'), 'bk').forEach((bk, i) => {
    for (const rc of kids(bk, 'rc')) if (types[Number(rc.a.t) - 1] === 'XLDAPR' && dynamic[Number(rc.a.v)]) out.add(i + 1)
  })
  return out
}

/** what table part `part` (its root `t`) says of its table, on the sheet named `sheet`; undefined when it describes none */
export function tableInfo(t: XEl, sheet: string, part: string): TableInfo | undefined {
  const ref = t.a.ref ? parseRange(t.a.ref.replace(/\$/g, '')) : undefined
  const name = t.a.displayName ?? t.a.name
  if (!ref || !name || !(ref.r0 >= 0 && ref.c0 >= 0 && ref.r1 >= ref.r0 && ref.c1 >= ref.c0)) return undefined
  const listed = kid(t, 'autoFilter')?.a.ref
  const filter = listed ? parseRange(listed.replace(/\$/g, '')) : undefined
  const info = kid(t, 'tableStyleInfo')
  const on = (v: string | undefined) => v === '1' || v === 'true'
  const look = info?.a.name
    ? { name: info.a.name, firstColumn: on(info.a.showFirstColumn), lastColumn: on(info.a.showLastColumn), rowStripes: on(info.a.showRowStripes), columnStripes: on(info.a.showColumnStripes) }
    : undefined
  return {
    name,
    sheet,
    ...ref,
    headers: t.a.headerRowCount === '0' ? 0 : 1,
    totals: Number(t.a.totalsRowCount ?? 0) > 0 ? 1 : 0,
    columns: kids(kid(t, 'tableColumns'), 'tableColumn').map((c) => decodeColumn(c.a.name ?? '')),
    ...(filter && filter.r0 >= 0 && filter.c0 >= 0 && filter.r1 >= filter.r0 && filter.c1 >= filter.c0 ? { filter } : {}),
    ...(look ? { look } : {}),
    part,
    ...((t.a.tableType ?? 'worksheet') !== 'worksheet' ? { bound: true } : {}),
  }
}

/** where a sheet's part has gone past `<sheetPr>`, which is its first child */
const PAST_SHEET_PR = /<\/(?:[\w.-]+:)?sheetPr>|<(?:[\w.-]+:)?(?:dimension|sheetViews|sheetFormatPr|cols|sheetData|drawing)\b/

/** as much of a sheet's part as holds what its `<sheetPr>` says */
const readFar = (head: string) => PAST_SHEET_PR.test(head) || head.length >= 65_536

/** the color of a sheet's tab (`<sheetPr><tabColor>`), of a chart sheet's too, from the beginning of its part */
function tabColorIn(head: string, theme: Theme | undefined, indexed: string[]): string | undefined {
  const found = /<(?:[\w.-]+:)?tabColor\b([^>]*)>/.exec(head.split(PAST_SHEET_PR)[0])
  if (!found) return undefined
  const a = Object.fromEntries([...found[1].matchAll(/([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1], m[2] ?? m[3]]))
  return sheetColor({ a } as unknown as XEl, theme, indexed)
}

/** `tabColorIn` of the part at `path`, its bytes at hand */
async function tabColorOf(pkg: OpcPackage, path: string, theme: Theme | undefined, indexed: string[]): Promise<string | undefined> {
  const reader = (await pkg.plainStream(path)).getReader()
  const decoder = new TextDecoder()
  let head = ''
  try {
    while (!readFar(head)) {
      const { done, value } = await reader.read()
      if (done) break
      head += decoder.decode(value, { stream: true })
    }
  } finally {
    await reader.cancel().catch(() => {})
  }
  return tabColorIn(head, theme, indexed)
}

/** whether column `c` is in one of the runs, which are in order */
function inColumns(runs: [number, number][], c: number): boolean {
  let [lo, hi] = [0, runs.length - 1]
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (c < runs[mid][0]) hi = mid - 1
    else if (c > runs[mid][1]) lo = mid + 1
    else return true
  }
  return false
}

let functions: Set<string> | undefined
/** the names of the functions formulas have */
const functionNames = () => (functions ??= new Set(supportedFunctions()))

export class XlsxWorkbook {
  sheetsData = new Map<number, SheetData>()
  /**
   * The changes made that what follows the rows of the sheets is written by (see `RefChange`), in order, and how many
   * times the list changed (an undone change leaves it). `followSince`: for a sheet whose XML was made here, from which
   * of them on it is to follow (those before are in the XML).
   */
  followLog: RefChange[] = []
  followRev = 0
  /** what follows the rows of a sheet and the changes it follows, as the editor keeps them (set by it) */
  tailSource?: (s: { path: string; name: string }) => Promise<TailOf>
  readonly followSince = new Map<string, number>()
  /** the comments (read in `open`) */
  comments = new XlsxComments()
  readonly calc = new Calc(this)
  sst: string[] = []
  /** the shared strings that are rich text, by index: the parts with a font of their own */
  rich = new Map<number, TextRun[]>()
  /** the sheet the file was saved on, when it is not the first */
  active?: number
  /** `<workbookProtection lockStructure>`: sheets cannot be added, renamed, deleted or moved */
  lockStructure = false
  /** `<calcPr iterate>`: circular references are computed in rounds, this many at most, until no value moves by more than `delta` */
  iterate?: { count: number; delta: number }
  /** `<calcPr fullPrecision="0">`, Excel's "Set precision as displayed": a cell holds what its number format shows of it */
  precisionAsShown = false
  /** the defined names, by name in lower case: what each stands for, and the sheet it is local to (see `loadNames`) */
  names = new Map<string, DefinedName[]>()
  /** the tables (lists with a header row) of all the sheets, for structured references */
  tables: TableInfo[] = []
  /** the pivot tables, as far as GETPIVOTDATA reads them */
  pivots: PivotInfo[] = []
  /** the cell metadata records (`cm`, counted from 1) that mark a dynamic array formula */
  dynamicCm = new Set<number>()
  /** the values of `xfComplement i` that make a cell a checkbox (`checkbox.ts`) */
  checkboxes = new Set<number>()
  /** the record a dynamic array formula written by this engine names (set when the file is saved) */
  dynamicRecord = 0
  private sstLoading?: Promise<void>
  /** the sheets of linked workbooks, by the name formulas give them (`readExternalLinks`) */
  externals = new Map<string, ExternalSheet>()
  /** how many workbooks it links to: formulas number them from 1 */
  links = 0
  /** the formulas that leave open which of `05/12/2026` is the day read the day first (see `date-order.ts`) */
  dayFirst = false
  /** the workbook has a VBA project: a name the engine does not know may be one of its macros */
  macros = false
  /** made from a file of another format, whose macros and some names are not here (`packXlsx`) */
  converted = false
  /** names the file declares that are not read as formulas (`loadNames`), in lower case, without `_xlnm.` */
  skippedNames = new Set<string>()

  /** what a formula is read with where it is taken in and written out (`formula/excel.ts`) */
  formulaBook(): Book {
    const all = () => this.sheets.map((s) => s.name.toLowerCase())
    let sheets: Set<string> | undefined
    return {
      // (made when asked for: only a sheet name with a sign in it asks)
      get sheets() {
        return (sheets ??= new Set(all()))
      },
      names: { has: (n) => this.names.has(n) || this.skippedNames.has(n) },
      tables: this.tableNames(),
      links: { has: (n) => n >= 1 && n <= this.links },
      callable: this.callable,
    }
  }
  private namedTables?: { of: TableInfo[]; names: Set<string> }
  /** the names of the tables, in lower case (made once for the tables there are: asked for every formula written) */
  private tableNames(): ReadonlySet<string> {
    if (this.namedTables?.of !== this.tables) this.namedTables = { of: this.tables, names: new Set(this.tables.map((t) => t.name.toLowerCase())) }
    return this.namedTables.names
  }
  /** whether a name belongs to the sheet written before it (`[0]`: to the workbook) and is a LAMBDA, and no function of Excel's: what `North!Twice(4)` can call */
  readonly callable = (sheet: string, name: string): boolean => {
    const defs = this.names.get(name.toLowerCase())
    if (!defs || functionNames().has(name.toUpperCase())) return false
    const at = sheet === THIS_BOOK ? undefined : this.sheets.findIndex((s) => s.name.toLowerCase() === sheet.toLowerCase())
    return at !== -1 && defs.some((d) => d.local === at && /^(?:_xlfn\.)?LAMBDA\s*\(/i.test(d.text))
  }
  /** which names are local to sheet `from`; `on`: but those a formula on that sheet finds there, its own or the workbook's */
  localNames(from: number, on?: number): LocalName {
    return (name, call) => {
      const defs = this.names.get(name)
      if (!defs?.some((d) => d.local === from) || (on !== undefined && defs.some((d) => d.local === undefined || d.local === on))) return false
      // (a function of that name comes before it where it is called)
      return !call || this.callable(this.sheets[from].name, name)
    }
  }
  /** sheets filled from something else than their XML (a text file being imported), by sheet path: run when the sheet loads */
  readonly loaders = new Map<string, SheetLoader>()
  /** the form of the text file the workbook was opened from: that of the sheets added to it */
  form?: FormReader

  private constructor(
    readonly pkg: OpcPackage,
    readonly mainPath: string,
    readonly rels: Rels,
    readonly sheets: SheetInfo[],
    public styles: SheetStyles,
    readonly date1904: boolean,
    readonly theme: Theme,
    /** the file says its formula values are not to be trusted (`fullCalcOnLoad`): they are computed when it is read */
    public fullCalc = false,
  ) {}

  static async open(pkg: OpcPackage, mainPath: string): Promise<XlsxWorkbook> {
    const root = await pkg.xml(mainPath)
    const rels = await pkg.rels(mainPath)
    const sheets: SheetInfo[] = []
    // (activeTab counts every <sheet>, chart sheets too, which are not read)
    const tab = Number(kid(kid(root, 'bookViews'), 'workbookView')?.a.activeTab ?? 0)
    let active: number | undefined
    const chartSheets: ChartSheetInfo[] = []
    let activeChart: string | undefined
    kids(kid(root, 'sheets'), 'sheet').forEach((s, at) => {
      const rel = rels.get(s.a['r:id'])
      if (!rel) return
      const hidden = !!s.a.state && s.a.state !== 'visible'
      // (a chart sheet is a tab and no sheet of cells: held apart, so that nothing counts it among them)
      if (rel.type.endsWith('/chartsheet') && pkg.has(rel.target)) {
        if (at === tab && !hidden) activeChart = rel.target
        chartSheets.push({ name: s.a.name ?? '', path: rel.target, before: sheets.length, hidden })
      }
      if (!rel.type.endsWith('/worksheet')) return
      if (at === tab && !hidden) active = sheets.length
      sheets.push({ name: s.a.name ?? `Sheet${sheets.length + 1}`, index: sheets.length, path: rel.target, hidden, ...(s.a.state === 'veryHidden' ? { veryHidden: true } : {}) })
    })
    const themeRel = relOfType(rels, 'theme')
    const theme = parseTheme(themeRel ? await pkg.xml(themeRel.target) : undefined)
    const stylesPath = stylesPartOf(pkg, rels)
    // (with its `extLst`, where a format says it is a checkbox)
    const stylesRoot = stylesPath && pkg.has(stylesPath) ? parseXml(await pkg.text(stylesPath)) : undefined
    const bagRel = relOfType(rels, 'FeaturePropertyBag')
    const checkboxes = checkboxComplements(bagRel && pkg.has(bagRel.target) ? await pkg.xml(bagRel.target).catch(() => undefined) : undefined)
    const styles = parseSheetStyles(stylesRoot, theme, checkboxes)
    const indexed = customIndexed(stylesRoot)
    // where the file comes by ranges, a color is no reason to fetch a sheet, or to hold the opening back: asked for
    // afterwards (`tabColors`)
    const later = !!pkg.zip.src.ranged
    await Promise.all(
      (later ? [] : [...sheets, ...chartSheets]).map(async (s) => {
        // (a part that cannot be read says so when its sheet is shown)
        const color = await tabColorOf(pkg, s.path, theme, indexed).catch(() => undefined)
        if (color) s.tabColor = color
      }),
    )
    const pr = kid(root, 'workbookPr')
    const date1904 = pr?.a.date1904 === '1' || pr?.a.date1904 === 'true'
    const calcPr = kid(root, 'calcPr')?.a ?? {}
    const full = calcPr.fullCalcOnLoad
    const wb = new XlsxWorkbook(pkg, mainPath, rels, sheets, styles, date1904, theme, full === '1' || full === 'true')
    const lock = kid(root, 'workbookProtection')?.a.lockStructure
    wb.lockStructure = lock === '1' || lock === 'true'
    if (calcPr.iterate === '1' || calcPr.iterate === 'true') {
      const count = Math.floor(Number(calcPr.iterateCount ?? 100))
      const delta = Number(calcPr.iterateDelta ?? 0.001)
      wb.iterate = { count: count >= 1 ? Math.min(count, 32767) : 100, delta: delta >= 0 ? delta : 0.001 }
    }
    wb.precisionAsShown = calcPr.fullPrecision === '0' || calcPr.fullPrecision === 'false'
    wb.active = active
    wb.indexedColors = indexed
    wb.tabColorsLater = later
    wb.chartSheets = chartSheets
    wb.activeChart = activeChart
    wb.macros = !!relOfType(rels, 'vbaProject')
    wb.converted = kid(root, 'fileVersion')?.a.appName === CONVERTED
    await wb.loadNames().catch((e: Error) => console.warn('[office-engine] names and tables not read:', e.message))
    wb.links = kids(kid(root, 'externalReferences'), 'externalReference').length
    // (what a version before wrote of a table filled from outside, or another program, is brought up to date here: see `fitQueryTables`)
    const filled = sheets.filter((s) => wb.tables.some((t) => t.bound && t.sheet === s.name))
    if (filled.length && (await fitQueryTables(pkg, mainPath, filled).catch(() => [])).length) {
      await wb.loadNames()
      // (the values in the file are those of the names before: a copy that joins a room computes all, so do the others)
      wb.fullCalc = true
    }
    wb.externals = await readExternalLinks(pkg, root, rels).catch((e: Error) => {
      console.warn('[office-engine] values of linked workbooks not read:', e.message)
      return new Map<string, ExternalSheet>()
    })
    wb.dayFirst = await readDateOrder(pkg).catch(() => false)
    wb.checkboxes = checkboxes
    wb.dynamicCm = await readDynamicCm(pkg, rels).catch(() => new Set<number>())
    wb.comments = await readXlsxComments(pkg, mainPath, rels, sheets).catch((e: Error) => {
      console.warn('[office-engine] comments not read:', e.message)
      return new XlsxComments()
    })
    return wb
  }

  private indexedColors: string[] = []
  /** the tabs' colors were not read with the workbook (`tabColors`) */
  private tabColorsLater = false

  /** the colors of the tabs of the sheets and chart sheets at `paths`, read from a small piece of each (null: none) */
  tabColors(paths: string[]): Promise<(string | null)[]> {
    return Promise.all(
      paths.map(async (path) => {
        const sheet = this.sheets.find((s) => s.path === path) ?? this.chartSheets.find((s) => s.path === path)
        if (!sheet) return null
        const text = (bytes: Uint8Array) => new TextDecoder(xmlEncoding(bytes)).decode(bytes)
        // (a part that cannot be read says so when its sheet is shown)
        const head = await this.pkg.head(path, (b) => b.length >= 200 && readFar(text(b))).catch(() => undefined)
        const color = head && tabColorIn(text(head), this.theme, this.indexedColors)
        if (color) sheet.tabColor = color
        return color ?? null
      }),
    )
  }

  /** the chart sheets, which `sheets` does not hold */
  chartSheets: ChartSheetInfo[] = []
  /** the chart sheet the file was saved on */
  activeChart?: string

  /** the names a formula of sheet `sheet` can use, by the alphabet: the defined ones (its own over the workbook's) and the tables (`tables`) */
  bookNames(sheet: number, tables = true): BookName[] {
    const out: BookName[] = []
    for (const list of this.names.values()) {
      const n = list.find((x) => x.local === sheet) ?? list.find((x) => x.local === undefined)
      if (n && !n.hidden) out.push({ name: n.name, of: n.text })
    }
    for (const t of tables ? this.tables : []) out.push({ name: t.name, of: `${quoteSheet(t.sheet)}!${colName(t.c0)}${t.r0 + 1}:${colName(t.c1)}${t.r1 + 1}` })
    return out.sort((a, b) => (a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1))
  }

  /**
   * Reads the defined names and the tables from the package as it is now: when the file is opened, and after an
   * edit rewrote them (rows / columns moved, a sheet renamed or deleted).
   */
  async loadNames(): Promise<void> {
    const names = new Map<string, DefinedName[]>()
    const root = await this.pkg.xml(this.mainPath, false)
    // `localSheetId` counts the sheets the workbook lists, chart sheets too: by name, the worksheet it is here (-1: none)
    const listed = kids(kid(root, 'sheets'), 'sheet').map((s) => this.sheets.findIndex((x) => x.name.toLowerCase() === (s.a.name ?? '').toLowerCase()))
    for (const n of kids(kid(root, 'definedNames'), 'definedName')) {
      const name = n.a.name
      // (macros and the names Excel keeps for itself — print areas, filters — are not formulas to evaluate)
      if (!name) continue
      if (n.a.function === '1' || n.a.vbProcedure === '1' || n.a.xlm === '1' || name.startsWith('_xlnm.')) {
        this.skippedNames.add(name.toLowerCase().replace('_xlnm.', ''))
        continue
      }
      const local = n.a.localSheetId !== undefined ? (listed[Number(n.a.localSheetId)] ?? -1) : undefined
      // (local to a sheet that is not a worksheet: no formula of a cell can use it)
      if (local !== undefined && local < 0) continue
      const list = names.get(name.toLowerCase())
      const def: DefinedName = { name, text: decodeX(n.t.trim()), local, ...(n.a.hidden === '1' || n.a.hidden === 'true' ? { hidden: true } : {}) }
      if (list) list.push(def)
      else names.set(name.toLowerCase(), [def])
    }
    // (the sheets side by side: each has its relationships to read, which a workbook of many sheets would wait for one by one)
    const perSheet = await Promise.all(
      this.sheets.map(async (sheet) => {
        const out: TableInfo[] = []
        const rels = await this.pkg.rels(sheet.path).catch(() => undefined)
        for (const r of rels?.values() ?? []) {
          if (!r.type.endsWith('/table') || r.external || !this.pkg.has(r.target)) continue
          const t = await this.pkg.xml(r.target, false).catch(() => undefined)
          const info = t && tableInfo(t, sheet.name, r.target)
          if (info) out.push(info)
        }
        return out
      }),
    )
    this.names = names
    this.tables = perSheet.flat()
    this.pivots = await readPivots(this.pkg, this.sheets, this.date1904).catch(() => [])
    this.calc.namesChanged()
  }

  /** the filters of `of` (the tables as they were last asked about), by the name of their sheet */
  private listed: { of: TableInfo[]; by: Map<string, Merge[]> } = { of: [], by: new Map() }

  /**
   * Which rows under the filter's header every criterion of values lets through (1) or not (0), by row from the
   * first one under the header. A row passes a column when what its cell shows is one of the column's values
   * (letter case apart, as in Excel; '' is a cell that shows nothing). `but`: a column left out.
   */
  async filterPass(d: SheetData, f: Merge, cols: Map<number, FilterCol>, but = -1): Promise<Uint8Array> {
    const pass = new Uint8Array(Math.max(0, f.r1 - f.r0)).fill(1)
    for (const [c, crit] of cols) {
      if (c === but || !('shown' in crit)) continue
      const zeros = new Set<string>()
      const before = new Map<string, Set<string>>()
      const { text } = await this.shownCol(d, c, f.r0 + 1, f.r1, zeros, before)
      const want = new Set(withZeros(crit.shown, text, zeros, before).map((v) => v.toLowerCase()))
      for (let i = 0; i < pass.length; i++) if (pass[i] && !want.has(text[i].toLowerCase())) pass[i] = 0
    }
    return pass
  }

  /** the lines of the grouped rows of a sheet, and of those that stand for a collapsed group, in order */
  private rowLines(d: SheetData): OutlineLine[] {
    const rows: OutlineLine[] = []
    for (const [i, a] of d.rowAttrs) {
      const level = levelOf(a.x)
      const collapsed = a.x?.collapsed === '1' || a.x?.collapsed === 'true'
      if (level > 0 || collapsed) rows.push({ i, level, collapsed, hidden: d.rowHidden(i, a), px: a.ht !== undefined ? Math.round((a.ht * 4) / 3) : (d.autoRowH.get(i) ?? d.defaultRowH) })
    }
    return rows.sort((a, b) => a.i - b.i)
  }

  /** the rows of the groups of a sheet that are shut (`shutRows`) */
  shutRows(d: SheetData): [number, number][] {
    const lines = this.rowLines(d)
    return shutRows(lines, groupsOf(lines, d.summaryBelow))
  }

  /**
   * Which hidden rows of a sheet stay so when a group over them opens. A row a fold hid comes back, one it found hidden
   * stays (`RowAttrs.fold`). Of one no fold has been asked about (hidden in the file as opened, or by hand), a filter
   * decides: the sheet's own or that of a table on it, by the criteria as they read the cells now. A color or an icon
   * cannot be asked of a cell: such a filter keeps the rows it covers, but not those of a group that is shut, whose
   * `+` brings them back. Without a criterion a filter keeps no row (`filtered.ts`).
   */
  async staysHidden(sheet: number, d: SheetData): Promise<(r: number) => boolean> {
    const lists: { f: Merge; cols: Map<number, FilterCol> }[] = d.filter ? [{ f: d.filter, cols: d.filterCols }] : []
    for (const t of this.tables) {
      if (!t.filter || !t.part || t.sheet !== this.sheets[sheet]?.name) continue
      const part = await this.pkg.xml(t.part, false).catch(() => undefined)
      if (part) lists.push({ f: t.filter, cols: tableCriteria(part, t.filter) })
    }
    const out: { f: Merge; pass?: Uint8Array }[] = []
    for (const { f, cols } of lists) {
      const set = [...cols].filter(([, x]) => !('bare' in x && x.bare))
      if (!set.length) continue
      if (set.some(([, x]) => 'kept' in x && !x.test)) {
        out.push({ f })
        continue
      }
      const pass = await this.filterPass(d, f, cols)
      for (const [c, x] of set) {
        if (!('kept' in x)) continue
        const lets = criterionTest(x.test!, this.date1904)
        const { text, num } = await this.shownCol(d, c, f.r0 + 1, f.r1)
        for (let i = 0; i < pass.length; i++) if (pass[i] && !lets(text[i], num[i])) pass[i] = 0
      }
      out.push({ f, pass })
    }
    const shut = out.some((x) => !x.pass) ? this.shutRows(d) : []
    return (r) => {
      const a = d.rowAttrs.get(r)
      if (a?.kept || a?.fold === 'was') return true
      return a?.fold !== 'hid' && out.some(({ f, pass }) => filteredRow([f], r, true) && (pass ? !pass[r - f.r0 - 1] : !inRuns(shut, r)))
    }
  }

  /** the grouped rows and columns of a sheet (read to its end), null where there are none */
  async outline(sheet: number): Promise<SheetOutline | null> {
    const d = this.sheetsData.get(sheet)
    if (!d?.done) return null
    const rows = this.rowLines(d)
    const cols: OutlineLine[] = []
    for (const ci of d.colInfo) {
      const level = levelOf(ci.x)
      const collapsed = ci.x?.collapsed === '1' || ci.x?.collapsed === 'true'
      if (level > 0 || collapsed) for (let i = ci.min; i <= Math.min(ci.max, MAX_COL - 1); i++) cols.push({ i, level, collapsed, hidden: !ci.w, px: ci.w || ci.prevW || d.defaultColW })
    }
    if (!rows.some((l) => l.level) && !cols.some((l) => l.level)) return null
    cols.sort((a, b) => a.i - b.i)
    if (rows.some((l) => l.hidden)) {
      const out = await this.staysHidden(sheet, d)
      for (const l of rows) if (l.hidden && out(l.i)) l.filtered = true
    }
    return { rows, cols, below: d.summaryBelow, right: d.summaryRight }
  }

  /** the cells of the filters of the tables on a sheet (asked for each hidden row a `SUBTOTAL` reads: worked out once) */
  tableFilters(index: number): Merge[] {
    if (this.listed.of !== this.tables) {
      const by = new Map<string, Merge[]>()
      for (const t of this.tables) {
        if (!t.filter) continue
        const on = by.get(t.sheet)
        if (on) on.push(t.filter)
        else by.set(t.sheet, [t.filter])
      }
      this.listed = { of: this.tables, by }
    }
    return this.listed.by.get(this.sheets[index]?.name ?? '') ?? []
  }

  /** the last data cell of each table of a sheet that takes a new row from Tab there (none where the sheet is protected) */
  tableEnds(index: number): TableEnd[] {
    const d = this.sheetsData.get(index)
    const on = this.sheets[index]?.name
    if (!d || d.protection || d.pages) return []
    return this.tables.filter((t) => t.sheet === on && !t.bound && t.r1 - t.totals >= t.r0 + t.headers).map((t) => ({ table: t.name, r: t.r1 - t.totals, c: t.c1, c0: t.c0, ...(t.totals ? { totals: true } : {}) }))
  }

  /** the cells of a protected sheet that can be typed in; undefined: it is not protected */
  unlocked(sheet: number, d: SheetData): UnlockedRows[] | undefined {
    return d.protection && !d.pages ? unlockedCells(d, this.styles.xfs, this.editRanges(sheet, d)) : undefined
  }

  private editRangesAt = new WeakMap<SheetData, { rev: number; ranges: EditRanges }>()

  /** the ranges of the protected sheet `d` everyone may edit, where they are now; undefined: it has none */
  editRanges(sheet: number, d: SheetData): EditRanges | undefined {
    if (!d.editRanges.length) return undefined
    let had = this.editRangesAt.get(d)
    if (had?.rev !== this.followRev) {
      const { path } = this.sheets[sheet]
      const shifts = this.followLog.slice(this.followSince.get(path) ?? 0).flatMap((c) => (c.kind === 'shift' && c.path === path ? [c.shift] : []))
      this.editRangesAt.set(d, (had = { rev: this.followRev, ranges: new EditRanges(d.editRanges, shifts) }))
    }
    return had.ranges
  }

  /**
   * Whether the sheet is protected and what cell `key` holds is not to be told: its format says "Hidden". A file says
   * after the rows whether a sheet is protected: until it was read to its end, it is taken for one that is.
   */
  hides(d: SheetData, key: number): boolean {
    if (!d.protection && d.done && !d.error) return false
    const r = Math.floor(key / MAX_COL)
    const row = d.rows[r]
    const k = row ? colAt(row, key % MAX_COL) : 0
    return !!row && row[k] === key % MAX_COL && !!this.styles.xfs[row[k + 3] as number]?.hidden
  }

  /** the cells of every filter on a sheet, its own and those of its tables: what hides a row there (`filtered.ts`) */
  filters(index: number): Merge[] {
    const own = this.sheetsData.get(index)?.filter
    return own ? [own, ...this.tableFilters(index)] : this.tableFilters(index)
  }

  meta(): WorkbookMeta {
    return {
      sheets: this.sheets,
      styles: this.styles.xfs.map((x) => x.css),
      formats: this.styles.xfs.map((x) => x.numFmt),
      local: Object.fromEntries(this.styles.xfs.flatMap((x, i) => (x.local ? [[i, x.local]] : []))),
      baseFont: this.styles.baseFont,
      digit: this.styles.digit,
      date1904: this.date1904,
      ...(this.active ? { active: this.active } : {}),
      ...(this.chartSheets.length ? { chartSheets: this.chartSheets } : {}),
      ...(this.activeChart ? { activeChart: this.activeChart } : {}),
      ...(this.tabColorsLater ? { tabColorsLater: true } : {}),
    }
  }

  /** the color of a part of a rich text */
  private runColor(a: Attrs): string | undefined {
    return sheetColor({ a } as XEl, this.theme)
  }

  /** the parts of the inline texts asked for so far, by what the cells hold of them (null: a text of one font) */
  private inlineRuns = new WeakMap<CellXtra, TextRun[] | null>()

  /**
   * The parts with a font of their own of the text `v` of cell `key`, stored in the cell itself (`<is>`): read as a
   * shared string is, when it is shown first. Undefined: it has none, or the cell holds another text by now.
   */
  private richInline(d: SheetData, key: number, v: string): TextRun[] | undefined {
    const x = xtraOf(d.xtra, key, T_STR, v)
    if (!x?.is || d.formulas.has(key) || d.depOf.has(key)) return undefined
    let runs = this.inlineRuns.get(x)
    if (runs === undefined) {
      const h = new SstHandler((a) => this.runColor(a))
      try {
        const p = new SaxParser(h)
        p.write(`<si>${x.is}</si>`)
        p.end()
      } catch {
        // (what another copy of a room sent is not XML: the plain text)
      }
      // (nor are parts that say another text than the cell)
      runs = (h.strings[0] === v && h.rich.get(0)) || null
      this.inlineRuns.set(x, runs)
    }
    return runs ?? undefined
  }

  /** the content of the `<si>` of each shared string in `of`, as the file has it: read again, for the few asked */
  async sharedRuns(of: Set<number>): Promise<Map<number, string>> {
    const rel = relOfType(this.rels, 'sharedStrings')
    if (!of.size || !rel || !this.pkg.has(rel.target)) return new Map()
    const h = new SstHandler((a) => this.runColor(a), of)
    await parseXmlStream(await this.pkg.stream(rel.target), h)
    return h.kept
  }

  private loadSst(onProgress?: (loaded: number, total: number) => void): Promise<void> {
    if (!this.sstLoading) {
      this.sstLoading = (async () => {
        const rel = relOfType(this.rels, 'sharedStrings')
        if (!rel || !this.pkg.has(rel.target)) return
        const h = new SstHandler((a) => this.runColor(a))
        this.sst = h.strings
        this.rich = h.rich
        await parseXmlStream(await this.pkg.stream(rel.target, onProgress), h)
      })()
    }
    return this.sstLoading
  }

  /**
   * Streams a sheet into memory, reporting progress so the UI can grow while parsing.
   * Calling again for a loaded sheet replays its state; for a sheet still parsing (for another caller) the state is
   * reported once the parse is done — its header isn't known before, and the view keeps the first header it gets.
   */
  loadSheet(index: number, emit: (p: SheetProgress) => void, onBytes?: (phase: string, loaded: number, total: number) => void): Promise<void> {
    const existing = this.sheetsData.get(index)
    if (existing) {
      if (existing.loading && !existing.done) {
        // (one who asks while it is read sees it grow as the first does: a sheet may be read for another's sake)
        existing.hearing.push({ emit, onBytes })
        const path = this.sheets[index]?.path
        // (where the sheet is now: sheets may be moved while it is read)
        const now = () => this.snapshot(this.sheets.findIndex((s) => s.path === path), existing, rowSizesOf(existing), true)
        if (existing.headed) emit(now())
        return existing.loading.then(() => emit(now()))
      }
      emit(this.snapshot(index, existing, rowSizesOf(existing), true))
      return existing.loading ?? Promise.resolve()
    }
    const d = new SheetData(this.styles.digit)
    // (the table of styles as it is then: it grows with what is edited)
    if (this.precisionAsShown) d.asShown = (v, style) => roundAsShown(v, this.styles.xfs[style]?.numFmt)
    this.sheetsData.set(index, d)
    d.hearing.push({ emit, onBytes })
    const path = this.sheets[index]?.path
    const tell = (p: SheetProgress) => {
      // (where the sheet is now: sheets may be moved while it is read)
      const sheet = this.sheets.findIndex((s) => s.path === path)
      for (const x of d.hearing) x.emit({ ...p, sheet })
    }
    const bytes = (phase: string, loaded: number, total: number) => d.hearing.forEach((x) => x.onBytes?.(phase, loaded, total))
    d.loading = (async () => {
      const info = this.sheets[index]
      if (!info) throw new Error(`No sheet #${index}`)
      try {
        await this.loadSst((l, t) => bytes('strings', l, t))
        let sentHeader = false
        let last = 0
        let stale = false
        // the view grows while the sheet parses: the header as soon as it is known, then every 150 ms
        const report = async (ready: boolean, sizes: () => [number, number][]) => {
          const now = Date.now()
          if (!sentHeader && ready) {
            sentHeader = d.headed = true
            tell(this.snapshot(index, d, sizes(), true))
            last = now
            await new Promise((r) => setTimeout(r, 0))
          } else if (now - last > 150) {
            last = now
            tell(this.snapshot(index, d, sizes(), false))
            await new Promise((r) => setTimeout(r, 0))
          }
        }
        const loader = this.loaders.get(info.path)
        let sizes: [number, number][] = []
        if (loader) {
          // the rows come from somewhere else than the sheet's XML (a text file being imported)
          const rep: LoadReport = {
            chunk: () => report(true, () => []),
            reset: () => {
              stale = true
            },
            bytes: (l, t) => bytes('sheet', l, t),
          }
          await loader(d, rep)
        } else {
          const h = new SheetHandler(d, this.styles.xfs.map((x) => x.fontPt), this.styles.xfs[0]?.fontPt ?? 11, (cm) => this.dynamicCm.has(cm), this.formulaBook().names)
          await parseXmlStream(await this.pkg.stream(info.path, (l, t) => bytes('sheet', l, t)), h, {
            onChunk: () => report(h.headerReady, () => h.newSizes.splice(0)),
          })
          sizes = h.newSizes.splice(0)
        }
        // (one form of the columns, whatever runs the file cut them in: see `joinCols`)
        d.colInfo = joinCols(d.colInfo)
        const rels = await this.pkg.rels(info.path).catch(() => undefined)
        readPlaces(d, rels)
        if ([...(rels?.values() ?? [])].some((r) => !r.external && r.type.endsWith('/drawing'))) d.measure = measureOf(d)
        watchDataTables(d)
        d.done = true
        tell({ ...this.snapshot(index, d, sizes, !sentHeader), merges: d.merges, ...(stale ? { recalc: true } : {}) })
        d.hearing = []
        // files written by libraries often omit cached formula results, or hold zeros and say to compute: they are computed
        if (d.uncached.length || d.clock || (this.fullCalc && (d.formulas.size || d.depOf.size))) {
          void this.computeStale().then(() => {
            // (where the sheet is now: sheets may have been added or moved meanwhile; nowhere when it was deleted)
            const now = this.sheets.findIndex((s) => s.path === info.path)
            if (now >= 0) emit({ ...this.snapshot(now, d, [], false), recalc: true })
          })
        }
      } catch (e) {
        d.done = true
        d.error = readable(e).message
        tell({ ...this.snapshot(index, d, [], true), error: d.error })
        d.hearing = []
      }
    })()
    return d.loading
  }

  private stale?: Promise<void>

  /**
   * What the formulas of the cells `asked` (by sheet name) give, where that is a text; the others' results are not
   * taken, and no other formula's. Every value the file holds is read as it is stored.
   */
  async textsAt(asked: ReadonlyMap<string, ReadonlySet<number>>): Promise<Map<string, Map<number, string>>> {
    await Promise.all(this.sheets.map((s) => this.loadSheet(s.index, () => {})))
    await this.settled()
    const wanted: { sheet: number; key: number }[] = []
    const cells: { sheet: number; key: number }[] = []
    const lost: { sheet: number; key: number }[] = []
    for (const [sheet, d] of this.sheetsData) {
      const keys = asked.get(this.sheets[sheet].name)
      if (!keys || d.error) continue
      expandShared(d)
      for (const key of keys) {
        wanted.push({ sheet, key })
        if (d.formulas.has(key)) cells.push({ sheet, key })
      }
      // (a cell of an array formula has its value from the formula in the first one. Only a cell without a formula of
      // its own is one, and no more is gone through than the array or those cells have: there may be many of both)
      const loose = new Set([...keys].filter((k) => !d.formulas.has(k)))
      if (!loose.size) continue
      const inside = (k: number, rg: Merge) => Math.floor(k / MAX_COL) >= rg.r0 && Math.floor(k / MAX_COL) <= rg.r1 && k % MAX_COL >= rg.c0 && k % MAX_COL <= rg.c1
      const takes = (rg: Merge) => {
        const before = loose.size
        if ((rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) > before) {
          for (const k of loose) if (inside(k, rg)) loose.delete(k)
        } else for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) loose.delete(r * MAX_COL + c)
        return loose.size < before
      }
      for (const [key, rg] of d.arrays) if (d.formulas.has(key) && takes(rg) && !keys.has(key)) cells.push({ sheet, key })
      // (and the ones left are of a formula that could not be written: it names another file, say)
      for (const key of loose) lost.push({ sheet, key })
    }
    this.calc.invalidate()
    const out = new Map<string, Map<number, string>>()
    for (const { sheet, key, text } of this.calc.textsOf(cells, wanted, lost)) {
      const name = this.sheets[sheet].name
      let texts = out.get(name)
      if (!texts) out.set(name, (texts = new Map()))
      texts.set(key, text)
    }
    return out
  }
  /** told the values of a sheet changed after it was read (computed in the background): the views read its cells again */
  onValues?: (p: SheetProgress) => void

  /** whether values are being computed after reading sheets (`computeStale`) */
  get computing(): boolean {
    return !!this.stale
  }

  /** whether the cells of a sheet hold the values they will: none of its formulas is yet to be computed */
  finalValues(d: SheetData): boolean {
    return !this.fullCalc && !d.uncached.length && !(d.clock && !d.calculated)
  }

  private restyling = { restyled: new Set<SheetData>(), recalc: new Set<SheetData>() }

  /**
   * A look of the sheet `d` waits for the sheets `need` and for values being computed: once they are in, `onValues`
   * says the sheet is to be read again (`what`: its look, or what its cells hold too).
   */
  restyleLater(d: SheetData, need: number[], what: 'restyled' | 'recalc' = 'restyled') {
    const waiting = this.restyling[what]
    if (waiting.has(d)) return
    waiting.add(d)
    void (async () => {
      try {
        await Promise.all(need.map((i) => this.loadSheet(i, () => {})))
        await this.settled()
        // (after the reply to the block that asked)
        await new Promise((r) => setTimeout(r, 0))
      } finally {
        waiting.delete(d)
      }
      const now = [...this.sheetsData].find(([, x]) => x === d)?.[0]
      if (now !== undefined) this.onValues?.({ ...this.snapshot(now, d, [], false), [what]: true })
    })().catch((e: Error) => console.warn(`[office-engine] ${what === 'recalc' ? 'a link' : 'conditional formats'} not shown:`, e.message))
  }

  /**
   * Computes the formulas the file gives no value for (all of them when it says to compute on load). In one pass
   * over the workbook, every sheet read first: a formula may read any sheet, and one computed before what it reads
   * would be wrong.
   */
  private computeStale(): Promise<void> {
    const run = async () => {
      await Promise.all(this.sheets.map((s) => this.loadSheet(s.index, () => {})))
      const cells: { sheet: number; key: number }[] = []
      let clock = false
      for (const [sheet, d] of this.sheetsData) {
        if (!d.done || d.error) continue
        if (this.fullCalc && !d.calculated) {
          expandShared(d)
          for (const key of d.formulas.keys()) cells.push({ sheet, key })
        } else for (const key of d.uncached) cells.push({ sheet, key })
        if (d.clock && !d.calculated) clock = true
        d.uncached = []
        d.calculated = true
      }
      if (!cells.length && !clock) return
      this.calc.invalidate()
      const sheets = this.calc.computeMissing(cells, clock)
      // what computing them built (a parsed formula per cell) is not kept for a document that may only be read
      this.calc.invalidate(true)
      // the sheets shown meanwhile show the values as they are now
      this.valuesChanged(sheets)
    }
    // one at a time; a sheet read after a pass (added, imported) gets the next
    const next = (this.stale ?? Promise.resolve()).then(run, run)
    this.stale = next
    void next.finally(() => {
      if (this.stale === next) this.stale = undefined
    })
    return next
  }

  /** tells the views that formulas of `sheets` were computed outside an edit */
  valuesChanged(sheets: Iterable<number>) {
    for (const i of sheets) {
      const d = this.sheetsData.get(i)
      if (d?.done) this.onValues?.({ ...this.snapshot(i, d, [], false), recalc: true })
    }
  }

  /** resolves once the values being computed after reading sheets are in (`computeStale`) */
  async settled(): Promise<void> {
    while (this.stale) await this.stale.catch(() => {})
  }

  /** loads the sheets whose rows come from a loader (an imported text file) and are not in yet: saving writes them from the model */
  async loadPending(): Promise<void> {
    const pending = this.sheets.filter((s) => this.loaders.has(s.path) && !this.sheetsData.get(s.index)?.done)
    await Promise.all(pending.map((s) => this.loadSheet(s.index, () => {})))
  }

  /** the color the attributes of a styles part's `<color>` say (`#rrggbb`); undefined: the automatic one */
  colorOf(a: Record<string, string>): string | undefined {
    return sheetColor({ a } as unknown as XEl, this.theme, this.indexedColors)
  }

  private snapshot(sheet: number, d: SheetData, rowSizes: [number, number][], header: boolean): SheetProgress {
    const p: SheetProgress = { sheet, rows: d.maxRow + 1, cols: d.maxCol + 1, rowSizes, done: d.done, ...(d.pages ? { paged: true } : {}) }
    if (header) {
      p.colInfo = d.colInfo
      p.defaultColW = d.defaultColW
      p.defaultRowH = d.defaultRowH
      if (d.zeroHeight) p.zeroHeight = true
      p.frozen = d.frozen
      p.gridLines = d.gridLines
      p.showFormulas = d.showFormulas
      p.zoom = d.zoom
      p.headings = d.headings
      p.rtl = d.rtl
      // (a sheet that is read says its tab's color itself)
      const tab = d.tabColor && sheetColor({ a: d.tabColor } as unknown as XEl, this.theme, this.indexedColors)
      if (tab && this.sheets[sheet]) this.sheets[sheet].tabColor = tab
      if (this.tabColorsLater) p.tabColor = tab ?? null
    }
    if (d.done) {
      p.merges = d.merges
      p.filter = sheetFilter(d)
      p.tableFilters = this.tableFilters(sheet)
      p.tableEnds = this.tableEnds(sheet)
      p.unlocked = this.unlocked(sheet, d)
      // (blocks read while the sheet came in say nothing of its conditional formats, which follow its rows)
      if (d.ruled) p.restyled = true
    }
    if (d.error) p.error = d.error
    return p
  }

  /**
   * Refuses what would write a sheet out while its load has failed: the rows that did not arrive would be gone from
   * what is written, without a word.
   */
  denyPartial(sheet: number): void {
    const d = this.sheetsData.get(sheet)
    if (!d?.error) return
    throw new Error(
      `Sheet “${this.sheets[sheet]?.name}” did not load completely (${(d.maxRow + 1).toLocaleString()} rows arrived: ${d.error}). Saving or exporting it would leave out the rest: open the file again.`,
    )
  }

  /** rows [r0, r1] of a sheet in memory (a sheet whose rows are read from its file by pages); throws when they cannot all be */
  async ensure(d: SheetData, r0: number, r1: number): Promise<void> {
    if (d.pages) await d.pages.ensure(Math.max(0, r0), r1)
  }

    /** a number as a cell of format `xf` shows it to a reader of `signs` (`ShownSigns`; none: as the file writes it) */
  private formatted(v: number, xf: { numFmt?: string; local?: 14 | 22 } | undefined, signs?: ShownSigns): Formatted {
    return formatValue(v, this.shownFormat(xf, signs), this.date1904, false, signs)
  }

  /**
   * Formatted cells for rows [r0, r1); `looks`: with what the conditional formats and table styles make of them
   * (`RowOut.cf`). `formulas`: also what a sheet that shows its formulas draws (`RowOut.drawn`).
   */
  async block(sheet: number, r0: number, r1: number, looks: boolean | 'whole' = false, signs?: ShownSigns, formulas = false): Promise<BlockOut> {
    const d = this.sheetsData.get(sheet)
    const rows: RowOut[] = []
    if (!d) return { sheet, r0, r1, rows, complete: false }
    await this.ensure(d, r0, r1 - 1)
    const xfs = this.styles.xfs
    // (rows past the last cell may have a format of their own)
    const end = d.rowAttrs.size ? r1 : Math.min(r1, Math.max(d.maxRow + 1, d.rows.length))
    for (let r = r0; r < end; r++) {
      const row = d.rows[r]
      const x = d.rowAttrs.size ? d.rowAttrs.get(r)?.x : undefined
      const own = x && (x.customFormat === '1' || x.customFormat === 'true') ? Number(x.s ?? 0) || 0 : undefined
      const fixed = d.rowAttrs.size && rowKeepsHeight(d.rowAttrs.get(r))
      if (!row) {
        // (an empty row is told of too when it has a height of its own, or is hidden: the view fits the others)
        if (own || fixed) rows.push({ r, cells: [], ...(own ? { s: own } : {}), ...(fixed ? { fixed } : {}) })
        continue
      }
      const cells: CellOut[] = []
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        const t = row[k + 1] as number
        const v = row[k + 2]
        const s = row[k + 3] as number
        const xf = xfs[s] ?? xfs[0]
        switch (t) {
          case T_NUM: {
            const f = this.formatted(v as number, xf, signs)
            cells.push(numberCell(c, s, f, looks ? (v as number) : undefined))
            break
          }
          case T_SST: {
            const str = this.sst[v as number] ?? ''
            const text = formatText(str, xf.numFmt)
            const runs = text === str ? this.rich.get(v as number) : undefined
            cells.push(runs ? [c, text, s, 0, undefined, runs] : [c, text, s, 0])
            break
          }
          case T_STR: {
            const text = formatText(v as string, xf.numFmt)
            const runs = d.xtra.size && text === v ? this.richInline(d, r * MAX_COL + c, v) : undefined
            cells.push(runs ? [c, text, s, 0, undefined, runs] : [c, text, s, 0])
            break
          }
          case T_BOOL:
            cells.push([c, formatText(v ? 'TRUE' : 'FALSE', xf.numFmt), s, 2])
            break
          case T_ERR:
            cells.push([c, v as string, s, 2])
            break
          case T_DATE: {
            // a date a library wrote as ISO text: shown with the number format of the cell, else as the text
            const serial = xf.numFmt && xf.numFmt !== 'General' ? isoToSerial(v as string, this.date1904) : null
            if (serial === null) cells.push([c, (v as string).replace('T00:00:00', '').replace('T', ' ').replace(/Z$/, ''), s, 1])
            else {
              const f = this.formatted(serial, xf, signs)
              cells.push(numberCell(c, s, f, looks ? serial : undefined))
            }
            break
          }
          default:
            cells.push([c, '', s, 0])
        }
        const out = cells[cells.length - 1]
        // held: it shows nothing, yet has a formula, or a value (hidden by its format) that is not an empty text,
        // however the file stores one. A shared formula's cells have their own text only once they are written out:
        // until then they are in `depOf`.
        const blank = t === T_EMPTY || v === '' || (t === T_SST && !this.sst[v as number])
        if (out[1] === '' && (!blank || d.formulas.has(r * MAX_COL + c) || (!d.sharedExpanded && d.depOf.has(r * MAX_COL + c)))) cells[cells.length - 1] = out[7] || out[8] !== undefined ? [c, '', s, out[3], out[4], undefined, 1, out[7], out[8]] : [c, '', s, out[3], out[4], undefined, 1]
      }
      rows.push({ r, cells, ...(own ? { s: own } : {}), ...(fixed ? { fixed } : {}) })
    }
    if (formulas) this.showingFormulas(d, r0, r1, rows)
    // rows of a page the scan has not passed yet are not known
    const known = d.pages && !d.pages.complete ? Math.min(d.maxRow, d.pages.scanned - 1) : d.maxRow
    // (where the sheet shows no zeros, a number or a formula's result that is 0 has its text hidden, as a bar that stands
    // for the value hides it: the value stays for what reads, copies and exports it)
    const zeros: [RowOut, number[]][] = looks && !d.zeros ? rows.map((x) => [x, zeroCols(d.rows[x.r])]) : []
    const ruled = looks && mayHaveRules(this, sheet, d) && (await addLooks(this, sheet, d, r0, r1, rows, looks === 'whole', signs))
    // (under the conditional formats, so after them; stripes and edges depend on other rows, as a rule may: `cond`)
    const tabled = looks && (await addTableLooks(this, sheet, d, r0, r1, rows))
    for (const [row, cols] of zeros) if (cols.length) row.cf = hiding(row.cf ?? [], cols)
    return { sheet, r0, r1, rows, complete: d.done || r1 <= known, ...(d.customRowH ? { setRows: true } : {}), ...(ruled || tabled ? { cond: true } : {}) }
  }

  /**
   * Gives `rows` their cells as a sheet that shows its formulas draws them (`RowOut.drawn`), all as text: a formula as it is typed (that of a
   * hidden cell stays out, its value stands), an array formula in braces in each of its cells, any other value
   * without its number format (a date is its number).
   */
  private showingFormulas(d: SheetData, r0: number, r1: number, rows: RowOut[]): void {
    const arrays = new Map<number, number>()
    for (const [anchor, g] of d.arrays) {
      if (d.dynamic.has(anchor)) continue
      for (let r = Math.max(r0, g.r0); r <= Math.min(r1 - 1, g.r1); r++) for (let c = g.c0; c <= g.c1; c++) arrays.set(r * MAX_COL + c, anchor)
    }
    for (const row of rows) {
      const stored = d.rows[row.r]
      if (!stored) continue
      // (`row.cells` are the stored ones, one of four values each, in the same order)
      row.drawn = row.cells.map((out, i): CellOut => {
        const key = row.r * MAX_COL + out[0]
        const anchor = arrays.get(key)
        const at = anchor ?? key
        const text = this.hides(d, at) || this.hides(d, key) ? undefined : formulaAt(d, at)
        if (text) {
          const formula = '=' + stripFunctionPrefixes(text)
          return [out[0], anchor === undefined ? formula : `{${formula}}`, out[2], 0]
        }
        const t = stored[i * 4 + 1] as number
        const v = stored[i * 4 + 2]
        const date = t === T_DATE ? isoToSerial(v as string, this.date1904) : null
        const n = t === T_NUM ? (v as number) : date
        // (to the 15 digits Excel has)
        if (n !== null) return [out[0], String(Number(n.toPrecision(15))), out[2], 0]
        // (a text is itself: a format may have put words around it)
        const own = t === T_SST ? this.sst[v as number] : t === T_STR ? (v as string) : undefined
        return own === undefined || own === out[1] ? out : [out[0], own, out[2], 0]
      })
    }
  }

  /** what cell (r, c), a number or a date, shows to a reader of `signs`; undefined: it is neither. The row is in memory. */
  labelAt(d: SheetData, r: number, c: number, signs: ShownSigns): string | undefined {
    const row = d.rows[r]
    for (let k = 0; row && k < row.length; k += 4) {
      if (row[k] !== c) continue
      const value = this.listValue(row, k, signs)
      return value?.label
    }
    return undefined
  }

  /**
   * What the cells of column `col` show in rows [r0, r1] ('' where a row has none), and the numbers behind them (NaN
   * where the cell is not one): what the sheet's filter compares, and lists in order. `zeros` gets what those below 0
   * show that show as zero does; `before` what they showed up to 0.24.0 where that was another text (see `withZeros`).
   */
  async shownCol(d: SheetData, col: number, r0: number, r1: number, zeros?: Set<string>, before?: Map<string, Set<string>>): Promise<{ text: string[]; num: Float64Array }> {
    const n = Math.max(0, r1 - r0 + 1)
    const text = new Array<string>(n).fill('')
    const num = new Float64Array(n).fill(NaN)
    if (!n) return { text, num }
    await this.ensure(d, r0, r1)
    const xfs = this.styles.xfs
    const zeroAs = new Map<string | undefined, string>()
    for (let i = 0; i < n; i++) {
      const row = d.rows[r0 + i]
      if (!row) continue
      let k = 0
      while (k < row.length && row[k] !== col) k += 4
      if (k >= row.length) continue
      const t = row[k + 1] as number
      const v = row[k + 2]
      const xf = xfs[row[k + 3] as number] ?? xfs[0]
      if (t === T_NUM) {
        text[i] = formatValue(v as number, xf.numFmt, this.date1904).text
        num[i] = v as number
        if (zeros && num[i] < 0) {
          if (!zeroAs.has(xf.numFmt)) zeroAs.set(xf.numFmt, formatValue(0, xf.numFmt, this.date1904).text)
          if (zeroAs.get(xf.numFmt) === text[i]) zeros.add(text[i])
        }
        // (one that shows nothing now is no longer told from an empty cell)
        if (before && text[i]) for (const was of shownBefore(num[i], xf.numFmt, text[i], this.date1904)) before.set(was, (before.get(was) ?? new Set()).add(text[i]))
      } else if (t === T_SST) text[i] = formatText(this.sst[v as number] ?? '', xf.numFmt)
      else if (t === T_STR) text[i] = formatText(v as string, xf.numFmt)
      else if (t === T_BOOL) {
        const own = v ? 'TRUE' : 'FALSE'
        text[i] = formatText(own, xf.numFmt)
        if (before && text[i] && text[i] !== own) before.set(own, (before.get(own) ?? new Set()).add(text[i]))
      } else if (t === T_ERR) text[i] = v as string
      else if (t === T_DATE) {
        const serial = xf.numFmt && xf.numFmt !== 'General' ? isoToSerial(v as string, this.date1904) : null
        text[i] = serial === null ? (v as string).replace('T00:00:00', '').replace('T', ' ').replace(/Z$/, '') : formatValue(serial, xf.numFmt, this.date1904).text
        if (serial !== null) num[i] = serial
      }
    }
    return { text, num }
  }

  /**
   * Count and sum of the cells in `range` (the values the file / the last edit holds, not their shown text), for the
   * status bar. Cells holding text count but do not add to the sum; dates add by their serial, as SUM does. The rows
   * the sheet's filter hides are left out, as Excel's status bar does (rows hidden by hand still count). A sheet read
   * by pages is read up to `pagedLimit` rows from the first of the range: past that the figures say `partial`.
   */
  async stats(sheet: number, range: Range | Range[], pagedLimit = STATS_PAGED_ROWS, look: { at?: { r: number; c: number }; signs?: ShownSigns } = {}): Promise<RangeStats> {
    const out: RangeStats = { count: 0, numericCount: 0, sum: 0 }
    const d = this.sheetsData.get(sheet)
    if (!d) return out
    await this.settled()
    // (several ranges: their cells, each once, as bands of rows; a paged sheet is read for so many rows of them)
    let left = pagedLimit
    const bands: Band[] = []
    for (const g of bandsOf(Array.isArray(range) ? range : [range])) {
      const r0 = Math.max(0, g.r0)
      // (to the sheet's own last row: a text file, read by pages or held in memory, can have more rows than a workbook)
      let r1 = Math.min(lastRowOf(g), Math.max(d.maxRow, d.rows.length - 1))
      const cols = g.cols.map(([a, b]): [number, number] => [Math.max(0, a), Math.min(MAX_COL - 1, b)]).filter(([a, b]) => b >= a)
      if (r1 < r0 || !cols.length) continue
      if (d.pages && r1 - r0 + 1 > left) {
        r1 = r0 + left - 1
        out.partial = true
      }
      if (r1 >= r0) bands.push({ r0, r1, cols })
      left -= r1 - r0 + 1
    }
    if (!bands.length) return out
    const filters = this.filters(sheet)
    const hiddenRows = d.rowAttrs.size ? d.rowAttrs : undefined
    const xfs = this.styles.xfs
    // the format the figures are shown in: the active cell's when it is counted, else the first number's
    let first: number | undefined
    let active: number | undefined
    // (summed with what each addition rounds away carried along, Neumaier's way: a thousand times 33333.33 is 33333330)
    let lost = 0
    let before = 0
    const scan = (cols: [number, number][], r: number, row: unknown[]) => {
      if (hiddenRows && filteredRow(filters, r, d.rowHidden(r))) return
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if (!inColumns(cols, c)) continue
        const t = row[k + 1] as number
        const v = row[k + 2]
        const formula = d.formulas.has(r * MAX_COL + c)
        if ((t === T_EMPTY || (t === T_STR && v === '')) && !formula) continue
        out.count++
        if (t === T_ERR) out.errors = (out.errors ?? 0) + 1
        let num: number | undefined
        if (t === T_NUM) num = v as number
        else if (t === T_DATE) {
          const format = xfs[row[k + 3] as number]?.numFmt
          if (format && format !== 'General') num = isoToSerial(v as string, this.date1904) ?? undefined
        }
        if (num !== undefined && Number.isFinite(num)) {
          out.numericCount++
          const sum = out.sum + num
          if (Number.isFinite(sum)) {
            before = out.sum
            lost += Math.abs(out.sum) >= Math.abs(num) ? out.sum - sum + num : num - sum + out.sum
            out.sum = sum
          }
          first ??= row[k + 3] as number
          if (look.at && r === look.at.r && c === look.at.c) active = row[k + 3] as number
        }
      }
    }
    for (const { r0, r1, cols } of bands) {
      // (the same one throughout: a sheet can be made whole meanwhile, and its pages, all in memory then, still say what it has)
      const { pages } = d
      if (!pages) {
        const last = Math.min(r1, d.rows.length - 1)
        for (let r = r0; r <= last; r++) {
          const row = d.rows[r]
          if (row) scan(cols, r, row)
        }
      } else {
        // a sheet too large for memory: a page at a time, like `find`, so a whole-sheet selection does not pin them all
        const { size } = pages
        for (let p = Math.floor(r0 / size); p * size <= r1; p++) {
          const rows = await pages.peek(p)
          const base = p * size
          for (let i = Math.max(0, r0 - base); i < rows.length && base + i <= r1; i++) {
            const row = rows[i]
            if (row) scan(cols, base + i, row)
          }
        }
      }
    }
    if (Number.isFinite(out.sum + lost)) out.sum += lost
    // (0 for numbers that balance, as SUM of them is)
    out.sum = settled(before, out.sum)
    const shown = active ?? first
    if (shown !== undefined) {
      // (said only where it writes something: General, and cells with an error, leave the figures as they are)
      if (Object.keys(this.written(first!, out, look.signs)).length) out.format = first
      Object.assign(out, this.written(shown, out, look.signs))
    }
    return out
  }

  /**
   * The sum and the average of `of`, figures already counted, in the format of the active cell `at` when it holds a
   * number, else of the first number counted: what changes as the active cell moves within a selection, without the
   * selection being counted again.
   */
  async figures(sheet: number, at: { r: number; c: number }, of: Pick<RangeStats, 'sum' | 'numericCount' | 'errors' | 'format'>, signs?: ShownSigns): Promise<Pick<RangeStats, 'sumText' | 'averageText'>> {
    const d = this.sheetsData.get(sheet)
    if (!d) return {}
    await this.settled()
    const size = d.pages?.size
    const row = size ? (await d.pages!.peek(Math.floor(at.r / size)))[at.r % size] : d.rows[at.r]
    let shown = of.format ?? -1
    for (let k = 0; row && k < row.length; k += 4) {
      if (row[k] !== at.c) continue
      const style = row[k + 3] as number
      const format = this.styles.xfs[style]?.numFmt
      if (row[k + 1] === T_NUM || (row[k + 1] === T_DATE && format && format !== 'General')) shown = style
    }
    return this.written(shown, of, signs)
  }

  /** the sum and the average of `of` as a cell in format `style` shows a number: none with an error among the cells, or in General */
  private written(style: number, of: Pick<RangeStats, 'sum' | 'numericCount' | 'errors'>, signs?: ShownSigns): Pick<RangeStats, 'sumText' | 'averageText'> {
    const xf = this.styles.xfs[style]
    const out: Pick<RangeStats, 'sumText' | 'averageText'> = {}
    if (!xf || of.errors || !of.numericCount) return out
    // (15 significant digits, as Excel holds a number)
    const figure = (v: number) => {
      const n = Number(v.toPrecision(15))
      const fmt = elapsedFormat(xf.numFmt, n)
      if (!fmt || fmt === '@' || /^general$/i.test(fmt)) return undefined
      const f = this.formatted(n, fmt === xf.numFmt ? xf : { numFmt: fmt }, signs)
      return f.invalid ? undefined : f.text.trim() || undefined
    }
    const [sum, average] = [figure(of.sum), figure(of.sum / of.numericCount)]
    if (sum !== undefined) out.sumText = sum
    if (average !== undefined) out.averageText = average
    return out
  }

  /**
   * The last row a double click on the fill handle fills down to: the end of the data in the column beside the
   * selection. It writes over nothing further down: where a column being filled holds something, the fill ends above it.
   * What stands right under the selection is filled again (a formula corrected at the top of its column). The rows a
   * filter hides are not filled, and what they hold ends nothing.
   */
  async fillTarget(sheet: number, range: Range): Promise<number | null> {
    const d = this.sheetsData.get(sheet)
    if (!d) return null
    await this.settled()
    const start = range.r1 + 1
    const limit = Math.max(d.maxRow, d.rows.length - 1)
    if (start < 0 || start > limit) return null
    /** the columns of `c0..c1` that hold something in row `r` */
    const held = (r: number, c0: number, c1: number): Set<number> => {
      const out = new Set<number>()
      const row = d.rows[r]
      for (let k = 0; row && k < row.length; k += 4) {
        const c = row[k] as number
        if (c < c0 || c > c1) continue
        const t = row[k + 1] as number
        const v = row[k + 2]
        if (!((t === T_EMPTY || (t === T_STR && v === '')) && !d.formulas.has(r * MAX_COL + c))) out.add(c)
      }
      return out
    }
    const lists = this.filters(sheet)
    // Excel follows the column on the left first, and only falls back to the one on the right
    // when that left column has nothing in the row just below the selection.
    for (const c of [range.c0 - 1, range.c1 + 1]) {
      if (c < 0 || c >= MAX_COL) continue
      if (d.pages) await this.ensure(d, start, start)
      if (!held(start, c, c).size) continue
      let target: number | null = null
      /** the columns being filled that hold something in every row so far */
      let over: Set<number> | undefined
      for (let r = start; r <= limit; r++) {
        if (d.pages) await this.ensure(d, r, r)
        if (!held(r, c, c).size) break
        if (filteredRow(lists, r, d.rowHidden(r))) continue
        const now = held(r, range.c0, range.c1)
        if (over && [...now].some((x) => !over!.has(x))) break
        over = now
        target = r
      }
      return target
    }
    return null
  }

  /** see `totalsFor` */
  async totals(sheet: number, range: Range, whole = false): Promise<TotalAt[]> {
    const d = this.sheetsData.get(sheet)
    if (!d) return []
    await this.settled()
    return totalsFor(d, range, whole, this.filters(sheet), (r0, r1) => this.ensure(d, r0, r1))
  }

  /**
   * The sheet as delimited text (the values as shown), a line per row of the used range less the rows and columns
   * with nothing shown at its end. A Blob: it can be larger than a string should be. Past `limit` characters (a lower
   * bound of its bytes) it fails with a RangeError.
   * `as`: 'csv' or 'tsv': in the form of the text file the sheet was read from when it is one of that kind (`form`),
   * else in the usual one (for CSV: that of a reader of `signs`). Another text is the separator, everything else as usual.
   */
  async text(sheet: number, as: string, limit = Infinity, signs?: ShownSigns): Promise<Blob> {
    const d = this.sheetsData.get(sheet)
    if (!d?.done) throw new Error('Sheet is still loading')
    this.denyPartial(sheet)
    // the values the file gives no result for are being computed: the text has them
    await this.settled()
    let lastR = d.maxRow
    let lastC = d.maxCol
    if (!d.pages) {
      lastR = lastC = -1
      const last = Math.max(d.maxRow, d.rows.length - 1)
      for (let r = 0; r <= last; r++) {
        const row = d.rows[r]
        if (!row) continue
        for (let k = 0; k < row.length; k += 4) {
          const t = row[k + 1]
          if ((t === T_EMPTY || (t === T_STR && row[k + 2] === '')) && !d.formulas.has(r * MAX_COL + (row[k] as number))) continue
          lastR = r
          if ((row[k] as number) > lastC) lastC = row[k] as number
        }
      }
    }
    // a separator or a line break at least per cell: a sheet that cannot fit is refused before it is written
    const tooLarge = () => new RangeError(`The text of the sheet is larger than ${Math.round(limit / (1024 * 1024))} MB`)
    if ((lastR + 1) * (lastC + 2) > limit) throw tooLarge()
    const kind = as === 'csv' || as === 'tsv' ? as : undefined
    const own = kind && [d.form ?? this.form].find((f) => f && ((f.sep === '\t') === (kind === 'tsv') || (kind === 'csv' && f.dialect().directive)))
    const form = own?.dialect() ?? (kind ? plainDialect(kind, signs) : separated(as))
    /** the signs of the numbers that have a format */
    // (in a file, and where the reader has no signs for it, thousands are grouped with a point: what is read back so)
    const comma = signs?.decimal === ',' ? signs : undefined
    const shown = form.decimal === '.' ? undefined : comma && !own && as !== ';' ? comma : { decimal: ',', group: '.', ...(comma?.date ? { date: comma.date } : {}) }
    const encode = form.encoding === 'utf-8' ? undefined : encoderOf(form.encoding)
    // (a letter the file's encoding does not have, or an encoding that is not written: all of it as UTF-8, and it says so)
    const written = (await this.lines(sheet, d, lastR, lastC, form, limit, tooLarge, own, shown, encode)) ?? (await this.lines(sheet, d, lastR, lastC, { ...form, encoding: 'utf-8', bom: true }, limit, tooLarge, own, shown, undefined))!
    const type = form.sep === '\t' ? 'text/tab-separated-values' : 'text/csv'
    return new Blob(written.blobs, { type: written.encoding === 'utf-8' ? type : `${type};charset=${written.encoding}` })
  }

  /** The lines of `text`, encoded; null when the encoding does not have one of the letters.
   * `protect`: on a second pass, how many rows need other separators in their texts quoted. */
  private async lines(sheet: number, d: SheetData, lastR: number, lastC: number, form: TextDialect, limit: number, tooLarge: () => Error, own: FormReader | undefined, signs: ShownSigns | undefined, encode: Encoder | null | undefined, protect = 0): Promise<{ blobs: Blob[]; encoding: string } | null> {
    if (encode === null) return null
    let total = 0
    // the text goes into Blobs every few MB: a Blob lives outside the heap (and on disk, when large), a string does not
    const blobs: Blob[] = []
    let parts: BlobPart[] = []
    let held = 0
    /** the formats of columns of dates by the cells' styles ('': another) */
    const dates = new Map<number, string>()
    const dateColumn = (st: number) => {
      let code = dates.get(st)
      if (code === undefined) dates.set(st, (code = ofDateColumn((code = this.styles.xfs[st]?.numFmt ?? '')) ? code : ''))
      return code
    }
    /** the cells that a formula of another cell fills */
    const filled = new Set<number>()
    for (const g of d.arrays.values()) for (let r = g.r0; r <= Math.min(g.r1, lastR); r++) for (let c = g.c0; c <= Math.min(g.c1, lastC); c++) filled.add(r * MAX_COL + c)
    /** a letter that is not ASCII was written */
    let letters = false
    const step = d.pages?.size ?? 4096
    const blank = writeField('', true, form)
    const blanks = blank + (form.sep + blank).repeat(Math.max(0, lastC))
    // TSV and a file with a sep= directive are read with a known separator.
    let check = !form.directive && form.sep !== '\t' && !protect ? separatorCheck(form) : undefined
    // Even without a row, the file can have a sep= line.
    for (let r0 = 0; r0 <= lastR || (!r0 && form.directive); r0 += step) {
      const r1 = Math.min(r0 + step, lastR + 1)
      const b = await this.block(sheet, r0, r1, false, signs)
      const lines: string[] = []
      let next = r0
      for (const row of b.rows) {
        for (; next < row.r; next++) lines.push(blanks)
        const line = new Array<string>(lastC + 1).fill(blank)
        const raw = d.rows[row.r]
        row.cells.forEach((c, i) => {
          if (c[0] > lastC) return
          const key = row.r * MAX_COL + c[0]
          const from = d.formulas.has(key) || d.depOf.has(key) || filled.has(key) ? 'formula' : d.fromText ? 'text' : 'cell'
          const number = raw?.[i * 4 + 1] === T_NUM && raw[i * 4] === c[0] ? (raw[i * 4 + 2] as number) : undefined
          // (between semicolons only: elsewhere a comma would end the field)
          const mark = (number !== undefined && own?.sep === ';' && d.xtra.size && xtraOf(d.xtra, row.r * MAX_COL + c[0], T_NUM, number)?.mark) || form.decimal
          let out = csvField(c, number, this.styles.xfs[c[2]]?.numFmt, from, mark)
          // (a text file's amounts are written with every digit they have, in their format's form)
          const all = own && number !== undefined ? everyDigit(number, this.shownFormat(this.styles.xfs[c[2]], signs) ?? '') : undefined
          if (all) out = formatValue(number!, all, this.date1904, false, signs).text
          // (shown by its format with the file's mark, where the cell has the other one: `1.10` among decimal commas)
          if (mark !== form.decimal && c[3] !== 0) out = out.replace(/^([^.,]*\d)[.,](\d[^.,]*)$/, `$1${mark}$2`)
          // (what the format of a column of dates does not show would be lost: a formula's number that is no date, a
          // number filled or pasted there)
          const code = own && number !== undefined ? dateColumn(c[2]) : ''
          if (code) {
            const seconds = Math.round(number! * 86400)
            if (number! < (this.date1904 ? 0 : 61)) out = csvField(c, number, undefined, 'text', mark)
            else if (from === 'text' && seconds % 86400) out = formatValue(number!, withTime(code, seconds % 60 !== 0), this.date1904, false, signs).text
          }
          const date = !!form.quotedDates && number !== undefined && this.kindOf(this.styles.xfs[c[2]]?.numFmt ?? '').date
          line[c[0]] = writeField(out, c[3] === 0, form, row.r < protect, date)
        })
        lines.push(line.join(form.sep))
        next++
      }
      for (; next < r1; next++) lines.push(blanks)
      if (!r0) topLines(lines, form)
      // A title or two may stand above the table, even on a previous page. Only quote other separators
      // in the rows the reader samples, and only if it would otherwise choose a different separator.
      if (check) {
        for (let i = 0; i < lines.length; i++) {
          const same = check(lines[i], r0 + i === lastR)
          if (same === undefined) continue
          if (!same) return this.lines(sheet, d, lastR, lastC, form, limit, tooLarge, own, signs, encode, r0 + i + 1)
          check = undefined
          break
        }
      }
      const piece = lines.join(form.eol) + (form.open && r1 > lastR ? '' : form.eol)
      total += piece.length
      if (total > limit) throw tooLarge()
      const bytes = encode?.(piece)
      if (bytes === null) return null
      if (form.ascii && !letters) letters = /[^\x00-\x7f]/.test(piece)
      parts.push((bytes as BlobPart | undefined) ?? piece)
      held += piece.length
      if (held > 1 << 23) {
        blobs.push(new Blob(parts))
        parts = []
        held = 0
      }
    }
    if (parts.length) blobs.push(new Blob(parts))
    // (a file of ASCII letters only does not say what encoding others are in: with some it is marked)
    if (form.bom || letters) blobs.unshift(new Blob([encode ? encode('\uFEFF')! as BlobPart : '\uFEFF']))
    return { blobs, encoding: form.encoding }
  }

  /**
   * The cells whose shown value (or formula) contains `query`, in row order: all of them counted, `limit` of them
   * returned, from the one `part.from` says. While the sheet is read, the rows that are whole are searched.
   */
  async find(sheet: number, query: string, opts: FindOptions = {}, part: FindPart = {}): Promise<FindResult> {
    const limit = part.limit ?? 20_000
    const d = this.sheetsData.get(sheet)
    const out: FindMatch[] = []
    const from = Math.max(0, part.from ?? 0)
    let total = 0
    if (!d || !query) return { matches: out, from, total, rows: 0, done: !!d?.done }
    const done = d.done
    // (the last row of a sheet being read may have more cells coming; of a sheet read by pages, the rows its scan passed are there to be read)
    const known = d.pages && !d.pages.complete ? Math.min(d.maxRow + 1, d.pages.scanned) : Math.max(d.maxRow + 1, d.rows.length)
    const end = done ? known : Math.max(0, known - 1)
    const r0 = Math.max(0, part.r0 ?? 0)
    const signs = signsOf(opts.shown)
    const norm = (t: string) => comparable(spaced(t, signs), opts.matchCase)
    const q = searcher(spaced(query, signs), opts.matchCase)
    // (a number is typed with these alone: a query with a letter is in no such text)
    const digits = /^[\d.,+\-/: %eapm\u2019'\u00a0]*$/i.test(q.literal)
    const xfs = this.styles.xfs
    // (days come again and again in a column of dates: the text of each is made once)
    const days = new Map<number, string>()
    const looks = new Map<number, string>()
    const shown = (v: number, style: number): string => {
      const xf = xfs[style] ?? xfs[0]
      if (!Number.isInteger(v) || !this.kindOf(this.shownFormat(xf, signs)).date) return this.formatted(v, xf, signs).text
      const key = v * 65536 + style
      let text = looks.get(key)
      if (text === undefined) looks.set(key, (text = this.formatted(v, xf, signs).text))
      return text
    }
    if (opts.formulas) expandShared(d)
    const scan = (r: number, row: unknown[]) => {
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        const t = row[k + 1] as number
        const v = row[k + 2]
        const f = opts.formulas && !this.hides(d, r * MAX_COL + c) ? d.formulas.get(r * MAX_COL + c) : undefined
        let text: string
        if (f) text = '=' + stripFunctionPrefixes(f)
        else if (t === T_NUM) text = shown(v as number, row[k + 3] as number)
        else if (t === T_SST) text = this.sst[v as number] ?? ''
        else if (t === T_BOOL) text = v ? 'TRUE' : 'FALSE'
        else if (t === T_EMPTY) text = ''
        else if (t === T_DATE) text = this.dateText(row, k, signs)
        else text = String(v)
        if (!text) continue
        // (what the cell shows, else what its editor has: 1234 for 1,234, all the digits of a rounded number)
        if (!q.has(norm(text), opts.whole) && !(digits && !f && (t === T_NUM || t === T_DATE) && this.typedText(row, k, signs, days, (x) => q.has(x, opts.whole)))) continue
        if (total++ >= from && out.length < limit) out.push({ r, c, text })
      }
    }
    // block by block (a page, of a sheet read by pages), each read for the look only: a look for some time stops after one
    // (the pages of now: a sheet made whole meanwhile still answers by them)
    const { pages } = d
    const size = pages?.size ?? 1024
    const until = part.ms === undefined ? Infinity : performance.now() + part.ms
    let next = r0
    while (next < end && !(part.first && out.length >= limit)) {
      const p = Math.floor(next / size)
      const rows = pages ? await pages.peek(p) : d.rows
      const base = pages ? p * size : 0
      const stop = Math.min(end, (p + 1) * size)
      for (; next < stop; next++) {
        const row = rows[next - base]
        if (row) scan(next, row)
      }
      if (performance.now() >= until) break
    }
    // (there are fewer than were asked from, an edit took some: the last ones)
    if (part.ms === undefined && !r0 && from && total <= from && total) return this.find(sheet, query, opts, { ...part, from: Math.max(0, total - limit) })
    return { matches: out, from, total, rows: next, done: done && next >= end }
  }

  /** the format a cell with style `xf` is shown in to a reader with `signs` */
  private shownFormat(xf: { numFmt?: string; local?: 14 | 22 } | undefined, signs?: ShownSigns): string {
    return dateOf(xf?.local, signs) ?? xf?.numFmt ?? ''
  }

  /** the text shown for the date a file has as one (`t="d"`), at `row[k]` */
  private dateText(row: unknown[], k: number, signs?: ShownSigns): string {
    const serial = isoToSerial(row[k + 2] as string, this.date1904)
    return serial === null ? String(row[k + 2]) : this.formatted(serial, this.styles.xfs[row[k + 3] as number] ?? this.styles.xfs[0], signs).text
  }

  /**
   * The format of the text a date is edited as: the reader's short date (`yyyy-mm-dd` without signs), with the time where
   * it has one, or the time alone. '' for a number that is no date or time of the calendar.
   */
  private editFormat(v: number, fmt: string, signs?: ShownSigns): string {
    if (!isDateFormat(fmt) || v < 0 || v > 2958465 || /\[[hms]+\]/i.test(fmt.replace(/"[^"]*"|\\./g, ''))) return ''
    const time = Math.round((v - Math.floor(v)) * 86400) > 0
    return v < 1 ? 'hh:mm:ss' : (signs?.date ?? 'yyyy-mm-dd') + (time ? ' hh:mm:ss' : '')
  }

  private readonly kinds = new Map<string, { date: boolean; percent: boolean }>()
  /** what a number format makes of a number, asked for every cell of a sheet */
  private kindOf(fmt: string) {
    let k = this.kinds.get(fmt)
    if (!k) this.kinds.set(fmt, (k = { date: isDateFormat(fmt), percent: isPercentFormat(fmt) }))
    return k
  }

  /** whether `is` holds of the text the number at `row[k]` is edited as (`days`: the texts of the days met before) */
  private typedText(row: unknown[], k: number, signs: ShownSigns | undefined, days: Map<number, string>, is: (text: string) => boolean): boolean {
    const fmt = this.shownFormat(this.styles.xfs[row[k + 3] as number] ?? this.styles.xfs[0], signs)
    const v = row[k + 1] === T_DATE ? isoToSerial(row[k + 2] as string, this.date1904) : (row[k + 2] as number)
    if (v === null) return false
    const kind = this.kindOf(fmt)
    if (kind.date) {
      const edit = this.editFormat(v, fmt, signs)
      if (!edit) return false
      let text = days.get(v)
      if (text === undefined) {
        text = formatValue(v, edit, this.date1904).text
        // (times are all different: they are not kept)
        if (Number.isInteger(v)) days.set(v, text)
      }
      return is(text)
    }
    const text = (kind.percent && percentText(v)) || String(v)
    return is(signs && signs.decimal !== '.' ? text.replace('.', signs.decimal) : text)
  }

  /**
   * The texts the value of cell (r, c) is searched and replaced in: a date as it is shown and as it is edited, a
   * percentage as one, a number with all its digits and, where nothing of it is rounded away, as it is shown.
   */
  async cellTexts(sheet: number, r: number, c: number, signs?: ShownSigns): Promise<Iterable<CellText>> {
    const held = await this.cell(sheet, r, c, false)
    return held ? this.textsOf(sheet, r, c, held, signs) : []
  }

  private *textsOf(sheet: number, r: number, c: number, held: CellDetail, signs?: ShownSigns): Generator<CellText> {
    const typed = (next: string) => ({ input: next })
    const d = this.sheetsData.get(sheet)!
    const row = d.rows[r]!
    const k = colAt(row, c)
    const serial = held.type === 'date' ? isoToSerial(held.value, this.date1904) : held.type === 'number' ? Number(held.value) : null
    if (serial === null || !Number.isFinite(serial)) return yield { text: held.value, read: held.quoted ? (next) => ({ input: next, text: true }) : typed }
    const xf = this.styles.xfs[row[k + 3] as number] ?? this.styles.xfs[0]
    const fmt = this.shownFormat(xf, signs)
    const kind = this.kindOf(fmt)
    if (kind.date) {
      const edit = this.editFormat(serial, fmt, signs)
      for (const f of edit && edit !== fmt ? [fmt, edit] : [fmt]) {
        yield {
          text: formatValue(serial, f, this.date1904, false, signs).text,
          read: (next) => {
            const value = readAsShown(next, serial, f, this.date1904)
            return value === undefined ? null : { value }
          },
        }
      }
      return
    }
    const theirs = !!signs && (signs.decimal !== '.' || signs.group !== ',')
    const read = (next: string) => {
      const n = theirs ? replacedNumber(next, signs!) : next
      // (what reads as no number to them, yet would as one with a point, stays the text it is)
      return { input: n ?? next, text: n === null }
    }
    const value = (kind.percent && percentText(serial)) || held.value
    const text = theirs ? value.replace('.', signs!.decimal) : value
    yield { text, read }
    const shown = this.formatted(serial, xf, signs).text
    const by = signs ?? { decimal: '.', group: ',' }
    // (a format such as `0,000` writes 250 as "0,250": there, and only there, what is replaced is read so too)
    const asShown = (t: string) => {
      const n = replacedNumber(t, by, true)
      return n === null || replacedNumber(t, by) !== null || this.formatted(0, xf, signs).text.includes(`0${by.group}0`) ? n : null
    }
    const plain = shown !== text ? asShown(shown) : null
    if (plain && (plain.endsWith('%') ? Number((Number(plain.slice(0, -1)) / 100).toPrecision(15)) : Number(plain)) === serial) {
      yield {
        text: shown,
        read: (next) => {
          const n = asShown(next)
          return { input: n ?? next, text: theirs && n === null }
        },
      }
    }
  }

  /** what cell (r, c) holds, and where it links to (`withLinks`) */
  async cell(sheet: number, r: number, c: number, withLinks = true): Promise<CellDetail | undefined> {
    const d = this.sheetsData.get(sheet)
    if (d) await this.ensure(d, r, r)
    const row = d?.rows[r]
    // as it is typed: without the prefixes the file gives the functions newer than its format
    const text = d && formulaAt(d, r * MAX_COL + c)
    const formula = text && stripFunctionPrefixes(text)
    let out: CellDetail | undefined = formula ? { value: '', formula: '=' + formula, type: 'formula' } : undefined
    let t = T_EMPTY
    for (let k = 0; row && k < row.length; k += 4) {
      if (row[k] !== c) continue
      t = row[k + 1] as number
      const v = row[k + 2]
      const value = t === T_SST ? this.sst[v as number] ?? '' : t === T_BOOL ? (v ? 'TRUE' : 'FALSE') : String(v)
      const type = ['number', 'string', 'string', 'boolean', 'error', 'date', 'empty'][t]
      const xf = this.styles.xfs[row[k + 3] as number]
      // (not in a cell formatted as Text, which keeps an apostrophe typed as part of the text)
      const quoted = type === 'string' && !formula && xf?.quote && xf.numFmt !== '@'
      out = { value, formula: formula ? '=' + formula : undefined, type, ...(quoted ? { quoted: true } : {}), ...(this.hides(d!, r * MAX_COL + c) ? { hidden: true } : {}) }
      break
    }
    if (!d) return out
    const rule = d.validations.length ? validationAt(d.validations, r, c) : undefined
    if (rule) out = { ...(out ?? { value: '', type: 'empty' }), validation: cellValidation(rule, r, c) }
    if (!withLinks) return out
    const filled = this.filledCell(d, r, c)
    if (filled) out = { ...(out ?? { value: '', type: 'empty' }), filled }
    const links = await linksAt(this, sheet, d, r, c, formula || undefined, t === T_SST || t === T_STR ? out?.value : undefined)
    if (!links.length) return out
    return { ...(out ?? { value: '', type: 'empty' }), links }
  }

  /** the formula that fills cell (r, c) with others: an array formula, or a dynamic one that spills */
  private filledCell(d: SheetData, r: number, c: number): CellDetail['filled'] {
    for (const [key, g] of d.arrays) {
      if (r < g.r0 || r > g.r1 || c < g.c0 || c > g.c1 || (g.r0 === g.r1 && g.c0 === g.c1)) continue
      // (a formula that is not shown in its own cell, or a cell that shows nothing: neither says it here)
      const text = this.hides(d, key) || this.hides(d, r * MAX_COL + c) ? undefined : formulaAt(d, key)
      if (!text) return undefined
      return { formula: '=' + stripFunctionPrefixes(text), r: Math.floor(key / MAX_COL), c: key % MAX_COL, range: { r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }, ...(d.dynamic.has(key) ? { spills: true } : {}) }
    }
    return undefined
  }

  /** the addresses the cells of rows [r0, r1) link to (see `hrefsIn`) */
  async hrefs(sheet: number, r0: number, r1: number): Promise<[number, number, string][]> {
    const d = this.sheetsData.get(sheet)
    return d ? hrefsIn(this, sheet, d, r0, r1) : []
  }

  /**
   * The values of the list cell (r, c) takes, when its validation is one: those typed in the rule (`typed`), or what
   * the cells its formula names show, the empty ones left out, each value once. `max` values at most (`capped` past
   * it). Undefined when the cell has no list.
   * `by`: what makes two values of cells one: the text they show (a dropdown: 1.001 and 1.002 shown as 1.00 are one
   * entry) or what they are (the check of what is typed: both are in the list).
   * `cache`: the lists of cells read before by the same caller, by the cells they come from.
   */
  async listItems(sheet: number, r: number, c: number, max: number, by: 'text' | 'value' = 'text', cache?: Map<string, ListRead>, signs?: ShownSigns): Promise<ListRead | undefined> {
    const d = this.sheetsData.get(sheet)
    const v = d && validationAt(d.validations, r, c)
    if (!v || v.a.type !== 'list' || !v.f1) return undefined
    const typed = literalList(v.f1)
    if (typed) {
      // (one list for every cell of the rule, so that what is looked up in it is prepared once: see `cache`)
      const id = `typed ${max} ${v.f1}`
      let list = cache?.get(id)
      if (!list) {
        list = { items: typed.slice(0, max).map((text) => ({ text, input: text })), typed: true, capped: typed.length > max }
        cache?.set(id, list)
      }
      return list
    }
    const at = this.calc.cellsOf(sheet, formulaFor(v, v.f1, r, c), r, c)
    if (!at) return { items: [], typed: false, capped: false }
    const key = `${by} ${max} ${at.sheet} ${at.r0} ${at.c0} ${at.r1} ${at.c1}`
    const hit = cache?.get(key)
    if (hit) return hit
    const read = await this.readList(at, max, by, signs)
    cache?.set(key, read)
    return read
  }

  /** the value of a list that the cell at `row[k]` holds (undefined: none) */
  private listValue(row: unknown[], k: number, signs?: ShownSigns): ListItem | undefined {
    const t = row[k + 1] as number
    const val = row[k + 2]
    const xf = this.styles.xfs[row[k + 3] as number] ?? this.styles.xfs[0]
    const fmt = xf?.numFmt
    let item: ListItem
    if (t === T_NUM) item = { text: formatValue(val as number, fmt, this.date1904).text, input: String(val), num: val as number, date: isDateFormat(fmt ?? '') }
    else if (t === T_SST || t === T_STR) {
      const str = t === T_SST ? (this.sst[val as number] ?? '') : (val as string)
      // a list of helper cells is often hidden with `;;;`: a format changes what the list offers only where it
      // places the text (`@`), so hiding or replacing it empties no list and makes no value of an empty text
      item = { text: fmt?.includes('@') ? formatText(str, fmt) : str, input: str, str: true }
    } else if (t === T_BOOL) item = { text: val ? 'TRUE' : 'FALSE', input: val ? 'TRUE' : 'FALSE' }
    else if (t === T_DATE) {
      const serial = isoToSerial(val as string, this.date1904)
      const text = serial !== null && fmt && fmt !== 'General' ? formatValue(serial, fmt, this.date1904).text : (val as string).replace('T00:00:00', '').replace('T', ' ').replace(/Z$/, '')
      item = serial === null ? { text, input: text, str: true } : { text, input: String(serial), num: serial, date: true }
    } else return undefined
    // (a number that its format hides is offered as it is, as such a text is: it is one of the values the cell may take)
    if (item.text === '' && !item.str) item.text = item.input
    if (signs && item.num !== undefined && !item.str) item.label = this.formatted(item.num, xf, signs).text || String(item.num).replace('.', signs.decimal)
    return item
  }

  /**
   * The value of the list cell (r, c) takes whose text is `text`: the first that shows it, else the first text cell
   * that holds it; values typed in the rule (`typed`) are compared with their case, those of cells without it.
   * `cache`: kept by one caller over many cells. The text of a source cell is worked out once in it however many lists
   * hold the cell (a list with relative references is another range in every cell). Past `max` values: none.
   * `signs`: those of who types (the same for all of a `cache`): a value is found by the text their dropdown lists
   * first (`ListItem.label`).
   */
  async listHit(sheet: number, r: number, c: number, text: string, max: number, cache: ListCache, signs?: ShownSigns): Promise<{ item: ListItem; typed: boolean } | undefined> {
    const d = this.sheetsData.get(sheet)
    const v = d && validationAt(d.validations, r, c)
    if (!v || v.a.type !== 'list' || !v.f1) return undefined
    let typed = cache.typed.get(v.f1)
    if (typed === undefined) {
      const items = literalList(v.f1)
      // (the first of two alike is the one kept: set from the last)
      cache.typed.set(v.f1, (typed = items && items.length <= max ? new Map(items.map((t) => [t, { text: t, input: t }] as const).reverse()) : null))
    }
    if (typed) {
      const item = typed.get(text)
      return item && { item, typed: true }
    }
    if (literalList(v.f1)) return undefined
    const at = this.calc.cellsOf(sheet, formulaFor(v, v.f1, r, c), r, c)
    if (!at) return undefined
    await this.loadSheet(at.sheet, () => {})
    const src = this.sheetsData.get(at.sheet)
    if (!src) return undefined
    const r1 = Math.min(at.r1, Math.max(src.maxRow, src.rows.length - 1))
    // (a range that may hold more values than are compared: asked whether it does)
    if ((r1 - at.r0 + 1) * (at.c1 - at.c0 + 1) > max && (await this.listItems(sheet, r, c, max, 'value', cache.ranges))?.capped) return undefined
    const c1 = Math.min(at.c1, src.maxCol)
    // the range as lines along its longer side, each indexed by text: a cell then asks as few lines as it can, whether
    // the list runs down a column or along a row
    const across = c1 - at.c0 > r1 - at.r0
    const [first, last, from, to] = across ? [at.r0, r1, at.c0, c1] : [at.c0, c1, at.r0, r1]
    const lines: LineTexts[] = []
    for (let line = first; line <= last; line++) lines.push(await this.lineTexts(src, at.sheet, across, line, from, to, cache, signs))
    for (const which of ['label', 'shown', 'held'] as const) {
      const key = (which === 'label' ? spaced(text, signs) : text).toLowerCase()
      // (the first of the range row by row)
      let best: { at: number; line: LineTexts } | undefined
      for (const line of lines) {
        const places = line[which].get(key)
        if (!places) continue
        let lo = 0
        let hi = places.length
        while (lo < hi) {
          const mid = (lo + hi) >> 1
          if (places[mid] < from) lo = mid + 1
          else hi = mid
        }
        if (lo < places.length && places[lo] <= to && (!best || places[lo] < best.at)) best = { at: places[lo], line }
        if (best && across) break
      }
      if (best) return { item: best.line.items.get(best.at)!, typed: false }
    }
    return undefined
  }

  /**
   * The values of a column of a sheet (`across`: of a row) by their text, places `from..to` at least, read once each
   * (see `listHit`)
   */
  private async lineTexts(src: SheetData, sheet: number, across: boolean, line: number, from: number, to: number, cache: ListCache, signs?: ShownSigns): Promise<LineTexts> {
    const id = `${sheet}:${across ? 'r' : 'c'}${line}`
    let x = cache.lines.get(id)
    // (ranges move on as the cells that take them do: one that starts further back is rare, and read anew)
    if (!x || from < x.from) cache.lines.set(id, (x = { from, to: from - 1, label: new Map(), shown: new Map(), held: new Map(), items: new Map() }))
    if (to <= x.to) return x
    const next = x.to + 1
    x.to = to
    const add = (map: Map<string, number[]>, key: string, place: number) => {
      const places = map.get(key)
      if (places) places.push(place)
      else map.set(key, [place])
    }
    const take = (row: unknown[], k: number, place: number) => {
      const item = this.listValue(row, k, signs)
      if (!item || item.text === '') return
      x!.items.set(place, item)
      // (an accounting format leaves room at the ends, which nobody types)
      if (signs) add(x!.label, spaced(item.label ?? item.text, signs).trim().toLowerCase(), place)
      add(x!.shown, item.text.toLowerCase(), place)
      if (item.str) add(x!.held, item.input.toLowerCase(), place)
    }
    if (across) {
      await this.ensure(src, line, line)
      const row = src.rows[line]
      if (row) for (let k = colAt(row, next); k < row.length && (row[k] as number) <= to; k += 4) take(row, k, row[k] as number)
    } else {
      await this.ensure(src, next, to)
      for (let rr = next; rr <= to; rr++) {
        const row = src.rows[rr]
        if (!row) continue
        const k = colAt(row, line)
        if (row[k] === line) take(row, k, rr)
      }
    }
    return x
  }

  private async readList(at: { sheet: number; r0: number; c0: number; r1: number; c1: number }, max: number, by: 'text' | 'value', signs?: ShownSigns): Promise<ListRead> {
    const items: ListItem[] = []
    await this.loadSheet(at.sheet, () => {})
    const src = this.sheetsData.get(at.sheet)
    if (!src) return { items, typed: false, capped: false }
    const r1 = Math.min(at.r1, Math.max(src.maxRow, src.rows.length - 1))
    await this.ensure(src, at.r0, r1)
    const seen = new Set<string>()
    for (let rr = at.r0; rr <= r1; rr++) {
      const row = src.rows[rr]
      if (!row) continue
      for (let k = colAt(row, at.c0); k < row.length && (row[k] as number) <= at.c1; k += 4) {
        const item = this.listValue(row, k, signs)
        if (!item) continue
        const id = by === 'text' ? item.text : item.input
        if (item.text === '' || seen.has(id)) continue
        if (items.length >= max) return { items, typed: false, capped: true }
        seen.add(id)
        items.push(item)
      }
    }
    return { items, typed: false, capped: false }
  }

  unload(sheet: number) {
    const d = this.sheetsData.get(sheet)
    if (d?.done) this.sheetsData.delete(sheet)
  }
}

/** the columns of a row (`SheetData.rows`) that hold the number 0, in order */
function zeroCols(row: SheetData['rows'][number] | undefined): number[] {
  const out: number[] = []
  for (let k = 0; row && k < row.length; k += 4) if (row[k + 1] === T_NUM && row[k + 2] === 0) out.push(row[k] as number)
  return out
}

/** `runs` (looks of a row, in column order) with the text of the columns `cols` (in order) hidden */
function hiding(runs: CondRun[], cols: number[]): CondRun[] {
  const out: CondRun[] = []
  let i = 0
  /** the first column of `runs[i]` not put yet */
  let at = runs[0]?.[0] ?? 0
  const upTo = (c: number) => {
    for (; i < runs.length && runs[i][1] < c; at = runs[++i]?.[0] ?? 0) out.push([at, runs[i][1], runs[i][2]])
    if (i < runs.length && at < c) {
      out.push([at, c - 1, runs[i][2]])
      at = c
    }
  }
  for (const c of cols) {
    upTo(c)
    const under = i < runs.length && at <= c ? runs[i] : undefined
    out.push([c, c, { ...under?.[2], hide: true }])
    if (under && under[1] > c) at = c + 1
    else if (under) at = runs[++i]?.[0] ?? 0
  }
  upTo(Infinity)
  return out
}

/** pixel heights of every non-default row: explicit heights / hidden rows win over font-grown ones */
export function rowSizesOf(d: SheetData): [number, number][] {
  const out: [number, number][] = []
  for (const [r, px] of d.autoRowH) if (!d.rowAttrs.has(r) && !d.zeroHeight) out.push([r, px])
  for (const [r, a] of d.rowAttrs) if (a.ht !== undefined || a.hidden || a.shown || d.autoRowH.has(r)) out.push([r, d.rowHidden(r, a) ? 0 : a.ht !== undefined ? Math.round((a.ht * 4) / 3) : (d.autoRowH.get(r) ?? d.defaultRowH)])
  return out
}
