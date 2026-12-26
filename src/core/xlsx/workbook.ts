import { OpcPackage, relOfType, type Rels } from '../opc'
import { readXlsxComments, XlsxComments } from './comments'
import type { LoadReport, RowPages, SheetLoader } from './import'
import { attrsOf, CELL_KEEP, FORMULA_KEEP, openTag, type CellXtra } from './cellxtra'
import { escText } from '../raw'
import { toCsv } from '../convert'
import { comparable } from '../find'
import { parseTheme, type Theme } from '../theme'
import { Calc } from './calc'
import { desc, kid, kids, parseXml, parseXmlStream, type Attrs, type SaxHandler, type XEl } from '../xml'
import { sheetColor } from '../color'
import { formatText, formatValue, isDateFormat } from './numfmt'
import { parseSheetStyles, type SheetStyles } from './styles'
import { expandShared, formulaAt } from './structure'
import { stripFunctionPrefixes, type PivotInfo, type TableInfo } from './formula'
import { readPivots } from './pivot'
import { linksAt } from './links'
import { cellValidation, formulaFor, literalList, MAX_VALIDATIONS, parseSqref, validationAt, type DataValidation } from './validation'
import { isoToSerial } from './formula/dates'
import type { Shift } from './follow'
import type { PageRaw } from './pagesetup'
import { MarkFlags, MarkSet, type MarkHolder, type MarkTracker } from './marks'
import { joinCols } from './layout'
import { MAX_COL, MAX_ROWS, MAX_COL_WIDTH, MAX_ROW_HEIGHT_PT, ooxmlCapped, ooxmlInt, ooxmlNumber } from './limits'
import { rowKeepsHeight } from './rowfit'
import type { BlockOut, CellDetail, CellOut, ColInfo, FindMatch, FindOptions, Merge, Range, RangeStats, RowAttrs, RowOut, SheetFilter, SheetInfo, SheetProgress, TextRun, WorkbookMeta } from './types'

/** the most rows of a sheet read by pages that the status bar's figures read at once (the rest is said to be left out) */
export const STATS_PAGED_ROWS = 4_000_000

export const T_NUM = 0
export const T_SST = 1
export const T_STR = 2
export const T_BOOL = 3
export const T_ERR = 4
export const T_DATE = 5
export const T_EMPTY = 6

export { MAX_COL, MAX_ROWS } from './limits'

const decodeX = (s: string) => (s.indexOf('_x') >= 0 ? s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16))) : s)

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
 * shown. `kept`: a criterion of a kind that is not evaluated here (custom, top 10, dynamic, color, icon, dates by
 * group), by the `colId` its element has in the file: it is written back as read. `bare`: that element holds no
 * criterion (it only hides the column's button).
 */
export type FilterCol = { shown: string[] } | { kept: number; bare?: boolean }

/** the filter of a sheet as the view shows it: its cells, the columns with a criterion */
export function sheetFilter(d: SheetData): SheetFilter | null {
  if (!d.filter) return null
  const cols: number[] = []
  for (const [c, f] of d.filterCols) if (!('bare' in f && f.bare)) cols.push(c)
  return { range: { ...d.filter }, cols: cols.sort((a, b) => a - b) }
}

/** the save marks of a sheet that are flags (bits of `SheetData.marks`) */
const F = { structural: 1, dirtyCols: 2, dirtyMerges: 4, dirtyView: 8, dirtyFilter: 16, formulaChanged: 32, dirtyValidations: 64 } as const

export class SheetData implements MarkHolder {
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
  xtra = new Map<number, CellXtra>()
  /** row heights in pt / hidden flags (from the file or the editor) */
  rowAttrs = new Map<number, RowAttrs>()
  /** rows grown to fit a large font (no explicit height in the file): px */
  autoRowH = new Map<number, number>()
  /** attributes of <sheetProtection> when the sheet is protected (`sheet="1"`) */
  protection?: Record<string, string>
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
  /** sheets renamed since ([old, new]): its validations and conditional formats may name them */
  renames: [string, string][] = []
  /** formula cells stored without a cached value (to compute after load) */
  uncached: number[] = []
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
  maxCol = -1
  formulas = new Map<number, string>()
  merges: Merge[] = []
  /**
   * The links the file gives its cells (`<hyperlink>`), as read: where each is now is where `shifts` moved its `ref`,
   * as the sheet's XML is when it is saved (see `linksAt`).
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
  defaultColW = 64
  defaultRowH = 20
  /** the default row height was set by hand (`<sheetFormatPr customHeight>`): rows are not fitted to wrapped text */
  customRowH = false
  frozen = { rows: 0, cols: 0 }
  gridLines = true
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

export interface ListItem {
  text: string
  input: string
  num?: number
  date?: boolean
}

/** links of a sheet past which the rest are not read (Excel keeps 65,530 at most) */
const MAX_LINKS = 100_000

/** attributes of <row> / <col> the model does not edit but a rewrite of the element must keep */
const ROW_KEEP = ['s', 'customFormat', 'outlineLevel', 'collapsed', 'thickTop', 'thickBot', 'ph']
const COL_KEEP = ['style', 'outlineLevel', 'collapsed', 'bestFit', 'phonetic']
const keep = (a: Attrs, names: string[]): Record<string, string> | undefined => {
  let out: Record<string, string> | undefined
  for (const n of names) if (a[n] !== undefined) (out ??= {})[n] = a[n]
  return out
}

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
  private fcol?: { id: number; shown: string[]; blank: boolean; any: boolean; other: boolean }
  newSizes: [number, number][] = []
  headerReady = false
  private rowHasHt = false
  private rowMaxPt = 0
  /** last column of the row so far, and whether a cell came before it (a row is kept in column order, one cell per column) */
  private rowLast = -1
  private rowUnordered = false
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
  ) {}

  open(name: string, a: Attrs, selfClosing = false): boolean | void {
    // the content of an inline string is kept as written when it is more than text (rich runs, phonetic guides)
    if (this.inIs && name !== 'is') {
      this.isRaw += openTag(name, a, selfClosing)
      this.isSelf = selfClosing
      if (name === 'r' || name === 'rPh' || name === 'phoneticPr') this.isRich = true
    }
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
        this.fcol = { id, shown: [], blank: false, any: false, other: false }
        return
      }
      case 'filters':
        if (!this.fcol) return true
        this.fcol.any = true
        if (a.blank === '1' || a.blank === 'true') this.fcol.blank = true
        return
      case 'filter':
        if (this.fcol && a.val !== undefined) this.fcol.shown.push(a.val)
        return true
      // criteria that are not evaluated: their column keeps them as they are in the file
      case 'dateGroupItem':
      case 'customFilters':
      case 'top10':
      case 'dynamicFilter':
      case 'colorFilter':
      case 'iconFilter':
        if (this.fcol) this.fcol.any = this.fcol.other = true
        return true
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
        if (hidden || ht !== undefined || x) this.d.rowAttrs.set(this.row, { ht, ...(auto ? { auto } : {}), hidden: hidden || undefined, x })
        this.rowHasHt = hidden || ht !== undefined
        this.rowMaxPt = 0
        if (hidden) this.newSizes.push([this.row, 0])
        else if (ht !== undefined) {
          const px = Math.round((ht * 4) / 3)
          if (px !== this.d.defaultRowH) this.newSizes.push([this.row, px])
        }
        return
      }
      case 'sheetFormatPr': {
        const h = ooxmlNumber(a.defaultRowHeight, 0, MAX_ROW_HEIGHT_PT)
        if (h) this.d.defaultRowH = Math.max(1, Math.round((h * 4) / 3))
        this.d.customRowH = a.customHeight === '1' || a.customHeight === 'true'
        const w = ooxmlNumber(a.defaultColWidth, 0, MAX_COL_WIDTH)
        const base = ooxmlInt(a.baseColWidth, 0, MAX_COL_WIDTH)
        if (w) this.d.defaultColW = Math.max(1, Math.round(w * 7))
        else if (base !== undefined) this.d.defaultColW = Math.round(base * 7 + 8)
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
        const w = hidden ? 0 : width !== undefined ? Math.round(width * 7) : this.d.defaultColW
        const ci: ColInfo = { min, max, w }
        const x = keep(a, COL_KEEP)
        if (x) ci.x = x
        // the width a hidden column comes back with when shown
        if (hidden && width !== undefined) ci.prevW = Math.round(width * 7)
        this.d.colInfo.push(ci)
        return
      }
      case 'sheetProtection':
        if (a.sheet === '1' || a.sheet === 'true') this.d.protection = { ...a }
        return
      case 'pane':
        if (a.state === 'frozen' || a.state === 'frozenSplit') {
          this.d.frozen = { rows: ooxmlInt(a.ySplit, 0, MAX_ROWS - 1) ?? 0, cols: ooxmlInt(a.xSplit, 0, MAX_COL - 1) ?? 0 }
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
      case 'sheetView':
        if (a.showGridLines === '0' || a.showGridLines === 'false') this.d.gridLines = false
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
      case 'extLst':
      case 'conditionalFormatting':
        return true
    }
  }

  close(name: string): void {
    // (an element that closed itself, `<b/>`, was written so: its end comes right after its start)
    if (this.inIs && name !== 'is') this.isRaw += this.isSelf ? '' : `</${name}>`
    this.isSelf = false
    if (name === 'rPh') this.inPh = false
    switch (name) {
      case 'v':
      case 'f':
      case 't':
        this.capture = 0
        return
      case 'filterColumn': {
        const f = this.fcol
        const rg = this.d.filter
        this.fcol = undefined
        if (!f || !rg || rg.c0 + f.id > rg.c1) return
        this.d.filterCols.set(rg.c0 + f.id, f.other ? { kept: f.id } : f.any ? { shown: f.blank ? [...f.shown, ''] : f.shown } : { kept: f.id, bare: true })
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
      case 'dataValidation':
        if (this.dv) this.d.validations.push(this.dv)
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
        if (this.formula) {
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
            this.d.uncached.push(this.row * MAX_COL + c)
            cells.push(c, T_EMPTY, '', this.cStyle)
            this.keepXtra(key, T_EMPTY, '')
          } else if (this.cStyle) cells.push(c, T_EMPTY, '', this.cStyle)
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
        if (!this.rowHasHt && this.rowMaxPt > this.basePt * 1.15) {
          const px = Math.min(MAX_ROW_HEIGHT_PT * (4 / 3), Math.round(this.rowMaxPt * (4 / 3) * 1.3 + 3))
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
    if (this.inIs) this.isRaw += escText(t)
    if (this.capture === 1) this.val += t
    else if (this.capture === 2) this.formula += t
    else if (this.capture === 3) this.val += t
    else if (this.capture === 4 && this.dv) this.dv.f1 = (this.dv.f1 ?? '') + t
    else if (this.capture === 5 && this.dv) this.dv.f2 = (this.dv.f2 ?? '') + t
    else if (this.capture === 6 && this.hf && this.d.page?.hf) this.d.page.hf[this.hf] += t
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
const CLOCK = /(?:^|[^A-Za-z0-9_.])(?:TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)\s*\(/i

class SstHandler implements SaxHandler {
  strings: string[] = []
  /** the strings that are rich text (parts with fonts of their own), by index */
  rich = new Map<number, TextRun[]>()
  private cur = ''
  private capture = false
  private runs: TextRun[] | null = null
  private run: TextRun | null = null
  private inPr = false
  constructor(private color: (a: Attrs) => string | undefined = () => undefined) {}
  open(name: string, a: Attrs): boolean | void {
    if (name === 'si') {
      this.cur = ''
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
    if (name === 't') this.capture = false
    else if (name === 'rPr') this.inPr = false
    else if (name === 'r') this.run = null
    else if (name === 'si') {
      const runs = this.runs?.filter((r) => r.t)
      // (a string of one font is a plain one)
      if (runs?.some((r) => r.own)) this.rich.set(this.strings.length, runs.map((r) => ({ ...r, t: decodeX(r.t) })))
      this.strings.push(decodeX(this.cur))
      this.runs = null
    }
  }
  text(t: string): void {
    if (!this.capture) return
    this.cur += t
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

/**
 * What a cell is exported as (a CSV / TSV file holds text): the value as shown, except a number with no format
 * (General), which keeps its digits (what is shown is rounded to the column's width), and a text another program
 * would take for a formula (starting with = + - @, a tab or a return), which gets an apostrophe in front (CSV
 * injection: OWASP). Numbers, dates and booleans are not texts: `-5` stays one.
 */
function csvField(c: CellOut, raw: number | undefined, numFmt: string | undefined): string {
  const [, text, , kind] = c
  if (kind === 0) return /^[=+\-@\t\r]/.test(text) ? `'${text}` : text
  if (raw !== undefined && Number.isFinite(raw) && (!numFmt || numFmt.toLowerCase() === 'general')) {
    // 15 significant digits are all a double keeps; the plain form, while it is short
    const full = String(Number(raw.toPrecision(15)))
    if (full.length <= 21 && !full.includes('e')) return full
  }
  return text
}

/** a defined name: the formula it stands for (without `=`), and the sheet (by index) it is local to */
export interface DefinedName {
  name: string
  text: string
  local?: number
}

/** a table column's name as written in its part: `_x000a_` is a line break */
const decodeColumn = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16)))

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

export class XlsxWorkbook {
  sheetsData = new Map<number, SheetData>()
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
  /** the defined names, by name in lower case: what each stands for, and the sheet it is local to (see `loadNames`) */
  names = new Map<string, DefinedName[]>()
  /** the tables (lists with a header row) of all the sheets, for structured references */
  tables: TableInfo[] = []
  /** the pivot tables, as far as GETPIVOTDATA reads them */
  pivots: PivotInfo[] = []
  /** the cell metadata records (`cm`, counted from 1) that mark a dynamic array formula */
  dynamicCm = new Set<number>()
  /** the record a dynamic array formula written by this engine names (set when the file is saved) */
  dynamicRecord = 0
  private sstLoading?: Promise<void>
  /** sheets filled from something else than their XML (a text file being imported), by sheet path: run when the sheet loads */
  readonly loaders = new Map<string, SheetLoader>()

  private constructor(
    readonly pkg: OpcPackage,
    readonly mainPath: string,
    readonly rels: Rels,
    readonly sheets: SheetInfo[],
    public styles: SheetStyles,
    readonly date1904: boolean,
    readonly theme: Theme,
    /** the file says its formula values are not to be trusted (`fullCalcOnLoad`): they are computed when it is read */
    readonly fullCalc = false,
  ) {}

  static async open(pkg: OpcPackage, mainPath: string): Promise<XlsxWorkbook> {
    const root = await pkg.xml(mainPath)
    const rels = await pkg.rels(mainPath)
    const sheets: SheetInfo[] = []
    // (activeTab counts every <sheet>, chart sheets too, which are not read)
    const tab = Number(kid(kid(root, 'bookViews'), 'workbookView')?.a.activeTab ?? 0)
    let active: number | undefined
    kids(kid(root, 'sheets'), 'sheet').forEach((s, at) => {
      const rel = rels.get(s.a['r:id'])
      if (!rel || !rel.type.endsWith('/worksheet')) return
      const hidden = !!s.a.state && s.a.state !== 'visible'
      if (at === tab && !hidden) active = sheets.length
      sheets.push({ name: s.a.name ?? `Sheet${sheets.length + 1}`, index: sheets.length, path: rel.target, hidden })
    })
    const themeRel = relOfType(rels, 'theme')
    const theme = parseTheme(themeRel ? await pkg.xml(themeRel.target) : undefined)
    const stylesPath = stylesPartOf(pkg, rels)
    const styles = parseSheetStyles(stylesPath ? await pkg.xml(stylesPath) : undefined, theme)
    const pr = kid(root, 'workbookPr')
    const date1904 = pr?.a.date1904 === '1' || pr?.a.date1904 === 'true'
    const full = kid(root, 'calcPr')?.a.fullCalcOnLoad
    const wb = new XlsxWorkbook(pkg, mainPath, rels, sheets, styles, date1904, theme, full === '1' || full === 'true')
    const lock = kid(root, 'workbookProtection')?.a.lockStructure
    wb.lockStructure = lock === '1' || lock === 'true'
    wb.active = active
    await wb.loadNames().catch((e: Error) => console.warn('[office-engine] names and tables not read:', e.message))
    wb.dynamicCm = await readDynamicCm(pkg, rels).catch(() => new Set<number>())
    wb.comments = await readXlsxComments(pkg, mainPath, rels, sheets).catch((e: Error) => {
      console.warn('[office-engine] comments not read:', e.message)
      return new XlsxComments()
    })
    return wb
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
      if (!name || n.a.function === '1' || n.a.vbProcedure === '1' || n.a.xlm === '1' || name.startsWith('_xlnm.')) continue
      const local = n.a.localSheetId !== undefined ? (listed[Number(n.a.localSheetId)] ?? -1) : undefined
      // (local to a sheet that is not a worksheet: no formula of a cell can use it)
      if (local !== undefined && local < 0) continue
      const list = names.get(name.toLowerCase())
      const def: DefinedName = { name, text: n.t.trim(), local }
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
          const ref = t?.a.ref ? parseRange(t.a.ref.replace(/\$/g, '')) : undefined
          const name = t?.a.displayName ?? t?.a.name
          if (!t || !ref || !name || !(ref.r0 >= 0 && ref.c0 >= 0 && ref.r1 >= ref.r0 && ref.c1 >= ref.c0)) continue
          out.push({
            name,
            sheet: sheet.name,
            ...ref,
            headers: t.a.headerRowCount === '0' ? 0 : 1,
            totals: Number(t.a.totalsRowCount ?? 0) > 0 ? 1 : 0,
            columns: kids(kid(t, 'tableColumns'), 'tableColumn').map((c) => decodeColumn(c.a.name ?? '')),
          })
        }
        return out
      }),
    )
    this.names = names
    this.tables = perSheet.flat()
    this.pivots = await readPivots(this.pkg, this.sheets, this.date1904).catch(() => [])
    this.calc.namesChanged()
  }

  meta(): WorkbookMeta {
    return {
      sheets: this.sheets,
      styles: this.styles.xfs.map((x) => x.css),
      formats: this.styles.xfs.map((x) => x.numFmt),
      baseFont: this.styles.baseFont,
      date1904: this.date1904,
      ...(this.active ? { active: this.active } : {}),
    }
  }

  private loadSst(onProgress?: (loaded: number, total: number) => void): Promise<void> {
    if (!this.sstLoading) {
      this.sstLoading = (async () => {
        const rel = relOfType(this.rels, 'sharedStrings')
        if (!rel || !this.pkg.has(rel.target)) return
        const h = new SstHandler((a) => sheetColor({ a } as XEl, this.theme))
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
      if (existing.loading && !existing.done) return existing.loading.then(() => emit(this.snapshot(index, existing, rowSizesOf(existing), true)))
      emit(this.snapshot(index, existing, rowSizesOf(existing), true))
      return existing.loading ?? Promise.resolve()
    }
    const d = new SheetData()
    this.sheetsData.set(index, d)
    d.loading = (async () => {
      const info = this.sheets[index]
      if (!info) throw new Error(`No sheet #${index}`)
      try {
        await this.loadSst((l, t) => onBytes?.('strings', l, t))
        let sentHeader = false
        let last = 0
        let stale = false
        // the view grows while the sheet parses: the header as soon as it is known, then every 150 ms
        const report = async (ready: boolean, sizes: () => [number, number][]) => {
          const now = Date.now()
          if (!sentHeader && ready) {
            sentHeader = true
            emit(this.snapshot(index, d, sizes(), true))
            last = now
            await new Promise((r) => setTimeout(r, 0))
          } else if (now - last > 150) {
            last = now
            emit(this.snapshot(index, d, sizes(), false))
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
            bytes: (l, t) => onBytes?.('sheet', l, t),
          }
          await loader(d, rep)
        } else {
          const h = new SheetHandler(d, this.styles.xfs.map((x) => x.fontPt), this.styles.xfs[0]?.fontPt ?? 11, (cm) => this.dynamicCm.has(cm))
          await parseXmlStream(await this.pkg.stream(info.path, (l, t) => onBytes?.('sheet', l, t)), h, {
            onChunk: () => report(h.headerReady, () => h.newSizes.splice(0)),
          })
          sizes = h.newSizes.splice(0)
        }
        // (one form of the columns, whatever runs the file cut them in: see `joinCols`)
        d.colInfo = joinCols(d.colInfo)
        d.done = true
        emit({ ...this.snapshot(index, d, sizes, !sentHeader), merges: d.merges, ...(stale ? { recalc: true } : {}) })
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
        d.error = (e as Error).message
        emit({ ...this.snapshot(index, d, [], true), error: d.error })
      }
    })()
    return d.loading
  }

  private stale?: Promise<void>
  /** told the values of a sheet changed after it was read (computed in the background): the views read its cells again */
  onValues?: (p: SheetProgress) => void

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
      this.calc.invalidate()
      // the sheets shown meanwhile show the values as they are now
      for (const i of sheets) {
        const d = this.sheetsData.get(i)
        if (d?.done) this.onValues?.({ ...this.snapshot(i, d, [], false), recalc: true })
      }
    }
    // one at a time; a sheet read after a pass (added, imported) gets the next
    const next = (this.stale ?? Promise.resolve()).then(run, run)
    this.stale = next
    void next.finally(() => {
      if (this.stale === next) this.stale = undefined
    })
    return next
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

  private snapshot(sheet: number, d: SheetData, rowSizes: [number, number][], header: boolean): SheetProgress {
    const p: SheetProgress = { sheet, rows: d.maxRow + 1, cols: d.maxCol + 1, rowSizes, done: d.done }
    if (header) {
      p.colInfo = d.colInfo
      p.defaultColW = d.defaultColW
      p.defaultRowH = d.defaultRowH
      p.frozen = d.frozen
      p.gridLines = d.gridLines
    }
    if (d.done) {
      p.merges = d.merges
      p.filter = sheetFilter(d)
    }
    if (d.error) p.error = d.error
    return p
  }

  /** rows [r0, r1] of a sheet in memory (a sheet whose rows are read from its file by pages); throws when they cannot all be */
  async ensure(d: SheetData, r0: number, r1: number): Promise<void> {
    if (d.pages) await d.pages.ensure(Math.max(0, r0), r1)
  }

  /** Formatted cells for rows [r0, r1). */
  async block(sheet: number, r0: number, r1: number): Promise<BlockOut> {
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
      if (!row) {
        if (own) rows.push({ r, cells: [], s: own })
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
            const f = formatValue(v as number, xf.numFmt, this.date1904)
            cells.push(f.color ? [c, f.text, s, 1, f.color] : [c, f.text, s, 1])
            break
          }
          case T_SST: {
            const str = this.sst[v as number] ?? ''
            const text = formatText(str, xf.numFmt)
            const runs = text === str ? this.rich.get(v as number) : undefined
            cells.push(runs ? [c, text, s, 0, undefined, runs] : [c, text, s, 0])
            break
          }
          case T_STR:
            cells.push([c, formatText(v as string, xf.numFmt), s, 0])
            break
          case T_BOOL:
            cells.push([c, v ? 'TRUE' : 'FALSE', s, 2])
            break
          case T_ERR:
            cells.push([c, v as string, s, 2])
            break
          case T_DATE: {
            // a date a library wrote as ISO text: shown with the number format of the cell, else as the text
            const serial = xf.numFmt && xf.numFmt !== 'General' ? isoToSerial(v as string, this.date1904) : null
            if (serial === null) cells.push([c, (v as string).replace('T00:00:00', '').replace('T', ' ').replace(/Z$/, ''), s, 1])
            else {
              const f = formatValue(serial, xf.numFmt, this.date1904)
              cells.push(f.color ? [c, f.text, s, 1, f.color] : [c, f.text, s, 1])
            }
            break
          }
          default:
            cells.push([c, '', s, 0])
        }
      }
      const fixed = d.rowAttrs.size && rowKeepsHeight(d.rowAttrs.get(r))
      rows.push({ r, cells, ...(own ? { s: own } : {}), ...(fixed ? { fixed } : {}) })
    }
    // rows of a page the scan has not passed yet are not known
    const known = d.pages && !d.pages.complete ? Math.min(d.maxRow, d.pages.scanned - 1) : d.maxRow
    return { sheet, r0, r1, rows, complete: d.done || r1 <= known, ...(d.customRowH ? { setRows: true } : {}) }
  }

  /**
   * What the cells of column `col` show in rows [r0, r1] ('' where a row has none), and the numbers behind them (NaN
   * where the cell is not one): what the sheet's filter compares, and lists in order.
   */
  async shownCol(d: SheetData, col: number, r0: number, r1: number): Promise<{ text: string[]; num: Float64Array }> {
    const n = Math.max(0, r1 - r0 + 1)
    const text = new Array<string>(n).fill('')
    const num = new Float64Array(n).fill(NaN)
    if (!n) return { text, num }
    await this.ensure(d, r0, r1)
    const xfs = this.styles.xfs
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
      } else if (t === T_SST) text[i] = formatText(this.sst[v as number] ?? '', xf.numFmt)
      else if (t === T_STR) text[i] = formatText(v as string, xf.numFmt)
      else if (t === T_BOOL) text[i] = v ? 'TRUE' : 'FALSE'
      else if (t === T_ERR) text[i] = v as string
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
  async stats(sheet: number, range: Range, pagedLimit = STATS_PAGED_ROWS): Promise<RangeStats> {
    const out: RangeStats = { count: 0, numericCount: 0, sum: 0 }
    const d = this.sheetsData.get(sheet)
    if (!d) return out
    await this.settled()
    const r0 = Math.max(0, range.r0)
    // (a sheet read by pages can hold more rows than a workbook: its range is not cut at MAX_ROWS)
    let r1 = Math.min(d.pages ? d.maxRow : MAX_ROWS - 1, range.r1)
    const c0 = Math.max(0, range.c0)
    const c1 = Math.min(MAX_COL - 1, range.c1)
    if (r1 < r0 || c1 < c0) return out
    if (d.pages && r1 - r0 + 1 > pagedLimit) {
      r1 = r0 + pagedLimit - 1
      out.partial = true
    }
    const filter = d.filter
    const hiddenRows = d.rowAttrs.size ? d.rowAttrs : undefined
    const xfs = this.styles.xfs
    const scan = (r: number, row: unknown[]) => {
      if (filter && hiddenRows && r > filter.r0 && r <= filter.r1 && hiddenRows.get(r)?.hidden) return
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if (c < c0 || c > c1) continue
        const t = row[k + 1] as number
        const v = row[k + 2]
        const formula = d.formulas.has(r * MAX_COL + c)
        if ((t === T_EMPTY || (t === T_STR && v === '')) && !formula) continue
        out.count++
        let num: number | undefined
        if (t === T_NUM) num = v as number
        else if (t === T_DATE) {
          const format = xfs[row[k + 3] as number]?.numFmt
          if (format && format !== 'General') num = isoToSerial(v as string, this.date1904) ?? undefined
        }
        if (num !== undefined && Number.isFinite(num)) {
          out.numericCount++
          const sum = out.sum + num
          if (Number.isFinite(sum)) out.sum = sum
        }
      }
    }
    if (!d.pages) {
      const last = Math.min(r1, d.rows.length - 1)
      for (let r = r0; r <= last; r++) {
        const row = d.rows[r]
        if (row) scan(r, row)
      }
    } else {
      // a sheet too large for memory: a page at a time, like `find`, so a whole-sheet selection does not pin them all
      const size = d.pages.size
      for (let p = Math.floor(r0 / size); p * size <= r1; p++) {
        const rows = await d.pages.peek(p)
        const base = p * size
        for (let i = Math.max(0, r0 - base); i < rows.length && base + i <= r1; i++) {
          const row = rows[i]
          if (row) scan(base + i, row)
        }
      }
    }
    return out
  }

  /**
   * The last row a double-click on the fill handle fills down to: the end of the contiguous data in the column
   * next to `range` (the one on its left, else the one on its right), as Excel fills to the neighbouring data.
   * `null` when there is nothing next to the selection to follow.
   */
  async fillTarget(sheet: number, range: Range): Promise<number | null> {
    const d = this.sheetsData.get(sheet)
    if (!d) return null
    await this.settled()
    const start = range.r1 + 1
    const limit = Math.min(MAX_ROWS - 1, Math.max(d.maxRow, d.rows.length - 1))
    if (start < 0 || start > limit) return null
    const filled = (r: number, c: number): boolean => {
      const row = d.rows[r]
      if (!row) return false
      for (let k = 0; k < row.length; k += 4) {
        if (row[k] !== c) continue
        const t = row[k + 1] as number
        const v = row[k + 2]
        return !((t === T_EMPTY || (t === T_STR && v === '')) && !d.formulas.has(r * MAX_COL + c))
      }
      return false
    }
    // Excel follows the column on the left first, and only falls back to the one on the right
    // when that left column has nothing in the row just below the selection.
    for (const c of [range.c0 - 1, range.c1 + 1]) {
      if (c < 0 || c >= MAX_COL) continue
      if (d.pages) await this.ensure(d, start, start)
      if (!filled(start, c)) continue
      let target = start
      for (let r = start + 1; r <= limit; r++) {
        if (d.pages) await this.ensure(d, r, r)
        if (!filled(r, c)) break
        target = r
      }
      return target
    }
    return null
  }

  /**
   * The sheet as delimited text (the values as shown), a line per row of the used range less the rows and columns
   * with nothing shown at its end. A Blob: it can be larger than a string should be.
   */
  /** the sheet as delimited text; past `limit` characters (a lower bound of its UTF-8 bytes) it fails with a RangeError */
  async text(sheet: number, sep: string, limit = Infinity): Promise<Blob> {
    const d = this.sheetsData.get(sheet)
    if (!d?.done) throw new Error('Sheet is still loading')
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
    let total = 0
    // the text goes into Blobs every few MB: a Blob lives outside the heap (and on disk, when large), a string does not
    const blobs: Blob[] = []
    // a byte order mark first: Excel on Windows reads a file without one in the system's code page (every separator)
    let parts: string[] = ['\uFEFF']
    let held = 0
    const step = d.pages?.size ?? 4096
    const blank = () => new Array<string>(lastC + 1).fill('')
    for (let r0 = 0; r0 <= lastR; r0 += step) {
      const r1 = Math.min(r0 + step, lastR + 1)
      const b = await this.block(sheet, r0, r1)
      const lines: string[][] = []
      let next = r0
      for (const row of b.rows) {
        for (; next < row.r; next++) lines.push(blank())
        const line = blank()
        const raw = d.rows[row.r]
        row.cells.forEach((c, i) => {
          if (c[0] > lastC) return
          line[c[0]] = csvField(c, raw?.[i * 4 + 1] === T_NUM && raw[i * 4] === c[0] ? (raw[i * 4 + 2] as number) : undefined, this.styles.xfs[c[2]]?.numFmt)
        })
        lines.push(line)
        next++
      }
      for (; next < r1; next++) lines.push(blank())
      const piece = toCsv(lines, sep)
      total += piece.length
      if (total > limit) throw tooLarge()
      parts.push(piece)
      held += piece.length
      if (held > 1 << 23) {
        blobs.push(new Blob(parts))
        parts = []
        held = 0
      }
    }
    if (parts.length) blobs.push(new Blob(parts))
    return new Blob(blobs, { type: sep === '\t' ? 'text/tab-separated-values' : 'text/csv' })
  }

  /** cells whose shown value (or formula) contains `query`, in row order */
  async find(sheet: number, query: string, opts: FindOptions = {}, limit = 20_000): Promise<FindMatch[]> {
    const d = this.sheetsData.get(sheet)
    const out: FindMatch[] = []
    if (!d || !query) return out
    const norm = (t: string) => comparable(t, opts.matchCase)
    const q = norm(query)
    const xfs = this.styles.xfs
    if (opts.formulas) expandShared(d)
    const scan = (r: number, row: unknown[]) => {
      for (let k = 0; k < row.length && out.length < limit; k += 4) {
        const c = row[k] as number
        const t = row[k + 1] as number
        const v = row[k + 2]
        const f = opts.formulas ? d.formulas.get(r * MAX_COL + c) : undefined
        let text: string
        if (f) text = '=' + f
        else if (t === T_NUM) text = formatValue(v as number, (xfs[row[k + 3] as number] ?? xfs[0])?.numFmt, this.date1904).text
        else if (t === T_SST) text = this.sst[v as number] ?? ''
        else if (t === T_BOOL) text = v ? 'TRUE' : 'FALSE'
        else if (t === T_EMPTY) text = ''
        else text = String(v)
        if (!text) continue
        const h = norm(text)
        if (opts.whole ? h === q : h.includes(q)) out.push({ r, c, text })
      }
    }
    const last = Math.max(d.maxRow, d.rows.length - 1)
    if (!d.pages) {
      for (let r = 0; r <= last && out.length < limit; r++) {
        const row = d.rows[r]
        if (row) scan(r, row)
      }
    } else {
      // page by page, each read for the look only
      const size = d.pages.size
      for (let p = 0; p * size <= last && out.length < limit; p++) {
        const rows = await d.pages.peek(p)
        for (let k = 0; k < rows.length && out.length < limit; k++) {
          const row = rows[k]
          if (row) scan(p * size + k, row)
        }
      }
    }
    return out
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
      out = { value, formula: formula ? '=' + formula : undefined, type }
      break
    }
    if (!d) return out
    const rule = d.validations.length ? validationAt(d.validations, r, c) : undefined
    if (rule) out = { ...(out ?? { value: '', type: 'empty' }), validation: cellValidation(rule, r, c) }
    if (!withLinks) return out
    const links = await linksAt(this, sheet, d, r, c, formula || undefined, t === T_SST || t === T_STR ? out?.value : undefined)
    if (!links.length) return out
    return { ...(out ?? { value: '', type: 'empty' }), links }
  }

  /**
   * The values of the list cell (r, c) takes, when its validation is one: those typed in the rule (`typed`), or what
   * the cells its formula names show, the empty ones left out, each value once. `max` values at most (`capped` past
   * it). Undefined when the cell has no list.
   * `by`: what makes two values of cells one: the text they show (a dropdown: 1.001 and 1.002 shown as 1.00 are one
   * entry) or what they are (the check of what is typed: both are in the list).
   * `cache`: the lists of cells read before by the same caller, by the cells they come from.
   */
  async listItems(sheet: number, r: number, c: number, max: number, by: 'text' | 'value' = 'text', cache?: Map<string, ListRead>): Promise<ListRead | undefined> {
    const d = this.sheetsData.get(sheet)
    const v = d && validationAt(d.validations, r, c)
    if (!v || v.a.type !== 'list' || !v.f1) return undefined
    const typed = literalList(v.f1)
    if (typed) return { items: typed.slice(0, max).map((text) => ({ text, input: text })), typed: true, capped: typed.length > max }
    const at = this.calc.cellsOf(sheet, formulaFor(v, v.f1, r, c), r, c)
    if (!at) return { items: [], typed: false, capped: false }
    const key = `${by} ${max} ${at.sheet} ${at.r0} ${at.c0} ${at.r1} ${at.c1}`
    const hit = cache?.get(key)
    if (hit) return hit
    const read = await this.readList(at, max, by)
    cache?.set(key, read)
    return read
  }

  private async readList(at: { sheet: number; r0: number; c0: number; r1: number; c1: number }, max: number, by: 'text' | 'value'): Promise<ListRead> {
    const items: ListItem[] = []
    await this.loadSheet(at.sheet, () => {})
    const src = this.sheetsData.get(at.sheet)
    if (!src) return { items, typed: false, capped: false }
    const r1 = Math.min(at.r1, Math.max(src.maxRow, src.rows.length - 1))
    await this.ensure(src, at.r0, r1)
    const xfs = this.styles.xfs
    const seen = new Set<string>()
    for (let rr = at.r0; rr <= r1; rr++) {
      const row = src.rows[rr]
      if (!row) continue
      for (let k = colAt(row, at.c0); k < row.length && (row[k] as number) <= at.c1; k += 4) {
        const t = row[k + 1] as number
        const val = row[k + 2]
        const fmt = (xfs[row[k + 3] as number] ?? xfs[0])?.numFmt
        let item: ListItem
        if (t === T_NUM) item = { text: formatValue(val as number, fmt, this.date1904).text, input: String(val), num: val as number, date: isDateFormat(fmt ?? '') }
        else if (t === T_SST || t === T_STR) {
          const str = t === T_SST ? (this.sst[val as number] ?? '') : (val as string)
          item = { text: formatText(str, fmt), input: str }
        } else if (t === T_BOOL) item = { text: val ? 'TRUE' : 'FALSE', input: val ? 'TRUE' : 'FALSE' }
        else if (t === T_DATE) {
          const serial = isoToSerial(val as string, this.date1904)
          const text = serial !== null && fmt && fmt !== 'General' ? formatValue(serial, fmt, this.date1904).text : (val as string).replace('T00:00:00', '').replace('T', ' ').replace(/Z$/, '')
          item = serial === null ? { text, input: text } : { text, input: String(serial), num: serial, date: true }
        } else continue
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

/** pixel heights of every non-default row: explicit heights / hidden rows win over font-grown ones */
export function rowSizesOf(d: SheetData): [number, number][] {
  const out: [number, number][] = []
  for (const [r, px] of d.autoRowH) if (!d.rowAttrs.has(r)) out.push([r, px])
  for (const [r, a] of d.rowAttrs) if (a.ht !== undefined || a.hidden || d.autoRowH.has(r)) out.push([r, a.hidden ? 0 : a.ht !== undefined ? Math.round((a.ht * 4) / 3) : (d.autoRowH.get(r) ?? d.defaultRowH)])
  return out
}
