import type { DocComment } from '../comments'
import type { ColumnRename, GrowOp } from './formula/transform'
import type { Fill, ShownSigns } from './numfmt'

export interface SheetInfo {
  name: string
  index: number
  path: string
  hidden: boolean
  /** hidden so that Excel does not offer to show it (`state="veryHidden"`): not offered here either */
  veryHidden?: boolean
  /** the color of its tab (`#rrggbb`) */
  tabColor?: string
}

/** CSS-ish props for a cell format (cellXfs entry). Keys are React style keys. */
export type CellCss = Record<string, string | number>

/** a defined name or a table a formula can name, and what it stands for */
export interface BookName {
  name: string
  of: string
}

/** a sheet that is one chart: a tab among the sheets, shown read-only, with no place in their count */
export interface ChartSheetInfo {
  name: string
  path: string
  /** the index of the sheet whose tab follows its own (the number of sheets: the last tabs) */
  before: number
  hidden: boolean
  tabColor?: string
}

export interface WorkbookMeta {
  chartSheets?: ChartSheetInfo[]
  /** the tabs' colors were not read with the workbook (its file comes by ranges): `xlsx.tabColors` */
  tabColorsLater?: boolean
  /** the path of the chart sheet the file was saved on */
  activeChart?: string
  sheets: SheetInfo[]
  styles: CellCss[]
  /** number format code per style */
  formats: string[]
  /** the styles whose format is the built-in 14 or 22, the short date of whoever reads the file (`XfInfo.local`) */
  local?: Record<number, 14 | 22>
  /** CSS for font 0 (grid default) */
  baseFont: CellCss
  /** px of a digit of the workbook's font, the unit of the widths of its columns (7 when left out: Calibri 11) */
  digit?: number
  date1904: boolean
  /** the sheet the file was saved on (`activeTab`), when it is one that is shown: the view opens there */
  active?: number
}

export interface ColInfo {
  min: number
  max: number
  /** px; 0 when hidden */
  w: number
  /** width before hiding (px) */
  prevW?: number
  /**
   * `w` is a guess for this text, the longest of the column of an imported text file: a view makes the column wide
   * enough for it in the font it draws with. Not written to a file; gone once a width is set.
   */
  fit?: string
  /** attributes of the <col> the model does not edit (style, outlineLevel, collapsed, bestFit, phonetic), kept as read */
  x?: Record<string, string>
}

/** what a <row> says that the sheet shows: height, hidden; `x`: the other attributes (s, customFormat, outlineLevel, collapsed, thickTop, thickBot), kept as read */
export interface RowAttrs {
  ht?: number
  /**
   * The height is the one Excel measured for what the row holds (the file has no `customHeight` on it): written back
   * the same way, so that Excel goes on fitting the row. A height set here is a custom one
   */
  auto?: boolean
  hidden?: boolean
  /** hidden by a criterion of the sheet's filter that is not set here, whatever its other columns let through */
  kept?: boolean
  /**
   * of a hidden row, what folding its group found (never written to a file): 'hid', the fold hid it, so that opening
   * brings it back; 'was', it was hidden before, so that opening leaves it so
   */
  fold?: 'hid' | 'was'
  /**
   * of a sheet that hides the rows its file has no element for (`zeroHeight`): this row has one without `hidden`, or
   * was shown here (see `SheetData.rowHidden`)
   */
  shown?: true
  x?: Record<string, string>
}

/** the table around a selection (`xlsx.region`) */
export interface Region {
  range: Range
  /** its first row is a header */
  header: boolean
  /** no telling: what the first row shows, all of it words over words */
  unsure?: string[]
  /** the header rows of tables among its columns */
  headerRows?: number[]
}

export interface Merge {
  r0: number
  c0: number
  r1: number
  c1: number
}

/**
 * The frozen panes of a sheet: `rows` and `cols`, counted from its first ones. `top` and `left`: the first of them that
 * show, where a file froze a sheet scrolled down or to the right (none: from the sheet's start). The rows above and the
 * columns before are out of view until the panes are unfrozen.
 */
export interface FrozenPanes {
  rows: number
  cols: number
  top?: number
  left?: number
}

/** the last data cell (r, c) of a table, and its first column: Tab there adds a row and goes to its first cell */
export interface TableEnd {
  table: string
  r: number
  c: number
  c0: number
  /** a totals row is under it */
  totals?: boolean
}

/** the cells of the rows `r0` to `r1` of a protected sheet that can be typed in: the first and last columns of each stretch */
export interface UnlockedRows {
  r0: number
  r1: number
  cols: [number, number][]
}

export interface SheetProgress {
  sheet: number
  /** number of rows known so far (max row index + 1) */
  rows: number
  cols: number
  /** custom row sizes discovered since last progress: [row, px] (0 = hidden) */
  rowSizes: [number, number][]
  done: boolean
  /** only in the first progress message */
  colInfo?: ColInfo[]
  defaultColW?: number
  defaultRowH?: number
  /** `<sheetFormatPr zeroHeight>`: a row `rowSizes` says nothing of is hidden, not of the default height */
  zeroHeight?: boolean
  frozen?: FrozenPanes
  gridLines?: boolean
  /** `sheetView showFormulas` */
  showFormulas?: boolean
  /** the sheet's zoom (1: 100%) and whether its row and column headings show */
  zoom?: number
  headings?: boolean
  /** the sheet's columns run from the right */
  rtl?: boolean
  /** with `tabColorsLater`: the color of this sheet's tab, which was read with it */
  tabColor?: string | null
  /** only when done */
  merges?: Merge[]
  /** only when done: the sheet's filter (null: it has none) */
  filter?: SheetFilter | null
  /** only when done: the cells of the filters of the tables on the sheet (their first rows are the header rows) */
  tableFilters?: Merge[]
  /** only when done: where Tab adds a row to a table of the sheet */
  tableEnds?: TableEnd[]
  /** only when done, and of a protected sheet: its unlocked cells, in runs of rows (see `unlocked.ts`) */
  unlocked?: UnlockedRows[]
  error?: string
  /** the sheet's rows are read from its file by pages as they are shown (a text file too large to be held in memory) */
  paged?: boolean
  /** formula values were (re)computed: cached rows are stale */
  recalc?: boolean
  /** the sheet has conditional formats, read now that it is all in: cached rows are read again */
  restyled?: boolean
}

/** whether a sheet can be taken as a whole: still being read, read from its file by pages as it is shown, or all there */
export type SheetExtent = 'loading' | 'paged' | 'whole'
export const extentOf = (done: boolean, paged: unknown): SheetExtent => (!done ? 'loading' : paged ? 'paged' : 'whole')

/** the filter of a sheet: its cells (the first row is the header row) and the columns that have a criterion */
export interface SheetFilter {
  range: Merge
  cols: number[]
}

/** the values of a filter column, for its list: see `xlsx.filterValues` */
export interface FilterValues {
  /** the distinct values of the column as shown, in order (numbers and dates by value, then texts), '' (blank cells) last */
  values: string[]
  /** `values` as a reader of other signs is shown them (`xlsx.filterValues`' `shown`), one for one; absent: the same */
  labels?: string[]
  /** the values whose rows are shown; null: the column has no criterion of values (every value is) */
  shown: string[] | null
  /** the column has more distinct values than the list holds */
  capped?: boolean
  /** the column has a criterion of a kind that is kept as read (a custom, top 10, date or color filter): setting its values replaces it */
  other?: boolean
}

/** a part of a text with a font of its own (rich text): what is not said is not set (not bold, the cell's color and size) */
export interface TextRun {
  t: string
  /** the part has run properties: its font is the one they say, not the cell's */
  own?: boolean
  b?: boolean
  i?: boolean
  u?: boolean
  strike?: boolean
  color?: string
  /** size in points */
  sz?: number
  font?: string
  va?: 'superscript' | 'subscript'
}

/**
 * [col, text, styleIndex, kind (0 text,1 number,2 center), color?, parts of a rich text?, held: 1 when the cell shows
 * nothing and is not empty, having a formula or a value that is not an empty text (text beside it stops at it), fill: where
 * the number format fills the width of the cell, value: the number of a cell whose text does not read as it: `0.33` for
 * 0.3333333333333333, `1,250` (only what the grid is given has it: for its copies)]
 */
export type CellOut = [number, string, number, number, string?, TextRun[]?, 1?, Fill?, number?]

/** a data bar: where it runs in its cell (0 the left edge, 1 the right), and how it is painted */
export interface CondBar {
  from: number
  to: number
  color: string
  /** a gradient that fades toward this side; none: a solid bar */
  fade?: 'left' | 'right'
  border?: string
  /** where the axis between negative and positive values is */
  axis?: number
  axisColor?: string
}

/** what the conditional formats make of a place, over its own format */
export interface CondLook {
  css?: CellCss
  /** the text, when a rule's number format changes it, the color that format gives it and where it fills the width of the cell */
  text?: string
  color?: string
  fill?: Fill
  bar?: CondBar
  /** icon `i` of the set `set`: the one of level `level` of the `of` levels of its rule */
  icon?: { set: string; i: number; level: number; of: number }
  /** a bar or an icon that stands for the value: the text is not shown */
  hide?: boolean
}

/** the look of the columns c0 to c1 of a row */
export type CondRun = [c0: number, c1: number, look: CondLook]

export interface RowOut {
  r: number
  cells: CellOut[]
  /** the format (style index) of the row itself, when it has one: what its places without a cell show */
  s?: number
  /** the row's height is the file's, or it is hidden: the view does not fit it to its text (`rowfit.ts`) */
  fixed?: boolean
  /** what the conditional formats and table styles make of its places, in column order (a row may have nothing else) */
  cf?: CondRun[]
  /**
   * Where the sheet shows its formulas: the cells as they are drawn (on screen and on paper). `cells` are the values,
   * whatever is shown, for all that reads the sheet (copy, fit, find, names said to a screen reader, export).
   */
  drawn?: CellOut[]
}

export interface BlockOut {
  sheet: number
  r0: number
  r1: number
  rows: RowOut[]
  complete: boolean
  /** the sheet's default row height was set by hand: its rows are not fitted to wrapped text (`rowfit.ts`) */
  setRows?: boolean
  /** the sheet has conditional formats or styled tables: any edit may change the look of any of its cells */
  cond?: boolean
}

export interface CellDetail {
  value: string
  formula?: string
  type: string
  /** text entered after an apostrophe, which the editor of the cell shows before it */
  quoted?: boolean
  /** the sheet is protected and the format of the cell says "Hidden": what it holds is not told here (Excel's formula bar is empty) */
  hidden?: boolean
  /** where the cell links to, when it does (see `CellLink`) */
  links?: CellLink[]
  /** the rule the file gives the cell for what may be typed in it, when it has one */
  validation?: CellValidation
  /**
   * the formula that fills this cell and others: where it is, and the cells it fills. `spills`: a dynamic one, whose
   * values spill over the cells beside it (none: an array formula entered over them)
   */
  filled?: { formula: string; r: number; c: number; range: Range; spills?: boolean }
}

/** the data validation of a cell. Only a list is understood: the other kinds are kept in the file, and not enforced. */
export interface CellValidation {
  /** its kind, as the file says it: 'list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom' */
  type: string
  /** a list: the cell shows a button that opens it (a file can say not to); `xlsx.listValues` reads its values */
  dropdown?: boolean
  /** a list: its values, when they are typed in the rule */
  values?: string[]
  /** a list: the formula naming the cells that hold its values (no "="), when that is how it is given */
  source?: string
  /** a list: a value outside it is refused when typed (its error alert is on, of the kind that stops) */
  strict?: boolean
  /** the message shown when the cell is selected (Excel's "Input message"), when the rule has one */
  prompt?: { title?: string; text?: string }
}

/** the list of values cells take: typed (`values`) or held by cells (`source`); see the `validate` operation */
export interface ListRule {
  values?: string[]
  /** a formula naming cells: `$A$1:$A$9`, `Lists!$A$2:$A$40`, a defined name (no "=") */
  source?: string
  /** a value outside the list is refused when typed (default: true) */
  strict?: boolean
}

/** the values of a cell's list, for its dropdown: see `xlsx.listValues` */
export interface ListValues {
  /** the values as shown, in the order of the list, each once */
  values: string[]
  /** what to give `xlsx.set` for each, without a locale */
  inputs: string[]
  /** the list has more values than these */
  capped?: boolean
}

/** an input a validation refuses: the cell, and the message for it (the file's own when it has one) */
export interface Refused {
  r: number
  c: number
  title?: string
  message: string
}

/**
 * A link of a cell: one the file gives it (`<hyperlink>`), the HYPERLINK function of its formula, or a web or mail
 * address written in its text. It leads to an address (`href`), to a place in the workbook (`location`), or both.
 */
export interface CellLink {
  /** a web, mail or phone address as the file or the text has it; another file's path when it has no scheme */
  href?: string
  /** a place in the workbook as the file names it: a cell or range (`'Sheet 2'!A1`), a defined name */
  location?: string
  /** that place, when it is a sheet of the workbook: its first cell */
  goto?: { sheet: number; r: number; c: number }
  /** the hint the file gives for it */
  tooltip?: string
  /** a link of the file, the HYPERLINK function of the cell's formula, or an address in its text */
  from: 'file' | 'formula' | 'text'
}

/**
 * What an input was read as where it was typed. `'n'`: the number, and the number format typing gives a cell of the
 * General format ('' for none). `'b'`: TRUE or FALSE. `'e'`: the error value. `'s'`: the input is the text. `"'"`: the
 * input is the text, typed after an apostrophe (which the input no longer has). `'f'`: the input is the formula, with
 * its "=" (its format: `CellInput.fmt`); then the order whoever typed it reads dates in, where a date in its texts
 * leaves that open.
 */
export type CellReading = ['n', number, string] | ['b', boolean] | ['e', string] | ['s'] | ["'"] | ['f', ('day' | 'month')?]

export interface CellInput {
  r: number
  c: number
  /** raw user input ('' clears; '=…' formula) */
  input: string
  /**
   * The number to write as it is, in place of reading `input` (today's date by Ctrl+;): no format of the cell and no
   * locale has a say in it. A cell formatted as Text holds `input`.
   */
  value?: number
  /**
   * The number format a formula takes from the cells it reads, typed into a cell of the General format ("=A1" shows as
   * A1 does, "=A1+30" as the date A1 is), as it was resolved where it was typed ('' : none). Collaboration carries it:
   * the cells read may have other formats by the time others apply the input (a concurrent sort moved them). Left out:
   * resolved where the input is applied.
   * With `value`: the number format the cell gets with that number, whatever it had (not a cell formatted as Text).
   */
  fmt?: string
  /**
   * Set by a shared session where the input was typed, and applied as it says by everyone (see `CellReading`): the
   * separators of numbers and the data of dates differ between browsers, servers and their versions.
   */
  read?: CellReading
  /** set with `read`: the cell held text typed after an apostrophe, whose mark the input takes away (a style changes) */
  unquote?: boolean
  /** typed by hand: a web or mail address entered alone in the cell is saved as its link, with the look of one (as Excel does) */
  link?: boolean
}

/** how the inputs of an `xlsx.set` are read */
export interface SetOptions {
  /**
   * BCP 47 tag the numbers were typed in: its decimal and grouping separators (`1,5` and `1.234,5` in `de-DE`).
   * Undefined: a decimal point and commas grouping by thousands. Formulas are read the same in every locale; the first
   * whose dates may be read in two orders (`"05/12/2026"`) sets the locale's for the workbook (see `date-order.ts`).
   */
  locale?: string
  /**
   * The year a date typed without one is of (`3/4`, `Jan 5`): left out, this year. 0: the inputs are not what a person
   * typed now (the fields of a text file, the values of a list): only the forms such text always had are read, so that
   * a time, a date without a year or a leading apostrophe stay as written. A value of the cell's list that is text stays text.
   */
  year?: number
  /**
   * Refuse the inputs a person could not type: when the list of a cell (its data validation) takes no other values
   * than its own and one of `cells` is another, or one is a formula over a limit of Excel, nothing changes and the call
   * fails with the message for it. Left out, every input goes in, as with a paste.
   */
  validate?: boolean
  /**
   * The inputs are the lines of a pasted text, laid over the rows the filter shows from the first of them on: where
   * going past the hidden rows takes them over cells below the filter's range that hold something, nothing changes and
   * the call fails with the message for it (as a `paste` sheet operation does).
   */
  around?: boolean
  /**
   * The inputs are what a person entered: a table beside them takes them in, and a formula typed into an empty column
   * of one fills it, as Excel does (a step of Undo of its own). A `paste` sheet operation says it by its own `grow`.
   */
  grow?: boolean
  /**
   * The entry was finished with `Tab` in the last cell of the table of this name: once it is written (not when it is
   * refused), the table gets a new row, as `xlsx.addRow` gives it, and the result says which (`addedRow`).
   */
  addRow?: string
}

export type BorderKind = 'all' | 'outer' | 'inner' | 'none' | 'top' | 'bottom' | 'left' | 'right'

/** how a cell is aligned across (`<alignment horizontal>`) */
export const HORIZONTAL = ['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'] as const
/** and up and down (`<alignment vertical>`) */
export const VERTICAL = ['top', 'center', 'bottom', 'justify', 'distributed'] as const
/** the styles a border line can be given */
export const LINE_STYLES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'] as const
/** the patterns of a fill (`<patternFill patternType>`), solid among them */
export const PATTERNS = ['solid', 'darkGray', 'mediumGray', 'lightGray', 'gray125', 'gray0625', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis'] as const

/** the lines of a range of cells: its four edges, those between its rows and its columns, and the two across each cell */
export const RANGE_LINES = ['top', 'bottom', 'left', 'right', 'insideH', 'insideV', 'diagonalDown', 'diagonalUp'] as const
export type RangeLine = (typeof RANGE_LINES)[number]

/** a border line: its style and color (`#rrggbb`; none: black) */
export interface BorderLine {
  style: (typeof LINE_STYLES)[number]
  color?: string
}

/**
 * What the cells of a range have of their formats (`xlsx.formatOf`). What they differ in is left out; null is none of
 * it (no fill, the automatic color, the default alignment).
 */
export interface CellFormat {
  numFmt?: string
  font?: string
  sz?: number
  b?: boolean
  i?: boolean
  u?: boolean | 'double'
  strike?: boolean
  color?: string | null
  fill?: string | null
  pattern?: (typeof PATTERNS)[number] | null
  patternColor?: string | null
  align?: (typeof HORIZONTAL)[number] | null
  valign?: (typeof VERTICAL)[number]
  indent?: number
  wrap?: boolean
  shrink?: boolean
  rotate?: number | null
  direction?: 'ltr' | 'rtl' | null
  locked?: boolean
  hidden?: boolean
  /** the sheet is protected: `locked` and `hidden` cannot be changed */
  sheetProtected?: boolean
  /** by line of the range; a line its cells differ in is left out */
  lines: Partial<Record<RangeLine, BorderLine | null>>
}

export interface FmtPatch {
  border?: BorderKind
  /** lines of the range one by one; null takes a line away, and a line not named is left */
  lines?: Partial<Record<RangeLine, BorderLine | null>>
  borderColor?: string
  b?: boolean
  i?: boolean
  u?: boolean | 'double'
  strike?: boolean
  color?: string | null
  fill?: string | null
  /** the fill's pattern, drawn in `patternColor` over `fill`; null or 'solid': `fill` alone */
  pattern?: (typeof PATTERNS)[number] | null
  patternColor?: string | null
  align?: (typeof HORIZONTAL)[number] | null
  valign?: (typeof VERTICAL)[number] | null
  /** steps of indent, 0 to 250 */
  indent?: number
  shrink?: boolean
  /** the reading order; null: by the text */
  direction?: 'ltr' | 'rtl' | null
  /** what protecting the sheet does to the cell */
  locked?: boolean
  hidden?: boolean
  /** text rotation in degrees (-90…90), 255 = vertical stack, null = none */
  rotate?: number | null
  wrap?: boolean
  numFmt?: string
  sz?: number
  font?: string
  borderStyle?: 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double'
  /** reset to the default style */
  clear?: boolean
  /** apply this exact style index (paint format) */
  xf?: number
  /** apply the formats of a block of cells, repeated over the range (paint format; see `xlsx.formats`) */
  block?: FmtBlock
}

/**
 * The formats of a block of cells (`xlsx.formats`), to be given to other cells (`FmtPatch.block`): `xfs[i][j]` is the
 * style index of the block's i-th row shown and j-th column. Over a larger range the block is repeated.
 */
export interface FmtBlock {
  xfs: number[][]
  /** the block is of whole columns: the format each column has of its own, which its rows past `xfs` show */
  cols?: number[]
  /** the block is of whole rows: the format each row has of its own, which its columns past `xfs[i]` show */
  rows?: number[]
  /** the formats as content, by style index: what an operation sent to a room carries (an index is one workbook's) */
  styles?: Record<number, XfSpec>
}

export interface Range {
  r0: number
  c0: number
  r1: number
  c1: number
}

/** the status-bar figures of the cells in a range */
export interface RangeStats {
  /** cells that hold something (text and numbers included) */
  count: number
  /** cells whose value is a number (dates by their serial) */
  numericCount: number
  /** the sum of the numbers in the range */
  sum: number
  /** cells that hold an error: the sum and the average are of the others, and are not to be taken for the range's */
  errors?: number
  /**
   * The sum and the average as a cell of the range shows a number: in the format of the active cell (`xlsx.stats` `at`)
   * when it holds one, else of the first one that does. Left out where that format is General, or writes nothing.
   */
  sumText?: string
  averageText?: string
  /** the format (a style) of the first number counted, for `xlsx.figures` */
  format?: number
  /** the range is too long to be read whole (a sheet read by pages): the figures are those of its first rows */
  partial?: true
}

/** a change of where cells are (sheets by their part path) */
export type Relocation =
  /** rows or columns inserted (`n` > 0) or deleted (`n` < 0) at `at`; `rows`: the sheet's `rowLimit`, where it is not Excel's */
  | { kind: 'shift'; sheet: string; axis: 'row' | 'col'; at: number; n: number; rows?: number }
  /** the rows of `range` in another order */
  | { kind: 'sort'; sheet: string; range: Range }
  /** the cells of `range` cut and pasted `dr` rows and `dc` columns further, on sheet `to`; `over`: what was there is written over (see `MoveOp.over`), as it is by a paste and not by its Undo */
  | { kind: 'move'; from: string; to: string; range: Range; dr: number; dc: number; over?: boolean }
  /** a sheet deleted; `order`: the names the sheets had, in the order of the tabs (3-D references of a pending cut follow them) */
  | { kind: 'drop'; sheet: string; order?: string[] }

/** a column of a table renamed with its header cell; `area`: the cells of the table, on the sheet at `sheet` */
export type HeaderRename = ColumnRename & { sheet: string; area: Range }

/** how what is typed and not entered follows an operation of somebody else in a room (`collab/xlsx-typed.ts`) */
export interface TextFollows {
  /** `f`, a formula or a reference without its `=`, of a cell or a box of the sheet at `home`; `at`: that cell */
  text: (f: string, home: string, at?: { r: number; c: number }) => string
  /** where a cell of the sheet at `path` is now; null: it is gone */
  cell: (path: string, r: number, c: number) => { path: string; r: number; c: number } | null
}

/** what a copy of a sheet is made without */
export type NotCopied = 'controls' | 'objects' | 'slicers' | 'timelines' | 'queries'

export interface XlsxEditResult {
  /** `xlsx.comment` in a room: what the comment was */
  was?: DocComment | null
  /** the chart sheets, where the sheets changed: they stand among them */
  chartSheets?: ChartSheetInfo[]
  /** *Replace all*: how many cells show another text now, and how many hold the text and show what they did (results of formulas, dates, parts of a number format, numbers that read the same, rows the filter hides); `long`: the cells left because they would hold more than a cell does */
  replaced?: { cells: number; left: number; long?: string[] }
  /** cells were merged: how many values went, as a merged cell keeps one */
  dropped?: number
  /** a row was asked for with an entry (`SetOptions.addRow`) and refused: the entry is made, the row is not */
  rowRefused?: boolean
  /** the row a table got from `xlsx.addRow` or `SetOptions.addRow` */
  addedRow?: number
  /** rows were deleted that took all the data rows of a table: the first of them stayed, empty, and one less went */
  keptRow?: boolean
  /** rows were inserted at the end of a table's data, above its totals row: the ranges over its columns took them in (`growRanges`) */
  grows?: GrowOp[]
  /** header cells of tables were written: the columns renamed with them */
  renamed?: HeaderRename[]
  /** for the view: how this edit changed where cells are (a cut waiting to be pasted follows it, see `cutAfter`) */
  relocated?: Relocation
  sheet: number
  range: Range
  /** in a room: one of our edits taken back or made again around another's: no news for a pending cut */
  rebased?: boolean
  /** in a room: someone else's edit */
  remote?: boolean
  /** with `remote`: how what is being typed here follows it */
  follows?: TextFollows
  /** in a room: a part of a file imported here. It fills a sheet of its own: a pending cut stays, but for cells it writes */
  imported?: boolean
  /** the edit is an Undo: it takes back the last change not taken back yet */
  undone?: boolean
  /** in a room: an Undo or Redo of a comment with nothing left to take back (others deleted or answered it) */
  stale?: boolean
  /** with `stale`: the step is of cells cut and pasted, which have been changed since: none of it was taken back */
  left?: true
  /** `range` stands for the sheet (rows or columns inserted, their sizes, a filter…), not for cells that changed */
  sheetwide?: boolean
  /** style entries appended to the workbook (index → css/format) */
  styles?: { index: number; css: CellCss; format: string; local?: 14 | 22 }[]
  /** full layout after structural edits (sizes, merges, frozen panes…) */
  layout?: SheetProgress
  /** another sheet a table left, or came to: its filter buttons and the ends Tab adds a row at, as they are now */
  tablesAlso?: Pick<SheetProgress, 'sheet' | 'tableFilters' | 'tableEnds'>[]
  /** a sheet was duplicated (`bookOp`): what of the original the copy does not have */
  notCopied?: NotCopied[]
  /** sheet list changed */
  sheets?: SheetInfo[]
  /** the path of the sheet added (`bookOp` add, `xlsx.import`) */
  added?: string
  /** sheets whose formula values changed (cached rows are stale) */
  recalc?: number[]
  /**
   * the action made a value of a circular reference (formulas that read their own results) 0, or entered a formula
   * that is in one, in a workbook without iterative calculation: cells of the circle, which show 0 until it is broken
   * (8 at most)
   */
  circular?: { sheet: number; r: number; c: number }[]
  /**
   * in a room, the action changed what an iterated circle reads that holds the time or a random number: cells of it,
   * which keep their values, as no two copies would compute it alike (8 at most)
   */
  uncomputed?: { sheet: number; r: number; c: number }[]
  /** what-if data tables (by their first cell) that the action changed an input of: their results are not computed here */
  staleTables?: { sheet: number; r: number; c: number }[]
  /** the sheet reaches further than before (a formula filled cells past its last row / column): its rows and columns now */
  grown?: { rows: number; cols: number }
  /**
   * the steps undo and redo can take back after this edit: an edit that changed nothing (a sort of sorted rows) records
   * none, so this, not a count of results, says what the history holds
   */
  history?: { undo: number; redo: number }
  /** the step of undo the edit made, by a name that stays its own while others are made after it (see `widen`) */
  step?: number | string
  /**
   * several operations that are one step of undo (`xlsx.sheetOps`, and its undo and redo): what the ones before the last
   * did, in the order they were made; this result is that of the last
   */
  earlier?: XlsxEditResult[]
  /** a fill of mode `auto`: what it amounted to, `series` when at least one column (row) was continued, else `copy` */
  filled?: 'copy' | 'series'
  /** a sort: the rows of `range` in their new order (as `order` of the sort operation); left out past 20,000 rows */
  sorted?: number[]
  /** a format: the first and last row it changed, where they are not in `range` (borders are set on the cells beside it too) */
  rows?: [number, number]
  /** a filter operation: the rows the filter hides after it (as `hidden` of the operation) */
  filtered?: [number, number][]
  /** of a group opened: the runs of rows that came back */
  unfolded?: [number, number][]
  /** an edit of a selection: the rows it left as they were (as `skip` of the operation) */
  skipped?: SkipRows
  /** for the view, set by the collaboration layer: rows / columns a collaborator inserted (`n` > 0) or deleted (`n` < 0) at `at` */
  moved?: { axis: 'row' | 'col'; at: number; n: number }
}

/**
 * A cell format as content: the `<xf>` with the font, fill, border and number format code it points at (not their
 * indexes in some workbook's tables, which two collaborators may number differently while their edits cross). What
 * an operation says of a format it did not derive (paint format) is this, and every replica `adopt`s it into its own
 * table: the same content gives the same entry, or a new one appended alike everywhere.
 */
export interface XfSpec {
  xf: string
  font?: string
  fill?: string
  border?: string
  /** the code of a custom number format (built-in ones are told by the `numFmtId` in `xf`) */
  numFmt?: string
}

/** a copied cell: kind of value (as the workbook holds it: number, text, boolean, error…), value, format, formula (no "=") */
export type ClipCell = [type: number, value: number | string, style: number, formula?: string | null, dynamic?: boolean | null, held?: ClipHeld] | null

/** what a copied cell holds besides its value, format and formula (see `cellholds.ts`) */
export interface ClipHeld {
  /** the shared string that is its text, when the text has runs (rich text) */
  sst?: number
  /** attributes of `<c>` that go with the value: a picture placed in the cell */
  c?: string
  /** the content of its `<is>`: the runs of an inline string */
  is?: string
  /** attributes of its `<f>` the model does not have */
  f?: string
  /** the decimal mark of its number, of a text file whose own is the other one */
  mark?: '.' | ','
  /** its formula is an array formula: of the one cell, or of that many rows and columns, all of which are copied with it */
  array?: true | [number, number]
  link?: LinkHeld
}

/** a link of a cell as content: the address outside the file, the place in it, the text of its tip */
export interface LinkHeld {
  to?: string
  at?: string
  tip?: string
  show?: string
}

/** cells copied from a sheet (`xlsx.copy`): what the `paste` sheet operation writes, and what goes to the clipboard */
export interface XlsxClip {
  /** the values as shown, tab separated, a line per row: for other programs */
  text: string
  /** path of the sheet they are from */
  sheet: string
  range: Range
  /** by row, then column */
  cells: ClipCell[][]
  /**
   * Of cells cut: those whose formula the sheet hides, each as [row, column, the cell] of `cells`, where it has its value
   * alone. Moved they take the formula along (`movedCells`), copied they do not.
   */
  hidden?: [number, number, ClipCell][]
  /** where rows the filter hides were left out of `range`: the row of the sheet each row of `cells` is (`from.rows` of a paste) */
  rows?: number[]
  /**
   * [rows, columns] of the block copied, when it is larger than `cells`: what was selected ends in empty cells (`size` of
   * a paste). Of whole columns or rows, to the last row or column of the sheet.
   */
  size?: [number, number]
}

/**
 * The rows an edit leaves as they are, as runs [first, last] in order: those the sheet's filter hides. Left out, they
 * are found where the edit is made; in a room the others are told them (`XlsxEditResult.skipped`).
 */
export type SkipRows = [number, number][]

/** a cell of a table another program put on the clipboard, as its HTML says it (`xlsx.pasteTable`) */
export interface PastedSheetCell {
  /** what it shows */
  text: string
  /** the value the clipboard says it holds (a string is text, whatever it looks like); left out: `text` is read as typed */
  v?: number | boolean | string
  /** `v` is the value of a cell copied here: taken also where `text` reads as another number (`1,235` in thousands), or as none */
  sure?: true
  numFmt?: string
  look?: Pick<FmtPatch, 'b' | 'i' | 'u' | 'strike' | 'color' | 'fill' | 'align' | 'valign' | 'wrap'>
  borders?: Partial<Record<'top' | 'bottom' | 'left' | 'right', [style: NonNullable<FmtPatch['borderStyle']>, color: string]>>
  /** the address it links to */
  link?: string
  /** [rows, columns] it is merged over; the places it covers are null */
  span?: [number, number]
}

/** how many operations `xlsx.sheetOps` takes as one step */
export const MAX_JOINED = 100

/** how many cells `link` gives a link at once: each has an entry of its own in the file, and Excel reads 65,530 of a sheet */
export const MAX_LINKED = 10_000

/** the longest address, or place in the workbook, a link of a file for Excel may have */
export const MAX_LINK = 2079

/** why a link is refused that is longer than that */
export const LINK_LONG = 'This link is too long: Excel takes 2,079 characters at most'

/** why links are refused that a sheet has no room for (see `MAX_SPLIT`) */
export const LINKS_FULL = 'Too many links: a sheet takes 65,530 at most'

export type SheetOp =
  | { op: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols'; at: number; n: number }
  | { op: 'merge' | 'unmerge'; range: Range; mode?: 'all' | 'across' | 'down' }
  | { op: 'hideRows' | 'hideCols'; a: number; b: number; hidden: boolean }
  /**
   * Groups of rows or columns folded: the runs to hide and to show, and the summary rows (columns) marked collapsed or
   * no longer (see `outline.ts`). A row the sheet's filter hides stays hidden.
   */
  /** `exact`: the rows of `show` are those that come back (as a room is told); else those of them that folding hid */
  | { op: 'outline'; axis: 'rows' | 'cols'; hide: [number, number][]; show: [number, number][]; marks: [number, boolean][]; exact?: boolean }
  | { op: 'gridlines'; show: boolean }
  | { op: 'colWidth'; c0: number; c1: number; px: number }
  /**
   * Columns widened for what an edit wrote. `joins`: the step of that edit (`XlsxEditResult.step`), which they become
   * part of wherever it is by now (one Undo takes back both). Undone meanwhile, they stay as they are; so does a column
   * whose width was set since. Without `joins`: these widths (they may be narrower ones) as a step of their own.
   */
  | { op: 'widen'; cols: { c: number; px: number }[]; joins?: number | string }
  /**
   * Gives the rows r0 to r1 the height `px` (0: hides them). Without `px` the heights they have are taken away, but those
   * of hidden rows: each is then as high as its cells need (`rowfit.ts`), as after Excel's AutoFit.
   */
  | { op: 'rowHeight'; r0: number; r1: number; px?: number }
  /**
   * The heights an edit's rows are given where none follows by itself (Wrap text on merged cells), each `[r0, r1, px]`.
   * `joins`: as of `widen`, the step of that edit, which they become part of. A row whose height was set since keeps it; in a
   * room, of a height set by hand and one of these made at the same time, the later one in the room's order counts.
   */
  | { op: 'rowHeights'; rows: [number, number, number][]; joins?: number | string }
  | { op: 'freeze'; rows: number; cols: number }
  /**
   * Fills `range` from its first row / column. `mode: 'series'`: continue the source values in `src` (the linear trend
   * of numbers and dates, dates whole months apart by months, names of days and months, quarters, ordinals, text that
   * ends in a number, or begins with one, counted up) instead of repeating them; the part of `range` inside `src` is left as it is.
   * `mode: 'auto'` (also with `src`): the drag of the fill handle, which decides per column (row) as Excel does: two or
   * more numbers or dates continue (dates at uneven steps are repeated), one number is copied, or counted up where `src`
   * holds a text, a date or TRUE beside it, one date, name, quarter, ordinal or text with a number goes on, anything else repeats the
   * source block (`XlsxEditResult.filled` says what it amounted to).
   * `names`: lists of names that go on beside the English days and months, the first after the last (see `seriesNames`):
   * said with the fill, so that every copy of a room knows them.
   * Without a mode `src` says that the first row / column is not one of the cells selected: the edit's own range (what
   * Undo goes back to) starts after it.
   */
  /** `skip` (here and in `clear`, `paste`): see `SkipRows` */
  | { op: 'fill'; range: Range; dir: 'down' | 'right'; mode?: 'series' | 'auto'; src?: Range; names?: string[][]; skip?: SkipRows }
  /** clears the contents of every cell of the range (the rows not shown yet included); formats stay */
  /** `hidden`: the rows the sheet's filter hides are cleared too (the cells were cut) */
  /**
   * `cut`: of cells cut, the block selected, empty cells at its end too. The header cells of a table that lies whole in
   * it are left as they are: the paste that moves the table empties them (a table is never over a blank header).
   * `keeps`: those tables (their parts) as the one who cut had them, whose headers are left wherever a change made
   * meanwhile has put them: what a header cell says must not turn on the order two copies apply operations in.
   */
  | { op: 'clear'; range: Range; hidden?: boolean; skip?: SkipRows; cut?: Range; keeps?: string[]; checks?: boolean }
  /**
   * Writes copied cells (`xlsx.copy`) with their top left at that of `range`: values, formats, formulas. `from`: where
   * they were copied; `moved`: they were cut (and are cleared there): references to them follow them here.
   */
  /**
   * `size`: [rows, columns] of the block, when it is larger than `cells`: the cells past them are empty, and empty
   * what they are pasted on.
   * `clears`: the cells cut are still where they were: they are cleared there with the paste, one step of undo (in a room
   * the clear is an operation of its own, sent before the paste).
   * `styles`: the formats of the cells as content, by the style index they have in `cells` (a style index is the table of
   * the workbook they were copied in: in a room, a collaborator's numbers its entries otherwise); without it, the
   * indexes are this workbook's
   * `kept`: the formulas are written for where they go, and are not moved (cells cut and then changed, see `PendingCut`).
   * The rows of `cells` go to the rows from that of `range` on that are not in `skip`; `from.rows`: the row each was
   * copied from, where that is not `from.r0` and the rows after it. `from.names`: the sheet whose own names the formulas
   * use, where that is not `from.sheet` (cells that somebody moved to another sheet after they were cut or copied).
   */
  | { op: 'paste'; range: Range; cells: ClipCell[][]; from: { sheet: string; r0: number; c0: number; name?: string; names?: string; rows?: number[] }; moved?: boolean; clears?: boolean; kept?: boolean; styles?: Record<number, XfSpec>; skip?: SkipRows; size?: [number, number]; grow?: boolean }
  /**
   * `order`: the rows of the range in their new order (index i: the row, counted from the first, that goes to row i).
   * Given, the rows are moved so, not sorted again: in a room the same rows move for everyone, also where someone
   * typed in one of them at the same moment. An order that does not fit the range is left out.
   */
  | { op: 'sort'; range: Range; col: number; desc?: boolean; order?: number[] }
  /**
   * The list of values the cells of `range` take (a data validation of the list kind), in place of whatever
   * validation they had; `rule: null` only takes that away. The cells already filled are not checked.
   */
  | { op: 'validate'; range: Range; rule: ListRule | null }
  /**
   * The link of the cells of `range` (`null`: none), one on each, in place of what they had: cells that had none get
   * the look of a link, cells that lose theirs lose that look. `text`: what the first cell says when it is empty.
   */
  | { op: 'link'; range: Range; link: LinkHeld | null; text?: string; skip?: SkipRows }
  /**
   * The sheet's filter: on over `range` (its first row is the header row, the rows under it are what it filters), or,
   * `range: null`, off (every row it hid is shown, its criteria are gone). The range is cut to the cells the sheet has
   * (a whole column selected is filtered as far as its cells go); `exact`: it was cut already, where the filter was
   * made, and is taken as it is (in a room every participant's sheet may reach further or less far at that moment).
   */
  | { op: 'filter'; range: Range | null; exact?: boolean }
  /**
   * The values of filter column `col` (a column of the sheet) whose rows are shown: as the cells show them, '' for
   * blank cells; null clears the column's criterion. The rows are then hidden or shown by every column's values.
   * `hidden`: the rows to hide, as runs [first, last] counted from the filter's header row. Given, those rows are
   * hidden and the others shown, the cells are not looked at again: in a room the same rows hide for everyone, also
   * where someone typed in one of them at the same moment.
   */
  | { op: 'filterBy'; col: number; shown: string[] | null; hidden?: [number, number][] }
  /**
   * A table grows: it takes in the rows `down` (from, to) under it and the columns `right` of it, those that touch it
   * where it is applied; the rows it gets get the formats of the row above and the formulas of its calculated columns,
   * as do the data rows `rows` (from, to). `calc`:
   * the formula of cell (r, c) makes its column a calculated one and fills its empty cells; with `over` it takes the
   * place of the formula the column has, in the cells that hold that one. Made where a cell was typed
   * (`SetOptions.grow`, `grow` of a `paste`), and applied as it says everywhere.
   */
  | { op: 'table'; table: string; down?: [number, number]; right?: [number, number]; rows?: [number, number]; calc?: { r: number; c: number; f: string; over?: true } }

export type BookOp =
  | { op: 'add'; name?: string; after?: number }
  | { op: 'rename'; index: number; name: string }
  /** the sheet's tab taken away or brought back (one that is shown has to stay) */
  | { op: 'hide'; index: number; hidden: boolean }
  | { op: 'delete'; index: number }
  | { op: 'move'; from: number; to: number }
  /** a copy of the sheet (cells, formats, widths, merges) after it, called "Name (2)" */
  | { op: 'duplicate'; index: number }

export interface FindOptions {
  matchCase?: boolean
  /** whole cell contents */
  whole?: boolean
  /** search formula text instead of values */
  formulas?: boolean
  /** the signs the reader sees numbers with (`shownSigns`): matched, and replaced in, as shown with them */
  shown?: ShownSigns
}

export interface FindMatch {
  r: number
  c: number
  /** the text of the cell the match was found in (value or formula), as the cell shows it */
  text: string
}

/** a text a cell is searched and replaced in */
export interface CellText {
  text: string
  /**
   * What the cell gets when a replacement made this text of it: the number, or what is typed. Null: it says nothing the
   * cell could hold (no date any more), and the cell stays as it is.
   */
  read(next: string): { value: number } | { input: string; text?: boolean } | null
}

/** which of the matches of a search are asked for */
export interface FindPart {
  /** rows before this one are not searched: they were, while the sheet was still being read */
  r0?: number
  /** the first match returned, counted from 0 among those found */
  from?: number
  /** the most matches returned */
  limit?: number
  /**
   * search for about this long (ms), at least a block of rows, and say how far (`FindResult.rows`): the rest is asked
   * for from there. A search that is no longer wanted is simply not asked on, and edits and scrolling get between.
   */
  ms?: number
  /** stop when the matches asked for are found: `total` is not of all of them then */
  first?: boolean
}

export interface FindResult {
  /** the matches from `from` on, as many as are returned at once */
  matches: FindMatch[]
  from: number
  /** how many there are in the rows searched */
  total: number
  /** the rows searched: all those before this one */
  rows: number
  /** false while rows are left: not searched yet (`FindPart.ms`), or still being read */
  done: boolean
}

/**
 * Excel's limits of a formula a person types ("Excel specifications and limits"): its characters with the "=", the
 * functions inside one another, the arguments of one call and the characters of a text in it
 */
export const EXCEL_CHARS = 8192
export const EXCEL_NEST = 64
export const EXCEL_ARGS = 255
export const EXCEL_TEXT = 255

/** how a formula over one of them is refused (the view says each in its language) */
export const LIMIT_MESSAGE = {
  chars: `A formula can be ${EXCEL_CHARS.toLocaleString('en-US')} characters long at most, Excel's limit.`,
  nest: `A formula can nest ${EXCEL_NEST} functions inside one another at most, Excel's limit.`,
  args: `A function can take ${EXCEL_ARGS} arguments at most, Excel's limit.`,
  text: `A text inside a formula can be ${EXCEL_TEXT} characters long at most, Excel's limit.`,
}

/** how a formula Excel cannot read is refused, after the name of the function where one is at fault (`ExcelFault`) */
export const FAULT_MESSAGE = {
  few: 'Too few arguments for this function.',
  many: 'Too many arguments for this function.',
  range: 'This argument of the function has to be a range of cells.',
  twice: 'The same name is used twice.',
  noName: 'A name has to stand here.',
  empty: 'There is nothing to calculate: the last argument is empty.',
  rc: 'C and R mean a column and a row: they cannot be names.',
  big: 'The number is larger than Excel takes (9.99999999999999E+307).',
  small: 'The number is closer to 0 than Excel takes (1E-309).',
  error: 'This error cannot be written in a formula.',
  spill: 'The # has to follow a cell, a name or a function that gives cells.',
  link: 'This file has no link to that workbook.',
}

/** what is said of a filter put over the cells of a table (the view says it in its language) */
export const TABLE_FILTER = 'These cells are part of a table, which has a filter of its own.'

/** why an edit that would cut through a structure of the sheet is refused (see `whole.ts`; the view says each in its language) */
export const ARRAY_PART = 'This would change part of an array formula, which is one formula for all of its cells. Change, clear or delete all of them together, and insert rows or columns outside it.'
export const ARRAY_SORT = 'This range has an array formula, whose cells cannot be moved one by one: it cannot be sorted.'
export const ARRAY_MERGE = 'These cells hold an array formula: they cannot be merged.'
export const TABLE_MERGE = 'These cells are part of a table: cells of a table cannot be merged.'
export const TABLE_OVERLAP = 'A table cannot be moved onto another table, the filter of the sheet or merged cells: choose another place.'
export const TABLE_HEADER = 'The header row of a table stays with its table: delete the whole table, or leave the header row out of what you delete or sort.'
export const PIVOT_WHOLE = 'The selection holds a PivotTable, which cannot be changed or removed here.'
export const PIVOT_PART = 'These cells are part of a PivotTable, which is made from its source data: it cannot be typed over, merged, sorted, split or removed here.'
/** why an edit that cannot go around the rows a filter hides is refused (see `filtered.ts`) */
export const HIDDEN_PASTE = 'Rows the filter hides hold data that pasting here would drop. Show them (clear the filter, or unhide the rows) first.'
/** why an edit that would part a link over more cells than a link is split into is refused (see `MAX_SPLIT`) */
export const LINK_PART = 'A link covers more cells than can be split apart: change all of the cells it is on, or none of them.'
export const HIDDEN_MERGE = 'Rows the filter hides hold data that merging would drop. Show them (clear the filter, or unhide the rows) first.'
export const HIDDEN_BELOW = 'Going around the rows the filter hides, the block would reach cells below the list that hold data. Clear the filter or unhide the rows, or make room below the list, first.'
/** why a sheet cannot be duplicated: memory has no room for its rows twice (or has not even all of them once), or an Excel sheet has none for them */
export const COPY_LARGE = 'This sheet is too large to be duplicated: there is not enough memory for its rows twice.'
export const COPY_LONG = 'This sheet has more rows than an Excel sheet can hold, so it cannot be duplicated.'
/** why rows / columns inserted in a room are not taken out again by an undo */
export const INSERT_KEPT = 'The rows or columns you inserted hold data entered since then, so they stay. Delete them if you do not need them.'
