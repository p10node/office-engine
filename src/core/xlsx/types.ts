export interface SheetInfo {
  name: string
  index: number
  path: string
  hidden: boolean
}

/** CSS-ish props for a cell format (cellXfs entry). Keys are React style keys. */
export type CellCss = Record<string, string | number>

export interface WorkbookMeta {
  sheets: SheetInfo[]
  styles: CellCss[]
  /** number format code per style */
  formats: string[]
  /** CSS for font 0 (grid default) */
  baseFont: CellCss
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
  x?: Record<string, string>
}

export interface Merge {
  r0: number
  c0: number
  r1: number
  c1: number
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
  frozen?: { rows: number; cols: number }
  gridLines?: boolean
  /** only when done */
  merges?: Merge[]
  /** only when done: the sheet's filter (null: it has none) */
  filter?: SheetFilter | null
  error?: string
  /** formula values were (re)computed: cached rows are stale */
  recalc?: boolean
}

/** the filter of a sheet: its cells (the first row is the header row) and the columns that have a criterion */
export interface SheetFilter {
  range: Merge
  cols: number[]
}

/** the values of a filter column, for its list: see `xlsx.filterValues` */
export interface FilterValues {
  /** the distinct values of the column as shown, in order (numbers and dates by value, then texts), '' (blank cells) last */
  values: string[]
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

/** [col, text, styleIndex, kind (0 text,1 number,2 center), color?, parts of a rich text?] */
export type CellOut = [number, string, number, number, string?, TextRun[]?]

export interface RowOut {
  r: number
  cells: CellOut[]
  /** the format (style index) of the row itself, when it has one: what its places without a cell show */
  s?: number
  /** the row's height is the file's, or it is hidden: the view does not fit it to its text (`rowfit.ts`) */
  fixed?: boolean
}

export interface BlockOut {
  sheet: number
  r0: number
  r1: number
  rows: RowOut[]
  complete: boolean
  /** the sheet's default row height was set by hand: its rows are not fitted to wrapped text (`rowfit.ts`) */
  setRows?: boolean
}

export interface CellDetail {
  value: string
  formula?: string
  type: string
  /** where the cell links to, when it does (see `CellLink`) */
  links?: CellLink[]
  /** the rule the file gives the cell for what may be typed in it, when it has one */
  validation?: CellValidation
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

export interface CellInput {
  r: number
  c: number
  /** raw user input ('' clears; '=…' formula) */
  input: string
  /**
   * The number format a formula takes from the cells it reads, typed into a cell of the General format ("=A1" shows as
   * A1 does, "=A1+30" as the date A1 is), as it was resolved where it was typed ('' : none). Collaboration carries it:
   * the cells read may have other formats by the time others apply the input (a concurrent sort moved them). Left out:
   * resolved where the input is applied.
   */
  fmt?: string
}

/** how the inputs of an `xlsx.set` are read */
export interface SetOptions {
  /**
   * BCP 47 tag the numbers were typed in: its decimal and grouping separators (`1,5` and `1.234,5` in `de-DE`).
   * Undefined: a decimal point and commas grouping by thousands. Formulas are read the same in every locale.
   */
  locale?: string
  /**
   * Refuse the inputs a person could not type: when the list of a cell (its data validation) takes no other values
   * than its own and one of `cells` is another, nothing changes and the call fails with the message for it. Left out,
   * every input goes in, as with a paste.
   */
  validate?: boolean
}

export type BorderKind = 'all' | 'outer' | 'inner' | 'none' | 'top' | 'bottom' | 'left' | 'right'

export interface FmtPatch {
  border?: BorderKind
  borderColor?: string
  b?: boolean
  i?: boolean
  u?: boolean
  strike?: boolean
  color?: string | null
  fill?: string | null
  align?: 'left' | 'center' | 'right' | null
  valign?: 'top' | 'center' | 'bottom' | null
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
  /** the range is too long to be read whole (a sheet read by pages): the figures are those of its first rows */
  partial?: true
}

export interface XlsxEditResult {
  sheet: number
  range: Range
  /** undo and redo: `range` stands for the sheet (rows or columns inserted, their sizes, a filter…), not for the cells that changed */
  sheetwide?: boolean
  /** style entries appended to the workbook (index → css/format) */
  styles?: { index: number; css: CellCss; format: string }[]
  /** full layout after structural edits (sizes, merges, frozen panes…) */
  layout?: SheetProgress
  /** sheet list changed */
  sheets?: SheetInfo[]
  /** sheets whose formula values changed (cached rows are stale) */
  recalc?: number[]
  /** the sheet reaches further than before (a formula filled cells past its last row / column): its rows and columns now */
  grown?: { rows: number; cols: number }
  /**
   * the steps undo and redo can take back after this edit: an edit that changed nothing (a sort of sorted rows) records
   * none, so this, not a count of results, says what the history holds
   */
  history?: { undo: number; redo: number }
  /** a fill of mode `auto`: what it amounted to, `series` when at least one column (row) was continued, else `copy` */
  filled?: 'copy' | 'series'
  /** a sort: the rows of `range` in their new order (as `order` of the sort operation); left out past 20,000 rows */
  sorted?: number[]
  /** a filter operation: the rows the filter hides after it (as `hidden` of the operation) */
  filtered?: [number, number][]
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
export type ClipCell = [type: number, value: number | string, style: number, formula?: string, dynamic?: boolean] | null

/** cells copied from a sheet (`xlsx.copy`): what the `paste` sheet operation writes, and what goes to the clipboard */
export interface XlsxClip {
  /** the values as shown, tab separated, a line per row: for other programs */
  text: string
  /** path of the sheet they are from */
  sheet: string
  range: Range
  /** by row, then column */
  cells: ClipCell[][]
}

export type SheetOp =
  | { op: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols'; at: number; n: number }
  | { op: 'merge' | 'unmerge'; range: Range; mode?: 'all' | 'across' | 'down' }
  | { op: 'hideRows' | 'hideCols'; a: number; b: number; hidden: boolean }
  | { op: 'gridlines'; show: boolean }
  | { op: 'colWidth'; c0: number; c1: number; px: number }
  | { op: 'rowHeight'; r0: number; r1: number; px: number }
  | { op: 'freeze'; rows: number; cols: number }
  /**
   * Fills `range` from its first row / column. `mode: 'series'`: continue the source values in `src` (the linear trend
   * of numbers and dates, text that ends in a number counted up) instead of repeating them; the part of `range`
   * inside `src` is left as it is. `mode: 'auto'` (also with `src`): the drag of the fill handle, which decides per
   * column (row) as Excel does: two or more numbers or dates continue, one number is copied, one date or text with a
   * number counts up, anything else repeats the source block (`XlsxEditResult.filled` says what it amounted to).
   */
  | { op: 'fill'; range: Range; dir: 'down' | 'right'; mode?: 'series' | 'auto'; src?: Range }
  /** clears the contents of every cell of the range (the rows not shown yet included); formats stay */
  /** `hidden`: the rows the sheet's filter hides are cleared too (the cells were cut) */
  | { op: 'clear'; range: Range; hidden?: boolean }
  /**
   * Writes copied cells (`xlsx.copy`) with their top left at that of `range`: values, formats, formulas. `from`: where
   * they were copied; `moved`: they were cut (and cleared there): references to them follow them here.
   */
  /**
   * `styles`: the formats of the cells as content, by the style index they have in `cells` (a style index is the table of
   * the workbook they were copied in: in a room, a collaborator's numbers its entries otherwise); without it, the
   * indexes are this workbook's
   */
  | { op: 'paste'; range: Range; cells: ClipCell[][]; from: { sheet: string; r0: number; c0: number }; moved?: boolean; styles?: Record<number, XfSpec> }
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

export type BookOp =
  | { op: 'add'; name?: string; after?: number }
  | { op: 'rename'; index: number; name: string }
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
}

export interface FindMatch {
  r: number
  c: number
  /** text the match was found in (value or formula) */
  text: string
}

/** what is said of a filter put over the cells of a table (the view says it in its language) */
export const TABLE_FILTER = 'These cells are part of a table, which has a filter of its own.'
