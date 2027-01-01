/**
 * XLSX editing: cell values/formats live in the worker's SheetData; on save each
 * edited sheet is streamed through a rewriter that only touches edited rows.
 */
import type { CircleCell } from './calc'
import { officeHex } from '../color'
import { sheetName } from '../names'
import { plainStream } from '../xmlform'
import { relOfType, relsPathFor, type OpcPackage, type Rel } from '../opc'
import { checkedComment, type DocComment } from '../comments'
import { copyComments, longComments, writeXlsxComments } from './comments'
import {
  clone, el, escAttr, escText, relIdAttrs, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, setOrdered, textContent,
  type RChild, type RNode, xText,
} from '../raw'
import { comparable, searcher } from '../find'
import { decodeEntities, kid, kids, parseXml } from '../xml'
import { BUILTIN_FORMATS, isDateFormat, isPercentFormat, signsOf, spaced, type ShownSigns, quotedFormat } from './numfmt'
import { inputLocale, numberSyntax, percentText, readTyped, unclearAmount, type TypedNumber } from '../number-input'
import { evenSteps, monthSeries, nameIndex, numberedText, seriesAmong, textSeries, type NumberedText } from './series'
import { dict } from '../dict'
import { ruleFormulas, writeDateOrder } from './date-order'
import { ofDateColumn, withTime } from '../date-columns'
import { countsOn, dateSyntax, DURATION, readDateTime, serialFrom1904, shownSigns, timeOnly } from './typed-date'
import { inOrder } from './calc'
import { parseSheetStyles } from './styles'
import { XF_COMPLEMENT_URI } from './checkbox'
import { getDate1904, isoToSerial, serialSeconds, serialToYmd, setDate1904 } from './formula/dates'
import { HORIZONTAL, LINE_STYLES, PATTERNS, VERTICAL } from './types'
import type { BorderLine, CellFormat, CellText, HeaderRename, BookOp, BorderKind, CellInput, CellReading, ClipCell, ClipHeld, LinkHeld, ColInfo, FilterValues, FindOptions, FmtBlock, FmtPatch, ListRule, ListValues, Merge, Range, Refused, Region, RowAttrs, SetOptions, SheetOp, SheetProgress, SkipRows, XfSpec, XlsxClip, XlsxEditResult, Relocation, NotCopied, PastedSheetCell } from './types'
import { filteredRow, inRuns, isRuns, listFor, rowsFrom, rowsLeft, runsOf, type RowRuns } from './filtered'
import { criterionTest } from './criteria'
import { ColumnLook, textKind } from './header'
import { columnWidth } from './digits'
import { FIRST_OWN_FORMAT, fitNumberFormats, savedTooMany, tooManyFormats } from './format-limit'
import { CELL_TOO_LONG, MAX_CELL_TEXT, MAX_NUMBER_FORMATS } from './limits'
import { LIST_REFUSED, LIST_SOURCE_BAD, listFormula, followValidations, mapValidations, placed, sortValidations, stops, validationAt, validationsXml, IN_EXT, withinRange, withoutRange, type DataValidation } from './validation'
import { fitDrawing, measureOf } from './anchors'
import { crc32 } from '../zipwrite'
import { arraysOf, cutBy, resultsAmong, resultsLeft, wholeArrays, writtenOver, type CellEdit } from './whole'
import { panesRead, samePanes } from './panes'
import { outerEdges, type EdgeSide } from './borders'
import { clearRowHeights, defaultStyle, dressInserted, expandShared, overflows, plainAt, restore, setColCollapsed, setColStyle, setColWidth, setFormula, setMerge, rowsWithHeight, setRowHeight, shiftSheet, snapshot, type Snapshot } from './structure'
import { ANY_NAME, columnRenamer, dateOrderOpen, dropSheetInFormula, FormulaSyntaxError, growRanges, stripFunctionPrefixes, moveRefsInFormula, namesIn, nameSheets, parseFormula, refsIn, renameSheetInFormula, shiftFormula, sortedFormula, translateFormula, translateRule, withFunctionPrefixes, type Ast, type GrowOp, type MoveOp, type RefAddr, wholeColumns, parseStructured, resolveStructured } from './formula'
import { applyDelta, joinCols, layoutDelta, layoutState, restoreDelta, saysNothing, type LayoutDelta, type LayoutState } from './layout'
import { PageLease, RESIDENT_CELLS, importName, loadDelimited, type DelimitedImport, type SheetLoader } from './import'
import { blockSize, lineRow, tsvCell } from './clip'
import { nameFrom, refsBack } from './formula'
import { compare } from './formula/values'
import type { ColumnRename, TableInfo, Value } from './formula'
import { INTERSECT, TOO_DEEP } from './formula/parser'
import { tokenize } from './formula/lexer'
import { dataTablesOf, staleDataTables } from './datatable'
import { dataTableXml, isXml, numberFormula, VALUE_FORMULA, xtraOf, type CellXtra } from './cellxtra'
import { dropOrphanSlicers, fitQueryTables, WB_ORDER } from './fit-parts'
import { calculatedColumns, fitTotals, obstacles, reach, readableGrowth, reshapeTable, tableGrowth, totals, totalsRow, within, type Written } from './grow'
import { applyXtra, moveHeld, oneCellArray, putCell, readHeld, readLink, readXtra, SheetLinks, takeCell, text, typedAddress } from './cellholds'
import { safeHref } from '../url'
import { copySheet } from './sheet-copy'
import { namesColumns, sameFormula } from './column-formula'
import { cellAsks, cellFit, fontRowHeight } from './rowfit'
import { MergeIndex } from './merge-index'
import { originOf } from './cond-area'
import { declared, dropTableParts, outside, followChange, followParts, placedTable, renameTableColumns, followRest, followTail, MAX_SPLIT, partPatch, patchPart, placeRels, resizeRules, rewriteFor, type Made, sheetTail, tailNow, tailOfXml, tailSteps, turned, withPlaces, type PartEdit, type Namespaces, type PartPatch, type RefChange, type SectionEdit, type TailOf, type Transform } from './follow'
import { rowSays,
  followColumns,
  followingCells,
  parseRange,
  colAt, colName, decodeX, DEFAULT_STYLES_PART, lastRowOf, ownRow, MAX_COL, MAX_ROWS, MAX_TEXT_ROWS, parseRef, rowSizesOf, SheetData, sheetFilter, stylesPartOf, tableInfo, T_BOOL, T_DATE, T_EMPTY, T_ERR, T_NUM,
  T_SST, T_STR, XlsxWorkbook, type FilterCol, type ListItem, type ListRead, listCache, type ListCache, wrote,
  withZeros,
  ROW_KEEP,
} from './workbook'
import { ofAnotherBook, quoteSheet, THIS_BOOK } from './formula/refs'
import { asExcel, capitalFunctions, excelFault, formulaForFile, plainSigns, renameCellNames, ruleForFile, SIGNED_TIME, type Book } from './formula/excel'
import { MarkFlags, MarkTracker, type MarkOwner } from './marks'
import { COPY_LARGE, COPY_LONG, EXCEL_ARGS, EXCEL_CHARS, EXCEL_NEST, EXCEL_TEXT, HIDDEN_BELOW, HIDDEN_MERGE, HIDDEN_PASTE, LIMIT_MESSAGE, LINK_LONG, LINK_PART, LINKS_FULL, MAX_JOINED, MAX_LINK, MAX_LINKED, TABLE_HEADER, TABLE_FILTER, TABLE_OVERLAP, FAULT_MESSAGE } from './types'
import { clearedClip, cutBlock, cutFrom, relocationBack, withCleared } from './clip'
import { replaceInRuns } from './runs'

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

type Entry = [number, unknown, number]
/** what *Replace* did to the text of a cell: `places` of `text` say `by`, which makes it `next` */
interface Replaced {
  text: string
  places: [number, number][]
  by: string
  next: string
}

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
  /** the cells an array formula entered over a range filled from this cell, before / after: an array goes with its formula, and comes back with it */
  prevA?: Range
  nextA?: Range
  /** what the cell held of the file beside its value (`SheetData.xtra`), before / after, when the change wrote it */
  x?: { prev?: CellXtra; next?: CellXtra }
}
/** the link of one cell before and after a change (null: none) */
export interface LinkChange {
  key: number
  prev: LinkHeld | null
  next: LinkHeld | null
}
/** what the formulas know of the workbook besides its cells: the defined names and the tables */
interface BookState {
  names: XlsxWorkbook['names']
  tables: XlsxWorkbook['tables']
  pivots: XlsxWorkbook['pivots']
}

/** a table that a cut took along: its part, the sheet it was on and the one it went to */
export interface TableMove {
  part: string
  from: string
  to: string
  /** the cells it was over on `from`, and those it is over on `to`; rows and columns inserted or deleted move them */
  was?: Range
  is?: Range
  /** which rows and columns of those are the ones it had: the same ones must be left of each (see `followRecord`) */
  own?: { was: Spans; is: Spans }
}

/** runs of rows and of columns, each `[first, last, which of the table's own the first is]` */
export interface Spans {
  rows: [number, number, number][]
  cols: [number, number, number][]
}

const spansOf = (g: Range): Spans => ({ rows: [[g.r0, g.r1, 0]], cols: [[g.c0, g.c1, 0]] })

/** the columns a table had when a cut's change was recorded, and where the table was */
export interface ColumnsThen {
  part: string
  names: string[]
  /** the ids its part gives them: a column is that one wherever it stands, and whatever it is called */
  ids: number[]
  area: Range
}

const columnIds = (xml: string): number[] => [...xml.matchAll(/<(?:[\w.-]+:)?tableColumn\s[^>]*?\bid="(\d+)"/g)].map((m) => Number(m[1]))

export interface Change {
  /** its number among the steps of undo made in this workbook */
  step?: number
  /** one of several operations made as one (`sheetOps`): the step before it, taken back and made again with it */
  joins?: number
  /** the paste of cells cut: the step before it that cleared them where they were, taken back and made again with it */
  with?: number
  sheet: number
  cells: CellChange[]
  range: Range
  /** `range` stands for the sheet or its filter, not for cells that changed (see `XlsxEditResult.sheetwide`) */
  sheetwide?: boolean
  /**
   * what the change did to the layout (merges, sizes, hidden rows, panes, filter): only the keys it touched, each with its
   * value before and after (see `layout.ts`: undoing puts back those keys and leaves what others set on the others)
   */
  lay?: LayoutDelta
  /** whole-sheet snapshots (row/column insert/delete) */
  full?: { before: Snapshot; after: Snapshot }
  /** comments the change moved or took away (inserted / deleted rows and columns): their values before / after */
  cm?: { before: [string, DocComment | null][]; after: [string, DocComment | null][] }
  /** the change is one comment set by itself (`setComment`): in a room its Undo leaves what others did to it since */
  comment?: true
  /** formulas of the other sheets the change rewrote (they read rows / columns that moved): their text before / after */
  others?: { sheet: number; key: number; prev: string; next: string }[]
  /** parts rewritten with it (defined names, tables, drawings, charts following rows / columns that moved) */
  parts?: PartEdit[]
  /** the defined names and the tables as the formulas see them, before and after (they follow the rows / columns too) */
  book?: { before: BookState; after: BookState }
  /** what what follows the rows of the sheets is written by, from this change on (see `RefChange`) */
  ref?: RefChange
  /** the block a cut and paste moved (see `XlsxEditResult.relocated`) */
  moved?: Relocation
  /**
   * The links of cells the change took away, brought or replaced, as content (what an operation carries), and what
   * that changed here: in what follows the rows (`ref`) and in the relationships of the sheet.
   */
  links?: LinkChange[]
  relinked?: { ref: Extract<RefChange, { kind: 'sections' }>; parts: PartEdit[] }
  /** the tables a cut took with it: their parts, and the sheets (their parts) they were on and are on */
  tables?: TableMove[]
  /**
   * Of a cut: the columns of the tables it took, as they were called. A formula taken back or made again after somebody
   * renamed one names it as it is called then.
   */
  columns?: ColumnsThen[]
  /** of a move of tables taken back or made again: header cells written after the rest, on any sheet (`nameHeaders`) */
  headers?: { sheet: number; cells: CellChange[] }[]
  /** what relating a table to its new sheet changed: made again from `tables` where a change is taken back as content */
  hosted?: { ref: Extract<RefChange, { kind: 'sections' }>; parts: PartEdit[] }
  /** of a change that put links in or took them off by themselves: how many the sheet had before it (its Undo brings no more back, see `restored`) */
  entries?: number
  /** what follows the rows of the sheets changed besides what `ref` says: tables gone, or their columns renamed */
  sections?: Extract<RefChange, { kind: 'sections' }>
  /** the change wrote header cells of tables: the columns named by them, also those that keep their name */
  renamed?: HeaderRename[]
  /** a table took cells in, or got a calculated column formula (`growTable`) */
  grown?: Grown
  /**
   * What those renames rewrote besides the change's own cells (parts, formulas, rules, sections), made after all the
   * rest of the change. Only an exact Undo or Redo puts it back: an operation that takes the change back in a room
   * names the columns after their header cells as they are then (`restoreRecord`).
   */
  follow?: Change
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
  rules?: { sheet: number; range?: Range; byRule?: boolean; before: DataValidation[]; after: DataValidation[] }[]
  /** the format (style index) of cells before and after, by cell key; -1: no cell (the change made one to hold a format) */
  restyle?: { keys: Float64Array; before: Int32Array; after: Int32Array }
  /**
   * Whole columns formatted: the cells with their column's format go with it, and are not among those of `restyle` (made
   * where the sheet is read by pages, see `followColumns`); false: each cell is there. A copy that takes the change back
   * goes by this, not by how it holds the sheet itself.
   */
  byColumn?: boolean
  /** rows were hidden or shown by the sheet's filter: the formulas that leave filtered rows out are computed again */
  filtered?: boolean
  /** the change typed the formula that says how the workbook reads the dates such formulas leave open: the day first, or not (it was the other) */
  dayFirst?: boolean
  /** what the circles this change computed held before, given back when it is rolled back (not at Undo); kept only while it can be */
  circles?: CircleCell[]
}

export type { HeaderRename }

/** a cell of a change as content: kind, value, format (an index into `XRec.styles`), and for a shared string its text */
export type XEntry = [type: number, value: unknown, style: number, text?: string]

/**
 * A recorded change as content, for an operation to carry (see `XlsxEditor.portable`): what a `Change` says, with the
 * formats as what they are (`styles`: by the index the cells name them with, which is the sender's), the sheets by
 * their part, and the cells whose format changed in runs (`packRuns`: a column formatted is three numbers).
 */
export interface XRec {
  tables?: TableMove[]
  columns?: ColumnsThen[]
  sheet: string
  range: Range
  sheetwide?: boolean
  cells: { key: number; prev: XEntry | null; next: XEntry | null; prevF?: string; nextF?: string; prevD?: boolean; nextD?: boolean; prevA?: Range; nextA?: Range; x?: CellChange['x'] }[]
  links?: LinkChange[]
  entries?: number
  lay?: LayoutDelta
  rules?: { sheet: string; range?: Range; byRule?: boolean; before: DataValidation[]; after: DataValidation[] }[]
  /** what changed in parts besides the sheets, and after their rows (a range moved, a sort) */
  parts?: PartPatch[]
  tails?: SectionEdit[]
  renamed?: HeaderRename[]
  grown?: Grown
  moved?: Relocation
  others?: { sheet: string; key: number; prev: string; next: string }[]
  restyle?: { keys: number[]; before: number[]; after: number[] }
  sort?: { order: number[]; before: [number, string][]; after: [number, string][] }
  cm?: { before: [string, DocComment | null][]; after: [string, DocComment | null][] }
  comment?: true
  filtered?: boolean
  byColumn?: boolean
  dayFirst?: boolean
  styles: Record<number, XfSpec>
}

/**
 * What `growTable` made of a table, as content: the rows and the columns it took in (spans of the sheet's: what is
 * inserted among them later is none of them), the calculated column formulas it set, by the sheet's column (null: none),
 * and the names of the columns it got. `cf`: conditional formats grew with it; `refs`: ranges over its whole columns
 * outside of cells did (of names, charts, rules…, see `growRefs`).
 */
export interface Grown {
  table: string
  rows: [number, number][]
  cols: [number, number][]
  calc: [col: number, prev: string | null, next: string | null][]
  names: [col: number, name: string][]
  cf?: boolean
  refs?: boolean
}

type Restyle = NonNullable<Change['restyle']>

/**
 * As a format in `Change.restyle` (where -1 is no cell): a cell that was there, empty and with no format. It says so
 * where its row or its column has a format, now or once a step before this one is taken back (a row cleared of its
 * format, rows sorted): it stays, where an empty cell somebody left without a format goes.
 */
const PLAIN = -2

const colStyleOf = (d: SheetData, c: number) => d.colInfo.find((ci) => ci.min <= c && c <= ci.max)?.x?.style

/** the cells of both, one after the other */
function restyles(a: Restyle, b: Restyle): Restyle {
  const keys = new Float64Array(a.keys.length + b.keys.length)
  const [before, after] = [new Int32Array(keys.length), new Int32Array(keys.length)]
  keys.set(a.keys), keys.set(b.keys, a.keys.length)
  before.set(a.before), before.set(b.before, a.keys.length)
  after.set(a.after), after.set(b.after, a.keys.length)
  return { keys, before, after }
}

/** numbers as runs of equal steps: [first, step, count, …] */
export function packRuns(xs: ArrayLike<number>): number[] {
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
export function unpackRuns(p: unknown, max: number): number[] | undefined {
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

/** the rows under the first one of a list that are looked at to tell whether that is its header */
const HEADER_LOOK = 1000

/** rows shown past a pasted block whose hidden neighbours it still names (see `leavingOut`) */
const PASTE_SPARE = 1000

/** the functions that give a date: a cell without a format shows their result as one */
const DATE_FUNCTIONS = new Set(['TODAY', 'DATE', 'DATEVALUE', 'EDATE', 'EOMONTH', 'WORKDAY'])

/** the functions whose result is in the unit of what they read, each with the arguments that hold it (left out: all) */
const SAME_UNIT: Record<string, ((args: Ast[]) => Ast[]) | null> = dict({
  SUM: null, AVERAGE: null, MIN: null, MAX: null, MEDIAN: null,
  LARGE: (a: Ast[]) => a.slice(0, 1), SMALL: (a: Ast[]) => a.slice(0, 1),
  SUMIF: (a: Ast[]) => [a[2] ?? a[0]], AVERAGEIF: (a: Ast[]) => [a[2] ?? a[0]],
  SUMIFS: (a: Ast[]) => a.slice(0, 1), AVERAGEIFS: (a: Ast[]) => a.slice(0, 1), MINIFS: (a: Ast[]) => a.slice(0, 1), MAXIFS: (a: Ast[]) => a.slice(0, 1),
  // (2 and 3, and 102 and 103, count)
  SUBTOTAL: (a: Ast[]) => (a[0]?.type === 'num' && ![2, 3].includes(a[0].value % 100) ? a.slice(1) : []),
})

/** cells a format of whole columns / rows may make where they cross rows / columns that have a format of their own */
const MAX_CELLS_MADE = 200_000

/** cells an edit may touch at once (each is kept for Undo) */
const MAX_CELLS_AT_ONCE = 2_000_000
/** the cells of a text file's sheet that can be duplicated, alone in its workbook: a copy is written and read again, which takes some 500 bytes a cell for a moment */
const COPY_CELLS = 4_000_000
/** the cells whose formats one record may say changed (`XRec.restyle`, which is in runs: a few numbers may say many) */
export const MAX_RESTYLED = MAX_CELLS_AT_ONCE * 2

const HYPERLINK_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const RELATIONSHIPS = [HYPERLINK_REL.slice(0, -'/hyperlink'.length), 'http://purl.oclc.org/ooxml/officeDocument/relationships']
const BAD_LINK = 'This link cannot be used: a sheet takes web, mail and phone links, files by a relative path, and places in the workbook (#Sheet2!A1)'
/** the look a cell gets with its link */
const LINK_LOOK = { color: '#0563c1', u: true } as const

/** a link over more cells than a link is split into is changed whole, or not at all: `keys` that would part one are refused */
function partsNone(links: SheetLinks, keys: Set<number>) {
  for (const g of links.large()) {
    let n = 0
    for (const key of keys) {
      const [r, c] = [Math.floor(key / MAX_COL), key % MAX_COL]
      if (r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1) n++
    }
    if (n && n < (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1)) throw new Error(LINK_PART)
  }
}
/** whether giving the cells of `sets` their links brings the sheet over what a file for Excel may have (one that came with more gets no further ones) */
function full(links: SheetLinks, sets: Map<number, unknown>, most = MAX_SPLIT): boolean {
  const n = links.sizeWith(sets)
  return n > most && n > links.size
}

const sameLink = (a: LinkHeld | null, b: LinkHeld | null) => a?.to === b?.to && a?.at === b?.at && a?.tip === b?.tip && a?.show === b?.show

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
const FACE = ['name', 'family', 'charset', 'scheme']
const each = (names: string[]) => names.map((x) => [x])
/**
 * The parts of a format that go back each on its own (see `StyleEditor.partsBack`): children by their name, attributes
 * with `@`, those of one list together. Of the element `tag`, which the format has itself or names, by `id`, in the
 * list `section`; `flag` says that the format has one.
 */
const FORMAT_PARTS: { tag: string; flag: string; parts: string[][]; section?: string; id?: string }[] = [
  { tag: 'font', flag: 'applyFont', parts: [...each(FONT_ORDER.filter((x) => !FACE.includes(x))), FACE], section: 'fonts', id: 'fontId' },
  { tag: 'fill', flag: 'applyFill', parts: [['patternFill', 'gradientFill']], section: 'fills', id: 'fillId' },
  { tag: 'border', flag: 'applyBorder', parts: [...each(['left', 'start', 'right', 'end', 'top', 'bottom']), ['diagonal', '@diagonalUp', '@diagonalDown']], section: 'borders', id: 'borderId' },
  { tag: 'alignment', flag: 'applyAlignment', parts: each(['@horizontal', '@vertical', '@wrapText', '@textRotation', '@indent', '@relativeIndent', '@shrinkToFit', '@readingOrder', '@justifyLastLine']) },
  { tag: 'protection', flag: 'applyProtection', parts: each(['@locked', '@hidden']) },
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

/** the merged cell over (r, c), of merges that do not overlap: those of a row are looked up once, then searched */
type MergeAt = (r: number, c: number) => Merge | undefined

function mergeAt(merges: Merge[]): MergeAt {
  let index: MergeIndex | undefined
  const rows = new Map<number, Merge[]>()
  return (r, c) => {
    if (!merges.length) return undefined
    let row = rows.get(r)
    if (!row) rows.set(r, (row = (index ??= new MergeIndex(merges)).over(r, r).sort((a, b) => a.c0 - b.c0)))
    let lo = 0
    let hi = row.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (row[mid].c0 <= c) lo = mid + 1
      else hi = mid
    }
    return lo > 0 && row[lo - 1].c1 >= c ? row[lo - 1] : undefined
  }
}

/** a cell asked as if it were in no merged cell */
const NO_MERGE: MergeAt = () => undefined

/** the rows of one merged cell looked at when columns under it are deleted */
const MAX_MERGE_ROWS = 10_000

export function getEntry(d: SheetData, r: number, c: number): Entry | null {
  const row = d.rows[r]
  if (!row) return null
  for (let k = 0; k < row.length; k += 4) if (row[k] === c) return [row[k + 1] as number, row[k + 2], row[k + 3] as number]
  return null
}

/** the cells of row `r` in the columns of `R`, by their place there */
function entriesOf(d: SheetData, r: number, R: Range): (Entry | undefined)[] {
  const out: (Entry | undefined)[] = []
  const row = d.rows[r]
  if (row)
    for (let k = 0; k < row.length; k += 4) {
      const c = row[k] as number
      if (c >= R.c0 && c <= R.c1) out[c - R.c0] = [row[k + 1] as number, row[k + 2], row[k + 3] as number]
    }
  return out
}

/** grows `R` on every side while the row / column next to it (corners included) holds something; not past its first or last row where `stay` says so */
function growBlock(d: SheetData, R: Range, stay: { top?: boolean; bottom?: boolean } = {}) {
  const last = Math.max(d.maxRow, d.rows.length - 1)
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
    while (!stay.top && R.r0 > 0 && filled(R.r0 - 1, R.c0 - 1, R.c1 + 1)) [R.r0, grew] = [R.r0 - 1, true]
    while (!stay.bottom && R.r1 < last && filled(R.r1 + 1, R.c0 - 1, R.c1 + 1)) [R.r1, grew] = [R.r1 + 1, true]
    while (R.c0 > 0 && colFilled(R.c0 - 1, R.r0 - 1, R.r1 + 1)) [R.c0, grew] = [R.c0 - 1, true]
    while (R.c1 < d.maxCol && colFilled(R.c1 + 1, R.r0 - 1, R.r1 + 1)) [R.c1, grew] = [R.c1 + 1, true]
  }
}

function setEntry(d: SheetData, r: number, c: number, e: Entry | null) {
  // the file does not have this row's edit: its page stays in memory (and must be there: a fresh row would lose the rest)
  if (d.pages && !d.pages.has(r)) throw new Error('Row not in memory')
  d.pages?.pin(r)
  const row = rowOf(d, r, !!e)
  if (!row) return
  wrote(d, c)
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

/** what the cell typed into is formatted as, for reading what is typed */
interface InputContext {
  /** its number format ('' or "General": none) */
  fmt: string
  date1904: boolean
  /** the BCP 47 tag numbers and dates are typed in (undefined: a decimal point, the day before the month) */
  locale?: string
  /** the year of a date typed without one; 0: not typed now (see `SetOptions.year`) */
  year: number
  /** what a formula typed here is read with */
  book?: Book
  /** the format is one of a column of dates of a text file, or a time typed there gave it: what is typed and is no such date is not shown as one */
  column?: boolean
}

/** `SetOptions` of a shared edit: `given`, its inputs say what they were read as where they were typed */
export type EnterOptions = SetOptions & { given?: boolean }

/** a value of a list as its comparison has it: case told apart for values typed in the rule, not for those of cells */
const fold = (l: ListRead, s: string) => (l.typed ? s : s.toLowerCase())

/** what `refused` looks up in a list, prepared once for all the cells that take it */
interface ListIndex {
  /** the texts of every value, and of those that are no number */
  all: Set<string>
  plain: Set<string>
  nums: Set<number>
  upper: Set<string>
  /** what the dropdown shows where the signs of the locale make that another text (`ListItem.label`) */
  labels: Set<string>
}

const listIndexes = new WeakMap<ListRead, ListIndex>()

function listIndex(l: ListRead, signs?: ShownSigns): ListIndex {
  let x = listIndexes.get(l)
  if (x) return x
  x = { all: new Set(), plain: new Set(), nums: new Set(), upper: new Set(), labels: new Set() }
  const num = (s: string) => (s.trim() !== '' && Number.isFinite(Number(s)) ? Number(s) : undefined)
  for (const it of l.items) {
    const n = it.num ?? num(it.input)
    for (const s of [fold(l, it.text), fold(l, it.input)]) {
      x.all.add(s)
      if (it.num === undefined && (l.typed || num(it.input) === undefined)) x.plain.add(s)
    }
    if (it.label !== undefined) x.labels.add(fold(l, spaced(it.label, signs).trim()))
    if (n !== undefined) x.nums.add(n)
    x.upper.add(it.input.toUpperCase())
  }
  listIndexes.set(l, x)
  return x
}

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
 * A formula with the parentheses it leaves open closed ("=SUM(A1:A3" → "=SUM(A1:A3)", as Excel does), and what was
 * meant written as Excel reads it (`plainSigns`). Undefined when it does not parse: one that ends where something must
 * follow ("=1+", "=A1&", "=\"open text") is not a formula yet, and one with a mistake before its end ("=A1+*2", "=)")
 * is one the file cannot hold, as Excel repairs such a file (`parseInput`).
 */
function closedFormula(f: string, book?: Book): string | undefined {
  let text = plainSigns(f, book)
  for (let closed = 0; closed <= 64; closed++) {
    try {
      parseFormula(text, undefined, book?.callable)
      return capitalFunctions(renameCellNames(text), book)
    } catch (e) {
      if (!(e instanceof FormulaSyntaxError)) return text
      // an open text, a mistake or a token where none may be: as typed it is no formula that reads
      if (e.message === 'unterminated string' || e.pos !== -1) return undefined
      // (-1: the formula ended where more was expected: an argument list or a group left open, or an operator with nothing after it)
      text += ')'
    }
  }
  return undefined
}

/** a formula as it is entered. Undefined when it is none that Excel reads (`excelFault`): it is kept as the text typed. */
function typedFormula(f: string, book?: Book): string | undefined {
  const text = closedFormula(f, book)
  return text === undefined || excelFault(text, book) ? undefined : text
}

/** why a typed input is no formula Excel takes, where there is something to say of it (`input` as typed) */
function faultOf(input: string, book: Book): string | undefined {
  if (!/^[=+\-@]/.test(input.startsWith('=') ? input : input.trim()) || SIGNED_TIME.test(input.trim())) return undefined
  const t = input.startsWith('=') ? input.slice(1) : input.trim().replace(/^@/, '')
  // (only what would be taken for a formula: "- item" and "-5" are not asked about)
  if (!input.startsWith('=') && !readsOrCalls(t)) return undefined
  const f = closedFormula(t, book)
  const fault = f === undefined ? undefined : excelFault(f, book)
  if (!fault || fault.kind === 'grammar') return undefined
  return fault.name === undefined ? FAULT_MESSAGE[fault.kind] : `${fault.name}: ${FAULT_MESSAGE[fault.kind]}`
}

/** what a formula holds of a limit it breaks: the deepest run of functions inside one another, and the first limit broken */
function excelLimits(a: Ast): { nest: number; over?: string } {
  const all = (items: Ast[]) => {
    let nest = 0
    let over: string | undefined
    for (const x of items) {
      const r = excelLimits(x)
      nest = Math.max(nest, r.nest)
      over ??= r.over
    }
    return { nest, over }
  }
  switch (a.type) {
    case 'str':
      return { nest: 0, over: a.value.length > EXCEL_TEXT ? LIMIT_MESSAGE.text : undefined }
    case 'array':
      return { nest: 0, over: a.rows.some((row) => row.some((v) => typeof v === 'string' && v.length > EXCEL_TEXT)) ? LIMIT_MESSAGE.text : undefined }
    case 'unary':
    case 'percent':
      return excelLimits(a.arg)
    case 'binary':
      return all([a.left, a.right])
    case 'range':
      return all([a.left, a.right])
    case 'union':
      return all(a.items)
    case 'invoke':
      return all([a.fn, ...a.args])
    case 'call': {
      const sub = all(a.args)
      // (the operators a file writes as functions, the intersection of two ranges among them, are no level of nesting)
      if (a.name === INTERSECT || a.name === 'SINGLE' || a.name === 'ANCHORARRAY') return sub
      return { nest: sub.nest + 1, over: sub.over ?? (a.args.length > EXCEL_ARGS ? LIMIT_MESSAGE.args : undefined) }
    }
    default:
      return { nest: 0 }
  }
}

/** how many functions are inside one another in a formula too deep to be read, from its words alone */
function functionsDeep(f: string): number {
  const open: boolean[] = []
  let deep = 0
  let most = 0
  let called = false
  for (const t of tokenize(f)) {
    if (t.t === 'punc' && t.v === '(') {
      open.push(called)
      if (called) most = Math.max(most, ++deep)
    } else if (t.t === 'punc' && t.v === ')' && open.pop()) deep--
    called = t.t === 'func'
  }
  return most
}

/** a typed input that can be over a limit: 65 functions inside one another take twice as many characters, the other limits more */
const maybeOver = (input: string) => input.length > 2 * EXCEL_NEST && /^\s*[=+\-@]/.test(input)

/** the limit of Excel a typed formula is over, named (undefined: within all of them). `input` as typed, `f` as `parseInput` reads it */
function overExcelLimit(input: string, f: string | undefined): string | undefined {
  if (f === undefined && !input.startsWith('=')) return undefined
  // (before the parse: a text the parser gives up on is still over the limit)
  if ((input.startsWith('=') ? input.length : input.trim().length) > EXCEL_CHARS) return LIMIT_MESSAGE.chars
  const text = f ?? input.slice(1)
  try {
    const r = excelLimits(parseFormula(text, undefined, () => f !== undefined))
    return r.over ?? (r.nest > EXCEL_NEST ? LIMIT_MESSAGE.nest : undefined)
  } catch (e) {
    // (what does not read is no formula yet, but a text; or it is nested deeper than is read, or than is closed for who typed it)
    const deep = e instanceof FormulaSyntaxError && (e.message === TOO_DEEP || e.pos === -1)
    return deep && functionsDeep(text) > EXCEL_NEST ? LIMIT_MESSAGE.nest : undefined
  }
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

/** what was taken for a formula before sums were: an "=", or a "+", "-" or "@" before what reads a cell or calls a function */
function isFormulaTyped(input: string): boolean {
  if (input.startsWith('=')) return true
  const t = input.trim()
  return t.length > 1 && (t[0] === '+' || t[0] === '-' || t[0] === '@') && !SIGNED_TIME.test(t) && readsOrCalls(t[0] === '@' ? t.slice(1) : t)
}

/** whether `text` is a sum or a product of numbers as written ("+1+1", "-5+3"), which Excel enters as a formula */
function sumsNumbers(text: string, decimal: string): boolean {
  // (formulas have a decimal point in every locale: where a comma is typed, "1.000" means a thousand to its writer)
  if (decimal !== '.' && text.includes('.')) return false
  let ast: Ast
  try {
    ast = parseFormula(text)
  } catch {
    return false
  }
  let sums = false
  const numbers = (n: Ast): boolean => {
    if (n.type === 'num') return true
    if (n.type === 'unary' || n.type === 'percent') return numbers(n.arg)
    if (n.type !== 'binary' || !'+-*/^'.includes(n.op)) return false
    sums ||= n.op === '+' || n.op === '-'
    return numbers(n.left) && numbers(n.right)
  }
  return numbers(ast) && sums
}

/**
 * A phone number, which Excel would take for a sum: "+", a first group of 1 to 3 digits, then digits in groups set
 * apart by one hyphen or one space, a group maybe in parentheses, 8 to 15 digits in all.
 */
function isPhone(t: string): boolean {
  if (!/^\+(?:\d{1,3}|\(\d{1,3}\))(?:[- ](?:\d+|\(\d+\)))*$/.test(t)) return false
  const digits = t.replace(/\D/g, '').length
  return digits >= 8 && digits <= 15
}

/** an amount typed without a locale that could be read in two ways: it is kept as the text typed (a file's field is read as it always was) */
const unsure = (n: TypedNumber, ctx: InputContext) => ctx.year !== 0 && !inputLocale(ctx.locale) && unclearAmount(n)

/**
 * Whether "1/2" typed in a cell of format `fmt` is a half: the format writes numbers, as a fraction or not. Without one, and
 * in one of dates, it is a day; so are 01/02 and 12/2026 to whoever types them, and those stay text.
 */
const bareFraction = (num: string, den: string, fmt: string) =>
  /[0#?]/.test(fmt.replace(/"[^"]*"|[\\_*].|\[[^\]]*\]/g, '')) && !isDateFormat(fmt) && !/^0\d/.test(num) && !/^0/.test(den) && !(Number(num) <= 12 && /^(?:19|20)\d\d$/.test(den))

/** "(100)", "1 1/2", "1/2" and "5 %": the forms of a number that are read in a cell and not in the fields (`readTyped`) */
function cellNumber(t: string, ctx: InputContext): { value: number; fmt?: string } | undefined {
  const fraction = /^(-?)(?:(\d{1,15})\s+)?(\d{1,5})\/(\d{1,5})$/.exec(t)
  if (fraction && (fraction[2] !== undefined || bareFraction(fraction[3], fraction[4], ctx.fmt))) {
    const [num, den] = [Number(fraction[3]), Number(fraction[4])]
    if (!den || den > 32767 || num > 32767) return undefined
    const places = '?'.repeat(Math.min(fraction[4].length, 3))
    const value = Number(fraction[2] ?? 0) + num / den
    return { value: fraction[1] ? -value : value, fmt: `# ${places}/${places}` }
  }
  const negative = /^\(([^\s()+-](?:[^()]*[^\s()])?)\)$/.exec(t)
  const inner = negative ? negative[1] : t
  const n = readTyped(inner, ctx.locale) ?? (/\d %$/.test(inner) ? readTyped(inner.slice(0, -2) + '%', ctx.locale) : null)
  // (without parentheses only "5 %" is left to read here; inside them a sign would be a second one)
  if (!n || unsure(n, ctx) || (!negative && n.kind !== 'percent') || (negative && (/^[-+]/.test(n.canon) || /^[$€£¥₫₩₹₽₱฿]?\s*[-+]/.test(inner))) || n.canon.replace(/\D/g, '').length > 15) return undefined
  const sign = negative ? -1 : 1
  if (n.kind === 'percent') return { value: (sign * n.value) / 100, fmt: n.decimals ? `0.${'0'.repeat(Math.min(n.decimals, 10))}%` : '0%' }
  if (n.kind === 'amount') return { value: sign * n.value, fmt: amountFormat(n) }
  return { value: Math.abs(n.value) >= 1 && isPercentFormat(ctx.fmt) ? -n.value / 100 : -n.value }
}

/** the format that shows `v` as `text` does, by the signs in it: a percentage, thousands set apart. Undefined: General */
function shownAs(text: string, v: number): string | undefined {
  const t = text.trim()
  const places = (s: string) => (/[.,](\d{1,10})\D*$/.exec(s)?.[1].length ?? 0)
  if (t.endsWith('%')) {
    const n = places(t)
    return n ? `0.${'0'.repeat(n)}%` : '0%'
  }
  const grouped = /^\D{0,4}\d{1,3}(?:([.,\s])\d{3})(?:\1\d{3})*(?:(?!\1)[.,](\d{1,10}))?\D{0,4}$/.exec(t)
  return grouped && Math.abs(v) >= 1000 ? '#,##0' + (grouped[2] ? '.' + '0'.repeat(grouped[2].length) : '') : undefined
}

/** whether `text` writes the number `v`, in any signs: rounded as it shows, a percentage, an amount, a fraction */
function writes(text: string, v: number): boolean {
  const n = Math.abs(v) * (text.includes('%') ? 100 : 1)
  const parts = /^\D{0,5}?(?:(\d+) )?(\d+)\/(\d+)\D{0,5}$/.exec(text.trim())
  if (parts) return Math.abs(n - Number(parts[1] ?? 0) - Number(parts[2]) / Number(parts[3])) <= 0.01
  const m = /^\D{0,5}?(\d(?:[\d.,\s'’]*\d)?)([eE][-+]?\d+)?\D{0,5}$/.exec(text.trim())
  if (!m) return false
  const [, digits, exponent = ''] = m
  return ['.', ','].some((mark) => {
    const at = digits.lastIndexOf(mark)
    const decimals = at < 0 ? '' : digits.slice(at + 1)
    if (/\D/.test(decimals)) return false
    const x = Number(`${(at < 0 ? digits : digits.slice(0, at)).replace(/\D/g, '')}.${decimals}${exponent}`)
    return Math.abs(n - x) <= 0.5000001 * 10 ** (Number(exponent.slice(1)) - decimals.length)
  })
}

/** a duration of a day or more (`want`: the format it is typed as) in a cell of format `fmt`, which would show it as a time of day or a date */
const hidesHours = (want: string, fmt: string) => want === DURATION && isDateFormat(fmt) && !countsOn(fmt)

/** the format of a date or a time typed (as `typed`) into a column of dates of the format `fmt`, where that one does not show it */
const besideColumn = (typed: string, fmt: string): string | undefined =>
  !/[yd]/.test(typed) || !/[yd]/.test(fmt) ? typed : /h/.test(typed) ? withTime(fmt, typed.includes('s')) : undefined

/**
 * The cell for what was typed. `want`: the number format to give a cell that has none, so that what was typed as a
 * date or a percentage shows as one (as Excel does). `quote`: it was typed after an apostrophe (`quotePrefix`).
 */
function parseInput(input: string, style: number, ctx: InputContext): { e: Entry | null; f?: string; want?: string; quote?: boolean } {
  if (input === '') return { e: style ? [T_EMPTY, '', style] : null }
  // a cell formatted as Text holds what is typed as it is typed: a phone number keeps its zeros, a formula is its text
  if (ctx.fmt === '@') return { e: [T_STR, input, style] }
  // an apostrophe marks what follows as text, and is no part of it
  if (input.startsWith("'") && ctx.year !== 0) return { e: [T_STR, input.slice(1), style], quote: true }
  if (input.startsWith('=') && input.length > 1) {
    const f = typedFormula(input.slice(1), ctx.book)
    // not a formula yet ("=1+"): the text typed, which a file can hold (a formula that does not read cannot: Excel repairs the file)
    return f === undefined ? { e: [T_STR, input, style] } : { e: [T_STR, '=' + f, style], f }
  }
  const t = input.trim()
  const general = !ctx.fmt || /^general$/i.test(ctx.fmt) || ctx.column
  const plain = ctx.column ? 'General' : undefined
  // "+A1+B1", "-A1", "@SUM(A1:A3)": a formula as a numeric keypad (or Lotus) starts one. Only what reads a cell or
  // calls a function: "-5" is a number, "- item" and "+84 912 345 678" are text.
  // ("-5:00" is an offset from a time, not the rows 5 to 0)
  if (t.length > 1 && (t[0] === '+' || t[0] === '-' || t[0] === '@') && !SIGNED_TIME.test(t)) {
    const typed = t[0] === '@' ? t.slice(1) : t
    const f = asExcel(typed, ctx.book)
    // (+1-800-555-1234, +84-91-234-5678: a phone number, which Excel would take for a sum)
    if ((readsOrCalls(typed) || (t[0] !== '@' && ctx.year !== 0 && !isPhone(t) && !readTyped(t, ctx.locale) && sumsNumbers(typed, numberSyntax(ctx.locale).decimal))) && !excelFault(f, ctx.book)) return { e: [T_STR, '=' + f, style], f }
  }
  if (ERROR_INPUT.test(t)) return { e: [T_ERR, t.toUpperCase(), style] }
  // a number in the separators of the locale it is typed in (a number too large to be one, 1e999, stays the text
  // typed: the file has no way to say Infinity)
  const n = readTyped(t, ctx.locale)
  // more digits than a number holds (a card number, an id): kept as typed, where a number would end in zeros
  if (n?.kind === 'plain' && /^[-+]?\d{16,}$/.test(n.canon)) return { e: [T_STR, input, style] }
  // in a cell that shows percentages, 50 is 50% (as Excel reads it); a number under 1 is the fraction itself
  if (n?.kind === 'plain') return { e: [T_NUM, Math.abs(n.value) >= 1 && isPercentFormat(ctx.fmt) ? n.value / 100 : n.value, style], want: plain }
  if (n?.kind === 'percent') return { e: [T_NUM, n.value / 100, style], want: general ? (n.decimals ? `0.${'0'.repeat(Math.min(n.decimals, 10))}%` : '0%') : undefined }
  if (n && unsure(n, ctx)) return { e: [T_STR, input, style] }
  if (/^(true|false)$/i.test(t)) return { e: [T_BOOL, /^true$/i.test(t) ? 1 : 0, style] }
  if (n) return { e: [T_NUM, n.value, style], want: general ? (amountFormat(n) ?? plain) : undefined }
  if (ctx.year !== 0) {
    const other = cellNumber(t, ctx)
    if (other) return { e: [T_NUM, other.value, style], want: general ? (other.fmt ?? plain) : undefined }
  }
  // A date typed is a date whatever number format the cell has, and the cell then shows it as one (Excel stores the
  // date there too). A file's field is one only where the cell already takes it. Two numbers alone are no day in such
  // a cell ("1/2" there is a half: `cellNumber`; "1/2026" may be one too): it is written with all three, or its month's name.
  const dated = isDateFormat(ctx.fmt)
  if (general || dated || ctx.year !== 0) {
    const date = readDateTime(t, ctx)
    if (date && (general || dated || !/^(?:d-mmm|mmm-yy)$/.test(date.fmt) || /\p{L}/u.test(t))) return { e: [T_NUM, date.serial, style], want: ctx.column ? besideColumn(date.fmt, ctx.fmt) : dated && !hidesHours(date.fmt, ctx.fmt) ? undefined : date.fmt }
  }
  return { e: [T_STR, input, style] }
}

type Parsed = ReturnType<typeof parseInput>

/** the number an input brings with it (`CellInput.value`), which is not read from its text; a Text cell holds the text */
function written(x: CellInput, style: number, fmt: string): Parsed | undefined {
  return typeof x.value === 'number' && Number.isFinite(x.value) && fmt !== '@' ? { e: [T_NUM, x.value, style], want: x.fmt || undefined } : undefined
}

/** whether whoever types formula `f` reads dates with the day first; undefined: it has none that leave it open, or was not typed (`SetOptions.year`) */
function orderTyped(f: string | undefined, opts: SetOptions, from1904: boolean): boolean | undefined {
  return f !== undefined && opts.year !== 0 && dateOrderOpen(f, from1904) ? dateSyntax(opts.locale).dayFirst : undefined
}

/** an input as a shared edit says it: the input and what it was read as */
function reading(input: string, p: Parsed, dayFirst?: boolean): { input: string; read: CellReading } {
  if (p.f !== undefined) return { input: `=${p.f}`, read: dayFirst === undefined ? ['f'] : ['f', dayFirst ? 'day' : 'month'] }
  if (p.quote) return { input: String(p.e![1]), read: ["'"] }
  switch (p.e?.[0]) {
    case T_NUM:
      return { input, read: ['n', p.e[1] as number, p.want ?? ''] }
    case T_BOOL:
      return { input, read: ['b', !!p.e[1]] }
    case T_ERR:
      return { input, read: ['e', String(p.e[1])] }
    default:
      return { input, read: ['s'] }
  }
}

/**
 * The cell for an input that says what it was read as: nothing of the text is read with this machine's data. What it
 * says comes from another machine and is checked: a reading that is none leaves the input as text.
 */
function readInput(input: string, read: unknown, style: number, fmt: string, book: Book): Parsed {
  if (input === '') return { e: style ? [T_EMPTY, '', style] : null }
  const text: Parsed = { e: [T_STR, input, style] }
  // (formatted as Text meanwhile: it holds text)
  if (fmt === '@' || !Array.isArray(read)) return text
  const [kind, v, want] = read as [unknown, unknown, unknown]
  switch (kind) {
    case 'n':
      if (typeof v !== 'number' || !Number.isFinite(v) || typeof want !== 'string' || want.length > 255) return text
      // (a format given to the cell meanwhile stays; but a date stays a date in a cell with a number format, and a duration one)
      return { e: [T_NUM, v, style], want: want && (!fmt || /^general$/i.test(fmt) || (isDateFormat(want) && !isDateFormat(fmt)) || hidesHours(want, fmt)) ? want : undefined }
    case 'b':
      return typeof v === 'boolean' ? { e: [T_BOOL, v ? 1 : 0, style] } : text
    case 'e':
      return typeof v === 'string' && ERROR_INPUT.test(v) ? { e: [T_ERR, v.toUpperCase(), style] } : text
    case "'":
      return { ...text, quote: true }
    case 'f': {
      const f = input.startsWith('=') && input.length > 1 ? typedFormula(input.slice(1), book) : undefined
      return f === undefined ? text : { e: [T_STR, `=${f}`, style], f }
    }
    default:
      return text
  }
}

// ---------------------------------------------------------------- styles

export type { XfSpec }

/** a format patch that may carry its format as content (`style`) besides a style index (`xf`, what an older version sends) */
export type FmtPatchX = FmtPatch & { style?: XfSpec; skip?: SkipRows }

/** see `StyleEditor.numFmts` */
interface NumFmts {
  byCode: Map<string, number>
  byId: Map<number, string | undefined>
  /** the highest number, 163 (the last one before a workbook's own) when there is none */
  max: number
  read: number
}

/** the sides and diagonals of one cell to set (null: none) */
type CellEdges = Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'diagonalDown' | 'diagonalUp', BorderLine | null>>

/** what one format says: `CellFormat` with the cell's own lines in place of a range's */
type OneFormat = Required<Omit<CellFormat, 'lines' | 'sheetProtected'>> & Required<CellEdges>

/** what the cell at (r, c) gets of the lines of range `R`: its edges where it is on them, those inside elsewhere */
function edgesAt(lines: NonNullable<FmtPatch['lines']>, R: Range, r: number, c: number): CellEdges {
  const out: CellEdges = {
    top: r === R.r0 ? lines.top : lines.insideH,
    bottom: r === R.r1 ? lines.bottom : lines.insideH,
    left: c === R.c0 ? lines.left : lines.insideV,
    right: c === R.c1 ? lines.right : lines.insideV,
    diagonalDown: lines.diagonalDown,
    diagonalUp: lines.diagonalUp,
  }
  for (const k of Object.keys(out) as (keyof CellEdges)[]) if (out[k] === undefined) delete out[k]
  return out
}

/** the side of the cell beside a range that lies on the same edge as that side of the range, and where that cell is */
const BESIDE: Record<EdgeSide, { side: EdgeSide; dr: number; dc: number }> = {
  top: { side: 'bottom', dr: -1, dc: 0 },
  bottom: { side: 'top', dr: 1, dc: 0 },
  left: { side: 'right', dr: 0, dc: -1 },
  right: { side: 'left', dr: 0, dc: 1 },
}

const OPPOSITE: Record<EdgeSide, EdgeSide> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' }

/** the `xfComplement` of a format (`checkbox.ts`), with the `ext` around it */
function complementOf(xf: RNode): { ext: RNode; named: RNode } | undefined {
  const list = kidOf(xf, 'extLst')
  const ext = list && kidsOf(list).find((k) => getAttr(k, 'uri') === XF_COMPLEMENT_URI)
  const named = ext && kidOf(ext, 'xfComplement')
  return named ? { ext: ext!, named } : undefined
}

/** the format without its complement: no checkbox */
function dropComplement(xf: RNode): void {
  const box = complementOf(xf)
  if (!box) return
  const list = kidOf(xf, 'extLst')!
  list.c = list.c.filter((c) => c !== box.ext)
  if (!kidsOf(list).length) xf.c = xf.c.filter((c) => c !== list)
  // (written as a format that never had one is, so that it is found as the same)
  if (!xf.c.length) xf.self = true
}

/** `now` with those of `parts` (see `FORMAT_PARTS`) that `left` and `to` have different, and `now` as `left`, as `to` has them; `now` itself when there are none */
function partsAs(now: RNode, left: RNode, to: RNode, parts: string[][]): RNode {
  const at = (n: RNode, p: string) => (p[0] === '@' ? getAttr(n, p.slice(1)) : kidOf(n, p))
  const says = (n: RNode, part: string[]) => JSON.stringify(part.map((p) => at(n, p)).map((x) => (typeof x === 'object' ? serialize(x) : x ?? null)))
  let out = now
  for (const part of parts) {
    const was = says(left, part)
    if (was === says(to, part) || was !== says(now, part)) continue
    if (out === now) out = clone(now)
    for (const p of part) {
      if (p[0] === '@') setAttr(out, p.slice(1), getAttr(to, p.slice(1)))
      else setOrdered(out, kidOf(clone(to), p), p, parts.flat())
    }
  }
  return out
}

/**
 * The empty cells that say they have no format, in the columns and the rows that `lay` gives another one, where `bare`
 * says that none shows once it has. They are no cells (see `format`): a copy that reads the saved file has none there.
 */
function idleCells(d: SheetData, lay: LayoutDelta, bare: (r: number, c: number) => boolean): number[] {
  const out: number[] = []
  const find = (r: number, c0: number, c1: number) => {
    const row = d.rows[r]
    for (let k = row ? colAt(row, c0) : 0; row && k < row.length && (row[k] as number) <= c1; k += 4) {
      const key = r * MAX_COL + (row[k] as number)
      if (row[k + 1] === T_EMPTY && !row[k + 3] && !d.formulas.has(key) && d.xtra.get(key)?.c === undefined && bare(r, row[k] as number)) out.push(key)
    }
  }
  const cols = (lay.cols ?? []).filter((x) => x.before?.x?.style !== x.after?.x?.style)
  const [c0, c1] = [Math.min(...cols.map((x) => x.min)), Math.max(...cols.map((x) => x.max))]
  if (cols.length) for (let r = 0; r < d.rows.length; r++) find(r, c0, c1)
  for (const x of lay.rows ?? []) if (x.before?.x?.s !== x.after?.x?.s || x.before?.x?.customFormat !== x.after?.x?.customFormat) find(x.r, 0, MAX_COL)
  return [...new Set(out)]
}

/** whether cells, rows or columns can have other formats before the change than after it */
const reformats = (ch: Change) => !!(ch.restyle || ch.lay || ch.full || ch.follow) || ch.cells.some((c) => (c.prev?.[2] ?? 0) !== (c.next?.[2] ?? 0))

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
  /** per list of children: its elements by the name asked for ('': all), and how many of the children were read (see `entries`) */
  private lists = new WeakMap<RChild[], Map<string, { kids: RNode[]; read: number }>>()
  /** per list of `<numFmt>`: what its first `read` say (see `numFmts`) */
  private codes = new WeakMap<RNode[], NumFmts>()
  changed = false
  /** told when a cell is about to get a number format by its code */
  onNumFmt?: () => void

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

  /**
   * `kidsOf` of a section, kept: a table can have tens of thousands of entries, and each of them is asked for by its
   * index. Nothing has to say that the table changed: an entry is only added after the others (`append`), and is read
   * when the list is next asked for; one taken out gives the section another list of children (`truncate`). To be read
   * only, and not held on to while entries are added.
   */
  private entries(sec: RNode | undefined, tag = ''): RNode[] {
    if (!sec) return []
    let by = this.lists.get(sec.c)
    if (!by) this.lists.set(sec.c, (by = new Map()))
    let l = by.get(tag)
    if (!l) by.set(tag, (l = { kids: [], read: 0 }))
    for (; l.read < sec.c.length; l.read++) {
      const k = sec.c[l.read]
      if (isNode(k) && (!tag || local(k.q) === tag)) l.kids.push(k)
    }
    return l.kids
  }

  /** the number formats of the table by their code and by their number: of two entries alike the first */
  private numFmts(): NumFmts {
    const list = this.entries(kidOf(this.root, 'numFmts'), 'numFmt')
    let n = this.codes.get(list)
    if (!n) this.codes.set(list, (n = { byCode: new Map(), byId: new Map(), max: 163, read: 0 }))
    for (; n.read < list.length; n.read++) {
      const id = Number(getAttr(list[n.read], 'numFmtId'))
      const code = getAttr(list[n.read], 'formatCode')
      if (code !== undefined && !n.byCode.has(code)) n.byCode.set(code, id)
      if (!n.byId.has(id)) n.byId.set(id, code)
      n.max = Math.max(n.max, id)
    }
    return n
  }

  /** how many number formats the table lists, used or not */
  get listedFormats(): number {
    return this.entries(kidOf(this.root, 'numFmts'), 'numFmt').length
  }

  /** how many number formats a file has whose cells have the formats `xfs`: those, and the ones with a number of Excel's own, which stay */
  fileFormats(xfs: Iterable<number>): number {
    const { byId } = this.numFmts()
    const list = this.entries(kidOf(this.root, 'cellXfs'), 'xf')
    const ids = new Set<number>()
    for (const id of byId.keys()) if (id < FIRST_OWN_FORMAT) ids.add(id)
    for (const i of xfs) {
      const id = Number((list[i] && getAttr(list[i], 'numFmtId')) ?? 0) || 0
      if (byId.has(id)) ids.add(id)
    }
    return ids.size
  }

  private append(sectionName: string, node: RNode): number {
    const sec = this.section(sectionName)
    sec.c.push(node)
    sec.self = false
    const n = this.entries(sec).length
    setAttr(sec, 'count', String(n))
    this.changed = true
    return n - 1
  }

  private lookup(sectionName: string): Map<string, number> {
    let m = this.found.get(sectionName)
    if (!m) {
      const idx = new Map<string, number>()
      this.entries(kidOf(this.root, sectionName)).forEach((k, i) => {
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
    const { byCode, max } = this.numFmts()
    const filed = byCode.get(code)
    if (own && filed !== undefined) return filed
    // (every code a person types or pastes comes through here)
    code = quotedFormat(code)
    const had = byCode.get(code)
    // By its number, a format that is the same in every Excel only. The currency and accounting ones (5–8, 41–44)
    // are of the reader's own currency, and 23–36, 50–58 of an East Asian Excel alone: written by number, "$" would
    // show as "€" elsewhere, a Chinese date as m/d/yyyy.
    for (const [key, c] of Object.entries(BUILTIN_FORMATS)) {
      const id = Number(key)
      if (c === code && (id <= 4 || (id >= 9 && id <= 22) || (id >= 37 && id <= 40) || (id >= 45 && id <= 49))) return id
    }
    if (had !== undefined) return had
    this.append('numFmts', el(this.P + 'numFmt', { numFmtId: String(max + 1), formatCode: code }))
    return max + 1
  }

  /** the format `xfIndex` as content (see `XfSpec`) */
  spec(xfIndex: number): XfSpec {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const x = clone(xfs[xfIndex] ?? xfs[0] ?? el(this.P + 'xf', { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0' }))
    const of = (section: string, attr: string): string | undefined => {
      const k = this.entries(kidOf(this.root, section))[Number(getAttr(x, attr) ?? 0) || 0]
      return k ? serialize([k]) : undefined
    }
    const out: XfSpec = { xf: '', font: of('fonts', 'fontId'), fill: of('fills', 'fillId'), border: of('borders', 'borderId') }
    const id = Number(getAttr(x, 'numFmtId') ?? 0) || 0
    if (id >= 164) {
      const code = this.numFmts().byId.get(id)
      if (code !== undefined) out.numFmt = code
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
    if (spec.numFmt !== undefined) this.onNumFmt?.()
    const x = parseRaw(spec.xf)[0] as RNode
    // (where the entry it was taken from had no such index, which says the first, none is added when it is the first
    // here too: the same entry is the same text)
    const put = (section: string, attr: string, text: string | undefined) => {
      const i = text === undefined ? 0 : this.intern(section, parseRaw(text)[0] as RNode)
      if (i || getAttr(x, attr) !== undefined) setAttr(x, attr, String(i))
    }
    put('fonts', 'fontId', spec.font)
    put('fills', 'fillId', spec.fill)
    put('borders', 'borderId', spec.border)
    if (spec.numFmt !== undefined) setAttr(x, 'numFmtId', String(this.numFmtId(spec.numFmt, true)))
    return this.intern('cellXfs', x)
  }

  /** the format `xfIndex` with or without the mark of text typed after an apostrophe */
  quoted(xfIndex: number, on: boolean): number {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const xf = clone(xfs[xfIndex] ?? xfs[0] ?? el(this.P + 'xf', { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0' }))
    if (on) setAttr(xf, 'quotePrefix', '1')
    else setAttr(xf, 'quotePrefix', undefined)
    return this.intern('cellXfs', xf)
  }

  /** what protection does to a cell of format `xfIndex` */
  private protectionOf(xfIndex: number): { locked: boolean; hidden: boolean } {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const xf = xfs[xfIndex] ?? xfs[0]
    const p = xf && kidOf(xf, 'protection')
    return { locked: !['0', 'false'].includes((p && getAttr(p, 'locked')) || ''), hidden: ['1', 'true'].includes((p && getAttr(p, 'hidden')) || '') }
  }

  /** the format `xfIndex` with what protection does to a cell of format `from` */
  protectedAs(xfIndex: number, from: number): number {
    const to = this.protectionOf(from)
    const has = this.protectionOf(xfIndex)
    return to.locked === has.locked && to.hidden === has.hidden ? xfIndex : this.derive(xfIndex, to)
  }

  /** the format `xfIndex` with the borders of the format `from` */
  borderedAs(xfIndex: number, from: number): number {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const borders = (xf: RNode | undefined) => (xf && Number(getAttr(xf, 'borderId'))) || 0
    const [has, to] = [xfs[xfIndex] ?? xfs[0], borders(xfs[from] ?? xfs[0])]
    if (!has || borders(has) === to) return xfIndex
    const xf = clone(has)
    setAttr(xf, 'borderId', String(to))
    setAttr(xf, 'applyBorder', '1')
    return this.intern('cellXfs', xf)
  }

  derive(xfIndex: number, patch: FmtPatch & { checkbox?: false }): number {
    // (a checkbox taken away from a cell that has none: the cell's format as it is, not the first one like it)
    if (patch.checkbox === false && Object.keys(patch).length === 1) {
      const had = this.entries(this.section('cellXfs'), 'xf')[xfIndex]
      if (!had || !complementOf(had)) return xfIndex
    }
    if (patch.numFmt !== undefined) this.onNumFmt?.()
    const key = xfIndex + JSON.stringify(patch)
    const hit = this.cache.get(key)
    if (hit !== undefined) return hit
    const P = this.P
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const xf = clone(xfs[xfIndex] ?? xfs[0] ?? el(P + 'xf', { numFmtId: '0', fontId: '0', fillId: '0', borderId: '0' }))
    const fontKeys = ['b', 'i', 'u', 'strike', 'color', 'sz', 'font'] as const
    if (fontKeys.some((k) => k in patch)) {
      const fonts = this.entries(this.section('fonts'), 'font')
      const font = clone(fonts[Number(getAttr(xf, 'fontId') ?? 0)] ?? fonts[0] ?? el(P + 'font'))
      const put = (l: string, n: RNode | undefined) => setOrdered(font, n, l, FONT_ORDER)
      if (patch.b !== undefined) put('b', patch.b ? el(P + 'b') : undefined)
      if (patch.i !== undefined) put('i', patch.i ? el(P + 'i') : undefined)
      if (patch.strike !== undefined) put('strike', patch.strike ? el(P + 'strike') : undefined)
      if (patch.u !== undefined) put('u', patch.u ? el(P + 'u', patch.u === 'double' ? { val: 'double' } : {}) : undefined)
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
    if ('pattern' in patch || 'patternColor' in patch) this.patternFill(xf, patch)
    else if ('fill' in patch && (!patch.fill || fillHex)) {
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
      const borders = this.entries(this.section('borders'), 'border')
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
    const edges = (patch as FmtPatch & { edges?: CellEdges }).edges
    if (edges) this.cellEdges(xf, edges)
    if (['align', 'wrap', 'valign', 'rotate', 'indent', 'shrink', 'direction'].some((k) => k in patch)) {
      const al = clone(kidOf(xf, 'alignment') ?? el(P + 'alignment'))
      // (what comes from another copy goes into the XML: only what the format has)
      if ('align' in patch) setAttr(al, 'horizontal', HORIZONTAL.find((x) => x === patch.align))
      if ('valign' in patch) setAttr(al, 'vertical', VERTICAL.find((x) => x === patch.valign && x !== 'bottom'))
      if (Number.isInteger(patch.indent)) setAttr(al, 'indent', patch.indent! > 0 ? String(Math.min(250, patch.indent!)) : undefined)
      if ('shrink' in patch) setAttr(al, 'shrinkToFit', patch.shrink ? '1' : undefined)
      if ('direction' in patch) setAttr(al, 'readingOrder', patch.direction === 'ltr' ? '1' : patch.direction === 'rtl' ? '2' : undefined)
      if ('wrap' in patch) setAttr(al, 'wrapText', patch.wrap ? '1' : undefined)
      if ('rotate' in patch) {
        const v = patch.rotate
        // OOXML: 1-90 counter-clockwise, 91-180 clockwise (90 + deg), 255 vertical
        setAttr(al, 'textRotation', !v ? undefined : v === 255 ? '255' : v > 0 ? String(Math.min(90, v)) : String(90 + Math.min(90, -v)))
      }
      setOrdered(xf, al.a.trim() ? al : undefined, 'alignment', ['alignment', 'protection', 'extLst'])
      setAttr(xf, 'applyAlignment', '1')
    }
    if (patch.locked !== undefined || patch.hidden !== undefined) {
      const had = kidOf(xf, 'protection')
      const locked = patch.locked ?? !['0', 'false'].includes((had && getAttr(had, 'locked')) || '')
      const hidden = patch.hidden ?? ['1', 'true'].includes((had && getAttr(had, 'hidden')) || '')
      const prot = locked && !hidden ? undefined : el(P + 'protection', { ...(locked ? {} : { locked: '0' }), ...(hidden ? { hidden: '1' } : {}) })
      setOrdered(xf, prot, 'protection', ['alignment', 'protection', 'extLst'])
      setAttr(xf, 'applyProtection', '1')
    }
    if (patch.checkbox === false) dropComplement(xf)
    if (patch.numFmt !== undefined) {
      setAttr(xf, 'numFmtId', String(this.numFmtId(patch.numFmt)))
      setAttr(xf, 'applyNumberFormat', '1')
    }
    const idx = this.intern('cellXfs', xf)
    this.cache.set(key, idx)
    return idx
  }

  /** the fill of `xf` with the pattern or its color changed: what is not named stays, a theme color as one */
  private patternFill(xf: RNode, patch: FmtPatch): void {
    const P = this.P
    const fills = this.entries(this.section('fills'), 'fill')
    const had = fills[Number(getAttr(xf, 'fillId') ?? 0) || 0]
    const pf = had && kidOf(had, 'patternFill')
    const type = (pf && getAttr(pf, 'patternType')) || 'none'
    const now = 'pattern' in patch ? PATTERNS.find((x) => x === patch.pattern) ?? (type === 'none' ? 'none' : 'solid') : type
    const color = (tag: string, hex: string | null | undefined): RNode | undefined => {
      const rgb = officeHex(hex)
      return rgb ? el(P + tag, { rgb: 'FF' + rgb }) : undefined
    }
    const kept = (from: 'fgColor' | 'bgColor', tag: string): RNode | undefined => {
      const c = pf && kidOf(pf, from)
      // (64 and 65 are "the system's": no color of the cell's own)
      if (!c || ['64', '65'].includes(getAttr(c, 'indexed') ?? '')) return undefined
      return { ...clone(c), q: P + tag }
    }
    // (a solid fill's color is its foreground; a pattern is drawn in the foreground over the background)
    const solidWas = type === 'solid'
    const back = 'fill' in patch ? color('fgColor', patch.fill) : type === 'none' ? undefined : kept(solidWas ? 'fgColor' : 'bgColor', 'fgColor')
    const ink = 'patternColor' in patch ? color('fgColor', patch.patternColor) : solidWas || type === 'none' ? undefined : kept('fgColor', 'fgColor')
    const plain = now === 'none' || now === 'solid'
    const fill =
      plain && !back
        ? undefined
        : plain
          ? el(P + 'fill', {}, [el(P + 'patternFill', { patternType: 'solid' }, [back!, el(P + 'bgColor', { indexed: '64' })])])
          : el(P + 'fill', {}, [el(P + 'patternFill', { patternType: now }, [ink ?? el(P + 'fgColor', { indexed: '64' }), back ? { ...back, q: P + 'bgColor' } : el(P + 'bgColor', { indexed: '65' })])])
    setAttr(xf, 'fillId', fill ? String(this.intern('fills', fill)) : '0')
    setAttr(xf, 'applyFill', '1')
  }

  /** the sides and diagonals of `xf`'s border named in `edges` */
  private cellEdges(xf: RNode, edges: CellEdges): void {
    const P = this.P
    const borders = this.entries(this.section('borders'), 'border')
    const b = clone(borders[Number(getAttr(xf, 'borderId') ?? 0) || 0] ?? borders[0] ?? el(P + 'border'))
    const order = ['left', 'start', 'right', 'end', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal']
    const line = (tag: string, l: BorderLine | null): RNode => {
      const style = l && LINE_STYLES.find((x) => x === l.style)
      return style ? el(P + tag, { style }, [el(P + 'color', { rgb: 'FF' + (officeHex(l.color) ?? '000000') })]) : el(P + tag)
    }
    for (const side of ['left', 'right', 'top', 'bottom'] as const) if (edges[side] !== undefined) setOrdered(b, line(side, edges[side]!), side, order)
    const { diagonalDown: down, diagonalUp: up } = edges
    if (down !== undefined || up !== undefined) {
      const on = (a: string) => ['1', 'true'].includes(getAttr(b, a) ?? '')
      const isDown = down !== undefined ? !!down : on('diagonalDown')
      const isUp = up !== undefined ? !!up : on('diagonalUp')
      // (one line's style and color for both, as the format has it)
      const given = down || up
      setAttr(b, 'diagonalDown', isDown ? '1' : undefined)
      setAttr(b, 'diagonalUp', isUp ? '1' : undefined)
      if (given || (!isDown && !isUp)) setOrdered(b, line('diagonal', given ?? null), 'diagonal', order)
    }
    if (!kidOf(b, 'diagonal')) setOrdered(b, el(P + 'diagonal'), 'diagonal', order)
    setAttr(xf, 'borderId', String(this.intern('borders', b)))
    setAttr(xf, 'applyBorder', '1')
  }

  /** how many cell formats the table has */
  get count(): number {
    return this.entries(kidOf(this.root, 'cellXfs'), 'xf').length
  }

  /** the line the format `xfIndex` has on `side`: its style and color as the table says them (undefined: none) */
  lineAt(xfIndex: number, side: EdgeSide): RNode | undefined {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const xf = xfs[xfIndex] ?? xfs[0]
    const b = this.entries(kidOf(this.root, 'borders'), 'border')[(xf && Number(getAttr(xf, 'borderId') ?? 0)) || 0]
    const n = b && (kidOf(b, side) ?? (side === 'left' ? kidOf(b, 'start') : side === 'right' ? kidOf(b, 'end') : undefined))
    const style = n && getAttr(n, 'style')
    return style && style !== 'none' ? n : undefined
  }

  /**
   * The format of a cell whose neighbour was given `line` on the edge they share (null: none), `side` being this cell's
   * side of it: a line it has there is that one from now on. One without a line there stays as it is.
   */
  facing(xfIndex: number, side: EdgeSide, line: BorderLine | null): number {
    const has = this.lineAt(xfIndex, side)
    if (!has) return xfIndex
    if (line && getAttr(has, 'style') === line.style) {
      const color = kidOf(has, 'color')
      if (color && getAttr(color, 'rgb')?.slice(-6).toUpperCase() === (officeHex(line.color) ?? '000000').toUpperCase()) return xfIndex
    }
    return this.derive(xfIndex, { edges: { [side]: line } } as FmtPatch)
  }

  /**
   * The format a cell, a column or a row that has `now` gets where a change of its format is taken back: from `left`,
   * which the change left there, to `to`. Of one that has another by now only what the change had changed goes back, part
   * by part (the bold, the size, the fill, one side of the border), and a part somebody gave it since stays. One that
   * somebody cleared since stays so.
   */
  partsBack(now: number, left: number, to: number): number {
    if (now === left || !now) return now === left ? to : now
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const [n, l, t] = [now, left, to].map((i) => clone(xfs[i] ?? xfs[0]))
    const own = [['@numFmtId', '@applyNumberFormat'], ['@quotePrefix'], ['@pivotButton'], ['@xfId'], ['extLst']]
    for (const { tag, flag, parts, section, id } of FORMAT_PARTS) {
      const of = (x: RNode) => (section ? this.entries(kidOf(this.root, section), tag)[Number(getAttr(x, id!)) || 0] : kidOf(x, tag)) ?? el(this.P + tag)
      const [had, was] = [of(n), of(t)]
      const is = partsAs(had, of(l), was, parts)
      if (is !== had && section) setAttr(n, id!, String(this.intern(section, is)))
      else if (is !== had) setOrdered(n, is.a.trim() ? is : undefined, tag, ['alignment', 'protection', 'extLst'])
      // (the format goes on saying that it has one while there is something in it of somebody else's)
      if (serialize(is) === serialize(was)) own.push(['@' + flag])
    }
    const xf = partsAs(n, l, t, own)
    return serialize(xf) === serialize(xfs[now] ?? xfs[0]) ? now : this.intern('cellXfs', xf)
  }

  /** the format `xfIndex` with the sides `nodes`, as another format of this table has them (null: no line) */
  withSides(xfIndex: number, nodes: Partial<Record<EdgeSide, RNode | null>>): number {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const xf = clone(xfs[xfIndex] ?? xfs[0])
    const borders = this.entries(this.section('borders'), 'border')
    const b = clone(borders[Number(getAttr(xf, 'borderId') ?? 0) || 0] ?? borders[0] ?? el(this.P + 'border'))
    const order = ['left', 'start', 'right', 'end', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal']
    for (const side of Object.keys(nodes) as EdgeSide[]) {
      const n = nodes[side]
      const copy = n ? clone(n) : el(this.P + side)
      copy.q = this.P + side
      setOrdered(b, copy, side, order)
    }
    setAttr(xf, 'borderId', String(this.intern('borders', b)))
    setAttr(xf, 'applyBorder', '1')
    return this.intern('cellXfs', xf)
  }

  /** what the format `xfIndex` says, as a `CellFormat` of one cell, its colors as `color` reads them */
  describe(xfIndex: number, color: (n: RNode | undefined) => string | null): OneFormat {
    const xfs = this.entries(this.section('cellXfs'), 'xf')
    const xf = xfs[xfIndex] ?? xfs[0]
    const of = (section: string, attr: string): RNode | undefined => this.entries(kidOf(this.root, section))[(xf && Number(getAttr(xf, attr) ?? 0)) || 0]
    const attr = (n: RNode | undefined, a: string) => (n ? getAttr(n, a) : undefined)
    const truth = (v: string | undefined) => v === '1' || v === 'true'
    const child = (n: RNode | undefined, name: string) => (n ? kidOf(n, name) : undefined)
    const font = of('fonts', 'fontId')
    const flag = (name: string) => {
      const n = child(font, name)
      return !!n && !['0', 'false'].includes(getAttr(n, 'val') ?? '')
    }
    const u = child(font, 'u')
    const uval = attr(u, 'val') ?? 'single'
    const pf = child(of('fills', 'fillId'), 'patternFill')
    const type = attr(pf, 'patternType') ?? 'none'
    const border = of('borders', 'borderId')
    const line = (n: RNode | undefined): BorderLine | null => {
      const style = LINE_STYLES.find((x) => x === attr(n, 'style'))
      return style ? { style, color: color(child(n, 'color')) ?? '#000000' } : null
    }
    const al = child(xf, 'alignment')
    const rot = Number(attr(al, 'textRotation') ?? 0) || 0
    const order = attr(al, 'readingOrder')
    const prot = child(xf, 'protection')
    const id = Number(attr(xf, 'numFmtId') ?? 0) || 0
    return {
      numFmt: this.numFmts().byId.get(id) ?? BUILTIN_FORMATS[id] ?? 'General',
      font: attr(child(font, 'name'), 'val') ?? '',
      sz: Number(attr(child(font, 'sz'), 'val') ?? 11),
      b: flag('b'),
      i: flag('i'),
      u: !u || uval === 'none' ? false : uval.startsWith('double') ? 'double' : true,
      strike: flag('strike'),
      color: color(child(font, 'color')),
      fill: type === 'none' ? null : color(child(pf, type === 'solid' ? 'fgColor' : 'bgColor')),
      pattern: type === 'none' || type === 'solid' ? null : PATTERNS.find((x) => x === type) ?? null,
      patternColor: type === 'none' || type === 'solid' ? null : color(child(pf, 'fgColor')),
      align: HORIZONTAL.find((x) => x === attr(al, 'horizontal')) ?? null,
      valign: VERTICAL.find((x) => x === attr(al, 'vertical')) ?? 'bottom',
      indent: Number(attr(al, 'indent') ?? 0) || 0,
      wrap: truth(attr(al, 'wrapText')),
      shrink: truth(attr(al, 'shrinkToFit')),
      rotate: !rot ? null : rot === 255 ? 255 : rot > 90 ? 90 - rot : rot,
      direction: order === '1' ? 'ltr' : order === '2' ? 'rtl' : null,
      locked: !['0', 'false'].includes(attr(prot, 'locked') ?? ''),
      hidden: truth(attr(prot, 'hidden')),
      top: line(child(border, 'top')),
      bottom: line(child(border, 'bottom')),
      left: line(child(border, 'left') ?? child(border, 'start')),
      right: line(child(border, 'right') ?? child(border, 'end')),
      diagonalDown: truth(attr(border, 'diagonalDown')) ? line(child(border, 'diagonal')) : null,
      diagonalUp: truth(attr(border, 'diagonalUp')) ? line(child(border, 'diagonal')) : null,
    }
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
      const n = this.entries(sec).length
      out[name] = !sec ? ABSENT : !n && sec.self ? EMPTY : n
    }
    return out
  }

  truncate(m: Record<string, number>) {
    for (const [name, was] of Object.entries(m)) {
      const sec = kidOf(this.root, name)
      const len = Math.max(0, was)
      const kids = this.entries(sec)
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

const NO_FIT = 'The cells copied do not fit there: they would run past the last row or column of the sheet'

/** a text of digits and what parts them: a number, a date or a time as it is typed, with no word */
const digitsOnly = (text: string): boolean => /\d/.test(text) && !/\p{L}/u.test(text.replace(/[ap]m?\s*$/i, ''))

export class XlsxEditor {
  private undoStack: Change[] = []
  private redoStack: Change[] = []
  /** the steps made so far */
  private steps = 0

  /** the steps undo and redo can take back now */
  get history(): { undo: number; redo: number } {
    // (a cut and paste is two of them, several operations made as one are as many)
    const count = (stack: Change[]) => {
      const steps = new Set(stack.map((x) => x.step))
      return stack.filter((x) => (x.with === undefined || !steps.has(x.with)) && (x.joins === undefined || !steps.has(x.joins))).length
    }
    return { undo: count(this.undoStack), redo: count(this.redoStack) }
  }
  private styleEd?: StyleEditor
  private stylesPath?: string
  /** while collaborating: what is told of the save marks set (see `MarkTracker`) */
  log?: MarkTracker
  private tracker?: MarkTracker
  /** the save marks of the workbook that are flags: `formulaTouched`, `bookChanged` */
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

  constructor(private wb: XlsxWorkbook) {
    // (the conditional formats are read from what is saved: what follows the rows, as this editor keeps it)
    wb.tailSource = async (s) => this.tailEntry(s, await this.tailOf(s.path))
  }

  get dirty() {
    return [...this.wb.sheetsData.values()].some(needsWrite) || !!this.styleEd?.changed || this.bookChanged || this.wb.comments.dirty
  }

  /**
   * Comments of sheet `path` after `n` rows / columns were inserted (n > 0) or deleted (n < 0) at `at`: they move with
   * their cell, and go with it. Returns what changed (for undo).
   */
  private shiftComments(path: string, axis: 'row' | 'col', at: number, n: number, emptied?: { row: number; has: (c: number) => boolean }): Change['cm'] {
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
      // (`emptied`: the cells a table keeps empty, whose threads go as those of the rows deleted do)
      const y = x === emptied?.row && emptied.has(a.c) ? null : n >= 0 ? (x >= at ? x + n : x) : x < at ? x : x < at - n ? null : x + n
      if (y === x) continue
      if (y === null) {
        for (const r of t.replies) set(r.id, null)
        set(t.root.id, null)
      } else set(t.root.id, { ...t.root, at: axis === 'row' ? { ...a, r: y } : { ...a, c: y } })
    }
    return before.length ? { before, after } : undefined
  }

  /**
   * Empties row `r` in the columns (`has`) of the tables whose data rows are all deleted, which keep it: the cells keep
   * their format, and the formulas of calculated columns stay, as in Excel. What stands beside the tables stays. A row
   * a filter had hidden is shown. The change that asks for it has the sheet as it was.
   */
  private async emptyRow(d: SheetData, r: number, tables: TableInfo[], has: (c: number) => boolean): Promise<void> {
    const calculated = new Set<number>()
    for (const t of tables) {
      const root = t.part ? await this.wb.pkg.xml(t.part, false).catch(() => undefined) : undefined
      kids(kid(root, 'tableColumns'), 'tableColumn').forEach((col, i) => kid(col, 'calculatedColumnFormula') && calculated.add(t.c0 + i))
    }
    if (d.rowHidden(r)) {
      d.showRow(r)
      d.dirtyRows.add(r)
    }
    expandShared(d)
    const row = d.rows[r] ?? []
    for (const c of row.filter((_, i) => i % 4 === 0) as number[]) {
      const key = r * MAX_COL + c
      if (!has(c) || (calculated.has(c) && d.formulas.has(key))) continue
      d.formulas.delete(key)
      d.arrays.delete(key)
      d.dynamic.delete(key)
      d.uncomputed.delete(key)
      d.xtra.delete(key)
      setEntry(d, r, c, [T_EMPTY, '', getEntry(d, r, c)![2]])
      d.edited.add(key)
    }
  }

  /** a protected sheet refuses what `flag` of <sheetProtection> forbids (every flag used here is on unless the file says "0") */
  private denySheet(d: SheetData, flag: string, what: string) {
    const v = d.protection?.[flag]
    if (d.protection && v !== '0' && v !== 'false') throw new Error(`This sheet is protected: ${what} is not allowed. Unprotect the sheet (in Excel) to change it.`)
  }

  /** style of the cell at (r, c) as the format of a cell with no content: its row's if it has one of its own, else its column's */
  private lockStyleAt(d: SheetData, r: number, c: number): number {
    const e = getEntry(d, r, c)
    return e ? e[2] : this.defaultAt(d, r, c)
  }

  /** the format a cell that is not there shows: its row's own, else its column's */
  private defaultAt(d: SheetData, r: number, c: number): number {
    return defaultStyle(d, r, colStyleOf(d, c))
  }

  /**
   * The format `st` of a cell made at (r, c) inside the merged cell `m`. While nothing is there, the lines of the first
   * cell go round the whole of `m`; a cell along its right or bottom edge says what that edge shows (`givenBorder`), so
   * one that is made there has them from the start: those of `sides` it has none for.
   */
  private farLines(d: SheetData, ed: StyleEditor, m: Merge | undefined, r: number, c: number, st: number, sides: EdgeSide[] = ['right', 'bottom']): number {
    if (!m || (r === m.r0 && c === m.c0) || (r !== m.r1 && c !== m.c1)) return st
    const first = this.lockStyleAt(d, m.r0, m.c0)
    const css = this.wb.styles.xfs[first]?.css
    const nodes: Partial<Record<EdgeSide, RNode | null>> = {}
    for (const side of sides) if ((side === 'right' ? c === m.c1 && css?.borderRight : r === m.r1 && css?.borderBottom) && !ed.lineAt(st, side)) nodes[side] = ed.lineAt(first, side)
    return Object.keys(nodes).length ? ed.withSides(st, nodes) : st
  }

  /**
   * What the cells along the right and bottom edge of `m` are given when its first cell alone gets another format (`to`
   * for `from`): the box of a merged cell is that of its first cell to whoever gives it one. A line that is the first
   * cell's, or none, becomes the one it has now; another stays. Not the cells of `given`, which the same step writes.
   */
  private boxed(d: SheetData, ed: StyleEditor, m: Merge, from: number, to: number, given: (key: number) => boolean): { key: number; was: number; now: number }[] {
    const out: { key: number; was: number; now: number }[] = []
    const text = (n: RNode | undefined) => (n ? serialize([n]) : '')
    const sides = (['right', 'bottom'] as const).map((side) => ({ side, old: text(ed.lineAt(from, side)), line: ed.lineAt(to, side) })).filter((x) => x.old !== text(x.line))
    const right = sides.some((x) => x.side === 'right')
    for (let r = right ? m.r0 : m.r1; r <= m.r1 && sides.length; r++) {
      const row = d.rows[r]
      for (let k = row ? colAt(row, r === m.r1 ? m.c0 : m.c1) : 0; row && k < row.length && (row[k] as number) <= m.c1; k += 4) {
        const c = row[k] as number
        const st = row[k + 3] as number
        if ((r === m.r0 && c === m.c0) || given(r * MAX_COL + c)) continue
        const nodes: Partial<Record<EdgeSide, RNode | null>> = {}
        for (const { side, old, line } of sides) {
          const own = side === 'right' ? c === m.c1 : r === m.r1
          const has = own ? text(ed.lineAt(st, side)) : ''
          if (own && (!has || has === old) && has !== text(line)) nodes[side] = line ?? null
        }
        if (Object.keys(nodes).length) out.push({ key: r * MAX_COL + c, was: st, now: ed.withSides(st, nodes) })
      }
    }
    return out
  }

  /** a protected sheet refuses to change a locked cell of `range`, but for those in a range that everyone may edit */
  private denyLocked(d: SheetData, range: Range | undefined, what = 'changing it') {
    if (!d.protection || !range) return
    const ranges = this.wb.editRanges(this.indexOf(d), d)
    for (const g of ranges ? ranges.rest(range) : [range]) this.denyLockedIn(d, g, what)
  }

  /** whether the protected sheet `d` refuses to change the cell (r, c) */
  private lockedAt(d: SheetData, r: number, c: number): boolean {
    const at = { r0: r, c0: c, r1: r, c1: c }
    return (this.wb.styles.xfs[this.lockStyleAt(d, r, c)]?.locked ?? true) && (this.wb.editRanges(this.indexOf(d), d)?.rest(at).length ?? 1) > 0
  }

  /** the same of cells in no such range: their formats say it (none of them is locked) */
  private denyLockedIn(d: SheetData, range: Range, what: string) {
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
    const plain = (r: number) => segs.some(([a, b, st]) => locked(defaultStyle(d, r, st)) && b >= a)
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
      for (const [i, [a, b, st]] of segs.entries()) if (n[i] < b - a + 1 && locked(defaultStyle(d, r, st))) fail()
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
      if (range.r1 - from + 1 > formatted && segs.some(([a, b, st]) => b >= a && locked(defaultStyle(d, -1, st)))) fail()
    }
  }

  /** what a protected sheet allows, for each operation on it */
  private guardOp(d: SheetData, op: SheetOp) {
    // rows or columns put in or taken out are said in whole numbers. Without one the sheet was left broken, and in a room
    // the operations made meanwhile were moved to no place, another one in each copy
    if (op.op === 'insertRows' || op.op === 'deleteRows' || op.op === 'insertCols' || op.op === 'deleteCols') {
      if (![op.at, op.n].every((x) => Number.isSafeInteger(x) && x >= 0)) throw new Error('Rows and columns are inserted and deleted with a place `at` and a count `n`, both whole numbers')
    }
    if (op.op === 'paste' && op.moved) {
      // cells cut leave their place: the sheet they come from (it may be another one) has its say
      const from = this.wb.sheetsData.get(this.wb.sheets.findIndex((x) => x.path === op.from.sheet))
      if (from?.protection && op.cells.length && op.cells.some((row) => row.length)) this.denyLocked(from, this.cutArea(from, op), 'cut')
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
      case 'widen':
        return this.denySheet(d, 'formatColumns', 'changing columns')
      case 'hideRows':
      case 'rowHeight':
      case 'rowHeights':
        return this.denySheet(d, 'formatRows', 'changing rows')
      case 'outline':
        return op.axis === 'rows' ? this.denySheet(d, 'formatRows', 'changing rows') : this.denySheet(d, 'formatColumns', 'changing columns')
      case 'clear': {
        // (whole columns / rows: the cells there are are the ones cleared, those past them are not asked about)
        const range = wholeColumns(op.range) || (op.range.c0 === 0 && op.range.c1 >= MAX_COL - 1) ? this.used(d, op.range) : op.range
        return rowsLeft(range, op.skip ?? []).forEach((g) => this.denyLocked(d, g))
      }
      case 'fill': {
        const range = fillWritten(fillRange(d, op.range), op.dir, op.mode, op.src)
        return range && rowsLeft(range, op.skip ?? []).forEach((g) => this.denyLocked(d, g))
      }
      case 'paste': {
        if (!op.cells.length || !op.cells.some((row) => row.length)) return
        return rowsLeft(this.pasteArea(d, op), op.skip ?? []).forEach((g) => this.denyLocked(d, g))
      }
      case 'sort':
        this.denySheet(d, 'sort', 'sorting')
        return this.denyLocked(d, op.range)
      // (a protected sheet has no flag that allows it: Excel takes Data Validation away on one)
      case 'validate':
        return this.denySheet(d, 'dataValidation', 'changing the data validation')
      case 'link':
        this.denySheet(d, 'insertHyperlinks', 'changing links')
        return rowsLeft(wholeColumns(op.range) || (op.range.c0 === 0 && op.range.c1 >= MAX_COL - 1) ? this.used(d, op.range) : op.range, op.skip ?? []).forEach((g) => this.denyLocked(d, g))
      case 'filterBy':
        return this.denySheet(d, 'autoFilter', 'filtering')
      case 'table':
        throw new Error('This sheet is protected: its tables do not grow. Unprotect the sheet (in Excel) to change it.')
      case 'filter':
        // (as in Excel: what a protected sheet may allow is the use of the filter it has, not putting one on or taking it off)
        throw new Error('This sheet is protected: turning its filter on or off is not allowed. Unprotect the sheet (in Excel) to change it.')
    }
  }

  /**
   * Collaboration: the operation at hand was let through where it was made (one from the room, one replayed): it is
   * applied as it was there, whatever this copy holds by now, so that no copy refuses what another applied.
   */
  unchecked = false
  /**
   * With `unchecked`: the operation is of a revision (`WHOLE_REV`) at which rows moved in a sheet read by pages went to
   * the room before anyone was asked, and failed in every copy: in the history of such a room they still do.
   */
  asBefore = false
  /** inputs of `setCells` whose edit was asked about as a whole (a clear, a merge) */
  private asked = new WeakSet<CellInput[]>()

  /** an edit that would cut through an array formula, a table or a pivot table is refused (see `whole.ts`) */
  private denyCut(sheet: number, d: SheetData, edit: CellEdit) {
    const why = !this.unchecked && cutBy(d, this.wb.sheets[sheet].name, edit, this.wb.tables, this.wb.pivots)
    if (why) throw new Error(why)
  }

  /** rows and columns move in a sheet held whole only: said to who asks for it, done for the room (see `holdWhole`) */
  private async moving(d: SheetData): Promise<void> {
    if (this.unchecked && !this.asBefore) return this.holdWhole(d)
    throw new Error(`Rows and columns cannot be inserted or deleted in a sheet of ${(d.maxRow + 1).toLocaleString()} rows (its rows are read from the file as they are shown)`)
  }

  /** `denyCut`, for each operation on a sheet */
  private denyCutOp(sheet: number, d: SheetData, op: SheetOp) {
    switch (op.op) {
      case 'insertRows':
      case 'deleteRows':
      case 'insertCols':
      case 'deleteCols':
        return this.denyCut(sheet, d, { kind: 'shift', axis: op.op.endsWith('Rows') ? 'row' : 'col', at: op.at, n: op.op.startsWith('insert') ? op.n : -op.n })
      case 'merge': {
        const R = op.range
        // (merging each row of one column, or each column of one row, joins no cells)
        const joins = op.mode === 'across' ? R.c1 > R.c0 : op.mode === 'down' ? R.r1 > R.r0 : R.c1 > R.c0 || R.r1 > R.r0
        return joins ? this.denyCut(sheet, d, { kind: 'merge', range: R }) : undefined
      }
      case 'sort':
        return this.denyCut(sheet, d, { kind: 'sort', range: toEnd(d, op.range) })
      case 'clear':
        return this.denyCut(sheet, d, { kind: 'write', range: op.range, ...keptRows(op.skip) })
      case 'fill': {
        const range = fillWritten(fillRange(d, op.range), op.dir, op.mode, op.src)
        return range && this.denyCut(sheet, d, { kind: 'write', range, ...keptRows(op.skip) })
      }
      case 'paste': {
        if (!op.cells.length || !op.cells.some((row) => row.length)) return
        this.denyCut(sheet, d, { kind: 'write', range: this.pasteArea(d, op), ...keptRows(op.skip) })
        // cells cut leave their place, which may be on another sheet
        const from = op.moved ? this.wb.sheets.findIndex((x) => x.path === op.from.sheet) : -1
        const source = this.wb.sheetsData.get(from)
        if (source) this.denyCut(from, source, { kind: 'write', range: this.cutArea(source, op) })
      }
    }
  }

  /**
   * The cells a paste writes: its block. Where that reaches the last row or column of the sheet (whole columns or rows
   * copied), only as far as it brings cells or the sheet has any.
   */
  private pasteArea(d: SheetData, op: Extract<SheetOp, { op: 'paste' }>): Range {
    const { r0, c0 } = op.range
    const { h, w } = blockSize(op.cells, op.size, r0, c0, d.rowLimit)
    const cols = op.cells.reduce((m, row) => Math.max(m, row.length), 0)
    let r1 = lineRow(r0, h - 1, op.skip, d.rowLimit)
    let c1 = Math.min(MAX_COL - 1, c0 + w - 1)
    if (r1 >= d.rowLimit - 1) r1 = Math.min(r1, Math.max(lineRow(r0, op.cells.length - 1, op.skip, d.rowLimit), this.used(d, { r0, c0, r1, c1 }).r1))
    if (c1 >= MAX_COL - 1) c1 = Math.max(c0 + cols - 1, Math.min(c1, d.maxCol))
    return { r0, c0, r1, c1 }
  }

  /** the cells a cut takes away from the sheet `d` it was made on (see `pasteArea`) */
  private cutArea(d: SheetData, op: Extract<SheetOp, { op: 'paste' }>): Range {
    return this.pasteArea(d, { ...op, range: { ...op.range, r0: op.from.r0, c0: op.from.c0 }, skip: undefined, size: undefined })
  }

  /** the rows from `r0` to `r1` a filter hides: what a command on a selection there leaves as it is (`filtered.ts`) */
  private filteredRows(d: SheetData, r0: number, r1: number): RowRuns {
    const rows: number[] = []
    r1 = lastRowOf({ r0, r1 })
    const filters = this.wb.filters(this.indexOf(d))
    if (filters.length) for (const r of d.rowAttrs.keys()) if (r >= r0 && r <= r1 && filteredRow(filters, r, d.rowHidden(r))) rows.push(r)
    return runsOf(rows)
  }

  /**
   * `op` saying which rows it leaves as they are, where it does not say yet: those the filter hides where it is made.
   * In a room it goes to the others so, and every copy writes the same cells, whatever it filters at that moment.
   */
  private leavingOut(d: SheetData, op: SheetOp): SheetOp {
    if (op.op !== 'clear' && op.op !== 'fill' && op.op !== 'paste' && op.op !== 'link') return op
    // (cells cut go all, and are pasted as the one block they are)
    if ((op.op === 'clear' && op.hidden) || (op.op === 'paste' && (op.moved || op.kept))) return op.skip === undefined ? op : { ...op, skip: undefined }
    if (isRuns(op.skip, d.rowLimit)) return op
    const r0 = Math.max(0, op.range.r0)
    if (op.op !== 'paste') return { ...op, skip: this.filteredRows(d, r0, op.range.r1) }
    // A paste goes on past the rows of its range, over those the filter hides: as far as its block reaches, and further
    // by as many rows as others may delete from under it meanwhile (`PASTE_SPARE`), not to the end of the sheet.
    const hidden = this.filteredRows(d, r0, Infinity)
    const end = Math.max(op.range.r1, lineRow(r0, blockSize(op.cells, op.size, r0, Math.max(0, op.range.c0), d.rowLimit).h + PASTE_SPARE - 1, hidden, d.rowLimit))
    return { ...op, skip: hidden.filter(([a]) => a <= end) }
  }

  /**
   * What cannot go around the rows the filter hides (cells merged, cells cut and pasted: one block) is refused where
   * it would drop something they hold: `lost` says which cells of `range` it would.
   */
  private async denyHidden(d: SheetData, range: Range, why: string, lost: (r: number, c: number) => boolean = () => true) {
    if (this.unchecked) return
    for (const [a, b] of this.filteredRows(d, range.r0, range.r1)) {
      await d.pages?.ensureAll([[a, b]], [], this.lease)
      for (let r = a; r <= b; r++) if (this.filledIn(d, r, range.c0, range.c1, lost)) throw new Error(why)
    }
  }

  /** whether row `r` holds a value or a formula in the columns `c0..c1`, in a cell `of` says counts */
  private filledIn(d: SheetData, r: number, c0: number, c1: number, of: (r: number, c: number) => boolean = () => true): boolean {
    const row = d.rows[r]
    if (row)
      for (let k = colAt(row, c0); k < row.length && (row[k] as number) <= c1; k += 4) {
        const c = row[k] as number
        if (((row[k + 1] !== T_EMPTY && row[k + 2] !== '') || d.formulas.has(r * MAX_COL + c)) && of(r, c)) return true
      }
    return false
  }

  /**
   * A block that goes around the rows the filter hides ends further down than it is long: it is refused where the rows
   * that pushes it to, below the list, hold something (a total, say), which nothing selected there said to write over.
   */
  private async denyBelow(d: SheetData, op: Extract<SheetOp, { op: 'paste' }>) {
    if (this.unchecked || !op.skip?.length || !op.cells.length) return
    const { r0, c0 } = op.range
    const { h, w } = blockSize(op.cells, op.size, r0, c0, d.rowLimit)
    // (a block to the end of the sheet empties all below it by its nature: what it brings is what may go too far)
    const lines = r0 + h < MAX_ROWS ? h : op.cells.length
    const rows = rowsFrom(r0, lines, op.skip)
    if ((await this.coveredBelow(d, rows, r0, Math.max(op.range.r1, r0 + lines - 1), c0, c0 + w - 1)) !== undefined) throw new Error(HIDDEN_BELOW)
  }

  /**
   * The first of `rows`, where the lines of a block from row `r0` go, that is below the filtered list the block goes
   * through (`listFor`) and past `end`, where it would end, and holds something in the columns `c0..c1`.
   */
  private async coveredBelow(d: SheetData, rows: Iterable<number>, r0: number, end: number, c0: number, c1: number): Promise<number | undefined> {
    const list = listFor(this.wb.filters(this.indexOf(d)), r0, c0, c1)
    if (!list) return
    const last = Math.max(list.r1, end)
    for (const r of rows) {
      if (r <= last || r >= d.rowLimit) continue
      await this.wb.ensure(d, r, r)
      if (this.filledIn(d, r, c0, c1)) return r
    }
  }

  /**
   * Throws what `sheetOp` would refuse of the first of `ops` it would refuse, and changes nothing: asked where one
   * edit is several operations, or where an operation is shared before it is applied.
   */
  async vet(sheet: number, ops: SheetOp[]): Promise<void> {
    await this.ready()
    const d = this.sheet(sheet)
    for (const given of ops) {
      const op = this.leavingOut(d, given)
      this.guardOp(d, op)
      if (d.pages && (op.op === 'insertRows' || op.op === 'deleteRows' || op.op === 'insertCols' || op.op === 'deleteCols')) await this.moving(d)
      this.denyCutOp(sheet, d, op)
      await this.denyLinkPart(sheet, d, op)
      if (op.op === 'paste') await this.denyPaste(d, op)
    }
  }

  /**
   * The rows an edit about to be made leaves as they are, for a room to send with it, whatever it then changes here
   * (an edit that changes nothing is sent too, and must change nothing elsewhere for a filter either). Undefined: it
   * leaves none out by the filter (cells cut). However many the runs: without them every copy would leave out what
   * its own filter hides.
   */
  async skipOf(sheet: number, op: SheetOp): Promise<SkipRows | undefined> {
    await this.ready()
    const o = this.leavingOut(this.sheet(sheet), op)
    return 'skip' in o ? o.skip : undefined
  }

  /**
   * Whether the `n` rows / columns at `at` hold something someone put there: a value, a formula, a comment. Formats are
   * not that, nor is what an insert or a formula elsewhere puts in them (the name a new column of a table gets in its
   * header row, a spilled value).
   */
  async holds(sheet: number, axis: 'row' | 'col', at: number, n: number): Promise<boolean> {
    await this.ready()
    const d = this.sheet(sheet)
    const byRow = axis === 'row'
    const within = (r: number, c: number) => (byRow ? r >= at && r < at + n : c >= at && c < at + n)
    // (rows that are all the data a table has by now stay too: it would keep one of them, and Redo put one too many)
    if (byRow && this.wb.tables.some((t) => t.sheet === this.wb.sheets[sheet].name && t.headers && t.r0 === at - 1 && t.r1 - t.totals >= at && t.r1 - t.totals < at + n)) return true
    const { name, path } = this.wb.sheets[sheet]
    // (what the insert put in the rows itself, the formulas of calculated columns, is nobody's typing)
    const calc = byRow ? await this.calculatedIn(name, at, n) : new Map<number, string>()
    const ours = (key: number) => calc.has(key) && calc.get(key) === d.formulas.get(key)
    for (const key of d.formulas.keys()) if (within(Math.floor(key / MAX_COL), key % MAX_COL) && !ours(key)) return true
    const heads = byRow ? [] : this.wb.tables.filter((t) => t.sheet === name && t.headers > 0)
    const named = (r: number, c: number, v: unknown) => /^Column\d+$/.test(String(v)) && heads.some((t) => t.r0 === r && c > t.c0 && c <= t.c1)
    for (let r = byRow ? at : 0, end = byRow ? Math.min(at + n, d.rows.length) : d.rows.length; r < end; r++) {
      const row = d.rows[r]
      if (!row) continue
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if (row[k + 1] !== T_EMPTY && within(r, c) && !named(r, c, row[k + 2]) && !ours(r * MAX_COL + c) && !this.wb.calc.spilledAt(sheet, r * MAX_COL + c)) return true
      }
    }
    return this.wb.comments.threads().some(({ root: { at: a } }) => !!a && 'sheet' in a && a.sheet === path && within(a.r, a.c))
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
    wb.calc.forgetCircles()
  }

  private apply(d: SheetData, cells: CellChange[], which: 'prev' | 'next') {
    const sheet = [...this.wb.sheetsData].find(([, x]) => x === d)?.[0] ?? 0
    if (which === 'next') for (const ch of cells) if (ch.nextF !== undefined) [ch.next, ch.nextF] = this.spelled(d, ch.key, ch.next, ch.nextF)
    // "precision as displayed": a number that is written is what its format shows of it
    if (which === 'next' && d.asShown) for (const ch of cells) if (ch.nextF === undefined && ch.next?.[0] === T_NUM && ch.next[2]) ch.next = [T_NUM, d.asShown(Number(ch.next[1]), ch.next[2]), ch.next[2]]
    const formulaKeys: { sheet: number; key: number }[] = []
    const reach = [d.maxRow, d.maxCol]
    // A value a dynamic array formula spilled into a cell is not the cell's own: what is typed over it replaces
    // nothing, and undoing leaves the cell empty for the formula to fill again.
    if (which === 'next' && d.dynamic.size) {
      for (const ch of cells) if (ch.prev && !ch.prevF && ch.prev[0] !== T_EMPTY && this.wb.calc.spilledAt(sheet, ch.key)) ch.prev = ch.prev[2] ? [T_EMPTY, '', ch.prev[2]] : null
    }
    if (which === 'next') for (const ch of cells) if (ch.prevD === undefined && ch.prevF !== undefined) ch.prevD = d.dynamic.has(ch.key)
    if (which === 'next') this.dropWritten(d, cells)
    // what a formula that is going, or an array that is put back or taken away, has of the cells is given back first:
    // a spill taken back after the cells were written would empty what was just written there
    const released = new Set<number>()
    for (const ch of cells) {
      if (ch.prevA || ch.nextA || (ch.prevF !== ch.nextF && d.dynamic.has(ch.key))) {
        this.wb.calc.release(sheet, ch.key)
        released.add(ch.key)
      }
    }
    this.applyRaw(d, cells, which)
    for (const ch of cells) {
      const f0 = which === 'prev' ? ch.nextF : ch.prevF
      const f1 = which === 'prev' ? ch.prevF : ch.nextF
      // (released: the same text is another formula now, one of a single cell where it was an array's, or one to spill again)
      if (f0 !== f1 || released.has(ch.key)) {
        this.wb.calc.formulaChanged(sheet, ch.key, which === 'prev' ? ch.prevD : ch.nextD)
        if (which === 'next' && ch.nextD === undefined && f1 !== undefined) ch.nextD = d.dynamic.has(ch.key)
      }
      if (f1) formulaKeys.push({ sheet, key: ch.key })
      if (f1 && f0 !== f1) this.wb.calc.entered.add(`${sheet}:${ch.key}`)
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

  /**
   * A formula cell with its formula as the sheet holds it, which is as a file does (`withFunctionPrefixes`): the copy it
   * was typed in and one that opened the saved file hold one text, and what is compared by it (an undo, the
   * fingerprint of the workbook) is the same for both. A formula not computed yet has its text as value.
   */
  private spelled(d: SheetData, key: number, e: Entry | null, f: string): [Entry | null, string] {
    const g = withFunctionPrefixes(f, f.includes('[') ? tableAt(this.wb, d, Math.floor(key / MAX_COL), key % MAX_COL) : undefined, this.wb.formulaBook().names)
    return [g !== f && e?.[0] === T_STR && e[1] === '=' + f ? [T_STR, '=' + g, e[2]] : e, g]
  }

  /** a formula of a part of the file as a sheet holds one */
  private held(f: string): string {
    return withFunctionPrefixes(f, undefined, this.wb.formulaBook().names)
  }

  /** whether two cells hold the same: a formula by its text, anything else by its kind and value */
  private sameContent(a: Entry | null, aF: string | undefined, b: Entry | null, bF: string | undefined): boolean {
    if (aF !== undefined || bF !== undefined) return aF === bF
    // (a shared string is its text: a change said by another copy may hold the text where this one holds its number)
    const kind = (e: Entry | null) => (e?.[0] === T_SST ? T_STR : (e?.[0] ?? T_EMPTY))
    const value = (e: Entry | null) => (e?.[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : (e?.[1] ?? ''))
    return kind(a) === kind(b) && value(a) === value(b)
  }

  /**
   * An array formula entered over a range is what its cells hold: written over with anything else (all of it, which is
   * all that is let through) it is gone, and each cell is one like any. Noted on the change of its formula's cell, so
   * that undo brings it back.
   */
  private dropWritten(d: SheetData, cells: CellChange[]) {
    if (!d.arrays.size) return
    const by = new Map(cells.map((ch) => [ch.key, ch]))
    const changed = cells.filter((ch) => !this.sameContent(ch.prev, ch.prevF, ch.next, ch.nextF)).map((ch) => ch.key)
    // (the mark of a formula that is an array over its own cell goes with the formula)
    for (const key of changed) {
      const ch = by.get(key)!
      if (ch.nextF === undefined) ch.prevA ??= oneCellArray(d, key)
    }
    for (const [key, rg] of writtenOver(d, changed, (key) => by.get(key)?.nextF !== undefined)) {
      let ch = by.get(key)
      // (the formula's cell is written as it was: it is a change all the same, of what its formula fills)
      // (not typed: from now on an ordinary formula of its cell, which shows one value)
      if (!ch) cells.push((ch = { key, prev: getEntry(d, Math.floor(key / MAX_COL), key % MAX_COL), prevF: d.formulas.get(key), next: getEntry(d, Math.floor(key / MAX_COL), key % MAX_COL), nextF: d.formulas.get(key), prevD: false, nextD: false }))
      ch.prevA ??= rg
    }
  }

  private applyRaw(d: SheetData, cells: CellChange[], which: 'prev' | 'next') {
    for (const ch of cells) {
      const r = Math.floor(ch.key / MAX_COL)
      const c = ch.key % MAX_COL
      setEntry(d, r, c, which === 'prev' ? ch.prev : ch.next)
      const f = which === 'prev' ? ch.prevF : ch.nextF
      if (f) d.formulas.set(ch.key, f)
      else d.formulas.delete(ch.key)
      applyXtra(d, ch, which)
      if (ch.prevA || ch.nextA) {
        const rg = which === 'prev' ? ch.prevA : ch.nextA
        if (rg) d.arrays.set(ch.key, rg)
        else d.arrays.delete(ch.key)
      }
      d.edited.add(ch.key)
      if (ch.prevF || ch.nextF) this.formulaTouched = true
    }
  }

  /** what the last save said of comments too long for Excel (a host may save after every change: said once) */
  private saidLong?: string

  /** says on an action's result what circular references it left without a value (see `XlsxEditResult.circular`) */
  tellCircles(res: XlsxEditResult | null) {
    const found = this.wb.calc.takeCircles()
    if (!res) return
    const stale = [...this.wb.sheetsData].flatMap(([sheet, d]) => staleDataTables(d).map((key) => ({ sheet, r: Math.floor(key / MAX_COL), c: key % MAX_COL })))
    if (stale.length) res.staleTables = stale
    for (const [name, cells] of Object.entries(found) as ['circular' | 'uncomputed', { sheet: number; key: number }[] | undefined][]) {
      if (cells) res[name] = cells.map(({ sheet, key }) => ({ sheet, r: Math.floor(key / MAX_COL), c: key % MAX_COL }))
    }
  }

  /**
   * Sets (null: deletes) comment `id`, as a step of Undo (see `CommentStore.put`). `join`: a reply to a resolved thread,
   * made after the step that opened it again, and one step with it. Null when nothing changed.
   */
  setComment(id: string, c: DocComment | null, kept?: boolean, join?: boolean): XlsxEditResult | null {
    const store = this.wb.comments
    const key = store.key(id)
    const before = store.get(key) ?? null
    // (the replies a deleted thread takes with it are part of the step: they come back with it)
    const replies = c === null && before && !before.parent ? store.list().filter((x) => x.parent === key) : []
    store.put(id, c, kept)
    const after = store.get(key) ?? null
    if (before === after) return null
    const one = (after ?? before)!
    const at = (one.parent ? store.get(one.parent) : one)?.at
    const on = at && 'sheet' in at ? at : undefined
    const sheet = Math.max(0, on ? this.wb.sheets.findIndex((s) => s.path === on.sheet) : 0)
    const range = { r0: on?.r ?? 0, c0: on?.c ?? 0, r1: on?.r ?? 0, c1: on?.c ?? 0 }
    const top = this.undoStack.at(-1)
    const joins = join && top?.comment && top.cm!.after[0][0] === one.parent ? top.step : undefined
    this.newStep({ sheet, cells: [], range, cm: { before: [[key, before], ...replies.map((r): [string, DocComment] => [r.id, r])], after: [[key, after], ...replies.map((r): [string, null] => [r.id, null])] }, comment: true, ...(joins !== undefined ? { joins } : {}) })
    return { sheet, range, step: this.steps, recalc: [] }
  }

  /** how many number formats a file of the cells had before the edit being made (see `countFormats`) */
  private hadFormats?: number
  /** the last save had more of them than Excel reads, and said so (a host may save after every change) */
  private savedOver = false

  /** how many number formats a file of the cells in memory has (a save counts those of all sheets) */
  private usedFormats(): number {
    const used = new Set<number>()
    for (const d of this.wb.sheetsData.values()) {
      for (const row of d.rows) if (row) for (let k = 3; k < row.length; k += 4) used.add(row[k] as number)
      for (const a of d.rowAttrs.values()) if (a.x?.s) used.add(Number(a.x.s))
      for (const c of d.colInfo) if (c.x?.style) used.add(Number(c.x.style))
    }
    return this.styleEd!.fileFormats(used)
  }

  /**
   * An edit is about to give cells a number format, or to put back what they had: how many there are before it. All
   * cells are read, so only then (what is typed brings no format), and only where the list is long enough to matter.
   */
  private countFormats() {
    if (this.hadFormats === undefined && this.styleEd) this.hadFormats = this.styleEd.listedFormats < MAX_NUMBER_FORMATS ? 0 : this.usedFormats()
  }

  /**
   * The edit is made: says that the cells have more number formats than Excel reads when they had not before it, and
   * returns whether it did. Of a file that came with more, the save says it. `quiet`: the edit is not this reader's, or was refused.
   */
  tellFormats(quiet = false): boolean {
    const had = this.hadFormats
    this.hadFormats = undefined
    if (quiet || had === undefined || had > MAX_NUMBER_FORMATS || this.styleEd!.listedFormats <= MAX_NUMBER_FORMATS) return false
    const n = this.usedFormats()
    if (n > MAX_NUMBER_FORMATS) this.onWarning?.(tooManyFormats(n))
    return n > MAX_NUMBER_FORMATS
  }

  /** a new step of Undo: what could be redone goes, and the oldest step past the last 200 */
  private newStep(ch: Change): boolean {
    const sized = this.unmeasure(ch)
    ch.step = ++this.steps
    // (the list goes on filling while the action computes; only a room rolls a change back)
    if (this.wb.calc.shared) ch.circles = this.wb.calc.computed
    this.undoStack.push(ch)
    if (!this.keeping) this.dropOldest()
    this.redoStack = []
    return sized
  }

  private dropOldest() {
    while (this.undoStack.length > 200) {
      let gone = this.undoStack.shift()!
      // (cells cut go with their paste: taken back alone, it would leave them nowhere. So do operations made as one)
      while (gone.step !== undefined && (this.undoStack[0]?.with === gone.step || this.undoStack[0]?.joins === gone.step)) gone = this.undoStack.shift()!
    }
  }

  /** what is made in several steps and taken back where one is refused is being made: the oldest steps go once it is done */
  private keeping = false

  private async keepSteps<T>(make: () => Promise<T>): Promise<T> {
    const outer = this.keeping
    this.keeping = true
    try {
      return await make()
    } finally {
      this.keeping = outer
      if (!outer) this.dropOldest()
    }
  }

  /**
   * A height the file gives a row without `customHeight` is the one a program measured for what the row held
   * (`RowAttrs.auto`: LibreOffice gives every row one). It holds as long as that does: a step that changes what a cell
   * asks its row's height for (`rowfit.ts`), by its text, its format, the width of its column, a merge made or taken
   * apart or a column deleted, takes it away. Every step passes here, whatever the command: the row is then as high as
   * its cells need, on screen, on paper and in the saved file, which says no height; Undo puts it back with the step.
   * For a column width, the rows looked at are those that say such a height (not in a sheet read by pages: its rows are
   * not all here, so they keep theirs). True when a row is then shown at another height than before.
   */
  private unmeasure(ch: Change): boolean {
    const d = this.wb.sheetsData.get(ch.sheet)
    if (!d?.rowAttrs.size) return false
    if (ch.full) return this.unmeasureColumns(d, ch)
    const rows = new Set<number>()
    const measured = (r: number) => !rows.has(r) && !!d.rowAttrs.get(r)?.auto
    const merged = mergeAt(d.merges)
    for (const c of ch.cells) {
      const r = Math.floor(c.key / MAX_COL)
      const col = c.key % MAX_COL
      if (measured(r) && this.asksOfRow(d, merged(r, col), c.prev, c.prev?.[2], c.prevF) !== this.asksOfRow(d, merged(r, col), c.next, c.next?.[2], c.nextF)) rows.add(r)
    }
    const x = ch.restyle
    for (let i = 0; x && i < x.keys.length; i++) {
      const r = Math.floor(x.keys[i] / MAX_COL)
      if (!measured(r)) continue
      const col = x.keys[i] % MAX_COL
      const e = getEntry(d, r, col)
      const f = d.formulas.get(x.keys[i])
      const m = merged(r, col)
      // (-1: there was no cell, so nothing but the default font was asked for)
      if (this.asksOfRow(d, m, e, Math.max(0, x.before[i]), f) !== this.asksOfRow(d, m, e, x.after[i], f)) rows.add(r)
    }
    // (cells sorted into another row)
    for (let i = 0; ch.sort && i < ch.sort.order.length; i++) {
      const r = ch.range.r0 + i
      const from = ch.range.r0 + ch.sort.order[i]
      if (from !== r && measured(r) && (this.rowAsks(d, d, r, ch.range.c0, ch.range.c1, merged) || this.rowAsks(d, d, from, ch.range.c0, ch.range.c1, merged))) rows.add(r)
    }
    // A cell that goes into a merge, or comes out of one, asks otherwise for its wrapped text: whatever the merge then
    // clears of it
    for (const m of [...(ch.lay?.merges?.gone ?? []), ...(ch.lay?.merges?.made ?? [])]) {
      // (a merge of a whole column is over more rows than the sheet says anything of)
      const over = m.r1 - m.r0 < d.rowAttrs.size ? Array.from({ length: m.r1 - m.r0 + 1 }, (_, i) => m.r0 + i) : [...d.rowAttrs.keys()].filter((r) => r >= m.r0 && r <= m.r1)
      for (const r of over) if (measured(r) && this.rowAsks(d, d, r, m.c0, m.c1, NO_MERGE, true)) rows.add(r)
    }
    for (const r of this.widthRows(d, ch.lay?.cols, merged)) rows.add(r)
    return this.dropHeights(d, ch, rows)
  }

  /**
   * `unmeasure` for columns deleted or put in, which the step holds as the sheet before and after: the rows that lose a
   * cell asking for height, and those of merged cells made narrower or wider. (Rows deleted or put in take their cells
   * with them.)
   */
  private unmeasureColumns(d: SheetData, ch: Change): boolean {
    const ref = ch.ref
    if (ref?.kind !== 'shift' || ref.shift.axis !== 'col' || d.pages) return false
    const { at, delta } = ref.shift
    const before = ch.full!.before
    const was = mergeAt(before.merges)
    const rows = new Set<number>()
    if (delta < 0) for (const [r, a] of d.rowAttrs) if (a.auto && this.rowAsks(d, before, r, at, at - delta - 1, was, true)) rows.add(r)
    for (const m of before.merges) {
      if (m.c1 < at || m.c0 >= at + Math.max(1, -delta) || (delta > 0 && m.c0 >= at)) continue
      for (let r = m.r0; r <= m.r1 && r - m.r0 < MAX_MERGE_ROWS; r++) if (d.rowAttrs.get(r)?.auto && this.rowAsks(d, before, r, m.c0, m.c0, NO_MERGE, true)) rows.add(r)
    }
    // (Redo puts the sheet back as it was after)
    for (const r of rows) {
      const a = ch.full!.after.rowAttrs.get(r)
      if (!a?.auto) continue
      const { ht: _, auto: __, ...rest } = a
      if (rowSays(rest)) ch.full!.after.rowAttrs.set(r, rest)
      else ch.full!.after.rowAttrs.delete(r)
    }
    return this.dropHeights(d, { ...ch }, rows)
  }

  /** the rows with a measured height that have a wrapped or turned cell in a column whose width `cols` changes */
  private widthRows(d: SheetData, cols: NonNullable<Change['lay']>['cols'], merged = mergeAt(d.merges)): number[] {
    // (a column hidden or shown again is as wide as it was)
    const changed = (cols ?? []).filter((c) => {
      const [was, is] = [c.before?.w ?? d.defaultColW, c.after?.w ?? d.defaultColW]
      return was !== is && was > 0 && is > 0
    })
    if (!changed.length || d.pages || !this.wb.styles.xfs.some((x) => x.css.whiteSpace || x.css.textRotate)) return []
    const out: number[] = []
    for (const [r, a] of d.rowAttrs) if (a.auto && changed.some((c) => this.rowAsks(d, d, r, c.min, c.max, merged, true))) out.push(r)
    return out
  }

  /**
   * whether a cell of row `r` of `of` (the sheet, or what it was) in the columns c0 to c1 asks the row for a height;
   * `text`: for its text, not only its font
   */
  private rowAsks(d: SheetData, of: Pick<SheetData, 'rows' | 'formulas'>, r: number, c0: number, c1: number, merged: MergeAt, text = false): boolean {
    const row = of.rows[r] as SheetData['rows'][number]
    for (let k = row ? colAt(row, c0) : 0; row && k < row.length && (row[k] as number) <= c1; k += 4) {
      const c = row[k] as number
      const asks = this.asksOfRow(d, merged(r, c), [row[k + 1] as number, row[k + 2], row[k + 3] as number], row[k + 3] as number, of.formulas.get(r * MAX_COL + c))
      if (text ? asks.includes('|') : asks) return true
    }
    return false
  }

  /**
   * What a cell of the merged cell `merge` (when in one), holding `e` or the formula `f` in format `st`, asks of its
   * row's height, as `rowfit.ts` reads it: '' for nothing. Two answers alike ask for the same height; one asked for the
   * cell's text has a '|' in it.
   */
  private asksOfRow(d: SheetData, merge: Merge | undefined, e: Entry | null | undefined, st = 0, f?: string): string {
    const xfs = this.wb.styles.xfs
    const xf = xfs[st] ?? xfs[0]
    const font = fontRowHeight((xf.fontPt * 4) / 3, ((xfs[0]?.fontPt ?? 11) * 4) / 3)
    const filled = !!f || (!!e && e[0] !== T_EMPTY && e[1] !== '')
    const fit = filled ? cellFit(xf.css, e?.[0] === T_NUM || e?.[0] === T_DATE ? 1 : 0, 'x') : undefined
    if (!fit || !cellAsks(fit, merge, d.customRowH)) return font ? String(font) : ''
    const { whiteSpace, textRotate, fontSize, fontFamily, fontWeight, fontStyle, paddingLeft, paddingRight } = xf.css
    return `${font}|${JSON.stringify([whiteSpace, textRotate, fontSize, fontFamily, fontWeight, fontStyle, paddingLeft, paddingRight, f ?? e?.[1]])}`
  }

  /** takes the measured height of `rows` away, as part of the step `ch`; true when one of them is shown at another height */
  private dropHeights(d: SheetData, ch: Change, rows: Iterable<number>): boolean {
    let said: Map<number, NonNullable<NonNullable<Change['lay']>['rows']>[number]> | undefined
    const added: NonNullable<NonNullable<Change['lay']>['rows']> = []
    let sized = false
    for (const r of rows) {
      const a = d.rowAttrs.get(r)
      if (!a?.auto) continue
      const { ht, auto: _, ...rest } = a
      const after = rowSays(rest) ? rest : null
      d.keepRow(r, rest)
      d.dirtyRows.add(r)
      if (ht !== undefined && !d.rowHidden(r, a) && Math.round((ht * 4) / 3) !== d.defaultRowH) sized = true
      said ??= new Map(ch.lay?.rows?.map((x) => [x.r, x]))
      const had = said.get(r)
      if (had) had.after = after && { ...after }
      else added.push({ r, before: { ...a }, after: after && { ...after } })
    }
    if (added.length) ch.lay = { ...ch.lay, rows: [...(ch.lay?.rows ?? []), ...added] }
    return sized
  }

  /** gives rows their heights as a part of the step `joins`, as `widen` gives columns their widths */
  private heighten(sheet: number, d: SheetData, rows: [number, number, number][], joins: number | string) {
    const at = this.undoStack.findIndex((x) => x.step === joins)
    const step = this.undoStack[at]
    if (!step || step.sheet !== sheet || step.full) return
    const since = [...this.undoStack.slice(at + 1), ...this.redoStack].filter((x) => x.sheet === sheet)
    if (since.some((x) => x.full)) return
    const taken = new Set(since.flatMap((x) => x.lay?.rows?.map((w) => w.r) ?? []))
    const before = layoutState(d)
    for (const [r0, r1, px] of rows) for (let r = r0; r <= r1; r++) if (!taken.has(r)) setRowHeight(d, r, r, px)
    const high = layoutDelta(before, layoutState(d))?.rows
    if (!high) return
    // (a row the step changed already, its measured height taken away, goes back to what it was before all of it)
    const said = new Map(step.lay?.rows?.map((w) => [w.r, w]))
    for (const w of high) said.set(w.r, { ...(said.get(w.r) ?? w), after: w.after })
    step.lay = { ...step.lay, rows: [...said.values()] }
  }

  /**
   * Widens columns as a part of the step `joins`, which stays where it is among the others, and leaves what can be
   * redone. Nothing is widened when that step is not there (undone, or older than the history), nor when columns or
   * rows were put in or taken out since (those meant are others by now); a width set since is left alone.
   */
  private widen(sheet: number, d: SheetData, cols: { c: number; px: number }[], joins: number | string) {
    const at = this.undoStack.findIndex((x) => x.step === joins)
    const step = this.undoStack[at]
    if (!step || step.sheet !== sheet || step.full) return
    const since = [...this.undoStack.slice(at + 1), ...this.redoStack].filter((x) => x.sheet === sheet)
    if (since.some((x) => x.full)) return
    const before = layoutState(d)
    for (const { c, px } of cols) if (!since.some((x) => x.lay?.cols?.some((w) => w.min <= c && c <= w.max))) setColWidth(d, c, c, px)
    const wide = layoutDelta(before, layoutState(d))
    if (wide?.cols) {
      step.lay = { ...step.lay, cols: [...(step.lay?.cols ?? []), ...wide.cols] }
      this.dropHeights(d, step, this.widthRows(d, wide.cols))
    }
  }

  // ---------------------------------------------------------------- the links of cells (see `cellholds.ts`)

  /** the links of `sheet` as they are now; undefined when it has none, and none is `wanted` (what follows its rows is not read for that) */
  private async sheetLinks(sheet: number, wanted = false): Promise<SheetLinks | undefined> {
    const info = this.wb.sheets[sheet]
    const has = wanted || this.sheet(sheet).links.length || this.wb.followLog.some((c) => c.kind === 'sections' && c.edits.some((e) => e.path === info.path && e.name === 'hyperlinks'))
    return has ? new SheetLinks(this.tailEntry(info, await this.tailOf(info.path))) : undefined
  }

  /**
   * A link over more cells than a link is split into (see `cellsOf`) goes or stays whole: an edit of `op` that would
   * part it is refused, before anything is changed. (Rows a sort moves within the link leave it on the same cells.)
   */
  private async denyLinkPart(sheet: number, d: SheetData, op: SheetOp) {
    if (this.unchecked) return
    const written = op.op === 'clear' ? op.range : op.op === 'fill' ? fillWritten(fillRange(d, op.range), op.dir, op.mode, op.src) : op.op === 'paste' && op.cells.some((row) => row.length) ? this.pasteArea(d, op) : undefined
    const areas = written ? rowsLeft(written, (op as { skip?: RowRuns }).skip ?? []) : []
    if (!areas.length && op.op !== 'sort') return
    for (const g of (await this.sheetLinks(sheet))?.large() ?? []) {
      const left = areas.reduce((parts, a) => parts.flatMap((p) => outside(p, a)), [g])
      const part = op.op === 'sort' ? outside(g, op.range)[0] !== g && (op.range.r0 < g.r0 || op.range.r1 > g.r1) : left.length > 0 && left[0] !== g
      if (part) throw new Error(LINK_PART)
    }
  }

  /** what the `<hyperlink>`s of `sheet` say, as content */
  private async linkReader(sheet: number): Promise<(node: RNode | undefined) => LinkHeld | null> {
    const rels = await this.wb.pkg.rels(this.wb.sheets[sheet].path).catch(() => undefined)
    return (node) => {
      if (!node) return null
      const rid = getAttr(node, 'id', true)
      const rel = rid ? rels?.get(rid) : undefined
      return readLink({ to: rel?.external ? rel.target : undefined, at: getAttr(node, 'location'), tip: getAttr(node, 'tooltip'), show: getAttr(node, 'display') })
    }
  }

  /** gives the cells of `links` their links, as a part of the change `ch` of `sheet`; `own`: one that is about links (see `Change.entries`) */
  private async relink(sheet: number, ch: Change, links: LinkChange[], own = false) {
    if (!links.length) return
    const info = this.wb.sheets[sheet]
    const tail = await this.tailOf(info.path)
    const prefix = prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(tail)?.[1] ?? '')
    const root = await this.rootOf(info.path)
    const r = [...root].find(([p, uri]) => p && RELATIONSHIPS.includes(uri))?.[0]
    const rp = relsPathFor(info.path)
    const rels = () => (this.wb.pkg.has(rp) ? this.wb.pkg.text(rp) : Promise.resolve(''))
    const before = await rels()
    const ids = await this.wb.pkg.addRels(info.path, HYPERLINK_REL, links.flatMap((l) => (l.next?.to ? [l.next.to] : [])), true, true)
    const sets = new Map<number, { link: LinkHeld; rel: string } | null>()
    for (const { key, next } of links) {
      const id = next?.to ? ids.get(next.to) : undefined
      const rel = id === undefined ? '' : `${r ? '' : ` xmlns:r="${RELATIONSHIPS[0]}"`} ${r ?? 'r'}:id="${escAttr(id)}"`
      sets.set(key, next && { link: next, rel })
    }
    const now = new SheetLinks(this.tailEntry(info, tail))
    if (own) ch.entries = now.size
    const edit = now.edit(sets, info.path, prefix)
    const after = await rels()
    ch.links = links
    if (!edit) return
    ch.relinked = { ref: { kind: 'sections', edits: [edit] }, parts: before === after ? [] : [{ path: rp, prev: before, next: after }] }
    if (before !== after) this.bookChanged = true
    this.follow(ch.relinked.ref)
  }

  private record(sheet: number, cells: CellChange[], range: Range, lay?: Change['lay'], restyle?: Change['restyle']): XlsxEditResult {
    const sized = this.newStep({ sheet, cells, range, lay, ...(restyle ? { restyle } : {}) })
    return { sheet, range, step: this.steps, recalc: this.lastRecalc, ...besides(range, restyle), layout: lay || sized ? this.layout(sheet) : undefined, ...(this.lastGrown ? { grown: this.lastGrown } : {}) }
  }

  /**
   * While several operations are made or taken back as one: another follows (`more`), so all formulas are computed once,
   * after the last of them (`owed`: they are to be).
   */
  private later?: { more: boolean; owed: boolean }

  /** computes the array formulas that a merge is in the way of now, or not any more, where no cell changed with it; the sheets that changed */
  private recalcMerged(): number[] {
    if (this.wb.calc.remerged) this.lastRecalc = [...new Set([...this.lastRecalc, ...this.wb.calc.recalc([])])]
    return this.lastRecalc
  }

  /** after rows/columns moved: rebuild the dependency graph and recompute every formula */
  private recalcAll(): number[] {
    this.wb.calc.invalidate()
    if (this.later) this.later.owed = this.later.more
    if (this.later?.more) return []
    const all: { sheet: number; key: number }[] = []
    for (const [sheet, d] of this.wb.sheetsData) for (const key of d.formulas.keys()) all.push({ sheet, key })
    return [...this.wb.calc.recalc([], all.sort(inOrder))]
  }

  /**
   * The values of the list cell (r, c) takes, for its dropdown (none: it has no list). What to type for a number is
   * what it shows where that reads as the number (a date, a percentage: the cell then shows it so too).
   */
  async listValues(sheet: number, r: number, c: number, signs?: ShownSigns): Promise<ListValues> {
    // (the cells that hold the values may be computed, and found by formulas reading any sheet)
    await this.ready()
    const l = await this.wb.listItems(sheet, r, c, LIST_VALUES_MAX, 'text', undefined, signs)
    if (!l) return { values: [], inputs: [] }
    const st = this.lockStyleAt(this.sheet(sheet), r, c)
    const input = (it: ListItem) => this.pickInput(it, st)
    return { values: l.items.map((i) => i.label ?? i.text), inputs: l.items.map(input), ...(l.capped ? { capped: true } : {}) }
  }

  /** what picking `it` in a cell of format `st` enters (`SetOptions.year` 0: a value of the file, not typing) */
  private pickInput(it: ListItem, st: number): string {
    if (it.num === undefined) return it.input
    const ctx = this.inputContext(st, { year: 0 })
    const iso = it.date && it.num > 0 && it.num < 2958466 ? new Date((it.num - 25569 + (ctx.date1904 ? 1462 : 0)) * 86400000).toISOString().slice(0, 10) : ''
    // (in a cell that shows percentages 1.5 would be read as 1.5%)
    const percent = isPercentFormat(ctx.fmt) ? percentText(it.num) : undefined
    return [it.text, iso, it.input, percent ?? ''].find((t) => {
      const { e, f } = parseInput(t, st, ctx)
      return f === undefined && e?.[0] === T_NUM && e[1] === it.num
    }) ?? percent ?? it.input
  }

  /**
   * The one way from typing to a list: `typedInput` and `refused` ask it, with the text as typed, before any reading of
   * it, so that no form that is read can get past a list. What cell (r, c) holds where the list decides that
   * (undefined: `input` is read as any typing is). It does where `input` (after an apostrophe: the text that follows)
   * is the shown text of a value of the list, by the list's comparison: of a value that is text, the cell takes the text
   * as typed, whatever it looks like ("0123", "50%" or "-10-20" of a list are no numbers and no sums); of a number or a
   * date, a plain number, percentage or amount is still the number typed, and anything else is that value, entered as
   * picking it enters it: the list says which day is meant, typing cannot. What is not typed (`year` 0: a value picked
   * from the list) takes the first of these only: a text picked stays text.
   */
  private async listSays(sheet: number, d: SheetData, r: number, c: number, input: string, st: number, ctx: InputContext, cache: ListCache): Promise<Parsed | undefined> {
    // (a formula is what it computes, as before there were sums to read; a Text cell keeps all that is typed)
    if (ctx.fmt === '@' || input === '' || isFormulaTyped(input) || validationAt(d.validations, r, c)?.a.type !== 'list') return undefined
    const quote = input[0] === "'" && ctx.year !== 0
    let text = quote ? input.slice(1) : input
    const signs = ctx.year !== 0 ? shownSigns(ctx.locale) : undefined
    let hit = await this.wb.listHit(sheet, r, c, text.trim(), LIST_CHECK_MAX, cache, signs)
    // (a value of the list may itself begin with an apostrophe, a stored "'90s": where nothing shows what follows one,
    // the input as typed is asked for, and it is that text as it stands)
    const whole = quote && !hit
    if (whole) hit = await this.wb.listHit(sheet, r, c, (text = input).trim(), LIST_CHECK_MAX, cache, signs)
    if (!hit) return undefined
    const { item, typed } = hit
    // (a value typed in the rule is what picking it enters)
    const kind = typed ? parseInput(item.input, 0, { fmt: '', date1904: ctx.date1904, year: 0 }) : undefined
    if (kind ? kind.e?.[0] === T_STR && kind.f === undefined : item.str) return { e: [T_STR, text, st], ...(quote && !whole ? { quote } : {}) }
    // (after an apostrophe it is text, never the number or date a value of the list is)
    if (quote || ctx.year === 0 || (kind ? kind.e?.[0] !== T_NUM : item.num === undefined) || readTyped(text.trim(), ctx.locale)) return undefined
    return parseInput(this.pickInput(item, st), st, this.inputContext(st, { year: 0 }))
  }

  /** `input` typed into cell (r, c): as its list says, where it does, else as `parseInput` reads it */
  private async typedInput(sheet: number, d: SheetData, r: number, c: number, input: string, st: number, ctx: InputContext, cache: ListCache): Promise<Parsed> {
    return (await this.listSays(sheet, d, r, c, input, st, ctx, cache)) ?? parseInput(input, st, ctx)
  }

  /**
   * The inputs of a shared edit, each with what it is read as here (`CellInput.read`), for every replica to apply alike:
   * with this machine's data and the format the cell has here.
   */
  async readInputs(sheet: number, inputs: CellInput[], opts: SetOptions): Promise<CellInput[]> {
    await this.ready()
    const d = this.sheet(sheet)
    await this.prepare(sheet, d, inputs)
    const lists = listCache()
    const out: CellInput[] = []
    for (const x of inputs) {
      // (read where it was typed: not read again)
      if (x.read !== undefined) {
        out.push(x)
        continue
      }
      const st = getEntry(d, x.r, x.c)?.[2] ?? this.lockStyleAt(d, x.r, x.c)
      const ctx = this.inputContext(st, opts, d)
      const p = written(x, st, ctx.fmt) ?? (await this.typedInput(sheet, d, x.r, x.c, x.input, st, ctx, lists))
      const { value, ...cell } = x
      // (a format is of a formula, or of the number that came with it: not of a text that reads as one)
      if (p.f === undefined && value === undefined) delete cell.fmt
      out.push({
        ...cell,
        ...reading(x.input, p, orderTyped(p.f, opts, this.wb.date1904)),
        ...(this.wb.styles.xfs[st]?.quote ? { unquote: true } : {}),
        // (a formula's format is that of the cells it reads here)
        ...(p.f !== undefined && x.fmt === undefined ? { fmt: this.formulaFormat(sheet, p.f, opts.locale) ?? '' } : {}),
        // (and that of what is no date of its column takes the place of the column's)
        ...(ctx.column && value === undefined && p.f === undefined && p.want ? { fmt: p.want } : {}),
      })
    }
    return out
  }

  /**
   * What cannot be typed of `inputs` (null: nothing is refused): the first formula over one of Excel's limits, else
   * the first input that is not a value of the list its cell takes, when that list says to stop the others (its error
   * alert is on, of the kind that stops), with the message the file has for it. Read as `setCells` reads them. The
   * lists let an empty input and a formula through (what a formula gives is not checked), and every input where the
   * list cannot be read, or is longer than is compared. The validations of the other kinds refuse nothing. `setCells`
   * does not ask: what a person types is asked about before (`SetOptions.validate`); a paste, a fill, a replace and
   * what collaborators send are not checked.
   */
  async refused(sheet: number, inputs: CellInput[], opts: SetOptions = {}): Promise<Refused | null> {
    const [long] = await this.tooLong(sheet, inputs)
    if (long) return { r: long.r, c: long.c, message: `${colName(long.c)}${long.r + 1}: ${CELL_TOO_LONG}` }
    if (opts.around) {
      // (a pasted text: the lists refuse nothing of a paste, unless it is asked for too)
      const no = await this.pastedBelow(sheet, inputs)
      if (no || !opts.validate) return no
    }
    // (first what Excel cannot read of a formula, and its limits: a file that holds such a one is one Excel repairs)
    const formulas = inputs.filter(({ input }) => maybeOver(input) || (input.length > 1 && /^\s*[=+\-@]/.test(input)))
    if (formulas.length) {
      await this.ready()
      const d = this.sheet(sheet)
      // (one typed over a selection is read once)
      const said = new Map<string, string | undefined>()
      for (const { r, c, input } of formulas) {
        const st = getEntry(d, r, c)?.[2] ?? this.lockStyleAt(d, r, c)
        const ctx = this.inputContext(st, opts)
        // (a cell formatted as Text takes a formula as the text it is)
        if (ctx.fmt === '@') continue
        if (!said.has(input)) said.set(input, (maybeOver(input) ? overExcelLimit(input, parseInput(input, st, ctx).f) : undefined) ?? faultOf(input, ctx.book!))
        const message = said.get(input)
        if (message) return { r, c, message }
      }
    }
    // (most sheets have no such list: nothing to wait for)
    const read = this.wb.sheetsData.get(sheet)
    if (read?.done && !read.validations.some(stops)) return null
    await this.ready()
    const d = this.sheet(sheet)
    // (cells that take the same list read it once: a value typed over a selection checks each of its cells)
    const lists = new Map<string, ListRead>()
    const hits = listCache()
    const signs = opts.year === 0 ? undefined : shownSigns(opts.locale)
    for (const { r, c, input } of inputs) {
      const v = validationAt(d.validations, r, c)
      if (!v || !stops(v) || input === '') continue
      // (every value of the cells, also two that show alike: either may be typed)
      const l = await this.wb.listItems(sheet, r, c, LIST_CHECK_MAX, 'value', lists, signs)
      if (!l || l.capped || (!l.typed && !l.items.length)) continue
      const st = getEntry(d, r, c)?.[2] ?? this.lockStyleAt(d, r, c)
      const ctx = this.inputContext(st, opts)
      const { e, f, quote } = parseInput(input, st, ctx)
      // (a formula as `=`, or a reference or a call, starts one is let through: what it gives is not checked. What the
      // list itself makes of the input is a value of the list.)
      if (!e || (f !== undefined && isFormulaTyped(input)) || (await this.listSays(sheet, d, r, c, input, st, ctx, hits))) continue
      const index = listIndex(l, signs)
      const text = fold(l, (quote ? input.slice(1) : input).trim())
      const shows = (quote ? index.plain : index.all).has(text) || (!quote && !!signs && index.labels.has(fold(l, spaced(input, signs).trim())))
      // (a number is a value of the list by what it is, or typed as a number that a value shows; what else was read as
      // one, a date or a time, by what it is alone. Text that was not typed now is taken by what a value shows.)
      // (a sum made of what starts with a sign is no value of the list)
      const ok =
        f !== undefined ? false : e[0] === T_NUM ? index.nums.has(e[1] as number) || (shows && (ctx.year === 0 || !!readTyped(text, opts.locale))) : shows || (e[0] === T_BOOL && index.upper.has(e[1] ? 'TRUE' : 'FALSE'))
      if (!ok) return { r, c, ...(v.a.errorTitle ? { title: v.a.errorTitle } : {}), message: v.a.error || LIST_REFUSED }
    }
    return null
  }

  /**
   * The inputs an edit would put over what a cell holds: longer than that, and longer than what the cell holds now (a
   * cell a file gave more than that stays editable downwards). (An operation from the room is applied as it is: it was
   * let through where it was made; `always`: also then, where each copy works out the cells itself.)
   */
  private async tooLong(sheet: number, inputs: CellInput[], always = false): Promise<CellInput[]> {
    if (this.unchecked && !always) return []
    const long = inputs.filter(({ input }) => {
      // (the apostrophe before a text is no part of it; a formula is not what the cell holds but what it gives)
      if (input.length <= MAX_CELL_TEXT + (input.startsWith("'") ? 1 : 0)) return false
      return !(input.startsWith('=') && typedFormula(input.slice(1)) !== undefined)
    })
    if (!long.length) return []
    await this.ready()
    const d = this.sheet(sheet)
    // (what the cells hold now, also in rows that stay in the file)
    await this.prepare(sheet, d, long)
    return long.filter(({ r, c, input }) => {
      const e = d.formulas.has(r * MAX_COL + c) ? null : getEntry(d, r, c)
      const held = e?.[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : e?.[0] === T_STR ? String(e[1]) : ''
      return input.length - (input.startsWith("'") ? 1 : 0) > held.length
    })
  }

  /** `refused` for the lines of a pasted text (`SetOptions.around`): the first cell `denyBelow` would refuse them for */
  private async pastedBelow(sheet: number, inputs: CellInput[]): Promise<Refused | null> {
    await this.ready()
    const d = this.sheet(sheet)
    if (this.unchecked || !inputs.length) return null
    const lines = new Set<number>()
    let first = Infinity
    let c0 = MAX_COL
    let c1 = 0
    for (const { r, c } of inputs) {
      lines.add(r)
      first = Math.min(first, r)
      c0 = Math.min(c0, c)
      c1 = Math.max(c1, c)
    }
    const r = await this.coveredBelow(d, lines, first, first + lines.size - 1, c0, c1)
    return r === undefined ? null : { r, c: c0, message: HIDDEN_BELOW }
  }

  /** `d`: its sheet, where the format of the cell may be of a column of dates (see `InputContext.column`) */
  private inputContext(st: number, opts: SetOptions, d?: SheetData): InputContext {
    const fmt = this.wb.styles.xfs[st]?.numFmt ?? ''
    return { fmt, ...(d && (d.form ?? this.wb.form) && (ofDateColumn(fmt) || /^h+:mm(:ss)?( AM\/PM)?$/i.test(fmt)) ? { column: true } : {}), date1904: this.wb.date1904, locale: opts.locale, year: opts.year ?? new Date().getFullYear(), book: this.wb.formulaBook() }
  }

  /** `opts.locale`: the BCP 47 tag the numbers among `inputs` were typed in (undefined: a decimal point; formulas are never read in it) */
  async setCells(sheet: number, inputs: CellInput[], opts: EnterOptions = {}): Promise<XlsxEditResult> {
    return this.withHeaders(() => this.enter(sheet, inputs, opts))
  }

  private tableNamed(name: string): TableInfo | undefined {
    return this.wb.tables.find((t) => t.name.toLowerCase() === name.toLowerCase())
  }

  /** the tables of `sheet` that have a header row */
  private headed(sheet: number): TableInfo[] {
    const on = this.wb.sheets[sheet]?.name
    return this.wb.tables.filter((t) => t.sheet === on && t.headers > 0)
  }

  /**
   * Whether the header row of a table is among the rows of `range`: rows that move there would leave the table over a
   * header that does not say its columns. A table cut and pasted can come to lie where a sort was, or is to be.
   */
  private headedIn(sheet: number, range: Range): boolean {
    return this.headed(sheet).some((t) => t.r0 >= range.r0 && t.r0 <= range.r1 && t.c0 <= range.c1 && t.c1 >= range.c0)
  }

  /** whether a cell of `sheet` is in the header row of a table (asked of many cells: the tables are looked up once) */
  private headerCells(sheet: number, moving: { t: TableInfo; to: Range }[] = []): (r: number, c: number) => boolean {
    const on = this.wb.sheets[sheet]?.name
    const gone = new Set(moving.map((m) => m.t.part))
    const came = moving.filter((m) => m.t.headers).map((m) => ({ ...m.t, ...m.to, sheet: on }))
    const tables = [...this.headed(sheet).filter((t) => !gone.has(t.part)), ...came]
    return (r, c) => tables.some((t) => r === t.r0 && c >= t.c0 && c <= t.c1)
  }

  /** the names of the columns of a table, in lower case */
  private columnsOf(table: string): Set<string> {
    return new Set(this.tableNamed(table)?.columns.map((c) => c.toLowerCase()))
  }

  /**
   * Every operation that writes cells goes through here: what it wrote into header rows of tables is made the names of
   * their columns (`keepHeaders`), in the same step of Undo.
   */
  private async withHeaders<T extends XlsxEditResult | null>(run: () => T | Promise<T>): Promise<T> {
    const res = await this.holding(async () => {
      const had = this.undoStack[this.undoStack.length - 1]
      const res = await run()
      const ch = this.undoStack[this.undoStack.length - 1]
      if (res && ch && ch !== had && ch.cells.length) await this.keepHeaders(ch, res)
      return res
    })
    return this.recompute(res)
  }

  /** what the header cell (r, c) names its column; `shown`: what the cells of its row show, by column */
  private headerText(d: SheetData, r: number, c: number, shown: Map<number, string>): string {
    // A text is the name as it is, whatever its format shows around it (or hides). A number, a date or a boolean is
    // named as it shows, and by its value where the format shows nothing.
    const f = d.formulas.get(r * MAX_COL + c)
    if (f !== undefined) return '=' + stripFunctionPrefixes(f)
    const e = getEntry(d, r, c)
    if (e?.[0] === T_STR) return String(e[1])
    if (e?.[0] === T_SST) return this.wb.sst[e[1] as number] ?? ''
    return shown.get(c) || (e && e[0] !== T_EMPTY ? String(e[1]) : '')
  }

  /**
   * A table's header cell and its column's name are one thing (a file where they differ is repaired on opening). The
   * header cells `ch` wrote hold text, not empty and unlike the others of their table, as Excel has it, and their
   * columns are called what they hold: in the table and in all that names them.
   */
  private async keepHeaders(ch: Change, res: XlsxEditResult, parts?: Set<string>): Promise<void> {
    const tables = this.headed(ch.sheet)
    if (!tables.length) return
    const d = this.sheet(ch.sheet)
    const written = new Map(ch.cells.map((c) => [c.key, c]))
    const fixes: CellChange[] = []
    const wrote: HeaderRename[] = []
    const named: [part: string, names: Map<number, string>][] = []
    let touched = false
    for (const t of tables) {
      // (a table that goes with a cut keeps the names of its columns while its header cells travel)
      if (ch.tables?.some((x) => x.part === t.part)) continue
      const at = (i: number) => t.r0 * MAX_COL + t.c0 + i
      // (all of them for a table whose part was put back: it may call a column what its cell no longer holds)
      const whole = !!t.part && !!parts?.has(t.part)
      const cols = t.columns.map((_, i) => i).filter((i) => whole || written.has(at(i)))
      if (!cols.length) continue
      touched = true
      const shown = new Map((await this.wb.block(ch.sheet, t.r0, t.r0 + 1)).rows[0]?.cells.map((c) => [c[0], c[1]]))
      const text = (i: number) => this.headerText(d, t.r0, t.c0 + i, shown)
      const names = headerNames(cols, text, t.columns)
      const changed = new Map<number, string>()
      for (const i of cols) {
        const name = names.get(i)!
        const key = at(i)
        const e = getEntry(d, t.r0, t.c0 + i)
        const f = d.formulas.get(key)
        if (!e || f !== undefined || (e[0] !== T_STR && e[0] !== T_SST) || text(i) !== name) fixes.push({ key, prev: e, prevF: f, next: [T_STR, name, e?.[2] ?? this.lockStyleAt(d, t.r0, t.c0 + i)], nextF: undefined })
        const was = t.columns[i]
        // (one that keeps its name, too: in a room it takes that name back from who renamed it meanwhile)
        wrote.push({ table: t.name, from: was, to: name, sheet: this.wb.sheets[ch.sheet].path, area: { r0: t.r0, c0: t.c0, r1: t.r1, c1: t.c1 } })
        if (name !== was) changed.set(i, name)
      }
      if (changed.size && t.part) named.push([t.part, changed])
    }
    if (!touched) return
    ch.renamed = wrote
    if (fixes.length) {
      this.apply(d, fixes, 'next')
      for (const fix of fixes) {
        const own = written.get(fix.key)
        if (own) Object.assign(own, { next: fix.next, nextF: undefined, nextD: false })
        else ch.cells.push(fix)
      }
      res.recalc = this.lastRecalc
    }
    const renames = wrote.filter((x) => x.from !== x.to)
    if (!renames.length) return
    const follow: Change = { sheet: ch.sheet, cells: [], range: ch.range }
    const before = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
    for (const [part, names] of named) addParts(follow, await renameTableColumns(this.wb.pkg, part, names))
    await this.followColumns(follow, renames, ch)
    await this.wb.loadNames()
    follow.book = { before, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
    ch.follow = follow
    this.bookChanged = true
    res.renamed = renames
    res.recalc = this.recalcAll()
  }

  /**
   * The formulas of cells after columns of tables were renamed or went (see `columnRenamer`), recorded on `ch`. Those
   * of cells `own` writes are recorded there, as what it wrote.
   */
  private renameInCells(ch: Change, renames: ColumnRename[], own: Change) {
    if (!renames.length) return
    const rename = columnRenamer(renames)
    const written = new Map(own.cells.map((c) => [c.key, c]))
    const others = new Map((ch.others ?? []).map((o) => [`${o.sheet},${o.key}`, o]))
    for (const [sheet, d] of this.wb.sheetsData) {
      const edits: [number, string, string][] = []
      for (const [key, f] of d.formulas) {
        const g = rename(f, f.includes('[') ? tableAt(this.wb, d, Math.floor(key / MAX_COL), key % MAX_COL) : undefined)
        if (g !== f) edits.push([key, f, g])
      }
      for (const [key, prev, next] of edits) {
        setFormula(d, key, next)
        this.formulaTouched = true
        const mine = sheet === own.sheet ? written.get(key) : undefined
        const other = others.get(`${sheet},${key}`)
        if (mine) mine.nextF = next
        else if (other) other.next = next
        // (a change that holds the sheet whole holds its own formulas)
        else if (!(own.full && sheet === own.sheet)) (ch.others ??= []).push({ sheet, key, prev, next })
      }
    }
  }

  /**
   * After the table of `op` took rows in at its end: every range over whole columns of it, in cells of any sheet, names,
   * charts, rules and what else names cells, ends where the table does now (see `growRanges`). Recorded on `ch`, as
   * `followColumns` does. Returns the cells whose formula is another one now.
   */
  private async growRefs(ch: Change, op: GrowOp): Promise<{ sheet: number; key: number }[]> {
    const out: { sheet: number; key: number }[] = []
    const written = new Map(ch.cells.map((c) => [c.key, c]))
    const others = new Map((ch.others ?? []).map((o) => [`${o.sheet},${o.key}`, o]))
    const row = String(op.from + 1)
    await this.allSheets()
    for (const [sheet, d] of this.wb.sheetsData) {
      expandShared(d)
      const name = this.wb.sheets[sheet].name
      const edits: [number, string, string][] = []
      for (const [key, f] of d.formulas) {
        if (!f.includes(row)) continue
        const g = growRanges(f, op, name, { r: Math.floor(key / MAX_COL), c: key % MAX_COL })
        if (g !== f) edits.push([key, f, g])
      }
      for (const [key, prev, next] of edits) {
        setFormula(d, key, next)
        this.formulaTouched = true
        out.push({ sheet, key })
        // (a change that holds the sheet whole holds its own formulas)
        if (sheet === ch.sheet && ch.full) continue
        const mine = sheet === ch.sheet ? written.get(key) : undefined
        const other = others.get(`${sheet},${key}`)
        if (mine) {
          mine.nextF = next
          if (mine.next?.[1] === '=' + prev) mine.next = [T_STR, '=' + next, mine.next[2]]
        } else if (other) other.next = next
        else (ch.others ??= []).push({ sheet, key, prev, next })
      }
      const after = mapValidations(d.validations, (f) => growRanges(f, op, name, undefined, true))
      if (after.every((v, i) => v === d.validations[i])) continue
      if (!(sheet === ch.sheet && ch.full)) {
        const had = ch.rules?.find((v) => v.sheet === sheet)
        if (had) had.after = after
        else (ch.rules ??= []).push({ sheet, byRule: true, before: d.validations, after })
      }
      setValidations(d, after)
    }
    const t: Transform = { kind: 'grow', op }
    const { parts } = await followParts(this.wb.pkg, t, this.wb.sheets, this.wb.mainPath)
    addParts(ch, parts)
    const sections = await followChange(await this.tailsOf(), t, async () => undefined)
    this.addSections(ch, sections)
    if (parts.length) this.bookChanged = true
    if (ch.grown && (parts.length || sections.length)) ch.grown.refs = true
    // (the names formulas go by are those of the part as it is now)
    if (parts.some((p) => p.path === this.wb.mainPath)) await this.wb.loadNames()
    return out
  }

  /** everything that names columns of tables, after they were renamed or went: recorded on `ch` */
  private async followColumns(ch: Change, renames: ColumnRename[], own = ch): Promise<void> {
    this.renameInCells(ch, renames, own)
    const t: Transform = { kind: 'columns', renames }
    addParts(ch, (await followParts(this.wb.pkg, t, this.wb.sheets, this.wb.mainPath)).parts)
    const rename = columnRenamer(renames)
    for (const [sheet, d] of this.wb.sheetsData) {
      const after = mapValidations(d.validations, (f) => rename(f))
      if (after.every((v, i) => v === d.validations[i])) continue
      const had = ch.rules?.find((v) => v.sheet === sheet)
      if (had) had.after = after
      else (ch.rules ??= []).push({ sheet, before: d.validations, after })
      setValidations(d, after)
    }
    this.addSections(ch, await followChange(await this.tailsOf(), t, async () => undefined))
  }

  /**
   * The tables filled from outside on `sheets` say what they are after `ch` (see `fitQueryTables`), recorded on it: asked
   * once all else of it is done. `before`: the names and tables as they were. True: something of them changed.
   */
  private async fitTables(ch: Change, before: BookState, sheets: number[]): Promise<boolean> {
    const on = [...new Set(sheets)].map((i) => this.wb.sheets[i]).filter((s) => s && this.wb.tables.some((t) => t.bound && t.sheet === s.name))
    const edits = on.length ? await fitQueryTables(this.wb.pkg, this.wb.mainPath, on, { tables: before.tables, parts: ch.parts ?? [] }) : []
    if (!edits.length) return false
    addParts(ch, edits)
    this.bookChanged = true
    await this.wb.loadNames()
    ch.book = { before: ch.book?.before ?? before, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
    return true
  }

  private addSections(ch: Change, edits: SectionEdit[]) {
    if (!edits.length) return
    if (ch.sections) this.unfollow(ch.sections)
    ch.sections = { kind: 'sections', edits: [...(ch.sections?.edits ?? []), ...edits] }
    this.follow(ch.sections)
  }

  /** the height the largest font of a row's cells needs (0: no more than any row has) */
  private fontHeight(d: SheetData, r: number): number {
    const xfs = this.wb.styles.xfs
    const row = d.rows[r] ?? []
    let pt = 0
    for (let k = 0; k < row.length; k += 4) pt = Math.max(pt, xfs[row[k + 3] as number]?.fontPt ?? 0)
    return fontRowHeight((pt * 4) / 3, ((xfs[0]?.fontPt ?? 11) * 4) / 3)
  }

  /** `setCells`; the cells of `asText` take their input as the text it is, not as typing */
  /** `unlink`: cells cleared, which lose their links, also those without a value (`range` of them: the step's, without inputs) */
  /** `moved`: the cells among `inputs` that take, instead of an input, what another cell holds (both by their keys): see `take` */
  private async enter(sheet: number, inputs: CellInput[], opts: EnterOptions, asText?: Set<number>, unlink?: { range: Range; areas: Range[] }, runs?: Map<number, { text: string; is: string }>, moved?: Map<number, number>, unbox?: Set<number>): Promise<XlsxEditResult> {
    await this.ready()
    const d = this.sheet(sheet)
    const [long] = await this.tooLong(sheet, inputs)
    if (long) throw new Error(`${colName(long.c)}${long.r + 1}: ${CELL_TOO_LONG}`)
    if (d.protection) for (const { r, c } of inputs) this.denyLocked(d, { r0: r, c0: c, r1: r, c1: c })
    if (!this.asked.has(inputs)) this.denyCut(sheet, d, { kind: 'cells', cells: inputs })
    await this.prepare(sheet, d, inputs)
    // (first: a link that may not be parted refuses the whole edit)
    const links = await this.typedLinks(sheet, moved ? inputs.filter(({ r, c }) => !moved.has(r * MAX_COL + c)) : inputs, unlink?.areas)
    const fresh = new Set(links.flatMap((l) => (l.next && !l.prev ? [l.key] : [])))
    if (moved) links.push(...(await this.takenLinks(sheet, moved)))
    const changes: CellChange[] = []
    const range = { r0: Infinity, c0: Infinity, r1: -1, c1: -1 }
    const around = (r: number, c: number) => {
      range.r0 = Math.min(range.r0, r)
      range.c0 = Math.min(range.c0, c)
      range.r1 = Math.max(range.r1, r)
      range.c1 = Math.max(range.c1, c)
    }
    // text with line breaks: the cell wraps and its row grows to show every line (as Excel does)
    const xfs = this.wb.styles.xfs
    let ed: StyleEditor | undefined
    let rowsBefore: LayoutState['rowAttrs']
    /** what the fonts of a row need, once one of its cells is given several lines */
    const fonts = new Map<number, number>()
    const lists = listCache()
    const isHeader = this.headerCells(sheet)
    let dayFirst: boolean | undefined
    for (const x of inputs) {
      const { r, c, fmt } = x
      let input = x.input
      const key = r * MAX_COL + c
      const prev = getEntry(d, r, c)
      // (a cell typed into an empty place takes the format of its row, else of its column)
      const st = prev?.[2] ?? this.lockStyleAt(d, r, c)
      const from = moved?.get(key)
      if (from !== undefined) {
        changes.push(this.take(d, key, from, (ed ??= await this.styles()).borderedAs(getEntry(d, Math.floor(from / MAX_COL), from % MAX_COL)?.[2] ?? 0, st)))
        around(r, c)
        continue
      }
      // a shared edit says what its inputs were read as; one that does not is read as before there were more forms
      const carried = !!opts.given && x.read !== undefined
      let p: Parsed
      // (a table's header is a name: what is typed there is text, whatever it looks like)
      if (input !== '' && input[0] !== "'" && isHeader(r, c)) p = { e: [T_STR, input, st] }
      else if (asText?.has(key) && input !== '') p = { e: [T_STR, input, st], quote: true }
      else if (carried) {
        p = readInput(input, x.read, st, xfs[st]?.numFmt ?? '', this.wb.formulaBook())
        // (a number that came with its format: the cell gets it, whatever format it has here)
        if (p.e?.[0] === T_NUM && typeof fmt === 'string' && fmt && fmt.length <= 255) p.want = fmt
      }
      else if (!opts.given && written(x, st, xfs[st]?.numFmt ?? '')) p = written(x, st, xfs[st]?.numFmt ?? '')!
      else {
        const ctx = this.inputContext(st, opts.given ? { ...opts, year: 0 } : opts, opts.given ? undefined : d)
        // (a replacement and an older version's edit are read as before: no list is asked)
        p = opts.given || asText ? parseInput(input, st, ctx) : await this.typedInput(sheet, d, r, c, input, st, ctx, lists)
      }
      const { e, f, want: typed, quote } = p
      if (f !== undefined) dayFirst ??= !opts.given ? orderTyped(f, opts, this.wb.date1904) : carried && (x.read![1] === 'day' || x.read![1] === 'month') ? x.read![1] === 'day' : undefined
      // (the text a formula or a quoted input is entered as: a line break in it wraps the cell)
      if (quote && e) input = String(e[1])
      // a formula typed into a cell without a format shows as what it computes: a date, or as the cell it is (as resolved
      // where it was typed, when the input says)
      const want = typed ?? (e && f && !/[^\s]/.test((xfs[st]?.numFmt ?? '').replace(/^general$/i, '')) ? (fmt !== undefined ? fmt || undefined : this.formulaFormat(sheet, f, opts.given ? undefined : opts.locale)) : undefined)
      if (e && want) e[2] = (ed ??= await this.styles()).derive(st, { numFmt: want })
      // the mark of text typed after an apostrophe goes on the cell, and goes when something else is entered (an edit of
      // an older version leaves it, as that version does)
      if (e && e[0] !== T_EMPTY && (!opts.given || carried) && !!quote !== !!xfs[st]?.quote) e[2] = (ed ??= await this.styles()).quoted(e[2], !!quote)
      if (e && e[0] === T_STR && !f && input.includes('\n')) {
        if (!xfs[st]?.wrap) e[2] = (ed ??= await this.styles()).derive(e[2], { wrap: true })
        const a = d.rowAttrs.get(r)
        // A row without a height of its own follows its lines by itself (`rowfit.ts`). Where the sheet's default height
        // was set by hand no row is fitted to them: there the row is given the height.
        // (a row without a height is as high as its largest font needs, and none is given one that would cut it)
        const font = fonts.get(r) ?? this.fontHeight(d, r)
        fonts.set(r, font)
        const now = a?.ht !== undefined ? Math.round((a.ht * 4) / 3) : Math.max(d.defaultRowH, font)
        const need = input.split('\n').length * Math.max(d.defaultRowH, Math.round((xfs[st]?.fontPt ?? 11) * 1.6 + 2))
        if (d.customRowH && need > now && !d.rowHidden(r, a) && !d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1)) {
          rowsBefore ??= layoutState(d).rowAttrs
          setRowHeight(d, r, r, Math.max(need, font))
        }
      }
      // (a checkbox taken away by Delete)
      if (e && unbox?.has(key)) e[2] = (ed ??= await this.styles()).derive(e[2], { checkbox: false })
      // (a cell that gets its first link looks like one)
      if (e && fresh.has(key)) e[2] = (ed ??= await this.styles()).derive(e[2], LINK_LOOK)
      const had = d.xtra.size ? d.xtra.get(key) : undefined
      // (what is typed has the decimal mark of the text file, also where the same number had the other one)
      // (the parts of a rich text replaced in go with the text they were made for, and with no other)
      const rich = runs?.get(key)
      const made = rich && !f && e?.[0] === T_STR && e[1] === rich.text ? { t: T_STR, v: e[1], is: rich.is } : undefined
      changes.push({ key, prev, prevF: d.formulas.get(key), next: e, nextF: f, ...(had?.mark || made ? { x: { prev: had, ...(made ? { next: made } : {}) } } : {}) })
      around(r, c)
    }
    // The first formula with such a date says how the workbook reads them. Where another is there, it is computed by the
    // order the workbook has, which stays: also one of the file, and one being typed over (its dates are somebody's).
    if (dayFirst === this.wb.dayFirst || (dayFirst !== undefined && (await this.datesOpen()))) dayFirst = undefined
    this.wb.dayFirst = dayFirst ?? this.wb.dayFirst
    // (the new formats are read first: what a cell holds may go by its format)
    const styles = ed ? this.restyled(ed, xfs.length) : undefined
    this.apply(d, changes, 'next')
    const res = this.record(sheet, changes, inputs.length || !unlink ? range : unlink.range, rowsBefore && layoutDelta({ rowAttrs: rowsBefore }, { rowAttrs: layoutState(d).rowAttrs }))
    const ch = this.undoStack[this.undoStack.length - 1]
    ch.dayFirst = dayFirst
    await this.relink(sheet, ch, links, fresh.size > 0)
    if (styles?.length) res.styles = styles
    return res
  }

  /** cell `key` takes all that cell `from` holds, in the format `st`; its formula reads the cells it read */
  private take(d: SheetData, key: number, from: number, st: number): CellChange {
    const at = (k: number) => getEntry(d, Math.floor(k / MAX_COL), k % MAX_COL)
    const e = at(from)
    const f = d.formulas.get(from)
    const next: Entry | null = f !== undefined ? [T_STR, '=' + f, st] : e && [e[0], e[1], st]
    const ch: CellChange = { key, prev: at(key), prevF: d.formulas.get(key), next, nextF: f, ...(f !== undefined ? { nextD: d.dynamic.has(from) } : {}) }
    putCell(this.wb, d, ch, takeCell(this.wb, d, from, e, f))
    return ch
  }

  /** the links that go with what cells take from others (see `enter`): one whose value has none keeps its own */
  private async takenLinks(sheet: number, moved: Map<number, number>): Promise<LinkChange[]> {
    const links = await this.sheetLinks(sheet)
    if (!links) return []
    const read = await this.linkReader(sheet)
    return [...moved].flatMap(([key, from]) => {
      const [prev, next] = [read(links.at(key)), read(links.at(from))]
      return !next || sameLink(prev, next) ? [] : [{ key, prev, next }]
    })
  }

  /** which of `inputs` makes a link of its own: an address typed by hand, not after an apostrophe, where links may be put in */
  private linksTyped(sheet: number, inputs: CellInput[]): (x: CellInput) => boolean {
    const { protection } = this.sheet(sheet)
    if (inputs.length > MAX_LINKED || (protection && protection.insertHyperlinks !== '0' && protection.insertHyperlinks !== 'false')) return () => false
    const isHeader = this.headerCells(sheet)
    return ({ r, c, input, link }) => link === true && input[0] !== "'" && !!typedAddress(input) && !isHeader(r, c)
  }

  /** the cell `datesOpen` found last: with it, the formulas typed against the order of the workbook do not look for one each time */
  private openAt?: [SheetData, number]

  /**
   * Whether the workbook holds a formula whose dates are read as it says, which another order would change: of a cell (but
   * the cells `but` of `on`), of a defined name, of the source of a list or of a conditional format.
   */
  private async datesOpen(on?: SheetData, but?: Set<number>): Promise<boolean> {
    const reads = (f: string, named?: boolean) => dateOrderOpen(f, this.wb.date1904, named)
    const open = (d: SheetData, key: number, f = d.formulas.get(key)) => f !== undefined && reads(f) && !(d === on && but!.has(key))
    const sheets = [...this.wb.sheetsData.values()]
    if (this.openAt && sheets.includes(this.openAt[0]) && open(...this.openAt)) return true
    if ([...this.wb.names.values()].some((list) => list.some((n) => reads(n.text, true)))) return true
    if (sheets.some((d) => d.validations.some((v) => v.a.type === 'list' && !!v.f1 && reads(v.f1)))) return true
    if ((await this.tailsOf()).some((t) => ruleFormulas(tailNow(t) ?? []).some((f) => reads(f)))) return true
    for (const d of sheets)
      for (const [key, f] of d.formulas)
        if (open(d, key, f)) {
          this.openAt = [d, key]
          return true
        }
    return false
  }

  /**
   * What typing `inputs` (and clearing `areas`) does to links: a cell emptied loses its link, an address typed over a
   * linked cell becomes its link, anything else keeps it. An address entered by hand (`CellInput.link`) becomes the link
   * of a cell without one too. An address that a file for Excel cannot have, or that the sheet has no room for, is text.
   */
  private async typedLinks(sheet: number, inputs: CellInput[], areas?: Range[]): Promise<LinkChange[]> {
    const own = this.linksTyped(sheet, inputs)
    const links = await this.sheetLinks(sheet, inputs.some(own))
    if (!links) return []
    const sets = new Map<number, LinkHeld | null>()
    if (areas) for (const key of links.within(areas, MAX_CELLS_AT_ONCE)) sets.set(key, null)
    else {
      const merges = new Map(this.sheet(sheet).merges.map((m) => [m.r0 * MAX_COL + m.c0, m]))
      for (const x of inputs) {
        const { r, c, input } = x
        const key = r * MAX_COL + c
        if (input === '') {
          // (a merged cell emptied: the link may be on all it covers)
          const m = merges.get(key)
          if (m) for (const k of links.within([m], MAX_CELLS_AT_ONCE)) sets.set(k, null)
          else if (links.at(key)) sets.set(key, null)
        } else {
          const had = links.at(key)
          const to = (had || own(x)) && typedAddress(input)
          // (over a linked cell, too: the link it had would lead elsewhere than its text says)
          if (to && (had || to.length <= MAX_LINK)) sets.set(key, to.length <= MAX_LINK ? { to } : null)
        }
      }
    }
    if (full(links, sets)) for (const key of [...sets.keys()]) if (!links.at(key)) sets.delete(key)
    if (!sets.size) return []
    partsNone(links, new Set(sets.keys()))
    const read = await this.linkReader(sheet)
    return [...sets].flatMap(([key, next]) => {
      const prev = read(links.at(key))
      // (the address it already leads to: its tip stays)
      return next?.to !== undefined && next.to === prev?.to && prev.at === undefined ? [] : [{ key, prev, next }]
    })
  }

  /**
   * The number format a formula typed into a cell without one takes, as Excel gives it: a date for the functions
   * that give one (the short date of `locale`), the format of the cell it reads for "=A1", for sums, products and
   * totals that of the first cell read that has one ("=A1*2" of an amount is an amount; `*` and `/` leave a percentage
   * behind), a date for a date moved by a number ("=A1+30"). Undefined: none (the General format stays).
   */
  private formulaFormat(sheet: number, f: string, locale?: string): string | undefined {
    let ast: Ast
    try {
      ast = parseFormula(f, undefined, this.wb.callable)
    } catch {
      return undefined
    }
    const xfs = this.wb.styles.xfs
    const short = () => dateSyntax(locale).short
    const fmtOf = (ref: RefAddr): string => {
      const i = ref.sheet === undefined ? sheet : this.wb.sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet!.toLowerCase())
      const d = this.wb.sheetsData.get(i)
      const fmt = d ? (xfs[getEntry(d, ref.r0, ref.c0)?.[2] ?? 0]?.numFmt ?? '') : ''
      return /^general$/i.test(fmt) ? '' : fmt
    }
    const date = (fmt: string): boolean => !!fmt && isDateFormat(fmt)
    /** the format of the value of `n` ('' : none). (A Text format is not taken: the formula would be edited as text) */
    const of = (n: Ast): string => {
      switch (n.type) {
        case 'ref': {
          const fmt = fmtOf(n.ref)
          return fmt === '@' ? '' : fmt
        }
        case 'range':
          return of(n.left)
        case 'unary':
          return of(n.arg)
        case 'call': {
          if (n.name === 'NOW') return `${short()} h:mm`
          if (n.name === 'TIME' || n.name === 'TIMEVALUE') return 'hh:mm:ss'
          if (DATE_FUNCTIONS.has(n.name)) {
            const first = n.args[0] ? of(n.args[0]) : ''
            return n.args[0]?.type === 'ref' && date(first) ? first : short()
          }
          const read = SAME_UNIT[n.name]
          if (read === undefined) return ''
          for (const a of read ? read(n.args) : n.args) {
            const fmt = a && of(a)
            if (fmt) return fmt
          }
          return ''
        }
        case 'binary': {
          if (!'+-*/'.includes(n.op)) return ''
          const l = of(n.left)
          // a date and some days is a date; the days between two dates are a number
          if (n.op === '+' || n.op === '-') {
            const r = of(n.right)
            if (date(l) || date(r)) return date(l) && !date(r) ? l : date(r) && !date(l) && n.op === '+' ? r : ''
            return l || r
          }
          // (a rate times an amount is an amount; a date multiplied is no date)
          const unit = (fmt: string) => (fmt && !date(fmt) && !isPercentFormat(fmt) ? fmt : '')
          return unit(l) || unit(of(n.right))
        }
        default:
          return ''
      }
    }
    // (a cell read by itself shows as it is, whatever its format)
    while (ast.type === 'unary' && ast.op === '+') ast = ast.arg
    if (ast.type === 'ref' && ast.ref.kind === 'cell') return fmtOf(ast.ref) || undefined
    return of(ast) || undefined
  }

  /**
   * The operations that paste a table of another program with its top left at `at` (over the rows a filter does not
   * hide): the cells, then its merged cells. A value the clipboard names is that value, anything
   * else is read as typed there; what it says of a cell's look goes over the format the cell has. Nothing is changed
   * here: the formats go along as content.
   */
  async tableOps(sheet: number, at: { r: number; c: number }, table: (PastedSheetCell | null)[][], opts: SetOptions = {}): Promise<SheetOp[]> {
    await this.ready()
    const d = this.sheet(sheet)
    if (!table.length) return []
    // the row each of its rows goes to: those a filter hides are passed over, as the paste passes over them
    const rows = rowsFrom(at.r, table.length, this.filteredRows(d, at.r, d.rowLimit - 1))
    if (rows[rows.length - 1] >= d.rowLimit) throw new Error(NO_FIT)
    const c0 = at.c
    const texts = table.flatMap((line, i) => line.flatMap((x, j) => (x && (x.v === undefined || typeof x.v === 'string') ? [{ r: rows[i], c: c0 + j, input: x.v ?? x.text }] : [])))
    const [long] = await this.tooLong(sheet, texts)
    if (long) throw new Error(`${colName(long.c)}${long.r + 1}: ${CELL_TOO_LONG}`)
    await this.wb.ensure(d, rows[0], rows[rows.length - 1])
    // (formats are made in a table of their own: the workbook's gets them with the paste)
    const styles = new StyleEditor((await this.styles()).xml())
    const lists = listCache()
    const xfs = this.wb.styles.xfs
    const used = new Set<number>()
    const cells: ClipCell[][] = []
    const merges: SheetOp[] = []
    /** the format of the merged cell that covers a place, by its cell */
    const covered = new Map<number, number>()
    for (let i = 0; i < table.length; i++) {
      const line: ClipCell[] = []
      for (let j = 0; j < table[i].length; j++) {
        const [r, c] = [rows[i], c0 + j]
        const x = table[i][j]
        const base = getEntry(d, r, c)?.[2] ?? this.lockStyleAt(d, r, c)
        if (!x) {
          const st = covered.get(r * MAX_COL + c) ?? base
          used.add(st)
          line.push(st ? [T_EMPTY, '', st] : null)
          continue
        }
        let st = x.numFmt && x.numFmt.length <= 255 ? styles.derive(base, { numFmt: x.numFmt }) : base
        const ctx = { ...this.inputContext(base, opts), fmt: x.numFmt ?? xfs[base]?.numFmt ?? '' }
        const general = !ctx.fmt || /^general$/i.test(ctx.fmt)
        let e: Entry | null
        let f: string | undefined
        let quote = false
        if (typeof x.v === 'string') {
          e = x.v === '' ? null : [T_STR, x.v, st]
          // (marked as after an apostrophe where it would be read as something else, typed again)
          if (e && ctx.fmt !== '@') {
            const read = parseInput(x.v, st, { ...ctx, fmt: '' })
            quote = !(read.e?.[0] === T_STR && read.e[1] === x.v && read.f === undefined && !read.quote)
          }
        } else if (typeof x.v === 'boolean') e = [T_BOOL, x.v ? 1 : 0, st]
        // (a value nothing says how to show, whose text is not that number, would show as a bare one: a date of another
        // program's signs as `46027`. Its text is typed then.)
        // (so is that of a day before 1904 in a workbook that counts from there)
        else if (typeof x.v === 'number' && Number.isFinite(x.v) && !(ctx.date1904 && serialFrom1904(x.v, ctx.fmt) === undefined) && !(general && !x.numFmt && x.text !== '' && !writes(x.text, x.v) && parseInput(x.text, st, { ...ctx, fmt: '' }).e?.[1] !== x.v)) {
          let v = x.v
          // the format its text suggests, where the clipboard names none: what typing that text would give it, else by
          // the signs in it (the sender's numbers may be written another way than the reader's)
          if (general && !x.numFmt) {
            const typed = parseInput(x.text, st, { ...ctx, fmt: '' })
            const same = typed.e?.[0] === T_NUM && Math.abs((typed.e[1] as number) - v) <= Math.abs(v) * 1e-12
            const want = same ? typed.want : shownAs(x.text, v)
            if (want) st = styles.derive(st, { numFmt: want })
            if (same && want && isDateFormat(want)) v = typed.e![1] as number
          } else if (ctx.date1904) v = serialFrom1904(v, ctx.fmt)!
          e = [T_NUM, v, st]
        } else {
          const p = x.text === '' ? { e: null } : await this.typedInput(sheet, d, r, c, x.text, st, ctx, lists)
          e = p.e
          f = p.f
          quote = !!p.quote
          if (p.want && !x.numFmt && (general || hidesHours(p.want, ctx.fmt))) st = styles.derive(st, { numFmt: p.want })
        }
        if (e && e[0] !== T_EMPTY && quote !== !!xfs[base]?.quote) st = styles.quoted(st, quote)
        if (x.look || x.text.includes('\n')) st = styles.derive(st, { ...x.look, ...(x.text.includes('\n') ? { wrap: true } : {}) })
        for (const side of ['top', 'bottom', 'left', 'right'] as const) {
          const line = x.borders?.[side]
          if (line) st = styles.derive(st, { border: 'all', sides: { [side]: true }, borderStyle: line[0], borderColor: line[1] } as FmtPatch)
        }
        if (x.span) {
          const [down, across] = x.span
          for (let y = 0; y < down; y++) for (let z = 0; z < across; z++) covered.set((rows[i + y] ?? r) * MAX_COL + c + z, st)
          // (rows the filter hides between them: merged, they would hide part of the cell)
          if (rows[i + down - 1] === r + down - 1 && merges.length < MAX_JOINED - 1) merges.push({ op: 'merge', range: { r0: r, c0: c, r1: r + down - 1, c1: c + across - 1 } })
        }
        used.add(st)
        const link = x.link ? { link: { to: x.link } } : undefined
        line.push(!e && !st && !link ? null : [e?.[0] ?? T_EMPTY, e?.[1] ?? '', st, ...(f !== undefined || link ? [f ?? null] : []), ...(link ? [null, link] : [])] as ClipCell)
      }
      cells.push(line)
    }
    const width = cells.reduce((m, l) => Math.max(m, l.length), 1)
    const spec: Record<number, XfSpec> = {}
    for (const st of used) spec[st] = styles.spec(st)
    // (the block as long as it is, not as far down as hidden rows push it: that is what says it goes past its list)
    const paste: SheetOp = { op: 'paste', range: { r0: at.r, c0, r1: Math.min(MAX_ROWS - 1, at.r + cells.length - 1), c1: c0 + width - 1 }, cells, from: { sheet: '', r0: rows[0], c0, rows: rows.slice(0, cells.length) }, styles: spec, grow: true }
    return [paste, ...(await this.mergesFor(sheet, paste, merges))]
  }

  /**
   * Those of the merges of a pasted table that can be made once it is pasted: not those that would meet a table (as far
   * as it grows by the paste), an array or a pivot table, nor any on a protected sheet that does not let cells be merged.
   * The values go in all the same.
   */
  private async mergesFor(sheet: number, paste: SheetOp, merges: SheetOp[]): Promise<SheetOp[]> {
    if (!merges.length) return merges
    const d = this.sheet(sheet)
    const name = this.wb.sheets[sheet].name
    const grows = await this.growthOfPaste(sheet, paste)
    const tables = this.wb.tables.map((t) => (grows?.op === 'table' && t.name === grows.table ? { ...t, r1: grows.down?.[1] ?? t.r1, c1: grows.right?.[1] ?? t.c1 } : t))
    const pivots = this.wb.pivots.filter((p) => p.sheet === name)
    return merges.filter((op) => {
      if (op.op !== 'merge' || cutBy(d, name, { kind: 'merge', range: op.range }, tables, pivots)) return false
      try {
        this.guardOp(d, op)
        return true
      } catch {
        return false
      }
    })
  }

  // ---------------------------------------------------------------- tables that grow (`grow.ts`)

  private filledCell(d: SheetData, r: number, c: number): boolean {
    const e = getEntry(d, r, c)
    return d.formulas.has(r * MAX_COL + c) || (!!e && e[0] !== T_EMPTY && e[1] !== '')
  }

  /**
   * The formulas that the calculated columns of the tables of `sheet` give the rows of the `n` rows at `at` that are
   * among their data rows, by cell: what a row inserted into a table gets.
   */
  private async calculatedIn(sheet: string, at: number, n: number): Promise<Map<number, string>> {
    const out = new Map<number, string>()
    for (const t of this.wb.tables) {
      const first = t.r0 + t.headers
      if (t.sheet !== sheet || !t.part || at <= t.r0 || at > t.r1 - t.totals || !this.wb.pkg.has(t.part)) continue
      for (const [i, f] of calculatedColumns(await this.wb.pkg.text(t.part)).entries()) {
        if (f === undefined) continue
        const text = this.held(f)
        for (let r = Math.max(at, first); r < at + n && r <= t.r1 - t.totals; r++) out.set(r * MAX_COL + t.c0 + i, translateFormula(text, r - first, 0))
      }
    }
    return out
  }

  /** the cells of sheet `d` table `t` cannot take in */
  private inWay(d: SheetData, t: TableInfo): Range[] {
    const arrays = [...d.arrays.values()].filter((g) => g.r1 > g.r0 || g.c1 > g.c0)
    return obstacles(t, [...d.merges, ...arrays, ...this.wb.pivots.filter((p) => p.sheet === t.sheet), ...(d.filter ? [d.filter] : [])], this.wb.tables)
  }

  private freeFor(d: SheetData, t: TableInfo, a: Range): boolean {
    return !this.inWay(d, t).some((g) => g.r0 <= a.r1 && g.r1 >= a.r0 && g.c0 <= a.c1 && g.c1 >= a.c0)
  }

  /**
   * What the tables of `sheet` take in when `written` is typed or pasted: asked before the write, of the cells as they
   * are, and applied after it (`sheetOp`), as a step of Undo of its own. Undefined: nothing grows.
   */
  private async growthOf(sheet: number, written: Written[]): Promise<SheetOp | undefined> {
    await this.ready()
    const d = this.sheet(sheet)
    const name = this.wb.sheets[sheet].name
    const tables = this.wb.tables.filter((t) => t.sheet === name)
    if (d.protection || !tables.length || !written.length) return
    const last = written.reduce((m, w) => Math.max(m, w.r), 0)
    for (const t of tables) if (last >= t.r0 && written[0].r <= t.r1 + 1) await this.wb.ensure(d, t.r0, Math.max(t.r1, last))
    return tableGrowth(tables, written, (r, c) => this.filledCell(d, r, c), (t) => this.inWay(d, t), await this.readsItself(sheet, tables, written))
  }

  /**
   * Whether the formulas `written` under a table would read themselves once it, and the ranges over its columns
   * (`growRanges`), end at a row: by names and by cells whose formulas read the column, however many lie between. Those
   * typed are totals then, and no rows of the table. (One that names the column itself is told by `totals`.)
   */
  private async readsItself(sheet: number, tables: TableInfo[], written: Written[]): Promise<((t: TableInfo, end: number) => boolean) | undefined> {
    const formulas = written.filter((w) => (w.formula ?? w.pasted) !== undefined)
    if (!formulas.length || !tables.some((t) => formulas.some((w) => w.r > t.r1 && w.c >= t.c0 && w.c <= t.c1))) return
    await this.allSheets()
    const index = (name: string) => this.wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase())
    // (the columns filled by themselves in a new row are written, too)
    const filled = new Map<TableInfo, [col: number, f: string][]>()
    for (const t of tables) if (t.part && this.wb.pkg.has(t.part)) filled.set(t, calculatedColumns(await this.wb.pkg.text(t.part)).flatMap((f, i) => (f === undefined ? [] : [[t.c0 + i, f]])))
    return (t, end) => {
      const own = formulas.filter((w) => w.r > t.r1 && w.r <= end && w.c >= t.c0 && w.c <= t.c1)
      if (!own.length) return false
      const op = growOf(t, end)
      // the formulas of the new rows, of each column: those written, and in the cells left empty those the table fills in
      const made = new Map<number, Map<number, string>>()
      const make = (r: number, c: number, f: string) => (made.get(c) ?? made.set(c, new Map()).get(c)!).set(r, f)
      const taken = new Set(written.filter((w) => w.filled).map((w) => w.r * MAX_COL + w.c))
      for (const [c, f] of filled.get(t) ?? []) for (let r = t.r1 + 1; r <= end; r++) if (!taken.has(r * MAX_COL + c)) make(r, c, translateFormula(f, r - op.first, 0))
      for (const w of own) make(w.r, w.c, (w.formula ?? w.pasted)!)
      let steps = 0
      let followed = 0
      // (each column by itself: a formula of one that reads all of another is a share of it, no loop)
      const loops = (column: number): boolean => {
        const seen = new Set<string>()
        const queue: { text: string; sheet: number; key: number; name?: boolean }[] = []
        const push = (on: number, key: number, text: string | undefined) => {
          const id = `${on}:${key}`
          if (text === undefined || seen.has(id)) return
          seen.add(id)
          queue.push({ text, sheet: on, key })
        }
        const visit = (on: number, key: number) => push(on, key, this.wb.sheetsData.get(on)?.formulas.get(key))
        for (const [r, f] of made.get(column)!) push(sheet, r * MAX_COL + column, f)
        const cells = (on: number, g: Range) => {
          const d = this.wb.sheetsData.get(on)
          const area = [on, g.r0, g.c0, g.r1, g.c1].join()
          if (!d || seen.has(area)) return
          seen.add(area)
          expandShared(d)
          const size = (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1)
          steps += Math.min(size, d.formulas.size) + d.arrays.size + 1
          if (on === sheet && g.r1 > t.r1)
            for (const [c, all] of made) {
              if (c < g.c0 || c > g.c1) continue
              const [r0, r1] = [Math.max(g.r0, t.r1 + 1), Math.min(g.r1, end)]
              steps += Math.max(0, r1 - r0)
              for (let r = r0; r <= r1; r++) push(on, r * MAX_COL + c, all.get(r))
            }
          const has = (r: number, c: number) => r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1
          if (size <= d.formulas.size) for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) visit(on, r * MAX_COL + c)
          else for (const key of d.formulas.keys()) if (has(Math.floor(key / MAX_COL), key % MAX_COL)) visit(on, key)
          // (a value the formula of another cell put there)
          for (const [key, a] of d.arrays) if (a.r0 <= g.r1 && a.r1 >= g.r0 && a.c0 <= g.c1 && a.c1 >= g.c0) visit(on, key)
        }
        // (a workbook in which everything reads everything is not gone through to its end: then the table takes the row)
        for (let i = 0; i < queue.length && steps < READ_THROUGH && followed < FOLLOWED; i++) {
          // (the new rows themselves are all read: a total may be the last of them)
          if (i >= made.get(column)!.size) followed++
          const { sheet: on, key, name } = queue[i]
          const home = this.wb.sheets[on].name
          const [r, c] = [Math.floor(key / MAX_COL), key % MAX_COL]
          // (the relative parts of a name count from the cell that uses it)
          const from = (f: string) => (name ? translateFormula(f, r, c) : f)
          const text = from(queue[i].text)
          const then = from(name ? growRanges(queue[i].text, op, '', undefined, true) : growRanges(text, op, home, { r, c }))
          const refs = refsIn(then)
          // (most formulas read no such range and use no name: those are not parsed)
          if ((then.includes('[') || refs.some((a) => a.kind === 'cols' || a.r1 >= end)) && totals(then, t, column, op.first, end, home)) return true
          for (const a of refs) cells(a.sheet === undefined ? on : index(a.sheet), a)
          if (!this.wb.names.size && !text.includes('[')) continue
          let names: ReturnType<typeof namesIn>
          try {
            names = namesIn(parseFormula(text, undefined, ANY_NAME))
          } catch {
            continue
          }
          for (const n of names) {
            const s = n.call ? null : parseStructured(n.name)
            const table = s ? this.wb.tables.find((x) => x.name.toLowerCase() === (s.table ?? t.name).toLowerCase()) : undefined
            const area = s && table && resolveStructured(s, table.part === t.part ? { ...table, r1: end } : table, r)
            if (area && area !== 'row') cells(index(table.sheet), area)
            const scope = n.sheet === undefined ? on : index(n.sheet)
            const defs = this.wb.names.get(n.name.toLowerCase())
            const def = defs?.find((x) => x.local === scope) ?? defs?.find((x) => x.local === undefined)
            if (!def) continue
            const id = `${def.local}:${n.name.toLowerCase()}:${refsIn(def.text).every((a) => a.ar0 && a.ac0 && a.ar1 && a.ac1) ? '' : key}`
            if (seen.has(id)) continue
            seen.add(id)
            queue.push({ text: def.text, sheet: def.local ?? on, key, name: true })
          }
        }
        return false
      }
      return [...made.keys()].some(loops)
    }
  }

  /**
   * A calculated column gets another formula, the one typed in `w`: the column has a formula, and every row holds it (a
   * row that holds something else is an exception, and then what is typed is one more). Undefined: it does not.
   */
  private async givenAnew(sheet: number, w: Written): Promise<SheetOp | undefined> {
    const d = this.sheet(sheet)
    const t = w.formula === undefined || d.protection ? undefined : this.wb.tables.find((t) => t.sheet === this.wb.sheets[sheet].name && w.r >= t.r0 + t.headers && w.r <= t.r1 - t.totals && w.c >= t.c0 && w.c <= t.c1)
    if (!t?.part || t.bound || !this.wb.pkg.has(t.part)) return
    const own = calculatedColumns(await this.wb.pkg.text(t.part))[w.c - t.c0]
    if (own === undefined) return
    const holds = this.holdsFormula(d, t, w.c, own)
    for (let r = t.r0 + t.headers; r <= t.r1 - t.totals; r++) if (!holds(r)) return
    const next = this.columnFormula(t, w.formula!, w.r)
    if (next === undefined || sameFormula(next, this.columnFormula(t, own, t.r0 + t.headers) ?? own) || !namesColumns(next, t, this.wb.tables)) return
    // (what it would do in an empty column: a total of the column, typed in it, fills none)
    const fills = t.r1 - t.totals === t.r0 + t.headers || tableGrowth([t], [w], () => false, () => [])
    return fills ? { op: 'table', table: t.name, calc: { r: w.r, c: w.c, f: w.formula!, over: true } } : undefined
  }

  /** the formula `f` of row `r` as the part of table `t` says it for a column: written for the first data row, as the file spells it */
  private columnFormula(t: TableInfo, f: string, r: number): string | undefined {
    const column = formulaForFile(translateFormula(f, t.r0 + t.headers - r, 0), this.wb.formulaBook(), t.name)
    return 'f' in column ? column.f : undefined
  }

  /** whether the cell of column `c` in a row holds the formula `own` of that column of table `t`, whatever its spelling */
  private holdsFormula(d: SheetData, t: TableInfo, c: number, own: string): (r: number) => boolean {
    const want = this.columnFormula(t, own, t.r0 + t.headers)
    // (most rows hold the same text, or the text of the row above moved down)
    let last: string | undefined
    return (r) => {
      const key = r * MAX_COL + c
      const f = d.formulas.get(key)
      if (f === undefined || want === undefined || d.dynamic.has(key) || d.arrays.has(key)) return false
      const here = translateFormula(f, t.r0 + t.headers - r, 0)
      if (here !== last && !sameFormula(this.columnFormula(t, here, t.r0 + t.headers) ?? '', want)) return false
      last = here
      return true
    }
  }

  /** `growthOf` a `setCells` of `inputs` */
  async growthOfInputs(sheet: number, inputs: CellInput[]): Promise<SheetOp | undefined> {
    await this.ready()
    const d = this.sheet(sheet)
    const xfs = this.wb.styles.xfs
    const written = inputs.map(({ r, c, input, read }): Written => {
      // (a Text cell keeps what looks like a formula as text)
      const formula = input.length > 1 && input[0] === '=' && (read === undefined || read[0] === 'f') && xfs[getEntry(d, r, c)?.[2] ?? this.lockStyleAt(d, r, c)]?.numFmt !== '@'
      return { r, c, filled: input !== '', ...(formula ? { formula: input.slice(1) } : {}) }
    })
    return (await this.growthOf(sheet, written)) ?? (written.length === 1 ? this.givenAnew(sheet, written[0]) : undefined)
  }

  /** `growthOf` a `paste` (no other operation makes a table grow) */
  async growthOfPaste(sheet: number, given: SheetOp): Promise<SheetOp | undefined> {
    await this.ready()
    const op = this.leavingOut(this.sheet(sheet), given)
    // (a table cut and pasted comes with its own range: none beside it takes it in)
    if (op.op !== 'paste' || this.tablesCut(sheet, op).length) return
    const rows = rowsFrom(op.range.r0, op.cells.length, op.skip ?? [])
    const moved = (f: string, i: number) => (op.moved || op.kept ? f : translateFormula(f, rows[i] - (op.from.rows?.[i] ?? op.from.r0 + i), op.range.c0 - op.from.c0))
    return this.growthOf(sheet, op.cells.flatMap((row, i) => row.map((cell, j) => ({ r: rows[i], c: op.range.c0 + j, filled: !!cell && (typeof cell[3] === 'string' || (cell[0] !== T_EMPTY && cell[1] !== '')), ...(typeof cell?.[3] === 'string' ? { pasted: moved(cell[3], i) } : {}) }))))
  }

  /** where Tab in the last cell of `table` puts its new row, and whether a row of the sheet is inserted for it */
  async tableRow(sheet: number, table: string): Promise<{ at: number; insert: boolean; c0: number; c1: number } | null> {
    await this.ready()
    const d = this.sheet(sheet)
    const t = this.tableNamed(table)
    if (d.protection || d.pages || !t || t.bound || t.sheet !== this.wb.sheets[sheet].name || t.r1 + 1 >= MAX_ROWS) return null
    // (above a totals row: inserted among the table's rows, it is one of them)
    const at = t.totals ? t.r1 : t.r1 + 1
    let free = !t.totals && this.freeFor(d, t, { r0: at, r1: at, c0: t.c0, c1: t.c1 })
    for (let c = t.c0; free && c <= t.c1; c++) free = !this.filledCell(d, at, c)
    // (a row of the sheet inserted would move what stands beside the table across that line: then the table gets none)
    if (!free && this.tornBy(d, t, at)) return null
    return { at, insert: !free, c0: t.c0, c1: t.c1 }
  }

  /** whether something beside table `t` stands in the row `at` or the one above it, where a row inserted at `at` parts them */
  private tornBy(d: SheetData, t: TableInfo, at: number): boolean {
    for (const r of [at - 1, at]) {
      const row = d.rows[r]
      if (!row) continue
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if ((c < t.c0 || c > t.c1) && this.filledCell(d, r, c)) return true
      }
    }
    return this.inWay(d, t).some((g) => g.r0 <= at && g.r1 >= at - 1 && (g.c0 < t.c0 || g.c1 > t.c1))
  }

  /** the conditional formats that cover the rows of a table's data down to `from` go on to `to` */
  private async cfResized(sheet: number, t: TableInfo, c1: number, from: number, to: number): Promise<SectionEdit[]> {
    const s = this.wb.sheets[sheet]
    return resizeRules(this.tailEntry(s, await this.tailOf(s.path)), (sqref) =>
      sqref.trim().split(/\s+/).map((part) => {
        const g = parseRange(part.replace(/\$/g, ''))
        return g && covers(g, t, c1, from) ? `${colName(g.c0)}${g.r0 + 1}:${colName(g.c1)}${to + 1}` : part
      }).join(' '))
  }

  /**
   * A table takes in the rows `down` and the columns `right` (see `reach`), its rows `rows` are made ready, and `calc`
   * fills its column: the columns it gets are named after their header cells, a new row gets the formats of the row
   * above and the formulas of the calculated columns. Nothing a cell holds is written over: what was put in the cells
   * taken in meanwhile (in a room) stays.
   */
  private async growTable(sheet: number, d: SheetData, op: Extract<SheetOp, { op: 'table' }>): Promise<XlsxEditResult> {
    const none: XlsxEditResult = { sheet, range: { r0: 0, c0: 0, r1: 0, c1: 0 } }
    if (!readableGrowth(op)) {
      if (this.unchecked) return none
      throw new Error('A table cannot grow so: the operation does not name rows and columns of a sheet, or its formula does not read')
    }
    const t = this.tableNamed(op.table)
    if (!t?.part || t.sheet !== this.wb.sheets[sheet].name || !this.wb.pkg.has(t.part)) return none
    await this.wb.ensure(d, t.r0, Math.min(MAX_ROWS - 1, Math.max(t.r1, op.down?.[1] ?? 0)))
    const to = { r0: t.r0, c0: t.c0, ...(t.bound ? { r1: t.r1, c1: t.c1 } : reach(t, op.down, op.right, (r, c) => this.filledCell(d, r, c), this.inWay(d, t))) }
    const first = t.r0 + t.headers
    const end = to.r1 - t.totals
    const xml = await this.wb.pkg.text(t.part)
    const calcs = calculatedColumns(xml)
    const changes = new Map<number, CellChange>()
    const at = (r: number, c: number): CellChange => {
      const key = r * MAX_COL + c
      let ch = changes.get(key)
      if (!ch) {
        const e = getEntry(d, r, c)
        const f = d.formulas.get(key)
        changes.set(key, (ch = { key, prev: e, prevF: f, next: e, nextF: f }))
      }
      return ch
    }
    const now = (r: number, c: number) => changes.get(r * MAX_COL + c)
    const styleAt = (r: number, c: number) => (now(r, c)?.next ?? getEntry(d, r, c))?.[2] ?? this.lockStyleAt(d, r, c)
    const filled = (r: number, c: number) => now(r, c)?.nextF !== undefined || this.filledCell(d, r, c)
    const fill = (r: number, c: number, f: string) => {
      const ch = at(r, c)
      ch.nextF = f
      ch.next = [T_STR, '=' + f, styleAt(r, c)]
    }

    // the columns it gets, named as their header cells say
    const added: string[] = []
    if (to.c1 > t.c1) {
      const shown = new Map(t.headers ? (await this.wb.block(sheet, t.r0, t.r0 + 1)).rows[0]?.cells.map((c) => [c[0], c[1]]) : [])
      const places = Array.from({ length: to.c1 - t.c1 }, (_, i) => t.columns.length + i)
      const names = headerNames(places, (i) => (t.headers ? this.headerText(d, t.r0, t.c0 + i, shown) : ''), t.columns)
      for (const i of places) {
        const name = names.get(i)!
        added.push(name)
        const c = t.c0 + i
        const e = getEntry(d, t.r0, c)
        if (!t.headers || (d.formulas.get(t.r0 * MAX_COL + c) === undefined && (e?.[0] === T_STR || e?.[0] === T_SST) && this.headerText(d, t.r0, c, shown) === name)) continue
        const ch = at(t.r0, c)
        ch.next = [T_STR, name, styleAt(t.r0, c)]
        ch.nextF = undefined
      }
    }
    // the rows it gets
    const rows = new Set<number>()
    for (let r = t.r1 - t.totals + 1; r <= end; r++) rows.add(r)
    if (op.rows) for (let r = Math.max(first, op.rows[0]); r <= Math.min(end, op.rows[1]); r++) rows.add(r)
    for (const r of rows) {
      for (let c = t.c0; c <= to.c1; c++) {
        const f = calcs[c - t.c0]
        if (f !== undefined && !filled(r, c)) fill(r, c, this.held(translateFormula(f, r - first, 0)))
        const above = r > first ? styleAt(r - 1, c) : 0
        if (!above || styleAt(r, c)) continue
        const ch = at(r, c)
        ch.next = ch.next ? [ch.next[0], ch.next[1], above] : [T_EMPTY, '', above]
      }
    }
    // the calculated column
    const formulas = new Map<number, string | null>()
    const set: Grown['calc'] = []
    const calc = op.calc
    const before = calc && calcs[calc.c - t.c0]
    if (calc && !(calc.over && before === undefined) && calc.r >= first && calc.r <= end && calc.c >= t.c0 && calc.c <= to.c1 && !d.dynamic.has(calc.r * MAX_COL + calc.c)) {
      // (the cell typed holds it already; a sort made at the same moment may have moved it, and the rest is relative)
      // (over the formula of the column: only where a row holds that one, not where somebody put something else meanwhile)
      const takes = calc.over ? this.holdsFormula(d, t, calc.c, before!) : (r: number) => !filled(r, calc.c)
      for (let r = first; r <= end; r++) if (takes(r)) fill(r, calc.c, translateFormula(calc.f, r - calc.r, 0))
      const column = formulaForFile(translateFormula(calc.f, first - calc.r, 0), this.wb.formulaBook(), t.name)
      const own = 'f' in column ? column.f : null
      const had = before ?? null
      if (own !== null && own !== had) {
        formulas.set(calc.c - t.c0, own)
        set.push([calc.c, had, own])
      }
    }
    // formulas in the cells taken in are now formulas of the table's cells (`[@Qty]` names it)
    for (let r = to.r0; r <= to.r1; r++) {
      for (let c = r > t.r1 ? to.c0 : t.c1 + 1; c <= to.c1; c++) if (d.formulas.get(r * MAX_COL + c)?.includes('[')) at(r, c)
    }

    const grew = to.r1 !== t.r1 || to.c1 !== t.c1
    const next = grew || formulas.size ? reshapeTable(xml, to, t.totals, added, formulas) : xml
    if (next === xml && !changes.size) return none
    const ch: Change = { sheet, cells: [...changes.values()], range: to, sheetwide: true }
    const tables = this.wb.tables
    if (next !== xml) {
      ch.parts = [{ path: t.part, prev: xml, next }]
      // (the one table is read again, not the workbook: that would have every formula looked up and computed anew)
      ch.book = this.retabled(t, next)
      this.wb.pkg.setPart(t.part, next)
      this.wb.tables = ch.book.after.tables
      const rows: Grown['rows'] = to.r1 > t.r1 ? [[t.r1 + 1, to.r1]] : []
      const cols: Grown['cols'] = to.c1 > t.c1 ? [[t.c1 + 1, to.c1]] : []
      ch.grown = { table: t.name, rows, cols, calc: set, names: added.map((name, i) => [t.c1 + 1 + i, name]) }
      this.bookChanged = true
    }
    // a list or a rule that covers the whole of a column's data goes on over the new rows
    // (the rows are in order: those the growth adds, or those said to be made ready)
    let [lo, last] = [Infinity, -1]
    for (const r of rows) [lo, last] = [Math.min(lo, r), Math.max(last, r)]
    const oldEnd = lo - 1
    let cf: SectionEdit[] = []
    if (rows.size) {
      const rules = d.validations.map((v) => (v.ranges.some((g) => covers(g, t, t.c1, oldEnd)) ? { ...v, ranges: v.ranges.map((g) => (covers(g, t, t.c1, oldEnd) ? { ...g, r1: last } : g)) } : v))
      if (rules.some((v, i) => v !== d.validations[i])) {
        ch.rules = [{ sheet, byRule: true, before: d.validations, after: rules }]
        setValidations(d, rules)
      }
      cf = await this.cfResized(sheet, t, t.c1, oldEnd, last)
      if (cf.length && ch.grown) ch.grown.cf = true
    }
    this.apply(d, ch.cells, 'next')
    this.addSections(ch, cf)
    this.formulaTouched = true
    const names = this.wb.names
    const readers = to.r1 > t.r1 ? await this.growRefs(ch, growOf(t, end)) : []
    const named = this.wb.names !== names
    if (named && ch.book) ch.book.after = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
    for (const { sheet: on, key } of named ? [] : readers) this.wb.calc.formulaChanged(on, key)
    this.newStep(ch)
    return { sheet, range: to, sheetwide: true, layout: this.layout(sheet), recalc: named ? this.recalcAll() : this.recalcResized(tables, readers) }
  }

  /** the workbook's tables and names before and after table `t`'s part reads `xml` */
  private retabled(t: TableInfo, xml: string): NonNullable<Change['book']> {
    const before: BookState = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
    const info = tableInfo(parseXml(xml), t.sheet, t.part!)
    return { before, after: { ...before, tables: before.tables.map((x) => (x.part === t.part && info ? info : x)) } }
  }

  /**
   * After tables that were `before` took rows or columns in, or gave them back: a recalculation like the one after any
   * edit of cells, of the cells that came in or went out (and of the volatile formulas, whatever those read), plus the
   * formulas that read what changed of a table, and those of `grew` (see `growRefs`). Returns the sheets computed in, the
   * last change's included.
   */
  private recalcResized(before: TableInfo[], grew: { sheet: number; key: number }[] = []): number[] {
    const changed: { sheet: number; key: number }[] = []
    const readers = [...grew]
    for (const now of this.wb.tables) {
      const was = before.find((x) => x.part === now.part)
      if (!was || was === now) continue
      const sheet = this.wb.sheets.findIndex((s) => s.name === now.sheet)
      if (sheet < 0) continue
      for (let r = now.r0; r <= Math.max(was.r1, now.r1); r++) {
        // (a row that came or went is all of the table's; of the others, the columns that did)
        const from = r > Math.min(was.r1, now.r1) ? now.c0 : Math.min(was.c1, now.c1) + 1
        for (let c = from; c <= Math.max(was.c1, now.c1); c++) changed.push({ sheet, key: r * MAX_COL + c })
      }
      for (const f of this.wb.calc.tableResized(was, now)) readers.push(f)
    }
    return [...new Set([...this.lastRecalc, ...this.wb.calc.recalc(changed, readers, true, true)])]
  }

  /**
   * `growTable` taken back (`which` 'prev') or made again by an operation of a room, told from the sheet as it is when
   * it is applied, so the same in every copy. Taken back, the table gives up only rows and columns that growth took in,
   * from its edge inward, and keeps a column that a formula names (nobody's formula is made to read `#REF!`); made
   * again, it takes in those that still touch it. The cells of what stays are left as they are.
   */
  private async regrow(ch: Change, g: Grown, which: 'prev' | 'next') {
    const t = this.tableNamed(g.table)
    const take = which === 'next'
    if (!t?.part || t.sheet !== this.wb.sheets[ch.sheet].name || !this.wb.pkg.has(t.part)) return
    const d = this.sheet(ch.sheet)
    const to = { r0: t.r0, c0: t.c0, r1: t.r1, c1: t.c1 }
    const xml = await this.wb.pkg.text(t.part)
    if (take) {
      const span = (spans: [number, number][], edge: number): [number, number] | undefined => {
        const s = spans.find(([a, b]) => a <= edge + 1 && b > edge)
        return s && [edge + 1, s[1]]
      }
      Object.assign(to, reach(t, span(g.rows, t.r1), span(g.cols, t.c1), (r, c) => this.filledCell(d, r, c), this.inWay(d, t)))
    } else {
      // (a table keeps a data row and a column)
      while (!t.totals && to.r1 > t.r0 + t.headers && within(g.rows, to.r1)) to.r1--
      while (to.c1 > t.c0 && within(g.cols, to.c1) && !(await this.reliedOn(ch, t, to, xml))) to.c1--
    }
    // the cells of the rows and columns that stay in the table (or, made again, do not come into it) are not touched
    ch.cells = ch.cells.filter((cell) => {
      const r = Math.floor(cell.key / MAX_COL)
      const c = cell.key % MAX_COL
      if (!within(g.rows, r) && !within(g.cols, c)) return true
      return (r <= to.r1 && c <= to.c1) === take
    })
    if (g.rows.length && to.r1 === t.r1) {
      delete ch.rules
      delete ch.others
    }
    const calcs = calculatedColumns(xml)
    const formulas = new Map<number, string | null>()
    for (const [col, prev, next] of g.calc) {
      if (!take && within(g.cols, col)) continue
      const [was, will] = take ? [prev, next] : [next, prev]
      if ((calcs[col - t.c0] ?? null) === was) formulas.set(col - t.c0, will)
    }
    // (the header cells name the columns once they are written: these names hold until then)
    const said = new Map(g.names)
    const places = Array.from({ length: Math.max(0, to.c1 - t.c1) }, (_, i) => t.columns.length + i)
    const names = headerNames(places, (i) => said.get(t.c0 + i) ?? '', t.columns)
    const next = reshapeTable(xml, to, t.totals, places.map((i) => names.get(i)!), formulas)
    if (next !== xml) {
      ch.parts = [which === 'prev' ? { path: t.part, prev: next, next: xml } : { path: t.part, prev: xml, next }]
      const book = this.retabled(t, next)
      ch.book = which === 'prev' ? { before: book.after, after: book.before } : book
      ch.grown = g
    }
    if (to.r1 === t.r1) return
    const edits = g.cf ? await this.cfResized(ch.sheet, t, t.c1, t.r1 - t.totals, to.r1 - t.totals) : []
    if (g.refs) {
      const by: Transform = { kind: 'grow', op: growOf(t, to.r1 - t.totals) }
      // (on what the growth itself changes, which is not in place yet)
      const ref: RefChange = { kind: 'sections', edits }
      const made: Change = { sheet: ch.sheet, cells: [], range: ch.range, ...(next !== xml ? { parts: [{ path: t.part, prev: xml, next }] } : {}) }
      if (next !== xml) this.wb.pkg.setPart(t.part, next)
      if (edits.length) this.follow(ref)
      addParts(made, (await followParts(this.wb.pkg, by, this.wb.sheets, this.wb.mainPath)).parts)
      edits.push(...(await followChange(await this.tailsOf(), by, async () => undefined)))
      this.unfollow(ref)
      for (const p of made.parts ?? []) this.wb.pkg.setPart(p.path, p.prev)
      if (made.parts) {
        ch.parts = which === 'prev' ? made.parts.map((p) => ({ path: p.path, prev: p.next, next: p.prev })) : made.parts
        if (made.parts.some((p) => p.path === this.wb.mainPath)) ch.book = await this.bookAfter(ch.parts, which)
      }
    }
    if (edits.length) ch.ref = { kind: 'sections', edits: turned(edits, which) }
  }

  /**
   * Whether something names the last column of table `t` cut to `to`, so that the column cannot be given back: a formula
   * of a cell (other than those the taking back empties), a defined name, a chart, another column's formula, a rule.
   */
  private async reliedOn(ch: Change, t: TableInfo, to: Range, xml: string): Promise<boolean> {
    const renames: ColumnRename[] = [{ table: t.name, from: t.columns[to.c1 - t.c0], to: null }]
    const rename = columnRenamer(renames)
    const goes = new Set<number>()
    const d = this.sheet(ch.sheet)
    for (const c of ch.cells) {
      const r = Math.floor(c.key / MAX_COL)
      const col = c.key % MAX_COL
      if ((col >= to.c1 || r > to.r1) && this.sameContent(getEntry(d, r, col), d.formulas.get(c.key), c.next, c.nextF)) goes.add(c.key)
    }
    await this.allSheets()
    for (const [sheet, x] of this.wb.sheetsData) {
      for (const [key, f] of x.formulas) {
        if (!f.includes('[') || (sheet === ch.sheet && goes.has(key))) continue
        if (rename(f, tableAt(this.wb, x, Math.floor(key / MAX_COL), key % MAX_COL)) !== f) return true
      }
      if (mapValidations(x.validations, (f) => rename(f)).some((v, i) => v !== x.validations[i])) return true
    }
    const by: Transform = { kind: 'columns', renames }
    // (what the column says of itself goes with it)
    const cut = (part: string) => reshapeTable(part, { ...to, c1: to.c1 - 1 }, t.totals, [], new Map())
    const { parts } = await followParts(this.wb.pkg, by, this.wb.sheets, this.wb.mainPath)
    if (parts.some((p) => p.path !== t.part || cut(p.next) !== cut(xml))) return true
    return (await followChange(await this.tailsOf(), by, async () => undefined)).length > 0
  }

  /**
   * Throws unless `source` names cells for a list: a range, a name the workbook has, or a formula that gives a range.
   * Excel does not open a file whose list reads anything else: `Pen Book` is the cells two names have in common.
   */
  private listSource(sheet: number, source: string): void {
    const sheets = new Set(this.wb.sheets.map((s) => s.name.toLowerCase()))
    // (a sheet of another workbook is not for this one to know)
    const there = (name: string | undefined) => name === undefined || name.startsWith('[') || sheets.has(name.toLowerCase())
    const cells = (a: Ast): boolean => {
      switch (a.type) {
        case 'ref':
          return there(a.ref.sheet)
        case 'range':
          return cells(a.left) && cells(a.right)
        case 'name': {
          if (ofAnotherBook(a.sheet)) return true
          const own = a.sheet === undefined ? sheet : this.wb.sheets.findIndex((s) => s.name.toLowerCase() === a.sheet!.toLowerCase())
          if (this.wb.names.get(a.name.toLowerCase())?.some((n) => n.local === undefined || n.local === own)) return true
          // (a table, or a column of one: Excel has neither here as it is, the file gets it through INDIRECT, see `ruleForFile`)
          return (a.sheet === undefined || a.sheet === THIS_BOOK) && !!this.tableNamed(parseStructured(a.name)?.table ?? a.name)
        }
        case 'call':
          return a.name === INTERSECT ? a.args.every(cells) : LIST_FUNCTIONS.has(a.name)
        default:
          return false
      }
    }
    let ast: Ast | undefined
    try {
      ast = parseFormula(source.trim().replace(/^=/, ''))
    } catch {
      // (said below)
    }
    if (!ast || !cells(ast)) throw new Error(LIST_SOURCE_BAD)
  }

  /** the style table grew: stores it, re-derives its css and returns the entries added after the first `before` */
  private restyled(ed: StyleEditor, before: number): NonNullable<XlsxEditResult['styles']> {
    const xml = ed.xml()
    this.wb.pkg.setPart(this.stylesPath!, xml)
    this.wb.styles = parseSheetStyles(parseXml(xml), this.wb.theme, this.wb.checkboxes)
    return this.wb.styles.xfs.slice(before).map((x, i) => ({ index: before + i, css: x.css, format: x.numFmt, ...(x.local ? { local: x.local } : {}) }))
  }

  /**
   * Sheets read from their file by pages: the rows an edit touches, and the rows read by the formulas it adds or
   * whose value it changes, are in memory first (throws when they cannot all be).
   */
  private async prepare(sheet: number, d: SheetData, inputs: CellInput[]): Promise<void> {
    if (!this.paged()) return
    // the rows edited, in runs (an edit far down and one at the top are two)
    const rows = [...new Set(inputs.map((i) => i.r))].sort((a, b) => a - b)
    const gap = d.pages?.size ?? 1
    const edited: [number, number][] = []
    for (let i = 0; i < rows.length; ) {
      let j = i
      while (j + 1 < rows.length && rows[j + 1] - rows[j] <= gap) j++
      edited.push([rows[i], rows[j]])
      i = j + 1
    }
    const changed = inputs.map((i) => ({ sheet, key: i.r * MAX_COL + i.c }))
    const added = inputs.filter((i) => i.input.length > 1 && i.input.startsWith('=')).map((i) => ({ sheet, key: i.r * MAX_COL + i.c, text: i.input.slice(1) }))
    await this.hold(this.wb.calc.reads(changed, added), d, edited)
  }

  private paged(): boolean {
    for (const d of this.wb.sheetsData.values()) if (d.pages) return true
    return false
  }

  /**
   * The rows of `reads` in memory, with those of `d` an edit is about to write (`edited`): all of a sheet's at once,
   * so that reading some does not let others go.
   */
  private async hold(reads: { sheet: number; r0: number; r1: number }[], d?: SheetData, edited: [number, number][] = [], lease = this.lease): Promise<void> {
    const spans = new Map<SheetData, [number, number][]>()
    if (d?.pages) spans.set(d, [])
    for (const need of reads) {
      const x = this.wb.sheetsData.get(need.sheet)
      if (!x?.pages || need.r1 < need.r0) continue
      let list = spans.get(x)
      if (!list) spans.set(x, (list = []))
      list.push([need.r0, need.r1])
    }
    for (const [x, list] of spans) {
      const mine = x === d ? edited : []
      if (!this.unchecked) {
        await x.pages!.ensureAll(list, mine, lease)
        continue
      }
      // An operation of a room is applied as it was where it was made: not refused here for the memory it takes. The rows
      // it writes are needed, all of the sheet if it must be; those a formula reads are where they fit (`recompute` says
      // of the others that they do not).
      const spans = [[...list, ...mine], mine].find((s) => x.pages!.fits(s))
      if (spans) await x.pages!.ensureAll(spans, [], lease)
      else await this.holdWhole(x)
    }
  }

  /** the sheets, read from their files by pages before, that an operation of a room had held whole (see `holdWhole`) */
  private madeWhole = new Set<SheetData>()

  /**
   * `d`, whose rows are read from its file by pages, is held whole from here on: for an operation of the room that moves
   * its rows, or writes more of them than the pages may hold. It was made by someone who has the sheet whole: who joined
   * from a snapshot, a workbook, has no text file to read pages of. A copy that left it out would hold another document.
   */
  private async holdWhole(d: SheetData): Promise<void> {
    await d.pages?.all()
    if (!d.pages) return
    d.pages = undefined
    this.madeWhole.add(d)
  }

  /** the sheets that are held whole since this was asked last, their formulas computed again: some read more than there was room for */
  tookWhole(): { sheets: number[]; recalc: number[] } | undefined {
    if (!this.madeWhole.size) return
    const sheets = [...this.madeWhole].map((d) => this.indexOf(d)).filter((i) => i >= 0)
    this.madeWhole.clear()
    return { sheets, recalc: this.recalcAll() }
  }

  /** what the edit under way has brought into memory, to stay there until it is made */
  private lease?: PageLease

  private async holding<T>(run: () => Promise<T>): Promise<T> {
    if (this.lease) return run()
    const lease = (this.lease = new PageLease())
    try {
      return await run()
    } finally {
      this.lease = undefined
      lease.release()
    }
  }

  /** the rows an edit writes are in memory, and there is room to hold them after it (see `RowPages.ensureAll`) */
  private writable(d: SheetData, r0: number, r1: number): Promise<void> {
    return this.hold([], d, [[r0, r1]])
  }

  /**
   * After a change: formulas that were computed again while rows they read were not in memory (a sheet read from its
   * file by pages) kept their values. They are computed with their rows now (`Calc.computeUnread`); one that reads
   * more than fits shows #VALUE!, and a warning says so (`onWarning`).
   */
  async recompute<T extends XlsxEditResult | null>(res: T): Promise<T> {
    const unread = this.wb.calc.takeUnread()
    if (!unread.length) return res
    // (one formula's rows at a time: what did not fit with the others' does alone)
    const lease = new PageLease()
    const hold = (reads: { sheet: number; r0: number; r1: number }[]) => {
      lease.release()
      return this.hold(reads, undefined, [], lease)
    }
    const { sheets, failed } = await this.wb.calc.computeUnread(unread, hold).finally(() => lease.release())
    if (res) res.recalc = [...new Set([...(res.recalc ?? []), ...sheets])]
    if (failed) this.onWarning?.('Some formulas read more rows than can be held in memory: they show #VALUE!')
    return res
  }

  /** told what a user should know of an edit that was made */
  onWarning?: (text: string) => void

  private async styles(): Promise<StyleEditor> {
    if (!this.styleEd) {
      this.stylesPath = stylesPartOf(this.wb.pkg, this.wb.rels) ?? DEFAULT_STYLES_PART
      const xml = this.wb.pkg.has(this.stylesPath)
        ? await this.wb.pkg.text(this.stylesPath)
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>'
      this.styleEd = new StyleEditor(xml)
      this.styleEd.onNumFmt = () => this.countFormats()
    }
    return this.styleEd
  }

  /**
   * Formats the cells of `range`. Whole columns (or the whole sheet) and whole rows take the format as their own,
   * as in Excel: the cells they have get it one by one, the rest through the column's / row's style, which a cell
   * typed there later takes. The format of every cell before and after is kept by cell (`Change.restyle`).
   */
  async format(sheet: number, range: Range, given: FmtPatchX): Promise<XlsxEditResult> {
    return this.holding(() => this.formatted(sheet, range, given))
  }

  /** `format` of one range, or of several as one step of undo, each with an outline of its own */
  async formatAll(sheet: number, ranges: Range | Range[], patch: FmtPatchX): Promise<XlsxEditResult> {
    if (!Array.isArray(ranges)) return this.format(sheet, ranges, patch)
    return (await this.sheetOps(ranges, (range) => this.format(sheet, range, patch)))!
  }

  private async formatted(sheet: number, range: Range, given: FmtPatchX): Promise<XlsxEditResult> {
    await this.ready()
    const d = this.sheet(sheet)
    this.denySheet(d, 'formatCells', 'formatting cells')
    // (what protection does to a cell is the protection's own: were it changed under it, whoever may format cells
    // could read a hidden formula and write over a locked cell. In a room every copy refuses it alike)
    if (d.protection && (given.locked !== undefined || given.hidden !== undefined)) throw new Error('This sheet is protected: what protection does to a cell cannot be changed. Unprotect the sheet (in Excel) to change it.')
    const ed = await this.styles()
    const wholeCols = range.r0 === 0 && range.r1 >= MAX_ROWS - 1
    const wholeRows = !wholeCols && range.c0 === 0 && range.c1 >= MAX_COL - 1
    const R = wholeCols || wholeRows ? this.used(d, range) : range
    const before = this.wb.styles.xfs.length
    // (the rows the filter hides keep their formats, those beside the range too; an outline goes around the rows formatted)
    const skip = isRuns(given.skip, d.rowLimit) ? given.skip : this.filteredRows(d, Math.max(0, range.r0 - 1), range.r1 + 1)
    const blocks = rowsLeft(range, skip)
    const outline = blocks.length ? { ...range, r0: blocks[0].r0, r1: blocks[blocks.length - 1].r1 } : range
    // (a format given as content is this workbook's entry for it: the index it has here, not the sender's)
    const { style, skip: _, ...bare } = given
    const patch: FmtPatch = style ? { ...bare, xf: ed.adopt(style) } : bare
    const block = patch.block && blockOf(patch.block, blocks, range.c0, (st, styles) => {
      if (styles) return typeof styles[st]?.xf === 'string' ? ed.adopt(styles[st]) : 0
      return Number.isInteger(st) && st >= 0 && st < before ? st : 0
    })
    // Every format a cell, a column or a row is given here goes through this: on a protected sheet it takes the look and
    // keeps its own protection, however the format came (painted, repeated, cleared)
    const kept = (s: number, st: number) => (d.protection ? ed.protectedAs(s, st) : s)
    const styled = (st: number, r: number, c: number): number => kept(cleared(asked(st, r, c), r, c), st)
    const edges = blocks.length ? outerEdges(patch) : {}
    const merged = edges.bottom === null || edges.right === null ? mergeAt(d.merges) : undefined
    // (the first cell of a merged one gives its lines to the whole of it, those on its far sides too: see `givenBorder`)
    const cleared = (st: number, r: number, c: number): number => {
      const m = merged?.(r, c)
      if (!m || m.r0 !== r || m.c0 !== c) return st
      if (edges.bottom === null && m.r1 === outline.r1) st = ed.facing(st, 'bottom', null)
      return edges.right === null && m.c1 === outline.c1 ? ed.facing(st, 'right', null) : st
    }
    const asked = (st: number, r: number, c: number): number => {
      if (patch.clear) return 0
      if (block) return block.cell(r, c)
      if (patch.xf !== undefined) return patch.xf
      if (patch.lines) return ed.derive(st, { ...patch, edges: edgesAt(patch.lines, outline, r, c) } as FmtPatch)
      if (!patch.border) return ed.derive(st, patch)
      const sides = borderSides(patch.border, outline, r, c)
      return Object.keys(sides).length ? ed.derive(st, { ...patch, sides } as FmtPatch) : st
    }
    // the format of a column / row itself: no borders but those every cell gets
    const own = (st: number, line = range.c0): number => kept(askedOfLine(st, line), st)
    const askedOfLine = (st: number, line: number): number => {
      if (patch.clear) return 0
      if (patch.xf !== undefined) return patch.xf
      if (patch.lines) {
        // the column's (row's) place in the range, and a row in its middle: of the far edges its cells get theirs
        const edges = wholeCols ? edgesAt(patch.lines, { ...range, r0: -1, r1: Infinity }, 0, line) : edgesAt(patch.lines, { ...range, c0: -1, c1: Infinity }, line, 0)
        return ed.derive(st, { ...patch, edges } as FmtPatch)
      }
      if (!patch.border) return ed.derive(st, patch)
      if (patch.border !== 'all' && patch.border !== 'none') return st
      const on = patch.border === 'all'
      return ed.derive(st, { ...patch, sides: { top: on, bottom: on, left: on, right: on } } as FmtPatch)
    }
    const keys: number[] = []
    const was: number[] = []
    const now: number[] = []
    const over = mergeAt(d.merges)
    /** by the format of the place and of the first cell of the merged one it is in: the format of a cell made there (`farLines`) */
    const lined = new Map<string, number>()
    const madeAt = (st: number, r: number, c: number): number => {
      const m = over(r, c)
      if (!m || (r !== m.r1 && c !== m.c1)) return st
      const k = `${st},${this.lockStyleAt(d, m.r0, m.c0)},${r === m.r1},${c === m.c1}`
      let x = lined.get(k)
      if (x === undefined) lined.set(k, (x = this.farLines(d, ed, m, r, c, st)))
      return x
    }
    const drop = (r: number, c: number) => (keys.push(r * MAX_COL + c), was.push(PLAIN), now.push(-1))
    const put = (r: number, c: number, st: number, exists: boolean, under?: number) => {
      const from = exists || !d.merges.length || patch.clear ? st : madeAt(st, r, c)
      const s = styled(from, r, c)
      // (a place without a cell shows the format of its row / column: no cell is made to say the same,
      // unless a row is about to take a different format of its own over a styled column)
      if (s === from && (under === undefined || s === under)) return
      keys.push(r * MAX_COL + c)
      was.push(exists ? st : -1)
      now.push(s)
    }
    // Whole columns of a sheet read by pages: the cells that have their column's format follow it, those of the file
    // among them whether in memory or not (`followColumns`); only the ones with a format of their own are written.
    // (An outline gives rows different borders, and rows a filter hides keep their format: those take every row.)
    // (not where each cell's number goes by its format: all of them are read)
    const follows = !!d.pages && !d.asShown && wholeCols && !skip.length && !block && !patch.lines && (!!patch.clear || patch.xf !== undefined || !patch.border || patch.border === 'all' || patch.border === 'none')
    const near = this.nearRows(d, outline, edges, wholeCols)
    if (!follows) await this.writable(d, Math.min(R.r0, near.r0), Math.max(R.r1, near.r1))
    else if (range.c0 > 0 || range.c1 < MAX_COL - 1) {
      // (some columns get a cell where a row has a format of its own, which may be in a row of the file)
      const styled = [...d.rowAttrs].filter(([, a]) => a.x?.customFormat === '1' || a.x?.customFormat === 'true')
      await this.hold([], d, styled.map(([r]): [number, number] => [r, r]))
    }
    // (the first cells of merged ones that begin above, whose lines a cell made here takes; all of one formatted by its first cell)
    const box = R.r0 === R.r1 && R.c0 === R.c1 ? over(R.r0, R.c0) : undefined
    if (box && box.r0 === R.r0 && box.c0 === R.c0) await this.writable(d, box.r0, box.r1)
    else if (d.pages) {
      const heads = d.merges.filter((m) => m.r1 >= R.r0 && m.r0 <= R.r1 && m.c1 >= R.c0 && m.c0 <= R.c1 && (follows || m.r0 < R.r0)).map((m): [number, number] => [m.r0, m.r0])
      if (heads.length) await this.hold([], d, heads)
    }
    const lay = wholeCols || wholeRows ? layoutState(d) : undefined
    if (!wholeCols && !wholeRows) {
      const count = (R.r1 - R.r0 + 1) * (R.c1 - R.c0 + 1)
      if (count > MAX_CELLS_AT_ONCE) throw new Error(`Too many cells to format at once (${count.toLocaleString()}): select whole columns or rows instead`)
      for (let r = R.r0; r <= R.r1; r++) {
        if (inRuns(skip, r)) continue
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
      // (the columns' own format first, then the cells': a copy that reads the sheet by pages writes fewer cells, and
      // must give the table of formats its entries in the same order, for they are told by number in the state)
      const lastCol = Math.min(range.c1, MAX_COL - 1)
      // (a block gives each column, and each row, the format of its place in it)
      if (wholeCols && block && block.width > 1) for (let c = range.c0; c <= lastCol; c++) setColStyle(d, c, c, (st) => kept(block.col(c), st))
      else if (wholeCols && patch.lines) {
        // (the first and the last column have edges of their own)
        const parts = [[range.c0, range.c0], [range.c0 + 1, lastCol - 1], [Math.max(range.c0 + 1, lastCol), lastCol]]
        for (const [a, b] of parts) if (a <= b) setColStyle(d, a, b, (st) => own(st, a))
      } else if (wholeCols) setColStyle(d, range.c0, lastCol, block ? (st) => kept(block.col(range.c0), st) : (st) => own(st))
      const before = (c: number) => Number(lay!.colInfo!.find((ci) => ci.min <= c && c <= ci.max)?.x?.style ?? 0) || 0
      // (the columns beside them: their own format too, see `beside`)
      if (wholeCols) {
        for (const side of ['left', 'right'] as const) {
          const c = side === 'left' ? range.c0 - 1 : range.c1 + 1
          const line = edges[side]
          if (line === undefined || c < 0 || c >= MAX_COL) continue
          const st = kept(ed.facing(before(c), BESIDE[side].side, line), before(c))
          if (st !== before(c)) setColStyle(d, c, c, () => st)
        }
      }
      // A block may give a format to places that have no cell yet: those of its own rows (columns) are all looked at
      let made = 0
      // the last row and column so looked at
      let [done, across] = [-1, -1]
      if (block) {
        ;[done, across] = wholeCols ? [Math.min(MAX_ROWS, block.height) - 1, lastCol] : [Math.min(range.r1, MAX_ROWS - 1), Math.min(lastCol, range.c0 + block.across - 1)]
        if ((done - range.r0 + 1) * (across - range.c0 + 1) > MAX_CELLS_AT_ONCE) throw new Error('Too many cells to format at once: select fewer rows or columns')
        for (let r = range.r0; r <= done; r++) {
          if (inRuns(skip, r)) continue
          for (let c = range.c0; c <= across; c++) {
            const e = getEntry(d, r, c)
            put(r, c, e ? e[2] : this.defaultAt(d, r, c), !!e)
          }
        }
      }
      // the cells there are
      for (let r = R.r0; r <= R.r1; r++) {
        const row = d.rows[r]
        if (!row || inRuns(skip, r) || (wholeCols && r <= done)) continue
        for (let k = colAt(row, wholeRows && done >= 0 ? across + 1 : R.c0); k < row.length && (row[k] as number) <= R.c1; k += 4) {
          const c = row[k] as number
          if (follows && row[k + 3] === before(c)) continue
          if (row[k + 1] === T_EMPTY && !row[k + 3] && !d.formulas.has(r * MAX_COL + c) && d.xtra.get(r * MAX_COL + c)?.c === undefined) {
            // (one that says nothing here, left by a sort, is no cell: it takes no format)
            if (plainAt(d, r, String(before(c)))) {
              drop(r, c)
              continue
            }
          }
          put(r, c, row[k + 3] as number, true)
        }
      }
      const rowStyle = (a: RowAttrs | undefined) => (a?.x && (a.x.customFormat === '1' || a.x.customFormat === 'true') ? Number(a.x.s ?? 0) || 0 : undefined)
      if (wholeCols) {
        const sheetWide = range.c0 === 0 && range.c1 >= MAX_COL - 1
        // where a row has a format of its own, that one shows in its empty cells: the whole sheet changes it too,
        // some columns get a cell there (as Excel writes them)
        for (const [r, a] of d.rowAttrs) {
          const st = rowStyle(a)
          if (st === undefined || inRuns(skip, r)) continue
          if (sheetWide) d.rowAttrs.set(r, { ...a, x: { ...a.x, s: String(block ? kept(block.row(r), st) : own(st, r)), customFormat: '1' } })
          else for (let c = range.c0; r > done && c <= range.c1 && made < MAX_CELLS_MADE; c++) if (!getEntry(d, r, c)) (put(r, c, st, false), made++)
          d.dirtyRows.add(r)
        }
        if (follows) followColumns(d.rows, lay!.colInfo!, d.colInfo)
      } else {
        const last = Math.min(range.r1, MAX_ROWS - 1)
        if (last - range.r0 + 1 > MAX_CELLS_MADE) throw new Error('Too many rows to format at once: select the whole sheet instead')
        // the columns with a format of their own keep it under the row's: a cell where they cross (not for a format of the whole sheet's width)
        const cols = d.colInfo.filter((ci) => ci.x?.style && ci.max - ci.min < 1024)
        for (let r = range.r0; r <= last; r++) {
          if (inRuns(skip, r)) continue
          const a = d.rowAttrs.get(r)
          const st = rowStyle(a)
          const next = block ? kept(block.row(r), st ?? 0) : own(st ?? 0, r)
          for (const ci of cols) for (let c = ci.min; c <= ci.max && made < MAX_CELLS_MADE; c++) if (st === undefined && !getEntry(d, r, c) && !(block && c <= block.last)) (put(r, c, Number(ci.x!.style) || 0, false, next), made++)
          d.rowAttrs.set(r, { ...(a ?? {}), x: { ...(a?.x ?? {}), s: String(next), customFormat: '1' } })
          d.dirtyRows.add(r)
        }
      }
      // An empty cell that said it has no format where its row or its column had one says nothing once that is gone: it
      // goes in this step, whose Undo brings it back in every copy, also one that read the file saved in between. (So
      // does one under a block of formats, and in a row a filter hides.)
      const set = new Set(keys)
      const changed = layoutDelta(lay!, layoutState(d))
      if (changed) for (const key of idleCells(d, changed, (r, c) => plainAt(d, r, colStyleOf(d, c)))) if (!set.has(key)) drop(Math.floor(key / MAX_COL), key % MAX_COL)
    }
    const facing = this.beside(d, ed, outline, edges, skip, wholeCols, wholeRows, follows ? lay!.colInfo : undefined)
    for (const [key, x] of facing) if (x.now !== x.was) (keys.push(key), was.push(x.cell ? x.was : -1), now.push(kept(x.now, x.was)))
    if (box && box.r0 === R.r0 && box.c0 === R.c0 && keys[0] === R.r0 * MAX_COL + R.c0) {
      const had = new Set(keys)
      for (const x of this.boxed(d, ed, box, this.lockStyleAt(d, R.r0, R.c0), now[0], (key) => had.has(key))) (keys.push(x.key), was.push(x.was), now.push(x.now))
    }
    if (keys.length > MAX_CELLS_AT_ONCE * 2) throw new Error(`Too many cells to format at once (${keys.length.toLocaleString()})`)
    // (the new formats are read first: the step looks at what they ask of a row's height, and a cell may hold another
    // number in its new one)
    const added = this.restyled(ed, before)
    const cells = d.asShown ? this.reformatted(d, sheet, keys, was, now) : []
    const restyle = { keys: Float64Array.from(keys), before: Int32Array.from(was), after: Int32Array.from(now) }
    this.restyle(d, restyle, 'next')
    if (cells.length) this.apply(d, cells, 'next')
    else this.lastRecalc = []
    this.reshow(d, sheet, keys)
    const res = this.record(sheet, cells, range, lay && layoutDelta(lay, layoutState(d)), restyle)
    if (wholeCols) this.undoStack[this.undoStack.length - 1].byColumn = follows
    res.styles = added
    return skipping(res, skip)
  }

  /** the rows `beside` reads: those next to the range, and all of a merged cell it meets there */
  private nearRows(d: SheetData, R: Range, edges: ReturnType<typeof outerEdges>, wholeCols: boolean): { r0: number; r1: number } {
    const out = { r0: R.r0, r1: R.r1 }
    if (wholeCols || !Object.keys(edges).length) return out
    if (edges.top !== undefined) out.r0 = Math.max(0, R.r0 - 1)
    if (edges.bottom !== undefined) out.r1 = Math.min(d.rowLimit - 1, R.r1 + 1)
    const [r0, r1] = [out.r0, out.r1]
    for (const m of d.merges) {
      if (m.r1 < r0 || m.r0 > r1 || m.c1 < R.c0 - 1 || m.c0 > R.c1 + 1) continue
      out.r0 = Math.min(out.r0, m.r0)
      out.r1 = Math.max(out.r1, m.r1)
    }
    return out
  }

  /**
   * An edge two cells share is one line, though the format of each has a side of its own there: where the outer edge
   * of a range is given a line, or loses it, the cell on the other side of that edge follows, on that side alone. A
   * line it has there becomes the one given, or goes; a cell without a line there is not touched (what is drawn is the
   * same, and none is made). As for the cells of the range, the rows a filter hides (`skip`) are left as they are.
   *
   * A merged cell shows the line of its first cell on a whole side where the cells of that side have none: to take it
   * from a part of the side, the other cells of the side get it as their own.
   *
   * What is returned are the cells beside `R` that have, or get, a format of their own, by key; the rows' own formats
   * are changed here. `cols`: the columns as they were, where the cells that have their column's format follow it.
   */
  private beside(d: SheetData, ed: StyleEditor, R: Range, edges: ReturnType<typeof outerEdges>, skip: RowRuns, wholeCols: boolean, wholeRows: boolean, cols: ColInfo[] | undefined): Map<number, { was: number; now: number; cell: boolean }> {
    const out = new Map<number, { was: number; now: number; cell: boolean }>()
    const sides = Object.keys(edges) as EdgeSide[]
    if (!sides.length) return out
    const merged = mergeAt(d.merges)
    const ownRow = (r: number) => {
      const a = d.rowAttrs.get(r)
      return a?.x && (a.x.customFormat === '1' || a.x.customFormat === 'true') ? Number(a.x.s ?? 0) || 0 : undefined
    }
    const at = (r: number, c: number) => {
      const key = r * MAX_COL + c
      let x = out.get(key)
      if (!x) {
        const e = getEntry(d, r, c)
        const st = e ? e[2] : this.defaultAt(d, r, c)
        out.set(key, (x = { was: st, now: st, cell: !!e }))
      }
      return x
    }
    const face = (r: number, c: number, side: EdgeSide, line: BorderLine | null) => {
      const x = at(r, c)
      x.now = ed.facing(x.now, side, line)
    }
    for (const of of sides) {
      const line = edges[of]!
      const { side, dr, dc } = BESIDE[of]
      const across = dr !== 0
      // the row (column) beside the range
      const near = across ? (dr < 0 ? R.r0 - 1 : R.r1 + 1) : dc < 0 ? R.c0 - 1 : R.c1 + 1
      if (near < 0 || near >= (across ? d.rowLimit : MAX_COL) || (across ? wholeCols || inRuns(skip, near) : wholeRows)) continue
      const parts = new Map<Merge, Set<number>>()
      const meet = (i: number) => {
        const [r, c] = across ? [near, i] : [i, near]
        const m = merged(r, c)
        // (a cell inside a merged one that goes on into the range has no edge there)
        if (m && near !== (side === 'top' ? m.r0 : side === 'bottom' ? m.r1 : side === 'left' ? m.c0 : m.c1)) return
        if (!m) return face(r, c, side, line)
        let has = parts.get(m)
        if (!has) parts.set(m, (has = new Set()))
        has.add(i)
      }
      if (across && wholeRows) {
        // (the row's own format, or where it has none that of the columns that have one, then its cells)
        // (columns that have one format all, the whole sheet formatted: the row gets it as its own, not a cell in each)
        const st = ownRow(near) ?? columnsFormat(d.colInfo)
        const a = d.rowAttrs.get(near)
        const to = st === undefined ? undefined : ed.facing(st, side, line)
        for (const ci of st === undefined ? d.colInfo : []) if (ci.x?.style && ci.max - ci.min < 1024 && ed.lineAt(Number(ci.x.style) || 0, side)) for (let c = ci.min; c <= ci.max; c++) if (!getEntry(d, near, c)) meet(c)
        const row = d.rows[near]
        for (let k = 0; row && k < row.length; k += 4) meet(row[k] as number)
        for (const m of d.merges) if (m.r0 <= near && near <= m.r1) meet(m.c0)
        if (to !== undefined && to !== st) {
          d.rowAttrs.set(near, { ...a, x: { ...a?.x, s: String(d.protection ? ed.protectedAs(to, st!) : to), customFormat: '1' } })
          d.dirtyRows.add(near)
        }
      } else if (!across && wholeCols) {
        const style = cols && (Number(cols.find((ci) => ci.min <= near && near <= ci.max)?.x?.style ?? 0) || 0)
        for (let r = 0; r < d.rows.length; r++) {
          const e = d.rows[r] && !inRuns(skip, r) ? getEntry(d, r, near) : undefined
          if (e && !(style !== undefined && e[2] === style && !merged(r, near))) meet(r)
        }
        for (const r of d.rowAttrs.keys()) {
          const st = ownRow(r)
          if (st !== undefined && !inRuns(skip, r) && !getEntry(d, r, near) && ed.lineAt(st, side)) meet(r)
        }
        for (const m of d.merges) if (m.c0 <= near && near <= m.c1 && !inRuns(skip, m.r0)) meet(m.r0)
      } else if (across) for (let c = R.c0; c <= R.c1; c++) meet(c)
      else for (let r = R.r0; r <= R.r1; r++) if (!inRuns(skip, r)) meet(r)
      for (const [m, has] of parts) {
        const place = (i: number): [number, number] => (across ? [near, i] : [i, near])
        const own = ed.lineAt(at(m.r0, m.c0).now, side)
        const [from, to] = across ? [m.c0, m.c1] : [m.r0, m.r1]
        const first = across ? m.c0 : m.r0
        // (is the first cell on that side of it?)
        const onIt = near === (across ? m.r0 : m.c0)
        const all = across ? wholeRows : wholeCols
        if (own && (!line || (onIt && has.has(first)))) {
          // the line of the whole side, for the cells of it that are not beside the range
          for (let i = from; i <= to && !all && to - from < MAX_CELLS_MADE; i++) {
            if (has.has(i)) continue
            const [r, c] = place(i)
            if (onIt && i === first) {
              // (it gives its line to all: that goes to the cell on the other side of the edge)
              const x = at(r - dr, c - dc)
              const back = OPPOSITE[side]
              if (!ed.lineAt(x.now, back)) x.now = ed.withSides(x.now, { [back]: own })
            } else if (!ed.lineAt(at(r, c).now, side)) at(r, c).now = ed.withSides(at(r, c).now, { [side]: own })
          }
          const x = at(m.r0, m.c0)
          x.now = onIt && line ? ed.facing(x.now, side, line) : ed.facing(x.now, side, null)
        }
        for (const i of has) face(...place(i), side, line)
      }
    }
    // (a cell made here on the far edge of a merged one has the lines of its other side)
    const others = (['right', 'bottom'] as EdgeSide[]).filter((side) => !sides.some((of) => BESIDE[of].side === side))
    if (others.length) for (const [key, x] of out) if (!x.cell && x.now !== x.was) x.now = this.farLines(d, ed, merged(Math.floor(key / MAX_COL), key % MAX_COL), Math.floor(key / MAX_COL), key % MAX_COL, x.now, others)
    return out
  }

  /**
   * What the cells of `range` have of their formats, for a dialog that shows and changes them: a value they differ in
   * is left out. Of a range too large to walk (whole rows or columns, the sheet), the cells there are and the formats
   * of the rows and columns themselves.
   */
  async formatOf(sheet: number, range: Range): Promise<CellFormat> {
    await this.ready()
    const d = this.sheet(sheet)
    const ed = await this.styles()
    const R = { r0: range.r0, c0: range.c0, r1: Math.min(range.r1, MAX_ROWS - 1), c1: Math.min(range.c1, MAX_COL - 1) }
    const walk = (R.r1 - R.r0 + 1) * (R.c1 - R.c0 + 1) <= MAX_CELLS_AT_ONCE
    const last = walk ? R : { ...R, ...this.used(d, R) }
    await this.wb.ensure(d, R.r0, Math.min(R.r1, last.r1))
    // each format once for each place it has in the range: which edges of it the cell is on
    const seen = new Map<number, [st: number, at: number]>()
    const put = (st: number, r: number, c: number) => {
      const at = (r === R.r0 ? 1 : 0) | (r === R.r1 ? 2 : 0) | (c === R.c0 ? 4 : 0) | (c === R.c1 ? 8 : 0)
      seen.set(st * 16 + at, [st, at])
    }
    if (walk) for (let r = R.r0; r <= R.r1; r++) for (let c = R.c0; c <= R.c1; c++) put(this.lockStyleAt(d, r, c), r, c)
    else {
      // (the corners and the first cells of each edge say what has no cell of its own)
      for (const r of [R.r0, Math.min(R.r0 + 1, R.r1), R.r1]) for (const c of [R.c0, Math.min(R.c0 + 1, R.c1), R.c1]) put(this.lockStyleAt(d, r, c), r, c)
      for (let r = R.r0; r <= Math.min(R.r1, last.r1); r++) {
        const row = d.rows[r]
        for (let k = row ? colAt(row, R.c0) : 0; row && k < row.length && (row[k] as number) <= R.c1; k += 4) put(row[k + 3] as number, r, row[k] as number)
      }
    }
    const color = (n: RNode | undefined): string | null => {
      if (!n) return null
      const a = Object.fromEntries(['auto', 'rgb', 'theme', 'indexed', 'tint'].flatMap((k) => (getAttr(n, k) === undefined ? [] : [[k, getAttr(n, k)!]])))
      return this.wb.colorOf(a) ?? null
    }
    const known = new Map<number, ReturnType<StyleEditor['describe']>>()
    const out: Record<string, unknown> = {}
    const lines: Record<string, BorderLine | null> = {}
    const mixed = new Set<string>()
    const mixedLines = new Set<string>()
    const merge = (into: Record<string, unknown>, not: Set<string>, key: string, v: unknown) => {
      if (not.has(key)) return
      if (!(key in into)) into[key] = v
      else if (JSON.stringify(into[key]) !== JSON.stringify(v)) (delete into[key], not.add(key))
    }
    for (const [st, at] of seen.values()) {
      let one = known.get(st)
      if (!one) known.set(st, (one = ed.describe(st, color)))
      const { top, bottom, left, right, diagonalDown, diagonalUp, ...rest } = one
      for (const [k, v] of Object.entries(rest)) merge(out, mixed, k, v)
      merge(lines, mixedLines, at & 1 ? 'top' : 'insideH', top)
      merge(lines, mixedLines, at & 2 ? 'bottom' : 'insideH', bottom)
      merge(lines, mixedLines, at & 4 ? 'left' : 'insideV', left)
      merge(lines, mixedLines, at & 8 ? 'right' : 'insideV', right)
      merge(lines, mixedLines, 'diagonalDown', diagonalDown)
      merge(lines, mixedLines, 'diagonalUp', diagonalUp)
    }
    return { ...(out as Omit<CellFormat, 'lines'>), lines, ...(d.protection ? { sheetProtected: true } : {}) }
  }

  /** the formats of the cells of `range` as a block, for `format` to give to other cells (paint format). Rows a filter hides are not of it. */
  async formats(sheet: number, range: Range): Promise<FmtBlock> {
    await this.ready()
    const d = this.sheet(sheet)
    const wholeCols = range.r0 === 0 && range.r1 >= MAX_ROWS - 1
    const wholeRows = !wholeCols && range.c0 === 0 && range.c1 >= MAX_COL - 1
    // (of whole columns or rows, and of the whole sheet: up to the last cell there is)
    const used = this.used(d, range)
    const R = { r0: range.r0, c0: range.c0, r1: wholeCols ? used.r1 : Math.min(range.r1, MAX_ROWS - 1), c1: wholeRows ? used.c1 : Math.min(range.c1, MAX_COL - 1) }
    const skip = this.filteredRows(d, R.r0, R.r1)
    const count = Math.max(0, R.r1 - R.r0 + 1) * Math.max(0, R.c1 - R.c0 + 1)
    if (count > MAX_CELLS_AT_ONCE) throw new Error(`Too many cells to copy the format of (${count.toLocaleString()})`)
    if (count) await this.wb.ensure(d, R.r0, R.r1)
    const xfs: number[][] = []
    for (let r = R.r0; r <= R.r1; r++) {
      if (inRuns(skip, r)) continue
      xfs.push(Array.from({ length: R.c1 - R.c0 + 1 }, (_, j) => this.lockStyleAt(d, r, R.c0 + j)))
    }
    const colStyle = (c: number) => Number(d.colInfo.find((ci) => ci.min <= c && c <= ci.max)?.x?.style ?? 0) || 0
    if (wholeCols && range.c1 - range.c0 + 1 < MAX_COL) return { xfs, cols: Array.from({ length: range.c1 - range.c0 + 1 }, (_, j) => colStyle(range.c0 + j)) }
    const last = Math.min(range.r1, MAX_ROWS - 1)
    if (wholeRows && last - range.r0 < MAX_CELLS_MADE) {
      const rows: number[] = []
      for (let r = range.r0; r <= last; r++) if (!inRuns(skip, r)) rows.push(defaultStyle(d, r, undefined))
      return { xfs, rows }
    }
    return { xfs }
  }

  /** gives the cells of a format change the format they had before it, or have after (a cell the change made goes with it) */
  /**
   * "Precision as displayed", as cells are given other formats: the numbers among them that show as other ones, taken out
   * of `keys` (and `was` and `now`, which go with them) to be written as cells, so that Undo brings the digits back.
   */
  private reformatted(d: SheetData, sheet: number, keys: number[], was: number[], now: number[]): CellChange[] {
    const out: CellChange[] = []
    const tables = [...dataTablesOf(d)]
    let kept = 0
    for (let i = 0; i < keys.length; i++) {
      const key = keys[i]
      const r = Math.floor(key / MAX_COL)
      const c = key % MAX_COL
      const e = was[i] >= 0 ? getEntry(d, r, c) : null
      // (what a formula gives is computed again: see `reshow`)
      const typed = e && e[0] === T_NUM && !d.formulas.has(key) && !this.wb.calc.spilledAt(sheet, key) && !this.arrayCell(d, r, c) && !tables.some((t) => r >= t.range.r0 && r <= t.range.r1 && c >= t.range.c0 && c <= t.range.c1)
      if (typed && d.asShown!(Number(e[1]), now[i]) !== Number(e[1])) out.push({ key, prev: e, prevF: undefined, next: [T_NUM, e[1], now[i]], nextF: undefined })
      else {
        keys[kept] = key
        was[kept] = was[i]
        now[kept++] = now[i]
      }
    }
    keys.length = was.length = now.length = kept
    return out
  }

  private arrayCell(d: SheetData, r: number, c: number): boolean {
    for (const rg of d.arrays.values()) if (r >= rg.r0 && r <= rg.r1 && c >= rg.c0 && c <= rg.c1) return true
    return false
  }

  /** "precision as displayed": the formulas of cells given other formats are computed again, to what those show */
  private reshow(d: SheetData, sheet: number, keys: ArrayLike<number>) {
    if (!d.asShown || !keys.length) return
    // (a cell an array or a spilled formula fills has its value from that formula's cell)
    const again = new Set([...d.arrays.keys(), ...d.dynamic])
    for (let i = 0; i < keys.length; i++) if (d.formulas.has(keys[i])) again.add(keys[i])
    if (!again.size) return
    const formulas = [...again].map((key) => ({ sheet, key })).sort(inOrder)
    this.lastRecalc = [...new Set([...this.lastRecalc, ...this.wb.calc.recalc([], formulas)])]
  }

  private restyle(d: SheetData, x: NonNullable<Change['restyle']>, which: 'prev' | 'next') {
    const to = which === 'next' ? x.after : x.before
    const from = which === 'next' ? x.before : x.after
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
      if (from[i] === 0 && exists && row![k + 1] === T_EMPTY && !row![k + 3] && !d.formulas.has(key)) from[i] = PLAIN
      const st = to[i] === PLAIN ? 0 : to[i]
      // An empty cell left with no format is no cell: one made to hold the format (`-1`), and one somebody emptied
      // since (a file does not give such a cell back, so a copy that read the saved file holds none). Not where its
      // row or column has a format: there the empty cell says that it has none (as the reader holds it).
      const bare = () => to[i] === 0 && plainAt(d, r, colStyleOf(d, c)) && d.xtra.get(key)?.c === undefined
      if (exists && row![k + 1] === T_EMPTY && !d.formulas.has(key) && (st < 0 || bare())) {
        row!.splice(k, 4)
        if (!row!.length) d.rows[r] = undefined
      } else if (st < 0) {
        // (the cell was made to hold the format: what was typed into it since keeps the format an empty place shows
        // there, its row's, else its column's)
        if (exists) row![k + 3] = this.defaultAt(d, r, c)
      } else if (exists) row![k + 3] = st
      else if (!bare()) {
        if (!row) d.rows[r] = row = []
        k = colAt(row, c)
        row.splice(k, 0, c, T_EMPTY, '', st)
        if (r > d.maxRow) d.maxRow = r
        if (c > d.maxCol) d.maxCol = c
      }
      if (bulk) d.rewrite.add(r)
      else d.edited.add(key)
    }
  }

  /** what a change wrote outside the cells of its range, put to its `which` state */
  private rewritten(ch: Change, which: 'prev' | 'next') {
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
      if (v.byRule) setValidations(vd, restoreRules(vd.validations, left, to))
      else setValidations(vd, !v.range || vd.validations === left ? to : [...withoutRange(vd.validations, v.range), ...withinRange(to, v.range)])
    }
    // (an empty text is a part that was not there: the relationships a link brought to a sheet without any)
    // (the links changed after the rest of the change: taken back first)
    const parts = [...(ch.parts ?? []), ...(ch.hosted?.parts ?? []), ...(ch.relinked?.parts ?? [])]
    if (which === 'prev') parts.reverse()
    for (const p of parts) {
      const text = which === 'prev' ? p.prev : p.next
      this.wb.pkg.setPart(p.path, (p.path === this.wb.mainPath && text ? this.asShown(text) : text) || null)
    }
    if (parts.length) this.bookChanged = true
    for (const ref of [ch.ref, ch.sections, ch.hosted?.ref, ch.relinked?.ref]) {
      if (!ref) continue
      if (which === 'prev') this.unfollow(ref)
      else this.follow(ref)
    }
    if (ch.book) {
      const b = which === 'prev' ? ch.book.before : ch.book.after
      this.wb.names = b.names
      this.wb.tables = b.tables
      this.wb.pivots = b.pivots
      // (a table that only grew or shrank: the formulas that read it are looked up again, see `recalcResized`)
      if (!ch.grown || namesDiffer(ch)) this.wb.calc.namesChanged()
    }
  }

  private step(ch: Change, which: 'prev' | 'next'): XlsxEditResult {
    if (reformats(ch)) this.countFormats()
    this.wb.calc.forgetCircles()
    // (a step of comments writes no cells: it does not ask for the sheet of its thread, which may never have been shown)
    if (ch.comment) {
      this.stepComments(ch, which)
      return { sheet: ch.sheet, range: ch.range, recalc: this.later?.owed && !this.later.more ? this.recalcAll() : [] }
    }
    const d = this.sheet(ch.sheet)
    this.lastRecalc = []
    this.lastGrown = undefined
    if (ch.dayFirst !== undefined) this.wb.dayFirst = ch.dayFirst === (which === 'next')
    const tables = this.wb.tables
    if (ch.full) restore(d, which === 'prev' ? ch.full.before : ch.full.after)
    // (what followed the columns renamed was made after the rest: taken back before it, made again after it)
    if (ch.follow && which === 'prev') this.rewritten(ch.follow, which)
    this.rewritten(ch, which)
    if (ch.follow && which === 'next') this.rewritten(ch.follow, which)
    this.stepComments(ch, which)
    if (ch.sort) {
      // (the record says from now on the formulas as they were moved: taking it back again moves those)
      if (which === 'next') {
        const m = this.moveRows(ch.sheet, d, ch.range, ch.sort.order, ch.sort.before, ch.sort.after)
        ch.sort = { ...ch.sort, before: m.drop, after: m.put }
      } else {
        const m = this.moveRows(ch.sheet, d, ch.range, inverse(ch.sort.order), ch.sort.after, ch.sort.before)
        ch.sort = { ...ch.sort, after: m.drop, before: m.put }
      }
    }
    // (before the cells with a format of their own are given theirs: see `format`)
    if (ch.lay?.cols && (ch.byColumn ?? !!d.pages)) {
      const cols = layoutState(d).colInfo!
      applyDelta(d, { cols: ch.lay.cols }, which)
      if (d.pages) followColumns(d.rows, cols, d.colInfo)
      else {
        // (in a sheet held whole each is a cell given another format: written so, and rolled back so)
        const cells = followingCells(d.rows, cols, d.colInfo)
        if (which === 'prev') this.restyle(d, cells, 'next')
        else [ch.restyle, ch.byColumn] = [ch.restyle ? restyles(cells, ch.restyle) : cells, false]
      }
    }
    if (ch.restyle) this.restyle(d, ch.restyle, which)
    // (before the cells: whether an array formula put back fits is asked when it is computed)
    if (ch.lay?.merges) applyDelta(d, { merges: ch.lay.merges }, which)
    const headed = () => ch.headers?.forEach((h) => this.apply(this.sheet(h.sheet), h.cells, which))
    if (which === 'prev') headed()
    this.apply(d, ch.cells, which)
    if (ch.restyle) this.reshow(d, ch.sheet, ch.restyle.keys)
    if (which === 'next') headed()
    if (ch.lay) applyDelta(d, ch.lay, which)
    this.recalcMerged()
    const all = ch.full || ch.others?.length || ch.sort || (ch.book && (!ch.grown || namesDiffer(ch))) || ch.follow
    const recalc = all || (this.later?.owed && !this.later.more) ? this.recalcAll() : ch.grown ? this.recalcResized(tables) : ch.filtered || rehid(ch.lay) ? [...new Set([...this.lastRecalc, ...this.recalcFiltered()])] : this.lastRecalc
    const moved: Relocation | undefined =
      ch.moved ?? (ch.sort ? { kind: 'sort', sheet: this.wb.sheets[ch.sheet].path, range: ch.range } : ch.ref?.kind === 'shift' ? { kind: 'shift', sheet: ch.ref.path, axis: ch.ref.shift.axis, at: ch.ref.shift.at, n: ch.ref.shift.delta, ...(ch.ref.shift.rows ? { rows: ch.ref.shift.rows } : {}) } : undefined)
    const renamed = ch.follow && (which === 'prev' ? ch.renamed!.map((x) => ({ ...x, from: x.to, to: x.from })) : ch.renamed)
    return { sheet: ch.sheet, range: ch.range, ...besides(ch.range, ch.restyle), ...(renamed ? { renamed } : {}), ...(moved ? { relocated: which === 'prev' ? relocationBack(moved) : moved } : {}), ...(ch.sort && ch.sort.order.length <= SORT_ORDER_MAX ? { sorted: which === 'prev' ? inverse(ch.sort.order) : ch.sort.order } : {}), ...(ch.sheetwide ? { sheetwide: true } : {}), layout: ch.full || ch.lay || ch.book ? this.layout(ch.sheet) : undefined, recalc, ...(this.lastGrown ? { grown: this.lastGrown } : {}) }
  }

  private stepComments(ch: Change, which: 'prev' | 'next') {
    for (const [id, c] of this.commentsSet(ch, which)) this.wb.comments.set(id, c)
  }

  /**
   * What a step sets of the comments. A step of comments leaves out what would change nothing, a reply whose thread is
   * not there any more, and the whole of it where it would take a thread answered since (by `comments.set`, which makes
   * no step).
   */
  private commentsSet(ch: Change, which: 'prev' | 'next'): [string, DocComment | null][] {
    if (!ch.cm) return []
    const list = which === 'prev' ? [...ch.cm.before].reverse() : ch.cm.after
    if (!ch.comment) return list
    const store = this.wb.comments
    const ids = new Set(list.map(([id]) => id))
    if (list.some(([id, c]) => !c && store.get(id) && !store.get(id)!.parent && store.list().some((x) => x.parent === id && !ids.has(x.id)))) return []
    return this.withThreads(list).filter(([id, c]) => JSON.stringify(store.get(id) ?? null) !== JSON.stringify(c))
  }

  /** `list`, each reply under its thread as it is once the list is set; without those that have none then */
  private withThreads(list: [string, DocComment | null][]): [string, DocComment | null][] {
    const to = new Map(list)
    const at = (id: string) => (to.has(id) ? to.get(id) : this.wb.comments.get(id))
    return list.flatMap(([id, c]): [string, DocComment | null][] => {
      if (!c?.parent) return [[id, c]]
      const under = this.wb.comments.threaded(c, at)
      return under ? [[id, under]] : []
    })
  }

  /** (the steps of comments on top of `stack` with nothing left to take back, or make again, are passed by) */
  private passStale(stack: Change[], which: 'prev' | 'next') {
    while (stack.at(-1)?.comment && !this.commentsSet(stack.at(-1)!, which).length) stack.pop()
  }

  /**
   * Takes back (makes again) the step on top of `from`, and the ones it is one with (`Change.joins`): each result, the
   * last with those before it. All formulas are computed again once, after the last.
   */
  private whole(from: Change[], one: () => XlsxEditResult | null, more: () => boolean): XlsxEditResult | null {
    const results: XlsxEditResult[] = []
    try {
      do {
        this.later = { owed: this.later?.owed ?? false, more: more() }
        const res = from.length ? one() : null
        if (res) results.push(res)
      } while (this.later.more)
    } finally {
      this.later = undefined
    }
    const last = results.pop()
    return last ? { ...last, ...(results.length ? { earlier: results } : {}) } : null
  }

  /** `only`: that step (`XlsxEditResult.step`) or nothing, so that nothing made after it is taken in its place */
  undo(only?: number | string): XlsxEditResult | null {
    const stack = this.undoStack
    if (only !== undefined && stack.at(-1)?.step !== only) return null
    this.passStale(stack, 'prev')
    return this.whole(stack, () => this.undoOne(), () => {
      // (cells cut were cleared by the operation before their paste, which has the link)
      const at = stack.length - (stack.at(-1)?.with !== undefined && stack.at(-2)?.step === stack.at(-1)!.with ? 2 : 1)
      return stack[at]?.joins !== undefined && stack[at - 1]?.step === stack[at].joins
    })
  }

  redo(): XlsxEditResult | null {
    const stack = this.redoStack
    this.passStale(stack, 'next')
    return this.whole(stack, () => this.redoOne(), () => {
      const at = stack.length - (stack.at(-2)?.with !== undefined && stack.at(-2)!.with === stack.at(-1)?.step ? 2 : 1)
      return stack[at - 1]?.joins !== undefined && stack[at - 1].joins === stack[at]?.step
    })
  }

  private undoOne(): XlsxEditResult | null {
    const ch = this.undoStack.at(-1)
    if (!ch) return null
    // (the step moves over once it is done: one that fails is still there to take back)
    const done = this.step(ch, 'prev')
    this.joinThreads(ch, 'prev')
    this.redoStack.push(this.undoStack.pop()!)
    const res: XlsxEditResult = { ...done, undone: true }
    return ch.with !== undefined && this.undoStack.at(-1)?.step === ch.with ? withCleared(res, this.undoOne()) : res
  }

  private redoOne(): XlsxEditResult | null {
    const ch = this.redoStack.at(-1)
    if (!ch) return null
    const res = this.step(ch, 'next')
    this.joinThreads(ch, 'next')
    this.undoStack.push(this.redoStack.pop()!)
    return ch.step !== undefined && this.redoStack.at(-1)?.with === ch.step ? withCleared(this.redoOne()!, res) : res
  }

  /**
   * A step put threads back on a cell that another thread took since: one thread a cell. What that changes becomes part
   * of the step, so that taking it the other way puts the other thread back where it was.
   */
  private joinThreads(ch: Change, which: 'prev' | 'next') {
    if (!ch.cm) return
    const joined = this.wb.comments.join()
    if (!joined.length) return
    const to = joined.map(({ was, now }): [string, DocComment] => [now.id, which === 'prev' ? now : was])
    const back = joined.map(({ was, now }): [string, DocComment] => [now.id, which === 'prev' ? was : now])
    // (`before` is set last to first, `after` first to last)
    ch.cm = which === 'prev' ? { before: [...ch.cm.before, ...to], after: [...ch.cm.after, ...back] } : { before: [...ch.cm.before, ...back], after: [...ch.cm.after, ...to] }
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
    const undo = () => {
      if (!ch) return
      this.wb.calc.givenBack = ch.circles
      try {
        res = this.step(ch, 'prev')
      } finally {
        this.wb.calc.givenBack = undefined
      }
    }
    if (owner && this.tracker) this.tracker.release(owner, true, undo)
    else undo()
    this.hadFormats = undefined
    return res
  }

  /**
   * Whether the cells that `paste` moved, after `cut` cleared them where they were, can all be moved back (`which`
   * 'prev') or moved again: each is still where that left it, or deleted there, and the place it goes to is there and free
   * for it (nobody wrote there since, no sort and no row or column put something else there). Else the whole step is left
   * as it is: a part of it would leave a cell twice, or nowhere. Told by the cells alone, so every copy
   * that holds them answers alike.
   */
  async cutStands(cut: XRec, paste: XRec, which: 'prev' | 'next'): Promise<boolean> {
    await this.ready()
    const at = (path: string) => this.wb.sheets.findIndex((s) => s.path === path)
    const [from, to] = [at(cut.sheet), at(paste.sheet)]
    if (from < 0 || to < 0) return false
    type Cell = XRec['cells'][number]
    const text = (e: XEntry | null | undefined, f: string | undefined) => (f !== undefined ? '=' + f : !e || e[0] === T_EMPTY ? '' : e[0] === T_SST ? 'v' + T_STR + brief(String(e[3] ?? '')) : 'v' + e[0] + brief(String(e[1])))
    // (a table that goes keeps its header cells where the cut leaves them: they are not among the cells that move)
    const tables = [...(cut.tables ?? []), ...(paste.tables ?? [])]
    const header = (side: 'was' | 'is', path: string, key: number) =>
      tables.some((m) => {
        const g = m[side]
        return !!g && (side === 'was' ? m.from : m.to) === path && Math.floor(key / MAX_COL) === g.r0 && key % MAX_COL >= g.c0 && key % MAX_COL <= g.c1
      })
    const moved = (list: Cell[], side: 'prev' | 'next', of: 'was' | 'is', path: string, too?: (key: number) => boolean) =>
      list.filter((c) => (text(c[side], side === 'prev' ? c.prevF : c.nextF) !== '' || too?.(c.key)) && !header(of, path, c.key)).sort((a, b) => a.key - b.key)
    const sources = moved(cut.cells, 'prev', 'was', cut.sheet)
    const goals = moved(paste.cells, 'next', 'is', paste.sheet)
    const said = await this.renamedSince([...(cut.columns ?? []), ...(paste.columns ?? [])])
    return this.holding(async () => {
      const rows = (i: number, list: Cell[]) => list.map((c) => ({ sheet: i, r0: Math.floor(c.key / MAX_COL), r1: Math.floor(c.key / MAX_COL) }))
      await this.hold([...rows(from, cut.cells), ...rows(to, goals)])
      // (each has a place to go to. One deleted since where it is comes back there: it is nowhere else. What a formula beside
      // it had put in a cell was never taken from there: it stands there now)
      const alike = (s: Cell, g: Cell) => s.prevF !== undefined || g.nextF !== undefined || !s.prev || text(s.prev, undefined) === text(g.next, undefined)
      const [here, there] = which === 'prev' ? [goals, moved(cut.cells, 'prev', 'was', cut.sheet, (key) => this.wb.calc.spilledAt(from, key))] : [sources, goals]
      let k = 0
      for (const c of here) {
        while (k < there.length && !(which === 'prev' ? alike(there[k], c) : alike(c, there[k]))) k++
        if (k++ >= there.length) return false
      }
      const now = (i: number, key: number) => {
        const d = this.sheet(i)
        const e = getEntry(d, Math.floor(key / MAX_COL), key % MAX_COL)
        const f = d.formulas.get(key)
        if (f !== undefined) return '=' + f
        if (!e || e[0] === T_EMPTY) return ''
        return e[0] === T_SST ? 'v' + T_STR + brief(this.wb.sst[e[1] as number] ?? '') : 'v' + e[0] + brief(String(e[1]))
      }
      const held = (e: XEntry | null, f: string | undefined, key: number) => text(e, said(f, key))
      // (where the two places overlap: a cell that holds what the other operation left in it is free once that is taken back)
      const other = new Map(
        from !== to ? [] : (which === 'prev' ? paste.cells.map((c): [number, string] => [c.key, held(c.next, c.nextF, c.key)]) : cut.cells.map((c): [number, string] => [c.key, held(c.prev, c.prevF, c.key)])),
      )
      const free = (i: number, key: number, empty: string) => {
        const there = now(i, key)
        // (what a formula beside it puts there is nobody's: it goes on round what comes back)
        return there === empty || there === other.get(key) || this.wb.calc.spilledAt(i, key)
      }
      if (which === 'prev') return goals.every((c) => now(to, c.key) === held(c.next, c.nextF, c.key)) && sources.every((c) => free(from, c.key, held(c.next, c.nextF, c.key)))
      return sources.every((c) => now(from, c.key) === held(c.prev, c.prevF, c.key)) && goals.every((c) => free(to, c.key, held(c.prev, c.prevF, c.key)))
    })
  }

  /** sets the cells / layout touched by `ch` to its `which` state, recorded as a new change */
  async restoreRecord(ch: Change, which: 'prev' | 'next'): Promise<XlsxEditResult> {
    return this.recompute(await this.holding(() => this.restored(ch, which)))
  }

  private async restored(ch: Change, which: 'prev' | 'next'): Promise<XlsxEditResult> {
    if (ch.comment) {
      const cm = ch.cm && this.placeable(this.ownComment(ch.cm, which))
      const counter: Change = { sheet: ch.sheet, cells: [], range: ch.range, comment: true, cm: cm?.length ? { before: cm.map(([id]) => [id, this.wb.comments.get(id) ?? null]), after: cm } : undefined }
      const res = this.step(counter, 'next')
      this.undoStack.push(counter)
      // (nothing left of it: the Undo goes on to the step before)
      return counter.cm ? res : { ...res, stale: true }
    }
    if (reformats(ch)) this.countFormats()
    const d = this.sheet(ch.sheet)
    // (a sheet read by pages: the rows the change wrote are in memory, not all those its range runs over, which of a
    // whole column are more than fit. A sort moves every one.)
    if (d.pages) {
      const rows = [...new Set([...ch.cells.map((c) => c.key), ...(ch.restyle?.keys ?? [])].map((k) => Math.floor(k / MAX_COL)))]
      const spans = [...rows.map((r): [number, number] => [r, r]), ...(ch.sort ? [[ch.range.r0, ch.range.r1] as [number, number]] : [])]
      // (its pages are those of edited rows already: only a step of somebody else's asks for room)
      if (this.unchecked) await this.hold([], d, spans)
      else await this.hold(spans.map(([r0, r1]) => ({ sheet: ch.sheet, r0, r1 })))
    }
    // Only the cells that still hold what this change left in them: one somebody changed since is theirs (undoing
    // a change of one's own does not take away what others typed after it).
    const cells: CellChange[] = []
    const said = await this.renamedSince(ch.columns)
    const now = (c: CellChange) => {
      const cur = getEntry(d, Math.floor(c.key / MAX_COL), c.key % MAX_COL)
      const curF = d.formulas.get(c.key)
      // (what a dynamic formula spilled there is nobody's typing: the change's own, undone, or one that fills anew)
      const plain = !this.defaultAt(d, Math.floor(c.key / MAX_COL), c.key % MAX_COL)
      return { cur: cur && curF === undefined && this.wb.calc.spilledAt(ch.sheet, c.key) ? (cur[2] || !plain ? ([T_EMPTY, '', cur[2]] as Entry) : null) : cur, curF, plain }
    }
    const asLeft = (c: CellChange, { cur, curF } = now(c)) => {
      const [left, leftF] = which === 'prev' ? [c.next, c.nextF] : [c.prev, c.prevF]
      return this.sameContent(cur, curF, left, said(leftF, c.key))
    }
    const results = resultsLeft(d, ch.cells, which, asLeft)
    for (const c of ch.cells) {
      const { cur, curF, plain } = now(c)
      const left = which === 'prev' ? c.next : c.prev
      // (a result of an array somebody put there since is theirs, also where it happens to be what was there)
      const result = results.get(c.key)
      const same = result === true || ((result === undefined || this.sameContent(c.prev, c.prevF, c.next, c.nextF)) && asLeft(c, { cur, curF, plain }))
      if (!same) continue
      const to = which === 'prev' ? c.prev : c.next
      const nextF = said(which === 'prev' ? c.prevF : c.nextF, c.key)
      // (A format given to the cell since stays. No cell is an empty one without a format, and the other way round: a
      // copy made from the file has none where another has an empty one. Not in a row or column with a format: there the
      // empty cell says that it has none, and is read again.)
      const format = cur?.[2] ?? 0
      const given: Entry | null = format === (left?.[2] ?? 0) ? to : [to?.[0] ?? T_EMPTY, to?.[1] ?? '', format]
      const next = given?.[0] === T_EMPTY && !given[2] && plain && nextF === undefined ? null : given
      const x = c.x && { prev: d.xtra.get(c.key), next: which === 'prev' ? c.x.prev : c.x.next }
      // (the array that is there, if any: somebody may have written over a part of it since, which leaves its formula as an ordinary one)
      const array = curF !== undefined && !d.dynamic.has(c.key) ? d.arrays.get(c.key) : undefined
      cells.push({ key: c.key, prev: cur, prevF: curF, next, nextF, nextD: which === 'prev' ? c.prevD : c.nextD, ...(c.prevA || c.nextA ? { prevA: array, nextA: which === 'prev' ? c.prevA : c.nextA } : {}), ...(x ? { x } : {}) })
    }
    // Links as cells are: one that is not what the change left is somebody's since. Nor of a cell left as it is.
    const links: LinkChange[] = []
    if (ch.links?.length && !(ch.sort && this.headedIn(ch.sheet, ch.range))) {
      const now = await this.sheetLinks(ch.sheet, true)
      const read = await this.linkReader(ch.sheet)
      const [written, restored] = [ch.cells, cells].map((list) => new Set(list.map((c) => c.key)))
      for (const l of ch.links) {
        if (written.has(l.key) && !restored.has(l.key)) continue
        const cur = read(now!.at(l.key))
        const [left, to] = which === 'prev' ? [l.next, l.prev] : [l.prev, l.next]
        if (sameLink(cur, left)) links.push({ key: l.key, prev: cur, next: to })
      }
      // (others may have put links in since: those taken off come back while the sheet has room, or no more than it had)
      if (ch.entries !== undefined && full(now!, new Map(links.map((l) => [l.key, l.next])), Math.max(MAX_SPLIT, ch.entries))) links.splice(0, links.length, ...links.filter((l) => l.prev))
    }
    wholeArrays(d, cells, (key) => this.wb.calc.spilledAt(ch.sheet, key))
    // (an array that comes back fills all of its cells, also those somebody emptied since: taken back, they are empty again)
    const back = cells.flatMap(({ nextA: g, nextD }) => (g && !nextD && (g.r1 > g.r0 || g.c1 > g.c0) ? [g] : []))
    const listed = back.length ? new Set(cells.map((c) => c.key)) : undefined
    for (const g of back) {
      for (let r = g.r0; r <= g.r1; r++) {
        for (let c = g.c0; c <= g.c1; c++) {
          const key = r * MAX_COL + c
          if (listed!.has(key)) continue
          listed!.add(key)
          const { cur } = now({ key, prev: null, next: null })
          cells.push({ key, prev: cur, next: cur })
        }
      }
    }
    // The threads the change moved go back where a cell is free for them: one that another thread took since (set on
    // the cell the change had vacated) keeps that thread, and the one that moved stays where it is (a cell holds one
    // thread: two on one would be one thread and its answer in the file, and not what the copies hold).
    // What a sort moves beside the cells (threads, rules, links) is moved by the order the rows go back in, as the cells
    // are: somebody may have changed it since, or put it there.
    const sort: Change['sort'] = !ch.sort || this.headedIn(ch.sheet, ch.range) ? undefined : which === 'prev' ? { order: inverse(ch.sort.order), before: ch.sort.after, after: ch.sort.before } : ch.sort
    const at = sort && inverse(sort.order)
    // (a sort whose rows stay: nothing that went with them goes back either)
    const stays = !!ch.sort && !sort
    const cm = stays ? undefined : !at ? ch.cm && this.placeable(which === 'prev' ? [...ch.cm.before].reverse() : ch.cm.after) : this.sortedComments(this.wb.sheets[ch.sheet].path, ch.range, at)
    // (many cells have the same: each three are put together once)
    const formats = ch.restyle || ch.lay?.cols || ch.lay?.rows ? await this.styles() : undefined
    const known = new Map<string, number>()
    const lookBack = (now: number, left: number, to: number): number => {
      const k = `${now},${left},${to}`
      let st = known.get(k)
      if (st === undefined) known.set(k, (st = formats!.partsBack(now, left, to)))
      return st
    }
    const lay = ch.lay && restoreDelta(d, ch.lay, which, lookBack)
    // (merged cells brought back where a table, an array or a PivotTable is by now stay apart: see the merge above)
    if (this.unchecked && lay?.merges) {
      const goes = new Set(ch.tables?.map((m) => m.part))
      const tables = [...this.wb.tables.filter((t) => !goes.has(t.part ?? '')), ...(ch.tables ?? []).flatMap((m) => this.wb.tables.filter((t) => t.part === m.part && (which === 'prev' ? m.was : m.is)).map((t) => ({ ...t, ...(which === 'prev' ? m.was! : m.is!), sheet: this.wb.sheets.find((x) => x.path === (which === 'prev' ? m.from : m.to))?.name ?? t.sheet })))]
      const sheet = this.wb.sheets[ch.sheet].name
      lay.merges.made = lay.merges.made.filter((g) => !cutBy(d, sheet, { kind: 'merge', range: g }, tables, this.wb.pivots))
    }
    // (the cells as they are formatted now, given the format of then)
    let looks = ch.restyle
    // (the format a place shows once the columns and rows are as they go back)
    const rowTo = new Map(lay?.rows?.map((x) => [x.r, x.after]))
    const runs = [...(lay?.cols ?? [])].reverse()
    const colTo = (c: number): number => {
      const run = runs.find((x) => x.min <= c && c <= x.max)
      return Number((run ? run.after?.x?.style : colStyleOf(d, c)) ?? 0) || 0
    }
    const shows = (r: number, c: number): number => {
      const a = rowTo.has(r) ? rowTo.get(r) : d.rowAttrs.get(r)
      return /^(1|true)$/.test(String(a?.x?.customFormat)) ? Number(a!.x!.s ?? 0) || 0 : colTo(c)
    }
    // (the empty cells that say they have no format where none shows are none: those there are now, and those this leaves)
    const bare = (r: number, c: number) => !shows(r, c) && !colTo(c)
    const idle = new Set(lay ? idleCells(d, lay, (r, c) => plainAt(d, r, colStyleOf(d, c))) : [])
    const more = new Set([...idle, ...(lay ? idleCells(d, lay, bare) : [])])
    if (looks || more.size) {
      if (more.size) looks?.keys.forEach((key) => more.delete(key))
      const keys = looks && !more.size ? looks.keys : Float64Array.from([...(looks?.keys ?? []), ...more])
      const [left, to] = which === 'prev' ? [looks?.after, looks?.before] : [looks?.before, looks?.after]
      const cur = Int32Array.from(keys, (key) => {
        const e = getEntry(d, Math.floor(key / MAX_COL), key % MAX_COL)
        return !e ? -1 : e[0] === T_EMPTY && !e[2] && !d.formulas.has(key) ? PLAIN : e[2]
      })
      const after = cur.map((was, i) => {
        const key = keys[i]
        const [r, c] = [Math.floor(key / MAX_COL), key % MAX_COL]
        const x = idle.has(key) ? -1 : was
        // (where there is no cell the format of the place shows)
        const st = (x: number) => (x === PLAIN ? 0 : x < 0 ? this.defaultAt(d, r, c) : x)
        let goes = x
        if (left && to && !more.has(key)) {
          const [now, then] = [st(x), st(left[i])]
          // (one that somebody took away stays away. A change that took the format of an empty cell left no cell there
          // itself, and one that made the cell goes back to what the place shows then)
          const back = now === then ? to[i] : x === -1 && then ? now : lookBack(now, then, to[i] === -1 ? shows(r, c) : st(to[i]))
          if (now === then || back !== now) goes = back
        }
        return goes === PLAIN && bare(r, c) ? -1 : goes
      })
      looks = { keys, before: cur, after }
      // (a height the file says as measured is that of what the row held then: it does not come back where a cell of the
      // step keeps something somebody gave it since, a larger size say)
      if (lay?.rows && ch.restyle && to) {
        const kept = new Set<number>()
        ch.restyle.keys.forEach((key, i) => Math.max(0, after[i]) !== Math.max(0, to[i]) && kept.add(Math.floor(key / MAX_COL)))
        for (const x of lay.rows) {
          if (!x.after?.auto || !kept.has(x.r)) continue
          const { ht: _h, auto: _a, ...rest } = x.after
          x.after = Object.keys(rest).length ? (rest as RowAttrs) : null
        }
        lay.rows = lay.rows.filter((x) => JSON.stringify(x.before ?? {}) !== JSON.stringify(x.after ?? {}))
      }
    }
    const made = formats && formats.count > this.wb.styles.xfs.length ? this.restyled(formats, this.wb.styles.xfs.length) : undefined
    const counter: Change = {
      sheet: ch.sheet,
      cells,
      range: ch.range,
      sheetwide: ch.sheetwide,
      // (only the keys the change touched, and only those that still hold what it left there: see `restoreDelta`)
      lay,
      full: ch.full ? { before: snapshot(d), after: which === 'prev' ? ch.full.before : ch.full.after } : undefined,
      // (the cells of the change as they were; what others set on other cells since is theirs, and so are the cells whose
      // rules somebody else changed since: as for a cell somebody typed over, they are left as they left them)
      rules: stays ? undefined : at ? this.sortedRules(ch.sheet, d, ch.range, at) : ch.rules?.map((v) => {
        const now = this.wb.sheetsData.get(v.sheet)?.validations ?? []
        const [left, to] = which === 'prev' ? [v.after, v.before] : [v.before, v.after]
        if (v.byRule) return { ...v, before: now, after: restoreRules(now, left, to) }
        if (v.range && now !== left && rulesKey(now, v.range) !== rulesKey(left, v.range)) return { ...v, before: now, after: now }
        return { ...v, before: now, after: now === left || !v.range ? to : [...withoutRange(now, v.range), ...withinRange(to, v.range)] }
      }),
      // (a formula the change rewrote, where the cell still holds what it left: one somebody wrote since is theirs)
      others: ch.others
        ?.filter((o) => {
          // (the columns it renamed may have renamed what the formula names, too)
          const now = this.wb.sheetsData.get(o.sheet)?.formulas.get(o.key) ?? ''
          const [left, to] = which === 'prev' ? [o.next, o.prev] : [o.prev, o.next]
          return now === left || (!!ch.renamed?.length && now === columnRenamer(ch.renamed)(left)) || (refsBack(now, left, to) ?? now) !== now
        })
        // (of several references, those somebody else's change has rewritten since stay as that left them)
        .map((o) => {
          const now = this.wb.sheetsData.get(o.sheet)?.formulas.get(o.key) ?? ''
          const [left, to] = which === 'prev' ? [o.next, o.prev] : [o.prev, o.next]
          const renamed = now !== left && !!ch.renamed?.length && now === columnRenamer(ch.renamed)(left)
          return { ...o, prev: now, next: (renamed ? undefined : refsBack(now, left, to)) ?? to }
        }),
      // (the cells as they are formatted now, given the format of then)
      restyle: looks,
      filtered: ch.filtered,
      byColumn: ch.byColumn,
      parts: ch.parts && (which === 'prev' ? ch.parts.map((p) => ({ path: p.path, prev: p.next, next: p.prev })) : ch.parts),
      grown: ch.grown,
      book: ch.book && (which === 'prev' ? { before: ch.book.after, after: ch.book.before } : ch.book),
      moved: ch.moved && (which === 'prev' ? relocationBack(ch.moved) : ch.moved),
      tables: ch.tables,
      columns: ch.columns && (await this.columnsNow(new Set(ch.columns.map((x) => x.part)))),
      // (what follows the rows of the sheets: the entries that still read as the change left them are turned back)
      ref: stays ? undefined : at ? await this.sortedTail(ch.sheet, ch.range, at, { edits: ch.ref?.kind === 'sections' ? ch.ref.edits : [], which }) : ch.ref?.kind === 'sections' ? { kind: 'sections', edits: turned(ch.ref.edits, which) } : undefined,
      sections: ch.sections && { kind: 'sections', edits: turned(ch.sections.edits, which) },
      // (the rows as they are now, put back in the order they had)
      sort,
      cm: cm?.length ? { before: cm.map(([id]) => [id, this.wb.comments.get(id) ?? null]), after: cm } : undefined,
    }
    // (the order of dates goes back with the formula that set it, unless others are read by it since)
    // (said only where it changes: rolled back, this change turns the order around)
    const dayFirst = ch.dayFirst === (which === 'next')
    if (ch.dayFirst !== undefined && dayFirst !== this.wb.dayFirst && !(await this.datesOpen(d, new Set(cells.map((c) => c.key))))) counter.dayFirst = dayFirst
    const had = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
    const res = this.step(counter, 'next')
    if (made) res.styles = made
    // the tables a cut took along go back to their sheet, or to the other one again
    if (ch.tables) {
      // (one with columns put beside it at the same moment stays where it is: its part has a list of them)
      const goes = ch.tables.filter((m) => {
        const t = this.wb.tables.find((t) => t.part === m.part)
        const at = which === 'prev' ? m.was : m.is
        return !t || !at || t.c1 - t.c0 === at.c1 - at.c0
      })
      await this.hostTables(counter, goes, which)
      await this.placeTables(counter, goes, which)
      await this.nameHeaders(counter, ch.tables)
      // (rolled back, the tables are on the sheets they are on now, whatever the record taken back says of them: one
      // carried by an operation says nothing)
      if (counter.hosted) counter.book = { before: had, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
      this.wb.calc.namesChanged()
      res.recalc = this.recalcAll()
      res.layout = this.layout(ch.sheet)
      this.tablesElsewhere(res, ch.tables)
    }
    await this.relink(ch.sheet, counter, links, ch.entries !== undefined)
    // What is taken back is one more edit that writes cells: the header cells as they are now name the columns, and
    // nothing of the names comes from the record.
    const parts = new Set(counter.parts?.map((p) => p.path))
    // (somebody may have changed the table since: what was put back of it is no more than what this change had changed)
    if ((parts.size || counter.hosted) && (await this.fitTables(counter, had, this.wb.sheets.map((_, i) => i)))) res.recalc = this.recalcAll()
    if (counter.cells.length || parts.size) await this.keepHeaders(counter, res, parts)
    this.undoStack.push(counter)
    return res
  }

  /**
   * The same for the deletion of a thread. Taken back, what it took comes back, where the thread does. Made again, it
   * takes what it took the first time: a thread that was answered or rewritten since stays, whole.
   */
  private ownThread(cm: NonNullable<Change['cm']>, which: 'prev' | 'next'): [string, DocComment | null][] {
    const store = this.wb.comments
    const took = new Map(cm.before)
    const [id] = cm.before[0]
    if (which === 'prev') return cm.before.filter(([i]) => !store.get(i))
    const here = store.list().filter((c) => c.id === id || c.parent === id)
    const same = (c: DocComment) => {
      const was = took.get(c.id)
      return !!was && this.words(was) === this.words(c) && (!!c.parent || !!was.done === !!c.done)
    }
    if (!store.get(id) || !here.every(same)) return []
    return here.map((c): [string, null] => [c.id, null])
  }

  private words(c: DocComment): string {
    return JSON.stringify([c.text, (c.mentions ?? []).map((m) => [m.name, m.id ?? ''])])
  }

  /**
   * What taking a comment step back (making it again) sets in a room: only what the step did to the comment, and only
   * where that is still so. What others wrote, resolved or answered since is theirs.
   */
  private ownComment(cm: NonNullable<Change['cm']>, which: 'prev' | 'next'): [string, DocComment | null][] {
    // (rows gone meanwhile took all the step said: see `followRecord`)
    if (!cm.before.length || !cm.after.length) return []
    // a thread deleted, its replies with it
    if (cm.before[0][1] && !cm.before[0][1].parent && !cm.after[0][1]) return this.ownThread(cm, which)
    const [from, into] = which === 'prev' ? [cm.after, cm.before] : [cm.before, cm.after]
    const words = (c: DocComment) => this.words(c)
    const [[id, left], [, to]] = [from[0], into[0]]
    const now = this.wb.comments.get(id) ?? null
    if (!left || !to) {
      // added or deleted by the step
      if (!left) return now || !to || (to.parent && !this.wb.comments.get(to.parent)) ? [] : [[id, to]]
      if (!now || words(now) !== words(left) || !!now.done !== !!left.done) return []
      // (a thread answered since it was started stays: the answers would go with it. A deletion made again deletes the
      // thread as it did the first time)
      if (which === 'prev' && !now.parent && this.wb.comments.list().some((c) => c.parent === id)) return []
      return [[id, null]]
    }
    if (!now) return []
    const next: DocComment = { ...now }
    if (words(left) !== words(to) && words(now) === words(left)) {
      next.text = to.text
      if (to.mentions) next.mentions = to.mentions
      else delete next.mentions
    }
    if (!!left.done !== !!to.done && !!now.done === !!left.done) {
      if (to.done) next.done = true
      else delete next.done
    }
    return words(next) === words(now) && !!next.done === !!now.done ? [] : [[id, next]]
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
    // (a thread comes back to a sheet there is; a reply with its thread)
    for (const [id, c] of moving) if (c && !c.parent && c.at && 'sheet' in c.at && !this.wb.sheets.some((x) => x.path === (c.at as { sheet: string }).sheet)) moving.delete(id)
    return this.withThreads(list.filter(([id]) => moving.has(id)))
  }

  /**
   * A recorded change as content: what an operation that takes it back carries to the room, for the copies that hold
   * no record of it (they joined since, from a snapshot). Undefined for a change that says more than cells, layout,
   * rules and comments (rows or columns that moved: nothing takes those back this way).
   */
  async portable(ch: Change, paths?: readonly string[]): Promise<XRec | undefined> {
    if (ch.full) return undefined
    // (`paths`: the sheets' parts in the order they were in when the change was recorded, which it names them by)
    const path = (i: number) => (paths ? paths[i] : this.wb.sheets[i]?.path)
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
    // (a table that grew gains columns and formulas, which no patch of values says: said as what it is, see `regrow`)
    if (ch.grown) out.grown = ch.grown
    // (the part of a table a cut took says where it is, which is said by `tables`: see `placeTables`)
    const placed = new Set(ch.tables?.filter((m) => m.was).map((m) => m.part))
    if (ch.parts && !ch.grown) out.parts = ch.parts.filter((p) => !placed.has(p.path)).map(partPatch).filter((p) => p.edits.length)
    const tails = [...(ch.ref?.kind === 'sections' ? ch.ref.edits : []), ...(ch.grown ? [] : (ch.sections?.edits ?? []))]
    if (tails.length) out.tails = tails
    if (ch.links) out.links = ch.links
    if (ch.entries !== undefined) out.entries = ch.entries
    if (ch.renamed) out.renamed = ch.renamed
    if (ch.sort) out.sort = ch.sort
    if (ch.moved) out.moved = ch.moved
    if (ch.tables) out.tables = ch.tables
    if (ch.columns) out.columns = ch.columns
    if (ch.cm) out.cm = ch.cm
    if (ch.comment) out.comment = true
    if (ch.filtered) out.filtered = true
    if (ch.byColumn !== undefined) out.byColumn = ch.byColumn
    if (ch.dayFirst !== undefined) out.dayFirst = ch.dayFirst
    if (ch.sheetwide) out.sheetwide = true
    return out
  }

  /**
   * The change `x` says (see `portable`), in this workbook's terms: its formats are this table's entries for them
   * (added when it has none like them), its sheets the ones at those parts. `x` comes from the room: undefined when it
   * is not a change this workbook can take (a sheet that is gone, cells outside the sheet, something that is no
   * change at all). `styles`: the formats added to the table for it.
   */
  async adopted(x: XRec, which: 'prev' | 'next'): Promise<{ ch: Change; styles?: XlsxEditResult['styles'] } | undefined> {
    if (!x || typeof x !== 'object' || !Array.isArray(x.cells) || !x.styles || typeof x.styles !== 'object') return undefined
    await this.ready()
    const index = (p: unknown) => (typeof p === 'string' ? this.wb.sheets.findIndex((s) => s.path === p) : -1)
    const sheet = index(x.sheet)
    const int = (n: unknown, max: number): n is number => Number.isInteger(n) && (n as number) >= 0 && (n as number) < max
    const R = x.range
    // (by sheet: the rows it may name, see `SheetData.rowLimit`)
    const rows = (i: number) => this.wb.sheetsData.get(i)?.rowLimit ?? MAX_ROWS
    const ROWS = rows(sheet)
    if (sheet < 0 || !R || ![R.r0, R.r1].every((n) => int(n, ROWS)) || ![R.c0, R.c1].every((n) => int(n, MAX_COL))) return undefined
    const CELLS = ROWS * MAX_COL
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
    const area = (g: Range): Range => {
      if (![g.r0, g.r1].every((n) => int(n, ROWS)) || ![g.c0, g.c1].every((n) => int(n, MAX_COL))) ok = false
      return { r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }
    }
    // (an operation of an older version says its formulas as they were typed)
    const held = (key: number, e: Entry | null, f: string | undefined): [Entry | null, string | undefined] => (f === undefined || !ok ? [e, f] : this.spelled(this.sheet(sheet), key, e, f))
    const cells: CellChange[] = x.cells.map((c) => {
      if (!c || !int(c.key, CELLS)) ok = false
      const [prev, prevF] = held(c?.key, entry(c?.prev), text(c?.prevF))
      const [next, nextF] = held(c?.key, entry(c?.next), text(c?.nextF))
      return { key: c?.key, prev, next, prevF, nextF, ...(c?.prevD !== undefined ? { prevD: !!c.prevD } : {}), ...(c?.nextD !== undefined ? { nextD: !!c.nextD } : {}), ...(c?.prevA ? { prevA: area(c.prevA) } : {}), ...(c?.nextA ? { nextA: area(c.nextA) } : {}), ...(c?.x ? { x: { prev: readXtra(c.x.prev), next: readXtra(c.x.next) } } : {}) }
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
          if (!g || ![g.r0, g.r1].every((n) => int(n, ROWS)) || ![g.c0, g.c1].every((n) => int(n, MAX_COL)) || !Array.isArray(f.cols)) return undefined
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
      const area = (g: Range | undefined, max = ROWS): g is Range => !!g && [g.r0, g.r1].every((n) => int(n, max)) && [g.c0, g.c1].every((n) => int(n, MAX_COL))
      const what = (v: DataValidation) => JSON.stringify([Object.entries(v.a).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)), v.f1, v.f2])
      for (const v of x.rules) {
        const i = index(v?.sheet)
        if (i < 0 || !Array.isArray(v.before) || !Array.isArray(v.after) || (v.range !== undefined && !area(v.range, rows(i)))) return undefined
        // A rule is one of this workbook's file when it says what one of them says: it is written as that one's own
        // element (the place the sender's file had it at is nothing here).
        const mine = new Map<string, number>()
        for (const r of this.wb.sheetsData.get(i)?.validations ?? []) if (r.n !== undefined && !mine.has(what(r))) mine.set(what(r), r.n)
        const rules = (list: DataValidation[]): DataValidation[] | undefined => {
          const out: DataValidation[] = []
          for (const r of list) {
            if (!r || !Array.isArray(r.ranges) || !r.ranges.every((g) => area(g, rows(i))) || !r.a || typeof r.a !== 'object' || !Object.values(r.a).every((a) => typeof a === 'string')) return undefined
            if ((r.f1 !== undefined && typeof r.f1 !== 'string') || (r.f2 !== undefined && typeof r.f2 !== 'string')) return undefined
            const rule: DataValidation = { ranges: r.ranges.map((g) => ({ r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 })), a: { ...r.a }, ...(r.f1 !== undefined ? { f1: r.f1 } : {}), ...(r.f2 !== undefined ? { f2: r.f2 } : {}) }
            const n = mine.get(what(rule))
            out.push(n === undefined ? rule : { ...rule, n })
          }
          return out
        }
        const [before, after] = [rules(v.before), rules(v.after)]
        if (!before || !after) return undefined
        ch.rules.push({ sheet: i, ...(v.range ? { range: v.range } : {}), ...(v.byRule ? { byRule: true } : {}), before, after })
      }
    }
    if (x.others) {
      ch.others = []
      for (const o of x.others) {
        const i = index(o?.sheet)
        if (i < 0 || !int(o.key, rows(i) * MAX_COL) || typeof o.prev !== 'string' || typeof o.next !== 'string') return undefined
        const [prev, next] = [o.prev, o.next].map((f) => this.spelled(this.sheet(i), o.key, null, f)[1])
        ch.others.push({ sheet: i, key: o.key, prev, next })
      }
    }
    if (x.restyle) {
      const keys = unpackRuns(x.restyle.keys, MAX_RESTYLED)
      const was = keys && unpackRuns(x.restyle.before, keys.length)
      const now = keys && unpackRuns(x.restyle.after, keys.length)
      if (!keys || !was || !now || was.length !== keys.length || now.length !== keys.length || !keys.every((k) => int(k, CELLS))) return undefined
      // (-1: no cell)
      const of = (xs: number[]) => Int32Array.from(xs, (i) => (i === PLAIN ? PLAIN : i < 0 ? -1 : st(i)))
      ch.restyle = { keys: Float64Array.from(keys), before: of(was), after: of(now) }
    }
    if (x.sort) {
      const n = R.r1 - R.r0 + 1
      const pairs = (v: unknown): v is [number, string][] => Array.isArray(v) && v.every((p) => Array.isArray(p) && int(p[0], CELLS) && typeof p[1] === 'string')
      if (!Array.isArray(x.sort.order) || x.sort.order.length !== n || !x.sort.order.every((i) => int(i, n)) || new Set(x.sort.order).size !== n || !pairs(x.sort.before) || !pairs(x.sort.after)) return undefined
      const as = (v: [number, string][]) => v.map(([key, f]): [number, string] => [key, this.spelled(this.sheet(sheet), key, null, f)[1]])
      ch.sort = { order: [...x.sort.order], before: as(x.sort.before), after: as(x.sort.after) }
    }
    if (x.moved?.kind === 'move') {
      const m = x.moved
      if (![m.from, m.to].every((v) => typeof v === 'string') || ![m.dr, m.dc, m.range?.r0, m.range?.c0, m.range?.r1, m.range?.c1].every(Number.isInteger)) return undefined
      ch.moved = m
    }
    if (x.tables) {
      const known = (m: TableMove) => !!m && this.wb.tables.some((t) => t.part === m.part) && index(m.from) >= 0 && index(m.to) >= 0
      if (!Array.isArray(x.tables) || !x.tables.every(known)) return undefined
      const box = (g: Range) => ({ r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 })
      ch.tables = x.tables.map((m) => ({ part: m.part, from: m.from, to: m.to, ...(m.was && m.is && m.own ? { was: box(area(m.was)), is: box(area(m.is)), own: m.own } : {}) }))
    }
    if (x.columns) {
      const known = (e: ColumnsThen) => !!e && typeof e.part === 'string' && Array.isArray(e.names) && e.names.every((n) => typeof n === 'string') && !!e.area && [e.area.r0, e.area.r1].every((n) => int(n, ROWS)) && [e.area.c0, e.area.c1].every((n) => int(n, MAX_COL))
      if (!Array.isArray(x.columns) || !x.columns.every(known)) return undefined
      ch.columns = x.columns.map((e) => ({ part: e.part, names: [...e.names], ids: Array.isArray(e.ids) ? e.ids.filter((n) => Number.isInteger(n)) : [], area: { r0: e.area.r0, c0: e.area.c0, r1: e.area.r1, c1: e.area.c1 } }))
    }
    if (x.tails) {
      const entry = (c: unknown) => Array.isArray(c) && Number.isInteger(c[0]) && typeof c[1] === 'string' && Array.isArray(c[2]) && c[2].every((n) => typeof n === 'string' && n.startsWith('<'))
      const known = (e: SectionEdit) => !!e && index(e.path) >= 0 && typeof e.name === 'string' && typeof e.prefix === 'string' && Array.isArray(e.changes) && e.changes.every(entry)
      if (!Array.isArray(x.tails) || !x.tails.every(known)) return undefined
      ch.ref = { kind: 'sections', edits: x.tails.map((e) => ({ path: e.path, name: e.name, prefix: e.prefix, changes: e.changes })) }
    }
    if (x.links) {
      if (!Array.isArray(x.links) || !x.links.every((l) => !!l && int(l.key, CELLS))) return undefined
      ch.links = x.links.map((l) => ({ key: l.key, prev: readLink(l.prev), next: readLink(l.next) }))
      if (int(x.entries, CELLS)) ch.entries = x.entries
    }
    if (x.renamed) {
      const known = (e: HeaderRename) => !!e && [e.table, e.from, e.to, e.sheet].every((v) => typeof v === 'string') && !!e.area
      if (!Array.isArray(x.renamed) || !x.renamed.every(known)) return undefined
      // (a name to be given back that another column has meanwhile: nothing is taken back, two columns have no one name)
      const key = (e: HeaderRename, name: string | null) => `${e.table}\n${name!.toLowerCase()}`
      // (the names those columns leave: they are free)
      const left = new Set(x.renamed.map((e) => key(e, which === 'prev' ? e.to : e.from)))
      const now = new Map(x.renamed.map((e) => [e.table, this.columnsOf(e.table)]))
      const taken = (e: HeaderRename) => {
        const back = which === 'prev' ? e.from : e.to
        return now.get(e.table)!.has(back!.toLowerCase()) && !left.has(key(e, back))
      }
      if (x.renamed.some(taken)) return undefined
      ch.renamed = x.renamed
    }
    if (x.parts) {
      const parts: PartEdit[] = []
      for (const p of x.parts) {
        if (!p || typeof p.path !== 'string' || !this.wb.pkg.has(p.path) || !Array.isArray(p.edits) || !p.edits.every((e) => Array.isArray(e) && e.length === 5 && typeof e[0] === 'string' && typeof e[1] === 'string' && typeof e[2] === 'string')) return undefined
        const now = await this.wb.pkg.text(p.path)
        const to = patchPart(now, p, which)
        if (to !== now) parts.push(which === 'prev' ? { path: p.path, prev: to, next: now } : { path: p.path, prev: now, next: to })
      }
      if (parts.length) {
        ch.parts = parts
        ch.book = await this.bookAfter(parts, which)
      }
    }
    if (x.grown) {
      await this.regrow(ch, x.grown, which)
      // (nothing of the growth is here to give back or take in, as a column somebody names: the operation is none, so
      // that an undo goes on to the step before)
      if (!ch.cells.length && !ch.parts && !ch.rules?.length && !ch.others?.length && !ch.lay && !ch.restyle && !ch.ref && !ch.sections && !x.cm) return undefined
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
      if (x.comment === true) ch.comment = true
    }
    if (x.filtered) ch.filtered = true
    if (typeof x.byColumn === 'boolean') ch.byColumn = x.byColumn
    if (typeof x.dayFirst === 'boolean') ch.dayFirst = x.dayFirst
    if (x.sheetwide) ch.sheetwide = true
    if (!ok) return undefined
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
    this.wb.styles = parseSheetStyles(parseXml(xml), this.wb.theme, this.wb.checkboxes)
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
      sheet, rows: d.maxRow + 1, cols: d.maxCol + 1, rowSizes, done: true, colInfo: d.colInfo, defaultColW: d.defaultColW, ...(d.zeroHeight ? { zeroHeight: true } : {}),
      defaultRowH: d.defaultRowH, frozen: d.frozen, gridLines: d.gridLines, merges: d.merges, filter: sheetFilter(d), tableFilters: this.wb.tableFilters(sheet), tableEnds: this.wb.tableEnds(sheet),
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

  /**
   * Operations made one after the other (`make`: one of them), as one step of undo. One that is refused refuses them
   * all: those before it are taken back, and what could be redone still can. An `optional` one that is refused is left
   * out instead.
   */
  async sheetOps<T extends SheetOp | Range>(ops: T[], make: (op: T) => Promise<XlsxEditResult>, optional?: (op: T) => boolean): Promise<XlsxEditResult | null> {
    if (ops.length > MAX_JOINED) throw new Error(`More than ${MAX_JOINED} operations cannot be one step`)
    return this.keepSteps(() => this.makeAll(ops, make, optional))
  }

  private async makeAll<T extends SheetOp | Range>(ops: T[], make: (op: T) => Promise<XlsxEditResult>, optional?: (op: T) => boolean): Promise<XlsxEditResult | null> {
    await this.ready()
    const [before, redo] = [this.steps, this.redoStack]
    const made = (x: Change | undefined) => x?.step !== undefined && x.step > before
    const results: XlsxEditResult[] = []
    try {
      // (what these write is not made of what cells show, as a paste or a fill may be)
      const rows = ops.every((op) => 'op' in op && (op.op === 'insertRows' || op.op === 'deleteRows' || op.op === 'insertCols' || op.op === 'deleteCols'))
      for (const [i, op] of ops.entries()) {
        if (rows) this.later = { more: i < ops.length - 1, owed: false }
        try {
          results.push(await make(op))
        } catch (e) {
          if (!optional?.(op)) throw e
        }
        this.undoStack.forEach((x, i, all) => {
          if (made(x) && made(all[i - 1]) && x.with === undefined) x.joins = all[i - 1].step
        })
      }
    } catch (e) {
      this.later = undefined
      while (made(this.undoStack.at(-1))) this.undoOne()
      this.redoStack = redo
      throw e
    } finally {
      this.later = undefined
    }
    return results.length > 1 ? { ...results.pop()!, earlier: results } : (results[0] ?? null)
  }

  async sheetOp(sheet: number, given: SheetOp): Promise<XlsxEditResult> {
    // (a table that grows names its new columns itself)
    if (given.op === 'table') return this.changeSheet(sheet, given)
    return this.withHeaders(() => this.changeSheet(sheet, given))
  }

  private async changeSheet(sheet: number, given: SheetOp): Promise<XlsxEditResult> {
    await this.ready()
    const d = this.sheet(sheet)
    const op = this.leavingOut(d, given)
    this.guardOp(d, op)
    this.denyCutOp(sheet, d, op)
    await this.denyLinkPart(sheet, d, op)
    const name = this.wb.sheets[sheet].name
    const all: Range = { r0: 0, c0: 0, r1: Math.max(0, d.maxRow + 50), c1: Math.max(0, d.maxCol + 10) }
    const lay = (fn: () => void, range = all): XlsxEditResult => {
      const before = layoutState(d)
      fn()
      const ch: Change = { sheet, cells: [], range, ...(range === all ? { sheetwide: true } : {}), lay: layoutDelta(before, layoutState(d)) }
      this.newStep(ch)
      this.lastRecalc = []
      const recalc = rehid(ch.lay) ? this.recalcFiltered() : ch.lay?.merges && this.recalcMerged()
      return { sheet, range, ...(range === all ? { sheetwide: true } : {}), layout: this.layout(sheet), ...(recalc?.length ? { recalc } : {}) }
    }
    switch (op.op) {
      case 'table':
        return this.growTable(sheet, d, op)
      case 'insertRows':
      case 'deleteRows':
      case 'insertCols':
      case 'deleteCols': {
        if (d.pages) await this.moving(d)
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
        // A table whose data rows are all deleted keeps one, empty, as in Excel: a table of a header alone is none it
        // writes, and what names its columns would have no cells left. The first of them stays, the rows after it go.
        const emptied = op.op === 'deleteRows' ? this.wb.tables.filter((t) => t.sheet === name && t.headers && t.r0 === op.at - 1 && t.r1 - t.totals >= op.at && t.r1 - t.totals < op.at + op.n) : []
        const kept = emptied.length ? op.at : undefined
        // (the row kept is another table's header: the rest of that one goes, and its header alone is no table)
        if (kept !== undefined && this.wb.tables.some((t) => t.sheet === name && t.headers && t.r0 === kept && t.r1 < op.at + op.n)) throw new Error(TABLE_HEADER)
        const inEmptied = (c: number) => emptied.some((t) => c >= t.c0 && c <= t.c1)
        const unlink = kept === undefined ? [] : await this.typedLinks(sheet, [], emptied.map((t) => ({ r0: kept, r1: kept, c0: t.c0, c1: t.c1 })))
        if (kept !== undefined) await this.emptyRow(d, kept, emptied, inEmptied)
        const at = kept === undefined ? op.at : op.at + 1
        const delta = op.op.startsWith('insert') ? op.n : -(kept === undefined ? op.n : op.n - 1)
        // a dynamic array formula whose own row or column goes takes along what it filled: in the rows that stay it would be
        // left as typed values (after all that may refuse, and for what is really deleted)
        if (delta < 0) {
          for (const key of [...d.dynamic]) {
            const pos = axis === 'row' ? Math.floor(key / MAX_COL) : key % MAX_COL
            if (pos >= at && pos < at - delta) this.wb.calc.release(sheet, key)
          }
        }
        // (rows put right under the header row of a table take the format of its data, not its rules)
        const heads = axis === 'row' && delta > 0 ? this.wb.tables.filter((t) => t.sheet === name && t.headers && t.r0 === at - 1 && t.r1 >= at).map((t): [number, number] => [t.c0, t.c1]) : []
        const edits = shiftSheet(d, name, axis, at, delta, others, heads)
        if (delta > 0) dressInserted(d, axis, at, delta, this.wb.tables.filter((t) => t.sheet === name))
        // (the sizes the drawing is written for move with the rows: it is fitted to them as they were and are)
        const was = d.measure
        if (was) d.measure = { ...was, [axis]: was[axis].shifted(at, delta, measureOf(d)[axis]) }
        const shift: Transform = { kind: 'shift', sheet: name, shift: { axis, at, delta, ...(d.rowLimit > MAX_ROWS ? { rows: d.rowLimit } : {}), ...(heads.length ? { heads } : {}) } }
        const ref: RefChange = { kind: 'shift', path: this.wb.sheets[sheet].path, sheet: name, shift: shift.shift }
        this.follow(ref)
        // what else points at the cells follows them: names, tables, pictures, charts (the sheet's own filters, links… when it is written)
        const followed = await followParts(this.wb.pkg, shift, [{ path: this.wb.sheets[sheet].path, name }], this.wb.mainPath, this.wb.sheets, was && { was, now: d.measure! })
        for (const h of followed.headers) setEntry(d, h.r, h.c, [T_STR, h.text, getEntry(d, h.r, h.c)?.[2] ?? 0])
        if (followed.parts.length) this.bookChanged = true
        // (the names and tables the formulas know are those of the parts as they are now)
        const book: BookState = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
        if (followed.parts.length) await this.wb.loadNames()
        if (delta > 0 && axis === 'row')
          for (const [key, f] of await this.calculatedIn(name, at, delta)) {
            const [r, c] = [Math.floor(key / MAX_COL), key % MAX_COL]
            setEntry(d, r, c, [T_STR, '=' + f, getEntry(d, r, c)?.[2] ?? this.lockStyleAt(d, r, c)])
            setFormula(d, key, f)
          }
        const cm = this.shiftComments(this.wb.sheets[sheet].path, axis, at, delta, kept === undefined ? undefined : { row: kept, has: inEmptied })
        this.formulaTouched = true
        // (`after` is taken once nothing more is to be rewritten)
        const ch: Change = { sheet, cells: [], range: all, sheetwide: true, full: { before, after: before }, cm, ref }
        if (edits.length) ch.others = edits.map((e) => ({ sheet: this.indexOf(e.d), key: e.key, prev: e.prev, next: e.next }))
        if (followed.parts.length) ch.parts = followed.parts
        // the lists of the other sheets that name cells of this one
        const followLists = () => {
          for (const o of others) {
            if (o.d === d || !o.d.validations.length) continue
            const moved = mapValidations(o.d.validations, (f) => shiftFormula(f, { sheet: name, formulaSheet: o.name, axis, at, delta, rows: d.rowLimit }))
            if (moved.every((v, i) => v === o.d.validations[i])) continue
            const had = ch.rules?.find((v) => v.sheet === this.indexOf(o.d))
            if (had) had.after = moved
            else (ch.rules ??= []).push({ sheet: this.indexOf(o.d), before: o.d.validations, after: moved })
            setValidations(o.d, moved)
          }
        }
        // (rows put in right above the totals row of a table are the last of its data: the ranges over its columns take them in)
        const grows = axis === 'row' && delta > 0 ? book.tables.filter((t) => t.sheet === name && t.totals && t.r1 === at && at > t.r0 + t.headers).map((t) => growOf(t, at + delta - 1)) : []
        if (grows.length) followLists()
        for (const g of grows) await this.growRefs(ch, g)
        // tables that are gone leave their sheet, and what named them, or a column deleted, reads #REF!
        const ids = new Set(followed.removed.filter((x) => x.path === this.wb.sheets[sheet].path).map((x) => x.id))
        if (ids.size) this.addSections(ch, dropTableParts(this.tailEntry(this.wb.sheets[sheet], await this.tailOf(this.wb.sheets[sheet].path)), ids))
        if (followed.gone.length) {
          // (said of the operation: a formula typed meanwhile that names one of them reads #REF! too)
          ch.renamed = followed.gone.map((x) => {
            const t = book.tables.find((y) => y.name === x.table)!
            return { ...x, sheet: this.wb.sheets[sheet].path, area: { r0: t.r0, c0: t.c0, r1: t.r1, c1: t.c1 } }
          })
          await this.followColumns(ch, followed.gone)
          await this.wb.loadNames()
        }
        await this.fitTables(ch, book, [sheet])
        const recalc = this.recalcAll()
        ch.full!.after = snapshot(d)
        if (!grows.length) followLists()
        // what the other sheets keep after their rows (conditional formats, links…) may name the cells that moved: they are written again,
        // with the rows / columns of this one counted (`followTail`)
        for (const o of others) if (o.d !== d) await this.markIfNames(o.d, name)
        if (ch.parts?.length) {
          ch.book = { before: book, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
        }
        this.newStep(ch)
        await this.relink(sheet, ch, unlink)
        return { sheet, range: all, sheetwide: true, layout: this.layout(sheet), recalc, relocated: { kind: 'shift', sheet: this.wb.sheets[sheet].path, axis, at, n: delta, ...(d.rowLimit > MAX_ROWS ? { rows: d.rowLimit } : {}) }, ...(kept === undefined ? {} : { keptRow: true }), ...(grows.length ? { grows } : {}) }
      }
      case 'merge':
      case 'unmerge': {
        const R = op.range
        let blocks: Range[] =
          op.op === 'unmerge' || !op.mode || op.mode === 'all'
            ? [R]
            : op.mode === 'across'
              ? Array.from({ length: R.r1 - R.r0 + 1 }, (_, i) => ({ r0: R.r0 + i, r1: R.r0 + i, c0: R.c0, c1: R.c1 }))
              : Array.from({ length: R.c1 - R.c0 + 1 }, (_, i) => ({ r0: R.r0, r1: R.r1, c0: R.c0 + i, c1: R.c0 + i }))
        // what was refused where it was asked for (`denyCut`) arrives after a change that made it so: the blocks that
        // would cut through a table, an array or a PivotTable are dropped, the same in every copy
        const asked = blocks.length
        if (op.op === 'merge' && this.unchecked) blocks = blocks.filter((b) => !cutBy(d, name, { kind: 'merge', range: b }, this.wb.tables, this.wb.pivots))
        const kept = (r: number, c: number) => asked === blocks.length || blocks.some((b) => r >= b.r0 && r <= b.r1 && c >= b.c0 && c <= b.c1)
        // like Excel: only the first value of each merged block survives, row by row, and goes into the block's first cell
        const clear: CellInput[] = []
        const moved = new Map<number, number>()
        let dropped = 0
        // The right and bottom lines of the first cell of a block are its right and bottom edge from now on, where the
        // cells that are along those have none: they are given them, for an edge shows what its own cells say (`givenBorder`)
        const xfs = this.wb.styles.xfs
        const lines = new Map<number, { st: number; right: boolean; bottom: boolean }>()
        const far: { key: number; st: number; from: number; right: boolean; bottom: boolean }[] = []
        if (op.op === 'merge') {
          const stays = (r: number, c: number) => (r === R.r0 || op.mode === 'across') && (c === R.c0 || op.mode === 'down')
          await this.denyHidden(d, R, HIDDEN_MERGE, (r, c) => !stays(r, c))
          // (what a merged cell covers already is not seen: it gives way to the first value that is, and is not counted)
          const over = mergeAt(d.merges)
          const covered = (r: number, c: number) => [over(r, c)].some((m) => m && (m.r0 !== r || m.c0 !== c))
          const lineOf = (block: number, st: number) => {
            const x = { st, right: !!xfs[st]?.css.borderRight, bottom: !!xfs[st]?.css.borderBottom }
            lines.set(block, x)
            return x
          }
          /** the blocks that have their value, by their row or column (rows come in order: of those merged each by itself, only the one at hand) */
          const have = new Set<number>()
          /** the first formula that shows nothing (`=""`) of a block without a value so far: it goes along where none comes */
          const blank = new Map<number, [to: number, from: number]>()
          // (read off the file where the rows are not in memory: those that lose nothing need no room there)
          await this.cellsIn(d, R, [], (r, row, k) => {
            const c = row[k] as number
            if (!kept(r, c)) return
            const block = op.mode === 'across' ? r : op.mode === 'down' ? c : 0
            const formula = d.formulas.has(r * MAX_COL + c)
            const shows = row[k + 1] !== T_EMPTY && row[k + 2] !== ''
            if (op.mode === 'across' && !lines.has(block)) lines.clear()
            const has = lines.get(block) ?? lineOf(block, stays(r, c) ? (row[k + 3] as number) : this.defaultAt(d, op.mode === 'across' ? r : R.r0, op.mode === 'down' ? c : R.c0))
            if (!stays(r, c) && (has.right || has.bottom)) {
              const css = xfs[row[k + 3] as number]?.css
              const right = has.right && (op.mode === 'down' || c === R.c1) && !css?.borderRight
              const bottom = has.bottom && (op.mode === 'across' || r === R.r1) && !css?.borderBottom
              if (right || bottom) far.push({ key: r * MAX_COL + c, st: row[k + 3] as number, from: has.st, right, bottom })
            }
            const to = (op.mode === 'across' ? r : R.r0) * MAX_COL + (op.mode === 'down' ? c : R.c0)
            const free = !have.has(block) && !covered(r, c)
            // (a value a formula spilled here is not the cell's own: it stays the formula's, and is not moved as a constant.
            // Nor may the outcome hang on it: in a room, a copy whose merge was taken back may not have spilled again yet)
            const spilled = !formula && d.dynamic.size > 0 && this.wb.calc.spilledAt(sheet, r * MAX_COL + c)
            if (free && !spilled && (shows || (formula && stays(r, c)))) {
              if (op.mode === 'across') have.clear()
              have.add(block)
              blank.delete(block)
              if (!stays(r, c)) moved.set(to, r * MAX_COL + c)
            } else if (shows && !stays(r, c) && !covered(r, c)) dropped++
            else if (free && formula && !blank.has(block)) blank.set(block, [to, r * MAX_COL + c])
            if ((shows || formula || row[k + 2] !== '') && !stays(r, c)) clear.push({ r, c, input: '' })
          })
          for (const [to, from] of blank.values()) moved.set(to, from)
          for (const to of moved.keys()) clear.push({ r: Math.floor(to / MAX_COL), c: to % MAX_COL, input: '' })
        }
        const redo = this.redoStack
        const ed = far.length ? await this.styles() : undefined
        if (far.length) await this.writable(d, Math.floor(far[0].key / MAX_COL), Math.floor(far[far.length - 1].key / MAX_COL))
        const res = lay(() => {
          setMerge(d, R, false)
          if (op.op === 'merge') for (const b of blocks) setMerge(d, b, true)
        }, R)
        if (clear.length) {
          this.asked.add(clear)
          try {
            const { styles, recalc, grown } = await this.enter(sheet, clear, {}, undefined, undefined, undefined, moved)
            // (the format a value brought, and the formulas that read the cells: for the view)
            Object.assign(res, { ...(styles && { styles }), ...(recalc && { recalc }), ...(grown && { grown }), ...(dropped && { dropped }) })
          } catch (e) {
            // (refused, for a formula that reads them reads more rows than fit, say: nothing is merged either)
            this.undoOne()
            this.redoStack = redo
            throw e
          }
          const last = this.undoStack.pop()!
          const merged = this.undoStack[this.undoStack.length - 1]
          merged.cells = last.cells
          // (and with the values the links of the cells, for Undo too)
          Object.assign(merged, { links: last.links, relinked: last.relinked })
          if (last.lay?.rows) merged.lay = { ...merged.lay, rows: [...(merged.lay?.rows ?? []), ...last.lay.rows] }
        }
        if (ed) {
          const known = this.wb.styles.xfs.length
          const made = far.map((x) => ed.withSides(x.st, { ...(x.right ? { right: ed.lineAt(x.from, 'right') } : {}), ...(x.bottom ? { bottom: ed.lineAt(x.from, 'bottom') } : {}) }))
          const restyle = { keys: Float64Array.from(far, (x) => x.key), before: Int32Array.from(far, (x) => x.st), after: Int32Array.from(made) }
          const merged = this.undoStack[this.undoStack.length - 1]
          // (the cells emptied above are written after the formats when the step is made again)
          const to = new Map(far.map((x, i) => [x.key, made[i]]))
          merged.cells = merged.cells.map((x) => (to.has(x.key) ? { ...x, next: [x.next?.[0] ?? T_EMPTY, x.next?.[1] ?? '', to.get(x.key)!] } : x))
          merged.restyle = restyle
          this.restyle(d, restyle, 'next')
          const added = this.restyled(ed, known)
          if (added.length) Object.assign(res, { styles: [...((res as XlsxEditResult).styles ?? []), ...added] })
        }
        return res
      }
      case 'hideRows':
        return lay(() => {
          // (rows hidden because the file does not list them, shown to the last one there is: said of the sheet, or
          // each of its rows would be written)
          if (!op.hidden && d.zeroHeight && op.b >= d.rowLimit - 1 && op.a < d.rowLimit / 2) return d.showFrom(op.a)
          for (let r = op.a; r <= op.b; r++) {
            if (op.hidden) d.rowAttrs.set(r, { ...(d.rowAttrs.get(r) ?? {}), hidden: true })
            else d.showRow(r)
            d.dirtyRows.add(r)
          }
        })
      case 'hideCols':
        return lay(() => hideCols(d, op.a, op.b, op.hidden))
      case 'outline': {
        const rows = op.axis === 'rows'
        const size = rows ? d.rowLimit : MAX_COL
        // (from a host or a peer: checked before a row is walked)
        if (!isRuns(op.hide, size) || !isRuns(op.show, size) || !Array.isArray(op.marks) || !op.marks.every((m) => Array.isArray(m) && Number.isInteger(m[0]) && m[0] >= 0 && m[0] < size)) throw new Error('Not rows or columns to fold')
        // (as a room is told them, the rows that come back are said: a copy that joined since remembers no fold)
        const stays = rows && !op.exact && op.show.length ? await this.wb.staysHidden(sheet, d) : () => false
        // (of before this fold marks its groups collapsed)
        const shut = rows && op.hide.length ? this.wb.shutRows(d) : []
        const back: number[] = []
        const res = await lay(() => {
          for (const [a, b] of op.hide) {
            if (rows) for (let r = a; r <= b; r++) foldRow(d, r, shut)
            else hideCols(d, a, b, true)
          }
          for (const [a, b] of op.show) {
            if (rows) {
              for (let r = a; r <= b; r++) {
                if (!d.rowHidden(r) || stays(r)) continue
                hideRow(d, r, false)
                back.push(r)
              }
            } else hideCols(d, a, b, false)
          }
          for (const [i, on] of op.marks) {
            if (!rows) {
              setColCollapsed(d, i, !!on)
              continue
            }
            const cur = d.rowAttrs.get(i)
            const { collapsed: was, ...rest } = cur?.x ?? {}
            if (!!was === !!on) continue
            const x = on ? { ...rest, collapsed: '1' } : rest
            const { x: _x, ...bare } = cur ?? {}
            const next = Object.keys(x).length ? { ...bare, x } : bare
            d.keepRow(i, next)
            d.dirtyRows.add(i)
          }
        })
        return res && rows && op.show.length ? { ...res, unfolded: runsOf(back) } : res
      }
      case 'gridlines':
        return lay(() => {
          d.gridLines = op.show
          d.dirtyView = true
        })
      case 'colWidth':
        return lay(() => setColWidth(d, op.c0, op.c1, op.px))
      case 'widen':
        if (op.joins === undefined) return lay(() => op.cols.forEach(({ c, px }) => setColWidth(d, c, c, px)))
        this.widen(sheet, d, op.cols, op.joins)
        return { sheet, range: all, sheetwide: true, layout: this.layout(sheet) }
      case 'rowHeight': {
        const { px } = op
        if (px !== undefined) return lay(() => setRowHeight(d, op.r0, op.r1, px))
        const rows = rowsWithHeight(d, op.r0, op.r1)
        // (none to take away: no step, and what can be redone stays)
        if (!rows.length) return { sheet, range: all }
        const res = lay(() => clearRowHeights(d, rows))
        // (named: the heights written for rows that are not fitted by themselves join it)
        return { ...res, step: this.steps }
      }
      case 'rowHeights':
        if (op.joins === undefined) return lay(() => op.rows.forEach(([r0, r1, px]) => setRowHeight(d, r0, r1, px)))
        this.heighten(sheet, d, op.rows, op.joins)
        return { sheet, range: all, sheetwide: true, layout: this.layout(sheet) }
      case 'freeze':
        return lay(() => {
          d.frozen = { rows: op.rows, cols: op.cols }
          d.dirtyView = true
        })
      case 'clear': {
        return skipping(await this.clear(sheet, d, op.range, op.skip, op.cut, op.keeps, op.checks), op.skip)
      }
      case 'paste':
        return skipping(await this.paste(sheet, d, op), op.skip)
      case 'fill': {
        const range = fillRange(d, op.range)
        await this.writable(d, range.r0, range.r1)
        return skipping(await this.fill(sheet, d, range, op.skip ?? [], op.dir, op.mode, op.src, op.names), op.skip)
      }
      case 'sort':
        const sorted = toEnd(d, op.range)
        await this.writable(d, sorted.r0, sorted.r1)
        return this.sort(sheet, d, sorted, op.col, !!op.desc, op.order)
      case 'validate': {
        const R: Range = { r0: Math.max(0, op.range.r0), c0: Math.max(0, op.range.c0), r1: Math.min(op.range.r1, MAX_ROWS - 1), c1: Math.min(op.range.c1, MAX_COL - 1) }
        if (R.r1 < R.r0 || R.c1 < R.c0) throw new Error('No cells to validate')
        // (a whole column may be given a list: the view is told of the cells there are)
        const there = this.used(d, R)
        const range: Range = { ...R, r1: Math.max(R.r0, there.r1), c1: Math.max(R.c0, there.c1) }
        const next = withoutRange(d.validations, R)
        // (an operation of a room is applied as it was where it was made)
        if (op.rule?.source !== undefined && !this.unchecked) this.listSource(sheet, op.rule.source)
        if (op.rule) {
          // the list these cells all had, edited: its messages are the file's own, and stay
          const had = validationAt(d.validations, R.r0, R.c0)
          next.push(listValidation(R, op.rule, had?.ranges.some((g) => g.r0 <= R.r0 && g.r1 >= R.r1 && g.c0 <= R.c0 && g.c1 >= R.c1) ? had : undefined, this.wb.formulaBook()))
        }
        // nothing to take away: nothing to undo either
        else if (next.length === d.validations.length && next.every((v, i) => v === d.validations[i])) return { sheet, range }
        // (the lists are kept whole, for the change to put back as they were when nothing was set since; it puts back the rules of `R` only otherwise)
        this.newStep({ sheet, cells: [], range, rules: [{ sheet, range: R, before: d.validations, after: next }] })
        setValidations(d, next)
        return { sheet, range }
      }
      case 'link':
        return skipping(await this.link(sheet, d, op), op.skip)
      case 'filter':
      case 'filterBy':
        return this.filter(sheet, d, op)
    }
  }

  /** the `link` operation: the links of its cells, their look and the text of an empty first one, as one step */
  private async link(sheet: number, d: SheetData, op: Extract<SheetOp, { op: 'link' }>): Promise<XlsxEditResult> {
    const R: Range = { r0: Math.max(0, op.range.r0), c0: Math.max(0, op.range.c0), r1: Math.min(op.range.r1, MAX_ROWS - 1), c1: Math.min(op.range.c1, MAX_COL - 1) }
    if (R.r1 < R.r0 || R.c1 < R.c0) throw new Error('No cells to link')
    if ([op.link?.to, op.link?.at].some((s) => typeof s === 'string' && s.length > MAX_LINK)) throw new Error(LINK_LONG)
    const next = readLink(op.link)
    // (the file is read by other programs: a link that runs code is not written into it)
    if (op.link && (!next || !(next.to || next.at) || (next.to && !safeHref(next.to)))) throw new Error(BAD_LINK)
    const links = await this.sheetLinks(sheet, !!next)
    const areas = rowsLeft(R, op.skip ?? [])
    const linked = links?.within(areas, MAX_CELLS_AT_ONCE) ?? []
    const first = areas.length ? areas[0].r0 * MAX_COL + R.c0 : -1
    const keys = new Set<number>(linked)
    if (next) {
      if (areas.reduce((n, g) => n + g.r1 - g.r0 + 1, 0) * (R.c1 - R.c0 + 1) > MAX_LINKED) throw new Error(`Too many cells to link at once (over ${MAX_LINKED.toLocaleString()}): select fewer`)
      for (const g of areas) for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) keys.add(r * MAX_COL + c)
    }
    if (!keys.size) return { sheet, range: R }
    if (links) partsNone(links, keys)
    // (merged cells show their first: the link is on that one)
    const covered = new Set<number>()
    for (const m of next ? d.merges : []) {
      if (m.r1 < R.r0 || m.r0 > R.r1 || m.c1 < R.c0 || m.c0 > R.c1) continue
      for (let r = Math.max(m.r0, R.r0); r <= Math.min(m.r1, R.r1); r++) for (let c = Math.max(m.c0, R.c0); c <= Math.min(m.c1, R.c1); c++) if (r !== m.r0 || c !== m.c0) covered.add(r * MAX_COL + c)
    }
    const read = await this.linkReader(sheet)
    const changes = [...keys].flatMap((key): LinkChange[] => {
      const prev = read(links?.at(key))
      const own = covered.has(key) ? null : next
      // (what the file says of a link that is edited, its tip and its `display`, stays)
      const to = own && prev ? { ...own, ...(own.tip === undefined && prev.tip !== undefined ? { tip: prev.tip } : {}), ...(own.show === undefined && prev.show !== undefined ? { show: prev.show } : {}) } : own
      return sameLink(prev, to) ? [] : [{ key, prev, next: to }]
    })
    // (in a room others may have filled the sheet meanwhile: then it does nothing, in every copy, see `conflictsX`)
    if (links && full(links, new Map(changes.map((l) => [l.key, l.next])))) {
      if (!this.unchecked) throw new Error(LINKS_FULL)
      return { sheet, range: R }
    }
    const rows = [...new Set([...keys].map((key) => Math.floor(key / MAX_COL)))]
    await this.hold([], d, rows.map((r): [number, number] => [r, r]))
    const ed = await this.styles()
    const xfs = this.wb.styles.xfs
    const before = xfs.length
    const said = text(op.text) ?? next?.to ?? next?.at ?? ''
    const [r0, c0] = [Math.floor(first / MAX_COL), first % MAX_COL]
    const had = first < 0 ? undefined : getEntry(d, r0, c0)
    // (an empty header stays empty: the columns are named by what they hold)
    const says = !!next && !!said && first >= 0 && (!had || had[0] === T_EMPTY) && !d.formulas.has(first) && !this.headerCells(sheet)(r0, c0)
    if (says) this.denyCut(sheet, d, { kind: 'cells', cells: [{ r: r0, c: c0, input: said }] })
    const cells: CellChange[] = []
    const restyle: { key: number; before: number; after: number }[] = []
    for (const key of keys) {
      const [r, c] = [Math.floor(key / MAX_COL), key % MAX_COL]
      const prev = read(links?.at(key))
      const to = covered.has(key) ? null : next
      const e = getEntry(d, r, c)
      const st = e?.[2] ?? this.lockStyleAt(d, r, c)
      // (a link that has a look already keeps it: only its address is another one)
      const look = to && !prev ? ed.derive(st, LINK_LOOK) : !to && prev && this.looksLinked(st) ? ed.derive(st, { color: null, u: false }) : st
      if (to && says && key === first) cells.push({ key, prev: e, prevF: undefined, next: [T_STR, said, look], nextF: undefined })
      else if (look !== st) restyle.push({ key, before: e ? st : -1, after: look })
    }
    if (!changes.length && !cells.length && !restyle.length) return { sheet, range: R }
    const looks = restyle.length ? { keys: Float64Array.from(restyle, (x) => x.key), before: Int32Array.from(restyle, (x) => x.before), after: Int32Array.from(restyle, (x) => x.after) } : undefined
    if (looks) this.restyle(d, looks, 'next')
    if (cells.length) this.apply(d, cells, 'next')
    else this.lastRecalc = []
    const styles = this.restyled(ed, before)
    const res = this.record(sheet, cells, this.spanOf([...keys]), undefined, looks)
    res.styles = styles
    await this.relink(sheet, this.undoStack[this.undoStack.length - 1], changes, true)
    return res
  }

  /** whether format `st` looks as a link does: underlined, in the color `link` gives or the theme's color of links */
  private looksLinked(st: number): boolean {
    const xf = this.wb.styles.xfs[st]
    const ink = xf?.ink?.toLowerCase()
    return !!ink && /underline/.test(String(xf!.css.textDecoration ?? '')) && (ink === LINK_LOOK.color || ink === this.wb.theme.colors.hlink?.toLowerCase())
  }

  /** formulas that leave hidden rows out (SUBTOTAL, AGGREGATE) are computed again when rows are hidden or shown */
  private recalcFiltered(): number[] {
    for (const d of this.wb.sheetsData.values()) for (const f of d.formulas.values()) if (/\b(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(f)) return this.recalcAll()
    return []
  }

  /**
   * Which rows under the filter's header its criteria that are not set here hide (1), once its columns have the ones of
   * `cols`; undefined when it has none. The file says it of the rows the values let through: those that are hidden.
   * Of the others a change of the filter remembers it (`RowAttrs.kept`), and before the first one it is worked out,
   * where that can be done (`criteria.ts`).
   */
  private async keptOut(d: SheetData, f: Merge, cols: Map<number, FilterCol>): Promise<Uint8Array | undefined> {
    const kept = [...cols].flatMap(([c, x]) => ('kept' in x && !x.bare ? [{ c, test: x.test }] : []))
    if (!kept.length) return undefined
    const pass = await this.wb.filterPass(d, f, d.filterCols)
    // hidden by one that is not there any more (its column was given values): only by those left, as far as they tell
    const gone = [...d.filterCols].some(([c, x]) => 'kept' in x && !x.bare && !(cols.get(c) && 'kept' in cols.get(c)!))
    const said = !gone || kept.some((k) => !k.test)
    const fails = new Uint8Array(pass.length)
    for (const { c, test } of kept) {
      if (!test) continue
      const lets = criterionTest(test, this.wb.date1904)
      const { text, num } = await this.wb.shownCol(d, c, f.r0 + 1, f.r1)
      for (let i = 0; i < fails.length; i++) if (!fails[i] && !lets(text[i], num[i])) fails[i] = 1
    }
    return pass.map((p, i) => {
      const a = d.rowAttrs.get(f.r0 + 1 + i)
      // (a row that is shown passes them all, whatever its cells hold by now: a filter is not applied again by itself)
      if (!d.rowHidden(f.r0 + 1 + i, a)) return 0
      return said && (p || a?.kept) ? 1 : fails[i]
    })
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
      if (R && !(R.r0 >= 0 && R.c0 >= 0 && R.r1 >= R.r0 && R.c1 >= R.c0 && R.r0 < d.rowLimit && R.c0 < MAX_COL)) throw new Error('Not a range to filter')
      // (the rows and columns the sheet has: a whole column selected is filtered as far as its cells go)
      next = !R ? undefined : op.exact ? { r0: R.r0, c0: R.c0, r1: R.r1, c1: R.c1 } : { r0: R.r0, c0: R.c0, r1: Math.max(R.r0, Math.min(R.r1, last)), c1: Math.max(R.c0, Math.min(R.c1, Math.max(d.maxCol, R.c0))) }
      if (!was && !next) return { sheet, range: { r0: 0, c0: 0, r1: 0, c1: 0 }, sheetwide: true }
      // (a table's filter is its own part's: the cells of one cannot be under the sheet's too)
      const on = this.wb.sheets[sheet]?.name
      if (next && this.wb.tables.some((t) => t.sheet === on && t.r1 >= next!.r0 && t.r0 <= next!.r1 && t.c1 >= next!.c0 && t.c0 <= next!.c1)) throw new Error(TABLE_FILTER)
      cols = new Map()
      range = { r0: Math.min(was?.r0 ?? Infinity, next?.r0 ?? Infinity), c0: 0, r1: Math.max(was?.r1 ?? 0, next?.r1 ?? 0), c1: Math.max(d.maxCol, 0) }
    } else {
      // (a column that is not the filter's any more — the filter was taken off, its columns deleted — has no values to set)
      if (!was || op.col < was.c0 || op.col > was.c1) return { sheet, range: { r0: 0, c0: 0, r1: 0, c1: 0 }, sheetwide: true }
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
      const pass = await this.wb.filterPass(d, next, cols)
      hide = pass.map((p) => 1 - p)
    }
    // the rows hidden by criteria that are not set here (a custom filter, a top 10…) stay so
    const out = n && was && op.op === 'filterBy' ? await this.keptOut(d, was, cols) : undefined
    if (out && !given) for (let i = 0; i < n; i++) if (out[i]) hide[i] = 1
    const before = layoutState(d)
    if (op.op === 'filterBy')
      for (let i = 0; i < n; i++) {
        const r = was!.r0 + 1 + i
        hideRow(d, r, !!hide[i])
        const a = d.rowAttrs.get(r)
        // (and what a fold found of a row it hides no longer holds: this decides it now)
        if (a && (a.fold || !!a.kept !== !!(hide[i] && out?.[i]))) d.rowAttrs.set(r, { ...a, fold: undefined, kept: !!(hide[i] && out?.[i]) || undefined })
      }
    // the filter taken off, or put elsewhere: the rows it hid show again (a filter put on hides none yet, and shows none)
    else if (was) for (let r = was.r0 + 1; r <= was.r1; r++) hideRow(d, r, false)
    d.filter = next && { ...next }
    d.filterCols = cols
    d.dirtyFilter = true
    this.newStep({ sheet, cells: [], range, sheetwide: true, lay: layoutDelta(before, layoutState(d)), filtered: true })
    const filtered: [number, number][] = []
    for (let i = 0; i < n && filtered.length <= FILTER_RUNS_MAX; i++) {
      if (!hide[i]) continue
      const from = i
      while (i + 1 < n && hide[i + 1]) i++
      filtered.push([from + 1, i + 1])
    }
    const recalc = this.recalcFiltered()
    return { sheet, range, sheetwide: true, layout: this.layout(sheet), ...(filtered.length <= FILTER_RUNS_MAX ? { filtered } : {}), ...(recalc.length ? { recalc } : {}) }
  }

  /**
   * The values of a column of the sheet's filter, for its list: the distinct ones its cells show in the rows the
   * other columns let through, in order (numbers and dates by value, then texts as they sort, blank cells last),
   * and the ones whose rows are shown.
   */
  async filterValues(sheet: number, col: number, signs?: ShownSigns): Promise<FilterValues> {
    const d = this.sheet(sheet)
    const f = d.filter
    if (!f || col < f.c0 || col > f.c1) return { values: [], shown: null }
    const crit = d.filterCols.get(col)
    const others = await this.wb.filterPass(d, f, d.filterCols, col)
    // (nor are the values listed of rows a criterion that is not set here hides)
    const out = await this.keptOut(d, f, d.filterCols)
    const zeros = new Set<string>()
    const before = new Map<string, Set<string>>()
    const { text, num } = await this.wb.shownCol(d, col, f.r0 + 1, f.r1, zeros, before)
    const seen = new Map<string, { text: string; label: string; num: number }>()
    let capped = false
    for (let i = 0; i < text.length; i++) {
      if (!others[i] || out?.[i]) continue
      const key = text[i].toLowerCase()
      if (seen.has(key)) continue
      if (seen.size >= FILTER_VALUES_MAX) {
        capped = true
        break
      }
      // (the values are what the file's criteria name; a reader of other signs is shown each in theirs)
      seen.set(key, { text: text[i], label: (signs && text[i] && !Number.isNaN(num[i]) ? this.wb.labelAt(d, f.r0 + 1 + i, col, signs) : undefined) ?? text[i], num: num[i] })
    }
    const sorted = [...seen.values()]
      .sort((a, b) => {
        if (!a.text || !b.text) return a.text ? -1 : b.text ? 1 : 0
        const [x, y] = [Number.isNaN(a.num), Number.isNaN(b.num)]
        if (x !== y) return x ? 1 : -1
        return x ? compare(a.text, b.text) : a.num - b.num
      })
    const values = sorted.map((v) => v.text)
    const labels = sorted.some((v) => v.label !== v.text) ? sorted.map((v) => v.label) : undefined
    return { values, ...(labels ? { labels } : {}), shown: crit && 'shown' in crit ? withZeros(crit.shown, text, zeros, before) : null, ...(capped ? { capped } : {}), ...(crit && 'kept' in crit && !crit.bare ? { other: true } : {}) }
  }

  /** the cells of `range` that are in the sheet: it may run to the last row / column (a whole column, the whole sheet) */
  private used(d: SheetData, range: Range): Range {
    return { r0: range.r0, c0: range.c0, r1: Math.min(lastRowOf(range), Math.max(d.maxRow, d.rows.length - 1)), c1: Math.min(range.c1, d.maxCol) }
  }

  /**
   * The block of filled cells `range` is part of: grown on every side while the row / column next to it (corners
   * included) holds something, as Excel takes "the data around the selection". In a list with a filter the filter says
   * the first row and the last (see `filterList`), and the filled cells the columns. And whether its first row reads as a header: that of a filter; text over values that are not, or over texts
   * that are all dates, numbers or addresses (`header.ts`); bold over rows that are not. Where all of it is words
   * there is no telling: `unsure` has what the first row shows. What sorting a selection sorts: whole rows of the
   * table (not the selected cells alone, which would part them from their rows), less its header.
   */
  async region(sheet: number, range: Range): Promise<Region> {
    const d = this.sheet(sheet)
    // inside a table (in its columns, over its rows) it is the table, less its total row, which stays where it is
    const on = this.wb.sheets[sheet]?.name
    const [t, more] = this.wb.tables.filter((t) => t.sheet === on && range.c0 >= t.c0 && range.c1 <= t.c1 && range.r0 <= t.r1 && range.r1 >= t.r0)
    if (t && !more) return { range: { r0: t.r0, c0: t.c0, r1: t.r1 - t.totals, c1: t.c1 }, header: t.headers > 0 }
    const last = Math.max(d.maxRow, d.rows.length - 1)
    const R: Range = { r0: Math.min(range.r0, Math.max(0, last)), c0: Math.min(range.c0, Math.max(0, d.maxCol)), r1: Math.min(lastRowOf(range), Math.max(0, last)), c1: Math.min(range.c1, Math.max(0, d.maxCol)) }
    R.r1 = Math.max(R.r0, R.r1)
    R.c1 = Math.max(R.c0, R.c1)
    // (the header rows of tables among its columns: a sort leaves out those it starts with)
    const headerRows = (R: Range) => {
      const rows = this.headed(sheet).filter((t) => t.c0 <= R.c1 && t.c1 >= R.c0).map((t) => t.r0)
      return rows.length ? { headerRows: rows } : {}
    }
    const list = this.filterList(d)
    if (list && R.c0 >= list.c0 && R.c1 <= list.c1 && R.r0 <= list.r1 && R.r1 >= list.r0) return { range: list, header: true, ...headerRows(list) }
    // A sheet read from its file by pages has no rows at hand to look around in: the rows are those asked for, and whole,
    // as they are records of a text file (the columns filled in some of its rows say nothing of the others).
    if (!d.pages) growBlock(d, R)
    else {
      ;[R.c0, R.c1] = [0, Math.max(0, d.maxCol)]
      // (a header is the first row of its block: one that follows another row is a row like the others)
      if (R.r0 > 0 && d.filter?.r0 !== R.r0) {
        await this.wb.ensure(d, R.r0 - 1, R.r0 - 1)
        if (entriesOf(d, R.r0 - 1, R).some((e) => e && e[0] !== T_EMPTY && e[1] !== '')) return { range: R, header: false, ...headerRows(R) }
      }
    }
    return { range: R, ...(await this.headerOf(d, R)), ...headerRows(R) }
  }

  /**
   * The list the sheet's filter is on. Its first row is the filter's, and so is its last one, when the filter has rows
   * under the first (else it goes down as far as cells are filled). Its columns are the filter's and those of the filled
   * cells next to them: a column written beside the filter is part of the rows, and is sorted with them.
   */
  private filterList(d: SheetData): Range | null {
    const f = d.filter
    if (!f) return null
    const one = f.r1 <= f.r0
    const R = { ...f, r1: Math.max(f.r0, Math.min(f.r1, Math.max(d.maxRow, d.rows.length - 1))) }
    // (whole rows, as in `region`)
    if (d.pages) return one ? null : { ...R, c0: 0, c1: Math.max(f.c1, d.maxCol) }
    growBlock(d, R, { top: true, bottom: !one })
    return R
  }

  /** what a cell holds, as text (a number as one digit: which it is does not matter here) */
  private textIn(e: Entry): string {
    return e[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : e[0] === T_NUM ? '0' : String(e[1])
  }

  /** whether the first row of the block `R` is its header (see `region`) */
  private async headerOf(d: SheetData, R: Range): Promise<Pick<Region, 'header' | 'unsure'>> {
    // (the filter's first row, with cells beside the filter)
    if (d.filter?.r0 === R.r0 && d.filter.c0 <= R.c1 && d.filter.c1 >= R.c0) return { header: true }
    if (R.r1 <= R.r0) return { header: false }
    const end = Math.min(R.r1, R.r0 + HEADER_LOOK)
    await this.wb.ensure(d, R.r0, end)
    const xfs = this.wb.styles.xfs
    const text = (e: Entry | null) => !!e && (e[0] === T_STR || e[0] === T_SST)
    const filled = (e: Entry | null) => !!e && e[0] !== T_EMPTY && e[1] !== ''
    const bold = (e: Entry | null) => Number((xfs[e?.[2] ?? 0]?.css as { fontWeight?: number | string } | undefined)?.fontWeight ?? 400) >= 600
    const labels: string[] = []
    // the columns the first row may name, by their place in the block
    const looks: (ColumnLook | undefined)[] = []
    let looked = 0
    let overValues = false
    let values = false
    let allBold = true
    let belowBold = false
    const first = entriesOf(d, R.r0, R)
    const second = entriesOf(d, R.r0 + 1, R)
    for (let i = 0; i <= R.c1 - R.c0; i++) {
      const top = first[i] ?? null
      const below = second[i] ?? null
      if (filled(top)) {
        if (!text(top) || d.formulas.has(R.r0 * MAX_COL + R.c0 + i)) return { header: false }
        const label = this.textIn(top!)
        labels.push(label)
        if (textKind(label)) values = true
        if (!bold(top)) allBold = false
        if (ColumnLook.names(label)) {
          looks[i] = new ColumnLook()
          looked++
        }
      }
      if (filled(below)) {
        if (!text(below) || d.formulas.has((R.r0 + 1) * MAX_COL + R.c0 + i)) overValues = true
        if (bold(below)) belowBold = true
      }
    }
    // (a row at a time, each gone through once: a cell is looked up from the start of its row)
    for (let r = R.r0 + 1; r <= end && looked; r++) {
      const row = d.rows[r]
      if (row)
        for (let k = 0; k < row.length; k += 4) {
          const i = (row[k] as number) - R.c0
          if (looks[i] && !looks[i]!.add(this.textIn([row[k + 1] as number, row[k + 2], 0]))) {
            looks[i] = undefined
            looked--
          }
        }
    }
    const named = looks.some((look) => look?.named)
    if (!labels.length) return { header: false }
    if (overValues || named || (allBold && !belowBold)) return { header: true }
    // (a date or a number among them: a row like the others)
    return values ? { header: false } : { header: false, unsure: labels }
  }

  /**
   * Clears the contents of every cell of `range` (formats stay), in one undo step. Every cell: also those of rows
   * the view has not shown yet (a whole column selected, the whole sheet). The rows of `skip` (those the filter hides)
   * keep theirs; none for cells that were cut, which go all.
   */
  /** the tables of `sheet` that a cut of `block` takes whole (their parts) */
  wholeIn(sheet: number, block: Range): string[] {
    return this.headed(sheet).flatMap((t) => (t.part && holdsRange(block, t) ? [t.part] : []))
  }

  private async clear(sheet: number, d: SheetData, range: Range, skip: RowRuns = [], cut?: Range, keeps?: string[], checks?: boolean): Promise<XlsxEditResult> {
    // (of a cut: the headers of the tables that lie whole in it stay, see `SheetOp`)
    const kept = cut ? this.headed(sheet).filter((t) => holdsRange(cut, t) || (Array.isArray(keeps) && !!t.part && keeps.includes(t.part))) : []
    const inputs: CellInput[] = []
    const many = () => new Error(`Too many cells to clear at once (over ${MAX_CELLS_AT_ONCE.toLocaleString()}): clear fewer rows or columns at a time, or delete them`)
    // checkboxes, by Delete: the ticked ones are unticked and stay; with none ticked, they go (as Excel does)
    const boxes = checks ? await this.checksIn(d, range, skip) : []
    const ticked = boxes.some((x) => x.on)
    // (on a protected sheet that does not let its cells be formatted, a checkbox stays)
    const flag = d.protection?.formatCells
    const gone = !ticked && (!d.protection || flag === '0' || flag === 'false') ? new Set(boxes.map((x) => x.r * MAX_COL + x.c)) : undefined
    const unticked = new Set(ticked ? boxes.map((x) => x.r * MAX_COL + x.c) : [])
    await this.cellsIn(d, range, skip, (r, row, k) => {
      const c = row[k] as number
      if (row[k + 1] === T_EMPTY && !d.formulas.has(r * MAX_COL + c)) return
      if (unticked.has(r * MAX_COL + c)) return
      if (kept.some((t) => r === t.r0 && c >= t.c0 && c <= t.c1)) return
      if (inputs.push({ r, c, input: '' }) > MAX_CELLS_AT_ONCE) throw many()
    })
    // (links go too: those of cells without a value as well, which may lie past the last cell)
    const links = await this.sheetLinks(sheet)
    const areas = links ? rowsLeft(range, skip) : []
    const linked = links?.within(areas, MAX_CELLS_AT_ONCE) ?? []
    for (const x of boxes) if (x.on) inputs.push({ r: x.r, c: x.c, input: 'FALSE' })
    // (an empty box is not among the cells with contents, and goes too)
    if (gone) for (const x of boxes) if (getEntry(d, x.r, x.c)?.[0] === T_EMPTY) inputs.push({ r: x.r, c: x.c, input: '' })
    if (!inputs.length && !linked.length) return { sheet, range }
    this.asked.add(inputs)
    const steps = this.undoStack.length
    const res = await this.enter(sheet, inputs, {}, undefined, links && { range: this.spanOf(linked.length ? linked : [range.r0 * MAX_COL + range.c0]), areas }, undefined, undefined, gone)
    const taken = new Set([...kept.map((t) => t.part), ...(Array.isArray(keeps) ? keeps : [])])
    if (taken.size && this.undoStack.length > steps) this.undoStack.at(-1)!.columns = await this.columnsNow(taken)
    return res
  }

  /** the checkboxes of `range` that can be turned: not those a formula or an array gives their value */
  private async checksIn(d: SheetData, range: Range, skip: RowRuns): Promise<{ r: number; c: number; on: boolean }[]> {
    const out: { r: number; c: number; on: boolean }[] = []
    const sheet = this.indexOf(d)
    const xfs = this.wb.styles.xfs
    await this.cellsIn(d, range, skip, (r, row, k) => {
      const c = row[k] as number
      const t = row[k + 1]
      if (!xfs[row[k + 3] as number]?.css.checkbox || (t !== T_BOOL && t !== T_EMPTY)) return
      if (d.formulas.has(r * MAX_COL + c) || this.wb.calc.spilledAt(sheet, r * MAX_COL + c) || this.arrayCell(d, r, c)) return
      if (out.push({ r, c, on: t === T_BOOL && !!row[k + 2] }) > MAX_CELLS_AT_ONCE) throw new Error(`Too many checkboxes to turn at once (over ${MAX_CELLS_AT_ONCE.toLocaleString()})`)
    })
    return out
  }

  /** the checkboxes of `ranges` a key or a click turns: those of rows a filter does not hide */
  async checks(sheet: number, ranges: Range[]): Promise<{ r: number; c: number; on: boolean }[]> {
    await this.ready()
    const d = this.sheet(sheet)
    const out = new Map<number, { r: number; c: number; on: boolean }>()
    for (const g of ranges.slice(0, MAX_JOINED)) for (const x of await this.checksIn(d, g, this.filteredRows(d, g.r0, g.r1))) out.set(x.r * MAX_COL + x.c, x)
    return [...out.values()]
  }

  private async columnsNow(parts: Set<string | undefined>): Promise<ColumnsThen[]> {
    const tables = this.wb.tables.filter((t) => t.part && parts.has(t.part))
    return Promise.all(tables.map(async (t) => ({ part: t.part!, names: [...t.columns], ids: columnIds(await this.wb.pkg.text(t.part!)), area: { r0: t.r0, c0: t.c0, r1: t.r1, c1: t.c1 } })))
  }

  /**
   * A formula of a cut's change (in the cell `key`) as it says it now: the columns renamed since are called by their
   * new names.
   */
  private async renamedSince(columns: ColumnsThen[] = []): Promise<(f: string | undefined, key: number) => string | undefined> {
    const renames: ColumnRename[] = []
    const places: [Range, string][] = []
    for (const x of columns) {
      const t = this.wb.tables.find((t) => t.part === x.part)
      if (!t?.part) continue
      places.push([x.area, t.name])
      const now = columnIds(await this.wb.pkg.text(t.part))
      x.names.forEach((from, i) => {
        const to = t.columns[now.indexOf(x.ids[i]!)]
        if (to !== undefined && to !== from) renames.push({ table: t.name, from, to })
      })
    }
    if (!renames.length) return (f) => f
    const rename = columnRenamer(renames)
    return (f, key) => {
      if (f === undefined) return f
      const [r, c] = [Math.floor(key / MAX_COL), key % MAX_COL]
      return rename(f, places.find(([g]) => holdsRange(g, { r0: r, c0: c, r1: r, c1: c }))?.[1])
    }
  }

  /** the block around cells */
  private spanOf(keys: number[]): Range {
    const g = { r0: Infinity, c0: Infinity, r1: -1, c1: -1 }
    for (const key of keys) {
      const r = Math.floor(key / MAX_COL)
      const c = key % MAX_COL
      g.r0 = Math.min(g.r0, r)
      g.c0 = Math.min(g.c0, c)
      g.r1 = Math.max(g.r1, r)
      g.c1 = Math.max(g.c1, c)
    }
    return g
  }

  /** every cell the sheet has in `range`, but for the rows of `skip`; also those of rows not shown yet */
  private async cellsIn(d: SheetData, range: Range, skip: RowRuns, each: (r: number, row: unknown[], k: number) => void) {
    const R = this.used(d, range)
    const scan = (r: number, row: unknown[] | undefined) => {
      if (!row || inRuns(skip, r)) return
      for (let k = colAt(row, R.c0); k < row.length && (row[k] as number) <= R.c1; k += 4) each(r, row, k)
    }
    const { pages } = d
    if (pages) {
      // a sheet read from its file by pages: each page read for the look
      const { size } = pages
      for (let p = Math.floor(R.r0 / size); p * size <= R.r1; p++) {
        const rows = await pages.peek(p)
        for (let k = 0; k < rows.length; k++) if (p * size + k >= R.r0 && p * size + k <= R.r1) scan(p * size + k, rows[k])
      }
    } else for (let r = R.r0; r <= R.r1; r++) scan(r, d.rows[r])
  }

  /**
   * The cells of `range` as they are now, for `paste` (values, formulas, formats), and as text for other programs
   * (the values as shown, tab separated). Up to the last cell the sheet has: a whole column selected is copied
   * whole, the rows not shown yet included. The rows the filter hides are not copied, unless `hidden` says so (cells
   * cut move as the one block they are). `whole`: for a fill, which stays within the sheet: with the formulas the sheet
   * hides, and nothing of a cell whose value was spilled there from outside the range (see `filledFrom`).
   */
  async copy(sheet: number, range: Range, hidden = false, signs?: ShownSigns, whole = false): Promise<XlsxClip> {
    await this.ready()
    const d = this.sheet(sheet)
    if (lastRowOf(range) === Infinity) this.wb.denyPartial(sheet)
    const R = this.used(d, range)
    const links = await this.sheetLinks(sheet)
    const read = links && (await this.linkReader(sheet))
    // (a cell with a link and nothing else is a cell to copy too)
    for (const key of links?.within([range], MAX_CELLS_AT_ONCE) ?? []) [R.r1, R.c1] = [Math.max(R.r1, Math.floor(key / MAX_COL)), Math.max(R.c1, key % MAX_COL)]
    const h = Math.max(1, R.r1 - R.r0 + 1)
    const w = Math.max(1, R.c1 - R.c0 + 1)
    const skip = hidden ? [] : this.filteredRows(d, R.r0, R.r0 + h - 1)
    const count = h - skip.reduce((n, [a, b]) => n + b - a + 1, 0)
    if (count * w > MAX_CELLS_AT_ONCE * 4) throw new Error(`Too many cells to copy at once (${(count * w).toLocaleString()})`)
    await this.wb.ensure(d, R.r0, R.r0 + h - 1)
    const cells: ClipCell[][] = []
    const lines: string[] = []
    const rows: number[] = []
    const secret: NonNullable<XlsxClip['hidden']> = []
    // (an array formula goes whole or not at all: rows left out of the copy may be some of its own)
    const together = skip.length ? undefined : range
    let filled = 0
    for (let r0 = R.r0; r0 < R.r0 + h; r0 += 4096) {
      const r1 = Math.min(R.r0 + h, r0 + 4096)
      const shown = new Map<number, Map<number, string>>()
      for (const row of (await this.wb.block(sheet, r0, r1, false, signs)).rows) shown.set(row.r, new Map(row.cells.map((c) => [c[0], c[1]])))
      for (let r = r0; r < r1; r++) {
        if (inRuns(skip, r)) continue
        rows.push(r)
        const line: ClipCell[] = []
        const text: string[] = []
        for (let c = R.c0; c < R.c0 + w; c++) {
          const key = r * MAX_COL + c
          const entry = getEntry(d, r, c)
          const formula = d.formulas.get(key)
          // a value a dynamic array formula spilled here, copied with its formula: the formula fills the cell again where it is pasted
          const spilled = entry && formula === undefined && d.dynamic.size ? this.wb.calc.spillOwner(sheet, key) : undefined
          const owner = spilled !== undefined && (whole || (spilled % MAX_COL >= R.c0 && spilled % MAX_COL < R.c0 + w && Math.floor(spilled / MAX_COL) >= R.r0 && Math.floor(spilled / MAX_COL) < R.r0 + h && !inRuns(skip, Math.floor(spilled / MAX_COL)))) ? spilled : undefined
          const link = read && read(links.at(key))
          const taken = (f: string | undefined, e = owner === undefined || f !== undefined ? entry : entry![2] ? ([T_EMPTY, '', entry![2]] as Entry) : null): ClipCell => {
            let held = e || f !== undefined ? takeCell(this.wb, d, key, e, f, together) : undefined
            if (link) held = { ...held, link }
            // (a shared string by its text: its number means something in this workbook only)
            const said = e || f !== undefined || held ? ([e ? (e[0] === T_SST ? T_STR : e[0]) : T_EMPTY, e ? (e[0] === T_SST ? (this.wb.sst[e[1] as number] ?? '') : e[1]) : '', e?.[2] ?? 0] as unknown[]) : null
            if (said && (held || f !== undefined)) said.push(f ?? null, ...(f !== undefined && d.dynamic.has(key) ? [true] : held ? [null] : []), ...(held ? [held] : []))
            return said as ClipCell
          }
          // A formula the sheet hides (this cell's, or the one that spilled into it) is copied as its value. Cut, it is said
          // beside that, for the move; not of a locked cell, which stays where it is.
          const from = formula !== undefined ? key : owner
          if (!whole && from !== undefined && this.wb.hides(d, from)) {
            line.push(taken(undefined, entry))
            if (hidden && !this.lockedAt(d, Math.floor(from / MAX_COL), from % MAX_COL)) secret.push([cells.length, c - R.c0, taken(formula)])
          } else line.push(taken(formula))
          if (entry || formula !== undefined) filled++
          text.push(tsvCell(shown.get(r)?.get(c) ?? ''))
        }
        cells.push(line)
        lines.push(text.join('\t'))
      }
    }
    if (filled > MAX_CELLS_AT_ONCE) throw new Error(`Too many cells to copy at once (${filled.toLocaleString()})`)
    // what was selected past the last cell is empty, and part of the block: said, not written out
    const r1 = Math.min(range.r1, MAX_ROWS - 1)
    const all = r1 - R.r0 + 1 - (hidden ? 0 : this.filteredRows(d, R.r0, r1).reduce((n, [a, b]) => n + b - a + 1, 0))
    const across = Math.min(range.c1, MAX_COL - 1) - R.c0 + 1
    const size: [number, number] | undefined = all > cells.length || across > w ? [Math.max(all, cells.length), Math.max(across, w)] : undefined
    return { text: lines.join('\n'), sheet: this.wb.sheets[sheet].path, range: { r0: R.r0, c0: R.c0, r1: R.r0 + h - 1, c1: R.c0 + w - 1 }, cells, ...(secret.length ? { hidden: secret } : {}), ...(skip.length ? { rows } : {}), ...(size ? { size } : {}) }
  }

  /**
   * The tables a cut and paste takes with it, and where each goes: those wholly in the block cut, whose cells under the
   * header the cut has emptied. A part of one stays where it is, as the cells of it do not; so does one that holds
   * something still (in a room, somebody else cut it first, or typed into it): its cells were not carried away.
   */
  private tablesCut(sheet: number, op: Extract<SheetOp, { op: 'paste' }>): { t: TableInfo; from: string; to: Range }[] {
    const src = op.moved ? this.wb.sheets.find((x) => x.path === op.from.sheet) : undefined
    if (!src || !op.cells.length) return []
    const [dr, dc] = [op.range.r0 - op.from.r0, op.range.c0 - op.from.c0]
    if (!dr && !dc && src.path === this.wb.sheets[sheet].path) return []
    const block = cutBlock(op)
    const d = this.wb.sheetsData.get(this.wb.sheets.indexOf(src))
    const holds = (t: TableInfo) => !!d?.rows.some((row, r) => r >= t.r0 + t.headers && r <= t.r1 && !!row && row.some((c, k) => k % 4 === 0 && (c as number) >= t.c0 && (c as number) <= t.c1 && (row[k + 1] !== T_EMPTY || d.formulas.has(r * MAX_COL + (c as number)))))
    return this.wb.tables
      .filter((t) => t.sheet === src.name && t.part && holdsRange(block, t) && !holds(t))
      .map((t) => ({ t, from: src.path, to: { r0: t.r0 + dr, c0: t.c0 + dc, r1: t.r1 + dr, c1: t.c1 + dc } }))
  }

  /** whether a table that goes with a cut cannot be where it goes: on another table, the sheet's filter or merged cells */
  private noRoom(sheet: number, d: SheetData, moving: { t: TableInfo; to: Range }[], to: Range): boolean {
    // (in a room, merged cells made meanwhile give way to the table: see `clearAndPaste`)
    const merges = this.unchecked ? [] : d.merges
    const on = this.wb.sheets[sheet].name
    const stays = this.wb.tables.filter((t) => t.sheet === on && !moving.some((m) => m.t.part === t.part))
    return [...stays, ...merges, ...(d.filter ? [d.filter] : [])].some((g) => g.r0 <= to.r1 && g.r1 >= to.r0 && g.c0 <= to.c1 && g.c1 >= to.c0)
  }

  /**
   * Relates the table of `part` to the sheet at `to`, where a cut took it: its relationship and `<tablePart>` go from
   * the sheet that has them. Adds what that changed to `into`.
   */
  private async hostTable(part: string, to: string, into: { parts: PartEdit[]; edits: SectionEdit[] }): Promise<void> {
    const pkg = this.wb.pkg
    const dest = this.wb.sheets.find((x) => x.path === to)
    if (!dest) return
    for (const s of this.wb.sheets) {
      const rel = [...((await pkg.rels(s.path).catch(() => undefined))?.values() ?? [])].find((r) => !r.external && r.type.endsWith('/table') && r.target === part)
      if (!rel || s.path === to) continue
      const text = (path: string) => (pkg.has(path) ? pkg.text(path) : Promise.resolve(''))
      const [out, in_] = [relsPathFor(s.path), relsPathFor(to)]
      const [wasOut, wasIn] = [await text(out), await text(in_)]
      into.edits.push(...dropTableParts(this.tailEntry(s, await this.tailOf(s.path)), new Set([rel.id])))
      await pkg.removeRels(s.path, [rel.id])
      const id = await pkg.addRel(to, rel.type, part)
      into.parts.push({ path: out, prev: wasOut, next: await text(out) }, { path: in_, prev: wasIn, next: await text(in_) })
      const tail = await this.tailOf(to)
      const prefix = prefixOf(/<\/((?:[\w.-]+:)?worksheet)\s*>\s*$/.exec(tail)?.[1] ?? '')
      const r = [...(await this.rootOf(to))].find(([p, uri]) => p && RELATIONSHIPS.includes(uri))?.[0]
      const xml = `<${prefix}tablePart${r ? '' : ` xmlns:r="${RELATIONSHIPS[0]}"`} ${r ?? 'r'}:id="${escAttr(id)}"/>`
      into.edits.push({ path: to, name: 'tableParts', prefix, changes: [[-1, '', [xml]]] })
      return
    }
  }

  /** `hostTable` for the tables of `moves`, recorded on `ch` (`which`: to where they went, or back) */
  private async hostTables(ch: Change, moves: TableMove[], which: 'prev' | 'next') {
    const into: { parts: PartEdit[]; edits: SectionEdit[] } = { parts: [], edits: [] }
    for (const m of moves) if (m.from !== m.to) await this.hostTable(m.part, which === 'prev' ? m.from : m.to, into)
    if (!into.parts.length) return
    ch.hosted = { ref: { kind: 'sections', edits: into.edits }, parts: into.parts }
    this.follow(ch.hosted.ref)
    this.bookChanged = true
    await this.wb.loadNames()
  }

  /** puts the tables of `moves` over the cells they go back to (`prev`) or to again, recorded on `ch` */
  private async placeTables(ch: Change, moves: TableMove[], which: 'prev' | 'next') {
    const made: PartEdit[] = []
    for (const m of moves) {
      const at = which === 'prev' ? m.was : m.is
      const t = this.wb.tables.find((t) => t.part === m.part)
      const [from, to] = (which === 'prev' ? [m.to, m.from] : [m.from, m.to]).map((path) => this.wb.sheets.find((s) => s.path === path)?.name)
      if (!at || !t?.part || from === undefined || to === undefined) continue
      const xml = await this.wb.pkg.text(t.part)
      const next = placedTable(xml, at, from, to)
      if (next === xml) continue
      this.wb.pkg.setPart(t.part, next)
      made.push({ path: t.part, prev: xml, next })
    }
    if (!made.length) return
    ch.hosted ??= { ref: { kind: 'sections', edits: [] }, parts: [] }
    ch.hosted.parts.push(...made)
    this.bookChanged = true
    await this.wb.loadNames()
  }

  /** says of the other sheets of `moves` which tables they have now, and that their cells look otherwise */
  private tablesElsewhere(res: XlsxEditResult, moves: TableMove[]) {
    const others = new Set(moves.flatMap((m) => [m.from, m.to]).map((path) => this.wb.sheets.findIndex((x) => x.path === path)))
    others.delete(res.sheet)
    others.delete(-1)
    if (!others.size) return
    res.tablesAlso = [...others].map((sheet) => ({ sheet, tableFilters: this.wb.tableFilters(sheet), tableEnds: this.wb.tableEnds(sheet) }))
    res.recalc = [...new Set([...(res.recalc ?? []), ...others])]
  }

  /**
   * Writes the names of the columns of the tables of `moves` into their header cells, where they are now: what a header
   * cell of a table that was put somewhere says is derived from the table, not from what was there.
   */
  private async nameHeaders(ch: Change, moves: TableMove[]) {
    for (const t of this.wb.tables.filter((t) => t.headers && moves.some((m) => m.part === t.part))) {
      const sheet = this.wb.sheets.findIndex((x) => x.name === t.sheet)
      await this.wb.loadSheet(sheet, () => {})
      const d = this.wb.sheetsData.get(sheet)!
      // (a formula that an Undo of something else put there goes too)
      const cells = t.columns.flatMap((name, i): CellChange[] => {
        const key = t.r0 * MAX_COL + t.c0 + i
        const prev = getEntry(d, t.r0, t.c0 + i)
        const prevF = d.formulas.get(key)
        const said = prev?.[0] === T_STR ? prev[1] : prev?.[0] === T_SST ? this.wb.sst[prev[1] as number] : undefined
        return said === name && prevF === undefined ? [] : [{ key, prev, prevF, next: [T_STR, name, prev?.[2] ?? 0], nextF: undefined }]
      })
      if (!cells.length) continue
      // (recorded, so that a rebase that takes this back exactly takes these back too)
      ;(ch.headers ??= []).push({ sheet, cells })
      this.apply(d, cells, 'next')
    }
  }

  /** what a paste is refused for besides what it would cut through */
  private async denyPaste(d: SheetData, op: Extract<SheetOp, { op: 'paste' }>) {
    const { r0, c0 } = op.range
    const h = op.cells.length
    const w = op.cells.reduce((m, row) => Math.max(m, row.length), 0)
    const last = h ? rowsFrom(r0, h, op.skip ?? [])[h - 1] : r0 - 1
    if (last >= d.rowLimit || c0 + w > MAX_COL) throw new Error(NO_FIT)
    // (cut, the block is one: it cannot go around the rows the filter hides; the empty cells at its end are of it)
    if ((op.moved || op.kept) && h && w) {
      const block = blockSize(op.cells, op.size, r0, c0, d.rowLimit)
      const end = block.h > h ? lineRow(r0, block.h - 1, op.skip, d.rowLimit) : last
      await this.denyHidden(d, { r0, c0, r1: end, c1: c0 + block.w - 1 }, HIDDEN_PASTE)
    }
    await this.denyBelow(d, op)
    const sheet = this.indexOf(d)
    const moving = this.tablesCut(sheet, op)
    if (!this.unchecked && moving.some((m) => this.noRoom(sheet, d, moving, m.to))) throw new Error(TABLE_OVERLAP)
  }

  /**
   * Pastes cells that are still where they were cut (`clears`): they are cleared there first, and the two are one step
   * of undo. A paste that is refused leaves everything as it was. `cut` is called between the two.
   */
  pasteCut(sheet: number, op: Extract<SheetOp, { op: 'paste' }>, cut?: () => Promise<void>): Promise<XlsxEditResult> {
    return this.keepSteps(() => this.clearAndPaste(sheet, op, cut))
  }

  private async clearAndPaste(sheet: number, op: Extract<SheetOp, { op: 'paste' }>, cut?: () => Promise<void>): Promise<XlsxEditResult> {
    await this.ready()
    const { from } = op
    const at = this.wb.sheets.findIndex((x) => x.path === from.sheet)
    if (at < 0 || !op.cells.length) return cut?.().then(() => this.sheetOp(sheet, op)) ?? this.sheetOp(sheet, op)
    const redo = this.redoStack
    const clear: SheetOp = { op: 'clear', range: cutFrom(op), hidden: true, cut: cutBlock(op) }
    const cleared = await this.sheetOp(at, clear)
    try {
      const cells = cleared.renamed ? clearedClip(op.cells, from, this.wb.sheets[at].name, cleared.renamed) : op.cells
      await cut?.()
      const res = await this.sheetOp(sheet, { ...op, cells })
      // (cells with nothing in them were cleared by no step)
      if (cleared.step !== undefined) this.undoStack[this.undoStack.length - 1].with = cleared.step as number
      // (a table went to another sheet: the header cells it left are emptied, now that no table is over them)
      if (!res.tablesAlso || at === sheet) return withCleared(res, cleared)
      const pasted = this.undoStack.at(-1)!.step
      const left = await this.sheetOp(at, clear)
      if (left.step !== undefined) this.undoStack[this.undoStack.length - 1].with = pasted
      return withCleared(withCleared(res, cleared), left)
    } catch (e) {
      if (cleared.step !== undefined) this.undo()
      this.redoStack = redo
      throw e
    }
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
    const w = op.cells.reduce((m, row) => Math.max(m, row.length), 0)
    // (the rows of the block go to the rows from `r0` on, past those left out)
    const to = rowsFrom(r0, h, op.skip ?? [])
    const last = h ? to[h - 1] : r0 - 1
    if (last >= d.rowLimit || c0 + w > MAX_COL) throw new Error(NO_FIT)
    if (h * w > MAX_CELLS_AT_ONCE * 4) throw new Error(`Too many cells to paste at once (${(h * w).toLocaleString()})`)
    // the whole block: its cells, and the empty ones past them (`size`), which empty what they are pasted on
    const block = blockSize(op.cells, op.size, r0, c0, d.rowLimit)
    const end = block.h > h ? lineRow(r0, block.h - 1, op.skip, d.rowLimit) : last
    const right = c0 + block.w - 1
    await this.writable(d, r0, last)
    await this.denyPaste(d, op)
    const dr = op.kept ? 0 : r0 - op.from.r0
    const dc = op.kept ? 0 : c0 - op.from.c0
    const here = this.wb.sheets[sheet].name
    const src = this.wb.sheets.find((x) => x.path === op.from.sheet)
    // The names that are the other sheet's own are not found from this one: written with their sheet. A formula cut goes
    // on using them; one copied uses the name of this sheet, or of the workbook, where there is one.
    const home = op.from.names === undefined ? src : this.wb.sheets.find((x) => x.path === op.from.names)
    const ownOf = (x: typeof src) => (x && x.path !== this.wb.sheets[sheet].path ? this.wb.localNames(this.wb.sheets.indexOf(x), op.moved ? undefined : sheet) : undefined)
    const own = ownOf(home)
    const named = (f: string) => (own ? nameSheets(f, home!.name, own) : f)
    const move: MoveOp | undefined = op.moved && src ? { from: src.name, to: here, ...this.movedBlock(this.wb.sheets.indexOf(src), op, block), dr, dc, over: true } : undefined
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
    // how far row `i` of the block went: from the row it was copied from (rows the filter hid there were not copied)
    const rowsMoved = (i: number) => {
      const from = op.from.rows?.[i]
      return op.kept ? 0 : to[i] - (Number.isInteger(from) && from! >= 0 && from! < MAX_TEXT_ROWS ? from! : op.from.r0 + i)
    }
    const changes: CellChange[] = []
    const room = this.arrayRoom(sheet, d, { r0, c0, r1: end, c1: right }, op.skip ?? [])
    // the tables that go with the cut: their headers are where they go
    const cut = this.tablesCut(sheet, op)
    const moving = cut.filter((m) => !this.noRoom(sheet, d, cut, m.to))
    // (no cells of a table are merged: what was merged where one lands, which only another's change in a room can have
    // done since the paste was asked for, is merged no more)
    const meetsTable = (g: Range) => moving.some((m) => g.r0 <= m.to.r1 && g.r1 >= m.to.r0 && g.c0 <= m.to.c1 && g.c1 >= m.to.c0)
    const landed = this.unchecked ? d.merges.filter(meetsTable) : []
    const unmerged = landed.length ? layoutState(d) : undefined
    for (const g of landed) setMerge(d, g, false)
    const isHeader = this.headerCells(sheet, moving)
    // (a formula the sheet it is cut from hides would be read on one that is not protected: its value goes there)
    const told = !!move && !!this.wb.sheetsData.get(this.wb.sheets.indexOf(src!))?.protection && !d.protection
    // the links the cells bring, by the cell each goes to
    const linked = new Map<number, LinkHeld>()
    // (cells cut: a place in the workbook their link names among them went with them)
    const rewrite = move && rewriteFor({ kind: 'move', move })
    const carriedLink = (link: LinkHeld): LinkHeld => (rewrite && link.at !== undefined ? { ...link, at: rewrite.location(link.at, move!.from, link.to !== undefined) ?? link.at } : link)
    for (let i = 0; i < h; i++) {
      for (let j = 0; j < w; j++) {
        const cell = op.cells[i][j] ?? null
        const r = to[i]
        const c = c0 + j
        const key = r * MAX_COL + c
        const prev = getEntry(d, r, c)
        const prevF = d.formulas.get(key)
        const held = cell ? readHeld(cell[5]) : undefined
        if (held?.link) linked.set(key, carriedLink(held.link))
        if (!cell && !prev && prevF === undefined) continue
        // (a header takes the value of a formula pasted into it, not the formula)
        const f = cell && !isHeader(r, c) && typeof cell[3] === 'string' && !(told && this.wb.styles.xfs[cell[2]]?.hidden) ? cell[3] : undefined
        const nextF = f === undefined ? undefined : move ? moveRefsInFormula(named(f), move, here, move.from) : named(translateFormula(f, rowsMoved(i), dc))
        const st = cell ? styleOf(cell[2]) : 0
        const next: Entry | null = !cell ? null : nextF !== undefined ? [T_STR, '=' + nextF, st] : clipEntry(cell, st)
        // (a formula copied is a dynamic array formula when the one it was copied from is)
        const ch: CellChange = nextF !== undefined ? { key, prev, prevF, next, nextF, nextD: cell?.[4] === true } : { key, prev, prevF, next, nextF }
        putCell(this.wb, d, ch, held, room)
        changes.push(ch)
      }
    }
    // what the empty cells of the block are pasted on goes: only the cells there are, however far it reaches
    const emptied: CellChange[] = []
    const data = new Set(to)
    await this.cellsIn(d, { r0, c0, r1: end, c1: right }, op.skip ?? [], (r, row, k) => {
      const c = row[k] as number
      if (c < c0 + w && data.has(r)) return
      const key = r * MAX_COL + c
      if (changes.length + emptied.push({ key, prev: getEntry(d, r, c), prevF: d.formulas.get(key), next: null }) > MAX_CELLS_AT_ONCE * 4) throw new Error('Too many cells to paste at once')
    })
    if (emptied.length) await this.writable(d, Math.floor(emptied[0].key / MAX_COL), Math.floor(emptied[emptied.length - 1].key / MAX_COL))
    for (const ch of emptied) {
      putCell(this.wb, d, ch, undefined)
      changes.push(ch)
    }
    // (an array formula fills all of its cells, also those that were empty on both sides: Undo empties them again)
    const arrays = changes.flatMap(({ nextA: g }) => (g && (g.r1 > g.r0 || g.c1 > g.c0) ? [g] : []))
    if (arrays.length) {
      const written = new Set(changes.map((ch) => ch.key))
      for (const g of arrays) {
        await this.writable(d, g.r0, g.r1)
        for (let r = g.r0; r <= g.r1; r++) {
          for (let c = g.c0; c <= g.c1; c++) {
            const key = r * MAX_COL + c
            if (written.has(key)) continue
            written.add(key)
            if (changes.push({ key, prev: null, next: null }) > MAX_CELLS_AT_ONCE * 4) throw new Error('Too many cells to paste at once')
          }
        }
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
    // names, formats, validations, links, comments, charts: what else says where the cells cut are
    const followed: Change = { sheet, cells: [], range: { r0, c0, r1: last, c1: c0 + w - 1 } }
    const over = rowsLeft({ r0, c0, r1: end, c1: right }, op.skip ?? [])
    // (the move drops the links of what it pastes over: what they said, for an Undo that goes by content)
    const covered = move ? await this.linksIn(sheet, over) : undefined
    if (move && h && w && (move.dr || move.dc || move.from !== move.to)) await this.followMove({ ...move, own: ownOf(src) }, src!.path, this.wb.sheets[sheet].path, followed, moving)
    // A table that goes says at its new place what its columns are called now, and leaves no header behind. (On another
    // sheet, what it leaves is emptied by the operation after this one: see `pasteCut`.)
    for (const { t, from, to: g } of moving) {
      if (!t.headers) continue
      t.columns.forEach((name, i) => {
        const key = g.r0 * MAX_COL + g.c0 + i
        const next: Entry = [T_STR, name, getEntry(d, g.r0, g.c0 + i)?.[2] ?? 0]
        const ch = changes.find((x) => x.key === key)
        if (ch) Object.assign(ch, { next, nextF: undefined, nextD: false })
        const [r, c] = [t.r0, t.c0 + i]
        const prev = getEntry(d, r, c)
        if (from !== this.wb.sheets[sheet].path || !prev || (r >= r0 && r <= end && c >= c0 && c <= right)) return
        changes.push({ key: r * MAX_COL + c, prev, prevF: undefined, next: prev[2] ? [T_EMPTY, '', prev[2]] : null })
      })
    }
    // (the links of the block's cells are those the copy brings: asked after a move took the links of its cells along)
    const links = await this.pastedLinks(sheet, over, linked, covered)
    // a merged cell whose first cell is pasted on: the cells along its far edges have its box, where the block has none
    const boxes: { key: number; was: number; now: number }[] = []
    const pasted = d.merges.filter((m) => m.r0 >= r0 && m.r0 <= last && m.c0 >= c0 && m.c0 < c0 + w)
    if (pasted.length) {
      const had = new Map(changes.map((ch) => [ch.key, ch]))
      const styler = ed ?? (await this.styles())
      for (const m of pasted) {
        const first = had.get(m.r0 * MAX_COL + m.c0)
        if (!first || (first.prev?.[2] ?? 0) === (first.next?.[2] ?? 0)) continue
        await this.writable(d, m.r0, m.r1)
        boxes.push(...this.boxed(d, styler, m, first.prev?.[2] ?? this.defaultAt(d, m.r0, m.c0), first.next?.[2] ?? this.defaultAt(d, m.r0, m.c0), (key) => had.has(key)))
      }
    }
    this.apply(d, changes, 'next')
    // (the formats the paste brought are read before the step: it looks at what they ask of a row's height)
    const brought = boxes.length ? this.restyled(ed ?? (await this.styles()), styles) : ed && [...adopted.values()].some((k) => k >= styles) ? this.restyled(ed, styles) : undefined
    const restyle = boxes.length ? { keys: Float64Array.from(boxes, (x) => x.key), before: Int32Array.from(boxes, (x) => x.was), after: Int32Array.from(boxes, (x) => x.now) } : undefined
    if (restyle) this.restyle(d, restyle, 'next')
    // (the step's range: the cells written, not the empty rest of a block that reaches the end of the sheet)
    const written = emptied.length ? this.spanOf(emptied.map((ch) => ch.key)) : undefined
    const res = this.record(sheet, changes, { r0, c0, r1: Math.max(last, written?.r1 ?? last), c1: Math.max(c0 + w - 1, written?.c1 ?? 0) }, undefined, restyle)
    if (brought) res.styles = brought
    const ch = this.undoStack[this.undoStack.length - 1]
    const { rules, parts, book, ref, cm, tables, hosted } = followed
    if (unmerged) ch.lay = { ...ch.lay, ...layoutDelta(unmerged, layoutState(d)) }
    Object.assign(ch, { ...(rules && { rules }), ...(parts && { parts }), ...(book && { book }), ...(ref && { ref }), ...(cm && { cm }), ...(tables && { tables }), ...(hosted && { hosted }) })
    await this.relink(sheet, ch, links)
    if (move && h && w && (move.dr || move.dc || move.from !== move.to)) {
      res.relocated = ch.moved = { kind: 'move', from: src!.path, to: this.wb.sheets[sheet].path, range: { r0: move.r0, c0: move.c0, r1: move.r1, c1: move.c1 }, dr: move.dr, dc: move.dc, over: true }
    }
    if (others.length) ch.others = others
    if (others.length || book) res.recalc = this.recalcAll()
    else if (unmerged && this.wb.calc.remerged) res.recalc = this.recalcMerged()
    // (the tables are drawn where they are now)
    if (tables) {
      res.layout = this.layout(sheet)
      this.tablesElsewhere(res, tables)
    }
    return res
  }

  /**
   * The block a cut moves, for what names its cells. What was selected may end in empty cells, which the clipboard does
   * not carry: they are of the block while they are empty still (a collaborator may have put something there since).
   */
  private movedBlock(sheet: number, op: Extract<SheetOp, { op: 'paste' }>, block: { h: number; w: number }): Range {
    const cells = cutFrom(op)
    const all = { ...cells, r1: Math.max(cells.r1, cells.r0 + block.h - 1), c1: Math.max(cells.c1, cells.c0 + block.w - 1) }
    const filled = this.wb.sheetsData.get(sheet)?.rows.some(
      (row, r) => r >= all.r0 && r <= all.r1 && !!row && row.some((c, k) => k % 4 === 0 && (c as number) >= all.c0 && (c as number) <= all.c1 && (r > cells.r1 || (c as number) > cells.c1)),
    )
    return filled ? cells : all
  }

  /** what the links of the cells of `areas` say, by cell */
  private async linksIn(sheet: number, areas: Range[]): Promise<Map<number, LinkHeld>> {
    const out = new Map<number, LinkHeld>()
    const links = await this.sheetLinks(sheet)
    if (!links) return out
    const read = await this.linkReader(sheet)
    for (const key of links.within(areas, MAX_CELLS_AT_ONCE)) {
      const link = read(links.at(key))
      if (link) out.set(key, link)
    }
    return out
  }

  /** the changes of links that writing over `areas` with cells that bring `linked` makes: a cell written keeps no link of its own */
  private async pastedLinks(sheet: number, areas: Range[], linked: Map<number, LinkHeld>, covered?: Map<number, LinkHeld>): Promise<LinkChange[]> {
    const links = await this.sheetLinks(sheet, linked.size > 0 || !!covered?.size)
    if (!links) return []
    const read = await this.linkReader(sheet)
    const keys = new Set([...links.within(areas, MAX_CELLS_AT_ONCE), ...linked.keys(), ...(covered?.keys() ?? [])])
    return [...keys].flatMap((key) => {
      const now = read(links.at(key))
      // (`covered`: what a cell had before a move pasted over it)
      const prev = covered?.get(key) ?? now
      const next = linked.get(key) ?? null
      return sameLink(prev, next) && sameLink(now, next) ? [] : [{ key, prev, next }]
    })
  }

  /** replaces `query` in matching cells (one undo step); `at` limits it to one cell */
  async replace(sheet: number, query: string, by: string, opts: FindOptions & { skip?: RowRuns } = {}, at?: { r: number; c: number }): Promise<XlsxEditResult | null> {
    return this.withHeaders(() => this.replaced(sheet, query, by, opts, at))
  }

  private async replaced(sheet: number, query: string, by: string, opts: FindOptions & { skip?: RowRuns }, at?: { r: number; c: number }): Promise<XlsxEditResult | null> {
    await this.ready()
    const d = this.sheet(sheet)
    // (what the filter hides is not seen, and not replaced in)
    const skip = isRuns(opts.skip, d.rowLimit) ? opts.skip : this.filteredRows(d, 0, Infinity)
    const inputs: CellInput[] = []
    const asText = new Set<number>()
    /** cells that say what they are to say already */
    const same = new Set<number>()
    /** where in the text of a cell it was replaced, for the parts of a rich text (see `replacedRuns`) */
    const changedAt = new Map<number, Replaced>()
    const found = at ? [] : (await this.wb.find(sheet, query, opts, { limit: 1e9 })).matches
    const signs = signsOf(opts.shown)
    // (matched as `find` matches: the same spaces count as one)
    const q = searcher(spaced(query, signs), opts.matchCase)
    for (const { r, c } of at ? [at] : found) {
      if (inRuns(skip, r)) continue
      const f = d.formulas.get(r * MAX_COL + c)
      // (a formula the sheet hides is not searched, nor changed)
      if (f && this.wb.hides(d, r * MAX_COL + c)) continue
      if (f && !opts.formulas) continue
      const texts: Iterable<CellText> = f ? [{ text: '=' + stripFunctionPrefixes(f), read: (input) => ({ input }) }] : await this.wb.cellTexts(sheet, r, c, signs)
      for (const { text, read } of texts) {
        const t = spaced(text, signs)
        let next = text
        let all = false
        let places: [number, number][]
        if (opts.whole) {
          if (!q.has(comparable(t, opts.matchCase), true)) continue
          next = by
          places = [[0, t.length]]
          all = true
        } else {
          // from the last match on, so that the positions of the others stay
          places = q.all(t)
          if (!places.length) continue
          for (const [from, to] of places.reverse()) next = next.slice(0, from) + by + next.slice(to)
          all = places.length === 1 && places[0][0] === 0 && places[0][1] === t.length
        }
        if (next === text) {
          same.add(r * MAX_COL + c)
          break
        }
        // (typed for the whole of a date, another one may be written as that reader writes one)
        const now = read(next) ?? (all ? [...(await this.wb.cellTexts(sheet, r, c, signs))].map((x) => x.read(next)).find((x) => x) : null)
        if (now && 'value' in now) inputs.push({ r, c, input: next, value: now.value })
        // (a date replaced as a whole gives what is typed for it, unless that is digits its format does not read: they
        // would be another date, or a text no sum counts, but for a text file, where they get the format they need; one
        // of which a part is no date any more stays)
        else if (now || (all && (!digitsOnly(next) || this.inputContext(getEntry(d, r, c)?.[2] ?? 0, {}, d).column))) inputs.push({ r, c, input: now?.input ?? next })
        if (now && 'text' in now && now.text) asText.add(r * MAX_COL + c)
        if (!f) changedAt.set(r * MAX_COL + c, { text, places, by, next })
        break
      }
    }
    // The results of an array formula and the cells of a pivot table are not typed in: they are passed over, as the
    // cells of formulas are, and so is what would make the formula of an array into anything but a formula. A formula
    // of an array replaced in is its formula still, over the same cells.
    const results = resultsAmong(d, this.wb.sheets[sheet].name, inputs, this.wb.pivots)
    const arrays = new Set([...arraysOf(d)].map(([key]) => key))
    const typable = inputs.filter(({ r, c, input }) => !results.has(r * MAX_COL + c) && (!arrays.has(r * MAX_COL + c) || (input.length > 1 && input.startsWith('='))))
    // *Replace all* leaves a cell it would make longer than a cell holds, names it, and replaces in the others. (One match
    // replaced alone is refused as an entry is. The other copies of a room leave the same cells: they are given what is
    // sought and what it becomes, not the cells.)
    const long = new Set(at ? [] : await this.tooLong(sheet, typable, true))
    const typed = typable.filter((x) => !long.has(x))
    const longAt = [...long].map(({ r, c }) => colName(c) + (r + 1))
    if (longAt.length && !typed.length && !this.unchecked) throw new Error(`${longAt[0]}: ${CELL_TOO_LONG}`)
    // (none of them cuts a structure: the passed over were the ones that would)
    this.asked.add(typed)
    // (read as before there were more forms to type: a text in which something is replaced does not turn into a time)
    if (!typed.length) return null
    /** the numbers the cells hold: one may change with nothing of it shown (1.234 as 1.2) */
    const numbers = () => typed.map(({ r, c }) => [getEntry(d, r, c)].map((e) => (e?.[0] === T_NUM ? e[1] : undefined))[0])
    const were = numbers()
    const res = skipping(await this.enter(sheet, typed, { year: 0 }, asText, undefined, await this.replacedRuns(d, typed, changedAt)), skip)
    if (at) return res
    // What was found and has the same text as before is left as it is: not a formula that shows the new text with a cell
    // it reads, also where the old one is part of that; and a number typed over by one that reads the same (1 by 01).
    const now = new Map((await this.wb.find(sheet, query, opts, { limit: 1e9 })).matches.map(({ r, c, text }) => [r * MAX_COL + c, text]))
    const other = new Set(numbers().flatMap((n, i) => (n !== were[i] ? [typed[i].r * MAX_COL + typed[i].c] : [])))
    const stayed = new Set(found.filter(({ r, c, text }) => !other.has(r * MAX_COL + c) && now.get(r * MAX_COL + c) === text).map(({ r, c }) => r * MAX_COL + c))
    const changed = typed.filter(({ r, c }) => !stayed.has(r * MAX_COL + c)).length
    for (const key of same) stayed.delete(key)
    // (those left for their length are named, not counted with the rest)
    for (const { r, c } of long) stayed.delete(r * MAX_COL + c)
    return { ...res, replaced: { cells: changed, left: stayed.size, ...(longAt.length ? { long: longAt } : {}) } }
  }

  /** of the cells `typed` whose text has parts with fonts of their own: those parts once it is replaced in them */
  private async replacedRuns(d: SheetData, typed: CellInput[], changedAt: Map<number, Replaced>): Promise<Map<number, { text: string; is: string }>> {
    const inline: [number, string, Replaced][] = []
    const shared: [number, number, Replaced][] = []
    for (const { r, c } of typed) {
      const key = r * MAX_COL + c
      const was = changedAt.get(key)
      const e = was && getEntry(d, r, c)
      if (!was || !e) continue
      if (e[0] === T_SST && this.wb.rich.has(e[1] as number) && this.wb.sst[e[1] as number] === was.text) shared.push([key, e[1] as number, was])
      else if (e[0] === T_STR && e[1] === was.text) {
        const is = xtraOf(d.xtra, key, T_STR, e[1])?.is
        if (is) inline.push([key, is, was])
      }
    }
    const read = await this.wb.sharedRuns(new Set(shared.map(([, i]) => i)))
    for (const [key, i, was] of shared) inline.push([key, read.get(i) ?? '', was])
    const out = new Map<number, { text: string; is: string }>()
    for (const [key, xml, { text, places, by, next }] of inline) {
      const is = replaceInRuns(xml, text, places, by)
      if (is !== undefined) out.set(key, { text: next, is })
    }
    return out
  }

  /**
   * Whether an array formula over several cells, copied whole, can be one over `g`: a block written whole into `range`,
   * past the rows of `skip`, with no merged cell and no table in it, where Excel has no such formula.
   */
  private arrayRoom(sheet: number, d: SheetData, range: Range, skip: RowRuns): (g: Range) => boolean {
    const blocks = rowsLeft(range, skip)
    const tables = this.wb.tables.filter((t) => t.sheet === this.wb.sheets[sheet].name)
    const meets = (a: Range, b: Range) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0
    // (the cells of those made so far. No cell is in two of a sheet, but a peer may say so of what it copied: the first
    // one is made, and many large ones over each other end the paste, not go over their cells again and again)
    const filled = new Set<number>()
    let count = 0
    return (g) => {
      if (!blocks.some((b) => holdsRange(b, g)) || d.merges.some((m) => meets(m, g)) || tables.some((t) => meets(t, g))) return false
      if ((count += (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1)) > MAX_CELLS_AT_ONCE * 4) throw new Error('Too many cells to paste at once')
      const keys: number[] = []
      for (let r = g.r0; r <= g.r1; r++) {
        for (let c = g.c0; c <= g.c1; c++) {
          const key = r * MAX_COL + c
          if (filled.has(key)) return false
          keys.push(key)
        }
      }
      for (const key of keys) filled.add(key)
      return true
    }
  }

  /**
   * What a fill takes of a cell: one that shows a result of the formula of another cell (which spilled there) is an empty
   * one, with its format, as in Excel. (In a room too the outcome may not hang on whether the copy has spilled again yet.)
   */
  private filledFrom(sheet: number, d: SheetData, r: number, c: number): Entry | null {
    const e = getEntry(d, r, c)
    if (!e || !d.dynamic.size || e[0] === T_EMPTY || !this.wb.calc.spilledAt(sheet, r * MAX_COL + c)) return e
    return e[2] ? [T_EMPTY, '', e[2]] : null
  }

  private async fill(sheet: number, d: SheetData, range: Range, skip: RowRuns, dir: 'down' | 'right', mode?: 'series' | 'auto', src?: Range, names?: string[][]): Promise<XlsxEditResult> {
    if ((mode === 'series' || mode === 'auto') && src) return this.seriesFill(sheet, d, range, skip, dir, { src, names }, mode === 'auto')
    expandShared(d)
    const changes: CellChange[] = []
    const left = rowsLeft(range, skip)
    const links = await this.sheetLinks(sheet)
    const read = links && (await this.linkReader(sheet))
    const linked = new Map<number, LinkHeld>()
    const room = this.arrayRoom(sheet, d, range, skip)
    const taken = new Map<number, Entry | null>()
    for (const block of left) for (let r = block.r0; r <= block.r1; r++) {
      for (let c = range.c0; c <= range.c1; c++) {
        // (filled down from the first row that is filled)
        const sr = dir === 'down' ? left[0].r0 : r
        const sc = dir === 'right' ? range.c0 : c
        if (sr === r && sc === c) continue
        // a cell under a merged one is not shown: nothing is filled into it
        if (d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1 && (m.r0 !== r || m.c0 !== c))) continue
        const key = r * MAX_COL + c
        const from = sr * MAX_COL + sc
        if (!taken.has(from)) taken.set(from, this.filledFrom(sheet, d, sr, sc))
        const src = taken.get(from)!
        const sf = d.formulas.get(sr * MAX_COL + sc)
        const nf = sf ? translateFormula(sf, r - sr, c - sc) : undefined
        const ch: CellChange = { key, prev: getEntry(d, r, c), prevF: d.formulas.get(key), next: src ? (nf ? [T_STR, '=' + nf, src[2]] : [src[0], src[1], src[2]]) : null, nextF: nf }
        if (nf) ch.nextD = d.dynamic.has(sr * MAX_COL + sc)
        putCell(this.wb, d, ch, takeCell(this.wb, d, sr * MAX_COL + sc, src, sf, dir === 'down' ? { ...range, r0: sr, r1: sr } : { ...range, c0: sc, c1: sc }), room)
        const link = read && read(links.at(sr * MAX_COL + sc))
        if (link) linked.set(key, link)
        changes.push(ch)
      }
    }
    const relinked = await this.filledLinks(sheet, links, changes, linked)
    this.apply(d, changes, 'next')
    // (filled from a row or column that is not part of the selection: Undo goes back to the cells filled)
    const first = src && changes[0]?.key
    const filled = first === undefined ? range : dir === 'down' ? { ...range, r0: Math.floor(first / MAX_COL) } : { ...range, c0: first % MAX_COL }
    const res = this.record(sheet, changes, filled)
    await this.relink(sheet, this.undoStack[this.undoStack.length - 1], relinked)
    return res
  }

  /** the changes of links of a fill: each cell of `changes` takes the link of the cell it repeats (`linked`), or none */
  private async filledLinks(sheet: number, links: SheetLinks | undefined, changes: CellChange[], linked: Map<number, LinkHeld>): Promise<LinkChange[]> {
    if (!links) return []
    const read = await this.linkReader(sheet)
    return changes.flatMap(({ key }) => {
      const prev = read(links.at(key))
      const next = linked.get(key) ?? null
      return sameLink(prev, next) ? [] : [{ key, prev, next }]
    })
  }

  /**
   * Excel's "Fill Series": extrapolate the values of `src` into the rest of `range` (which holds src) instead of
   * repeating them. Numbers (and dates, serial or `t="d"`) continue the least-squares line through the source values
   * (their difference when there are two, a step of 1 for one), dates whole months apart by those months; names of
   * days and months (English ones and those of `names`), quarters and ordinals go on, and text that ends in a whole
   * number (or begins with one: `2 pcs`) counts up; anything else repeats the source block, dates at uneven steps too.
   * Formulas keep relative references. The formats of the source cells are repeated in turn, whether the values go on or not.
   * `auto` is the drag of the fill handle: every column (row) is decided on its own, as Excel does. Two or more
   * numbers continue, one number is copied, and counts up where the source holds a text, a date or TRUE beside it,
   * one date or one text with a number counts up; the rest is repeated.
   * The result says `filled`: `series` when at least one column continued.
   * The rows of `skip` are not there for it: the series runs over the others, as if they were next to each other.
   */
  private async seriesFill(sheet: number, d: SheetData, range: Range, skip: RowRuns, dir: 'down' | 'right', given: { src: Range; names?: string[][] }, auto = false): Promise<XlsxEditResult> {
    // (the source comes from a peer or a host: it is checked before anything is read or changed)
    const src = seriesSource(range, dir, given.src)
    expandShared(d)
    const changes: CellChange[] = []
    const links = await this.sheetLinks(sheet)
    const read = links && (await this.linkReader(sheet))
    const linked = new Map<number, LinkHeld>()
    const xfs = this.wb.styles.xfs
    const date1904 = this.wb.date1904
    /** `fn` with the workbook's date system set */
    const dated = <T>(fn: () => T): T => {
      const prev = getDate1904()
      setDate1904(date1904)
      try {
        return fn()
      } finally {
        setDate1904(prev)
      }
    }
    const iso = (serial: number): string =>
      dated(() => {
        const p = serialToYmd(serial)
        const secs = serialSeconds(serial)
        const day = `${p.y.toString().padStart(4, '0')}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`
        if (!secs) return day
        const h = Math.floor(secs / 3600)
        const m = Math.floor((secs % 3600) / 60)
        const s = Math.round(secs % 60)
        return `${day}T${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
      })
    const names = nameIndex(given.names)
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
    // the lanes (columns filled down, rows filled right), and the places each runs along: its source first
    const rows: number[] = []
    for (const block of rowsLeft(range, skip)) for (let r = block.r0; r <= block.r1; r++) rows.push(r)
    const cols = Array.from({ length: range.c1 - range.c0 + 1 }, (_, i) => range.c0 + i)
    const [lanes, along] = dir === 'down' ? [cols, rows] : [rows, cols]
    const len = dir === 'down' ? rows.filter((r) => r <= src.r1).length : src.c1 - src.c0 + 1
    let continued = false
    const room = this.arrayRoom(sheet, d, range, skip)
    const together = rowsLeft(src, skip).length === 1 ? src : undefined
    // (what an array formula fills is its result: repeated with it, and no series of its own)
    const results = together ? [...arraysOf(d)].filter(([, g]) => holdsRange(together, g)) : []
    // (a number beside a name or a date is that of a row in a list; numbers alone are copied, beside formulas too)
    const mixed =
      auto &&
      len === 1 &&
      lanes.some((a) => {
        const [r, c] = dir === 'down' ? [along[0], a] : [a, along[0]]
        const e = getEntry(d, r, c)
        return !!e && e[0] !== T_EMPTY && !d.formulas.has(r * MAX_COL + c) && (e[0] !== T_NUM || !!numeric(e)?.date)
      })
    for (const a of len ? lanes : []) {
      const at = (i: number): [number, number] => dir === 'down' ? [along[i], a] : [a, along[i]]
      const samples: { e: Entry | null; n: number | null; date: boolean; f?: string; text: string | null; t: NumberedText | null; held?: ClipHeld; link?: LinkHeld | null }[] = []
      const texts: string[] = []
      for (let i = 0; i < len; i++) {
        const [r, c] = at(i)
        const e = this.filledFrom(sheet, d, r, c)
        const f = d.formulas.get(r * MAX_COL + c)
        const copied = f || results.some(([, g]) => holdsRange(g, { r0: r, c0: c, r1: r, c1: c }))
        const v = copied ? null : numeric(e)
        const t = copied ? null : text(e)
        if (t !== null) texts.push(t)
        const held = takeCell(this.wb, d, r * MAX_COL + c, e, f, together)
        const link = read && read(links.at(r * MAX_COL + c))
        samples.push({ e, n: v?.n ?? null, date: v?.date ?? false, f, text: t, t: t === null ? null : numberedText(t), held, link })
      }
      const last = samples[len - 1]
      const isNum = samples.every((s) => s.n !== null)
      // names of days and months, quarters, ordinals; dates whole months apart
      const listed = texts.length === len ? textSeries(texts, names) : null
      const months = isNum && samples.every((s) => s.date) ? dated(() => monthSeries(samples.map((s) => s.n!))) : null
      /** the value the line through `nums` takes at the `x`-th of them, counted on past the last */
      const line = (nums: number[], step = 1): ((x: number) => number) | null => {
        const n = nums.length
        if (n < 2) return (x) => nums[0] + step * x
        const mx = (n - 1) / 2
        const my = nums.reduce((a, b) => a + b, 0) / n
        let sxy = 0
        let sxx = 0
        for (let i = 0; i < n; i++) {
          sxy += (i - mx) * (nums[i] - my)
          sxx += (i - mx) * (i - mx)
        }
        const slope = sxy / sxx
        return slope === 0 ? null : (x) => my + slope * (x - mx)
      }
      /** by the format, not by the value: 0:00 the next day is a time as 23:00 is */
      const kindOf = (s: (typeof samples)[number]) => (s.n === null ? null : !s.date ? 'number' : timeOnly(xfs[s.e![2]]?.numFmt ?? '') ? 'time' : 'date')
      // dates at uneven steps are repeated by the drag: the line through them has days nobody meant. Fill Series asks for
      // it, and gets whole days where they are (not `08:00` on one of them)
      const wholeDays = (nums: number[]) => nums.every((n) => Number.isInteger(n))
      const isDates = isNum && samples.every((s) => kindOf(s) === 'date')
      const apart = auto && isDates && !evenSteps(samples.map((s) => s.n!))
      // a lone number is copied by the drag, counted up in the row of a list (`mixed`) and by Fill Series; a lone
      // date goes on in both, by a day, a lone time of day by an hour, as in Excel, and so does a duration in a format that
      // counts the hours on (40:00:00)
      const hourly = (s: (typeof samples)[number]) => s.date && s.n! >= 0 && (s.n! < 1 || countsOn(xfs[s.e![2]]?.numFmt ?? ''))
      const counted = isNum && !apart && (len >= 2 || !auto || last.date || mixed) ? line(samples.map((s) => s.n!), hourly(last) ? 1 / 24 : 1) : null
      const days = isDates && !months && wholeDays(samples.map((s) => s.n!))
      const named = listed === 'repeat' ? null : listed
      // Cells of several kinds, or empty ones among them: those of a kind go on together, over the places they have
      // (1, nothing, 2, nothing: 3, nothing, 4). By place in the source: what it holds `block` repeats of it on.
      const own: (((block: number) => Entry | null) | undefined)[] = []
      /** `at` goes on as one series: `value(x)` is what its `x`-th cell holds, counted on past the last */
      const goOn = (at: number[], value: (x: number, i: number) => Entry | null) => at.forEach((i, k) => (own[i] = (block) => value(block * at.length + k, i)))
      const kinds = new Map<string, number[]>()
      const add = (kind: string, i: number) => void (kinds.get(kind)?.push(i) ?? kinds.set(kind, [i]))
      // (one value and nothing but empty cells beside it goes on: 1, nothing: 2, nothing, 3)
      const held = samples.filter((s) => s.f !== undefined || (!!s.e && s.e[0] !== T_EMPTY)).length
      // (one in a merged cell is copied: the empty cells beside it are its own)
      const [[r0, c0], [r1, c1]] = [at(0), at(len - 1)]
      const lone = held === 1 && !d.merges.some((m) => m.r0 <= r1 && r0 <= m.r1 && m.c0 <= c1 && c0 <= m.c1)
      if (!isNum && !listed) {
        const of = seriesAmong(samples.map((s) => s.text), names, lone)
        for (const { at, next } of of) goOn(at, (x) => [T_STR, next(x - at.length + 1), 0])
        const taken = new Set(of.flatMap((x) => x.at))
        samples.forEach((s, i) => {
          const kind = kindOf(s)
          if (kind) add(kind, i)
          // Texts with a number count up, those with the same words beside it as a series of their own ("Task 1,
          // Note 1, Task 2, Note 2"), a lone one too.
          else if (s.t && !taken.has(i)) add(`t${s.t.before}\n0${s.t.after}`, i)
        })
      }
      for (const [kind, at] of kinds) {
        if (samples[at[0]].n !== null) {
          // (a lone number or date among other values is repeated)
          if (at.length < 2 && !lone) continue
          const nums = at.map((i) => samples[i].n!)
          const even = evenSteps(nums)
          // At uneven steps the line through them goes on where they are side by side, or each between empty cells. Else
          // they may be several lists in one (3, 15, nothing, 4, 20; Price, 100, Tax, 20, Total, 120), and are repeated.
          const runs = 1 + at.filter((i, k) => k > 0 && i !== at[k - 1] + 1).length
          if (!even && runs > 1 && (runs < at.length || held > at.length)) continue
          const byMonth = kind === 'date' ? dated(() => monthSeries(nums)) : null
          if (kind === 'date' && !byMonth && !even && auto) continue
          const value = byMonth ?? line(nums, hourly(samples[at[0]]) ? 1 / 24 : 1)
          if (!value) continue
          const iso1 = samples[at[at.length - 1]].e![0] === T_DATE
          const days = kind === 'date' && !byMonth && wholeDays(nums)
          goOn(at, (x, i) => {
            const v = Number((byMonth ? (dated(() => byMonth(x - at.length + 1)) ?? NaN) : value(x)!).toPrecision(15))
            const n = days ? Math.round(v) : v
            return !Number.isFinite(n) ? null : iso1 && samples[i].e![0] === T_DATE ? [T_DATE, iso(n), 0] : [T_NUM, n, 0]
          })
          continue
        }
        // (quarters and ordinals among other texts go round as they do alone)
        const list = textSeries(at.map((i) => samples[i].text!), names)
        const value = list ? null : line(at.map((i) => Number(samples[i].t!.digits)))
        if (list === 'repeat' || (!list && !value)) continue
        const { before, digits, after } = samples[at[at.length - 1]].t!
        // ("week 09": the zero padding is kept)
        const width = digits.length > 1 && digits[0] === '0' ? digits.length : 0
        goOn(at, (x) => {
          if (list) return [T_STR, list(x - at.length + 1), 0]
          // (below zero it is the number without its sign, as Excel writes it)
          const n = Math.abs(Math.round(value!(x)))
          return n <= Number.MAX_SAFE_INTEGER ? [T_STR, before + String(n).padStart(width, '0') + after, 0] : null
        })
      }
      if (counted || months || named || own.length) continued = true
      for (let j = len; j < along.length; j++) {
        const [r, c] = at(j)
        if (d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1 && (m.r0 !== r || m.c0 !== c))) continue
        const key = r * MAX_COL + c
        const k = j - len + 1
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
        } else {
          // the value is the series', the format that of the source cell whose turn it is, as for what is repeated
          const st = pick.e?.[2] ?? 0
          if (named) next = [T_STR, named(k), st]
          else if ((counted || months) && last.e) {
            // (as Excel stores it: 15 significant digits, so 0.2 + 0.1 is 0.3 and not 0.30000000000000004; a date-time
            // has no more than 11 of them, which this leaves as they are)
            const v = Number((months ? (dated(() => months(k)) ?? NaN) : counted!(len - 1 + k)).toPrecision(15))
            const n = days ? Math.round(v) : v
            if (Number.isFinite(n)) next = pick.e?.[0] === T_DATE && last.e[0] === T_DATE ? [T_DATE, iso(n), st] : [T_NUM, n, st]
          } else {
            const v = own[pickIndex]?.(Math.floor(j / len))
            if (v) next = [v[0], v[1], st]
          }
        }
        // (a value the series made is not the one the runs and the picture of the source cell belong to)
        const made = !!next && !pick.f
        // text, booleans, an unchanged number and what cannot be continued: repeat the source block
        if (!next && !pick.f && pick.e) next = [...pick.e] as Entry
        const ch: CellChange = { key, prev: getEntry(d, r, c), prevF: d.formulas.get(key), next: next ? (nf ? [T_STR, '=' + nf, next[2]] : [next[0], next[1], next[2]]) : null, nextF: nf }
        if (nf) ch.nextD = dynamicFrom >= 0 && d.dynamic.has(dynamicFrom)
        putCell(this.wb, d, ch, made ? undefined : pick.held, room)
        if (pick.link) linked.set(key, pick.link)
        changes.push(ch)
      }
    }
    const relinked = await this.filledLinks(sheet, links, changes, linked)
    this.apply(d, changes, 'next')
    const res = this.record(sheet, changes, range)
    await this.relink(sheet, this.undoStack[this.undoStack.length - 1], relinked)
    return auto ? { ...res, filled: continued ? 'series' : 'copy' } : res
  }

  /**
   * Sorts the rows of `range` by column `col`, in Excel's order: numbers, then text (as it compares in formulas: by
   * letters, not by character codes; "item10" before "item2"; an empty text, as of `=""`, before any other), then FALSE
   * and TRUE, then errors; cells without anything last, in either direction. The cells are moved (see `Change.sort`), formulas reading their own row
   * with them, comments, links, validations and conditional formats with their cells. Hidden rows (by the filter, or by hand) stay where they are.
   */
  private async sort(sheet: number, d: SheetData, range: Range, col: number, desc: boolean, given?: number[]): Promise<XlsxEditResult> {
    // (of a room: the sort reaches rows that a table was cut to meanwhile)
    if (this.unchecked && this.headedIn(sheet, range)) return { sheet, range }
    expandShared(d)
    // (Excel refuses too: "all the merged cells need to be the same size")
    if (d.merges.some((m) => m.r1 >= range.r0 && m.r0 <= range.r1 && m.c1 >= range.c0 && m.c0 <= range.c1)) {
      // (merged in a room since the sort was asked for: it does nothing, in every copy)
      if (this.unchecked) return { sheet, range }
      throw new Error('This range has merged cells: unmerge them to sort it.')
    }
    // (Excel refuses too: the cells a formula fills are not cells to move, and the formula moved would fill others. Asked
    // where the user sorts only, as the other refusals are (`unchecked`): how much a formula fills follows values of any
    // sheet, which another copy may have had otherwise when the sort reaches it. There, what was filled is nobody's
    // typing: it counts as empty, the typed cells move and the formulas fill again, or show #SPILL! (see `moveRows`).)
    if (d.dynamic.size && !this.unchecked) {
      for (const key of d.dynamic) {
        const r = Math.floor(key / MAX_COL)
        const c = key % MAX_COL
        // (one that fills its own cell alone is a cell like any, and `moveRows` takes its mark along)
        const rg = d.arrays.get(key) ?? (getEntry(d, r, c)?.[1] === '#SPILL!' ? { r0: r, c0: c, r1: r, c1: c } : undefined)
        if (rg && rg.r1 >= range.r0 && rg.r0 <= range.r1 && rg.c1 >= range.c0 && rg.c0 <= range.c1) {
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
      const e = d.dynamic.size && this.wb.calc.spilledAt(sheet, (range.r0 + i) * MAX_COL + col) ? undefined : getEntry(d, range.r0 + i, col)
      const t = e ? e[0] : T_EMPTY
      const v = e ? e[1] : ''
      // (a formula never leaves its cell empty: what shows nothing is an empty text, the first of the texts)
      if (t === T_EMPTY) [rank[i], vals[i]] = d.formulas.has((range.r0 + i) * MAX_COL + col) ? [1, ''] : [4, '']
      else if (t === T_NUM) [rank[i], vals[i]] = [0, v as number]
      else if (t === T_BOOL) [rank[i], vals[i]] = [2, !!v]
      else if (t === T_ERR) rank[i] = 3
      else [rank[i], vals[i]] = [1, t === T_SST ? (this.wb.sst[v as number] ?? '') : String(v)]
    }
    const order = fixed ?? Array.from({ length: n }, (_, i) => i)
    if (!fixed) {
      // (rows hidden by the filter, or by hand, stay where they are)
      const shown = order.filter((i) => !d.rowHidden(range.r0 + i))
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
        after.push([(range.r0 + at[i]) * MAX_COL + c, sortedFormula(f, at[i] - i, this.wb.sheets[sheet].name)])
      }
    }
    const moved = this.sortedComments(this.wb.sheets[sheet].path, range, at)
    const cm = moved.length ? { before: moved.map(([id]): [string, DocComment | null] => [id, this.wb.comments.get(id) ?? null]), after: moved } : undefined
    for (const [id, c] of moved) this.wb.comments.set(id, c)
    // (the links and the conditional formats of the rows go with them)
    const ref = await this.sortedTail(sheet, range, at)
    this.moveRows(sheet, d, range, order, before, after)
    const lay = this.sortHidden(d, range, order)
    const ch: Change = { sheet, cells: [], range, sort: { order, before, after }, cm, lay, filtered: !!lay, ...(ref ? { ref } : {}) }
    if (ch.ref) this.follow(ch.ref)
    // (and their validations)
    ch.rules = this.sortedRules(sheet, d, range, at)
    if (ch.rules) setValidations(d, ch.rules[0].after)
    const sized = this.newStep(ch)
    if (before.length) this.formulaTouched = true
    return { sheet, range, relocated: { kind: 'sort', sheet: this.wb.sheets[sheet].path, range }, recalc: this.recalcAll(), ...(lay || sized ? { layout: this.layout(sheet) } : {}), ...sorted }
  }

  /**
   * An order made where the filter hid other rows (in a room, someone filtered at the same moment) moves rows that are
   * hidden here: the cells a criterion reads take with them whether their row is hidden.
   */
  private sortHidden(d: SheetData, range: Range, order: number[]): Change['lay'] {
    // (the sheet's own filter: a table's is never changed here)
    const was = order.map((_, i) => filteredRow(d.filter ? [d.filter] : [], range.r0 + i, d.rowHidden(range.r0 + i)))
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
  private moveRows(sheet: number, d: SheetData, range: Range, order: number[], drop: [number, string][], put: [number, string][]): { drop: [number, string][]; put: [number, string][] } {
    // (what a dynamic formula filled there is its result, not cells to move: emptied, for the recalculation to fill again)
    this.wb.calc.unfill(sheet, range)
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
      moved.put.push([(r0 + at[i]) * MAX_COL + (key % MAX_COL), sortedFormula(f, at[i] - i, this.wb.sheets[sheet].name)])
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
    wrote(d)
    // (what is kept by cell beside them goes too)
    moveHeld(d, range, at)
    for (const [key] of moved.drop) d.formulas.delete(key)
    const dynamic = moved.drop.map(([key]) => d.dynamic.delete(key))
    moved.put.forEach(([key], i) => dynamic[i] && d.dynamic.add(key))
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
  private sortedComments(path: string, range: Range, at: number[]): [string, DocComment | null][] {
    const out: [string, DocComment | null][] = []
    for (const { root } of this.wb.comments.threads()) {
      const a = root.at
      if (!a || !('sheet' in a) || a.sheet !== path || a.r < range.r0 || a.r > range.r1 || a.c < range.c0 || a.c > range.c1) continue
      const r = range.r0 + at[a.r - range.r0]
      if (r !== a.r) out.push([root.id, { ...root, at: { ...a, r } }])
    }
    return out
  }

  /** what follows the rows of the sheet once those of `range` are sorted (row `i` of it goes to row `at[i]`); `made`: see `followChange` */
  private async sortedTail(sheet: number, range: Range, at: number[], made?: Made): Promise<RefChange | undefined> {
    const info = this.wb.sheets[sheet]
    const edits = await followChange([this.tailEntry(info, await this.tailOf(info.path))], { kind: 'sort', sheet: info.name, range, to: at }, async () => undefined, undefined, made)
    return edits.length ? { kind: 'sections', edits } : undefined
  }

  /** the data validations then */
  private sortedRules(sheet: number, d: SheetData, range: Range, at: number[]): Change['rules'] {
    const [before, after] = [d.validations, sortValidations(d.validations, range, at)]
    return after.every((v, i) => v === before[i]) ? undefined : [{ sheet, range, before, after }]
  }

  // ---------------------------------------------------------------- workbook (sheet list)

  /**
   * Whether sheet `index` can be duplicated, asked before anything is made: a copy is made of rows in memory, as a save
   * writes them (a sheet whose load failed is not all here).
   */
  async vetCopy(index: number): Promise<void> {
    await this.ready()
    this.denyCopy(index)
  }

  private denyCopy(index: number) {
    const d = this.wb.sheetsData.get(index)
    if (!d) return
    if (d.maxRow >= MAX_ROWS) throw new Error(COPY_LONG)
    const cells = (x: SheetData) => x.rows.reduce((n, row) => n + (row ? row.length >> 2 : 0), 0)
    // (what is being made of the copy counts as three times its cells, beside all that are there: copies made before too)
    const room = () => 4 * COPY_CELLS - [...this.wb.sheetsData.values()].reduce((n, x) => n + cells(x), 0)
    // (somebody else's copy is made here too: they had room for it)
    if (d.pages || (!this.unchecked && d.fromText && 3 * cells(d) > room())) throw new Error(COPY_LARGE)
    if (this.wb.loaders.has(this.wb.sheets[index].path) || needsWrite(d)) this.wb.denyPartial(index)
  }

  /**
   * The workbook part as a step kept it, its sheets shown and hidden as they are now: hiding one is no step, so that
   * what a step taken back or made again puts here may be of before it.
   */
  private asShown(xml: string): string {
    const nodes = parseRaw(xml)
    const root = rootEl(nodes)!
    const listed = kidsOf(kidOf(root, 'sheets'), 'sheet')
    let changed = false
    for (const s of this.wb.sheets) {
      const e = listed.find((x) => getAttr(x, 'name') === s.name)
      const state = s.hidden ? (s.veryHidden ? 'veryHidden' : 'hidden') : undefined
      if (!e || (getAttr(e, 'state') === 'visible' ? undefined : getAttr(e, 'state')) === state) continue
      setAttr(e, 'state', state)
      changed = true
    }
    if (!changed) return xml
    // (the tab it opens on is one that shows)
    relist(root, listed)
    return serialize(nodes)
  }

  /** `rows`: what gives the rows of a sheet added, which come in after it (see `importText`) */
  async bookOp(op: BookOp, rows?: SheetLoader): Promise<XlsxEditResult> {
    if (this.wb.lockStructure) throw new Error('The structure of this workbook is locked (protected): sheets cannot be added, renamed, hidden, deleted or moved. Unprotect the workbook (in Excel) to change it.')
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
      // (the sheet the workbook was saved on goes with its place, and with it is gone)
      if (this.wb.active !== undefined) {
        const at = order.indexOf(this.wb.active)
        this.wb.active = at < 0 ? undefined : at
      }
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
        const f = decodeX(textContent(n))
        const g = fn(f)
        if (g !== f) n.c = [escText(xText(g))]
      }
    }
    let recalc: number[] | undefined
    let relocated: Relocation | undefined
    let added: string | undefined
    let copied: { original: RNode; node: RNode; formula: (text: string) => string } | undefined
    let lacks: NotCopied[] = []
    /** where the copy is of a sheet read from a text file: that sheet's columns */
    let columns: ColInfo[] | undefined
    let form: SheetData['form']
    /** and its numbers with a decimal mark of their own */
    let marked: [number, CellXtra][] = []
    switch (op.op) {
      case 'add': {
        const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>'
        const path = pkg.freeName('xl/worksheets', 'sheet', 'xml')
        this.newSheets.set(path, xml)
        if (rows) this.wb.loaders.set(path, rows)
        // (its XML is as the workbook is now: it follows what changes from here on)
        this.wb.followSince.set(path, this.wb.followLog.length)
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
        added = path
        const order = sheets.map((_, i) => i)
        sheets.push({ ...info, index: sheets.length })
        order.splice(after + 1, 0, sheets.length - 1)
        remap(order)
        break
      }
      case 'duplicate': {
        const src = sheets[op.index]
        if (!src) throw new Error(`No sheet #${op.index}`)
        const paged = this.wb.sheetsData.get(op.index)
        if (this.unchecked && paged?.pages) await this.holdWhole(paged)
        this.denyCopy(op.index)
        // the sheet as it is now: its XML with the edits made here written in (what a save would write)
        const sd = this.wb.sheetsData.get(op.index)
        if (sd?.fromText) {
          columns = sd.colInfo.map((c) => ({ ...c }))
          form = sd.form
          marked = [...sd.xtra].filter(([, x]) => x.mark)
        }
        // (its dynamic array formulas name a record of the workbook's metadata: there before they are written)
        if (sd?.dynamic.size) await this.linkDynamic(pkg, true)
        const source = sd && needsWrite(sd) ? await new Response(this.rewrite(src.path, sd)).text() : (this.newSheets.get(src.path) ?? (await pkg.text(src.path)))
        const taken = new Set(listed.map((e) => (getAttr(e, 'name') ?? '').toLowerCase()))
        let name = ''
        for (let n = 2; !name || taken.has(name.toLowerCase()); n++) name = `${src.name.slice(0, 31 - ` (${n})`.length)} (${n})`
        const path = pkg.freeName('xl/worksheets', 'sheet', 'xml')
        const made = await copySheet(pkg, {
          from: src,
          to: { path, name },
          sheets: sheets.map((s) => s.path),
          names: new Map([...names].map((n) => [(getAttr(n, 'name') ?? '').toLowerCase(), textContent(n)])),
          drawing: (xml) => (sd?.measure ? fitDrawing(xml, sd.measure, measureOf(sd)) : xml),
        }, duplicateXml(source))
        await copyComments(pkg, this.wb.comments, src.path, path)
        // (the copy's tables are the source's parts, which are fitted to the cells only as a file is written)
        const totals = sd && needsWrite(sd) ? await this.fitTotalsRows(pkg, path, sd, made.formula) : undefined
        if (totals?.size || this.heldTotals.has(src.path)) this.heldTotals.add(path)
        lacks = made.lacks
        const xml = made.xml
        this.newSheets.set(path, xml)
        // (its XML is as the workbook is now: it follows what changes from here on)
        this.wb.followSince.set(path, this.wb.followLog.length)
        pkg.setPart(path, xml)
        await pkg.setContentType(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        const rid = await pkg.addRel(this.wb.mainPath, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', path)
        const ids = listed.map((e) => Number(getAttr(e, 'sheetId') ?? 0))
        const node = el(P + 'sheet', { name, sheetId: String(Math.max(0, ...ids) + 1), ...relIdAttrs(root, 'id', rid) })
        const original = entry(op.index)
        const at = sheetsEl.c.indexOf(original) + 1
        sheetsEl.c.splice(at, 0, node)
        sheetsEl.self = false
        const order = sheets.map((_, i) => i)
        sheets.push({ name, index: sheets.length, path, hidden: false, ...(src.tabColor ? { tabColor: src.tabColor } : {}) })
        order.splice(op.index + 1, 0, sheets.length - 1)
        remap(order)
        copied = { original, node, formula: made.formula }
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
        await followParts(pkg, { kind: 'rename', from: old.name, to: name }, sheets)
        // validations and conditional formats naming it: the sheets that hold some are written again, with its name of now
        for (const s of sheets) {
          const d = this.wb.sheetsData.get(s.index)
          if (!d) continue
          d.validations = mapValidations(d.validations, (f) => renameSheetInFormula(f, old.name, name))
          await this.markIfNames(d, old.name)
        }
        this.follow({ kind: 'rename', path: old.path, from: old.name, to: name })
        old.name = name
        break
      }
      case 'hide': {
        const s = sheets[op.index]
        if (!s) throw new Error(`No sheet #${op.index}`)
        if (op.hidden && !sheets.some((x, i) => i !== op.index && !x.hidden)) throw new Error('A workbook needs at least one sheet that is not hidden')
        setAttr(entry(op.index), 'state', op.hidden ? 'hidden' : undefined)
        s.hidden = op.hidden
        delete s.veryHidden
        if (op.hidden) {
          // (Excel has no hidden sheet among the selected tabs, and an export of "the active sheet" is of one that shows)
          const d = this.wb.sheetsData.get(op.index)
          if (d?.tabSelected) d.dirtyView = true
          if (this.wb.active === op.index) this.wb.active = undefined
        }
        break
      }
      case 'delete': {
        if (sheets.length <= 1) throw new Error('A workbook needs at least one sheet')
        const s = sheets[op.index]
        if (s && !s.hidden && !sheets.some((x, i) => i !== op.index && !x.hidden)) throw new Error('A workbook needs at least one sheet that is not hidden')
        const node = entry(op.index)
        const order = sheets.map((x) => x.name)
        // its comments go with it
        for (const t of this.wb.comments.threads()) {
          const a = t.root.at
          if (!a || !('sheet' in a) || a.sheet !== s.path) continue
          for (const r of t.replies) this.wb.comments.set(r.id, null)
          this.wb.comments.set(t.root.id, null)
        }
        sheetsEl.c.splice(sheetsEl.c.indexOf(node), 1)
        // (what names its tables reads #REF! too)
        const tables = this.wb.tables.filter((t) => t.sheet === s.name).map((t): ColumnRename => ({ table: t.name, from: null, to: null }))
        // the sheet, with what only it held up (its drawings and charts, pictures, tables, comments, threaded comments, pivot tables) and the relationship to it
        await pkg.removeParts([s.path])
        await dropUnusedPivotCaches(pkg, this.wb.mainPath, root)
        const data = this.wb.sheetsData.get(op.index)
        if (data && needsWrite(data)) this.recalcDue = true
        this.wb.sheetsData.delete(op.index)
        remap(sheets.map((_, i) => i).filter((i) => i !== op.index))
        // what read the sheet reads #REF! from now on, as Excel has it: a reference to a sheet the workbook does not have is not a formula it opens
        const lost = columnRenamer(tables)
        const drop = (f: string) => lost(dropSheetInFormula(f, s.name, order))
        eachFormula(drop)
        for (const d of this.wb.sheetsData.values()) {
          const left = mapValidations(d.validations, drop)
          if (left.some((v, i) => v !== d.validations[i])) setValidations(d, left)
        }
        relocated = { kind: 'drop', sheet: s.path, order }
        // and so do the charts, conditional formats, sparklines, controls; a link to a place on it goes
        const gone: Transform = { kind: 'drop', sheet: s.name, order }
        await followParts(pkg, gone, sheets)
        if (tables.length) await followParts(pkg, { kind: 'columns', renames: tables }, sheets)
        const edits = await followChange(await this.tailsOf(), gone, async () => undefined)
        if (edits.length) this.follow({ kind: 'sections', edits })
        if (tables.length) {
          const named = await followChange(await this.tailsOf(), { kind: 'columns', renames: tables }, async () => undefined)
          if (named.length) this.follow({ kind: 'sections', edits: named })
        }
        // the calculation chain lists its cells: it goes at the next save
        this.formulaTouched = true
        this.forgetSheet(s.path)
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
    if (this.wb.chartSheets.length) {
      // the chart sheets stay where the list has them: before another sheet of cells, maybe
      const cells = new Set(sheets.map((s) => s.path))
      // (read again: a sheet just added has a relationship of its own)
      const now = await pkg.rels(this.wb.mainPath)
      const paths = kidsOf(sheetsEl, 'sheet').map((e) => now.get(getAttr(e, 'id', true) ?? '')?.target ?? '')
      this.wb.chartSheets = this.wb.chartSheets.map((c) => ({ ...c, before: paths.slice(0, paths.indexOf(c.path)).filter((p) => cells.has(p)).length }))
    }
    if (copied) copyLocalNames(root, copied.original, copied.node, copied.formula)
    pkg.setPart(this.wb.mainPath, serialize(nodes))
    this.bookChanged = true
    // (hidden or shown, every sheet keeps its place, name and cells: the steps made before are still theirs)
    if (op.op !== 'hide') {
      this.undoStack = []
      this.redoStack = []
    }
    // sheets are known to the formulas by their place in the list and by their name: both changed
    this.wb.calc.invalidate()
    // (so are the names local to a sheet, and the tables: each is of a sheet)
    const had = new Set(this.wb.tables.map((t) => t.name.toLowerCase()))
    await this.wb.loadNames().catch(() => {})
    // (last: a formula reads a name as the deletion left it)
    if (op.op === 'delete') recalc = this.recalcAll()
    else {
      // what reads sheets by their order reads others now; a copy of a sheet is read first, to be among them
      // (not the rows of a file being imported: they come in on their own, those of a long one over many seconds)
      if (!rows) await this.ready()
      if (columns && op.op === 'duplicate') {
        const made = this.wb.sheetsData.get(op.index + 1)!
        // (its numbers have every digit the text file gave them, in an export of the copy too)
        made.fromText = true
        made.form = form
        for (const [key, x] of marked) made.xtra.set(key, x)
        // (with the texts a view measures the columns for, which no file says)
        made.colInfo = columns
      }
      // (a text that named the sheet by its old name, INDIRECT's, names none now)
      if (op.op === 'rename') this.wb.calc.invalidate()
      recalc = [...this.wb.calc.resorted(op.op === 'duplicate' ? op.index + 1 : undefined)]
      // a formula may have named a table of the copy before it was there
      if (op.op === 'duplicate') {
        const came = this.wb.tables.map((t) => t.name.toLowerCase()).filter((n) => !had.has(n))
        const names = (f: string) => came.some((n) => f.toLowerCase().includes(n))
        // (the formulas of the copy itself are computed already)
        if (came.length && [...this.wb.sheetsData].some(([i, d]) => i !== op.index + 1 && [...d.formulas.values()].some(names))) recalc = this.recalcAll()
      }
    }
    return this.recompute({ sheet: 0, range: { r0: 0, c0: 0, r1: 0, c1: 0 }, sheets: sheets.map((s) => ({ ...s })), ...(this.wb.chartSheets.length ? { chartSheets: this.wb.chartSheets } : {}), ...(added ? { added } : {}), ...(recalc?.length ? { recalc } : {}), ...(relocated ? { relocated } : {}), ...(lacks.length ? { notCopied: lacks } : {}) })
  }

  /**
   * Drops everything held by the file name of a sheet that was deleted. The next sheet added is given the name again:
   * the first one the package has free, so that every copy of a room names it alike, one that joined since too.
   */
  private forgetSheet(path: string) {
    this.newSheets.delete(path)
    this.tails.delete(path)
    this.tailMemos.delete(path)
    this.roots.delete(path)
    this.wb.loaders.delete(path)
    this.wb.comments.parts.delete(path)
  }

  /** what follows the rows of each sheet (`made`: the XML of one made here), read once: the file does not change */
  private tails = new Map<string, { made?: string; raw: Promise<string>; tail: Promise<string> }>()

  /** what follows the rows of the sheet at `path`, its links to a place each saying it (see `placeRels`) */
  private tailOf(path: string): Promise<string> {
    return this.tailsAt(path).tail
  }

  private tailsAt(path: string) {
    const made = this.newSheets.get(path)
    let had = this.tails.get(path)
    if (!had || had.made !== made) {
      const raw = made === undefined ? sheetTail(this.wb.pkg, path).catch(() => '') : Promise.resolve(tailOfXml(made))
      had = { made, raw, tail: raw.then(async (xml) => withPlaces(xml, await this.placesOf(path))) }
      this.tails.set(path, had)
    }
    return had
  }

  private async placesOf(path: string): Promise<Map<string, string>> {
    return placeRels(await this.wb.pkg.rels(path).catch(() => undefined))
  }

  private tailEntry(s: { path: string; name: string }, tail: string): TailOf {
    let memo = this.tailMemos.get(s.path)
    if (!memo) this.tailMemos.set(s.path, (memo = {}))
    return { path: s.path, name: s.name, tail, memo, log: this.wb.followLog.slice(this.wb.followSince.get(s.path) ?? 0) }
  }

  private tailMemos = new Map<string, object>()
  private roots = new Map<string, Promise<Namespaces>>()

  /** the namespaces the root of the sheet at `path` declares (read from its first bytes, once) */
  private rootOf(path: string): Promise<Namespaces> {
    let root = this.roots.get(path)
    if (!root)
      this.roots.set(
        path,
        (root = (async () => {
          const made = this.newSheets.get(path)
          let head = made ?? ''
          if (made === undefined) {
            const reader = (await this.wb.pkg.plainStream(path)).getReader()
            const dec = new TextDecoder()
            while (!/<(?:[\w.-]+:)?worksheet\b[^>]*>/.test(head)) {
              const { done, value } = await reader.read()
              if (done) break
              head += dec.decode(value, { stream: true })
            }
            await reader.cancel()
          }
          return declared(/<(?:[\w.-]+:)?worksheet\b([^>]*)>/.exec(head)?.[1] ?? '')
        })().catch(() => new Map())),
      )
    return root
  }

  /** every sheet with what follows its rows and the changes it follows */
  private async tailsOf(): Promise<TailOf[]> {
    return Promise.all(this.wb.sheets.map(async (s) => this.tailEntry(s, await this.tailOf(s.path))))
  }

  /** what follows the rows is written by `change` from now on; the sheets whose sections it changes are written again */
  private follow(change: RefChange) {
    this.wb.followLog.push(change)
    this.wb.followRev++
    if (change.kind !== 'sections') return
    for (const [i, d] of this.wb.sheetsData) if (change.edits.some((e) => e.path === this.wb.sheets[i]?.path)) d.formulaChanged = true
  }

  private unfollow(change: RefChange) {
    const at = this.wb.followLog.lastIndexOf(change)
    if (at < 0) return
    this.wb.followLog.splice(at, 1)
    this.wb.followRev++
  }

  /** the names and tables as they are, and as the parts read with `parts` made (`which`), which are taken back after */
  private async bookAfter(parts: PartEdit[], which: 'prev' | 'next'): Promise<NonNullable<Change['book']>> {
    const state = (): BookState => ({ names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots })
    const now = state()
    for (const p of parts) this.wb.pkg.setPart(p.path, (which === 'prev' ? p.prev : p.next) || null)
    await this.wb.loadNames()
    const then = state()
    for (const p of parts) this.wb.pkg.setPart(p.path, (which === 'prev' ? p.next : p.prev) || null)
    Object.assign(this.wb, now)
    this.wb.calc.namesChanged()
    return which === 'prev' ? { before: then, after: now } : { before: now, after: then }
  }

  /**
   * Cells were cut and pasted: everything that says where they are, besides the formulas of cells (the caller's), says
   * where they are now, and what was on the cells pasted over is gone with them. What it records is put on `ch`.
   */
  private async followMove(move: MoveOp, fromPath: string, toPath: string, ch: Change, moving: { t: TableInfo; to: Range }[] = []): Promise<void> {
    const t: Transform = { kind: 'move', move }
    const book: BookState = { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots }
    const carried = new Set(moving.map((m) => m.t.part!))
    const { parts } = await followParts(this.wb.pkg, t, [{ path: fromPath, name: move.from }], this.wb.mainPath, this.wb.sheets, undefined, carried)
    const links: PartEdit[] = []
    const edits = await followChange(await this.tailsOf(), t, async (from, to, id) => {
      const rel = (await this.wb.pkg.rels(from).catch(() => undefined))?.get(id)
      if (!rel) return undefined
      const rp = relsPathFor(to)
      const prev = this.wb.pkg.has(rp) ? await this.wb.pkg.text(rp) : ''
      const next = await this.wb.pkg.addRel(to, rel.type, rel.target, !!rel.external)
      const now = await this.wb.pkg.text(rp)
      const had = links.find((p) => p.path === rp)
      if (had) had.next = now
      else if (now !== prev) links.push({ path: rp, prev, next: now })
      return next
    }, (path) => this.rootOf(path))
    parts.push(...links)
    if (parts.length) {
      this.bookChanged = true
      await this.wb.loadNames()
      ch.parts = parts
      ch.book = { before: book, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
    }
    if (edits.length) {
      ch.ref = { kind: 'sections', edits }
      this.follow(ch.ref)
    }
    if (carried.size) {
      ch.tables = moving.map(({ t, to }) => {
        const was = { r0: t.r0, c0: t.c0, r1: t.r1, c1: t.c1 }
        return { part: t.part!, from: fromPath, to: toPath, was, is: { r0: to.r0, c0: to.c0, r1: to.r1, c1: to.c1 }, own: { was: spansOf(was), is: spansOf(to) } }
      })
      ch.columns = await this.columnsNow(carried)
      await this.hostTables(ch, ch.tables, 'next')
      if (ch.hosted) {
        ch.book = { before: book, after: { names: this.wb.names, tables: this.wb.tables, pivots: this.wb.pivots } }
      }
    }
    // (in a room the cells of a table and the table itself may have gone to two places, with the name of the cells the query fills)
    await this.fitTables(ch, book, [fromPath, toPath].map((path) => this.wb.sheets.findIndex((s) => s.path === path)))
    const lists = new Map<string, DataValidation[]>()
    for (const [i, d] of this.wb.sheetsData) if (this.wb.sheets[i]) lists.set(this.wb.sheets[i].name, d.validations)
    const moved = followValidations(lists, rewriteFor(t))
    for (const [i, d] of this.wb.sheetsData) {
      const after = this.wb.sheets[i] && moved.get(this.wb.sheets[i].name)
      if (!after || after === d.validations) continue
      ;(ch.rules ??= []).push({ sheet: i, byRule: true, before: d.validations, after })
      setValidations(d, after)
    }
    const cm = this.moveComments(fromPath, toPath, move)
    if (cm) ch.cm = cm
  }

  /** the comments of the cells cut go with them; those of the cells pasted over are gone */
  private moveComments(fromPath: string, toPath: string, m: MoveOp): Change['cm'] {
    const store = this.wb.comments
    const before: [string, DocComment | null][] = []
    const after: [string, DocComment | null][] = []
    const set = (id: string, c: DocComment | null) => {
      before.push([id, store.get(id) ?? null])
      after.push([id, c])
      store.set(id, c)
    }
    const inside = (r: number, c: number, dr: number, dc: number) => r >= m.r0 + dr && r <= m.r1 + dr && c >= m.c0 + dc && c <= m.c1 + dc
    const moving: DocComment[] = []
    const gone: DocComment[] = []
    for (const t of store.threads()) {
      const a = t.root.at
      if (!a || !('sheet' in a)) continue
      if (a.sheet === fromPath && inside(a.r, a.c, 0, 0)) moving.push({ ...t.root, at: { sheet: toPath, r: a.r + m.dr, c: a.c + m.dc } })
      else if (a.sheet === toPath && inside(a.r, a.c, m.dr, m.dc)) gone.push(...t.replies, t.root)
    }
    // (those that go first: their cells are free for those that come)
    for (const c of gone) set(c.id, null)
    for (const c of moving) set(c.id, c)
    return before.length ? { before, after } : undefined
  }

  /** the sheet `d` is written again when what follows its rows names sheet `name` (the conditional formats and links there follow it) */
  private async markIfNames(d: SheetData, name: string): Promise<void> {
    const path = this.wb.sheets[this.indexOf(d)]?.path
    if (!path || needsWrite(d)) return
    // (a sheet made here follows what was changed since it was made: its XML is written again with that)
    const text = (await this.tailOf(path)).toLowerCase()
    if (text.includes(name.toLowerCase()) || text.includes(escText(name).toLowerCase()) || this.tailEntry({ path, name }, '').log.some((c) => c.kind === 'sections')) d.formulaChanged = true
  }

  /** XML of sheets created in this session (no original to stream from) */
  private newSheets = new Map<string, string>()

  /** the copies of sheets with a value in a totals row: written with every file, touched or not (see `fitTotals`) */
  private heldTotals = new Set<string>()

  /**
   * Adds a sheet after `after` holding the rows of a delimited text file (CSV / TSV): they stream into the sheet
   * when it is loaded, like a sheet's XML does. `name`: the sheet's, as it is given; the file's without its extension
   * when none is.
   */
  async importText(after: number, imp: DelimitedImport, name?: string): Promise<XlsxEditResult> {
    const base = sheetName(importName(imp.source, name)) || 'Imported'
    // The formats the file's fields take are made in this workbook's table as the cells take them (in that order, as a
    // shared session makes them). A file that may hold more cells than stay in memory is read once before, for its
    // formats alone: the rows left in the file are read only later.
    const lazy = imp.source.size < (imp.budget ?? RESIDENT_CELLS)
    const used = new Map<number, string>()
    imp = { ...imp, date1904: this.wb.date1904 }
    if (!lazy) await loadDelimited(new SheetData(), { ...imp, formats: used, onWarning: undefined }, { chunk: async () => {}, reset: () => used.clear() })
    await this.ready()
    let ed: StyleEditor | undefined
    if (lazy || used.size) ed = await this.styles()
    const before = this.wb.styles.xfs.length
    let made = false
    const styleOf = (numFmt: string) => ((made = true), ed!.derive(0, { numFmt }))
    const styles: number[] = []
    for (const [f, code] of used) styles[f - 1] = styleOf(code)
    let added: NonNullable<XlsxEditResult['styles']> = []
    const restyle = () => {
      if (made) added = this.restyled(ed!, before)
      made = false
    }
    restyle()
    const res = await this.bookOp({ op: 'add', name: base, after }, async (d, report) => {
      await loadDelimited(d, { ...imp, styles, styleOf }, report)
      restyle()
      await this.computeImported()
    })
    // (formulas that read the new sheet by its place wait for its rows: brought in now, shown or not)
    const at = this.wb.sheets.findIndex((s) => s.path === res.added)
    if (at >= 0 && this.wb.calc.readsSheetOrder()) void this.wb.loadSheet(at, () => {})
    return added.length ? { ...res, styles: [...added, ...(res.styles ?? [])] } : res
  }

  /**
   * The rows of an imported file are in: the formulas that read sheets by their order (a 3-D reference over the new
   * one) were computed when it was added, without them.
   */
  private async computeImported(): Promise<void> {
    if (!this.wb.calc.readsSheetOrder()) return
    const { recalc } = await this.recompute({ recalc: [...this.wb.calc.resorted()] } as Partial<XlsxEditResult> as XlsxEditResult)
    this.wb.valuesChanged(recalc ?? [])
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
    await this.wb.settled()
    const pkg = this.wb.pkg.fork()
    let any = false
    await this.linkDynamic(pkg)
    for (const [index, d] of this.wb.sheetsData) {
      // (a sheet whose load failed: the rows of an import are only in the model, and an edited sheet is written from
      // it; the part of one not edited goes into the file as it came, whole)
      if (this.wb.loaders.has(this.wb.sheets[index].path) || needsWrite(d)) this.wb.denyPartial(index)
      if (d.maxRow >= MAX_ROWS) {
        throw new Error(
          `Sheet “${this.wb.sheets[index].name}” has ${(d.maxRow + 1).toLocaleString()} rows: an Excel workbook holds at most ${MAX_ROWS.toLocaleString()}. Save the sheet as CSV instead.`,
        )
      }
      const info = this.wb.sheets[index]
      if (!needsWrite(d) && !this.heldTotals.has(info.path)) continue
      any = true
      const totals = await this.fitTotalsRows(pkg, info.path, d)
      pkg.setPart(info.path, () => this.rewrite(info.path, d, totals))
      await this.dropUnusedLinks(pkg, info)
      await this.fitDrawings(pkg, info.path, d)
    }
    if (any || this.recalcDue || this.newSheets.size) {
      // stale cached values / calc chain: let Excel recalculate on open
      const wbNodes = parseRaw(await pkg.text(this.wb.mainPath))
      const root = rootEl(wbNodes)!
      const P = prefixOf(root.q)
      if (any || this.recalcDue) {
        const calc = clone(kidOf(root, 'calcPr') ?? el(P + 'calcPr'))
        setAttr(calc, 'fullCalcOnLoad', '1')
        setOrdered(root, calc, 'calcPr', WB_ORDER)
      }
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
    if (this.wb.comments.dirty || (this.wb.comments.longCopies.size && this.dirty)) await writeXlsxComments(pkg, this.wb.mainPath, this.wb.comments, this.wb.sheets)
    // after the parts the edits made, so that what says them again says what they are now
    await dropOrphanSlicers(pkg, this.wb.mainPath, this.wb.sheets)
    const long = longComments(this.wb.comments, this.wb.sheets)
    if (long && long !== this.saidLong) this.onWarning?.(long)
    this.saidLong = long
    await this.linkStyles(pkg)
    const rels = await pkg.rels(this.wb.mainPath)
    const over = await fitNumberFormats(pkg, stylesPartOf(pkg, rels), rels)
    if (over && !this.savedOver) this.onWarning?.(savedTooMany(over))
    this.savedOver = !!over
    await writeDateOrder(pkg, this.wb.dayFirst)
    return pkg.save(XLSX_MIME)
  }

  /** the drawings of the sheet at `path` as they are written for the sizes of now, into `pkg` (see `anchors.ts`) */
  private async fitDrawings(pkg: OpcPackage, path: string, d: SheetData) {
    if (!d.measure) return
    const now = measureOf(d)
    for (const rel of (await this.wb.pkg.rels(path).catch(() => undefined))?.values() ?? []) {
      if (rel.external || !rel.type.endsWith('/drawing') || !this.wb.pkg.has(rel.target)) continue
      const xml = await this.wb.pkg.text(rel.target)
      const next = fitDrawing(xml, d.measure, now)
      if (next !== xml) pkg.setPart(rel.target, next)
    }
  }

  /**
   * A link taken away here takes its address out of the file saved: the relationship no element of the sheet names any
   * more is left out of `pkg`. Only one an edit left unnamed (the file named it, or it was made here): what the file
   * itself has and names nowhere stays. The workbook keeps them all, for Undo.
   */
  private async dropUnusedLinks(pkg: OpcPackage, sheet: { path: string; name: string }) {
    const rp = relsPathFor(sheet.path)
    if (!pkg.has(rp)) return
    const rels = [...(await pkg.rels(sheet.path).catch(() => new Map<string, Rel>())).values()].filter((r) => r.type.endsWith('/hyperlink'))
    if (!rels.length) return
    const tail = await this.tailsAt(sheet.path).raw
    const entry = this.tailEntry(sheet, await this.tailOf(sheet.path))
    const now = tailNow(entry)
    if (!now) return
    const named = (xml: string) => new Set([...xml.matchAll(/[\s:]id\s*=\s*["']([^"']*)["']/g)].map((m) => m[1]))
    // (nothing changed what follows the rows: it is written as the file has it)
    const kept = named(tailSteps(entry.log, entry.path, entry.name).length ? serialize(now) : tail)
    const unused = rels.filter((r) => !kept.has(r.id))
    if (!unused.length) return
    const before = named(tail)
    const filed = new Set(pkg.zip.has(rp) ? [...(await pkg.zip.text(rp)).matchAll(/\sId\s*=\s*["']([^"']*)["']/g)].map((m) => m[1]) : [])
    await pkg.removeRels(sheet.path, unused.filter((r) => before.has(r.id) || !filed.has(r.id)).map((r) => r.id))
  }

  /**
   * The hidden name a workbook keeps for the filter of a sheet (`_xlnm._FilterDatabase`, local to the sheet) says the
   * filter's cells, as Excel writes it: set with a filter put on or moved here, taken away with one taken off. A
   * sheet made here (added, duplicated) has it exactly when it has a filter.
   */
  private filterNames(root: RNode, P: string) {
    // (`localSheetId` counts the sheets the workbook lists, chart sheets too)
    const listed = kidsOf(kidOf(root, 'sheets'), 'sheet').map((s) => (getAttr(s, 'name') ?? '').toLowerCase())
    for (const [index, sheet] of this.wb.sheets.entries()) {
      const d = this.wb.sheetsData.get(index)
      const made = this.newSheets.get(sheet.path)
      if (!d?.dirtyFilter && made === undefined) continue
      const local = String(listed.indexOf(sheet.name.toLowerCase()))
      let dn = kidOf(root, 'definedNames')
      const own = kidsOf(dn, 'definedName').find((n) => getAttr(n, 'name') === '_xlnm._FilterDatabase' && getAttr(n, 'localSheetId') === local)
      // (a sheet made here whose rows are not read: its filter is what its XML says)
      const f = d && ((d.done && !d.error) || d.dirtyFilter) ? d.filter : filterOfXml(made!)
      if (!f) {
        if (!dn || !own) continue
        dn.c.splice(dn.c.indexOf(own), 1)
        if (!kidsOf(dn).length) root.c.splice(root.c.indexOf(dn), 1)
        continue
      }
      const text = escText(`${quoteSheet(sheet.name)}!$${colName(f.c0)}$${f.r0 + 1}:$${colName(f.c1)}$${f.r1 + 1}`)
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

  /**
   * The tables of the sheet at `path` say of their totals rows what the cells of `d` hold now: typed, pasted, filled,
   * replaced or sorted, all of it is in the cells when the file is written. `said`: a formula of the file as the sheet at
   * `path` has it. The values among them to be written as formulas, by cell (see `fitTotals`).
   */
  private async fitTotalsRows(pkg: OpcPackage, path: string, d: SheetData, said: (formula: string) => string = (f) => f): Promise<Map<number, string>> {
    const values = new Map<number, string>()
    for (const rel of (await pkg.rels(path)).values()) {
      if (rel.external || !rel.type.endsWith('/table') || !pkg.has(rel.target)) continue
      const xml = await pkg.text(rel.target)
      const row = totalsRow(xml)
      if (row === undefined) continue
      await d.pages?.ensure(row, row)
      // (a table that is not as the file has it, one cut to other cells say: what its columns say is of the cells it had)
      const same = (await pkg.asRead(rel.target)) && (await pkg.hadRel(path, rel.id))
      const next = fitTotals(xml, (r, c) => {
        const key = r * MAX_COL + c
        const kept = same && !d.structural && !d.rewrite.has(r) && !d.edited.has(key)
        const formula = d.formulas.get(key)
        if (formula !== undefined) {
          // (one Excel would not read is written as text, see `cellXml`)
          const written = formulaForFile(formula, this.wb.formulaBook(), formula.includes('[') ? tableAt(this.wb, d, r, c) : undefined)
          return 'text' in written ? { text: written.text, kept } : { formula: said(written.f), array: d.arrays.has(key), kept }
        }
        const e = getEntry(d, r, c)
        const text = e?.[0] === T_SST ? this.wb.sst[e[1] as number] : e?.[0] === T_STR ? String(e[1]) : undefined
        return { text, value: e ? this.constantOf(e) : undefined, kept }
      })
      for (const [c, f] of next.values) values.set(row * MAX_COL + c, f)
      if (next.xml !== xml) pkg.setPart(rel.target, next.xml)
    }
    return values
  }

  /** a value that is no text as the formula that gives it */
  private constantOf([t, v]: Entry): string | undefined {
    if (t === T_NUM) return numberFormula(v as number)
    if (t === T_BOOL) return v ? 'TRUE' : 'FALSE'
    if (t === T_ERR) return errorValue(v)
    if (t === T_DATE) return String(isoToSerial(String(v), this.wb.date1904) ?? '#VALUE!')
    return undefined
  }

  /** Streams the original sheet XML, patching only rows that contain edits. `totals`: the values written as formulas (see `fitTotals`) */
  private rewrite(path: string, d: SheetData, totals = new Map<number, string>()): ReadableStream<Uint8Array> {
    const pkg = this.wb.pkg
    const wb = this.wb
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const self = this
    // shared formula groups whose master was overwritten → dependents get explicit formulas
    const fix = new Map<number, string>()
    const broken = new Set<number>()
    // (a row written again from the model has its first cell as a plain formula too: a sort, a format on many cells)
    for (const [si, g] of d.shared) if (d.edited.has(g.master) || d.rewrite.has(Math.floor(g.master / MAX_COL))) broken.add(si)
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
    // The cells whose value is written from the model: those computed again, and, in a sheet that is written anyway,
    // the formulas the file gave no value for, as far as they have one by now (a function not supported gives none).
    const valued = new Set<number>(d.revalued)
    const unknown = d.valueless.length ? wb.calc.unknownIn(d) : undefined
    for (const key of d.valueless) {
      if (!d.formulas.has(key) || unknown!.has(key)) continue
      const has = (k: number) => {
        const e = getEntry(d, Math.floor(k / MAX_COL), k % MAX_COL)
        if (e && e[0] !== T_EMPTY && !(e[0] === T_STR && e[1] === '=' + d.formulas.get(k))) valued.add(k)
      }
      has(key)
      // (and the cells an array formula fills)
      const a = d.arrays.get(key)
      if (a && valued.has(key)) for (let r = a.r0; r <= a.r1; r++) for (let c = a.c0; c <= a.c1; c++) has(r * MAX_COL + c)
    }
    for (const key of [...d.edited, ...fix.keys(), ...valued, ...totals.keys()]) {
      const r = Math.floor(key / MAX_COL)
      let s = rowCols.get(r)
      if (!s) rowCols.set(r, (s = new Set()))
      s.add(key % MAX_COL)
    }
    const rows = [...rowCols.keys()].sort((a, b) => a - b)
    const enc = new TextEncoder()
    return new ReadableStream<Uint8Array>({
      async start(ctrl) {
        const rw = new RowPatcher(rows, rowCols, valued, totals, d, fix, wb, wb.sheets.find((s) => s.path === path)?.name ?? '', await self.placesOf(path))
        const base = self.newSheets.get(path)
        const reader = (base !== undefined ? new Blob([base]).stream() : plainStream(await pkg.zip.stream(path))).getReader()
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

/** the XML of a copy of a sheet as far as it says what the sheet itself is: not the tab shown, nor names the original is known by */
function duplicateXml(xml: string): string {
  return xml
    .replace(/(<(?:\w+:)?sheetView\b[^>]*?)\s+tabSelected="[^"]*"/, '$1')
    .replace(/(<(?:\w+:)?(?:worksheet|sheetPr)\b[^>]*?)\s+(?:codeName|xr:uid)="[^"]*"/g, '$1')
}

/** the format of the columns, where every column of the sheet has the same one of its own */
function columnsFormat(cols: ColInfo[]): number | undefined {
  const st = Number(cols[0]?.x?.style) || 0
  let n = 0
  for (const ci of cols) if ((Number(ci.x?.style) || 0) === st) n += Math.min(ci.max, MAX_COL - 1) - ci.min + 1
  return st && n >= MAX_COL ? st : undefined
}

/** the cells of the filter of a sheet of its own (not of a custom view's) */
function filterOfXml(xml: string) {
  const own = xml.replace(/<((?:[\w.-]+:)?)(sheetData|customSheetViews)\b[^>]*?(?<!\/)>[\s\S]*<\/\1\2>/g, '')
  const ref = /<(?:[\w.-]+:)?autoFilter\b[^>]*?\sref\s*=\s*["']([^"']*)["']/.exec(own)?.[1]
  return ref ? parseRange(ref.replace(/\$/g, '')) : undefined
}

/**
 * The names local to a sheet (its print area and print titles among them), for the copy of it too. As in Excel, a
 * name of the workbook that points at the sheet or at its tables gets one local to the copy, pointing at the copy.
 */
function copyLocalNames(root: RNode, original: RNode, copy: RNode, renamed: (f: string) => string) {
  const list = kidsOf(kidOf(root, 'sheets'), 'sheet')
  const dn = kidOf(root, 'definedNames')
  // (not the filter's: that one says what the sheet's own filter is, and save writes it from there, see `filterNames`)
  const all = kidsOf(dn, 'definedName')
  const local = all.filter((n) => getAttr(n, 'localSheetId') === String(list.indexOf(original)) && getAttr(n, 'name') !== '_xlnm._FilterDatabase')
  const own = new Set(local.map((n) => getAttr(n, 'name')!.toLowerCase()))
  // (not one of a 3-D reference: the copy is not an end of it)
  const said = (n: RNode) => decodeX(textContent(n))
  const points = (n: RNode) => !own.has((getAttr(n, 'name') ?? '').toLowerCase()) && renamed(said(n)) !== said(n) && !refsIn(said(n)).some((a) => a.sheet?.includes(':'))
  const global = all.filter((n) => getAttr(n, 'localSheetId') === undefined && !/^_xl/i.test(getAttr(n, 'name') ?? '') && points(n))
  for (const n of [...local, ...global]) {
    const made: RNode = { ...n, c: [escText(xText(renamed(said(n))))] }
    setAttr(made, 'localSheetId', String(list.indexOf(copy)))
    dn!.c.push(made)
  }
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
    // lists them and as `filterNames` puts one in: the list is the same whether a name was written before the sheets
    // changed places or after.
    const runs = new Map<string, number[]>()
    dn.c.forEach((c, i) => {
      if (!isNode(c) || getAttr(c, 'localSheetId') === undefined) return
      const name = (getAttr(c, 'name') ?? '').toLowerCase()
      const at = runs.get(name)
      if (at) at.push(i)
      else runs.set(name, [i])
    })
    for (const at of runs.values()) {
      const sorted = at.map((i) => dn.c[i] as RNode).sort((a, b) => Number(getAttr(a, 'localSheetId')) - Number(getAttr(b, 'localSheetId')))
      at.forEach((i, k) => (dn.c[i] = sorted[k]))
    }
    if (!kidsOf(dn).length) root.c.splice(root.c.indexOf(dn), 1)
  }
  const shown = (i: number) => {
    const st = now[i] && getAttr(now[i], 'state')
    return !!now[i] && (!st || st === 'visible')
  }
  // (a workbook that says no view opens on its first tab: said, once that one is hidden)
  if (now.length && !shown(0) && !kidOf(root, 'bookViews')) {
    const P = prefixOf(root.q)
    root.c.splice(root.c.indexOf(kidOf(root, 'sheets')!), 0, el(P + 'bookViews', {}, [el(P + 'workbookView', {})]))
  }
  for (const v of kidsOf(kidOf(root, 'bookViews'), 'workbookView')) {
    for (const a of ['activeTab', 'firstSheet']) {
      const said = getAttr(v, a)
      // (a view that says no tab opens on the first: that one may be hidden now)
      const old = said ?? (a === 'activeTab' ? '0' : undefined)
      if (old === undefined) continue
      let i = to(Number(old))
      // (the tab a workbook opens on is one that shows)
      if (i < 0 || (a === 'activeTab' && !shown(i))) {
        if (i < 0) i = Math.max(0, Math.min(Number(old) || 0, now.length - 1))
        const from = i
        // a sheet that shows, the nearest: first the ones after
        const near = [...now.keys()].filter(shown).sort((x, y) => Math.abs(x - from) - Math.abs(y - from) || y - x)[0]
        if (near !== undefined) i = near
      }
      if (said !== undefined || String(i) !== old) setAttr(v, a, String(i))
    }
  }
}

/** the longest name a column of a table can have */
const MAX_HEADER = 255

/** the first `n` UTF-16 units of `s`, less one that would be half a character */
const cutText = (s: string, n: number) => s.slice(0, s.length > n && s.charCodeAt(n - 1) >= 0xd800 && s.charCodeAt(n - 1) <= 0xdbff ? n - 1 : n)

/** parts rewritten by `ch`, and then more of them: a part rewritten twice is one edit, from before the first to after the last */
/**
 * The names the columns at the places `cols` of a table take from their header cells, as Excel has them: what the cell
 * holds (`text`), not empty and unlike the others (`columns`: those of the table).
 */
function headerNames(cols: number[], text: (i: number) => string, columns: string[]): Map<number, string> {
  const mine = new Set(cols)
  const taken = new Set(columns.filter((_, i) => !mine.has(i)).map((n) => n.toLowerCase()))
  const names = new Map<number, string>()
  const claim = (i: number, name: string) => {
    names.set(i, name)
    taken.add(name.toLowerCase())
  }
  // (a header written as it was keeps its name: another one typed like it gets the number)
  for (const i of cols) if (columns[i] !== undefined && text(i) === columns[i] && !taken.has(columns[i].toLowerCase())) claim(i, columns[i])
  const next = new Map<string, number>()
  for (const i of cols) {
    if (names.has(i)) continue
    const typed = cutText(text(i), MAX_HEADER)
    let name = typed
    if (!name || taken.has(name.toLowerCase())) {
      const base = typed || 'Column'
      let n = next.get(base.toLowerCase()) ?? (typed ? 2 : 1)
      do name = cutText(base, MAX_HEADER - String(n).length) + n++
      while (taken.has(name.toLowerCase()))
      next.set(base.toLowerCase(), n)
    }
    claim(i, name)
  }
  return names
}

function addParts(ch: Change, more: PartEdit[]) {
  for (const p of more) {
    const had = ch.parts?.find((x) => x.path === p.path)
    if (had) had.next = p.next
    else (ch.parts ??= []).push(p)
  }
}

/** attributes a rewritten <row> / <col> keeps from the file */
function attrsXml(x: Record<string, string> | undefined): string {
  let out = ''
  if (x) for (const k in x) out += ` ${k}="${escAttr(x[k])}"`
  return out
}

/** whether all of `g` is in `outer` */
const holdsRange = (outer: Range, g: Range) => g.r0 >= outer.r0 && g.r1 <= outer.r1 && g.c0 >= outer.c0 && g.c1 <= outer.c1

/** the most cells gone through for what a formula typed under a table reads (see `readsItself`) */
const READ_THROUGH = 1_000_000
/** the most formulas followed for it: a running balance of 100,000 rows is one after another */
const FOLLOWED = 20_000

/** a table whose data goes down to `to` now: what the ranges over its columns are told by */
const growOf = (t: TableInfo, to: number): GrowOp => ({ sheet: t.sheet, r0: t.r0, first: t.r0 + t.headers, c0: t.c0, c1: t.c1, from: t.r1 - t.totals, to })

/** whether defined names are others after a change than before it */
const namesDiffer = (ch: Change) => !!ch.book && ch.book.before.names !== ch.book.after.names

/** whether `g` is over columns of `t` (to `c1`) only and covers its data rows down to `end` */
function covers(g: Range, t: TableInfo, c1: number, end: number): boolean {
  return g.c0 >= t.c0 && g.c1 <= c1 && g.r0 <= t.r0 + t.headers && g.r0 >= t.r0 && g.r1 === end && end >= t.r0 + t.headers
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

/** the error values a `<v>` may hold: of the others (`#SPILL!`, `#CALC!`) Excel writes `#VALUE!` and a rich value beside it */
const CELL_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'])
const errorValue = (v: unknown) => (CELL_ERRORS.has(String(v)) ? String(v) : '#VALUE!')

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
 * `total`: the formula its value is written as, in a totals row (see `fitTotals`), marked so that it is read back as
 * the value (`VALUE_FORMULA`).
 */
function cellXml(d: SheetData, r: number, c: number, P: string, wb: XlsxWorkbook, total?: string): string {
  const key = r * MAX_COL + c
  const e = getEntry(d, r, c)
  const own = d.formulas.get(key)
  const f = own ?? total
  if (!e && !f) return ''
  const ref = colName(c) + (r + 1)
  let s = e?.[2] ? ` s="${e[2]}"` : ''
  const x = d.xtra.size ? xtraOf(d.xtra, key, e?.[0] ?? T_EMPTY, e?.[1] ?? '') : undefined
  if (x?.c) s += x.c
  // (one that says nothing here, brought by a sort from a row with a format, or whose row's or column's went)
  if (!f && !s && e![0] === T_EMPTY && plainAt(d, r, colStyleOf(d, c))) return ''
  if (f) {
    const [t, v] = e ?? [T_EMPTY, '']
    // a dynamic array formula is an array formula over the cells it fills (its own alone when it gives one value),
    // marked as dynamic by the metadata record its cell names
    const dynamic = d.dynamic.has(key) && wb.dynamicRecord > 0
    const arr = d.arrays.get(key) ?? (dynamic ? { r0: r, c0: c, r1: r, c1: c } : undefined)
    if (dynamic) s += ` cm="${wb.dynamicRecord}"`
    // (one cell is named alone, as Excel names it)
    const cells = arr ? `${colName(arr.c0)}${arr.r0 + 1}${arr.r1 > arr.r0 || arr.c1 > arr.c0 ? `:${colName(arr.c1)}${arr.r1 + 1}` : ''}` : ''
    const written = formulaForFile(f, wb.formulaBook(), f.includes('[') ? tableAt(wb, d, r, c) : undefined)
    // (nothing of it that Excel would read: the text stays, and the file opens)
    if ('text' in written) return `<${P}c r="${ref}"${s} t="inlineStr"><${P}is><${P}t xml:space="preserve">${escText(xText(written.text))}</${P}t></${P}is></${P}c>`
    // (nothing but the default said of a formula, by another program: not written, or it would be read as a value)
    const said = d.xtra.get(key)?.f ?? ''
    const flags = own === undefined ? VALUE_FORMULA : said === VALUE_FORMULA ? '' : said
    const fx = `<${P}f${arr ? ` t="array" ref="${cells}"` : ''}${flags}>${escText(xText(written.f))}</${P}f>`
    if (t === T_NUM) return `<${P}c r="${ref}"${s}>${fx}<${P}v>${String(v)}</${P}v></${P}c>`
    if (t === T_BOOL) return `<${P}c r="${ref}"${s} t="b">${fx}<${P}v>${v ? 1 : 0}</${P}v></${P}c>`
    if (t === T_ERR) return `<${P}c r="${ref}"${s} t="e">${fx}<${P}v>${escText(errorValue(v))}</${P}v></${P}c>`
    if (t === T_DATE && own === undefined) return `<${P}c r="${ref}"${s} t="d">${fx}<${P}v>${escText(String(v))}</${P}v></${P}c>`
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
      return `<${P}c r="${ref}"${s} t="e">${dt}<${P}v>${escText(errorValue(v))}</${P}v></${P}c>`
    case T_DATE:
      return `<${P}c r="${ref}"${s} t="d">${dt}<${P}v>${escText(String(v))}</${P}v></${P}c>`
    default:
      return `<${P}c r="${ref}"${s}/>`
  }
}

function needsWrite(d: SheetData): boolean {
  return d.edited.size > 0 || d.structural || d.dirtyCols || d.dirtyMerges || d.dirtyView || d.dirtyRows.size > 0 || d.dirtyFilter || d.formulaChanged || d.revalued.size > 0 || d.rewrite.size > 0 || d.dirtyValidations
}


/** a long text as the cells of cut and paste are compared by it, its length and checksum: the other half of a step says it so (see `standingCells`) */
const brief = (s: string) => (s.length > 32 ? `\u0000${s.length}:${crc32(new TextEncoder().encode(s))}` : s)

/**
 * The cells of a record as far as `cutStands` reads them: what stands in each, a long text in brief, and no format. An
 * operation that takes back one half of a cut says those of the other, which would make it half as large again in full.
 */
export function standingCells(cells: XRec['cells']): XRec['cells'] {
  const of = (e: XEntry | null): XEntry | null => (!e || e[0] === T_EMPTY ? null : e[0] === T_SST ? [T_STR, brief(String(e[3] ?? '')), 0] : [e[0], typeof e[1] === 'string' ? brief(e[1]) : e[1], 0])
  return cells.map((c) => ({ key: c.key, prev: of(c.prev), next: of(c.next), ...(c.prevF !== undefined ? { prevF: c.prevF } : {}), ...(c.nextF !== undefined ? { nextF: c.nextF } : {}) }))
}

/**
 * What a rule says, whatever cells it is on: `attrs`, and its formulas as they read from cell A1. (A relative formula is
 * read from the corner of its rule, `originOf`: the same text on other cells is another rule.)
 */
const ruleSays = (v: DataValidation, attrs: string) => {
  const { r0, c0 } = originOf(v.ranges)
  return JSON.stringify([attrs, ...[v.f1, v.f2].map((f) => (f === undefined ? null : nameFrom(f, r0, c0)))])
}

/** the formulas of `v` as they are written for the corner of another rule, `like` */
const formulasFor = (v: DataValidation, like: DataValidation) => {
  const [from, to] = [originOf(v.ranges), originOf(like.ranges)]
  return [v.f1, v.f2].map((f) => f && translateRule(f, to.r0 - from.r0, to.c0 - from.c0))
}

/**
 * `left` and `to` of `restoreRules`, with the rules somebody else's change has rewritten or moved since as that made
 * them: a rule of `now` that says the same as one of `left` but for its references is that one, on whatever cells it is.
 */
function rewrittenSince(now: DataValidation[], left: DataValidation[], to: DataValidation[], what: (v: DataValidation) => string): [DataValidation[], DataValidation[]] {
  const attrs = new Map<DataValidation, string>()
  for (const v of [...now, ...left, ...to]) if (!attrs.has(v)) attrs.set(v, what(v))
  const says = (v: DataValidation) => ruleSays(v, attrs.get(v)!)
  const minus = (a: Range[], b: Range[]) => b.reduce((rest, g) => withoutRange(rest, g), [{ ranges: a, a: {} }] as DataValidation[]).flatMap((v) => v.ranges)
  const known = new Set(left.map(says))
  const here = new Map<string, DataValidation[]>()
  for (const v of now) here.set(says(v), [...(here.get(says(v)) ?? []), v])
  const others = now.filter((v) => !known.has(says(v)))
  const [was, will]: (DataValidation | undefined)[][] = [[...left], [...to]]
  const taken = new Set<DataValidation>()
  left.forEach((l, i) => {
    const alike = (v: DataValidation) => attrs.get(v) === attrs.get(l)
    // (the rule the change made of it, or made it of: the one at its place, else the first like it)
    const t = to.length === left.length && alike(to[i]) ? i : to.findIndex((v, k) => will[k] === v && alike(v))
    if (t < 0 || will[t] !== to[t]) return
    const [f, g] = [formulasFor(l, l), formulasFor(to[t], l)]
    const back = (n: DataValidation) => formulasFor(n, l).map((x, k) => (x === undefined || f[k] === undefined || g[k] === undefined ? (x === f[k] ? g[k] : null) : (refsBack(x, f[k], g[k]) ?? null)))
    const same = here.get(says(l))
    // (as the change left it: nothing to look for)
    if (same && (same.length > 1 || (!minus(same[0].ranges, l.ranges).length && !minus(l.ranges, same[0].ranges).length))) return
    const touch = (n: DataValidation) => n.ranges.some((a) => l.ranges.some((b) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0))
    const like = same ?? others.filter((n) => !taken.has(n) && alike(n))
    // (on cells it was on, or moved off them as a whole: the only one like it)
    const n = same?.[0] ?? like.find((n) => (like.length === 1 || touch(n)) && !back(n).includes(null))
    if (!n) return
    taken.add(n)
    const [f1, f2] = back(n)
    // (cells it comes back to: not where somebody has taken it off cells since, see `restoreRules`)
    const rest = minus(n.ranges, minus(l.ranges, to[t].ranges))
    const ranges = minus(l.ranges, n.ranges).length ? rest : [...rest, ...minus(to[t].ranges, rest)]
    was[i] = n
    if (!ranges.length) will[t] = undefined
    else {
      const v: DataValidation = { ...l, ...(f1 != null ? { f1 } : {}), ...(f2 != null ? { f2 } : {}) }
      const next = { ...v, ranges }
      const [a, b] = formulasFor(v, next)
      will[t] = { ...next, ...(a !== undefined ? { f1: a } : {}), ...(b !== undefined ? { f2: b } : {}) }
    }
  })
  return taken.size ? [was.filter((v) => v !== undefined), will.filter((v) => v !== undefined)] : [left, to]
}

/**
 * The rules after a change that moved some (`left`: as it left them) is taken back or made again (`to`), where the
 * rules are `now`: as they were when nobody changed them since. Else, cell by cell: the cells whose rules the change
 * changed get theirs back where they are still as it left them, the rest stays as it is. A rule somebody has taken off
 * cells since (removed, replaced, moved by a sort) is given to no cell again: it could not be told from one they took
 * off the cells it is to come back to, which had none by then. A rule of which somebody's change has rewritten a
 * reference since is the same rule: its other references go back.
 */
function restoreRules(now: DataValidation[], left: DataValidation[], to: DataValidation[]): DataValidation[] {
  const what = (v: DataValidation) => JSON.stringify(Object.entries(v.a).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)))
  ;[left, to] = rewrittenSince(now, left, to, what)
  const known = new Map<string, number>()
  const byRule = (list: DataValidation[]) => {
    const out = new Map<number, DataValidation>()
    for (const v of list) {
      const says = ruleSays(v, what(v))
      let k = known.get(says)
      if (k === undefined) known.set(says, (k = known.size))
      const had = out.get(k)
      out.set(k, had ? placed(had, [...had.ranges, ...v.ranges]) : v)
    }
    return out
  }
  const [is, was, will] = [now, left, to].map(byRule)
  /** the rectangles of `a` outside those of `b` */
  const beyond = (a: DataValidation | undefined, b: DataValidation | undefined): Range[] => (!a ? [] : (b?.ranges ?? []).reduce((rest, g) => withoutRange(rest, g), [a]).flatMap((v) => v.ranges))
  const differ = (a: Map<number, DataValidation>, b: Map<number, DataValidation>) => [...new Set([...a.keys(), ...b.keys()])].flatMap((k) => [...beyond(a.get(k), b.get(k)), ...beyond(b.get(k), a.get(k))])
  const changed = differ(is, was)
  if (!changed.length) return to
  // (what is taken off cells by others comes back to none)
  for (const [k, v] of will) {
    if (!beyond(was.get(k), is.get(k)).length) continue
    const had = was.get(k)!
    const ranges = had.ranges.flatMap((g) => withinRange([v], g).flatMap((x) => x.ranges))
    if (ranges.length) will.set(k, { ...v, ranges })
    else will.delete(k)
  }
  const kept = [...will.values()]
  let regions = differ(was, will)
  for (const g of changed) regions = withoutRange([{ ranges: regions, a: {} }], g).flatMap((v) => v.ranges)
  let out = now
  for (const g of regions) out = [...withoutRange(out, g), ...withinRange(kept, g)]
  return out === now ? now : [...byRule(out).values()]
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

/** the functions that can give the cells of a list */
const LIST_FUNCTIONS = new Set(['OFFSET', 'INDIRECT', 'INDEX', 'CHOOSE', 'IF', 'IFS', 'IFERROR', 'SWITCH', 'XLOOKUP', 'LET', 'ANCHORARRAY', 'TAKE', 'DROP', 'TRIMRANGE'])

/** values the dropdown of a list holds at most */
const LIST_VALUES_MAX = 2000
/** values of a list past which what is typed in its cells is not compared with them (it is let through) */
const LIST_CHECK_MAX = 100_000

/**
 * The validation that gives the cells of `range` a list. `had`: the list they had, whose messages and alert stay
 * (they are the file's own) where the rule does not say otherwise.
 */
function listValidation(range: Range, rule: ListRule, had: DataValidation | undefined, book: Book): DataValidation {
  let f1: string
  if (rule.source !== undefined) {
    f1 = rule.source.trim().replace(/^=/, '')
    try {
      f1 = asExcel(f1, book)
      // (an array written in the source is no list Excel takes: its values are given as values)
      if (!f1 || parseFormula(f1).type === 'array' || excelFault(f1, book)) throw new Error('empty')
    } catch {
      throw new Error(LIST_SOURCE_BAD)
    }
    f1 = withFunctionPrefixes(f1, undefined, book.names)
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

/** whether the `<c>` element the file has holds the value `e`, however it is spelled; false when in doubt */
function holdsValue(cell: RNode, [t, v]: Entry, wb: XlsxWorkbook): boolean {
  const type = getAttr(cell, 't') ?? 'n'
  const raw = (n: RNode | undefined) => (n ? decodeEntities(n.c.filter((x): x is string => typeof x === 'string').join('')) : undefined)
  const said = raw(kidOf(cell, 'v'))
  if (t === T_NUM) return type === 'n' && !!said && Number(said) === v
  if (t === T_BOOL) return type === 'b' && said === (v ? '1' : '0')
  if (t === T_ERR) return type === 'e' && said === errorValue(v)
  if (t === T_DATE) return type === 'd' && said === v
  if (t === T_SST && type === 's') return Number(said) === v
  if (t !== T_SST && t !== T_STR) return false
  const text = t === T_SST ? (wb.sst[v as number] ?? '') : String(v)
  return type === 'str' ? said === text : type === 'inlineStr' && raw(kidOf(kidOf(cell, 'is'), 't')) === text
}

/** gives the cell of a file the value its formula has now (the formula, the format and the rest of it stay as they are) */
function revalue(cell: RNode, e: Entry | null, P: string, wb: XlsxWorkbook) {
  if (!e) return
  const [t, v] = e
  let type: string | undefined
  let text: string
  if (t === T_NUM) text = String(v)
  else if (t === T_BOOL) [type, text] = ['b', v ? '1' : '0']
  else if (t === T_ERR) [type, text] = ['e', errorValue(v)]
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

/** the rows a sheet has room for: Excel's, or as many as a large text file has */
const rowsOf = (d: SheetData) => Math.max(MAX_ROWS, d.maxRow + 1)
/** `range`, a whole column of it running to the last row of a sheet longer than Excel's */
const toEnd = (d: SheetData, range: Range): Range => (wholeColumns(range) && d.maxRow >= MAX_ROWS ? { ...range, r1: d.maxRow } : range)
const fillRange = (d: SheetData, range: Range): Range => ({ r0: Math.max(0, range.r0), c0: Math.max(0, range.c0), r1: Math.min(toEnd(d, range).r1, rowsOf(d) - 1), c1: Math.min(range.c1, MAX_COL - 1) })

/**
 * the cells a fill writes: all but those it copies from (the first row / column), or reads the series from (`src`);
 * none when the range is no more than them
 */
function fillWritten(range: Range, dir: 'down' | 'right', mode?: 'series' | 'auto', src?: Range): Range | undefined {
  const from = (mode === 'series' || mode === 'auto') && src ? seriesSource(range, dir, src) : dir === 'down' ? { ...range, r1: range.r0 } : { ...range, c1: range.c0 }
  const written = dir === 'down' ? { ...range, r0: from.r1 + 1 } : { ...range, c0: from.c1 + 1 }
  return written.r0 <= written.r1 && written.c0 <= written.c1 ? written : undefined
}

/** the result of an edit that left rows out, saying which */
/** the rows of the cells given another format, where they go on past `range` (the cells beside it, see `StyleEditor.facing`) */
function besides(range: Range, x: Change['restyle']): { rows?: [number, number] } {
  let [r0, r1] = [range.r0, range.r1]
  for (const key of x?.keys ?? []) {
    const r = Math.floor(key / MAX_COL)
    if (r < r0) r0 = r
    else if (r > r1) r1 = r
  }
  return r0 < range.r0 || r1 > range.r1 ? { rows: [r0, r1] } : {}
}

const skipping = (res: XlsxEditResult, skip: RowRuns | undefined): XlsxEditResult => (skip ? { ...res, skipped: skip } : res)

/** the rows of `skip` as an edit's `kept` (see `whole.ts`) */
const keptRows = (skip: RowRuns | undefined) => (skip?.length ? { kept: (r: number) => inRuns(skip, r) } : {})

/**
 * A block of formats laid over the rows of `runs` (the rows of the range that are formatted) from column `c0` on:
 * the format of a cell there, and of a column or a row of its own. `id` reads a format as one of this workbook's table.
 */
function blockOf(given: FmtBlock, runs: Range[] | { r0: number; r1: number }[], c0: number, id: (st: number, styles?: Record<number, XfSpec>) => number) {
  const known = new Map<number, number>()
  const read = (st: number) => {
    let k = known.get(st)
    if (k === undefined) known.set(st, (k = id(st, given.styles)))
    return k
  }
  // (a block comes from a peer or a host too: what is no list of formats is read as none)
  const list = (x: unknown): number[] => (Array.isArray(x) ? x.map(read) : [])
  const xfs = Array.isArray(given.xfs) ? given.xfs.map(list) : []
  const cols = given.cols === undefined ? undefined : list(given.cols)
  const rows = given.rows === undefined ? undefined : list(given.rows)
  const width = cols?.length ?? xfs[0]?.length ?? 0
  const height = xfs.length
  const tall = cols ? Infinity : (rows?.length ?? height)
  if (!width || (!cols && !tall)) throw new Error('No formats to apply')
  // where each run of rows starts among those formatted
  const starts: number[] = []
  let n = 0
  for (const run of runs) {
    starts.push(n)
    n += run.r1 - run.r0 + 1
  }
  const ordinal = (r: number) => {
    let lo = 0
    let hi = runs.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (runs[mid].r0 <= r) lo = mid + 1
      else hi = mid
    }
    return lo ? starts[lo - 1] + r - runs[lo - 1].r0 : 0
  }
  const column = (c: number) => (rows ? c - c0 : (c - c0) % width)
  const cell = (r: number, c: number) => {
    const i = ordinal(r)
    const j = column(c)
    const line = cols ? i : i % tall
    return xfs[line]?.[j] ?? cols?.[j] ?? rows?.[line] ?? 0
  }
  return {
    cell,
    /** the rows the block's own cells reach over, from the first formatted */
    height,
    width,
    /** the columns it has cells for, and the last of them where it is laid once */
    across: rows ? Math.max(0, ...xfs.map((x) => x.length)) : width,
    last: c0 + width - 1,
    col: (c: number) => (cols ? cols[column(c)] : (xfs[0]?.[column(c)] ?? 0)),
    row: (r: number) => {
      const i = ordinal(r) % tall
      return rows ? rows[i] : (xfs[i]?.[0] ?? 0)
    },
  }
}

/** the last row a paste writes */

/** whether a change of the layout hides or shows rows */
const rehid = (lay: LayoutDelta | undefined) => !!lay?.zero || !!lay?.rows?.some((x) => !!x.before?.hidden !== !!x.after?.hidden || !!x.before?.shown !== !!x.after?.shown)

function hideRow(d: SheetData, r: number, hidden: boolean) {
  if (d.rowHidden(r) === hidden) return
  if (hidden) d.rowAttrs.set(r, { ...(d.rowAttrs.get(r) ?? {}), hidden: true })
  else d.showRow(r)
  d.dirtyRows.add(r)
}

/**
 * Row `r` of a group that folds: hidden, and what it was found to be remembered (`RowAttrs.fold`). One already hidden
 * in a group that is shut has nothing to remember: no fold saw it shown or hidden apart from its group.
 */
function foldRow(d: SheetData, r: number, shut: RowRuns) {
  const cur = d.rowAttrs.get(r)
  const hidden = d.rowHidden(r, cur)
  if (hidden && (cur?.fold || inRuns(shut, r))) return
  d.rowAttrs.set(r, { ...(cur ?? {}), hidden: true, fold: hidden ? 'was' : 'hid' })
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
  /** the rows written that the file has not passed: met later, its rows are out of order */
  private made = new Set<number>()

  constructor(
    private rows: number[],
    private rowCols: Map<number, Set<number>>,
    /** the cells the file has whose value is written from the model */
    private valued: Set<number>,
    /** the values of totals rows written as the formulas that give them */
    private totals: Map<number, string>,
    private d: SheetData,
    private fix: Map<number, string>,
    private wb: XlsxWorkbook,
    private sheetName: string,
    /** the places its links name by a relationship (see `placeRels`) */
    private places: Map<string, string>,
  ) {}

  /** a cell as the model has it */
  private cell(r: number, c: number, P = this.P): string {
    return cellXml(this.d, r, c, P, this.wb, this.totals.get(r * MAX_COL + c))
  }

  /**
   * The empty cells of row `r` that say nothing in the file (`d.blank`: the model does not hold them) go, where
   * `dropsBlank` says so.
   */
  private swept(xml: string, r: number): string {
    const P = this.P
    let left = false
    let gone = false
    const cell = (this.empties ??= new RegExp(`<${P}c((?:\\s+[\\w:.-]+\\s*=\\s*(?:"[^"]*"|'[^']*'))*)\\s*(?:/>|>\\s*</${P}c>)`, 'g'))
    const out = xml.replace(cell, (was, attrs: string) => {
      const at = /\sr\s*=\s*["']([^"']*)["']/.exec(attrs)
      if (at && !this.saysNothing(r, parseRef(at[1])[1], /\ss\s*=\s*["']([^"']*)["']/.exec(attrs)?.[1])) return was
      gone = true
      // (a cell that does not name its place: those after it may count from it)
      if (!at) left = true
      return at ? '' : was
    })
    return left || (gone && !out.includes(`<${P}c `)) ? this.patchRow(xml, r) : out
  }
  private empties?: RegExp

  /** whether an empty cell the file has, with format `s`, says nothing: the model holds none there */
  private saysNothing(r: number, c: number, s: string | undefined): boolean {
    return !Number(s ?? 0) && !getEntry(this.d, r, c)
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
    const cells = cols.map((c) => this.cell(r, c)).join('')
    const attrs = this.rowAttrXml(r, !!cells)
    return cells || attrs || this.listed(r) ? `<${this.P}row r="${r + 1}"${attrs}>${cells}</${this.P}row>` : ''
  }

  /** whether row `r` is shown by having an element (`zeroHeight`): it is written though it says nothing */
  private listed(r: number): boolean {
    return this.d.zeroHeight && !this.d.rowHidden(r)
  }

  /**
   * What the model says of row `r`, as attributes, always in one order: a row given its height and then a format reads
   * alike in a copy that wrote both and in one that wrote the second into the file of the first.
   */
  private rowSaid(r: number): [name: string, value: string][] {
    const a = this.d.rowAttrs.get(r)
    const out: [string, string][] = []
    if (a?.ht !== undefined) out.push(['ht', String(a.ht)])
    if (a?.ht !== undefined && !a.auto) out.push(['customHeight', '1'])
    if (this.d.rowHidden(r, a)) out.push(['hidden', '1'])
    for (const name of ROW_KEEP) if (a?.x?.[name] !== undefined) out.push([name, a.x[name]])
    return out
  }

  /** `held`: the row holds cells */
  private rowAttrXml(r: number, held: boolean): string {
    // (where rows without an element are hidden, one written for its cells alone has to say that it is; one without cells needs no element)
    if (!held && !this.d.rowAttrs.has(r)) return ''
    return this.rowSaid(r).map(([name, value]) => ` ${name}="${escAttr(value)}"`).join('')
  }

  private before(r: number): string {
    let out = ''
    while (this.next < this.rows.length && this.rows[this.next] < r) {
      this.made.add(this.rows[this.next])
      out += this.newRow(this.rows[this.next++])
    }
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
      let cells = ''
      if (row) {
        const cols: number[] = []
        for (let k = 0; k < row.length; k += 4) cols.push(row[k] as number)
        for (const c of cols.sort((a, b) => a - b)) cells += this.cell(r, c)
      }
      const attrs = this.rowAttrXml(r, !!cells)
      if (!cells && !attrs && !this.listed(r)) continue
      chunk += `<${this.P}row r="${r + 1}"${attrs}>${cells}</${this.P}row>`
      // (a page is written without a pause: reading another meanwhile may let this one go, and its rows with it)
      if (chunk.length > 1 << 16 && (!d.pages || (r + 1) % size === 0)) {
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
    const width = (c: ColInfo) => columnWidth(c.w || c.prevW || this.d.defaultColW, this.d.digit)
    // Neighbours written alike are one `<col>`: the file says what the columns are, not how the list was cut by the edits
    // that made it (two replicas that reach the same columns by edits applied in another order, or rolled back and
    // applied again, write the same bytes).
    const runs: { min: number; max: number; body: string }[] = []
    for (const c of cols) {
      if (saysNothing(c, this.d.defaultColW)) continue
      const body = ` width="${width(c)}" customWidth="1"${c.w ? '' : ' hidden="1"'}${attrsXml(c.x)}`
      const last = runs[runs.length - 1]
      if (last && last.max + 1 === c.min && last.body === body) last.max = c.max
      else runs.push({ min: c.min, max: c.max, body })
    }
    if (!runs.length) return ''
    return `<${P}cols>${runs.map((c) => `<${P}col min="${c.min + 1}" max="${c.max + 1}"${c.body}/>`).join('')}</${P}cols>`
  }

  /** the changes what follows the rows of this sheet is written by (see `RefChange`), and the sheet's part */
  private followed(): [RefChange[], string, string] {
    const path = this.wb.sheets.find((s) => s.name === this.sheetName)?.path ?? ''
    return [this.wb.followLog.slice(this.wb.followSince.get(path) ?? 0), path, this.sheetName]
  }

  private headFix(head: string): string {
    const d = this.d
    const P = this.P
    let h = head
    if (d.dirtyCols || d.structural) {
      const re = new RegExp(`<${P}cols\\b[\\s\\S]*?<\\/${P}cols>|<${P}cols\\s*\\/>`)
      h = re.test(h) ? h.replace(re, () => this.colsXml()) : h + this.colsXml()
    }
    if (d.dirtyView || d.structural) {
      const { rows, cols, top = 0, left = 0 } = d.frozen
      const pane = rows || cols
        ? `<${P}pane${cols ? ` xSplit="${cols - left}"` : ''}${rows ? ` ySplit="${rows - top}"` : ''} topLeftCell="${colName(cols)}${rows + 1}" activePane="${rows && cols ? 'bottomRight' : rows ? 'bottomLeft' : 'topRight'}" state="frozen"/>`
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
          const was = frozen(old) ? panesRead(getAttr(old!, 'ySplit'), getAttr(old!, 'xSplit'), getAttr(view, 'topLeftCell')) : { rows: 0, cols: 0 }
          if (!samePanes(was, d.frozen)) {
            // (a selection that names a pane names one of the panes that were: with the panes changed it names none)
            const named = (c: RChild) => isNode(c) && local(c.q) === 'selection' && getAttr(c, 'pane') !== undefined && getAttr(c, 'pane') !== 'topLeft'
            const at = old ? view.c.indexOf(old) : 0
            // (a pane that is split, not frozen, goes only where a frozen one takes its place)
            if (old && (frozen(old) || pane)) view.c.splice(at, 1)
            view.c = view.c.filter((c) => !named(c))
            if (pane) view.c.splice(Math.min(at, view.c.length), 0, pane)
            // (where the view was scrolled to is the first row frozen: rows frozen from the sheet's start on are not seen
            // from there, and the rows above it could not be reached)
            if (pane) setAttr(view, 'topLeftCell', top || left ? `${colName(left)}${top + 1}` : undefined)
          }
          // (said first, wherever the file says it: where a view made here has it, below)
          setAttr(view, 'showGridLines', undefined)
          if (!d.gridLines) view.a = ` showGridLines="0"${view.a && !/^\s/.test(view.a) ? ' ' : ''}${view.a}`
          if (this.wb.sheets.find((s) => s.name === this.sheetName)?.hidden) setAttr(view, 'tabSelected', undefined)
          view.self = view.c.length === 0
          // views that say nothing any more (the pane that was frozen here is not, the grid lines show) are not
          // written, as they are not for a sheet that never had any: the sheet is what it shows, whichever file it
          // was read from
          const now = serialize(nodes)
          h = h.replace(m[0], () => (now === `<${P}sheetViews><${P}sheetView workbookViewId="0"/></${P}sheetViews>` ? '' : now))
        }
      } else if (pane || !d.gridLines) {
        // (written as a view read again from the file is: an empty one closes itself)
        const open = `<${P}sheetView${d.gridLines ? '' : ' showGridLines="0"'} workbookViewId="0"`
        const block = `<${P}sheetViews>${pane ? `${open}>${pane}</${P}sheetView>` : `${open}/>`}</${P}sheetViews>`
        const at = h.search(new RegExp(`<${P}(sheetFormatPr|cols)\\b`))
        h = at >= 0 ? h.slice(0, at) + block + h.slice(at) : h + block
      }
    }
    // (shown to its last row, see `SheetData.showFrom`)
    if (!d.zeroHeight) h = h.replace(new RegExp(`(<${P}sheetFormatPr\\b[^>]*?)\\s+zeroHeight\\s*=\\s*(?:"[^"]*"|'[^']*')`), '$1')
    // (a reader may go by it: what the sheet holds now. A sheet that says none gets none.)
    const dimension = new RegExp(`<${P}dimension\\b[^>]*?(?:/>|>\\s*</${P}dimension>)`)
    return h.replace(dimension, (was) => `<${P}dimension ref="${usedRange(d, /\sref="([^"]*)"/.exec(was)?.[1])}"/>`)
  }

  private tailFix(tail: string): string {
    const d = this.d
    // filters, links, validations, conditional formats: with the rows / columns that moved, the sheets that were renamed
    const source = tail
    tail = followTail(tail, ...this.followed(), this.places)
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
   * has it, whose elements the rules that were read keep, each where it was: in the sheet or in its extension list.
   * What was made here, and what an edit parted from a rule, goes into the sheet.
   */
  private validationsFix(tail: string, source: string): string {
    const find = (xml: string) => {
      const at = tailAfter(xml, 'sheetCalcPr|sheetProtection|protectedRanges|scenarios|autoFilter|sortState|dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting')
      return { at, text: /^\s*<([\w.-]+:)?dataValidations\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/\1dataValidations>)/.exec(xml.slice(at))?.[0] ?? '' }
    }
    const follow = (n: RChild[]) => followRest(n, ...this.followed())
    // (a rule's formulas as a file holds them: see `ruleForFile`)
    const tables = this.wb.tables.map((t) => t.name)
    const book = this.wb.formulaBook()
    const filed = (f: string | undefined) => (f === undefined ? undefined : ruleForFile(f, tables, book))
    let list = this.d.validations.map((v) => {
      const [f1, f2] = [filed(v.f1), filed(v.f2)]
      return f1 === v.f1 && f2 === v.f2 ? v : { ...v, ...(f1 !== undefined ? { f1 } : {}), ...(f2 !== undefined ? { f2 } : {}) }
    })
    // the extension list's: the `<ext>` that holds them, as the file has it and as it is now
    const EXT = /<((?:[\w.-]+:)?)ext\b[^>]*>\s*<((?:[\w.-]+:)?)dataValidations\b[^>]*>[\s\S]*?<\/\2dataValidations>\s*<\/\1ext>/
    const held = EXT.exec(source)?.[0]
    const there = EXT.exec(tail)
    if (held && there) {
      const places = new Set<number>()
      const own = list.filter((v) => v.n !== undefined && v.n >= IN_EXT && !places.has(v.n) && !!places.add(v.n))
      list = list.filter((v) => !own.includes(v))
      const nodes = parseRaw(held)
      const ext = rootEl(nodes)!
      const rules = kidOf(ext, 'dataValidations')!
      const written = validationsXml(own.map((v) => ({ ...v, n: v.n! - IN_EXT })), this.P, rules, follow)
      ext.c = ext.c.map((c) => (c === rules ? written : c))
      tail = tail.slice(0, there.index) + (written ? serialize(nodes) : '') + tail.slice(there.index + there[0].length)
      // (an extension list left with nothing is not one)
      tail = tail.replace(/<((?:[\w.-]+:)?)extLst>\s*<\/\1extLst>/, '')
    }
    const was = find(source).text
    const now = find(tail)
    const xml = validationsXml(list, this.P, was ? rootEl(parseRaw(was)) : undefined, follow)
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
      const m = /<([\w.-]+:)?sheetData(\s[^>]*?)?(\/?)>/.exec(s)
      if (!m) {
        if (final) throw unwritable()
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
        if (final) throw unwritable()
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
      // (a row that does not say its number is given it: rows written or taken out before it would move it)
      const numbered = (xml: string) => (m ? xml : `${rowOpen} r="${r + 1}"${xml.slice(rowOpen.length)}`)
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
      if (this.made.has(r)) throw unwritable()
      if (this.next < this.rows.length && this.rows[this.next] === r) {
        this.next++
        chunk += this.patchRow(numbered(s.slice(ro, end)), r)
      } else chunk += dropsBlank(this.d) && !self ? this.swept(numbered(s.slice(ro, end)), r) : numbered(s.slice(ro, end))
      i = end
    }
    if (final) throw unwritable()
    out.push(chunk)
    this.buf = s.slice(i)
    return out
  }

  private patchRow(xml: string, r: number): string {
    const nodes = parseRaw(xml)
    const row = rootEl(nodes)
    if (!row) return xml
    const P = prefixOf(row.q)
    setAttr(row, 'spans', undefined)
    if (this.d.dirtyRows.has(r)) {
      // (whatever order the file has them in; and a format taken back goes from a file that had it)
      for (const name of ['ht', 'customHeight', 'hidden', ...ROW_KEEP]) setAttr(row, name, undefined)
      for (const [name, value] of this.rowSaid(r)) setAttr(row, name, value)
    }
    if (this.d.rewrite.has(r)) {
      // its cells moved as wholes: every cell is written from the model, what else the row holds stays
      const cells = this.modelCols(r).map((c) => this.cell(r, c, P)).join('')
      row.c = row.c.filter((n) => !(isNode(n) && local(n.q) === 'c'))
      if (cells) row.c.unshift(cells)
      // (written as a row made here is, `newRow`: with an end tag also when it holds no cell)
      row.self = false
      return bare(row) && !this.listed(r) ? '' : serialize(nodes)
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
      // (nor a cell its place: one written or taken out before it would move it)
      if (!ref) setAttr(n, 'r', colName(c) + (r + 1))
      if (c <= prev) unordered = true
      prev = Math.max(prev, c)
      pos.set(c, i)
    })
    const replacements = new Map<number, RChild>()
    const inserts: { c: number; node: string }[] = []
    for (const c of cols) {
      const key = r * MAX_COL + c
      const at = pos.get(c)
      if (this.d.edited.has(key) || this.totals.has(key)) {
        const xml = this.cell(r, c, P)
        if (at !== undefined) replacements.set(at, xml)
        else if (xml) inserts.push({ c, node: xml })
      } else if (at !== undefined) {
        const cell = row.c[at] as RNode
        const f = kidOf(cell, 'f')
        if (f && this.fix.has(key)) {
          f.a = ''
          f.c = [escText(xText(this.fix.get(key)!))]
          f.self = false
        }
        // (not over a plain cell that holds the value already: a formula typed here and taken back, to put a
        // collaborator's edit before it, was computed meanwhile, and the cell is the file's again, its bytes too)
        const e = this.valued.has(key) ? getEntry(this.d, r, c) : null
        if (e && (f || this.d.formulas.has(key) || !holdsValue(cell, e, this.wb))) revalue(cell, e, P, this.wb)
      } else if (this.valued.has(key)) {
        // a cell an array formula fills that the file did not have
        const xml = this.cell(r, c, P)
        if (xml) inserts.push({ c, node: xml })
      }
    }
    if (dropsBlank(this.d)) {
      for (const [c, i] of pos) {
        const cell = row.c[i]
        if (!replacements.has(i) && isNode(cell) && !cell.c.some((x) => isNode(x) || x.trim()) && this.saysNothing(r, c, getAttr(cell, 's'))) replacements.set(i, '')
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
      return bare(row) && !this.listed(r) ? '' : serialize(nodes)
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
    return bare(row) && !this.listed(r) ? '' : serialize(nodes)
  }
}

const unwritable = () => new Error('The sheet could not be written: its rows are not as a worksheet has them. Nothing was saved.')

/**
 * Whether the empty cells of the file that say nothing (`d.blank`) are left out when the sheet is written. A row or a
 * column given a format shows it there, as an empty place does; left in the file such a cell would say that it has none.
 * All of the sheet's go together, once its rows or columns say something else: then the file is the same whether it was
 * read before or after that.
 */
const dropsBlank = (d: SheetData): boolean => !!d.blank && (d.structural || d.dirtyCols || d.dirtyRows.size > 0)

/**
 * The cells the sheet holds, as `<dimension>` names them. Of a sheet read by pages, not all of them in memory, what
 * the file said (`was`) together with what was written since: it never shrinks.
 */
function usedRange(d: SheetData, was: string | undefined): string {
  let [r0, c0, r1, c1] = [Infinity, Infinity, -1, -1]
  const holds = (r: number, c: number) => {
    if (r < r0) r0 = r
    if (r > r1) r1 = r
    if (c < c0) c0 = c
    if (c > c1) c1 = c
  }
  if (d.pages) {
    const old = was ? parseRange(was) : undefined
    if (old) holds(old.r0, old.c0), holds(old.r1, old.c1)
    for (const key of d.edited) holds(Math.floor(key / MAX_COL), key % MAX_COL)
    if (d.structural) holds(0, 0), holds(Math.max(0, d.maxRow), Math.max(0, d.maxCol))
  } else {
    if (d.blank && !dropsBlank(d)) holds(d.blank.r0, d.blank.c0), holds(d.blank.r1, d.blank.c1)
    for (let r = 0; r < d.rows.length; r++) {
      const row = d.rows[r]
      if (!row) continue
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        if (row[k + 1] !== T_EMPTY || row[k + 3] || d.formulas.has(r * MAX_COL + c)) holds(r, c)
      }
    }
  }
  if (r1 < 0) return 'A1'
  const from = colName(c0) + (r0 + 1)
  const to = colName(c1) + (r1 + 1)
  return from === to ? from : `${from}:${to}`
}

/**
 * A row that holds nothing and says nothing (its last cell went, it has no height, no format of its own): it is not
 * written, as a row the file never had is not (`newRow`). The sheet is then what its cells are, whichever file it
 * was read from: one that had the row with a cell in it, or one that had no such row. (A row that does not say its
 * number stays: the rows after it may count from it.)
 */
const bare = (row: RNode) => row.c.every((c) => !isNode(c) && !c.trim()) && /^\s*r="\d+"\s*$/.test(row.a)

const localName = (q: string) => q.slice(q.indexOf(':') + 1)
