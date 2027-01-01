/** Core value / reference / provider types of the formula engine. */
import type { Cells } from './kept'
import type { Ast } from './parser'

export type ErrorCode = '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#N/A' | '#NUM!' | '#NULL!' | '#SPILL!' | '#CALC!'

/** ERROR.TYPE order (1-based). */
export const ERROR_CODES: readonly ErrorCode[] = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']

/** the errors of dynamic arrays, which ERROR.TYPE numbers apart from the seven above */
export const ERROR_TYPE_EXTRA: Readonly<Record<string, number>> = { '#SPILL!': 9, '#CALC!': 14 }

export class FormulaError {
  constructor(readonly code: ErrorCode) {}
  toString(): string {
    return this.code
  }
}

/** null = empty cell */
export type Value = number | string | boolean | FormulaError | null

/** 0-based cell reference. */
export interface CellRef {
  sheet?: string
  r: number
  c: number
  absR: boolean
  absC: boolean
}

/** 0-based inclusive range. Whole column A:A => r0=0, r1=MAX_ROW; whole row 1:1 => c0=0, c1=MAX_COL. */
export interface RangeRef {
  sheet?: string
  r0: number
  c0: number
  r1: number
  c1: number
}

export interface CellProvider {
  /** value of a cell; formula cells return their current computed value */
  value(sheet: string | undefined, r: number, c: number): Value
  /**
   * The cells of a block, row by row: what `value` gives for each, read faster than one by one (optional). A cell
   * without anything is null.
   */
  read?(sheet: string | undefined, r0: number, c0: number, r1: number, c1: number, cb: (v: Value, i: number, j: number) => void): void
  /**
   * The cells of a block as rows of values, when the provider keeps them (optional): a table every row of a sheet
   * looks up is read once, not once per row. What it gives is shared: never changed in place. `whole`: the caller
   * takes all of it (a table looked up in), which is worth keeping however wide it is.
   */
  block?(sheet: string | undefined, r0: number, c0: number, r1: number, c1: number, whole?: boolean): Value[][] | undefined
  /**
   * The cells of a range that shares its first row and columns with others of other lengths (`SUM(A$1:A7)` filled
   * down), read and kept once for all of them (optional): at least the rows asked for.
   */
  running?(sheet: string | undefined, r0: number, c0: number, r1: number, c1: number): Cells | undefined
  /** the formula asks for the values of a range a function of it did not get to (optional) */
  ask?(sheet: string | undefined, r0: number, c0: number, r1: number, c1: number): void
  /** used extent of a sheet, to clip whole-row/column ranges (optional) */
  bounds?(sheet: string | undefined): { rows: number; cols: number }
  /** sheet exists? (unknown sheet -> #REF!) optional */
  hasSheet?(name: string): boolean
  date1904?: boolean
  /** a character of two UTF-16 units (most emoji) is one to LEN, LEFT, RIGHT, MID, REPLACE, FIND and SEARCH, not two: see `readCompatVersion` */
  wholePairs?: boolean
  /** the order of the workbook for the dates in texts that nothing in the formula says the order of (`05/12/2026`): the day first */
  dayFirst?: boolean
  now?(): Date
  /** the names of the sheets, in the order of the workbook (SHEET, SHEETS, 3-D references `First:Last!A1`) */
  sheetNames?(): string[]
  /** the formula of a cell, without its `=` (FORMULATEXT, ISFORMULA); undefined when it holds none */
  formula?(sheet: string | undefined, r: number, c: number): string | undefined
  /** the formula of a cell, parsed, and whether it is read in the older way (`EvalContext.legacy`): that of a criterion of DSUM */
  parsed?(sheet: string | undefined, r: number, c: number): { ast: Ast; legacy: boolean } | undefined
  /** the records that a list and its criteria gave DSUM and the like, by the places of both, as long as no cell of them changes; undefined when that is not known */
  chosen?(): Map<string, Value[][]> | undefined
  /** a protected sheet hides the formula of the cell */
  formulaHidden?(sheet: string | undefined, r: number, c: number): boolean
  /**
   * A defined name: what it stands for, parsed. `sheet` is where the formula using it is (a name local to that sheet
   * comes before one of the workbook); a name written `Sheet!Name` is asked with that sheet and `local`. `r`, `c`: the
   * formula's cell, which the relative parts of the definition move with.
   */
  name?(name: string, sheet: string | undefined, local?: boolean, r?: number, c?: number): Ast | undefined
  /**
   * Whether a name the engine finds no definition of for a formula on `sheet` may still have one: declared but not
   * read, or lost or never read by the program that wrote the file (macros, a converted file).
   */
  elsewhere?(name: string, sheet?: string): boolean
  /**
   * Whether the values of these cells of a sheet of another workbook (`[1]Sheet1`) are known: the file keeps those of
   * its last reading. `value`, `read` and `bounds` then give them.
   */
  external?(sheet: string, r0: number, c0: number, r1: number, c1: number): boolean
  /** a table by its name; without a name, the table holding the cell (structured references `[@Col]`) */
  table?(name: string | undefined, sheet: string | undefined, r: number, c: number): TableInfo | undefined
  /** whether a row is hidden (SUBTOTAL, AGGREGATE); `filtered`: by a filter, not by hand */
  rowHidden?(sheet: string | undefined, r: number, filtered: boolean): boolean
  /** what CELL() tells of a cell besides its value */
  cellInfo?(sheet: string | undefined, r: number, c: number): CellInfo | undefined
  /** the last cell a dynamic array formula in the cell fills (`A1#`); undefined when the cell holds none that spills */
  spill?(sheet: string | undefined, r: number, c: number): { r1: number; c1: number } | undefined
  /** the pivot table a cell is in (GETPIVOTDATA) */
  pivot?(sheet: string | undefined, r: number, c: number): PivotInfo | undefined
  /** the cell holds a SUBTOTAL / AGGREGATE formula (those skip one another) */
  isSubtotal?(sheet: string | undefined, r: number, c: number): boolean
}

/** a table (a list with a header row), for structured references */
export interface TableInfo {
  name: string
  sheet: string
  /** all of it, header and totals rows included (0-based, inclusive) */
  r0: number
  c0: number
  r1: number
  c1: number
  /** rows of headers (0 or 1) and of totals (0 or 1) */
  headers: number
  totals: number
  /** the names of its columns, left to right */
  columns: string[]
  /** the cells of its filter (the first row is the header row), where its part has one */
  filter?: { r0: number; c0: number; r1: number; c1: number }
  /** the table style it is drawn with, and what of it is switched on (`<tableStyleInfo>`) */
  look?: { name: string; firstColumn: boolean; lastColumn: boolean; rowStripes: boolean; columnStripes: boolean }
  /** the part that describes it */
  part?: string
  /** its rows and columns come from a query or from XML */
  bound?: boolean
}

/** a row or a column of the values of a pivot table: the members it is of (one per field, outermost first; none for the grand total) */
export interface PivotLine {
  /** `data`, a subtotal (`default`, `sum`…) or `grand` */
  type: string
  /** the data field it shows, when the data fields are on its axis */
  data: number
  items: Value[]
  /** how many of `items` are those of the line before, and are not named again in its cells (none: 0) */
  repeat?: number
}

/** a pivot table as the file shows it, for GETPIVOTDATA */
export interface PivotInfo {
  sheet: string
  /** its cells (0-based, inclusive), and where the values start in them */
  r0: number
  c0: number
  r1: number
  c1: number
  firstDataRow: number
  firstDataCol: number
  /** the names of the fields on its rows and columns, outermost first ('' where the data fields stand) */
  rowFields: string[]
  colFields: string[]
  /** the column of the labels of each field on its rows, from its first: fields in compact form share one */
  rowCols: number[]
  /** the values it shows: the name shown ("Sum of Sales") and the field summed ("Sales") */
  dataFields: { name: string; field: string }[]
  rows: PivotLine[]
  cols: PivotLine[]
}

export interface CellInfo {
  /** number format code */
  format?: string
  /** column width in characters */
  width?: number
  /** horizontal alignment: left, center, right, fill */
  align?: string
  locked?: boolean
  /** the name of the file */
  filename?: string
}

export interface EvalContext {
  provider: CellProvider
  /** sheet the formula lives on (unqualified refs resolve here) */
  sheet?: string
  /** 0-based position of the formula cell */
  r: number
  c: number
  /**
   * A function the engine does not have, or a name whose answer may be had elsewhere (`CellProvider.elsewhere`), stops
   * the evaluation with an `UnsupportedFormula` thrown (the caller keeps the value it has), where it otherwise evaluates
   * to #NAME?. A `_xludf.` function and a name the workbook does not have are #NAME? either way, as in Excel.
   */
  strict?: boolean
  /** the formula's text: that it writes a function as `_xludf.` the parsed formula does not say */
  written?: string
  /** set by the evaluation: the codes of the errors it gave for what it does not have or know */
  missed?: Set<string>
  /**
   * A formula of a file that is not marked as an array formula: Excel reads it in its older way, where a range that
   * meets a place for one value gives the one of the formula's own row or column, and an array its first, except
   * in an argument that works on arrays by itself (SUMPRODUCT, the arrays LOOKUP searches…).
   */
  legacy?: boolean
}

/**
 * Thrown through an evaluation, by the provider or the evaluator, to stop it: never turned into a value (no function
 * catches it, `evaluate` lets it out).
 */
export class EvalSignal extends Error {}

/** the formula uses what the engine cannot compute: a function it does not have, a defined name */
export class UnsupportedFormula extends EvalSignal {}

export const MAX_ROW = 1048575
/**
 * Last row a formula may name: a sheet read from a large text file has rows past Excel's last (the evaluator takes a
 * reference there for a name unless the sheet has that row).
 */
export const MAX_REF_ROW = 268435455
export const MAX_COL = 16383

/**
 * Whether a range is whole columns (`A:A`, which `A1:A1048576` is too, as in Excel), and so runs on to the end of a
 * sheet read from a text file longer than Excel's. A range that merely ends at or past row 1,048,576 is not.
 */
export const wholeColumns = (g: { r0: number; r1: number }): boolean => g.r0 === 0 && g.r1 === MAX_ROW

export const ERR = {
  DIV0: new FormulaError('#DIV/0!'),
  VALUE: new FormulaError('#VALUE!'),
  REF: new FormulaError('#REF!'),
  NAME: new FormulaError('#NAME?'),
  NA: new FormulaError('#N/A'),
  NUM: new FormulaError('#NUM!'),
  NULL: new FormulaError('#NULL!'),
  SPILL: new FormulaError('#SPILL!'),
  CALC: new FormulaError('#CALC!'),
} as const
