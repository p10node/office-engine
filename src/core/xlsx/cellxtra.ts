/**
 * What a cell of a file holds that the model has no place for, and that a cell written again from the model must not
 * lose: the metadata of a rich value (`vm`: a picture in a cell, a linked data type), the runs and the phonetic
 * guides of an inline string, a what-if data table (`<f t="dataTable">`), and the flags of a formula that ask to be
 * computed on every pass (`ca`, `aca`, `bx`). They are read with the cell (`SheetHandler`) and written back with it
 * (`cellXml`), for the cells that were not given another value. So is, of a text file, the decimal mark of a number
 * that is not the one of the file (`FormReader`).
 */
import { escAttr } from '../raw'
import { shiftSqref, type Shift } from './follow'

/** what a cell of a file holds besides its value, format and formula (see the file's comment) */
export interface CellXtra {
  /** the cell as it was read: the value (type, value) all of the below belongs to */
  t: number
  v: unknown
  /** attributes of `<c>` that go with the value: ` vm="1"`, ` ph="1"` */
  c?: string
  /** the content of `<is>` (runs, phonetic guides) with element names without a prefix; only for an inline string */
  is?: string
  /** attributes of `<f>` the model does not have: ` ca="1"`, ` aca="1"`, ` bx="1"` */
  f?: string
  /** the attributes of `<f t="dataTable" …/>`: the cell is a what-if data table, its formula has no text */
  dt?: Record<string, string>
  /** the decimal mark the number has in the text file, where the file's own is the other one: a CSV is written with it */
  mark?: '.' | ','
}

/** the extras by cell key, which knows where the data tables among them are: asked at every edit */
export class XtraMap extends Map<number, CellXtra> {
  // (no initializer: a map made from entries sets them before the fields are there)
  declare tables?: Set<number>
  override set(key: number, x: CellXtra): this {
    if (x.dt) (this.tables ??= new Set()).add(key)
    else this.tables?.delete(key)
    return super.set(key, x)
  }
  override delete(key: number): boolean {
    this.tables?.delete(key)
    return super.delete(key)
  }
  override clear(): void {
    this.tables?.clear()
    super.clear()
  }
}

/** the extras that are data tables, by cell key */
export function* dataTables(map: Map<number, CellXtra>): Generator<[number, CellXtra]> {
  for (const key of (map as XtraMap).tables ?? []) yield [key, map.get(key)!]
}

/** attributes of `<c>` kept with the value: the metadata record of a rich value, and whether the phonetic guides show */
export const CELL_KEEP = ['vm', 'ph']
/** attributes of `<f>` kept: always calculated (also arrays, and the formula that names a value in a macro sheet) */
export const FORMULA_KEEP = ['ca', 'aca', 'bx']

/**
 * The attributes of a formula that is no formula here: a value in a totals row, where Excel takes no plain value, is
 * written as the formula that gives it (`<f ca="0">32</f>`, see `fitTotals`), and read back as the value. They say the
 * default, which no program writes: a `=32` typed here or by Excel has none, and stays a formula.
 */
export const VALUE_FORMULA = ' ca="0"'

/**
 * The formula that gives the number `n`. A cell holds numbers no formula may say, and a file with one that does is no
 * file Excel opens: those above 9.99999999999999E+307, and those below 2.2250738585072014E-308. They are said by a number
 * between and a power of two, which gives them to the last digit here. (Excel has nothing below: it shows 0 for them, as
 * it does for such a value.)
 */
export function numberFormula(n: number): string {
  const size = Math.abs(n)
  if (size > 9.99999999999999e307) return `${n / 16}*16`
  if (size && size < 2.2250738585072014e-308) return `${n * 2 ** 60}/${2 ** 60}`
  return String(n)
}

/** whether a formula with `VALUE_FORMULA` gives the value beside it in the file (`t`: the type of the cell), as `cellXml` writes one */
export function givesValue(formula: string, t: string, v: string): boolean {
  if (t === '' || t === 'n') return formula === numberFormula(Number(v))
  if (t === 'b') return (formula === 'TRUE' && v === '1') || (formula === 'FALSE' && v === '0')
  if (t === 'd') return v !== '' && (formula === '#VALUE!' || formula === String(Number(formula)))
  return t === 'e' && formula === v
}

/** the attributes `names` of `a` as written: ` vm="1"` */
export function attrsOf(a: Record<string, string>, names: string[]): string {
  let out = ''
  for (const n of names) if (a[n] !== undefined) out += ` ${n}="${escAttr(a[n])}"`
  return out
}

/** the extras of the cell, when its value is the one they were read with (a value that was replaced keeps none of what described the old one) */
export function xtraOf(map: Map<number, CellXtra>, key: number, t: number, v: unknown): CellXtra | undefined {
  const x = map.get(key)
  return x && x.t === t && x.v === v ? x : undefined
}

/** the content of `<is>` as the file had it, in the prefix of the sheet it is written to */
export function isXml(raw: string, P: string): string {
  return P ? raw.replace(/<(\/?)(?=[A-Za-z])/g, `<$1${P}`) : raw
}

/**
 * `<f t="dataTable" …/>` of a cell, where the rows / columns that moved since the file was read (`shifts`) put it: the
 * cells of the table (`ref`) and its input cells (`r1`, `r2`) follow them. An input cell that was deleted is said so
 * (`del1`, `del2`), as Excel does: the table is still one. '' when all of its cells were deleted.
 */
export function dataTableXml(dt: Record<string, string>, shifts: Shift[], P: string): string {
  let attrs = ''
  for (const [k, v] of Object.entries(dt)) {
    let value = v
    if (shifts.length && (k === 'ref' || k === 'r1' || k === 'r2')) {
      const moved = shiftSqref(v, shifts)
      if (moved !== null) value = moved
      else if (k === 'ref') return ''
      else if (!(`del${k[1]}` in dt)) attrs += ` del${k[1]}="1"`
    }
    attrs += ` ${k}="${escAttr(value)}"`
  }
  return `<${P}f${attrs}/>`
}

/** a piece of the content of `<is>` as the reader meets it, for `SheetHandler`: an element's start tag */
export function openTag(name: string, a: Record<string, string>, self = false): string {
  let attrs = ''
  // (the reader drops the prefix of an attribute: the only one `<t>` has is `xml:space`)
  for (const k in a) attrs += ` ${k === 'space' ? 'xml:space' : k}="${escAttr(a[k])}"`
  return `<${name}${attrs}${self ? '/' : ''}>`
}
