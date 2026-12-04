/**
 * The data validations of a sheet (`<dataValidations>`): the rules a file gives its cells for what may be typed in
 * them. All are kept as read, follow their cells and are written back. A list (`type="list"`) is understood: its
 * values are offered at the cell and, when its error alert says to stop, a value outside it is refused when typed.
 * The other kinds (whole numbers, dates, text lengths, custom formulas) are not enforced.
 */
import { el, escAttr, escText, getAttr, kidOf, kidsOf, prefixOf, serialize, setAttr, textContent, type RChild, type RNode } from '../raw'
import { shiftSqref, type Shift } from './follow'
import { shiftFormula, stripFunctionPrefixes, translateFormula } from './formula'
import type { CellValidation, Range } from './types'
import { colName, MAX_COL, MAX_ROWS, parseRef } from './workbook'

/** a `<dataValidation>` of a sheet */
export interface DataValidation {
  /** the cells it is on, where they are now */
  ranges: Range[]
  /** its attributes as read (`sqref` apart): the kind, the operator, the messages, what its alert does */
  a: Record<string, string>
  /** its formulas (no "="), as they read for the first cell of its first range: the others read them moved by as much */
  f1?: string
  f2?: string
  /** its place among the `<dataValidation>` of the file (none: it was made here) */
  n?: number
}

/** validations of a sheet past which the rest are not read (Excel keeps 65,534 at most) */
export const MAX_VALIDATIONS = 100_000
/** what is said of a value a list refuses when the file has no message of its own (the view says it in its language) */
export const LIST_REFUSED = 'This cell takes a value of its list only.'
/** characters the typed values of a list take at most, commas included (Excel's limit for the formula of a validation) */
export const LIST_TEXT_MAX = 255

const CELLS = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/
const on = (v: string | undefined) => v === '1' || v === 'true'

/** the ranges of a `sqref` (`A1 B2:C9`) that are cells of a sheet */
export function parseSqref(text: string): Range[] {
  const out: Range[] = []
  for (const part of text.trim().split(/\s+/)) {
    const m = CELLS.exec(part)
    if (!m) continue
    const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
    const [r1, c1] = m[3] ? parseRef(`${m[3].toUpperCase()}${m[4]}`) : [r0, c0]
    if (r0 < 0 || c0 < 0 || r1 < r0 || c1 < c0 || r1 >= MAX_ROWS || c1 >= MAX_COL) continue
    out.push({ r0, c0, r1, c1 })
  }
  return out
}

export function sqrefOf(ranges: Range[]): string {
  return ranges
    .map((g) => {
      const a = `${colName(g.c0)}${g.r0 + 1}`
      const b = `${colName(g.c1)}${g.r1 + 1}`
      return a === b ? a : `${a}:${b}`
    })
    .join(' ')
}

/** the validation cell (r, c) is under */
export function validationAt(list: DataValidation[], r: number, c: number): DataValidation | undefined {
  for (const v of list) for (const g of v.ranges) if (r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1) return v
  return undefined
}

/** a list (`type="list"`) refuses the values outside it: its error alert is on, and of the kind that stops */
export const stops = (v: DataValidation) => v.a.type === 'list' && on(v.a.showErrorMessage) && (v.a.errorStyle ?? 'stop') === 'stop'

/** the values a list has typed in its rule (`"a,b,c"`); undefined when its formula names the cells that hold them */
export function literalList(f: string | undefined): string[] | undefined {
  if (!f || f.length < 2 || f[0] !== '"' || f[f.length - 1] !== '"') return undefined
  const inner = f.slice(1, -1)
  // (a quote that is not doubled ends the text: this is a formula of several, not a list)
  if (inner.replace(/""/g, '').includes('"')) return undefined
  return inner
    .replace(/""/g, '"')
    .split(',')
    .map((s) => s.trim())
    .filter((s) => s !== '')
}

/** the formula of a list of typed values; throws when they cannot be one */
export function listFormula(values: string[]): string {
  const vals = values.map((v) => v.trim()).filter((v) => v !== '')
  if (!vals.length) throw new Error('A list needs at least one value.')
  if (vals.some((v) => v.includes(','))) throw new Error('A value of a list cannot hold a comma. Put the values in cells and give the list their range.')
  const text = vals.join(',')
  if (text.length > LIST_TEXT_MAX) throw new Error(`The values of a list take ${LIST_TEXT_MAX} characters at most, commas included. Put the values in cells and give the list their range.`)
  return `"${text.replace(/"/g, '""')}"`
}

/** the formula of a validation as cell (r, c) reads it: moved from the first cell of the first range by as much as the cell is */
export function formulaFor(v: DataValidation, f: string, r: number, c: number): string {
  const g = v.ranges[0]
  return g && (r !== g.r0 || c !== g.c0) ? translateFormula(f, r - g.r0, c - g.c0) : f
}

/** what the view is told of the validation of a cell */
export function cellValidation(v: DataValidation, r: number, c: number): CellValidation {
  const type = v.a.type ?? 'none'
  if (type !== 'list') return { type }
  const values = literalList(v.f1)
  return { type, dropdown: !on(v.a.showDropDown), ...(values ? { values } : v.f1 ? { source: stripFunctionPrefixes(formulaFor(v, v.f1, r, c)) } : {}), strict: stops(v) }
}

/** the validations with their formulas rewritten by `fn`; one it leaves as it was is the same object */
export function mapValidations(list: DataValidation[], fn: (f: string) => string): DataValidation[] {
  return list.map((v) => {
    const f1 = v.f1 === undefined ? undefined : fn(v.f1)
    const f2 = v.f2 === undefined ? undefined : fn(v.f2)
    return f1 === v.f1 && f2 === v.f2 ? v : { ...v, ...(f1 !== undefined && { f1 }), ...(f2 !== undefined && { f2 }) }
  })
}

/** a validation on other cells than it was: its formulas read for its first cell, with another one they are written for that one */
function placed(v: DataValidation, ranges: Range[]): DataValidation {
  const dr = ranges[0].r0 - v.ranges[0].r0
  const dc = ranges[0].c0 - v.ranges[0].c0
  const next = { ...v, ranges }
  return dr || dc ? mapValidations([next], (f) => translateFormula(f, dr, dc))[0] : next
}

const meet = (g: Range, range: Range) => g.r1 >= range.r0 && g.r0 <= range.r1 && g.c1 >= range.c0 && g.c0 <= range.c1

/** the validations after rows / columns moved: each on the cells it has left (none: it is gone), its formulas reading the cells where they are */
export function shiftValidations(list: DataValidation[], sheetName: string, s: Shift): DataValidation[] {
  const gone: Range | undefined =
    s.delta >= 0 ? undefined : s.axis === 'row' ? { r0: s.at, c0: 0, r1: s.at - s.delta - 1, c1: MAX_COL - 1 } : { r0: 0, c0: s.at, r1: MAX_ROWS - 1, c1: s.at - s.delta - 1 }
  const out: DataValidation[] = []
  for (const v of list) {
    const sqref = shiftSqref(sqrefOf(v.ranges), [s])
    const ranges = sqref ? parseSqref(sqref) : []
    if (!ranges.length) continue
    // (its first cell deleted, its formulas are those of the first one left)
    const from = gone ? (withoutRange([v], gone)[0] ?? v) : v
    out.push({ ...mapValidations([from], (f) => shiftFormula(f, { sheet: sheetName, formulaSheet: sheetName, ...s }))[0], ranges })
  }
  return out
}

/** the validations without the cells of `range`: one left without cells is gone */
export function withoutRange(list: DataValidation[], range: Range): DataValidation[] {
  return list.flatMap((v) => {
    if (!v.ranges.some((g) => meet(g, range))) return [v]
    const ranges: Range[] = []
    for (const g of v.ranges) {
      if (!meet(g, range)) {
        ranges.push(g)
        continue
      }
      // what is above, left, right, under
      const r0 = Math.max(g.r0, range.r0)
      const r1 = Math.min(g.r1, range.r1)
      if (g.r0 < range.r0) ranges.push({ r0: g.r0, c0: g.c0, r1: range.r0 - 1, c1: g.c1 })
      if (g.c0 < range.c0) ranges.push({ r0, c0: g.c0, r1, c1: range.c0 - 1 })
      if (g.c1 > range.c1) ranges.push({ r0, c0: range.c1 + 1, r1, c1: g.c1 })
      if (g.r1 > range.r1) ranges.push({ r0: range.r1 + 1, c0: g.c0, r1: g.r1, c1: g.c1 })
    }
    return ranges.length ? [placed(v, ranges)] : []
  })
}

/** the validations on the cells of `range` only */
export function withinRange(list: DataValidation[], range: Range): DataValidation[] {
  return list.flatMap((v) => {
    const ranges = v.ranges
      .filter((g) => meet(g, range))
      .map((g) => ({ r0: Math.max(g.r0, range.r0), c0: Math.max(g.c0, range.c0), r1: Math.min(g.r1, range.r1), c1: Math.min(g.c1, range.c1) }))
    return ranges.length ? [placed(v, ranges)] : []
  })
}

/** (a line break in an attribute is kept only as a character reference: Excel writes the lines of a message so) */
const attr = (s: string) => escAttr(s).replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;')

/** the attributes a `<dataValidation>` has in the schema (`sqref` apart): what else the file gave it stays on its own element only */
const KNOWN = new Set(['type', 'errorStyle', 'imeMode', 'operator', 'allowBlank', 'showDropDown', 'showInputMessage', 'showErrorMessage', 'errorTitle', 'error', 'promptTitle', 'prompt'])

/** a `<dataValidation>` as the model has it */
function ruleXml(v: DataValidation, P: string): string {
  const a = Object.entries(v.a)
    .map(([k, x]) => (KNOWN.has(k) ? ` ${k}="${attr(x)}"` : ''))
    .join('')
  const f = (v.f1 !== undefined ? `<${P}formula1>${escText(v.f1)}</${P}formula1>` : '') + (v.f2 !== undefined ? `<${P}formula2>${escText(v.f2)}</${P}formula2>` : '')
  return `<${P}dataValidation${a} sqref="${sqrefOf(v.ranges)}"${f ? `>${f}</${P}dataValidation>` : '/>'}`
}

/**
 * `<dataValidations>` as the model has them ('' without any). `had`: the element of the file. A rule read from it is
 * written as its own element, on the cells and with the formulas it has now: what else the file says in it stays.
 * One that was not read stays too, moved by `follow`.
 */
export function validationsXml(list: DataValidation[], P: string, had?: RNode, follow: (nodes: RChild[]) => RChild[] = (n) => n): string {
  if (had) P = prefixOf(had.q)
  const own = kidsOf(had, 'dataValidation')
  // (the reader left those without cells it knows, and those past its limit: they are not the model's to take away)
  let read = 0
  const left = own.filter((n) => !parseSqref(getAttr(n, 'sqref') ?? '').length || ++read > MAX_VALIDATIONS)
  const items: string[] = []
  // (one parted in two by an edit: the second has no identity of its own in the file)
  const taken = new Set<number>()
  for (const v of list) {
    const node = v.n === undefined || taken.has(v.n) ? undefined : own[v.n]
    if (!node) {
      items.push(ruleXml(v, P))
      continue
    }
    taken.add(v.n!)
    const sqref = sqrefOf(v.ranges)
    if (sqrefOf(parseSqref(getAttr(node, 'sqref') ?? '')) !== sqref) setAttr(node, 'sqref', sqref)
    for (const [name, f] of [['formula1', v.f1], ['formula2', v.f2]] as const) {
      const at = kidOf(node, name)
      if (at && f !== undefined && textContent(at) !== f) at.c = [escText(f)]
    }
    items.push(serialize([node]))
  }
  for (const n of follow(left)) items.push(serialize([n]))
  if (!items.length) return ''
  const open = had ? had : el(P + 'dataValidations', {})
  setAttr(open, 'count', String(items.length))
  open.c = items
  open.self = false
  return serialize([open])
}
