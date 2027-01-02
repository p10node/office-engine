/**
 * Conditional formats as they are shown (they are never changed here; `follow.ts` moves them and writes them back).
 *
 * The rules of a sheet are read from what follows its rows as it is now, after the changes made, so what shows is what
 * is saved. They are evaluated for the cells of a block asked for, never ahead. What a rule needs of its whole range
 * (smallest, largest, average, how often a value is in it) is found once and kept until a cell of the range's columns
 * is written (`SheetData.written`). A rule that cannot be read is left out, the others show.
 */
import { customIndexed, sheetColor } from '../color'
import type { Theme } from '../theme'
import { kid, kids, onOff, parseXml, type XEl } from '../xml'
import { isNode, local, serialize, type RChild } from '../raw'
import { dict } from '../dict'
import { INTERSECT } from './formula/parser'
import { SIDE_BIT, type Side } from './borders'
import { Area, originOf, within } from './cond-area'
import { isPattern, Texts, textKey } from './cond-count'
import { ICON_SETS } from './cond-icons'
import { getDate1904, hasOrder, isoToSerial, setDate1904, setDayFirst } from './formula/dates'
import { compare, compareNumbers, hasLike, numEq, parseNumberText } from './formula/values'
import { ANY_NAME, FormulaError, namesIn, parseFormula, parseStructured, references, translator, type Ast, type Value } from './formula'
import { formatText, formatValue, type ShownSigns } from './numfmt'
import { borderCss, fillCss } from './styles'
import { parseSqref } from './validation'
import { sheetTail, tailNow, type TailOf } from './follow'
import type { CellCss, CondBar, CondLook, CondRun, Range, RowOut } from './types'
import { MAX_COL, stylesPartOf, T_BOOL, T_DATE, T_ERR, T_NUM, T_SST, T_STR, type SheetData, type XlsxWorkbook } from './workbook'

/** columns past the last one a sheet uses that are still looked at for a rule whose formula reads differently in each */
export const EMPTY_COLS = 256

const SIDES = Object.keys(SIDE_BIT) as Side[]

// ---------------------------------------------------------------- reading

/** a differential format (`<dxf>`): what it says, and nothing about what it does not */
export interface Dxf {
  b?: boolean
  i?: boolean
  u?: boolean
  strike?: boolean
  color?: string
  background?: string
  borders?: CellCss
  numFmt?: string
}

type ColorOf = (el: XEl | undefined) => string | undefined

export function readDxf(el: XEl, col: ColorOf): Dxf {
  const out: Dxf = {}
  const font = kid(el, 'font')
  if (font) {
    const flag = (name: string) => (kid(font, name) ? onOff(kid(font, name)) : undefined)
    out.b = flag('b')
    out.i = flag('i')
    out.strike = flag('strike')
    const u = kid(font, 'u')
    if (u) out.u = u.a.val !== 'none'
    out.color = col(kid(font, 'color'))
  }
  const fill = kid(el, 'fill')
  // ("No Color" takes the fill of the cell away, which a format that says nothing of the fill leaves)
  if (fill) out.background = kid(fill, 'patternFill')?.a.patternType === 'none' ? 'transparent' : fillCss(fill, col, true)
  const border = kid(el, 'border')
  if (border) out.borders = borderCss(border, col)
  out.numFmt = kid(el, 'numFmt')?.a.formatCode
  return out
}

/** A formula of a rule: written for the corner of the rule's cells (`originOf`), and read relative to it by each of them (`translateRule`). */
class Formula {
  private shift: (dr: number, dc: number) => string
  private asts = new Map<string, Ast | null>()
  private free?: { names: XlsxWorkbook['names']; yes: boolean }
  readonly ast: Ast

  constructor(private text: string) {
    this.ast = parseFormula(text, undefined, ANY_NAME)
    this.shift = translator(text, true)
  }

  /** gives the same for every column of a row: what it gives for one empty cell is what it gives for those beside it */
  sameAcross(names: XlsxWorkbook['names']): boolean {
    if (this.free?.names !== names) this.free = { names, yes: columnFree(this.ast, names) }
    return this.free.yes
  }

  at(dr: number, dc: number): Ast | null {
    const text = dr || dc ? this.shift(dr, dc) : this.text
    let a = this.asts.get(text)
    if (a === undefined) {
      try {
        a = parseFormula(text, undefined, ANY_NAME)
      } catch {
        a = null
      }
      if (this.asts.size > 4096) this.asts.clear()
      this.asts.set(text, a)
    }
    return a
  }
}

/** the arguments of these functions that are read as ranges, whole: elsewhere a row of cells may stand for the one of the formula's column */
const RANGE_ARGS: Record<string, (i: number) => boolean> = dict({
  ...Object.fromEntries(['SUM', 'COUNT', 'COUNTA', 'COUNTBLANK', 'AVERAGE', 'MIN', 'MAX', 'MEDIAN', 'PRODUCT', 'AND', 'OR', 'STDEV', 'SUMPRODUCT', 'ROWS', 'COLUMNS'].map((f) => [f, () => true])),
  COUNTIF: (i: number) => i === 0,
  COUNTIFS: (i: number) => i % 2 === 0,
  SUMIF: (i: number) => i !== 1,
  AVERAGEIF: (i: number) => i !== 1,
  MATCH: (i: number) => i === 1,
  VLOOKUP: (i: number) => i === 1,
  HLOOKUP: (i: number) => i === 1,
  LARGE: (i: number) => i === 0,
  SMALL: (i: number) => i === 0,
  RANK: (i: number) => i === 1,
})

/** functions whose answer may be another in the next column whatever their arguments say (INDIRECT: an R1C1 text is relative) */
const BY_PLACE = new Set(['RAND', 'RANDBETWEEN', 'RANDARRAY', 'INDIRECT', 'OFFSET', 'SINGLE', 'ANCHORARRAY', INTERSECT])

/**
 * Whether nothing in a formula can depend on the column of the cell it is evaluated for. Only what is known not to
 * passes: in doubt each cell is evaluated. `ranged`: a range is read whole here.
 */
function columnFree(a: Ast, names: XlsxWorkbook['names'], ranged = false, depth = 0): boolean {
  const go = (x: Ast, whole = false) => columnFree(x, names, whole, depth)
  switch (a.type) {
    case 'num':
    case 'str':
    case 'bool':
    case 'err':
    case 'missing':
    case 'array':
      return true
    case 'ref': {
      const { kind, c0, c1, ac0, ac1 } = a.ref
      if (kind === 'rows') return ranged
      return ac0 && ac1 && (c0 === c1 || ranged)
    }
    case 'name': {
      // (a defined name stands for what it says; a table, a structured reference, a name of LET are not looked into)
      const defs = depth < 8 ? names.get(a.name.toLowerCase()) : undefined
      return !!defs && defs.every((def) => {
        try {
          return columnFree(parseFormula(def.text, undefined, ANY_NAME), names, ranged, depth + 1)
        } catch {
          return false
        }
      })
    }
    case 'unary':
    case 'percent':
      return go(a.arg)
    case 'binary':
      return go(a.left) && go(a.right)
    case 'call': {
      const { name, args } = a
      if (BY_PLACE.has(name) || names.has(name.toLowerCase())) return false
      // without a reference these tell where the formula is
      if ((name === 'COLUMN' && !args.length) || (name === 'CELL' && args.length < 2)) return false
      // (what INDEX takes out of a row of cells may be a row of cells itself)
      return args.every((x, i) => go(x, RANGE_ARGS[name]?.(i) ?? false))
    }
    default:
      return false
  }
}

/** the sheets a formula of a rule of sheet `own` may read, into `out`; false: any */
function sheetsRead(a: Ast, wb: XlsxWorkbook, own: number, out: Set<number>, depth = 0): boolean {
  const index = (name: string) => wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase())
  const add = (name: string | undefined) => {
    if (name === undefined) return void out.add(own)
    // (First:Last is every sheet from one to the other)
    const [from, to = from] = index(name) >= 0 ? [name] : name.split(':')
    const [i, j] = [index(from), index(to)]
    if (i >= 0 && j >= 0) for (let k = Math.min(i, j); k <= Math.max(i, j); k++) out.add(k)
  }
  for (const ref of references(a)) add(ref.sheet)
  for (const n of namesIn(a)) {
    if (n.name.toUpperCase() === 'INDIRECT') return false
    const sr = !n.call && n.name.includes('[') ? parseStructured(n.name) : null
    const table = (name: string | undefined) => wb.tables.find((t) => t.name.toLowerCase() === name?.toLowerCase())
    if (sr) {
      add(table(sr.table)?.sheet)
      continue
    }
    const defs = wb.names.get(n.name.toLowerCase())
    if (defs) {
      if (depth >= 8) return false
      for (const def of defs) {
        try {
          if (!sheetsRead(parseFormula(def.text, undefined, ANY_NAME), wb, own, out, depth + 1)) return false
        } catch {
          // (a name that cannot be read reads nothing)
        }
      }
    } else if (!n.call && table(n.name)) add(table(n.name)!.sheet)
  }
  return true
}

interface Threshold {
  type: string
  num?: number
  formula?: Formula
  /** of an icon: the value itself belongs to it */
  gte: boolean
}

interface Bar {
  min: Threshold
  max: Threshold
  color: string
  negative: string
  border?: string
  negativeBorder?: string
  axisColor: string
  axis: 'automatic' | 'middle' | 'none'
  /** a bar of the 2010 extension: it has an axis where values are negative */
  extended: boolean
  gradient: boolean
  rtl: boolean
  minLength: number
  maxLength: number
  hide: boolean
}

interface Icons {
  at: Threshold[]
  /** by level: the icon (none: no icon at that level) */
  icons: ({ set: string; i: number } | undefined)[]
  hide: boolean
}

/** what a rule's range holds */
interface Stats {
  /** the clock of writes it was found at */
  at: number
  nums: Float64Array
  min: number
  max: number
  sorted?: Float64Array
  moments?: { mean: number; sd: number }
  /** a cell of the range holds an error */
  error: boolean
  counts?: Map<string, number>
  texts?: Texts
}

interface Rule {
  priority: number
  area: Area
  stop: boolean
  dxf?: Dxf
  type: string
  operator?: string
  formulas: Formula[]
  rank?: { n: number; percent: boolean; bottom: boolean }
  average?: { above: boolean; equal: boolean; stdDev: number }
  scale?: { at: Threshold[]; colors: string[] }
  bar?: Bar
  icons?: Icons
  stats?: Stats
}

const num = (s: string | undefined): number | undefined => {
  if (s === undefined || !s.trim()) return undefined
  const n = Number(s)
  return Number.isFinite(n) ? n : undefined
}
const flag = (s: string | undefined, or = false) => (s === undefined ? or : s === '1' || s === 'true')

/** a `<cfvo>`, of the sheet (`val`) or of the extension (`<xm:f>`) */
function threshold(el: XEl): Threshold {
  const type = el.a.type ?? ''
  const text = el.a.val ?? kid(el, 'f')?.t
  const gte = flag(el.a.gte, true)
  if (type === 'min' || type === 'max' || type === 'autoMin' || type === 'autoMax') return { type, gte }
  const n = num(text)
  if (type === 'percent' || type === 'percentile') {
    if (n !== undefined) {
      if (n < 0 || n > 100) throw new Error(`a ${type} of ${n}`)
      return { type, num: n, gte }
    }
  } else if (type !== 'num' && type !== 'formula') throw new Error(`a threshold of type ${type}`)
  else if (n !== undefined) return { type, num: n, gte }
  return { type, formula: new Formula((text ?? '').replace(/^=/, '')), gte }
}

/** the formula Excel writes with a rule of this type, for a file that leaves it out */
function written(el: XEl, cell: string): string | undefined {
  const text = `"${(el.a.text ?? '').replace(/"/g, '""')}"`
  const day = `FLOOR(${cell},1)`
  const month = (m: string) => `AND(MONTH(${cell})=MONTH(${m}),YEAR(${cell})=YEAR(${m}))`
  switch (el.a.type) {
    case 'containsText':
      return `NOT(ISERROR(SEARCH(${text},${cell})))`
    case 'notContainsText':
      return `ISERROR(SEARCH(${text},${cell}))`
    case 'beginsWith':
      return `LEFT(${cell},LEN(${text}))=${text}`
    case 'endsWith':
      return `RIGHT(${cell},LEN(${text}))=${text}`
    case 'containsBlanks':
      return `LEN(TRIM(${cell}))=0`
    case 'notContainsBlanks':
      return `LEN(TRIM(${cell}))>0`
    case 'containsErrors':
      return `ISERROR(${cell})`
    case 'notContainsErrors':
      return `NOT(ISERROR(${cell}))`
    case 'timePeriod': {
      const periods: Record<string, string> = dict({
        today: `${day}=TODAY()`,
        yesterday: `${day}=TODAY()-1`,
        tomorrow: `${day}=TODAY()+1`,
        last7Days: `AND(TODAY()-${day}<=6,${day}<=TODAY())`,
        thisWeek: `AND(TODAY()-${day}<=WEEKDAY(TODAY())-1,${day}-TODAY()<=7-WEEKDAY(TODAY()))`,
        lastWeek: `AND(TODAY()-${day}>=WEEKDAY(TODAY()),TODAY()-${day}<WEEKDAY(TODAY())+7)`,
        nextWeek: `AND(${day}-TODAY()>7-WEEKDAY(TODAY()),${day}-TODAY()<15-WEEKDAY(TODAY()))`,
        thisMonth: month('TODAY()'),
        lastMonth: month('EDATE(TODAY(),-1)'),
        nextMonth: month('EDATE(TODAY(),1)'),
      })
      return periods[el.a.timePeriod ?? '']
    }
  }
  return undefined
}

const TEXT_TYPES = new Set(['containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors', 'timePeriod'])
const OPERATORS = new Set(['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween'])

/** `given`: the color of the sheet's rule, which Excel leaves out of the extension it pairs with it */
function barOf(el: XEl, extended: boolean, col: ColorOf, given?: string): Bar {
  const bar = kid(el, 'dataBar')!
  const [min, max] = kids(bar, 'cfvo').map(threshold)
  const color = col(kid(bar, extended ? 'fillColor' : 'color')) ?? given
  if (!min || !max || !color) throw new Error('a data bar without its ends or color')
  const negative = flag(bar.a.negativeBarColorSameAsPositive) ? color : col(kid(bar, 'negativeFillColor')) ?? (extended ? '#ff0000' : color)
  const border = flag(bar.a.border) ? col(kid(bar, 'borderColor')) ?? color : undefined
  const axis = bar.a.axisPosition === 'middle' || bar.a.axisPosition === 'none' ? bar.a.axisPosition : 'automatic'
  return {
    min,
    max,
    color,
    negative,
    border,
    negativeBorder: border && (flag(bar.a.negativeBarBorderColorSameAsPositive, true) ? border : col(kid(bar, 'negativeBorderColor')) ?? negative),
    axisColor: col(kid(bar, 'axisColor')) ?? '#000000',
    axis,
    extended,
    gradient: flag(bar.a.gradient, true),
    // ("context" is the direction of the sheet, which is shown left to right)
    rtl: bar.a.direction === 'rightToLeft',
    minLength: Math.min(100, Math.max(0, num(bar.a.minLength) ?? 10)),
    maxLength: Math.min(100, Math.max(0, num(bar.a.maxLength) ?? 90)),
    hide: !flag(bar.a.showValue, true),
  }
}

function iconsOf(el: XEl): Icons {
  const set = kid(el, 'iconSet')!
  const at = kids(set, 'cfvo').map(threshold)
  const name = set.a.iconSet ?? '3TrafficLights1'
  let icons: Icons['icons']
  if (flag(set.a.custom)) {
    icons = kids(set, 'cfIcon').map((x) => {
      const s = x.a.iconSet ?? ''
      const i = Number(x.a.iconId ?? 0)
      if (s === 'NoIcons') return undefined
      if (!ICON_SETS[s]?.[i]) throw new Error(`no icon ${i} of ${s}`)
      return { set: s, i }
    })
  } else {
    const all = ICON_SETS[name]
    if (!all) throw new Error(`no icon set ${name}`)
    icons = all.map((_, i) => ({ set: name, i }))
  }
  if (icons.length !== at.length || at.length < 2) throw new Error('an icon set with another number of thresholds than icons')
  if (flag(set.a.reverse)) icons = [...icons].reverse()
  return { at, icons, hide: !flag(set.a.showValue, true) }
}

/** a `<cfRule>` of the sheet or (`extended`) of the extension, on `ranges` */
function readRule(el: XEl, ranges: Range[], extended: boolean, dxfs: XEl[], col: ColorOf): Rule | undefined {
  const type = el.a.type ?? ''
  const rule: Rule = { type, area: new Area(ranges), priority: num(el.a.priority) ?? Number.MAX_SAFE_INTEGER, stop: flag(el.a.stopIfTrue), formulas: [] }
  const inline = kid(el, 'dxf')
  if (inline) rule.dxf = readDxf(inline, col)
  else if (el.a.dxfId !== undefined) {
    const dxf = dxfs[Number(el.a.dxfId)]
    if (!dxf) throw new Error(`no format ${el.a.dxfId}`)
    rule.dxf = readDxf(dxf, col)
  }
  const texts = [...kids(el, 'formula'), ...kids(el, 'f')].map((f) => f.t.replace(/^=/, ''))
  const formulas = () => texts.map((t) => new Formula(t))
  if (type === 'cellIs') {
    rule.operator = el.a.operator
    rule.formulas = formulas()
    const need = rule.operator === 'between' || rule.operator === 'notBetween' ? 2 : 1
    if (!OPERATORS.has(rule.operator ?? '') || rule.formulas.length < need) throw new Error(`a comparison ${rule.operator}`)
  } else if (type === 'expression') {
    rule.formulas = formulas().slice(0, 1)
    if (!rule.formulas.length) throw new Error('a rule without its formula')
  } else if (TEXT_TYPES.has(type)) {
    const first = originOf(ranges)
    const text = texts[0] ?? written(el, `${colLetters(first.c0)}${first.r0 + 1}`)
    if (!text) throw new Error(`a rule of type ${type} without its formula`)
    rule.formulas = [new Formula(text)]
  } else if (type === 'top10') {
    const n = num(el.a.rank) ?? 10
    const percent = flag(el.a.percent)
    if (n < 1 || (percent && n > 100)) throw new Error(`the top ${n}`)
    rule.rank = { n, percent, bottom: flag(el.a.bottom) }
  } else if (type === 'aboveAverage') {
    rule.average = { above: flag(el.a.aboveAverage, true), equal: flag(el.a.equalAverage), stdDev: num(el.a.stdDev) ?? 0 }
  } else if (type === 'colorScale') {
    const scale = kid(el, 'colorScale')
    const at = kids(scale, 'cfvo').map(threshold)
    const colors = kids(scale, 'color').map((c) => col(c))
    if (at.length < 2 || at.length > 3 || colors.length !== at.length || !colors.every((c) => c && /^#[0-9a-f]{6}$/i.test(c))) throw new Error('a color scale without two or three colors')
    rule.scale = { at, colors: colors as string[] }
  } else if (type === 'dataBar') {
    rule.bar = barOf(el, extended, col)
  } else if (type === 'iconSet') {
    rule.icons = iconsOf(el)
  } else if (type !== 'duplicateValues' && type !== 'uniqueValues') throw new Error(`a rule of type ${type}`)
  return rule
}

const colLetters = (c: number): string => (c < 26 ? '' : colLetters(Math.floor(c / 26) - 1)) + String.fromCharCode(65 + (c % 26))

/** the rules in the elements that follow the rows of a sheet, by priority */
export function readRules(nodes: RChild[], dxfs: XEl[], col: ColorOf): Rule[] {
  const held = nodes.filter((n) => isNode(n) && (local(n.q) === 'conditionalFormatting' || local(n.q) === 'extLst'))
  if (!held.length) return []
  const root = parseXml(`<t>${serialize(held)}</t>`, new Set())
  const attempt = <T,>(read: () => T): T | undefined => {
    try {
      return read()
    } catch (e) {
      console.warn('[office-engine] a conditional format is not shown:', (e as Error).message)
      return undefined
    }
  }
  // the extension: rules of its own, and what it says further of a rule of the sheet (paired by id)
  const extended: { el: XEl; ranges: Range[] }[] = []
  for (const ext of kids(kid(root, 'extLst'), 'ext'))
    for (const list of kids(kid(ext, 'conditionalFormattings'), 'conditionalFormatting')) {
      const ranges = parseSqref(kid(list, 'sqref')?.t ?? '')
      for (const el of kids(list, 'cfRule')) extended.push({ el, ranges })
    }
  const byId = new Map(extended.filter((x) => x.el.a.id).map((x) => [x.el.a.id, x]))
  const rules: (Rule | undefined)[] = []
  const paired = new Set<XEl>()
  for (const list of kids(root, 'conditionalFormatting')) {
    const ranges = parseSqref(list.a.sqref ?? '')
    if (!ranges.length) continue
    for (const el of kids(list, 'cfRule')) {
      const id = kids(kid(el, 'extLst'), 'ext').map((x) => kid(x, 'id')?.t).find(Boolean)
      const more = id ? byId.get(id)?.el : undefined
      if (more) paired.add(more)
      const rule = attempt(() => readRule(el, ranges, false, dxfs, col))
      // (what the extension says of a bar or an icon set stands for what the sheet does; unread, the sheet's stays. The
      // number is hidden where either says so: XlsxWriter writes it in the sheet's rule alone)
      if (rule && more) {
        const hide = !!(rule.bar ?? rule.icons)?.hide
        if (rule.bar && kid(more, 'dataBar')) rule.bar = attempt(() => barOf(more, true, col, rule.bar!.color)) ?? rule.bar
        if (rule.icons && kid(more, 'iconSet')) rule.icons = attempt(() => iconsOf(more)) ?? rule.icons
        const shown = rule.bar ?? rule.icons
        if (shown && hide) shown.hide = true
      }
      rules.push(rule)
    }
  }
  for (const { el, ranges } of extended) if (!paired.has(el) && el.a.priority !== undefined && ranges.length) rules.push(attempt(() => readRule(el, ranges, true, dxfs, col)))
  return rules.filter((r): r is Rule => !!r).sort((a, b) => a.priority - b.priority)
}

// ---------------------------------------------------------------- what a range holds

/** whether nothing was written in the columns of `area` since `at` */
function unwritten(d: SheetData, area: Area, at: number): boolean {
  if (d.reshaped > at) return false
  for (const [c, w] of d.written) if (w > at && area.column(c)) return false
  return true
}

/**
 * The number a text reads as, as COUNTIF has it (`001`, `1.0`, `1,234`, `50%`, `2024-01-15`); null: none. Nor one with more digits
 * than a number holds (two card numbers that differ in the last digit are not one), or a date that is another day where
 * the day comes first. A no-break space is no space around a number, of any width.
 */
function numberIn(text: string, date1904: boolean): number | null {
  if (!/\d/.test(text) || /[\u00a0\ufeff]/.test(text)) return null
  if (text.length > 15 && text.split(/e[-+]?\d/i)[0].replace(/\D/g, '').replace(/^0+/, '').length > 15) return null
  if (/^\d+$/.test(text)) return Number(text)
  const system = getDate1904()
  setDate1904(date1904)
  const order = setDayFirst(false)
  try {
    const n = hasOrder(text.trim()) ? null : parseNumberText(text)
    // (`0E12` and `0E99` are codes, not the same nought)
    return n !== null && Number.isFinite(n) && (n || !/[1-9]/.test(text)) ? n : null
  } finally {
    setDate1904(system)
    setDayFirst(order)
  }
}

/** the same for the values that are duplicates of each other, for a text that is no pattern (see `textKey`); a text that reads as a number is that number */
function countKey(v: number | string | boolean | FormulaError, date1904: boolean): string {
  if (v instanceof FormulaError) return `e${v.code}`
  if (typeof v === 'boolean') return `b${v}`
  const n = typeof v === 'number' ? v : numberIn(v, date1904)
  if (n === null) return `s${textKey(v as string)}`
  return `n${Number.isInteger(n) && Math.abs(n) < 1e15 ? n : +n.toPrecision(15)}`
}

function percentile(sorted: Float64Array, p: number): number {
  const x = (sorted.length - 1) * (p / 100)
  const i = Math.floor(x)
  return i + 1 < sorted.length ? sorted[i] + (x - i) * (sorted[i + 1] - sorted[i]) : sorted[i]
}

const sorted = (s: Stats) => (s.sorted ??= s.nums.slice().sort())

/** (the standard deviation of the whole: the values of the range are all there is) */
function moments(s: Stats) {
  if (!s.moments) {
    let sum = 0
    for (const v of s.nums) sum += v
    const mean = sum / s.nums.length
    let sq = 0
    for (const v of s.nums) sq += (v - mean) ** 2
    s.moments = { mean, sd: Math.sqrt(sq / s.nums.length) }
  }
  return s.moments
}

function mix(a: string, b: string, t: number): string {
  let out = '#'
  for (let i = 1; i < 7; i += 2) {
    const x = parseInt(a.slice(i, i + 2), 16)
    out += Math.round(x + (parseInt(b.slice(i, i + 2), 16) - x) * t).toString(16).padStart(2, '0')
  }
  return out
}

/** the bar of `v`, between the ends `lo` and `hi` */
export function barFor(bar: Bar, v: number, lo: number, hi: number): CondBar {
  const axis = bar.extended && (bar.axis === 'middle' || (bar.axis === 'automatic' && (lo < 0 || hi < 0)))
  const clamp = (x: number) => Math.min(hi, Math.max(lo, x))
  let from = 0
  let to: number
  let zero: number | undefined
  const negative = v < 0
  if (axis) {
    let len: number
    if (bar.axis === 'middle') {
      zero = 0.5
      const most = Math.max(Math.abs(lo), Math.abs(hi))
      len = most ? (Math.min(most, Math.abs(v)) / most) * 0.5 : 0
    } else {
      lo = Math.min(lo, 0)
      hi = Math.max(hi, 0)
      zero = hi > lo ? -lo / (hi - lo) : 0
      len = hi > lo ? Math.abs(clamp(v)) / (hi - lo) : 0
    }
    from = negative ? zero - len : zero
    to = negative ? zero : zero + len
  } else {
    // (ends that count as equal are one: 0.8 and 0.7+0.1 get the same bar)
    const share = compareNumbers(hi, lo) > 0 ? (clamp(v) - lo) / (hi - lo) : v > 0 ? 1 : 0
    to = (bar.minLength + share * (bar.maxLength - bar.minLength)) / 100
  }
  const color = negative ? bar.negative : bar.color
  const border = negative ? bar.negativeBorder : bar.border
  // (a gradient starts where the bar does and fades toward its end)
  let fade: 'left' | 'right' = axis && negative ? 'left' : 'right'
  if (bar.rtl) {
    ;[from, to] = [1 - to, 1 - from]
    if (zero !== undefined) zero = 1 - zero
    fade = fade === 'left' ? 'right' : 'left'
  }
  return { from, to, color, ...(bar.gradient ? { fade } : {}), ...(border ? { border } : {}), ...(zero !== undefined ? { axis: zero, axisColor: bar.axisColor } : {}) }
}

// ---------------------------------------------------------------- evaluating

type Judge = (ast: Ast, r: number, c: number) => Value

/** the rules evaluated over one block of rows */
class Pass {
  private thresholds = new Map<Threshold, number | undefined>()

  constructor(
    private wb: XlsxWorkbook,
    private d: SheetData,
    private judge: Judge,
    private signs?: ShownSigns,
  ) {}

  /** what formula `f` of `rule` gives for the cell (r, c); `empty`: whether that is an empty text, or a cell that holds nothing */
  private formula(rule: Rule, f: Formula, r: number, c: number, empty = false): Value {
    const first = rule.area.origin
    const a = f.at(r - first.r0, c - first.c0)
    if (!a) return new FormulaError('#REF!')
    return this.judge(empty ? { type: 'binary', op: '=', left: a, right: { type: 'str', value: '' } } : a, r, c)
  }

  private stats(rule: Rule): Stats {
    if (rule.stats && unwritten(this.d, rule.area, rule.stats.at)) return rule.stats
    const at = this.d.writes
    const nums: number[] = []
    let error = false
    this.each(rule, (v) => {
      if (typeof v === 'number') nums.push(v)
      else if (v instanceof FormulaError) error = true
    })
    let min = Infinity
    let max = -Infinity
    for (const v of nums) {
      if (v < min) min = v
      if (v > max) max = v
    }
    return (rule.stats = { at, nums: Float64Array.from(nums), min, max, error })
  }

  /** how many cells of the rule's ranges hold what (r, c) does, as Duplicate and Unique Values count them; 2 may stand for more */
  private times(rule: Rule, v: number | string | boolean | FormulaError): number {
    const s = this.stats(rule)
    if (typeof v === 'string' && isPattern(v)) {
      if (!s.texts) {
        const texts: string[] = []
        this.each(rule, (x) => {
          if (typeof x === 'string') texts.push(x)
        })
        s.texts = new Texts(texts)
      }
      const times = s.texts.fit(v)
      if (times !== undefined) return times
    }
    if (!s.counts) {
      const counts = (s.counts = new Map<string, number>())
      let empty = rule.area.size
      this.each(rule, (x) => {
        if (x === null) return
        empty--
        const key = countKey(x as number, this.wb.date1904)
        counts.set(key, (counts.get(key) ?? 0) + 1)
      })
      // (an empty text is as good as an empty cell)
      const none = countKey('', this.wb.date1904)
      counts.set(none, (counts.get(none) ?? 0) + empty)
    }
    const times = s.counts.get(countKey(v, this.wb.date1904)) ?? 0
    // (two numbers next to each other are equal, also where the 15th digit of one is rounded up and that of the other down)
    return times === 1 && typeof v === 'number' && hasLike(sorted(s), v) ? 2 : times
  }

  /** every cell of the rule's ranges that holds something, once for each range it is in */
  private each(rule: Rule, take: (v: Value) => void) {
    const { rows } = this.d
    for (const [r0, r1] of rule.area.rows) {
      for (let r = r0, end = Math.min(r1, rows.length - 1); r <= end; r++) {
        const row = rows[r]
        if (!row) continue
        const on = rule.area.row(r)
        for (let k = 0; k < row.length; k += 4) if (within(on, row[k] as number)) for (let n = rule.area.times(r, row[k] as number); n > 0; n--) take(this.value(row, k))
      }
    }
  }

  /** the value of the cell at `k` of a row, as a formula reads it; null: it holds nothing (an empty text, as `=""` gives, is a text) */
  value(row: unknown[], k: number): Value {
    const t = row[k + 1]
    const v = row[k + 2]
    switch (t) {
      case T_NUM:
        return v as number
      case T_SST:
        return this.wb.sst[v as number] ?? ''
      case T_STR:
        return v as string
      case T_BOOL:
        return !!v
      case T_ERR:
        return new FormulaError(v as never)
      case T_DATE:
        return isoToSerial(v as string, this.wb.date1904) ?? (v as string)
    }
    return null
  }

  private threshold(rule: Rule, t: Threshold): number | undefined {
    if (this.thresholds.has(t)) return this.thresholds.get(t)
    const s = this.stats(rule)
    let out: number | undefined
    if (s.nums.length) {
      let given = t.num
      if (t.formula) {
        const v = this.formula(rule, t.formula, rule.area.origin.r0, rule.area.origin.c0)
        given = typeof v === 'number' ? v : undefined
      }
      if (t.type === 'min') out = s.min
      else if (t.type === 'max') out = s.max
      else if (t.type === 'autoMin') out = Math.min(0, s.min)
      else if (t.type === 'autoMax') out = Math.max(0, s.max)
      else if (given === undefined) out = undefined
      else if (t.type === 'percent') out = given >= 0 && given <= 100 ? s.min + ((s.max - s.min) * given) / 100 : undefined
      else if (t.type === 'percentile') out = given >= 0 && given <= 100 ? percentile(sorted(s), given) : undefined
      else out = given
    }
    this.thresholds.set(t, out)
    return out
  }

  private scale(rule: Rule, v: number): string | undefined {
    const { at, colors } = rule.scale!
    const points = at.map((t) => this.threshold(rule, t))
    if (points.some((p) => p === undefined)) return undefined
    // (as in Excel: the limits from low to high, whatever order they are given in; the colors stay in theirs. Where they
    // are all one number, the value is at the highest)
    const p = (points as number[]).sort((a, b) => a - b)
    if (compareNumbers(v, p[p.length - 1]) >= 0) return colors[colors.length - 1]
    if (compareNumbers(v, p[0]) <= 0) return colors[0]
    let i = 1
    while (v > p[i]) i++
    return mix(colors[i - 1], colors[i], (v - p[i - 1]) / (p[i] - p[i - 1]))
  }

  /** the icon of `v`, null for "No Cell Icon"; undefined where the thresholds give no number */
  private icon(rule: Rule, v: number): CondLook['icon'] | null {
    const { at, icons } = rule.icons!
    let level = 0
    // (the first threshold is where the lowest icon starts: it takes all that no other does)
    for (let i = 1; i < at.length; i++) {
      const t = this.threshold(rule, at[i])
      if (t === undefined) return undefined
      const d = compareNumbers(v, t)
      if (at[i].gte ? d >= 0 : d > 0) level = i
    }
    const icon = icons[level]
    return icon ? { ...icon, level: level + 1, of: icons.length } : null
  }

  private holds(rule: Rule, r: number, c: number, v: Value): boolean {
    if (rule.rank) {
      if (typeof v !== 'number') return false
      const s = this.stats(rule)
      const { n, percent, bottom } = rule.rank
      const take = Math.min(s.nums.length, percent ? Math.max(1, Math.floor((s.nums.length * n) / 100)) : Math.floor(n))
      // (a value equal to the last one taken is taken too)
      return bottom ? compareNumbers(v, sorted(s)[take - 1]) <= 0 : compareNumbers(v, sorted(s)[s.nums.length - take]) >= 0
    }
    if (rule.average) {
      if (typeof v !== 'number') return false
      const { above, equal, stdDev } = rule.average
      const s = this.stats(rule)
      // (an average passes over errors, a deviation is one itself)
      if (stdDev && s.error) return false
      const { mean, sd } = moments(s)
      const bound = above ? mean + stdDev * sd : mean - stdDev * sd
      // (so many deviations away is far enough. What an average has in its last digits is of its making.)
      if (numEq(v, bound)) return equal || stdDev > 0
      return above ? v > bound : v < bound
    }
    if (rule.type === 'duplicateValues' || rule.type === 'uniqueValues') {
      if (v === null) return false
      const times = this.times(rule, v as number)
      return rule.type === 'duplicateValues' ? times > 1 : times === 1
    }
    if (rule.type === 'cellIs') {
      if (v instanceof FormulaError) return false
      // (a cell that holds nothing is 0 as the value of a formula, and an empty text beside one: `A1=B1` holds for "")
      const given = (f: Formula) => {
        const x = this.formula(rule, f, r, c)
        return v === '' && x === 0 && this.formula(rule, f, r, c, true) === true ? '' : x
      }
      const a = given(rule.formulas[0])
      if (a instanceof FormulaError) return false
      const x = compare(v, a)
      switch (rule.operator) {
        case 'lessThan':
          return x < 0
        case 'lessThanOrEqual':
          return x <= 0
        case 'equal':
          return x === 0
        case 'notEqual':
          return x !== 0
        case 'greaterThanOrEqual':
          return x >= 0
        case 'greaterThan':
          return x > 0
      }
      const b = given(rule.formulas[1])
      if (b instanceof FormulaError) return false
      const [lo, hi] = compare(a, b) <= 0 ? [a, b] : [b, a]
      const inside = compare(v, lo) >= 0 && compare(v, hi) <= 0
      return rule.operator === 'between' ? inside : !inside
    }
    const out = this.formula(rule, rule.formulas[0], r, c)
    return out === true || (typeof out === 'number' && out !== 0)
  }

  /** the look of the cell (r, c) holding `v` under `rules` (by priority); `base`: its own format */
  look(rules: Rule[], r: number, c: number, v: Value, base: CellCss | undefined): { look: CondLook; numFmt?: string } | undefined {
    const merged: Dxf = {}
    const out: CondLook = {}
    let any = false
    for (const rule of rules) {
      if (!rule.area.has(r, c)) continue
      try {
        if (rule.scale) {
          const color = typeof v === 'number' && merged.background === undefined ? this.scale(rule, v) : undefined
          if (color) {
            merged.background = color
            any = true
          }
        } else if (rule.bar) {
          if (typeof v !== 'number' || out.bar) continue
          const lo = this.threshold(rule, rule.bar.min)
          const hi = this.threshold(rule, rule.bar.max)
          if (lo === undefined || hi === undefined) continue
          out.bar = barFor(rule.bar, v, lo, hi)
          if (rule.bar.hide) out.hide = true
          any = true
        } else if (rule.icons) {
          if (typeof v !== 'number' || out.icon) continue
          const icon = this.icon(rule, v)
          if (icon) out.icon = icon
          // ("No Cell Icon" with "Show Icon Only": the cell looks empty, as in Excel)
          if (rule.icons.hide && icon !== undefined) out.hide = true
          if (out.icon || out.hide) any = true
        } else if (this.holds(rule, r, c, v)) {
          const dxf = rule.dxf
          if (dxf) {
            for (const k of ['b', 'i', 'u', 'strike', 'color', 'background', 'numFmt'] as const) if (merged[k] === undefined && dxf[k] !== undefined) (merged as Record<string, unknown>)[k] = dxf[k]
            if (dxf.borders) merged.borders = { ...dxf.borders, ...merged.borders }
            any = true
          }
          if (rule.stop) break
        }
      } catch (e) {
        // (one rule that fails leaves the others shown)
        console.warn('[office-engine] a conditional format is not shown:', (e as Error).message)
      }
    }
    if (!any) return undefined
    const css: CellCss = { ...merged.borders }
    // (marked as a rule's: the border of the cell beside it gives way, see `borders.ts`)
    let sides = 0
    for (const side of SIDES) if (css[side] !== undefined) sides |= SIDE_BIT[side]
    if (sides) css.ruleSides = sides
    if (merged.background !== undefined) css.background = merged.background
    if (merged.color !== undefined) css.color = merged.color
    if (merged.b !== undefined) css.fontWeight = merged.b ? 700 : 400
    if (merged.i !== undefined) css.fontStyle = merged.i ? 'italic' : 'normal'
    if (merged.u !== undefined || merged.strike !== undefined) {
      const had = String(base?.textDecoration ?? '')
      css.textDecoration = [(merged.u ?? had.includes('underline')) ? 'underline' : '', (merged.strike ?? had.includes('line-through')) ? 'line-through' : ''].filter(Boolean).join(' ') || 'none'
    }
    if (Object.keys(css).length) out.css = css
    return { look: out, numFmt: merged.numFmt }
  }

  /** whether a rule may format a cell that holds nothing */
  static blank(rule: Rule): boolean {
    return rule.type === 'cellIs' || rule.type === 'expression' || TEXT_TYPES.has(rule.type)
  }

  /** the runs of looks of row `r`: of its `cells`, and of the places without one up to column `edge` */
  row(rules: Rule[], r: number, cells: RowOut['cells'], edge: number): CondRun[] {
    const xfs = this.wb.styles.xfs
    const row = this.d.rows[r]
    const runs: CondRun[] = []
    const held = new Map<number, number>()
    if (row) for (let k = 0; k < row.length; k += 4) held.set(row[k] as number, k)
    for (const cell of cells) {
      const c = cell[0]
      const k = held.get(c)
      const v = k === undefined ? null : this.value(row!, k)
      const got = this.look(rules, r, c, v, xfs[cell[2]]?.css)
      if (!got) continue
      const { look, numFmt } = got
      if (numFmt !== undefined) {
        if (typeof v === 'number') {
          const f = formatValue(v, numFmt, this.wb.date1904, false, this.signs)
          look.text = f.text
          if (f.color) look.color = f.color
          if (f.fill) look.fill = f.fill
        } else if (typeof v === 'string') look.text = formatText(v, numFmt)
      }
      runs.push([c, c, look])
    }
    // the places without a cell, in stretches that the same rules cover
    const blank = rules.filter((x) => Pass.blank(x))
    if (!blank.length) return runs
    const cuts = new Set<number>()
    for (const rule of blank)
      for (const [c0, c1] of rule.area.row(r)) {
        cuts.add(c0)
        cuts.add(c1 + 1)
      }
    const taken = cells.map((x) => x[0]).sort((a, b) => a - b)
    for (const c of taken) {
      cuts.add(c)
      cuts.add(c + 1)
    }
    const at = [...cuts].sort((a, b) => a - b)
    const full = new Set(taken)
    for (let i = 0; i + 1 < at.length; i++) {
      const a = at[i]
      if (full.has(a) || !blank.some((x) => x.area.has(r, a))) continue
      const on = rules.filter((x) => x.area.has(r, a))
      // (what reads the same in every column is evaluated once for the stretch)
      const same = on.every((x) => !Pass.blank(x) || x.formulas.every((f) => f.sameAcross(this.wb.names)))
      const end = same ? at[i + 1] - 1 : Math.min(at[i + 1] - 1, edge)
      for (let c = a; c <= end; c++) {
        const got = this.look(on, r, c, null, undefined)
        if (got) runs.push([c, same ? end : c, got.look])
        if (same) break
      }
    }
    return runs.sort((a, b) => a[0] - b[0])
  }
}

/** the rules read of a sheet, good while the changes they were read after are the changes made */
const read = new WeakMap<SheetData, { key: string; rules: Rule[] }>()
const plain = new WeakMap<XlsxWorkbook, Map<string, { tail: Promise<string>; memo: object }>>()
const formats = new WeakMap<XlsxWorkbook, Promise<{ dxfs: XEl[]; col: ColorOf; tableStyles: XEl[] }>>()

/** the differential formats of the styles part, and the table styles that name them */
export function differential(wb: XlsxWorkbook, theme: Theme) {
  let had = formats.get(wb)
  if (!had) {
    had = (async () => {
      const path = stylesPartOf(wb.pkg, wb.rels)
      const root = path ? await wb.pkg.xml(path) : undefined
      const indexed = customIndexed(root)
      const tableStyles = kids(kid(root, 'tableStyles'), 'tableStyle')
      return { dxfs: kids(kid(root, 'dxfs'), 'dxf'), tableStyles, col: (el: XEl | undefined) => sheetColor(el, theme, indexed) }
    })()
    formats.set(wb, had)
  }
  return had
}

/** whether the sheet may have conditional formats: its file has some (or extensions), or a change brought some */
export function mayHaveRules(wb: XlsxWorkbook, sheet: number, d: SheetData): boolean {
  if (d.ruled) return true
  const path = wb.sheets[sheet]?.path
  return wb.followLog.some((c) => c.kind === 'sections' && c.edits.some((e) => e.path === path && (e.name === 'conditionalFormatting' || e.name === 'extLst')))
}

/** what follows the rows of the sheet: from the editor, which keeps it, or read from the file while there is none */
export async function tailOfSheet(wb: XlsxWorkbook, s: { path: string; name: string }): Promise<TailOf> {
  if (wb.tailSource) return wb.tailSource(s)
  let all = plain.get(wb)
  if (!all) plain.set(wb, (all = new Map()))
  let had = all.get(s.path)
  if (!had) all.set(s.path, (had = { tail: sheetTail(wb.pkg, s.path).catch(() => ''), memo: {} }))
  return { path: s.path, name: s.name, tail: await had.tail, memo: had.memo, log: [] }
}

/** the rules of a sheet as they are now */
export async function rulesOf(wb: XlsxWorkbook, sheet: number, d: SheetData): Promise<Rule[]> {
  const info = wb.sheets[sheet]
  if (!info || !d.done || d.error || !mayHaveRules(wb, sheet, d)) return []
  const key = `${wb.followRev}\n${info.name}`
  const had = read.get(d)
  if (had?.key === key) return had.rules
  let rules: Rule[] = []
  try {
    const { dxfs, col } = await differential(wb, wb.theme)
    rules = readRules(tailNow(await tailOfSheet(wb, info)) ?? [], dxfs, col)
  } catch (e) {
    console.warn('[office-engine] conditional formats not read:', (e as Error).message)
  }
  read.set(d, { key, rules })
  return rules
}

/** the sheets the rule may read, its own among them */
function sheetsOfRule(wb: XlsxWorkbook, own: number, rule: Rule): number[] {
  const out = new Set([own])
  const thresholds = [...(rule.scale?.at ?? []), ...(rule.icons?.at ?? []), ...(rule.bar ? [rule.bar.min, rule.bar.max] : [])]
  const formulas = [...rule.formulas, ...thresholds.flatMap((t) => t.formula ?? [])]
  return formulas.every((f) => sheetsRead(f.ast, wb, own, out)) ? [...out] : wb.sheets.map((s) => s.index)
}

/**
 * Puts the looks of rows [r0, r1) of a sheet on `rows` (the rows of a block, in order), adding the rows that have none.
 * Returns whether the sheet has rules at all.
 *
 * A rule may read sheets that are not read yet, or values that are still being computed. With `wait` they are waited
 * for. Without, the rule is left out for now and the sheet is said to be `restyled` once they are in (`restyleLater`).
 */
export async function addLooks(wb: XlsxWorkbook, sheet: number, d: SheetData, r0: number, r1: number, rows: RowOut[], wait = false, signs?: ShownSigns): Promise<boolean> {
  const all = await rulesOf(wb, sheet, d)
  let rules = all.filter((x) => x.area.touches(r0, r1))
  if (!rules.length) return all.length > 0
  const reads = new Map(rules.map((x) => [x, sheetsOfRule(wb, sheet, x)]))
  const missing = [...new Set([...reads.values()].flat())].filter((i) => !wb.sheetsData.get(i)?.done)
  if (wait) {
    await Promise.all(missing.map((i) => wb.loadSheet(i, () => {})))
    await wb.settled()
  } else if (missing.length || wb.computing) {
    // (a rule that reads its own sheet only, whose values are all there, need not wait for those of others)
    const own = wb.finalValues(d)
    const ready = (x: Rule) => reads.get(x)!.every((i) => wb.sheetsData.get(i)?.done) && (!wb.computing || (own && reads.get(x)!.length === 1))
    const now = rules.filter(ready)
    if (now.length < rules.length) wb.restyleLater(d, missing)
    rules = now
    if (!rules.length) return true
  }
  // (and what is said of a whole range needs all its rows)
  const whole = rules.filter((x) => x.scale || x.bar || x.icons || x.rank || x.average || x.type === 'duplicateValues' || x.type === 'uniqueValues')
  let kept = rules
  for (const rule of d.pages ? whole : []) {
    try {
      await wb.ensure(d, 0, Math.min(rule.area.lastRow, d.maxRow))
    } catch {
      kept = kept.filter((x) => x !== rule)
    }
  }
  const end = Math.min(r1, kept.reduce((m, x) => Math.max(m, x.area.lastRow), -1) + 1)
  const by = new Map(rows.map((x) => [x.r, x]))
  const edge = Math.min(MAX_COL - 1, Math.max(0, d.maxCol) + EMPTY_COLS)
  let added = false
  wb.calc.judging(sheet, (judge) => {
    const pass = new Pass(wb, d, judge, signs)
    for (let r = r0; r < end; r++) {
      const on = kept.filter((x) => x.area.row(r).length)
      if (!on.length) continue
      let row = by.get(r)
      const runs = pass.row(on, r, row?.cells ?? [], edge)
      if (!runs.length) continue
      if (!row) {
        rows.push((row = { r, cells: [] }))
        added = true
      }
      row.cf = runs
    }
  })
  if (added) rows.sort((a, b) => a.r - b.r)
  return true
}
