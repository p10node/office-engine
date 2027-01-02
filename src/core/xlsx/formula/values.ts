/** Runtime values (references, arrays), coercions, comparison, wildcard & criteria matching. */
import { EITHER_WAY, MONEY } from '../../number-input'
import { parseDateText } from './dates'
import { ERR, ERROR_CODES, ERROR_TYPE_EXTRA, FormulaError, type ErrorCode, type Value } from './types'

/** Reference to a rectangular block of cells (0-based inclusive). */
export class RangeV {
  constructor(
    readonly sheet: string | undefined,
    readonly r0: number,
    readonly c0: number,
    readonly r1: number,
    readonly c1: number,
  ) {}
  get h(): number {
    return this.r1 - this.r0 + 1
  }
  get w(): number {
    return this.c1 - this.c0 + 1
  }
}

/** In-memory array (array constants and array-evaluated results). Always at least 1x1. */
export class ArrayV {
  /** `cells`: the values of cells as they are (those of a group of GROUPBY, of a QUERY): COUNTA leaves the empty ones out, as in a range */
  constructor(
    readonly data: Value[][],
    readonly cells = false,
  ) {}
  get h(): number {
    return this.data.length
  }
  get w(): number {
    return this.data[0]?.length ?? 0
  }
}

/** Multi-area reference `(A1:B2,D4)`; `sheets`: the same cells of several sheets (`Jan:Mar!A2:B4`), in their order. */
export class UnionV {
  constructor(
    readonly areas: RangeV[],
    readonly sheets = false,
  ) {}
}

/**
 * A reference for each element of an array: what OFFSET gives when its offsets or sizes are arrays. A function that
 * takes a reference works on each (SUBTOTAL, N, COUNTIF…); where a value is taken it is #VALUE!.
 */
export class RefsV {
  constructor(readonly data: (RangeV | FormulaError)[][]) {}
}

/**
 * A function as a value: what LAMBDA makes, and a function named without being called (`BYROW(rows, SUM)`). An
 * argument left out is undefined (ISOMITTED).
 */
export class LambdaV {
  constructor(
    readonly fn: (args: (Val | undefined)[]) => Val,
    /** the fewest and the most arguments it takes */
    readonly min = 0,
    readonly max = Number.POSITIVE_INFINITY,
    /** the name of a function of the engine */
    readonly name?: string,
    /** several functions in one value (HSTACK(SUM, COUNT)), with names for them perhaps: for GROUPBY and PIVOTBY, no other calls it */
    readonly many?: (LambdaV | Value)[][],
  ) {}
}

export type Val = Value | RangeV | ArrayV | UnionV | RefsV | LambdaV

export const isErr = (v: unknown): v is FormulaError => v instanceof FormulaError

// ---------------------------------------------------------------- numbers <-> text

/** begins with a sign, after a currency sign too */
const SIGNED = new RegExp(`^[${MONEY}]?\\s*[+-]`)

/** a mixed number: 1 1/2, -3 3/4 */
const MIXED_RE = /^([+-])?\s*(\d+)\s+(\d+)\/(\d+)$/

/** a sign, a currency sign with one after it perhaps, the number, `%` or a currency sign: those a cell reads too (`MONEY`) */
const NUM_RE = new RegExp(`^([+-])?\\s*(?:([${MONEY}])\\s*(?:([+-])\\s*)?)?(?=[\\d.])((?:\\d{1,3}(?:,\\d{3})+|\\d*)(?:\\.\\d*)?(?:[eE][+-]?\\d+)?)\\s*([%${MONEY}])?$`)

/** Digits as a number. Excel keeps the first 15 and takes zeros for the rest: 1234567890123456 is 1234567890123450. */
export function readNumber(s: string): number {
  if (s.length < 16) return Number(s)
  let seen = 0
  const kept = (d: string) => ((seen > 0 || d !== '0') && ++seen > 15 ? '0' : d)
  return Number(s.replace(/^[^eE]+/, (m) => m.replace(/\d/g, kept)))
}

/** `x` percent as Excel reads it from text and from typing: 7.2% is 0.072, where 7.2/100 is 0.07200000000000001 */
export const hundredth = (x: number): number => Number((x / 100).toPrecision(15))

/**
 * Numeric text -> number (plain, 1,234.5, (5), 50%, $3, $-3, 5€, 1E3, 1 1/2, dates, times); null when not numeric.
 * `ofThisYear` false: not a day without its year (`2-Jan`).
 */
export function parseNumberText(s: string, ofThisYear = true): number | null {
  const t = s.trim()
  if (!t) return null
  // (5) is -5, the way accounting writes a negative
  if (t[0] === '(' && t[t.length - 1] === ')' && t.length > 2) {
    const inner = t.slice(1, -1).trim()
    const n = SIGNED.test(inner) ? null : parseNumberText(inner, ofThisYear)
    return n === null ? null : -n
  }
  const mixed = MIXED_RE.exec(t)
  if (mixed) {
    const den = Number(mixed[4])
    if (den === 0) return null
    const n = Number(mixed[2]) + Number(mixed[3]) / den
    return mixed[1] === '-' ? -n : n
  }
  const m = NUM_RE.exec(t)
  if (m && /\d/.test(m[4])) {
    const [, sign, before, second, digits, after] = m
    const percent = after === '%'
    const money = before ?? (percent ? undefined : after)
    // (one sign and one currency; and not `1.500 €`, which may as well be a thousand and a half)
    if ((sign && second) || (before && after && !percent) || (money && EITHER_WAY.includes(money) && /^[1-9]\d{0,2}\.\d{3}$/.test(digits))) return null
    const n = readNumber(digits.replace(/,/g, ''))
    const value = percent ? hundredth(n) : n
    if (!Number.isNaN(n)) return (sign ?? second) === '-' ? -value : value
  }
  return parseDateText(t, ofThisYear)
}

/**
 * The text of a number (15 significant digits), as `&` joins it: all digits up to 1E+20, and below 1 as long as it takes no
 * more than 20 characters (`0.0000123456789`, but `1.23456789012346E-05`); else with an exponent, past 1E+99 and below
 * 1E-98 with one digit less (#1573; the results of Excel are those Apache POI keeps for its `NumberToTextConverter`). A
 * cell shows a number in General otherwise, by its width.
 */
export function numToText(n: number): string {
  if (!Number.isFinite(n)) return '#NUM!'
  if (n === 0) return '0'
  let [mant, ex] = Math.abs(n).toExponential(14).split('e')
  if (Math.abs(Number(ex)) > 98) [mant, ex] = Math.abs(n).toExponential(13).split('e')
  const e = Number(ex)
  const digits = mant.replace('.', '').replace(/0+$/, '')
  const sign = n < 0 ? '-' : ''
  if (e >= 20 || (e < 0 && 1 - e + digits.length > 20)) {
    const m = digits[0] + (digits.length > 1 ? `.${digits.slice(1)}` : '')
    return `${sign}${m}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`
  }
  if (e < 0) return `${sign}0.${'0'.repeat(-e - 1)}${digits}`
  const int = digits.slice(0, e + 1).padEnd(e + 1, '0')
  const frac = digits.slice(e + 1)
  return sign + int + (frac ? `.${frac}` : '')
}

// ---------------------------------------------------------------- coercion (non-throwing)

export function toNum(v: Value): number | FormulaError {
  if (typeof v === 'number') return v
  if (v === null) return 0
  if (typeof v === 'boolean') return v ? 1 : 0
  if (typeof v === 'string') {
    const n = parseNumberText(v)
    // (`1e400`, an item code perhaps, is larger than any number)
    return n === null ? ERR.VALUE : Number.isFinite(n) ? n : ERR.NUM
  }
  return v
}

export function toStr(v: Value): string | FormulaError {
  if (typeof v === 'string') return v
  if (typeof v === 'number') return numToText(v)
  if (v === null) return ''
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  return v
}

export function toBool(v: Value): boolean | FormulaError {
  if (typeof v === 'boolean') return v
  if (typeof v === 'number') return v !== 0
  if (v === null) return false
  if (typeof v === 'string') {
    const u = v.toUpperCase()
    return u === 'TRUE' ? true : u === 'FALSE' ? false : ERR.VALUE
  }
  return v
}

/** The largest / smallest of a list. (Math.max(...xs) puts every number on the stack: past some 100 000 it throws.) */
export function maxOf(xs: number[]): number {
  let m = -Infinity
  for (const x of xs) if (x > m || Number.isNaN(x)) m = x
  return m
}
export function minOf(xs: number[]): number {
  let m = Infinity
  for (const x of xs) if (x < m || Number.isNaN(x)) m = x
  return m
}

// ---------------------------------------------------------------- coercion (throwing; used inside functions)

export function num(v: Value): number {
  const n = toNum(v)
  if (n instanceof FormulaError) throw n
  return n
}
export function int(v: Value): number {
  return Math.trunc(num(v))
}

/** how little a number may be below a whole one, and still be that one where Excel asks for a place, a count, a day */
export const NEARLY = 2 ** -22

/**
 * The whole number of an argument, for the functions of Excel that take one all but whole for whole: 0.29*100, which is
 * 28.999999999999996 in binary, is 29 to LEFT, DATE, INDEX… (-2.5 is -3 to them). The others cut it off as it is, see
 * `int`: MID, REPT, CHOOSE, EDATE, OFFSET and most of the later ones.
 */
export function whole(v: Value): number {
  return Math.floor(num(v) + NEARLY)
}

/** the number of decimals of ROUND, FIXED and DOLLAR: as `whole`, but -2.5 is -2 */
export function decimals(n: number): number {
  return Math.trunc(n < 0 ? n - NEARLY : n + NEARLY)
}
export function str(v: Value): string {
  const s = toStr(v)
  if (s instanceof FormulaError) throw s
  return s
}
export function bool(v: Value): boolean {
  const b = toBool(v)
  if (b instanceof FormulaError) throw b
  return b
}
/** Throw if v is an error, else return it. */
export function check<T extends Value>(v: T): Exclude<T, FormulaError> {
  if (v instanceof FormulaError) throw v
  return v as Exclude<T, FormulaError>
}

// ---------------------------------------------------------------- what binary fractions leave

/** a double and the word of it that has its exponent */
const f64 = new Float64Array(1)
const u32 = new Uint32Array(f64.buffer)
const HIGH = new Uint8Array(new Uint32Array([1]).buffer)[0] === 1 ? 1 : 0
const exponent = (x: number) => {
  f64[0] = x
  return (u32[HIGH] >>> 20) & 0x7ff
}

/**
 * `r`, what adding to `x` (or taking from it) gave, as Excel ends a formula or a SUM: 0 when only the noise of the last
 * binary digits is left of `x` (0.1+0.2-0.3), that is when `r` is 50 powers of 2 or more below it. It is the exponents
 * that count, and those of `x` alone: 1E+15 less 999999999999999 is 1.
 */
export function settled(x: number, r: number): number {
  // (seldom so near: the exponents are looked at then only)
  if (Math.abs(r) > Math.abs(x) * 2 ** -48 || r === 0) return r
  return exponent(r) <= exponent(x) - 50 ? 0 : r
}

// ---------------------------------------------------------------- comparison

/** a number to its 15th digit, which is all that Excel shows, and reads, of one */
export function digits15(x: number): number {
  // (a whole number, or one with up to 4 decimals, has no more of them: that is quick to see)
  return Math.abs(x) < 1e11 && Math.round(x * 1e4) / 1e4 === x ? x : Number(x.toPrecision(15))
}

/** two numbers next to each other: the rest of a calculation is between them */
export const near = (a: number, b: number) => a === b || Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * 1e-15

/** equal numbers: next to each other, or the same to the 15th digit (1111222233334444 in a cell, and typed in a formula) */
export function numEq(a: number, b: number): boolean {
  if (near(a, b)) return true
  return Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * 1e-14 && digits15(a) === digits15(b)
}

/**
 * Excel's text order: by letters, then accents, never by case; punctuation before digits before letters, and `đ`
 * between `d` and `e`. One collator for the whole run (building one costs far more than a comparison).
 */
const collator = new Intl.Collator('vi', { sensitivity: 'accent' })

export const plain = (s: string) => {
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (!(c >= 97 && c <= 122) && !(c >= 65 && c <= 90) && !(c >= 48 && c <= 57) && c !== 32) return false
  }
  return true
}

/**
 * Texts of ASCII and of Latin letters each written as one character (Vietnamese among them): two of them are equal by
 * `compareText` when `fold` makes them one, and only then. (Not \u0133, \u0149, \u017f and the like, which equal other letters.)
 */
export const latin = (s: string) => /^[ -~\u00c0-\u00d6\u00d8-\u00de\u00e0-\u00f6\u00f8-\u0131\u0134-\u013e\u0141-\u0148\u014a-\u017e\u01a0\u01a1\u01af\u01b0\u1ea0-\u1ef9]*$/.test(s)

/** text order: plain ASCII (letters, digits, spaces) sorts as its lower case does, the rest by collation */
export function compareText(a: string, b: string): number {
  if (a === b) return 0
  if (plain(a) && plain(b)) {
    const x = a.toLowerCase()
    const y = b.toLowerCase()
    return x < y ? -1 : x > y ? 1 : 0
  }
  return collator.compare(a, b)
}

const rank = (v: number | string | boolean) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2)

/** Excel ordering: numbers < text < booleans; text case-insensitive; empty adopts the other side's type. Errors not allowed. */
export function compare(a: Value, b: Value): number {
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
  if (a instanceof FormulaError || b instanceof FormulaError) return 0
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra < rb ? -1 : 1
  if (typeof a === 'number') {
    const y = b as number
    return numEq(a, y) ? 0 : a < y ? -1 : 1
  }
  if (typeof a === 'string') return compareText(a, b as string)
  return (a ? 1 : 0) - (b ? 1 : 0)
}

/** a whole number of at most 16 digits: two that differ are two card or account numbers, not the rest of a calculation */
const wholeTo16 = (x: number) => Number.isInteger(x) && Math.abs(x) < 1e16

/**
 * Two numbers as a rule or a filter of a sheet compares them: as a formula does, so that 0.7+0.1 is at least 0.8 for an
 * icon as it is for `=A2>=0.8`. (Excel's icons, color scales, bars and top 10 go by the last binary digit: of cells that
 * all show 0.8, one is yellow there and the others green.) But two whole numbers that differ stay two, which `=` does not
 * say of all with 16 digits: 1234567890123456 and the next one, 9876543210987654 and ...656.
 */
export function compareNumbers(a: number, b: number): number {
  if (a === b) return 0
  if (!(wholeTo16(a) && wholeTo16(b)) && numEq(a, b)) return 0
  return a < b ? -1 : 1
}

/** whether `sorted` (ascending) has another number than `x` that counts as equal to it (`compareNumbers`) */
export function hasLike(sorted: Float64Array, x: number): boolean {
  let lo = 0
  let hi = sorted.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (sorted[mid] < x) lo = mid + 1
    else hi = mid
  }
  let next = lo
  while (next < sorted.length && sorted[next] === x) next++
  return (lo > 0 && compareNumbers(sorted[lo - 1], x) === 0) || (next < sorted.length && compareNumbers(sorted[next], x) === 0)
}

/**
 * `compare` as the lookups of Excel have it: two numbers are equal to them only when they are the same one to the last
 * binary digit. `=0.1+0.2=0.3` is TRUE, and COUNTIF finds it, but `MATCH(0.1+0.2,{0.3},0)` is #N/A, and the next step of a
 * scale begins at 0.3, not a hair before it.
 */
export const compareExact = (a: Value, b: Value): number => (typeof a === 'number' && typeof b === 'number' ? (a < b ? -1 : a > b ? 1 : 0) : compare(a, b))

/** Lookup equality (`compareExact`): same type, text case-insensitive. */
export const sameValue = (a: Value, b: Value): boolean => (typeof a === 'number' && typeof b === 'number' ? a === b : valueEq(a, b))

/** Equality of two values of the same type: numbers as `=` has them, text case-insensitive. */
export function valueEq(a: Value, b: Value): boolean {
  if (a === null || b === null) return a === b
  if (a instanceof FormulaError || b instanceof FormulaError) return false
  return typeof a === typeof b && compare(a, b) === 0
}

// ---------------------------------------------------------------- wildcards & criteria

export const hasWildcard = (s: string) => /[*?~]/.test(s)

/** One UTF-16 unit as a case-insensitive RegExp compares it; a no-break or a full-width character is the plain one, as in Excel. */
function foldUnit(ch: string): string {
  if (ch === '\u00a0' || ch === '\u3000') return ' '
  if (ch >= '\uff01' && ch <= '\uff5e') ch = String.fromCharCode(ch.charCodeAt(0) - 0xfee0)
  const u = ch.toUpperCase()
  return u.length !== 1 || (ch.charCodeAt(0) >= 128 && u.charCodeAt(0) < 128) ? ch : u
}

const ASCII = /^[\x00-\x7f]*$/

export function fold(s: string): string {
  if (ASCII.test(s)) return s.toUpperCase()
  let out = ''
  for (let i = 0; i < s.length; i++) out += foldUnit(s[i])
  return out
}

/** a run of a pattern between two `*`: its text (folded), and where a `?` stands for any character */
interface Run {
  text: string
  any: boolean[] | null
}

function runAt(r: Run, s: string, at: number): boolean {
  if (!r.any) return s.startsWith(r.text, at)
  if (at + r.text.length > s.length) return false
  for (let j = 0; j < r.text.length; j++) if (!r.any[j] && s[at + j] !== r.text[j]) return false
  return true
}

/** where the run first is, from `from` and ending by `to`; -1 if nowhere */
function runIn(r: Run, s: string, from: number, to: number): number {
  const last = to - r.text.length
  if (!r.any) {
    const i = s.indexOf(r.text, from)
    return i < 0 || i > last ? -1 : i
  }
  for (let i = from; i <= last; i++) if (runAt(r, s, i)) return i
  return -1
}

export interface Wildcard {
  /** the whole text is the pattern */
  test(s: string): boolean
  /** where the pattern first is in the text; -1 if nowhere */
  search(s: string): number
}

/**
 * A pattern of Excel (`*` any characters, `?` one, `~` before any character: that one itself, at the end: nothing),
 * without regard to case. `begins`: a text that only begins with it fits too.
 * Matched run by run, each at the first place it fits: the time is the text times the pattern, whatever the pattern
 * (a RegExp of `a*a*a*…b` goes back over every split of the text, and a worker cannot stop it).
 */
export function wildcard(pat: string, begins = false): Wildcard {
  const runs: Run[] = []
  let text = ''
  let any: boolean[] = []
  const end = () => {
    runs.push({ text: fold(text), any: any.includes(true) ? any : null })
    text = ''
    any = []
  }
  for (let i = 0; i < pat.length; i++) {
    const ch = pat[i]
    if (ch === '*') {
      end()
      continue
    }
    if (ch === '~' && ++i === pat.length) break
    text += pat[i]
    any.push(ch === '?')
  }
  if (begins) end()
  end()
  const first = runs[0]
  const last = runs[runs.length - 1]
  /** the runs after the first, each after the one before; where the last one ends, -1 if one is not there */
  const rest = (s: string, from: number, to: number, upTo: number): number => {
    let at = from
    for (let k = 1; k < upTo; k++) {
      const i = runIn(runs[k], s, at, to)
      if (i < 0) return -1
      at = i + runs[k].text.length
    }
    return at
  }
  return {
    test(v) {
      const s = fold(v)
      if (runs.length === 1) return s.length === first.text.length && runAt(first, s, 0)
      const tail = s.length - last.text.length
      if (tail < first.text.length || !runAt(first, s, 0) || !runAt(last, s, tail)) return false
      return rest(s, first.text.length, tail, runs.length - 1) >= 0
    },
    search(v) {
      const s = fold(v)
      // (what follows a first place that fails has less room: no later place does better)
      const i = runIn(first, s, 0, s.length)
      return i < 0 || rest(s, i + first.text.length, s.length, runs.length) < 0 ? -1 : i
    },
  }
}

/** a condition that holds of the cells equal to one value: they can be found by it, without trying each */
export type Equality =
  | { type: 'number'; n: number; read: (text: string) => number | null }
  /** the texts equal to it by `compareText` */
  | { type: 'text'; text: string }
  | { type: 'boolean'; value: boolean }
  | { type: 'error'; code: ErrorCode }
  /** an empty cell; `text`: or an empty text */
  | { type: 'blank'; text: boolean }

export type Matcher = ((v: Value) => boolean) & { equals?: Equality }

const equal = (equals: Equality, test: (v: Value) => boolean): Matcher => Object.assign(test, { equals })

function cmpOp(op: string, c: number): boolean {
  switch (op) {
    case '<':
      return c < 0
    case '<=':
      return c <= 0
    case '>':
      return c > 0
    case '>=':
      return c >= 0
    case '<>':
      return c !== 0
    default:
      return c === 0
  }
}

const errCode = (s: string): ErrorCode | undefined => {
  const up = s.toUpperCase()
  return ERROR_CODES.find((c) => c === up) ?? (Object.hasOwn(ERROR_TYPE_EXTRA, up) ? (up as ErrorCode) : undefined)
}

/** the place of an error among the errors, as `<` and `>` of a criterion have them: its ERROR.TYPE */
const errOrder = (code: ErrorCode): number => ERROR_TYPE_EXTRA[code] ?? ERROR_CODES.indexOf(code) + 1

/** a text of a criterion that is a pattern: only with a `*` or a `?` in it is a `~` more than the sign it is (`~*` is a pattern, `a~~b` is none) */
export const isPattern = (s: string) => /[*?]/.test(s)

/** whether a text is equal to `x`, as Excel compares texts (`compareText`) */
function sameText(x: string): (v: string) => boolean {
  if (!plain(x)) return (v) => compareText(v, x) === 0
  const up = fold(x)
  return (v) => v === x || (plain(v) ? v.length === up.length && fold(v) === up : compareText(v, x) === 0)
}

/**
 * Criteria of COUNTIF/SUMIF/...: "<5", ">=10", "<>x", "=abc", "a*c", 3, TRUE, "" (blank). `begins`: those of the
 * database functions, where a text without an operator fits the texts that begin with it (`Ap` finds Apple).
 */
export function criteria(crit: Value, begins = false): Matcher {
  if (crit instanceof FormulaError) {
    const code = crit.code
    return equal({ type: 'error', code }, (v) => v instanceof FormulaError && v.code === code)
  }
  if (crit === null) crit = 0
  const isNumber = (n: number) => equal({ type: 'number', n, read: parseNumberText }, (v) => (typeof v === 'number' && numEq(v, n)) || (typeof v === 'string' && parseNumberText(v) === n))
  const isBoolean = (b: boolean) => equal({ type: 'boolean', value: b }, (v) => v === b)
  if (typeof crit === 'number') return isNumber(crit)
  if (typeof crit === 'boolean') return isBoolean(crit)
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(crit)!
  const op = m[1] ?? ''
  const rest = m[2]
  const eq = op === '' || op === '='
  if (rest === '') {
    if (op === '' && begins) return (v) => typeof v === 'string'
    if (op === '') return equal({ type: 'blank', text: true }, (v) => v === null || v === '')
    if (op === '=') return equal({ type: 'blank', text: false }, (v) => v === null)
    // every cell that is not truly empty, also one whose formula gives ""
    if (op === '<>') return (v) => v !== null
    return () => false
  }
  const n = parseNumberText(rest)
  if (n !== null) {
    if (eq) return isNumber(n)
    // (a number kept as text is `=` to it and `<>` it alike: what is not equal is asked of the numbers alone)
    if (op === '<>') return (v) => !(typeof v === 'number' && numEq(v, n))
    return (v) => typeof v === 'number' && cmpOp(op, compare(v, n))
  }
  const up = rest.toUpperCase()
  if (up === 'TRUE' || up === 'FALSE') {
    const b = up === 'TRUE'
    if (eq) return isBoolean(b)
    if (op === '<>') return (v) => v !== b
    return (v) => typeof v === 'boolean' && cmpOp(op, compare(v, b))
  }
  const ec = errCode(rest)
  if (ec) {
    const hit = (v: Value) => v instanceof FormulaError && v.code === ec
    if (op === '<>') return (v) => !hit(v)
    if (!eq) return (v) => v instanceof FormulaError && cmpOp(op, errOrder(v.code) - errOrder(ec))
    return equal({ type: 'error', code: ec }, hit)
  }
  if (!eq && op !== '<>') return (v) => typeof v === 'string' && cmpOp(op, compare(v, rest))
  const start = begins && op === ''
  if (isPattern(rest)) {
    const re = wildcard(rest, start)
    return op === '<>' ? (v) => !(typeof v === 'string' && re.test(v)) : (v) => typeof v === 'string' && re.test(v)
  }
  if (start) {
    const head = fold(rest)
    return (v) => typeof v === 'string' && fold(v).startsWith(head)
  }
  const same = sameText(rest)
  if (op === '<>') return (v) => !(typeof v === 'string' && same(v))
  return equal({ type: 'text', text: rest }, (v) => typeof v === 'string' && same(v))
}
