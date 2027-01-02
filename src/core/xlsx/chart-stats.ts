/**
 * What a chart computes from its values: trend lines (ECMA-376 `c:trendline`, fitted by least squares as Excel's
 * LINEST and LOGEST do) and the lengths of error bars (`c:errBars`).
 */
import type { ErrorBars, Trendline } from './chart'

export interface Fit {
  at(x: number): number
  /** `y = …`, numbers written by `num` */
  equation(num: Written): string
  r2: number
}

/**
 * Writes a number of an equation (not negative). `within`: how far off it may be for the curve to stay where it is, to
 * the eye and for who computes with the equation; `open`: how far off it may be already, by the last digits of doubles.
 */
type Written = (v: number, within: number, open: number) => string

/** the part of the spread of the values that a rounded number of an equation may move its curve by */
const CLOSE = 1e-4

/**
 * A number of an equation as `Written` says: every digit before the point, at least five digits that count, and more
 * where the curve needs them (the slope over dates, whose serials are large). One that is short by itself is written
 * whole: 0.123456789, and 2 where the fit gives 2.0000000000001.
 */
export function coefficient(v: number, within: number, open: number): string {
  if (!v || !Number.isFinite(v)) return String(v)
  const e = Number(v.toExponential().split('e')[1])
  // (decimals: 3 is thousandths, -3 thousands; 15 digits are all that a double holds for sure)
  const known = Math.min(14 - e, open > 0 ? Math.floor(-Math.log10(open)) : Infinity)
  const rounded = (decimals: number) => {
    const [m, x] = v.toExponential(Math.max(0, Math.min(14, decimals + e))).split('e')
    return { digits: m.replace('.', '').replace(/0+$/, ''), e: Number(x), decimals }
  }
  let out = rounded(Math.min(known, 11 - e))
  if (out.digits.length > 9) out = rounded(Math.max(Math.min(known, Math.max(0, 4 - e)), within > 0 ? Math.ceil(-Math.log10(2 * within)) : -Infinity))
  const { digits } = out
  // (0.0000123, but 1.23457E-07, as in a cell; and no zeros in the place of digits that are not known)
  if (out.e < -4 ? digits.length - out.e > 10 : out.e > 14 || (out.decimals < 0 && digits.length <= out.e))
    return `${digits[0]}${digits.length > 1 ? '.' + digits.slice(1) : ''}E${out.e < 0 ? '-' : '+'}${String(Math.abs(out.e)).padStart(2, '0')}`
  return Number(`${digits}e${out.e - digits.length + 1}`).toFixed(Math.max(0, digits.length - 1 - out.e))
}

/** R² to four decimals, and to more where it would read 1 and is less, or 0 and is more (as far as 15 digits tell) */
export function shareText(r2: number): string {
  let decimals = 4
  while (decimals < 15 && /^[01]\.0*$/.test(r2.toFixed(decimals))) decimals++
  return String(Number(r2.toFixed(decimals))).replace(/^(\d)(?:\.(\d+))?e-(\d+)$/, (_, a: string, b = '', n: string) => `0.${'0'.repeat(Number(n) - 1)}${a}${b}`)
}

const SUPER = '⁰¹²³⁴⁵⁶⁷⁸⁹'

const mean = (v: readonly number[]) => v.reduce((a, b) => a + b, 0) / v.length

/**
 * The R² Excel's chart writes by a trend line (support.microsoft.com, "Changes to internal calculations of linear
 * trendlines in a chart", Excel 2104 on), for every kind of line: the squared correlation of `y` and the values
 * `fitted`, which for a polynomial with a free intercept is the share of the spread explained. A linear one held at zero
 * (`origin`) is measured from zero instead, as LINEST does without a constant: Σfitted² / Σy².
 */
function determination(y: readonly number[], fitted: readonly number[], origin: boolean): number {
  const ym = origin ? 0 : mean(y)
  const zm = origin ? 0 : mean(fitted)
  let yz = 0
  let zz = 0
  let yy = 0
  for (let i = 0; i < y.length; i++) {
    const dy = y[i] - ym
    const dz = fitted[i] - zm
    yz += dy * dz
    zz += dz * dz
    yy += dy * dy
  }
  // (the mean of equal values can miss them by a last digit)
  if (!yy || (!origin && y.every((v) => v === y[0]))) return 1
  if (!zz) return 0
  const r2 = origin ? zz / yy : (yz / zz) * (yz / yy)
  if (!(r2 > 1 - 1e-6)) return r2
  // So near to 1 what is missing is known better by itself: 0 where it is no more than the last digits of the values.
  let missed = 0
  let noise = 0
  for (let i = 0; i < y.length; i++) {
    missed += (y[i] - ym - (origin ? 1 : yz / zz) * (fitted[i] - zm)) ** 2
    noise += (y[i] * 2 ** -50) ** 2
  }
  return missed > noise ? 1 - missed / yy : 1
}

/**
 * The least squares solution of `columns · a = y` by Householder reflections, which keeps the digits that the normal
 * equations of a high polynomial lose; null where the columns do not determine it (fewer different x than terms).
 */
function solve(columns: Float64Array[], y: Float64Array): number[] | null {
  const n = y.length
  const k = columns.length
  if (n < k) return null
  const size = columns.map((c) => Math.sqrt(c.reduce((a, v) => a + v * v, 0)))
  for (let j = 0; j < k; j++) {
    const col = columns[j]
    let norm = 0
    for (let i = j; i < n; i++) norm += col[i] * col[i]
    norm = Math.sqrt(norm)
    if (!(norm > size[j] * 1e-10)) return null
    const alpha = col[j] > 0 ? -norm : norm
    const v = col.slice(j)
    v[0] -= alpha
    const vv = v.reduce((a, x) => a + x * x, 0)
    for (const target of [...columns.slice(j), y]) {
      let dot = 0
      for (let i = j; i < n; i++) dot += v[i - j] * target[i]
      const f = (2 * dot) / vv
      for (let i = j; i < n; i++) target[i] -= f * v[i - j]
    }
  }
  const a = new Array<number>(k).fill(0)
  for (let j = k - 1; j >= 0; j--) {
    let v = y[j]
    for (let i = j + 1; i < k; i++) v -= columns[i][j] * a[i]
    a[j] = v / columns[j][j]
  }
  return a.every(Number.isFinite) ? a : null
}

const spread = (v: readonly number[]) => v.reduce((a, b) => Math.max(a, b), -Infinity) - v.reduce((a, b) => Math.min(a, b), Infinity)

/** a polynomial of `order` through the points, its value at 0 held at `intercept` where one is given */
function polynomial(x: readonly number[], y: readonly number[], order: number, intercept?: number, origin = false): (Fit & { terms: number[]; open: number[] }) | null {
  // fitted in t = (x - c) / h, which lies within -1…1; a fixed intercept holds it at c = 0
  let lo = Infinity
  let hi = -Infinity
  for (const v of x) (v < lo && (lo = v), v > hi && (hi = v))
  const c = intercept === undefined ? (lo + hi) / 2 : 0
  const h = Math.max(Math.abs(hi - c), Math.abs(lo - c)) || 1
  const first = intercept === undefined ? 0 : 1
  const columns: Float64Array[] = []
  for (let p = first; p <= order; p++) columns.push(Float64Array.from(x, (v) => ((v - c) / h) ** p))
  const a = solve(columns, Float64Array.from(y, (v) => v - (intercept ?? 0)))
  if (!a) return order > 1 ? polynomial(x, y, order - 1, intercept, origin) : null
  const at = (v: number) => {
    let s = 0
    for (let j = a.length - 1; j >= 0; j--) s = s * ((v - c) / h) + a[j]
    return (first ? s * ((v - c) / h) : s) + (intercept ?? 0)
  }
  // the coefficients in x itself, for the equation
  const terms = new Array<number>(order + 1).fill(0)
  // (they are differences of large numbers where x is far from 0; what is lost in that and in the fit, the more the
  // higher the order is, was measured with curves that are known)
  const open = new Array<number>(order + 1).fill(0)
  const largest = a.reduce((m, v) => Math.max(m, Math.abs(v)), 0)
  terms[0] = intercept ?? 0
  a.forEach((coef, j) => {
    const p = j + first
    let binomial = 1
    for (let i = 0; i <= p; i++) {
      const part = (binomial * (-c) ** (p - i)) / h ** p
      terms[i] += coef * part
      open[i] += largest * Math.abs(part) * 2 ** (2 * order - 52)
      binomial = (binomial * (p - i)) / (i + 1)
    }
  })
  terms.forEach((v, p) => Math.abs(v) <= open[p] && (terms[p] = 0))
  const reach = Math.max(Math.abs(lo), Math.abs(hi))
  const move = (spread(y) || Math.abs(y[0])) * CLOSE
  return {
    at,
    terms,
    open,
    r2: determination(y, x.map(at), origin),
    equation: (num) => {
      let out = ''
      for (let p = order; p >= 0; p--) {
        const v = terms[p]
        if (!v && (out || p)) continue
        const sign = out ? (v < 0 ? ' - ' : ' + ') : v < 0 ? '-' : ''
        out += `${sign}${num(Math.abs(v), move / reach ** p, open[p])}${p ? `x${p > 1 ? SUPER[p] : ''}` : ''}`
      }
      return `y = ${out}`
    },
  }
}

/**
 * The curve of a trend line through the points (`x`, `y`); null where it has none: a logarithm of x, or a power or
 * exponential curve through values of zero or less, which Excel does not draw either.
 */
export function fitTrend(t: Trendline, x: readonly number[], y: readonly number[]): Fit | null {
  if (x.length < 2) return null
  if (t.type === 'linear' || t.type === 'poly') return polynomial(x, y, t.type === 'linear' ? 1 : Math.min(t.order, x.length - 1), t.intercept, t.type === 'linear' && t.intercept === 0)
  const logX = t.type === 'log' || t.type === 'power'
  const logY = t.type === 'exp' || t.type === 'power'
  if ((logX && x.some((v) => v <= 0)) || (logY && y.some((v) => v <= 0))) return null
  const intercept = t.type === 'exp' && t.intercept !== undefined ? t.intercept : undefined
  if (intercept !== undefined && intercept <= 0) return null
  const u = logX ? x.map(Math.log) : x
  const v = logY ? y.map(Math.log) : y
  const line = polynomial(u, v, 1, intercept === undefined ? undefined : Math.log(intercept))
  if (!line) return null
  const [b0, b1] = line.terms
  const [open0, open1] = line.open
  const a = logY ? Math.exp(b0) : b0
  // how far the exponent (of a logarithmic line: y) may be off, and its factor, which is multiplied by so much at most
  const move = ((spread(y) || Math.abs(y[0])) * CLOSE) / (logY ? y.reduce((a, b) => Math.max(a, b), 0) : 1)
  const reach = u.reduce((a, b) => Math.max(a, Math.abs(b)), 0)
  // Excel measures a curve fitted through logarithms by the values themselves, not by their logarithms. (Next to the
  // largest value, as the squares of very large or small ones are past what a double holds.)
  const top = Math.log(y.reduce((a, b) => Math.max(a, b), 0))
  const r2 = logY ? determination(v.map((w) => Math.exp(w - top)), u.map((w) => Math.exp(line.at(w) - top)), false) : line.r2
  return {
    at: (at) => {
      const got = line.at(logX ? Math.log(Math.max(at, 1e-12)) : at)
      return logY ? Math.exp(got) : got
    },
    r2,
    equation: (num) => {
      const add = (v: number) => (v ? ` ${v < 0 ? '-' : '+'} ${num(Math.abs(v), move, open0)}` : '')
      const times = `${b1 < 0 ? '-' : ''}${num(Math.abs(b1), move / reach, open1)}`
      const factor = () => num(a, a * move, a * open0)
      if (t.type === 'log') return `y = ${times}ln(x)${add(a)}`
      // x as large as a date serial can put the factor past what a double holds: it is written in the exponent then
      const held = Number.isFinite(a) && a !== 0
      if (t.type === 'exp') return held ? `y = ${factor()}e^(${times}x)` : `y = e^(${times}x${add(b0)})`
      return held ? `y = ${factor()}x^${times}` : `y = e^(${times}ln(x)${add(b0)})`
    },
  }
}

/** the moving average over `period` points, from the point that completes the first of them */
export function movingAverage(x: readonly number[], y: readonly (number | null)[], period: number): { x: number; y: number }[] {
  const out: { x: number; y: number }[] = []
  let sum = 0
  let count = 0
  for (let i = 0; i < y.length; i++) {
    const v = y[i]
    const gone = i >= period ? y[i - period] : null
    if (v !== null) (sum += v), count++
    if (gone !== null) (sum -= gone), count--
    if (i >= period - 1 && count) out.push({ x: x[i], y: sum / count })
  }
  return out
}

/**
 * The error bar of each value: the value it stands at and how far it reaches below and above. A bar of standard
 * deviations stands at the mean of the series, as Excel draws it; the others at their points.
 */
export function errorLengths(e: ErrorBars, values: readonly (number | null)[]): ({ at?: number; minus: number; plus: number } | null)[] {
  const known = values.filter((v): v is number => v !== null)
  const m = known.length ? mean(known) : 0
  const sd = known.length > 1 ? Math.sqrt(known.reduce((a, v) => a + (v - m) ** 2, 0) / (known.length - 1)) : 0
  const length = (v: number, custom: (number | null)[] | undefined, k: number) => {
    const d =
      e.kind === 'cust' ? (custom?.[custom.length === 1 ? 0 : k] ?? 0)
      : e.kind === 'percentage' ? (Math.abs(v) * e.value) / 100
      : e.kind === 'stdDev' ? e.value * sd
      : e.kind === 'stdErr' ? sd / Math.sqrt(known.length || 1)
      : e.value
    return Number.isFinite(d) ? Math.abs(d) : 0
  }
  return values.map((v, k) =>
    v === null
      ? null
      : {
          ...(e.kind === 'stdDev' ? { at: m } : {}),
          minus: e.side === 'plus' ? 0 : length(v, e.minus, k),
          plus: e.side === 'minus' ? 0 : length(v, e.plus, k),
        },
  )
}
