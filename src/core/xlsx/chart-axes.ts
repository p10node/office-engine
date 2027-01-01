/**
 * The axes of a flat chart (chart-svg.ts): where an axis line and its labels stand, how much room labels outside the
 * plot need, the ticks of a date axis and the groups of a multi-level category axis. All in one place, so every chart
 * type draws from the same scale in the same way.
 */
import { textWidth } from '../diagram/svg'
import type { ChartAxis } from './chart'
import { serialToDate } from './numfmt'

/** a set of labels along one edge's direction: `t` px thick, standing `d` × the plot's length in from that edge */
export interface Hang {
  t: number
  d: number
}

/** how far labels reach past an edge of a plot `len` px long */
export const overhang = (hangs: readonly Hang[], len: number) => hangs.reduce((a, h) => Math.max(a, h.t - h.d * len), 0)

/**
 * The longest plot that leaves room, of `avail` px, for the labels that reach past its two edges. Labels beside an
 * axis in the middle of the plot need none; the room for those on an edge is their thickness.
 */
export function plotLength(avail: number, near: readonly Hang[], far: readonly Hang[]): number {
  let len = avail
  for (const a of [{ t: 0, d: 0 }, ...near])
    for (const b of [{ t: 0, d: 0 }, ...far]) {
      // len + max(0, a.t - a.d·len) + max(0, b.t - b.d·len) ≤ avail, for the sides that do reach out
      const k = 1 - a.d - b.d
      const bound = (avail - a.t - b.t) / k
      if (k > 0 && bound < len && bound * a.d <= a.t && bound * b.d <= b.t) len = bound
    }
  return Math.max(10, len)
}

/**
 * Where an axis stands across another one (`at`, 0…1 from the plot's left or bottom edge) and its labels: from where
 * (`lab`) and to which side (`dir`, -1 left or down). `at` is where the other axis' value scale puts the crossing,
 * `reverse` whether that scale runs the other way, `max` whether the axis crosses at its maximum.
 */
export function placeAxis(at: number, reverse: boolean, max: boolean, labelPos: ChartAxis['labelPos']) {
  const line = reverse ? 1 - at : at
  // the side of lower values
  const low = reverse ? 1 : -1
  if (labelPos === 'low') return { line, lab: reverse ? 1 : 0, dir: low }
  if (labelPos === 'high') return { line, lab: reverse ? 0 : 1, dir: -low }
  return { line, lab: line, dir: max ? -low : low }
}

/** `text` cut to `max` px, an ellipsis for what is left out */
export function ellipsis(text: string, max: number, size: number, bold?: boolean): string {
  // (no label has room for more characters than this, and a crafted one may have millions)
  const s = text.length > 1000 ? text.slice(0, 1000) : text
  if (s === text && textWidth(s, size, bold) <= max) return s
  let lo = 0
  let hi = s.length
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2)
    if (textWidth(`${s.slice(0, mid)}…`, size, bold) <= max) lo = mid
    else hi = mid - 1
  }
  return `${s.slice(0, lo).trimEnd()}…`
}

export type TimeUnit = 'days' | 'months' | 'years'

/** the most days an axis of dates goes over */
export const MAX_DAYS = 100_000

/** the number of a date's day, month or year: what a date axis gives one band */
export function unitOf(d: number, unit: TimeUnit, date1904: boolean): number {
  if (unit === 'days') return Math.floor(d)
  const t = serialToDate(d, date1904)
  return unit === 'years' ? t.getUTCFullYear() : t.getUTCFullYear() * 12 + t.getUTCMonth()
}

/**
 * Where date `d` lies in days, months or years, counted on like `unitOf`, for a line drawn over dates: points stand
 * at their unit's place whatever their day in it, so a date as far into its unit as `like` is, is at that place, and
 * another as many days before or after it.
 */
export function unitsAt(d: number, like: number, unit: TimeUnit, date1904: boolean): number {
  if (unit === 'days') return d - (like - Math.floor(like))
  const years = unit === 'years'
  const into = (v: number) => {
    const t = serialToDate(v, date1904)
    const from = Date.UTC(t.getUTCFullYear(), years ? 0 : t.getUTCMonth(), 1)
    const to = Date.UTC(t.getUTCFullYear() + (years ? 1 : 0), years ? 0 : t.getUTCMonth() + 1, 1)
    return { days: (t.getTime() - from) / 86_400_000, of: (to - from) / 86_400_000 }
  }
  const at = into(d)
  return unitOf(d, unit, date1904) + (at.days - into(like).days) / at.of
}

/** the date `n` days, months or years after `d` (the day of the month kept, the last one of a shorter month) */
function addDate(d: number, n: number, unit: TimeUnit, date1904: boolean): number {
  if (unit === 'days') return Math.floor(d) + n
  const t = serialToDate(d, date1904)
  const month = t.getUTCMonth() + n * (unit === 'years' ? 12 : 1)
  const day = Math.min(t.getUTCDate(), new Date(Date.UTC(t.getUTCFullYear(), month + 1, 0)).getUTCDate())
  return Math.floor(d) + Math.round((Date.UTC(t.getUTCFullYear(), month, day) - Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), t.getUTCDate())) / 86_400_000)
}

/** the most labels a date axis is walked for */
const MAX_TICKS = 2_000

/** a date axis' ticks, `step` × `stepUnit` apart from its first date: each with its band among `units` */
export function dateTicks(first: number, units: number, unit: TimeUnit, step: number, stepUnit: TimeUnit, date1904: boolean): { i: number; date: number }[] {
  const out: { i: number; date: number }[] = []
  const u0 = unitOf(first, unit, date1904)
  for (let k = 0; k < MAX_TICKS; k++) {
    const date = addDate(first, k * step, stepUnit, date1904)
    const i = unitOf(date, unit, date1904) - u0
    // (a date no calendar has ends the walk)
    if (!(i >= 0 && i < units)) break
    out.push({ i, date })
  }
  return out
}

/** the groups of level `l` of multi-level categories: the points each one spans and its name */
export function levelSpans(levels: readonly string[][], l: number, n: number): { from: number; to: number; text: string }[] {
  const out: { from: number; to: number; text: string }[] = []
  for (let k = 0; k < n; k++) {
    // a group begins where this level or one above it has a name
    let begins = k === 0
    for (let j = l; j < levels.length && !begins; j++) begins = !!levels[j][k]
    if (begins) out.push({ from: k, to: k, text: levels[l][k] ?? '' })
    else out[out.length - 1].to = k
  }
  return out
}
