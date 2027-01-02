/**
 * An Excel chart (chart.ts `ChartModel`) drawn as a self-contained SVG picture of `w` × `h` CSS pixels, DOM-free (it
 * runs anywhere): bars and columns (clustered, stacked, 100%), lines (markers, smoothing), areas, scatter, bubbles,
 * stock (high-low lines, up-down bars), pie and doughnut, radar, and surface (seen from above, as Excel's contour
 * chart), combined on primary and secondary axes; 3D charts in their view (chart-3d.ts); axis bounds chosen the way Excel does when the file fixes none
 * (zero included, steps of 1, 2 or 5), major gridlines, tick and data labels in the series' number formats, title and
 * legend, in the colors, lines, fills (gradients and patterns too) and text looks the file gives. Text is measured
 * with the diagram renderers' widths (diagram/svg.ts), so labels are placed without a browser.
 *
 * Every chart is its own picture, so the ids of its gradients, patterns and clip path need only be unique within it.
 */
import { dict } from '../dict'
import { lineHeight, pathData, Svg, textWidth, wrap, type Paint, type Pt, type Span } from '../diagram/svg'
import { cssFont } from '../fonts'
import type { ChartAxis, ChartGroup, ChartModel, ChartSeries, ChartText, ErrorBars, Fill, FillLook, LineLook, OfPie, TextLook, Trendline } from './chart'
import { anyLabel, SURFACE_BANDS } from './chart'
import { drawCartesian3D, drawPie3D, type Room } from './chart-3d'
import { drawLabel, labelSize, oneColor, pointLabel, type LabelPlace, type PointLabel } from './chart-labels'
import { coefficient, errorLengths, fitTrend, movingAverage, shareText, type Fit } from './chart-stats'
import { everyBand, nameBeside, nameLinesIn, nameRow, nameSpace, rowHeight, turnedMax, turnedName, widestName } from './chart-names'
import { dateTicks, ellipsis, levelSpans, MAX_DAYS, overhang, placeAxis, plotLength, unitOf, unitsAt, type Hang, type TimeUnit } from './chart-axes'
import { formatValue } from './numfmt'
import { patternTile } from '../pattern'
import { cased } from './chart-caps'

export const PX = 96 / 72
const PAD = 8

export interface Box {
  x: number
  y: number
  w: number
  h: number
}

/** a value axis' scale: its bounds, step and ticks, and how a value maps to pixels along `len` */
interface Scale {
  min: number
  max: number
  ticks: number[]
  log?: number
  format?: string
}

const DASH: Record<string, number[]> = dict({
  dash: [4, 3], sysDash: [3, 1], dot: [1, 1], sysDot: [1, 1], dashDot: [4, 3, 1, 3], sysDashDot: [3, 1, 1, 1],
  lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1],
})
const dashOf = (d: string | undefined, w: number) => (d && DASH[d] ? DASH[d].map((x) => x * Math.max(1, w)).join(' ') : undefined)

/** a line's paint: its color, width and dash */
export const linePaint = (l: LineLook): Paint => ({ stroke: l.color, sw: Math.max(0.75, l.width * PX), dash: dashOf(l.dash, l.width) })

/** `v` in the number format `f`; nothing for a number that is none (a bound of 1e308 doubled): the formats take finite ones */
export const fmt = (v: number, f: string | undefined, date1904: boolean) => (Number.isFinite(v) ? formatValue(v, f || 'General', date1904).text : '')

/** a value axis' tick labels: in its format, divided by its display units */
export const tickLabels = (ticks: number[], a: ChartAxis | undefined, f: string | undefined, date1904: boolean) => ticks.map((t) => cased(fmt(a?.units ? t / a.units : t, f, date1904), a?.text?.cap))

/**
 * The most characters a chart's picture may hold. A browser lays a picture out on the main thread, for about a quarter
 * of a second a megabyte: a line chart of 100 000 points, each with its marker and label (28 MB, from a file of 4 KB
 * whose series only claim their points), held the page for seven seconds; the rings of a radar of them were 296 MB.
 * A picture past it is not finished: `renderChart` throws `PictureTooLarge` and the view shows the chart's placeholder.
 */
export const MAX_CHART_SVG = 8 * 1024 * 1024

/**
 * The most data labels and markers a chart is drawn with. Of more, every k-th point shows its own: that many overlap
 * into a band whatever their number, and are what a picture takes longest to lay out. A point's own label (`c:dLbl`)
 * is always shown.
 */
export const MAX_LABELS = 2_000
export const MAX_MARKERS = 20_000
/** the most categories with drop lines, high-low lines and up-down bars: of more, every k-th has its own */
export const MAX_RULES = 5_000
/** the most entries a legend lists (a pie's legend has one per point) */
export const MAX_LEGEND = 500

// while a chart is drawn (`renderChart` runs to its end before another starts): every which point shows its series'
// label and its marker
let labelStep = 1
let markerStep = 1

/** whether point `k` of `s` shows its data label: its own always, its series' on every `labelStep`-th point */
export const labelShown = (s: ChartSeries, k: number) => labelStep === 1 || k % labelStep === 0 || s.labels?.points?.[k] !== undefined
const markerShown = (k: number) => markerStep === 1 || k % markerStep === 0

/** a radar with more points than this has rings too close to a circle to tell, and no room for a spoke per point */
const RADAR_CORNERS = 360

// a chart's values run to tens of thousands: spread into Math.min / Math.max they exceed the engine's argument limit
/** the smallest of `xs` (Infinity for none), as Math.min */
export function lowest(xs: readonly number[]): number {
  let m = Infinity
  for (const x of xs) if (x < m) m = x
  return m
}
/** the largest of `xs` (-Infinity for none), as Math.max */
export function highest(xs: readonly number[]): number {
  let m = -Infinity
  for (const x of xs) if (x > m) m = x
  return m
}

export interface ScaleOptions {
  /** the ends and the step the file fixes */
  min?: number
  max?: number
  major?: number
  /** the most intervals there is room for */
  ticks?: number
  /**
   * What is left past the values. `lines` (columns and areas too): half their spread on the side toward zero where they
   * are close together far from it, and a twentieth past the others. `points` (a scatter chart, whose points are not
   * read from a floor): a twentieth on both sides. `none`: as `lines`, with nothing past the largest value: a radar chart,
   * 100 % stacks and 3D charts end on it. A number (bubbles): this share of what is in view on both sides, past zero too.
   */
  room?: 'lines' | 'points' | 'none' | number
}

/**
 * A value axis as Excel lays it out: zero is in view unless the values are within a sixth of the one farthest from it,
 * there is some room past them (`room`), and the step is the smallest of 1, 2 or 5 × 10ⁿ with which what is to be seen
 * takes `ticks` intervals at most, ten at most. The ends left to Excel are on the steps, counted from an end that is fixed.
 */
export function niceScale(lo: number, hi: number, opts: ScaleOptions = {}): Scale {
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) (lo = 0), (hi = 1)
  if (lo > hi) [lo, hi] = [hi, lo]
  // bounds and a step that are not numbers say nothing, nor does a maximum at the minimum
  const given = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? v : undefined)
  const fixedMin = given(opts.min)
  let fixedMax = given(opts.max)
  if (fixedMin !== undefined && fixedMax !== undefined && fixedMax <= fixedMin) fixedMax = undefined
  const room = opts.room ?? 'lines'
  // One end fixed past all the values: the axis goes from there to zero, or as far again away from it. Else a fixed end
  // stands for the values it cuts off: they take no room at the other one.
  const past = (end: number, away: number) => (end * away < 0 ? 0 : 2 * end)
  const empty = fixedMin !== undefined ? fixedMax === undefined && hi <= fixedMin : fixedMax !== undefined && lo >= fixedMax
  if (empty) (lo = fixedMin ?? past(fixedMax!, -1)), (hi = fixedMax ?? past(fixedMin!, 1))
  else (lo = fixedMin ?? lo), (hi = fixedMax ?? hi)
  if (!empty) {
    // (values all alike keep zero in view, so bars of them have a height)
    const close = lo !== hi && (lo > 0 ? lo >= (hi * 5) / 6 : hi < 0 && hi <= (lo * 5) / 6)
    const free = { lo: fixedMin === undefined, hi: fixedMax === undefined }
    if (typeof room === 'number') {
      const from = close ? lo : Math.min(0, lo)
      const to = close ? hi : Math.max(0, hi) || (lo === 0 ? 1 : 0)
      const pad = (to - from) * room
      if (free.lo) lo = Math.min(from, lo - pad)
      if (free.hi) hi = Math.max(to, hi + pad)
    } else {
      const half = close && room !== 'points' ? (hi - lo) / 2 : 0
      const floor = lo > 0 ? 'lo' : hi < 0 ? 'hi' : undefined // the side toward zero
      if (floor === 'lo' && free.lo) lo = close ? lo - half : 0
      if (floor === 'hi' && free.hi) hi = close ? hi + half : 0
      const span = room === 'none' ? 0 : (hi - lo) * 0.05
      if (free.hi && hi !== 0 && !(half && floor === 'hi')) hi += span
      if (free.lo && lo !== 0 && !(half && floor === 'lo')) lo -= span
    }
  }
  if (lo === hi) hi = lo === 0 ? 1 : lo + Math.abs(lo) * 0.1
  const most = Math.min(10, Math.max(1, Math.floor(opts.ticks ?? 6)))
  let step = given(opts.major) ?? 0
  if (step <= 0) {
    const rough = (hi - lo) / most
    const mag = 10 ** Math.floor(Math.log10(rough))
    step = ([1, 2, 5, 10].find((m) => m * mag >= rough * (1 - 1e-9)) ?? 10) * mag
  }
  const steps = Math.ceil((hi - lo) / step - 1e-9) * step
  const min = fixedMin ?? (fixedMax !== undefined ? fixedMax - steps : Math.floor(lo / step + 1e-9) * step)
  let max = fixedMax ?? (fixedMin !== undefined ? fixedMin + steps : Math.ceil(hi / step - 1e-9) * step)
  if (max <= min) max = min + step
  const ticks: number[] = []
  for (let k = 0, v = min; v <= max + step * 1e-6 && k < 200; k++, v = min + k * step) ticks.push(Math.abs(v) < step * 1e-9 ? 0 : v)
  return { min, max, ticks }
}

/** the scale of a value axis over values from `lo` to `hi`, `len` px long up the side or `across` */
export function axisScale(m: ChartModel, a: ChartAxis | undefined, [lo, hi]: [number, number], len: number, across: boolean, room: ScaleOptions['room']): Scale {
  const { size } = textOf(m, a?.text)
  const opts = { ...fixedOf(a), ticks: intervals(len, size, across), room }
  const scale = niceScale(lo, hi, opts)
  if (!across) return scale
  // Long numbers need more room side by side. (Excel goes by the bare number, not by how it is written, nor by bold.)
  const widest = highest(scale.ticks.map((v) => textWidth(String(Number(v.toPrecision(10))), size))) + size * 0.7
  return niceScale(lo, hi, { ...opts, ticks: Math.min(opts.ticks, len / widest) })
}

/** what the file fixes of a value axis */
const fixedOf = (a: ChartAxis | undefined): ScaleOptions => ({ min: a?.min, max: a?.max, major: a?.major })

/** the room an axis has past the values of the groups on it */
export function roomFor(on: ChartGroup[]): ScaleOptions['room'] {
  // (by the size bubbles may have, whatever these have)
  const bubbles = on.find((g) => g.type === 'bubble')
  if (bubbles) return (bubbles.bubbleScale ?? 100) / 600
  if (on.every((g) => g.type === 'scatter')) return 'points'
  return on.some((g) => g.grouping === 'percentStacked') ? 'none' : 'lines'
}

/**
 * How many intervals an automatic value axis of `len` px may have, as Excel allows them: labels of `size` px a line
 * apart up the side, a label's width or so apart along the bottom
 */
export function intervals(len: number, size: number, across: boolean): number {
  return across ? (len - size * 1.5) / (size * 3.75) : (len - 11) / (size * 1.22)
}

function logScale(lo: number, hi: number, base: number, opts: { min?: number; max?: number }): Scale {
  const b = base > 1 ? base : 10
  const p0 = opts.min ?? b ** Math.floor(Math.log(Math.max(lo, 1e-12)) / Math.log(b))
  const p1 = opts.max ?? b ** Math.ceil(Math.log(Math.max(hi, p0 * b)) / Math.log(b))
  const ticks: number[] = []
  for (let v = p0; v <= p1 * 1.0001 && ticks.length < 60; v *= b) ticks.push(v)
  return { min: p0, max: p1, ticks, log: b }
}

/** a log axis over `values`: its bounds from the positive ones alone (a log axis has no place for zero or less) */
function logFor(values: readonly (number | null)[], base: number, opts: { min?: number; max?: number }): Scale {
  // (one is always on it, as zero is on a linear one)
  const pos = values.filter((v): v is number => v !== null && v > 0).concat(1)
  return logScale(lowest(pos), highest(pos), base, opts)
}

/** a value a scale can place: anything on a linear one, only positive values on a log one */
const placeable = (s: Scale, v: number) => !s.log || v > 0

/** a value's position along an axis: 0 at its minimum, 1 at its maximum */
function frac(s: Scale, v: number): number {
  if (s.log) {
    const l = (x: number) => Math.log(Math.max(x, 1e-12))
    return (l(v) - l(s.min)) / (l(s.max) - l(s.min))
  }
  return (v - s.min) / (s.max - s.min)
}

/** a title's runs as lines, and the size of the largest, where they differ and each line fits `maxW` */
export function richLines(t: ChartText, maxW = Infinity): { lines: Span[][]; size: number } | undefined {
  if (!t.runs) return undefined
  let largest = t.size * PX
  const lines = t.runs.map((p) => p.map((r) => ({ text: r.text, color: r.color, size: r.size && r.size * PX, bold: r.bold, font: r.font && cssFont(r.font) })))
  for (const line of lines) {
    let w = 0
    for (const r of line) {
      largest = Math.max(largest, r.size ?? 0)
      w += textWidth(r.text, r.size ?? t.size * PX, r.bold ?? t.bold)
    }
    if (w > maxW) return undefined
  }
  return { lines, size: largest }
}

function textBlock(svg: Svg, t: ChartText, x: number, y: number, maxW: number, anchor: 'start' | 'middle' | 'end' = 'middle'): number {
  const rich = richLines(t, maxW)
  // (runs too wide for a line are wrapped as one text in the look of the first)
  const size = rich?.size ?? t.size * PX
  const lines = rich?.lines ?? wrap(t.text.split('\n'), Math.max(40, maxW), size, t.bold)
  const h = lines.length * lineHeight(size)
  svg.text(x, y + h / 2, lines, { size: rich ? t.size * PX : size, bold: t.bold, color: t.color, anchor, font: cssFont(t.font) })
  return h
}

/** a text's size in px and color: its own look over the chart's */
export const textOf = (m: ChartModel, look: TextLook | undefined) => ({ size: (look?.size ?? m.fontSize) * PX, color: look?.color ?? m.textColor, bold: look?.bold, font: cssFont(look?.font) })

// ---------------------------------------------------------------- fills: gradients and patterns

const defIds = new WeakMap<Svg, number>()

/** a pattern's tile: 8 pt, in CSS pixels */
const PATTERN_TILE = Math.round((8 * 96 * 1000) / 72) / 1000

/** the paint for a fill: its color, or a gradient or pattern defined in the picture */
export function fillPaint(svg: Svg, fill: string | null | undefined, look?: FillLook): string {
  if (!look || fill === null) return fill ?? 'none'
  const k = (defIds.get(svg) ?? 0) + 1
  defIds.set(svg, k)
  const id = `de-fill${k}`
  if (look.kind === 'gradient') {
    const stops = look.stops.map((s) => `<stop offset="${Math.round(s.pos * 1000) / 10}%" stop-color="${s.color}"/>`).join('')
    if (look.radial) svg.raw(`<defs><radialGradient id="${id}" cx="50%" cy="50%" r="70%">${stops}</radialGradient></defs>`)
    else {
      const a = (look.angle * Math.PI) / 180
      const r = (v: number) => Math.round(v * 1000) / 10
      const [x1, y1, x2, y2] = [0.5 - Math.cos(a) / 2, 0.5 - Math.sin(a) / 2, 0.5 + Math.cos(a) / 2, 0.5 + Math.sin(a) / 2]
      svg.raw(`<defs><linearGradient id="${id}" x1="${r(x1)}%" y1="${r(y1)}%" x2="${r(x2)}%" y2="${r(y2)}%">${stops}</linearGradient></defs>`)
    }
  } else {
    svg.raw(`<defs><pattern id="${id}" width="${PATTERN_TILE}" height="${PATTERN_TILE}" viewBox="0 0 8 8" patternUnits="userSpaceOnUse"><rect width="8" height="8" fill="${look.bg}"/>${patternTile(look.preset, look.fg)}</pattern></defs>`)
  }
  return `url(#${id})`
}

/** the fill point `k` of `s` has: its own (null: none), else its series' */
export function pointFill(s: ChartSeries, k: number): Fill {
  const p = s.points[k]
  if (p?.color === null) return { fill: null }
  return { fill: p?.color ?? s.fill, look: p?.look ?? (p?.color ? undefined : s.look) }
}

/** whether bar `k` of `s` is drawn otherwise when its value is negative: its own word, or its series' */
export const inverts = (s: ChartSeries, k: number): boolean => s.points[k]?.invertIfNegative ?? s.invertIfNegative
/** the color chosen for that */
export const invertFill = (s: ChartSeries, k: number): string | undefined => s.points[k]?.invertFill ?? s.invertFill

/** the outline of point `k` of `s`: its series', or its own where it has no fill */
export function pointLine(s: ChartSeries, k: number): LineLook | null {
  const p = s.points[k]
  return p?.color === null && p.line !== undefined ? p.line : s.line
}

// ---------------------------------------------------------------- markers and lines

function marker(svg: Svg, x: number, y: number, m: NonNullable<ChartSeries['marker']>) {
  const r = Math.max(1.5, (m.size * PX) / 2)
  const p: Paint = { fill: m.fill ?? 'none', stroke: m.line, sw: 1 }
  switch (m.symbol) {
    case 'circle':
    case 'dot':
      svg.circle(x, y, m.symbol === 'dot' ? r / 2 : r, p)
      break
    case 'square':
      svg.rect(x - r, y - r, r * 2, r * 2, p)
      break
    case 'diamond':
      svg.poly([[x, y - r], [x + r, y], [x, y + r], [x - r, y]], p)
      break
    case 'triangle':
      svg.poly([[x, y - r], [x + r, y + r], [x - r, y + r]], p)
      break
    case 'x':
      svg.line(x - r, y - r, x + r, y + r, { stroke: m.line ?? m.fill, sw: 1.5 }).line(x - r, y + r, x + r, y - r, { stroke: m.line ?? m.fill, sw: 1.5 })
      break
    case 'plus':
      svg.line(x - r, y, x + r, y, { stroke: m.line ?? m.fill, sw: 1.5 }).line(x, y - r, x, y + r, { stroke: m.line ?? m.fill, sw: 1.5 })
      break
    case 'star': {
      const pts: [number, number][] = []
      for (let k = 0; k < 10; k++) {
        const a = -Math.PI / 2 + (k * Math.PI) / 5
        const rr = k % 2 ? r * 0.45 : r
        pts.push([x + rr * Math.cos(a), y + rr * Math.sin(a)])
      }
      svg.poly(pts, p)
      break
    }
    case 'dash':
      svg.line(x - r, y, x + r, y, { stroke: m.line ?? m.fill, sw: 2 })
      break
    default:
      svg.circle(x, y, r, p)
  }
}

/** a line through `pts`, smoothed as Excel does (a Catmull-Rom curve) when asked */
function linePath(pts: Pt[], smooth: boolean): string {
  if (!smooth || pts.length < 3) return pathData(pts.map((p, k) => ({ c: k ? 'L' : 'M', p: [p] })))
  const cmds: { c: 'M' | 'C'; p: Pt[] }[] = [{ c: 'M', p: [pts[0]] }]
  for (let k = 0; k < pts.length - 1; k++) {
    const p0 = pts[Math.max(0, k - 1)]
    const p1 = pts[k]
    const p2 = pts[k + 1]
    const p3 = pts[Math.min(pts.length - 1, k + 2)]
    cmds.push({ c: 'C', p: [{ x: p1.x + (p2.x - p0.x) / 6, y: p1.y + (p2.y - p0.y) / 6 }, { x: p2.x - (p3.x - p1.x) / 6, y: p2.y - (p3.y - p1.y) / 6 }, p2] })
  }
  return pathData(cmds)
}

/** a group drawn as lines (its legend entries show a line and a marker) */
const lined = (g: ChartGroup) => (g.type === 'line' && !g.three) || g.type === 'scatter' || g.type === 'stock' || (g.type === 'radar' && g.radarStyle !== 'filled')

// ---------------------------------------------------------------- legend

interface LegendEntry {
  label: string
  fill?: string | null
  look?: FillLook
  /** the outline of a point without a fill: its key is that alone */
  edge?: LineLook | null
  line?: ChartSeries['line']
  marker?: ChartSeries['marker']
}

function legendEntries(m: ChartModel): LegendEntry[] {
  const g0 = m.groups[0]
  if (!g0) return []
  if (g0.type === 'surface') return surfaceBands(g0, m).map((b) => ({ label: b.label, fill: b.fill, look: b.look }))
  const deleted = new Set(m.legend?.deleted)
  const out: LegendEntry[] = []
  let k = 0
  // a pie (or one series of varied colors): the points of its first series are the entries
  const byPoint = m.groups.length === 1 && g0.varyColors
  if (byPoint) {
    const s = g0.series[0]
    for (; k < s.cats.length && out.length < MAX_LEGEND; k++)
      if (!deleted.has(k)) out.push({ label: s.cats[k], ...pointFill(s, k), edge: s.points[k]?.line })
    k = s.cats.length
  }
  const side = m.legend?.pos === 'r' || m.legend?.pos === 'l' || m.legend?.pos === 'tr'
  for (const g of byPoint ? [] : m.groups) {
    const from = out.length
    for (const s of g.series) {
      if (deleted.has(k++) || out.length >= MAX_LEGEND) continue
      out.push(lined(g) ? { label: s.name, line: s.line, marker: s.marker } : { label: s.name, fill: s.fill, look: s.look })
    }
    // stacked columns and areas listed beside the plot: from the top of the stack down; horizontal bars side by side,
    // wherever the legend is: from the top one of a cluster down, which is the last series unless the axis is reversed
    const reversed = (i: number) => !!m.axes.find((a) => a.id === g.axIds[i])?.reverse
    const stack = side && !reversed(1) && isStacked(g) && (g.type === 'area' || (g.type === 'bar' && g.dir === 'col'))
    const cluster = g.type === 'bar' && g.dir === 'bar' && !isStacked(g) && !(g.three && g.grouping === 'standard') && !reversed(0)
    if (stack || cluster) out.push(...out.splice(from).reverse())
  }
  // the trend lines' entries come after the series' (or the points')
  for (const g of m.groups)
    for (const s of g.series)
      for (const t of s.trends ?? []) if (!deleted.has(k++) && out.length < MAX_LEGEND && t.line) out.push({ label: t.name ?? trendName(t, s.name), line: t.line })
  return out
}

/** the name Excel gives a trend line in the legend */
function trendName(t: Trendline, series: string): string {
  const kind = { linear: 'Linear', log: 'Log.', poly: 'Poly.', power: 'Power', exp: 'Expon.', movingAvg: `${t.period} per. Mov. Avg.` }[t.type]
  return `${kind} (${series})`
}

/** a legend laid out: its size, and each entry's place in it, its name as the lines that fit there */
interface LegendLayout {
  w: number
  h: number
  /** `entry.label` is the name's first line, `more` the others; `key`: the room its key takes */
  at: { entry: LegendEntry; more: string[]; key: number; x: number; y: number }[]
}

/** `name` in lines of `max` px: broken at its spaces, and within a word that is longer than a line */
function nameLines(name: string, max: number, size: number, bold?: boolean): string[] {
  if (textWidth(name, size, bold) <= max) return [name]
  // no more than 1,000 characters are laid out, as a crafted name may have millions; what is left out is said by the
  // ellipsis (without half of a character of two units before it)
  const all = name.trim()
  const some = all.length > 1000 ? all.slice(0, 1000).replace(/[\uD800-\uDBFF]$/, '').trimEnd() + '…' : all
  return wrap([some.replace(/\s+/g, ' ')], max, size, bold).flatMap((line) => {
    if (textWidth(line, size, bold) <= max) return [line]
    const parts: string[] = []
    let part = ''
    let w = 0
    // (a letter keeps its marks, an emoji its skin tone and what is joined to it, and a flag its two letters)
    for (const [ch] of line.matchAll(/\p{RI}{2}|\P{M}(?:\p{M}|\p{EMod}|\u200d\P{M})*|\p{M}+/gu)) {
      const cw = textWidth(ch, size, bold)
      if (part && w + cw > max) (parts.push(part), (part = ''), (w = 0))
      part += ch
      w += cw
    }
    return [...parts, part]
  })
}

/**
 * The legend's entries below each other (`vertical`) or in rows, names longer than `max.w` in several lines. Where
 * that is taller than `max.h`, the longest names keep fewer lines, down to one, and end in an ellipsis.
 */
function layLegend(entries: LegendEntry[], vertical: boolean, size: number, max: { w: number; h: number }, bold?: boolean): LegendLayout {
  const lh = lineHeight(size)
  const wide = (line: string) => textWidth(line, size, bold)
  const names = entries.map((entry) => {
    const key = size * 0.8 * (entry.line || entry.marker ? 1.6 : 1) + 4
    const lines = nameLines(entry.label, max.w - key, size, bold)
    return { entry, key, lines, widths: lines.length > 1 ? lines.map(wide) : [wide(lines[0])] }
  })
  const lay = (most: number): LegendLayout => {
    const at: LegendLayout['at'] = []
    let [x, y, row, w] = [0, 0, 0, 0]
    for (const { entry, key, lines: all, widths } of names) {
      const cut = all.length > most
      const lines = cut ? [...all.slice(0, most - 1), ellipsis(all.slice(most - 1).join(' '), max.w - key, size, bold)] : all
      const ew = key + (cut ? Math.max(highest(widths.slice(0, most - 1)), wide(lines[most - 1])) : highest(widths)) + 12
      if (!vertical && x + ew > max.w + 1 && x > 0) (x = 0), (y += row), (row = 0)
      at.push({ entry: { ...entry, label: lines[0] }, more: lines.slice(1), key, x, y })
      const eh = lines.length * lh + 2
      if (vertical) (y += eh), (w = Math.max(w, ew))
      else (x += ew), (row = Math.max(row, eh)), (w += ew)
    }
    return { w: Math.min(max.w, w), h: y + row, at }
  }
  let most = Math.min(highest(names.map((x) => x.lines.length)), Math.max(1, Math.ceil(max.h / lh)))
  let out = lay(most)
  while (most > 1 && out.h > max.h) out = lay(--most)
  return out
}

function drawLegend(svg: Svg, layout: LegendLayout, box: Box, size: number, color: string, bold?: boolean, font?: string) {
  const sw = size * 0.8
  const lh = lineHeight(size)
  for (const { entry: e, more, key, ...at } of layout.at) {
    const x = box.x + at.x
    // the key stands at the first line
    const cy = box.y + at.y + (lh + 2) / 2
    if (e.line || e.marker) {
      if (e.line) svg.line(x, cy, x + sw * 1.6, cy, { stroke: e.line.color, sw: Math.min(3, e.line.width * PX), dash: dashOf(e.line.dash, e.line.width) })
      if (e.marker) marker(svg, x + sw * 0.8, cy, { ...e.marker, size: Math.min(e.marker.size, 7) })
      svg.text(x + sw * 1.6 + 4, cy, e.label, { size, color, bold, font })
    } else {
      svg.rect(x, cy - sw / 2, sw, sw, { fill: fillPaint(svg, e.fill, e.look), ...(e.edge && e.fill === null ? linePaint(e.edge) : {}) })
      svg.text(x + sw + 4, cy, e.label, { size, color, bold, font })
    }
    if (more.length) svg.text(x + key, cy + ((more.length + 1) * lh) / 2, more, { size, color, bold, font })
  }
}

// ---------------------------------------------------------------- pie and doughnut

/**
 * The largest radius at which the labels round a pie, those taller than a line or turned, stay in the room `half` on
 * each side of its middle; Infinity where nothing keeps it small.
 */
function pieRoom(m: ChartModel, g: ChartGroup, s: ChartSeries, half: { w: number; h: number }): number {
  const vals = s.values.map((v) => (v ? Math.abs(v) : 0))
  const round = vals.reduce((a, b) => a + b, 0)
  let a = ((g.firstSliceAng - 90) * Math.PI) / 180
  let r = Infinity
  for (let k = 0; k < Math.min(vals.length, 500); k++) {
    const sweep = (vals[k] / round) * Math.PI * 2
    const [across, up] = [Math.abs(Math.cos(a + sweep / 2)), Math.abs(Math.sin(a + sweep / 2))]
    a += sweep
    const label = vals[k] && labelShown(s, k) ? pointLabel(m, s, k, { share: vals[k] / round }, '\n') : undefined
    if (!label) continue
    const { w, h } = labelSize(label)
    const more = h - lineHeight(label.size)
    // (as `drawLabel` places it: further from the pie by half of what it is taller, above and below)
    if (more > 0.5) r = Math.min(r, (half.h + 6 - h / 2 - (more / 2) * Math.min(1, 2 * up)) / (LABEL_AT * up))
    if (label.settings.rot) r = Math.min(r, (half.w - w) / (LABEL_AT * across))
  }
  return r
}

/** where the labels outside of a pie stand, in its radii */
const LABEL_AT = 1.15

/** a pie (its first series) or a doughnut (a ring per series, the first innermost, as Excel draws them) */
function drawPie(svg: Svg, m: ChartModel, g: ChartGroup, box: Box, chart: Size) {
  if (g.ofPie) return drawOfPie(svg, m, g, g.ofPie, box, chart)
  const rings = g.type === 'doughnut' ? g.series : g.series.slice(0, 1)
  const s0 = rings[0]
  // slices are exploded only where there is one ring
  const exploded = rings.length === 1 ? Math.max(0, highest(Object.values(s0.points).map((p) => p.explosion ?? 0))) : 0
  const outside = !!s0.labels && (s0.labels.pos === 'outEnd' || s0.labels.pos === 'bestFit')
  const half = Math.min(box.w, box.h) / 2
  // (labels turned or of more than one line may take more room than the quarter, but never more than half of the pie)
  const full = half * (outside ? 0.75 : 0.92)
  const room = outside ? pieRoom(m, g, rings[rings.length - 1], { w: box.w / 2, h: box.h / 2 }) : Infinity
  const r = Math.max(4, Math.max(full / 2, Math.min(full, room)) / (1 + exploded / 100))
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const hole = g.type === 'doughnut' ? Math.min(0.9, Math.max(0.1, g.holeSize / 100)) * r : 0
  const width = (r - hole) / rings.length
  // the labels of all rings, over every slice, their colors chosen together
  const labels: { label: PointLabel; place: LabelPlace }[] = []
  rings.forEach((s, i) => drawRing(svg, m, g, s, { cx, cy, rin: hole + i * width, rout: hole + (i + 1) * width, outside: outside && i === rings.length - 1, explode: rings.length === 1, labels }))
  oneColor(m, labels)
  for (const l of labels) drawLabel(svg, m, l.label, l.place, chart)
}

/** the points of a series that a pie of pie or bar of pie takes into its second plot */
export function splitPoints(s: ChartSeries, o: OfPie): number[] {
  const n = s.values.length
  const size = s.values.map((v) => (v ? Math.abs(v) : 0))
  const all = s.values.map((_, k) => k)
  if (o.split === 'cust') return all.filter((k) => s.points[k]?.second)
  if (o.split === 'val') return all.filter((k) => size[k] < (o.at ?? 0))
  if (o.split === 'percent') {
    const total = size.reduce((a, b) => a + b, 0)
    return all.filter((k) => (size[k] / total) * 100 < (o.at ?? 0))
  }
  const last = o.split === 'pos' && o.at !== undefined ? Math.min(n, Math.max(0, Math.floor(o.at))) : Math.ceil(n / 3)
  return all.slice(n - last)
}

/** a pie with some of its points in a second pie, or a stacked column, beside it */
function drawOfPie(svg: Svg, m: ChartModel, g: ChartGroup, o: OfPie, box: Box, chart: Size) {
  const s = g.series[0]
  const n = s.values.length
  const size = s.values.map((v) => (v ? Math.abs(v) : 0))
  const total = size.reduce((a, b) => a + b, 0)
  if (!total) return
  const second = splitPoints(s, o)
  const taken = new Set(second)
  const first = s.values.map((_, k) => k).filter((k) => !taken.has(k))
  const sum = second.reduce((a, k) => a + size[k], 0)
  // the series with "Other" as the point after its last
  const all: ChartSeries = { ...s, values: [...s.values, sum], cats: [...s.cats, 'Other'] }
  const outside = !!s.labels && (s.labels.pos === 'outEnd' || s.labels.pos === 'bestFit')
  // the two plots and the gap between them, in diameters of the pie: as large as the box holds
  const k = o.size / 100
  const wide = o.bar ? k / 2 : k
  const gap = (g.gapWidth / 100) * ((1 + wide) / 2)
  const d = Math.max(8, Math.min(box.w / (1 + gap + wide), box.h / Math.max(1, k)) * (outside ? 0.75 : 0.92))
  const r = d / 2
  const cy = box.y + box.h / 2
  const left = box.x + (box.w - d * (1 + gap + wide)) / 2
  const cx = left + r
  const x2 = left + d * (1 + gap)
  const labels: { label: PointLabel; place: LabelPlace }[] = []
  const ring = { rin: 0, outside, explode: true, total, labels }
  // "Other" faces the second plot: its middle is at 3 o'clock, the rest follow it round
  const half = (sum / total) * Math.PI
  drawRing(svg, m, g, all, { ...ring, cx, cy, rout: r, order: sum ? [n, ...first] : first, start: sum ? -half : -Math.PI / 2 })
  if (sum) {
    const r2 = r * k
    if (o.lines) {
      const paint = linePaint(o.lines)
      const [tx, ty] = o.bar ? [x2, r2] : [x2 + r2, r2]
      for (const side of [-1, 1]) svg.line(cx + r * Math.cos(half), cy + side * r * Math.sin(half), tx, cy + side * ty, paint)
    }
    if (!o.bar) drawRing(svg, m, g, all, { ...ring, cx: x2 + r2, cy, rout: r2, order: second, start: -Math.PI / 2 })
    else {
      const w = r2
      let y = cy - r2
      for (const p of second) {
        if (!size[p]) continue
        const h = (size[p] / sum) * r2 * 2
        const look = pointFill(s, p)
        svg.rect(x2, y, w, h, slicePaint(svg, s, p, look))
        const label = labelShown(s, p) ? pointLabel(m, s, p, { share: size[p] / total }, '\n') : undefined
        if (label) {
          const out = outside || label.settings.pos === 'outEnd'
          const place: LabelPlace = out ? { x: x2 + w + 4, y: y + h / 2, anchor: 'start' } : { x: x2 + w / 2, y: y + h / 2, anchor: 'middle', on: { ...look, w, h } }
          labels.push({ label, place })
        }
        y += h
      }
    }
  }
  oneColor(m, labels)
  for (const l of labels) drawLabel(svg, m, l.label, l.place, chart)
}

/** how slice `k` of a pie is filled and outlined: by a white line where the file names none, but not one without a fill */
function slicePaint(svg: Svg, s: ChartSeries, k: number, own: Fill): Paint {
  const edge = pointLine(s, k)
  return { fill: fillPaint(svg, own.fill, own.look), ...(edge ? linePaint(edge) : own.fill === null ? {} : { stroke: '#ffffff', sw: 1 }) }
}

function drawRing(svg: Svg, m: ChartModel, g: ChartGroup, s: ChartSeries, o: { cx: number; cy: number; rin: number; rout: number; outside: boolean; explode: boolean; labels: { label: PointLabel; place: LabelPlace }[]; order?: number[]; start?: number; total?: number }) {
  const { cx, cy, rin, rout: r, outside } = o
  // a negative value is a slice of its magnitude, as in Excel; its label keeps the sign
  const vals = s.values.map((v) => (v ? Math.abs(v) : 0))
  // (a pie of pie draws some of the points; their shares are of them all)
  const order = o.order ?? vals.map((_, k) => k)
  const round = order.reduce((a, k) => a + vals[k], 0)
  if (!round) return
  let a = o.start ?? ((g.firstSliceAng - 90) * Math.PI) / 180
  const n = (x: number) => Math.round(x * 100) / 100
  order.forEach((k) => {
    const v = vals[k]
    if (!v) return
    const sweep = (v / round) * Math.PI * 2
    const mid = a + sweep / 2
    const off = o.explode ? ((s.points[k]?.explosion ?? 0) / 100) * r : 0
    const ox = cx + off * Math.cos(mid)
    const oy = cy + off * Math.sin(mid)
    const slice = pointFill(s, k)
    const paint = slicePaint(svg, s, k, slice)
    const at = (rr: number, ang: number): Pt => ({ x: ox + rr * Math.cos(ang), y: oy + rr * Math.sin(ang) })
    const large = sweep > Math.PI ? 1 : 0
    if (sweep >= Math.PI * 2 - 1e-6) {
      if (!rin) svg.circle(ox, oy, r, paint)
      // a whole ring: the outer circle one way round and the inner one the other way, so the inside stays open
      else
        svg.path(
          `M${n(ox + r)} ${n(oy)} A${n(r)} ${n(r)} 0 1 1 ${n(ox - r)} ${n(oy)} A${n(r)} ${n(r)} 0 1 1 ${n(ox + r)} ${n(oy)} Z M${n(ox + rin)} ${n(oy)} A${n(rin)} ${n(rin)} 0 1 0 ${n(ox - rin)} ${n(oy)} A${n(rin)} ${n(rin)} 0 1 0 ${n(ox + rin)} ${n(oy)} Z`,
          paint,
        )
    } else {
      const p1 = at(r, a)
      const p2 = at(r, a + sweep)
      const d = rin
        ? `M${n(p1.x)} ${n(p1.y)} A${n(r)} ${n(r)} 0 ${large} 1 ${n(p2.x)} ${n(p2.y)} L${n(at(rin, a + sweep).x)} ${n(at(rin, a + sweep).y)} A${n(rin)} ${n(rin)} 0 ${large} 0 ${n(at(rin, a).x)} ${n(at(rin, a).y)} Z`
        : `M${n(ox)} ${n(oy)} L${n(p1.x)} ${n(p1.y)} A${n(r)} ${n(r)} 0 ${large} 1 ${n(p2.x)} ${n(p2.y)} Z`
      svg.path(d, paint)
    }
    const label = labelShown(s, k) ? pointLabel(m, s, k, { share: v / (o.total ?? round) }, '\n') : undefined
    if (label) {
      const pos = label.settings.pos
      const out = outside || pos === 'outEnd'
      const lr = out ? r * LABEL_AT : pos === 'inEnd' ? r * 0.8 : rin ? (r + rin) / 2 : r * 0.65
      const p = at(lr, mid)
      const anchor = out ? (Math.cos(mid) >= 0 ? 'start' : 'end') : 'middle'
      // the slice's room where the label stands: its chord there, and the ring's width
      const on = out ? undefined : { ...slice, w: 2 * lr * Math.sin(Math.min(sweep, Math.PI) / 2), h: r - rin }
      o.labels.push({ label, place: { x: p.x, y: p.y, anchor, on, ...(out ? { edge: Math.sin(mid) } : {}) } })
    }
    a += sweep
  })
}

// ---------------------------------------------------------------- axes and plot

interface AxisPlan {
  axis: ChartAxis
  scale: Scale
  /** labels' formatted text */
  labels: string[]
}

export const isStacked = (g: ChartGroup) => g.grouping === 'stacked' || g.grouping === 'percentStacked'
const xValued = (g: ChartGroup) => g.type === 'scatter' || g.type === 'bubble'
/** a scatter group on the category axis of columns or lines: its X values count the categories from 1 (or are dates). Bubbles make it one of numbers */
const onCategories = (g: ChartGroup, groups: ChartGroup[]) =>
  g.type === 'scatter' && !groups.some((o) => (o.dir === 'bar' && o.type === 'bar') || (o.type === 'bubble' && o.axIds[0] === g.axIds[0])) && groups.some((o) => !xValued(o) && o.axIds[0] === g.axIds[0])

/** the extent of a group's values on its value axis: of the ends of all the parts, when stacked (shares, when 100%) */
export function extent(g: ChartGroup, blanks: ChartModel['blanks'] = 'gap'): [number, number] {
  // an empty cell is zero in surfaces and stacks, and in the others where the chart says so: the axis takes it in too
  const filled = isStacked(g) || g.type === 'surface' || blanks === 'zero'
  if (filled) g = { ...g, series: g.series.map((s) => ({ ...s, values: s.values.map((v, k) => v ?? (s.missing?.[k] ? null : 0)) })) }
  const all = isStacked(g) && g.type === 'bar' ? barEnds(g) : g.series.flatMap((s) => curved(g, s, isStacked(g) ? cumulative(g, s) : s.values))
  // (so is #N/A, but the curve of a smooth line passes over it)
  const known = all.map((v) => v ?? (filled ? 0 : null)).filter((v): v is number => v !== null)
  return known.length ? [lowest(known), highest(known)] : [0, 1]
}

/** whether a series is drawn as a smooth line: its own word, over the chart's style */
const isSmooth = (g: ChartGroup, s: ChartSeries) => !g.three && (s.smooth ?? (g.type === 'scatter' && (g.scatterStyle === 'smooth' || g.scatterStyle === 'smoothMarker')))

/**
 * `values`, and the smooth line through them (`linePath`) at a third, half and two thirds of the way between two points:
 * there Excel looks at it for the ends of its axis, and not where it turns
 */
function curved(g: ChartGroup, s: ChartSeries, values: (number | null)[]): (number | null)[] {
  const v = isSmooth(g, s) ? values.filter((x): x is number => x !== null) : []
  if (v.length < 3) return values
  const between: number[] = []
  for (let k = 0; k < v.length - 1; k++) {
    const [a, b, c, d] = [v[Math.max(0, k - 1)], v[k], v[k + 1], v[Math.min(v.length - 1, k + 2)]]
    // (added up first: a curve that comes to 0 is not a hair below it)
    between.push((21 * b + 9 * c - 2 * a - d) / 27, (9 * b + 9 * c - a - d) / 16, (9 * b + 21 * c - a - 2 * d) / 27)
  }
  return values.concat(between)
}

/** where the parts of stacked bars end: those above zero on top of each other, those below it downward */
function barEnds(g: ChartGroup): number[] {
  const ends: number[] = []
  const n = Math.max(0, highest(g.series.map((s) => s.values.length)))
  for (let k = 0; k < n; k++) {
    const total = g.grouping === 'percentStacked' ? g.series.reduce((a, s) => a + Math.abs(s.values[k] ?? 0), 0) : 1
    let p = 0
    let q = 0
    for (const s of g.series) {
      const v = (s.values[k] ?? 0) / total // (a share of nothing is no number, and is not looked at)
      ends.push(v >= 0 ? (p += v) : (q += v))
    }
  }
  return ends
}

/** a stacked line's points: each series on top of those before it */
export function cumulative(g: ChartGroup, s: ChartSeries): (number | null)[] {
  const i = g.series.indexOf(s)
  return s.values.map((v, k) => {
    if (v === null) return null
    let sum = 0
    for (let j = 0; j <= i; j++) sum += g.series[j].values[k] ?? 0
    if (g.grouping === 'percentStacked') {
      const tot = g.series.reduce((a, x) => a + Math.abs(x.values[k] ?? 0), 0)
      return tot ? sum / tot : 0
    }
    return sum
  })
}

/** the values of a series with empty cells drawn as zero, as the cells have them: the data table shows those empty */
const asInCells = new WeakMap<ChartSeries, (number | null)[]>()

/**
 * A chart with the empty cells it draws as zero filled in, for its axis, labels, trend lines and error bars as well: all
 * of one that says so, and those of stacked lines and areas in any, where the others stand on them. #N/A is zero in
 * those, in areas and the ribbons of a 3D chart (and any cell without a number in surfaces); elsewhere nothing is drawn for it, and a line passes over it.
 */
function withZeros(m: ChartModel): ChartModel {
  const zeroOf = (g: ChartGroup, s: ChartSeries): ChartSeries => {
    if (!s.values.includes(null)) return s
    const all = g.type === 'area' || (g.type === 'line' && (isStacked(g) || g.three))
    const out = { ...s, values: s.values.map((v, k) => v ?? (!all && s.missing?.[k] ? null : 0)) }
    asInCells.set(out, s.values)
    return out
  }
  return { ...m, groups: m.groups.map((g) => (m.blanks === 'zero' || (isStacked(g) && g.type !== 'bar') ? { ...g, series: g.series.map((s) => zeroOf(g, s)) } : g)) }
}

/** The chart as an SVG picture of `W` × `H` px, of `max` characters at most (`PictureTooLarge` is thrown past them). */
export function renderChart(m: ChartModel, W: number, H: number, max = MAX_CHART_SVG): string {
  // a group without series draws nothing: a pie or radar of it would have no first series to draw
  m = withZeros({ ...m, groups: m.groups.filter((g) => g.series.length) })
  let labelled = 0
  let marked = 0
  for (const g of m.groups)
    for (const s of g.series) {
      if (s.labels && anyLabel(s.labels)) labelled += s.values.length
      if (s.marker) marked += s.values.length
    }
  labelStep = Math.max(1, Math.ceil(labelled / MAX_LABELS))
  markerStep = Math.max(1, Math.ceil(marked / MAX_MARKERS))
  const svg = new Svg(max)
  svg.font = cssFont(m.font)
  // the chart area: a plain color is the picture's canvas; a gradient or pattern a rect of its own
  const round = m.rounded ? 8 : 0
  if ((m.bgLook || round) && m.bg !== null) svg.rect(0, 0, W, H, { fill: fillPaint(svg, m.bg ?? '#ffffff', m.bgLook) }, round)
  if (m.border !== null) svg.rect(0.5, 0.5, W - 1, H - 1, { stroke: m.border ?? m.gridColor, sw: 1 }, round)
  const fontSize = m.fontSize * PX
  const size = { w: W, h: H }
  chartSizes.set(svg, size)
  let top = PAD
  // a title or legend that lies over the plot takes no room from it, and is drawn last
  const over: (() => void)[] = []
  const { title } = m
  if (title?.overlay) over.push(() => textBlock(svg, title, W / 2, PAD, W - PAD * 2))
  else if (title) top += textBlock(svg, title, W / 2, PAD, W - PAD * 2) + 6
  let area: Box = { x: PAD, y: top, w: W - PAD * 2, h: H - top - PAD }

  // legend: its own strip beside the plot, unless it lies over it
  const entries = m.legend ? legendEntries(m).map((e) => ({ ...e, label: cased(e.label, m.legend!.text?.cap) })) : []
  if (m.legend && entries.length) {
    const lt = textOf(m, m.legend.text)
    const pos = m.legend.pos
    const vertical = pos === 'r' || pos === 'l' || pos === 'tr'
    // (names in several lines may take its height at the side, half of it above or below the plot)
    const most = vertical ? { w: area.w * 0.4, h: area.h } : { w: area.w, h: area.h / 2 }
    let ls = layLegend(entries, vertical, lt.size, most, lt.bold)
    // a plot the file places does not make room for them: they get what is free on that side of it
    if (m.plot && ls.at.some((x) => x.more.length)) ls = layLegend(entries, vertical, lt.size, freeBeside(svg, m, area, most, lt.size), lt.bold)
    let lb: Box
    if (pos === 't') lb = { x: area.x + (area.w - ls.w) / 2, y: area.y, w: ls.w, h: ls.h }
    else if (pos === 'b') lb = { x: area.x + (area.w - ls.w) / 2, y: area.y + area.h - ls.h, w: ls.w, h: ls.h }
    else if (pos === 'l') lb = { x: area.x, y: area.y + (area.h - ls.h) / 2, w: ls.w, h: ls.h }
    else if (pos === 'tr') lb = { x: area.x + area.w - ls.w, y: area.y, w: ls.w, h: ls.h }
    else lb = { x: area.x + area.w - ls.w, y: area.y + (area.h - ls.h) / 2, w: ls.w, h: ls.h }
    const draw = () => drawLegend(svg, ls, lb, lt.size, lt.color, lt.bold, lt.font)
    if (m.legend.overlay) over.push(draw)
    else {
      draw()
      legendBoxes.set(svg, lb)
      if (pos === 't') area = { ...area, y: area.y + ls.h + 6, h: area.h - ls.h - 6 }
      else if (pos === 'b') area = { ...area, h: area.h - ls.h - 6 }
      else if (pos === 'l') area = { ...area, x: area.x + ls.w + 8, w: area.w - ls.w - 8 }
      else area = { ...area, w: area.w - ls.w - 8 }
    }
  }
  // the plot's place where the file fixes it
  const placed = placedPlot(m, size)
  const inner = m.plot?.target === 'inner' ? placed : null
  if (placed && !inner) area = placed
  const bg = m.bgLook || m.bg === null || round ? '' : (m.bg ?? '#ffffff')

  const pie = m.groups.find((g) => g.type === 'pie' || g.type === 'doughnut')
  const radar = m.groups.find((g) => g.type === 'radar')
  const surface = m.groups.find((g) => g.type === 'surface')
  const g0 = m.groups[0]
  if (m.view3d && g0?.three) {
    if (g0.type === 'pie') drawPie3D(svg, m, g0, inner ?? area, size)
    else drawCartesian3D(svg, m, g0, area, inner)
  } else if (pie) drawPie(svg, m, pie, inner ?? area, size)
  else if (radar) drawRadar(svg, m, radar, inner ?? area, fontSize)
  else if (surface) drawSurface(svg, m, surface, area, inner, fontSize)
  else drawCartesian(svg, m, area, inner, fontSize)
  for (const draw of over) draw()
  return svg.toString(W, H, bg)
}

/** the place the file gives the plot, in px: that of its axes' box alone (`inner`), or with their labels and titles */
const placedPlot = ({ plot: p }: ChartModel, chart: Size): Box | null => p ? { x: p.x * chart.w, y: p.y * chart.h, w: p.w * chart.w, h: p.h * chart.h } : null

/**
 * The room a legend has beside a plot that the file places, `most` at most: up to the plot, or to the labels and titles
 * of its axes. Where that is too little (less than a few letters wide), each name has one line, as wide as `most`.
 */
function freeBeside(svg: Svg, m: ChartModel, area: Box, most: { w: number; h: number }, size: number): { w: number; h: number } {
  const b = placedPlot(m, chartSizes.get(svg)!)!
  const pos = m.legend!.pos
  const across = pos === 't' || pos === 'b'
  const side = pos === 't' ? 'top' : pos === 'b' ? 'bottom' : pos === 'l' ? 'left' : 'right'
  // (the labels are laid out in what the legend leaves of the chart: asked for both with none of it taken and with all)
  const rest = across ? { ...area, h: area.h - most.h } : { ...area, w: area.w - most.w }
  const taken = Math.max(...[area, rest].map((box) => roomOf(svg, m, box, b)[side]))
  const edge = { top: b.y - area.y, bottom: area.y + area.h - b.y - b.h, left: b.x - area.x, right: area.x + area.w - b.x - b.w }[side]
  if (across) return { w: most.w, h: Math.min(most.h, edge - taken - 6) }
  const w = edge - taken - 8
  return w < size * 5 ? { w: most.w, h: 0 } : { w: Math.min(most.w, w), h: most.h }
}

/** the room, in px, that the labels and titles of the axes take on each side of the plot `placed` by the file */
function roomOf(svg: Svg, m: ChartModel, area: Box, placed: Box): Room {
  const g = m.groups[0]
  const none = { left: 0, right: 0, top: 0, bottom: 0 }
  // (a pie and a radar have their labels in their box)
  if (m.plot?.target !== 'inner' || !g || m.groups.some((x) => x.type === 'pie' || x.type === 'doughnut' || x.type === 'radar')) return none
  if (m.view3d && g.three) return drawCartesian3D(svg, m, g, area, placed, true) ?? none
  const surface = m.groups.find((x) => x.type === 'surface')
  return (surface ? drawSurface(svg, m, surface, area, placed, m.fontSize * PX, true) : drawCartesian(svg, m, area, placed, m.fontSize * PX, true)) ?? none
}

/** the plot area's own fill and border, under everything drawn in it */
function plotArea(svg: Svg, m: ChartModel, b: Box) {
  if (m.plotFill === null || m.plotFill === undefined) {
    if (m.plotBorder) svg.rect(b.x, b.y, b.w, b.h, { fill: 'none', ...linePaint(m.plotBorder) })
    return
  }
  svg.rect(b.x, b.y, b.w, b.h, { fill: fillPaint(svg, m.plotFill, m.plotLook), ...(m.plotBorder ? linePaint(m.plotBorder) : {}) })
}

/** a value axis' gridline paint, or null where it has none */
export function gridPaint(m: ChartModel, a: ChartAxis): Paint | null {
  if (!a.gridlines || a.grid === null) return null
  return a.grid ? linePaint(a.grid) : { stroke: m.gridColor }
}

/** `measure`: draws nothing, and returns the room that the labels and titles take around the plot `fixed` */
function drawCartesian(svg: Svg, m: ChartModel, area: Box, fixed: Box | null, size: number, measure = false): Room | void {
  const axis = (id: string) => m.axes.find((a) => a.id === id)
  let groups = m.groups.filter((g) => g.series.length)
  const horizontal = groups.some((g) => g.type === 'bar' && g.dir === 'bar')
  // value axes and the groups on them
  const valIds = [...new Set(groups.map((g) => g.axIds[1]).filter(Boolean))]
  const plans = new Map<string, AxisPlan>()
  // the category axis drawn: the first one shown (a combination's groups each have their own), else the first
  const catGroups = groups.filter((g) => !xValued(g))
  const catAxis = catGroups.map((g) => axis(g.axIds[0])).find((a) => a && !a.deleted) ?? axis(catGroups[0]?.axIds[0] ?? '')
  const cats = catLabels(catGroups[0]?.series[0], catAxis, m.date1904)
  // (points without X values are numbered on past the last category; one with an X value can stand at a name that the
  // columns or lines have no value for)
  const points = groups.filter((g) => onCategories(g, groups))
  const numbered = catAxis?.kind === 'date' ? [] : points.flatMap((g) => g.series.filter((s) => !s.xs))
  const named = points.length ? cats.reduce((last, c, k) => (c ? k + 1 : last), 0) : 0
  const n = Math.max(1, named, highest(catGroups.flatMap((g) => g.series.map((s) => s.values.length))), highest([0, ...numbered.map((s) => s.values.reduce<number>((last, v, k) => (v === null ? last : k + 1), 0))]))
  // The length of the plot along a value axis, as Excel takes it to find the steps: less the title of the other axis and,
  // up the side, a line of labels below it (in the size of this axis' own, and there or not) and half of its first and
  // last label. The room for the names beside bars is in how many steps there may be.
  const numbers = groups.find((g) => xValued(g) && !points.includes(g))
  const under = numbers ? axis(numbers.axIds[0]) : catAxis
  const titleOf = (x: ChartAxis | undefined) => (x?.title ? lineHeight(x.title.size * PX) + 4 : 0)
  const lengthFor = (a: ChartAxis | undefined) => {
    if (horizontal) return area.w - titleOf(catAxis)
    const { size } = textOf(m, a?.text)
    return area.h - titleOf(under) - lineHeight(size) - 4 - size
  }
  // a date axis places each point at its date, a band to its base unit (a day, a month or a year): days a week
  // apart are seven bands apart, the firsts of months a band
  const dates = catAxis?.kind === 'date' ? groups.find((g) => !xValued(g))?.series[0]?.catValues : undefined
  const known = dates?.filter((v): v is number => v !== null) ?? []
  const unit = catAxis?.baseUnit ?? (known.length ? baseUnitOf(known, m.date1904) : 'days')
  const d0 = catAxis?.min ?? (known.length ? lowest(known) : 0)
  const d1 = catAxis?.max ?? (known.length ? highest(known) : 0)
  const byDate = known.length > 0 && d1 >= d0 && Number.isFinite(d0) && Number.isFinite(d1)
  const u0 = byDate ? unitOf(d0, unit, m.date1904) : 0
  // a trend line that forecasts past the categories, either way, has bands of its own
  const [before, after] = (['backward', 'forward'] as const).map((side) =>
    Math.min(MAX_FORECAST, Math.ceil(highest([0, ...catGroups.flatMap((g) => g.series.flatMap((s) => (s.trends ?? []).map((t) => (t.type === 'movingAvg' ? 0 : t[side]))))]))),
  )
  const span = byDate ? Math.max(1, Math.min(MAX_DAYS, unitOf(d1, unit, m.date1904) - u0 + 1)) : n
  const units = before + span + after
  const bandOf = (k: number) => {
    const d = byDate ? dates![k] : null
    return before + (d !== null && d !== undefined ? unitOf(d, unit, m.date1904) - u0 : k)
  }
  // trend lines and error bars, which the axes take in too. Excel fits a trend line on a date axis over the date
  // serials (forecasting in base units), one on a text axis over the categories counted 1, 2, 3
  const period = byDate ? { days: 1, months: 365.25 / 12, years: 365.25 }[unit] : 1
  const position = (k: number) => (byDate ? (dates![k] ?? null) : bandOf(k) - before + 1)
  // where the middle of band `i` is, in parts of the axis from its start: on tick marks the first and the last one are at
  // its ends. A group of a value axis of its own stands as that one says. The values under the plot have columns of one
  // width each, with the point over its middle.
  const onTicks = (g: ChartGroup | undefined) => units > 1 && (!m.table || horizontal || !!numbers) && !!g && !!axis(g.axIds[1])?.onTicks
  const share = (i: number, ticks: boolean) => (ticks ? i / (units - 1) : (i + 0.5) / units)
  // (the labels go with the group whose category axis is drawn)
  const labelTicks = onTicks(catGroups.find((g) => g.axIds[0] === catAxis?.id) ?? catGroups[0])
  // the band (and the part of one) at which such an x is drawn: a date at its unit's, as the points are
  const bandAt = (x: number) => before + (byDate ? unitsAt(x, known[0], unit, m.date1904) - u0 : x - 1)
  // that of a point, or its error bar: all dates of a month or a year stand at one place, as the values of the lines do
  const spotAt = (x: number) => (byDate && unit !== 'days' ? before + unitOf(x, unit, m.date1904) - u0 : bandAt(x))
  // scatter points among the categories: each has a place on their axis, the ones without X values those of the categories
  const among = new Set<ChartGroup>()
  groups = groups.map((g) => {
    if (!onCategories(g, groups)) return g
    const own = { ...g, series: g.series.map((s) => (s.xs ? s : { ...s, xs: s.values.map((_, k) => position(k)) })) }
    among.add(own)
    return own
  })
  const onX = (g: ChartGroup) => xValued(g) && !among.has(g)
  const derived = new Map<ChartGroup, Derived>()
  for (const g of groups) if (g.series.some((s) => s.trends || s.errors)) derived.set(g, derive(g, position, period))
  for (const id of valIds) {
    const a = axis(id)
    const on = groups.filter((g) => g.axIds[1] === id)
    const ext = on.map((g) => extent(g, m.blanks)).concat(on.map((g) => derived.get(g)).filter((d): d is Derived => !!d && d.values.length > 0).map((d) => [lowest(d.values), highest(d.values)] as [number, number]))
    const lo = lowest(ext.map((e) => e[0]))
    const hi = highest(ext.map((e) => e[1]))
    const pct = on.some((g) => g.grouping === 'percentStacked')
    const scale = a?.logBase
      ? logFor(on.flatMap((g) => g.series.flatMap((s) => s.values)), a.logBase, a)
      : axisScale(m, a, [lo, hi], lengthFor(a), horizontal || Math.abs(a?.rot ?? 0) > 45, roomFor(on))
    const f = a?.format ?? (pct ? '0%' : on[0]?.series.find((s) => s.format)?.format)
    plans.set(id, { axis: a ?? fallbackAxis(id, horizontal ? 'b' : 'l'), scale: { ...scale, format: f }, labels: tickLabels(scale.ticks, a, f, m.date1904) })
  }
  // scatter and bubbles: their x axis is a value axis too, a scale per axis (a secondary group can have its own)
  const scatter = groups.find(onX)
  const xPlans = new Map<string, AxisPlan>()
  for (const g of groups.filter(onX)) {
    const id = g.axIds[0]
    if (xPlans.has(id)) continue
    const on = groups.filter((x) => onX(x) && x.axIds[0] === id)
    const a = axis(id)
    // a series without X values is numbered 1, 2, 3, ...
    const xs = on.flatMap((x) => x.series.flatMap((s) => s.xs ?? s.values.map((_, k) => k + 1))).filter((v): v is number => v !== null)
    for (const x of on) for (const v of derived.get(x)?.xs ?? []) xs.push(v)
    let sc: Scale
    if (a?.logBase) sc = logFor(xs, a.logBase, a)
    else sc = axisScale(m, a, [lowest(xs), highest(xs)], area.w - titleOf(axis(g.axIds[1])), true, roomFor(on))
    // linked to its source: the format of the X values, never the Y values'
    const f = a?.format ?? on.flatMap((x) => x.series).find((s) => s.xFormat)?.xFormat
    xPlans.set(id, { axis: a ?? fallbackAxis(id, 'b'), scale: { ...sc, format: f }, labels: tickLabels(sc.ticks, a, f, m.date1904) })
  }
  // the first group's X axis is the one drawn
  const xPlan = scatter ? (xPlans.get(scatter.axIds[0]) ?? null) : null
  const showCats = !!cats.length && !scatter && !(catAxis?.deleted ?? false) && (catAxis?.labels ?? true)
  const primary = valIds.find((id) => !['r', 't'].includes(plans.get(id)!.axis.pos)) ?? valIds[0]
  const secondary = valIds.find((id) => id !== primary)
  const pp = plans.get(primary)
  const sp = secondary ? plans.get(secondary) : undefined

  // each axis' labels in their own size and color
  const look = (a: ChartAxis | undefined) => textOf(m, a?.text)
  const catT = look(catAxis)
  const catLh = lineHeight(catT.size)

  // where each axis stands on the other one, and its labels
  const catReverse = catAxis?.reverse ?? false
  const xOf = xPlan ?? undefined
  // the category (or X) axis crosses the value axis: zero (or the bound nearest it), or where the file says
  const crossOf = (p: AxisPlan) => (p === pp ? crossing(p.scale, catAxis ?? xOf?.axis) : baseline(p.scale))
  const crossAxis = scatter ? xOf?.axis : catAxis
  const catSide = pp ? placeAxis(frac(pp.scale, crossOf(pp)), pp.axis.reverse, crossAxis?.crosses === 'max', crossAxis?.labelPos) : placeAxis(0, false, false, undefined)
  // a value axis crosses the category axis at one of its ends (the second one at the other), or the X axis at a value
  const primaryFar = (pp?.axis.crosses === 'max') !== catReverse
  const valSide = (p: AxisPlan) => {
    if (xPlan && p === pp) return placeAxis(frac(xPlan.scale, crossing(xPlan.scale, p.axis)), xPlan.axis.reverse, p.axis.crosses === 'max', p.axis.labelPos)
    const far = p === pp ? primaryFar : xPlan ? true : !primaryFar
    const at = far !== catReverse ? 1 : 0
    return placeAxis(at, catReverse, at === 1, p.axis.labelPos)
  }

  // room for labels and axis titles
  const shows = (p: AxisPlan | undefined) => !!p && !p.axis.deleted && p.axis.labels
  const widestOf = (p: AxisPlan) => highest(p.labels.map((l) => textWidth(l, look(p.axis).size, look(p.axis).bold)))
  const turns = new Map<AxisPlan, number>()
  /**
   * The angle a value axis' labels are turned by, in radians: 0 where the file gives none, or where they are so long that
   * the plot would have too little room beside them (a number is never cut: it would read as another one).
   */
  const turn = (p: AxisPlan) => {
    const known = turns.get(p)
    if (known !== undefined) return known
    let a = ((p.axis.rot ?? 0) * Math.PI) / 180
    if (a && shows(p)) {
      const [sin, cos, lh, long] = [Math.abs(Math.sin(a)), Math.cos(a), lineHeight(look(p.axis).size), widestOf(p)]
      // (the other axis of two has its own labels on the other side. Level ones under bars would lie over each other: turned
      // they may take more of the chart)
      const [high, wide] = !pp || !sp || p === xPlan ? [horizontal ? 0.7 : 0.5, 0.5] : horizontal ? [0.35, 0.5] : [0.5, 0.35]
      if (long * sin + lh * cos > area.h * high || long * cos + lh * sin > area.w * wide) a = 0
    }
    turns.set(p, a)
    return a
  }
  /** every how many turned labels, `apart` px from each other along their axis, are written so that none lies over the next */
  const everyNth = (p: AxisPlan, apart: number, across: boolean) => {
    const [sin, cos] = [Math.abs(Math.sin(turn(p))), Math.cos(turn(p))]
    // (they are clear of each other a line apart, or one after the other)
    const [aside, along] = across ? [apart * sin, apart * cos] : [apart * cos, apart * sin]
    const n = Math.min(look(p.axis).size / Math.max(1e-6, aside), (widestOf(p) + 2) / Math.max(1e-6, along))
    return Number.isFinite(n) ? Math.max(1, Math.ceil(n)) : 1
  }
  /** beside its axis, a label that stands (nearly) upright is centered on its tick; another one has its end there */
  const centered = (p: AxisPlan) => Math.cos(turn(p)) < 0.02
  // the room they take beside an upright axis, and below or above one that lies
  const valW = (p: AxisPlan | undefined) => (shows(p) ? widestOf(p!) * Math.cos(turn(p!)) + lineHeight(look(p!.axis).size) * Math.abs(Math.sin(turn(p!))) + 6 : 0)
  const rowH = (p: AxisPlan) => (turn(p) ? widestOf(p) * Math.abs(Math.sin(turn(p))) : 0) + lineHeight(look(p.axis).size) * Math.cos(turn(p)) + 4
  // the table of values under the plot takes the place of the category labels: its first row is them
  const table = m.table && !horizontal && !scatter && cats.length ? tableLayout(m, groups, cats.length, area) : undefined
  const levels = showCats && !table && !catAxis?.oneLevel ? (catGroups[0]?.series[0]?.catLevels ?? []) : []
  // (beside horizontal bars a date axis has names of dates between the points too)
  const dateFormat = catAxis?.format ?? catGroups[0]?.series[0]?.catFormat ?? 'm/d/yyyy'
  const between = showCats && horizontal && byDate ? dateTicks(d0, span, unit, Math.ceil(span / 400), unit, m.date1904).map((t) => cased(fmt(t.date, dateFormat, m.date1904), catAxis?.text?.cap)) : []
  const catTextW = showCats ? widestName([...cats, ...between], catT) : 0
  const catW = showCats ? Math.min(area.w * 0.35, catTextW) + 6 : 0
  const levelW = levels.map((l) => Math.min(area.w * 0.2, highest(l.map((c) => textWidth(c.slice(0, 200), catT.size, catT.bold)))) + 8)
  // category labels at the angle the file gives, else as they fit (see chart-names.ts)
  const room = (area.w * 0.85) / n
  let angle = 0
  let wrapped: string[][] | null = null
  // (every how many bands of `of` px a label of `space` px has room)
  const every = (space: number, of: number) => everyBand(space, of, catAxis?.skip)
  // a date axis is labeled at regular steps over its whole span, whatever the dates of the points
  const dateLabels = (band: number, space: number): { i: number; text: string }[] => {
    const major = catAxis?.major !== undefined && catAxis.major >= 1 ? Math.floor(catAxis.major) : undefined
    let stepUnit = major ? (catAxis?.majorUnit ?? unit) : unit
    let step = major ?? every(space, band)
    // (a major unit shorter than a band would put more than one label at it)
    if (major && step * DAYS[stepUnit] < DAYS[unit]) [step, stepUnit] = [1, unit]
    // left to Excel, steps of a month and more are whole months (1, 2, 3 or 6) or years, not so many days
    if (!major && catAxis?.skip === undefined) {
      if (stepUnit === 'days' && step >= 28) [step, stepUnit] = [Math.ceil(step / 31), 'months']
      if (stepUnit === 'months' && step > 6) [step, stepUnit] = [Math.ceil(step / 12), 'years']
      else if (stepUnit === 'months' && step > 3) step = 6
    }
    const ticks = dateTicks(d0, span, unit, step, stepUnit, m.date1904)
    const k = major && ticks.length > 1 ? every(space, (ticks[1].i - ticks[0].i) * band) : 1
    return ticks.filter((_, at) => at % k === 0).map((t) => ({ i: before + t.i, text: cased(fmt(t.date, dateFormat, m.date1904), catAxis?.text?.cap) }))
  }
  const wide = (lines: string[]) => highest(lines.map((l) => textWidth(l, catT.size, catT.bold)))
  // (two that touch by less than half a pixel are two still)
  const TOUCH = 0.5
  // these labels in a row, about `need` px apart, each in one line or `wrapped` at the distance to its neighbours: fewer
  // where two of them would meet, as a date between the points can have a longer name than theirs
  const dateRow = (band: number, need: number, wrapped: boolean) => {
    let count = 0
    for (let tries = 0; ; tries++) {
      const ticks = dateLabels(band, need)
      const gaps = ticks.map((t, k) => (k ? (t.i - ticks[k - 1].i) * band : Infinity))
      const at = ticks.map((t, k) => ({ ...t, lines: wrapped ? wrap([t.text], Math.max(8, Math.min(gaps[k], gaps[k + 1] ?? Infinity) - 2), catT.size, catT.bold) : [t.text] }))
      const widths = at.map((t) => wide(t.lines))
      // how much of the distance to the last one a label and that one take, at the narrowest place
      const taken = highest([0, ...gaps.slice(1).map((gap, k) => ((widths[k] + widths[k + 1]) / 2 + (wrapped ? 2 : -TOUCH)) / Math.max(1e-6, gap))])
      // (over some months, steps of three weeks would be at any day of them, and name some months twice)
      const uneven = wrapped && !catAxis?.major && span > 90 && unit === 'days' && need < 28 * band && (need > 14 * band || ticks.some((t, k) => k > 0 && t.text === ticks[k - 1].text))
      if ((taken <= 1 && !uneven) || catAxis?.skip || tries > 20) return { at, fits: taken <= 1 }
      if (uneven) need = 28 * band
      else need = Math.max(need * taken, (Math.ceil(need / band) + 0.5) * band) * (at.length === count ? 1.2 : 1)
      count = at.length
    }
  }
  let wrappedDates: { i: number; text: string; lines: string[] }[] | null = null
  if (showCats && !horizontal && !table) {
    ;({ angle, wrapped } = nameRow(cats, catT, room, area, catAxis?.rot))
    if (wrapped && byDate) {
      // (as many as have room for their longest word)
      const word = highest(wrapped.flatMap((l) => l.flatMap((x) => x.split(' ').map((w) => textWidth(w, catT.size, catT.bold)))))
      const row = dateRow((fixed?.w ?? area.w * 0.85) / units, word + 2, true)
      if (row.fits && highest(row.at.map((t) => t.lines.length)) * catLh <= area.h * 0.4) (wrappedDates = row.at), (wrapped = row.at.map((t) => t.lines))
      else (wrapped = null), (angle = -45)
    }
  }
  const rad = (Math.abs(angle) * Math.PI) / 180
  const longest = angle ? turnedMax(angle, catT, area) : 0
  const catH = rowHeight({ angle, wrapped }, catTextW, catT, area)
  const levelH = catLh + 4
  const catThick = showCats ? (horizontal ? catW + levelW.reduce((a, b) => a + b, 0) : catH + levels.length * levelH) : 0

  // titles stand on the side of their axis' labels
  const edge = (side: ReturnType<typeof placeAxis>, across: boolean): Edge => (side.lab > 0.5 ? (across ? 'top' : 'right') : across ? 'bottom' : 'left')
  const titles: { text: ChartText; edge: Edge }[] = []
  // an axis' title, and inward of it the name of its display units
  const titled = (a: ChartAxis | undefined, e: Edge) => {
    if (!a || a.deleted) return
    for (const text of [a.title, a.unitsLabel]) if (text) titles.push({ text, edge: e })
  }
  if (horizontal) {
    titled(catAxis, edge(catSide, false))
    if (pp) titled(pp.axis, edge(valSide(pp), true))
  } else {
    if (pp) titled(pp.axis, valSide(pp).lab > 0.5 && !xPlan ? 'right' : 'left')
    if (sp) titled(sp.axis, edge(valSide(sp), false))
    titled(xPlan?.axis ?? catAxis, table ? 'bottom' : edge(catSide, true))
  }
  const titleH = (t: ChartText) => lineHeight(t.size * PX) + 4
  const titleRoom = (e: Edge) => titles.reduce((a, t) => a + (t.edge === e ? titleH(t.text) : 0), 0)

  // the labels that may reach past each edge
  const hang: Record<Edge, Hang[]> = { left: [], right: [], bottom: [], top: [] }
  const add = (across: boolean, side: ReturnType<typeof placeAxis>, t: number) => {
    if (!t) return
    hang[across ? (side.dir < 0 ? 'bottom' : 'top') : side.dir < 0 ? 'left' : 'right'].push({ t, d: side.dir < 0 ? side.lab : 1 - side.lab })
  }
  if (horizontal) {
    add(false, catSide, catThick)
    for (const p of [pp, sp]) if (p && shows(p)) add(true, valSide(p), rowH(p))
  } else {
    for (const p of [pp, sp]) if (p && shows(p)) add(false, valSide(p), valW(p))
    if (table) {
      hang.bottom.push({ t: table.height, d: 0 })
      hang.left.push({ t: table.names, d: 0 })
    } else if (xPlan) add(true, catSide, shows(xPlan) ? rowH(xPlan) : 0)
    else add(true, catSide, catThick)
    if (!sp) hang.right.push({ t: textWidth(cats.at(-1)?.slice(0, 200) ?? '', catT.size) / 3, d: 0 })
  }
  hang.top.push({ t: lineHeight(size) / 2, d: 0 })
  // the first and last labels of a value (or X) axis are centered on the plot's ends and reach past them: by half
  // their width along the plot, by half a line up it. The chart's own margin takes what it can.
  const chartSize = chartSizes.get(svg)!
  const margin: Record<Edge, number> = { left: area.x, right: chartSize.w - area.x - area.w, top: area.y, bottom: chartSize.h - area.y - area.h }
  const ends = (p: AxisPlan, across: boolean) => {
    const up = (p === xPlan ? catSide : valSide(p)).dir > 0
    const t = look(p.axis)
    const a = turn(p)
    // (a longer label beside the first or the last one may reach further than it, where they are turned)
    for (const k of a ? p.scale.ticks.keys() : new Set([0, p.scale.ticks.length - 1])) {
      if (k < 0) continue
      const f = p.axis.reverse ? 1 - frac(p.scale, p.scale.ticks[k]) : frac(p.scale, p.scale.ticks[k])
      // (bounds past what a double can tell apart give no place)
      if (!Number.isFinite(f)) continue
      const long = textWidth(p.labels[k], t.size, t.bold)
      const [sin, cos, lh] = [Math.abs(Math.sin(a)), Math.cos(a), lineHeight(t.size)]
      const half = across ? (a ? (lh / 2) * sin : long / 2) : (lh * cos + (a && centered(p) ? long * sin : 0)) / 2
      // (a turned one ends at its tick, and reaches to one side: `turnedLabel`)
      const reach = !a ? half : across ? half + long * cos : centered(p) ? half : half + long * sin
      const far = a < 0 !== up
      for (const [e, d] of across ? ([['left', f], ['right', 1 - f]] as const) : ([['bottom', f], ['top', 1 - f]] as const)) {
        const need = (e === (across ? (far ? 'left' : 'right') : far ? 'bottom' : 'top') ? reach : half) - (titleRoom(e) ? 0 : Math.min(PAD, Math.max(0, margin[e])))
        if (need > 0) hang[e].push({ t: need, d })
      }
    }
  }
  for (const p of [pp, sp]) if (p && shows(p)) ends(p, horizontal)
  // on tick marks so do those of the first and the last category
  if (showCats && labelTicks && !angle) {
    // (a name beside the plot has as many lines as are drawn below, where they fit its bar)
    const lines = (c: string) => wrap([c.slice(0, 1000)], catW - 6, catT.size, catT.bold).length
    const half = (c: string | undefined) => (horizontal ? (Math.max(1, Math.min(lines(c ?? ''), Math.floor(area.h / (units - 1) / catLh))) * catLh) / 2 : (wrapped ? Math.min(catTextW, room) : textWidth((c ?? '').slice(0, 1000), catT.size, catT.bold)) / 2)
    for (const [e, c] of flipEnds(horizontal, catReverse, cats)) {
      const need = half(c) - (titleRoom(e) ? 0 : Math.min(PAD, Math.max(0, margin[e])))
      if (need > 0) hang[e].push({ t: need, d: 0 })
    }
  }
  if (xPlan && shows(xPlan)) ends(xPlan, true)

  if (fixed && measure) {
    // turned labels, and titles longer than their axis, reach past the plot's sides too
    if (showCats && angle)
      cats.forEach((c, k) => {
        const i = bandOf(k)
        const t = Math.min(longest, textWidth(c.slice(0, 1000), catT.size, catT.bold)) * Math.cos(rad) + (catLh / 2) * Math.sin(rad)
        hang[angle < 0 ? 'left' : 'right'].push({ t, d: share(catReverse === angle < 0 ? units - 1 - i : i, labelTicks) })
      })
    for (const { text: t, edge: e } of titles)
      for (const side of e === 'top' || e === 'bottom' ? (['left', 'right'] as const) : (['top', 'bottom'] as const)) hang[side].push({ t: textWidth(t.text.slice(0, 1000), t.size * PX, t.bold) / 2, d: 0.5 })
    const past = (e: Edge) => titleRoom(e) + overhang(hang[e], e === 'left' || e === 'right' ? fixed.w : fixed.h)
    return { left: past('left'), right: past('right'), top: past('top'), bottom: past('bottom') }
  }
  let inner: Box
  if (fixed) inner = fixed
  else {
    const availW = area.w - titleRoom('left') - titleRoom('right') - 4
    const availH = area.h - titleRoom('top') - titleRoom('bottom')
    const w = plotLength(availW, hang.left, hang.right)
    const h = plotLength(availH, hang.bottom, hang.top)
    inner = { x: area.x + titleRoom('left') + overhang(hang.left, w), y: area.y + titleRoom('top') + overhang(hang.top, h), w, h }
  }

  // positions: value v of plan p, category k (its band's middle)
  const valPos = (p: AxisPlan, v: number) => {
    let f = frac(p.scale, v)
    if (p.axis.reverse) f = 1 - f
    return horizontal ? inner.x + f * inner.w : inner.y + inner.h - f * inner.h
  }
  // horizontal bars run from the bottom up, as Excel draws them
  const flip = horizontal !== catReverse
  // the middle of band `i`
  const unitMid = (i: number, ticks = labelTicks) => (horizontal ? inner.y : inner.x) + share(flip ? units - 1 - i : i, ticks) * (horizontal ? inner.h : inner.w)
  // points are joined in the order of their dates, not of their rows
  const seq = byDate ? Array.from({ length: n }, (_, k) => k).sort((a, b) => bandOf(a) - bandOf(b) || a - b) : undefined

  // turned labels near an end of the axis reach past the plot's side: it gives them the room
  if (showCats && angle && !fixed) {
    const have = angle < 0 ? inner.x - area.x : area.x + area.w - inner.x - inner.w
    let more = 0
    for (let k = 0; k < cats.length; k++) {
      // how far from that side the label's end is, in parts of the axis
      const i = bandOf(k)
      const j = share(flip === angle < 0 ? units - 1 - i : i, labelTicks)
      if (j > 0.6) continue
      const run = Math.min(longest, textWidth(cats[k].slice(0, 1000), catT.size, catT.bold)) * Math.cos(rad) + (catLh / 2) * Math.sin(rad)
      more = Math.max(more, (run - have - j * inner.w) / (1 - j))
    }
    more = Math.min(more, inner.w * 0.4)
    if (more > 0) inner = { ...inner, x: angle < 0 ? inner.x + more : inner.x, w: inner.w - more }
  }
  plotArea(svg, m, inner)
  // from the middle of one band to that of the next
  const bandOn = (ticks: boolean) => (horizontal ? inner.h : inner.w) / (ticks ? units - 1 : units)
  const band = bandOn(labelTicks)
  const xPosOf = (pl: AxisPlan) => (v: number) => inner.x + (pl.axis.reverse ? 1 - frac(pl.scale, v) : frac(pl.scale, v)) * inner.w
  const xPos = xPlan ? xPosOf(xPlan) : () => inner.x
  // a place across the plot, `u` of the way from its left (or bottom) edge
  const acrossX = (u: number) => inner.x + u * inner.w
  const acrossY = (u: number) => inner.y + inner.h - u * inner.h
  // the middle of a row of labels beside a horizontal line at `u`, `lines` of `lh` thick
  const rowY = (side: ReturnType<typeof placeAxis>, lh: number, lines = 1) => acrossY(side.lab) - side.dir * (4 + (lines * lh) / 2)

  // a tick label stays in the chart even where the file fixes the plot at its very edge
  const inChart = (at: number, half: number, len: number) => Math.min(Math.max(at, half), Math.max(half, len - half))
  const acrossLabel = (x: number, text: string, t: ReturnType<typeof look>) => inChart(x, textWidth(text, t.size, t.bold) / 2, chartSize.w)
  // the axes' labels go on a layer over the series: an axis in the middle of the plot has its labels among them
  const words = new Svg(svg.max)
  words.font = svg.font
  // a value label turned about its end next to the axis `side`, which is at its tick; about its middle where it stands upright
  // beside the axis
  const turnedLabel = (p: AxisPlan, text: string, at: number, side: ReturnType<typeof placeAxis>, across: boolean) => {
    const t = look(p.axis)
    const a = turn(p)
    const [sin, cos, lh] = [Math.abs(Math.sin(a)), Math.cos(a), lineHeight(t.size)]
    const up = side.dir > 0
    const [x, y] = across ? [at, acrossY(side.lab) - side.dir * (4 + (lh / 2) * cos)] : [acrossX(side.lab) + side.dir * (4 + (lh / 2) * sin), at]
    const anchor = across ? (a < 0 !== up ? 'end' : 'start') : centered(p) ? 'middle' : up ? 'start' : 'end'
    words.raw(`<g transform="rotate(${Math.round(p.axis.rot! * 100) / 100} ${Math.round(x)} ${Math.round(y)})">`).text(x, y, text, { ...t, anchor }).raw('</g>')
  }
  // gridlines and value labels
  for (const id of valIds) {
    const p = plans.get(id)!
    const side = valSide(p)
    const t = look(p.axis)
    const grid = gridPaint(m, p.axis)
    const nth = turn(p) ? everyNth(p, Math.abs(valPos(p, p.scale.ticks[1] ?? 0) - valPos(p, p.scale.ticks[0] ?? 0)), horizontal) : 1
    for (let k = 0; k < p.scale.ticks.length; k++) {
      const pos = valPos(p, p.scale.ticks[k])
      if (grid) horizontal ? svg.line(pos, inner.y, pos, inner.y + inner.h, grid) : svg.line(inner.x, pos, inner.x + inner.w, pos, grid)
      if (!shows(p)) continue
      if (turn(p)) k % nth || turnedLabel(p, p.labels[k], pos, side, horizontal)
      else if (horizontal) words.text(acrossLabel(pos, p.labels[k], t), rowY(side, lineHeight(t.size)), p.labels[k], { ...t, anchor: 'middle' })
      else {
        const wide = textWidth(p.labels[k], t.size, t.bold)
        const x = acrossX(side.lab) + side.dir * 4
        const within = side.dir > 0 ? Math.max(0, Math.min(x, chartSize.w - wide)) : Math.min(chartSize.w, Math.max(x, wide))
        words.text(within, inChart(pos, lineHeight(t.size) / 2, chartSize.h), p.labels[k], { ...t, anchor: side.dir > 0 ? 'start' : 'end' })
      }
    }
    // a value axis' line only where the file draws one
    if (p.axis.line && !p.axis.deleted) {
      const lp = linePaint(p.axis.line)
      if (horizontal) svg.line(inner.x, acrossY(side.line), inner.x + inner.w, acrossY(side.line), lp)
      else svg.line(acrossX(side.line), inner.y, acrossX(side.line), inner.y + inner.h, lp)
    }
  }
  if (xPlan) {
    const t = look(xPlan.axis)
    const grid = gridPaint(m, xPlan.axis)
    const nth = turn(xPlan) ? everyNth(xPlan, Math.abs(xPos(xPlan.scale.ticks[1] ?? 0) - xPos(xPlan.scale.ticks[0] ?? 0)), true) : 1
    for (let k = 0; k < xPlan.scale.ticks.length; k++) {
      const x = xPos(xPlan.scale.ticks[k])
      if (grid) svg.line(x, inner.y, x, inner.y + inner.h, grid)
      if (shows(xPlan) && turn(xPlan)) k % nth || turnedLabel(xPlan, xPlan.labels[k], x, catSide, true)
      else if (shows(xPlan)) words.text(acrossLabel(x, xPlan.labels[k], t), rowY(catSide, lineHeight(t.size)), xPlan.labels[k], { ...t, anchor: 'middle' })
    }
  }
  // category labels: flat, wrapped or turned, and every k-th where they overlap even so
  if (showCats && !table) {
    // wrapped labels were made to fit their categories: all of them are shown
    const space = horizontal ? catLh : nameSpace({ angle, wrapped }, catTextW, catT)
    let shown: { i: number; text: string; lines?: string[] }[]
    if (byDate) shown = wrappedDates ?? (angle || horizontal ? dateLabels(band, space) : dateRow(band, space, false).at)
    else {
      const k = every(space, band)
      shown = []
      for (let at = 0; at < cats.length; at += k) shown.push({ i: before + at, text: cats[at], lines: wrapped?.[at] })
    }
    const o = { size: catT.size, color: catT.color, bold: catT.bold, font: catT.font }
    const up = catSide.dir > 0
    const axisY = acrossY(catSide.lab)
    const axisX = acrossX(catSide.lab)
    // beside a plot that the file places, names have the room up to the chart's edge or the axis' title, and up to the
    // legend where it stands beside them
    const outer = levelW.reduce((a, b) => a + b, 0)
    const title = titleRoom(edge(catSide, false))
    const nameRoom = (end: number) => (fixed && horizontal ? Math.min(catTextW + 6, Math.max((end - axisX) * catSide.dir - (title && title + PAD) - 2 - outer, catT.size * 2)) : catW)
    const legend = legendBoxes.get(svg)
    const legendEnd = legend && (up ? legend.x : legend.x + legend.w)
    const toEdge = nameRoom(up ? chartSize.w : 0)
    const toLegend = legendEnd !== undefined && (legendEnd - axisX) * catSide.dir > 0 ? Math.min(toEdge, nameRoom(legendEnd)) : toEdge
    // (the outer names of several levels go over many rows: one room for all)
    const atLegend = (y: number, half: number) => legend !== undefined && y + half > legend.y && y - half < legend.y + legend.h
    const nameW = outer && shown.some((c) => atLegend(unitMid(c.i), catT.size / 2)) ? toLegend : toEdge
    let last: { x: number; w: number } | undefined
    for (const c of shown) {
      const mid = unitMid(c.i)
      if (horizontal) {
        let lines = nameBeside(c.text, catT, nameW - 6, band)
        const half = ((lines.length - 1) * catLh + catT.size) / 2
        if (nameW > toLegend && 4 + wide(lines) > toLegend - 2 && atLegend(mid, half)) lines = nameBeside(c.text, catT, toLegend - 6, band)
        words.text(axisX + catSide.dir * 4, mid, lines, { ...o, anchor: up ? 'start' : 'end' })
      } else if (angle) turnedName(words, c.text, mid, axisY, angle, o, area, up)
      else if (byDate) {
        const lines = c.lines ?? [c.text]
        const w = wide(lines)
        const x = inChart(mid, w / 2, chartSize.w)
        // (one moved in from the chart's edge, or in a plot narrower than was reckoned with, has no room beside the last)
        if (last && Math.abs(x - last.x) < (w + last.w) / 2 - TOUCH) continue
        last = { x, w }
        words.text(x, rowY(catSide, catLh, lines.length), lines, { ...o, anchor: 'middle' })
      } else if (c.lines) words.text(mid, rowY(catSide, catLh, c.lines.length), c.lines, { ...o, anchor: 'middle' })
      else words.text(acrossLabel(mid, c.text, catT), rowY(catSide, catLh), c.text, { ...o, anchor: 'middle' })
    }
    // the outer levels, each name over the categories it spans, lines between the groups
    const rule = { stroke: m.axisColor }
    let off = horizontal ? nameW : catH
    for (let l = 0; l < levels.length; l++) {
      const thick = horizontal ? levelW[l] : levelH
      for (const span of levelSpans(levels, l, Math.min(n, levels[l].length))) {
        const a = unitMid(bandOf(span.from))
        const b = unitMid(bandOf(span.to))
        const length = Math.abs(b - a) + band
        const at = (Math.min(a, b) + Math.max(a, b)) / 2
        if (band >= 2) {
          const start = Math.min(a, b) - band / 2
          // (on tick marks half a band at either end is past the plot)
          const [o0, o1] = horizontal ? [inner.y, inner.y + inner.h] : [inner.x, inner.x + inner.w]
          for (const p of [start, start + length].map((p) => (labelTicks ? Math.min(o1, Math.max(o0, p)) : p)))
            if (horizontal) svg.line(axisX, p, axisX + catSide.dir * (off + thick), p, rule)
            else svg.line(p, axisY, p, axisY - catSide.dir * (off + thick), rule)
        }
        if (!span.text || (!horizontal && length < catT.size)) continue
        if (horizontal) words.text(axisX + catSide.dir * (off + thick / 2), at, ellipsis(span.text, thick - 8, catT.size, catT.bold), { ...o, anchor: 'middle' })
        else words.text(at, axisY - catSide.dir * (off + thick / 2), ellipsis(span.text, length - 2, catT.size, catT.bold), { ...o, anchor: 'middle' })
      }
      off += thick
    }
  }
  // the category axis line, where it crosses the value axis
  const catLine = catAxis?.line === null ? null : catAxis?.line ? linePaint(catAxis.line) : { stroke: m.axisColor }
  if (pp && catLine && !(catAxis?.deleted ?? false)) {
    const pos = valPos(pp, crossOf(pp))
    horizontal ? svg.line(pos, inner.y, pos, inner.y + inner.h, catLine) : svg.line(inner.x, pos, inner.x + inner.w, pos, catLine)
  }
  // axis titles, at the chart's edges, one inward of the other
  const used: Record<Edge, number> = { left: 0, right: 0, bottom: 0, top: 0 }
  for (const { text, edge: e } of titles) {
    const s = text.size * PX
    const o = { size: s, bold: text.bold, color: text.color ?? m.textColor, anchor: 'middle' as const, font: cssFont(text.font) }
    const rich = richLines(text)
    const line = rich ? rich.lines.flat() : text.text
    const half = used[e] + lineHeight(s) / 2
    used[e] += titleH(text)
    if (e === 'bottom' || e === 'top') svg.text(inner.x + inner.w / 2, e === 'bottom' ? area.y + area.h - half : area.y + half, [line], o)
    else {
      const x = e === 'left' ? area.x + half : area.x + area.w - half
      const y = inner.y + inner.h / 2
      svg.raw(`<g transform="rotate(-90 ${Math.round(x)} ${Math.round(y)})">`).text(x, y, [line], o).raw('</g>')
    }
  }

  // the series: areas first, then bars, then lines and points on top
  const order = (g: ChartGroup) => (g.type === 'area' ? 0 : g.type === 'bar' ? 1 : g.type === 'bubble' ? 2 : 3)
  // values outside a fixed axis range stop at the plot area; the margin keeps markers on its edge whole
  const c = CLIP_MARGIN
  svg.raw(`<defs><clipPath id="de-plot"><rect x="${Math.round(inner.x - c)}" y="${Math.round(inner.y - c)}" width="${Math.round(inner.w + 2 * c)}" height="${Math.round(inner.h + 2 * c)}"/></clipPath></defs><g clip-path="url(#de-plot)">`)
  // data labels go on a layer after the clipped series: a label beside a point on the plot's edge stays whole
  const labels = new Svg(svg.max)
  labels.font = svg.font
  labelLayers.set(svg, labels)
  // where the bars of series with error bars stand
  const marks: BarMarks = new Map()
  for (const g of [...groups].sort((a, b) => order(a) - order(b))) {
    const p = plans.get(g.axIds[1]) ?? plans.get(primary)
    if (!p) continue
    const ticks = onTicks(g)
    const catMid = (k: number) => unitMid(bandOf(k), ticks)
    const band = bandOn(ticks)
    // (the labels of points on the plot's edges stay in the chart: see `drawLabel`)
    const bounds = { ...chartSize, whole: ticks }
    chartSizes.set(svg, bounds)
    // (half of the first and of the last bar is past the plot there: it is not drawn)
    const halves = ticks && (g.type === 'bar' || g.upDown)
    if (halves) svg.raw(`<defs><clipPath id="de-ticks-${groups.indexOf(g)}"><rect x="${Math.round(inner.x)}" y="${Math.round(inner.y)}" width="${Math.round(inner.w)}" height="${Math.round(inner.h)}"/></clipPath></defs><g clip-path="url(#de-ticks-${groups.indexOf(g)})">`)
    if (g.type === 'bar') drawBars(svg, m, g, p, { valPos, catMid, band, horizontal, flip, size, base: crossOf(p), marks, cut: ticks ? inner : undefined })
    else if (g.type === 'area') drawArea(svg, m, g, p, { valPos, catMid, base: crossOf(p), seq, plot: inner })
    else if (g.type === 'line' || g.type === 'stock') drawStock(svg, m, g, p, { valPos, catMid, band, size, seq, base: crossOf(p) })
    else if (among.has(g)) {
      const xPos = (x: number) => unitMid(spotAt(x), ticks)
      drawScatter(svg, m, g, p, { valPos, xPos, xLog: false, size, shown: (x) => xPos(x) >= inner.x - 0.01 && xPos(x) <= inner.x + inner.w + 0.01 })
    }
    else if (xValued(g) && xPlans.has(g.axIds[0])) {
      const xp = xPlans.get(g.axIds[0])!
      if (g.type === 'scatter') drawScatter(svg, m, g, p, { valPos, xPos: xPosOf(xp), xLog: !!xp.scale.log, size })
      else drawBubbles(svg, m, g, p, { valPos, xPos: xPosOf(xp), xLog: !!xp.scale.log, size, plot: inner })
    }
    if (halves) svg.raw('</g>')
  }
  chartSizes.set(svg, chartSize)
  // error bars and trend lines over every series
  const written: Box[] = []
  for (const [g, d] of derived) {
    const p = plans.get(g.axIds[1]) ?? plans.get(primary)
    if (!p) continue
    const xp = onX(g) ? xPlans.get(g.axIds[0]) : undefined
    // where a value `v` at `x` (the X value, the date, or the category counted from 1) is drawn
    // (`of`: it belongs to the point at this x)
    const at = (x: number, v: number, of?: number): Pt => {
      const along = xp ? xPosOf(xp)(x) : unitMid(bandAt(x) + (of === undefined ? 0 : spotAt(of) - bandAt(of)), onTicks(g))
      return horizontal ? { x: valPos(p, v), y: along } : { x: along, y: valPos(p, v) }
    }
    drawDerived(svg, m, g, d, { at, p, xp, horizontal, marks, plot: inner, position, written })
  }
  svg.raw('</g>')
  labelLayers.delete(svg)
  if (table) drawTable(words, m, table, { inner, area, cats, unitMid: (k) => unitMid(bandOf(k)), band })
  svg.raw(`<g>${words.body()}</g>`)
  svg.raw(labels.body())
}

/** the two edges of the plot that the first and the last category stand at, with their names */
function flipEnds(horizontal: boolean, reverse: boolean, cats: string[]): [Edge, string | undefined][] {
  const [first, last]: [Edge, Edge] = horizontal ? ['bottom', 'top'] : ['left', 'right']
  return reverse ? [[last, cats[0]], [first, cats.at(-1)]] : [[first, cats[0]], [last, cats.at(-1)]]
}

const CLIP_MARGIN = 6

/** the most days a unit has */
const DAYS = { days: 1, months: 31, years: 366 }

/** which end of an axis `v` is past: -1 its start, 1 its end, 0 none (nor by what rounding leaves) */
const past = (s: Scale, v: number): -1 | 0 | 1 => {
  const f = frac(s, v)
  return f < -1e-9 ? -1 : f > 1 + 1e-9 ? 1 : 0
}

/** the part of a bar from `from` to `to` that is within the axis; undefined where it is all past one end of it */
function within(s: Scale, from: number, to: number): [number, number] | undefined {
  if (!past(s, from) && !past(s, to)) return [from, to]
  const [a, b] = [from, to].map((v) => Math.min(Math.max(v, s.min), s.max))
  return a === b ? undefined : [a, b]
}

/**
 * The base unit Excel picks for dates left to it, by the smallest distance between two of them: days, or months where
 * they are all a month or more apart (the shortest one has 28 days, whatever days of the month they are), or years.
 * Never one in which two of them would stand on one spot, as the 1st and the 30th of a month.
 */
function baseUnitOf(dates: number[], date1904: boolean): TimeUnit {
  const ds = [...new Set(dates.map(Math.floor))].sort((a, b) => a - b)
  const least = lowest(ds.slice(1).map((d, k) => d - ds[k]))
  const apart = (unit: TimeUnit) => ds.every((d, k) => !k || unitOf(d, unit, date1904) !== unitOf(ds[k - 1], unit, date1904))
  return ds.length < 2 || least < 28 || !apart('months') ? 'days' : least < 365 || !apart('years') ? 'months' : 'years'
}

/** the size of the chart a picture is of, for labels moved by fractions of it */
const chartSizes = new WeakMap<Svg, Size>()
/** where its legend stands, for names beside it */
const legendBoxes = new WeakMap<Svg, Box>()
type Size = { w: number; h: number }
type Edge = keyof Room

/** while a chart's series are drawn, the layer their data labels go on (unclipped, above them) */
const labelLayers = new WeakMap<Svg, Svg>()

/** a series' categories as an axis labels them: in the axis' own number format where it has one, else as their cells show them */
export function catLabels(s: ChartSeries | undefined, a: ChartAxis | undefined, date1904: boolean): string[] {
  if (!s) return []
  const f = a?.format
  const cats = !f || !s.catValues ? s.cats : s.cats.map((c, k) => (s.catValues![k] !== null && s.catValues![k] !== undefined ? fmt(s.catValues![k]!, f, date1904) : c))
  return a?.text?.cap ? cats.map((c) => cased(c, a.text!.cap)) : cats
}

/** where the category axis crosses the value axis: as the file says (`crosses`, `crossesAt`), else zero or the bound nearest it */
function crossing(s: Scale, cat: ChartAxis | undefined): number {
  if (cat?.crossesAt !== undefined && (!s.log || cat.crossesAt > 0)) return Math.min(Math.max(cat.crossesAt, s.min), s.max)
  if (cat?.crosses === 'max') return s.max
  if (cat?.crosses === 'min') return s.min
  return baseline(s)
}

function fallbackAxis(id: string, pos: string): ChartAxis {
  return { id, kind: 'val', pos, deleted: false, reverse: false, gridlines: true, labels: true, crossAx: '', crosses: 'autoZero' }
}

interface Geo {
  valPos: (p: AxisPlan, v: number) => number
  catMid: (k: number) => number
  /** the points in the order they are joined, where it is not theirs in the series (a date axis) */
  seq?: number[]
}

/** `values` with their points' places, in the order they are joined */
const joined = <T>(values: T[], seq: number[] | undefined): [T, number][] =>
  seq ? seq.filter((k) => k < values.length).map((k) => [values[k], k]) : values.map((v, k) => [v, k])

/**
 * Draws the label of a point at `x`, `y` (with a marker or bubble of radius `r`): where the file says, else at `auto`. For
 * line, scatter, bubble and stock charts that is the right ([MS-OI29500] 21.2.2.48, of all of Office), and a label that
 * would run out of the chart there is moved in.
 */
function pointLabelAt(svg: Svg, m: ChartModel, s: ChartSeries, k: number, x: number, y: number, r = 0, auto: 'r' | 't' = 'r') {
  const shown = labelShown(s, k) ? pointLabel(m, s, k) : undefined
  if (!shown) return
  const pos = shown.settings.pos ?? auto
  const chart = chartSizes.get(svg)!
  const draw = (x: number, y: number, anchor: 'start' | 'middle' | 'end' = 'middle') => drawLabel(labelLayers.get(svg) ?? svg, m, shown, { x, y, anchor }, chart)
  const line = lineHeight(shown.size)
  const { w, h } = labelSize(shown)
  const off = r + line * 0.8 + (h - line) / 2
  if (pos === 'ctr') draw(x, y)
  else if (pos === 'b') draw(x, y + off)
  else if (pos === 'l') draw(x - r - 6, y, 'end')
  else if (pos === 'r') draw(shown.settings.pos ? x + r + 6 : Math.max(Math.min(x + r + 6, chart.w - w - 2), 0), y, 'start')
  else draw(x, y - off)
}

/** where bars and areas start: zero, or the axis bound nearest to it when the axis does not reach zero (a log axis: its minimum) */
function baseline(s: Scale): number {
  if (s.log) return s.min
  return Math.min(Math.max(0, s.min), s.max)
}

/** where each bar of a series ends: its middle across the categories and its value */
type BarMarks = Map<ChartSeries, ({ mid: number; v: number } | undefined)[]>

/** the part of a bar from `c0`, `w` wide, that is in the plot from `from`, `size` wide */
function shared(c0: number, w: number, [from, size]: [number, number]) {
  const start = Math.max(c0, from)
  return { c0: start, w: Math.min(c0 + w, from + size) - start }
}

function drawBars(svg: Svg, m: ChartModel, g: ChartGroup, p: AxisPlan, geo: Geo & { band: number; horizontal: boolean; flip: boolean; size: number; base: number; marks: BarMarks; cut?: Box }) {
  const { valPos, catMid, band, horizontal } = geo
  const stacked = isStacked(g)
  const n = stacked ? 1 : g.series.length
  const ov = Math.max(-1, Math.min(1, g.overlap / 100))
  const w = band / (n - (n - 1) * ov + g.gapWidth / 100)
  const total = n * w - (n - 1) * w * ov
  // bars grow from where the category axis crosses
  const base = geo.base
  // the side of it that the names of the categories are on: that of lower values, but where they cross at the highest one
  const names = (Math.sign(valPos(p, p.scale.min) - valPos(p, p.scale.max)) || (horizontal ? -1 : 1)) * (m.axes.find((a) => a.id === g.axIds[0])?.crosses === 'max' ? -1 : 1)
  const len = highest(g.series.map((s) => s.values.length))
  // one gradient or pattern per series (and per point with its own), shared by its bars
  const paints = g.series.map((s) => fillPaint(svg, s.fill, s.look))
  for (let k = 0; k < len; k++) {
    let posSum = 0
    let negSum = 0
    const tot = g.grouping === 'percentStacked' ? g.series.reduce((a, s) => a + Math.abs(s.values[k] ?? 0), 0) || 1 : 1
    g.series.forEach((s, i) => {
      const raw = s.values[k]
      if (raw === null || raw === undefined || !placeable(p.scale, raw)) return
      const v = raw / tot
      let from = base
      let to = v
      if (stacked) {
        from = v >= 0 ? posSum : negSum
        to = from + v
        if (v >= 0) posSum = to
        else negSum = to
      }
      const off = stacked ? 0 : i * w * (1 - ov)
      // the series of a cluster follow the category axis' direction: the first one nearest its start (a horizontal
      // bar chart's bottom)
      const c0 = geo.flip ? catMid(k) + total / 2 - off - w : catMid(k) - total / 2 + off
      if (s.errors) (geo.marks.get(s) ?? geo.marks.set(s, []).get(s)!)[k] = { mid: c0 + w / 2, v: to }
      // (a value past the axis' end has no bar, or one that stops there: its label goes with it)
      const seen = within(p.scale, from, to)
      if (!seen) return
      const [a, b] = seen.map((v) => valPos(p, v))
      const pt = s.points[k]
      const own = pointFill(s, k)
      // (no fill is none for a negative value too)
      const inverted = raw < 0 && inverts(s, k) && own.fill !== null
      const chosen = invertFill(s, k)
      const turned = chosen ?? '#ffffff'
      const fill = inverted ? turned : pt?.look || pt?.color !== undefined ? fillPaint(svg, own.fill, own.look) : paints[i]
      const edge = pointLine(s, k)
      const paint: Paint = { fill, ...(edge ? linePaint(edge) : inverted && !chosen ? { stroke: s.invertLine ?? s.fill ?? undefined } : {}) }
      if (horizontal) svg.rect(Math.min(a, b), c0, Math.abs(b - a), w, paint)
      else svg.rect(c0, Math.min(a, b), w, Math.abs(b - a), paint)
      // (on tick marks the first and the last bars are cut at the plot's edge: a label stands at what is seen of its bar)
      const part = geo.cut ? shared(c0, w, horizontal ? [geo.cut.y, geo.cut.h] : [geo.cut.x, geo.cut.w]) : { c0, w }
      const l = labelShown(s, k) && part.w > 0.5 ? pointLabel(m, s, k) : undefined
      if (l) {
        const { c0, w } = part
        // a clustered bar's label sits past its end unless the file places it; a stacked one's in its middle
        const pos = l.settings.pos ?? (stacked ? 'ctr' : 'outEnd')
        // along the bar: a and b are its base and end; dir points from the base to the end
        const dir = Math.sign(b - a) || -names
        const pad = 4
        const box = labelSize(l)
        const half = horizontal ? box.w / 2 : box.h / 2
        // (inside the end, one longer than its bar begins at the axis: it would cover the names there. Where the names are on
        // the bar's own side, as those of negative values, it reaches past the axis)
        const least = dir === names ? -Infinity : dir * valPos(p, base) + pad + half
        const at = pos === 'outEnd' ? b + dir * (pad + half) : pos === 'inEnd' ? dir * Math.max(dir * b - pad - half, least) : pos === 'inBase' ? a + dir * (pad + half) : (a + b) / 2
        const on = pos === 'outEnd' ? undefined : { ...(inverted ? { fill: turned } : own), plot: true, w: horizontal ? Math.abs(b - a) : w, h: horizontal ? w : Math.abs(b - a) }
        const place = horizontal ? { x: at, y: c0 + w / 2, on } : { x: c0 + w / 2, y: at, on }
        drawLabel(labelLayers.get(svg) ?? svg, m, l, place, chartSizes.get(svg)!)
      }
    })
  }
}

/**
 * Whether an area ends at an empty cell, straight down to the axis, as the file says of it (*Gaps*). In a stack an empty
 * cell adds nothing to those above it, and the area goes on.
 */
export const gapsAt = (m: ChartModel, g: ChartGroup) => m.blanks === 'gap' && !isStacked(g)

/** the first and last places of each run of values */
export function stretches(values: (number | null)[]): [number, number][] {
  const out: [number, number][] = []
  values.forEach((v, k) => {
    if (v === null) return
    if (k && values[k - 1] !== null) out[out.length - 1][1] = k
    else out.push([k, k])
  })
  return out
}

function drawArea(svg: Svg, m: ChartModel, g: ChartGroup, p: AxisPlan, geo: Geo & { base: number; plot: Box }) {
  const { valPos, catMid, base, plot } = geo
  let below: number[] | null = null
  // An area past an end of the axis stops there, not at the margin for markers: that would look like values below the
  // axis. Its outline has the margin on the other sides.
  const ends = new Set(g.series.flatMap((s) => (isStacked(g) ? cumulative(g, s) : s.values).map((v) => past(p.scale, v ?? 0))))
  const cut = ends.has(-1) || ends.has(1)
  // (the areas of a second axis end where that one does)
  const clip = `de-area${m.groups.indexOf(g)}`
  if (cut) {
    const [from, to] = [valPos(p, p.scale.min), valPos(p, p.scale.max)]
    const down = from < to
    const y0 = ends.has(down ? -1 : 1) ? plot.y : plot.y - CLIP_MARGIN
    const y1 = ends.has(down ? 1 : -1) ? plot.y + plot.h : plot.y + plot.h + CLIP_MARGIN
    const [x, y, w, h] = [plot.x - CLIP_MARGIN, y0, plot.w + 2 * CLIP_MARGIN, y1 - y0].map((v) => v.toFixed(2))
    svg.raw(`<defs><clipPath id="${clip}"><rect x="${x}" y="${y}" width="${w}" height="${h}"/></clipPath></defs>`)
  }
  for (const s of g.series) {
    const vals = isStacked(g) ? cumulative(g, s).map((v) => v ?? 0) : s.values.map((v) => v ?? 0)
    const at = ([v, k]: [number, number]) => [catMid(k), valPos(p, v)] as [number, number]
    const top = joined(vals, geo.seq)
    const floor = joined(below && isStacked(g) ? below : vals.map(() => base), geo.seq)
    const fill = fillPaint(svg, s.fill, s.look)
    const paint: Paint = { fill, ...(s.line ? linePaint(s.line) : {}) }
    if (cut) svg.raw(`<g clip-path="url(#${clip})">`)
    for (const [from, to] of gapsAt(m, g) ? stretches(top.map(([, k]) => s.values[k] ?? null)) : [[0, top.length - 1]]) {
      const outline = [...top.slice(from, to + 1).map(at), ...floor.slice(from, to + 1).map(at).reverse()]
      // (one value between two empty cells has no width: a line shows it is there)
      if (from === to && !s.line && fill !== 'none') svg.line(...outline[0], ...outline[1], { stroke: s.fill ?? fill, sw: 1 })
      else svg.poly(outline, paint)
    }
    if (cut) svg.raw('</g>')
    below = vals
    // a label at the top of each point's value
    if (s.labels) s.values.forEach((v, k) => {
        const l = v !== null && labelShown(s, k) ? pointLabel(m, s, k) : undefined
        if (l) drawLabel(labelLayers.get(svg) ?? svg, m, l, { x: catMid(k), y: valPos(p, vals[k]) - lineHeight(l.size) * 0.6 - (labelSize(l).h - lineHeight(l.size)) / 2 }, chartSizes.get(svg)!)
      })
  }
  if (g.dropLines) drawDropLines(svg, g, p, geo)
}

/** a line from the category axis to the highest value of each category */
function drawDropLines(svg: Svg, g: ChartGroup, p: AxisPlan, geo: Geo & { base: number }) {
  const all = g.series.map((s) => (isStacked(g) ? cumulative(g, s) : s.values))
  const n = Math.max(0, highest(all.map((v) => v.length)))
  const paint = linePaint(g.dropLines!)
  for (let k = 0; k < n; k += Math.ceil(n / MAX_RULES)) {
    const vs = all.map((v) => v[k]).filter((v): v is number => v !== null && v !== undefined && placeable(p.scale, v))
    if (vs.length) svg.line(geo.catMid(k), geo.valPos(p, geo.base), geo.catMid(k), geo.valPos(p, highest(vs)), paint)
  }
}

function drawLines(svg: Svg, m: ChartModel, g: ChartGroup, p: AxisPlan, geo: Geo & { size: number }) {
  const { valPos, catMid } = geo
  for (const s of g.series) {
    // an empty cell is a gap in the line, or spanned, as the chart says; a value a log axis cannot place is a gap
    const vals = (isStacked(g) ? cumulative(g, s) : s.values).map((v) => (v !== null && placeable(p.scale, v) ? v : null))
    const runs: Pt[][] = [[]]
    for (const [v, k] of joined(vals, geo.seq)) {
      if (v === null) {
        // (where empty cells are zero, one left is #N/A)
        if (m.blanks === 'gap' || s.values[k] !== null) runs.push([])
      } else runs[runs.length - 1].push({ x: catMid(k), y: valPos(p, v) })
    }
    if (s.line) for (const run of runs) if (run.length > 1) svg.path(linePath(run, !!s.smooth), linePaint(s.line))
    vals.forEach((v, k) => {
      if (v === null) return
      const x = catMid(k)
      const y = valPos(p, v)
      if (s.marker && markerShown(k)) marker(svg, x, y, s.marker)
      if (s.labels) pointLabelAt(svg, m, s, k, x, y)
    })
  }
}

/** a stock chart: each category's high-low line, its up-down bar from the first series to the last, then the series */
function drawStock(svg: Svg, m: ChartModel, g: ChartGroup, p: AxisPlan, geo: Geo & { band: number; size: number; base: number }) {
  const { valPos, catMid, band } = geo
  const n = g.hiLow || g.upDown || g.dropLines ? Math.max(0, highest(g.series.map((s) => s.values.length))) : 0
  if (g.dropLines) drawDropLines(svg, g, p, geo)
  for (let k = 0; k < n; k += Math.ceil(n / MAX_RULES)) {
    const vs = g.series.map((s) => s.values[k]).filter((v): v is number => v !== null && v !== undefined)
    if (!vs.length) continue
    const x = catMid(k)
    if (g.hiLow) svg.line(x, valPos(p, highest(vs)), x, valPos(p, lowest(vs)), linePaint(g.hiLow))
    const open = g.series[0]?.values[k]
    const close = g.series.at(-1)?.values[k]
    if (g.upDown && g.series.length > 1 && open !== null && open !== undefined && close !== null && close !== undefined) {
      const seen = within(p.scale, open, close)
      if (!seen) continue
      const bar = close >= open ? g.upDown.up : g.upDown.down
      const w = band / (1 + g.upDown.gapWidth / 100)
      const [a, b] = seen.map((v) => valPos(p, v))
      svg.rect(x - w / 2, Math.min(a, b), w, Math.max(1, Math.abs(b - a)), { fill: fillPaint(svg, bar.fill, bar.look), ...(bar.line ? linePaint(bar.line) : {}) })
    }
  }
  drawLines(svg, m, g, p, geo)
}

function drawScatter(svg: Svg, m: ChartModel, g: ChartGroup, p: AxisPlan, geo: { valPos: Geo['valPos']; xPos: (v: number) => number; xLog: boolean; size: number; shown?: (x: number) => boolean }) {
  const { valPos, xPos, xLog, shown } = geo
  const lines = g.scatterStyle !== 'marker' && g.scatterStyle !== 'none'
  for (const s of g.series) {
    const pts: (Pt & { k: number })[] = []
    // the line's runs: an empty Y cell breaks it unless the chart spans blanks
    const runs: Pt[][] = [[]]
    s.values.forEach((v, k) => {
      // without X values the points are numbered; with them, a point missing its X is not drawn
      const xv = s.xs ? s.xs[k] : k + 1
      if (v === null || xv === null || xv === undefined) {
        if (v === null && m.blanks === 'gap') runs.push([])
        return
      }
      // a log axis has no place for zero or less
      if (!placeable(p.scale, v) || (xLog && xv <= 0)) return
      const pt = { x: xPos(xv), y: valPos(p, v), k }
      // (one past the categories has no place: the line goes there, and ends with the plot)
      if (!shown || shown(xv)) pts.push(pt)
      runs[runs.length - 1].push(pt)
    })
    if (lines && s.line) for (const run of runs) if (run.length > 1) svg.path(linePath(run, isSmooth(g, s)), linePaint(s.line))
    pts.forEach((pt) => {
      if (s.marker && markerShown(pt.k)) marker(svg, pt.x, pt.y, s.marker)
      if (s.labels) pointLabelAt(svg, m, s, pt.k, pt.x, pt.y)
    })
  }
}

/**
 * Bubbles: the largest of the chart a quarter of the plot's smaller side across at a scale of 100 %, the others by area
 * (or width) in proportion; larger ones drawn first so smaller ones stay in view. A negative size is drawn as an
 * outline where the chart shows negative bubbles, else not at all.
 */
function drawBubbles(svg: Svg, m: ChartModel, g: ChartGroup, p: AxisPlan, geo: { valPos: Geo['valPos']; xPos: (v: number) => number; xLog: boolean; size: number; plot: Box }) {
  const { valPos, xPos, xLog, plot } = geo
  const biggest = Math.max(0, highest(g.series.flatMap((s) => (s.sizes ?? []).map((z) => Math.abs(z ?? 0)))))
  if (!biggest) return
  const maxR = ((Math.min(plot.w, plot.h) / 4) * ((g.bubbleScale ?? 100) / 100)) / 2
  const radius = (z: number) => (g.sizeRepresents === 'w' ? (maxR * Math.abs(z)) / biggest : maxR * Math.sqrt(Math.abs(z) / biggest))
  for (const s of g.series) {
    const paint = fillPaint(svg, s.fill, s.look)
    const pts: { x: number; y: number; r: number; k: number; neg: boolean }[] = []
    s.values.forEach((v, k) => {
      const xv = s.xs ? s.xs[k] : k + 1
      const z = s.sizes?.[k]
      if (v === null || xv === null || xv === undefined || z === null || z === undefined || z === 0) return
      if (z < 0 && !g.showNegBubbles) return
      if (!placeable(p.scale, v) || (xLog && xv <= 0)) return
      pts.push({ x: xPos(xv), y: valPos(p, v), r: Math.max(1, radius(z)), k, neg: z < 0 })
    })
    pts.sort((a, b) => b.r - a.r)
    for (const pt of pts) {
      const p = s.points[pt.k]
      const own = pointFill(s, pt.k)
      const fill = pt.neg ? 'none' : p?.look || p?.color !== undefined ? fillPaint(svg, own.fill, own.look) : paint
      const edge = pointLine(s, pt.k)
      const outline = edge ? linePaint(edge) : {}
      svg.circle(pt.x, pt.y, pt.r, { fill, ...outline, ...(pt.neg && p?.color !== null ? { stroke: s.fill ?? m.textColor } : {}) })
      if (s.labels) pointLabelAt(svg, m, s, pt.k, pt.x, pt.y, pt.r)
    }
  }
}

// ---------------------------------------------------------------- trend lines, error bars, data table

/** the most categories a trend line forecasts past either end */
const MAX_FORECAST = 10_000
/** the points a fitted curve is drawn through */
const CURVE = 100

/** what a group's series add to their values: curves, error bars, and the extremes of both for the axes */
interface Derived {
  trends: { s: ChartSeries; t: Trendline; pts: { x: number; y: number }[]; fit: Fit | null }[]
  errors: { s: ChartSeries; e: ErrorBars; bars: ReturnType<typeof errorLengths> }[]
  values: number[]
  xs: number[]
}

function derive(g: ChartGroup, position: (k: number) => number | null, period: number): Derived {
  const out: Derived = { trends: [], errors: [], values: [], xs: [] }
  for (const s of g.series) {
    // the points a trend goes through: their X values, or their places among the categories counted from 1
    const at = (k: number) => (xValued(g) ? (s.xs ? s.xs[k] : k + 1) : position(k))
    const x: number[] = []
    const y: number[] = []
    const all: { x: number; y: number | null }[] = []
    s.values.forEach((v, k) => {
      const xv = at(k)
      if (xv === null || xv === undefined) return
      all.push({ x: xv, y: v })
      if (v !== null) (x.push(xv), y.push(v))
    })
    for (const t of s.trends ?? []) {
      let pts: { x: number; y: number }[] = []
      let fit: Fit | null = null
      if (t.type === 'movingAvg') {
        const sorted = [...all].sort((a, b) => a.x - b.x)
        pts = movingAverage(sorted.map((p) => p.x), sorted.map((p) => p.y), t.period)
      } else if ((fit = fitTrend(t, x, y))) {
        // (a forecast over categories ends with the bands it has; a logarithm has no place for x of zero or less)
        const reach = xValued(g) ? Infinity : MAX_FORECAST
        const step = xValued(g) ? 1 : period
        let from = lowest(x) - Math.min(t.backward, reach) * step
        if (from <= 0 && (t.type === 'log' || t.type === 'power')) from = Math.min(lowest(x), 0.5)
        const to = highest(x) + Math.min(t.forward, reach) * step
        const steps = t.type === 'linear' ? 1 : CURVE
        for (let i = 0; i <= steps; i++) {
          const xv = from + ((to - from) * i) / steps
          const v = fit.at(xv)
          if (Number.isFinite(v) && Math.abs(v) < 1e300) pts.push({ x: xv, y: v })
        }
      }
      out.trends.push({ s, t, pts, fit })
      for (const p of pts) (out.values.push(p.y), out.xs.push(p.x))
    }
    for (const e of s.errors ?? []) {
      const along = e.dir === 'x' ? s.values.map((_, k) => at(k) ?? null) : s.values
      const bars = errorLengths(e, along)
      out.errors.push({ s, e, bars })
      const stacked = !xValued(g) && isStacked(g) ? cumulative(g, s) : undefined
      bars.forEach((b, k) => {
        if (!b) return
        const centre = b.at ?? (stacked ?? along)[k]
        if (centre === null || centre === undefined) return
        ;(e.dir === 'x' ? out.xs : out.values).push(centre - b.minus, centre + b.plus)
      })
    }
  }
  if (!xValued(g)) out.xs = []
  return out
}

interface DerivedGeo {
  at: (x: number, v: number, of?: number) => Pt
  p: AxisPlan
  xp?: AxisPlan
  horizontal: boolean
  marks: BarMarks
  plot: Box
  /** the equations written so far, of every group */
  written: Box[]
  /** point `k`'s place among the categories, counted from 1 */
  position: (k: number) => number | null
}

function drawDerived(svg: Svg, m: ChartModel, g: ChartGroup, d: Derived, geo: DerivedGeo) {
  const { at, p, xp, horizontal, marks, plot } = geo
  const layer = labelLayers.get(svg) ?? svg
  for (const { s, e, bars } of d.errors) {
    if (!e.line) continue
    const paint = linePaint(e.line)
    const stacked = !xp && isStacked(g) ? cumulative(g, s) : undefined
    // (three lines each: of more, every k-th point shows its own)
    const every = Math.ceil(bars.length / MAX_LABELS)
    bars.forEach((b, k) => {
      if (!b || !(b.minus || b.plus) || k % every) return
      const x = xValued(g) ? (s.xs ? s.xs[k] : k + 1) : geo.position(k)
      const mark = marks.get(s)?.[k]
      const v = mark?.v ?? (stacked ? stacked[k] : s.values[k])
      if (x === null || x === undefined || v === null || v === undefined) return
      const centre = e.dir === 'x' ? x : (b.at ?? v)
      const to = [centre - b.minus, centre + b.plus]
      // (a bar's stops with it at the axis' end, and has no cap there)
      const seen = mark ? within(p.scale, to[0], to[1]) : to
      if (!seen) return
      const ends = seen.map((end) => {
        const pt = e.dir === 'x' ? at(end, v, x) : at(x, end, x)
        // a bar's error bar stands on the bar, not on its category's middle
        if (mark) horizontal ? (pt.y = mark.mid) : (pt.x = mark.mid)
        return pt
      })
      if (!ends.every((end) => Number.isFinite(end.x) && Number.isFinite(end.y))) return
      if ((e.dir === 'y' && !placeable(p.scale, centre - b.minus)) || (xp && !placeable(xp.scale, e.dir === 'x' ? centre - b.minus : x))) return
      svg.line(ends[0].x, ends[0].y, ends[1].x, ends[1].y, paint)
      if (!e.cap) return
      const upright = (e.dir === 'y') !== horizontal
      for (const [side, end] of ends.entries()) {
        if (e.side === (side ? 'minus' : 'plus') || (mark && past(p.scale, to[side]))) continue
        svg.line(end.x - (upright ? 4 : 0), end.y - (upright ? 0 : 4), end.x + (upright ? 4 : 0), end.y + (upright ? 0 : 4), paint)
      }
    })
  }
  for (const { t, pts, fit } of d.trends) {
    const drawn = pts.filter((q) => placeable(p.scale, q.y) && (!xp || placeable(xp.scale, q.x))).map((q) => at(q.x, q.y))
    if (t.line && drawn.length > 1) svg.path(linePath(drawn, false), linePaint(t.line))
    if (!fit || !drawn.length || !(t.equation || t.rSquared)) continue
    const own = t.format && ((v: number) => fmt(v, t.format, m.date1904))
    const look = textOf(m, t.text)
    const equation = t.equation ? broken(cased(fit.equation(own || coefficient), t.text?.cap), plot.w, look) : []
    const lines = [...equation, ...(t.rSquared ? [cased(`R² = ${own ? own(fit.r2) : shareText(fit.r2)}`, t.text?.cap)] : [])]
    const end = drawn[drawn.length - 1]
    // by the line's end, kept inside the plot
    const high = lines.length * lineHeight(look.size)
    const x = Math.min(plot.x + plot.w, Math.max(plot.x + highest(lines.map((l) => textWidth(l, look.size, look.bold))), end.x))
    const y = Math.min(plot.y + plot.h - high / 2, Math.max(plot.y + high / 2, end.y - high / 2 - 4))
    const wide = highest(lines.map((l) => textWidth(l, look.size, look.bold)))
    layer.text(x, clearOf(geo.written, { x0: x - wide, x1: x, y: y, h: high }, plot), lines, { ...look, anchor: 'end' })
  }
}

/** an equation in lines no wider than `room`, each but the first beginning with the sign of a term */
function broken(equation: string, room: number, look: ReturnType<typeof textOf>): string[] {
  const out: string[] = []
  for (const term of equation.split(/ (?=[+-] )/)) {
    const line = out.length ? `${out[out.length - 1]} ${term}` : term
    if (out.length && textWidth(line, look.size, look.bold) <= room) out[out.length - 1] = line
    else out.push(term)
  }
  return out
}

/** the most equations kept clear of each other: more of them than that cannot be read whatever their places */
const MAX_CLEAR = 32

/**
 * The height at which a trend line's equation stands clear of those written before it (`written`, which takes it in):
 * its own `y`, else the nearest place above or below one of them inside the plot; its own where there is none.
 */
function clearOf(written: Box[], label: { x0: number; x1: number; y: number; h: number }, plot: Box): number {
  const { x0, x1, y, h } = label
  if (written.length >= MAX_CLEAR) return y
  const free = (at: number) => written.every((b) => x1 <= b.x || x0 >= b.x + b.w || at + h / 2 <= b.y || at - h / 2 >= b.y + b.h)
  let best = y
  if (!free(y)) {
    const near = written
      .flatMap((b) => [b.y - h / 2 - 1, b.y + b.h + h / 2 + 1])
      .filter((at) => at - h / 2 >= plot.y && at + h / 2 <= plot.y + plot.h && free(at))
      .sort((a, b) => Math.abs(a - y) - Math.abs(b - y))
    best = near[0] ?? y
  }
  written.push({ x: x0, y: best - h / 2, w: x1 - x0, h })
  return best
}

/** the most cells a data table is drawn with */
const MAX_TABLE_CELLS = 2_000

interface TableLayout {
  rows: ChartSeries[]
  row: number
  height: number
  /** the width of the first column: the series' keys and names */
  names: number
}

/** the room a data table takes under the plot; undefined where it would not fit, and is left out */
function tableLayout(m: ChartModel, groups: ChartGroup[], columns: number, area: Box): TableLayout | undefined {
  const rows = groups.flatMap((g) => g.series)
  const look = textOf(m, m.table!.text)
  const row = lineHeight(look.size) + 4
  const height = (rows.length + 1) * row
  if ((rows.length + 1) * columns > MAX_TABLE_CELLS || height > area.h * 0.7) return undefined
  const names = Math.min(area.w * 0.3, highest(rows.map((s) => textWidth(cased(s.name.slice(0, 200), m.table!.text?.cap), look.size, look.bold))) + (m.table!.keys ? look.size + 6 : 0) + 8)
  return { rows, row, height, names }
}

function drawTable(svg: Svg, m: ChartModel, t: TableLayout, geo: { inner: Box; area: Box; cats: string[]; unitMid: (k: number) => number; band: number }) {
  const { inner, cats, unitMid, band } = geo
  const spec = m.table!
  const look = textOf(m, spec.text)
  const top = inner.y + inner.h
  const left = inner.x - t.names
  const right = inner.x + inner.w
  const cell = (text: string, x: number, y: number, width: number) => svg.text(x, y, ellipsis(cased(text, spec.text?.cap), Math.max(4, width - 4), look.size, look.bold), { ...look, anchor: 'middle' })
  cats.forEach((c, k) => cell(c, unitMid(k), top + t.row / 2, band))
  t.rows.forEach((s, i) => {
    const y = top + (i + 1.5) * t.row
    let x = left + 4
    if (spec.keys) {
      const sw = look.size * 0.8
      if (s.line && !s.fill) svg.line(x, y, x + sw, y, linePaint(s.line))
      else svg.rect(x, y - sw / 2, sw, sw, { fill: fillPaint(svg, s.fill, s.look) })
      x += look.size + 6
    }
    svg.text(x, y, ellipsis(cased(s.name, spec.text?.cap), Math.max(4, inner.x - x - 2), look.size, look.bold), look)
    cats.forEach((_, k) => {
      const v = (asInCells.get(s) ?? s.values)[k]
      if (v !== null && v !== undefined) cell(fmt(v, s.format, m.date1904), unitMid(k), y, band)
    })
  })
  if (!spec.line) return
  const paint = linePaint(spec.line)
  const bottom = top + t.height
  // (the first row has no names: its first cell is left open)
  if (spec.horizontal) for (let i = 1; i <= t.rows.length; i++) svg.line(left, top + i * t.row, right, top + i * t.row, paint)
  if (spec.vertical) for (let i = 1; i < Math.round(inner.w / band); i++) svg.line(inner.x + i * band, top, inner.x + i * band, bottom, paint)
  if (spec.outline) {
    for (const [x1, y1, x2, y2] of [[inner.x, top, right, top], [left, top + t.row, left, bottom], [right, top, right, bottom], [left, bottom, right, bottom], [left, top + t.row, inner.x, top + t.row], [inner.x, top, inner.x, bottom]])
      svg.line(x1, y1, x2, y2, paint)
  }
}

// ---------------------------------------------------------------- radar

/** a radar: a spoke per category from 12 o'clock clockwise, the value axis along the spokes and rings at its ticks */
function drawRadar(svg: Svg, m: ChartModel, g: ChartGroup, box: Box, size: number) {
  const a = m.axes.find((x) => x.id === g.axIds[1])
  const catAxis = m.axes.find((x) => x.id === g.axIds[0])
  const cats = (g.series[0]?.cats ?? []).map((c) => cased(c, catAxis?.text?.cap))
  const n = Math.max(3, highest(g.series.map((s) => s.values.length)))
  const catT = textOf(m, catAxis?.text)
  const valT = textOf(m, a?.text)
  const showCats = !(catAxis?.deleted ?? false) && (catAxis?.labels ?? true)
  const ang = (k: number) => -Math.PI / 2 + (2 * Math.PI * k) / n
  // (as many labels as corners at most: every k-th of more)
  const every = Math.ceil(n / RADAR_CORNERS)
  // the names in lines of a quarter of the width at most, as PowerPoint breaks them: those at the sides take their width
  // from the radar, those over and under it their height
  const lh = lineHeight(catT.size)
  const names = showCats ? cats.map((c, k) => (k % every ? [] : nameLinesIn(c, catT, Math.max(8, box.w / 4)))) : []
  const beside = (k: number) => Math.abs(Math.cos(ang(k))) >= 0.2
  const labelW = highest([0, ...names.flatMap((l, k) => (beside(k) ? l.map((x) => textWidth(x, catT.size, catT.bold)) : []))])
  const labelH = highest([1, ...names.map((l, k) => (beside(k) ? 1 : l.length))]) * lh
  const R = Math.max(10, Math.min(box.w / 2 - labelW - 8, box.h / 2 - labelH - 6))
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const all = g.series.flatMap((s) => s.values).filter((v): v is number => v !== null)
  const scale = niceScale(all.length ? lowest(all) : 0, all.length ? highest(all) : 1, { ...fixedOf(a), ticks: (R + valT.size * 1.5) / (valT.size * 1.32), room: 'none' })
  const f = a?.format ?? g.series.find((s) => s.format)?.format
  const at = (k: number, v: number): [number, number] => {
    const r = Math.max(0, Math.min(1, frac(scale, v))) * R
    return [cx + r * Math.cos(ang(k)), cy + r * Math.sin(ang(k))]
  }
  // a ring has a corner per point: past `RADAR_CORNERS` it is drawn as the circle it looks like, and the spokes (one per
  // point, a solid disk of them) are left out, so the rings of a series of 100 000 points are not 100 000 corners each
  const round = n > RADAR_CORNERS
  const ring = (v: number, p: Paint) => (round ? svg.circle(cx, cy, Math.max(0, Math.min(1, frac(scale, v))) * R, p) : svg.poly(Array.from({ length: n }, (_, k) => at(k, v)), p))
  if (m.plotFill) ring(scale.max, { fill: fillPaint(svg, m.plotFill, m.plotLook) })
  const grid = a ? gridPaint(m, a) : { stroke: m.gridColor }
  if (grid) for (const t of scale.ticks) if (t !== scale.min) ring(t, { ...grid, fill: 'none' })
  const spoke = catAxis?.line === null ? null : catAxis?.line ? linePaint(catAxis.line) : { stroke: m.axisColor }
  if (spoke && !round) for (let k = 0; k < n; k++) svg.line(cx, cy, ...at(k, scale.max), spoke)
  if (showCats)
    names.forEach((lines, k) => {
      if (k % every) return
      const x = cx + (R + 6) * Math.cos(ang(k))
      const y = cy + (R + 6) * Math.sin(ang(k))
      const cos = Math.cos(ang(k))
      svg.text(x, y + Math.sin(ang(k)) * lh * (0.4 + (lines.length - 1) / 2), lines, { size: catT.size, color: catT.color, bold: catT.bold, anchor: !beside(k) ? 'middle' : cos > 0 ? 'start' : 'end' })
    })
  if (!(a?.deleted ?? false) && (a?.labels ?? true))
    for (const [k, t] of scale.ticks.entries()) svg.text(cx - 4, at(0, t)[1], tickLabels(scale.ticks, a, f, m.date1904)[k], { size: valT.size, color: valT.color, bold: valT.bold, anchor: 'end' })
  const filled = g.radarStyle === 'filled'
  for (const s of g.series) {
    const all = s.values.map((v, k) => (v === null ? null : { ...ptOf(at(k, v)), k }))
    const pts = all.filter((p): p is Pt & { k: number } => p !== null)
    if (filled) {
      // (at an empty cell that is a gap an area goes through the middle)
      const corners = m.blanks !== 'gap' ? pts : all.map((p) => p ?? { x: cx, y: cy })
      if (pts.length > 1) svg.poly(corners.map((p): [number, number] => [p.x, p.y]), { fill: fillPaint(svg, s.fill, s.look), ...(s.line ? linePaint(s.line) : {}) })
    } else if (s.line) {
      // an empty cell breaks the line, or is passed over, as #N/A always is; it runs on from the last point to the first where both are there
      const runs: Pt[][] = [[]]
      for (const [k, p] of all.entries()) p ? runs[runs.length - 1].push(p) : m.blanks === 'gap' && !s.missing?.[k] && runs.push([])
      const round = !!all[0] && !!all.at(-1)
      const closed = round && runs.length === 1
      if (round && !closed) runs[0] = [...runs.pop()!, ...runs[0]]
      const paint = linePaint(s.line)
      for (const run of runs.filter((r) => r.length > 1)) closed ? svg.poly(run.map((p): [number, number] => [p.x, p.y]), { fill: 'none', ...paint }) : svg.path(linePath(run, false), paint)
    }
    for (const p of pts) {
      if (s.marker && !filled && markerShown(p.k)) marker(svg, p.x, p.y, s.marker)
      if (s.labels) pointLabelAt(svg, m, s, p.k, p.x, p.y, 0, 't')
    }
  }
  void size
}

const ptOf = ([x, y]: [number, number]): Pt => ({ x, y })

// ---------------------------------------------------------------- surface

export interface Band {
  lo: number
  hi: number
  label: string
  fill: string | null
  look?: FillLook
}

/** the value axis of a surface, whose steps are its bands: six at most, five in one seen from above, whatever its size */
export const surfaceScale = (g: ChartGroup, m: ChartModel, a: ChartAxis | undefined) => niceScale(...extent(g, m.blanks), { ...fixedOf(a), ticks: g.three ? 6 : 5, room: 'none' })

/** a surface's value bands: one per step of its value axis, in the style's colors unless the file gives a band its own */
export function surfaceBands(g: ChartGroup, m: ChartModel): Band[] {
  const a = m.axes.find((x) => x.kind === 'val' && g.axIds.includes(x.id))
  const s = surfaceScale(g, m, a)
  const f = a?.format ?? g.series.find((x) => x.format)?.format
  const out: Band[] = []
  for (let k = 0; k + 1 < s.ticks.length && out.length < SURFACE_BANDS; k++) {
    const own = g.bands?.[k]
    out.push({ lo: s.ticks[k], hi: s.ticks[k + 1], label: `${fmt(s.ticks[k], f, m.date1904)}-${fmt(s.ticks[k + 1], f, m.date1904)}`, fill: own?.fill ?? g.bandColors?.[k] ?? '#4472c4', ...(own?.look ? { look: own.look } : {}) })
  }
  return out
}

/**
 * A surface seen from above, as Excel's contour chart: categories across, series up, each point of the grid between
 * the values colored by the band its value (interpolated between the four around it) falls in. A wireframe draws the
 * grid's lines in their bands' colors instead. A 3D surface is drawn in its view (chart-3d.ts).
 */
function drawSurface(svg: Svg, m: ChartModel, g: ChartGroup, area: Box, fixed: Box | null, size: number, measure = false): Room | void {
  const bands = surfaceBands(g, m)
  if (!bands.length) return
  const rows = g.series.map((s) => s.values.map((v) => v ?? 0))
  const cols = Math.max(1, highest(rows.map((r) => r.length)))
  // a single row or column is stretched into a strip
  const grid = rows.length > 1 ? rows : [rows[0] ?? [], rows[0] ?? []]
  const z = grid.map((r) => (cols > 1 ? Array.from({ length: cols }, (_, c) => r[c] ?? 0) : [r[0] ?? 0, r[0] ?? 0]))
  const ny = z.length
  const nx = z[0].length
  const catAxis = m.axes.find((x) => x.id === g.axIds[0])
  const serAxis = m.axes.find((x) => x.kind === 'ser' && g.axIds.includes(x.id))
  const catT = textOf(m, catAxis?.text)
  const serT = textOf(m, serAxis?.text)
  const showCats = !(catAxis?.deleted ?? false) && (catAxis?.labels ?? true)
  const showSer = !(serAxis?.deleted ?? false) && (serAxis?.labels ?? true)
  const names = g.series.map((s) => cased(s.name, serAxis?.text?.cap))
  const cats = (g.series[0]?.cats ?? []).map((c) => cased(c, catAxis?.text?.cap))
  const left = showSer ? Math.max(0, highest(names.map((x) => textWidth(x, serT.size, serT.bold)))) + 8 : 0
  const bottom = showCats ? lineHeight(catT.size) + 6 : 0
  if (measure) return { left, right: 0, top: 0, bottom }
  const inner = fixed ?? { x: area.x + left, y: area.y + lineHeight(size) / 2, w: Math.max(10, area.w - left - 8), h: Math.max(10, area.h - bottom - lineHeight(size) / 2) }
  plotArea(svg, m, inner)
  const X = (i: number) => inner.x + (i / (nx - 1)) * inner.w
  const Y = (j: number) => inner.y + inner.h - (j / (ny - 1)) * inner.h
  const bandOf = (v: number) => {
    for (let k = 0; k < bands.length; k++) if (v < bands[k].hi || k === bands.length - 1) return k
    return bands.length - 1
  }
  const paints = bands.map((b) => fillPaint(svg, b.fill, b.look))
  if (g.wireframe) {
    for (let j = 0; j < ny; j++)
      for (let i = 0; i < nx; i++) {
        if (i + 1 < nx) svg.line(X(i), Y(j), X(i + 1), Y(j), { stroke: bands[bandOf((z[j][i] + z[j][i + 1]) / 2)].fill ?? m.textColor, sw: 1.5 })
        if (j + 1 < ny) svg.line(X(i), Y(j), X(i), Y(j + 1), { stroke: bands[bandOf((z[j][i] + z[j + 1][i]) / 2)].fill ?? m.textColor, sw: 1.5 })
      }
  } else {
    // each cell of the grid split into parts about 2 px across, so band edges look smooth; runs of one band in a row of
    // parts are one rect, and crisp edges keep neighboring rects from showing a seam between them
    const sub = Math.max(1, Math.min(60, Math.ceil(Math.min(inner.w / (nx - 1), inner.h / (ny - 1)) / 2)))
    const W = (nx - 1) * sub
    const H = (ny - 1) * sub
    const cw = inner.w / W
    const ch = inner.h / H
    svg.raw('<g shape-rendering="crispEdges">')
    for (let y = 0; y < H; y++) {
      const fy = (y + 0.5) / sub
      const j = Math.min(ny - 2, Math.floor(fy))
      const ty = fy - j
      let start = 0
      let cur = -1
      for (let x = 0; x <= W; x++) {
        let b = -1
        if (x < W) {
          const fx = (x + 0.5) / sub
          const i = Math.min(nx - 2, Math.floor(fx))
          const tx = fx - i
          const v = (z[j][i] * (1 - tx) + z[j][i + 1] * tx) * (1 - ty) + (z[j + 1][i] * (1 - tx) + z[j + 1][i + 1] * tx) * ty
          b = bandOf(v)
        }
        if (b !== cur) {
          if (cur >= 0 && paints[cur] !== 'none') svg.rect(inner.x + start * cw, inner.y + inner.h - (y + 1) * ch, (x - start) * cw + 0.5, ch + 0.5, { fill: paints[cur] })
          start = x
          cur = b
        }
      }
    }
    svg.raw('</g>')
  }
  const o = (t: ReturnType<typeof textOf>) => ({ ...t })
  if (showCats) {
    const every = Math.max(1, Math.ceil((Math.max(0, highest(cats.map((c) => textWidth(c, catT.size)))) + 6) / (inner.w / Math.max(1, nx - 1))))
    cats.forEach((c, i) => i % every || i >= nx || svg.text(X(i), inner.y + inner.h + 4 + lineHeight(catT.size) / 2, c, { ...o(catT), anchor: 'middle' }))
  }
  if (showSer && rows.length > 1) names.forEach((s, j) => svg.text(inner.x - 4, Y(j), s, { ...o(serT), anchor: 'end' }))
}
