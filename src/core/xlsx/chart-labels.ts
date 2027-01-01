/**
 * The data labels of a chart, for every chart type: what a point's label says, how it looks and in which color. A
 * label is one or more lines, each a text or runs with looks of their own (`Span`).
 */
import { lineHeight, textWidth, type Span, type Svg } from '../diagram/svg'
import { parseColor } from '../draw/path'
import { dict } from '../dict'
import { cssFont } from '../fonts'
import { labelsAt, type ChartModel, type ChartSeries, type DataLabels, type Fill, type FillLook, type TextRun } from './chart'
import { fillPaint, linePaint } from './chart-svg'
import { formatValue } from './numfmt'
import { capRuns, cased } from './chart-caps'

const PX = 96 / 72

export interface PointLabel {
  settings: DataLabels
  lines: (string | Span[])[]
  size: number
  bold?: boolean
  /** the color the file gives */
  color?: string
  font?: string
}

/** what a label can show that its series does not hold: a slice's share, a bubble's size */
export interface PointFacts {
  share?: number
}

const fmt = (v: number, f: string | undefined, date1904: boolean) => (Number.isFinite(v) ? formatValue(v, f || 'General', date1904).text : '')

/** the most characters a label shows of one text */
const MAX_TEXT = 500

/**
 * The label point `k` of `s` shows, or undefined where it shows none. `sep`: what Excel writes between its parts
 * where the file says nothing.
 */
export function pointLabel(m: ChartModel, s: ChartSeries, k: number, facts: PointFacts = {}, sep = ', '): PointLabel | undefined {
  const l = labelsAt(s, k)
  if (!l) return undefined
  // (nothing is written at #N/A, where a stack or an area has it as zero too)
  const v = s.missing?.[k] ? null : s.values[k]
  const share = facts.share
  // (the format of a label that shows the share is the share's; the value beside it has that of its cell)
  const percent = () => (share === undefined ? '' : fmt(share, l.format && l.format !== 'General' ? l.format : '0%', m.date1904))
  // (in the unit of its axis, as the axis' own numbers are)
  const value = () => (v === null || v === undefined ? '' : fmt(s.units ? v / s.units : v, (l.percent ? undefined : l.format) ?? s.format, m.date1904))
  const fields: Record<string, () => string | undefined> = dict({
    VALUE: value,
    YVALUE: value,
    SERIESNAME: () => s.name,
    CATEGORYNAME: () => s.cats[k] ?? '',
    XVALUE: () => (s.xs ? (s.xs[k] === null || s.xs[k] === undefined ? '' : fmt(s.xs[k]!, s.xFormat, m.date1904)) : (s.cats[k] ?? '')),
    PERCENTAGE: percent,
    // (a point past the end of the range has no text; without a range the field says its kind, as in Excel)
    CELLRANGE: () => s.labelRange && (s.labelRange[k] ?? ''),
    BUBBLESIZE: () => (s.sizes?.[k] === null || s.sizes?.[k] === undefined ? '' : fmt(s.sizes[k]!, l.format, m.date1904)),
  })
  const look = { size: (l.text?.size ?? m.fontSize) * PX, bold: l.text?.bold, color: l.text?.color, font: l.text?.font && cssFont(l.text.font) }
  let lines: (string | Span[])[]
  if (l.rich) {
    const span = (r: TextRun): Span => ({
      text: r.text,
      ...(r.color ? { color: r.color } : {}),
      ...(r.size ? { size: r.size * PX } : {}),
      ...(r.bold !== undefined ? { bold: r.bold } : {}),
      ...(r.font ? { font: cssFont(r.font) } : {}),
    })
    lines = l.rich.flatMap((p): (string | Span[])[] => {
      const spans = p.flatMap((r) => capRuns({ ...r, text: ((r.field ? fields[r.field.toUpperCase()]?.() : undefined) ?? r.text).slice(0, MAX_TEXT) }, r.cap ?? l.text?.cap, r.size ?? l.text?.size ?? m.fontSize)).map(span)
      // a line break inside a field or a cell's text starts a line of its own
      return spans.some((x) => x.text.includes('\n')) ? spans.map((x) => x.text).join('').split(/\r?\n/) : [spans]
    })
  } else {
    const parts: string[] = []
    if (l.range && s.labelRange?.[k]) parts.push(s.labelRange[k])
    if (l.series) parts.push(s.name)
    if (l.category) parts.push(s.cats[k] ?? '')
    if (l.value) parts.push(value())
    if (l.percent && share !== undefined) parts.push(percent())
    if (l.bubbleSize && s.sizes) parts.push(fields.BUBBLESIZE()!)
    if (!parts.length) return undefined
    const said = parts.map((p) => p.slice(0, MAX_TEXT)).join(l.sep ?? sep).split(/\r?\n/)
    lines = l.text?.cap === 'small' ? said.map((text) => capRuns<TextRun>({ text }, 'small', l.text!.size ?? m.fontSize).map((r): Span => ({ text: r.text, ...(r.size ? { size: r.size * PX } : {}) }))) : said.map((x) => cased(x, l.text?.cap))
  }
  // (nothing but empty cells)
  if (lines.every((line) => (typeof line === 'string' ? !line : line.every((x) => !x.text)))) return undefined
  return { settings: l, lines, ...look }
}

/** the room between a label's text and the box drawn round it, px */
const INSET = { x: 4, y: 2 }

/** the fill and outline of the box drawn round a label's text; undefined: none is */
function shapeOf(label: PointLabel): DataLabels['shape'] {
  const s = label.settings.shape
  return s && (s.fill.fill !== null || s.line) ? s : undefined
}

/** a label's widest line and its height, with its box and as it is turned, px */
export function labelSize(label: PointLabel): { w: number; h: number } {
  const { w, h } = boxSize(label)
  const a = ((label.settings.rot ?? 0) * Math.PI) / 180
  if (!a) return { w, h }
  const [c, s] = [Math.abs(Math.cos(a)), Math.abs(Math.sin(a))]
  return { w: w * c + h * s, h: w * s + h * c }
}

/** the same before it is turned */
function boxSize(label: PointLabel): { w: number; h: number } {
  const inset = shapeOf(label) ? INSET : { x: 0, y: 0 }
  const width = (line: string | Span[]) =>
    typeof line === 'string' ? textWidth(line, label.size, label.bold) : line.reduce((a, r) => a + textWidth(r.text, r.size ?? label.size, r.bold ?? label.bold), 0)
  return { w: label.lines.reduce((a, line) => Math.max(a, width(line)), 0) + 2 * inset.x, h: label.lines.length * lineHeight(label.size) + 2 * inset.y }
}

/** the fill of a label's own box, on which it is read */
const filled = (label: PointLabel): Fill | undefined => (shapeOf(label)?.fill.fill ? label.settings.shape!.fill : undefined)

/** how light a color looks (WCAG's relative luminance) */
function luminance(color: string): number | undefined {
  const c = parseColor(color)
  if (!c) return undefined
  const channel = (v: number) => (v / 255 <= 0.04045 ? v / 255 / 12.92 : ((v / 255 + 0.055) / 1.055) ** 2.4)
  return 0.2126 * channel(c.r) + 0.7152 * channel(c.g) + 0.0722 * channel(c.b)
}

export function contrast(a: string, b: string): number {
  const x = luminance(a)
  const y = luminance(b)
  return x === undefined || y === undefined ? 21 : (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05)
}

/** how tall a digit or a capital stands, in parts of the font's size */
const CAP_HEIGHT = 0.72

type Rgb = [number, number, number]

/** `color` as it looks over `under`; one that is no color leaves `under` */
function over(color: string | null | undefined, under: Rgb): Rgb {
  const c = parseColor(color)
  if (!c) return under
  return [c.r, c.g, c.b].map((v, i) => v * c.a + under[i] * (1 - c.a)) as Rgb
}

/**
 * The one color a fill looks like over `under`, for telling what can be read on it: a gradient's is the mean of its
 * stops (a label in the middle of a mark lies about there), a pattern's the even mix of its two colors (tiles cover
 * from a twentieth to nine tenths of theirs).
 */
function flat(fill: string | null | undefined, look: FillLook | undefined, under: Rgb): Rgb {
  const colors = !look ? [fill] : look.kind === 'gradient' ? look.stops.map((s) => s.color) : [look.fg, look.bg]
  if (fill === null || !colors.length) return under
  const seen = colors.map((c) => over(c, under))
  return [0, 1, 2].map((i) => seen.reduce((a, c) => a + c[i], 0) / seen.length) as Rgb
}

/**
 * What a mark's fill looks like where it is drawn: over the plot area's fill (of a chart that has one drawn), the
 * chart area's, and what lies under the chart (a slide's background; else the white of a page or sheet).
 */
function markColor(m: ChartModel, on: NonNullable<LabelPlace['on']>): string {
  let under: Rgb = over(m.under, [255, 255, 255])
  if (m.bg !== null) under = flat(m.bg ?? '#ffffff', m.bgLook, under)
  if (on.plot && m.plotFill) under = flat(m.plotFill, m.plotLook, under)
  return `#${flat(on.fill, on.look, under).map((v) => Math.round(v).toString(16).padStart(2, '0')).join('')}`
}

/**
 * The color of a label the file gives none: the chart's text color. One that lies whole on a mark (`on`, its fill)
 * against which that color cannot be read is white instead, or black where white cannot be read either.
 */
export function labelColor(m: ChartModel, label: PointLabel, on?: string): string {
  if (label.color) return label.color
  if (!on || contrast(m.textColor, on) >= 3) return m.textColor
  return contrast('#ffffff', on) >= 3 ? '#ffffff' : '#000000'
}

export interface LabelPlace {
  x: number
  y: number
  anchor?: 'start' | 'middle' | 'end'
  /** the mark the label stands on: its fill and the room there; `plot`: the plot area's fill is drawn under it */
  on?: { fill: string | null; look?: FillLook; plot?: boolean; w: number; h: number }
  /** at the edge of a pie: how far up (-1) or down (1) it is there. One taller than a line goes further, clear of the pie */
  edge?: number
  /** the color chosen for it with the other labels around it */
  color?: string
}

/** whether the mark holds the label: what is seen of it is its digits, not the line's spacing above and below them */
function holds(label: PointLabel, on: NonNullable<LabelPlace['on']>): boolean {
  const box = labelSize(label)
  if (label.settings.rot) return box.w <= on.w + 0.5 && box.h <= on.h + 0.5
  return box.w <= on.w + 0.5 && box.h - lineHeight(label.size) + label.size * CAP_HEIGHT <= on.h + 0.5
}

/**
 * Gives the labels of one pie the same color, as Excel writes them: the chart's text color where it can be read
 * wherever one of them lies, else white or black where that can. Where none can, each keeps a color of its own.
 */
export function oneColor(m: ChartModel, labels: readonly { label: PointLabel; place: LabelPlace }[]) {
  const inside = labels.filter(({ label, place }) => !label.color && place.on?.fill && !filled(label))
  if (!inside.length) return
  // (one its slice does not hold, or one moved, is read over what surrounds the slice)
  const grounds = inside.map(({ label, place }) => markColor(m, holds(label, place.on!) && !label.settings.move ? place.on! : { ...place.on!, fill: null }))
  const color = [m.textColor, '#ffffff', '#000000'].find((c) => grounds.every((g) => contrast(c, g) >= 3))
  if (color) for (const { place } of inside) place.color = color
}

/**
 * Draws a point's label at its place, moved where the file moved it (a chart of `size` px), with a line back to the
 * place it left where the chart shows such lines.
 */
export function drawLabel(svg: Svg, m: ChartModel, label: PointLabel, place: LabelPlace, size: { w: number; h: number; whole?: boolean }) {
  // (`whole`: moved back into the chart where it would reach over its left or right edge)
  if (size.whole && !label.settings.move) {
    const half = labelSize(label).w / 2
    const mid = place.x + (place.anchor === 'start' ? half : place.anchor === 'end' ? -half : 0)
    place = { ...place, x: place.x + Math.min(Math.max(mid, half + 2), size.w - half - 2) - mid }
  }
  const { move, leader } = label.settings
  let { x, y } = place
  if (place.edge) y += (Math.max(0, labelSize(label).h - lineHeight(label.size)) / 2) * Math.sign(place.edge) * Math.min(1, 2 * Math.abs(place.edge))
  if (move) {
    x += move.x * size.w
    y += move.y * size.h
    if (leader && Math.hypot(x - place.x, y - place.y) > label.size * 2) svg.line(place.x, place.y, x, y, { stroke: m.axisColor, sw: 1 })
  }
  const own = filled(label)
  const ground = own ? { ...own, plot: true, w: 0, h: 0 } : place.on?.fill && !move && holds(label, place.on) ? place.on : undefined
  const color = place.color ?? labelColor(m, label, ground && markColor(m, ground))
  const look = { size: label.size, color, bold: label.bold, font: label.font }
  const shape = shapeOf(label)
  const { rot } = label.settings
  if (!shape && !rot && label.lines.length === 1) {
    svg.text(x, y, label.lines, { ...look, anchor: place.anchor ?? 'middle' })
    return
  }
  // (lines are centered over each other, on whichever side of its place the label stands)
  const seen = labelSize(label)
  if (place.anchor === 'start') x += seen.w / 2
  else if (place.anchor === 'end') x -= seen.w / 2
  // (one that would reach over the chart's edge is moved back into it)
  x = Math.max(seen.w / 2, Math.min(size.w - seen.w / 2, x))
  y = Math.max(seen.h / 2, Math.min(size.h - seen.h / 2, y))
  if (rot) svg.raw(`<g transform="rotate(${Math.round(rot * 100) / 100} ${Math.round(x * 100) / 100} ${Math.round(y * 100) / 100})">`)
  if (shape) {
    const { w, h } = boxSize(label)
    svg.rect(x - w / 2, y - h / 2, w, h, { fill: fillPaint(svg, shape.fill.fill, shape.fill.look), ...(shape.line ? linePaint(shape.line) : {}) })
  }
  svg.text(x, y, label.lines, { ...look, anchor: 'middle' })
  if (rot) svg.raw('</g>')
}
