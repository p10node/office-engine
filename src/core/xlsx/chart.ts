/**
 * An Excel chart part (`xl/charts/chartN.xml`) read into what the SVG renderer (chart-svg.ts) draws: its plot groups
 * (bar / column, line, area, pie, doughnut, scatter, bubble, radar, stock, surface; 3D ones with their view; several
 * groups make a combo chart, each on its own axes), series with their values, axes, title, legend and the plot area's
 * manual layout, and the looks the file gives them: fills (a color, a gradient, a pattern), lines, text colors and sizes,
 * and the built-in chart style (`c:style`) for what it leaves to that.
 *
 * Series values are read from the workbook's cells (`RangeReader`), so a chart follows edited cells; where a reference
 * cannot be read there (another workbook, an unknown sheet or name) the values the file saved with the chart
 * (`numCache` / `strCache`) stand in. Colors are resolved here against the workbook's theme: the view gets CSS colors.
 * A chart of the newer chartex kinds (waterfall, treemap, ...) is in another part and has no model: it stays a placeholder.
 */
import { capRuns, cased, type Caps } from './chart-caps'
import { colorOf, cssColor, drawingColor, type ColorCtx } from '../color'
import { dict } from '../dict'
import type { Theme } from '../theme'
import { desc, kid, kids, num, textOf, type XEl } from '../xml'
import { MAX_DAYS } from './chart-axes'
import { formatText, formatValue, isDateFormat } from './numfmt'

export type ChartType = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'radar' | 'stock' | 'surface'
export type Grouping = 'clustered' | 'stacked' | 'percentStacked' | 'standard'

export interface ChartText {
  /** the text's runs, a line per paragraph, where their looks differ */
  runs?: TextRun[][]
  font?: string
  text: string
  /** pt */
  size: number
  bold: boolean
  color?: string
  /** the chart's title: it lies over the plot, which has the room under it too (`c:overlay`) */
  overlay?: boolean
}

/** a fill that is more than one color; the shape's plain `fill` holds a color standing in for it */
export type FillLook =
  | {
      kind: 'gradient'
      /** pos 0…1 along the gradient */
      stops: { pos: number; color: string }[]
      /** degrees clockwise from left-to-right (linear) */
      angle: number
      radial: boolean
    }
  | { kind: 'pattern'; preset: string; fg: string; bg: string }

/** text's own size (pt), weight and color, where the file gives them */
export interface TextLook {
  size?: number
  bold?: boolean
  color?: string
  /** a font the file names */
  font?: string
  /** written in capitals, or in small ones (`none`: not so, whatever it stands under says) */
  cap?: Caps
}

export interface LineLook {
  color: string
  /** pt */
  width: number
  dash?: string
}

/** a fill with its look: a color (null: none) and a gradient or pattern over it */
export interface Fill {
  fill: string | null
  look?: FillLook
}

/** a run of rich text with a look of its own; `field`: a value put in when it is drawn (`a:fld`), `text` as saved */
export interface TextRun extends TextLook {
  text: string
  field?: string
}

export interface DataLabels {
  /** the text of the point's own, in paragraphs of runs, in place of what the flags show */
  rich?: TextRun[][]
  /** the series' texts from a range of cells are shown (`c15:showDataLabelsRange`) */
  range?: boolean
  bubbleSize?: boolean
  /** a line from a label moved away to its point */
  leader?: boolean
  /** how far the point's label is moved from its place, in fractions of the chart */
  move?: { x: number; y: number }
  value: boolean
  percent: boolean
  category: boolean
  series: boolean
  /** ctr, inEnd, inBase, outEnd, t, b, l, r, bestFit */
  pos?: string
  format?: string
  sep?: string
  text?: TextLook
  /** its shape (`c:spPr`): the fill and outline of a box round the text; null: none */
  shape?: { fill: Fill; line: LineLook | null }
  /** its text is turned, degrees clockwise */
  rot?: number
  /** points with labels of their own (`c:dLbl`), by index; null: that point shows none */
  points?: Record<number, DataLabels | null>
}

export interface ChartPoint {
  /** of a pie of pie or bar of pie split by hand: the point is in the second plot */
  second?: boolean
  /** the point's own fill; null: none (undefined: as its series) */
  color?: string | null
  look?: FillLook
  /** the outline the file gives a point without a fill (null: none), all that is seen of it */
  line?: LineLook | null
  /** bars: as its series' of the same name, where the point has its own word */
  invertIfNegative?: boolean
  invertFill?: string
  /** pie slices: % of the radius */
  explosion?: number
}

export interface Trendline {
  type: 'linear' | 'log' | 'poly' | 'power' | 'exp' | 'movingAvg'
  /** a polynomial's degree, 2…6 */
  order: number
  /** a moving average's points */
  period: number
  /** how far past the last and before the first point it goes, in categories (or x units) */
  forward: number
  backward: number
  intercept?: number
  equation: boolean
  rSquared: boolean
  name?: string
  line: LineLook | null
  /** the number format of the equation and R², and the look of their text */
  format?: string
  text?: TextLook
}

export interface ErrorBars {
  dir: 'x' | 'y'
  side: 'both' | 'plus' | 'minus'
  kind: 'cust' | 'fixedVal' | 'percentage' | 'stdDev' | 'stdErr'
  value: number
  plus?: (number | null)[]
  minus?: (number | null)[]
  cap: boolean
  line: LineLook | null
}

/** the table of values under the plot (`c:dTable`) */
export interface DataTable {
  horizontal: boolean
  vertical: boolean
  outline: boolean
  keys: boolean
  line: LineLook | null
  text?: TextLook
}

export interface ChartSeries {
  trends?: Trendline[]
  errors?: ErrorBars[]
  name: string
  /** the name is Excel's own ("Series1"): the file gives the series none */
  unnamed?: boolean
  /** category labels (bar, line, area, pie) */
  cats: string[]
  /** the file names no categories for the series: `cats` are 1, 2, 3 …, or another's on the same axis (`shareCats`) */
  noCats?: boolean
  /** multi-level categories: the group labels over `cats`, the next level first; '' where a group goes on */
  catLevels?: string[][]
  /** the number format of the categories that are numbers or dates */
  catFormat?: string
  /** its categories are all dates: an automatic axis (`ChartAxis.auto`) places them by date */
  dated?: true
  /** x values (scatter, bubble) */
  xs?: (number | null)[]
  /** the x values' number format, for an x axis linked to its source */
  xFormat?: string
  /** the categories as numbers where they are (dates: their serials), for a date axis that places them by value */
  catValues?: (number | null)[]
  values: (number | null)[]
  /** those of its values that are no empty cell but #N/A, by index: a line passes over one where an empty cell is zero */
  missing?: Record<number, true>
  /** bubble sizes */
  sizes?: (number | null)[]
  /** 3D bars: the series' own shape, over its group's */
  shape?: string
  /** the values' number format */
  format?: string
  /** the display units of its value axis (`ChartAxis.units`): the values in its labels are divided by them too */
  units?: number
  /** fill (bars, areas, slices, bubbles); null: none */
  fill: string | null
  /** a gradient or pattern over the fill */
  look?: FillLook
  /** line (lines, scatter; bar outlines); null: none */
  line: { color: string; width: number; dash?: string } | null
  marker: { symbol: string; size: number; fill?: string; line?: string } | null
  /** its line is a curve; undefined: the file does not say (a scatter chart's style does then) */
  smooth?: boolean
  invertIfNegative: boolean
  /** the color chosen for its inverted bars (`c14:invertSolidFillFmt`); absent: white with an outline */
  invertFill?: string
  /** the outline of an inverted bar that has none of its own (absent: in the series' color) */
  invertLine?: string
  points: Record<number, ChartPoint>
  labels?: DataLabels
  /** a label text per point from a range of cells (`c15:datalabelsRange`) */
  labelRange?: string[]
}

/**
 * A pie of pie or bar of pie (`c:ofPieChart`): some of the points are taken out of the pie into a second plot beside it,
 * and stand in the pie as one slice, "Other", whose look and label are those of the point after the last.
 */
export interface OfPie {
  /** the second plot is a stacked column, not a pie */
  bar: boolean
  /** which points go there: the last `at` ('pos'), those below `at` ('val') or below `at` % of the whole ('percent'),
   *  those named ('cust'); 'auto': the last third */
  split: 'auto' | 'pos' | 'val' | 'percent' | 'cust'
  at?: number
  /** the second plot's size, % of the pie's */
  size: number
  /** the lines from the "Other" slice to the second plot; null: none */
  lines: LineLook | null
}

export interface ChartGroup {
  type: ChartType
  /** bars: 'col' upright, 'bar' horizontal */
  dir: 'col' | 'bar'
  grouping: Grouping
  /** % of a bar's width */
  gapWidth: number
  /** % of a bar's width, -100…100 */
  overlap: number
  /** each point is drawn in a color of its own (see `variesColors`) */
  varyColors: boolean
  /** doughnut: % of the radius */
  holeSize: number
  /** pie: degrees clockwise from 12 o'clock */
  firstSliceAng: number
  ofPie?: OfPie
  scatterStyle?: string
  /** radar: 'standard' (lines), 'marker' (lines with markers), 'filled' */
  radarStyle?: string
  /** bubble: the largest bubble's size, % of Excel's default (a quarter of the plot's smaller side) */
  bubbleScale?: number
  /** bubble: a size gives the bubble's area ('area') or its width ('w') */
  sizeRepresents?: 'area' | 'w'
  showNegBubbles?: boolean
  /** line and area: lines from the category axis up to each category's highest value */
  dropLines?: LineLook | null
  /** stock and line: lines from each category's highest to its lowest value; null: none */
  hiLow?: LineLook | null
  /** stock and line: bars from the first series (open) to the last (close), rising and falling */
  upDown?: { gapWidth: number; up: Fill & { line?: LineLook | null }; down: Fill & { line?: LineLook | null } }
  /** surface: drawn as a mesh of lines without fills */
  wireframe?: boolean
  /** a 3D kind (`c:bar3DChart`, ...): drawn in the chart's 3D view */
  three?: boolean
  /** 3D bars: their shape (box, cylinder, cone, coneToMax, pyramid, pyramidToMax) */
  shape?: string
  /** 3D: the gap between rows of the depth axis, % of a bar's depth */
  gapDepth?: number
  /** surface: the bands' own fills, by band */
  bands?: Record<number, Fill>
  /** surface: the built-in style's color for each band without a fill of its own */
  bandColors?: string[]
  /** the ids of its category (x) and value (y) axes */
  axIds: string[]
  series: ChartSeries[]
}

export interface ChartAxis {
  id: string
  /** 'ser': a surface chart's series axis */
  kind: 'cat' | 'val' | 'date' | 'ser'
  /** a category axis that is a date axis where its categories are dates (`c:auto`) */
  auto?: true
  /** where it is drawn: l, r, t, b */
  pos: string
  deleted: boolean
  reverse: boolean
  logBase?: number
  min?: number
  max?: number
  major?: number
  format?: string
  gridlines: boolean
  /** the major gridlines' own line; null: none drawn */
  grid?: LineLook | null
  /** the axis line's own line; null: none drawn */
  line?: LineLook | null
  /** tick labels shown */
  labels: boolean
  /** where the tick labels stand: at the plot's low or high end; undefined: next to the axis, where it crosses */
  labelPos?: 'low' | 'high'
  /** a label on every n-th category only (`c:tickLblSkip`) */
  skip?: number
  /** a category axis of two or more levels shows its innermost alone (`c:noMultiLvlLbl`) */
  oneLevel?: boolean
  /** a date axis' step between labels is in days, months or years (`c:majorTimeUnit`) */
  majorUnit?: 'days' | 'months' | 'years'
  /** the tick labels' own look */
  text?: TextLook
  /** the tick labels' angle the file fixes, degrees clockwise; undefined: Excel's own choice */
  rot?: number
  /** a date axis' band: a day, a month or a year (`c:baseTimeUnit`); undefined: as the dates' spacing suggests */
  baseUnit?: 'days' | 'months' | 'years'
  title?: ChartText
  /** the tick values are divided by this (`c:dispUnits`), `unitsLabel` naming the unit beside the axis */
  units?: number
  unitsLabel?: ChartText
  crossAx: string
  crosses: 'autoZero' | 'min' | 'max'
  crossesAt?: number
  /** a value axis that crosses the categories at their middle, not between two (*On tick marks*): the first and the last
   *  one stand at the ends of the plot */
  onTicks?: boolean
}

/** fractions of the chart's size */
export interface ChartLayout {
  x: number
  y: number
  w: number
  h: number
  /** 'inner': the plot's own box; 'outer': with its axis labels */
  target: 'inner' | 'outer'
}

/** a 3D chart's view (`c:view3D`) and its walls and floor */
export interface View3D {
  /** degrees the chart is tipped toward the viewer (seen from above when positive) */
  rotX: number
  /** degrees the chart is turned about its upright axis */
  rotY: number
  /** right-angle axes: the front stays square to the viewer and depth is drawn obliquely */
  rightAngle: boolean
  /** the field of view, degrees (0: none, a parallel projection) */
  perspective: number
  /** the depth of a row of the depth axis, % of a category's width */
  depthPercent: number
  /** the height, % of the width; undefined: as the plot area allows */
  hPercent?: number
  floor?: Fill & { line?: LineLook | null }
  side?: Fill & { line?: LineLook | null }
  back?: Fill & { line?: LineLook | null }
}

export interface ChartModel {
  /**
   * A name of its own for a chart that never changes (one saved in a Word document or on a slide, `chartKeys`). Its
   * model is posted again with every slide and batch of paragraphs read; the copies are told by it to be one chart, so
   * a view draws its picture once.
   */
  key?: string
  title?: ChartText
  /** a 3D chart's view; absent for a flat chart */
  view3d?: View3D
  legend?: { pos: string; overlay: boolean; deleted: number[]; text?: TextLook }
  groups: ChartGroup[]
  axes: ChartAxis[]
  plot?: ChartLayout
  table?: DataTable
  /** pt: the chart's base text size */
  fontSize: number
  textColor: string
  /** the font the file names for the chart's text */
  font?: string
  /** the chart area's fill (null: none, undefined: white) */
  bg?: string | null
  bgLook?: FillLook
  /** what lies under a chart without a fill of its own, where the document has more than a white page there */
  under?: string
  border?: string | null
  /** the plot area's own fill and border (null / undefined: none) */
  plotFill?: string | null
  plotLook?: FillLook
  plotBorder?: LineLook | null
  /** the chart area has rounded corners */
  rounded?: boolean
  /** gridlines, and axis lines and the chart's border, where the file gives them no line: the theme's grays, or the
   *  built-in style's (a dark one has lighter ones) */
  gridColor: string
  axisColor: string
  /** how lines show empty cells (`c:dispBlanksAs`): a gap, as zero, or spanned by the line */
  blanks: 'gap' | 'zero' | 'span'
  date1904: boolean
}

/** a reference's cells, row by row: values (numbers or text), number formats, and which lie in hidden rows / columns */
export interface RangeValues {
  values: (number | string | null)[]
  formats: (string | undefined)[]
  hidden: boolean[]
  /** the columns of a reference of one area: the shape of a category range of several levels, and of the values */
  cols?: number
  /** of a reference of several areas: the columns and the cells of each, in turn */
  areas?: [cols: number, cells: number][]
  /** what the cells say that hold neither a number nor a text (TRUE, #N/A), by index */
  words?: Record<number, string>
}

/** Reads a series reference (`'Sheet 1'!$B$2:$B$9`) from the workbook; null where it cannot. */
export type RangeReader = (ref: string) => Promise<RangeValues | null>

type Cells = Pick<RangeValues, 'values' | 'formats'>

/** a series of a PivotChart, as its PivotTable has it */
export interface PivotSeries {
  /** the members of the column fields it is of; none where the table has no such field */
  name?: string
  /** then: what stands over its column, which is not the name Excel gives it */
  field?: string
  values: Cells
  /** the names of its points, of the innermost field first (none: a table without fields on its rows); null where a group goes on */
  levels: Cells[]
}

/**
 * Reads the series of a PivotChart whose values the part says are at `ref`: 'total' for a column of totals, which such
 * a chart does not show, undefined where no PivotTable is there.
 */
export type PivotReader = (ref: string) => Promise<PivotSeries | 'total' | undefined>

const GROUPS: Record<string, ChartType> = dict({
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter',
  bubbleChart: 'bubble', radarChart: 'radar', stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface',
})

const val = (el: XEl | undefined, def?: string) => el?.a.val ?? def
/** `v` kept to Excel's range for it, `def` when it is not a number */
const within = (v: number, lo: number, hi: number, def: number) => (Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : def)
const on = (el: XEl | undefined, def = false) => (el ? el.a.val === undefined || el.a.val === '1' || el.a.val === 'true' : def)
const EMU_PER_PT = 12700

/** a text of one look with its capitals (`cap`) put in */
function capText(t: ChartText, cap: Caps | undefined): ChartText {
  const text = cased(t.text, cap)
  return { ...t, text, ...(cap === 'small' && text !== t.text ? { runs: t.text.split('\n').map((line) => capRuns({ text: line }, cap, t.size)) } : {}) }
}

/** what a chart's elements are read with: its colors, the system its dates count in, and what one that says yes or no says where the file leaves it out */
interface ChartCtx extends ColorCtx {
  date1904: boolean
  left: boolean
}

/** the text of a title / rich text body, its size and look from the first run or the body's defaults */
function richText(el: XEl | undefined, ctx: ColorCtx, defSize: number, defBold: boolean): ChartText | undefined {
  const rich = kid(kid(el, 'tx'), 'rich')
  if (!rich) return undefined
  const paras = kids(rich, 'p')
  const text = paras.map((p) => kids(p, 'r').map((r) => textOf(kid(r, 't'))).join('') + kids(p, 'fld').map((f) => textOf(kid(f, 't'))).join('')).join('\n').trim()
  if (!text) return undefined
  // the first run's own look over its paragraph's defaults (`a:pPr/a:defRPr`), over the body's (`a:lstStyle`)
  const para = kid(kid(paras[0], 'pPr'), 'defRPr')
  const list = kid(kid(kid(rich, 'lstStyle'), 'lvl1pPr'), 'defRPr')
  // a text without defaults takes none from the chart: it is 18 pt and plain, as any text of a drawing
  if (!para && !list) (defSize = 18), (defBold = false)
  const look = runLook(list, ctx, defSize, defBold)
  const own = runLook(kid(kids(paras[0], 'r')[0], 'rPr'), ctx, 0, defBold)
  const mid = runLook(para, ctx, 0, defBold)
  const size = own.size || mid.size || look.size
  const under = lookAt(list, ctx).cap
  const saved = richRuns(rich, ctx)
  const runs = saved.map((p) => p.flatMap(({ cap, ...r }) => capRuns(r, cap ?? under, r.size ?? size)))
  const looks = new Set(runs.flat().map((r) => `${r.size} ${r.bold} ${r.color} ${r.font}`))
  const font = lookAt(kid(kids(paras[0], 'r')[0], 'rPr'), ctx).font ?? lookAt(para, ctx).font
  return {
    ...(looks.size > 1 ? { runs } : {}),
    ...(font ? { font } : {}),
    text: saved.some((p) => p.some((r) => cased('a', r.cap ?? under) !== 'a')) ? runs.map((p) => p.map((r) => r.text).join('')).join('\n').trim() : text,
    size,
    bold: own.boldGiven ?? mid.boldGiven ?? look.boldGiven ?? defBold,
    color: own.color ?? mid.color ?? look.color,
  }
}

function runLook(rPr: XEl | undefined, ctx: ColorCtx, defSize: number, defBold: boolean) {
  const sz = num(rPr?.a.sz)
  const boldGiven = rPr?.a.b !== undefined ? rPr.a.b === '1' || rPr.a.b === 'true' : undefined
  return {
    size: sz ? sz / 100 : defSize,
    bold: boldGiven ?? defBold,
    boldGiven,
    color: safe(colorOf(kid(rPr, 'solidFill'), ctx)),
  }
}

const safe = (c: string | undefined) => (c && cssColor(c) ? c : undefined)

/** a text body's default run size and look (`c:txPr`) */
function txLook(el: XEl | undefined, ctx: ColorCtx) {
  const rPr = kid(kid(kids(kid(el, 'txPr'), 'p')[0], 'pPr'), 'defRPr')
  if (!rPr) return undefined
  const { size, bold, color } = runLook(rPr, ctx, 0, false)
  return { size, bold, color, cap: lookAt(rPr, ctx).cap }
}

/** the look a run's or a default's properties say */
function lookAt(rPr: XEl | undefined, ctx: ColorCtx): TextLook {
  const sz = num(rPr?.a.sz)
  const color = safe(colorOf(kid(rPr, 'solidFill'), ctx))
  const face = kid(rPr, 'latin')?.a.typeface
  // `+mn-lt` and `+mj-lt` name the theme's fonts
  const font = face?.startsWith('+mn') ? ctx.theme?.minor : face?.startsWith('+mj') ? ctx.theme?.major : face
  return {
    ...(font ? { font: font.slice(0, 100) } : {}),
    ...(sz ? { size: sz / 100 } : {}),
    ...(rPr?.a.b !== undefined ? { bold: rPr.a.b === '1' || rPr.a.b === 'true' } : {}),
    ...(color ? { color } : {}),
    ...(rPr?.a.cap === 'all' || rPr?.a.cap === 'small' || rPr?.a.cap === 'none' ? { cap: rPr.a.cap } : {}),
  }
}

/** the text look an element's `c:txPr` gives (size 0 there: none given), or undefined */
function textLookOf(el: XEl | undefined, ctx: ColorCtx): TextLook | undefined {
  const look = lookAt(kid(kid(kids(kid(el, 'txPr'), 'p')[0], 'pPr'), 'defRPr'), ctx)
  return Object.keys(look).length ? look : undefined
}

const mod = (n: string, v: number): XEl => ({ n, a: { val: String(Math.round(v)) }, c: [], t: '' })
const scheme = (name: string, mods: XEl[], ctx: ColorCtx, def: string) => drawingColor({ n: 'schemeClr', a: { val: name }, c: mods, t: '' }, ctx) ?? def

/**
 * The colors series take where they have none of their own, from the built-in chart style (`c:style`, 1…48, 2 when
 * absent): eight columns of styles (gray shades, the theme's accents in turn, shades of one accent each) in six rows of
 * effects, of which the fifth has tinted plot areas and the sixth dark backgrounds. Effects (bevels, shadows, gradients)
 * are not drawn: each style is drawn by its flat colors.
 */
interface ChartStyle {
  /** the color of series `i` of `n` */
  color(i: number, n: number): string
  bg?: string
  plot?: string
  text: string
  /** gridlines, axis lines and the chart's border, where the file gives them no line */
  grid: string
  axis: string
}

function chartStyle(style: number | undefined, ctx: ColorCtx, slides?: boolean): ChartStyle {
  const s = style && style >= 1 && style <= 48 ? style : 2
  const col = (s - 1) % 8
  const row = Math.floor((s - 1) / 8)
  // a spread from dark to light: series i of n
  const spread = (name: string, lo: number, hi: number) => (i: number, n: number) => {
    const t = n > 1 ? lo + ((hi - lo) * i) / (n - 1) : (lo + hi) / 2
    return t < 0 ? scheme(name, [mod('lumMod', (1 + t) * 100000)], ctx, '#808080') : scheme(name, [mod('lumMod', (1 - t) * 100000), mod('lumOff', t * 100000)], ctx, '#808080')
  }
  const color =
    col === 0
      ? (i: number, n: number) => spread('tx1', 0.25, 0.85)(i, n)
      : col === 1
        ? (i: number) => accentRound(i, ctx)
        : spread(`accent${col - 1}`, -0.5, 0.5)
  // Excel's own grays are shades of the theme's text color: text at 65 %, axis lines at 25 %, gridlines at 15 %
  const gray = (pct: number, def: string) => scheme('tx1', [mod('lumMod', pct * 1000), mod('lumOff', (100 - pct) * 1000)], ctx, def)
  const out: ChartStyle = { color, text: gray(65, '#595959'), axis: gray(25, '#bfbfbf'), grid: gray(15, '#d9d9d9') }
  if (row === 4) out.plot = col <= 1 ? scheme('bg1', [mod('lumMod', 95000)], ctx, '#f2f2f2') : scheme(`accent${col - 1}`, [mod('lumMod', 20000), mod('lumOff', 80000)], ctx, '#f2f2f2')
  if (row === 5) {
    // (PowerPoint's is the color itself)
    out.bg = slides ? scheme('tx1', [], ctx, '#000000') : scheme('tx1', [mod('lumMod', 85000), mod('lumOff', 15000)], ctx, '#262626')
    out.plot = scheme('tx1', [mod('lumMod', 75000), mod('lumOff', 25000)], ctx, '#404040')
    out.text = scheme('bg1', [], ctx, '#ffffff')
    out.grid = scheme('bg1', [mod('lumMod', 50000)], ctx, '#808080')
    out.axis = scheme('bg1', [mod('lumMod', 65000)], ctx, '#a6a6a6')
  }
  return out
}

/** an accent of the theme, darker or lighter in later rounds (series 7 on), as Excel colors series without their own */
function accentRound(i: number, ctx: ColorCtx): string {
  const round = Math.floor(i / 6)
  const mods: XEl[] = []
  if (round % 4 === 1) mods.push(mod('lumMod', 60000))
  else if (round % 4 === 2) mods.push(mod('lumMod', 80000), mod('lumOff', 20000))
  else if (round % 4 === 3) mods.push(mod('lumMod', 80000))
  return scheme(`accent${(i % 6) + 1}`, mods, ctx, '#4472c4')
}

/** a shape's fill: a color, null for none, undefined where it says nothing; a gradient or pattern stands as one color */
function fillOf(spPr: XEl | undefined, ctx: ColorCtx): string | null | undefined {
  if (!spPr) return undefined
  if (kid(spPr, 'noFill')) return null
  const solid = kid(spPr, 'solidFill')
  if (solid) return safe(colorOf(solid, ctx)) ?? undefined
  const look = lookOf(spPr, ctx)
  if (look?.kind === 'gradient') return look.stops[0].color
  if (look?.kind === 'pattern') return look.fg
  return undefined
}

/** the color chosen for negative bars of a series or point; none where it is white, which a file says when nobody chose one */
function invertFillOf(el: XEl, ctx: ColorCtx): { invertFill?: string } {
  const c = fillOf(kid(extension(el, 'invertSolidFillFmt'), 'spPr'), ctx)
  return c && c.toLowerCase() !== '#ffffff' ? { invertFill: c } : {}
}

/** a shape's gradient or pattern fill */
function lookOf(spPr: XEl | undefined, ctx: ColorCtx): FillLook | undefined {
  const grad = kid(spPr, 'gradFill')
  if (grad) {
    const stops = kids(kid(grad, 'gsLst'), 'gs')
      .map((gs) => ({ pos: Math.max(0, Math.min(1, num(gs.a.pos, 0)! / 100000)), color: safe(colorOf(gs, ctx)) }))
      .filter((s): s is { pos: number; color: string } => !!s.color)
      .sort((a, b) => a.pos - b.pos)
    if (!stops.length) return undefined
    const lin = kid(grad, 'lin')
    return { kind: 'gradient', stops, angle: lin ? num(lin.a.ang, 0)! / 60000 : 90, radial: !lin && !!kid(grad, 'path') }
  }
  const patt = kid(spPr, 'pattFill')
  if (patt) {
    const fg = safe(colorOf(kid(patt, 'fgClr'), ctx)) ?? '#000000'
    const bg = safe(colorOf(kid(patt, 'bgClr'), ctx)) ?? '#ffffff'
    return { kind: 'pattern', preset: patt.a.prst ?? 'pct5', fg, bg }
  }
  return undefined
}

/** a shape's fill and its look together */
function fullFill(spPr: XEl | undefined, ctx: ColorCtx, def: string | null): Fill {
  const f = fillOf(spPr, ctx)
  const look = lookOf(spPr, ctx)
  return { fill: f === undefined ? def : f, ...(look ? { look } : {}) }
}

function lineOf(spPr: XEl | undefined, ctx: ColorCtx): { color?: string; width?: number; dash?: string } | null | undefined {
  const ln = kid(spPr, 'ln')
  if (!ln) return undefined
  if (kid(ln, 'noFill')) return null
  const w = num(ln.a.w)
  const dash = val(kid(ln, 'prstDash'))
  return { color: safe(colorOf(kid(ln, 'solidFill'), ctx)), width: w !== undefined ? w / EMU_PER_PT : undefined, dash: dash && dash !== 'solid' ? dash : undefined }
}

/** a line the file gives in full (its color at least); null where it says none, undefined where it says nothing */
function ownLine(spPr: XEl | undefined, ctx: ColorCtx, defWidth: number): LineLook | null | undefined {
  const l = lineOf(spPr, ctx)
  if (l === null) return null
  if (!l?.color) return undefined
  return { color: l.color, width: l.width ?? defWidth, ...(l.dash ? { dash: l.dash } : {}) }
}

/** the text the cell at `k` of what was read shows */
export function cellText(cells: Omit<RangeValues, 'hidden'>, k: number, date1904: boolean): string {
  const v = cells.values[k]
  return cells.words?.[k] ?? (typeof v === 'number' ? (Number.isFinite(v) ? formatValue(v, cells.formats[k] || 'General', date1904).text : '') : v ? formatText(v, cells.formats[k]) : '')
}

/** whether labels of these settings show anything */
export const anyLabel = (l: DataLabels) => l.value || l.percent || l.category || l.series || !!l.bubbleSize || !!l.range || !!l.rich

/** the newer settings an element keeps in its extensions (`c:extLst`), as `c15:showLeaderLines` */
const extension = (el: XEl | undefined, name: string) => kids(kid(el, 'extLst'), 'ext').map((e) => kid(e, name)).find(Boolean)

async function labelsOf(el: XEl | undefined, ctx: ChartCtx, src: Sources, date1904: boolean): Promise<DataLabels | undefined> {
  if (!el) return undefined
  // (labels deleted show nothing, but a point's own that stand beside the word)
  const l = on(kid(el, 'delete')) ? { value: false, percent: false, category: false, series: false } : labelOf(el, ctx, undefined)
  // a point's own label (`c:dLbl`) over the series': shown, hidden, moved or with a text of its own
  const points: Record<number, DataLabels | null> = {}
  for (const d of kids(el, 'dLbl')) {
    const k = num(val(kid(d, 'idx')), -1)!
    if (k < 0 || !Number.isInteger(k)) continue
    if (on(kid(d, 'delete'))) {
      points[k] = null
      continue
    }
    const own = labelOf(d, ctx, l)
    const tx = kid(d, 'tx')
    const rich = kid(tx, 'rich')
    if (rich) own.rich = await cellFields(richRuns(rich, ctx), d, src, date1904)
    else if (kid(tx, 'strRef')) {
      const text = shownText(await source(tx, src), date1904)
      if (text) own.rich = [[{ text }]]
    }
    const at = kid(kid(d, 'layout'), 'manualLayout')
    const x = num(val(kid(at, 'x')), 0)!
    const y = num(val(kid(at, 'y')), 0)!
    if (x || y) own.move = { x: within(x, -1, 1, 0), y: within(y, -1, 1, 0) }
    points[k] = anyLabel(own) ? own : null
  }
  if (Object.keys(points).length) return { ...l, points }
  return anyLabel(l) ? l : undefined
}

/** what a point's label may say that leaves what it shows to the labels of its series */
const LOOKS = new Set(['idx', 'layout', 'tx', 'numFmt', 'spPr', 'txPr', 'extLst'])
/** the parts a label can show */
const PARTS = ['showVal', 'showPercent', 'showCatName', 'showSerName', 'showBubbleSize']

/**
 * A `c:dLbls` or `c:dLbl` element's labels, the look it leaves out taken from `under`. Labels that say which parts they
 * show have those and no others; a point's label that names no part shows what its series' do. Labels that only say
 * what they do not show have every other part, but in a file of Office 2007, where they have none.
 */
function labelOf(el: XEl, ctx: ChartCtx, under: DataLabels | undefined): DataLabels {
  const same = (ctx.left ? !PARTS.some((n) => kid(el, n)) : el.c.every((c) => LOOKS.has(c.n))) ? under : undefined
  const rest = ctx.left && !same && !PARTS.some((n) => on(kid(el, n)))
  const flag = (n: string, def = rest) => on(kid(el, n), def)
  const text = textLookOf(el, ctx) ?? under?.text
  const spPr = kid(el, 'spPr')
  const shape = spPr ? { fill: fullFill(spPr, ctx, null), line: ownLine(spPr, ctx, 0.75) ?? null } : under?.shape
  const rot = turnOf(kid(kid(el, 'txPr') ?? kid(kid(el, 'tx'), 'rich'), 'bodyPr')) ?? under?.rot
  const numFmt = kid(el, 'numFmt')
  // (a format linked to the source is the values' own)
  const format = numFmt ? (numFmt.a.sourceLinked === '1' || numFmt.a.sourceLinked === 'true' ? undefined : numFmt.a.formatCode) : under?.format
  const sep = textOf(kid(el, 'separator')) || under?.sep
  const pos = val(kid(el, 'dLblPos')) ?? under?.pos
  const ranged = extension(el, 'showDataLabelsRange')
  const range = ranged ? on(ranged) : under?.range
  const leaders = kid(el, 'showLeaderLines') ?? extension(el, 'showLeaderLines')
  const leader = leaders ? on(leaders) : under?.leader
  const bubbleSize = flag('showBubbleSize', same?.bubbleSize)
  return {
    value: flag('showVal', same?.value),
    percent: flag('showPercent', same?.percent),
    category: flag('showCatName', same?.category),
    series: flag('showSerName', same?.series),
    ...(bubbleSize ? { bubbleSize } : {}),
    ...(range ? { range } : {}),
    ...(leader ? { leader } : {}),
    ...(pos ? { pos } : {}),
    ...(format ? { format } : {}),
    ...(sep ? { sep } : {}),
    ...(text ? { text } : {}),
    ...(shape ? { shape } : {}),
    ...(rot ? { rot } : {}),
  }
}

/** how far the text of a body is turned, degrees clockwise; undefined where the file leaves it to Excel */
function turnOf(body: XEl | undefined): number | undefined {
  // -60000000 is the file's word for that
  const raw = num(body?.a.rot)
  const own = raw !== undefined && Number.isFinite(raw) && raw !== -60000000 ? raw / 60000 : undefined
  const lines = body?.a.vert === 'vert' ? 90 : body?.a.vert === 'vert270' ? -90 : undefined
  return own === undefined && lines === undefined ? undefined : ((own ?? 0) + (lines ?? 0)) % 360
}

/**
 * The runs of a label's own text with each field that shows a cell (`CELLREF`) as the text of that cell, else as the
 * one saved: a table beside the text says which cell a field is of. The text saved in the field is no more than its kind.
 */
async function cellFields(paras: TextRun[][], label: XEl, src: Sources, date1904: boolean): Promise<TextRun[][]> {
  if (!paras.some((p) => p.some((r) => r.field === 'CELLREF'))) return paras
  const table = kids(extension(label, 'dlblFieldTable'), 'dlblFTEntry').slice(0, MAX_RUNS)
  const fields = kids(kid(kid(label, 'tx'), 'rich'), 'p').flatMap((p) => kids(p, 'fld')).filter((f) => f.a.type === 'CELLREF')
  const shown = await Promise.all(fields.map(async (f) => {
    const entry = table.find((e) => textOf(kid(e, 'txfldGUID')) === f.a.id)
    const at = textOf(kid(entry, 'f'))
    const cells = at ? await src.read(at).catch(() => null) : null
    if (cells) take(src, cells.values.length)
    return entry && (cells?.values.length ? cellText(cells, 0, date1904) : textOf(kid(kid(kid(entry, 'dlblFieldTableCache'), 'pt'), 'v')))
  }))
  let k = 0
  return paras.map((p) => p.map((r) => (r.field === 'CELLREF' ? { ...r, text: shown[k++] ?? r.text } : r)))
}

/** the most paragraphs and runs read of one rich text */
const MAX_RUNS = 100

/** a rich text body's paragraphs as runs, each with the look it says over its paragraph's */
function richRuns(rich: XEl, ctx: ColorCtx): TextRun[][] {
  return kids(rich, 'p').slice(0, MAX_RUNS).map((p) => {
    const base = lookAt(kid(kid(p, 'pPr'), 'defRPr'), ctx)
    return p.c
      .filter((r) => r.n === 'r' || r.n === 'fld')
      .slice(0, MAX_RUNS)
      .map((r) => ({ ...base, ...lookAt(kid(r, 'rPr'), ctx), text: textOf(kid(r, 't')), ...(r.n === 'fld' && r.a.type ? { field: r.a.type } : {}) }))
  })
}

/** the labels point `k` of a series shows: its own, else the series'; undefined where it shows none */
export function labelsAt(s: { labels?: DataLabels }, k: number): DataLabels | undefined {
  const l = s.labels
  if (!l) return undefined
  const own = l.points?.[k]
  if (own !== undefined) return own ?? undefined
  return anyLabel(l) ? l : undefined
}

/** the most points read from a chart's saved values: `ptCount` is the file's word, and allocated as an array */
const MAX_CACHED = 100_000
/** the most points a chart reads from its cells and saved values together: one past it is shown as its placeholder */
export const MAX_CHART_POINTS = 250_000
/** the most series a chart has in Excel: one with more is shown as its placeholder */
export const MAX_SERIES = 255

/**
 * The most points the charts read together hold: a sheet's, a document's or a presentation's. Each chart has its own
 * budget (`MAX_CHART_POINTS`), which a file of a thousand small chart parts would take a thousand times: a series
 * that only says it has 100 000 points (`c:ptCount`) is a few bytes in the file and megabytes once read. A chart
 * read past it is shown as its placeholder.
 */
export const MAX_READ_POINTS = 1_000_000

/**
 * The points charts read together may still take (`MAX_READ_POINTS` to begin with): `left` for what a chart needs to
 * be drawn, `spare` for what it can do without (outer category levels, custom error amounts, label texts from cells,
 * titles of axes from cells), which is left out rather than the chart where it runs out.
 */
export interface PointBudget {
  left: number
  spare: number
}

export const pointBudget = (): PointBudget => ({ left: MAX_READ_POINTS, spare: MAX_READ_POINTS })

let keyed = 0

/** names for the charts of one document (`ChartModel.key`): its chart parts' names, told from every other document's */
export function chartKeys(): (part: string) => string {
  const doc = `${Date.now().toString(36)}.${Math.random().toString(36).slice(2, 10)}.${keyed++}`
  return (part) => `${doc}:${part}`
}

/** the points a chart's model holds that it is drawn from: its series' values and their categories */
export function modelPoints(m: ChartModel): number {
  let n = 0
  for (const g of m.groups) for (const s of g.series) n += s.values.length + s.cats.length
  return n
}

/** the points a chart's model holds that it could be drawn without */
function sparePoints(m: ChartModel): number {
  let n = 0
  for (const g of m.groups)
    for (const s of g.series) {
      n += s.labelRange?.length ?? 0
      for (const level of s.catLevels ?? []) n += level.length
      for (const e of s.errors ?? []) n += (e.plus?.length ?? 0) + (e.minus?.length ?? 0)
    }
  return n
}

/** a chart without the points it can do without, as a model of its own */
function bare(m: ChartModel): ChartModel {
  const groups = m.groups.map((g) => ({
    ...g,
    series: g.series.map(({ catLevels, labelRange, errors, ...s }) => ({ ...s, ...(labelRange ? { labelRange: [] } : {}), ...(errors ? { errors: errors.filter((e) => e.kind !== 'cust') } : {}) })),
  }))
  return { ...m, groups, ...(m.key !== undefined ? { key: `${m.key} bare` } : {}) }
}

/**
 * The model one more place shows of a chart, taking its points of `budget`; undefined where it has not the points
 * left that the chart is drawn from, a copy without the rest where only those run out. A chart part is read once, but
 * its model is posted with every slide and every batch of paragraphs that shows it: a part shown in a thousand places
 * would be held a thousand times.
 */
export function showable(budget: PointBudget, m: ChartModel): ChartModel | undefined {
  const n = modelPoints(m)
  if (n > budget.left) return undefined
  budget.left -= n
  const more = sparePoints(m)
  if (more > budget.spare) return bare(m)
  budget.spare -= more
  return m
}

/** where a chart's values come from: the workbook's cells, and the points it may still read */
interface Sources {
  read: RangeReader
  left: number
  /** what it may still read of what it can do without (`PointBudget.spare`) */
  spare: number
  /** the budget shared with the charts read with this one, and what this chart has taken of it */
  shared?: PointBudget
  taken: number
  takenSpare: number
}

class PastBudget extends Error {}

/** takes `n` points of the chart's budget, and of the one it shares; past either the chart is not read (its placeholder is shown) */
function take(src: Sources, n: number) {
  src.left -= n
  if (src.left < 0) throw new PastBudget(`more than ${MAX_CHART_POINTS} points in the chart`)
  if (!src.shared) return
  src.shared.left -= n
  src.taken += n
  if (src.shared.left < 0) throw new PastBudget(`more than ${MAX_READ_POINTS} points in the charts read together`)
}

/** a chart that was not read after all gives back what it took of the shared budget */
function giveBack(src: Sources) {
  if (src.shared) {
    src.shared.left += src.taken
    src.shared.spare += src.takenSpare
  }
  src.taken = src.takenSpare = 0
}

/**
 * Reads what a chart can do without, from the budget for that: what it reads there never costs a chart the points it
 * is drawn from. Undefined where that budget is spent, and nothing more is read of it then.
 */
async function spare<T>(src: Sources, read: (from: Sources) => T | Promise<T>): Promise<T | undefined> {
  if (src.spare <= 0 || (src.shared && src.shared.spare <= 0)) return undefined
  const from: Sources = { read: src.read, left: src.spare, spare: 0, shared: src.shared && { left: src.shared.spare, spare: 0 }, taken: 0, takenSpare: 0 }
  try {
    const got = await read(from)
    src.spare = from.left
    if (src.shared) {
      src.shared.spare -= from.taken
      src.takenSpare += from.taken
    }
    return got
  } catch (e) {
    if (!(e instanceof PastBudget)) throw e
    src.spare = 0
    return undefined
  }
}

/** a cache's points by index (`c:pt idx`), `ptCount` long */
function cacheOf(cache: XEl | undefined, src: Sources): { values: (string | null)[]; format?: string } | null {
  if (!cache) return null
  // (the count may be left out: then there are as many as the last point says)
  const said = kid(cache, 'ptCount')
  const count = said ? num(val(said), 0)! : kids(cache, 'pt').reduce((n, pt) => Math.max(n, num(pt.a.idx, -1)! + 1), 0)
  const n = Number.isFinite(count) ? Math.min(Math.max(0, Math.floor(count)), MAX_CACHED) : 0
  take(src, n)
  const values: (string | null)[] = new Array(n).fill(null)
  for (const pt of kids(cache, 'pt')) {
    const i = num(pt.a.idx, -1)!
    if (i >= 0 && i < n) values[i] = textOf(kid(pt, 'v'))
  }
  return { values, format: textOf(kid(cache, 'formatCode')) || undefined }
}

interface Read {
  values: (number | string | null)[]
  format?: string
  hidden?: boolean[]
  /** of a reference read from the cells: its columns (one area only) and its cells' formats */
  cols?: number
  formats?: (string | undefined)[]
  /** what its cells say that hold neither a number nor a text */
  words?: Record<number, string>
  /** stored as a multi-level reference, and the points its cache says it has */
  multi?: boolean
  points?: number
  /** of a multi-level reference: its outer levels, the next one first, and their cells' formats */
  outer?: (number | string | null)[][]
  outerFormats?: (string | undefined)[][]
}

const formatOf = (formats: (string | undefined)[]) => formats.find((x) => x && x !== 'General')

/** what was read for a name or a title, as its cells show it: dates and numbers in their format, texts in theirs */
const shownText = (r: Read | null, date1904: boolean): string =>
  (r?.values ?? []).map((v, k) => (v === null || v === '' ? '' : r!.formats ? cellText({ values: r!.values, formats: r!.formats }, k, date1904) : String(v))).filter(Boolean).join(' ')

/** a title whose text is a cell (`c:tx/c:strRef`): the cell's text, else the cached one */
async function referencedText(el: XEl | undefined, ctx: ChartCtx, src: Sources, size: number, bold = false): Promise<ChartText | undefined> {
  const text = shownText(await source(kid(el, 'tx'), src), ctx.date1904)
  if (!text) return undefined
  const look = textLookOf(el, ctx)
  return capText({ text, size: look?.size ?? size, bold: look?.bold ?? bold, ...(look?.color ? { color: look.color } : {}) }, look?.cap)
}

/** `c:builtInUnit`: what it divides by, and the label Excel writes for it */
const UNITS: Record<string, [number, string]> = dict({
  hundreds: [1e2, 'Hundreds'], thousands: [1e3, 'Thousands'], tenThousands: [1e4, 'x 10000'], hundredThousands: [1e5, 'x 100000'],
  millions: [1e6, 'Millions'], tenMillions: [1e7, 'x 10000000'], hundredMillions: [1e8, 'x 100000000'], billions: [1e9, 'Billions'], trillions: [1e12, 'Trillions'],
})

const unitsName = (text: string, look: TextLook | undefined, size: number): ChartText => {
  const { cap, ...rest } = look ?? {}
  return capText({ text, size, bold: true, ...rest }, cap)
}

/** an axis' title from a cell, and its display units */
async function axisTexts(a: ChartAxis, el: XEl, ctx: ChartCtx, src: Sources, size: number): Promise<ChartAxis> {
  a.title ??= await spare(src, (from) => referencedText(kid(el, 'title'), ctx, from, size, true))
  const units = kid(el, 'dispUnits')
  const built = UNITS[val(kid(units, 'builtInUnit'), '')!]
  const by = built?.[0] ?? num(val(kid(units, 'custUnit')))
  if (by === undefined || !(by > 0 && Number.isFinite(by))) return a
  a.units = by
  const label = kid(units, 'dispUnitsLbl')
  if (label) a.unitsLabel = richText(label, ctx, size, true) ?? (await spare(src, (from) => referencedText(label, ctx, from, size, true))) ?? unitsName(built?.[1] ?? `x ${by}`, textLookOf(label, ctx), size)
  return a
}

const refOf = (el: XEl | undefined) => kid(el, 'numRef') ?? kid(el, 'strRef') ?? kid(el, 'multiLvlStrRef')

/**
 * a data source (`c:cat`, `c:val`, `c:xVal`, `c:yVal`, `c:tx`): its reference read from the cells, else its cache;
 * `saved`: its cache, else the cells
 */
async function source(el: XEl | undefined, src: Sources, saved?: boolean): Promise<Read | null> {
  if (!el) return null
  const ref = refOf(el)
  const lit = kid(el, 'numLit') ?? kid(el, 'strLit')
  const f = textOf(kid(ref, 'f'))
  if (f && !(saved && desc(ref, 'pt'))) {
    const got = await src.read(f).catch(() => null)
    if (got) take(src, got.values.length)
    const multi = ref?.n === 'multiLvlStrRef'
    const points = multi ? num(val(kid(kid(ref, 'multiLvlStrCache'), 'ptCount'))) : undefined
    if (got) return { values: got.values, format: formatOf(got.formats), formats: got.formats, hidden: got.hidden, cols: got.cols, words: got.words, multi, points }
  }
  const cache = cacheOf(kid(ref, 'numCache') ?? kid(ref, 'strCache') ?? lit, src)
  return cache ? { values: cache.values, format: cache.format } : multiLevel(kid(ref, 'multiLvlStrCache'), src)
}

/** the most levels of categories read */
export const MAX_LEVELS = 8

/** multi-level categories as saved: the first level is the innermost, the labels next to the axis */
async function multiLevel(cache: XEl | undefined, src: Sources): Promise<Read | null> {
  const [first, ...rest] = kids(cache, 'lvl')
  if (!cache || !first) return null
  const read = (lvl: XEl, from = src) => cacheOf({ ...lvl, c: [kid(cache, 'ptCount')!, ...lvl.c].filter(Boolean) }, from)!.values
  const values = read(first)
  const outer = await spare(src, (from) => rest.slice(0, MAX_LEVELS - 1).map((lvl) => read(lvl, from)))
  return { values, outer }
}

/**
 * Categories read from a range of more than one column and row, taken apart, however the part stored the reference
 * (`c:numRef` too): a column per level (a row, where the series run along the rows), the innermost the last one.
 * `val`: the series' values, whose range says which way the series run.
 */
function levelsOf(r: Read, val: Read | null): Read {
  const { cols, values, hidden, formats } = r
  // (one column or one row is one level, whichever way the values run)
  if (!cols || !values.length || (!r.multi && (cols === 1 || cols === values.length))) return r
  const rows = values.length / cols
  const n = val?.values.length ?? 0
  const wide = val?.cols
  // (values down a column or along a row say it; else the shape that has as many lines as there are points)
  const points = r.points || n
  let across = wide && n > 1 && (wide === 1 || wide === n) ? wide === n : cols === points && rows !== points
  // (the values run one way and only the categories the other way are as many as they are)
  if (n > 1 && (across ? cols : rows) !== n && (across ? rows : cols) === n) across = !across
  const levels = across ? rows : cols
  if (levels < 2 || levels > MAX_LEVELS) return r
  const length = across ? cols : rows
  const at = <T>(list: T[], level: number) => Array.from({ length }, (_, k) => list[across ? level * cols + k : k * cols + level])
  // (ranges that do not go together give the labels next to the axis alone; a part that says it has levels keeps them)
  const fits = r.multi || !n || length === n
  const outer = fits ? Array.from({ length: levels - 1 }, (_, i) => levels - 2 - i) : []
  return {
    values: at(values, levels - 1),
    ...(formats ? { format: formatOf(at(formats, levels - 1)), formats: at(formats, levels - 1) } : { format: r.format }),
    ...(hidden ? { hidden: at(hidden, levels - 1) } : {}),
    outer: outer.map((l) => at(values, l)),
    ...(formats ? { outerFormats: outer.map((l) => at(formats, l)) } : {}),
  }
}

const toNum = (v: number | string | null | undefined): number | null => {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null
  if (v === null || v === undefined || v === '') return null
  const n = Number(v)
  return Number.isFinite(n) ? n : null
}

/** whether these are dates, blanks aside: numbers in a format with a day, month or year (one of hours alone names no date) */
function datesOnly(r: Read | null): boolean {
  if (!r?.format || !isDateFormat(r.format)) return false
  const bare = r.format.replace(/"[^"]*"|[\\_*].|\[(?![hms]+\])[^\]]*\]/gi, '')
  if (!/[yd]/i.test(bare) && /[hs]/i.test(bare)) return false
  // (values saved with the chart are texts all; a cell with a text is no date, whatever it says)
  const given = r.values.filter((v) => v !== null && v !== '')
  return given.length > 0 && given.every((v) => { const n = typeof v === 'number' || !r.formats ? toNum(v) : null; return n !== null && n >= 0 && n < 2_958_466 })
}

interface SeriesCtx {
  /** the `c:ofPieChart` the series is of */
  ofPie?: XEl
  ctx: ChartCtx
  read: Sources
  plotVisOnly: boolean
  /** the chart's categories are the cells of one row or column */
  oneLevel: () => Promise<boolean>
  /** a PivotChart: what its series are in its PivotTable */
  pivot?: PivotReader
  date1904: boolean
  style: ChartStyle
  /** the series in the chart, for a style's spread of shades */
  count: number
  /** radar: 'standard', 'marker' or 'filled' */
  radarStyle?: string
  /** the group's own word on markers, for series that say nothing of theirs (a line chart's `c:marker`, a scatter style) */
  markers: boolean
  /** a 3D group: its lines are ribbons, filled */
  three: boolean
  /** a bar chart on a slide, not of Office 2007: its bars are inverted below zero, and vary their colors, where it says nothing */
  barOfSlide?: boolean
  /** on a slide: the outline of an inverted bar */
  invertLine?: string
  /** the series read whose cells are all hidden, in a chart of visible cells only */
  unseen: Set<ChartSeries>
}

/** a series read; undefined for one that is not shown */
async function seriesOf(ser: XEl, i: number, type: ChartType, varyColors: boolean, sc: SeriesCtx): Promise<ChartSeries | undefined> {
  const { ctx, read, plotVisOnly, date1904, style } = sc
  const scatter = type === 'scatter' || type === 'bubble'
  const vals = kid(ser, scatter ? 'yVal' : 'val')
  const pivot = await sc.pivot?.(textOf(kid(refOf(vals), 'f')))
  if (pivot === 'total') return undefined
  // (a PivotChart whose table is not there shows what was saved with it)
  const saved = !!sc.pivot
  const tx = await source(kid(ser, 'tx'), read, saved)
  let given = shownText(tx, date1904) || textOf(kid(kid(ser, 'tx'), 'v'))
  let catSrc: Read | null
  let valSrc: Read | null
  if (pivot) {
    const { values, levels } = pivot
    take(read, values.values.length * (1 + levels.length))
    // (what is of no field Excel calls "Total", in the language it runs in: as it was saved)
    given = pivot.name ?? (given && given !== pivot.field ? given : 'Total')
    valSrc = { values: values.values, format: formatOf(values.formats) }
    const [inner, ...outer] = levels
    catSrc = !inner ? { values: values.values.map(() => textOf(desc(kid(ser, 'cat'), 'v')) || 'Total') } : { values: inner.values, format: formatOf(inner.formats), formats: inner.formats, outer: outer.map((l) => l.values), outerFormats: outer.map((l) => l.formats) }
  } else {
    catSrc = await source(kid(ser, scatter ? 'xVal' : 'cat'), read, saved)
    valSrc = await source(vals, read, saved)
    if (catSrc && !scatter) catSrc = levelsOf(catSrc, valSrc)
  }
  const name = given || `Series${num(val(kid(ser, 'idx')), i)! + 1}`
  const sizeSrc = type === 'bubble' ? await source(kid(ser, 'bubbleSize'), read) : null
  let values = (valSrc?.values ?? []).map(toNum)
  // (a saved value is a text; of a cell's the word, not a text that reads so)
  let missing = (valSrc?.values ?? []).map((v, k) => (valSrc!.formats ? valSrc!.words?.[k] : v) === '#N/A')
  let sizes = sizeSrc ? sizeSrc.values.map(toNum) : undefined
  // categories are shown as their cells show them; of saved ones the numbers and dates in the format saved with them
  const catText = (v: number | string | null, own: (string | undefined)[] | undefined, k: number) => {
    if (v === null) return ''
    if (own && typeof v === 'string') return formatText(v, own[k])
    const format = own ? own[k] : catSrc?.format
    const n = typeof v === 'number' ? v : format ? toNum(v) : null
    // (a number that is none, 1e999 read from a cell, has no format to be shown in)
    return n === null || !Number.isFinite(n) ? String(v) : formatValue(n, format || 'General', date1904).text
  }
  let cats = (catSrc?.values ?? []).map((v, k) => catText(v, catSrc?.formats, k))
  let catValues = !scatter && catSrc ? catSrc.values.map(toNum) : undefined
  let catLevels = scatter ? undefined : catSrc?.outer?.map((l, i) => cats.map((_, k) => catText(l[k] ?? null, catSrc!.outerFormats?.[i], k)))
  // a scatter series without X values, or with X values that are text, is numbered 1, 2, 3, ... (left undefined), as
  // Excel does; with numbers, a missing one leaves a gap
  const textX = !!catSrc?.values.some((v) => v !== null && v !== '' && toNum(v) === null)
  let xs = scatter && catSrc && !textX ? catSrc.values.map(toNum) : undefined
  // hidden rows / columns are left out where the chart shows visible cells only
  const hidden = valSrc?.hidden
  // (the points' own colors and labels, `c:dPt` and `c:dLbl`, are counted among those shown, as in Excel: its saved
  // values leave out the hidden ones too)
  const some = plotVisOnly && !!hidden?.some(Boolean)
  if (some) {
    const keep = (_: unknown, k: number) => !hidden![k]
    values = values.filter(keep)
    missing = missing.filter(keep)
    catValues = catValues?.filter(keep)
    // a group whose first row is hidden is named at its first row shown
    catLevels = catLevels?.map((level) => {
      let name = ''
      return level.flatMap((text, k) => {
        name = text || name
        if (hidden![k]) return []
        const out = name
        name = ''
        return [out]
      })
    })
    cats = cats.filter(keep)
    xs = xs?.filter(keep)
    sizes = sizes?.filter(keep)
  }
  const noCats = !cats.length
  if (noCats) cats = values.map((_, k) => String(k + 1))
  const spPr = kid(ser, 'spPr')
  const color = style.color(num(val(kid(ser, 'idx')), i)!, sc.count)
  const ownFill = fillOf(spPr, ctx)
  const look = lookOf(spPr, ctx)
  const lineOwn = lineOf(spPr, ctx)
  // lines, scatter, stock and radar draw lines; a filled radar draws areas as bars and areas do; a 3D line is a ribbon,
  // filled with its fill (or its line's color)
  const lined = (type === 'line' && !sc.three) || type === 'scatter' || type === 'stock' || (type === 'radar' && sc.radarStyle !== 'filled')
  const inverts = on(kid(ser, 'invertIfNegative'), sc.barOfSlide)
  const fill = lined ? null : ownFill === undefined ? (sc.three && type === 'line' ? (lineOwn?.color ?? color) : color) : ownFill
  const line =
    lineOwn === null
      ? null
      : lined
        ? { color: lineOwn?.color ?? color, width: lineOwn?.width ?? 2.25, dash: lineOwn?.dash }
        : lineOwn?.color
          ? { color: lineOwn.color, width: lineOwn.width ?? 0.75, dash: lineOwn.dash }
          : null
  const mk = kid(ser, 'marker')
  // a radar of style 'standard' has no markers; one of style 'marker' has them unless a series says none
  const markable = lined && !(type === 'radar' && sc.radarStyle === 'standard')
  // a series without a symbol of its own follows its group (and a radar its style)
  const symbol = val(kid(mk, 'symbol'), markable && sc.markers ? 'auto' : 'none')!
  const markerSpPr = kid(mk, 'spPr')
  const markerFill = fillOf(markerSpPr, ctx)
  const markerLine = lineOf(markerSpPr, ctx)
  const marker =
    symbol === 'none' || !markable
      ? null
      : {
          symbol: symbol === 'auto' ? ['diamond', 'square', 'triangle', 'x', 'star', 'circle'][i % 6] : symbol,
          size: num(val(kid(mk, 'size')), 5)!,
          // (null: the file says none)
          fill: markerFill === null ? undefined : (markerFill ?? line?.color ?? color),
          line: markerLine === null ? undefined : (markerLine?.color ?? line?.color ?? color),
        }
  const points: Record<number, ChartPoint> = {}
  // pie slices (and the points of a single series told to vary its colors) get the style's colors in turn, unless
  // the whole series has no fill
  const vary = varyColors && (lined || fill !== null)
  if (vary) values.forEach((_, k) => (points[k] = { color: style.color(k, values.length) }))
  // the "Other" slice of a pie of pie is the point after the last: a `c:dPt` or `c:dLbl` of that index is its own
  if (vary && sc.ofPie) points[values.length] = { color: style.color(values.length, values.length + 1) }
  for (const dPt of kids(ser, 'dPt')) {
    const k = num(val(kid(dPt, 'idx')), -1)!
    if (k < 0) continue
    const c = fillOf(kid(dPt, 'spPr'), ctx)
    const pl = lookOf(kid(dPt, 'spPr'), ctx)
    // (a point of a line has no fill to leave out)
    const none = c === null && !lined
    const edge = none ? ownLine(kid(dPt, 'spPr'), ctx, 0.75) : undefined
    points[k] = {
      ...points[k],
      ...(c || none ? { color: c } : {}),
      ...(edge !== undefined ? { line: edge } : {}),
      invertIfNegative: on(kid(dPt, 'invertIfNegative'), ctx.left && inverts),
      ...invertFillOf(dPt, ctx),
      ...(pl ? { look: pl } : {}),
      ...(kid(dPt, 'explosion') ? { explosion: num(val(kid(dPt, 'explosion')), 0) } : {}),
    }
  }
  // the points a split by hand takes into the second plot
  for (const p of kids(sc.ofPie && kid(sc.ofPie, 'custSplit'), 'secondPiePt')) {
    const k = num(val(p), -1)!
    if (k >= 0 && k < values.length) points[k] = { ...points[k], second: true }
  }
  const labels = await labelsOf(kid(ser, 'dLbls'), ctx, read, date1904)
  const ranged = extension(ser, 'datalabelsRange')
  // (texts there is no room for are none: a field of the label's text would say its kind)
  const labelRange = ranged && ((await spare(read, (from) => rangeTexts(ranged, from, sc, !!valSrc?.cols && valSrc.cols === valSrc.values.length))) ?? [])
  const trends = trendsOf(ser, ctx, style.text, line?.color ?? fill ?? color)
  const errors = await errorsOf(ser, type, ctx, style.text, read, some ? hidden : undefined)
  const explosion = num(val(kid(ser, 'explosion')))
  if (explosion) values.forEach((_, k) => (points[k] = { explosion, ...points[k] }))
  const out: ChartSeries = {
    name,
    ...(given ? {} : { unnamed: true }),
    cats,
    ...(noCats ? { noCats } : {}),
    ...(catLevels?.length ? { catLevels } : {}),
    ...(!scatter && catSrc?.format ? { catFormat: catSrc.format } : {}),
    ...(!scatter && !pivot && !catLevels?.length && datesOnly(catSrc) ? { dated: true } : {}),
    xs,
    ...(scatter && catSrc?.format ? { xFormat: catSrc.format } : {}),
    ...(catValues?.some((v) => v !== null) ? { catValues } : {}),
    values,
    ...(missing.includes(true) ? { missing: Object.fromEntries(missing.flatMap((no, k) => (no ? [[k, true as const]] : []))) } : {}),
    ...(sizes ? { sizes } : {}),
    format: valSrc?.format,
    fill,
    ...(look && fill !== null ? { look } : {}),
    line,
    marker,
    ...(kid(ser, 'smooth') ? { smooth: on(kid(ser, 'smooth')) } : {}),
    ...(kid(ser, 'shape') ? { shape: val(kid(ser, 'shape'), 'box') } : {}),
    invertIfNegative: inverts,
    ...invertFillOf(ser, ctx),
    ...(sc.invertLine ? { invertLine: sc.invertLine } : {}),
    points,
    labels,
    ...(labelRange ? { labelRange } : {}),
    ...(trends.length ? { trends } : {}),
    ...(errors.length ? { errors } : {}),
  }
  if (some && hidden!.every(Boolean)) sc.unseen.add(out)
  return out
}

/** whether the categories of a chart (of its first series that has any) are the cells of one row or column: not several levels, texts of its own or none */
async function oneLevel(plot: XEl, read: RangeReader): Promise<boolean> {
  const cat = plot.c.flatMap((g) => kids(g, 'ser')).map((ser) => kid(ser, 'cat') ?? kid(ser, 'xVal')).find(Boolean)
  const ref = refOf(cat)
  const f = textOf(kid(ref, 'f'))
  if (!f) return false
  const got = await read(f).catch(() => null)
  return got ? !got.cols || got.cols === 1 || got.cols === got.values.length : kids(kid(ref, 'multiLvlStrCache'), 'lvl').length < 2
}

/**
 * The texts of a series' points from the range of cells its labels name (`el`), as the cells show them. The points
 * shown take them in turn: the hidden cells of the range are left out where the chart shows visible cells only, not
 * those beside hidden points; points past its end have none. An area of one row or one column is taken whole. Of a
 * larger one a point has a row, or a column where the values of the series are in a row (`across`): what the first
 * column (row) that is shown has there, or, in a chart whose categories are not one row or column of cells, the texts
 * of all of them, an empty cell before another standing for the text above it, as in categories of several levels.
 */
async function rangeTexts(el: XEl, src: Sources, { plotVisOnly, date1904, oneLevel }: SeriesCtx, across: boolean): Promise<string[] | undefined> {
  const f = textOf(kid(el, 'f'))
  const got = f ? await src.read(f).catch(() => null) : null
  if (!got) return cacheOf(kid(el, 'dlblRangeCache'), src)?.values.map((v) => v ?? '')
  take(src, got.values.length)
  const out: string[] = []
  const seen = (k: number) => !(plotVisOnly && got.hidden[k])
  let from = 0
  for (const [cols, cells] of got.areas ?? [[got.cols ?? 1, got.values.length]]) {
    const rows = cells / cols
    const whole = cols === 1 || rows === 1
    const [points, lines] = whole ? [cells, 1] : across ? [cols, rows] : [rows, cols]
    const start = from
    const at = (point: number, line: number) => start + (across && !whole ? line * cols + point : point * lines + line)
    from += cells
    const shown = Array.from({ length: lines }, (_, line) => line).filter((line) => Array.from({ length: points }, (_, k) => k).some((k) => seen(at(k, line))))
    const some = whole || (await oneLevel()) ? shown.slice(0, 1) : shown
    const above: string[] = []
    for (let k = 0; k < points; k++) {
      if (!some.some((line) => seen(at(k, line)))) continue
      const texts = some.map((line) => cellText(got, at(k, line), date1904))
      const last = texts.map(Boolean).lastIndexOf(true)
      for (let i = 0; i < texts.length; i++) texts[i] ? (above[i] = texts[i]) : i < last && (texts[i] = above[i] ?? '')
      out.push(texts.filter(Boolean).join(' '))
    }
  }
  return out
}

/** the most trend lines read of one series */
const MAX_TRENDS = 4
const TRENDS = ['linear', 'log', 'poly', 'power', 'exp', 'movingAvg']

function trendsOf(ser: XEl, ctx: ChartCtx, ink: string, color: string): Trendline[] {
  return kids(ser, 'trendline')
    .slice(0, MAX_TRENDS)
    .flatMap((t) => {
      const type = val(kid(t, 'trendlineType'), 'linear') as Trendline['type']
      if (!TRENDS.includes(type)) return []
      const n = (name: string, def: number) => num(val(kid(t, name)), def)!
      const intercept = num(val(kid(t, 'intercept')))
      const label = kid(t, 'trendlineLbl')
      const numFmt = kid(label, 'numFmt')
      const name = textOf(kid(t, 'name'))
      const own = lineOf(kid(t, 'spPr'), ctx)
      const text = textLookOf(label, ctx)
      return [{
        type,
        order: Math.round(within(n('order', 2), 2, 6, 2)),
        period: Math.round(within(n('period', 2), 2, 100_000, 2)),
        forward: within(n('forward', 0), 0, 1e12, 0),
        backward: within(n('backward', 0), 0, 1e12, 0),
        ...(intercept !== undefined && Number.isFinite(intercept) ? { intercept } : {}),
        equation: on(kid(t, 'dispEq')),
        rSquared: on(kid(t, 'dispRSqr')),
        ...(name ? { name: name.slice(0, 500) } : {}),
        line: own === null ? null : { color: own?.color ?? (own ? color : ink), width: own?.width ?? 0.75, ...(own?.dash ? { dash: own.dash } : {}) },
        ...(numFmt?.a.formatCode && numFmt.a.formatCode !== 'General' ? { format: numFmt.a.formatCode } : {}),
        ...(text ? { text } : {}),
      }]
    })
}

async function errorsOf(ser: XEl, type: ChartType, ctx: ChartCtx, ink: string, src: Sources, hidden: boolean[] | undefined): Promise<ErrorBars[]> {
  const out: ErrorBars[] = []
  for (const e of kids(ser, 'errBars').slice(0, 2)) {
    const kind = val(kid(e, 'errValType'), 'fixedVal') as ErrorBars['kind']
    const side = val(kid(e, 'errBarType'), 'both') as ErrorBars['side']
    const amounts = async (name: string) => (await spare(src, (from) => source(kid(e, name), from)))?.values.map(toNum).filter((_, k) => !hidden?.[k])
    const value = num(val(kid(e, 'val')), 0)!
    out.push({
      dir: (type === 'scatter' || type === 'bubble') && val(kid(e, 'errDir')) === 'x' ? 'x' : 'y',
      side: side === 'plus' || side === 'minus' ? side : 'both',
      kind,
      value: Number.isFinite(value) ? value : 0,
      ...(kind === 'cust' ? { plus: await amounts('plus'), minus: await amounts('minus') } : {}),
      cap: !on(kid(e, 'noEndCap')),
      line: ownLine(kid(e, 'spPr'), ctx, 0.75) === null ? null : (ownLine(kid(e, 'spPr'), ctx, 0.75) ?? { color: ink, width: 0.75 }),
    })
  }
  return out
}

function tableOf(el: XEl | undefined, ctx: ChartCtx, axis: string): DataTable | undefined {
  if (!el) return undefined
  const line = ownLine(kid(el, 'spPr'), ctx, 0.75)
  const text = textLookOf(el, ctx)
  return {
    horizontal: on(kid(el, 'showHorzBorder'), ctx.left),
    vertical: on(kid(el, 'showVertBorder'), ctx.left),
    outline: on(kid(el, 'showOutline'), ctx.left),
    keys: on(kid(el, 'showKeys'), ctx.left),
    line: line === null ? null : (line ?? { color: axis, width: 0.75 }),
    ...(text ? { text } : {}),
  }
}

function axisOf(el: XEl, ctx: ChartCtx, defSize: number): ChartAxis {
  const scaling = kid(el, 'scaling')
  const [low, high] = ['min', 'max'].map((n) => num(val(kid(scaling, n))))
  const turned = low !== undefined && high !== undefined && low > high
  const fmt = kid(el, 'numFmt')
  const crosses = val(kid(el, 'crosses'))
  const grid = kid(el, 'majorGridlines')
  const gridLine = grid ? ownLine(kid(grid, 'spPr'), ctx, 0.75) : undefined
  const axLine = ownLine(kid(el, 'spPr'), ctx, 0.75)
  const text = textLookOf(el, ctx)
  // -60000000 is the file's word for "as Excel sees fit"
  const rotRaw = num(kid(kid(el, 'txPr'), 'bodyPr')?.a.rot)
  const rot = rotRaw !== undefined && rotRaw !== -60000000 && Number.isFinite(rotRaw) ? Math.max(-90, Math.min(90, rotRaw / 60000)) : undefined
  const base = val(kid(el, 'baseTimeUnit'))
  const major = val(kid(el, 'majorTimeUnit'))
  const labelPos = val(kid(el, 'tickLblPos'), 'nextTo')
  const skip = num(val(kid(el, 'tickLblSkip')))
  return {
    ...(labelPos === 'low' || labelPos === 'high' ? { labelPos } : {}),
    ...(skip !== undefined && skip >= 1 ? { skip: Math.floor(skip) } : {}),
    ...(on(kid(el, 'noMultiLvlLbl')) ? { oneLevel: true } : {}),
    ...(major === 'days' || major === 'months' || major === 'years' ? { majorUnit: major } : {}),
    ...(rot !== undefined ? { rot } : {}),
    ...(base === 'days' || base === 'months' || base === 'years' ? { baseUnit: base } : {}),
    ...(gridLine !== undefined ? { grid: gridLine } : {}),
    ...(axLine !== undefined ? { line: axLine } : {}),
    ...(text ? { text } : {}),
    id: val(kid(el, 'axId'), '')!,
    ...(el.n === 'catAx' && on(kid(el, 'auto'), ctx.left) ? { auto: true } : {}),
    kind: el.n === 'catAx' ? 'cat' : el.n === 'dateAx' ? 'date' : el.n === 'serAx' ? 'ser' : 'val',
    pos: val(kid(el, 'axPos'), 'b')!,
    deleted: on(kid(el, 'delete')),
    // (a minimum above the maximum: the axis is upside down)
    reverse: (val(kid(scaling, 'orientation')) === 'maxMin') !== turned,
    logBase: num(val(kid(scaling, 'logBase'))),
    min: turned ? high : low,
    max: turned ? low : high,
    major: num(val(kid(el, 'majorUnit'))),
    format: fmt && fmt.a.sourceLinked !== '1' ? fmt.a.formatCode : undefined,
    gridlines: !!kid(el, 'majorGridlines'),
    labels: val(kid(el, 'tickLblPos'), 'nextTo') !== 'none',
    title: richText(kid(el, 'title'), ctx, defSize, true),
    crossAx: val(kid(el, 'crossAx'), '')!,
    crosses: crosses === 'min' || crosses === 'max' ? crosses : 'autoZero',
    crossesAt: num(val(kid(el, 'crossesAt'))),
    ...(val(kid(el, 'crossBetween')) === 'midCat' ? { onTicks: true } : {}),
  }
}

function layoutOf(el: XEl | undefined): ChartLayout | undefined {
  const m = kid(kid(el, 'layout'), 'manualLayout')
  if (!m) return undefined
  const x = num(val(kid(m, 'x')))
  const y = num(val(kid(m, 'y')))
  const w = num(val(kid(m, 'w')))
  const h = num(val(kid(m, 'h')))
  // only 'edge' positions (fractions from the top left) are read; 'factor' ones move Excel's own layout
  if (x === undefined || y === undefined || w === undefined || h === undefined || val(kid(m, 'xMode')) === 'factor' || val(kid(m, 'yMode')) === 'factor') return undefined
  return { x, y, w, h, target: val(kid(m, 'layoutTarget')) === 'inner' ? 'inner' : 'outer' }
}

/** whether each value of the series has a date to stand at, and the dates are no further apart than an axis goes */
function placedBy(dates: (number | null)[], series: ChartSeries[]): boolean {
  const given = dates.filter((d) => d !== null)
  const far = given.reduce((a, d) => Math.max(a, d), -Infinity) - given.reduce((a, d) => Math.min(a, d), Infinity)
  return far < MAX_DAYS && series.every((s) => s.values.every((v, i) => v === null || (dates[i] ?? null) !== null))
}

/** the charts drawn over dates */
const TIMED = new Set<ChartType>(['bar', 'line', 'area', 'stock'])

/** what the place that shows a chart decides about it */
export interface ChartOptions {
  theme: Theme
  budget?: PointBudget
  /** a slide's color map: which of the theme's colors `tx1`, `bg1`, … are there */
  clrMap?: Record<string, string>
  /** a chart area the file says nothing about shows what is behind it (on a slide), not a white box */
  clear?: boolean
  /**
   * the chart is a presentation's: PowerPoint outlines inverted bars in the text's color, and its dark chart styles have
   * a background of the text's color as it is
   */
  slides?: boolean
  /**
   * The file is not one of Office 2007 (`OpcPackage.ofOffice2007`): hidden cells, empty ones, the lines of the table, the
   * automatic title and the like are then on where the file leaves their element out. Never so what would hide a part of
   * the chart or change what it shows: an axis is deleted, a legend or a title lies over the plot, a line is smooth,
   * a trend line has its equation, and (but on a slide) a bar is hollow below zero only where the file says so.
   */
  left?: boolean
}

/**
 * The chart in `root` (a chart part's `c:chartSpace`), or null where it has no kind this reads (it stays a placeholder).
 * `read` gives a series reference's cells; `theme` resolves its colors; `budget` is shared by the charts read together;
 * `saved`: the chart is of a document or a slide.
 */
export async function readChart(root: XEl | undefined, opts: ChartOptions & { date1904: boolean; read: RangeReader; pivot?: PivotReader; saved?: boolean }): Promise<ChartModel | null> {
  const src: Sources = { read: opts.read, left: MAX_CHART_POINTS, spare: MAX_CHART_POINTS, shared: opts.budget, taken: 0, takenSpare: 0 }
  try {
    const model = await readModel(root, opts, src)
    if (!model) giveBack(src)
    return model
  } catch (e) {
    giveBack(src)
    throw e
  }
}

/**
 * Whether "Vary colors by point" has an effect on a group of this kind in a chart of `count` series: on the slices of
 * pies, else where the chart has one series. Office ignores it in a chart of several, and in areas and filled radars
 * ([MS-OI29500] 21.2.2.227). Lines, scatter charts and other radars are drawn in one color here, so they are named by it.
 */
export const variesColors = (type: ChartType | 'ofPie', count: number): boolean => type === 'pie' || type === 'doughnut' || type === 'ofPie' || (count === 1 && (type === 'bar' || type === 'bubble'))

/**
 * Whether the legend of a chart names the points of its one shown series, as Excel does where the colors vary by point.
 * Lines, scatter charts and radars count too, which are drawn in one color here.
 */
function listsPoints(plot: XEl, shown: ChartSeries[]): boolean {
  const [g, ...more] = plot.c.filter((x) => GROUPS[x.n] && kid(x, 'ser'))
  if (!g || more.length || shown.length !== 1 || shown[0].trends?.length || !on(kid(g, 'varyColors'))) return false
  const type = GROUPS[g.n]
  return type === 'bar' || type === 'line' || type === 'scatter' || type === 'bubble' || (type === 'radar' && val(kid(g, 'radarStyle')) !== 'filled')
}

/** The series on one category axis have its categories: those that name none take them from the first that does. */
function shareCats(groups: ChartGroup[]) {
  const byCats = groups.filter((g) => g.type !== 'scatter' && g.type !== 'bubble')
  for (const g of byCats) {
    if (!g.series.some((s) => s.noCats)) continue
    const named = byCats.filter((x) => x === g || (g.axIds[0] && x.axIds[0] === g.axIds[0])).flatMap((x) => x.series).find((s) => !s.noCats && s.cats.length)
    if (!named) continue
    const { cats, catLevels, catFormat, catValues } = named
    for (const s of g.series) if (s.noCats) Object.assign(s, { cats, ...(catLevels ? { catLevels } : {}), ...(catFormat ? { catFormat } : {}), ...(catValues ? { catValues } : {}) })
  }
}

async function readModel(root: XEl | undefined, opts: ChartOptions & { date1904: boolean; pivot?: PivotReader; saved?: boolean }, src: Sources): Promise<ChartModel | null> {
  const chart = kid(root, 'chart')
  const plot = kid(chart, 'plotArea')
  if (!chart || !plot) return null
  // (a chart may map the colors itself: `c:clrMapOvr`)
  const left = !!opts.left
  const ctx: ChartCtx = { theme: opts.theme, clrMap: kid(root, 'clrMapOvr')?.a.bg1 ? kid(root, 'clrMapOvr')!.a : opts.clrMap, date1904: opts.date1904, left }
  const style = chartStyle(styleOf(root), ctx, opts.slides)
  const base = txLook(root, ctx)
  const font = textLookOf(root, ctx)?.font
  const fontSize = base?.size || 10
  const textColor = base?.color ?? style.text
  const pivot = kid(root, 'pivotSource') && (opts.pivot ?? (async () => undefined))
  // (a PivotChart shows its table wherever it is hidden)
  const plotVisOnly = !pivot && on(kid(chart, 'plotVisOnly'), left)
  const groups: ChartGroup[] = []
  let seriesIndex = 0
  // a series' place in the file → its place in plot order: legend entries deleted are named by the former
  const listedAt = new Map<number, number>()
  const unseen = new Set<ChartSeries>()
  let level: Promise<boolean> | undefined
  const count = plot.c.reduce((a, g) => a + (GROUPS[g.n] ? kids(g, 'ser').length : 0), 0)
  if (count > MAX_SERIES) return null
  for (const g of plot.c) {
    const type = GROUPS[g.n]
    if (!type) continue
    const grouping = val(kid(g, 'grouping'), type === 'bar' ? 'clustered' : 'standard') as Grouping
    const radarStyle = type === 'radar' ? val(kid(g, 'radarStyle'), 'marker') : undefined
    const series: ChartSeries[] = []
    const barOfSlide = left && !!opts.slides && type === 'bar'
    const varyColors = on(kid(g, 'varyColors'), type === 'pie' || type === 'doughnut' || barOfSlide) && variesColors(type, count)
    // a line chart marks its points unless it says not to; a scatter chart of style line or smooth has no markers
    const scatterStyle = val(kid(g, 'scatterStyle'))
    const markers = type === 'scatter' ? scatterStyle !== 'line' && scatterStyle !== 'smooth' : on(kid(g, 'marker'), true)
    const three = g.n.includes('3D')
    const ofPie = g.n === 'ofPieChart' ? g : undefined
    const sc: SeriesCtx = { ctx, read: src, plotVisOnly, oneLevel: () => (level ??= oneLevel(plot, src.read)), pivot, date1904: opts.date1904, style, count, radarStyle, markers, three, ofPie, barOfSlide, unseen, ...(opts.slides ? { invertLine: scheme('tx1', [], ctx, '#000000') } : {}) }
    // drawn, stacked and listed in their plot order (`c:order`); their colors go by `c:idx`
    const places: number[] = []
    const inFile = seriesIndex
    const sers = kids(g, 'ser').map((ser, at) => ({ ser, at, order: num(val(kid(ser, 'order')), at)! })).sort((a, b) => a.order - b.order || a.at - b.at)
    const groupLabels = await labelsOf(kid(g, 'dLbls'), ctx, src, opts.date1904)
    for (const { ser, at } of sers) {
      const s = await seriesOf(ser, inFile + at, type, varyColors, sc)
      if (!s) continue
      // (a series with an element of its own for its labels never takes those of its group, whatever that says)
      if (!kid(ser, 'dLbls')) s.labels = groupLabels
      places[at] = seriesIndex
      series.push(s)
      seriesIndex++
    }
    places.forEach((to, at) => listedAt.set(inFile + at, to))
    // a group with no series draws nothing (and has no values to scale)
    if (!series.length) continue
    groups.push({
      type,
      dir: val(kid(g, 'barDir')) === 'bar' ? 'bar' : 'col',
      grouping,
      gapWidth: within(num(val(kid(g, 'gapWidth')), 150)!, 0, 500, 150),
      overlap: within(num(val(kid(g, 'overlap')), grouping === 'stacked' || grouping === 'percentStacked' ? 100 : 0)!, -100, 100, 0),
      varyColors,
      holeSize: within(num(val(kid(g, 'holeSize')), 50)!, 10, 90, 50),
      firstSliceAng: within(num(val(kid(g, 'firstSliceAng')), 0)!, 0, 360, 0),
      scatterStyle: val(kid(g, 'scatterStyle')),
      ...(radarStyle ? { radarStyle } : {}),
      ...(ofPie ? { ofPie: ofPieOf(ofPie, ctx, textColor) } : {}),
      ...(type === 'bubble'
        ? {
            bubbleScale: within(num(val(kid(g, 'bubbleScale')), 100)!, 0, 300, 100),
            sizeRepresents: val(kid(g, 'sizeRepresents')) === 'w' ? ('w' as const) : ('area' as const),
            showNegBubbles: on(kid(g, 'showNegBubbles'), left),
          }
        : {}),
      ...(type === 'stock' || (!three && (type === 'line' || type === 'area')) ? lineParts(g, type, ctx, textColor) : {}),
      ...(three ? { three, gapDepth: within(num(val(kid(g, 'gapDepth')), 150)!, 0, 500, 150), ...(type === 'bar' ? { shape: val(kid(g, 'shape'), 'box') } : {}) } : {}),
      ...(type === 'surface' ? surfaceParts(g, ctx, style) : {}),
      axIds: kids(g, 'axId').map((a) => a.a.val ?? ''),
      series,
    })
  }
  if (!groups.length || !groups.some((g) => g.series.length)) return null
  // A series whose cells are all hidden is not in the chart, nor in its legend: the others have the room and the names
  // of the categories. (Where that is every one of them, the chart stays as it is, without points.)
  const all = groups.flatMap((g) => g.series)
  const gone = all.some((s) => !unseen.has(s)) ? unseen : new Set<ChartSeries>()
  if (gone.size) {
    for (const g of groups) g.series = g.series.filter((s) => !gone.has(s))
    groups.splice(0, groups.length, ...groups.filter((g) => g.series.length))
    // (the legend lists the series, then the trend lines of them all; -1: not in it)
    const kept = all.filter((s) => !gone.has(s))
    for (const [at, to] of listedAt) listedAt.set(at, kept.indexOf(all[to]))
    let n = kept.length
    all.flatMap((s) => (s.trends ?? []).map(() => s)).forEach((s, k) => listedAt.set(all.length + k, gone.has(s) ? -1 : n++))
  }
  const axes: ChartAxis[] = []
  for (const a of plot.c) if (a.n === 'catAx' || a.n === 'valAx' || a.n === 'dateAx' || a.n === 'serAx') axes.push(await axisTexts(axisOf(a, ctx, fontSize), a, ctx, src, fontSize))
  for (const g of groups) {
    const units = axes.find((a) => a.id === g.axIds[1])?.units
    if (units) for (const s of g.series) s.units = units
    const cap = axes.find((a) => a.id === g.axIds[0])?.text?.cap
    if (cap) for (const s of g.series) s.catLevels = s.catLevels?.map((l) => l.map((x) => cased(x, cap)))
  }
  shareCats(groups)
  // A title without text of its own is the automatic one: the name of the one series shown (of a pie the first, the
  // only one it draws), else "Chart Title". A chart without a title has that name over it too, unless it was deleted.
  const titleEl = kid(chart, 'title')
  const shown = all.filter((s) => !gone.has(s) && !unseen.has(s))
  const named = shown.length === 1 || (shown.length && groups.length === 1 && groups[0].type === 'pie') ? shown[0] : undefined
  // (without a size of text in the chart they are as large as its other texts, and 18 pt in a file of Office 2007)
  const size = base?.size ? fontSize * 1.2 : left ? fontSize : 18
  const auto = (): ChartText => {
    const { cap, ...look } = textLookOf(titleEl, ctx) ?? {}
    return capText({ text: named && !named.unnamed ? named.name : 'Chart Title', size, bold: true, ...look }, cap)
  }
  let title = titleEl ? (richText(titleEl, ctx, size, true) ?? (await referencedText(titleEl, ctx, src, size, true)) ?? auto()) : undefined
  if (!titleEl && named && !named.unnamed && !on(kid(chart, 'autoTitleDeleted'), left)) title = auto()
  if (title) {
    title.color ??= textColor
    if (on(kid(titleEl, 'overlay'))) title.overlay = true
  }
  // An automatic axis is one of dates where the categories of its first series are dates, be they another's that it
  // shares. (A table of values under the plot has a column for each category, not for each day; a label on every n-th
  // category says nothing of days. Where a value has no date, as those a later series has more of, all stay beside
  // each other.)
  if (!kid(plot, 'dTable'))
    for (const a of axes.filter((a) => a.auto)) {
      const on = groups.filter((g) => g.axIds[0] === a.id && TIMED.has(g.type)).flatMap((g) => g.series)
      const dates = on[0]?.catValues
      if (!dates || !on.some((s) => s.dated && s.catValues === dates) || !placedBy(dates, on)) continue
      a.kind = 'date'
      delete a.skip
    }
  const legend = kid(chart, 'legend')
  const legendText = textLookOf(legend, ctx)
  const spPr = kid(root, 'spPr')
  const border = lineOf(spPr, ctx)
  const bg = fillOf(spPr, ctx)
  const bgLook = lookOf(spPr, ctx)
  const plotSp = kid(plot, 'spPr')
  const plotFill = fillOf(plotSp, ctx)
  const plotLook = lookOf(plotSp, ctx)
  const plotBorder = ownLine(plotSp, ctx, 0.75)
  const table = tableOf(kid(plot, 'dTable'), ctx, style.axis)
  const view3d = groups.some((g) => g.three) ? viewOf(chart, groups, ctx) : undefined
  return {
    title,
    ...(view3d ? { view3d } : {}),
    legend: legend
      ? {
          pos: val(kid(legend, 'legendPos'), 'r')!,
          // (one that names the points of a series has its own room in Excel, whatever the file says; not in Word and PowerPoint)
          overlay: on(kid(legend, 'overlay')) && (!!opts.saved || !listsPoints(plot, groups.flatMap((g) => g.series))),
          deleted: kids(legend, 'legendEntry')
            .filter((e) => on(kid(e, 'delete')))
            .map((e) => num(val(kid(e, 'idx')), -1)!)
            // (a pie's entries are its points)
            .map((i) => (groups.some((g) => g.varyColors && (g.type === 'pie' || g.type === 'doughnut')) ? i : (listedAt.get(i) ?? i))),
          ...(legendText ? { text: legendText } : {}),
        }
      : undefined,
    groups,
    axes,
    plot: layoutOf(plot),
    ...(table ? { table } : {}),
    fontSize,
    textColor,
    ...(font ? { font } : {}),
    // (a dark style's text is light: its background stays with it)
    bg: bg === undefined ? (style.bg ?? (opts.clear && !spPr ? null : undefined)) : bg,
    ...(bgLook ? { bgLook } : {}),
    border: border === null || (opts.clear && !spPr) ? null : border?.color,
    plotFill: plotFill === undefined ? style.plot : plotFill,
    ...(plotLook ? { plotLook } : {}),
    ...(plotBorder !== undefined ? { plotBorder } : {}),
    ...(on(kid(root, 'roundedCorners'), left) ? { rounded: true } : {}),
    gridColor: style.grid,
    axisColor: style.axis,
    blanks: ((b) => (b === 'zero' || b === 'span' ? b : 'gap'))(val(kid(chart, 'dispBlanksAs'), left ? 'zero' : 'gap')),
    date1904: opts.date1904,
  }
}

/**
 * A chart of a Word document or PowerPoint slide: its values are those saved with it (the workbook they come from is
 * embedded in the file and not read), its colors resolved against the document's theme.
 */
export function readSavedChart(root: XEl | undefined, opts: ChartOptions): Promise<ChartModel | null> {
  return readChart(root, { ...opts, date1904: on(kid(root, 'date1904')), read: async () => null, saved: true })
}

/** a 3D chart's view, its walls and floor; Excel's defaults where the file gives none */
function viewOf(chart: XEl, groups: ChartGroup[], ctx: ChartCtx): View3D {
  const v = kid(chart, 'view3D')
  const pie = groups[0].type === 'pie'
  // a chart with a depth axis (series one behind another) or a surface is drawn in perspective unless it says not
  const deep = groups.some((g) => g.type === 'surface' || (g.grouping === 'standard' && g.type !== 'pie'))
  const wall = (n: string) => {
    const el = kid(chart, n)
    const sp = kid(el, 'spPr')
    if (!sp) return undefined
    const line = ownLine(sp, ctx, 0.75)
    return { ...fullFill(sp, ctx, null), ...(line !== undefined ? { line } : {}) }
  }
  const hp = num(val(kid(v, 'hPercent')))
  const floor = wall('floor')
  const side = wall('sideWall')
  const back = wall('backWall')
  return {
    rotX: within(num(val(kid(v, 'rotX')), pie ? 30 : 15)!, -90, 90, 15),
    rotY: within(num(val(kid(v, 'rotY')), pie ? 0 : 20)!, 0, 360, 20),
    rightAngle: pie ? false : on(kid(v, 'rAngAx'), !deep),
    perspective: within(num(val(kid(v, 'perspective')), 30)!, 0, 240, 30),
    depthPercent: within(num(val(kid(v, 'depthPercent')), 100)!, 20, 2000, 100),
    ...(hp !== undefined && Number.isFinite(hp) ? { hPercent: within(hp, 5, 500, 100) } : {}),
    ...(floor ? { floor } : {}),
    ...(side ? { side } : {}),
    ...(back ? { back } : {}),
  }
}

/** the built-in style number: Excel 2010's own (`c14:style`, 101…148) where it is given, else `c:style` */
function styleOf(root: XEl | undefined): number | undefined {
  for (const el of root?.c ?? []) {
    // the XML reader may already have taken the c14 choice out of its AlternateContent: then 101…148 arrives here
    if (el.n === 'style') {
      const s = num(el.a.val)
      return s !== undefined && s > 100 ? s - 100 : s
    }
    if (el.n === 'AlternateContent') {
      const choice = kid(el, 'Choice')
      const s14 = num(kid(choice, 'style')?.a.val)
      if (s14 !== undefined) return s14 > 100 ? s14 - 100 : s14
      const fb = num(kid(kid(el, 'Fallback'), 'style')?.a.val)
      if (fb !== undefined) return fb
    }
  }
  return undefined
}

/** a stock or line group's high-low lines and up-down bars, and a line or area group's drop lines */
function lineParts(g: XEl, type: ChartType, ctx: ColorCtx, textColor: string): Pick<ChartGroup, 'hiLow' | 'upDown' | 'dropLines'> {
  const dl = kid(g, 'dropLines')
  const drop = dl ? { dropLines: ownLine(kid(dl, 'spPr'), ctx, 0.75) ?? { color: textColor, width: 0.75 } } : {}
  if (type === 'area') return drop
  const hl = kid(g, 'hiLowLines')
  const ud = kid(g, 'upDownBars')
  const bar = (el: XEl | undefined, def: string) => ({ ...fullFill(kid(el, 'spPr'), ctx, def), line: ownLine(kid(el, 'spPr'), ctx, 0.75) ?? { color: textColor, width: 0.75 } })
  return {
    ...drop,
    hiLow: hl ? (ownLine(kid(hl, 'spPr'), ctx, 0.75) ?? { color: textColor, width: 0.75 }) : null,
    ...(ud ? { upDown: { gapWidth: num(val(kid(ud, 'gapWidth')), 150)!, up: bar(kid(ud, 'upBars'), '#ffffff'), down: bar(kid(ud, 'downBars'), '#000000') } } : {}),
  }
}

function ofPieOf(g: XEl, ctx: ColorCtx, textColor: string): OfPie {
  const split = val(kid(g, 'splitType'), 'auto')
  const at = num(val(kid(g, 'splitPos')))
  const sl = kid(g, 'serLines')
  const line = sl ? ownLine(kid(sl, 'spPr'), ctx, 0.75) : null
  return {
    bar: val(kid(g, 'ofPieType')) === 'bar',
    split: split === 'pos' || split === 'val' || split === 'percent' || split === 'cust' ? split : 'auto',
    ...(at !== undefined && Number.isFinite(at) ? { at } : {}),
    size: within(num(val(kid(g, 'secondPieSize')), 75)!, 5, 200, 75),
    // (lines the file says nothing about are in the text color; `a:noFill` takes them away)
    lines: !sl || line === null ? null : (line ?? { color: textColor, width: 0.75 }),
  }
}

/** a surface group's wireframe flag and its bands' own fills (`c:bandFmts`) */
function surfaceParts(g: XEl, ctx: ColorCtx, style: ChartStyle): Pick<ChartGroup, 'wireframe' | 'bands' | 'bandColors'> {
  const bands: Record<number, Fill> = {}
  for (const b of kids(kid(g, 'bandFmts'), 'bandFmt')) {
    const k = num(val(kid(b, 'idx')), -1)!
    const f = fillOf(kid(b, 'spPr'), ctx)
    if (k >= 0 && f !== undefined) bands[k] = fullFill(kid(b, 'spPr'), ctx, null)
  }
  // how many bands there are depends on the axis drawn, so the style's colors are given for as many as can be
  return { wireframe: on(kid(g, 'wireframe')), bands, bandColors: Array.from({ length: SURFACE_BANDS }, (_, k) => style.color(k, SURFACE_BANDS)) }
}

/** the most value bands a surface chart is drawn with */
export const SURFACE_BANDS = 12
