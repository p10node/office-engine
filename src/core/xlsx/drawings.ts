/**
 * The pictures, charts and shapes on a sheet, read from its drawing part (`xl/drawings/drawingN.xml`, linked from the sheet's
 * rels), each with the place it is anchored to: two cell corners (`twoCellAnchor`), one corner and a size
 * (`oneCellAnchor`), or a position on the sheet and a size (`absoluteAnchor`). A picture carries its media part, which
 * the view shows where the browser can draw it (not EMF / WMF); a chart carries its model with the values read from the
 * cells (chart.ts), or, of a kind not drawn, its kind and title for a placeholder the size of the chart. A shape, a text
 * box, a connector or a group is read by the slides' own reader (pptx/parser.ts `sheetElements`) into the elements a
 * slide has; the anchor says where it is and how large (its own `a:off` and `a:ext` repeat that, as Excel writes them).
 */
import { linkedFrame } from '../pptx/linked'
import { lookOf } from '../pptx/look'
import { sheetElements } from '../pptx/parser'
import type { PicLook } from '../docx/types'
import type { SlideEl } from '../pptx/types'
import { unturned } from './drawing-el'
import { dict } from '../dict'
import { isWebImage, type Rels } from '../opc'
import { desc, descAll, kid, textOf, type XEl, SHEET_UNDERSTOOD } from '../xml'
import { MAX_COL, MAX_ROWS, MAX_SHEET_WIDTH_PX, MAX_SHEET_HEIGHT_PX, ooxmlInt } from './limits'
import { namesIn, parseFormula, references, type Ast, type PivotInfo } from './formula'
import type { ShownSigns } from './numfmt'
import { isoToSerial } from './formula/dates'
import { quoteSheet } from './formula/refs'
import { cellText, MAX_LEVELS, pointBudget, readChart, type ChartModel, type PivotReader, type PointBudget, type RangeReader, type RangeValues } from './chart'
import { measureOf, type Measure } from './anchors'
import { colName, T_BOOL, T_DATE, T_EMPTY, T_ERR, T_NUM, T_SST, type SheetData, type XlsxWorkbook } from './workbook'
import { chartTheme } from './chart-theme'
import { pivotLines } from './pivot'

/** A cell corner: 0-based column and row, and the offset into that cell in CSS pixels */
export interface DrawingCorner {
  c: number
  r: number
  dx: number
  dy: number
}

export interface SheetDrawing {
  kind: 'picture' | 'chart' | 'shapes'
  from?: DrawingCorner
  to?: DrawingCorner
  /** position from the sheet's top left, px (absoluteAnchor) */
  at?: { x: number; y: number }
  /** px (oneCellAnchor, absoluteAnchor) */
  size?: { w: number; h: number }
  /** a picture's media part, where the browser can draw it */
  target?: string
  /** a chart's title, or a picture's description */
  title: string
  /** a chart's alternative text */
  alt?: string
  /** a chart's kind: 'column', 'bar', 'line', 'pie', … ('' where it is none the reader knows) */
  chart?: string
  /** a chart's model with its values, for drawing it (chart-svg.ts); absent where it is a kind not drawn (a placeholder) */
  model?: ChartModel
  /** what of a picture is more than its bitmap over its anchor: its turn, mirroring, crop, outline, shape and effects */
  look?: PictureLook
  /** shapes: the elements, in a space of `w` × `h` px (see `sheetShapes`) */
  els?: SlideEl[]
  w?: number
  h?: number
  /** its anchor has no height, or no width: a line along a row or a column */
  flat?: true
  /** the file says it is not printed (`fPrintsWithSheet`) */
  noPrint?: true
}

export type PictureLook = PicLook & { crop?: [number, number, number, number] }

type Shapes = ReturnType<typeof sheetElements>

/**
 * What a picture (`xdr:pic`) has more than its bitmap: as the slides' reader takes it, in a box of its own size (the sheet
 * gives the box it is drawn in)
 */
function pictureLook(pic: XEl, shapes: Shapes): PictureLook | undefined {
  const had = kid(kid(pic, 'spPr'), 'xfrm')
  const ext = kid(had, 'ext')
  const [w, h] = [ooxmlInt(ext?.a.cx, 1, 2147483647), ooxmlInt(ext?.a.cy, 1, 2147483647)]
  // (a picture without a size of its own, as some writers leave it, is read at any: only a custom outline depends on it)
  const [el] = shapes.read(placedIn(pic, { x: 0, y: 0, w: w ? w / EMU_PER_PX : 100, h: h ? h / EMU_PER_PX : 100 }))
  if (el?.t !== 'pic') return undefined
  const look: PictureLook = { ...lookOf(el), ...(el.crop ? { crop: el.crop } : {}) }
  return Object.keys(look).length ? look : undefined
}

/** DrawingML measures in EMU: 914400 to the inch, 96 CSS pixels to the inch */
const EMU_PER_PX = 9525

const CHART_KINDS: Record<string, string> = dict({
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie',
  doughnutChart: 'doughnut', areaChart: 'area', area3DChart: 'area', scatterChart: 'scatter', bubbleChart: 'bubble', radarChart: 'radar',
  stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface',
})

/** an attribute whatever its namespace prefix: `r:id` is the usual, not the only one */
const attr = (el: XEl | undefined, local: string) => {
  if (!el) return undefined
  for (const [k, v] of Object.entries(el.a)) if (k === local || k.endsWith(':' + local)) return v
  return undefined
}

function emu(value: string | undefined, maxPx: number, signed = false): number | undefined {
  const n = ooxmlInt(value, signed ? -maxPx * EMU_PER_PX : 0, maxPx * EMU_PER_PX)
  return n === undefined ? undefined : n / EMU_PER_PX
}

function corner(el: XEl | undefined): DrawingCorner | undefined {
  if (!el) return undefined
  const c = ooxmlInt(textOf(kid(el, 'col')), 0, MAX_COL - 1)
  const r = ooxmlInt(textOf(kid(el, 'row')), 0, MAX_ROWS - 1)
  // an offset left out is none: the corner is at the cell's own (a wrong one still discards the anchor)
  const off = (name: string, max: number) => (kid(el, name) ? emu(textOf(kid(el, name)), max, true) : 0)
  const dx = off('colOff', MAX_SHEET_WIDTH_PX)
  const dy = off('rowOff', MAX_SHEET_HEIGHT_PX)
  if (c === undefined || r === undefined || dx === undefined || dy === undefined) return undefined
  return { c, r, dx, dy }
}

/** the anchored object with its frame at `box` (px): where the anchor has it, whatever its own `a:off` and `a:ext` say */
function placedIn(node: XEl, box: { x: number; y: number; w: number; h: number }): XEl {
  const props = node.n === 'grpSp' ? 'grpSpPr' : 'spPr'
  const at = (n: string, a: Record<string, string>): XEl => ({ n, a, c: [], t: '' })
  const px = (v: number) => String(Math.round(v * EMU_PER_PX))
  const had = kid(kid(node, props), 'xfrm')
  const [off, ext] = [kid(had, 'off'), kid(had, 'ext')]
  // (a group that does not say the space its members are in: it is its own frame's)
  const inner = node.n === 'grpSp' ? [kid(had, 'chOff') ?? at('chOff', off?.a ?? {}), kid(had, 'chExt') ?? at('chExt', ext?.a ?? {})] : []
  const xfrm: XEl = { n: 'xfrm', a: had?.a ?? {}, t: '', c: [at('off', { x: px(box.x), y: px(box.y) }), at('ext', { cx: px(box.w), cy: px(box.h) }), ...inner] }
  const spPr = kid(node, props) ?? at(props, {})
  const next: XEl = { ...spPr, c: [xfrm, ...spPr.c.filter((c) => c.n !== 'xfrm')] }
  return { ...node, c: kid(node, props) ? node.c.map((c) => (c === spPr ? next : c)) : [...node.c, next] }
}

/** the turn an object's own frame says, in degrees */
const turnOf = (node: XEl) => (ooxmlInt(kid(kid(node, node.n === 'grpSp' ? 'grpSpPr' : 'spPr'), 'xfrm')?.a.rot, -2147483648, 2147483647) ?? 0) / 60000

/** Reject an invalid anchor as a whole; do not move corrupt drawings to the sheet's last cell. */
function placement(anchor: XEl): Pick<SheetDrawing, 'from' | 'to' | 'at' | 'size'> | undefined {
  const from = corner(kid(anchor, 'from'))
  if (anchor.n === 'twoCellAnchor') {
    const to = corner(kid(anchor, 'to'))
    return from && to ? { from, to } : undefined
  }
  const ext = kid(anchor, 'ext')
  const w = emu(ext?.a.cx, MAX_SHEET_WIDTH_PX)
  const h = emu(ext?.a.cy, MAX_SHEET_HEIGHT_PX)
  if (w === undefined || h === undefined) return undefined
  const size = { w, h }
  if (anchor.n === 'oneCellAnchor') return from ? { from, size } : undefined
  const pos = kid(anchor, 'pos')
  const x = emu(pos?.a.x, MAX_SHEET_WIDTH_PX, true)
  const y = emu(pos?.a.y, MAX_SHEET_HEIGHT_PX, true)
  return x !== undefined && y !== undefined ? { at: { x, y }, size } : undefined
}

/**
 * Where an anchor that keeps its size or place is, when the rows and columns under it have other sizes than it was
 * written for (see `anchors.ts`): by that size from its first cell, or at that place from the start of the sheet.
 */
function kept(anchor: XEl, place: NonNullable<ReturnType<typeof placement>>, d: SheetData | undefined, current: () => Measure): NonNullable<ReturnType<typeof placement>> {
  const as = anchor.a.editAs
  const { from, to } = place
  if (!d?.measure || !from || !to || (as !== 'oneCell' && as !== 'absolute')) return place
  const was = d.measure
  const now = current()
  const at = (m: Measure, c: DrawingCorner, axis: 'row' | 'col') => m[axis].pos(axis === 'row' ? c.r : c.c, Math.round((axis === 'row' ? c.dy : c.dx) * EMU_PER_PX))
  const same = (['row', 'col'] as const).every((axis) =>
    as === 'oneCell' ? at(now, to, axis) - at(now, from, axis) === at(was, to, axis) - at(was, from, axis) : at(now, from, axis) === at(was, from, axis) && at(now, to, axis) === at(was, to, axis),
  )
  if (same) return place
  const size = { w: (at(was, to, 'col') - at(was, from, 'col')) / EMU_PER_PX, h: (at(was, to, 'row') - at(was, from, 'row')) / EMU_PER_PX }
  return as === 'oneCell' ? { from, size } : { at: { x: at(was, from, 'col') / EMU_PER_PX, y: at(was, from, 'row') / EMU_PER_PX }, size }
}

/** the size an anchor gives, px: between its two cells as the rows and columns are now, or the one it says */
function anchored(place: Pick<SheetDrawing, 'from' | 'to' | 'size'>, current: () => Measure): { w: number; h: number; flat?: true } {
  const { from, to, size } = place
  if (!from || !to) return { w: size?.w ?? 0, h: size?.h ?? 0, ...(size && (!size.w || !size.h) ? { flat: true } : {}) }
  const m = current()
  const w = (m.col.pos(to.c, Math.round(to.dx * EMU_PER_PX)) - m.col.pos(from.c, Math.round(from.dx * EMU_PER_PX))) / EMU_PER_PX
  const h = (m.row.pos(to.r, Math.round(to.dy * EMU_PER_PX)) - m.row.pos(from.r, Math.round(from.dy * EMU_PER_PX))) / EMU_PER_PX
  const flat = (from.r === to.r && from.dy === to.dy) || (from.c === to.c && from.dx === to.dx)
  return { w: Math.max(0, w), h: Math.max(0, h), ...(flat ? { flat: true } : {}) }
}

/** a chart's kind, title and model (null where it is a kind chart.ts does not draw), from its chart part */
async function chartOf(wb: XlsxWorkbook, sheet: number, part: string, budget: PointBudget): Promise<{ chart: string; title: string; model: ChartModel | null }> {
  let root: XEl | undefined
  try {
    root = await wb.pkg.chartXml(part)
  } catch (e) {
    // (a broken chart part costs the sheet that chart, not its pictures and other charts)
    console.warn('[office-engine] chart not read:', (e as Error).message)
    return { chart: '', title: '', model: null }
  }
  const plot = desc(root, 'plotArea')
  const type = plot?.c.find((e) => e.n.endsWith('Chart'))
  let chart = type ? (CHART_KINDS[type.n] ?? '') : ''
  // a bar chart is drawn with upright columns unless its direction says bars
  if (type?.n.startsWith('bar') && attr(kid(type, 'barDir'), 'val') !== 'bar') chart = 'column'
  const title = desc(kid(root, 'chart'), 'title')
  const model = await readChart(root, { theme: await chartTheme(wb.pkg, part, wb.theme), date1904: wb.date1904, left: !(await wb.pkg.ofOffice2007()), read: workbookReader(wb, sheet), pivot: pivotReader(wb, sheet), budget }).catch((e: Error) => {
    console.warn('[office-engine] chart not read:', e.message)
    return null
  })
  return { chart, title: model?.title?.text ?? (title ? descAll(title, 't').map((t) => t.t).join('').trim() : ''), model }
}

/**
 * Reads a chart's series references from the workbook's cells: `'Sheet 1'!$B$2:$B$9`, several areas, a sheet not shown
 * yet (loaded for it), and a defined name or a table: the cells it stands for now (not with `names` false). Null for another
 * workbook, an unknown sheet or name: the chart's saved values stand in.
 */
export function workbookReader(wb: XlsxWorkbook, self: number, names = true): RangeReader {
  return async (ref) => {
    // (`[0]!Name` is a name of this workbook)
    const text = ref.replace(/^\[0\]!/, '')
    let refs
    try {
      const ast = parseFormula(text)
      refs = references(ast)
      if (!refs.length) {
        // (a name of another workbook may be one of this one too)
        if (!names || namesIn(ast).some((n) => n.sheet !== undefined && !wb.sheets.some((x) => x.name.toLowerCase() === n.sheet!.toLowerCase()))) return null
        await loadFor(wb, ast)
      }
    } catch {
      return null
    }
    if (!refs.length) {
      await wb.settled()
      const at = wb.calc.cellsOf(self, text, 0, 0)
      if (!at) return null
      refs = [{ sheet: wb.sheets[at.sheet].name, r0: at.r0, c0: at.c0, r1: at.r1, c1: at.c1 }]
    }
    const out: RangeValues = { values: [], formats: [], hidden: [] }
    // the cells of all the reference's areas together, so a reference of many areas is no larger than one
    let cells = 0
    for (const r of refs) {
      if (r.sheet?.startsWith('[')) return null
      const s = r.sheet === undefined ? self : wb.sheets.findIndex((x) => x.name.toLowerCase() === r.sheet!.toLowerCase())
      if (s < 0) return null
      if (!wb.sheetsData.get(s)?.done) await wb.loadSheet(s, () => {})
      // formulas still being computed after the sheet was read (no cached value, a full calculation on load)
      await wb.settled()
      const d = wb.sheetsData.get(s)
      if (!d || d.error) return null
      // a whole column or row (A:A, 2:2) is read as far as the sheet is filled; a range given in full keeps its size, so its
      // empty cells at the end stay points and line up with categories read from elsewhere
      const [r0, c0, r1, c1] =
        'r' in r
          ? [r.r, r.c, r.r, r.c]
          : [r.r0, r.c0, r.r1 >= MAX_ROWS - 1 ? Math.min(r.r1, Math.max(r.r0, d.maxRow)) : r.r1, r.c1 >= MAX_COL - 1 ? Math.min(r.c1, Math.max(r.c0, d.maxCol)) : r.c1]
      cells += (r1 - r0 + 1) * (c1 - c0 + 1)
      if (cells > MAX_POINTS) return null
      await wb.ensure(d, r0, r1)
      const hiddenCols = new Set<number>()
      for (const ci of d.colInfo) if (ci.w === 0) for (let c = Math.max(ci.min, c0); c <= Math.min(ci.max, c1); c++) hiddenCols.add(c)
      for (let rr = r0; rr <= r1; rr++) {
        const row = d.rows[rr]
        // (a row is in column order: the first cell at or past `c0` is found by halving, so that a sparkline costs its
        // own cells and not those of its whole row)
        let k = 0
        for (let lo = 0, hi = row ? row.length / 4 : 0; lo < hi; ) {
          const mid = (lo + hi) >> 1
          if ((row![mid * 4] as number) < c0) k = (lo = mid + 1) * 4
          else hi = mid
        }
        const rowHidden = d.rowHidden(rr)
        for (let c = c0; c <= c1; c++) {
          while (row && k < row.length && (row[k] as number) < c) k += 4
          const there = !!row && row[k] === c
          out.values.push(there ? cellValue(wb, row![k + 1] as number, row![k + 2]) : null)
          const type = there ? row![k + 1] : undefined
          if (type === T_BOOL) (out.words ??= {})[out.values.length - 1] = row![k + 2] ? 'TRUE' : 'FALSE'
          else if (type === T_ERR) (out.words ??= {})[out.values.length - 1] = String(row![k + 2])
          out.formats.push(there ? wb.styles.xfs[row![k + 3] as number]?.numFmt : undefined)
          out.hidden.push(rowHidden || hiddenCols.has(c))
        }
      }
      if (refs.length === 1) out.cols = c1 - c0 + 1
      else (out.areas ??= []).push([c1 - c0 + 1, (r1 - r0 + 1) * (c1 - c0 + 1)])
    }
    return out
  }
}

/** Loads the sheets the names of a formula compute their cells from: `OFFSET` with `COUNTA`, over names of their own. */
async function loadFor(wb: XlsxWorkbook, ast: Ast, seen = new Set<string>()): Promise<void> {
  for (const { sheet } of references(ast)) {
    const s = wb.sheets.findIndex((x) => x.name.toLowerCase() === sheet?.toLowerCase())
    if (s >= 0 && !wb.sheetsData.get(s)?.done) await wb.loadSheet(s, () => {})
  }
  for (const { name, call } of namesIn(ast)) {
    const key = name.toLowerCase()
    if (call || seen.has(key)) continue
    seen.add(key)
    for (const def of wb.names.get(key) ?? []) {
      let of
      try {
        of = parseFormula(def.text)
      } catch {
        continue
      }
      await loadFor(wb, of, seen)
    }
  }
}

/**
 * Reads the series of PivotCharts. Excel draws one from its PivotTable, whatever the ranges in the file cover and its
 * saved values say: a point for each row that stands for a member of the innermost field (or for one folded up), named
 * by the members it is of; not for a subtotal, a grand total or the heading of a group. Hidden cells count.
 */
export function pivotReader(wb: XlsxWorkbook, self: number): PivotReader {
  const read = workbookReader(wb, self)
  // (every series of a chart reads the same table)
  const tables = new Map<PivotInfo, Promise<RangeValues | null>>()
  return async (ref) => {
    let at
    try {
      const refs = references(parseFormula(ref))
      if (refs.length !== 1) return undefined
      at = refs[0]
    } catch {
      return undefined
    }
    const sheet = (at.sheet ?? wb.sheets[self]?.name ?? '').toLowerCase()
    const [r, c] = 'r' in at ? [at.r, at.c] : [at.r0, at.c0]
    const p = wb.pivots.find((x) => x.sheet.toLowerCase() === sheet && r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1)
    if (!p) return undefined
    const [top, left] = [p.r0 + p.firstDataRow, p.c0 + p.firstDataCol]
    // (a table that its program left to Excel to fill does not say what its rows are)
    if (c < left || p.rows.length !== p.r1 - top + 1 || p.cols.length !== p.c1 - left + 1) return undefined
    const column = pivotLines(p.cols).find((x) => x.at === c - left)
    if (!column) return 'total'
    let cells = tables.get(p)
    if (!cells) tables.set(p, (cells = read(`${quoteSheet(p.sheet)}!${colName(p.c0)}${p.r0 + 1}:${colName(p.c1)}${p.r1 + 1}`)))
    const got = await cells
    if (!got) return undefined
    const index = (row: number, col: number) => (row - p.r0) * (p.c1 - p.c0 + 1) + (col - p.c0)
    const pick = (at: (number | null)[]) => ({ values: at.map((k) => (k === null ? null : got.values[k])), formats: at.map((k) => (k === null ? undefined : got.formats[k])) })
    const lines = pivotLines(p.rows)
    const depth = lines.reduce((n, l) => Math.max(n, l.from.length), 0)
    const head = top - p.colFields.length
    return {
      // (without a field on its columns Excel calls the series "Total", in its own language: the chart's saved name)
      ...(column.from.length ? { name: column.from.map((from, d) => cellText(got, index(head + d, left + from), wb.date1904)).join(' - ') } : { field: cellText(got, index(top - 1, c), wb.date1904) }),
      values: pick(lines.map((l) => index(top + l.at, c))),
      // the innermost first, a member of an outer field at the first point it has
      levels: !p.rowFields.length ? [] : Array.from({ length: Math.min(depth, MAX_LEVELS) }, (_, i) => depth - 1 - i).map((d) =>
        pick(
          lines.map(({ from }, k) => {
            const row = from[d]
            return row === undefined || (d < depth - 1 && row === lines[k - 1]?.from[d]) ? null : index(top + row, p.c0 + Math.min(p.rowCols[d], p.firstDataCol - 1))
          }),
        ),
      ),
    }
  }
}

/** more cells than a chart reads from one reference, all its areas together (a whole column): its saved values are used instead */
const MAX_POINTS = 50_000

function cellValue(wb: XlsxWorkbook, t: number, v: unknown): number | string | null {
  switch (t) {
    case T_NUM:
      return typeof v === 'number' ? v : Number(v)
    // a date cell holds its date as ISO text; a chart plots its serial, and shows it in the cell's date format
    case T_DATE:
      return typeof v === 'number' ? v : isoToSerial(String(v), wb.date1904)
    case T_SST:
      return wb.sst[v as number] ?? ''
    case T_BOOL:
      return v ? 1 : 0
    case T_EMPTY:
    case T_ERR:
      return null
    default:
      return String(v)
  }
}

/** The chart of the chart sheet whose part is `path` (null: no chart sheet of the workbook, or none holding a chart) */
export async function readChartSheet(wb: XlsxWorkbook, path: string): Promise<SheetDrawing | null> {
  const pkg = wb.pkg
  if (!wb.chartSheets.some((c) => c.path === path)) return null
  for (const rel of (await pkg.rels(path)).values()) {
    if (rel.external || !rel.type.endsWith('/drawing') || !pkg.has(rel.target)) continue
    for (const to of (await pkg.rels(rel.target)).values()) {
      if (to.external || !to.type.endsWith('/chart') || !pkg.has(to.target)) continue
      // (its series name the sheets they read: the first one only stands for a name that does not)
      const chart = await chartOf(wb, 0, to.target, pointBudget())
      return { kind: 'chart', chart: chart.chart, title: chart.title, ...(chart.model ? { model: chart.model } : {}) }
    }
  }
  return null
}

/** a frame that holds no chart (a slicer's, a diagram's): the file's Fallback says what stands there */
const frameUndrawn = (held: XEl[]) => held.some((e) => e.n === 'graphicFrame' && !desc(e, 'chart'))

/**
 * What the cell a link of a shape names (`textlink="$A$1"`, `Data!$B$2`) shows; undefined where the link names no cell
 * of the workbook (a defined name, `#REF!`, another workbook), so that the shape keeps the text the file gives it.
 */
async function linkedText(wb: XlsxWorkbook, self: number, link: string, signs?: ShownSigns): Promise<string | undefined> {
  let ref
  try {
    ;[ref] = references(parseFormula(link.replace(/^=/, '')))
  } catch {
    return undefined
  }
  if (!ref || ref.sheet?.startsWith('[')) return undefined
  const s = ref.sheet === undefined ? self : wb.sheets.findIndex((x) => x.name.toLowerCase() === ref.sheet!.toLowerCase())
  if (s < 0) return undefined
  const [r, c] = 'r' in ref ? [ref.r, ref.c] : [ref.r0, ref.c0]
  if (!wb.sheetsData.get(s)?.done) await wb.loadSheet(s, () => {})
  await wb.settled()
  const d = wb.sheetsData.get(s)
  if (!d || d.error) return undefined
  const { rows } = await wb.block(s, r, r + 1, false, signs)
  return rows.find((x) => x.r === r)?.cells.find((x) => x[0] === c)?.[1] ?? ''
}

/** `body` (a shape's `txBody`) holding `text`, a paragraph a line, as its first paragraph and run have theirs */
function retext(body: XEl | undefined, text: string): XEl {
  const el = (n: string, c: XEl[] = [], t = ''): XEl => ({ n, a: {}, c, t })
  const paras = body?.c.filter((x) => x.n === 'p') ?? []
  const run = paras.flatMap((p) => p.c).find((x) => x.n === 'r' || x.n === 'fld')
  const end = kid(paras[0], 'endParaRPr')
  const rPr = kid(run, 'rPr') ?? (end && { ...end, n: 'rPr' })
  const pPr = kid(paras[0], 'pPr')
  const next = text.split('\n').map((line) => el('p', [...(pPr ? [pPr] : []), el('r', [...(rPr ? [rPr] : []), el('t', [], line)])]))
  return { ...(body ?? el('txBody', [el('bodyPr')])), c: [...(body?.c.filter((x) => x.n !== 'p') ?? [el('bodyPr')]), ...next] }
}

/** `node` (a shape or a group) with the text of every shape linked to a cell taken from the cell */
async function withLinkedText(wb: XlsxWorkbook, sheet: number, node: XEl, signs?: ShownSigns): Promise<XEl> {
  if (node.n === 'grpSp') return { ...node, c: await Promise.all(node.c.map((x) => (x.n === 'sp' || x.n === 'grpSp' ? withLinkedText(wb, sheet, x, signs) : x))) }
  const link = node.n === 'sp' ? node.a.textlink : undefined
  const text = link ? await linkedText(wb, sheet, link, signs) : undefined
  if (text === undefined) return node
  const body = kid(node, 'txBody')
  const next = retext(body, text)
  return { ...node, c: body ? node.c.map((x) => (x === body ? next : x)) : [...node.c, next] }
}

/** The pictures, charts and shapes on the workbook's sheet `sheet`, in the order they are drawn; `signs`: those of who reads the cells */
export async function readSheetDrawings(wb: XlsxWorkbook, sheet: number, signs?: ShownSigns): Promise<SheetDrawing[]> {
  const pkg = wb.pkg
  const sheetPath = wb.sheets[sheet]?.path
  if (!sheetPath) return []
  const sheetRels = await pkg.rels(sheetPath)
  const out: SheetDrawing[] = []
  // a chart part is read once, however many anchors show it; the sheet's charts share a budget of points
  const charts = new Map<string, ReturnType<typeof chartOf>>()
  const budget = pointBudget()
  // the sizes the sheet has now: every row and column that has one of its own, gathered once, and only when an anchor asks
  let measure: Measure | undefined
  const current = () => (measure ??= measureOf(wb.sheetsData.get(sheet)!))
  const chartFor = (part: string) => {
    let c = charts.get(part)
    if (!c) charts.set(part, (c = chartOf(wb, sheet, part, budget)))
    return c
  }
  /** the chart or picture `node` holds (an anchor; a member of a group would be read the same), without its place */
  const objectIn = async (node: XEl, rels: Rels, shapes: Shapes): Promise<Omit<SheetDrawing, 'from' | 'to' | 'at' | 'size'> | undefined> => {
    const chartRef = desc(node, 'chart')
    const blip = desc(node, 'blip')
    if (chartRef) {
      const target = rels.get(attr(chartRef, 'id') ?? '')
      const chart = target && !target.external && pkg.has(target.target) ? await chartFor(target.target) : { chart: '', title: '', model: null }
      const alt = desc(node, 'cNvPr')?.a.descr
      return { kind: 'chart', chart: chart.chart, title: chart.title, ...(alt ? { alt } : {}), ...(chart.model ? { model: { ...chart.model } } : {}) }
    }
    if (!blip) return undefined
    const target = rels.get(attr(blip, 'embed') ?? '')
    // a linked picture: its box says where it is, and nothing is fetched
    const link = !target ? rels.get(attr(blip, 'link') ?? '') : undefined
    const pr = desc(node, 'cNvPr')
    const pic = desc(node, 'pic')
    const look = pic && pictureLook(pic, shapes)
    return {
      kind: 'picture',
      target: target && !target.external && isWebImage(target.target) ? target.target : undefined,
      title: link?.external ? linkedFrame({ x: 0, y: 0, w: 0, h: 0 }, link.target, pr?.a.descr || pr?.a.title).alt! : pr?.a.descr || pr?.a.title || '',
      ...(look ? { look } : {}),
    }
  }
  /** the shapes of a group, a shape or a connector at the anchor's size; undefined where nothing of them is drawn */
  const shapesIn = async (node: XEl, shapes: Shapes, place: Parameters<typeof anchored>[0]): Promise<Omit<SheetDrawing, 'from' | 'to' | 'at' | 'size'> | undefined> => {
    // (the anchor's cells have sizes once the sheet is read; a view that shows it has asked for that already)
    if (!wb.sheetsData.get(sheet)) await wb.loadSheet(sheet, () => {})
    const { w, h, flat } = anchored(place, current)
    const met = shapes.charts.length
    const els = shapes.read(placedIn(node, unturned(turnOf(node), w, h)))
    for (const { el, target } of shapes.charts.slice(met)) {
      const chart = pkg.has(target) ? await chartFor(target) : undefined
      const at = els.indexOf(el)
      if (chart?.model && at >= 0) els[at] = { t: 'chart', box: el.box, model: { ...chart.model }, alt: el.alt || chart.title || undefined, ...(el.grpFx ? { grpFx: el.grpFx } : {}) }
    }
    if (!els.length) return undefined
    return { kind: 'shapes', title: desc(node, 'cNvPr')?.a.descr ?? '', els, w, h, ...(flat ? { flat } : {}) }
  }
  for (const rel of sheetRels.values()) {
    if (rel.external || !rel.type.endsWith('/drawing') || !pkg.has(rel.target)) continue
    const root = await pkg.xmlFor(rel.target, SHEET_UNDERSTOOD, frameUndrawn)
    const rels = await pkg.rels(rel.target)
    const shapes = sheetElements(rels, wb.theme)
    for (const anchor of root?.c ?? []) {
      if (anchor.n !== 'twoCellAnchor' && anchor.n !== 'oneCellAnchor' && anchor.n !== 'absoluteAnchor') continue
      const read = placement(anchor)
      if (!read) continue
      const place = kept(anchor, read, wb.sheetsData.get(sheet), current)
      // (what is hidden is not shown)
      const hidden = desc(anchor, 'cNvPr')?.a.hidden
      if (hidden === '1' || hidden === 'true') continue
      const shape = anchor.c.find((c) => c.n === 'sp' || c.n === 'cxnSp' || c.n === 'grpSp')
      const object = shape ? await shapesIn(await withLinkedText(wb, sheet, shape, signs), shapes, place) : await objectIn(anchor, rels, shapes)
      // (a button or a form's box says it is not printed with the sheet)
      const noPrint = shape && ['0', 'false'].includes(kid(anchor, 'clientData')?.a.fPrintsWithSheet ?? '')
      if (object) out.push({ ...object, ...place, ...(noPrint ? { noPrint: true } : {}) })
    }
  }
  return out
}
