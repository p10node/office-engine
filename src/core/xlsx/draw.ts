/**
 * Sheets as pages of drawing commands (#47): the cells a sheet prints (its print areas, else the cells it uses), split
 * into pages as its page setup says (paper, margins, scale or fit to pages, repeated rows and columns, manual breaks,
 * page order), each page drawn as the grid shows its cells (`XlsxView`): formatted values, fills, borders, merged cells,
 * alignment, wrapped and shrunk text, text running over empty neighbours, rotated text; then gridlines and headings when
 * the sheet asks for them, the header and footer, pictures and charts. A PDF or SVG backend paints the pages.
 */
import type { FontBook } from '../font/book'
import { cssFont } from '../fonts'
import { imageLoader } from '../draw/image'
import { multiply, parseColor, rectPath, scale as scaleM, translate } from '../draw/path'
import { svgItems } from '../draw/svg-in'
import { checkTimeZone } from '../draw/zone'
import { layoutParagraphs, textLine, type ParaSpec, type RunStyle } from '../draw/text'
import type { DrawItem, Matrix, Page, Paint, Rgba, Seg, StrokeStyle } from '../draw/types'
import { safeHref } from '../url'
import { gradient } from '../pptx/draw'
import { renderChart } from './chart-svg'
import type { ShownSigns } from './numfmt'
import { condItems, ICON as ICON_DRAWN } from './cond-draw'
import { EMPTY_COLS } from './condfmt'
import { readSheetDrawings, type SheetDrawing } from './drawings'
import { collapsed, sheetPicture, sheetShapes } from './drawing-el'
import { readSparklines } from './sparkline-read'
import { sparklineShapes, type SheetSparklines, type Sparkline } from './sparkline'
import { elementItems } from '../pptx/draw'
import type { SlideEl } from '../pptx/types'
import { MAX_COL, MAX_ROWS } from './limits'
import { fileLinks, linksAt } from './links'
import { fitNumber, indentOf, isGeneral, NUMBER_PAD, numberRoom, tiltsOut, type Fitted, widenedColumn } from './fit'
import { hfFor, limitHeaderFooter, pageSetup, pageSize, parseHeaderFooter, printNames, type HfParts, type HfRun, type PageSetup } from './pagesetup'
import { cellAsks, cellFit, fittedHeight, fontRowHeight, oneLine, rotatedRowHeight, rowKeepsHeight, shownText } from './rowfit'
import { formulaAt } from './structure'
import { edgeBorder, facingBorder, givenBorder, lineOf, sharedBorder, type BorderLine, type Side } from './borders'
import { leanBy, leanOf, leanText, tiltOf } from './slant'
import { mayHaveRules } from './condfmt'
import { acrossEnd, cellAlign, centersAcross, crossedColumns, fills as isFill, fillTimes, mayRunOver, mergedSpans, occupied, readsRtl, shrinkBy, spreadPitch, stopsOf, textPlace, textRoom, textStart, type Span, boxState } from './textrun'
import { MergeIndex } from './merge-index'
import { parseFormula, type Ast } from './formula'
import { stripFunctionPrefixes } from './formula/transform'
import type { CellCss, CellLink, CellOut, CondLook, Merge, RowOut, TextRun } from './types'
import { colName, type SheetData, type XlsxWorkbook } from './workbook'

export interface SheetDrawOptions {
  /** the host's font files */
  fonts: FontBook
  /** a part's bytes (pictures), by its name in the package */
  part: (name: string) => Promise<Uint8Array | null>
  onWarning?: (text: string) => void
  /** every sheet with its formulas in place of their values, or none (default: as each sheet's view says) */
  showFormulas?: boolean
  /** the file's name, for `&F` of a header or footer */
  file?: string
  /** the moment the pages are printed, for `&D` and `&T` (default now) */
  date?: Date
  /** the BCP 47 tag `&D` and `&T` are written in (default en-US) */
  locale?: string
  /** the signs cells are written with, as `XlsxWorkbook.block` takes them */
  signs?: ShownSigns
  /** the IANA time zone `&D` and `&T` are written in (default the process's own); `checkTimeZone` has passed it */
  timeZone?: string
  /** the drawing items the pages written may hold together (default `MAX_ITEMS`) */
  maxItems?: number
  /** the drawing items one page's cells may hold (default `MAX_PAGE_ITEMS`) */
  maxPageItems?: number
  /** waited for before each page is drawn: what else the thread has to do is done there, and a throw gives up */
  between?: () => Promise<void>
}

/** pages a workbook is printed on, at most: a sheet of a million rows would make tens of thousands */
export const MAX_PAGES = 10_000

/**
 * Drawing items the pages written hold together, at most (a group counts as one and the items in it; a text one more
 * for each 12 glyphs). The page cap does not bound memory: a page holds from some hundred items to some hundred
 * thousand. Live heap measured after a GC (Bun 1.4.4, 11 pt cells, 100 pages of 45 rows of 5 cells): 678 items and
 * 280 KB a page, 413 B an item (396 B with gridlines drawn, 730 items a page); gridlines as one piece a cell, before
 * they were drawn as runs: 1,178 items a page, 325 B an item, and 222 B an item on one page of 1 px cells (182,403
 * of them, 40 MB); long text 31 B a glyph (560,490 glyphs: 17 MB). So 3 million items hold up to 1.2 GB, and the page
 * that crosses the budget is kept whole (an ordinary one is 0.3 MB; some 300 MB at the extreme of a page of 1 px
 * cells all drawn on), about 1.5 GB at worst. An ordinary page weighs some 740: about 4,000 pages of them pass.
 */
export const MAX_ITEMS = 3_000_000

/**
 * Drawing items the cells of one page hold, at most (the budget above cannot cut inside a page: one page of 1 px
 * cells, each with a fill, a border and text, holds millions). A page that stays legible has some thousand cells: at
 * 6 pt text (8 px high) in cells 20 px wide, a sheet of paper holds about 3,600; a cell with a fill, four borders and
 * text is 12 items at most, so 250,000 items are some 20,000 such cells, five times what a legible page has (a table
 * of 100 × 150 cells fitted to one page is still whole), and 340 times an ordinary page (740): 100 MB of items at
 * most. Past it the cells left are not drawn, with a warning.
 */
export const MAX_PAGE_ITEMS = 250_000

/** the items of a page, as `MAX_ITEMS` counts them */
function weigh(items: DrawItem[]): number {
  let n = 0
  for (const it of items) {
    n++
    if (it.t === 'group') n += weigh(it.items)
    else if (it.t === 'text') n += Math.floor(it.glyphs.length / 12)
  }
  return n
}

/** text of one part (left, centre, right) of a header or footer, at most: Excel's own limit is 255 for all of it */
export const MAX_HF_CHARS = 2000

const BLACK: Rgba = { r: 0, g: 0, b: 0, a: 1 }
const GRID: Rgba = { r: 166, g: 166, b: 166, a: 1 }
/** the grid cell's padding (`.de-cell`: 0 3px 1px) and line height */
const PAD_X = 3
const PAD_B = 1
const LINE = 1.2
/** the row or column that stands beyond each edge of a block of cells on its page, where one does */
interface Near {
  above?: number
  below?: number
  left?: number
  right?: number
}

const FACING: Record<Side, Side> = { borderTop: 'borderBottom', borderBottom: 'borderTop', borderLeft: 'borderRight', borderRight: 'borderLeft' }

/** rows of a sheet kept read while its pages are drawn */
const MAX_CACHED_ROWS = 20_000
/** heights of wrapped texts kept while rows are fitted: a column often says the same thing many times */
const MAX_HEIGHTS = 10_000
/** columns looked at beside a page for text running over it from a cell off it */
const SPILL_COLS = 64
/** where a cell of the workbook is printed: a page (among all of them) and how far down it */
type PlaceOf = (to: NonNullable<CellLink['goto']>) => { page: number; y: number } | undefined

/** links to pages (planned: `page` counts all of them) made links to the pages written; those to a page not written dropped */
function relink(items: DrawItem[], written: Map<number, number>): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'group') out.push({ ...it, items: relink(it.items, written) })
    else if (it.t === 'link' && it.dest) {
      const page = written.get(it.dest.page)
      if (page !== undefined) out.push({ ...it, dest: { ...it.dest, page } })
    } else out.push(it)
  }
  return out
}

/** px of a CSS font size ('11pt', px number), `base` when unset */
const fontPx = (v: string | number | undefined, base: number) => (typeof v === 'string' && v.endsWith('pt') ? (parseFloat(v) * 4) / 3 : typeof v === 'string' && v.endsWith('px') ? parseFloat(v) : typeof v === 'number' ? v : base)

/** sizes along rows or columns: a default and sparse others, positions by a binary search over their sums */
class SizeAxis {
  private custom = new Map<number, number>()
  private keys: number[] = []
  private cum: number[] = []
  private dirty = false

  /** `rest`: the size of an index none was set for (0 where unlisted rows are hidden); `def`: that of one shown */
  constructor(
    readonly def: number,
    private rest = def,
  ) {}

  set(i: number, size: number) {
    if (size === this.rest) this.custom.delete(i)
    else this.custom.set(i, size)
    this.dirty = true
  }

  size(i: number): number {
    return this.custom.get(i) ?? this.rest
  }

  /** where index `i` starts */
  pos(i: number): number {
    if (this.dirty) {
      this.keys = [...this.custom.keys()].sort((a, b) => a - b)
      let acc = 0
      this.cum = this.keys.map((k) => (acc += this.custom.get(k)! - this.rest))
      this.dirty = false
    }
    let lo = 0
    let hi = this.keys.length - 1
    let k = -1
    while (lo <= hi) {
      const mid = (lo + hi) >> 1
      if (this.keys[mid] < i) {
        k = mid
        lo = mid + 1
      } else hi = mid - 1
    }
    return i * this.rest + (k >= 0 ? this.cum[k] : 0)
  }

  /** the indexes of [a, b] with a size, in order */
  *shown(a: number, b: number): Iterable<number> {
    for (let i = a; i <= b; i++) if (this.size(i) > 0) yield i
  }
}

export { MergeIndex }

/** the merged cell over a cell, asked for in rows going down: the merges are sorted once and those a row has are kept */
class MergeSweep {
  private next = 0
  private active: Merge[] = []

  /** `sorted`: the merges by their first row */
  constructor(private sorted: Merge[]) {}

  /** the merged cell over (r, c); r is not above the row of the last ask */
  at(r: number, c: number): Merge | undefined {
    while (this.next < this.sorted.length && this.sorted[this.next].r0 <= r) this.active.push(this.sorted[this.next++])
    let k = 0
    let found: Merge | undefined
    for (const m of this.active) {
      if (m.r1 < r) continue
      this.active[k++] = m
      if (!found && m.c0 <= c && m.c1 >= c) found = m
    }
    this.active.length = k
    return found
  }
}

interface Row {
  cells: Map<number, CellOut>
  /** the cells that stop text (`textrun.ts`: with a value or a formula), by column, in order */
  filled: number[]
  /** the places among `cells` that are none of the sheet's: a conditional format shows there */
  made?: Set<number>
  /** the row's own format (`RowOut.s`) */
  s?: number
}

/** the part of a sheet a page prints: rows [r0, r1] and columns [c0, c1] */
interface Band {
  r0: number
  r1: number
  c0: number
  c1: number
}

interface PagePlan {
  area: Merge
  body: Band
  /** the repeated rows / columns printed on this page (none where the page holds them itself) */
  titleRows?: [number, number]
  titleCols?: [number, number]
}

/** a sheet laid out as pages: what each prints, and how */
export interface SheetPlan {
  sheet: number
  name: string
  setup: PageSetup
  /** the scale the pages are drawn at, 0.1-4 */
  scale: number
  pages: PagePlan[]
  /** more pages than it was given room for: the first of them only */
  cut?: boolean
}

/** what the cells of a page may still hold, shared by the blocks of the page; `cut`: some were left out */
interface PageRoom {
  left: number
  cut: boolean
}

/** what a page's header or footer fills in: its number, the number of pages, the first page of its sheet or not */
interface PageNumbers {
  number: number
  total: number
  nth: number
}

/**
 * The pages of a workbook's sheets, in order, numbered through as Excel numbers a workbook printed whole (a sheet that
 * sets its first page's number starts again there). `only`: the pages drawn, by their place in all of them (counted
 * from 0); the numbers stay those of all.
 */
export async function workbookPages(wb: XlsxWorkbook, sheets: number[], opts: SheetDrawOptions, only?: (index: number, held: number) => boolean): Promise<{ pages: Page[]; count: number }> {
  // (a zone that is not one is the request's mistake, told before any page is drawn)
  // (the zone's name as the runtime writes it: `Intl` takes no name with spaces around it)
  if (opts.timeZone !== undefined) opts = { ...opts, timeZone: checkTimeZone(opts.timeZone) }
  const drawers: SheetDrawer[] = []
  const budget = Math.max(1, opts.maxItems ?? MAX_ITEMS)
  let count = 0
  for (const s of sheets) {
    const left = MAX_PAGES - count
    if (left <= 0) {
      opts.onWarning?.(`Only the first ${MAX_PAGES} pages are written`)
      break
    }
    await opts.between?.()
    // (laid out no further than the pages left: a small file cannot ask for millions)
    const d = await SheetDrawer.open(wb, s, opts, left)
    if (d.plan.cut) opts.onWarning?.(`Only the first ${MAX_PAGES} pages are written`)
    count += d.plan.pages.length
    drawers.push(d)
  }
  const pages: Page[] = []
  // (the drawer of each page: a cut tells the pages that count the pages how many there are)
  const owner: SheetDrawer[] = []
  // links between cells go to the page that holds the target, by its place among all the pages planned
  const first = new Map<number, { drawer: SheetDrawer; at: number }>()
  let planned = 0
  for (const d of drawers) {
    first.set(d.plan.sheet, { drawer: d, at: planned })
    planned += d.plan.pages.length
  }
  const placeOf: PlaceOf = (to) => {
    const sheet = first.get(to.sheet)
    const at = sheet?.drawer.locate(to.r, to.c)
    return at && { page: sheet!.at + at.i, y: at.y }
  }
  for (const d of drawers) d.placeOf = placeOf
  const written = new Map<number, number>()
  const linked = () => {
    if (drawers.some((d) => d.linksPages)) for (const p of pages) p.items = relink(p.items, written)
  }
  let index = 0
  let number = 1
  let held = 0
  for (const d of drawers) {
    if (d.plan.setup.firstPage !== undefined) number = d.plan.setup.firstPage
    for (let i = 0; i < d.plan.pages.length; i++, index++, number++) {
      if (only && !only(index, held)) continue
      await opts.between?.()
      // (the pages held are what takes the memory: a page not asked for is not drawn. The page that crosses the budget
      // is kept; the ones after it are not drawn, nor are the sheets after them, as at the page cap)
      if (held >= budget) {
        opts.onWarning?.(`Only the first ${index} pages are written: drawing more would take too much memory`)
        // (the pages kept say "of 3" when three are written, not the number planned: only a header or footer with &N is drawn again)
        for (let k = 0; k < pages.length; k++) await owner[k].renumber(pages[k], index)
        for (const x of drawers) x.release()
        linked()
        return { pages, count: index }
      }
      const page = await d.page(i, { number, total: count, nth: i })
      if (i === 0) page.title = d.plan.name
      held += weigh(page.items)
      written.set(index, pages.length)
      pages.push(page)
      owner.push(d)
    }
    d.release()
  }
  linked()
  return { pages, count }
}

/**
 * The cells of a sheet that a formula for its print area or titles gives now, with the sheets it reads loaded: none
 * where it fails or names those of another sheet. Undefined where the text does not read as a formula.
 */
async function areasNow(wb: XlsxWorkbook, sheet: number, text: string): Promise<Merge[] | undefined> {
  // (several areas are a union, which only parses inside parentheses)
  const formula = `(${text})`
  let ast: Ast
  try {
    ast = parseFormula(formula, undefined, wb.callable)
  } catch {
    return undefined
  }
  await Promise.all(wb.calc.sheetsRead(sheet, 0, ast).map((i) => wb.loadSheet(i, () => {}).catch(() => {})))
  await wb.settled()
  return (wb.calc.areasOf(sheet, formula, 0, 0) ?? []).filter((a) => a.sheet === sheet)
}

/** a sheet's pages laid out (`plan`) and drawn one by one (`page`) */
/** the left edge on paper of something `w` wide at `x` of the sheet, in a block `width` wide */
type Mirror = (x: number, w?: number) => number
const mirror =
  (rtl: boolean, width: number): Mirror =>
  (x, w = 0) =>
    rtl ? width - x - w : x

export class SheetDrawer {
  plan!: SheetPlan
  private styles: CellCss[]
  private base: CellCss
  private basePx: number
  private rowAxis: SizeAxis
  private colAxis: SizeAxis
  private colStyles = new Map<number, number>()
  private rowCache = new Map<number, Row>()
  /** the bars and icons of conditional formats, by cell; and the formats made for the looks, by what they are made of */
  private looks = new Map<number, CondLook>()
  private lookStyles = new Map<string, number>()
  /** the number format of each of `styles` */
  private formats: (string | undefined)[]
  /** the widths of the characters of numbers, by font */
  private charWidths = new Map<string, Map<string, number>>()
  private heights = new Map<string, number>()
  private merges: Merge[]
  private mergeIdx?: MergeIndex
  private drawings: SheetDrawing[] = []
  private drawn = new Map<SheetDrawing, Promise<DrawItem[]>>()
  /** the sparklines of the sheet, by row */
  private sparks = new Map<number, Sparkline[]>()
  private sparkStyles: SheetSparklines['styles'] = []
  private image = imageLoader(
    (name) => this.opts.part(name),
    (msg) => this.warn(msg),
  )
  private missed = new Set<string>()
  /** the headers and footers read, by their text, and the parts of them laid out that no page number changes */
  private hf = new Map<string, { parts: HfParts; laid: Map<string, { items: DrawItem[]; height: number }> }>()
  private hfCut = false
  /** the pages whose header or footer names the number of pages (`&N`): where it starts in them, and what it was drawn with */
  private counting = new WeakMap<Page, { at: number; num: PageNumbers }>()
  private usedTotal = false
  private pageCut = false
  private setup!: PageSetup
  /** the file's links by the cells they are on */
  private links = new Map<Merge, CellLink>()
  private linkIndex?: MergeIndex
  /** the cells each page prints as its own, to find the page of a link's target (built on the first such link) */
  private bodies?: { index: MergeIndex; page: Map<Merge, number> }
  /** where the target of a link to a cell is printed (set by the one who knows all the pages) */
  placeOf?: PlaceOf
  /** true once a page drawn links to another */
  linksPages = false

  private asFormulas: boolean

  private constructor(
    private wb: XlsxWorkbook,
    private sheet: number,
    private d: SheetData,
    private opts: SheetDrawOptions,
  ) {
    this.asFormulas = opts.showFormulas ?? d.showFormulas
    // (a sheet that shows its formulas has them at the left, in columns twice as wide, as in Excel)
    const wide = this.asFormulas ? 2 : 1
    this.styles = wb.styles.xfs.map((x) => (this.asFormulas ? { ...x.css, textAlign: 'left', checkbox: 0 } : x.css))
    this.formats = wb.styles.xfs.map((x) => x.numFmt)
    this.base = wb.styles.baseFont
    this.basePx = fontPx(this.base.fontSize, 14.67)
    this.rowAxis = new SizeAxis(d.defaultRowH, d.zeroHeight ? 0 : d.defaultRowH)
    this.colAxis = new SizeAxis(d.defaultColW * wide)
    // the last <col> that covers a column gives its width and style: they are read from the last to the first, each
    // column once (`next`: the first column from i on that none has covered), so a file's <col> elements cost no more
    // than its columns and the elements themselves
    const next = new Int32Array(MAX_COL + 1).map((_, i) => i)
    const free = (i: number): number => {
      while (next[i] !== i) i = next[i] = next[next[i]]
      return i
    }
    for (let k = d.colInfo.length - 1; k >= 0; k--) {
      const ci = d.colInfo[k]
      const hi = Math.min(ci.max, MAX_COL - 1)
      const style = ci.x?.style !== undefined ? Number(ci.x.style) : 0
      for (let c = free(Math.min(MAX_COL, Math.max(0, ci.min))); c <= hi; c = free(c)) {
        this.colAxis.set(c, ci.w * wide)
        if (style > 0) this.colStyles.set(c, style)
        next[c] = c + 1
      }
    }
    for (const [r, a] of d.rowAttrs) {
      if (d.rowHidden(r, a)) this.rowAxis.set(r, 0)
      else if (a.ht !== undefined) this.rowAxis.set(r, Math.round((a.ht * 4) / 3))
      else if (a.shown) this.rowAxis.set(r, d.defaultRowH)
    }
    this.merges = d.merges
  }

  /** reads the sheet (loading it when it is not yet), its print setup, and lays out its pages */
  static async open(wb: XlsxWorkbook, sheet: number, opts: SheetDrawOptions, max = MAX_PAGES): Promise<SheetDrawer> {
    const info = wb.sheets[sheet]
    if (!info) throw new Error(`No sheet #${sheet}`)
    await wb.loadSheet(sheet, () => {})
    await wb.settled()
    const d = wb.sheetsData.get(sheet)
    if (!d) throw new Error(`No sheet #${sheet}`)
    if (d.error) throw new Error(d.error)
    const dr = new SheetDrawer(wb, sheet, d, opts)
    dr.drawings = await readSheetDrawings(wb, sheet, opts.signs).catch((e: Error) => {
      dr.warn(`The pictures and charts of ${info.name} could not be read: ${e.message}`)
      return []
    })
    const sparks = await readSparklines(wb, sheet).catch((e: Error) => {
      dr.warn(`The sparklines of ${info.name} could not be read: ${e.message}`)
      return { styles: [], list: [] } as SheetSparklines
    })
    dr.sparkStyles = sparks.styles
    for (const s of sparks.list) {
      const row = dr.sparks.get(s.r)
      if (row) row.push(s)
      else dr.sparks.set(s.r, [s])
    }
    const names = await printNames(await wb.pkg.xml(wb.mainPath, false), info.name, (formula) => areasNow(wb, sheet, formula))
    const setup = (dr.setup = pageSetup(d.page, d.shifts))
    for (const { range, link } of await fileLinks(wb, sheet, d)) dr.links.set(range, link)
    await dr.widenImported()
    const used = await dr.usedRange()
    let areas: Merge[] = []
    if (names.areas) {
      for (const a of names.areas) {
        // a whole column or row printed as far as the sheet is filled
        const r1 = a.r1 >= MAX_ROWS - 1 ? Math.max(a.r0, used?.r1 ?? 0) : a.r1
        const c1 = a.c1 >= MAX_COL - 1 ? Math.max(a.c0, used?.c1 ?? 0) : a.c1
        areas.push({ r0: a.r0, c0: a.c0, r1, c1 })
      }
    } else if (used) areas = [used]
    dr.plan = dr.layout(info.name, setup, areas, max, names.titleRows, names.titleCols)
    return dr
  }

  /** the columns of an imported text file as wide as the grid makes them: by their longest text, whatever rows it is in */
  private async widenImported(): Promise<void> {
    for (const ci of this.d.colInfo) {
      if (ci.fit === undefined || ci.w <= 0) continue
      const w = widenedColumn(Math.ceil(await this.width(ci.fit, this.runStyle({}, undefined))), ci.w)
      for (let c = ci.min; w !== ci.w && c <= ci.max; c++) if (this.colAxis.size(c) === ci.w) this.colAxis.set(c, w)
    }
  }

  private warn(text: string) {
    this.opts.onWarning?.(text)
  }

  /** the merged cells with a row in [a, b] (indexed on the first ask) */
  private mergesOver(a: number, b: number): Merge[] {
    return (this.mergeIdx ??= new MergeIndex(this.merges)).over(a, b)
  }

  /** the rows read for the pages drawn so far are let go */
  release() {
    this.rowCache.clear()
    this.heights.clear()
    this.drawn.clear()
    this.hf.clear()
  }

  // ------------------------------------------------------------------------------------------ cells

  /** rows [r0, r1] read into the cache (a sheet read from its file by pages reads them) */
  private async load(r0: number, r1: number): Promise<void> {
    let from = -1
    const flush = async (to: number) => {
      if (from < 0) return
      for (let a = from; a <= to; a += 2000) {
        const b = Math.min(to, a + 1999)
        const block = await this.wb.block(this.sheet, a, b + 1, 'whole', this.opts.signs, this.asFormulas)
        for (let r = a; r <= b; r++) this.rowCache.set(r, { cells: new Map(), filled: [] })
        for (const row of block.rows) {
          const cells = new Map<number, CellOut>()
          const filled: number[] = []
          for (const c of (row.drawn ?? row.cells)) {
            cells.set(c[0], this.printed(c))
            // (an error printed as nothing is still a value, as is a formula's empty text: text does not run over them)
            if (occupied(c)) filled.push(c[0])
          }
          const made = row.cf && this.applyLooks(row, cells)
          this.rowCache.set(row.r, { cells, filled, ...(made?.size ? { made } : {}), ...(row.s ? { s: row.s } : {}) })
        }
      }
      from = -1
    }
    for (let r = Math.max(0, r0); r <= r1; r++) {
      if (this.rowCache.has(r)) {
        await flush(r - 1)
        continue
      }
      if (from < 0) from = r
    }
    await flush(r1)
  }

  /**
   * Puts what the conditional formats make of a row on its cells, each with a format of its own made for it: fills,
   * fonts and borders are then drawn as any. What stops text (`filled`) is as without them.
   */
  private applyLooks(row: RowOut, cells: Map<number, CellOut>): Set<number> {
    const made = new Set<number>()
    const edge = Math.min(MAX_COL - 1, Math.max(0, this.d.maxCol) + EMPTY_COLS)
    for (const [c0, c1, look] of row.cf!) {
      for (let c = c0; c <= Math.min(c1, Math.max(c0, edge)); c++) {
        const had = cells.get(c)
        if (!had) made.add(c)
        const [, text = '', si = row.s ?? this.colStyles.get(c) ?? 0, kind = 0, color, runs, held, fill] = had ?? []
        // (a formula shown is not hidden or written over by a rule, nor given an icon)
        const rule: typeof look = this.asFormulas ? { css: look.css, bar: look.bar } : look
        const key = `${si}|${rule.text === undefined ? '' : 'text'}|${JSON.stringify(rule.css ?? {})}`
        let style = this.lookStyles.get(key)
        if (style === undefined) {
          this.lookStyles.set(key, (style = this.styles.push({ ...this.styles[si], ...rule.css }) - 1))
          // (what a rule writes is in a number format of the rule's)
          this.formats[style] = rule.text === undefined ? this.formats[si] : '0'
        }
        const shown = rule.hide ? '' : (rule.text ?? text)
        cells.set(c, [c, shown, style, kind, rule.css?.color !== undefined ? undefined : rule.text !== undefined ? rule.color : color, rule.text === undefined ? runs : undefined, held, rule.text === undefined ? fill : rule.fill])
        if (rule.bar || rule.icon) this.looks.set(row.r * MAX_COL + c, rule)
      }
    }
    return made
  }

  private row(r: number): Row {
    return this.rowCache.get(r) ?? { cells: new Map(), filled: [] }
  }

  /** the row shown before (`step` -1) or after (1) row `r`; `r` itself at the sheet's edge */
  private shownBeside(r: number, step: -1 | 1): number {
    for (let i = r + step; i >= 0 && i < MAX_ROWS; i += step) if (this.rowAxis.size(i) > 0) return i
    return r
  }

  /** a style shows on a place without a value: a fill, a border */
  private shows(si: number | undefined): boolean {
    const css = si ? this.styles[si] : undefined
    return !!css && (css.background !== undefined || css.backgroundImage !== undefined || css.borderTop !== undefined || css.borderBottom !== undefined || css.borderLeft !== undefined || css.borderRight !== undefined)
  }

  /** a cell as it is printed: an error shows as the page setup says */
  private printed(cell: CellOut): CellOut {
    const { errors } = this.setup
    if (errors === 'displayed' || cell[3] !== 2 || cell[1][0] !== '#') return cell
    return [cell[0], errors === 'dash' ? '--' : errors === 'NA' ? '#N/A' : '', cell[2], cell[3], cell[4]]
  }

  /** the cells the sheet uses: those with a value or a fill or border, its merged cells, its pictures and charts */
  private async usedRange(): Promise<Merge | undefined> {
    let r0 = Infinity
    let c0 = Infinity
    let r1 = -1
    let c1 = -1
    const add = (r: number, c: number) => {
      r0 = Math.min(r0, r)
      r1 = Math.max(r1, r)
      c0 = Math.min(c0, c)
      c1 = Math.max(c1, c)
    }
    const last = Math.min(MAX_ROWS - 1, Math.max(this.d.maxRow, this.d.rows.length - 1))
    /** the last text of each row that may run on to the right of it, and the columns after it that would stop it */
    const tails: { r: number; cell: CellOut; stops: number[] }[] = []
    const byRow = [...this.merges].sort((a, b) => a.r0 - b.r0)
    const turned = new MergeSweep(byRow)
    // (a rule or a table may give a tilted text the border that makes its box lean)
    const looked = mayHaveRules(this.wb, this.sheet, this.d) || this.wb.tables.some((t) => t.look && t.sheet === this.wb.sheets[this.sheet]?.name)
    for (let a = 0; a <= last; a += 2000) {
      await this.opts.between?.()
      const block = await this.wb.block(this.sheet, a, Math.min(last, a + 1999) + 1, false, this.opts.signs, this.asFormulas)
      for (const row of block.rows) {
        let tail: CellOut | undefined
        let fit: CellOut[] | undefined
        let leaning: CellOut[] | undefined
        let font = 0
        for (const c of row.drawn ?? row.cells) {
          const size = this.styles[c[2]]?.fontSize
          if (size !== undefined) font = Math.max(font, fontRowHeight(fontPx(size, this.basePx), this.basePx))
          if (c[1] !== '' || this.shows(c[2])) add(row.r, c[0])
          if (c[1] !== '') {
            tail = c
            if (cellFit(this.styles[c[2]], c[3], c[1])) (fit ??= []).push(c)
            if (looked ? tiltOf(this.styles[c[2]]) : leanOf(this.styles[c[2]])) (leaning ??= []).push(c)
          }
        }
        if (fit || font) await this.fitRow(row.r, font, fit ?? [], turned)
        // (a box that leans out over the columns past the last one needs them)
        const under = leaning && this.mergesOver(row.r, row.r)
        for (const [c, , si] of leaning ?? []) {
          const w = this.colAxis.size(c)
          const h = this.rowAxis.size(row.r)
          if (!w || !h) continue
          const by = leanBy(tiltOf(this.styles[si]), h) * (this.d.rtl ? -1 : 1)
          const to = by > 0 ? Math.min(c + SPILL_COLS, this.colAt(this.colAxis.pos(c) + w + by - 0.5)) : c
          if (to <= c1 || under!.some((m) => m.c0 <= c && m.c1 >= c)) continue
          if (!leanOf(this.styles[si])) {
            await this.load(row.r, row.r)
            if (!leanOf(this.styles[this.row(row.r).cells.get(c)?.[2] ?? -1])) continue
          }
          c1 = to
        }
        // (text not shown, in a hidden row or column, runs over nothing)
        if (tail && tail[3] === 0 && this.runsRight(tail) && this.rowAxis.size(row.r) > 0 && this.colAxis.size(tail[0]) > 0) tails.push({ r: row.r, cell: tail, stops: stopsOf(row.cells, tail[0]) })
        // (and a text centred across, or repeated over, the empty cells past the last one needs them)
        if (this.rowAxis.size(row.r) > 0) {
          // (found once a row, at its first such cell: a row may be thousands of them)
          let of: { stops: number[]; merged: Span[]; at: Map<number, CellOut> } | undefined
          for (const cell of row.cells) {
            const css = this.styles[cell[2]]
            const repeated = isFill(css) && mayRunOver(css, cell[3])
            if (!cell[1] || !(repeated || centersAcross(css, cell[3]))) continue
            of ??= { stops: stopsOf(row.cells), merged: mergedSpans(this.mergesOver(row.r, row.r)), at: new Map(row.cells.map((x) => [x[0], x])) }
            const { at, stops, merged } = of
            const room = textRoom(cell[0], stops, merged)
            if (!room) continue
            const end = acrossEnd(cell[0], room.right, (c) => this.styles[at.get(c)?.[2] ?? this.colStyles.get(c) ?? 0], repeated ? 'fillText' : 'centerAcross')
            if (end > c1 && (repeated || (await this.width(shownText(cell[1], css), this.runStyle(css, cell[4]))) + 2 * PAD_X > this.colAxis.size(cell[0]))) c1 = end
          }
        }
      }
    }
    for (const m of this.merges) {
      add(m.r0, m.c0)
      add(m.r1, m.c1)
    }
    for (const row of this.sparks.values()) for (const s of row) add(s.r, s.c)
    for (const dr of this.drawings) {
      const box = this.drawingBox(dr)
      if (!box) continue
      add(this.rowAt(box.y), this.colAt(box.x))
      add(this.rowAt(box.y + Math.max(0, box.h - 0.5)), this.colAt(box.x + Math.max(0, box.w - 0.5)))
    }
    // text running on past the last column is printed whole, as Excel prints it: the columns it runs over are printed
    for (const { r, cell, stops } of tails) {
      const c = cell[0]
      if (c < c1 - SPILL_COLS) continue
      const style = this.runStyle(this.styles[cell[2]] ?? {}, cell[4])
      // (a guess first: most texts fit their cell, and are not measured)
      if (cell[1].length * style.size * 0.7 <= this.colAxis.size(c) - 2 * PAD_X) continue
      // (a merged cell's text is its own; the columns past what stops the text are not its to print)
      const room = textRoom(c, stops, mergedSpans(this.mergesOver(r, r)))
      if (!room) continue
      const wide = (await this.width(shownText(cell[1], this.styles[cell[2]]), style)) + 2 * PAD_X
      let reach = c
      for (let x = this.colAxis.size(c); x < wide && reach < Math.min(room.right, c + SPILL_COLS); ) x += this.colAxis.size(++reach)
      if (reach > c1) c1 = reach
    }
    return r1 < 0 ? undefined : { r0, c0, r1, c1 }
  }

  /** a row that says no height grows for its fonts (they need `need` px) and to show its turned and wrapped text, as the grid does (see `rowfit.ts`) */
  private async fitRow(r: number, need: number, cells: CellOut[], merged: MergeSweep): Promise<void> {
    const base = this.d.defaultRowH
    if (!base || this.d.rowHidden(r) || rowKeepsHeight(this.d.rowAttrs.get(r))) return
    for (const cell of cells) {
      const css = this.styles[cell[2]] ?? {}
      const fit = cellFit(css, cell[3], cell[1])!
      if (!cellAsks(fit, merged.at(r, cell[0]), this.d.customRowH)) continue
      if (fit === 'wrapped') {
        // (a hidden column shows nothing to make room for)
        if (!this.colAxis.size(cell[0])) continue
        need = Math.max(need, await this.wrappedHeight(cell, css))
        continue
      }
      const style = this.runStyle(css, cell[4])
      const rot = Number(css.textRotate)
      const text = shownText(cell[1], css)
      const width = rot === 255 ? 0 : Math.max(...(await Promise.all(text.split(/\r\n|\n|\r/).map((line) => this.width(line, style)))))
      need = Math.max(need, rotatedRowHeight(width, [...text].length, style.size, rot))
    }
    this.rowAxis.set(r, fittedHeight(base, need))
  }

  /** the height of a wrapped cell's text, broken into lines as its page draws it */
  private async wrappedHeight(cell: CellOut, css: CellCss): Promise<number> {
    const [c, text, si, , color, runs] = cell
    const style = this.runStyle(css, color)
    const inner = this.innerWidth(css, this.colAxis.size(c))
    // (most wrapped cells hold a short text: one line that surely fits, a character being no wider than 1.2 of its size,
    // is not measured)
    if (!runs && !/[\r\n]/.test(text) && text.length * style.size * 1.2 <= inner) return Math.ceil(style.size * LINE) + PAD_B
    const key = runs ? undefined : `${si} ${inner} ${text}`
    let h = key === undefined ? undefined : this.heights.get(key)
    if (h === undefined) {
      const paras = this.paragraphs(cell, css, text, 1, 'left', true)
      h = Math.ceil((await layoutParagraphs(this.opts.fonts, paras, inner, { wrap: true, onMissing: (f) => this.missing(f) })).height - 1e-6) + PAD_B
      if (key !== undefined) {
        if (this.heights.size >= MAX_HEIGHTS) this.heights.clear()
        this.heights.set(key, h)
      }
    }
    return h
  }

  /** the width a cell's text has: its box without the padding (an indent is one) */
  private innerWidth(css: CellCss, w: number): number {
    const padL = css.paddingLeft !== undefined ? fontPx(css.paddingLeft, PAD_X) : PAD_X
    const padR = css.paddingRight !== undefined ? fontPx(css.paddingRight, PAD_X) : PAD_X
    return Math.max(0, w - padL - padR)
  }

  /** a cell whose text may run on over the empty cells to its right: at the left, one line, not turned nor shrunk */
  private runsRight(cell: CellOut): boolean {
    const css = this.styles[cell[2]] ?? {}
    // (asked of texts only: a number's `###` never runs)
    return cellAlign(css, 0, cell[1]) === 'left' && mayRunOver(css, 0)
  }

  /** the row at `y` px from the sheet's top */
  private rowAt(y: number): number {
    let lo = 0
    let hi = MAX_ROWS - 1
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1
      if (this.rowAxis.pos(mid) <= y) lo = mid
      else hi = mid - 1
    }
    return lo
  }

  private colAt(x: number): number {
    let lo = 0
    let hi = MAX_COL - 1
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1
      if (this.colAxis.pos(mid) <= x) lo = mid
      else hi = mid - 1
    }
    return lo
  }

  // ------------------------------------------------------------------------------------------ pages

  /** the size along one axis of [a, b] */
  private span(axis: SizeAxis, a: number, b: number): number {
    return b < a ? 0 : axis.pos(b + 1) - axis.pos(a)
  }

  /** the room the cells of a page have, in sheet px at scale `s` */
  private room(setup: PageSetup, s: number, headW: number, headH: number): { w: number; h: number } {
    const { w, h } = pageSize(setup)
    const m = setup.margins
    return { w: Math.max(1, (w - m.left - m.right) / s - headW), h: Math.max(1, (h - m.top - m.bottom) / s - headH) }
  }

  /**
   * [first, last] of each page along one axis: as many rows (columns) as fit `room`, the repeated ones taking their room
   * on the pages that do not hold them; a manual break starts a page. At most `limit` of them.
   */
  private bands(axis: SizeAxis, a: number, b: number, room: number, titles: [number, number] | undefined, breaks: Set<number>, limit: number): [number, number][] {
    const out: [number, number][] = []
    const titleSize = titles ? this.span(axis, titles[0], titles[1]) : 0
    let start = a
    while (start <= b) {
      const repeat = titles && start > titles[1]
      const avail = room - (repeat ? titleSize : 0)
      let used = 0
      let end = start
      let any = false
      for (let i = start; i <= b; i++) {
        if (i > start && breaks.has(i)) break
        const size = axis.size(i)
        if (size > 0 && any && used + size > avail + 0.01) break
        used += size
        if (size > 0) any = true
        end = i
      }
      out.push([start, end])
      start = end + 1
      if (out.length >= limit) break
    }
    return out
  }

  /** the width of the row headings (the numbers of the rows printed, as wide as the largest) */
  private headingWidth(areas: Merge[]): number {
    const last = Math.max(1, ...areas.map((a) => a.r1 + 1))
    // a digit is about half the font's size wide
    return Math.ceil(String(last).length * this.basePx * 0.55 + 10)
  }

  /**
   * The repeated rows (columns) that fit `half` px, from the first: a title taller than that leaves a page no room for
   * its cells (Excel refuses to print such a sheet), and every page would draw it again. Those that do not fit are
   * dropped, with a warning.
   */
  private fitTitles(axis: SizeAxis, titles: [number, number] | undefined, half: number, what: string, name: string): [number, number] | undefined {
    if (!titles || this.span(axis, titles[0], titles[1]) <= half) return titles
    let used = 0
    let last = titles[0] - 1
    for (let i = titles[0]; i <= titles[1]; i++) {
      used += axis.size(i)
      if (used > half) break
      last = i
    }
    const shown = what === 'rows' ? (i: number) => String(i + 1) : colName
    this.warn(last < titles[0] ? `The ${what} ${shown(titles[0])}-${shown(titles[1])} repeated on each page of ${name} take more than half of a page: none are repeated` : `The ${what} ${shown(titles[0])}-${shown(titles[1])} repeated on each page of ${name} take more than half of a page: only ${shown(titles[0])}-${shown(last)} are repeated`)
    return last < titles[0] ? undefined : [titles[0], last]
  }

  private layout(name: string, setup: PageSetup, areas: Merge[], max: number, titleRows?: [number, number], titleCols?: [number, number]): SheetPlan {
    const headW = setup.headings ? this.headingWidth(areas) : 0
    const headH = setup.headings ? this.rowAxis.def : 0
    // (at the scale the sheet is set at, or 100 %, the least a fit to pages gives: the room is only larger at the others)
    const own = this.room(setup, setup.fit ? 1 : setup.scale / 100, headW, headH)
    titleRows = this.fitTitles(this.rowAxis, titleRows, own.h / 2, 'rows', name)
    titleCols = this.fitTitles(this.colAxis, titleCols, own.w / 2, 'columns', name)
    const noBreaks = new Set<number>()
    let s = setup.scale / 100
    let manual = true
    if (setup.fit && (setup.fit.w || setup.fit.h)) {
      const fit = setup.fit
      // the largest whole percent (at most 100 %) at which the cells fit the pages asked for; manual breaks are not
      // kept. Each try counts no further than one page past those asked for.
      const fits = (x: number) => {
        const room = this.room(setup, x, headW, headH)
        return areas.every(
          (a) =>
            (!fit.w || this.bands(this.colAxis, a.c0, a.c1, room.w, titleCols, noBreaks, fit.w + 1).length <= fit.w) &&
            (!fit.h || this.bands(this.rowAxis, a.r0, a.r1, room.h, titleRows, noBreaks, fit.h + 1).length <= fit.h),
        )
      }
      const room = this.room(setup, 1, headW, headH)
      let guess = 1
      for (const a of areas) {
        const tw = this.span(this.colAxis, a.c0, a.c1) + (titleCols && a.c0 > titleCols[1] ? this.span(this.colAxis, titleCols[0], titleCols[1]) : 0)
        const th = this.span(this.rowAxis, a.r0, a.r1) + (titleRows && a.r0 > titleRows[1] ? this.span(this.rowAxis, titleRows[0], titleRows[1]) : 0)
        if (fit.w) guess = Math.min(guess, (room.w * fit.w) / Math.max(1, tw))
        if (fit.h) guess = Math.min(guess, (room.h * fit.h) / Math.max(1, th))
      }
      let pct = Math.max(10, Math.min(100, Math.ceil(guess * 100)))
      while (pct > 10 && !fits(pct / 100)) pct--
      s = pct / 100
      manual = false
    }
    const room = this.room(setup, s, headW, headH)
    const rowBreaks = manual ? new Set(setup.rowBreaks) : noBreaks
    const colBreaks = manual ? new Set(setup.colBreaks) : noBreaks
    const pages: PagePlan[] = []
    let cut = false
    // the areas one by one, each split no further than the pages left (one more tells that there are more)
    for (const area of areas) {
      const left = max - pages.length
      if (left <= 0) {
        cut = true
        break
      }
      const rows = this.bands(this.rowAxis, area.r0, area.r1, room.h, titleRows, rowBreaks, left + 1)
      const cols = this.bands(this.colAxis, area.c0, area.c1, room.w, titleCols, colBreaks, left + 1)
      const one = (rb: [number, number], cb: [number, number]): PagePlan => ({
        area,
        body: { r0: rb[0], r1: rb[1], c0: cb[0], c1: cb[1] },
        ...(titleRows && rb[0] > titleRows[1] ? { titleRows } : {}),
        ...(titleCols && cb[0] > titleCols[1] ? { titleCols } : {}),
      })
      const across = setup.order === 'down' ? cols : rows
      const down = setup.order === 'down' ? rows : cols
      for (const a of across) {
        for (const b of down) {
          if (pages.length >= max) {
            cut = true
            break
          }
          pages.push(setup.order === 'down' ? one(b, a) : one(a, b))
        }
        if (cut) break
      }
      if (cut) break
    }
    return { sheet: this.sheet, name, setup, scale: s, pages, ...(cut ? { cut } : {}) }
  }

  /** how far down the paper a page's headings and cells begin */
  private topOf(p: PagePlan): number {
    const { setup, scale: s } = this.plan
    if (!setup.vCenter) return setup.margins.top
    const tr = p.titleRows
    const h = (setup.headings ? this.rowAxis.def : 0) + (tr ? this.span(this.rowAxis, tr[0], tr[1]) : 0) + this.span(this.rowAxis, p.body.r0, p.body.r1)
    return setup.margins.top + Math.max(0, (pageSize(setup).h - setup.margins.top - setup.margins.bottom - h * s) / 2)
  }

  /**
   * the page of the sheet that prints cell (r, c) among its own cells, and how far down it. A cell the sheet does not
   * print is at the top of its first page: a link "to a place in this document" names A1 of a sheet, also where the
   * sheet's cells begin further on. undefined: the sheet has no pages
   */
  locate(r: number, c: number): { i: number; y: number } | undefined {
    const { setup, scale: s, pages } = this.plan
    this.bodies ??= { index: new MergeIndex(pages.map((p) => p.body)), page: new Map(pages.map((p, i) => [p.body, i])) }
    const body = this.bodies.index.over(r, r).find((b) => c >= b.c0 && c <= b.c1)
    if (!body) return pages.length ? { i: 0, y: this.topOf(pages[0]) } : undefined
    const i = this.bodies.page.get(body)!
    const p = pages[i]
    const tr = p.titleRows
    const above = (setup.headings ? this.rowAxis.def : 0) + (tr ? this.span(this.rowAxis, tr[0], tr[1]) : 0) + this.span(this.rowAxis, body.r0, r - 1)
    return { i, y: this.topOf(p) + s * above }
  }

  /** page `i` of the sheet, drawn */
  async page(i: number, num: PageNumbers): Promise<Page> {
    const { setup, scale: s } = this.plan
    const p = this.plan.pages[i]
    const { w: pw, h: ph } = pageSize(setup)
    const m = setup.margins
    const headW = setup.headings ? this.headingWidth(this.plan.pages.map((x) => x.area)) : 0
    const headH = setup.headings ? this.rowAxis.def : 0
    const tr = p.titleRows
    const tc = p.titleCols
    const trH = tr ? this.span(this.rowAxis, tr[0], tr[1]) : 0
    const tcW = tc ? this.span(this.colAxis, tc[0], tc[1]) : 0
    const bodyW = this.span(this.colAxis, p.body.c0, p.body.c1)
    // the page's cells: what is repeated, then its own, side by side (sheet px, before the scale)
    const W = headW + tcW + bodyW
    const roomW = pw - m.left - m.right
    // (a sheet whose columns run from the right starts at the right of the paper, its headings at the right of it)
    const ox = setup.hCenter ? m.left + Math.max(0, (roomW - W * s) / 2) : this.d.rtl ? pw - m.right - W * s : m.left
    const at = mirror(this.d.rtl, W)
    const oy = this.topOf(p)

    // rows the page reads: its own, the repeated ones, and the first rows of the merged cells over them
    // (and the row beside each, whose borders are the same edges as the ones of the page's first and last rows)
    const need: [number, number][] = [[p.body.r0 - 1, Math.min(MAX_ROWS - 1, p.body.r1 + 1)]]
    if (tr) need.push([tr[0] - 1, Math.min(MAX_ROWS - 1, tr[1] + 1)])
    for (const mg of this.mergesOver(p.body.r0, p.body.r0)) if (mg.r0 < p.body.r0) need.push([mg.r0, mg.r0])
    // (past hidden rows, the next ones shown: their lines are the same edges too)
    for (const [a, z] of [p.body.r0, p.body.r1, ...(tr ?? [])].map((r) => [this.shownBeside(r, -1), this.shownBeside(r, 1)])) {
      for (const r of [a, z]) {
        need.push([r, r])
        for (const mg of this.mergesOver(r, r)) need.push([mg.r0, mg.r0])
      }
    }
    // (the rows of the pages before are let go: a long sheet is not held whole)
    if (this.rowCache.size > MAX_CACHED_ROWS) this.rowCache.clear()
    for (const [a, b] of need) await this.load(a, b)

    const spill: [number, number] = [p.area.c0, p.area.c1]
    const items: DrawItem[] = []
    const room: PageRoom = { left: Math.max(1, this.opts.maxPageItems ?? MAX_PAGE_ITEMS), cut: false }
    // (what stands beside a block on the page: the first cells of the next one, the last of the one before)
    const first = (axis: SizeAxis, at: [number, number]) => [...axis.shown(at[0], at[1])][0] as number | undefined
    const last = (axis: SizeAxis, at: [number, number]) => [...axis.shown(at[0], at[1])].pop() as number | undefined
    const bodyRows: [number, number] = [p.body.r0, p.body.r1]
    const bodyCols: [number, number] = [p.body.c0, p.body.c1]
    const block = async (rows: [number, number], cols: [number, number], x: number, y: number, body: boolean) => {
      const near: Near = {
        above: tr && rows !== tr ? last(this.rowAxis, tr) : undefined,
        below: rows === tr ? first(this.rowAxis, bodyRows) : undefined,
        left: tc && cols !== tc ? last(this.colAxis, tc) : undefined,
        right: cols === tc ? first(this.colAxis, bodyCols) : undefined,
      }
      const w = this.span(this.colAxis, cols[0], cols[1])
      const h = this.span(this.rowAxis, rows[0], rows[1])
      if (w <= 0 || h <= 0) return
      const inner = await this.region({ r0: rows[0], r1: rows[1], c0: cols[0], c1: cols[1] }, spill, setup.gridLines, room, near)
      if (body) inner.push(...(await this.drawingsIn({ r0: rows[0], r1: rows[1], c0: cols[0], c1: cols[1] })))
      items.push({ t: 'group', transform: translate(at(x, w), y), clip: rectPath(0, 0, w, h), items: inner })
    }
    const bx = headW + tcW
    const by = headH + trH
    if (tr && tc) await block(tr, tc, headW, headH, false)
    if (tr) await block(tr, bodyCols, bx, headH, false)
    if (tc) await block(bodyRows, tc, headW, by, false)
    await block(bodyRows, bodyCols, bx, by, true)
    if (setup.headings) items.push(...(await this.headings(p, headW, headH, at)))

    if (room.cut && !this.pageCut) {
      this.pageCut = true
      this.warn(`A page of ${this.plan.name} holds more than ${this.opts.maxPageItems ?? MAX_PAGE_ITEMS} drawing items: the cells past them are left out`)
    }
    const page: DrawItem[] = [{ t: 'path', d: rectPath(0, 0, pw, ph), fill: { t: 'color', color: { r: 255, g: 255, b: 255, a: 1 } } }]
    page.push({ t: 'group', transform: multiply(scaleM(s), translate(ox, oy)), items })
    const before = page.length
    this.usedTotal = false
    page.push(...(await this.headerFooter(num, pw, ph)))
    const written: Page = { w: pw, h: ph, items: page }
    if (this.usedTotal) this.counting.set(written, { at: before, num })
    return written
  }

  /** a page drawn with the number of pages planned, its header and footer drawn again for the number written (`&N`) */
  async renumber(page: Page, total: number): Promise<void> {
    const was = this.counting.get(page)
    if (!was) return
    page.items.length = was.at
    page.items.push(...(await this.headerFooter({ ...was.num, total }, page.w, page.h)))
  }

  /** the column letters over the page's cells and the row numbers left of them, in boxes */
  private async headings(p: PagePlan, headW: number, headH: number, at: Mirror): Promise<DrawItem[]> {
    const out: DrawItem[] = []
    const line = (x0: number, y0: number, x1: number, y1: number) => out.push({ t: 'path', d: [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }], stroke: { paint: { t: 'color', color: this.setup.blackAndWhite ? BLACK : GRID }, width: 0.75 } })
    const style = this.runStyle({}, undefined)
    const label = async (text: string, from: number, y: number, w: number, h: number) => {
      const x = at(from, w)
      const t = await textLine(this.opts.fonts, text, style, { onMissing: (f) => this.missing(f) })
      out.push({ t: 'group', transform: translate(x + (w - t.width) / 2, y + h / 2 + style.size * 0.35), items: t.items })
      line(x, y, x + w, y)
      line(x, y + h, x + w, y + h)
      line(x, y, x, y + h)
      line(x + w, y, x + w, y + h)
    }
    const cols: number[] = [...(p.titleCols ? [...this.colAxis.shown(p.titleCols[0], p.titleCols[1])] : []), ...this.colAxis.shown(p.body.c0, p.body.c1)]
    let x = headW
    for (const c of cols) {
      const w = this.colAxis.size(c)
      await label(colName(c), x, 0, w, headH)
      x += w
    }
    const rows: number[] = [...(p.titleRows ? [...this.rowAxis.shown(p.titleRows[0], p.titleRows[1])] : []), ...this.rowAxis.shown(p.body.r0, p.body.r1)]
    let y = headH
    for (const r of rows) {
      const h = this.rowAxis.size(r)
      await label(String(r + 1), 0, y, headW, h)
      y += h
    }
    return out
  }

  // ------------------------------------------------------------------------------------------ a region of cells

  /**
   * The cells of `b` drawn with (0, 0) at the top left of its first cell: fills, gridlines (`grid`), text, borders.
   * Text of a cell beside it in columns `spill` that runs over its cells is drawn too.
   */
  private async region(b: Band, spill: [number, number], grid: boolean, room: PageRoom, near: Near): Promise<DrawItem[]> {
    const x0 = this.colAxis.pos(b.c0)
    const y0 = this.rowAxis.pos(b.r0)
    const X = (c: number) => this.colAxis.pos(c) - x0
    // everything is found in the sheet's x, and placed by `at`: a cell's box, a line, but not what is in a box
    const at = mirror(this.d.rtl, this.colAxis.pos(b.c1 + 1) - x0)
    const Y = (r: number) => this.rowAxis.pos(r) - y0
    const fills: DrawItem[] = []
    const texts: DrawItem[] = []
    const borders: DrawItem[] = []
    const lines: DrawItem[] = []
    const links: DrawItem[] = []
    const key = (r: number, c: number) => r * MAX_COL + c
    const covered = new Map<number, Merge>()
    const anchors: Merge[] = []
    // the merged cells over the region, and those beside it, which stop text running over it
    // (with those on the rows shown beside it, whose lines are the edges of its own)
    const top = this.shownBeside(b.r0, -1)
    const bottom = this.shownBeside(b.r1, 1)
    for (const m of this.mergesOver(top, bottom)) {
      if (m.c1 < b.c0 - SPILL_COLS || m.c0 > b.c1 + SPILL_COLS) continue
      if (m.c1 >= b.c0 && m.c0 <= b.c1 && m.r1 >= b.r0 && m.r0 <= b.r1) anchors.push(m)
      for (let r = Math.max(m.r0, top); r <= Math.min(m.r1, bottom); r++) for (let c = Math.max(m.c0, b.c0 - SPILL_COLS); c <= Math.min(m.c1, b.c1 + SPILL_COLS); c++) covered.set(key(r, c), m)
    }
    // (and on the places across its edges, which may be further off: on the page, or past hidden ones)
    for (const r of [near.above, near.below]) if (r !== undefined) for (const m of this.mergesOver(r, r)) for (let c = Math.max(m.c0, b.c0 - 1); c <= Math.min(m.c1, b.c1 + 1); c++) covered.set(key(r, c), m)
    let lo = b.c0 - 1
    while (lo >= 0 && this.colAxis.size(lo) === 0) lo--
    let hi = b.c1 + 1
    while (hi < MAX_COL && this.colAxis.size(hi) === 0) hi++
    for (const c of [near.left, near.right, lo, hi]) {
      if (c === undefined) continue
      for (const m of this.mergesOver(top, bottom)) if (m.c0 <= c && m.c1 >= c) for (let r = Math.max(m.r0, top); r <= Math.min(m.r1, bottom); r++) covered.set(key(r, c), m)
    }
    const styleAt = (c: number, row: Row) => {
      const cell = row.cells.get(c)
      return cell ? cell[2] : (row.s ?? this.colStyles.get(c) ?? 0)
    }
    /** vertical gridlines a text runs over, by row: the x of each */
    const hiddenLines = new Map<number, Set<number>>()
    /** the columns of each row with a fill of their own, found once a row has tilted text */
    const filledAt = new Map<number, number[]>()
    // the items drawn so far, as `MAX_PAGE_ITEMS` counts them: past the room the page has, the cells left are not drawn
    let spent = 0
    let nf = 0
    let nl = 0
    let nb = 0
    let nt = 0
    const over = (): boolean => {
      spent += fills.length - nf + (leaning.length - nl) + (borders.length - nb) + weigh(texts.slice(nt))
      nf = fills.length
      nl = leaning.length
      nb = borders.length
      nt = texts.length
      if (spent < room.left) return false
      room.cut = true
      return true
    }

    /** the degrees the box of a place leans by: one with a text, not merged (`slant.ts`) */
    const leans = (r: number, c: number): number => {
      const cell = this.rowCache.get(r)?.cells.get(c)
      const rot = cell && cell[1] !== '' ? leanOf(this.styles[cell[2]]) : 0
      return rot && !covered.has(key(r, c)) ? rot : 0
    }
    const sideAt = (r: number, c: number, side: Side): BorderLine | undefined => {
      const rr = r >= 0 && c >= 0 ? this.rowCache.get(r) : undefined
      const line = rr && lineOf(this.styles[styleAt(c, rr)], side)
      // (of a box that leans, only the bottom is on the edge of its place)
      return line && side !== 'borderBottom' && leans(r, c) ? undefined : line
    }
    const leaning: DrawItem[] = []
    /**
     * The box of a cell that leans by `rot` degrees: its fill, and its lines but the bottom one. The line between two
     * that lean the same way is one, of the right one of them.
     */
    const leaningBox = (r: number, c: number, css: CellCss, rot: number, y: number, w: number, h: number) => {
      const x = at(X(c), w)
      const by = leanBy(rot, h)
      const box: Seg[] = [{ k: 'M', x, y: y + h }, { k: 'L', x: x + by, y }, { k: 'L', x: x + by + w, y }, { k: 'L', x: x + w, y: y + h }, { k: 'Z' }]
      for (const it of this.fill(css, Math.min(x, x + by), y, w + Math.abs(by), h)) if (it.t === 'path') leaning.push({ ...it, d: box })
      const side = (mine: 'borderLeft' | 'borderRight', step: -1 | 1) => {
        const next = beside(this.colAxis, c, step)
        const same = next >= 0 && leans(r, next) === rot
        const own = lineOf(css, mine)
        if (same && step > 0) return undefined
        return same ? edgeBorder(lineOf(this.styles[styleAt(next, this.row(r))], FACING[mine]), own) : own
      }
      const slope = (line: BorderLine | undefined, from: number) => this.slope(borders, line, from, y + h, from + by, y)
      slope(side('borderLeft', -1), at(X(c)))
      slope(side('borderRight', 1), at(X(c) + w))
      this.edge(borders, lineOf(css, 'borderTop'), x + by, y, x + by + w, y)
    }
    const held = (r: number, c: number) => {
      const rr = this.rowCache.get(r)
      return !!rr?.cells.has(c) && !rr.made?.has(c)
    }
    /** what a place gives to the side it turns to the row or column `next`; nothing where its row is not read */
    const given = (r: number, c: number, side: Side, next: number): BorderLine | undefined => (r >= 0 && c >= 0 && this.rowCache.has(r) ? facingBorder(r, c, side, next, covered.get(key(r, c)), sideAt, held) : undefined)
    // the shown column (row) before and after one: a hidden one has no edge. Each is walked to once
    const walked = new Map<number, number>()
    const beside = (axis: SizeAxis, i: number, step: -1 | 1): number => {
      const k = i * 4 + (axis === this.rowAxis ? 0 : 2) + (step > 0 ? 1 : 0)
      let j = walked.get(k)
      if (j === undefined) {
        const max = axis === this.rowAxis ? MAX_ROWS : MAX_COL
        for (j = i + step; j >= 0 && j < max && axis.size(j) === 0; j += step);
        walked.set(k, j)
      }
      return j
    }
    /**
     * The line a place draws on its side `mine`, over (`down`) or beside the edge. The place across that edge takes part
     * where it is drawn in this block too. At the block's own edge (a page break, the end of the repeated rows) a cell
     * draws the border it has, as Excel prints it, but for one a conditional format's has the better of on the page; a
     * table's line, which gives way to a cell's, asks what stands there
     * on the page, and where nothing does, what the sheet has there: that line is then drawn from this side.
     */
    const lineAt = (own: BorderLine | undefined, r: number, c: number, mine: Side): BorderLine | undefined => {
      if (!own) return undefined
      const down = mine === 'borderTop' || mine === 'borderBottom'
      const step = mine === 'borderTop' || mine === 'borderLeft' ? -1 : 1
      const here = down ? r : c
      const next = beside(down ? this.rowAxis : this.colAxis, here, step)
      const inside = down ? next >= b.r0 && next <= b.r1 : next >= b.c0 && next <= b.c1
      const paper = inside ? next : mine === 'borderTop' ? near.above : mine === 'borderBottom' ? near.below : mine === 'borderLeft' ? near.left : near.right
      if (!inside && !own.weak && paper === undefined) return own
      const at = paper ?? next
      const other = down ? given(at, c, FACING[mine], here) : given(r, at, FACING[mine], here)
      if (!inside && !own.weak && !own.rule && !other?.rule) return own
      if (paper === undefined) return other && !other.weak ? other : own
      return sharedBorder(own, other, step > 0)
    }

    /** a border along an edge given in the sheet's x (the pen goes left to right all the same) */
    const edge = (line: BorderLine | undefined, x0: number, y0: number, x1: number, y1: number) => this.edge(borders, line, Math.min(at(x0), at(x1)), y0, Math.max(at(x0), at(x1)), y1)

    /** a link over the cells [r0, r1] × [c0, c1], as far as they are in the region */
    const linkOver = (link: CellLink, r0: number, c0: number, r1: number, c1: number) => {
      const x = X(Math.max(c0, b.c0))
      const y = Y(Math.max(r0, b.r0))
      const w = X(Math.min(c1, b.c1) + 1) - x
      const h = Y(Math.min(r1, b.r1) + 1) - y
      if (w <= 0 || h <= 0) return
      if (link.href !== undefined) {
        // (an address of its own only: a path beside the workbook leads nowhere from a PDF)
        const url = safeHref(link.href)
        if (url && /^(https?|mailto|tel):/i.test(url.trim())) links.push({ t: 'link', x: at(x, w), y, w, h, url })
        return
      }
      const to = link.goto && this.placeOf?.(link.goto)
      if (!to) return
      this.linksPages = true
      links.push({ t: 'link', x: at(x, w), y, w, h, url: '', dest: to })
    }
    /** the link of a cell's HYPERLINK formula (the file's own links are over their ranges, below) */
    const formulaLinkAt = async (r: number, c: number, x1: Merge) => {
      const k = key(r, c)
      // (a shared formula is asked for the word as it is written once, before it is written out for this cell: few have it)
      const written = this.d.formulas.get(k) ?? (this.d.sharedExpanded ? undefined : this.d.shared.get(this.d.depOf.get(k) ?? -1)?.text)
      if (!written || !/HYPERLINK\s*\(/i.test(written)) return
      const formula = formulaAt(this.d, k)
      if (!formula) return
      const [link] = await linksAt(this.wb, this.sheet, this.d, r, c, stripFunctionPrefixes(formula), undefined, true)
      if (link?.from === 'formula') linkOver(link, x1.r0, x1.c0, x1.r1, x1.c1)
    }
    if (this.links.size) {
      for (const range of (this.linkIndex ??= new MergeIndex([...this.links.keys()])).over(b.r0, b.r1)) {
        if (range.c1 < b.c0 || range.c0 > b.c1) continue
        if (links.length >= room.left) {
          room.cut = true
          break
        }
        // (a link on a cell of a merged one is on the whole of it)
        let { r0, c0, r1, c1 } = range
        for (const m of anchors) if (m.r0 <= range.r1 && m.r1 >= range.r0 && m.c0 <= range.c1 && m.c1 >= range.c0) (r0 = Math.min(r0, m.r0)), (c0 = Math.min(c0, m.c0)), (r1 = Math.max(r1, m.r1)), (c1 = Math.max(c1, m.c1))
        linkOver(this.links.get(range)!, r0, c0, r1, c1)
      }
    }

    // merged cells: their first cell's fill and text over the whole of them, borders around them
    for (const m of anchors) {
      if (over()) break
      const row = this.row(m.r0)
      const cell = row.cells.get(m.c0)
      const si = styleAt(m.c0, row)
      const css = this.styles[si] ?? {}
      const x = X(m.c0)
      const y = Y(m.r0)
      const w = X(m.c1 + 1) - x
      const h = Y(m.r1 + 1) - y
      if (w <= 0 || h <= 0) continue
      const left = at(x, w)
      fills.push(...this.fill(css, left, y, w, h))
      const inset = await this.decorate(texts, key(m.r0, m.c0), css, left, y, w, h)
      texts.push(...this.checkbox(cell, css, left + inset, y, w - inset, h))
      if (cell && (cell[1] !== '' || cell[7])) texts.push(...(await this.cellText(cell, css, left + inset, y, w - inset, h, null)).items)
      await formulaLinkAt(m.r0, m.c0, m)
      // the edges of a merged cell: each place along an edge gives its own border, the first cell's stands in for the others
      const sideOf = (r: number, c: number, side: Side) => givenBorder(r, c, side, m, sideAt, held)
      for (const c of this.colAxis.shown(Math.max(m.c0, b.c0 - 1), Math.min(m.c1, b.c1 + 1))) {
        edge(lineAt(sideOf(m.r0, c, 'borderTop'), m.r0, c, 'borderTop'), X(c), y, X(c + 1), y)
        edge(lineAt(sideOf(m.r1, c, 'borderBottom'), m.r1, c, 'borderBottom'), X(c), y + h, X(c + 1), y + h)
      }
      for (const r of this.rowAxis.shown(Math.max(m.r0, b.r0), Math.min(m.r1, b.r1))) {
        edge(lineAt(sideOf(r, m.c0, 'borderLeft'), r, m.c0, 'borderLeft'), x, Y(r), x, Y(r + 1))
        edge(lineAt(sideOf(r, m.c1, 'borderRight'), r, m.c1, 'borderRight'), x + w, Y(r), x + w, Y(r + 1))
      }
      borders.push(...this.diagonals(css, left, y, w, h))
    }

    rows: for (const r of this.rowAxis.shown(b.r0, b.r1)) {
      const row = this.row(r)
      const y = Y(r)
      const h = this.rowAxis.size(r)
      for (const c of this.colAxis.shown(b.c0, b.c1)) {
        if (over()) break rows
        if (covered.has(key(r, c))) continue
        const si = styleAt(c, row)
        const css = this.styles[si]
        if (!css) continue
        const x = X(c)
        const w = this.colAxis.size(c)
        // (one that leans is drawn with the texts below: one beside the region may lean into it)
        if (leans(r, c)) {
          edge(lineAt(lineOf(css, 'borderBottom'), r, c, 'borderBottom'), x, y + h, x + w, y + h)
          continue
        }
        fills.push(...this.fill(css, at(x, w), y, w, h))
        await this.decorate(texts, key(r, c), css, at(x, w), y, w, h)
        texts.push(...this.checkbox(row.cells.get(c), css, at(x, w), y, w, h))
        edge(lineAt(lineOf(css, 'borderTop'), r, c, 'borderTop'), x, y, x + w, y)
        edge(lineAt(lineOf(css, 'borderBottom'), r, c, 'borderBottom'), x, y + h, x + w, y + h)
        edge(lineAt(lineOf(css, 'borderLeft'), r, c, 'borderLeft'), x, y, x, y + h)
        edge(lineAt(lineOf(css, 'borderRight'), r, c, 'borderRight'), x + w, y, x + w, y + h)
        borders.push(...this.diagonals(css, at(x, w), y, w, h))
      }
      // the row's text: its cells in the region, and those beside it that run over it
      // (the region's own cells always, those beside it within `spill`: repeated columns may lie outside the print area)
      const lo = Math.min(b.c0, Math.max(spill[0], b.c0 - SPILL_COLS))
      const hi = Math.max(b.c1, Math.min(spill[1], b.c1 + SPILL_COLS))
      const filled = row.filled.filter((c) => c >= lo && c <= hi && !covered.has(key(r, c)))
      const merged = filled.length ? mergedSpans(this.mergesOver(r, r)) : []
      for (let k = 0; k < filled.length; k++) {
        if (over()) break rows
        const c = filled[k]
        const cell = row.cells.get(c)!
        const w = this.colAxis.size(c)
        if (w <= 0) continue
        const css = this.styles[cell[2]] ?? {}
        // the empty cells around it it may run over, within `spill` (`cell` is not under a merged one: there is room)
        const room = textRoom(c, row.filled, merged)!
        const left = Math.max(lo, room.left)
        const right = Math.min(hi, room.right)
        const own = c >= b.c0 && c <= b.c1
        if (own && !cell[6]) await formulaLinkAt(r, c, { r0: r, c0: c, r1: r, c1: c })
        const rot = leans(r, c)
        if (rot) {
          const x = at(X(c), w)
          const by = leanBy(rot, h)
          if (!own && (Math.max(x, x + by) + w <= 0 || Math.min(x, x + by) >= X(b.c1 + 1))) continue
          leaningBox(r, c, css, rot, y, w, h)
          await this.decorate(texts, key(r, c), css, x, y, w, h)
          texts.push(...(await this.cellText(cell, css, x, y, w, h, null, undefined, undefined, rot)).items)
          if (grid) {
            let set = hiddenLines.get(r)
            if (!set) hiddenLines.set(r, (set = new Set()))
            const from = at(Math.min(x, x + by), w + Math.abs(by))
            for (const cc of crossedColumns(lo - 1, hi + 1, from, from + w + Math.abs(by), X)) set.add(cc)
          }
          continue
        }
        // a cell off the region matters only when its text can reach it
        if (!own && (c < b.c0 ? right < b.c0 : left > b.c1)) continue
        // (tilted text runs on over the cells to the right, but not over one with a fill: the grid draws it after)
        const covers = (): [number, number][] => {
          let cols = filledAt.get(r)
          if (!cols) {
            cols = []
            for (const cc of this.colAxis.shown(b.c0, b.c1)) if (this.styles[row.cells.get(cc)?.[2] ?? -1]?.background !== undefined && !covered.has(key(r, cc))) cols.push(cc)
            filledAt.set(r, cols)
          }
          return cols.filter((cc) => cc > c).map((cc) => {
            const size = X(cc + 1) - X(cc)
            return [at(X(cc), size), at(X(cc), size) + size]
          })
        }
        // centred across the selection: over this cell and the empty ones after it set the same way
        // (and one repeated over them: "Fill")
        // (text beside an icon stays in the room the icon leaves)
        const inset = own ? this.inset(key(r, c)) : 0
        const place = textPlace(c, css, cell[3], inset ? undefined : { left, right }, (cc) => this.styles[styleAt(cc, row)])
        const span = place.across ? X(place.end + 1) - X(c) : undefined
        // (the box of the text, and the room it may run over: a text centred across starts at the left of all of them)
        const room0 = at(X(left), X(right + 1) - X(left))
        const { items, reach } = await this.cellText(cell, css, at(X(c), Math.max(w, span ?? w)) + inset, y, w - inset, h, inset ? null : { x0: room0, x1: room0 + X(right + 1) - X(left) }, covers, span)
        texts.push(...items)
        if (grid && reach) {
          let set = hiddenLines.get(r)
          if (!set) hiddenLines.set(r, (set = new Set()))
          const from = at(reach[0], reach[1] - reach[0])
          for (const cc of crossedColumns(left, right, from, from + reach[1] - reach[0], X)) set.add(cc)
        }
      }
    }

    // (a page cut at the room it has draws no gridlines: the cells they would run along are not drawn)
    if (grid && !room.cut) {
      const stroke: StrokeStyle = { paint: { t: 'color', color: this.setup.blackAndWhite ? BLACK : GRID }, width: 0.75 }
      const seg = (x0: number, y0: number, x1: number, y1: number) => lines.push({ t: 'path', d: [{ k: 'M', x: at(x0), y: y0 }, { k: 'L', x: at(x1), y: y1 }], stroke })
      // a gridline is drawn in as few pieces as it has runs: the pieces that meet end to end (the cells of a column
      // along it, as far as no merged cell or text running over it breaks it) are one line, not one a cell
      const down = new Map<number, [number, number]>()
      const across = new Map<number, [number, number]>()
      const extend = (open: Map<number, [number, number]>, at: number, from: number, to: number, vertical: boolean) => {
        const run = open.get(at)
        if (run && Math.abs(run[1] - from) < 1e-6) run[1] = to
        else {
          if (run) vertical ? seg(at, run[0], at, run[1]) : seg(run[0], at, run[1], at)
          open.set(at, [from, to])
        }
      }
      const inMerge = (r: number, c: number) => covered.get(key(r, c))
      for (const r of this.rowAxis.shown(b.r0, b.r1)) {
        const y = Y(r)
        const h = this.rowAxis.size(r)
        const hidden = hiddenLines.get(r)
        for (const c of this.colAxis.shown(b.c0, b.c1 + 1)) {
          if (c > b.c1 && c !== b.c1 + 1) continue
          // the line left of column c: not inside a merged cell, nor under text running over it
          const m = inMerge(r, c)
          if (m && m.c0 < c) continue
          if (hidden?.has(c)) continue
          extend(down, X(c), y, y + h, true)
        }
        if (b.c1 + 1 < MAX_COL && this.colAxis.size(b.c1 + 1) === 0) extend(down, X(b.c1 + 1), y, y + h, true)
      }
      for (const c of this.colAxis.shown(b.c0, b.c1)) {
        const x = X(c)
        const w = this.colAxis.size(c)
        for (let r = b.r0; r <= b.r1 + 1; r++) {
          if (r <= b.r1 && this.rowAxis.size(r) === 0) continue
          const m = r <= b.r1 ? inMerge(r, c) : undefined
          if (m && m.r0 < r) continue
          extend(across, Y(r), x, x + w, false)
        }
      }
      for (const [at, run] of down) seg(at, run[0], at, run[1])
      for (const [at, run] of across) seg(run[0], at, run[1], at)
    }
    // sparklines, over the fills and gridlines and under any text of their cells
    const sparks: DrawItem[] = []
    for (const r of this.sparks.size ? this.rowAxis.shown(b.r0, b.r1) : []) {
      for (const s of this.sparks.get(r) ?? []) {
        if (s.c < b.c0 || s.c > b.c1 || !this.colAxis.size(s.c) || sparks.length >= room.left - spent) continue
        const m = this.mergesOver(r, r).find((m) => m.c0 <= s.c && m.c1 >= s.c)
        // (of a merged cell, the sparkline is its first cell's, as on screen)
        if (m && (m.r0 !== r || m.c0 !== s.c)) continue
        const w = (m ? X(m.c1 + 1) : X(s.c + 1)) - X(s.c)
        sparks.push(...this.sparkline(s, at(X(s.c), w), Y(r), w, (m ? Y(m.r1 + 1) : Y(r + 1)) - Y(r)))
      }
    }
    room.left -= spent + links.length + sparks.length
    return [...fills, ...leaning, ...lines, ...sparks, ...texts, ...borders, ...links]
  }

  private sparkline(s: Sparkline, x: number, y: number, w: number, h: number): DrawItem[] {
    const paint = (color: string): Paint => ({ t: 'color', color: this.setup.blackAndWhite ? BLACK : (parseColor(color) ?? BLACK) })
    return sparklineShapes(s, this.sparkStyles[s.s], w, h).map((p): DrawItem =>
      p.t === 'rect'
        ? { t: 'path', d: rectPath(x + p.x, y + p.y, p.w, p.h), fill: paint(p.color) }
        : { t: 'path', d: p.points.map(([px, py], i) => ({ k: i ? 'L' : 'M', x: x + px, y: y + py })), stroke: { paint: paint(p.color), width: p.width, join: 'round' } },
    )
  }

  /** the room the icon of a cell takes from its text */
  private inset(key: number): number {
    const look = this.looks.get(key)
    return look?.icon && !look.hide && !this.setup.blackAndWhite ? ICON_DRAWN + 2 : 0
  }

  /** draws the bar and the icon of the cell into `out` (before its text); returns the room the icon takes */
  private async decorate(out: DrawItem[], key: number, css: CellCss, x: number, y: number, w: number, h: number): Promise<number> {
    const look = this.looks.get(key)
    if (look && !this.setup.blackAndWhite) out.push(...(await condItems(look, css, x, y, w, h, this.opts.fonts)))
    return this.inset(key)
  }

  private fill(css: CellCss, x: number, y: number, w: number, h: number): DrawItem[] {
    const bg = css.background
    if (typeof bg !== 'string' || this.setup.blackAndWhite) return []
    const d = rectPath(x, y, w, h)
    const c = parseColor(bg)
    if (c) return [{ t: 'path', d, fill: { t: 'color', color: c } }]
    const g = /gradient/i.test(bg) ? gradient(bg, { x, y, w, h }) : null
    return g ? [{ t: 'path', d, fill: g }] : []
  }

  /** a border along an edge, as Excel draws it: on the gridline, its corners joined */
  private edge(out: DrawItem[], b: BorderLine | undefined, x0: number, y0: number, x1: number, y1: number) {
    if (!b) return
    const horiz = y0 === y1
    const paint = { t: 'color' as const, color: this.setup.blackAndWhite ? BLACK : (parseColor(b.color) ?? BLACK) }
    if (b.style === 'double') {
      // two lines a line apart
      for (const off of [-1, 1]) {
        const dx = horiz ? 0 : off
        const dy = horiz ? off : 0
        out.push({ t: 'path', d: [{ k: 'M', x: x0 + dx - (horiz ? 1 : 0), y: y0 + dy - (horiz ? 0 : 1) }, { k: 'L', x: x1 + dx + (horiz ? 1 : 0), y: y1 + dy + (horiz ? 0 : 1) }], stroke: { paint, width: 1 } })
      }
      return
    }
    const ext = b.style === 'solid' ? b.w / 2 : 0
    const stroke: StrokeStyle = { paint, width: b.w }
    if (b.style === 'dashed') stroke.dash = [3 * b.w, b.w]
    else if (b.style === 'dotted') stroke.dash = [b.w, b.w]
    out.push({ t: 'path', d: [{ k: 'M', x: x0 - (horiz ? ext : 0), y: y0 - (horiz ? 0 : ext) }, { k: 'L', x: x1 + (horiz ? ext : 0), y: y1 + (horiz ? 0 : ext) }], stroke })
  }

  /** a side of a box that leans, from its foot (x0, y0) to its top */
  private slope(out: DrawItem[], b: BorderLine | undefined, x0: number, y0: number, x1: number, y1: number) {
    if (!b) return
    const paint = { t: 'color' as const, color: this.setup.blackAndWhite ? BLACK : (parseColor(b.color) ?? BLACK) }
    const line = (dx: number, stroke: StrokeStyle) => out.push({ t: 'path', d: [{ k: 'M', x: x0 + dx, y: y0 }, { k: 'L', x: x1 + dx, y: y1 }], stroke })
    // (two lines a line apart, along the slant)
    if (b.style === 'double') for (const off of [-1, 1]) line((off * Math.hypot(x1 - x0, y1 - y0)) / Math.abs(y1 - y0), { paint, width: 1 })
    else line(0, { paint, width: b.w, ...(b.style === 'dashed' ? { dash: [3 * b.w, b.w] } : b.style === 'dotted' ? { dash: [b.w, b.w] } : {}) })
  }

  /** the diagonal lines of a cell (styles.ts writes them as gradients with a hard stripe) */
  private diagonals(css: CellCss, x: number, y: number, w: number, h: number): DrawItem[] {
    const img = css.backgroundImage
    if (typeof img !== 'string') return []
    const out: DrawItem[] = []
    for (const m of img.matchAll(/linear-gradient\(to (bottom|top) right, transparent calc\(50% - ([\d.]+)px\), ([^ ,]+) calc/g)) {
      const color = this.setup.blackAndWhite ? BLACK : (parseColor(m[3]) ?? BLACK)
      const lw = Number(m[2]) * 2
      // "to bottom right": the line from the bottom left corner to the top right one
      const up = m[1] === 'bottom'
      out.push({ t: 'path', d: [{ k: 'M', x, y: up ? y + h : y }, { k: 'L', x: x + w, y: up ? y : y + h }], stroke: { paint: { t: 'color', color }, width: Math.max(0.5, lw) } })
    }
    return out
  }

  // ------------------------------------------------------------------------------------------ text

  private missing(font: string) {
    const name = font.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
    if (this.missed.has(name)) return
    this.missed.add(name)
    this.warn(`No font file for ${name}: its text is set in Helvetica`)
  }

  /** the font of a cell's text, or of a part of it with its own (rich text) */
  private runStyle(css: CellCss, color: string | undefined, run?: TextRun, factor = 1): RunStyle {
    const own = run?.own
    const deco = String(css.textDecoration ?? '')
    const size = (own && run?.sz ? (run.sz * 4) / 3 : fontPx(css.fontSize, this.basePx)) * factor
    const family = (own && run?.font ? cssFont(run.font) : undefined) ?? (css.fontFamily as string | undefined) ?? (this.base.fontFamily as string | undefined) ?? 'sans-serif'
    const ink = this.setup.blackAndWhite ? BLACK : (parseColor((own && run?.color) || color || (css.color as string | undefined) || (this.base.color as string | undefined)) ?? BLACK)
    const bold = own ? !!run?.b : Number(css.fontWeight ?? 400) >= 600
    const italic = own ? !!run?.i : css.fontStyle === 'italic'
    const underline = own ? !!run?.u : deco.includes('underline')
    const strike = own ? !!run?.strike : deco.includes('line-through')
    const va = own ? run?.va : undefined
    return {
      font: family,
      size,
      color: ink,
      ...(bold ? { bold: true } : {}),
      ...(italic ? { italic: true } : {}),
      ...(underline ? { underline: true } : {}),
      ...(strike ? { strike: true } : {}),
      ...(va ? { baseline: va === 'superscript' ? 30 : -15 } : {}),
    }
  }

  /** the box of a checkbox cell, aligned as the grid aligns it; nothing for any other cell */
  private checkbox(cell: CellOut | undefined, css: CellCss, x: number, y: number, w: number, h: number): DrawItem[] {
    const on = cell && boxState(css, cell[3], cell[1], cell[6])
    if (on === undefined) return []
    const size = Math.min(fontPx(css.fontSize, this.basePx) * 1.1, w, h)
    const bx = css.textAlign === 'left' ? x + PAD_X : css.textAlign === 'right' ? x + w - PAD_X - size : x + (w - size) / 2
    const by = css.alignItems === 'flex-start' ? y + 1 : css.alignItems === 'center' ? y + (h - size) / 2 : y + h - PAD_B - size
    const color = this.runStyle(css, cell![4]).color!
    const stroke = (width: number): StrokeStyle => ({ paint: { t: 'color', color }, width })
    const u = size / 16
    const tick: DrawItem = { t: 'path', d: [{ k: 'M', x: bx + 4 * u, y: by + 8.5 * u }, { k: 'L', x: bx + 6.7 * u, y: by + 11.2 * u }, { k: 'L', x: bx + 12 * u, y: by + 5.3 * u }], stroke: stroke(2 * u) }
    return [{ t: 'path', d: rectPath(bx + u, by + u, size - 2 * u, size - 2 * u), stroke: stroke(1.5 * u) }, ...(on ? [tick] : [])]
  }

  private width(text: string, style: RunStyle): Promise<number> {
    return textLine(this.opts.fonts, text, style, { onMissing: (f) => this.missing(f) }).then((t) => t.width)
  }

  /** the width of a number: the sum of its characters', each measured once in a font (they are not kerned) */
  private async numberWidth(text: string, style: RunStyle): Promise<(s: string) => number> {
    const font = `${style.font}|${style.size}|${style.bold ? 'b' : ''}${style.italic ? 'i' : ''}`
    let table = this.charWidths.get(font)
    if (!table) this.charWidths.set(font, (table = new Map()))
    for (const ch of new Set(`${text}0123456789.-+E#${this.opts.signs?.decimal ?? ''}`)) if (!table.has(ch)) table.set(ch, await this.width(ch, style))
    return (s) => [...s].reduce((w, ch) => w + table.get(ch)!, 0)
  }

  /** a number as its cell shows it, by the rule of the grid (`fit.ts`); a turned one has the height of its row */
  private async fitted(cell: CellOut, css: CellCss, w: number, h: number): Promise<Fitted> {
    const [, raw, si, , color] = cell
    const rot = Number(css.textRotate ?? 0)
    const style = this.runStyle(css, color)
    const line = style.size * LINE
    const room = numberRoom(w - indentOf(css), h, rot, line, tiltsOut(css), this.wb.styles.digit)
    const general = isGeneral(this.formats[si])
    const decimal = this.opts.signs?.decimal
    if (rot === 255) return fitNumber(raw, room, room, (s) => s.length * line, general, undefined, decimal)
    const size = await this.numberWidth(raw, style)
    if (rot) return fitNumber(raw, room, room, size, general, undefined, decimal)
    const base = this.runStyle({}, undefined)
    return fitNumber(raw, room, w - indentOf(css) - NUMBER_PAD, size, general, (await this.numberWidth('0', base))('0'), decimal, this.wb.styles.digit)
  }

  /**
   * A cell's text in its box (x, y, w, h): aligned, wrapped, shrunk or turned as its format says, clipped to the cell,
   * or to the empty cells around it it may run over (`run`): then `reach` is how far it goes.
   */
  private async cellText(cell: CellOut, css: CellCss, x: number, y: number, w: number, h: number, run: { x0: number; x1: number } | null, covers?: () => [number, number][], span?: number, lean?: number): Promise<{ items: DrawItem[]; reach?: [number, number] }> {
    const [, raw, , kind, color] = cell
    // (a format of nothing but a fill, `**`, has no text and still shows)
    if (!raw && !cell[7]?.[1].trim()) return { items: [] }
    // (drawn with the fills and borders: see `checkbox`)
    if (boxState(css, kind, raw, cell[6]) !== undefined) return { items: [] }
    const style = this.runStyle(css, color)
    const padL = css.paddingLeft !== undefined ? fontPx(css.paddingLeft, PAD_X) : PAD_X
    const padR = css.paddingRight !== undefined ? fontPx(css.paddingRight, PAD_X) : PAD_X
    const inner = this.innerWidth(css, w)
    // (a number shrunk to its cell is shown whole)
    const { text, squeeze = 1 } = kind === 1 && raw && (css.textRotate || !css.shrinkToFit) ? await this.fitted(cell, css, w, h) : { text: raw }
    const align = cellAlign(css, kind, raw)
    const valign = css.alignItems === 'flex-start' ? 'top' : css.alignItems === 'center' ? 'center' : 'bottom'
    const wrap = css.whiteSpace === 'pre-wrap'
    const rot = Number(css.textRotate ?? 0)
    const onMissing = (f: string) => this.missing(f)
    // (a distributed text of one word is centred)
    const lineAlign: ParaSpec['align'] = align === 'right' ? 'right' : align === 'center' || (css.distributed && !/\s/.test(text)) ? 'center' : align === 'justify' && wrap ? 'justify' : 'left'
    const paras = (factor: number, a: ParaSpec['align'], stacked = false) => this.paragraphs(cell, css, text, factor, a, wrap, stacked)
    const clipped = (items: DrawItem[], cx0: number, cx1: number): DrawItem => ({ t: 'group', clip: rectPath(cx0, y, Math.max(0, cx1 - cx0), h), items })
    const top = (height: number) => (valign === 'top' ? 0 : valign === 'center' ? (h - PAD_B - height) / 2 : h - PAD_B - height)

    if (rot === 255) {
      // stacked: a character a line, the lines aligned in the cell
      const out = await layoutParagraphs(this.opts.fonts, paras(1, lineAlign === 'justify' ? 'left' : lineAlign, true), inner, { wrap: false, onMissing })
      return { items: [clipped([{ t: 'group', transform: translate(x + padL, y + top(out.height)), items: out.items }], x, x + w)] }
    }
    if (rot) {
      // turned text: its line's box turned counter-clockwise by `rot` (y down: x' = x cos + y sin, y' = -x sin + y cos), aligned in the cell
      const out = await layoutParagraphs(this.opts.fonts, paras(1, 'left'), 1e6, { wrap: false, onMissing })
      const a = (rot * Math.PI) / 180
      const cos = Math.cos(a)
      const sin = Math.sin(a)
      if (lean) {
        // (in a box that leans with it: along its bottom edge and its slant, up to the top of the row)
        const { x: mid, up } = leanText(lean, w, h, out.width, out.height, align === 'right' || align === 'center' ? align : 'left', valign, padL, padR)
        const turn: Matrix = [cos, -sin, sin, cos, x + mid - (out.width * cos + out.height * sin) / 2, y + h - up + (out.width * sin - out.height * cos) / 2]
        return { items: [{ t: 'group', clip: rectPath(x - 4000, y, w + 8000, h), items: [{ t: 'group', transform: turn, items: out.items }] }] }
      }
      const pts = [
        [0, 0],
        [out.width, 0],
        [0, out.height],
        [out.width, out.height],
      ].map(([px, py]) => [px * cos + py * sin, -px * sin + py * cos])
      const minX = Math.min(...pts.map((p) => p[0]))
      const minY = Math.min(...pts.map((p) => p[1]))
      const bw = Math.max(...pts.map((p) => p[0])) - minX
      const bh = Math.max(...pts.map((p) => p[1])) - minY
      const bx = align === 'right' ? w - padR - bw : align === 'center' ? (w - bw) / 2 : padL
      const m: Matrix = [cos, -sin, sin, cos, x + bx - minX, y + top(bh) - minY]
      // tilted text runs out to the right, over the cells beside it, not up or down: as the grid does for a text that is
      // not wrapped and starts at the left (its clip is 4,000 px wider than the cell). The cells with a fill that come
      // after it in the grid's order paint over it: it is not drawn there.
      const tilt = Math.abs(rot) < 90 && (align === 'left' || align === 'justify') && !wrap
      const turned: DrawItem = { t: 'group', transform: m, items: out.items }
      if (!tilt) return { items: [clipped([turned], x, x + w)] }
      const clip: Seg[] = []
      let from = x
      for (const [a, z] of covers?.() ?? []) {
        if (a > from) clip.push(...rectPath(from, y, a - from, h))
        from = Math.max(from, z)
      }
      clip.push(...rectPath(from, y, x + w + 4000 - from, h))
      return { items: [{ t: 'group', clip, items: [turned] }] }
    }
    const fill = cell[7]
    const line = fill && text === raw ? await this.width(raw, style) : Infinity
    if (fill && line <= inner + 0.5) {
      // the number format fills the width between two parts of the text: one at each edge (a currency sign, its number)
      const part = async (t: string, at: number): Promise<DrawItem> => {
        const p = await layoutParagraphs(this.opts.fonts, this.paragraphs(cell, css, t, 1, 'left', false), 1e6, { wrap: false, onMissing })
        return { t: 'group', transform: translate(x + padL + at, y + top(p.height)), items: p.items }
      }
      const [at, ch] = fill
      const one = ch.trim() ? await this.width(ch, style) : 0
      const n = one > 0 ? Math.min(1000, Math.floor(Math.max(0, inner - line) / one + 1e-6)) : 0
      const start = raw.slice(0, at) + ch.repeat(n)
      const end = raw.slice(at)
      // (in a right-to-left cell the first part is at the right, as the grid's flex box has it)
      const rtl = readsRtl(css, cell[3], raw)
      const items = start ? [await part(start, rtl ? inner - (await this.width(start, style)) : 0)] : []
      if (end) items.push(await part(end, rtl ? 0 : inner - (await this.width(end, style))))
      return { items: [clipped(items, x, x + w)] }
    }
    if (wrap && squeeze === 1) {
      const specs = paras(1, lineAlign)
      if (css.distributed) for (const p of specs) p.distribute = true
      const laid = await layoutParagraphs(this.opts.fonts, specs, inner, { wrap: true, onMissing })
      const lines = laid.lines!
      // (vertical Justify and Distributed: the lines go over the whole height of the cell, as the grid does)
      const pitch = css.valignSpread && lines.length ? spreadPitch(h - PAD_B, lines[0].bottom - lines[0].top, lines.length) : undefined
      if (pitch !== undefined) {
        const items = lines.map((l, i): DrawItem => ({ t: 'group', transform: translate(x + padL, y + i * (pitch - (l.bottom - l.top))), items: laid.items.slice(l.start, l.end) }))
        return { items: [clipped(items, x, x + w)] }
      }
      return { items: [clipped([{ t: 'group', transform: translate(x + padL, y + top(laid.height)), items: laid.items }], x, x + w)] }
    }
    // one line, not wrapped: as wide as its text, placed in the cell as aligned
    let factor = 1
    let laid = await layoutParagraphs(this.opts.fonts, paras(1, 'left'), 1e6, { wrap: false, onMissing })
    // ("Fill": the text again and again, over the cell or the empty ones set the same way, and never past them)
    if (isFill(css) && squeeze === 1) {
      const room = (span ?? w) - padL - padR
      const once = paras(1, 'left')
      // (a copy is as wide as the text with the spaces that end it, as the views measure it: a line's width leaves those
      // out, so two copies are laid out and the first taken off)
      const two = once.map((p) => ({ ...p, runs: [...p.runs, ...p.runs] }))
      const unit = (await layoutParagraphs(this.opts.fonts, two, 1e6, { wrap: false, onMissing })).width - laid.width
      const times = fillTimes(unit, room)
      if (times > 1) {
        for (const p of once) p.runs = Array.from({ length: times }, () => p.runs).flat()
        laid = await layoutParagraphs(this.opts.fonts, once, 1e6, { wrap: false, onMissing })
      }
      const placed: DrawItem = { t: 'group', transform: translate(x + padL, y + top(laid.height)), items: laid.items }
      const end = x + Math.max(w, span ?? w)
      return { items: [clipped([placed], x, end)], reach: end > x + w ? [x + padL, Math.min(end, x + padL + laid.width)] : undefined }
    }
    const shrunk = !!css.shrinkToFit && laid.width > inner && inner > 0
    if (shrunk) {
      factor = shrinkBy(laid.width, inner)
      laid = await layoutParagraphs(this.opts.fonts, paras(factor, 'left'), 1e6, { wrap: false, onMissing })
    }
    const tw = laid.width * squeeze
    const lx = textStart(span !== undefined ? 'center' : align, span ?? w, tw, padL, padR)
    const placed: DrawItem = { t: 'group', transform: [squeeze, 0, 0, 1, x + lx, y + top(laid.height)], items: laid.items }
    // text wider than its cell runs over the empty cells beside it (not a number, which shows ### instead)
    if ((tw > inner + 0.5 || (span ?? w) > w) && run && kind !== 1 && !shrunk) return { items: [clipped([placed], run.x0, run.x1)], reach: [Math.max(run.x0, x + lx), Math.min(run.x1, x + lx + tw)] }
    return { items: [clipped([placed], x, x + w)] }
  }

  /**
   * A cell's text (`text`: as shown) as paragraphs, its sizes times `factor`; `stacked`: a character a line. A line
   * break starts one in a cell that wraps; one that does not shows its text on one line.
   */
  private paragraphs(cell: CellOut, css: CellCss, text: string, factor: number, a: ParaSpec['align'], wrap: boolean, stacked = false): ParaSpec[] {
    const [, raw, , , color, runs] = cell
    const size = this.runStyle(css, color).size * factor
    const parts = runs && text === raw ? runs.map((r) => ({ text: r.t, style: this.runStyle(css, color, r, factor) })) : [{ text, style: this.runStyle(css, color, undefined, factor) }]
    const out: ParaSpec[] = []
    let cur: ParaSpec['runs'] = []
    const rtl = readsRtl(css, cell[3], raw)
    const para = (): ParaSpec => ({ runs: cur, align: a, marL: 0, indent: 0, lineMult: LINE, before: 0, after: 0, emptySize: size, ...(rtl ? { rtl } : {}) })
    for (const p of parts) {
      const t = wrap ? p.text : oneLine(p.text)
      const pieces = stacked ? [...t].flatMap((ch, i, all) => (i < all.length - 1 ? [ch, '\n'] : [ch])) : t.split(/(\r\n|\n|\r)/)
      for (const piece of pieces) {
        if (/^(\r\n|\n|\r)$/.test(piece)) {
          out.push(para())
          cur = []
        } else if (piece) cur.push({ text: piece, style: p.style })
      }
    }
    out.push(para())
    return out
  }

  // ------------------------------------------------------------------------------------------ header and footer

  private async headerFooter(num: PageNumbers, pw: number, ph: number): Promise<DrawItem[]> {
    const { setup, scale: s, name } = this.plan
    const set = hfFor(setup, num.nth, num.number)
    const out: DrawItem[] = []
    const m = setup.margins
    const left = setup.alignHf ? m.left : m.header
    const right = pw - (setup.alignHf ? m.right : m.header)
    const factor = setup.scaleHf ? s : 1
    const date = this.opts.date ?? new Date()
    const locale = this.opts.locale ?? 'en-US'
    const timeZone = this.opts.timeZone
    const field = (r: HfRun): string => {
      switch (r.field) {
        case 'page':
          return String(num.number + (r.add ?? 0))
        case 'pages':
          this.usedTotal = true
          return String(num.total)
        case 'date':
          return safe(() => new Intl.DateTimeFormat(locale, { timeZone }).format(date), date.toISOString().slice(0, 10))
        case 'time':
          return safe(() => new Intl.DateTimeFormat(locale, { hour: 'numeric', minute: '2-digit', timeZone }).format(date), date.toISOString().slice(11, 16))
        case 'sheet':
          return name
        case 'file':
          return this.opts.file ?? ''
        default:
          return r.field === 'path' ? '' : r.text
      }
    }
    const basePt = fontPx(this.base.fontSize, this.basePx) * 0.75
    const draw = async (text: string | undefined, footer: boolean) => {
      if (!text) return
      let known = this.hf.get(text)
      if (!known) {
        // (a part is cut to `MAX_HF_CHARS`: the text is laid out on every page, and Excel's own limit is 255)
        const parts = parseHeaderFooter(text)
        if (limitHeaderFooter(parts, MAX_HF_CHARS) && !this.hfCut) {
          this.hfCut = true
          this.warn(`A header or footer longer than ${MAX_HF_CHARS} characters is cut`)
        }
        this.hf.set(text, (known = { parts, laid: new Map() }))
      }
      for (const side of ['left', 'center', 'right'] as const) {
        const runs = known.parts[side]
        if (!runs.length) continue
        // a part that no page's number is in is laid out once for all the pages
        const same = !runs.some((r) => r.field === 'page' || r.field === 'pages')
        const kept = same ? known.laid.get(`${footer}${side}`) : undefined
        let laid = kept
        if (!laid) {
          const paras: ParaSpec[] = []
          let cur: ParaSpec['runs'] = []
          let size = basePt * (4 / 3) * factor
          const para = (): ParaSpec => ({ runs: cur, align: side, marL: 0, indent: 0, lineMult: LINE, before: 0, after: 0, emptySize: size })
          for (const r of runs) {
            const st: RunStyle = {
              font: (r.font ? cssFont(r.font) : undefined) ?? (this.base.fontFamily as string | undefined) ?? 'sans-serif',
              size: (r.size ?? basePt) * (4 / 3) * factor,
              color: this.setup.blackAndWhite ? BLACK : (parseColor(r.color) ?? BLACK),
              ...(r.bold ? { bold: true } : {}),
              ...(r.italic ? { italic: true } : {}),
              ...(r.underline ? { underline: true } : {}),
              ...(r.strike ? { strike: true } : {}),
              ...(r.va ? { baseline: r.va === 'superscript' ? 30 : -15 } : {}),
            }
            size = st.size
            const t = r.field ? field(r) : r.text
            for (const piece of t.split(/(\r\n|\n|\r)/)) {
              if (/^(\r\n|\n|\r)$/.test(piece)) {
                paras.push(para())
                cur = []
              } else if (piece) cur.push({ text: piece, style: st })
            }
          }
          paras.push(para())
          laid = await layoutParagraphs(this.opts.fonts, paras, Math.max(1, right - left), { wrap: true, onMissing: (f) => this.missing(f) })
          if (same) known.laid.set(`${footer}${side}`, laid)
        }
        const y = footer ? ph - m.footer - laid.height : m.header
        out.push({ t: 'group', transform: translate(left, y), items: laid.items })
      }
    }
    await draw(set.header, false)
    await draw(set.footer, true)
    return out
  }

  // ------------------------------------------------------------------------------------------ pictures and charts

  /** where a picture or chart is on the sheet, px */
  private drawingBox(dr: SheetDrawing): { x: number; y: number; w: number; h: number } | undefined {
    if (dr.noPrint || collapsed(dr, (r) => this.rowAxis.size(r), (c) => this.colAxis.size(c))) return undefined
    let x: number
    let y: number
    if (dr.from) {
      x = this.colAxis.pos(dr.from.c) + dr.from.dx
      y = this.rowAxis.pos(dr.from.r) + dr.from.dy
    } else if (dr.at) {
      x = dr.at.x
      y = dr.at.y
    } else return undefined
    let w: number
    let h: number
    if (dr.to) {
      w = this.colAxis.pos(dr.to.c) + dr.to.dx - x
      h = this.rowAxis.pos(dr.to.r) + dr.to.dy - y
    } else if (dr.size) {
      w = dr.size.w
      h = dr.size.h
    } else return undefined
    return (dr.flat ? w >= 0 && h >= 0 && w + h > 0 : w > 0 && h > 0) ? { x, y, w, h } : undefined
  }

  /** the pictures, charts and shapes over a region, (0, 0) at its top left */
  private async drawingsIn(b: Band): Promise<DrawItem[]> {
    const x0 = this.colAxis.pos(b.c0)
    const y0 = this.rowAxis.pos(b.r0)
    const x1 = this.colAxis.pos(b.c1 + 1)
    const y1 = this.rowAxis.pos(b.r1 + 1)
    const out: DrawItem[] = []
    for (const dr of this.drawings) {
      const box = this.drawingBox(dr)
      // (a line along the region's edge is in it)
      const past = (end: number, start: number) => (dr.flat ? end < start : end <= start)
      if (!box || box.x >= x1 || box.y >= y1 || past(box.x + box.w, x0) || past(box.y + box.h, y0)) continue
      let p = this.drawn.get(dr)
      if (!p) this.drawn.set(dr, (p = this.drawing(dr, box.w, box.h)))
      const items = await p
      // (its place turns round with the sheet; a picture or a chart is not mirrored)
      if (items.length) out.push({ t: 'group', transform: translate(mirror(this.d.rtl, x1 - x0)(box.x - x0, box.w), box.y - y0), items })
    }
    return out
  }

  /** a picture, chart or shapes as drawing commands in a box w × h at (0, 0) */
  private async drawing(dr: SheetDrawing, w: number, h: number): Promise<DrawItem[]> {
    const onMissing = (f: string) => this.missing(f)
    const slide = (el: SlideEl) => elementItems(el, { fonts: this.opts.fonts, part: (name) => this.opts.part(name), onWarning: (text) => this.warn(text) })
    if (dr.kind === 'shapes') return slide(sheetShapes(dr, w, h))
    if (dr.kind === 'chart') {
      if (!dr.model) {
        this.warn(`A chart${dr.chart ? ` of the kind ${dr.chart}` : ''} is not drawn in a PDF`)
        return []
      }
      try {
        return await svgItems(renderChart(dr.model, Math.max(1, Math.round(w)), Math.max(1, Math.round(h))), this.opts.fonts, { width: w, height: h, onMissing })
      } catch (e) {
        this.warn(`A chart could not be drawn: ${(e as Error).message}`)
        return []
      }
    }
    if (!dr.target) {
      this.warn('A picture in a format that is not drawn is left out')
      return []
    }
    if (dr.look) return slide(sheetPicture(dr, w, h))
    const image = await this.image(dr.target)
    if (!image) return []
    if (image.type === 'image/svg+xml') {
      try {
        return await svgItems(new TextDecoder().decode(image.bytes), this.opts.fonts, { width: w, height: h, onMissing })
      } catch (e) {
        this.warn(`An SVG picture could not be drawn: ${(e as Error).message}`)
        return []
      }
    }
    if (!/^image\/(png|jpeg|gif)$/.test(image.type)) this.warn(`Pictures in ${image.type.replace(/^image\//, '').toUpperCase()} are not drawn in a PDF yet`)
    return [{ t: 'image', image, x: 0, y: 0, w, h }]
  }
}

function safe(fn: () => string, dflt: string): string {
  try {
    return fn()
  } catch {
    return dflt
  }
}
