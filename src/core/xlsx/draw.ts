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
import type { DrawItem, Matrix, Page, Rgba, Seg, StrokeStyle } from '../draw/types'
import { safeHref } from '../url'
import { gradient } from '../pptx/draw'
import { renderChart } from './chart-svg'
import { readSheetDrawings, type SheetDrawing } from './drawings'
import { MAX_COL, MAX_ROWS } from './limits'
import { fileLinks, linksAt } from './links'
import { formatGeneral } from './numfmt'
import { hfFor, limitHeaderFooter, pageSetup, pageSize, parseHeaderFooter, printNames, type HfParts, type HfRun, type PageSetup } from './pagesetup'
import { MAX_FIT_ROW, rotatedRowHeight } from './rowfit'
import { formulaAt } from './structure'
import { stripFunctionPrefixes } from './formula/transform'
import type { CellCss, CellLink, CellOut, Merge, TextRun } from './types'
import { colName, type SheetData, type XlsxWorkbook } from './workbook'

export interface SheetDrawOptions {
  /** the host's font files */
  fonts: FontBook
  /** a part's bytes (pictures), by its name in the package */
  part: (name: string) => Promise<Uint8Array | null>
  onWarning?: (text: string) => void
  /** the file's name, for `&F` of a header or footer */
  file?: string
  /** the moment the pages are printed, for `&D` and `&T` (default now) */
  date?: Date
  /** the BCP 47 tag `&D` and `&T` are written in (default en-US) */
  locale?: string
  /** the IANA time zone `&D` and `&T` are written in (default the process's own); `checkTimeZone` has passed it */
  timeZone?: string
  /** the drawing items the pages written may hold together (default `MAX_ITEMS`) */
  maxItems?: number
  /** the drawing items one page's cells may hold (default `MAX_PAGE_ITEMS`) */
  maxPageItems?: number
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
/** rows of a sheet kept read while its pages are drawn */
const MAX_CACHED_ROWS = 20_000
/** columns looked at beside a page for text running over it from a cell off it */
const SPILL_COLS = 64
/** rows and columns cut into pages for a sheet, at most, with the pages that hold nothing: a sheet has a million rows */
const MAX_BANDS = 100_000

/** the band of `bands` (in order, end to end) that holds `i`; past them all, their number */
function bandOf(bands: [number, number][], i: number): number {
  let lo = 0
  let hi = bands.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (bands[mid][1] < i) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** an area's rows and columns cut into pages, and which of the sheet's pages each crossing with something on it is */
interface Grid {
  area: Merge
  rows: [number, number][]
  cols: [number, number][]
  at: Map<number, number>
}

/** a text that may run over the cells beside it, with the columns of the texts before and after it in its row */
interface LongText {
  r: number
  cell: CellOut
  prev: number
  next: number
}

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

  constructor(readonly def: number) {}

  set(i: number, size: number) {
    if (size === this.def) this.custom.delete(i)
    else this.custom.set(i, size)
    this.dirty = true
  }

  size(i: number): number {
    return this.custom.get(i) ?? this.def
  }

  /** where index `i` starts */
  pos(i: number): number {
    if (this.dirty) {
      this.keys = [...this.custom.keys()].sort((a, b) => a - b)
      let acc = 0
      this.cum = this.keys.map((k) => (acc += this.custom.get(k)! - this.def))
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
    return i * this.def + (k >= 0 ? this.cum[k] : 0)
  }

  /** the indexes of [a, b] with a size, in order */
  *shown(a: number, b: number): Iterable<number> {
    for (let i = a; i <= b; i++) if (this.size(i) > 0) yield i
  }
}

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

/**
 * The merged cells of a sheet by the rows they cover, built once: a page asks for those over its rows and looks at no
 * others. The merges sorted by their first row, and over them a tree of the greatest last row of each part: a part
 * that reaches no row asked for is skipped whole.
 */
export class MergeIndex {
  private sorted: { m: Merge; at: number }[]
  private last: Int32Array
  private size = 1

  constructor(merges: Merge[]) {
    this.sorted = merges.map((m, at) => ({ m, at })).sort((a, b) => a.m.r0 - b.m.r0)
    while (this.size < this.sorted.length) this.size *= 2
    this.last = new Int32Array(2 * this.size).fill(-1)
    this.sorted.forEach((e, i) => (this.last[this.size + i] = e.m.r1))
    for (let i = this.size - 1; i >= 1; i--) this.last[i] = Math.max(this.last[2 * i], this.last[2 * i + 1])
  }

  /** the merges with a row in [a, b], in the order the sheet lists them */
  over(a: number, b: number): Merge[] {
    // (those that start after b are the end of the sorted list)
    let lo = 0
    let hi = this.sorted.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.sorted[mid].m.r0 <= b) lo = mid + 1
      else hi = mid
    }
    const found: { m: Merge; at: number }[] = []
    const walk = (node: number, from: number, to: number) => {
      if (from >= lo || this.last[node] < a) return
      if (to - from === 1) {
        found.push(this.sorted[from])
        return
      }
      const half = (from + to) >> 1
      walk(2 * node, from, half)
      walk(2 * node + 1, half, to)
    }
    if (lo > 0) walk(1, 0, this.size)
    return found.sort((x, y) => x.at - y.at).map((e) => e.m)
  }
}

interface Border {
  w: number
  style: string
  color: Rgba
}

interface Row {
  cells: Map<number, CellOut>
  /** the cells with text, by column, in order */
  filled: number[]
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
export async function workbookPages(wb: XlsxWorkbook, sheets: number[], opts: SheetDrawOptions, only?: (index: number) => boolean): Promise<{ pages: Page[]; count: number }> {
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
      if (only && !only(index)) continue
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

/** a sheet's pages laid out (`plan`) and drawn one by one (`page`) */
export class SheetDrawer {
  plan!: SheetPlan
  private styles: CellCss[]
  private base: CellCss
  private basePx: number
  private rowAxis: SizeAxis
  private colAxis: SizeAxis
  private colStyles = new Map<number, number>()
  private rowCache = new Map<number, Row>()
  private merges: Merge[]
  private mergeIdx?: MergeIndex
  private drawings: SheetDrawing[] = []
  private drawn = new Map<SheetDrawing, Promise<DrawItem[]>>()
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
  /** what puts something on a page: cells with text, a fill or a border, merged cells, pictures and charts */
  private ink: Merge[] = []
  private longTexts: LongText[] = []
  private grids: Grid[] = []
  /** the file's links by the cells they are on */
  private links = new Map<Merge, CellLink>()
  private linkIndex?: MergeIndex
  /** where the target of a link to a cell is printed (set by the one who knows all the pages) */
  placeOf?: PlaceOf
  /** true once a page drawn links to another */
  linksPages = false

  private constructor(
    private wb: XlsxWorkbook,
    private sheet: number,
    private d: SheetData,
    private opts: SheetDrawOptions,
  ) {
    this.styles = wb.styles.xfs.map((x) => x.css)
    this.base = wb.styles.baseFont
    this.basePx = fontPx(this.base.fontSize, 14.67)
    this.rowAxis = new SizeAxis(d.defaultRowH)
    this.colAxis = new SizeAxis(d.defaultColW)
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
        this.colAxis.set(c, ci.w)
        if (style > 0) this.colStyles.set(c, style)
        next[c] = c + 1
      }
    }
    for (const [r, px] of d.autoRowH) this.rowAxis.set(r, px)
    for (const [r, a] of d.rowAttrs) {
      if (a.hidden) this.rowAxis.set(r, 0)
      else if (a.ht !== undefined) this.rowAxis.set(r, Math.round((a.ht * 4) / 3))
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
    dr.drawings = await readSheetDrawings(wb, sheet).catch((e: Error) => {
      dr.warn(`The pictures and charts of ${info.name} could not be read: ${e.message}`)
      return []
    })
    const names = printNames(await wb.pkg.xml(wb.mainPath, false), info.name)
    const setup = (dr.setup = pageSetup(d.page, d.shifts))
    for (const { range, link } of await fileLinks(wb, sheet, d)) dr.links.set(range, link)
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
    dr.plan = await dr.layout(info.name, setup, areas, max, names.titleRows, names.titleCols)
    return dr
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
        const block = await this.wb.block(this.sheet, a, b + 1)
        for (let r = a; r <= b; r++) this.rowCache.set(r, { cells: new Map(), filled: [] })
        for (const row of block.rows) {
          const cells = new Map<number, CellOut>()
          const filled: number[] = []
          for (const c of row.cells) {
            cells.set(c[0], this.printed(c))
            // (an error printed as nothing is still a value: text does not run over its cell)
            if (c[1] !== '') filled.push(c[0])
          }
          this.rowCache.set(row.r, { cells, filled, ...(row.s ? { s: row.s } : {}) })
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

  private row(r: number): Row {
    return this.rowCache.get(r) ?? { cells: new Map(), filled: [] }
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

  /** a style puts ink on a place without a value: in black and white, its lines only */
  private inks(si: number | undefined): boolean {
    if (!this.setup.blackAndWhite) return this.shows(si)
    const css = si ? this.styles[si] : undefined
    return !!css && (css.borderTop !== undefined || css.borderBottom !== undefined || css.borderLeft !== undefined || css.borderRight !== undefined || /transparent calc/.test(String(css.backgroundImage)))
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
    /** the last text of each row that may run on to the right of it */
    const tails: { r: number; cell: CellOut }[] = []
    const byRow = [...this.merges].sort((a, b) => a.r0 - b.r0)
    const turned = new MergeSweep(byRow)
    const anchored = new Map(this.merges.map((m) => [m.r0 * MAX_COL + m.c0, m]))
    /** the runs of inked cells of the row before, by their columns: a row with the same ones makes them taller */
    let open = new Map<number, Merge>()
    const inkRow = (r: number, cols: number[]) => {
      const runs = new Map<number, Merge>()
      cols.sort((a, b) => a - b)
      for (let i = 0; i < cols.length; i++) {
        const c0 = cols[i]
        while (cols[i + 1] === cols[i] + 1) i++
        const key = c0 * MAX_COL + cols[i]
        let run = open.get(key)
        if (run && run.r1 === r - 1) run.r1 = r
        else this.ink.push((run = { r0: r, c0, r1: r, c1: cols[i] }))
        runs.set(key, run)
      }
      open = runs
    }
    for (let a = 0; a <= last; a += 2000) {
      const block = await this.wb.block(this.sheet, a, Math.min(last, a + 1999) + 1)
      for (const row of block.rows) {
        let tail: CellOut | undefined
        let rot: CellOut[] | undefined
        for (const c of row.cells) {
          if (c[1] !== '' || this.shows(c[2])) add(row.r, c[0])
          if (c[1] !== '') {
            tail = c
            if (this.styles[c[2]]?.textRotate) (rot ??= []).push(c)
          }
        }
        if (rot) await this.fitTurned(row.r, rot, turned)
        const inked: number[] = []
        const texts = row.cells.filter((c) => c[1] !== '')
        for (const c of row.cells) {
          if (this.printed(c)[1] === '' && !this.inks(c[2])) continue
          inked.push(c[0])
          const merge = anchored.get(row.r * MAX_COL + c[0])
          if (merge) this.ink.push(merge)
        }
        inkRow(row.r, inked)
        if (row.s && this.inks(row.s)) this.ink.push({ r0: row.r, c0: 0, r1: row.r, c1: MAX_COL - 1 })
        texts.forEach((c, k) => {
          const cell = this.printed(c)
          const css = this.styles[cell[2]] ?? {}
          // (only one line of text that is not a number, turned or shrunk runs over its cell; most fit, and are not measured)
          if (cell[3] === 1 || css.whiteSpace === 'pre-wrap' || css.textRotate || css.shrinkToFit) return
          if (cell[1].length * fontPx(css.fontSize, this.basePx) * 0.7 <= this.colAxis.size(cell[0]) - 2 * PAD_X) return
          this.longTexts.push({ r: row.r, cell, prev: texts[k - 1]?.[0] ?? -1, next: texts[k + 1]?.[0] ?? MAX_COL })
        })
        // (text not shown, in a hidden row or column, runs over nothing)
        if (tail && tail[3] === 0 && this.runsRight(tail) && this.rowAxis.size(row.r) > 0 && this.colAxis.size(tail[0]) > 0) tails.push({ r: row.r, cell: tail })
      }
    }
    for (const m of this.merges) {
      add(m.r0, m.c0)
      add(m.r1, m.c1)
    }
    for (const dr of this.drawings) {
      const box = this.drawingBox(dr)
      if (!box) continue
      add(this.rowAt(box.y), this.colAt(box.x))
      add(this.rowAt(box.y + box.h - 0.5), this.colAt(box.x + box.w - 0.5))
      this.ink.push({ r0: this.rowAt(box.y), c0: this.colAt(box.x), r1: this.rowAt(box.y + box.h - 0.5), c1: this.colAt(box.x + box.w - 0.5) })
    }
    // (a column with a style of its own shows it down every page)
    for (const [c, s] of this.colStyles) if (this.inks(s)) this.ink.push({ r0: 0, c0: c, r1: MAX_ROWS - 1, c1: c })
    // text running on past the last column is printed whole, as Excel prints it: the columns it runs over are printed
    const over = new MergeSweep(byRow)
    tails.sort((x, y) => x.r - y.r)
    for (const { r, cell } of tails) {
      const c = cell[0]
      if (c < c1 - SPILL_COLS) continue
      const style = this.runStyle(this.styles[cell[2]] ?? {}, cell[4])
      // (a guess first: most texts fit their cell, and are not measured)
      if (cell[1].length * style.size * 0.7 <= this.colAxis.size(c) - 2 * PAD_X) continue
      // (a merged cell's text is its own)
      if (over.at(r, c)) continue
      const wide = Math.max(...(await Promise.all(cell[1].split(/\r\n|\n|\r/).map((line) => this.width(line, style))))) + 2 * PAD_X
      let reach = c
      for (let x = this.colAxis.size(c); x < wide && reach < Math.min(MAX_COL - 1, c + SPILL_COLS); ) x += this.colAxis.size(++reach)
      if (reach > c1) c1 = reach
    }
    return r1 < 0 ? undefined : { r0, c0, r1, c1 }
  }

  /**
   * A row that says no height grows to show its turned text, as the grid does (`XlsxView`, with `rotatedRowHeight`):
   * Excel fits such rows when it opens the file, and the cell would be cut to the default height. A row with a height
   * of its own, a hidden one, and a cell merged over several rows are left as they are.
   */
  private async fitTurned(r: number, cells: CellOut[], merged: MergeSweep): Promise<void> {
    if (this.rowAxis.size(r) !== this.rowAxis.def || this.d.rowAttrs.get(r)?.ht !== undefined) return
    let h = 0
    for (const cell of cells) {
      const m = merged.at(r, cell[0])
      if (m && m.r0 !== m.r1) continue
      const css = this.styles[cell[2]] ?? {}
      const style = this.runStyle(css, cell[4])
      const rot = Number(css.textRotate)
      const width = rot === 255 ? 0 : Math.max(...(await Promise.all(cell[1].split(/\r\n|\n|\r/).map((line) => this.width(line, style)))))
      h = Math.max(h, Math.min(MAX_FIT_ROW, rotatedRowHeight(width, [...cell[1]].length, style.size, rot)))
    }
    if (h > this.rowAxis.def) this.rowAxis.set(r, h)
  }

  /** a cell whose text may run on over the empty cells to its right: left aligned, one line, not turned nor shrunk */
  private runsRight(cell: CellOut): boolean {
    const css = this.styles[cell[2]] ?? {}
    const align = css.textAlign as string | undefined
    return (!align || align === 'left') && css.whiteSpace !== 'pre-wrap' && !css.textRotate && !css.shrinkToFit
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

  /**
   * The crossings of an area's bands of rows and columns that have something to print, numbered in the order of the
   * pages: a page that holds nothing is not printed (gridlines, headings, repeated titles, the header are not
   * something). `cut`: there are more than are looked for.
   */
  private async filledPages(area: Merge, rows: [number, number][], cols: [number, number][], down: boolean, ink: MergeIndex): Promise<{ found: number[]; cut: boolean }> {
    const found = new Set<number>()
    const number = (ri: number, ci: number) => (down ? ci * rows.length + ri : ri * cols.length + ci)
    let cut = false
    const mark = (m: Merge) => {
      const r0 = Math.max(m.r0, area.r0)
      const r1 = Math.min(m.r1, area.r1)
      const c0 = Math.max(m.c0, area.c0)
      const c1 = Math.min(m.c1, area.c1)
      if (r0 > r1 || c0 > c1) return
      const across: number[] = []
      for (let ci = bandOf(cols, c0); ci < cols.length && cols[ci][0] <= c1; ci++) if (this.span(this.colAxis, Math.max(c0, cols[ci][0]), Math.min(c1, cols[ci][1])) > 0) across.push(ci)
      if (!across.length) return
      for (let ri = bandOf(rows, r0); ri < rows.length && rows[ri][0] <= r1; ri++) {
        if (this.span(this.rowAxis, Math.max(r0, rows[ri][0]), Math.min(r1, rows[ri][1])) <= 0) continue
        if (found.size >= 4 * MAX_PAGES) return void (cut = true)
        for (const ci of across) found.add(number(ri, ci))
      }
    }
    for (const m of ink.over(area.r0, area.r1)) mark(m)
    // text running on from its cell is something on the page it reaches: measured only where that page has nothing else
    let lo = 0
    let hi = this.longTexts.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.longTexts[mid].r < area.r0) lo = mid + 1
      else hi = mid
    }
    for (let i = lo; i < this.longTexts.length && this.longTexts[i].r <= area.r1; i++) {
      const { r, cell, prev, next } = this.longTexts[i]
      const c = cell[0]
      const h = this.rowAxis.size(r)
      const w = this.colAxis.size(c)
      if (c < area.c0 || c > area.c1 || h <= 0 || w <= 0) continue
      let left = Math.max(area.c0, prev + 1, c - SPILL_COLS)
      let right = Math.min(area.c1, next - 1, c + SPILL_COLS)
      const ri = bandOf(rows, r)
      let empty = false
      for (let ci = bandOf(cols, left); !empty && ci < cols.length && cols[ci][0] <= right; ci++) empty = !found.has(number(ri, ci))
      if (ri >= rows.length || !empty) continue
      const merges = this.mergesOver(r, r)
      if (merges.some((m) => m.c0 <= c && m.c1 >= c)) continue
      for (const m of merges) {
        if (m.c1 < c) left = Math.max(left, m.c1 + 1)
        if (m.c0 > c) right = Math.min(right, m.c0 - 1)
      }
      const x = this.colAxis.pos(c)
      const { reach } = await this.cellText(cell, this.styles[cell[2]] ?? {}, x, 0, w, h, { x0: this.colAxis.pos(left), x1: this.colAxis.pos(right + 1) })
      if (reach) mark({ r0: r, c0: this.colAt(reach[0]), r1: r, c1: this.colAt(reach[1] - 0.5) })
    }
    return { found: [...found].sort((a, b) => a - b), cut }
  }

  private async layout(name: string, setup: PageSetup, areas: Merge[], max: number, titleRows?: [number, number], titleCols?: [number, number]): Promise<SheetPlan> {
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
    // the areas one by one, their pages with something on them, no more than the pages left
    const ink = new MergeIndex(this.ink)
    let spare = MAX_BANDS
    for (const area of areas) {
      if (!ink.over(area.r0, area.r1).some((m) => m.c0 <= area.c1 && m.c1 >= area.c0)) continue
      const left = max - pages.length
      if (left <= 0 || spare <= 0) {
        cut = true
        break
      }
      const rows = this.bands(this.rowAxis, area.r0, area.r1, room.h, titleRows, rowBreaks, spare)
      spare -= rows.length
      const cols = this.bands(this.colAxis, area.c0, area.c1, room.w, titleCols, colBreaks, MAX_COL)
      const down = setup.order === 'down'
      const filled = await this.filledPages(area, rows, cols, down, ink)
      if (filled.cut || filled.found.length > left || rows[rows.length - 1][1] < area.r1) cut = true
      const grid: Grid = { area, rows, cols, at: new Map() }
      this.grids.push(grid)
      for (const k of filled.found.slice(0, left)) {
        const rb = rows[down ? k % rows.length : Math.floor(k / cols.length)]
        const cb = cols[down ? Math.floor(k / rows.length) : k % cols.length]
        grid.at.set(k, pages.length)
        pages.push({
          area,
          body: { r0: rb[0], r1: rb[1], c0: cb[0], c1: cb[1] },
          ...(titleRows && rb[0] > titleRows[1] ? { titleRows } : {}),
          ...(titleCols && cb[0] > titleCols[1] ? { titleCols } : {}),
        })
      }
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
    const { setup, scale: s } = this.plan
    for (const { area, rows, cols, at } of this.grids) {
      if (r < area.r0 || r > area.r1 || c < area.c0 || c > area.c1) continue
      const ri = bandOf(rows, r)
      const ci = bandOf(cols, c)
      if (ri >= rows.length || ci >= cols.length) continue
      const i = at.get(setup.order === 'down' ? ci * rows.length + ri : ri * cols.length + ci)
      if (i === undefined) continue
      const p = this.plan.pages[i]
      const tr = p.titleRows
      const above = (setup.headings ? this.rowAxis.def : 0) + (tr ? this.span(this.rowAxis, tr[0], tr[1]) : 0) + this.span(this.rowAxis, p.body.r0, r - 1)
      return { i, y: this.topOf(p) + s * above }
    }
    return this.plan.pages.length ? { i: 0, y: this.topOf(this.plan.pages[0]) } : undefined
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
    const ox = m.left + (setup.hCenter ? Math.max(0, (roomW - W * s) / 2) : 0)
    const oy = this.topOf(p)

    // rows the page reads: its own, the repeated ones, and the first rows of the merged cells over them
    // (and the row beside each, whose borders are the same edges as the ones of the page's first and last rows)
    const need: [number, number][] = [[p.body.r0 - 1, Math.min(MAX_ROWS - 1, p.body.r1 + 1)]]
    if (tr) need.push([tr[0] - 1, Math.min(MAX_ROWS - 1, tr[1] + 1)])
    for (const mg of this.mergesOver(p.body.r0, p.body.r0)) if (mg.r0 < p.body.r0) need.push([mg.r0, mg.r0])
    // (the rows of the pages before are let go: a long sheet is not held whole)
    if (this.rowCache.size > MAX_CACHED_ROWS) this.rowCache.clear()
    for (const [a, b] of need) await this.load(a, b)

    const spill: [number, number] = [p.area.c0, p.area.c1]
    const items: DrawItem[] = []
    const room: PageRoom = { left: Math.max(1, this.opts.maxPageItems ?? MAX_PAGE_ITEMS), cut: false }
    const block = async (rows: [number, number], cols: [number, number], x: number, y: number, body: boolean) => {
      const w = this.span(this.colAxis, cols[0], cols[1])
      const h = this.span(this.rowAxis, rows[0], rows[1])
      if (w <= 0 || h <= 0) return
      const inner = await this.region({ r0: rows[0], r1: rows[1], c0: cols[0], c1: cols[1] }, spill, setup.gridLines, room)
      if (body) inner.push(...(await this.drawingsIn({ r0: rows[0], r1: rows[1], c0: cols[0], c1: cols[1] })))
      items.push({ t: 'group', transform: translate(x, y), clip: rectPath(0, 0, w, h), items: inner })
    }
    const bx = headW + tcW
    const by = headH + trH
    if (tr && tc) await block(tr, tc, headW, headH, false)
    if (tr) await block(tr, [p.body.c0, p.body.c1], bx, headH, false)
    if (tc) await block([p.body.r0, p.body.r1], tc, headW, by, false)
    await block([p.body.r0, p.body.r1], [p.body.c0, p.body.c1], bx, by, true)
    if (setup.headings) items.push(...(await this.headings(p, headW, headH)))

    if (room.cut && !this.pageCut) {
      this.pageCut = true
      this.warn(`A page of ${this.plan.name} holds more than ${this.opts.maxPageItems ?? MAX_PAGE_ITEMS} drawing items: the cells past them are left out`)
    }
    const page: DrawItem[] = [{ t: 'path', d: rectPath(0, 0, pw, ph), fill: { t: 'color', color: { r: 255, g: 255, b: 255, a: 1 } } }]
    page.push({ t: 'group', transform: multiply(scaleM(s), translate(ox, oy)), items })
    const at = page.length
    this.usedTotal = false
    page.push(...(await this.headerFooter(num, pw, ph)))
    const written: Page = { w: pw, h: ph, items: page }
    if (this.usedTotal) this.counting.set(written, { at, num })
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
  private async headings(p: PagePlan, headW: number, headH: number): Promise<DrawItem[]> {
    const out: DrawItem[] = []
    const line = (x0: number, y0: number, x1: number, y1: number) => out.push({ t: 'path', d: [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }], stroke: { paint: { t: 'color', color: this.setup.blackAndWhite ? BLACK : GRID }, width: 0.75 } })
    const style = this.runStyle({}, undefined)
    const label = async (text: string, x: number, y: number, w: number, h: number) => {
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
  private async region(b: Band, spill: [number, number], grid: boolean, room: PageRoom): Promise<DrawItem[]> {
    const x0 = this.colAxis.pos(b.c0)
    const y0 = this.rowAxis.pos(b.r0)
    const X = (c: number) => this.colAxis.pos(c) - x0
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
    for (const m of this.mergesOver(b.r0, b.r1)) {
      if (m.c1 < b.c0 - SPILL_COLS || m.c0 > b.c1 + SPILL_COLS) continue
      if (m.c1 >= b.c0 && m.c0 <= b.c1) anchors.push(m)
      for (let r = Math.max(m.r0, b.r0); r <= Math.min(m.r1, b.r1); r++) for (let c = Math.max(m.c0, b.c0 - SPILL_COLS); c <= Math.min(m.c1, b.c1 + SPILL_COLS); c++) covered.set(key(r, c), m)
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
    let nb = 0
    let nt = 0
    const over = (): boolean => {
      spent += fills.length - nf + (borders.length - nb) + weigh(texts.slice(nt))
      nf = fills.length
      nb = borders.length
      nt = texts.length
      if (spent < room.left) return false
      room.cut = true
      return true
    }

    type Side = 'borderTop' | 'borderBottom' | 'borderLeft' | 'borderRight'
    /** the border a place gives to one side: its own, and for the edge of a merged cell the first cell's where it has none */
    const given = (r: number, c: number, side: Side): Border | undefined => {
      const rr = r >= 0 && c >= 0 ? this.rowCache.get(r) : undefined
      if (!rr) return undefined
      const own = parseBorder(this.styles[styleAt(c, rr)]?.[side])
      const m = covered.get(key(r, c))
      if (!m) return own
      const outward = side === 'borderLeft' ? c === m.c0 : side === 'borderRight' ? c === m.c1 : side === 'borderTop' ? r === m.r0 : r === m.r1
      if (!outward) return undefined
      const first = this.rowCache.get(m.r0)
      return own ?? parseBorder(first ? this.styles[styleAt(m.c0, first)]?.[side] : undefined)
    }
    // the shown column (row) before and after one: a hidden one has no edge
    const before = (axis: SizeAxis, i: number) => {
      for (i--; i >= 0 && axis.size(i) === 0; i--);
      return i
    }
    const after = (axis: SizeAxis, i: number, max: number) => {
      for (i++; i < max && axis.size(i) === 0; i++);
      return i
    }
    /**
     * what the place across an edge gives it, where that place is drawn in this region too: at the region's own
     * edge (a page break, the end of the repeated rows) the place across is on another page or in another block,
     * and a cell draws the border it has, as Excel prints it
     */
    const across = (r: number, c: number, side: Side): Border | undefined => (r >= b.r0 && r <= b.r1 && c >= b.c0 && c <= b.c1 ? given(r, c, side) : undefined)
    /**
     * The border drawn on an edge two places share, each giving its own: the heavier one (`stronger`), the right or
     * lower place's when they weigh the same. The grid does not choose: each cell has its borders inside its own box,
     * side by side, so Excel's rule is used, and one line is drawn. `first`: the place left of / above the edge.
     */
    const shared = (mine: Border | undefined, other: Border | undefined, first: boolean): Border | undefined => {
      if (!mine || !other) return mine
      const d = strength(mine) - strength(other)
      return d > 0 || (d === 0 && !first) ? mine : undefined
    }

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
        if (url && /^(https?|mailto|tel):/i.test(url.trim())) links.push({ t: 'link', x, y, w, h, url })
        return
      }
      const to = link.goto && this.placeOf?.(link.goto)
      if (!to) return
      this.linksPages = true
      links.push({ t: 'link', x, y, w, h, url: '', dest: to })
    }
    /** the link of a cell's HYPERLINK formula (the file's own links are over their ranges, below) */
    const formulaLinkAt = async (r: number, c: number, x1: Merge) => {
      const k = key(r, c)
      // (a shared formula is asked for the word as it is written once, before it is written out for this cell: few have it)
      const written = this.d.formulas.get(k) ?? (this.d.sharedExpanded ? undefined : this.d.shared.get(this.d.depOf.get(k) ?? -1)?.text)
      if (!written || !/HYPERLINK\s*\(/i.test(written)) return
      const formula = formulaAt(this.d, k)
      if (!formula) return
      const [link] = await linksAt(this.wb, this.sheet, this.d, r, c, stripFunctionPrefixes(formula), undefined)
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
      fills.push(...this.fill(css, x, y, w, h))
      if (cell && cell[1] !== '') texts.push(...(await this.cellText(cell, css, x, y, w, h, null)).items)
      await formulaLinkAt(m.r0, m.c0, m)
      // the edges of a merged cell: each place along an edge gives its own border, the first cell's stands in for the others
      const sideOf = (r: number, c: number, side: Side) => {
        const rr = this.rowCache.get(r)
        const css2 = rr ? this.styles[styleAt(c, rr)] : undefined
        return parseBorder(css2?.[side]) ?? parseBorder(css[side])
      }
      const above = before(this.rowAxis, m.r0)
      const below = after(this.rowAxis, m.r1, MAX_ROWS)
      const left = before(this.colAxis, m.c0)
      const right = after(this.colAxis, m.c1, MAX_COL)
      for (const c of this.colAxis.shown(Math.max(m.c0, b.c0 - 1), Math.min(m.c1, b.c1 + 1))) {
        this.edge(borders, shared(sideOf(m.r0, c, 'borderTop'), across(above, c, 'borderBottom'), false), X(c), y, X(c + 1), y)
        this.edge(borders, shared(sideOf(m.r1, c, 'borderBottom'), across(below, c, 'borderTop'), true), X(c), y + h, X(c + 1), y + h)
      }
      for (const r of this.rowAxis.shown(Math.max(m.r0, b.r0), Math.min(m.r1, b.r1))) {
        this.edge(borders, shared(sideOf(r, m.c0, 'borderLeft'), across(r, left, 'borderRight'), false), x, Y(r), x, Y(r + 1))
        this.edge(borders, shared(sideOf(r, m.c1, 'borderRight'), across(r, right, 'borderLeft'), true), x + w, Y(r), x + w, Y(r + 1))
      }
      borders.push(...this.diagonals(css, x, y, w, h))
    }

    rows: for (const r of this.rowAxis.shown(b.r0, b.r1)) {
      const row = this.row(r)
      const y = Y(r)
      const h = this.rowAxis.size(r)
      const above = before(this.rowAxis, r)
      const below = after(this.rowAxis, r, MAX_ROWS)
      for (const c of this.colAxis.shown(b.c0, b.c1)) {
        if (over()) break rows
        if (covered.has(key(r, c))) continue
        const si = styleAt(c, row)
        const css = this.styles[si]
        if (!css) continue
        const x = X(c)
        const w = this.colAxis.size(c)
        fills.push(...this.fill(css, x, y, w, h))
        // (what a neighbour gives is looked for only where the cell has a border to give)
        const side = (v: string | number | undefined, at: () => Border | undefined, first: boolean) => {
          const own = parseBorder(v)
          return own ? shared(own, at(), first) : undefined
        }
        this.edge(borders, side(css.borderTop, () => across(above, c, 'borderBottom'), false), x, y, x + w, y)
        this.edge(borders, side(css.borderBottom, () => across(below, c, 'borderTop'), true), x, y + h, x + w, y + h)
        this.edge(borders, side(css.borderLeft, () => across(r, before(this.colAxis, c), 'borderRight'), false), x, y, x, y + h)
        this.edge(borders, side(css.borderRight, () => across(r, after(this.colAxis, c, MAX_COL), 'borderLeft'), true), x + w, y, x + w, y + h)
        borders.push(...this.diagonals(css, x, y, w, h))
      }
      // the row's text: its cells in the region, and those beside it that run over it
      // (the region's own cells always, those beside it within `spill`: repeated columns may lie outside the print area)
      const lo = Math.min(b.c0, Math.max(spill[0], b.c0 - SPILL_COLS))
      const hi = Math.max(b.c1, Math.min(spill[1], b.c1 + SPILL_COLS))
      const filled = row.filled.filter((c) => c >= lo && c <= hi && !covered.has(key(r, c)))
      for (let k = 0; k < filled.length; k++) {
        if (over()) break rows
        const c = filled[k]
        const cell = row.cells.get(c)!
        const w = this.colAxis.size(c)
        if (w <= 0) continue
        const css = this.styles[cell[2]] ?? {}
        // the empty cells around it it may run over: as far as the next cell with a value or a merged cell, within `spill`
        const prev = k > 0 ? filled[k - 1] : -1
        const next = k + 1 < filled.length ? filled[k + 1] : Infinity
        let left = c
        while (left - 1 >= Math.max(lo, prev + 1) && !covered.has(key(r, left - 1))) left--
        let right = c
        while (right + 1 <= Math.min(hi, next - 1) && !covered.has(key(r, right + 1))) right++
        const own = c >= b.c0 && c <= b.c1
        if (own) await formulaLinkAt(r, c, { r0: r, c0: c, r1: r, c1: c })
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
          return cols.filter((cc) => cc > c).map((cc) => [X(cc), X(cc + 1)])
        }
        const { items, reach } = await this.cellText(cell, css, X(c), y, w, h, { x0: X(left), x1: X(right + 1) }, covers)
        texts.push(...items)
        if (grid && reach) {
          let set = hiddenLines.get(r)
          if (!set) hiddenLines.set(r, (set = new Set()))
          for (let cc = left + 1; cc <= right; cc++) if (X(cc) > reach[0] + 0.5 && X(cc) < reach[1] - 0.5) set.add(cc)
        }
      }
    }

    // (a page cut at the room it has draws no gridlines: the cells they would run along are not drawn)
    if (grid && !room.cut) {
      const stroke: StrokeStyle = { paint: { t: 'color', color: this.setup.blackAndWhite ? BLACK : GRID }, width: 0.75 }
      const seg = (x0: number, y0: number, x1: number, y1: number) => lines.push({ t: 'path', d: [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }], stroke })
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
    room.left -= spent + links.length
    return [...fills, ...lines, ...texts, ...borders, ...links]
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
  private edge(out: DrawItem[], b: Border | undefined, x0: number, y0: number, x1: number, y1: number) {
    if (!b) return
    const horiz = y0 === y1
    const paint = { t: 'color' as const, color: this.setup.blackAndWhite ? BLACK : b.color }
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

  private width(text: string, style: RunStyle): Promise<number> {
    return textLine(this.opts.fonts, text, style, { onMissing: (f) => this.missing(f) }).then((t) => t.width)
  }

  /**
   * As the grid: a General number gives up decimals to fit its column, then goes scientific, and shows ### when not
   * even that fits; a number of another format cannot change and shows ###.
   */
  private async fitNumber(text: string, room: number, style: RunStyle): Promise<string> {
    const fits = async (s: string) => (await this.width(s, style)) <= room + 1e-6
    if (await fits(text)) return text
    const hashes = async () => '#'.repeat(Math.max(1, Math.floor(room / Math.max(0.1, await this.width('#', style)) + 1e-9)))
    if (!/^-?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/i.test(text)) return hashes()
    const v = Number(text)
    for (let n = Math.min(text.length - 1, 21); n >= 1; n--) {
      const s = formatGeneral(v, n)
      if (s[0] === '#') break
      if (await fits(s)) return s
    }
    return hashes()
  }

  /**
   * A cell's text in its box (x, y, w, h): aligned, wrapped, shrunk or turned as its format says, clipped to the cell,
   * or to the empty cells around it it may run over (`run`): then `reach` is how far it goes.
   */
  private async cellText(cell: CellOut, css: CellCss, x: number, y: number, w: number, h: number, run: { x0: number; x1: number } | null, covers?: () => [number, number][]): Promise<{ items: DrawItem[]; reach?: [number, number] }> {
    const [, raw, , kind, color, runs] = cell
    if (!raw) return { items: [] }
    const style = this.runStyle(css, color)
    const padL = css.paddingLeft !== undefined ? fontPx(css.paddingLeft, PAD_X) : PAD_X
    const padR = css.paddingRight !== undefined ? fontPx(css.paddingRight, PAD_X) : PAD_X
    const inner = Math.max(0, w - padL - padR)
    const text = kind === 1 ? await this.fitNumber(raw, w - 2 * PAD_X, style) : raw
    const align = (css.textAlign as string | undefined) ?? (kind === 1 ? 'right' : kind === 2 ? 'center' : 'left')
    const valign = css.alignItems === 'flex-start' ? 'top' : css.alignItems === 'center' ? 'center' : 'bottom'
    const wrap = css.whiteSpace === 'pre-wrap'
    const rot = Number(css.textRotate ?? 0)
    const onMissing = (f: string) => this.missing(f)
    const lineAlign: ParaSpec['align'] = align === 'right' ? 'right' : align === 'center' ? 'center' : align === 'justify' && wrap ? 'justify' : 'left'
    /** the text as paragraphs (a line break starts one), its sizes times `factor`; `stacked`: a character a line */
    const paras = (factor: number, a: ParaSpec['align'], stacked = false): ParaSpec[] => {
      const parts = runs && text === raw ? runs.map((r) => ({ text: r.t, style: this.runStyle(css, color, r, factor) })) : [{ text, style: factor === 1 ? style : this.runStyle(css, color, undefined, factor) }]
      const out: ParaSpec[] = []
      let cur: ParaSpec['runs'] = []
      const para = (): ParaSpec => ({ runs: cur, align: a, marL: 0, indent: 0, lineMult: LINE, before: 0, after: 0, emptySize: style.size * factor })
      for (const p of parts) {
        const pieces = stacked ? [...p.text].flatMap((ch, i, all) => (i < all.length - 1 ? [ch, '\n'] : [ch])) : p.text.split(/(\r\n|\n|\r)/)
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
    if (wrap) {
      const laid = await layoutParagraphs(this.opts.fonts, paras(1, lineAlign), inner, { wrap: true, onMissing })
      return { items: [clipped([{ t: 'group', transform: translate(x + padL, y + top(laid.height)), items: laid.items }], x, x + w)] }
    }
    // one line (or the lines its breaks make), not wrapped: as wide as its text, placed in the cell as aligned
    let factor = 1
    let laid = await layoutParagraphs(this.opts.fonts, paras(1, 'left'), 1e6, { wrap: false, onMissing })
    const shrunk = !!css.shrinkToFit && laid.width > inner && inner > 0
    if (shrunk) {
      factor = Math.max(0.2, inner / laid.width)
      laid = await layoutParagraphs(this.opts.fonts, paras(factor, 'left'), 1e6, { wrap: false, onMissing })
    }
    const tw = laid.width
    // lines of different widths are aligned in the box of the widest
    const many = laid.items.length && paras(1, 'left').length > 1 && lineAlign !== 'left'
    if (many) laid = await layoutParagraphs(this.opts.fonts, paras(factor, lineAlign === 'justify' ? 'left' : lineAlign), tw, { wrap: false, onMissing })
    const lx = align === 'right' ? w - padR - tw : align === 'center' ? (w - tw) / 2 : padL
    const placed: DrawItem = { t: 'group', transform: translate(x + lx, y + top(laid.height)), items: laid.items }
    // text wider than its cell runs over the empty cells beside it (not a number, which shows ### instead)
    if (tw > inner + 0.5 && run && kind !== 1 && !shrunk) return { items: [clipped([placed], run.x0, run.x1)], reach: [Math.max(run.x0, x + lx), Math.min(run.x1, x + lx + tw)] }
    return { items: [clipped([placed], x, x + w)] }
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
    return w > 0 && h > 0 ? { x, y, w, h } : undefined
  }

  /** the pictures and charts over a region, (0, 0) at its top left */
  private async drawingsIn(b: Band): Promise<DrawItem[]> {
    const x0 = this.colAxis.pos(b.c0)
    const y0 = this.rowAxis.pos(b.r0)
    const x1 = this.colAxis.pos(b.c1 + 1)
    const y1 = this.rowAxis.pos(b.r1 + 1)
    const out: DrawItem[] = []
    for (const dr of this.drawings) {
      const box = this.drawingBox(dr)
      if (!box || box.x >= x1 || box.y >= y1 || box.x + box.w <= x0 || box.y + box.h <= y0) continue
      let p = this.drawn.get(dr)
      if (!p) this.drawn.set(dr, (p = this.drawing(dr, box.w, box.h)))
      const items = await p
      if (items.length) out.push({ t: 'group', transform: translate(box.x - x0, box.y - y0), items })
    }
    return out
  }

  /** a picture or chart as drawing commands in a box w × h at (0, 0) */
  private async drawing(dr: SheetDrawing, w: number, h: number): Promise<DrawItem[]> {
    const onMissing = (f: string) => this.missing(f)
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

/** how heavy a border is, for the one an edge shows: its width first, then double over single, solid over dashed over dotted */
function strength(b: Border): number {
  return b.w * 4 + (b.style === 'double' ? 3 : b.style === 'solid' ? 2 : b.style === 'dashed' ? 1 : 0)
}

/** `1px solid #000` as styles.ts writes a border */
function parseBorder(v: string | number | undefined): Border | undefined {
  if (typeof v !== 'string') return undefined
  // (a sheet has a handful of borders, each asked for by every cell that has it and by its neighbours)
  if (PARSED.has(v)) return PARSED.get(v)
  const m = /^([\d.]+)px (solid|dashed|dotted|double) (.+)$/.exec(v.trim())
  const out = m ? { w: Number(m[1]), style: m[2], color: parseColor(m[3]) ?? BLACK } : undefined
  if (PARSED.size >= 4096) PARSED.clear()
  PARSED.set(v, out)
  return out
}
const PARSED = new Map<string, Border | undefined>()

function safe(fn: () => string, dflt: string): string {
  try {
    return fn()
  } catch {
    return dflt
  }
}
