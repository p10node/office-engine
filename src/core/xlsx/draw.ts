/**
 * Sheets as pages of drawing commands (#47): the cells a sheet prints (its print areas, else the cells it uses), split
 * into pages as its page setup says (paper, margins, scale or fit to pages, repeated rows and columns, manual breaks,
 * page order), each page drawn as the grid shows its cells (`XlsxView`): formatted values, fills, borders, merged cells,
 * alignment, wrapped and shrunk text, text running over empty neighbours, rotated text; then gridlines and headings when
 * the sheet asks for them, the header and footer, pictures and charts. A PDF or SVG backend paints the pages.
 */
import type { FontBook } from '../font/book'
import { cssFont } from '../fonts'
import { sniffImage } from '../draw/image'
import { multiply, parseColor, rectPath, scale as scaleM, translate } from '../draw/path'
import { svgItems } from '../draw/svg-in'
import { layoutParagraphs, textLine, type ParaSpec, type RunStyle } from '../draw/text'
import type { DrawItem, ImageData, Matrix, Page, Rgba, StrokeStyle } from '../draw/types'
import { gradient } from '../pptx/draw'
import { renderChart } from './chart-svg'
import { readSheetDrawings, type SheetDrawing } from './drawings'
import { MAX_COL, MAX_ROWS } from './limits'
import { formatGeneral } from './numfmt'
import { hfFor, pageSetup, pageSize, parseHeaderFooter, printNames, type HfRun, type PageSetup } from './pagesetup'
import type { CellCss, CellOut, Merge, TextRun } from './types'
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
}

/** pages a workbook is printed on, at most: a sheet of a million rows would make tens of thousands */
export const MAX_PAGES = 10_000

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
  const drawers: SheetDrawer[] = []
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
  let index = 0
  let number = 1
  for (const d of drawers) {
    if (d.plan.setup.firstPage !== undefined) number = d.plan.setup.firstPage
    for (let i = 0; i < d.plan.pages.length; i++, index++, number++) {
      if (only && !only(index)) continue
      const page = await d.page(i, { number, total: count, nth: i })
      if (i === 0) page.title = d.plan.name
      pages.push(page)
    }
    d.release()
  }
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
  private drawings: SheetDrawing[] = []
  private drawn = new Map<SheetDrawing, Promise<DrawItem[]>>()
  private images = new Map<string, Promise<ImageData | null>>()
  private missed = new Set<string>()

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
    for (const ci of d.colInfo) {
      const hi = Math.min(ci.max, MAX_COL - 1)
      const style = ci.x?.style !== undefined ? Number(ci.x.style) : 0
      for (let c = ci.min; c <= hi; c++) {
        this.colAxis.set(c, ci.w)
        if (style > 0) this.colStyles.set(c, style)
        else this.colStyles.delete(c)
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
    const setup = pageSetup(d.page, d.shifts)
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

  private warn(text: string) {
    this.opts.onWarning?.(text)
  }

  /** the rows read for the pages drawn so far are let go */
  release() {
    this.rowCache.clear()
    this.drawn.clear()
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
            cells.set(c[0], c)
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
    for (let a = 0; a <= last; a += 2000) {
      const block = await this.wb.block(this.sheet, a, Math.min(last, a + 1999) + 1)
      for (const row of block.rows) {
        let tail: CellOut | undefined
        for (const c of row.cells) {
          if (c[1] !== '' || this.shows(c[2])) add(row.r, c[0])
          if (c[1] !== '') tail = c
        }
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
    }
    // text running on past the last column is printed whole, as Excel prints it: the columns it runs over are printed
    for (const { r, cell } of tails) {
      const c = cell[0]
      if (c < c1 - SPILL_COLS || this.merges.some((m) => m.r0 <= r && m.r1 >= r && m.c0 <= c && m.c1 >= c)) continue
      const style = this.runStyle(this.styles[cell[2]] ?? {}, cell[4])
      // (a guess first: most texts fit their cell, and are not measured)
      if (cell[1].length * style.size * 0.7 <= this.colAxis.size(c) - 2 * PAD_X) continue
      const wide = Math.max(...(await Promise.all(cell[1].split(/\r\n|\n|\r/).map((line) => this.width(line, style))))) + 2 * PAD_X
      let reach = c
      for (let x = this.colAxis.size(c); x < wide && reach < Math.min(MAX_COL - 1, c + SPILL_COLS); ) x += this.colAxis.size(++reach)
      if (reach > c1) c1 = reach
    }
    return r1 < 0 ? undefined : { r0, c0, r1, c1 }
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

  private layout(name: string, setup: PageSetup, areas: Merge[], max: number, titleRows?: [number, number], titleCols?: [number, number]): SheetPlan {
    const headW = setup.headings ? this.headingWidth(areas) : 0
    const headH = setup.headings ? this.rowAxis.def : 0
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
    const bodyH = this.span(this.rowAxis, p.body.r0, p.body.r1)
    // the page's cells: what is repeated, then its own, side by side (sheet px, before the scale)
    const W = headW + tcW + bodyW
    const H = headH + trH + bodyH
    const roomW = pw - m.left - m.right
    const roomH = ph - m.top - m.bottom
    const ox = m.left + (setup.hCenter ? Math.max(0, (roomW - W * s) / 2) : 0)
    const oy = m.top + (setup.vCenter ? Math.max(0, (roomH - H * s) / 2) : 0)

    // rows the page reads: its own, the repeated ones, and the first rows of the merged cells over them
    const need: [number, number][] = [[p.body.r0, p.body.r1]]
    if (tr) need.push(tr)
    for (const mg of this.merges) if (mg.r0 < p.body.r0 && mg.r1 >= p.body.r0) need.push([mg.r0, mg.r0])
    // (the rows of the pages before are let go: a long sheet is not held whole)
    if (this.rowCache.size > MAX_CACHED_ROWS) this.rowCache.clear()
    for (const [a, b] of need) await this.load(a, b)

    const spill: [number, number] = [p.area.c0, p.area.c1]
    const items: DrawItem[] = []
    const block = async (rows: [number, number], cols: [number, number], x: number, y: number, body: boolean) => {
      const w = this.span(this.colAxis, cols[0], cols[1])
      const h = this.span(this.rowAxis, rows[0], rows[1])
      if (w <= 0 || h <= 0) return
      const inner = await this.region({ r0: rows[0], r1: rows[1], c0: cols[0], c1: cols[1] }, spill, setup.gridLines)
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

    const page: DrawItem[] = [{ t: 'path', d: rectPath(0, 0, pw, ph), fill: { t: 'color', color: { r: 255, g: 255, b: 255, a: 1 } } }]
    page.push({ t: 'group', transform: multiply(scaleM(s), translate(ox, oy)), items })
    page.push(...(await this.headerFooter(num, pw, ph)))
    return { w: pw, h: ph, items: page }
  }

  /** the column letters over the page's cells and the row numbers left of them, in boxes */
  private async headings(p: PagePlan, headW: number, headH: number): Promise<DrawItem[]> {
    const out: DrawItem[] = []
    const line = (x0: number, y0: number, x1: number, y1: number) => out.push({ t: 'path', d: [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }], stroke: { paint: { t: 'color', color: GRID }, width: 0.75 } })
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
  private async region(b: Band, spill: [number, number], grid: boolean): Promise<DrawItem[]> {
    const x0 = this.colAxis.pos(b.c0)
    const y0 = this.rowAxis.pos(b.r0)
    const X = (c: number) => this.colAxis.pos(c) - x0
    const Y = (r: number) => this.rowAxis.pos(r) - y0
    const fills: DrawItem[] = []
    const texts: DrawItem[] = []
    const borders: DrawItem[] = []
    const lines: DrawItem[] = []
    const key = (r: number, c: number) => r * MAX_COL + c
    const covered = new Map<number, Merge>()
    const anchors: Merge[] = []
    // the merged cells over the region, and those beside it, which stop text running over it
    for (const m of this.merges) {
      if (m.r1 < b.r0 || m.r0 > b.r1 || m.c1 < b.c0 - SPILL_COLS || m.c0 > b.c1 + SPILL_COLS) continue
      if (m.c1 >= b.c0 && m.c0 <= b.c1) anchors.push(m)
      for (let r = Math.max(m.r0, b.r0); r <= Math.min(m.r1, b.r1); r++) for (let c = Math.max(m.c0, b.c0 - SPILL_COLS); c <= Math.min(m.c1, b.c1 + SPILL_COLS); c++) covered.set(key(r, c), m)
    }
    const styleAt = (c: number, row: Row) => {
      const cell = row.cells.get(c)
      return cell ? cell[2] : (row.s ?? this.colStyles.get(c) ?? 0)
    }
    /** vertical gridlines a text runs over, by row: the x of each */
    const hiddenLines = new Map<number, Set<number>>()

    // merged cells: their first cell's fill and text over the whole of them, borders around them
    for (const m of anchors) {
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
      // the edges of a merged cell: each place along an edge gives its own border, the first cell's stands in for the others
      const sideOf = (r: number, c: number, side: 'borderTop' | 'borderBottom' | 'borderLeft' | 'borderRight') => {
        const rr = this.rowCache.get(r)
        const css2 = rr ? this.styles[styleAt(c, rr)] : undefined
        return parseBorder(css2?.[side]) ?? parseBorder(css[side])
      }
      for (const c of this.colAxis.shown(Math.max(m.c0, b.c0 - 1), Math.min(m.c1, b.c1 + 1))) {
        this.edge(borders, sideOf(m.r0, c, 'borderTop'), X(c), y, X(c + 1), y)
        this.edge(borders, sideOf(m.r1, c, 'borderBottom'), X(c), y + h, X(c + 1), y + h)
      }
      for (const r of this.rowAxis.shown(Math.max(m.r0, b.r0), Math.min(m.r1, b.r1))) {
        this.edge(borders, sideOf(r, m.c0, 'borderLeft'), x, Y(r), x, Y(r + 1))
        this.edge(borders, sideOf(r, m.c1, 'borderRight'), x + w, Y(r), x + w, Y(r + 1))
      }
      borders.push(...this.diagonals(css, x, y, w, h))
    }

    for (const r of this.rowAxis.shown(b.r0, b.r1)) {
      const row = this.row(r)
      const y = Y(r)
      const h = this.rowAxis.size(r)
      for (const c of this.colAxis.shown(b.c0, b.c1)) {
        if (covered.has(key(r, c))) continue
        const si = styleAt(c, row)
        const css = this.styles[si]
        if (!css) continue
        const x = X(c)
        const w = this.colAxis.size(c)
        fills.push(...this.fill(css, x, y, w, h))
        this.edge(borders, parseBorder(css.borderTop), x, y, x + w, y)
        this.edge(borders, parseBorder(css.borderBottom), x, y + h, x + w, y + h)
        this.edge(borders, parseBorder(css.borderLeft), x, y, x, y + h)
        this.edge(borders, parseBorder(css.borderRight), x + w, y, x + w, y + h)
        borders.push(...this.diagonals(css, x, y, w, h))
      }
      // the row's text: its cells in the region, and those beside it that run over it
      // (the region's own cells always, those beside it within `spill`: repeated columns may lie outside the print area)
      const lo = Math.min(b.c0, Math.max(spill[0], b.c0 - SPILL_COLS))
      const hi = Math.max(b.c1, Math.min(spill[1], b.c1 + SPILL_COLS))
      const filled = row.filled.filter((c) => c >= lo && c <= hi && !covered.has(key(r, c)))
      for (let k = 0; k < filled.length; k++) {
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
        // a cell off the region matters only when its text can reach it
        if (!own && (c < b.c0 ? right < b.c0 : left > b.c1)) continue
        const { items, reach } = await this.cellText(cell, css, X(c), y, w, h, { x0: X(left), x1: X(right + 1) })
        texts.push(...items)
        if (grid && reach) {
          let set = hiddenLines.get(r)
          if (!set) hiddenLines.set(r, (set = new Set()))
          for (let cc = left + 1; cc <= right; cc++) if (X(cc) > reach[0] + 0.5 && X(cc) < reach[1] - 0.5) set.add(cc)
        }
      }
    }

    if (grid) {
      const stroke: StrokeStyle = { paint: { t: 'color', color: GRID }, width: 0.75 }
      const seg = (x0: number, y0: number, x1: number, y1: number) => lines.push({ t: 'path', d: [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }], stroke })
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
          seg(X(c), y, X(c), y + h)
        }
        if (b.c1 + 1 < MAX_COL && this.colAxis.size(b.c1 + 1) === 0) seg(X(b.c1 + 1), y, X(b.c1 + 1), y + h)
      }
      for (const c of this.colAxis.shown(b.c0, b.c1)) {
        const x = X(c)
        const w = this.colAxis.size(c)
        for (let r = b.r0; r <= b.r1 + 1; r++) {
          if (r <= b.r1 && this.rowAxis.size(r) === 0) continue
          const m = r <= b.r1 ? inMerge(r, c) : undefined
          if (m && m.r0 < r) continue
          seg(x, Y(r), x + w, Y(r))
        }
      }
    }
    return [...fills, ...lines, ...texts, ...borders]
  }

  private fill(css: CellCss, x: number, y: number, w: number, h: number): DrawItem[] {
    const bg = css.background
    if (typeof bg !== 'string') return []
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
    const paint = { t: 'color' as const, color: b.color }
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
      const color = parseColor(m[3]) ?? BLACK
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
    const ink = parseColor((own && run?.color) || color || (css.color as string | undefined) || (this.base.color as string | undefined)) ?? BLACK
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
  private async cellText(cell: CellOut, css: CellCss, x: number, y: number, w: number, h: number, run: { x0: number; x1: number } | null): Promise<{ items: DrawItem[]; reach?: [number, number] }> {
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
      // tilted text runs out to the right, over the cells beside it, not up or down
      const tilt = Math.abs(rot) < 90 && align === 'left'
      return { items: [clipped([{ t: 'group', transform: m, items: out.items }], x, tilt ? x + w + 4000 : x + w)] }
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
    const field = (r: HfRun): string => {
      switch (r.field) {
        case 'page':
          return String(num.number + (r.add ?? 0))
        case 'pages':
          return String(num.total)
        case 'date':
          return safe(() => date.toLocaleDateString(locale), date.toISOString().slice(0, 10))
        case 'time':
          return safe(() => date.toLocaleTimeString(locale, { hour: 'numeric', minute: '2-digit' }), date.toISOString().slice(11, 16))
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
      const parts = parseHeaderFooter(text)
      for (const side of ['left', 'center', 'right'] as const) {
        const runs = parts[side]
        if (!runs.length) continue
        const paras: ParaSpec[] = []
        let cur: ParaSpec['runs'] = []
        let size = basePt * (4 / 3) * factor
        const para = (): ParaSpec => ({ runs: cur, align: side, marL: 0, indent: 0, lineMult: LINE, before: 0, after: 0, emptySize: size })
        for (const r of runs) {
          const st: RunStyle = {
            font: (r.font ? cssFont(r.font) : undefined) ?? (this.base.fontFamily as string | undefined) ?? 'sans-serif',
            size: (r.size ?? basePt) * (4 / 3) * factor,
            color: parseColor(r.color) ?? BLACK,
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
        const laid = await layoutParagraphs(this.opts.fonts, paras, Math.max(1, right - left), { wrap: true, onMissing: (f) => this.missing(f) })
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

  private image(target: string): Promise<ImageData | null> {
    let p = this.images.get(target)
    if (!p) {
      p = Promise.resolve()
        .then(() => this.opts.part(target))
        .then(
          (bytes) => {
            if (!bytes) return null
            const kind = sniffImage(bytes)
            return { bytes, type: kind ? `image/${kind === 'svg' ? 'svg+xml' : kind}` : 'application/octet-stream', key: target }
          },
          (e: unknown) => {
            this.warn(`A picture could not be read: ${e instanceof Error ? e.message : String(e)}`)
            return null
          },
        )
      this.images.set(target, p)
    }
    return p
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

/** `1px solid #000` as styles.ts writes a border */
function parseBorder(v: string | number | undefined): Border | undefined {
  if (typeof v !== 'string') return undefined
  const m = /^([\d.]+)px (solid|dashed|dotted|double) (.+)$/.exec(v.trim())
  if (!m) return undefined
  return { w: Number(m[1]), style: m[2], color: parseColor(m[3]) ?? BLACK }
}

function safe(fn: () => string, dflt: string): string {
  try {
    return fn()
  } catch {
    return dflt
  }
}
