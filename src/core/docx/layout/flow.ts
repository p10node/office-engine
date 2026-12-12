/**
 * A Word document's body flowed into pages (#48): sections with their page setup, text columns, headers and footers
 * (first, even, odd), footnotes at the foot of the page and endnotes after the body, floating pictures and text boxes
 * that text goes around, page borders, and fields worked out where they land (PAGE, NUMPAGES, SECTIONPAGES, PAGEREF,
 * DATE). Paragraphs are cut between lines and tables between rows (inside a row where Word would), by the keep rules
 * `paginate.ts` applies to the view: widow / orphan control, keep lines together, keep with next, repeated header rows.
 */
import { rectPath } from '../../draw/path'
import type { DrawItem, Page, Seg } from '../../draw/types'
import { formatNumber } from '../numbering'
import type { Block, DocxMeta, Float, NoteRef, PageSetup, Paragraph, SectExtra, Table } from '../types'
import { borderLine, drawPara, paraBox, partH, stack, tableBox, type PBox, type Sink, type Stack, type TBox } from './blocks'
import type { Env, FieldValues } from './env'
import { formatDate } from './fields'
import { breakPara, measurePara, PX, sameWidths, type FloatObj, type Room } from './para'

export interface FlowInput {
  blocks: Block[]
  meta: DocxMeta
  /** a header / footer part's blocks by relationship id */
  hf(id: string): Promise<Block[] | undefined>
  /** footnotes and endnotes by id */
  notes: { foot: Map<string, Block[]>; end: Map<string, Block[]> }
}

export interface FlowOptions {
  /** the date DATE and TIME fields show (default now) */
  now?: Date
}

interface Section {
  blocks: Block[]
  page: PageSetup
  sx?: SectExtra
  /** how it starts after the one before: 'nextPage', 'continuous', 'evenPage', 'oddPage', 'nextColumn' */
  kind: string
  /** header / footer ids in effect (inherited from the sections before) */
  hf: SectExtra['hf']
}

interface Frame {
  x: number
  w: number
  top: number
}

interface Placed {
  x: number
  y: number
  w: number
  h: number
  fl: Float
}

interface PageState {
  sec: number
  setup: PageSetup
  /** the page's index in the document, its index in its section, its number as shown */
  index: number
  inSection: number
  number: number
  /** the header / footer kind it shows */
  hfKind: 'first' | 'even' | 'default'
  /** body bounds (px) */
  top: number
  bottom: number
  frames: Frame[]
  col: number
  y: number
  /** the lowest the text reached in each column */
  used: number[]
  floats: Placed[]
  notes: NoteRef[]
  notesH: number
  body: DrawItem[]
  back: DrawItem[]
  front: DrawItem[]
  anchors: { name: string; y: number }[]
  outline: { title: string; level: number; y: number }[]
  /** something is on the page: a page break before a paragraph is not one more page */
  content: boolean
  /** in text columns: what was placed, line by line and row by row (columns are balanced from it) */
  units: Unit[]
  /** the first unit of the columns of the section on the page */
  region: number
  /** the sections whose text is on the page */
  secs: Set<number>
  /** the header's and the footer's heights the text was placed by */
  hfH: [number, number]
}

interface Unit {
  col: number
  y: number
  h: number
  /** its drawing commands, anchors and outline entries: [from, to) of the page's */
  items: [number, number]
  anchors: [number, number]
  outline: [number, number]
}

/** what a pass found: what the next pass shows in NUMPAGES, SECTIONPAGES, PAGEREF */
interface Known {
  pages: number
  /** pages of each section */
  sectionPages: number[]
  /** each bookmark's page: [section, number shown] */
  bookmarks: Map<string, [number, number]>
}

const LIMIT_PAGES = 100_000

/** the number format a field's switch asks for, else the section's */
function numFormat(instr: string | undefined, fmt: string | undefined): string {
  const m = /\\\*\s*(\w+)/.exec(instr ?? '')
  const sw = m?.[1]
  if (sw) {
    if (sw === 'roman') return 'lowerRoman'
    if (sw === 'ROMAN' || sw === 'Roman') return 'upperRoman'
    if (sw === 'alphabetic') return 'lowerLetter'
    if (sw === 'ALPHABETIC' || sw === 'Alphabetic') return 'upperLetter'
    if (/^arabicdash$/i.test(sw)) return 'numberInDash'
    if (/^arabic$/i.test(sw)) return 'decimal'
    if (/^cardtext$/i.test(sw)) return 'cardinalText'
    if (/^ordtext$/i.test(sw)) return 'ordinalText'
    if (/^ordinal$/i.test(sw)) return 'ordinal'
  }
  return fmt ?? 'decimal'
}

export function pageNumber(n: number, fmt: string): string {
  if (fmt === 'numberInDash') return `- ${n} -`
  if (fmt === 'decimal' || n <= 0) return String(n)
  return formatNumber(n, fmt)
}

/** Flows a document into pages of drawing commands. */
export async function flow(env: Env, input: FlowInput, opts: FlowOptions = {}): Promise<Page[]> {
  const sections = sectionsOf(input)
  // the fields of the body that need what a whole pass finds: a second pass shows them (a third when pages moved)
  const late = input.blocks.some(function has(b: Block): boolean {
    if (b.t === 'p') return b.runs.some((x) => (x.t === 'field' && x.kind === 'NUMPAGES') || ((x.t === 'text' || x.t === 'ref') && !!x.fld && /^\s*PAGEREF/i.test(x.fld)) || (x.t === 'box' && x.blocks.some(has)))
    if (b.t === 'tbl') return b.rows.some((r) => r.cells.some((c) => c.blocks.some(has)))
    return false
  })
  let known: Known | undefined
  let pages: Page[] = []
  for (let pass = 0; pass < 3; pass++) {
    const f = new Flow(env, input, sections, known, opts)
    const res = await f.run()
    pages = res.pages
    const before = known
    known = res.known
    // (another pass when the body shows what a pass finds, or a header / footer of the pages known is of another height)
    if (!late && !res.hfMoved) break
    if (before && before.pages === known.pages && sameBookmarks(before.bookmarks, known.bookmarks) && !res.hfMoved) break
  }
  return pages
}

function sameBookmarks(a: Map<string, [number, number]>, b: Map<string, [number, number]>) {
  if (a.size !== b.size) return false
  for (const [k, v] of a) {
    const w = b.get(k)
    if (!w || w[1] !== v[1]) return false
  }
  return true
}

function sectionsOf(input: FlowInput): Section[] {
  const out: Section[] = []
  let cur: Block[] = []
  let hf: SectExtra['hf'] = {}
  const push = (page: PageSetup, sx: SectExtra | undefined, kind: string) => {
    hf = { ...hf, ...(sx?.hf ?? {}) }
    out.push({ blocks: cur, page, sx, kind, hf })
    cur = []
  }
  for (const b of input.blocks) {
    if (b.t === 'sect') push(b.page, b.sx, b.kind)
    else cur.push(b)
  }
  const meta = input.meta
  // (the last section is the body's: its blocks may be none when the document ends with a section break)
  if (cur.length || !out.length) push(meta.page, meta.sx, meta.sectKind ?? 'nextPage')
  else if (meta.sx) out[out.length - 1].hf = { ...out[out.length - 1].hf }
  return out
}

class Flow {
  pages: PageState[] = []
  page!: PageState
  /** the bookmarks met, by name: [section, page number] */
  bookmarks = new Map<string, [number, number]>()
  private noteStacks = new Map<string, Stack>()
  private hfCache = new Map<string, Block[] | undefined>()
  private now: Date

  constructor(
    private env: Env,
    private input: FlowInput,
    private sections: Section[],
    private known: Known | undefined,
    opts: FlowOptions,
  ) {
    this.now = opts.now ?? new Date()
  }

  /**
   * The field values of a page; `sec`: the section of the text they are in (a continuous section's on a page another
   * section began), default the page's
   */
  fields(page: PageState | undefined, sec = page?.sec ?? 0): FieldValues {
    const sx = this.sections[sec]?.sx
    return {
      page: (instr) => pageNumber(page?.number ?? 1, numFormat(instr, sx?.pgFmt)),
      pages: (instr) => pageNumber(this.known?.pages ?? Math.max(1, this.pages.length), numFormat(instr, undefined)),
      sectionPages: (instr) => pageNumber(page ? (this.known?.sectionPages[sec] ?? page.inSection + 1) : 1, numFormat(instr, undefined)),
      late: (instr, cached) => {
        const m = /^\s*PAGEREF\s+("?)([^"\s\\]+)\1/i.exec(instr)
        if (m) {
          const at = this.known?.bookmarks.get(m[2])
          if (!at) return undefined
          return pageNumber(at[1], numFormat(instr, this.sections[at[0]]?.sx?.pgFmt))
        }
        if (/^\s*(DATE|TIME)\b/i.test(instr)) return formatDate(this.now, instr) ?? cached
        return undefined
      },
    }
  }

  /** a header or footer drawn with the pages known is not as high as when the text was placed */
  hfMoved = false

  async run(): Promise<{ pages: Page[]; known: Known; hfMoved: boolean }> {
    for (let s = 0; s < this.sections.length; s++) {
      const sec = this.sections[s]
      if (s === 0) await this.newPage(s)
      else await this.startSection(s)
      const blocks = sec.blocks
      for (let i = 0; i < blocks.length; i++) {
        const b = blocks[i]
        if (b.t === 'p') i = await this.placeParas(blocks, i)
        else if (b.t === 'tbl') await this.placeTable(b)
      }
    }
    await this.endnotes()
    const sectionPages: number[] = this.sections.map(() => 0)
    // (a page is one of each section whose text is on it)
    for (const p of this.pages) for (const s of p.secs) sectionPages[s]++
    const known: Known = { pages: this.pages.length, sectionPages, bookmarks: this.bookmarks }
    // (the header and footer are drawn once the pages are known: NUMPAGES)
    const saved = this.known
    this.known = known
    const pages: Page[] = []
    for (const p of this.pages) pages.push(await this.finish(p))
    // links to bookmarks go to the page and place of the bookmark (its first); one to a bookmark of no page is left out
    const marks = new Map<string, { page: number; y: number }>()
    this.pages.forEach((p, i) => p.anchors.forEach((a) => marks.has(a.name) || marks.set(a.name, { page: i, y: a.y })))
    for (const p of pages) p.items = linksTo(p.items, marks)
    this.known = saved
    return { pages, known, hfMoved: this.hfMoved }
  }

  // ---- pages ------------------------------------------------------------------

  private async hfBlocks(id: string | undefined): Promise<Block[] | undefined> {
    if (!id) return undefined
    if (!this.hfCache.has(id)) this.hfCache.set(id, await this.input.hf(id))
    return this.hfCache.get(id)
  }

  /** the header and footer ids a page shows */
  private hfIds(sec: number, kind: PageState['hfKind']): { header?: string; footer?: string } {
    const hf = this.sections[sec].hf
    if (kind === 'first') return { header: hf.firstHeader, footer: hf.firstFooter }
    if (kind === 'even') return { header: hf.evenHeader, footer: hf.evenFooter }
    return { header: hf.header, footer: hf.footer }
  }

  private async hfStack(id: string | undefined, setup: PageSetup, page: PageState | undefined): Promise<Stack | undefined> {
    const blocks = await this.hfBlocks(id)
    if (!blocks?.length) return undefined
    return stack(this.env, blocks, Math.max(1, (setup.w - setup.ml - setup.mr) * PX), this.fields(page))
  }

  private async newPage(sec: number, blank = false): Promise<PageState> {
    if (this.pages.length >= LIMIT_PAGES) throw new Error(`The document has more than ${LIMIT_PAGES} pages`)
    const section = this.sections[sec]
    const setup = section.page
    const prev = this.page as PageState | undefined
    const firstOfSection = !prev || prev.sec !== sec
    const inSection = firstOfSection ? 0 : prev.inSection + 1
    const number = firstOfSection && section.sx?.pgStart !== undefined ? section.sx.pgStart : (prev?.number ?? 0) + 1
    const hfKind: PageState['hfKind'] = inSection === 0 && section.sx?.titlePg ? 'first' : this.input.meta.evenOdd && number % 2 === 0 ? 'even' : 'default'
    const page: PageState = {
      sec, setup, index: this.pages.length, inSection, number, hfKind, top: 0, bottom: 0, frames: [], col: 0, y: 0, used: [], floats: [], notes: [], notesH: 0,
      body: [], back: [], front: [], anchors: [], outline: [], content: blank, units: [], region: 0, secs: new Set([sec]), hfH: [0, 0],
    }
    // the body starts below the header and ends above the footer when they reach past the margins
    const ids = this.hfIds(sec, hfKind)
    const head = await this.hfStack(ids.header, setup, page)
    const foot = await this.hfStack(ids.footer, setup, page)
    page.hfH = [head?.h ?? 0, foot?.h ?? 0]
    page.top = Math.max(setup.mt * PX, head ? setup.header * PX + head.h : 0)
    page.bottom = Math.min((setup.h - setup.mb) * PX, foot ? (setup.h - setup.footer) * PX - foot.h : Infinity)
    if (page.bottom - page.top < 24) page.bottom = page.top + 24
    this.frames(page, page.top)
    this.pages.push(page)
    this.page = page
    return page
  }

  /** the text columns of the page from `top` down (a continuous section starts its own below what is there) */
  private frames(page: PageState, top: number) {
    const s = page.setup
    const n = Math.max(1, Math.min(s.cols ?? 1, 12))
    const gap = n > 1 ? (s.colGap ?? 36) * PX : 0
    const width = (s.w - s.ml - s.mr) * PX
    const w = Math.max(1, (width - gap * (n - 1)) / n)
    page.frames = Array.from({ length: n }, (_, k) => ({ x: s.ml * PX + k * (w + gap), w, top }))
    page.col = 0
    page.y = top
    page.used = page.frames.map(() => top)
    page.region = page.units.length
  }

  /** something of the text is on the page: the page is one of its section's (SECTIONPAGES) */
  private mark(page: PageState) {
    page.content = true
    page.secs.add(this.curSec())
  }

  /** draws something `fn` places in the column (its height), kept as a unit when the page has text columns */
  private placed(fn: () => number): number {
    const page = this.page
    const at = [page.body.length, page.anchors.length, page.outline.length]
    const y = page.y
    const h = fn()
    if (page.frames.length > 1) page.units.push({ col: page.col, y, h, items: [at[0], page.body.length], anchors: [at[1], page.anchors.length], outline: [at[2], page.outline.length] })
    return h
  }

  /**
   * The columns of a section that a continuous break ends are balanced, as Word balances them: what the section put
   * on the page is spread over its columns, as short as they can be.
   */
  private balance(page: PageState) {
    const n = page.frames.length
    const units = page.units.slice(page.region).filter((u) => u.h > 0 || u.items[1] > u.items[0])
    if (n < 2 || units.length < 2) return
    const top = page.frames[0].top
    const fits = (t: number) => {
      let col = 0
      let y = 0
      for (const u of units) {
        if (y > 0 && y + u.h > t + 0.01) (col++, (y = 0))
        if (col >= n) return false
        y += u.h
      }
      return true
    }
    let lo = Math.max(...units.map((u) => u.h))
    let hi = units.reduce((a, u) => a + u.h, 0)
    if (!fits(hi)) return
    for (let k = 0; k < 40 && hi - lo > 0.5; k++) {
      const mid = (lo + hi) / 2
      if (fits(mid)) hi = mid
      else lo = mid
    }
    let col = 0
    let y = 0
    let bottom = top
    for (const u of units) {
      if (y > 0 && y + u.h > hi + 0.01) (col++, (y = 0))
      const dx = page.frames[col].x - page.frames[u.col].x
      const dy = top + y - u.y
      if (dx || dy) {
        shift(page.body, u.items[0], u.items[1], dx, dy)
        for (let a = u.anchors[0]; a < u.anchors[1]; a++) page.anchors[a].y += dy
        for (let o = u.outline[0]; o < u.outline[1]; o++) page.outline[o].y += dy
      }
      u.col = col
      u.y = top + y
      y += u.h
      bottom = Math.max(bottom, top + y)
    }
    page.y = bottom
    page.used = page.used.map(() => bottom)
  }

  private async startSection(s: number) {
    const sec = this.sections[s]
    const page = this.page
    const same = page.setup.w === sec.page.w && page.setup.h === sec.page.h
    if (sec.kind === 'continuous' && same) {
      // on the page as it is, below what is there (the columns before balanced), in the new section's columns
      page.used[page.col] = Math.max(page.used[page.col], page.y)
      this.balance(page)
      const top = Math.max(page.y, ...page.used)
      // (no room left under it: the section starts on the next page)
      if (top > page.bottom - page.notesH - 1) {
        await this.newPage(s)
        return
      }
      page.setup = { ...sec.page, mt: page.setup.mt, mb: page.setup.mb, header: page.setup.header, footer: page.setup.footer }
      this.frames(page, top)
      this.sectionOf.set(page, s)
      return
    }
    if (sec.kind === 'nextColumn' && same && page.col + 1 < page.frames.length) {
      // (its text goes on in the next column; the pages after it are the new section's)
      this.nextColumn()
      this.sectionOf.set(page, s)
      return
    }
    await this.newPage(s)
    // a section on an even or odd page: a blank page between when it would not be
    const want = sec.kind === 'evenPage' ? 0 : sec.kind === 'oddPage' ? 1 : -1
    if (want >= 0 && this.page.number % 2 !== want) {
      this.page.content = true
      await this.newPage(s)
    }
  }

  /** the sections continuous breaks brought onto a page that began in another (their text's section) */
  private sectionOf = new WeakMap<PageState, number>()

  /** the section whose blocks are being placed */
  private curSec(): number {
    return this.sectionOf.get(this.page) ?? this.page.sec
  }

  private nextColumn() {
    const page = this.page
    page.used[page.col] = Math.max(page.used[page.col], page.y)
    page.col++
    page.y = page.frames[page.col].top
  }

  /** the rest of the column or page is left empty: the next column, else a new page */
  private async advance() {
    const page = this.page
    if (page.col + 1 < page.frames.length) this.nextColumn()
    else {
      page.used[page.col] = Math.max(page.used[page.col], page.y)
      await this.newPage(this.curSec())
    }
  }

  private get frame(): Frame {
    return this.page.frames[this.page.col]
  }

  /** the bottom of the text in the column: above the page's footnotes */
  private get bottom(): number {
    return this.page.bottom - this.page.notesH
  }

  /** the room in the column below y */
  private get room(): number {
    return this.bottom - this.page.y
  }

  /**
   * Nothing is placed yet in a column that starts at the top of the page: what does not fit goes on it anyway (in a
   * column a continuous section begins lower down, it goes on in the next column or page instead)
   */
  private get atTop(): boolean {
    return this.page.y <= this.frame.top + 0.01 && this.frame.top <= this.page.top + 0.01
  }

  // ---- floats -------------------------------------------------------------------

  /** where a float stands on the page: the frames its position is from */
  private floatBox(fo: FloatObj, colX: number, colW: number, paraTop: number, page: PageState): Placed {
    const fl = fo.inl.fl!
    const s = page.setup
    const W = s.w * PX
    const H = s.h * PX
    const ml = s.ml * PX
    const mr = s.mr * PX
    const mt = s.mt * PX
    const mb = s.mb * PX
    const h = { page: [0, W], margin: [ml, W - ml - mr], column: [colX, colW], character: [colX, colW], text: [colX, colW], char: [colX, colW], leftMargin: [0, ml], rightMargin: [W - mr, mr], insideMargin: [0, ml], outsideMargin: [W - mr, mr] } as Record<string, [number, number]>
    const v = { page: [0, H], margin: [mt, H - mt - mb], paragraph: [paraTop, 0], line: [paraTop, 0], text: [paraTop, 0], topMargin: [0, mt], bottomMargin: [H - mb, mb], insideMargin: [0, mt], outsideMargin: [H - mb, mb] } as Record<string, [number, number]>
    const [hx, hw] = h[fl.hRel] ?? h.column
    const [vy, vh] = v[fl.vRel] ?? v.paragraph
    const al = (a: string | undefined, start: number, size: number, w: number, off: number) =>
      a === 'center' ? start + (size - w) / 2 : a === 'right' || a === 'bottom' || a === 'outside' ? start + size - w : a === 'left' || a === 'top' || a === 'inside' ? start : start + off
    let x = al(fl.hAlign, hx, hw, fo.w, fl.x * PX)
    let y = al(fl.vAlign, vy, vh, fo.h, fl.y * PX)
    // (a float of a paragraph stays on its page)
    if ((fl.vRel === 'paragraph' || fl.vRel === 'line' || fl.vRel === 'text') && y + fo.h > H) y = Math.max(0, H - fo.h)
    if (x + fo.w > W && fl.hRel !== 'page') x = Math.max(0, W - fo.w)
    return { x, y, w: fo.w, h: fo.h, fl }
  }

  /** places a float on the page: drawn behind or in front of the text, and kept clear when text goes around it */
  private putFloat(fo: FloatObj, colX: number, colW: number, paraTop: number, page: PageState, wraps = true): Placed {
    const box = this.floatBox(fo, colX, colW, paraTop, page)
    const out: DrawItem[] = []
    fo.draw(box.x, box.y, out)
    for (const it of out) (box.fl.behind ? page.back : page.front).push(it)
    if (wraps && box.fl.wrap !== 'none') page.floats.push(box)
    return box
  }

  /** where a line from `top` (h high) can go in a column: beside the floats text goes around, or below them */
  private roomAt(page: PageState, frame: Frame, top: number, h: number): Room {
    let y = top
    for (let guard = 0; guard < 50; guard++) {
      let lo = frame.x
      let hi = frame.x + frame.w
      let below = -Infinity
      const blocked: [number, number][] = []
      for (const f of page.floats) {
        const [dt, dr, db, dl] = f.fl.dist.map((d) => d * PX)
        if (y + h <= f.y - dt || y >= f.y + f.h + db) continue
        if (f.x + f.w + dr <= frame.x || f.x - dl >= frame.x + frame.w) continue
        below = Math.max(below, f.y + f.h + db)
        if (f.fl.wrap === 'topAndBottom') {
          blocked.push([frame.x, frame.x + frame.w])
          continue
        }
        blocked.push([f.x - dl, f.x + f.w + dr])
      }
      if (!blocked.length) return { x: 0, w: frame.w, top: y }
      // the widest stretch the floats leave
      blocked.sort((a, b) => a[0] - b[0])
      let best: [number, number] = [0, 0]
      let at = lo
      for (const [a, b] of blocked) {
        if (a > at && a - at > best[1] - best[0]) best = [at, Math.min(a, hi)]
        at = Math.max(at, b)
      }
      if (hi - at > best[1] - best[0]) best = [at, hi]
      // (a stretch narrower than an inch is skipped: the line goes below the floats)
      if (best[1] - best[0] >= Math.min(96, frame.w / 3)) return { x: best[0] - frame.x, w: best[1] - best[0], top: y }
      if (!(below > y)) return { x: 0, w: frame.w, top: y }
      y = below
      lo = frame.x
      void lo
    }
    return { x: 0, w: frame.w, top: y }
  }

  // ---- paragraphs ---------------------------------------------------------------

  private async box(p: Paragraph, blocks: Block[], i: number, frame: Frame, top: number | null): Promise<PBox> {
    const page = this.page
    const room = top !== null && page.floats.length ? (t: number, h: number) => {
      const r = this.roomAt(page, frame, top + t, h)
      return { ...r, top: r.top - top }
    } : undefined
    return paraBox(this.env, p, frame.w, this.fields(page, this.curSec()), blocks[i - 1], blocks[i + 1], room)
  }

  /** the smallest first part of a block the keep rules allow (whole when it cannot be cut) */
  private async firstPart(blocks: Block[], i: number): Promise<number> {
    const b = blocks[i]
    if (b.t === 'tbl') {
      const tb = await this.tableBox(b)
      let h = 0
      for (let r = 0; r <= Math.min(tb.head, tb.rows.length - 1); r++) h += tb.rows[r].h
      return h
    }
    if (b.t !== 'p') return 0
    const pb = await this.box(b, blocks, i, this.frame, null)
    const n = pb.lines.length
    if (b.ps.keepLines) return partH(pb, 0, n, false)
    const k = b.ps.widowControl !== false ? Math.min(n, n <= 3 ? n : 2) : 1
    return partH(pb, 0, k, false)
  }

  /** blocks of `looseIn` up to `loose`, a chain of keep-with-next paragraphs too long for a page, are cut as any other */
  private loose = -1
  private looseIn: Block[] | null = null

  /** Places paragraph `i` of a section (and returns the index placed last). */
  private async placeParas(blocks: Block[], i: number): Promise<number> {
    const p = blocks[i] as Paragraph
    if (p.pb && this.page.content) await this.newPage(this.curSec())
    let k = 0
    let pb: PBox | null = null
    /** takes the paragraph's floats off the page it leaves */
    let unplace = () => {}
    for (let guard = 0; ; guard++) {
      if (guard > LIMIT_PAGES) throw new Error('A paragraph could not be placed on the pages')
      const page = this.page
      const frame = this.frame
      const top = page.y
      // a paragraph going on on a page of another number shows it there: laid out again with the page's fields (its
      // lines kept where they break the same)
      // (each page's measure walks the paragraph's runs: that is spent from the budget first)
      if (k > 0 && pb && hasFields(p) && this.spend(p.runs.length + (pb.m.segs.length))) {
        // (the lines placed stay; the rest is drawn with the page's values: where they break as before, the lines are
        // kept, else broken again from where the page broke, while the work stays bounded)
        const m = await measurePara(this.env, p, this.fields(page, this.curSec()))
        const was: PBox = pb
        if (m !== was.m && sameWidths(m, was.m)) pb = { ...was, m }
        else if (m !== pb.m && this.spend(textLength(p))) {
          const old: PBox = pb
          const rest = breakPara(m, frame.w, undefined, old.lines[k].from)
          const base: number = old.lines[k].top
          pb = { ...old, m, lines: [...old.lines.slice(0, k), ...rest.map((l) => ({ ...l, top: l.top + base }))] }
        }
      }
      if (k === 0) {
        // its floats first: they stand by the paragraph's top, and its own lines go around them
        const n0 = page.floats.length
        const nf = page.front.length
        const nb = page.back.length
        unplace = () => {
          page.floats.length = n0
          page.front.length = nf
          page.back.length = nb
        }
        for (const fo of (await this.box(p, blocks, i, frame, null)).m.floats) this.putFloat(fo, frame.x, frame.w, top + (p.ps.before ?? 0) * PX, page)
        pb = await this.box(p, blocks, i, frame, top)
        const n = pb.lines.length
        const whole = partH(pb, 0, n, false)
        // keep with next: the chain of paragraphs that keep with the next and the first part of the block after them
        if (p.ps.keepNext && !(this.looseIn === blocks && i <= this.loose) && !this.atTop) {
          let need = 0
          let end = i
          for (; end < blocks.length; end++) {
            const b = blocks[end]
            if (b.t === 'p' && end > i && b.pb) break
            if (end > i && !(b.t === 'p' && b.ps.keepNext)) {
              need += await this.firstPart(blocks, end)
              break
            }
            if (b.t === 'p') {
              const bb = end === i ? pb : await this.box(b, blocks, end, frame, null)
              need += partH(bb, 0, bb.lines.length)
            } else need += await this.firstPart(blocks, end)
            if (need > this.bottom - frame.top) break
          }
          if (need > this.bottom - frame.top) (this.loose = end), (this.looseIn = blocks)
          else if (need > this.room + 0.01) {
            unplace()
            await this.advance()
            continue
          }
        }
        // keep lines together: the whole paragraph on the next page when it fits one
        if (p.ps.keepLines && whole > this.room + 0.01 && !this.atTop && whole <= this.bottom - frame.top) {
          unplace()
          await this.advance()
          continue
        }
      }
      const box = pb!
      const n = box.lines.length
      // the lines that fit, with the footnotes they call
      let j = k
      let notesH = 0
      const notes: NoteRef[] = []
      for (let x = k; x < n; x++) {
        const extra = await this.notesHeight(box.lines[x].notes, notes)
        const h = partH(box, k, x + 1, false)
        if (page.y + h > page.bottom - page.notesH - notesH - extra + 0.01) break
        notesH += extra
        notes.push(...box.lines[x].notes)
        j = x + 1
      }
      if (j < n && box.m.p.ps.widowControl !== false && j > k) {
        // widow / orphan control: not the first line alone at the foot of a page, nor the last alone at the top of the next
        if (k === 0 && j === 1) j = k
        else if (n - j === 1) {
          j--
          if ((k === 0 && j < 2) || j <= k) j = k
        }
      }
      if (j === k) {
        if (!this.atTop) {
          // (moved whole: its floats go with it)
          if (k === 0) unplace()
          await this.advance()
          continue
        }
        // at the top of a page: what does not fit goes on it anyway (the keep rules give way first)
        j = k
        for (let x = k; x < n && partH(box, k, x + 1, false) <= this.room + 0.01; x++) j = x + 1
        if (j === k) j = k + 1
      }
      for (const r of box.lines.slice(k, j).flatMap((l) => l.notes)) await this.addNote(r)
      // (in text columns line by line: columns are balanced by their lines)
      if (page.frames.length > 1) for (let x = k; x < j; x++) page.y += this.placed(() => drawPara(box, x, x + 1, frame.x, page.y, this.sinkOf(page), false))
      else page.y += drawPara(box, k, j, frame.x, page.y, this.sinkOf(page), false)
      this.mark(page)
      if (j === n) break
      k = j
      await this.advance()
    }
    return i
  }

  private sinkOf(page: PageState): Sink {
    return {
      items: page.body,
      back: page.back,
      anchor: (name, y) => {
        page.anchors.push({ name, y })
        if (!this.bookmarks.has(name)) this.bookmarks.set(name, [page.sec, page.number])
      },
      heading: (title, level, y) => page.outline.push({ title, level, y }),
      float: (fo, x, y) => void this.putFloat(fo, x, this.frame.w, y, page, false),
    }
  }

  // ---- notes ----------------------------------------------------------------------

  private async noteStack(r: NoteRef): Promise<Stack | undefined> {
    const key = r.join(':')
    if (this.noteStacks.has(key)) return this.noteStacks.get(key)
    const blocks = this.input.notes[r[0]].get(r[1])
    const st = blocks?.length ? await stack(this.env, blocks, this.page.frames[0].w, this.fields(this.page)) : undefined
    if (st) this.noteStacks.set(key, st)
    return st
  }

  /** the separator above a page's footnotes: its height (a line of the body's size) */
  private get sepH(): number {
    return this.env.size * PX * 1.15
  }

  /** what footnotes `refs` add to the page's foot (with the separator when they are its first) */
  private async notesHeight(refs: NoteRef[], pending: NoteRef[]): Promise<number> {
    let h = 0
    for (const r of refs) {
      if (r[0] !== 'foot') continue
      const st = await this.noteStack(r)
      if (!st) continue
      if (!this.page.notes.length && !pending.length && h === 0) h += this.sepH
      h += st.h
    }
    return h
  }

  private async addNote(r: NoteRef) {
    if (r[0] !== 'foot') return
    const st = await this.noteStack(r)
    if (!st) return
    if (!this.page.notes.length) this.page.notesH += this.sepH
    this.page.notes.push(r)
    this.page.notesH += st.h
  }

  /** endnotes after the body, below a separator */
  private async endnotes() {
    const ends: Block[] = []
    for (const blocks of this.input.notes.end.values()) for (const b of blocks) ends.push(b)
    if (!ends.length) return
    const sep = this.sepH
    if (this.room < sep) await this.advance()
    const x = this.frame.x
    const y = this.page.y + sep / 2
    this.page.body.push({ t: 'path', d: [{ k: 'M', x, y }, { k: 'L', x: x + Math.min(144 * PX, this.frame.w / 3), y }], stroke: { paint: { t: 'color', color: { r: 0, g: 0, b: 0, a: 1 } }, width: 0.75 } })
    this.page.y += sep
    for (let i = 0; i < ends.length; i++) {
      const b = ends[i]
      if (b.t === 'p') await this.placeParas(ends, i)
      else if (b.t === 'tbl') await this.placeTable(b)
    }
  }

  // ---- tables ---------------------------------------------------------------------

  private tables = new WeakMap<Table, Map<string, TBox>>()
  private paged = new WeakMap<Table, boolean>()
  /** characters laid out again for the page fields of text going on over pages */
  private work = 0

  /**
   * Whether `chars` more characters may be laid out again for page fields; past the budget the page numbers of long
   * text going on over pages stay those of the page before, and a warning says so.
   */
  private spend(chars: number): boolean {
    if (this.work + chars > RELAYOUT_BUDGET) {
      this.env.warn('Page fields in long paragraphs or tables that go on over many pages show the number of an earlier page: laying them out again for each page would take too long')
      return false
    }
    this.work += chars
    return true
  }

  /** the table laid out in the column (again on each page when its text shows page fields) */
  private async tableBox(t: Table): Promise<TBox> {
    const w = this.frame.w
    let paged = this.paged.get(t)
    if (paged === undefined) this.paged.set(t, (paged = hasPageField(t)))
    const key = paged ? `${w}|${this.page.number}` : String(w)
    let byW = this.tables.get(t)
    if (!byW) this.tables.set(t, (byW = new Map()))
    let tb = byW.get(key)
    if (!tb) {
      // (one page's layout kept of a table of page fields: the next page's replaces it)
      if (paged && byW.size > 2) byW.clear()
      // (laid out again per page while the work stays bounded: past it, the layout of the page before serves)
      const last = [...byW.values()].pop()
      tb = last && paged && !this.spend(tableChars(t)) ? last : undefined
      if (!tb) byW.set(key, (tb = await tableBox(this.env, t, w, this.fields(this.page, this.curSec()))))
    }
    return tb
  }

  private async placeTable(t: Table) {
    let tb = await this.tableBox(t)
    const n = tb.rows.length
    let ri = 0
    /** how far into row `ri` the part placed so far reaches (a row cut by a page end) */
    let off = 0
    let continued = false
    for (let guard = 0; ri < n; guard++) {
      if (guard > LIMIT_PAGES + n) throw new Error('A table could not be placed on the pages')
      tb = await this.tableBox(t)
      const headH = tb.headH
      const page = this.page
      const frame = this.frame
      const sink = this.sinkOf(page)
      // the header rows again at the top of each page the table goes on on (when they leave room for a row)
      let headed = false
      if (continued && tb.head && ri >= tb.head && headH < (this.bottom - frame.top) / 2 && this.atTop) {
        page.y += this.placed(() => (tb.draw(0, tb.head, frame.x, page.y, sink), headH))
        headed = true
      }
      // (a page holding only the repeated header rows is a page the table starts on: what does not fit goes on it)
      const top = page.y
      const atTop = () => headed && this.page === page && this.page.y <= top + 0.01
      continued = false
      if (off > 0) {
        // the rest of a row cut at the end of the page before
        const cut = await this.partCut(tb, ri, off)
        const to = cut > off ? cut : (this.atTop || atTop()) ? tb.rows[ri].h : off
        if (to > off) {
          page.y += this.placed(() => (tb.drawPart(ri, off, to, frame.x, page.y, sink), to - off))
          await this.rowNotes(tb, ri, off, to)
          this.mark(page)
        }
        if (to >= tb.rows[ri].h - 0.01) {
          ri++
          off = 0
        } else {
          off = to
          continued = true
          await this.advance()
        }
        continue
      }
      // the rows that fit whole
      let j = ri
      let h = 0
      let notesH = 0
      const pending: NoteRef[] = []
      while (j < n) {
        const refs = tb.rows[j].cells.flatMap((c) => c.content.notes.map((x) => x.ref))
        const extra = refs.length ? await this.notesHeight(refs, pending) : 0
        if (page.y + h + tb.rows[j].h > this.bottom - notesH - extra + 0.01) break
        notesH += extra
        pending.push(...refs)
        h += tb.rows[j].h
        j++
      }
      // (not the header rows alone at the foot of a page)
      if (j > ri && j <= tb.head && j < n && !(this.atTop || atTop())) j = ri
      if (j > ri) {
        if (page.frames.length > 1) for (let r = ri; r < j; r++) page.y += this.placed(() => (tb.draw(r, r + 1, frame.x, page.y, sink), tb.rows[r].h))
        else (tb.draw(ri, j, frame.x, page.y, sink), (page.y += h))
        // (the footnotes the rows call, at the foot of this page)
        for (let r = ri; r < j; r++) await this.rowNotes(tb, r)
        this.mark(page)
        ri = j
        if (ri < n) {
          // the next row cut where Word cuts it: between two of its lines, at the foot of the page
          const row = tb.rows[ri]
          const cut = row.cantSplit ? 0 : await this.partCut(tb, ri, 0)
          if (cut > 0 && !(ri < tb.head)) {
            page.y += this.placed(() => (tb.drawPart(ri, 0, cut, frame.x, page.y, sink), cut))
            await this.rowNotes(tb, ri, 0, cut)
            off = cut
          }
          continued = true
          await this.advance()
        }
        continue
      }
      // no whole row fits: cut this one, or go to the next page
      const row = tb.rows[ri]
      const cut = row.cantSplit ? 0 : await this.partCut(tb, ri, 0)
      if (cut > 0) {
        page.y += this.placed(() => (tb.drawPart(ri, 0, cut, frame.x, page.y, sink), cut))
        await this.rowNotes(tb, ri, 0, cut)
        off = cut
        this.mark(page)
        continued = true
        await this.advance()
        continue
      }
      if (!(this.atTop || atTop())) {
        continued = ri > 0
        await this.advance()
        continue
      }
      // a row taller than the page that cannot be cut: on the page anyway, cut by its end
      page.y += this.placed(() => (tb.draw(ri, ri + 1, frame.x, page.y, sink), row.h))
      await this.rowNotes(tb, ri)
      this.mark(page)
      ri++
      if (ri < n) {
        continued = true
        await this.advance()
      }
    }
  }

  /** a row's footnotes in the order of their lines, with their heights summed (worked out once a row) */
  private rowNoteList = new WeakMap<object, { y: number[]; refs: NoteRef[]; sum: number[] }>()

  private async notesOfRow(tb: TBox, ri: number): Promise<{ y: number[]; refs: NoteRef[]; sum: number[] }> {
    const row = tb.rows[ri]
    let v = this.rowNoteList.get(row)
    if (v) return v
    const all: { y: number; ref: NoteRef }[] = []
    for (const c of row.cells) for (const n of c.content.notes) all.push({ y: c.pad[0] + n.y, ref: n.ref })
    all.sort((a, b) => a.y - b.y)
    const sum = [0]
    for (const n of all) sum.push(sum[sum.length - 1] + (n.ref[0] === 'foot' ? ((await this.noteStack(n.ref))?.h ?? 0) : 0))
    this.rowNoteList.set(row, (v = { y: all.map((n) => n.y), refs: all.map((n) => n.ref), sum }))
    return v
  }

  /** the index of the first of a sorted list at or past `v` */
  private static at(list: number[], v: number): number {
    let lo = 0
    let hi = list.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (list[mid] >= v) hi = mid
      else lo = mid + 1
    }
    return lo
  }

  /** the footnotes the lines [a, b) of a row call: at the foot of this page */
  private async rowNotes(tb: TBox, ri: number, a = 0, b = Infinity) {
    const n = await this.notesOfRow(tb, ri)
    for (let k = Flow.at(n.y, a); k < n.y.length && n.y[k] < b; k++) await this.addNote(n.refs[k])
  }

  /**
   * Where the part of row `ri` from `a` ends on this page: the whole rest when it fits with the footnotes it calls,
   * else the last cut whose part and footnotes fit (0: none)
   */
  private async partCut(tb: TBox, ri: number, a: number): Promise<number> {
    const row = tb.rows[ri]
    const n = await this.notesOfRow(tb, ri)
    const from = Flow.at(n.y, a)
    /** the footnotes the lines [a, b) call, with the separator when they are the page's first */
    const notesTo = (b: number) => {
      const h = n.sum[Flow.at(n.y, b)] - n.sum[from]
      return h > 0 && !this.page.notes.length ? h + this.sepH : h
    }
    const room = this.room
    if (row.h - a + notesTo(row.h) <= room + 0.01) return row.h
    // the highest cut past `a` whose part and footnotes fit: by halving, as both only grow with the cut
    const legal = tb.legal(ri)
    let lo = Flow.at(legal, a + 0.001)
    let hi = Flow.at(legal, a + room + 0.02)
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (legal[mid] - a + notesTo(legal[mid]) <= room + 0.01) lo = mid + 1
      else hi = mid
    }
    return lo > Flow.at(legal, a + 0.001) ? legal[lo - 1] : 0
  }

  // ---- finishing a page -----------------------------------------------------------

  private async finish(p: PageState): Promise<Page> {
    const s = p.setup
    const W = s.w * PX
    const H = s.h * PX
    const items: DrawItem[] = [{ t: 'path', d: rectPath(0, 0, W, H), fill: { t: 'color', color: { r: 255, g: 255, b: 255, a: 1 } } }]
    const sec = this.sections[p.sec]
    // page borders
    const pbr = sec.sx?.borders
    if (pbr && !(pbr.display === 'firstPage' && p.inSection > 0) && !(pbr.display === 'notFirstPage' && p.inSection === 0)) {
      const [st, sr, sb, sl] = pbr.space.map((v) => v * PX)
      const box = pbr.from === 'page' ? [sl, st, W - sr, H - sb] : [s.ml * PX - sl, s.mt * PX - st, W - s.mr * PX + sr, H - s.mb * PX + sb]
      const [x1, y1, x2, y2] = box
      if (pbr.top) items.push(...borderLine(pbr.top, x1, y1, x2, y1))
      if (pbr.bottom) items.push(...borderLine(pbr.bottom, x1, y2, x2, y2))
      if (pbr.left) items.push(...borderLine(pbr.left, x1, y1, x1, y2))
      if (pbr.right) items.push(...borderLine(pbr.right, x2, y1, x2, y2))
    }
    // header and footer, with the page's fields; their floats (watermarks, logos) by the page
    const ids = this.hfIds(p.sec, p.hfKind)
    const hfBack: DrawItem[] = []
    const hfItems: DrawItem[] = []
    const hfSink: Sink = {
      items: hfItems,
      back: hfBack,
      anchor: () => {},
      heading: () => {},
      float: (fo, x, y) => {
        const box = this.floatBox(fo, x, (s.w - s.ml - s.mr) * PX, y, p)
        const out: DrawItem[] = []
        fo.draw(box.x, box.y, out)
        for (const it of out) (box.fl.behind || box.fl.wrap === 'none' ? hfBack : hfItems).push(it)
      },
    }
    const head = await this.hfStack(ids.header, s, p)
    const foot = await this.hfStack(ids.footer, s, p)
    // (a header or footer of other height than the text was placed by, with the page count known: another pass)
    if (Math.abs((head?.h ?? 0) - p.hfH[0]) > 0.01 || Math.abs((foot?.h ?? 0) - p.hfH[1]) > 0.01) this.hfMoved = true
    head?.draw(s.ml * PX, s.header * PX, hfSink)
    foot?.draw(s.ml * PX, H - s.footer * PX - foot.h, hfSink)
    // footnotes at the foot of the text, below a separator
    const notes: DrawItem[] = []
    if (p.notes.length) {
      const x = p.frames[0].x
      let y = p.bottom - p.notesH
      const sy = y + this.sepH / 2
      notes.push({ t: 'path', d: [{ k: 'M', x, y: sy }, { k: 'L', x: x + Math.min(144 * PX, p.frames[0].w / 3), y: sy }], stroke: { paint: { t: 'color', color: { r: 0, g: 0, b: 0, a: 1 } }, width: 0.75 } })
      y += this.sepH
      const sink: Sink = { items: notes, back: hfBack, anchor: () => {}, heading: () => {}, float: () => {} }
      for (const r of p.notes) {
        const st = await this.noteStack(r)
        if (!st) continue
        st.draw(x, y, sink)
        y += st.h
      }
    }
    // the text between the margins of a section that centers it (or puts it at the bottom)
    let body: DrawItem[] = p.body
    const va = sec.sx?.vAlign
    if (va === 'center' || va === 'bottom') {
      const used = Math.max(p.y, ...p.used) - p.top
      const free = p.bottom - p.notesH - p.top - used
      const dy = va === 'center' ? free / 2 : free
      if (free > 0) {
        body = [{ t: 'group', transform: [1, 0, 0, 1, 0, dy], items: p.body }]
        for (const a of p.anchors) a.y += dy
        for (const o of p.outline) o.y += dy
      }
    }
    return {
      w: W,
      h: H,
      items: items.concat(hfBack, p.back, hfItems, body, notes, p.front),
      ...(p.outline.length ? { outline: p.outline } : {}),
    }
  }
}

/** moves drawing commands [from, to) of a list by (dx, dy) */
function shift(items: DrawItem[], from: number, to: number, dx: number, dy: number) {
  const segs = (d: Seg[]): Seg[] => d.map((g) => (g.k === 'Z' ? g : g.k === 'C' ? { ...g, x1: g.x1 + dx, y1: g.y1 + dy, x2: g.x2 + dx, y2: g.y2 + dy, x: g.x + dx, y: g.y + dy } : { ...g, x: g.x + dx, y: g.y + dy }))
  for (let i = from; i < to; i++) {
    const it = items[i]
    switch (it.t) {
      case 'text':
      case 'image':
      case 'link':
        items[i] = { ...it, x: it.x + dx, y: it.y + dy }
        break
      case 'path':
        items[i] = { ...it, d: segs(it.d) }
        break
      case 'group':
        if (it.transform) items[i] = { ...it, transform: [it.transform[0], it.transform[1], it.transform[2], it.transform[3], it.transform[4] + dx, it.transform[5] + dy] }
        else {
          const inner = [...it.items]
          shift(inner, 0, inner.length, dx, dy)
          items[i] = { ...it, items: inner, ...(it.clip ? { clip: segs(it.clip) } : {}) }
        }
        break
    }
  }
}

/** characters laid out again for page fields, at most, in a document */
const RELAYOUT_BUDGET = 4_000_000

const fieldsOf = new WeakMap<Paragraph, boolean>()

/** a paragraph showing a page field (in a text box too): looked for once a paragraph */
function hasFields(p: Paragraph, depth = 0): boolean {
  let v = fieldsOf.get(p)
  if (v === undefined) fieldsOf.set(p, (v = findFields(p, depth)))
  return v
}

function findFields(p: Paragraph, depth: number): boolean {
  return p.runs.some((x) => x.t === 'field' || (x.t === 'box' && depth < 12 && x.blocks.some((b) => (b.t === 'p' ? hasFields(b, depth + 1) : b.t === 'tbl' && hasPageField(b, depth + 1)))))
}

/** a table whose text shows a page field (laid out again on each page it is on) */
function hasPageField(t: Table, depth = 0): boolean {
  if (depth > 12) return false
  return t.rows.some((r) => r.cells.some((c) => c.blocks.some((b) => (b.t === 'p' ? hasFields(b, depth + 1) : b.t === 'tbl' && hasPageField(b, depth + 1)))))
}

const textLength = (p: Paragraph) => p.runs.reduce((a, x) => a + (x.t === 'text' ? x.text.length : 1), 0)

const charsOf = new WeakMap<Table, number>()

/** the characters of a table's text (nested tables', text boxes' left out) */
function tableChars(t: Table): number {
  let n = charsOf.get(t)
  if (n === undefined) {
    n = 0
    // (a row, a cell, a paragraph are work too, empty or not)
    for (const r of t.rows) {
      n++
      for (const c of r.cells) {
        n++
        for (const b of c.blocks) n += 1 + (b.t === 'p' ? textLength(b) : b.t === 'tbl' ? tableChars(b) : 0)
      }
    }
    charsOf.set(t, n)
  }
  return n
}

/** links of '#name' made links to the page and place of bookmark `name` (left out when no page has it) */
function linksTo(items: DrawItem[], marks: Map<string, { page: number; y: number }>): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'link' && it.url.startsWith('#')) {
      const m = marks.get(it.url.slice(1))
      if (m) out.push({ ...it, url: '', dest: { page: m.page, y: m.y } })
    } else if (it.t === 'group') out.push({ ...it, items: linksTo(it.items, marks) })
    else out.push(it)
  }
  return out
}

/**
 * Pages `which` (indexes) of a document's pages, its links into the document kept where they go to a page written
 * (their page counted among those written), left out where they do not.
 */
export function pickPages(pages: Page[], which: number[]): Page[] {
  const at = new Map<number, number>()
  which.forEach((p, k) => at.has(p) || at.set(p, k))
  const relink = (items: DrawItem[]): DrawItem[] =>
    items.flatMap((it): DrawItem[] => {
      if (it.t === 'link' && it.dest) {
        const k = at.get(it.dest.page)
        return k === undefined ? [] : [{ ...it, dest: { ...it.dest, page: k } }]
      }
      return it.t === 'group' ? [{ ...it, items: relink(it.items) }] : [it]
    })
  return which.map((i) => ({ ...pages[i], items: relink(pages[i].items) }))
}
