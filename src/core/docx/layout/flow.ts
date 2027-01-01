/**
 * A Word document's body flowed into pages (#48): sections with their page setup, text columns, headers and footers
 * (first, even, odd), footnotes at the foot of the page and endnotes after the body, floating pictures and text boxes
 * that text goes around, page borders, and fields worked out where they land (PAGE, NUMPAGES, SECTIONPAGES, PAGEREF,
 * DATE). Paragraphs are cut between lines and tables between rows (inside a row where Word would), by the keep rules
 * `paginate.ts` applies to the view: widow / orphan control, keep lines together, keep with next, repeated header rows.
 */
import { rectPath } from '../../draw/path'
import type { DrawItem, Page, Seg } from '../../draw/types'
import { gone, shownBlocks } from '../hidden'
import { breakRows, keepBreak, keptRows, repeatsHead, rowKeepsNext, startsPage } from '../keep-rows'
import { withoutHidden, floatReach, tableReach } from '../table-look'
import { FootRoom, separatorH, type FootPage } from '../notes-room'
import { noteNumbers, numbered, numberedNotes, type NoteNumbers } from '../note-numbers'
import { markStyled, pageValue, styledOn, styledPages, stylesShown, type Styled, type StyledPages } from '../page-values'
import { columnsIn, borderBox, countLine, countsLines, dropOf, HF_OF, lineNumberGap, markOnly, numberPage, numFormat, pageNumber, samePaper, sectionsOf, sidesOf, type LineCount, type PageNumbering, type Section as DocSection, LEAST_TEXT, textArea, pageLeftOut, endsEmpty, flatEnd } from '../sections'
import { beside, edgeStyle, spaceOf, breakOf, dropsSpace, type Begun } from '../spacing'
import { BY_PARAGRAPH, floatsTable, holdOnPage, levelOf, placeObject, placeTableFloat, stacked, takenDown, underText } from './place'
import { anchorComes, belowSolid, clearedTop, lineRoom, rides, type Placed, capFloat, capOf } from '../wrap'
import { noteKey, type Clear, type Float, type Block, type DocxMeta, type NoteRef, type PageSetup, type Paragraph, type ParaStyle, type Table } from '../types'
import { belowOf, boxHang, drawPara, fitH, paraBox, partH, stack, tableBox, type Cursor, type NoteCost, type Part, type PBox, type Sink, type Stack, type TableAt, type TBox } from './blocks'
import { onGrid, type Env, type FieldValues } from './env'
import { formatDate } from './fields'
import { Tagger, type ParaTags } from './tags'
import { blocksKey, borderLine, breakPara, drawLine, color, measurePara, mixedDirections, pastRight, PX, sameWidths, type FloatObj, type Line, type MPara } from './para'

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
  /** what the pages may hold, in units (default LIMIT_HELD) */
  limit?: number
  /** name on every drawing command what it is content of, for a tagged PDF */
  tagged?: boolean
}

type Section = DocSection & { blocks: Block[] }

/** a drop cap or a floating table that waits for the paragraph it goes with (see `rides`) */
interface Rider {
  /** where it stands beside a paragraph whose top is `top` on the page, its text beginning at `paraTop` */
  stand(top: number, paraTop: number): Stood
}

interface Stood {
  /** what text goes round (one not already on the page: `early` ones are) */
  box?: Placed
  /** how far down it reaches, where that goes with its paragraph */
  low: number
  /** drawn once the first lines of the paragraph are on the page */
  draw(): void
}

/** px: a line, where only that one is there at all counts */
const LINE = 16

interface Frame {
  x: number
  w: number
  top: number
}

/** the footnotes under one column, a long one in part (`notes-room.ts`) */
interface Foot extends FootPage {
  /** `unit`: the line or row of `units` that calls it, which a balancing of the columns takes it along with */
  notes: { part: Part; key: string; x: number; w: number; unit?: number }[]
  /** the height of what stands below it: the notes of columns of a section above */
  base: number
}

interface PageState extends PageNumbering {
  /** the setup of the section whose text is being placed (a continuous one's from where it starts) */
  setup: PageSetup
  /** the setup of the section the page began in: its header, footer and borders stand by it */
  began: PageSetup
  /** the page's index in the document */
  index: number
  /** body bounds (px) */
  top: number
  bottom: number
  frames: Frame[]
  col: number
  y: number
  /** the lowest the text reached in each column */
  used: number[]
  floats: Placed[]
  /** the footnotes at the foot of each column the text is in */
  feet: Foot[]
  /** those of the columns of sections above on the page, whose columns are others: they stay where they are */
  done: Foot[]
  body: DrawItem[]
  back: DrawItem[]
  front: DrawItem[]
  /** what of these two is over what (see `levelOf`) */
  level: Map<DrawItem, number>
  anchors: { name: string; y: number }[]
  outline: { title: string; level: number; y: number }[]
  /** how the page, or the column the text is in, began (see `dropsSpace`) */
  begun: Begun
  /** something is on the page: a page break before a paragraph is not one more page */
  content: boolean
  /** in text columns: what was placed, line by line and row by row (columns are balanced from it) */
  units: Unit[]
  /** the first unit of the columns of the section on the page */
  region: number
  /** a column break is in them: they are as long as it makes them */
  broken?: boolean
  /** lines stand between them */
  sep?: boolean
  /** the sections whose text is on the page */
  secs: Set<number>
  /** the header's and the footer's heights the text was placed by */
  hfH: [number, number]
  /** the keys (see `hfBox`) of the header and footer the page was placed by: their boxes are kept until it is finished */
  hfKeys: [string, string]
}

/** nothing, "keep with next", "keep lines together", widow and orphan control: the first gives way first */
type Tie = 0 | 1 | 2 | 3

interface Unit {
  col: number
  y: number
  h: number
  /** its drawing commands, anchors and outline entries: [from, to) of the page's */
  items: [number, number]
  anchors: [number, number]
  outline: [number, number]
  /** what keeps it in one column with the unit before it, if anything */
  tie: Tie
  /** what of its height may go past the foot of the column (see `fitH`) */
  below: number
  /** the space above it, in its height but where it was left out at the top of its column (`bare`) */
  space?: number
  bare?: boolean
}

/** `lost`: the space above it that was left out at the top of the page or column (px) */
interface Boxed extends PBox {
  lost?: number
}

/** what a pass found: what the next pass shows in NUMPAGES, SECTIONPAGES, PAGEREF */
interface Known {
  pages: number
  /** pages of each section */
  sectionPages: number[]
  /** each bookmark's page: [section, number shown] */
  bookmarks: Map<string, [number, number]>
  /** where the paragraphs a STYLEREF can show begin */
  styled: StyledPages
}

/**
 * Floats placed by the page or its margins that stand over lines set before their anchor: a pass that finds one has the
 * next one make its page with it there from the start, so that those lines go around it too. One whose anchor then no
 * longer lands on that page is let go, and is not tried again. By `${paragraph of the body}:${float of it}`.
 */
interface Early {
  at: Map<string, { page: number; box: Placed }>
  dropped: Set<string>
  /** this pass changed what the next one starts with */
  changed: boolean
}

/** how many passes more the floats found may ask for */
const EARLY_PASSES = 3

const LIMIT_PAGES = 100_000
/** how many different headers / footers laid out are kept for the pages not finished (more are laid out again when a page is) */
const HF_BOXES = 256

/**
 * What a pass may hold of finished pages at most, in units: 24 a drawing command, 1 a glyph or a path segment. (Pages
 * are held until the PDF is written, so the page count alone bounds nothing: a few KB of page breaks and a big header
 * make millions of commands.) Live heap per unit, measured on bun 1.4.4 (heap held by the pages, gc'd, per unit):
 * dense text 54 B (723 pages, 39,700 commands, 1.5M glyphs: 3,400 units a page), tables of one-letter cells 46 B,
 * header lines on every page 18 B, tab leaders 26 B, one-letter paragraphs about 50 B (a command costs 1.2-3 KB).
 * The worst is about 55-60 B a unit, so 25M units are about 1.5 GB. Dense text then still passes up to about 7,000
 * pages; an ordinary text page (3,000 glyphs, 50 commands) is 4,200 units, so 2,000 such pages are 8.4M.
 */
const LIMIT_HELD = 25_000_000

/** the units of drawing commands (groups looked into) */
export function held(items: DrawItem[]): number {
  let n = 0
  const todo = [items]
  for (let l = todo.pop(); l; l = todo.pop()) {
    for (const it of l) {
      n += 24
      if (it.t === 'text') n += it.glyphs.length
      else if (it.t === 'path') n += it.d.length
      else if (it.t === 'group') todo.push(it.items)
    }
  }
  return n
}

/** Flows a document into pages of drawing commands. */
export async function flow(env: Env, given: FlowInput, opts: FlowOptions = {}): Promise<Page[]> {
  const { input, marks } = await styledInput(withoutGone(given))
  // the fields of the body that need what a whole pass finds: a second pass shows them (a third when pages moved)
  const late = input.blocks.some(function has(b: Block): boolean {
    if (b.t === 'p') return b.runs.some((x) => (x.t === 'field' && x.kind === 'NUMPAGES') || ((x.t === 'text' || x.t === 'ref') && !!x.fld && /^\s*PAGEREF/i.test(x.fld)) || (x.t === 'box' && x.blocks.some(has)))
    if (b.t === 'tbl') return b.rows.some((r) => r.cells.some((c) => c.blocks.some(has)))
    return false
  })
  // the notes' numbers as sections set them; those of a page restart are known after a pass
  const numbering = (page?: (key: string) => number | undefined) => noteNumbers(input.blocks, sectionsOf(input.blocks, input.meta), input.meta.notePr, page)
  let numbers = numbering()
  let known: Known | undefined
  let pages: Page[] = []
  // (three passes; where the notes of a page restart then still go back and forth, three more with `room`)
  let room = false
  const early: Early = { at: new Map(), dropped: new Set(), changed: false }
  let more = 0
  for (let pass = 0; pass < (room ? 6 : 3) + more; pass++) {
    // (the pages of the pass before are not held while the next is laid out)
    pages = []
    const shown = numbers ? numberedInput(input, numbers, room) : input
    early.changed = false
    const f = new Flow(env, shown, flowSections(shown), known, opts, marks, early)
    const res = await f.run()
    pages = res.pages
    const before = known
    known = res.known
    const next = numbers && numbering((key) => f.notePages.get(key))
    const renumbered = !!next && [...next.labels].some(([key, label]) => numbers!.labels.get(key) !== label)
    numbers = next
    // (another pass when the body shows what a pass finds, a header / footer of the pages known is of another height, or
    // the notes of a page restart count otherwise on the pages made)
    if (early.changed && more < EARLY_PASSES) more++
    else if (!renumbered && !res.hfMoved && (!late || (before && before.pages === known.pages && sameBookmarks(before.bookmarks, known.bookmarks)))) break
    // (a mark as wide as its number can send its note to and fro between two pages: with the room of the widest, where
    // a note lands does not depend on its number, so the pass after shows each page its own)
    if (renumbered && pass === 2) room = true
  }
  return pages
}

/** the input without the paragraphs and rows that are hidden whole (`goneParagraph`) */
function withoutGone(input: FlowInput): FlowInput {
  const notes = (m: Map<string, Block[]>) => new Map([...m].map(([id, blocks]) => [id, shownBlocks(blocks)]))
  return {
    ...input,
    // (what is hidden before it matters to a paragraph that begins a page, and to the empty one that ends a section)
    blocks: shownBlocks(input.blocks.map((b, i) => (b.t === 'p' && (b.pb || endsEmpty(input.blocks, i)) && gone(input.blocks, i - 1) ? { ...b, behind: true } : b))),
    hf: async (id) => {
      const blocks = await input.hf(id)
      return blocks && shownBlocks(blocks)
    },
    notes: { foot: notes(input.notes.foot), end: notes(input.notes.end) },
  }
}

/** the input with its notes, and what refers to them, showing these numbers */
function numberedInput(input: FlowInput, n: NoteNumbers, room: boolean): FlowInput {
  const notes = { foot: numberedNotes(input.notes.foot, 'foot', n, room), end: numberedNotes(input.notes.end, 'end', n, room) }
  return { ...input, blocks: numbered(input.blocks, n, { room }), notes }
}

/** the input with the anchors that find the pages of the paragraphs its headers and footers show (`STYLEREF`) */
async function styledInput(given: FlowInput): Promise<{ input: FlowInput; marks: { id: string; s: Styled }[] }> {
  const ids = new Set(sectionsOf(given.blocks, given.meta).flatMap((s) => Object.values(s.hf)))
  const parts: Block[][] = []
  for (const id of ids) {
    const part = id ? await given.hf(id) : undefined
    if (part) parts.push(part)
  }
  const { blocks, marks } = markStyled(given.blocks, stylesShown(parts))
  return { input: blocks === given.blocks ? given : { ...given, blocks }, marks }
}

function sameBookmarks(a: Map<string, [number, number]>, b: Map<string, [number, number]>) {
  if (a.size !== b.size) return false
  for (const [k, v] of a) {
    const w = b.get(k)
    if (!w || w[1] !== v[1]) return false
  }
  return true
}

function flowSections(input: FlowInput): Section[] {
  let start = 0
  return sectionsOf(input.blocks, input.meta).map((s) => {
    const blocks = input.blocks.slice(start, s.end)
    start = s.end + 1
    return { ...s, blocks }
  })
}

/** the last paragraph of a chain of keep-with-next ones too long for a page, from `i` on: all of it is let go */
function chainEnd(blocks: Block[], i: number): number {
  for (let n = blocks[i + 1]; n?.t === 'p' && n.ps.keepNext; n = blocks[i + 1]) i++
  return i
}

class Flow {
  pages: PageState[] = []
  page!: PageState
  /** the bookmarks met, by name: [section, page number] */
  bookmarks = new Map<string, [number, number]>()
  private riders: Rider[] = []
  /** the page each footnote was first called on, by `noteKey` */
  notePages = new Map<string, number>()
  private noteStacks = new Map<string, Stack>()
  private hfCache = new Map<string, Block[] | undefined>()
  /** the headers and footers laid out for the pages placed and not finished, by key (see `hfBox`), and by how many pages */
  private hfBoxes = new Map<string, { box: Stack; pages: number }>()
  /** those a page was finished with last (pages in a row often show the same, once the page count is known) */
  private hfLast = new Map<string, Stack>()
  private now: Date
  /** where the paragraphs of the body stand in it */
  private bodyAt = new Map<Block, number>()

  constructor(
    private env: Env,
    private input: FlowInput,
    private sections: Section[],
    private known: Known | undefined,
    opts: FlowOptions,
    private marks: { id: string; s: Styled }[] = [],
    private early: Early = { at: new Map(), dropped: new Set(), changed: false },
  ) {
    this.now = opts.now ?? new Date()
    this.limit = opts.limit ?? LIMIT_HELD
    if (opts.tagged) this.tagger = new Tagger()
    input.blocks.forEach((b, i) => this.bodyAt.set(b, i))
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
        const styled = page && this.known?.styled
        return pageValue(instr, {
          page: page?.number ?? 1,
          fmt: sx?.pgFmt,
          pages: this.known?.pages ?? Math.max(1, this.pages.length),
          sectionPages: page ? (this.known?.sectionPages[sec] ?? page.inSection + 1) : 1,
          section: sec + 1,
          ...(styled ? { styled: (id: string, last: boolean) => styledOn(styled, page!.index, id, last) } : {}),
        })
      },
    }
  }

  /** the structure of this pass's pages, when they are tagged */
  private tagger?: Tagger

  /** a header or footer drawn with the pages known is not as high as when the text was placed */
  hfMoved = false

  /** the units of the pages finished in this pass (not across passes) */
  private units = 0
  private limit: number

  private hold(items: DrawItem[]) {
    this.units += held(items)
    if (this.units > this.limit) throw new Error(`The document has more than ${this.limit} drawing units on its pages`)
  }

  async run(): Promise<{ pages: Page[]; known: Known; hfMoved: boolean }> {
    for (let s = 0; s < this.sections.length; s++) {
      const sec = this.sections[s]
      if (s === 0) await this.newPage(s, 'section')
      else await this.startSection(s)
      const blocks = sec.blocks
      for (let i = 0; i < blocks.length; i++) {
        const b = blocks[i]
        if (b.t === 'p') i = await this.placeParas(blocks, i)
        else if (b.t === 'tbl' && !(await this.ride(blocks, i))) await this.placeTable(blocks, i)
      }
    }
    await this.endnotes()
    // (the rest of a long footnote, after the last of the text)
    while (this.foot.waiting) await this.advance()
    this.holdPage(this.page)
    const sectionPages: number[] = this.sections.map(() => 0)
    // (a page is one of each section whose text is on it)
    for (const p of this.pages) for (const s of p.secs) sectionPages[s]++
    const known: Known = { pages: this.pages.length, sectionPages, bookmarks: this.bookmarks, styled: styledPages(this.pages, this.marks) }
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

  /** the header and footer ids a page shows (one left empty shows none) */
  private hfIds({ sec, hfKind, blank }: PageNumbering): { header?: string; footer?: string } {
    if (blank) return {}
    const hf = this.sections[sec].hf
    const [header, footer] = HF_OF[hfKind]
    return { header: hf[header], footer: hf[footer] }
  }

  /**
   * A header or footer laid out for a page: kept by what decides it (the part, the width, the values of its fields), so
   * that a page shows the box it was placed by when it is finished, and pages that show the same values share one.
   * `key` is '' when there is none.
   */
  private async hfBox(id: string | undefined, setup: PageSetup, page: PageState): Promise<{ key: string; box?: Stack }> {
    const blocks = await this.hfBlocks(id)
    if (!blocks?.length) return { key: '' }
    const width = Math.max(1, (setup.w - setup.ml - setup.mr) * PX)
    const f = this.fields(page)
    const past = setup.mr * PX
    const key = `${id}\0${width}\0${past}\0${blocksKey(blocks, f)}`
    const box = this.hfBoxes.get(key)?.box ?? this.hfLast.get(key) ?? (await stack(this.env, blocks, width, f, 0, past))
    return { key, box }
  }

  /** the box of a page placed: kept (up to a count: each holds the lines of a header) until the page is finished */
  private holdHf(key: string, box: Stack | undefined) {
    if (!key || !box) return
    const held = this.hfBoxes.get(key)
    if (held) held.pages++
    else if (this.hfBoxes.size < HF_BOXES) this.hfBoxes.set(key, { box, pages: 1 })
  }

  private releaseHf(key: string) {
    const held = this.hfBoxes.get(key)
    if (held && --held.pages <= 0) this.hfBoxes.delete(key)
  }

  /** `left`: the page is this one, left empty */
  private async newPage(sec: number, begun: Begun, left?: PageNumbering): Promise<PageState> {
    if (this.pages.length >= LIMIT_PAGES) throw new Error(`The document has more than ${LIMIT_PAGES} pages`)
    // (the page left is done: what it holds is counted now, not when the pages are written)
    if (this.pages.length) this.holdPage(this.page)
    const section = this.sections[sec]
    const blank = !!left
    const no = { ...(left ?? numberPage(this.page as PageState | undefined, sec, section.sx, this.input.meta.evenOdd)), blank }
    const setup = sidesOf(section.page, no.number)
    const page: PageState = {
      ...no, setup, began: setup, index: this.pages.length, top: 0, bottom: 0, frames: [], col: 0, y: 0, used: [], floats: [], feet: [], done: [],
      body: [], back: [], front: [], level: new Map(), anchors: [], outline: [], begun, content: blank, units: [], region: 0, secs: new Set([sec]), hfH: [0, 0], hfKeys: ['', ''],
    }
    // the body starts below the header and ends above the footer when they reach past the margins
    const ids = this.hfIds(no)
    const hb = await this.hfBox(ids.header, setup, page)
    const fb = await this.hfBox(ids.footer, setup, page)
    const head = hb.box
    const foot = fb.box
    this.holdHf(hb.key, head)
    this.holdHf(fb.key, foot)
    page.hfKeys = [hb.key, fb.key]
    page.hfH = [head?.h ?? 0, foot?.h ?? 0]
    const { mt, mb } = textArea(setup, (head?.h ?? 0) / PX, (foot?.h ?? 0) / PX)
    page.top = mt * PX
    page.bottom = (setup.h - mb) * PX
    if (page.bottom - page.top < LEAST_TEXT) page.bottom = page.top + LEAST_TEXT
    this.frames(page, page.top)
    this.pages.push(page)
    this.page = page
    if (!blank) for (const e of this.early.at.values()) if (e.page === page.index) page.floats.push(e.box)
    if (!blank) this.foot.open(this.footOf(page), page.frames[page.col].top)
    return page
  }

  private holdPage(p: PageState) {
    this.hold(p.back)
    this.hold(p.body)
    this.hold(p.front)
  }

  /** the text columns of the page from `top` down (a continuous section starts its own below what is there) */
  private frames(page: PageState, top: number) {
    const s = page.setup
    const n = Math.max(1, Math.min(s.cols ?? 1, 12))
    const gap = n > 1 ? (s.colGap ?? 36) * PX : 0
    const width = (s.w - s.ml - s.mr) * PX
    const w = Math.max(1, (width - gap * (n - 1)) / n)
    this.separate(page)
    const was = page.frames
    page.frames = s.colOwn ? columnsIn(s).map((c) => ({ x: (s.ml + c.x) * PX, w: Math.max(1, c.w * PX), top })) : Array.from({ length: n }, (_, k) => ({ x: s.ml * PX + k * (w + gap), w, top }))
    page.sep = s.colSep
    page.col = 0
    page.y = top
    page.used = page.frames.map(() => top)
    page.region = page.units.length
    page.broken = false
    this.feet(page, was)
  }

  /** a foot for each column of `page`; `was`: the columns it had */
  private feet(page: PageState, was: Frame[]) {
    const now = page.frames
    // (the same columns, or one as before: what is under them goes on under them)
    if (page.feet.length && was.length === now.length && (now.length === 1 || now.every((f, k) => f.x === was[k].x && f.w === was[k].w))) return
    page.done.push(...page.feet.filter((f) => f.notes.length))
    const base = page.done.reduce((h, f) => Math.max(h, f.notesH), 0)
    page.feet = now.map(() => ({ top: page.top, bottom: page.bottom, notes: [], notesH: base, base, carried: false, full: false }))
  }

  /** the height the footnotes take under the column that has the most */
  private footH(page: PageState): number {
    return [...page.done, ...page.feet].reduce((h, f) => Math.max(h, f.notesH), 0)
  }

  /** the lines between the columns the text of a section reached on the page, as long as the longest of them */
  private separate(page: PageState) {
    if (!page.sep || !page.col) return
    const top = page.frames[0].top
    const bottom = Math.max(page.y, ...page.used)
    if (bottom <= top) return
    for (let k = 1; k <= page.col; k++) {
      const a = page.frames[k - 1]
      const x = (a.x + a.w + page.frames[k].x) / 2
      page.body.push({ t: 'path', d: [{ k: 'M', x, y: top }, { k: 'L', x, y: bottom }], stroke: { paint: { t: 'color', color: { r: 0, g: 0, b: 0, a: 1 } }, width: 0.5 * PX } })
    }
  }

  /** something of the text is on the page: the page is one of its section's (SECTIONPAGES) */
  private mark(page: PageState) {
    page.content = true
    page.secs.add(this.curSec())
  }

  /** the paragraph placed last keeps with what comes after it */
  private keptNext = false

  /** draws something `fn` places in the column (its height, `below`: see `Unit`), kept as a unit when the page has text columns */
  private placed(fn: () => number, lines: Tie = 0, below = 0): number {
    const page = this.page
    const tie = lines || (this.keptNext ? 1 : 0)
    this.keptNext = false
    const at = [page.body.length, page.anchors.length, page.outline.length]
    const y = page.y
    const h = fn()
    if (page.frames.length > 1) page.units.push({ col: page.col, y, h, items: [at[0], page.body.length], anchors: [at[1], page.anchors.length], outline: [at[2], page.outline.length], tie, below })
    return h
  }

  /**
   * The columns of a section that a continuous break ends are balanced, as Word balances them: what the section put
   * on the page is spread over its columns, as short as they can be. Lines that stay together at the end of a page do
   * so here (widow control, keep lines together, keep with next), as long as the columns then end above the page's foot.
   */
  private balance(page: PageState) {
    const n = page.frames.length
    const units = page.units.slice(page.region).filter((u) => u.h > 0 || u.items[1] > u.items[0])
    this.keptNext = false
    // (lines cannot be moved between columns of different widths)
    if (n < 2 || units.length < 2 || page.broken || page.setup.colOwn || this.input.meta.unbalanced) return
    const top = page.frames[0].top
    const spaceOver = (i: number) => units[i].space ?? 0
    const whole = (u: Unit) => u.h + (u.bare ? u.space! : 0)
    /** the space above a unit that begins a column: left out at the top of the page */
    const dropped = (i: number) => ((i ? top <= page.top + 0.01 : units[i].bare) ? spaceOver(i) : 0)
    /** the height of what stays together from each unit on (0: it goes with the one before), and the columns' height */
    let runs: number[] = []
    /** what of that may go past the columns' end */
    let below: number[] = []
    let hi = 0
    for (const least of [1, 2, 3, 4]) {
      runs = units.map(whole)
      below = units.map((u) => u.below)
      for (let i = units.length - 1; i > 0; i--) if (units[i].tie >= least) (runs[i - 1] += runs[i]), (runs[i] = 0), (below[i - 1] = below[i])
      const fits = (t: number) => {
        let col = 0
        let y = 0
        for (const [i, h] of runs.entries()) {
          if (y > 0 && h && y + h - below[i] > t + 0.01) (col++, (y = 0))
          if (col >= n) return false
          y += h - (y ? 0 : dropped(i))
        }
        return true
      }
      let lo = runs.reduce((a, h, i) => Math.max(a, h - below[i] - dropped(i)), 0)
      hi = units.reduce((a, u) => a + whole(u), 0)
      for (let k = 0; k < 40 && hi - lo > 0.5; k++) {
        const mid = (lo + hi) / 2
        if (fits(mid)) hi = mid
        else lo = mid
      }
      if (top + hi <= page.bottom - this.footH(page) + 0.5) break
    }
    // (not where the foot of a column leaves no room for columns of one height: the text stays where it was placed)
    if (this.footH(page) && top + hi > page.bottom - this.footH(page) + 0.5) return
    // the notes go with their lines; where all of them under one column would leave the text no room, it is not moved
    const moved = page.feet.flatMap((f) => f.notes.filter((n) => n.unit !== undefined && n.unit >= page.region))
    if (moved.length) {
      const all = page.feet.reduce((h, f) => h + f.notesH - f.base - (f.notes.length ? this.sepH : 0), this.sepH + page.feet[0].base)
      if (top + hi > page.bottom - all + 0.5) return
    }
    let col = 0
    let y = 0
    let bottom = top
    for (const [i, u] of units.entries()) {
      if (y > 0 && runs[i] && y + runs[i] - below[i] > hi + 0.01) (col++, (y = 0))
      const less = y ? 0 : dropped(i)
      const dx = page.frames[col].x - page.frames[u.col].x
      const dy = top + y - less - u.y + (u.bare ? u.space! : 0)
      if (dx || dy) {
        shift(page.body, u.items[0], u.items[1], dx, dy)
        for (let a = u.anchors[0]; a < u.anchors[1]; a++) page.anchors[a].y += dy
        for (let o = u.outline[0]; o < u.outline[1]; o++) page.outline[o].y += dy
      }
      u.col = col
      u.y = top + y
      y += whole(u) - less
      bottom = Math.max(bottom, top + y)
    }
    page.col = col
    page.y = bottom
    page.used = page.used.map(() => bottom)
    if (!moved.length) return
    for (const f of page.feet) f.notes = f.notes.filter((n) => !moved.includes(n))
    for (const n of moved.sort((a, b) => a.unit! - b.unit!)) {
      const col = page.units[n.unit!].col
      page.feet[col].notes.push({ ...n, x: page.frames[col].x })
    }
    for (const f of page.feet) f.notesH = f.base + f.notes.reduce((h, n) => h + n.part.h, f.notes.length ? this.sepH : 0)
  }

  private async startSection(s: number) {
    const sec = this.sections[s]
    const page = this.page
    const same = samePaper(page.setup, sec.page)
    if (sec.kind === 'continuous' && same) {
      // on the page as it is, below what is there (the columns before balanced), in the new section's columns
      page.used[page.col] = Math.max(page.used[page.col], page.y)
      this.balance(page)
      const top = Math.max(page.y, ...page.used)
      // (no room left under it: the section starts on the next page, unless it only holds an empty paragraph, whose line
      // hangs below the text, or begins with something hidden and a page break behind it)
      const [first] = sec.blocks
      const hangs = first?.t === 'p' && ((sec.blocks.length === 1 && this.endsSection(first)) || (!!first.pb && !!first.behind))
      if (this.footOf(page).full || (!hangs && top > page.bottom - this.footH(page) - 1)) {
        await this.newPage(s, 'section')
        return
      }
      page.setup = { ...sidesOf(sec.page, page.number), mt: page.setup.mt, mb: page.setup.mb, header: page.setup.header, footer: page.setup.footer }
      this.frames(page, top)
      page.begun = 'section'
      this.sectionOf.set(page, s)
      return
    }
    if (sec.kind === 'nextColumn' && same && page.col + 1 < page.frames.length) {
      // (its text goes on in the next column; the pages after it are the new section's)
      this.nextColumn('section')
      this.sectionOf.set(page, s)
      return
    }
    // (a page that holds nothing but the mark behind a page break, or an empty paragraph that ends its section, is the new section's)
    const left = this.pages.length > 1 && !page.content && !page.col && !page.floats.length && !this.footOf(page).notesH ? this.dropPage() : []
    await this.beginSection(s)
    for (const { name } of left) {
      this.bookmarks.delete(name)
      this.sinkOf(this.page).anchor(name, this.page.top)
    }
  }

  /** the page just begun is not one after all: takes it back, and gives the bookmarks on it */
  private dropPage() {
    const { anchors, hfKeys } = this.pages.pop()!
    for (const k of hfKeys) this.releaseHf(k)
    this.page = this.pages[this.pages.length - 1]
    // (it is counted once more when the next page begins)
    for (const items of [this.page.back, this.page.body, this.page.front]) this.units -= held(items)
    return anchors
  }

  /** a section that begins a page */
  private async beginSection(s: number) {
    const page = this.page
    const sec = this.sections[s]
    // an empty page between, without header and footer, where the section would begin on the wrong side of a sheet
    const left = pageLeftOut(page, s, sec, this.input.meta.evenOdd)
    if (left) await this.newPage(s, 'section', left)
    await this.newPage(s, 'section')
  }

  /** the sections continuous breaks brought onto a page that began in another (their text's section) */
  private sectionOf = new WeakMap<PageState, number>()

  /** the section whose blocks are being placed */
  private curSec(): number {
    return this.sectionOf.get(this.page) ?? this.page.sec
  }

  /** what its text and notes are laid out with: on its line grid, where it has one (headers and footers are not) */
  private get on(): Env {
    const { grid, chars = 0 } = this.sections[this.curSec()]?.sx ?? {}
    return grid ? onGrid(this.env, { pitch: grid * PX, chars: chars * PX, cells: this.input.meta.gridCells }) : this.env
  }

  private nextColumn(begun: Begun) {
    const page = this.page
    page.used[page.col] = Math.max(page.used[page.col], page.y)
    page.col++
    page.y = page.frames[page.col].top
    // (below another section's text it is not at the top of the page)
    page.begun = page.y > page.top + 0.01 ? 'section' : begun
    // (the rest of a note goes on under this column)
    this.foot.open(this.footOf(page), page.frames[page.col].top)
  }

  /** the rest of the column or page is left empty: the next column, else a new page */
  private async advance(begun: Begun = 'after') {
    const page = this.page
    if (page.col + 1 < page.frames.length) this.nextColumn(begun)
    else {
      page.used[page.col] = Math.max(page.used[page.col], page.y)
      await this.newPage(this.curSec(), begun)
    }
  }

  /** the room right of the text: the page's margin (none beside a text column) */
  private get past(): number {
    return this.page.frames.length > 1 ? 0 : this.page.setup.mr * PX
  }

  /** the foot of the column the text is in */
  private footOf(page: PageState): Foot {
    return page.feet[page.col]
  }

  private get frame(): Frame {
    return this.page.frames[this.page.col]
  }

  /** the bottom of the text in the column: above the page's footnotes */
  private get bottom(): number {
    const foot = this.footOf(this.page)
    return foot.full ? this.page.y : this.page.bottom - foot.notesH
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
    const foot = this.footOf(this.page)
    return !foot.carried && !foot.full && this.page.y <= this.frame.top + 0.01 && this.frame.top <= this.page.top + 0.01
  }

  // ---- floats -------------------------------------------------------------------

  /** where a float stands on the page: the frames its position is from */
  private floatBox(fo: FloatObj, colX: number, colW: number, paraTop: number, s: PageSetup, number: number): Placed {
    const fl = fo.inl.fl!
    // (facing pages: the inside of an even one is on its right)
    const { x, y } = placeObject(fl, fo.w, fo.h, colX, colW, paraTop, s, !!s.mirror && number % 2 === 0, fo.lean)
    return { x, y, w: fo.w, h: fo.h, fl }
  }

  /** places a float on the page: drawn behind or in front of the text, and kept clear when text goes around it */
  private putFloat(fo: FloatObj, colX: number, colW: number, paraTop: number, page: PageState, wraps = true, tags?: ParaTags, at?: { x: number; y: number }): Placed {
    const box = at ? { ...at, w: fo.w, h: fo.h, fl: fo.inl.fl! } : this.floatBox(fo, colX, colW, paraTop, page.setup, page.number)
    if (at) holdOnPage(box, box.fl, page.setup)
    const out: DrawItem[] = []
    fo.draw(box.x, box.y, out)
    if (tags) Tagger.float(tags, out, fo.inl.t === 'box' ? undefined : { alt: fo.inl.alt }, [box.x, box.y, box.w, box.h])
    for (const it of out) {
      const layer = box.fl.behind ? page.back : page.front
      layer.push(it)
      page.level.set(it, levelOf(box.fl))
    }
    if (wraps && box.fl.wrap !== 'none') page.floats.push(box)
    return box
  }

  // ---- paragraphs ---------------------------------------------------------------

  private async box(p: Paragraph, blocks: Block[], i: number, frame: Frame, top: number | null, bare = false): Promise<Boxed> {
    const page = this.page
    const past = pastRight(p.ps)
    // (the space around it knows the paragraphs of the sections beside its own)
    const at = this.bodyAt.get(p)
    const space = at === undefined ? spaceOf(p, blocks[i - 1], blocks[i + 1], this.env.addSpace) : spaceOf(p, beside(this.input.blocks, at, -1), beside(this.input.blocks, at, 1), this.env.addSpace)
    /** left out at the top of the page, but not above a line that a float there pushes down */
    const above = bare ? space.before * PX : 0
    if (bare) space.before = 0
    const room = top !== null && page.floats.length ? (t: number, h: number, first: boolean, clear?: Clear) => {
      const from = clear ? clearedTop(page.floats, frame.x, frame.w + past, top + t, h, clear) : top + t
      const r = lineRoom(page.floats, frame.x, frame.w + past, from, h, frame.w)
      return { ...r, top: r.top - top + (first && r.top > top + t + 0.01 ? above : 0) }
    } : undefined
    const box = await paraBox(this.on, p, frame.w, this.fields(page, this.curSec()), boxHang(this.env, blocks, i), space, blocks[i - 1], blocks[i + 1], room, this.past)
    return { ...box, lost: above }
  }

  /** whether it is an empty paragraph of the body that ends a section */
  private endsSection(p: Paragraph): boolean {
    const at = this.bodyAt.get(p)
    return at !== undefined && endsEmpty(this.input.blocks, at)
  }

  /** the height of the smallest first part of a paragraph the keep rules allow (whole when it cannot be cut) */
  private firstPart(b: Paragraph, pb: PBox): number {
    const n = pb.lines.length
    if (b.ps.keepLines && !this.tooLong(b, pb)) return fitH(pb, 0, n)
    const k = b.ps.widowControl !== false ? Math.min(n, n <= 3 ? n : 2) : 1
    return fitH(pb, 0, k)
  }

  /**
   * Whether a paragraph that keeps its lines together is longer than a page: it begins at the top of one and is cut there.
   * `spare`: what it needs less there, the space above it
   */
  private tooLong(b: Paragraph, pb: PBox, spare = pb.before): boolean {
    return !!b.ps.keepLines && fitH(pb, 0, pb.lines.length) > this.page.bottom - this.page.top + spare + 0.01
  }

  /** how far down its own floats push the first line of a paragraph that is not placed yet */
  private pushed(b: Paragraph, pb: PBox): number {
    return takenDown(b, LINE, this.frame.x, this.frame.w, this.page.setup, (x) => pb.m.floats.find((fo) => fo.inl === x)?.h)
  }

  /** the last block placed on `page`, which has nothing but paragraphs that keep with the next from the top of its column down to it */
  private head: { page: PageState; block: Block } | null = null

  /**
   * Whether block `i` has the top of its column, or nothing above it there but what keeps with it: a paragraph longer
   * than a page begins there. (One after a table that keeps with it stays with the table.)
   */
  private leads(blocks: Block[], i: number): boolean {
    if (this.page.y <= this.frame.top + 0.01 && this.frame.top <= this.page.top + 0.01) return true
    let k = i - 1
    while (k >= 0 && (gone(blocks, k) || (rides(blocks[k]) && anchorComes(blocks, k, blocks.length)))) k--
    // (the first of a section that begins on the page: what is above it is the section before)
    if (k < 0) return this.head?.page === this.page
    const b = blocks[k]
    if (b.t === 'tbl') return rowKeepsNext(withoutHidden(b), withoutHidden(b).rows.length - 1)
    return this.head?.block === b && this.head.page === this.page
  }

  /**
   * What keeping with next needs on one page from block `from` on: the paragraphs and rows that keep with the next one
   * and the first part of what comes after them; `end`: the block it reaches. `kept`: the block they keep with (a page
   * break before a later one ends the chain). `own`: block `from`, laid out already. `fresh`: it ends at a paragraph that
   * begins at the top of a page (see `tooLong`), with the chain above it.
   */
  private async chainNeed(blocks: Block[], from: number, kept: number, own?: PBox): Promise<{ need: number; end: number; fresh?: boolean }> {
    const frame = this.frame
    const page = this.page
    let need = 0
    let end = from
    // (the page it would go to leaves out the space above it)
    const limit = this.bottom - page.top + (own && from ? own.before : 0)
    // (what the rest of a chain that fits needs, worked out once for the page: not again by each paragraph of it)
    let memo = this.chain
    if (!memo || memo.blocks !== blocks || memo.page !== page || memo.w !== frame.w || memo.top !== frame.top) this.chain = memo = { blocks, page, w: frame.w, top: frame.top, tail: new Map() }
    const seen: [number, number][] = []
    let done = false
    /** how far below its paragraph's top what floats before it reaches: the paragraph takes that much with it */
    let low = 0
    for (; end < blocks.length; end++) {
      const b = blocks[end]
      if (end > kept && (b.t === 'p' ? b.pb : b.t === 'tbl' && startsPage(b))) {
        done = true
        break
      }
      const tail = end > kept ? memo.tail.get(end) : undefined
      if (tail !== undefined && need + tail <= limit + 0.01) {
        need += tail
        done = true
        seen.length = 0
        break
      }
      // (what takes no height beside a paragraph after it)
      if (rides(b) && anchorComes(blocks, end, blocks.length)) {
        const beside = await this.rideLow(b, blocks, end)
        if (beside !== undefined) {
          low = Math.max(low, beside)
          continue
        }
      }
      let h: number
      /** nothing after this block is kept with it */
      let last = false
      if (b.t === 'tbl') ({ h, last } = await this.tableChain(b, limit))
      else if (b.t !== 'p') {
        h = 0
        last = true
      } else if (this.endsSection(b)) {
        // (an empty paragraph that ends the section has no line, or one that may hang below the text)
        h = 0
        last = true
      } else {
        const mine = end === from && own
        // (the last of its section, or before a page break, has nothing to be kept with)
        const next = blocks[end + 1]
        last = !b.ps.keepNext || !next || (next.t === 'p' && !!next.pb)
        const bb = mine && !last ? mine : await this.box(b, blocks, end, frame, null)
        if (end > from && this.tooLong(b, bb)) {
          need += Math.max(this.firstPart(b, bb) + this.pushed(b, bb), low)
          if (need > limit + 0.01 && !last) end = chainEnd(blocks, end)
          return { need, end, fresh: true }
        }
        h = last ? this.firstPart(b, bb) : partH(bb, 0, bb.lines.length)
        if (!mine) h += this.pushed(b, bb)
      }
      h = Math.max(h, low)
      low = 0
      need += h
      if (end > kept) seen.push([end, h])
      if (last) {
        done = true
        break
      }
      if (need > limit + 0.01) {
        end = chainEnd(blocks, end)
        break
      }
    }
    // (the chain ended within the page: each paragraph of it knows what follows it)
    if ((done || end >= blocks.length) && need <= limit + 0.01) {
      let t = 0
      for (let x = seen.length - 1; x >= 0; x--) memo.tail.set(seen[x][0], (t += seen[x][1]))
    }
    return { need, end }
  }

  private rowKeeps = new WeakMap<TBox, { limit: number; keeps: boolean[] }>()

  /** `keptRows` of a table as laid out, once for each height of page (not again for each page of a long one) */
  private keptOf(t: Table, tb: TBox, limit: number): boolean[] {
    let c = this.rowKeeps.get(tb)
    if (!c || c.limit !== limit) this.rowKeeps.set(tb, (c = { limit, keeps: keptRows(withoutHidden(t), (r) => tb.rows[r].h, limit) }))
    return c.keeps
  }

  /**
   * How far below the top of its paragraph a drop cap or floating table reaches, where it goes on with that paragraph
   * (one placed by the page or a margin: not at all). Undefined for a table that is laid out in the flow.
   */
  private async rideLow(b: Block, blocks: Block[], i: number): Promise<number | undefined> {
    if (b.t === 'p') {
      const box = await this.box(b, blocks, i, this.frame, null)
      return partH(box, 0, box.lines.length)
    }
    const t = b as Table
    if (this.page.setup.colOwn) return undefined
    const tb = await this.tableBox(t)
    if (!this.floats(tb)) return undefined
    return BY_PARAGRAPH.has(t.fl!.vRel) ? t.fl!.y * PX + tb.rows.reduce((a, r) => a + r.h, 0) : 0
  }

  /** whether a floating table as laid out floats: one higher than a page or with a footnote call is in the flow */
  private floats(tb: TBox): boolean {
    const h = tb.rows.reduce((a, r) => a + r.h, 0)
    return floatsTable(h, this.bottom - this.page.top) && !tb.rows.some((r) => r.cells.some((c) => c.content.notes.some((n) => n.ref[0] === 'foot')))
  }

  /** the rows of a table a chain takes in: down to the first that does not keep with the next (`last`), after the header rows */
  private async tableChain(t: Table, limit: number): Promise<{ h: number; last: boolean }> {
    const tb = await this.tableBox(t)
    const keeps = this.keptOf(t, tb, limit)
    let h = 0
    for (let r = 0; r < tb.rows.length; r++) {
      h += tb.rows[r].h
      if (r >= tb.head && !keeps[r]) return { h, last: true }
    }
    return { h, last: !tb.rows.length }
  }

  /** blocks of `looseIn` up to `loose`, a chain of keep-with-next paragraphs too long for a page, are cut as any other */
  private loose = -1
  private chain: { blocks: Block[]; page: PageState; w: number; top: number; tail: Map<number, number> } | null = null
  private looseIn: Block[] | null = null

  /** Places paragraph `i` of a section (and returns the index placed last). */
  private async placeParas(blocks: Block[], i: number): Promise<number> {
    const p = blocks[i] as Paragraph
    const at = this.bodyAt.get(p)
    // (nor does an empty paragraph that ends a section)
    const flat = at !== undefined && flatEnd(this.input.blocks, at, this.env.modern)
    if (p.br?.col) {
      this.page.broken = true
      await this.advance(breakOf(p))
    } else if (p.pb && !(flat && !p.br)) {
      // (a page that holds something hidden stays, and shows nothing)
      if (this.page.content || p.behind) await this.newPage(this.curSec(), breakOf(p))
      else if (this.page.begun === 'after') this.page.begun = 'own'
    }
    // the mark left behind a page break takes no line of the new page (a number of its own would be drawn there)
    if (markOnly(p) || flat) {
      for (const name of p.bm ?? []) this.sinkOf(this.page).anchor(name, this.page.y)
      return i
    }
    const cap = capOf(p)
    if (cap) {
      this.riders.push(await this.capRider(p, blocks, i, cap))
      // (one with no paragraph to go with stands where it is)
      if (!anchorComes(blocks, i, blocks.length)) await this.dropRiders()
      return i
    }
    let riding: Stood[] = []
    let k = 0
    let pb: Boxed | null = null
    /** takes the paragraph's floats off the page it leaves */
    let unplace = () => {}
    for (let guard = 0; ; guard++) {
      if (guard > LIMIT_PAGES) throw new Error('A paragraph could not be placed on the pages')
      const page = this.page
      const frame = this.frame
      // (a note that goes on has the rest of the page)
      if (this.footOf(page).full) {
        if (k === 0 && guard) unplace()
        await this.advance()
        continue
      }
      const top = page.y
      // a paragraph going on on a page of another number shows it there: laid out again with the page's fields (its
      // lines kept where they break the same)
      // (each page's measure walks the paragraph's runs: that is spent from the budget first)
      // (and a paragraph of mixed directions has them resolved again over all its text when a field shows another value)
      if (k > 0 && pb && hasFields(p) && this.spend(p.runs.length + pb.m.segs.length + (mixedDirections(p) ? textLength(p) : 0))) {
        // (the lines placed stay; the rest is drawn with the page's values: where they break as before, the lines are
        // kept, else broken again from where the page broke, while the work stays bounded)
        const m = await measurePara(this.on, p, this.fields(page, this.curSec()), frame.w - ((p.ps.indL ?? 0) + (p.ps.indR ?? 0)) * PX)
        const was: PBox = pb
        if (m !== was.m && sameWidths(m, was.m)) pb = { ...was, m }
        else if (m !== pb.m && this.spend(textLength(p))) {
          const old: PBox = pb
          const rest = breakPara(m, frame.w, undefined, old.lines[k].from, old.past)
          const base: number = old.lines[k].top
          pb = { ...old, m, lines: [...old.lines.slice(0, k), ...rest.map((l) => ({ ...l, top: l.top + base }))] }
        }
      }
      // the rest of it in a column of another width: its lines are broken again from there
      if (k > 0 && pb && Math.abs(pb.width - frame.w) > 0.01) {
        const old: PBox = pb
        const base: number = old.lines[k].top
        pb = { ...old, width: frame.w, lines: [...old.lines.slice(0, k), ...breakPara(old.m, frame.w, undefined, old.lines[k].from, this.past).map((l) => ({ ...l, top: l.top + base }))] }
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
        // (the space above it is left out at the top of most pages, not above the first paragraph of a section)
        const bare = (i > 0 || (!!p.behind && !!p.pb)) && top <= frame.top + 0.01 && dropsSpace(page.begun, this.env.modern)
        const free = await this.box(p, blocks, i, frame, null, bare)
        const tags = free.m.floats.length ? this.tagger?.para(p, this.tagger.root) : undefined
        // (one the page was made with keeps the room it has there: only its drawing is placed now)
        free.m.floats.forEach((fo, n) => this.putFloat(fo, frame.x, frame.w, top + free.before, page, this.early.at.get(this.floatKey(p, n))?.page !== page.index, tags))
        riding = this.riders.map((r) => r.stand(top, top + free.before))
        for (const r of riding) if (r.box) page.floats.push(r.box)
        pb = await this.box(p, blocks, i, frame, top, bare)
        const n = pb.lines.length
        const whole = fitH(pb, 0, n)
        /** what it needs less at the top of the next page, where the space above it is left out */
        const spare = i > 0 ? pb.before : 0
        // (the line of an empty paragraph that ends a section begins no page, but with a floating table or a drop cap)
        if (whole > this.room + 0.01 && !this.atTop && !riding.length && this.endsSection(p)) {
          unplace()
          for (const name of p.bm ?? []) this.sinkOf(page).anchor(name, page.y)
          // (it has its height all the same: what goes on below it begins the next page)
          page.y += partH(pb, 0, n)
          return i
        }
        // what goes with it does not fit below here: both go on
        if (!this.atTop && riding.some((r) => r.low > this.bottom + 0.01)) {
          unplace()
          await this.advance()
          continue
        }
        // keep with next: the chain of paragraphs that keep with the next and the first part of the block after them
        if (p.ps.keepNext && !(this.looseIn === blocks && i <= this.loose)) {
          const { need, end, fresh } = await this.chainNeed(blocks, i, i, pb)
          if (need > this.bottom - page.top + spare + 0.01) (this.loose = end), (this.looseIn = blocks)
          else if (!this.atTop && (need > this.room + 0.01 || (fresh && !this.leads(blocks, i)))) {
            unplace()
            await this.advance()
            continue
          }
        }
        // keep lines together: the whole paragraph on the next page. One longer than a page begins there too, and is cut
        if (p.ps.keepLines && whole > this.room + 0.01 && !this.atTop && !(this.tooLong(p, pb, spare) && this.leads(blocks, i))) {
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
      /** the lines end where a note that goes on takes the rest of the page */
      let noted = false
      for (let x = k; x < n; x++) {
        const extra = await this.notesHeight(box.lines[x].notes, notes)
        const h = fitH(box, k, x + 1)
        if (page.y + h > page.bottom - this.footOf(page).notesH - notesH - extra.h + 0.01) break
        notesH += extra.h
        notes.push(...box.lines[x].notes)
        j = x + 1
        if ((noted = !!extra.last)) break
      }
      if (j < n && !noted && box.m.p.ps.widowControl !== false && j > k) {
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
        for (let x = k; x < n && fitH(box, k, x + 1) <= this.room + 0.01; x++) j = x + 1
        // (but no line goes on a page that has no room for its note: the note would be on the next one)
        while (j > k + 1 && !this.notesFit(box.lines.slice(k, j).flatMap((l) => l.notes), page.y + fitH(box, k, j))) j--
        if (j === k) j = k + 1
      }
      if (k === 0) {
        this.anchored(p, box, top, page, frame)
        for (const r of riding) r.draw()
        this.riders = []
      }
      this.head = p.ps.keepNext && (k > 0 || this.leads(blocks, i)) ? { page, block: p } : null
      // (where the text ends, the space below its last line and the paragraph left out: its notes may stand in it)
      const end = page.y + fitH(box, k, j)
      // (in text columns line by line: columns are balanced by their lines)
      const nums = await this.numbersOf(box, blocks, k, j)
      const units = page.units.length
      // (with what a float keeps free below a line)
      const gap = (x: number) => (x + 1 < j ? box.lines[x + 1].top - box.lines[x].top - box.lines[x].h : 0)
      if (page.frames.length > 1) for (let x = k; x < j; x++) page.y += this.placed(() => (nums?.(x, x, page.y), drawPara(box, x, x + 1, frame.x, page.y, this.sinkOf(page), false) + gap(x)), x === 0 ? 0 : p.ps.widowControl !== false && (x === 1 || x === n - 1) ? 3 : p.ps.keepLines ? 2 : 0, belowOf(box, x))
      else {
        for (let x = k; nums && x < j; x++) nums(x, k, page.y)
        page.y += drawPara(box, k, j, frame.x, page.y, this.sinkOf(page), false)
      }
      for (let x = k; x < j; x++) for (const r of box.lines[x].notes) await this.addNote(r, end, page.frames.length > 1 ? units + x - k : undefined)
      if (k === 0 && units < page.units.length) Object.assign(page.units[units], { space: box.lost || box.before, bare: !!box.lost })
      this.mark(page)
      if (j === n) {
        this.keptNext = !!p.ps.keepNext && !(this.looseIn === blocks && i <= this.loose)
        break
      }
      k = j
      await this.advance()
    }
    return i
  }

  /** a drop cap: drawn where the next paragraph begins, which goes around it (one in the margin stands left of it) */
  private async capRider(p: Paragraph, blocks: Block[], i: number, cap: NonNullable<ParaStyle['cap']>): Promise<Rider> {
    const box = await this.box({ ...p, ps: { ...p.ps, align: 'left' } }, blocks, i, this.frame, null)
    const h = partH(box, 0, box.lines.length)
    const w = (box.lines[0]?.inked ?? 0) + box.m.padL
    const space = cap.space * PX
    return {
      stand: (top) => {
        const { page, frame } = this
        return {
          ...(cap.margin ? {} : { box: { x: frame.x, y: top, w, h, fl: capFloat(cap.space) } }),
          low: top + h,
          draw: () => {
            drawPara(box, 0, box.lines.length, cap.margin ? frame.x - w - space : frame.x, top, this.sinkOf(page), false)
            this.mark(page)
          },
        }
      },
    }
  }

  /** those that wait for a paragraph stand where the text is: none comes for them */
  private async dropRiders() {
    for (const r of this.riders) {
      let stood = r.stand(this.page.y, this.page.y)
      if (!this.atTop && stood.low > this.bottom + 0.01) {
        await this.advance()
        stood = r.stand(this.page.y, this.page.y)
      }
      if (stood.box) this.page.floats.push(stood.box)
      stood.draw()
    }
    this.riders = []
  }

  /**
   * Whether floating table `i` waits for the paragraph after it, which it floats beside. One that no paragraph comes
   * for, that is higher than a page, that calls a footnote or stands in unequal columns is laid out in the flow.
   */
  private async ride(blocks: Block[], i: number): Promise<boolean> {
    const t = blocks[i] as Table
    const fl = t.fl
    if (!fl || this.page.setup.colOwn || (!this.riders.length && !anchorComes(blocks, i, blocks.length))) return false
    let tb = await this.tableBox(t)
    if (!this.floats(tb)) return false
    const h = tb.rows.reduce((a, r) => a + r.h, 0)
    const at = this.bodyAt.get(t)
    const key = at === undefined ? '' : `t${at}`
    this.riders.push({
      stand: (_top, paraTop) => {
        const { page, frame } = this
        const s = page.setup
        // (one the page was made with is on it already: it is drawn there)
        const was = this.early.at.get(key)
        const there = was?.page === page.index ? was.box : undefined
        const box = there ?? { ...placeTableFloat(fl, tb.w, h, frame.x, frame.w, paraTop, s, !!s.mirror && page.number % 2 === 0, page.floats, this.env.oldTables ? floatReach(t, tableReach(t)) : undefined), w: tb.w, h, fl }
        return {
          ...(there ? {} : { box }),
          low: BY_PARAGRAPH.has(fl.vRel) ? box.y + h : 0,
          draw: () => {
            this.early1(key, fl, () => box, paraTop, page)
            tb.draw(0, tb.rows.length, box.x - tb.x, box.y, this.sinkOf(page))
            this.mark(page)
          },
        }
      },
    })
    return true
  }

  private floatKey(p: Paragraph, n: number): string {
    const at = this.bodyAt.get(p)
    return at === undefined ? '' : `${at}:${n}`
  }

  /**
   * The first lines of `p` are placed on `page`, its top at `top`: its floats that are placed by the page are noted for
   * the next pass where they stand over lines set before it (see `Early`)
   */
  private anchored(p: Paragraph, box: PBox, top: number, page: PageState, frame: Frame) {
    box.m.floats.forEach((fo, n) => {
      const fl = fo.inl.fl!
      if (fl.wrap !== 'none') this.early1(this.floatKey(p, n), fl, () => this.floatBox(fo, frame.x, frame.w, top + box.before, page.setup, page.number), top, page)
    })
  }

  /** one float of those, `key` (see `Early`), its anchor at `top` on `page` */
  private early1(key: string, fl: Float, box: () => Placed, top: number, page: PageState) {
    if (!key || BY_PARAGRAPH.has(fl.vRel) || this.early.dropped.has(key)) return
    const was = this.early.at.get(key)
    if (was) {
      if (was.page === page.index) return
      this.early.at.delete(key)
      this.early.dropped.add(key)
    } else {
      const at = box()
      const [dt, dr, , dl] = fl.dist.map((d) => d * PX)
      // (over text of a column: what is above the paragraph in its own, or the lines of one before it)
      const covers = page.frames.some((f, c) => at.x - dl < f.x + f.w && at.x + at.w + dr > f.x && at.y - dt < (c === page.col ? top : page.used[c]) - 0.5 && (c === page.col ? top : page.used[c]) > f.top + 0.5)
      if (!covers) return
      this.early.at.set(key, { page: page.index, box: at })
    }
    this.early.changed = true
  }

  private count: LineCount = { n: 0 }
  private numbers = new Map<string, { m: MPara; line: Line }>()

  /**
   * The numbers of the lines [k, j) of a paragraph placed on this page, where its section numbers its lines: draws that
   * of line `x`, the lines from `from` on being drawn at `y`. (Lines of tables, notes and text boxes have none.)
   */
  private async numbersOf(box: PBox, blocks: Block[], k: number, j: number): Promise<((x: number, from: number, y: number) => void) | undefined> {
    const sec = this.curSec()
    const ln = this.sections[sec]?.sx?.lineNumbers
    if (!ln || blocks !== this.sections[sec].blocks || !countsLines(box.m.p)) return undefined
    const page = this.page
    const right = this.frame.x - lineNumberGap(ln, page.frames.length) * PX
    const shown: ({ m: MPara; line: Line } | undefined)[] = []
    for (let x = k; x < j; x++) {
      const n = countLine(this.count, ln, page, sec)
      if (n === undefined) {
        shown.push(undefined)
        continue
      }
      let one = this.numbers.get(String(n))
      if (!one) {
        const m = await measurePara(this.env, { t: 'p', ps: {}, runs: [{ t: 'text', text: String(n), s: {} }] }, this.fields(page))
        this.numbers.set(String(n), (one = { m, line: breakPara(m, 1000)[0] }))
      }
      shown.push(one)
    }
    return (x, from, y) => {
      const one = shown[x - k]
      if (!one) return
      const at = box.lines[x]
      const top = y + (from === 0 ? box.before + box.padT : -box.lines[from].top)
      drawLine(one.m, one.line, right - one.line.inked, top + at.top + at.base - one.line.base - one.line.top, page.body)
    }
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
      float: (fo, x, y, tags, at) => void this.putFloat(fo, x, this.frame.w, y, page, false, tags, at),
      ...(this.tagger ? { tag: { tagger: this.tagger, in: this.tagger.root } } : {}),
    }
  }

  // ---- notes ----------------------------------------------------------------------

  /** a note is laid out once, and once for each width where the columns of a page differ */
  private stackKey(r: NoteRef): string {
    return this.page.setup.colOwn ? `${r.join(':')}@${this.frame.w}` : r.join(':')
  }

  private async noteStack(r: NoteRef): Promise<Stack | undefined> {
    const key = this.stackKey(r)
    if (this.noteStacks.has(key)) return this.noteStacks.get(key)
    const blocks = this.input.notes[r[0]].get(r[1])
    const st = blocks?.length ? await stack(this.on, blocks, this.frame.w, this.fields(this.page), 0, this.past) : undefined
    if (st) this.noteStacks.set(key, st)
    return st
  }

  /** the separator above a page's footnotes: its height (a line of the body's size) */
  private get sepH(): number {
    return separatorH(this.env.size)
  }

  private footRoom?: FootRoom<Cursor, Part, Foot>
  /** the unit that calls the note being put */
  private calling?: number

  /** the foot of the pages: what of the notes goes on which (`notes-room.ts`, which the view goes by too) */
  private get foot(): FootRoom<Cursor, Part, Foot> {
    return (this.footRoom ??= new FootRoom(this.sepH, (foot, part, key) => {
      foot.notes.push({ part, key, x: this.frame.x, w: this.frame.w, unit: this.calling })
    }))
  }

  /**
   * What footnotes `refs` add to the page's foot (with the separator when they are its first). Notes that no page
   * holds below a line of text ask for the room of their first line only: they start under it and go on on the next
   * pages (`last`: no more text goes on this page)
   */
  private async notesHeight(refs: NoteRef[], pending: NoteRef[]): Promise<{ h: number; last?: boolean }> {
    for (const r of refs) if (r[0] === 'foot') await this.noteStack(r)
    return this.notesRoom(refs, pending.length > 0, new Set(pending.map(noteKey)))
  }

  /** the room the notes of a table's lines take, line by line (their stacks laid out before) */
  private tableNotes: NoteCost = (notes, more) => {
    const lines = new Map<number, NoteRef[]>()
    for (const n of notes) {
      const at = lines.get(n.y)
      if (at) at.push(n.ref)
      else lines.set(n.y, [n.ref])
    }
    let h = 0
    let last = false
    const counted = new Set<string>()
    for (const refs of lines.values()) {
      const one = this.notesRoom(refs, more || h > 0, counted)
      h += one.h
      last ||= !!one.last
    }
    return { h, last }
  }

  /**
   * The footnotes among `refs` that are laid out. A note called again takes no room: it stands once, where it is
   * called first (`counted`: by the lines before, not placed yet)
   */
  private stacksOf(refs: NoteRef[], counted = new Set<string>()): Stack[] {
    const out: Stack[] = []
    for (const r of refs) {
      if (this.notePages.has(noteKey(r)) || counted.has(noteKey(r))) continue
      counted.add(noteKey(r))
      const st = r[0] === 'foot' ? this.noteStacks.get(this.stackKey(r)) : undefined
      if (st) out.push(st)
    }
    return out
  }

  /** `notesHeight` of one line's notes, laid out already; `more`: others go before them on the page */
  private notesRoom(refs: NoteRef[], more: boolean, counted?: Set<string>): { h: number; last?: boolean } {
    return this.foot.room(this.footOf(this.page), this.stacksOf(refs, counted), more)
  }

  /** whether notes (laid out already) stand whole below `end` on this page */
  private notesFit(refs: NoteRef[], end: number): boolean {
    return this.foot.fits(this.footOf(this.page), this.stacksOf(refs), end)
  }

  /** a note called by a line placed: at the foot of the page, under `end`, where the text reaches */
  private async addNote(r: NoteRef, end = this.page.y, unit?: number) {
    if (r[0] !== 'foot') return
    const key = noteKey(r)
    // (called again: it is on the page of its first mark, or goes on from there)
    if (this.notePages.has(key)) return
    this.notePages.set(key, this.page.index)
    const st = await this.noteStack(r)
    if (!st) return
    // (read after the paragraph or table that calls it)
    this.tagger?.note(key)
    this.calling = unit
    this.foot.add(this.footOf(this.page), st, key, end)
    this.calling = undefined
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
      else if (b.t === 'tbl') await this.placeTable(ends, i)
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
      if (!tb) {
        const at = this.bodyAt.get(t)
        const prior = at === undefined ? undefined : edgeStyle(beside(this.input.blocks, at, -1), -1)
        byW.set(key, (tb = await tableBox(this.on, t, w, this.fields(this.page, this.curSec()), 1, prior)))
      }
    }
    return tb
  }

  /** the table rows whose notes are laid out */
  private notesLaid = new WeakSet<object>()

  private async placeTable(blocks: Block[], i: number) {
    this.head = null
    const t = blocks[i] as Table
    await this.dropRiders()
    // (the rows that begin a page: a floating table stands where it is placed)
    const breaks = t.fl ? [] : breakRows(withoutHidden(t))
    let tb = await this.tableBox(t)
    const n = tb.rows.length
    /** where the rows placed so far end (a row cut by a page end) */
    let at: TableAt | undefined
    let continued = false
    for (let guard = 0; n > 0; guard++) {
      if (guard > LIMIT_PAGES + n) throw new Error('A table could not be placed on the pages')
      if (!at?.used && this.page.content && breaks.includes(at?.ri ?? 0)) await this.newPage(this.curSec(), 'own')
      tb = await this.tableBox(t)
      // (it is not laid over a floating table or a drop cap: it begins below)
      if (!at && this.page.floats.length) this.page.y = belowSolid(this.page.floats, this.frame.x + tb.x, tb.w, this.page.y, tb.rows.reduce((a, r) => a + r.h, 0))
      const headH = tb.headH
      const page = this.page
      const frame = this.frame
      const sink = this.sinkOf(page)
      // the header rows again at the top of each page the table goes on on (when they leave room for a row)
      let headed = false
      if (continued && tb.head && (at?.ri ?? 0) >= tb.head && repeatsHead(headH, this.bottom - frame.top) && this.atTop) {
        // (the repeated rows are read once, where the table begins)
        page.y += this.placed(() => (tb.draw(0, tb.head, frame.x, page.y, { ...sink, tag: undefined }), headH + tb.headLine(at?.ri ?? 0)))
        headed = true
      }
      // (a page holding only the repeated header rows is a page the table starts on: what does not fit goes on it)
      const top = page.y
      const atTop = this.atTop || (headed && page.y <= top + 0.01)
      // (the notes of its cells laid out, so that the rows can be tried with them)
      // (the rows this page can reach, and those that reach down to them: no more, so as not to walk the table again
      // for each of its pages)
      for (let r = at?.ri ?? 0, h = 0; r < n && h <= this.room; h += tb.rows[r].h - (r === at?.ri ? at.used : 0), r++) {
        if (this.notesLaid.has(tb.rows[r]) && !page.setup.colOwn) continue
        for (const c of tb.rows[r].cells) for (const x of c.content.notes) if (x.ref[0] === 'foot') await this.noteStack(x.ref)
        this.notesLaid.add(tb.rows[r])
      }
      // rows that keep with the next are not parted from it: the part ends before the first of them that do not fit
      const from = at?.ri ?? 0
      const used = at?.used ?? 0
      const limit = this.bottom - page.top
      // (a chain too long for a page, the table in it, is cut as any text)
      const loose = this.looseIn === blocks && i <= this.loose
      const keeps = loose ? [] : this.keptOf(t, tb, limit)
      const left = (r: number) => (r === from && used ? tb.rows[r].h - used + tb.rows[r].line : tb.rows[r].h)
      const after = keeps[n - 1] && i + 1 < blocks.length ? (await this.chainNeed(blocks, i + 1, i)).need : 0
      /** the next row that begins a page: the part ends above it at the latest */
      const stop = breaks.find((r) => r > from)
      const fit = keepBreak(keeps, left, from, this.room, atTop, after <= limit ? after : 0)
      const upto = stop !== undefined && !(fit !== undefined && fit < stop) ? stop : fit
      if (upto === from) {
        await this.advance()
        continue
      }
      const part = tb.take(at, this.room, { force: atTop, upto }, tb.head, this.tableNotes)
      // (not the header rows alone at the foot of a page)
      const headOnly = !atTop && !!part.next && part.next.ri <= tb.head && part.next.ri > (at?.ri ?? 0) && part.next.ri !== stop
      if (!part.none && !headOnly) {
        // (in text columns, row by row for the balancing; the rows of a merged cell together)
        if (page.frames.length > 1)
          for (const [a, b] of part.joined) {
            page.y += this.placed(() => (part.drawRows(a, b, frame.x, page.y, sink), part.rows.slice(a, b).reduce((h, v) => h + v, 0)), 0, b === part.rows.length ? part.below : 0)
            this.keptNext = !!keeps[from + b - 1]
          }
        else page.y += this.placed(() => (part.draw(frame.x, page.y, sink), part.h))
        // (the footnotes the lines call, at the foot of this page)
        for (const x of part.notes) await this.addNote(x.ref, page.y - part.below, page.frames.length > 1 ? page.units.length - 1 : undefined)
        this.mark(page)
        at = part.next
        if (!at) return
        continued = true
        if (at.ri === stop && !at.used) continue
      } else continued = !!at
      await this.advance()
    }
  }

  // ---- finishing a page -----------------------------------------------------------

  private async finish(p: PageState): Promise<Page> {
    const s = p.began
    const W = s.w * PX
    const H = s.h * PX
    const items: DrawItem[] = [{ t: 'path', d: rectPath(0, 0, W, H), fill: { t: 'color', color: color(this.input.meta.back) ?? { r: 255, g: 255, b: 255, a: 1 } } }]
    const sec = this.sections[p.sec]
    // page borders
    const pbr = sec.sx?.borders
    const box = borderBox(sec.sx, p, s)
    if (pbr && box) {
      const [x1, y1, x2, y2] = box.map((v) => v * PX)
      if (pbr.top) items.push(...borderLine(pbr.top, x1, y1, x2, y1))
      if (pbr.bottom) items.push(...borderLine(pbr.bottom, x1, y2, x2, y2, true))
      if (pbr.left) items.push(...borderLine(pbr.left, x1, y1, x1, y2))
      if (pbr.right) items.push(...borderLine(pbr.right, x2, y1, x2, y2, true))
    }
    // header and footer, with the page's fields; their floats (watermarks, logos) by the page
    const ids = this.hfIds(p)
    const hfBack: DrawItem[] = []
    const hfGround: DrawItem[] = []
    const hfUnder: DrawItem[] = []
    const hfItems: DrawItem[] = []
    const hfFront: DrawItem[] = []
    const hfLevel = new Map<DrawItem, number>()
    const drawHf = (part: Stack, y: number) => {
      const floats: (Placed & { out: DrawItem[] })[] = []
      part.draw(s.ml * PX, y, {
        items: hfItems,
        back: hfBack,
        ground: hfGround,
        anchor: () => {},
        heading: () => {},
        float: (fo, x, y, _tags, at) => {
          const box = at ? { ...at, w: fo.w, h: fo.h, fl: fo.inl.fl! } : this.floatBox(fo, x, (s.w - s.ml - s.mr) * PX, y, s, p.number)
          const out: DrawItem[] = []
          fo.draw(box.x, box.y, out)
          floats.push({ ...box, out })
        },
      })
      const under = underText(floats)
      floats.forEach(({ fl, out }, i) => {
        for (const it of out) {
          ;(fl.behind ? hfBack : under[i] ? hfUnder : hfFront).push(it)
          hfLevel.set(it, levelOf(fl))
        }
      })
    }
    const hb = await this.hfBox(ids.header, s, p)
    const fb = await this.hfBox(ids.footer, s, p)
    const head = hb.box
    const foot = fb.box
    this.hfLast = new Map([[hb.key, head], [fb.key, foot]].filter((e): e is [string, Stack] => !!e[0] && !!e[1]))
    for (const k of p.hfKeys) this.releaseHf(k)
    // (a header or footer of other height than the text was placed by, with the page count known: another pass)
    if (Math.abs((head?.h ?? 0) - p.hfH[0]) > 0.01 || Math.abs((foot?.h ?? 0) - p.hfH[1]) > 0.01) this.hfMoved = true
    if (head) drawHf(head, s.header * PX)
    if (foot) drawHf(foot, H - s.footer * PX - foot.h)
    // footnotes at the foot of the text, below a separator
    const notes: DrawItem[] = []
    for (const foot of [...p.done, ...p.feet]) {
      if (!foot.notes.length) continue
      const { x, w } = foot.notes[0]
      let y = p.bottom - foot.notesH
      const sy = y + this.sepH / 2
      notes.push({ t: 'path', d: [{ k: 'M', x, y: sy }, { k: 'L', x: x + Math.min(144 * PX, w / 3), y: sy }], stroke: { paint: { t: 'color', color: { r: 0, g: 0, b: 0, a: 1 } }, width: 0.75 } })
      y += this.sepH
      const sink: Sink = { items: notes, back: notes, anchor: () => {}, heading: () => {}, float: () => {} }
      for (const n of foot.notes) {
        n.part.draw(n.x, y, this.tagger ? { ...sink, tag: { tagger: this.tagger, in: this.tagger.note(n.key) } } : sink)
        y += n.part.h
      }
    }
    // the text between the margins of a section that centers it (or puts it at the bottom)
    this.separate(p)
    let body: DrawItem[] = p.body
    const dy = dropOf(sec.sx, p.bottom - this.footH(p) - Math.max(p.y, ...p.used))
    if (dy > 0) {
      body = [{ t: 'group', transform: [1, 0, 0, 1, 0, dy], items: p.body }]
      for (const a of p.anchors) a.y += dy
      for (const o of p.outline) o.y += dy
    }
    // (the rest of the page, header and footer, notes and borders)
    this.hold(items)
    for (const of of [hfBack, hfGround, hfUnder, hfItems, hfFront]) this.hold(of)
    this.hold(notes)
    return {
      w: W,
      h: H,
      // (the header and footer, their text too, are under all of the body, what is behind its text included)
      items: items.concat(stacked(hfBack, hfLevel), hfGround, stacked(hfUnder, hfLevel), hfItems, stacked(hfFront, hfLevel), stacked(p.back, p.level), body, notes, stacked(p.front, p.level)),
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
