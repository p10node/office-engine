import { gone } from '../../core/docx/hidden'
import { BY_PARAGRAPH, floatSize, floatsTable, placeObject, placeTableFloat, takenDown, wrapsText } from '../../core/docx/layout/place'
import { asHighAsText } from '../../core/docx/rel-size'
import { beside, spaceOf, breakOf, dropsSpace, type Begun } from '../../core/docx/spacing'
import { anchorComes, bandsOf, belowSolid, clearedTop, clearsIn, rides, type Band, type Placed, capFloat, capOf, lowered } from '../../core/docx/wrap'
import { columnWidths } from '../../core/docx/table-fit'
import { encodeStrips } from './beside'
import { breakRows, keepBreak, keptRows, repeatsHead, rowKeepsNext, startsPage } from '../../core/docx/keep-rows'
import { FootRoom, type FootPage, type NoteBody, type NotePart } from '../../core/docx/notes-room'
import { floatReach, tableLeft, tableReach, withoutHidden } from '../../core/docx/table-look'
import { cutRow, type RowBreak, type RowUnits } from './rowcut'
import { columnsIn, countLine, countsLines, HF_OF, numberPage, pageLeftOut, samePaper, sectionsOf, sidesOf, type LineCount, type PageNumbering, type Section, LEAST_TEXT, type HFPageKind, endsEmpty, flatEnd } from '../../core/docx/sections'
import { DEFAULT_PAGE, type Float, type Inline, type Block, type DocxMeta, type HFKind, type PageSetup, type Paragraph, type Table } from '../../core/docx/types'

/** a section as the view lays its pages out */
export interface ViewSection extends Section {
  /**
   * The setup its pages have: its own, but for the side margins and text columns of sections joined by continuous
   * breaks, which are those of the last of them (a page of the view has one set of them)
   */
  box: PageSetup
  /** the same for its pages with an even number, where they differ (facing pages: left and right are exchanged) */
  evenBox?: PageSetup
  /** the width its text is set in (one column; the first, where they are not equal), pt */
  width: number
  /** columns that are not equal: the width of each, pt */
  widths?: number[]
  /** the height of a page's text, px */
  avail: number
  cols: number
  /** it starts on a new page */
  breaks: boolean
}

export function viewSections(blocks: Block[], meta: DocxMeta | null): ViewSection[] {
  const merged = meta?.page ?? DEFAULT_PAGE
  // (the body's "different first page" as it is now; how the last section starts is known once the document is loaded)
  const sx = meta?.sx && { ...meta.sx, titlePg: meta.titlePg }
  const found = sectionsOf(blocks, { page: merged, sx, sects: meta?.sects, sectHf: meta?.sectHf, sectKind: meta?.final ? meta.sectKind : undefined })
  const last = found[found.length - 1]
  // the body's section shows the parts the editor changes
  if (meta?.refs && last.end === blocks.length) last.hf = { ...last.hf, ...Object.fromEntries(Object.entries(meta.refs).filter(([, id]) => id)) }
  const out = found.map((s): ViewSection => ({ ...s, box: merged, width: 0, avail: 0, cols: 1, breaks: true }))
  out.forEach((s, i) => (s.breaks = !i || !(s.kind === 'continuous' && samePaper(out[i - 1].page, s.page))))
  for (let i = out.length - 1; i >= 0; i--) {
    const s = out[i]
    const next = out[i + 1]
    const own = sidesOf(s.page)
    const side = next && !next.breaks ? next.box : own
    s.box = { ...own, ml: side.ml, mr: side.mr, cols: side.cols, colGap: side.colGap, colOwn: side.colOwn, colSep: side.colSep }
    if (own.mirror) s.evenBox = { ...s.box, ml: s.box.mr, mr: s.box.ml }
    s.cols = side.cols && side.cols > 1 ? side.cols : 1
    s.width = (s.box.w - s.box.ml - s.box.mr - (s.cols > 1 ? (side.colGap ?? 36) : 0) * (s.cols - 1)) / s.cols
    if (side.colOwn) s.width = (s.widths = columnsIn(s.box).map((c) => c.w))[0]
    s.avail = (s.box.h - s.box.mt - s.box.mb) * (4 / 3)
  }
  return out
}

/** text measured for the one is right for the other: their columns are as wide, their lines on the same grid */
export const sameWidths = (a: ViewSection, b: ViewSection) => a.width === b.width && a.widths?.join() === b.widths?.join() && a.sx?.grid === b.sx?.grid && a.sx?.chars === b.sx?.chars

/** the section of block `bi` (the break that ends one is its own) */
export function sectionOf(secs: Section[], bi: number): number {
  let lo = 0
  let hi = secs.length - 1
  while (lo < hi) {
    const m = (lo + hi) >> 1
    if (secs[m].end < bi) lo = m + 1
    else hi = m
  }
  return lo
}

/** what `secsFor` keeps between renders */
export interface SectionCache {
  version: number
  meta: DocxMeta | null
  breaks: Block[]
  /** blocks come after the last break: the body's section has pages */
  tail: boolean
  secs: ViewSection[]
}

/**
 * `viewSections`, the same list as long as the breaks and the document's properties are the same: only where the
 * sections end moves (typing), and that is written into it.
 */
export function secsFor(blocks: Block[], meta: DocxMeta | null, version: number, cache: { current?: SectionCache }): ViewSection[] {
  const c = cache.current
  // (the blocks change with the version only)
  if (c && c.version === version && c.meta === meta) return c.secs
  const breaks: Block[] = []
  const ends: number[] = []
  for (let i = 0; i < blocks.length; i++)
    if (blocks[i].t === 'sect') {
      breaks.push(blocks[i])
      ends.push(i)
    }
  const tail = !breaks.length || ends[ends.length - 1] < blocks.length - 1
  if (c && c.meta === meta && c.tail === tail && c.breaks.length === breaks.length && breaks.every((b, i) => b === c.breaks[i])) {
    c.secs.forEach((s, i) => (s.end = i < ends.length ? ends[i] : blocks.length))
    c.version = version
    return c.secs
  }
  const secs = viewSections(blocks, meta)
  cache.current = { version, meta, breaks, tail, secs }
  return secs
}

export interface ViewPage extends PageNumbering {
  /** how many pages hold text of its section (SECTIONPAGES) */
  sectionPages: number
  /** how many pages the document has (NUMPAGES): a page left out before a section (`pageLeftOut`) counts, as in the PDF */
  docPages: number
  /** an empty page stands before it, to begin its section on the right side of a sheet: Word prints it and does not show it */
  afterBlank?: boolean
}

/** the numbering of the page after `from` that begins in section `sec`; `blank`: a page is left out before it */
function pageAfter(from: PageNumbering | undefined, sec: number, secs: ViewSection[], evenOdd: boolean | undefined): PageNumbering & { blank: boolean } {
  // (one that goes on on the page of the section before begins no page)
  const left = secs[sec].breaks ? pageLeftOut(from, sec, secs[sec], evenOdd) : undefined
  return { ...numberPage(left ?? from, sec, secs[sec].sx, evenOdd), blank: !!left }
}

/** each page's section, number and header / footer kind */
export function numberPages(pages: PageSlice[], secs: ViewSection[], meta: DocxMeta | null): ViewPage[] {
  const count: number[] = []
  let prev: PageNumbering | undefined
  let blank = 0
  const after = new Set<PageNumbering>()
  const out = pages.map((p) => {
    const sec = Math.min(p.sec ?? 0, secs.length - 1)
    const { blank: left, ...at } = pageAfter(prev, sec, secs, meta?.evenOdd)
    prev = at
    if (left) {
      blank++
      count[sec] = (count[sec] ?? 0) + 1
      after.add(prev)
    }
    // (the sections whose text is on it: its own, and those continuous breaks bring onto it)
    for (let s = sec; s === sec || (s < secs.length && secs[s - 1].end < p.end - 1); s++) count[s] = (count[s] ?? 0) + 1
    return prev
  })
  return out.map((p) => ({ ...p, sectionPages: count[p.sec], docPages: pages.length + blank, ...(after.has(p) ? { afterBlank: true } : {}) }))
}

/**
 * The header and footer a page shows (`at`: its kind and its section's parts), the kind the editor's dialog changes for
 * each, and whether that is the part shown: the dialog changes the parts of the last section only, and offers the first
 * page's only with "different first page" on there. An even page without an even part shows none, as in Word; the
 * editor does not change even parts, so there it offers the default ones.
 */
export function pageHF(meta: DocxMeta | undefined, at: { hfKind: PageNumbering['hfKind']; refs: Section['hf'] }): { header?: Block[]; footer?: Block[]; hk: HFKind; fk: HFKind; editHeader: boolean; editFooter: boolean } {
  const [h, f] = HF_OF[at.hfKind]
  const part = (k: typeof h | typeof f) => meta?.parts?.get(at.refs[k] ?? '')
  const [hk, fk] = HF_OF[at.hfKind === 'first' ? 'first' : 'default']
  const edits = (k: HFKind) => at.refs[k] === meta?.refs?.[k] && (at.hfKind !== 'first' || !!meta?.titlePg)
  return { header: part(h), footer: part(f), hk, fk, editHeader: edits(hk), editFooter: edits(fk) }
}

/**
 * Where a block can be split, as the measure pass read it: its lines (a paragraph) or rows (a table). A block without
 * one is placed whole.
 */
export interface Lines {
  /** the top of each line / row and the bottom of the last, from the top of the block (px) */
  ys: number[]
  /** paragraph: the offset each line starts at, read once a page ends inside the paragraph (undefined: not read yet) */
  at?: (number | undefined)[]
  /** paragraph: how high each of its text boxes with text going round it is where higher than it says, by its character */
  grown?: Record<number, number>
  /** paragraph: what its last line has below it that need not go on the page (px, see `spareRoom`) */
  spare?: number
  /** how wide a drop cap is */
  cap?: number
  /** paragraph: where the line after each of its text wrapping breaks begins (px; below zero: there is none) */
  clears?: number[]
  /** paragraph: how much of what is above a line is empty, for one put below floats by such a break (by its number) */
  gaps?: Record<number, number>
  /** paragraph on a line grid: how much of the foot of its lines is empty, of each where they differ; that needs no room at the foot of a page */
  under?: number | number[]
  /** table: how many leading rows repeat at the top of each following page (w:tblHeader) */
  head?: number
  /** table: row boundaries it does not break at (a merged cell going on below them would not fit above) */
  keep?: number[]
  /** table: where each row can be cut between lines of its cells */
  rows?: (RowUnits | undefined)[]
  /** the marks of footnotes in it, in the order of the text */
  notes?: NoteMark[]
}

/** where a part of a paragraph that goes on with line `j` ends */
export const endBefore = (l: Lines, j: number): number => l.ys[j] - (l.gaps?.[j] ?? 0)

/** where the mark of a footnote is in a measured block */
export interface NoteMark {
  /** its note, by `noteKey` */
  key: string
  /** the line (a paragraph) or row (a table) it is on */
  unit: number
  /** what tells its line from the others of that unit (a row has many) */
  line: number
  /** table: the cell (as `rows` counts them), the block in it and the line of that block, where the row can be cut */
  cell?: { c: number; b: number; l: number }
}

/** what of a note a page shows: its lines and rows [from, to) */
export interface PageNote {
  key: string
  from: number
  to: number
  /** the width it was measured in, where that is not its section's first column's */
  w?: number
  /** the column it stands under (undefined: the first) */
  col?: number
}

export type NotePiece = NotePart<number> & { from: number; to: number; w?: number }

/** the notes of a document as `paginate` needs them */
export interface PageFootnotes {
  /** the height of the separator above them (px) */
  sep: number
  /** a footnote as measured, in `width` where the columns are not equal; undefined: it is not (yet), and takes no room */
  body(key: string, width?: number): NoteBody<number, NotePiece> | undefined
  /** the blocks from this one on are those of the endnotes, which follow the body */
  ends?: number
}

/**
 * The blocks [start, end) of a page and the height they take. The first may have begun on an earlier page (`from`),
 * the last may go on on the next one (`to`): lines of a paragraph, rows of a table.
 */
export interface PageSlice {
  start: number
  end: number
  used: number
  /** the line / row block `start` starts at on this page (0: its start) */
  from: number
  /** the line / row block `end - 1` stops before on this page; undefined: it ends here */
  to?: number
  /** table rows cut by the page: row `from` goes on from this break, row `to - 1` ends at this one */
  fromRow?: RowBreak
  toRow?: RowBreak
  /** text columns: where each column after the first starts, as [block, line / row, the break of a row cut there] */
  cols?: [number, number, RowBreak?][]
  /** the paragraphs beside floats, by their block: the room the floats take of them (`beside.tsx`) */
  wraps?: Record<number, string>
  /** the floating tables, by their block: how far from where the block is they stand, `x,y` px */
  stand?: Record<number, string>
  /** tables of the flow that begin lower, below a floating table or a drop cap: by their block, px */
  down?: Record<number, number>
  /** paragraphs at the top of a page or column that leave out the space above them: by their block, px (see `dropsSpace`) */
  bare?: Record<number, number>
  /** the section the page begins in, when pages are cut by sections */
  sec?: number
  /** the paper, margins and columns the page was cut with */
  setup?: ViewSection
  /** its margins above and below the text (pt) and the text's height (px), where a header or footer is taller than its margin */
  area?: { mt: number; mb: number; avail: number }
  /** the footnotes at its foot, and the height they take with their separator (px) */
  notes?: PageNote[]
  notesH?: number
  /**
   * a page with endnotes: what it shows, their blocks counted after the body's. The slice itself holds the body's
   * blocks only, which is all that is edited, searched and gone to
   */
  all?: PageSlice
}

/** the text's margins on a page of a section and of a kind, by the header and footer it shows */
export interface PageAreas {
  evenOdd?: boolean
  of(sec: number, kind: HFPageKind, box: PageSetup): { mt: number; mb: number }
}

/** a block as it was measured in one width */
export interface Sized {
  h: number
  l?: Lines
}

/**
 * Columns that are not equal: what each block is in each of their widths (pt). `rest`: a paragraph from offset `o` on,
 * for one that goes on in a column of another width; what is not measured yet is noted by `want`, and taken as it is in
 * a paragraph set in that width from its start.
 */
export interface Uneven {
  whole(b: Block, w: number): Sized | undefined
  rest(b: Block, o: number, w: number): Sized | undefined
  want(b: Block, i: number, o: number, w: number): void
}

/**
 * What pagination needs where text goes round floats. A block beside floats is measured with their strips (`sig`, see
 * `beside.tsx`): until it is, it is noted by `want` and taken as it is with nothing beside it.
 */
export interface PageWraps {
  oldTables?: boolean
  /** a block as measured with nothing beside it */
  plain(b: Block): Sized | undefined
  sized(b: Block, sig: string): Sized | undefined
  want(b: Block, i: number, sig: string): void
  /** the blocks whose height and lines are now those beside floats */
  beside: WeakSet<Block>
}

/** what the document says of the space above and below its paragraphs (`DocxMeta`) */
export type SpaceRules = Pick<DocxMeta, 'addSpace' | 'modern'>

/** the floats of the page a float over lines set before its paragraph begins on (see `Early` in flow.ts) */
interface Early {
  at: Map<string, { page: number; box: Placed }>
  dropped: Set<string>
  changed: boolean
}

/** the floats of each paragraph that text goes round, with the offsets of their characters */
const wrapping = new WeakMap<Block, { x: Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float }; o: number }[]>()

export function floatsOf(b: Block): { x: Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float }; o: number }[] {
  let out = wrapping.get(b)
  if (out) return out
  out = []
  if (b.t === 'p') {
    let o = 0
    for (const x of b.runs) {
      if (wrapsText(x)) out.push({ x, o })
      o += x.t === 'text' ? x.text.length : 1
    }
  }
  wrapping.set(b, out)
  return out
}

/** how high a floating text box is by its text, as measured: as high as that, or not lower */
function tallOf(x: Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float }, o: number | undefined, l: Lines | undefined): number | undefined {
  const text = (o !== undefined && l?.grown?.[o]) || 0
  return text ? (asHighAsText(x) ? text : Math.max(floatSize(x).h, text)) : undefined
}

const EPS = 0.01
const PX = 96 / 72
/** px: a line, where only that one is there at all counts */
const LINE = 16

/** what of the foot of line `j` is empty (px) */
const underAt = (l: Lines | undefined, j: number): number => (typeof l?.under === 'object' ? (l.under[j] ?? 0) : (l?.under ?? 0))
/** where the text of such a part ends: what is empty at the foot of its last line needs no room */
const inkBefore = (l: Lines, j: number): number => endBefore(l, j) - underAt(l, j - 1)

/** the rest of a paragraph from offset `o` on, as its lines are where it was set in that width from its start */
function guess(all: Sized | undefined, o: number): Sized {
  const at = all?.l?.at
  if (!at) return { h: all?.h ?? 0 }
  let m = at.length - 1
  while (m > 0 && (at[m] ?? 0) > o) m--
  const y = m ? all.l!.ys[m] : 0
  const notes = all.l!.notes?.filter((x) => x.unit >= m).map((x) => ({ ...x, unit: x.unit - m, line: x.line - m }))
  return { h: all.h - y, l: { ...(all.l!.under ? { under: typeof all.l!.under === 'number' ? all.l!.under : all.l!.under.slice(m) } : {}), ys: all.l!.ys.slice(m).map((v) => v - y), at: [o, ...at.slice(m + 1)], ...(notes ? { notes } : {}) } }
}

/** a block of which the lines / rows before `j` are those of `a`, and the others start at `y` of `rest` */
function joined(a: { ys: number[]; l?: Lines }, j: number, rest: Sized, y: number, from: number): Sized {
  const ys = rest.l && rest.l.ys.length >= 2 ? rest.l.ys : [y, rest.h]
  const base = a.ys[j]
  const at = a.l?.at && [...a.l.at.slice(0, j), ...(rest.l?.at?.slice(from) ?? [a.l.at[j]])]
  // (the marks above the cut as they were, those below as the rest has them; a paragraph's line is its unit)
  const moved = (x: NoteMark) => (x.cell ? { ...x, unit: x.unit - from + j } : { ...x, unit: x.unit - from + j, line: x.line - from + j })
  const under = (a.l?.under || rest.l?.under) && ys.length > 1 && [...Array.from({ length: j }, (_, k) => underAt(a.l, k)), ...ys.slice(from + 1).map((_, k) => underAt(rest.l, from + k))]
  const notes = (a.l?.notes || rest.l?.notes) && [...(a.l?.notes?.filter((x) => x.unit < j) ?? []), ...(rest.l?.notes?.filter((x) => x.unit >= from).map(moved) ?? [])]
  return { h: base + rest.h - y, l: { ...a.l, ys: [...a.ys.slice(0, j + 1), ...ys.slice(from + 1).map((v) => base + v - y)], ...(at ? { at } : {}), ...(under ? { under } : {}), ...(notes ? { notes } : {}) } }
}

/** the header rows of a table (none when it has no other rows) */
const headRows = (l: Lines | undefined): number => (l?.head && l.head < l.ys.length - 1 ? l.head : 0)

/** those it repeats at the top of the pages it goes on on */
export function headOf(l: Lines | undefined, avail: number): number {
  const head = headRows(l)
  return head && repeatsHead(l!.ys[head] - l!.ys[0], avail) ? head : 0
}

/**
 * A part of a table whose cells stand apart (`gap`, px) is drawn with the whole gap above its first row and below its
 * last one, as the whole table has at its edges. As in the PDF, a part has there only what is of its rows: half a gap
 * beside a row it shares a gap with, none beside a row cut through. This much of what is drawn takes no room. `from`,
 * `to`: its rows of `n`; `head`: the header rows stand above it again (with them the table begins as it does).
 */
export function spacingTrim(gap: number, from: number, to: number, n: number, head: boolean, fromRow?: RowBreak, toRow?: RowBreak): { top: number; bottom: number } {
  return {
    top: head ? 0 : fromRow ? gap : from > 0 ? gap / 2 : 0,
    bottom: toRow ? gap : to < n ? gap / 2 : 0,
  }
}

/** the gap between the cells of a table that stand apart, px (0: they do not) */
export const gapOf = (b: Block): number => (b.t === 'tbl' ? ((b.look?.gap ?? 0) * 4) / 3 : 0)

/**
 * The height the rows [k, j) of a table take on a page, the header rows above them included (`headH`), with `at` the
 * break the first goes on from and `part` the one the last ends at. `ys` and `h` are those of the whole table: where
 * each row begins, the foot of the last, and its height; `n` its rows.
 */
export function partHeight(gap: number, ys: number[], h: number, n: number, headH: number, k: number, j: number, at?: RowBreak, part?: RowBreak): number {
  const trim = spacingTrim(gap, k, j, n, k > 0 && headH > 0, at, part)
  /** what is above the first row's place, and below the last one's */
  const above = k === 0 && !at ? ys[0] : (k > 0 ? headH : 0) + (gap ? ys[0] - trim.top : 0)
  const below = j === n && !part ? h - ys[n] : gap ? h - ys[n] - trim.bottom : 0
  const rowH = (r: number) => ys[r + 1] - ys[r] - (r + 1 < n ? gap : 0)
  let rows = j > k ? ys[j] - ys[k] - (j < n ? gap : 0) : 0
  if (j > k && at) rows -= rowH(k) - at.rest
  if (j > k && part) rows -= (j - 1 === k && at ? at.rest : rowH(j - 1)) - part.h
  return above + rows + below
}

/** the lines / rows a block is cut into: its measured lines, or one unit as tall as the block */
function unitsOf(h: number, l: Lines | undefined): { ys: number[]; n: number } {
  if (l && l.ys.length >= 2) return { ys: l.ys, n: l.ys.length - 1 }
  return { ys: [0, h], n: 1 }
}

/**
 * Cuts the blocks into pages. A paragraph that does not fit what is left of a page is split between two lines, a table
 * between two rows, its header rows repeated at the top of the next page; a block with no line or row that fits
 * starts the next page, and one that does not fit an empty page either (one line or one row taller than the page) is
 * placed anyway: its page grows (`used` > `avail`). The space after the last paragraph of a page needs no room.
 * Keep rules choose the cut: widow / orphan control, keep lines together, keep with next (see `kept`, `chain`).
 * With text columns (`cols` > 1) a page holds `cols` columns of `avail`, filled the same way one after the other;
 * `used` is the tallest. With `secs`, a page has the height and columns of the section it begins in, and they say where
 * a new page begins (`avail`, `cols` and `lastKind` are not used), and `areas` where tall headers and footers leave less.
 */
export function paginate(
  blocks: Block[],
  heights: WeakMap<Block, number>,
  count: number,
  avail: number,
  cols = 1,
  lastKind = 'nextPage',
  lines?: WeakMap<Block, Lines>,
  secs?: ViewSection[],
  measuredIn?: WeakMap<Block, ViewSection>,
  uneven?: Uneven,
  areas?: PageAreas,
  footnotes?: PageFootnotes,
  wraps?: PageWraps,
  rules?: SpaceRules,
): PageSlice[] {
  const early: Early = { at: new Map(), dropped: new Set(), changed: false }
  let pages: PageSlice[]
  // (a float placed by the page over text set before it: cut again with it there from the start of its page)
  let pass = 0
  do {
    early.changed = false
    pages = cutPages(blocks, heights, count, avail, cols, lastKind, lines, secs, measuredIn, uneven, areas, footnotes, wraps, early, rules)
  } while (early.changed && ++pass < 3)
  return pages
}

function cutPages(
  blocks: Block[],
  heights: WeakMap<Block, number>,
  count: number,
  avail: number,
  cols: number,
  lastKind: string,
  lines: WeakMap<Block, Lines> | undefined,
  secs: ViewSection[] | undefined,
  measuredIn: WeakMap<Block, ViewSection> | undefined,
  uneven: Uneven | undefined,
  areas: PageAreas | undefined,
  footnotes: PageFootnotes | undefined,
  wraps: PageWraps | undefined,
  early: Early,
  rules?: SpaceRules,
): PageSlice[] {
  /** the section of the block being placed */
  let sec = 0
  /**
   * the setup of the page that starts with block `start`: its section's, or the one that block was measured in while
   * it waits to be measured in another width (the page stays as it is until then)
   */
  const setupFor = (start: number) => {
    const s = secs![Math.min(sec, secs!.length - 1)]
    const was = blocks[start] && measuredIn?.get(blocks[start])
    return was && !sameWidths(was, s) ? was : s
  }
  let setup: ViewSection | undefined
  let number: PageNumbering | undefined
  /** that of the page before */
  let was: PageNumbering | undefined
  /** what a page that starts with block `start` is cut with */
  const begin = (start: number): Partial<PageSlice> => {
    if (!secs) return {}
    ;({ avail, cols } = setup = setupFor(start))
    const out: Partial<PageSlice> = { sec, setup }
    if (!areas) return out
    const s = Math.min(sec, secs.length - 1)
    number = pageAfter((was = number), s, secs, areas.evenOdd)
    const { box } = setup
    const { mt, mb } = areas.of(s, number.hfKind, box)
    if (mt === box.mt && mb === box.mb) return out
    avail = Math.max(LEAST_TEXT, (box.h - mt - mb) * (4 / 3))
    return { ...out, area: { mt, mb, avail } }
  }
  // a section's type says how it starts: the break after a section is the next section's ('continuous': no new page);
  // the last section's is the body's (known once loaded)
  const breakAfter = new Map<number, string>()
  let nextKind = lastKind
  for (let i = blocks.length - 1; i >= 0; i--) {
    const b = blocks[i]
    if (b.t !== 'sect') continue
    breakAfter.set(i, nextKind)
    nextKind = b.kind
  }
  const pages: PageSlice[] = []
  let cur: PageSlice = { start: 0, end: 0, used: 0, from: 0, ...begin(0) }
  let col = 0
  /**
   * The column the text is in of its own section's. They are the page's only where the sections on it have as many:
   * a page has one set of columns here (#204), and each section has its own in the PDF.
   */
  let own = 0
  const ownCols = () => (secs ? columnsIn(secs[Math.min(sec, secs.length - 1)].page).length : cols)
  /** height used in the column, and the same without the space after its last paragraph */
  let y = 0
  let ink = 0
  /** how the page or column being filled began */
  let begun: Begun = 'section'
  /** a section begins below other text of the page: its columns do not begin at the top of the page */
  let under = false
  /** the space above the block being placed that is left out, at the top of a page or column (px) */
  let bare = 0
  /** that space where the block would begin the next page: it needs so much less there */
  let spare = 0
  /** the footnotes at the foot of the page being filled (`notes-room.ts`, which the PDF goes by too) */
  type Foot = FootPage & { notes: PageNote[] }
  const footOf = (): Foot => ({ top: 0, bottom: avail, notes: [], notesH: 0, carried: false, full: false })
  let fp = footOf()
  const foot = footnotes && new FootRoom<number, NotePiece, Foot>(footnotes.sep, (page, part, key) => void page.notes.push({ key, from: part.from, to: part.to, ...(part.w !== undefined ? { w: part.w } : {}) }))
  /** where the text of the column ends: above the footnotes; none goes on a page a note fills */
  const bottom = () => (fp.full ? y : avail - fp.notesH)
  /** nothing is on the page or column: what does not fit goes on it anyway (not where notes go on) */
  /** what stands above the block being placed and counts as nothing: the separator of the endnotes */
  let lead = 0
  const atTop = () => y <= lead + EPS && !fp.carried && !fp.full
  /** how high the page's columns reach, each with its notes */
  let reach = 0
  /** the floats of the page being filled, in its px */
  let floats: Placed[] = []
  const startFloats = () => {
    floats = []
    for (const e of early.at.values()) if (e.page === pages.length) floats.push(e.box)
    mark = floats.length
  }
  /** the strips of the block being placed ('': none beside it) */
  let sig = ''
  /** how many floats the page has but for those of the block being placed */
  let mark = 0
  /** where the floats of that block stand, by their characters */
  const stands = new Map<number, Placed>()
  /** drop caps and floating tables that wait for the paragraph they go with (see `rides`) */
  let pend: { i: number; b: Block; h: number; l?: Lines }[] = []
  /** where the floating tables of those stand, by their blocks */
  const tableAt = new Map<number, Placed>()
  /** the column being filled, on its page (px) */
  const column = () => {
    const even = (number?.number ?? pages.length + 1) % 2 === 0
    const box = even && setup!.evenBox ? setup!.evenBox : setup!.box
    const columns = columnsIn(box)
    const c = columns[Math.min(col, columns.length - 1)]
    return { box, even: !!box.mirror && even, left: (box.ml + c.x) * PX, width: c.w * PX, pageTop: (cur.area?.mt ?? box.mt) * PX }
  }
  /** puts what waits beside a paragraph whose top is the text's, its own text beginning at `paraTop` */
  const stand = (paraTop: number) => {
    const { box, even, left, width, pageTop } = column()
    tableAt.clear()
    for (const p of pend) {
      const cap = p.b.t === 'p' ? capOf(p.b) : undefined
      if (cap) {
        if (!cap.margin) floats.push({ x: left, y: pageTop + y + bare, w: p.l?.cap ?? 0, h: p.h, fl: capFloat(cap.space) })
        continue
      }
      const t = p.b as Table
      const fl = t.fl!
      // (one the page was cut with is on it already)
      const was = early.at.get(`t${p.i}`)
      if (was && was.page === pages.length) {
        tableAt.set(p.i, was.box)
        continue
      }
      const reach = wraps?.oldTables ? tableReach(t) : undefined
      const w = columnWidths(t, width / PX, reach).reduce((a, v) => a + v, 0) * PX || width
      const at = { ...placeTableFloat(fl, w, p.h, left, width, paraTop, box, even, floats, reach && floatReach(t, reach)), w, h: p.h, fl }
      floats.push(at)
      tableAt.set(p.i, at)
    }
  }
  /** how far down the column what waits reaches, of what goes on with its paragraph */
  const lowest = () => {
    const { pageTop } = column()
    return pend.reduce((low, p) => {
      if (p.b.t === 'p') return Math.max(low, y + bare + p.h)
      const at = tableAt.get(p.i)
      return at && BY_PARAGRAPH.has(at.fl.vRel) ? Math.max(low, at.y + at.h - pageTop) : low
    }, 0)
  }
  /** what waits is on the page, where the text is: how each floating table is drawn from its block's place */
  const settle = () => {
    if (!pend.length) return
    const { left, pageTop } = column()
    for (const p of pend) {
      const at = tableAt.get(p.i)
      if (!at) continue
      ;(cur.stand ??= {})[p.i] = `${+(at.x - left).toFixed(2)},${+(at.y - pageTop - y - bare).toFixed(2)}`
      note1(`t${p.i}`, at.fl, at, y)
    }
    pend = []
  }
  /** at the top of most pages the space above a paragraph (not the first of a section) is left out: it begins that much higher, and is drawn without */
  const lift = (i: number, b: Block) => {
    spare = spaceOver(i, b)
    bare = y <= EPS && dropsSpace(begun, rules?.modern) ? spare : 0
    y -= bare
  }
  /** the space above block `i` that the top of a page or column may leave out (px) */
  const spaceOver = (i: number, b: Block) => {
    let j = i - 1
    while (j >= 0 && gone(blocks, j)) j--
    // (the first after what is hidden is the section's first, but where it begins a page itself)
    return b.t === 'p' && ((j >= 0 && blocks[j].t !== 'sect') || (j < i - 1 && b.pb)) ? spaceOf(b, beside(blocks, i, -1), beside(blocks, i, 1), rules?.addSpace).before * PX : 0
  }
  /** how far a table of the flow is pushed down here, not to lie over a floating table or a drop cap (px) */
  let down = 0
  const pushDown = (b: Block) => {
    down = 0
    if (b.t !== 'tbl' || !setup || !floats.length) return
    const { left, width, pageTop } = column()
    const reach = wraps?.oldTables ? tableReach(b) : undefined
    const total = columnWidths(b, width / PX, reach).reduce((a, v) => a + v, 0) * PX || width
    const top = pageTop + y
    down = belowSolid(floats, left + tableLeft(b, total, width, reach), total, top, heights.get(b) ?? 0) - top
    y += down
  }
  /**
   * Paragraph `i` with the lines after its text wrapping breaks below the floats: one after the other, as a line moved
   * down moves those after it. `s`: as measured beside `bands`
   */
  const cleared = (i: number, b: Paragraph, s: Sized, bands: Band[], at: { left: number; w: number; column: number; top: number; lh: number }): Sized => {
    const { left, w, column: width, top, lh } = at
    const moved: { k: number; to: number; gap: number }[] = []
    for (const [k, side] of clearsIn(b).entries()) {
      const y = s.l?.clears?.[k]
      if (y === undefined) break
      if (y < 0) continue
      const to = clearedTop(floats, left, w, top + y, lh, side) - top
      if (to <= y + 0.5) continue
      // (the strip begins within the line it keeps from there: the end of the line before is not known to the pixel)
      const from = y + Math.min(lh / 3, (to - y) / 2)
      bands = [
        ...bands.filter((b) => b.y < from).map((b) => ({ ...b, h: Math.min(b.h, from - b.y) })),
        { y: from, h: to - from, left: width, right: 0 },
        ...bandsOf(floats, left, w, top + to, lh, width).map((b) => ({ ...b, y: b.y + to })),
      ]
      sig = encodeStrips(width, bands)
      const sized = wraps!.sized(b, sig)
      if (!sized) {
        wraps!.want(b, i, sig)
        break
      }
      s = sized
      moved.push({ k, to, gap: to - y })
    }
    if (!moved.length || !s.l) return s
    const ys = [...s.l.ys]
    const gaps: Record<number, number> = {}
    for (const { k, to, gap } of moved) {
      const j = s.l.ys.indexOf(s.l.clears?.[k] ?? -1)
      if (j > 0) (ys[j] = to), (gaps[j] = gap)
    }
    return { ...s, l: { ...s.l, ys, gaps } }
  }
  /**
   * The floats of block `i`, its top `y` down the column, and the room they and those before them take of it: its
   * height and lines are then those beside them
   */
  const around = (i: number, b: Block) => {
    sig = ''
    if (!wraps || !setup || (uneven && setup.widths)) return
    floats.length = mark
    stands.clear()
    const mine = floatsOf(b)
    if (!floats.length && !mine.length && !pend.length && !wraps.beside.has(b)) return
    const plain = wraps.plain(b)
    if (!plain && !pend.length) return
    const { box, left, width, pageTop } = column()
    const top = pageTop + y
    if (pend.length && b.t === 'p') stand(top + spaceOf(b, beside(blocks, i, -1), beside(blocks, i, 1), rules?.addSpace).before * PX)
    if (!plain) return
    if (b.t === 'p' && mine.length) {
      const paraTop = top + spaceOf(b, beside(blocks, i, -1), beside(blocks, i, 1), rules?.addSpace).before * PX
      for (const { x, o } of mine) {
        if (early.at.has(`${i}:${o}`)) continue
        const size = floatSize(x)
        const h = tallOf(x, o, plain.l) ?? size.h
        const at = placeObject(x.fl, size.w, h, left, width, paraTop, box, !!box.mirror && (number?.number ?? pages.length + 1) % 2 === 0, size.lean)
        const stand = { ...at, w: size.w, h, fl: x.fl }
        floats.push(stand)
        stands.set(o, stand)
      }
    }
    let s = plain
    if (b.t === 'p' && floats.length) {
      const past = b.ps.bidi ? 0 : Math.max(0, -(b.ps.indR ?? 0)) * PX
      const n = plain.l && plain.l.ys.length >= 2 ? plain.l.ys.length - 1 : 1
      const first = plain.l?.ys[0] ?? 0
      const lh = ((plain.l?.ys[n] ?? plain.h) - first) / n
      // (the space left out at the top of a page is not left out below what stands there)
      const bands = lowered(bandsOf(floats, left, width + past, top + first, lh, width), width + past, bare).map((b) => ({ ...b, y: b.y + first }))
      // (strips that begin below it leave it as it is)
      if (bands.length && bands[0].y < plain.h - 0.5) {
        sig = encodeStrips(width, bands)
        const sized = wraps.sized(b, sig)
        if (sized) s = cleared(i, b, sized, bands, { left, w: width + past, column: width, top, lh })
        else wraps.want(b, i, sig)
      }
    }
    if (sig) wraps.beside.add(b)
    if (sig || wraps.beside.has(b)) note(b, s.h, s.l)
  }
  /** block `i` begins on this page: its floats that stand over text set before it are placed when the page starts */
  const anchored = (i: number, b: Block, before: number) => {
    for (const { x, o } of floatsOf(b)) note1(`${i}:${o}`, x.fl, stands.get(o), before)
  }
  /** one float of those, `key`, standing at `box`, its anchor `before` down the column */
  const note1 = (key: string, fl: Float, box: Placed | undefined, before: number) => {
    if (!wraps || !setup || before <= EPS || BY_PARAGRAPH.has(fl.vRel) || early.dropped.has(key)) return
    const was = early.at.get(key)
    if (was) {
      if (was.page === pages.length) return
      early.at.delete(key)
      early.dropped.add(key)
    } else {
      const top = (cur.area?.mt ?? setup.box.mt) * PX + before
      if (!box || box.y - box.fl.dist[0] * PX >= top - 0.5) return
      early.at.set(key, { page: pages.length, box })
    }
    early.changed = true
  }
  /** ends the column: what it holds, and its notes, are the page's */
  const colEnd = () => {
    const end = avail - fp.notesH
    const text = y <= end + EPS ? y : Math.max(end, ink)
    cur.used = Math.max(cur.used, text)
    reach = Math.max(reach, text + fp.notesH)
    if (fp.notes.length) (cur.notes ??= []).push(...(col ? fp.notes.map((n) => ({ ...n, col })) : fp.notes))
    y = 0
    ink = 0
  }
  const footed = () => {
    // (what the notes add to the page below its text, at the column that reaches lowest with them)
    if (reach > cur.used) cur.notesH = reach - cur.used
    reach = 0
    pages.push(cur)
  }
  /** the next column of the page, with a foot of its own: a note that goes on goes on under it */
  const nextColumn = (how: Begun = 'after') => {
    colEnd()
    begun = under ? 'section' : how
    col++
    fp = footOf()
    foot?.open(fp)
  }
  const newPage = (start: number, from: number, row?: RowBreak, how: Begun = 'after') => {
    colEnd()
    begun = how
    under = false
    footed()
    cur = { start, end: start, used: 0, from, ...(row ? { fromRow: row } : {}), ...begin(start) }
    col = own = 0
    startFloats()
    fp = footOf()
    foot?.open(fp)
  }
  /** the rest of the page or column is left empty; what comes next starts at line / row `k` of block `bi` */
  const advance = (bi: number, k: number, row?: RowBreak, how?: Begun) => {
    if (col + 1 < cols) {
      nextColumn(how)
      if (ownCols() === cols) own++
      ;(cur.cols ??= []).push(row ? [bi, k, row] : [bi, k])
    } else newPage(bi, k, row, how)
  }
  /**
   * A column break before block `bi`. Behind the last column of its section it starts a page, as in the PDF. Else it
   * makes none: it goes to the next column where the page has the section's columns and one is left, or ends the line.
   */
  const breakColumn = (bi: number, how: Begun) => {
    const n = ownCols()
    if (own + 1 >= n) newPage(bi, 0, undefined, how)
    else if (n === cols && col + 1 < cols) advance(bi, 0, undefined, how)
    else own++
  }
  /** the width of the column, where they are not equal */
  const colW = () => (uneven ? setup?.widths?.[col] : undefined)
  /** the height and the lines / rows of a block (in the column's width) */
  const sizeOf = (b: Block): [number, Lines | undefined] => {
    const w = colW()
    const s = w === undefined ? undefined : uneven!.whole(b, w)
    return s ? [s.h, s.l] : [heights.get(b) ?? 0, lines?.get(b)]
  }
  /** what a block is where it stands, for who looks its lines up later */
  const note = (b: Block, h: number, l: Lines | undefined) => {
    heights.set(b, h)
    if (l) lines?.set(b, l)
    else lines?.delete(b)
  }
  /** what pagination needs to know of a block: where it can be cut, and the paragraph's keep rules */
  const shape = (b: Block) => shapeOf(b, ...sizeOf(b))
  const shapeOf = (b: Block, h: number, l: Lines | undefined) => {
    const { ys, n } = unitsOf(h, l)
    const table = b.t === 'tbl'
    const head = table ? headOf(l, avail) : 0
    // (header rows are not cut between lines, repeated or not)
    const heads = table ? headRows(l) : 0
    // the last line of a paragraph ends before its space after; a table's bottom border is part of it
    return { h, l, ys, n, head, heads, headH: head ? ys[head] - ys[0] : 0, keep: table && l?.keep?.length ? new Set(l.keep) : undefined, inkEnd: table ? h : ys[n] - (b.t === 'p' && !b.ps.bBottom ? (l?.spare ?? 0) : 0) - underAt(l, n - 1), ps: b.t === 'p' ? b.ps : undefined }
  }
  type Shape = ReturnType<typeof shape>
  /** a cut before line / row `j` the block allows: a table below its header rows, not inside a merged cell kept whole */
  const cuts = (s: Shape, j: number) => j > 0 && j < s.n && j > s.head && !s.keep?.has(j)
  /**
   * the keep rules of a paragraph allow a part [k, j): it is not split when it keeps its lines together (and fits a
   * page); widow / orphan control (on unless turned off) leaves neither its first nor its last line alone on a page
   */
  const kept = (s: Shape, k: number, j: number, less = spare) =>
    !s.ps || !((s.ps.keepLines && !tooLong(s, less)) || (s.ps.widowControl !== false && ((k === 0 && j < 2) || s.n - j < 2)))
  /**
   * A paragraph that keeps its lines together and is longer than a page: it begins at the top of one and is cut there.
   * `less`: what it needs less there, the space above it (see `spare`)
   */
  const tooLong = (s: Shape, less = spare) => !!s.ps?.keepLines && s.inkEnd > avail + less + EPS
  /**
   * Whether block `i` has the top of its column, or nothing above it there but what keeps with it: a paragraph longer
   * than a page begins there. (One after a table that keeps with it stays with the table.)
   */
  const leads = (i: number) => {
    if (y <= lead + EPS) return true
    const top = cur.cols?.[cur.cols.length - 1]?.[0] ?? cur.start
    for (let m = i - 1; m >= top; m--) {
      const b = blocks[m]
      if (gone(blocks, m) || b.t === 'sect' || (wraps && rides(b) && anchorComes(blocks, m, count, (j) => gone(blocks, j)))) continue
      if (b.t === 'tbl') return rowKeepsNext(withoutHidden(b), withoutHidden(b).rows.length - 1)
      if (b.t !== 'p' || !b.ps.keepNext) return false
    }
    return true
  }
  /** the height of the smallest first part of a block (whole when it cannot be cut) */
  const firstPart = (s: Shape, less = spare) => {
    for (let j = 1; j < s.n; j++) if (cuts(s, j) && kept(s, 0, j, less)) return s.l ? inkBefore(s.l, j) : s.ys[j]
    return s.inkEnd
  }
  /**
   * Keep with next: what block `i` needs on its page, with the paragraphs after it that keep with the next one too and
   * the first part of the block after them; `end`: that block. Infinity when that would not fit a page either: such a
   * chain is let go, its paragraphs are cut like the others (no page is pushed on forever). `fresh`: it ends at a
   * paragraph that begins at the top of a page (see `tooLong`), with the chain above it.
   */
  const chain = (i: number, kept = i): { need: number; end: number; fresh?: boolean } => {
    /** the last of its section, or before a page break, has nothing to be kept with */
    const lastOne = (m: number) => {
      do m++
      while (m < blocks.length && gone(blocks, m))
      const next = blocks[m]
      return !next || next.t === 'sect' || (next.t === 'p' && !!next.pb)
    }
    let need = 0
    /** how far below its paragraph's top what floats before it reaches: the paragraph takes that much with it */
    let low = 0
    for (let m = i; m < count; m++) {
      const b = blocks[m]
      // (the body keeps nothing with the endnotes)
      if (m > i && m === footnotes?.ends) return { need: 0, end: m }
      // (what is not there is kept with nothing, and nothing is kept with it)
      if (gone(blocks, m)) continue
      // (nor does what takes no height beside a paragraph after it)
      if (m > i && wraps && rides(b) && anchorComes(blocks, m, count, (j) => gone(blocks, j))) {
        const [h, l] = sizeOf(b)
        if (b.t !== 'tbl') {
          low = Math.max(low, h)
          continue
        }
        // (a table higher than a page or with a footnote call is in the flow: it is kept with as any table)
        if (!(uneven && setup?.widths) && floatsTable(h, avail) && !l?.notes?.length) {
          if (BY_PARAGRAPH.has(b.fl!.vRel)) low = Math.max(low, b.fl!.y * PX + h)
          continue
        }
      }
      // a page break comes before the next block anyway
      if (b.t === 'sect' || (m > kept && (b.t === 'p' ? b.pb : startsPage(b)))) return { need: 0, end: m }
      // (an empty paragraph that ends a section has no line, or one that may hang below the text)
      if (endsEmpty(blocks, m)) return { need: need > avail + spare + EPS ? Infinity : need, end: m }
      // (of every paragraph but the one that asks: after a table, the first one after it counts too, as in the PDF. It is
      // taken as it is with nothing beside it: measured beside its own floats, it has their room in its height already)
      const plain = m > kept && setup && b.t === 'p' && !(uneven && setup.widths) ? wraps?.plain(b) : undefined
      const s = plain ? shapeOf(b, plain.h, plain.l) : shape(b)
      let down = 0
      if (plain && b.t === 'p') {
        const { box, left, width } = column()
        const mine = floatsOf(b)
        down = takenDown(b, LINE, left, width, box, (x) => tallOf(x, mine.find((f) => f.x === x)?.o, plain.l))
      }
      const less = m > i ? spaceOver(m, b) : spare
      if (m > i && tooLong(s, less)) {
        need += Math.max(firstPart(s, less) + down, low)
        return { need: need > avail + spare + EPS ? Infinity : need, end: m, fresh: true }
      }
      /** nothing after this block is kept with it */
      let last = false
      if (b.t === 'tbl') {
        // its rows down to the first that does not keep with the next, after the header rows
        const keeps = keptOf(b, s)
        let r = 0
        while (r < s.n - 1 && (keeps[r] || r < s.head)) r++
        last = !keeps[r] || lastOne(m)
        need += last && r < s.n - 1 ? s.ys[r + 1] : s.h
      } else if (s.ps?.keepNext && !lastOne(m)) need += Math.max(s.h + down, low)
      else {
        need += Math.max(firstPart(s, less) + down, low)
        last = true
      }
      low = 0
      if (last) return { need: need > avail + spare + EPS ? Infinity : need, end: m }
      if (need > avail + spare + EPS) {
        let end = m + 1
        while (end < count && blocks[end].t === 'p' && (blocks[end] as Paragraph).ps.keepNext) end++
        return { need: Infinity, end }
      }
    }
    // what comes next is not measured yet
    return { need: 0, end: count }
  }
  /** of each row of a table, whether it keeps with what comes after it: worked out once for each table and page height */
  const rowKeeps = new Map<Block, { avail: number; keeps: boolean[] }>()
  const keptOf = (t: Table, s: Shape): boolean[] => {
    let c = rowKeeps.get(t)
    if (!c || c.avail !== avail) {
      const h = (r: number) => (s.n === t.rows.length ? s.ys[r + 1] - s.ys[r] : 0)
      rowKeeps.set(t, (c = { avail, keeps: keptRows(t, h, avail, (r) => !!s.keep?.has(r + 1)) }))
    }
    return c.keeps
  }
  /** the block that calls each note first */
  const called = new Map<string, number>()
  /** the marks of a block whose notes are measured, in the order of its lines */
  const marksOf = (bi: number, l: Lines | undefined) => {
    if (!footnotes || !l?.notes) return undefined
    const out: (NoteMark & { body: NoteBody<number, NotePiece> })[] = []
    const here = new Set<string>()
    for (const m of [...l.notes].sort((a, b) => a.unit - b.unit || a.line - b.line)) {
      // a note stands once, at its first mark (a tracked move shows the mark twice: where it was and where it is)
      if (here.has(m.key) || (called.get(m.key) ?? bi) !== bi) continue
      const body = footnotes.body(m.key, colW())
      if (!body) continue
      here.add(m.key)
      called.set(m.key, bi)
      out.push({ ...m, body })
    }
    return out.length ? out : undefined
  }
  type Marks = NonNullable<ReturnType<typeof marksOf>>
  /**
   * The marks in the lines / rows [k, j); of a row cut by a page end, those below the break it goes on from (`at`) and
   * above the one it ends at (`part`)
   */
  const marksIn = (marks: Marks, k: number, j: number, at?: RowBreak, part?: RowBreak): Marks => {
    const above = (m: NoteMark, brk: RowBreak) => {
      const c = m.cell && brk.cur[m.cell.c]
      return !c || m.cell!.b < c.b || (m.cell!.b === c.b && m.cell!.l < c.l)
    }
    // (by halving: a long paragraph or table is asked about once for each page it is on)
    let lo = 0
    let hi = marks.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (marks[mid].unit < k) lo = mid + 1
      else hi = mid
    }
    const out: Marks = []
    for (let x = lo; x < marks.length && marks[x].unit < j; x++) {
      const m = marks[x]
      if (at && m.unit === k && above(m, at)) continue
      if (part && m.unit === j - 1 && !above(m, part)) continue
      out.push(m)
    }
    return out
  }
  /** what the notes of those marks add to the page's foot, line by line; `upto`: no line / row from this one on goes with them */
  const cost = (marks: Marks, more = false): { h: number; upto?: number } => {
    let h = 0
    for (let x = 0; x < marks.length; ) {
      const { unit, line } = marks[x]
      const bodies: NoteBody<number, NotePiece>[] = []
      for (; x < marks.length && marks[x].unit === unit && marks[x].line === line; x++) bodies.push(marks[x].body)
      const one = foot!.room(fp, bodies, more || h > 0)
      h += one.h
      if (one.last) return { h, upto: unit + 1 }
    }
    return { h }
  }
  /**
   * whether each note of those marks starts on this page, under text that ends at `end`: the ones before the last whole,
   * the last one with its first line at least (it goes on from there)
   */
  const started = (marks: Marks, end: number) => {
    if (!marks.length) return true
    let h = fp.notes.length ? 0 : footnotes!.sep
    for (let x = 0; x + 1 < marks.length; x++) h += marks[x].body.h
    h += marks[marks.length - 1].body.take(undefined, 0, { force: true }).h
    return end + h <= avail - fp.notesH + footnotes!.sep / 2 + EPS
  }
  /** the page holds nothing but the mark behind a page break, or an empty paragraph that ends its section: it is what comes next's */
  const blank = () => pages.length && !cur.from && !cur.fromRow && !col && y <= EPS && !cur.used && !floats.length && !fp.notes.length && !fp.carried
  /** blocks before this one belong to a chain let go */
  let loose = 0
  startFloats()
  for (let i = 0; i < count; i++) {
    const b = blocks[i]
    if (b.t === 'sect') {
      cur.end = i + 1
      cur.to = cur.toRow = undefined
      sec++
      own = 0
      if (secs ? (secs[sec]?.breaks ?? true) : breakAfter.get(i) !== 'continuous') {
        if (blank()) {
          number = was
          delete cur.area
          Object.assign(cur, begin(i + 1))
          begun = 'section'
          startFloats()
          fp = footOf()
        } else newPage(i + 1, 0, undefined, 'section')
      }
      else if (y <= EPS) begun = 'section'
      else under = true
      continue
    }
    if (gone(blocks, i)) {
      // (what waits for a paragraph goes with it: its page is not decided yet)
      if (pend.length) continue
      cur.end = i + 1
      cur.to = cur.toRow = undefined
      continue
    }
    const flat = flatEnd(blocks, i, rules?.modern)
    if (b.t === 'p' && b.br?.col) breakColumn(pend[0]?.i ?? i, breakOf(b))
    else if (b.t === 'p' && b.pb && !(flat && !b.br) && cur.end > cur.start) {
      // (a page that holds something hidden stays, and shows nothing)
      if (b.br || !blank() || gone(blocks, i - 1)) newPage(pend[0]?.i ?? i, 0, undefined, breakOf(b))
      else if (begun !== 'section') begun = 'own'
    } else if (b.t !== 'p' && startsPage(b) && cur.end > cur.start) newPage(pend[0]?.i ?? i, 0)
    // (an empty paragraph that ends a section begins no page: it has no line, or one that may hang below the text,
    // but where a floating table or a drop cap goes with it)
    if (flat || (endsEmpty(blocks, i) && !pend.length && !atTop() && (heights.get(b) ?? 0) > bottom() - y + EPS)) {
      cur.end = i + 1
      cur.to = cur.toRow = undefined
      // (what hangs has its height all the same: what goes on below it begins the next page)
      if (!flat) y += heights.get(b) ?? 0
      continue
    }
    // the endnotes begin below a separator of their own, which goes where their first block does
    lead = 0
    if (footnotes && i === footnotes.ends) {
      if (fp.full || (bottom() - y < footnotes.sep && !atTop())) advance(i, 0)
      lead = footnotes.sep
      y += lead
      ink = y
    }
    // a drop cap or a floating table waits for the paragraph it goes with. (Not a table that is higher than a page, calls
    // a footnote, stands in unequal columns or is of an endnote: it is in the flow)
    const cap = b.t === 'p' && wraps && !setup?.widths ? capOf(b) : undefined
    const floating = wraps && b.t === 'tbl' && b.fl && !(uneven && setup?.widths) && !(footnotes?.ends !== undefined && i >= footnotes.ends)
    if (setup && (cap || floating) && (pend.length || anchorComes(blocks, i, count, (j) => gone(blocks, j)))) {
      const [h, l] = sizeOf(b)
      if (cap || (floatsTable(h, avail) && !l?.notes?.length)) {
        pend.push({ i, b, h, l })
        continue
      }
    }
    // (one that none comes for, after others that wait)
    if (pend.length && b.t !== 'p') {
      stand(column().pageTop + y)
      settle()
    }
    mark = floats.length
    // a drop cap takes no height: it is a float beside what comes after it, and goes to the next page where it does not
    // fit on this one
    if (cap && setup) {
      const [h, l] = sizeOf(b)
      if (h > bottom() - y + EPS && !atTop()) advance(i, 0)
      cur.end = i + 1
      cur.to = cur.toRow = undefined
      if (!cap.margin) {
        const box = (number?.number ?? pages.length + 1) % 2 === 0 && setup.evenBox ? setup.evenBox : setup.box
        const columns = columnsIn(box)
        const c = columns[Math.min(col, columns.length - 1)]
        floats.push({ x: (box.ml + c.x) * PX, y: (cur.area?.mt ?? box.mt) * PX + y, w: l?.cap ?? 0, h, fl: capFloat(cap.space) })
      }
      continue
    }
    lift(i, b)
    around(i, b)
    // (what goes with it does not fit below here: both go on)
    if (pend.length && !atTop() && lowest() > bottom() + EPS) {
      advance(pend[0].i, 0)
      lift(i, b)
      around(i, b)
    }
    pushDown(b)
    // most blocks fit whole: placed without working out where they could be cut (thousands of pages, every update)
    const [bh, bl] = colW() === undefined ? [heights.get(b) ?? 0] : sizeOf(b)
    const breaks = b.t === 'tbl' && !b.fl ? breakRows(b) : []
    const free = !breaks.some((r) => r > 0) && !(i >= loose && (b.t === 'p' ? b.ps.keepNext : b.t === 'tbl' && rowKeepsNext(withoutHidden(b), withoutHidden(b).rows.length - 1)))
    // (its lines are looked at only when the space after it may not fit)
    const bLines = free && bh > bottom() - y + EPS && b.t === 'p' ? (bl ?? lines?.get(b)) : undefined
    const bInk = !bLines || bLines.ys.length < 2 ? bh : bLines.ys[bLines.ys.length - 1] - underAt(bLines, bLines.ys.length - 2)
    if (free && bInk <= bottom() - y + EPS && !(footnotes && marksOf(i, bl ?? lines?.get(b)))) {
      cur.end = i + 1
      cur.to = cur.toRow = undefined
      if (sig) (cur.wraps ??= {})[i] = sig
      if (down) (cur.down ??= {})[i] = down
      if (bare) (cur.bare ??= {})[i] = bare
      settle()
      anchored(i, b, y)
      y += bh
      ink = y - (bh - bInk)
      if (colW() !== undefined) note(b, bh, bl)
      continue
    }
    let s = shape(b)
    let marks = marksOf(i, s.l)
    let { h, ys, n, headH, inkEnd } = s
    const { heads } = s
    // (not in columns of unequal widths: a part is set in another width than its lines were read in)
    const rows = b.t === 'tbl' && n === b.rows.length && !setup?.widths ? s.l?.rows : undefined
    /** the break row `k` goes on from, when a page cut it */
    let at: RowBreak | undefined
    /** goes on in the next column or page (`page`: in the next page), with line / row `k` (0: all of it there) */
    const next = (k: number, page = false) => {
      const was = colW()
      // (none of the block is left behind: its separator goes along)
      if (!k) (y -= lead), (ink -= lead)
      ;(page ? newPage : advance)(k ? i : (pend[0]?.i ?? i), k)
      if (!k) (y += lead), (ink = y)
      else lead = 0
      // (a block moved on whole takes its floats along; what goes on of one keeps its lines, as in the PDF)
      if (!k) {
        lift(i, b)
        around(i, b)
        pushDown(b)
        if (wraps && (sig || wraps.beside.has(b))) {
          s = shape(b)
          ;({ h, ys, n, headH, inkEnd } = s)
          marks = marksOf(i, s.l)
        }
      } else if (sig) (cur.wraps ??= {})[i] = sig
      const w = colW()
      if (w === was) return
      if (!k || w === undefined) s = shape(b)
      else if (b.t === 'tbl') {
        const all = uneven!.whole(b, w)
        if (!all?.l || all.l.ys.length !== ys.length) return
        const g = joined(s, k, all, all.l.ys[k], k)
        s = shapeOf(b, g.h, g.l)
      } else {
        const o = s.l?.at?.[k]
        if (o === undefined) return
        const rest = uneven!.rest(b, o, w)
        if (!rest) uneven!.want(b, i, o, w)
        const r = rest ?? guess(uneven!.whole(b, w), o)
        const g = joined(s, k, r, 0, 0)
        s = shapeOf(b, g.h, g.l)
      }
      ;({ h, ys, n, headH, inkEnd } = s)
      marks = marksOf(i, s.l)
    }
    const apart = gapOf(b)
    const table = b.t === 'tbl'
    const pieceH = (k: number, j: number, part?: RowBreak) =>
      table ? partHeight(apart, ys, h, n, headH, k, j, at, part) : (k > 0 ? -ys[k] : 0) + (j === n ? h : ys[j] - (s.l?.gaps?.[j] ?? 0))
    const pieceInk = (k: number, j: number) => (table ? pieceH(k, j) : (k > 0 ? -ys[k] : 0) + (j === n ? inkEnd : s.l ? inkBefore(s.l, j) : ys[j]))
    /** rows [k, j) on the page; `part`: the last of them only down to the break */
    const place = (k: number, j: number, part?: RowBreak) => {
      if (sig) (cur.wraps ??= {})[i] = sig
      if (!k) {
        if (down) (cur.down ??= {})[i] = down
        if (bare) (cur.bare ??= {})[i] = bare
        settle()
        anchored(i, b, y)
      }
      cur.end = i + 1
      cur.to = part ? j : j < n ? j : undefined
      cur.toRow = part
      y += pieceH(k, j, part)
      ink = y - (part ? 0 : j === n ? h - inkEnd : underAt(s.l, j - 1))
      // (the notes of what was placed, under where its text ends)
      if (marks) for (const m of marksIn(marks, k, j, at, part)) foot!.add(fp, m.body, m.key, ink)
    }
    /** what the notes of the lines / rows [k, j) take */
    const notesOf = (k: number, j: number) => (marks ? cost(marksIn(marks, k, j, at)) : undefined)
    /** whether [k, j) goes into `room` with its notes */
    const fits = (k: number, j: number, room: number) => {
      const c = notesOf(k, j)
      return pieceInk(k, j) + (c?.h ?? 0) <= room + EPS && !(c?.upto !== undefined && c.upto < j)
    }
    /**
     * the last cut where the part from `k` fits `room` and `ok` allows. Where it ends at a note that goes on, the keep
     * rules do not choose (`cuts` still does)
     */
    const best = (k: number, room: number, ok: (j: number) => boolean) => {
      let j = -1
      for (let x = k + 1; x < n && pieceInk(k, x) <= room + EPS; x++) {
        const c = notesOf(k, x)
        if (c && (pieceInk(k, x) + c.h > room + EPS || (c.upto !== undefined && c.upto < x))) break
        if (c?.upto === x ? cuts(s, x) : ok(x)) j = x
      }
      return j
    }
    const begins = (r: number) => breaks.includes(r) && b.t === 'tbl' && n === b.rows.length && !s.keep?.has(r)
    for (let k = 0; ; ) {
      // (a note that goes on has the rest of the page)
      if (fp.full) {
        next(k)
        continue
      }
      // a row that begins a page (rows not measured one by one are not cut, nor those of a merged cell kept whole)
      if (k && !at && begins(k) && cur.end > cur.start) {
        next(k, true)
        continue
      }
      /** where the part from `k` ends at the latest */
      const stop = breaks.find((r) => r > k && begins(r)) ?? n
      const room = bottom() - y
      // a paragraph kept with the next one starts the next page (or column) when they do not fit together here
      if (k === 0 && i >= loose && s.ps?.keepNext) {
        const c = chain(i)
        if (c.need === Infinity) loose = c.end
        else if (!atTop() && (c.need > room + EPS || (c.fresh && !leads(i)))) {
          next(0)
          continue
        }
      }
      // rows that keep with the next are not parted from it (see `keep-rows.ts`)
      if (b.t === 'tbl' && n === b.rows.length && i >= loose && !at) {
        const keeps = keptOf(b, s)
        let after = 0
        if (keeps[n - 1]) {
          const c = chain(i + 1, i)
          if (c.need <= avail) after = c.need
        }
        // (rows one under the other have the gap between them; what ends a part has half of one)
        const above = apart ? pieceH(k, k) - (h - ys[n]) + apart / 2 : k > 0 ? headH : 0
        const upto = keepBreak(keeps, (r) => ys[r + 1] - ys[r], k, room - above, atTop(), after)
        // (not after the header rows alone)
        if (upto !== undefined && upto < stop && (upto === k || (upto <= s.heads && !atTop()))) {
          next(k)
          continue
        }
        if (upto !== undefined && upto < stop && cuts(s, upto) && fits(k, upto, room)) {
          place(k, upto)
          next(upto)
          k = upto
          continue
        }
      }
      if (fits(k, stop, room)) {
        place(k, stop)
        if (stop === n) break
        at = undefined
        k = stop
        continue
      }
      // one that keeps its lines together goes on whole, or begins the next page and is cut there
      if (k === 0 && tooLong(s) && !leads(i)) {
        next(0)
        continue
      }
      // the most lines / rows that fit
      let j = best(k, room, (x) => cuts(s, x) && kept(s, k, x))
      // the first row that does not fit, cut between lines of its cells into what is left
      const first = k === 0 ? s.heads : k
      const r = j < 0 ? first : j
      const row = rows?.[r]
      // (nor is that row the first after header rows not yet at the top of a page: they would stand alone with its start)
      // (a header row is cut only when it is higher than the page it begins)
      if (row && (r >= heads || (atTop() && row.h > avail)) && !(!atTop() && r === heads && r > k)) {
        // (what the part takes beside the text of that row: everything of one that ends where the row's text begins)
        const before = notesOf(k, r)?.h ?? 0
        const left = room - pieceH(k, r + 1, { cur: [], h: 0, used: 0, rest: 0 }) - before
        /** nothing but it, and header rows, on the page: what may not be cut is, when it is higher than a page */
        const force = atTop() && r === first
        const whole = row.exact || (row.cantSplit && !(force && row.h > avail - headH)) || (!force && i >= loose && !!keptOf(b as Table, s)[r])
        let part = whole ? undefined : cutRow(row, r === k ? at : undefined, left, force)
        // (with the notes of the lines it takes: less of the row, until both go in)
        if (marks && part) {
          const from = r === k ? at : undefined
          type Part = NonNullable<typeof part>
          const goes = (p: Part) => p.h + cost(marksIn(marks!, r, r + 1, from, p.to), before > 0).h <= left + EPS
          if (!goes(part)) {
            // (more of the row takes more notes: by halving, the most of it that goes in with those of its lines)
            let found: Part | undefined = undefined
            for (let lo = 0, hi = Math.min(left, part.h); hi - lo > 0.5; ) {
              const mid = (lo + hi) / 2
              const less: Part | undefined = cutRow(row, from, mid, false)
              if (less && !goes(less)) hi = mid
              else (lo = mid), (found = less ?? found)
            }
            part = found ?? (force ? part : undefined)
          }
        }
        if (part?.to) {
          place(k, r + 1, part.to)
          advance(i, r, part.to)
          at = part.to
          k = r
          continue
        }
      }
      if (j < 0 && !atTop()) {
        next(k)
        continue
      }
      // at the top of a page or column the keep rules give way; when not even one line / row fits there, the smallest
      // part there is goes on it and its page grows
      if (j < 0) j = best(k, room, (x) => cuts(s, x))
      if (j < 0 && marks) {
        // (what fits without the notes, down to where the first of them starts on the page: no line goes on a page
        // that has no room for its note)
        const to: number[] = []
        for (let x = k + 1; x < n && pieceInk(k, x) <= room + EPS; x++) if (cuts(s, x)) to.push(x)
        while (to.length > 1 && !started(marksIn(marks, k, to[to.length - 1], at), y + pieceInk(k, to[to.length - 1]))) to.pop()
        j = to.pop() ?? -1
      }
      if (j < 0) {
        j = k + 1
        while (j < n && !cuts(s, j)) j++
      }
      place(k, j)
      // (`j` past `n`: a height that says nothing of the lines; every turn places some, so the block ends)
      if (j >= n) break
      next(j)
      at = undefined
      k = j
    }
    if (colW() !== undefined) note(b, h, s.l)
  }
  if (pend.length) {
    stand(column().pageTop + y)
    settle()
    cur.end = count
  }
  // (the rest of a long footnote, after the last of the text)
  while (foot?.waiting)
    if (col + 1 < cols) nextColumn()
    else newPage(count, 0)
  if (cur.end > cur.start || !pages.length || cur.notes || fp.notes.length) {
    colEnd()
    footed()
  }
  const ends = footnotes?.ends
  if (ends !== undefined)
    for (const p of pages) {
      if (p.end <= ends) continue
      p.all = { ...p }
      if (p.start >= ends) (p.start = ends), (p.from = 0), delete p.fromRow
      p.end = ends
      delete p.to
      delete p.toRow
      if (p.cols) p.cols = p.cols.filter(([bi]) => bi < ends)
    }
  return pages
}

/** the slice of each column of a page (one: the page itself) */
export function columnsOf(p: PageSlice): PageSlice[] {
  if (!p.cols?.length) return [p]
  const cuts: [number, number, RowBreak?][] = [[p.start, p.from, p.fromRow], ...p.cols]
  return cuts.map(([bi, k, from], c) => {
    const col = { start: bi, from: k, used: p.used, ...(from ? { fromRow: from } : {}) }
    if (c + 1 === cuts.length) return { ...col, end: p.end, to: p.to, ...(p.toRow ? { toRow: p.toRow } : {}) }
    const [eb, ek, row] = cuts[c + 1]
    if (row) return { ...col, end: eb + 1, to: ek + 1, toRow: row }
    return { ...col, end: ek > 0 ? eb + 1 : eb, to: ek > 0 ? ek : undefined }
  })
}

/** the column the start of block `bi` is in */
export function columnAt(pages: PageSlice[], bi: number): number {
  const p = pages[pagesOf(pages, bi)[0]]
  let col = 0
  for (const [c, [b, k]] of (p?.cols ?? []).entries()) if (b < bi || (b === bi && !k)) col = c + 1
  return col
}

/** the lines / rows [from, to) of block `bi` that a page (or column) holds; to undefined: to its end */
export function pieceOf(p: PageSlice, bi: number): { from: number; to?: number; fromRow?: RowBreak; toRow?: RowBreak } {
  const first = bi === p.start
  const last = bi === p.end - 1
  return { from: first ? p.from : 0, to: last ? p.to : undefined, ...(first && p.fromRow ? { fromRow: p.fromRow } : {}), ...(last && p.toRow ? { toRow: p.toRow } : {}) }
}

/** the first and last page holding a part of block `bi`; [-1, -1] when none does (not laid out yet) */
export function pagesOf(pages: PageSlice[], bi: number): [number, number] {
  // pages are in block order: the first whose end is past the block
  let lo = 0
  let hi = pages.length
  while (lo < hi) {
    const m = (lo + hi) >> 1
    if (pages[m].end <= bi) lo = m + 1
    else hi = m
  }
  if (lo >= pages.length || pages[lo].start > bi) return [-1, -1]
  let last = lo
  while (last + 1 < pages.length && pages[last + 1].start <= bi && pages[last + 1].end > bi) last++
  return [lo, last]
}

/**
 * The page showing offset `o` of paragraph `bi` (a paragraph split across pages is on several); the first of its pages
 * when where its lines start is not read yet.
 */
export function pageAt(pages: PageSlice[], bi: number, o: number, l: Lines | undefined): number {
  const [first, last] = pagesOf(pages, bi)
  for (let pi = last; pi > first; pi--) {
    const at = l?.at?.[pieceOf(pages[pi], bi).from]
    if (at !== undefined && o >= at) return pi
  }
  return first
}

/** the number of a line in the margin: beside which column, where the line is (px from the top of the text) and how high */
export interface LineNo {
  col: number
  y: number
  h: number
  n: number
  /** the size of the text of its paragraph (px; the largest): the number stands on the same line as that */
  size?: number
}

/**
 * The numbers of the lines of each page, where a section numbers its lines (w:lnNumType): those of the paragraphs, not
 * of tables. Undefined when no section does.
 */
export function lineNumbers(pages: PageSlice[], blocks: Block[], heights: WeakMap<Block, number>, lines: WeakMap<Block, Lines>, secs: ViewSection[]): LineNo[][] | undefined {
  if (!secs.some((s) => s.sx?.lineNumbers)) return undefined
  const count: LineCount = { n: 0 }
  let sec = 0
  return pages.map((p, pi) => {
    const out: LineNo[] = []
    columnsOf(p).forEach((c, col) => {
      let y = 0
      for (let i = c.start; i < c.end; i++) {
        const { from, to, fromRow } = pieceOf(c, i)
        // (the space above it left out)
        if (!from) y -= p.bare?.[i] ?? 0
        const b = blocks[i]
        while (sec < secs.length - 1 && secs[sec].end < i) sec++
        const l = lines.get(b)
        const h = heights.get(b) ?? 0
        const { ys, n } = unitsOf(h, l)
        const z = to ?? n
        const ln = secs[sec].sx?.lineNumbers
        if (ln && b.t === 'p' && h > 0 && countsLines(b)) {
          const pt = Math.max(0, ...b.runs.map((r) => (r.t === 'text' && r.s.sz) || 0)) || b.markSz
          for (let k = from; k < z; k++) {
            const no = countLine(count, ln, pi, sec)
            if (no !== undefined) out.push({ col, y: y + ys[k] - (from ? ys[from] : 0), h: ys[k + 1] - ys[k], n: no, ...(pt ? { size: (pt * 4) / 3 } : {}) })
          }
        }
        // (a floating table takes no place in the flow)
        if (p.stand?.[i] !== undefined) continue
        y += p.down?.[i] ?? 0
        const head = b.t === 'tbl' && from ? headOf(l, p.area?.avail ?? secs[sec].avail) : 0
        // (a table that ends here: one that goes on is the last of its column)
        if (b.t === 'tbl') y += partHeight(gapOf(b), ys, h, n, head ? ys[head] - ys[0] : 0, from, z, fromRow)
        else y += (from ? -ys[from] : 0) + (z === n ? h : ys[z])
      }
    })
    return out
  })
}
