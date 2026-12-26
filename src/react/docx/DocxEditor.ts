/**
 * Main-thread DOCX editing host: owns undo history and paragraph mutations,
 * mirrors every change to the worker (which regenerates the XML).
 */
import { fileTable, paraSpec, tableSpec } from '../../core/docx/spec'
import type {
  Block, BlockPlace, CanonStyle, EditOp, EditResult, HeaderFooters, HFSet, HFSetResult, Inline, PageSet, PageSetResult, PageSetup, Paragraph, ParaDirty, ParaSpec, ParaStyle, RunSet, RunStyle, StyleInfo, StyleLook, Table,
  TableOp,
} from '../../core/docx/types'
import { cssFont } from '../../core/fonts'
import type { DocumentClient } from '../../core/worker/client'
import { opDelete, opInsert, opInsertRuns, ordered, RichInput, type ReplaceOpts, type RichHost } from '../edit/input'
import { htmlToParas, type PastedCell, type PastedPara } from '../../core/html'
import { docxBodyHtml, docxToText } from '../file/text'
import { cellsIn, deleteCol, deleteRow, distributeCols, gridOf, insertCol, insertRow, mergeCells, newTable, notElsewhere, patchCells, rectOf, sameBlock, setBorders, tableFromRows, unmergeCell, type BorderPreset, type CellRect } from './tables'
import { changeSpans, hasChanges, resolveRuns, trackEdit } from './track'
import { below, fits, headOf, level, mergeParas, mergeStep, relooked, SEP, spread, wrote, type ParaEdit, type Theirs } from './merge'
import { keepCells, mergedInto } from './cells'
import type { Lines } from './paginate'
import { withMarkers } from './markers'
import { collapsed, deleteRange, formatRange, linkSpan, markRange, normalize, placeAfter, plen, rebaseRuns, replacedAlike, rlen, runAt, runsText, shiftPa, splitRuns, stillIn, textDiff, type Pos, type RRun, type Sel } from '../edit/rich'

/** a place in a paragraph that survives edits elsewhere: paragraph id, page-break part, offset */
export interface ParaPos {
  pid: number
  k: number
  o: number
}

/** what a new comment would cover */
export interface CommentRange {
  a: ParaPos
  f: ParaPos
  /** the text covered */
  quote: string
}

/** where a comment thread is in the document */
export interface CommentPlace {
  /** first paragraph (block address) holding its text, and the offset there */
  pa: string
  o: number
  /** the text it covers (paragraphs joined by spaces), shortened */
  quote: string
}

const QUOTE_MAX = 200
const WORD = /[\p{L}\p{N}_'’-]/u

export interface DocState {
  blocks: Block[]
  heights: WeakMap<Block, number>
  /** where the lines of a measured paragraph / the rows of a measured table are (where pages can cut them) */
  lines?: WeakMap<Block, Lines>
  dirty: Set<Block>
  /** leading blocks measured at least once */
  frontier: number
}

interface Entry {
  pas: string[]
  before: Paragraph[]
  after: Paragraph[]
  /** top-level block replacement (tables) */
  blocks?: { bi: number; before: Block[]; after: Block[] }
  selBefore: Sel
  selAfter: Sel
  label: string
  t: number
  /** the paragraph style this entry gave another look ("update style to match"), and the looks to go back and forth */
  style?: { id: string; undo: StyleLook; redo: StyleLook }
  /** a page setup change, and the changes to go back and forth */
  page?: { undo: PageSet; redo: PageSet }
  /** a header / footer change */
  hf?: { undo: HFSet; redo: HFSet }
  /** several entries made by one command (accept / reject all), undone and redone together */
  group?: Entry[]
  /** when the entry was last applied (made, undone or redone): see `DocxEditor.tick` */
  at?: number
  /** when it was made, by the same count */
  made?: number
  /** the text a change of top-level blocks moved from one paragraph to another */
  moved?: Moved
  /** see `ReplaceOpts.keep` (typing gone on with: of all of it) */
  keep?: [head: number, tail: number]
  /** the step as it was made, once it was undone or made again in another text */
  own?: Pick<Entry, 'before' | 'after' | 'keep'>
  /** paragraphs a page break cuts: which part of its paragraph the first one is (none: the first) */
  part?: number
  /**
   * The entry was applied without some of its blocks, which a collaborator's edit holds (see `DocxEditor.coming`): the
   * entry with them, and those blocks as they stood. `rest`: the last of those it brings back is one of them, and these
   * are its parts after a page break that the entry did not take away (they are in no list of the entry)
   */
  whole?: Entry
  held?: Block[]
  rest?: Paragraph[]
}

/** what an undo or redo puts in the document, what it would without the blocks `held` there (see `DocxEditor.coming`) */
interface Coming<T extends Block> {
  list: T[]
  all: T[]
  held: Block[]
  /** top-level blocks of `list` that never left the document and stand elsewhere: the entry has them, they are not put in again */
  stayed: Set<Block>
}

export interface FormatState {
  b: boolean
  i: boolean
  u: boolean
  strike: boolean
  color?: string
  hl?: string
  sz?: number
  font?: string
  align?: string
  style?: string
  lst?: 'bullet' | 'number'
  line?: number
  va?: 'sup' | 'sub'
  link?: string
  /** caret inside a table cell */
  inTable: boolean
  /** edits are tracked; the caret / selection touches a tracked change */
  tracking?: boolean
  inChange?: boolean
  /** table cells the selection covers (more than one: they can be merged); the caret's cell is merged */
  cells?: { n: number; merged: boolean; shd?: string; vAlign?: string }
  /** a single image is selected */
  img?: { w: number; h: number; alt?: string; target: string; pa: string; o: number }
  canUndo: boolean
  canRedo: boolean
}

const path = (pa: string) => pa.split('.').map(Number)

/** the ids of the paragraphs of a table's cells */
const pidsIn = (b: Block | undefined): number[] =>
  b?.t !== 'tbl' ? [] : b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((x) => (x.t === 'p' && x.pid !== undefined ? [x.pid] : pidsIn(x)))))

/** edits that are not the author's own typing: never turned into tracked changes */
const UNTRACKED = new Set(['undo', 'redo', 'collab', 'accept', 'reject', 'restore'])

const sliceRunsOf = (p: Paragraph, a: number, b: number) => splitRuns(splitRuns(p.runs as RRun[], b)[0], a)[1] as Inline[]

/** the properties "update style to match" moves from the text into the style */
const RUN_LOOK = ['b', 'i', 'u', 'strike', 'color', 'sz', 'font'] as const
const PARA_LOOK = ['align', 'line', 'before', 'after'] as const

/** a run's look, property by property, in the form two runs are compared in */
const runLook = (s: RunStyle | undefined) => ({
  b: !!s?.b,
  i: !!s?.i,
  u: s?.u && s.u !== 'none' ? s.u : 'none',
  strike: !!s?.strike,
  color: s?.color ?? 'auto',
  sz: s?.sz,
  font: s?.font,
})

const paraLook = (ps: ParaStyle) => ({
  align: ps.align ?? 'left',
  // a multiple of the line height only: fixed heights are not part of the look taken over
  line: !ps.lineRule || ps.lineRule === 'auto' ? (ps.line ?? 1) : undefined,
  before: ps.before ?? 0,
  after: ps.after ?? 0,
})

/** the look of each character of a paragraph (an object counts as one) */
const charLooks = (p: Paragraph) => p.runs.flatMap((r) => (r.t === 'text' ? Array<string>(r.text.length).fill(JSON.stringify(runLook(r.s))) : ['']))

/** the font a CSS stack starts with */
const firstFont = (css: string | undefined) => (css ? (/^\s*"?([^",]+)/.exec(css)?.[1] ?? css) : undefined)

/**
 * `was` with the look of `now`: the same paragraph converted again after its style changed. Content, source
 * references and the user's own formatting stay those of `was`; null when the two do not hold the same content.
 */
function reskin(was: Paragraph, now: Paragraph): Paragraph | null {
  if (runsText(was.runs as RRun[]) !== runsText(now.runs as RRun[])) return null
  const runs: Inline[] = []
  let j = 0
  let o = 0
  // the run of `now` at the position reached (text runs already used up are passed)
  const at = () => {
    for (let n = now.runs[j]; n && n.t === 'text' && o >= n.text.length; n = now.runs[j]) {
      j++
      o = 0
    }
    return now.runs[j]
  }
  for (const w of was.runs) {
    if (w.t !== 'text') {
      const n = at()
      if (!n || n.t !== w.t) return null
      runs.push(w.t === 'box' && n.t === 'box' ? { ...w, blocks: n.blocks } : (w.t === 'field' || w.t === 'ref') && 's' in n ? { ...w, s: n.s } : w)
      j++
      o = 0
      continue
    }
    for (let rest = w.text; rest; ) {
      const n = at()
      if (!n || n.t !== 'text') return null
      const take = Math.min(rest.length, n.text.length - o)
      runs.push({ ...w, text: rest.slice(0, take), s: n.s })
      rest = rest.slice(take)
      o += take
    }
  }
  const marker = was.marker && now.marker ? { ...was.marker, s: now.marker.s } : was.marker
  return { ...was, ps: now.ps, runs: normalize(runs as RRun[]) as Inline[], markSz: now.markSz, markFont: now.markFont, marker }
}

/** selection recorded around address `from`, re-based onto `to` (same container) */
function moveSel(sel: Sel, from: string, to: string): Sel {
  if (from === to) return sel
  const dir = (pa: string) => pa.replace(/\.?\d+$/, '')
  const d = Number(to.split('.').pop()) - Number(from.split('.').pop())
  const mv = (p: Sel['a']) => (dir(p.pa) === dir(from) ? { ...p, pa: dir(to) ? `${dir(to)}.${Number(p.pa.split('.').pop()) + d}` : String(Number(p.pa.split('.').pop()) + d) } : p)
  return { a: mv(sel.a), f: mv(sel.f) }
}

/** the text of paragraphs, or of the parts of one a page break cuts, one after the other */
const linesOf = (ps: Block[]) => ps.map((p) => (p.t === 'p' ? runsText(p.runs as RRun[]) : '')).join('\n')

/** the text a paragraph held, and which of its characters one that came back (or the edit that brought it) has */
export interface Known {
  text: string
  had: boolean[]
}

/** when a paragraph came back without all of its text (which: when that is known) */
type Lost = { t: number } & Partial<Known>

/** see `replacedAlike`; not known what the edit left in place: as the texts tell */
const overAlike = (before: Paragraph[], next: Paragraph[], keep: [number, number] | undefined) => !!keep && replacedAlike(linesOf(before), linesOf(next), ...keep)

/** `keep` for an undo or redo of `e` that is not of just its paragraphs: nothing, when the edit replaced more than they tell */
const overAll = (e: Entry): [number, number] | undefined => (overAlike(e.before, e.after, e.keep) ? [0, 0] : undefined)

const ownOf = ({ own, before, after, keep }: Entry) => own ?? { before, after, keep }

/** whether `b` are the paragraphs `a`, with the same text */
const sameText = (a: Paragraph[], b: (Paragraph | undefined)[]) =>
  a.length === b.length && a.every((p, i) => b[i]?.pid === p.pid && runsText(b[i]!.runs as RRun[]) === runsText(p.runs as RRun[]))

/** whether two paragraphs hold the same: text, the user's own formatting, links, comments, tracked changes */
const sameContent = (a: Paragraph, b: Paragraph) => {
  const said = (p: Paragraph) => JSON.stringify([p.pd, p.runs.map((r) => (r.t === 'text' ? [r.text, r.d, r.lk, r.cm, r.tc] : r.t))])
  return said(a) === said(b)
}

/** lines of a paragraph whose text went from `a` to `b`: the lines starting after the change move with the text */
function shifted(l: Lines, a: string, b: string): Lines {
  if (!l.at) return { ys: l.ys }
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  let suf = 0
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++
  const at = l.at.map((x) => (x === undefined || x <= pre ? x : x >= a.length - suf ? x + b.length - a.length : pre))
  for (let k = 1; k < at.length; k++) if (at[k] === undefined || at[k]! <= at[k - 1]! || at[k]! >= b.length) return { ys: l.ys }
  return { ys: l.ys, at }
}

/**
 * A change of top-level blocks that joins paragraphs, or splits one: the text of `from`, one after the other, is what `to`
 * has, but for one range taken out or put in. `slack`: how many characters before the place `textDiff` gives that is
 * (equal characters stand next to it).
 */
export interface Moved {
  from: number[]
  to: number[]
  slack: number
}

/**
 * a model change: contiguous paragraphs replaced (`over`: more of them than their texts tell, see `replacedAlike`;
 * `back`: by an undo or a redo; `keep`: see `ReplaceOpts.keep`; `step`: the step of the history it is of), or top-level
 * blocks replaced (`moved`: with text that went from one paragraph to another)
 */
export type DocxCommit = { kind: 'paras'; before: Paragraph[]; next: Paragraph[]; over?: boolean; back?: boolean; keep?: [head: number, tail: number]; step?: number } | { kind: 'blocks'; bi: number; before: Block[]; next: Block[]; moved?: Moved }

/**
 * The list a paragraph is in: what the last edit of it asks for (`pd.list`) while the worker has not said yet what the
 * paragraph became (`lst` comes with its answer, later), else what the document says. A key coming right after
 * "Bulleted list" or an Enter acts on the paragraph as it is being made, not as it was.
 */
const listOf = (p: Paragraph | undefined): 'bullet' | 'number' | undefined => (!p ? undefined : p.pd?.list !== undefined ? (p.pd.list === 'none' ? undefined : p.pd.list) : p.lst)
const levelOf = (p: Paragraph): number => p.pd?.ilvl ?? p.ilvl ?? 0

/**
 * The changes of `p` given the style `style`: that one says whether a page starts at the paragraph. "No page break"
 * (`pageBreak: false`, as the second half of a split has it) was said of the style it had.
 */
const restyled = (p: Paragraph, style: string): ParaDirty => ({ ...p.pd, style, ...(p.pd?.pageBreak === false && style !== p.sid ? { pageBreak: null } : {}) })

export class DocxEditor implements RichHost<Paragraph> {
  readonly input: RichInput
  private pendSel: Sel | null = null
  /** the caret the last edit asked for, until the view shows it (the input takes it as the selection meanwhile) */
  get pendingSel(): Sel | null {
    return this.pendSel
  }
  set pendingSel(sel: Sel | null) {
    this.pendSel = sel
    if (sel) this.input.expect(sel)
  }
  pendingNoRefocus = false
  styles: StyleInfo[] = []
  private history: Entry[] = []
  private future: Entry[] = []
  private pend: { s: Partial<RunStyle>; d: RunSet; at: { pa: string; o: number } } | null = null
  /** next id for new paragraphs / tables (a collaboration session gives each client its own range) */
  nextPid = 1_000_000_000
  private inflight = 0
  /** paragraphs whose look on screen may be behind their style / list: a conversion was asked, none was applied yet */
  private stale = new Set<number>()
  /**
   * Counts the writes sent to the worker; paragraph id → the last write that carried the paragraph. An answer is about
   * the paragraphs as its write had them: one written again since is the later answer's (whatever else replaced the
   * paragraph object meanwhile: a marker, another conversion, the same object brought back by undo).
   */
  private writes = 0
  private writtenIn = new Map<number, number>()
  /** answers that came during an IME composition, applied when it ends */
  private held: { res: EditResult; seq: number; noRefocus: boolean }[] = []
  onState?: (s: FormatState | null) => void
  private stateSubs = new Set<(s: FormatState | null) => void>()
  /** hears the current formatting state, then every one `onState` does (the viewer's controller, beside the toolbar) */
  subscribeState(fn: (s: FormatState | null) => void): () => void {
    this.stateSubs.add(fn)
    fn(this.state())
    return () => {
      this.stateSubs.delete(fn)
    }
  }
  /** whether undo / redo can run, after every change of the selection or the document (the viewer's controller) */
  onHistory?: (canUndo: boolean, canRedo: boolean) => void
  /** image selection changed (overlay with resize handles) */
  onImage?: (img: FormatState['img'] | null) => void
  /** style list changed (a built-in style was added to the document, a style got another look) */
  onStyles?: (styles: StyleInfo[]) => void
  /** headers / footers were converted again (a style they use got another look) */
  onHeaders?: (h: HeaderFooters) => void
  shortcut?: (e: KeyboardEvent) => boolean
  onDirty?: () => void
  /** paint format: run formatting copied from the caret, applied to the next selection */
  painter: RunSet | null = null
  onPainter?: (on: boolean) => void
  /** every model change, after it was mirrored to the worker (collaboration hook) */
  onCommit?: (c: DocxCommit) => void

  constructor(
    private client: DocumentClient,
    private st: DocState,
    private changed: () => void,
  ) {
    this.input = new RichInput(this)
  }

  // ---------------------------------------------------------------- addressing

  private container(pa: string): { list: Block[]; at: number; cell?: [number, number, number] } | undefined {
    const p = path(pa)
    if (p.length === 1) return { list: this.st.blocks, at: p[0] }
    const t = this.st.blocks[p[0]]
    if (t?.t !== 'tbl') return undefined
    const cell = t.rows[p[1]]?.cells[p[2]]
    return cell ? { list: cell.blocks, at: p[3], cell: [p[0], p[1], p[2]] } : undefined
  }

  para(pa: string): Paragraph | undefined {
    const c = this.container(pa)
    const b = c?.list[c.at]
    return b && b.t === 'p' && b.pid !== undefined && !b.ro ? b : undefined
  }

  span(a: string, b: string): string[] | null {
    const pa = path(a)
    const pb = path(b)
    if (pa.length !== pb.length || pa.slice(0, -1).join('.') !== pb.slice(0, -1).join('.')) return null
    const out: string[] = []
    for (let i = pa[pa.length - 1]; i <= pb[pb.length - 1]; i++) {
      const addr = shiftPa(a, i - pa[pa.length - 1])
      if (!this.para(addr)) return null
      out.push(addr)
    }
    return out
  }

  prev(pa: string) {
    const at = path(pa).pop()!
    const q = shiftPa(pa, -1)
    return at > 0 && this.para(q) ? q : undefined
  }

  next(pa: string) {
    const q = shiftPa(pa, 1)
    return this.para(q) ? q : undefined
  }

  cmp(a: string, b: string): number {
    const x = path(a)
    const y = path(b)
    for (let i = 0; i < Math.min(x.length, y.length); i++) if (x[i] !== y[i]) return x[i] - y[i]
    return x.length - y.length
  }

  /** the whole document: from the first to the last editable top-level paragraph */
  all(): Sel | null {
    let a = -1
    let f = -1
    this.st.blocks.forEach((_, i) => {
      if (!this.para(String(i))) return
      if (a < 0) a = i
      f = i
    })
    if (a < 0) return null
    return { a: { pa: String(a), o: 0 }, f: { pa: String(f), o: plen(this.para(String(f))!.runs as RRun[]) } }
  }

  selectAll() {
    this.input.selectAll()
  }

  /** Deletes a top-level range that spans tables: the end paragraphs are joined, everything between goes (section breaks stay). */
  deleteAcross(s: Pos, e: Pos): Pos | null {
    const a = path(s.pa)
    const b = path(e.pa)
    if (a.length !== 1 || b.length !== 1 || a[0] >= b[0]) return null
    const first = this.para(s.pa)
    const last = this.para(e.pa)
    if (!first || !last) return null
    // parts of a paragraph split around a page break share its pid: the worker regenerates whole paragraphs only
    const part = (i: number, p: Paragraph) => this.st.blocks[i]?.t === 'p' && (this.st.blocks[i] as Paragraph).pid === p.pid
    if (part(a[0] - 1, first) || part(b[0] + 1, last)) return null
    const between = this.st.blocks.slice(a[0] + 1, b[0]).filter((x): x is Paragraph => x.t === 'p' && x.pid !== undefined)
    this.movesText([first, ...between, last], [[first.pid!, linesOf([first]).slice(0, s.o) + linesOf([last]).slice(e.o)]], s.o)
    const runs = normalize([...splitRuns(first.runs as RRun[], s.o)[0], ...splitRuns(last.runs as RRun[], e.o)[1]])
    const keep = this.st.blocks.slice(a[0] + 1, b[0]).filter((x) => x.t === 'sect')
    this.replaceBlocks(a[0], b[0] - a[0] + 1, [this.join(first, last, runs), ...keep], { a: s, f: s })
    return s
  }

  // ---------------------------------------------------------------- paragraph factories

  withRuns(p: Paragraph, runs: RRun[]): Paragraph {
    return { ...p, runs: runs as Inline[], edited: true }
  }

  private origOf(p: Paragraph): number[] {
    return p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  }

  defaultRun(p: Paragraph): Partial<RRun> | undefined {
    if (p.caret) return { ...(p.caret as RRun), text: '' }
    const last = [...p.runs].reverse().find((r) => r.t === 'text') as RRun | undefined
    if (last) return { ...last, text: '' }
    return { t: 'text', s: { sz: p.markSz, font: p.markFont } } as Partial<RRun>
  }

  split(p: Paragraph, left: RRun[], right: RRun[], atEnd: boolean): [Paragraph, Paragraph] {
    const keep = p.keepSect ?? p.pid === (p.from ?? p.pid)
    const a: Paragraph = { ...p, runs: left as Inline[], edited: true, keepSect: false }
    const b: Paragraph = {
      ...p,
      runs: right as Inline[],
      pid: this.nextPid++,
      from: p.from ?? p.pid,
      orig: [],
      edited: true,
      keepSect: keep,
      pb: false,
      ver: 0,
      caret: right.length ? undefined : ((runAt(left, plen(left)) as Inline | undefined) ?? p.caret),
    }
    // The page break before the paragraph stays with its first half, at the start of a paragraph too: what is on its page
    // stays there. The second half is written from the same paragraph of the file, or has the style that sets the break.
    // (Said of every one: whether there is a break to keep away is the engine's to know. A style picked a moment ago
    // has not been answered yet, and of a paragraph a page break in its text cuts, the first part has the property.)
    b.pd = { ...b.pd, pageBreak: false }
    if (atEnd) {
      const next = this.styles.find((s) => s.id === p.sid)?.next
      if (next && next !== p.sid) {
        b.pd = restyled(b, next)
        b.sid = next
      }
    }
    return [a, b]
  }

  join(a: Paragraph, b: Paragraph, runs: RRun[]): Paragraph {
    return { ...a, runs: runs as Inline[], edited: true, orig: [...this.origOf(a), ...this.origOf(b)], keepSect: (a.keepSect ?? a.pid === (a.from ?? a.pid)) || (b.keepSect ?? b.pid === (b.from ?? b.pid)) }
  }

  // ---------------------------------------------------------------- mutation core

  /**
   * `next` replaces `was` on the page: measured again soon, laid out meanwhile as `was` was (its height; its rows when
   * a table keeps the same rows; its lines when it is the same paragraph edited, `same`)
   */
  private estimate(was: Block | undefined, next: Block, same = false) {
    this.st.heights.set(next, (was && this.st.heights.get(was)) ?? 0)
    const l = was && this.st.lines?.get(was)
    if (l && next.t === 'tbl' && was.t === 'tbl' && next.rows.length === was.rows.length) this.st.lines!.set(next, l)
    else if (l && same && next.t === 'p' && was.t === 'p') this.st.lines!.set(next, shifted(l, runsText(was.runs as RRun[]), runsText(next.runs as RRun[])))
    this.st.dirty.add(next)
  }

  private splice(pa: string, count: number, next: Block[]): Block[] {
    const c = this.container(pa)!
    if (!c.cell) {
      this.st.blocks.splice(c.at, count, ...next)
      return this.st.blocks
    }
    const [bi, ri, ci] = c.cell
    const t = this.st.blocks[bi] as Table
    const blocks = [...c.list]
    blocks.splice(c.at, count, ...next)
    const nt: Table = { ...t, rows: t.rows.map((r, i) => (i !== ri ? r : { ...r, cells: r.cells.map((cell, j) => (j !== ci ? cell : { ...cell, blocks })) })) }
    this.estimate(t, nt)
    this.st.blocks[bi] = nt
    return blocks
  }

  /**
   * The page-break parts right after an edited range that belonged to the paragraph the range ended with: they follow
   * the paragraph that ends it now (the second half of a split, Enter's new paragraph, a paste's last line), as they
   * were and as they are (the edit changed them too: its commit carries them). `list`: the blocks the range is in;
   * `from`: where the range ends now.
   */
  private followParts(list: Block[], from: number, lastB: Block | undefined, lastN: Block | undefined): [Paragraph, Paragraph][] {
    const moved: [Paragraph, Paragraph][] = []
    if (lastB?.t !== 'p' || lastN?.t !== 'p' || lastB.pid === undefined || lastN.pid === undefined || lastB.pid === lastN.pid) return moved
    for (let k = from; k < list.length; k++) {
      const b = list[k]
      if (b.t !== 'p' || b.pid !== lastB.pid || !b.pb) break
      list[k] = { ...b, pid: lastN.pid, from: lastN.from ?? lastN.pid, edited: true }
      moved.push([b, list[k] as Paragraph])
    }
    return moved
  }

  replace(pas: string[], next: Paragraph[], sel: Sel, opts: ReplaceOpts & { history?: boolean; want?: boolean; step?: number } = {}): void {
    const before = pas.map((pa) => this.para(pa)!)
    if (before.some((b) => !b)) return
    // suggesting: what the edit takes out stays (deleted), what it puts in is marked inserted
    if (this.tracking && opts.history !== false && !UNTRACKED.has(opts.label ?? '')) {
      const r = trackEdit(before, next, pas[0], sel, this.input.caret, { k: 'ins', author: this.author(), date: new Date().toISOString().replace(/\.\d+Z$/, 'Z') })
      next = r.next
      sel = r.sel
      // (what the edit takes out is still there)
      opts = { ...opts, keep: undefined }
      if (next.length === 1 && before.length === 1 && opts.label === 'type') opts = { ...opts, remount: true }
    }
    if (opts.remount) next = next.map((p) => ({ ...p, ver: (p.ver ?? 0) + 1 }))
    const c = this.container(pas[0])!
    const at = c.at
    const list = this.splice(pas[0], pas.length, next)
    // split paragraphs: trailing page-break parts follow the paragraph that now ends the range
    const moved = this.followParts(list, at + next.length, before[before.length - 1], next[next.length - 1])
    // heights: estimate from what was there, remeasure soon
    if (!c.cell) {
      next.forEach((p, i) => this.estimate(before[i] ?? before[0], p, before.length === next.length))
      for (const k of [at - 1, at + next.length]) if (list[k]) this.st.dirty.add(list[k])
      if (at < this.st.frontier) this.st.frontier = Math.max(0, this.st.frontier + next.length - pas.length)
    }
    if (opts.label !== 'collab' && sameText(before, next)) this.changedHere([...before, ...next], this.ownLookAt)
    if (opts.history !== false) {
      const now = Date.now()
      const last = this.history[this.history.length - 1]
      const label = opts.label ?? 'edit'
      const selBefore = this.input.caret ?? sel
      // same paragraph, not just same address: a collaborator's edit above can bring another paragraph to that address
      const typing = label === 'type' && last?.label === 'type' && pas.length === 1 && next.length === 1 && last.after.length === 1
      // (not one step with typing a collaborator's edit of the paragraph came after: undoing it would take theirs along)
      if (typing && last.pas[0] === pas[0] && last.after[0].pid === before[0].pid && now - last.t < 1500 && !this.editedSince(last, last.after)) {
        last.after = next
        last.selAfter = sel
        last.t = now
        last.at = ++this.tick
        last.keep = last.keep && opts.keep && [Math.min(last.keep[0], opts.keep[0]), Math.min(last.keep[1], opts.keep[1])]
      } else {
        let part = 0
        if (before[0].pb) for (let i = at - 1; i >= 0 && sameBlock(list[i], before[0]); i--) part++
        this.history.push({ pas, before, after: next, selBefore, selAfter: sel, label, t: now, at: ++this.tick, made: this.tick, keep: opts.keep, ...(part ? { part } : {}) })
        if (this.history.length > 500) this.history.shift()
      }
      this.future = []
      this.forget()
    }
    this.commit(pas[0], before, next, opts.want)
    // (with the parts that went to another paragraph, as they were and are: what puts the edit back, a collaboration
    // rebase, puts them back as they were, not with the id they took)
    const over = overAlike(before, next, opts.keep)
    // (`overAll`: where the edit was made is not known)
    const keep = opts.keep && !(over && !opts.keep[0] && !opts.keep[1]) ? ([opts.keep[0], moved.reduce((n, [p]) => n + plen(p.runs as RRun[]) + 1, opts.keep[1])] as [number, number]) : undefined
    const step = opts.history === false ? opts.step : this.history[this.history.length - 1].made
    this.onCommit?.({ kind: 'paras', before: [...before, ...moved.map((m) => m[0])], next: [...next, ...moved.map((m) => m[1])], over, back: this.takes, keep, step })
    // a collaborator's paragraphs may come with the look a style had before it changed
    if (opts.label === 'collab') this.catchUp()
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.onDirty?.()
    this.changed()
    // the caret may not move (formatting): refresh the toolbar from the new runs
    this.emitState(sel)
  }

  /**
   * Puts `p`, a paragraph `replace` removed on its own, back at address `pa`, where no paragraph next to it can place
   * it (tables on both sides, an emptied cell). Only to revert that removal (a collaboration rebase): no history
   * entry, no commit event. The engine puts it back where it stood.
   */
  restore(pa: string, p: Paragraph) {
    const c = this.container(pa)
    if (!c || p.pid === undefined || c.at > c.list.length) return
    const list = this.splice(pa, 0, [p])
    if (!c.cell) {
      if (!this.st.heights.has(p)) this.st.heights.set(p, 0)
      this.st.dirty.add(p)
      for (const k of [c.at - 1, c.at + 1]) if (list[k]) this.st.dirty.add(list[k])
      if (c.at < this.st.frontier) this.st.frontier++
    }
    if (c.cell && (this.st.blocks[c.cell[0]] as Table).tid !== undefined) this.commitTable(c.cell[0])
    else this.sendParas(p.pid, [paraSpec(this.partsOf(list, p.pid, c.at))])
    this.onDirty?.()
    this.changed()
  }

  /** contiguous blocks sharing `pid` around index `near` */
  private partsOf(list: Block[], pid: number, near: number): Paragraph[] {
    let i = near
    while (i > 0 && (list[i - 1] as Paragraph).pid === pid && list[i - 1].t === 'p') i--
    const out: Paragraph[] = []
    for (; i < list.length && list[i].t === 'p' && (list[i] as Paragraph).pid === pid; i++) out.push(list[i] as Paragraph)
    return out
  }

  private commit(pa: string, before: Paragraph[], next: Paragraph[], want?: boolean) {
    const c = this.container(pa)!
    // (a paragraph new here is converted too: its look, its style, its list marker were taken from the paragraph it came
    // from, and the worker says what it is; a collaborator's copy, which converts what it receives, shows that. So is one
    // that takes in the text of a paragraph gone (a join): that text came with the look of its own paragraph's style;
    // and one with no text given some: the text had no text run to take its look from, only the paragraph mark's or a
    // picture's)
    const was = (p: Paragraph) => before.find((b) => b.pid === p.pid)
    const texted = (p: Paragraph) => p.runs.some((r) => r.t === 'text' && r.text.length > 0)
    const structural =
      want ||
      next.some((p) => p.pd !== was(p)?.pd || !was(p) || (!texted(was(p)!) && texted(p))) ||
      before.some((b) => !next.some((p) => p.pid === b.pid))
    if (c.cell && (this.st.blocks[c.cell[0]] as Table).tid !== undefined) {
      this.commitTable(c.cell[0], structural ? [...before, ...next].map((p) => p.pid!) : [])
      return
    }
    const list = c.list
    const pids: number[] = []
    next.forEach((p) => p.pid !== undefined && !pids.includes(p.pid) && pids.push(p.pid))
    const specs = pids.map((pid) => {
      const idx = c.at + next.findIndex((p) => p.pid === pid)
      return paraSpec(this.partsOf(list, pid, idx))
    })
    const remove: number[] = []
    for (const b of before) {
      if (b.pid === undefined || pids.includes(b.pid) || remove.includes(b.pid)) continue
      const still = list.findIndex((x) => x.t === 'p' && (x as Paragraph).pid === b.pid)
      if (still >= 0) specs.push(paraSpec(this.partsOf(list, b.pid, still)))
      else remove.push(b.pid)
    }
    const anchor = before[0].pid!
    // (a comment range whose text left these paragraphs is marked anew where its text is when the document is saved)
    this.sendParas(anchor, specs, remove, structural)
  }

  /** writes paragraphs (`remove`: taken out); `want`: their style or list changed, their conversion is needed */
  private sendParas(anchor: number, list: ParaSpec[], remove: number[] = [], want = false, beside?: BlockPlace) {
    // also while an earlier conversion is still due: its answer comes back after this write and can't be applied (see applyResult)
    const convert = want || list.some((x) => this.stale.has(x.pid))
    const pids = list.map((x) => x.pid)
    this.send('docx.edit', { anchor, list, remove, want: convert, ...(beside ? { beside } : {}) }, [...pids, ...remove], convert ? pids : [])
  }

  /**
   * Sends a write to the worker: `pids` the paragraphs it carries, `convert` those whose conversion it asks for (they
   * are `stale` until one is applied). The answer is applied to the paragraphs no later write carried (applyResult).
   */
  private send(method: 'docx.edit' | 'docx.table', op: EditOp | TableOp, pids: number[], convert: number[]) {
    const seq = ++this.writes
    for (const pid of pids) this.writtenIn.set(pid, seq)
    for (const pid of convert) this.stale.add(pid)
    this.inflight++
    // Asynchronous conversion must preserve the host control's focus after a format command.
    const noRefocus = this.input.formatting
    ;(this.client.call as (m: string, op: EditOp | TableOp) => Promise<EditResult>)(method, op)
      .finally(() => this.inflight--)
      .then((res) => {
        // Conversion can change the look after replace's optimistic notification. Use the selection now,
        // after completing the edit, so the toolbar also sees the current history and busy state. The last answer
        // in is told even when it changed nothing (an obsolete one): what is published then is the model as it
        // stands, no longer busy, never the look of an obsolete answer.
        if (this.applyResult(res, seq, noRefocus) || this.settled) this.emitState(this.input.sel())
      })
      // (a listener that throws included: reported here, not left as an unhandled rejection)
      .catch((e) => console.error('[office-engine] edit failed', e))
  }

  get busy() {
    return this.inflight > 0
  }

  /**
   * Every write answered and taken in. An answer held for an IME composition is not: the state is published when the
   * composition ends and the answer is applied (composed), not before, with the look it is about to replace.
   */
  private get settled() {
    return !this.inflight && !this.held.length
  }

  // ---------------------------------------------------------------- comments

  private paraPos(p: Pos): ParaPos | null {
    const para = this.para(p.pa)
    if (!para || para.pid === undefined) return null
    const k = this.locate(para.pid).findIndex((l) => l.pa === p.pa)
    return k < 0 ? null : { pid: para.pid, k, o: p.o }
  }

  /** the block address and offset of `d` now; null when its paragraph is gone */
  posOf(d: ParaPos): Pos | null {
    const locs = this.locate(d.pid)
    const l = locs[Math.min(d.k, locs.length - 1)]
    const p = l && this.para(l.pa)
    return p ? { pa: l.pa, o: Math.min(d.o, plen(p.runs as RRun[])) } : null
  }

  /** what a new comment covers: the selection, or the word at the caret; null when there is no text there */
  commentRange(sel: Sel | null = this.input.sel() ?? this.input.lastSel): CommentRange | null {
    if (!sel) return null
    const r = this.selectedParas(sel)
    if (!r) return null
    let { s, e } = r
    if (collapsed(sel)) {
      const t = runsText(this.para(s.pa)!.runs as RRun[])
      let a = s.o
      let b = s.o
      while (a > 0 && WORD.test(t[a - 1])) a--
      while (b < t.length && WORD.test(t[b])) b++
      if (a === b) return null
      s = { pa: s.pa, o: a }
      e = { pa: s.pa, o: b }
    }
    let quote = ''
    r.pas.forEach((pa, i) => {
      const t = runsText(this.para(pa)!.runs as RRun[])
      quote += (i ? ' ' : '') + t.slice(pa === s.pa ? s.o : 0, pa === e.pa ? e.o : t.length)
    })
    quote = quote.replace(/\uFFFC/g, '').replace(/\s+/g, ' ').trim()
    const a = this.paraPos(s)
    const f = this.paraPos(e)
    if (!a || !f || !quote) return null
    return { a, f, quote: quote.length > QUOTE_MAX ? quote.slice(0, QUOTE_MAX - 1) + '…' : quote }
  }

  /** marks `range` as covered by comment thread `id` (one undo step); false when its text is gone */
  markComment(id: string, range: CommentRange): boolean {
    const s = this.posOf(range.a)
    const e = this.posOf(range.f)
    if (!s || !e) return false
    const sel = { a: s, f: e }
    const r = this.selectedParas(sel)
    if (!r) return false
    let any = false
    const next = r.pas.map((pa) => {
      const p = this.para(pa)!
      const a = pa === r.s.pa ? r.s.o : 0
      const b = pa === r.e.pa ? r.e.o : plen(p.runs as RRun[])
      if (b > a) any = true
      return this.withRuns(p, markRange(p.runs as RRun[], a, b, id, true))
    })
    if (!any) return false
    this.replace(r.pas, next, { a: r.e, f: r.e }, { label: 'comment' })
    return true
  }

  /** the first place of each comment thread the document marks, in document order */
  commentPlaces(): Map<string, CommentPlace> {
    const out = new Map<string, CommentPlace>()
    const quotes = new Map<string, string>()
    const add = (id: string, text: string) => {
      const q = quotes.get(id)
      if (q !== undefined && q.length >= QUOTE_MAX) return
      quotes.set(id, q === undefined ? text : q + text)
    }
    const para = (p: Paragraph, pa: string) => {
      let o = 0
      const seen = new Set<string>()
      for (const r of p.runs) {
        if (r.t === 'box') for (const b of r.blocks) if (b.t === 'p') para(b, pa)
        if ((r.t === 'text' || r.t === 'img') && r.cm) {
          for (const id of r.cm) {
            if (!out.has(id)) out.set(id, { pa, o, quote: '' })
            // paragraphs are joined by a space
            if (!seen.has(id) && quotes.has(id)) add(id, ' ')
            seen.add(id)
            if (r.t === 'text') add(id, r.text)
          }
        }
        o += r.t === 'text' ? r.text.length : 1
      }
    }
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'p') para(b, String(bi))
      else if (b.t === 'tbl') b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.blocks.forEach((x, pi) => x.t === 'p' && para(x, `${bi}.${ri}.${ci}.${pi}`))))
    })
    for (const [id, place] of out) {
      const q = (quotes.get(id) ?? '').replace(/\s+/g, ' ').trim()
      place.quote = q.length > QUOTE_MAX ? q.slice(0, QUOTE_MAX - 1) + '…' : q
    }
    return out
  }

  private locate(pid: number): { list: Block[]; index: number; pa: string }[] {
    const out: { list: Block[]; index: number; pa: string }[] = []
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'p' && b.pid === pid) out.push({ list: this.st.blocks, index: bi, pa: String(bi) })
      else if (b.t === 'tbl')
        b.rows.forEach((r, ri) =>
          r.cells.forEach((cell, ci) =>
            cell.blocks.forEach((x, pi) => {
              if (x.t === 'p' && x.pid === pid) out.push({ list: cell.blocks, index: pi, pa: `${bi}.${ri}.${ci}.${pi}` })
            }),
          ),
        )
    })
    return out
  }

  /** `locate` for every paragraph at once */
  private places(): Map<number, { list: Block[]; index: number; pa: string }[]> {
    const out = new Map<number, { list: Block[]; index: number; pa: string }[]>()
    const scan = (list: Block[], pa: string) =>
      list.forEach((b, index) => {
        if (b.t !== 'p' || b.pid === undefined) return
        const at = { list, index, pa: pa + index }
        const locs = out.get(b.pid)
        if (locs) locs.push(at)
        else out.set(b.pid, [at])
      })
    scan(this.st.blocks, '')
    this.st.blocks.forEach((b, bi) => b.t === 'tbl' && b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => scan(c.blocks, `${bi}.${ri}.${ci}.`))))
    return out
  }

  private put(pa: string, p: Paragraph) {
    const c = this.container(pa)
    if (!c) return
    const old = c.list[c.at]
    this.splice(pa, 1, [p])
    if (!c.cell) this.estimate(old, p, true)
  }

  /** applies the answer to write `seq`; true when something changed */
  private applyResult(res: EditResult, seq: number, noRefocus: boolean): boolean {
    // never rebuild paragraphs under an IME composition: the answer waits for its end (composed)
    if (this.input.isComposing) {
      this.held.push({ res, seq, noRefocus })
      return false
    }
    // written again since: the paragraph stays `stale`, so that write asked for the conversion too and its answer is the one applied
    const again = (pid: number) => (this.writtenIn.get(pid) ?? 0) > seq
    let touched = false
    // the caret inside a rebuilt paragraph is put back after the render (same offsets: the text is the same)
    const sel = this.input.readSel()
    const rebuilt = new Set<string>()
    // re-converted paragraphs (style / list changes): only if not edited again meanwhile
    for (const [k, blocks] of Object.entries(res.blocks)) {
      const pid = Number(k)
      if (again(pid)) continue
      this.stale.delete(pid)
      const locs = this.locate(pid)
      const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
      if (!locs.length || paras.length !== locs.length) continue
      locs.forEach((l, i) => {
        const was = l.list[l.index] as Paragraph
        const p = { ...paras[i], from: was.from, orig: was.orig, pd: was.pd, edited: was.edited, keepSect: was.keepSect, ver: was.ver, pb: was.pb }
        this.put(l.pa, p)
        // (the first part starts a page when the file says so: the property set or taken off, another style; the others
        // follow a page break in the text)
        if (i === 0) p.pb = paras[0].pb
        // converted with the styles as they are by now
        this.lookAt.set(p, this.styleGen)
        this.converted(was, p)
        rebuilt.add(l.pa)
      })
      touched = true
    }
    // list numbering changes anywhere in the document. A paragraph converted above but written again since gets its
    // marker with that later write's conversion (the marker it has then may be this one, so it is not in that answer's).
    const inner = new Map<number, EditResult['markers'][number]>()
    const markers = Object.entries(res.markers)
    const places = markers.length ? this.places() : undefined
    for (const [k, m] of markers) {
      const pid = Number(k)
      if (pid in res.blocks && again(pid)) continue
      const locs = places!.get(pid)
      if (!locs) inner.set(pid, m)
      for (const loc of locs ?? []) {
        const p = loc.list[loc.index] as Paragraph
        if ((loc.list[loc.index - 1] as Paragraph | undefined)?.pid === p.pid) continue
        const q = { ...p, marker: m ? { text: m.text, s: m.s, tab: m.tab } : undefined, lst: m?.lst }
        this.put(loc.pa, q)
        this.converted(p, q)
        touched = true
      }
    }
    // (those in a table or a text box inside: no address leads to them)
    if (inner.size)
      for (const [bi, b] of this.st.blocks.entries()) {
        const now = withMarkers(b, inner, (was, p) => this.converted(was, p))
        if (now === b) continue
        this.renumbered.set(now, this.unnumbered(b))
        this.estimate(b, now, true)
        this.st.blocks[bi] = now
        touched = true
      }
    if (!touched) return false
    if (sel && !this.pendingSel && (rebuilt.has(sel.a.pa) || rebuilt.has(sel.f.pa))) {
      this.pendingSel = sel
      this.pendingNoRefocus = noRefocus
    }
    this.changed()
    return true
  }

  /** an IME composition ended (its text is in): the answers that came meanwhile are applied, the toolbar told */
  composed() {
    let applied = false
    for (const { res, seq, noRefocus } of this.held.splice(0)) applied = this.applyResult(res, seq, noRefocus) || applied
    if (applied || this.settled) this.emitState(this.input.sel())
  }

  // ---------------------------------------------------------------- history

  /**
   * current address of the first block of `list` (paragraphs by pid, tables by identity), `empty` for an empty list; undefined
   * when gone. Of a paragraph a page break cuts, the part the others of `list` follow: the very one, else the `part`th
   */
  private whereNow(list: Block[], empty: string, part = 0): string | undefined {
    const b = list[0]
    if (!b) return empty
    if (b.t === 'p') {
      const locs = b.pid !== undefined ? this.locate(b.pid) : []
      const fits = locs.filter((l) => list.every((x, i) => l.list[l.index + i] && sameBlock(x, l.list[l.index + i])))
      return (fits.find((l) => this.sameNow(b, l.list[l.index])) ?? fits.find((l) => l === locs[part]) ?? fits[0] ?? locs[0])?.pa
    }
    if (b.t === 'tbl') {
      const i = this.st.blocks.findIndex((x) => x.t === 'tbl' && ((b.tid !== undefined && x.tid === b.tid) || (b.item !== undefined && x.item === b.item)))
      return i >= 0 ? String(i) : undefined
    }
    return empty
  }

  /**
   * where the blocks of `list` stand now: the block they start at and how many of them follow in a row (`runOf`).
   * A paragraph cut in parts by page breaks has its id on every part: the part the others follow is the one. Nothing:
   * the first of them is gone (a collaborator removed it). `empty`: where an empty list stood.
   */
  private placeOf(list: Block[], empty: number): { bi: number; n: number } | undefined {
    const first = list[0]
    if (!first) return { bi: empty, n: 0 }
    let best: { bi: number; n: number } | undefined
    this.st.blocks.forEach((x, i) => {
      if (x !== first && !sameBlock(first, x)) return
      const n = this.runOf(list, i)
      // (as many after one part as after another: the part itself, when nobody edited it since)
      if (!best || n > best.n || (n === best.n && this.sameNow(first, x))) best = { bi: i, n }
    })
    // (a block without an id that is no longer the same object: where it was)
    return best ?? (first.t === 'p' || first.t === 'tbl' ? undefined : { bi: empty, n: this.runOf(list, empty) })
  }

  /**
   * how many blocks from `bi` on are blocks of `list`: as many as it holds, unless a collaborator's edit took some away
   * or put others between them (those stay)
   */
  private runOf(list: Block[], bi: number): number {
    // each block of the list stands for one (another part of the same paragraph, after it, is not one of them)
    const left = [...list]
    let n = 0
    for (; bi + n < this.st.blocks.length; n++) {
      const x = this.st.blocks[bi + n]
      const j = left.includes(x) ? left.indexOf(x) : left.findIndex((b) => sameBlock(b, x))
      if (j < 0) break
      left.splice(j, 1)
    }
    return n
  }

  /**
   * table undo / redo, `list` taking the place of the blocks of `from`. A paragraph still in place keeps what it holds
   * now (edited since, maybe by a collaborator, or shown anew). Unless the entry itself wrote it (a pasted table split
   * it: `from` has its first half) and nobody edited it since: it becomes what `list` has, whole again. A block the
   * document holds elsewhere is not put in again.
   */
  private keepCurrent(list: Block[], from: Block[], bi: number, count: number): Block[] {
    const cur = new Map(this.st.blocks.slice(bi, bi + count).flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [[b.pid, b] as const] : [])))
    const kept = list.map((b) => {
      const now = b.t === 'p' && b.pid !== undefined ? cur.get(b.pid) : undefined
      if (!now) return b
      const was = from.find((x) => x.t === 'p' && x.pid === now.pid)
      return was && was !== b && this.sameNow(was, now) ? b : now
    })
    return notElsewhere(this.st.blocks, bi, count, kept)
  }

  /** counts the edits of paragraphs, here and by collaborators, to tell which came first */
  private tick = 0
  /** paragraph → when a collaborator last changed it */
  private remoteAt = new Map<number, number>()
  /** `list` was changed here, for the steps `at` is for */
  private changedHere(list: Paragraph[], at: Map<number, number>) {
    this.tick++
    for (const p of list) {
      // (set anew, the map has its oldest first: see `forget`)
      at.delete(p.pid!)
      at.set(p.pid!, this.tick)
    }
  }

  /** when a collaborator last changed anything */
  private remoteLast = 0
  /** a step is being undone, or redone: which of the two forms of what is kept for that is asked for */
  private going: 'undo' | 'redo' = 'undo'
  /** `theirs` is as it is without what the step taken last did */
  private carried = false
  /** paragraph → when a step of it was left out here, or undone so that theirs are not known without it; the same for redo */
  private ownAt = { undo: new Map<number, number>(), redo: new Map<number, number>() }
  /** paragraph → when it was last given another look here, its text being as it was */
  private ownLookAt = new Map<number, number>()
  /**
   * the changes collaborators made of paragraphs, in order; no `edit`: what it did to those is not known; null: nothing.
   * `shared`: when the steps here were made that deleted some of the text it deleted (undefined: not known which did).
   * As the next step to undo finds them (`undo`): without the steps made before them that were undone since; and as the
   * next to redo does (`redo`): with those undone before them that were made again since
   */
  private theirs: { t: number; pids: number[]; undo?: Theirs | null; redo?: Theirs | null; shared: (number | undefined)[] }[] = []
  /** when `theirs` was last added to, and until when it has not all */
  private told = 0
  private untold = 0

  /** paragraph a collaborator joined to another → when, their edit of it before that, and the other with its text before the join */
  private joinedTo = new Map<number, { t: number; prior: number; pid: number; text: string }>()
  /**
   * paragraph an edit took away and a collaborator's brought back → when; `lost`: the times it did not come back with all
   * the text it held (the author had not seen it, or brought back an older one), with that text and which of it did
   */
  private back = new Map<number, { t: number; lost: Lost[] }>()
  /** paragraph a collaborator's edit took away → when, and the text it held */
  private went = new Map<number, { t: number; text: string }>()

  /**
   * a collaborator changed these paragraphs (collaboration hook): undo and redo of older edits of them keep what they did.
   * `join`: the edit joined paragraphs (`gone`) to `pid`, which held `text`
   */
  remoteEdit(pids: Iterable<number>, join?: { gone: number[]; pid: number; text: string }) {
    const t = (this.remoteLast = ++this.tick)
    const known = join?.gone.length ? this.inHistory(join.gone) : []
    // (set anew, each map has its oldest first: see `forget`)
    for (const gone of known) {
      this.joinedTo.delete(gone)
      this.joinedTo.set(gone, { t, prior: this.remoteAt.get(gone) ?? 0, pid: join!.pid, text: join!.text })
    }
    for (const pid of pids) {
      this.remoteAt.delete(pid)
      this.remoteAt.set(pid, t)
    }
    this.forget()
  }

  /** what a collaborator's edits replaced (collaboration hook), as changes of the document with all edits made here in it */
  remoteCuts(edits: { pids: number[]; edit?: Theirs | null; shared: (number | undefined)[] }[]) {
    const t = ++this.tick
    for (const { edit, pids, shared } of edits) {
      this.theirs.push({ t, pids, shared, undo: edit, redo: edit })
      // (one an edit made here put what they changed in: `remoteEdit` was told of the one it was in for them)
      if (edit !== undefined) for (const pid of pids) if ((this.remoteAt.get(pid) ?? 0) <= this.told) {
        this.remoteAt.delete(pid)
        this.remoteAt.set(pid, t)
      }
    }
    this.told = t
    if (this.theirs.length > 5000) this.untold = this.theirs.splice(0, 1000)[999].t
    this.forget()
  }

  /** what they did since `e` was applied; `edit` null: it deleted text `e` had deleted too, so what `e` gives back is not known */
  private since(e: Entry): { pids: number[]; edit?: Theirs | null }[] {
    return this.theirs.flatMap(({ t, pids, [this.going]: edit, shared }): { pids: number[]; edit?: Theirs | null }[] => {
      if (t <= (e.at ?? 0)) return []
      const both = shared.includes(undefined) || shared.includes(e.made)
      return both ? [{ pids, edit: null }] : edit === null ? [] : [{ pids, edit }]
    })
  }

  /** `e` was left out, or taken back so that it is not known what theirs since are without what it did (a look is no part of that) */
  private stays(e: Entry) {
    if (!sameText(e.before, e.after)) this.changedHere([...e.before, ...e.after], this.ownAt[this.going])
  }

  /** `e` is undone, or made again: theirs since are `to` without what it did, or with it */
  private carry(e: Entry, to: Map<Theirs, Theirs | null>) {
    for (const x of this.theirs) {
      const edit = x[this.going]
      const now = edit && to.get(edit)
      if (x.t <= (e.at ?? 0) || !edit || now === edit || now === undefined) continue
      x[this.going] = now
      const pids = now ? ('pid' in now ? [now.pid] : [...now.before, ...now.next.map((p) => p.pid!)]).filter((pid) => !x.pids.includes(pid)) : []
      x.pids = x.pids.concat(pids)
      for (const pid of pids) if ((this.remoteAt.get(pid) ?? 0) < x.t) this.remoteAt.set(pid, x.t)
    }
    this.carried = true
  }

  /** a collaborator's edit took away paragraphs (collaboration hook), with the text each held */
  tookAway(gone: Map<number, string>) {
    const t = ++this.tick
    for (const pid of this.inHistory(gone.keys())) {
      this.went.delete(pid)
      this.went.set(pid, { t, text: gone.get(pid)! })
    }
  }

  /**
   * A collaborator's edit brought back paragraph `pid` with the text `now` (collaboration hook). It was taken away
   * - by an edit made at the same time: two people joined it, one to the paragraph before it, the other with the one after
   *   it. `had`: which of the text it held here their edit was made from (undefined: not known)
   * - before (`had` null): they undid a join of theirs. It has the text it went with, or an older one.
   */
  cameBack(pid: number, now: string, had: Known | null | undefined) {
    const t = ++this.tick
    const went = this.went.get(pid)
    if (had === null) had = went && { text: went.text, had: stillIn(went.text, now) }
    const lost = this.back.get(pid)?.lost ?? []
    this.went.delete(pid)
    this.back.delete(pid)
    this.back.set(pid, { t, lost: had?.had.every(Boolean) ? lost : [...lost, { t, ...had }] })
  }

  /** whether paragraph `pid` came back since `t` without all the text it held */
  private lostSince(pid: number | undefined, t: number): boolean {
    return !!this.back.get(pid!)?.lost.some((x) => x.t > t)
  }

  /** those of `pids` a step of the history brings back or takes away */
  inHistory(pids: Iterable<number>): Set<number> {
    const want = new Set(pids)
    const out = new Set<number>()
    const look = (e: Entry) => {
      e.group?.forEach(look)
      if (e.whole) look(e.whole)
      for (const list of [e.before, e.after, e.blocks?.before, e.blocks?.after]) for (const b of list ?? []) if (b.t === 'p' && want.has(b.pid!)) out.add(b.pid!)
    }
    if (want.size) for (const e of [...this.history, ...this.future]) look(e)
    return out
  }

  /**
   * Drops what is kept of the collaborators' edits for undo and redo that came before every step of the history: no step
   * needs it. (Not all of it when the collaboration ends: the steps are still there, and undone they keep those edits.)
   */
  private forget() {
    if (!this.remoteAt.size && !this.back.size && !this.joinedTo.size && !this.went.size && !this.ownAt.undo.size && !this.ownAt.redo.size && !this.ownLookAt.size && !this.theirs.length) return
    // (a step to redo was made after those to undo, and the next one to redo before the others)
    let oldest = Infinity
    for (const e of [...this.history, ...[...this.future].reverse()]) {
      const made = (e.group ?? [e]).find((x) => x.made !== undefined)?.made
      if (made === undefined) continue
      oldest = made
      break
    }
    for (const at of [this.remoteAt, this.ownAt.undo, this.ownAt.redo, this.ownLookAt])
      for (const [pid, t] of at) {
        if (t > oldest) break
        at.delete(pid)
      }
    const kept = this.theirs.findIndex((x) => x.t > oldest)
    if (kept) this.theirs.splice(0, kept < 0 ? Infinity : kept)
    for (const known of [this.back, this.joinedTo, this.went])
      for (const [pid, { t }] of known) {
        if (t > oldest) break
        known.delete(pid)
      }
    for (const b of this.back.values()) if (b.lost.length && b.lost[0].t <= oldest) b.lost = b.lost.filter((x) => x.t > oldest)
  }

  /** whether a collaborator changed one of the paragraphs since the entry was last applied */
  private editedSince(e: Entry, list: Paragraph[]): boolean {
    if (!this.remoteAt.size) return false
    const since = e.at ?? 0
    return list.some((p) => {
      const t = p.pid !== undefined ? (this.remoteAt.get(p.pid) ?? 0) : 0
      if (t <= since) return false
      // all they did was to join it to the paragraph before it, and they took that back: it is as the entry left it
      const j = this.joinedTo.get(p.pid!)
      return !(j && j.t === t && j.prior <= since && this.textNow(j.pid) === j.text)
    })
  }

  /** whether the paragraph at `pa` (or `pid`, were it there) is a part, after a page break, of the one before it (a first part may start a page too) */
  private isPart(pa: string | undefined, pid?: number): boolean {
    const c = pa === undefined ? undefined : this.container(pa)
    const [prev, cur] = [c?.list[c.at - 1], c?.list[c.at]]
    return prev?.t === 'p' && prev.pid !== undefined && prev.pid === (pid ?? (cur as Paragraph | undefined)?.pid)
  }

  /**
   * whether the paragraphs at `pas` hold the text those of `list`, the entry's, do, or already the one they go back to in
   * `to` (not where others come or go with it: theirs may be the text a collaborator deleted, or moved, meanwhile)
   */
  private asLeft(e: Entry, pas: string[], list: Paragraph[], to: Paragraph[]): boolean {
    // (a part after a page break that is a paragraph of its own by now, or the other way round)
    if (this.isPart(pas[0]) !== !!e.part) return !pas.length
    const alike = to.length === list.length && to.every((p, i) => p.pid === list[i].pid)
    return pas.every((pa, i) => {
      const p = this.para(pa)!
      const now = runsText(p.runs as RRun[])
      return now === runsText(list[i].runs as RRun[]) || (alike && now === runsText(to[i].runs as RRun[]))
    })
  }

  /** whether the paragraphs at `pas` have the text that the step `list` → `to` goes to, by another's change: there is nothing of it to do, nor to take back */
  private didAlready(pas: string[], list: Paragraph[], to: Paragraph[]): boolean {
    return !sameText(list, to) && sameText(to, pas.map((pa) => this.para(pa)))
  }

  /** the step `from` → `to` of `e` is about to be made where all is as it was: see `carry` */
  private passBy(e: Entry, from: Paragraph[], to: Paragraph[]) {
    const pids = [...from, ...to].map((p) => p.pid!)
    const theirs = this.since(e).filter((x) => x.pids.some((pid) => pids.includes(pid)))
    const m = theirs.length && e.keep && !e.part && theirs.every((x) => x.edit) ? mergeStep(from, to, theirs.map((x) => x.edit!), e.keep, e.made) : undefined
    if (m) this.carry(e, m.theirs)
    this.carried ||= !theirs.length
  }

  /** whether the step `list` → `to` only gives text another look, and the paragraphs at `pas` are just as it left them */
  private onlyLook(pas: string[], list: Paragraph[], to: Paragraph[]): boolean {
    const now = pas.map((pa) => this.para(pa)!)
    return sameText(list, to) && sameText(list, now) && !relooked(list, now, [])
  }

  /** whether a collaborator deleted text of the paragraphs of `e` that `e` had deleted too: they are not all here to tell */
  private shares(e: Entry): boolean {
    return this.since(e).some((x) => x.edit === null && [...e.before, ...e.after].some((p) => x.pids.includes(p.pid!)))
  }

  /** the text of a paragraph in the document (its page-break parts as lines) */
  private textNow(pid: number): string {
    return linesOf(this.locate(pid).map((l) => l.list[l.index]))
  }

  /**
   * What an undo or redo of `e` that brings back `list` puts in the document, `here` being the blocks it takes the place
   * of. One of `list` may be in the document already: a collaborator joined it with the paragraph after it while we joined
   * it to the one before it, and their join kept its id. It is not put in a second time (two paragraphs of one id are one
   * to the engine: the text of one was missing in the file, or it was written as a part of the other): the one that is
   * there is that paragraph as the collaborator left it, what is missing in it is what they deleted. It stays, it is
   * `held`, and `list` comes back without it. Not when their join is not known to have had all of its text: lines we
   * pasted in it that had not reached them are nowhere else (that the same characters stand somewhere says nothing), so
   * it comes back as a new paragraph then. `all`: `list` with those it goes without.
   */
  private coming<T extends Block>(e: Entry, list: T[], here: Block[]): Coming<T> {
    // (no collaborator edited anything since: nothing of it can be there)
    if (this.remoteLast <= (e.made ?? 0)) return { list, all: list, held: [], stayed: new Set() }
    // (they are here again, by us: what a collaborator took them away with is not what they go with next)
    if (this.went.size) for (const b of list) if (b.t === 'p') this.went.delete(b.pid!)
    const taken = new Set(here.map((b) => (b.t === 'p' ? b.pid : undefined)))
    const away = [...new Set<Block>(list)].filter((b) => (b.t === 'p' ? b.pid !== undefined && !taken.has(b.pid) : !here.some((x) => sameBlock(x, b))))
    const standing = this.standing(away)
    if (!standing.size) return { list, all: list, held: [], stayed: new Set() }
    const made = e.made ?? 0
    const fresh = new Map<number, number>()
    const held = new Set<Block>()
    const left = new Set<Block>()
    const stayed = new Set<Block>()
    for (const [b, now] of standing) {
      // (one that never went, the undo did not find it where the entry had it, has no record: it is the one that is there)
      if (b.t === 'p' && this.lostSince(b.pid, made)) {
        if (!fresh.has(b.pid!)) fresh.set(b.pid!, this.nextPid++)
        continue
      }
      if (e.blocks && !(b.t === 'p' && (this.back.get(b.pid!)?.t ?? 0) > made)) {
        stayed.add(b)
        continue
      }
      left.add(b)
      for (const x of now) held.add(x)
    }
    // (the bookmarks, comments and section break of the file's paragraph are with the one that has its id)
    const renamed = (b: T): T => {
      const pid = b.t === 'p' ? fresh.get(b.pid!) : undefined
      return b.t === 'p' && pid !== undefined ? { ...b, ...this.emptyPara(b), pid, ps: b.ps, runs: b.runs, pd: b.pd, sid: b.sid } : b
    }
    const all = list.map(renamed)
    return { list: all.filter((_, i) => !left.has(list[i])), all, held: [...held], stayed }
  }

  /** those of `list` the document holds → its blocks that are them: the parts of a paragraph, wherever it is; a table */
  private standing(list: Block[]): Map<Block, Block[]> {
    const out = new Map<Block, Block[]>()
    if (!list.length) return out
    const paras = new Map<number, Block[]>()
    for (const b of list) if (b.t === 'p' && b.pid !== undefined) paras.set(b.pid, [])
    const others: Block[] = []
    const scan = (blocks: Block[], top: boolean) => {
      for (const b of blocks) {
        if (b.t === 'p') paras.get(b.pid!)?.push(b)
        else {
          if (top) others.push(b)
          if (b.t === 'tbl' && paras.size) for (const r of b.rows) for (const c of r.cells) scan(c.blocks, false)
        }
      }
    }
    scan(this.st.blocks, true)
    for (const b of list) {
      const now = b.t === 'p' ? (paras.get(b.pid!) ?? []) : others.filter((x) => sameBlock(x, b))
      if (now.length) out.set(b, now)
    }
    return out
  }

  /**
   * The parts a page break cuts off the last of the `n` blocks at `pa`, where an undo or redo puts `list`: they go to the
   * paragraph that ends it (see `followParts`)
   */
  private partsAfter(pa: string, n: number, list: Block[]): Paragraph[] {
    const c = this.container(pa)
    const ours = c?.list[c.at + n - 1]
    const last = list[list.length - 1]
    const out: Paragraph[] = []
    if (!c || !last || ours?.t !== 'p' || ours.pid === undefined || sameBlock(ours, last)) return out
    for (let i = c.at + n; i < c.list.length; i++) {
      const b = c.list[i]
      if (b.t !== 'p' || !b.pb || b.pid !== ours.pid) break
      out.push(b)
    }
    return out
  }

  /**
   * An entry that was applied without the blocks a collaborator held, about to be taken back: as it was applied, while
   * those are as they were then (the document goes back to what it was before), else whole, when they are what the entry
   * has by now (the collaborator undid their edit). Undefined: they changed otherwise, the entry is given up.
   */
  private resumed(e: Entry, side: 'before' | 'after'): Entry | undefined {
    if (!e.whole || !e.held) return e
    const same = (a: Block | undefined, b: Block) => !!a && sameBlock(a, b) && (a.t !== 'p' || sameContent(a, b as Paragraph))
    const { held, rest } = e
    const now = [...new Set([...this.standing(held).values()].flat())]
    if (now.length === held.length && now.every((b, i) => same(b, held[i]))) return e
    const list: Block[] = (e.whole.blocks ?? e.whole)[side]
    const pa = this.whereNow(list, '')
    const at = pa !== undefined ? this.container(pa) : undefined
    if (!at || !list.every((b, i) => same(at.list[at.at + i], b))) return undefined
    if (rest) {
      // (the last one is one they held: with the parts after it as they were, not those of the paragraph they joined)
      const last = list[list.length - 1]
      const parts: Block[] = []
      for (let i = at.at + list.length; i < at.list.length && sameBlock(at.list[i], last); i++) parts.push(at.list[i])
      if (parts.length !== rest.length || !parts.every((p, i) => p.t === 'p' && sameContent(p, rest[i]))) return undefined
    }
    return { ...e.whole, at: ++this.tick }
  }

  /**
   * The entry for the other stack, once `side` of `e` was put in the document as `back` says (see `coming`), in place of
   * `was`; `rest`: see `Entry.rest`
   */
  private applied(e: Entry, side: 'before' | 'after', back: Coming<Block>, was: Block[], rest?: Paragraph[]): Entry {
    const whole = e.whole ?? e
    const at = ++this.tick
    const other = side === 'before' ? 'after' : 'before'
    const put = (x: Entry, list: Block[], from?: Block[]): Entry => {
      const lists = { [side]: list, ...(from ? { [other]: from } : {}) }
      return x.blocks ? { ...x, blocks: { ...x.blocks, ...lists }, at } : { ...x, ...lists, at }
    }
    if (back.held.length) return { ...put(e, back.list, was), whole: put(whole, back.all), held: back.held, rest }
    if (back.list !== (e.blocks ?? e)[side]) return put(whole, back.list)
    whole.at = at
    return whole
  }

  /**
   * Puts the paragraphs of `side` of an entry in place of those at `pas`, for undo and redo; returns the entry for the
   * other stack, undefined when nothing of it can come back
   */
  private bring(e: Entry, side: 'before' | 'after', pas: string[]): Entry | undefined {
    const list = e[side]
    const now = pas.map((pa) => this.para(pa)!)
    const last = list[list.length - 1]
    const parts = this.partsAfter(pas[0], pas.length, list)
    const back = this.coming(e, list, now)
    if (!back.list.length && list.length) return undefined
    // (the parts after a paragraph that does not come back are in the one the document holds)
    const gone = back.held.some((b) => sameBlock(b, last))
    const cut = gone ? parts : []
    // (nor does the caret go where it was in such a paragraph: something else stands there)
    const end = shiftPa(pas[0], back.list.length - 1)
    const within = (p: Pos): Pos => (back.held.length && this.cmp(p.pa, end) > 0 ? { pa: end, o: plen(back.list[back.list.length - 1].runs as RRun[]) } : p)
    const sel = moveSel(side === 'before' ? e.selBefore : e.selAfter, e.pas[0], pas[0])
    this.replace([...pas, ...cut.map((_, i) => shiftPa(pas[0], pas.length + i))], back.list, { a: within(sel.a), f: within(sel.f) }, { history: false, label: side === 'before' ? 'undo' : 'redo', want: true, keep: back.list === list && !cut.length ? e.keep : overAll(e), step: e.made })
    return this.applied(e, side, back, [...now, ...cut], gone ? parts : undefined)
  }

  /** the same for top-level blocks, those of `side` in place of the `n` at `bi` */
  private bringBlocks(e: Entry, side: 'before' | 'after', bi: number, n: number): Entry {
    const { [side]: list, [side === 'before' ? 'after' : 'before']: from } = e.blocks!
    const now = this.st.blocks.slice(bi, bi + n)
    const last = list[list.length - 1]
    const parts = n ? this.partsAfter(String(bi), n, list) : []
    const back = this.coming(e, list, now)
    const gone = !!last && back.held.some((b) => sameBlock(b, last))
    const cut = gone ? parts : []
    // (converted again, as a paragraph's undo is, and as a collaborator's copy converts what the undo brings: the
    // paragraphs the step held may never have been, a paste's runs as the clipboard gave them)
    const next = this.keepCurrent(back.list, from, bi, n).filter((b) => !back.stayed.has(b))
    this.replaceBlocks(bi, n + cut.length, next, side === 'before' ? e.selBefore : e.selAfter, false, true)
    return this.applied(e, side, back, [...now, ...cut], gone ? parts : undefined)
  }

  /**
   * Whether the text undo or redo of `e` takes out of its paragraph (`from` → `to`) is in the one that is there: a
   * collaborator's edit may have brought it back without that text since, and the same characters in it are another's then
   */
  private holds(e: Entry, from: Paragraph, to: Paragraph): boolean {
    const base = runsText(from.runs as RRun[])
    const mine = textDiff(base, runsText(to.runs as RRun[]))
    if (!mine?.del) return true
    return !this.back.get(from.pid!)?.lost.some((x) => {
      if (x.t <= (e.at ?? 0)) return false
      const at = x.text === undefined ? undefined : placeAfter(base, x.text, mine.at, mine.del)
      return at === undefined || !x.had!.slice(at, at + mine.del).every(Boolean)
    })
  }

  /** whether one of the paragraphs of `e` was given another look here since */
  private relookedSince(e: Entry, from: Paragraph[], to: Paragraph[]): boolean {
    return [...from, ...to].some((p) => (this.ownLookAt.get(p.pid!) ?? 0) > (e.at ?? 0))
  }

  /**
   * Undo / redo of an entry whose paragraph a collaborator changed since: the paragraph does not go back to what it was
   * (their text would go with it). What the entry typed or deleted is taken back in the paragraph as it is now; where
   * it cannot be told from their change (the same characters, a look only) the entry is given up. Returns the entry for
   * the other stack, as an undo makes it: `after` is what the paragraphs were, `before` what they are now.
   */
  private rebased(e: Entry, pas: string[], from: Paragraph[], to: Paragraph[]): Entry | undefined {
    // (a look given here since is in the way of nothing, unless it is there still)
    const exact = this.rebasedParas(e, pas[0], from, to) ?? (!this.carried && this.relookedSince(e, from, to) ? this.rebasedParas(e, pas[0], from, to, true) : undefined)
    if (this.carried) return exact
    if (pas.length !== 1 || to.length !== 1 || to[0].pid !== from[0].pid) return exact
    const cur = this.para(pas[0])
    if (exact) return exact
    const again = this.going === 'redo' && cur && this.asMade(e, cur)
    if (again) return this.write(e, pas, again.runs, again.at)
    // (they deleted some of the same text; or the step puts text back, and where it goes is not told from the text)
    const theirs = this.since(e).filter((x) => x.pids.includes(from[0].pid!))
    const text = runsText(from[0].runs as RRun[])
    const mine = textDiff(text, runsText(to[0].runs as RRun[]))
    const longer = theirs.map(({ edit: x }) => (x && 'next' in x ? x.next.length - x.before.length : 0))
    const edits = theirs.flatMap((x) => x.edit ?? [])
    // (the text is what the step left: whoever typed it, there is one place for it; or it starts with that, and the step's is before its end)
    const now = cur ? runsText(cur.runs as RRun[]) : ''
    const same = mine && (now === text ? !mine.del && level(edits) : now.startsWith(text) && mine.at < text.length)
    const puts = cur?.runs.length && mine?.ins && !same
    const step = puts && (!from[0].pb || e.part) ? { text, at: mine.at, part: e.part ?? 0, now } : undefined
    if (theirs.some((x) => x.edit === null) || (puts && spread(edits, from[0].pid!, step))) return undefined
    // (the step's part after a page break is in this one only when they took out the break, and made none)
    if (!cur || (this.isPart(pas[0]) !== !!e.part && !(Math.min(...longer) < 0 && Math.max(...longer) <= 0)) || !this.holds(e, from[0], to[0])) return undefined
    const r = rebaseRuns(cur.runs as RRun[], from[0].runs as RRun[], to[0].runs as RRun[])
    if (!r) return undefined
    return this.write(e, pas, r.runs, r.at)
  }

  /** what `cur` is with the text the step `e` typed, when all is as it was before that: the place is the one it had */
  private asMade({ own }: Entry, cur: Paragraph): { runs: RRun[]; at: number } | undefined {
    if (!own?.keep || own.before.length !== 1 || own.after.length !== 1 || own.before[0].pid !== cur.pid || runsText(own.before[0].runs as RRun[]) !== runsText(cur.runs as RRun[])) return undefined
    const [at, tail] = own.keep
    const put = own.after[0].runs as RRun[]
    const end = plen(put) - tail
    if (end <= at || at + tail !== plen(cur.runs as RRun[])) return undefined
    const [left, right] = splitRuns(cur.runs as RRun[], at)
    return { runs: normalize([...left, ...splitRuns(splitRuns(put, end)[0], at)[1], ...right]), at: end }
  }

  /** an undo or redo of `e` that makes the paragraph at `pas` hold `runs`: the entry for the other stack */
  private write(e: Entry, pas: string[], runs: RRun[], o: number): Entry {
    const cur = this.para(pas[0])!
    const at = { pa: pas[0], o }
    const sel = { a: at, f: at }
    this.replace(pas, [{ ...cur, runs: runs as Paragraph['runs'], edited: true }], sel, { history: false, label: 'undo', want: true, keep: overAll(e), step: e.made })
    return { ...e, own: ownOf(e), pas, before: [this.para(pas[0])!], after: [cur], selBefore: sel, selAfter: sel, at: ++this.tick, keep: overAll(e) }
  }

  /** the same for an entry that joined or split paragraphs: see `mergeStep`; `changed`: a step here changed them since */
  private rebasedParas(e: Entry, where: string, from: Paragraph[], to: Paragraph[], changed = false): Entry | undefined {
    const since = e.at ?? 0
    if (since < this.untold) return undefined
    const theirs = this.since(e)
    // (changed here too since: theirs are not of what the step left)
    const later = (pids: number[]) => pids.some((pid) => (this.ownAt[this.going].get(pid) ?? 0) > since)
    const hit = (pids: number[]) => theirs.filter((x) => !x.edit && x.pids.some((pid) => pids.includes(pid)))
    // (what one of theirs did is not known: the step is made if all is as it left it, see `fits`)
    const all = [...from, ...to].map((p) => p.pid!)
    const unknown = changed || later(all) || hit(all).length > 0
    // (as it left it but for the look: that is what they gave it, or a step here did)
    const here = from.map((_, i) => this.para(shiftPa(where, i))!)
    const other = sameText(from, here) && relooked(from, here, [])
    const edits: Theirs[] = !unknown ? theirs.flatMap((x) => x.edit ?? []) : other ? [{ before: all.slice(0, from.length), base: from.map((p) => runsText(p.runs as RRun[])), next: here, cuts: [], look: true }] : []
    // (of a part after a page break: theirs are of the paragraph from its start)
    const head = from[0].pb && to[0]?.pb && e.part ? headOf(edits, from[0].pid!, e.part) : []
    const place = e.keep && head.reduce((n, p) => n + plen(p.runs as RRun[]) + 1, e.keep[0])
    let m = e.keep && mergeStep([...head, ...from], [...head, ...to], edits, [place!, e.keep[1]], e.made)
    // (it only puts back, and all may be as it left it, whoever typed it: there is one place for it then, see `fits`)
    if (!m && ((!head.length && level(edits)) || (from.length === 1 && below(edits, from[0].pid!, place!)))) {
      head.length = 0
      m = e.keep && mergeStep(from, to, [], e.keep, e.made)
      if (m?.edit?.cuts.some(([, del]) => del)) return undefined
    }
    if (!m) return undefined
    const known = !unknown && theirs.every((x) => !x.edit || m!.theirs.has(x.edit))
    if (!m.edit) {
      // (they did all of it: there is nothing to take back of it either)
      if (known) this.carry(e, m.theirs)
      return undefined
    }
    const { before, base, cuts } = m.edit
    const moved = m.moved || head.length > 0
    const pids = [...from, ...m.edit.next].map((p) => p.pid!).concat(before)
    if ((!unknown && later(pids)) || hit(pids).some((x) => x.edit === null || !unknown)) return undefined
    // (the same text, but it may be another's by now, see `holds`: they took some out and typed it anew; a paragraph is not)
    const gone = base.join(SEP)
    const taken = cuts.some(([at, del]) => gone.slice(at, at + del).replaceAll(SEP, ''))
    if (unknown && taken) {
      const did = theirs.filter((x) => x.pids.some((pid) => pids.includes(pid))).flatMap((x) => x.edit ?? [])
      if (hit(pids).length || wrote(did) || from.some((p) => this.lostSince(p.pid, since))) return undefined
    }
    // (one it brings back is there already: a collaborator's edit brought it back)
    if (this.standing(m.edit.next.filter((p) => !before.includes(p.pid!))).size) return undefined
    // (theirs are of all the parts of a paragraph a page break cuts, when they are of that one)
    const part = !!e.part && !head.length && before[0] === from[0].pid
    const pa = moved && !part ? this.locate(before[0])[0]?.pa : where
    const whole = moved && !(before.length === from.length && before.every((pid, i) => pid === from[i].pid))
    if (pa === undefined || (whole && this.para(shiftPa(pa, before.length))?.pid === before[before.length - 1])) return undefined
    const at = before.map((_, i) => shiftPa(pa, i))
    const cur = at.map((x) => this.para(x))
    // (what was a part after a page break is a paragraph of its own by now, or the other way round)
    const parts = (moved ? before : from.map((p) => p.pid)).map((pid, i, all) => (i ? pid === all[i - 1] : moved ? part : !!e.part))
    if (at.some((x, i) => !cur[i] || this.isPart(x) !== parts[i]) || this.isPart(at[0], m.edit.next[0].pid) !== parts[0]) return undefined
    let edit: ParaEdit | null | undefined = m.edit
    if (!fits(edit, cur)) {
      // (what it does not replace has the look it was given here since; or its text only, as what they put in was converted here)
      const same = (known && fits(edit, cur, true)) || (this.relookedSince(e, from, to) && cur.every((p, i) => p?.pid === before[i] && runsText(p.runs as RRun[]) === base[i]))
      edit = same ? mergeParas(edit, { before, base, next: cur as Paragraph[], cuts: [], look: true }, true) : undefined
      if (!edit || !fits(edit, cur.slice(before.indexOf(edit.before[0])).slice(0, edit.before.length))) return undefined
    }
    const first = before.indexOf(edit.before[0])
    const was = cur.slice(first, first + edit.before.length) as Paragraph[]
    const caret = { pa: shiftPa(pa, m.at.j), o: m.at.o }
    const sel = { a: caret, f: caret }
    if (known) this.carry(e, m.theirs)
    const [x, del] = edit.cuts[0]
    const keep: [number, number] | undefined = edit.cuts.length === 1 ? [x, edit.base.reduce((n, t) => n + t.length + 1, -1) - x - del] : undefined
    const pas = at.slice(first, first + was.length)
    this.replace(pas, edit.next, sel, { history: false, label: 'undo', want: true, keep, step: e.made })
    return { ...e, own: ownOf(e), pas, before: edit.next, after: was, selBefore: sel, selAfter: sel, at: ++this.tick, keep, ...((moved && !part) || first ? { part: undefined } : {}) }
  }

  /** the edits made now are an undo's or a redo's */
  private takes = false

  /** makes the edits of an undo or a redo */
  takingBack<T>(edits: () => T): T {
    const was = this.takes
    this.takes = true
    try {
      return edits()
    } finally {
      this.takes = was
    }
  }

  // the state published while an entry is applied comes before its move to the other stack: publish again after
  undo() {
    this.takingBack(() => this.undoStep())
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  redo() {
    this.takingBack(() => this.redoStep())
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  private undoStep() {
    this.going = 'undo'
    const top = this.history.pop()
    const e = top && this.resumed(top, 'after')
    if (!e) return top && this.stays(top)
    if (e.group) {
      // its parts, last first, each through the usual path
      for (const part of [...e.group].reverse()) {
        this.history.push(part)
        const n = this.future.length
        this.undoStep()
        if (this.future.length > n) this.future.pop()
      }
      this.future.push(e)
      for (const x of e.group) for (const at of [this.ownAt.undo, this.ownAt.redo]) this.changedHere([...x.before, ...x.after], at)
      return
    }
    this.carried = false
    this.undoOne(e)
    if (!this.carried) this.stays(e)
  }

  private undoOne(e: Entry) {
    if (e.style) this.restyle(e.style.id, e.style.undo)
    if (e.page) this.repage(e.page.undo)
    if (e.hf) this.rehf(e.hf.undo)
    if (e.blocks) this.readyBlocks(e, 'before')
    if (e.blocks) {
      const at = this.placeOf(e.blocks.after, e.blocks.bi)
      // the blocks were removed by a collaborator: nothing left to undo
      if (!at) return
      this.future.push(this.bringBlocks(e, 'before', at.bi, at.n))
      return
    }
    // a style on its own: no paragraph changed with it
    if (!e.pas.length) return this.styleOnly(e, this.future, e.selBefore)
    const at = this.whereNow(e.after, e.pas[0], e.part)
    if (at === undefined) return
    const pasAfter = e.after.map((_, i) => shiftPa(at, i))
    // a collaborator changed these paragraphs' structure meanwhile: drop the entry
    if (pasAfter.some((pa, i) => this.para(pa)?.pid !== e.after[i].pid)) return
    if ((this.editedSince(e, e.after) || this.shares(e) || !this.asLeft(e, pasAfter, e.after, e.before)) && !this.onlyLook(pasAfter, e.after, e.before)) {
      const back = this.rebased(e, pasAfter, e.after, e.before)
      if (back) this.future.push(back)
      return
    }
    if (this.didAlready(pasAfter, e.after, e.before)) return
    this.passBy(e, e.after, e.before)
    const done = this.bring(e, 'before', pasAfter.length ? pasAfter : [at])
    if (done) this.future.push(done)
  }

  private redoStep() {
    this.going = 'redo'
    const top = this.future.pop()
    const e = top && this.resumed(top, 'before')
    if (!e) return top && this.stays(top)
    if (e.group) {
      for (const part of e.group) {
        this.future.push(part)
        const n = this.history.length
        this.redoStep()
        if (this.history.length > n) this.history.pop()
      }
      this.history.push(e)
      for (const x of e.group) for (const at of [this.ownAt.undo, this.ownAt.redo]) this.changedHere([...x.before, ...x.after], at)
      return
    }
    this.carried = false
    this.redoOne(e)
    if (!this.carried) this.stays(e)
  }

  private redoOne(e: Entry) {
    if (e.style) this.restyle(e.style.id, e.style.redo)
    if (e.page) this.repage(e.page.redo)
    if (e.hf) this.rehf(e.hf.redo)
    if (e.blocks) this.readyBlocks(e, 'after')
    if (e.blocks) {
      const at = this.placeOf(e.blocks.before, e.blocks.bi)
      if (!at) return
      this.history.push(this.bringBlocks(e, 'after', at.bi, at.n))
      return
    }
    if (!e.pas.length) return this.styleOnly(e, this.history, e.selAfter)
    const at = this.whereNow(e.before, e.pas[0], e.part)
    if (at === undefined) return
    const pasNow = e.before.map((_, i) => shiftPa(at, i))
    if (pasNow.some((pa, i) => this.para(pa)?.pid !== e.before[i].pid)) return
    if ((this.editedSince(e, e.before) || this.shares(e) || !this.asLeft(e, pasNow, e.before, e.after)) && !this.onlyLook(pasNow, e.before, e.after)) {
      const again = this.rebased(e, pasNow, e.before, e.after)
      if (again) this.history.push({ ...again, before: again.after, after: again.before })
      return
    }
    if (this.didAlready(pasNow, e.before, e.after)) return
    this.passBy(e, e.before, e.after)
    const done = this.bring(e, 'after', pasNow)
    if (done) this.history.push(done)
  }

  /** undo / redo of an entry that only changed a style: it moves to the other stack, the toolbar follows */
  private styleOnly(e: Entry, to: Entry[], sel: Sel) {
    to.push(e)
    this.emitState(this.input.sel() ?? sel)
  }

  get canUndo() {
    return this.history.length > 0
  }
  get canRedo() {
    return this.future.length > 0
  }

  // ---------------------------------------------------------------- formatting

  pendingStyle(): Partial<RRun> | undefined {
    return this.pend ? ({ s: this.pend.s, d: this.pend.d } as Partial<RRun>) : undefined
  }

  clearPending() {
    this.pend = null
  }

  private selectedParas(sel: Sel): { pas: string[]; s: { pa: string; o: number }; e: { pa: string; o: number } } | null {
    const [s, e] = ordered(this, sel)
    const pas = s.pa === e.pa ? (this.para(s.pa) ? [s.pa] : null) : this.span(s.pa, e.pa)
    return pas ? { pas, s, e } : null
  }

  format(s: Partial<RunStyle>, d: RunSet, opts: { want?: boolean } = {}) {
    const sel = this.input.sel()
    if (!sel) return
    if (collapsed(sel)) {
      this.pend = { s: { ...(this.pend?.s ?? {}), ...s }, d: { ...(this.pend?.d ?? {}), ...d }, at: sel.a }
      this.input.restore(sel)
      this.emitState(sel)
      return
    }
    const r = this.selectedParas(sel)
    if (!r) return
    const next = r.pas.map((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      return this.withRuns(p, formatRange(p.runs as RRun[], a, b, s, d))
    })
    this.replace(r.pas, next, sel, { label: 'format', want: opts.want })
  }

  toggle(key: 'b' | 'i' | 'u' | 'strike') {
    const st = this.state()
    const on = !(st && st[key])
    if (key === 'u') this.format({ u: on ? 'single' : 'none' }, { u: on ? 'single' : 'none' })
    else this.format({ [key]: on }, { [key]: on })
  }

  setFont(name: string) {
    this.format({ font: cssFont(name) }, { font: name })
  }

  setSize(sz: number) {
    this.format({ sz }, { sz })
  }

  setColor(c: string | null) {
    this.format({ color: c ?? undefined }, { color: c })
  }

  setHighlight(c: string | null) {
    this.format({ hl: c ?? undefined, shd: undefined }, { hl: c })
  }

  clearFormat() {
    this.format({ b: false, i: false, u: 'none', strike: false, hl: undefined, shd: undefined }, { b: false, i: false, u: 'none', strike: false, color: null, hl: null, va: null }, { want: true })
  }

  setPara(patch: ParaDirty, optimistic: Partial<ParaStyle> = {}, sel = this.input.sel()) {
    if (!sel) return
    const r = this.selectedParas(sel)
    if (!r) return
    const next = r.pas.map((pa) => {
      const p = this.para(pa)!
      const pd = { ...(patch.style !== undefined ? restyled(p, patch.style) : p.pd), ...patch }
      return { ...p, pd, ps: { ...p.ps, ...optimistic }, edited: true, sid: patch.style ?? p.sid }
    })
    this.replace(r.pas, next, sel, { label: 'para', want: true })
  }

  /** Host API setter; the built-in toolbar retains toggleList. */
  setList(kind: 'bullet' | 'number' | null) {
    const sel = this.input.sel()
    const r = sel && this.selectedParas(sel)
    if (!r || r.pas.every((pa) => {
      const p = this.para(pa)
      return (p?.pd?.list ?? p?.lst ?? 'none') === (kind ?? 'none')
    })) return
    this.setPara({ list: kind ?? 'none', ilvl: kind ? 0 : undefined }, {}, sel)
  }

  toggleList(kind: 'bullet' | 'number') {
    const sel = this.input.sel()
    if (!sel) return
    const r = this.selectedParas(sel)
    if (!r) return
    const all = r.pas.every((pa) => listOf(this.para(pa)) === kind)
    this.setPara({ list: all ? 'none' : kind, ilvl: all ? undefined : 0 }, {}, sel)
  }

  indent(dir: 1 | -1, sel = this.input.sel()) {
    if (!sel) return
    const r = this.selectedParas(sel)
    if (!r) return
    const next = r.pas.map((pa) => {
      const p = this.para(pa)!
      const pd: ParaDirty = { ...(p.pd ?? {}) }
      if (listOf(p)) pd.ilvl = Math.max(0, Math.min(8, levelOf(p) + dir))
      else pd.indL = Math.max(0, (p.ps.indL ?? 0) + dir * 36)
      return { ...p, pd, ps: listOf(p) ? p.ps : { ...p.ps, indL: pd.indL }, edited: true }
    })
    this.replace(r.pas, next, sel, { label: 'para', want: true })
  }

  /**
   * The caret was moved while the view was yet to draw an edit (or the worker's answer to one): once drawn, the caret
   * goes to where it was moved, not back to where the edit left it. null: a select-all, put back by `repair`.
   */
  moved(sel: Sel | null) {
    if (!this.pendSel) return
    this.pendingSel = sel
    this.pendingNoRefocus = false
  }

  /** Moves the caret (or selection); when that place is not drawn, the view goes there. */
  private moveTo(sel: Sel) {
    if (this.input.restore(sel)) return this.moved(sel)
    this.pendingSel = sel
    this.pendingNoRefocus = false
    this.changed()
  }

  tab(sel: Sel, shift: boolean): boolean {
    if (sel.f.pa.includes('.')) {
      // move between table cells (Tab on the last cell adds a row)
      const [bi, ri, ci] = sel.f.pa.split('.').map(Number)
      const t = this.st.blocks[bi] as Table
      const cells = t.rows.flatMap((r, i) => r.cells.map((_, j) => [i, j] as [number, number]))
      // the first paragraph of a cell that takes text (a cell may start with a table, or hold nothing to type in)
      const target = ([i, j]: [number, number]) => t.rows[i].cells[j].blocks.map((_, b) => `${bi}.${i}.${j}.${b}`).find((pa) => this.para(pa))
      const step = shift ? -1 : 1
      let k = cells.findIndex(([i, j]) => i === ri && j === ci) + step
      if (k >= cells.length) {
        this.tableOp('rowBelow')
        return true
      }
      while (cells[k] && !target(cells[k])) k += step
      // (none of the cells after this one takes text: the caret stays)
      if (k >= cells.length) return true
      // (Shift+Tab in the first cell selects its text)
      const pa = target(cells[k] ?? [ri, ci])
      const p = pa && this.para(pa)
      if (p) this.moveTo({ a: { pa, o: 0 }, f: { pa, o: plen(p.runs as RRun[]) } })
      return true
    }
    const p = this.para(sel.a.pa)
    if (!listOf(p)) return false
    this.indent(shift ? -1 : 1, sel)
    return true
  }

  backspaceAtStart(pa: string, p: Paragraph): boolean {
    if (!listOf(p)) return false
    this.setPara({ list: 'none' }, {}, { a: { pa, o: 0 }, f: { pa, o: 0 } })
    return true
  }

  /** Enter in an empty list item goes one level out, and at the first level ends the list (Word, Docs) */
  enterAtEmpty(pa: string, p: Paragraph): boolean {
    if (!listOf(p)) return false
    const at = { a: { pa, o: 0 }, f: { pa, o: 0 } }
    if (levelOf(p) > 0) this.indent(-1, at)
    else this.setPara({ list: 'none' }, {}, at)
    return true
  }

  /** a code block is one paragraph: its lines are line breaks */
  keepsLines(p: Paragraph): boolean {
    return p.code !== undefined
  }

  /** Enter on the empty last line of a code block: that line goes, a paragraph of the default style follows the block */
  leaveLines(pa: string, p: Paragraph): boolean {
    const len = plen(p.runs as RRun[])
    const [a, b] = this.split(p, deleteRange(p.runs as RRun[], len - 1, len), [], true)
    const out: Paragraph = { ...b, pd: { ...(b.pd ?? {}), style: '' }, sid: undefined, caret: undefined }
    delete out.code
    const next = shiftPa(pa, 1)
    this.replace([pa], [a, out], { a: { pa: next, o: 0 }, f: { pa: next, o: 0 } }, { label: 'enter' })
    return true
  }

  /** ArrowRight after the last character of a table leaves it, as ArrowDown does */
  arrow(sel: Sel, dir: 1 | -1): boolean {
    if (dir !== 1 || !sel.a.pa.includes('.')) return false
    const [bi, ri, ci, pi] = path(sel.a.pa)
    const t = this.st.blocks[bi]
    const p = this.para(sel.a.pa)
    if (t?.t !== 'tbl' || !p || sel.a.o < plen(p.runs as RRun[]) || ri !== t.rows.length - 1) return false
    const row = t.rows[ri]
    if (ci !== row.cells.length - 1 || pi !== row.cells[ci].blocks.length - 1) return false
    const after = String(bi + 1)
    if (!this.para(after)) return false
    this.moveTo({ a: { pa: after, o: 0 }, f: { pa: after, o: 0 } })
    return true
  }

  /**
   * Copy / cut of text: the clipboard gets the paragraphs as the model has them (list items, headings, runs), not the
   * page's DOM (which holds the list markers as text and the colors as computed). TeX formulas go as MathML holding
   * their TeX (pasted back as formulas) and as their source in the plain text. Pictures and ranges across a table are
   * left to the browser.
   */
  copy(sel: Sel, data: DataTransfer, cut: boolean): boolean {
    const [s, e] = ordered(this, sel)
    const pas = s.pa === e.pa ? (this.para(s.pa) ? [s.pa] : null) : this.span(s.pa, e.pa)
    if (!pas) return false
    const parts = pas.map((pa, i) => {
      const p = this.para(pa)!
      return { ...p, runs: sliceRunsOf(p, i === 0 ? s.o : 0, i === pas.length - 1 ? e.o : plen(p.runs as RRun[])) }
    })
    if (parts.some((p) => p.runs.some((r) => r.t !== 'text' && !(r.t === 'ref' && r.math)))) return false
    data.setData('text/html', docxBodyHtml(parts))
    data.setData('text/plain', docxToText(parts).replace(/\n$/, ''))
    if (cut) opDelete(this, sel)
    return true
  }

  // ---------------------------------------------------------------- blocks (tables)

  /** content width (pt) of the page, for sizing new tables / images */
  contentW = 468
  /** document default font (CSS) / size, shown when a run inherits them */
  defaultFont?: string
  defaultSz?: number

  private prevParaPid(bi: number): number | undefined {
    for (let i = bi - 1; i >= 0; i--) {
      const b = this.st.blocks[i]
      if (b.t === 'p' && b.pid !== undefined) return b.pid
    }
    return undefined
  }

  /**
   * Where the worker puts the `count` blocks at `bi` it has not got (see `BlockPlace`): a table new to the file, one of
   * the file brought back (the paragraphs around its old place may have been joined and split since, or be new),
   * paragraphs between two tables. Never after the paragraph before a table they follow: the file would have them before
   * that table (two tables pasted together were saved the other way round; one pasted after a table of the file, before it).
   */
  private placeAt(bi: number, count = 1): BlockPlace {
    const { blocks } = this.st
    // (a section break is part of the paragraph before it, and so are several, of paragraphs that are gone)
    let prev = bi - 1
    let next = bi + count
    while (blocks[prev]?.t === 'sect') prev--
    while (blocks[next]?.t === 'sect') next++
    const id = (b: Block | undefined) => (b?.t === 'p' ? b.pid : b?.t === 'tbl' ? (b.item !== undefined ? fileTable(b.item) : b.tid) : undefined)
    return { anchor: id(blocks[prev]), before: id(blocks[next]), near: this.prevParaPid(bi) }
  }

  /** writes the table at `bi` whole; `want`: paragraphs of it whose style or list changed (as sendParas) */
  private commitTable(bi: number, want: number[] = []) {
    const t = this.st.blocks[bi] as Table
    if (t?.t !== 'tbl' || t.tid === undefined) return
    const spec = tableSpec(t)
    const pids = spec.rows.flatMap((r) => r.cells.flatMap((c) => c.paras.map((p) => p.pid)))
    const convert = pids.filter((pid) => want.includes(pid) || this.stale.has(pid))
    this.send('docx.table', { tid: t.tid, item: t.item, ...this.placeAt(bi), spec, want: convert }, pids, convert)
  }

  /** what the next change of top-level blocks moves from one paragraph to another (told by who makes it, see `Moved`) */
  private moving?: Moved

  /** … the text of `from` cut at `at`, and what is made of it: paragraphs and their text */
  private movesText(from: Paragraph[], to: [pid: number, text: string][], at: number) {
    const cut = textDiff(linesOf(from), to.map(([, text]) => text).join('\n'))
    this.moving = { from: [...new Set(from.map((p) => p.pid!))], to: to.map(([pid]) => pid), slack: (cut?.at ?? at) - at }
  }

  /**
   * About to undo (`side` before) or redo an entry of blocks. What the cells of its tables hold is not of the entry: the
   * paragraphs in them stay as they are now, edited since maybe. The other side of the entry has the tables as they are
   * now, to go back to.
   */
  private readyBlocks(e: Entry, side: 'before' | 'after') {
    const other = side === 'before' ? 'after' : 'before'
    const { [side]: list, [other]: from } = e.blocks!
    this.moving = e.moved && (side === 'after' ? e.moved : { ...e.moved, from: e.moved.to, to: e.moved.from })
    const same = (b: Block) => (x: Block): x is Table => x.t === 'tbl' && sameBlock(x, b)
    const now = from.map((b) => (b.t === 'tbl' && this.st.blocks.find(same(b))) || b)
    const put = list.map((b) => {
      const [was, cur] = [from.find(same(b)), now.find(same(b))]
      return b.t === 'tbl' && was && cur ? keepCells(b, cur, new Set([...pidsIn(b), ...pidsIn(was)]), undefined, mergedInto(was, b)) : b
    })
    e.blocks = { bi: e.blocks!.bi, before: put, after: put, [other]: now }
  }

  /** Replaces top-level blocks (table insert/delete/restructure) with history + write-back. */
  /** `want`: the paragraphs brought in are converted again (what a collaborator's op brings is shown as this copy has it) */
  replaceBlocks(bi: number, count: number, next: Block[], sel: Sel | null, history = true, want = false) {
    // (undo of a deletion near the end, where a collaborator took blocks away since: at the end)
    bi = Math.min(bi, this.st.blocks.length)
    const before = this.st.blocks.slice(bi, bi + count)
    this.st.blocks.splice(bi, count, ...next)
    next.forEach((b, i) => this.estimate(before[i] ?? before[0], b))
    if (bi < this.st.frontier) this.st.frontier = Math.max(0, this.st.frontier + next.length - count)
    // (as `replace`: a paste that brought a table into a paragraph a page break cuts left the break's part after the
    // paste's last line with the id of the first, the paragraph in two pieces, and the break out of the file)
    const moved = this.followParts(this.st.blocks, bi + next.length, before[before.length - 1], next[next.length - 1])
    // what the change wrote: its blocks, and those parts (the history keeps its blocks alone: undone, the parts follow back)
    const was = moved.length ? [...before, ...moved.map((m) => m[0])] : before
    const now = moved.length ? [...next, ...moved.map((m) => m[1])] : next
    const key = (b: Block) => (b.t === 'tbl' ? `t${b.tid ?? 'i' + b.item}` : b.t === 'p' ? `p${b.pid}` : '')
    const nextKeys = new Set(now.map(key))
    const beforeKeys = new Set(was.map(key))
    // paragraphs that appear / disappear
    const anchorP = [...was, ...now].find((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && beforeKeys.has(key(b)) && nextKeys.has(key(b)))
    const added = now.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && !beforeKeys.has(key(b)))
    const removed = was.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && !nextKeys.has(key(b)))
    // (paragraphs new here are converted, as an edit's are: see `commit`)
    const convert = want || added.length > 0
    const hadPids = new Set(was.flatMap((b) => (b.t === 'p' ? (b.pid !== undefined ? [b.pid] : []) : pidsIn(b))))
    // paragraphs kept but replaced by another version (undo, collaborators) must reach the worker too
    const beforeObj = new Map(was.map((b) => [key(b), b]))
    const changed = now.some((b) => b.t === 'p' && b.pid !== undefined && beforeObj.has(key(b)) && beforeObj.get(key(b)) !== b)
    if (anchorP && (added.length || removed.length || changed)) {
      // (a paragraph a page break cuts is written whole: all its parts, as they stand now)
      const pids = [...new Set(now.flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : [])))]
      const specs = pids.map((pid) => paraSpec(this.partsOf(this.st.blocks, pid, this.st.blocks.findIndex((b) => b.t === 'p' && b.pid === pid))))
      this.sendParas(anchorP.pid!, specs, removed.map((p) => p.pid!), convert)
    } else if (!anchorP && (added.length || removed.length)) {
      // no paragraph of the range stays (a table and the empty paragraph after it, taken away or brought back by a
      // collaborator's edit or the undo of it): those going are taken out on their own, those coming are written after
      // the paragraph right before the range, else before the one right after it, else next to the table there (see
      // `placeAt`). The tables of the range that are new to the file are written next, each next to a block that has its place.
      // (a paragraph a page break cuts is several blocks of one pid: one paragraph to the worker, all its parts in one)
      const gone = [...new Set(removed.map((p) => p.pid!))]
      if (gone.length) this.sendParas(gone[0], [], gone.slice(1))
      if (added.length) {
        const at = (i: number) => {
          const b = this.st.blocks[i]
          return b?.t === 'p' && b.pid !== undefined ? this.partsOf(this.st.blocks, b.pid, i) : null
        }
        const specs = [...new Set(added.map((p) => p.pid!))].map((pid) => paraSpec(added.filter((p) => p.pid === pid)))
        const prev = at(bi - 1)
        const after = prev ? null : at(bi + now.length)
        if (prev) this.sendParas(prev[0].pid!, [paraSpec(prev), ...specs], [], convert)
        else if (after) this.sendParas(after[0].pid!, [...specs, paraSpec(after)], [], convert)
        else this.sendParas(specs[0].from, specs, [], convert, this.placeAt(bi, now.length))
      }
    }
    for (const b of before) if (b.t === 'tbl' && !nextKeys.has(key(b)) && (b.tid !== undefined || b.item !== undefined)) this.send('docx.table', { tid: b.tid ?? -1, item: b.item, spec: null }, [], [])
    next.forEach((b, i) => {
      if (b.t !== 'tbl') return
      // an original table coming back (undo of its deletion) is regenerated from the model like a new one
      if (b.tid === undefined && !beforeKeys.has(key(b))) this.st.blocks[bi + i] = { ...b, tid: this.nextPid++ }
      // (the paragraphs new here, in a table new or not, are converted, see `commit`)
      const cells = pidsIn(this.st.blocks[bi + i])
      this.commitTable(bi + i, want || !beforeKeys.has(key(b)) ? cells : cells.filter((pid) => !hadPids.has(pid)))
    })
    const moving = this.moving
    this.moving = undefined
    this.onCommit?.({ kind: 'blocks', bi, before: was, next: now, moved: moving })
    if (!history) this.catchUp()
    if (history) {
      const s = sel ?? this.input.lastSel ?? { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
      this.history.push({ pas: [], before: [], after: [], blocks: { bi, before, after: next }, selBefore: this.input.lastSel ?? s, selAfter: s, label: 'table', t: Date.now(), made: ++this.tick })
      this.future = []
      this.forget()
      this.history[this.history.length - 1].moved = moving
    }
    if (sel) this.pendingSel = sel
    this.onDirty?.()
    this.changed()
  }

  private emptyPara(tpl: Paragraph): Paragraph {
    return {
      t: 'p', ps: { ...tpl.ps, indFirst: undefined, indL: undefined }, runs: [], markSz: tpl.markSz, markFont: tpl.markFont,
      pid: this.nextPid++, from: tpl.from ?? tpl.pid, orig: [], edited: true, keepSect: false, pd: { style: '', list: 'none', pageBreak: false }, sid: undefined,
    }
  }

  insertTable(rowsN: number, colsN: number) {
    const sel = this.input.sel()
    let bi = sel ? Number(sel.f.pa.split('.')[0]) : -1
    // (after the paragraph, all of it: a page break cuts some into parts, which the file writes as one paragraph)
    while (bi >= 0 && this.st.blocks[bi]?.t === 'p' && (this.st.blocks[bi + 1] as Paragraph | undefined)?.t === 'p' && (this.st.blocks[bi + 1] as Paragraph).pid === (this.st.blocks[bi] as Paragraph).pid) bi++
    const p = this.st.blocks[bi]
    if (!sel || sel.f.pa.includes('.') || p?.t !== 'p' || p.pid === undefined) return
    const t: Table = { ...newTable(rowsN, colsN, this.contentW, () => this.emptyPara(p)), tid: this.nextPid++ }
    const after: Block[] = [p, t]
    const nextBlock = this.st.blocks[bi + 1]
    if (!nextBlock || nextBlock.t !== 'p') after.push(this.emptyPara(p))
    this.replaceBlocks(bi, 1, after, { a: { pa: `${bi + 1}.0.0.0`, o: 0 }, f: { pa: `${bi + 1}.0.0.0`, o: 0 } })
  }

  /** Structural table edit at the caret's cell. */
  tableOp(kind: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol' | 'delTable') {
    const sel = this.input.sel()
    if (!sel || !sel.f.pa.includes('.')) return
    const [bi, ri, ci] = sel.f.pa.split('.').map(Number)
    const t = this.st.blocks[bi] as Table
    if (t?.t !== 'tbl') return
    const g = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    const mk = (tpl: { blocks: Block[] }) => {
      const p = tpl.blocks.find((b): b is Paragraph => b.t === 'p') ?? (this.st.blocks.find((b) => b.t === 'p' && b.pid !== undefined) as Paragraph)
      // (what the template cell's paragraph changes of the one it was made from comes along: a cell of a table made in a
      // heading has the heading's paragraph properties, and its own style taken off; without it, the new cell was a heading;
      // not a page break before it)
      return { ...this.emptyPara(p), pd: { ...p.pd, pageBreak: false }, ps: p.ps, sid: p.sid }
    }
    let next: Table | null = t
    let caret = `${bi}.${ri}.${ci}.0`
    switch (kind) {
      case 'rowAbove':
        next = insertRow(t, ri, false, mk)
        caret = `${bi}.${ri}.0.0`
        break
      case 'rowBelow':
        next = insertRow(t, ri, true, mk)
        caret = `${bi}.${ri + 1}.0.0`
        break
      case 'colLeft':
        next = insertCol(t, g, false, mk)
        break
      case 'colRight':
        next = insertCol(t, g, true, mk)
        caret = `${bi}.${ri}.${ci + 1}.0`
        break
      case 'delRow':
        next = deleteRow(t, ri)
        if (next) {
          const r = Math.min(ri, next.rows.length - 1)
          // (a row merged cells cover whole has no cell of its own: the one over it)
          const over = next.rows[r].cells.length ? undefined : gridOf(next).at(r, 0)
          caret = `${bi}.${over?.ri ?? r}.${over?.ci ?? 0}.0`
        }
        break
      case 'delCol': {
        next = deleteCol(t, g)
        // the cell before it in the row, else the one after; none: the row went with its last cell, a merged cell that
        // covered it. Found by what it holds: rows that went moved it up
        const row = t.rows[ri]?.cells ?? []
        const { at } = gridOf(t)
        const to = row[ci - 1] ?? (row[ci]?.colSpan > 1 ? row[ci] : (row[ci + 1] ?? at(ri, g - 1)?.cell ?? at(ri, g + 1)?.cell))
        const now = next && gridOf(next).cells.find((c) => c.cell.blocks === to?.blocks)
        caret = `${bi}.${now?.ri ?? 0}.${now?.ci ?? 0}.0`
        break
      }
      case 'delTable':
        next = null
        break
    }
    if (!next) {
      const after = this.st.blocks[bi + 1]
      this.replaceBlocks(bi, 1, [], after?.t === 'p' ? { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } } : null)
      return
    }
    next = { ...next, tid: t.tid ?? this.nextPid++ }
    // (a cell may start with a table: in its first paragraph)
    const [, r, c] = caret.split('.').map(Number)
    const first = next.rows[r]?.cells[c]?.blocks.findIndex((b) => b.t === 'p') ?? 0
    if (first > 0) caret = `${bi}.${r}.${c}.${first}`
    this.replaceBlocks(bi, 1, [next], { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } })
  }

  /** The cells the selection covers (a caret in a cell: that cell), grown to whole merged cells. */
  cellRange(sel: Sel | null = this.input.sel()): { bi: number; t: Table; rect: CellRect; cells: number } | null {
    if (!sel) return null
    const a = path(sel.a.pa)
    const f = path(sel.f.pa)
    if (a.length < 4 || f.length < 4 || a[0] !== f[0]) return null
    const t = this.st.blocks[a[0]]
    if (t?.t !== 'tbl') return null
    const rect = rectOf(t, [a[1], a[2]], [f[1], f[2]])
    return rect ? { bi: a[0], t, rect, cells: cellsIn(t, rect).length } : null
  }

  /** replaces the table of a cell range, caret in the range's top-left cell */
  private putTable(bi: number, t: Table, next: Table, r0: number, g0: number) {
    const gc = gridOf(next).at(r0, g0)
    const caret = `${bi}.${gc?.ri ?? r0}.${gc?.ci ?? 0}.0`
    this.replaceBlocks(bi, 1, [{ ...next, tid: t.tid ?? this.nextPid++ }], { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } })
  }

  /** Merges the selected cells, or splits the merged cell at the caret. */
  mergeCells(): boolean {
    const r = this.cellRange()
    if (!r) return false
    const next = mergeCells(r.t, r.rect)
    if (!next) return false
    this.putTable(r.bi, r.t, next, r.rect.r0, r.rect.g0)
    return true
  }

  unmergeCell(): boolean {
    const sel = this.input.sel()
    if (!sel || !sel.f.pa.includes('.')) return false
    const [bi, ri, ci] = path(sel.f.pa)
    const t = this.st.blocks[bi]
    if (t?.t !== 'tbl') return false
    const g = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    const next = unmergeCell(t, ri, ci, (tpl) => {
      const p = tpl.blocks.find((b): b is Paragraph => b.t === 'p') ?? (this.st.blocks.find((b) => b.t === 'p' && b.pid !== undefined) as Paragraph)
      return { ...this.emptyPara(p), pd: { pageBreak: false }, ps: p.ps, sid: p.sid }
    })
    if (!next) return false
    this.putTable(bi, t, next, ri, g)
    return true
  }

  /** Borders of the selected cells; `css` is the line drawn ('0.5pt solid #000000'). */
  setCellBorders(preset: BorderPreset, css = '0.5pt solid #000000') {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, setBorders(r.t, r.rect, preset, css), r.rect.r0, r.rect.g0)
  }

  /** Fill of the selected cells (null: no fill). */
  setCellShade(color: string | null) {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, patchCells(r.t, r.rect, (c) => ({ ...c, shd: color ?? undefined, set: { ...c.set, shd: true } })), r.rect.r0, r.rect.g0)
  }

  setCellVAlign(v: 'top' | 'middle' | 'bottom') {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, patchCells(r.t, r.rect, (c) => ({ ...c, vAlign: v === 'top' ? undefined : v, set: { ...c.set, vAlign: true } })), r.rect.r0, r.rect.g0)
  }

  /** Makes the selected columns (one cell selected: every column) the same width. */
  distributeColumns() {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, distributeCols(r.t, r.cells > 1 ? r.rect : undefined), r.rect.r0, r.rect.g0)
  }

  /** Column widths of a table (pt), e.g. after dragging a column edge. */
  setColumnWidths(bi: number, cols: number[]) {
    const t = this.st.blocks[bi]
    if (t?.t !== 'tbl' || cols.length !== t.cols.length || cols.some((w) => !(w > 0))) return
    this.replaceBlocks(bi, 1, [{ ...t, cols: cols.map((w) => +w.toFixed(2)), tid: t.tid ?? this.nextPid++ }], this.input.lastSel)
  }

  // ---------------------------------------------------------------- inserts

  async insertImages(files: Blob[], at?: Sel) {
    const sel = at ?? this.input.sel()
    if (!sel) return
    const runs: Inline[] = []
    for (const f of files) {
      const ext = (f.type.split('/')[1] ?? 'png').replace('svg+xml', 'svg').replace('jpeg', 'jpg')
      const { rid, path } = await this.client.call('docx.image', await f.arrayBuffer(), ext)
      const dims = await imageSize(f)
      const scale = Math.min(1, this.contentW / Math.max(1, dims.w * 0.75))
      runs.push({ t: 'img', target: path, w: +(dims.w * 0.75 * scale).toFixed(1), h: +(dims.h * 0.75 * scale).toFixed(1), rid })
    }
    opInsertRuns(this, sel, [runs as RRun[]], { label: 'image' })
  }

  /** `at`: the selection the link is for (the dialog takes the focus, and the page's selection may not be known by then) */
  async setLink(url: string | null, at: Sel | null = this.input.sel()) {
    let sel = at
    if (!sel) return
    // a caret inside a link: the whole link is meant (Remove, a new address), the caret stays where it is
    const caret = sel
    const inLink = collapsed(sel) ? linkSpan((this.para(sel.a.pa)?.runs ?? []) as RRun[], sel.a.o) : null
    if (inLink) sel = { a: { pa: sel.a.pa, o: inLink[0] }, f: { pa: sel.a.pa, o: inLink[1] } }
    if (!url) {
      this.patchRuns(sel, (r) => ({ ...r, href: undefined, lk: undefined }), caret)
      return
    }
    const href = /^[a-z][\w+.-]*:/i.test(url.trim()) || url.startsWith('#') ? url.trim() : 'https://' + url.trim()
    // (refused by the worker when following it could run code: javascript:, data:…)
    const lk = await this.client.call('docx.link', href)
    const style = { color: '#0563c1', u: 'single' }
    if (collapsed(sel) && !inLink) {
      opInsertRuns(this, sel, [[{ t: 'text', text: url, href, lk, s: { ...(runAt(this.para(sel.a.pa)?.runs as RRun[] ?? [], sel.a.o)?.s ?? {}), ...style }, d: style } as RRun]], { label: 'link' })
      return
    }
    this.patchRuns(sel, (r) => ({ ...r, href, lk, s: { ...(r.s ?? {}), ...style }, d: { ...(r.d ?? {}), ...style } }), caret)
  }

  /** applies `fn` to the text runs inside the selection; `caret`: the selection afterwards */
  private patchRuns(sel: Sel, fn: (r: RRun) => RRun, caret = sel) {
    const r = this.selectedParas(sel)
    if (!r) return
    const next = r.pas.map((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      const [left, rest] = splitRuns(p.runs as RRun[], a)
      const [mid, right] = splitRuns(rest, b - a)
      return this.withRuns(p, [...left, ...mid.map((x) => (x.t === 'text' ? fn(x) : x)), ...right])
    })
    this.replace(r.pas, next, caret, { label: 'format' })
  }

  insertPageBreak() {
    const sel = this.input.sel()
    if (!sel) return
    const p = this.para(sel.f.pa)
    if (!p || sel.f.pa.includes('.')) return
    const [l, r] = splitRuns(p.runs as RRun[], sel.f.o)
    const [a, b] = this.split(p, l, r, false)
    const b2 = { ...b, pb: true, pd: { ...(b.pd ?? {}), pageBreak: true } }
    this.replace([sel.f.pa], [a, b2], { a: { pa: shiftPa(sel.f.pa, 1), o: 0 }, f: { pa: shiftPa(sel.f.pa, 1), o: 0 } }, { label: 'pagebreak', want: true })
  }

  /** scales the selected image (factor) or fits it to the page width */
  resizeImage(f: number | 'fit') {
    const sel = this.input.sel()
    if (!sel) return
    const [s] = ordered(this, sel)
    this.patchObjects(sel, (x) => {
      if (x.t !== 'img') return x
      const k = f === 'fit' ? this.contentW / x.w : f
      return { ...x, w: +(x.w * k).toFixed(1), h: +(x.h * k).toFixed(1), resized: true }
    })
    this.pendingSel = { a: s, f: { ...s, o: s.o + 1 } }
  }

  private patchObjects(sel: Sel, fn: (x: Inline) => Inline) {
    const [s, e] = ordered(this, sel)
    const p = this.para(s.pa)
    if (!p || s.pa !== e.pa) return
    const [left, rest] = splitRuns(p.runs as RRun[], s.o)
    const [mid, right] = splitRuns(rest, e.o - s.o)
    this.replace([s.pa], [this.withRuns(p, [...left, ...(mid as Inline[]).map(fn), ...right] as RRun[])], sel, { label: 'image' })
  }

  pasteRich(sel: Sel, data: DataTransfer): boolean {
    // into a code block: the plain text, its lines kept in the block
    if (this.para(sel.a.pa)?.code !== undefined) return false
    const files = Array.from(data.files ?? []).filter((f) => f.type.startsWith('image/'))
    if (files.length) {
      void this.insertImages(files, sel)
      return true
    }
    const html = data.getData('text/html')
    if (!html) return false
    // tables are made at top level only: in a cell a pasted table is lines of text
    const inCell = sel.a.pa.includes('.') || sel.f.pa.includes('.')
    const items = htmlToParas(html, true, { tables: !inCell })
    if (!items.length) return false
    void this.pasteItems(sel, items).catch((e: Error) => console.error('[office-engine] paste failed', e))
    return true
  }

  /** links the document takes and pictures it stores, for every run of the pasted paragraphs (cells too) */
  private async resolvePasted(items: PastedPara[]) {
    const links = new Map<string, string | undefined>()
    const all: PastedPara[] = []
    const collect = (ps: PastedPara[]) =>
      ps.forEach((p) => {
        all.push(p)
        p.table?.forEach((row) => row.forEach((c) => collect(c.paras)))
      })
    collect(items)
    for (const p of all) {
      const runs: Inline[] = []
      for (const r of p.runs) {
        if (r.t === 'text' && r.href) {
          if (!links.has(r.href)) links.set(r.href, await this.client.call('docx.link', r.href).catch(() => undefined))
          // a link the document does not take is pasted as its text
          const lk = links.get(r.href)
          runs.push(lk ? { ...r, lk } : { ...r, href: undefined })
        } else if (r.t === 'img') {
          const blob = dataBlob(r.target)
          if (!blob) continue
          const ext = (blob.type.split('/')[1] ?? 'png').replace('svg+xml', 'svg').replace('jpeg', 'jpg')
          const { rid, path } = await this.client.call('docx.image', await blob.arrayBuffer(), ext)
          const dims = r.w && r.h ? { w: r.w / 0.75, h: r.h / 0.75 } : await imageSize(blob)
          const scale = Math.min(1, this.contentW / Math.max(1, dims.w * 0.75))
          runs.push({ ...r, target: path, rid, w: +(dims.w * 0.75 * scale).toFixed(1), h: +(dims.h * 0.75 * scale).toFixed(1) })
        } else runs.push(r)
      }
      p.runs = runs
    }
  }

  private async pasteItems(sel: Sel, items: PastedPara[]) {
    await this.resolvePasted(items)
    // a table needs the paragraph split where it goes: the selection is deleted first
    if (items.some((p) => p.table) && !collapsed(sel)) {
      const [s] = ordered(this, sel)
      opDelete(this, sel)
      sel = { a: s, f: s }
    }
    let at = sel
    for (let i = 0; i < items.length; ) {
      if (items[i].table) {
        const caret = this.pasteTable(at, items[i].table!)
        if (caret) at = caret
        i++
        continue
      }
      let j = i
      while (j < items.length && !items[j].table) j++
      this.pasteParas(at, items.slice(i, j))
      at = this.pendingSel ?? at
      i = j
    }
  }

  private pasteParas(sel: Sel, paras: PastedPara[]) {
    const lines = paras.map((p) => p.runs as RRun[])
    const headingOf = (p: PastedPara | undefined) => (p?.heading ? this.styles.find((s) => s.name.toLowerCase() === `heading ${p.heading}`)?.id : undefined)
    const into = this.para(ordered(this, sel)[0].pa)?.sid
    const props = paras.map((p, i) => {
      // a paragraph after a list item is split from it and would stay an item
      const leaves = !p.list && i > 0 && !!paras[i - 1].list
      const h = headingOf(p)
      // one after a heading is split from it too, and would be one: it has the style of the paragraph pasted into, unless
      // the heading's style says which one follows
      const over = h || i === 0 ? undefined : headingOf(paras[i - 1])
      if (!h && !p.list && !leaves && !over) return undefined
      return (q: Paragraph) => {
        const plain = over !== undefined && q.sid === over
        const pd: ParaDirty = h ? restyled(q, h) : plain ? { ...q.pd, style: into ?? '', pageBreak: false } : { ...q.pd }
        // (a heading after a heading is not the second half of it: its style says whether it starts a page)
        if (h && i > 0) pd.pageBreak = null
        if (p.list) {
          pd.list = p.list
          if (p.level) pd.ilvl = p.level
          else delete pd.ilvl
        } else if (leaves) pd.list = 'none'
        return { ...q, pd, sid: plain ? into : (h ?? q.sid), edited: true }
      }
    })
    opInsertRuns(this, sel, lines, { label: 'paste' }, props as unknown as ((p: RichParaLike) => RichParaLike)[])
  }

  /** a table in place of the paragraph at the caret (split there); the caret after it, or null when nothing was pasted */
  private pasteTable(sel: Sel, rows: PastedCell[][]): Sel | null {
    const [s] = ordered(this, sel)
    const bi = Number(s.pa)
    const p = this.para(s.pa)
    if (!rows.length || s.pa.includes('.') || !p || p.pid === undefined) return null
    const mk = () => this.emptyPara(p)
    const cellBlocks = (paras: PastedPara[]): Block[] =>
      paras
        .filter((q) => !q.table)
        .map((q) => ({ ...mk(), runs: q.runs, edited: true }))
    const t: Table = { ...tableFromRows(rows.map((r) => r.map((c) => ({ blocks: cellBlocks(c.paras), colSpan: c.colSpan, rowSpan: c.rowSpan }))), this.contentW, mk), tid: this.nextPid++ }
    const [l, r] = splitRuns(p.runs as RRun[], s.o)
    let next: Block[]
    let caret: string
    if (!plen(l) && this.prevParaPid(bi) !== undefined) {
      // the caret was at the start of the paragraph: the table goes before it
      next = [t, p]
      caret = String(bi + 1)
    } else {
      const [a, b] = this.split(p, l, r, false)
      this.movesText([p], [a, b].map((x) => [x.pid!, linesOf([x])]), s.o)
      next = [a, t, b]
      caret = String(bi + 2)
    }
    const to = { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } }
    this.replaceBlocks(bi, 1, next, to)
    return to
  }

  // ---------------------------------------------------------------- styles

  /** applies a built-in style (Title, Heading 1…), creating it in the document when missing */
  async applyCanon(kind: CanonStyle) {
    const sel = this.input.sel()
    if (!sel) return
    let id = this.styles.find((s) => s.canon === kind)?.id
    let caret: Sel | null = null
    if (!id) {
      id = await this.canonId(kind)
      // adding the style took a while: the user may have typed on
      caret = this.input.readSel()
    }
    if (!id) return
    this.setPara({ style: id }, {}, sel)
    // the style goes to the paragraphs picked; the caret stays where the typing took it
    if (caret) this.pendingSel = caret
  }

  /** id of a built-in style, added to the document when it lacks it; undefined when it could not be */
  private async canonId(kind: CanonStyle): Promise<string | undefined> {
    const have = this.styles.find((s) => s.canon === kind)?.id
    if (have) return have
    const r = await this.client.call('docx.style', kind)
    // a shared session answers nothing when the operation could not be applied
    if (!r) return undefined
    this.styled(r)
    return r.id || undefined
  }

  /** style call answers already taken in (a shared session hands the same answer to the caller and to its adapter) */
  private taken = new WeakSet<object>()
  /** counts the looks given to styles; style id → the count when it last got one */
  private styleGen = 0
  private changedAt = new Map<string, number>()
  /** paragraph → the count its look was computed at (absent: when the document was read) */
  private lookAt = new WeakMap<Paragraph, number>()
  private passing = false
  /**
   * paragraph → the number it shares with every object it became by being converted again (same content, the look of the
   * styles by then). Not which one took the place of which: the history puts an older one back, which is converted anew,
   * and they are all the same paragraph. An edit makes an object without one.
   */
  private version = new WeakMap<Paragraph, number>()
  private versions = 0

  /** a block that took new list numbers inside (see `withMarkers`) → the block it was before the first of them */
  private renumbered = new WeakMap<Block, Block>()

  /** the block `b` is but for the list numbers inside it: `b` itself, when nothing else made it */
  unnumbered(b: Block): Block {
    return this.renumbered.get(b) ?? b
  }

  /** `now` takes the place of `was`, whose content it has */
  private converted(was: Paragraph, now: Paragraph) {
    let v = this.version.get(was)
    if (v === undefined) this.version.set(was, (v = ++this.versions))
    this.version.set(now, v)
  }

  /** whether `now` is the block `was`, as it was put in the document: nobody edited it since (converted again, at most) */
  sameNow(was: Block, now: Block): boolean {
    if (was === now) return true
    if (was.t !== 'p' || now.t !== 'p') return false
    const v = this.version.get(was)
    return v !== undefined && v === this.version.get(now)
  }

  /** takes in the answer of a style call: the picker's list and, when styles look different now, what shows them */
  styled(res: { styles: StyleInfo[]; changed?: string[]; headers?: HeaderFooters }) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.styles = res.styles
    this.onStyles?.(res.styles)
    if (!res.changed?.length) return
    if (res.headers) this.onHeaders?.(res.headers)
    this.styleGen++
    for (const id of res.changed) this.changedAt.set(id, this.styleGen)
    this.onDirty?.()
    this.catchUp()
  }

  // ---------------------------------------------------------------- page setup

  /** the page setup changed (here or by a collaborator) */
  onPage?: (page: PageSetup) => void
  /** the page setup as last changed in this session (undefined: as in the file) */
  pageNow?: PageSetup

  paged(res: PageSetResult) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.pageNow = res.page
    this.onPage?.(res.page)
    this.onDirty?.()
  }

  /** Changes the page setup of the whole document (size, orientation, margins, columns); undoable. */
  async setPage(set: PageSet): Promise<PageSetResult | undefined> {
    if (!Object.keys(set).length) return
    const res = await this.client.call('docx.page', set)
    if (!res) return
    this.paged(res)
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'page', t: Date.now(), page: { undo: res.undo, redo: set } })
    this.future = []
    this.emitState(this.input.sel() ?? sel)
    return res
  }

  // ---------------------------------------------------------------- tracked changes

  /** edits are recorded as tracked changes ("suggesting") */
  tracking = false
  /** the name tracked changes made here are signed with */
  author: () => string = () => 'Me'
  onTracking?: (on: boolean) => void

  setTracking(on: boolean) {
    this.tracking = on
    this.onTracking?.(on)
    this.emitState(this.input.sel())
  }

  /** every editable paragraph, top level and in table cells, with its address */
  private allParas(): { pa: string; p: Paragraph }[] {
    const out: { pa: string; p: Paragraph }[] = []
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'p') {
        if (b.pid !== undefined && !b.ro) out.push({ pa: String(bi), p: b })
      } else if (b.t === 'tbl')
        b.rows.forEach((r, ri) =>
          r.cells.forEach((c, ci) => c.blocks.forEach((x, k) => x.t === 'p' && x.pid !== undefined && !x.ro && out.push({ pa: `${bi}.${ri}.${ci}.${k}`, p: x }))),
        )
    })
    return out
  }

  /** how many tracked changes the document holds (runs of inserted / deleted text) */
  changeCount(): number {
    return this.allParas().reduce((n, x) => n + changeSpans(x.p).length, 0)
  }

  /**
   * Accepts (or rejects) the tracked changes in the selection — the change at the caret when nothing is selected —
   * or all of them. Undoable.
   */
  review(accept: boolean, all = false): number {
    const label = accept ? 'accept' : 'reject'
    let done = 0
    if (all) {
      // one paragraph (or one run of neighbouring top-level paragraphs) at a time
      const hits = this.allParas().filter((x) => hasChanges(x.p))
      const groups: { pa: string; p: Paragraph }[][] = []
      for (const h of hits) {
        const g = groups[groups.length - 1]
        const last = g?.[g.length - 1]
        if (last && !last.pa.includes('.') && !h.pa.includes('.') && Number(h.pa) === Number(last.pa) + 1) g.push(h)
        else groups.push([h])
      }
      const h0 = this.history.length
      for (const g of groups) {
        const next = g.map(({ p }) => ({ ...p, runs: resolveRuns(p.runs, 0, plen(p.runs as RRun[]), accept), edited: true }))
        done += g.reduce((n, x) => n + changeSpans(x.p).length, 0)
        this.replace(
          g.map((x) => x.pa),
          next,
          { a: { pa: g[0].pa, o: 0 }, f: { pa: g[0].pa, o: 0 } },
          { label, want: true, remount: true },
        )
      }
      // one undo step for the whole command
      const parts = this.history.splice(Math.min(h0, this.history.length))
      if (parts.length) this.history.push(parts.length > 1 ? { ...parts[parts.length - 1], group: parts } : parts[0])
      return done
    }
    const sel = this.input.sel()
    if (!sel) return 0
    const [s, e] = ordered(this, sel)
    const pas = this.span(s.pa, e.pa)
    if (!pas) return 0
    const next = pas.map((pa, i) => {
      const p = this.para(pa)!
      let a = i === 0 ? s.o : 0
      let b = i === pas.length - 1 ? e.o : plen(p.runs as RRun[])
      if (pas.length === 1 && a === b) {
        // caret: the change it touches
        const span = changeSpans(p).find((x) => x.a <= a && a <= x.b && (x.a < a || a < x.b || x.b > x.a))
        if (!span) return p
        a = span.a
        b = span.b
      }
      done += changeSpans({ ...p, runs: sliceRunsOf(p, a, b) }).length
      return { ...p, runs: resolveRuns(p.runs, a, b, accept), edited: true }
    })
    if (!done) return 0
    this.replace(pas, next, { a: s, f: s }, { label, want: true, remount: true })
    return done
  }

  /** Selects the next (or previous) tracked change after the caret; false when there is none. */
  gotoChange(dir: 1 | -1): boolean {
    const all = this.allParas()
    const sel = this.input.sel()
    const [s, e] = sel ? ordered(this, sel) : [null, null]
    const here = (dir > 0 ? e : s) ?? { pa: dir > 0 ? '0' : String(this.st.blocks.length), o: 0 }
    const spans = all.flatMap((x) => changeSpans(x.p).map((c) => ({ pa: x.pa, ...c })))
    const after = (x: { pa: string; a: number; b: number }) => {
      const c = this.cmp(x.pa, here.pa)
      return dir > 0 ? c > 0 || (c === 0 && x.a >= here.o && !(s && x.pa === s.pa && x.a === s.o && e && x.b === e.o)) : c < 0 || (c === 0 && x.b <= here.o && !(s && x.pa === s.pa && x.a === s.o))
    }
    const hit = dir > 0 ? spans.find(after) : [...spans].reverse().find(after)
    if (!hit) return false
    const to = { a: { pa: hit.pa, o: hit.a }, f: { pa: hit.pa, o: hit.b } }
    this.pendingSel = to
    this.input.lastSel = to
    this.changed()
    this.emitState(to)
    return true
  }

  // ---------------------------------------------------------------- headers / footers

  /** the headers / footers changed (here or by a collaborator) */
  onHF?: (r: { headers: HeaderFooters; titlePg: boolean }) => void
  /** headers / footers as last changed in this session (undefined: as in the file) */
  hfNow?: { headers: HeaderFooters; titlePg: boolean }

  hfed(res: HFSetResult) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.hfNow = { headers: res.headers, titlePg: res.titlePg }
    this.onHF?.(this.hfNow)
    this.onDirty?.()
  }

  /** Changes the headers / footers (text, page numbers, different first page); undoable. */
  async setHeaderFooter(set: HFSet): Promise<HFSetResult | undefined> {
    if (!set.parts && !set.raw && set.titlePg === undefined) return
    const res = await this.client.call('docx.hf', set)
    if (!res) return
    this.hfed(res)
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'header', t: Date.now(), hf: { undo: res.undo, redo: set } })
    this.future = []
    this.emitState(this.input.sel() ?? sel)
    return res
  }

  private rehf(set: HFSet) {
    this.client
      .call('docx.hf', set)
      .then((res) => res && this.hfed(res))
      .catch((e) => console.error('[office-engine] header / footer change failed', e))
  }

  private repage(set: PageSet) {
    this.client
      .call('docx.page', set)
      .then((res) => res && this.paged(res))
      .catch((e) => console.error('[office-engine] page setup failed', e))
  }

  private async setStyle(id: string, look: StyleLook) {
    const res = await this.client.call('docx.styleSet', id, look)
    if (res) this.styled(res)
    return res
  }

  /** undo / redo of a style's look */
  private restyle(id: string, look: StyleLook) {
    this.setStyle(id, look).catch((e) => console.error('[office-engine] style change failed', e))
  }

  /**
   * "Update style to match": the paragraph style takes the look of the selection (font, size, colour, bold, italic,
   * underline, strikethrough; alignment, line and paragraph spacing), the selected paragraphs get the style, and
   * every paragraph of the style follows. Written to this document's styles only.
   * `target`: a style id, or `@kind` for a built-in style the document may not have yet.
   * Resolves to whether the style looks different now (undefined: there was nothing to take a look from).
   */
  async updateStyle(target: string): Promise<boolean | undefined> {
    const sel = this.input.sel()
    const r = sel && this.selectedParas(sel)
    const c = r && this.container(r.s.pa)
    const src = r && this.para(r.s.pa)
    if (!sel || !r || !c || !src) return
    const picked = r.pas.map((pa) => this.para(pa)!)
    const id = target.startsWith('@') ? await this.canonId(target.slice(1) as CanonStyle) : target
    if (!id) return
    // the look as the styles give it outside any table: what a table style adds belongs to the table
    const parts = this.partsOf(c.list, src.pid!, c.at)
    const conv = await this.client.call('docx.convert', [paraSpec(parts)], true)
    const bare = (conv?.[0] ?? []).filter((b): b is Paragraph => b.t === 'p')[parts.indexOf(src)]
    if (!bare || plen(bare.runs as RRun[]) !== plen(src.runs as RRun[])) return
    // the first character selected (the one before the caret when nothing is)
    const o = collapsed(sel) ? r.s.o : r.s.o + (plen(src.runs as RRun[]) > r.s.o ? 1 : 0)
    const run = runAt(bare.runs as RRun[], o) as (Inline & { t: 'text' }) | undefined
    const look: StyleLook = { ...paraLook(bare.ps), ...(run ? { ...runLook(run.s), font: firstFont(run.s.font) } : { sz: bare.markSz, font: firstFont(bare.markFont) }) }
    const res = await this.setStyle(id, look)
    // no answer: a shared session could not apply it
    if (!res || res.missing) return
    const style = res.changed.length ? { id, undo: res.undo, redo: look } : undefined
    // the paragraphs picked, where they are now; edited meanwhile, they stay as they are and the style keeps its look
    const where = () => {
      const at = this.locate(src.pid!).find((l) => this.sameNow(src, l.list[l.index]))?.pa
      const pas = at === undefined ? [] : picked.map((_, i) => shiftPa(at, i))
      return pas.length > 0 && pas.every((pa, i) => {
        const p = this.para(pa)
        return p && this.sameNow(picked[i], p)
      }) ? pas : null
    }
    const alone = () => {
      if (!style) return false
      this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'style', t: Date.now(), style })
      this.future = []
      this.emitState(this.input.sel())
      return true
    }
    const here = where()
    if (!here) return alone()
    // nothing to do to them: they have the style, and it already looked like them
    if (!style && picked.every((p) => p.sid === id)) return false
    const cur = here.map((pa) => this.para(pa)!)
    // They get the style. What their text sets itself and the style gives now is dropped, so that the next look given
    // to the style reaches this text too; kept where dropping it would show (it overrides a table or character style).
    const ref = runLook((runAt(src.runs as RRun[], o) as (Inline & { t: 'text' }) | undefined)?.s)
    const refP = paraLook(src.ps)
    const plain = cur.map((p): Paragraph => ({ ...p, pd: restyled(p, id), sid: id, edited: true }))
    const tidy = plain.map((p): Paragraph => {
      const pd: ParaDirty = { ...p.pd }
      const own = paraLook(p.ps)
      for (const k of PARA_LOOK) if (look[k] !== undefined && own[k] === refP[k]) pd[k] = null
      const runs = p.runs.map((x) => {
        if (x.t !== 'text' || !run) return x
        const mine = runLook(x.s)
        const d: RunSet = { ...(x.d ?? {}) }
        for (const k of RUN_LOOK) if (mine[k] === ref[k]) d[k] = null
        return { ...x, d }
      })
      return { ...p, pd, runs }
    })
    const tried = await this.client.call('docx.convert', [...plain, ...tidy].map((p) => paraSpec([p])))
    const pas = where()
    if (!pas) return alone()
    const first = (i: number) => (tried?.[i] ?? []).find((b): b is Paragraph => b.t === 'p')
    const next = plain.map((p, i) => {
      const a = first(i)
      const b = first(i + plain.length)
      if (!a || !b) return p
      const la = charLooks(a)
      const lb = charLooks(b)
      let at = 0
      const runs = p.runs.map((x, j) => {
        const from = at
        at += rlen(x as RRun)
        for (let k = from; k < at; k++) if (la[k] !== lb[k]) return x
        return tidy[i].runs[j]
      })
      const pd = JSON.stringify(paraLook(a.ps)) === JSON.stringify(paraLook(b.ps)) ? tidy[i].pd : p.pd
      return { ...p, pd, runs: normalize(runs as RRun[]) as Inline[] }
    })
    this.replace(pas, next, this.input.sel() ?? sel, { label: 'style', want: true })
    if (style) this.history[this.history.length - 1].style = style
    return !!style
  }

  /** a paragraph whose style got another look after its own look was computed */
  private behind(p: Paragraph, normal: string): boolean {
    const at = this.changedAt.get(p.sid || normal)
    return at !== undefined && (this.lookAt.get(p) ?? 0) < at
  }

  /** every paragraph with an id, in document order (those of table cells too), the parts a page break splits it in together */
  private groups(): { pa: string; parts: Paragraph[] }[] {
    const out: { pa: string; parts: Paragraph[] }[] = []
    const scan = (list: Block[], pa: (i: number) => string) => {
      let last: Paragraph | undefined
      list.forEach((b, i) => {
        if (b.t !== 'p' || b.pid === undefined) return void (last = undefined)
        if (last && last.pid === b.pid) out[out.length - 1].parts.push(b)
        else out.push({ pa: pa(i), parts: [b] })
        last = b
      })
    }
    scan(this.st.blocks, String)
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'tbl') b.rows.forEach((row, ri) => row.cells.forEach((cell, ci) => scan(cell.blocks, (i) => `${bi}.${ri}.${ci}.${i}`)))
    })
    return out
  }

  /** shows the paragraphs whose style got another look with it (those a collaborator sends may still have the old one) */
  private catchUp() {
    if (!this.changedAt.size || this.passing) return
    this.passing = true
    this.pass().catch((e) => console.error('[office-engine] restyle failed', e))
  }

  /** converts the paragraphs behind their style again, a slice at a time, and gives them the look that comes back */
  private async pass() {
    try {
      const tries = new Map<number, number>()
      let since = performance.now()
      for (;;) {
        // with the engine on this thread the rounds follow each other without a pause: typing and painting get through
        if (performance.now() - since > 40) {
          await new Promise((r) => setTimeout(r, 0))
          since = performance.now()
        }
        const gen = this.styleGen
        const normal = this.styles.find((s) => s.canon === 'normal')?.id ?? ''
        const batch = this.groups()
          .filter((g) => g.parts.some((p) => this.behind(p, normal)) && (tries.get(g.parts[0].pid!) ?? 0) < 3)
          .slice(0, 200)
        if (!batch.length) return
        const res = await this.client.call('docx.convert', batch.map((g) => paraSpec(g.parts)))
        // never rebuild paragraphs under an active IME composition
        while (this.input.isComposing) await new Promise((r) => setTimeout(r, 50))
        // a style changed again meanwhile: what came back may be the look before that
        if (gen !== this.styleGen) {
          tries.clear()
          continue
        }
        const where = new Map(this.groups().map((g) => [g.parts[0], g]))
        const sel = this.input.readSel()
        let touched = false
        let caret = false
        for (const [gi, g] of batch.entries()) {
          const pid = g.parts[0].pid!
          const cur = where.get(g.parts[0])
          if (!cur || cur.parts.length !== g.parts.length || cur.parts.some((p, i) => p !== g.parts[i])) {
            // edited meanwhile (other objects now): converted in a later round, or with its next edit when it keeps changing
            const n = (tries.get(pid) ?? 0) + 1
            tries.set(pid, n)
            if (n >= 3) this.stale.add(pid)
            continue
          }
          const conv = (res?.[gi] ?? []).filter((b): b is Paragraph => b.t === 'p')
          const next = conv.length === g.parts.length ? g.parts.map((p, i) => reskin(p, conv[i])) : []
          if (!next.length || next.some((p) => !p)) {
            // not the same content when converted alone: it takes the look with its next conversion
            for (const p of g.parts) this.lookAt.set(p, gen)
            this.stale.add(pid)
            continue
          }
          next.forEach((p, i) => {
            const pa = shiftPa(cur.pa, i)
            this.put(pa, p!)
            this.lookAt.set(p!, gen)
            this.converted(g.parts[i], p!)
            caret ||= sel?.a.pa === pa || sel?.f.pa === pa
          })
          // text typed into an empty paragraph starts from the formatting kept for it: converted with that edit
          if (g.parts.some((p) => p.caret)) this.stale.add(pid)
          touched = true
        }
        if (!touched) continue
        // the caret inside a rebuilt paragraph is put back after the render
        if (caret && sel && !this.pendingSel) this.pendingSel = sel
        this.changed()
        this.emitState(this.input.sel())
      }
    } finally {
      // on the way out, before anything else runs: a style changing right then starts a pass of its own
      this.passing = false
    }
  }

  // ---------------------------------------------------------------- images

  /** selects the inline object at (pa, o) */
  selectObject(pa: string, o: number) {
    const sel = { a: { pa, o }, f: { pa, o: o + 1 } }
    this.moveTo(sel)
    this.onSelection(sel)
  }

  private imageSel(): Sel | null {
    const sel = this.input.sel()
    const img = sel && this.state(sel)?.img
    return img ? { a: { pa: img.pa, o: img.o }, f: { pa: img.pa, o: img.o + 1 } } : null
  }

  private patchImage(fn: (x: Inline & { t: 'img' }) => Inline) {
    const sel = this.imageSel()
    if (!sel) return
    this.patchObjects(sel, (x) => (x.t === 'img' ? fn(x) : x))
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
  }

  /** exact size in pt */
  setImageSize(w: number, h: number) {
    this.patchImage((x) => ({ ...x, w: +Math.max(4, w).toFixed(1), h: +Math.max(4, h).toFixed(1), resized: true }))
  }

  /** natural pixel size of the picture → pt, limited to the text width */
  imageOriginal(nw: number, nh: number) {
    const k = Math.min(1, this.contentW / Math.max(1, nw * 0.75))
    this.setImageSize(nw * 0.75 * k, nh * 0.75 * k)
  }

  setAltText(alt: string) {
    this.patchImage((x) => ({ ...x, alt: alt || undefined, altSet: true }))
  }

  async replaceImage(file: Blob) {
    const sel = this.imageSel()
    if (!sel) return
    const ext = (file.type.split('/')[1] ?? 'png').replace('svg+xml', 'svg').replace('jpeg', 'jpg')
    const { rid, path } = await this.client.call('docx.image', await file.arrayBuffer(), ext)
    const dims = await imageSize(file)
    this.input.restore(sel)
    this.patchImage((x) => {
      // keep the current width, follow the new picture's proportions
      const h = +(x.w * (dims.h / Math.max(1, dims.w))).toFixed(1)
      return { ...x, target: path, rid, repl: !!x.src, h, resized: true }
    })
  }

  /** deletes the selection (or the selected object) */
  deleteSelection() {
    const sel = this.input.sel()
    if (sel && !collapsed(sel)) opInsert(this, sel, '')
  }

  insertText(text: string) {
    const sel = this.input.sel()
    if (sel) opInsert(this, sel, text)
  }

  // ---------------------------------------------------------------- paint format

  /** copies the caret's character formatting; the next selection receives it */
  copyFormat() {
    if (this.painter) {
      this.painter = null
      this.onPainter?.(false)
      return
    }
    const st = this.state()
    if (!st) return
    this.painter = {
      b: st.b,
      i: st.i,
      u: st.u ? 'single' : 'none',
      strike: st.strike,
      color: st.color ?? null,
      hl: st.hl ?? null,
      va: st.va ?? null,
      sz: st.sz,
      font: st.font ? (/^\s*"?([^",]+)/.exec(st.font)?.[1] ?? st.font) : undefined,
    } as RunSet
    this.onPainter?.(true)
  }

  /** applies the copied formatting to the current selection (after the mouse is released) */
  applyPainter(): boolean {
    const set = this.painter
    const sel = this.input.readSel()
    if (!set || !sel || collapsed(sel)) return false
    this.painter = null
    this.onPainter?.(false)
    const s: Partial<RunStyle> = {}
    for (const [k, v] of Object.entries(set)) {
      if (k === 'font') (s as Record<string, unknown>).font = v ? cssFont(v as string) : undefined
      else if (k === 'u') (s as Record<string, unknown>).u = v
      else (s as Record<string, unknown>)[k] = v === null ? undefined : v
    }
    this.format(s, set)
    return true
  }

  // ---------------------------------------------------------------- toolbar state

  state(sel = this.input.sel(), { pendingList = false } = {}): FormatState | null {
    if (!sel) return null
    const [s] = ordered(this, sel)
    const p = this.para(s.pa)
    if (!p) return null
    const run = runAt(p.runs as RRun[], collapsed(sel) ? s.o : s.o + (plen(p.runs as RRun[]) > s.o ? 1 : 0)) as (Inline & { t: 'text' }) | undefined
    const rs: RunStyle = { ...(run?.s ?? {}), ...(collapsed(sel) ? this.pend?.s ?? {} : {}) }
    const [, e] = ordered(this, sel)
    let img: FormatState['img']
    if (s.pa === e.pa && e.o === s.o + 1) {
      const [, right] = splitRuns(p.runs as RRun[], s.o)
      const x = right[0] as Inline | undefined
      if (x?.t === 'img') img = { w: x.w, h: x.h, alt: x.alt, target: x.target, pa: s.pa, o: s.o }
    }
    return {
      line: p.pd?.line ?? (p.ps.lineRule === 'auto' || !p.ps.lineRule ? p.ps.line : undefined),
      va: rs.va,
      link: (run as { href?: string } | undefined)?.href,
      inTable: s.pa.includes('.'),
      cells: this.cellState(sel),
      tracking: this.tracking,
      inChange: (() => {
        const [, e2] = ordered(this, sel)
        return changeSpans(p).some((x) => (s.pa === e2.pa ? x.a <= e2.o && s.o <= x.b : true))
      })(),
      img,
      b: !!rs.b,
      i: !!rs.i,
      u: !!rs.u && rs.u !== 'none',
      strike: !!rs.strike,
      color: rs.color,
      hl: rs.hl ?? rs.shd,
      sz: rs.sz ?? p.markSz ?? this.defaultSz,
      font: rs.font ?? p.markFont ?? this.defaultFont,
      align: p.ps.align ?? 'left',
      style: p.sid,
      lst: pendingList ? listOf(p) : p.lst,
      canUndo: this.canUndo,
      canRedo: this.canRedo,
    }
  }

  private cellState(sel: Sel): FormatState['cells'] {
    const r = this.cellRange(sel)
    if (!r) return undefined
    const [bi, ri, ci] = path(sel.f.pa)
    const cell = (this.st.blocks[bi] as Table).rows[ri]?.cells[ci]
    return { n: r.cells, merged: !!cell && (cell.colSpan > 1 || cell.rowSpan > 1), shd: cell?.shd, vAlign: cell?.vAlign ?? 'top' }
  }

  private emitState(sel: Sel | null) {
    const st = sel ? this.state(sel) : null
    this.onState?.(st)
    for (const fn of this.stateSubs) fn(st)
    this.onImage?.(st?.img ?? null)
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  onSelection(sel: Sel | null) {
    if (sel && this.pend && (sel.a.pa !== this.pend.at.pa || sel.a.o !== this.pend.at.o)) this.pend = null
    this.markCells(sel)
    this.emitState(sel)
  }

  /** table cells covered by a selection that spans more than one cell get a tint */
  private markCells(sel: Sel | null) {
    const root = this.input.root
    if (!root) return
    root.querySelectorAll('.de-cell-sel').forEach((el) => el.classList.remove('de-cell-sel'))
    const r = sel ? this.cellRange(sel) : null
    if (!r || r.cells < 2) return
    for (const c of cellsIn(r.t, r.rect)) root.querySelector(`[data-pa^="${r.bi}.${c.ri}.${c.ci}."]`)?.closest('td')?.classList.add('de-cell-sel')
  }
}

type RichParaLike = Parameters<NonNullable<Parameters<typeof opInsertRuns>[4]>[number]>[0]

/** the bytes of a data: URL as a Blob of its type; null when it is not a picture or cannot be read */
function dataBlob(url: string): Blob | null {
  const m = /^data:(image\/[\w+.-]+)((?:;[\w=.-]+)*),([\s\S]*)$/i.exec(url)
  if (!m) return null
  try {
    const bytes = /;base64/i.test(m[2]) ? Uint8Array.from(atob(m[3].replace(/\s/g, '')), (c) => c.charCodeAt(0)) : new TextEncoder().encode(decodeURIComponent(m[3]))
    return new Blob([bytes], { type: m[1].toLowerCase() })
  } catch {
    return null
  }
}

function imageSize(blob: Blob): Promise<{ w: number; h: number }> {
  return new Promise((resolve) => {
    const url = URL.createObjectURL(blob)
    const img = new Image()
    img.onload = () => {
      resolve({ w: img.naturalWidth || 300, h: img.naturalHeight || 200 })
      URL.revokeObjectURL(url)
    }
    img.onerror = () => {
      resolve({ w: 300, h: 200 })
      URL.revokeObjectURL(url)
    }
    img.src = url
  })
}
