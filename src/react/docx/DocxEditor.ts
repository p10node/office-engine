/**
 * Main-thread DOCX editing host: owns undo history and paragraph mutations,
 * mirrors every change to the worker (which regenerates the XML).
 */
import { flushSync } from 'react-dom'
import { moveKey } from '../../core/docx/moves'
import { tally, type Count } from './count'
import { isoOf, wallTime } from '../../core/comments'
import { awayWords, webAddress } from '../../core/docx/away'
import { listStarts } from '../../core/docx/list-starts'
import { fileTable, goesWith, markedAs, paraSpec, sectAfter, tableSpec, withPrior } from '../../core/docx/spec'
import { saidSpace } from '../../core/docx/spacing'
import { own as ofKey } from '../../core/dict'
import { unsaid, unseen } from '../../core/docx/marks'
import { carriedCut, carriedFrom, carriedOnce, carriedPid, carriedPlace } from '../../core/docx/carried'
import { everyScript, wholeLook } from '../../core/docx/scripts'
import { mirrored } from '../../core/docx/styles'
import { turnedSize } from '../../core/docx/shapes'
import { cellRoom, columnWidths } from '../../core/docx/table-fit'
import type {
  Block, BlockPlace, CanonStyle, Carried, ChangesLeft, DocxSettled, EditOp, EditResult, HeaderFooters, HFSet, HFSetResult, Inline, PageSet, PageSetResult, PageSetup, Paragraph, SectionBreak, ParaDirty, ParaSpec, ParaStyle, RunSet, RunStyle, SectSetups, SrcRef, StyleInfo, StyleLook, StyleText, Table,
  TableCell, TableOp, TrackMark,
} from '../../core/docx/types'
import { LINK_LOOK } from '../../core/docx/types'
import { cssFont } from '../../core/fonts'
import { SAVES_SOURCE } from '../../core/plain'
import { typedHref, type TextLink } from '../../core/url'
import { titleMarks } from '../../core/markdown/titles'
import type { DocumentClient } from '../../core/worker/client'
import { changedCols, decidedText, like, live, markedAll, markedIn, resolveRows, rowChanges, withNested, type Marked } from './rows'
import { apartOf, controlsAt, joinedAs, mayJoinAt, onlyEnds } from '../edit/control-edges'
import { grownBy, insertedCells, insertedRows, insertedTable, markGoes, strikeCol, strikeRows, struck } from './strike'
import { officePicture, refusedFormat } from '../edit/picture'
import { Behind } from '../common/behind'
import { holdsParas, linkFrom, lookBeside, lookOver, lookTyped, markWhole, opDelete, opInsert, opInsertRuns, ordered, planAt, RichInput, takeOut, typedOver, type NoteMark, type ReplaceOpts, type RichHost } from '../edit/input'
import { takesNoRoom } from '../../core/docx/layout/place'
import { htmlToParas, isPartOfPara, type PastedCell, type PastedPara, type Pictures } from '../../core/html'
import { docxBodyHtml, docxToText, type Copied } from '../file/text'
import { dressTable, isHidden, withoutHidden } from '../../core/docx/table-look'
import { Clipboard, eachRun, held, onceKey, type Clip } from './own-clipboard'
import { GONE, OBJECT, retyped, TAKEN, typedLinks, typedList } from './autoformat'
import { pictureKey } from './own-pictures'
import { MAX_COPIED, pictureAddress } from '../common/copied-pictures'
import { blankPara, cellsIn, columnsIn, deleteCol, deleteRow, distributeCols, fillCells, gridOf, insertCol, insertRow, mergeCells, newRowAt, newTable, notElsewhere, patchCells, placedCells, rectOf, sameBlock, setBorders, shareWidth, tableFromRows, tableOfCells, tableOfRows, unmergeCell, type BorderPreset, type CellRect, type GridCell } from './tables'
import { mergeTable, tableShape } from './table-merge'
import { added, changeSpans, deletion, goesOn, hasChanges, joinedLooks, lookSaid, moveVerdict, resolveBreaks, resolveMarks, resolveRanges, resolveRuns, reviewed, settledLooks, startsAs, startsPage, trackEdit, verdictOf, type Verdict } from './track'
import { hasScopeChanges, kindVerdict, type ChangeKind, type ReviewMark, type ReviewPara, type ReviewRange, type ReviewScope, type ReviewTableMark } from '../../collab/docx-scope'
import { followedCells, keepCells, mergedInto } from './cells'
import { Holds, QUOTE_MAX, quoteOf, type CommentRange, type TextHeld } from './held'
import { partsAt, type Part } from './whole'
import type { Lines } from './paginate'
import { eachParagraph, type Story } from './walk'
import { gone, goneRow } from '../../core/docx/hidden'
import { withMarkers, withNotes, markerIn } from './markers'
import { caseText, nextCase, recase, wordAt, type LetterCase } from '../edit/letter-case'
import { Repeat, repeats } from '../edit/repeat'
import { collapsed, cutRuns, deleteRange, formatRange, formatted, insertText, linkFieldAt, linkFields, linkOf, linkSpan, mapRange, markRange, marksAt, normalize, outOfInstruction, outOfLink, placeAfter, plen, rebaseCuts, rebaseRuns, replacedAlike, rlen, runAt, runsText, shiftPa, sliceRuns, splitRuns, staying, standsAt, stillIn, textDiff, type Pos, type RRun, type Sel, unlinked, untaken } from '../edit/rich'

/** a place in a paragraph that survives edits elsewhere: paragraph id, page-break part, offset */
export interface ParaPos {
  pid: number
  k: number
  o: number
}

/** where a comment thread is in the document */
export interface CommentPlace {
  /** first paragraph (block address) holding its text, and the offset there */
  pa: string
  o: number
  /** the text it covers (paragraphs joined by spaces), shortened */
  quote: string
  /** where it is, when not in the body's own text */
  where?: 'textbox' | Story['kind']
  /** the header, footer or note that holds it (`pa` is then "") */
  story?: Story
}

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

/** the answer to write number `seq`; `tid`: of a table that was new to the file with it, whose look it has */
interface Answer {
  res: EditResult
  seq: number
  tid?: number
}
/** the looks of tables new to the file, by `tid` */
type Looks = [tid: number, look: NonNullable<EditResult['look']>][]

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
  /** changes accepted / rejected in what is not edited here (see `DocxEditor.reviewAll`), under this name */
  settle?: { key: string; accept: boolean }
  /** several entries made by one command (accept / reject all), undone and redone together */
  group?: Entry[]
  /** when the entry was last applied (made, undone or redone): see `DocxEditor.tick` */
  at?: number
  /** when it was made, by the same count */
  made?: number
  /** what its commits were told as, where that is not when it was made (see `DocxEditor.commitTag`) */
  step?: number
  /** the text a change of top-level blocks moved from one paragraph to another */
  moved?: Moved
  /** see `ReplaceOpts.keep` (typing gone on with: of all of it) */
  keep?: [head: number, tail: number]
  /** see `Splice` (an edit of one paragraph in several places) */
  cuts?: Splice[]
  /** what a tracked edit removed and put in, for the room when it is undone or redone as it is (see `bring`) */
  trackedCuts?: Splice[]
  /** paragraphs a page break cuts: which part of its paragraph the first one is (none: the first) */
  part?: number
  /** a part of the review of this move: the parts of one move are undone together or not at all ('': see `settleSent`) */
  move?: string
  /** a review of moves (or of all changes) made in a room: what redo asks for again */
  again?: { moves: string[]; accept: boolean; all?: string; rest?: boolean }
  /**
   * A review that waits for the room (see `DocxEditor.shareReview`), where it was asked for: among the steps before and
   * after it, or among those to redo once it was undone. The rest of the entry is what its command did at once, if anything.
   */
  waits?: SentReview
  /** undone by taking back what it had shared (see `DocxEditor.unmade`): done again, it is the edit it was */
  unmade?: boolean
  /**
   * The entry was applied without some of its blocks, which a collaborator's edit holds (see `DocxEditor.coming`): the
   * entry with them, and those blocks as they stood. `rest`: the last of those it brings back is one of them, and these
   * are its parts after a page break that the entry did not take away (they are in no list of the entry)
   */
  whole?: Entry
  held?: Block[]
  rest?: Paragraph[]
}

/** a review sent to the room, to be made here once it is ordered there */
export interface SentReview {
  moves: string[]
  accept: boolean
  /** the name of a review of all changes */
  all?: string
  /** it was undone and could not be taken back any more: it is, right as it is made */
  undone?: boolean
  /** it was made, or never will be */
  over?: boolean
  /** resolved then */
  made?: Promise<unknown>
  /** the steps that could be redone after it (one asked for by redo leaves them) */
  below: Entry[]
  redo?: boolean
  /** the paragraphs it decided when it was made before (one asked for by redo) */
  decides?: Set<number>
  /** redo of the step `top`, asked for `n` times before it was made: it is made in what this one decides */
  redos?: { top: Entry; n: number }
  /** the moves there were when it was asked for, and how many of them someone else settled first */
  beforeMoves?: string[]
  lost?: number
  /** how many changes it decided: `body`, those of what is edited here */
  done?: number
  body?: number
  /** resolved once that is known */
  counted?: Promise<void>
}

/** what the commits of `e` were told as (see `DocxEditor.commitTag`) */
const stepOf = (e: Entry): number | undefined => e.step ?? e.made ?? e.at

/** whether `e` holds more than what its commits told: the look of a style, the page setup, a header, what a review decided in the file */
const beyondText = (e: Entry): boolean => !!(e.style || e.page || e.hf || e.settle || e.again) || !!e.group?.some(beyondText)

/** the paragraphs `e` has to do with */
const pidsOf = (e: Entry): number[] => [
  ...(e.group ?? []).flatMap(pidsOf),
  ...[e.before, e.after, e.blocks?.before, e.blocks?.after].flatMap((list) => (list ?? []).flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? parasIn(b) : []))).flatMap((p) => p.pid ?? []),
]

/** whether `e` holds nothing but a review that waits (see `Entry.waits`) */
const onlyWaits = (e: Entry): boolean => !!e.waits && !!e.group && !e.group.length

/** the entry of review `waits`, whose command did nothing at once, in place of `e` */
const waitsAt = (waits: SentReview, e: Pick<Entry, 'selBefore' | 'selAfter' | 'at' | 'again'>): Entry => ({ pas: [], before: [], after: [], group: [], selBefore: e.selBefore, selAfter: e.selAfter, label: waits.accept ? 'accept' : 'reject', t: Date.now(), at: e.at, again: e.again, waits })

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
  /** space before and after the paragraph, in pt */
  before?: number
  after?: number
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
  /** `w`, `h`: along the picture's own sides; `rot`: its turn, degrees clockwise */
  img?: { w: number; h: number; alt?: string; target: string; pa: string; o: number; held?: 'group' | 'canvas' | 'vmlGroup'; rot?: number }
  /** the selection is one object that takes no room in the text (see `floating`) */
  float?: { pa: string; o: number }
  canUndo: boolean
  canRedo: boolean
}

type Marks = Pick<FormatState, 'b' | 'i' | 'u' | 'strike' | 'va'>
const marksOf = (s: RunStyle): Marks => ({ b: !!s.b, i: !!s.i, u: !!s.u && s.u !== 'none', strike: !!s.strike, va: s.va })
/** whether a run shows a glyph: a column break or an alignment tab kept whole does not */
const showsText = (x: RRun) => x.t === 'field' || /[^\s\u00ad\u200b-\u200f\u2060\ufeff]/.test(x.text ?? '') || (x.t === 'text' && !!x.text)

const path = (pa: string) => pa.split('.').map(Number)

const unmoved = ({ mv: _, ins, ...tc }: TrackMark): TrackMark => ({ ...tc, ...(ins ? { ins: unmoved(ins) } : {}) })

/** the answers to several writes as one, the later over the earlier */
export const together = (answers: EditResult[]): EditResult =>
  answers.reduce(
    (all, x) => {
      // (a paragraph converted later has its number of then with it: one an earlier answer told is old, and would be put over it)
      for (const pid in x.blocks) delete all.markers[pid]
      return { ...all, ...x, blocks: Object.assign(all.blocks, x.blocks), markers: Object.assign(all.markers, x.markers), ...(all.notes || x.notes ? { notes: { ...all.notes, ...x.notes } } : {}) }
    },
    { blocks: {}, markers: {} } as EditResult,
  )

/**
 * The result of a field worked out again per page (`fld`) is that while the field's marks are round it: of a copy that
 * has none (a part of the field), it is text.
 */
function unfield(blocks: Block[]) {
  let open = 0
  eachRun(blocks, (r) => {
    for (const c of (r as RRun).fc ?? '') open += c === 'b' ? 1 : c === 'e' ? -1 : 0
    if (r.t === 'text' && r.fld && open <= 0) {
      delete r.fld
      delete r.fn
    }
  })
}

/** the address `pa` with its block `n` further */
const shiftPaBlock = (pa: string, n: number) => pa.replace(/^\d+/, (bi) => String(Number(bi) + n))

/** the ids of the paragraphs of a table's cells */
const pidsIn = (b: Block | undefined): number[] =>
  b?.t !== 'tbl' ? [] : b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((x) => (x.t === 'p' && x.pid !== undefined ? [x.pid] : pidsIn(x)))))

/** the paragraphs in the cells of `t`, not those of a table in one */
const parasIn = (t: Table) => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((x): x is Paragraph => x.t === 'p')))

/** edits that are not the author's own typing: never turned into tracked changes */
const UNTRACKED = new Set(['undo', 'redo', 'collab', 'accept', 'reject', 'restore', 'unlink', 'strike'])
/** the edits a tracked change says all of: what a document that takes tracked changes only takes (a comment changes no text) */
const TRACKED = new Set(['strike', 'type', 'linebreak', 'enter', 'delete', 'merge', 'paste', 'link', 'image', 'comment', 'autoformat', 'case'])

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
  // as a style says it: start or end of the line, not a side of the page
  align: mirrored(ps.align, ps.bidi) ?? 'left',
  // a multiple of the line height only: fixed heights are not part of the look taken over
  line: !ps.lineRule || ps.lineRule === 'auto' ? (ps.line ?? 1) : undefined,
  before: saidSpace(ps).before ?? 0,
  after: saidSpace(ps).after ?? 0,
})

/**
 * The indents and spacing of a paragraph as the Paragraph dialog has them, in pt. `left` and `right` are sides of the
 * page. As in Word, the indent at the start is that of the line furthest out: a hanging indent (`first` below zero)
 * puts the other lines further in from there.
 */
export interface ParaShape {
  before: number
  after: number
  left: number
  right: number
  first: number
  line: number
  rule: 'auto' | 'exact' | 'atLeast'
}

/** what automatic spacing (w:beforeAutospacing, w:afterAutospacing) is shown as, pt */
const AUTO_SPACE = 14
/** (where automatic spacing is kept apart from the number beside it, which does not count then) */
type AutoSpaced = ParaStyle & { beforeAuto?: boolean; afterAuto?: boolean }

const shapeOf = ({ ps }: { ps: AutoSpaced }): ParaShape => {
  const first = ps.indFirst ?? 0
  const start = (ps.indL ?? 0) + Math.min(0, first)
  const end = ps.indR ?? 0
  const rule = ps.lineRule === 'exact' || ps.lineRule === 'atLeast' ? ps.lineRule : 'auto'
  return { before: ps.beforeAuto ? AUTO_SPACE : (ps.before ?? 0), after: ps.afterAuto ? AUTO_SPACE : (ps.after ?? 0), left: ps.bidi ? end : start, right: ps.bidi ? start : end, first, line: ps.line ?? (rule === 'auto' ? 1 : 12), rule }
}

/** what `set` changes in `p`: nothing of what it has already (to the twentieth of a point a file counts in) */
function shaped(p: Paragraph, set: Partial<ParaShape>): ParaDirty {
  const was = shapeOf(p)
  const now = { ...was, ...set }
  const pd: ParaDirty = {}
  const other = (a: number, b: number, unit = 20) => Math.round(a * unit) !== Math.round(b * unit)
  if (other(now.before, was.before)) pd.before = now.before
  if (other(now.after, was.after)) pd.after = now.after
  if (now.rule !== was.rule || other(now.line, was.line, now.rule === 'auto' ? 240 : 20)) {
    pd.line = now.line
    pd.lineRule = now.rule === 'auto' ? undefined : now.rule
  }
  if (other(now.first, was.first)) pd.indFirst = now.first
  const [start, end] = p.ps.bidi ? [now.right, now.left] : [now.left, now.right]
  // (below zero where the file has it so, and the line furthest out stays where it is)
  const indL = start - Math.min(0, now.first)
  if ((set.first !== undefined || set[p.ps.bidi ? 'right' : 'left'] !== undefined) && other(indL, p.ps.indL ?? 0)) pd.indL = indL
  if (other(end, p.ps.indR ?? 0)) pd.indR = end
  return pd
}

/** the space "Add space before" and "Add space after" give, in pt */
const ADDED_SPACE = 12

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
  return { ...was, ps: now.ps, runs: normalize(runs as RRun[]) as Inline[], markSz: now.markSz, markFont: now.markFont, marker, caret: now.caret }
}

/** selection recorded around address `from`, re-based onto `to` (same container) */
function moveSel(sel: Sel, from: string, to: string): Sel {
  if (from === to) return sel
  const dir = (pa: string) => pa.replace(/\.?\d+$/, '')
  const d = Number(to.split('.').pop()) - Number(from.split('.').pop())
  const mv = (p: Sel['a']) => (dir(p.pa) === dir(from) ? { ...p, pa: dir(to) ? `${dir(to)}.${Number(p.pa.split('.').pop()) + d}` : String(Number(p.pa.split('.').pop()) + d) } : p)
  return { a: mv(sel.a), f: mv(sel.f) }
}

/** paragraph in the cells of these tables → what it holds: its text, and its pictures and other objects */
const heldIn = (blocks: Block[]): Map<number, { text: string; objects: string }> => {
  const out = new Map<number, { text: string; objects: string }>()
  const add = (b: Block, cell: boolean) => {
    if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) for (const x of c.blocks) add(x, true)
    else if (cell && b.t === 'p' && b.pid !== undefined) {
      // (a page break cuts a paragraph into parts of one id)
      const had = out.get(b.pid)
      out.set(b.pid, { text: (had?.text ?? '') + runsText(b.runs as RRun[]), objects: (had?.objects ?? '') + JSON.stringify(b.runs.filter((r) => r.t !== 'text')) })
    }
  }
  for (const b of blocks) add(b, false)
  return out
}

const samePara = (b: Block | undefined, p: Paragraph) => b?.t === 'p' && b.pid === p.pid
const inBold = (r: Inline): Inline => (r.t === 'text' ? { ...r, s: { ...r.s, b: true }, d: { ...r.d, b: true } } : r)

/** whether text in `p` is seen: not where all of it is hidden (`w:vanish`, a run with no size here), nor where it is empty and its mark is hidden */
const seen = (p: Paragraph): boolean => (p.runs.length ? p.runs.some((r) => !(r.t === 'shape' && !r.w && !r.h)) : !(p.caret as { s?: RunStyle } | undefined)?.s?.vanish)
/** `p`, a new paragraph with nothing in it, without what hides the text of the one it was made like: the look of its mark, or its style */
const unhidden = (p: Paragraph): Paragraph => ({ ...p, sid: undefined, pd: { style: '', list: 'none', pageBreak: false, mark: { bare: true } } })

/** whether an edit of `before` left `p` without content: it had some, or is new */
const emptiedBy = (before: Paragraph[], p: Paragraph) => before.every((b) => b.pid !== p.pid || b.runs.length > 0)

/** `p`, which has nothing in it, with the look kept for its text (`caret`) as that of its mark: saved with it, and what the empty line is measured by */
function marked(p: Paragraph): Paragraph {
  if (p.caret?.t !== 'text') return p
  const { src, d } = p.caret
  const s = wholeLook(p.caret.s ?? {})
  const { bare } = p.pd?.mark ?? {}
  const mark: ParaDirty['mark'] = bare || src || d ? { ...(bare ? { bare } : {}), ...(src ? { src } : {}), ...(d ? { set: d } : {}) } : undefined
  const same = JSON.stringify(mark) === JSON.stringify(p.pd?.mark)
  return { ...p, markSz: s.sz ?? p.markSz, markFont: s.font ?? p.markFont, ...(same ? {} : { pd: { ...p.pd, mark } }) }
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

/** `del` characters at `at` of the text a paragraph had, replaced by `ins` new ones */
type Splice = [at: number, del: number, ins: number]

/** the splices that put back what `cuts` changed */
const undone = (cuts: Splice[]) => {
  let grown = 0
  return cuts.map(([at, del, ins]): Splice => {
    const back: Splice = [at + grown, ins, del]
    grown += ins - del
    return back
  })
}

/** see `replacedAlike`; not known what the edit left in place: as the texts tell */
const overAlike = (before: Paragraph[], next: Paragraph[], keep: [number, number] | undefined) => !!keep && replacedAlike(linesOf(before), linesOf(next), Math.max(keep[0], 0), Math.max(keep[1], 0))

/** `keep` for an undo or redo of `e` that is not of just its paragraphs: not known (below 0), when the edit replaced more than they tell */
const overAll = (e: Entry): [number, number] | undefined => (overAlike(e.before, e.after, e.keep) ? [-1, -1] : undefined)

/** whether two paragraphs hold the same: text, the user's own formatting, links, comments, tracked changes */
const sameContent = (a: Paragraph, b: Paragraph) => {
  const said = (p: Paragraph) => JSON.stringify([p.pd, p.br?.tc, p.end, p.runs.map((r) => (r.t === 'text' ? [r.text, r.d, r.lk, r.cm, r.tc] : [r.t, r.tc]))])
  return said(a) === said(b)
}

/** lines of a paragraph whose text went from `a` to `b`: the lines starting after the change move with the text */
function shifted(l: Lines, a: string, b: string): Lines {
  // (its footnote marks are taken as they were until it is measured: their room stays)
  const notes = l.notes && { notes: l.notes }
  if (!l.at) return { ys: l.ys, ...notes }
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  let suf = 0
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++
  const at = l.at.map((x) => (x === undefined || x <= pre ? x : x >= a.length - suf ? x + b.length - a.length : pre))
  for (let k = 1; k < at.length; k++) if (at[k] === undefined || at[k]! <= at[k - 1]! || at[k]! >= b.length) return { ys: l.ys, ...notes }
  return { ys: l.ys, at, ...notes }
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
 * `keep`: see `ReplaceOpts.keep`), or top-level blocks replaced (`moved`: with text that went from one paragraph to
 * another)
 */
export type DocxCommit = { kind: 'paras'; before: Paragraph[]; next: Paragraph[]; over?: boolean; keep?: [head: number, tail: number]; cuts?: Splice[] } | { kind: 'blocks'; bi: number; before: Block[]; next: Block[]; moved?: Moved }

/**
 * The list a paragraph is in: what the last edit of it asks for (`pd.list`) while the worker has not said yet what the
 * paragraph became (`lst` comes with its answer, later), else what the document says. A key coming right after
 * "Bulleted list" or an Enter acts on the paragraph as it is being made, not as it was.
 */
const listOf = (p: Paragraph | undefined): 'bullet' | 'number' | undefined => (!p ? undefined : p.pd?.list !== undefined ? (p.pd.list === 'none' ? undefined : p.pd.list) : p.lst)
const levelOf = (p: Paragraph): number => p.pd?.ilvl ?? p.ilvl ?? 0

/**
 * `cur` with what a step (`from` → `to`) changed in the list, style, indents… of its paragraph, where that is still as the
 * step left it: a collaborator who changed it since keeps theirs
 */
function shapedBack(cur: Paragraph, from: Paragraph, to: Paragraph): Paragraph {
  const [now, was, back] = [cur.pd ?? {}, from.pd ?? {}, to.pd ?? {}] as Record<string, unknown>[]
  const alike = (x: unknown, y: unknown) => JSON.stringify(x) === JSON.stringify(y)
  const mine = [...new Set([...Object.keys(was), ...Object.keys(back)])].filter((k) => !alike(was[k], back[k]) && alike(now[k], was[k]))
  if (!mine.length) return cur
  const pd = { ...now }
  for (const k of mine) back[k] === undefined ? delete pd[k] : (pd[k] = back[k])
  // (the item it is, or is no more, until the worker has read it again)
  return { ...cur, pd: pd as ParaDirty, ...(mine.includes('list') || mine.includes('ilvl') ? { lst: to.lst, ilvl: to.ilvl, marker: to.marker } : {}) }
}

/** see `pastedLists` */
interface PastedLists {
  of: ReturnType<typeof listStarts> & object
  was: ParaDirty['restart']
}
/** puts `pd` in that list; none: in the one an item goes into by itself */
function inList(pd: ParaDirty, restart: ParaDirty['restart']) {
  if (restart) pd.restart = restart
  else delete pd.restart
}

/**
 * The changes of `p` given the style `style`: that one says whether a page starts at the paragraph. "No page break"
 * (`pageBreak: false`, as the second half of a split has it) was said of the style it had.
 */
const restyled = (p: Paragraph, style: string): ParaDirty => ({ ...p.pd, style, ...(p.pd?.pageBreak === false && style !== p.sid ? { pageBreak: null } : {}) })

/**
 * What a paste goes into. A pasted paragraph is what it says of itself, and for the rest as this one: not as the one
 * pasted before it, from which it is split.
 */
interface Ground {
  /** the paragraph pasted into, as it was */
  at: Paragraph
  /** the same, with the style a pasted heading says comes after it (see `follows`) */
  p: Paragraph
  /** the run beside the paste: text that does not say how it looks has its look */
  near?: RRun
  /** a list item was pasted: what comes after it is none, also where `p` is one */
  listed?: boolean
  /** it comes from another document of ours: text it says nothing of is plain there */
  ours?: boolean
}
/** `q`, split off a pasted paragraph, as if it was split off `p`; `listed`: and is no item */
function onGround(q: Paragraph, p: Paragraph, listed = false): Paragraph {
  const pd: ParaDirty = { ...p.pd, pageBreak: false }
  if (listed && listOf(p)) {
    pd.list = 'none'
    delete pd.restart
  }
  return { ...q, pd, ps: p.ps, sid: p.sid, lst: p.lst, ilvl: p.ilvl, marker: p.marker, markSz: p.markSz, markFont: p.markFont }
}
/** whether clipboard HTML was made by an editor of ours */
const isOurs = (html: string): boolean => /<[a-z][^<>]*\sdata-oe-(?:clip|p)="/i.test(html)
/** the first of the fonts CSS names in `font` */
const fontName = (font: string): string => /^\s*"?([^",]+)/.exec(font)?.[1] ?? font
/** the look of a text run and no more, for a paragraph with nothing in it (`Paragraph.caret`) */
const lookOnly = (r: RRun | undefined): Inline | undefined => (r?.t === 'text' ? ({ t: 'text', text: '', s: r.s, ...(r.src ? { src: r.src } : {}), ...(r.d ? { d: r.d } : {}) } as Inline) : undefined)
/** gives the mark of a new paragraph the look of the run `near` of the file: it may be beside a mark that looks another way, or is hidden */
function markedLike(pd: ParaDirty, near: RRun | undefined) {
  const { src, d } = (near ?? {}) as { src?: SrcRef; d?: RunSet }
  if (src) pd.mark = { bare: true, src, ...(d ? { set: d } : {}) }
}

/** the direct formatting of text a link is put on: one taken off it before is not to be taken off this one */
function withLink(d: object | undefined, look: RunSet): RunSet {
  const { link: _off, ...rest } = (d ?? {}) as RunSet
  return { ...rest, ...look }
}

/** `r`, a text run, in the link `lk` to `href` */
const linked = (r: RRun, href: string, lk: string): RRun => ({ ...r, href, lk, s: { ...(r.s ?? {}), ...LINK_LOOK }, d: withLink(r.d, { ...LINK_LOOK }) })

/** whether there is a footnote's mark in some paragraphs */
const callsNote = (blocks: Block[]): boolean => textBlocks(blocks).some((b) => (b as Paragraph).runs.some((r) => r.t === 'ref' && r.note?.[0] === 'foot'))

/** the fonts of code, as a save of Markdown tells them */
const CODE_FONT = /courier|mono|consolas|menlo|fira code|source code/i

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
  private readonly drawing = new Behind(() => this.changed())
  styles: StyleInfo[] = []
  /** see `DocxMeta.marks`; not known until the document has said */
  marks?: Record<string, string>
  /** see `DocxMeta.looks`; not known until the document has said */
  looks?: Record<string, StyleText>
  /** see `DocxMeta.listPara` */
  listPara?: string
  /** the paragraphs that style was taken from with their number (by the one of the file they are from): they get it back with the next one */
  private readonly unlisted = new Set<number>()
  private history: Entry[] = []
  private future: Entry[] = []
  /** the last command, for F4 (see edit/repeat.ts) */
  private readonly lastCommand = new Repeat<DocxEditor>()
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
  /** paragraph id → the last write that asked for its conversion (see `overtaken`) */
  private askedIn = new Map<number, number>()
  /**
   * paragraph id or key of a note → the last write whose answer told its number: an answer to a write before that one,
   * taken in after it, has an old one (kept while answers are out)
   */
  private toldIn = new Map<number | string, number>()
  /** answers that came during an IME composition, applied when it ends */
  private held: { res: EditResult; seq: number; noRefocus: boolean; looks: Looks }[] = []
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
  /** the text of footnotes or endnotes changed in the file: what was read of them is old */
  onNoteText?: () => void
  /** paint format: run formatting copied from the caret, applied to the next selection */
  painter: RunSet | null = null
  onPainter?: (on: boolean) => void
  /** pictures of a paste that only are an address, left out */
  onPicturesLeft?: (n: number) => void
  /** the text a link is asked for, and that of the comments being written: it goes with every change, whoever makes it */
  readonly asked = new Holds(this, () => this.st.blocks)
  /** what is changed as it is typed: addresses to links, quotes, dashes and signs to those of the language `lang` (see autoformat.ts) */
  autoFormat: { links: boolean; lists?: boolean; typography: boolean; lang?: string } = { links: true, lists: true, typography: false }
  /** every model change, after it was mirrored to the worker (collaboration hook) */
  onCommit?: (c: DocxCommit) => void

  constructor(
    private client: DocumentClient,
    private st: DocState,
    private changed: () => void,
  ) {
    this.input = new RichInput(this)
    // what F4 does again
    const command = repeats<DocxEditor>(this.lastCommand, this)
    for (const name of ['format', 'setCase', 'growFont', 'clearFormat', 'restartList', 'space', 'insertTable', 'tableOp', 'mergeCells', 'unmergeCell', 'setCellBorders', 'setCellShade', 'setCellVAlign', 'distributeColumns', 'insertPageBreak', 'resizeImage', 'insertText'] as const) command(name)
    command('setPara', (patch, optimistic) => [patch, optimistic])
    command('indent', (dir) => [dir])
    // (the indents and spacing a dialog gave go to the paragraphs selected then)
    const shape = this.setShape
    this.setShape = (paras, set) =>
      this.lastCommand.command((ed) => {
        const at = ed.paraShape()
        if (at) ed.setShape(at.paras, set)
      }, () => shape.call(this, paras, set))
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

  /** the paragraph at `pa`, where it can be edited (or any, while a room's op is made: see `readOnlyToo`) */
  para(pa: string): Paragraph | undefined {
    const c = this.container(pa)
    const b = c?.list[c.at]
    return b && b.t === 'p' && b.pid !== undefined && (!b.ro || this.readOnlyToo) ? b : undefined
  }

  /**
   * Two changes put together in a room can leave a field half before a page break and half after it, and the paragraph
   * with it cannot be edited then. What was done in it at the same time still comes, and is taken back and put again.
   */
  readOnlyToo = false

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

  /** a paragraph that takes no place; suggesting, an edit goes by what the file holds */
  unseen(pa: string): boolean {
    const c = this.container(pa)
    return !this.tracking && !!c && gone(c.list, c.at)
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

  /** where typing starts in a document just opened: its first paragraph, also in a table, or a long table at its start would be scrolled past */
  textStart(): Pos | undefined {
    const pa = this.endPa(1)
    return pa === undefined ? undefined : { pa, o: 0 }
  }

  /** the whole document: from the first to the last editable paragraph, in the cell of a table that begins or ends it */
  all(): Sel | null {
    const a = this.endPa(1)
    const f = this.endPa(-1)
    if (a === undefined || f === undefined) return null
    return { a: { pa: a, o: 0 }, f: { pa: f, o: plen(this.para(f)!.runs as RRun[]) } }
  }

  /** the address of the first (`step` -1: the last) paragraph of the document that takes text */
  private endPa(step: 1 | -1): string | undefined {
    const { blocks } = this.st
    for (let i = step > 0 ? 0 : blocks.length - 1; i >= 0 && i < blocks.length; i += step) {
      if (this.takesCaret(String(i))) return String(i)
      const pa = this.cellPa(i, step)
      if (pa) return pa
    }
    return undefined
  }

  /** a paragraph the caret can be put into: one that takes text, and is there */
  private takesCaret(pa: string): boolean {
    const c = this.container(pa)
    if (!this.para(pa) || !c || gone(c.list, c.at)) return false
    // (a row that is not there, though each of its cells keeps a line)
    const [bi, ri] = path(pa)
    const t = this.st.blocks[bi]
    return t?.t !== 'tbl' || !goneRow(t, ri)
  }

  /** the address of the first (`step` -1: the last) paragraph that takes text in a cell of the table at block `bi`; not in a hidden row */
  private cellPa(bi: number, step: 1 | -1 = 1): string | undefined {
    const t = this.st.blocks[bi]
    if (t?.t !== 'tbl') return undefined
    const from = (n: number) => (step > 0 ? 0 : n - 1)
    for (let ri = from(t.rows.length); ri >= 0 && ri < t.rows.length; ri += step) {
      if (isHidden(t.rows[ri])) continue
      const { cells } = t.rows[ri]
      for (let ci = from(cells.length); ci >= 0 && ci < cells.length; ci += step) {
        const list = cells[ci].blocks
        for (let pi = from(list.length); pi >= 0 && pi < list.length; pi += step) if (this.takesCaret(`${bi}.${ri}.${ci}.${pi}`)) return `${bi}.${ri}.${ci}.${pi}`
      }
    }
    return undefined
  }

  /** whether `pa` is in a row of a table that is not on the page: a hidden one, or one with nothing but hidden text */
  private inHidden(pa: string): boolean {
    const [bi, ri] = path(pa)
    const t = this.st.blocks[bi]
    return ri !== undefined && t?.t === 'tbl' && !!t.rows[ri] && (isHidden(t.rows[ri]) || goneRow(t, ri))
  }

  /** whether `pa` is where the text of the table at block `bi` begins: the first paragraph of its first cell on the page */
  private startsTable(pa: string, bi: number): boolean {
    return pa.endsWith('.0') && pa === this.cellPa(bi)
  }

  /**
   * `pos`, or where the caret goes instead when that is in a hidden row of a table, or in no cell: what is typed has to be
   * seen. The merged cell over it (a row that such cells cover whole has none of its own), else the same column of the next
   * row that is shown, or of the one before; with none, the text after the table, or before it.
   */
  seen(pos: Pos): Pos {
    const [bi, ri, ci] = path(pos.pa)
    const t = this.st.blocks[bi]
    if (ri === undefined || t?.t !== 'tbl' || (t.rows[ri]?.cells[ci] && !this.inHidden(pos.pa))) return pos
    const { cells, at } = gridOf(t)
    const g = cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    const rows = t.rows.flatMap((row, r) => (isHidden(row) || goneRow(t, r) ? [] : [r]))
    for (const r of [...rows.filter((r) => r >= ri), ...rows.filter((r) => r < ri).reverse()]) {
      const c = at(r, g) ?? cells.find((x) => x.ri === r)
      const pi = c ? c.cell.blocks.findIndex((_, i) => this.takesCaret(`${bi}.${c.ri}.${c.ci}.${i}`)) : -1
      if (pi >= 0) return { pa: `${bi}.${c!.ri}.${c!.ci}.${pi}`, o: 0 }
    }
    return this.beside(bi) ?? pos
  }

  /** where text goes on after block `bi`, else before it: a paragraph, or a cell of a table */
  private beside(bi: number): Pos | undefined {
    const at = (i: number, step: 1 | -1) => (this.takesCaret(String(i)) ? String(i) : this.cellPa(i, step))
    for (let i = bi + 1; i < this.st.blocks.length; i++) {
      const pa = at(i, 1)
      if (pa) return { pa, o: 0 }
    }
    for (let i = bi - 1; i >= 0; i--) {
      const pa = at(i, -1)
      if (pa) return { pa, o: plen(this.para(pa)!.runs as RRun[]) }
    }
    return undefined
  }

  /**
   * The blocks [lo, hi] a selection of the whole document takes, where there are tables among them (those that begin and
   * end it too); undefined for any other selection. (`s` before `e`)
   */
  private wholeRange(s: Pos, e: Pos): [lo: number, hi: number] | undefined {
    const [a] = path(s.pa)
    const [b] = path(e.pa)
    // (in one table it is a selection of its cells, unless Select all made it)
    if (s.o || (a === b && !this.input.selectingAll)) return undefined
    const all = this.all()
    if (!all || s.pa !== all.a.pa || e.pa !== all.f.pa || e.o !== all.f.o) return undefined
    let lo = a
    let hi = b
    let tables = false
    this.st.blocks.forEach((x, i) => {
      if (x.t !== 'tbl') return
      tables = true
      lo = Math.min(lo, i)
      hi = Math.max(hi, i)
    })
    return tables ? [lo, hi] : undefined
  }

  /**
   * Deletes all of the document, tables and section breaks too: what is left is one paragraph that looks as the first
   * one did, in the section of the body.
   */
  private deleteWhole(lo: number, hi: number): Pos {
    // (tables alone, all of them put in by who deletes them, would leave nothing)
    if (this.tracking && this.strike(lo, hi)) {
      const at = { pa: this.endPa(1) ?? this.parasIn(lo, hi)[0], o: 0 }
      this.shown({ a: at, f: at })
      return at
    }
    const tops: number[] = []
    for (let i = lo; i <= hi; i++) if (this.para(String(i))) tops.push(i)
    const [i, j] = [tops[0], tops[tops.length - 1]]
    let kept: Paragraph
    let tpl: Paragraph
    if (i === undefined) {
      tpl = this.para(this.endPa(1)!)!
      kept = this.emptyPara(tpl)
    } else {
      tpl = this.st.blocks[i] as Paragraph
      const last = this.st.blocks[j] as Paragraph
      if (tpl.pid === last.pid) kept = this.emptied(i, tpl)
      else {
        const paras = this.st.blocks.slice(i, j + 1).filter((x): x is Paragraph => x.t === 'p' && x.pid !== undefined)
        this.movesText(paras, [[tpl.pid!, '']], 0)
        kept = this.join(tpl, last, [])
      }
    }
    const next: Block[] = [kept]
    const at = { pa: String(lo), o: 0 }
    const sel = { a: at, f: at }
    if (i !== undefined) this.replaceBlocks(lo, hi - lo + 1, next, sel)
    else {
      // tables alone (a file a program wrote): the paragraph first, while there is a table to put it next to
      this.together(() => {
        this.replaceBlocks(hi + 1, 0, [kept], sel)
        this.replaceBlocks(lo, hi - lo + 2, next, sel)
      })
      this.emitState(sel)
    }
    return at
  }

  /**
   * Suggesting: marks all of blocks [lo, hi] deleted, the first from offset `from` on and the last up to `to`: text,
   * paragraph marks, the rows of the tables. One step to undo. False, with nothing done: nothing at all would be left.
   */
  private strike(lo: number, hi: number, from = 0, to = Infinity): boolean {
    const mark = this.mark()
    const marks = !this.client.info?.imported
    const rowsOf = (bi: number) => strikeRows(this.tableAt(bi)!, () => true, mark, (tpl) => this.cellPara(tpl))
    const { blocks } = this.st
    if (hi - lo + 1 === blocks.length && blocks.every((b, bi) => b.t === 'tbl' && !rowsOf(bi))) return false
    // (whether a mark goes is asked of the blocks as they are before any does)
    const goes = blocks.slice(0, hi + 1).map((b, bi) => bi >= lo && marks && b.t === 'p' && markGoes(blocks, bi, hi))
    this.together(() => {
      for (const pa of this.parasIn(lo, hi)) {
        const [bi, ...cell] = path(pa)
        const top = !cell.length
        this.strikeText(pa, mark, top && bi === lo ? from : 0, top && bi === hi ? to : Infinity, top ? goes[bi] : undefined, top && marks && bi > lo)
      }
      // (from the end: a table that goes takes a block with it)
      for (let bi = hi; bi >= lo; bi--) {
        if (this.st.blocks[bi].t !== 'tbl') continue
        const t = this.tableAt(bi)!
        const next = rowsOf(bi)
        this.asTracked(() => this.replaceBlocks(bi, 1, next ? [{ ...next, tid: t.tid ?? this.nextPid++ }] : [], null))
      }
    })
    return true
  }

  /**
   * Marks the text of the paragraph at `pa` from `a` to `b` deleted, with its mark (`end`; in a cell, where another one
   * follows) and the page break before this part of it (`brk`)
   */
  private strikeText(pa: string, mark: TrackMark, a = 0, b = Infinity, end?: boolean, brk = false) {
    const p = this.para(pa)!
    if (end === undefined && !this.client.info?.imported && pa.includes('.') && !p.end) end = (this.para(shiftPa(pa, 1)) ?? p).pid !== p.pid
    let q = struck(p, ...markWhole(this, p, a, Math.min(b, plen(p.runs as RRun[]))), mark, (x, runs) => this.withRuns(x, runs))
    if (end && p.end?.k !== 'del') q = { ...q, end: deletion(p.end, mark), edited: true }
    if (brk && p.br) q = { ...q, br: { ...p.br, tc: deletion(p.br.tc, mark) }, edited: true }
    const at = { pa, o: 0 }
    if (q !== p) this.replace([pa], [q], { a: at, f: at }, { label: 'strike' })
  }

  /** the addresses of every paragraph that takes text in blocks [lo, hi], in cells too */
  private parasIn(lo: number, hi: number): string[] {
    const out: string[] = []
    const add = (pa: string) => this.para(pa) && out.push(pa)
    for (let bi = lo; bi <= hi; bi++) {
      const b = this.st.blocks[bi]
      if (b?.t === 'tbl') b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.blocks.forEach((_, pi) => add(`${bi}.${ri}.${ci}.${pi}`))))
      else add(String(bi))
    }
    return out
  }

  /**
   * Runs `fn`, a change of paragraphs in many places: each table is written once, at the end, and the state is told
   * once, by the caller.
   */
  private batched(fn: () => void) {
    if (this.batch) return fn()
    const batch: NonNullable<DocxEditor['batch']> = (this.batch = { tables: new Map(), answers: [], noRefocus: false })
    const made = this.asked.batch()
    const ownFresh = !this.fresh
    if (ownFresh) this.fresh = { tables: new Set(), rows: new Set() }
    try {
      fn()
    } finally {
      made()
      if (ownFresh) this.fresh = undefined
      const { tables, answers } = batch
      // (the tables still in the batch: their answers are of it too)
      if (tables.size) this.st.blocks.forEach((b, bi) => b.t === 'tbl' && tables.has(b.tid!) && this.commitTable(bi, [...tables.get(b.tid!)!], true))
      this.batch = undefined
      if (!this.unwritten) this.index = undefined
      // (each without what was written again since it was sent, also by a later write of the batch)
      if (answers.length) this.answered(answers, batch.noRefocus)
    }
  }

  /**
   * Until what it returns is called, a change of paragraphs in a table does not write the table: ops of a collaborator
   * that came together write it once (each on its own did, a table of hundreds of cells took seconds).
   */
  hold(): () => void {
    const tables = (this.unwritten = new Map())
    const held: NonNullable<DocxEditor['heldBatch']> = (this.heldBatch = { answers: [], noRefocus: false, emitted: false })
    const ownFresh = !this.fresh
    if (ownFresh) this.fresh = { tables: new Set(), rows: new Set() }
    this.inflight++
    return () => {
      this.unwritten = undefined
      if (ownFresh) this.fresh = undefined
      if (!this.batch) this.index = undefined
      this.historyPids = undefined
      try {
        if (tables.size) this.st.blocks.forEach((b, bi) => b.t === 'tbl' && tables.has(b.tid!) && this.commitTable(bi, [...tables.get(b.tid!)!]))
      } finally {
        this.heldBatch = undefined
        this.inflight--
      }
      this.forget()
      if (held.answers.length) this.answered(held.answers, held.noRefocus)
      if (held.emitted) this.emitState(this.pendingSel ?? this.input.sel())
    }
  }

  /** writes any table changes held by `hold()` now, while keeping `hold()` active for what follows */
  flushHeld() {
    const tables = this.unwritten
    if (!tables?.size) return
    const entries = [...tables]
    tables.clear()
    this.unwritten = undefined
    try {
      this.st.blocks.forEach((b, bi) => {
        if (b.t !== 'tbl' || b.tid === undefined) return
        const want = entries.find(([tid]) => tid === b.tid)?.[1]
        if (want) this.commitTable(bi, [...want])
      })
    } finally {
      this.unwritten = tables
    }
  }

  private unwritten?: Map<number, Set<number>>
  private heldBatch?: { answers: Promise<Answer>[]; noRefocus: boolean; emitted: boolean }

  /** `batched`, and what `fn` did is one step to undo */
  together(fn: () => void) {
    const from = this.history.length
    const prevTag = this.commitTag
    const tag = (this.commitTag = prevTag ?? { kind: 'edit', step: ++this.tick })
    try {
      this.batched(fn)
    } finally {
      this.commitTag = prevTag
    }
    const parts = this.history.splice(from)
    if (parts.length) this.history.push({ ...(parts.length > 1 ? { ...parts[parts.length - 1], group: parts, selBefore: parts[0].selBefore } : parts[0]), step: tag.step })
    if (this.history.length > 500) this.history.shift()
  }

  /**
   * See `batched`: the tables to write, by id, with the paragraphs of each to convert; and the answers to what was
   * written meanwhile, taken in as one (each on its own would go through the whole document again)
   */
  private batch?: { tables: Map<number, Set<number>>; answers: Promise<Answer>[]; noRefocus: boolean }

  selectAll() {
    this.input.selectAll()
  }

  allSelected() {
    return this.input.selectingAll
  }

  /**
   * Deletes a top-level range that spans tables or section breaks: the end paragraphs are joined, everything between
   * goes. A break in the range goes with it, as in Word: the joined paragraph is of the section its end was in (a
   * section's properties stand at its end).
   */
  deleteAcross(s: Pos, e: Pos): Pos | null {
    const whole = this.wholeRange(s, e)
    if (whole) return this.deleteWhole(...whole)
    const a = path(s.pa)
    const b = path(e.pa)
    if (a.length !== 1 || b.length !== 1) return this.deleteCells(s, e)
    if (a[0] >= b[0]) return null
    const first = this.para(s.pa)
    const last = this.para(e.pa)
    if (!first || !last) return null
    if (this.tracking) {
      this.strike(a[0], b[0], s.o, e.o)
      const at = { pa: s.pa, o: Math.min(s.o, plen(this.para(s.pa)!.runs as RRun[])) }
      this.shown({ a: at, f: at })
      return at
    }
    // the other parts of the two, where a page break cuts them: the file has a paragraph whole, so they are in the change
    const firsts = this.partsOf(this.st.blocks, first.pid!, a[0])
    const lasts = this.partsOf(this.st.blocks, last.pid!, b[0])
    const head = firsts.slice(0, firsts.indexOf(first))
    const tail = lasts.slice(lasts.indexOf(last) + 1)
    const [lo, hi] = [a[0] - head.length, b[0] + tail.length]
    // refused with text that is only shown between them: nothing is changed
    if ((head.length || tail.length) && this.st.blocks.slice(a[0] + 1, b[0]).some((x, i) => x.t === 'p' && !this.para(String(a[0] + 1 + i)))) return null
    const between = this.st.blocks.slice(a[0] + 1, b[0]).filter((x): x is Paragraph => x.t === 'p' && x.pid !== undefined)
    // (the marks of a field the range holds only a part of stay, as in any deletion: see `staying`)
    const all = [first, ...between, last].flatMap((p) => p.runs as RRun[])
    const stays = staying(all, s.o, plen(all) - plen(last.runs as RRun[]) + e.o)
    const runs = normalize([...splitRuns(first.runs as RRun[], s.o)[0], ...stays, ...splitRuns(last.runs as RRun[], e.o)[1]])
    const joined = (s.o ? undefined : this.without(first, last, s.pa, runs)) ?? this.join(first, last, runs)
    if (head.length || tail.length) {
      const whole: Paragraph[] = [
        // (what a paragraph is made of is said by its first part)
        ...head.map((p) => ({ ...p, orig: joined.orig, edited: true })),
        joined,
        ...tail.map((p) => ({ ...p, pid: joined.pid, from: joined.from ?? joined.pid, orig: joined.orig, edited: true })),
      ]
      // what is between them goes, and then the text, as in any deletion over paragraphs: in a room that one finds its
      // place beside what someone writes meanwhile in the parts that stay, a change of blocks does not
      this.together(() => {
        let end = hi
        for (let i = b[0] - 1; i > a[0]; i--) if (this.st.blocks[i].t !== 'p') this.replaceBlocks(i, 1, [], { a: s, f: s }), end--
        this.replace(Array.from({ length: end - lo + 1 }, (_, i) => String(lo + i)), whole, { a: s, f: s })
      })
      return s
    }
    this.movesText([first, ...between, last], [[joined.pid!, linesOf([first]).slice(0, s.o) + linesOf([last]).slice(e.o)]], s.o)
    // (the text joined to the first paragraph looks as that one's style says, as when no table was between)
    this.replaceBlocks(a[0], b[0] - a[0] + 1, [joined], { a: s, f: s }, true, true)
    return s
  }

  /** the paragraph whose last part is block `bi`, without its content (one made from `tpl` when there is none) */
  private emptied(bi: number, tpl: Paragraph): Paragraph {
    const b = this.st.blocks[bi]
    if (b?.t !== 'p' || b.pid === undefined) return this.emptyPara(tpl)
    const p = this.partsOf(this.st.blocks, b.pid, bi)[0]
    return marked({ ...p, runs: [], edited: true, ro: undefined, caret: this.lookIn(p, 0) })
  }

  // ---------------------------------------------------------------- paragraph factories

  withRuns(p: Paragraph, runs: RRun[]): Paragraph {
    // (one hidden whole that is edited is there: what was typed, or where the caret is)
    const { gone: _, ...shown } = p
    return { ...shown, runs: runs as Inline[], edited: true, ...(runs.length ? {} : { caret: this.lookIn(p, 0) }) }
  }

  /** the look text goes on in from offset `o` of `p`, in a paragraph with nothing in it: that of a text run and no more (no link, comment or tracked change) */
  private lookIn(p: Paragraph, o: number): Inline | undefined {
    // (not of a content control's prompt: what is typed in the empty paragraph would look like one)
    const near = runAt((p.runs as RRun[]).filter((x) => !x.ph), o) ?? (p.caret || p.pd?.mark ? (this.defaultRun(p) as RRun) : undefined)
    if (!near) return undefined
    const { s, src, d } = outOfLink(near, (p.runs as RRun[]).find((x) => x.t === 'text' && linkOf(x) === undefined)) as Inline & { t: 'text' }
    return { t: 'text', text: '', s, ...(src ? { src } : {}), ...(d ? { d } : {}) }
  }

  private origOf(p: Paragraph): Carried[] {
    return p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  }

  defaultRun(p: Paragraph): Partial<RRun> | undefined {
    const last = p.caret ? undefined : ([...p.runs].reverse().find((r) => r.t === 'text') as RRun | undefined)
    if (last) return { ...last, text: '' }
    // (what is typed is written with what the mark was: the look read from the file says only how that shows)
    const { src, set } = p.pd?.mark ?? {}
    return { t: 'text', s: { sz: p.markSz, font: p.markFont }, ...(src ? { src } : {}), ...(set ? { d: set } : {}), ...p.caret, text: '' } as Partial<RRun>
  }

  linkPast(pa: string, dir: 1 | -1): string | undefined {
    const pid = this.para(pa)?.pid
    // (through parts with nothing in them)
    for (let at = shiftPa(pa, dir), p = this.para(at); p && p.pid === pid; at = shiftPa(at, dir), p = this.para(at)) {
      const runs = (p.runs as RRun[]).filter((x) => rlen(x))
      if (runs.length) return linkOf(runs.at(dir < 0 ? -1 : 0))
    }
    return undefined
  }

  split(p: Paragraph, left: RRun[], right: RRun[], atEnd: boolean): [Paragraph, Paragraph] {
    // (the paragraph mark, and a change of it, stays with the second half)
    const a: Paragraph = { ...this.withRuns(p, left), end: undefined }
    const b: Paragraph = {
      ...p,
      runs: right as Inline[],
      pid: this.nextPid++,
      from: p.from ?? p.pid,
      orig: [],
      edited: true,
      pb: false,
      br: undefined,
      holds: undefined,
      ver: 0,
      caret: right.length ? undefined : this.lookIn(p, plen(left)),
    }
    // (a format picked with nothing typed in it yet goes along)
    if (!right.length && this.pend) b.caret = { t: 'text', text: '', ...b.caret, s: { ...(b.caret as { s?: RunStyle })?.s, ...this.pend.s }, d: { ...(b.caret as { d?: RunSet })?.d, ...this.pend.d } } as Inline
    // The page break before the paragraph stays with its first half, at the start of a paragraph too: what is on its page
    // stays there. The second half is written from the same paragraph of the file, or has the style that sets the break.
    // (Said of every one: whether there is a break to keep away is the engine's to know. A style picked a moment ago
    // has not been answered yet, and of a paragraph a page break in its text cuts, the first part has the property.)
    b.pd = { ...b.pd, pageBreak: false }
    if (atEnd) {
      const next = this.styles.find((s) => s.id === p.sid)?.next
      if (next && next !== p.sid) {
        // (as the style says: what was set on the text of the heading is the heading's)
        b.pd = { ...restyled(b, next), mark: { bare: true } }
        b.sid = next
        b.caret = b.markSz = b.markFont = undefined
      }
    }
    return [a, b]
  }

  carryOver(pas: string[], p: Paragraph, o: number, first: Paragraph, last: Paragraph): [Paragraph, Paragraph] {
    if (!p.holds && !p.bm?.length && !p.orig?.length) return [first, last]
    // (the parts a page break cuts it in are one paragraph: those before are with what is before, those after with the rest)
    const { list, at } = this.container(pas[0])!
    const parts = (from: number, by: 1 | -1, pid: number | undefined) => {
      let k = from
      while (samePara(list[k], { pid } as Paragraph)) k += by
      return list.slice(...(by > 0 ? [from, k] : [k + 1, from + 1])).flatMap((b) => carriedFrom((b as Paragraph).runs))
    }
    const [l, r] = splitRuns(p.runs as RRun[], o)
    const before = [...parts(at - 1, -1, p.pid), ...carriedFrom(l)]
    const after = [...carriedFrom(r), ...parts(at + pas.length, 1, (list[at + pas.length - 1] as Paragraph).pid)]
    // (all of it with what is after an Enter at the start: nothing is left before it)
    const start = !o && !samePara(list[at - 1], p)
    const [a, b] = carriedCut(this.origOf(p), (pid) => (start ? -Infinity : carriedPlace(before, after, pid)))
    if (!b.length) return [first, last]
    return [{ ...first, orig: a, ...(a.length ? {} : { bm: undefined, bmAt: undefined, holds: undefined }) }, { ...last, orig: b, ...(p.holds ? { holds: true } : {}) }]
  }

  join(a: Paragraph, b: Paragraph, runs: RRun[]): Paragraph {
    // (two parts of one, with the page break between them gone: what it carries is there once)
    // (over the edge of a control it is the paragraph outside it: the writer puts the other's text in its control. A
    // range that takes text away with the join is as before)
    const whole = plen(runs as RRun[]) === plen(a.runs as RRun[]) + plen(b.runs as RRun[])
    const into = whole && this.joinedAs(a, b) === 'b' ? b : a
    let all = runs
    const [x, y] = a.cc === b.cc ? [[], []] : apartOf(a.cc?.split(' ') ?? [], b.cc?.split(' ') ?? [])
    const left = into === a ? (y.length ? b : undefined) : x.length ? a : undefined
    // (its runs say where they stand, so that the control is written around them: see `controlsLeft`)
    if (left && whole) {
      const marked = (q: Paragraph) => (q === left ? (q.runs as RRun[]).map((r) => (r.src && !r.in ? { ...r, in: r.src } : r)) : (q.runs as RRun[]))
      all = normalize([...marked(a), ...marked(b)]) as Inline[]
    }
    const p: Paragraph = { ...this.withRuns(into, all), orig: carriedOnce([...this.origOf(a), ...this.origOf(b)]), end: b.end, ...(b.holds ? { holds: true } : {}) }
    // (an Enter at the start taken back: the mark is again the one of the text, which the half without any had its own for)
    const back = !a.runs.length && b.runs.length && a.pd?.mark && a.sid === b.sid && (a.from ?? a.pid) === (b.from ?? b.pid)
    return back ? { ...p, pd: markedAs(p.pd, b.pd?.mark), markSz: b.markSz, markFont: b.markFont } : p
  }

  /** the paragraph that says how `b` looks, when what is typed over all of `a`, at `pa`, and the start of `b` is to look as that */
  private comesTo(a: Paragraph, b: Paragraph, pa: string): Paragraph | undefined {
    // (over the edge of a control the two are joined: see `joinedAs`)
    if (a.pid === b.pid || !seen(b) || this.afterBreak(pa) || !this.sameControls(a, b)) return undefined
    // (the end is behind a page break in its paragraph, and that goes too: what the paragraph is, its first part says)
    return b.br ? this.locate(b.pid!)[0]?.p : b
  }

  /**
   * `b` keeps its look: a heading, an item, plain text. The look of a paragraph is that of its mark, as in Word, and the
   * mark of `a` goes. (With some of `a` left it is `a` that takes text in: see `join`.) A part of a paragraph behind a
   * page break is not a line of its own, and in one that is hidden what is typed would be too. It keeps the id of the
   * first, as `join` does: an Undo puts the line back before what stands there, and in a room the line above may be gone
   * by then. Two made of one by Enter are that one again: a page break of either stays.
   */
  without(a: Paragraph, b: Paragraph, pa: string, runs = b.runs as RRun[]): Paragraph | undefined {
    // (suggested: both are still there, each with its look, and what is put in stands before the mark of `a`)
    const lead = this.tracking ? undefined : this.comesTo(a, b, pa)
    if (!lead) return undefined
    // (nor is it any more what a tracked join gives a look)
    const p: Paragraph = { ...this.withRuns(lead, runs), end: b.end, pid: a.pid, from: b.from ?? b.pid, pd: withPrior(lead.pd, undefined), orig: carriedOnce([...this.origOf(a), ...this.origOf(b)]), ...(a.holds ? { holds: true } : {}) }
    // (a page break put in here is the property of what comes after it: it is not what the line looked like)
    if ((a.from ?? a.pid) !== (b.from ?? b.pid)) return startsPage(a) && a.pd?.pageBreak ? { ...p, pb: true, pd: { ...p.pd, pageBreak: true } } : p
    return { ...p, from: a.from, pb: lead.pb || a.pb, pd: { ...p.pd, pageBreak: lead.pd?.pageBreak || a.pd?.pageBreak } }
  }

  /**
   * What is typed over the start of `b` with all of `a` before it looks as `a` did, as in Word, and stands in `b`: what
   * the style of that one, or its mark, gives another way is said of the text itself. (Suggested, it stands in `a` still:
   * it is said for the time when the mark of that is gone.)
   */
  lookInto(run: RRun, a: Paragraph, b: Paragraph, pa: string): RRun {
    const as = this.client.info?.imported
    if (run.t !== 'text' || (as && SAVES_SOURCE.has(as)) || !this.comesTo(a, b, pa)) return run
    // (text of the file brings what is its own along)
    const own = run.src || (run.d as RunSet | undefined)?.clear
    const d: RunSet = { ...(own ? {} : { clear: true }), ...run.d }
    // (an empty line with no look of its own is plain text of the style alike)
    if (a.sid !== b.sid || a.caret) {
      const [from, style] = [a, b].map((p): RunStyle => {
        const [plain, said] = [this.plainLook(p), ofKey(this.looks, p.sid ?? '')]
        return { ...plain, ...said, font: said?.font ?? plain.font }
      })
      const s = { ...from, ...(run.s as RunStyle) }
      for (const k of ['b', 'i', 'strike', 'caps', 'smallCaps'] as const) if (!!s[k] !== !!style[k]) d[k] ??= !!s[k]
      if ((s.u ?? 'none') !== (style.u ?? 'none')) d.u ??= s.u ?? 'none'
      if ((s.hl ?? 'none') !== (style.hl ?? 'none')) d.hl ??= s.hl ?? 'none'
      if (s.va !== style.va) d.va ??= s.va ?? 'baseline'
      if ((s.spacing ?? 0) !== (style.spacing ?? 0)) d.spacing ??= s.spacing ?? 0
      // (a color of its own may be one of the theme, and is not said by its value)
      if (s.color !== style.color && !(own && s.color !== from.color)) d.color ??= s.color ?? 'auto'
      if (s.sz !== undefined && s.sz !== (style.sz ?? 11)) d.sz ??= s.sz
      if (s.font && s.font !== style.font) d.font ??= fontName(s.font)
    }
    return { ...run, d } as RRun
  }

  // ---------------------------------------------------------------- the edges of content controls

  private controlsOf(pa: string): string[] {
    const c = this.container(pa)
    return c ? controlsAt(c.list, c.at) : []
  }

  /** neither is in a control, by what they say (nearly every paragraph of a file; one made here may be in the one around it) */
  private uncontrolled(a: Paragraph, b: Paragraph): boolean {
    return !a.cc && !b.cc && a.pid! < 1_000_000_000 && b.pid! < 1_000_000_000
  }

  private sameControls(a: Paragraph, b: Paragraph): boolean {
    if (this.uncontrolled(a, b)) return true
    const [x, y] = [a, b].map((p) => this.locate(p.pid!)[0])
    return !x || !y || this.controlsOf(x.pa).join(' ') === this.controlsOf(y.pa).join(' ')
  }

  private joinedAs(a: Paragraph, b: Paragraph): 'a' | 'b' {
    if (this.uncontrolled(a, b)) return 'a'
    const [x, y] = [a, b].map((p) => this.locate(p.pid!)[0])
    return x && y ? joinedAs(a, this.controlsOf(x.pa), b, this.controlsOf(y.pa)) : 'a'
  }

  /** whether a key joins the paragraph at `a` with the one at `b` (see `mayJoinAt`) */
  mayJoin(a: string, b: string): boolean {
    const x = this.container(a)
    const y = this.container(b)
    return !x || !y || x.list !== y.list || mayJoinAt(x.list, x.at, y.at)
  }

  /** Enter in a control of plain text is a line break: such a control holds one paragraph */
  inPlainControl(pa: string): boolean {
    return !!this.controlsOf(pa).pop()?.endsWith('!')
  }

  /**
   * Deletes what a selection over the edge of a control covers, from offset `from` of the first paragraph of `list` to
   * `to` of the last: the two ends stay paragraphs of their own, each in its control, and a control all of which was
   * covered goes. Controls of nothing but the end they are around are joined over, as by a key. Undefined: no edge lies
   * between them.
   */
  deleteApart(list: string[], from: number, to: number): Pos | undefined {
    const chains = list.map((pa) => this.controlsOf(pa).join(' '))
    // (a range that begins and ends in the same controls takes what is between whole: controls in it go with it)
    if (chains[0] === chains[chains.length - 1]) return undefined
    const first = this.para(list[0])!
    const last = this.para(list[list.length - 1])!
    const toEnd = to >= plen(last.runs as RRun[])
    let at: Pos = { pa: list[0], o: from }
    const c = this.container(list[0])
    const lone = !!c && onlyEnds(c.list, c.at, c.at + list.length - 1)
    if (this.tracking) {
      const mark = this.mark()
      // (a mark goes between paragraphs of the same controls, and within a control that is covered whole)
      const whole = (id: string) => {
        const inIt = chains.map((c) => c.split(' ').includes(id))
        const [a, b] = [inIt.indexOf(true), inIt.lastIndexOf(true)]
        return (a > 0 || !from) && (b < list.length - 1 || toEnd)
      }
      const pids = list.map((pa) => this.para(pa)!.pid)
      // (the parts of a paragraph that a page break cuts have one mark, behind the last of them)
      const goes = list.slice(0, -1).map((_, i) => pids[i] !== pids[i + 1] && (lone || chains[i] === chains[i + 1] || apartOf(chains[i].split(' '), chains[i + 1].split(' ')).flat().every((id) => !id || whole(id))))
      this.together(() => list.forEach((pa, i) => this.strikeText(pa, mark, i ? 0 : from, i === list.length - 1 ? to : Infinity, i < list.length - 1 && goes[i], i > 0)))
    } else {
      const all = list.flatMap((pa) => this.para(pa)!.runs as RRun[])
      const stays = staying(all, from, plen(all) - plen(last.runs as RRun[]) + to)
      // (the marks of a field that is cut stay in its paragraph, where the rest of it is: one with its marks in two
      // paragraphs is read as text that cannot be edited)
      const own = new Set(toEnd ? [] : (last.runs as RRun[]))
      const [kept, below] = [stays.filter((r) => !own.has(r)), stays.filter((r) => own.has(r))]
      let head: Paragraph | undefined = this.withRuns(first, normalize([...splitRuns(first.runs as RRun[], from)[0], ...kept]))
      let tail: Paragraph | undefined = this.withRuns(last, normalize([...below, ...splitRuns(last.runs as RRun[], to)[1]]))
      if (!from && !kept.length && !first.br) head = undefined
      if (toEnd) tail = undefined
      // (all of it: one empty line is left, outside the controls where it can be)
      if (!head && !tail) head = this.withRuns(chains[0].length <= chains[chains.length - 1].length ? first : last, [])
      if (!head) at = { pa: list[0], o: 0 }
      // (an end that goes whole leaves what it carries, bookmarks and comments, with the other, as a join does)
      const orig = carriedOnce([...this.origOf(first), ...this.origOf(last)])
      if (!head) tail = { ...tail!, orig }
      else if (!tail) head = { ...head, orig }
      const left = lone && head && tail ? [this.join(head, tail, normalize([...head.runs, ...tail.runs] as RRun[]) as Inline[])] : [head, tail].filter((p): p is Paragraph => !!p)
      this.replace(list, left, { a: at, f: at }, { label: 'delete' })
    }
    this.shown({ a: at, f: at })
    return at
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

  /** the tables and rows made anew by the batch/hold/answer being applied: nothing else has them yet, so more of it is put into them as they are (a long table is copied once, not for each of its cells) */
  private fresh?: { tables: Set<Table>; rows: Set<Table['rows'][number]> }

  /** paragraph location index shared across a batch (`batched`) or remote hold (`hold`), lazily built from `places()` */
  private index?: Map<number, { list: Block[]; index: number; pa: string }[]>

  /** paragraph pids referenced in history/future, lazily cached during `hold()` */
  private historyPids?: Set<number>

  private indexRemoveList(list: Block[], b: Block) {
    if (!this.index || b.t !== 'p' || b.pid === undefined) return
    const locs = this.index.get(b.pid)
    if (!locs) return
    const rest = locs.filter((l) => l.list !== list)
    if (rest.length) this.index.set(b.pid, rest)
    else this.index.delete(b.pid)
  }

  private indexAdd(list: Block[], b: Block, index: number, pa: string) {
    if (!this.index || b.t !== 'p' || b.pid === undefined) return
    const at = { list, index, pa }
    const locs = this.index.get(b.pid)
    if (!locs) this.index.set(b.pid, [at])
    else {
      locs.push(at)
      locs.sort((a, x) => this.cmp(a.pa, x.pa))
    }
  }

  private splice(pa: string, count: number, next: Block[]): Block[] {
    const c = this.container(pa)!
    if (!c.cell) {
      const removed = this.st.blocks.splice(c.at, count, ...next)
      if (this.index) {
        if (next.length === count) {
          for (let i = 0; i < removed.length; i++) {
            const r = removed[i]
            if (r.t === 'p' && r.pid !== undefined) {
              const locs = this.index.get(r.pid)
              if (locs) {
                const rest = locs.filter((l) => !(l.list === this.st.blocks && l.index === c.at + i))
                if (rest.length) this.index.set(r.pid, rest)
                else this.index.delete(r.pid)
              }
            }
          }
          for (let i = 0; i < next.length; i++) this.indexAdd(this.st.blocks, next[i], c.at + i, String(c.at + i))
        } else this.index = undefined
      }
      return this.st.blocks
    }
    const [bi, ri, ci] = c.cell
    const t = this.st.blocks[bi] as Table
    const oldList = c.list
    const blocks = [...oldList]
    blocks.splice(c.at, count, ...next)
    if (this.index) {
      for (const b of oldList) this.indexRemoveList(oldList, b)
      for (let i = 0; i < blocks.length; i++) this.indexAdd(blocks, blocks[i], i, `${bi}.${ri}.${ci}.${i}`)
    }
    const curRow = t.rows[ri]
    let row: Table['rows'][number]
    if (this.fresh?.rows.has(curRow)) {
      curRow.cells[ci] = { ...curRow.cells[ci], blocks }
      row = curRow
    } else {
      const cells = curRow.cells.slice()
      cells[ci] = { ...cells[ci], blocks }
      row = { ...curRow, cells }
      this.fresh?.rows.add(row)
    }
    if (this.fresh?.tables.has(t)) {
      t.rows[ri] = row
      return blocks
    }
    const rows = t.rows.slice()
    rows[ri] = row
    const nt: Table = { ...t, rows }
    this.fresh?.tables.add(nt)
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
      list[k] = { ...b, pid: lastN.pid, from: lastN.from ?? lastN.pid, orig: lastN.orig, edited: true }
      // (nobody edited it: undo and redo of the steps around this one still know it, see `sameNow`)
      this.converted(b, list[k] as Paragraph)
      moved.push([b, list[k] as Paragraph])
    }
    if (moved.length) this.index = undefined
    return moved
  }

  /**
   * The parts of a paragraph a page break cuts say all the same of what it has beside its text: those from `from` on, one
   * way (`by`), say what `now`, the edited one next to them, says. As they were, and as they are.
   */
  private agreeParts(list: Block[], from: number, by: 1 | -1, now: Block | undefined): [Paragraph, Paragraph][] {
    const moved: [Paragraph, Paragraph][] = []
    if (now?.t !== 'p' || now.pid === undefined) return moved
    for (let k = from; samePara(list[k], now); k += by) {
      const b = list[k] as Paragraph
      if (b.orig === now.orig || b.orig?.join() === now.orig?.join()) continue
      const p = (list[k] = { ...b, orig: now.orig, edited: true })
      this.converted(b, p)
      moved.push([b, p])
    }
    return by < 0 ? moved.reverse() : moved
  }

  /** `marked`: `next` says its tracked changes itself. `cuts`: the places of one paragraph it was changed in, in order */
  replace(pas: string[], next: Paragraph[], sel: Sel, opts: ReplaceOpts & { history?: boolean; marked?: boolean; cuts?: Splice[] } = {}): Sel | void {
    let before = pas.map((pa) => this.para(pa)!)
    if (before.some((b) => !b)) return
    if (this.gone.size && !this.unreviewing && (opts.label === 'undo' || opts.label === 'redo')) next = this.stayGone(next)
    if (opts.history !== false && opts.label !== undefined && !TRACKED.has(opts.label) && !this.asMarked && this.untracked()) return
    // (paragraphs that are not neighbours, a command on the whole document: a run of neighbours at a time)
    if (pas.some((pa, i) => i && pa !== shiftPa(pas[0], i))) {
      const runs: number[] = [0]
      for (let i = 1; i < pas.length; i++) if (pas[i] !== shiftPa(pas[i - 1], 1)) runs.push(i)
      this.together(() =>
        runs.forEach((from, k) => {
          const to = runs[k + 1] ?? pas.length
          const some = { a: { pa: pas[from], o: 0 }, f: { pa: pas[to - 1], o: plen(next[to - 1].runs as RRun[]) } }
          this.replace(pas.slice(from, to), next.slice(from, to), some, opts)
        }),
      )
      const last = this.history[this.history.length - 1]
      if (last?.group) (last.selBefore = sel), (last.selAfter = sel)
      this.pendingSel = sel
      this.emitState(sel)
      return sel
    }
    // where in the paragraph what the edit replaces ends: where the caret was, for a letter typed
    const end = opts.keep && plen(before[before.length - 1].runs as RRun[]) - opts.keep[1] + (opts.after ?? 0)
    // suggesting: what the edit takes out stays (deleted), what it puts in is marked inserted
    let trackedCuts: Splice[] | undefined
    const starts = (p: Paragraph) => !!(this.locate(p.pid!)[0]?.p ?? p).pb
    /** takes in the paragraphs that are joined to the last of `next` as a change: with them, this is one edit */
    const widen = () => {
      const [all, was, now] = [[...pas], [...before], [...next]]
      for (let q; (q = this.para(shiftPa(all[all.length - 1], 1))) && goesOn(now[now.length - 1], q); now.push(q)) all.push(shiftPa(all[all.length - 1], 1)), was.push(q)
      ;[pas, before, next] = [all, was, now]
    }
    if (this.tracking && opts.history !== false && !opts.marked && !UNTRACKED.has(opts.label ?? '')) {
      const r = trackEdit(before, next, pas[0], sel, this.input.caret, this.mark(), opts.keep, !this.client.info?.imported)
      trackedCuts = r.cuts
      next = r.next
      sel = r.sel
      if (r.joins) {
        // (the paragraph after a mark deleted before may be one with these now: the last of them all says how that looks)
        const page = starts(r.joins.like)
        widen()
        next = joinedLooks(next, r.joins, page)
      }
      // (what the edit takes out is still there)
      opts = { ...opts, keep: undefined }
      if (next.length === 1 && before.length === 1 && opts.label === 'type') opts = { ...opts, remount: true }
    }
    // (one joined to another as a change starts a page where that one does, and an Enter in that, or taken back, moves it)
    if (opts.history !== false) {
      const now = (p: Paragraph) => ((p = next.find((q) => q.pid === p.pid)!).br ? starts(p) : !!p.pb)
      const [p, b] = [next[next.length - 1], before[before.length - 1]]
      if (p?.end?.k === 'del' && b.end?.k === 'del' && now(p) !== starts(b)) widen()
      next.forEach((q, i) => {
        const [p, b] = [next[i - 1], before[before.findIndex((x) => x.pid === q.pid) - 1]]
        if (p && p.pid !== q.pid && p.end?.k === 'del' && b?.end?.k === 'del' && now(p) !== starts(b)) (next = [...next])[i] = startsAs(q, p, now(p))
      })
    }
    this.backAgain(next)
    if (opts.remount) next = next.map((p) => ({ ...p, ver: (p.ver ?? 0) + 1 }))
    const c = this.container(pas[0])!
    const at = c.at
    // (tracked changes only: what went was put in here, and the mark of a paragraph that was there is as it was)
    const keeps = (p: Paragraph) => this.tracksOnly && before.some((b) => b.pid === p.pid)
    if (opts.history !== false) next = next.map((p, i) => (p.caret && !p.runs.length && emptiedBy(before, p) && !keeps(p) && !(i === 0 && samePara(c.list[at - 1], p)) && !(i === next.length - 1 && samePara(c.list[at + pas.length], before[before.length - 1])) ? marked(p) : p))
    // an empty item typed in with a format just picked: its number or bullet has the look of the mark, which gets it too
    const [p] = next
    if (opts.label === 'type' && opts.history !== false && !this.tracking && pas.length === 1 && next.length === 1 && !p.pb && !before[0].runs.length && p.runs.length && listOf(p))
      next = [{ ...p, pd: marked({ ...p, caret: this.lookIn(p, 0) }).pd }]
    before.forEach((p, i) => this.countParts(c.list, p, at + i))
    const ends = c.cell ? undefined : this.endsAt(at - 1, at)
    const list = this.splice(pas[0], pas.length, next)
    this.succeed(before, next)
    // split paragraphs: trailing page-break parts follow the paragraph that now ends the range
    const moved = this.followParts(list, at + next.length, before[before.length - 1], next[next.length - 1])
    moved.push(...this.agreeParts(list, at + next.length, 1, next[next.length - 1]))
    const lead = this.agreeParts(list, at - 1, -1, next[0])
    // heights: estimate from what was there, remeasure soon
    if (!c.cell) {
      next.forEach((p, i) => this.estimate(before[i] ?? before[0], p, before.length === next.length))
      for (const k of [at - 1, at + next.length]) if (list[k]) this.st.dirty.add(list[k])
      if (at < this.st.frontier) this.st.frontier = Math.max(0, this.st.frontier + next.length - pas.length)
    }
    let stepTag: DocxEditor['commitTag']
    if (opts.history !== false) {
      this.lastCommand.edited()
      const now = Date.now()
      // the last step, and the last part of one made of several (`together`: a selection over a table goes, the letter typed
      // over it comes): what is typed next goes on in that part, since Undo and Redo go by the parts
      const steps: Entry[] = []
      for (let e: Entry | undefined = this.history[this.history.length - 1]; e; e = e.group?.[e.group.length - 1]) steps.push(e)
      const last = steps[steps.length - 1]
      const label = opts.apart ? 'replace' : (opts.label ?? 'edit')
      const selBefore = this.input.caret ?? sel
      // same paragraph, not just same address: a collaborator's edit above can bring another paragraph to that address
      // (and where the last letter left the caret: moved to another place, it starts another step, as in Word)
      const typing = !this.noCoalesce && label === 'type' && last?.label === 'type' && pas.length === 1 && next.length === 1 && last.after.length === 1 && (end === undefined || end === last.selAfter.f.o)
      // (not one step with typing a collaborator's edit of the paragraph came after: undoing it would take theirs along)
      if (typing && last.pas[0] === pas[0] && last.after[0].pid === before[0].pid && now - last.t < 1500 && !this.editedSince(last, last.after)) {
        const keep = last.keep && opts.keep && ([Math.min(last.keep[0], opts.keep[0]), Math.min(last.keep[1], opts.keep[1])] as [number, number])
        this.tick++
        for (const e of steps) {
          e.after = next
          e.selAfter = sel
          e.t = now
          e.at = this.tick
          e.keep = keep
          // (the cuts were those of the first letter, not of all that was typed)
          delete e.trackedCuts
        }
        stepTag = { kind: 'edit', step: steps[0].step ?? last.made ?? last.at! }
      } else {
        let part = 0
        if (before[0].pb) for (let i = at - 1; i >= 0 && sameBlock(list[i], before[0]); i--) part++
        this.history.push({ pas, before, after: next, selBefore, selAfter: sel, label, t: now, at: ++this.tick, made: this.tick, keep: opts.keep, cuts: opts.cuts, ...(trackedCuts ? { trackedCuts } : {}), ...(part ? { part } : {}), ...(this.settling !== undefined ? { move: this.settling } : {}) })
        if (this.history.length > 500 && !this.batch) this.history.shift()
        stepTag = { kind: 'edit', step: this.tick }
      }
      this.future = []
      this.forget()
    }
    if (ends) this.writeEnds(ends, at - 1, at)
    this.commit(pas[0], before, next, opts.want)
    // (with the parts that went to another paragraph, as they were and are: what puts the edit back, a collaboration
    // rebase, puts them back as they were, not with the id they took)
    const over = overAlike(before, next, opts.keep)
    const keep = opts.keep && opts.keep[0] >= 0 ? ([opts.keep[0], moved.reduce((n, [p]) => n + plen(p.runs as RRun[]) + 1, opts.keep[1])] as [number, number]) : undefined
    const was = [...lead.map((m) => m[0]), ...before, ...moved.map((m) => m[0])]
    const now = [...lead.map((m) => m[1]), ...next, ...moved.map((m) => m[1])]
    // (with the parts before it too, the place of the edit is not one in what is said)
    const prevTag = this.commitTag
    if (!prevTag && stepTag) this.commitTag = stepTag
    try {
      this.tell({ kind: 'paras', before: was, next: now, ...(lead.length ? {} : { over, keep, cuts: opts.cuts ?? trackedCuts }) })
    } finally {
      this.commitTag = prevTag
    }
    // a collaborator's paragraphs may come with the look a style had before it changed
    if (opts.label === 'collab') this.catchUp()
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.onDirty?.()
    this.changed()
    // the caret may not move (formatting): refresh the toolbar from the new runs
    this.emitState(sel)
    return sel
  }

  /** says what an edit changed, once it is made */
  private tell(c: DocxCommit) {
    this.asked.made(c)
    this.onCommit?.(c)
  }

  /**
   * Puts `p`, a paragraph `replace` removed on its own, back at address `pa`, where no paragraph next to it can place
   * it (tables on both sides, an emptied cell). Only to revert that removal (a collaboration rebase): no history
   * entry, no commit event. The engine puts it back where it stood.
   */
  restore(pa: string, p: Paragraph) {
    const c = this.container(pa)
    if (!c || p.pid === undefined || c.at > c.list.length) return
    const ends = c.cell ? undefined : this.endsAt(c.at - 1, c.at)
    const list = this.splice(pa, 0, [p])
    if (ends) {
      this.writeEnds(ends, c.at - 1, c.at)
      if (!this.st.heights.has(p)) this.st.heights.set(p, 0)
      this.st.dirty.add(p)
      for (const k of [c.at - 1, c.at + 1]) if (list[k]) this.st.dirty.add(list[k])
      if (c.at < this.st.frontier) this.st.frontier++
    }
    if (c.cell && (this.st.blocks[c.cell[0]] as Table).tid !== undefined) this.commitTable(c.cell[0])
    else this.sendParas(p.pid, [this.specOf(list, this.partsOf(list, p.pid, c.at), c.at)])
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

  /**
   * What the paragraph with these parts, in `list`, is written as: it ends with the section break after it there. (Of a
   * paragraph a page break cuts, the last part says.) `near`: where that part is, or a place before it
   */
  private specOf(list: Block[], parts: Paragraph[], near = 0): ParaSpec {
    const spec = paraSpec(parts)
    // (a part of it alone, as the file has it: the undo of typing in it, after a collaborator put a table at its page break)
    if (parts.length < (this.mostParts.get(spec.pid) ?? 0)) spec.pristine = false
    return { ...spec, keepSect: sectAfter(list, list.indexOf(parts[parts.length - 1], near)) }
  }

  /** the paragraphs a page break cuts that a change had to do with, and how many parts each had */
  private mostParts = new Map<number, number>()

  /** before an edit of `p` in `list`: how many parts it has in the file (Enter, or a table pasted, gives those after it to another paragraph, and an undo may put back the first alone) */
  private countParts(list: Block[], p: Paragraph, at: number) {
    if (p.pid === undefined || p.edited || (!p.pb && !samePara(list[at + 1], p) && !samePara(list[at - 1], p))) return
    const parts = this.partsOf(list, p.pid, at)
    if (paraSpec(parts).pristine && parts.length > (this.mostParts.get(p.pid) ?? 0)) this.mostParts.set(p.pid, parts.length)
  }

  /** the paragraphs that end in blocks [from, to), or before a table there: where, and what each is written to end with (see `sectAfter`) */
  private endsAt(from: number, to: number): Map<number, { at: number; sect: number | boolean }> {
    const { blocks } = this.st
    const out = new Map<number, { at: number; sect: number | boolean }>()
    while (from > 0 && blocks[from]?.t === 'tbl') from--
    for (let i = Math.max(0, from); i < Math.min(to, blocks.length); i++) {
      const b = blocks[i]
      const after = blocks[i + 1]
      if (b.t === 'p' && b.pid !== undefined && !b.ro && !(after?.t === 'p' && after.pid === b.pid)) out.set(b.pid, { at: i, sect: sectAfter(blocks, i) })
    }
    return out
  }

  /**
   * Writes the paragraphs that end in blocks [from, to) and end a section now where they did not (`had`, as `endsAt`
   * gave them), or the other way round: what follows them changed, not they. Each in its place. (Never one that is read
   * only: the model does not hold all of it.)
   */
  private writeEnds(had: ReturnType<DocxEditor['endsAt']>, from: number, to: number) {
    for (const [pid, { at, sect }] of this.endsAt(from, to))
      if (had.has(pid) && had.get(pid)!.sect !== sect) this.sendParas(pid, [this.specOf(this.st.blocks, this.partsOf(this.st.blocks, pid, at), at)])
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
    const tid = c.cell && (this.st.blocks[c.cell[0]] as Table).tid
    if (c.cell && tid !== undefined) {
      const want = structural ? [...before, ...next].map((p) => p.pid!) : []
      if (!this.unwritten || this.batch) return this.commitTable(c.cell[0], want)
      const all = this.unwritten.get(tid) ?? new Set<number>()
      for (const pid of want) all.add(pid)
      this.unwritten.set(tid, all)
      // (the answer to an earlier write says nothing of them any more)
      for (const p of next) this.writtenIn.set(p.pid!, this.writes + 1)
      return
    }
    const list = c.list
    const pids: number[] = []
    next.forEach((p) => p.pid !== undefined && !pids.includes(p.pid) && pids.push(p.pid))
    const places = pids.map((pid) => c.at + next.findIndex((p) => p.pid === pid))
    const remove: number[] = []
    for (const b of before) {
      if (b.pid === undefined || pids.includes(b.pid) || remove.includes(b.pid)) continue
      const still = list.findIndex((x) => x.t === 'p' && (x as Paragraph).pid === b.pid)
      if (still < 0) remove.push(b.pid)
      else if (!places.includes(still)) places.push(still)
    }
    // (in the order they stand in, which is the one they are written in)
    const specs = places.sort((a, b) => a - b).map((k) => this.specOf(list, this.partsOf(list, (list[k] as Paragraph).pid!, k), k))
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
    for (const pid of convert) (this.stale.add(pid), this.askedIn.set(pid, seq))
    this.inflight++
    // Asynchronous conversion must preserve the host control's focus after a format command.
    const noRefocus = this.input.formatting
    // (the look of a table new to the file is taken in by its own id: see `applyResult`)
    const tid = method === 'docx.table' && (op as TableOp).item === undefined ? (op as TableOp).tid : undefined
    const answer = (this.client.call as (m: string, op: EditOp | TableOp) => Promise<EditResult>)(method, op).then((res): Answer => ({ res, seq, ...(tid !== undefined ? { tid } : {}) }))
    // (what is kept back while others' edits come in is kept back whole, a batch in it too: an answer that went before the
    // ones to earlier writes would have its numbers overwritten by theirs)
    const target = this.heldBatch ?? this.batch
    if (!target) return this.answered([answer], noRefocus)
    target.answers.push(answer)
    target.noRefocus ||= noRefocus
  }

  /** takes in the answers to some writes, one after the other, as one */
  private answered(answers: Promise<Answer>[], noRefocus: boolean) {
    void Promise.all(answers)
      .finally(() => (this.inflight -= answers.length))
      .then((all) => {
        const last = all[all.length - 1].seq
        const res = all.length > 1 ? together(all.map((x) => this.overtaken(x.res, x.seq))) : all[0].res
        const looks = all.flatMap(({ res, tid }): Looks => (res.look && tid !== undefined ? [[tid, res.look]] : []))
        // Conversion can change the look after replace's optimistic notification. Use the selection now,
        // after completing the edit, so the toolbar also sees the current history and busy state. The last answer
        // in is told even when it changed nothing (an obsolete one): what is published then is the model as it
        // stands, no longer busy, never the look of an obsolete answer.
        const applied = this.applyResult(res, last, noRefocus, looks)
        if (this.settled) this.toldIn.clear()
        if (applied || this.settled) this.emitState(this.input.sel())
      })
      // (a listener that throws included: reported here, not left as an unhandled rejection)
      .catch((e) => console.error('[office-engine] edit failed', e))
  }

  /**
   * The answer to write `seq` without the conversions of paragraphs written again since. Those are asked for once more
   * where no later write did: the worker converts more than was asked (a cell that moved looks another way), says so
   * once, and a write sent before the editor heard of it would not bring it again.
   */
  private overtaken(res: EditResult, seq: number): EditResult {
    const late = Object.keys(res.blocks).map(Number).filter((pid) => (this.writtenIn.get(pid) ?? 0) > seq)
    if (!late.length) return res
    // (with their markers: those are as old as the conversion, see `applyResult`)
    const blocks = { ...res.blocks }
    const markers = { ...res.markers }
    for (const pid of late) (delete blocks[pid], delete markers[pid])
    this.askAgain(late.filter((pid) => (this.askedIn.get(pid) ?? 0) <= seq))
    return { ...res, blocks, markers }
  }

  /** has the worker convert these paragraphs, as they stand now */
  private askAgain(pids: number[]) {
    if (!pids.length) return
    const places = this.places()
    const tables = new Map<number, number[]>()
    for (const pid of pids) {
      // (gone since: nothing to show)
      const at = places.get(pid)?.[0]
      if (!at) continue
      this.stale.add(pid)
      const bi = path(at.pa)[0]
      const t = this.st.blocks[bi]
      if (t.t === 'tbl' && t.tid !== undefined) (tables.get(bi) ?? tables.set(bi, []).get(bi)!).push(pid)
      else this.sendParas(pid, [this.specOf(at.list, this.partsOf(at.list, pid, at.index), at.index)], [], true)
    }
    for (const [bi, want] of tables) this.commitTable(bi, want)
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
    const held = this.asked.range({ a: s, f: e })
    const quote = held && quoteOf(held.said)
    return held?.text && quote ? { ...held, text: held.text, quote } : null
  }

  /** marks `range` as covered by comment thread `id` (one undo step); false when its text is gone */
  markComment(id: string, range: CommentRange): boolean {
    const sel = this.asked.at(range)
    const r = sel && this.heldParas(sel)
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

  /**
   * The first place of each comment thread the document marks: in the body in document order, then in `others`
   * (headers, footers and notes, which the view has)
   */
  commentPlaces(others: Story[] = []): Map<string, CommentPlace> {
    const out = new Map<string, CommentPlace>()
    const quotes = new Map<string, string>()
    const add = (id: string, text: string) => {
      const q = quotes.get(id)
      if (q !== undefined && q.length >= QUOTE_MAX) return
      quotes.set(id, q === undefined ? text : q + text)
    }
    const para = (p: Paragraph, at: Omit<CommentPlace, 'quote'>) => {
      let o = 0
      const seen = new Set<string>()
      for (const id of p.br?.cm ?? []) if (!out.has(id)) out.set(id, { ...at, o: at.where === 'textbox' ? at.o : o, quote: '' })
      for (const r of p.runs) {
        if (r.cm) {
          for (const id of r.cm) {
            if (!out.has(id)) out.set(id, { ...at, o: at.where === 'textbox' ? at.o : o, quote: '' })
            // paragraphs are joined by a space
            if (!seen.has(id) && quotes.has(id)) add(id, ' ')
            seen.add(id)
            if (r.t === 'text') add(id, r.text)
          }
        }
        o += r.t === 'text' ? r.text.length : 1
      }
    }
    eachParagraph(this.st.blocks, (p, s) => para(p, { pa: s.pa ?? s.at, o: s.box ?? 0, ...(s.box === undefined ? {} : { where: 'textbox' as const }) }))
    for (const story of others) eachParagraph(story.blocks, (p) => para(p, { pa: '', o: 0, where: story.kind, story }))
    for (const [id, place] of out) {
      place.quote = quoteOf(quotes.get(id) ?? '')
    }
    return out
  }

  /** every block of paragraph `pid` (page-break parts) with its address; from the index while many are asked for (`index`) */
  locate(pid: number): Part[] {
    if (!this.batch && !this.unwritten) return partsAt(this.st.blocks, pid)
    this.index ??= this.places()
    return (this.index.get(pid) ?? []).map((l) => ({ ...l, p: l.list[l.index] as Paragraph }))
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
  private applyResult(res: EditResult, seq: number, noRefocus: boolean, looks: Looks = []): boolean {
    const own = !this.fresh
    if (own) this.fresh = { tables: new Set(), rows: new Set() }
    try {
      return this.takeResult(res, seq, noRefocus, looks)
    } finally {
      if (own) this.fresh = undefined
    }
  }

  private takeResult(res: EditResult, seq: number, noRefocus: boolean, looks: Looks): boolean {
    // never rebuild paragraphs under an IME composition: the answer waits for its end (composed)
    if (this.input.isComposing) {
      this.held.push({ res, seq, noRefocus, looks })
      return false
    }
    // written again since: the later write's answer is the one applied
    res = this.overtaken(res, seq)
    const isOld = (of: number | string) => (this.toldIn.get(of) ?? 0) > seq
    const told: (number | string)[] = []
    let touched = false
    // the caret inside a rebuilt paragraph is put back after the render (same offsets: the text is the same)
    const sel = this.input.readSel()
    const rebuilt = new Set<string>()
    // the look of a table new to the file, as it was written
    for (const [tid, look] of looks) {
      const bi = this.st.blocks.findIndex((b) => b.t === 'tbl' && b.tid === tid && !b.look)
      if (bi >= 0) {
        const was = this.st.blocks[bi] as Table
        const t = dressTable({ ...was, look })
        this.estimate(was, t)
        this.st.blocks[bi] = t
        this.index = undefined
        touched = true
      }
    }
    // re-converted paragraphs (style / list changes): only if not edited again meanwhile
    const converted = Object.entries(res.blocks)
    // (many: where each is, found in one pass; a command on a long table gets all of it back)
    const found = converted.length > 8 ? this.places() : undefined
    for (const [k, blocks] of converted) {
      const pid = Number(k)
      this.stale.delete(pid)
      const locs = found ? (found.get(pid) ?? []) : this.locate(pid)
      const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
      if (!locs.length || paras.length !== locs.length) continue
      locs.forEach((l, i) => {
        const was = l.list[l.index] as Paragraph
        const p = { ...paras[i], ...(was.ro ? { ro: true } : {}), cc: was.cc, from: was.from, orig: was.orig, pd: was.pd, edited: was.edited, ver: was.ver, pb: was.pb }
        if (i === 0 && isOld(pid)) Object.assign(p, { marker: was.marker, lst: was.lst })
        this.put(l.pa, p)
        // (the first part starts a page when the file says so: the property set or taken off, another style; the others
        // follow a page break in the text)
        if (i === 0) p.pb = paras[0].pb
        // converted with the styles as they are by now
        this.lookAt.set(p, this.styleGen)
        this.converted(was, p)
        rebuilt.add(l.pa)
      })
      told.push(pid)
      touched = true
    }
    // list numbering changes anywhere in the document. A paragraph converted above but written again since gets its
    // marker with that later write's conversion (the marker it has then may be this one, so it is not in that answer's).
    const inner = new Map<number, EditResult['markers'][number]>()
    const markers = Object.entries(res.markers).filter(([k]) => !isOld(Number(k)))
    const places = markers.length ? this.places() : undefined
    for (const [k, m] of markers) {
      const pid = Number(k)
      const locs = places!.get(pid)
      told.push(pid)
      if (!locs) inner.set(pid, m)
      for (const loc of locs ?? []) {
        const p = loc.list[loc.index] as Paragraph
        if ((loc.list[loc.index - 1] as Paragraph | undefined)?.pid === p.pid) continue
        const q = { ...p, marker: markerIn(m), lst: m?.lst }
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
        this.index = undefined
        touched = true
      }
    // the numbers of the notes, anywhere in the document too
    const notes = Object.entries(res.notes ?? {}).filter(([k]) => !isOld(k))
    for (const [k] of notes) told.push(k)
    if (notes.length)
      for (const [bi, b] of this.st.blocks.entries()) {
        const now = withNotes(b, Object.fromEntries(notes), (was, p) => this.converted(was, p))
        if (now === b) continue
        if (b.t !== 'p') this.renumbered.set(now, this.unnumbered(b))
        else rebuilt.add(String(bi))
        this.estimate(b, now, true)
        this.st.blocks[bi] = now
        this.index = undefined
        touched = true
      }
    for (const of of told) if (!isOld(of)) this.toldIn.set(of, seq)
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
    for (const { res, seq, noRefocus, looks } of this.held.splice(0)) applied = this.applyResult(res, seq, noRefocus, looks) || applied
    if (this.settled) this.toldIn.clear()
    if (applied || this.settled) this.emitState(this.input.sel())
  }

  // ---------------------------------------------------------------- history

  /**
   * current address of the first block of `list` (paragraphs by pid, tables by identity), `empty` for an empty list; undefined
   * when gone. Of a paragraph a page break cuts, the part the others of `list` follow: the very one, else the `part`th
   */
  private whereNow(list: Block[], empty: string, part = 0, at?: string): string | undefined {
    const b = list[0]
    if (!b) return empty
    // (the parts of a command on the whole document: each still at `at`, where a search for every one of them would go
    // through the document as often as it has paragraphs)
    if (this.batch && at !== undefined && list.length === 1 && b.t === 'p' && b.pid !== undefined) {
      const c = this.container(at)
      const x = c?.list[c.at]
      if (x?.t === 'p' && x.pid === b.pid && sameBlock(b, x) && (c!.list[c!.at - 1] as Paragraph | undefined)?.pid !== b.pid && (c!.list[c!.at + 1] as Paragraph | undefined)?.pid !== b.pid) return at
    }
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
    // (a paragraph a page break cuts is one, with all its parts, whichever side has it cut)
    const parts = (blocks: Block[], pid: number) => blocks.filter((x): x is Paragraph => x.t === 'p' && x.pid === pid)
    const here = this.st.blocks.slice(bi, bi + count)
    const kept = list.flatMap((b): Block[] => {
      if (b.t !== 'p' || b.pid === undefined) return [b]
      const now = parts(here, b.pid)
      if (!now.length) return [b]
      const was = parts(from, b.pid)
      if (was.length === now.length && !was.includes(b) && was.every((p, k) => this.sameNow(p, now[k]))) return [b]
      // (once for all its parts in `list`)
      return parts(list, b.pid)[0] === b ? now : []
    })
    return notElsewhere(this.st.blocks, bi, count, kept)
  }

  /** counts the edits of paragraphs, here and by collaborators, to tell which came first */
  private tick = 0
  /** paragraph → when a collaborator last changed it */
  private remoteAt = new Map<number, number>()
  /** when a collaborator last changed anything */
  private remoteLast = 0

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

  /** paragraph → when a collaborator's edit of it last came in, also one of which nothing was left to do here */
  private sentAt = new Map<number, number>()
  /** a collaborator's edits were of these paragraphs, as they sent them (collaboration hook) */
  touchedBy(pids: number[]) {
    if (!pids.length) return
    const t = ++this.tick
    for (const pid of pids) {
      this.sentAt.delete(pid)
      this.sentAt.set(pid, t)
    }
    this.forget()
  }

  /**
   * Whether undo or redo leaves `e` out: a step that joined or split paragraphs, or went over several, when a
   * collaborator changed one of them since. Their text would be there twice, or go.
   */
  private leftOut(e: Entry): boolean {
    if (e.before.length === 1 && e.after.length === 1) return false
    const at = e.at ?? 0
    const pids = [...e.before, ...e.after].map((p) => p.pid!)
    if (!pids.some((pid) => Math.max(this.sentAt.get(pid) ?? 0, this.remoteAt.get(pid) ?? 0, this.stands.get(pid)?.t ?? 0) > at)) return false
    // (one that gave whole paragraphs another look left all their text)
    const same = !e.keep && e.before.length === e.after.length && e.before.every((p, i) => runsText(p.runs as RRun[]) === runsText(e.after[i].runs as RRun[]))
    // (not known in a paragraph a page break cuts)
    const cut = e.before[1]?.pid === pids[0]
    for (const pid of pids) this.stillStands(pid, at, same ? Infinity : pid === pids[0] && !cut ? Math.max(e.keep?.[0] ?? 0, 0) : 0)
    return true
  }
  /**
   * paragraph → when the last step of it that was left out had been made: it still stands, which the steps before it do
   * not know. `head`: how many characters at its start are certain to be as they knew them
   */
  private stands = new Map<number, { t: number; head: number }>()
  /** whether a step after `e` of its paragraph was left out */
  private stoodSince(e: Entry): boolean {
    return e.before.some((p) => (this.stands.get(p.pid!)?.t ?? 0) > (e.at ?? 0))
  }

  private stillStands(pid: number, t: number, head: number) {
    const was = this.stands.get(pid)
    this.stands.delete(pid)
    this.stands.set(pid, { t: Math.max(t, was?.t ?? 0), head: Math.min(head, was?.head ?? Infinity) })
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
   * - before (`had` null): they undid a join of theirs. It has the text it went with, or an older one. It went with their
   *   edit (see `tookAway`), or with ours: two people who both deleted it, and undo one after the other. Theirs brought it
   *   back then, and ours, undone, does not put it in again.
   */
  cameBack(pid: number, now: string, had: Known | null | undefined) {
    const t = ++this.tick
    const went = this.went.get(pid) ?? (had === null ? this.tookOurselves(pid) : undefined)
    if (had === null) had = went && { text: went.text, had: stillIn(went.text, now) }
    const lost = this.back.get(pid)?.lost ?? []
    this.went.delete(pid)
    this.back.delete(pid)
    this.back.set(pid, { t, lost: had?.had.every(Boolean) ? lost : [...lost, { t, ...had }] })
  }

  /** the text paragraph `pid` held when the last step of ours that took it away did so */
  private tookOurselves(pid: number): { text: string } | undefined {
    for (let i = this.history.length - 1; i >= 0; i--) {
      const parts = this.history[i].group ?? [this.history[i]]
      for (let j = parts.length - 1; j >= 0; j--) {
        const { before, after } = parts[j].blocks ?? parts[j]
        const is = (b: Block) => b.t === 'p' && b.pid === pid
        const had = before.filter(is)
        if (had.length && !after.some(is)) return { text: linesOf(had) }
      }
    }
    return undefined
  }

  /** whether paragraph `pid` came back since `t` without all the text it held */
  private lostSince(pid: number | undefined, t: number): boolean {
    return !!this.back.get(pid!)?.lost.some((x) => x.t > t)
  }

  /** those of `pids` a step of the history brings back or takes away */
  inHistory(pids: Iterable<number>): Set<number> {
    const want = new Set(pids)
    const out = new Set<number>()
    if (!want.size) return out
    if (this.unwritten) {
      if (!this.historyPids) {
        const all = (this.historyPids = new Set<number>())
        const add = (e: Entry) => {
          e.group?.forEach(add)
          if (e.whole) add(e.whole)
          for (const list of [e.before, e.after, e.blocks?.before, e.blocks?.after]) for (const b of list ?? []) if (b.t === 'p' && b.pid !== undefined) all.add(b.pid)
        }
        for (const e of [...this.history, ...this.future]) add(e)
      }
      for (const pid of want) if (this.historyPids.has(pid)) out.add(pid)
      return out
    }
    const look = (e: Entry) => {
      e.group?.forEach(look)
      if (e.whole) look(e.whole)
      for (const list of [e.before, e.after, e.blocks?.before, e.blocks?.after]) for (const b of list ?? []) if (b.t === 'p' && want.has(b.pid!)) out.add(b.pid!)
    }
    for (const e of [...this.history, ...this.future]) look(e)
    return out
  }

  /**
   * Drops what is kept of the collaborators' edits for undo and redo that came before every step of the history: no step
   * needs it. (Not all of it when the collaboration ends: the steps are still there, and undone they keep those edits.)
   */
  private forget() {
    if (this.batch || this.unwritten) return
    if (!this.remoteAt.size && !this.sentAt.size && !this.stands.size && !this.back.size && !this.joinedTo.size && !this.went.size) return
    // (a step to redo was made after those to undo, and the next one to redo before the others)
    let oldest = Infinity
    for (const e of [...this.history, ...[...this.future].reverse()]) {
      const made = (e.group ?? [e]).find((x) => x.made !== undefined)?.made
      if (made === undefined) continue
      oldest = made
      break
    }
    for (const at of [this.remoteAt, this.sentAt])
      for (const [pid, t] of at) {
        if (t > oldest) break
        at.delete(pid)
      }
    for (const kept of [this.back, this.joinedTo, this.went, this.stands])
      for (const [pid, { t }] of kept) {
        if (t > oldest) break
        kept.delete(pid)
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

  /**
   * Whether the paragraphs at `pas` are those of `list`, the entry's, as it put them (`sameNow`: nobody edited them
   * since; the worker's reading of what was written may have taken their place, and tell of an object otherwise than
   * what was sent), or hold the text they do, or already the one they go back to in `to`
   */
  private asLeft(pas: string[], list: Paragraph[], to: Paragraph[]): boolean {
    return pas.every((pa, i) => {
      if (this.sameNow(list[i], this.para(pa)!)) return true
      const now = runsText(this.para(pa)!.runs as RRun[])
      return now === runsText(list[i].runs as RRun[]) || to.some((p) => p.pid === list[i].pid && now === runsText(p.runs as RRun[]))
    })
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
    if ((this.batch || this.unwritten) && list.every((b) => b.t === 'p')) {
      for (const b of list) {
        if (b.t !== 'p' || b.pid === undefined) continue
        const now = this.locate(b.pid).map((l) => l.list[l.index])
        if (now.length) out.set(b, now)
      }
      return out
    }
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
    const cuts = e.cuts ?? e.trackedCuts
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
    this.replace([...pas, ...cut.map((_, i) => shiftPa(pas[0], pas.length + i))], back.list, { a: within(sel.a), f: within(sel.f) }, { history: false, label: side === 'before' ? 'undo' : 'redo', want: true, keep: back.list === list && !cut.length ? e.keep : overAll(e), cuts: back.list === list && !cut.length && cuts ? (side === 'before' ? undone(cuts) : cuts) : undefined })
    return this.applied(e, side, back, [...now, ...cut], gone ? parts : undefined)
  }

  /**
   * `list`, to take the place of the blocks `from`, with what others changed since in the text of the paragraphs that is
   * moved between them (`now`: those blocks as they are), where that text goes; undefined: they changed none, or that is
   * not known (collaboration hook)
   */
  withTheirs?: (from: Block[], list: Block[], now: Block[], moving: Moved) => Block[] | undefined

  /** the same for top-level blocks, those of `side` in place of the `n` at `bi` */
  private bringBlocks(e: Entry, side: 'before' | 'after', bi: number, n: number): Entry | undefined {
    const { [side]: list, [side === 'before' ? 'after' : 'before']: from } = e.blocks!
    const now = this.st.blocks.slice(bi, bi + n)
    const last = list[list.length - 1]
    const parts = n ? this.partsAfter(String(bi), n, list) : []
    const back = this.coming(e, list, now)
    const gone = !!last && back.held.some((b) => sameBlock(b, last))
    const cut = gone ? parts : []
    // (converted again, as a paragraph's undo is, and as a collaborator's copy converts what the undo brings: the
    // paragraphs the step held may never have been, a paste's runs as the clipboard gave them)
    let theirs = this.moving && !back.held.length && !back.stayed.size ? this.withTheirs?.(from, list, now, this.moving) : undefined
    // (an empty paragraph that came with a table, which has text of theirs by now: it stays when the table goes)
    const filled = this.moving || back.held.length || back.stayed.size ? [] : now.filter((b) => b.t === 'p' && plen(b.runs as RRun[]) && !list.some((x) => sameBlock(x, b)) && from.some((x) => x.t === 'p' && sameBlock(x, b) && !plen(x.runs as RRun[])))
    if (filled.length) {
      theirs = this.keepCurrent(back.list, from, bi, n)
      for (const b of filled) {
        const i = now.slice(0, now.indexOf(b)).reduce((at, x) => Math.max(at, theirs!.findIndex((y) => sameBlock(x, y)) + 1), 0)
        theirs.splice(i, 0, b)
      }
    }
    if (theirs && notElsewhere(this.st.blocks, bi, n, theirs).length < theirs.length) theirs = undefined
    let next = theirs ?? this.keepCurrent(back.list, from, bi, n).filter((b) => !back.stayed.has(b))
    if (this.gone.size && !this.unreviewing) next = this.stayGone(next)
    // (all it would put in is there, brought back by a collaborator who undid the same deletion: nothing to do, and
    // nothing to redo. A redo would take out what is left of the step, a table without the paragraphs around it)
    if (back.held.length && !theirs && !cut.length && next.length === now.length && next.every((b, i) => b === now[i])) return undefined
    this.replaceBlocks(bi, n + cut.length, next, side === 'before' ? e.selBefore : e.selAfter, false, true)
    // (the step with their text in it, on both sides; without the paragraphs that stay elsewhere, which may have a part of it)
    if (theirs || (e.moved && back.stayed.size && !back.held.length)) return { ...(e.whole ?? e), blocks: { bi, before: next, after: next, [side === 'before' ? 'after' : 'before']: now }, at: ++this.tick }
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

  /**
   * Undo / redo of an entry whose paragraph a collaborator changed since: the paragraph does not go back to what it was
   * (their text would go with it). What the entry typed or deleted is taken back in the paragraph as it is now; where
   * it cannot be told from their change (the same characters, several paragraphs, a look only) the entry is given up.
   * Returns the entry for the other stack: it brings back the paragraph as it is now.
   */
  private rebased(e: Entry, pas: string[], from: Paragraph[], to: Paragraph[], undo: boolean): Entry | undefined {
    const cur = pas.length === 1 && from.length === 1 && to.length === 1 && to[0].pid === from[0].pid ? this.para(pas[0]) : undefined
    if (!cur) return undefined
    // (where a step left out changed the paragraph, or after it, the text may be another's; and so for the steps before this one)
    const left = this.stands.get(cur.pid!)
    const mine = left && textDiff(runsText(from[0].runs as RRun[]), runsText(to[0].runs as RRun[]))
    if (mine) this.stillStands(cur.pid!, left.t, mine.at)
    if (!this.holds(e, from[0], to[0]) || (mine && this.stoodSince(e) && mine.at + Math.max(mine.del, 1) > left.head)) return undefined
    const [now, was, back] = [cur.runs as RRun[], from[0].runs as RRun[], to[0].runs as RRun[]]
    const back2 = e.cuts && rebaseCuts(now, was, back, undo ? undone(e.cuts) : e.cuts)
    const r = e.cuts ? back2 : rebaseRuns(now, was, back)
    if (!r) return undefined
    const next: Paragraph = { ...shapedBack(cur, from[0], to[0]), runs: r.runs as Paragraph['runs'], edited: true }
    const at = { pa: pas[0], o: r.at }
    const sel = { a: at, f: at }
    this.replace(pas, [next], sel, { history: false, label: 'undo', want: true, keep: overAll(e), cuts: back2?.cuts })
    // (from the entry's before to its after, as its cuts are)
    const cuts = back2 && (undo ? undone(back2.cuts) : back2.cuts)
    return { ...e, pas, selBefore: sel, selAfter: sel, at: ++this.tick, keep: overAll(e), trackedCuts: undefined, ...(cuts ? { cuts } : {}) }
  }

  /** after a batch: the caret or selection at `sel`, the state told */
  private shown(sel: Sel) {
    this.pendingSel = sel
    this.emitState(sel)
  }

  // the state published while an entry is applied comes before its move to the other stack: publish again after
  undo() {
    if (this.deciding) return void this.deciding.then(() => this.undo())
    const top = this.history[this.history.length - 1]
    if (top?.waits) this.undoWaiting(top, top.waits)
    else if (!this.settles(false) && !(top && this.unmade(top))) this.undoNow()
  }

  /**
   * Undo of `top`, made while a review waits. It is taken back as if it had never been made: an edit and its undo, each
   * moved past the review, are not nothing (what the edit deleted came back with the marks the review had decided, and the
   * review could not be undone any more).
   */
  private unmade(top: Entry): boolean {
    const step = stepOf(top)
    if (step === undefined || beyondText(top) || !this.history.some((x) => x.waits) || !this.takeStep?.(step)) return false
    this.history.pop()
    this.future.push({ ...top, unmade: true })
    this.shown(top.selBefore)
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
    return true
  }

  private undoNow() {
    this.tagged('undo', () => this.undoStepOf(), this.history[this.history.length - 1])
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  /**
   * Undo of a review that waits for the room. One that was not sent is taken back, as if it had never been asked for;
   * else it is as soon as it is made (see `asIfNever`). Nothing here was made on a document with it, so what is done
   * from now on needs not wait for that. What its command did at once is undone at once.
   */
  private undoWaiting(top: Entry, waits: SentReview) {
    this.history.pop()
    waits.undone = true
    if (this.takeReview?.(waits)) waits.over = true
    let e = top
    if (!onlyWaits(top)) {
      const n = this.future.length
      const did = { ...top, waits: undefined, again: undefined }
      this.history.push(did)
      if (!this.unmade(did)) this.undoNow()
      e = this.future.length > n ? this.future.pop()! : waitsAt(waits, top)
    }
    this.future.push({ ...e, waits, again: top.again })
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  /** redo of that: a review that is still on its way stands again */
  private redoWaiting(top: Entry, waits: SentReview) {
    this.future.pop()
    waits.undone = undefined
    let e = top
    if (!onlyWaits(top)) {
      const n = this.history.length
      this.future.push({ ...top, waits: undefined })
      this.redoNow()
      e = this.history.length > n ? this.history.pop()! : waitsAt(waits, top)
    }
    this.history.push({ ...e, waits, again: top.again })
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  /** `fn` is an undo or redo of `e`: what it does is told as that (see `commitTag`) */
  private tagged(kind: 'undo' | 'redo', fn: () => void, e?: Entry) {
    const was = this.commitTag
    this.commitTag = { kind, step: ++this.stepSeq, of: e && stepOf(e) }
    try {
      fn()
    } finally {
      this.commitTag = was
    }
  }

  dropRedo() {
    this.future.pop()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  redo() {
    if (this.deciding) return void this.deciding.then(() => this.redo())
    const top = this.future[this.future.length - 1]
    if (top?.waits?.undone && !top.waits.over) return this.redoWaiting(top, top.waits)
    // (a step made in what a review decided, which is asked for again and not made yet: it is made in that)
    const first = top && this.sent.find((x) => x.decides && !x.undone && pidsOf(top).some((pid) => x.decides!.has(pid)))
    if (first) {
      // (the key is held: as often as it was asked for, but not where something else was done meanwhile)
      if (first.redos?.top === top) first.redos.n++
      else {
        const asked = (first.redos = { top, n: 1 })
        void first.made?.then(() => {
          if (!first.undone && first.redos === asked && this.future[this.future.length - 1] === top) while (asked.n--) this.redo()
        })
      }
      return
    }
    // (a review of all changes is asked for again as a whole, with what it decides in the file)
    if (!(top?.again?.all && this.shareReview) && this.settles(true)) return
    if (top?.again && this.shareReview) {
      this.redoReview(top)
      this.moving = undefined
      this.forget()
      this.onHistory?.(this.canUndo, this.canRedo)
    } else this.redoNow()
  }

  private redoNow() {
    const top = this.future[this.future.length - 1]
    const was = this.commitTag
    if (top?.unmade) {
      delete top.unmade
      this.commitTag = { kind: 'edit', step: stepOf(top)! }
      try {
        this.redoStepOf()
      } finally {
        this.commitTag = was
      }
    } else this.tagged('redo', () => this.redoStepOf(), top)
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  /**
   * The parts of a group, each through the usual path (`one` takes it from `from` to `to`, where it can). The steps of a
   * move's review go together: where one cannot go (a collaborator changed its paragraph's parts), those of the same
   * move that went are taken `back`, so that the move is never left reviewed at one end. Returns the parts that are
   * still the group's.
   */
  private replayGroup(parts: Entry[], from: Entry[], to: Entry[], one: () => void, back: () => void): Entry[] {
    const failed = new Set<string>()
    const reviewed = new Map(this.gone)
    this.batched(() => {
      const made: { move?: string; entry: Entry }[] = []
      for (const part of parts) {
        const move = part.move
        from.push(part)
        const n = to.length
        one()
        if (to.length > n) made.push({ move, entry: to.pop()! })
        else if (move !== undefined) failed.add(move)
      }
      // (and the moves that have a paragraph in common with one that failed: a step holds its paragraphs whole, so taking
      // one move's steps back would write over what the other's undo put there)
      const pidsOf = (x: Entry) => [...x.before, ...x.after].map((p) => p.pid)
      for (let more = failed.size > 0; more; ) {
        more = false
        const held = new Set(parts.flatMap((x) => (x.move !== undefined && failed.has(x.move) ? pidsOf(x) : [])))
        for (const x of parts)
          if (x.move !== undefined && !failed.has(x.move) && pidsOf(x).some((pid) => held.has(pid))) (failed.add(x.move), (more = true))
      }
      for (const m of made.reverse()) {
        if (m.move === undefined || !failed.has(m.move)) continue
        to.push(m.entry)
        const n = from.length
        back()
        if (from.length > n) from.pop()
      }
    })
    // (the marks of a move that failed were in the document for a moment only: it stays reviewed, see `backAgain`)
    for (const name of failed) if (reviewed.has(name)) this.gone.set(name, reviewed.get(name)!)
    return parts.filter((x) => x.move === undefined || !failed.has(x.move))
  }

  private undoStepOf() {
    const top = this.history.pop()
    const e = top && this.resumed(top, 'after')
    if (!e) return
    if (!e.group) this.unreviewing = e.move !== undefined
    if (e.group) {
      if (e.style) this.restyle(e.style.id, e.style.undo)
      // its parts, last first, each through the usual path
      const kept = this.replayGroup([...e.group].reverse(), this.history, this.future, () => this.undoStepOf(), () => this.redoStepOf())
      if (kept.length || e.settle) this.future.push(kept.length < e.group.length ? { ...e, group: kept.reverse() } : e)
      this.shown(e.selBefore)
      return
    }
    if (e.style) this.restyle(e.style.id, e.style.undo)
    if (e.page) this.repage(e.page.undo)
    if (e.hf) this.rehf(e.hf.undo)
    if (e.blocks && !this.readyBlocks(e, 'before')) return
    if (e.blocks) {
      const at = this.placeOf(e.blocks.after, e.blocks.bi)
      // the blocks were removed by a collaborator: nothing left to undo
      if (!at) return
      // (what comes back never comes between the parts of a paragraph a page break cuts, as when its text was left out)
      if (!at.n) while (this.st.blocks[at.bi]?.t === 'p' && samePara(this.st.blocks[at.bi - 1], this.st.blocks[at.bi] as Paragraph)) at.bi++
      const done = this.bringBlocks(e, 'before', at.bi, at.n)
      if (done) this.future.push(done)
      return
    }
    // a style on its own: no paragraph changed with it
    if (!e.pas.length) return this.styleOnly(e, this.future, e.selBefore)
    if (this.leftOut(e)) return
    const at = this.whereNow(e.after, e.pas[0], e.part, e.pas[0])
    if (at === undefined) return
    const pasAfter = e.after.map((_, i) => shiftPa(at, i))
    // a collaborator changed these paragraphs' structure meanwhile: drop the entry
    if (pasAfter.some((pa, i) => this.para(pa)?.pid !== e.after[i].pid)) return
    if (this.stoodSince(e) || this.editedSince(e, e.after) || !this.asLeft(pasAfter, e.after, e.before)) {
      const cur = pasAfter.map((pa) => this.para(pa)!)
      const back = this.rebased(e, pasAfter, e.after, e.before, true)
      if (back) this.future.push({ ...back, before: [this.para(pasAfter[0])!], after: cur })
      return
    }
    const done = this.bring(e, 'before', pasAfter.length ? pasAfter : [at])
    if (done) this.future.push(done)
  }

  /**
   * A review of moves made in a room is not put back as it was made: what else the command did is, and the review is
   * asked for again, to be made in the room's order (see `settleSent`).
   */
  private redoReview(top: Entry) {
    if (top.again?.all) {
      this.future.pop()
      this.sendReview([], top.again.accept, undefined, true, { key: top.again.all, scope: this.collectScope(), rest: top.again.rest ?? !!top.settle }).decides = new Set(pidsOf(top))
      return
    }
    const rest = (top.group ?? [top]).filter((x) => x.move === undefined)
    this.future.pop()
    let done: Entry | undefined
    if (rest.length) {
      const n = this.history.length
      this.future.push(rest.length > 1 ? { ...rest[rest.length - 1], group: rest, selBefore: rest[0].selBefore } : rest[0])
      this.redoStepOf()
      if (this.history.length > n) done = this.history[this.history.length - 1]
    }
    // (what `reviewAll` decided in the file is part of the step still)
    if (top.settle) {
      if (done) done.settle = top.settle
      else this.history.push((done = { ...top, again: undefined, move: undefined, group: [] }))
    }
    this.sendReview(top.again!.moves, top.again!.accept, done, true)
  }

  private redoStepOf() {
    const top = this.future.pop()
    const e = top && this.resumed(top, 'before')
    if (!e) return
    if (!e.group) this.unreviewing = e.move !== undefined
    if (e.group) {
      if (e.style) this.restyle(e.style.id, e.style.redo)
      const kept = this.replayGroup(e.group, this.future, this.history, () => this.redoStepOf(), () => this.undoStepOf())
      if (kept.length || e.settle) this.history.push(kept.length < e.group.length ? { ...e, group: kept } : e)
      this.shown(e.selAfter)
      return
    }
    if (e.style) this.restyle(e.style.id, e.style.redo)
    if (e.page) this.repage(e.page.redo)
    if (e.hf) this.rehf(e.hf.redo)
    if (e.blocks && !this.readyBlocks(e, 'after')) return
    if (e.blocks) {
      const at = this.placeOf(e.blocks.before, e.blocks.bi)
      if (!at) return
      const done = this.bringBlocks(e, 'after', at.bi, at.n)
      if (done) this.history.push(done)
      return
    }
    if (!e.pas.length) return this.styleOnly(e, this.history, e.selAfter)
    if (this.leftOut(e)) return
    const at = this.whereNow(e.before, e.pas[0], e.part, e.pas[0])
    if (at === undefined) return
    const pasNow = e.before.map((_, i) => shiftPa(at, i))
    if (pasNow.some((pa, i) => this.para(pa)?.pid !== e.before[i].pid)) return
    if (this.stoodSince(e) || this.editedSince(e, e.before) || !this.asLeft(pasNow, e.before, e.after)) {
      const cur = pasNow.map((pa) => this.para(pa)!)
      const again = this.rebased(e, pasNow, e.before, e.after, false)
      if (again) this.history.push({ ...again, before: cur, after: [this.para(pasNow[0])!] })
      return
    }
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

  /**
   * Deletes a selection from a cell to another, or into a table or out of it: the cells it takes are emptied, and stay;
   * the text outside goes, with the tables between. `s` before `e`; null: that text cannot go, and nothing did.
   * Suggesting: all of that is marked deleted, as with a selection over whole tables.
   */
  private deleteCells(s: Pos, e: Pos): Pos | null {
    const taken = this.cellsTaken({ a: s, f: e })
    if (!taken.length) return null
    const [lo, hi] = [path(s.pa)[0], path(e.pa)[0]]
    const [a, b] = [s, e].map((p) => !p.pa.includes('.'))
    const { bi, cells } = taken[0]
    const caret = () => {
      const at = a ? s : { pa: this.firstIn(`${bi}.${cells[0].join('.')}`) ?? s.pa, o: 0 }
      this.shown({ a: at, f: at })
      return at
    }
    if (this.tracking) {
      if (!this.formatParas({ a: s, f: e })?.pas.some((pa) => seen(this.para(pa)!))) return null
      // (the last first: a table between that goes takes a block with it)
      this.together(() => {
        if (!b) this.strikeCells(hi, taken[taken.length - 1].cells)
        const [from, to] = [a ? lo : lo + 1, b ? hi : hi - 1]
        if (from <= to) this.strike(from, to, a ? s.o : 0, b ? e.o : Infinity)
        if (!a && lo < hi) this.strikeCells(lo, cells)
      })
      return caret()
    }
    // the text outside: from the start of the paragraph after the one table to the end of the last before the other
    const out: number[] = []
    for (let i = a ? lo : lo + 1; i <= (b ? hi : hi - 1); i++) if (this.para(String(i))) out.push(i)
    const [i, j] = [out[0], out[out.length - 1]]
    const from = a ? s : { pa: String(i), o: 0 }
    const to = b ? e : { pa: String(j), o: plen(this.para(String(j))?.runs as RRun[] | undefined ?? []) }
    let done = true
    const breaks = this.st.blocks.slice(lo, hi).filter((x) => x.t === 'sect')
    this.together(() => {
      const n = this.st.blocks.length
      if (out.length) {
        if (from.pa === to.pa || this.span(from.pa, to.pa)) from.pa === to.pa && from.o === to.o ? undefined : opDelete(this, { a: from, f: to })
        else done = !!this.deleteAcross(from, to)
      }
      if (!done) return
      // (a table right beside one the selection ends in, with no text between, goes too)
      const after = this.st.blocks.length - n
      for (let k = hi - 1; k > lo; k--) if (!(k >= i && k <= j) && this.st.blocks[k > j ? k + after : k].t === 'tbl') this.replaceBlocks(k > j ? k + after : k, 1, [], { a: s, f: s })
      // (a break the selection goes over, with no text on one side of it)
      for (const x of breaks) if (this.st.blocks.includes(x)) this.replaceBlocks(this.st.blocks.indexOf(x), 1, [], { a: s, f: s })
      const moved = this.st.blocks.length - n
      // (the last first: what goes between the two is after the first)
      for (const { bi, cells } of [...taken].reverse()) this.emptyTaken(bi === lo ? bi : bi + moved, cells)
    })
    if (!done) return null
    return caret()
  }

  /** the first paragraph that takes text in the cell `cell` (`bi.ri.ci`): one that is seen, where there is one */
  private firstIn(cell: string): string | undefined {
    const [bi, ri, ci] = path(cell)
    const pas = (this.tableAt(bi)?.rows[ri]?.cells[ci]?.blocks ?? []).map((_, pi) => `${cell}.${pi}`).filter((pa) => this.para(pa))
    return pas.find((pa) => seen(this.para(pa)!)) ?? pas[0]
  }

  /**
   * Empties cells of the table at `bi`: each as when its text is selected and deleted, but that what is left is a
   * paragraph that is seen (in one of hidden text, what is typed would be hidden too). What is read only in one stays,
   * with the cell.
   */
  private emptyTaken(bi: number, cells: [ri: number, ci: number][]) {
    const tables = new Map<string, Paragraph>()
    for (const [ri, ci] of cells) {
      const cell = this.tableAt(bi)!.rows[ri].cells[ci]
      const pas = cell.blocks.map((_, pi) => `${bi}.${ri}.${ci}.${pi}`)
      if (cell.blocks.some((b, pi) => b.t === 'p' && !this.para(pas[pi]))) continue
      const paras = cell.blocks.filter((b): b is Paragraph => b.t === 'p')
      const k = paras.findIndex(seen)
      const last = paras[paras.length - 1]
      // (a cell with a table in it: that goes with the rest)
      if (paras.length < cell.blocks.length) tables.set(`${ri}:${ci}`, k < 0 ? unhidden(this.cellPara(cell)) : this.cellPara({ blocks: [paras[k]] }))
      else if (k) {
        const at = { pa: pas[0], o: 0 }
        const left = k < 0 ? unhidden(this.cellPara(cell)) : { ...this.withRuns(paras[k], []), orig: paras.flatMap((p) => this.origOf(p)), end: last.end }
        this.replace(pas, [left], { a: at, f: at }, { want: true })
      } else if (paras.length > 1 || !blankPara(last)) opDelete(this, { a: { pa: pas[0], o: 0 }, f: { pa: pas[pas.length - 1], o: plen(last.runs as RRun[]) } })
    }
    if (!tables.size) return
    const t = this.tableAt(bi)!
    const put = (c: TableCell, at: string) => (tables.has(at) ? { ...c, blocks: [tables.get(at)!] } : c)
    this.putTable(bi, t, { ...t, rows: t.rows.map((row, ri) => ({ ...row, cells: row.cells.map((c, ci) => put(c, `${ri}:${ci}`)) })) }, 0, 0)
  }

  // ---------------------------------------------------------------- formatting

  pendingStyle(): Partial<RRun> | undefined {
    return this.pend ? ({ s: this.pend.s, d: this.pend.d } as Partial<RRun>) : undefined
  }

  clearPending() {
    this.pend = null
  }

  /** its style, and which look that has by now */
  styleKey(p: Paragraph): string {
    const id = p.sid || (this.styles.find((x) => x.canon === 'normal')?.id ?? '')
    return `${id}:${this.changedAt.get(id) ?? 0}`
  }

  private selectedParas(sel: Sel): { pas: string[]; s: { pa: string; o: number }; e: { pa: string; o: number } } | null {
    const [s, e] = ordered(this, sel)
    const whole = this.wholeRange(s, e)
    const pas = whole ? this.parasIn(...whole) : s.pa === e.pa ? (this.para(s.pa) ? [s.pa] : null) : this.span(s.pa, e.pa)
    return pas ? { pas, s, e } : null
  }

  /**
   * The paragraphs of a text that is held (`asked`). It is no selection any more once a table came into it, or text
   * before all that was selected: then they are those from its start to its end, in cells too.
   */
  heldParas(sel: Sel): NonNullable<ReturnType<DocxEditor['selectedParas']>> {
    const r = this.selectedParas(sel)
    if (r) return r
    const [s, e] = ordered(this, sel)
    const [lo, hi] = [path(s.pa)[0], path(e.pa)[0]]
    return { pas: this.parasIn(lo, hi).filter((pa) => this.cmp(pa, s.pa) >= 0 && this.cmp(pa, e.pa) <= 0), s, e }
  }

  /**
   * The cells a selection takes whole, with their table: of one from a cell to another those between the two, as they are
   * tinted; of one that goes into a table, or out of it, all from that end of the table to the cell. (One that ends at the
   * start of a cell takes nothing of that one, as with a paragraph.) None: it is of text in one cell, or outside tables,
   * where a table between goes with the text.
   */
  private cellsTaken(sel: Sel): { bi: number; cells: [ri: number, ci: number][] }[] {
    const [s, e] = ordered(this, sel)
    const [a, b] = [path(s.pa), path(e.pa)]
    if (a.length < 4 && b.length < 4) return []
    const r = this.cellRange(sel)
    if (r) return r.cells > 1 ? [{ bi: r.bi, cells: cellsIn(r.t, r.rect).map((c) => [c.ri, c.ci]) }] : []
    if (this.wholeRange(s, e)) return []
    const upTo = ([bi, ri, ci]: number[], keep: (i: number, at: number) => boolean) => {
      const t = this.tableAt(bi)
      const all = t?.rows.flatMap((row, i) => row.cells.map((_, j): [number, number] => [i, j])) ?? []
      const at = all.findIndex(([i, j]) => i === ri && j === ci)
      // (not those of a hidden row: see `cellsIn`)
      return { bi, cells: all.filter(([r], i) => keep(i, at) && (r === ri || !isHidden(t!.rows[r]))) }
    }
    return [...(a.length < 4 ? [] : [upTo(a, (i, at) => i >= at)]), ...(b.length < 4 ? [] : [upTo(b, (i, at) => (e.o || b[3] ? i <= at : i < at))])]
  }

  /**
   * What a format goes to: the text selected, and where the selection goes over tables or cells, the paragraphs outside
   * them and those of the cells it takes, one after the other.
   */
  private formatParas(sel: Sel): ReturnType<DocxEditor['selectedParas']> {
    const one = this.selectedParas(sel)
    if (one) return one
    const [s, e] = ordered(this, sel)
    const taken = this.cellsTaken(sel)
    const inside = new Map(taken.map((x) => [x.bi, new Set(x.cells.map(([ri, ci]) => `${x.bi}.${ri}.${ci}`))]))
    const [lo, hi] = [path(s.pa)[0], path(e.pa)[0]]
    const pas = this.parasIn(lo, hi).filter((pa) => {
      const cells = inside.get(path(pa)[0])
      return cells ? cells.has(pa.slice(0, pa.lastIndexOf('.'))) : this.cmp(pa, s.pa) >= 0 && this.cmp(pa, e.pa) <= 0
    })
    if (!pas.length) return null
    const last = pas[pas.length - 1]
    return { pas, s: pas[0] === s.pa && !inside.has(lo) ? s : { pa: pas[0], o: 0 }, e: last === e.pa && !inside.has(hi) ? e : { pa: last, o: plen(this.para(last)!.runs as RRun[]) } }
  }

  /**
   * The paragraphs a paragraph command (alignment, style, list, indent) changes. A triple click, or Shift+↓ from the
   * start of a line, ends the selection at the start of the next paragraph: nothing of that one is selected. (All of
   * the document is, an empty last paragraph too.)
   */
  private commandParas(sel: Sel): string[] | null {
    const r = this.formatParas(sel)
    if (!r) return null
    // (an empty paragraph that ends the cells selected is selected)
    const cell = this.cellsTaken(sel).some((x) => r.e.pa.startsWith(`${x.bi}.`))
    return this.withParts(r.pas.length > 1 && !r.e.o && !cell && !this.input.selectingAll ? r.pas.slice(0, -1) : r.pas)
  }

  /**
   * `pas` with the other parts of those a page break cuts: they are one paragraph, with one format in the file, that of
   * its first part.
   */
  private withParts(pas: string[]): string[] {
    const out: string[] = []
    const pid = (pa: string) => this.para(pa)?.pid
    pas.forEach((pa, i) => {
      const id = pid(pa)
      // (the parts between two of `pas` are among them)
      const from = out.length
      if (!i || pid(pas[i - 1]) !== id) for (let at = shiftPa(pa, -1); path(at).at(-1)! >= 0 && pid(at) === id; at = shiftPa(at, -1)) out.splice(from, 0, at)
      out.push(pa)
      if (i === pas.length - 1 || pid(pas[i + 1]) !== id) for (let at = shiftPa(pa, 1); pid(at) === id; at = shiftPa(at, 1)) out.push(at)
    })
    return out
  }

  format(s: Partial<RunStyle>, d: RunSet, opts: { want?: boolean; fit?: (run: RRun, d: object) => object; look?: (p: Paragraph, run: RRun, s: object) => object } = {}) {
    const sel = this.input.sel()
    if (!sel) return
    s = everyScript(s)
    if (collapsed(sel)) {
      const at = this.input.placed(sel).a
      const p = this.para(at.pa)
      const less = p ? this.unmarked(at.pa, p, lookTyped(this, at) ?? (p.caret && (this.defaultRun(p) as RRun)), d) : d
      this.pend = { s: { ...(this.pend?.s ?? {}), ...unseen(s, d, less, ofKey(this.marks, p?.sid ?? '')) }, d: { ...(this.pend?.d ?? {}), ...less }, at }
      // (chosen for what is typed next: nothing is edited, and F4 has nothing older to do)
      this.forgetCommand()
      this.input.restore(sel)
      this.emitState(sel)
      return
    }
    const r = this.formatParas(sel)
    if (!r) return
    const next = r.pas.map((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      const said = (run: RRun) => (opts.fit ? opts.fit(run, d) : d)
      const fit = (run: RRun) => this.unmarked(pa, p, run, said(run))
      const look = (run: RRun) => unseen(opts.look ? opts.look(p, run, s) : s, said(run), fit(run), ofKey(this.marks, p.sid ?? ''))
      return this.withRuns(p, formatRange(p.runs as RRun[], a, b, s, d, fit, look))
    })
    this.replace(r.pas, next, sel, { label: 'format', want: opts.want })
  }

  /**
   * What is written to give `run` of the paragraph `p` at `pa` the marks `d`: one taken off that no style gives it leaves
   * nothing on it (see marks.ts). Where that is not known, or in a table whose style has the mark somewhere, "off" is said.
   */
  private unmarked(pa: string, p: Paragraph, run: RRun | undefined, d: RunSet): RunSet {
    const { eq, math, note } = (run ?? {}) as { eq?: boolean; math?: object; note?: unknown }
    const styled = ofKey(this.marks, p.sid ?? '')
    if (styled === undefined || eq || math || note) return d
    const t = this.st.blocks[path(pa)[0]]
    return unsaid(d, [styled, t.t === 'tbl' && t.look?.marks, (run?.s as RunStyle | undefined)?.cst, linkOf(run) !== undefined && 'u'].filter(Boolean).join(' '))
  }

  /** every run a point larger or smaller than it is, by its own size (Ctrl+] and Ctrl+[ of Word) */
  growFont(d: 1 | -1) {
    const sel = this.input.sel()
    const base = this.state()?.sz
    const next = (sz: number) => Math.max(1, Math.min(400, sz + d))
    if (!sel || base === undefined) return
    if (collapsed(sel)) return this.setSize(next(base))
    const r = this.selectedParas(sel)
    if (!r) return
    const paras = r.pas.map((pa, i) => {
      const p = this.para(pa)!
      const own = p.markSz ?? this.defaultSz ?? base
      return this.withRuns(p, mapRange(p.runs as RRun[], i === 0 ? r.s.o : 0, i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[]), (x) => {
        if (!untaken(x)) return x
        const sz = next((x.s ? wholeLook(x.s as RunStyle).sz : undefined) ?? own)
        return formatted(x, everyScript({ sz }), { sz })
      }))
    })
    this.replace(r.pas, paras, sel, { label: 'format' })
  }

  /** what a change of case goes to: the text a format does, or with a caret the word it is in */
  private caseRange(sel: Sel): ReturnType<DocxEditor['selectedParas']> {
    if (!collapsed(sel)) return this.formatParas(sel)
    const { pa, o } = sel.a
    const word = wordAt((this.para(pa)?.runs ?? []) as RRun[], o)
    return word ? { pas: [pa], s: { pa, o: word[0] }, e: { pa, o: word[1] } } : null
  }

  /** Shift+F3: lower case, Each Word, UPPER CASE, from what the text is */
  changeCase() {
    const sel = this.input.sel()
    const r = sel && this.caseRange(sel)
    if (!r) return
    const text = r.pas.map((pa, i) => caseText(this.para(pa)!.runs as RRun[], i ? 0 : r.s.o, i < r.pas.length - 1 ? Infinity : r.e.o)).join(' ')
    const to = nextCase(text)
    if (to) this.setCase(to)
  }

  /**
   * The letters of what is selected, or of the word at the caret, in case `to`: each run keeps its look. One step. Only
   * the words that change are replaced, so that nothing else (a field, a note's reference, text marked deleted) is
   * touched; with Track changes on, each is a deletion and an insertion, but in the author's own insertion.
   */
  setCase(to: LetterCase) {
    const sel = this.input.sel()
    const r = sel && this.caseRange(sel)
    if (!sel || !r) return
    const after = { a: { ...sel.a }, f: { ...sel.f } }
    const mark = this.mark()
    const lang = (x: RRun) => (x.s as RunStyle | undefined)?.lang ?? this.autoFormat.lang
    // (one replace per paragraph, with the places of its words: what a collaborator does meanwhile between them stays)
    const changes: { pa: string; next: Paragraph; cuts: Splice[]; keep?: [number, number] }[] = []
    r.pas.forEach((pa, i) => {
      const p = this.para(pa)!
      if (p.ro) return
      const runs = p.runs as RRun[]
      const notes = this.noteMarks(p)
      const edits = recase(runs, i ? 0 : r.s.o, i < r.pas.length - 1 ? plen(runs) : r.e.o, to, lang).edits.filter((e) => !notes.some((m) => e.a < m.end && e.b > m.at))
      if (!edits.length) return
      // (the runs cut where each word starts and ends: every other piece is a word)
      const pieces = cutRuns(runs, edits.flatMap((e) => [e.a, e.b]))
      const out: RRun[] = []
      const cuts: Splice[] = []
      const moved: { a: number; b: number; grown: number; text: number }[] = []
      pieces.forEach((piece, n) => {
        if (!(n % 2)) {
          for (const x of piece) out.push(x)
          return
        }
        const e = edits[(n - 1) / 2]
        const x = piece[0] as RRun & { tc?: TrackMark }
        // (the author's own insertion is changed where it is: rejecting it takes it away all the same)
        const tracked = this.tracking && !(x.tc?.k === 'ins' && x.tc.author === mark.author)
        if (tracked) for (const y of piece as (typeof x)[]) out.push({ ...y, tc: { ...mark, k: 'del', ...(y.tc ? { ins: y.tc } : {}) } } as RRun)
        out.push({ ...x, text: e.text, tc: tracked ? mark : x.tc } as RRun)
        const was = e.b - e.a
        cuts.push(tracked ? [e.b, 0, e.text.length] : [e.a, was, e.text.length])
        moved.push({ a: e.a, b: e.b, grown: e.text.length - (tracked ? 0 : was), text: e.text.length })
      })
      // (the ends of the selection stay with the letters they were between)
      for (const end of [after.a, after.f]) {
        if (end.pa !== pa) continue
        let by = 0
        for (const m of moved) {
          // (behind the word: by what it grew. In it: as far into the new letters, which stand last)
          if (end.o >= m.b) by += m.grown
          else if (end.o > m.a) by += m.grown + (m.b - m.a) - m.text + Math.min(end.o - m.a, m.text) - (end.o - m.a)
        }
        end.o += by
      }
      // (what a tracked change takes out is still there: there is nothing to keep count of)
      const [first, last] = [edits[0], edits[edits.length - 1]]
      const keep: [number, number] | undefined = this.tracking || cuts.length > 1 ? undefined : [first.a, plen(runs) - last.b]
      changes.push({ pa, next: this.withRuns(p, normalize(out) as Inline[]), cuts, keep })
    })
    if (!changes.length) return
    this.together(() => {
      for (const { pa, next, cuts, keep } of changes) this.replace([pa], [next], after, { label: 'case', keep, cuts, marked: true })
    })
  }

  toggle(key: 'b' | 'i' | 'u' | 'strike') {
    const st = this.state()
    const on = !(st && st[key])
    if (key === 'u') this.format({ u: on ? 'single' : 'none' }, { u: on ? 'single' : 'none' })
    else this.format({ [key]: on }, { [key]: on })
  }

  /** superscript or subscript on; off, also where the text has it from its style */
  toggleScript(kind: 'sup' | 'sub') {
    const on = this.state()?.va !== kind
    this.format({ va: on ? kind : undefined }, { va: on ? kind : 'baseline' })
  }

  setFont(name: string) {
    this.format({ font: cssFont(name) }, { font: name })
  }

  setSize(sz: number) {
    this.format({ sz }, { sz })
  }

  /** null: the automatic color, also on text whose style has one */
  setColor(c: string | null) {
    this.format({ color: c ?? undefined }, { color: c ?? 'auto' })
  }

  /** null: no highlight, also on text whose style has one */
  setHighlight(c: string | null) {
    this.format({ hl: c ?? undefined, shd: undefined }, { hl: c ?? 'none' })
  }

  /** how text of `p` looks with nothing set on it, until the engine has said: as the list of styles shows the paragraph's */
  private plainLook(p: Paragraph | undefined): RunStyle {
    const style = this.styles.find((x) => (p?.sid ? x.id === p.sid : x.canon === 'normal'))?.preview
    return { b: undefined, i: undefined, u: undefined, strike: undefined, dstrike: undefined, hl: undefined, shd: undefined, va: undefined, caps: undefined, smallCaps: undefined, spacing: undefined, color: style?.color, sz: style?.sz ?? this.defaultSz, font: cssFont(style?.font ?? '') || this.defaultFont, ...(style?.b ? { b: true } : {}), ...(style?.i ? { i: true } : {}) }
  }

  /**
   * Takes away what is set on the text itself: it looks as its paragraph style gives it. A link keeps the look of one.
   * (Said twice, `clear` and each property: a copy of a shared document that does not know `clear` does the most of it.)
   */
  clearFormat() {
    const none: RunSet = { clear: true, b: null, i: null, u: null, strike: null, caps: null, smallCaps: null, spacing: null, color: null, sz: null, font: null, hl: null, va: null }
    const { color: _color, u: _u, ...inLink } = none
    const sel = this.input.sel()
    this.format(this.plainLook(sel ? this.para(sel.a.pa) : undefined), none, {
      want: true,
      fit: (run, d) => {
        // (a note's mark, an equation: see `untaken`)
        const { note, eq, math } = run as RRun & { note?: unknown; eq?: boolean; math?: object }
        if (note) return { ...d, clear: 'note' }
        if (eq || math) return { ...d, clear: 'math' }
        return linkOf(run) === undefined ? d : { ...inLink, clear: 'link' }
      },
      look: (p, run) => {
        const { color, u, ...s } = this.plainLook(p)
        return linkOf(run) === undefined ? { ...s, color, u } : s
      },
    })
  }

  /** the numbered item the caret, or the start of the selection, is in, when its number is not 1 already */
  restartable(sel = this.input.sel()): string | undefined {
    if (!sel) return undefined
    let { pa } = ordered(this, sel)[0]
    for (let p = this.para(pa); p; pa = shiftPa(pa, -1)) if (path(pa).pop() === 0 || !samePara(this.container(pa)?.list[this.container(pa)!.at - 1], p)) break
    const p = this.para(pa)
    return listOf(p) === 'number' && p!.pid !== undefined && p!.marker?.num?.n !== 1 ? pa : undefined
  }

  /**
   * "Restart at 1": that item is the first of a new list, and those after it in the same list are items of it too (as in
   * Word: it holds when the first one goes). What a restart after it, or another list, has stays.
   */
  restartList() {
    const sel = this.input.sel()
    const pa = this.restartable(sel)
    if (!sel || !pa || this.untracked()) return
    const p = this.para(pa)!
    const all = this.parasIn(0, this.st.blocks.length - 1)
    const id = this.listIds(all)()
    const pas = all.slice(all.indexOf(pa)).filter((x) => {
      const q = this.para(x)!
      return x === pa || (q.pid !== undefined && listOf(q) && q.marker?.list === p.marker?.list && q.pd?.restart?.id === p.pd?.restart?.id)
    })
    // (one that was pasted keeps its kind of number, and counts apart from the document's)
    const { fmts, apart } = p.pd?.restart ?? {}
    const restart = { id, lvl: levelOf(p), ...(fmts ? { fmts } : {}), ...(apart !== undefined ? { apart } : {}) }
    this.replace(pas, pas.map((x) => ({ ...this.para(x)!, pd: { ...this.para(x)!.pd, restart }, edited: true })), sel, { label: 'para', want: true })
  }

  /** gives ids for new lists that no paragraph among `all` has: a page opened again may count from one it gave before */
  private listIds(all = this.parasIn(0, this.st.blocks.length - 1)): () => number {
    const taken = new Set(all.flatMap((x) => {
      const r = this.para(x)?.pd?.restart
      return r ? [r.id, r.apart] : []
    }))
    return () => {
      let id = this.nextPid++
      while (taken.has(id)) id = this.nextPid++
      return id
    }
  }

  /** `of`: what is set, or what to set for each paragraph */
  setPara(of: ParaDirty | ((p: Paragraph, pa: string) => ParaDirty), optimistic: Partial<ParaStyle> = {}, sel = this.input.sel()) {
    if (!sel || this.untracked()) return
    const pas = this.commandParas(sel)
    if (!pas) return
    const next = pas.map((pa) => {
      const p = this.para(pa)!
      const patch = typeof of === 'function' ? of(p, pa) : of
      const pd = { ...(patch.style !== undefined ? restyled(p, patch.style) : p.pd), ...patch }
      // (a multiple of the line height: a height in points given before is gone)
      if (patch.line !== undefined && !patch.lineRule) delete pd.lineRule
      // (put in a list, or out of it: it is no item of the one that was restarted)
      if (patch.list !== undefined) delete pd.restart
      return { ...p, pd, ps: { ...p.ps, ...optimistic }, edited: true, sid: patch.style ?? p.sid }
    })
    this.replace(pas, next, sel, { label: 'para', want: true })
  }

  /**
   * The paragraphs a command on `sel` is for, and their indents and spacing: what they do not share is not there.
   * For a dialog, which gives them back to `setShape`.
   */
  paraShape(sel = this.input.sel()): { paras: { pa: string; pid?: number }[]; shape: Partial<ParaShape> } | null {
    const pas = sel && this.commandParas(sel)
    if (!pas?.length) return null
    // (of a part after a column break the file has no first line and no space above: they are those of the first part)
    const [first, ...rest] = pas.map((pa) => shapeOf(this.lead(pa)!))
    const shape: Partial<ParaShape> = { ...first }
    for (const x of rest) for (const k of Object.keys(first) as (keyof ParaShape)[]) if (typeof x[k] === 'number' ? Math.abs(x[k] - Number(first[k])) > 0.02 : x[k] !== first[k]) delete shape[k]
    return { paras: pas.map((pa) => ({ pa, pid: this.para(pa)!.pid })), shape }
  }

  /**
   * Gives paragraphs the indents and spacing of `set`, what it does not say staying as each has it. They are found
   * where they are now (a dialog was open meanwhile, and another person may have typed above them).
   */
  setShape(paras: { pa: string; pid?: number }[], set: Partial<ParaShape> | ((p: Paragraph) => Partial<ParaShape>)) {
    const places = this.places()
    const pas: string[] = []
    const next: Paragraph[] = []
    for (const { pa: was, pid } of paras) {
      const at = this.para(was)?.pid === pid ? was : pid === undefined ? undefined : places.get(pid)?.find((l) => !pas.includes(l.pa))?.pa
      const p = at === undefined ? undefined : this.para(at)
      if (at === undefined || !p) continue
      const lead = this.lead(at)!
      const pd = shaped(lead, typeof set === 'function' ? set(lead) : set)
      if (!Object.keys(pd).length) continue
      const { line, lineRule, ...rest } = pd
      const said: AutoSpaced = { ...(rest as Partial<ParaStyle>), ...(pd.before !== undefined ? { beforeAuto: undefined } : {}), ...(pd.after !== undefined ? { afterAuto: undefined } : {}) }
      const ps: ParaStyle = { ...p.ps, ...said, ...(line ? { line, lineRule: lineRule ?? 'auto' } : {}) }
      pas.push(at)
      next.push({ ...p, pd: { ...p.pd, ...pd }, ps, edited: true })
    }
    const sel = this.input.sel()
    if (pas.length) this.replace(pas, next, sel ?? { a: { pa: pas[0], o: 0 }, f: { pa: pas[0], o: 0 } }, { label: 'para', want: true })
  }

  /** "Add space before" (or after) the paragraphs selected, and "Remove…" where the first of them has some */
  toggleSpace(side: 'before' | 'after') {
    const at = this.paraShape()
    if (!at) return
    this.space(side, shapeOf(this.lead(at.paras[0].pa)!)[side] > 0)
  }

  /** the space taken off the paragraphs selected (`off`), or added to those that have none */
  space(side: 'before' | 'after', off: boolean) {
    const at = this.paraShape()
    // (one that has space already keeps its own)
    if (at) this.setShape(at.paras, (p) => (off ? { [side]: 0 } : shapeOf(p)[side] > 0 ? {} : { [side]: ADDED_SPACE }))
  }

  /** Host API setter; the built-in toolbar retains toggleList. */
  setList(kind: 'bullet' | 'number' | null) {
    const sel = this.input.sel()
    const pas = sel && this.commandParas(sel)
    if (!pas || pas.every((pa) => {
      const p = this.lead(pa)
      return (p?.pd?.list ?? p?.lst ?? 'none') === (kind ?? 'none')
    })) return
    this.setPara(this.listed(kind), {}, sel)
  }

  toggleList(kind: 'bullet' | 'number') {
    const sel = this.input.sel()
    if (!sel) return
    const pas = this.commandParas(sel)
    if (!pas) return
    const all = pas.every((pa) => listOf(this.lead(pa)) === kind)
    this.setPara(this.listed(all ? null : kind), {}, sel)
  }

  /**
   * What makes a paragraph an item, or (null) none. Of the style List Paragraph it goes back to the default style with its
   * number, as in Word: the indent is that style's. Made an item again, it is what it was. (Not in a Markdown or HTML file:
   * there an indented paragraph below an item is one more of the item, and is saved so.)
   */
  private listed(kind: 'bullet' | 'number' | null): (p: Paragraph, pa: string) => ParaDirty {
    const listPara = this.client.info?.imported ? undefined : this.listPara
    return (p, pa) => {
      // (what was split off one of them is one too)
      const id = p.from ?? p.pid
      const had = id !== undefined && this.unlisted.has(id)
      let style: string | undefined
      if (kind) style = had && p.pd?.style === '' ? listPara : undefined
      else if (listPara !== undefined && p.sid === listPara && listOf(this.lead(pa))) {
        style = ''
        if (id !== undefined) this.unlisted.add(id)
      }
      return { list: kind ?? 'none', ilvl: kind ? 0 : undefined, ...(style !== undefined ? { style } : {}) }
    }
  }

  indent(dir: 1 | -1, sel = this.input.sel()) {
    if (!sel) return
    const pas = this.commandParas(sel)
    if (!pas) return
    const next = pas.map((pa) => {
      const p = this.para(pa)!
      const lead = this.lead(pa)!
      const item = listOf(lead)
      const was = item ? levelOf(lead) : (lead.ps.indL ?? 0)
      const now = item ? Math.max(0, Math.min(8, was + dir)) : dir < 0 ? Math.min(was, Math.max(0, was - 36)) : Math.max(0, was + 36)
      if (now === was) return p
      const pd: ParaDirty = { ...(p.pd ?? {}), [item ? 'ilvl' : 'indL']: now }
      return { ...p, pd, ps: item ? p.ps : { ...p.ps, indL: now }, edited: true }
    })
    // (none can go further: that is no step to undo)
    if (next.every((p, i) => p === this.para(pas[i]))) return
    this.replace(pas, next, sel, { label: 'para', want: true })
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

  beyond(pa: string, dir: 1 | -1): string | undefined {
    const { blocks } = this.st
    let [bi, ri, ci, pi] = path(pa)
    const t = blocks[bi]
    if (ri !== undefined && t?.t === 'tbl') {
      for (pi += dir; t.rows[ri]; ri += dir, ci = dir > 0 ? 0 : t.rows[ri]?.cells.length - 1, pi = NaN) {
        if (this.inHidden(`${bi}.${ri}`)) continue
        for (; t.rows[ri].cells[ci]; ci += dir, pi = NaN) {
          const list = t.rows[ri].cells[ci].blocks
          for (pi = Number.isNaN(pi) ? (dir > 0 ? 0 : list.length - 1) : pi; list[pi]; pi += dir) if (this.takesCaret(`${bi}.${ri}.${ci}.${pi}`)) return `${bi}.${ri}.${ci}.${pi}`
        }
      }
    }
    for (let i = bi + dir; blocks[i]; i += dir) {
      const next = this.takesCaret(String(i)) ? String(i) : this.cellPa(i, dir)
      if (next) return next
    }
    return undefined
  }

  /** draws what a collaborator changed (see `Behind`) */
  drawChanges(more?: boolean) {
    this.drawing.changed(more)
  }

  /** what a collaborator changed is not all drawn yet */
  get pageBehind() {
    return this.drawing.behind
  }

  goTo(sel: Sel) {
    this.input.restore(sel)
    // (the view shows it once it is drawn)
    this.pendingSel = sel
    this.pendingNoRefocus = false
    this.changed()
  }

  /** Moves the caret (or selection); when that place is not drawn, the view goes there. */
  private moveTo(sel: Sel) {
    if (this.input.restore(sel)) return this.moved(sel)
    this.pendingSel = sel
    this.pendingNoRefocus = false
    this.changed()
  }

  tab(sel: Sel, shift: boolean): boolean {
    // (a selection from a table to text outside it, or into another: an indent of all it takes, as the buttons give)
    if (sel.f.pa.includes('.') && path(sel.a.pa)[0] === path(sel.f.pa)[0]) {
      // move between table cells (Tab on the last cell adds a row)
      const [bi, ri, ci] = sel.f.pa.split('.').map(Number)
      const t = this.st.blocks[bi] as Table
      const cells = t.rows.flatMap((r, i) => (isHidden(r) && i !== ri ? [] : r.cells.map((_, j) => [i, j] as [number, number])))
      // the first paragraph of a cell that takes text (a cell may start with a table, or hold nothing to type in)
      const target = ([i, j]: [number, number]) => t.rows[i].cells[j].blocks.map((_, b) => `${bi}.${i}.${j}.${b}`).find((pa) => this.takesCaret(pa))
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
    if (!listOf(this.lead(sel.a.pa)) && !holdsParas(this, sel)) return false
    this.indent(shift ? -1 : 1, sel)
    return true
  }

  /** the first part of the paragraph at `pa`: of one a page break cuts, only it says that it is a list item (see `Paragraph.lst`) */
  private lead(pa: string): Paragraph | undefined {
    while (this.afterBreak(pa)) pa = shiftPa(pa, -1)
    return this.para(pa)
  }

  /** the block at `pa` is a part of a paragraph a page break cuts, after another: what is before it is the break */
  private afterBreak(pa: string): boolean {
    const before = shiftPa(pa, -1)
    return path(before).at(-1)! >= 0 && this.para(before)?.pid === this.para(pa)?.pid
  }

  backspaceAtStart(pa: string, p: Paragraph): boolean {
    if (this.afterBreak(pa)) return false
    // (tracked changes only: the item is joined to what is before it, which is one)
    if (!listOf(p) || this.tracksOnly) {
      const bi = path(pa)[0]
      if (!pa.includes('.') && this.takeBreak(bi - 1, false)) return true
      // at the start of a table's first cell: the empty paragraph before the table goes
      return this.startsTable(pa, bi) && this.dropBeforeTable(bi - 1)
    }
    this.setPara({ list: 'none' }, {}, { a: { pa, o: 0 }, f: { pa, o: 0 } })
    return true
  }

  /**
   * Delete at the end of a paragraph nothing follows in its place: a section break after it goes, else an empty one
   * before a table
   */
  deleteAtEnd(pa: string): boolean {
    return !pa.includes('.') && (this.takeBreak(Number(pa) + 1, true) || this.dropBeforeTable(Number(pa)))
  }

  /**
   * Delete before the section break at block `k` (`forward`), or Backspace after it: the break is the mark of the
   * paragraph before it, as in Word, and goes, that paragraph joined to the one after. False: no break is there.
   */
  private takeBreak(k: number, forward: boolean): boolean {
    const before = this.st.blocks[k]?.t === 'sect' ? this.para(String(k - 1)) : undefined
    if (!before) return false
    const end = { pa: String(k - 1), o: plen(before.runs as RRun[]) }
    const after = this.para(String(k + 1))
    if (after) {
      const start = { pa: String(k + 1), o: 0 }
      if (!this.mayJoin(end.pa, start.pa) || !this.deleteAcross(end, start)) return false
      // (suggesting: the break still stands, and the key has gone past it)
      if (this.tracking && forward) this.shown({ a: start, f: start })
      return true
    }
    // a table, or nothing, comes next: there is no paragraph to join, the break alone goes
    if (!this.tracking) this.replaceBlocks(k, 1, [], { a: end, f: end })
    else if (!this.client.info?.imported && markGoes(this.st.blocks, k - 1, this.st.blocks.length - 1)) this.strikeText(end.pa, this.mark(), end.o, end.o, true)
    return true
  }

  /**
   * Whether the block at `bi` is a paragraph with nothing in it and nothing that goes with it: no text or object, no page
   * break before it, bookmark, comment range or section break. (Not a part of a paragraph a page break cuts.)
   */
  private isEmptyPara(bi: number): boolean {
    const p = this.st.blocks[bi]
    const prev = this.st.blocks[bi - 1]
    const next = this.st.blocks[bi + 1]
    if (p?.t !== 'p' || p.pid === undefined || p.ro || !blankPara(p) || (prev?.t === 'p' && prev.pid === p.pid)) return false
    return !p.pb && !p.br && !p.end && !p.holds && !p.bm?.length && next?.t !== 'sect'
  }

  /**
   * Takes out the empty paragraph at block `bi` where a table follows it, the caret into the table. Not where another
   * table is before it (the two would be one), nor while suggesting.
   */
  private dropBeforeTable(bi: number): boolean {
    if (this.st.blocks[bi + 1]?.t !== 'tbl' || this.st.blocks[bi - 1]?.t === 'tbl' || this.tracking || !this.isEmptyPara(bi)) return false
    const to = this.cellPa(bi + 1)
    if (!to) return false
    const at = { pa: shiftPaBlock(to, -1), o: 0 }
    this.replaceBlocks(bi, 1, [], { a: at, f: at })
    return true
  }

  /**
   * Enter at the very start of a table that begins the document: a paragraph above the table, as in Word. (Nothing else
   * leads there. Below a table inside the first cell it is an Enter like any other.)
   */
  enterAtStart(pa: string): boolean {
    if (!this.startsTable(pa, 0)) return false
    const tpl = (this.st.blocks.find((b) => b.t === 'p' && b.pid !== undefined && !b.ro) as Paragraph | undefined) ?? this.para(pa)!
    const at = { pa: '0', o: 0 }
    // (suggesting: the paragraph is inserted, as by any Enter)
    const p = this.emptyPara(tpl)
    this.asTracked(() => this.replaceBlocks(0, 0, [this.tracking ? { ...p, end: this.mark() } : p], { a: at, f: at }))
    return true
  }

  /** Enter in an empty list item goes one level out, and at the first level ends the list (Word, Docs) */
  enterAtEmpty(pa: string, p: Paragraph): boolean {
    // (tracked changes only: one more item, which is one)
    if (!listOf(p) || this.tracksOnly || this.afterBreak(pa)) return false
    const at = { a: { pa, o: 0 }, f: { pa, o: 0 } }
    const end = { pa, o: plen(p.runs as RRun[]) }
    // (a task item with nothing but its box keeps it on the way out, and loses it with the list)
    if (levelOf(p) > 0) this.indent(-1, { a: end, f: end })
    else if (p.runs.length) {
      const set = this.listed(null)(p, pa)
      this.replace([pa], [{ ...this.withRuns(p, []), pd: { ...(set.style !== undefined ? restyled(p, set.style) : p.pd), ...set }, sid: set.style ?? p.sid, caret: p.runs[0] }], at, { label: 'para', want: true })
    }
    else this.setPara(this.listed(null), {}, at)
    return true
  }

  taskBox(p: Paragraph): RRun[] {
    if (this.client.info?.imported !== 'markdown' || !listOf(p) || p.code !== undefined) return []
    // (as `saveMarkdown` knows it)
    const n = /^[☐☑]( |$)/.exec(runsText(p.runs as RRun[]))?.[0].length ?? 0
    return splitRuns(p.runs as RRun[], n)[0].map(({ tc: _tc, cm: _cm, ...r }) => ({ ...r, text: r.text!.replace('☑', '☐') }) as RRun)
  }

  /** a code block is one paragraph: its lines are line breaks */
  keepsLines(p: Paragraph): boolean {
    return p.code !== undefined
  }

  /** Enter on the empty last line of a code block: that line goes, a paragraph of the default style follows the block */
  leaveLines(pa: string, p: Paragraph): boolean {
    const len = plen(p.runs as RRun[])
    const [a, b] = this.split(p, deleteRange(p.runs as RRun[], len - 1, len), [], true)
    const out: Paragraph = { ...b, pd: { ...(b.pd ?? {}), style: '', mark: { bare: true } }, sid: undefined, caret: undefined }
    delete out.code
    const next = shiftPa(pa, 1)
    this.replace([pa], [a, out], { a: { pa: next, o: 0 }, f: { pa: next, o: 0 } }, { label: 'enter', keep: [len - 1, 0] })
    return true
  }

  /**
   * The notes with a mark of their own (`own`): their references show nothing, the mark is the text after. It is what the
   * file had there where that still stands, else (the mark was edited) the text of its run or runs up to a space.
   */
  noteMarks(p: Paragraph): NoteMark[] {
    const out: NoteMark[] = []
    let at = 0
    p.runs.forEach((r, i) => {
      const o = at
      at += plen([r as RRun])
      if (r.t !== 'ref' || r.own === undefined) return
      let text = ''
      const live: boolean[] = []
      for (let k = i + 1; k < p.runs.length; k++) {
        const x = p.runs[k]
        if (x.t !== 'text' || (x.s.va !== 'sup' && !(r.src && x.src?.[0] === r.src[0] && x.src[1] === r.src[1]))) break
        text += x.text
        for (let n = x.text.length; n > 0; n--) live.push(x.tc?.k !== 'del')
      }
      const mark = r.own && text.startsWith(r.own) ? r.own : /^\S*/.exec(text)![0]
      if (mark) out.push({ at: o, end: o + 1 + mark.length, live: live.slice(0, mark.length).flatMap((on, k) => (on ? [o + 1 + k] : [])) })
    })
    return out
  }

  /** ArrowRight after the last character of a table leaves it, as ArrowDown does */
  arrow(sel: Sel, dir: 1 | -1): boolean {
    if (dir !== 1 || !sel.a.pa.includes('.')) return false
    const [bi, ri, ci, pi] = path(sel.a.pa)
    const t = this.st.blocks[bi]
    const p = this.para(sel.a.pa)
    if (t?.t !== 'tbl' || !p || sel.a.o < plen(p.runs as RRun[]) || !t.rows.slice(ri + 1).every(isHidden)) return false
    const row = t.rows[ri]
    if (ci !== row.cells.length - 1 || pi !== row.cells[ci].blocks.length - 1) return false
    const after = String(bi + 1)
    if (!this.para(after)) return false
    this.moveTo({ a: { pa: after, o: 0 }, f: { pa: after, o: 0 } })
    return true
  }

  /**
   * Copy / cut: the clipboard gets the paragraphs as the model has them (list items, headings, runs), not the page's DOM
   * (which holds the list markers as text and the colors as computed), as HTML and plain text for other programs and
   * documents; the paragraphs themselves are kept for a paste back into this one (own-clipboard.ts). TeX formulas go as
   * MathML holding their TeX (pasted back as formulas) and as their source in the plain text. Of several cells it gets the
   * ones selected, as a table (the browser's own copy has every cell between the two ends).
   */
  copy(sel: Sel, data: DataTransfer, cut: boolean): boolean {
    const clip = this.clipOf(sel)
    if (!clip) return false
    clip.cut = cut
    this.write(clip, data)
    if (cut) this.remove(sel)
    return true
  }

  private clips = new Clipboard()

  /** what is copied from a Markdown file, with the titles of its links and pictures (see markdown/titles) */
  private withTitles(blocks: Block[]): Block[] {
    const titles = this.client.info?.titles
    if (!titles) return blocks
    const of = (r: Inline): Inline => {
      if ((r.t !== 'text' && r.t !== 'img') || !r.mk) return r
      const said = r.mk.split(' ').flatMap((id) => titles[id.split('~', 1)[0]] ?? [])
      return said.length ? { ...r, mk: `${r.mk} ${said.join(' ')}` } : r
    }
    return blocks.map((b) =>
      b.t === 'p' ? { ...b, runs: b.runs.map(of) } : b.t === 'tbl' ? { ...b, rows: b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: this.withTitles(c.blocks) })) })) } : b,
    )
  }

  /** the words of what is selected, and the notes it calls (see `count.ts`); undefined: nothing is */
  count(sel: Sel, known: WeakMap<Block, Count>): Count | undefined {
    if (collapsed(sel)) return undefined
    const [s, e] = ordered(this, sel)
    const whole = this.wholeRange(s, e)
    if (whole) return tally(this.st.blocks.slice(whole[0], whole[1] + 1), known)
    const r = this.cellRange(sel)
    if (r && r.cells > 1) return tally(cellsIn(r.t, r.rect).flatMap((c) => c.cell.blocks), known)
    const [a, b] = [path(s.pa)[0], path(e.pa)[0]]
    // (the blocks between the two ends are whole: only those of the ends are read by paragraph)
    const ends = a === b ? this.parasIn(a, a) : [...this.parasIn(a, a), ...this.parasIn(b, b)]
    const [from, to] = [ends.indexOf(s.pa), ends.lastIndexOf(e.pa)]
    if (from < 0 || to < from) return undefined
    const cut = ends.slice(from, to + 1).map((pa): Block => {
      const p = this.para(pa)!
      return (pa !== s.pa || !s.o) && (pa !== e.pa || e.o >= plen(p.runs as RRun[])) ? p : { ...p, runs: sliceRunsOf(p, pa === s.pa ? s.o : 0, pa === e.pa ? e.o : plen(p.runs as RRun[])) }
    })
    return tally(a === b ? cut : [...cut, ...this.st.blocks.slice(a + 1, b)], known)
  }

  /** what `sel` takes, as the document holds it */
  private clipOf(sel: Sel): Clip | undefined {
    const [s, e] = ordered(this, sel)
    const end = (): Paragraph => ({ t: 'p', ps: {}, runs: [] })
    const whole = this.wholeRange(s, e)
    if (whole) return { blocks: [...this.st.blocks.slice(whole[0], whole[1] + 1).filter((b) => b.t !== 'sect'), end()], closed: true, cut: false }
    const r = this.cellRange(sel)
    if (r && r.cells > 1) return { blocks: [withoutHidden(tableOfCells(r.t, r.rect)), end()], closed: true, cells: true, cut: false }
    const a = path(s.pa)
    const b = path(e.pa)
    let blocks: Block[]
    let closed = false
    /** whether the first and the last block are the paragraphs the selection starts and ends in (else whole rows) */
    let head = true
    if (a.slice(0, -1).join('.') === b.slice(0, -1).join('.')) {
      const c = this.container(s.pa)
      if (!c) return undefined
      blocks = c.list.slice(a[a.length - 1], b[b.length - 1] + 1).filter((x) => x.t !== 'sect')
    } else if (a[0] < b[0]) {
      // (into or out of a table: the rows the selection takes cells of. The others of these rows are empty: they stay
      // where they are when it is cut)
      const taken = new Map(this.cellsTaken(sel).map((x) => [x.bi, x.cells]))
      const rows = (bi: number, out: boolean): Block[] => {
        const t = this.tableAt(bi)!
        const cells = taken.get(bi)
        if (!cells?.length) return []
        const own = new Set(cells.map(([ri, ci]) => t.rows[ri].cells[ci]))
        const all = { ...t, rows: t.rows.map((row) => ({ ...row, cells: row.cells.map((c) => (own.has(c) ? c : { ...c, blocks: [this.cellPara(c)] })) })) }
        const [from, to] = out ? [cells[0][0], t.rows.length - 1] : [0, cells[cells.length - 1][0]]
        return [withoutHidden(tableOfRows(all, from, to, (c) => this.cellPara(c)))]
      }
      head = a.length === 1
      closed = b.length > 1
      blocks = [
        ...(head ? [this.st.blocks[a[0]]] : rows(a[0], true)),
        ...this.st.blocks.slice(a[0] + 1, b[0]).filter((x) => x.t !== 'sect'),
        ...(closed ? [...rows(b[0], false), end()] : [this.st.blocks[b[0]]]),
      ]
    } else return undefined
    // (the runs the offsets count: those of a text box are none of its paragraph's)
    const runsIn = (bs: Block[]): Inline[] => bs.flatMap((x) => (x.t === 'p' ? x.runs : x.t === 'tbl' ? x.rows.flatMap((row) => row.cells.flatMap((c) => runsIn(c.blocks))) : []))
    const flat = runsIn(blocks)
    const first = blocks[0]
    const last = blocks[blocks.length - 1]
    if (last?.t !== 'p' || (head && first.t !== 'p')) return undefined
    const from = head ? s.o : 0
    const to = closed ? plen(flat as RRun[]) : plen(flat as RRun[]) - plen(last.runs as RRun[]) + e.o
    // (of a field the selection has a part of, the text is taken and not the marks: see `staying`)
    const part = new Set<Inline>(staying(flat as RRun[], from, to) as Inline[])
    const sliced = blocks.map((x, i): Block => {
      if (x.t !== 'p') return x
      const lo = head && i === 0 ? s.o : 0
      const hi = !closed && i === blocks.length - 1 ? e.o : plen(x.runs as RRun[])
      // (a look a tracked join gave it is the one it has where it goes)
      return { ...x, ...(x.pd?.was ? { pd: withPrior(x.pd, undefined) } : {}), runs: sliceRunsOf(x, lo, hi).filter((y) => !part.has(y)) }
    })
    unfield(sliced)
    return { blocks: sliced, closed, whole: blocks.length === 1 && !s.o && e.o === plen((first as Paragraph).runs as RRun[]), cut: false }
  }

  /** the first item of each list of the document, by level, for those that begin at another number than 1 */
  private listsBegin(): Set<number | undefined> {
    const seen = new Set<string>()
    const out = new Set<number | undefined>()
    for (const pa of this.parasIn(0, this.st.blocks.length - 1)) {
      const p = this.para(pa)!
      if (!p.marker?.num) continue
      const key = `${p.marker.list}:${levelOf(p)}`
      if (!seen.has(key) && p.marker.num.n !== 1) out.add(p.pid)
      seen.add(key)
    }
    return out
  }

  private write(clip: Clip, data: DataTransfer) {
    const room = { ...MAX_COPIED }
    let begin: Set<number | undefined> | undefined
    const shown = new Map([...(this.input.root?.querySelectorAll<HTMLImageElement>('img[data-oe-own]') ?? [])].map((x) => [x.dataset.oeOwn!, x]))
    // (a picture for other programs, and the name of the paragraph's style for other documents)
    const dressed = (blocks: Block[]): Block[] =>
      blocks.map((b): Block => {
        if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: dressed(c.blocks) })) })) }
        if (b.t !== 'p') return b
        const styleName = b.sid ? this.styles.find((x) => x.id === b.sid)?.name : undefined
        const heading = b.ps.outline !== undefined || /^heading/i.test(styleName ?? '')
        const runs = b.runs.map((r): Inline => {
          // (the size and font the document gives all text are no look of this one's, and a heading has its own: it is one in
          // the other document too, which a title may not be)
          if (r.t === 'text') return { ...r, s: { ...r.s, ...(heading || r.s.sz === (this.defaultSz ?? 11) ? { sz: undefined } : {}), ...(heading || r.s.font === this.defaultFont ? { font: undefined } : {}) } }
          if (r.t !== 'img' || r.away !== undefined) return r
          const own = pictureKey(this.client, r)
          // (another document takes the picture and not its frame: the turn goes in the pixels, what was cut away
          // does not, the size is what it takes)
          const framed = !!(r.crop?.some(Boolean) || r.look?.rot || r.look?.flipH || r.look?.flipV) && !r.group
          const data = pictureAddress(shown.get(own), own, room, framed ? { w: r.w, h: r.h, crop: r.crop, rot: r.look?.rot, flipH: r.look?.flipH, flipV: r.look?.flipV } : undefined)
          return { ...r, own, data, ...(framed && data ? turnedSize(r.w, r.h, r.look?.rot) : {}) } as Inline
        })
        return { ...b, runs, copied: { style: styleName, first: !!b.marker?.num && b.marker.num.n !== 1 && (begin ??= this.listsBegin()).has(b.pid) } } as Paragraph & Copied
      })
    // (the guide text of a ruby is no text of the page: who pastes it elsewhere gets the base. The clip has it)
    const blocks = (clip.closed ? clip.blocks.slice(0, -1) : clip.blocks).map(withoutGuides)
    const html = docxBodyHtml(dressed(this.withTitles(blocks)), undefined, 'clipboard', true)
    // (text out of a paragraph is pasted as text, not as the item, the heading or the paragraph of a style it is of)
    const part = clip.blocks.length === 1 && !clip.whole
    const text = docxToText(blocks).replace(/\n$/, '')
    data.setData('text/html', this.clips.keep(clip, part ? html.replace(/<(p|h[1-6]|li)\b/, '<$1 data-oe-part') : html, text))
    data.setData('text/plain', text)
  }

  /** what a cut takes out: cells are emptied, paragraphs selected whole go, marks and all */
  remove(sel: Sel) {
    const [s, e] = ordered(this, sel)
    const r = this.cellRange(sel)
    if (r && r.cells > 1 && !this.wholeRange(s, e)) return this.emptyCells(r)
    // (text and cells one of which holds what is not brought back: all is copied, nothing goes)
    if (this.cellsTaken(sel).length && !this.takesCells(sel)) return
    // (the paragraph the selection ends before stays as it is, not joined to the first: that would give it its look.
    // Where changes are tracked the paragraphs stay, marked)
    const pas = s.pa !== e.pa && !s.o && !e.o && !s.pa.includes('.') && !this.tracking ? this.span(s.pa, e.pa) : null
    const bi = Number(s.pa)
    const pids = pas?.map((pa) => this.para(pa)!.pid)
    // (not the parts of a paragraph a page break cuts: it is written whole)
    if (pas && new Set(pids).size === pids!.length && (this.st.blocks[bi - 1] as Paragraph | undefined)?.pid !== pids![0]) {
      this.replaceBlocks(bi, pas.length, [this.para(e.pa)!], { a: s, f: s })
      return
    }
    opDelete(this, sel)
  }

  /**
   * Whether `remove` can take `sel` out: not a range that ends in the middle of a table and starts outside it, nor cells
   * one of which holds what is not emptied (see `emptyCells`)
   */
  removable(sel: Sel): boolean {
    const [s, e] = ordered(this, sel)
    const r = this.cellRange(sel)
    if (r && r.cells > 1 && !this.wholeRange(s, e)) return cellsIn(r.t, r.rect).every((c) => c.cell.blocks.every((b) => b.t === 'p' && b.pid !== undefined && !b.ro))
    return s.pa === e.pa || !!this.span(s.pa, e.pa) || (!s.pa.includes('.') && !e.pa.includes('.')) || (this.tracksOnly && !!this.wholeRange(s, e)) || this.takesCells(sel)
  }

  /** whether `sel` takes cells beside text, and they hold nothing but paragraphs that can be edited: a paste brings back no other */
  private takesCells(sel: Sel): boolean {
    const taken = this.cellsTaken(sel)
    return taken.length > 0 && taken.every((x) => x.cells.every(([ri, ci]) => this.tableAt(x.bi)!.rows[ri].cells[ci].blocks.every((_, pi) => this.para(`${x.bi}.${ri}.${ci}.${pi}`))))
  }

  within(sel: Sel, pa: string): boolean | undefined {
    if (this.wholeRange(...ordered(this, sel))) return undefined
    const taken = this.cellsTaken(sel)
    const [bi, ri, ci] = path(pa)
    // (of a selection that goes into a table, the text outside is between its ends)
    return taken.some((x) => x.bi === bi && x.cells.some(([r, c]) => r === ri && c === ci)) || (this.cellRange(sel) && taken.length ? false : undefined)
  }

  joined(sel: Sel): Pos {
    const [s, e] = ordered(this, sel)
    return s.pa.includes('.') && !e.pa.includes('.') ? { pa: String(path(s.pa)[0] + 1), o: 0 } : s
  }

  find(p: Paragraph): string | undefined {
    const all = this.allParas()
    const found = all.find((x) => x.p === p)
    if (found) return found.pa
    const same = all.filter((x) => x.p.pid === p.pid)
    return same.length === 1 ? same[0].pa : undefined
  }

  /**
   * Takes the text out of cells that were cut. Not where one holds what a paste would not bring back into cells (a table
   * in the cell, text that is read only): they are copied, nothing goes.
   */
  private emptyCells(r: NonNullable<ReturnType<DocxEditor['cellRange']>>) {
    const cells = new Set(cellsIn(r.t, r.rect).map((c) => c.cell))
    const all = [...cells].flatMap((c) => c.blocks)
    if (all.every(blankPara) || !all.every((b) => b.t === 'p' && b.pid !== undefined && !b.ro)) return
    if (this.tracking) return this.together(() => this.strikeCells(r.bi, cellsIn(r.t, r.rect).map((c) => [c.ri, c.ci])))
    const text = this.cellText(r.bi, undefined)
    for (const cell of cells) if (!cell.blocks.every(blankPara)) text.put(cell, [])
    const last = this.history[this.history.length - 1]
    this.together(() => text.write('delete'))
    const gc = gridOf(r.t).at(r.rect.r0, r.rect.g0)
    const at = { pa: `${r.bi}.${gc?.ri ?? r.rect.r0}.${gc?.ci ?? 0}.0`, o: 0 }
    const sel = { a: at, f: at }
    const done = this.history[this.history.length - 1]
    if (done !== last) done.selAfter = sel
    this.pendingSel = sel
    this.emitState(sel)
  }

  /** Suggesting: marks all that cells of the table at `bi` hold deleted, objects too; the cells stay, and so does a table in one */
  private strikeCells(bi: number, cells: [ri: number, ci: number][]) {
    const mark = this.mark()
    const text = this.cellText(bi, mark)
    const mixed: string[] = []
    for (const [ri, ci] of cells) {
      const cell = this.tableAt(bi)!.rows[ri].cells[ci]
      const pas = cell.blocks.map((_, pi) => `${bi}.${ri}.${ci}.${pi}`)
      if (!pas.every((pa) => this.para(pa))) mixed.push(...pas.filter((pa) => this.para(pa)))
      else if (!cell.blocks.every(blankPara)) text.put(cell, [])
    }
    text.write()
    for (const pa of mixed) this.strikeText(pa, mark)
  }

  /** `cell` with the text of `blocks` in place of its own */
  private refilled(cell: TableCell, blocks: Block[]): TableCell {
    const paras = blocks.map((b) => ({ ...this.cellPara(cell), runs: (b as Paragraph).runs }))
    return { ...cell, blocks: paras.length ? paras : [this.cellPara(cell)] }
  }

  /**
   * Text put in cells of table `bi`. `put` leaves a cell's existing paragraphs in place and `write` edits them, each as
   * any edit of text does. (Written with the table, what somebody else types in them at the same moment would be lost.)
   * With a `mark`, what a cell held stays, as deleted, and `put` adds only the paragraphs that are new to it.
   */
  private cellText(bi: number, mark: TrackMark | undefined) {
    const marks = !this.client.info?.imported
    const own = (p: Paragraph) => p.end?.k === 'ins' && p.end.author === mark?.author
    const edits: [was: Paragraph[], next: Paragraph[]][] = []
    const text = {
      /** whether `put` added paragraphs */
      more: false,
      put: (cell: TableCell, blocks: Block[]): TableCell => {
        const full = this.refilled(cell, blocks)
        const was = cell.blocks.filter((b): b is Paragraph => b.t === 'p')
        if (!was.length) return full
        const next = full.blocks as Paragraph[]
        if (!mark) {
          next[0] = was.length > 1
            ? { ...this.withRuns(was[0], next[0].runs as RRun[]), orig: was.flatMap((p) => this.origOf(p)), end: was[was.length - 1].end }
            : this.withRuns(was[0], next[0].runs as RRun[])
          if (was.length !== next.length || !was.every(blankPara) || !next.every(blankPara)) edits.push([was, next])
          return cell
        }
        // (the text that stays is in the paragraph it was in: behind what comes in, where a mark stays as well)
        const k = marks && !was.slice(0, -1).every(own) ? next.length - 1 : 0
        next[k] = { ...was.find((p, i) => i === was.length - 1 || !own(p))!, runs: next[k].runs, edited: true }
        // (all of what the cell held is replaced, whatever the two have in common)
        const all: Sel = { a: { pa: '0', o: 0 }, f: { pa: String(was.length - 1), o: plen(was[was.length - 1].runs as RRun[]) } }
        const now = trackEdit(was, next, '0', all, all, mark, [0, 0], marks).next
        // (all of it is one cell's text for another: it stays as the first of it was)
        const gone = new Set(now.flatMap((p) => (p.end?.k === 'del' ? [p.end] : [])))
        const out = joinedLooks(now, { like: was[0], marks: gone }, !!was[0].pb)
        const old = out.filter((p) => was.some((q) => q.pid === p.pid))
        // (the author's own paragraphs go, or are others by now: one edit of them all)
        if (old.length < was.length || old.some((p, i) => p.pid !== was[i].pid)) return edits.push([was, out]), cell
        was.forEach((p, i) => !sameContent(p, old[i]) && edits.push([[p], [old[i]]]))
        if (out.length > was.length) text.more = true
        return { ...cell, blocks: out.map((p) => was[old.indexOf(p)] ?? p) }
      },
      write: (label = mark ? 'strike' : 'paste') => {
        const at = new Map(this.parasIn(bi, bi).map((pa) => [this.para(pa)!, pa]))
        for (const [was, next] of edits) {
          const pas = was.map((p) => at.get(p)!)
          this.replace(pas, next, { a: { pa: pas[0], o: 0 }, f: { pa: pas[0], o: 0 } }, { label, want: true, ...(mark ? {} : { keep: [0, 0] as [number, number] }) })
        }
      },
    }
    return text
  }

  /** a selection dragged out of the editor takes what a copy of it would */
  drag(sel: Sel, data: DataTransfer) {
    const clip = collapsed(sel) ? undefined : this.clipOf(sel)
    if (clip) this.write(clip, data)
  }

  /** what a drag within the editor moves (`copy`: copies) goes into `data`, for `pasteRich`; false: it cannot be moved */
  carry(sel: Sel, data: DataTransfer, copy: boolean): boolean {
    if (!copy && !this.removable(sel)) return false
    const clip = this.clipOf(sel)
    if (!clip) return false
    clip.cut = clip.moved = !copy
    this.write(clip, data)
    return true
  }

  tracks() {
    return this.tracking
  }

  // ---------------------------------------------------------------- blocks (tables)

  /**
   * The width (pt) of the text where block `bi` is, for sizing new tables and pictures there. Asked at the moment of
   * use: sections differ, and the caret moves without the view rendering.
   */
  widthAt: (bi: number) => number = () => 468
  /** and the height of its pages' text, which no picture put in is taller than; set by the view */
  heightAt: (bi: number) => number = () => 648
  /** told of pictures that could not be put in, by their formats; set by the view */
  refusedPictures: (formats: string[]) => void = () => {}

  /** the width (pt) for what stands in the paragraph at `pa`: the text's, in a cell what the cell gives (see `cellRoom`) */
  private roomAt(pa: string): number {
    const [bi, ri, ci] = path(pa)
    const width = this.widthAt(bi)
    const t = this.st.blocks[bi]
    if (ri === undefined || ci === undefined || t?.t !== 'tbl') return width
    const at = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)
    return at ? cellRoom(columnWidths(t, width), at.g, at.cell.colSpan, at.cell.pad) : width
  }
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
    // (nor beside a table that is written after it: two put in at the top of a document)
    while (blocks[next]?.t === 'sect' || this.unplaced.has((blocks[next] as Table | undefined)?.tid ?? NaN)) next++
    const id = (b: Block | undefined) => (b?.t === 'p' ? b.pid : b?.t === 'tbl' ? (b.item !== undefined ? fileTable(b.item) : b.tid) : undefined)
    return { anchor: id(blocks[prev]), before: id(blocks[next]), near: this.prevParaPid(bi) }
  }

  /** tables new to the file that are not written yet */
  private unplaced = new Set<number>()

  /** writes the table at `bi` whole; `want`: paragraphs of it whose style or list changed (as sendParas) */
  private commitTable(bi: number, want: number[] = [], now = false) {
    const t = this.st.blocks[bi] as Table
    if (t?.t !== 'tbl' || t.tid === undefined) return
    if (this.batch && !now) {
      const set = this.batch.tables.get(t.tid) ?? new Set<number>()
      this.batch.tables.set(t.tid, set)
      for (const pid of want) set.add(pid)
      return
    }
    // (a change undone brings back the table of the file, which may not be shown as its grid says)
    const spec = tableSpec(this.gridded(t, bi))
    const pids = spec.rows.flatMap((r) => r.cells.flatMap((c) => c.paras.map((p) => p.pid)))
    const wanted = want.length ? new Set(want) : undefined
    const convert = pids.filter((pid) => wanted?.has(pid) || this.stale.has(pid))
    this.unplaced.delete(t.tid)
    this.send('docx.table', { tid: t.tid, item: t.item, ...this.placeAt(bi), spec, want: convert }, pids, convert)
  }

  /** what the next change of top-level blocks moves from one paragraph to another (told by who makes it, see `Moved`) */
  private moving?: Moved

  /** … the text of `from` cut at `at`, and what is made of it: paragraphs and their text */
  private movesText(from: Paragraph[], to: [pid: number, text: string][], at: number) {
    // (with the other parts of a paragraph a page break cuts, as the change is told: a break is like a new paragraph there)
    const { blocks } = this.st
    let [i, j] = [blocks.indexOf(from[0]), blocks.indexOf(from[from.length - 1])]
    const [first, last] = [i, j]
    while (i > 0 && sameBlock(blocks[i - 1], blocks[i])) i--
    while (j >= 0 && j + 1 < blocks.length && sameBlock(blocks[j + 1], blocks[j])) j++
    const [head, tail] = [blocks.slice(Math.max(i, 0), Math.max(first, 0)), blocks.slice(last + 1, j + 1)]
    const whole = (text: string) => [...(head.length ? [linesOf(head)] : []), text, ...(tail.length ? [linesOf(tail)] : [])].join('\n')
    if (head.length) at += linesOf(head).length + 1
    const cut = textDiff(whole(linesOf(from)), whole(to.map(([, text]) => text).join('\n')))
    this.moving = { from: [...new Set(from.map((p) => p.pid!))], to: to.map(([pid]) => pid), slack: (cut?.at ?? at) - at }
  }

  /**
   * Of the paragraphs an edit replaced, those it took away, each with those it left in its place: what Undo and Redo
   * know a cell by (see `heirs`), whoever made the edit.
   */
  private succeeded = new Map<number, Set<number>>()

  private succeed(before: Paragraph[], next: Paragraph[]) {
    const now = next.flatMap((p) => (p.pid !== undefined ? [p.pid] : []))
    if (!now.length) return
    for (const { pid } of before) {
      if (pid === undefined || now.includes(pid)) continue
      const heirs = this.succeeded.get(pid) ?? new Set()
      for (const x of now) heirs.add(x)
      this.succeeded.set(pid, heirs)
    }
  }

  /**
   * The tables `b` and `was`, the two sides of a step of the history, as `keepCells` can find their cells in `cur`, the
   * table now. A paragraph both sides have, which the step therefore leaves alone, may be gone since with others in its
   * place (a paste and a Backspace leave a cell with no id it had): those stand for it. The entry itself is not changed.
   */
  private heirs(b: Table, was: Table, cur: Table): [Table, Table] {
    const there = new Map(parasIn(cur).map((p) => [p.pid!, p]))
    const [own, other] = [new Set(pidsIn(b)), new Set(pidsIn(was))]
    for (const pid of own) {
      if (there.has(pid) || !other.has(pid) || !this.succeeded.has(pid)) continue
      const seen = new Set([pid])
      // (a set goes on over what is added to it while it is walked)
      for (const x of seen) for (const y of this.succeeded.get(x) ?? []) seen.add(y)
      const now = parasIn(cur).filter((p) => seen.has(p.pid!) && !own.has(p.pid!) && !other.has(p.pid!))
      if (now.length) [b, was] = [followedCells(b, [pid], now), followedCells(was, [pid], now)]
    }
    return [b, was]
  }

  /**
   * About to undo (`side` before) or redo an entry of blocks. What the cells of its tables hold is not of the entry: the
   * paragraphs in them stay as they are now, edited since maybe. The other side of the entry has the tables as they are
   * now, to go back to. False: a cell that would go (of a row added, say) holds what someone else wrote there since, and
   * the step is left out.
   */
  private readyBlocks(e: Entry, side: 'before' | 'after'): boolean {
    const other = side === 'before' ? 'after' : 'before'
    const { [side]: list, [other]: from } = e.blocks!
    this.moving = e.moved && (side === 'after' ? e.moved : { ...e.moved, from: e.moved.to, to: e.moved.from })
    const same = (b: Block) => (x: Block): x is Table => x.t === 'tbl' && sameBlock(x, b)
    const now = from.map((b) => (b.t === 'tbl' && this.st.blocks.find(same(b))) || b)
    const put = list.map((b) => {
      let [was, cur] = [from.find(same(b)), now.find(same(b))]
      if (b.t !== 'tbl' || !was || !cur) return b
      ;[b, was] = this.heirs(b, was as Table, cur as Table)
      // (but those the step itself wrote, or took out of a cell, are as it had them, where nobody wrote in them since)
      const [had, there] = [was, cur].map((t) => new Map(parasIn(t).map((p) => [p.pid!, p])))
      const own = parasIn(b).filter((p) => {
        const [w, x] = [had.get(p.pid!), there.get(p.pid!)]
        return w && x && w.runs !== p.runs && this.sameNow(w, x)
      })
      const [set, out, into] = [new Set(own.map((p) => p.pid!)), new Set(pidsIn(b).filter((pid) => !had.has(pid))), mergedInto(was, b)]
      // (what others changed of its rows, columns and cells since stays: see `mergeTable`)
      const grid = (t: Table) => (cur.fit ? t : this.gridded(t, e.blocks!.bi))
      const merged = mergeTable(tableShape(grid(was)), grid(b), cur, { set, put: out, into: new Map(into.map((x) => [x[0], x])) })
      return merged ?? keepCells(b, cur, new Set([...pidsIn(b), ...pidsIn(was)]), set, into, out)
    })
    if (this.remoteLast > (e.made ?? 0)) {
      const [stays, had, last] = [new Set(put.flatMap(pidsIn)), heldIn(from), e.at ?? e.made ?? 0]
      for (const [pid, { text, objects }] of heldIn(now)) {
        // (an empty cell of a column somebody put through a row that goes, goes with it)
        const was = had.get(pid) ?? { text: '', objects: objects.replace(/[^[\]]/g, '') }
        if (!stays.has(pid) && (was.text !== text || (was.objects !== objects && (this.remoteAt.get(pid) ?? 0) > last))) return false
      }
    }
    e.blocks = { bi: e.blocks!.bi, before: put, after: put, [other]: now }
    return true
  }

  /** Replaces top-level blocks (table insert/delete/restructure) with history + write-back. */
  /** `want`: the paragraphs brought in are converted again (what a collaborator's op brings is shown as this copy has it) */
  replaceBlocks(bi: number, count: number, next: Block[], sel: Sel | null, history = true, want = false) {
    if (history && !this.asMarked && this.untracked()) return
    this.backAgain(next)
    // (undo of a deletion near the end, where a collaborator took blocks away since: at the end)
    bi = Math.min(bi, this.st.blocks.length)
    const before = this.st.blocks.slice(bi, bi + count)
    // (a table pasted at a page break replaces one part alone: the copy that did it would not know of the other)
    before.forEach((b, i) => b.t === 'p' && this.countParts(this.st.blocks, b, bi + i))
    const ends = this.endsAt(bi - 1, bi + count)
    // (cells that moved look as their new places do: after a command, an undo, a collaborator's change alike)
    const stay = new Set(before.filter((b) => b.t === 'tbl' && next.includes(b)))
    next = next.map((b) => {
      if (b.t !== 'tbl' || stay.has(b)) return b
      const nested = b.item === undefined ? undefined : this.nested.get(b.item)
      return dressTable(nested ? withNested(b, nested) : b)
    })
    this.st.blocks.splice(bi, count, ...next)
    this.index = undefined
    this.fresh?.tables.clear()
    this.fresh?.rows.clear()
    next.forEach((b, i) => this.estimate(before[i] ?? before[0], b))
    // (the space around those beside them may be another now)
    for (const k of [bi - 1, bi + next.length]) if (this.st.blocks[k]) this.st.dirty.add(this.st.blocks[k])
    if (bi < this.st.frontier) this.st.frontier = Math.max(0, this.st.frontier + next.length - count)
    if (sel) sel = { a: this.seen(sel.a), f: this.seen(sel.f) }
    // (as `replace`: a paste that brought a table into a paragraph a page break cuts left the break's part after the
    // paste's last line with the id of the first, the paragraph in two pieces, and the break out of the file)
    const moved = this.followParts(this.st.blocks, bi + next.length, before[before.length - 1], next[next.length - 1])
    // what the change wrote: its blocks, and those parts (the history keeps its blocks alone: undone, the parts follow back)
    const was = moved.length ? [...before, ...moved.map((m) => m[0])] : before
    const now = moved.length ? [...next, ...moved.map((m) => m[1])] : next
    const key = (b: Block) => (b.t === 'tbl' ? `t${b.tid ?? 'i' + b.item}` : b.t === 'p' ? `p${b.pid}` : '')
    const nextKeys = new Set(now.map(key))
    const beforeKeys = new Set(was.map(key))
    for (const b of next) if (b.t === 'tbl' && b.item === undefined && b.tid !== undefined && !beforeKeys.has(key(b))) this.unplaced.add(b.tid)
    // paragraphs that appear / disappear
    const anchorP = [...was, ...now].find((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && beforeKeys.has(key(b)) && nextKeys.has(key(b)))
    const added = now.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && !beforeKeys.has(key(b)))
    const removed = was.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && !nextKeys.has(key(b)))
    // (paragraphs new here are converted, as an edit's are: see `commit`)
    const convert = want || added.length > 0
    for (const [pid, n] of was.reduce((m, b) => (b.t === 'p' && b.pid !== undefined ? m.set(b.pid, (m.get(b.pid) ?? 0) + 1) : m), new Map<number, number>()))
      if (n > Math.max(1, this.mostParts.get(pid) ?? 0)) this.mostParts.set(pid, n)
    const hadPids = new Set(was.flatMap((b) => (b.t === 'p' ? (b.pid !== undefined ? [b.pid] : []) : pidsIn(b))))
    // paragraphs kept but replaced by another version (undo, collaborators) must reach the worker too
    const beforeObj = new Map(was.map((b) => [key(b), b]))
    const changed = now.some((b) => b.t === 'p' && b.pid !== undefined && beforeObj.has(key(b)) && beforeObj.get(key(b)) !== b)
    const whole = !!anchorP && (added.length > 0 || removed.length > 0 || changed)
    this.writeEnds(ends, bi - 1, whole ? bi : bi + next.length)
    const stays = now.some((b) => b.t === 'tbl' && beforeKeys.has(key(b)))
    if (stays ? whole || (!anchorP && (added.length || removed.length)) : anchorP && whole) {
      // (a paragraph a page break cuts is written whole: all its parts, as they stand now)
      // (a table that stays: the paragraphs on either side of it are written on their own, those after it would stand
      // before it in the file otherwise)
      const runs: { from: number; count: number; pids: number[]; here?: number }[] = [{ from: 0, count: 0, pids: [] }]
      now.forEach((b, i) => {
        if (b.t === 'tbl' && beforeKeys.has(key(b))) return void runs.push({ from: i + 1, count: 0, pids: [] })
        const run = runs[runs.length - 1]
        run.count++
        if (b.t !== 'p' || b.pid === undefined || runs.some((r) => r.pids.includes(b.pid!))) return
        run.pids.push(b.pid)
        if (beforeKeys.has(key(b))) run.here ??= b.pid
      })
      const at = new Map(now.map((b, i) => [b.t === 'p' ? b.pid : undefined, bi + i]))
      const specs = (pids: number[]) => pids.map((pid) => this.specOf(this.st.blocks, this.partsOf(this.st.blocks, pid, at.get(pid)!), at.get(pid)))
      let gone = [...new Set(removed.map((p) => p.pid!))]
      const some = runs.filter((r) => r.pids.length).sort((x, y) => +(x.here === undefined) - +(y.here === undefined))
      if (gone.length && some[0]?.here === undefined) this.sendParas(gone[0], [], gone.slice(1)), (gone = [])
      for (const { from, count, pids, here } of some) {
        const list = specs(pids)
        if (here !== undefined) this.sendParas(here, list, gone, convert)
        else this.sendParas(list[0].from, list, [], convert, this.placeAt(bi + from, count))
        gone = []
      }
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
        const specs = [...new Set(added.map((p) => p.pid!))].map((pid) => this.specOf(this.st.blocks, added.filter((p) => p.pid === pid), bi))
        const prev = at(bi - 1)
        const after = prev ? null : at(bi + now.length)
        if (prev) this.sendParas(prev[0].pid!, [this.specOf(this.st.blocks, prev), ...specs], [], convert)
        else if (after) this.sendParas(after[0].pid!, [...specs, this.specOf(this.st.blocks, after)], [], convert)
        else this.sendParas(specs[0].from, specs, [], convert, this.placeAt(bi, now.length))
      }
    }
    for (const b of before) if (b.t === 'tbl' && !nextKeys.has(key(b)) && (b.tid !== undefined || b.item !== undefined)) this.send('docx.table', { tid: b.tid ?? -1, item: b.item, spec: null }, [], [])
    next.forEach((b, i) => {
      // (a table that is the same one is not written: see `leftAsIs`)
      if (b.t !== 'tbl' || stay.has(b)) return
      // an original table coming back (undo of its deletion) is regenerated from the model like a new one
      if (b.tid === undefined && !beforeKeys.has(key(b))) this.st.blocks[bi + i] = { ...b, tid: this.nextPid++ }
      // (the paragraphs new here, in a table new or not, are converted, see `commit`)
      const cells = pidsIn(this.st.blocks[bi + i])
      this.commitTable(bi + i, want || !beforeKeys.has(key(b)) ? cells : cells.filter((pid) => !hadPids.has(pid)))
    })
    const moving = this.moving
    this.moving = undefined
    const prevTag = this.commitTag
    if (!prevTag && history) this.commitTag = { kind: 'edit', step: this.tick + 1 }
    try {
      this.tell({ kind: 'blocks', bi, before: was, next: now, moved: moving })
    } finally {
      this.commitTag = prevTag
    }
    if (!history) this.catchUp()
    if (history) {
      const s = sel ?? this.input.lastSel ?? { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
      this.lastCommand.edited()
      this.history.push({ pas: [], before: [], after: [], blocks: { bi, before, after: next }, selBefore: this.input.lastSel ?? s, selAfter: s, label: 'table', t: Date.now(), at: ++this.tick, made: this.tick, ...(this.settling !== undefined ? { move: this.settling } : {}) })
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
      pid: this.nextPid++, from: tpl.from ?? tpl.pid, orig: [], edited: true, pd: { style: '', list: 'none', pageBreak: false }, sid: undefined,
    }
  }

  insertTable(rowsN: number, colsN: number) {
    const sel = this.input.sel()
    let bi = sel ? Number(sel.f.pa.split('.')[0]) : -1
    // (after the paragraph, all of it: a page break cuts some into parts, which the file writes as one paragraph)
    while (bi >= 0 && this.st.blocks[bi]?.t === 'p' && (this.st.blocks[bi + 1] as Paragraph | undefined)?.t === 'p' && (this.st.blocks[bi + 1] as Paragraph).pid === (this.st.blocks[bi] as Paragraph).pid) bi++
    const p = this.st.blocks[bi]
    if (!sel || sel.f.pa.includes('.') || p?.t !== 'p' || p.pid === undefined) return
    const t: Table = { ...this.puts(newTable(rowsN, colsN, this.widthAt(bi), () => this.emptyPara(p))), tid: this.nextPid++ }
    // (an empty paragraph gives the table its place and goes below it, as in Word. Not after another table: the two
    // would be one)
    const prev = this.st.blocks[bi - 1]
    const instead = prev?.t !== 'tbl' && this.isEmptyPara(bi)
    const after: Block[] = instead ? [t, p] : [p, t]
    const nextBlock = this.st.blocks[bi + 1]
    if (!instead && (!nextBlock || nextBlock.t !== 'p')) {
      const [a, b] = this.parted(p, this.emptyPara(p))
      after.splice(0, 2, a, t, b)
    }
    const at = { pa: `${instead ? bi : bi + 1}.0.0.0`, o: 0 }
    this.asTracked(() => this.replaceBlocks(bi, 1, after, { a: at, f: at }))
  }

  /** a table put in here: suggesting, it is inserted, all of it */
  private puts(t: Table): Table {
    return this.tracking ? insertedTable(t, this.mark(), !this.client.info?.imported) : t
  }

  /** `a` and `b`, one paragraph until a table was put in between: suggesting, `a` ends anew, and is one with `b` again when that is rejected */
  private parted(a: Paragraph, b: Paragraph): [Paragraph, Paragraph] {
    return this.tracking && !this.client.info?.imported ? [{ ...a, end: this.mark(), edited: true }, { ...b, end: a.end ?? b.end }] : [a, b]
  }

  /** an empty paragraph for a cell like `tpl` */
  private cellPara(tpl: { blocks: Block[] }): Paragraph {
    const p = tpl.blocks.find((b): b is Paragraph => b.t === 'p') ?? (this.st.blocks.find((b) => b.t === 'p' && b.pid !== undefined) as Paragraph)
    // (what the template cell's paragraph changes of the one it was made from comes along: a cell of a table made in a
    // heading has the heading's paragraph properties, and its own style taken off; without it, the new cell was a heading;
    // not a page break before it)
    return { ...this.emptyPara(p), pd: { ...p.pd, pageBreak: false }, ps: p.ps, sid: p.sid }
  }

  /** the table at `bi` as a change of it starts from: with a grid, where the file's holds only placeholders */
  private tableAt(bi: number): Table | undefined {
    const t = this.st.blocks[bi]
    return t?.t === 'tbl' ? this.gridded(t, bi) : undefined
  }

  /** `t`, which stands at `bi`, with a grid, where the file's holds only placeholders */
  gridded(t: Table, bi: number): Table {
    return t.fit ? { ...t, cols: columnWidths(t, this.widthAt(bi)), fit: undefined } : t
  }

  /**
   * Structural table edit at the caret's cell; suggesting, a tracked change. False, with nothing done: the marks of a
   * file cannot say this one (a column under a cell that goes over several).
   */
  tableOp(kind: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol' | 'delTable'): boolean {
    const sel = this.input.sel()
    if (!sel || !sel.f.pa.includes('.')) return true
    const [bi, ri, ci] = sel.f.pa.split('.').map(Number)
    const t = this.tableAt(bi)
    if (!t) return true
    const mark = this.tracking ? this.mark() : undefined
    if (!mark || !kind.startsWith('del')) return this.asTracked(() => this.tableStep(kind, sel, t, mark))
    const { cells } = gridOf(t)
    const g = cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    if (kind === 'delCol' && strikeCol(t, g, mark, (tpl) => this.cellPara(tpl)) === undefined) return false
    // (a merged cell goes with the last of its rows that is shown, and is of the next one until then)
    const goes = (c: GridCell) => t.rows.slice(c.ri, c.ri + c.cell.rowSpan).every((r, k) => c.ri + k === ri || r.tc?.k === 'del' || isHidden(r)) && c.ri <= ri && ri < c.ri + c.cell.rowSpan
    const inside = new Set(cells.flatMap((c) => (kind === 'delTable' || (kind === 'delCol' ? c.g === g : goes(c)) ? [`${bi}.${c.ri}.${c.ci}`] : [])))
    this.together(() => {
      for (const pa of this.parasIn(bi, bi)) if (inside.has(pa.slice(0, pa.lastIndexOf('.')))) this.strikeText(pa, mark)
      this.asTracked(() => this.tableStep(kind, sel, this.tableAt(bi)!, mark))
    })
    this.emitState(this.pendingSel)
    return true
  }

  /** the structure of `tableOp`; with a `mark`, as a tracked change. False: see there */
  private tableStep(kind: Parameters<DocxEditor['tableOp']>[0], sel: Sel, t: Table, mark: TrackMark | undefined): boolean {
    const [bi, ri, ci] = path(sel.f.pa)
    const at = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)
    const g = at?.g ?? 0
    const mk = (tpl: { blocks: Block[] }) => this.cellPara(tpl)
    let next: Table | null = t
    let caret = `${bi}.${ri}.${ci}.0`
    switch (kind) {
      case 'rowAbove':
        next = insertRow(t, ri, false, mk)
        if (mark) next = insertedRows(next, mark, ri, ri + 1)
        caret = `${bi}.${ri}.0.0`
        break
      case 'rowBelow':
        next = insertRow(t, ri, true, mk)
        const to = newRowAt(t, ri, true)
        if (mark) next = insertedRows(next, mark, to, to + 1)
        caret = `${bi}.${to}.0.0`
        break
      case 'colLeft':
      case 'colRight': {
        // (the sides are those seen: of a right-to-left table the column at the left is the one after)
        const after = (kind === 'colRight') !== !!t.bidi
        // (after a merged cell: after the last column it covers)
        next = insertCol(t, after ? g + Math.max(1, at?.cell.colSpan ?? 1) - 1 : g, after, mk)
        if (after) caret = `${bi}.${ri}.${ci + 1}.0`
        break
      }
      case 'delRow':
        next = mark ? strikeRows(t, (i) => i === ri, mark, mk) : deleteRow(t, ri, mk)
        if (next) {
          // (the row after it; where rows stay, marked, the next one that does not go, else the one before)
          const left = next.rows.flatMap((x, i) => ((mark && x.tc?.k === 'del') || isHidden(x) ? [] : [i]))
          caret = `${bi}.${left.find((i) => i >= ri) ?? left[left.length - 1] ?? Math.min(ri, next.rows.length - 1)}.0.0`
        }
        break
      case 'delCol': {
        next = mark ? strikeCol(t, g, mark, mk)! : deleteCol(t, g)
        if (mark && next?.cols.length === t.cols.length) break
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
        next = mark ? strikeRows(t, () => true, mark, mk) : null
        if (next && this.para(String(bi + 1))) caret = String(bi + 1)
        break
    }
    if (mark && next && (kind === 'colLeft' || kind === 'colRight')) {
      const cells = insertedCells(t, next, mark)
      if (!cells) return false
      next = cells
    }
    if (!next) {
      const to = this.beside(bi)
      const at = to && { pa: path(to.pa)[0] > bi ? shiftPaBlock(to.pa, -1) : to.pa, o: to.o }
      this.replaceBlocks(bi, 1, [], at ? { a: at, f: at } : null)
      return true
    }
    next = { ...next, tid: t.tid ?? this.nextPid++ }
    // (a cell may start with a table: in its first paragraph)
    const [, r, c] = caret.split('.').map(Number)
    const first = next.rows[r]?.cells[c]?.blocks.findIndex((b) => b.t === 'p') ?? 0
    if (first > 0) caret = `${bi}.${r}.${c}.${first}`
    this.replaceBlocks(bi, 1, [next], { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } })
    return true
  }

  /** The cells the selection covers (a caret in a cell: that cell), grown to whole merged cells. `cells`: how many are shown. */
  cellRange(sel: Sel | null = this.input.sel()): { bi: number; t: Table; rect: CellRect; cells: number } | null {
    if (!sel) return null
    const a = path(sel.a.pa)
    const f = path(sel.f.pa)
    if (a.length < 4 || f.length < 4 || a[0] !== f[0]) return null
    const t = this.tableAt(a[0])
    if (!t) return null
    const rect = rectOf(t, [a[1], a[2]], [f[1], f[2]])
    return rect ? { bi: a[0], t, rect, cells: cellsIn(t, rect).length } : null
  }

  /** replaces the table of a cell range, caret in the range's top-left cell */
  private putTable(bi: number, t: Table, next: Table, r0: number, g0: number) {
    const gc = gridOf(next).at(r0, g0)
    const caret = `${bi}.${gc?.ri ?? r0}.${gc?.ci ?? 0}.0`
    this.replaceBlocks(bi, 1, [{ ...next, tid: t.tid ?? this.nextPid++ }], { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } })
  }

  /** replaces a table by one with the same cells that looks different: what is selected in it stays selected, for the next command */
  private dressCells(r: { bi: number; t: Table }, next: Table) {
    this.replaceBlocks(r.bi, 1, [{ ...next, tid: r.t.tid ?? this.nextPid++ }], this.input.sel())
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
    const t = this.tableAt(bi)
    if (!t) return false
    const g = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    const next = unmergeCell(t, ri, ci, (tpl) => this.cellPara(tpl))
    if (!next) return false
    this.putTable(bi, t, next, ri, g)
    return true
  }

  /** Borders of the selected cells; `css` is the line drawn ('0.5pt solid #000000'). */
  setCellBorders(preset: BorderPreset, css = '0.5pt solid #000000') {
    const r = this.cellRange()
    // (left and right are the sides seen: a right-to-left table says them the other way round)
    const side = r?.t.bidi && preset === 'left' ? 'right' : r?.t.bidi && preset === 'right' ? 'left' : preset
    if (r) this.dressCells(r, setBorders(r.t, r.rect, side, css))
  }

  /** Fill of the selected cells (null: no fill). */
  setCellShade(color: string | null) {
    const r = this.cellRange()
    if (r) this.dressCells(r, patchCells(r.t, r.rect, (c) => ({ ...c, shd: color ?? undefined, set: { ...c.set, shd: true } })))
  }

  setCellVAlign(v: 'top' | 'middle' | 'bottom') {
    const r = this.cellRange()
    if (r) this.dressCells(r, patchCells(r.t, r.rect, (c) => ({ ...c, vAlign: v === 'top' ? undefined : v, set: { ...c.set, vAlign: true } })))
  }

  /** Makes the selected columns (one cell selected: every column) the same width. */
  distributeColumns() {
    const r = this.cellRange()
    if (r) this.dressCells(r, distributeCols(r.t, r.cells > 1 ? r.rect : undefined))
  }

  /** Column widths of a table (pt), e.g. after dragging a column edge. */
  setColumnWidths(bi: number, cols: number[]) {
    const t = this.tableAt(bi)
    if (!t || cols.length !== t.cols.length || cols.some((w) => !(w > 0))) return
    this.replaceBlocks(bi, 1, [{ ...t, cols: cols.map((w) => +w.toFixed(2)), tid: t.tid ?? this.nextPid++ }], this.input.lastSel)
  }

  // ---------------------------------------------------------------- inserts

  /**
   * `file` as a picture of the document (see `officePicture`): the part a run shows, and its size on paper in px.
   * Undefined for one that cannot be put in: its format, where that is why, is noted in `refused`.
   */
  private async addPicture(file: Blob, refused: string[]) {
    try {
      const { bytes, ext, svg, size } = await officePicture(file, this.client.info)
      return { ...(await this.client.call('docx.image', bytes, ext, svg)), dims: size ?? (await imageSize(file)) }
    } catch (e) {
      console.warn('[office-engine] picture not inserted', e)
      const format = refusedFormat(e, file)
      if (format) refused.push(format)
      return undefined
    }
  }

  /** `w` × `h` px as points, scaled down to fit the text area where `pa` stands: `room` wide, its page's text high */
  private fitted({ w, h }: { w: number; h: number }, pa: string, room = this.roomAt(pa)) {
    const scale = Math.min(1, room / Math.max(1, w * 0.75), this.heightAt(path(pa)[0]) / Math.max(1, h * 0.75))
    return { w: +(w * 0.75 * scale).toFixed(1), h: +(h * 0.75 * scale).toFixed(1) }
  }

  async insertImages(files: Blob[], at?: Sel) {
    const sel = at ?? this.input.sel()
    if (!sel) return
    const runs: Inline[] = []
    const refused: string[] = []
    for (const f of files) {
      const added = await this.addPicture(f, refused)
      if (added) runs.push({ t: 'img', target: added.path, ...this.fitted(added.dims, ordered(this, sel)[0].pa), rid: added.rid })
    }
    if (refused.length) this.refusedPictures(refused)
    if (runs.length) opInsertRuns(this, sel, [runs as RRun[]], { label: 'image' })
  }

  // ---------------------------------------------------------------- as you type

  /** the text of `p` up to `o`, with a sign for each character that is not plain text of its author (see autoformat.ts) */
  private plainText(p: Paragraph, o: number): string {
    return sliceRuns(p.runs as RRun[], 0, o).map((r) => {
      if (r.t !== 'text') return OBJECT.repeat(rlen(r))
      const is = r as Inline & { t: 'text' }
      return is.tc?.k === 'del' ? GONE.repeat(is.text.length) : linkOf(r) !== undefined || CODE_FONT.test(is.s?.font ?? '') ? TAKEN.repeat(is.text.length) : is.text
    }).join('')
  }

  onTyped(at: Pos, text: string, entered = false) {
    const { links, lists, typography, lang } = this.autoFormat
    const end = text.at(-1) ?? ''
    if (!((links || lists) && /\s/.test(end)) && !(typography && /[\s"').]/.test(end))) return
    const to = entered ? at : this.input.caret?.f
    const p = to && this.para(to.pa)
    if (!to || !p || p.ro || p.pid === undefined || p.code !== undefined) return
    const before = this.plainText(p, to.o) + (entered ? '\n' : '')
    const list = lists ? typedList(before) : undefined
    if (list && this.listTyped(to, p, list)) return
    const markdown = this.client.info?.imported === 'markdown'
    const found = links && /\s/.test(end) ? typedLinks(before, markdown) : []
    if (found.length) return void this.linkTyped(to.pa, p, found, this.history[this.history.length - 1]).catch((e) => console.error('[office-engine] link failed', e))
    const r = typography ? retyped(before, lang) : null
    if (!r) return
    const runs = p.runs as RRun[]
    const [left, rest] = splitRuns(runs, r.at)
    const [mid, right] = splitRuns(rest, r.end - r.at)
    const ins = r.sup ? formatRange(mid, 0, plen(mid), { va: 'sup' }, { va: 'sup' }) : [{ ...mid[0], text: r.text! }]
    const by = plen(ins) - plen(mid)
    if (r.sup && this.onOthers(mid)) return
    const moved = (x: Pos): Pos => (x.pa === to.pa && x.o >= r.end ? { ...x, o: x.o + by } : x)
    const now = this.input.caret ?? { a: to, f: to }
    this.asTracked(() => this.replace([to.pa], [this.withRuns(p, normalize([...left, ...ins, ...right]))], { a: moved(now.a), f: moved(now.f) }, r.sup ? { label: 'format' } : { label: 'autoformat', keep: [r.at, plen(right)] }))
    // (French: the space inside the closing quote ends the address before it)
    const quoted = links && r.text?.startsWith('\u00A0') ? typedLinks(before.slice(0, r.at) + '\u00A0', markdown) : []
    const next = quoted.length ? this.para(to.pa) : undefined
    if (next) void this.linkTyped(to.pa, next, quoted, this.history[this.history.length - 1]).catch((e) => console.error('[office-engine] link failed', e))
  }

  /**
   * The paragraph whose text up to `at` is `1. ` or `- ` made an item of such a list, without that text: one step of Undo.
   * False where it stays text: in an item, a heading, where the item would not be tracked, or cannot be one (`takesKind`).
   */
  private listTyped(at: Pos, p: Paragraph, list: 'bullet' | 'number'): boolean {
    const sel = { a: at, f: at }
    if (this.tracking || !this.takesKind(sel, { list })) return false
    // (the lines of a `<pre>` would be one in the file)
    if (this.client.info?.imported === 'html' && runsText(p.runs as RRun[]).includes('\n')) return false
    const all = this.parasIn(0, this.st.blocks.length - 1)
    const id = this.listIds(all)
    // (it says 1: it does not go on from a list the document has, nor does one of those go on from it)
    const restart = list === 'number' && all.some((pa) => listOf(this.para(pa)) === 'number') ? { id: id(), lvl: 0, apart: id() } : undefined
    const pd: ParaDirty = { ...p.pd, list, ilvl: 0 }
    inList(pd, restart)
    const [, rest] = splitRuns(p.runs as RRun[], at.o)
    const now = { pa: at.pa, o: 0 }
    this.replace([at.pa], [{ ...this.withRuns(p, rest), pd }], { a: now, f: now }, { label: 'autoformat', keep: [0, plen(rest)], want: true, apart: true })
    return true
  }

  /** once no word is composed: the paragraph under one is not built anew. The editor taken away meanwhile, none is any more */
  private async composedAll() {
    while (this.input.isComposing && this.input.attached) await new Promise((r) => setTimeout(r, 50))
  }

  /**
   * The addresses `links` typed in paragraph `p` made links, one step of Undo. The document takes an address in its own
   * time: by then the paragraph can stand elsewhere, and what was typed (`step`) can be undone or changed: it stays then.
   */
  private async linkTyped(pa: string, p: Paragraph, links: TextLink[], step: Entry | undefined) {
    const at = this.paraPos({ pa, o: 0 })
    const text = runsText(p.runs as RRun[])
    const lks = await Promise.all(links.map((l) => this.client.call('docx.link', l.href).catch(() => undefined)))
    await this.composedAll()
    const to = at && this.posOf(at)
    const now = to && this.para(to.pa)
    const caret = this.input.caret
    if (!now || now.ro || !caret || !step || !this.history.includes(step) || this.future.length) return
    const plain = this.plainText(now, Infinity)
    let runs = now.runs as RRun[]
    links.forEach((l, i) => {
      const lk = lks[i]
      const word = text.slice(l.start, l.end)
      // (where it was typed; text put in before it moved it: where it is, when it is there once)
      const from = plain.startsWith(word, l.start) ? l.start : plain.indexOf(word)
      if (!lk || from < 0 || (from !== l.start && plain.indexOf(word, from + 1) >= 0)) return
      const [left, rest] = splitRuns(runs, from)
      const [mid, right] = splitRuns(rest, l.end - l.start)
      if (this.onOthers(mid)) return
      runs = [...left, ...mid.map((r) => linked(r, l.href, lk)), ...right]
    })
    if (runs === now.runs) return
    // (drawn at once: no key asked for it, and a word whose composition began before the page was drawn anew would go with
    // the old paragraph)
    flushSync(() => {
      const focused = this.input.focused
      this.asTracked(() => this.replace([to.pa], [this.withRuns(now, runs)], caret, { label: 'format', want: true }))
      if (!focused) this.pendingNoRefocus = true
    })
  }

  /** Holds the selection for a link that is asked for (`setLink`); let go of with `asked.drop`. Undefined: there is none. */
  holdLink(): TextHeld | undefined {
    const sel = this.input.sel()
    return sel ? this.asked.link(sel) : undefined
  }

  /** `at`: the selection the link is for; `held`: what it was asked for, where that is by then */
  async setLink(url: string | null, at: Sel | null = this.input.sel(), held?: TextHeld) {
    const was = at && this.state(at)?.link
    const href = !url ? undefined : url === was ? url : typedHref(url, was ?? undefined)
    // (refused by the worker when following it could run code, javascript:, data:…, or reach outside: file:, C:\…)
    const lk = href === undefined ? undefined : await this.client.call('docx.link', href)
    // (something may have been written before it while the worker answered)
    let sel = held ? this.asked.selOf(held) : at
    if (!sel) return
    // a caret inside a link: the whole link is meant (Remove, a new address), the caret stays where it is
    const caret = sel
    const span = !held && collapsed(sel) ? linkSpan((this.para(sel.a.pa)?.runs ?? []) as RRun[], sel.a.o) : null
    const inLink = span ? { a: { pa: sel.a.pa, o: span[0] }, f: { pa: sel.a.pa, o: span[1] } } : held?.text && this.asked.at(held)
    if (inLink) sel = inLink
    if (!collapsed(sel)) sel = this.wholeFieldLinks(sel)
    // (a new link at the caret is text put in; on text that is there it is a format of it)
    if ((!url || !collapsed(sel) || inLink) && this.untracked()) return
    if (!url || href === undefined || lk === undefined) {
      this.patchRuns(sel, (r) => (r.t === 'text' ? unlinked(r) : { ...r, href: undefined, lk: undefined }), caret, {})
      return
    }
    const style: RunSet = { ...LINK_LOOK }
    if (collapsed(sel) && !inLink) {
      const near = runAt((this.para(sel.a.pa)?.runs ?? []) as RRun[], sel.a.o)
      const s = (near && unlinked(near).s) ?? {}
      opInsertRuns(this, sel, [[{ t: 'text', text: url, href, lk, s: { ...s, ...LINK_LOOK }, d: style } as RRun]], { label: 'link', want: true } as ReplaceOpts)
      return
    }
    // (an object in the link that was goes with the new one; its look is not set)
    this.patchRuns(sel, (r) => (r.t === 'text' ? linked(r, href, lk) : r.t === 'img' ? { ...r, href, lk } : { ...r, lk }), caret, { lk })
  }

  /**
   * `sel` with a link made by a field taken whole where it is taken in part: such a link is its field, which stays or
   * goes as one.
   */
  private wholeFieldLinks(sel: Sel): Sel {
    const [s, e] = ordered(this, sel)
    const out = [s, e].map((at, end) => {
      const runs = (this.para(at.pa)?.runs ?? []) as RRun[]
      let pos = 0
      const spans = runs.map((r) => ({ a: pos, b: (pos += rlen(r)) }))
      const k = spans.findIndex((x) => (end ? x.a < at.o && at.o <= x.b : x.a <= at.o && at.o < x.b))
      const link = linkFieldAt(runs, k)
      return link ? { pa: at.pa, o: end ? link.b : link.a } : at
    })
    return { a: out[0], f: out[1] }
  }

  /** applies `fn` to the text runs inside the selection; `caret`: the selection afterwards; `link`: the link put there, if any */
  private patchRuns(sel: Sel, fn: (r: RRun) => RRun, caret = sel, link?: { lk?: string }) {
    const r = link ? this.heldParas(sel) : this.selectedParas(sel)
    if (!r) return
    /** where the marks of fields that go with their link were, by paragraph */
    const gone = new Map<string, number[]>()
    let pas = r.pas
    let next = pas.map((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      const [left, rest] = splitRuns(p.runs as RRun[], a)
      const [mid, right] = splitRuns(rest, b - a)
      // (a link made by a field, all of its result selected: it is its marks, taken out here, in the model, as they count
      // as characters there. What is no text in it does not say it is in a link: it goes to the one that is put there)
      const fields = link ? linkFields(p.runs as RRun[]).filter((f) => a <= f.a && f.b <= b) : []
      const dead = new Set(fields.flatMap((f) => f.own))
      const inside = new Set(link?.lk ? fields.flatMap((f) => (p.runs as RRun[]).slice(f.from, f.to)) : [])
      // (`link`: the pictures, fields and marks in a link too: what a link is taken off must not stay in it)
      let runs = [...left, ...mid.map((x) => (x.t === 'text' || (link && x.lk) || (inside.has(x) && !dead.has(x)) ? fn(x) : x)), ...right]
      if (dead.size) {
        let o = 0
        const at: number[] = []
        runs.forEach((x) => {
          if (dead.has(x)) at.push(o)
          o += rlen(x)
        })
        gone.set(pa, at)
        runs = runs.filter((x) => !dead.has(x))
      }
      return this.withRuns(p, runs)
    })
    if (link) ({ pas, next } = this.linkBreaks(r, next, link.lk))
    // (converted again: how the text looks under a link, or without one, is what the file written says)
    const moved = (at: Pos): Pos => ({ pa: at.pa, o: at.o - (gone.get(at.pa)?.filter((o) => o < at.o).length ?? 0) })
    // (taking a field's marks out is part of the link's change, not of the text: it is not tracked)
    this.replace(pas, next, gone.size ? { a: moved(caret.a), f: moved(caret.f) } : caret, { label: gone.size ? 'unlink' : 'format', want: true })
  }

  /**
   * What an edit of the link over `r` (to `lk`, or to none) does to the page breaks, which a save writes in the link
   * the model names (`br.lk`). A break in a link inside the selection is treated as an object in a link is. At each end
   * of the selection, where the link there is taken off: the breaks next to it that are in that link, through parts with
   * no runs, stay where a run still in the link stands beyond them (they are inside what is left of it). Otherwise
   * nothing but breaks is left of the link on that side, and they go with the text: no link is left around bare breaks,
   * which nobody could see or select. `next`: the parts `r.pas`, their runs done; returned with every part whose break
   * changes.
   */
  private linkBreaks(r: { pas: string[]; s: { pa: string; o: number }; e: { pa: string; o: number } }, next: Paragraph[], lk: string | undefined) {
    const pas = [...r.pas]
    const out = [...next]
    const relink = (p: Paragraph): Paragraph => {
      const { lk: _lk, ...br } = p.br!
      return { ...p, br: lk ? { ...br, lk } : br, edited: true }
    }
    const runsOf = (p: Paragraph) => (p.runs as RRun[]).filter((x) => rlen(x))
    // what is selected, in order: the link of each break and run
    const links = r.pas.flatMap((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      const br = i && this.para(r.pas[i - 1])!.pid === p.pid ? p.br : undefined
      if (br?.lk && br.lk !== lk) out[i] = relink(out[i])
      return [...(br ? [br.lk] : []), ...runsOf({ ...p, runs: sliceRunsOf(p, a, b) }).map((x) => x.lk)]
    })
    const outward = (by: -1 | 1, from: string, gone: string) => {
      const passed: [string, Paragraph][] = []
      for (let at = from, p = this.para(at)!; ; ) {
        const to = shiftPa(at, by)
        const q = this.para(to)
        if (!q || q.pid !== p.pid) break
        // (the break between the two parts is the later one's)
        const [where, part] = by < 0 ? [at, p] : [to, q]
        if (part.br?.lk !== gone) break
        passed.push([where, part])
        const runs = runsOf(q)
        if (runs.length) {
          if (runs[by < 0 ? runs.length - 1 : 0].lk === gone) return
          break
        }
        at = to
        p = q
      }
      for (const [where, part] of passed) {
        const i = pas.indexOf(where)
        if (i >= 0) out[i] = relink(out[i])
        else if (by < 0) {
          pas.unshift(where)
          out.unshift(relink(part))
        } else {
          pas.push(where)
          out.push(relink(part))
        }
      }
    }
    const first = links[0]
    const last = links[links.length - 1]
    if (first && first !== lk && r.s.o === 0) outward(-1, r.s.pa, first)
    if (last && last !== lk && r.e.o === plen(this.para(r.e.pa)!.runs as RRun[])) outward(1, r.e.pa, last)
    return { pas, next: out }
  }

  insertPageBreak() {
    const sel = this.input.sel()
    if (!sel || this.untracked()) return
    const p = this.para(sel.f.pa)
    if (!p || sel.f.pa.includes('.')) return
    const o = outOfInstruction(p.runs as RRun[], sel.f.o, true)
    const [l, r] = splitRuns(p.runs as RRun[], o)
    const [a, b] = this.carryOver([sel.f.pa], p, o, ...this.split(p, l, r, false))
    // (a property of the paragraph cannot say that somebody put the break in, and Word does not go by it on an empty
    // paragraph that ends a section: there it is written as Word writes one, in the text before a paragraph mark. While
    // changes are tracked both are inserted, and any program can take them back)
    const ends = !r.length && this.st.blocks[Number(sel.f.pa) + 1]?.t === 'sect'
    if ((this.tracking || ends) && !this.client.info?.imported) {
      const tc = this.tracking ? this.mark() : undefined
      const cut: Paragraph = { ...a, runs: [], marker: undefined, holds: undefined, pb: true, br: tc ? { tc } : {}, mark: true, ...(tc && { end: tc }), edited: true }
      const after = { a: { pa: shiftPa(sel.f.pa, 2), o: 0 }, f: { pa: shiftPa(sel.f.pa, 2), o: 0 } }
      return void this.replace([sel.f.pa], [a, cut, tc ? { ...b, end: a.end ?? b.end } : b], after, { label: 'pagebreak', want: true, keep: [o, plen(r)], ...(tc && { marked: true }) })
    }
    const b2 = { ...b, pb: true, pd: { ...(b.pd ?? {}), pageBreak: true } }
    this.replace([sel.f.pa], [a, b2], { a: { pa: shiftPa(sel.f.pa, 1), o: 0 }, f: { pa: shiftPa(sel.f.pa, 1), o: 0 } }, { label: 'pagebreak', want: true, keep: [o, plen(r)] })
  }

  /** scales the selected image (factor) or fits it to the page width */
  resizeImage(f: number | 'fit') {
    const sel = this.input.sel()
    if (!sel) return
    const [s] = ordered(this, sel)
    const changed = this.patchObjects(sel, (x) => {
      // (a picture that is not in the document is as large as its words)
      if (x.t !== 'img' || x.away !== undefined || this.refused(x, 'size')) return x
      // (a turned picture fits by its turned frame)
      const k = f === 'fit' ? this.roomAt(s.pa) / turnedSize(x.w, x.h, x.look?.rot).w : f
      return { ...x, w: +(x.w * k).toFixed(1), h: +(x.h * k).toFixed(1), resized: true }
    })
    if (changed) this.pendingSel = { a: s, f: { ...s, o: s.o + 1 } }
  }

  /** whether it changed anything: a command that changes nothing is no step to undo, and nothing to send */
  private patchObjects(sel: Sel, fn: (x: Inline) => Inline): boolean {
    const [s, e] = ordered(this, sel)
    const p = this.para(s.pa)
    if (!p || s.pa !== e.pa) return false
    const [left, rest] = splitRuns(p.runs as RRun[], s.o)
    const [mid, right] = splitRuns(rest, e.o - s.o)
    const next = (mid as Inline[]).map(fn)
    if (next.every((x, i) => x === mid[i])) return false
    this.replace([s.pa], [this.withRuns(p, [...left, ...next, ...right] as RRun[])], sel, { label: 'image' })
    return true
  }

  pasteRich(sel: Sel, data: DataTransfer): boolean {
    const html = data.getData('text/html')
    const own = this.clips.find(html, data.getData('text/plain'))
    // into a code block: the plain text, its lines kept in the block (and a footnote's mark, which a save writes as its text)
    if (this.para(sel.a.pa)?.code !== undefined && !(own && this.client.info?.imported === 'markdown' && callsNote(own.blocks))) return false
    if (own) {
      this.together(() => this.insertClip(sel, own))
      return true
    }
    const inCell = sel.a.pa.includes('.') || sel.f.pa.includes('.')
    const failed = (e: Error) => console.error('[office-engine] paste failed', e)
    const read = (tables: boolean, source = html, cells = false) => {
      const pictures: Pictures = { named: this.client.info?.imported === 'markdown', left: 0 }
      return { items: htmlToParas(source, true, { tables, paste: true, pictures, cells }), left: pictures.left }
    }
    const told = ({ left }: { left: number }) => left && this.onPicturesLeft?.(left)
    // cells into cells (before the pictures: a spreadsheet gives one of its cells along with them)
    const whole = inCell && html ? read(true) : undefined
    const cells = whole && cellsOnly(whole.items)
    const first = cells && this.fillFrom(sel)
    if (first !== undefined) {
      told(whole!)
      void this.pasteCells(first, cells!, () => this.pasteItems(sel, read(false).items, isOurs(html))).catch(failed)
      return true
    }
    const files = Array.from(data.files ?? []).filter((f) => f.type.startsWith('image/'))
    // A spreadsheet or a word processor gives a picture of what was copied along with it: the picture is taken only when
    // the HTML says no more than that there is one (nor does its alternative text: this reads without `pictures`).
    const says = (p: PastedPara) => !!p.table || p.runs.some((r) => r.t !== 'img' && (r.t !== 'text' || r.text.trim()))
    if (files.length && !(html && htmlToParas(html, true, { tables: !inCell, paste: true }).some(says))) {
      void this.insertImages(files, sel)
      return true
    }
    if (!html) return false
    // tables are made at top level only: in a cell a pasted table is lines of text
    const tables = !inCell
    const put = (source: string) => {
      const kept = this.keepsCells()
      const pasted = read(tables, source, tables && kept)
      // (an item that is a heading cannot be saved in a file kept as its source: it is the item, in bold)
      const items = kept ? pasted.items : pasted.items.map((p) => (p.list && p.heading ? { ...p, heading: undefined, runs: p.runs.map(inBold) } : p))
      told(pasted)
      if (!items.length) return false
      // (a word out of a heading or an item is a word)
      const part = items.length === 1 && isPartOfPara(source)
      if (part) items[0] = { runs: items[0].runs, table: items[0].table }
      void this.pasteItems(sel, items, !part && isOurs(source)).catch(failed)
      return true
    }
    // (of one picture among text, the HTML may only name a file on its author's computer: the picture given is that one)
    if (files.length === 1 && html.match(/<img\b/gi)?.length === 1 && /<img\b[^>]*\ssrc\s*=\s*["']file:/i.test(html)) {
      void dataAddress(files[0])
        .then((url) => put(html.replace(/(<img\b[^>]*\ssrc\s*=\s*)(["'])file:[^"']*\2/i, `$1"${url}"`)))
        .catch(failed)
      return true
    }
    return put(html)
  }

  /** the paragraphs kept at a copy, put in at `sel` (see own-clipboard.ts) */
  private insertClip(sel: Sel, clip: Clip) {
    // (rows and cells marked deleted are left out of a copy, as text is: see `cleaner`)
    if (!clip.cut || this.tracking) clip = { ...clip, blocks: live(clip.blocks) }
    // (nor is a table of which only hidden rows were copied)
    clip = { ...clip, blocks: clip.blocks.filter((b) => b.t !== 'tbl' || b.rows.length) }
    const inCell = sel.a.pa.includes('.') || sel.f.pa.includes('.')
    // (a page or column break that does nothing in the table cell it was copied from would begin a page here once saved)
    if (!inCell) clip = { ...clip, blocks: clip.blocks.map((b) => (b.t === 'p' && b.runs.some((r) => r.t === 'shape' && r.idle) ? { ...b, runs: b.runs.filter((r) => r.t !== 'shape' || !r.idle) } : b)) }
    // cells into cells, each into the one at its place
    const [table] = clip.blocks
    if (inCell && table.t === 'tbl' && clip.blocks.length === 2 && !plen((clip.blocks[1] as Paragraph).runs as RRun[]) && table.rows.flatMap((r) => r.cells).length > 1) {
      const first = this.fillFrom(sel)
      if (first !== undefined) {
        const clean = this.cleaner(clip, false)
        const item: PastedPara = {
          runs: [],
          table: table.rows.map((r) => r.cells.map((c) => ({ colSpan: c.colSpan, rowSpan: c.rowSpan, paras: c.blocks.flatMap((b) => (b.t === 'p' ? [{ runs: clean(b) }] : [])) }))),
        }
        void this.pasteCells(first, item, async () => this.insertClip(sel, { ...clip, blocks: textBlocks(clip.blocks) }), true)
        return
      }
    }
    // (tracked changes only: a paragraph with a look of its own is none. It is its text, in paragraphs that look as the
    // one it goes into, as anything pasted there)
    if (this.tracksOnly && !inCell && clip.blocks.some((b) => b.t === 'tbl')) {
      const here = this.para(ordered(this, sel)[0].pa)
      if (!here) return
      const look = this.lineLike(here)
      clip = { ...clip, whole: false, blocks: clip.blocks.map((b) => (b.t === 'p' ? { ...look, runs: b.runs } : b)) }
    } else if (this.tracksOnly) {
      const clean = this.cleaner(clip, false)
      opInsertRuns(this, sel, textBlocks(clip.blocks).map((b) => clean(b as Paragraph) as RRun[]), { label: 'paste', want: true })
      return
    }
    let following: string | undefined
    if (!collapsed(sel)) {
      const over = typedOver(this, sel)
      if (!this.removable(over.sel)) return
      following = over.next
      opDelete(this, over.sel)
      const at = this.pendingSel!.f
      sel = { a: at, f: at }
    }
    const plan = planAt(this, sel, clip.blocks.length > 1)
    if (!plan) return
    const p = plan.paras[0] as Paragraph
    const { pa, o } = plan.at
    if (p.code !== undefined && !callsNote(clip.blocks)) return opInsert(this, sel, docxToText(clip.blocks.map(withoutGuides)))
    const [left, right] = splitRuns(p.runs as RRun[], o)
    if (p.code !== undefined) {
      const clean = this.cleaner(clip, false)
      const s = (left.at(-1) ?? right[0])?.s ?? {}
      const text = (t: string): Inline => ({ t: 'text', text: t, s })
      const runs = textBlocks(clip.blocks).flatMap((b, i) => [
        ...(i ? [text('\n')] : []),
        ...clean(b as Paragraph).flatMap((r) => (r.t === 'text' ? [{ ...text(r.text), ...(r.tc ? { tc: r.tc } : {}) }] : r.t === 'ref' || r.t === 'img' ? [r] : [])),
      ]) as RRun[]
      const end = { pa, o: o + plen(runs) }
      this.replace([pa], [this.withRuns(p, normalize([...left, ...runs, ...right]))], { a: end, f: end }, { label: 'paste', want: true, keep: [o, plen(right)] })
      return
    }
    // (a cell holds no table of its own here: a table pasted into one is its paragraphs)
    let items = pa.includes('.') ? textBlocks(clip.blocks) : clip.blocks
    // (a suggested one of another look stands before the paragraph that is there: see `ownLine`)
    const [one] = items
    if (this.tracking && items.length === 1 && one.t === 'p' && clip.whole && !plen(p.runs as RRun[]) && this.takesKind(sel, { list: listOf(one) }) && lookSaid(one) !== lookSaid(p)) items = [one, { ...p, runs: [] }]
    if (this.tracking) items = items.map((b) => (b.t === 'p' && !b.runs.length && this.leadsTo(b.sid, p) ? this.lineLike(p) : b))
    const tables = items.some((b) => b.t === 'tbl')
    // (tables are written without comparing the paragraphs, which is what marks inserted text: it is marked here)
    const clean = this.cleaner(clip, tables)
    // pasted runs join the comment threads covering both sides of the paste, beside those they bring
    const around = marksAt(p.runs as RRun[], o)
    const joined = (q: Paragraph) => clean(q).map((r) => (around ? { ...r, cm: [...new Set([...(r.cm ?? []), ...around])] } : r))
    const adopt = this.adopter(clip)
    const closed = items.slice(0, -1)
    const last = items[items.length - 1] as Paragraph
    const tail = joined(last) as RRun[]
    const at = (i: number, offset: number) => {
      const pos = { pa: shiftPa(pa, i), o: offset }
      return { a: pos, f: pos }
    }
    const opts = { label: 'paste', want: true, keep: [o, plen(right)] as [number, number] }
    if (!closed.length) {
      const runs = normalize([...left, ...tail, ...right])
      // (a whole paragraph put into an empty one looks as it did; an item stays one of its list, see `takesKind`)
      const next = clip.whole && !plen(p.runs as RRun[]) && !p.pb && this.takesKind(sel, { list: listOf(last) }) ? { ...adopt(last, runs as Inline[]), orig: this.origOf(p), end: p.end } : this.withRuns(p, runs)
      this.replace([pa], [next], at(0, o + plen(tail)), opts)
      return
    }
    // (the page break before a part of a paragraph too, and with tables the mark of each)
    const mark = this.tracking && !this.client.info?.imported ? this.mark() : undefined
    const put = (q: Paragraph): Paragraph => (mark ? { ...q, ...(tables ? { end: mark } : {}), ...(q.br ? { br: { ...q.br, tc: mark } } : {}) } : q)
    const mid = closed.map((b) => (b.t === 'tbl' ? this.broughtTable(b, clip, clean, adopt) : put(adopt(b as Paragraph, joined(b as Paragraph)))))
    const lead = closed[0]
    const c = this.container(pa)!
    /** `p` stays the paragraph the text before the caret is in, as at an Enter (suggested, also with another look: see `onLine`) */
    const stays = (c.list[c.at - 1] as Paragraph | undefined)?.pid === p.pid || (plen(left) > 0 && (this.tracking || lead.t !== 'p' || alikeLook(lead, p)))
    let out: Block[]
    let to: { i: number; o: number }
    if (stays) {
      const first = lead.t === 'p' ? [...left, ...(mid[0] as Paragraph).runs] : left
      const cut = this.split(p, first as RRun[], normalize([...tail, ...right]), false)
      const halves = tables && this.afterBreak(pa) ? cut : this.carryOver([pa], p, o, ...cut)
      this.movesText([p], halves.map((x) => [x.pid!, linesOf([x])]), o)
      const [a, b] = tables ? this.parted(halves[0], halves[1]) : halves
      out = [a, ...mid.slice(lead.t === 'p' ? 1 : 0), b]
      to = { i: out.length - 1, o: plen(tail) }
    } else {
      const head = mid[0]
      if (head.t === 'p' && plen(left)) mid[0] = { ...head, runs: normalize([...left, ...(head.runs as RRun[])]) as Inline[], orig: this.origOf(p), caret: undefined }
      // (pasted over paragraphs selected whole, up to the start of the next one: that one is there already.
      // Suggested, they stay, an empty one too)
      const over = following !== undefined && !this.tracking && !tail.length && !left.length && !right.length && !!this.para(shiftPa(pa, 1))
      const rest: Paragraph = { ...this.withRuns(p, normalize([...tail, ...right])), ...(plen(left) ? { orig: [] } : {}) }
      out = over ? mid : [...mid, rest]
      if (tables && !over) this.movesText([p], [...(head.t === 'p' && plen(left) ? [mid[0] as Paragraph] : []), rest].map((x) => [x.pid!, linesOf([x])]), o)
      to = over ? { i: out.length, o: 0 } : { i: out.length - 1, o: plen(tail) }
    }
    // (the text joined to the paragraph pasted into looks as that one's style says, as in Word and as without a table)
    if (tables) this.asTracked(() => this.replaceBlocks(c.at, 1, out, at(to.i, to.o), true, true))
    else this.replace([pa], out as Paragraph[], at(to.i, to.o), opts)
  }

  /** a new empty paragraph that looks as `p` (but begins no page where `p` does) */
  private lineLike(p: Paragraph): Paragraph {
    const { caret: _, ...look } = { ...p, pid: undefined, from: p.from ?? p.pid, orig: [], bm: undefined, bmAt: undefined, br: undefined, end: undefined }
    return { ...look, pb: undefined, pd: p.pb ? { ...look.pd, pageBreak: false } : look.pd, runs: [] }
  }

  /**
   * The runs of a paragraph of `clip` as they go into the document now: what it can have once only and has, the comments
   * it has elsewhere and, of a copy, the marks of tracked changes are left out. `marked`: text is marked as inserted here
   * (`replace` does that for text, not for objects).
   */
  private cleaner(clip: Clip, marked: boolean) {
    const has = held(this.st.blocks)
    // (moved while changes are tracked: what moves is still where it was)
    if (clip.moved && this.tracking) for (const [key, n] of held(clip.blocks)) has.set(key, (has.get(key) ?? 0) - n)
    const brought = new Set<string>()
    const marks = this.client.info?.imported === 'markdown'
    const mark = this.tracking ? this.mark() : undefined
    const asWas = clip.cut && !this.tracking
    // (a copied field is another field: by its number its result would count as shown already, beside the one copied)
    const fields = new Map<number, number>()
    const field = (n: number) => fields.get(n) ?? (fields.set(n, -this.nextPid++), fields.get(n)!)
    // (a copy of text read from Markdown gets marks of its own: beside the one it was copied from, it is a second one)
    const paste = Math.random().toString(36).slice(2, 8)
    // (not of a title that came with a paste: it says itself what it is)
    const again = (mk: string) => mk.split(' ').map((id) => (titleMarks(id).length ? id : `${id.split('~', 1)[0]}~${paste}`)).join(' ')
    const there = (key: string) => (has.get(key) ?? 0) > 0 || brought.has(key)
    return (p: Paragraph): Inline[] => {
      let runs = p.runs as RRun[]
      // (a mark of a note's own goes with its reference)
      for (const m of this.noteMarks(p).reverse()) {
        const ref = runAt(p.runs as RRun[], m.at + 1) as Inline | undefined
        const key = ref && onceKey(ref, marks)
        if (key && there(key)) runs = [...splitRuns(runs, m.at)[0], ...splitRuns(runs, m.end)[1]]
      }
      return (runs as Inline[]).flatMap((r): Inline[] => {
        if ((p.ro && r.t !== 'text') || (r.tc?.k === 'del' && !asWas)) return []
        const key = onceKey(r, marks)
        if (key) {
          if (there(key)) return []
          brought.add(key)
        }
        const out = { ...r }
        const cm = r.cm?.filter((id) => !((has.get(`cm:${id}`) ?? 0) > 0))
        if (cm?.length) out.cm = cm
        else delete out.cm
        if (!asWas) delete out.tc
        // a moved text cut and put elsewhere is no part of its move any more, as the saved file cannot say it is
        // (its range stays behind): a plain insertion here, and what stays of the move a plain deletion or insertion
        else if (out.tc) out.tc = unmoved(out.tc)
        if (mark && (out.t !== 'text' || marked)) out.tc = mark
        if (out.t === 'text' && out.mk && !asWas) out.mk = again(out.mk)
        if (out.t === 'text' && out.fn !== undefined) out.fn = field(out.fn)
        // (the room a mark took for the numbers of the pages it stood among)
        if (out.t === 'text' || out.t === 'ref') delete out.hold
        return [out]
      })
    }
  }

  /** a paragraph of `clip` as one of the document: with what it had, written as the paragraph of the file it was made from */
  private adopter(clip: Clip) {
    const pids = new Map<number, number>()
    const claimed = new Set<number>()
    for (const b of this.st.blocks) if (b.t === 'p') for (const c of b.orig ?? []) claimed.add(carriedPid(c)!)
    // (where the paragraphs are now, read once: asked of each in turn, a long paste takes its square)
    const there = clip.cut ? this.places() : undefined
    return (q: Paragraph, runs: Inline[]): Paragraph => {
      // (the parts a page break cuts a paragraph into stay one)
      const part = q.pid !== undefined && pids.has(q.pid)
      const pid = part ? pids.get(q.pid!)! : this.nextPid++
      if (q.pid !== undefined) pids.set(q.pid, pid)
      // (cut whole and not put anywhere yet: its bookmarks go with it)
      const moves = clip.cut && !part && q.pid !== undefined && !claimed.has(q.pid!) && !there!.has(q.pid!)
      return {
        ...q, runs, pid, from: q.from ?? q.pid, orig: moves ? this.origOf(q) : [], edited: true, ver: 0, end: undefined, holds: undefined, ro: undefined,
        ...(part ? {} : { pb: false, br: undefined }), ...(moves ? {} : { bm: undefined, bmAt: undefined }), caret: runs.length ? undefined : q.caret,
      }
    }
  }

  /**
   * A table of `clip` as one of the document. One of the file that was cut and is nowhere now is that table again, as
   * after an undo; any other is new, its cells with the fill and the lines they showed.
   */
  private broughtTable(t: Table, clip: Clip, clean: (p: Paragraph) => Inline[], adopt: (q: Paragraph, runs: Inline[]) => Paragraph): Table {
    const moves = clip.cut && t.item !== undefined && !this.st.blocks.some((x) => x.t === 'tbl' && x.item === t.item)
    const rows = t.rows.map((row) => ({
      ...row,
      ...(moves ? {} : { src: undefined, made: true }),
      cells: row.cells.map((c) => ({
        ...c,
        ...(moves ? {} : { src: undefined, own: { borders: c.borders }, made: true, set: { shd: true, borders: true, vAlign: true } }),
        // (a new cell is written without the tables in it: they are their text, as in a paste into a cell)
        blocks: (moves ? c.blocks : textBlocks(c.blocks)).map((b) => (b.t === 'p' ? adopt(b, clean(b)) : b)),
      })),
    }))
    // (a new table is written left to right and in the flow: shown as it will be saved)
    return { ...this.puts({ ...t, rows }), tid: this.nextPid++, ...(moves ? {} : { item: undefined, look: undefined, bidi: undefined, fl: undefined }) }
  }

  /**
   * The first paragraph of the cell that cells pasted at `sel` go into from: the first one selected. Undefined: they
   * cannot take the place of cells (not all in one table, or it holds text that is read only)
   */
  private fillFrom(sel: Sel): number | undefined {
    const r = this.cellRange(sel)
    if (!r || r.t.rows.some((row) => row.cells.some((c) => c.blocks.some((b) => b.t === 'p' && (b.ro || b.pid === undefined))))) return undefined
    return cellsIn(r.t, r.rect)[0]?.cell.blocks.find((b): b is Paragraph => b.t === 'p')?.pid
  }

  /**
   * Cells pasted into a table: each in the cell at its place, from the one that holds `pid`. `flat` pastes them as text:
   * where the table would have too many columns, or a cell that they go into holds a table, which would go with its text.
   */
  private async pasteCells(pid: number, item: PastedPara, flat: () => Promise<void>, ready = false) {
    const caret = (): Sel | null => {
      const pa = this.locate(pid)[0]?.pa
      return pa === undefined ? null : { a: { pa, o: 0 }, f: { pa, o: 0 } }
    }
    /** the table with the cells in it; null: it cannot take them */
    const fill = (r: { t: Table; rect: CellRect }, blocks: (paras: PastedPara[]) => Block[], put: (cell: TableCell, blocks: Block[]) => TableCell) => {
      let holds = false
      const seeds = item.table!.map((row) => row.map((c) => ({ blocks: blocks(c.paras), colSpan: c.colSpan, rowSpan: c.rowSpan })))
      const filled = fillCells(r.t, r.rect.r0, r.rect.g0, seeds, (c) => this.cellPara(c), (cell, now) => {
        holds ||= cell.blocks.some((b) => b.t !== 'p')
        return holds ? cell.blocks : put(cell, now).blocks
      })
      return holds ? null : filled
    }
    const before = this.cellRange(caret())
    // (asked first: the paste as text takes the links and pictures itself)
    if (!before || !fill(before, () => [], (cell) => cell)) return flat()
    if (!ready) await this.resolvePasted(caret()!, [item])
    // (the links and pictures took a while: the table may stand elsewhere, or be gone)
    const at = caret()
    const now = at && this.cellRange(at)
    if (!now) return
    const lines = (paras: PastedPara[]): Block[] => {
      const out = paras.filter((q) => !q.table).map((q): Paragraph => ({ t: 'p', ps: {}, runs: q.runs }))
      return out.every(blankPara) ? [] : out
    }
    const mark = this.tracking ? this.mark() : undefined
    const text = this.cellText(now.bi, mark)
    const filled = fill(now, lines, text.put)
    if (!filled) return flat()
    const [ri, ci] = filled.at
    const put = (next: Table, sel: Sel | null) => this.asTracked(() => this.replaceBlocks(now.bi, 1, [{ ...next, tid: now.t.tid ?? this.nextPid++ }], sel))
    const end = ({ blocks }: TableCell): Sel => {
      const at = { pa: `${now.bi}.${ri}.${ci}.${blocks.length - 1}`, o: plen((blocks[blocks.length - 1] as Paragraph).runs as RRun[]) }
      return { a: at, f: at }
    }
    const last = this.history[this.history.length - 1]
    this.together(() => {
      if (text.more || filled.t.rows.length > now.t.rows.length || gridOf(filled.t).nCols > gridOf(now.t).nCols)
        put(mark ? grownBy(now.t, filled.t, mark) : filled.t, end(filled.t.rows[ri].cells[ci]))
      text.write()
    })
    const sel = end(this.tableAt(now.bi)!.rows[ri].cells[ci])
    const done = this.history[this.history.length - 1]
    // (nothing, over what is deleted already)
    if (done !== last) done.selAfter = sel
    this.pendingSel = sel
    this.emitState(sel)
  }

  /** links the document takes and pictures it stores, for every run of the pasted paragraphs (cells too) */
  private async resolvePasted(sel: Sel, items: PastedPara[]) {
    const links = new Map<string, string | undefined>()
    /** each paragraph, and the width its pictures may have: in a cell of a pasted table, the cell's (see `tableFromRows`) */
    const all: [PastedPara, number][] = []
    const collect = (ps: PastedPara[], room: number) =>
      ps.forEach((p) => {
        all.push([p, room])
        if (!p.table) return
        const cols = shareWidth(columnsIn(p.table), room, p.cols)
        placedCells(p.table, (c, g) => collect(c.paras, Math.max(1, cols.slice(g, g + c.colSpan).reduce((a, b) => a + b, 0) - 10.8)))
      })
    collect(items, this.roomAt(ordered(this, sel)[0].pa))
    // (a copy of text read from Markdown gets marks of its own: beside the one it was copied from, it is a second one)
    const paste = Math.random().toString(36).slice(2, 8)
    // (a tracked paste: its text is marked by what compares the paragraphs, which marks no picture)
    const inserted = this.tracking ? { tc: this.mark() } : {}
    // (a title goes along as it is: but not beside the mark it is the title of, which says it in this file)
    const titles = this.client.info?.titles
    const again = (mk: string) => {
      const ids = mk.split(' ')
      const said = titles ? ids.map((id) => titles[id.split('~', 1)[0]]) : []
      return ids.filter((id) => !said.includes(id)).map((id) => (titleMarks(id).length ? id : `${id.split('~', 1)[0]}~${paste}`)).join(' ')
    }
    for (const [p, room] of all) {
      for (const r of p.runs) if (r.t === 'text' && r.mk) r.mk = again(r.mk)
      const runs: Inline[] = []
      for (const r of p.runs) {
        if (r.t === 'text' && r.href) {
          if (!links.has(r.href)) links.set(r.href, await this.client.call('docx.link', r.href).catch(() => undefined))
          // a link the document does not take is pasted as its text
          const lk = links.get(r.href)
          runs.push(lk ? { ...r, lk } : { ...r, href: undefined })
        } else if (r.t === 'img' && r.away !== undefined) {
          const to = r.href ?? webAddress(r.away)
          const lk = to ? (links.get(to) ?? (await this.client.call('docx.link', to).catch(() => undefined))) : undefined
          if (to) links.set(to, lk)
          // (only a Markdown file can name a picture by its address: elsewhere it is its words)
          if (this.client.info?.imported !== 'markdown') runs.push({ t: 'text', text: awayWords({ alt: r.alt, away: r.away }), s: lk ? { ...LINK_LOOK } : {}, ...(lk ? { href: to, lk } : {}) })
          else {
            const { href, mk, ...rest } = r
            runs.push({ ...rest, ...(mk ? { mk: again(mk) } : {}), ...(lk ? { lk, ...(href ? { href } : {}) } : {}) })
          }
        } else if (r.t === 'img') {
          const blob = dataBlob(r.target)
          const refused: string[] = []
          const added = blob && (await this.addPicture(blob, refused))
          if (refused.length) this.refusedPictures(refused)
          if (!added) continue
          const dims = r.w && r.h ? { w: r.w / 0.75, h: r.h / 0.75 } : added.dims
          runs.push({ ...r, target: added.path, rid: added.rid, ...this.fitted(dims, sel.a.pa, room), ...inserted })
        } else runs.push(r)
      }
      p.runs = runs
    }
  }

  /** `ours`: copied in another document of ours */
  private async pasteItems(sel: Sel, items: PastedPara[], ours = false) {
    await this.resolvePasted(sel, items)
    // (a heading stays one: a document without the style gets it, as from the style menu)
    const [from, to] = ordered(this, sel)
    const whole = !from.o && (to.o === plen((this.para(to.pa)?.runs ?? []) as RRun[]) || (!to.o && to.pa !== from.pa))
    if (!this.tracksOnly && (items.length > 1 || (whole && this.takesKind(sel, items[0])))) {
      const same = this.keepsLook(sel, items.length)
      for (const n of new Set(items.map((p, i) => (same(i) ? undefined : p.heading)))) if (n && !this.headingId(n)) await this.canonId(`h${n}` as CanonStyle).catch(() => undefined)
    }
    this.together(() => this.putItems(sel, items, ours))
  }

  /**
   * Whether the last of `items`, a heading, an item or one aligned otherwise, gets a paragraph of its own, as in Word:
   * suggested, its look goes with it when it is rejected. The paragraph pasted into, whose mark stays, would keep it.
   */
  private ownLine(sel: Sel, items: PastedPara[]): boolean {
    const last = items[items.length - 1]
    if (!this.tracking || this.tracksOnly) return false
    const at = this.para(ordered(this, sel)[0].pa)!
    const empty = !plen(at.runs as RRun[])
    // (a line of ours says its alignment and its indent itself)
    const { align, own: said } = last
    const placed = (!!align && this.aligned(at, align) !== at) || (!!said && (said.indL !== undefined || (said.align ?? undefined) !== at.ps.align))
    const style = this.styleOf(last)
    const own = !!last.list || !!this.headingOf(last) || (empty && (placed || (!!style && style !== at.sid)))
    return own && (items.length > 1 || (empty && this.takesKind(sel, last)))
  }

  /**
   * Whether the suggested `p`, of which nothing is left, was put in before `b`, and is not the one an Enter made `b` from.
   * (That of an empty heading is as what its style says comes next: nothing else says which of two empty lines was there.)
   */
  private putBefore(p: Paragraph, b: Paragraph): boolean {
    return p.runs.length > 0 || !this.leadsTo(p.sid, b)
  }

  /**
   * Whether an Enter in a paragraph of the style `id` makes one of the style `p` has, and no other of its own. An empty
   * paragraph of it, suggested before `p`, would be taken for the one that was there (see `putBefore`), so a paste puts an
   * empty line that looks as `p` in its place.
   */
  private leadsTo(id: string | undefined, p: Paragraph): boolean {
    const next = this.styles.find((s) => s.id === id)?.next
    return !!next && next !== id && next === p.sid
  }

  /** what a paste at `sel` goes into */
  private groundAt(sel: Sel): Ground {
    const at = this.para(ordered(this, sel)[0].pa)!
    return { at, p: at, near: lookBeside(this, sel) }
  }

  private putItems(sel: Sel, items: PastedPara[], ours: boolean) {
    // (the links and pictures took a while: the paragraph may be gone)
    if (!this.para(ordered(this, sel)[0].pa)) return
    const { near } = this.groundAt(sel)
    const lists = this.pastedLists(sel, items)
    // (suggested over text from the start of a line: before what is struck out, as in Word. Behind it, the first line
    // pasted would give its look to the one struck out, which stays when all is rejected)
    if (this.tracking && !collapsed(sel) && items.length > 1 && !items.some((p) => p.table)) {
      // (the caret it leaves, as the line the selection began in may be gone: one the author put in goes as a whole)
      const at = takeOut(this, typedOver(this, sel).sel)
      if (at) sel = { a: at, f: at }
    }
    if (this.ownLine(sel, items)) items = [...items, { runs: [], rest: true }]
    // a table needs the paragraph split where it goes: the selection is deleted first
    let tail: number | undefined
    if (items.some((p) => p.table) && !collapsed(sel)) {
      const [s, e] = ordered(this, sel)
      const ends = !!items[items.length - 1].table
      // (from the middle of a paragraph too: text would join the two, a table stands between them)
      const over = typedOver(this, ends ? { a: { pa: s.pa, o: 0 }, f: e } : sel)
      // (nothing of the last paragraph was selected: it stays as it is, behind the table or the text after it. While
      // suggesting the paragraphs stay anyway: their ends are marked as deleted too)
      const apart = over.next !== undefined && !(ends && this.tracking)
      if (apart && ends) tail = this.para(over.next!)?.pid
      opDelete(this, apart ? { a: s, f: over.sel.f } : sel)
      sel = { a: s, f: s }
    }
    let at = sel
    // (what is left there once the selection is deleted, and the look of what that began with)
    const ground: Ground = { ...this.groundAt(sel), near, ours }
    for (let i = 0; i < items.length; ) {
      if (items[i].table) {
        const caret = this.pasteTable(at, items[i].table!, { cols: items[i].cols, ground, behind: i > 0, tail: i === items.length - 1 ? tail : undefined, lists })
        if (caret) at = caret
        i++
        continue
      }
      let j = i
      while (j < items.length && !items[j].table) j++
      this.pasteParas(at, items.slice(i, j), { ground, lists, behind: i > 0 })
      at = this.pendingSel ?? at
      i = j
    }
  }

  /**
   * The lists the numbered items of a paste go into, in the cells of its tables too, and `was`: that of the item it is
   * pasted into. Undefined: all go where a numbered item goes by itself.
   */
  private pastedLists(sel: Sel, items: PastedPara[]): PastedLists | undefined {
    if (this.tracksOnly) return undefined
    const cells = this.keepsCells()
    const paras = items.flatMap((p) => (p.table ? (cells ? p.table.flatMap((r) => r.flatMap((c) => c.paras.filter((q) => !q.table))) : []) : [p]))
    const at = this.para(ordered(this, sel)[0].pa)
    let id: (() => number) | undefined
    const of = listStarts(paras, listOf(at) === 'number' && items[0].list === 'number', cells, () => (id ??= this.listIds())())
    return of && { of, was: at?.pd?.restart }
  }

  /**
   * One paragraph pasted alone into the empty one at `sel`: whether that one becomes the list item or the heading it is.
   * Not an item (it stays one of its own list), nor a heading made an item; not a part a page break cuts a paragraph
   * into, as the rest of it would change along; nor where the text that was there stays, struck out.
   */
  private takesKind(sel: Sel, { list }: { list?: unknown }): boolean {
    const [{ pa }] = ordered(this, sel)
    const p = this.para(pa)
    const c = this.container(pa)
    if (!p || !c || listOf(p) || (list && (p.ps.outline ?? 9) < 9) || (this.tracking && !collapsed(sel)) || this.tracksOnly) return false
    // (a table cell of a Markdown file holds text only)
    if (c.cell && this.client.info?.imported === 'markdown') return false
    return !samePara(c.list[c.at - 1], p) && !samePara(c.list[c.at + 1], p)
  }

  /** the document's style for headings of that level */
  private headingId = (n: number) => this.styles.find((s) => s.canon === `h${n}` || s.name.toLowerCase() === `heading ${n}`)?.id

  /** the one a pasted heading gets, if the document has it */
  private headingOf = (p: PastedPara | undefined) => (p?.heading ? this.headingId(p.heading) : undefined)

  /** the style a pasted paragraph gets here: that of a heading; of another document of ours, the one of its name (see core/docx/own-para.ts) */
  private styleOf = (p: PastedPara) => this.headingOf(p) ?? (p.own?.style ? this.styles.find((s) => s.name === p.own!.style)?.id : undefined)

  /** the paragraph running the way the pasted text does in its page, and aligned as that is (a Markdown file has none of it to give) */
  private aligned(p: Paragraph, align: PastedPara['align'], bidi?: boolean): Paragraph {
    if (this.client.info?.imported === 'markdown') return p
    if (bidi !== undefined && bidi !== !!p.ps.bidi) {
      p = { ...p, pd: { ...p.pd, bidi }, ps: { ...p.ps, bidi } }
      // (at a side of the page, text that runs the other way begins at the other one. A side is said again also where it is
      // the one it was: a file says it as the start or the end of the line, which change sides)
      if (p.ps.align === 'left' || p.ps.align === 'right') align ??= bidi ? 'right' : 'left'
      if (align) return { ...p, pd: { ...p.pd, align }, ps: { ...p.ps, align } }
    }
    if (!align || align === (p.ps.align ?? (p.ps.bidi ? 'right' : 'left'))) return p
    return { ...p, pd: { ...p.pd, align }, ps: { ...p.ps, align } }
  }

  /**
   * Which of `n` pasted paragraphs become part of one that is there, and leave its look alone: none, but while changes
   * are tracked. Formatting is not tracked, so a paste that is rejected would leave the look of the paragraph that stays
   * (see `looksOn`): the one text of the paragraph pasted into is behind, else the first one. (Of several pasted into an
   * empty one, the last: the others come before it.)
   */
  private keepsLook(sel: Sel, n: number): (i: number) => boolean {
    if (!this.tracking) return () => false
    const [s] = ordered(this, sel)
    const behind = splitRuns((this.para(s.pa)?.runs ?? []) as RRun[], s.o)[1] as Inline[]
    const last = !collapsed(sel) || behind.some((r) => r.tc?.k !== 'ins') || (n > 1 && !s.o && !behind.length)
    return (i) => (i === 0 && !(last && !s.o && collapsed(sel))) || (i === n - 1 && last)
  }

  /**
   * Each paragraph is what it says itself, over what the one pasted into is (`ground`): nothing of the one before it, which
   * it is split from. `lists`: see `pastedLists`; `behind`: they come after a table of the same paste
   */
  private pasteParas(sel: Sel, paras: PastedPara[], { ground = this.groundAt(sel), lists, behind = false }: { ground?: Ground; lists?: PastedLists; behind?: boolean } = {}) {
    const at = this.para(ordered(this, sel)[0].pa)
    // (behind the table is what was split off the item before it: that is not the list this one is in)
    const lone = !!lists && behind && paras.length === 1 && !!paras[0].list && !!listOf(at)
    // (in a line that has text, one is text of it: see `opInsertRuns`)
    const alone = paras.length === 1 && (lone || (this.takesKind(sel, paras[0]) && !plen((planAt(this, sel)?.paras[0].runs ?? []) as RRun[])))
    const same = this.keepsLook(sel, paras.length)
    // (tracked changes only: the paragraphs are as the one pasted into, whose look is not changed)
    const asText = (paras.length === 1 && !alone) || this.tracksOnly
    const last = paras.length - 1
    // (suggested, behind text that is there: it is of that line, which would be a heading or an item still once rejected)
    const onLine = this.tracking && !behind && last > 0 && ordered(this, sel)[0].o > 0
    const styles = paras.map((p, i) => {
      if (asText || (!i && onLine)) return undefined
      const id = this.styleOf(p)
      return this.tracking && !p.runs.length && this.leadsTo(id, ground.at) ? undefined : id
    })
    const dressed = new Map<RRun, RRun>()
    const props = paras.map((p, i) => {
      const style = styles[i]
      // (after a heading comes the style it says follows, as at an Enter; the last one is what the text behind the caret is in)
      if (!this.tracksOnly && i && i < last) this.follows(ground, styles[i - 1] ?? ground.p.sid)
      // (a line of ours put alone among other text is some of it)
      if (!style) for (const r of p.runs as RRun[]) dressed.set(r, this.dressed(r as Inline, asText && !behind ? { ...ground, ours: false } : ground) as RRun)
      if (asText) return undefined
      const { p: base, near, listed } = ground
      if (p.list) ground.listed = true
      if (!i && onLine) return undefined
      if (p.rest) return (q: Paragraph) => ({ ...onGround(q, ground.at), caret: undefined, edited: true })
      // (suggested, the one that was there, whose mark stays: nothing of its look changes, or it would once it is rejected)
      if (i && same(i)) return (q: Paragraph) => ({ ...onGround(q, ground.at), caret: undefined, edited: true })
      const { own } = p
      // a further paragraph of a list item stands where the item's text does (half an inch a level, as the lists made here)
      const under = p.under ? 36 * (Math.min(8, p.under.level ?? 0) + 1) : undefined
      // (what our own copy says of it is said below)
      const bidi = same(i) || p.bidi === !!((!i && at) || base).ps.bidi ? undefined : p.bidi
      const align = own || same(i) ? undefined : p.align
      const says = !!style || !!p.list || !!own || under !== undefined
      if (!i && !says && !align && bidi === undefined && !(listed && listOf(at))) return undefined
      // (an empty line that ends what is pasted over paragraphs selected whole is the paragraph after them: nothing is
      // made of it, or it would stand there as one more)
      if (i === last && !p.runs.length && !p.list && !this.headingOf(p) && under === undefined && typedOver(this, sel).next !== undefined) return undefined
      return (q: Paragraph) => {
        if (i) q = { ...onGround(q, base, listed), caret: q.runs.length || style ? undefined : lookOnly(near) }
        q = this.aligned(q, align, bidi)
        const pd: ParaDirty = style ? restyled(q, style) : { ...q.pd }
        // (a heading after a heading is not the second half of it: its style says whether it starts a page)
        if (style && i > 0) pd.pageBreak = null
        if (p.list) {
          pd.list = p.list
          if (p.level) pd.ilvl = p.level
          else delete pd.ilvl
        } else if (under !== undefined || (listed && listOf(q))) pd.list = 'none'
        if (lists && pd.list) inList(pd, p.list === 'number' ? (lists.of.get(p) ?? lists.was) : undefined)
        // (an indent is at the start of its paragraph: in one of the other direction it would change sides)
        const indL = under ?? (own?.indL !== undefined && !p.list && !!own.rtl === !!(bidi ?? base.ps.bidi) ? own.indL : undefined)
        if (indL !== undefined) pd.indL = indL
        if (own) pd.align = own.align ?? null
        // (the mark at the end of the last one is that of the paragraph pasted into; that of a heading and an item, whose
        // number looks like it, is its own; that of the paragraph which stays when the changes are rejected is as it was)
        // (one not saved yet stays with it)
        if (same(i)) {
          const was = ground.at.pd?.mark
          if (was) pd.mark = was
          else delete pd.mark
        }
        else if (style) pd.mark = { bare: true }
        else if ((p.list || i < last) && i + (p.list ? 1 : 0) > 0 && this.keepsCells()) markedLike(pd, near)
        return { ...q, pd, ...(indL === undefined ? {} : { ps: { ...q.ps, indL } }), sid: style ?? q.sid, edited: true }
      }
    })
    // (what the paragraph's style and the document's defaults give the text is not in the HTML: the conversion says it)
    opInsertRuns(this, sel, paras.map((p) => p.runs as RRun[]), { label: 'paste', want: true, dress: (r) => dressed.get(r) ?? r, ...(lone ? { lone } : {}) }, props as unknown as ((p: RichParaLike) => RichParaLike)[])
  }

  /** what is pasted after a paragraph of the style `id` has the style that one says comes next, where it says one */
  private follows(ground: Ground, id: string | undefined) {
    const next = id && this.styles.find((s) => s.id === id)?.next
    if (!next || next === id || next === ground.p.sid) return
    // (as the style says: what was set on the text of the heading is the heading's)
    ground.p = { ...ground.p, pd: { ...restyled(ground.p, next), mark: { bare: true } }, sid: next, markSz: undefined, markFont: undefined }
    ground.near = undefined
  }

  /**
   * A run of a paste as it goes into the document. What it does not say of its look is that of the text beside it, as if
   * it was typed there: not that of the paragraph mark, which text of no run of the file is written with. Text with a
   * size or a font of its own (as a browser copies it) is plain in what it does not say, and so is that of a document of ours.
   */
  private dressed(r: Inline, { near, ours }: Ground): Inline {
    if (r.t !== 'text' || !this.keepsCells()) return r
    const { s, d } = r as { s: RunStyle; d?: RunSet }
    if (ours || d?.sz || d?.font) return { ...r, d: { clear: true, ...d } }
    if (near?.t !== 'text') return r
    const { s: s0, d: d0, src } = near as Inline & { t: 'text' }
    const said = Object.fromEntries(Object.entries(s).filter(([, v]) => v !== undefined)) as RunStyle
    return { ...r, s: { ...s0, ...said }, ...(d0 || d ? { d: { ...d0, ...d } } : {}), ...(src ? { src } : {}) } as Inline
  }

  /**
   * Whether the save writes what a table pasted has beside its text: the fill of its cells, their alignment, lists and
   * headings, the widths of its columns. That of a Markdown or HTML file does not: the table is not shown with them.
   */
  private keepsCells(): boolean {
    const as = this.client.info?.imported
    return !as || !SAVES_SOURCE.has(as)
  }

  /**
   * A table in place of the paragraph at the caret (split there); the caret after it, or null when nothing was pasted.
   * `behind`: something of the same paste stands before it; `tail`: the paragraph that comes after the table, where it is
   * the next one: none is split off for that.
   */
  private pasteTable(sel: Sel, rows: PastedCell[][], { cols, ground = this.groundAt(sel), behind = false, tail, lists }: { cols?: PastedPara['cols']; ground?: Ground; behind?: boolean; tail?: number; lists?: PastedLists } = {}): Sel | null {
    const [s] = ordered(this, sel)
    const bi = Number(s.pa)
    const p = this.para(s.pa)
    if (!rows.length || s.pa.includes('.') || !p || p.pid === undefined) return null
    const after = this.st.blocks[bi + 1]
    const onto = tail !== undefined && after?.t === 'p' && after.pid === tail ? after : undefined
    const mk = () => this.emptyPara(onto ?? p)
    const kept = this.keepsCells()
    const cellBlocks = (paras: PastedPara[]): Block[] =>
      paras
        .filter((q) => !q.table)
        .map((q) => {
          const e = mk()
          // (which way the text of a cell runs an HTML file says)
          if (!kept) return this.aligned({ ...e, runs: q.runs, edited: true }, undefined, q.bidi)
          const h = this.headingOf(q)
          const pd: ParaDirty = h ? { ...e.pd, style: h, list: undefined, mark: { bare: true } } : { ...e.pd }
          if (q.list) Object.assign(pd, { list: q.list, ...(q.level ? { ilvl: Math.min(8, q.level) } : {}) })
          if (!h) markedLike(pd, ground.near)
          if (lists && q.list) inList(pd, lists.of.get(q))
          return this.aligned({ ...e, runs: h ? q.runs : q.runs.map((r) => this.dressed(r, ground)), pd, ...(h ? { sid: h } : {}), edited: true }, q.align, q.bidi)
        })
    const t: Table = { ...this.puts(tableFromRows(rows.map((r) => r.map((c) => ({ blocks: cellBlocks(c.paras), colSpan: c.colSpan, rowSpan: c.rowSpan, fill: !kept || c.fill === '#ffffff' ? undefined : c.fill }))), this.widthAt(bi), mk, cols)), tid: this.nextPid++ }
    // (a field is not cut by what goes between the two halves)
    const o = outOfInstruction(p.runs as RRun[], s.o, true)
    const [l, r] = splitRuns(p.runs as RRun[], o)
    if (onto && !plen(r)) {
      // (the paragraph emptied for it goes; between two tables it stays, or they would be one)
      const gone = this.isEmptyPara(bi) && this.st.blocks[bi - 1]?.t !== 'tbl'
      const pa = String(gone ? bi + 1 : bi + 2)
      const to = { a: { pa, o: 0 }, f: { pa, o: 0 } }
      this.asTracked(() => this.replaceBlocks(gone ? bi : bi + 1, gone ? 1 : 0, [t], to))
      return to
    }
    let next: Block[]
    let caret: string
    if (!plen(l) && this.prevParaPid(bi) !== undefined && !(this.st.blocks[bi - 1] && sameBlock(this.st.blocks[bi - 1], p))) {
      // the caret was at the start of the paragraph (not of a part after a page break): the table goes before it
      next = [t, p]
      caret = String(bi + 1)
    } else {
      const cut = this.split(p, l, r, false)
      const [a, b] = this.afterBreak(String(bi)) ? cut : this.carryOver([String(bi)], p, o, ...cut)
      this.movesText([p], [a, b].map((x) => [x.pid!, linesOf([x])]), o)
      const [before, rest] = this.parted(a, b)
      // (behind what was pasted before the table is not one more of it: the text behind the caret is as it was)
      next = [before, t, !behind ? rest : plen(r) ? onGround(rest, ground.at) : { ...onGround(rest, ground.p, ground.listed), caret: lookOnly(ground.near) }]
      caret = String(bi + 2)
    }
    const to = { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } }
    this.asTracked(() => this.replaceBlocks(bi, 1, next, to))
    return to
  }

  // ---------------------------------------------------------------- styles

  /** applies a built-in style (Title, Heading 1…), creating it in the document when missing */
  async applyCanon(kind: CanonStyle) {
    const sel = this.input.sel()
    if (!sel || this.untracked()) return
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
  styled(res: { styles: StyleInfo[]; marks?: Record<string, string>; looks?: Record<string, StyleText>; changed?: string[]; headers?: HeaderFooters }) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.styles = res.styles
    if (res.marks) this.marks = res.marks
    if (res.looks) this.looks = res.looks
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
  onPage?: (page: PageSetup, sects?: SectSetups) => void
  /** the page setup as last changed in this session (undefined: as in the file) */
  pageNow?: PageSetup
  /** the section breaks as a save would write them now (undefined: as in the file) */
  sectsNow?: SectSetups

  paged(res: PageSetResult) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.pageNow = res.page
    this.sectsNow = res.sects
    this.onPage?.(res.page, res.sects)
    this.onDirty?.()
  }

  /** Changes the page setup of the whole document (size, orientation, margins, columns); undoable. */
  async setPage(set: PageSet): Promise<PageSetResult | undefined> {
    if (!Object.keys(set).length || this.untracked()) return
    const res = await this.client.call('docx.page', set)
    if (!res) return
    this.paged(res)
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    this.lastCommand.edited()
    this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'page', t: Date.now(), page: { undo: res.undo, redo: set } })
    this.future = []
    this.emitState(this.input.sel() ?? sel)
    return res
  }

  // ---------------------------------------------------------------- tracked changes

  /** edits are recorded as tracked changes ("suggesting") */
  tracking = false
  /** the document takes tracked changes only: a command that makes a change which is none does nothing */
  tracksOnly = false
  /** the blocks being replaced hold tracked changes and nothing else: see `asTracked` */
  private asMarked = false

  /** whether an untracked change is refused; said where so */
  private untracked(): boolean {
    if (this.tracksOnly) this.onRefused?.('untracked')
    return this.tracksOnly
  }

  /** whether a look given to `runs` is refused: where only tracked changes are taken, text that was there keeps its own */
  private onOthers(runs: RRun[]): boolean {
    return this.tracksOnly && runs.some((r) => (r as Inline).tc?.k !== 'ins')
  }

  /** `fn` replaces whole blocks, by the same with what is another marked; or gives a look to text that is inserted */
  private asTracked<T>(fn: () => T): T {
    const was = this.asMarked
    this.asMarked = true
    try {
      return fn()
    } finally {
      this.asMarked = was
    }
  }

  /**
   * current edit / undo / redo tag for `onCommit`, used when re-recording ops replayed after a room-ordered reviewAll
   * (`of`: the step an undo or redo is of)
   */
  commitTag?: { kind: 'edit' | 'undo' | 'redo'; step: number; of?: number }
  private stepSeq = 0
  private noCoalesce = false

  /** runs a collaboration replay step with history recording enabled while bypassing tracked-only / re-tracking checks */
  replaying<T>(mode: 'same' | 'new' | 'undo' | 'redo', step: number | undefined, fn: () => T): T {
    if (mode === 'undo' || mode === 'redo') {
      const res = fn()
      const [from, to] = mode === 'undo' ? [this.history, this.future] : [this.future, this.history]
      const e = from[from.length - 1]
      // (an edit the review left nothing of was not recorded: what is on top then is not what was undone, the review maybe)
      if (e && (step === undefined || stepOf(e) === step)) to.push(from.pop()!)
      return res
    }
    const prevLen = this.history.length
    // (not where what came before of the step was left nothing of, and is not on top)
    const sameStep = mode === 'same' && prevLen > 0 && (step === undefined || stepOf(this.history[prevLen - 1]) === step)
    const prevNoCoalesce = this.noCoalesce
    this.noCoalesce = !sameStep
    try {
      const res = this.asTracked(fn)
      // multi-op edits from the same original step that did not coalesce into typing stay in one undo group
      if (sameStep && this.history.length > prevLen) {
        const added = this.history.splice(prevLen)
        const base = this.history[prevLen - 1]
        const group = [...(base.group ?? [base]), ...added]
        this.history[prevLen - 1] = { ...group[group.length - 1], group, selBefore: group[0].selBefore, step }
      } else if (this.history.length > prevLen) this.history[this.history.length - 1].step = step
      return res
    } finally {
      this.noCoalesce = prevNoCoalesce
    }
  }

  /** the name tracked changes made here are signed with */
  author: () => string = () => 'Me'

  /** the mark of a change made now: with the time of this clock too, which the copies of a room have to write alike */
  private mark(): TrackMark {
    const now = new Date()
    return { k: 'ins', author: this.author(), date: wallTime(now.getTime(), -now.getTimezoneOffset()), utc: isoOf(now.getTime()) }
  }
  onTracking?: (on: boolean) => void

  setTracking(on: boolean) {
    if (!on && this.untracked()) return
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

  /** how many tracked changes there are in what is edited here: runs of inserted / deleted text, marks, rows, cells (see `reviewAll` for the others) */
  changeCount(): number {
    const rows = this.st.blocks.reduce((n, b) => n + (b.t === 'tbl' ? b.rows.reduce((k, r) => k + rowChanges(r).length, 0) : 0), 0)
    const moves = new Set<string>()
    /** whether the change is a half of a move: counted with the other half, as one */
    const moved = (tc: TrackMark) => {
      const name = tc.mv ? this.moveOf(tc) : undefined
      if (name !== undefined) moves.add(name)
      return name !== undefined
    }
    const n = this.allParas().reduce((n, x) => n + changeSpans(x.p).filter((c) => !moved(c.tc)).length, rows)
    return n + moves.size
  }

  /**
   * Which tracked move each change of the file is a half of (`DocxMeta.moves`), once all of the document is read; until
   * then the other half of a move may not be there yet, and no move is reviewed
   */
  moves?: Record<string, string>
  /** the moves of which the file has text that the document does not show (in an equation, a ruby, a simple field) */
  private blindMoves = new Set<string>()
  /** whether the last review left a move alone because it could not take both its halves */
  moveHeld = false
  /**
   * In a room: sends a review of moves, or of all changes (`all`: the settle key, change ranges present when pressed, and
   * whether file-only changes exist), to be made in the room's order (see docx-moves.ts and docx-scope.ts); unset, it is
   * made at once. Resolves once it is made here.
   */
  shareReview?: (moves: string[], accept: boolean, sent: SentReview, all?: { key: string; scope: ReviewScope; rest?: boolean }) => Promise<unknown>
  /** takes back a review that was not sent to the room yet; false: it is on its way */
  takeReview?: (sent: SentReview) => boolean
  /** takes back an edit made while a review waits, by what its commits were told as; false: not possible any more */
  takeStep?: (step: number) => boolean
  /** the reviews asked for in the room and not made yet, first asked first; each has its place in `history` or `future` */
  private sent: SentReview[] = []
  /** a review waits for the room longer than a moment (the view tells; `all`: general reviewAll without moves) */
  onMoveWaits?: (all?: boolean) => void
  /** a move reviewed here was settled by someone else first (the view tells) */
  onMoveLost?: () => void
  /** the move of which a review is being made: see `Entry.move` */
  private settling?: string
  /** the moves reviewed in the room, and how: see `stayGone` */
  private gone = new Map<string, boolean>()
  /** while undo or redo puts back a step that is part of a review of a move */
  private unreviewing = false

  /**
   * What undo or redo of another step puts back was kept as the paragraphs were, with marks of a move that may have been
   * reviewed since (also in a paragraph this copy has joined to another meanwhile, of which it does not know that it was
   * changed). A move that is nowhere in the document any more stays reviewed: putting marks of it back would leave one
   * half of it pending.
   */
  private stayGone<T extends Block>(next: T[]): T[] {
    const back = new Set(next.flatMap((p) => (p.t === 'p' ? [...this.movedIn(p, false).keys()] : [])).filter((n) => this.gone.has(n)))
    if (!back.size) return next
    this.eachMark((tc) => {
      const name = tc.mv ? this.moveOf(tc) : undefined
      if (name !== undefined) back.delete(name)
      const around = tc.ins?.mv ? this.moveOf(tc.ins) : undefined
      if (around !== undefined) back.delete(around)
    })
    for (const name of back) {
      const accept = this.gone.get(name)!
      const verdict = moveVerdict(accept, this.moveOf, new Set([name]))
      next = next.map((p) => {
        if (p.t !== 'p') return p
        const end = p.end && verdict(p.end)
        if (!this.movedIn(p, false).has(name)) return p
        // (`edited`: a paragraph of the file without its marks is no longer as the file has it, and written as that it gets them back)
        return { ...p, runs: resolveRuns(p.runs, 0, plen(p.runs as RRun[]), accept, verdict), ...(p.end && end !== p.end ? { end: end ?? undefined } : {}), edited: true }
      })
    }
    return next
  }
  /** a move whose marks are put in the document again, its review undone here or by another, is one that waits for a review */
  private backAgain(next: readonly Block[]) {
    if (this.gone.size) for (const b of next) for (const p of b.t === 'p' ? [b] : b.t === 'tbl' ? parasIn(b) : []) for (const name of this.movedIn(p, false).keys()) this.gone.delete(name)
  }
  /** while a review is only tried, for the moves it would settle */
  private trying?: Set<string>
  private tryingRows?: Set<string>

  /** the name of the move a mark is of, when it is of one */
  readonly moveOf = (tc: TrackMark): string | undefined => this.moves?.[moveKey(tc.k, tc.id)]

  /** all of the document is read, as the file has it: what `meta` says of its moves can be gone by */
  movesRead(meta: { moves?: Record<string, string>; moveTexts?: string[] }) {
    this.moves = meta.moves ?? {}
    this.blindMoves.clear()
    if (!meta.moveTexts?.length) return
    const shown = new Set<string>()
    this.eachMark((tc) => {
      for (const m of [tc, tc.ins]) if (m?.mv) shown.add(moveKey(m.k, m.id))
    })
    for (const key of meta.moveTexts) if (!shown.has(key)) this.blindMoves.add(this.moves[key])
  }

  /**
   * Every tracked mark of the document, with whether a review can reach it: not in a paragraph the editor leaves as it
   * is, a text box or a table in a table
   */
  private eachMark(fn: (tc: TrackMark, reached: boolean) => void) {
    const reach = new Set(this.allParas().map((x) => x.p))
    const walk = (blocks: Block[]) => {
      for (const b of blocks) {
        if (b.t === 'tbl') b.rows.forEach((r) => r.cells.forEach((c) => walk(c.blocks)))
        if (b.t !== 'p') continue
        const here = reach.has(b)
        for (const tc of this.marksOfPara(b)) fn(tc, here)
        for (const r of b.runs) if (r.t === 'box') walk(r.blocks)
      }
    }
    walk(this.st.blocks)
  }

  private marksOfPara(p: Paragraph): TrackMark[] {
    return [p.br?.tc, p.end, ...p.runs.flatMap((r) => [r.tc, r.t === 'field' ? r.other : undefined])].filter((tc): tc is TrackMark => !!tc)
  }

  /** the moves that have both halves in the document now, and whether a part of one is out of reach */
  private liveMoves(): Map<string, { dirs: Set<string>; held: boolean }> {
    const out = new Map<string, { dirs: Set<string>; held: boolean }>()
    this.eachMark((tc, reached) => {
      for (const m of [tc, tc.ins]) {
        const name = m?.mv ? this.moveOf(m) : undefined
        if (name === undefined) continue
        let move = out.get(name)
        if (!move) out.set(name, (move = { dirs: new Set(), held: false }))
        move.dirs.add(m!.k)
        if (!reached) move.held = true
      }
    })
    // (a move with a half gone is reviewed as the plain deletion or insertion it is)
    for (const [name, move] of out) if (move.dirs.size < 2 && !this.blindMoves.has(name)) out.delete(name)
    return out
  }

  /**
   * How many tracked marks of each move `p` has that a review of it takes: its own, and, rejecting, those of text changed
   * inside it (accepting such a change says nothing of the move, rejecting one takes the text out with it)
   */
  private movedIn(p: Paragraph, accept: boolean): Map<string, number> {
    const out = new Map<string, number>()
    const add = (tc: TrackMark | undefined, size: number) => {
      for (const m of accept ? [tc] : [tc, tc?.ins]) {
        const name = m?.mv ? this.moveOf(m) : undefined
        if (name !== undefined) out.set(name, (out.get(name) ?? 0) + size)
      }
    }
    add(p.br?.tc, 1)
    add(p.end, 1)
    for (const r of p.runs) {
      add(r.tc, r.t === 'text' ? r.text.length : 1)
      if (r.t === 'field') add(r.other, 1)
    }
    return out
  }

  /** ranges and marks of every tracked change currently in the editable model, for hub-ordered Accept/Reject all */
  private collectScope(): ReviewScope {
    const isMove = (tc: TrackMark) => !!tc.mv && this.moveOf(tc) !== undefined
    const kindOf = (tc: TrackMark): ChangeKind => (tc.ins ? 'both' : tc.k)
    const weightOf = (tc: TrackMark): 2 | undefined => (!isMove(tc) && tc.ins && !isMove(tc.ins) ? 2 : undefined)
    let nextId = 0
    const paras: ReviewPara[] = []
    let prevPid: number | undefined
    let k = 0
    let from = 0
    for (const { pa, p } of this.allParas()) {
      if (p.pid === undefined) continue
      const text = runsText(p.runs as RRun[])
      if (p.pid === prevPid) k++
      else {
        k = 0
        from = 0
        prevPid = p.pid
      }
      const ranges: ReviewRange[] = []
      let o = 0
      let prevKey = ''
      for (const r of p.runs) {
        const n = r.t === 'text' ? r.text.length : 1
        const tc = r.tc
        const other = r.t === 'field' ? r.other : undefined
        const primary = tc ?? other
        if (primary && n > 0) {
          let mk: ChangeKind = kindOf(primary)
          if (tc && other && (other.ins || other.k !== tc.k)) mk = 'both'
          const mv = isMove(primary) ? (true as const) : undefined
          const w = tc && other && !isMove(tc) && !isMove(other) ? 2 : weightOf(primary)
          const sameKey = `${mk}\0${primary.author ?? ''}\0${mv ? (this.moveOf(primary) ?? '') : ''}\0${w ?? 1}`
          const last = ranges[ranges.length - 1]
          if (last && last.b === o && sameKey === prevKey) last.b = o + n
          else ranges.push({ a: o, b: o + n, k: mk, id: nextId++, ...(mv ? { mv } : {}), ...(w ? { w } : {}) })
          prevKey = sameKey
        } else {
          prevKey = ''
        }
        o += n
      }
      const end: ReviewMark | undefined = p.end
        ? { k: kindOf(p.end), id: nextId++, ...(isMove(p.end) ? { mv: true as const } : {}), ...(weightOf(p.end) ? { w: 2 as const } : {}) }
        : undefined
      const br: ReviewMark | undefined =
        p.br?.tc && this.breakAt(pa)
          ? { k: kindOf(p.br.tc), id: nextId++, ...(isMove(p.br.tc) ? { mv: true as const } : {}), ...(weightOf(p.br.tc) ? { w: 2 as const } : {}) }
          : undefined
      if (ranges.length || end || br) paras.push({ pid: p.pid, k, text, from, ranges, ...(end ? { end } : {}), ...(br ? { br } : {}) })
      from += text.length + 1
    }
    const cellPids = (c: TableCell) => c.blocks.filter((x): x is Paragraph => x.t === 'p' && x.pid !== undefined).map((p) => p.pid!)
    const rows: ReviewTableMark[] = []
    const cells: ReviewTableMark[] = []
    for (const b of this.st.blocks) {
      if (b.t !== 'tbl') continue
      for (const r of b.rows) {
        if (r.tc) {
          const pids = r.cells.flatMap(cellPids)
          if (pids.length) rows.push({ pids, k: kindOf(r.tc), id: nextId++, ...(weightOf(r.tc) ? { w: 2 as const } : {}) })
        }
        for (const c of r.cells) {
          if (c.tc) {
            const pids = cellPids(c)
            if (pids.length) cells.push({ pids, k: kindOf(c.tc), id: nextId++, ...(weightOf(c.tc) ? { w: 2 as const } : {}) })
          }
        }
      }
    }
    return { paras, ...(rows.length ? { rows } : {}), ...(cells.length ? { cells } : {}) }
  }

  /** count of non-move tracked marks currently in the editable model (matching `countChanges`, including nested `tc.ins`) */
  changesHere(): number {
    const isMove = (tc: TrackMark) => !!tc.mv && this.moveOf(tc) !== undefined
    const weight = (tc: TrackMark) => (isMove(tc) ? 0 : 1) + (tc.ins && !isMove(tc.ins) ? 1 : 0)
    let n = 0
    for (const b of this.st.blocks) {
      if (b.t !== 'tbl') continue
      for (const r of b.rows) for (const tc of rowChanges(r)) n += weight(tc)
    }
    for (const { p } of this.allParas()) {
      if (p.br?.tc) n += weight(p.br.tc)
      if (p.end) n += weight(p.end)
      let last = ''
      let lastIns = ''
      for (const r of p.runs) {
        const tc = r.tc ?? (r.t === 'field' ? r.other : undefined)
        if (!tc) {
          last = lastIns = ''
          continue
        }
        const key = isMove(tc) ? '' : `${tc.k}\0${tc.author ?? ''}`
        if (key && key !== last) n++
        last = key
        const ikey = tc.ins && !isMove(tc.ins) ? `${tc.ins.k}\0${tc.ins.author ?? ''}` : ''
        if (ikey && ikey !== lastIns) n++
        lastIns = ikey
      }
    }
    return n
  }

  /** builds fast lookup helpers for applying a `ReviewScope` over the current editable model */
  private makeScopeCtx(accept: boolean, scope: ReviewScope, decided?: Map<number, number>, settledMoves?: Set<string>) {
    const paras = new Map<string, ReviewPara>()
    for (const rp of scope.paras) paras.set(`${rp.pid}:${rp.k}`, rp)
    const partK = new Map<Paragraph, number>()
    let prevPid: number | undefined
    let pk = 0
    for (const { p } of this.allParas()) {
      pk = p.pid !== undefined && p.pid === prevPid ? pk + 1 : 0
      prevPid = p.pid
      partK.set(p, pk)
    }
    const rowMap = new Map<number, ReviewTableMark>()
    for (const m of scope.rows ?? []) for (const pid of m.pids) rowMap.set(pid, m)
    const cellMap = new Map<number, ReviewTableMark>()
    for (const m of scope.cells ?? []) for (const pid of m.pids) cellMap.set(pid, m)
    const cellMark = (c: TableCell): ReviewTableMark | undefined => {
      for (const b of c.blocks) if (b.t === 'p' && b.pid !== undefined && cellMap.has(b.pid)) return cellMap.get(b.pid)
      return undefined
    }
    const rowMark = (r: Table['rows'][number]): ReviewTableMark | undefined => {
      for (const c of r.cells) for (const b of c.blocks) if (b.t === 'p' && b.pid !== undefined && rowMap.has(b.pid)) return rowMap.get(b.pid)
      return undefined
    }
    const rpOf = (p: Paragraph): ReviewPara | undefined => (p.pid === undefined ? undefined : paras.get(`${p.pid}:${partK.get(p) ?? 0}`))
    const scopedV = (verdict: Verdict, k: ChangeKind): Verdict => {
      const kv = kindVerdict(accept, k)
      return (tc) => {
        const r = kv(tc)
        return r === tc || verdict(tc) === tc ? tc : r
      }
    }
    const noteMoves = (tc: TrackMark | undefined) => {
      if (!settledMoves || !tc) return
      for (const m of [tc, tc.ins]) {
        if (!m?.mv) continue
        const name = this.moveOf(m)
        if (name !== undefined) settledMoves.add(name)
      }
    }
    return { accept, scope, rpOf, rowMark, cellMark, scopedV, decided, noteMoves }
  }

  /**
   * Accepts (or rejects) the tracked changes in the selection — the change at the caret when nothing is selected —
   * or all of them. A tracked move is one change: one of its halves reviewed, or a part of one, both halves are, wherever
   * they stand; and neither is where one of them cannot be. One step to undo. Returns how many changes, a move as one.
   *
   * The other changes are made first. Then each move, paragraph by paragraph, as steps that do nothing else (see
   * `MoveStep`): in a room, a step can be left out without what it was made with.
   */
  review(accept: boolean, all = false, elsewhere = false, scope?: ReviewScope, decided?: Map<number, number>, settledMoves?: Set<string>): number {
    if (this.untracked()) return 0
    this.moveHeld = false
    const live = this.liveMoves()
    const plain = verdictOf(accept)
    /** whether the move is not to be reviewed: not all read, or with a part out of reach or of sight */
    const unreached = (name: string) => this.blindMoves.has(name) || !!live.get(name)?.held
    // (`elsewhere`: what is out of reach is decided in the file, see `reviewAll`: no half of a move stays behind)
    const barred = (name: string | undefined) => !elsewhere && (!this.moves || (name !== undefined && unreached(name)))
    /** the move a review of the mark would settle: its own, or, rejecting, that of the moved text it is a change in */
    const settles = (tc: TrackMark) => (tc.mv ? tc : !accept && tc.ins?.mv ? tc.ins : undefined)
    const held = (tc: TrackMark) => {
      const move = tc.mv ? tc : tc.ins?.mv ? tc.ins : undefined
      return !!move && barred(this.moveOf(move))
    }
    const moves = new Set<string>()
    const verdict: Verdict = (tc) => {
      if (held(tc)) {
        // (accepting a change inside moved text that cannot be reviewed says nothing of the move: it stays as well)
        this.moveHeld = true
        return tc
      }
      return plain(tc)
    }
    /** those with a half in a row or column that goes as a whole */
    const inRows = new Set<string>()
    // tried first: which moves does what is chosen settle
    if (live.size) {
      this.trying = new Set()
      this.tryingRows = inRows
      try {
        this.reviewSelected(accept, all, verdict, scope ? this.makeScopeCtx(accept, scope) : undefined)
        for (const name of this.trying) if (this.moves && live.has(name) && !barred(name)) moves.add(name)
      } finally {
        this.trying = this.tryingRows = undefined
      }
    }
    // (in a room a move waits for the hub, but one a row takes a half of: that half goes now, and the other with it; and
    // one with a half decided in the file, which the hub's order could not take: see `settleSent`)
    const waits = [...moves].filter((n) => this.shareReview && !inRows.has(n) && !unreached(n))
    const now = new Set([...moves].filter((n) => !waits.includes(n)))
    const rest: Verdict = (tc) => {
      const move = settles(tc)
      // (but the moved text of an insertion, chosen and rejected: the insertion is rejected with it)
      const inserted = !accept && !!tc.mv && !!tc.ins
      return move && !inserted && moves.has(this.moveOf(move) ?? '') ? tc : verdict(tc)
    }
    // (a move already asked for and not answered is not asked for again, and was told then)
    const ask = waits.filter((n) => !this.sent.some((x) => !x.undone && x.moves.includes(n)))
    let done = 0
    this.together(() => {
      done = this.reviewSelected(accept, all, rest, scope ? this.makeScopeCtx(accept, scope, decided, settledMoves) : undefined)
      if (!moves.size) return
      done += now.size + ask.length
      if (!now.size) return
      const keep = done > now.size + ask.length ? this.placeOfSel(this.pendingSel) : this.placeOfSel(this.input.sel())
      this.settleMoves(accept, now)
      for (const name of now) {
        if (this.shareReview) this.gone.set(name, accept)
        settledMoves?.add(name)
      }
      // (the caret stays at what was reviewed, not at the other half)
      const at = keep?.()
      if (!at) return
      this.history[this.history.length - 1].selAfter = at
      this.shown(at)
    })
    if (ask.length) this.sendReview(ask, accept, done > ask.length || now.size ? this.history[this.history.length - 1] : undefined)
    if (done) this.emitState(this.input.sel())
    return done
  }

  /** whether what asks for reviews now says itself that they wait */
  private saysWaits = false

  /** `rest`: the step of what else the command did; `redo`: it is asked for by redo */
  private sendReview(moves: string[], accept: boolean, rest?: Entry, redo?: boolean, all?: { key: string; scope: ReviewScope; rest?: boolean }, beforeMoves?: string[]): SentReview {
    if (!redo) this.future = []
    const waits: SentReview = { moves, accept, all: all?.key, below: [...this.future], redo, beforeMoves }
    this.sent.push(waits)
    const again: Entry['again'] = { moves: [...moves], accept, ...(all ? { all: all.key, rest: all.rest } : {}) }
    if (rest && this.history[this.history.length - 1] === rest) this.history[this.history.length - 1] = { ...rest, waits, again }
    else {
      const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
      this.history.push(waitsAt(waits, { selBefore: sel, selAfter: sel, at: ++this.tick, again }))
    }
    // (a command that says itself that moves wait, with what else it did, is not talked over)
    const slow = this.saysWaits ? undefined : setTimeout(() => waits.undone || this.onMoveWaits?.(!!all && !beforeMoves?.length), 1000)
    const answered = () => {
      clearTimeout(slow)
      waits.over = true
      const i = this.sent.indexOf(waits)
      if (i >= 0) this.sent.splice(i, 1)
      // (the session stopped: nothing was made)
      this.unwaited(waits)
      this.onHistory?.(this.canUndo, this.canRedo)
    }
    waits.made = this.shareReview!(moves, accept, waits, all).then(answered, answered)
    this.onHistory?.(this.canUndo, this.canRedo)
    return waits
  }

  /** review `waits` did nothing: its step is what else its command did, or goes */
  private unwaited(waits: SentReview) {
    const at = this.history.findIndex((x) => x.waits === waits)
    if (at < 0) return
    const e = this.history[at]
    this.history.splice(at, 1, ...(onlyWaits(e) ? [] : [{ ...e, waits: undefined, again: undefined }]))
  }

  /**
   * Puts the step of review `waits`, just made, where it was asked for (`entry`: of what its command did at once, which
   * it is one step with). `future`: what could be redone before it was made. What was done and undone since was made on a document
   * without the review: true when there is any, to be recorded again as it is made again on this one (`replaying`,
   * `passed`, then `recorded`).
   */
  private placed(waits: SentReview | undefined, future: Entry[], entry: (parts: Entry[], first?: Entry) => Entry): boolean {
    const at = waits ? this.history.findIndex((x) => x.waits === waits) : -1
    if (!waits || at < 0) {
      this.history.push(entry([]))
      this.future = []
      return false
    }
    const [own, ...later] = this.history.splice(at)
    const { waits: _, again: __, ...did } = own
    this.history.push(entry(onlyWaits(own) ? [] : (did.group ?? [did]), did))
    // (what was taken back while it waited can be redone still where the review changed nothing: it is not made again here)
    const decided = new Set(pidsOf(this.history[this.history.length - 1]))
    const stays: Entry[] = []
    for (const x of [...future].reverse()) {
      if (waits.below.includes(x) || !(onlyWaits(x) || (x.unmade && !pidsOf(x).some((pid) => decided.has(pid))))) break
      stays.unshift(x)
    }
    const since = later.some((x) => !onlyWaits(x)) || future.some((x) => !onlyWaits(x) && !waits.below.includes(x)) || waits.below.some((x) => !future.includes(x))
    if (since) {
      this.anew = { history: later, future, stays: stays.some((x) => x.unmade) ? stays : undefined }
      this.future = [...waits.below]
    } else {
      this.history.push(...later)
      this.future = future
    }
    return since
  }

  /** the steps there were while others are recorded in their place (see `placed`): for the reviews that wait among them */
  private anew?: { history: Entry[]; future: Entry[]; stays?: Entry[] }

  /** … the place of review `waits` is reached, which waits still */
  passed(waits: SentReview) {
    const own = this.anew?.history.find((x) => x.waits === waits)
    if (!own) return
    const top = this.history[this.history.length - 1]
    if (onlyWaits(own)) this.history.push(own)
    else if (top) this.history[this.history.length - 1] = { ...top, waits, again: own.again }
    if (!waits.redo) this.future = []
    // (what it was redone from is among the steps that could be redone before the review made just now)
    else if (this.future[this.future.length - 1]?.again) this.future.pop()
    waits.below = [...this.future]
  }

  /** … they are all recorded */
  recorded() {
    const was = this.anew?.future
    const stays = this.anew?.stays
    this.anew = undefined
    if (stays) this.future.push(...stays)
    // (a step to redo is again one by one what it was, but for the reviews among them, which are no edit)
    else if (was?.some((x) => x.waits) && was.filter((x) => !onlyWaits(x)).length === this.future.length) {
      const now = [...this.future]
      this.future = was.map((x) => (onlyWaits(x) ? x : { ...now.shift()!, ...(x.waits ? { waits: x.waits, again: x.again } : {}) }))
    }
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  /**
   * Makes a review (`make`) that was undone while it waited, and takes it back at once: for the others both were done,
   * here nothing was. The steps to undo and redo stay as they are. `between`: called before what `make` did is undone.
   */
  asIfNever(make: () => void, between: () => void) {
    const { history, future, gone } = this
    this.history = []
    this.future = []
    this.gone = new Map(gone)
    try {
      make()
      between()
      this.gone = gone
      if (this.history.length) this.tagged('undo', () => this.undoStepOf())
    } finally {
      this.history = history
      this.future = future
      this.gone = gone
      this.moving = undefined
      this.forget()
    }
  }

  /**
   * Makes a review of moves that has its place in the room's order (see docx-moves.ts), from the document as it is: of a
   * move that is not there with both its halves, or that cannot be reviewed, nothing. `mine`: it was asked for here,
   * and is a step to undo, one with what else the command did (`waits`: as this review).
   */
  settleSent(names: readonly string[], accept: boolean, mine: boolean, waits?: SentReview): { settled: string[]; rerecord: boolean } {
    const live = this.liveMoves()
    const moves = new Set(names.filter((n) => this.moves && live.has(n) && !this.blindMoves.has(n) && !live.get(n)!.held))
    const [history, future] = [[...this.history], this.future]
    // (also where only tracked changes are taken: it is somebody's who may)
    if (moves.size) this.asTracked(() => this.together(() => this.settleMoves(accept, moves)))
    for (const name of moves) this.gone.set(name, accept)
    const settled = [...moves]
    if (!mine) {
      this.history = history
      this.future = future
      return { settled, rerecord: false }
    }
    if (waits) this.madeOf(waits, settled)
    if (!moves.size) {
      this.future = future
      if (waits) this.unwaited(waits)
      if (!waits?.undone) this.onMoveLost?.()
      return { settled, rerecord: false }
    }
    const made = this.history.pop()!
    const at = ++this.tick
    const parts = (made.group ?? [made]).map((x) => ({ ...x, at, move: x.move ?? '' }))
    const rerecord = this.placed(waits, future, (did, first) => {
      const all = [...did, ...parts]
      return { ...(all.length > 1 ? { ...all[all.length - 1], group: all, selBefore: all[0].selBefore } : all[0]), ...(first?.settle ? { settle: first.settle } : {}), again: { moves: [...names], accept } }
    })
    this.onHistory?.(this.canUndo, this.canRedo)
    return { settled, rerecord }
  }

  /** review `waits` is made now, and settled the moves `settled`: for those asked for after it that is nobody else's doing */
  private madeOf(waits: SentReview, settled: string[]) {
    waits.over = true
    for (const x of this.sent) if (x !== waits) x.beforeMoves = x.beforeMoves?.filter((n) => !settled.includes(n))
  }

  /** drops paragraphs emptied by `docx.settle`, keeping what separates tables or is the last of a cell / body */
  private dropEmptied(ids: readonly number[] | undefined, accept: boolean, ctx?: ReturnType<DocxEditor['makeScopeCtx']>) {
    if (!ids?.length) return
    const drop = new Set(ids)
    const rowGoes = (r: Table['rows'][number]) => {
      if (!r.tc) return false
      if (!ctx) return goesWith(r.tc, accept)
      const m = ctx.rowMark(r)
      return !!m && kindVerdict(accept, m.k)(r.tc) === null
    }
    // (not one that keeps two tables apart, nor the last of a cell or the document after one)
    const goes = (list: Block[], i: number) => {
      const b = list[i]
      if (b.t !== 'p' || !drop.has(b.pid!)) return false
      if (list[i + 1]?.t === 'p') return true
      // (a table that is decided away next is none)
      const left = (x: Block) => (x.t === 'p' ? !drop.has(x.pid!) : x.t !== 'tbl' || !x.rows.every(rowGoes))
      const prev = list.slice(0, i).reverse().find(left)
      const next = list.slice(i + 1).find(left)
      if (next?.t === 'p') return true
      return next?.t === 'tbl' ? prev?.t !== 'tbl' : prev?.t === 'p'
    }
    this.together(() => {
      for (let i = this.st.blocks.length - 1; i >= 0; i--) {
        const b = this.st.blocks[i]
        const at = { pa: String(Math.max(0, i - 1)), o: 0 }
        if (goes(this.st.blocks, i)) this.replaceBlocks(i, 1, [], { a: at, f: at })
        if (b.t !== 'tbl' || !parasIn(b).some((p) => drop.has(p.pid!))) continue
        const rows = b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.filter((_, k) => !goes(c.blocks, k)) })) }))
        this.replaceBlocks(i, 1, [{ ...b, rows, tid: b.tid ?? this.nextPid++ }], { a: at, f: at })
      }
    })
  }

  /**
   * Makes an Accept all / Reject all at its place in the room's order, after `docx.settle` (`res`) has decided what the
   * model does not hold (headers, notes, comments, nested tables, format changes). Only the changes inside `scope`
   * (captured at the press and moved past intervening ops) are decided, so suggestions made later stay as suggestions,
   * while an opposite command ordered after it finds nothing left of them to remove.
   */
  settleAllSent(key: string, accept: boolean, res: DocxSettled | null, mine: boolean, scope?: ReviewScope, waits?: SentReview): { settled: string[]; rerecord: boolean } {
    const settledMoves = new Set<string>()
    const live = this.liveMoves()
    const decided = mine && scope ? new Map<number, number>() : undefined
    /** the changes of the paragraphs that go with what `res` decided */
    let dropped = 0
    const [history, future] = [[...this.history], this.future]
    const beforeLen = this.history.length
    const share = this.shareReview
    const only = this.tracksOnly
    this.shareReview = undefined
    this.tracksOnly = false
    try {
      // (also where only tracked changes are taken: it is somebody's who may)
      this.asTracked(() =>
        this.together(() => {
          if (mine && res?.drop.length) dropped = this.changesHere()
          this.dropEmptied(res?.drop, accept, scope ? this.makeScopeCtx(accept, scope) : undefined)
          if (mine && res?.drop.length) dropped -= this.changesHere()
          this.review(accept, true, true, scope, decided, settledMoves)
        }),
      )
    } finally {
      this.shareReview = share
      this.tracksOnly = only
    }
    // (one whose other half was gone is the plain change it is: undone, it is pending again, see `stayGone`)
    const settled = [...settledMoves].filter((name) => live.has(name))
    for (const name of settled) this.gone.set(name, accept)
    if (!mine) {
      this.history = history
      this.future = future
      return { settled, rerecord: false }
    }
    if (waits) {
      this.madeOf(waits, settled)
      waits.body = dropped + [...(decided?.values() ?? [])].reduce((a, b) => a + b, 0)
    }
    const added = this.history.splice(beforeLen)
    if (!added.length && !res) {
      this.future = future
      if (waits) this.unwaited(waits)
      this.onHistory?.(this.canUndo, this.canRedo)
      return { settled, rerecord: false }
    }
    const at = ++this.tick
    const group = added.flatMap((x) => x.group ?? [x]).map((x) => ({ ...x, at }))
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    const last: Entry = group[group.length - 1] ?? { pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: accept ? 'accept' : 'reject', t: Date.now(), at }
    const rerecord = this.placed(waits, future, () => ({
      ...last,
      ...(group.length ? { group, selBefore: group[0].selBefore } : { group: [] }),
      ...(res ? { settle: { key, accept } } : {}),
      again: { moves: [], accept, all: key, ...(res ? { rest: true } : {}) },
    }))
    this.onHistory?.(this.canUndo, this.canRedo)
    return { settled, rerecord }
  }

  /**
   * What a review of all changes made in the room did, for who asked for it. `before` and `after`: the changes the file
   * had then, and of those the ones in what is edited here (`changesHere`), whose own are counted as they are decided.
   */
  countSent(waits: SentReview, before: { left: ChangesLeft | null; here: number }, after: { left: Promise<ChangesLeft | null>; here: number }) {
    waits.counted = after.left
      .catch(() => null)
      .then((left) => {
        const elsewhere = left && before.left ? before.left.all - before.here - (left.all - after.here) : 0
        waits.done = Math.max(0, elsewhere) + (waits.body ?? 0)
        waits.lost = left ? (waits.beforeMoves ?? []).filter((n) => !before.left?.moves?.includes(n) && !left.moves?.includes(n)).length : 0
        if (waits.lost && !waits.done && !waits.undone) this.onMoveLost?.()
      })
  }

  /** both halves of `moves` reviewed, from the end of the document: what goes moves nothing that is still to be done */
  private settleMoves(accept: boolean, moves: ReadonlySet<string>) {
    const label = accept ? 'accept' : 'reject'
    const todo = this.allParas().flatMap((x) => {
      const names = [...this.movedIn(x.p, false).keys()].filter((n) => moves.has(n))
      return names.length ? [{ ...x, names }] : []
    })
    for (const { pa, names } of todo.reverse())
      for (const move of names) {
        const verdict = moveVerdict(accept, this.moveOf, new Set([move]))
        const open = (tc: TrackMark | undefined) => !!tc && verdict(tc) !== tc
        /** one change of the paragraph, as an entry of the history and an edit of its own */
        const step = (pas: string[], next: Paragraph[]) => {
          this.settling = move
          try {
            this.putReviewed(pas, next, { pa, o: 0 }, label)
          } finally {
            this.settling = undefined
          }
        }
        let p = this.para(pa)
        const text = !!p?.runs.some((r) => open(r.tc) || (r.t === 'field' && open(r.other)))
        if (p && text) p = { ...p, runs: resolveRuns(p.runs, 0, plen(p.runs as RRun[]), accept, verdict), edited: true }
        // (the text and the mark of a paragraph in one step, as Accept all makes them: undone, the paragraph comes back
        // with its text, not empty and then typed into, which what others did at the same time would write over)
        if (p && open(p.end)) {
          // (with every part of the two, which page breaks cut: they stay parts of one)
          const pas = this.para(shiftPa(pa, 1)) ? this.wholeParas([pa, shiftPa(pa, 1)]) : [pa]
          const at = pas.indexOf(pa)
          const next = resolveMarks(pas.map((x, i) => (i === at ? p! : this.para(x)!)), (i) => i === at, accept, (a, b, r) => this.join(a, b, r as RRun[]), this.mayGo([pa], accept), verdict)
          // (a mark that stays leaves the paragraph after it alone: the step, and what it takes to undo it, are of one)
          if (next.length === pas.length) step([pa], [next[at]])
          else step(pas, next)
        } else if (p && text) step([pa], [p])
        p = this.para(pa)
        if (p && open(p.br?.tc) && this.breakAt(pa)) {
          const prev = shiftPa(pa, -1)
          step([prev, pa], resolveBreaks([this.para(prev)!, p], accept, undefined, verdict))
        }
      }
  }

  /** the caret `sel`, to be found again after more paragraphs have changed */
  private placeOfSel(sel: Sel | null): (() => Sel | undefined) | undefined {
    if (!sel) return undefined
    const paras = this.allParas()
    const i = paras.findIndex((x) => x.pa === sel.a.pa)
    if (i < 0) return undefined
    // (its paragraph, else the first after it that is left: one that goes joins that one)
    const pids = paras.slice(i).map((x) => x.p.pid)
    return () => {
      const now = new Map(this.allParas().map((x) => [x.p.pid, x]))
      const k = pids.findIndex((pid) => now.has(pid))
      if (k < 0) return undefined
      const { pa, p } = now.get(pids[k])!
      const at = { pa, o: k ? 0 : Math.min(sel.a.o, plen(p.runs as RRun[])) }
      return { a: at, f: at }
    }
  }

  /** accepts or rejects what is chosen, leaving the marks `verdict` leaves; while `trying`, nothing is changed */
  private reviewSelected(accept: boolean, all: boolean, verdict: Verdict, ctx?: ReturnType<DocxEditor['makeScopeCtx']>): number {
    const endGoes = (b: Block | undefined): b is Paragraph => {
      if (b?.t !== 'p' || !b.end) return false
      if (!ctx) return verdict(b.end) === null
      const m = ctx.rpOf(b)?.end
      return !!m && ctx.scopedV(verdict, m.k)(b.end) === null
    }
    const { rows, one } = this.rowsChosen(all, this.input.sel(), verdict, ctx)
    const sections = this.trying ? [] : this.sectionsGoing(accept, endGoes)
    if (!rows.size) {
      if (!sections.length) return this.reviewText(accept, all, verdict, ctx)
      let done = 0
      this.together(() => {
        done = this.reviewText(accept, all, verdict, ctx)
        this.dropBreaks(sections, accept)
      })
      return done
    }
    if (this.trying) {
      if (!one) this.reviewText(accept, all, verdict, ctx)
      for (const [t, chosen] of rows) this.tryRows(t, chosen, accept, one)
      return 0
    }
    let done = 0
    const { blocks } = this.st
    // the paragraphs whose mark goes, and joins them to what is after a table that goes too: each may be, by then, one
    // with those before it, whose marks went
    const joins = blocks.flatMap((b, i) => {
      if (!endGoes(b) || blocks[i + 1]?.t !== 'tbl') return []
      let k = i
      while (endGoes(blocks[k - 1]) || samePara(blocks[k - 1], blocks[k] as Paragraph)) k--
      return [(blocks.slice(k, i + 1) as Paragraph[]).map((x) => x.pid!)]
    })
    this.together(() => {
      if (!one) done = this.reviewText(accept, all, verdict, ctx)
      for (const [t, chosen] of rows) done += this.reviewRows(t, chosen, accept, one, ctx)
      for (const pids of joins.reverse()) this.joinOn(pids, accept ? 'accept' : 'reject')
      this.dropBreaks(sections, accept)
    })
    return done
  }

  /**
   * The section breaks that go where the changes of the paragraph marks are decided so: the mark of the paragraph before
   * one holds it. `pids`: that paragraph and those before it whose marks go too (it may be, by then, one of them);
   * `added`: all of them were, a text (see `joinOn`).
   */
  private sectionsGoing(accept: boolean, endGoes?: (b: Block | undefined) => b is Paragraph): { sect: SectionBreak; pids: number[]; added: boolean }[] {
    const { blocks } = this.st
    const goes = endGoes ?? ((b: Block | undefined): b is Paragraph => b?.t === 'p' && !!b.end && goesWith(b.end, accept))
    return blocks.flatMap((sect, i) => {
      const p = blocks[i - 1]
      if (sect.t !== 'sect' || !goes(p)) return []
      let k = i - 1
      while (goes(blocks[k - 1]) || samePara(blocks[k - 1], blocks[k] as Paragraph)) k--
      const of = blocks.slice(k, i) as Paragraph[]
      return [{ sect, pids: of.map((x) => x.pid!), added: of.every(added) && of.some((x) => x.runs.length > 0) }]
    })
  }

  /** takes out the breaks of `sectionsGoing` whose paragraph mark was decided, and joins the two sides */
  private dropBreaks(sections: ReturnType<DocxEditor['sectionsGoing']>, accept: boolean) {
    for (const { sect, pids, added } of [...sections].reverse()) {
      const i = this.st.blocks.findIndex((b) => b === sect || (b.t === 'sect' && b.from === sect.from))
      const p = i > 0 ? this.para(String(i - 1)) : undefined
      if (!p || p.end || !pids.includes(p.pid!)) continue
      const at = { pa: String(i - 1), o: plen(p.runs as RRun[]) }
      this.replaceBlocks(i, 1, [], { a: at, f: at })
      this.joinOn(pids, accept ? 'accept' : 'reject', added)
    }
  }

  /** `reviewRows` while `trying`: the moves it would take a half of */
  private tryRows(t: Table, of: Marked, accept: boolean, inside: boolean) {
    const goes = (tc: TrackMark | null | undefined) => !!tc && goesWith(tc, accept)
    t.rows.forEach((row, ri) =>
      row.cells.forEach((cell, ci) => {
        if (!(of.rows.has(ri) && goes(row.tc)) && !(of.cells.has(`${ri}.${ci}`) && goes(cell.tc))) return
        for (const b of cell.blocks) if (b.t === 'p') for (const name of this.movedIn(b, false).keys()) (this.trying!.add(name), this.tryingRows!.add(name))
      }),
    )
    const text = inside ? decidedText(t, of, accept) : undefined
    if (text?.size) for (const { pa, p } of this.allParas()) if (text.has(p)) this.putReviewed([pa], [text.get(p)!], { pa, o: 0 }, accept ? 'accept' : 'reject')
  }

  /**
   * Joins the last there is of the paragraphs `pids`, whose marks were decided, to the one that is after it now that a
   * table or a section break is gone, which keeps its look (see `looksOn`; also where all before it was `added`, a text)
   */
  private joinOn(pids: number[], label: 'accept' | 'reject', added = false) {
    const { blocks } = this.st
    let i = blocks.length - 1
    while (i >= 0 && !pids.includes((blocks[i] as Paragraph).pid!)) i--
    const [p, q] = [this.para(String(i)), this.para(String(i + 1))]
    if (!p || !q || p.end) return
    // (every part of the two, which page breaks cut: they stay parts of one)
    let [k, n] = [i, i + 1]
    while (samePara(blocks[k - 1], p)) k--
    while (samePara(blocks[n + 1], q)) n++
    const paras = blocks.slice(k, n + 1) as Paragraph[]
    paras[i - k] = { ...p, end: { k: label === 'accept' ? 'del' : 'ins', author: '' } }
    const next = resolveMarks(paras, (x) => x === i - k, label === 'accept', (a, b, r) => this.join(a, b, r as RRun[]), false, () => null, added ? () => true : undefined)
    // (a page starts there if one did at `q`, also where nothing of that was there before; one at `p`: see `resolveMarks`)
    const one = next[i - k]
    if (label === 'reject' && q.pb && !one.pb) next[i - k] = { ...one, pb: true, pd: { ...one.pd, pageBreak: true } }
    const at = { pa: String(i), o: plen(p.runs as RRun[]) }
    this.replace(paras.map((_, x) => String(k + x)), next, { a: at, f: at }, { label, want: true, remount: true })
  }

  /**
   * The rows and columns with tracked changes of their own that `review` is about, by their table. `one`: the row, or
   * else the column, the caret is in, which was put in, or deleted: it is decided with what is in it.
   */
  private rowsChosen(all: boolean, sel: Sel | null, verdict?: Verdict, ctx?: ReturnType<DocxEditor['makeScopeCtx']>): { rows: Map<Table, Marked>; one: boolean } {
    const rows = new Map<Table, Marked>()
    const add = (t: Table, of: Marked) => void ((of.rows.size || of.cells.size) && rows.set(t, of))
    const { blocks } = this.st
    const [s, e] = sel ? ordered(this, sel) : []
    const markedOf = (t: Table) => {
      if (ctx && verdict)
        return markedIn(
          t,
          (ri) => {
            const m = ctx.rowMark(t.rows[ri])
            return !!m && ctx.scopedV(verdict, m.k)(t.rows[ri].tc!) !== t.rows[ri].tc
          },
          (ri, ci) => {
            const m = ctx.cellMark(t.rows[ri].cells[ci])
            return !!m && ctx.scopedV(verdict, m.k)(t.rows[ri].cells[ci].tc!) !== t.rows[ri].cells[ci].tc
          },
        )
      return verdict ? markedIn(t, (ri) => verdict(t.rows[ri].tc!) !== t.rows[ri].tc, (ri, ci) => verdict(t.rows[ri].cells[ci].tc!) !== t.rows[ri].cells[ci].tc) : markedAll(t)
    }
    if (all || (s && e && this.wholeRange(s, e))) for (const b of blocks) b.t === 'tbl' && add(b, markedOf(b))
    else if (s && e && s.pa.includes('.') && s.pa === e.pa) {
      const [bi, ri, ci] = path(s.pa)
      const t = blocks[bi] as Table
      const { tc, cells } = t.rows[ri]
      if (!tc && !cells[ci].tc) return { rows, one: false }
      const p = this.para(s.pa)
      const at = p && changeSpans(p).find((x) => !x.brk && x.a <= s.o && s.o <= x.b)
      // (or the change of its text a step through the changes selected: the same one, to who sees it)
      const is = (x: TrackMark | null | undefined) => !!x && (at ? like(x, at.tc) && (s.o === e.o || (at.a === s.o && at.b === e.o)) : s.o === e.o)
      if (is(tc)) add(t, { rows: new Set([ri]), cells: new Set() })
      else if (is(cells[ci].tc)) add(t, { rows: new Set(), cells: new Set(changedCols(t).find((x) => x.cells.some((c) => c[0] === ri && c[1] === ci))!.cells.map((c) => c.join('.'))) })
      return { rows, one: true }
    } else if (s && e) {
      const cells = this.cellRange(sel)
      if (cells) add(blocks[cells.bi] as Table, this.markedAt(cells))
      else for (const b of blocks.slice(path(s.pa)[0] + 1, path(e.pa)[0])) b.t === 'tbl' && add(b, markedOf(b))
    }
    return { rows, one: false }
  }

  /** the rows and columns of a table a selection of cells is about: those all of which it has */
  private markedAt({ t, rect }: { t: Table; rect: CellRect }): Marked {
    const has = new Set(cellsIn(t, rect).map((c) => `${c.ri}.${c.ci}`))
    const wide = rect.g0 === 0 && rect.g1 >= gridOf(t).nCols - 1
    return markedIn(t, (ri) => wide && ri >= rect.r0 && ri <= rect.r1, (ri, ci) => has.has(`${ri}.${ci}`))
  }

  /** accepts or rejects the changes `of` rows and columns themselves in table `t` (as it was before the command) */
  private reviewRows(t: Table, of: Marked, accept: boolean, inside: boolean, ctx?: ReturnType<DocxEditor['makeScopeCtx']>): number {
    const bi = this.st.blocks.findIndex((b) => b === t || sameBlock(b, t))
    const now = () => this.tableAt(bi)
    if (!now()) return 0
    // (the text as edits of its own, as any: what somebody else types there at the same moment stays)
    const text = inside ? decidedText(now()!, of, accept) : undefined
    if (text?.size) for (const { pa, p } of this.allParas()) if (text.has(p)) this.putReviewed([pa], [text.get(p)!], { pa, o: 0 }, accept ? 'accept' : 'reject')
    const cur = now()!
    if (ctx?.decided) {
      for (const ri of of.rows) {
        const m = cur.rows[ri] && ctx.rowMark(cur.rows[ri])
        if (m) ctx.decided.set(m.id, m.w ?? 1)
      }
      for (const key of of.cells) {
        const [ri, ci] = key.split('.').map(Number)
        const c = cur.rows[ri]?.cells[ci]
        const m = c && ctx.cellMark(c)
        if (m) ctx.decided.set(m.id, m.w ?? 1)
      }
    }
    const next = resolveRows(cur, of, accept, (tpl) => this.cellPara(tpl))
    const first = Math.min(...of.rows, ...[...of.cells].map((at) => parseInt(at)))
    if (!next) this.takeTable(bi)
    else {
      const gc = gridOf(next).at(Math.min(first, next.rows.length - 1), 0)
      const pa = this.firstOf(next, bi, gc?.ri ?? 0, gc?.ci ?? 0)
      this.replaceBlocks(bi, 1, [{ ...next, tid: cur.tid ?? this.nextPid++ }], { a: { pa, o: 0 }, f: { pa, o: 0 } })
    }
    return of.rows.size + of.cells.size
  }

  /** the address of the first paragraph of a cell of `t`, a table to stand at `bi` (a cell may start with a table) */
  private firstOf(t: Table, bi: number, ri: number, ci: number): string {
    return `${bi}.${ri}.${ci}.${Math.max(0, t.rows[ri]?.cells[ci]?.blocks.findIndex((b) => b.t === 'p') ?? 0)}`
  }

  /** takes the table at `bi` out, the caret to the paragraph after it (a document is never without a paragraph) */
  private takeTable(bi: number) {
    const at = { pa: String(bi), o: 0 }
    const after = this.st.blocks[bi + 1]
    if (this.st.blocks.some((b, i) => i !== bi && b.t !== 'sect')) return this.replaceBlocks(bi, 1, [], after?.t === 'p' ? { a: at, f: at } : null)
    const tpl = this.para(this.cellPa(bi) ?? '')
    this.together(() => {
      // (first, while there is a table to put it next to)
      if (tpl) this.replaceBlocks(bi + 1, 0, [this.emptyPara(tpl)], null)
      this.replaceBlocks(bi, 1, [], { a: at, f: at })
    })
  }

  /**
   * Accepts (or rejects) every tracked change of the document: those `review` knows, and those in what is not edited here
   * (headers, footers, notes, comments, text boxes, tables in cells, tables of contents) or that are of a format. One undo
   * step. `left`: how many the file would still have, counted in what a save writes. `lost`: the moves of a room that
   * someone else reviewed first, which are not in `done`. Where moves wait for the room's order, `waiting` is told at once
   * what was done without them.
   */
  async reviewAll(accept: boolean, waiting?: (done: number) => void): Promise<{ done: number; left: number; lost?: number; undone?: boolean }> {
    if (this.untracked()) return { done: 0, left: 0 }
    // (in a room it has its place in what was asked for: an undo that asks the engine first is made before it)
    while (this.shareReview && this.deciding) await this.deciding
    if (this.deciding) return { done: 0, left: 0 }
    let turn = () => {}
    const mine = (this.deciding = new Promise<void>((r) => (turn = r)))
    try {
      // (first what is not edited here: the paragraphs written after it are written from what that left)
      const before = await this.client.call('docx.changes', accept)
      if (this.shareReview) {
        const scope = this.collectScope()
        const hasEditable = hasScopeChanges(scope)
        if (!before?.all && !hasEditable && !this.sent.length) return { done: 0, left: 0 }
        const key = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`
        const hasMoves = !!before?.moves?.length
        this.saysWaits = !!waiting && hasMoves
        const sent = before?.all || hasEditable ? this.sendReview([], accept, undefined, false, { key, scope, rest: !!before?.rest }, before?.moves) : undefined
        this.saysWaits = false
        const all = this.sent.map((x) => x.made)
        this.deciding = undefined
        turn()
        if (waiting && sent && hasMoves) waiting(0)
        await Promise.all(all)
        await sent?.counted
        if (sent?.undone) return { done: 0, left: 0, undone: true }
        const told = { done: sent?.done ?? 0, left: 0, ...(sent?.lost ? { lost: sent.lost } : {}) }
        try {
          told.left = (await this.client.call('docx.changes', accept))?.all ?? 0
        } catch {
          return told
        }
        this.emitState(this.input.sel() ?? this.input.lastSel)
        return told
      }
      let settle: Entry['settle']
      let top: Entry | undefined
      if (before?.rest) {
        settle = { key: `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`, accept }
        const res = await this.client.call('docx.settle', settle.key, accept)
        // (what was typed meanwhile is a step of its own)
        top = this.history[this.history.length - 1]
        if (res) this.settle(res)
        this.dropEmptied(res?.drop, accept)
      }
      this.saysWaits = !!waiting
      this.review(accept, true, true)
      this.saysWaits = false
      if (settle) {
        const group = this.history.splice(this.history.lastIndexOf(top!) + 1)
        const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
        const last: Entry = group[group.length - 1] ?? { pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: accept ? 'accept' : 'reject', t: Date.now() }
        this.history.push({ ...last, group, settle })
        this.future = []
      }
      const after = await this.client.call('docx.changes', accept)
      this.emitState(this.input.sel() ?? this.input.lastSel)
      return { done: Math.max(0, (before?.all ?? 0) - (after?.all ?? 0)), left: after?.all ?? 0 }
    } finally {
      // (not that of a command begun while this one waited for the room)
      if (this.deciding === mine) this.deciding = undefined
      turn()
    }
  }

  /** whether there are tracked changes the caret cannot be taken to: those `reviewAll` takes beside what is edited here */
  async changesElsewhere(): Promise<boolean> {
    return !!(await this.client.call('docx.changes', true))?.rest
  }

  /** while changes are accepted / rejected in what is not edited here, or that is taken back: resolved once it is done */
  private deciding?: Promise<void>

  /**
   * Undo (`redo`: redo) of the next step, where it has something of `reviewAll`: that part first, so that what is
   * written after it is written from what the document has then. False: nothing of that, the step is to be made.
   */
  private settles(redo: boolean): boolean {
    const e = (redo ? this.future : this.history).at(-1)
    const s = e?.settle
    if (!s) return false
    this.inflight++
    let made = false
    const decide = async (back: boolean) => {
      const res = await this.client.call('docx.settle', s.key, back ? null : s.accept)
      if (res) this.settle(res)
    }
    this.deciding = decide(!redo)
      // (something was typed meanwhile: the step is not made, or is gone, and neither may be the half of it)
      .then(() => {
        made = (redo ? this.future : this.history).at(-1) === e
        return made ? undefined : decide(redo)
      })
      .catch((err) => console.error('[office-engine] accept / reject all failed', err))
      .then(() => {
        this.inflight--
        this.deciding = undefined
        if (!made) return
        if (redo) this.redoNow()
        else this.undoNow()
      })
    return true
  }

  /** changes were accepted / rejected in what is not edited here (by a collaborator too): shows what is there now */
  settle(res: DocxSettled) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    if (res.hf) this.hfed({ ...res.hf, undo: {} })
    if (res.page) this.paged({ ...res.page, undo: {} })
    for (const t of res.tables) {
      if (t.item === undefined) continue
      this.nested.set(t.item, t)
      const bi = this.st.blocks.findIndex((b) => b.t === 'tbl' && b.item === t.item)
      const was = this.st.blocks[bi]
      if (was?.t !== 'tbl') continue
      const now = withNested(was, t, true)
      this.renumbered.set(now, this.unnumbered(was))
      this.estimate(was, now, true)
      this.st.blocks[bi] = now
      this.index = undefined
    }
    this.applyResult({ blocks: {}, markers: res.markers, ...(res.notes ? { notes: res.notes } : {}) }, this.writes, false)
    this.batched(() => this.askAgain(res.pids))
    if (res.noteText) this.onNoteText?.()
    // (what was deleted before had the look of a change that is decided now)
    this.input.forgetLook()
    if (res.count) this.onDirty?.()
    this.changed()
  }

  /** the tables of the file as they were last read again, for what is in their cells and not edited (see `settle`) */
  private nested = new Map<number, Table>()

  private reviewText(accept: boolean, all: boolean, verdict: Verdict, ctx?: ReturnType<DocxEditor['makeScopeCtx']>): number {
    const label = accept ? 'accept' : 'reject'
    let done = 0
    if (all) return this.reviewMany(accept, this.allParas(), () => [0, Infinity], () => true, verdict, ctx)
    const sel = this.input.sel()
    if (!sel) return 0
    const [s, e] = ordered(this, sel)
    let pas = this.span(s.pa, e.pa)
    // over tables, or cells: all of the document, the cells selected, else what stands between the two ends
    if (!pas) {
      const whole = this.wholeRange(s, e)
      const cells = whole ? undefined : this.cellRange(sel)
      if (whole) return this.reviewMany(accept, this.allParas(), () => [0, Infinity], () => true, verdict, ctx)
      if (cells && cells.cells > 1) {
        // (what is in a cell of a changed column, or of a deleted row, of which this is only a part, waits for all of it)
        const of = this.markedAt(cells)
        const waits = (c: { ri: number; ci: number; cell: TableCell }) => (c.cell.tc && !of.cells.has(`${c.ri}.${c.ci}`)) || (cells.t.rows[c.ri].tc?.k === 'del' && !of.rows.has(c.ri))
        const inside = new Set(cellsIn(cells.t, cells.rect).flatMap((c) => (waits(c) ? [] : [`${cells.bi}.${c.ri}.${c.ci}`])))
        const chosen = this.allParas().filter((x) => inside.has(x.pa.slice(0, x.pa.lastIndexOf('.'))))
        return this.reviewMany(accept, chosen, () => [0, Infinity], () => true, verdict, ctx)
      }
      const list = this.allParas()
      const [from, to] = [list.findIndex((x) => x.pa === s.pa), list.findIndex((x) => x.pa === e.pa)]
      if (from < 0 || to < from) return 0
      // (with every part of the paragraphs at the two ends, as below)
      let [first, last] = [from, to]
      while (list[first - 1]?.p.pid === list[from].p.pid) first--
      while (list[last + 1]?.p.pid === list[to].p.pid) last++
      const inside = new Set(list.slice(from, to + 1).map((x) => x.pa))
      const range = (pa: string): [number, number] | undefined => (inside.has(pa) ? [pa === s.pa ? s.o : 0, pa === e.pa ? e.o : Infinity] : undefined)
      return this.reviewMany(accept, list.slice(first, last + 1), range, (pa) => pa !== e.pa, verdict, ctx, (pa) => pa !== s.pa || this.onBreak(s, e))
    }
    // the caret at the start of a part stands on the page break before it, when that is a change: on that alone
    if (s.pa === e.pa && s.o === 0 && e.o === 0 && this.breakAt(s.pa)) {
      const prev = shiftPa(s.pa, -1)
      const next = resolveBreaks([this.para(prev)!, this.para(s.pa)!], accept, undefined, verdict)
      if (verdict(this.para(s.pa)!.br!.tc!) === this.para(s.pa)!.br!.tc) return 0
      const at = next.length > 1 ? s : { pa: prev, o: plen(this.para(prev)!.runs as RRun[]) }
      this.putReviewed([prev, s.pa], next, at, label)
      return 1
    }
    // the paragraph marks the selection goes over; the caret at one, with no change of text there: that one
    const caret = s.pa === e.pa && s.o === e.o
    const at = caret ? this.para(s.pa)! : undefined
    const onMark = !!at?.end && s.o === plen(at.runs as RRun[]) && !changeSpans(at).some((x) => !x.mark && !x.brk && x.a <= s.o && s.o <= x.b)
    if (onMark && this.para(shiftPa(s.pa, 1))) pas = [s.pa, shiftPa(s.pa, 1)]
    // every part of the paragraphs at the two ends, which a page break cuts: what is chosen in them stays what it was
    const whole = this.wholeParas(pas)
    const pidAt = (pa: string) => this.para(pa)?.pid
    const marks = whole.map((pa) => {
      const i = pas.indexOf(pa)
      return i >= 0 && !!this.para(pa)!.end && (onMark ? i === 0 : i < pas.length - 1)
    })
    const cut = this.onBreak(s, e) ? pas : pas.slice(1)
    const breaks = new Set(cut.map((pa) => this.para(pa)!.br))
    const resolved = whole.map((pa) => {
      const p = this.para(pa)!
      const i = pas.indexOf(pa)
      if (i < 0) return p
      let a = i === 0 ? s.o : 0
      let b = i === pas.length - 1 ? e.o : plen(p.runs as RRun[])
      if (onMark) return p
      if (pas.length === 1 && a === b) {
        // caret: the change it touches
        const span = changeSpans(p).find((x) => !x.mark && x.a <= a && a <= x.b && (x.a < a || a < x.b || x.b > x.a))
        if (!span) return p
        a = span.a
        b = span.b
      }
      // (a selected mark is taken with its note's reference, which is not seen before it)
      for (const m of this.noteMarks(p)) {
        if (b > a && a === m.at + 1) a--
        if (b === m.at + 1) b--
      }
      done += changeSpans(reviewed({ ...p, runs: sliceRunsOf(p, a, b) }, verdict)).filter((x) => !x.brk && !x.mark).length
      return { ...p, runs: resolveRuns(p.runs, a, b, accept, verdict), edited: true }
    })
    // (the page breaks inside the selection)
    const next = resolveBreaks(resolveMarks(resolved, (i) => marks[i], accept, (a, b, r) => this.join(a, b, r as RRun[]), this.mayGo(whole, accept), verdict, undefined, (i, b) => this.putBefore(this.para(whole[i])!, b)), accept, (p) => breaks.has(p.br), verdict)
    done += marks.filter((m, i) => m && verdict(this.para(whole[i])!.end!) !== this.para(whole[i])!.end).length + cut.filter((pa) => reviewed(this.para(pa)!, verdict).br?.tc && pidAt(shiftPa(pa, -1)) === pidAt(pa)).length
    if (!done) return 0
    this.putReviewed(whole, next, s, label)
    return done
  }

  /**
   * Whether what is selected begins with a page break that is a change: with the line that holds nothing but the break
   * and the paragraph mark after it, as *Insert page break* makes them. The two are decided together.
   */
  private onBreak(s: Pos, e: Pos): boolean {
    return s.pa !== e.pa && !this.para(s.pa)!.runs.length && this.breakAt(s.pa)
  }

  /**
   * Accepts or rejects in `chosen` (in document order, with every part of each paragraph a page break cuts): the changes
   * of the text in `range` of each paragraph (undefined: it stays what it was), the change of its mark where `marked`,
   * that of the page break before it where `cut`. One undo step.
   */
  private reviewMany(
    accept: boolean,
    chosen: { pa: string; p: Paragraph }[],
    range: (pa: string) => [number, number] | undefined,
    marked: (pa: string) => boolean,
    verdict: Verdict,
    ctx?: ReturnType<DocxEditor['makeScopeCtx']>,
    cut: (pa: string) => boolean = () => true,
  ): number {
    const label = accept ? 'accept' : 'reject'
    const inOrder = (ranges: readonly ReviewRange[]) => [...ranges].sort((x, y) => x.a - y.a)
    let done = 0
    // one paragraph (or one run of neighbouring top-level paragraphs) at a time
    // (a part a page break ends is taken with the one after it: the break may go)
    // (and one a paragraph mark before it may join to)
    const openEnd = (p: Paragraph): boolean => {
      if (!p.end) return false
      if (!ctx) return verdict(p.end) !== p.end
      const m = ctx.rpOf(p)?.end
      return !!m && ctx.scopedV(verdict, m.k)(p.end) !== p.end
    }
    const openPara = (p: Paragraph): boolean => {
      if (!ctx) return hasChanges(reviewed(p, verdict))
      const rp = ctx.rpOf(p)
      if (!rp) return false
      if (openEnd(p)) return true
      if (p.br?.tc && rp.br && ctx.scopedV(verdict, rp.br.k)(p.br.tc) !== p.br.tc) return true
      let open = false
      resolveRanges(p.runs, inOrder(rp.ranges), accept, (r) => ctx.scopedV(verdict, r.k), () => (open = true))
      return open
    }
    // (the look a tracked join gave a paragraph that stands elsewhere since, moved or pasted: no mark decides it)
    const lone = (x: { p: Paragraph }, i: number) => !!x.p.pd?.was && x.p.pid !== chosen[i - 1]?.p.pid && chosen[i - 1]?.p.end?.k !== 'del'
    const alone = new Set(chosen.filter(lone).map((x) => x.p))
    const changed = chosen.filter((x, i) => alone.has(x.p) || openPara(x.p) || (!!chosen[i - 1] && openEnd(chosen[i - 1].p) && x.pa === shiftPa(chosen[i - 1].pa, 1)))
    // (with every part of its paragraph, one a page break cuts)
    const pids = new Set(changed.map((x) => x.p.pid))
    const hits = chosen.filter((x) => pids.has(x.p.pid))
    const groups: { pa: string; p: Paragraph }[][] = []
    for (const h of hits) {
      const g = groups[groups.length - 1]
      const last = g?.[g.length - 1]
      if (last && h.pa === shiftPa(last.pa, 1) && (!h.pa.includes('.') || h.p.pid === last.p.pid || last.p.end)) g.push(h)
      else groups.push([h])
    }
    this.batched(() => {
      // (from the end: a break that goes takes a block with it, and the addresses after it move)
      for (const g of groups.reverse()) {
        const pas = g.map((x) => x.pa)
        let found = 0
        const brMarks = ctx
          ? new Map(
              g.flatMap(({ p }) => {
                const m = ctx.rpOf(p)?.br
                return p.br && m ? ([[p.br, m]] as const) : []
              }),
            )
          : undefined
        const runs = g.map(({ pa, p }) => {
          if (ctx) {
            const rp = ctx.rpOf(p)
            const nextRuns = resolveRanges(p.runs, inOrder(rp?.ranges ?? []), accept, (r) => ctx.scopedV(verdict, r.k), (r, hit) => {
              found++
              if (this.trying) return
              if (!r.mv) ctx.decided?.set(r.id, r.w ?? 1)
              for (const x of hit) {
                ctx.noteMoves(x.tc)
                if (x.t === 'field') ctx.noteMoves(x.other)
              }
            })
            if (p.end && marked(pa) && rp?.end) {
              const ev = ctx.scopedV(verdict, rp.end.k)
              if (ev(p.end) !== p.end) {
                found++
                if (!this.trying) {
                  if (!rp.end.mv) ctx.decided?.set(rp.end.id, rp.end.w ?? 1)
                  ctx.noteMoves(p.end)
                }
              }
            }
            if (p.br?.tc && rp?.br) {
              const bv = ctx.scopedV(verdict, rp.br.k)
              if (bv(p.br.tc) !== p.br.tc) {
                found++
                if (!this.trying) {
                  if (!rp.br.mv) ctx.decided?.set(rp.br.id, rp.br.w ?? 1)
                  ctx.noteMoves(p.br.tc)
                }
              }
            }
            return { ...p, runs: nextRuns, edited: true }
          }
          const at = range(pa)
          if (!at) return p
          const [a, b] = at
          const end = Math.min(b, plen(p.runs as RRun[]))
          const o = reviewed(p, verdict)
          found += changeSpans(reviewed({ ...p, runs: sliceRunsOf(p, a, end) }, verdict)).filter((x) => !x.brk && !x.mark).length + (o.end && marked(pa) ? 1 : 0) + (o.br?.tc && cut(pa) ? 1 : 0)
          return { ...p, runs: resolveRuns(p.runs, a, end, accept, verdict), edited: true }
        })
        if (!found && !g.some((x) => alone.has(x.p))) continue
        done += found
        const endV = ctx
          ? (tc: TrackMark, i: number) => {
              const m = ctx.rpOf(g[i].p)?.end
              return m ? ctx.scopedV(verdict, m.k)(tc) : tc
            }
          : verdict
        const brV = ctx
          ? (tc: TrackMark, p: Paragraph) => {
              const m = p.br ? brMarks!.get(p.br) : undefined
              return m ? ctx.scopedV(verdict, m.k)(tc) : tc
            }
          : verdict
        const breaks = new Set(g.filter(({ pa }) => range(pa) && cut(pa)).map((x) => x.p.br))
        const next = resolveBreaks(
          resolveMarks(runs, (i) => marked(pas[i]), accept, (a, b, r) => this.join(a, b, r as RRun[]), this.mayGo(pas, accept, verdict, ctx), endV, undefined, (i, b) => this.putBefore(g[i].p, b)),
          accept,
          (p) => breaks.has(p.br),
          brV,
        )
        this.putReviewed(pas, next, { pa: pas[0], o: 0 }, label)
      }
    })
    return done
  }

  /**
   * Whether a paragraph mark that goes in a review, at the end of the paragraphs `pas` and with nothing left before it,
   * takes its paragraph with it (see `resolveMarks`): a table that takes the caret follows. Where one stands before `pas`
   * too, not all of them go: the two tables would be one.
   */
  private mayGo(pas: string[], accept: boolean, verdict?: Verdict, ctx?: ReturnType<DocxEditor['makeScopeCtx']>): boolean | 'rest' {
    const last = pas[pas.length - 1]
    if (last.includes('.') || !this.cellPa(Number(last) + 1)) return false
    // (it begins a page, and the table goes too: the paragraph after that one, from which it was split, is what does then)
    const t = this.st.blocks[Number(last) + 1]
    const rowGoes = (r: Table['rows'][number]) => {
      if (!r.tc) return false
      if (ctx && verdict) {
        const m = ctx.rowMark(r)
        return !!m && ctx.scopedV(verdict, m.k)(r.tc) === null
      }
      return verdict ? verdict(r.tc) === null : goesWith(r.tc, accept)
    }
    if (!accept && pas.some((pa) => this.para(pa)?.pb) && t.t === 'tbl' && t.rows.every(rowGoes)) return false
    return this.st.blocks[Number(pas[0]) - 1]?.t !== 'tbl' || 'rest'
  }

  /** puts what reviewing made of the paragraphs `pas` in their place, the caret at `at` */
  private putReviewed(pas: string[], next: Paragraph[], at: Pos, label: 'accept' | 'reject') {
    if (this.trying) {
      const sum = (paras: Paragraph[]) => {
        const out = new Map<string, number>()
        for (const p of paras) for (const [name, n] of this.movedIn(p, label === 'accept')) out.set(name, (out.get(name) ?? 0) + n)
        return out
      }
      const now = sum(next)
      for (const [name, n] of sum(pas.map((pa) => this.para(pa)!))) if ((now.get(name) ?? 0) < n) this.trying.add(name)
      return
    }
    if (next.length) {
      // (what tracked joins gave another look is decided with their marks: with all that is joined to these; what they are joined to is here, see `wholeParas`)
      const was = pas.map((pa) => this.para(pa)!)
      const tail: Paragraph[] = []
      const at0 = pas[pas.length - 1]
      for (let q; (q = this.para(shiftPa(at0, tail.length + 1))) && goesOn(tail[tail.length - 1] ?? was[was.length - 1], q); ) tail.push(q)
      if ([...next, ...tail].some((p) => p.pd?.was || p.past)) {
        next = settledLooks([...was, ...tail], [...next, ...tail], label === 'accept')
        pas = [...pas, ...tail.map((_, i) => shiftPa(at0, i + 1))]
      }
      return void this.replace(pas, next, { a: at, f: at }, { label, want: true, remount: true })
    }
    // (nothing is left of them: a table stands where they were)
    const bi = Number(pas[0])
    const to = { pa: shiftPaBlock(this.cellPa(bi + pas.length)!, -pas.length), o: 0 }
    this.replaceBlocks(bi, pas.length, [], { a: to, f: to })
  }

  /**
   * `pas`, one after the other, and the other parts of the paragraphs at the two ends, which a page break cuts; before them
   * those they were joined to as a change, if that gave them their look (see `joinedLooks`)
   */
  private wholeParas(pas: string[]): string[] {
    const out = [...pas]
    const same = (a: string, b: string) => samePara(this.para(a), this.para(b)!)
    for (let q; (q = this.para(shiftPa(out[0], -1))); out.unshift(shiftPa(out[0], -1))) {
      const p = this.para(out[0])!
      if (!samePara(q, p) && !((p.pd?.was || p.past) && goesOn(q, p))) break
    }
    while (same(shiftPa(out[out.length - 1], 1), out[out.length - 1])) out.push(shiftPa(out[out.length - 1], 1))
    return out
  }

  /** whether the block at `pa` is a part of a paragraph after a page break that is a tracked change */
  private breakAt(pa: string): boolean {
    const p = this.para(pa)
    return !!p?.br?.tc && this.para(shiftPa(pa, -1))?.pid === p.pid
  }

  /** Selects the next (or previous) tracked change after the caret; false when there is none. */
  gotoChange(dir: 1 | -1): boolean {
    const all = this.allParas()
    const sel = this.input.sel()
    const [s, e] = sel ? ordered(this, sel) : [null, null]
    const here = (dir > 0 ? e : s) ?? { pa: dir > 0 ? '0' : String(this.st.blocks.length), o: 0 }
    // (none in a hidden row: it could not be shown)
    const rows = this.rowStarts()
    const spans = all.filter((x) => !this.inHidden(x.pa)).flatMap((x) => {
      const own = changeSpans(x.p).flatMap((c) => (c.brk && !this.breakAt(x.pa) ? [] : [{ pa: x.pa, ...c }]))
      const row = rows.get(x.pa)
      // (a row put in with its text is one change to who sees it)
      return row && !(own[0]?.a === 0 && own[0].tc.k === row.k && own[0].tc.author === row.author) ? [{ pa: x.pa, a: 0, b: 0, tc: row, brk: true as const }, ...own] : own
    })
    const range = (x: { pa: string; a: number; b: number; mark?: true }): Sel => {
      const next = x.mark && this.para(shiftPa(x.pa, 1)) ? shiftPa(x.pa, 1) : undefined
      return { a: { pa: x.pa, o: x.a }, f: next ? { pa: next, o: 0 } : { pa: x.pa, o: x.b } }
    }
    const after = (x: { pa: string; a: number; b: number; brk?: true; mark?: true }) => {
      const c = this.cmp(x.pa, here.pa)
      // (not the one that is selected. A page break is no characters: the change after it starts where it does, and the
      // caret on it has it only where a step through the changes put it there)
      const selected = !!s && !!e && x.pa === s.pa && x.a === s.o && range(x).f.pa === e.pa && range(x).f.o === e.o && (!x.brk || (this.reached?.pa === x.pa && this.reached.o === x.a))
      return c !== 0 ? c * dir > 0 : !selected && (dir > 0 ? x.a >= here.o : x.b <= here.o)
    }
    const hit = dir > 0 ? spans.find(after) : [...spans].reverse().find(after)
    if (!hit) return false
    const to = range(hit)
    this.reached = to.a
    this.pendingSel = to
    this.input.lastSel = to
    this.changed()
    this.emitState(to)
    return true
  }

  /** the first paragraph of each table row and column that is a tracked change, by its address */
  private rowStarts(): Map<string, TrackMark> {
    const out = new Map<string, TrackMark>()
    this.st.blocks.forEach((b, bi) => {
      if (b.t !== 'tbl') return
      const start = (ri: number, ci: number, tc: TrackMark) => {
        const pi = b.rows[ri].cells[ci]?.blocks.findIndex((_, k) => this.para(`${bi}.${ri}.${ci}.${k}`)) ?? -1
        if (pi >= 0) out.set(`${bi}.${ri}.${ci}.${pi}`, tc)
      }
      // (a column at its first cell in a row that is no change: there the caret means the row)
      for (const { tc, cells } of changedCols(b)) {
        const seen = cells.filter(([ri]) => !isHidden(b.rows[ri]))
        start(...(seen.find(([ri]) => !b.rows[ri].tc) ?? seen[0] ?? cells[0]), tc)
      }
      b.rows.forEach((r, ri) => r.tc && start(ri, 0, r.tc))
    })
    return out
  }

  /** where the last step through the changes went */
  private reached?: { pa: string; o: number }

  // ---------------------------------------------------------------- headers / footers

  /** the headers / footers changed (here or by a collaborator) */
  onHF?: (r: Omit<HFSetResult, 'undo'>) => void
  /** headers / footers as last changed in this session (undefined: as in the file) */
  hfNow?: Omit<HFSetResult, 'undo'>

  hfed(res: HFSetResult) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    const { undo: _, ...now } = res
    this.hfNow = now
    this.sectsNow = now.sects
    this.onHF?.(this.hfNow)
    this.onDirty?.()
  }

  /** Changes the headers / footers (text, page numbers, different first page); undoable. */
  async setHeaderFooter(set: HFSet): Promise<HFSetResult | undefined> {
    if ((!set.parts && !set.raw && set.titlePg === undefined) || this.untracked()) return
    const res = await this.client.call('docx.hf', set)
    if (!res) return
    this.hfed(res)
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    this.lastCommand.edited()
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
    // (what is not known of the look is not said: a document that names no font has none to give, and a shared session
    // refuses a value that is none)
    const said = Object.fromEntries(Object.entries(look).filter(([, v]) => v !== undefined))
    const res = await this.client.call('docx.styleSet', id, said)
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
    if (!sel || !r || !c || !src || this.untracked()) return
    const picked = this.commandParas(sel)!.map((pa) => this.para(pa)!)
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
      // (each by itself: those of a command on the whole document are not neighbours)
      const places = this.places()
      const used = new Set<string>()
      const pas: string[] = []
      for (const was of picked) {
        const at = places.get(was.pid!)?.find((l) => !used.has(l.pa) && this.sameNow(was, l.list[l.index]))?.pa
        if (at === undefined || !this.para(at)) return null
        used.add(at)
        pas.push(at)
      }
      return pas.length ? pas : null
    }
    const alone = () => {
      if (!style) return false
      this.lastCommand.edited()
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
        await this.composedAll()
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

  floating(p: Paragraph, o: number, pa: string): boolean {
    // (in a cell of turned text every object stands in its line)
    const [bi, ri, ci] = pa.split('.').map(Number)
    const t = ri === undefined ? undefined : this.st.blocks[bi]
    if (t?.t === 'tbl' && t.rows[ri]?.cells[ci!]?.turn) return false
    const x = o < 0 ? undefined : (splitRuns(p.runs as RRun[], o)[1][0] as Inline | undefined)
    // (one marked as deleted is gone past, as deleted text is)
    return !!x && takesNoRoom(x) && x.tc?.k !== 'del'
  }

  /** the object at (pa, o) is in a range that is selected, with more than itself: it is shown so */
  inRange(pa: string, o: number): boolean {
    const sel = this.input.sel()
    if (!sel) return false
    const [s, e] = ordered(this, sel)
    const before = (a: string, x: number, b: string, y: number) => (this.cmp(a, b) || x - y) <= 0
    return (s.pa !== e.pa || e.o - s.o > 1) && before(s.pa, s.o, pa, o) && before(pa, o + 1, e.pa, e.o)
  }

  /** the floating object that `sel` is, and nothing else */
  floatIn(sel: Sel): { pa: string; o: number } | null {
    const [s, e] = ordered(this, sel)
    const p = s.pa === e.pa && e.o === s.o + 1 ? this.para(s.pa) : undefined
    return p && this.floating(p, s.o, s.pa) ? { pa: s.pa, o: s.o } : null
  }

  /** Shift+click on an object that is out of the text: the selection goes to the text there */
  extendTo(x: number, y: number) {
    this.input.extendTo(x, y)
  }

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
    if (!this.patchObjects(sel, (x) => (x.t === 'img' ? fn(x) : x))) return
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
  }

  /** the floating object that is all of the selection (a picture, a text box or a shape): the view draws its frame */
  onFloat?: (at: { pa: string; o: number } | null) => void

  /** told why a command of the selected picture does nothing (see `Inline` `img` `held`) */
  onRefused?: (why: 'group' | 'canvas' | 'vmlGroup' | 'untracked') => void

  /** whether a picture's `what` cannot be written into the file; said where so */
  refused(x: { held?: 'group' | 'canvas' | 'vmlGroup' }, what: 'size' | 'original' | 'alt' | 'replace'): boolean {
    if (this.untracked()) return true
    // (the size of one of its pictures is not that of a group)
    const no = x.held === 'vmlGroup' || (x.held === 'canvas' && what !== 'alt') || (x.held === 'group' && (what === 'replace' || what === 'original'))
    if (no) this.onRefused?.(x.held!)
    return no
  }

  /** the selected picture, where its `what` can be written */
  private writable(what: 'size' | 'original' | 'alt' | 'replace'): boolean {
    const at = this.imageSel()?.a
    const p = at && this.para(at.pa)
    const x = p && (splitRuns(p.runs as RRun[], at.o)[1][0] as Inline | undefined)
    return x?.t !== 'img' || !this.refused(x, what)
  }

  /** exact size in pt */
  setImageSize(w: number, h: number) {
    if (!this.writable('size')) return
    this.patchImage((x) => ({ ...x, w: +Math.max(4, w).toFixed(1), h: +Math.max(4, h).toFixed(1), resized: true }))
  }

  /** the picture's size on paper, in px → pt, fitted to the text area */
  imageOriginal(nw: number, nh: number) {
    const sel = this.imageSel()
    if (!sel || !this.writable('original')) return
    // (on its side, it is its height that the text's width holds)
    const [s] = ordered(this, sel)
    const x = this.para(s.pa) && (splitRuns(this.para(s.pa)!.runs as RRun[], s.o)[1][0] as Inline | undefined)
    const side = x?.t === 'img' && Math.abs((x.look?.rot ?? 0) % 180) > 45 && Math.abs((x.look?.rot ?? 0) % 180) < 135
    const { w, h } = this.fitted(side ? { w: nh, h: nw } : { w: nw, h: nh }, s.pa)
    this.setImageSize(side ? h : w, side ? w : h)
  }

  setAltText(alt: string) {
    if (!this.writable('alt')) return
    this.patchImage((x) => ({ ...x, alt: alt || undefined, altSet: true }))
  }

  async replaceImage(file: Blob) {
    const sel = this.imageSel()
    if (!sel || !this.writable('replace')) return
    const refused: string[] = []
    const added = await this.addPicture(file, refused)
    if (!added) return refused.length ? this.refusedPictures(refused) : undefined
    const { rid, path: target, dims } = added
    this.input.restore(sel)
    this.patchImage(({ crop: _, ...x }) => {
      // keep the current width, follow the new picture's proportions (its cut was the old picture's)
      // (as wide as before; narrower where that would make it taller than the page's text)
      const h = x.w * (dims.h / Math.max(1, dims.w))
      const k = Math.min(1, this.heightAt(path(sel.a.pa)[0]) / Math.max(1, turnedSize(x.w, h, x.look?.rot).h))
      return { ...x, target, rid, repl: !!x.src, w: +(x.w * k).toFixed(1), h: +(h * k).toFixed(1), resized: true }
    })
  }

  /** deletes the selection (or the selected object) */
  deleteSelection() {
    const sel = this.input.sel()
    if (sel && !collapsed(sel)) this.deleting(() => opDelete(this, sel))
  }

  /** `fn` deletes what is selected: done again, it deletes what is selected then */
  deleting(fn: () => void) {
    this.lastCommand.command((ed) => {
      const sel = ed.input.sel()
      if (sel && !collapsed(sel)) ed.deleting(() => opDelete(ed, sel))
    }, fn)
  }

  /** something was done that is not done again (a comment written, a mark chosen at the caret) */
  forgetCommand() {
    this.lastCommand.forget()
  }

  /** F4, and Ctrl+Y: what was undone is brought back, else the last command is done again */
  again() {
    if (this.canRedo) this.redo()
    else this.lastCommand.repeat(this)
  }

  insertText(text: string) {
    const sel = this.input.sel()
    if (sel) opInsert(this, sel, text)
  }

  /**
   * Puts `text` in place of [a, b) of a paragraph (Find and Replace), a step of its own for Undo. What is marked as
   * deleted in there is no part of what is replaced: it stays, after the new text. Returns where the new text ends;
   * undefined: nothing was done.
   */
  replaceText(pa: string, a: number, b: number, text: string): Pos | undefined {
    const p = this.para(pa)
    if (!p) return
    const was = this.pendSel
    this.pendSel = null
    this.putText(p, pa, a, b, text)
    // (set by the edit: the caret it leaves is behind the new text, also behind what is struck out while suggesting)
    const end = (this.pendSel as Sel | null)?.f
    this.pendSel ??= was
    return end
  }

  /** Replace All: each of the matches, given in reading order, is replaced, all in one step of Undo */
  replaceAll(matches: { pa: string; a: number; b: number }[], text: string) {
    // (from the last on, so that the places of the others stay)
    this.together(() => {
      for (let i = matches.length - 1; i >= 0; i--) this.replaceText(matches[i].pa, matches[i].a, matches[i].b, text)
    })
    this.emitState(this.input.sel())
  }

  private putText(p: Paragraph, pa: string, a: number, b: number, text: string) {
    // (a format chosen at the caret is for what is typed there, not for what is put elsewhere)
    this.clearPending()
    const sel = { a: { pa, o: a }, f: { pa, o: b } }
    // (the edit is made here, wherever the caret is: what a tracked change takes in is told by that, and Undo selects it)
    this.input.lastSel = sel
    const runs = p.runs as RRun[]
    const gone = sliceRuns(runs, a, b).filter((r) => (r as Inline).tc?.k === 'del')
    const link = linkFrom(this, sel)
    // (suggesting: nothing of it goes, and the new text is put beside it)
    if (!gone.length || this.tracking) return opInsert(this, sel, text, { apart: true, link })
    const rest = normalize([...splitRuns(runs, a)[0], ...staying(runs, a, b, (r) => (r as Inline).tc?.k === 'del'), ...splitRuns(runs, b)[1]])
    const at = { pa, o: a + text.length }
    this.replace([pa], [this.withRuns(p, insertText(rest, a, text, undefined, this.defaultRun(p), link, lookOver(this, sel, link), standsAt(splitRuns(runs, a)[1][0])))], { a: at, f: at }, { label: 'type', apart: true, keep: [a, plen(runs) - b], want: true })
  }

  // ---------------------------------------------------------------- paint format

  /** copies the caret's character formatting; the next selection receives it */
  copyFormat() {
    if (this.painter) {
      this.painter = null
      this.onPainter?.(false)
      return
    }
    this.painter = this.formatHere()
    if (this.painter) this.onPainter?.(true)
  }

  /** the format copied with the keyboard: given as often as asked, until another one is copied */
  private copied: RunSet | null = null

  copyKeyFormat() {
    this.copied = this.formatHere() ?? this.copied
  }

  pasteKeyFormat() {
    const sel = this.input.sel()
    const set = this.copied ?? this.painter
    if (set && sel && !collapsed(sel)) this.paint(set)
  }

  private formatHere(): RunSet | null {
    // (of a selection, what its first character has)
    const sel = this.input.sel()
    const s = sel && ordered(this, sel)[0]
    const st = this.state(s && !collapsed(sel) ? { a: s, f: { ...s, o: s.o + 1 } } : sel)
    if (!st) return null
    return {
      b: st.b,
      i: st.i,
      u: st.u ? 'single' : 'none',
      strike: st.strike,
      // what the text has none of is painted as none: the target's style does not bring it back
      color: st.color ?? 'auto',
      hl: st.hl ?? 'none',
      va: st.va ?? 'baseline',
      sz: st.sz,
      font: st.font ? fontName(st.font) : undefined,
    } as RunSet
  }

  /** applies the copied formatting to the current selection (after the mouse is released) */
  applyPainter(): boolean {
    const set = this.painter
    const sel = this.input.readSel()
    if (!set || !sel || collapsed(sel)) return false
    this.painter = null
    this.onPainter?.(false)
    this.paint(set)
    return true
  }

  private paint(set: RunSet) {
    const s: Partial<RunStyle> = {}
    for (const [k, v] of Object.entries(set)) {
      if (k === 'font') (s as Record<string, unknown>).font = v ? cssFont(v as string) : undefined
      else if (k === 'u') (s as Record<string, unknown>).u = v
      else (s as Record<string, unknown>)[k] = v === null || v === 'auto' || v === 'none' || v === 'baseline' ? undefined : v
      if (k === 'hl' && v === 'none') s.shd = undefined
    }
    // a link keeps its own look: what the text copied has none of is not written as none on it, only its own setting goes
    const onLink = (run: RRun, d: object) =>
      linkOf(run) ? Object.fromEntries(Object.entries(d).map(([k, v]) => [k, v === 'auto' || v === 'none' && k === 'hl' || v === 'baseline' ? null : v])) : d
    this.format(s, set, { fit: onLink })
  }

  // ---------------------------------------------------------------- toolbar state

  /**
   * The marks that all of the text selected has: the buttons shown pressed, and what the next press takes off (a
   * selection that has a mark in part gets it whole, as in Word). Null: no text is selected, or not text alone.
   */
  private sharedMarks(sel: Sel): Marks | null {
    const [s, e] = ordered(this, sel)
    const [a, b] = [this.container(s.pa), this.container(e.pa)]
    // (of cells, and of text on both sides of a table: all of what a format goes to)
    const over = !a || a.list !== b?.list || a.list.slice(a.at, b.at).some((x) => x.t !== 'p') || this.wholeRange(s, e) ? this.formatParas(sel) : undefined
    if (over === null) return null
    // (a mark no run has voted on is not there; va: its value may be undefined)
    const all: Partial<Marks> = {}
    let text = false
    const marks = (): Marks | null => (text ? { b: false, i: false, u: false, strike: false, va: undefined, ...all } : null)
    // (read for each selection, a long one too: no list of its paragraphs is made, and it ends where nothing is shared)
    const paras = over?.pas
    const [first, last] = paras ? [0, paras.length - 1] : [a!.at, b!.at]
    for (let i = first; i <= last; i++) {
      const p = paras ? this.para(paras[i]) : a!.list[i]
      if (p?.t !== 'p' || p.pid === undefined || p.ro) return null
      const [from, to] = [i > first ? 0 : (over?.s ?? s).o, i < last ? Infinity : (over?.e ?? e).o]
      let o = 0
      for (const x of p.runs) {
        const at = o
        o += rlen(x as RRun)
        // (a picture takes no format, see `untaken`; a run does not vote on what it does not take, nor when it shows no glyph)
        const not = untaken(x as RRun)
        if (!not || o <= from || at >= to) continue
        text = true
        if (!showsText(x as RRun)) continue
        const m = marksOf(wholeLook((x as { s: RunStyle }).s))
        for (const k of ['b', 'i', 'u', 'strike'] as const) if (!not.includes(k)) all[k] = (all[k] ?? true) && m[k]
        if (!not.includes('va')) all.va = !('va' in all) || all.va === m.va ? m.va : undefined
        if (all.b === false && all.i === false && all.u === false && all.strike === false && 'va' in all && !all.va) return marks()
      }
    }
    return marks()
  }

  state(sel = this.input.sel(), { pendingList = false } = {}): FormatState | null {
    if (!sel) return null
    sel = this.input.placed(sel)
    const [s] = ordered(this, sel)
    const p = this.para(s.pa)
    if (!p) return null
    const first = this.lead(s.pa)!
    const run = runAt(p.runs as RRun[], collapsed(sel) ? s.o : s.o + (plen(p.runs as RRun[]) > s.o ? 1 : 0)) as (Inline & { t: 'text' }) | undefined
    // (beside a link: the look of what is typed there, while the link next to the caret is the one the link dialog changes)
    const look = collapsed(sel) ? ((lookTyped(this, s) ?? (p.caret && this.defaultRun(p))) as typeof run) : run
    const rs = wholeLook({ ...(look?.s ?? {}), ...(collapsed(sel) ? this.pend?.s ?? {} : {}) })
    const [, e] = ordered(this, sel)
    let img: FormatState['img']
    if (s.pa === e.pa && e.o === s.o + 1) {
      const [, right] = splitRuns(p.runs as RRun[], s.o)
      const x = right[0] as Inline | undefined
      // (the picture tools are for a picture the document holds)
      if (x?.t === 'img' && x.away === undefined && !x.hidden) img = { w: x.w, h: x.h, alt: x.alt, target: x.target, pa: s.pa, o: s.o, ...(x.held ? { held: x.held } : {}), ...(x.look?.rot && !x.group ? { rot: x.look.rot } : {}) }
    }
    return {
      before: p.ps.before ?? 0,
      after: p.ps.after ?? 0,
      line: (p.pd?.lineRule ? undefined : p.pd?.line) ?? (p.ps.lineRule === 'auto' || !p.ps.lineRule ? p.ps.line : undefined),
      link: (run as { href?: string } | undefined)?.href,
      inTable: s.pa.includes('.'),
      cells: this.cellState(sel),
      tracking: this.tracking,
      inChange: (() => {
        const [, e2] = ordered(this, sel)
        // (a page break is met by the caret on it: a selection that starts after it does not hold it)
        const caret = s.pa === e2.pa && s.o === e2.o
        return this.rowsChosen(false, sel).rows.size > 0 || changeSpans(p).some((x) => (x.brk ? caret && s.o === 0 && this.breakAt(s.pa) : s.pa === e2.pa ? x.a <= e2.o && s.o <= x.b : true))
      })(),
      img,
      ...(s.pa === e.pa && e.o === s.o + 1 && this.floating(p, s.o, s.pa) ? { float: { pa: s.pa, o: s.o } } : {}),
      ...((!collapsed(sel) && this.sharedMarks(sel)) || marksOf(rs)),
      color: rs.color,
      hl: rs.hl ?? rs.shd,
      sz: rs.sz ?? p.markSz ?? this.defaultSz,
      font: rs.font ?? p.markFont ?? this.defaultFont,
      align: p.ps.align ?? (p.ps.bidi ? 'right' : 'left'),
      style: p.sid,
      lst: pendingList ? listOf(first) : first.lst,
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
    if (this.batch) return
    if (this.heldBatch) {
      this.heldBatch.emitted = true
      return
    }
    const st = sel ? this.state(sel) : null
    this.onState?.(st)
    for (const fn of this.stateSubs) fn(st)
    this.onImage?.(st?.img ?? null)
    this.onFloat?.(st?.float ?? null)
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  onSelection(sel: Sel | null) {
    if (sel && this.pend && !this.input.composingAt(this.pend.at) && (sel.a.pa !== this.pend.at.pa || sel.a.o !== this.pend.at.o)) this.pend = null
    this.markCells(sel)
    this.emitState(sel)
  }

  /** the cells a selection takes whole (see `cellsTaken`) get a tint */
  private markCells(sel: Sel | null) {
    const root = this.input.root
    if (!root) return
    root.querySelectorAll('.de-cell-sel').forEach((el) => el.classList.remove('de-cell-sel'))
    // (a cell of a row cut by a page is shown in two parts)
    for (const { bi, cells } of sel ? this.cellsTaken(sel) : []) {
      for (const [ri, ci] of cells) for (const p of root.querySelectorAll(`[data-pa^="${bi}.${ri}.${ci}."]`)) p.closest('td')?.classList.add('de-cell-sel')
    }
  }
}

/** a block to be copied: of a ruby the text without the guide over it, as the browser copies it from the page */
function withoutGuides<B extends Block>(b: B): B {
  if (b.t === 'p') return b.runs.some((r) => r.t === 'ref' && r.ruby) ? { ...b, runs: b.runs.map((r) => (r.t === 'ref' && r.ruby ? { ...r, ruby: undefined } : r)) } : b
  if (b.t !== 'tbl') return b
  return { ...b, rows: b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: c.blocks.map(withoutGuides) })) })) }
}

/** the paragraphs of these blocks, those of tables one after the other */
const textBlocks = (blocks: Block[]): Block[] => blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => textBlocks(c.blocks))) : b.t === 'p' ? [b] : []))

/** whether two paragraphs are formatted alike as paragraphs */
const alikeLook = (a: Paragraph, b: Paragraph) => a.sid === b.sid && (a.from ?? a.pid) === (b.from ?? b.pid) && JSON.stringify(a.pd ?? {}) === JSON.stringify(b.pd ?? {})

/** a file as a data: URL */
const dataAddress = (file: Blob) =>
  new Promise<string>((resolve, reject) => {
    const read = new FileReader()
    read.onload = () => resolve(read.result as string)
    read.onerror = () => reject(read.error)
    read.readAsDataURL(file)
  })

/** the table of a paste that is one table of several cells, and nothing else but its caption (a single cell is text) */
function cellsOnly(items: PastedPara[]): PastedPara | undefined {
  const [item, ...more] = items.filter((p) => p.table || (!p.caption && p.runs.some((r) => r.t !== 'text' || r.text.trim())))
  return item?.table && !more.length && item.table.flat().length > 1 ? item : undefined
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
