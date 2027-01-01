/**
 * DOCX collaboration: operations on the main-thread paragraph model (DocxEditor),
 * which mirrors every change to the worker itself.
 *
 *  - `text`   splice inside one paragraph (typing, deleting, inline formatting) — merges
 *             character-wise with concurrent edits of the same paragraph
 *  - `paras`  contiguous paragraphs replaced (Enter, join, paste, paragraph formatting…) — merges with concurrent edits
 *             of them (see `mergeParas`); of two that give the same paragraphs another look, last writer wins
 *  - `blocks` top-level blocks replaced (tables)
 *  - `none`   nothing changed: only tells whose paragraphs an edit was of
 *  - `image` / `link`  package resources, shared by key (relationship ids differ per client)
 *  - `call`   other document-level worker calls (adding a built-in style, giving a style another look), run in hub order
 *  - `comment` a comment set / deleted (its range is marked in the text, shared with the text)
 */
import { cleanAddress, cleanAlt } from '../core/docx/away'
import { isBlockId } from '../core/docx/spec'
import { checkedComment, keptText, type DocComment } from '../core/comments'
import type { SrcRef, Block, ChangesLeft, DocxSettled, HFSetResult, Inline, PageSetResult, Paragraph, StyleInfo, TrackMark } from '../core/docx/types'
import { moveVerdict, resolveRuns } from '../react/docx/track'
import type { DocumentClient } from '../core/worker/client'
import type { CallsOf, Methods } from '../core/worker/protocol'
import type { DocState, DocxCommit, DocxEditor, SentReview } from '../react/docx/DocxEditor'
import { blocksOverParas, blocksOverText, goesInto, isWithin, movedIn, withoutEmpty, parasInBlocks, partsOverBlocks, startsOverBlocks, textOverBlocks, toldBy, writtenIn, type Span } from './docx-blocks'
import { hadOf } from './docx-brought'
import { both, isOfBoth, withTheirs } from './docx-both'
import { caretPast, placeIn, type Place } from './docx-caret'
import { across, parts, type Kept } from './docx-text'
import { domFromPos, paraRanges } from '../react/edit/input'
import { cutOf, mapByDiff, mergeParas, paraEdit, relooked, textEdit, untold, type Cut, type Look, type ParaEdit } from '../react/docx/merge'
import { notElsewhere } from '../react/docx/tables'
import { wholeBlocks, wholeParas, type Part } from '../react/docx/whole'
import { fieldUnits, normalize, plen, runsText, sliceRuns, splitRuns, stable, type Pos, type RRun, type Sel } from '../react/edit/rich'
import { watchHost } from './hosts'
import type { Adapter, ApplyResult } from './session'
import { applyComment, isCommentUndo, type CommentOp } from './comments'
import { withReviews, type ReviewOp } from './docx-moves'
import { checkScope, scopePast, type ReviewScope } from './docx-scope'
import { cutsOf, reviewSteps } from './docx-review'
import { givenRuns, namesOf } from '../react/docx/given'
import { keepCells, leftAsIs, mergedInto, type Into } from '../react/docx/cells'
import { mergeTable, readShape, sentShape, type SentShape } from '../react/docx/table-merge'
import { dict } from '../core/dict'

export interface DocxHost {
  editor: DocxEditor
  st: DocState
}

/** top-level block identity: paragraph id, table (regenerated id / original body item), or section break (the paragraph of the file that has it) */
export type BKey = { p: number } | { s: number } | { tid?: number; item?: number }

export type DocxOp =
  /** `over`: the edit replaced more than the op says, characters by the same ones (see `replacedAlike`); only told, for `hadOf`.
   * `into`: a merge of cells left the paragraph out, empty (`into` of `blocks`): it is put back after this one.
   * `look`, `given`, `kept`: see `Splice` of docx-text.ts */
  | { t: 'text'; pid: number; at: number; del: number; ins: Inline[]; over?: boolean; into?: number; look?: boolean; given?: string[]; kept?: Kept[]; }
  /**
   * `base`: the text of each paragraph of `before` as the op found it, by which a concurrent edit of their text is
   * carried into `next`. `over`: as above. `missed`: those of `before` another op wrote anew that this one was moved
   * past, made before its author had it: that text is not in `base` and `next`. Only told too. `into`: as above
   * `cuts`: what it replaced of the paragraphs, where `base` and `next` do not tell (a join of `ta` and `tax` that took
   * the first `ta`): see `Cut`. `look`: besides that it gave what it kept another look (one that replaced nothing did, of
   * both text and paragraphs where it does not say; 'none': it did not, bookmarks of the file went to them or from them),
   * and `given` the names of what that changed (see given.ts)
   */
  | { t: 'paras'; before: number[]; next: Paragraph[]; base?: string[]; over?: boolean; missed?: number[]; cuts?: Cut[]; look?: Look; given?: string[]; into?: number; }
  /**
   * `set`: the paragraphs of `before` the op wrote anew (a table pasted into a paragraph leaves its first half under
   * its id): they come as `next` has them. The other paragraphs it keeps stay as each editor has them.
   * `gone`: the paragraphs in the cells of the tables it takes away. An edit of one of them made meanwhile is not
   * independent of the op (see `touched`).
   * `moved`: where the text of the paragraphs it took apart or joined went: typing in them finds its place by that.
   * `cells`: what the cells of its tables hold is not of the op: the paragraphs in them stay as each editor has them (not
   * those of `set`), without it they come as `next` has them. `into`: those of `gone` that were empty and left out when
   * their cell was merged into another, with the paragraph of it they would follow: text put in one goes there. Those an
   * Undo takes out of a merged cell too, with the text they have: one that has another by now is put there.
   * `put`: those it put in the cells: an editor that has none of that id takes it from `next`
   * `was`: the tables it changed, as it found them, without what their cells hold: the change is what differs, and is made
   * on the table as each editor has it (see table-merge.ts). A table of `next` that was there and is not among them is
   * only one of the blocks around the change
   */
  | { t: 'blocks'; before: BKey[]; prev: BKey | null; next: Block[]; set?: number[]; gone?: number[]; moved?: Span[]; cells?: boolean; into?: Into[]; put?: number[]; was?: SentShape[] }
  /**
   * An edit of these paragraphs that changed nothing, or of which nothing was left to do by the time it was sent: the
   * others are only told of it, see `arrived`
   */
  | { t: 'none'; pids: number[] }
  | { t: 'image'; key: string; bytes: Uint8Array; ext: string; svg?: Uint8Array }
  | { t: 'link'; key: string; url: string }
  | { t: 'call'; method: string; args: unknown[] }
  /** accepts (or rejects) tracked moves, or all changes (`all`, restricted to `scope` when present), in the hub's order: see docx-moves.ts and docx-scope.ts. `rec`: what that did here */
  | { t: 'review'; moves: string[]; accept: boolean; all?: true; key?: string; scope?: ReviewScope; rest?: boolean; rec?: DocxOp[]; settled?: string[] }
  | CommentOp

/** a point in the document that survives structural edits: paragraph id, page-break part, offset */
export interface DPos {
  pid: number
  k: number
  o: number
}

export interface DocxPresence {
  k: 'docx'
  a: DPos
  f: DPos
}

/** where a paragraph removed on its own stood: its index in the body (tables around it), or in a cell of table `tbl` */
interface Home {
  index: number
  cell?: { tbl: BKey; ri: number; ci: number }
  prevT?: BKey
  nextT?: BKey
}

/**
 * How to undo one model change; `paras` with an empty `next` re-inserts `before` next to a paragraph it had as a
 * neighbour, else at its `home`.
 */
type Step =
  | { t: 'paras'; before: Paragraph[]; next: Paragraph[]; prev?: { pid: number; k: number }; after?: { pid: number; k: number }; home?: Home }
  | { t: 'blocks'; before: Block[]; next: Block[]; prev: BKey | null; at: number }
/** the steps of an op, undone in reverse order */
type Undo = Step[] | null

/**
 * What each call of a document is to a room. `read`: it changes nothing and is answered here. `mirrored`: its change to
 * the model is what is sent (`DocxEditor.onCommit`), not the call. `resource`: it becomes an op of its own. `call`: the
 * call itself is the op (see `SHARED_CALLS`). A method without an entry does not compile: a read taken for an edit is
 * refused while the room connects, and then sent to everybody and written into its history.
 */
const DOCX_CALLS = {
  'docx.start': 'read',
  'docx.convert': 'read',
  'docx.notes': 'read',
  'docx.changes': 'read',
  'docx.edit': 'mirrored',
  'docx.table': 'mirrored',
  'docx.image': 'resource',
  'docx.link': 'resource',
  'docx.style': 'call',
  'docx.styleSet': 'call',
  'docx.page': 'call',
  'docx.hf': 'call',
  'docx.settle': 'call',
} as const satisfies Record<CallsOf<'docx'>, 'read' | 'mirrored' | 'resource' | 'call'>
type SharedCall = { [K in keyof typeof DOCX_CALLS]: (typeof DOCX_CALLS)[K] extends 'call' ? K : never }[keyof typeof DOCX_CALLS]

// ---------------------------------------------------------------- ops as received
//
// An op arrives from the hub as another client wrote it, and every client in the room runs it. What it asks the
// worker to do is therefore checked here, by the receiver: a `call` op names one of the document-level edits
// `intercept` shares and nothing else. `open` with an address to fetch, `save`, a method of another format or
// arguments of another shape are refused, and the op is dropped (by every client alike, so they still agree).

const isObj = (x: unknown): x is Record<string, unknown> => typeof x === 'object' && x !== null && !Array.isArray(x)
/** a plain object holding only `keys` */
const only = (x: unknown, keys: readonly string[]): x is Record<string, unknown> => isObj(x) && Object.keys(x).every((k) => keys.includes(k))
const text = (x: unknown, max: number): x is string => typeof x === 'string' && x.length <= max
const scalar = (x: unknown) => x === null || typeof x === 'boolean' || (typeof x === 'number' && Number.isFinite(x)) || text(x, 255)

const CANON_STYLES: readonly unknown[] = ['normal', 'title', 'subtitle', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6']
const LOOK_KEYS = ['b', 'i', 'u', 'strike', 'color', 'sz', 'font', 'align', 'line', 'lineRule', 'before', 'after']
const PAGE_KEYS = ['w', 'h', 'mt', 'mr', 'mb', 'ml', 'cols', 'colGap']
const HF_KINDS = ['header', 'footer', 'firstHeader', 'firstFooter']
/** a header / footer part's XML, as an undo carries it */
const MAX_HF_XML = 4 * 1024 * 1024

const hfLine = (l: unknown) =>
  only(l, ['text', 'align', 'b', 'sz']) && text(l.text, 2000) && (l.align === undefined || text(l.align, 10)) && (l.b === undefined || typeof l.b === 'boolean') && (l.sz === undefined || typeof l.sz === 'number')

function hfSet(x: unknown): boolean {
  if (!only(x, ['parts', 'raw', 'titlePg'])) return false
  if (x.titlePg !== undefined && typeof x.titlePg !== 'boolean') return false
  if (x.parts !== undefined && !(only(x.parts, HF_KINDS) && Object.values(x.parts).every((lines) => Array.isArray(lines) && lines.length <= 20 && lines.every(hfLine)))) return false
  return x.raw === undefined || (only(x.raw, HF_KINDS) && Object.values(x.raw).every((xml) => text(xml, MAX_HF_XML)))
}

/** the worker calls a `call` op may name, each with the check of its arguments (the worker checks their values) */
const SHARED_CALLS: Record<string, (args: unknown[]) => boolean> = dict<Record<SharedCall, (args: unknown[]) => boolean>>({
  'docx.style': (a) => a.length === 1 && CANON_STYLES.includes(a[0]),
  'docx.styleSet': (a) => a.length === 2 && text(a[0], 255) && only(a[1], LOOK_KEYS) && Object.values(a[1]).every(scalar),
  'docx.page': (a) => a.length === 1 && only(a[0], PAGE_KEYS) && Object.values(a[0]).every((v) => typeof v === 'number' && Number.isFinite(v)),
  'docx.hf': (a) => a.length === 1 && hfSet(a[0]),
  'docx.settle': (a) => a.length === 2 && text(a[0], 60) && !!a[0] && (a[1] === null || typeof a[1] === 'boolean'),
})

/** whether a `call` op is one the document-level edits make: the method is shared, the arguments are its kind */
export function isSharedCall(method: unknown, args: unknown): method is keyof Methods {
  const check = typeof method === 'string' ? SHARED_CALLS[method] : undefined
  return !!check && Array.isArray(args) && check(args)
}

const IMAGE_EXT = /^[a-z0-9]{1,8}$/i

/** `x`: a list of blocks whose paragraphs and tables (those in cells too) have ids a client can have given them, or the file has */
function hasIds(x: unknown, inner = false): boolean {
  return (
    Array.isArray(x) &&
    x.every((b: unknown) => {
      if (!isObj(b)) return false
      if (b.t === 'p') return isBlockId(b.pid) && (b.from === undefined || isBlockId(b.from))
      if (b.t !== 'tbl') return true
      if ((b.tid !== undefined && !isBlockId(b.tid)) || (b.item !== undefined && !(Number.isSafeInteger(b.item) && (b.item as number) >= 0))) return false
      return (inner || b.tid !== undefined || b.item !== undefined) && Array.isArray(b.rows) && b.rows.every((r) => isObj(r) && Array.isArray(r.cells) && r.cells.every((c) => isObj(c) && hasIds(c.blocks, true)))
    })
  )
}

/**
 * Throws for an op that is not one a client makes: a resource / call op not of the shape `fetchRes` hands to the worker,
 * paragraphs or tables under another kind of id (the worker names the tables of the file by the negative ones).
 */
function checkOp(op: DocxOp): void {
  const bad = () => new Error(`Collaboration: operation refused (${String((op as { method?: unknown }).method ?? op.t).slice(0, 40)})`)
  if (op.t === 'call') {
    if (!isSharedCall(op.method, op.args)) throw bad()
  } else if (op.t === 'image') {
    if (!text(op.key, 200) || !(op.bytes instanceof Uint8Array) || typeof op.ext !== 'string' || !IMAGE_EXT.test(op.ext) || (op.svg !== undefined && !(op.svg instanceof Uint8Array))) throw bad()
  } else if (op.t === 'link') {
    if (!text(op.key, 200) || !text(op.url, 8192)) throw bad()
  } else if (op.t === 'comment') {
    if (!text(op.cid, 100) || (op.c !== null && checkedComment(op.c)?.id !== op.cid) || (op.kept !== undefined && op.kept !== true)) throw new Error('Invalid comment')
  } else if (op.t === 'review') {
    if (
      typeof op.accept !== 'boolean' ||
      !Array.isArray(op.moves) ||
      op.moves.length > 10_000 ||
      !op.moves.every((m) => text(m, 10_000)) ||
      (op.all !== undefined && op.all !== true) ||
      (op.all ? !text(op.key, 60) || !op.key : op.key !== undefined) ||
      (op.scope !== undefined && (!op.all || !checkScope(op.scope))) ||
      (op.rest !== undefined && (!op.all || typeof op.rest !== 'boolean'))
    )
      throw bad()
  } else if ((op.t === 'paras' || op.t === 'blocks') && !hasIds(op.next)) throw bad()
}

/** the paragraphs that steps of an op changed */
const pidsIn = (steps: Step[]) => steps.flatMap((s) => (s.t === 'paras' ? [...s.before, ...s.next].flatMap((p) => (p.pid !== undefined ? [p.pid] : [])) : []))

type CallOp = Extract<DocxOp, { t: 'call' }>
/** accept / reject all: done at once and taken back exactly, which no other call is */
const isSettle = (op: DocxOp | null): op is CallOp => op?.t === 'call' && op.method === 'docx.settle'

/** a call, and what the engine answered it */
type Shown = [op: CallOp, result: unknown]

/** what a review of all changes did in the file; `back`: that it was taken back at once, since it was `undone` */
interface InFile {
  res: DocxSettled | null
  back: DocxSettled | null
  undone?: boolean
}

/** the reviews asked for here, as the editor knows them (also of a session before: the op goes over to the next one) */
const asked = new WeakMap<DocxOp, SentReview>()

/** the paragraphs and tables of `blocks`, with their text: what a place in them goes by */
const shapeOf = (blocks: Block[]): string =>
  JSON.stringify(blocks, (_, v) => (v && typeof v === 'object' && 't' in v ? (v.t === 'p' ? [v.pid, v.pb, runsText(v.runs)] : v.t === 'tbl' ? [v.item ?? ['new', v.tid], v.rows.map((r: Table['rows'][number]) => r.cells.map((c) => c.blocks))] : [v.t, v.sid]) : v))

export const bkey = (b: Block): BKey | null =>
  b.t === 'p' ? (b.pid !== undefined ? { p: b.pid } : null) : b.t === 'tbl' ? { tid: b.tid, item: b.item } : b.from !== undefined ? { s: b.from } : null

function matches(b: Block | undefined, k: BKey): boolean {
  if (!b) return false
  if ('p' in k) return b.t === 'p' && b.pid === k.p
  if ('s' in k) return b.t === 'sect' && b.from === k.s
  return b.t === 'tbl' && ((k.tid !== undefined && b.tid === k.tid) || (k.item !== undefined && b.item === k.item))
}

type Table = Extract<Block, { t: 'tbl' }>

const uniq = (xs: number[]) => [...new Set(xs)]
/** the paragraphs in the cells of a table */
const parasOf = (t: Table) => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined)))

/** `x` with its resource tag `prop` set to `key` (none: without one) */
function keyed<T extends object>(x: T, prop: 'ck' | 'lck', key: string | undefined): T {
  const has = (x as Record<string, unknown>)[prop]
  if (has === key) return x
  const { [prop]: _gone, ...rest } = x as Record<string, unknown>
  return (key === undefined ? rest : { ...rest, [prop]: key }) as T
}

/** paragraph ids inside blocks (table cells included) */
function pidsOf(blocks: Block[], out: number[] = []): number[] {
  for (const b of blocks) {
    if (b.t === 'p' && b.pid !== undefined) out.push(b.pid)
    else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) pidsOf(c.blocks, out)
  }
  return out
}

// ---------------------------------------------------------------- run diff / splice

/** (`stable`: a letter typed here and the text around it, which came from the room, have their properties in other orders) */
function atomKey(r: Inline): string {
  if (r.t !== 'text') return stable(r)
  const { text: _t, ...rest } = r
  return stable(rest)
}

/** single replaced range between two run lists (common prefix / suffix, formatting included) */
export function diffRuns(a: Inline[], b: Inline[]): { at: number; del: number; ins: Inline[] } | null {
  // (the runs that are the very same at both ends, but for the one next to what changed, are not looked at)
  const least = Math.min(a.length, b.length)
  let head = 0
  while (head < least && a[head] === b[head]) head++
  if (head === a.length && head === b.length) return null
  let tail = 0
  while (tail < least - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++
  head = Math.max(0, head - 1)
  tail = Math.max(0, tail - 1)
  const before = plen(a.slice(0, head) as RRun[])
  // one entry per UTF-16 unit (what offsets count), formatting included
  const units = (runs: Inline[]) => {
    const out: string[] = []
    for (const r of runs) {
      const k = atomKey(r)
      if (r.t === 'text') for (let i = 0; i < r.text.length; i++) out.push(k + '\u0000' + r.text[i])
      else out.push(k)
    }
    return out
  }
  const x = units(a.slice(head, a.length - tail))
  const y = units(b.slice(head, b.length - tail))
  let pre = 0
  while (pre < x.length && pre < y.length && x[pre] === y[pre]) pre++
  if (pre === x.length && pre === y.length) return null
  // (a surrogate pair is replaced whole, as in `textDiff`: a half sent alone takes its own look when applied)
  if (/[\uD800-\uDBFF]$/.test(x[pre - 1] ?? '')) pre--
  let suf = 0
  while (suf < x.length - pre && suf < y.length - pre && x[x.length - 1 - suf] === y[y.length - 1 - suf]) suf++
  if (/[\uDC00-\uDFFF]$/.test(x[x.length - suf] ?? '')) suf--
  const [, rest] = splitRuns(b.slice(head, b.length - tail) as RRun[], pre)
  const [mid] = splitRuns(rest, y.length - pre - suf)
  return { at: before + pre, del: x.length - pre - suf, ins: mid as Inline[] }
}

/** the same of an edit of one paragraph that left only `keep` characters in place: that is which of equal ones it was of */
function editedAt(before: Paragraph, next: Paragraph, keep?: [head: number, tail: number]) {
  const d = diffRuns(before.runs, next.runs)
  const [cut] = (d && keep && cutOf([before], [next], keep)) ?? []
  if (!cut) return d
  const [at, del, n] = cut
  const ins = sliceRuns(next.runs as RRun[], at, at + n) as Inline[]
  return diffRuns(spliceRuns(before.runs, at, del, ins), next.runs) ? d : { at, del, ins }
}

/**
 * The field marks (and instructions) of `before` that the edit `d` leaves where they were, though its one range is over
 * them: an edit made at the same time is not to take them for deleted and put in anew, which would give a field two of one
 */
function keptMarks(before: Inline[], d: { at: number; del: number; ins: Inline[] }): Kept[] {
  if (!d.del || !d.ins.length) return []
  const marks = fieldUnits(before as RRun[])
  if (!marks.size) return []
  const out: Kept[] = []
  /** where each shape of the new text stands, and how many of those places are behind the last one kept */
  const put = new Map<string, { at: number[]; next: number }>()
  let o = 0
  for (const r of d.ins) {
    if (r.t === 'shape') {
      const key = atomKey(r)
      let places = put.get(key)
      if (!places) put.set(key, (places = { at: [], next: 0 }))
      places.at.push(o)
    }
    o += plen([r as RRun])
  }
  let from = 0
  let to = 0
  for (const r of sliceRuns(before as RRun[], d.at, d.at + d.del) as Inline[]) {
    const places = marks.has(d.at + from) ? put.get(atomKey(r)) : undefined
    while (places && places.next < places.at.length && places.at[places.next] < to) places.next++
    const at = places?.at[places.next]
    if (at !== undefined) {
      const last = out[out.length - 1]
      if (last && last[0] + last[2] === from && last[1] + last[2] === at) last[2]++
      else out.push([from, at, 1])
      to = at + 1
    }
    from += plen([r as RRun])
  }
  return out
}

export function spliceRuns(runs: Inline[], at: number, del: number, ins: Inline[]): Inline[] {
  const n = plen(runs as RRun[])
  const a = Math.max(0, Math.min(at, n))
  const d = Math.max(0, Math.min(del, n - a))
  const [left, rest] = splitRuns(runs as RRun[], a)
  const [, right] = splitRuns(rest, d)
  // alike neighbours join, as a local edit leaves them: a word typed by the other side arrives one character at a time,
  // and each run left apart would be written as a revision of its own. But not text of two paragraphs of the file, joined
  // by now: converted again, it may turn out to be kept apart by a point of the one (a bookmark, a move range), which
  // the runs of an op do not say yet; joined here, this copy alone would save the two as one run.
  const pieces: RRun[][] = []
  let of: number | undefined
  for (const r of [...(left as Inline[]), ...ins, ...(right as Inline[])] as RRun[]) {
    const from = (r.src as SrcRef | undefined)?.[0]
    if (!pieces.length || (from !== undefined && of !== undefined && from !== of)) pieces.push([])
    pieces[pieces.length - 1].push(r)
    of = from ?? of
  }
  return pieces.flatMap((x) => normalize(x)) as Inline[]
}

// ---------------------------------------------------------------- a change of paragraphs and a change of their text

/** between the page-break parts of one paragraph, as its text */
const SEP = '\n'

type Paras = Extract<DocxOp, { t: 'paras' }>
type Text = Extract<DocxOp, { t: 'text' }>

const editOf = (op: Paras) => paraEdit(op.before, op.base, op.next, op.cuts, op.look, op.given)
/** whether an op only gives paragraphs bookmarks and comments of the file, or takes them away */
const isMarks = (op: DocxOp): boolean => op.t === 'paras' && op.look === 'none'

/** `op` making the change `e` of it, moved past another; the op it is made from only gives what is told of it */
function parasOp(e: ParaEdit, op?: Paras): Paras {
  const { cuts: _c, look: _l, given: _g, ...rest } = op ?? { t: 'paras' as const }
  return { ...rest, before: e.before, next: e.next, base: e.base, ...(untold(e) ? { cuts: e.cuts } : {}), ...(e.look ? { look: e.look } : {}), ...(e.look && e.given ? { given: e.given } : {}) }
}

/** what the op of the edit `c` says of it besides its texts (`before`, `next`: with the other parts of its paragraphs, see `whole`) */
function replacedBy(before: Paragraph[], next: Paragraph[], c: Extract<DocxCommit, { kind: 'paras' }>): Pick<Paras, 'cuts' | 'look' | 'given'> {
  let cuts = cutsOf(before, next, c)
  // (text taken out in several paragraphs, tracked deletions accepted: which of equal characters, their look tells)
  if (!cuts && before.length === next.length) {
    const gone = before.map((p, i) => diffRuns(p.runs, next[i].runs))
    let from = 0
    const each = before.flatMap((p, i): Cut[] => {
      const [d, start] = [gone[i], from]
      from += plen(p.runs as RRun[]) + 1
      return d ? [[start + d.at, d.del, 0]] : []
    })
    if (gone.every((d) => !d?.ins.length)) cuts = each
  }
  const e = paraEdit(before.map((p) => p.pid!), before.map((p) => runsText(p.runs as RRun[])), next, cuts)
  if (!e) return {}
  const names = new Set<string>()
  const look = relooked(before, next, e.cuts, names) ?? (!e.cuts.length && onlyMarks(before, next) ? 'none' : undefined)
  const given = look && namesOf(names)
  return { ...(untold(e) ? { cuts: e.cuts } : {}), ...(look ? { look } : {}), ...(given?.length ? { given } : {}) }
}

/** the text op `op` as a change of the paragraphs of `e`, which has its paragraph once (a page break does not cut it) */
function typedIn(op: Text, e: ParaEdit): ParaEdit | undefined {
  const i = e.before.indexOf(op.pid)
  if (i < 0 || e.before.includes(op.pid, i + 1)) return undefined
  const r = textEdit(op.pid, e.base[i], op.at, op.del, op.ins, op.over === true, op.given)
  if (!op.kept || !r.cuts.length || op.at + op.del > e.base[i].length) return r
  let grown = 0
  const cuts = parts(op).map((p): Cut => {
    const cut: Cut = [p.at - grown, p.del, plen(p.ins as RRun[])]
    grown += cut[2] - cut[1]
    return cut
  })
  return { ...r, cuts: cuts.filter(([, del, ins]) => del || ins) }
}

/**
 * A change of paragraphs (Enter, a paste of lines, a style or list change) made while someone typed in one of them:
 * `next` is the paragraphs as the change left them, without that typing. The typing (`prior`, sequenced first) is
 * made in `next` too, where its place is now. Needs `base`; an op without it (an older version) wins over the typing.
 * `seen`: see `Adapter.transform`.
 */
function parasOverText(op: Paras, prior: Text, seen = false): DocxOp | null {
  if (!op.before.includes(prior.pid)) return op
  const e = editOf(op)
  const typed = e && typedIn(prior, e)
  const r = typed && mergeParas(e, typed, seen)
  return r === undefined ? missing(op, [prior.pid]) : r && parasOp(r, op)
}

/** `op`, moved past one that wrote the paragraphs `pids` anew: see `DocxOp.missed` */
function missing(op: Extract<DocxOp, { t: 'paras' }>, pids: number[]): DocxOp {
  const had = Array.isArray(op.missed) ? op.missed : []
  const missed = uniq([...had, ...op.before.filter((pid) => pids.includes(pid))])
  return missed.length > had.length ? { ...op, missed } : op
}

/**
 * A change of paragraphs made while another changed some of the same (`prior`, sequenced first): both are made, see
 * `mergeParas`. Null: `prior` did all of it (both joined the same two). `seen`: see `Adapter.transform`.
 */
function parasOverParas(op: Paras, prior: Paras, seen: boolean): DocxOp | null {
  const theirs = new Set(prior.before)
  if (!op.before.some((pid) => theirs.has(pid))) return op
  const mine = editOf(op)
  const other = mine && editOf(prior)
  const r = other && mergeParas(mine, other, seen)
  return r === undefined ? parasInstead(op, prior) : r && parasOp(r, op)
}

/**
 * The same where one of the two does not say what it found (an older version): `op` is the one that stays. When `prior`
 * took away all of its paragraphs (a join, another change of them), nothing of them is left to change, but the
 * paragraphs it makes are new, and what is typed in them comes in later ops: they go after the paragraph that took in
 * the text of the ones taken away (the last of `prior.next`), as a change of top-level blocks that replaces nothing.
 */
function parasInstead(op: Paras, prior: Paras): DocxOp {
  const gone = new Set(prior.before.filter((pid) => !prior.next.some((p) => p.pid === pid)))
  if (!op.before.length || !op.before.every((pid) => gone.has(pid))) {
    const texts = (ps: Paragraph[]) => ps.map((p) => runsText(p.runs as RRun[])).join(SEP)
    // (a style or list change: the text is as it was)
    return prior.over || prior.base?.join(SEP) !== texts(prior.next) ? missing(op, prior.before) : op
  }
  const made = op.next.filter((p) => p.pid !== undefined && !op.before.includes(p.pid))
  const into = prior.next[prior.next.length - 1]?.pid
  if (!made.length || into === undefined) return op
  return { t: 'blocks', before: [], prev: { p: into }, next: made }
}

/**
 * Text typed in a paragraph that a change of paragraphs sequenced first (`prior`) split, joined or wrote again: the
 * typing goes to the paragraph of `prior.next` its place is in now (after an Enter before it: the new paragraph). Text
 * deleted, or given another look, on both sides of an Enter is so in both paragraphs: a change of the two. Null:
 * nothing of it is left to do.
 */
function textOverParas(op: Text, prior: Paras, seen: boolean): DocxOp | null {
  const e = editOf(prior)
  const typed = e && typedIn(op, e)
  const r = typed && mergeParas(typed, e, seen)
  if (r === undefined) return prior.next.some((p) => p.pid === op.pid) ? op : null
  if (!r) return null
  // (a paragraph a page break cuts is changed as a whole)
  if (r.before.length > 1 || r.next.length > 1 || r.cuts.length + (r.look ? 1 : 0) !== 1 || (r.look && !Array.isArray(r.look))) return parasOp(r)
  const [at, del, ins] = Array.isArray(r.look) ? [r.look[0], r.look[1] - r.look[0], r.look[1] - r.look[0]] : r.cuts[0]
  const put = sliceRuns(r.next[0].runs as RRun[], at, at + ins) as Inline[]
  // (typed over text of which only the same characters are left: not those with another look)
  const over = !r.look && del > 0 && runsText(put as RRun[]) === r.base[0].slice(at, at + del)
  const { look: _l, kept: _k, given, ...rest } = op
  return { ...rest, pid: r.before[0], at, del, ins: put, ...(over ? { over } : {}), ...(r.look ? { look: true, ...(given ? { given } : {}) } : {}) }
}

/** farther on than any text goes: what a peer says is there is not counted past it */
const FAR = 2 ** 31
const inReach = (op: Text): Text => (op.at <= FAR && op.del <= FAR ? op : { ...op, at: Math.min(op.at, FAR), del: Math.min(op.del, FAR) })

/** A change of paragraphs that a change of blocks sequenced first took apart or joined: see `parasInBlocks` */
function parasOverBlocks(op: Extract<DocxOp, { t: 'paras' }>, prior: Extract<DocxOp, { t: 'blocks' }>): DocxOp | null {
  const { cut, gone, text, to } = parasInBlocks(op, prior)
  const made = to === undefined ? [] : op.next.filter((p) => p.pid !== undefined && !op.before.includes(p.pid))
  if (made.length) return { t: 'blocks', before: [], prev: { p: to! }, next: made }
  if (text !== undefined) return text
  const left = cut.reduce<DocxOp | null>((o, x) => (o?.t === 'paras' ? parasOverText(o, x) : o), op)
  return left?.t === 'paras' && gone ? gone.reduce<Paras | null>((o, pid) => o && without(o, pid), left) : left
}

/** two changes of which one or both are of blocks, where `both` is the one that knows how; undefined: it does not */
function putTogether(op: DocxOp, prior: DocxOp, seen: boolean): DocxOp | null | undefined {
  if (op.t === 'blocks' && prior.t === 'blocks') return both(op, prior, seen) as DocxOp | null | undefined
  const [blocks, other] = op.t === 'blocks' ? [op, prior] : prior.t === 'blocks' ? [prior, op] : []
  if (!blocks || (other?.t !== 'text' && other?.t !== 'paras')) return undefined
  const x = other.t === 'paras' ? editOf(other) : other
  if (!x || !isOfBoth(blocks, x, (e) => isWithin(blocks, e))) return undefined
  const r = op === blocks ? both(op, x, seen) : both(x, blocks, seen)
  return r && !('t' in r) ? parasOp(r, op.t === 'paras' ? op : undefined) : r
}

/** `op` without paragraph `pid`, which is not there any more, where the op has it with nothing in it; null: that was all */
function without(op: Paras, pid: number): Paras | null {
  const [i, j] = [op.before.indexOf(pid), op.next.findIndex((p) => p.pid === pid)]
  if (i < 0 || j < 0 || op.base?.[i] !== '' || plen(op.next[j].runs as RRun[])) return op
  if (op.before.length === 1) return null
  const at = op.base.slice(0, i).reduce((n, t) => n + t.length + 1, 0)
  const cuts = op.cuts?.map(([x, del, ins]): Cut => [x > at ? x - 1 : x, del, ins])
  const but = <T>(list: T[], k: number) => list.filter((_, n) => n !== k)
  return { ...op, before: but(op.before, i), base: but(op.base, i), next: but(op.next, j), ...(cuts ? { cuts } : {}) }
}

/** `op`, an edit of paragraph `pid`, after a merge of cells that left it out: see `into` of `DocxOp` */
function intoMerged<T extends Extract<DocxOp, { t: 'text' | 'paras' }>>(op: T, pid: number, prior: Extract<DocxOp, { t: 'blocks' }>): T {
  const to = toldBy(prior).into.get(pid)?.[1]
  return to === undefined ? op : { ...op, into: to }
}

/** the text of paragraph `pid` as a change of paragraphs found it (its page-break parts as lines); undefined: not in it */
function foundIn(op: Extract<DocxOp, { t: 'paras' }>, pid: number): string | undefined {
  const parts = op.base?.filter((_, i) => op.before[i] === pid)
  return parts?.length ? parts.join(SEP) : undefined
}

/** the join of paragraphs an op is, for the editor's history: those that went, and the one that took them in with its text before */
function joinOf(op: DocxOp): { gone: number[]; pid: number; text: string } | undefined {
  if (op.t !== 'paras') return undefined
  const kept = uniq(op.next.map((p) => p.pid!))
  const text = kept.length === 1 ? foundIn(op, kept[0]) : undefined
  return text === undefined ? undefined : { gone: uniq(op.before).filter((pid) => pid !== kept[0]), pid: kept[0], text }
}

const sameProps = (a: Paragraph, b: Paragraph) =>
  a.pid === b.pid &&
  a.from === b.from &&
  a.sid === b.sid &&
  !!a.pb === !!b.pb &&
  // (the page break before a part: a tracked change on it, accepted or rejected, changes nothing else)
  stable(a.br ?? null) === stable(b.br ?? null) &&
  // (and a change of the paragraph mark: an operation says it with the paragraphs, not as a change of their text)
  stable(a.end ?? null) === stable(b.end ?? null) &&
  stable(a.pd ?? null) === stable(b.pd ?? null) &&
  stable(a.ps) === stable(b.ps) &&
  stable(a.orig ?? null) === stable(b.orig ?? null)

/** whether all a change did is give paragraphs bookmarks and comments of the file, or take them away */
const onlyMarks = (before: Paragraph[], next: Paragraph[]) =>
  before.length === next.length && before.every((p, i) => sameProps({ ...p, orig: next[i].orig }, next[i])) && !before.every((p, i) => sameProps(p, next[i]))

// ---------------------------------------------------------------- adapter

/**
 * Documents whose editor a session drives at this moment (its commits are not local ops). Of the document and not of one
 * adapter: a session closed in the middle of a batch applies the rest of it when the editor tells the next one already.
 */
const driven = new WeakSet<DocumentClient>()

export class DocxCollab implements Adapter<DocxOp> {
  private host?: DocxHost
  /** resource key → this client's value ({ rid, path } for images, link key for links) */
  private res = new Map<string, { rid: string; path: string } | string>()
  /** this client's rid / link key → resource key */
  private resKey = new Map<string, string>()
  private results = new WeakMap<DocxOp, unknown>()
  /** what a call shows, where some of ours that come after it were made again (see `runCalls`) */
  private shows = new WeakMap<DocxOp, { first: Shown[]; then: Shown[] }>()
  /** accepts / rejects of all changes that are done in the file and are not applied: taken back when the task ends */
  private loose = new Set<CallOp>()
  /** … which are done one after the other */
  private turn: Promise<unknown> = Promise.resolve()
  private snap: { a: Place; f: Place; focused: boolean; all: boolean; order: number } | null = null
  /** a collaborator's op → the batch it came in, and the ops sequenced before it that its author had not seen */
  private merges = new WeakMap<DocxOp, { ops: DocxOp[]; prior: DocxOp[]; sent: DocxOp[] }>()
  /** the model was changed since the last `settled` */
  private touchedModel = false
  private site = 0
  private counter = 0
  /** the ops the worker refused, with what it said */
  private refused = new WeakMap<DocxOp, unknown>()
  /** the comments that changed, or are about to, in this room, as the worker has them once it did all it was asked (null: deleted) */
  private notes = new Map<string, DocComment | null>()
  private offHost?: () => void
  /** ends the wait of `ready` */
  private given?: () => void
  /** sends presence (set by the session owner) */
  onPresence?: (p: DocxPresence) => void
  private lastPresence = ''
  private raf = 0

  /** registers a local op the editor already applied */
  push?: (op: DocxOp, undo: Undo) => void
  /** shares a local op through the session (applied by `apply`) */
  submit?: (op: DocxOp) => Promise<unknown>
  /** takes back a local op that waits to be sent (see `CollabSession.withdraw`) */
  withdraw?: (which: (op: DocxOp) => boolean) => boolean
  /** takes back the last local ops, not sent (see `CollabSession.takeBack`) */
  takeBack?: (which: (op: DocxOp) => boolean) => boolean
  /** while a review is applied: what it does, written on it instead of being shared */
  private made?: { ops: DocxOp[]; steps: Step[] }
  /** while one that was undone is taken back: what does that, to be sent right behind it */
  private behind?: { op: DocxOp; undo: unknown }[]
  /** while replaying unsent local edits right after our own room-ordered reviewAll: record them anew in undo history */
  private rerecord = false
  /** last re-recorded history step key (so multi-op steps group and distinct edit/undo/redo steps never collide) */
  private lastRerecordStep = ''
  /** local op → whether it came from a normal edit, undo, or redo, and its original editor step id */
  private opTag = new WeakMap<DocxOp, { kind: 'edit' | 'undo' | 'redo'; step: number; of?: number }>()
  readonly amends = true

  /** the comments as this copy has them, and has told who shows them: what a comment set here is compared with */
  private read = new Map<string, DocComment | null>()
  private offRead?: () => void

  constructor(private client: DocumentClient) {}

  private readComments() {
    this.offRead = this.client.on('comment', ({ id, c }) => void this.read.set(id, c))
    // (which also has the worker tell of each change from here on)
    this.client.direct('comments.list').then(
      (all) => all.forEach((c) => this.read.has(c.id) || this.read.set(c.id, c)),
      () => {},
    )
  }

  /** whether `c` has the text and the mentions the comment has here */
  private keeps(c: DocComment | null): boolean {
    const now = c && this.read.get(c.id)
    return !!now && now.text === c.text && JSON.stringify(now.mentions ?? []) === JSON.stringify(c.mentions ?? [])
  }

  // ---------------------------------------------------------------- wiring

  ready(): Promise<void> {
    this.readComments()
    return new Promise((resolve) => {
      this.given = resolve
      this.offHost = watchHost<DocxHost>(this.client, 'docx', (h) => {
        if (this.host?.editor === h.editor) return
        this.unbind()
        this.host = h
        h.editor.onCommit = (c) => this.onCommit(c)
        h.editor.shareReview = (moves, accept, sent, all) => {
          const op: DocxOp = all ? { t: 'review', moves: [], accept, all: true, key: all.key, scope: all.scope, rest: !!all.rest } : { t: 'review', moves, accept }
          asked.set(op, sent)
          return this.submit!(op)
        }
        h.editor.takeReview = (sent) => this.withdraw!((op) => asked.get(op) === sent)
        h.editor.takeStep = (step) => {
          const is = (op: DocxOp) => {
            const tag = this.opTag.get(op)
            return tag?.kind === 'edit' && tag.step === step
          }
          // (the selection after it is the one before the step: none is kept through it)
          const { snap, touchedModel } = this
          const done = !!this.takeBack?.(is)
          this.snap = snap
          this.touchedModel = touchedModel
          return done
        }
        h.editor.withTheirs = withTheirs
        this.allocPids()
        resolve()
      })
      if (typeof document !== 'undefined') document.addEventListener('selectionchange', this.onSel)
    })
  }

  /** gives this client its own range of paragraph / table ids */
  setSite(site: number) {
    this.site = site
    this.allocPids()
  }

  private allocPids() {
    const ed = this.host?.editor
    if (!ed || !this.site) return
    const base = 2_000_000_000 + this.site * 10_000_000
    if (ed.nextPid < base || ed.nextPid >= base + 10_000_000) ed.nextPid = base
    // (changes taken up from a page before hold the ids it gave: after a restart the hub may give its site again)
    for (const pid of pidsOf(this.host!.st.blocks)) if (pid >= ed.nextPid && pid < base + 10_000_000) ed.nextPid = pid + 1
  }

  private unbind() {
    if (this.host) this.host.editor.onCommit = this.host.editor.shareReview = this.host.editor.takeReview = this.host.editor.takeStep = undefined
  }

  dispose() {
    this.offHost?.()
    this.offRead?.()
    // (closed before the document was shown: what waits for that would wait for good, and the next session for it)
    this.given?.()
    this.unbind()
    if (typeof document !== 'undefined') document.removeEventListener('selectionchange', this.onSel)
    if (this.raf) cancelAnimationFrame(this.raf)
  }

  writing(): boolean {
    return !!this.host?.editor.busy
  }

  /** see `AnyAdapter.mark`: the ids are not in the file, and the others name the paragraphs by them (one typed again in place of one deleted has another) */
  mark(): Promise<string | undefined> {
    const ids = this.host ? JSON.stringify([pidsOf(this.st.blocks), this.st.blocks.map(bkey)]) : ''
    return this.client.direct('collab.digest').then((d) => (d === null ? undefined : `${d} ${ids}`))
  }

  /** see `AnyAdapter.watch` (not what a session still applies itself: see `drive`) */
  watch(fn: () => void): () => void {
    let host: DocxHost | undefined
    const told = () => void (driven.has(this.client) || fn())
    const off = watchHost<DocxHost>(this.client, 'docx', (h) => {
      host = h
      h.editor.onCommit = told
    })
    return () => {
      off()
      if (host?.editor.onCommit === told) host.editor.onCommit = undefined
    }
  }

  captures(method: keyof Methods): boolean {
    if (method === 'comments.set') return true
    // paragraph / table writes mirror model changes (captured by DocxEditor.onCommit)
    const is = (DOCX_CALLS as Partial<Record<keyof Methods, string>>)[method]
    return !driven.has(this.client) && (is === 'resource' || is === 'call')
  }

  /** client.call interceptor: package resources and document-level calls become ops */
  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined {
    if (!this.submit || !this.captures(method)) return undefined
    switch (method) {
      case 'comments.set': {
        const c = args[1] as CommentOp['c']
        return this.submit({ t: 'comment', cid: args[0] as string, c, ...(this.keeps(c) ? { kept: true as const } : {}) })
      }
      case 'docx.image': {
        const bytes = new Uint8Array((args[0] as ArrayBuffer).slice(0))
        const svg = args[2] ? new Uint8Array((args[2] as ArrayBuffer).slice(0)) : undefined
        return this.submit({ t: 'image', key: this.key(), bytes, ext: args[1] as string, ...(svg ? { svg } : {}) })
      }
      case 'docx.link':
        return this.submit({ t: 'link', key: this.key(), url: args[0] as string })
    }
    return this.submit({ t: 'call', method, args })
  }

  private key() {
    return `${this.site}:${++this.counter}:${Math.random().toString(36).slice(2, 7)}`
  }

  // ---------------------------------------------------------------- model helpers

  private get st() {
    return this.host!.st
  }

  private get ed() {
    return this.host!.editor
  }

  private whole(before: Paragraph[], next: Paragraph[]) {
    return wholeParas(this.st.blocks, before, next, (pid) => this.locate(pid))
  }

  private wholeBlocks(bi: number, before: Block[], next: Block[]) {
    return wholeBlocks(this.st.blocks, bi, before, next)
  }

  /** every block of paragraph `pid` (page-break parts) with its address */
  private locate(pid: number): Part[] {
    return this.ed.locate(pid)
  }

  private topIndex(k: BKey): number {
    return this.st.blocks.findIndex((b) => matches(b, k))
  }

  /**
   * The index of the last block of the one `k` names: a paragraph a page break cuts is several blocks, and what comes
   * after it goes after its last part (after the first, it cut the paragraph in two)
   */
  private topEnd(k: BKey): number {
    let i = this.topIndex(k)
    if (i < 0) return i
    while (i + 1 < this.st.blocks.length && matches(this.st.blocks[i + 1], k)) i++
    return i
  }

  /** contiguous paragraph addresses from the first block of pids[0], following `pids` */
  private region(pids: number[]): string[] | null {
    const want = new Set(pids)
    for (const pid of pids) {
      const loc = this.locate(pid)[0]
      if (!loc) continue
      const pas: string[] = []
      for (let i = loc.index; i < loc.list.length; i++) {
        const b = loc.list[i]
        if (b.t !== 'p' || b.pid === undefined || !want.has(b.pid)) break
        pas.push(loc.pa.replace(/\d+$/, String(i)))
      }
      return pas
    }
    return null
  }

  // ---------------------------------------------------------------- resources
  //
  // A link's or a picture's relationship id is made from what it leads to (see `OpcPackage.addRel`): the same on every
  // client. Ops still name the resource op that made it (`lck` / `ck`), for clients whose ids were counted (older ones,
  // and rooms whose log they wrote): a run is mapped to the id this client has for that op.

  private remap<T extends Block | Inline>(x: T): T {
    if (x.t === 'p') return { ...x, runs: x.runs.map((r) => this.remap(r)), ...(x.br ? { br: this.remapLink(x.br) } : {}) }
    if (x.t === 'tbl') return { ...x, rows: x.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map((b) => this.remap(b)) })) })) }
    if (x.t === 'sect') return x
    let out: Inline = x
    if (out.t === 'img') {
      const ck = (out as { ck?: string }).ck
      const r = ck ? this.res.get(ck) : undefined
      if (r && typeof r === 'object') out = { ...out, rid: r.rid, target: r.path }
      // (a peer's address and alt, as what a picture may hold; a client of ours sends them so already. Its scheme is
      // checked where the file is written: an address the file itself names is every client's to move)
      if (out.t === 'img' && out.away !== undefined) out = { ...out, away: cleanAddress(String(out.away)), ...(out.alt !== undefined ? { alt: cleanAlt(String(out.alt)) } : {}) }
    }
    return this.remapLink(out) as T
  }

  /** what names a link (a run of any kind, a page break in one), with the id this client has for it */
  private remapLink<T extends object>(x: T): T {
    const ck = (x as { lck?: string }).lck
    const r = ck ? this.res.get(ck) : undefined
    return typeof r === 'string' ? { ...x, lk: r } : x
  }

  /**
   * Tags runs referring to resources made by resource ops, so others can map them: by the resource the run refers to
   * now. (A run keeps the tag it came with when it is given another link: what it names is the link it had. Kept, the
   * others mapped the run back to that link: the new address shown, the old one written in the file.)
   */
  private tag<T extends Block | Inline>(x: T): T {
    if (x.t === 'p') return { ...x, runs: x.runs.map((r) => this.tag(r)), ...(x.br ? { br: this.tagLink(x.br) } : {}), caret: undefined }
    if (x.t === 'tbl') return { ...x, rows: x.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map((b) => this.tag(b)) })) })) }
    if (x.t === 'sect') return x
    const out: Inline = x.t === 'img' ? keyed(x as Inline, 'ck', x.rid ? this.resKey.get(x.rid) : undefined) : (x as Inline)
    return this.tagLink(out) as T
  }

  private tagLink<T extends { lk?: string }>(x: T): T {
    return keyed(x, 'lck', x.lk ? this.resKey.get(x.lk) : undefined)
  }

  /** the worker's part of `op`, before it is made; not asked again for what it refused */
  private async fetchRes(op: DocxOp) {
    checkOp(op)
    if (this.refused.has(op)) throw this.refused.get(op)
    try {
      await this.ask(op)
    } catch (e) {
      this.refused.set(op, e)
      throw e
    }
  }

  private async ask(op: DocxOp) {
    if (op.t === 'image' && !this.res.has(op.key)) {
      const r = await this.client.direct('docx.image', op.bytes.slice().buffer as ArrayBuffer, op.ext, op.svg?.slice().buffer as ArrayBuffer | undefined)
      this.res.set(op.key, r)
      this.resKey.set(r.rid, op.key)
    } else if (op.t === 'link' && !this.res.has(op.key)) {
      const lk = await this.client.direct('docx.link', op.url)
      this.res.set(op.key, lk)
      this.resKey.set(lk, op.key)
    } else if (op.t === 'call' && !this.results.has(op)) {
      // bound: `direct` reads the client's state
      const direct = this.client.direct.bind(this.client) as (m: string, ...a: unknown[]) => Promise<unknown>
      this.results.set(op, await direct(op.method, ...op.args))
      if (isSettle(op)) this.loose.add(op)
    } else if (op.t === 'review') {
      await this.askReview(op)
    } else if (op.t === 'comment' && !this.notes.has(op.cid)) {
      const now = await this.client.direct('comments.list')
      // (set here while that was asked)
      if (!this.notes.has(op.cid)) this.notes.set(op.cid, now.find((c) => c.id === op.cid) ?? null)
    }
  }

  private inTurn<T>(go: () => Promise<T>): Promise<T> {
    const done = this.turn.then(go)
    this.turn = done.catch(() => {})
    return done
  }

  /**
   * What an accept / reject of all changes did in the file is taken back (or that it was taken back), exactly. The engine
   * knows what that was, and that it was nothing: an op taken over from the session before was not made by this adapter.
   */
  private opposite(op: CallOp): Promise<unknown> {
    this.results.delete(op)
    return this.client.direct('docx.settle', op.args[0] as string, op.args[1] === null ? true : null, true)
  }

  /**
   * The part of a review of all changes that is done in the file. One asked for here that was undone meanwhile is taken
   * back there at once, or done again where that no longer holds (see `unready`).
   */
  private async askReview(op: ReviewOp) {
    if (!op.all) return
    const settle = (accept: boolean | null, same?: boolean) => (op.rest === false ? null : this.client.direct('docx.settle', op.key!, accept, same))
    let done = this.results.get(op) as InFile | undefined
    if (!done) this.results.set(op, (done = { res: await settle(op.accept), back: null }))
    const undone = !!asked.get(op)?.undone
    if (undone === !!done.undone) return
    if (undone) done.back = await settle(null)
    else [done.res, done.back] = [await settle(op.accept, true), null]
    done.undone = undone
  }

  /** the changes of the file that are pending now, and how many of them are in what the editor has */
  private pendingNow(accept: boolean) {
    // (asked at once: the engine has all that was written here until now, and nothing after)
    return { here: this.ed.changesHere(), left: this.client.direct('docx.changes', accept) }
  }

  /**
   * Runs the calls among `ops`, and what a review of all changes does in the file. An accept / reject of all changes of
   * ours (`later`: the undo of one) is done at once, as any edit, and comes after them: it is done again on what they
   * left. Only the file has to know of that order, not the model: what is typed meanwhile is not held up.
   */
  private async runCalls(ops: DocxOp[], later: DocxOp[]) {
    const inFile = (op: DocxOp): op is CallOp | ReviewOp => (op.t === 'call' && op.method !== 'docx.style' && op.method !== 'docx.styleSet') || (op.t === 'review' && !!op.all && op.rest !== false)
    const calls = ops.filter(inFile)
    const again = calls.length ? later.filter(isSettle) : []
    // (one taken over from the session before: what the comment is, or which link or picture of the file it stands for, has
    // to be known before it is taken back; what is asked in the middle of a merge lets a key in, see `prepare`)
    for (const op of later) {
      if (op.t === 'comment' || op.t === 'link' || op.t === 'image') await this.fetchRes(op).catch(() => {})
      else if (isSettle(op) && !calls.length && !this.results.has(op)) {
        await this.fetchRes(op).catch(() => {})
        // (it is done already, and stays so where nothing is taken back)
        this.loose.delete(op)
      }
    }
    for (const op of ops) {
      if (op.t !== 'review' || !op.all || !this.host || !asked.has(op) || this.before.has(op)) continue
      const { here, left } = this.pendingNow(op.accept)
      this.before.set(op, { here, left: await left.catch(() => null) })
    }
    const undone: Shown[] = []
    for (const op of [...again].reverse()) undone.push([op, await this.opposite(op)])
    try {
      // (one that is refused is so again when it is applied, which says it)
      for (const op of ops) await this.fetchRes(op).catch(() => {})
    } finally {
      for (const op of again) {
        await this.fetchRes(op)
        this.loose.delete(op)
      }
    }
    if (!again.length) return
    const last = calls.pop()!
    this.shows.set(last, { first: [...undone, ...calls.flatMap((op) => (op.t === 'call' ? [[op, this.results.get(op)] as Shown] : []))], then: again.map((op) => [op, this.results.get(op)]) })
  }

  /** what a review asked for here is counted from (see `DocxEditor.countSent`) */
  private readonly before = new WeakMap<DocxOp, { left: ChangesLeft | null; here: number }>()

  private show(op: CallOp, result: unknown) {
    if (!result || typeof result !== 'object' || !this.host) return
    // a style added to the document, or one given another look: the editor shows it (once, whoever asked)
    if (op.method === 'docx.style' || op.method === 'docx.styleSet') this.ed.styled(result as { styles: StyleInfo[] })
    // the page setup changed: every editor lays the pages out again
    if (op.method === 'docx.page') this.ed.paged(result as PageSetResult)
    if (op.method === 'docx.hf') this.ed.hfed(result as HFSetResult)
    if (op.method === 'docx.settle') this.ed.settle(result as DocxSettled)
  }

  /** the texts of comments each of those made another (see `reword`), where it is applied */
  private readonly worded = new WeakMap<DocxOp, DocxSettled['texts']>()

  /**
   * The comments of the file whose text an accept / reject of all changes made another (`texts`), as this copy knows them
   * (`back`: that is taken back). The engine did it when it was asked, ahead of the comments set before it in the room's
   * order: what each is by then says whether it still has the text the file had.
   */
  private reword(texts: DocxSettled['texts'], back = false) {
    for (const [cid, ...x] of texts ?? []) {
      const [was, now] = back ? [x[1], x[0]] : x
      const c = this.notes.get(cid)
      if (c && c.text === was) this.setNote(cid, { ...c, text: now })
    }
  }

  /**
   * Sets comment `cid`, and says what it was. The worker is told and not waited for: it does what it is asked in order,
   * and what is typed here meanwhile would be made on a document with only a part of the others' changes in it.
   */
  private setNote(cid: string, c: DocComment | null, kept?: true): DocComment | null {
    const was = this.notes.get(cid) ?? null
    this.notes.set(cid, kept && c ? keptText(c, was) : c)
    this.client.direct('comments.set', cid, c, kept).catch((e) => console.error('[office-engine collab] comment not set', e))
    return was
  }

  // ---------------------------------------------------------------- local capture

  private onCommit(c: DocxCommit) {
    const { made } = this
    if (driven.has(this.client) || (!this.push && !made)) return
    // (what a review does is written down: the others make it themselves)
    const tag = this.host?.editor.commitTag
    const { behind } = this
    const push: NonNullable<DocxCollab['push']> = made
      ? (op, undo) => (made.ops.push(op), made.steps.push(...(undo as Step[])))
      : behind
      ? (op, undo) => void behind.push({ op, undo })
      : (op, undo) => {
          if (tag) this.opTag.set(op, tag)
          this.push!(op, undo)
        }
    if (c.kind === 'paras') {
      const { before: b, next: n } = this.whole(c.before, c.next)
      // (an edit in several places of one paragraph is told as a change of paragraphs, which carries each of them)
      if (b.length === 1 && n.length === 1 && (c.cuts?.length ?? 0) < 2 && b[0].pid !== undefined && sameProps(b[0], n[0]) && this.locate(b[0].pid).length === 1) {
        const d = editedAt(b[0], n[0], c.keep)
        if (!d) return
        const steps = !c.over && !c.keep && reviewSteps(b[0], n[0])
        if (steps && !diffRuns(steps[steps.length - 1].runs, n[0].runs)) {
          let was = b[0]
          steps.forEach(({ splice, runs }, i) => {
            const now = i === steps.length - 1 ? n[0] : { ...n[0], runs }
            const given = splice.look && namesOf(givenRuns(sliceRuns(was.runs as RRun[], splice.at, splice.at + splice.del) as Inline[], splice.ins))
            push({ t: 'text', pid: b[0].pid!, ...splice, ins: splice.ins.map((r) => this.tag(r)), ...(given && given.length ? { given } : {}) }, [{ t: 'paras', before: [was], next: [now] }])
            was = now
          })
          return
        }
        const look = !c.over && runsText(d.ins as RRun[]) === runsText(sliceRuns(b[0].runs as RRun[], d.at, d.at + d.del))
        const given = look && namesOf(givenRuns(sliceRuns(b[0].runs as RRun[], d.at, d.at + d.del) as Inline[], d.ins))
        const kept = keptMarks(b[0].runs, d)
        push({ t: 'text', pid: b[0].pid, at: d.at, del: d.del, ins: d.ins.map((r) => this.tag(r)), ...(c.over ? { over: true } : {}), ...(look ? { look } : {}), ...(given && given.length ? { given } : {}), ...(kept.length ? { kept } : {}) }, [{ t: 'paras', before: b, next: n }])
        return
      }
      const said = replacedBy(b, n, c)
      const before = b.map((p) => p.pid!)
      // (bold over the place between two paragraphs, a list made of a list: nothing that could take the place of another change)
      const same = !said.cuts && !said.look && !c.over && b.length === n.length && b.every((p, i) => sameProps(p, n[i]) && !diffRuns(p.runs, n[i].runs))
      const op: DocxOp = same ? { t: 'none', pids: uniq(before) } : { t: 'paras', before, next: n.map((p) => this.tag(p)), base: b.map((p) => runsText(p.runs as RRun[])), ...said, ...(c.over ? { over: true } : {}) }
      push(op, [{ t: 'paras', before: b, next: n }])
      return
    }
    const w = this.wholeBlocks(c.bi, c.before, c.next)
    const prev = w.bi > 0 ? bkey(this.st.blocks[w.bi - 1]) : null
    const set = writtenIn(w.before, w.next)
    // (what the cells of the tables taken away, or of the rows and columns taken out of one, held)
    const kept = new Set(pidsOf(w.next))
    const gone = pidsOf(w.before.filter((b) => b.t === 'tbl')).filter((pid) => !kept.has(pid))
    const moved = c.moved ? movedIn(w.before, w.next, c.moved, set) : withoutEmpty(w.before, w.next)
    // (the paragraph the text of another goes to is written by the change)
    if (!c.moved && moved) for (const [from, , , to] of moved) if (from !== to && !set.includes(to)) set.push(to)
    const told = this.toldOfCells(w.before, w.next, w.bi)
    set.push(...told.set)
    push(
      { t: 'blocks', before: w.before.map(bkey).filter((k): k is BKey => !!k), prev, next: w.next.map((b) => this.tag(b)), ...(set.length ? { set } : {}), ...(gone.length ? { gone } : {}), ...(moved ? { moved } : {}), ...told.op },
      [{ t: 'blocks', before: w.before, next: w.next, prev, at: w.bi }],
    )
  }

  /** what a change of tables says of their cells, and of the tables: see `cells`, `into`, `put`, `was` and `set` of `DocxOp` */
  private toldOfCells(before: Block[], next: Block[], bi: number): { set: number[]; op: { cells?: boolean; into?: Into[]; put?: number[]; was?: SentShape[] } } {
    const set: number[] = []
    const put: number[] = []
    const into: Into[] = []
    const shapes: SentShape[] = []
    let cells = false
    for (const t of next) {
      const was = t.t === 'tbl' && before.find((b): b is Table => b.t === 'tbl' && matches(b, bkey(t)!))
      if (!was) continue
      cells = true
      const old = new Set(parasOf(was))
      const pids = new Set(pidsOf([was]))
      for (const p of parasOf(t)) if (!old.has(p)) (pids.has(p.pid!) ? set : put).push(p.pid!)
      into.push(...mergedInto(was, t))
      if (t !== was) shapes.push(sentShape(t.fit ? was : this.ed.gridded(was, bi + before.indexOf(was)), t))
    }
    return { set: uniq(set), op: { ...(cells ? { cells, was: shapes } : {}), ...(into.length ? { into } : {}), ...(put.length ? { put } : {}) } }
  }

  // ---------------------------------------------------------------- adapter

  transform(op: DocxOp, prior: DocxOp, seen = false): DocxOp | null {
    const out = this.reviewed(op, prior, seen)
    if (out && out !== op) {
      const tag = this.opTag.get(op)
      if (tag) this.opTag.set(out, tag)
      const sent = asked.get(op)
      if (sent) asked.set(out, sent)
    }
    return out
  }

  /** also of and over a review of moves or of all changes: see docx-moves.ts and docx-scope.ts */
  private reviewed = withReviews(
    (op, prior, seen) => this.merge(op, prior, seen),
    (op, names, accept) => this.settle(op, names, accept),
    (op, prior) => (op.scope ? { ...op, scope: scopePast(op.scope, prior) } : op),
  )

  /** `op` with the marks it brings of the settled moves `names` accepted or rejected (see docx-moves.ts) */
  private settle(op: DocxOp, names: readonly string[], accept: boolean): DocxOp {
    if (!this.host || (op.t !== 'text' && op.t !== 'paras' && op.t !== 'blocks')) return op
    const verdict = moveVerdict(accept, this.ed.moveOf, new Set(names))
    const open = (tc: TrackMark | undefined) => !!tc && verdict(tc) !== tc
    const resolved = (runs: Inline[]) => (runs.some((r) => open(r.tc) || (r.t === 'field' && open(r.other))) ? resolveRuns(runs, 0, plen(runs as RRun[]), accept, verdict) : runs)
    if (op.t === 'text') {
      const ins = resolved(op.ins)
      return ins === op.ins ? op : { ...op, ins }
    }
    let changed = false
    /** the block, those of a table's cells too, with its marks settled; itself where it has none */
    const block = (b: Block): Block => {
      if (b.t === 'p') {
        const runs = resolved(b.runs)
        if (runs === b.runs && !open(b.end)) return b
        changed = true
        return { ...b, runs, ...(open(b.end) ? { end: verdict(b.end!) ?? undefined } : {}), edited: true }
      }
      if (b.t !== 'tbl') return b
      const before = changed
      changed = false
      const rows = b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map(block) })) }))
      const mine = changed
      changed = before || mine
      return mine ? { ...b, rows } : b
    }
    // (paragraphs, or blocks)
    const next = (op.next as Block[]).map(block)
    return changed ? ({ ...op, next } as DocxOp) : op
  }

  /** `transform`, where the two do not contradict each other */
  private merge(op: DocxOp, prior: DocxOp, seen: boolean): DocxOp | null {
    const put = putTogether(op, prior, seen)
    if (put !== undefined) return put
    if (op.t === 'blocks' && prior.t === 'text') return parts(prior).reduce(blocksOverText, op)
    if (op.t === 'blocks' && prior.t === 'paras') return blocksOverParas(op, prior)
    if (op.t === 'paras' && prior.t === 'text') return parasOverText(op, prior, seen)
    if (op.t === 'paras' && prior.t === 'paras') return parasOverParas(op, prior, seen)
    if (op.t === 'paras' && prior.t === 'blocks') {
      const moved = startsOverBlocks(op, prior)
      if (moved !== undefined) return moved && parasOp(moved, op)
      // (a paragraph it only kept in place is as it was, those in the cells of a table it changed too)
      const kept = new Set([...prior.before.flatMap((k) => ('p' in k ? [k.p] : [])), ...(toldBy(prior).cells ? pidsOf(prior.next.filter((b) => b.t === 'tbl' && prior.before.some((k) => matches(b, k)))) : [])])
      for (const pid of toldBy(prior).set) kept.delete(pid)
      const now = parasOverBlocks(op, prior)
      return now?.t === 'paras' ? missing(intoMerged(now, op.before[0], prior), pidsOf(prior.next).filter((pid) => !kept.has(pid))) : now
    }
    if (op.t !== 'text') return op
    if (prior.t === 'text' && prior.pid === op.pid) {
      const [a, b] = [inReach(op), inReach(prior)]
      return seen ? across(b, a)[1] : across(a, b)[0]
    }
    if (prior.t === 'paras' && (prior.before.includes(op.pid) || prior.next.some((p) => p.pid === op.pid))) {
      // the paragraph was rewritten: the splice goes where its place is now (without the text the paragraphs had: kept, clamped, while the paragraph still exists)
      return textOverParas(op, prior, seen)
    }
    if (prior.t === 'blocks') {
      const placed = textOverBlocks(op, prior)
      // (what it keeps goes with the rest, when that is in one place still)
      if (op.kept && placed !== undefined && placed?.del !== op.del) return partsOverBlocks(op, prior)
      if (placed !== undefined) return placed
      if (prior.before.some((k) => 'p' in k && k.p === op.pid) && !pidsOf(prior.next).includes(op.pid)) return null
      return intoMerged(op, op.pid, prior)
    }
    return op
  }

  private touched(op: DocxOp): string[] {
    // (what goes after a paragraph of a cell is in the table)
    const at = op.t === 'text' || op.t === 'paras' ? goesInto(op) : undefined
    const into = at === undefined ? [] : ['p' + at]
    switch (op.t) {
      case 'text':
        return into.concat('p' + op.pid)
      case 'none':
        // (its revert puts the paragraphs back as they were)
        return Array.isArray(op.pids) ? op.pids.map((pid) => 'p' + pid) : []
      case 'paras':
        return into.concat([...op.before, ...op.next.map((p) => p.pid!)].map((p) => 'p' + p))
      case 'comment':
        return ['c' + op.cid]
      case 'blocks': {
        const keys = [...op.before, ...(op.prev ? [op.prev] : []), ...op.next.map(bkey).filter((k): k is BKey => !!k)]
        const out = keys.map((k) => ('p' in k ? 'p' + k.p : 's' in k ? 's' + k.s : 't' + (k.item ?? 'n' + k.tid)))
        for (const pid of pidsOf(op.next)) out.push('p' + pid)
        // (put in at the top of the document, after no block: which of two such stands first is the server's order too)
        if (!op.before.length && !op.prev) out.push('top')
        // the cells of a table it takes away too: typing in one of them, received while the removal is still on its
        // way, went to a table that was not there, and was missing from the table when the removal did not hold
        // (another table put between its blocks meanwhile) and the table came back as it was before that typing
        for (const pid of toldBy(op).gone) out.push('p' + pid)
        return out
      }
      default:
        return []
    }
  }

  /**
   * The document's fingerprint, for the divergence check (see `Adapter.digest`): of the file a save would write (see
   * `docxDigest`). The editor writes the paragraphs an op changed to the worker after the op: the fingerprint is
   * taken once every write is in (none when the editor does not get there: the next quiet moment tells).
   */
  async digest(): Promise<string | undefined> {
    const ed = this.host?.editor
    if (!ed) return undefined
    for (let i = 0; ed.busy && i < 300; i++) await new Promise((r) => setTimeout(r, 10))
    if (ed.busy) return undefined
    await this.turn
    const d = await this.client.direct('collab.digest')
    // (a write started meanwhile: the fingerprint may be of half of it)
    return ed.busy ? undefined : (d ?? undefined)
  }

  /** the paragraphs a change of a table took out of its cells when it was made here: somebody else's among them, that it says nothing of */
  private readonly taken = new WeakMap<DocxOp, number[]>()

  conflicts(pending: DocxOp[], remote: DocxOp[]): boolean {
    // (which paragraphs or comments a review / settle changes is known only once it is made)
    if (remote.some((o) => o.t === 'review' || isSettle(o)) || pending.some(isSettle)) return true
    const mine = new Set(pending.flatMap((o) => this.touched(o)))
    for (const o of pending) for (const pid of this.taken.get(o) ?? []) mine.add('p' + pid)
    // (the revert of a change of a table puts back its cells as they were: with those someone added a paragraph to since)
    for (const o of pending) if (o.t === 'blocks' && toldBy(o).cells) for (const b of this.st.blocks) if (b.t === 'tbl' && o.next.some((x) => matches(x, bkey(b)!))) for (const p of parasOf(b)) mine.add('p' + p.pid)
    // (a change of several blocks can be held up here by what someone else put between them: once that goes again, it is to be
    // made after all, whichever blocks are named)
    if (pending.some((o) => o.t === 'blocks' && o.before.length > 1) && remote.some((o) => (o.t === 'blocks' || o.t === 'paras') && o.before.length)) return true
    return remote.some((o) => this.touched(o).some((k) => mine.has(k)))
  }

  /**
   * A style made for a paragraph: the caller sets the paragraph's once it is answered. Or a review that was undone and is
   * on its way: the next page knows nothing of the undo, and would ask for it again.
   */
  transient(op: DocxOp): boolean {
    return (op.t === 'call' && op.method === 'docx.style') || !!asked.get(op)?.undone
  }

  pessimistic(op: DocxOp): boolean {
    return (op.t === 'call' && !isSettle(op)) || op.t === 'review'
  }

  /**
   * All the worker is waited for is done here: the ops are then made, and those of ours not sequenced yet taken back and
   * put back, in one go. (A key pressed in the middle of that was an edit of a document nobody else had.)
   */
  async prepare(ops: DocxOp[], later: DocxOp[]) {
    // (what a review did is written here when it is applied, never taken as sent)
    for (const op of ops)
      if (op?.t === 'review') {
        delete op.rec
        delete op.settled
      }
    await this.inTurn(() => this.runCalls(ops, later))
    // never rebuild paragraphs under an active IME composition
    while (this.host?.editor.input.isComposing) await new Promise((r) => setTimeout(r, 50))
    // (the caret is remembered when the first of them is made: what else the session waits for may go on, and typing with it)
  }

  /** (undone, or that taken back, since it was asked what a review does in the file; not where that was refused, the document closed say: it is refused each time) */
  unready(ops: DocxOp[]): boolean {
    return ops.some((op) => op?.t === 'review' && !!op.all && !this.refused.has(op) && this.results.has(op) && !!(this.results.get(op) as InFile).undone !== !!asked.get(op)?.undone)
  }

  hold() {
    return this.host?.editor.hold()
  }

  async apply(op: DocxOp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    if (kind === 'remote') this.recorded()
    switch (op.t) {
      case 'comment': {
        if (kind === 'local') {
          const done = await applyComment(this.client, op)
          this.notes.set(op.cid, op.kept && op.c ? keptText(op.c, done.result as DocComment | null) : op.c)
          return done
        }
        // (known since `prepare`, or since this copy set it: nothing is waited for)
        await this.fetchRes(op)
        return { undo: { cid: op.cid, prev: this.setNote(op.cid, op.c, op.kept), ...(op.kept ? { kept: op.kept } : {}) } }
      }
      case 'image':
      case 'link':
        await this.fetchRes(op)
        return { result: this.res.get(op.key) }
      case 'call': {
        if (!this.results.has(op)) await this.inTurn(() => this.fetchRes(op))
        const result = this.results.get(op)
        const { first, then } = this.shows.get(op) ?? { first: [], then: [] }
        for (const x of [...first, [op, result] as const, ...then]) this.show(...x)
        this.shows.delete(op)
        if (!isSettle(op)) return { result }
        this.loose.delete(op)
        const { texts } = (result ?? {}) as Partial<DocxSettled>
        this.reword(texts)
        this.worded.set(op, texts)
        return { result, undo: op }
      }
      case 'review':
        return this.applyReview(op, kind === 'local')
    }
    checkOp(op)
    if (!this.host) throw new Error('Document editor not ready')
    if (kind === 'remote' || kind === 'replay') this.capture()
    this.touchedModel = true
    const record = kind === 'replay' && this.rerecord
    try {
      const undo = this.drive(() => this.run(op, record, this.opTag.get(op)))
      if (record && undo) this.ed.onHistory?.(this.ed.canUndo, this.ed.canRedo)
      // the editor's own undo steps of these paragraphs keep what the collaborator did in them
      if (kind === 'remote' && undo && !isMarks(op)) {
        this.ed.remoteEdit(pidsIn(undo), joinOf(op))
        this.brought(op, undo)
      }
      return { undo }
    } finally {
      this.merges.delete(op)
    }
  }

  /**
   * `fn` changes the document through the editor, at once: nobody's own edit comes in between (see `driven`). It finds
   * the paragraphs that cannot be edited too: an op was made while they could be, here or on another copy.
   */
  private drive<T>(fn: () => T): T {
    const { editor } = this.host!
    driven.add(this.client)
    editor.readOnlyToo = true
    try {
      return fn()
    } finally {
      editor.readOnlyToo = false
      driven.delete(this.client)
    }
  }

  /** a review of moves, or of all changes (`op.all`), at its place in the hub's order (see docx-moves.ts); `mine`: asked for here */
  private async applyReview(op: ReviewOp, mine: boolean): Promise<ApplyResult> {
    op.rec = []
    op.settled = []
    checkOp(op)
    if (!this.host) throw new Error('Document editor not ready')
    const { ed } = this
    const sent = mine ? asked.get(op) : undefined
    // (known since `prepare`: nothing is waited for from where what comes after it was taken back until that is made again)
    if (op.all && !this.results.has(op)) await this.inTurn(() => this.fetchRes(op))
    const { res = null, back = null, undone = !!sent?.undone } = (op.all ? (this.results.get(op) as InFile) : undefined) ?? {}
    const { first, then } = this.shows.get(op) ?? { first: [], then: [] }
    this.shows.delete(op)
    for (const x of first) this.show(...x)
    // (before what it did in the file is shown, a table in a cell say: that is taken back as well)
    const was = undone ? shapeOf(this.st.blocks) : undefined
    if (res) ed.settle(res)
    this.reword(res?.texts)
    this.capture()
    this.touchedModel = true
    const made = (this.made = { ops: op.rec, steps: [] as Step[] })
    const behind: { op: DocxOp; undo: unknown }[] = []
    // (told to this session, also when it is closed and the editor tells the next one already: see `driven`)
    const told = ed.onCommit
    ed.onCommit = (c) => this.onCommit(c)
    const make = () => {
      const done = op.all ? ed.settleAllSent(op.key!, op.accept, res, mine, op.scope, sent) : ed.settleSent(op.moves, op.accept, mine, sent)
      op.settled = done.settled
      this.rerecord = done.rerecord
      this.lastRerecordStep = ''
    }
    try {
      if (!undone) make()
      else
        ed.asIfNever(make, () => {
          this.made = undefined
          this.behind = behind
          if (!back) return
          const undo: CallOp = { t: 'call', method: 'docx.settle', args: [op.key!, null] }
          this.results.set(undo, back)
          this.show(undo, back)
          this.reword(back.texts)
          this.worded.set(undo, back.texts)
          behind.push({ op: undo, undo })
        })
    } finally {
      ed.onCommit = told
      this.made = this.behind = undefined
    }
    for (const x of then) this.show(...x)
    const before = this.before.get(op)
    if (sent && before && !undone) {
      ed.flushHeld()
      ed.countSent(sent, before, this.pendingNow(op.accept))
    }
    if (undone) return { undo: made.steps, behind, unmoved: shapeOf(this.st.blocks) === was }
    if (!mine) {
      this.ed.remoteEdit(pidsIn(made.steps))
      this.brought(op, made.steps)
    }
    return { undo: made.steps }
  }

  /**
   * The paragraphs a collaborator's op took away, and those it put here that were not here, told to the editor for the
   * steps of its history that have them: one made at the same time took them away (what the op had of their text: see
   * `hadOf`), or an earlier one of theirs that they take back.
   */
  private brought(op: DocxOp, steps: Step[]) {
    const texts = (side: 'before' | 'next') => {
      const out = new Map<number, string>()
      for (const s of steps)
        for (const b of s[side] as Block[]) {
          if (b.t !== 'p' || b.pid === undefined) continue
          const t = out.get(b.pid)
          out.set(b.pid, (t === undefined ? '' : t + SEP) + runsText(b.runs as RRun[]))
        }
      return out
    }
    const were = texts('before')
    const now = texts('next')
    const put = [...now.keys()].filter((pid) => !were.has(pid))
    for (const pid of now.keys()) were.delete(pid)
    if (were.size) this.ed.tookAway(were)
    if (!put.length) return
    const m = this.merges.get(op)
    for (const pid of this.ed.inHistory(put)) this.ed.cameBack(pid, now.get(pid)!, m ? hadOf(m.sent, m.ops.indexOf(op), m.prior, pid) : null)
  }

  nothing(op: DocxOp): DocxOp | null {
    return op.t === 'text' ? { t: 'none', pids: [op.pid] } : op.t === 'paras' ? { t: 'none', pids: uniq(op.before) } : null
  }

  arrived(sent: DocxOp[]) {
    // (as sent: not checked yet)
    const pids = sent.flatMap((op) => {
      if (op?.t === 'text') return [op.pid]
      if (op?.t === 'none') return Array.isArray(op.pids) ? op.pids : []
      return op?.t === 'paras' && !isMarks(op) && Array.isArray(op.before) && Array.isArray(op.next) ? [...op.before, ...op.next.map((p) => p?.pid)] : []
    })
    this.host?.editor.touchedBy(pids.filter((pid) => typeof pid === 'number'))
  }

  merged(ops: DocxOp[], prior: DocxOp[], sent: DocxOp[]) {
    const m = { ops, prior, sent }
    for (const op of ops) if (op.t === 'paras') this.merges.set(op, m)
  }

  /** where the paragraph at `loc` stands, for a revert that finds no paragraph next to it */
  private home(loc: { list: Block[]; index: number; pa: string }): Home {
    const tk = (i: number) => {
      const b = loc.list[i]
      return b?.t === 'tbl' ? bkey(b) ?? undefined : undefined
    }
    if (loc.list === this.st.blocks) return { index: loc.index, prevT: tk(loc.index - 1), nextT: tk(loc.index + 1) }
    const [bi, ri, ci] = loc.pa.split('.').map(Number)
    const tbl = bkey(this.st.blocks[bi])
    return tbl ? { index: loc.index, cell: { tbl, ri, ci } } : { index: loc.index }
  }

  /** the address a paragraph that stood at `h` gets now */
  private homePa(h: Home): string | undefined {
    if (h.cell) {
      const ti = this.topIndex(h.cell.tbl)
      const t = this.st.blocks[ti]
      const cell = t?.t === 'tbl' ? t.rows[h.cell.ri]?.cells[h.cell.ci] : undefined
      return cell ? `${ti}.${h.cell.ri}.${h.cell.ci}.${Math.min(h.index, cell.blocks.length)}` : undefined
    }
    const prev = h.prevT ? this.topIndex(h.prevT) : -1
    if (prev >= 0) return String(prev + 1)
    const next = h.nextT ? this.topIndex(h.nextT) : -1
    return String(next >= 0 ? next : Math.min(h.index, this.st.blocks.length))
  }

  /**
   * Applies a model op through the editor; returns how to revert it. What an op brings is shown as this copy has it:
   * the paragraphs are converted again here (their look, list marker, indents), never taken as the sender showed them.
   * The sender's was worked out from its own copy at the time (a style or list changed since, or an answer still on
   * its way): taken as it was, one copy showed a paragraph as a list item that the other, and both files, did not.
   */
  private run(op: DocxOp, record = false, tag?: { kind: 'edit' | 'undo' | 'redo'; step: number; of?: number }): Undo {
    const ed = this.ed
    const recordEdit = record && (!tag || tag.kind === 'edit')
    const tagKey = tag ? `${tag.kind}:${tag.step}` : ''
    const editMode = recordEdit && !!tagKey && tagKey === this.lastRerecordStep ? 'same' : 'new'
    const finishTag = () => {
      if (!record || !tag) return
      if (tag.kind === 'edit') this.lastRerecordStep = tagKey
      else if (tagKey !== this.lastRerecordStep) {
        this.lastRerecordStep = tagKey
        ed.replaying(tag.kind, tag.of, () => {})
      }
    }
    if (op.t === 'text') {
      const locs = this.locate(op.pid)
      const into = goesInto(op)
      if (!locs.length && into !== undefined && op.ins.length) return this.backInto(into, [{ pid: op.pid, runs: op.ins.map((r) => this.remap(r)) }])
      if (locs.length !== 1 || !ed.para(locs[0].pa)) return null
      const p = locs[0].p
      const next: Paragraph = { ...p, runs: spliceRuns(p.runs, op.at, op.del, op.ins.map((r) => this.remap(r))), edited: true }
      // (converted again: the look of what the op brings is this copy's, see `run`)
      if (recordEdit) {
        const at = { pa: locs[0].pa, o: op.at + plen(op.ins as RRun[]) }
        ed.replaying(editMode, tag?.step, () => ed.replace([locs[0].pa], [next], { a: at, f: at }, { history: true, label: 'type', want: true, marked: true }))
      } else ed.replace([locs[0].pa], [next], this.sel(), { history: false, label: 'collab', want: true })
      finishTag()
      return [{ t: 'paras', before: [p], next: [next] }]
    }
    if (op.t === 'paras') {
      const next = op.next.map((p) => this.remap(p))
      const nextPids = new Set(next.map((p) => p.pid!))
      const into = goesInto(op)
      const back = into !== undefined && !op.before.some((pid) => this.locate(pid).length) ? this.backInto(into, uniq(op.before).map((pid) => ({ pid, runs: [] }))) : null
      const pas = this.region(op.before)
      if (!pas || !pas.length) return null
      const steps: Step[] = back ?? []
      // the same paragraphs elsewhere (moved by a concurrent edit) go away first
      const inRegion = new Set(pas.map((pa) => (ed.para(pa)?.pid ?? -1)))
      for (const pid of uniq([...op.before, ...nextPids])) {
        if (inRegion.has(pid)) continue
        for (const loc of this.locate(pid).reverse()) {
          if (!ed.para(loc.pa)) continue
          const nb = (i: number) => {
            const b = loc.list[i]
            return b?.t === 'p' && b.pid !== undefined ? { pid: b.pid, k: this.locate(b.pid).findIndex((x) => x.list === loc.list && x.index === i) } : undefined
          }
          const step: Step = { t: 'paras', before: [loc.p], next: [], prev: nb(loc.index - 1), after: nb(loc.index + 1), home: this.home(loc) }
          ed.replace([loc.pa], [], this.sel(), { history: false, label: 'collab' })
          steps.push(step)
        }
      }
      const region = this.region(op.before)
      if (!region?.length) return steps
      const before = region.map((pa) => ed.para(pa)!).filter(Boolean)
      if (before.length !== region.length) return steps
      // (one that only gave or took bookmarks of the file: their text and look are as they are here)
      const put = isMarks(op) && before.length === next.length && before.every((p, i) => p.pid === next[i].pid) ? before.map((p, i) => ({ ...p, orig: next[i].orig, edited: true })) : next
      if (recordEdit) ed.replaying(editMode, tag?.step, () => ed.replace(region, put, this.sel(), { history: true, label: 'edit', want: true, marked: true }))
      else ed.replace(region, put, this.sel(), { history: false, label: 'collab', want: true })
      finishTag()
      steps.push({ t: 'paras', before, next: put })
      return steps
    }
    if (op.t === 'blocks') {
      let next = op.next.map((b) => this.remap(b))
      let bi: number
      let count = 0
      if (op.before.length) {
        bi = this.topIndex(op.before[0])
        if (bi < 0) {
          // first block gone: try the others
          const k = op.before.find((x) => this.topIndex(x) >= 0)
          if (!k) return null
          bi = this.topIndex(k)
        }
        while (bi + count < this.st.blocks.length && op.before.some((k) => matches(this.st.blocks[bi + count], k))) count++
      } else {
        bi = op.prev ? this.topEnd(op.prev) + 1 : 0
        if (op.prev && bi === 0) return null
      }
      const before = this.st.blocks.slice(bi, bi + count)
      const { set, gone, cells, into, put } = toldBy(op)
      if (cells) {
        const had = new Set([...pidsOf(op.next), ...gone])
        const shapes = Array.isArray(op.was) ? op.was.filter(isObj) as unknown as SentShape[] : undefined
        next = next.map((b) => {
          const k = b.t === 'tbl' && bkey(b)
          const cur = k && op.before.some((x) => matches(b, x)) ? before.find((x): x is Table => x.t === 'tbl' && matches(x, k)) : undefined
          if (!cur || b.t !== 'tbl') return b
          const sent = shapes?.find((x) => matches(b, { tid: x.tid, item: x.item }))
          if (shapes && !sent) return cur
          const was = sent && readShape(sent, b)
          const t = (was && mergeTable(was, b, cur, { set, put, into })) ?? keepCells(b, cur, had, set, into.values(), put)
          return leftAsIs(t, cur) ? cur : t
        })
        const stay = new Set(pidsOf(next))
        this.taken.set(op, pidsOf(before.filter((b) => b.t === 'tbl')).filter((pid) => !stay.has(pid)))
      }
      // paragraphs around a table keep their current text: the op is about the blocks, not their content. One that a
      // concurrent edit took away stays away (its text went where that edit put it; the file wouldn't get it back)
      // (all parts of it, of one a page break cuts, in the place of the first)
      const cur = new Map<number, Block[]>()
      for (const b of before) if (b.t === 'p' && b.pid !== undefined) cur.set(b.pid, [...(cur.get(b.pid) ?? []), b])
      const had = new Set(op.before.flatMap((k) => ('p' in k ? [k.p] : [])))
      // (those the op wrote itself come as it has them: the first half of a paragraph a pasted table split)
      const isKept = (b: Block | undefined) => b?.t === 'p' && b.pid !== undefined && had.has(b.pid) && (!cur.has(b.pid) || !set.has(b.pid))
      next = next.flatMap((b, i) => (b.t !== 'p' || !isKept(b) ? [b] : matches(next[i - 1], { p: b.pid! }) ? [] : (cur.get(b.pid!) ?? [])))
      // nor is a block put in twice: one this op brings back may still be there, elsewhere (its removal found another
      // table between its blocks, the collaborator's undo of it then did nothing, their redo does the same)
      next = notElsewhere(this.st.blocks, bi, count, next)
      if (recordEdit) ed.replaying(editMode, tag?.step, () => ed.replaceBlocks(bi, count, next, null, true, true))
      else ed.replaceBlocks(bi, count, next, null, false, true)
      finishTag()
      return [{ t: 'blocks', before, next, prev: bi > 0 ? bkey(this.st.blocks[bi - 1]) : null, at: bi }]
    }
    return null
  }

  /** puts paragraphs a merge of cells left out back in the merged cell, after paragraph `into` (see `into` of `DocxOp`) */
  private backInto(into: number, paras: { pid: number; runs: Inline[] }[]): Undo {
    const at = this.locate(into).pop()
    const p = at && this.ed.para(at.pa)
    if (!p || !at.pa.includes('.')) return null
    const next = [p, ...paras.map((x): Paragraph => ({ ...p, ...x, from: p.from ?? p.pid, orig: [], pb: false, ver: 0, edited: true }))]
    this.ed.replace([at.pa], next, this.sel(), { history: false, label: 'collab', want: true })
    return [{ t: 'paras', before: [p], next }]
  }

  /** what was done in the file ahead of time, or taken off, and was not put (back) in the document after all */
  taskDone() {
    if (!this.loose.size) return
    const ops = [...this.loose].reverse()
    this.loose.clear()
    void this.inTurn(async () => {
      for (const op of ops) this.show(op, await this.opposite(op))
    }).catch((e) => console.error('[office-engine collab] revert failed', e))
  }

  revert(undo: unknown) {
    if (isSettle(undo as DocxOp | null)) {
      // (it changed nothing of the model: it can stay as it is while the model goes back, and is mostly put back at once)
      this.loose.add(undo as CallOp)
      return this.reword(this.worded.get(undo as DocxOp), true)
    }
    if (isCommentUndo(undo)) return void this.setNote(undo.cid, undo.prev, undo.kept)
    const u = undo as Undo
    if (!u || !this.host) return
    this.capture()
    this.touchedModel = true
    this.drive(() => {
      for (let i = u.length - 1; i >= 0; i--) this.undoStep(u[i])
    })
  }

  private undoStep(u: Step) {
    const ed = this.ed
    if (u.t === 'paras') {
      if (!u.next.length) {
        // re-insert next to the neighbour it had
        const at = (n: { pid: number; k: number } | undefined) => (n ? this.locate(n.pid)[n.k] : undefined)
        const prev = at(u.prev)
        if (prev && ed.para(prev.pa)) return ed.replace([prev.pa], [prev.p, ...u.before], this.sel(), { history: false, label: 'collab' })
        const after = at(u.after)
        if (after && ed.para(after.pa)) return ed.replace([after.pa], [...u.before, after.p], this.sel(), { history: false, label: 'collab' })
        // no paragraph to place it by (it stood between tables, or alone in a cell): back where it was
        const pa = u.home && this.homePa(u.home)
        if (pa !== undefined) for (const p of [...u.before].reverse()) ed.restore(pa, p)
        return
      }
      const first = this.locate(u.next[0].pid!)[0]
      if (!first) return
      const pas = u.next.map((_, i) => first.pa.replace(/\d+$/, String(first.index + i)))
      if (pas.some((pa, i) => ed.para(pa)?.pid !== u.next[i].pid)) return
      ed.replace(pas, u.before, this.sel(), { history: false, label: 'collab' })
      return
    }
    const k = u.next.length ? bkey(u.next[0]) : null
    const prev = !k && u.prev ? this.topEnd(u.prev) : -1
    // (nothing with an id to find the place by, a section break before it or what was put there filtered away: where
    // the step was made, the steps after it being undone already)
    const bi = k ? this.topIndex(k) : prev >= 0 ? prev + 1 : u.at
    if (bi < 0) return
    const cur = this.st.blocks.slice(bi, bi + u.next.length)
    // a paragraph the step kept in place stays as it is now; one the step wrote (it put another object there) and
    // nobody edited since goes back to what it was: the paragraph a pasted table split is whole again
    // (all parts of it, of one a page break cuts, in the place of the first)
    const back = u.before.flatMap((b, i) => {
      if (b.t !== 'p' || b.pid === undefined) {
        // (so does a table it left alone: its cells may look another way since, worked out after the step was made)
        const k = b.t === 'tbl' && u.next.includes(b) ? bkey(b) : null
        return [(k && cur.find((x) => matches(x, k))) || b]
      }
      const of = (list: Block[]) => list.filter((x): x is Paragraph => x.t === 'p' && x.pid === b.pid)
      const [now, put] = [of(cur), of(u.next)]
      if (!now.length) return [b]
      if (put.some((x) => !u.before.includes(x)) && put.length === now.length && put.every((x, k) => ed.sameNow(x, now[k]))) return [b]
      return matches(u.before[i - 1], { p: b.pid }) ? [] : now
    })
    ed.replaceBlocks(bi, u.next.length, back, null, false)
  }

  // ---------------------------------------------------------------- selection across remote edits

  private toD(pos: Pos): DPos | null {
    const p = this.ed.para(pos.pa)
    if (!p || p.pid === undefined) return null
    const locs = this.locate(p.pid)
    return { pid: p.pid, k: Math.max(0, locs.findIndex((l) => l.pa === pos.pa)), o: pos.o }
  }

  private fromD(d: DPos): Pos | null {
    const locs = this.locate(d.pid)
    const l = locs[Math.min(d.k, locs.length - 1)]
    return l ? { pa: l.pa, o: Math.min(d.o, plen(l.p.runs as RRun[])) } : null
  }

  /** remembers the selection (by paragraph id + text) before the model changes */
  private capture() {
    if (!this.host) return
    this.ed.asked.begin()
    const place = (pos: Pos | undefined): Place | null => {
      const d = pos && this.toD(pos)
      return d ? placeIn(this.locate(d.pid).map((l) => l.p), d.k, d.o) : null
    }
    if (this.snap || this.touchedModel) return
    const focused = this.ed.input.focused && !!this.ed.input.readSel()
    // (what was put where it is now is asked first; behind, the page says places of the document as it was)
    const sel = this.ed.pendingSel ?? (focused && !this.ed.pageBehind ? this.ed.input.sel() : this.ed.input.lastSel)
    const [a, f] = [place(sel?.a), place(sel?.f)]
    if (!a || !f || !sel) return
    // a select-all held while a host's control has the focus: lastSel is only the pages shown, the selection is everything
    this.snap = { a, f, focused, all: !focused && this.ed.input.selectingAll, order: this.ed.cmp(sel.a.pa, sel.f.pa) || sel.a.o - sel.f.o }
  }

  /** the remembered selection goes on with its text: a paragraph joined to another, or split before it, takes it along */
  follow(ops: DocxOp[]) {
    // (`prepare` stops at an operation it refuses)
    this.capture()
    const made = ops.flatMap((o) => (o.t === 'review' ? (o.rec ?? []) : [o]))
    for (const op of made) this.ed.asked.past(op)
    const s = this.snap
    if (!s) return
    const { order } = s
    for (const op of made) {
      try {
        ;[s.a, s.f] = [caretPast(s.a, op, order < 0), caretPast(s.f, op, order > 0)]
      } catch {
        // (not an operation a client makes: `apply` says so)
      }
    }
  }

  /** the remembered selection in the current model */
  private sel(): Sel {
    const s = this.snap
    const fallback = { pa: '0', o: 0 }
    if (!s) return this.ed.input.lastSel ?? { a: fallback, f: fallback }
    const map = (d: Place): Pos => {
      // (the row was taken away, and the next one may be hidden)
      const last = this.ed.input.lastSel?.f
      return this.now(d) ?? this.near(last && this.ed.seen(last)) ?? fallback
    }
    return { a: map(s.a), f: map(s.f) }
  }

  /** a remembered place in the current model; undefined: its paragraph is gone */
  private now(d: Place): Pos | undefined {
    const locs = this.locate(d.pid)
    const l = locs[d.k] ?? locs[0]
    if (!l) return undefined
    const now = runsText(l.p.runs as RRun[])
    return { pa: l.pa, o: Math.min(mapByDiff(d.o, d.text, now), now.length) }
  }

  /** `pos`; is no paragraph there any more (the last row of a table went), the end of the one before it, or the start of the first */
  private near(pos: Pos | undefined): Pos | undefined {
    if (!pos || this.ed.para(pos.pa)) return pos
    const can = (b: Block) => b.t === 'p' && b.pid !== undefined && !b.ro
    const { blocks } = this.st
    for (let i = Math.min(Number(pos.pa.split('.')[0]), blocks.length - 1); i >= 0; i--) if (can(blocks[i])) return { pa: String(i), o: plen((blocks[i] as Paragraph).runs as RRun[]) }
    const first = blocks.findIndex(can)
    return first < 0 ? undefined : { pa: String(first), o: 0 }
  }

  sequenced() {
    this.recorded()
  }

  /** what was done while a review of ours waited is all made again after it */
  private recorded() {
    if (!this.rerecord) return
    this.rerecord = false
    this.host?.editor.recorded()
  }

  /** (between those: review `op` of ours, which waits still) */
  stillWaits(op: DocxOp) {
    const sent = this.rerecord && asked.get(op)
    if (!sent) return
    this.lastRerecordStep = ''
    this.host?.editor.passed(sent)
  }

  settled(more?: boolean) {
    this.recorded()
    const touched = this.touchedModel
    this.place()
    // (in the task that changed the document; see `drawChanges`)
    if (touched) this.host?.editor.drawChanges(more)
  }

  /** the selection remembered before the collaborators' changes, put where it is now */
  private place() {
    const s = this.snap
    const touched = this.touchedModel
    this.touchedModel = false
    if (!this.host) return
    this.ed.asked.settled()
    if (!s) {
      // nobody was editing: don't let the collaborators' edits focus the document, nor give the next key a caret
      if (touched) (this.ed.pendingSel = null), this.ed.input.unexpect()
      return
    }
    const sel = this.sel()
    this.snap = null
    // a held select-all stays the whole document, with what the collaborators added
    const all = s.all ? this.ed.input.renewSelectAll() : null
    if (all) {
      this.ed.pendingSel = null
      this.ed.onSelection(all)
      return
    }
    // keep the caret where the user was; never steal focus from other controls
    this.ed.pendingSel = s.focused ? sel : null
    if (!s.focused) {
      this.ed.input.lastSel = sel
      this.ed.input.unexpect()
    }
    this.ed.onSelection(sel)
  }

  // ---------------------------------------------------------------- presence

  private onSel = () => {
    if (this.raf || !this.host) return
    this.raf = requestAnimationFrame(() => {
      this.raf = 0
      const sel = this.host && this.ed.input.readSel()
      if (!sel) return
      const a = this.toD(sel.a)
      const f = this.toD(sel.f)
      if (!a || !f) return
      const p: DocxPresence = { k: 'docx', a, f }
      const key = JSON.stringify(p)
      if (key === this.lastPresence) return
      this.lastPresence = key
      this.onPresence?.(p)
    })
  }

  knows(op: DocxOp): boolean {
    // (a presentation has operations of the same two names, which say their slide)
    if (op.t === 'text') return 'pid' in op
    if (op.t === 'image') return !('slide' in op)
    return ['paras', 'blocks', 'none', 'link', 'call', 'review'].includes(op.t)
  }

  /** screen rectangles of a collaborator's selection (caret = last rect) inside `root` */
  rects(root: HTMLElement, p: DocxPresence): { caret: DOMRect | null; sel: DOMRect[] } {
    if (!this.host) return { caret: null, sel: [] }
    const pages = root.querySelector<HTMLElement>('.de-pages')
    const a = this.fromD(p.a)
    const f = this.fromD(p.f)
    if (!pages || !a || !f) return { caret: null, sel: [] }
    const fd = domFromPos(pages, f)
    let caret: DOMRect | null = null
    if (fd) {
      const r = document.createRange()
      try {
        r.setStart(fd[0], fd[1])
        r.collapse(true)
        caret = r.getClientRects()[0] ?? (fd[0].nodeType === 1 ? (fd[0] as Element).getBoundingClientRect() : r.getBoundingClientRect())
      } catch {
        caret = null
      }
    }
    const sel: DOMRect[] = []
    const ad = domFromPos(pages, a)
    if (a.pa === f.pa && a.o !== f.o) {
      // one paragraph, maybe over the end of a page: only its parts, not what is between them
      for (const r of paraRanges(pages, a.pa, Math.min(a.o, f.o), Math.max(a.o, f.o))) for (const x of Array.from(r.getClientRects())) if (x.width > 0.5) sel.push(x)
    } else if (ad && fd && a.pa !== f.pa) {
      const r = document.createRange()
      try {
        const forward = this.ed.cmp(a.pa, f.pa) < 0
        if (forward) {
          r.setStart(ad[0], ad[1])
          r.setEnd(fd[0], fd[1])
        } else {
          r.setStart(fd[0], fd[1])
          r.setEnd(ad[0], ad[1])
        }
        for (const x of Array.from(r.getClientRects())) if (x.width > 0.5) sel.push(x)
      } catch {
        /* nodes detached */
      }
    }
    return { caret, sel }
  }
}
