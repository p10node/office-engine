/**
 * DOCX collaboration: operations on the main-thread paragraph model (DocxEditor),
 * which mirrors every change to the worker itself.
 *
 *  - `text`   splice inside one paragraph (typing, deleting, inline formatting) — merges
 *             character-wise with concurrent edits of the same paragraph
 *  - `paras`  contiguous paragraphs replaced (Enter, join, paste, paragraph formatting…) — merges with concurrent edits
 *             of them (see `mergeParas`); of two that give the same paragraphs another look, last writer wins
 *  - `blocks` top-level blocks replaced (tables)
 *  - `image` / `link`  package resources, shared by key (relationship ids differ per client)
 *  - `call`   other document-level worker calls (adding a built-in style, giving a style another look), run in hub order
 *  - `comment` a comment set / deleted (its range is marked in the text, shared with the text)
 */
import { isBlockId } from '../core/docx/spec'
import type { Block, HFSetResult, Inline, PageSetResult, Paragraph, StyleInfo } from '../core/docx/types'
import type { DocumentClient } from '../core/worker/client'
import type { Methods } from '../core/worker/protocol'
import type { DocState, DocxCommit, DocxEditor } from '../react/docx/DocxEditor'
import { blocksOverParas, blocksOverText, goesInto, movedIn, parasInBlocks, textOverBlocks, toldBy, type Span } from './docx-blocks'
import { hadOf } from './docx-brought'
import { domFromPos, paraRanges } from '../react/edit/input'
import { cutOf, mergeParas, paraEdit, putAt, relooked, typedIn, untold, type Cut, type ParaEdit, type StepOf, type Theirs, type Was } from '../react/docx/merge'
import { notElsewhere } from '../react/docx/tables'
import { normalize, plen, runsText, sliceRuns, splitRuns, textDiff, type Pos, type RRun, type Sel } from '../react/edit/rich'
import { across, keeps, largest, parts, type Kept, type Splice } from './docx-text'
import { watchHost } from './hosts'
import type { Adapter, ApplyResult, Before } from './session'
import { applyComment, revertComment, type CommentOp } from './comments'
import { keepCells, mergedInto } from '../react/docx/cells'
import { dict } from '../core/dict'

export interface DocxHost {
  editor: DocxEditor
  st: DocState
}

/** top-level block identity: paragraph id, or table (regenerated id / original body item) */
export type BKey = { p: number } | { tid?: number; item?: number }

export type DocxOp =
  /**
   * `over`: the edit replaced more than the op says, characters by the same ones (see `replacedAlike`); only told, for `hadOf`.
   * `look`: `ins` is the text it replaces, looking another way: it goes with that text, where typing stays. `into`: a merge
   * of cells left the paragraph out, empty (`into` of `blocks`): it is put back after this one. `kept`: see `Splice`. `step`, `back`: see `StepOf`
   */
  | ({ t: 'text'; pid: number; at: number; del: number; ins: Inline[]; over?: boolean; look?: boolean; into?: number; kept?: Kept[] } & StepOf)
  /**
   * `base`: the text of each paragraph of `before` as the op found it, by which a concurrent edit of their text is
   * carried into `next`. `over`: as above. `missed`: those of `before` another op wrote anew that this one was moved
   * past, made before its author had it: that text is not in `base` and `next`. Only told too. `into`: as above
   * `cuts`: what it replaced of the paragraphs, where `base` and `next` do not tell (a join of `ta` and `tax` that took
   * the first `ta`): see `Cut`. `look`: besides that it gave what it kept another look (one that replaced nothing did)
   */
  | ({ t: 'paras'; before: number[]; next: Paragraph[]; base?: string[]; over?: boolean; missed?: number[]; cuts?: Cut[]; look?: boolean; into?: number } & StepOf)
  /**
   * `set`: the paragraphs of `before` the op wrote anew (a table pasted into a paragraph leaves its first half under
   * its id): they come as `next` has them. The other paragraphs it keeps stay as each editor has them.
   * `gone`: the paragraphs in the cells of the tables it takes away. An edit of one of them made meanwhile is not
   * independent of the op (see `touched`).
   * `moved`: where the text of the paragraphs it took apart or joined went: typing in them finds its place by that.
   * `cells`: what the cells of its tables hold is not of the op: the paragraphs in them stay as each editor has them (not
   * those of `set`), without it they come as `next` has them. `into`: those of `gone` that were empty and left out when
   * their cell was merged into another, with the paragraph of it they would follow: text put in one goes there
   */
  | { t: 'blocks'; before: BKey[]; prev: BKey | null; next: Block[]; set?: number[]; gone?: number[]; moved?: Span[]; cells?: boolean; into?: [number, number][] }
  | { t: 'image'; key: string; bytes: Uint8Array; ext: string }
  | { t: 'link'; key: string; url: string }
  | { t: 'call'; method: string; args: unknown[] }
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

/** worker methods that only read */
const READS = new Set<keyof Methods>(['open', 'part', 'docx.start', 'docx.convert', 'save', 'dirty'])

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
const SHARED_CALLS: Record<string, (args: unknown[]) => boolean> = dict({
  'docx.style': (a) => a.length === 1 && CANON_STYLES.includes(a[0]),
  'docx.styleSet': (a) => a.length === 2 && text(a[0], 255) && only(a[1], LOOK_KEYS) && Object.values(a[1]).every(scalar),
  'docx.page': (a) => a.length === 1 && only(a[0], PAGE_KEYS) && Object.values(a[0]).every((v) => typeof v === 'number' && Number.isFinite(v)),
  'docx.hf': (a) => a.length === 1 && hfSet(a[0]),
})

/** whether a `call` op is one the document-level edits make: the method is shared, the arguments are its kind */
export function isSharedCall(method: unknown, args: unknown): method is keyof Methods {
  const check = typeof method === 'string' ? SHARED_CALLS[method] : undefined
  return !!check && Array.isArray(args) && check(args)
}

const count = (x: unknown) => Number.isSafeInteger(x) && (x as number) >= 0
const list = (x: unknown, is: (x: unknown) => boolean) => Array.isArray(x) && x.every(is)
const isRun = (r: unknown) => isObj(r) && (r.t !== 'text' || typeof r.text === 'string') && (r.t !== 'box' || list(r.blocks, isBlock))
/** a block, and all there is in it: the blocks in a table's cells and in text boxes */
const isBlock = (b: unknown): boolean =>
  isObj(b) &&
  (b.t !== 'p' || (list(b.runs, isRun) && isObj(b.ps) && (b.orig == null || list(b.orig, isNumber)))) &&
  (b.t !== 'tbl' || list(b.rows, (row) => isObj(row) && list(row.cells, (c) => isObj(c) && list(c.blocks, isBlock))))
const isNumber = (x: unknown) => typeof x === 'number'

/** whether a change of the document's blocks is of the shape an editor gives it (see `Adapter.takes`) */
function isChange(op: { t?: unknown } & Record<string, unknown>): boolean {
  if (op.t === 'text') return typeof op.pid === 'number' && count(op.at) && count(op.del) && list(op.ins, isRun) && keeps(op as unknown as Splice)
  if (op.t === 'paras') return list(op.before, isNumber) && (op.before as unknown[]).length > 0 && (op.base == null || list(op.base, (t) => typeof t === 'string')) && list(op.next, (p) => isBlock(p) && (p as Block).t === 'p' && isNumber((p as Paragraph).pid))
  if (op.t === 'blocks') return list(op.before, isObj) && (op.prev == null || isObj(op.prev)) && list(op.next, isBlock)
  return true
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
    if (!text(op.key, 200) || !(op.bytes instanceof Uint8Array) || typeof op.ext !== 'string' || !IMAGE_EXT.test(op.ext)) throw bad()
  } else if (op.t === 'link') {
    if (!text(op.key, 200) || !text(op.url, 8192)) throw bad()
  } else if ((op.t === 'paras' || op.t === 'blocks') && !hasIds(op.next)) throw bad()
}

const bkey = (b: Block): BKey | null => (b.t === 'p' ? (b.pid !== undefined ? { p: b.pid } : null) : b.t === 'tbl' ? { tid: b.tid, item: b.item } : null)

function matches(b: Block | undefined, k: BKey): boolean {
  if (!b) return false
  if ('p' in k) return b.t === 'p' && b.pid === k.p
  return b.t === 'tbl' && ((k.tid !== undefined && b.tid === k.tid) || (k.item !== undefined && b.item === k.item))
}

type Table = Extract<Block, { t: 'tbl' }>

const uniq = (xs: number[]) => [...new Set(xs)]
/** the paragraphs in the cells of a table */
const parasOf = (t: Table) => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined)))

/** `x` with its resource tag `prop` set to `key` (none: without one) */
function keyed<T extends Inline>(x: T, prop: 'ck' | 'lck', key: string | undefined): T {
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

function atomKey(r: Inline): string {
  if (r.t !== 'text') return JSON.stringify(r)
  const { text: _t, ...rest } = r
  return JSON.stringify(rest)
}

/** single replaced range between two run lists (common prefix / suffix, formatting included) */
export function diffRuns(a: Inline[], b: Inline[]): { at: number; del: number; ins: Inline[] } | null {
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
  const x = units(a)
  const y = units(b)
  let pre = 0
  while (pre < x.length && pre < y.length && x[pre] === y[pre]) pre++
  if (pre === x.length && pre === y.length) return null
  // (a surrogate pair is replaced whole, as in `textDiff`: a half sent alone takes its own look when applied)
  if (/[\uD800-\uDBFF]$/.test(x[pre - 1] ?? '')) pre--
  let suf = 0
  while (suf < x.length - pre && suf < y.length - pre && x[x.length - 1 - suf] === y[y.length - 1 - suf]) suf++
  if (/[\uDC00-\uDFFF]$/.test(x[x.length - suf] ?? '')) suf--
  const [, rest] = splitRuns(b as RRun[], pre)
  const [mid] = splitRuns(rest, y.length - pre - suf)
  return { at: pre, del: x.length - pre - suf, ins: mid as Inline[] }
}

/** the same of an edit of one paragraph that left only `head` and `tail` characters in place: that is which of equal ones it was of */
function editedAt(before: Paragraph, next: Paragraph, keep?: [head: number, tail: number]) {
  const d = diffRuns(before.runs, next.runs)
  const [cut] = (d && keep && cutOf([before], [next], keep)) ?? []
  if (!cut) return d
  const [at, del, n] = cut
  const ins = sliceRuns(next.runs as RRun[], at, at + n) as Inline[]
  if (diffRuns(spliceRuns(before.runs, at, del, ins), next.runs)) return d
  const r = diffRuns(sliceRuns(before.runs as RRun[], at, at + del) as Inline[], ins)
  return r && { ...r, at: at + r.at }
}

export function spliceRuns(runs: Inline[], at: number, del: number, ins: Inline[]): Inline[] {
  const n = plen(runs as RRun[])
  const a = Math.max(0, Math.min(at, n))
  const d = Math.max(0, Math.min(del, n - a))
  const [left, rest] = splitRuns(runs as RRun[], a)
  const [, right] = splitRuns(rest, d)
  // alike neighbours join, as a local edit leaves them: a word typed by the other side arrives one character at a time,
  // and each run left apart would be written as a revision of its own
  return normalize([...(left as Inline[]), ...ins, ...(right as Inline[])] as RRun[]) as Inline[]
}

// ---------------------------------------------------------------- a change of paragraphs and a change of their text

/** between the page-break parts of one paragraph, as its text */
const SEP = '\n'

type Paras = Extract<DocxOp, { t: 'paras' }>
type Text = Extract<DocxOp, { t: 'text' }>
const keptIn = (op: Text) => op.kept?.reduce((k, [, , n]) => k + n, 0) ?? 0

const editOf = (op: Paras) => paraEdit(op.before, op.base, op.next, op.cuts, op.look === true)

/** `op` making the change `e` of it, moved past another; the op it is made from only gives what is told of it */
function parasOp(e: ParaEdit, op?: Paras): Paras {
  const { cuts: _c, look: _l, ...rest } = op ?? { t: 'paras' as const }
  return { ...rest, before: e.before, next: e.next, base: e.base, ...(untold(e) ? { cuts: e.cuts } : {}), ...(e.look && e.cuts.length ? { look: true } : {}) }
}

/** (as an editor gives it: anything else is none) */
const stepOf = ({ back, step }: StepOf): StepOf => ({ ...(back === true ? { back } : {}), ...(typeof step === 'string' && /^\d+\.\d+$/.test(step) ? { step } : {}) })

/** what the op of the edit `c` says of it besides its texts (`before`, `next`: with the other parts of its paragraphs, see `whole`) */
function replacedBy(before: Paragraph[], next: Paragraph[], c: Extract<DocxCommit, { kind: 'paras' }>): Pick<Paras, 'cuts' | 'look'> {
  const size = (ps: Paragraph[]) => ps.reduce((n, p) => n + plen(p.runs as RRun[]) + 1, 0)
  const at = before.indexOf(c.before[0])
  const cuts = c.keep && cutOf(before, next, [c.keep[0] + size(before.slice(0, at)), c.keep[1] + size(before.slice(at + c.before.length))])
  const e = paraEdit(before.map((p) => p.pid!), before.map((p) => runsText(p.runs as RRun[])), next, cuts)
  return e ? { ...(untold(e) ? { cuts: e.cuts } : {}), ...(e.cuts.length && relooked(before, next, e.cuts) ? { look: true } : {}) } : {}
}

/**
 * A change of paragraphs (Enter, a paste of lines, a style or list change) made while someone typed in one of them:
 * `next` is the paragraphs as the change left them, without that typing. The typing (`prior`, sequenced first) is
 * made in `next` too, where its place is now. Needs `base`; an op without it (an older version) wins over the typing.
 */
function parasOverText(op: Paras, prior: Text): DocxOp | null {
  if (!op.before.includes(prior.pid)) return op
  const e = editOf(op)
  const typed = e && typedIn(prior, e)
  const r = typed && mergeParas(e, typed)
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
function textOverParas(op: Text, prior: Paras): DocxOp | null {
  const e = editOf(prior)
  const typed = e && typedIn(op, e)
  const r = typed && mergeParas(typed, e)
  if (r === undefined) return prior.next.some((p) => p.pid === op.pid) ? op : null
  if (!r) return null
  // (a paragraph a page break cuts is changed as a whole)
  if (r.before.length > 1 || r.next.length > 1 || r.cuts.length + (r.look ? 1 : 0) !== 1 || r.look === true) return { ...parasOp(r), ...stepOf(op) }
  const [at, del, ins] = r.look ? [r.look[0], r.look[1] - r.look[0], r.look[1] - r.look[0]] : r.cuts[0]
  const put = sliceRuns(r.next[0].runs as RRun[], at, at + ins) as Inline[]
  // (typed over text of which only the same characters are left: not those with another look)
  const over = !r.look && del > 0 && runsText(put as RRun[]) === r.base[0].slice(at, at + del)
  const { look: _l, kept: _k, ...rest } = op
  return { ...rest, pid: r.before[0], at, del, ins: put, ...(over ? { over } : {}), ...(r.look ? { look: true } : {}) }
}

/** reads `text` from its start: each call the next `n` characters */
function reader<P extends { from: number; to: number }>(text: P[]): (n: number) => P[] {
  let k = 0
  let s = 0
  return (n) => {
    const out: P[] = []
    while (n > 0 && k < text.length) {
      const from = text[k].from + s
      const to = Math.min(text[k].to, from + n)
      if (from < to) out.push({ ...text[k], from, to })
      n -= to - from
      s = from < to && to < text[k].to ? s + to - from : 0
      if (!s) k++
    }
    return out
  }
}

/** farther on than any text goes: what a peer says is there is not counted past it */
const FAR = 2 ** 31
const inReach = (op: Text): Text => (op.at <= FAR && op.del <= FAR ? op : { ...op, at: Math.min(op.at, FAR), del: Math.min(op.del, FAR) })
/** how many stretches of text `alike` goes through at most: more than 50,000 changes of one paragraph need */
const WORK = 100_000_000

/** a stretch of the text there was before some ops: of a paragraph, or (`^5`) the start of one; null: put in by them */
type Old = { of: number | string | null; from: number; to: number }
type Spend = (n: number) => void

/** `text` with the changes `cuts` made, and what they took out of it; `look`: they leave it. Stretches that follow one another are one */
function changed(text: Old[], cuts: readonly Cut[], look = false): [text: Old[], took: Old[]] {
  const read = reader(text)
  const took: Old[][] = []
  let done = 0
  const parts = cuts.map(([at, del, ins]) => {
    const head = read(at - done)
    took.push(read(del))
    done = at + del
    return head.concat(look ? took[took.length - 1] : { of: null, from: 0, to: ins })
  })
  const out: Old[] = []
  for (const x of [...parts, read(Infinity)].flat()) {
    const last = out[out.length - 1]
    if (last && last.of === x.of && (x.of === null || last.to === x.from)) out[out.length - 1] = { ...last, to: last.to + x.to - x.from }
    else if (x.from < x.to) out.push(x)
  }
  return [out, took.flat()]
}

/** the text of a paragraph some ops change, in rows of stretches: a change goes through those it is in only */
class LongText {
  private rows: { list: Old[]; n: number }[] = []
  constructor(
    list: Old[],
    private spend: Spend,
  ) {
    this.put(0, 0, list)
  }

  private put(at: number, del: number, list: Old[]) {
    this.spend(list.length + 1)
    const rows: LongText['rows'] = []
    for (let i = 0; i < list.length; ) {
      const row = list.slice(i, list.length - i < 400 ? undefined : i + 200)
      rows.push({ list: row, n: row.reduce((n, x) => n + x.to - x.from, 0) })
      i += row.length
    }
    this.rows.splice(at, del, ...rows)
  }

  /** replaces `del` characters at `at` by `ins` others (`look`: they stay): what it took out */
  change(at: number, del: number, ins: number, look?: boolean): Old[] {
    let i = 0
    let start = 0
    while (i < this.rows.length - 1 && start + this.rows[i].n < at) start += this.rows[i++].n
    let end = i
    let to = start
    while (end < this.rows.length && (end === i || to < at + del)) to += this.rows[end++].n
    this.spend(i)
    const [text, took] = changed(this.rows.slice(i, end).flatMap((r) => r.list), [[at - start, del, ins]], look)
    this.put(i, end - i, text)
    return took
  }

  all(): Old[] {
    return this.rows.flatMap((r) => r.list)
  }
}

/** what each of `ops`, made one after the other, replaced of the text there was before them all (nothing: it is not one of those `asked`) */
function replaced(ops: DocxOp[], asked: (op: DocxOp) => boolean, spend: Spend): Old[][] {
  const texts = new Map<number, LongText>()
  const textOf = (pid: number) => {
    const text = texts.get(pid) ?? new LongText([{ of: pid, from: 0, to: FAR }], spend)
    texts.set(pid, text)
    return text
  }
  return ops.map((op) => {
    if (!asked(op)) return []
    if (op.t === 'text') {
      const { at, del } = inReach(op)
      return parts({ ...op, at, del }).flatMap((p) => textOf(op.pid).change(p.at, p.del, plen(p.ins as RRun[]), op.look))
    }
    const e = op.t === 'paras' && editOf(op)
    if (!e) return []
    // (the parts of a paragraph a page break cuts are one text)
    let read = reader<Old>([])
    const was = e.before.map((pid, i): Old[] => {
      const part = i > 0 && pid === e.before[i - 1]
      if (!part) read = reader(textOf(pid).all())
      return part ? read(1 + e.base[i].length) : [...(i ? [{ of: `^${pid}`, from: 0, to: 1 }] : []), ...read(e.base[i].length)]
    })
    const [text, took] = changed(was.flat(), e.cuts)
    for (const pid of e.before) texts.set(pid, new LongText([], spend))
    read = reader(text)
    let list: Old[] = []
    e.next.forEach((p, i) => {
      const end = i ? read(1) : []
      const now = read(plen(p.runs as RRun[]))
      if (i > 0 && p.pid === e.next[i - 1].pid) list.push(...end, ...now)
      else list = now
      if (p.pid !== e.next[i + 1]?.pid) texts.set(p.pid!, new LongText(list, spend))
    })
    return took
  })
}

/** whether an op is of a paragraph that ops of both `a` and `b` are of, or of one joined with it or split from it */
function met(a: DocxOp[], b: DocxOp[]): (op: DocxOp) => boolean {
  const up = new Map<number, number>()
  const top = (pid: number): number => {
    let at = pid
    for (let next = up.get(at); next !== undefined; next = up.get(at)) {
      up.set(at, up.get(next) ?? next)
      at = next
    }
    return at
  }
  const pids = (op: DocxOp): number[] => (op.t === 'text' ? [op.pid] : op.t === 'paras' ? [...op.before, ...op.next.map((p) => p.pid!)] : [])
  const of = (ops: DocxOp[]) => {
    const all = ops.map(pids)
    for (const [first, ...rest] of all) for (const pid of rest) if (top(pid) !== top(first)) up.set(top(pid), top(first))
    return () => new Set(all.flatMap(([first]) => (first === undefined ? [] : [top(first)])))
  }
  const sides = [of(a), of(b)].map((side) => side())
  return (op) => {
    const [pid] = pids(op)
    return pid !== undefined && sides.every((side) => side.has(top(pid)))
  }
}

/** A change of paragraphs that a change of blocks sequenced first took apart or joined: see `parasInBlocks` */
function parasOverBlocks(op: Extract<DocxOp, { t: 'paras' }>, prior: Extract<DocxOp, { t: 'blocks' }>): DocxOp | null {
  const { cut, text, to } = parasInBlocks(op, prior)
  const made = to === undefined ? [] : op.next.filter((p) => p.pid !== undefined && !op.before.includes(p.pid))
  if (made.length) return { t: 'blocks', before: [], prev: { p: to! }, next: made }
  return text !== undefined ? text : cut.reduce((o: DocxOp | null, x) => (o?.t === 'paras' ? parasOverText(o, x) : o), op)
}

/** `op`, an edit of paragraph `pid`, after a merge of cells that left it out: see `into` of `DocxOp` */
function intoMerged<T extends Extract<DocxOp, { t: 'text' | 'paras' }>>(op: T, pid: number, prior: Extract<DocxOp, { t: 'blocks' }>): T {
  const to = toldBy(prior).into.get(pid)
  return to === undefined ? op : { ...op, into: to }
}

/**
 * What the ops of a step took out on either side of a place in the text, of what was there before them: the place is
 * after `left` characters of that (paragraph starts too), and before `right`. `list`: something put in at the place, as
 * it was before it was moved past each of those ops
 */
function sidesOf(list: [op: Text, by: DocxOp][]): { left?: number; right?: number } {
  let [left, right] = [0, 0]
  // what the ops made so far put in, of the text as it is now
  let own: [from: number, to: number][] = []
  for (const [k, [op, by]] of list.entries()) {
    const e = by.t === 'paras' ? editOf(by) : undefined
    const i = e ? e.before.indexOf(op.pid) : 0
    if (!(by.t === 'text' || e) || i < 0 || (e && own.length)) return {}
    const at = op.at + (e ? e.base.slice(0, i).reduce((n, t) => n + t.length + 1, 0) : 0)
    let gone = 0
    const cuts = e ? e.cuts : parts(by as Text).map((p): Cut => {
      const cut: Cut = [p.at - gone, p.del, plen(p.ins as RRun[])]
      gone += cut[2] - cut[1]
      return cut
    })
    const theirs = (from: number, to: number) => own.reduce((n, [a, z]) => n - Math.max(0, Math.min(z, to) - Math.max(a, from)), Math.max(0, to - from))
    for (const [x, del] of cuts) {
      left += theirs(x, Math.min(x + del, at))
      right += theirs(Math.max(x, at), x + del)
    }
    const next = list[k + 1]?.[0]
    if (!next) break
    if (e || next.pid !== op.pid) {
      if (cuts.some(([x, del]) => x <= at && x + del >= at)) return {}
      continue
    }
    const now: typeof own = []
    let grown = 0
    let from = 0
    for (const [x, del, ins] of [...cuts, [Infinity, 0, 0]]) {
      for (const [a, z] of own) if (Math.min(z, x) > Math.max(a, from)) now.push([Math.max(a, from) + grown, Math.min(z, x) + grown])
      if (ins) now.push([x + grown, x + grown + ins])
      grown += ins - del
      from = x + del
    }
    own = now
  }
  return { left, right }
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

/** maps an offset through an edit of the text, using the common prefix / suffix */
function mapByDiff(o: number, before: string, after: string): number {
  const d = textDiff(before, after)
  if (!d || o <= d.at) return o
  return o >= d.at + d.del ? o - d.del + d.ins : d.at + d.ins
}

const sameProps = (a: Paragraph, b: Paragraph) =>
  a.pid === b.pid &&
  a.from === b.from &&
  a.sid === b.sid &&
  !!a.pb === !!b.pb &&
  a.keepSect === b.keepSect &&
  JSON.stringify(a.pd ?? null) === JSON.stringify(b.pd ?? null) &&
  JSON.stringify(a.ps) === JSON.stringify(b.ps) &&
  JSON.stringify(a.orig ?? null) === JSON.stringify(b.orig ?? null)

// ---------------------------------------------------------------- adapter

export class DocxCollab implements Adapter<DocxOp> {
  private host?: DocxHost
  /** > 0 while this adapter drives the editor (its commits are not local ops) */
  private suppress = 0
  /** resource key → this client's value ({ rid, path } for images, link key for links) */
  private res = new Map<string, { rid: string; path: string } | string>()
  /** this client's rid / link key → resource key */
  private resKey = new Map<string, string>()
  private results = new WeakMap<DocxOp, unknown>()
  private snap: { a: DPos; f: DPos; text: Map<string, string>; focused: boolean; all: boolean } | null = null
  /** a collaborator's op → the batch it came in, and the ops sequenced before it that its author had not seen */
  private merges = new WeakMap<DocxOp, { ops: DocxOp[]; prior: DocxOp[]; sent: DocxOp[] }>()
  /** the model was changed since the last `settled` */
  private touchedModel = false
  private site = 0
  private counter = 0
  private offHost?: () => void
  /** sends presence (set by the session owner) */
  onPresence?: (p: DocxPresence) => void
  private lastPresence = ''
  private raf = 0

  /** registers a local op the editor already applied */
  push?: (op: DocxOp, undo: Undo) => void
  /** shares a local op through the session (applied by `apply`) */
  submit?: (op: DocxOp) => Promise<unknown>

  constructor(private client: DocumentClient) {}

  // ---------------------------------------------------------------- wiring

  ready(): Promise<void> {
    return new Promise((resolve) => {
      this.offHost = watchHost<DocxHost>(this.client, 'docx', (h) => {
        if (this.host?.editor === h.editor) return
        if (this.host) this.host.editor.onCommit = undefined
        this.host = h
        h.editor.onCommit = (c) => this.onCommit(c)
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
  }

  dispose() {
    this.offHost?.()
    if (this.host) this.host.editor.onCommit = undefined
    if (typeof document !== 'undefined') document.removeEventListener('selectionchange', this.onSel)
    if (this.raf) cancelAnimationFrame(this.raf)
  }

  captures(method: keyof Methods): boolean {
    if (method === 'comments.set') return true
    // paragraph / table writes mirror model changes (captured by DocxEditor.onCommit)
    return !this.suppress && !READS.has(method) && method !== 'docx.edit' && method !== 'docx.table' && method.startsWith('docx.')
  }

  /** client.call interceptor: package resources and document-level calls become ops */
  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined {
    if (!this.submit || !this.captures(method)) return undefined
    switch (method) {
      case 'comments.set':
        return this.submit({ t: 'comment', cid: args[0] as string, c: args[1] as CommentOp['c'] })
      case 'docx.image': {
        const bytes = new Uint8Array((args[0] as ArrayBuffer).slice(0))
        return this.submit({ t: 'image', key: this.key(), bytes, ext: args[1] as string })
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

  /** every block of paragraph `pid` (page-break parts) with its address */
  /**
   * An edit's paragraphs, whole: a paragraph a page break cuts is parts of one pid, and the editor gives only the parts
   * it changed. A copy that receives the op replaces every part of its pids (`region`): one part sent made the others
   * go, the page break with them. The parts of those pids around the edited ones are added, before and after.
   */
  private whole(before: Paragraph[], next: Paragraph[]): { before: Paragraph[]; next: Paragraph[] } {
    if (!next.length || next[0].pid === undefined) return { before, next }
    const at = this.locate(next[0].pid).find((l) => l.list[l.index] === next[0])
    if (!at) return { before, next }
    const list = at.list
    const end = at.index + next.length - 1
    if (next.some((p, i) => list[at.index + i] !== p)) return { before, next }
    const pids = new Set([...before, ...next].flatMap((p) => (p.pid !== undefined ? [p.pid] : [])))
    const ours = (b: Block | undefined) => b?.t === 'p' && b.pid !== undefined && pids.has(b.pid)
    let s = at.index
    let e = end
    while (s > 0 && ours(list[s - 1])) s--
    while (e < list.length - 1 && ours(list[e + 1])) e++
    if (s === at.index && e === end) return { before, next }
    return {
      before: [...(list.slice(s, at.index) as Paragraph[]), ...before, ...(list.slice(end + 1, e + 1) as Paragraph[])],
      next: list.slice(s, e + 1) as Paragraph[],
    }
  }

  /**
   * A change of top-level blocks, its paragraphs whole (see `whole`): a copy that receives it finds them by pid, every
   * part of one, and a table put after the last part of a paragraph a page break cuts took the first part away there.
   * The parts of the paragraphs at its two ends that it left out are added, before and after.
   */
  private wholeBlocks(bi: number, before: Block[], next: Block[]): { bi: number; before: Block[]; next: Block[] } {
    const blocks = this.st.blocks
    const pidOf = (b: Block | undefined) => (b?.t === 'p' ? b.pid : undefined)
    const first = pidOf(next[0] ?? before[0])
    const last = pidOf(next[next.length - 1] ?? before[before.length - 1])
    let s = bi
    let e = bi + next.length
    while (first !== undefined && s > 0 && pidOf(blocks[s - 1]) === first) s--
    while (last !== undefined && e < blocks.length && pidOf(blocks[e]) === last) e++
    if (s === bi && e === bi + next.length) return { bi, before, next }
    return { bi: s, before: [...blocks.slice(s, bi), ...before, ...blocks.slice(bi + next.length, e)], next: blocks.slice(s, e) }
  }

  private locate(pid: number): { list: Block[]; index: number; pa: string; p: Paragraph }[] {
    const out: { list: Block[]; index: number; pa: string; p: Paragraph }[] = []
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'p') {
        if (b.pid === pid) out.push({ list: this.st.blocks, index: bi, pa: String(bi), p: b })
      } else if (b.t === 'tbl')
        b.rows.forEach((r, ri) =>
          r.cells.forEach((cell, ci) =>
            cell.blocks.forEach((x, pi) => {
              if (x.t === 'p' && x.pid === pid) out.push({ list: cell.blocks, index: pi, pa: `${bi}.${ri}.${ci}.${pi}`, p: x })
            }),
          ),
        )
    })
    return out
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
    if (x.t === 'img') {
      const ck = (x as { ck?: string }).ck
      const r = ck ? this.res.get(ck) : undefined
      return r && typeof r === 'object' ? { ...x, rid: r.rid, target: r.path } : x
    }
    if (x.t === 'text') {
      const ck = (x as { lck?: string }).lck
      const r = ck ? this.res.get(ck) : undefined
      return typeof r === 'string' ? { ...x, lk: r } : x
    }
    if (x.t === 'p') return { ...x, runs: x.runs.map((r) => this.remap(r)) }
    if (x.t === 'tbl') return { ...x, rows: x.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map((b) => this.remap(b)) })) })) }
    return x
  }

  /**
   * Tags runs referring to resources made by resource ops, so others can map them: by the resource the run refers to
   * now. (A run keeps the tag it came with when it is given another link: what it names is the link it had. Kept, the
   * others mapped the run back to that link: the new address shown, the old one written in the file.)
   */
  private tag<T extends Block | Inline>(x: T): T {
    if (x.t === 'img') return keyed(x, 'ck', x.rid ? this.resKey.get(x.rid) : undefined) as T
    if (x.t === 'text') return keyed(x, 'lck', x.lk ? this.resKey.get(x.lk) : undefined) as T
    if (x.t === 'p') return { ...x, runs: x.runs.map((r) => this.tag(r)), caret: undefined }
    if (x.t === 'tbl') return { ...x, rows: x.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map((b) => this.tag(b)) })) })) }
    return x
  }

  private async fetchRes(op: DocxOp) {
    checkOp(op)
    if (op.t === 'image' && !this.res.has(op.key)) {
      const r = await this.client.direct('docx.image', op.bytes.slice().buffer as ArrayBuffer, op.ext)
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
    }
  }

  // ---------------------------------------------------------------- local capture

  private onCommit(c: DocxCommit) {
    if (this.suppress || !this.push) return
    if (c.kind === 'paras') {
      const step = stepOf({ back: c.back, step: this.site && c.step !== undefined ? `${this.site}.${c.step}` : undefined })
      const { before: b, next: n } = this.whole(c.before, c.next)
      if (b.length === 1 && n.length === 1 && b[0].pid !== undefined && sameProps(b[0], n[0]) && this.locate(b[0].pid).length === 1) {
        const d = editedAt(b[0], n[0], c.keep)
        if (!d) return
        const look = !c.over && runsText(d.ins as RRun[]) === runsText(sliceRuns(b[0].runs as RRun[], d.at, d.at + d.del))
        this.push({ t: 'text', pid: b[0].pid, at: d.at, del: d.del, ins: d.ins.map((r) => this.tag(r)), ...(c.over ? { over: true } : {}), ...(look ? { look } : {}), ...step }, [{ t: 'paras', before: b, next: n }])
        return
      }
      this.push({ t: 'paras', before: b.map((p) => p.pid!), next: n.map((p) => this.tag(p)), base: b.map((p) => runsText(p.runs as RRun[])), ...replacedBy(b, n, c), ...(c.over ? { over: true } : {}), ...step }, [{ t: 'paras', before: b, next: n }])
      return
    }
    const w = this.wholeBlocks(c.bi, c.before, c.next)
    const prev = w.bi > 0 ? bkey(this.st.blocks[w.bi - 1]) : null
    // (a paragraph that is in both and is another object: the edit wrote it, the others it only kept in place)
    const set = w.next.flatMap((b) => (b.t === 'p' && b.pid !== undefined && w.before.some((x) => x.t === 'p' && x.pid === b.pid && x !== b) ? [b.pid] : []))
    // (what the cells of the tables taken away, or of the rows and columns taken out of one, held)
    const kept = new Set(pidsOf(w.next))
    const gone = pidsOf(w.before.filter((b) => b.t === 'tbl')).filter((pid) => !kept.has(pid))
    const moved = c.moved && movedIn(w.before, w.next, c.moved, set)
    const told = this.toldOfCells(w.before, w.next)
    set.push(...told.set)
    this.push(
      { t: 'blocks', before: w.before.map(bkey).filter((k): k is BKey => !!k), prev, next: w.next.map((b) => this.tag(b)), ...(set.length ? { set } : {}), ...(gone.length ? { gone } : {}), ...(moved ? { moved } : {}), ...told.op },
      [{ t: 'blocks', before: w.before, next: w.next, prev, at: w.bi }],
    )
  }

  /** what a change of tables says of their cells: see `cells`, `into` and `set` of `DocxOp` */
  private toldOfCells(before: Block[], next: Block[]): { set: number[]; op: { cells?: boolean; into?: [number, number][] } } {
    const set: number[] = []
    const into: [number, number][] = []
    let cells = false
    for (const t of next) {
      const was = t.t === 'tbl' && before.find((b): b is Table => b.t === 'tbl' && matches(b, bkey(t)!))
      if (!was) continue
      cells = true
      const old = new Set(parasOf(was))
      const pids = new Set(pidsOf([was]))
      for (const p of parasOf(t)) if (!old.has(p) && pids.has(p.pid!)) set.push(p.pid!)
      into.push(...mergedInto(was, t))
    }
    return { set: uniq(set), op: { ...(cells ? { cells } : {}), ...(into.length ? { into } : {}) } }
  }

  // ---------------------------------------------------------------- adapter

  takes(op: DocxOp): boolean {
    return isObj(op) && isChange(op)
  }

  /**
   * Text ops moved past one that took out what was around their place (`gone`), and then past one that put something in
   * right there (`lost`: which of the two comes first is not known any more)
   */
  private places = new WeakMap<DocxOp, 'gone' | 'lost'>()

  transform(op: DocxOp, prior: DocxOp, seen = false): DocxOp | null {
    const r = this.moved(op, prior, seen)
    if (!r || r === op || op.t !== 'text') return r
    const was = this.places.get(op)
    const cut = prior.t === 'text' ? prior.del > 0 && prior.at <= op.at + op.del && op.at <= prior.at + prior.del : prior.t === 'paras'
    const now = was && prior.t === 'text' && !prior.del && prior.at === op.at ? 'lost' : (was ?? (cut ? 'gone' : undefined))
    if (now) this.places.set(r, now)
    return r
  }

  private moved(op: DocxOp, prior: DocxOp, seen: boolean): DocxOp | null {
    if (op.t === 'blocks' && prior.t === 'text') return parts(prior).reduce(blocksOverText, op)
    if (op.t === 'blocks' && prior.t === 'paras') return blocksOverParas(op, prior)
    if (op.t === 'paras' && prior.t === 'text') return parasOverText(op, prior)
    if (op.t === 'paras' && prior.t === 'paras') return parasOverParas(op, prior, seen)
    if (op.t === 'paras' && prior.t === 'blocks') {
      // (a paragraph it only kept in place is as it was, those in the cells of a table it changed too)
      const kept = new Set([...prior.before.flatMap((k) => ('p' in k ? [k.p] : [])), ...(toldBy(prior).cells ? pidsOf(prior.next.filter((b) => b.t === 'tbl' && prior.before.some((k) => matches(b, k)))) : [])])
      for (const pid of toldBy(prior).set) kept.delete(pid)
      const now = parasOverBlocks(op, prior)
      return now?.t === 'paras' ? missing(intoMerged(now, op.before[0], prior), pidsOf(prior.next).filter((pid) => !kept.has(pid))) : now
    }
    if (op.t !== 'text') return op
    if (prior.t === 'text' && prior.pid === op.pid) {
      const [a, b] = [inReach(op), inReach(prior)]
      const r = seen ? across(b, a)[1] : across(a, b)[0]
      // (one next to what the other took out is another op by it too: its place was before that, see `Theirs.was`)
      return r === a && prior.del > 0 && (prior.at === op.at || prior.at + prior.del === op.at) ? { ...r } : r
    }
    if (prior.t === 'paras' && (prior.before.includes(op.pid) || prior.next.some((p) => p.pid === op.pid))) {
      // the paragraph was rewritten: the splice goes where its place is now (without the text the paragraphs had: kept, clamped, while the paragraph still exists)
      return textOverParas(op, prior)
    }
    if (prior.t === 'blocks') {
      const placed = textOverBlocks(op, prior)
      // (what it keeps goes with the rest, when that is in one place still)
      if (op.kept && placed !== undefined && placed?.del !== op.del) return textOverBlocks(largest(op), prior) ?? null
      if (placed !== undefined) return placed
      if (prior.before.some((k) => 'p' in k && k.p === op.pid) && !pidsOf(prior.next).includes(op.pid)) return null
      return intoMerged(op, op.pid, prior)
    }
    return op
  }

  private touched(op: DocxOp): string[] {
    switch (op.t) {
      case 'text':
        return ['p' + op.pid]
      case 'paras':
        return [...op.before, ...op.next.map((p) => p.pid!)].map((p) => 'p' + p)
      case 'comment':
        return ['c' + op.cid]
      case 'blocks': {
        const keys = [...op.before, ...(op.prev ? [op.prev] : []), ...op.next.map(bkey).filter((k): k is BKey => !!k)]
        const out = keys.map((k) => ('p' in k ? 'p' + k.p : 't' + (k.item ?? 'n' + k.tid)))
        for (const pid of pidsOf(op.next)) out.push('p' + pid)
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
    const d = await this.client.direct('collab.digest')
    // (a write started meanwhile: the fingerprint may be of half of it)
    return ed.busy ? undefined : (d ?? undefined)
  }

  conflicts(pending: DocxOp[], remote: DocxOp[]): boolean {
    const mine = new Set(pending.flatMap((o) => this.touched(o)))
    // (the revert of a change of a table puts back its cells as they were: with those someone added a paragraph to since)
    for (const o of pending) if (o.t === 'blocks' && toldBy(o).cells) for (const b of this.st.blocks) if (b.t === 'tbl' && o.next.some((x) => matches(x, bkey(b)!))) for (const p of parasOf(b)) mine.add('p' + p.pid)
    return remote.some((o) => this.touched(o).some((k) => mine.has(k)))
  }

  pessimistic(op: DocxOp): boolean {
    return op.t === 'call'
  }

  async prepare(ops: DocxOp[]) {
    // never rebuild paragraphs under an active IME composition
    while (this.host?.editor.input.isComposing) await new Promise((r) => setTimeout(r, 50))
    for (const op of ops) await this.fetchRes(op)
    this.capture()
  }

  async apply(op: DocxOp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    switch (op.t) {
      case 'comment':
        return applyComment(this.client, op)
      case 'image':
      case 'link':
        await this.fetchRes(op)
        return { result: this.res.get(op.key) }
      case 'call': {
        await this.fetchRes(op)
        const result = this.results.get(op)
        // a style added to the document, or one given another look: the editor shows it (once, whoever asked)
        if ((op.method === 'docx.style' || op.method === 'docx.styleSet') && result && typeof result === 'object' && this.host) this.ed.styled(result as { styles: StyleInfo[] })
        // the page setup changed: every editor lays the pages out again
        if (op.method === 'docx.page' && result && typeof result === 'object' && this.host) this.ed.paged(result as PageSetResult)
        if (op.method === 'docx.hf' && result && typeof result === 'object' && this.host) this.ed.hfed(result as HFSetResult)
        return { result }
      }
    }
    checkOp(op)
    if (!this.host) throw new Error('Document editor not ready')
    if (kind === 'remote' || kind === 'replay') this.capture()
    this.touchedModel = true
    this.suppress++
    try {
      const undo = this.run(op)
      // the editor's own undo steps of these paragraphs keep what the collaborator did in them
      if (kind === 'remote' && undo) {
        this.ed.remoteEdit(undo.flatMap((s) => (s.t === 'paras' ? [...s.before, ...s.next].flatMap((p) => (p.pid !== undefined ? [p.pid] : [])) : [])), joinOf(op))
        this.brought(op, undo)
      }
      return { undo }
    } finally {
      this.merges.delete(op)
      this.suppress--
    }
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

  merged(ops: DocxOp[], prior: DocxOp[], sent: DocxOp[]) {
    const m = { ops, prior, sent }
    for (const op of ops) if (op.t === 'paras') this.merges.set(op, m)
  }

  alike(ops: DocxOp[], prior: DocxOp[]): (DocxOp[] | null)[] {
    let left = WORK
    const spend = (n: number) => {
      if ((left -= n) < 0) throw new Error('Collaboration: too many changes at once')
    }
    const both = met(ops, prior)
    // what each took of a text, from its start on, and how far those up to it go (a look takes nothing out: others may be of the same)
    type Took = { from: number; to: number; k: number; far: number }
    const theirs = new Map<string, Took[]>()
    const lists = (of: Old['of']) => ['', 'look '].map((look) => `${look}${of}`)
    replaced(prior, both, spend).forEach((took, k) => {
      const op = prior[k]
      for (const { of, from, to } of took) {
        if (of === null) continue
        const key = lists(of)[op.t === 'text' && op.look ? 1 : 0]
        const x = { from, to, k, far: to }
        theirs.get(key)?.push(x) ?? theirs.set(key, [x])
      }
    })
    for (const list of theirs.values()) {
      list.sort((a, b) => a.from - b.from)
      for (let i = 1; i < list.length; i++) list[i].far = Math.max(list[i - 1].far, list[i].to)
    }
    return replaced(ops, both, spend).map((took) => {
      const same = new Set<number>()
      for (const x of took)
        for (const key of lists(x.of)) {
          const list = theirs.get(key) ?? []
          let [lo, hi] = [0, list.length]
          while (lo < hi) {
            const mid = (lo + hi) >> 1
            if (list[mid].from < x.to) lo = mid + 1
            else hi = mid
          }
          for (; lo > 0 && list[lo - 1].far > x.from; lo--) {
            spend(10)
            if (list[lo - 1].to > x.from) same.add(list[lo - 1].k)
          }
        }
      return [...same].sort((a, b) => a - b).map((k) => prior[k])
    })
  }

  /** what a collaborator's ops replaced, told to the editor for the undo of its steps: see `DocxEditor.remoteCuts` */
  landed(ops: (DocxOp | null)[], were: Before<DocxOp>[][], sent: DocxOp[], alike: (DocxOp[] | null)[]) {
    if (!this.host) return
    // (what gives its text another look takes none out, however much of it is left)
    const gone = (op: DocxOp) => (op.t === 'text' ? (op.look ? 0 : op.del - keptIn(op)) : op.t === 'paras' ? (editOf(op)?.cuts.reduce((n, [, del]) => n + del, 0) ?? NaN) : 0)
    const puts = (op: DocxOp) => (op.t === 'text' ? !op.look && plen(op.ins as RRun[]) > keptIn(op) : op.t !== 'paras' || !!editOf(op)?.cuts.some(([, , ins]) => ins))
    // when the steps here were made that `ops` are of
    const made = (ops: DocxOp[] | null) =>
      ops?.flatMap((op) => {
        const [site, step] = stepOf(op as StepOf).step?.split('.') ?? [`${this.site}`]
        return site === `${this.site}` ? [step === undefined ? undefined : Number(step)] : []
      }) ?? [undefined]
    // where it put something in before a step here was made, for the steps it may be next to
    const place = (list: Before<DocxOp>[]): { was?: Was[] } => {
      if (!list.length) return {}
      // (of the ops that made a step, one after the other, or undid it: where it was before the first)
      const runs: { step: number; of: Before<DocxOp>[] }[] = []
      for (const x of list) {
        const [step] = made([x[1]])
        const last = runs[runs.length - 1]
        if (step === undefined) continue
        if (last?.step === step && !stepOf(x[1] as StepOf).back && !stepOf(last.of[0][1] as StepOf).back) last.of.push(x)
        else runs.push({ step, of: [x] })
      }
      const was = runs.flatMap(({ step, of }): Was[] => {
        const [[op]] = of
        if (op.t === 'text') return of.some(([x]) => x.t !== 'text' || x.del || this.places.get(x) === 'lost') || !of.some(([x, by]) => by.t !== 'text' || (x.t === 'text' && x.at >= by.at && x.at <= by.at + by.del)) ? [] : [{ step, pid: op.pid, at: op.at, ...sidesOf(of as [Text, DocxOp][]) }]
        const [last] = of[of.length - 1]
        const e = last.t === 'paras' && editOf(last)
        return e ? putAt(e).map((x) => ({ step, ...x })) : []
      })
      return { was }
    }
    this.ed.remoteCuts(
      ops.flatMap((op, i): { pids: number[]; edit?: Theirs | null; shared: (number | undefined)[] }[] => {
        const was = were[i].at(-1)?.[0]
        const of = (x: DocxOp) => this.touched(x.t === 'blocks' ? { ...x, prev: null } : x).flatMap((k) => (k[0] === 'p' ? [Number(k.slice(1))] : []))
        const pids = of(op ?? was ?? sent[i])
        // (the paragraphs it is not of any more, a step here having taken them away: when that is undone they are there as it left them)
        const has = new Set(pids)
        const older = op && was ? uniq([...of(was), ...of(sent[i])]).filter((pid) => !has.has(pid)) : []
        // the steps here that deleted some of what it deleted: what those give back is not told from the step (nor, when
        // it only gave another look, of text it put back so). None knows it: what it did is not known, or nothing is left
        // of what it put in
        const shared = gone(sent[i]) !== 0 || (op && puts(op)) ? made(alike[i]) : []
        if (op ? Number.isNaN(gone(op)) : puts(sent[i])) shared.push(undefined)
        const none = (pids: number[]) => (pids.length && shared.length ? [{ pids, edit: null, shared }] : [])
        if (!op || !pids.length) return none([...pids, ...older])
        if (op.t === 'text') return [{ pids, edit: { pid: op.pid, at: op.at, del: op.del, ins: op.ins, ...(op.over === true ? { over: true } : {}), ...(op.look ? { look: true } : {}), ...(op.kept ? { kept: op.kept } : {}), ...stepOf(op), ...place(were[i]) }, shared }, ...none(older)]
        const edit = op.t === 'paras' ? editOf(op) : undefined
        return [{ pids, shared, edit: edit && { ...edit, ...(op.t === 'paras' ? stepOf(op) : {}), ...place(were[i]) } }, ...none(older)]
      }),
    )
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
  private run(op: DocxOp): Undo {
    const ed = this.ed
    if (op.t === 'text') {
      const locs = this.locate(op.pid)
      const into = goesInto(op)
      if (!locs.length && into !== undefined && op.ins.length) return this.backInto(into, [{ pid: op.pid, runs: op.ins.map((r) => this.remap(r)) }])
      if (locs.length !== 1 || !ed.para(locs[0].pa)) return null
      const p = locs[0].p
      const next: Paragraph = { ...p, runs: spliceRuns(p.runs, op.at, op.del, op.ins.map((r) => this.remap(r))), edited: true }
      // (converted again: the look of what the op brings is this copy's, see `run`)
      ed.replace([locs[0].pa], [next], this.sel(), { history: false, label: 'collab', want: true })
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
      ed.replace(region, next, this.sel(), { history: false, label: 'collab', want: true })
      steps.push({ t: 'paras', before, next })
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
      const { set, gone, cells, into } = toldBy(op)
      if (cells) {
        const had = new Set([...pidsOf(op.next), ...gone])
        next = next.map((b) => {
          const k = b.t === 'tbl' && bkey(b)
          const cur = k && op.before.some((x) => matches(b, x)) ? before.find((x): x is Table => x.t === 'tbl' && matches(x, k)) : undefined
          return cur && b.t === 'tbl' ? keepCells(b, cur, had, set, into) : b
        })
      }
      // paragraphs around a table keep their current text: the op is about the blocks, not their content. One that a
      // concurrent edit took away stays away (its text went where that edit put it; the file wouldn't get it back)
      const cur = new Map(before.flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [[b.pid, b] as const] : [])))
      const had = new Set(op.before.flatMap((k) => ('p' in k ? [k.p] : [])))
      // (those the op wrote itself come as it has them: the first half of a paragraph a pasted table split)
      next = next.flatMap((b) => (b.t === 'p' && b.pid !== undefined && had.has(b.pid) ? (cur.has(b.pid) ? [set.has(b.pid) ? b : cur.get(b.pid)!] : []) : [b]))
      // nor is a block put in twice: one this op brings back may still be there, elsewhere (its removal found another
      // table between its blocks, the collaborator's undo of it then did nothing, their redo does the same)
      next = notElsewhere(this.st.blocks, bi, count, next)
      ed.replaceBlocks(bi, count, next, null, false, true)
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

  revert(undo: unknown) {
    const cm = revertComment(this.client, undo)
    if (cm) return cm
    const u = undo as Undo
    if (!u || !this.host) return
    this.capture()
    this.touchedModel = true
    this.suppress++
    try {
      for (let i = u.length - 1; i >= 0; i--) this.undoStep(u[i])
    } finally {
      this.suppress--
    }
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
    const cur = new Map(this.st.blocks.slice(bi, bi + u.next.length).flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [[b.pid, b] as const] : [])))
    // a paragraph the step kept in place stays as it is now; one the step wrote (it put another object there) and
    // nobody edited since goes back to what it was: the paragraph a pasted table split is whole again
    const back = u.before.map((b) => {
      const now = b.t === 'p' && b.pid !== undefined ? cur.get(b.pid) : undefined
      if (!now) return b
      const put = u.next.find((x) => x.t === 'p' && x.pid === now.pid)
      return put && put !== b && ed.sameNow(put, now) ? b : now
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
    if (this.snap || !this.host) return
    const focused = this.ed.input.focused && !!this.ed.input.readSel()
    const sel = focused ? this.ed.input.sel() : this.ed.input.lastSel
    const a = sel && this.toD(sel.a)
    const f = sel && this.toD(sel.f)
    if (!a || !f) return
    const text = new Map<string, string>()
    for (const d of [a, f]) {
      const l = this.locate(d.pid)[d.k]
      if (l) text.set(`${d.pid}:${d.k}`, runsText(l.p.runs as RRun[]))
    }
    // a select-all held while a host's control has the focus: lastSel is only the pages shown, the selection is everything
    this.snap = { a, f, text, focused, all: !focused && this.ed.input.selectingAll }
  }

  /** the remembered selection in the current model */
  private sel(): Sel {
    const s = this.snap
    const fallback = { pa: '0', o: 0 }
    if (!s) return this.ed.input.lastSel ?? { a: fallback, f: fallback }
    const map = (d: DPos): Pos => {
      const l = this.locate(d.pid)[d.k] ?? this.locate(d.pid)[0]
      if (!l) return this.ed.input.lastSel?.f ?? fallback
      const was = s.text.get(`${d.pid}:${d.k}`)
      const now = runsText(l.p.runs as RRun[])
      return { pa: l.pa, o: was === undefined ? Math.min(d.o, now.length) : mapByDiff(d.o, was, now) }
    }
    return { a: map(s.a), f: map(s.f) }
  }

  settled() {
    const s = this.snap
    const touched = this.touchedModel
    this.touchedModel = false
    if (!this.host) return
    if (!s) {
      // nobody was editing: don't let the collaborators' edits focus the document
      if (touched) this.ed.pendingSel = null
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
    if (!s.focused) this.ed.input.lastSel = sel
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
