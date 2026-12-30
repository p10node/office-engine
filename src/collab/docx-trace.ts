/**
 * What the changes of a document's text took out and put in, told so that undo and redo can go through them again (#477).
 *
 * The paragraphs a change is of are seen as one row of elements: the start of a paragraph, its characters, a table. An op
 * says what its author had seen when they made it, and where in that it took out and put in something (`saw`). That never
 * changes, whatever the op is moved past: which of it others had taken out is found when an undo is asked for.
 */
import type { Block, Inline, Paragraph } from '../core/docx/types'
import { paraEdit, type Cut } from '../react/docx/merge'
import { normalize, plen, runsText, type RRun } from '../react/edit/rich'
import { toldBy } from './docx-blocks'
import { parts, type Splice } from './docx-text'
import type { DocxOp } from './docx'

/** what every op that changes text carries for this */
export interface Traced {
  /** the op's name: `author:number` */
  id?: string
  /**
   * the last revision its author had (their own ops aside; with a fraction: a part of the next batch too), and `n` elements
   * from the `a`th of paragraph or table `of` on (-1: its start) that they took out, 0: after that one alone they put
   * something in
   */
  saw?: { rev: number; at: [of: string, a: number, n: number][] }
  /** it takes back the step made by these ops, or (`on`) does it again; `again`: what an op before it left to do of that */
  turn?: { of: string[]; on: boolean; again?: true }
}

/** a change of the document as it was made in this copy */
export interface Change {
  before: Block[]
  next: Block[]
}

export type Edit = Extract<DocxOp, { t: 'text' | 'paras' | 'blocks' }>
/** what an op says its author had seen → the first op they had not, of those it met here in one of its paragraphs or tables */
export const crossed = new WeakMap<NonNullable<Traced['saw']>, string | undefined>()
const isEdit = (op: DocxOp): op is Edit => op.t === 'text' || op.t === 'paras' || op.t === 'blocks'

const isCount = (n: unknown): n is number => Number.isSafeInteger(n) && (n as number) >= 0
type Told = Traced & { author?: string }
const MAX_SAW_AT = 1000
const read = new WeakMap<DocxOp, Told>()
/** what an op says of the above, as far as it can be: it comes from anyone */
export function tracedBy(op: DocxOp): Told {
  if (typeof op !== 'object' || !op) return {}
  let told = read.get(op)
  if (told) return told
  const { id, saw, turn } = op as Traced
  const ok = (x: unknown): boolean => Array.isArray(x) && x.length === 3 && typeof x[0] === 'string' && isCount(x[1] + 1) && isCount(x[2])
  told = {
    ...(typeof id === 'string' ? { id, author: id.split(':')[0] } : {}),
    ...(saw && Number.isFinite(saw.rev) && saw.rev >= 0 && Array.isArray(saw.at) && saw.at.length <= MAX_SAW_AT && saw.at.every(ok) ? { saw } : {}),
    ...(turn && Array.isArray(turn.of) && turn.of.every((x) => typeof x === 'string') ? { turn: { of: turn.of, on: turn.on === true, ...(turn.again === true ? { again: true } : {}) } } : {}),
  }
  read.set(op, told)
  return told
}

const tableName = (t: { tid?: number; item?: number }) => `T${t.item ?? 'n' + t.tid}`
/** the name of a paragraph's start; of a further part of it, after a page break */
const PART = '¶+'
const isStart = (u: string) => u.length > 1

/** blocks as names of elements; undefined: one of them has none (a section break) */
function unitsOf(blocks: Block[]): string[] | undefined {
  const out: string[] = []
  for (const [i, b] of blocks.entries()) {
    const prev = blocks[i - 1]
    if (b.t === 'tbl') out.push(tableName(b))
    else if (b.t !== 'p' || b.pid === undefined) return undefined
    else {
      out.push(prev?.t === 'p' && prev.pid === b.pid ? PART : `¶${b.pid}`)
      for (const c of runsText(b.runs as RRun[]).split('')) out.push(c)
    }
  }
  return out
}

/** what was replaced, as the elements before and after tell it: of the same paragraphs, each its own */
function diff(a: string[], b: string[]): Cut[] {
  const [sa, sb] = [a, b].map((x) => x.flatMap((u, i) => (isStart(u) ? [i] : [])))
  if (sa.length > 1 && sa.length === sb.length && sa.every((x, i) => a[x] === b[sb[i]])) return sa.flatMap((x, i) => diff(a.slice(x, sa[i + 1]), b.slice(sb[i], sb[i + 1])).map(([at, d, n]): Cut => [at + x, d, n]))
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  if (pre === a.length && pre === b.length) return []
  if (/^[\uD800-\uDBFF]$/.test(a[pre - 1] ?? '')) pre--
  let suf = 0
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++
  if (/^[\uDC00-\uDFFF]$/.test(a[a.length - suf] ?? '')) suf--
  return [[pre, a.length - pre - suf, b.length - pre - suf]]
}

/** what a change of the text of one paragraph replaced */
function textCuts(op: Splice): Cut[] {
  if (op.look) return []
  let grown = 0
  return parts(op).map((p): Cut => {
    const cut: Cut = [p.at - grown, p.del, plen(p.ins as RRun[])]
    grown += cut[2] - cut[1]
    return cut
  })
}

/**
 * What a change of blocks replaced, `a` being its paragraphs and tables as it found them. Where it moved text between
 * paragraphs it says which characters it kept (`moved`): the texts do not tell that of equal ones.
 */
function blockCuts(op: Extract<Edit, { t: 'blocks' }>, a: string[]): Cut[] {
  const b = unitsOf(op.next)
  if (!b) return []
  const spans = toldBy(op).moved
  /** paragraph or table → where it starts, and its text */
  const rowsOf = (x: string[]) => {
    const starts = x.flatMap((u, i) => (isStart(u) && u !== PART ? [i] : []))
    return new Map(starts.map((s, k) => [x[s], { at: s, text: x.slice(s + 1, starts[k + 1]) }]))
  }
  const [was, now] = [rowsOf(a), rowsOf(b)]
  const kept: Cut[] = []
  for (const [u, { at, text }] of was) {
    const same = now.get(u)
    if (same) kept.push([at, same.at, 1])
    const its = spans.filter(([from]) => u === `¶${from}`)
    for (const [, x, y, to, o] of its) if (y > x) kept.push([at + 1 + x, (now.get(`¶${to}`)?.at ?? -1) + 1 + o, y - x])
    if (its.length || !same) continue
    if (text.join('') !== same.text.join('')) return diff(a, b)
    kept.push([at + 1, same.at + 1, text.length])
  }
  const cuts: Cut[] = []
  let [i, j] = [0, 0]
  for (const [x, y, n] of [...kept.sort((p, q) => p[0] - q[0]), [a.length, b.length, 0]]) {
    // (its text went elsewhere than in order, or it is not of these blocks)
    if (x < i || y < j) return diff(a, b)
    if (x > i || y > j) cuts.push([i, x - i, y - j])
    ;[i, j] = [x + n, y + n]
  }
  return cuts
}

/** what `op`, just made as `change`, says of itself */
export function sawAt(op: DocxOp, { before, next }: Change, rev: number): Traced['saw'] {
  const [a, b] = [unitsOf(before), unitsOf(next)]
  if (!a || !b) return undefined
  const at: [string, number, number][] = []
  const cuts = cutsOf(op, a, b)
  const alone = cuts.filter(([, , n]) => n).length === 1
  let [i, start] = [0, 0]
  const to = (g: number) => {
    for (; i <= g; i++) if (isStart(a[i]) && a[i] !== PART) start = i
  }
  for (const [g, d, n] of cuts) {
    if (n && alone && g) to(g - 1), at.push([a[start], g - start - 2, 0])
    for (let k = g; k < g + d; k++) {
      to(k)
      const last = at[at.length - 1]
      if (k > g && last[0] === a[start]) last[2]++
      else at.push([a[start], k - start - 1, 1])
      if (at.length > MAX_SAW_AT) return undefined
    }
  }
  return at.length <= MAX_SAW_AT ? { rev, at } : undefined
}

/** an op of the log, with the revision there was once it was applied (see `saw`); one not sequenced yet: after all others */
export interface Logged {
  op: DocxOp
  seq: number
}
/** tells where in `log` (which may grow) the first op before the `i`th is that the author of `op` had not seen; -1: they had seen all */
function unseenIn(log: Logged[]): (i: number, op: DocxOp) => number {
  /** author and what they had seen → where the search got to: many ops made offline have the same */
  const upTo = new Map<string, number>()
  return (i, op) => {
    const { saw, author } = tracedBy(op)
    if (!saw) return -1
    const key = `${author} ${saw.rev}`
    let k = upTo.get(key) ?? -1
    if (k < 0) {
      k = 0
      for (let end = i; k < end; ) {
        const mid = (k + end) >> 1
        if (log[mid].seq > saw.rev) end = mid
        else k = mid + 1
      }
    }
    while (k < i && tracedBy(log[k].op).author === author) k++
    upTo.set(key, k)
    return k < i ? k : -1
  }
}

// ---------------------------------------------------------------- undo and redo

/** what an undo or redo puts in place of `old`, blocks of the document that stand together */
export interface Plan {
  old: Block[]
  next: Block[]
  /** what of `old` it replaces */
  cuts: Cut[]
}

interface El {
  /** the character, or the name of the paragraph's start or the table */
  u: string
  /** the run it is in; the paragraph (whatever its text) or the table */
  r?: Inline
  b?: Block
  /** the op that put it in, and those that took it out */
  by?: string
  cut: string[]
  /** the one of `cut` that did not mean to: the merge took it along */
  lost?: string
  /** how many ops had been gone past when it was first seen */
  since?: number
  dead: boolean
  /** a table: as it was when it was put in or taken out */
  was?: Block
}

/** paragraphs and tables of the document that stood together at some time, with all that was taken out since in its place */
type Strip = El[]

/** puts `els` in at `at` (not as arguments of a call: a text may be longer than those can be) */
function insert(strip: Strip, at: number, els: El[]) {
  const rest = strip.splice(at)
  for (const list of [els, rest]) for (const e of list) strip.push(e)
}

const isParaStart = (e: El) => isStart(e.u) && e.u !== PART

function elementsOf(blocks: Block[]): El[] | undefined {
  const units = unitsOf(blocks)
  if (!units) return undefined
  const out: El[] = []
  for (const b of blocks) {
    out.push({ u: units[out.length], cut: [], dead: false, b })
    for (const r of b.t === 'p' ? b.runs : []) for (let n = plen([r] as RRun[]); n > 0; n--) out.push({ u: units[out.length], cut: [], dead: false, r })
  }
  return out
}

/** what `op` replaced, of the elements `a`; `b`: what it made of them */
function cutsOf(op: DocxOp, a: string[], b: string[]): Cut[] {
  if (op.t === 'text') return textCuts(op).map(([at, d, n]) => [Math.min(at + 1, a.length), Math.min(d, Math.max(0, a.length - 1 - at)), n])
  const cuts = op.t === 'paras' ? paraEdit(op.before, op.base, op.next, op.cuts, op.look)?.cuts.map(([at, d, n]): Cut => [at + 1, d, n]) : op.t === 'blocks' ? blockCuts(op, a) : undefined
  let [i, j] = [0, 0]
  for (const [at, d, n] of [...(cuts ?? []), [a.length, 0, 0] as Cut]) {
    for (; i < at; i++, j++) if (a[i] !== b[j]) return diff(a, b)
    ;[i, j] = [i + d, j + n]
  }
  return cuts && j === b.length ? cuts : diff(a, b)
}

/** in place of an op that took it out: it is there a second time */
const TWICE = ''

/** the text of a table's cells */
const textIn = (b: Block): string => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t === 'tbl' ? JSON.stringify(b.rows.map((r) => r.cells.map((c) => c.blocks.map(textIn)))) : '')

/**
 * The changes since a step gone through once more, each element staying in its place when it is taken out, with the ops
 * that took it out.
 */
class Replay {
  strips = new Set<Strip>()
  /** those of which it is not known any more what they hold */
  unsure = new Set<Strip>()
  /** the ops taken back */
  off = new Set<string>()
  /** paragraph start or table → where it was seen last */
  private home = new Map<string, { strip: Strip; e: El }>()
  /** the ops gone past */
  private past: Logged[] = []
  private firstUnseen = unseenIn(this.past)
  readonly named = new Map<string, Logged>()
  /** those of them that are an undo or redo */
  private turns: Logged[] = []

  constructor(log: Logged[], made: (op: DocxOp) => Change[] | undefined) {
    for (const x of log) this.step(x, made(x.op) ?? [])
  }

  /** whether an element is in the document, by the ops that count */
  holds(e: El): boolean {
    return !(e.by !== undefined && this.off.has(e.by)) && e.cut.every((id) => this.off.has(id))
  }

  /** whether only a merge took it along */
  lost(e: El): boolean {
    return e.dead && e.lost !== undefined && this.holds({ ...e, cut: e.cut.filter((x) => x !== e.lost) })
  }

  private settle(strip: Strip, els: El[] = strip) {
    for (const e of els) if (isParaStart(e)) this.home.set(e.u, { strip, e })
  }

  /** the elements of `blocks`, which stand in the document, and the strip they are in */
  private load(blocks: Block[]): { strip: Strip; live: El[] } | undefined {
    const had = elementsOf(blocks)
    if (!had) return undefined
    let strip: Strip | undefined
    for (let i = 0; i < had.length; i++) {
      if (strip && !isParaStart(had[i])) continue
      const at = this.home.get(had[i].u)
      const known = at && !at.e.dead ? at.strip : undefined
      if (strip && known === strip) continue
      let end = i + 1
      while (end < had.length && !isParaStart(had[end])) end++
      const add = known ?? had.slice(i, end).map((e) => ({ ...e, since: this.past.length }))
      if (!strip) this.strips.add((strip = add))
      else {
        insert(strip, strip.length, add)
        this.strips.delete(add)
        if (this.unsure.delete(add)) this.unsure.add(strip)
      }
      this.settle(strip, add)
    }
    if (!strip) return undefined
    const live: El[] = []
    for (let i = strip.indexOf(this.home.get(had[0].u)!.e); i < strip.length && live.length < had.length; i++) if (!strip[i].dead) live.push(strip[i])
    if (live.length !== had.length || live.some((e, i) => e.u !== had[i].u)) return undefined
    live.forEach((e, i) => ([e.r, e.b] = [had[i].r, had[i].b]))
    return { strip, live }
  }

  /** `n` elements from the `a`th of paragraph or table `of` on, by what the author of `op` had seen */
  private seen(op: DocxOp, [of, a, n]: [string, number, number]): El[] {
    const { strip, e: start } = this.home.get(of) ?? {}
    if (!strip || !start) return []
    const { saw, author } = tracedBy(op)
    const knew = (x: Logged | undefined) => !!x && (x.seq <= saw!.rev || tracedBy(x.op).author === author)
    const off = new Set<string>()
    for (const x of this.turns) if (knew(x)) for (const id of tracedBy(x.op).turn!.of) tracedBy(x.op).turn!.on ? off.delete(id) : off.add(id)
    const counts = (id: string) => knew(this.named.get(id)) && !off.has(id)
    const out: El[] = []
    for (let i = strip.indexOf(start), k = -1; i < strip.length && k < a + n; i++) {
      const e = strip[i]
      if ((e.by !== undefined && !counts(e.by)) || e.cut.some(counts)) continue
      if (isParaStart(e) && e !== start) break
      if (k++ >= a) out.push(e)
    }
    return out
  }

  /** goes past `op`, which was these changes in this copy */
  private step({ op, seq }: Logged, changes: Change[]) {
    const { id = '', turn, saw, author } = tracedBy(op)
    let typed: El | undefined
    /** what it says it took out, where the merge may have made something else of it */
    let meant: Set<El> | undefined
    if (this.firstUnseen(this.past.length, op) >= 0) {
      meant = new Set()
      for (const [of, a, n] of saw!.at) {
        const els = this.seen(op, [of, a, n || 1])
        if (!n) typed = els[0]
        else for (const e of els) turn ? meant.add(e) : e.cut.push(id)
      }
    }
    const it = { op, seq }
    this.past.push(it)
    this.named.set(id, it)
    if (turn) this.turns.push(it)
    if (turn) for (const x of turn.of) turn.on ? this.off.delete(x) : this.off.add(x)
    for (const { before, next } of changes) {
      const at = this.load(before)
      const put = elementsOf(next)
      if (!at || !put) {
        for (const s of this.strips) if (!at || s === at.strip) this.unsure.add(s)
        continue
      }
      const { strip, live } = at
      // (what stands before these: something put in at their start goes after it)
      const edge = strip.slice(0, strip.indexOf(live[0])).filter((e) => !e.dead).pop()
      let shift = 0
      for (const [g, del, ins] of cutsOf(op, live.map((e) => e.u), put.map((e) => e.u))) {
        const news = put.slice(g + shift, g + shift + ins)
        shift += ins - del
        const gone = live.slice(g, g + del)
        for (const e of gone) [e.dead, e.was] = [true, e.b]
        const prev = live[g - 1] ?? edge
        // (what takes the place of a text goes before it: what others typed in that comes after both)
        let place = del ? strip.indexOf(gone[0]) : prev ? strip.indexOf(prev) + 1 : 0
        // (split after what its author took out there before: what others typed in that stays in the first half)
        if (!del && !turn && news.some(isParaStart)) while (strip[place]?.dead && strip[place].cut.some((x) => x.split(':')[0] === author)) place++
        if (turn) place = this.back(strip, news, turn.of, prev, place)
        for (const e of gone)
          // (also what another had taken out, which a merge or an undo left there: it comes back with this one)
          if (e.dead && (turn ? this.holds(e) : !e.cut.includes(id))) {
            e.cut.push(id)
            if (meant && !meant.has(e) && (e.since ?? 0) < this.past.length) e.lost = id
          }
        // (put in inside what was gone already)
        const i = typed && !del ? strip.indexOf(typed) + 1 : 0
        if (i && strip.slice(Math.min(i, place), Math.max(i, place)).every((e) => e.dead)) place = i
        const added = news.map((e): El => ({ ...e, by: id, was: e.b }))
        insert(strip, place, added)
        this.settle(strip, added)
      }
      // (what is there as the op left it, else it was not understood)
      let j = 0
      for (let i = edge ? strip.indexOf(edge) + 1 : 0; i < strip.length && j < put.length; i++) {
        if (strip[i].dead) continue
        if (strip[i].u !== put[j].u) break
        ;[strip[i].r, strip[i].b] = [put[j].r, put[j].b]
        j++
      }
      if (j < put.length) this.unsure.add(strip)
    }
  }

  /**
   * An undo or redo puts `news` after `prev`: they are elements of the step `of` that were taken out, back in their place.
   * Takes those off `news`; returns where the rest goes
   */
  private back(strip: Strip, news: El[], of: string[], prev: El | undefined, place: number): number {
    const its = (e: El) => of.includes(e.by!) || e.cut.some((x) => of.includes(x)) || e.lost !== undefined
    const near = [strip, ...this.strips].filter((x) => x.some(its))
    if (!news.length || !near.length) return place
    const start = prev ? strip.indexOf(prev) + 1 : 0
    const end = strip.findIndex((e, i) => i >= start && !e.dead)
    const match = (els: El[], may: (e: El) => boolean) => {
      const found: El[] = []
      for (const e of els) if (e.dead && news[found.length]?.u === e.u && may(e)) found.push(e)
      return found.length === news.length ? found : undefined
    }
    const gap = strip.slice(start, end < 0 ? undefined : end)
    // (what another took back too at the same moment is not held by the step any more: it is to go again)
    let found = match(gap, (e) => this.holds(e)) ?? match(gap, (e) => this.holds(e) || its(e))
    if (!found) {
      // (what was typed there meanwhile may have come before it; or it stands beside another paragraph now)
      let from = strip
      for (from of near) if ((found = match(from, its))) break
      if (!found) {
        // (it is there: another who had taken out the same took that back too. Once is enough)
        const there = strip.filter((e) => !e.dead && its(e) && this.holds(e)).map((e) => e.u)
        if (there.join('\n').includes(news.map((e) => e.u).join('\n'))) for (const e of news) e.cut = [...of, TWICE]
        else this.unsure.add(strip)
        return place
      }
      for (const e of found) from.splice(from.indexOf(e), 1)
      insert(strip, (place = prev ? strip.indexOf(prev) + 1 : 0), found)
    }
    for (const [j, e] of found.entries()) {
      ;[e.dead, e.r, e.b, e.was] = [false, news[j].r, news[j].b, news[j].b]
      if (e.lost && !of.includes(e.lost)) [e.cut, e.lost] = [e.cut.filter((x) => x !== e.lost), undefined]
    }
    this.settle(strip, found)
    news.length = 0
    return place
  }
}

/**
 * The step made by the ops `ids` taken back (`on`: done again; undefined: what is left to do of what the log says of it) in
 * the document as `all` left it. `made`: what an op was in this copy. `find`: the `n` blocks of the document from the one
 * named as this one on. Undefined: the step put in and took out nothing; `old` empty: nothing is left to do, in the
 * paragraphs `pids`; null: what it would be is not certain.
 */
export function turned(all: Logged[], ids: string[], on: boolean | undefined, made: (op: DocxOp) => Change[] | undefined, find: (first: Block, n: number) => Block[]): (Plan & { pids?: number[] }) | null | undefined {
  const log = concerned(all, ids, made)
  if (!log) return null
  const replay = new Replay(log, made)
  const of = new Set(ids)
  const its = (e: El) => of.has(e.by!) || e.cut.some((x) => of.has(x))
  const known = [...replay.strips].filter((s) => s.some(its))
  if (!known.length) return undefined
  if (on !== undefined) for (const id of ids) on ? replay.off.delete(id) : replay.off.add(id)
  // (what a merge took along is put back with what is left to do)
  const changes = (all: boolean) => new Set(known.flatMap((s) => s.filter((e) => (its(e) && replay.holds(e) === e.dead) || (all && on === undefined && replay.lost(e)))))
  let change = changes(true)
  // (not where the merge had made two of a paragraph and took one away)
  if (known.some((s) => s.some((e, i) => isParaStart(e) && change.has(e) && e.lost && s.some((x, k) => k !== i && x.u === e.u && x.dead === change.has(x))))) change = changes(false)
  // A table pasted just before a paragraph kept its boundary across a concurrent join.
  // Redo the paste with that boundary when the join has since been redone without the table.
  if (on) for (const s of known) for (const [i, e] of s.entries()) {
    if (!change.has(e) || !e.dead || e.b?.t !== 'tbl' || !e.by) continue
    const next = s[i + 1]
    const paste = replay.named.get(e.by)
    if (!paste || !next?.dead || !isParaStart(next)) continue
    const crossed = next.cut.some((id) => {
      const join = replay.named.get(id)
      return join && (tracedBy(join.op).saw?.rev ?? Infinity) < paste.seq && join.seq > paste.seq
    })
    if (crossed) change.add(next)
  }
  const [strip, ...others] = known.filter((s) => s.some((e) => change.has(e)))
  if (known.some((s) => replay.unsure.has(s)) || others.length) return null
  return strip ? planOf(strip, change, find) : { old: [], next: [], cuts: [], pids: known.flat().flatMap((e) => (e.b?.t === 'p' && isParaStart(e) ? [e.b.pid!] : [])) }
}

/** those of the ops `ids` of which something may be left to do (see `turned`): all told by one look at the log. Undefined: not known */
export function unfinished(all: Logged[], ids: string[], made: (op: DocxOp) => Change[] | undefined): Set<string> | undefined {
  const log = concerned(all, ids, made)
  if (!log) return undefined
  const replay = new Replay(log, made)
  const out = new Set<string>()
  for (const s of replay.strips) {
    const any = replay.unsure.has(s) || s.some((e) => replay.lost(e))
    for (const e of s) if (any || replay.holds(e) === e.dead) for (const id of [e.by!, ...e.cut]) out.add(id)
  }
  return out
}

/**
 * The ops from the step on that are of its paragraphs, or of those that text came from or went to. Null: not all of the
 * step is there, or one of them was made without a change the log does not have (any more), or one from before this copy
 * joined (from a snapshot), or takes one back: what that one changed is not known here
 */
function concerned(all: Logged[], ids: string[], made: (op: DocxOp) => Change[] | undefined): Logged[] | null {
  const step = new Set(ids)
  const named = all.map(({ op }) => [
    ...(made(op) ?? []).flatMap((c) => [...c.before, ...c.next].flatMap((b) => (b.t === 'p' ? [`¶${b.pid}`] : b.t === 'tbl' ? [tableName(b)] : []))),
    // (of what others had taken out already the step changed nothing here)
    ...(tracedBy(op).saw?.at ?? []).map(([of]) => of),
    // (nor did an undo of what others had taken out)
    ...(op.t === 'none' && Array.isArray(op.pids) ? op.pids.map((pid) => `¶${pid}`) : []),
  ])
  // Connect each group through its first name, then visit each reachable name once, in either log order.
  const links = new Map<string, string[]>()
  const near = new Set<string>()
  named.forEach(([first, ...rest], i) => {
    if (first === undefined) return
    if (step.has(tracedBy(all[i].op).id!)) near.add(first)
    for (const x of rest) {
      if (x === first) continue
      if (!links.has(first)) links.set(first, [])
      if (!links.has(x)) links.set(x, [])
      links.get(first)!.push(x)
      links.get(x)!.push(first)
    }
  })
  for (const x of near) for (const y of links.get(x) ?? []) near.add(y)
  const its = new Set<string>()
  const log = all.filter(({ op }, i) => {
    const { id, turn } = tracedBy(op)
    const is = named[i].some((x) => near.has(x)) || step.has(id!) || turn?.of.some((x) => its.has(x))
    if (is && id !== undefined) its.add(id)
    return is
  })
  const logged = new Set(all.map(({ op }) => tracedBy(op).id))
  const index = new Map(log.map(({ op }, i) => [tracedBy(op).id!, i]))
  if (!ids.every((id) => index.has(id))) return null
  // (from the first op that one since was made without, or takes back: before that, nobody knows where in it something is)
  let first = Math.min(...ids.map((id) => index.get(id)!))
  const firstUnseen = unseenIn(log)
  for (let i = log.length - 1; i >= first; i--) {
    const at = firstUnseen(i, log[i].op)
    const { saw } = tracedBy(log[i].op)
    // (made without one the log has no more, of another place maybe: known of those this copy merged)
    if (saw && Math.floor(saw.rev) + 1 < Math.ceil(all[0].seq) && (!made(log[i].op) || (crossed.has(saw) && !logged.has(crossed.get(saw))))) return null
    for (const k of [...(at < 0 ? [] : [at]), ...(tracedBy(log[i].op).turn?.of ?? []).map((id) => index.get(id) ?? -1)]) {
      if (k < 0 || (isEdit(log[k].op) && !made(log[k].op))) return null
      first = Math.min(first, k)
    }
  }
  return log.slice(first)
}

/** whose bookmarks and comments of the file a paragraph has */
const carried = (p: Paragraph) => (Array.isArray(p.orig) ? p.orig : undefined) ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])

/** the whole paragraphs and tables of `strip` that those of `change`, which come and go, are in: as they are, and will be */
function planOf(strip: Strip, change: Set<El>, find: (first: Block, n: number) => Block[]): Plan | null {
  const stays = (e: El) => isParaStart(e) && !e.dead && !change.has(e)
  let from = strip.findIndex((e) => change.has(e))
  while (from > 0 && !stays(strip[from])) from--
  let to = strip.length
  while (!change.has(strip[to - 1])) to--
  while (to < strip.length && !(stays(strip[to]) && strip.slice(from, to).some((e) => !e.dead))) to++
  const part = strip.slice(from, to)
  // (a table that comes back where someone joined the paragraphs beside it since goes after what they made of them)
  const there = (e: El) => e.dead === change.has(e)
  for (let i = part.length - 1; i >= 0; i--) {
    if (part[i].b?.t !== 'tbl' || !change.has(part[i]) || !part[i].dead) continue
    let j = i + 1
    while (j < part.length && !(there(part[j]) && isParaStart(part[j]))) j++
    if (part.slice(i + 1, j).some(there)) part.splice(j - 1, 0, ...part.splice(i, 1))
  }
  const were = part.filter((e) => !e.dead)
  if (!were.length || !isParaStart(were[0])) return null
  const old = find(were[0].b!, were.filter((e) => isStart(e.u)).length)
  const now = elementsOf(old)
  if (now?.length !== were.length || now.some((e, i) => e.u !== were[i].u)) return null
  now.forEach((e, i) => ([were[i].r, were[i].b] = [e.r, e.b]))
  // (a table goes only with what the step knew in it: what someone typed there since has no other place; one the merge kept: unknown)
  if (were.some((e) => change.has(e) && e.b?.t === 'tbl' && (!e.was || textIn(e.b) !== textIn(e.was)))) return null

  const cuts: Cut[] = []
  const next: Block[] = []
  const written = new Set<Block>()
  const source = new Map<Block, Block>()
  /** paragraph of the file → the paragraph that has its bookmarks by now: the one its start is in, by its first part */
  const marks = new Map<number, Paragraph>()
  let head: Paragraph | undefined
  /** the last paragraph of `next`, or part of one */
  let para: Paragraph | undefined
  let g = -1
  let run: Inline | undefined
  for (const e of part) {
    const changes = change.has(e)
    let last = next[next.length - 1]
    if (changes) {
      const c = cuts[cuts.length - 1]
      if (c && c[0] + c[1] === g) c[e.dead ? 2 : 1]++
      else cuts.push(e.dead ? [g, 0, 1] : [g, 1, 0])
      // (a table that comes or goes changes no paragraph beside it)
      if (para && e.b?.t !== 'tbl') written.add(para)
    }
    if (!e.dead) g++
    if (e.dead !== changes) {
      if (e.b?.t === 'p' && isParaStart(e) && last?.t === 'p') marks.set(e.b.pid!, head ?? last)
      run = undefined
    } else if (isStart(e.u)) {
      const as = e.u === PART && last?.t === 'p' ? { pid: last.pid, from: last.from ?? last.pid } : {}
      next.push((last = e.b!.t === 'p' ? { ...e.b!, runs: [], ...as } : e.b!))
      source.set(last, e.b!)
      if (last.t === 'p') para = last
      if (changes || (last.t === 'p' && last.pid !== (e.b as Paragraph).pid)) written.add(last)
      if (last.t === 'p' && isParaStart(e)) marks.set(last.pid!, (head = last))
      run = undefined
    } else {
      if (last?.t !== 'p') return null
      const end = last.runs[last.runs.length - 1]
      if (e.r!.t !== 'text') last.runs.push(e.r!)
      else if (run === e.r && end?.t === 'text') end.text += e.u
      else last.runs.push({ ...e.r!, text: e.u })
      run = e.r
    }
  }
  // the bookmarks go with the text they are at: those a paragraph had when it was taken out come back with it, but for
  // any that a paragraph beside these has by now
  const had = new Map<Block, number[]>()
  const own = (els: El[]) => els.flatMap((e) => (e.b?.t === 'p' && isParaStart(e) ? [e.b] : []))
  const placed = new Set(own([...strip.slice(0, from), ...strip.slice(to)].filter((e) => !e.dead)).flatMap(carried))
  for (const p of [...own(part.filter((e) => e.dead && change.has(e))), ...old])
    for (const id of p.t === 'p' ? carried(p) : []) {
      const at = marks.get(id) ?? marks.get((p as Paragraph).pid!)
      if (!at || placed.has(id)) continue
      placed.add(id)
      had.set(at, [...(had.get(at) ?? []), id])
    }
  return {
    old,
    next: next.map((b) => {
      if (b.t !== 'p') return b
      const orig = had.get(b) ?? []
      const same = carried(b)
      const moved = isFirst(next, b) && (orig.length !== same.length || orig.some((id) => !same.includes(id)))
      if (!moved && !written.has(b)) return source.get(b)!
      return { ...b, runs: normalize(b.runs as RRun[]) as Inline[], edited: true, ...(moved ? { orig } : {}), ...(b.runs.length ? { caret: undefined } : {}) }
    }),
    cuts,
  }
}

/** whether `p` is the first part of its paragraph */
const isFirst = (list: Block[], p: Paragraph) => list.find((b) => b.t === 'p' && b.pid === p.pid) === p
