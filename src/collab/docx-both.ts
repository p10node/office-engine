/**
 * Two changes of top-level blocks made at the same time: a table pasted into a paragraph that a deletion across another
 * table takes text of, two pastes in one paragraph. And a change of blocks with one of the paragraphs next to it, or of a
 * paragraph that a page break cuts, where `docx-blocks.ts` does not know the place.
 *
 * What the two found is seen as one row: a character for the start of each paragraph and for each table, and the text (a
 * page break in a paragraph is a character of it). A change says which stretches of the row it left and what it put
 * between them. What both left stays, what one of them took out is gone, what each put stands at its place: the same
 * whichever comes first.
 */
import { carriedApart, carriedParts } from '../core/docx/carried'
import type { Block, Carried, Inline, Paragraph } from '../core/docx/types'
import type { Moved } from '../react/docx/DocxEditor'
import { paraEdit, type ParaEdit } from '../react/docx/merge'
import { normalize, plen, runsText, sliceRuns, type RRun } from '../react/edit/rich'
import { movedIn, tells, toldBy, type Span } from './docx-blocks'
import type { DocxOp } from './docx'
import { parts } from './docx-text'

type BlocksOp = Extract<DocxOp, { t: 'blocks' }>
type TextOp = Extract<DocxOp, { t: 'text' }>
type Key = BlocksOp['before'][number]

/** the character that stands for a block, or for the page break before a further part of a paragraph (`part`) */
type Mark = { t: 'text'; text: string; of: Block; part?: true; all?: Block[] }
/** `all`: the paragraph with its text and all its parts, which a change only kept in place */
const mark = (of: Block, more: true | Block[] | false = false) => ({ t: 'text', text: '\uFFFF', of, ...(more === true ? { part: true } : more ? { all: more } : {}) }) as unknown as RRun
const marks = (r: RRun): Mark | undefined => ((r as unknown as Partial<Mark>).of ? (r as unknown as Mark) : undefined)

const isPara = (b: Block): b is Paragraph => b.t === 'p'
const runsOf = (p: Paragraph) => p.runs as RRun[]
const same = (a: Key, b: Key) =>
  'p' in a ? 'p' in b && a.p === b.p : 's' in a ? 's' in b && a.s === b.s : !('p' in b) && !('s' in b) && ((a.tid !== undefined && a.tid === b.tid) || (a.item !== undefined && a.item === b.item))
const keyOf = (b: Block): Key | undefined => (b.t === 'p' ? (b.pid === undefined ? undefined : { p: b.pid }) : b.t === 'tbl' ? { tid: b.tid, item: b.item } : b.from === undefined ? undefined : { s: b.from })

/** where each of `keys` is among them: a place, or -1 (a table is known by either of its numbers) */
function placesOf(keys: Key[]): (k: Key) => number {
  const at = new Map<string, number>()
  const names = (k: Key) => ('p' in k ? [`p${k.p}`] : 's' in k ? [`s${k.s}`] : [...(k.tid !== undefined ? [`t${k.tid}`] : []), ...(k.item !== undefined ? [`i${k.item}`] : [])])
  keys.forEach((k, i) => names(k).forEach((n) => at.has(n) || at.set(n, i)))
  return (k) => {
    const all = names(k).flatMap((n) => at.get(n) ?? [])
    return all.length ? Math.min(...all) : -1
  }
}

function groupBy<T, K>(list: T[], of: (x: T) => K): Map<K, T[]> {
  const out = new Map<K, T[]>()
  for (const x of list) {
    const k = of(x)
    const some = out.get(k)
    if (some) some.push(x)
    else out.set(k, [x])
  }
  return out
}

/** `sliceRuns` of one long row many times: only the runs there are looked at */
function slicer(runs: RRun[]): (a: number, b: number) => RRun[] {
  let size = 0
  const starts = runs.map((r) => (size += plen([r])) - plen([r]))
  return (a, b) => {
    if (a >= b) return []
    const i = Math.max(lastUpTo(starts, a), 0)
    return sliceRuns(runs.slice(i, lastUpTo(starts, b - 1) + 1), a - starts[i], b - starts[i])
  }
}
/** the last of `list`, in order, that is not after `x`; -1: none */
function lastUpTo(list: number[], x: number): number {
  let [lo, hi] = [0, list.length]
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (list[mid] <= x) lo = mid + 1
    else hi = mid
  }
  return lo - 1
}

/** `row`: a block of `rows`; in it, `from` to `to` (0: its start, 1: its first character) were left */
interface Left {
  row: number
  from: number
  to: number
  /** where they are in what the change made */
  at: number
  /** they are not in it, but would be there: they are as they were, and it does not say how that is */
  bare?: true
}

/** a change: the blocks it found, with as much of their text as it says there was, and what it left and put */
interface Change {
  rows: { key: Key; size: number }[]
  /** what it made, as a row */
  made: RRun[]
  left: Left[]
  /** it gave text or paragraphs a look: what both left is as this one has it */
  looks: boolean
  /** a change of text in the one paragraph of `rows` */
  text?: true
}

/** the blocks `bs`, one after the other, as a row; each paragraph once, with all its parts */
function rowOf(bs: Block[]): RRun[] {
  let last: Block | undefined
  return bs.flatMap((b) => {
    const part = isPara(b) && b.pid !== undefined && last?.t === 'p' && last.pid === b.pid
    last = b
    return [mark(b, part), ...(isPara(b) ? runsOf(b) : [])]
  })
}

/** where in `row` each block starts (not the parts of a paragraph) */
function startsIn(row: RRun[]): { at: number; of: Block }[] {
  let at = 0
  return row.flatMap((r) => {
    const m = marks(r)
    at += plen([r])
    return m && !m.part ? [{ at: at - 1, of: m.of }] : []
  })
}

/** undefined: what became of the text of a paragraph is not told */
function ofBlocks(op: BlocksOp): Change | undefined {
  const { moved, set } = toldBy(op)
  // (one that only puts blocks after another: that one stays)
  const keys = op.before.length ? op.before.filter((k, i) => !i || !same(k, op.before[i - 1])) : op.prev ? [op.prev] : []
  const placeOf = placesOf(keys)
  if (!keys.length || keys.some((k, i) => placeOf(k) !== i)) return undefined
  const ends = new Map<number, number>()
  const into = new Map<number, Span[]>()
  for (const span of moved) {
    ends.set(span[0], Math.max(ends.get(span[0]) ?? 0, span[2]))
    // (one it only kept in place, its place told: see `blocksOverStarts`)
    if (span[0] === span[3] && !set.has(span[0])) continue
    const list = into.get(span[3])
    if (list) list.push(span)
    else into.set(span[3], [span])
  }
  const rows = keys.map((key) => ({ key, size: 1 + ('p' in key ? (ends.get(key.p) ?? 0) : 0) }))
  const left: Left[] = op.before.length ? [] : [{ row: 0, from: 0, to: Infinity, at: 0, bare: true }]
  const made: RRun[] = []
  const stay = new Set<number>()
  let at = 0
  for (let i = 0; i < op.next.length; ) {
    const of = op.next[i]
    const key = keyOf(of)
    if (!key) return undefined
    let end = i + 1
    while (isPara(of) && end < op.next.length && same(key, keyOf(op.next[end]) ?? { p: -1 })) end++
    const all = op.next.slice(i, end)
    i = end
    const row = placeOf(key)
    const puts = (isPara(of) && into.get(of.pid!)) || []
    if (isPara(of) && puts.length) stay.add(of.pid!)
    if (row >= 0) left.push({ row, from: 0, to: 1, at })
    // (one it only kept in place; one it wrote, that has none of the text there was, does not say so without `moved`)
    if (row >= 0 && isPara(of) && !puts.length && set.has(of.pid!) && !moved.length) return undefined
    if (row >= 0 && isPara(of) && !puts.length && !set.has(of.pid!)) {
      made.push(mark(of, all))
      stay.add(of.pid!)
      left.push({ row, from: 1, to: Infinity, at: ++at, bare: true })
      continue
    }
    for (const [from, a, b, , g] of puts) if (b > a) left.push({ row: placeOf({ p: from }), from: a + 1, to: b + 1, at: at + 1 + g })
    const runs = rowOf(all)
    made.push(...runs)
    at += plen(runs)
  }
  return moved.length || keys.every((k) => !('p' in k) || stay.has(k.p)) ? { rows, made, left, looks: false } : undefined
}

function ofParas(e: ParaEdit): Change | undefined {
  const rows: Change['rows'] = []
  /** where each row starts in the paragraphs as one text, and where a further part of one does */
  const from: number[] = []
  let at = 0
  e.before.forEach((p, i) => {
    if (i && p === e.before[i - 1]) rows[rows.length - 1].size += e.base[i].length + 1
    else {
      rows.push({ key: { p }, size: e.base[i].length + 1 })
      from.push(at)
    }
    at += e.base[i].length + 1
  })
  if (e.next[0].pid !== e.before[0] || new Set(rows.map((r) => (r.key as { p: number }).p)).size !== rows.length) return undefined
  const left: Left[] = []
  let [was, now] = [0, 0]
  // (its first character is that of the first paragraph: a place in the text is one more here)
  for (const [o, del, ins] of [...e.cuts, [at - 1, 0, 0]]) {
    const end = o + 1
    rows.forEach(({ size }, row) => {
      const [x, y] = [Math.max(was, from[row]), Math.min(end, from[row] + size)]
      if (x < y) left.push({ row, from: x - from[row], to: y - from[row], at: now + x - was })
    })
    now += end - was + ins
    was = end + del
  }
  return { rows, made: rowOf(e.next), left, looks: !!e.look && e.look !== 'none' }
}

function ofText(op: TextOp): Change {
  const [first] = parts(op)
  const look = op.look === true && plen(op.ins as RRun[]) === op.del
  const left: Left[] = []
  const made: RRun[] = []
  let [was, at, grown] = [0, 0, 0]
  for (const p of parts(op)) {
    const o = p.at - grown + 1
    if (o > was) left.push({ row: 0, from: was, to: o, at, bare: true })
    const n = plen(p.ins as RRun[])
    if (look) left.push({ row: 0, from: o, to: o + p.del, at })
    made.push(...(p.ins as RRun[]))
    at += n
    grown += n - p.del
    was = o + p.del
  }
  left.push({ row: 0, from: was, to: Infinity, at, bare: true })
  return { rows: [{ key: { p: first.pid }, size: was }], made, left, looks: look, text: true }
}

/** a stretch of the common row */
interface Stretch {
  from: number
  to: number
  at?: number
  /** where it is in the paragraph after a change of its text (0: the start) */
  now?: number
}
interface Side extends Change {
  /** what it left, blocks it did not have too, in order */
  kept: Stretch[]
  /** what it put: before place `g` of the row */
  puts: { g: number; from: number; to: number; now: number }[]
  starts: { at: number; of: Block }[]
  /** a stretch of `made` */
  slice(a: number, b: number): RRun[]
  /** the paragraph place `at` of what it made is in, and where */
  placeIn(at: number): { of: Block; o: number }
}

/** `c` with its places in the common row, where its rows are from `first` on; undefined: what it left is not in order */
function side(c: Change, first: number, from: number[]): Side | undefined {
  const all = from.length - 1
  const kept: Stretch[] = []
  const puts: Side['puts'] = []
  if (first) kept.push({ from: 0, to: from[first] })
  let [g, at, now] = [from[first], 0, 0]
  const put = (to: number) => {
    if (to > at) puts.push({ g, from: at, to, now })
    now += to - at
    at = to
  }
  for (const l of c.left) {
    const base = from[first + l.row]
    const [x, y] = [base + l.from, Math.min(base + l.to, from[first + l.row + 1])]
    if (x < g) return undefined
    if (l.at < at) return undefined
    put(l.at)
    if (x < y) kept.push({ from: x, to: y, ...(l.bare ? {} : { at }), ...(c.text ? { now } : {}) })
    if (!l.bare) at += y - x
    now += y - x
    g = Math.max(g, y)
  }
  put(plen(c.made))
  const end = first + c.rows.length
  if (end < all) kept.push({ from: from[end], to: from[all] })
  const starts = startsIn(c.made)
  const ats = starts.map((x) => x.at)
  const placeIn = (at: number) => {
    const { of, at: from } = starts[lastUpTo(ats, at)]
    return { of, o: at - from - 1 }
  }
  return { ...c, kept, puts, starts, slice: slicer(c.made), placeIn }
}

/** what the common row has of a stretch of what was put, for the order of two at one place */
const idsOf = (put: RRun[]) => put.flatMap((r) => {
  const m = marks(r)
  const k = m && !m.part ? keyOf(m.of) : undefined
  return k ? ['p' in k ? k.p : 's' in k ? k.s : (k.tid ?? -1)] : []
})
/** whether `x` stands before `y`, both put at one place: asked the other way round the same one is first */
function isFirst(x: RRun[], y: RRun[]): boolean {
  const [a, b] = [idsOf(x), idsOf(y)]
  // (text typed at the place of a table or a new paragraph stays in the paragraph)
  if (!a.length || !b.length) {
    if (a.length || b.length) return !a.length
    const [t, u] = [runsText(x), runsText(y)]
    return t !== u ? t < u : JSON.stringify(x) <= JSON.stringify(y)
  }
  return Math.min(...a) < Math.min(...b)
}

/** a block of the result while it is put together */
interface Made {
  of: Block
  runs: RRun[]
  /** as a change that only kept it has it */
  all?: Block[]
  /** its text so far: from where in the paragraphs of `prior` each stretch is (none: `op` put it); empty: that one is gone */
  from: { pid?: number; o: number; n: number }[]
  /** it starts where a block of `prior` starts */
  start?: Key
  /** `op` gave it a look */
  look: boolean
}

/**
 * `op` moved past `prior`, sequenced first: a change of the blocks that `prior` left. Null: nothing of it is left to do.
 * Undefined: they are of different blocks, or one of them does not say enough. `seen`: see `Adapter.transform`. A change
 * of paragraphs that has only paragraphs next to each other to change is one still. `all`: with the blocks at its ends
 * that it leaves as they are
 */
export function both(op: BlocksOp | TextOp | ParaEdit, prior: BlocksOp | TextOp | ParaEdit, seen = false, all = false): BlocksOp | ParaEdit | null | undefined {
  const [a, b] = [op, prior].map((x) => (!('t' in x) ? ofParas(x) : x.t === 'text' ? ofText(x) : ofBlocks(x)))
  if (!a || !b) return undefined
  // the blocks of both in a row
  const inB = b.rows.findIndex((r) => same(r.key, a.rows[0].key))
  const inA = inB < 0 ? a.rows.findIndex((r) => same(r.key, b.rows[0].key)) : 0
  if (inA < 0) return undefined
  const [a0, b0] = [Math.max(inB, 0), inA]
  const rows = Array.from({ length: Math.max(a0 + a.rows.length, b0 + b.rows.length) }, (_, i) => [a.rows[i - a0], b.rows[i - b0]] as const)
  const placeOf = placesOf(rows.map(([x, y]) => (x ?? y).key))
  if (rows.some(([x, y], i) => (x && y ? !same(x.key, y.key) : placeOf((x ?? y).key) !== i))) return undefined
  let total = 0
  const from = [...rows.map(([x, y]) => (total += Math.max(x?.size ?? 1, y?.size ?? 1)) - Math.max(x?.size ?? 1, y?.size ?? 1)), total]
  const [A, B] = [side(a, a0, from), side(b, b0, from)]
  if (!A || !B) return undefined
  // (one that both bring back)
  const ids = [A, B].map((s) => s.puts.flatMap((p) => idsOf(s.slice(p.from, p.to))))
  if (new Set(ids.flat()).size < ids.reduce((n, x) => n + new Set(x).size, 0) || ids.flat().some((id) => placeOf({ p: id }) >= 0)) return undefined

  /** whose text it is, where both have it: the one's that gave it a look, else the last one's */
  const last = seen ? B : A
  const pick = A.looks !== B.looks ? (A.looks ? A : B) : last
  const out: Made[] = []
  /** paragraph → the block of `out` it is, or that the text around it is in */
  const home = new Map<number, number>()
  let failed = false
  const add = (run: RRun[], at: { pid?: number; o: number } | undefined, orphan: () => Block | undefined, start?: Key, look = false) => {
    for (const r of run) {
      const m = marks(r)
      if (m && !m.part) {
        if (isPara(m.of)) home.set(m.of.pid!, out.length)
        out.push({ of: m.of, runs: [], from: [], ...(m.all ? { all: m.all } : {}), ...(start ? { start } : {}), look })
        if (at) at = { ...at, o: at.o + 1 }
        continue
      }
      let into = out[out.length - 1]
      if (!into || !isPara(into.of)) {
        // its paragraph was joined to one that is gone, or that a table stands after now: it is one of its own again
        const of = orphan()
        if (!of) return void (failed = true)
        home.set((of as Paragraph).pid!, out.length)
        out.push((into = { of, runs: [], from: [], look: true }))
      }
      const n = plen([r])
      into.look ||= look
      into.runs.push(r)
      const prev = into.from[into.from.length - 1]
      const pid = at?.pid
      const x = at ? at.o : 0
      if (prev && prev.pid === pid && (pid === undefined || prev.o + prev.n === x)) prev.n += n
      else into.from.push({ pid, o: x, n })
      if (at) at = { ...at, o: at.o + n }
    }
  }
  /** what `s` put: with the places it has in `prior`, if that is the one */
  const put = (s: Side, p: Side['puts'][number]) => {
    let at = p.from
    for (const r of s.slice(p.from, p.to)) {
      const m = marks(r)
      const start = m && !m.part
      const { of, o } = start || s !== B || B.text ? { of: undefined, o: 0 } : B.placeIn(at)
      const key = B.rows[0].key
      add([r], s === B && B.text && 'p' in key ? { pid: key.p, o: p.now + at - p.from - 1 } : of && isPara(of) ? { pid: of.pid, o } : undefined, () => undefined, start && s === B ? keyOf(m.of) : undefined)
      at += plen([r])
    }
  }

  const stops = [...new Set([0, total, ...from, ...[A, B].flatMap((s) => [...s.kept.flatMap((k) => [k.from, k.to]), ...s.puts.map((p) => p.g)])])].sort((x, y) => x - y)
  const n = { ka: 0, kb: 0, pa: 0, pb: 0, row: 0 }
  for (let i = 0; i < stops.length && !failed; i++) {
    const g = stops[i]
    const x = A.puts[n.pa]?.g === g ? A.puts[n.pa++] : undefined
    const y = B.puts[n.pb]?.g === g ? B.puts[n.pb++] : undefined
    while (A.kept[n.ka] && A.kept[n.ka].to <= g) n.ka++
    while (B.kept[n.kb] && B.kept[n.kb].to <= g) n.kb++
    const at = (s: Stretch | undefined) => (s && s.from <= g ? s : undefined)
    const [p, q] = [at(A.kept[n.ka]), at(B.kept[n.kb])]
    const [ox, oy] = [p, q].map((k) => g < total && !k)
    // (what took the place of something goes with what comes after)
    const first = !x || !y || (ox !== oy ? !ox : isFirst(A.slice(x.from, x.to), B.slice(y.from, y.to)))
    if (x && first) put(A, x)
    if (y) put(B, y)
    if (x && !first) put(A, x)
    const to = stops[i + 1]
    if (to === undefined) break
    while (from[n.row + 1] <= g) n.row++
    const { row } = n
    const key = (rows[row][0] ?? rows[row][1]).key
    const start = g === from[row]
    /** where it is in the blocks `prior` left */
    const there = q && (q.at === undefined || q.now !== undefined ? { pid: 'p' in key ? key.p : undefined, o: (q.now === undefined ? g - from[row] : q.now + g - q.from) - 1 } : { pid: (B.placeIn(q.at + g - q.from).of as Paragraph).pid, o: B.placeIn(q.at + g - q.from).o })
    if (!p || !q) {
      // (where the text around it is: in the paragraph before, be a table put between them)
      let near = out.length - 1
      while (near >= 0 && !isPara(out[near].of)) near--
      if (start && 'p' in key && near >= 0) {
        home.set(key.p, near)
        if (q) out[near].from.push({ pid: key.p, o: 0, n: 0 })
      }
      continue
    }
    const has = ([s, k]: readonly [Side, Stretch]) => k.at !== undefined && !(start && s.slice(k.at + g - k.from, k.at + g - k.from + 1).some((r) => marks(r)?.all))
    const sides = [[A, p] as const, [B, q] as const]
    const mine = pick === A ? sides : [...sides].reverse()
    const of = mine.find(has) ?? mine.find(([, k]) => k.at !== undefined)
    if (!of) {
      // both have it as it was: a paragraph they left in place, or a part of one whose text neither has
      if (start || !out[out.length - 1]?.all) return undefined
      continue
    }
    const [s, k] = of
    const o = k.at! + g - k.from
    add(s.slice(o, o + to - g), there, () => {
      const like = s.placeIn(o).of
      return isPara(like) && 'p' in key ? ({ ...like, pid: key.p, from: like.from ?? like.pid, orig: [], runs: [] } as Paragraph) : undefined
    }, start ? key : undefined, s === A && A.looks)
  }
  if (failed) return undefined

  // whose bookmarks and comments of the file each paragraph has: they are where the text of theirs went
  const carried = (p: Paragraph) => p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  let orig = out.map((): Carried[] => [])
  const placed = new Set<Carried>()
  const said: Parameters<typeof carriedApart>[1] = []
  for (const { of } of [...out.filter((m) => !m.start), ...out, ...last.starts, ...(last === A ? B : A).starts])
    if (isPara(of))
      for (const id of carriedParts(carried(of))) {
        const k = home.get(id as number) ?? home.get(of.pid!)
        said.push([k, id, of.runs])
        if (k === undefined || placed.has(id)) continue
        placed.add(id)
        orig[k].push(id)
      }
  orig = carriedApart(orig, said, (k) => out[k].runs)

  // what `prior` left, and which of it is as it left it
  const theirs = !('t' in prior) ? prior.next : prior.t === 'blocks' ? prior.next : []
  const were = [...rows.slice(0, b0).map(([x]) => x.key), ...('t' in prior && (prior.t === 'text' || !prior.before.length) ? b.rows.map((r) => r.key) : []), ...theirs.map((x) => keyOf(x)!), ...rows.slice(b0 + b.rows.length).map(([x]) => x.key)]
  const before = were.filter((k, i) => !i || !same(k, were[i - 1]))
  const found = placesOf(before)
  const ofA = placesOf(a.rows.map((r) => r.key))
  const partsOf = groupBy(theirs.filter(isPara), (x) => x.pid)
  // (one that `prior` only kept in place is there as it was when that was made: how long it is now, `op` says, if it is one
  // of paragraphs)
  const told = 't' in prior && prior.t === 'blocks' ? toldBy(prior) : undefined
  const keptBy = (pid: number) => !!told && !told.set.has(pid) && !told.moved.some(([from, , , into]) => into === pid && from !== pid)
  const sizeInA = new Map('t' in op ? [] : a.rows.flatMap((r) => ('p' in r.key ? [[r.key.p, r.size - 1] as const] : [])))
  const some = new Set(out.flatMap((m) => m.from.flatMap((x) => (x.n && x.pid !== undefined ? [x.pid] : []))))
  const set = new Set<number>()
  const moved: Span[] = []
  const left = out.map((m, k) => {
    const { of } = m
    if (!isPara(of)) return { blocks: [of], as: !!m.start && ofA(m.start) < 0, start: m.start }
    const pid = of.pid!
    const was = m.start ? (partsOf.get(pid) ?? []) : []
    const from = m.from.filter((x) => x.n || !some.has(x.pid!))
    const ids = new Set(carried(of))
    const carries = orig[k].length !== ids.size || orig[k].some((id) => !ids.has(id))
    if (m.all) return { blocks: m.all, as: true, start: m.start }
    const size = (keptBy(pid) ? (sizeInA.get(pid) ?? Infinity) : undefined) ?? was.reduce((n, x) => n + plen(runsOf(x)) + 1, -1)
    if (was.length && !m.look && !carries && (size ? from.length === 1 && from[0].pid === pid && !from[0].o && from[0].n === size : !from.length)) return { blocks: was, as: true, start: m.start }
    const had = found({ p: pid }) >= 0
    if (had) set.add(pid)
    let at = 0
    // (one nothing of its own text is left of)
    if (had && !some.has(pid) && !from.some((x) => x.pid === pid)) moved.push([pid, 0, 0, pid, 0])
    for (const x of from) {
      if (x.pid !== undefined) moved.push([x.pid, x.o, x.o + x.n, pid, at])
      at += x.n
    }
    const all: [Paragraph, RRun[]][] = [[carries ? { ...of, orig: orig[k] } : of, []]]
    for (const r of m.runs) {
      const part = marks(r)?.of as Paragraph | undefined
      // (a part after a page break goes with the paragraph before it)
      if (part) all.push([part.pid === pid && !part.orig && !all[0][0].orig ? part : { ...part, pid, ...(part.pid === pid ? {} : { from: of.from ?? pid }), orig: all[0][0].orig }, []])
      else all[all.length - 1][1].push(r)
    }
    return { blocks: all.map(([p, runs]): Block => ({ ...p, runs: normalize(runs) as Inline[], edited: true, ...(p.caret && runs.length ? { caret: undefined } : {}) })), as: false, start: m.start, from }
  })
  const own = 't' in op && op.t === 'blocks' ? toldBy(op) : undefined
  // (not those around it that it leaves as they are)
  const still = (k: Key, x: (typeof left)[number]) => x.as && same(k, keyOf(x.blocks[0])!) && !(own?.into.size && x.blocks[0].t === 'tbl')
  while (!all && left.length && before.length && still(before[0], left[0]) && (before.length > 1 || left.length === 1)) before.shift(), left.shift()
  while (!all && left.length && before.length > 1 && still(before[before.length - 1], left[left.length - 1])) before.pop(), left.pop()
  if (!before.length && !left.length) return null
  const next = left.flatMap((x) => x.blocks)
  if (!('t' in op)) {
    const e = asParas(op, before, left, theirs.filter((x) => !isPara(x) || !keptBy(x.pid!) || !op.before.includes(x.pid!)))
    if (e) return e
  }
  // (a table only `prior` changed is one of the blocks around for `op`: see `was` of `DocxOp`)
  const was = own?.cells ? (op as BlocksOp).was : []
  for (const id of own?.set ?? []) if (placeOf({ p: id }) < 0) set.add(id)
  const changed: BlocksOp = {
    t: 'blocks',
    before,
    prev: own ? (op as BlocksOp).prev : null,
    next,
    ...(set.size ? { set: [...set] } : {}),
    ...(own?.gone.size ? { gone: [...own.gone] } : {}),
    ...(moved.length ? { moved } : {}),
    ...(next.some((x) => x.t === 'tbl' && found(keyOf(x)!) >= 0) ? { cells: true, ...(was ? { was } : {}) } : {}),
    ...(own?.into.size ? { into: [...own.into.values()] } : {}),
    ...(own?.put.size ? { put: [...own.put] } : {}),
  }
  // (moved past a later change of its table it has that one's: where text put in what a merge of cells left out goes is as
  // it said, though the one may be there and the other not)
  if (own?.into.size) tells(changed, own.into)
  return changed
}

/**
 * `next`, which an undo or a redo puts in place of `before`, with what others typed and deleted since in the paragraphs of
 * `before` (`now`: as they are), where that text goes; undefined: they changed none of it, or it is not known where it goes
 */
export function withTheirs(before: Block[], next: Block[], now: Block[], m: Moved): Block[] | undefined {
  const byPid = new Map([before, now].map((list) => [list, groupBy(list.filter(isPara), (b) => b.pid)]))
  const of = (list: Block[], pid: number) => byPid.get(list)!.get(pid) ?? []
  const pids = [...new Set(before.flatMap((b) => (isPara(b) && b.pid !== undefined ? [b.pid] : [])))]
  const texts = (list: Block[], pid: number) => of(list, pid).map((p) => runsText(runsOf(p)))
  const theirs = pids.filter((pid) => of(now, pid).length && texts(before, pid).join('\uFFFF') !== texts(now, pid).join('\uFFFF'))
  // (all as it was, be it that they changed it and took that back)
  const alike = (x: Paragraph[], y: Paragraph[]) => x.length === y.length && x.every((p, i) => JSON.stringify(p.runs) === JSON.stringify(y[i].runs))
  if (!theirs.length) return pids.length && pids.every((pid) => alike(of(before, pid), of(now, pid))) ? next : undefined
  const set = next.flatMap((b) => (isPara(b) && b.pid !== undefined && !before.includes(b) ? [b.pid] : []))
  let op: BlocksOp = { t: 'blocks', before: before.flatMap((b) => keyOf(b) ?? []), prev: null, next, set, moved: movedIn(before, next, m, set) }
  const told = new Set(toldBy(op).moved.map(([from]) => from))
  if (!theirs.every((pid) => told.has(pid))) return undefined
  for (const pid of theirs) {
    const e = paraEdit(texts(before, pid).map(() => pid), texts(before, pid), of(now, pid))
    const r = e && both(op, e, false, true)
    if (!r || !('t' in r)) return undefined
    op = r
  }
  return op.next
}

/** `op` as a change of the paragraphs `before`, which it leaves as `left`; undefined: a table is among them */
function asParas(op: ParaEdit, before: Key[], left: { blocks: Block[]; start?: Key; from?: Made['from'] }[], theirs: Block[]): ParaEdit | undefined {
  if (!before.every((k): k is { p: number } => 'p' in k) || !left.length || !left.every((x) => x.blocks.every(isPara)) || !left[0].start || !same(left[0].start, before[0])) return undefined
  const [pids, base]: [number[], string[]] = [[], []]
  /** where each paragraph starts, in all of them as one text; `end`: of what they are now */
  const starts = new Map<number, number>()
  let [size, end] = [0, 0]
  const now = groupBy(theirs.filter(isPara), (x) => x.pid)
  const had = groupBy([...op.before.keys()], (i) => op.before[i])
  for (const { p } of before) {
    const texts = now.get(p)?.map((x) => runsText(runsOf(x))) ?? had.get(p)?.map((i) => op.base[i])
    if (!texts) return undefined
    starts.set(p, size)
    for (const t of texts) (size += t.length + 1), pids.push(p), base.push(t)
  }
  const cuts: ParaEdit['cuts'] = []
  let [was, at] = [0, 0]
  /** `n` characters at `x` of the one are at `y` of the other */
  const stays = (x: number, y: number, n: number) => {
    if (x > was || y > at) cuts.push([was, x - was, y - at])
    ;[was, at] = [x + n, y + n]
  }
  left.forEach((m, i) => {
    const pid = m.start && 'p' in m.start ? m.start.p : undefined
    const n = m.blocks.reduce((k, x) => k + plen(runsOf(x as Paragraph)) + 1, -1)
    if (i && pid !== undefined) stays(starts.get(pid)! - 1, end - 1, 1)
    let at = end
    for (const x of m.from ?? [{ pid, o: 0, n }]) {
      if (x.n && x.pid !== undefined) stays(starts.get(x.pid)! + x.o, at, x.n)
      at += x.n
    }
    end += n + 1
  })
  stays(size - 1, end - 1, 0)
  return { before: pids, base, next: left.flatMap((x) => x.blocks as Paragraph[]), cuts, ...(op.look ? { look: Array.isArray(op.look) ? true : op.look } : cuts.length ? {} : { look: 'none' }) }
}

/** whether a page break cuts one of the paragraphs `pids` */
const isCut = (pids: (number | undefined)[]) => pids.some((pid, i) => i > 0 && pid !== undefined && pid === pids[i - 1])
const pidsOf = (bs: Block[]) => bs.map((b) => (isPara(b) ? b.pid : undefined))

/**
 * Whether `op`, a change of blocks, and one of text or paragraphs are put together here: a page break cuts one of the
 * paragraphs they are of, paragraphs are split or joined of which `op` has not all (`known`: it has), or text is changed
 * in one that `op` takes apart or joins
 */
export function isOfBoth(op: BlocksOp, other: TextOp | ParaEdit, known: (e: ParaEdit) => boolean): boolean {
  if ('t' in other) return isCut(pidsOf(op.next)) && toldBy(op).moved.some(([from]) => from === other.pid)
  const [was, now] = [other.before, other.next.map((p) => p.pid)]
  if (isCut(was) || isCut(now) || isCut(pidsOf(op.next))) return true
  // (its text is in another paragraph now, in part: what it put at the end is there too)
  if (other.cuts.length && toldBy(op).moved.some(([from, , , to]) => from !== to && was.includes(from)) && was.length === now.length && was.every((p, i) => p === now[i])) return true
  return other.cuts.length > 0 && (was.length !== now.length || was.some((p, i) => p !== now[i])) && !known(other)
}
