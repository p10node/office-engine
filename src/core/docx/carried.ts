import type { Carried, FileRange, RangeEnd, SrcRef } from './types'

/**
 * What a paragraph has of those of the file beside its text (`Paragraph.orig`): their bookmarks and other marks between the
 * runs. Where one is cut in two, each half has the marks at its text. See `Carried` for how that is said.
 */

/** the marks of paragraph `pid` between two places */
interface Span {
  pid: number
  from: number
  to: number
  /** all of them, said by the number alone */
  plain?: boolean
}

const read = (c: Carried): Span | undefined => {
  if (typeof c === 'number') return { pid: c, from: -Infinity, to: Infinity, plain: true }
  const m = /^(\d+):(-?\d+(?:\.\d+)?)?-(-?\d+(?:\.\d+)?)?$/.exec(c)
  return m ? { pid: +m[1], from: m[2] ? +m[2] : -Infinity, to: m[3] ? +m[3] : Infinity } : undefined
}
/**
 * How a part is said: the one with the beginning has the number before it, which a copy of a room that knows no parts reads
 * (all the marks are there for it). For one that knows them the part counts.
 */
const said = ({ pid, from, to, plain }: Span): Carried[] => (plain ? [pid] : [...(from === -Infinity ? [pid] : []), `${pid}:${from === -Infinity ? '' : from}-${to === Infinity ? '' : to}`])
const all = (s: Span) => s.from === -Infinity && s.to === Infinity
const isPart = (c: Carried) => typeof c !== 'number'

/** the paragraph of the file whose marks `c` are */
export const carriedPid = (c: Carried): number | undefined => read(c)?.pid

/** `list` without the numbers that belong to the part right behind them (see `said`): any other is all of its paragraph */
export const carriedParts = (list: Carried[]): Carried[] =>
  list.filter((c, i) => {
    const part = !isPart(c) && i + 1 < list.length && isPart(list[i + 1]) ? read(list[i + 1]) : undefined
    return part?.pid !== c || part.from > -Infinity
  })
const spansOf = (list: Carried[]) => carriedParts(list).flatMap((c) => read(c) ?? [])
const addTo = <K, V>(map: Map<K, V[]>, key: K, x: V) => void (map.get(key)?.push(x) ?? map.set(key, [x]))
function byPid(spans: Span[]): Map<number, Span[]> {
  const out = new Map<number, Span[]>()
  for (const s of spans) addTo(out, s.pid, s)
  return out
}

/** `list` with each thing once: two parts that meet are one */
export function carriedOnce(list: Carried[]): Carried[] {
  const once = [...new Set(list)]
  return once.length < 2 || !once.some(isPart) ? once : united(spansOf(list))
}

/** `spans`, all of one paragraph, in their order: two that meet are one */
function joined(spans: Span[]): Span[] {
  const out: Span[] = []
  for (const s of [...spans].sort((a, b) => a.from - b.from)) {
    const last = out[out.length - 1]
    if (last && s.from <= last.to) last.to = Math.max(last.to, s.to)
    else out.push({ ...s })
  }
  return out
}
const joinedByPid = (spans: Map<number, Span[]>) => new Map([...spans].map(([pid, mine]) => [pid, joined(mine)]))

function united(spans: Span[]): Carried[] {
  // (moved whole to another paragraph it is a part still: a number is looked for with the paragraph of that id)
  return [...byPid(spans)].flatMap(([pid, mine]) => joined(mine).flatMap((s) => (all(s) && mine.length > 1 ? [pid] : said(s))))
}

/** `list` with the place each of its paragraphs is cut at given by `cut`: what is before it, and what is after it. Infinity: all is before, -Infinity: all is after */
export function carriedCut(list: Carried[], cut: (pid: number) => number): [Carried[], Carried[]] {
  const out: [Carried[], Carried[]] = [[], []]
  for (const s of spansOf(list)) {
    const at = cut(s.pid)
    if (at >= s.to) out[0].push(...said(s))
    // (moved whole to another paragraph: a part still, see `carriedOnce`)
    else if (at <= s.from) out[1].push(...said({ ...s, plain: false }))
    else out[0].push(...said({ ...s, to: at, plain: false })), out[1].push(...said({ ...s, from: at, plain: false }))
  }
  return out
}

/** `list` without what is in `given` */
export function carriedLess(list: Carried[], given: Carried[]): Carried[] {
  const cut = joinedByPid(byPid(spansOf(given)))
  return spansOf(list).flatMap((s) => less(s, cut.get(s.pid))).flatMap(said)
}

/** `s` without what is in `given`, parts of the same paragraph (`joined`) */
function less(s: Span, given: Span[] = []): Span[] {
  let i = firstOf(given.length, (k) => given[k].to > s.from)
  if (!(given[i]?.from < s.to)) return [s]
  const out: Span[] = []
  let { from } = s
  for (; given[i]?.from < s.to; i++) {
    if (given[i].from > from) out.push({ ...s, from, to: given[i].from, plain: false })
    from = given[i].to
  }
  return from < s.to ? [...out, { ...s, from, plain: false }] : out
}

/**
 * Where a paragraph of the file is cut between two pieces of text made from its runs, `before` and `after`: a place as
 * `Carried` has it, Infinity where all of it is before, -Infinity where all is after. What stood at text that is gone from
 * between them is with what is after.
 */
function placeOf(before: SrcRef[], after: SrcRef[], pid: number): number {
  const next = after.find((s) => s[0] === pid)?.[1]
  const last = before.filter((s) => s[0] === pid).pop()?.[1]
  if (next === undefined || (last !== undefined && last > next)) return Infinity
  return last === undefined ? -Infinity : last === next ? next + 0.5 : last + 1
}

/**
 * What the two halves of a paragraph that had `list` have, cut between the text `before` and `after`. The marks of a
 * paragraph of the file with no text in either stand behind the last text of the one named before it, or else before all
 */
export function carriedHalved(list: Carried[], before: SrcRef[], after: SrcRef[]): [Carried[], Carried[]] {
  const [l, r] = [before, after].map((srcs) => new Set(srcs.map(([pid]) => pid)))
  let over = Infinity
  return carriedCut(list, (pid) => {
    if (!l.has(pid) && !r.has(pid)) return over
    over = r.has(pid) ? -Infinity : Infinity
    return placeOf(before, after, pid)
  })
}

/** the runs of the file that `runs` are made from */
export const carriedFrom = (runs: readonly unknown[]): SrcRef[] => (runs as { src?: SrcRef }[]).flatMap((r) => (r.src ? [r.src] : []))

/** the paragraphs of the file `list` names, in the order of their text in a paragraph made from `src`: one with none there is with the one named before it */
export function carriedInOrder(list: Carried[], src: SrcRef[]): number[] {
  const pids = [...new Set(list.flatMap((c) => carriedPid(c) ?? []))]
  if (pids.length < 2) return pids
  let last = -1
  const at = pids.map((pid) => {
    const i = src.findIndex((s) => s[0] === pid)
    return (last = i < 0 ? last : i)
  })
  return pids.map((pid, i) => ({ pid, at: at[i] })).sort((a, b) => a.at - b.at).map((x) => x.pid)
}

/**
 * What each paragraph of an edit has (`has`), where edits made at once cut the same one: `said` is what any of the
 * paragraphs had for either, by the place of the paragraph now (none: it is not there, but its text, `its`, may be in
 * another). Each has what stands at its text, whichever edit came first: also what one edit put into a paragraph that the
 * other cut in two.
 */
export function carriedApart(has: Carried[][], said: [at: number | undefined, what: Carried, its: readonly unknown[]][], runs: (at: number) => readonly unknown[]): Carried[][] {
  const cut = new Set(said.flatMap(([, c]) => (isPart(c) ? (carriedPid(c) ?? []) : [])))
  if (!cut.size) return has
  const out = has.map((l) => l.filter((c) => !cut.has(carriedPid(c)!)))
  let first: Map<number, number> | undefined
  /** the first paragraph with text of one of the file */
  const withText = (pid: number) => (first ??= new Map([...has.keys()].reverse().flatMap((k) => carriedFrom(runs(k)).map(([of]): [number, number] => [of, k])))).get(pid)
  for (const pid of cut) {
    const mine = said.filter(([, c]) => carriedPid(c) === pid)
    const whole = united(mine.flatMap(([, c]) => read(c) ?? []))
    // (said as a part: a number alone is looked for with the paragraph of that id, and it may come to be in another)
    const all = whole.length === 1 && !isPart(whole[0]) ? [pid, `${pid}:-`] : whole
    const places = [...new Set(mine.flatMap(([k, , its]) => k ?? carriedFrom(its).flatMap(([of]) => withText(of) ?? []).slice(0, 1)))].sort((a, b) => a - b)
    const textAt = (k: number) => ({ k, src: carriedFrom(runs(k)).filter((s) => s[0] === pid) })
    const texts = places.map(textAt).filter((t) => t.src.length)
    const other = texts.length ? undefined : withText(pid)
    if (other !== undefined) texts.push(textAt(other))
    let rest = all
    texts.forEach(({ k, src }, i) => {
      const [here, after] = i === texts.length - 1 ? [rest, []] : carriedCut(rest, () => placeOf(src, texts.slice(i + 1).flatMap((t) => t.src), pid))
      out[k].push(...here)
      rest = after
    })
    if (texts.length || !places.length) continue
    // With no text it is where it stood among the others, in the order of the file: behind the text of those before it, also
    // where that was cut in two
    let [at] = places
    const before = new Set(carriedFrom([...runs(at), ...mine.flatMap(([, , its]) => its)]).flatMap(([of]) => (of < pid ? [of] : [])))
    for (let i = at + 1; before.size && i < has.length; i++) {
      const src = carriedFrom(runs(i))
      if (src.some(([of]) => before.has(of))) at = i
      else if (src.length) break
    }
    const next = out[at].findIndex((c) => carriedPid(c)! > pid)
    out[at].splice(next < 0 ? out[at].length : next, 0, ...all)
  }
  return out
}

/** a mark between two runs of a paragraph: the runs before it, and the kind and id of its range (none: a comment on no text) */
interface Mark {
  at: number
  start: boolean
  key?: string
}

/**
 * Where each of `marks`, all those of a paragraph of the file in its order, stands: near its place between two runs, on the
 * side of the text it goes with. That is for a start, and for what has nothing in it, what follows, and for an end what is
 * before it. Those at one place stand one behind the other, so that one can be said without the rest (but for the comments:
 * these are together).
 */
export function standing(marks: Mark[]): [from: number, to: number][] {
  const begun = new Map<string, number>()
  const near = marks.map(({ at, start, key }) => {
    if (key === undefined) return at + 0.25
    if (start) begun.set(key, at)
    return begun.get(key) === at ? at : at - 0.25
  })
  const many = new Map<number, number>()
  near.forEach((x, i) => marks[i].key !== undefined && many.set(x, (many.get(x) ?? 0) + 1))
  const passed = new Map<number, number>()
  return near.map((x, i) => {
    if (marks[i].key === undefined) return [x, x + 0.25]
    const k = passed.get(x) ?? 0
    passed.set(x, k + 1)
    const n = 4 * many.get(x)!
    return [x + k / n, x + (k + 1) / n]
  })
}

/** those of `marks`, all that the paragraph has in the file, that one of `parts` says */
export function carriedMarks<M extends Mark>(marks: M[], parts: Carried[]): M[] {
  const spans = joined(spansOf(parts))
  if (spans.some(all)) return marks
  const places = standing(marks)
  // (any of its place will do: those beside it can be fewer by now, where the changes they are in were rejected)
  return marks.filter((_, i) => spans[firstOf(spans.length, (k) => spans[k].to > places[i][0])]?.from < places[i][1])
}

/** what a paragraph has of the file's (`Paragraph.orig`), and the runs of the file its text is made from */
export interface Holding {
  has: Carried[]
  src: SrcRef[]
  /** it is in a table in a cell, which is not edited: what it has stays there */
  fixed?: boolean
}

/** the ranges of the file, by the paragraphs they begin and end in (`DocxMeta.ranges`) */
type Ranges = ReadonlyMap<number, FileRange[]> | undefined
/** what paragraph `k` of a list has of one of the file, and its runs there, in the order of the file */
interface Part {
  k: number
  spans: Span[]
  runs: number[]
}

/**
 * a piece of text: the run of the file it is from (none: its paragraph has not the marks beside that, as a copy has not),
 * and which paragraph of the document it is in (none: it was cut)
 */
export type Beside = [src?: SrcRef, k?: number]
const between = (k: number, a: number, b: number) => k >= Math.min(a, b) && k <= Math.max(a, b)
const spanOf = ([pid, , from, to]: RangeEnd): Span => ({ pid, from, to })
/** whether one of `spans` (`joined`) has it */
const holds = (spans: Span[] = [], [, , from, to]: RangeEnd) => spans[firstOf(spans.length, (i) => spans[i].from > from) - 1]?.to >= to
/** whether a run of the file is in a range */
const within = ([pid, run]: SrcRef, { start: a, end: b }: FileRange) => (pid > a[0] || (pid === a[0] && run >= a[1])) && (pid < b[0] || (pid === b[0] && run < b[1]))

/** the first of `n` places where `is` holds, which does for all behind it too (`n`: nowhere) */
function firstOf(n: number, is: (i: number) => boolean): number {
  let [lo, hi] = [0, n]
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (is(mid)) hi = mid
    else lo = mid + 1
  }
  return lo
}
/** the first place in `list`, in the order of the file, of a paragraph behind `pid` */
const behind = (list: [pid: number, ...unknown[]][], pid: number) => firstOf(list.length, (i) => list[i][0] > pid)
/** the first of `runs`, in the order of the file, that is not before `run` */
const fromRun = (runs: number[], run: number) => firstOf(runs.length, (i) => runs[i] >= run)
/** the run that what stands right before `run` is with: the first after it, or else the last before it */
const nearest = (runs: number[], run: number): number | undefined => runs[fromRun(runs, run)] ?? runs[runs.length - 1]

/** what the paragraphs of `list` have of those of the file (`only`: of these), with the text of theirs: a copy has text of one without its marks */
function partsOf(list: Holding[], only?: ReadonlySet<number>) {
  const parts = new Map<number, Part[]>()
  list.forEach(({ has, src }, k) => {
    const mine = new Map<number, Part>()
    for (const s of spansOf(has)) {
      if (only && !only.has(s.pid)) continue
      const part = mine.get(s.pid)
      if (part) part.spans.push(s)
      else mine.set(s.pid, { k, spans: [s], runs: [] })
    }
    if (mine.size) for (const [pid, run] of src) mine.get(pid)?.runs.push(run)
    for (const [pid, part] of mine) part.runs.sort((a, b) => a - b), addTo(parts, pid, { ...part, spans: joined(part.spans) })
  })
  /** the paragraphs of the file with text here, in their order there, and where */
  let all: [pid: number, k: number][] | undefined
  return {
    parts,
    /** who has the end of a range */
    holder: (end: RangeEnd): Part | undefined => parts.get(end[0])?.find((x) => holds(x.spans, end)),
    /** whether there is text of a range in the paragraphs that are `here` */
    text({ start, end }: FileRange, here: (k: number) => boolean = () => true): boolean {
      const some = (pid: number, a: number, b: number) => !!parts.get(pid)?.some(({ k, runs }) => here(k) && runs[fromRun(runs, a)] < b)
      if (start[0] === end[0]) return some(start[0], start[1], end[1])
      if (some(start[0], start[1], Infinity) || some(end[0], -Infinity, end[1])) return true
      // (of a paragraph between the two)
      all ??= list
        .flatMap(({ has, src }, k) => {
          const own = new Set(src.map((s) => s[0]))
          return [...new Set(has.flatMap((c) => carriedPid(c) ?? []))].flatMap((pid): [number, number][] => (own.has(pid) ? [[pid, k]] : []))
        })
        .sort((a, b) => a[0] - b[0])
      for (let i = behind(all, start[0]); i < all.length && all[i][0] < end[0]; i++) if (here(all[i][1])) return true
      return false
    },
  }
}

/**
 * What text that was cut brings along to where it is put in, of the marks beside it. `cut`: its paragraphs, with what they
 * had; `doc`: those of the document, where it is not any more. `into`: the one it is put into; `beside`: the text right
 * before that place, the first and the last of what was cut, and the text right behind the place.
 *
 * `brings`, for each of `cut`: what it had that none has now (its paragraph was cut whole), and the ranges that stayed where
 * the text was and have no text left. `from`: these, by who has them still. A range with text left is around that, and keeps
 * both its ends; but what is put back at one of them, right before that text or right behind it, is in the range again.
 */
export function carriedAlong(ranges: Ranges, cut: Holding[], doc: Holding[], into = -1, beside: (Beside | undefined)[] = []): { brings: Carried[][]; from: Map<number, Carried[]> } {
  const was = partsOf(cut)
  const pids = [...was.parts.keys()].map((pid): [number] => [pid]).sort((a, b) => a[0] - b[0])
  /** the ranges over some of it */
  const asked = new Set([...(ranges?.values() ?? [])].flat().filter(({ start, end }) => pids[behind(pids, start[0] - 1)]?.[0] <= end[0]))
  const now = partsOf(doc, new Set([...was.parts.keys(), ...[...asked].flatMap(({ start, end }) => [start[0], end[0]])]))
  const there = byPid([...now.parts.values()].flatMap((parts) => parts.flatMap((x) => x.spans)))
  /** what each of `cut` had that none has now */
  const lost = () => {
    const has = joinedByPid(there)
    return cut.map((x) => spansOf(x.has).flatMap((s) => less(s, has.get(s.pid))))
  }
  /** which of them were cut whole */
  const whole = lost().map((x) => x.length > 0)
  const moved: { end: RangeEnd; range: FileRange; has: number }[] = []
  for (const range of asked) {
    const { start, end } = range
    const [had, at] = [was, now].map((x) => [x.holder(start), x.holder(end)])
    if (at.some((x) => x && doc[x.k].fixed)) continue
    const here = (k?: number) => k === undefined || between(k, at[0]?.k ?? 0, at[1]?.k ?? Infinity)
    /** in a paragraph between those with the two ends, whatever its text is from */
    const inside = (k?: number) => k !== undefined && !!at[0] && !!at[1] && k > at[0].k && k < at[1].k
    /** whether text of it is between those in a paragraph without the marks: one that Enter cut off */
    const cutOff = () => doc.slice((at[0]?.k ?? doc.length) + 1, at[1]?.k ?? 0).some(({ src }) => src.some((s) => within(s, range)))
    /** whether it has text left, between where its ends are now */
    let left = at.some((x) => x) && (now.text(range, here) || cutOff())
    let goes = !left && was.text(range)
    if (start[0] === end[0] && start[1] === end[1]) {
      // (nothing in it: it is with the text after it, else with what is before)
      const [gone, stays] = [was.holder(start), at[0]].map((x) => nearest(x?.runs ?? [], start[1]))
      const run = nearest([gone, stays].flatMap((x) => x ?? []).sort((a, b) => a - b), start[1])
      left = stays !== undefined && stays === run
      goes = !left && gone !== undefined
    }
    const [before, first, last, after] = beside.map((x) => !!x && (inside(x[1]) || (!!x[0] && within(x[0], range) && here(x[1]))))
    /** what was cut is put right before the text left, right behind it */
    const back = [last && after && !before, before && first && !after]
    for (const [i, mark] of (start === end ? [start] : [start, end]).entries()) {
      const has = at[i]?.k
      if (has === undefined) {
        // (half of a range, cut with its table: the range is around the text it has left)
        if (left && !back[i]) addTo(there, mark[0], spanOf(mark))
      // (it is where the text is put, or stayed behind: alone, or when its paragraph was cut whole)
      } else if (goes || (back[i] && (has === into || (had[i] && (!at[i]!.runs.length || whole[had[i]!.k]))))) moved.push({ end: mark, range, has })
    }
  }
  const brings = lost()
  const from = new Map<number, Span[]>()
  const starts = new Map<number, Span[]>()
  for (const { end, range, has } of moved) {
    addTo(from, has, spanOf(end))
    const first = end === range.start
    let k = was.holder(end)?.k
    // (it may be in the paragraph beside the one with the text)
    if (k === undefined) for (k = first ? 0 : cut.length - 1; cut[k] && !cut[k].src.some((s) => within(s, range)); ) k += first ? 1 : -1
    if (first) addTo(starts, k, spanOf(end))
    else brings[k]?.push(spanOf(end))
  }
  for (const [k, spans] of starts) if (brings[k]) brings[k] = [...spans.reverse(), ...brings[k]]
  return { brings: brings.map(united), from: new Map([...from].map(([k, spans]) => [k, united(spans)])) }
}

/**
 * Of what paragraphs that go whole have (`gone`), the ends of the ranges that go on outside of them, which stay where they
 * are as what is left of those is there still: the ends of those before, and the starts of those after
 */
export function carriedHalves(ranges: Ranges, gone: Carried[][]): [ends: Carried[], starts: Carried[]] {
  const spans = joinedByPid(byPid(ranges ? gone.flatMap(spansOf) : []))
  const halves = [...new Set([...spans.keys()].flatMap((pid) => ranges!.get(pid) ?? []))].map(({ start, end }) => [end, start].map((x) => (holds(spans.get(x[0]), x) ? [spanOf(x)] : [])))
  const [ends, starts] = [0, 1].map((i) => united(halves.flatMap((half) => (half[1 - i].length ? [] : half[i]))))
  return [ends, starts]
}
