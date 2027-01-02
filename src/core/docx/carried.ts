import type { Carried, SrcRef } from './types'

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
  const m = /^(\d+):(\d+(?:\.5)?)?-(\d+(?:\.5)?)?$/.exec(c)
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
export const carriedParts = (list: Carried[]): Carried[] => list.filter((c, i) => isPart(c) || !String(list[i + 1]).startsWith(`${c}:-`))
const spansOf = (list: Carried[]) => carriedParts(list).flatMap((c) => read(c) ?? [])

/** `list` with each thing once: two parts that meet are one */
export function carriedOnce(list: Carried[]): Carried[] {
  const once = [...new Set(list)]
  return once.length < 2 || !once.some(isPart) ? once : united(spansOf(list))
}

/** what is in `list`, by the paragraph of the file it is of */
export const carriedIn = (list: Carried[]) => byPid(spansOf(list))
function byPid(spans: Span[]): ReadonlyMap<number, Span[]> {
  const out = new Map<number, Span[]>()
  for (const s of spans) {
    const same = out.get(s.pid)
    if (same) same.push(s)
    else out.set(s.pid, [s])
  }
  return out
}

function united(spans: Span[]): Carried[] {
  const out: Carried[] = []
  for (const [pid, mine] of byPid(spans)) {
    mine.sort((a, b) => a.from - b.from)
    const joined: Span[] = []
    for (const s of mine) {
      const last = joined[joined.length - 1]
      if (last && s.from <= last.to) last.to = Math.max(last.to, s.to)
      else joined.push({ ...s })
    }
    // (moved whole to another paragraph it is a part still: a number is looked for with the paragraph of that id)
    out.push(...joined.flatMap((s) => (all(s) && mine.length > 1 ? [pid] : said(s))))
  }
  return out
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
export function carriedLess(list: Carried[], given: ReturnType<typeof carriedIn>): Carried[] {
  return spansOf(list).flatMap((s) => {
    const less = (given.get(s.pid) ?? []).filter((x) => x.from < s.to && x.to > s.from).sort((a, b) => a.from - b.from)
    if (!less.length) return said(s)
    const out: Carried[] = []
    let { from } = s
    for (const x of less) {
      if (x.from > from) out.push(...said({ ...s, from, to: x.from, plain: false }))
      from = Math.max(from, x.to)
    }
    return from < s.to ? [...out, ...said({ ...s, from, plain: false })] : out
  })
}

/**
 * Where a paragraph of the file is cut between two pieces of text made from its runs, `before` and `after`: a place as
 * `Carried` has it, Infinity where all of it is before, -Infinity where all is after. What stood at text that is gone from
 * between them is with what is after.
 */
export function carriedPlace(before: SrcRef[], after: SrcRef[], pid: number): number {
  const next = after.find((s) => s[0] === pid)?.[1]
  const last = before.filter((s) => s[0] === pid).pop()?.[1]
  if (next === undefined || (last !== undefined && last > next)) return Infinity
  return last === undefined ? -Infinity : last === next ? next + 0.5 : last + 1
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
 * paragraphs had for either, by the place of the paragraph now. Each has what stands at its text, whichever edit came first.
 */
export function carriedApart(has: Carried[][], said: [at: number, what: Carried][], runs: (at: number) => readonly unknown[]): Carried[][] {
  const cut = new Set(said.flatMap(([, c]) => (isPart(c) ? (carriedPid(c) ?? []) : [])))
  if (!cut.size) return has
  const out = has.map((l) => l.filter((c) => !cut.has(carriedPid(c)!)))
  for (const pid of cut) {
    const mine = said.filter(([, c]) => carriedPid(c) === pid)
    const all = united(mine.flatMap(([, c]) => read(c) ?? []))
    const places = [...new Set(mine.map(([k]) => k))].sort((a, b) => a - b)
    const texts = places.map((k) => ({ k, src: carriedFrom(runs(k)).filter((s) => s[0] === pid) })).filter((t) => t.src.length)
    let rest = all
    texts.forEach(({ k, src }, i) => {
      const [here, after] = i === texts.length - 1 ? [rest, []] : carriedCut(rest, () => carriedPlace(src, texts.slice(i + 1).flatMap((t) => t.src), pid))
      out[k].push(...here)
      rest = after
    })
    if (!texts.length) out[places[0]].push(...all)
  }
  return out
}

/**
 * Those of `marks`, in the order of the file, that one of `parts` says. A mark right at a cut is with the text beside it: a start goes
 * with what follows, an end with what is before it, and what has nothing in it with what follows.
 */
export function carriedMarks<M extends { at: number; start: boolean; key?: string }>(marks: M[], parts: Carried[]): M[] {
  const spans = spansOf(parts)
  if (spans.some(all)) return marks
  // (the ends whose start is at the same place)
  const empty = new Set<M>()
  const begun = new Map<string, number>()
  for (const m of marks) {
    if (m.key === undefined) continue
    if (m.start) begun.set(m.key, m.at)
    else if (begun.get(m.key) === m.at) empty.add(m)
  }
  const after = (m: M, place: number) => m.at > place || (m.at === place && (m.start || empty.has(m)))
  return marks.filter((m) => spans.some((s) => after(m, s.from) && !after(m, s.to)))
}
