/**
 * Tracked changes accepted or rejected, and links made by fields taken off or changed, told as what was taken out and
 * what was only marked: see `DocxCollab.onCommit`.
 */

import type { Inline, Paragraph } from '../core/docx/types'
import type { DocxCommit } from '../react/docx/DocxEditor'
import { cutOf, type Cut } from '../react/docx/merge'
import { goesWith } from '../core/docx/spec'
import { linkFields, normalize, plen, stable, type RRun } from '../react/edit/rich'
import { asOne, pieces, type Splice } from './docx-text'

/** a run or, without one, the place between two paragraphs */
interface Piece {
  run?: Inline
  n: number
  text: string
  /** all but the text, and without what the change gives the text that stays, or takes off it */
  key: string
  bare: string
}
/** that of a review, and of another link, or none */
const REVIEWED = ['tc', 'other', 'sides', 'result', 'rp']
const LINKED = ['s', 'd', 'lk', 'href', 'rp']

/** `of`: the pieces of the runs told before (the other paragraphs have most of them too) */
function piecesOf(paras: Paragraph[], of: Map<Inline, Piece>, given: string[]): Piece[] {
  return paras.flatMap((p, i) => {
    const runs = p.runs.map((run): Piece => {
      const had = of.get(run)
      if (had) return had
      const { text: _t, src: _s, ...look } = run as Inline & { text?: string }
      const bare = Object.fromEntries(Object.entries(look).filter(([k]) => !given.includes(k)))
      const text = run.t === 'text' ? run.text : ''
      const piece = { run, n: plen([run as RRun]), text, key: stable(look), bare: stable(run.t === 'text' ? bare : { ...bare, text: _t }) }
      of.set(run, piece)
      return piece
    })
    const start = JSON.stringify([p.pid, !!p.pb])
    return i ? [{ n: 1, text: '', key: start, bare: start }, ...runs.filter((r) => r.n)] : runs.filter((r) => r.n)
  })
}

/** what was taken out of `before` to get `next`, when that is all or some of what `may` go */
function takenOut(before: Piece[], next: Piece[], may: (b: Piece) => boolean): Cut[] | undefined {
  const out: Cut[] = []
  let [j, o, at] = [0, 0, 0]
  for (const b of before) {
    const goes = may(b)
    for (let i = 0; i < b.n; ) {
      const to = next[j]
      const left = to ? to.n - o : 0
      // (one that goes, one character at a time: some of it may have stayed)
      const n = goes ? 1 : Math.min(b.n - i, left)
      const same = !!to && !b.run === !to.run && (goes ? may(to) && b.key === to.key : b.bare === to.bare) && b.text.slice(i, i + n) === to.text.slice(o, o + n)
      if (same) {
        o += n
        if (o === to.n) [j, o] = [j + 1, 0]
      } else if (goes) {
        const last = out[out.length - 1]
        if (last && last[0] + last[1] === at) last[1]++
        else out.push([at, 1, 0])
      } else return undefined
      i += n
      at += n
    }
  }
  return j === next.length ? out : undefined
}

/**
 * What a review of `before` that made `next` replaced, or the undo of one: the places of the text that went, or came
 * back, in the paragraphs as one text (one character between two). Undefined: it is another change.
 */
export function reviewCuts(before: Paragraph[], next: Paragraph[]): Cut[] | undefined {
  const tracked = (ps: Paragraph[]) => ps.some((p) => p.end || p.br?.tc || p.runs.some((r) => r.tc))
  if (!tracked(before) && !tracked(next)) return undefined
  if (before[0].pid !== next[0].pid) return undefined
  const told = new Map<Inline, Piece>()
  const [a, b] = [before, next].map((ps) => piecesOf(ps, told, REVIEWED))
  const [yes, no] = [true, false].map((accept) => (p: Piece) => (p.run?.tc ? goesWith(p.run.tc, accept) : !p.run))
  const gone = takenOut(a, b, yes) ?? takenOut(a, b, no)
  if (gone) return gone
  let grown = 0
  return (takenOut(b, a, yes) ?? takenOut(b, a, no))?.map(([at, n]): Cut => {
    grown += n
    return [at - (grown - n), 0, n]
  })
}

/**
 * The same of links that are fields, taken off or given another address: the marks of the field go, and the text in it
 * stays, with another look. As one range, that text would be taken out and put in: twice by two who do so at the same
 * moment, and what somebody does in it meanwhile would be lost. (Not of the undo, which puts the marks back: a link
 * that somebody gives the text at the same moment would then stand inside the field.)
 */
function linkCuts(before: Paragraph[], next: Paragraph[]): Cut[] | undefined {
  const [was, now] = [before, next].map(linksOf)
  if (was.length <= now.length || before[0].pid !== next[0]?.pid) return undefined
  // (each goes or stays whole: where a link ends with another in it, two marks alike stand side by side, and the runs do
  // not tell whose is gone)
  const stay = new Map<string, number>()
  for (const { key } of now) stay.set(key, (stay.get(key) ?? 0) + 1)
  const marks = new Set<Inline>()
  for (const { own, key } of was) {
    const n = stay.get(key) ?? 0
    if (n) stay.set(key, n - 1)
    else for (const r of own) marks.add(r)
  }
  const told = new Map<Inline, Piece>()
  const [a, b] = [before, next].map((ps) => piecesOf(ps, told, LINKED))
  return takenOut(a, b, (p) => !!p.run && marks.has(p.run))
}

/** the links of `paras` that are fields: their marks, and what tells them apart, the address and the place in the text without the marks of any */
function linksOf(paras: Paragraph[]): { own: Inline[]; key: string }[] {
  return paras.flatMap((p, i) => {
    const links = linkFields(p.runs as RRun[])
    const marks = new Set(links.flatMap((f) => f.own))
    let o = 0
    const upto = (p.runs as RRun[]).map((r) => (o += marks.has(r) ? 0 : plen([r])))
    return links.map((f) => ({ own: f.own as Inline[], key: stable([i, upto[f.from - 1], upto[f.to - 1], f.own.map((r) => r.link ?? null)]) }))
  })
}

/** all that is in the links whose marks `cuts` take out: a picture or a field there does not say itself that it is in one */
function linkedBy(runs: Inline[], cuts: Cut[]): Set<Inline> {
  const gone = new Set(cuts.flatMap(([at, n]) => Array.from({ length: n }, (_, i) => at + i)))
  return new Set(linkFields(runs as RRun[]).flatMap((f) => (gone.has(f.a - 1) ? runs.slice(f.from, f.to) : [])))
}

/** as many changes as one op says that it left text between them (`Kept`) */
const MOST = 1000

/** the text of `runs` in each of `ranges`, in order and apart from each other */
const within = (runs: Inline[], ranges: [from: number, to: number][]) => pieces(runs, ranges.flat()).filter((_, i) => i % 2)

/** more links than one paragraph has: told together, as each op goes through the paragraph */
const LINKS = 200

/**
 * `cuts` that take out the marks of links, those of each link (and of links in it) on their own: an op is of one
 * paragraph, and a table that somebody pastes between two links puts them in two.
 */
function byLink(runs: Inline[], cuts: Cut[]): Cut[][] {
  const out: Cut[][] = [[]]
  let depth = 0
  within(runs, cuts.map(([at, n]) => [at, at + n])).forEach((marks, i) => {
    let [at] = cuts[i]
    for (const r of marks) {
      const own = out[out.length - 1]
      const last = own[own.length - 1]
      if (last && last[0] + last[1] === at) last[1]++
      else own.push([at, 1, 0])
      at++
      for (const c of (r as RRun).fc ?? '') depth += c === 'b' ? 1 : c === 'e' ? -1 : 0
      if (!depth) out.push([])
    }
  })
  return out.filter((own) => own.length)
}

/** `runs` after the changes `some`, made one after the other */
function made(runs: Inline[], some: Splice[]): Inline[] {
  let grown = 0
  const left = pieces(runs, some.flatMap((p) => {
    const at = p.at - grown
    grown += plen(p.ins as RRun[]) - p.del
    return [at, at + p.del]
  }))
  const out = left.flatMap((rs, i) => (i % 2 ? some[(i - 1) / 2].ins : rs))
  return normalize(out as RRun[]) as Inline[]
}

/** where the text of `a` has another look in `b`, which has the same text, and where the runs `told` are */
function relook(a: Inline[], b: Inline[], told?: Set<Inline>): Splice[] {
  const ranges: [number, number][] = []
  const looks = (runs: Inline[]) => runs.map((r) => [plen([r as RRun]), r] as const).filter(([n]) => n)
  const lookOf = (r: Inline) => stable(r.t === 'text' ? { ...r, text: '' } : r)
  const [x, y] = [looks(a), looks(b)]
  let [i, j, n, m, at] = [0, 0, 0, 0, 0]
  let open = -1
  while (i < x.length && j < y.length) {
    const step = Math.min(x[i][0] - n, y[j][0] - m)
    const same = !told?.has(x[i][1]) && (x[i][1] === y[j][1] || lookOf(x[i][1]) === lookOf(y[j][1]))
    if (!same && open < 0) open = at
    if (same && open >= 0) {
      ranges.push([open, at])
      open = -1
    }
    at += step
    if ((n += step) === x[i][0]) [i, n] = [i + 1, 0]
    if ((m += step) === y[j][0]) [j, m] = [j + 1, 0]
  }
  if (open >= 0) ranges.push([open, at])
  const texts = within(b, ranges)
  return ranges.map(([from, to], i) => ({ at: from, del: to - from, ins: texts[i], look: true }))
}

/**
 * The same of one paragraph, as changes of its text to be made one after the other: the marks taken off (or put back),
 * and the text that went (or came back), each at its own places, so that what somebody types between them stays there.
 * Undefined: it is another change, or one place only.
 */
export function reviewSteps(before: Paragraph, next: Paragraph): { splice: Splice; runs: Inline[] }[] | undefined {
  const reviewed = reviewCuts([before], [next])
  const links = reviewed ? undefined : linkCuts([before], [next])
  const each = links && byLink(before.runs, links)
  const cuts = reviewed ?? each?.flat()
  if (!cuts) return undefined
  const gone = cuts.some(([, del]) => del)
  let grown = 0
  const taken = cuts.map(([at, del, ins]): Splice => {
    const p = { at: at + grown, del, ins: [] }
    grown += ins - del
    return p
  })
  // the text with all the places in it: with the look it had, and with the one it has now
  const [short, long] = gone ? [next.runs, before.runs] : [before.runs, next.runs]
  const texts = within(long, cuts.map(([at, del, ins], i) => (gone ? [at, at + del] : [taken[i].at, taken[i].at + ins])))
  if (!gone) taken.forEach((p, i) => (p.ins = texts[i]))
  const back = cuts.map(([at], i): Splice => ({ at: gone ? at : taken[i].at, del: 0, ins: texts[i] }))
  const full = made(short, back)
  const looks = gone ? relook(before.runs, full, reviewed ? undefined : linkedBy(before.runs, cuts)) : relook(full, next.runs)
  let n = 0
  const apart = each && each.length <= LINKS ? [...looks.map((p) => [p]), ...each.map((own) => taken.slice(n, (n += own.length)))] : undefined
  const steps = apart ?? (gone ? [looks, taken] : [taken, looks])
  if (looks.length + taken.length < 2) return undefined
  const out: { splice: Splice; runs: Inline[] }[] = []
  let runs = before.runs
  for (const step of steps)
    for (let i = 0; i < step.length; i += MOST) {
      const some = step.slice(i, i + MOST)
      const [first, last] = [some[0], some[some.length - 1]]
      const after = made(runs, some)
      const upto = last.at + plen(last.ins as RRun[])
      out.push({ splice: asOne({ at: 0, del: 0, ins: [] } as Splice, some, within(after, [[first.at, upto]])[0]), runs: after })
      runs = after
    }
  return out
}

/**
 * What the edit `c` says it replaced, in its paragraphs as one text (`before`, `next`: with the other parts of them, see
 * `wholeParas`); of changes accepted or rejected, and of links, each is its own. Undefined: the texts tell.
 */
export function cutsOf(before: Paragraph[], next: Paragraph[], c: Extract<DocxCommit, { kind: 'paras' }>): Cut[] | undefined {
  const size = (ps: Paragraph[]) => ps.reduce((n, p) => n + plen(p.runs as RRun[]) + 1, 0)
  const at = before.indexOf(c.before[0])
  const from = size(before.slice(0, at))
  const cuts = c.cuts?.map(([x, del, ins]): Cut => [from + x, del, ins]) ?? (c.keep && cutOf(before, next, [c.keep[0] + from, c.keep[1] + size(before.slice(at + c.before.length))]))
  return cuts ?? (c.over ? undefined : (reviewCuts(before, next) ?? linkCuts(before, next)))
}
