/**
 * Two changes of the same paragraphs, both made of them as they were, put together: two people join or split them at the
 * same moment. What neither took out stays, what one took out goes, and what each put in stands at its place, whoever
 * comes first.
 *
 * The paragraphs are seen as one text, with a character between two of them that stands for the start of the second: a
 * place in it is a paragraph and an offset. A join takes out the start of a paragraph, an Enter puts one in: a paragraph
 * is there (with its id, its style) as long as its start is, and holds the text from there to the next start.
 */
import { markedAs } from '../../core/docx/spec'
import { carriedApart, carriedFrom, carriedParts } from '../../core/docx/carried'
import type { Carried, Inline, ParaDirty, Paragraph } from '../../core/docx/types'
import { bothParas, bothRuns, givenPara, givenRuns, isGiven } from './given'
import { endAlike, normalize, plen, runsText, sliceRuns, stable, textDiff, type RRun } from '../edit/rich'

/** what a change replaced: `del` characters at `at` of the paragraphs as one text, by `ins` others */
export type Cut = [at: number, del: number, ins: number]

/**
 * what a change gave another look, of what it kept: the text of a range, paragraphs (their style, list, spacing), or any
 * of it. 'none': nothing, though it replaced nothing either (it gave paragraphs bookmarks of the file, or took them)
 */
export type Look = [from: number, to: number] | 'paras' | 'none' | true

/** a change of paragraphs, and all of what it replaced: the rest is as it was */
export interface ParaEdit {
  before: number[]
  /** the text of each of `before` */
  base: string[]
  next: Paragraph[]
  /** in order, apart from each other */
  cuts: Cut[]
  look?: Look
  /** the names of what the look changed (`given.ts`), where that is known */
  given?: string[]
  /** a change of the text of one paragraph: `next` is that paragraph only where the change put something */
  text?: true
}

/** stands between two paragraphs; not a character XML can hold */
const SEP = '\uFFFF'

const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
/** where each paragraph starts */
function startsOf(texts: string[]): number[] {
  let at = 0
  return texts.map((t) => (at += t.length + 1) - t.length - 1)
}
const lengthOf = (texts: string[]) => texts.reduce((n, t) => n + t.length + 1, -1)
/** the paragraph that holds place `g` (one between two: the first of them) */
function rowAt(starts: number[], g: number): number {
  let lo = 0
  let hi = starts.length - 1
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1
    if (starts[mid] <= g) lo = mid
    else hi = mid - 1
  }
  return lo
}
/** whether entry `i` is another part of the paragraph before it, which a page break cuts */
const isPart = (pids: (number | undefined)[], i: number) => i > 0 && pids[i] === pids[i - 1]
/** whether entry `i` of the one starts the same paragraph as entry `j` of the other (a part goes with the paragraph it follows) */
const sameStart = (a: number[], i: number, b: number[], j: number) => (isPart(a, i) ? isPart(b, j) : !isPart(b, j) && a[i] === b[j])

/** what a change of paragraphs replaced, as the paragraphs and their texts tell it (of equal characters, the last ones) */
function told(before: number[], base: string[], pids: number[], texts: string[]): Cut[] {
  if (before.length === pids.length && before.every((p, i) => p === pids[i])) {
    // the same paragraphs: each has its own change (changes accepted in several of them)
    const starts = startsOf(base)
    return base.flatMap((t, i): Cut[] => {
      const d = textDiff(t, texts[i])
      return d ? [[starts[i] + d.at, d.del, d.ins]] : []
    })
  }
  let head = 0
  for (let i = 0; ; i++) {
    const d = textDiff(base[i], texts[i])
    head += d ? d.at : base[i].length
    if (d || i + 1 >= base.length || i + 1 >= texts.length || !sameStart(before, i + 1, pids, i + 1)) break
    head++
  }
  const total = lengthOf(base)
  const made = lengthOf(texts)
  let tail = 0
  for (let i = base.length - 1, j = texts.length - 1; ; i--, j--) {
    const a = base[i]
    const b = texts[j]
    const n = endAlike(a, b)
    tail += n
    if (n < a.length || n < b.length || !i || !j || !sameStart(before, i, pids, j)) break
    tail++
  }
  tail = Math.min(tail, total - head, made - head)
  return [[head, total - head - tail, made - head - tail]]
}

/** how many places of one paragraph a change says at most that it replaced: a change here is of one, or a few */
const MANY = 1000

/** whether `cuts` can be what a change replaced: the rest is the same text and the same paragraphs */
function holds(cuts: unknown, before: number[], base: string[], pids: number[], texts: string[]): cuts is Cut[] {
  if (!Array.isArray(cuts)) return false
  const a = base.join(SEP)
  const b = texts.join(SEP)
  const as = startsOf(base)
  const bs = startsOf(texts)
  let i = 0
  let j = 0
  let row = 1
  let made = 1
  let many = 0
  const kept = (n: number) => {
    if (a.slice(i, i + n) !== b.slice(j, j + n)) return false
    while (made < bs.length && bs[made] <= j) made++
    for (; row < as.length && as[row] <= i + n; row++, made++) if (as[row] > i && !(bs[made] - j === as[row] - i && sameStart(before, row, pids, made))) return false
    return !(made < bs.length && bs[made] > j && bs[made] <= j + n)
  }
  for (const c of cuts as unknown[]) {
    const was = row
    if (!Array.isArray(c) || c.length !== 3 || !c.every((n) => Number.isSafeInteger(n) && n >= 0)) return false
    const [at, del, ins] = c as Cut
    if (at < i || at + del > a.length || !kept(at - i)) return false
    j += at - i + ins
    i = at + del
    while (row < as.length && as[row] <= i) row++
    many = row === was ? many + 1 : 0
    if (j > b.length || many > MANY) return false
  }
  return a.length - i === b.length - j && kept(a.length - i)
}

/** cuts that touch made one, those that replace nothing left out */
function tidy(cuts: Cut[]): Cut[] {
  const out: Cut[] = []
  for (const [at, del, ins] of cuts) {
    if (!del && !ins) continue
    const last = out[out.length - 1]
    if (last && last[0] + last[1] === at) out[out.length - 1] = [last[0], last[1] + del, last[2] + ins]
    else out.push([at, del, ins])
  }
  return out
}

/**
 * A change of paragraphs as `mergeParas` takes it; `cuts`: what it replaced, where that is known (it is checked).
 * Undefined: it cannot be told (the texts are not known).
 */
export function paraEdit(before: unknown, base: unknown, next: unknown, cuts?: unknown, look?: unknown, given?: unknown): ParaEdit | undefined {
  if (!Array.isArray(before) || !Array.isArray(base) || !Array.isArray(next) || !before.length || !next.length || base.length !== before.length) return undefined
  if (!base.every((t) => typeof t === 'string') || !next.every((p) => Array.isArray(p?.runs) && typeof p.pid === 'number' && Array.isArray(p.orig ?? []))) return undefined
  const pids = next.map((p) => p.pid as number)
  const texts = next.map(textOf)
  const known = holds(cuts, before, base, pids, texts)
  const all = tidy(known ? (cuts as Cut[]) : told(before, base, pids, texts))
  const isRange = Array.isArray(look) && look.length === 2 && look.every((n) => Number.isSafeInteger(n)) && 0 <= look[0] && look[0] < look[1] && look[1] <= lengthOf(base)
  return { before, base, next, cuts: all, ...(look || !all.length ? { look: isRange || look === 'paras' || look === 'none' ? (look as Look) : true } : {}), ...(look && isGiven(given) ? { given } : {}) }
}

/** where the offset `o` of `a` is once it was changed to `b`; in what was replaced: after what took its place */
export function mapByDiff(o: number, a: string, b: string): number {
  const d = textDiff(a, b)
  if (!d || o <= d.at) return o
  return Math.max(o, d.at + d.del) + d.ins - d.del
}

/** the characters [x, y) of paragraphs as one text */
const textIn = (texts: string[], starts: number[], x: number, y: number) => {
  const out: string[] = []
  for (let j = rowAt(starts, x); j < texts.length && starts[j] <= y; j++) out.push(texts[j].slice(Math.max(0, x - starts[j]), y - starts[j]))
  return out.join(SEP)
}

/**
 * Where the place `o` in entry `row` of the paragraphs a change found is in those it left: entry and offset. `start`: at
 * the place where something is put in, after that. Undefined: it cannot be told.
 */
export function editPos(op: { before: unknown; base?: unknown; next: Paragraph[]; cuts?: unknown }, row: number, o: number, start: boolean): [row: number, o: number] | undefined {
  const e = paraEdit(op.before, op.base, op.next, op.cuts)
  if (!e) return undefined
  const [starts, texts] = [startsOf(e.base), e.next.map(textOf)]
  const now = startsOf(texts)
  const g = starts[row] + Math.min(o, e.base[row].length)
  let to = g
  let shift = 0
  for (const [at, del, ins] of e.cuts) {
    if (g < at) break
    const put = () => textIn(texts, now, at + shift, at + shift + ins)
    if (g > at && g < at + del) to = at + shift + mapByDiff(g - at, textIn(e.base, starts, at, at + del), put())
    // (lines put in before a paragraph: a caret at its start goes on with its text)
    else if (g > at || (!del && (start || (!o && !!e.base[row] && put().includes(SEP))))) to = g + shift + ins - del
    else to = g + shift
    shift += ins - del
    if (g < at + del) break
  }
  const i = rowAt(now, to)
  return [i, to - now[i]]
}

/** what a change replaced in a text, and what it put in there */
export interface Written {
  at: number
  was: string
  put: string
}

/**
 * Whether `cuts`, in order and apart from each other, took out all that `text` says from `from` to `to`. The same words
 * in capitals now are there still; a break between two lines is no word.
 */
export function takesAll(text: string, cuts: Written[], from: number, to: number): boolean {
  let at = from
  let left = ''
  for (const c of cuts) {
    if (c.put.toUpperCase() === c.was.toUpperCase()) continue
    left += text.slice(at, Math.max(at, Math.min(c.at, to)))
    at = Math.max(at, c.at + c.was.length)
  }
  return !(left + text.slice(at, Math.max(at, to))).replaceAll('\n', '').replaceAll(SEP, '')
}

/** whether a change took out all of the text from one place (as `editPos` takes them) to another after it */
export function editTakes(op: Parameters<typeof editPos>[0], [row, o]: [row: number, o: number], [last, end]: [row: number, o: number]): boolean {
  const e = paraEdit(op.before, op.base, op.next, op.cuts)
  if (!e || row > last) return false
  const [starts, texts] = [startsOf(e.base), e.next.map(textOf)]
  const now = startsOf(texts)
  let shift = 0
  const cuts = e.cuts.map(([at, del, ins]): Written => {
    const c = { at, was: textIn(e.base, starts, at, at + del), put: textIn(texts, now, at + shift, at + shift + ins) }
    shift += ins - del
    return c
  })
  return takesAll(e.base.join(SEP), cuts, starts[row] + o, starts[last] + end)
}

/** whether what a change replaced has to be said: the paragraphs and their texts tell another thing */
export function untold(e: ParaEdit): boolean {
  return JSON.stringify(tidy(told(e.before, e.base, e.next.map((p) => p.pid!), e.next.map(textOf)))) !== JSON.stringify(e.cuts)
}

/** the change of `before` to `next` that left only `head` characters at the start and `tail` at the end in place */
export function cutOf(before: Paragraph[], next: Paragraph[], [head, tail]: [number, number]): Cut[] | undefined {
  const del = lengthOf(before.map(textOf)) - head - tail
  const ins = lengthOf(next.map(textOf)) - head - tail
  return del >= 0 && ins >= 0 ? [[head, del, ins]] : undefined
}

const lookOf = (p: Paragraph, pd = p.pd) => stable([p.sid, markedAs(pd, undefined), p.ps])
/** what the second half of a split paragraph says besides: the page break before the paragraph stays with the first */
const half = (pd?: ParaDirty): ParaDirty => ({ ...pd, pageBreak: false })
/** `p` with the style, list and spacing of `like` */
const withLook = (p: Paragraph, { sid, pd, ps, lst, ilvl, marker, markSz, markFont, code }: Paragraph): Paragraph => ({ ...p, sid, pd: markedAs(p.pd?.pageBreak === false ? half(pd) : pd, p.pd?.mark), ps, lst, ilvl, marker, markSz, markFont, code })

/** what the change of `before` to `next`, besides replacing `cuts`, gave another look; `names`: gets those of what it changed */
export function relooked(before: Paragraph[], next: Paragraph[], cuts: Cut[], names = new Set<string>()): Look | undefined {
  /** [x, y) of the paragraphs: the look of those that start in it, and of its text, run by run */
  const looks = (ps: Paragraph[], starts: number[]) => (x: number, y: number) => {
    const paras: string[] = []
    const at: Paragraph[] = []
    const text: [n: number, look: string, run?: Inline][] = []
    for (let j = rowAt(starts, x); j < ps.length && starts[j] <= y; j++) {
      if (starts[j] > x) {
        paras.push(lookOf(ps[j]))
        at.push(ps[j])
        text.push([1, ''])
      }
      // (not where in the file each comes from: runs alike become one, which has that of the first)
      // (a paragraph mark marked as a change, or no longer: the paragraph's look, for this)
      const mark = starts[j] + plen(ps[j].runs as RRun[])
      if (ps[j].end && mark >= x && mark <= y) paras.push(stable(ps[j].end))
      for (const r of sliceRuns(ps[j].runs as RRun[], Math.max(0, x - starts[j]), y - starts[j])) text.push([plen([r]), stable(r.t === 'text' ? { ...r, text: '', src: undefined, rp: undefined } : r), r as Inline])
    }
    return { paras: paras.join(), at, text }
  }
  const a = looks(before, startsOf(before.map(textOf)))
  const b = looks(next, startsOf(next.map(textOf)))
  let i = 0
  let j = 0
  let styled = lookOf(before[0]) !== lookOf(next[0])
  if (styled) givenPara(before[0], next[0], names)
  let [from, to] = [Infinity, 0]
  for (const [at, del, ins] of [...cuts, [lengthOf(before.map(textOf)), 0, 0] as Cut]) {
    const [x, y] = [a(i, at), b(j, j + at - i)]
    if (x.paras !== y.paras) {
      styled = true
      x.at.forEach((p, n) => y.at[n] && givenPara(p, y.at[n], names))
    }
    for (let g = i, k = 0, l = 0, [n, m] = [0, 0]; k < x.text.length && l < y.text.length; ) {
      // (where the next run of the one or the other ends)
      const step = Math.min(x.text[k][0] - n, y.text[l][0] - m)
      if (step && x.text[k][1] !== y.text[l][1]) {
        ;[from, to] = [Math.min(from, g), g + step]
        if (x.text[k][2] && y.text[l][2]) givenRuns([x.text[k][2]!], [y.text[l][2]!], names)
      }
      g += step
      if ((n += step) === x.text[k][0]) k++, (n = 0)
      if ((m += step) === y.text[l][0]) l++, (m = 0)
    }
    j += at - i + ins
    i = at + del
  }
  return from < to ? styled || [from, to] : styled ? 'paras' : undefined
}

/** a change of the text of one paragraph, `ins` in place of `del` characters at `at` (`typed`: be they the same), as `mergeParas` takes it */
export function textEdit(pid: number, text: string, at: number, del: number, ins: Inline[], typed = false, given?: unknown): ParaEdit {
  const a = Math.max(0, Math.min(at, text.length))
  const d = Math.max(0, Math.min(del, text.length - a))
  const t = (s: string) => (s ? [{ t: 'text', text: s } as Inline] : [])
  const next = [{ t: 'p', pid, ps: {}, runs: [...t(text.slice(0, a)), ...ins, ...t(text.slice(a + d))] } as Paragraph]
  // (the same characters with another look: they are the ones that were there)
  if (d && !typed && runsText(ins as RRun[]) === text.slice(a, a + d)) return { before: [pid], base: [text], next, cuts: [], look: [a, a + d], ...(isGiven(given) ? { given } : {}), text: true }
  const n = plen(ins as RRun[])
  return { before: [pid], base: [text], next, cuts: d || n ? [[a, d, n]] : [], text: true }
}

// ---------------------------------------------------------------- the two put together

/** one of the changes while the two are gone through; places in it are places in the paragraphs of both */
interface Side extends ParaEdit {
  /** its first paragraph, and where its text starts and ends */
  first: number
  from: number
  to: number
  pids: number[]
  starts: number[]
  /** the next of its cuts, where the last one ends, and how much longer the text is by then */
  k: number
  until: number
  shift: number
  lookFrom: number
  lookTo: number
  /** it gave its paragraphs another look */
  styled: boolean
  /** its first paragraph comes back under another id */
  renamed: boolean
}

function sideOf(e: ParaEdit, first: number, starts: number[]): Side {
  const from = starts[first]
  const to = from + lengthOf(e.base)
  const look = Array.isArray(e.look) ? [from + e.look[0], from + e.look[1]] : e.look === true ? [from, to] : [0, -1]
  return { ...e, first, from, to, pids: e.next.map((p) => p.pid!), starts: startsOf(e.next.map(textOf)), k: 0, until: -1, shift: 0, lookFrom: look[0], lookTo: look[1], styled: e.look === true || e.look === 'paras', renamed: e.next[0].pid !== e.before[0] }
}

/** what a cut put in: the paragraphs it starts, and its text */
function putIn(s: Side, at: number, ins: number): { pids: number[]; text: string; typed: boolean; follows: boolean; runs: () => string } {
  const rows: [number, number, number][] = []
  for (let j = rowAt(s.starts, at); j < s.starts.length && s.starts[j] <= at + ins; j++) rows.push([j, Math.max(0, at - s.starts[j]), at + ins - s.starts[j]])
  const texts = rows.map(([j, a, b]) => textOf(s.next[j]).slice(a, b))
  return {
    pids: rows.slice(1).map(([j]) => s.pids[j]),
    text: texts.join(SEP),
    typed: texts.some(Boolean),
    follows: follows(s, at),
    runs: () => JSON.stringify(rows.map(([j, a, b]) => sliceRuns(s.next[j].runs as RRun[], a, b))),
  }
}

type Put = ReturnType<typeof putIn>
/**
 * Whether what `s` puts in at `at` of what it made stands for what it struck right before: the new text of a tracked
 * change. What someone else puts at that place goes behind both.
 */
function follows(s: Side, at: number): boolean {
  const j = rowAt(s.starts, at)
  const o = at - s.starts[j]
  if (!o) return false
  const near = sliceRuns(s.next[j].runs as RRun[], o - 1, o + 1) as (RRun & { tc?: { k: string; author?: string; date?: string } })[]
  const [was, put] = [near[0]?.tc, near[1]?.tc]
  return was?.k === 'del' && put?.k === 'ins' && was.author === put.author && was.date === put.date
}

/** whether what `a` put in comes before what `b` did, at the same place: asked the other way round, the same one is first */
function isFirst(a: Side, x: Put, xDel: number, b: Side, y: Put, yDel: number): boolean {
  if (x.follows !== y.follows) return x.follows
  // (what took the place of something goes with what comes after)
  if (!xDel !== !yDel) return !xDel
  // typing at the place of an Enter stays in the first half, and so do lines pasted
  const [i, j] = [[a, x] as const, [b, y] as const].map(([s, put]) => (s.text ? 0 : put.typed ? 1 : 2))
  if (i !== j) return i < j === !xDel
  const p = x.pids.length ? Math.min(...x.pids) : -1
  const q = y.pids.length ? Math.min(...y.pids) : -1
  if (p !== q) return p < q
  return x.text !== y.text ? x.text < y.text : x.runs() <= y.runs()
}

/** a paragraph of the result: the one its start comes from, and its text */
interface Row {
  p: Paragraph
  /** a part of the paragraph before it, after a page break */
  part: boolean
  /** one of the two put it in */
  made: boolean
  runs: Inline[]
}

/**
 * `a` moved past `b`: the change that makes of the paragraphs as `b` left them those with both changes in them (the same
 * as `b` moved past `a` makes). Of a look both gave the same text, that of `a` stays, or that of `b` with `earlier`.
 * Null: nothing of `a` is left to do; undefined: they are not of the same paragraphs, or what each is of the others is
 * not known. `once`: `a` brings back what was deleted, and what `b` brought back in the same place is not put in again.
 */
export function mergeParas(a: ParaEdit, b: ParaEdit, earlier = false, once = false): ParaEdit | null | undefined {
  // the paragraphs of both in a row
  const inB = b.before.indexOf(a.before[0])
  const inA = inB < 0 ? a.before.indexOf(b.before[0]) : 0
  if (inA < 0) return undefined
  const a0 = Math.max(inB, 0)
  const b0 = inA
  const count = Math.max(a0 + a.before.length, b0 + b.before.length)
  const ids: number[] = []
  const texts: string[] = []
  for (let i = 0; i < count; i++) {
    const p = a.before[i - a0]
    const q = b.before[i - b0]
    if (p !== undefined && q !== undefined && (p !== q || a.base[i - a0] !== b.base[i - b0])) return undefined
    ids.push(p ?? q)
    texts.push(p !== undefined ? a.base[i - a0] : b.base[i - b0])
  }
  const starts = startsOf(texts)
  const A = sideOf(a, a0, starts)
  const B = sideOf(b, b0, starts)

  const rows: Row[] = []
  /** the paragraph of the result each of `ids` is in, or that its text went to */
  const into: number[] = []
  /** [x, y) of what `s` made, which is in one paragraph */
  const textAt = (s: Side, x: number, y: number) => {
    const j = rowAt(s.starts, x)
    return sliceRuns(s.next[j].runs as RRun[], x - s.starts[j], y - s.starts[j]) as Inline[]
  }
  /** adds [x, y) of what `s` made, a paragraph that starts in it by `start`; `over`: with what `s` gave it put over the look the other side did, whose text it is `by` places on */
  const put = (s: Side, x: number, y: number, start: (j: number) => void, over?: { s: Side; by: number }) => {
    for (let j = rowAt(s.starts, x); x < y; j++) {
      const end = j + 1 < s.starts.length ? s.starts[j + 1] - 1 : Infinity
      const to = Math.min(y, end)
      if (to > x) {
        const { runs } = s.next[j]
        const whole = x === s.starts[j] && to - x === plen(runs as RRun[])
        const own = whole ? runs : (sliceRuns(runs as RRun[], x - s.starts[j], to - s.starts[j]) as Inline[])
        for (const r of over ? bothRuns(textAt(over.s, x + over.by, to + over.by), own, s.given!) : own) rows[rows.length - 1].runs.push(r)
      }
      if (y <= end) return
      start(j + 1)
      x = end + 1
    }
  }
  /** whose the look of what both kept is, there being one of the two (the last one's, when both or neither gave it one) */
  const pick = (inALook: boolean, inBLook: boolean) => (inALook !== inBLook ? (inALook ? A : B) : earlier ? B : A)
  const looks = (s: Side, g: number) => s.lookFrom <= g && g < s.lookTo
  /** how `s` left each of `ids` that it kept */
  const left = (s: Side, i: number): Paragraph | undefined => {
    const g = starts[i]
    if (s.text || i < s.first || g > s.to) return undefined
    return i === s.first ? s.next[0] : s.next[rowAt(s.starts, g - s.from + s.shift)]
  }
  /** the paragraph the last start gone past is of, as each of the two left it */
  let now: [Paragraph | undefined, Paragraph | undefined] = [undefined, undefined]
  /** the paragraph `ids[i]`, still there, starts in the result (`at`: where it does in what `b` made) */
  const open = (i: number, at: number) => {
    const [p, q] = (now = [left(A, i), left(B, i)])
    if (p && A.look === 'paras') looked.push([at, at])
    const renamed = (s: Side) => s.renamed && i === s.first
    const mine = renamed(A) !== renamed(B) ? renamed(A) : pick(A.styled, B.styled) === A
    into[i] = rows.length
    const [won, lost] = !p || (q && !mine) ? [q!, p] : [p, q]
    const { given } = won === p ? A : B
    // (who gave it a look, or won a tie, need not be the one whose edit gave its mark one)
    const both = lost && A.styled && B.styled && given && won.pid === lost.pid
    let row = both ? bothParas(lost, won, given) : won.pd?.mark || !lost?.pd?.mark ? won : { ...won, pd: markedAs(won.pd, lost.pd.mark) }
    // (a change of the paragraph mark that one of the two made is not lost to the other's look)
    if (!row.end && lost?.end) row = { ...row, end: lost.end, edited: true }
    rows.push({ p: row, part: isPart(ids, i), made: false, runs: [] })
  }
  const insert = (s: Side, at: number, ins: number) =>
    put(s, at, at + ins, (j) => {
      const p = s.next[j]
      // (the second half of a paragraph that the other gave a style, or made a list item: that too)
      const [mine, theirs] = s === A ? now : [now[1], now[0]]
      const alike = (s === A ? B : A).styled && !s.look && mine && theirs && p.from === (mine.from ?? mine.pid) && lookOf(p, half(p.pd)) === lookOf(mine, half(mine.pd))
      if (alike && s === B) looked.push([q + s.starts[j] - at, q + s.starts[j] - at])
      rows.push({ p: alike ? withLook(p, theirs) : p, part: isPart(s.pids, j), made: true, runs: [] })
    })

  const stops = new Set([0, lengthOf(texts), A.from, A.to, B.from, B.to])
  for (const s of [A, B]) {
    for (const [at, del] of s.cuts) stops.add(s.from + at).add(s.from + at + del)
    if (s.lookTo > s.lookFrom) stops.add(s.lookFrom).add(s.lookTo)
  }
  const at = [...stops].sort((x, y) => x - y)
  // `a` as a change of what `b` made: `q` is the place there
  const cuts: Cut[] = []
  const looked: [number, number][] = []
  const touched: [number, number][] = []
  let q = 0
  let lookAt = 0
  let i = 0
  open(i++, 0)
  for (let n = 0; n < at.length; n++) {
    const g = at[n]
    if (g === A.from) {
      lookAt = q
      if (A.renamed) touched.push([q, q])
    }
    const cutAt = (s: Side) => (s.k < s.cuts.length && s.from + s.cuts[s.k][0] === g ? s.cuts[s.k] : undefined)
    const x = cutAt(A)
    const y = cutAt(B)
    const ax = x && A.shift + x[0]
    const by = y && B.shift + y[0]
    const mine = () => {
      if (!x?.[2]) return
      insert(A, ax!, x[2])
      cuts.push([q, 0, x[2]])
    }
    const theirs = () => {
      if (!y?.[2]) return
      insert(B, by!, y[2])
      q += y[2]
    }
    if (x?.[2] && y?.[2]) {
      const pa = putIn(A, ax!, x[2])
      const pb = putIn(B, by!, y[2])
      // the same paragraphs brought back by both (each undid the same join): once
      if ((pa.pids.length && pa.text === pb.text && pa.pids.every((p, k) => p === pb.pids[k])) || (once && x[1] === y[1] && pa.text === pb.text)) theirs()
      else if (isFirst(A, pa, x[1], B, pb, y[1])) mine(), theirs()
      else theirs(), mine()
    } else mine(), theirs()
    for (const [s, c] of [[A, x], [B, y]] as const) {
      if (!c) continue
      s.k++
      s.until = g + c[1]
      s.shift += c[2] - c[1]
    }
    // (with what was put in at its end: the second half of its last paragraph)
    if (g === A.to && A.look === true) looked.push([lookAt, q])
    if (g === A.to && A.look === 'none') touched.push([lookAt, q])
    const to = at[n + 1]
    if (to === undefined) break
    const outA = g < A.until
    const outB = g < B.until
    if (!outA && !outB) {
      const isIn = (s: Side) => g >= s.from && g < s.to && (!s.text || looks(s, g))
      const s = isIn(A) && isIn(B) ? pick(looks(A, g), looks(B, g)) : isIn(A) ? A : B
      const t = s === A ? B : A
      const both = isIn(t) && looks(A, g) && looks(B, g) && s.given
      put(s, g - s.from + s.shift, to - s.from + s.shift, () => open(i, q + starts[i++] - g), both ? { s: t, by: s.from - s.shift - t.from + t.shift } : undefined)
      if (Array.isArray(A.look) && looks(A, g)) looked.push([q, q + to - g])
    } else {
      for (; i < starts.length && starts[i] <= to; i++) {
        into[i] = rows.length - 1
        now = [undefined, undefined]
      }
      if (!outB) cuts.push([q, to - g, 0])
    }
    if (!outB) q += to - g
  }

  const next = finish(rows, ids, into, A, B)
  if (!next) return undefined
  const were = [...ids.slice(0, b0), ...B.pids, ...ids.slice(b0 + b.before.length)]
  const had = [...texts.slice(0, b0), ...b.next.map(textOf), ...texts.slice(b0 + b.before.length)]
  return within(were, had, next, tidy(cuts), looked, touched, a)
}

/** the paragraphs of the result, each with its id and what of the file it carries; undefined: one of them would be there twice */
function finish(rows: Row[], ids: number[], into: number[], A: Side, B: Side): Paragraph[] | undefined {
  const out: Paragraph[] = []
  const seen = new Set<number>()
  // whose bookmarks and comments of the file each paragraph has: they are where the text of theirs went
  const carried = (p: Paragraph) => p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  const home = new Map<number, number>()
  ids.forEach((pid, i) => !isPart(ids, i) && home.set(pid, into[i]))
  let has = rows.map((): Carried[] => [])
  const at = new Map(rows.map((r, k) => [r.p, k]))
  const placed = new Set<Carried>()
  const said: Parameters<typeof carriedApart>[1] = []
  const runsOf = (k: number) => {
    if (rows[k].part) return []
    const runs = [...rows[k].runs]
    while (rows[++k]?.part) runs.push(...rows[k].runs)
    return runs
  }
  // (one that came back has its own again)
  for (const p of [...rows.filter((r) => r.made), ...rows].map((r) => r.p).concat(A.text ? [] : A.next, B.text ? [] : B.next))
    for (const id of carriedParts(carried(p))) {
      const own = p.pid === id ? at.get(p) : undefined
      // (its own, where that has text of it: a line put right before it is not it)
      let k = own !== undefined && carriedFrom(runsOf(own)).some(([of]) => of === id) ? own : (home.get(id as number) ?? at.get(p) ?? home.get(p.pid!))
      // (a part after a page break is of the paragraph before it)
      while (k && rows[k].part) k--
      said.push([k, id, p.runs])
      if (k === undefined || placed.has(id)) continue
      placed.add(id)
      has[k].push(id)
    }
  has = carriedApart(has, said, runsOf)
  // one that is as in the file is written as the file has it, all the parts a page break cuts it in: not when they are others
  const parts = new Map<Paragraph, number>()
  for (const s of [A, B]) for (let j = s.next.length - 1, n = 0; j >= 0; j--) isPart(s.pids, j) ? n++ : (parts.set(s.next[j], n), (n = 0))
  const cut = (k: number) => {
    let n = 0
    while (rows[k + n + 1]?.part) n++
    return n !== (parts.get(rows[k].p) ?? 0)
  }
  for (const [k, r] of rows.entries()) {
    const { p } = r
    const same = r.runs.length === p.runs.length && r.runs.every((x, i) => x === p.runs[i])
    const runs = same ? p.runs : (normalize(r.runs as RRun[]) as Inline[])
    if (r.part) {
      // a part after a page break goes with the paragraph before it
      const head = out[k - 1]
      out.push(same && head.pid === p.pid && !p.orig && !head.orig ? p : { ...p, ...(head.pid === p.pid ? {} : { pid: head.pid, from: head.from ?? head.pid }), orig: head.orig, runs, edited: true })
      continue
    }
    if (seen.has(p.pid!)) return undefined
    seen.add(p.pid!)
    const mine = new Set(carried(p))
    const extra: Partial<Paragraph> = {}
    if (has[k].length !== mine.size || has[k].some((id) => !mine.has(id))) extra.orig = has[k]
    if (!p.edited && cut(k)) extra.edited = true
    out.push(same && !Object.keys(extra).length ? p : { ...p, ...extra, runs, edited: true, ...(p.caret && r.runs.length ? { caret: undefined } : {}) })
  }
  return out
}

/** the change without the paragraphs around it that it leaves as they are; null: it changes nothing */
function within(before: number[], base: string[], next: Paragraph[], cuts: Cut[], looked: [number, number][], touched: [number, number][], a: ParaEdit): ParaEdit | null {
  const ends = [...cuts.map(([at, del]): [number, number] => [at, at + del]), ...looked, ...touched]
  if (!ends.length) return null
  const starts = startsOf(base)
  let lo = rowAt(starts, ends.reduce((n, [x]) => Math.min(n, x), Infinity))
  let hi = rowAt(starts, ends.reduce((n, [, y]) => Math.max(n, y), 0))
  while (isPart(before, lo)) lo--
  while (isPart(before, hi + 1)) hi++
  const s = starts[lo]
  const look: Look | undefined = looked.length && Array.isArray(a.look) ? [looked[0][0] - s, looked[looked.length - 1][1] - s] : looked.length ? a.look : cuts.length ? undefined : 'none'
  return {
    before: before.slice(lo, hi + 1),
    base: base.slice(lo, hi + 1),
    next: next.slice(lo, next.length - (before.length - 1 - hi)),
    cuts: cuts.map(([at, del, ins]) => [at - s, del, ins]),
    ...(look ? { look } : {}),
    ...(look && a.given ? { given: a.given } : {}),
  }
}
