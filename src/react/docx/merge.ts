/**
 * Two changes of the same paragraphs, both made of them as they were, put together: two people join or split them at the
 * same moment, or one's edit is undone after another's. What neither took out stays, what one took out goes, and what
 * each put in stands at its place, whoever comes first.
 *
 * The paragraphs are seen as one text, with a character between two of them that stands for the start of the second: a
 * place in it is a paragraph and an offset. A join takes out the start of a paragraph, an Enter puts one in: a paragraph
 * is there (with its id, its style) as long as its start is, and holds the text from there to the next start.
 */
import type { Inline, ParaDirty, Paragraph } from '../../core/docx/types'
import { normalize, placeAfter, plen, runsText, sliceRuns, textDiff, type RRun } from '../edit/rich'

/** what a change replaced: `del` characters at `at` of the paragraphs as one text, by `ins` others */
export type Cut = [at: number, del: number, ins: number]

/** a change of paragraphs, and all of what it replaced: the rest is as it was */
export interface ParaEdit {
  before: number[]
  /** the text of each of `before` */
  base: string[]
  next: Paragraph[]
  /** in order, apart from each other */
  cuts: Cut[]
  /** it gave text or paragraphs it kept another look: any of them, or the text of a range */
  look?: true | [from: number, to: number]
  /** a change of the text of one paragraph: `next` is that paragraph only where the change put something */
  text?: true
}

/** stands between two paragraphs; not a character XML can hold */
export const SEP = '\uFFFF'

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
    let n = 0
    while (n < a.length && n < b.length && a[a.length - 1 - n] === b[b.length - 1 - n]) n++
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
  const kept = (n: number) => {
    if (a.slice(i, i + n) !== b.slice(j, j + n)) return false
    while (made < bs.length && bs[made] <= j) made++
    for (; row < as.length && as[row] <= i + n; row++, made++) if (as[row] > i && !(bs[made] - j === as[row] - i && sameStart(before, row, pids, made))) return false
    return !(made < bs.length && bs[made] > j && bs[made] <= j + n)
  }
  let many = 0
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
export function paraEdit(before: unknown, base: unknown, next: unknown, cuts?: unknown, look?: unknown): ParaEdit | undefined {
  if (!Array.isArray(before) || !Array.isArray(base) || !Array.isArray(next) || !before.length || !next.length || base.length !== before.length) return undefined
  if (!base.every((t) => typeof t === 'string') || !next.every((p) => Array.isArray(p?.runs) && typeof p.pid === 'number')) return undefined
  const pids = next.map((p) => p.pid as number)
  const texts = next.map(textOf)
  const known = holds(cuts, before, base, pids, texts)
  const all = tidy(known ? (cuts as Cut[]) : told(before, base, pids, texts))
  return { before, base, next, cuts: all, ...(look || !all.length ? { look: true } : {}) }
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

/** `x` as JSON, whatever order its keys were set in */
const stable = (x: unknown) => JSON.stringify(x, (_, v: unknown) => (v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))) : v))
const lookOf = (p: Paragraph, pd = p.pd) => stable([p.sid, pd, p.ps])
/** what the second half of a split paragraph says besides: the page break before the paragraph stays with the first */
const half = (pd?: ParaDirty): ParaDirty => ({ ...pd, pageBreak: false })
/** `p` with the style, list and spacing of `like` */
const withLook = (p: Paragraph, { sid, pd, ps, lst, ilvl, marker, markSz, markFont, code }: Paragraph): Paragraph => ({ ...p, sid, pd: p.pd?.pageBreak === false ? half(pd) : pd, ps, lst, ilvl, marker, markSz, markFont, code })

/** whether the change of `before` to `next`, besides replacing `cuts`, gave what it kept another look */
export function relooked(before: Paragraph[], next: Paragraph[], cuts: Cut[]): boolean {
  /** [x, y) of the paragraphs: the look of its text, and of the paragraphs that start in it */
  const looks = (ps: Paragraph[], starts: number[]) => (x: number, y: number) => {
    const out: unknown[] = []
    for (let j = rowAt(starts, x); j < ps.length && starts[j] <= y; j++) {
      if (starts[j] > x) out.push(lookOf(ps[j]))
      // (not where in the file each comes from: runs alike become one, which has that of the first)
      out.push(normalize(sliceRuns(ps[j].runs as RRun[], Math.max(0, x - starts[j]), y - starts[j]).map((r) => (r.t === 'text' ? { ...r, src: undefined, rp: undefined } : r))))
    }
    return stable(out)
  }
  const a = looks(before, startsOf(before.map(textOf)))
  const b = looks(next, startsOf(next.map(textOf)))
  let i = 0
  let j = 0
  for (const [at, del, ins] of [...cuts, [lengthOf(before.map(textOf)), 0, 0] as Cut]) {
    if (a(i, at) !== b(j, j + at - i)) return true
    j += at - i + ins
    i = at + del
  }
  return lookOf(before[0]) !== lookOf(next[0])
}

/** a change of the text of one paragraph, `ins` in place of `del` characters at `at` (`typed`: be they the same), as `mergeParas` takes it */
export function textEdit(pid: number, text: string, at: number, del: number, ins: Inline[], typed = false): ParaEdit {
  const a = Math.max(0, Math.min(at, text.length))
  const d = Math.max(0, Math.min(del, text.length - a))
  const t = (s: string) => (s ? [{ t: 'text', text: s } as Inline] : [])
  const next = [{ t: 'p', pid, ps: {}, runs: [...t(text.slice(0, a)), ...ins, ...t(text.slice(a + d))] } as Paragraph]
  // (the same characters with another look: they are the ones that were there)
  if (d && !typed && runsText(ins as RRun[]) === text.slice(a, a + d)) return { before: [pid], base: [text], next, cuts: [], look: [a, a + d], text: true }
  const n = plen(ins as RRun[])
  return { before: [pid], base: [text], next, cuts: d || n ? [[a, d, n]] : [], text: true }
}

/**
 * a change a collaborator made: of paragraphs, or `ins` in place of `del` characters at `at` of one. `was`: where they put
 * something in, there being an edit here that they did not know of
 */
export type Theirs = (ParaEdit | { pid: number; at: number; del: number; ins: Inline[]; over?: boolean; look?: boolean; kept?: [from: number, to: number, n: number][] }) & StepOf & { was?: Was[] }

/** a place before the step `step` was made: a paragraph, and how much text of it is before the place, or after it */
export interface Was {
  step?: number
  pid?: number
  at?: number
  rest?: number
  /** how much of what the step took out was before the place, and after it */
  left?: number
  right?: number
}

/** `step`: the step of its author's history a change is of (an id no other step in the room has); `back`: it is an undo or a redo of it */
export interface StepOf {
  back?: boolean
  step?: string
}

/** the text op `op` as a change of the paragraphs of `e`, which has its paragraph once (a page break does not cut it) */
export function typedIn(op: Exclude<Theirs, ParaEdit>, e: ParaEdit): ParaEdit | undefined {
  const i = e.before.indexOf(op.pid)
  if (i < 0 || e.before.includes(op.pid, i + 1)) return undefined
  const r = textEdit(op.pid, e.base[i], op.at, op.del, op.ins, op.over === true)
  if (!op.kept || !r.cuts.length || op.at + op.del > e.base[i].length) return r
  // (not what it only kept, see `Splice`)
  let [d, k] = [0, 0]
  const cuts = [...op.kept, [op.del, plen(op.ins as RRun[]), 0]].map(([from, to, n]): Cut => {
    const cut: Cut = [op.at + d, from - d, to - k]
    ;[d, k] = [from + n, to + n]
    return cut
  })
  return { ...r, cuts: cuts.filter(([, del, ins]) => del || ins) }
}

/** `op` without the text of the paragraph that it put in again around its own (not where they typed the same: `over`) */
function slim(op: Exclude<Theirs, ParaEdit>, e: ParaEdit): typeof op {
  const d = op.over || op.kept ? undefined : textDiff(e.base[e.before.indexOf(op.pid)]?.slice(op.at, op.at + op.del) ?? '', runsText(op.ins as RRun[]))
  return d ? { ...op, at: op.at + d.at, del: d.del, ins: sliceRuns(op.ins as RRun[], d.at, d.at + d.ins) as Inline[] } : op
}

/**
 * Whether `b`, made right after `a`, takes it back: it is the undo of it (the same text put in again by hand is another
 * text, and theirs), or takes out just what `a` put in
 */
function backs(a: Theirs | undefined, b: Theirs): boolean {
  if (!a) return false
  const undone = b.back === true && b.step !== undefined && a.step === b.step
  if ('pid' in a && 'pid' in b) return a.pid === b.pid && a.at === b.at && b.del === plen(a.ins as RRun[]) && plen(b.ins as RRun[]) === a.del && (undone || (!a.del && !a.over))
  if ('pid' in a) return false
  if ('pid' in b) {
    const e = typedIn(b, { ...a, before: a.next.map((p) => p.pid!), base: a.next.map(textOf) })
    return !!e && backs(a, { ...e, ...(undone ? { back: true, step: b.step } : {}) })
  }
  if (a.look || b.look) return false
  if (!undone) {
    let grown = 0
    const out = a.cuts.map(([at, , ins]): Cut => {
      grown += ins
      return [at + grown - ins, ins, 0]
    })
    if (a.cuts.some(([, del]) => del) || JSON.stringify(b.cuts) !== JSON.stringify(out)) return false
  }
  const same = (pids: number[], texts: string[], ps: Paragraph[]) => ps.length === pids.length && ps.every((p, i) => p.pid === pids[i] && textOf(p) === texts[i])
  return same(b.before, b.base, a.next) && same(a.before, a.base, b.next)
}

/** place `g` of the paragraphs: which one, and how much text it has after it */
function placeOf(pids: number[], texts: string[], g: number): [pid: number, rest: number] {
  const starts = startsOf(texts)
  const j = rowAt(starts, g)
  return [pids[j], starts[j] + texts[j].length - g]
}
/** see `Theirs.was` */
export const putAt = (e: ParaEdit): Was[] => {
  if (e.cuts.length !== 1 || e.cuts[0][1]) return []
  const [pid, rest] = placeOf(e.before, e.base, e.cuts[0][0])
  return [{ pid, rest }]
}

/** whether each cut of `e` puts text in, not only the start of a paragraph (`old`: one that was there before, which an undo puts back, is as text is) */
function texted(e: ParaEdit, old = false): boolean[] {
  const starts = startsOf(e.next.map(textOf))
  let grown = 0
  return e.cuts.map(([at, del, ins]) => {
    const j = starts.indexOf(at + grown + 1)
    const p = e.next[j]
    const text = ins > 1 || (ins === 1 && (!p || (old && (isPart(e.next.map((q) => q.pid), j) || (p.from ?? p.pid) === p.pid))))
    grown += ins - del
    return text
  })
}

/** the changes that stand: one they took back is as if it had not been */
function lasting(theirs: Theirs[]): Theirs[] {
  const out: Theirs[] = []
  for (const op of theirs) {
    if (backs(out[out.length - 1], op)) out.pop()
    else out.push(op)
  }
  return out
}

/** whether they put in anything but the starts of new paragraphs, and did not take that back */
export function wrote(theirs: Theirs[]): boolean {
  return lasting(theirs).some((op) => ('pid' in op ? !op.look && op.ins.length > 0 : texted(op).includes(true)))
}

/** `b`, made right after `a`, and `a` as one: what the two replaced together */
function chain(a: Cut[], b: Cut[]): Cut[] {
  // each as a range of the text between the two, and how much longer that was before it, or is after it
  let grown = 0
  const all = a.map(([at, del, ins]) => [at + (grown += ins - del) - ins + del, ins, del - ins, 0]).concat(b.map(([at, del, ins]) => [at, del, 0, ins - del]))
  const out: number[][] = []
  for (const [at, n, was, is] of all.sort((x, y) => x[0] - y[0])) {
    const last = out[out.length - 1]
    if (!last || at > last[0] + last[1]) out.push([at, n, was, is])
    else out[out.length - 1] = [last[0], Math.max(last[1], at + n - last[0]), last[2] + was, last[3] + is]
  }
  let shift = 0
  return tidy(out.map(([at, n, was, is]): Cut => [at + (shift += was) - was, n + was, n + is]))
}

/**
 * Two changes of theirs, `b` after `a`, as one. The text of a paragraph that is another by `b` was changed here meanwhile:
 * that goes with it. Undefined: they are of other paragraphs, or it is not known how the one is of what the other left.
 */
function together(a: Theirs, b: Theirs): ParaEdit | undefined {
  if ('pid' in a) {
    if ('pid' in b) return undefined
    const i = b.before.indexOf(a.pid)
    const text = b.base[i] ?? ''
    const put = runsText(a.ins as RRun[])
    if (!text.startsWith(put, a.at)) return undefined
    // (what it took out is not known: one character stands for it)
    const was = text.slice(0, a.at) + (a.del ? '\uFFFE' : '') + text.slice(a.at + put.length)
    const e = typedIn({ ...a, del: Math.min(a.del, 1), over: true, kept: undefined }, { ...b, base: b.base.map((t, k) => (k === i ? was : t)) })
    return e && together(e, b)
  }
  const pids = a.next.map((p) => p.pid!)
  const e = 'pid' in b ? typedIn(b, { ...a, before: pids, base: a.next.map(textOf) }) : b
  if (!e) return undefined
  const [i, j] = [e.before.indexOf(pids[0]), pids.indexOf(e.before[0])]
  if (i < 0 && j < 0) return undefined
  const [x, y] = [Math.max(i, 0), i < 0 ? j : 0]
  const n = Math.min(pids.length - y, e.before.length - x)
  for (let k = 0; k < n; k++) if (pids[y + k] !== e.before[x + k]) return undefined
  const at = lengthOf(e.base.slice(0, x)) + 1
  const starts = startsOf(a.next.map(textOf))
  const own = a.next.slice(y, y + n).flatMap((p, k): Cut[] => {
    const d = textDiff(textOf(p), e.base[x + k])
    return d ? [[at + starts[y + k] + d.at, d.del, d.ins]] : []
  })
  const rest = pids.length - y - n
  return {
    before: [...e.before.slice(0, x), ...a.before, ...e.before.slice(x + n)],
    base: [...e.base.slice(0, x), ...a.base, ...e.base.slice(x + n)],
    next: [...a.next.slice(0, y), ...e.next, ...(rest ? a.next.slice(-rest) : [])],
    cuts: chain(chain(a.cuts.map(([g, del, ins]) => [g + at, del, ins]), own), e.cuts.map(([g, del, ins]) => [g + starts[y], del, ins])),
  }
}

/** the changes of the same paragraphs as one each, where that can be told */
function summed(theirs: Theirs[]): Theirs[] {
  const out: Theirs[] = []
  for (let op of theirs) {
    for (let k = out.length - 1; k >= 0; k--) {
      const both = together(out[k], op)
      if (!both) continue
      op = both
      out.splice(k, 1)
    }
    out.push(op)
  }
  return out
}

/** of each cut of `e`, whether it took out the start of a paragraph, or of a part after a page break, and whether it put one in */
function startsIn(e: ParaEdit): [gone: boolean, made: boolean][] {
  const has = (starts: number[], at: number, n: number) => starts.some((g) => g > at && g <= at + n)
  const [was, is] = [startsOf(e.base), startsOf(e.next.map(textOf))]
  let grown = 0
  return e.cuts.map(([at, del, ins]) => [has(was, at, del), has(is, at + (grown += ins - del) - ins + del, ins)])
}

/** where a step puts text in: at `at` of `text`, the part `part` of its paragraph, which is `now` by now */
interface PutsIn {
  text: string
  at: number
  part: number
  now: string
}

/**
 * Whether `op`, which starts with that paragraph, leaves the place where `rebaseRuns` finds it: `op` took out what was
 * around it, or is all after it but for text, what was before it being there still. (What `op` put in right there is after
 * it only if the place is as far on as it was; paragraphs an undo put back there may belong on either side.)
 */
function clear(op: ParaEdit, { text, at, part, now }: PutsIn): boolean {
  if (op.before[part] !== op.before[0]) return false
  const place = (t: string, n = 0) => placeAfter(text, t, at - n, n) ?? NaN
  const p = startsOf(op.base)[part] + place(op.base[part])
  const moved = startsIn(op)
  const first = op.cuts.findIndex(([x, del], k) => x + del >= p || moved[k].includes(true))
  if (first < 0) return false
  const [x, del, ins] = op.cuts[first]
  const grown = op.cuts.slice(0, first).reduce((n, c) => n + c[2] - c[1], 0)
  if (!ins && x <= p && x + del >= p && now.length - place(now) === placeOf(op.before, op.base, x + del)[1]) return true
  const starts = startsOf(op.next.map(textOf))
  const old = op.next.some((q, j) => starts[j] > x + grown && starts[j] <= x + grown + ins && (isPart(op.next.map((p) => p.pid), j) || (q.from ?? q.pid) === q.pid))
  return place(now, Math.min(1, at)) >= 0 && x >= p + (place(now) === at && !old ? 0 : 1)
}

/**
 * Whether they joined the paragraph `pid` to another, or put text into both, or into a part after a page break they made
 * of it, at once: each of their changes on its own, and all of them as one. (Not when `step` is clear of that.)
 */
export function spread(theirs: Theirs[], pid: number, step?: PutsIn): boolean {
  const wide = (op: Theirs) => {
    if ('pid' in op || (step && op.before[0] === pid && clear(op, step))) return false
    const pids = [...op.before, ...op.next.map((p) => p.pid)]
    const moved = startsIn(op)
    if (!pids.includes(pid) || !moved.flat().includes(true)) return false
    const gone = moved.some(([x]) => x)
    if (pids.some((p) => p !== pid)) return gone || texted(op, true).includes(true)
    // (a part they joined to the next: where the end of its text was is not told by the end of that)
    return moved.some(([, y]) => y) ? gone || texted(op).includes(true) : gone && !!step && step.at === step.text.length
  }
  const all = lasting(theirs)
  if (!all.some(wide)) return false
  // (as one they may be text only, as typing is: where the step's goes is told by what was before it, there now or before them)
  const n = Math.min(1, step?.at ?? 0)
  const told = (t: string) => !step || placeAfter(step.text, t, step.at - n, n) !== undefined
  return summed(all).some((op) => wide(op) || !(told(step?.now ?? '') || ('before' in op && told(op.base[op.before.indexOf(pid) + (step?.part ?? 0)] ?? ''))))
}

/** what the one puts in is in what the other does: after `n` of what `a` puts in, or `b` */
type Within = { in: 'a' | 'b'; n: number }

/** offset `o` of `text`, not in the middle of an emoji: after it */
const whole = (text: string, o: number) => (/^[\ud800-\udbff][\udc00-\udfff]/.test(text.slice(Math.max(o - 1, 0))) && o > 0 ? o + 1 : o)

/**
 * Whether what `b` did cannot be told from what `a`, a step taken back, puts back or takes out, at the same place; `first`:
 * whether `a` puts in what comes first there, where that is known (`b` was made right before, or after, what `a` puts back,
 * or in it). `only`: theirs before `b` are not of these paragraphs
 */
function mixed(a: ParaEdit, b: ParaEdit & { was?: Was[] }, made?: number, only = true): { mixed: boolean; first?: boolean | Within } {
  const j = b.before.findIndex((pid) => a.before.includes(pid))
  const shift = startsOf(a.base)[a.before.indexOf(b.before[j])] - startsOf(b.base)[j]
  // (only the start of a paragraph put back: text next to it is none of the step's)
  const text = texted(a)
  const starts = startsOf(a.next.map(textOf))
  const { pid, at, rest, left, right } = b.was?.filter((x) => x.step === made).pop() ?? {}
  // (told by what of the step's own text is before it, whatever else they put in that; else by the place in the whole paragraph)
  const own = left !== undefined && left + right! === a.cuts.reduce((n, c) => n + c[2], 0) ? left : undefined
  const known = pid !== undefined && b.cuts.length === 1 && !b.cuts[0][1] && (own !== undefined || only || at === undefined)
  const places = known ? a.next.flatMap((p, k) => (p.pid === pid ? [starts[k] + whole(textOf(p), at ?? textOf(p).length - rest!)] : [])) : []
  let grown = 0
  let put = 0
  let first: boolean | Within | undefined
  for (const [x, del, ins] of known ? a.cuts : []) {
    const y = b.cuts[0][0] + shift
    const from = x + grown
    const mine = own === undefined ? undefined : own - put
    grown += ins - del
    put += ins
    if (!ins || (y !== x && y !== x + del)) continue
    const n = mine !== undefined ? (mine <= ins ? mine : NaN) : places.includes(from + ins) ? ins : places.includes(from) ? 0 : (places.find((g) => g > from && g < from + ins) ?? NaN) - from
    if (n === ins) first = true
    else if (n >= 0) first = n || y > x ? { in: 'a', n } : false
  }
  // (an Enter made since is right after paragraphs put back)
  const after = a.cuts.length === 1 && a.before.length + a.next.length > 2 && !b.was
  const typed = first !== undefined ? b.cuts.map(() => false) : after ? texted(b, true) : b.cuts.map(() => true)
  // (text alone put back where they took out all around it: there is one place for it)
  const alone = a.next.length === a.before.length
  const mixed = a.cuts.some(([x, del], i) =>
    b.cuts.some(([at, gone], k) => {
      const y = at + shift
      return ((del || !alone) && y < x + del && y + gone > x) || (text[i] && typed[k] && !gone && y >= x && y <= x + del)
    }),
  )
  return { mixed, first }
}

/** `op` of theirs, as `e` once it was moved past a step taken back: a text op is one still where it can be */
function passed(e: ParaEdit, op: Theirs): Theirs {
  const more = { ...(op.back ? { back: true } : {}), ...(op.step ? { step: op.step } : {}), ...(op.was ? { was: op.was } : {}) }
  if (!('pid' in op) || e.before.length > 1 || e.next.length > 1 || e.cuts.length + (e.look ? 1 : 0) !== 1 || e.look === true) return { ...e, ...more }
  const [at, del, ins] = e.look ? [e.look[0], e.look[1] - e.look[0], e.look[1] - e.look[0]] : e.cuts[0]
  return { pid: e.before[0], at, del, ins: sliceRuns(e.next[0].runs as RRun[], at, at + ins) as Inline[], ...(op.over ? { over: true } : {}), ...(e.look ? { look: true } : {}), ...more }
}

/**
 * The undo or redo of a step (`from` → `to`; `keep`: see `ReplaceOpts.keep`; `made`: when it was made) in whose paragraphs others made the changes
 * `theirs` since: the change that does it and leaves theirs, and the paragraph and offset it ends at. Undefined: that
 * cannot be told for certain. `edit` null: they did all of it. `moved`: theirs changed what the step is of; `theirs`: each
 * of theirs as it is without the step (null: nothing of it is left, or they took it back).
 */
export function mergeStep(from: Paragraph[], to: Paragraph[], theirs: Theirs[], keep: [number, number], made?: number): { edit: ParaEdit | null; at: { j: number; o: number }; moved: boolean; theirs: Map<Theirs, Theirs | null> } | undefined {
  const cuts = cutOf(from, to, keep)
  const step = paraEdit(from.map((p) => p.pid), from.map(textOf), to, cuts)
  if (!step?.cuts.length || relooked(from, to, step.cuts)) return undefined
  let edit: ParaEdit = step
  const left = new Map<Theirs, Theirs | null>(theirs.map((op) => [op, null]))
  const all = lasting(theirs)
  let only = true
  for (const [k, op] of all.entries()) {
    const { before } = edit
    if (!('pid' in op ? before.includes(op.pid) : op.before.some((pid) => before.includes(pid)))) {
      left.set(op, op)
      continue
    }
    const typed = 'pid' in op && typedIn(slim(op, edit), edit)
    const b = 'pid' in op ? typed && { ...typed, was: op.was } : op
    const place = b ? mixed(edit, b, made, only) : undefined
    only &&= !!b && !b.cuts.length
    if (!b || !place || place.mixed) return undefined
    const { first } = place
    const moved = mergeParas(edit, b, true, first ?? 'text')
    const rest = mergeParas(b, edit, false, first === undefined ? 'other' : typeof first === 'object' ? { ...first, in: 'b' } : !first)
    if (rest === undefined) return undefined
    left.set(op, rest && passed(rest, op))
    if (moved === null) {
      for (const x of all.slice(k + 1)) left.set(x, x)
      return { edit: null, at: { j: 0, o: 0 }, moved: true, theirs: left }
    }
    // (one more: text put back on both sides of what they put in, or after it, where the step's own text went before it)
    const more = moved ? moved.cuts.length - edit.cuts.length : 0
    if (!moved || (typeof first === 'object' && first.n ? more !== 1 : more !== 0 && !(typeof first === 'object' && more === 1))) return undefined
    edit = moved
  }
  const [at, gone] = edit.cuts[edit.cuts.length - 1]
  const end = edit.cuts.reduce((n, [, del, ins]) => n + ins - del, at + gone)
  const starts = startsOf(edit.next.map(textOf))
  const j = rowAt(starts, end)
  return { edit, at: { j, o: end - starts[j] }, moved: edit !== step, theirs: left }
}

/** whether they made no paragraphs but as many as they had joined before */
export function level(theirs: Theirs[]): boolean {
  let n = 0
  return theirs.every((op) => 'pid' in op || (n += op.next.length - op.before.length) <= 0) && !n
}

/** whether all they did, as one, was to put new paragraphs in after place `at` of paragraph `pid`: what goes to that place is before them (not when those were there before) */
export function below(theirs: Theirs[], pid: number, at: number): boolean {
  const [op, more] = summed(lasting(theirs))
  if (!op || more || 'pid' in op || op.before[0] !== pid || op.cuts.length !== 1) return false
  const [x, del] = op.cuts[0]
  const j = startsOf(op.next.map(textOf)).indexOf(x + 1)
  const made = op.next[j]
  return x === at && !del && !!made && !isPart(op.next.map((p) => p.pid), j) && (made.from ?? made.pid) !== made.pid
}

/** the first `n` parts of paragraph `pid`, which page breaks cut, as the first of `theirs` that is of it found them */
export function headOf(theirs: Theirs[], pid: number, n: number): Paragraph[] {
  for (const op of lasting(theirs)) {
    const i = 'pid' in op ? -1 : op.before.indexOf(pid)
    if ('pid' in op || i < 0) continue
    return op.base.slice(i, i + n).map((text, k) => ({ t: 'p', pid, ps: {}, runs: text ? [{ t: 'text', text } as Inline] : [], ...(k ? { pb: true } : {}) }))
  }
  return []
}

/** whether `e` is a change of `now`, and of nothing in it but what it says it replaces (`text`: the look of the text aside) */
export function fits(e: ParaEdit, now: (Paragraph | undefined)[], text = false): now is Paragraph[] {
  const as = (ps: Paragraph[]) => (text ? ps.map((p): Paragraph => ({ ...p, runs: [{ t: 'text', text: textOf(p) } as Inline] })) : ps)
  return now.every((p, i) => p?.pid === e.before[i] && textOf(p!) === e.base[i]) && !relooked(as(now as Paragraph[]), as(e.next), e.cuts)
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
  /** its first paragraph comes back under another id */
  renamed: boolean
}

function sideOf(e: ParaEdit, first: number, starts: number[]): Side {
  const from = starts[first]
  const to = from + lengthOf(e.base)
  const look = e.look === true ? [from, to] : e.look ? [from + e.look[0], from + e.look[1]] : [0, -1]
  return { ...e, first, from, to, pids: e.next.map((p) => p.pid!), starts: startsOf(e.next.map(textOf)), k: 0, until: -1, shift: 0, lookFrom: look[0], lookTo: look[1], renamed: e.next[0].pid !== e.before[0] }
}

/** what a cut put in: the paragraphs it starts, and its text */
function putIn(s: Side, at: number, ins: number): { pids: number[]; text: string; runs: () => string } {
  const rows: [number, number, number][] = []
  for (let j = rowAt(s.starts, at); j < s.starts.length && s.starts[j] <= at + ins; j++) rows.push([j, Math.max(0, at - s.starts[j]), at + ins - s.starts[j]])
  return {
    pids: rows.slice(1).map(([j]) => s.pids[j]),
    text: rows.map(([j, a, b]) => textOf(s.next[j]).slice(a, b)).join(SEP),
    runs: () => JSON.stringify(rows.map(([j, a, b]) => sliceRuns(s.next[j].runs as RRun[], a, b))),
  }
}

type Put = ReturnType<typeof putIn>
/** whether what `a` put in comes before what `b` did, at the same place: asked the other way round, the same one is first */
function isFirst(a: Side, x: Put, xDel: number, b: Side, y: Put, yDel: number): boolean {
  // (what took the place of something goes with what comes after)
  if (!xDel !== !yDel) return !xDel
  // typing at the place of an Enter stays in the first half
  if (!a.text !== !b.text) return a.text ? !xDel : !!yDel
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
 * `first`: whether what `a` puts in comes before what `b` put in at the same place (`text`: when it is text, `other`: not
 * when that of `b` is; the one thing the other puts in may be in that, see `Within`; else see `isFirst`).
 * Null: nothing of `a` is left to do; undefined: they are not of the same paragraphs, or what each is of the others is
 * not known.
 */
export function mergeParas(a: ParaEdit, b: ParaEdit, earlier = false, first?: boolean | 'text' | 'other' | Within): ParaEdit | null | undefined {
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
  /** adds [x, y) of what `s` made, a paragraph that starts in it by `start` */
  const put = (s: Side, x: number, y: number, start: (j: number) => void) => {
    for (let j = rowAt(s.starts, x); x < y; j++) {
      const end = j + 1 < s.starts.length ? s.starts[j + 1] - 1 : Infinity
      const to = Math.min(y, end)
      if (to > x) {
        const { runs } = s.next[j]
        const whole = x === s.starts[j] && to - x === plen(runs as RRun[])
        for (const r of whole ? runs : (sliceRuns(runs as RRun[], x - s.starts[j], to - s.starts[j]) as Inline[])) rows[rows.length - 1].runs.push(r)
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
  /** the paragraph `ids[i]`, still there, starts in the result */
  const open = (i: number) => {
    const [p, q] = (now = [left(A, i), left(B, i)])
    const renamed = (s: Side) => s.renamed && i === s.first
    const mine = renamed(A) !== renamed(B) ? renamed(A) : pick(A.look === true, B.look === true) === A
    into[i] = rows.length
    rows.push({ p: (p && q ? (mine ? p : q) : (p ?? q))!, part: isPart(ids, i), made: false, runs: [] })
  }
  const insert = (s: Side, at: number, ins: number) =>
    put(s, at, at + ins, (j) => {
      const p = s.next[j]
      // (the second half of a paragraph that the other gave a style, or made a list item: that too)
      const [mine, theirs] = s === A ? now : [now[1], now[0]]
      const alike = (s === A ? B : A).look === true && !s.look && mine && theirs && p.from === (mine.from ?? mine.pid) && lookOf(p, half(p.pd)) === lookOf(mine, half(mine.pd))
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
  const around = typeof first === 'object' && first.in === 'b' ? B : A
  const inAt = (around === A ? B : A).from + ((around === A ? b : a).cuts[0]?.[0] ?? 0)
  let after: [at: number, n: number] = [0, 0]
  let lookAt = 0
  let i = 0
  open(i++)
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
    const mine = (at = ax!, n = x?.[2]) => {
      if (!n) return
      insert(A, at, n)
      cuts.push([q, 0, n])
    }
    const theirs = (at = by!, n = y?.[2]) => {
      if (!n) return
      insert(B, at, n)
      q += n
    }
    const [cut, from, puts, others] = around === A ? ([x, ax!, mine, theirs] as const) : ([y, by!, theirs, mine] as const)
    if (typeof first === 'object' && (g === inAt || (cut && g + cut[1] === inAt))) {
      // (what is left of the one goes in after what the other put in it)
      if (cut) puts(from, first.n), (after = [from + first.n, cut[2] - first.n])
      if (g === inAt) others(), puts(...after)
    } else if (x?.[2] && y?.[2]) {
      const pa = putIn(A, ax!, x[2])
      const pb = putIn(B, by!, y[2])
      // the same paragraphs brought back by both (each undid the same join): once
      if (pa.pids.length && pa.text === pb.text && pa.pids.every((p, k) => p === pb.pids[k])) theirs()
      else if (first === false) theirs(), mine()
      else if (first === 'other' && /[^\uFFFF]/.test(pb.text)) theirs(), mine()
      else if (first === true || (first === 'text' && /[^\uFFFF]/.test(pa.text)) || isFirst(A, pa, x[1], B, pb, y[1])) mine(), theirs()
      else theirs(), mine()
    } else mine(), theirs()
    // (with what was put in at its end: the second half of its last paragraph)
    if (g === A.to && A.look === true) looked.push([lookAt, q])
    for (const [s, c] of [[A, x], [B, y]] as const) {
      if (!c) continue
      s.k++
      s.until = g + c[1]
      s.shift += c[2] - c[1]
    }
    const to = at[n + 1]
    if (to === undefined) break
    const outA = g < A.until
    const outB = g < B.until
    if (!outA && !outB) {
      const isIn = (s: Side) => g >= s.from && g < s.to && (!s.text || looks(s, g))
      const s = isIn(A) && isIn(B) ? pick(looks(A, g), looks(B, g)) : isIn(A) ? A : B
      put(s, g - s.from + s.shift, to - s.from + s.shift, () => open(i++))
      if (A.text && looks(A, g)) looked.push([q, q + to - g])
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
  // (the parts a page break cuts off the last paragraph of `b` go with it)
  const last = b0 + b.before.length
  let parts = 0
  while (isPart(ids, last + parts)) parts++
  const were = [...ids.slice(0, b0), ...B.pids, ...ids.slice(last, last + parts).map(() => B.pids[B.pids.length - 1]), ...ids.slice(last + parts)]
  const had = [...texts.slice(0, b0), ...b.next.map(textOf), ...texts.slice(b0 + b.before.length)]
  return within(were, had, next, tidy(cuts), looked, touched, a.text)
}

/** the paragraphs of the result, each with its id and what of the file it carries; undefined: one of them would be there twice */
function finish(rows: Row[], ids: number[], into: number[], A: Side, B: Side): Paragraph[] | undefined {
  const out: Paragraph[] = []
  const seen = new Set<number>()
  // whose bookmarks, comments and section break of the file each paragraph has: they are where the text of theirs went
  const carried = (p: Paragraph) => p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  const home = new Map<number, number>()
  ids.forEach((pid, i) => !isPart(ids, i) && home.set(pid, into[i]))
  const has = rows.map((): number[] => [])
  const at = new Map(rows.map((r, k) => [r.p, k]))
  const placed = new Set<number>()
  const all = [...rows.filter((r) => r.made), ...rows].map((r) => r.p).concat(A.text ? [] : A.next, B.text ? [] : B.next)
  // (one that came back has its own again, before any other that carried it)
  for (const own of [true, false])
    for (const p of all)
      for (const id of carried(p)) {
        let k = home.get(id) ?? at.get(p) ?? home.get(p.pid!)
        if (k === undefined || placed.has(id) || (own && id !== p.pid)) continue
        placed.add(id)
        // (the parts of one paragraph: the first says it)
        while (rows[k].part) k--
        has[k].push(id)
      }
  const last = lastOf(rows, A, B)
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
      out.push(same && head.pid === p.pid ? p : { ...p, ...(head.pid === p.pid ? {} : { pid: head.pid, from: head.from ?? head.pid }), runs, edited: true })
      continue
    }
    if (seen.has(p.pid!)) return undefined
    seen.add(p.pid!)
    const mine = new Set(carried(p))
    const extra: Partial<Paragraph> = {}
    if (has[k].length !== mine.size || has[k].some((id) => !mine.has(id))) extra.orig = has[k]
    if (!p.edited && cut(k)) extra.edited = true
    const sect = last(k)
    if (sect !== undefined) extra.keepSect = sect
    out.push(same && !Object.keys(extra).length ? p : { ...p, ...extra, runs, edited: true, ...(p.caret && r.runs.length ? { caret: undefined } : {}) })
  }
  return out
}

/** of the paragraphs made of one of the file, the last has its section break: what `keepSect` is to be, where that is another */
function lastOf(rows: Row[], A: Side, B: Side): (k: number) => boolean | undefined {
  const from = (p: Paragraph) => p.from ?? p.pid
  const keeps = (p: Paragraph) => p.keepSect ?? p.pid === from(p)
  const kept = new Set([...(A.text ? [] : A.next), ...(B.text ? [] : B.next)].filter(keeps).map(from))
  const last = new Map(rows.flatMap((r, k) => (r.part ? [] : [[from(r.p), k] as const])))
  return (k) => {
    const { p } = rows[k]
    if (!kept.has(from(p))) return undefined
    const want = last.get(from(p)) === k
    return want === keeps(p) ? undefined : want
  }
}

/** the change without the paragraphs around it that it leaves as they are; null: it changes nothing */
function within(before: number[], base: string[], next: Paragraph[], cuts: Cut[], looked: [number, number][], touched: [number, number][], text?: true): ParaEdit | null {
  const ends = [...cuts.map(([at, del]): [number, number] => [at, at + del]), ...looked, ...touched]
  if (!ends.length) return null
  const starts = startsOf(base)
  let lo = rowAt(starts, ends.reduce((n, [x]) => Math.min(n, x), Infinity))
  let hi = rowAt(starts, ends.reduce((n, [, y]) => Math.max(n, y), 0))
  while (isPart(before, lo)) lo--
  while (isPart(before, hi + 1)) hi++
  const s = starts[lo]
  const look = !looked.length ? undefined : text && looked.length === 1 ? ([looked[0][0] - s, looked[0][1] - s] as [number, number]) : (true as const)
  return {
    before: before.slice(lo, hi + 1),
    base: base.slice(lo, hi + 1),
    next: next.slice(lo, next.length - (before.length - 1 - hi)),
    cuts: cuts.map(([at, del, ins]) => [at - s, del, ins]),
    ...(look ? { look } : {}),
  }
}
