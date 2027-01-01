/**
 * Pure run-level text operations shared by the DOCX and PPTX editors.
 * A run is either text ({ t: 'text', text }) or an atomic object counting as one character.
 */
import { isLinkLook, type RunSet } from '../../core/docx/types'
import { sameRecord } from '../../core/same'

export interface RRun {
  t: string
  text?: string
  s?: object
  d?: object
  src?: unknown
  href?: string
  lk?: string
  /** a document read from Markdown: see `Run.mk` of core/markdown/held */
  mk?: string
  /** comment threads covering the run (DOCX) */
  cm?: string[]
  /** tracked change the run belongs to (DOCX) */
  tc?: object
  /** source run properties beyond the style (DOCX): runs that differ in it stay apart */
  rp?: string
  /** the run of the file it stands where it stands, when that is not `src` (DOCX, see `Stands` of core/docx/types) */
  in?: unknown
  sd?: boolean
  /** the text of a content control's prompt, shown while it has no answer (DOCX) */
  ph?: boolean
  /** a field's result: which field, and of which kind (DOCX) */
  fld?: string
  fn?: number
  /** an object's size: one of none shows nothing */
  w?: number
  h?: number
  /** the marks of a field the run has: `b` begin, `s` separate, `e` end (DOCX) */
  fc?: string
  /** with `s`: the link the field makes of its result (DOCX) */
  link?: string
}

/** the run of the file `r` stands where it stands: what a content control goes by */
export const standsAt = (r: RRun | undefined): unknown => r?.in ?? (r?.sd ? r.src : undefined)

const sameSource = (a: unknown, b: unknown) => a === b || (Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((x, i) => x === b[i]))

/** `run` standing where the run of the file `at` does (none: where it did) */
export function standing<R extends RRun>(run: R, at: unknown): R {
  if (at === undefined || run.t !== 'text') return run
  const out = { ...run }
  if (sameSource(at, out.src)) delete out.in
  else out.in = at
  return out
}

export interface Pos {
  /** paragraph address (container path; last segment = index in container) */
  pa: string
  o: number
}

export interface Sel {
  a: Pos
  f: Pos
}

export const rlen = (r: RRun) => (r.t === 'text' ? r.text!.length : 1)
export const plen = (runs: RRun[]) => runs.reduce((n, r) => n + rlen(r), 0)
export const collapsed = (s: Sel) => s.a.pa === s.f.pa && s.a.o === s.f.o
export const shiftPa = (pa: string, d: number) => pa.replace(/(\d+)$/, (n) => String(Number(n) + d))

export function runsText(runs: RRun[]): string {
  return runs.map((r) => (r.t === 'text' ? r.text : '\uFFFC')).join('')
}

export const sameMarks = (a: string[] | undefined, b: string[] | undefined) => (a?.length ?? 0) === (b?.length ?? 0) && (!a || a.every((x, i) => b![i] === x))

/**
 * Whether two runs may be one as to the points of their source paragraphs (a bookmark, a move range: `|p` in `rp`,
 * which only a document's runs have). The writer places a point by the source runs it stood between, so there, only
 * text of one source run is one run. The count of the points before a run (`|m`) does not say it: it is that of the XML
 * the run was last read from, the whole document's on opening and the paragraph's once it was written again, which a
 * copy has done or not yet by its own history.
 */
const samePoints = (a: RRun, b: RRun) => !a.rp?.endsWith('|p') || String(a.src) === String(b.src)

/**
 * `v` as JSON, whatever order its properties were set in: what is compared by it was made in different places (a letter
 * typed here, the text around it that came with the file or from the room)
 */
export function stable(v: unknown): string {
  if (!v || typeof v !== 'object') return JSON.stringify(v) ?? 'null'
  if (Array.isArray(v)) return `[${v.map(stable).join()}]`
  let out = ''
  for (const k of Object.keys(v).sort()) {
    const x = (v as Record<string, unknown>)[k]
    if (x !== undefined) out += `${out && ','}${JSON.stringify(k)}:${stable(x)}`
  }
  return `{${out}}`
}

/**
 * The same properties and wrappers (`rp`). Of runs of two paragraphs, joined now, the counts of points are of two
 * XMLs and say nothing: told apart by them, the text was one run in the file of a copy that had read one of the
 * paragraphs again and two in another's, which was stopped as one out of step.
 */
const uncounted = (rp: string | undefined) => rp?.replace(/\|m\d+/, '') || undefined
const paraOf = (r: RRun) => (r.src as [number, number] | undefined)?.[0]
const sameLook = (a: RRun, b: RRun) => a.rp === b.rp || (paraOf(a) !== paraOf(b) && uncounted(a.rp) === uncounted(b.rp))

const sameText = (a: RRun, b: RRun) =>
  a.t === 'text' && b.t === 'text' && a.href === b.href && a.lk === b.lk && sameRecord(a.s, b.s) && sameRecord(a.d, b.d) && sameMarks(a.cm, b.cm) && sameRecord(a.tc, b.tc) && sameLook(a, b) && samePoints(a, b) && a.mk === b.mk && sameSource(a.in, b.in)

/**
 * Comment threads text inserted at `o` joins: those covering both the character before and the one after (typing at
 * the edge of a commented range does not extend it).
 */
export function marksAt(runs: RRun[], o: number): string[] | undefined {
  let before: string[] | undefined
  let after: string[] | undefined
  let pos = 0
  for (const r of runs) {
    const n = rlen(r)
    if (pos < o && o <= pos + n) before = r.cm
    if (pos <= o && o < pos + n) {
      after = r.cm
      break
    }
    pos += n
  }
  const both = before?.filter((id) => after?.includes(id))
  return both?.length ? both : undefined
}

/** `run` covered by exactly the comment threads `cm` */
export function withMarks<R extends RRun>(run: R, cm: string[] | undefined): R {
  if (sameMarks(run.cm, cm)) return run
  const out = { ...run }
  if (cm?.length) out.cm = cm
  else delete out.cm
  return out
}

/** Merges adjacent identical text runs and drops empty ones. */
export function normalize<R extends RRun>(runs: R[]): R[] {
  const out: R[] = []
  for (const r of runs) {
    if (r.t === 'text' && !r.text) continue
    const last = out[out.length - 1]
    if (last && sameText(last, r)) out[out.length - 1] = { ...last, text: last.text! + r.text! }
    else out.push(r)
  }
  return out
}

/** Splits runs at offset o (text runs are cut). */
export function splitRuns<R extends RRun>(runs: R[], o: number): [R[], R[]] {
  const left: R[] = []
  const right: R[] = []
  let pos = 0
  for (const r of runs) {
    const n = rlen(r)
    if (pos + n <= o) left.push(r)
    else if (pos >= o) right.push(r)
    else {
      const cut = o - pos
      left.push({ ...r, text: r.text!.slice(0, cut) })
      right.push({ ...r, text: r.text!.slice(cut) })
    }
    pos += n
  }
  return [left, right]
}

export function sliceRuns<R extends RRun>(runs: R[], a: number, b: number): R[] {
  return splitRuns(splitRuns(runs, b)[0], a)[1]
}

/** how many characters `a` and `b` both start with. (Two emoji may share a UTF-16 unit: one is counted whole, never by half) */
function startAlike(a: string, b: string): number {
  let n = 0
  while (n < a.length && n < b.length && a[n] === b[n]) n++
  return /[\uD800-\uDBFF]/.test(a.charAt(n - 1)) ? n - 1 : n
}

/** how many they both end with, `most` of them */
export function endAlike(a: string, b: string, most = Math.min(a.length, b.length)): number {
  let n = 0
  while (n < most && a[a.length - 1 - n] === b[b.length - 1 - n]) n++
  return /[\uDC00-\uDFFF]/.test(a.charAt(a.length - n)) ? n - 1 : n
}

/** the one range of `a` replaced to give `b` (what both start and end with left out), null when they are the same */
export function textDiff(a: string, b: string): { at: number; del: number; ins: number } | null {
  if (a === b) return null
  const pre = startAlike(a, b)
  const suf = endAlike(a, b, Math.min(a.length, b.length) - pre)
  return { at: pre, del: a.length - pre - suf, ins: b.length - pre - suf }
}

/**
 * Whether a change of `a` to `b` that left only `head` characters at the start and `tail` at the end in place replaced
 * more than the texts tell (`textDiff`, wherever among equal characters it puts the change): text was put over a
 * selection that began or ended with the same characters, and those are not the ones that were there
 */
export function replacedAlike(a: string, b: string, head: number, tail: number): boolean {
  return head + tail < Math.min(a.length, b.length, startAlike(a, b) + endAlike(a, b))
}

/**
 * `runsText` of several states of a paragraph, to compare them: an object is a character of its own there, the same one
 * in all of them, told by the run of the file it comes from and the picture it shows (not by its size or its look, which
 * another may have changed), or by what it shows if it comes from none. By `runsText` the mark a field begins with, its
 * instruction and a picture in it are one text: an undo that took the one for the other put the picture in a second time
 * and left the field without its beginning.
 */
function textsApart(...states: RRun[][]): string[] {
  const texts = states.map(runsText)
  if (!texts.some((t) => t.includes('\uFFFC'))) return texts
  const taken = new Set(texts.flatMap((t) => t.match(/[\uE000-\uF8FF]/g) ?? []))
  const chars = new Map<string, string>()
  let code = 0xe000
  const own = (r: RRun) => {
    const { target, away, math } = r as RRun & { target?: string; away?: string; math?: { tex: string } }
    // (the text of a pasted formula is another once the worker has written it, its TeX stays)
    const key = JSON.stringify([r.t, r.src, r.fc, target, away, r.src ? '' : math ? math.tex : r.text])
    let c = chars.get(key)
    if (c === undefined) {
      while (taken.has(String.fromCharCode(code))) code++
      // (a letter for private use that the texts do not have. Of more objects than there are such, the rest are alike)
      chars.set(key, (c = code > 0xf8ff ? '\uFFFC' : String.fromCharCode(code++)))
    }
    return c
  }
  return states.map((runs) => runs.map((r) => (r.t === 'text' ? r.text : own(r))).join(''))
}

/**
 * The change of text `from` → `to` made in `cur`, which is `from` with someone else's change in it: what `to` replaced
 * is replaced in `cur` where it stands now, their text left as it is. `at`: where the replaced text ends in the result.
 * Null when the two changes are of the same characters, or when `from` → `to` changed no text (a look only): the change
 * cannot be told from theirs then.
 */
export function rebaseRuns<R extends RRun>(cur: R[], from: R[], to: R[]): { runs: R[]; at: number } | null {
  const [now, base, target] = textsApart(cur, from, to)
  const mine = textDiff(base, target)
  if (!mine) return null
  const theirs = textDiff(base, now)
  let at = mine.at
  if (theirs) {
    if (theirs.at + theirs.del <= mine.at) at = mine.at - theirs.del + theirs.ins
    else if (theirs.at < mine.at + mine.del) return null
  }
  const [left, rest] = splitRuns(cur, at)
  const [, right] = splitRuns(rest, mine.del)
  return { runs: normalize([...left, ...sliceRuns(to, mine.at, mine.at + mine.ins), ...right]), at: at + mine.ins }
}

/** `runs` cut at the places `at` (in order): the runs before the first, between each two, and behind the last */
export function cutRuns<R extends RRun>(runs: R[], at: number[]): R[][] {
  const out: R[][] = [[]]
  let [o, k] = [0, 0]
  for (let rest of runs) {
    for (;;) {
      while (at[k] <= o) (out.push([]), k++)
      const len = plen([rest])
      if (!(o + len > at[k])) break
      const [left, right] = splitRuns([rest], at[k] - o)
      out[k].push(left[0])
      o = at[k]
      rest = right[0]
    }
    out[k].push(rest)
    o += plen([rest])
  }
  while (k < at.length) (out.push([]), k++)
  return out
}

/** more words than these put in or taken out, and `textDiffs` tells one span of them all */
const FAR_APART = 2000

/**
 * The places where the text `a` became `b`, in order, as `textDiff` says each. Word by word (the fewest of them put in and
 * taken out), then by characters inside the words that differ; one span of it all where they differ in very many.
 * `unit`: what is kept or replaced whole, words here.
 */
export function textDiffs(a: string, b: string, unit = /[\p{L}\p{M}\p{N}]+|[^]/gu): { at: number; del: number; ins: number }[] {
  const words = (s: string) => s.match(unit) ?? []
  const x = words(a)
  const y = words(b)
  let head = 0
  while (head < x.length && head < y.length && x[head] === y[head]) head++
  let tail = 0
  while (tail < x.length - head && tail < y.length - head && x[x.length - 1 - tail] === y[y.length - 1 - tail]) tail++
  const [n, m] = [x.length - head - tail, y.length - head - tail]
  // (Myers: `reach[k]`, how many words of the one are gone through on diagonal `k` with `d` of them put in or taken out)
  const max = Math.min(n + m, FAR_APART)
  const reach = new Int32Array(2 * max + 3)
  const trace: Int32Array[] = []
  const down = (v: Int32Array, mid: number, k: number, d: number) => k === -d || (k !== d && v[mid + k - 1] < v[mid + k + 1])
  let found = -1
  for (let d = 0; d <= max && found < 0; d++) {
    for (let k = -d; k <= d && found < 0; k += 2) {
      let i = down(reach, max + 1, k, d) ? reach[max + 1 + k + 1] : reach[max + 1 + k - 1] + 1
      while (i < n && i - k < m && x[head + i] === y[head + i - k]) i++
      reach[max + 1 + k] = i
      if (i >= n && i - k >= m) found = d
    }
    trace.push(reach.slice(max + 1 - d, max + 2 + d))
  }
  if (found < 0) {
    const one = textDiff(a, b)
    return one ? [one] : []
  }
  /** the words that stayed, as runs `[in a, in b, how many]`, last first */
  const same: [number, number, number][] = [[n, m, 0]]
  for (let d = found, i = n, k = n - m; d >= 0; d--) {
    const v = d ? trace[d - 1] : undefined
    const from = v && (down(v, d - 1, k, d) ? k + 1 : k - 1)
    const before = v ? v[d - 1 + from!] : 0
    const start = v ? (from! > k ? before : before + 1) : 0
    if (i > start) same.push([start, start - k, i - start])
    ;[i, k] = [before, from ?? 0]
  }
  const starts = (w: string[]) => {
    let at = 0
    return [...w.map((t) => (at += t.length) - t.length), at]
  }
  const [p, q] = [starts(x), starts(y)]
  const out: { at: number; del: number; ins: number }[] = []
  let [i, j] = [0, 0]
  for (const [u, v, len] of same.reverse()) {
    const [from, to, at, end] = [p[head + i], p[head + u], q[head + j], q[head + v]]
    const d = textDiff(a.slice(from, to), b.slice(at, end))
    if (d) out.push({ at: from + d.at, del: d.del, ins: d.ins })
    ;[i, j] = [u + len, v + len]
  }
  return out
}

/**
 * `rebaseRuns` for a change made in several places of a paragraph: each of `cuts` (`[at, del, ins]` in the text of `from`,
 * in order) is made in `cur` where it stands now, and left out where their change is of the same characters. `cuts` of
 * the result: what was replaced of `cur`. Null when nothing can be told apart from theirs.
 */
export function rebaseCuts<R extends RRun>(cur: R[], from: R[], to: R[], cuts: [number, number, number][]): { runs: R[]; at: number; cuts: [number, number, number][] } | null {
  const [now, base, target] = textsApart(cur, from, to)
  const theirs = textDiffs(base, now)
  // (those behind which the cut looked at is, and how much longer they made the text)
  let [k, by] = [0, 0]
  const done: { at: number; del: number; from: number; ins: number }[] = []
  let grown = 0
  for (let [at, del, ins] of cuts) {
    let put = at + grown
    grown += ins - del
    // (only what differs: the letters that stay keep the look they have by now. A surrogate pair is one letter)
    let head = 0
    while (head < del && head < ins && base[at + head] === target[put + head]) head++
    if (head > 0 && (head < del || head < ins) && base.charCodeAt(at + head - 1) >= 0xd800 && base.charCodeAt(at + head - 1) <= 0xdbff) head--
    at += head
    put += head
    del -= head
    ins -= head
    let tail = 0
    while (tail < del && tail < ins && base[at + del - 1 - tail] === target[put + ins - 1 - tail]) tail++
    if (tail > 0 && (tail < del || tail < ins) && base.charCodeAt(at + del - tail) >= 0xdc00 && base.charCodeAt(at + del - tail) <= 0xdfff) tail--
    del -= tail
    ins -= tail
    if (!del && !ins) continue
    for (; k < theirs.length && theirs[k].at + theirs[k].del <= at; k++) by += theirs[k].ins - theirs[k].del
    if (k < theirs.length && theirs[k].at < at + del) continue
    done.push({ at: at + by, del, from: put, ins })
  }
  if (!done.length) return null
  const kept = cutRuns(cur, done.flatMap((c) => [c.at, c.at + c.del]))
  const put = cutRuns(to, done.flatMap((c) => [c.from, c.from + c.ins]))
  const out: R[] = []
  kept.forEach((runs, i) => {
    // (one at a time: a paragraph may have more runs than a call takes arguments)
    for (const r of i % 2 ? put[i] : runs) out.push(r)
  })
  const last = done[done.length - 1]
  const grew = done.reduce((n, c) => n + c.ins - c.del, 0)
  return { runs: normalize(out), at: last.at + last.del + grew, cuts: done.map((c) => [c.at, c.del, c.ins]) }
}

/** what takes no room and shows nothing: a field's mark, its instruction, markup only carried along (DOCX) */
export const quiet = (r: RRun) => r.t === 'shape' && !r.w && !r.h

/** how many fields inside one another a caret is moved out of */
const MAX_NESTED = 64

/** the run with the mark `open` of the field that `close` ends, looked for from run `i` on in the direction `d` (-1: none) */
function matchMark(runs: RRun[], i: number, d: 1 | -1, open: string, close: string): number {
  for (let depth = 0; i >= 0 && i < runs.length; i += d) {
    const fc = runs[i].fc ?? ''
    for (const c of d > 0 ? fc : [...fc].reverse()) {
      if (c === open) depth++
      else if (c === close && !depth--) return i
    }
  }
  return -1
}

/**
 * The fields that make a link of their result, one inside another before it: the result is the runs [from, to), the
 * characters [a, b). `own`: the runs that go with the link, its marks and its instruction (not a field in the result).
 */
export function linkFields<R extends RRun>(runs: R[]): { from: number; to: number; a: number; b: number; own: R[] }[] {
  const out: { from: number; to: number; a: number; b: number; own: R[] }[] = []
  const open: { begin: number; from: number; a: number }[] = []
  let o = 0
  runs.forEach((r, i) => {
    const end = o + rlen(r)
    for (const c of r.fc ?? '') {
      const f = open[open.length - 1]
      if (c === 'b') open.push({ begin: i, from: 0, a: 0 })
      else if (c === 's' && r.link && f) Object.assign(f, { from: i + 1, a: end })
      else if (c === 'e') {
        open.pop()
        if (f?.from && f.from < i) out.push({ from: f.from, to: i, a: f.a, b: o, own: [...runs.slice(f.begin, f.from).filter(quiet), r] })
      }
    }
    o = end
  })
  return out
}

/** the one of these the run `i` is in, the innermost */
export const linkFieldAt = (runs: RRun[], i: number) => linkFields(runs).find((f) => f.from <= i && i < f.to)

/**
 * Where text put in at caret `o` goes, so that it is no part of a field: the marks of a field take no room, so the start
 * of its result and the place before it are one point on the page, as are its end and the place after it. Typed there it
 * stands before the field, or after it (in the result it would be lost when the field is updated). Only a field whose
 * result is between its marks in `runs`; a caret between two characters of a result stays.
 */
export function outOfField(runs: RRun[], o: number): number {
  let j = 0
  let pos = 0
  while (j < runs.length && pos < o) pos += rlen(runs[j++])
  if (pos !== o) return o
  const match = (i: number, d: 1 | -1, open: string, close: string) => matchMark(runs, i, d, open, close)
  // (each step moves out of one field more, and each looks through the field: no file nests them deeper than a few, so a
  // hostile one does not make a key cost the square of its size)
  for (let step = 0; ; step++) {
    // at the start of a result: the marks before the caret, back to the one that opens the field
    let k = j - 1
    while (k >= 0 && quiet(runs[k]) && !/[se]/.test(runs[k].fc ?? '')) k--
    if (step < MAX_NESTED && k >= 0 && quiet(runs[k]) && runs[k].fc?.endsWith('s') && match(j, 1, 'b', 'e') >= 0) {
      const begin = runs[k].fc!.includes('b') ? k : match(k - 1, -1, 'e', 'b')
      if (begin >= 0) {
        j = begin
        continue
      }
    }
    // at its end
    k = j
    while (k < runs.length && quiet(runs[k]) && !runs[k].fc) k++
    if (step < MAX_NESTED && k < runs.length && quiet(runs[k]) && runs[k].fc!.startsWith('e') && match(j - 1, -1, 'e', 'b') >= 0) {
      j = k + 1
      continue
    }
    return runs.slice(0, j).reduce((n, r) => n + rlen(r), 0)
  }
}

/**
 * The first text of [a, b) that says how text put in its place looks: not marked as deleted, not a content control's
 * prompt, not in one of the spans `not` (in order)
 */
export function firstText<R extends RRun>(runs: R[], a: number, b: number, not: { at: number; end: number }[] = []): R | undefined {
  let o = a
  for (const r of sliceRuns(runs, a, b)) {
    let from = o
    o += rlen(r)
    if (r.t !== 'text' || r.ph || (r.tc as { k?: string } | undefined)?.k === 'del') continue
    for (const x of not) if (from >= x.at && from < x.end) from = x.end
    if (from < o) return r
  }
}

/** Text run whose style applies at offset o (left affinity). */
export function runAt<R extends RRun>(runs: R[], o: number): R | undefined {
  const [l, r] = splitRuns(runs, o)
  for (let i = l.length - 1; i >= 0; i--) if (l[i].t === 'text') return l[i]
  return r.find((x) => x.t === 'text')
}

/**
 * [start, end) of the link a caret at `o` is in: the run it follows (or the first text at 0) and the runs around it in the
 * same link, null when that run is in none. The result of a field that makes a link is one whatever is in it; else the
 * text with the same target and the objects (a note's mark, a symbol, a field) in a link of that text.
 */
export function linkSpan(runs: RRun[], o: number): [number, number] | null {
  let pos = 0
  const at = runs.map((r) => ({ a: pos, b: (pos += rlen(r)) }))
  let k = runs.findIndex((r, i) => at[i].a < o && o <= at[i].b && (r.t === 'text' || r.lk || linkFieldAt(runs, i)))
  if (k < 0) k = runs.findIndex((r) => r.t === 'text')
  if (k < 0 || o < at[k].a || o > at[k].b) return null
  const whole = linkFieldAt(runs, k)
  if (whole) return [whole.a, whole.b]
  const href = (runs[k].t === 'text' ? runs[k] : runs.find((r) => r.t === 'text' && r.lk === runs[k].lk))?.href
  if (!href) return null
  const lks = new Set(runs.flatMap((r) => (r.t === 'text' && r.href === href && r.lk ? [r.lk] : [])))
  const linked = (r?: RRun) => !!r && (r.t === 'text' ? r.href === href : !!r.lk && lks.has(r.lk))
  let i = k
  let j = k
  while (linked(runs[i - 1])) i--
  while (linked(runs[j + 1])) j++
  return [at[i].a, at[j].b]
}

/**
 * A run made from a link's, outside the link: without its address and its part of the file (`lk`, which the DOCX writer
 * goes by) and, there, without the look that came with the link. `link: null` tells the writer to take that off the
 * run of the file (see `RunSet`). Colour and underline of the author's own stay, those a link replaced do not come
 * back: the saved file no longer has them, and copies of one document must not act differently. The look left in `s`
 * is a guess until the paragraph is converted again.
 */
export function unlinked<R extends RRun>(run: R): R {
  const out = { ...run }
  delete out.href
  if (!out.lk) return out
  delete out.lk
  const d = { ...((out.d ?? {}) as RunSet), link: null }
  const s = { ...((out.s ?? {}) as { color?: string; u?: string }) }
  // a link made here: its look is written over whatever the run of the file has, so both go from the file, as they
  // would in a copy that reads the saved file (where the run's own colour and underline are the link's)
  if (isLinkLook(d)) {
    ;(d as RunSet).color = null
    ;(d as RunSet).u = null
  }
  if (isLinkLook(s)) {
    delete s.color
    delete s.u
  }
  out.d = d as R['d']
  out.s = s as R['s']
  return out
}

/** the link a run is in, if any */
export const linkOf = (r: RRun | undefined) => r?.lk ?? r?.href

/** `run` as text outside its link: the look a link has is not told from the author's own, so `beside`, text outside the link, says what is likely */
export function outOfLink<R extends RRun>(run: R, beside?: RRun): R {
  if (linkOf(run) === undefined) return run
  const out = unlinked(run)
  const { color, u } = (beside?.s ?? {}) as { color?: string; u?: unknown }
  const d = (out.d ?? {}) as { color?: unknown; u?: unknown }
  return { ...out, s: { ...out.s, ...(d.color == null ? { color } : {}), ...(d.u == null ? { u } : {}) } }
}

/**
 * The run whose look text put in at `o` takes: the one there, without its link at the edge of one (text typed after a
 * link is not part of it, as in Word). `within`: the link the text goes on in, though it is at its edge: what it
 * replaces was part of it.
 */
export function lookAt<R extends RRun>(runs: R[], o: number, within?: string): R | undefined {
  const [l, r] = splitRuns(runs, o)
  const sides = [l[l.length - 1], r[0]]
  // (its words rather than a line break in it: on a slide the break itself has no link in the file)
  const inLink = (link: string) => {
    const of = (x: R | undefined) => x?.t === 'text' && linkOf(x) === link
    const words = (x: R | undefined) => of(x) && /[^\n]/.test(x!.text!)
    return sides.find(words) ?? [...l].reverse().find(words) ?? r.find(words) ?? sides.find(of)
  }
  if (within !== undefined && sides.some((x) => x?.t === 'text' && linkOf(x) === within)) return inLink(within)
  const near = runAt(runs, o)
  const link = linkOf(near)
  if (!near || link === undefined) return near
  if (sides.every((x) => linkOf(x) === link)) return near.text === '\n' ? inLink(link) : near
  return outOfLink(near, runs.find((x) => x.t === 'text' && linkOf(x) === undefined))
}

/** the link that what `[from, to)` holds is a part of: it starts in the link, and some of that stays beside it (`to` none: to the end) */
export function linkOver(runs: RRun[], from: number, to?: number): string | undefined {
  const [l, r] = splitRuns(runs, from)
  const link = linkOf(r[0])
  if (link === undefined) return undefined
  return linkOf(l[l.length - 1]) === link || (to !== undefined && linkOf(splitRuns(runs, to)[1][0]) === link) ? link : undefined
}

/**
 * `look`: the run whose look it takes, when it is not one there (see `lookAt`). `held`: the run of the file the text
 * stands where it stands, when it is put in place of what stood there
 */
export function insertText<R extends RRun>(runs: R[], o: number, text: string, style?: Partial<R>, fallback?: Partial<R>, within?: string, look?: Partial<R>, held?: unknown): R[] {
  if (!text) return runs
  const [l, r] = splitRuns(runs, o)
  const base = look ?? lookAt(runs, o, within) ?? fallback
  let run = { t: 'text', ...(base ?? {}), ...(style ?? {}), text } as R
  // the look of the neighbouring run, not its tracked change: tracking marks new text itself
  if (!style?.tc) delete run.tc
  if (style?.s && base?.s) run.s = { ...base.s, ...style.s }
  if (style?.d || base?.d) run.d = { ...(base?.d ?? {}), ...(style?.d ?? {}) }
  if (run.d && !Object.keys(run.d).length) delete run.d
  run = standing(withMarks(run, marksAt(runs, o)), held)
  return normalize([...l, run, ...r])
}

/** which characters of `was` are still in `now`, a later state of it: not one that may be what went (of equal ones, any of them) */
export function stillIn(was: string, now: string): boolean[] {
  const d = textDiff(was, now)
  let from = d ? d.at : was.length
  if (d && d.del && !d.ins) while (from > 0 && was[from - 1] === was[from - 1 + d.del]) from--
  return Array.from({ length: was.length }, (_, i) => !d || i < from || i >= d.at + d.del)
}

/**
 * Where the `del` characters at `at` of `base` are in `cur`, `base` with someone else's change in it; undefined: that is
 * of them too. (An `x` put in next to an `x` may be either of the two: the one before them, when that is possible.)
 */
export function placeAfter(base: string, cur: string, at: number, del: number): number | undefined {
  const theirs = textDiff(base, cur)
  if (!theirs) return at
  if (!theirs.del && theirs.at < at + del) while (theirs.at > at && cur[theirs.at - 1] === cur[theirs.at + theirs.ins - 1]) theirs.at--
  if (theirs.at + theirs.del <= at) return at - theirs.del + theirs.ins
  return theirs.at >= at + del ? at : undefined
}

/** a field as its marks say: the runs that open it, end its instruction and close it, by index (-1: not among the runs looked at) */
interface FieldSpan {
  from: number
  sep: number
  to: number
}

/**
 * For each of `runs` that is a part of a field's machinery (a mark, or the instruction: none of it is seen, and a field
 * cannot do without it), the fields it is a part of. Of nested fields the marks and instruction of one inside another's
 * instruction are the outer one's: they are what it is told to do.
 */
function fieldParts(runs: RRun[]): (FieldSpan[] | undefined)[] {
  /** the fields open here; `hid`: the outermost one whose instruction this is, its own or one around it */
  const stack: { span: FieldSpan; hid?: FieldSpan }[] = []
  /** a field that begins before these runs */
  const before: FieldSpan = { from: -1, sep: -1, to: -1 }
  return runs.map((r, i) => {
    if (!quiet(r)) return undefined
    const hid = stack[stack.length - 1]?.hid
    const mine: FieldSpan[] = hid ? [hid] : []
    for (const c of r.fc ?? '') {
      const top = stack[stack.length - 1]
      if (c === 'b') {
        const span: FieldSpan = { from: i, sep: -1, to: -1 }
        stack.push({ span, hid: top?.hid ?? span })
        mine.push(top?.hid ?? span)
      } else if (c === 's') {
        // (its instruction is over)
        if (top) {
          top.hid = stack[stack.length - 2]?.hid
          top.span.sep = i
        }
        mine.push(top ? (top.hid ?? top.span) : before)
      } else {
        stack.pop()
        if (top) top.span.to = i
        mine.push(top ? (stack[stack.length - 1]?.hid ?? top.span) : before)
      }
    }
    return mine.length ? mine : undefined
  })
}

/** the fields that begin among `runs`, outer ones before those inside them, by the offsets of their marks (-1: none) */
function fieldOffsets(runs: RRun[]): FieldSpan[] {
  const at: number[] = []
  let o = 0
  for (const r of runs) {
    at.push(o)
    o += rlen(r)
  }
  const spans = new Set<FieldSpan>()
  for (const mine of fieldParts(runs)) for (const f of mine ?? []) if (f.from >= 0) spans.add(f)
  const off = (i: number) => (i < 0 ? -1 : at[i])
  return [...spans].sort((a, b) => a.from - b.from).map((f) => ({ from: off(f.from), sep: off(f.sep), to: off(f.to) }))
}

/**
 * Where what is put in at caret `o` goes, so that it is not part of a field's instruction, where it would not be seen
 * and would change what the field does: before the field. `split`: it ends the paragraph there (Enter, a page break),
 * which a field is not cut by: it goes before the field, or after it.
 */
export function outOfInstruction(runs: RRun[], o: number, split = false): number {
  for (const f of fieldOffsets(runs)) {
    const hidden = f.sep >= 0 ? f.sep : f.to
    if (o > f.from && (hidden < 0 || o <= hidden)) return f.from
    if (split && f.sep >= 0 && o > f.sep && f.to >= 0 && o <= f.to) return o === f.sep + 1 ? f.from : f.to + 1
  }
  return o
}

/** the offsets of `runs` at which a field's mark or instruction stands: what one key goes past, to what is seen */
export function fieldUnits(runs: RRun[]): Set<number> {
  const parts = fieldParts(runs)
  const out = new Set<number>()
  let o = 0
  runs.forEach((r, i) => {
    if (parts[i]) out.add(o)
    o += rlen(r)
  })
  return out
}

/**
 * What of [a, b) of `runs` stays when that range is deleted: the marks and instruction of every field it holds only a
 * part of, so that no field is left without one of them (a field it holds whole goes whole). And what `also` says.
 */
export function staying<R extends RRun>(runs: R[], a: number, b: number, also?: (r: R) => boolean): R[] {
  const [l, rest] = splitRuns(runs, a)
  const [mid, r] = splitRuns(rest, b - a)
  const parts = fieldParts([...l, ...mid, ...r])
  const whole = (f: FieldSpan) => f.from >= l.length && f.to >= 0 && f.to < l.length + mid.length
  return mid.filter((x, k) => also?.(x) || (parts[l.length + k] !== undefined && !parts[l.length + k]!.every(whole)))
}

/** `runs` without [a, b): what every deletion goes through (cut, typing over a selection, a key) */
export function deleteRange<R extends RRun>(runs: R[], a: number, b: number): R[] {
  if (b <= a) return runs
  return normalize([...splitRuns(runs, a)[0], ...staying(runs, a, b), ...splitRuns(runs, b)[1]])
}

/** runs [a, b) join (`on`) or leave comment thread `id` */
export function markRange<R extends RRun>(runs: R[], a: number, b: number, id: string, on: boolean): R[] {
  const [l, rest] = splitRuns(runs, a)
  const [mid, r] = splitRuns(rest, b - a)
  const marked = mid.map((x) => {
    const has = !!x.cm?.includes(id)
    if (has === on) return x
    return withMarks(x, on ? [...(x.cm ?? []), id] : x.cm!.filter((c) => c !== id))
  })
  return normalize([...l, ...marked, ...r])
}

/**
 * The properties of a format that `run` does not take; undefined: it takes none (a picture, a box). A page number, the
 * result of a field, a note's mark, a symbol and an equation are formatted as text is, but: a symbol keeps its font,
 * which its character depends on; an equation its math font, its letters italic or not by its own rules, and its places;
 * a note's mark stays raised.
 */
export function untaken(run: RRun): readonly string[] | undefined {
  if (run.t === 'text' || run.t === 'field') return []
  if (run.t !== 'ref') return undefined
  const { sym, note, eq, math } = run as RRun & { sym?: object; note?: unknown; eq?: boolean; math?: object }
  return eq || math ? ['font', 'i', 'va'] : sym ? ['font'] : note ? ['va'] : []
}

/** the runs of [a, b) become what `fn` makes of each */
export function mapRange<R extends RRun>(runs: R[], a: number, b: number, fn: (r: R) => R): R[] {
  const [l, rest] = splitRuns(runs, a)
  const [mid, r] = splitRuns(rest, b - a)
  return normalize([...l, ...mid.map(fn), ...r])
}

/** `run` with a format on it: `s` how it looks, `d` what is written */
export const formatted = <R extends RRun>(run: R, s: object, d: object): R => ({ ...run, s: { ...(run.s ?? {}), ...s }, d: { ...(run.d ?? {}), ...d } })

/** `fit`, `look`: what is written on a run in place of `d`, and how it looks in place of `s`, where that depends on the run */
export function formatRange<R extends RRun>(runs: R[], a: number, b: number, s: object, d: object, fit?: (run: R, d: object) => object, look?: (run: R, s: object) => object): R[] {
  return mapRange(runs, a, b, (x) => {
    const not = untaken(x)
    if (!not) return x
    const taken = (o: object) => Object.fromEntries(Object.entries(o).filter(([k]) => !not.includes(k)))
    return formatted(x, taken(look ? look(x, s) : s), taken(fit ? fit(x, d) : d))
  })
}

/** Previous grapheme boundary (surrogate pairs + combining marks). */
export function prevBoundary(text: string, o: number): number {
  if (o <= 0) return 0
  type Seg = { segment(s: string): Iterable<{ index: number }> }
  const Segmenter = (Intl as unknown as { Segmenter?: new (l?: string, o?: object) => Seg }).Segmenter
  if (Segmenter) {
    let last = 0
    for (const s of new Segmenter(undefined, { granularity: 'grapheme' }).segment(text.slice(0, o))) last = s.index
    return last
  }
  const c = text.charCodeAt(o - 1)
  return c >= 0xdc00 && c <= 0xdfff && o >= 2 ? o - 2 : o - 1
}

export function nextBoundary(text: string, o: number): number {
  if (o >= text.length) return text.length
  type Seg = { segment(s: string): Iterable<{ index: number; segment: string }> }
  const Segmenter = (Intl as unknown as { Segmenter?: new (l?: string, o?: object) => Seg }).Segmenter
  if (Segmenter) {
    for (const s of new Segmenter(undefined, { granularity: 'grapheme' }).segment(text.slice(o))) return o + s.segment.length
  }
  const c = text.charCodeAt(o)
  return c >= 0xd800 && c <= 0xdbff ? o + 2 : o + 1
}
