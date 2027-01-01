/**
 * Tracked changes ("suggesting"): an edit made while tracking is turned into marks. Text taken out stays, marked
 * deleted (text the author had inserted is really removed); text put in is marked inserted. Works on the result of any
 * edit (typing, Backspace / Delete, paste, replacing a selection, several paragraphs) by comparing the paragraphs
 * before and after it, so every editing path is covered without touching them.
 *
 * A paragraph mark is one too: the one Enter puts in is inserted, one a join or a selection takes out stays, deleted, so
 * that its two paragraphs are still two (see `Paragraph.end`). So is a page break of the file that an edit takes out.
 * Where paragraph marks and text go out and something comes in, what comes in stands first: it is where the edit would
 * have it, in the first of the paragraphs, and the ones after stay as they were.
 *
 * Pictures and other objects are tracked as text is, every kind of them: pictures, text boxes, shapes (charts, lines,
 * the marks of a field), page number fields, equations, notes and references. Not tracked: formatting.
 */
import { carriedLess, carriedOnce } from '../../core/docx/carried'
import type { Carried, Inline, Paragraph, PriorLook, TrackMark } from '../../core/docx/types'
import { goesWith, withPrior, markedAs } from '../../core/docx/spec'
import { findAll } from '../../core/find'
import { normalize, plen, rlen, runsText, shiftPa, splitRuns, stable, type RRun, type Sel } from '../edit/rich'

/**
 * A character, or what stands between two entries: the mark of the paragraph `of`, or (`part`) the page break after the
 * part `of`, that cuts a paragraph in two. `tc`: the change of the mark, or of the break
 */
type Tok = { b: true; of: number; part: boolean; tc?: TrackMark } | { b?: false; ch: string; run: Inline; tc?: TrackMark; obj?: boolean }
type Char = Extract<Tok, { b?: false }>

const isText = (t: Tok): t is Char => !t.b

function flatten(paras: Paragraph[]): Tok[] {
  const out: Tok[] = []
  paras.forEach((p, i) => {
    if (i > 0) {
      const part = p.pid !== undefined && paras[i - 1].pid === p.pid
      out.push({ b: true, of: i - 1, part, tc: part ? p.br?.tc : paras[i - 1].end })
    }
    for (const r of p.runs) {
      if (r.t === 'text') for (const ch of r.text.split('')) out.push({ ch, run: r, tc: r.tc })
      else out.push({ ch: '￼', run: r, obj: true, tc: r.tc })
    }
  })
  return out
}

/** `tc`, of something that is deleted under `mark`: a deletion stays whose it is, an insertion is kept in it */
export const deletion = (tc: TrackMark | null | undefined, mark: TrackMark): TrackMark => (tc?.k === 'del' ? tc : { ...mark, k: 'del', ...(tc ? { ins: tc } : {}) })

const alike = (a: Tok, b: Tok) => (a.b || b.b ? !!a.b && !!b.b : a.ch === b.ch)
/** an object is the same one also where a join has since said of it which file run it stands for (`in`, see `DocxEditor.join`) */
const sameRun = (a: Inline, b: Inline) => a === b || (!a.in && !!b.in && said([a]) === said([{ ...b, in: undefined }]))
const same = (a: Tok, b: Tok) => alike(a, b) && (!!a.b || !(a as { obj?: boolean }).obj || sameRun((a as { run: Inline }).run, (b as { run: Inline }).run))
/** the reference of a note whose mark is the text after it: it is deleted as that text is */
const marked = (t: Tok | undefined) => !!t && isText(t) && t.run.t === 'ref' && t.run.own !== undefined
const high = (t: Tok | undefined) => !!t && isText(t) && /[\uD800-\uDBFF]/.test(t.ch)

/** global offset of a position in a list of paragraphs addressed from `pa0` (paragraph marks count one) */
function globalOf(paras: Paragraph[], pa0: string, pa: string, o: number): number | undefined {
  let g = 0
  for (let j = 0; j < paras.length; j++) {
    if (shiftPa(pa0, j) === pa) return g + o
    g += plen(paras[j].runs as RRun[]) + 1
  }
  return undefined
}

function localOf(lens: number[], pa0: string, g: number): { pa: string; o: number } {
  for (let j = 0; j < lens.length; j++) {
    if (g <= lens[j] || j === lens.length - 1) return { pa: shiftPa(pa0, j), o: Math.min(g, lens[j]) }
    g -= lens[j] + 1
  }
  return { pa: pa0, o: 0 }
}

/** runs as text to compare them by, however they are cut and their keys ordered */
const said = (runs: Inline[]) => stable(normalize(runs as RRun[]))

/** rebuilds runs from tokens: characters of the same source run with the same mark join */
function runsOf(toks: Char[]): Inline[] {
  const out: Inline[] = []
  let cur: { run: Inline; tc?: TrackMark; text: string } | null = null
  const flush = () => {
    if (!cur) return
    const { tc: _old, ...rest } = cur.run as Inline & { tc?: TrackMark }
    out.push({ ...(rest as Inline & { t: 'text' }), text: cur.text, ...(cur.tc ? { tc: cur.tc } : {}) })
    cur = null
  }
  for (const t of toks) {
    if (t.obj) {
      flush()
      out.push(t.tc === (t.run as { tc?: TrackMark }).tc ? t.run : ({ ...t.run, tc: t.tc } as Inline))
      continue
    }
    if (cur && cur.run === t.run && cur.tc === t.tc) cur.text += t.ch
    else {
      flush()
      cur = { run: t.run, tc: t.tc, text: t.ch }
    }
  }
  flush()
  return normalize(out as RRun[]) as Inline[]
}

/**
 * The edit `before` → `next` (paragraphs at `pa0`, the caret `sel` after it, `selBefore` before it) made by the author
 * of `mark`, as tracked changes. `keep`: the characters at the start of the first paragraph and at the end of the last
 * that the edit does not replace (see `ReplaceOpts.keep`); not given by a command that changes no text. `marks`: whether
 * the file the document is saved as can say that a paragraph mark is a change. `joins`: see `joinedLooks`.
 */
export function trackEdit(before: Paragraph[], next: Paragraph[], pa0: string, sel: Sel, selBefore: Sel | null, mark: TrackMark, keep?: [head: number, tail: number], marks = true): { next: Paragraph[]; sel: Sel; cuts?: [number, number, number][]; joins?: Joins } {
  const B = flatten(before)
  const N = flatten(next)
  // the same text (a format, a comment): nothing for the marks to say
  if (!keep && B.length === N.length && B.every((t, i) => alike(t, N[i]))) return { next, sel }
  // the unchanged start / end can't reach into what the edit replaced (else "24%" → "31%" would read as "24" → "31",
  // the "%" matched on the wrong side). The caret says nothing about that: Replace all edits away from it.
  const [maxP, maxS] = keep ?? [B.length, B.length]
  const ga = selBefore ? globalOf(before, pa0, selBefore.a.pa, selBefore.a.o) : undefined
  let p = 0
  while (p < maxP && p < B.length && p < N.length && same(B[p], N[p])) p++
  // (before a note's reference is before its mark too: a letter of the mark was deleted, the reference is where it was)
  if (p === maxP && marked(B[p]) && p < N.length && same(B[p], N[p])) p++
  if (high(B[p - 1])) p--
  let s = 0
  while (s < maxS && s < B.length - p && s < N.length - p && same(B[B.length - 1 - s], N[N.length - 1 - s])) s++
  if (s > 0 && /[\uDC00-\uDFFF]/.test((B[B.length - s] as { ch?: string }).ch ?? '')) s--
  const removed = B.slice(p, B.length - s)
  const inserted = N.slice(p, N.length - s)
  const tracked = (t: Tok) => isText(t) || marks
  if (!removed.some(tracked) && !inserted.some(tracked)) return { next, sel }

  // A change right next to one of the same kind by the same author, made since the document was opened, goes on with
  // it, under its mark: letters typed one after another are one insertion of when it began, as in Word. (Every edit
  // comes with a mark of its own time, and runs join only under the same mark: a word typed across the end of a second
  // was two insertions.) A change read from the file has its w:id: it was made before, and what is typed now is a
  // change of its own, of now, also when the author's name is the same (two people who never set one are both "Me").
  const own = (t: Tok | undefined, k: TrackMark['k']): TrackMark | undefined => {
    if (!t || !isText(t) || (t.obj && !marked(t)) || !t.tc || t.tc.k !== k || t.tc.author !== mark.author || t.tc.mv || t.tc.id !== undefined) return undefined
    // (a deletion of text someone inserted carries that insertion: it belongs to that text, not to the change)
    const { ins: theirs, ...plain } = t.tc
    return theirs ? plain : t.tc
  }
  const left = p > 0 ? B[p - 1] : undefined
  const right = s > 0 ? B[B.length - s] : undefined

  // what stays of the removed text: deleted marks. The author's own insertion taken out again is gone for good;
  // someone else's becomes a deletion, so the reviewer still sees it. So does an object, a run that is no text: a
  // picture, a text box, a note's reference.
  // (an object the edit puts back as it was, a deleted one a selection goes over, is not taken out: it would be twice)
  const back = new Set(inserted.flatMap((t) => (isText(t) && t.obj ? [t.run] : [])))
  const theirs = new Set(removed.flatMap((t) => (isText(t) && t.obj ? [t.run] : [])))
  const mine = (t: Tok) => t.tc?.k === 'ins' && t.tc.author === mark.author
  const stays = removed.filter((t) => (isText(t) ? !(t.obj && back.has(t.run)) && (t.tc?.k === 'del' || !mine(t)) : marks && !mine(t)))
  const chars = stays.filter(isText)
  // A field's marks and instruction stay in a range that takes only text of the field (see `staying`): what is struck
  // out stays on the side of each that it was on, not all of it before them
  const anchors = new Set<Inline>(removed.flatMap((t) => (isText(t) && t.run.t === 'shape' && !t.run.w && !t.run.h && back.has(t.run) ? [t.run] : [])))
  const anchor = (t: Tok) => isText(t) && anchors.has(t.run)
  // (over several paragraphs they are put back with it, as what they are)
  const over = anchors.size > 0 && stays.some((t) => t.b)
  const fresh = over ? inserted.filter((t) => !anchor(t)) : inserted
  // (what comes in stands before what stays, where that holds paragraph marks: see above)
  const leads = fresh.length > 0 && stays.some((t) => t.b)
  /** where in `next` what stays is put back */
  const at = leads ? N.length - s : p
  const struck = (t: Tok | undefined) => !!t && isText(t) && t.tc?.k !== 'del'
  const text = (t: Tok) => isText(t) && !t.obj
  // In the paragraph, the text before the edit is followed by what stays (deletions made before, and the text struck
  // out now), then by the new text, then by the text after the edit. A change goes on with the one beside it only when
  // all of it touches that one: the text struck out is of one piece (no deletion made before in it), the new text is
  // text only (a paragraph mark or an object splits it), and nothing else is between them.
  let first = -1
  let last = -1
  chars.forEach((t, i) => {
    if (!struck(t)) return
    if (first < 0) first = i
    last = i
  })
  // (a note's reference struck out with the last letter of its mark: it goes on with the letters struck out before)
  if (first >= 0 && first < last && marked(chars[first]) && !struck(chars[first + 1])) first = chars.findIndex((t, i) => i > first && struck(t))
  const piece = first >= 0 && chars.slice(first, last + 1).every(struck)
  const del: TrackMark =
    (piece ? own(first > 0 ? chars[first - 1] : left, 'del') ?? own(last < chars.length - 1 ? chars[last + 1] : inserted.length ? undefined : right, 'del') : undefined) ??
    { ...mark, k: 'del' }
  const staysIn = new Set(stays)
  const kept = removed.flatMap((t) => (staysIn.has(t) ? [{ ...t, tc: deletion(t.tc, del) }] : over && anchor(t) ? [t] : []))
  // (but for the end of a field that what comes in stands behind, a paragraph mark: what is before that is before it too)
  const lead = leads && over ? inserted.findIndex((t) => !anchor(t)) : 0
  const mark0 = kept.findIndex((t) => t.b)
  const ahead = lead ? kept.reduce((n, t, i) => (i < mark0 && anchor(t) ? i + 1 : n), 0) : 0
  const ins: TrackMark =
    (fresh.length && fresh.every(text) ? own(stays.length && !leads ? stays[stays.length - 1] : left, 'ins') ?? own(right, 'ins') : undefined) ?? { ...mark, k: 'ins' }

  // the paragraphs of `next`, the kept text put back where the removal was, the new text and paragraph marks marked. A
  // paragraph mark that is kept ends a paragraph again: the one it was the mark of, as that one was
  const out: Paragraph[] = []
  let toks: Char[] = []
  /** what follows the last mark or page break that was kept is this one, until a boundary of `next` ends it */
  let after: Paragraph | undefined
  const whole = new Set(before)
  // Whether the paragraph being put together starts behind a page break, and which, is said by the boundary before it:
  // never by the paragraph whose look it takes. (So a break stays, or stays as deleted, wherever in the removal the
  // author's own marks, which go without a trace, lie.)
  let opening = next[0].br
  const close = (look: Paragraph, end: TrackMark | undefined) => {
    // (`pb`: a page starts there, which is so behind a break: what follows the paragraph in the editor goes by it)
    const shell = look.br === opening ? look : { ...look, br: opening, pb: !!opening || (!look.br && look.pb), edited: true }
    const runs = runsOf(toks)
    // (one that is as it was is left so, not written anew. A copy of a room leaves what a change does not say anything
    // about as the file has it, and all copies must write alike)
    out.push(whole.has(shell) && shell.end === end && said(shell.runs) === said(runs) ? shell : { ...shell, runs, edited: true, ...(end || shell.end ? { end } : {}) })
    toks = []
  }
  // A paragraph mark says how its paragraph looks: a kept one ends a paragraph that looks as that one did, also behind
  // what came in (formatting is not a tracked change, so nothing else could give the look back to a reject). One the
  // author had inserted goes without a trace, and what stood before it is of the next paragraph now: with its own look if
  // something of it was there before the author's insertions, else that of the mark that follows.
  /** the first paragraph since the last mark that was kept */
  let from = B.slice(0, p).filter((t) => t.b).length
  const origOf = (q: Paragraph) => q.orig ?? (q.pid === (q.from ?? q.pid) ? [q.pid!] : [])
  /** the paragraph that says how one ending in the mark of `before[k]` looks, the marks from `from` on having gone */
  const owner = (k: number): Paragraph => {
    const ended = before[k]
    // (a part after a page break is of the paragraph of the part before it: one whose break stays, all of it inserted
    // or not, has the start of its paragraph before it)
    const first = before.slice(from, k).find((q, i) => (!added(q) || (!i && !!q.br)) && q.pid !== ended.pid)
    // (what came in may be written as that paragraph already)
    let was = first && !out.some((q) => q.pid === first.pid) ? { ...first, orig: [...origOf(first), ...origOf(ended)] } : ended
    // (whether a page starts there is said by the first: Enter at the start of a paragraph leaves the break above)
    const lead = before[from]
    if (lead && lead !== was && out[out.length - 1]?.end?.k !== 'ins' && added(lead) && !lead.br && !opening && !!lead.pb !== !!was.pb) was = { ...was, pb: lead.pb, pd: { ...was.pd, pageBreak: !!lead.pb }, edited: true }
    return was
  }
  /** the paragraph the removal ends in */
  const lastOut = B.slice(0, B.length - s).filter((t) => t.b).length
  let j = 0
  const putKept = () => {
    for (const t of kept.slice(ahead)) {
      if (isText(t)) {
        toks.push(t)
        continue
      }
      const was = owner(t.of)
      from = t.of + 1
      // (what came in stands in this one: it is the paragraph the edit has it in)
      const typed = leads && next[j].pid !== was.pid && !out.some((q) => q.pid === next[j].pid)
      // (the second half of a split does not start a page, and a reject of the mark before takes that from the first)
      const second = out[out.length - 1]?.end?.k === 'ins' ? { pb: next[j].pb, pd: { ...was.pd, pageBreak: next[j].pd?.pageBreak } } : {}
      const shell = typed ? { ...was, pid: next[j].pid, from: was.from ?? was.pid, orig: next[j].orig, ...second } : was
      close(shell, t.part ? undefined : t.tc)
      after = before[t.of + 1]
      const br = t.part ? after.br : undefined
      // (a page break that is kept as deleted is marked so)
      opening = br && br.tc !== t.tc ? { ...br, tc: t.tc } : br
    }
  }
  const closeNext = (end: TrackMark | undefined, tail = false) => {
    // (the paragraph the edit ends in, where marks before it went, has its own mark still: see above)
    const theirs = tail && lastOut > from && before[lastOut] ? owner(lastOut) : undefined
    const shell = after ?? next[j]
    close(theirs && theirs.pid !== next[j].pid && !out.some((q) => q.pid === theirs.pid) ? theirs : shell, end)
    if (tail) from = before.length
    after = undefined
    j++
    opening = next[j]?.br
  }
  let between: Char[][] | undefined
  if (anchors.size && !over) {
    between = [[]]
    for (const t of removed) {
      if (!isText(t)) continue
      if (anchors.has(t.run)) between.push([])
      else if (staysIn.has(t)) between[between.length - 1].push({ ...t, tc: deletion(t.tc, del) })
    }
  }
  let passed = 0
  N.forEach((t, i) => {
    if (between && i === p) toks.push(...between[0])
    if (ahead && i === p) toks.push(...(kept.slice(0, ahead) as Char[]))
    if (!between && i === at) putKept()
    const incoming = i >= p && i < N.length - s
    if (over && incoming && anchor(t)) return
    if (!isText(t)) closeNext(marks && incoming && !t.part ? ins : next[j].end, i >= at && !incoming)
    // (text that is deleted already is not made new)
    else toks.push(incoming && !(t.obj && theirs.has(t.run)) && t.tc?.k !== 'del' ? { ...t, tc: ins } : t)
    if (between && incoming && isText(t) && anchors.has(t.run)) toks.push(...(between[++passed] ?? []))
  })
  if (!between && at >= N.length) putKept()
  closeNext(next[j].end, true)
  // (a part after a page break is of the paragraph of the part before it, whichever that one is now)
  for (let k = 1; k < out.length; k++) {
    const q = out[k]
    if (q.br && q.pid !== out[k - 1].pid) out[k] = { ...q, pid: out[k - 1].pid, from: q.from ?? q.pid, edited: true }
  }

  // (what a paragraph of the file carries, its bookmarks, goes with it: the first of several that the edit joined has it
  // of all of them, and those that stay have their own again)
  // (but for what went to the other half of one that is cut in two)
  const given = next.filter((q) => !before.some((b) => b.pid === q.pid)).flatMap((q) => q.orig ?? [])
  const theirOwn = new Map(before.filter((b) => out.some((q) => q.pid === b.pid)).map((b) => [b.pid, carriedLess(origOf(b), given)]))
  const taken = [...theirOwn.values()].flat()
  out.forEach((q, k) => {
    const orig = carriedOnce([...(theirOwn.get(q.pid) ?? []), ...carriedLess(origOf(q), taken)])
    if (orig.join() !== origOf(q).join()) out[k] = { ...q, orig, edited: true }
  })
  // (one that went without a trace, the author's Enter at the start of a paragraph, gives it to the next that stays)
  const held = out.flatMap(origOf)
  let homeless: Carried[] = []
  let page = false
  for (const b of before) {
    const k = out.findIndex((q) => q.pid === b.pid)
    if (k < 0) {
      homeless.push(...carriedLess(origOf(b), held))
      // (a break in the text goes or stays by itself)
      page ||= !!b.pb && !b.br
      continue
    }
    if (homeless.length) out[k] = { ...out[k], orig: carriedOnce([...homeless, ...origOf(out[k])]), edited: true }
    // (and the page break before it, where that one gave it up as the two were parted)
    if (page && !out[k].pb && out[k].pd?.pageBreak === false) out[k] = { ...out[k], pb: true, pd: { ...out[k].pd, pageBreak: true }, edited: true }
    homeless = []
    page = false
  }

  for (let k = 1; k < out.length; k++) if (out[k].br && out[k].orig?.join() !== out[k - 1].orig?.join()) out[k] = { ...out[k], orig: out[k - 1].orig, edited: true }

  // the caret: after the kept text when it was past the removal (typing over a selection, Delete), else where it was
  // (a note's reference and its mark are one place: Delete before the two, or in the mark, is at the start as well)
  const fwd =
    !!selBefore &&
    selBefore.a.pa === selBefore.f.pa &&
    selBefore.a.o === selBefore.f.o &&
    (ga === p || (ga !== undefined && ga < B.length - s && (marked(B[p]) || (ga === p - 1 && marked(B[ga])))))
  const lens = out.map((q) => plen(q.runs as RRun[]))
  const marksIn = (end: number) => (over ? N.slice(p, Math.min(end, N.length - s)).filter(anchor).length : 0)
  const move = (pos: Sel['a']) => {
    const n = globalOf(next, pa0, pos.pa, pos.o)
    if (n === undefined) return pos
    // (without the marks that are counted among what is kept)
    const g = n - marksIn(n)
    return localOf(lens, pa0, (leads ? g > at - marksIn(at) : g > p || (g === p && fwd)) ? g + kept.length : ahead && n > p ? g + ahead : g)
  }
  // What was the author's own insertion really goes; the letters that stay are still those letters, though the texts
  // alone may tell another difference. Say where each went and where the new text came.
  let cuts: [number, number, number][] | undefined
  if (!anchors.size && removed.some((t) => !staysIn.has(t) && t.tc?.k === 'ins')) {
    cuts = []
    if (leads) cuts.push([p, 0, inserted.length])
    removed.forEach((t, i) => {
      if (staysIn.has(t)) return
      const last = cuts![cuts!.length - 1]
      if (last && last[0] + last[1] === p + i) last[1]++
      else cuts!.push([p + i, 1, 0])
    })
    if (!leads && inserted.length) {
      const end = p + removed.length
      const last = cuts[cuts.length - 1]
      if (last && last[0] + last[1] === end) last[2] += inserted.length
      else cuts.push([end, 0, inserted.length])
    }
  }
  // (with something before the edit in its paragraph: of a selection from the start on, nothing of that is left)
  const had = new Set(removed.map((t) => t.tc))
  const marksGone = new Set(kept.flatMap((t) => (t.b && !t.part && t.tc && !had.has(t.tc) ? [t.tc] : [])))
  const joins = marksGone.size && left ? { like: before[B.slice(0, p).filter((t) => t.b).length], marks: marksGone, cut: inserted.some((t) => t.b) } : undefined
  return { next: out, sel: { a: move(sel.a), f: move(sel.f) }, ...(cuts ? { cuts } : {}), ...(joins ? { joins } : {}) }
}

/** the paragraph marks an edit deleted as tracked changes, and the paragraph that what is after them is joined to */
export interface Joins {
  like: Paragraph
  marks: ReadonlySet<TrackMark>
  /** a paragraph mark came in: if a page starts at `like`, what is after is not its beginning */
  cut?: boolean
}

const lookOf = ({ sid, ps, lst, ilvl, marker, markSz, markFont, code }: Omit<PriorLook, 'from' | 'pd' | 'author'>) => ({ sid, ps, lst, ilvl, marker, markSz, markFont, code })
export const startsPage = (p: { pb?: boolean; br?: unknown }) => !!p.pb && !p.br
/** a list, and the level in it, are no part of `ps` */
export const lookSaid = (p: Pick<Paragraph, 'sid' | 'ps' | 'lst' | 'ilvl' | 'marker' | 'pd'>) => stable([p.sid, { ...p.ps, pageBreakBefore: undefined }, p.pd?.list ?? p.lst ?? 'none', p.pd?.ilvl ?? p.ilvl ?? 0, p.pd?.restart?.id, p.marker?.list])
/** how a tracked change of its look found the paragraph; one of the file is only that of a join where `asJoined` finds it so */
const priorOf = (p: Paragraph) => p.pd?.was ?? p.past
/** whether `b` was one with `a`, the paragraph before it, when a tracked join gave that its look: an Enter cut it in two since */
function sameWas(a: Paragraph, b: Paragraph): boolean {
  const [x, y] = [priorOf(a), priorOf(b)]
  if (!x || !y) return false
  // (in a file read again the two are two paragraphs, each with what it was)
  return stable(x) === stable(y) || (!!x.pd?.old && !!y.pd?.old && a.end?.k === 'ins' && stable({ ...x, from: 0 }) === stable({ ...y, from: 0 }))
}

/**
 * `paras` with what the file says of the look before a tracked join said as an edit here does. Such a change is the
 * author's of the deleted mark before the paragraph, and of its time: any other is a format somebody gave it. `found`: those
 */
function asJoined(paras: Paragraph[], found = new Set<PriorLook>()): { paras: Paragraph[]; found: Set<PriorLook> } {
  const before = (i: number): Paragraph | undefined => (paras[i - 1] && paras[i - 1].pid === paras[i].pid ? before(i - 1) : paras[i - 1])
  paras.forEach((q, i) => {
    const p = q.past && q.pd?.was === undefined ? before(i) : undefined
    if (p && ((p.end?.k === 'del' && p.end.author === q.past!.author && p.end.date === q.past!.date) || (p.past && found.has(p.past) && sameWas(p, q)))) found.add(q.past!)
  })
  return { paras: paras.map((q) => (q.past && q.pd?.was === undefined && found.has(q.past) ? { ...q, pd: withPrior(q.pd, q.past) } : q)), found }
}

/** `q` with the look of `like`, as a tracked change that goes with the deleted mark `tc` before it; `page`: that one starts a page */
function likeFirst(q: Paragraph, like: Paragraph, page: boolean, tc: Pick<TrackMark, 'author' | 'date' | 'utc'>): Paragraph {
  const { author, date, utc } = tc
  const now: PriorLook = q.pd?.was ?? { ...lookOf(q), from: q.from ?? q.pid!, pd: q.pd, pb: startsPage(q), author }
  if (lookSaid(like) === lookSaid(now) && page === !!now.pb) return q.pd?.was ? asBefore(q) : q
  const was: PriorLook = { ...now, author, date, utc }
  let pd = withPrior(markedAs(like.pd, q.pd?.mark), was)
  if (!page && startsPage(like)) pd = { ...pd, pageBreak: false }
  return { ...q, ...lookOf(like), from: like.from ?? like.pid, pd, past: undefined, orig: q.orig ?? (q.pid === (q.from ?? q.pid) ? [q.pid!] : []), ...(q.br ? {} : { pb: page }), edited: true }
}

/**
 * `q`, which goes on `before`, a paragraph whose mark is deleted, with a page starting at it or none, as a change that
 * goes with that mark. (Of one with nothing left it does not get a page start, as it got nothing else: see `trackEdit`.)
 */
export const startsAs = (q: Paragraph, before: Paragraph, page: boolean): Paragraph =>
  page === startsPage(q) || !before.end || (page && !priorOf(q) && before.runs.every((r) => r.tc?.k === 'del')) ? q : likeFirst(q, { ...q, pb: page, pd: { ...q.pd, pageBreak: page } }, page, before.end)

/** `q` as it looked before the paragraph mark before it was deleted */
function asBefore(q: Paragraph): Paragraph {
  const was = q.pd!.was!
  const { from, pd, pb } = was
  return { ...q, ...lookOf(was), from, pd: markedAs(pd, q.pd?.mark), past: undefined, ...(q.br ? {} : { pb }), edited: true }
}

/** `q` with the look a tracked join gave it for its own */
function asAccepted(q: Paragraph): Paragraph {
  const was = q.pd!.was!
  // (written from the paragraph of the file that says so)
  const said = !!was.pd?.old && was.from === (q.from ?? q.pid)
  return { ...q, pd: withPrior(q.pd, said ? null : undefined), past: undefined, edited: true }
}

/**
 * What is after the marks of `joins` in `paras` looks as the paragraph it is joined to: so Word shows it, and an accept
 * keeps it. (In a file the look of a paragraph is on its mark, and accepting leaves the last one: with that as it was, a
 * line added to a heading would make it plain text.) How it looked is kept for a reject (`ParaDirty.was`). `first`: a
 * page starts at `like`.
 */
export function joinedLooks(all: Paragraph[], { like, marks, cut }: Joins, first: boolean): Paragraph[] {
  const page = first && !cut
  const { paras } = asJoined(all)
  const out: Paragraph[] = []
  /** whether what comes next is joined to `like`, by the mark (or by those from it on) */
  let on: TrackMark | undefined
  paras.forEach((q, i) => {
    const before = paras[i - 1]
    if (before && before.pid !== q.pid) {
      const tc = before.end?.k === 'del' ? before.end : undefined
      // (cut in two since by an Enter: the other half goes with the first)
      if (!tc) on = on && sameWas(before, q) ? on : undefined
      else if (on || marks.has(tc)) on = tc
    }
    out.push(on && !q.ro && !like.ro ? likeFirst(q, like, page, on) : all[i])
  })
  return out
}

/** whether `next` goes on with what the last of `paras` is joined to (see `joinedLooks`) */
export const goesOn = (last: Paragraph, next: Paragraph) => last.pid === next.pid || last.end?.k === 'del' || sameWas(last, next)

/**
 * The looks of tracked joins in `next`, what a review (`accept`: or a reject) made of `was`, once the mark before is
 * decided: kept, or as it was before.
 */
export function settledLooks(was: Paragraph[], next: Paragraph[], accept: boolean): Paragraph[] {
  if (!next.some(priorOf)) return next
  const joined = (list: Paragraph[], i: number): boolean => {
    let k = i
    while (k > 0 && list[k - 1].pid === list[i].pid) k--
    const [p, q] = [list[k - 1], list[k]]
    return !!p && (p.end?.k === 'del' || (sameWas(p, q) && joined(list, k - 1)))
  }
  const { paras: before, found } = asJoined(was)
  const { paras: now } = asJoined(next, found)
  /** the paragraphs a mark was before that is there no more */
  const freed = new Set(accept ? [] : now.flatMap((q, i) => (!joined(now, i) && before.some((b, k) => b.pid === q.pid && joined(before, k)) ? [q.pid] : [])))
  /** the look what comes next is joined to now, where that is another one than before */
  let head: { like: Paragraph; page: boolean } | undefined
  const out: Paragraph[] = []
  now.forEach((q, i) => {
    let p = q
    if (!joined(now, i)) {
      if (q.pd?.was) p = accept ? asAccepted(q) : asBefore(q)
      if (now[i - 1]?.pid !== q.pid) head = freed.has(q.pid) ? { like: p, page: startsPage(p) } : undefined
    } else if (q.pd?.was) {
      if (head) p = likeFirst(q, head.like, head.page, q.pd.was)
      // (one change with the mark before it, and told so by whose it is and when it was made)
      const tc = out[i - 1].pid === q.pid ? out[i - 1].pd?.was : out[i - 1].end?.k === 'del' ? out[i - 1].end : undefined
      const w = p.pd?.was
      if (tc && w && (w.author !== tc.author || w.date !== tc.date)) p = { ...p, pd: withPrior(p.pd, { ...w, author: tc.author, date: tc.date, utc: tc.utc }), edited: true }
    }
    out.push(p)
  })
  // (one this says nothing of is left as it was)
  return next.map((q, i) => (out[i] === now[i] ? q : out[i]))
}

/**
 * What reviewing makes of a mark: null, what has it goes; the mark itself, it is left as it is; else what has it stays
 * with this mark (none: the change is settled)
 */
export type Verdict = (tc: TrackMark) => TrackMark | undefined | null

/** accepted (inserted text stays, deleted text goes) or rejected (the other way round) */
export const verdictOf = (accept: boolean): Verdict => (tc) => (goesWith(tc, accept) ? null : undefined)

/**
 * The verdict of a move's review on a mark of one of the moves `in`: what it says of the move, and nothing about
 * another change the text also is in (someone's insertion that was moved stays inserted; a deletion in moved text
 * stays deleted). Marks of no such move are left as they are.
 */
export const moveVerdict = (accept: boolean, moveOf: (tc: TrackMark) => string | undefined, moves: ReadonlySet<string>): Verdict => (tc) => {
  const own = tc.mv ? moveOf(tc) : undefined
  if (own !== undefined && moves.has(own)) return goesWith({ ...tc, ins: undefined }, accept) ? null : tc.k === 'del' ? tc.ins : undefined
  const around = tc.ins?.mv ? moveOf(tc.ins) : undefined
  if (around === undefined || !moves.has(around)) return tc
  if (!accept) return null
  const { ins: _, ...left } = tc
  return left
}

/** `p` with the marks the verdict leaves as they are taken out: what of it is being reviewed */
export function reviewed(p: Paragraph, verdict: Verdict): Paragraph {
  const open = (tc: TrackMark | undefined) => (tc && verdict(tc) !== tc ? tc : undefined)
  return {
    ...p,
    end: open(p.end),
    ...(p.br ? { br: { ...p.br, tc: open(p.br.tc) } } : {}),
    runs: p.runs.map((r) => ({ ...r, tc: open(r.tc), ...(r.t === 'field' ? { other: open(r.other) } : {}) }) as Inline),
  }
}

/** runs [a, b) with their changes reviewed */
export function resolveRuns(runs: Inline[], a: number, b: number, accept: boolean, verdict: Verdict = verdictOf(accept)): Inline[] {
  const [l, rest] = splitRuns(runs as RRun[], a)
  const [mid, r] = splitRuns(rest, b - a)
  const kept = (mid as Inline[]).flatMap((x) => {
    // (the changes of a field's other runs go with it: it is written anew, see `Inline.other`)
    const { tc, other, sides, ...plain } = x as Inline & { other?: TrackMark; sides?: [string, string] }
    if (!tc && !other) return [x]
    const left = tc && verdict(tc)
    if (left === null) return []
    // (a field whose other runs are not reviewed keeps what it says of them)
    const keeps = !!other && verdict(other) === other
    if (left === tc && (keeps || !other)) return [x]
    // (and what is left of its result is what that side had)
    return [{ ...plain, ...(left ? { tc: left } : {}), ...(keeps ? { other, sides } : sides ? { result: sides[accept ? 0 : 1] } : {}) } as Inline]
  })
  return normalize([...l, ...kept, ...r] as RRun[]) as Inline[]
}

/**
 * `runs` with what is inside `ranges` (in order, by where they begin) reviewed, each by the verdict `by` has for it, in
 * one pass however many there are. `hit` is told of each range that has something to review, and of the runs with it.
 */
export function resolveRanges<R extends { a: number; b: number }>(runs: Inline[], ranges: readonly R[], accept: boolean, by: (range: R) => Verdict, hit: (range: R, found: Inline[]) => void): Inline[] {
  let i = 0
  let at = 0
  /** what is left of run `i`, which a range ends in */
  let rest: Inline | undefined
  const upTo = (to: number): Inline[] => {
    const got: Inline[] = []
    while (i < runs.length && at < to) {
      const r = rest ?? runs[i]
      const n = rlen(r as RRun)
      if (at + n > to) {
        const [[a], [b]] = splitRuns([r as RRun], to - at)
        got.push(a as Inline)
        rest = b as Inline
        at = to
      } else {
        got.push(r)
        rest = undefined
        at += n
        i++
      }
    }
    return got
  }
  const out: Inline[] = []
  let any = false
  for (const range of ranges) {
    for (const r of upTo(range.a)) out.push(r)
    const mid = upTo(range.b)
    const verdict = by(range)
    const found = mid.filter((x) => (x.tc && verdict(x.tc) !== x.tc) || (x.t === 'field' && x.other && verdict(x.other) !== x.other))
    if (found.length) hit(range, found)
    any ||= found.length > 0
    for (const r of found.length ? resolveRuns(mid, 0, plen(mid as RRun[]), accept, verdict) : mid) out.push(r)
  }
  if (!any) return runs
  for (const r of upTo(Infinity)) out.push(r)
  return normalize(out as RRun[]) as Inline[]
}

/**
 * The page breaks between `paras` (parts of one paragraph, one after the other) accepted or rejected: one that goes
 * joins the parts beside it, one that stays loses its mark.
 */
export function resolveBreaks(
  paras: Paragraph[],
  accept: boolean,
  chosen: (p: Paragraph) => boolean = () => true,
  verdict: (tc: TrackMark, p: Paragraph) => TrackMark | undefined | null = verdictOf(accept),
): Paragraph[] {
  const out: Paragraph[] = []
  for (const p of paras) {
    const tc = p.br?.tc
    const last = out[out.length - 1]
    if (!tc || !last || last.pid !== p.pid || !chosen(p)) out.push(p)
    else {
      const left = verdict(tc, p)
      if (left === tc) out.push(p)
      else if (left === null) out[out.length - 1] = { ...last, runs: normalize([...last.runs, ...p.runs] as RRun[]) as Inline[], edited: true, ...(p.end || last.end ? { end: p.end } : {}) }
      else {
        const { tc: _tc, ...br } = p.br!
        out.push({ ...p, br: left ? { ...br, tc: left } : br, edited: true })
      }
    }
  }
  return out
}

/**
 * [start, end) of the places in `runs` that read `q` without the text marked as deleted, at most `max` of them. One may
 * go across such text, which is then inside its range.
 */
export function findLive(runs: Inline[], q: string, max: number, search: (text: string, q: string, max: number) => [number, number][] = findAll): [number, number][] {
  const live = runs.filter((r) => r.tc?.k !== 'del')
  const found = search(runsText(live as RRun[]), q, max)
  if (live.length === runs.length || !found.length) return found
  /** where the pieces of that text start in it, and in the paragraph */
  const pieces: [number, number][] = []
  let [n, o] = [0, 0]
  for (const r of runs) {
    if (r.tc?.k !== 'del') {
      pieces.push([n, o])
      n += rlen(r as RRun)
    }
    o += rlen(r as RRun)
  }
  // (asked for from left to right)
  let k = 0
  const at = (i: number) => {
    while (k + 1 < pieces.length && pieces[k + 1][0] <= i) k++
    return pieces[k][1] + i - pieces[k][0]
  }
  return found.map(([a, b]) => [at(a), at(b - 1) + 1])
}

/** whether nothing of a paragraph, or of a part of one, was there before what was inserted */
export const added = (p: Paragraph) => p.runs.every((r) => r.tc?.k === 'ins') && (!p.br || p.br.tc?.k === 'ins')

/**
 * Whether the look stays that of `b`, a paragraph the one before it is joined to because the mark between them goes in a
 * review. In a file a paragraph looks as its mark says, and `b` has its own still: a heading joined to plain text is
 * plain text, plain text joined to a heading is a heading, as in Word. (Not so where nothing of `b` was there before
 * what is rejected: Enter at the end of a heading, and a paste, give the line they make a look that is no tracked change.
 * The text before it is then as it was.)
 */
export const looksOn = (b: Paragraph, accept: boolean) => accept || !added(b)

/**
 * The changes of the paragraph marks of paragraphs of one container accepted or rejected, those `chosen` (`paras` holds
 * every part of each of its paragraphs). Where a mark goes, its paragraph joins the one after it (`join`), which keeps
 * its look (`looks`). (But a page starts there where one did at either, when an inserted mark is rejected: Enter in
 * a paragraph leaves the break on the line it made.)
 * Where a mark stays, it loses the change. A mark with no paragraph after it here (a table, the end) stays, unless nothing
 * is left before it and it `mayGo`: its paragraph goes then. ('rest': not where that is the first of them.)
 * `gone`: with nothing of the paragraph left, it was all put in before the one after it, which was there.
 */
export function resolveMarks(
  paras: Paragraph[],
  chosen: (i: number) => boolean,
  accept: boolean,
  join: (a: Paragraph, b: Paragraph, runs: Inline[]) => Paragraph,
  mayGo: boolean | 'rest' = false,
  verdict: (tc: TrackMark, i: number) => TrackMark | undefined | null = verdictOf(accept),
  looks = looksOn,
  gone?: (i: number, next: Paragraph) => boolean,
): Paragraph[] {
  if (paras.some(priorOf)) ({ paras } = asJoined(paras))
  const out: Paragraph[] = []
  /** the parts before a page break of a paragraph whose other parts are now of another one (`page`: which starts a page) */
  const moved = new Map<number, { of: Paragraph; page: boolean }>()
  for (let i = paras.length - 1; i >= 0; i--) {
    let p = paras[i]
    const to = p.pid === undefined ? undefined : moved.get(p.pid)
    if (to) {
      const { pid, from, sid, ps, pd, orig } = to.of
      p = { ...p, pid, from: from ?? pid, orig, sid, ps, pd, edited: true }
      // (what says that a page starts at a paragraph is said of its first part)
      if (!p.br && (p.pb || to.page)) p = { ...p, pb: true, pd: { ...pd, pageBreak: true } }
    }
    // (the parts of one paragraph say the same)
    else if (out.length && p.pid === out[0].pid && p.orig?.join() !== out[0].orig?.join()) p = { ...p, orig: out[0].orig, edited: true }
    const left = p.end && chosen(i) ? verdict(p.end, i) : undefined
    if (!p.end || !chosen(i) || left === p.end) {
      out.unshift(p)
      continue
    }
    const b = out[0]
    // (a bookmark goes with the text it was around, as in Word. One in an inserted paragraph may be around what stays)
    if (!b && (mayGo === 'rest' ? i : mayGo) && left === null && !p.br && !p.runs.length && (accept || (!p.holds && !p.bm?.length))) continue
    if (!b || left !== null) {
      out.unshift({ ...p, end: left ?? undefined, edited: true })
      continue
    }
    const joined = join(p, b, normalize([...p.runs, ...b.runs] as RRun[]) as Inline[])
    // (over the edge of a content control the paragraph stands where `p` did, which of one made here only its template says)
    const placed = p.cc !== b.cc && p.from !== undefined && p.from !== p.pid
    if (placed || !out.some((q) => q.pid === b.pid && (looks(q, accept) || (!p.runs.length && gone?.(i, b))))) out[0] = joined
    else {
      const page = !!b.pb && !b.br
      // (it has the id of the first, as `join` gives it, unless nothing of that is left: others may be typing there, and
      // over the edge of a content control it stands where that one did)
      const id = joined.pid === p.pid && p.runs.length ? { pid: p.pid, from: b.from ?? b.pid, cc: p.cc } : {}
      out[0] = { ...b, ...id, runs: joined.runs, orig: joined.orig, br: p.br, ...(p.br ? { pb: p.pb } : {}), edited: true }
      if (!accept && !p.br && p.pb && !b.pb) out[0] = { ...out[0], pb: true, pd: { ...out[0].pd, pageBreak: true } }
      if (p.pid !== undefined && p.pid !== b.pid) moved.set(p.pid, { of: out[0], page })
    }
    // (cut in two by an Enter, and the first half joined to what is before it since: it is that again, all of it)
    if (!accept && p.pd?.was && !out[0].pd?.was) {
      const { was } = p.pd
      if (was.pb && !startsPage(out[0])) out[0] = { ...out[0], pb: true, pd: { ...out[0].pd, pageBreak: true } }
      else if (!was.pb && !startsPage(b) && startsPage(out[0])) out[0] = { ...out[0], pb: false, pd: { ...out[0].pd, pageBreak: false } }
      out[0] = likeFirst(out[0], p, startsPage(p), was)
    }
    const pid = out[0].pid
    for (let k = 1; k < out.length && out[k].pid === b.pid; k++) out[k] = { ...out[k], pid, from: out[0].from ?? pid, orig: out[0].orig, edited: true }
  }
  return out
}

export const hasChanges = (p: Paragraph) => !!p.br?.tc || !!p.end || p.runs.some((r) => !!markOf(r))

/** the change a run is shown to have: its own, else that of a field's other runs */
const markOf = (r: Inline): TrackMark | undefined => r.tc ?? (r.t === 'field' ? r.other : undefined)

/**
 * [start, end) of each run of tracked change in a paragraph. `brk`: the page break before this part of it, a change of
 * its own at the start (no characters: the caret stands on it). `mark`: the paragraph mark, after the last character.
 */
export function changeSpans(p: Paragraph): { a: number; b: number; tc: TrackMark; brk?: true; mark?: true }[] {
  const out: { a: number; b: number; tc: TrackMark; brk?: true; mark?: true }[] = p.br?.tc ? [{ a: 0, b: 0, tc: p.br.tc, brk: true }] : []
  let o = 0
  for (const r of p.runs) {
    const n = r.t === 'text' ? r.text.length : 1
    const tc = markOf(r)
    if (tc) {
      const last = out[out.length - 1]
      if (last && !last.brk && last.b === o && last.tc.k === tc.k && last.tc.author === tc.author) last.b = o + n
      else out.push({ a: o, b: o + n, tc })
    }
    o += n
  }
  if (p.end) out.push({ a: o, b: o, tc: p.end, mark: true })
  return out
}
