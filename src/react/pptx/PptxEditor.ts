import { cssFont } from '../../core/fonts'
import { isPartOfPara } from '../../core/html'
import { isMark, listCounter } from '../../core/pptx/numbering'
import { fontParts, inOneFont } from '../../core/pptx/scripts'
import type { TextSize } from '../../core/pptx/fit'
import { acrossOf } from '../../core/pptx/direction'
import { FIT_STEPS, firstFit, frameOfText, heightFor, lineShift, markLook, scalePara, spaceAbove, type Framed } from '../../core/pptx/textframe'
import type { Gradient, ParaSet, PParaSpec, PRunSet, RunLook, SlideModel, TextBody, TPara, TRun } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { safeHref, typedHref } from '../../core/url'
import { Behind } from '../common/behind'
import { getSel, holdsParas, lookTyped, opDelete, opInsertRuns, ordered, RichInput, typedOver, type ReplaceOpts, type RichHost, type RichPara } from '../edit/input'
import { stepSize } from '../edit/format-values'
import { symbolShown, symbolTyped } from '../../core/symbol'
import { clipHtml, clipRead, type ClipPara, type ClipRun } from './clipboard'
import { caseText, nextCase, recase, wordAt, type LetterCase } from '../edit/letter-case'
import { Repeat } from '../edit/repeat'
import { collapsed, formatted, linkOf as linked, mapRange, normalize, plen, rlen, runAt, sliceRuns, splitRuns, textDiffs, type RRun, type Sel } from '../edit/rich'

/** clipboard type of what was copied, for pasting into the same text (see `copy`) */
const CLIP = 'application/x-office-engine-slide-text'

type RunStyle = Omit<TRun, 'text' | 'br' | 'fld' | 'src' | 'href' | 'rp'>
/** a format given to text: how it looks here (sizes as drawn), and what is written (as the file counts them) */
interface Patch {
  s: Partial<RunStyle>
  d: PRunSet
}
/** nothing set: what takes the place of all that was set on a run before its formatting was cleared */
const UNSET: PRunSet = { b: undefined, i: undefined, u: undefined, strike: undefined, sz: undefined, color: undefined, font: undefined, hl: undefined, baseline: undefined }
/**
 * A run with how its characters were read back (`view.read`), the style and the settings it had then (`of`, `set`) and
 * the level its paragraph was read at: for drawing, and for the size the toolbar says.
 */
type ERun = RRun & { view?: { of: RunStyle; set: RRun['d']; read: RunStyle; lvl: number } }

export interface EPara {
  runs: RRun[]
  base: TPara
  algn: TPara['algn']
  algnSet?: boolean
  /** paragraph changes made here (written back) */
  pp?: { lvl?: number; bullet?: 'none' | 'bullet' | 'number'; mark?: string; auto?: TPara['auto']; lnPct?: number }
  /**
   * The paragraph as the slide was read after it was written, and the `pp` that was written. Only the drawing reads it
   * (`toTPara`): what the keys do and what is written go by `base`, `pp` and the runs' `s`, as before any write.
   */
  look?: { para: TPara; pp?: EPara['pp'] }
  k?: number
  caret?: RRun
  /** counts up when the paragraph is to be drawn anew (see `ReplaceOpts.remount`) */
  ver?: number
}

interface Entry {
  before: EPara[]
  after: EPara[]
  selBefore: Sel
  selAfter: Sel
  /** `selBefore` was that of a select-all */
  whole?: boolean
  label: string
  t: number
}

export interface PptxFormat {
  b: boolean
  i: boolean
  u: boolean
  strike: boolean
  sz?: number
  color?: string
  font?: string
  algn?: string
  hl?: string
  baseline?: number
  bullet?: 'none' | 'bullet' | 'number'
  lvl: number
  lnPct?: number
  /** the address of the link the selection starts in; '' for one to a slide */
  link?: string
}

/** the commands of the toolbar on text: the box being edited has them, and so does a selection of whole shapes */
export type TextCommands = Pick<PptxEditor, 'toggle' | 'setFont' | 'setSize' | 'stepSize' | 'setColor' | 'setHighlight' | 'toggleBaseline' | 'setAlign' | 'setLineSpacing' | 'toggleBullet' | 'setList' | 'indentLevel' | 'clearFormat'>

/** what a command of the text says (see `shapeText`) */
export interface TextOp {
  set?: PRunSet
  step?: 1 | -1
  para?: ParaSet
  /** change of case: of the text being edited only, whole shapes have none */
  letters?: LetterCase
}

/** where a command is done again (see repeat.ts): the text being edited, else that of the shapes selected */
export interface PptxNow {
  words(op: TextOp): void
}

const TEXT_COMMANDS = ['toggle', 'setFont', 'setSize', 'stepSize', 'setColor', 'setHighlight', 'toggleBaseline', 'setAlign', 'setLineSpacing', 'toggleBullet', 'setList', 'indentLevel', 'clearFormat'] as const

type Marks = Pick<PptxFormat, 'b' | 'i' | 'u' | 'strike' | 'baseline'>

/**
 * The marks that all of these texts have: the buttons shown pressed, and what the next press takes off (text that has a
 * mark in part gets it whole, as in PowerPoint). Undefined: there is no text.
 */
function sharedMarks(texts: Iterable<Partial<Marks>>): Marks | undefined {
  let all: Marks | undefined
  const both = (a: number | undefined, b: number | undefined) => (Math.sign(a ?? 0) === Math.sign(b ?? 0) ? a : undefined)
  // (read for each selection, a long one too: it ends where nothing is shared)
  for (const m of texts) {
    all = {
      b: !!m.b && all?.b !== false,
      i: !!m.i && all?.i !== false,
      u: !!m.u && all?.u !== false,
      strike: !!m.strike && all?.strike !== false,
      baseline: all ? both(all.baseline, m.baseline) : m.baseline,
    }
    if (!all.b && !all.i && !all.u && !all.strike && !all.baseline) return all
  }
  return all
}

/** the runs of these texts that show letters: not a line break, an equation (it takes no format), or a prompt */
function* lettersOf(bodies: TextBody[]): Generator<TRun> {
  for (const body of bodies) if (!body.empty) for (const p of body.paras) for (const r of p.runs) if (r.text && !r.br && !r.math) yield r
}

/**
 * What the toolbar says of the texts of selected shapes (one at least), which are not being edited: that of the start of
 * the first, and of the marks those that all of the text has
 */
export function formatOf(bodies: TextBody[]): PptxFormat {
  const [body] = bodies
  const p = body.paras.find((x) => x.runs.some((r) => r.text && !r.br)) ?? body.paras[0]
  const r = p?.runs.find((x) => x.text && !x.br) ?? p?.end ?? p?.plain
  const sz = r?.sz ?? p?.endSz
  return {
    b: !!r?.b,
    i: !!r?.i,
    u: !!r?.u,
    strike: !!r?.strike,
    sz: sz ? fileSize(sz / (body.fontScale ?? 1)) : undefined,
    color: r?.color,
    font: r?.font,
    algn: p?.algn,
    hl: r?.hl,
    baseline: r?.baseline,
    bullet: p?.buKind ?? 'none',
    lvl: p?.lvl ?? 0,
    lnPct: p?.lnPct,
    // (no text at all, a new table: what is typed there)
    ...(sharedMarks(lettersOf(bodies)) ?? sharedMarks(bodies.flatMap((x) => x.paras.map((q) => q.end ?? q.plain ?? {})))),
  }
}

/** the commands on all the text of whole shapes: `run` writes what a command says of each, `st` is what they go by */
export function shapeText(st: PptxFormat, run: (op: TextOp) => void): TextCommands {
  const set = (s: PRunSet) => run({ set: s })
  const list = (bullet: 'none' | 'bullet' | 'number') => run({ para: { bullet } })
  return {
    toggle: (key) => set({ [key]: !st[key] }),
    setFont: (font) => set({ font }),
    setSize: (sz) => set({ sz }),
    stepSize: (step) => run({ step }),
    setColor: (color) => set({ color }),
    setHighlight: (hl) => set({ hl }),
    toggleBaseline: (kind) => {
      const cur = st.baseline ?? 0
      set({ baseline: (kind === 'sup' ? (cur > 0 ? 0 : 30) : cur < 0 ? 0 : -25) || null })
    },
    setAlign: (algn) => run({ para: { algn } }),
    setLineSpacing: (lnPct) => run({ para: { lnPct } }),
    toggleBullet: (kind) => list(st.bullet === kind ? 'none' : kind),
    setList: (kind) => list(kind ?? 'none'),
    indentLevel: (lvlBy) => run({ para: { lvlBy } }),
    clearFormat: () => set({ clear: true }),
  }
}

/** the gradients of the texts being edited, each once: only runs that hold the same object are joined (`sameRecord`) */
const grads = new Map<string, Gradient>()

/** the one object for all gradients that say what `g` says */
function oneGrad(g: Gradient | undefined): Gradient | undefined {
  if (!g) return undefined
  const key = JSON.stringify(g)
  const had = grads.get(key)
  if (had) return had
  if (grads.size >= 200) grads.clear()
  grads.set(key, g)
  return g
}

const styleOf = (r: RunLook | TRun): RunStyle => ({ ...(r.lang ? { lang: r.lang } : {}), sz: r.sz, b: r.b, i: r.i, u: r.u, strike: r.strike, color: r.color, font: r.font, fontEa: r.fontEa, fontCs: r.fontCs, baseline: r.baseline, caps: r.caps, smallCaps: r.smallCaps, uStyle: r.uStyle, spc: r.spc, sym: r.sym, symText: r.symText, math: 'math' in r ? r.math : undefined, hl: r.hl, line: r.line?.grad ? { ...r.line, grad: oneGrad(r.line.grad) } : r.line, hollow: r.hollow, grad: oneGrad(r.grad), uColor: r.uColor })

/** what of the text is on the clipboard under `CLIP` */
interface Copied {
  of: string
  paras: EPara[]
  /** the copy starts at the start of its first paragraph, and ends at the end of its last */
  from: boolean
  to: boolean
}

/** what takes a format: text, and a field. An equation stays as it is */
const formats = (r: RRun) => r.t === 'text' || (r.t === 'fld' && !(r.s as RunStyle | undefined)?.math)

/**
 * What a paragraph that loses all its text remembers of it, for what is typed there next and for the mark at its end:
 * the look of the first run that had one, and where that is from
 */
function markOf(runs: RRun[]): RRun | undefined {
  const r = runs.find(formats)
  return r && { ...r, t: 'text', text: '' }
}

/** what the link of a run is to the editor (`lk`): text typed after it is not in it. The run of the file keeps the link itself */
const linkOf = (r: TRun): { lk?: string } => {
  const to = r.show ?? r.jump ?? r.href
  return to === undefined ? {} : { lk: `${r.show ? 'show' : r.jump !== undefined ? 'slide' : 'url'}:${to}` }
}

/** the link of each run. A line break and an equation have none in the file: between two runs of one link they are in that link */
function linksOf(runs: TRun[]): { lk?: string }[] {
  const out = runs.map(linkOf)
  let from = -1
  runs.forEach((r, i) => {
    if (r.br || (r.fld && out[i].lk === undefined)) return
    if (from >= 0 && out[from].lk !== undefined && out[from].lk === out[i].lk) for (let k = from + 1; k < i; k++) out[k] = out[i]
    from = i
  })
  return out
}

/** the address of a run's link; '' for a link to a slide, undefined for none */
const linkHref = (r: RRun | undefined) => (r?.lk === undefined ? undefined : r.lk.startsWith('url:') ? r.lk.slice(4) : '')

/** the runs of the link at place `o` of a paragraph (at either end of it too) */
function spanAt(runs: RRun[], o: number): number[] | undefined {
  let pos = 0
  let at = -1
  for (let i = 0; i < runs.length && at < 0; i++) {
    const end = pos + rlen(runs[i])
    if (runs[i].lk !== undefined && pos <= o && o <= end) at = i
    pos = end
  }
  if (at < 0) return undefined
  const same = (i: number) => runs[i]?.lk === runs[at].lk
  let [i, j] = [at, at]
  while (same(i - 1)) i--
  while (same(j + 1)) j++
  return Array.from({ length: j - i + 1 }, (_, k) => i + k)
}

function toEdit(p: TPara): EPara {
  const links = linksOf(p.runs)
  // (`rp`: runs that differ in the file, in anything, are not joined: a joined run is written as its first)
  const runs: RRun[] = p.runs.map((r, i) =>
    r.fld ? { t: 'fld', text: r.text, s: styleOf(r), src: r.src, ...links[i] } : { t: 'text', text: r.br ? '\n' : r.text, s: styleOf(r), src: r.src, ...(r.rp ? { rp: r.rp } : {}), ...links[i] },
  )
  return { runs: normalize(runs), base: p, algn: p.algn, k: p.k }
}

const bulletOf = (p: EPara) => p.pp?.bullet ?? p.base.buKind ?? 'none'
/** the changes of a paragraph with another list */
function listPp({ pp }: EPara, list: Pick<NonNullable<EPara['pp']>, 'bullet' | 'mark' | 'auto'>): EPara['pp'] {
  const { mark: _mark, auto: _auto, ...rest } = pp ?? {}
  return { ...rest, ...list }
}
const lvlOf = (p: EPara) => p.pp?.lvl ?? p.base.lvl ?? 0

const sameAuto = (a: TPara['auto'], b: TPara['auto']) => a?.type === b?.type && a?.startAt === b?.startAt
/** whether both say the same of the list a paragraph is in */
const sameList = (a: EPara['pp'], b: EPara['pp']) => a?.bullet === b?.bullet && a?.mark === b?.mark && sameAuto(a?.auto, b?.auto)

/** whether what was read back at level `lvl` still says how paragraph `p` looks: a level gives sizes and margins */
const holds = (p: EPara, lvl: number) => lvlOf(p) === lvl

/** what a paragraph is drawn from */
function drawn(p: EPara): { base: TPara; seen: EPara['pp'] } {
  // (a level or a kind of list changed since the slide was read is drawn from the paragraph as the edit began, as one
  // never written is: what was read in between says nothing of the new one)
  const { look } = p
  return look && holds(p, look.para.lvl ?? 0) && sameList(p.pp, look.pp) ? { base: look.para, seen: look.pp } : { base: p.base, seen: undefined }
}

/** the style a run of paragraph `p` is drawn in: the one read back, under what was set on the run since */
function drawnStyle(p: EPara, r: ERun): RunStyle {
  const own = (r.s ?? {}) as RunStyle
  if (!r.view || !holds(p, r.view.lvl)) return own
  const { of, set, read } = r.view
  // (a setting counts also when it is what the run's style already said: 32 pt set on text that is drawn at 18)
  const d = r.d as Record<string, unknown> | undefined
  const since = (Object.keys({ ...of, ...own, ...d }) as (keyof RunStyle)[]).filter((k) => own[k] !== of[k] || d?.[k] !== (set as typeof d)?.[k])
  return { ...read, ...Object.fromEntries(since.map((k) => [k, own[k]])) } as RunStyle
}

/** (a line break is no text: no number and no bullet for it) */
const hasText = (p: EPara) => p.runs.some((r) => r.t === 'fld' || !!r.text?.replace(/\n/g, ''))

/** the list numbering a paragraph is drawn with: that of the slide, unless the list is being turned into another kind */
function autoOf(p: EPara): TPara['auto'] {
  const { base, seen } = drawn(p)
  if (sameList(p.pp, seen)) return base.auto
  // (what `applyPPr` writes for a numbered list)
  return p.pp?.bullet === 'number' ? (p.pp.auto ?? { type: 'arabicPeriod', startAt: 1 }) : undefined
}

/** `num`: the number of an auto-numbered paragraph, counted among the paragraphs as they are now */
export function toTPara(p: EPara, num?: string): TPara {
  const { base, seen } = drawn(p)
  const lvl = lvlOf(p)
  const first = p.runs.find((r) => r.t === 'text')
  // (of a paragraph left without text: the look of what it had is that of its end)
  const left = !p.runs.length && p.caret ? drawnStyle(p, p.caret) : undefined
  const sz = (first && drawnStyle(p, first).sz) ?? left?.sz ?? base.endSz
  // approximate the look of edited bullets / levels until the slide is read again (see `adopt`)
  const relisted = !sameList(p.pp, seen)
  const look = base.bullet ?? (hasText(p) ? base.emptyBullet : undefined)
  let bullet = !relisted ? look : p.pp?.bullet === 'none' ? undefined : { text: p.pp?.mark ?? '•', sz, color: look?.color }
  if (num !== undefined && bullet) bullet = { ...bullet, text: num }
  // (bold, slanted or struck through as its text is now; one before a line break looks as that does, which the slide says)
  const lead = p.runs.find((r) => r.t === 'fld' || r.text)
  if (bullet && lead && !lead.text?.startsWith('\n')) bullet = { ...bullet, b: undefined, i: undefined, spc: undefined, strike: undefined, ...markLook(drawnStyle(p, lead), num !== undefined) }
  const shift = (lvl - (base.lvl ?? 0)) * 48
  const hang = relisted && p.pp?.bullet !== 'none' && !look ? 27 : 0
  // (a list switched off: all lines start at the level's place, see `applyPPr`)
  const off = relisted && p.pp?.bullet === 'none'
  return {
    ...base,
    ...(left ? { endSz: sz, end: left } : {}),
    ver: p.ver,
    bullet,
    marL: off ? lvl * 48 : Math.max(0, base.marL + shift + hang),
    indent: off ? 0 : hang ? -hang : base.indent,
    lnPct: p.pp?.lnPct !== seen?.lnPct ? p.pp?.lnPct : base.lnPct,
    algn: p.algnSet ? p.algn : base.algn,
    runs: p.runs.map((r) => (r.t === 'fld' ? { ...drawnStyle(p, r), text: r.text ?? '', fld: true } : { ...drawnStyle(p, r), text: r.text ?? '' })) as TRun[],
  }
}

/** the text body of shape `sid` (of its table cell `cell`) in a slide as read */
function textOf(model: SlideModel, sid: number, cell?: [number, number]): TextBody | undefined {
  for (const e of model.els) {
    if (cell && e.t === 'table' && e.sid === sid) return e.rows[cell[0]]?.cells[cell[1]]?.text
    if (!cell && e.t === 'shape' && e.sid === sid) return e.text
  }
  return undefined
}

/** the paragraphs as they are written */
const specsOf = (paras: EPara[]): PParaSpec[] =>
  paras.map((p) => ({
    k: p.k,
    algn: p.algnSet ? p.algn : undefined,
    ...p.pp,
    runs: p.runs.map((r) =>
      r.t === 'fld' ? { text: '', src: r.src as [number, number], fld: true, set: r.d as PRunSet | undefined } : { text: r.text ?? '', src: r.src as [number, number] | undefined, set: r.d as PRunSet | undefined },
    ),
    ...(!p.runs.length && p.caret ? { end: { src: p.caret.src as [number, number] | undefined, set: p.caret.d as PRunSet | undefined } } : {}),
  }))

/** what a text says and how, without what only says where that stands in the file */
const said = (body: TextBody) => JSON.stringify(body.paras.map(({ k, ver, runs, ...p }) => [p, runs.map(({ src, ...r }) => r)]))

/** the characters of the paragraphs, a field as one, with a line break between two */
const flat = (paras: EPara[]) => paras.map((p) => p.runs.map((r) => (r.t === 'fld' ? '\uFFFC' : (r.text ?? ''))).join('')).join('\n')

/**
 * Where the point `at` of the paragraphs `was` is in the paragraphs `now`: before what differs, it stays; after it, it
 * stays as far from the end; in it, it goes to its end.
 */
function movedPoint(at: Sel['a'], was: EPara[], now: EPara[]): Sel['a'] {
  const a = flat(was)
  const b = flat(now)
  const off = placeIn(was, at)
  const most = Math.min(a.length, b.length)
  let head = 0
  while (head < most && a[head] === b[head]) head++
  let tail = 0
  while (tail < most - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++
  const by = b.length - a.length
  // (whole lines put in above the line it is at the start of: it stays in its own. In an empty line it cannot be told
  // whether the new one is above or below)
  const starts = (!off || a[off - 1] === '\n') && off < a.length && a[off] !== '\n'
  if (by > 0 && starts && off <= head && b[off + by - 1] === '\n' && b.endsWith(a.slice(off))) return pointAt(now, off + by)
  return pointAt(now, off <= head ? off : off >= a.length - tail ? off + by : b.length - tail)
}

/** a selection of the paragraphs `was` in the paragraphs `now` (see `movedText`); nothing left of it: a caret where it began */
function movedSel(sel: Sel, was: EPara[], now: EPara[]): Sel {
  const back = placeIn(was, sel.a) > placeIn(was, sel.f)
  const [a, f] = back ? [sel.f, sel.a] : [sel.a, sel.f]
  const to = collapsed(sel) ? undefined : movedText({ a, f }, was, now, true)
  if (to) return back ? { a: to.f, f: to.a } : to
  const at = movedPoint(a, was, now)
  return { a: at, f: at }
}

/**
 * `a` written over with `b`, taken apart where the greater part of the shorter of the two is in both: a letter deleted
 * at the start of a word and a line put in after it are two changes, and the word is still there.
 */
function apart(a: string, b: string): { at: number; del: number; ins: number }[] {
  if (!a || !b || a.length * b.length > 1e6) return a || b ? [{ at: 0, del: a.length, ins: b.length }] : []
  // the longest piece that is in both: `run[j]`, how long the one is that ends at the letters looked at
  let [end, to, len] = [0, 0, 0]
  let run = new Uint32Array(b.length + 1)
  for (let i = 1; i <= a.length; i++) {
    const next = new Uint32Array(b.length + 1)
    for (let j = 1; j <= b.length; j++) if (a[i - 1] === b[j - 1] && (next[j] = run[j - 1] + 1) > len) [end, to, len] = [i, j, next[j]]
    run = next
  }
  // (no half of an emoji)
  while (len && /[\uDC00-\uDFFF]/.test(a[end - len])) len--
  if (len && /[\uD800-\uDBFF]/.test(a[end - 1])) [end, to, len] = [end - 1, to - 1, len - 1]
  if (!len || len * 2 < Math.min(a.length, b.length)) return [{ at: 0, del: a.length, ins: b.length }]
  return [...apart(a.slice(0, end - len), b.slice(0, to - len)), ...apart(a.slice(end), b.slice(to)).map((c) => ({ ...c, at: c.at + end }))]
}

/** a point as its place in the text of all paragraphs, and back */
const placeIn = (paras: EPara[], at: Sel['a']) => paras.slice(0, Number(at.pa)).reduce((n, p) => n + plen(p.runs) + 1, 0) + at.o
function pointAt(paras: EPara[], to: number): Sel['a'] {
  let pa = 0
  while (pa < paras.length - 1 && to > plen(paras[pa].runs)) to -= plen(paras[pa++].runs) + 1
  return { pa: String(pa), o: Math.max(0, Math.min(to, plen(paras[pa].runs))) }
}

/**
 * The text from `a` to `f` of the paragraphs `was` in the paragraphs `now`: what is put in before or after it is no part
 * of it, what is put in within it is. Undefined: none of it is left. `any`: it can be line breaks alone, and be written
 * over in part (a selection; text held for a dialog is given up then).
 */
function movedText({ a, f }: Sel, was: EPara[], now: EPara[], any = false): Sel | undefined {
  const [x, y] = [flat(was), flat(now)]
  const [from, to] = [placeIn(was, a), placeIn(was, f)]
  const range = (start: number, end: number) => (start < end && (any || y.slice(start, end).replaceAll('\n', '')) ? { a: pointAt(now, start), f: pointAt(now, end) } : undefined)
  const most = Math.min(x.length, y.length)
  let head = 0
  while (head < most && x[head] === y[head]) head++
  let tail = 0
  while (tail < most && x[x.length - 1 - tail] === y[y.length - 1 - tail]) tail++
  const by = y.length - x.length
  const kept = Math.min(tail, most - head)
  // (of a selection each end by itself: a line put in above it and a word changed in it, at once)
  if (any ? (from >= head && from < x.length - tail) || (to > head && to <= x.length - kept) : from >= head && to <= x.length - kept) {
    // Two or more edits (e.g. one before and one after the selection) shrink head and tail past the selection even
    // though the selected text is still there; trace the range through each word/character diff instead.
    const cuts: { at: number; del: number; ins: number }[] = []
    let rawShift = 0
    for (const c of textDiffs(x, y)) {
      if (c.del > 0 && c.ins > 0) {
        const aCut = x.slice(c.at, c.at + c.del)
        const bCut = y.slice(c.at + rawShift, c.at + rawShift + c.ins)
        const inB = bCut.indexOf(aCut)
        const inA = aCut.indexOf(bCut)
        if (inB >= 0 && bCut.indexOf(aCut, inB + 1) < 0) {
          if (inB > 0) cuts.push({ at: c.at, del: 0, ins: inB })
          const after = c.ins - c.del - inB
          if (after > 0) cuts.push({ at: c.at + c.del, del: 0, ins: after })
        } else if (inA >= 0 && aCut.indexOf(bCut, inA + 1) < 0) {
          if (inA > 0) cuts.push({ at: c.at, del: inA, ins: 0 })
          const after = c.del - c.ins - inA
          if (after > 0) cuts.push({ at: c.at + inA + c.ins, del: after, ins: 0 })
        } else if (any) cuts.push(...apart(aCut, bCut).map((p) => ({ ...p, at: c.at + p.at })))
        else cuts.push(c)
      } else cuts.push(c)
      rawShift += c.ins - c.del
    }
    let start = from
    let end = to
    let shift = 0
    for (const { at, del, ins } of cuts) {
      if (at + del <= from) {
        start += ins - del
        end += ins - del
      } else if (at >= to) {
        break
      } else if ((at <= from && at + del >= to) || (del > 0 && ins > 0 && !any)) {
        // Written over (whole held text deleted, or letters taken out and others put in inside it)
        return undefined
      } else if (at < from || (at === from && !ins)) {
        start = at + shift + ins
        end += ins - del
      } else if (at + del > to || (at + del === to && !ins)) {
        end = at + shift
      } else {
        end += ins - del
      }
      shift += ins - del
    }
    return range(start, end)
  }
  // what reads the same from there to the end, or from the start to there, is the same text
  const start = from >= x.length - tail ? from + by : from <= head ? from : y.length - kept
  // (all of it reads the same both ways, among equal letters: one of the two, for both ends)
  const end = from >= x.length - tail && to <= head ? to + by : to <= head ? to : to >= x.length - tail ? to + by : head
  return range(start, end)
}

/**
 * The runs of an edited paragraph, each told how its characters look in the paragraph read back (`read`): the size a
 * level gives, say. Its own style is left as it is. All as they were when the two do not hold the same number of
 * characters.
 */
function viewed(runs: RRun[], read: TRun[], lvl: number): RRun[] {
  const len = (r: TRun) => (r.fld || r.br ? 1 : r.text.length)
  if (plen(runs) !== read.reduce((n, r) => n + len(r), 0)) return runs
  let o = 0
  return runs.map((r): ERun => {
    const from = o
    o += plen([r])
    const of = (r.s ?? {}) as RunStyle
    let at = 0
    let br: TRun | undefined
    for (const x of read) {
      const end = at + len(x)
      if (end > from && at < o) {
        // (a line break has a size and nothing else)
        if (!x.br) return { ...r, view: { of, set: r.d, read: styleOf(x), lvl } }
        br ??= x
      }
      at = end
    }
    return br ? { ...r, view: { of, set: r.d, read: { ...of, sz: br.sz }, lvl } } : r
  })
}

type Fit = [scale: number, reduce: number]

const fitOf = (body: TextBody): Fit => [body.fontScale ?? 1, body.lnReduce ?? 0]

/** the paragraphs of a box as read, in the sizes of the file: without what the box shrinks them by */
const unshrunk = (body: TextBody) => body.paras.map((p) => scalePara(p, 1 / (body.fontScale ?? 1), 1 / (1 - (body.lnReduce ?? 0))))

const plainOf = (paras: EPara[]) => paras.map((p) => p.runs.map((r) => r.text ?? '').join('')).join('\n')

/** the paragraphs `paras` of a text as they are copied; `before`: those above them, which numbers are counted from */
function clipped(paras: EPara[], words: boolean, before: EPara[]): ClipPara[] {
  const count = listCounter()
  const number = (p: EPara, list: string) => {
    const auto = list === 'number' ? (autoOf(p) ?? { type: 'arabicPeriod', startAt: 1 }) : undefined
    const n = auto && count.next(lvlOf(p), auto)
    count({ lvl: lvlOf(p), auto, plain: list === 'none', text: hasText(p) })
    return auto && { n, ...(auto.type === 'arabicPeriod' ? {} : { type: auto.type }) }
  }
  for (const p of before) number(p, bulletOf(p))
  return paras.map((p) => {
    const list = words ? 'none' : bulletOf(p)
    const numbered = number(p, list)
    return { runs: p.runs.flatMap((r) => copiedRuns(p, r)), lvl: lvlOf(p), algn: p.algn, ...(list !== 'none' ? { list } : {}), ...numbered }
  })
}

/** the mark of a bulleted paragraph of another text, as it is shown, where it is not •; `own`: it was given to it here */
function copiedMark(p: EPara): ClipPara['mark'] {
  const { bullet = p.base.emptyBullet } = p.base
  const text = p.pp?.bullet ? p.pp.mark : bullet?.img ? undefined : bullet?.text
  return isMark(text) && text !== '•' ? { text, own: !!p.pp?.mark } : undefined
}

const fileSize = (size: number) => Math.round(size * 100) / 100

/** a run as it is copied: in parts where its characters are in the fonts of several scripts, as a text has one font there */
function copiedRuns(p: EPara, r: RRun): ClipRun[] {
  const parts = r.text && fontParts(r.text, drawnStyle(p, r))
  return parts ? parts.map(({ from, to }) => copiedRun(p, { ...r, text: r.text!.slice(from, to) })) : [copiedRun(p, r)]
}

/** a run with what it has of its own: where it looks unlike text of its paragraph that says nothing */
function copiedRun(p: EPara, r: RRun): ClipRun {
  const s = inOneFont({ ...drawnStyle(p, r), text: r.text ?? '' })
  const own = (r.d ?? {}) as PRunSet
  const look = drawn(p).base.plain
  const plain = look && inOneFont({ ...look, text: s.text })
  const href = r.lk?.startsWith('url:') ? r.lk.slice(4) : undefined
  const set: PRunSet = {}
  for (const k of ['b', 'i', 'u', 'strike'] as const) if (!!s[k] !== !!plain?.[k]) set[k] = !!s[k]
  if (s.sz && (own.sz !== undefined || Math.abs(s.sz - (plain?.sz ?? 0)) > 0.01)) set.sz = fileSize(s.sz)
  for (const k of ['color', 'font', 'hl'] as const) if (s[k] && (own[k] || s[k] !== plain?.[k])) set[k] = s[k]
  if (set.font) set.font = set.font.split(',')[0].replace(/['"]/g, '').trim()
  if (s.baseline) set.baseline = s.baseline
  // (a link's colour and underline are its deck's)
  if (href) (delete set.color, delete set.u)
  let { text } = s
  // (other programs have not the symbol font's characters: those drawn, with their look)
  if (s.sym) {
    text = symbolShown(s.symText ? symbolTyped(text, s.sym) : text, s.sym)
    set.font = s.sym
    if (s.sz) set.sz = fileSize(s.sz)
  }
  return { text, set, ...(href ? { href } : {}) }
}

/** from character `o` of paragraph `para` (a field and a line break are one) */
export interface TextPoint {
  para: number
  o: number
}

/** what of the text `body` of a slide that is shown, from `from` to `to`, goes on the clipboard: as from the box edited */
export function copyShown(body: TextBody, from: TextPoint, to: TextPoint): { plain: string; paras: ClipPara[] } {
  const all = unshrunk(body).map(toEdit)
  const paras = all.slice(from.para, to.para + 1).map((p, i) => ({ ...p, runs: sliceRuns(p.runs, i ? 0 : from.o, from.para + i === to.para ? to.o : plen(p.runs)) }))
  const words = from.para === to.para && !(!from.o && to.o === plen(all[to.para].runs))
  return { plain: plainOf(paras), paras: clipped(paras, words, all.slice(0, from.para)) }
}

/** the font `name` for the text of every script, as it is written (`applyPRunSet`) */
const everyScript = (name: string) => ({ font: cssFont(name), fontEa: undefined, fontCs: undefined })

/** an edit of a text on its way to the presentation */
interface Write {
  slide: number
  /** the slide's part: its number can change before this is written */
  part?: string
  sid: number
  cell?: [number, number]
  paras: EPara[]
  specs: PParaSpec[]
  /** what `specs` were made of: a room puts the difference into the text it has by then */
  was: PParaSpec[]
  /** nothing but Undo made it of `was` */
  back?: boolean
  size?: TextSize
  failed?: number
  step: boolean
}
/** something to do to the presentation after the edits before it, and before those after it */
interface Run {
  run: () => unknown
}

/** Text editing of one shape on one slide. */
/** times an edit the worker refused is sent again (at the next commit or save) before it is given up */
const MAX_COMMIT_TRIES = 3

export class PptxEditor implements RichHost<EPara> {
  readonly input: RichInput
  paras: EPara[] = []
  body?: TextBody
  slide = -1
  sid = -1
  /** [row, column] when the text is a table cell's (`sid` is then the table's id) */
  cell?: [number, number]
  pendingSel: Sel | null = null
  pendingNoRefocus = false
  /**
   * What a link is asked for while its dialog has the focus: the caret or the selection (`sel`), and the text the link is
   * for (`text`; none: a caret beside links, where the address is put in). It goes with what others write meanwhile.
   */
  private held: { sel: Sel; text?: Sel } | null = null
  /** the text a link is asked for is gone, with its box or without */
  onHeldGone?: () => void
  private history: Entry[] = []
  private future: Entry[] = []
  private pend: (Patch & { at: { pa: string; o: number } }) | null = null
  private timer: ReturnType<typeof setTimeout> | undefined
  private changedSinceCommit = false
  /** by Undo alone */
  private wentBack = false
  private commits: (Write | Run)[] = []
  /** the next edit written begins an undo step of its own: the text was just entered */
  private step = true
  /** the text as the edit began, the size of its box and the scale it was drawn by: undone to it, both are that again */
  private first?: { paras: EPara[]; size?: TextSize; fit: Fit }
  /**
   * What the box shrinks its text by to fit, as [fontScale, lnSpcReduction]: the paragraphs held here are in the file's
   * sizes, and are drawn by it
   */
  private fit: Fit = [1, 0]
  /** says of clipboard data that it was copied from the text now edited */
  private clip = ''
  private committing?: Promise<void>
  /** when the text was entered, as a room tells it (see `pptx.stamp`): asked then, given back with what is said of it since */
  private stamp: Promise<number> = Promise.resolve(0)
  onChange?: () => void
  private readonly drawing = new Behind(() => this.onChange?.())
  onCommitted?: (slide: number, model: SlideModel) => void
  onDirty?: () => void
  /** Undo (or Redo) with nothing typed here to take back (or bring back): the presentation's own history is next */
  onPast?: (redo: boolean) => void
  /** all that was typed is in the presentation (see `onDirty`: typed, and written a moment later) */
  onWritten?: () => void
  onState?: (s: PptxFormat | null) => void
  /**
   * From a table cell to the next or previous one (`row`: the one below or above), the caret at the start or end of its
   * text
   */
  onCellMove?: (d: 1 | -1, caret: 'start' | 'end', row?: boolean) => void
  /** the shape of the text as its slide is read now: its size and outline say where the text stands */
  shape?: (slide: number, sid: number) => Framed | undefined
  private stateSubs = new Set<(s: PptxFormat | null) => void>()
  /** hears the current formatting state, then every one `onState` does (the viewer's controller, beside the toolbar) */
  subscribeState(fn: (s: PptxFormat | null) => void): () => void {
    this.stateSubs.add(fn)
    fn(this.state())
    return () => {
      this.stateSubs.delete(fn)
    }
  }
  private emitState(s: PptxFormat | null) {
    this.onState?.(s)
    for (const fn of this.stateSubs) fn(s)
  }

  /** the last command, for F4: of the text here, and of the view's shapes and slides */
  readonly lastCommand = new Repeat<PptxNow>()
  /** F4 with nothing typed here to bring back: the view's to do */
  onAgain?: () => void

  constructor(private client: DocumentClient) {
    this.input = new RichInput(this)
    // (kept as what the command says of the text, so that shapes selected whole take it too)
    for (const name of TEXT_COMMANDS) {
      const run = this[name] as (...a: unknown[]) => void
      ;(this as Record<typeof name, unknown>)[name] = (...a: unknown[]) => {
        const st = this.state()
        let op: TextOp | undefined
        if (st) (shapeText(st, (o) => (op = o))[name] as (...a: unknown[]) => void)(...a)
        this.lastCommand.command((on) => op && on.words(op), () => run.apply(this, a))
      }
    }
  }

  /** does what a command of the toolbar says (see `shapeText`) to the text selected */
  apply({ set, step, para, letters }: TextOp) {
    if (letters) return this.setCase(letters)
    if (step) return this.stepSize(step)
    if (para) {
      if (para.algn) this.setAlign(para.algn as TPara['algn'])
      else if (para.lnPct !== undefined) this.setLineSpacing(para.lnPct)
      else if (para.bullet) this.setList(para.bullet === 'none' ? null : para.bullet)
      else if (para.lvlBy) this.indentLevel(para.lvlBy as 1 | -1)
      return
    }
    if (!set) return
    if (set.clear) return this.clearFormat()
    if (set.color !== undefined) return this.setColor(set.color)
    if (set.font !== undefined) return this.setFont(set.font as string)
    if (set.sz !== undefined) return this.setSize(set.sz as number)
    if (set.hl !== undefined) return this.setHighlight(set.hl)
    if (set.baseline !== undefined) return this.format({ baseline: set.baseline || undefined }, set)
    this.format(set as Partial<RunStyle>, set)
  }

  /** Shift+F3: lower case, Each Word, UPPER CASE, from what the text is */
  changeCase() {
    const sel = this.input.sel()
    const r = sel && this.caseRange(sel)
    if (!r) return
    const to = nextCase(r.pas.map((pa, i) => caseText(this.para(pa).runs, i ? 0 : r.from, i < r.pas.length - 1 ? Infinity : r.to)).join(' '))
    if (to) this.setCase(to)
  }

  /** the letters of what is selected, or of the word at the caret, in case `to`: each run keeps its look. One step */
  setCase(to: LetterCase) {
    const sel = this.input.sel()
    const r = sel && this.caseRange(sel)
    if (!sel || !r) return
    const after = { a: { ...sel.a }, f: { ...sel.f } }
    let changed = false
    const next = r.pas.map((pa, i) => {
      const p = this.para(pa)
      const [a, b] = [i ? 0 : r.from, i < r.pas.length - 1 ? plen(p.runs) : r.to]
      const lang = (x: RRun) => (x.s as RunStyle | undefined)?.lang
      const out = recase(p.runs, a, b, to, lang)
      if (!out.changed) return p
      changed = true
      for (const end of [after.a, after.f]) if (end.pa === pa && end.o > a) end.o += recase(p.runs, a, Math.min(end.o, b), to, lang).grown
      return this.withRuns(p, out.runs)
    })
    if (changed) this.lastCommand.command((on) => on.words({ letters: to }), () => this.replace(r.pas, next, after, { label: 'case' }))
  }

  private caseRange(sel: Sel): { pas: string[]; from: number; to: number } | null {
    if (collapsed(sel)) {
      const word = wordAt(this.para(sel.a.pa)?.runs ?? [], sel.a.o)
      return word ? { pas: [sel.a.pa], from: word[0], to: word[1] } : null
    }
    const [a, b] = ordered(this, sel)
    return { pas: this.span(a.pa, b.pa), from: a.o, to: b.o }
  }

  /** F4, and Ctrl+Y: what was undone is brought back, else the last command is done again */
  again() {
    if (this.future.length) this.redo()
    else this.onAgain?.()
  }

  /** `fn` deletes what is selected: done again, it deletes what is selected then */
  deleting(fn: () => void) {
    this.lastCommand.command(() => {
      const sel = this.active ? this.input.sel() : null
      if (sel && !collapsed(sel)) this.deleting(() => opDelete(this, sel))
    }, fn)
  }

  get active() {
    return this.sid >= 0
  }

  /** the text as the presentation was last known to have it (see `incoming`) */
  /** the part of the slide of the text: it stays its slide while the number changes */
  part?: string
  private known = ''
  /** the paragraphs as last read, or sent to be written: a write of the same says nothing, and takes out what others wrote */
  private written = ''
  private base: PParaSpec[] = []
  /** counts the texts of others heard of */
  private heard = 0
  /** whether the box is still to take the text of others (`incoming`) */
  private waiting = false

  begin(slide: number, sid: number, body: TextBody, cell?: [number, number], box?: TextSize) {
    this.end()
    this.slide = slide
    this.part = this.client.info?.pptx?.slides[slide]?.path
    this.sid = sid
    this.cell = cell
    this.take(body)
    this.first = { paras: this.paras, size: box && { w: box.w, h: box.h, box: true }, fit: this.fit }
    // (Left a moment ago, and what was typed is still on its way: the slide as read does not have it yet. The text goes on
    // from what was sent, or its next write would take that out again.)
    const late = this.commits.filter((c): c is Write => !('run' in c) && (c.part ?? c.slide) === (this.part ?? slide) && c.sid === sid && String(c.cell) === String(cell)).at(-1)
    if (late) {
      this.paras = late.paras
      this.base = late.specs
      this.written = JSON.stringify(late.specs)
      this.first = undefined
    }
    this.history = []
    this.future = []
    this.pend = null
    this.step = true
    this.clip = Math.random().toString(36).slice(2)
    this.stamp = Promise.resolve(this.client.call('pptx.stamp')).catch(() => 0)
  }

  private take(body: TextBody) {
    this.body = body
    this.known = said(body)
    this.fit = fitOf(body)
    this.paras = (body.paras.length ? unshrunk(body) : [{ algn: 'left', marL: 0, indent: 0, spcBef: 0, spcAft: 0, runs: [], endSz: 18 } as TPara]).map(toEdit)
    this.base = specsOf(this.paras)
    this.written = JSON.stringify(this.base)
    this.waiting = false
  }

  /**
   * The slide of the text being edited was changed by others, and is now `model`. The box takes the text as it is now,
   * the caret staying by what it was by: left with what it began with, its next write would take their text out again.
   * What was typed here before is in the presentation; Undo inside the text goes on there, as after `apart`. Not while
   * something typed here is still on its way or an input method is composing: the box takes it when that is over. What
   * is written meanwhile says what the box had, and the room puts the difference into the text with theirs in it.
   */
  incoming(model: SlideModel) {
    if (this.sid < 0) return
    this.heard++
    this.waiting = this.unwritten || this.input.isComposing
    if (this.waiting) return
    const body = textOf(model, this.sid, this.cell)
    if (!body) this.letGo(true)
    if (!body || said(body) === this.known) return
    const was = this.paras
    // (one not yet drawn from the last time it was taken: the page still shows the paragraphs before those)
    const sel = this.pendingSel ?? this.input.sel() ?? this.input.lastSel
    const ver = Math.max(0, ...was.map((p) => p.ver ?? 0)) + 1
    this.take(body)
    this.paras = this.paras.map((p) => ({ ...p, ver }))
    this.first = undefined
    this.history = []
    this.future = []
    this.step = true
    this.stamp = Promise.resolve(this.client.call('pptx.stamp')).catch(() => 0)
    if (sel) {
      const to = movedSel(sel, was, this.paras)
      if (this.pend) this.pend = { ...this.pend, at: movedPoint(this.pend.at, was, this.paras) }
      this.pendingSel = this.input.lastSel = to
      this.pendingNoRefocus = true
    }
    if (this.held) {
      const { sel: was0, text } = this.held
      const now = text && movedText(text, was, this.paras)
      if (text && !now) this.letGo(true)
      else this.held = { sel: collapsed(was0) || !now ? movedSel(was0, was, this.paras) : now, text: now }
    }
    this.drawing.changed()
    this.emitState(this.state())
  }

  /** an input method is done: what was to be taken after it can be */
  composed() {
    this.retake()
  }

  /** (the slide is read anew: what was heard of it may be from before the last write) */
  private retake(): Promise<unknown> | undefined {
    // (a box that has ended takes nothing: it has no slide to read)
    if (!this.waiting || this.sid < 0) return
    const { sid, part } = this
    return Promise.resolve(this.client.call('pptx.slide', this.slide))
      .then((model) => this.sid === sid && this.part === part && this.incoming(model))
      .catch((e) => console.error('[office-engine] slide cannot be read', e))
  }

  /** how many steps of the presentation's history are behind the text being edited: none of its own among them */
  async behind(): Promise<number> {
    return this.client.call('pptx.entered', await this.stamp)
  }

  /** the slide list changed under the text (a collaborator's edit): it goes on in its slide, now the one at `slide` */
  moveSlide(slide: number) {
    this.slide = slide
    // the slides are drawn again: the caret returns to where it was
    this.pendingSel = this.input.lastSel ?? this.pendingSel
  }

  end() {
    clearTimeout(this.timer)
    this.letGo(true)
    if (this.sid >= 0) {
      if (this.changedSinceCommit) this.commitInBackground()
      if (this.forgetUndone()) this.commitInBackground()
    }
    this.input.detach()
    this.input.clearSelection()
    this.sid = -1
    this.slide = -1
    this.cell = undefined
    this.body = undefined
    // (a place to restore is one of this box: it is put into no other)
    this.pendingSel = null
    this.pendingNoRefocus = false
    this.emitState(null)
  }

  text(): TextBody | undefined {
    if (!this.body) return undefined
    return { ...this.body, empty: false, paras: this.shown(this.fit) }
  }

  /** the paragraphs as they are drawn in a box that shrinks them by `fit` */
  private shown([scale, reduce]: Fit): TPara[] {
    const count = listCounter()
    return this.paras.map((p) => {
      const { base, seen } = drawn(p)
      const plain = (sameList(p.pp, seen) ? (base.buKind ?? 'none') : p.pp?.bullet) === 'none'
      return scalePara(toTPara(p, count({ lvl: lvlOf(p), auto: autoOf(p), plain, text: hasText(p) })), scale, 1 - reduce)
    })
  }

  /** whether something typed since the text was entered (or since `apart`) is in the presentation or on its way */
  get wrote() {
    return this.sid >= 0 && !this.step
  }
  /** whether Undo has something of the text typed here to take back */
  get typed() {
    return this.history.length > 0
  }

  /** all that was typed is undone again: what was written of it is no edit, and leaves the presentation's history */
  private forgetUndone(): boolean {
    if (this.step || this.history.length) return false
    const slide = this.slide
    const stamp = this.stamp
    this.commits.push({
      run: async () => {
        const r = await this.client.call('pptx.forget', await stamp)
        if (r) this.onCommitted?.(r.index ?? slide, r.model)
      },
    })
    this.step = true
    return true
  }

  /**
   * Does `run` (a change to the presentation made beside the text being edited, as to the box's alignment) as a step of
   * its own in the one history: what was typed before it is written first and taken back after it, what is typed next
   * begins a new step, and Undo inside the text goes to the presentation's history from here on.
   */
  apart(run: () => unknown) {
    if (this.changedSinceCommit) this.commitInBackground()
    this.forgetUndone()
    this.history = []
    this.future = []
    this.step = true
    this.commits.push({ run })
    this.commitInBackground()
  }

  /** Does `run` right behind what was typed so far; a save that comes meanwhile waits for both. */
  async queue(run: () => Promise<unknown>) {
    const mine = { run }
    this.commits.push(mine)
    await this.commit().catch((e) => console.error('[office-engine] slide edit failed', e))
    // (a text the worker refused is kept for its next try, and does not hold this up)
    const at = this.commits.indexOf(mine)
    if (at < 0) return
    this.commits.splice(at, 1)
    await run()
  }

  // ---------------------------------------------------------------- RichHost

  para(pa: string) {
    return this.paras[Number(pa)]
  }
  span(a: string, b: string) {
    const out: string[] = []
    for (let i = Number(a); i <= Number(b); i++) out.push(String(i))
    return out
  }
  prev(pa: string) {
    return Number(pa) > 0 ? String(Number(pa) - 1) : undefined
  }
  next(pa: string) {
    return Number(pa) < this.paras.length - 1 ? String(Number(pa) + 1) : undefined
  }
  cmp(a: string, b: string) {
    return Number(a) - Number(b)
  }
  allSelected() {
    return this.input.selectingAll
  }
  withRuns(p: EPara, runs: RRun[]): EPara {
    return runs.length ? { ...p, runs } : { ...p, runs, caret: markOf(p.runs) ?? p.caret }
  }
  split(p: EPara, left: RRun[], right: RRun[]): [EPara, EPara] {
    return [
      // (Enter at the start of a paragraph: the empty line above keeps the look of the text)
      { ...p, runs: left, ...(!left.length && right.length ? { caret: markOf(right) } : {}) },
      { ...p, runs: right, caret: right.length ? undefined : runAt(left, plen(left)) ?? p.caret },
    ]
  }
  join(a: EPara, b: EPara, runs: RRun[]): EPara {
    return runs.length ? { ...a, runs } : { ...a, runs, caret: markOf(a.runs) ?? a.caret ?? markOf(b.runs) ?? b.caret }
  }
  /** Backspace at the start of a list item takes its bullet or number away, as PowerPoint does: the next one joins */
  backspaceAtStart(pa: string, p: EPara): boolean {
    if (bulletOf(p) === 'none') return false
    const at = { pa, o: 0 }
    this.replace([pa], [this.listed(p, 'none')], { a: at, f: at }, { label: 'bullet' })
    return true
  }
  /** the run text takes its look from where the paragraph has no text to say */
  private mark(p: EPara): RRun {
    return p.caret ?? { t: 'text', text: '', s: styleOf(drawn(p).base.end ?? { sz: p.base.endSz }) }
  }
  defaultRun(p: EPara): Partial<RRun> | undefined {
    const last = [...p.runs].reverse().find((r) => r.t === 'text')
    return { ...(last ?? this.mark(p)), text: '' }
  }
  pendingStyle() {
    return this.pend ? ({ s: this.pend.s, d: this.pend.d } as Partial<RRun>) : undefined
  }
  clearPending() {
    this.pend = null
  }
  styleKey(p: EPara): string {
    return String(lvlOf(p))
  }

  /**
   * The clipboard gets the text as the model has it, not the page (which shows other characters for those of a symbol
   * font): as text; as HTML for other boxes, decks and programs (see clipboard.ts); and the paragraphs as they are, with
   * their properties, fields and equations, for pasting into the same text.
   */
  copy(sel: Sel, data: DataTransfer, cut: boolean): boolean {
    const [a, b] = ordered(this, sel)
    const first = Number(a.pa)
    const last = Number(b.pa)
    const paras = this.paras.slice(first, last + 1).map((p, i) => ({ ...p, runs: sliceRuns(p.runs, i ? 0 : a.o, first + i === last ? b.o : plen(p.runs)) }))
    const from = !a.o
    const to = b.o === plen(this.paras[last].runs)
    // (a part of one paragraph is words, not a list item)
    const words = first === last && !(from && to)
    data.setData('text/plain', plainOf(paras))
    data.setData('text/html', clipHtml(clipped(paras, words, this.paras.slice(0, first))))
    data.setData(CLIP, JSON.stringify({ of: this.clip, paras, from, to } satisfies Copied))
    if (cut) opDelete(this, sel)
    return true
  }

  /** a drag of text within the box goes as a copy of it does, or the page as drawn would be what is dropped */
  drag(sel: Sel, data: DataTransfer) {
    if (!collapsed(sel)) this.copy(sel, data, false)
  }

  pasteRich(sel: Sel, data: DataTransfer): boolean {
    const clip = data.getData(CLIP)
    const read = clip ? (JSON.parse(clip, (k, v) => (k === 'grad' ? oneGrad(v) : v)) as Copied) : undefined
    // (the paragraphs' properties, fields and equations are told by where they are in this text: another has none of them)
    const own = read?.of === this.clip ? read : undefined
    const html = own ? '' : data.getData('text/html')
    const from = html ? clipRead(html) : []
    const n = own ? own.paras.length : from.length
    if (!n) return false
    // (a triple click ends at the start of the next paragraph, of which nothing is pasted over)
    const over = typedOver(this, sel)
    const [a, b] = ordered(this, over.sel)
    const dest = this.para(a.pa)
    // whether the paragraph pasted into has nothing before the caret, and nothing after the selection
    const head = !a.o
    const tail = b.o === plen(this.para(b.pa).runs)
    // (from elsewhere, what the text does not say of itself is as typed there: by the one rule for both, `dress` below)
    const lines = own ? own.paras.map((p) => p.runs) : from.map((p) => p.runs.map((r): RRun => ({ t: 'text', text: r.text, d: r.set })))
    const dress = own ? undefined : (r: RRun, typed: RRun | undefined) => this.pastedRun(dest, typed ?? this.mark(dest), r as Extract<RRun, { t: 'text' }>)
    const ends = (i: number) => (n === 1 ? head && tail && (own ? own.from && own.to : !!from[0].list || (!!from[0].algn && !(read ? !read.from || !read.to : isPartOfPara(html)))) : i === 0 ? head && (!own || own.from) : i < n - 1 || tail)
    const autos = own ? undefined : this.listsOf(from, read?.paras.length === n ? read.paras : undefined, Number(a.pa), ends)
    const props = Array.from({ length: n }, (_, i) => (p: EPara): EPara => {
      // A paragraph ends as the one its mark was copied with: the first as its source when nothing stands before it,
      // the last as the one pasted into unless nothing comes after it, those between as their sources
      const whole = ends(i)
      const { base, pp, algn, algnSet, k, look } = dest
      const back = { ...p, base, pp, algn, algnSet, k, look }
      if (!whole) return back
      if (own) {
        const src = own.paras[i]
        return { ...back, base: src.base, pp: src.pp, algn: src.algn, algnSet: src.algnSet, k: src.k, look: src.look }
      }
      const { list, lvl, algn: said } = from[i]
      const laid = said && said !== back.algn ? { ...back, algn: said, algnSet: true } : back
      if (!list) return laid
      const now = autos![i]
      return { ...laid, pp: { ...(now || list !== bulletOf(back) ? listPp(back, { bullet: list, ...now }) : pp), ...(lvl !== lvlOf(back) ? { lvl } : {}) } }
    })
    // (what ends with a line break, over lines selected whole: the paragraph after them is there already)
    if (over.next !== undefined && n > 1 && !plen(lines[n - 1])) delete props[n - 1]
    opInsertRuns(this, sel, lines, { label: 'paste', lone: true, dress }, props as unknown as ((p: RichPara) => RichPara)[])
    return true
  }

  /**
   * What the list items of a paste say of their lists beside being bulleted or numbered, where it is not what the paragraph
   * they are pasted into has: `copied`, the paragraphs as they were in another text of a deck; `at`, the paragraph pasted
   * into; `whole`: which of them end as themselves. An item keeps the number it has on its page, but in a numbered list
   * of this text it is one of that: the items after it would begin anew.
   */
  private listsOf(from: ClipPara[], copied: EPara[] | undefined, at: number, whole: (i: number) => boolean): (Pick<NonNullable<EPara['pp']>, 'mark' | 'auto'> | undefined)[] {
    const count = listCounter()
    const dest = this.paras[at]
    const listed = (p: EPara) => count({ lvl: lvlOf(p), auto: autoOf(p), plain: bulletOf(p) === 'none', text: hasText(p) })
    this.paras.slice(0, at).forEach(listed)
    const [kind, had] = [bulletOf(dest), autoOf(dest)]
    /** the numbering of the list that runs through the paragraph pasted into, at level `lvl` */
    const running = (lvl: number) => {
      const last = this.paras.slice(0, at + 1).filter((p) => lvlOf(p) <= lvl).at(-1)
      return last && lvlOf(last) === lvl && bulletOf(last) === 'number' ? autoOf(last) : undefined
    }
    return from.map((p, i) => {
      if (!whole(i)) return void count({ lvl: lvlOf(dest), auto: had, plain: kind === 'none', text: true })
      const { list, lvl } = p
      const src = copied?.[i]
      if (list !== 'number') {
        count({ lvl, plain: !list && kind === 'none', text: !!p.runs.length })
        const mark = src ? copiedMark(src) : p.mark
        return list && mark && (mark.own || kind !== 'bullet') ? { mark: mark.text } : undefined
      }
      // (of a part of a list in a deck: it counts from where that list does, as in PowerPoint)
      const own = src && autoOf(src)
      const said = running(lvl) ?? (own ? (own.type === 'arabicPeriod' && own.startAt === 1 ? undefined : own) : p.type ? { type: p.type, startAt: Math.max(1, count.startFor(lvl, p.type, p.n ?? 1)) } : undefined)
      const auto = said ?? had ?? { type: 'arabicPeriod', startAt: 1 }
      count({ lvl, auto, plain: false, text: !!p.runs.length })
      return said && !sameAuto(said, had) ? { auto: said } : undefined
    })
  }

  /** a run that was copied elsewhere, as text typed where the run `there` of paragraph `p` is, with what it says of itself */
  private pastedRun(p: EPara, there: RRun, { text, d: said }: RRun): RRun {
    const set = said as PRunSet
    // (the letters of a symbol font are not text: what is pasted there is not in it)
    const run: RRun = drawnStyle(p, there).sym ? { t: 'text', text: '', s: styleOf(drawn(p).base.plain ?? { sz: p.base.endSz }) } : there
    const { sym: _sym, math: _math, symText: _symText, ...look } = drawnStyle(p, run)
    const s: RunStyle = {
      ...look,
      ...(set.b !== undefined ? { b: set.b } : {}),
      ...(set.i !== undefined ? { i: set.i } : {}),
      ...(set.strike !== undefined ? { strike: set.strike } : {}),
      ...(set.u !== undefined || set.link ? { u: !!set.link || set.u, uStyle: undefined } : {}),
      ...(set.sz ? { sz: set.sz } : {}),
      ...(set.color ? { color: set.color, grad: undefined, hollow: undefined } : {}),
      ...(set.font ? everyScript(set.font) : {}),
      ...(set.hl ? { hl: set.hl } : {}),
      ...(set.baseline ? { baseline: set.baseline } : {}),
    }
    const d = { ...(run.d as PRunSet | undefined), ...set }
    const lk = set.link ? `url:${set.link}` : run.lk
    return { t: 'text', text, s, ...(Object.keys(d).length ? { d } : {}), ...(run.src ? { src: run.src } : {}), ...(run.rp ? { rp: run.rp } : {}), ...(lk ? { lk } : {}) }
  }

  replace(pas: string[], next: EPara[], sel: Sel, opts: ReplaceOpts & { history?: boolean } = {}) {
    const before = this.paras
    const i0 = Number(pas[0])
    // (an input method wrote into the elements itself: React is given new ones, as in a document)
    if (opts.remount) next = next.map((p) => ({ ...p, ver: (p.ver ?? 0) + 1 }))
    this.paras = [...before.slice(0, i0), ...next, ...before.slice(i0 + pas.length)]
    if (opts.history !== false) {
      this.lastCommand.edited()
      const now = Date.now()
      const last = this.history[this.history.length - 1]
      const label = opts.label ?? 'edit'
      if (label === 'type' && last?.label === 'type' && now - last.t < 1500) {
        last.after = this.paras
        last.selAfter = sel
        last.t = now
      } else this.history.push({ before, after: this.paras, selBefore: this.input.lastSel ?? sel, selAfter: sel, whole: this.input.selectingAll, label, t: now })
      this.future = []
    }
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.changedSinceCommit = true
    this.wentBack = false
    this.onDirty?.()
    clearTimeout(this.timer)
    this.timer = setTimeout(() => this.commitInBackground(), 400)
    this.onChange?.()
    this.emitState(this.state(sel))
  }

  find(p: EPara) {
    const i = this.paras.indexOf(p)
    return i < 0 ? undefined : String(i)
  }

  /** what `fn` edits is one step to undo (text moved by dragging: taken out here, put in there) */
  together(fn: () => void) {
    const from = this.history.length
    fn()
    const parts = this.history.splice(from)
    const first = parts[0]
    const last = parts[parts.length - 1]
    if (first) this.history.push(parts.length > 1 ? { ...last!, before: first.before, selBefore: first.selBefore, whole: first.whole } : first)
  }

  undo() {
    const e = this.history.pop()
    if (!e) return this.onPast?.(false)
    this.future.push(e)
    // (the selection comes back as what it was: that of a select-all, which a command takes to mean all the text)
    if (e.whole) this.input.holdNext(e.selBefore)
    this.restore(e.before, e.selBefore, !this.changedSinceCommit || this.wentBack)
  }
  dropRedo() {
    this.future.pop()
  }
  redo() {
    const e = this.future.pop()
    // (with something typed here since, the presentation has nothing to bring back)
    if (!e) return this.history.length ? undefined : this.onPast?.(true)
    this.history.push(e)
    this.restore(e.after, e.selAfter, false)
  }
  private restore(paras: EPara[], sel: Sel, back: boolean) {
    this.paras = paras
    this.wentBack = back
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.changedSinceCommit = true
    this.onDirty?.()
    clearTimeout(this.timer)
    this.timer = setTimeout(() => this.commitInBackground(), 400)
    this.onChange?.()
    this.emitState(this.state(sel))
  }

  /** typed, and not yet in the presentation */
  get unwritten() {
    return this.changedSinceCommit || this.commits.length > 0
  }

  private commitInBackground() {
    void this.commit().catch((e) => console.error('[office-engine] slide edit failed', e))
  }

  /** Flush the debounce and any edits made while an earlier commit was in flight. */
  async flush() {
    do {
      await this.commit()
    } while (this.changedSinceCommit || this.commits.length)
  }

  commit(): Promise<void> {
    clearTimeout(this.timer)
    if (this.sid >= 0 && this.changedSinceCommit) {
      this.changedSinceCommit = false
      const specs = specsOf(this.paras)
      const json = JSON.stringify(specs)
      // (an input method that ended with nothing, typing taken back before it was sent: nothing to say, see `written`)
      if (json !== this.written) {
        this.written = json
        const was = this.base
        this.base = specs
        this.commits.push({ slide: this.slide, part: this.part, sid: this.sid, cell: this.cell, paras: this.paras, specs, was, back: this.wentBack, size: this.shrinkStep() ?? this.textSize(), step: this.step })
        this.step = false
      }
    }
    if (!this.committing) {
      this.committing = this.drainCommits().finally(() => {
        this.committing = undefined
        if (this.unwritten) return
        const done = () => this.onWritten?.()
        const read = this.retake()
        if (read) return read.then(done)
        done()
      })
    }
    return this.committing
  }

  /**
   * The step of PowerPoint's (`FIT_STEPS`) by which text that shrinks to fit its shape now fits: measured in copies of
   * the box as drawn, and the box is drawn by it from here on. None for other boxes, and while an input method is
   * composing (the next edit written says it).
   */
  private shrinkStep(): TextSize | undefined {
    const { body } = this
    // (turned text keeps the file's: the screen does not lay its indents as a PDF does)
    if (this.cell || body?.autofit !== 'norm' || body.vert) return undefined
    const to = this.paras === this.first?.paras ? this.first.fit : this.measureShrink(body)
    if (!to || this.input.isComposing) return undefined
    if (to[0] !== this.fit[0] || to[1] !== this.fit[1]) {
      this.fit = to
      // (styles alone change: the caret stays where it is, and there is nothing to restore)
      this.onChange?.()
    }
    return { shrink: to }
  }

  private measureShrink(body: TextBody): Fit | undefined {
    const box = this.input.root?.closest<HTMLElement>('.de-txt')
    if (!box?.isConnected || !box.parentElement || !box.offsetHeight) return undefined
    const [width, height] = [box.offsetWidth, box.offsetHeight]
    const was = this.fit[0]
    const fits = (to: Fit) => {
      const copy = box.cloneNode(true) as HTMLElement
      const columned = !!body.cols && body.cols.n > 1
      Object.assign(copy.style, { visibility: 'hidden', boxSizing: 'border-box', inset: '0 auto auto 0', width: `${width}px`, height: columned ? `${height}px` : 'auto', minHeight: '0' })
      for (const el of copy.querySelectorAll<HTMLElement>('*')) {
        for (const name of ['font-size', '--bul-size']) {
          const size = el.style.getPropertyValue(name)
          if (size) el.style.setProperty(name, `${parseFloat(size) * (to[0] / was)}${size.replace(/^[\d.]+/, '')}`)
        }
      }
      const paras = this.shown(to)
      copy.querySelectorAll<HTMLElement>('[data-pa]').forEach((el, i) => {
        const p = paras[i]
        if (!p) return
        const above = spaceAbove(p, i)
        const { down, lead } = lineShift(p, i)
        Object.assign(el.style, { paddingBlockStart: '', marginBlockStart: lead ? `${lead}px` : '', ...(above ? { [columned ? 'marginBlockStart' : 'paddingBlockStart']: `${above}px` } : {}), position: down ? 'relative' : '', insetBlockStart: down ? `${down}px` : '', paddingBlockEnd: p.spcAft ? `${p.spcAft}px` : '', lineHeight: p.lnPx ? `${p.lnPx}px` : String(p.lnPct ? +(p.lnPct * 1.2).toFixed(3) : 1.2) })
      })
      box.parentElement!.appendChild(copy)
      let ok: boolean
      if (columned) {
        // (columns as high as the box: text that does not fit in them makes one more, beside them)
        const cols = copy.querySelector<HTMLElement>('[data-cols]') ?? copy
        const pad = getComputedStyle(copy)
        Object.assign(cols.style, { height: `${height - parseFloat(pad.paddingTop) - parseFloat(pad.paddingBottom)}px`, maxHeight: 'none' })
        ok = cols.scrollWidth <= cols.clientWidth + 1
      } else ok = copy.offsetHeight <= height + 1 && copy.scrollWidth <= width + 1
      copy.remove()
      return ok
    }
    const i = firstFit(FIT_STEPS.length, (k) => fits([...FIT_STEPS[k]] as Fit))
    return [...FIT_STEPS[Math.min(i, FIT_STEPS.length - 1)]] as Fit
  }

  /**
   * What the text takes as drawn, for a box that grows to it (measured in a copy, which no box holds in). Where the
   * shape keeps its text in a rectangle, that of the size it will get wraps the lines: measured again until the two agree.
   */
  private textSize(): TextSize | undefined {
    const { body } = this
    if (this.cell || body?.autofit !== 'shape' || body.vert || (body.cols && body.cols.n > 1)) return undefined
    const shape = this.shape?.(this.slide, this.sid)
    if (body.upright && acrossOf(shape?.box.rot).side) return undefined
    if (this.paras === this.first?.paras) return this.first.size
    const box = this.input.root?.closest<HTMLElement>('.de-txt')
    if (!box?.isConnected || !box.parentElement) return undefined
    const copy = box.cloneNode(true) as HTMLElement
    Object.assign(copy.style, { visibility: 'hidden', boxSizing: 'border-box', inset: '0 auto auto 0', width: body.wrap ? '100%' : 'max-content', height: 'auto' })
    box.parentElement.appendChild(copy)
    const [l, t, r, b] = body.ins
    const measure = (left: number, right: number) => {
      Object.assign(copy.style, { padding: `${t}px ${r + right}px ${b}px ${l + left}px` })
      const { width, height } = getComputedStyle(copy)
      return { w: parseFloat(width), h: parseFloat(height) }
    }
    let size: TextSize & { h: number }
    if (!body.wrap) size = measure(0, 0)
    else {
      let at = shape?.box.h ?? 0
      let sides = (shape && frameOfText(shape, shape.box.w, at)) ?? [0, 0, 0, 0]
      size = { h: measure(sides[0], sides[2]).h }
      for (let i = 0; shape && i < 12; i++) {
        const next = heightFor(shape, shape.box.w, size.h)
        if (next === undefined) break
        const then = frameOfText(shape, shape.box.w, next) ?? [0, 0, 0, 0]
        if (Math.abs(then[0] - sides[0]) + Math.abs(then[2] - sides[2]) < 0.25) break
        // (two heights whose lines ask for one another: the taller of them holds the text)
        if (i > 6 && next < at) break
        at = next
        sides = then
        size = { h: measure(sides[0], sides[2]).h }
      }
    }
    copy.remove()
    return size
  }

  private async drainCommits() {
    while (this.commits.length) {
      const c = this.commits[0]
      if ('run' in c) {
        this.commits.shift()
        await c.run()
        continue
      }
      // (where its slide is now; -1: the slide is gone, and what was typed on it with it)
      const at = () => {
        const slides = this.client.info?.pptx?.slides
        return c.part && slides ? slides.findIndex((s) => s.path === c.part) : c.slide
      }
      const slide = at()
      if (slide < 0) {
        this.commits.shift()
        continue
      }
      let model: SlideModel | undefined
      const heard = this.heard
      try {
        model = await this.client.call('pptx.setText', slide, c.sid, c.specs, c.cell, c.step, c.size, c.was, c.back)
      } catch (e) {
        // Retain a failed snapshot for retry, including after the active shape changes: but not for ever. An edit the
        // worker refuses every time would fail every save from here on, the edits made after it never written.
        c.failed = (c.failed ?? 0) + 1
        if (c.failed >= MAX_COMMIT_TRIES) {
          this.commits.shift()
          // (what was never written is still to be said: the next write of the box is made of what this one was)
          const next = this.commits.find((x): x is Write => !('run' in x) && x.sid === c.sid && String(x.cell) === String(c.cell))
          if (next) Object.assign(next, { was: c.was, back: c.back && next.back })
          else if (this.sid === c.sid && String(this.cell) === String(c.cell)) this.base = c.was
        }
        this.written = ''
        throw e
      }
      this.commits.shift()
      // (its shape was deleted in the room meanwhile: there is no slide to draw anew, and the box, if it is still that
      // one, hears of it, see `retake`)
      if (!model) {
        this.waiting = true
        continue
      }
      const now = at()
      if (now >= 0) this.onCommitted?.(now, model)
      this.adopt(c.paras, c.sid, c.cell, model, heard === this.heard)
    }
  }

  /**
   * The paragraphs are drawn as the slide read after they were written shows them: bullets, numbers, sizes and margins
   * are the parser's to say. Nothing else changes but the size the toolbar says, which is the one drawn: what a key does
   * and what is written are as if nothing was read.
   * Only while they are still the ones written (an edit since is read back in its turn), and not while an input method
   * is composing in them: its end is an edit, and so read back too.
   */
  private adopt(sent: EPara[], sid: number, cell: [number, number] | undefined, model: SlideModel, alone: boolean) {
    const body = this.sid === sid && this.cell?.[0] === cell?.[0] && this.cell?.[1] === cell?.[1] ? textOf(model, sid, cell) : undefined
    // (others' text is in it, or was heard of since it was sent: the box takes the text once all is written)
    if (body && (model.merged || !alone)) {
      this.waiting = true
      return
    }
    if (body) this.known = said(body)
    if (this.sid < 0 || this.paras !== sent || this.input.isComposing) return
    const now = textOf(model, sid, cell)
    if (now?.paras.length !== sent.length) return
    this.fit = fitOf(now)
    const read = unshrunk(now)
    this.paras = sent.map((p, i) => ({ ...p, look: { para: read[i], pp: p.pp }, runs: viewed(p.runs, read[i].runs, read[i].lvl ?? 0) }))
    this.onChange?.()
    // (the toolbar's size is the one drawn)
    this.emitState(this.state())
  }

  // ---------------------------------------------------------------- formatting

  /**
   * Gives the selected text a format, run by run (`patch`): text and fields. A paragraph without any takes it on the
   * mark at its end; with only a caret it is for what is typed there next.
   */
  private restyle(patch: (p: EPara, r: RRun) => Patch) {
    const sel = this.input.sel()
    if (!sel) return
    if (collapsed(sel)) {
      this.lastCommand.forget()
      const here = this.input.placed(sel).a
      const p = this.para(here.pa)
      const at = lookTyped(this, here) ?? this.mark(p)
      // (with what was already chosen for what is typed here)
      const { s, d } = patch(p, this.pend ? { ...formatted(at, this.pend.s, this.pend.d), view: undefined } as ERun : at)
      this.pend = { s: { ...this.pend?.s, ...s }, d: { ...this.pend?.d, ...d }, at: here }
      this.input.restore(sel)
      this.emitState(this.state(sel))
      return
    }
    const [a, b] = ordered(this, sel)
    const pas = this.span(a.pa, b.pa)
    const marked = new Set(this.commandParas(sel))
    const fmt = (p: EPara) => (r: RRun) => {
      if (!formats(r)) return r
      const { s, d } = patch(p, r)
      return formatted(r, s, d)
    }
    const next = pas.map((pa, i) => {
      const p = this.para(pa)
      if (!p.runs.length) return marked.has(pa) ? { ...p, caret: fmt(p)(this.mark(p)) } : p
      return this.withRuns(p, mapRange(p.runs, i === 0 ? a.o : 0, i === pas.length - 1 ? b.o : plen(p.runs), fmt(p)))
    })
    this.replace(pas, next, sel, { label: 'format' })
  }

  format(s: Partial<RunStyle>, d: PRunSet) {
    // (underline switched on here is a single line: the kind the file had is not the one written)
    if (d.u !== undefined) s = { ...s, uStyle: undefined }
    this.restyle(() => ({ s, d }))
  }

  toggle(key: 'b' | 'i' | 'u' | 'strike') {
    const st = this.state()
    const on = !(st && st[key])
    this.format({ [key]: on }, { [key]: on })
  }

  /** `sz`: the size as the file counts it, before a box shrinks its text */
  setSize(sz: number) {
    this.format({ sz }, { sz })
  }
  /** each run one size larger or smaller than its own */
  stepSize(d: 1 | -1) {
    this.restyle((p, r) => {
      const sz = stepSize(fileSize(drawnStyle(p, r).sz ?? p.base.endSz), d)
      return { s: { sz }, d: { sz } }
    })
  }
  setColor(c: string | null) {
    // (a color set takes the place of a gradient and of no fill)
    this.format({ color: c ?? undefined, grad: undefined, hollow: undefined }, { color: c })
  }
  setFont(name: string) {
    this.format(everyScript(name), { font: name })
  }

  /**
   * The paragraphs a paragraph command (alignment, list, indent, line spacing) changes. A triple click, or Shift+↓ from
   * the start of a line, ends the selection at the start of the next paragraph: nothing of that one is selected. (All of
   * the text is, an empty last paragraph too.)
   */
  private commandParas(sel: Sel): string[] {
    const [a, b] = ordered(this, sel)
    const pas = this.span(a.pa, b.pa)
    return pas.length > 1 && !b.o && !this.input.selectingAll ? pas.slice(0, -1) : pas
  }

  setAlign(algn: TPara['algn']) {
    const sel = this.input.sel()
    if (!sel) return
    const pas = this.commandParas(sel)
    this.replace(pas, pas.map((pa) => ({ ...this.para(pa), algn, algnSet: true })), sel, { label: 'align' })
  }

  /** applies a paragraph-level change to the selected paragraphs */
  private paraOp(fn: (p: EPara) => EPara, label: string, list?: 'bullet' | 'number' | 'none') {
    const sel = this.input.sel()
    if (!sel) return
    const pas = this.commandParas(sel)
    if (list && pas.every((pa) => bulletOf(this.para(pa)) === list)) return
    const next = pas.map((pa) => fn(this.para(pa)))
    // (nothing changes: that is no step to undo)
    if (next.every((p, i) => p === this.para(pas[i]))) return
    this.replace(pas, next, sel, { label })
  }

  /** Host API setter; the built-in toolbar retains toggleBullet. */
  setList(kind: 'bullet' | 'number' | null) {
    const next = kind ?? 'none'
    this.paraOp((p) => this.listed(p, next), 'bullet', next)
  }

  /** switching a list off leaves a paragraph that is in none as it is, its indents too */
  private listed(p: EPara, kind: 'bullet' | 'number' | 'none'): EPara {
    return kind === 'none' && bulletOf(p) === 'none' ? p : { ...p, pp: listPp(p, { bullet: kind }) }
  }

  toggleBullet(kind: 'bullet' | 'number') {
    const st = this.state()
    const next = st?.bullet === kind ? 'none' : kind
    this.paraOp((p) => this.listed(p, next), 'bullet')
  }

  indentLevel(d: 1 | -1) {
    this.paraOp((p) => {
      const lvl = Math.max(0, Math.min(8, lvlOf(p) + d))
      return lvl === lvlOf(p) ? p : { ...p, pp: { ...p.pp, lvl } }
    }, 'indent')
  }

  /**
   * Tab / Shift+Tab: the level of a list item, and of paragraphs selected whole or several at once (the keys of the
   * Increase / Decrease indent buttons), the next / previous cell in a table. Within a list item Tab is a level only
   * with the caret at its start: anywhere else it types a tab, as in other text, where Shift+Tab does nothing.
   */
  tab(sel: Sel, shift: boolean): boolean {
    if (this.cell) {
      this.onCellMove?.(shift ? -1 : 1, 'end')
      return true
    }
    const items = this.commandParas(sel).filter((pa) => bulletOf(this.para(pa)) !== 'none')
    const paras = holdsParas(this, sel)
    if (!items.length && !paras) return shift
    if (!shift && !paras && !(collapsed(sel) && !sel.a.o)) return false
    this.indentLevel(shift ? -1 : 1)
    return true
  }

  /** whether the caret `sel` is at the start (-1) or the end (1) of all the text */
  private atEnd(sel: Sel, d: 1 | -1): boolean {
    return d < 0 ? !Number(sel.a.pa) && !sel.a.o : Number(sel.a.pa) === this.paras.length - 1 && sel.a.o === plen(this.para(sel.a.pa).runs)
  }

  /** ← at the start of a cell's text, → at its end: the cell before and after */
  arrow(sel: Sel, dir: 1 | -1): boolean {
    if (!this.cell || !this.atEnd(sel, dir)) return false
    this.onCellMove?.(dir, dir > 0 ? 'start' : 'end')
    return true
  }

  /** ↑ on the first line of a cell's text, ↓ on its last: the cell above and below */
  arrowLine(sel: Sel, dir: 1 | -1): boolean {
    if (!this.cell) return false
    // turned text: which way ↑ and ↓ go in it is up to the browser, so only the two ends of the text are certain
    if (this.body?.vert) {
      if (!this.atEnd(sel, dir)) return false
      this.onCellMove?.(dir, dir > 0 ? 'start' : 'end', true)
      return true
    }
    if (Number(sel.a.pa) !== (dir < 0 ? 0 : this.paras.length - 1) || !this.onEdgeLine(dir)) return false
    this.onCellMove?.(dir, dir > 0 ? 'start' : 'end', true)
    return true
  }

  /**
   * Whether the caret is on the first line (-1) or the last (1) of its paragraph. Where the caret is at a soft wrap, its
   * offset and its rectangle do not say which of the two lines it is on: the browser is asked for the end of its line
   * that way, which is then an end of the paragraph or not.
   */
  private onEdgeLine(dir: 1 | -1): boolean {
    const root = this.input.root
    const s = root && getSel(root)
    const node = s?.focusNode
    if (!s || !node) return false
    const off = s.focusOffset
    const way = dir < 0 ? 'backward' : 'forward'
    s.modify('move', way, 'lineboundary')
    const at = this.input.readSel()?.f
    const edge = !!at && at.o === (dir < 0 ? 0 : plen(this.para(at.pa).runs))
    // the caret is put back, on its own side of a wrap: the other end of the line is it if it was there
    if (s.focusNode !== node || s.focusOffset !== off) {
      s.modify('move', dir < 0 ? 'forward' : 'backward', 'lineboundary')
      if (s.focusNode !== node || s.focusOffset !== off) s.collapse(node, off)
    }
    return edge
  }

  setLineSpacing(x: number) {
    this.paraOp((p) => ({ ...p, pp: { ...p.pp, lnPct: x } }), 'spacing')
  }

  setHighlight(c: string | null) {
    this.format({ hl: c ?? undefined }, { hl: c })
  }

  toggleBaseline(kind: 'sup' | 'sub') {
    const cur = this.state()?.baseline ?? 0
    const v = kind === 'sup' ? (cur > 0 ? 0 : 30) : cur < 0 ? 0 : -25
    this.format({ baseline: v || undefined }, { baseline: v || null })
  }

  /** Takes away what was set on the text itself: it looks as its level, style and layout give it */
  clearFormat() {
    this.restyle((p, r) => {
      const { sym: _sym, math: _math, ...s } = styleOf(drawn(p).base.plain ?? { sz: p.base.endSz })
      // (a link keeps its own look: underlined, in the link color)
      if (linked(r) !== undefined) {
        delete s.u
        delete s.color
      }
      return { s, d: { ...UNSET, clear: true } }
    })
  }

  /** the text that is selected, a run at a time: a field too, not a line break or an equation */
  private *lettersIn(sel: Sel): Generator<RunStyle> {
    const [a, b] = ordered(this, sel)
    for (let i = Number(a.pa); i <= Number(b.pa); i++) {
      const from = i > Number(a.pa) ? 0 : a.o
      const to = i < Number(b.pa) ? Infinity : b.o
      let end = 0
      for (const r of this.paras[i]?.runs ?? []) {
        const at = end
        end += rlen(r)
        if (end <= from || at >= to || !formats(r)) continue
        if (r.t !== 'text' || /[^\n]/.test(r.text!.slice(Math.max(0, from - at), to - at))) yield (r.s ?? {}) as RunStyle
      }
    }
  }

  /** of a selection of empty paragraphs what is typed in each (see `restyle`) */
  private marksIn(sel: Sel): RunStyle[] {
    const empty = this.commandParas(sel).map((pa) => this.para(pa)).filter((p) => !p.runs.length)
    return empty.map((p) => (this.mark(p).s ?? {}) as RunStyle)
  }

  state(sel = this.input.sel()): PptxFormat | null {
    if (!sel || this.sid < 0) return null
    sel = this.input.placed(sel)
    const [a] = ordered(this, sel)
    const p = this.para(a.pa)
    if (!p) return null
    // (the run the selection starts with, a field as any other)
    const [before, after] = splitRuns(p.runs, a.o)
    const run = (collapsed(sel) ? lookTyped(this, a) : (after.find(formats) ?? [...before].reverse().find(formats))) ?? this.mark(p)
    const set = collapsed(sel) ? this.pend?.s : undefined
    const s = { ...((run.s ?? {}) as RunStyle), ...set }
    // The size is the one on screen without the shrinking of its box: as the file counts it
    const drawnSize = set?.sz ?? drawnStyle(p, run).sz
    return {
      b: !!s.b,
      i: !!s.i,
      u: !!s.u,
      strike: !!s.strike,
      sz: drawnSize && fileSize(drawnSize),
      color: s.color,
      font: s.font,
      algn: p.algn,
      hl: s.hl,
      baseline: s.baseline,
      bullet: bulletOf(p),
      lvl: lvlOf(p),
      lnPct: p.pp?.lnPct ?? p.base.lnPct,
      link: linkHref(collapsed(sel) ? p.runs[spanAt(p.runs, a.o)?.[0] ?? -1] : run),
      ...(!collapsed(sel) && (sharedMarks(this.lettersIn(sel)) ?? sharedMarks(this.marksIn(sel)))),
    }
  }

  /** Holds the selection for a link that is asked for: `setLink` puts it there. False: there is none. */
  holdLink(): boolean {
    const sel = this.input.sel()
    if (!sel || this.sid < 0) return false
    const [a, f] = ordered(this, sel)
    this.held = { sel, text: collapsed(sel) ? this.linkAt(sel.a) : { a, f } }
    return true
  }

  /** The link is not asked for any more; the caret goes back to where it was (`back`). `gone`: what it was for is no more. */
  letGo(gone?: boolean) {
    const { held } = this
    this.held = null
    if (gone && held) this.onHeldGone?.()
    return held?.sel
  }

  /** the text of the link at a caret */
  private linkAt(at: Sel['a']): Sel | undefined {
    const { runs } = this.para(at.pa)
    const span = spanAt(runs, at.o)
    if (!span) return undefined
    const o = plen(runs.slice(0, span[0]))
    return { a: { pa: at.pa, o }, f: { pa: at.pa, o: o + plen(span.map((i) => runs[i])) } }
  }

  /**
   * Links the selected text to `url` (as typed: `site.test` too), or takes its links off (null). A caret in a link means
   * all of that link; elsewhere the address is put in as text. While a dialog asks for it, the text is the one held
   * (`holdLink`). False: nothing changed (the text has this link already).
   */
  setLink(url: string | null): boolean {
    const held = this.held
    const at = held?.sel ?? this.input.sel()
    if (!at || this.sid < 0 || !this.para(at.a.pa) || !this.para(at.f.pa)) return false
    const was = this.state(held?.text ?? at)?.link
    const to = url === null ? null : url === was ? url : typedHref(url, was)
    if (to !== null && (!safeHref(to) || to[0] === '#')) throw new Error('This link cannot be used: a presentation takes web, mail and phone links, and files by a relative path')
    const text = held ? held.text : collapsed(at) ? this.linkAt(at.a) : at
    if (!text) {
      if (to === null) return false
      const p = this.para(at.a.pa)
      const there = lookTyped(this, at.a) ?? this.mark(p)
      opInsertRuns(this, at, [[this.pastedRun(p, there, { t: 'text', text: url!.trim(), d: { link: to } })]], { label: 'link' })
      return true
    }
    const [a, b] = ordered(this, text)
    const pas = this.span(a.pa, b.pa)
    let changed = false
    const next = pas.map((pa, i) => {
      const p = this.para(pa)
      if (!p.runs.length) return p
      const plain = drawn(p).base.plain
      const put = (r: RRun): RRun => {
        if (!formats(r) || r.lk === (to === null ? undefined : `url:${to}`)) return r
        changed = true
        const { lk: _, ...rest } = r
        // (the look of a link is its deck's: what the slide says once it is read again, see `adopt`)
        return { ...formatted(rest as RRun, to === null ? { u: !!plain?.u, color: plain?.color } : { u: true, uStyle: undefined }, { link: to }), ...(to === null ? {} : { lk: `url:${to}` }) }
      }
      return this.withRuns(p, mapRange(p.runs, i === 0 ? a.o : 0, i === pas.length - 1 ? b.o : plen(p.runs), put))
    })
    if (!changed) return false
    this.replace(pas, next, at, { label: 'link' })
    return true
  }

  onSelection(sel: Sel | null) {
    if (sel && this.pend && !this.input.composingAt(this.pend.at) && (sel.a.pa !== this.pend.at.pa || sel.a.o !== this.pend.at.o)) this.pend = null
    this.emitState(sel ? this.state(sel) : null)
  }

  shortcut?: (e: KeyboardEvent) => boolean
}
