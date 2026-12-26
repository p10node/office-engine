/**
 * A Word paragraph laid out without a browser (#30's `exact` layout, for the PDF of #48): its runs measured in the
 * host's font files, its lines broken as Word breaks them (tab stops and their leaders, indents, justification,
 * line spacing rules, list markers, pictures in line), each line drawn as glyph runs. Lengths are px (1/96 in).
 *
 * Three steps: `measurePara` (async: fonts, pictures, text boxes), `breakPara` (where lines end, for a width and the
 * room floats leave), `drawLine` (the commands of one line at its place on the page).
 */
import type { Font } from '../../font/font'
import { composedAt } from '../../font/text'
import { stdCode, stdFont, stdWidth } from '../../draw/stdfont'
import { parseColor, rectPath } from '../../draw/path'
import type { DrawItem, Rgba, Seg, StdFont } from '../../draw/types'
import { openHref } from '../../url'
import { highlight, languageOf } from '../../syntax'
import type { Block, Inline, ListMarker, NoteRef, Paragraph, PTab, RunStyle, TabLeader } from '../types'
import type { Env, FieldValues } from './env'

export const PX = 96 / 72
const BLACK: Rgba = { r: 0, g: 0, b: 0, a: 1 }
/** Word's default tab stops: every half inch */
export const DEFAULT_TAB = 36 * PX
/** Helvetica's line metrics, for text no font file serves (as Arial's) */
const STD = { ascent: 0.905, descent: 0.212, gap: 0.033 }

/** a measured piece of a run: glyphs from one font, positions in px, clusters in the run's text */
interface Piece {
  font: Font | StdFont
  glyphs: number[]
  advances: number[]
  dx?: number[]
  dy?: number[]
  clusters: number[]
  from: number
  to: number
  order: 'asc' | 'desc' | null
  synthetic?: { bold?: boolean; italic?: boolean }
}

/** a run of text in one style, measured */
export interface TextSeg {
  k: 'text'
  text: string
  /** the drawn size (px): smaller for superscript and subscript and small capitals */
  size: number
  /** raised (px) */
  rise: number
  color: Rgba
  pieces: Piece[]
  /** for each UTF-16 unit, how far it moves the pen (a ligature's width goes to its first character) */
  adv: Float64Array
  /** 1 where a cluster starts */
  starts: Uint8Array
  /** the line metrics Word takes the line's height from (px, of the size the text is set in) */
  asc: number
  desc: number
  gap: number
  underline?: { kind: string; pos: number; th: number; color: Rgba }
  strike?: { n: 1 | 2; pos: number; th: number }
  highlight?: Rgba
  href?: string
  note?: NoteRef
  /** the absolute position tab its first tab is */
  ptab?: PTab
  /** the widths of the leader characters, for tabs */
  leaders?: Partial<Record<TabLeader, { glyph: number; adv: number; font: Font | StdFont }>>
  /** the list marker */
  marker?: boolean
  /** right-to-left text (Hebrew, Arabic…): its glyphs are drawn from right to left (an odd `lvl`) */
  rtl?: boolean
  /** the embedding level of text of a paragraph with right-to-left text: 0 and 2 run left to right, 1 right to left */
  lvl?: number
}

/** a picture, a chart, a text box in the line: drawn by itself */
export interface ObjSeg {
  k: 'obj'
  w: number
  /** above the baseline (its height: it stands on the baseline) */
  asc: number
  draw(x: number, baseline: number, out: DrawItem[]): void
  href?: string
  /** its embedding level where the paragraph's directions were resolved (as a text's `lvl`): it stands with the text around it */
  lvl?: number
}

export type PSeg = TextSeg | ObjSeg

/** a floating object anchored in the paragraph: placed by the page flow */
export interface FloatObj {
  /** the inline it was */
  inl: Extract<Inline, { t: 'img' | 'box' | 'shape' }>
  w: number
  h: number
  draw(x: number, y: number, out: DrawItem[]): void
}

export interface MPara {
  p: Paragraph
  segs: PSeg[]
  floats: FloatObj[]
  /** the metrics of an empty paragraph's line (its mark) */
  empty: { asc: number; desc: number; gap: number }
  /** the indents, px: from the start side of the paragraph (left; right in a right-to-left one), from its end side, the first line's more */
  indL: number
  indR: number
  indFirst: number
  /** the same from the page's left and right edges, without the first line's: the sides swapped in a right-to-left paragraph */
  padL: number
  padR: number
  /** tab stops (px from the text margin), set by the paragraph */
  tabs: { pos: number; a: string; ld?: TabLeader }[]
  /** the field values the paragraph was measured with (measured again when they change) */
  key: string
  /** for each bookmark of the paragraph, the segment it stands before */
  bm?: number[]
}

/** where text is set on a line: from `x` (px from the text margin), `w` wide, the line's top at `top` */
export interface Room {
  x: number
  w: number
  top: number
}

export interface TabW {
  w: number
  ld?: TabLeader
}

export interface Pos {
  s: number
  i: number
}

export interface Line {
  from: Pos
  to: Pos
  /** from the paragraph's content top (lines are below one another; a float may push one down) */
  top: number
  h: number
  /** the baseline, from the line's top */
  base: number
  /** where its text starts (px from the text margin) and the room it has */
  x: number
  w: number
  /** the width of what is drawn, trailing spaces left out */
  inked: number
  /** the tabs of the line: their widths and leaders by `s:i` */
  tabs: Map<string, TabW>
  /** the paragraph ends on it, or a line break: not stretched when justified (a break is, as in Word) */
  last: boolean
  notes: NoteRef[]
}

/**
 * Characters that are strong right to left: the blocks of the right-to-left scripts (Hebrew, Arabic, Syriac, Thaana, N'Ko,
 * Samaritan, Mandaic…; their presentation forms), those of the supplementary planes (Phoenician, Adlam, Mende Kikakui,
 * Arabic mathematical symbols…), and the marks U+200F and U+061C. Every test of a direction goes by these ranges.
 */
const RTL_RANGES: [number, number][] = [[0x590, 0x8ff], [0x200f, 0x200f], [0xfb1d, 0xfdff], [0xfe70, 0xfeff], [0x10800, 0x10fff], [0x1e800, 0x1efff]]
const isRtlCp = (cp: number) => cp >= 0x590 && RTL_RANGES.some(([a, b]) => cp >= a && cp <= b)
/** text with a right-to-left character in it (a surrogate pair is one character: the `u` flag) */
const RTL = new RegExp(`[${RTL_RANGES.map(([a, b]) => `\\u{${a.toString(16)}}-\\u{${b.toString(16)}}`).join('')}]`, 'u')
const isDigitCp = (cp: number) => (cp >= 0x30 && cp <= 0x39) || (cp >= 0x660 && cp <= 0x669) || (cp >= 0x6f0 && cp <= 0x6f9)

/**
 * The direction of each UTF-16 unit of `text` by the basic rules of the Unicode bidirectional algorithm (no explicit
 * embeddings): 1 for right-to-left letters, 2 for numbers (digits with `. , : / -` between them: drawn left to right, but
 * after right-to-left text standing in its sequence), 0 for the rest. A number after left-to-right text is left to
 * right; a neutral (space, punctuation) between two of one direction goes the way they do, otherwise the way of the
 * paragraph (`base`: 1 when it is right to left). The two units of a surrogate pair go alike.
 */
function resolveBidi(text: string, base: 0 | 1): Uint8Array {
  const n = text.length
  // 0 left to right, 1 right to left, 2 number, 3 neutral
  const cls = new Uint8Array(n).fill(3)
  let prev = 3
  for (let i = 0; i < n; ) {
    const cp = text.codePointAt(i)!
    const w = cp > 0xffff ? 2 : 1
    let c: number
    if (isDigitCp(cp)) c = 2
    else if (isRtlCp(cp)) c = 1
    else if ((cp >= 0x41 && cp <= 0x5a) || (cp >= 0x61 && cp <= 0x7a) || cp === 0x200e) c = 0
    else if (cp < 0xaa) c = 3
    // (a mark goes the way of the letter it is on)
    else c = cp >= 0x300 && /\p{M}/u.test(String.fromCodePoint(cp)) ? prev : /\p{L}/u.test(String.fromCodePoint(cp)) ? 0 : 3
    for (let k = 0; k < w; k++) cls[i + k] = c
    prev = c
    i += w
  }
  // a separator between two digits is part of the number
  for (let i = 1; i + 1 < n; i++) if (cls[i] === 3 && cls[i - 1] === 2 && cls[i + 1] === 2 && '.,:/-'.includes(text[i])) cls[i] = 2
  // a number after left-to-right text (or at the start of a left-to-right paragraph) is left to right
  let strong: number = base
  for (let i = 0; i < n; i++) {
    if (cls[i] < 2) strong = cls[i]
    else if (cls[i] === 2 && strong === 0) cls[i] = 0
  }
  // neutrals: a number counts as right to left next to them
  const side = (c: number) => (c === 0 ? 0 : 1)
  for (let i = 0; i < n; ) {
    if (cls[i] !== 3) {
      i++
      continue
    }
    let j = i
    while (j < n && cls[j] === 3) j++
    const left = i > 0 ? side(cls[i - 1]) : base
    const right = j < n ? side(cls[j]) : base
    cls.fill(left === right ? left : base, i, j)
    i = j
  }
  return cls
}

/** the embedding level of text of direction `d` (see `resolveBidi`) in a paragraph of level `base` */
const levelOf = (d: number, base: 0 | 1) => (d === 1 ? 1 : d === 2 ? 2 : base ? 2 : 0)

/** where the directions of a text change (to tell whether text measured for other neighbours is still the same) */
function dirSig(d: Uint8Array): string {
  let out = sigs.get(d)
  if (out === undefined) {
    out = ''
    for (let i = 0; i < d.length; i++) if (i === 0 || d[i] !== d[i - 1]) out += `${i}:${d[i]};`
    sigs.set(d, out)
  }
  return out
}
/** (worked out once for directions that are kept: see `resolved`) */
const sigs = new WeakMap<Uint8Array, string>()

/**
 * Whether a paragraph's directions are resolved (`resolveBidi`): a right-to-left paragraph, or one with right-to-left
 * letters in its text. Asked each time the paragraph is measured (on each page, with page fields), so kept by paragraph.
 */
export function mixedDirections(p: Paragraph): boolean {
  if (p.ps.bidi) return true
  let v = rtlText.get(p)
  if (v === undefined) rtlText.set(p, (v = p.runs.some((x) => x.t === 'text' && RTL.test(x.text))))
  return v
}
const rtlText = new WeakMap<Paragraph, boolean>()
/** the directions a paragraph's text was last resolved to, and the texts of its fields then (they change by the page) */
const resolved = new WeakMap<Paragraph, { fields: string; dirs: Map<number, Uint8Array> }>()

/** the items of a line in the order they are drawn from the left: the reversals of the bidirectional algorithm's rule L2 */
function visualOrder<T>(items: T[], levels: number[]): T[] {
  let max = 0
  let minOdd = Infinity
  for (const l of levels) {
    if (l > max) max = l
    if (l & 1 && l < minOdd) minOdd = l
  }
  const out = items.slice()
  const lv = levels.slice()
  for (let l = max; l >= minOdd; l--) {
    for (let i = 0; i < out.length; ) {
      if (lv[i] < l) {
        i++
        continue
      }
      let j = i
      while (j < out.length && lv[j] >= l) j++
      out.splice(i, j - i, ...out.slice(i, j).reverse())
      lv.splice(i, j - i, ...lv.slice(i, j).reverse())
      i = j
    }
  }
  return out
}

/** appends a list to another one item by item (a spread of a long list would pass the runtime's limit of arguments) */
function add<T>(to: T[], from: T[]) {
  for (const x of from) to.push(x)
}

const isSpace = (c: string) => c === ' ' || c === '\u3000'
/** characters a line breaks around: CJK ideographs, kana, Hangul */
const isCjk = (cp: number) => (cp >= 0x2e80 && cp <= 0x9fff) || (cp >= 0xac00 && cp <= 0xd7af) || (cp >= 0xf900 && cp <= 0xfaff) || (cp >= 0xff00 && cp <= 0xffef) || (cp >= 0x20000 && cp <= 0x323af)
/** characters a CJK line does not start with (kinsoku), and does not end with */
const NO_START = new Set([...'、。，．・：；？！ー’”）〕］｝〉》」』】々ぁぃぅぇぉっゃゅょァィゥェォッャュョ…‥,.:;?!)]}%'])
const NO_END = new Set([...'‘“（〔［｛〈《「『【([{'])

/** a RunStyle's look as drawn: the size, the font, the colors (px) */
export function runLook(env: Env, s: RunStyle) {
  const size = (s.sz ?? env.size) * PX
  return { font: s.font ?? env.font, size, bold: !!s.b, italic: !!s.i, color: color(s.color) ?? BLACK }
}

export const color = (hex: string | undefined): Rgba | undefined => (hex ? (parseColor(hex) ?? undefined) : undefined)

function orderOf(clusters: number[]): 'asc' | 'desc' | null {
  let asc = true
  let desc = true
  for (let i = 1; i < clusters.length; i++) {
    if (clusters[i] < clusters[i - 1]) asc = false
    if (clusters[i] > clusters[i - 1]) desc = false
  }
  return asc ? 'asc' : desc ? 'desc' : null
}

type TextExtra = { href?: string; note?: NoteRef; ptab?: PTab; marker?: boolean; tc?: Inline['tc']; math?: boolean }

/**
 * Text in one style measured, one segment for each stretch of one direction (`dirs`: the directions of its units as the
 * paragraph's text gives them, else worked out from the text alone; `base`: the paragraph's level, 1 when it is right to left).
 */
async function measureText(env: Env, text: string, s: RunStyle, extra: TextExtra & { dirs?: Uint8Array; base?: 0 | 1 }): Promise<TextSeg[]> {
  const { dirs: given, base = 0, ...rest } = extra
  const dirs = given && given.length === text.length ? given : base || RTL.test(text) ? resolveBidi(text, base) : undefined
  if (!dirs) return measureOne(env, text, s, rest)
  const out: TextSeg[] = []
  for (let a = 0; a < text.length; ) {
    let b = a + 1
    while (b < text.length && dirs[b] === dirs[a]) b++
    add(out, await measureOne(env, text.slice(a, b), s, rest, levelOf(dirs[a], base)))
    a = b
  }
  return out
}

/** text of one direction in one style measured: its pieces in the fonts that serve it, the line metrics of the first */
async function measureOne(env: Env, text: string, s: RunStyle, extra: TextExtra, lvl?: number): Promise<TextSeg[]> {
  // small capitals: lower case letters as capitals of 4/5 the size (each stretch measured alone)
  if (s.smallCaps && !s.caps && /\p{Ll}/u.test(text)) {
    const out: TextSeg[] = []
    // (a letter's combining marks stay with it)
    for (const m of text.matchAll(/(?:\p{Ll}\p{M}*)+|[^\p{Ll}]+/gu)) {
      const lower = /\p{Ll}/u.test(m[0])
      add(out, await measureOne(env, lower ? m[0].toUpperCase() : m[0], lower ? { ...s, smallCaps: false, sz: (s.sz ?? env.size) * 0.8 } : { ...s, smallCaps: false }, extra, lvl))
    }
    return out
  }
  const look = runLook(env, s)
  const shown = s.caps ? text.toUpperCase() : text
  const sizeNominal = look.size
  const size = s.va ? sizeNominal * (2 / 3) : sizeNominal
  const rise = s.va === 'sup' ? sizeNominal * 0.33 : s.va === 'sub' ? -sizeNominal * 0.14 : 0
  const weight = s.b ? 700 : 400
  // character spacing as Word allows it (-1584 to 1584 pt)
  const spacing = s.spacing ? Math.max(-1584, Math.min(1584, s.spacing)) * PX : 0
  // (Word sets text without kerning or ligatures unless the document asks for them)
  const m = await env.fonts.measure({ text: shown, font: look.font, size, weight, italic: !!s.i, kerning: false, ligatures: false, letterSpacing: spacing })
  const adv = new Float64Array(shown.length)
  const starts = new Uint8Array(shown.length)
  const pieces: Piece[] = []
  let metrics: { asc: number; desc: number; gap: number; ul: [number, number]; st: [number, number] } | undefined
  for (const p of m.pieces) {
    if (p.font && p.run) {
      const k = size / p.font.unitsPerEm
      const r = p.run
      const clusters = r.clusters.map((c) => c + p.from)
      const advances = r.advances.map((a) => a * k)
      clusters.forEach((c, i) => ((adv[c] += advances[i]), (starts[c] = 1)))
      const synthetic = { bold: weight >= 600 && p.font.weight < 600, italic: !!s.i && !p.font.italic }
      pieces.push({
        font: p.font,
        glyphs: r.glyphs,
        advances,
        ...(r.dx.some((v) => v) || r.dy.some((v) => v) ? { dx: r.dx.map((v) => v * k), dy: r.dy.map((v) => v * k) } : {}),
        clusters,
        from: p.from,
        to: p.to,
        order: orderOf(clusters),
        ...(synthetic.bold || synthetic.italic ? { synthetic } : {}),
      })
      if (!metrics) {
        const lm = p.font.lineMetrics('word')
        const km = sizeNominal / p.font.unitsPerEm
        const fm = p.font.metrics
        metrics = {
          asc: lm.ascent * km, desc: lm.descent * km, gap: lm.lineGap * km,
          ul: [-fm.underlinePosition * (size / p.font.unitsPerEm), Math.max(fm.underlineThickness * (size / p.font.unitsPerEm), 0.5)],
          st: [fm.strikeoutPosition * (size / p.font.unitsPerEm), Math.max(fm.strikeoutSize * (size / p.font.unitsPerEm), 0.5)],
        }
      }
    } else {
      // no file: Helvetica, one code per character
      const font = stdFont(s.b, s.i)
      const glyphs: number[] = []
      const advances: number[] = []
      const clusters: number[] = []
      for (let i = p.from; i < p.to; ) {
        let cp = shown.codePointAt(i)!
        let next = i + (cp > 0xffff ? 2 : 1)
        // (a letter and its marks that Helvetica has as one character)
        const c = composedAt(shown, i)
        if (c && c.end <= p.to && c.text.length === 1 && stdCode(c.text.charCodeAt(0)) !== 0x3f) (cp = c.text.charCodeAt(0)), (next = c.end)
        const code = stdCode(cp)
        const w = (stdWidth(code, !!s.b) * size) / 1000 + spacing
        glyphs.push(code)
        advances.push(w)
        clusters.push(i)
        adv[i] += w
        starts[i] = 1
        i = next
      }
      if (/\S/.test(shown.slice(p.from, p.to))) env.missing(look.font)
      pieces.push({ font, glyphs, advances, clusters, from: p.from, to: p.to, order: 'asc' })
    }
  }
  metrics ??= { asc: STD.ascent * sizeNominal, desc: STD.descent * sizeNominal, gap: STD.gap * sizeNominal, ul: [size * 0.1, Math.max(size / 15, 0.5)], st: [size * 0.3, Math.max(size / 15, 0.5)] }
  // an equation's line is as high as its text, not as the math font's lines (whose room is for stacked formulas)
  if (extra.math) metrics = { ...metrics, asc: Math.min(metrics.asc, sizeNominal * 0.95), desc: Math.min(metrics.desc, sizeNominal * 0.3), gap: 0 }
  // tracked changes as the view shows them: inserted text underlined, deleted text struck through, in the author's color
  const tc = extra.tc
  const tcColor = tc ? (color(env.authorColor(tc.author)) ?? look.color) : undefined
  const fg = tcColor ?? look.color
  const u = s.u && s.u !== 'none' ? s.u : tc?.k === 'ins' ? 'single' : undefined
  const seg: TextSeg = {
    k: 'text',
    text: shown,
    size,
    rise,
    color: fg,
    pieces,
    adv,
    starts,
    asc: metrics.asc,
    desc: metrics.desc,
    gap: metrics.gap,
    ...(u ? { underline: { kind: u, pos: metrics.ul[0], th: metrics.ul[1], color: fg } } : {}),
    ...(s.strike || s.dstrike || tc?.k === 'del' ? { strike: { n: s.dstrike ? 2 : 1, pos: metrics.st[0], th: metrics.st[1] } } : {}),
    ...(s.hl || s.shd ? { highlight: color(s.hl ?? s.shd) } : {}),
    ...(extra.href ? { href: extra.href } : {}),
    ...(extra.note ? { note: extra.note } : {}),
    ...(extra.ptab ? { ptab: extra.ptab } : {}),
    ...(extra.marker ? { marker: true } : {}),
    ...(lvl !== undefined ? { lvl, ...(lvl & 1 ? { rtl: true } : {}) } : {}),
  }
  if (shown.includes('\t')) seg.leaders = await leaders(env, s, size)
  return [seg]
}

const LEADER_CHAR: Record<TabLeader, string> = { dot: '.', hyphen: '-', underscore: '_', middleDot: '·' }

const leaderCache = new WeakMap<Env, Map<string, TextSeg['leaders']>>()

/** the leader characters' glyphs in a run's font, for the tabs of the run */
async function leaders(env: Env, s: RunStyle, size: number): Promise<TextSeg['leaders']> {
  let cache = leaderCache.get(env)
  if (!cache) leaderCache.set(env, (cache = new Map()))
  const font = s.font ?? env.font
  const key = `${font}|${size}|${s.b ? 1 : 0}|${s.i ? 1 : 0}`
  const hit = cache.get(key)
  if (hit) return hit
  const out: NonNullable<TextSeg['leaders']> = {}
  for (const [k, ch] of Object.entries(LEADER_CHAR) as [TabLeader, string][]) {
    const m = await env.fonts.measure({ text: ch, font, size, weight: s.b ? 700 : 400, italic: !!s.i, kerning: false, ligatures: false })
    const p = m.pieces[0]
    if (p?.font && p.run?.glyphs.length) out[k] = { glyph: p.run.glyphs[0], adv: (p.run.advances[0] * size) / p.font.unitsPerEm, font: p.font }
    else {
      const code = stdCode(ch.codePointAt(0)!)
      out[k] = { glyph: code, adv: (stdWidth(code, !!s.b) * size) / 1000, font: stdFont(s.b, s.i) }
    }
  }
  cache.set(key, out)
  return out
}

/** the text a field shows, with the values of where it is */
export function fieldText(x: Extract<Inline, { t: 'field' }>, f: FieldValues): string {
  if (x.kind === 'PAGE') return f.page(x.instr)
  // (SECTIONPAGES is a NUMPAGES field whose instruction says so)
  return /^SECTIONPAGES\b/i.test(x.instr ?? '') ? f.sectionPages(x.instr) : f.pages(x.instr)
}

/**
 * The text each run of a late field's result shows, by run index: a result in several runs (of several looks) is the
 * field's whole text in its first run and nothing in the others once the field is worked out again; as it is when it
 * is not. Each field is worked out once (a pass over the runs).
 */
function lateTexts(p: Paragraph, f: FieldValues): Map<number, string> {
  const out = new Map<number, string>()
  const runs = p.runs
  for (let i = 0; i < runs.length; ) {
    const x = runs[i]
    if (x.t !== 'text' || !x.fld) {
      i++
      continue
    }
    let end = i + 1
    while (end < runs.length && runs[end].t === 'text' && (runs[end] as typeof x).fld === x.fld && (runs[end] as typeof x).fn === x.fn) end++
    const parts = runs.slice(i, end) as (typeof x)[]
    const value = f.late(x.fld, parts.map((r) => r.text).join(''))
    parts.forEach((r, k) => out.set(i + k, value === undefined ? r.text : k ? '' : value))
    i = end
  }
  return out
}

/** the field values a paragraph's text depends on (measured again when they change), and its late fields' texts */
function fieldKey(p: Paragraph, f: FieldValues): { key: string; late: Map<number, string> } {
  const late = lateTexts(p, f)
  let key = ''
  p.runs.forEach((x, i) => {
    if (x.t === 'field') key += fieldText(x, f) + '|'
    else if (x.t === 'text' && x.fld) key += late.get(i) + '|'
    else if (x.t === 'ref' && x.fld) key += (f.late(x.fld, x.text) ?? x.text) + '|'
    // (a text box's fields too: it is laid out with the paragraph's values)
    else if (x.t === 'box') key += '[' + blocksKey(x.blocks, f) + ']'
  })
  return { key, late }
}

/** the field values of blocks (a text box's, a table's) */
export function blocksKey(blocks: Block[], f: FieldValues, depth = 0): string {
  if (depth > 12) return ''
  let key = ''
  for (const b of blocks) {
    if (b.t === 'p') key += fieldKey(b, f).key
    else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) key += blocksKey(c.blocks, f, depth + 1)
  }
  return key
}

/**
 * Two measures of a paragraph (its field values changed) set its text the same: each piece as wide. Its lines then
 * break where they did, and are drawn with the new values.
 */
export function sameWidths(a: MPara, b: MPara): boolean {
  if (a.segs.length !== b.segs.length || a.floats.length !== b.floats.length) return false
  for (let k = 0; k < a.segs.length; k++) {
    const x = a.segs[k]
    const y = b.segs[k]
    if (x === y) continue
    if (x.k !== y.k) return false
    if (x.k === 'obj' || y.k === 'obj') {
      if ((x as ObjSeg).w !== (y as ObjSeg).w || (x as ObjSeg).asc !== (y as ObjSeg).asc) return false
      continue
    }
    if (x.text.length !== y.text.length || x.asc !== y.asc || x.desc !== y.desc) return false
    for (let i = 0; i < x.adv.length; i++) if (Math.abs(x.adv[i] - y.adv[i]) > 0.001 || x.starts[i] !== y.starts[i]) return false
  }
  return true
}

/** measured runs of a layout, by run */
const runCache = new WeakMap<Env, WeakMap<object, TextSeg[]>>()
/** measured runs of late fields of a layout, by run, with the text they were measured with */
const lateRuns = new WeakMap<Env, WeakMap<object, { text: string; segs: TextSeg[] }>>()

/** measured paragraphs of a layout (its fonts): by paragraph and the field values they show */
const mcache = new WeakMap<Env, WeakMap<Paragraph, Map<string, MPara>>>()

/** the bullets Helvetica has not, as those it has that look closest; any other becomes • */
const PLAIN_BULLET: Record<string, string> = { '◦': 'o', '○': 'o', '□': 'o', '❑': 'o', '➢': '>', '➔': '>', '⇨': '>', '→': '>' }

/** true when a declared font file serves every character of `text` in the font list `font` */
async function served(env: Env, text: string, font: string, s: RunStyle): Promise<boolean> {
  const m = await env.fonts.measure({ text, font, size: 1, weight: s.b ? 700 : 400, italic: !!s.i })
  return m.pieces.every((p) => p.font || !/\S/.test(text.slice(p.from, p.to)))
}

/**
 * A bulleted paragraph's marker as it can be set. Its own font list names the list's symbol font (Symbol, Wingdings),
 * whose codes are read as Unicode bullets: when no file of that list has the bullet, the paragraph's text fonts and then
 * every declared font are asked for it, and when none has it either it is one the built-in Helvetica has (never a `?`).
 */
async function bullet(env: Env, p: Paragraph, marker: ListMarker): Promise<ListMarker> {
  const { s } = marker
  const own = runLook(env, s).font
  const text = marker.text.trim()
  if (!text) return marker
  const texts = [...new Set([...p.runs.map((x) => ('s' in x ? x.s.font : undefined)), p.markFont, env.font])].filter((f): f is string => !!f && f !== own)
  // (found once for a bullet in these fonts: a list has the same one on every item, and each family asked is a file fetched)
  const key = [text, own, s.b ? 'b' : '', s.i ? 'i' : '', ...texts].join('\0')
  let known = bulletFonts.get(env)
  if (!known) bulletFonts.set(env, (known = new Map()))
  let found = known.get(key)
  if (!found) known.set(key, (found = bulletFont(env, text, own, texts, s)))
  const font = await found
  if (font === own) return marker
  if (font) return { ...marker, s: { ...s, font } }
  const plain = marker.text.replace(/\S/gu, (c) => (stdCode(c.codePointAt(0)!) === 0x3f && c !== '?' ? (PLAIN_BULLET[c] ?? '•') : c))
  return plain === marker.text ? marker : { ...marker, text: plain, s: { ...s, caps: false, smallCaps: false } }
}

/** the font lists bullets were found in, by layout */
const bulletFonts = new WeakMap<Env, Map<string, Promise<string | undefined>>>()

/** the font list a declared file serves the bullet `text` in: its own, with the text's fonts, or with one declared family; none: undefined */
async function bulletFont(env: Env, text: string, own: string, texts: string[], s: RunStyle): Promise<string | undefined> {
  if (await served(env, text, own, s)) return own
  // (a code of the private use area means what its own font says, and something else in any other)
  if (/[\uE000-\uF8FF]/.test(text)) return undefined
  let font = [own, ...texts].join(', ')
  if (await served(env, text, font, s)) return font
  // (one family at a time: a file is fetched only when it is asked)
  for (const family of env.fonts.declared()) {
    font = `${own}, "${family.replace(/"/g, '')}"`
    if (await served(env, text, font, s)) return font
  }
  return undefined
}

/** Measures a paragraph's runs (cached by paragraph, field values and the width text boxes are laid out in). */
export async function measurePara(env: Env, p: Paragraph, f: FieldValues): Promise<MPara> {
  const { key, late } = fieldKey(p, f)
  let byPara = mcache.get(env)
  if (!byPara) mcache.set(env, (byPara = new WeakMap()))
  let byKey = byPara.get(p)
  const hit = byKey?.get(key)
  if (hit && hit.key === key) return hit
  const ps = p.ps
  const segs: PSeg[] = []
  const floats: FloatObj[] = []
  // the runs whose text does not depend on where they are measured once a layout (a paragraph of page fields is
  // measured again on each page it is on: only its fields then)
  let runs = runCache.get(env)
  if (!runs) runCache.set(env, (runs = new WeakMap()))
  const cache = runs
  const once = async (x: object, fn: () => Promise<TextSeg[]>): Promise<TextSeg[]> => {
    let v = cache.get(x)
    if (!v) cache.set(x, (v = await fn()))
    return v
  }
  // (a late field's run: measured again only when the text it shows changes)
  const byText = async (x: object, text: string, fn: () => Promise<TextSeg[]>): Promise<TextSeg[]> => {
    const v = lateCache.get(x)
    if (v && v.text === text) return v.segs
    const segs = await fn()
    lateCache.set(x, { text, segs })
    return segs
  }
  const lateCache = lateRuns.get(env) ?? new WeakMap<object, { text: string; segs: TextSeg[] }>()
  lateRuns.set(env, lateCache)
  // the directions of the paragraph's text, worked out over all of it (a space between two runs goes the way both sides do)
  const base = ps.bidi ? 1 : 0
  let dirs = new Map<number, Uint8Array>()
  if (mixedDirections(p)) {
    // (the text of every run but its fields' is the same on every page: the directions are those of the last time
    // while the fields show the same)
    let fields = ''
    p.runs.forEach((x, ri) => {
      if (x.t === 'text' && x.fld) fields += `${ri}:${late.get(ri) ?? x.text}\0`
      else if (x.t === 'field') fields += `${ri}:${fieldText(x, f)}\0`
      else if (x.t === 'ref' && x.fld && !x.ptab) fields += `${ri}:${f.late(x.fld, x.text) ?? x.text}\0`
    })
    const known = resolved.get(p)
    if (known && known.fields === fields) dirs = known.dirs
    else {
      const parts: [number, string][] = []
      if (p.marker?.text) parts.push([-1, p.marker.text + (p.marker.tab ? '\t' : '')])
      p.runs.forEach((x, ri) => {
        if (x.t === 'text') parts.push([ri, (x.fld ? (late.get(ri) ?? x.text) : x.text).replace(/\u00ad/g, '')])
        else if (x.t === 'field') parts.push([ri, fieldText(x, f)])
        else if (x.t === 'ref') parts.push([ri, x.ptab ? '\t' : x.fld ? (f.late(x.fld, x.text) ?? x.text) : x.text])
        // (a picture or box; one that floats takes no room in the line)
        else if (!x.fl) parts.push([ri, '\uFFFC'])
      })
      const all = resolveBidi(parts.map((x) => x[1]).join(''), base)
      let at = 0
      for (const [ri, t] of parts) dirs.set(ri, all.subarray(at, (at += t.length)))
      resolved.set(p, { fields, dirs })
    }
  }
  /** a run's cache key: its text, and the directions it is measured with */
  const keyOf = (ri: number, text: string) => (dirs.size ? `${text}\0${base}${dirSig(dirs.get(ri) ?? new Uint8Array(0))}` : text)
  if (p.marker && p.marker.text) {
    add(segs, await once(p.marker, async () => {
      const m = p.lst === 'bullet' ? await bullet(env, p, p.marker!) : p.marker!
      return measureText(env, m.text + (m.tab ? '\t' : ''), m.s, { marker: true, dirs: dirs.get(-1), base })
    }))
  }
  const code = codeColors(p)
  let at = 0
  /** for each run, the segment it begins with */
  const segAt: number[] = []
  for (const [ri, x] of p.runs.entries()) {
    segAt.push(segs.length)
    const from = at
    at += x.t === 'text' ? x.text.length : 1
    switch (x.t) {
      case 'text': {
        if (!x.text) break
        const text = x.fld ? (late.get(ri) ?? x.text) : x.text
        if (!text) break
        // a code block's text in the colors of its language (a tracked change keeps its author's)
        if (code && !x.tc && !x.fld) {
          segs.push(
            ...(await once(x, async () => {
              const out: TextSeg[] = []
              for (const [a, b, c] of code(from, from + x.text.length)) add(out, await measureText(env, text.slice(a - from, b - from), c ? { ...x.s, color: c } : x.s, { href: linkOf(x.href), base }))
              return out
            })),
          )
          break
        }
        const measure = () => measureText(env, text.replace(/\u00ad/g, ''), x.s, { href: linkOf(x.href), tc: x.tc, dirs: dirs.get(ri), base })
        add(segs, await (x.fld || dirs.size ? byText(x, keyOf(ri, text), measure) : once(x, measure)))
        break
      }
      case 'field':
        add(segs, await measureText(env, fieldText(x, f), x.s, { tc: x.tc, dirs: dirs.get(ri), base }))
        break
      case 'ref': {
        const text = x.ptab ? '\t' : x.fld ? (f.late(x.fld, x.text) ?? x.text) : x.text
        const math = !!x.math || /^"Cambria Math"/.test(x.s.font ?? '')
        const measure = () => measureText(env, text, x.s, { ...(x.note ? { note: x.note } : {}), ...(x.ptab ? { ptab: x.ptab } : {}), tc: x.tc, math, dirs: dirs.get(ri), base })
        if (text) add(segs, await (x.fld || dirs.size ? byText(x, keyOf(ri, text), measure) : once(x, measure)))
        break
      }
      case 'img':
      case 'box':
      case 'shape': {
        const obj = await env.object(x, f)
        if (!obj) break
        if (x.fl) floats.push({ inl: x, w: obj.w, h: obj.h, draw: obj.draw })
        else {
          // (it stands in the line as the text around it does: its place in the paragraph's text was given a direction)
          const d = dirs.get(ri)?.[0]
          segs.push({ k: 'obj', w: obj.w, asc: obj.h, draw: (x0, base, out) => obj.draw(x0, base - obj.h, out), ...(x.t === 'img' && linkOf(x.href) ? { href: linkOf(x.href) } : {}), ...(d !== undefined ? { lvl: levelOf(d, base) } : {}) })
        }
        break
      }
    }
  }
  // an empty paragraph is one line of its mark's size
  const markLook = runLook(env, { sz: p.markSz, font: p.markFont })
  const em = await env.fonts.measure({ text: ' ', font: markLook.font, size: markLook.size })
  const ef = em.pieces[0]?.font
  const elm = ef?.lineMetrics('word')
  const ek = ef ? markLook.size / ef.unitsPerEm : 0
  const empty = elm ? { asc: elm.ascent * ek, desc: elm.descent * ek, gap: elm.lineGap * ek } : { asc: STD.ascent * markLook.size, desc: STD.descent * markLook.size, gap: STD.gap * markLook.size }
  const out: MPara = {
    p,
    segs,
    floats,
    empty,
    indL: (ps.indL ?? 0) * PX,
    indR: (ps.indR ?? 0) * PX,
    indFirst: (ps.indFirst ?? 0) * PX,
    padL: (ps.bidi ? ps.indR ?? 0 : ps.indL ?? 0) * PX,
    padR: (ps.bidi ? ps.indL ?? 0 : ps.indR ?? 0) * PX,
    tabs: (ps.tabs ?? []).filter((t) => t.a !== 'clear').map((t) => ({ pos: t.pos * PX, a: t.a, ...(t.ld ? { ld: t.ld } : {}) })),
    key,
    ...(p.bm ? { bm: p.bm.map((_, i) => segAt[p.bmAt?.[i] ?? 0] ?? segs.length) } : {}),
  }
  if (!byKey) byPara.set(p, (byKey = new Map()))
  // (a paragraph shows a few field values at most: its page numbers)
  if (byKey.size > 8) byKey.clear()
  byKey.set(key, out)
  return out
}

/** the colors of a code block's tokens, as the view's light theme gives them */
const CODE_COLORS: Record<string, string> = {
  c: '#6a737d', k: '#8e3bc7', h: '#8e3bc7', s: '#1a7f37', o: '#c2410c', n: '#0b7a8a', a: '#0b57d0', t: '#b42318', m: '#8a5a00', f: '#2a51a8', y: '#a3236b',
}

/** a code block longer than this is drawn without colors (as in the view) */
const CODE_COLORED = 50_000

/**
 * A code paragraph's colors: for the text [a, b) of the paragraph (objects count as one character), its stretches
 * [from, to, color]; null for a paragraph that is not code of a known language.
 */
function codeColors(p: Paragraph): ((a: number, b: number) => [number, number, string | undefined][]) | null {
  if (p.code === undefined || !languageOf(p.code)) return null
  const text = p.runs.map((x) => (x.t === 'text' ? x.text : '\uFFFC')).join('')
  if (text.length > CODE_COLORED) return null
  const toks = highlight(p.code, text, CODE_COLORED)
  const starts: number[] = []
  let o = 0
  for (const t of toks) starts.push(o), (o += t[1].length)
  return (a, b) => {
    const out: [number, number, string | undefined][] = []
    toks.forEach(([cls, t], k) => {
      const s = Math.max(a, starts[k])
      const e = Math.min(b, starts[k] + t.length)
      if (e <= s) return
      const c = CODE_COLORS[cls]
      const last = out[out.length - 1]
      if (last && last[2] === c && last[1] === s) last[1] = e
      else out.push([s, e, c])
    })
    return out.length ? out : [[a, b, undefined]]
  }
}

/** a link's address as drawn: a web address, mail, or '#bookmark' */
function linkOf(href: string | undefined): string | undefined {
  if (!href) return undefined
  if (href.startsWith('#')) return href.length > 1 ? href : undefined
  return openHref(href)
}

/** the height and baseline of a line holding segs [from, to), by the paragraph's line spacing rule */
function lineHeight(m: MPara, from: Pos, to: Pos, empty: boolean): { h: number; base: number } {
  let asc = 0
  let desc = 0
  let gap = 0
  let obj = 0
  if (!empty) {
    forEachSeg(m, from, to, (s, a, b) => {
      if (s.k === 'obj') obj = Math.max(obj, s.asc)
      else if (b > a || s.text.length === 0) {
        asc = Math.max(asc, s.asc + Math.max(0, s.rise))
        desc = Math.max(desc, s.desc - Math.min(0, s.rise))
        gap = Math.max(gap, s.gap)
      }
    })
  }
  if (!asc && !desc) ({ asc, desc, gap } = m.empty)
  const natural = asc + desc + gap
  const ps = m.p.ps
  const rule = ps.lineRule ?? 'auto'
  let h: number
  if (!ps.line) h = Math.max(natural, obj + desc)
  else if (rule === 'exact') h = ps.line * PX
  else if (rule === 'atLeast') h = Math.max(ps.line * PX, natural, obj + desc)
  else h = Math.max(natural * ps.line, obj + desc)
  // the text stands at the bottom of its line: what the spacing adds is above it (Word)
  return { h, base: h - desc }
}

/** each seg's part of [from, to): `fn(seg, a, b)` (an object: a 0, b 1) */
export function forEachSeg(m: MPara, from: Pos, to: Pos, fn: (s: PSeg, a: number, b: number, si: number) => void) {
  for (let k = from.s; k <= to.s && k < m.segs.length; k++) {
    const s = m.segs[k]
    const len = s.k === 'obj' ? 1 : s.text.length
    const a = k === from.s ? from.i : 0
    const b = k === to.s ? to.i : len
    if (b > a) fn(s, a, b, k)
  }
}

const before = (a: Pos, b: Pos) => a.s < b.s || (a.s === b.s && a.i < b.i)

/** the line on which the text from segment `si` on begins (the breaks it begins with are passed over) */
export function lineFrom(m: MPara, lines: Line[], si: number): number {
  let at: Pos = { s: si, i: 0 }
  for (let s = si; s < m.segs.length; s++) {
    const seg = m.segs[s]
    let i = 0
    if (seg.k === 'text') while (i < seg.text.length && seg.text[i] === '\n') i++
    at = { s, i }
    if (seg.k !== 'text' || i < seg.text.length) break
    at = { s: s + 1, i: 0 }
  }
  const k = lines.findIndex((l) => before(at, l.to))
  return k < 0 ? Math.max(0, lines.length - 1) : k
}

/**
 * Breaks a measured paragraph into lines `width` px wide (the text margins of its column or cell). `room(top, h)` says
 * where the line at `top` may go when floats take some of the width (default: all of it, from 0).
 */
export function breakPara(m: MPara, width: number, room?: (top: number, h: number, first: boolean) => Room, from?: Pos): Line[] {
  const lines: Line[] = []
  const segs = m.segs
  const end: Pos = { s: segs.length, i: 0 }
  const lineH0 = lineHeight(m, { s: 0, i: 0 }, { s: Math.min(1, segs.length), i: 0 }, true).h
  let top = 0
  // (from a place in the text: the lines after a page break, laid out again)
  let start: Pos = from ?? { s: 0, i: 0 }
  // (a paragraph of nothing but objects that float is one empty line)
  if (!segs.length) {
    const r = room?.(0, lineH0, true) ?? { x: 0, w: width, top: 0 }
    const { h, base } = lineHeight(m, start, end, true)
    return [{ from: start, to: end, top: r.top, h, base, x: r.x, w: r.w, inked: 0, tabs: new Map(), last: true, notes: [] }]
  }
  for (let guard = 0; before(start, end) && guard < 1e6; guard++) {
    const first = lines.length === 0 && !from
    const indent = m.indL + (first ? m.indFirst : 0)
    const r0 = room ? room(top, lineH0, first) : { x: 0, w: width, top }
    top = r0.top
    // the line's room inside the text margins and the indents (in a right-to-left paragraph the first line's indent is at the right)
    const rtl = !!m.p.ps.bidi
    const lead = rtl ? m.padL : indent
    const left = Math.max(r0.x, 0) + (r0.x <= 0 ? lead : Math.max(0, lead - r0.x))
    const right = Math.min(r0.x + r0.w, width - (rtl ? indent : m.padR))
    const avail = Math.max(0, right - left)
    // (tab stops are worked out from the start of the text as the indents give it, as they always were)
    const pen = rtl ? Math.max(r0.x, 0) + (r0.x <= 0 ? indent : Math.max(0, indent - r0.x)) : left
    const ln = fill(m, start, pen, avail, first)
    const { h, base } = lineHeight(m, start, ln.to, false)
    const notes: NoteRef[] = []
    forEachSeg(m, start, ln.to, (s) => {
      if (s.k === 'text' && s.note) notes.push(s.note)
    })
    lines.push({ from: start, to: ln.to, top, h, base, x: left, w: avail, inked: ln.inked, tabs: ln.tabs, last: ln.last, notes })
    top += h
    start = ln.next
  }
  return lines
}

/** the width of what follows a tab up to the next tab, line break or the end (to the decimal point for a decimal tab) */
function following(m: MPara, at: Pos, decimal: boolean): number {
  let w = 0
  for (let k = at.s; k < m.segs.length; k++) {
    const s = m.segs[k]
    if (s.k === 'obj') {
      w += s.w
      continue
    }
    for (let i = k === at.s ? at.i : 0; i < s.text.length; i++) {
      const c = s.text[i]
      if (c === '\t' || c === '\n' || c === '\r') return w
      if (decimal && (c === '.' || c === ',') && /\d/.test(s.text[i + 1] ?? '')) return w
      w += s.adv[i]
    }
  }
  return w
}

/** where a tab at `x` (px from the text margin) goes: its stop, alignment and leader */
function tabStop(m: MPara, x: number, first: boolean, avail: number, left: number, ptab?: PTab): { pos: number; a: string; ld?: TabLeader } {
  if (ptab) {
    const [a, b] = ptab.indent ? [m.indL, left + avail] : [0, left + avail + m.indR]
    return { pos: ptab.a === 'center' ? (a + b) / 2 : ptab.a === 'right' ? b : a, a: ptab.a, ld: ptab.ld }
  }
  const set = m.tabs.find((t) => t.pos > x + 0.01)
  // a hanging indent is a stop too: the text after a tab on the first line starts where the other lines do
  const hang = first && m.indFirst < 0 && x < m.indL - 0.01 ? m.indL : Infinity
  if (set && set.pos <= hang) return set
  if (hang < Infinity) return { pos: hang, a: 'left' }
  return { pos: (Math.floor((x + 0.01) / DEFAULT_TAB) + 1) * DEFAULT_TAB, a: 'left' }
}

/**
 * Fills one line from `start`: the last break opportunity that fits, or inside a word longer than the line. Tabs are
 * worked out as the pen reaches them.
 */
function fill(m: MPara, start: Pos, left: number, avail: number, first: boolean): { to: Pos; next: Pos; inked: number; tabs: Map<string, TabW>; last: boolean } {
  const segs = m.segs
  let x = 0
  let inked = 0
  /** the line's tabs so far (a break opportunity keeps how many it had) */
  const tabs: [string, TabW][] = []
  /** after the last break opportunity */
  let brk: { pos: Pos; inked: number; tabs: number } | null = null
  let any = false
  for (let k = start.s; k < segs.length; k++) {
    const s = segs[k]
    if (s.k === 'obj') {
      if (any && x + s.w > avail + 0.01) {
        const at = brk ?? { pos: { s: k, i: 0 }, inked, tabs: tabs.length }
        return { to: at.pos, next: at.pos, inked: at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false }
      }
      x += s.w
      inked = x
      any = true
      brk = { pos: { s: k + 1, i: 0 }, inked, tabs: tabs.length }
      continue
    }
    const t = s.text
    let ptabUsed = false
    for (let i = k === start.s ? start.i : 0; i < t.length; i++) {
      const c = t[i]
      if (c === '\n' || c === '\r') return { to: { s: k, i }, next: { s: k, i: i + 1 }, inked, tabs: new Map(tabs), last: true }
      // (inside a cluster: no break)
      if (i > 0 && !s.starts[i] && c !== '\t') {
        x += s.adv[i]
        inked = x
        continue
      }
      if (c === '\t') {
        const ptab = !ptabUsed && s.ptab ? s.ptab : undefined
        ptabUsed = true
        const pen = left + x
        const stop = tabStop(m, pen, first, avail, left, ptab)
        let w = Math.max(0, stop.pos - pen)
        if (stop.a === 'center' || stop.a === 'right' || stop.a === 'decimal') {
          const seg = following(m, { s: k, i: i + 1 }, stop.a === 'decimal')
          w = Math.max(0, w - (stop.a === 'center' ? seg / 2 : seg))
        }
        // a stop past the line's end: the tab ends the line's text there (Word lets a right tab stand past the margin)
        if (stop.a === 'left' && x + w > avail + 0.01 && any) {
          const at = brk ?? { pos: { s: k, i }, inked, tabs: tabs.length }
          if (brk) return { to: at.pos, next: at.pos, inked: at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false }
        }
        tabs.push([`${k}:${i}`, stop.ld ? { w, ld: stop.ld } : { w }])
        x += w
        inked = x
        any = true
        brk = { pos: { s: k, i: i + 1 }, inked, tabs: tabs.length }
        continue
      }
      const cp = t.codePointAt(i)!
      const w = s.adv[i]
      if (isSpace(c)) {
        x += w
        any = true
        const next = t[i + 1]
        if (next === undefined || !isSpace(next)) brk = { pos: { s: k, i: i + 1 }, inked, tabs: tabs.length }
        continue
      }
      // a break before an ideograph (not before a character a line does not start with)
      if (isCjk(cp) && any && !NO_START.has(c) && !NO_END.has(prevChar(segs, k, i))) brk = { pos: { s: k, i }, inked, tabs: tabs.length }
      if (x + w > avail + 0.01 && any) {
        const at = brk ?? (inked > 0 ? { pos: { s: k, i }, inked, tabs: tabs.length } : null)
        if (at) return { to: at.pos, next: skipSpaces(segs, at.pos), inked: at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false }
      }
      x += w
      inked = x
      any = true
      // after hyphens and dashes, and after ideographs, a line can end
      if ((c === '-' || c === '\u2010' || c === '\u2013' || c === '\u2014' || c === '/') && /\w/.test(prevChar(segs, k, i))) brk = { pos: { s: k, i: i + 1 }, inked, tabs: tabs.length }
      else if (isCjk(cp) && !NO_END.has(c)) {
        const nx = t[i + 1] ?? nextChar(segs, k + 1)
        if (!NO_START.has(nx)) brk = { pos: { s: k, i: i + 1 }, inked, tabs: tabs.length }
      }
    }
  }
  const to: Pos = { s: segs.length, i: 0 }
  return { to, next: to, inked, tabs: new Map(tabs), last: true }
}

function prevChar(segs: PSeg[], k: number, i: number): string {
  for (let kk = k; kk >= 0; kk--) {
    const s = segs[kk]
    if (s.k !== 'text') return ''
    const j = kk === k ? i - 1 : s.text.length - 1
    if (j >= 0) return s.text[j]
  }
  return ''
}

function nextChar(segs: PSeg[], k: number): string {
  for (let kk = k; kk < segs.length; kk++) {
    const s = segs[kk]
    if (s.k !== 'text') return ''
    if (s.text.length) return s.text[0]
  }
  return ''
}

/** spaces at the start of the next line are left on the line before (as Word hangs them past the margin) */
function skipSpaces(segs: PSeg[], p: Pos): Pos {
  let { s, i } = p
  while (s < segs.length) {
    const seg = segs[s]
    if (seg.k !== 'text') break
    while (i < seg.text.length && isSpace(seg.text[i])) i++
    if (i < seg.text.length) break
    s++
    i = 0
  }
  return { s, i }
}

const cmp = (a: Pos, b: Pos) => a.s - b.s || a.i - b.i

/**
 * Draws a line: (x0, y0) is the paragraph's text margin at its content top, the alignment the paragraph's. A justified
 * line (not the paragraph's last) gives the room left to its spaces after its last tab, not to those that end it.
 */
export function drawLine(m: MPara, ln: Line, x0: number, y0: number, out: DrawItem[]) {
  const rtl = !!m.p.ps.bidi
  const a0 = m.p.ps.align ?? 'left'
  // (left and right are the start and the end of the paragraph, as Word reads them: in a right-to-left paragraph the
  // start is at the right, which is where one of no alignment of its own begins)
  const align = rtl ? (a0 === 'left' ? 'right' : a0 === 'right' ? 'left' : a0) : a0
  const extra = Math.max(0, ln.w - ln.inked)
  let x = x0 + ln.x + (align === 'center' ? extra / 2 : align === 'right' ? extra : 0)
  const baseline = y0 + ln.top + ln.base
  let lastTab: Pos = { s: -1, i: 0 }
  let inkEnd: Pos = ln.from
  forEachSeg(m, ln.from, ln.to, (s, a, b, si) => {
    if (s.k === 'obj') inkEnd = { s: si, i: 1 }
    else
      for (let i = a; i < b; i++) {
        if (s.text[i] === '\t') lastTab = { s: si, i }
        if (!isSpace(s.text[i]) && s.text[i] !== '\n') inkEnd = { s: si, i: i + 1 }
      }
  })
  const stretchy = (si: number, i: number) => cmp({ s: si, i }, lastTab) > 0 && cmp({ s: si, i }, inkEnd) < 0
  let spaces = 0
  // (a distributed paragraph stretches its last line too, as the viewer's `text-align-last: justify`)
  if (align === 'distribute' || (align === 'justify' && !(ln.last && isParaEnd(m, ln)))) {
    forEachSeg(m, ln.from, ln.to, (s, a, b, si) => {
      if (s.k === 'text') for (let i = a; i < b; i++) if (s.text[i] === ' ' && stretchy(si, i)) spaces++
    })
  }
  const stretch = spaces ? extra / spaces : 0
  // the line's runs in the order they are drawn: a right-to-left paragraph's from its end (its runs' own order kept)
  let parts: [PSeg, number, number, number][] = []
  forEachSeg(m, ln.from, ln.to, (s, a, b, si) => void parts.push([s, a, b, si]))
  // (right-to-left text, and numbers and left-to-right text in it, stand in the order the bidirectional algorithm gives)
  const base = rtl ? 1 : 0
  if (rtl || parts.some(([s]) => s.lvl)) {
    // (the spaces that end the line stand at the paragraph's end of it, whatever text they follow)
    const ordered: typeof parts = []
    const levels: number[] = []
    let trail = 0
    for (const part of parts) {
      const [s, a, b, si] = part
      const own = s.lvl !== undefined ? s.lvl : base
      const cut = s.k === 'obj' || si < inkEnd.s ? b : si > inkEnd.s ? a : Math.min(b, Math.max(a, inkEnd.i))
      if (cut > a) ordered.push([s, a, cut, si]), levels.push(own)
      if (cut < b) {
        ordered.push([s, cut, b, si]), levels.push(base)
        if (s.k === 'text') for (let i = cut; i < b; i++) trail += s.adv[i]
      }
    }
    parts = visualOrder(ordered, levels)
    // (in a right-to-left paragraph they hang out at the left)
    if (rtl) x -= trail
  }
  for (const [s, a, b, si] of parts) {
    if (s.k === 'obj') {
      s.draw(x, baseline, out)
      if (s.href) out.push({ t: 'link', x, y: baseline - s.asc, w: s.w, h: s.asc, url: s.href })
      x += s.w
      continue
    }
    x = emit(out, s, a, b, x, baseline, (i) => (stretch && s.text[i] === ' ' && stretchy(si, i) ? stretch : 0), ln, si)
  }
}

const isParaEnd = (m: MPara, ln: Line) => ln.to.s >= m.segs.length

/** the glyphs of a piece standing for text in [a, b), in drawing order */
function glyphIndices(p: Piece, a: number, b: number): number[] {
  const cl = p.clusters
  const out: number[] = []
  // the first index where `pred` holds, by halving (it holds from there on)
  const first = (pred: (c: number) => boolean) => {
    let lo = 0
    let hi = cl.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (pred(cl[mid])) hi = mid
      else lo = mid + 1
    }
    return lo
  }
  if (p.order === 'asc') {
    for (let i = first((c) => c >= a); i < cl.length && cl[i] < b; i++) out.push(i)
    return out
  }
  if (p.order === 'desc') {
    // (right to left from a shaper: the clusters go down)
    for (let i = first((c) => c < b); i < cl.length && cl[i] >= a; i++) out.push(i)
    return out
  }
  cl.forEach((c, i) => c >= a && c < b && out.push(i))
  return out
}

/** draws `s.text[a, b)` from the pen at `x` on `baseline`; returns where the pen ends */
function emit(out: DrawItem[], s: TextSeg, a: number, b: number, x: number, baseline: number, extraAt: (i: number) => number, ln: Line, si: number): number {
  const mark = out.length
  const y = baseline - s.rise
  const startX = x
  // where the run's ink ends on the line (trailing spaces are not underlined)
  let inkEnd = x
  // the pieces follow one another through the text: the first in [a, b) found by halving (a run of many pieces is
  // not walked whole for each of its lines)
  let lo = 0
  let hi = s.pieces.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (s.pieces[mid].to > a) hi = mid
    else lo = mid + 1
  }
  let end = lo
  while (end < s.pieces.length && s.pieces[end].from < b) end++
  for (let k = lo; k < end; k++) {
    // (right-to-left text: its pieces too go from the last to the first)
    const p = s.pieces[s.rtl ? end - 1 - (k - lo) : k]
    const from = Math.max(a, p.from)
    const to = Math.min(b, p.to)
    if (to <= from) continue
    const indices = glyphIndices(p, from, to)
    const glyphs: number[] = []
    const advances: number[] = []
    const clusters: number[] = []
    const dx: number[] = []
    const dy: number[] = []
    let px = x
    const flush = () => {
      if (!glyphs.length) return
      // right-to-left text: the same glyphs and widths, drawn from the last to the first
      // (a shaper's glyphs are in drawing order already)
      if (s.rtl && p.order === 'asc') {
        glyphs.reverse()
        advances.reverse()
        clusters.reverse()
        if (p.dx) dx.reverse(), dy.reverse()
      }
      const first = clusters[0]
      const last = clusters[clusters.length - 1]
      const text = s.text.slice(Math.min(first, last), Math.max(first, last) + 1)
      // (a cluster of two units: its whole text)
      const endAt = clusterEnd(s, Math.max(first, last), to)
      const t = s.text.slice(Math.min(first, last), endAt)
      if (s.color.a > 0 && /\S/.test(text)) {
        out.push({
          t: 'text',
          x: px,
          y,
          size: s.size,
          font: p.font,
          glyphs: [...glyphs],
          advances: [...advances],
          ...(p.dx ? { dx: [...dx], dy: [...dy] } : {}),
          text: t,
          clusters: clusters.map((c) => c - Math.min(first, last)),
          fill: s.color,
          ...(p.synthetic ? { synthetic: p.synthetic } : {}),
        })
      }
      glyphs.length = advances.length = clusters.length = dx.length = dy.length = 0
    }
    for (const i of indices) {
      const c = p.clusters[i]
      const ch = s.text[c]
      if (ch === '\t') {
        flush()
        const tab = ln.tabs.get(`${si}:${c}`)
        const w = tab?.w ?? 0
        if (tab?.ld) leader(out, s, tab.ld, x, w, y)
        x += w
        px = x
        inkEnd = x
        continue
      }
      if (ch === '\n' || ch === '\r') continue
      const adv = p.advances[i] + extraAt(c)
      if (!glyphs.length) px = x
      glyphs.push(p.glyphs[i])
      advances.push(adv)
      clusters.push(c)
      if (p.dx) dx.push(p.dx[i]), dy.push(p.dy![i])
      x += adv
      if (!isSpace(ch)) inkEnd = x
    }
    flush()
  }
  const w = x - startX
  const wInk = inkEnd - startX
  if (w > 0) {
    const top = y - s.asc
    const h = s.asc + s.desc
    if (s.highlight) out.splice(mark, 0, { t: 'path', d: rectPath(startX, baseline - s.asc - Math.max(0, s.rise), w, h), fill: { t: 'color', color: s.highlight } })
    if (s.underline && wInk > 0) out.push(...underline(s, startX, y, wInk))
    if (s.strike && wInk > 0) {
      const st = s.strike
      if (st.n === 2) {
        out.push({ t: 'path', d: rectPath(startX, y - st.pos - st.th * 1.5, wInk, st.th), fill: { t: 'color', color: s.color } })
        out.push({ t: 'path', d: rectPath(startX, y - st.pos + st.th * 0.5, wInk, st.th), fill: { t: 'color', color: s.color } })
      } else out.push({ t: 'path', d: rectPath(startX, y - st.pos - st.th / 2, wInk, st.th), fill: { t: 'color', color: s.color } })
    }
    if (s.href) out.push({ t: 'link', x: startX, y: top, w, h, url: s.href })
  }
  return x
}

function clusterEnd(s: TextSeg, c: number, to: number): number {
  let e = c + 1
  while (e < to && !s.starts[e]) e++
  return e
}

/** the leader of a tab from x, w wide: its characters, the last ending a little before the text after it */
function leader(out: DrawItem[], s: TextSeg, ld: TabLeader, x: number, w: number, y: number) {
  const g = s.leaders?.[ld]
  if (!g || g.adv <= 0 || s.color.a <= 0) return
  const n = Math.floor((w - g.adv * 0.5) / g.adv)
  if (n <= 0 || n > 2000) return
  const ch = LEADER_CHAR[ld]
  out.push({
    t: 'text', x: x + w - g.adv * 0.5 - n * g.adv, y, size: s.size, font: g.font,
    glyphs: Array<number>(n).fill(g.glyph), advances: Array<number>(n).fill(g.adv), text: ch.repeat(n), clusters: Array.from({ length: n }, (_, k) => k), fill: s.color,
  })
}

/** an underline of a kind (single, double, dotted, dashed, wavy, thick) under [x, x + w) */
function underline(s: TextSeg, x: number, y: number, w: number): DrawItem[] {
  const u = s.underline!
  const paint = { t: 'color' as const, color: u.color }
  const top = y + u.pos - u.th / 2
  const kind = u.kind
  const thick = /heavy|thick/i.test(kind) ? 2 : 1
  const th = u.th * thick
  if (kind === 'double') return [{ t: 'path', d: rectPath(x, top - th, w, th), fill: paint }, { t: 'path', d: rectPath(x, top + th, w, th), fill: paint }]
  if (/^(dotted|dottedHeavy|dash|dashedHeavy|dashLong|dashLongHeavy|dotDash|dashDotHeavy|dotDotDash|dashDotDotHeavy)$/.test(kind)) {
    const dash = /dot/i.test(kind) && !/dash/i.test(kind) ? [th, th * 2] : /long/i.test(kind) ? [th * 8, th * 3] : [th * 4, th * 3]
    const d: Seg[] = [{ k: 'M', x, y: top + th / 2 }, { k: 'L', x: x + w, y: top + th / 2 }]
    return [{ t: 'path', d, stroke: { paint, width: th, dash } }]
  }
  if (/wav/i.test(kind)) {
    const d: Seg[] = [{ k: 'M', x, y: top }]
    // (at most 2,000 waves a line: a wide run is not a path of millions of segments)
    const step = Math.max(2, th * 3, w / 2000)
    for (let px = x, up = true; px < x + w; px += step, up = !up) d.push({ k: 'L', x: Math.min(px + step, x + w), y: top + (up ? -th : th) })
    return [{ t: 'path', d, stroke: { paint, width: th } }]
  }
  return [{ t: 'path', d: rectPath(x, top, w, th), fill: paint }]
}
