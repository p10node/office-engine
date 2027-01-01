/**
 * A Word paragraph laid out without a browser (#30's `exact` layout, for the PDF of #48): its runs measured in the
 * host's font files, its lines broken as Word breaks them (tab stops and their leaders, indents, justification,
 * line spacing rules, list markers, pictures in line), each line drawn as glyph runs. Lengths are px (1/96 in).
 *
 * Three steps: `measurePara` (async: fonts, pictures, text boxes), `breakPara` (where lines end, for a width and the
 * room floats leave), `drawLine` (the commands of one line at its place on the page).
 */
import type { Font } from '../../font/font'
import { mirrored, orderLine, resolveBidi, RTL } from '../../bidi'
import { around, type Around } from '../../font/joining'
import { composedAt, isHidden } from '../../font/text'
import { plainBullet, stdAdvance, stdCode, stdFont, stdWidth } from '../../draw/stdfont'
import { otherFonts, undrawn } from '../../draw/otherfont'
import { parseColor, rectPath } from '../../draw/path'
import type { DrawItem, Rgba, Seg, StdFont } from '../../draw/types'
import { autoInk, runFill } from '../../color'
import { openHref } from '../../url'
import { decimalAt } from '../../decimal'
import { cellDecimal } from '../cell-decimal'
import { awayLabel } from '../away'
import { served, servingFont, symbolFontOf, symbolText } from '../../draw/symbol'
import { isSymbolFont } from '../../symbol'
import { highlight, languageOf } from '../../syntax'
import { eaFont, gapsIn, gapWidth, inWord, isKorean, lineParts, ownFace, type EaMetrics } from '../east-asian'
import { isSectionPages } from '../sections'
import { effectOf, fontFeatures, type Effect } from '../charlook'
import { capitals, smallCapParts, smallCapSize } from '../capitals'
import { strips, WAVE, wavePath } from '../border-lines'
import type { Block, Border, Clear, Inline, ListMarker, NoteRef, Paragraph, ParaStyle, PTab, RunStyle, SymChar, TabLeader } from '../types'
import { over, type Env, type FieldValues } from './env'
import { Tagger, type ParaTags } from './tags'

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

/** no width, and no line ends at it (U+2060) */
const JOINER = '\u2060'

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
  /** those are of an East Asian font (`east-asian.ts`) */
  ea?: boolean
  /** text of a Korean document or run */
  ko?: boolean
  /** its font, as the run names it */
  font: string
  underline?: { kind: string; pos: number; th: number; color: Rgba }
  /** how much of `rise` is asked for by itself (w:position), px */
  pos?: number
  /** the box around it (w:bdr) */
  bdr?: Border
  /** the marks over or under its letters, of text so large (px) */
  marks?: { kind: NonNullable<RunStyle['em']>; size: number }
  fx?: Effect
  strike?: { n: 1 | 2; pos: number; th: number }
  highlight?: Rgba
  href?: string
  note?: NoteRef
  /** the absolute position tab its first tab is */
  ptab?: PTab
  /** what the line after a text wrapping break goes below, by the place of the break in the text */
  clears?: Record<number, Clear>
  /** the widths of the leader characters, for tabs */
  leaders?: Partial<Record<TabLeader, { glyph: number; adv: number; font: Font | StdFont }>>
  /** the list marker */
  marker?: boolean
  /** its language, where that is not the document's (a tagged PDF says it) */
  lang?: string
  /** right-to-left text (Hebrew, Arabic…): its glyphs are drawn from right to left (an odd `lvl`) */
  rtl?: boolean
  /** the embedding level of text of a paragraph with right-to-left text: 0 and 2 run left to right, 1 right to left */
  lvl?: number
}

const AWAY_INK = '#6a737d'

/**
 * The box of a picture that is not in the document, as the view draws it: its label on one line, cut with an ellipsis
 * where the line has no room for it. `size`: of the label, px.
 */
function awayBox(size: number, label: TextSeg[], dots: TextSeg[]): ObjSeg {
  const pad = size * 0.4
  const h = size * 1.35
  const width = (segs: TextSeg[]) => segs.reduce((n, s) => n + s.adv.reduce((a, b) => a + b, 0), 0)
  return {
    k: 'obj',
    w: width(label) + 2 * pad,
    // (its label stands on the line's baseline: the box reaches below it, where the text beside it has its descenders)
    asc: h * 0.75,
    draw: (x0, baseline, out, room = Infinity) => {
      const full = width(label) + 2 * pad
      const w = Math.min(full, room)
      const box = rectPath(x0, baseline - h * 0.75, w, h)
      out.push({ t: 'path', d: box, fill: { t: 'color', color: { r: 246, g: 247, b: 249, a: 1 } }, stroke: { paint: { t: 'color', color: { r: 184, g: 190, b: 198, a: 1 } }, width: 1 } })
      const none = { tabs: new Map() } as Line
      let x = x0 + pad
      const cut = w < full
      let left = cut ? w - 2 * pad - width(dots) : Infinity
      label.forEach((s, si) => {
        let b = 0
        while (b < s.text.length && left >= s.adv[b]) left -= s.adv[b++]
        // (a cluster is drawn whole or not at all)
        while (b > 0 && b < s.text.length && !s.starts[b]) b--
        if (b < s.text.length) left = 0
        if (b) x = emit(out, s, 0, b, x, baseline, () => 0, none, si)
      })
      if (cut) for (const s of dots) x = emit(out, s, 0, s.text.length, x, baseline, () => 0, none, 0)
    },
  }
}

/** between the text and the guide text of a ruby, in the list its measured parts are kept in */
const GUIDE: TextSeg = { k: 'text', text: '', font: '', size: 0, rise: 0, color: BLACK, pieces: [], adv: new Float64Array(0), starts: new Uint8Array(0), asc: 0, desc: 0, gap: 0 }

/** a text with the ascent and descent of its letters alone */
const bare = (s: TextSeg): TextSeg => (s.ea ? { ...s, ...ownFace(s) } : s)

/** text with its guide text over it (furigana, pinyin): as wide as the wider of the two, the other in the middle; no line ends in it */
function rubyBox(text: TextSeg[], guide: TextSeg[]): ObjSeg {
  const width = (segs: TextSeg[]) => segs.reduce((n, s) => n + s.adv.reduce((a, b) => a + b, 0), 0)
  const most = (segs: TextSeg[], k: 'asc' | 'desc' | 'gap') => Math.max(0, ...segs.map((s) => s[k]))
  const [wt, wg] = [width(text), width(guide)]
  const w = Math.max(wt, wg)
  // (the guide text stands on the letters, not on what an East Asian font adds to its lines)
  const [asc, desc] = [most(text.map(bare), 'asc'), most(guide.map(bare), 'desc')]
  // (raised or lowered text has its guide with it)
  const { rise = 0, pos = 0 } = text[0] ?? {}
  const draw = (segs: TextSeg[], x: number, y: number, out: DrawItem[]) => {
    segs.forEach((s, si) => (x = emit(out, s, 0, s.text.length, x, y, () => 0, { tabs: new Map() } as Line, si)))
  }
  return {
    k: 'obj',
    w,
    asc: asc + desc + most(guide.map(bare), 'asc') + rise,
    text: { asc: most(text, 'asc'), desc: most(text, 'desc'), gap: most(text, 'gap'), rise, pos },
    draw: (x, baseline, out) => {
      draw(text, x + (w - wt) / 2, baseline, out)
      draw(guide, x + (w - wg) / 2, baseline - rise - asc - desc, out)
    },
  }
}

/** a picture, a chart, a text box in the line: drawn by itself */
export interface ObjSeg {
  k: 'obj'
  w: number
  /** above the baseline (its height: it stands on the baseline) */
  asc: number
  /** `room`: the width of the line it stands on */
  draw(x: number, baseline: number, out: DrawItem[], room?: number): void
  href?: string
  /** it is text (with ruby over it): the metrics of that, which the line has as it has those of the text beside it */
  text?: { asc: number; desc: number; gap: number; rise: number; pos: number }
  bdr?: Border
  /** the language of its text, as a text's */
  lang?: string
  /** a picture, a chart, a shape or a text box (not a check box, nor a line across the page) */
  drawn?: boolean
  /** a picture or chart, with its description (a tagged PDF's Figure) */
  figure?: { alt?: string }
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
  /** how far a turned picture's frame reaches past the unturned one, left and above */
  lean?: [number, number]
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
  /** the decimal symbol of the document, where that says it */
  decimal?: string
  /** a justified line that ends with a line break is not stretched (`Env.breakShort`) */
  breakShort?: boolean
  /** the lines under and through text go on under the spaces a line ends with (`Env.ulTrail`) */
  ulTrail?: boolean
  /** the spaces of a justified line may be made narrower for one more word (`Env.modern`) */
  tighten?: boolean
  /** (see `Env.strict`) */
  strict?: boolean
  /** its lines are on a grid of so many px (`Env.grid`) */
  grid?: number
  /** the gaps between East Asian and other text (px): by segment, after which character of it */
  gaps?: Map<number, Map<number, number>>
  /** its Latin words are cut where the line ends, as its East Asian text (w:wordWrap 0) */
  cut?: boolean
  /** the field values the paragraph was measured with (measured again when they change) */
  key: string
  /** for each bookmark of the paragraph, the segment it stands before */
  bm?: number[]
  /** the soft hyphens, by the segment of the character before them */
  soft?: Map<number, Soft>
}

/** soft hyphens after characters of a segment: where they stand in its text, and the hyphen a line that ends at one shows */
interface Soft {
  at: Set<number>
  hyphen: TextSeg
  w: number
}

/** what `breakPara` asks where a line can go (`clear`: it comes after a text wrapping break) */
export type RoomAt = (top: number, h: number, first: boolean, clear?: Clear) => Room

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
  /** the space its spacing adds under the text: it may go past the foot of a page */
  below?: number
  /** where its text starts (px from the text margin) and the room it has */
  x: number
  w: number
  /** the width of what is drawn, trailing spaces left out */
  inked: number
  /** it is that much wider than its room, which its spaces are made narrower for (`TIGHT`) */
  tight?: boolean
  /** the tabs of the line: their widths and leaders by `s:i` */
  tabs: Map<string, TabW>
  /** the paragraph ends on it, or a line break: not stretched when justified (one that ends with a break is, unless the document says not to) */
  last: boolean
  /** the hyphen it ends with: it was broken at a soft hyphen */
  hyphen?: TextSeg
  notes: NoteRef[]
}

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
const resolved = new WeakMap<Paragraph, { fields: string; dirs: Map<number, Uint8Array>; joins: Map<number, Around> }>()

/** appends a list to another one item by item (a spread of a long list would pass the runtime's limit of arguments) */
function add<T>(to: T[], from: T[]) {
  for (const x of from) to.push(x)
}

const isSpace = (c: string) => c === ' ' || c === '\u3000'

const SOFT = '\u00ad'
/** a run's text as it is measured: without its soft hyphens (letters join and stand as if they were not there) */
const unsoft = (text: string) => text.replaceAll(SOFT, '')
/** where the soft hyphens of a run's text stand in the text measured */
function softAt(text: string): number[] {
  const out: number[] = []
  let at = 0
  const parts = text.split(SOFT)
  for (const part of parts.slice(0, -1)) out.push((at += part.length))
  return out
}
/** characters a line breaks around: CJK ideographs, kana, Hangul */
const isCjk = (cp: number) => (cp >= 0x2e80 && cp <= 0x9fff) || (cp >= 0xac00 && cp <= 0xd7af) || (cp >= 0xf900 && cp <= 0xfaff) || (cp >= 0xff00 && cp <= 0xffef) || (cp >= 0x20000 && cp <= 0x323af)
/** characters a CJK line does not start with (kinsoku), and does not end with */
const NO_START = new Set([...'、。，．・：；？！’”）〕］｝〉》」』】々…‥,.:;?!)]}%'])
/** nor with these, in a document that says so (`Env.strict`) */
const SMALL = new Set([...'ーぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ'])
const NO_END = new Set([...'‘“（〔［｛〈《「『【([{'])
/** the hyphens and dashes a line can end after, whatever stands before them (Word): not the slash, nor the no-break hyphen */
const DASHES = new Set('-\u05be\u2010\u2012\u2013\u2014\u058a')
/** what stays beside the hyphen or dash before it (Word) */
const WITH_DASH = new Set(')]}”’.,:;!?%‰°′″¢℃\u00a0')

/** a RunStyle's look as drawn: the size, the font, the colors (px) */
export function runLook(env: Env, s: RunStyle) {
  const size = (s.sz ?? env.size) * PX
  return { font: s.font ?? env.font, size, bold: !!s.b, italic: !!s.i, color: color(s.color) ?? color(env.ink) ?? color(autoInk(runFill(s) ?? env.behind)) ?? BLACK }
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

/** `ea`: the text is one part of `lineParts`, with these metrics (null: those of its font) */
type TextExtra = { around?: Around; href?: string; note?: NoteRef; ptab?: PTab; marker?: boolean; tc?: Inline['tc']; math?: boolean; ea?: EaMetrics | null; /** the size (pt) of the run these are small capitals of */ capsOf?: number }

/**
 * Text in one style measured, one segment for each stretch of one direction (`dirs`: the directions of its units as the
 * paragraph's text gives them, else worked out from the text alone; `base`: the paragraph's level, 1 when it is right to left).
 */
async function measureText(env: Env, text: string, s: RunStyle, extra: TextExtra & { dirs?: Uint8Array; base?: 0 | 1 }): Promise<TextSeg[]> {
  const { dirs: given, base = 0, around: outer, ...rest } = extra
  const dirs = given && given.length === text.length ? given : base || RTL.test(text) ? resolveBidi(text, base) : undefined
  if (!dirs) return measureOne(env, text, s, rest, undefined, outer)
  const out: TextSeg[] = []
  for (let a = 0; a < text.length; ) {
    let b = a + 1
    while (b < text.length && dirs[b] === dirs[a]) b++
    add(out, await measureOne(env, text.slice(a, b), s, rest, dirs[a], around(text, a, b, outer)))
    a = b
  }
  return out
}

/** text of one direction in one style measured: its pieces in the fonts that serve it, the line metrics of the first */
async function measureOne(env: Env, text: string, s: RunStyle, extra: TextExtra, lvl?: number, outer?: Around): Promise<TextSeg[]> {
  // the characters of other scripts, in their fonts and sizes
  const parts = extra.ea === undefined ? lineParts(text, s, env.font) : undefined
  if (parts) {
    const out: TextSeg[] = []
    for (const p of parts) add(out, await measureOne(env, text.slice(p.from, p.to), p.s, { ...extra, ea: p.ea ?? null }, lvl, around(text, p.from, p.to, outer)))
    return out
  }
  // small capitals: small letters, and spaces, as capitals of a smaller size (each stretch measured alone)
  if (s.smallCaps && !s.caps) {
    const full = s.sz ?? env.size
    const plain = { ...s, smallCaps: false }
    const small = { ...plain, sz: smallCapSize(full) }
    const out: TextSeg[] = []
    for (const p of smallCapParts(text)) {
      const t = text.slice(p.from, p.to)
      add(out, await measureOne(env, p.small ? capitals(t) : t, p.small ? small : plain, p.small ? { ...extra, capsOf: full } : extra, lvl, around(text, p.from, p.to, outer)))
    }
    if (out.length) return out
  }
  const look = runLook(env, s)
  const shown = s.caps ? capitals(text) : text
  const sizeNominal = look.size
  const size = s.va ? sizeNominal * (2 / 3) : sizeNominal
  // (the line, and what is drawn under and through the text, are those of the run)
  const lineSize = extra.capsOf ? extra.capsOf * PX : sizeNominal
  const barSize = s.va ? lineSize * (2 / 3) : lineSize
  const rise = (s.va === 'sup' ? lineSize * 0.33 : s.va === 'sub' ? -lineSize * 0.14 : 0) + (s.pos ?? 0) * PX
  const weight = s.b ? 700 : 400
  // character spacing as Word allows it (-1584 to 1584 pt)
  const spacing = (s.spacing ? Math.max(-1584, Math.min(1584, s.spacing)) * PX : 0) + (env.grid?.chars ?? 0)
  // (Word sets text without kerning or ligatures unless the document asks for them)
  const m = await env.fonts.measure({ text: shown, font: look.font, size, weight, italic: !!s.i, ...fontFeatures(s, lineSize / PX, shown), letterSpacing: spacing, ...(lvl !== undefined && lvl & 1 ? { rtl: true } : {}), ...(outer ? { around: outer } : {}) })
  // characters its fonts have not, in the font of another file that has them
  const others = await otherFonts(env.fonts, m, shown, look.font, { bold: !!s.b, italic: !!s.i })
  if (others) {
    const out: TextSeg[] = []
    for (const p of others) add(out, await measureOne(env, shown.slice(p.from, p.to), { ...s, font: p.font }, extra, lvl, around(shown, p.from, p.to, outer)))
    return out
  }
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
        const km = lineSize / p.font.unitsPerEm
        const fm = p.font.metrics
        metrics = {
          asc: lm.ascent * km, desc: lm.descent * km, gap: lm.lineGap * km,
          ul: [-fm.underlinePosition * (barSize / p.font.unitsPerEm), Math.max(fm.underlineThickness * (barSize / p.font.unitsPerEm), 0.5)],
          st: [fm.strikeoutPosition * (barSize / p.font.unitsPerEm), Math.max(fm.strikeoutSize * (barSize / p.font.unitsPerEm), 0.5)],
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
        const code = stdCode(lvl !== undefined && lvl & 1 ? mirrored(cp) : cp)
        const w = (stdAdvance(cp, code, !!s.b) * size) / 1000 + (isHidden(cp) ? 0 : spacing)
        glyphs.push(code)
        advances.push(w)
        clusters.push(i)
        adv[i] += w
        starts[i] = 1
        i = next
      }
      const own = shown.slice(p.from, p.to)
      const lost = undrawn(own)
      if (lost.length) env.missing(look.font, lost)
      if (/\S/.test(own) && lost.length < [...own].length) env.missing(look.font)
      pieces.push({ font, glyphs, advances, clusters, from: p.from, to: p.to, order: 'asc' })
    }
  }
  metrics ??= { asc: STD.ascent * lineSize, desc: STD.descent * lineSize, gap: STD.gap * lineSize, ul: [barSize * 0.1, Math.max(barSize / 15, 0.5)], st: [barSize * 0.3, Math.max(barSize / 15, 0.5)] }
  const ea = extra.math ? undefined : extra.ea
  if (ea) metrics = { ...metrics, asc: ea.asc * lineSize, desc: ea.desc * lineSize, gap: 0 }
  // an equation's line is as high as its text, not as the math font's lines (whose room is for stacked formulas)
  if (extra.math) metrics = { ...metrics, asc: Math.min(metrics.asc, sizeNominal * 0.95), desc: Math.min(metrics.desc, sizeNominal * 0.3), gap: 0 }
  // tracked changes as the view shows them: inserted text underlined, deleted text struck through, in the author's color
  const tc = extra.tc
  const tcColor = tc ? (color(env.authorColor(tc.author)) ?? look.color) : undefined
  const fx = effectOf(s)
  const fg = tcColor ?? color(fx?.ink) ?? look.color
  const u = s.u && s.u !== 'none' ? s.u : tc?.k === 'ins' ? 'single' : undefined
  const seg: TextSeg = {
    k: 'text',
    text: shown,
    font: look.font,
    size,
    rise,
    color: fg,
    pieces,
    adv,
    starts,
    asc: metrics.asc,
    desc: metrics.desc,
    gap: metrics.gap,
    ...(ea ? { ea: true } : {}),
    ...(isKorean(s.lang ?? env.lang) ? { ko: true } : {}),
    ...(u ? { underline: { kind: u, pos: metrics.ul[0], th: metrics.ul[1], color: tcColor ?? color(s.uc) ?? fg } } : {}),
    ...(s.pos ? { pos: s.pos * PX } : {}),
    ...(s.bdr ? { bdr: s.bdr } : {}),
    ...(s.em ? { marks: { kind: s.em, size } } : {}),
    ...(fx ? { fx } : {}),
    ...(s.strike || s.dstrike || tc?.k === 'del' ? { strike: { n: s.dstrike ? 2 : 1, pos: metrics.st[0], th: metrics.st[1] } } : {}),
    ...(s.hl || s.shd ? { highlight: color(s.hl ?? s.shd) } : {}),
    ...(extra.href ? { href: extra.href } : {}),
    ...(extra.note ? { note: extra.note } : {}),
    ...(extra.ptab ? { ptab: extra.ptab } : {}),
    ...(extra.marker ? { marker: true } : {}),
    // (a marker's style is the numbering's, not a run's read for its language)
    ...(s.lang && !extra.marker ? { lang: s.lang } : {}),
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

const rooms = new WeakMap<readonly string[], Map<string, number>>()

/** `segs` of run `x`, as wide as the widest of what it may come to show (`hold`): the rest is left empty after it */
async function roomed(env: Env, x: Extract<Inline, { t: 'text' | 'ref' }>, segs: TextSeg[]): Promise<TextSeg[]> {
  const last = segs[segs.length - 1]
  if (!x.hold || !last) return segs
  const width = (list: TextSeg[]) => list.reduce((w, s) => w + s.adv.reduce((a, b) => a + b, 0), 0)
  let byLook = rooms.get(x.hold)
  if (!byLook) rooms.set(x.hold, (byLook = new Map()))
  const look = JSON.stringify(x.s)
  let room = byLook.get(look)
  if (room === undefined) {
    room = 0
    for (const text of x.hold) room = Math.max(room, width(await measureText(env, text, x.s, {})))
    byLook.set(look, room)
  }
  const more = room - width(segs)
  const piece = last.pieces[last.pieces.length - 1]
  if (more <= 0 || !piece) return segs
  const adv = last.adv.slice()
  let i = adv.length - 1
  while (i > 0 && !last.starts[i]) i--
  adv[i] += more
  const advances = piece.advances.slice()
  advances[advances.length - 1] += more
  return [...segs.slice(0, -1), { ...last, adv, pieces: [...last.pieces.slice(0, -1), { ...piece, advances }] }]
}

/** the text a field shows, with the values of where it is */
export function fieldText(x: Extract<Inline, { t: 'field' }>, f: FieldValues): string {
  if (x.kind === 'PAGE') return f.page(x.instr)
  return isSectionPages(x.instr) ? f.sectionPages(x.instr) : f.pages(x.instr)
}

/**
 * The text each run of a late field's result shows, by run index: a result in several runs (of several looks) is the
 * field's whole text in its first run and nothing in the others once the field is worked out again; as it is when it
 * is not. Each field is worked out once (a pass over the runs).
 */
function lateTexts(p: Paragraph, f: FieldValues): Map<number, string> {
  const out = new Map<number, string>()
  const runs = p.runs
  // (the fields worked out already: what stands between two runs of one does not make it show twice)
  const done = new Set<string>()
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
    const key = `${x.fn}\0${x.fld}`
    const shown = x.fn !== undefined && done.has(key)
    if (value !== undefined) done.add(key)
    parts.forEach((r, k) => out.set(i + k, value === undefined ? r.text : k || shown ? '' : value))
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
  const font = await foundOnce(env, key, () => servingFont(env.fonts, text, own, texts, runLook(env, s)))
  if (font === own) return marker
  if (font) return { ...marker, s: { ...s, font } }
  const plain = plainBullet(marker.text)
  return plain === marker.text ? marker : { ...marker, text: plain, s: { ...s, caps: false, smallCaps: false } }
}

/** how far the symbol fonts go above the baseline (of the size), for a bullet of one whose file is not given: a line is as high as that font asks for, whichever draws the bullet */
const SYMBOL_ASCENT: Record<string, number> = { symbol: 1.0054, wingdings: 0.8989, 'wingdings 2': 0.8433, 'wingdings 3': 0.9277, webdings: 0.7998 }

/** a paragraph's marker, measured. A bullet of a symbol font is that font's own glyph where its file is given; copied from a PDF it is the sign it shows as all the same */
async function measureMarker(env: Env, p: Paragraph, extra: Parameters<typeof measureText>[3]): Promise<TextSeg[]> {
  const marker = p.marker!
  const set = (m: ListMarker) => measureText(env, m.text + (m.tab ? '\t' : ''), m.s, extra)
  if (p.lst !== 'bullet') return set(marker)
  const { sym, s } = marker
  if (!sym) return set(await bullet(env, p, marker))
  const shown = marker.text.trim()
  const glyph = String.fromCharCode(parseInt(sym.char, 16))
  const own = `"${sym.font}"`
  if (await foundOnce(env, [glyph, own, s.b ? 'b' : '', s.i ? 'i' : ''].join('\0'), async () => ((await served(env.fonts, glyph, own, runLook(env, s))) ? own : undefined)))
    return (await set({ ...marker, text: marker.text.replace(shown, glyph), s: { ...s, font: own } })).map((x) => ({ ...x, text: x.text.replace(glyph, shown) }))
  const asc = SYMBOL_ASCENT[sym.font!.toLowerCase()] * (s.sz ?? env.size) * PX
  return (await set(await bullet(env, p, marker))).map((x) => ({ ...x, asc, gap: 0 }))
}

/** the font lists bullets and symbols were found in, by layout */
const bulletFonts = new WeakMap<Env, Map<string, Promise<string | undefined>>>()

function foundOnce(env: Env, key: string, find: () => Promise<string | undefined>): Promise<string | undefined> {
  let known = bulletFonts.get(env)
  if (!known) bulletFonts.set(env, (known = new Map()))
  let found = known.get(key)
  if (!found) known.set(key, (found = find()))
  return found
}

/**
 * A symbol character as it can be set: by its own font when a file of that is there, as Word's PDF has it, else as the
 * Unicode character `text` it shows as, in the first declared font that has it.
 */
async function symbolIn(env: Env, text: string, s: RunStyle, { font, char }: SymChar): Promise<[string, RunStyle]> {
  const code = parseInt(char, 16)
  if (text === ' ' || !isSymbolFont(font) || (code > 0xff && code >> 8 !== 0xf0)) return [text, s]
  const glyph = String.fromCharCode(0xf000 | code)
  const own = `"${font}"`
  const look = runLook(env, s)
  const key = [glyph, own, look.font, s.b ? 'b' : '', s.i ? 'i' : ''].join('\0')
  const got = await foundOnce(env, key, async () => ((await served(env.fonts, glyph, own, look)) ? own : servingFont(env.fonts, text, look.font, [], look)))
  return [got === own ? glyph : text, got ? { ...s, font: got } : s]
}

/**
 * A check box of a form: its character where a font has it (then the look it is set in), else a box drawn as large: the
 * built-in fonts have none, and a form that prints `?` says nothing of what was ticked.
 */
async function formBox(env: Env, text: string, s: RunStyle): Promise<RunStyle | ObjSeg> {
  const look = runLook(env, s)
  const got = await foundOnce(env, [text, '', look.font, s.b ? 'b' : '', s.i ? 'i' : ''].join('\0'), () => servingFont(env.fonts, text, look.font, [], look))
  if (got) return { ...s, font: got }
  const w = look.size * 0.7
  const gap = look.size * 0.08
  return {
    k: 'obj', w: w + 2 * gap, asc: w,
    draw(x, base, out) {
      const [l, t] = [x + gap, base - w]
      const cross: Seg[] = text === '\u2612' ? [{ k: 'M', x: l + w * 0.2, y: t + w * 0.2 }, { k: 'L', x: l + w * 0.8, y: t + w * 0.8 }, { k: 'M', x: l + w * 0.8, y: t + w * 0.2 }, { k: 'L', x: l + w * 0.2, y: t + w * 0.8 }] : []
      out.push({ t: 'path', d: [...rectPath(l, t, w, w), ...cross], stroke: { paint: { t: 'color', color: look.color }, width: Math.max(0.5, look.size * (s.b ? 0.09 : 0.06)) } })
    },
  }
}

/** what `obj` draws, its first `width` px of it, and what reaches `past` px beyond its frame */
function cut(obj: NonNullable<Awaited<ReturnType<Env['object']>>>, width: number, past = 0): typeof obj {
  return {
    w: width,
    h: obj.h,
    draw(x, y, out) {
      const items: DrawItem[] = []
      obj.draw(x, y, items)
      out.push({ t: 'group', clip: rectPath(x - past, y - past, width + 2 * past, obj.h + 2 * past), items })
    },
  }
}

/** Measures a paragraph's runs (cached by paragraph, field values and the width text boxes are laid out in). */
export async function measurePara(on: Env, p: Paragraph, f: FieldValues, room?: number): Promise<MPara> {
  const env = over(on, p.ps.shd)
  const fields = fieldKey(p, f)
  const late = fields.late
  // (a horizontal rule is as wide as the room it is measured for)
  const key = p.runs.some((x) => x.t === 'shape' && x.rule) ? `${fields.key}~${room}` : fields.key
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
  /** for each run with letters of another next to them that they join with */
  let joins = new Map<number, Around>()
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
    if (known && known.fields === fields) ({ dirs, joins } = known)
    else {
      const parts: [number, string][] = []
      if (p.marker?.text) parts.push([-1, p.marker.text + (p.marker.tab ? '\t' : '')])
      p.runs.forEach((x, ri) => {
        if (x.t === 'text') parts.push([ri, unsoft(x.fld ? (late.get(ri) ?? x.text) : x.text)])
        else if (x.t === 'field') parts.push([ri, fieldText(x, f)])
        else if (x.t === 'ref' && x.note && !x.text) parts.push([ri, JOINER])
        else if (x.t === 'ref') parts.push([ri, x.ptab ? '\t' : x.fld ? (f.late(x.fld, x.text) ?? x.text) : x.text])
        // (a picture or box; one that floats takes no room in the line)
        else if (!x.fl) parts.push([ri, '\uFFFC'])
      })
      const whole = parts.map((x) => x[1]).join('')
      const all = resolveBidi(whole, base)
      let at = 0
      for (const [ri, t] of parts) {
        const near = around(whole, at, at + t.length)
        if (near) joins.set(ri, near)
        dirs.set(ri, all.subarray(at, (at += t.length)))
      }
      resolved.set(p, { fields, dirs, joins })
    }
  }
  /** a run's cache key: its text, and the directions it is measured with */
  const keyOf = (ri: number, text: string) => (dirs.size ? `${text}\0${base}${dirSig(dirs.get(ri) ?? new Uint8Array(0))}\0${joins.get(ri)?.join('\0') ?? ''}` : text)
  // (how far the first line starts before its place, for a number that ends there or is centred on it)
  let early = 0
  if (p.marker && p.marker.text) {
    add(segs, await once(p.marker, () => measureMarker(env, p, { marker: true, dirs: dirs.get(-1), around: joins.get(-1), base })))
    if (p.marker.jc) {
      for (const s of segs) if (s.k === 'text') for (let i = 0; i < s.text.length; i++) if (s.text[i] !== '\t') early += s.adv[i]
      // (the space of w:suff is after the number)
      const last = segs[segs.length - 1]
      if (!p.marker.tab && last?.k === 'text' && last.text.endsWith(' ')) early -= last.adv[last.text.length - 1]
      if (p.marker.jc === 'center') early /= 2
    }
  }
  const code = codeColors(p)
  let at = 0
  /** for each run, the segment it begins with */
  const segAt: number[] = []
  const soft = new Map<number, Soft>()
  /** the soft hyphens of a run, `ats` characters after the start of segment `si`: each kept with the character before it, whose look its hyphen has */
  const addSoft = async (si: number, ats: number[]) => {
    let k = si
    // (how many characters are before segment k)
    let from = 0
    for (const at of ats) {
      let own = k
      let n = at
      if (at) {
        for (let s = segs[k]; s?.k === 'text' && at - from > s.text.length; s = segs[++k]) from += s.text.length
        own = k
        n = at - from
      }
      // (it begins its run: the character before is of a run before)
      else for (own = si - 1; own >= 0 && segs[own].k === 'text' && !(n = (segs[own] as TextSeg).text.length); ) own--
      const s = segs[own]
      if (!n || s?.k !== 'text' || s.marker) continue
      let so = soft.get(own)
      if (!so) {
        let ri = segAt.length - 1
        while (segAt[ri] > own) ri--
        const x = p.runs[ri] as Inline | undefined
        if (!x || !('s' in x)) continue
        const [h] = await measureText(env, '-', x.s, { href: 'href' in x ? linkOf(x.href) : undefined, tc: x.tc })
        // (a PDF says that it is a soft one: who copies or searches the text has the word whole)
        so = { at: new Set(), hyphen: { ...h, text: SOFT, ...(s.lvl !== undefined ? { lvl: s.lvl } : {}), ...(s.rtl ? { rtl: true } : {}) }, w: h.adv[0] }
        soft.set(own, so)
      }
      so.at.add(n)
    }
  }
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
        // (text in a symbol font read as Unicode, from an RTF file: the font's own glyphs, where its file is there)
        const sym = symbolFontOf(x.s.font)
        const measure = async () => roomed(env, x, await measureText(env, unsoft(sym ? await symbolText(env.fonts, text, sym, runLook(env, x.s)) : text), x.s, { href: linkOf(x.href), tc: x.tc, dirs: dirs.get(ri), around: joins.get(ri), base }))
        add(segs, await (x.fld || dirs.size ? byText(x, keyOf(ri, text), measure) : once(x, measure)))
        if (text.includes(SOFT)) await addSoft(segAt[ri], softAt(text))
        break
      }
      case 'field':
        add(segs, await measureText(env, fieldText(x, f), x.s, { tc: x.tc, dirs: dirs.get(ri), around: joins.get(ri), base }))
        break
      case 'ref': {
        // a run with an alignment tab is kept as one object: here its text is set around its tabs, each of its kind
        if (x.ptab && x.text !== '\t') {
          const pieces = async () => {
            const out: TextSeg[] = []
            let k = 0
            for (const piece of x.text.split(/(\t)/)) {
              if (!piece) continue
              const ptab = piece !== '\t' ? undefined : x.tabs ? (x.tabs[k++] ?? undefined) : x.ptab
              add(out, await measureText(env, piece, x.s, { ...(ptab ? { ptab } : {}), tc: x.tc, base }))
            }
            return out
          }
          add(segs, await (dirs.size ? byText(x, keyOf(ri, x.text), pieces) : once(x, pieces)))
          break
        }
        const text = x.ptab ? '\t' : x.fld ? (f.late(x.fld, x.text) ?? x.text) : x.text
        if (x.ruby && text) {
          const { text: guide, s: look } = x.ruby
          const measure = async () => [...(await measureText(env, text, x.s, { tc: x.tc })), GUIDE, ...(await measureText(env, guide, look, { tc: x.tc }))]
          const all = await once(x, measure)
          const d = dirs.get(ri)?.[0]
          segs.push({ ...rubyBox(all.slice(0, all.indexOf(GUIDE)), all.slice(all.indexOf(GUIDE) + 1)), ...(x.s.bdr ? { bdr: x.s.bdr } : {}), ...(x.s.lang ? { lang: x.s.lang } : {}), ...(d !== undefined ? { lvl: d } : {}) })
          break
        }
        const math = !!x.math || !!x.eq
        const look = x.form && /^[\u2610\u2612]$/.test(text) ? await formBox(env, text, x.s) : x.s
        if ('k' in look) {
          const d = dirs.get(ri)?.[0]
          segs.push({ ...look, ...(d !== undefined ? { lvl: d } : {}) })
          break
        }
        const measure = async () => cleared(x.clears, await roomed(env, x, await measureText(env, ...(x.sym ? await symbolIn(env, text, x.s, x.sym) : ([text, look] as const)), { ...(x.note ? { note: x.note } : {}), ...(x.ptab ? { ptab: x.ptab } : {}), tc: x.tc, math, dirs: dirs.get(ri), around: joins.get(ri), base })))
        // (a note with a mark of its own, the text after it: nothing is drawn, the line calls the note all the same)
        if (!text && x.note) {
          const look = runLook(env, x.s)
          const d = dirs.get(ri)?.[0]
          segs.push({ k: 'text', text: JOINER, font: '', size: look.size, rise: 0, color: look.color, pieces: [], adv: new Float64Array(1), starts: new Uint8Array([1]), asc: 0, desc: 0, gap: 0, note: x.note, ...(d !== undefined ? { lvl: d } : {}) })
        }
        if (text) add(segs, await (x.fld || dirs.size ? byText(x, keyOf(ri, text), measure) : once(x, measure)))
        break
      }
      case 'img':
      case 'box':
      case 'shape': {
        if (x.t === 'img' && x.away !== undefined) {
          // (as the view's box: by the document's size, not that of the text beside it, a heading's too)
          const sz = env.size * 0.85
          const measure = (t: string) => measureText(env, t, { sz, color: AWAY_INK }, { tc: x.tc })
          const href = linkOf(x.href)
          segs.push({ ...awayBox(sz * PX, await once(x, () => measure(awayLabel({ alt: x.alt, away: x.away! }))), await measure('…')), figure: { alt: x.alt }, ...(href ? { href } : {}) })
          break
        }
        let obj = await env.object(x, f, x.fl ? undefined : env.behind, room, env.grid)
        if (!obj) break
        // (a picture in a line that is wider than its table cell is cut at its edge, as the view's: not over the next cell)
        // (shapes likewise, the floating ones the view shows in the line too: those with text around them, placed across
        // by the text)
        const framed = x.t === 'img' ? !x.fl : x.t === 'shape' && !x.label && (!x.fl || (x.fl.wrap !== 'none' && ['column', 'character', 'text', 'char'].includes(x.fl.hRel)))
        const most = env.cell === undefined || !framed ? undefined : Math.max(1, env.cell - ((ps.indL ?? 0) + (ps.indR ?? 0)) * PX)
        if (most !== undefined && obj.w > most) obj = cut(obj, most, x.t === 'shape' ? 6 : 0)
        if (x.fl) floats.push({ inl: x, w: obj.w, h: obj.h, draw: obj.draw, ...(obj.lean ? { lean: obj.lean } : {}) })
        else {
          // (it stands in the line as the text around it does: its place in the paragraph's text was given a direction)
          const d = dirs.get(ri)?.[0]
          // (a text box is read as part of its paragraph; a horizontal rule is decoration)
          const figure = x.t === 'img' || (x.t === 'shape' && !x.rule) ? { figure: { alt: x.alt } } : {}
          segs.push({ k: 'obj', w: obj.w, asc: obj.h, draw: (x0, base, out) => obj.draw(x0, base - obj.h, out), ...(x.t === 'shape' && x.rule ? {} : { drawn: true }), ...figure, ...(x.t === 'img' && linkOf(x.href) ? { href: linkOf(x.href) } : {}), ...(d !== undefined ? { lvl: d } : {}) })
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
  const ea = eaFont(markLook.font)
  const empty = ea ? { asc: ea.asc * markLook.size, desc: ea.desc * markLook.size, gap: 0 } : elm ? { asc: elm.ascent * ek, desc: elm.descent * ek, gap: elm.lineGap * ek } : { asc: STD.ascent * markLook.size, desc: STD.descent * markLook.size, gap: STD.gap * markLook.size }
  // (nor beside a note's mark)
  const gaps = gapsIn(segs.map((s) => (s.k === 'text' && !s.note && !s.marker ? s.text : undefined)), ps)
  const after = new Map<number, Map<number, number>>()
  for (const { part, at } of gaps ?? []) {
    const s = segs[part] as TextSeg
    after.set(part, (after.get(part) ?? new Map<number, number>()).set(at, gapWidth(s.font) * s.size))
  }
  const cuts = ps.wordWrap === false && segs.some((s) => s.k === 'text' && s.ea) && !segs.some((s) => s.k === 'text' && s.ea && s.ko)
  const out: MPara = {
    p,
    segs,
    floats,
    empty,
    indL: (ps.indL ?? 0) * PX,
    indR: (ps.indR ?? 0) * PX,
    indFirst: (ps.indFirst ?? 0) * PX - early,
    padL: (ps.bidi ? ps.indR ?? 0 : ps.indL ?? 0) * PX,
    padR: (ps.bidi ? ps.indL ?? 0 : ps.indR ?? 0) * PX,
    tabs: (ps.tabs ?? []).filter((t) => t.a !== 'clear').map((t) => ({ pos: t.pos * PX, a: t.a, ...(t.ld ? { ld: t.ld } : {}) })),
    decimal: env.decimal,
    breakShort: env.breakShort,
    ulTrail: env.ulTrail,
    tighten: env.modern,
    ...(env.strict ? { strict: true } : {}),
    ...(gaps ? { gaps: after } : {}),
    ...(cuts ? { cut: true } : {}),
    ...(env.grid?.pitch && ps.snapToGrid !== false ? { grid: env.grid.pitch } : {}),
    key,
    ...(p.bm ? { bm: p.bm.map((_, i) => segAt[p.bmAt?.[i] ?? 0] ?? segs.length) } : {}),
    ...(soft.size ? { soft } : {}),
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

interface LineHeight {
  h: number
  base: number
  below?: number
}

/**
 * the height and baseline of a line holding segs [from, to), by the paragraph's line spacing rule (`below`: what of the
 * height the spacing adds under the text). As in Word, each font asks for its ascent with its line gap above the baseline
 * and its descent below it; a list's marker only for the first, and a multiple is of the height without the marker where
 * the line has text beside it.
 */
function lineHeight(m: MPara, from: Pos, to: Pos, empty: boolean): LineHeight {
  let asc = 0
  let desc = 0
  let marker = 0
  /** whether anything but spaces and tabs stands on the line beside the marker */
  let inked = false
  let obj = 0
  const exact = !!m.p.ps.line && m.p.ps.lineRule === 'exact'
  const marked = { over: false, under: false }
  let drawn = false
  if (!empty && !exact) forEachSeg(m, from, to, (s) => void (drawn ||= s.k === 'obj' && !!s.drawn))
  if (!empty) {
    forEachSeg(m, from, to, (s, a, b) => {
      // (and the box around it, above and below; it is raised or lowered with its text)
      const box = exact ? 0 : boxRoom(s.bdr)
      if (s.k === 'obj') {
        obj = Math.max(obj, s.asc)
        inked = true
        if (s.text) {
          const rise = exact ? 0 : s.text.pos
          ;[asc, desc] = [Math.max(asc, s.text.asc + s.text.gap + Math.max(0, rise + box)), Math.max(desc, s.text.desc + Math.max(0, box - rise))]
        }
      } else if (drawn && !s.marker && !/[^ \t\n]/.test(s.text.slice(a, b))) {
        // (beside a picture Word gives spaces and tabs no height: there is no text on such a line)
      } else if (b > a || s.text.length === 0) {
        // superscript and subscript (a note's mark) take no more room than the text they stand in (Word): only w:position
        // does. (In a line of an exact height marks and raised or lowered text leave the other text where it is)
        const rise = exact ? 0 : (s.pos ?? 0)
        const up = s.asc + s.gap
        // (a lowered marker asks for that much less)
        if (s.marker) return void (marker = Math.max(marker, up + rise + box))
        inked ||= /[^ \t\n\u2000-\u200b\u205f\u3000]/.test(s.text.slice(a, b))
        asc = Math.max(asc, up + Math.max(0, rise + box))
        desc = Math.max(desc, s.desc + Math.max(0, box - rise))
        if (s.marks && !exact) s.marks.kind === 'underDot' ? (marked.under = true) : (marked.over = true)
      }
    })
  }
  const text = !!asc || !!desc
  const only = !!obj && !text
  if (!text) [asc, desc] = [m.empty.asc + m.empty.gap, m.empty.desc]
  const natural = asc + desc
  const over = Math.max(0, marker - asc)
  const high = natural + over
  // a picture stands on the line of the text, which has room below it; with no text beside it, it is all of the line (Word)
  if (drawn && !text) desc = 0
  const ps = m.p.ps
  const done = (line: LineHeight) => (marked.over || marked.under ? withMarks(line, marked, Math.max(high - desc, obj), desc, natural) : line)
  const rule = ps.lineRule ?? 'auto'
  let h: number
  if (m.grid && !exact) {
    // (whole steps, the text in the middle; an object alone has no room below it for letters)
    const top = only ? obj : Math.max(high - desc, obj)
    const own = only ? obj : top + desc
    const steps = Math.max(Math.ceil(own / m.grid - 0.001), rule === 'auto' ? (ps.line ?? 1) : 0) * m.grid
    const h = Math.max(steps, rule === 'atLeast' ? (ps.line ?? 0) * PX : 0)
    const below = (steps - own) / 2
    return done({ h, base: h - below - (own - top), below })
  }
  if (!ps.line) h = Math.max(high, obj + desc)
  // (a line of an exact height has its baseline at 4/5 of it, whatever is in it)
  else if (rule === 'exact') return { h: ps.line * PX, base: ps.line * PX * 0.8 }
  else if (rule === 'atLeast') h = Math.max(ps.line * PX, high, obj + desc)
  else {
    // (what a multiple adds is of the text's height, and a line made higher by a picture has it as well)
    if (drawn) h = Math.max(high, obj + desc) + natural * (ps.line - 1)
    else h = Math.max(natural * ps.line + over * (inked ? 1 : ps.line), obj + desc)
    // a multiple of the text's height adds its space below the text (Word): the first line of a page stands at its top
    const base = Math.max(high - desc, obj)
    if (ps.line > 1 && h - base - desc > 0.001) return done({ h, base, below: h - base - desc })
  }
  // else the text stands at the bottom of its line: what a height in points adds is above it, and what a multiple below 1
  // takes away as well
  return done({ h, base: h - desc })
}

/**
 * A line with emphasis marks: they have a quarter of the height of its text, over it or under it, whatever they stand at.
 * Where the line has as much room more than its text needs (its spacing, the steps of the grid) the text only moves as
 * far as they need it to; else the line is higher by all of it, off the grid too. Measured in Word. `top`, `desc`: what
 * the line holds above and below the baseline; `text`: the height of its text.
 */
function withMarks({ h, base, below }: LineHeight, marked: { over: boolean; under: boolean }, top: number, desc: number, text: number): LineHeight {
  const size = Math.min(text, h) / 4
  const [over, under] = [marked.over ? size : 0, marked.under ? size : 0]
  if (over + under > h - top - desc + 0.001) return { h: h + over + under, base: base + over, ...(below ? { below } : {}) }
  const at = top + Math.max(over, base - top - under)
  return { h, base: at, ...(below ? { below: Math.max(0, h - at - desc - under) } : {}) }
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

export const before = (a: Pos, b: Pos) => a.s < b.s || (a.s === b.s && a.i < b.i)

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

/** how far (px) the lines of a paragraph go out past the right margin: an indent below zero */
export const pastRight = (ps: ParaStyle): number => (ps.bidi ? 0 : Math.max(0, -(ps.indR ?? 0)) * PX)

/**
 * Breaks a measured paragraph into lines `width` px wide (the text margins of its column or cell). `room(top, h)` says
 * where the line at `top` may go when floats take some of the width (default: all of it, from 0). A right indent below
 * zero takes its lines out past `width`: the room is that much wider (`pastRight`). `past`: how far past the width a tab
 * stop may be that text still stands at (the page's margin; none in a cell, a box, or a text column).
 */
export function breakPara(m: MPara, width: number, room?: RoomAt, from?: Pos, past = 0): Line[] {
  const lines: Line[] = []
  const segs = m.segs
  const end: Pos = { s: segs.length, i: 0 }
  const lineH0 = lineHeight(m, { s: 0, i: 0 }, { s: Math.min(1, segs.length), i: 0 }, true).h
  let top = 0
  const full = width + pastRight(m.p.ps)
  // (from a place in the text: the lines after a page break, laid out again)
  let start: Pos = from ?? { s: 0, i: 0 }
  // (a paragraph of nothing but objects that float is one empty line)
  if (!segs.length) {
    const r = room?.(0, lineH0, true) ?? { x: 0, w: full, top: 0 }
    const { h, base, below } = lineHeight(m, start, end, true)
    return [{ from: start, to: end, top: r.top, h, base, ...(below ? { below } : {}), x: r.x, w: r.w, inked: 0, tabs: new Map(), last: true, notes: [] }]
  }
  // the note of the last mark met (lines broken again from inside a mark have it from the line before)
  const inside = from?.i ? m.segs[from.s] : undefined
  let called = inside?.k === 'text' ? inside.note : undefined
  for (let guard = 0; before(start, end) && guard < 1e6; guard++) {
    const first = lines.length === 0 && !from
    const indent = m.indL + (first ? m.indFirst : 0)
    const r0 = room ? room(top, lineH0, first, clearBefore(m, start)) : { x: 0, w: full, top }
    top = r0.top
    // the line's room inside the text margins and the indents (in a right-to-left paragraph the first line's indent is at the right)
    const rtl = !!m.p.ps.bidi
    const lead = rtl ? m.padL : indent
    const left = Math.max(r0.x, 0) + (r0.x <= 0 ? lead : Math.max(0, lead - r0.x))
    // (the first line of one can start outside the margin, as one of a left-to-right paragraph can: a number that ends at its place)
    const right = Math.min(rtl && r0.x + r0.w >= width ? Infinity : r0.x + r0.w, width - (rtl ? indent : m.padR))
    const avail = Math.max(0, right - left)
    // (tab stops are worked out from the start of the text as the indents give it, as they always were)
    const pen = rtl ? Math.max(r0.x, 0) + (r0.x <= 0 ? indent : Math.max(0, indent - r0.x)) : left
    // (a line without the first one's indent: what a word that goes to the next one has)
    const own = first ? Math.max(0, Math.min(r0.x + r0.w, width - m.padR) - Math.max(r0.x, 0) - (r0.x <= 0 ? m.padL : Math.max(0, m.padL - r0.x))) : avail
    // (not past a float; the stops of a right-to-left paragraph are not measured from its side)
    const ln = fill(m, start, pen, avail, first, own, rtl ? 0 : (r0.x + r0.w < full ? r0.x + r0.w : Math.max(full, width + past)) - left)
    const { h, base, below } = lineHeight(m, start, ln.to, false)
    const notes: NoteRef[] = []
    forEachSeg(m, start, ln.to, (s, a, b) => {
      // (a mark broken over two lines, or set in two fonts, calls its note once)
      if (s.k === 'text' && s.note && b > a && s.note !== called) notes.push((called = s.note))
    })
    lines.push({ from: start, to: ln.to, top, h, base, ...(below ? { below } : {}), x: left, w: avail, inked: ln.inked, ...(ln.tight ? { tight: true } : {}), tabs: ln.tabs, last: ln.last, ...(ln.hyphen ? { hyphen: ln.hyphen } : {}), notes })
    top += h
    start = ln.next
  }
  return lines
}

/**
 * Lines of a paragraph of a table cell, `width` px wide, with those between two line breaks (or the ends of the
 * paragraph) moved to its decimal tab stop as if a tab stood before them (see `cellDecimal`). Only as far as there is room
 * for all of the line: no line ends elsewhere for it. One beside a float that has not that room stays, as on the screen.
 */
export function atDecimal(m: MPara, lines: Line[], width: number): Line[] {
  const at = cellDecimal(m.p)
  if (at === undefined) return lines
  const pos = at * PX
  return lines.map((ln, k) => {
    if (!ln.last || !startsLine(m, ln.from)) return ln
    // (a hanging indent is a stop too: see `tabStop`)
    if (pos <= ln.x + 0.01 || (!k && m.indFirst < 0 && ln.x < m.indL - 0.01 && pos > m.indL)) return ln
    const gap = pos - ln.x - following(m, ln.from, true, true)
    const free = ln.w - following(m, ln.from, false, true)
    const beside = ln.x + ln.w < width - m.padR - 0.01
    const by = gap > free && beside ? 0 : Math.min(gap, free)
    return by > 0 ? { ...ln, x: ln.x + by, w: ln.w - by } : ln
  })
}

/** the text wrapping break a line that begins at `at` comes after */
function clearBefore(m: MPara, at: Pos): Clear | undefined {
  for (let k = at.s; k >= 0; k--) {
    const s = m.segs[k]
    if (k === at.s && !at.i) continue
    if (s?.k !== 'text') return undefined
    if (s.text) return s.clears?.[k === at.s ? at.i - 1 : s.text.length - 1]
  }
  return undefined
}

/** `segs`, the text of a run whose line breaks are `clears`, with those where the lines after them say it */
function cleared(clears: (Clear | null)[] | undefined, segs: TextSeg[]): TextSeg[] {
  if (!clears) return segs
  let n = 0
  return segs.map((s) => {
    const at: Record<number, Clear> = {}
    for (let i = s.text.indexOf('\n'); i >= 0; i = s.text.indexOf('\n', i + 1)) {
      const c = clears[n++]
      if (c) at[i] = c
    }
    return Object.keys(at).length ? { ...s, clears: at } : s
  })
}

/** whether a line that begins at `at` is the paragraph's first, or comes after a line break */
function startsLine(m: MPara, at: Pos): boolean {
  for (let k = at.s; k >= 0; k--) {
    const s = m.segs[k]
    if (k === at.s && !at.i) continue
    if (s.k !== 'text') return false
    const c = s.text[k === at.s ? at.i - 1 : s.text.length - 1]
    if (c !== undefined) return c === '\n' || c === '\r'
  }
  return true
}

/** the width of what follows a tab up to the next tab, line break or the end (to the decimal symbol for a decimal tab) */
function following(m: MPara, at: Pos, decimal: boolean, line?: boolean): number {
  let w = 0
  // (how many characters of it to go)
  let left = decimal ? decimalAt(textAfter(m, at), m.decimal) : -1
  // (the box it begins in, whose start is before the tab; on a line of its own it is part of it)
  let box = line ? undefined : m.segs[at.s]?.bdr
  for (let k = at.s; k < m.segs.length; k++) {
    const s = m.segs[k]
    if (s.k === 'obj') {
      w += turnBox(box, (box = s.bdr)) + s.w
      continue
    }
    for (let i = k === at.s ? at.i : 0; i < s.text.length; i++) {
      const c = s.text[i]
      const ends = c === '\t' || c === '\n' || c === '\r'
      if (ends && box && s.bdr && sameBorder(box, s.bdr)) return w + (c === '\t' ? 0 : boxRoom(box))
      if (ends) return w + boxRoom(box)
      if (left-- === 0) return w
      w += turnBox(box, (box = s.bdr)) + s.adv[i] + (m.gaps?.get(k)?.get(i) ?? 0)
    }
  }
  return w + boxRoom(box)
}

/** the room a box around text (w:bdr) takes on each of its sides: its line and the distance from the text (px) */
const boxRoom = (b: Border | undefined): number => (b ? (b.w + (b.space ?? 0)) * PX : 0)

/** the room between two pieces of text, the first in box `a` and the next in `b` (undefined: in none): none inside one box */
const turnBox = (a: Border | undefined, b: Border | undefined): number => (a === b || (a && b && sameBorder(a, b)) ? 0 : boxRoom(a) + boxRoom(b))

/** the text of what follows a tab up to the next tab, line break or the end */
function textAfter(m: MPara, at: Pos): string {
  let out = ''
  for (let k = at.s; k < m.segs.length; k++) {
    const s = m.segs[k]
    if (s.k === 'obj') continue
    const t = k === at.s ? s.text.slice(at.i) : s.text
    const end = t.search(/[\t\n\r]/)
    if (end >= 0) return out + t.slice(0, end)
    out += t
  }
  return out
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
 * How much narrower the spaces of a justified line may get for one more word to go into it, and how many times wider they
 * would have to get without it (both as a share of their width) for that to be the better line. Read from 3,220 ends of
 * lines in PDFs of Word (six fonts, 8 to 16 pt, columns of 2 to 16 cm): every one goes by these two.
 */
const TIGHT = 0.25
const WIDER = 2
/**
 * and how much room is left at least, as a share of `more` of a `Break` (so its spaces would be half as wide again), where
 * what would go into the line is only the part of a word before its soft hyphen (118 such ends of lines)
 */
const LOOSE = 1
/**
 * The same of a gap between East Asian and other text, and how much room an East Asian character takes (a share of its
 * size; each character in a distributed paragraph): with all three, 3,650 of 3,674 full lines of Japanese and Chinese text
 * end where those of Word do, and 21 of the others at a punctuation mark that Word makes narrower.
 */
const TIGHT_GAP = 0.5
const WIDER_EAST = 0.0145

/** where a line can end, and what is on it up to there */
interface Opening {
  pos: Pos
  inked: number
  tabs: number
  hyphen?: TextSeg
  marker?: boolean
}

/**
 * the same with what its text needs of the line (see `fill`), by how much the spaces and gaps in that can get narrower at
 * most (`less`), and how much room they and its East Asian characters take before one more word, asking for all of `less`,
 * is better (`more`)
 */
interface Break extends Opening {
  need: number
  less: number
  more: number
}

/**
 * Fills one line from `start`: the last break opportunity that fits, or inside a word longer than the line. Tabs are
 * worked out as the pen reaches them. The text at a right, centre or decimal stop past the line's end, up to the next tab,
 * stays on the line (the page number of a contents line whose text ends before it), where it ends within `most`. A word
 * right after the number of a list item that is longer than a line (`own`) is cut beside the number, not below it.
 * `cut`: the line ends inside a word. `tight`: see `Line`.
 */
function fill(m: MPara, start: Pos, left: number, avail: number, first: boolean, own = avail, most = 0): { cut?: boolean; to: Pos; next: Pos; inked: number; tight?: boolean; tabs: Map<string, TabW>; last: boolean; hyphen?: TextSeg } {
  const segs = m.segs
  let x = 0
  let inked = 0
  /** the line's tabs so far (a break opportunity keeps how many it had) */
  const tabs: [string, TabW][] = []
  /** after the last break opportunity (`less`, `more`: of what is before its last character, as below) */
  let brk = null as Break | null
  let any = false
  /** where the line ends: further out for the text at such a stop */
  let end = avail
  /** where its spaces can be made narrower for one more word: `less` and `more` of a `Break`, of what is on it since the last tab */
  const spread = m.p.ps.align === 'distribute'
  const tighten = !!m.tighten && (spread || m.p.ps.align === 'justify')
  const starts = (c: string) => !NO_START.has(c) && !(m.strict && SMALL.has(c))
  const give = { less: 0, more: 0 }
  /** the same up to the line's last text */
  const held = { ...give }
  /** `inked`, but with the end of the box only where the box ends there: what a line has to have room for */
  let need = 0
  const tooWide = (to = need) => held.less > 0 && end === avail && to > avail + 0.01
  /** the last one that is not at a soft hyphen: a word that can be taken whole is not cut */
  let whole = null as Break | null
  /** the first ones after text that needs narrower spaces for its place: after a word, and at a soft hyphen in it */
  let late = null as Break | null
  let part = null as Break | null
  const opportunity = (at: Opening, to = need) => {
    const b = { ...at, ...held, need: to }
    if (tooWide(to)) {
      if (at.hyphen) part ??= b
      else late ??= b
      return
    }
    brk = b
    if (!at.hyphen) whole = b
    // (the hyphen alone was too wide: the letters after it are not)
    part = null
  }
  /** the room left on a line that ends at `at`, as a share of what it can take */
  const wider = (at: Break) => (avail - at.need) / at.more
  /** whether text that needs `need` is better taken into the line, whose spaces give up to `less`, than left out of it */
  const worth = (need: number, less: number, without: Break | null) => !without || wider(without) >= (need - avail) / less
  const ended = (at: Break, tight = false) => ({ to: at.pos, next: skipSpaces(segs, at.pos), inked: tight ? at.need : at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false, hyphen: at.hyphen, ...(tight ? { tight } : {}) })
  /** the line without the word that does not go into it, or with the part of it before a soft hyphen */
  const without = () => (part && brk && (brk.hyphen || wider(brk) >= LOOSE) && worth(part.need, part.less, brk) ? ended(part, true) : brk && ended(brk))
  /** the line with the word that ends at `late`, or without it */
  const settled = (late: Break) => (worth(late.need, late.less, whole) ? null : without()) ?? ended(late, true)
  /**
   * The box around the text so far, and the room of its end, which is drawn wherever the line ends. A word at the end of
   * the box needs that room; where the box goes on on the next line its end stands past the text, as a browser has it
   */
  let box: Border | undefined
  let close = 0
  const enter = (b: Border | undefined) => {
    x += turnBox(box, b)
    box = b
    close = boxRoom(b)
  }
  /** whether the box ends with segment `k` */
  const shuts = (k: number) => {
    let n = k + 1
    while (segs[n]?.k === 'text' && !(segs[n] as TextSeg).text) n++
    return !!box && turnBox(box, segs[n]?.bdr) > 0
  }
  for (let k = start.s; k < segs.length; k++) {
    const s = segs[k]
    if (s.k === 'obj') {
      if (late) return settled(late)
      const shut = turnBox(s.bdr, segs[k + 1]?.bdr) && boxRoom(s.bdr)
      if (any && x + turnBox(box, s.bdr) + s.w + shut > end + 0.01) {
        const at: Opening = brk ?? { pos: { s: k, i: 0 }, inked, tabs: tabs.length }
        return { to: at.pos, next: at.pos, inked: at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false, hyphen: at.hyphen }
      }
      enter(s.bdr)
      x += s.w
      inked = x + close
      need = x + shut
      Object.assign(held, give)
      any = true
      if (!s.text || starts(nextChar(segs, k + 1))) opportunity({ pos: { s: k + 1, i: 0 }, inked, tabs: tabs.length })
      continue
    }
    const t = s.text
    const between = m.gaps?.get(k)
    /** a character a line ends beside: not in Korean words */
    const ends = (cp: number, ch: string) => isCjk(cp) && (m.p.ps.wordWrap === false || !inWord(ch, s.ko))
    let ptabUsed = false
    for (let i = k === start.s ? start.i : 0; i < t.length; i++) {
      const c = t[i]
      if (c === '\n' || c === '\r') {
        const short = tooWide() && !worth(need, held.less, whole) ? without() : null
        if (short) return short
        return { to: { s: k, i }, next: { s: k, i: i + 1 }, ...(tooWide() ? { inked: need, tight: true } : { inked }), tabs: new Map(tabs), last: true }
      }
      // (inside a cluster: no break)
      if (i > 0 && !s.starts[i] && c !== '\t') {
        x += s.adv[i]
        inked = x + close
        need += s.adv[i]
        continue
      }
      if (box !== s.bdr) enter(s.bdr)
      if (c === '\t') {
        const ptab = !ptabUsed && s.ptab ? s.ptab : undefined
        ptabUsed = true
        // (only spaces after the last tab give way: text that is past the end for them ends the line before a tab)
        if (brk && tooWide()) return ended(brk)
        const pen = left + x
        const stop = tabStop(m, pen, first, avail, left, ptab)
        // (more than the spaces a full line ends with is past its end)
        const past = end > avail && x > avail + 0.01
        let w = Math.max(0, stop.pos - pen)
        if (stop.a === 'center' || stop.a === 'right' || stop.a === 'decimal') {
          const seg = following(m, { s: k, i: i + 1 }, stop.a === 'decimal')
          w = Math.max(0, w - (stop.a === 'center' ? seg / 2 : seg))
          const to = x + w + (stop.a === 'decimal' ? following(m, { s: k, i: i + 1 }, false) : seg)
          end = w > 0 && to > avail && to <= most + 0.01 ? to : avail
        } else end = avail
        // (after text at a stop past the line's end there is no room: the tab ends the line)
        if (past && end === avail) w = 0
        // a stop past the line's end: the tab ends the line's text there (Word lets a right tab stand past the margin)
        else if (stop.a === 'left' && x + w > avail + 0.01 && any) {
          const at: Opening = brk ?? { pos: { s: k, i }, inked, tabs: tabs.length }
          if (brk) return { to: at.pos, next: at.pos, inked: at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false, hyphen: at.hyphen }
        }
        tabs.push([`${k}:${i}`, stop.ld ? { w, ld: stop.ld } : { w }])
        give.less = give.more = held.less = held.more = 0
        x += w
        inked = x + close
        need = x
        any = true
        opportunity({ pos: { s: k, i: i + 1 }, inked, tabs: tabs.length, marker: s.marker })
        continue
      }
      const cp = t.codePointAt(i)!
      const w = s.adv[i]
      // (after the spaces a full line ends with, a direction mark is no text that needs a line)
      if (!w && isHidden(cp)) {
        // (a zero-width space is where a line can end)
        if (c === '\u200b' && any) opportunity({ pos: { s: k, i: i + 1 }, inked, tabs: tabs.length, marker: s.marker })
        continue
      }
      if (isSpace(c)) {
        x += w
        any = true
        if (tighten && c === ' ') (give.less += w * TIGHT), (give.more += w * TIGHT * WIDER)
        const next = t[i + 1]
        if (next === undefined || !isSpace(next)) opportunity({ pos: { s: k, i: i + 1 }, inked, tabs: tabs.length, marker: s.marker })
        continue
      }
      // a break before an ideograph (not before a character a line does not start with)
      const alone = ends(cp, c)
      if ((alone || m.cut) && any && starts(c) && !NO_END.has(prevChar(segs, k, i))) opportunity({ pos: { s: k, i }, inked, tabs: tabs.length })
      if (late) return settled(late)
      // (the gap after it counts also where it ends the line, and is not there)
      const gap = between?.get(i) ?? 0
      const less = give.less + (tighten ? gap * TIGHT_GAP : 0)
      const over = end === avail ? Math.max(0.01, less) : 0.01
      const shut = close && clusterEnd(s, i, t.length) >= t.length && shuts(k) ? close : 0
      if (x + w + shut > end + over && any) {
        if (part) return without()!
        const here = inked > 0 ? { pos: { s: k, i }, inked, tabs: tabs.length, hyphen: undefined } : null
        const at = brk?.marker && !s.marker && fill(m, brk.pos, 0, own, false).cut ? here : (brk ?? here)
        if (at) return { ...(at === here ? { cut: true } : {}), to: at.pos, next: skipSpaces(segs, at.pos), inked: at.inked, tabs: new Map(tabs.slice(0, at.tabs)), last: false, hyphen: at.hyphen }
      }
      x += w
      inked = x + close
      need = x + shut
      held.less = less
      held.more = give.more
      any = true
      x += gap
      give.less = less
      if (tighten) give.more += gap * TIGHT_GAP * WIDER + (spread || (isCjk(cp) && !inWord(c, s.ko)) ? s.size * WIDER_EAST : 0)
      // at a soft hyphen, where there is room for the hyphen
      const soft = m.soft?.get(k)
      if (soft && x + soft.w <= end + over) {
        const to = clusterEnd(s, i, t.length)
        if (soft.at.has(to)) opportunity({ pos: { s: k, i: to }, inked: inked + soft.w, tabs: tabs.length, hyphen: soft.hyphen }, x + soft.w)
      }
      // after hyphens and dashes, and after ideographs, a line can end
      if (DASHES.has(c) && !WITH_DASH.has(t[i + 1] ?? nextChar(segs, k + 1))) opportunity({ pos: { s: k, i: i + 1 }, inked, tabs: tabs.length })
      else if (alone && !NO_END.has(c)) {
        const nx = t[i + 1] ?? nextChar(segs, k + 1)
        if (starts(nx)) opportunity({ pos: { s: k, i: i + 1 }, inked, tabs: tabs.length })
      }
    }
  }
  const to: Pos = { s: segs.length, i: 0 }
  const short = tooWide() && !worth(need, held.less, whole) ? without() : null
  if (short) return short
  return { to, next: to, ...(tooWide() ? { inked: need, tight: true } : { inked }), tabs: new Map(tabs), last: true }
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
 * line (not the paragraph's last, nor one before a line break where the document says so) gives the room left to its
 * spaces after its last tab, not to those that end it. Where it is too wide for its room (`tight`), they give that much.
 */
export function drawLine(m: MPara, ln: Line, x0: number, y0: number, out: DrawItem[], tags?: ParaTags) {
  const rtl = !!m.p.ps.bidi
  // (one of no alignment of its own begins at its start: in a right-to-left paragraph that is the right)
  const align = m.p.ps.align ?? (rtl ? 'right' : 'left')
  const extra = Math.max(0, ln.w - ln.inked)
  const baseline = y0 + ln.top + ln.base
  let lastTab: Pos = { s: -1, i: 0 }
  let inkEnd: Pos = ln.from
  forEachSeg(m, ln.from, ln.to, (s, a, b, si) => {
    if (s.k === 'obj') inkEnd = { s: si, i: 1 }
    else
      for (let i = a; i < b; i++) {
        if (s.text[i] === '\t') lastTab = { s: si, i }
        if (!isSpace(s.text[i]) && s.text[i] !== '\n' && !isHidden(s.text.codePointAt(i)!)) inkEnd = { s: si, i: i + 1 }
      }
  })
  const stretchy = (si: number, i: number) => cmp({ s: si, i }, lastTab) > 0 && cmp({ s: si, i }, inkEnd) < 0
  /** the line has more text after the character */
  const before = (s: TextSeg, si: number, i: number) => cmp({ s: si, i: clusterEnd(s, i, s.text.length) }, inkEnd) < 0
  let spaces = 0
  // (a distributed paragraph stretches its last line too, as the viewer's `text-align-last: justify`)
  let wide = 0
  let gaps = 0
  const full = ln.tight || align === 'distribute' || (align === 'justify' && !(ln.last && (m.breakShort || isParaEnd(m, ln))))
  if (full) {
    forEachSeg(m, ln.from, ln.to, (s, a, b, si) => {
      if (s.k === 'text') for (let i = a; i < b; i++) if (stretchy(si, i)) {
        if (s.text[i] === ' ') spaces++, (wide += s.adv[i])
        if (ln.tight && before(s, si, i)) gaps += m.gaps?.get(si)?.get(i) ?? 0
      }
    })
  }
  const inner = (s: TextSeg, si: number, i: number) => stretchy(si, i) && before(s, si, i)
  const shares = full && !ln.tight ? eastShares(m, ln, extra, align === 'distribute', inner) : undefined
  const stretch = !shares && spaces ? extra / spaces : 0
  /** by how much of its width each space is narrower, then each gap: the spaces give first, as they take first */
  const less = ln.tight && wide ? Math.min(TIGHT, (ln.inked - ln.w) / wide) : 0
  const lessGap = ln.tight && gaps ? Math.max(0, ln.inked - ln.w - less * wide) / gaps : 0
  // (a line of a justified right-to-left paragraph that is not stretched begins at the right too)
  let x = x0 + ln.x + (align === 'center' || shares === 'one' ? extra / 2 : align === 'right' || (rtl && align === 'justify' && !stretch) ? extra : 0)
  // the line's runs in the order they are drawn: a right-to-left paragraph's from its end (its runs' own order kept)
  let parts: [PSeg, number, number, number][] = []
  forEachSeg(m, ln.from, ln.to, (s, a, b, si) => void parts.push([s, a, b, si]))
  if (ln.hyphen && parts.length) parts.push([ln.hyphen, 0, 1, parts[parts.length - 1][3]])
  // (right-to-left text, and numbers and left-to-right text in it, stand in the order the bidirectional algorithm gives)
  const base = rtl ? 1 : 0
  if (rtl || parts.some(([s]) => s.lvl)) {
    // (a tab stands between what it parts, also inside a run all of one direction)
    parts = parts.flatMap(([s, a, b, si]) => {
      if (s.k !== 'text') return [[s, a, b, si] as (typeof parts)[number]]
      const cut: typeof parts = []
      // (the part's own characters only: a run can go on for many lines)
      for (let i = a; i < b; i++) {
        if (s.text[i] !== '\t') continue
        if (i > a) cut.push([s, a, i, si])
        cut.push([s, i, i + 1, si])
        a = i + 1
      }
      if (b > a) cut.push([s, a, b, si])
      return cut
    })
    // (the spaces that end the line stand at the paragraph's end of it, whatever text they follow)
    const line = orderLine(
      parts,
      base,
      ([s]) => s.lvl ?? base,
      ([s, a, b, si]) => (s.k === 'obj' || si < inkEnd.s ? b : si > inkEnd.s ? a : Math.min(b, Math.max(a, inkEnd.i))),
    )
    let trail = 0
    for (const [s, a, b] of line.trail) if (s.k === 'text') for (let i = a; i < b; i++) trail += s.adv[i]
    parts = line.parts
    // (in a right-to-left paragraph they hang out at the left)
    if (rtl) x -= trail
  }
  // (where the document says so, those spaces have their lines too, as far as the line goes)
  const trail = m.ulTrail ? { from: x0 + ln.x, to: x0 + ln.x + ln.w } : undefined
  /** the box being drawn around text (w:bdr): the parts beside each other that have the same are in one */
  let box: { b: Border; x: number; top: number; bottom: number } | undefined
  const close = (end: number) => {
    if (box) {
      out.push(...boxLines(box.b, box.x, end, box.top, box.bottom))
      x += boxRoom(box.b)
    }
    box = undefined
  }
  /** what stands after a character besides its own width: a gap between East Asian and other text, and its share of a full line */
  const extraAt = (s: TextSeg, si: number) => {
    const gaps = m.gaps?.get(si)
    if (!stretch && !less && !gaps && !shares) return () => 0
    return (i: number) =>
      (gaps?.has(i) && before(s, si, i) ? gaps.get(i)! * (stretchy(si, i) ? 1 - lessGap : 1) : 0) + (typeof shares === 'function' ? shares(s, si, i) : (stretch || less) && s.text[i] === ' ' && stretchy(si, i) ? stretch - less * s.adv[i] : 0)
  }
  for (const [s, a, b, si] of parts) {
    const bdr = b > a ? s.bdr : undefined
    if (box && (s.k === 'obj' || b > a) && !(bdr && sameBorder(bdr, box.b))) close(x)
    if (bdr) {
      const { rise, asc, desc } = s.k === 'obj' ? s.text! : s
      if (!box) {
        x += boxRoom(bdr)
        box = { b: bdr, x, top: Infinity, bottom: -Infinity }
      }
      box.top = Math.min(box.top, baseline - rise - asc)
      box.bottom = Math.max(box.bottom, baseline - rise + desc)
    }
    const from = out.length
    if (s.k === 'obj') {
      s.draw(x, baseline, out, ln.w)
      const w = Math.min(s.w, ln.w)
      if (s.href) out.push({ t: 'link', x, y: baseline - s.asc, w, h: s.asc, url: s.href })
      if (tags) Tagger.mark(tags, out, from, s, [x, baseline - s.asc, w, s.asc])
      x += w
      continue
    }
    // (with more of the line's text after it, a run's spaces are not trailing ones: their lines are drawn)
    x = emit(out, s, a, b, x, baseline, extraAt(s, si), ln, si, si < inkEnd.s || si < lastTab.s, trail)
    if (tags) Tagger.mark(tags, out, from, s)
  }
  close(x)
}

/**
 * What the characters of a full line with East Asian text get of the room left on it, as `east-asian.ts` says it.
 * `inner`: the character is after the line's last tab, and more of the line's text after it. Undefined: such a line has
 * its spaces stretched, as one of Latin text ('one': it is distributed and has one character, which stands in the middle).
 */
function eastShares(m: MPara, ln: Line, extra: number, spread: boolean, inner: (s: TextSeg, si: number, i: number) => boolean): ((s: TextSeg, si: number, i: number) => number) | 'one' | undefined {
  let [east, korean] = [false, false]
  forEachSeg(m, ln.from, ln.to, (s, a, b) => {
    if (s.k === 'text' && s.ea) for (let i = a; i < b && !korean; i++) if (isCjk(s.text.codePointAt(i)!)) inWord(s.text[i], false) ? (korean = true) : (east = true)
  })
  if (korean ? !spread : !east) return undefined
  const gapOf = (si: number, i: number) => m.gaps?.get(si)?.get(i) ?? 0
  const takes = (s: TextSeg, si: number, i: number) => !!s.starts[i] && inner(s, si, i) && (spread || s.text[i] === ' ' || gapOf(si, i) > 0 || isCjk(s.text.codePointAt(i)!))
  let [n, spaces, gaps] = [0, 0, 0]
  forEachSeg(m, ln.from, ln.to, (s, a, b, si) => {
    if (s.k !== 'text') return
    for (let i = a; i < b; i++) {
      if (!takes(s, si, i)) continue
      n++
      if (s.text[i] === ' ') spaces += s.adv[i]
      gaps += gapOf(si, i)
    }
  })
  if (!n) return spread ? 'one' : undefined
  const wider = spaces ? Math.min(0.5, extra / spaces) : 0
  const grown = gaps ? Math.min(1, (extra - wider * spaces) / gaps) : 0
  const each = Math.max(0, extra - wider * spaces - grown * gaps) / n
  return (s, si, i) => (takes(s, si, i) ? each + (s.text[i] === ' ' ? wider * s.adv[i] : 0) + grown * gapOf(si, i) : 0)
}

/**
 * A border's line from (x1, y1) to (x2, y2): the middle of the whole. `inner`: the box it is a side of lies above it or
 * left of it (its bottom or right side), so its outer lines are the lower or right ones.
 */
export function borderLine(b: Border, x1: number, y1: number, x2: number, y2: number, inner = false): DrawItem[] {
  const c = color(b.color) ?? { r: 0, g: 0, b: 0, a: 1 }
  const w = b.w * PX
  const paint = { t: 'color' as const, color: c }
  const length = Math.hypot(x2 - x1, y2 - y1)
  const [ux, uy] = length ? [(x2 - x1) / length, (y2 - y1) / length] : [1, 0]
  // (across the line, from its outer side inward)
  const flip = inner ? -1 : 1
  const [nx, ny] = y1 === y2 ? [0, flip] : x1 === x2 ? [flip, 0] : [-uy * flip, ux * flip]
  const point = (along: number, across: number) => ({ x: x1 + ux * along + nx * across, y: y1 + uy * along + ny * across })
  const out: DrawItem[] = []
  for (const s of strips(b.style, b.w)) {
    const own = s.w * PX
    const at = s.at * PX - w / 2
    if (s.wave) {
      const amp = s.wave * PX
      const d = wavePath(length, at + (own + amp) / 2, amp, WAVE * PX).map((g): Seg => {
        if (g.k === 'Z') return g
        const end = point(g.x, g.y)
        if (g.k !== 'C') return { k: g.k, ...end }
        const [a, q] = [point(g.x1, g.y1), point(g.x2, g.y2)]
        return { k: 'C', x1: a.x, y1: a.y, x2: q.x, y2: q.y, ...end }
      })
      out.push({ t: 'path', d, stroke: { paint, width: own } })
    } else if (s.slant && s.dash) {
      const lean = s.slant * PX
      const d: Seg[] = []
      for (let x = 0, i = 0; x < length; x += (s.dash[i] + s.dash[i + 1]) * PX, i = (i + 2) % s.dash.length) {
        const l = Math.min(s.dash[i] * PX, length - x)
        d.push({ k: 'M', ...point(x + lean, at) }, { k: 'L', ...point(x + lean + l, at) }, { k: 'L', ...point(x + l, at + own) }, { k: 'L', ...point(x, at + own) }, { k: 'Z' })
      }
      out.push({ t: 'path', d, fill: paint })
    } else {
      const off = at + own / 2
      out.push({ t: 'path', d: [{ k: 'M', ...point(0, off) }, { k: 'L', ...point(length, off) }], stroke: { paint, width: own, ...(s.dash ? { dash: s.dash.map((v) => v * PX) } : {}) } })
    }
  }
  return out
}

const sameBorder = (a: Border, b: Border) => a === b || (a.w === b.w && a.style === b.style && a.color === b.color && a.space === b.space)

/** the four lines around text from `l` to `r`, outside it */
function boxLines(b: Border, l: number, r: number, t: number, bottom: number): DrawItem[] {
  const d = ((b.space ?? 0) + b.w / 2) * PX
  const [x1, x2, y1, y2, half] = [l - d, r + d, t - d, bottom + d, (b.w * PX) / 2]
  return [borderLine(b, x1 - half, y1, x2 + half, y1), borderLine(b, x1 - half, y2, x2 + half, y2, true), borderLine(b, x1, y1, x1, y2), borderLine(b, x2, y1, x2, y2, true)].flat()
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

/**
 * Draws `s.text[a, b)` from the pen at `x` on `baseline`; returns where the pen ends. `more`: more of the line's text
 * comes after it. `trail`: the room in which the spaces that end the line have their lines too.
 */
function emit(out: DrawItem[], s: TextSeg, a: number, b: number, x: number, baseline: number, extraAt: (i: number) => number, ln: Line, si: number, more = false, trail?: { from: number; to: number }): number {
  const mark = out.length
  const y = baseline - s.rise
  const startX = x
  // where the run's ink ends on the line (the spaces that end a line are not underlined, but for `trail`)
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
        const item: Extract<DrawItem, { t: 'text' }> = {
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
        }
        out.push(...(s.fx ? effectItems(item, s.fx) : [item]))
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
      if (s.marks && s.starts[c] && /[\p{L}\p{N}\p{S}]/u.test(String.fromCodePoint(s.text.codePointAt(c)!))) out.push(emphasis(s, x + adv / 2, y))
      if (p.dx) dx.push(p.dx[i]), dy.push(p.dy![i])
      x += adv
      if (!isSpace(ch)) inkEnd = x
    }
    flush()
  }
  const w = x - startX
  // (spaces alone can begin left of the room: those that end a line of a right-to-left paragraph)
  const from = trail && !more && inkEnd === startX ? Math.max(startX, trail.from) : startX
  const wInk = (more ? x : trail ? Math.max(inkEnd, Math.min(x, trail.to)) : inkEnd) - from
  if (w > 0) {
    const top = y - s.asc
    const h = s.asc + s.desc
    if (s.highlight) out.splice(mark, 0, { t: 'path', d: rectPath(startX, baseline - s.asc - Math.max(0, s.rise), w, h), fill: { t: 'color', color: s.highlight } })
    // (an underline of words only has none under spaces alone)
    const wUl = s.underline?.kind === 'words' ? inkEnd - startX : wInk
    if (s.underline && wUl > 0) out.push(...underline(s, from, y, wUl))
    if (s.strike && wInk > 0) {
      const st = s.strike
      if (st.n === 2) {
        out.push({ t: 'path', d: rectPath(from, y - st.pos - st.th * 1.5, wInk, st.th), fill: { t: 'color', color: s.color } })
        out.push({ t: 'path', d: rectPath(from, y - st.pos + st.th * 0.5, wInk, st.th), fill: { t: 'color', color: s.color } })
      } else out.push({ t: 'path', d: rectPath(from, y - st.pos - st.th / 2, wInk, st.th), fill: { t: 'color', color: s.color } })
    }
    if (s.href) out.push({ t: 'link', x: startX, y: top, w, h, url: s.href })
  }
  return x
}

/** letters with an effect: those under them first (which are no text of their own, see `echo`), then the letters */
function effectItems(item: Extract<DrawItem, { t: 'text' }>, fx: Effect): DrawItem[] {
  const own = fx.line ? { ...item, fill: { ...item.fill, a: 0 }, outline: { color: item.fill, width: fx.line * item.size } } : item
  return [...(fx.under ?? []).map(([x, y, c]) => ({ ...item, x: item.x + x * item.size, y: item.y + y * item.size, fill: color(c)!, echo: true })), own]
}

/** the mark over a letter whose middle is at `x` (or under it): a dot, a circle or a drop */
function emphasis(s: TextSeg, x: number, y: number): DrawItem {
  const { kind, size } = s.marks!
  const paint = { t: 'color' as const, color: s.color }
  const cy = kind === 'underDot' ? y + s.desc + size * 0.3 : y - s.asc - size * 0.22
  const round = (r: number): Seg[] => {
    const k = r * 0.5523
    return [
      { k: 'M', x: x + r, y: cy },
      { k: 'C', x1: x + r, y1: cy + k, x2: x + k, y2: cy + r, x, y: cy + r },
      { k: 'C', x1: x - k, y1: cy + r, x2: x - r, y2: cy + k, x: x - r, y: cy },
      { k: 'C', x1: x - r, y1: cy - k, x2: x - k, y2: cy - r, x, y: cy - r },
      { k: 'C', x1: x + k, y1: cy - r, x2: x + r, y2: cy - k, x: x + r, y: cy },
      { k: 'Z' },
    ]
  }
  if (kind === 'circle') return { t: 'path', d: round(size * 0.1), stroke: { paint, width: size * 0.035 } }
  if (kind === 'comma') {
    const r = size * 0.1
    return { t: 'path', d: [{ k: 'M', x: x - r, y: cy - r }, { k: 'C', x1: x + r * 0.2, y1: cy - r, x2: x + r, y2: cy, x: x + r, y: cy + r }, { k: 'C', x1: x, y1: cy + r, x2: x - r, y2: cy + r * 0.2, x: x - r, y: cy - r }, { k: 'Z' }], fill: paint }
  }
  return { t: 'path', d: round(size * 0.07), fill: paint }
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
