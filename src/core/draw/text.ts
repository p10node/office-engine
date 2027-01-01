/**
 * Paragraphs laid out in a box without a browser: text measured in the host's font files (`FontBook`), lines broken
 * where CSS breaks them (`white-space: pre-wrap`, `overflow-wrap: break-word`), aligned, spaced as CSS spaces lines
 * of a unitless `line-height`, and drawn as glyph runs. Text no file serves is set in Helvetica. Slides, sheets and
 * documents all lay out their text with it.
 */
import { mirrored, orderLine, resolveBidi, RTL } from '../bidi'
import { around, type Around } from '../font/joining'
import { decimalAt } from '../decimal'
import type { FontBook } from '../font/book'
import type { Font } from '../font/font'
import { isHidden } from '../font/text'
import { otherFonts } from './otherfont'
import { stdAdvance, stdCode, stdFont } from './stdfont'
import { rectPath } from './path'
import type { DrawItem, Paint, PlatformFont, Rgba, Seg, StdFont, ImageData } from './types'

export interface RunStyle {
  /** a CSS font-family list (`cssFont()`) */
  font: string
  /** px */
  size: number
  bold?: boolean
  italic?: boolean
  color: Rgba
  underline?: boolean
  /** how the underline is drawn (absent: a single solid line) */
  underlineStyle?: 'double' | 'dotted' | 'dashed' | 'wavy'
  underlineHeavy?: boolean
  /** px added after each character (letter spacing) */
  spacing?: number
  /** the size the line's height goes by, when the run is drawn smaller than it (a small capital) */
  lineSize?: number
  strike?: boolean
  /** `strike` is two lines */
  strikeDouble?: boolean
  /** raised (positive) or lowered, in percent of the size: drawn smaller, as superscript or subscript */
  baseline?: number
  highlight?: Rgba
  /** an outline of the characters; with `hollow` it is all that is drawn of them */
  outline?: { color: Rgba; width: number }
  /** a gradient the outline is drawn with, over the same box as `gradient` */
  outlineGradient?: RunStyle['gradient']
  hollow?: boolean
  /** a gradient over the characters, spanning the box it is given: that of the run's part of a line */
  gradient?: (box: { x: number; y: number; w: number; h: number }) => Extract<Paint, { t: 'linear' | 'radial' }> | null
  /** the underline's color (default: the text's) */
  underlineColor?: Rgba
  caps?: boolean
  href?: string
  /** a link to a page of the same file (see the link item's `dest`); wins over `href` */
  dest?: { page: number; y?: number }
}

export interface ParaRun {
  text: string
  style: RunStyle
  /** a line break */
  br?: boolean
}

export interface ParaSpec {
  runs: ParaRun[]
  align: 'left' | 'center' | 'right' | 'justify'
  /**
   * a right-to-left paragraph: its text starts at the right, `marL` and `indent` are from that side, the bullet is there,
   * and tab stops are measured from it (`align` stays a side of the box)
   */
  rtl?: boolean
  /** justified: the last line too (Excel's "Distributed"); `letters`: with the space between all letters, not only between words (PowerPoint's) */
  distribute?: boolean | 'letters'
  /** px: the left margin of every line, optional right margin, and how far the first line starts from it (negative: a hanging indent) */
  marL: number
  marR?: number
  indent: number
  /** `line-height` as a multiple of each run's size (default 1.2), or in px */
  lineMult?: number
  linePx?: number
  /** px above and below */
  before: number
  after: number
  /**
   * `picture`: drawn in the text's place, 0.7 of its size high on the baseline, `ratio` its width to its height; `keeps`:
   * its size stays where the text is made smaller to fit
   */
  bullet?: { text: string; style: RunStyle; keeps?: true; picture?: { image: ImageData; ratio: number } }
  /** the size of an empty paragraph's line (px) */
  emptySize: number
  /**
   * tab stops by position, px from the box's left, and how far apart they are after the last one. Without both, a tab
   * goes to the next multiple of 96 px from where its line starts.
   */
  tabs?: { pos: number; a: 'left' | 'center' | 'right' | 'decimal' }[]
  tabDef?: number
}

export interface LayoutOptions {
  /** break lines at the width (default true) */
  wrap?: boolean
  /**
   * a line longer than the width runs over on the sides its alignment gives: centred on both, right-aligned to the
   * left (without it, every such line starts at the left)
   */
  spill?: boolean
  /**
   * what a line's height differs from a single one (1.2 of the size) is all above its text, as PowerPoint has it, not half
   * of it below (as CSS); `first`: what the first line of all has above it besides, for a line `mult` single ones high, in
   * shares of its size
   */
  leading?: { first: (mult: number) => number }
  /**
   * the lines are drawn turned by 90° (vertical text), with letters that stand in it: all (`all`: stacked, `gap` more
   * above each in shares of the size) or those East Asian text has upright (`mixed`)
   */
  standing?: { letters: 'all' | 'mixed'; gap?: number }
  /** told of text set in Helvetica: no font file serves it, and the font book has no platform measurer */
  onMissing?: (font: string) => void
}

/** a measured piece of a run: glyphs from one font, positions in px, clusters in the run's text */
interface Piece {
  font: Font | StdFont | PlatformFont
  glyphs: number[]
  advances: number[]
  dx?: number[]
  dy?: number[]
  clusters: number[]
  /** the run's text the piece stands for: [from, to) */
  from: number
  to: number
  /** clusters in order ('asc'), in reverse (right to left, 'desc'), or neither (a shaper reordered them) */
  order: 'asc' | 'desc' | null
  synthetic?: { bold?: boolean; italic?: boolean }
  ascent: number
  descent: number
}

interface Measured {
  text: string
  style: RunStyle
  /** the drawn size: smaller for superscript and subscript */
  size: number
  rise: number
  pieces: Piece[]
  /** for each UTF-16 unit of the text, how far it moves the pen (a ligature's width goes to its first character) */
  adv: Float64Array
  /** 1 where a cluster starts: a line is never broken inside one (a character of two UTF-16 units, a letter and its marks) */
  starts: Uint8Array
  /**
   * the letters that stand in turned lines, by where their cluster starts: how wide each is, its height along the line and
   * what is left free before it */
  standing?: Map<number, { w: number; h: number; gap: number }>
  ascent: number
  descent: number
  br?: boolean
  /** its embedding level, in a paragraph with right-to-left text (odd: drawn from right to left) */
  lvl?: number
  /** the paragraph's run it is (a part of), and where in its text it begins */
  of: Pos
}

/**
 * The runs of a paragraph measured; one with right-to-left text (or itself right to left) cut where the level changes,
 * the levels resolved over all of its text.
 */
async function measureRuns(book: FontBook, runs: ParaRun[], opts: LayoutOptions, rtl: boolean): Promise<Measured[]> {
  const out: Measured[] = []
  if (!rtl && !runs.some((r) => RTL.test(r.text))) {
    for (const [k, r] of runs.entries()) out.push(...(await measureRun(book, r, opts, { run: k, at: 0 })))
    return out
  }
  const texts = runs.map((r) => (r.style.caps ? r.text.toUpperCase() : r.text))
  // (all of the paragraph's text, a line break where a run ends in one)
  const whole = runs.map((r, k) => texts[k] + (r.br ? '\n' : '')).join('')
  const levels = resolveBidi(texts.join(''), rtl ? 1 : 0)
  let at = 0
  let from = 0
  for (const [k, r] of runs.entries()) {
    const text = texts[k]
    let a = 0
    do {
      let b = a + 1
      while (b < text.length && levels[at + b] === levels[at + a]) b++
      // (a letter joins with its neighbour whatever run that one is in)
      out.push(...(await measureRun(book, { ...r, text: text.slice(a, b) }, opts, { run: k, at: a }, levels[at + a] ?? (rtl ? 1 : 0), around(whole, from + a, from + b))))
      a = b
    } while (a < text.length)
    at += text.length
    from += text.length + (r.br ? 1 : 0)
  }
  return out
}

/** Helvetica's line metrics as browsers take them from Arial, which stands in for it */
const STD_ASCENT = 0.905
const STD_DESCENT = 0.212

const DEFAULT_TAB = 96

/** `height`: the ascent and descent the run's lines go by, where those are not of its own font */
async function measureRun(book: FontBook, run: ParaRun, opts: LayoutOptions, of: Pos, lvl?: number, outer?: Around, height?: { ascent: number; descent: number }): Promise<Measured[]> {
  const odd = !!((lvl ?? 0) & 1)
  const st = run.style
  const text = st.caps ? run.text.toUpperCase() : run.text
  const size = st.baseline ? st.size * 0.65 : st.size
  const rise = st.baseline ? (st.baseline / 100) * st.size : 0
  const weight = st.bold ? 700 : 400
  const m = await book.measure({ text, font: st.font, size, weight, italic: !!st.italic, ...(odd ? { rtl: true } : {}), ...(outer ? { around: outer } : {}) })
  // characters its fonts have not, in the font of another file that has them (a platform finds one by itself): the line
  // stays as high as the text's own font makes it
  const others = book.platform ? undefined : await otherFonts(book, m, text, st.font, st)
  if (others) {
    const own = height ?? (m.ascent || m.descent ? { ascent: m.ascent, descent: m.descent } : { ascent: STD_ASCENT * size, descent: STD_DESCENT * size })
    const out: Measured[] = []
    for (const p of others) out.push(...(await measureRun(book, { text: text.slice(p.from, p.to), style: { ...st, font: p.font } }, opts, { run: of.run, at: of.at + p.from }, lvl, around(text, p.from, p.to, outer), own)))
    return out
  }
  const adv = new Float64Array(text.length)
  const starts = new Uint8Array(text.length)
  const pieces: Piece[] = []
  let ascent = height?.ascent ?? m.ascent
  let descent = height?.descent ?? m.descent
  for (const p of m.pieces) {
    if (p.font && p.run) {
      const k = size / p.font.unitsPerEm
      const r = p.run
      const clusters = r.clusters.map((c) => c + p.from)
      const advances = r.advances.map((a) => a * k)
      clusters.forEach((c, i) => ((adv[c] += advances[i]), (starts[c] = 1)))
      const line = p.font.lineMetrics()
      const synthetic = { bold: weight >= 600 && p.font.weight < 600, italic: !!st.italic && !p.font.italic }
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
        ascent: line.ascent * k,
        descent: line.descent * k,
      })
    } else if (book.platform) {
      // no file, and the platform paints the page: its own characters, in its own fonts
      const platform: PlatformFont = { css: st.font, weight, italic: !!st.italic }
      const pm = await book.platform({ text: text.slice(p.from, p.to), font: platform.css, size, weight, italic: platform.italic })
      const clusters = pm.clusters.map((c) => c + p.from)
      clusters.forEach((c, i) => ((adv[c] += pm.advances[i]), (starts[c] = 1)))
      // (a run some file serves keeps that file's line)
      if (!m.ascent && !m.descent) (ascent = Math.max(ascent, pm.ascent)), (descent = Math.max(descent, pm.descent))
      pieces.push({ font: platform, glyphs: clusters.map(() => 0), advances: pm.advances, clusters, from: p.from, to: p.to, order: 'asc', ascent: pm.ascent, descent: pm.descent })
    } else {
      // no file: Helvetica, one code per character
      const font = stdFont(st.bold, st.italic)
      const glyphs: number[] = []
      const advances: number[] = []
      const clusters: number[] = []
      for (let i = p.from; i < p.to; ) {
        const cp = text.codePointAt(i)!
        const code = stdCode(odd ? mirrored(cp) : cp)
        const w = (stdAdvance(cp, code, !!st.bold) * size) / 1000
        glyphs.push(code)
        advances.push(w)
        clusters.push(i)
        adv[i] += w
        starts[i] = 1
        i += cp > 0xffff ? 2 : 1
      }
      if (!/^\s*$/.test(text.slice(p.from, p.to))) opts.onMissing?.(st.font)
      pieces.push({ font, glyphs, advances, clusters, from: p.from, to: p.to, order: 'asc', ascent: STD_ASCENT * size, descent: STD_DESCENT * size })
    }
  }
  if (!ascent && !descent) {
    ascent = STD_ASCENT * size
    descent = STD_DESCENT * size
  }
  const standing = opts.standing && stand(text, adv, starts, opts.standing, size, ascent + descent)
  if (st.lineSize) (ascent *= st.lineSize / st.size), (descent *= st.lineSize / st.size)
  if (st.spacing) {
    // (after the last glyph of each cluster; none after a character that is not drawn)
    for (const p of pieces) {
      p.clusters.forEach((c, i) => {
        if (c === p.clusters[i + 1] || text[c] === '\t' || isHidden(text.codePointAt(c)!)) return
        p.advances[i] += st.spacing!
        adv[c] += st.spacing!
      })
    }
  }
  return [{ text, style: st, size, rise, pieces, adv, starts, ascent, descent, of, br: run.br, ...(standing?.size ? { standing } : {}), ...(lvl !== undefined ? { lvl } : {}) }]
}

/** letters that lie on their side in vertical East Asian text though they are of it: brackets, dashes, halfwidth forms */
const LIES = /[\u3008-\u3011\u3014-\u301F\u3030\u30A0\u30FC\uFE59-\uFE5E\uFF08\uFF09\uFF0D\uFF1A-\uFF1E\uFF3B\uFF3D\uFF3F\uFF5B-\uFFDF\uFFE3\uFFE8-\uFFEF]/
/** those that stand (UAX #50, by its blocks) */
const stands = (cp: number, c: string) => ((cp >= 0x1100 && cp <= 0x11ff) || isCjk(cp) || (cp >= 0xa000 && cp <= 0xa4cf) || (cp >= 0xa960 && cp <= 0xa97f) || (cp >= 0x1f000 && cp <= 0x1faff)) && !LIES.test(c)

/** gives each letter of `text` that stands in a turned line the height it takes along it: an ideograph its size, another its font's */
function stand(text: string, adv: Float64Array, starts: Uint8Array, how: NonNullable<LayoutOptions['standing']>, size: number, height: number): NonNullable<Measured['standing']> {
  const out: NonNullable<Measured['standing']> = new Map()
  for (let i = 0; i < text.length; i++) {
    if (!starts[i] || /[\t\n\r\v]/.test(text[i])) continue
    const cp = text.codePointAt(i)!
    const own = stands(cp, text[i])
    if (isHidden(cp) || !(own || how.letters === 'all')) continue
    let w = adv[i]
    for (let k = i + 1; k < text.length && !starts[k]; k++) (w += adv[k]), (adv[k] = 0)
    const h = own || isCjk(cp) ? size : height
    const gap = (how.gap ?? 0) * size
    out.set(i, { w, h, gap })
    adv[i] = h + gap
  }
  return out
}

function orderOf(clusters: number[]): 'asc' | 'desc' | null {
  let asc = true
  let desc = true
  for (let i = 1; i < clusters.length; i++) {
    if (clusters[i] < clusters[i - 1]) asc = false
    if (clusters[i] > clusters[i - 1]) desc = false
  }
  return asc ? 'asc' : desc ? 'desc' : null
}

/** the glyphs of a piece that stand for text in [a, b), in drawing order: found by halving where clusters are in order */
function glyphIndices(p: Piece, a: number, b: number): number[] {
  const cl = p.clusters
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
  const span = (lo: number, hi: number) => Array.from({ length: Math.max(0, hi - lo) }, (_, k) => lo + k)
  if (p.order === 'asc') return span(first((c) => c >= a), first((c) => c >= b))
  if (p.order === 'desc') return span(first((c) => c < b), first((c) => c < a))
  // (reordered by a shaper: every glyph looked at)
  const out: number[] = []
  cl.forEach((c, i) => c >= a && c < b && out.push(i))
  return out
}

/** a place in a paragraph: run and UTF-16 index in its text */
interface Pos {
  run: number
  at: number
}

interface Line {
  from: Pos
  /** exclusive */
  to: Pos
  /** the width of what is drawn (without trailing spaces) */
  width: number
  /** the line ends the paragraph or at a break: not stretched when justified */
  last: boolean
}

const isSpace = (c: string) => c === ' ' || c === '\t' || c === '　'
/** characters a line breaks after or around: CJK ideographs, kana, Hangul (each a word of its own) */
const isCjk = (cp: number) => (cp >= 0x2e80 && cp <= 0x9fff) || (cp >= 0xac00 && cp <= 0xd7af) || (cp >= 0xf900 && cp <= 0xfaff) || (cp >= 0xff00 && cp <= 0xffef) || (cp >= 0x20000 && cp <= 0x323af)

export interface LaidOut {
  /** drawing commands with (0, 0) at the box's top left */
  items: DrawItem[]
  /** the height the paragraphs take */
  height: number
  /** the widest line */
  width: number
  /**
   * each line (an empty paragraph is one): its top and bottom, and the items drawn for it, `items[start, end)`: what a
   * caller needs to flow lines into columns or pages; how wide it is, and where in the paragraph's runs it starts and ends.
   * `own`: with `leading`, how much of it at its bottom is a line of single spacing, the rest being room above the text
   */
  lines?: { top: number; bottom: number; start: number; end: number; width: number; own?: number; para: number; from: Pos; stop: Pos }[]
}

/**
 * Lays out paragraphs in a box `width` px wide, the first line's top at 0. Text that does not fit the height is laid
 * out all the same: the caller anchors and clips.
 */
export async function layoutParagraphs(book: FontBook, paras: ParaSpec[], width: number, opts: LayoutOptions = {}): Promise<LaidOut> {
  const items: DrawItem[] = []
  const laidLines: NonNullable<LaidOut['lines']> = []
  let y = 0
  let widest = 0
  /** what stands above the first line of all when a line of text of `size` px is `height` px high */
  const lead = (height: number, size: number) => (opts.leading && !laidLines.length && size > 0 ? opts.leading.first(height / (size * 1.2)) * size : 0)
  for (const [para, p] of paras.entries()) {
    y += p.before
    const rtl = !!p.rtl
    const runs = await measureRuns(book, p.runs, opts, rtl)
    // (its strikethrough is drawn over all of its room, not over its characters alone)
    const struck = !!p.bullet?.style.strike && !p.bullet.picture
    const marks = p.bullet && p.runs.some((r) => r.text || r.br) ? await measureRuns(book, [{ text: p.bullet.text, style: { ...p.bullet.style, strike: false } }], opts, rtl) : undefined
    const bullet = marks?.[0]
    const markWidth = marks?.reduce((w, m) => w + m.adv.reduce((a, b) => a + b, 0), 0) ?? 0
    // the bullet takes the room the indents give it, or its own width (see `markPlace` in pptx/textframe.ts)
    const place = bullet ? { at: Math.max(0, p.marL + Math.min(0, p.indent)), room: Math.abs(p.indent) } : undefined
    const picture = bullet ? p.bullet!.picture : undefined
    // (a very wide picture is made to fit three times its height: the values come from the file)
    const pictureH = picture ? 0.7 * bullet!.size : 0
    const pictureW = picture ? pictureH * Math.min(3, picture.ratio) : 0
    const markW = picture ? pictureW : markWidth
    const bulletW = place ? Math.max(place.room, markW) : 0
    const marR = p.marR ?? 0
    const firstX = place ? place.at + bulletW : p.marL + p.indent
    const avail = (first: boolean) => Math.max(0, width - marR - (first ? firstX : p.marL))
    const lines = breakLines(runs, avail, opts.wrap !== false, p, width - marR, firstX)
    const empty = !lines.length || runs.every((r) => !r.text.length && !r.br)
    if (empty) {
      // an empty paragraph is one line of its end size
      const h = p.linePx ?? p.emptySize * (p.lineMult ?? 1.2)
      const top = y
      y += lead(h, p.emptySize)
      laidLines.push({ top, bottom: y + h, start: items.length, end: items.length, width: 0, ...(opts.leading ? { own: Math.min(h, p.emptySize * 1.2) } : {}), para, from: { run: 0, at: 0 }, stop: { run: 0, at: 0 } })
      y += h + p.after
      continue
    }
    lines.forEach((line, li) => {
      const lineTop = y
      const lineStart = items.length
      const x0 = li === 0 ? firstX : p.marL
      // the line's height: each run's box (its size × the multiple, or the px height) around its baseline, as CSS
      // centres an inline box's glyphs in its line-height
      let above = 0
      let below = 0
      let size = 0
      const holds = (r: Measured) => {
        const own = r.style.lineSize ?? r.size
        const lh = p.linePx ?? own * (p.lineMult ?? 1.2)
        const under = r.descent + ((opts.leading ? own * 1.2 : lh) - (r.ascent + r.descent)) / 2
        above = Math.max(above, lh - under + r.rise)
        below = Math.max(below, under - r.rise)
        size = Math.max(size, own)
      }
      forEach(runs, line, holds)
      // (the bullet has no part in it, however large it is; but one before nothing but a break stands on a line of text)
      if (li === 0 && bullet && !above && !below) {
        size = runs[line.from.run]?.size ?? p.emptySize
        const lh = p.linePx ?? size * (p.lineMult ?? 1.2)
        below = ((opts.leading ? size * 1.2 : lh) - ((bullet.ascent - bullet.descent) * size) / bullet.size) / 2
        above = lh - below
      }
      // a line of nothing but a break: as high as an empty paragraph
      if (!above && !below) {
        size = p.linePx === undefined ? p.emptySize : (runs[line.from.run]?.size ?? p.emptySize)
        above = p.linePx ?? size * (p.lineMult ?? 1.2)
      }
      y += lead(above + below, size)
      const baseline = y + above
      const room = avail(li === 0)
      const extra = Math.max(0, room - line.width)
      const free = opts.spill ? room - line.width : extra
      // justified: the room left goes to the spaces between words (not to those that end the line)
      const just: Stretch = { stretch: 0, spaces: 0 }
      if (p.align === 'justify' && p.distribute === 'letters') {
        const { gaps, n } = letterGaps(runs, line)
        if (n) (just.stretch = extra / n), (just.gaps = gaps)
      } else if (p.align === 'justify' && (!line.last || p.distribute)) {
        let pending = 0
        forEach(runs, line, (r, a, b) => {
          for (let i = a; i < b; i++) {
            if (r.text[i] === ' ') pending++
            else if (!isSpace(r.text[i])) (just.spaces += pending), (pending = 0)
          }
        })
        just.stretch = just.spaces ? extra / just.spaces : 0
      }
      // (in a right-to-left paragraph the indents are at the right, and a justified line that is not stretched, the last
      // one or one without a space between words, begins there)
      let x = (rtl ? marR : x0) + (p.align === 'center' ? free / 2 : p.align === 'right' || (rtl && p.align === 'justify' && !just.stretch && p.distribute !== true) ? free : 0)
      // The bullet goes with its line, at the start of its room. `along`: how far that is from where the paragraph begins
      const along = (place?.at ?? 0) + free * (p.align === 'center' ? 0.5 : p.align === (rtl ? 'left' : 'right') ? 1 : 0)
      const markX = rtl ? width - along - markW : along
      if (li === 0 && picture) {
        const h = Math.min(pictureH, pictureW / picture.ratio)
        items.push({ t: 'image', image: picture.image, x: markX, y: baseline - (pictureH + h) / 2, w: pictureW, h })
      } else if (li === 0 && marks) drawParts(items, orderLine(marks.map((m): [Measured, number, number] => [m, 0, m.text.length]), rtl ? 1 : 0, ([m]) => m.lvl ?? 0, ([, , b]) => b).parts, markX, baseline)
      if (li === 0 && struck && bullet) items.push(...strike(p.bullet!.style, rtl ? width - along - bulletW : along, baseline, bulletW, bullet.size))
      let parts: [Measured, number, number][] = []
      forEach(runs, line, (r, a, b) => void parts.push([r, a, b]))
      let trail = new Set<[Measured, number, number]>()
      if (rtl || parts.some(([r]) => r.lvl)) {
        const ordered = orderLine(parts, rtl ? 1 : 0, ([r]) => r.lvl ?? 0, inkEnd(parts))
        parts = ordered.parts
        trail = new Set(ordered.trail)
        // (the spaces that end a line of a right-to-left paragraph hang out at its left)
        if (rtl) for (const [r, a, b] of trail) for (let i = a; i < b; i++) x -= r.adv[i]
      }
      for (const part of parts) x = emit(items, part[0], part[1], part[2], x, baseline, trail.has(part) ? { stretch: 0, spaces: 0 } : just)
      widest = Math.max(widest, x0 + line.width + marR)
      y = baseline + below
      const inRuns = ({ run, at }: Pos): Pos => (runs[run] ? { run: runs[run].of.run, at: runs[run].of.at + at } : { run: p.runs.length, at: 0 })
      laidLines.push({ top: lineTop, bottom: y, start: lineStart, end: items.length, width: x0 + line.width + marR, ...(opts.leading ? { own: Math.min(above + below, size * 1.2) } : {}), para, from: inRuns(line.from), stop: inRuns(line.to) })
    })
    y += p.after
  }
  return { items, height: y, width: widest, lines: laidLines }
}

/** the room a justified line has left: `stretch` px for each of its `spaces`, or at each of the `gaps` between its letters */
interface Stretch {
  stretch: number
  spaces: number
  gaps?: Map<Measured, Set<number>>
}

/** letters that are written joined: nothing goes between two of them */
const JOINED = /[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Mongolian}\p{Script=Nko}]/u
const letters = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter(undefined, { granularity: 'grapheme' }) : undefined

/**
 * The letters of a line that have a gap at their right: all but the last one (the spaces that end the line are not of
 * it). In right-to-left text all but the first, which is the one at the right.
 */
function letterGaps(runs: Measured[], line: Line): { gaps: Map<Measured, Set<number>>; n: number } {
  const all: { r: Measured; at: number; text: string }[] = []
  forEach(runs, line, (r, a, b) => {
    const text = r.text.slice(a, b)
    if (letters) for (const s of letters.segment(text)) all.push({ r, at: a + s.index, text: s.segment })
    else for (let i = a; i < b; i++) all.push({ r, at: i, text: r.text[i] })
  })
  while (all.length && isSpace(all[all.length - 1].text)) all.pop()
  // (a tab goes to its place: the room is that of what comes after the last one)
  const from = all.map((l) => l.text).lastIndexOf('\t') + 1
  const gaps = new Map<Measured, Set<number>>()
  let n = 0
  for (let i = from; i < all.length - 1; i++) {
    const [one, next] = [all[i], all[i + 1]]
    if (JOINED.test(one.text) && JOINED.test(next.text)) continue
    // (a letter with its accents: after the last of them, where it is drawn from the left)
    const [r, at] = (one.r.lvl ?? 0) & 1 ? [next.r, next.at] : [one.r, one.at + one.text.length - 1]
    gaps.set(r, (gaps.get(r) ?? new Set<number>()).add(at))
    n++
  }
  return { gaps, n }
}

/** where in each part of a line the spaces that end the line begin */
function inkEnd(parts: [Measured, number, number][]): (part: [Measured, number, number]) => number {
  let k = parts.length
  let at = 0
  while (k > 0) {
    const [r, a, b] = parts[k - 1]
    at = b
    while (at > a && isSpace(r.text[at - 1])) at--
    if (at > a) break
    k--
  }
  const last = parts[k - 1]
  const after = new Set(parts.slice(k))
  return (part) => (part === last ? at : after.has(part) ? part[1] : part[2])
}

/** parts of a line drawn one after the other from `x` */
function drawParts(items: DrawItem[], parts: [Measured, number, number][], x: number, baseline: number): number {
  for (const [r, a, b] of parts) x = emit(items, r, a, b, x, baseline, { stretch: 0, spaces: 0 })
  return x
}

/** each run's part of a line: `fn(run, from, to)` */
function forEach(runs: Measured[], line: Line, fn: (r: Measured, from: number, to: number) => void) {
  for (let k = line.from.run; k <= line.to.run && k < runs.length; k++) {
    const r = runs[k]
    const a = k === line.from.run ? line.from.at : 0
    const b = k === line.to.run ? line.to.at : r.text.length
    if (b > a || (r.br && k < line.to.run)) fn(r, a, b)
  }
}

/**
 * The width of what stands after the tab at (`k`, `i`), up to the next tab or line end; `decimal`: of what is before
 * its decimal symbol
 */
function following(runs: Measured[], k: number, i: number, decimal: boolean): number {
  let w = 0
  let left = -1
  if (decimal) {
    let text = ''
    for (let kk = k, at = i + 1; kk < runs.length && !runs[kk].br && !/[\t\n\r\v]/.test(text); kk++, at = 0) text += runs[kk].text.slice(at)
    left = decimalAt(text.split(/[\t\n\r\v]/, 1)[0])
  }
  for (let kk = k, at = i + 1; kk < runs.length; kk++, at = 0) {
    const r = runs[kk]
    if (r.br) return w
    for (let ii = at; ii < r.text.length; ii++) {
      const c = r.text[ii]
      if (c === '\t' || c === '\n' || c === '\r' || c === '\v') return w
      if (left-- === 0) return w
      w += r.adv[ii]
    }
  }
  return w
}

/**
 * The width of the tab at (`k`, `i`), the pen at `x` px from the box's left: to the next stop set, past the last one to
 * the next default stop, and on a first line that hangs, to the margin the other lines start at.
 */
function tabWidth(p: ParaSpec, runs: Measured[], k: number, i: number, x: number, first: boolean, edge: number): number {
  const every = p.tabDef ?? DEFAULT_TAB
  let stop: { pos: number; a: string } | undefined = p.tabs?.find((t) => t.pos > x + 0.5)
  if (first && x < p.marL - 0.5 && !(stop && stop.pos <= p.marL + 0.5)) stop = { pos: p.marL, a: 'left' }
  // (PowerPoint: the text at a right, centre or decimal stop past the box ends at its edge, on its line)
  if (stop && stop.a !== 'left' && stop.pos > edge + 0.5) stop = { pos: edge, a: 'right' }
  stop ??= { pos: every > 0 ? (Math.floor((x + 0.5) / every) + 1) * every : x, a: 'left' }
  const w = stop.pos - x
  if (stop.a === 'left') return Math.max(0, w)
  const after = following(runs, k, i, stop.a === 'decimal')
  return Math.max(0, w - (stop.a === 'center' ? after / 2 : after))
}

/** greedy line breaking: a line ends at the last break opportunity that fits, or inside a word longer than the line */
function breakLines(runs: Measured[], avail: (first: boolean) => number, wrap: boolean, para: ParaSpec, edge: number, firstX: number): Line[] {
  const lines: Line[] = []
  let start: Pos = { run: 0, at: 0 }
  let width = 0
  /** after the last break opportunity: where the line would end, and its width without trailing spaces */
  let brk: { pos: Pos; width: number } | null = null
  /** the width up to the end of the last non-space */
  let inked = 0
  /** the first character of the cluster the loop is in */
  let base = 0
  const push = (to: Pos, w: number, last: boolean) => {
    lines.push({ from: start, to, width: w, last })
    start = to
  }
  for (let k = 0; k < runs.length; k++) {
    const r = runs[k]
    if (r.br) {
      push({ run: k, at: 0 }, inked, true)
      start = { run: k + 1, at: 0 }
      width = inked = 0
      brk = null
      continue
    }
    for (let i = 0; i < r.text.length; i++) {
      const c = r.text[i]
      const cp = r.text.codePointAt(i)!
      let w = r.adv[i]
      // inside a cluster: no break here, nor a line end; after its last unit, a line can end after an ideograph
      if (i > 0 && !r.starts[i] && c !== '\n' && c !== '\r' && c !== '\v' && c !== '\t') {
        width += w
        inked = width
        if (isCjk(base) && (i + 1 >= r.text.length || r.starts[i + 1])) brk = { pos: { run: k, at: i + 1 }, width: inked }
        continue
      }
      base = cp
      if (c === '\t') {
        if (para.tabs || para.tabDef !== undefined) {
          const first = lines.length === 0
          // (from the box's left: where the line starts, and what is on it)
          w = tabWidth(para, runs, k, i, width + (first ? firstX : para.marL), first, wrap ? edge : Infinity)
        } else w = (Math.floor(width / DEFAULT_TAB) + 1) * DEFAULT_TAB - width
        r.adv[i] = w
      }
      if (c === '\n' || c === '\r' || c === '\v') {
        push({ run: k, at: i }, inked, true)
        start = { run: k, at: i + 1 }
        width = inked = 0
        brk = null
        continue
      }
      // (after the spaces a full line ends with, a direction mark is no text that needs a line)
      if (!w && isHidden(cp)) continue
      const space = isSpace(c)
      // a break before an ideograph
      if (!space && isCjk(cp) && width > 0) brk = { pos: { run: k, at: i }, width: inked }
      if (!space && wrap && width + w > avail(lines.length === 0) + 0.01 && width > 0) {
        // past the end: break at the last opportunity, else here (a word longer than the line)
        const at = brk ?? { pos: { run: k, at: i }, width: inked }
        push(at.pos, at.width, false)
        // measure again from the new start to here
        width = 0
        inked = 0
        for (let kk = at.pos.run; kk <= k; kk++) {
          const rr = runs[kk]
          for (let ii = kk === at.pos.run ? at.pos.at : 0; ii < (kk === k ? i : rr.text.length); ii++) {
            width += rr.adv[ii]
            if (!isSpace(rr.text[ii])) inked = width
          }
        }
        brk = null
      }
      width += w
      if (!space) inked = width
      // after spaces, hyphens and ideographs, a line can end
      if (space || c === '-' || c === '‐' || c === '/' || isCjk(cp)) {
        const next = i + 1 < r.text.length ? r.text[i + 1] : k + 1 < runs.length ? runs[k + 1].text[0] : ''
        const whole = i + 1 >= r.text.length || r.starts[i + 1]
        if (whole && !(space && next && isSpace(next))) brk = { pos: { run: k, at: i + 1 }, width: inked }
      }
    }
  }
  // (a break that ends the paragraph leaves an empty line, as high as an empty paragraph)
  if (runs[runs.length - 1]?.br) return push({ run: runs.length, at: 0 }, 0, true), lines
  const end = { run: runs.length - 1, at: runs[runs.length - 1]?.text.length ?? 0 }
  if (runs.length && (start.run < end.run || (start.run === end.run && start.at < end.at) || !lines.length)) push(end, inked, true)
  return lines
}

/** draws `r.text[a, b)` from the pen at `x` on `baseline`; returns where the pen ends */
function emit(items: DrawItem[], r: Measured, a: number, b: number, x: number, baseline: number, just: Stretch): number {
  const mark = items.length
  const end = r.standing ? standingGlyphs(items, r, a, b, x, baseline - r.rise, just) : glyphs(items, r, a, b, x, baseline - r.rise, just)
  decorate(items, mark, r, x, baseline - r.rise, end - x)
  return end
}

/** marks that stand in the lower left of their square across, and in the upper right of it in vertical text */
const HANGS = /[\u3001\u3002\uFF0C\uFF0E]/

/** the same for a run with letters that stand in turned lines: each is turned back about the middle of its place */
function standingGlyphs(items: DrawItem[], r: Measured, a: number, b: number, x: number, y: number, just: Stretch): number {
  // (what is between the line's middle and the baseline, of a letter on its side and of one that stands)
  const middle = (r.ascent - r.descent) / 2
  for (let i = a; i < b; ) {
    const own = r.standing!.get(i)
    let to = i + 1
    while (to < b && (own ? !r.starts[to] : !r.standing!.has(to))) to++
    if (!own) x = glyphs(items, r, i, to, x, y, just)
    else {
      const letter: DrawItem[] = []
      const off = HANGS.test(r.text[i]) ? 0.58 * r.size : 0
      glyphs(letter, r, i, to, off - own.w / 2, middle - off, { stretch: 0, spaces: 0 })
      if (letter.length) items.push({ t: 'group', transform: [0, -1, 1, 0, x + own.gap + own.h / 2, y - middle], items: letter })
      x += r.adv[i]
      if (just.spaces > 0 && r.text[i] === ' ') (x += just.stretch), just.spaces--
      for (let j = i; j < to; j++) if (just.gaps?.get(r)?.has(j)) x += just.stretch
    }
    i = to
  }
  return x
}

/** draws the glyphs of `r.text[a, b)` from the pen at `x` on `y`; returns where the pen ends */
function glyphs(items: DrawItem[], r: Measured, a: number, b: number, x: number, y: number, just: Stretch): number {
  const st = r.style
  // the pieces in the line: they follow one another through the text, so the first is found by halving
  let lo = 0
  let hi = r.pieces.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (r.pieces[mid].to > a) hi = mid
    else lo = mid + 1
  }
  let end = lo
  while (end < r.pieces.length && r.pieces[end].from < b) end++
  // (right-to-left text: its pieces go from the last to the first, and so do the glyphs laid out here; a shaper's are in
  // drawing order already)
  const rtl = !!((r.lvl ?? 0) & 1)
  for (let k = lo; k < end; k++) {
    const p = r.pieces[rtl ? end - 1 - (k - lo) : k]
    // the piece's part of the line: its own text, so a copy gives each character once
    const from = Math.max(a, p.from)
    const to = Math.min(b, p.to)
    if (to <= from) continue
    const indices = glyphIndices(p, from, to)
    if (rtl && p.order === 'asc') indices.reverse()
    const glyphs: number[] = []
    const advances: number[] = []
    const clusters: number[] = []
    const dx: number[] = []
    const dy: number[] = []
    let px = x
    let stretched = false
    const gaps = just.gaps?.get(r)
    for (const [k, i] of indices.entries()) {
      const c = p.clusters[i]
      const ch = r.text[c]
      let adv = ch === '\t' ? r.adv[c] : p.advances[i]
      if (just.spaces > 0 && ch === ' ') (adv += just.stretch), just.spaces--, (stretched = true)
      // (letters drawn as one, or one drawn as several: their gaps are after the last of it)
      if (gaps && p.clusters[indices[k + 1]] !== c) for (let j = c; j < to && (j === c || !r.starts[j]); j++) if (gaps.has(j)) (adv += just.stretch), (stretched = true)
      x += adv
      if (ch === '\t') {
        // a tab moves the pen and draws nothing (its glyph would be a box, or a question mark)
        if (advances.length) advances[advances.length - 1] += adv
        else px = x
        continue
      }
      glyphs.push(p.glyphs[i])
      advances.push(adv)
      clusters.push(c - from)
      if (p.dx) dx.push(p.dx[i]), dy.push(p.dy![i])
    }
    if (!glyphs.length) continue
    const text = r.text.slice(from, to)
    // spaces draw nothing: a run of them is only a move
    if (((st.color.a > 0 && !st.hollow) || st.outline) && /\S/.test(text)) {
      items.push({
        t: 'text',
        x: px,
        y,
        size: r.size,
        font: p.font,
        glyphs,
        advances,
        ...(p.dx ? { dx, dy } : {}),
        text,
        clusters,
        fill: st.hollow ? { ...st.color, a: 0 } : st.color,
        ...(rtl ? { rtl } : {}),
        ...(stretched ? { stretched } : {}),
        ...(st.outline ? { outline: st.outline } : {}),
        ...(p.synthetic ? { synthetic: p.synthetic } : {}),
      })
    }
  }
  return x
}

/** draws the texts of `items`, from `mark` on, in the gradients of their run, which go over `box` */
function paintOver(items: DrawItem[], mark: number, st: RunStyle, box: { x: number; y: number; w: number; h: number }) {
  const paint = !st.hollow && st.gradient?.(box)
  const edge = st.outline && st.outlineGradient?.(box)
  for (let i = mark; i < items.length; i++) {
    const it = items[i]
    if (it.t === 'text') items[i] = { ...it, ...(paint ? { paint } : {}), ...(edge && it.outline ? { outline: { ...it.outline, paint: edge } } : {}) }
    // (a letter that stands in a turned line, see `standingGlyphs`: the box as that letter has it)
    else if (it.t === 'group' && it.transform) paintOver(it.items, 0, st, { x: it.transform[5] - box.y - box.h, y: box.x - it.transform[4], w: box.h, h: box.w })
  }
}

/** what goes with the glyphs `items[mark…]` of a run drawn from `startX`, `w` wide: highlight, gradient, lines and links */
function decorate(items: DrawItem[], mark: number, r: Measured, startX: number, y: number, w: number) {
  const st = r.style
  if (w > 0) {
    const top = y - r.ascent
    const h = r.ascent + r.descent
    // (a highlight is behind the run's text)
    if (st.highlight) items.splice(mark, 0, { t: 'path', d: rectPath(startX, top, w, h), fill: { t: 'color', color: st.highlight } })
    // the lines a browser draws: under the baseline by a tenth of the size, through it at a third
    const thick = Math.max(0.5, r.size / 15)
    if (st.gradient || (st.outline && st.outlineGradient)) paintOver(items, mark, st, { x: startX, y: top, w, h })
    if (st.underline) items.push(...underline(st, startX, y + r.size * 0.1, w, thick))
    if (st.strike) items.push(...strike(st, startX, y, w, r.size))
    if (st.dest) items.push({ t: 'link', x: startX, y: top, w, h, url: '', dest: st.dest })
    else if (st.href) items.push({ t: 'link', x: startX, y: top, w, h, url: st.href })
  }
}

/** the line through text of `size` px on the baseline `y`, `w` long from `x`; two lines stand as far above and below its place */
function strike(st: RunStyle, x: number, y: number, w: number, size: number): DrawItem[] {
  const thick = Math.max(0.5, size / 15)
  return (st.strikeDouble ? [-thick, thick] : [0]).map((by) => ({ t: 'path', d: rectPath(x, y - size * 0.3 + by, w, thick), fill: { t: 'color', color: st.color } }))
}

/** an underline from (`x`, `y`) down, `w` long: solid lines as rectangles, the rest as strokes */
function underline(st: RunStyle, x: number, y: number, w: number, thick: number): DrawItem[] {
  const color = st.underlineColor ?? st.color
  const t = st.underlineHeavy ? thick * 2 : thick
  const solid = (top: number): DrawItem => ({ t: 'path', d: rectPath(x, top, w, t), fill: { t: 'color', color } })
  const paint = { t: 'color' as const, color }
  switch (st.underlineStyle) {
    case undefined:
      return [solid(y)]
    case 'double':
      return [solid(y), solid(y + 2 * t)]
    case 'wavy': {
      const half = 2 * t
      const d: Seg[] = [{ k: 'M', x, y: y + t }]
      for (let a = 0, up = 1; a < w; a += half, up = -up) {
        const to = Math.min(w, a + half)
        const peak = y + t - up * 2 * t
        d.push({ k: 'C', x1: x + a + (to - a) / 3, y1: peak, x2: x + a + (2 * (to - a)) / 3, y2: peak, x: x + to, y: y + t })
      }
      return [{ t: 'path', d, stroke: { paint, width: t } }]
    }
    default: {
      const dash = st.underlineStyle === 'dotted' ? [t, t] : [4 * t, 2 * t]
      return [{ t: 'path', d: [{ k: 'M', x, y: y + t / 2 }, { k: 'L', x: x + w, y: y + t / 2 }], stroke: { paint, width: t, dash } }]
    }
  }
}

/** One line of text, not broken: its drawing commands from the pen at (0, 0) on the baseline, and its width. */
export async function textLine(book: FontBook, text: string, style: RunStyle, opts: LayoutOptions = {}): Promise<{ items: DrawItem[]; width: number }> {
  const runs = await measureRuns(book, [{ text, style }], opts, false)
  const items: DrawItem[] = []
  const all = runs.map((r): [Measured, number, number] => [r, 0, r.text.length])
  // (a line of its own, as SVG sets one: left to right, what is right to left in it in its order)
  const width = drawParts(items, orderLine(all, 0, ([r]) => r.lvl ?? 0, ([, , b]) => b).parts, 0, 0)
  return { items, width }
}
