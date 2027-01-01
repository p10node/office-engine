/**
 * SVG output for the diagram renderers: text metrics (no DOM: the worker has none), escaping, colors and a small
 * builder. Pictures are self-contained (no scripts, links, external references, markers or CSS) so they show the
 * same in an <img>, in Word and in a PDF export.
 */

export const FONT = 'Helvetica, Arial, sans-serif'
export const MONO = 'Menlo, Consolas, "Courier New", monospace'

/** Helvetica advance widths (1/1000 em), U+0020 to U+007E */
const ASCII = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
]

function charWidth(cp: number): number {
  if (cp >= 0x20 && cp <= 0x7e) return ASCII[cp - 0x20]
  // combining marks (Vietnamese tones…), zero-width characters
  if ((cp >= 0x300 && cp <= 0x36f) || (cp >= 0x200b && cp <= 0x200f) || cp === 0xfe0f) return 0
  // CJK, Hangul, kana, full-width forms, emoji
  if ((cp >= 0x1100 && cp <= 0x115f) || (cp >= 0x2e80 && cp <= 0xa4cf) || (cp >= 0xac00 && cp <= 0xd7a3) || (cp >= 0xf900 && cp <= 0xfaff) || (cp >= 0xfe30 && cp <= 0xfe4f) || (cp >= 0xff00 && cp <= 0xff60) || cp >= 0x1f000) return 1000
  return 580
}

/** Width in px of one line of text at `size` px. */
export function textWidth(text: string, size = 14, bold = false, mono = false): number {
  let w = 0
  if (mono) {
    for (const ch of text) w += charWidth(ch.codePointAt(0)!) ? 600 : 0
  } else for (const ch of text) w += charWidth(ch.codePointAt(0)!)
  return (w * size * (bold ? 1.08 : 1)) / 1000
}

export const lineHeight = (size: number) => Math.round(size * 1.3)

/** Size of a block of lines. */
export function measure(lines: string[], size = 14, bold = false): { w: number; h: number } {
  let w = 0
  for (const l of lines) w = Math.max(w, textWidth(l, size, bold))
  return { w, h: lines.length * lineHeight(size) }
}

/** Breaks lines longer than `max` px at spaces. */
export function wrap(lines: string[], max: number, size = 14, bold = false): string[] {
  const out: string[] = []
  for (const line of lines) {
    if (textWidth(line, size, bold) <= max) {
      out.push(line)
      continue
    }
    let cur = ''
    for (const word of line.split(/ +/)) {
      const next = cur ? cur + ' ' + word : word
      if (cur && textWidth(next, size, bold) > max) {
        out.push(cur)
        cur = word
      } else cur = next
    }
    out.push(cur)
  }
  return out
}

// characters XML 1.0 does not allow, even as a reference: control characters but tab and line breaks, U+FFFE / U+FFFF and a
// half of a surrogate pair alone; one in a title or label would make the whole picture fail to load
const NOT_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g

export const esc = (s: string) => s.replace(NOT_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

const NAMED = /^[a-z]{3,24}$/

/** A color from the source, or undefined when it is not one a picture can carry safely (#rgb, rgb(), a name). */
export function color(c: string | undefined): string | undefined {
  if (!c) return undefined
  const v = c.trim().toLowerCase()
  if (/^#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/.test(v)) return v
  if (/^[0-9a-f]{6}$/.test(v)) return '#' + v
  if (/^rgba?\(\s*[\d.]+%?\s*,\s*[\d.]+%?\s*,\s*[\d.]+%?\s*(,\s*[\d.]+%?\s*)?\)$/.test(v)) return v
  if (/^rgba?\(\s*[\d.]+%?\s+[\d.]+%?\s+[\d.]+%?\s*(\/\s*[\d.]+%?\s*)?\)$/.test(v)) return v
  if (NAMED.test(v)) return v === 'transparent' ? 'none' : v
  return undefined
}

export const THEME = {
  ink: '#1f2937',
  line: '#4b5563',
  fill: '#eef2fb',
  stroke: '#5b6f9a',
  muted: '#6b7280',
  cluster: '#f7f8fb',
  clusterStroke: '#a3adc2',
  note: '#fff6c8',
  noteStroke: '#c9a227',
  label: '#ffffff',
  dark: '#2d3748',
  /** categorical series: pie slices, gantt sections */
  series: ['#5b8def', '#f2994a', '#3fb68b', '#e5596b', '#9b6be0', '#d4b33a', '#3bb3c9', '#e07bb8', '#8c9aaf', '#7cbd4a'],
}

export interface Paint {
  fill?: string
  stroke?: string
  sw?: number
  dash?: string
  opacity?: number
}

const n = (v: number) => (Number.isFinite(v) ? Math.round(v * 100) / 100 : 0)

function paint(p: Paint): string {
  let a = ` fill="${p.fill ?? 'none'}"`
  if (p.stroke) a += ` stroke="${p.stroke}" stroke-width="${n(p.sw ?? 1)}"`
  if (p.stroke && p.dash) a += ` stroke-dasharray="${p.dash}"`
  if (p.opacity !== undefined) a += ` opacity="${n(p.opacity)}"`
  return a
}

export interface TextOpts {
  size?: number
  anchor?: 'start' | 'middle' | 'end'
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  mono?: boolean
  /** a CSS font family list, for text whose file names a font */
  font?: string
}

/** thrown where a picture would be larger than its builder was allowed (`Svg`'s `max`) */
export class PictureTooLarge extends Error {
  constructor() {
    super('the picture is too large to draw')
    this.name = 'PictureTooLarge'
  }
}

/** a run of a line with a look of its own (what it leaves out is the line's) */
export interface Span {
  text: string
  color?: string
  size?: number
  bold?: boolean
  font?: string
}

const span = (r: Span) =>
  `<tspan${r.color ? ` fill="${esc(r.color)}"` : ''}${r.size ? ` font-size="${n(r.size)}"` : ''}${r.bold !== undefined ? ` font-weight="${r.bold ? 'bold' : 'normal'}"` : ''}${r.font ? ` font-family="${esc(r.font)}"` : ''}>${esc(r.text)}</tspan>`

export class Svg {
  /** the font of text that names none of its own (a CSS family list); unset: the diagrams' */
  font?: string
  private out: string[] = []
  private size = 0

  /**
   * `max`: the most characters the picture may hold. Drawing past it throws `PictureTooLarge`, so a picture a crafted
   * source would make hundreds of megabytes large is given up early; the caller shows something else in its place.
   */
  constructor(readonly max = Infinity) {}

  private add(s: string) {
    this.size += s.length
    if (this.size > this.max) throw new PictureTooLarge()
    this.out.push(s)
  }

  rect(x: number, y: number, w: number, h: number, p: Paint, rx = 0): this {
    this.add(`<rect x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}"${rx ? ` rx="${n(rx)}"` : ''}${paint(p)}/>`)
    return this
  }

  circle(cx: number, cy: number, r: number, p: Paint): this {
    this.add(`<circle cx="${n(cx)}" cy="${n(cy)}" r="${n(r)}"${paint(p)}/>`)
    return this
  }

  ellipse(cx: number, cy: number, rx: number, ry: number, p: Paint): this {
    this.add(`<ellipse cx="${n(cx)}" cy="${n(cy)}" rx="${n(rx)}" ry="${n(ry)}"${paint(p)}/>`)
    return this
  }

  line(x1: number, y1: number, x2: number, y2: number, p: Paint): this {
    this.add(`<line x1="${n(x1)}" y1="${n(y1)}" x2="${n(x2)}" y2="${n(y2)}"${paint(p)}/>`)
    return this
  }

  poly(points: [number, number][], p: Paint, closed = true): this {
    const pts = points.map(([x, y]) => `${n(x)},${n(y)}`).join(' ')
    this.add(`<${closed ? 'polygon' : 'polyline'} points="${pts}"${paint(p)}/>`)
    return this
  }

  /** `d` uses numbers rounded by the caller (see `pathData`) */
  path(d: string, p: Paint): this {
    this.add(`<path d="${d}"${paint(p)}/>`)
    return this
  }

  /** Lines of text, the block centered vertically on `y`; a line may be runs with looks of their own. */
  text(x: number, y: number, lines: (string | Span[])[] | string, o: TextOpts = {}): this {
    const ls = typeof lines === 'string' ? [lines] : lines
    const size = o.size ?? 14
    const lh = lineHeight(size)
    const top = y - (ls.length * lh) / 2
    let attrs = ` font-family="${esc(o.mono ? MONO : (o.font ?? this.font ?? FONT))}" font-size="${size}" fill="${o.color ?? THEME.ink}"`
    if (o.anchor && o.anchor !== 'start') attrs += ` text-anchor="${o.anchor}"`
    if (o.bold) attrs += ' font-weight="bold"'
    if (o.italic) attrs += ' font-style="italic"'
    if (o.underline) attrs += ' text-decoration="underline"'
    ls.forEach((l, k) => {
      if (!l) return
      // baseline: the middle of the line box plus about a third of the font size
      const body = typeof l === 'string' ? esc(l) : l.map(span).join('')
      this.add(`<text x="${n(x)}" y="${n(top + k * lh + lh / 2 + size * 0.35)}"${attrs}>${body}</text>`)
    })
    return this
  }

  raw(s: string): this {
    this.add(s)
    return this
  }

  /** the elements drawn so far */
  body(): string {
    return this.out.join('')
  }

  /** The picture; `bg` paints the canvas. */
  toString(w: number, h: number, bg = '#ffffff'): string {
    const W = Math.ceil(w)
    const H = Math.ceil(h)
    return (
      `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">` +
      (bg ? `<rect x="0" y="0" width="${W}" height="${H}" fill="${bg}"/>` : '') +
      this.out.join('') +
      '</svg>'
    )
  }
}

export type Pt = { x: number; y: number }

export function pathData(cmds: { c: 'M' | 'L' | 'C' | 'Q'; p: Pt[] }[]): string {
  return cmds.map((k) => k.c + k.p.map((q) => `${n(q.x)} ${n(q.y)}`).join(' ')).join(' ')
}

/**
 * The text with each part from `open` to the next `close` replaced. As `open[\s\S]*?close` does, but an `open` that
 * nothing closes ends the search: the pattern reads on to the end of the text from each of them (10 000 of them in
 * 2 MB took minutes).
 */
export function replaceBetween(text: string, open: string, close: string, repl: (part: string) => string): string {
  let out = ''
  let last = 0
  for (let a = text.indexOf(open); a >= 0; a = text.indexOf(open, last)) {
    const b = text.indexOf(close, a + open.length)
    if (b < 0) break
    out += text.slice(last, a) + repl(text.slice(a, b + close.length))
    last = b + close.length
  }
  return last ? out + text.slice(last) : text
}

const TAG_START = /^<\/?[a-z]/i

/**
 * The text without its tags: `<…>` where `start` matches (given the nine characters from the `<`; any letter when
 * left out). Read once, the same way: a `<a` that no `>` closes ends the search.
 */
export function withoutTags(s: string, start: RegExp = TAG_START): string {
  let out = ''
  let last = 0
  for (let a = s.indexOf('<'); a >= 0; ) {
    if (!start.test(s.slice(a, a + 9))) {
      a = s.indexOf('<', a + 1)
      continue
    }
    const b = s.indexOf('>', a)
    if (b < 0) break
    out += s.slice(last, a)
    last = b + 1
    a = s.indexOf('<', last)
  }
  return last ? out + s.slice(last) : s
}

/**
 * `<<name>>` as the signs it stands for, `«name»`: before a part of it is taken for a tag or for an arrowhead. With
 * spaces inside it is one only where it is all there is (`1 << 2 and 3 >> 1`).
 */
export function guillemets(s: string): string {
  if (!s.includes('<<')) return s
  const all = s.trim()
  const name = all.startsWith('<<') && all.endsWith('>>') ? all.slice(2, -2).trim() : ''
  return name && !/[<>\n]/.test(name) ? `«${name}»` : s.replace(/<<(?=[^<>\s])([^<>\n]*)(?<!\s)>>/g, '«$1»')
}

/** Mermaid / PlantUML / DOT label text: entity codes, <br>, markdown-string quotes, tags dropped. */
export function labelText(s: string): string {
  return withoutTags(guillemets(s.replace(/<br\s*\/?>/gi, '\n').replace(/\\n/g, '\n')))
    .replace(/#(\d+);/g, (_, d: string) => String.fromCodePoint(Math.min(Number(d), 0x10ffff)))
    .replace(/#([a-z]+);/gi, (m, name: string) => ({ quot: '"', amp: '&', lt: '<', gt: '>', nbsp: ' ', apos: "'" })[name.toLowerCase()] ?? m)
    .replace(/&(quot|amp|lt|gt|nbsp|apos|#\d+);/g, (m, e: string) =>
      e[0] === '#' ? String.fromCodePoint(Math.min(Number(e.slice(1)), 0x10ffff)) : (({ quot: '"', amp: '&', lt: '<', gt: '>', nbsp: ' ', apos: "'" }) as Record<string, string>)[e] ?? m,
    )
}

/** Mermaid "`markdown string`": the text without the markup */
export function unMarkdown(s: string): string {
  s = s.replace(/\*\*(.+?)\*\*/gs, '$1')
  // Nothing after the last `__` that can close is searched: a label may have thousands of lines, each with one that
  // opens, and each would look through all that follow.
  let end = s.lastIndexOf('__')
  while (end > 0 && /^[\p{L}\p{N}]/u.test(s.slice(end + 2, end + 4))) end = s.lastIndexOf('__', end - 1)
  if (end > 0) s = s.slice(0, end + 2).replace(/(?<![\p{L}\p{N}])__(.+?)__(?![\p{L}\p{N}])/gsu, '$1') + s.slice(end + 2)
  return s.replace(/(^|\W)[*_](\S|\S.*?\S)[*_](?=\W|$)/g, '$1$2')
}

export class DiagramError extends Error {}
