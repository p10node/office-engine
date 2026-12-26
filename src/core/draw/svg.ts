/**
 * A page of drawing commands as an SVG picture: for tests (compared with the viewer's own rendering) and thumbnails.
 * Text is written as text at the place of each of its characters, in the font's family, so a picture shows the same
 * where the fonts are installed; pictures are embedded as data: URLs. Text in a font of the platform is written word
 * by word, for the browser that measured it to shape each word itself.
 */
import { esc } from '../diagram/svg'
import { glyphTexts } from './glyphs'
import type { Font } from '../font/font'
import { isPlatformFont, type DrawItem, type Page, type Paint, type Rgba, type Seg } from './types'

const n = (v: number) => String(Math.round(v * 100) / 100)

const color = (c: Rgba) => `rgb(${c.r},${c.g},${c.b})`

function pathData(d: Seg[]): string {
  return d
    .map((s) => (s.k === 'Z' ? 'Z' : s.k === 'C' ? `C${n(s.x1)} ${n(s.y1)} ${n(s.x2)} ${n(s.y2)} ${n(s.x)} ${n(s.y)}` : `${s.k}${n(s.x)} ${n(s.y)}`))
    .join('')
}

function base64(b: Uint8Array): string {
  let s = ''
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000))
  return btoa(s)
}

export interface SvgOptions {
  /** embed pictures (default true); false leaves their place empty */
  images?: boolean
  /** the family a font file's text is written in (default the file's own name: another font of it may be installed) */
  fontFamily?: (font: Font) => string
  /**
   * a picture to be painted or printed by a browser that has the fonts. The text of font files is written word by
   * word too, so that it forms ligatures and places marks as the layout measured them (a character at a place of its
   * own cannot be part of either); and the clips and groups that change nothing are left out (a sheet has one to a
   * cell, and a browser holds every element of every page it prints)
   */
  words?: boolean
  /** begins the names of gradients and clips: pictures set inline in one document must not share them */
  idPrefix?: string
}

/** white space a line may break at (a no-break space is part of its word) */
const SPACE = /^[\t\n\v\f\r \u2000-\u200a\u3000]+$/
const SPACE_END = /[\t\n\v\f\r \u2000-\u200a\u3000]+$/

/** true when `items` are text that stays inside the rectangle `clip`, so that clipping them cuts nothing */
function inside(items: DrawItem[], clip: Seg[], dx = 0, dy = 0): boolean {
  // (one rectangle: M, three lines, Z)
  if (clip.length !== 5) return false
  const xs: number[] = []
  const ys: number[] = []
  for (const s of clip) if (s.k !== 'Z') xs.push(s.x), ys.push(s.y)
  const [left, right, top, bottom] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)]
  return items.every((it) => {
    if (it.t === 'group') {
      const t = it.transform
      // (moved only: a turned or scaled text keeps its clip)
      return (!t || (t[0] === 1 && !t[1] && !t[2] && t[3] === 1)) && !it.clip && inside(it.items, clip, dx + (t?.[4] ?? 0), dy + (t?.[5] ?? 0))
    }
    if (it.t !== 'text') return false
    const x = it.x + dx
    const y = it.y + dy
    // (nine tenths of the size over the baseline and a quarter under it: what letters take)
    return x >= left && x + it.advances.reduce((a, b) => a + b, 0) <= right && y - 0.9 * it.size >= top && y + 0.25 * it.size <= bottom
  })
}

/** the words of a text command, each at the place its first glyph has in the advances */
function words(it: Extract<DrawItem, { t: 'text' }>): { x: number; text: string }[] {
  const texts = glyphTexts(it)
  const out: { x: number; text: string }[] = []
  let x = it.x
  let word: number[] = []
  let at = 0
  const flush = () => {
    // (in the order of the text: a shaper's glyphs of a right-to-left word are in the order drawn)
    const text = word.sort((a, b) => it.clusters[a] - it.clusters[b]).map((i) => texts[i]).join('').replace(SPACE_END, '')
    if (text) out.push({ x: at, text })
    word = []
  }
  it.glyphs.forEach((_, i) => {
    if (SPACE.test(texts[i])) flush()
    else {
      if (!word.length) at = x
      word.push(i)
      // (a tab has no glyph of its own: it is in the text, and the advance, of the one before it)
      if (SPACE_END.test(texts[i])) flush()
    }
    x += it.advances[i]
  })
  flush()
  return out
}

/** `page` as a self-contained SVG document */
export function pageToSvg(page: Page, opts: SvgOptions = {}): string {
  const defs: string[] = []
  let id = 0
  /** a paint as the value of `attr` (fill, stroke), with its opacity */
  const paint = (p: Paint, attr: 'fill' | 'stroke'): string => {
    if (p.t === 'color') return ` ${attr}="${color(p.color)}"${p.color.a < 1 ? ` ${attr}-opacity="${n(p.color.a)}"` : ''}`
    const key = `${opts.idPrefix ?? ''}g${++id}`
    const stops = p.stops.map((s) => `<stop offset="${n(s.at)}" stop-color="${color(s.color)}"${s.color.a < 1 ? ` stop-opacity="${n(s.color.a)}"` : ''}/>`).join('')
    if (p.t === 'linear') defs.push(`<linearGradient id="${key}" gradientUnits="userSpaceOnUse" x1="${n(p.x0)}" y1="${n(p.y0)}" x2="${n(p.x1)}" y2="${n(p.y1)}">${stops}</linearGradient>`)
    else defs.push(`<radialGradient id="${key}" gradientUnits="userSpaceOnUse" cx="${n(p.cx)}" cy="${n(p.cy)}" r="${n(p.r)}" fx="${n(p.fx)}" fy="${n(p.fy)}">${stops}</radialGradient>`)
    return ` ${attr}="url(#${key})"`
  }
  const item = (it: DrawItem): string => {
    switch (it.t) {
      case 'path': {
        const fill = it.fill ? paint(it.fill, 'fill') : ' fill="none"'
        const s = it.stroke
        let stroke = ''
        if (s && s.width > 0) {
          stroke = `${paint(s.paint, 'stroke')} stroke-width="${n(s.width)}"${s.dash?.length ? ` stroke-dasharray="${s.dash.map(n).join(' ')}"` : ''}${s.cap && s.cap !== 'butt' ? ` stroke-linecap="${s.cap}"` : ''}${s.join && s.join !== 'miter' ? ` stroke-linejoin="${s.join}"` : ''}`
        }
        return `<path d="${pathData(it.d)}"${fill}${it.rule === 'evenodd' ? ' fill-rule="evenodd"' : ''}${stroke}/>`
      }
      case 'text': {
        const font = it.font
        const file = typeof font === 'string' || isPlatformFont(font) ? undefined : font
        const family =
          typeof font === 'string'
            ? 'Helvetica, Arial, sans-serif'
            : isPlatformFont(font)
              ? font.css
              : opts.fontFamily
                ? `'${opts.fontFamily(font)}', sans-serif`
                : `'${font.names.family.replace(/['\\]/g, '')}'`
        const bold = typeof font === 'string' ? font.includes('Bold') : font.weight >= 600 || it.synthetic?.bold
        const italic = typeof font === 'string' ? font.includes('Oblique') : font.italic || it.synthetic?.italic
        const style = ` font-family="${esc(family)}" font-size="${n(it.size)}"${bold ? ' font-weight="bold"' : ''}${italic ? ' font-style="italic"' : ''} fill="${color(it.fill)}"${it.fill.a < 1 ? ` fill-opacity="${n(it.fill.a)}"` : ''}`
        if (isPlatformFont(font) || (file && opts.words)) {
          const all = words(it)
          // (one word needs no element of its own)
          const body = all.length === 1 ? esc(all[0].text) : all.map((w) => `<tspan x="${n(w.x)}">${esc(w.text)}</tspan>`).join('')
          return `<text${all.length === 1 ? ` x="${n(all[0].x)}"` : ''} y="${n(it.y)}"${style} font-kerning="normal">${body}</text>`
        }
        // each glyph's first character at the glyph's place
        const xs: string[] = []
        let chars = ''
        let x = it.x
        const texts = glyphTexts(it)
        it.glyphs.forEach((_, i) => {
          for (const ch of texts[i]) {
            xs.push(n(x + (it.dx?.[i] ?? 0)))
            chars += ch
          }
          x += it.advances[i]
        })
        return `<text x="${xs.join(' ')}" y="${n(it.y)}"${style} xml:space="preserve">${esc(chars)}</text>`
      }
      case 'image':
        if (opts.images === false) return ''
        return `<image x="${n(it.x)}" y="${n(it.y)}" width="${n(it.w)}" height="${n(it.h)}" preserveAspectRatio="none"${it.opacity !== undefined && it.opacity < 1 ? ` opacity="${n(it.opacity)}"` : ''} href="data:${esc(it.image.type)};base64,${base64(it.image.bytes)}"/>`
      case 'group': {
        let clip = ''
        if (it.clip && !(opts.words && inside(it.items, it.clip))) {
          const key = `${opts.idPrefix ?? ''}c${++id}`
          defs.push(`<clipPath id="${key}"><path d="${pathData(it.clip)}"${it.clipRule === 'evenodd' ? ' clip-rule="evenodd"' : ''}/></clipPath>`)
          clip = ` clip-path="url(#${key})"`
        }
        // the clip is in the group's coordinates: a transform goes on a group of its own around it
        const body = it.items.map(item).join('')
        const faded = it.opacity !== undefined && it.opacity < 1 ? ` opacity="${n(it.opacity)}"` : ''
        const inner = opts.words && !clip && !faded ? body : `<g${clip}${faded}>${body}</g>`
        return it.transform ? `<g transform="matrix(${it.transform.map(n).join(' ')})">${inner}</g>` : inner
      }
      case 'link':
        return ''
    }
  }
  const body = page.items.map(item).join('')
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${n(page.w)}" height="${n(page.h)}" viewBox="0 0 ${n(page.w)} ${n(page.h)}">${defs.length ? `<defs>${defs.join('')}</defs>` : ''}${body}</svg>`
}
