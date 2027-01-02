/**
 * A page of drawing commands as an SVG picture: for tests (compared with the viewer's own rendering), thumbnails, and
 * pages a browser paints or prints (`words`). Text is written as text at the place of each of its characters, in the
 * font's family, so a picture shows the same where the fonts are installed; pictures are embedded as data: URLs. For
 * the browser that has the fonts the text is written word by word (a phrase as one where its spaces are the font's),
 * for it to shape each word itself.
 */
import { LUMA } from '../color'
import { esc } from '../diagram/svg'
import { glyphTexts } from './glyphs'
import { gradientDef } from './gradient'
import type { Font } from '../font/font'
import { unkerned } from '../font/platform'
import { isPlatformFont, type DrawItem, type Levels, type Page, type Paint, type Recolor, type Rgba, type Seg } from './types'

const n = (v: number) => String(Math.round(v * 100) / 100)

const color = (c: Rgba) => `rgb(${c.r},${c.g},${c.b})`

/** `d` as SVG writes a path, moved by (`x`, `y`) */
function pathData(d: Seg[], x = 0, y = 0): string {
  return d
    .map((s) => (s.k === 'Z' ? 'Z' : s.k === 'C' ? `C${n(s.x1 + x)} ${n(s.y1 + y)} ${n(s.x2 + x)} ${n(s.y2 + y)} ${n(s.x + x)} ${n(s.y + y)}` : `${s.k}${n(s.x + x)} ${n(s.y + y)}`))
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
  /** a photo is drawn with its EXIF turn done (as `PdfOptions.turnPhotos`); else as it is stored, as Office draws it */
  turnPhotos?: boolean
  /** the family a font file's text is written in (default the file's own name: another font of it may be installed) */
  fontFamily?: (font: Font) => string
  /**
   * a picture to be painted or printed by a browser that has the fonts, and made light for it (it holds every element
   * of every page it prints). Text is written word by word, so that it forms ligatures and places marks as the layout
   * measured them (a character at a place of its own cannot be part of either), and a phrase as one element; the look
   * most texts share is said once, on the picture; clips and groups that change nothing are left out, moves are added
   * into the places, and the cells of a column that cut their text share one clip; links are written (`<a>`)
   */
  words?: boolean
  /** begins the names of gradients and clips: pictures set inline in one document must not share them */
  idPrefix?: string
}

/** white space a line may break at (a no-break space is part of its word) */
const SPACE = /^[\t\n\v\f\r \u2000-\u200a\u3000]+$/
const SPACE_END = /[\t\n\v\f\r \u2000-\u200a\u3000]+$/

type TextItem = Extract<DrawItem, { t: 'text' }>
type Group = Extract<DrawItem, { t: 'group' }>

/** the edges of a clip that is one rectangle (M, three lines, Z) */
function rectangle(clip: Seg[]): { left: number; right: number; top: number; bottom: number } | undefined {
  if (clip.length !== 5) return undefined
  const xs: number[] = []
  const ys: number[] = []
  for (const s of clip) if (s.k !== 'Z') xs.push(s.x), ys.push(s.y)
  return { left: Math.min(...xs), right: Math.max(...xs), top: Math.min(...ys), bottom: Math.max(...ys) }
}

/** the move a group makes, when it only moves (a turned or scaled one is written as a group) */
function move(it: Group): [number, number] | undefined {
  const t = it.transform
  if (!t) return [0, 0]
  return t[0] === 1 && !t[1] && !t[2] && t[3] === 1 ? [t[4], t[5]] : undefined
}

/** every text in `items`, which only move them, as `test` asks; false when anything else is there */
function allText(items: DrawItem[], test: (it: TextItem, x: number, y: number) => boolean, dx = 0, dy = 0): boolean {
  return items.every((it) => {
    if (it.t === 'group') {
      const m = move(it)
      return !!m && !it.clip && allText(it.items, test, dx + m[0], dy + m[1])
    }
    return it.t === 'text' && test(it, it.x + dx, it.y + dy)
  })
}

/** nine tenths of the size over the baseline and a quarter under it: what letters take */
const within = (it: TextItem, y: number, top: number, bottom: number) => y - 0.9 * it.size >= top && y + 0.25 * it.size <= bottom

/** true when the items can be written at another place without a group that moves them (a gradient would stay) */
function movable(items: DrawItem[]): boolean {
  return items.every((it) => {
    if (it.t === 'group') return move(it) !== undefined && movable(it.items)
    if (it.t === 'path') return (!it.fill || it.fill.t === 'color') && (!it.stroke || it.stroke.paint.t === 'color')
    return it.t !== 'text' || !(it.paint || it.outline?.paint)
  })
}

/** the words of a text command, each at the place its first glyph has in the advances, with its width */
function words(it: TextItem): { x: number; w: number; text: string }[] {
  const texts = glyphTexts(it)
  const out: { x: number; w: number; text: string }[] = []
  let x = it.x
  let word: number[] = []
  let at = 0
  const flush = () => {
    // (in the order of the text: a shaper's glyphs of a right-to-left word are in the order drawn)
    const text = word.sort((a, b) => it.clusters[a] - it.clusters[b]).map((i) => texts[i]).join('').replace(SPACE_END, '')
    if (text) out.push({ x: at, w: word.reduce((w, i) => w + it.advances[i], 0), text })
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

type Look = Record<string, string>

/** what a text says of its look beside its place: the attributes of its element (a gradient and an outline apart) */
function lookOf(it: TextItem, opts: SvgOptions): Look {
  const font = it.font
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
  return {
    'font-family': family,
    'font-size': n(it.size),
    ...(bold ? { 'font-weight': 'bold' } : {}),
    ...(italic ? { 'font-style': 'italic' } : {}),
    ...(it.paint ? {} : { fill: color(it.fill), ...(it.fill.a < 1 ? { 'fill-opacity': n(it.fill.a) } : {}) }),
  }
}

const attrs = (look: Look) => Object.entries(look).map(([k, v]) => ` ${k}="${esc(v)}"`).join('')

/** what a text that says nothing of these inherits them as (the picture's own may say otherwise) */
const PLAIN: Look = { 'font-weight': 'normal', 'font-style': 'normal', 'fill-opacity': '1' }

/** the look most texts of the picture have: said once, on the picture itself */
function commonLook(items: DrawItem[], opts: SvgOptions): Look {
  const counts = new Map<string, { n: number; look: Look }>()
  const count = (list: DrawItem[]) => {
    for (const it of list) {
      if (it.t === 'group') count(it.items)
      if (it.t !== 'text' || it.paint) continue
      const look = lookOf(it, opts)
      const key = Object.values(look).join('|')
      const found = counts.get(key)
      if (found) found.n++
      else counts.set(key, { n: 1, look })
    }
  }
  count(items)
  let best: { n: number; look: Look } | undefined
  for (const c of counts.values()) if (!best || c.n > best.n) best = c
  return best ? { ...best.look, 'font-kerning': 'normal' } : {}
}

/** a picture's other colors as the steps of an SVG filter (the viewer draws a slide's pictures with the same) */
function recolorFilter({ gray, levels }: Recolor): string {
  const f = (v: number) => +v.toFixed(5)
  const part = (l: Levels, k: number) => `<feFunc${'RGB'[k]} type="linear" slope="${f(l.slope[k])}" intercept="${f(l.intercept[k])}"/>`
  return (gray ? `<feColorMatrix type="matrix" values="${`${LUMA.join(' ')} 0 0 `.repeat(3)}0 0 0 1 0"/>` : '') + levels.map((l) => `<feComponentTransfer>${[0, 1, 2].map((k) => part(l, k)).join('')}</feComponentTransfer>`).join('')
}

/** `page` as a self-contained SVG document */
export function pageToSvg(page: Page, opts: SvgOptions = {}): string {
  const defs: string[] = []
  let id = 0
  /** a paint as the value of `attr` (fill, stroke), with its opacity */
  const paint = (p: Paint, attr: 'fill' | 'stroke'): string => {
    if (p.t === 'color') return ` ${attr}="${color(p.color)}"${p.color.a < 1 ? ` ${attr}-opacity="${n(p.color.a)}"` : ''}`
    const key = `${opts.idPrefix ?? ''}g${++id}`
    defs.push(gradientDef(p, key))
    return ` ${attr}="url(#${key})"`
  }
  const clipPath = (d: string, rule?: string) => {
    const key = `${opts.idPrefix ?? ''}c${++id}`
    defs.push(`<clipPath id="${key}"><path d="${d}"${rule === 'evenodd' ? ' clip-rule="evenodd"' : ''}/></clipPath>`)
    return ` clip-path="url(#${key})"`
  }
  /** the filter that gives a picture other colors, one for all that have the same */
  const filters = new Map<string, string>()
  const recolored = (r: Recolor): string => {
    const all = recolorFilter(r)
    let key = filters.get(all)
    if (!key) {
      filters.set(all, (key = `${opts.idPrefix ?? ''}f${++id}`))
      defs.push(`<filter id="${key}" x="0" y="0" width="1" height="1" color-interpolation-filters="sRGB">${all}</filter>`)
    }
    return ` filter="url(#${key})"`
  }
  /** the clips that the cells of a column share, by their sides */
  const columns = new Map<string, string>()
  const common = opts.words ? commonLook(page.items, opts) : {}
  /** words are set by the browser, whose widths have to be those of the layout */
  let set = false

  const text = (it: TextItem, ox: number, oy: number, clip: string): string => {
    const drawn = letters(it, ox, oy, clip)
    // (the look of other text, its shadow: no reader of the picture is to meet the words twice)
    return it.echo && drawn ? `<g aria-hidden="true" style="user-select:none">${drawn}</g>` : drawn
  }

  const letters = (it: TextItem, ox: number, oy: number, clip: string): string => {
    const look = lookOf(it, opts)
    let style = ''
    if (opts.words) {
      for (const [k, v] of Object.entries(look)) if (common[k] !== v) style += ` ${k}="${esc(v)}"`
      for (const k in PLAIN) if (k in common && !(k in look)) style += ` ${k}="${PLAIN[k]}"`
      if (!('font-kerning' in common)) style += ' font-kerning="normal"'
    } else style = attrs(look)
    if (it.paint) style += paint(it.paint, 'fill')
    if (it.outline) style += `${paint(it.outline.paint ?? { t: 'color', color: it.outline.color }, 'stroke')} stroke-width="${n(it.outline.width)}" stroke-linejoin="round"`
    style += clip
    const y = n(it.y + oy)
    if (opts.words || isPlatformFont(it.font)) {
      const all = words(it)
      if (!all.length) return ''
      set = true
      // (a number the platform measured is as wide as its characters: the browser is told to set it so. As a style:
      // Chromium takes no `font-kerning` attribute of an element inside the picture)
      const kern = all.map((w) => (isPlatformFont(it.font) && unkerned(w.text) ? ' style="font-kerning:none"' : ''))
      // (right to left the browser is told: it orders the letters of a word, and mirrors its brackets; the words
      // stand where the layout put them, each an element of its own)
      if (it.rtl) return all.map((w, i) => `<text x="${n(w.x + ox)}" y="${y}"${style}${kern[i]} direction="rtl" text-anchor="end">${esc(w.text)}</text>`).join('')
      // (one element where the browser sets the spaces as the layout did: the font's own, one between two words)
      const phrase = all.map((w) => w.text).join(' ')
      if (all.length === 1 || (!it.stretched && phrase === it.text.replace(SPACE_END, '') && kern.every((k) => k === kern[0]))) return `<text x="${n(all[0].x + ox)}" y="${y}"${style}${kern[0]}>${esc(phrase)}</text>`
      return `<text y="${y}"${style}>${all.map((w, i) => `<tspan x="${n(w.x + ox)}"${kern[i]}>${esc(w.text)}</tspan>`).join('')}</text>`
    }
    // each glyph's first character at the glyph's place
    const xs: string[] = []
    let chars = ''
    let x = it.x + ox
    const texts = glyphTexts(it)
    it.glyphs.forEach((_, i) => {
      for (const ch of texts[i]) {
        xs.push(n(x + (it.dx?.[i] ?? 0)))
        chars += ch
      }
      x += it.advances[i]
    })
    return `<text x="${xs.join(' ')}" y="${y}"${style} xml:space="preserve">${esc(chars)}</text>`
  }

  /** `it` moved by (`ox`, `oy`), its texts cut by the clip `clip` of a group that is not written */
  const item = (it: DrawItem, ox: number, oy: number, clip: string): string => {
    switch (it.t) {
      case 'path': {
        const fill = it.fill ? paint(it.fill, 'fill') : ' fill="none"'
        const s = it.stroke
        let stroke = ''
        if (s && s.width > 0) {
          stroke = `${paint(s.paint, 'stroke')} stroke-width="${n(s.width)}"${s.dash?.length ? ` stroke-dasharray="${s.dash.map(n).join(' ')}"` : ''}${s.cap && s.cap !== 'butt' ? ` stroke-linecap="${s.cap}"` : ''}${s.join && s.join !== 'miter' ? ` stroke-linejoin="${s.join}"` : s.miter ? ` stroke-miterlimit="${n(s.miter)}"` : ''}`
        }
        return `<path d="${pathData(it.d, ox, oy)}"${it.blend ? ` style="mix-blend-mode:${it.blend}"` : ''}${fill}${it.rule === 'evenodd' ? ' fill-rule="evenodd"' : ''}${stroke}/>`
      }
      case 'text':
        return text(it, ox, oy, clip)
      case 'image':
        if (opts.images === false) return ''
        return `<image x="${n(it.x + ox)}" y="${n(it.y + oy)}" width="${n(it.w)}" height="${n(it.h)}" preserveAspectRatio="none"${it.opacity !== undefined && it.opacity < 1 ? ` opacity="${n(it.opacity)}"` : ''}${it.image.recolor ? recolored(it.image.recolor) : ''} href="data:${esc(it.image.type)};base64,${base64(it.image.bytes)}"/>`
      case 'group':
        return group(it, ox, oy, clip)
      case 'link':
        // (to an address only: a page of the file has no name in a picture of its own)
        if (!opts.words || it.dest || !it.url) return ''
        return `<a href="${esc(it.url)}"><rect x="${n(it.x + ox)}" y="${n(it.y + oy)}" width="${n(it.w)}" height="${n(it.h)}" fill="none" pointer-events="all"/></a>`
    }
  }

  const group = (it: Group, ox: number, oy: number, inherited: string): string => {
    const faded = it.opacity !== undefined && it.opacity < 1 ? ` opacity="${n(it.opacity)}"` : ''
    const m = move(it)
    // (moved by adding to the places of what is in it, where that says the same)
    const moved = !!opts.words && !!m && !faded && movable(it.items)
    const x = moved ? ox + m![0] : ox
    const y = moved ? oy + m![1] : oy
    let clip = ''
    let each = ''
    if (it.clip) {
      const rect = opts.words ? rectangle(it.clip) : undefined
      // (a clip cuts nothing of text that stays inside it)
      const cuts = !rect || !allText(it.items, (t, tx, ty) => tx >= rect.left && tx + t.advances.reduce((a, b) => a + b, 0) <= rect.right && within(t, ty, rect.top, rect.bottom))
      // the clip is in the group's coordinates, which are the page's only when the group is moved into them
      if (cuts && moved && rect && allText(it.items, (t, _, ty) => within(t, ty, rect.top, rect.bottom))) {
        // text cut at the sides only: every cell of the column is cut the same, so one clip serves them all
        const key = `${n(rect.left + x)} ${n(rect.right + x)}`
        each = columns.get(key) ?? ''
        if (!each) {
          const [a, b] = key.split(' ')
          columns.set(key, (each = clipPath(`M${a} -100000L${b} -100000L${b} 100000L${a} 100000Z`)))
        }
      } else if (cuts) clip = clipPath(pathData(it.clip, x, y), it.clipRule)
    }
    // the clip is in the group's coordinates: a transform goes on a group of its own around it
    const body = it.items.map((c) => item(c, x, y, each || inherited)).join('')
    const inner = opts.words && !clip && !faded ? body : `<g${clip}${faded}>${body}</g>`
    return it.transform && !moved ? `<g transform="matrix(${it.transform.map(n).join(' ')})">${inner}</g>` : inner
  }

  const body = page.items.map((it) => item(it, 0, 0, '')).join('')
  // (a browser turns a photo in an SVG picture by its tag too, unless it is told)
  const stored = body.includes('<image ') && !opts.turnPhotos ? ' style="image-orientation:none"' : ''
  // (Chromium on Linux moves the pen by whole pixels from glyph to glyph, unless it is told: a column of numbers would
  // not end at one place)
  const exact = set ? ' text-rendering="geometricPrecision"' : ''
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${n(page.w)}" height="${n(page.h)}" viewBox="0 0 ${n(page.w)} ${n(page.h)}"${attrs(common)}${exact}${stored}>${defs.length ? `<defs>${defs.join('')}</defs>` : ''}${body}</svg>`
}
