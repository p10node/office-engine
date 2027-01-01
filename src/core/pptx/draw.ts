/**
 * A slide as a page of drawing commands (#46): shapes, pictures, tables and text placed as the viewer places them
 * (`SlideView`), text laid out in the host's font files. A PDF or SVG backend paints the page.
 */
import type { FontBook } from '../font/book'
import { bounds, multiply, parseColor, parsePath, rectPath, rotate, scale, transformPath, translate, IDENTITY } from '../draw/path'
import { decodeGif, decodePng, imageLoader, jpegInfo, sniffImage } from '../draw/image'
import { svgItems } from '../draw/svg-in'
import { layoutParagraphs, type LaidOut, type LayoutOptions, type ParaSpec, type RunStyle } from '../draw/text'
import { renderChart } from '../xlsx/chart-svg'
import type { DrawItem, ImageData, Matrix, Page, Paint, Rgba, Seg } from '../draw/types'
import { openHref } from '../url'
import { plainBullet } from '../draw/stdfont'
import { servingFont, symbolFontOf, symbolText } from '../draw/symbol'
import { symbolTyped } from '../symbol'
import { LINE_GEOMS, lineEnds, pictureOutline, shapeParts } from './geometry'
import { lineArea, outlineInks } from './lines'
import { gradientPaint, isRect, stopsOf } from './gradient'
import { fitDiagram, gradStops, paintPixels, pathFill, patternMix, pictureSteps, rectGradient, type PictureSteps } from './paint'
import { boundsOf, groupRuns } from './group-fx'
import { pictureShadow, png, shadowMatrix, slanted, solidTable, type PictureShadow } from './shadow'
import { ALIGN, tileSize, uprightArea } from './picfill'
import { plainNumber } from './numbering'
import { rowHeights } from './table-rows'
import { acrossOf, flowOf, spacedAbove, STACKED_GAP, uprightBox } from './direction'
import { firstIndent, firstLead, frameOfText, heightFor, lineFits, spaceAbove, spaceBelow, wordEnds, type Margins } from './textframe'
import { underlineOf } from './underline'
import type { Box, Effects, Fill, PicFx, Shadow, SlideEl, SlideModel, Stroke, TCell, TextBody, Tiling, TRun } from './types'

export { lineEnd } from './lines'

/** how PowerPoint spaces lines (see `lineShift`, which does the same on the screen) */
const LEADING = { first: firstLead }

/** characters of a symbol font as the file has them (split by it, they come out on their own) */
const SYMBOLS = /([\uF020-\uF0FF])/

export interface SlideDrawOptions {
  /** the host's font files */
  fonts: FontBook
  /** a part's bytes (pictures), by its name in the package */
  part: (name: string) => Promise<Uint8Array | null>
  /** the font of text that names none (default Calibri, as PowerPoint's default theme) */
  defaultFont?: string
  onWarning?: (text: string) => void
  /** what the slides of one export share (`slideShare()`): without it a slide is drawn on its own */
  share?: SlideShare
}

/**
 * What the slides drawn for one file share: the shadows of pictures already worked out (a logo on every slide is
 * unpacked once), and how many tiles of tiled pictures were drawn (see `MAX_TILES_ALL`)
 */
export interface SlideShare {
  shadows: Map<string, Promise<PictureShadow | 'opaque' | null>>
  /** pictures recolored already */
  painted: Map<string, Promise<ImageData>>
  tiles: number
}

/** the shape a picture is cut to (see `pictureShadow`) */
type PictureCut = { name: string; inside: (u: number, v: number) => boolean }

export const slideShare = (): SlideShare => ({ shadows: new Map(), painted: new Map(), tiles: 0 })

const PT = 96 / 72
const BLACK: Rgba = { r: 0, g: 0, b: 0, a: 1 }
const WHITE: Rgba = { r: 255, g: 255, b: 255, a: 1 }

/** Lays out one slide as a page. */
export async function slidePage(slide: SlideModel, opts: SlideDrawOptions): Promise<Page> {
  const d = new SlideDrawer(opts)
  d.under = { w: slide.w, h: slide.h }
  const items: DrawItem[] = []
  const all = rectPath(0, 0, slide.w, slide.h)
  // the page is white under a background that lets it through
  items.push({ t: 'path', d: all, fill: { t: 'color', color: WHITE } })
  if (slide.bg) items.push(...(await d.fill(slide.bg, all, { x: 0, y: 0, w: slide.w, h: slide.h })))
  for (const item of await d.elements(slide.els)) items.push(item)
  return { w: slide.w, h: slide.h, items: [{ t: 'group', clip: all, items }], ...(slide.title ? { title: slide.title } : {}) }
}

/** one element of a slide's model, or of a document's diagram, as drawing commands */
export const elementItems = (el: SlideEl, opts: SlideDrawOptions): Promise<DrawItem[]> => new SlideDrawer(opts).element(el)

class SlideDrawer {
  /** (a part that cannot be read leaves its picture out, not the slide) */
  private image = imageLoader(
    (name) => this.opts.part(name),
    (msg) => this.warn(msg),
  )
  private share: SlideShare
  /** the slide's size, which a fill of its background spans */
  under = { w: 0, h: 0 }
  /** tiles of tiled pictures drawn on this slide */
  private tiled = 0
  /** of what is drawn, what the shadow and the glow of a group around it are made of, where that is not all of it */
  private castBy = new WeakMap<DrawItem, DrawItem[]>()
  /** the glows of groups, as the shadows of groups around them are made of them */
  private glows = new WeakSet<DrawItem>()
  /** the pictures drawn that may have transparent pixels */
  private seeThrough = new WeakMap<DrawItem, { image: ImageData; w: number; h: number; flip: Matrix; cropped: boolean; cut?: PictureCut }>()

  constructor(private opts: SlideDrawOptions) {
    this.share = opts.share ?? slideShare()
  }

  private warn(text: string) {
    this.opts.onWarning?.(text)
  }

  /**
   * Elements one over the other, those of a group with effects drawn as one. `bare` gets what a group around them casts
   * its own of: them with their glows, but without the shadows of any of them, and without charts, as in PowerPoint.
   */
  async elements(els: SlideEl[], depth = 0, bare?: DrawItem[]): Promise<DrawItem[]> {
    const out: DrawItem[] = []
    for (const { fx, from, to } of groupRuns(els, depth)) {
      if (!fx) {
        const el = els[from]
        if (!(el.t === 'shape' && el.unseen))
          for (const item of await this.element(el)) {
            out.push(item)
            bare?.push(...(this.castBy.get(item) ?? [item]))
          }
        continue
      }
      const members = els.slice(from, to)
      const held: DrawItem[] = []
      const items = await this.elements(members, depth + 1, held)
      // (in the group's own space, turned as it is, as a shape's effects are)
      const box = boundsOf(members, fx.rot)
      const own: DrawItem[] = [{ t: 'group', transform: fromBox(box), items: held }]
      const light = this.glowOf(fx.effects)
      const glow = light && (await this.groupCast(light, own, box, 'glow'))
      if (glow) {
        // The shadows of this group and of those around it are made of its glow too: one in fewer rings, and not of the
        // glows in it (each group in a group would have some ten times as much to draw)
        const plain = await this.groupCast(light, own, box, 'plain')
        const item: DrawItem = { t: 'group', transform: boxMatrix(box), items: plain?.t === 'group' ? plain.items : [] }
        this.glows.add(item)
        held.unshift(item)
      }
      const under = [fx.shadow ? await this.groupCast(fx.shadow, own, box) : null, glow].filter((i) => !!i)
      if (under.length) out.push({ t: 'group', transform: boxMatrix(box), items: under })
      for (const item of items) out.push(item)
      for (const item of held) bare?.push(item)
    }
    return out
  }

  /** the shadow `sh` of a group's `items`, or its glow; `plain`: a glow to make others of */
  private async groupCast(sh: Shadow, items: DrawItem[], box: Box, as?: 'glow' | 'plain'): Promise<DrawItem | null> {
    const plain = as === 'plain'
    const c = parseColor(sh.c)
    if (!c || c.a <= 0) return null
    const clear: DrawItem[] = []
    const cast = await this.casting(items, { color: { ...c, a: 1 }, blur: sh.blur, clear, plain }, IDENTITY, 1)
    // (a picture made for a shadow is no outline another could be made of)
    return shadowItem(sh, cast, box, { clear: plain ? [] : clear, glow: !!as, most: plain ? 4 : 8 })
  }

  /**
   * `items` without the pictures that have transparent pixels: these go to `clear`, each as the shadow of what it shows
   * (see `pictureShadow`)
   */
  private async casting(items: DrawItem[], sh: { color: Rgba; blur: number; clear: DrawItem[]; plain: boolean }, m: Matrix, opacity: number): Promise<DrawItem[]> {
    const out: DrawItem[] = []
    for (const it of items) {
      if (sh.plain && this.glows.has(it)) continue
      if (it.t !== 'group') {
        out.push(it)
        continue
      }
      const at = it.transform ? multiply(it.transform, m) : m
      const a = opacity * (it.opacity ?? 1)
      const pic = this.seeThrough.get(it)
      if (pic) {
        const made = await this.shadowOf(pic.image, sh.color, sh.blur, pic.w, pic.h, pic.cut)
        if (made !== 'opaque') {
          if (made && !pic.cropped) sh.clear.push({ t: 'group', transform: multiply(pic.flip, at), ...(a < 1 ? { opacity: a } : {}), items: [{ t: 'image', image: made.image, x: made.x, y: made.y, w: made.w, h: made.h }] })
          continue
        }
      }
      out.push({ ...it, items: await this.casting(it.items, sh, at, a) })
    }
    return out
  }

  async element(el: SlideEl): Promise<DrawItem[]> {
    switch (el.t) {
      case 'shape':
        return this.shape(el)
      case 'pic':
        return this.picture(el)
      case 'table':
        return this.table(el)
      case 'chart': {
        // the viewer's chart picture, read back as drawing commands
        const w = Math.max(1, Math.round(el.box.w))
        const h = Math.max(1, Math.round(el.box.h))
        try {
          const items = await svgItems(renderChart(el.model, w, h), this.opts.fonts, { width: el.box.w, height: el.box.h, onMissing: (f) => this.missing(f) })
          const out: DrawItem = { t: 'group', transform: boxMatrix(el.box), items }
          // (as in PowerPoint, no part of the shadow and the glow of a group)
          this.castBy.set(out, [])
          return [out]
        } catch (e) {
          this.warn(`A chart could not be drawn: ${(e as Error).message}`)
          return []
        }
      }
      case 'diagram': {
        const bare: DrawItem[] = []
        const items = await this.elements(el.els, 0, bare)
        const at = fitDiagram(el)
        const placed = (items: DrawItem[]): DrawItem => ({ t: 'group', transform: boxMatrix(el.box), items: [{ t: 'group', transform: multiply(scale(at.k), translate(at.x, at.y)), items }] })
        const out = placed(items)
        this.castBy.set(out, [placed(bare)])
        return [out]
      }
      case 'placeholder':
        this.warn(`${el.label} is not drawn in a PDF`)
        return []
    }
  }

  /**
   * `pictureShadow`, worked out once for a picture drawn the same way again (on this slide, or on another slide of
   * the same export): unpacking the picture is most of the work, and a picture of a layout is on every slide
   */
  private shadowOf(image: ImageData, color: Rgba, blur: number, w: number, h: number, cut?: PictureCut): Promise<PictureShadow | 'opaque' | null> {
    if (!image.key) return pictureShadow(image, color, blur, w, h, cut)
    const key = `${image.key}\n${w}x${h}:${blur}:${cut?.name ?? 'all'}:${color.r},${color.g},${color.b},${color.a}`
    let p = this.share.shadows.get(key)
    if (!p) {
      p = pictureShadow(image, color, blur, w, h, cut)
      this.share.shadows.set(key, p)
    }
    return p
  }

  /** a picture stretched over a box: SVG pictures as drawing commands, others as they are */
  private async picItem(image: ImageData, x: number, y: number, w: number, h: number): Promise<DrawItem> {
    if (image.type === 'image/svg+xml') {
      try {
        const items = await svgItems(new TextDecoder().decode(image.bytes), this.opts.fonts, { width: w, height: h, onMissing: (f) => this.missing(f) })
        return { t: 'group', transform: translate(x, y), items }
      } catch (e) {
        this.warn(`An SVG picture could not be drawn: ${(e as Error).message}`)
        return { t: 'group', items: [] }
      }
    }
    return { t: 'image', image, x, y, w, h }
  }

  /** a fill painted inside `clip`, `box` the area a picture or gradient spans */
  async fill(fill: Fill, clip: Seg[], box: { x: number; y: number; w: number; h: number }, rule?: 'evenodd'): Promise<DrawItem[]> {
    if (fill.t === 'solid') {
      // a pattern: its two colors mixed as much as it covers (its dots are a few device pixels, too fine to draw)
      const c = parseColor(fill.patt ? patternMix(fill.c, fill.patt.bg, fill.patt.prst) : fill.c)
      return c ? [{ t: 'path', d: clip, fill: { t: 'color', color: c }, ...(rule ? { rule } : {}) }] : []
    }
    if (fill.t === 'grad') {
      const stops = isRect(fill.grad) ? stopsOf(fill.grad) : []
      if (stops.length) {
        const items = rectGradient(stops, fill.grad.path!.to, box.w, box.h).map(({ points, line: [x0, y0, x1, y1], stops }): DrawItem => ({
          t: 'path',
          d: [...points.map(([x, y], i) => ({ k: i ? ('L' as const) : ('M' as const), x: box.x + x, y: box.y + y })), { k: 'Z' as const }],
          fill: { t: 'linear', x0: box.x + x0, y0: box.y + y0, x1: box.x + x1, y1: box.y + y1, stops },
        }))
        return [{ t: 'group', clip, ...(rule ? { clipRule: rule } : {}), items }]
      }
      const paint = gradientPaint(fill.grad, box)
      return paint ? [{ t: 'path', d: clip, fill: paint, ...(rule ? { rule } : {}) }] : []
    }
    if (fill.t === 'img') {
      const file = await this.image(fill.target)
      if (!file) return []
      let image = fill.fx ? await this.recolored(file, fill.fx) : file
      // (a JPEG made gray alone: nothing is laid over a fill, see `picture`)
      if (fill.fx?.gray && image === file && file.type === 'image/jpeg') image = { ...file, recolor: { gray: true, levels: [] }, ...(file.key ? { key: `${file.key}\ngray` } : {}) }
      const tiles = fill.tile ? this.tiles(image, fill.tiling, clip, box) : null
      const at = fill.at ?? [0, 0, 1, 1]
      const item: DrawItem = { t: 'group', clip, ...(rule ? { clipRule: rule } : {}), items: tiles ?? [await this.picItem(image, box.x + at[0] * box.w, box.y + at[1] * box.h, at[2] * box.w, at[3] * box.h)] }
      // (the picture alone is see-through, not what is drawn over it)
      return [fill.fx?.alpha === undefined ? item : { t: 'group', opacity: fill.fx.alpha, items: [item] }]
    }
    return []
  }

  /**
   * A tiled picture: copies of it at its own size (a pixel a px) times the tile's scale, from the corner `algn` names
   * moved by the offset, every other one mirrored when `flip` says; null (stretched) when its size is not known or the
   * copies would be too many
   */
  private tiles(image: ImageData, t: Tiling | undefined, clip: Seg[], box: { x: number; y: number; w: number; h: number }): DrawItem[] | null {
    const size = tileSize(image.bytes, t)
    const b = bounds(clip) ?? [box.x, box.y, box.x + box.w, box.y + box.h]
    if (!size) return null
    const [tw, th] = size
    if (!(tw >= 0.5 && th >= 0.5)) return null
    const [ax, ay] = ALIGN[t?.algn ?? 'tl'] ?? [0, 0]
    const fx = t?.flip === 'x' || t?.flip === 'xy'
    const fy = t?.flip === 'y' || t?.flip === 'xy'
    let ox = box.x + ax * box.w - ax * tw + (t?.tx ?? 0)
    let oy = box.y + ay * box.h - ay * th + (t?.ty ?? 0)
    // the origin moved by whole periods (two tiles where they are mirrored) to just before the shape: a far offset is
    // no longer a count of tiles to step through
    const px = fx ? 2 * tw : tw
    const py = fy ? 2 * th : th
    ox += Math.floor((b[0] - ox) / px) * px
    oy += Math.floor((b[1] - oy) / py) * py
    if (!Number.isFinite(ox) || !Number.isFinite(oy)) return null
    const i0 = Math.floor((b[0] - ox) / tw)
    const i1 = Math.ceil((b[2] - ox) / tw)
    const j0 = Math.floor((b[1] - oy) / th)
    const j1 = Math.ceil((b[3] - oy) / th)
    const count = (i1 - i0) * (j1 - j0)
    // (each tile is a drawing command of its own: a slide of many tiled shapes, or a file of many such slides, is not
    // to hold more of them than a page or a file can have a use for)
    if (count > MAX_TILES || this.tiled + count > MAX_TILES_PAGE || this.share.tiles + count > MAX_TILES_ALL) {
      this.warn('A tiled picture of too many tiles is stretched over its shape')
      return null
    }
    if (![i0, i1, j0, j1].every(Number.isSafeInteger)) return null
    this.tiled += count
    this.share.tiles += count
    const items: DrawItem[] = []
    for (let j = j0; j < j1; j++) {
      for (let i = i0; i < i1; i++) {
        const x = ox + i * tw
        const y = oy + j * th
        const mx = fx && i % 2 !== 0
        const my = fy && j % 2 !== 0
        const item: DrawItem = { t: 'image', image, x: 0, y: 0, w: tw, h: th }
        items.push({ t: 'group', transform: [mx ? -1 : 1, 0, 0, my ? -1 : 1, mx ? x + tw : x, my ? y + th : y], items: [item] })
      }
    }
    return items
  }

  /**
   * What the outline `d` of a shape at `box` shows of `paint` laid over a place of the slide, so that the shape's turn
   * and flips do not move it: of an upright picture (`uprightArea`), or, with no `area`, of the slide's background.
   * (The page is white under a see-through one.)
   */
  private async seenThrough(paint: Fill, d: Seg[], box: Box, flip: Matrix, area?: { x: number; y: number; w: number; h: number }): Promise<DrawItem> {
    const placed = multiply(flip, boxMatrix(box))
    // (a flip is its own inverse)
    const back = multiply(fromBox(box), flip)
    const at = transformPath(d, placed)
    const items = await this.fill(paint, at, area ?? { x: 0, y: 0, ...this.under }, 'evenodd')
    return { t: 'group', transform: back, items: area ? items : [{ t: 'path', d: at, fill: { t: 'color', color: WHITE }, rule: 'evenodd' }, ...items] }
  }

  private async shape(el: Extract<SlideEl, { t: 'shape' }>): Promise<DrawItem[]> {
    let { box } = el
    const items: DrawItem[] = []
    const isLine = LINE_GEOMS.has(el.geom)
    // the text first: a shape that grows to its text is drawn at the size it grows to
    let text: DrawItem[] = []
    if (el.text && !el.text.empty) {
      let laid = await this.text(el.text, box.w, box.h, box, frameOfText(el, box.w, box.h))
      text = laid.items
      // the height whose text rectangle holds the text, laid out again for the rectangle of that height
      let tall = box.h
      for (let i = 0; el.text.autofit === 'shape' && !laid.vertical && i < 8; i++) {
        const next = heightFor(el, box.w, laid.needed)
        if (next === undefined || next <= tall + 1) break
        tall = next
        laid = await this.text(el.text, box.w, tall, box, frameOfText(el, box.w, tall))
      }
      if (tall > box.h) {
        // the top stays where it is, unless the text is anchored at the bottom (it grows up) or the middle (both ways)
        const grow = tall - box.h
        // (upside down, the side the text begins at is the other one)
        const up = el.text.anchor === 'ctr' ? grow / 2 : (el.text.anchor === 'b') !== (el.text.upright ? acrossOf(box.rot).over : !!box.flipV) ? grow : 0
        // the centre moves down the shape's own (turned) height by what it grows below its anchored edge
        const d = grow / 2 - up
        const a = ((box.rot ?? 0) * Math.PI) / 180
        const cx = box.x + box.w / 2 - Math.sin(a) * d
        const cy = box.y + box.h / 2 + Math.cos(a) * d
        box = { ...box, x: cx - box.w / 2, y: cy - tall / 2, h: tall }
        text = laid.items
      }
    }
    // the outline flips with the shape; its text is not mirrored (a vertical flip turns it upside down)
    const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
    const shapeItems: DrawItem[] = []
    // (a custom outline is in the file's own size: grown with the box when it grows to its text)
    const custom = el.path !== undefined && box.h !== el.box.h && el.box.h > 0
    const outlines = shapeParts(el, box.w, box.h)
    const ends = lineEnds(outlines, el)
    for (const own of outlines) {
      const d = parsePath(own.d)
      const p = { ...own, d: custom ? transformPath(d, scale(1, box.h / el.box.h)) : d }
      if (!isLine && el.fill && p.fill !== 'none') {
        const paint = pathFill(el.fill, p.fill)
        const area = paint.under ? undefined : uprightArea(paint, box)
        if (!paint.under && !area) for (const item of await this.fill(paint, p.d, { x: 0, y: 0, w: box.w, h: box.h }, 'evenodd')) shapeItems.push(item)
        else shapeItems.push(await this.seenThrough(paint, p.d, box, flip, area))
      }
      if (el.stroke && p.stroke !== false) for (const item of strokeItems(p.d, el.stroke, linePaint(el.stroke, lineArea(el.stroke, box.w, box.h, el.stroke.algn)), { place: el.stroke.algn, head: own === ends.head, tail: own === ends.tail })) shapeItems.push(item)
    }
    if (shapeItems.length) items.push(box.flipH || box.flipV ? { t: 'group', transform: flip, items: shapeItems } : { t: 'group', items: shapeItems })
    // (a shape with no fill casts its text's shadow too, as in PowerPoint)
    const bare = !el.fill || el.fill.t === 'none'
    const cast = [...items, ...(bare ? text : [])]
    const shadow = el.shadow ? shadowItem(el.shadow, cast, box) : null
    const glow = shapeItems.length ? this.effects(el.effects, [items[0]], box) : null
    items.push(...text)
    const out: DrawItem = { t: 'group', transform: boxMatrix(box), items: [...(shadow ? [shadow] : []), ...(glow ? [glow] : []), ...items] }
    if (shadow || (!bare && text.length)) this.castBy.set(out, [{ ...out, items: [...(glow ? [glow] : []), ...cast] }])
    return [out]
  }

  private async picture(el: Extract<SlideEl, { t: 'pic' }>): Promise<DrawItem[]> {
    const { box } = el
    const image = el.target ? await this.image(el.target) : null
    const items: DrawItem[] = []
    // the outline the picture is cut to, in the picture's px before its flips (`clip`: as it is placed)
    const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
    const outline = pictureOutline(el, box.w, box.h)
    const clips = outline ? outline.areas.map((d) => transformPath(parsePath(d), flip)) : [rectPath(0, 0, box.w, box.h)]
    let shadow: DrawItem | undefined
    // what lies under a see-through picture is as faint as it is: its shadow is the shadow of what is drawn
    const faded = (item: DrawItem): DrawItem => (el.fx?.alpha === undefined ? item : { t: 'group', opacity: el.fx.alpha, items: [item] })
    if (image) {
      if (!/^image\/(png|jpeg|gif|svg\+xml)$/.test(image.type)) this.warn(`Pictures in ${image.type.replace(/^image\//, '').toUpperCase()} are not drawn in a PDF yet`)
      let x = 0
      let y = 0
      let w = box.w
      let h = box.h
      if (el.crop) {
        const [l, t, r, b] = el.crop
        w = box.w / Math.max(0.01, 1 - l - r)
        h = box.h / Math.max(0.01, 1 - t - b)
        x = -l * w
        y = -t * h
      }
      const shown = el.fx ? await this.recolored(image, el.fx) : image
      let pic: DrawItem = await this.picItem(shown, x, y, w, h)
      // the cropped picture flipped in its frame, as PowerPoint flips it (about the frame's centre, not the picture's)
      if (box.flipH || box.flipV) pic = { t: 'group', transform: flip, items: [pic] }
      // the shadow of its frame; a picture transparent in places casts the shadow of what it shows (not when cropped:
      // the shadow of the whole picture would show past its crop)
      const tint = el.shadow && parseColor(el.shadow.c)
      // (a PNG or GIF says whether it has transparent pixels once it is unpacked)
      const inside = outline?.areas.map((d) => insidePath(parsePath(d), box.w, box.h))
      const cut = inside && { name: JSON.stringify(outline!.areas), inside: (u: number, v: number) => inside.some((f) => f(u, v)) }
      // (unpacked also when cropped: whether it is opaque decides between its frame's shadow and none)
      const cast = el.shadow && tint && tint.a > 0 && !opaque(shown) && /^image\/(png|gif)$/.test(shown.type) ? await this.shadowOf(shown, tint, el.shadow.blur, box.w, box.h, cut) : null
      if (el.shadow && (opaque(shown) || cast === 'opaque')) {
        const frame = shadowItem(el.shadow, clips.map((d): DrawItem => ({ t: 'path', d, fill: { t: 'color', color: BLACK }, rule: 'evenodd' })), box)
        if (frame) shadow = faded(frame)
      } else if (el.shadow && cast && cast !== 'opaque' && !el.crop) {
        shadow = faded({ t: 'group', transform: multiply(flip, shadowMatrix(el.shadow, box)), items: [{ t: 'image', image: cast.image, x: cast.x, y: cast.y, w: cast.w, h: cast.h }] })
      }
      // (a JPEG is not unpacked to be made gray: a gray laid over it that keeps its lightness takes its colors)
      const gray = el.fx?.gray && shown === image && image.type === 'image/jpeg'
      // once through each area: a clip cannot say the union of several
      const cuts = clips.map((clip): DrawItem => {
        const over: DrawItem[] = gray ? [{ t: 'path', d: clip, fill: { t: 'color', color: { r: 128, g: 128, b: 128, a: 1 } }, rule: 'evenodd', blend: 'color' }] : []
        return { t: 'group', clip, clipRule: 'evenodd', items: [pic, ...over] }
      })
      const all: DrawItem = cuts.length === 1 ? cuts[0] : { t: 'group', items: cuts }
      if (!opaque(shown) && /^image\/(png|gif)$/.test(shown.type)) this.seeThrough.set(all, { image: shown, w: box.w, h: box.h, flip, cropped: !!el.crop, cut })
      items.push(faded(all))
    }
    if (el.stroke) {
      // (around the picture, outside of it)
      const s = el.stroke
      const place = s.algn ?? 'out'
      const paint = linePaint(s, lineArea(s, box.w, box.h, place))
      const line = (outline ? outline.lines.map(parsePath) : [rectPath(0, 0, box.w, box.h)]).flatMap((d) => strokeItems(d, s, paint, { place }))
      if (line.length) items.push(...(box.flipH || box.flipV ? [{ t: 'group' as const, transform: flip, items: line }] : line))
    }
    const glow = this.effects(el.effects, clips.map((d): DrawItem => ({ t: 'path', d, fill: { t: 'color', color: BLACK }, rule: 'evenodd' })), box)
    const lit = glow ? [glow] : []
    const out: DrawItem = { t: 'group', transform: boxMatrix(box), items: [...lit, ...(shadow ? [shadow] : []), ...items] }
    if (shadow) this.castBy.set(out, [{ ...out, items: [...lit, ...items] }])
    return [out]
  }

  /** what a PDF draws of `effects` under `items`: the glow, as a shadow that stays in place and reaches `r` out */
  private effects(effects: Effects | undefined, items: DrawItem[], box: Box): DrawItem | null {
    const glow = this.glowOf(effects)
    return glow && shadowItem(glow, items, box)
  }

  private glowOf(effects: Effects | undefined): Shadow | null {
    if (effects?.soft || effects?.inner) this.warnOnce('Soft edges and inner shadows are not drawn in a PDF')
    return effects?.glow ? { c: effects.glow.c, blur: 2 * effects.glow.r, dx: 0, dy: 0 } : null
  }

  /** the picture in the colors the viewer's filter gives it: the pixels of a PNG or GIF are changed, a JPEG says them */
  private recolored(image: ImageData, fx: PicFx): Promise<ImageData> {
    const steps = pictureSteps(fx)
    if (!steps) return Promise.resolve(image)
    // (a picture with no name of its own gets none: the PDF shares pictures by it)
    const key = image.key && `${image.key}\n${JSON.stringify(steps)}`
    let p = key ? this.share.painted.get(key) : undefined
    if (!p) {
      p = recolorImage(image, steps, key).then((out) => {
        if (out === image && image.type !== 'image/jpeg') this.warnOnce('A recolored picture that is not a PNG, GIF or JPEG is drawn in its own colors in a PDF')
        else if (image.type === 'image/jpeg' && steps.change) this.warnOnce('A color of a JPEG picture that is made transparent or another one is drawn as it is in a PDF')
        return out
      })
      if (key) this.share.painted.set(key, p)
    }
    return p
  }

  private async table(el: Extract<SlideEl, { t: 'table' }>): Promise<DrawItem[]> {
    const { cols, rows } = el
    const xs = [0]
    for (const w of cols) xs.push(xs[xs.length - 1] + w)
    const right = (ci: number, n: number) => xs[Math.min(cols.length, ci + Math.max(1, n))] ?? xs[xs.length - 1]
    // (in a right-to-left table the columns are counted from its right)
    const left = (ci: number, n: number) => (el.rtl ? xs[xs.length - 1] - right(ci, n) : (xs[ci] ?? 0))
    // each cell's text laid out first: the rows go by it (an empty one's too, which is a line of its size)
    const laid = new Map<TCell, { items: DrawItem[]; height: number }>()
    for (const row of rows) {
      for (let ci = 0; ci < row.cells.length; ci++) {
        const cell = row.cells[ci]
        const t = cell.text
        // (vertical text is laid out in the cell as it comes to be: it does not make its row higher)
        if (cell.hidden || !t || t.vert) continue
        const w = right(ci, cell.colSpan) - (xs[ci] ?? 0)
        laid.set(cell, await layoutParagraphs(this.opts.fonts, await this.paras(t), Math.max(0, w - t.ins[0] - t.ins[2]), { wrap: t.wrap, spill: !t.wrap, leading: LEADING, onMissing: (f) => this.missing(f) }))
      }
    }
    const heights = rowHeights(rows, (ri, ci) => {
      const cell = rows[ri].cells[ci]
      const own = laid.get(cell)
      return own ? own.height + cell.text!.ins[1] + cell.text!.ins[3] : 0
    })
    const ys = [0]
    for (const h of heights) ys.push(ys[ys.length - 1] + h)
    const fills: DrawItem[] = []
    const texts: DrawItem[] = []
    const borders: DrawItem[] = []
    // (what is seen of the borders outside of the table: the rest lies on its cells)
    const around: DrawItem[] = []
    const [wide, high] = [xs[xs.length - 1], ys[ys.length - 1]]
    const edge = (s: Stroke | undefined, x0: number, y0: number, x1: number, y1: number) => {
      const color = s && parseColor(s.c)
      if (!s || !color) return
      const c: Paint = { t: 'color', color }
      const d: Seg[] = [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }]
      const items = strokeItems(d, { ...s, w: Math.max(1, s.w) }, c)
      borders.push(...items)
      if ((x0 === x1 && (x0 === 0 || x0 === wide)) || (y0 === y1 && (y0 === 0 || y0 === high))) around.push(...items)
    }
    for (let ri = 0; ri < rows.length; ri++) {
      for (let ci = 0; ci < rows[ri].cells.length; ci++) {
        const cell = rows[ri].cells[ci]
        if (cell.hidden) continue
        const x = left(ci, cell.colSpan)
        const y = ys[ri]
        const w = right(ci, cell.colSpan) - (xs[ci] ?? 0)
        const h = ys[Math.min(rows.length, ri + Math.max(1, cell.rowSpan))] - y
        if (cell.fill) fills.push(...(await this.fill(cell.fill, rectPath(x, y, w, h), { x, y, w, h })))
        const own = laid.get(cell)
        const t = cell.text
        if (own && t) {
          const free = Math.max(0, h - t.ins[1] - t.ins[3] - own.height)
          texts.push({ t: 'group', transform: translate(x + t.ins[0], y + t.ins[1] + (t.anchor === 'ctr' ? free / 2 : t.anchor === 'b' ? free : 0)), items: own.items })
        }
        else if (t && t.vert) texts.push({ t: 'group', transform: translate(x, y), items: (await this.text(t, w, h)).items })
        edge(cell.tlbr, x, y, x + w, y + h)
        edge(cell.bltr, x, y + h, x + w, y)
        edge(cell.bt, x, y, x + w, y)
        edge(cell.bb, x, y + h, x + w, y + h)
        edge(cell.bl, x, y, x, y + h)
        edge(cell.br, x + w, y, x + w, y + h)
        for (const { side, at, stroke } of cell.pieces ?? []) {
          if (side === 'bt' || side === 'bb') {
            const [px, py] = [left(ci + at, 1), side === 'bt' ? y : y + h]
            edge(stroke, px, py, px + (cols[ci + at] ?? 0), py)
          } else {
            const px = side === 'bl' ? x : x + w
            edge(stroke, px, ys[ri + at], px, ys[ri + at + 1])
          }
        }
      }
    }
    const items = [...fills, ...texts, ...borders]
    const cast = el.shadow && solidTable(rows) ? [{ t: 'path' as const, d: rectPath(0, 0, wide, high), fill: { t: 'color' as const, color: BLACK } }, ...around] : items
    const box = { ...el.box, w: wide, h: high }
    const shadow = el.shadow ? shadowItem(el.shadow, cast, box, { clear: [], glow: false, most: cast.length > MAX_CAST ? 2 : 8 }) : null
    const out: DrawItem = { t: 'group', transform: boxMatrix(el.box), items: [...(shadow ? [shadow] : []), ...items] }
    if (shadow) this.castBy.set(out, [{ ...out, items }])
    return [out]
  }

  private missed = new Set<string>()
  private warned = new Set<string>()

  private warnOnce(text: string) {
    if (!this.warned.has(text)) this.warn(text)
    this.warned.add(text)
  }

  private missing(font: string) {
    const name = font.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
    if (this.missed.has(name)) return
    this.missed.add(name)
    this.warn(`No font file for ${name}: its text is set in Helvetica`)
  }

  /** what was found for symbol characters, by character and fonts: a list has the same one on every item */
  private symbols = new Map<string, Promise<{ text: string; font: string }>>()

  /** characters of the symbol font `sym` as they can be set in the font list `font`: `texts` and then any declared family asked for what that has not */
  private symbol(text: string, sym: string, font: string, texts: string[], look: { bold?: boolean; italic?: boolean }): Promise<{ text: string; font: string }> {
    const key = [text, sym, font, look.bold ? 'b' : '', look.italic ? 'i' : '', ...texts].join('\0')
    let found = this.symbols.get(key)
    if (!found) {
      const book = this.opts.fonts
      this.symbols.set(key, (found = (async () => {
        const out = await symbolText(book, text, sym, look)
        return { text: out, font: (await servingFont(book, out, font, texts, look)) ?? font }
      })()))
    }
    return found
  }

  /** the font lists marks were found in: each is asked for once, as a search may read every font file */
  private markFonts = new Map<string, Promise<string | undefined>>()

  /** the font list the mark `text` is set in: its own, one with those of the text, or any that has it */
  private markFont(text: string, own: string, texts: string[]): Promise<string | undefined> {
    const key = [text, own, ...texts].join('\0')
    let found = this.markFonts.get(key)
    if (!found) this.markFonts.set(key, (found = servingFont(this.opts.fonts, text, own, texts, {})))
    return found
  }

  /** a picture bullet's picture, where a PDF can draw it (else its `•` is drawn) */
  private async bulletPicture(target: string): Promise<{ image: ImageData; ratio: number } | undefined> {
    const image = await this.image(target)
    if (!image) return undefined
    const b = image.bytes
    const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
    const size =
      image.type === 'image/png' && b.length >= 24 ? { w: view.getUint32(16), h: view.getUint32(20) }
      : image.type === 'image/gif' && b.length >= 10 ? { w: view.getUint16(6, true), h: view.getUint16(8, true) }
      : image.type === 'image/jpeg' ? jpegInfo(b)
      : null
    if (!size?.w || !size.h) {
      this.warnOnce('A picture bullet that is not a PNG, GIF or JPEG is drawn as • in a PDF')
      return undefined
    }
    return { image, ratio: size.w / size.h }
  }

  private async paras(t: TextBody): Promise<ParaSpec[]> {
    const out: ParaSpec[] = []
    for (const [i, p] of t.paras.entries()) out.push(await this.para(p, i, t))
    return out
  }

  private async para(p: TextBody['paras'][number], i: number, t: TextBody): Promise<ParaSpec> {
    const font = this.opts.defaultFont ?? '"Calibri", Carlito, sans-serif'
    const style = (r: Omit<TRun, 'text'>): RunStyle => ({
      // (a symbol font after the text's own: for the pictures that have no Unicode character)
      font: r.sym ? `${r.font ?? font}, "${r.sym}"` : (r.font ?? font),
      size: r.sz * PT,
      ...(r.b ? { bold: true } : {}),
      ...(r.i ? { italic: true } : {}),
      color: parseColor(r.color) ?? BLACK,
      ...(r.line && parseColor(r.line.c) ? { outline: { color: parseColor(r.line.c)!, width: r.line.w } } : {}),
      ...(r.hollow ? { hollow: true } : {}),
      ...(r.grad ? { gradient: (box) => gradientPaint(r.grad!, box) } : {}),
      ...(r.line?.grad ? { outlineGradient: (box) => gradientPaint(r.line!.grad!, box) } : {}),
      ...(r.u && parseColor(r.uColor) ? { underlineColor: parseColor(r.uColor)! } : {}),
      ...(r.u ? { underline: true } : {}),
      ...(r.u && r.uStyle ? ((x) => ({ ...(x.style === 'solid' ? {} : { underlineStyle: x.style }), ...(x.heavy ? { underlineHeavy: true } : {}) }))(underlineOf(r.uStyle)) : {}),
      ...(r.spc ? { spacing: r.spc * PT } : {}),
      ...(r.strike ? { strike: true } : {}),
      ...(r.dstrike ? { strikeDouble: true } : {}),
      ...(r.baseline ? { baseline: r.baseline } : {}),
      ...(r.caps ? { caps: true } : {}),
      ...(openHref(r.href) ? { href: openHref(r.href)! } : {}),
      ...(r.jump !== undefined ? { dest: { page: r.jump } } : {}),
      ...(parseColor(r.hl) ? { highlight: parseColor(r.hl)! } : {}),
    })
    const runs: ParaSpec['runs'] = []
    for (const r of p.runs) {
      const st = style(r)
      const set = (text: string, style: RunStyle) => {
        if (!r.smallCaps) return void runs.push({ text, style, ...(r.br ? { br: true } : {}) })
        // small capitals: what is typed small is drawn as capitals made smaller, on a line as high as the run's
        for (const t of text.match(/\p{Ll}+|\P{Ll}+/gu) ?? ['']) runs.push(/\p{Ll}/u.test(t) ? { text: t.toUpperCase(), style: { ...style, size: style.size * 0.75, lineSize: style.size } } : { text: t, style })
      }
      // (typed letters of a symbol font as its codes: then they are drawn as those are)
      const own = r.symText && r.sym ? symbolTyped(r.text, r.sym) : r.text
      if (r.br || !r.sym || !SYMBOLS.test(own)) {
        set(r.br ? '' : own, st)
        continue
      }
      // (each symbol by itself, as one may be in the font's file and the next not: those alike are set together)
      let text = ''
      let font = st.font
      for (const t of own.split(SYMBOLS)) {
        const x = SYMBOLS.test(t) ? await this.symbol(t, r.sym, st.font, [], st) : { text: t, font: st.font }
        if (x.font !== font && x.text) {
          if (text) set(text, { ...st, font })
          text = ''
          font = x.font
        }
        text += x.text
      }
      if (text) set(text, { ...st, font })
    }
    const { bullet } = p
    let mark = bullet && { text: bullet.text, font: bullet.font ?? p.runs[0]?.font ?? font }
    // (its codes are read as what they show as already)
    const sym = symbolFontOf(bullet?.font)
    // (a number in digits of its own, where no font has them: in plain ones)
    if (mark && p.auto && /[^\x00-\xff]/.test(mark.text)) {
      const set = await this.opts.fonts.measure({ text: mark.text, font: mark.font, size: 12, weight: bullet!.b ? 700 : 400, italic: !!bullet!.i })
      if (set.pieces.some((x) => !x.font)) mark = { ...mark, text: plainNumber(mark.text, p.auto.type) }
    }
    // (a mark Helvetica has not, such as ■: in a font of the text that has it, else in one Helvetica has, as in documents)
    if (mark && !p.auto && !sym && plainBullet(mark.text) !== mark.text) {
      const found = await this.markFont(mark.text, mark.font, [p.runs[0]?.font, font].filter((f): f is string => !!f))
      mark = found ? { ...mark, font: found } : { ...mark, text: plainBullet(mark.text) }
    }
    if (mark && sym) mark = await this.symbol(mark.text, sym, mark.font, [...new Set([p.runs[0]?.font, font])].filter((f): f is string => !!f), {})
    const picture = bullet?.img ? await this.bulletPicture(bullet.img) : undefined
    return {
      runs,
      // (PowerPoint's stops are counted from the text box's left, a tab without them goes to the next inch)
      tabDef: p.tabDef ?? 96,
      ...(p.tabs ? { tabs: p.tabs } : {}),
      ...(p.algn === 'dist' ? { align: 'justify', distribute: 'letters' } : { align: p.algn }),
      ...(p.rtl ? { rtl: true } : {}),
      marL: p.marL,
      ...(p.marR ? { marR: p.marR } : {}),
      // (that of a list item is where its mark is, see `markPlace`)
      indent: bullet && mark ? p.indent : firstIndent(p),
      ...(p.lnPx ? { linePx: p.lnPx } : { lineMult: (p.lnPct ?? 1) * 1.2 }),
      before: spaceAbove(p, i, t),
      after: spaceBelow(p, i, t),
      ...(bullet && mark ? { bullet: { text: mark.text, style: { font: mark.font, size: bullet.sz * PT, color: parseColor(bullet.color) ?? parseColor(p.runs[0]?.color) ?? BLACK, ...(bullet.b ? { bold: true } : {}), ...(bullet.i ? { italic: true } : {}), ...(bullet.strike ? { strike: true } : {}), ...(bullet.dstrike ? { strikeDouble: true } : {}), ...(bullet.spc ? { spacing: bullet.spc * PT } : {}) }, ...(bullet.pts ? { keeps: true as const } : {}), ...(picture ? { picture } : {}) } } : {}),
      emptySize: p.endSz * PT,
    }
  }

  /**
   * A shape's text in its box (box-local px): insets, columns, vertical anchor, vertical text turned, text that shrinks
   * to fit (`normAutofit`). `needed`: the box height the text takes (its insets too), for a shape that grows to it.
   */
  private async text(t: TextBody, w: number, h: number, shape?: Pick<Box, 'rot' | 'flipV'>, frame?: Margins): Promise<{ items: DrawItem[]; needed: number; vertical: boolean }> {
    if (t.empty) return { items: [], needed: 0, vertical: false }
    if (t.upright && shape) {
      // (in a box of its own, turned back by what the shape is turned by)
      const at = uprightBox({ w, h, rot: shape.rot, flipV: shape.flipV }, frame)
      const own = await this.text({ ...t, upright: undefined }, at.w, at.h)
      return { items: [{ t: 'group', transform: multiply(rotate(-(shape.rot ?? 0), at.w / 2, at.h / 2), translate(at.x, at.y)), items: own.items }], needed: own.needed, vertical: own.vertical || acrossOf(shape.rot).side }
    }
    const way = flowOf(t.vert)
    const vertical = !!way
    const up = way?.mode === 'sideways-lr'
    // (lines that go from left to right: laid out as those from right to left, and put in the other order)
    const back = way?.mode === 'vertical-lr'
    const how: Pick<LayoutOptions, 'leading' | 'standing'> = {
      ...(spacedAbove(way) ? { leading: LEADING } : {}),
      ...(way?.letters === 'upright' ? { standing: { letters: 'all', gap: STACKED_GAP } } : way?.letters === 'mixed' ? { standing: { letters: 'mixed' } } : {}),
    }
    // the sides of the text rectangle and the insets, turned into those of text that is laid out turned
    const [il, it, ir, ib] = t.ins.map((v, i) => v + (frame?.[i] ?? 0))
    const [l, top, r, b] = up ? [ib, il, it, ir] : vertical ? [it, ir, ib, il] : [il, it, ir, ib]
    // vertical text is laid out across the box's height, then turned
    const bw = vertical ? h : w
    const bh = vertical ? w : h
    const room = bh - top - b
    const cols = t.cols && t.cols.n > 1 ? t.cols : undefined
    const colW = cols ? Math.max(0, (bw - l - r - (cols.n - 1) * cols.spc) / cols.n) : Math.max(0, bw - l - r)
    const paras = await this.paras(t)
    const lay = async (k: number, reduce: number, ps = paras, width = colW) => ({ ...(await layoutParagraphs(this.opts.fonts, ps.map((p) => scaled(p, k, reduce)), width, { wrap: t.wrap, spill: !t.wrap, ...how, onMissing: (f) => this.missing(f) })), scale: [k, reduce] as const })
    /** (`last`: the last line that is shown) */
    const flow = (out: LaidOut, last?: number) => (cols ? columns(out, cols.n, colW + cols.spc, room, back, last) : back ? columns(out, 1, 0, Infinity, back, last) : last === undefined ? { items: out.items, height: out.height } : upTo(out, last))
    // text fits when its lines are no lower than the box, and (not wrapped) no wider
    // (a word or a glyph wider than its line overflows it even when lines wrap)
    const fits = (o: LaidOut, f: { height: number }) => f.height <= room + 1 && o.width <= colW + 1
    let out = await lay(1, 0)
    let laid = flow(out)
    if (t.autofit === 'norm' && !fits(out, laid) && room > 0 && colW > 0) {
      // as PowerPoint shrinks text: lines closer first (by up to a fifth), then the text smaller, as little as fits
      for (const reduce of [0.1, 0.2]) {
        out = await lay(1, reduce)
        laid = flow(out)
        if (fits(out, laid)) break
      }
      if (!fits(out, laid)) {
        // the largest scale that fits, down to 1/64 (text that does not fit even then is left at it)
        let lo = 1 / 64
        let hi = 1
        let best: { out: typeof out; laid: { items: DrawItem[]; height: number } } | null = null
        const floor = await lay(lo, 0.2)
        const floorLaid = flow(floor)
        if (!fits(floor, floorLaid)) best = { out: floor, laid: floorLaid }
        else {
          best = { out: floor, laid: floorLaid }
          for (let k = 0; k < 10; k++) {
            const mid = (lo + hi) / 2
            const o = await lay(mid, 0.2)
            const f = flow(o)
            if (fits(o, f)) (best = { out: o, laid: f }), (lo = mid)
            else hi = mid
          }
        }
        out = best.out
        laid = best.laid
      }
    }
    // the lines there is no room for are left out, where the shape says so (one that grows to its text has room for all)
    let shown = paras
    let last: number | undefined
    if (t.over && t.autofit !== 'shape' && room > 0) {
      last = lastLine(out, cols?.n ?? 1, room)
      if (last !== undefined && t.over === 'ellipsis') {
        const k = out.scale
        const cut = await this.dotted(paras, out, last, (ps) => lay(k[0], k[1], ps))
        shown = cut.paras
        out = cut.out
      }
      if (last !== undefined) laid = flow(out, last)
    }
    // the block as wide as its widest line, in the middle: laid out again at that width, so that each paragraph is
    // aligned inside the block
    let dx = 0
    const widest = last === undefined ? out.width : Math.max(...out.lines!.slice(0, last + 1).map((l) => l.width))
    if (t.anchorCtr && !vertical && !cols && widest > 0 && widest < colW) {
      const block = Math.ceil(widest * 100) / 100 + 0.02
      const k = out.scale
      out = await lay(k[0], k[1], shown, block)
      laid = flow(out, last)
      dx = (colW - block) / 2
    }
    const dy = t.anchor === 'ctr' ? (room - laid.height) / 2 : (t.anchor === 'b') !== back ? room - laid.height : 0
    let m: Matrix = translate(l + dx, top + dy)
    if (vertical) m = multiply(m, up ? [0, -1, 1, 0, 0, h] : [0, 1, -1, 0, w, 0])
    const turn = (t.rot ?? 0) + (shape?.flipV ? 180 : 0)
    if (turn % 360) m = multiply(m, rotate(turn, w / 2, h / 2))
    return { items: [{ t: 'group', transform: m, items: laid.items }], needed: laid.height + t.ins[1] + t.ins[3], vertical }
  }

  /** `paras`, laid out as `out`, up to its line `last`, with a … after the last word there that leaves room for it */
  private async dotted<T extends LaidOut>(paras: ParaSpec[], out: T, last: number, lay: (paras: ParaSpec[]) => Promise<T>): Promise<{ paras: ParaSpec[]; out: T }> {
    const { para, from, stop } = out.lines![last]
    // (capitals are counted as they are laid out: more than the letters of the file, where one has none of its own)
    const runs = paras[para].runs.map((r) => (r.style.caps ? { ...r, text: r.text.toUpperCase() } : r))
    /** the line's text, a character for each of its runs' */
    const line = runs.slice(from.run, stop.run + 1).map((r, i) => r.text.slice(i ? 0 : from.at, i + from.run === stop.run ? stop.at : undefined)).join('')
    const upto = (n: number): ParaSpec[] => {
      const kept = runs.slice(0, from.run)
      let left = n
      // (a run the line begins inside: what the lines before have of it)
      for (let k = from.run; k < runs.length && (left > 0 || (k === from.run && from.at > 0)); k++) {
        const own = k === from.run ? from.at : 0
        const text = runs[k].text.slice(0, own + left)
        left -= text.length - own
        kept.push({ ...runs[k], text })
      }
      // (none of the line: the line before ends in a break or in spaces)
      const style = kept.at(-1)?.style ?? runs[0]?.style ?? { ...(paras.flatMap((p) => p.runs)[0]?.style ?? { font: this.opts.defaultFont ?? 'sans-serif', color: BLACK }), size: paras[para].emptySize }
      return [...paras.slice(0, para), { ...paras[para], runs: [...kept, { text: '…', style }] }]
    }
    // (the longest that takes no line more)
    const ends = [...wordEnds(line), 0]
    let best = upto(ends[ends.length - 1])
    let bestOut: T | undefined
    let lo = 0
    let hi = ends.length - 1
    while (lo <= hi) {
      const mid = (lo + hi) >> 1
      const ps = upto(ends[mid])
      const o = await lay(ps)
      if (o.lines!.length <= last + 1) (best = ps), (bestOut = o), (hi = mid - 1)
      else lo = mid + 1
    }
    return { paras: best, out: bestOut ?? (await lay(best)) }
  }
}

async function recolorImage(image: ImageData, steps: PictureSteps, key: string | undefined): Promise<ImageData> {
  const kind = sniffImage(image.bytes)
  // (one that is made gray and nothing else is left: it is so by what is drawn over it)
  if (kind === 'jpeg' && steps.levels.length) return { bytes: image.bytes, type: image.type, recolor: { gray: steps.gray, levels: steps.levels }, ...(key ? { key } : {}) }
  if (kind !== 'png' && kind !== 'gif') return image
  let px
  try {
    px = kind === 'png' ? await decodePng(image.bytes) : decodeGif(image.bytes)
  } catch {
    return image
  }
  // rows of red, green, blue and alpha, each after the byte that says it is not filtered
  const rows = new Uint8Array(px.h * (1 + px.w * 4))
  for (let y = 0; y < px.h; y++) {
    const line = rows.subarray(y * (1 + px.w * 4) + 1, (y + 1) * (1 + px.w * 4))
    for (let x = 0; x < px.w; x++) {
      const i = y * px.w + x
      for (let k = 0; k < 3; k++) line[x * 4 + k] = px.color[i * px.channels + (px.channels === 1 ? 0 : k)]
      line[x * 4 + 3] = px.alpha ? px.alpha[i] : 255
    }
    paintPixels(line, steps)
  }
  // (pixels made see-through: it is no longer a picture that covers what is behind it)
  return { bytes: await png(px.w, px.h, rows), type: 'image/png', ...(key ? { key } : {}) }
}

/**
 * Whether (u, v), 0-1 across and down a w × h box, is inside `d` (even-odd). The crossings of a row are worked out
 * once: a shadow asks every pixel of the rows.
 */
export function insidePath(d: Seg[], w: number, h: number): (u: number, v: number) => boolean {
  // the outline as straight edges, curves in eight pieces
  const edges: [number, number, number, number][] = []
  let x = 0
  let y = 0
  let sx = 0
  let sy = 0
  const to = (nx: number, ny: number) => {
    edges.push([x, y, nx, ny])
    x = nx
    y = ny
  }
  // (filling closes an outline left open)
  for (const s of d) {
    if (s.k === 'Z') to(sx, sy)
    else if (s.k === 'M') to(sx, sy), (x = sx = s.x), (y = sy = s.y)
    else if (s.k === 'L') to(s.x, s.y)
    else if (s.k === 'C') {
      const x0 = x
      const y0 = y
      for (let i = 1; i <= 8; i++) {
        const t = i / 8
        const m = 1 - t
        to(m * m * m * x0 + 3 * m * m * t * s.x1 + 3 * m * t * t * s.x2 + t * t * t * s.x, m * m * m * y0 + 3 * m * m * t * s.y1 + 3 * m * t * t * s.y2 + t * t * t * s.y)
      }
    }
  }
  to(sx, sy)
  const rows = new Map<number, number[]>()
  return (u, v) => {
    let at = rows.get(v)
    if (!at) {
      const py = v * h
      at = []
      for (const [x0, y0, x1, y1] of edges) if (y0 > py !== y1 > py) at.push(x0 + ((py - y0) / (y1 - y0)) * (x1 - x0))
      at.sort((a, b) => a - b)
      rows.set(v, at)
    }
    // the crossings left of the point
    let lo = 0
    let hi = at.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (at[mid] < u * w) lo = mid + 1
      else hi = mid
    }
    return lo % 2 === 1
  }
}

/** box-local px to slide px: the box's place, turned about its centre */
function boxMatrix(b: Box): Matrix {
  let m: Matrix = IDENTITY
  if (b.rot) m = rotate(b.rot, b.w / 2, b.h / 2)
  return multiply(m, translate(b.x, b.y))
}

/** and back */
const fromBox = (b: Box): Matrix => multiply(translate(-b.x, -b.y), rotate(-(b.rot ?? 0), b.w / 2, b.h / 2))

/** a gradient of CSS (that of a cell or of a data bar), `linear-gradient(Adeg, c p%, …)` or `radial-gradient(circle at X% Y%, …)`, over `box` as CSS spans it */
export function gradient(css: string, box: { x: number; y: number; w: number; h: number }): Paint | null {
  const stops = gradStops(css)
  if (!stops.length) return null
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  if (/^radial/i.test(css)) {
    // the centre where it says (else the middle), out to the farthest corner
    const at = /circle at (-?[\d.e+]+)% (-?[\d.e+]+)%/i.exec(css)
    const x = box.x + (box.w * Number(at?.[1] ?? 50)) / 100
    const y = box.y + (box.h * Number(at?.[2] ?? 50)) / 100
    const r = Math.hypot(Math.max(Math.abs(x - box.x), Math.abs(box.x + box.w - x)), Math.max(Math.abs(y - box.y), Math.abs(box.y + box.h - y)))
    return { t: 'radial', cx: x, cy: y, r, fx: x, fy: y, stops }
  }
  const deg = Number(/(-?[\d.]+)deg/.exec(css)?.[1] ?? 180)
  const a = (deg * Math.PI) / 180
  // CSS: 0deg points up, 90deg right; the line is as long as the box is across in that direction
  const dx = Math.sin(a)
  const dy = -Math.cos(a)
  const half = (Math.abs(box.w * dx) + Math.abs(box.h * dy)) / 2
  return { t: 'linear', x0: cx - dx * half, y0: cy - dy * half, x1: cx + dx * half, y1: cy + dy * half, stops }
}

/** what the line `s` is drawn with: its color, or its gradient over `area` (see `lineArea`) */
function linePaint(s: Stroke, area: { x: number; y: number; w: number; h: number }): Paint | null {
  const color = parseColor(s.c)
  return (s.grad && gradientPaint(s.grad, area)) ?? (color && { t: 'color', color })
}

/** the line `s` along `d`, drawn with `paint` (see `outlineInks`) */
function strokeItems(d: Seg[], s: Stroke, paint: Paint | null, at: Parameters<typeof outlineInks>[2] = {}): DrawItem[] {
  if (!paint) return []
  const inks = outlineInks(d, s, at)
  // a see-through line and its ends are drawn whole and then made see-through: of one color where they overlap
  // (a gradient that is more see-through in one place than in another is drawn as it is)
  const alphas = paint.t === 'color' ? [paint.color.a] : paint.stops.map((p) => p.color.a)
  const see = ((at.head && s.head) || (at.tail && s.tail)) && alphas.every((a) => a === alphas[0]) ? alphas[0] : 1
  const whole = (c: Rgba): Rgba => ({ ...c, a: 1 })
  const color: Paint = see >= 1 ? paint : paint.t === 'color' ? { t: 'color', color: whole(paint.color) } : { ...paint, stops: paint.stops.map((p) => ({ ...p, color: whole(p.color) })) }
  const items = inks.map(({ d, line, rule }): DrawItem => {
    if (!line) return { t: 'path', d, fill: color, ...(rule ? { rule } : {}) }
    const { w: width, ...look } = line
    return { t: 'path', d, stroke: { paint: color, width, ...look } }
  })
  return see < 1 ? [{ t: 'group', opacity: see, items }] : items
}

/** the paragraph's text `scale` times as large, its lines `reduce` closer (text shrunk to fit its shape) */
function scaled(p: ParaSpec, k: number, reduce: number): ParaSpec {
  if (k === 1 && !reduce) return p
  const run = (st: RunStyle): RunStyle => ({ ...st, size: st.size * k, ...(st.lineSize ? { lineSize: st.lineSize * k } : {}) })
  return {
    ...p,
    runs: p.runs.map((r) => ({ ...r, style: run(r.style) })),
    ...(p.bullet && !p.bullet.keeps ? { bullet: { ...p.bullet, style: run(p.bullet.style) } } : {}),
    ...(p.linePx !== undefined ? { linePx: p.linePx * k * (1 - reduce) } : { lineMult: (p.lineMult ?? 1.2) * (1 - reduce) }),
    before: p.before * k,
    after: p.after * k,
    emptySize: p.emptySize * k,
  }
}

/** the last line there is room for in `n` columns `room` high, the first one always; undefined: all are shown */
function lastLine(out: LaidOut, n: number, room: number): number | undefined {
  const lines = out.lines ?? []
  let col = 0
  let top = 0
  for (let i = 1; i < lines.length; i++) {
    const { top: y, bottom, own } = lines[i]
    // (columns are filled as a browser fills them: a line is in one as a whole)
    if (n === 1 ? lineFits(y, bottom, room, own) : bottom - top <= room + 0.5 || lines[i - 1].top < top) continue
    if (col === n - 1) return i - 1
    col++
    top = y
  }
  return undefined
}

/** the lines of `out` up to `last` */
function upTo(out: LaidOut, last: number): { items: DrawItem[]; height: number } {
  const line = out.lines?.[last]
  return line ? { items: out.items.slice(0, line.end), height: line.bottom } : out
}

/**
 * Lines flowed into `n` columns `step` px apart, each as high as the box's `room`, or as much higher as the text needs
 * to fit in them (as `fitColumns` does on the screen): a line goes to the next column when it would end below the
 * column, unless it is the column's first. `back`: the last line of each column first
 */
function columns(out: LaidOut, n: number, step: number, room: number, back = false, last?: number): { items: DrawItem[]; height: number } {
  const lines = (out.lines ?? []).slice(0, last === undefined ? undefined : last + 1)
  if (!lines.length) return { items: out.items, height: out.height }
  /** the lines of each column when columns are `tall`, and the height of the highest */
  const flow = (tall: number) => {
    const at: { col: number; top: number }[] = []
    let col = 0
    let top = 0
    let height = 0
    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i]
      if (col < n - 1 && i > 0 && ln.bottom - top > tall + 0.5 && lines[i - 1].top >= top) {
        col++
        top = ln.top
      }
      at.push({ col, top })
      height = Math.max(height, ln.bottom - top)
    }
    // (the last paragraph's space after is the last column's)
    return { at, height: last === undefined ? Math.max(height, out.height - top) : height }
  }
  let laid = flow(room)
  if (last === undefined && laid.height > room + 0.5) {
    // the least height they all fit in: the whole text's does
    let lo = Math.max(0, room)
    let hi = out.height
    while (hi - lo > 0.5) {
      const mid = (lo + hi) / 2
      if (flow(mid).height <= mid + 0.5) hi = mid
      else lo = mid
    }
    laid = flow(hi)
  }
  const items: DrawItem[] = []
  laid.at.forEach(({ col, top }, i) => {
    const part = out.items.slice(lines[i].start, lines[i].end)
    if (part.length) items.push({ t: 'group', transform: translate(col * step, back ? laid.height + top - lines[i].top - lines[i].bottom : -top), items: part })
  })
  return { items, height: laid.height }
}


/** things in a table past which the blur of its shadow is of two steps: each step draws all of them again */
const MAX_CAST = 1000

/** tiles of a tiled picture past which it is stretched */
const MAX_TILES = 4096
/** the same for all the tiled pictures of a slide together, and of all the slides of one export (`SlideShare`) */
const MAX_TILES_PAGE = 4 * MAX_TILES
const MAX_TILES_ALL = 64 * MAX_TILES

/**
 * An outer shadow behind `items` (box-local): their shape in the shadow's color, moved and scaled as the file says,
 * its blur drawn as rings that fade outwards (a PDF has no blur), the whole made as transparent as the color.
 * `whole`: of a group, which casts one shadow, no darker where the shapes in it overlap; `clear`: the shadows of those of
 * its pictures that are made as pictures (in the solid color). `glow`: letters have rings too; in a shadow, which would be
 * a dark band, they are as they are and get paler the wider the blur. `most`: how many rings at most.
 */
function shadowItem(sh: Shadow, items: DrawItem[], box: Box, whole?: { clear: DrawItem[]; glow: boolean; most: number }): DrawItem | null {
  const c = parseColor(sh.c)
  const clear = whole?.clear.length ? whole.clear : undefined
  if (!c || c.a <= 0 || !(items.length || clear)) return null
  const solid: Rgba = { ...c, a: 1 }
  const flat = silhouette(items, solid, whole && !whole.glow ? sh.blur : 0)
  if (!flat.length && !clear) return null
  // (a shadow only moved is the group moved; a changed one has its paths changed, so that its blur is not changed with them)
  const shape = slanted(sh) ? moved(flat, shadowMatrix(sh, box)) : flat
  const out: DrawItem[] = []
  if (sh.blur > 0.5) {
    const steps = Math.max(2, Math.min(whole?.most ?? 8, Math.round(sh.blur / 2)))
    // the k-th ring from the outside makes k / (steps + 1) of the color where the rings lie over one another
    let prev = 0
    for (let k = 1; k <= steps; k++) {
      const want = k / (steps + 1)
      const a = 1 - (1 - want) / (1 - prev)
      prev = want
      const spread = (sh.blur / 2) * (1 - (k - 1) / steps)
      const grown = rings(shape, whole ? solid : { ...solid, a }, spread, whole?.glow)
      if (whole && grown.length) out.push({ t: 'group', opacity: a, items: grown })
      else out.push(...grown)
    }
  }
  out.push(...shape)
  if (clear) out.push(...(slanted(sh) ? [{ t: 'group' as const, transform: shadowMatrix(sh, box), items: clear }] : clear))
  return { t: 'group', ...(slanted(sh) ? {} : { transform: shadowMatrix(sh, box) }), ...(c.a < 1 ? { opacity: c.a } : {}), items: out }
}

/** `items` where the matrix `m` puts them: paths moved themselves, so that a blur grown around them stays as wide all round */
function moved(items: DrawItem[], m: Matrix): DrawItem[] {
  const k = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]))
  return items.map((it): DrawItem => {
    if (it.t === 'path') return { ...it, d: transformPath(it.d, m), ...(it.stroke ? { stroke: { ...it.stroke, width: it.stroke.width * k, ...(it.stroke.dash ? { dash: it.stroke.dash.map((v) => v * k) } : {}) } } : {}) }
    if (it.t !== 'group') return { t: 'group', transform: m, items: [it] }
    const { transform, clip, items: held, ...group } = it
    const inner = transform ? multiply(transform, m) : m
    return { ...group, ...(clip ? { clip: transformPath(clip, inner) } : {}), items: moved(held, inner) }
  })
}

/** how opaque a paint is: a gradient as its most opaque stop */
const alphaOf = (p: Paint) => (p.t === 'color' ? p.color.a : Math.max(0, ...p.stops.map((s) => s.color.a)))

/**
 * what `items` cover, in one color, each part as transparent as it is (one that cannot be seen casts nothing):
 * pictures as their boxes, links left out. `blur`: letters are paler by it, as thin as they are
 */
function silhouette(items: DrawItem[], c: Rgba, blur = 0): DrawItem[] {
  const out: DrawItem[] = []
  const as = (a: number) => ({ t: 'color' as const, color: { ...c, a: c.a * a } })
  for (const it of items) {
    if (it.t === 'path') {
      const fill = it.fill && alphaOf(it.fill) > 0 ? as(alphaOf(it.fill)) : undefined
      const stroke = it.stroke && it.stroke.width > 0 && alphaOf(it.stroke.paint) > 0 ? { ...it.stroke, paint: as(alphaOf(it.stroke.paint)) } : undefined
      if (fill || stroke) out.push({ t: 'path', d: it.d, ...(fill ? { fill } : {}), ...(it.rule ? { rule: it.rule } : {}), ...(stroke ? { stroke } : {}) })
    } else if (it.t === 'text') {
      // (an `echo`: a copy and a search of the page have the text once)
      const edge = it.outline ? alphaOf(it.outline.paint ?? { t: 'color', color: it.outline.color }) : 0
      const a = it.paint ? alphaOf(it.paint) : Math.max(it.fill.a, edge)
      const pale = c.a * (blur > 0 ? Math.min(1, (it.size / 4 + (it.outline?.width ?? 0)) / blur) : 1)
      if (a > 0) out.push({ ...it, fill: { ...c, a: pale * (it.fill.a > 0 || it.paint ? a : 0) }, paint: undefined, ...(it.outline ? { outline: { width: it.outline.width, color: { ...c, a: pale * edge } } } : {}), echo: true })
    } else if (it.t === 'image') out.push({ t: 'path', d: rectPath(it.x, it.y, it.w, it.h), fill: as(it.opacity ?? 1) })
    else if (it.t === 'group') {
      const inner = silhouette(it.items, c, blur)
      if (!inner.length) continue
      // what a clip shows (a picture fill) casts its clip's shape: a path, which the blur's rings can grow past
      if (it.clip) out.push({ t: 'group', ...(it.transform ? { transform: it.transform } : {}), items: [{ t: 'path', d: it.clip, fill: { t: 'color', color: c }, ...(it.clipRule ? { rule: it.clipRule } : {}) }] })
      // (a see-through picture fill casts as faint a shadow as it is drawn)
      else out.push({ ...it, items: inner })
    }
  }
  return out
}

/** the paths of a silhouette, with `letters` its text too, grown by `spread` px all round (a stroke as wide on both sides), in `c` */
function rings(items: DrawItem[], c: Rgba, spread: number, letters = false): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'path') {
      // (as transparent as the part of the silhouette it grows)
      const k = { ...c, a: c.a * Math.max(it.fill ? alphaOf(it.fill) : 0, it.stroke ? alphaOf(it.stroke.paint) : 0) }
      out.push({ t: 'path', d: it.d, ...(it.fill ? { fill: { t: 'color', color: k } } : {}), ...(it.rule ? { rule: it.rule } : {}), stroke: { paint: { t: 'color', color: k }, width: (it.stroke?.width ?? 0) + 2 * spread, join: 'round', cap: 'round', ...(it.stroke?.dash && !it.fill ? { dash: it.stroke.dash } : {}) } })
    } else if (it.t === 'text' && letters) {
      const k = { ...c, a: c.a * Math.max(it.fill.a, it.outline?.color.a ?? 0) }
      out.push({ ...it, fill: k, outline: { color: k, width: (it.outline?.width ?? 0) + 2 * spread } })
    } else if (it.t === 'group') {
      const inner = rings(it.items, c, spread, letters)
      if (inner.length) out.push({ ...it, items: inner })
    }
  }
  return out
}

/** a picture with no transparent pixels: a JPEG, a PNG of no alpha channel and no transparent color */
function opaque(img: ImageData): boolean {
  const b = img.bytes
  const kind = sniffImage(b)
  if (kind === 'jpeg') return true
  if (kind !== 'png' || b.length < 33) return false
  const type = b[25]
  if (type === 4 || type === 6) return false
  // a transparent color (tRNS) before the pixels
  for (let at = 8; at + 8 <= b.length; ) {
    const len = ((b[at] << 24) | (b[at + 1] << 16) | (b[at + 2] << 8) | b[at + 3]) >>> 0
    const name = String.fromCharCode(b[at + 4], b[at + 5], b[at + 6], b[at + 7])
    if (name === 'tRNS') return false
    if (name === 'IDAT' || name === 'IEND') return true
    at += 12 + len
  }
  return true
}

export interface NotesPageOptions {
  fonts: FontBook
  /** the page's size, px (default 720 × 960) */
  w?: number
  h?: number
  /** the font of the notes (default Calibri, as the slides') */
  defaultFont?: string
  onWarning?: (text: string) => void
}

/**
 * A notes page, as PowerPoint prints one: the slide's page made smaller at the top, framed, and the slide's notes under
 * it in 12 pt.
 */
export async function notesPage(slide: Page, notes: string | undefined, opts: NotesPageOptions): Promise<Page> {
  const W = opts.w ?? 720
  const H = opts.h ?? 960
  // the places of PowerPoint's own notes master: the slide in the top third, the notes below it
  const img = { x: W * 0.1, y: H * 0.075, w: W * 0.8, h: H * 0.375 }
  const body = { x: W * 0.1, y: H * 0.475, w: W * 0.8, h: H * 0.45 }
  const k = Math.min(img.w / slide.w, img.h / slide.h)
  const sw = slide.w * k
  const sh = slide.h * k
  const sx = img.x + (img.w - sw) / 2
  const sy = img.y + (img.h - sh) / 2
  const items: DrawItem[] = [
    { t: 'path', d: rectPath(0, 0, W, H), fill: { t: 'color', color: WHITE } },
    // (links of the slide are left out: they would lead off a picture of it)
    { t: 'group', transform: multiply(scale(k), translate(sx, sy)), clip: rectPath(0, 0, slide.w, slide.h), items: withoutLinks(slide.items) },
    { t: 'path', d: rectPath(sx, sy, sw, sh), stroke: { paint: { t: 'color', color: BLACK }, width: 0.75 } },
  ]
  if (notes?.trim()) {
    const font = opts.defaultFont ?? '"Calibri", Carlito, sans-serif'
    const missed = new Set<string>()
    const style: RunStyle = { font, size: 12 * PT, color: BLACK }
    const paras: ParaSpec[] = notes.split(/\r\n|\r|\n/).map((line) => ({ runs: [{ text: line, style }], align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 12 * PT }))
    const lay = (k: number) =>
      layoutParagraphs(opts.fonts, paras.map((p) => scaled(p, k, 0)), body.w, {
        onMissing: (f) => {
          const name = f.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
          if (!missed.has(name)) missed.add(name), opts.onWarning?.(`No font file for ${name}: its text is set in Helvetica`)
        },
      })
    // notes longer than their place are made smaller until they fit (down to an eighth: past it, they are cut off)
    let out = await lay(1)
    if (out.height > body.h) {
      let lo = 1 / 8
      let hi = 1
      out = await lay(lo)
      if (out.height <= body.h) {
        for (let k = 0; k < 8; k++) {
          const mid = (lo + hi) / 2
          const o = await lay(mid)
          if (o.height <= body.h) (out = o), (lo = mid)
          else hi = mid
        }
      }
    }
    items.push({ t: 'group', transform: translate(body.x, body.y), ...(out.height > body.h ? { clip: rectPath(0, 0, body.w, body.h) } : {}), items: out.items })
  }
  return { w: W, h: H, items, ...(slide.title ? { title: slide.title } : {}) }
}

function withoutLinks(items: DrawItem[]): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'link') continue
    out.push(it.t === 'group' ? { ...it, items: withoutLinks(it.items) } : it)
  }
  return out
}
