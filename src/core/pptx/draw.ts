/**
 * A slide as a page of drawing commands (#46): shapes, pictures, tables and text placed as the viewer places them
 * (`SlideView`), text laid out in the host's font files. A PDF or SVG backend paints the page.
 */
import type { FontBook } from '../font/book'
import { bounds, ellipsePath, multiply, parseColor, parsePath, rectPath, rotate, roundRectPath, scale, transformPath, translate, IDENTITY } from '../draw/path'
import { imageLoader, jpegInfo, sniffImage } from '../draw/image'
import { svgItems } from '../draw/svg-in'
import { layoutParagraphs, type LaidOut, type ParaSpec, type RunStyle } from '../draw/text'
import { renderChart } from '../xlsx/chart-svg'
import type { DrawItem, ImageData, Matrix, Page, Paint, Rgba, Seg, StrokeStyle } from '../draw/types'
import { dict } from '../dict'
import { openHref } from '../url'
import { geomFillPath, geomPath, LINE_GEOMS } from './geometry'
import { pictureShadow, type PictureShadow } from './shadow'
import type { Box, EndSize, Fill, Shadow, SlideEl, SlideModel, Stroke, TCell, TextBody, Tiling } from './types'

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
  tiles: number
}

export const slideShare = (): SlideShare => ({ shadows: new Map(), tiles: 0 })

const PT = 96 / 72
const BLACK: Rgba = { r: 0, g: 0, b: 0, a: 1 }
const WHITE: Rgba = { r: 255, g: 255, b: 255, a: 1 }

/** Lays out one slide as a page. */
export async function slidePage(slide: SlideModel, opts: SlideDrawOptions): Promise<Page> {
  const d = new SlideDrawer(opts)
  const items: DrawItem[] = []
  const all = rectPath(0, 0, slide.w, slide.h)
  // the page is white under a background that lets it through
  items.push({ t: 'path', d: all, fill: { t: 'color', color: WHITE } })
  if (slide.bg) items.push(...(await d.fill(slide.bg, all, { x: 0, y: 0, w: slide.w, h: slide.h })))
  for (const el of slide.els) if (!(el.t === 'shape' && el.unseen)) items.push(...(await d.element(el)))
  return { w: slide.w, h: slide.h, items: [{ t: 'group', clip: all, items }], ...(slide.title ? { title: slide.title } : {}) }
}

class SlideDrawer {
  /** (a part that cannot be read leaves its picture out, not the slide) */
  private image = imageLoader(
    (name) => this.opts.part(name),
    (msg) => this.warn(msg),
  )
  private share: SlideShare
  /** tiles of tiled pictures drawn on this slide */
  private tiled = 0

  constructor(private opts: SlideDrawOptions) {
    this.share = opts.share ?? slideShare()
  }

  private warn(text: string) {
    this.opts.onWarning?.(text)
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
          return [{ t: 'group', transform: boxMatrix(el.box), items }]
        } catch (e) {
          this.warn(`A chart could not be drawn: ${(e as Error).message}`)
          return []
        }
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
  private shadowOf(image: ImageData, color: Rgba, blur: number, w: number, h: number, cut?: { name: string; inside: (u: number, v: number) => boolean }): Promise<PictureShadow | 'opaque' | null> {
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
      let c = parseColor(fill.c)
      // a pattern: its two colors mixed as much as it covers (its dots are a few device pixels, too fine to draw)
      if (c && fill.patt) {
        const bg = parseColor(fill.patt.bg)
        if (bg) c = mix(bg, c, PATTERN_COVER[fill.patt.prst] ?? 0.5)
      }
      return c ? [{ t: 'path', d: clip, fill: { t: 'color', color: c }, ...(rule ? { rule } : {}) }] : []
    }
    if (fill.t === 'grad') {
      const paint = gradient(fill.css, box)
      return paint ? [{ t: 'path', d: clip, fill: paint, ...(rule ? { rule } : {}) }] : []
    }
    if (fill.t === 'img') {
      const image = await this.image(fill.target)
      if (!image) return []
      const tiles = fill.tile ? this.tiles(image, fill.tiling, clip, box) : null
      if (tiles) return [{ t: 'group', clip, ...(rule ? { clipRule: rule } : {}), items: tiles }]
      return [{ t: 'group', clip, ...(rule ? { clipRule: rule } : {}), items: [await this.picItem(image, box.x, box.y, box.w, box.h)] }]
    }
    return []
  }

  /**
   * A tiled picture: copies of it at its own size (a pixel a px) times the tile's scale, from the corner `algn` names
   * moved by the offset, every other one mirrored when `flip` says; null (stretched) when its size is not known or the
   * copies would be too many
   */
  private tiles(image: ImageData, t: Tiling | undefined, clip: Seg[], box: { x: number; y: number; w: number; h: number }): DrawItem[] | null {
    const size = pixelSize(image.bytes)
    const b = bounds(clip) ?? [box.x, box.y, box.x + box.w, box.y + box.h]
    if (!size) return null
    const tw = size[0] * Math.abs(t?.sx ?? 1)
    const th = size[1] * Math.abs(t?.sy ?? 1)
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

  private async shape(el: Extract<SlideEl, { t: 'shape' }>): Promise<DrawItem[]> {
    let { box } = el
    const items: DrawItem[] = []
    const isLine = LINE_GEOMS.has(el.geom)
    // the text first: a shape that grows to its text is drawn at the size it grows to
    let text: DrawItem[] = []
    if (el.text && !el.text.empty) {
      const laid = await this.text(el.text, box.w, box.h)
      text = laid.items
      if (el.text.autofit === 'shape' && !laid.vertical && laid.needed > box.h + 1) {
        // the top stays where it is, unless the text is anchored at the bottom (it grows up) or the middle (both ways)
        const grow = laid.needed - box.h
        const up = el.text.anchor === 'b' ? grow : el.text.anchor === 'ctr' ? grow / 2 : 0
        // the centre moves down the shape's own (turned) height by what it grows below its anchored edge
        const d = grow / 2 - up
        const a = ((box.rot ?? 0) * Math.PI) / 180
        const cx = box.x + box.w / 2 - Math.sin(a) * d
        const cy = box.y + box.h / 2 + Math.cos(a) * d
        box = { ...box, x: cx - box.w / 2, y: cy - laid.needed / 2, h: laid.needed }
        text = (await this.text(el.text, box.w, box.h)).items
      }
    }
    // (a custom outline is in the file's own size: grown with the box when it grows to its text)
    const d = el.path ? (box.h !== el.box.h && el.box.h > 0 ? transformPath(parsePath(el.path), scale(1, box.h / el.box.h)) : parsePath(el.path)) : parsePath(geomPath(el.geom, box.w, box.h, el.adj))
    // the outline flips with the shape, its text does not
    const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
    const shapeItems: DrawItem[] = []
    const fillD = el.path ? null : geomFillPath(el.geom, box.w, box.h, el.adj)
    if (!isLine && el.fill) shapeItems.push(...(await this.fill(el.fill, fillD ? parsePath(fillD) : d, { x: 0, y: 0, w: box.w, h: box.h }, 'evenodd')))
    if (el.stroke) shapeItems.push(...strokeItems(d, el.stroke))
    if (shapeItems.length) items.push(box.flipH || box.flipV ? { t: 'group', transform: flip, items: shapeItems } : { t: 'group', items: shapeItems })
    // (a shape of no fill nor outline casts its text's shadow in PowerPoint: not drawn, as text drawn twice would be
    // copied twice out of the PDF)
    const shadow = el.shadow && shapeItems.length ? shadowItem(el.shadow, [items[0]], box) : null
    items.push(...text)
    return [{ t: 'group', transform: boxMatrix(box), items: shadow ? [shadow, ...items] : items }]
  }

  private async picture(el: Extract<SlideEl, { t: 'pic' }>): Promise<DrawItem[]> {
    const { box } = el
    const image = el.target ? await this.image(el.target) : null
    const items: DrawItem[] = []
    const clip = el.geom === 'ellipse' ? ellipsePath(box.w / 2, box.h / 2, box.w / 2, box.h / 2) : el.geom === 'roundRect' ? roundRectPath(0, 0, box.w, box.h, Math.min(box.w, box.h) * 0.1667) : rectPath(0, 0, box.w, box.h)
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
      let pic: DrawItem = await this.picItem(image, x, y, w, h)
      // the cropped picture flipped in its frame, as PowerPoint flips it (about the frame's centre, not the picture's)
      if (box.flipH || box.flipV) pic = { t: 'group', transform: [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0], items: [pic] }
      // the shadow of its frame; a picture transparent in places casts the shadow of what it shows (not when cropped:
      // the shadow of the whole picture would show past its crop)
      const tint = el.shadow && parseColor(el.shadow.c)
      // (a PNG or GIF says whether it has transparent pixels once it is unpacked)
      const cut = el.geom === 'ellipse' ? { name: 'ellipse', inside: (u: number, v: number) => (u - 0.5) ** 2 + (v - 0.5) ** 2 <= 0.25 } : el.geom === 'roundRect' ? { name: 'roundRect', inside: inRoundRect(box.w, box.h, Math.min(box.w, box.h) * 0.1667) } : undefined
      // (unpacked also when cropped: whether it is opaque decides between its frame's shadow and none)
      const cast = el.shadow && tint && tint.a > 0 && !opaque(image) && /^image\/(png|gif)$/.test(image.type) ? await this.shadowOf(image, tint, el.shadow.blur, box.w, box.h, cut) : null
      if (el.shadow && (opaque(image) || cast === 'opaque')) {
        const frame = shadowItem(el.shadow, [{ t: 'path', d: clip, fill: { t: 'color', color: BLACK } }], box)
        if (frame) items.push(frame)
      } else if (el.shadow && cast && cast !== 'opaque' && !el.crop) {
        const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
        items.push({ t: 'group', transform: multiply(flip, shadowMatrix(el.shadow, box)), items: [{ t: 'image', image: cast.image, x: cast.x, y: cast.y, w: cast.w, h: cast.h }] })
      }
      items.push({ t: 'group', clip, items: [pic] })
    }
    if (el.stroke) {
      // a CSS outline: around the box, outside it
      const s = el.stroke
      const c = parseColor(s.c)
      if (c) items.push({ t: 'path', d: rectPath(-s.w / 2, -s.w / 2, box.w + s.w, box.h + s.w), stroke: { paint: { t: 'color', color: c }, width: s.w } })
    }
    return [{ t: 'group', transform: boxMatrix(box), items }]
  }

  private async table(el: Extract<SlideEl, { t: 'table' }>): Promise<DrawItem[]> {
    const { cols, rows } = el
    const xs = [0]
    for (const w of cols) xs.push(xs[xs.length - 1] + w)
    const right = (ci: number, n: number) => xs[Math.min(cols.length, ci + Math.max(1, n))] ?? xs[xs.length - 1]
    // each cell's text laid out first: rows grow to their text, as a table's rows do in the viewer
    const heights = rows.map((r) => r.h)
    const laid = new Map<TCell, DrawItem[]>()
    for (let ri = 0; ri < rows.length; ri++) {
      for (let ci = 0; ci < rows[ri].cells.length; ci++) {
        const cell = rows[ri].cells[ci]
        const t = cell.text
        if (cell.hidden || !t || t.empty) continue
        const w = right(ci, cell.colSpan) - (xs[ci] ?? 0)
        const out = await layoutParagraphs(this.opts.fonts, t.paras.map((p) => this.para(p)), Math.max(0, w - t.ins[0] - t.ins[2]), { wrap: t.wrap, onMissing: (f) => this.missing(f) })
        laid.set(cell, out.items)
        if (cell.rowSpan <= 1) heights[ri] = Math.max(heights[ri], out.height + t.ins[1] + t.ins[3])
      }
    }
    const ys = [0]
    for (const h of heights) ys.push(ys[ys.length - 1] + h)
    const fills: DrawItem[] = []
    const texts: DrawItem[] = []
    const borders: DrawItem[] = []
    const edge = (s: Stroke | undefined, x0: number, y0: number, x1: number, y1: number) => {
      const c = s && parseColor(s.c)
      if (s && c) borders.push({ t: 'path', d: [{ k: 'M', x: x0, y: y0 }, { k: 'L', x: x1, y: y1 }], stroke: { paint: { t: 'color', color: c }, width: Math.max(1, s.w) } })
    }
    for (let ri = 0; ri < rows.length; ri++) {
      for (let ci = 0; ci < rows[ri].cells.length; ci++) {
        const cell = rows[ri].cells[ci]
        if (cell.hidden) continue
        const x = xs[ci] ?? 0
        const y = ys[ri]
        const w = right(ci, cell.colSpan) - x
        const h = ys[Math.min(rows.length, ri + Math.max(1, cell.rowSpan))] - y
        if (cell.fill) fills.push(...(await this.fill(cell.fill, rectPath(x, y, w, h), { x, y, w, h })))
        const items = laid.get(cell)
        // (cells are anchored at the top in the viewer)
        if (items && cell.text) texts.push({ t: 'group', transform: translate(x + cell.text.ins[0], y + cell.text.ins[1]), items })
        edge(cell.bt, x, y, x + w, y)
        edge(cell.bb, x, y + h, x + w, y + h)
        edge(cell.bl, x, y, x, y + h)
        edge(cell.br, x + w, y, x + w, y + h)
      }
    }
    return [{ t: 'group', transform: boxMatrix(el.box), items: [...fills, ...texts, ...borders] }]
  }

  private missed = new Set<string>()

  private missing(font: string) {
    const name = font.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
    if (this.missed.has(name)) return
    this.missed.add(name)
    this.warn(`No font file for ${name}: its text is set in Helvetica`)
  }

  private para(p: TextBody['paras'][number]): ParaSpec {
    const font = this.opts.defaultFont ?? '"Calibri", Carlito, sans-serif'
    const style = (r: { sz: number; b?: boolean; i?: boolean; u?: boolean; strike?: boolean; color?: string; font?: string; baseline?: number; caps?: boolean; href?: string; hl?: string; jump?: number }): RunStyle => ({
      font: r.font ?? font,
      size: r.sz * PT,
      ...(r.b ? { bold: true } : {}),
      ...(r.i ? { italic: true } : {}),
      color: parseColor(r.color) ?? BLACK,
      ...(r.u ? { underline: true } : {}),
      ...(r.strike ? { strike: true } : {}),
      ...(r.baseline ? { baseline: r.baseline } : {}),
      ...(r.caps ? { caps: true } : {}),
      ...(openHref(r.href) ? { href: openHref(r.href)! } : {}),
      ...(r.jump !== undefined ? { dest: { page: r.jump } } : {}),
      ...(parseColor(r.hl) ? { highlight: parseColor(r.hl)! } : {}),
    })
    return {
      runs: p.runs.map((r) => ({ text: r.br ? '' : r.text, style: style(r), ...(r.br ? { br: true } : {}) })),
      align: p.algn,
      marL: p.marL,
      indent: p.indent,
      ...(p.lnPx ? { linePx: p.lnPx } : { lineMult: (p.lnPct ?? 1) * 1.2 }),
      before: p.spcBef,
      after: p.spcAft,
      ...(p.bullet ? { bullet: { text: p.bullet.text, style: { font: p.bullet.font ?? p.runs[0]?.font ?? font, size: p.bullet.sz * PT, color: parseColor(p.bullet.color) ?? parseColor(p.runs[0]?.color) ?? BLACK } } } : {}),
      emptySize: p.endSz * PT,
    }
  }

  /**
   * A shape's text in its box (box-local px): insets, columns, vertical anchor, vertical text turned, text that shrinks
   * to fit (`normAutofit`). `needed`: the box height the text takes (its insets too), for a shape that grows to it.
   */
  private async text(t: TextBody, w: number, h: number): Promise<{ items: DrawItem[]; needed: number; vertical: boolean }> {
    if (t.empty) return { items: [], needed: 0, vertical: false }
    const [l, top, r, b] = t.ins
    const vertical = t.vert === 'vert' || t.vert === 'eaVert' || t.vert === 'vert270' || t.vert === 'mongolianVert' || t.vert === 'wordArtVertRtl'
    // vertical text is laid out across the box's height, then turned
    const bw = vertical ? h : w
    const bh = vertical ? w : h
    const room = bh - top - b
    const cols = t.cols && t.cols.n > 1 ? t.cols : undefined
    const colW = cols ? Math.max(0, (bw - l - r - (cols.n - 1) * cols.spc) / cols.n) : Math.max(0, bw - l - r)
    const lay = (scale: number, reduce: number) => layoutParagraphs(this.opts.fonts, t.paras.map((p) => scaled(this.para(p), scale, reduce)), colW, { wrap: t.wrap, onMissing: (f) => this.missing(f) })
    const flow = (out: LaidOut) => (cols ? columns(out, cols.n, colW + cols.spc, room) : { items: out.items, height: out.height })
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
        let best: { out: LaidOut; laid: { items: DrawItem[]; height: number } } | null = null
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
    const dy = t.anchor === 'ctr' ? (room - laid.height) / 2 : t.anchor === 'b' ? room - laid.height : 0
    let m: Matrix = translate(l, top + dy)
    if (vertical) m = multiply(m, t.vert === 'vert270' ? [0, -1, 1, 0, 0, h] : [0, 1, -1, 0, w, 0])
    return { items: [{ t: 'group', transform: m, items: laid.items }], needed: laid.height + top + b, vertical }
  }
}

/** box-local px to slide px: the box's place, turned about its centre */
function boxMatrix(b: Box): Matrix {
  let m: Matrix = IDENTITY
  if (b.rot) m = rotate(b.rot, b.w / 2, b.h / 2)
  return multiply(m, translate(b.x, b.y))
}

/** `linear-gradient(Adeg, c p%, …)` / `radial-gradient(circle, …)` as the engine writes them, over `box` as CSS spans them */
export function gradient(css: string, box: { x: number; y: number; w: number; h: number }): Paint | null {
  const stops: { at: number; color: Rgba }[] = []
  const re = /(#[0-9a-f]{3,8}|rgba?\([^)]*\))\s*(-?[\d.]+)?%?/gi
  const body = css.replace(/^[a-z-]+\(\s*(?:-?[\d.]+deg|circle)\s*,/i, '')
  for (let m = re.exec(body); m; m = re.exec(body)) {
    const color = parseColor(m[1])
    if (color) stops.push({ at: m[2] !== undefined ? Number(m[2]) / 100 : NaN, color })
  }
  if (!stops.length) return null
  // stops without a place are spread between their neighbours, as CSS spreads them
  stops.forEach((s, i) => {
    if (Number.isNaN(s.at)) s.at = stops.length === 1 ? 0 : i / (stops.length - 1)
  })
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  if (/^radial/i.test(css)) {
    const r = Math.hypot(box.w, box.h) / 2
    return { t: 'radial', cx, cy, r, fx: cx, fy: cy, stops }
  }
  const deg = Number(/(-?[\d.]+)deg/.exec(css)?.[1] ?? 180)
  const a = (deg * Math.PI) / 180
  // CSS: 0deg points up, 90deg right; the line is as long as the box is across in that direction
  const dx = Math.sin(a)
  const dy = -Math.cos(a)
  const half = (Math.abs(box.w * dx) + Math.abs(box.h * dy)) / 2
  return { t: 'linear', x0: cx - dx * half, y0: cy - dy * half, x1: cx + dx * half, y1: cy + dy * half, stops }
}

/** a line's dash pattern as the model writes it ("4 3", px) */
const dashOf = (s: string | undefined) => (s ? s.split(/[\s,]+/).map(Number).filter((v) => Number.isFinite(v) && v >= 0) : undefined)

/** a shape's outline, with its line ends: the line stops short of a head that ends in a point, as PowerPoint's does */
function strokeItems(d: Seg[], s: Stroke): DrawItem[] {
  const c = parseColor(s.c)
  if (!c) return []
  const stroke: StrokeStyle = { paint: { t: 'color', color: c }, width: s.w, join: 'round' }
  const dash = dashOf(s.dash)
  if (dash?.length && dash.some((v) => v > 0)) stroke.dash = dash
  const ends: DrawItem[] = []
  let line = d
  const pts = d.filter((x): x is Exclude<Seg, { k: 'Z' }> => x.k !== 'Z')
  // (a closed outline has no ends)
  if (pts.length >= 2 && !d.some((x) => x.k === 'Z') && (s.head || s.tail)) {
    line = d.map((x) => ({ ...x }))
    const segs = line.filter((x): x is Exclude<Seg, { k: 'Z' }> => x.k !== 'Z')
    const end = (kind: string, wSize: EndSize | undefined, lSize: EndSize | undefined, at: Exclude<Seg, { k: 'Z' }>, from: { x: number; y: number }, back: (dx: number, dy: number) => void) => {
      const len = Math.hypot(at.x - from.x, at.y - from.y)
      if (!len) return
      const ux = (at.x - from.x) / len
      const uy = (at.y - from.y) / len
      const shape = lineEnd(kind, at.x, at.y, ux, uy, s.w, wSize, lSize)
      if (!shape) return
      if (shape.open) ends.push({ t: 'path', d: shape.d, stroke: { paint: { t: 'color', color: c }, width: s.w, join: 'miter', cap: 'butt' } })
      else ends.push({ t: 'path', d: shape.d, fill: { t: 'color', color: c } })
      // the line ends under the head, not past its point (no further than half the segment)
      const cut = Math.min(shape.inset, len / 2)
      if (cut > 0) back(-ux * cut, -uy * cut)
    }
    const last = segs[segs.length - 1]
    const before = last.k === 'C' ? { x: last.x2, y: last.y2 } : segs[segs.length - 2]
    const first = segs[0]
    const second = segs[1].k === 'C' ? { x: segs[1].x1, y: segs[1].y1 } : segs[1]
    if (s.tail)
      end(s.tail, s.tailW, s.tailLen, last, before, (dx, dy) => {
        last.x += dx
        last.y += dy
        if (last.k === 'C') (last.x2 += dx), (last.y2 += dy)
      })
    if (s.head)
      end(s.head, s.headW, s.headLen, first, second, (dx, dy) => {
        first.x += dx
        first.y += dy
        const nx = segs[1]
        if (nx.k === 'C') (nx.x1 += dx), (nx.y1 += dy)
      })
  }
  return [{ t: 'path', d: line, stroke }, ...ends]
}

const END_SIZE: Record<EndSize, number> = { sm: 2, med: 3, lg: 5 }

/**
 * A line end at (x, y) pointing along (ux, uy), sized as PowerPoint sizes them (2, 3 or 5 times the line's width, a
 * width under 2 pt counted as 2 pt): its outline, whether it is stroked (an open arrow), and how far the line stops
 * short of its end under it
 */
export function lineEnd(kind: string, x: number, y: number, ux: number, uy: number, lineW: number, w?: EndSize, len?: EndSize): { d: Seg[]; open?: boolean; inset: number } | null {
  const base = Math.max(lineW, 8 / 3)
  const hw = (base * END_SIZE[w ?? 'med']) / 2
  const l = base * END_SIZE[len ?? 'med']
  // along the line (a) and across it (b) from the end
  const p = (a: number, b: number) => ({ x: x + ux * a - uy * b, y: y + uy * a + ux * b })
  const poly = (...q: { x: number; y: number }[]): Seg[] => [{ k: 'M', ...q[0] }, ...q.slice(1).map((v) => ({ k: 'L' as const, ...v })), { k: 'Z' }]
  switch (kind) {
    case 'triangle':
      return { d: poly(p(0, 0), p(-l, hw), p(-l, -hw)), inset: l * 0.9 }
    case 'stealth':
      return { d: poly(p(0, 0), p(-l, hw), p(-l * 0.6, 0), p(-l, -hw)), inset: l * 0.55 }
    case 'diamond':
      return { d: poly(p(l / 2, 0), p(0, hw), p(-l / 2, 0), p(0, -hw)), inset: 0 }
    case 'oval': {
      // an ellipse about the end, turned along the line
      const k = 0.5523
      const a = l / 2
      const pt = [p(a, 0), p(a, k * hw), p(k * a, hw), p(0, hw), p(-k * a, hw), p(-a, k * hw), p(-a, 0), p(-a, -k * hw), p(-k * a, -hw), p(0, -hw), p(k * a, -hw), p(a, -k * hw)]
      const d: Seg[] = [{ k: 'M', ...pt[0] }]
      for (let i = 0; i < 4; i++) {
        const [c1, c2, e] = [pt[i * 3 + 1], pt[i * 3 + 2], pt[(i * 3 + 3) % 12]]
        d.push({ k: 'C', x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: e.x, y: e.y })
      }
      d.push({ k: 'Z' })
      return { d, inset: 0 }
    }
    case 'arrow':
      return { d: [{ k: 'M', ...p(-l, hw) }, { k: 'L', ...p(0, 0) }, { k: 'L', ...p(-l, -hw) }], open: true, inset: lineW / 2 }
    default:
      return null
  }
}

/** the paragraph's text `scale` times as large, its lines `reduce` closer (text shrunk to fit its shape) */
function scaled(p: ParaSpec, k: number, reduce: number): ParaSpec {
  if (k === 1 && !reduce) return p
  const run = (st: RunStyle): RunStyle => ({ ...st, size: st.size * k })
  return {
    ...p,
    runs: p.runs.map((r) => ({ ...r, style: run(r.style) })),
    ...(p.bullet ? { bullet: { ...p.bullet, style: run(p.bullet.style) } } : {}),
    ...(p.linePx !== undefined ? { linePx: p.linePx * k * (1 - reduce) } : { lineMult: (p.lineMult ?? 1.2) * (1 - reduce) }),
    before: p.before * k,
    after: p.after * k,
    emptySize: p.emptySize * k,
  }
}

/**
 * Lines flowed into `n` columns `step` px apart, each `room` px high (the last takes what is left): a line goes to the
 * next column when it would end below the column, unless it is the column's first
 */
function columns(out: LaidOut, n: number, step: number, room: number): { items: DrawItem[]; height: number } {
  const lines = out.lines ?? []
  if (!lines.length) return { items: out.items, height: out.height }
  const items: DrawItem[] = []
  let col = 0
  // (the first column from the text's top: the first paragraph's space before stays)
  let colTop = 0
  let height = 0
  for (let i = 0; i < lines.length; i++) {
    const ln = lines[i]
    if (col < n - 1 && i > 0 && ln.bottom - colTop > room + 0.5 && lines[i - 1].top >= colTop) {
      col++
      colTop = ln.top
    }
    const dx = col * step
    const dy = -colTop
    const part = out.items.slice(ln.start, ln.end)
    if (part.length) items.push({ t: 'group', transform: translate(dx, dy), items: part })
    height = Math.max(height, ln.bottom - colTop)
  }
  // (the last paragraph's space after is the last column's)
  height = Math.max(height, out.height - colTop)
  return { items, height }
}

/** whether (u, v), 0-1 across and down a w × h box, is inside its rounding of radius r */
function inRoundRect(w: number, h: number, r: number): (u: number, v: number) => boolean {
  return (u, v) => {
    const x = u * w
    const y = v * h
    const dx = Math.max(0, r - x, x - (w - r))
    const dy = Math.max(0, r - y, y - (h - r))
    return dx * dx + dy * dy <= r * r
  }
}

/** where a shadow is scaled about, as fractions of the box */
const ALIGN: Record<string, [number, number]> = dict({ tl: [0, 0], t: [0.5, 0], tr: [1, 0], l: [0, 0.5], ctr: [0.5, 0.5], r: [1, 0.5], bl: [0, 1], b: [0.5, 1], br: [1, 1] })

/** tiles of a tiled picture past which it is stretched */
const MAX_TILES = 4096
/** the same for all the tiled pictures of a slide together, and of all the slides of one export (`SlideShare`) */
const MAX_TILES_PAGE = 4 * MAX_TILES
const MAX_TILES_ALL = 64 * MAX_TILES

/**
 * An outer shadow behind `items` (box-local): their shape in the shadow's color, moved and scaled as the file says,
 * its blur drawn as rings that fade outwards (a PDF has no blur), the whole made as transparent as the color
 */
function shadowItem(sh: Shadow, items: DrawItem[], box: Box): DrawItem | null {
  const c = parseColor(sh.c)
  if (!c || c.a <= 0 || !items.length) return null
  const solid: Rgba = { ...c, a: 1 }
  const shape = silhouette(items, solid)
  if (!shape.length) return null
  const out: DrawItem[] = []
  if (sh.blur > 0.5) {
    const steps = Math.max(2, Math.min(8, Math.round(sh.blur / 2)))
    // the k-th ring from the outside makes k / (steps + 1) of the color where the rings lie over one another
    let prev = 0
    for (let k = 1; k <= steps; k++) {
      const want = k / (steps + 1)
      const a = 1 - (1 - want) / (1 - prev)
      prev = want
      const spread = (sh.blur / 2) * (1 - (k - 1) / steps)
      out.push(...rings(shape, { ...solid, a }, spread))
    }
  }
  out.push(...shape)
  return { t: 'group', transform: shadowMatrix(sh, box), ...(c.a < 1 ? { opacity: c.a } : {}), items: out }
}

/** where a shadow is drawn, in its box's space: scaled about the point `algn` names, then moved */
function shadowMatrix(sh: Shadow, box: Box): Matrix {
  const [ax, ay] = ALIGN[sh.algn ?? 'b'] ?? [0.5, 1]
  const px = ax * box.w
  const py = ay * box.h
  let m: Matrix = IDENTITY
  if ((sh.sx ?? 1) !== 1 || (sh.sy ?? 1) !== 1) m = multiply(multiply(translate(-px, -py), scale(sh.sx ?? 1, sh.sy ?? 1)), translate(px, py))
  return multiply(m, translate(sh.dx, sh.dy))
}

/** how opaque a paint is: a gradient as its most opaque stop */
const alphaOf = (p: Paint) => (p.t === 'color' ? p.color.a : Math.max(0, ...p.stops.map((s) => s.color.a)))

/**
 * what `items` cover, in one color, each part as transparent as it is (one that cannot be seen casts nothing):
 * pictures as their boxes, links left out
 */
function silhouette(items: DrawItem[], c: Rgba): DrawItem[] {
  const out: DrawItem[] = []
  const as = (a: number) => ({ t: 'color' as const, color: { ...c, a: c.a * a } })
  for (const it of items) {
    if (it.t === 'path') {
      const fill = it.fill && alphaOf(it.fill) > 0 ? as(alphaOf(it.fill)) : undefined
      const stroke = it.stroke && it.stroke.width > 0 && alphaOf(it.stroke.paint) > 0 ? { ...it.stroke, paint: as(alphaOf(it.stroke.paint)) } : undefined
      if (fill || stroke) out.push({ t: 'path', d: it.d, ...(fill ? { fill } : {}), ...(it.rule ? { rule: it.rule } : {}), ...(stroke ? { stroke } : {}) })
    } else if (it.t === 'text') {
      if (it.fill.a > 0) out.push({ ...it, fill: { ...c, a: c.a * it.fill.a } })
    } else if (it.t === 'image') out.push({ t: 'path', d: rectPath(it.x, it.y, it.w, it.h), fill: as(it.opacity ?? 1) })
    else if (it.t === 'group') {
      const inner = silhouette(it.items, c)
      if (!inner.length) continue
      // what a clip shows (a picture fill) casts its clip's shape: a path, which the blur's rings can grow past
      if (it.clip) out.push({ t: 'group', ...(it.transform ? { transform: it.transform } : {}), items: [{ t: 'path', d: it.clip, fill: { t: 'color', color: c }, ...(it.clipRule ? { rule: it.clipRule } : {}) }] })
      else out.push({ ...it, opacity: undefined, items: inner })
    }
  }
  return out
}

/** the paths of a silhouette grown by `spread` px all round (a stroke as wide on both sides), in `c` */
function rings(items: DrawItem[], c: Rgba, spread: number): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'path') {
      // (as transparent as the part of the silhouette it grows)
      const k = { ...c, a: c.a * Math.max(it.fill ? alphaOf(it.fill) : 0, it.stroke ? alphaOf(it.stroke.paint) : 0) }
      out.push({ t: 'path', d: it.d, ...(it.fill ? { fill: { t: 'color', color: k } } : {}), ...(it.rule ? { rule: it.rule } : {}), stroke: { paint: { t: 'color', color: k }, width: (it.stroke?.width ?? 0) + 2 * spread, join: 'round', cap: 'round', ...(it.stroke?.dash && !it.fill ? { dash: it.stroke.dash } : {}) } })
    }
    else if (it.t === 'group') {
      const inner = rings(it.items, c, spread)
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

/** a picture's size in pixels from its header: JPEG, PNG, GIF */
function pixelSize(b: Uint8Array): [number, number] | null {
  const kind = sniffImage(b)
  if (kind === 'png' && b.length >= 24) return [((b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19]) >>> 0, ((b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23]) >>> 0]
  if (kind === 'gif' && b.length >= 10) return [b[6] | (b[7] << 8), b[8] | (b[9] << 8)]
  if (kind === 'jpeg') {
    const info = jpegInfo(b)
    return info ? [info.w, info.h] : null
  }
  return null
}

/** `a` with `k` (0-1) of `b` */
const mix = (a: Rgba, b: Rgba, k: number): Rgba => ({ r: Math.round(a.r + (b.r - a.r) * k), g: Math.round(a.g + (b.g - a.g) * k), b: Math.round(a.b + (b.b - a.b) * k), a: a.a + (b.a - a.a) * k })

/** how much of an 8 × 8 cell each preset pattern covers in its foreground color */
const PATTERN_COVER: Record<string, number> = dict({
  pct5: 0.05, pct10: 0.1, pct20: 0.2, pct25: 0.25, pct30: 0.3, pct40: 0.4, pct50: 0.5, pct60: 0.6, pct70: 0.7, pct75: 0.75, pct80: 0.8, pct90: 0.9,
  horz: 0.25, vert: 0.25, ltHorz: 0.125, ltVert: 0.125, dkHorz: 0.5, dkVert: 0.5, narHorz: 0.25, narVert: 0.25, dashHorz: 0.125, dashVert: 0.125,
  cross: 0.4375, dnDiag: 0.25, upDiag: 0.25, ltDnDiag: 0.125, ltUpDiag: 0.125, dkDnDiag: 0.5, dkUpDiag: 0.5, wdDnDiag: 0.375, wdUpDiag: 0.375,
  dashDnDiag: 0.125, dashUpDiag: 0.125, diagCross: 0.4375, smCheck: 0.5, lgCheck: 0.5, smGrid: 0.4375, lgGrid: 0.234, dotGrid: 0.125,
  smConfetti: 0.125, lgConfetti: 0.3, horzBrick: 0.3, diagBrick: 0.25, solidDmnd: 0.5, openDmnd: 0.3, dotDmnd: 0.125, plaid: 0.5, sphere: 0.5,
  weave: 0.4, divot: 0.2, shingle: 0.3, wave: 0.25, trellis: 0.5, zigZag: 0.3,
})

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
