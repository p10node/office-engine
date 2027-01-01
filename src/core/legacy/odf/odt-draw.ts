/**
 * OpenDocument drawing objects in text → DrawingML in WordprocessingML: pictures (draw:frame / draw:image, also the
 * replacement images of embedded objects), text frames (draw:text-box) and simple shapes with text, inline (anchored
 * as a character) or floating (anchored to a paragraph, character or the page).
 */
import { FIT_LEAST, svgBlipExt } from '../../ooxml'
import { escAttr } from '../../raw'
import type { Part } from '../../ooxml'
import { boxColumns, child, children, isEl, type ONode, textContent, toHex, toPt, turned } from './common'
import { customGeom, ellipseGeom, polyGeom, RECT, rectGeom, regularGeom, type Geom } from './odp-geom'
import { naturalSize } from './odp-media'
import { angleDeg, fillImageOf, fillOf, lineXml, solid, type OdpStyles } from './odp-style'
import { border, borders, emu } from './odt-props'
import { dict } from '../../dict'
import { pictureLook } from './picture'
import { transformedBox } from './transform'

// ---------------------------------------------------------------- media

/** the image format of some bytes (undefined: not one Word or a browser shows, e.g. StarView metafiles) */
export function sniffImage(b: Uint8Array): string | undefined {
  if (b.length < 8) return undefined
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png'
  if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'jpeg'
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif'
  if (b[0] === 0x42 && b[1] === 0x4d) return 'bmp'
  if (b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 && b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) return 'webp'
  if ((b[0] === 0x49 && b[1] === 0x49 && b[2] === 0x2a && b[3] === 0) || (b[0] === 0x4d && b[1] === 0x4d && b[2] === 0 && b[3] === 0x2a)) return 'tiff'
  if (b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a) return 'wmf'
  if ((b[0] === 1 || b[0] === 2) && b[1] === 0 && b[2] === 9 && b[3] === 0) return 'wmf'
  if (b[0] === 1 && b[1] === 0 && b[2] === 0 && b[3] === 0 && b[40] === 0x20 && b[41] === 0x45 && b[42] === 0x4d && b[43] === 0x46) return 'emf'
  const head = new TextDecoder().decode(b.subarray(0, 1024)).replace(/^﻿/, '').trimStart()
  if (head.startsWith('<svg') || (head.startsWith('<?xml') && head.includes('<svg')) || (head.startsWith('<!') && head.includes('<svg'))) return 'svg'
  return undefined
}

const RASTER = new Set(['png', 'jpeg', 'gif', 'bmp', 'webp'])

/** pixel size of PNG, JPEG and GIF images (for frames without a size) */
function pixelSize(b: Uint8Array, ext: string): { w: number; h: number } | undefined {
  const u16 = (o: number) => (b[o] << 8) | b[o + 1]
  if (ext === 'png' && b.length > 24) return { w: (u16(16) << 16) | u16(18), h: (u16(20) << 16) | u16(22) }
  if (ext === 'gif' && b.length > 10) return { w: b[6] | (b[7] << 8), h: b[8] | (b[9] << 8) }
  if (ext === 'jpeg') {
    for (let o = 2, n = 0; o + 9 < b.length && n < 1000; n++) {
      if (b[o] !== 0xff) return undefined
      const m = b[o + 1]
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { w: u16(o + 7), h: u16(o + 5) }
      o += 2 + u16(o + 2)
    }
  }
  return undefined
}

/** Images put into word/media: one file per source image. */
export class OdtMedia {
  /** package path → bytes */
  readonly files = new Map<string, Uint8Array>()
  private names = new Map<Uint8Array, string>()

  /** name (in word/media) of an image, undefined for formats nobody shows */
  add(bytes: Uint8Array): { name: string; ext: string } | undefined {
    const ext = sniffImage(bytes)
    if (!ext) return undefined
    let name = this.names.get(bytes)
    if (!name) {
      name = `image${this.names.size + 1}.${ext === 'jpeg' ? 'jpeg' : ext}`
      this.names.set(bytes, name)
      this.files.set(`word/media/${name}`, bytes)
    }
    return { name, ext }
  }
}

// ---------------------------------------------------------------- drawings

/** what the drawing converter needs from the document converter */
export interface DrawHost {
  /** the part relationships are added to (document, header, footnotes…) */
  readonly part: Part
  readonly media: OdtMedia
  /** bytes of a draw:image or draw:fill-image (loaded before the conversion) */
  imageBytes(el: ONode): Uint8Array | undefined
  /** the gradients, hatches, fill pictures and dashes that graphic styles name */
  readonly graphics: OdpStyles
  /** the graphic-properties of a graphic style, with what it inherits */
  graphicProps(name: string | undefined): Record<string, string>
  /** the columns the text of a graphic style is in */
  graphicColumns(name: string | undefined): ONode | undefined
  /** WordprocessingML blocks of a text box's content, `width` points wide */
  boxBlocks(nodes: (ONode | string)[], width: number): string
  /** width of the text column, points */
  readonly columnWidth: number
  /** the target of a link (relationship id or bookmark) */
  link(href: string): { rid?: string; anchor?: string }
  /** the equation a frame's formula object is (or its text); undefined for a frame that is no formula */
  formula(frame: ONode, rPr: string): string | undefined
  /** what a frame that holds an object rather than a picture or text is called: Chart, Object, Media */
  objectLabel(frame: ONode): string | undefined
  /** an object's content is not in the converted file */
  lost(): void
}

/** a frame on the page: its size, offsets (none: aligned by the style), turn and mirroring */
interface Placed {
  w: number
  h: number
  x?: number
  y?: number
  /** clockwise, degrees */
  rot: number
  flipH?: boolean
  flipV: boolean
}

function place(el: ONode, w: number, h: number): Placed {
  const t = transformedBox(el, w, h)
  if (!t) return { w, h, x: toPt(el.attrs['svg:x']), y: toPt(el.attrs['svg:y']), rot: 0, flipV: false }
  return { w: Math.min(Math.abs(t.w), 22 * 72), h: Math.min(Math.abs(t.h), 22 * 72), x: t.x, y: t.y, rot: t.rot, flipV: t.flipV }
}

/** the attributes of a:xfrm that turn and mirror */
function turn(p: Placed): string {
  const rot = Math.round(p.rot * 60000) % 21600000
  return (rot ? ` rot="${rot}"` : '') + (p.flipH ? ' flipH="1"' : '') + (p.flipV ? ' flipV="1"' : '')
}

/** an offset in EMU, within what wp:posOffset holds */
const offset = (pt: number) => Math.max(-2147483647, Math.min(2147483647, emu(pt)))

const SHAPES = new Set(['draw:custom-shape', 'draw:rect', 'draw:ellipse', 'draw:circle', 'draw:polygon', 'draw:regular-polygon'])

const H_REL: Record<string, string> = dict({
  page: 'page',
  'page-content': 'margin',
  'page-start-margin': 'leftMargin',
  'page-end-margin': 'rightMargin',
  'paragraph-start-margin': 'leftMargin',
  'paragraph-end-margin': 'rightMargin',
  char: 'character',
})

const V_REL: Record<string, string> = dict({
  page: 'page',
  'page-content': 'margin',
  char: 'line',
  line: 'line',
  baseline: 'line',
  text: 'line',
})

const SIDES = ['left', 'top', 'right', 'bottom'] as const
/** the room a text box of a Word document leaves at its edges when it says nothing, in points */
const INSET = [7.2, 3.6, 7.2, 3.6]

const isFontwork = (eg: ONode | undefined) => eg?.attrs['draw:text-path'] === 'true' || !!eg?.attrs['draw:type']?.startsWith('fontwork-')

const A_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'

const NO_LINE = '<a:ln><a:noFill/></a:ln>'

/** Converts drawing objects to w:drawing runs. */
export class OdtDraw {
  private id = 0
  /** text boxes being converted (Word has no text boxes in text boxes) */
  private boxDepth = 0
  /** the attribute of the runs of the object converted next (a file that is written back: the element they come from) */
  mark = ''
  /** the elements that became the runs of the object converted last, one each (kept with `mark` only) */
  leaves: ONode[] = []
  /** the anchored group being converted: its shapes stand where it is anchored */
  private group?: ONode

  constructor(private host: DrawHost) {}

  get inBox(): boolean {
    return this.boxDepth > 0
  }

  /** the run(s) of a drawing object in a paragraph; `rPr` is the run's properties, `href` a link around it */
  object(el: ONode, rPr: string, href?: string): string {
    if (this.mark && !this.boxDepth) this.leaves = []
    return this.convert(el, rPr, href)
  }

  private convert(el: ONode, rPr: string, href?: string): string {
    switch (el.name) {
      case 'draw:a': {
        const link = el.attrs['xlink:href']
        return children(el).map((c) => this.convert(c, rPr, link ?? href)).join('')
      }
      case 'draw:g': {
        // (a group inside another, anchored as that one is)
        const outer = this.group
        const anchor = el.attrs['text:anchor-type']
        if (!outer && anchor && anchor !== 'as-char') this.group = el
        try {
          return children(el).map((c) => this.convert(c, rPr, href)).join('')
        } finally {
          this.group = outer
        }
      }
      default: {
        const x = el.name === 'draw:frame' ? this.frame(el, rPr, href) : SHAPES.has(el.name) ? this.shape(el, rPr) : ''
        if (x && this.mark && !this.boxDepth) this.leaves.push(el)
        return x
      }
    }
  }

  private size(el: ONode, inner?: ONode): { w: number; h: number } {
    const a = el.attrs
    const cw = this.host.columnWidth
    const rel = (v: string | undefined) => {
      const m = /^([\d.]+)%$/.exec(v ?? '')
      return m ? (cw * Number(m[1])) / 100 : undefined
    }
    // a width that grows with the content (only a minimum given): as wide as the column
    const min = toPt(a['fo:min-width']) ?? toPt(inner?.attrs['fo:min-width'])
    const w = toPt(a['svg:width']) ?? rel(a['style:rel-width']) ?? (min !== undefined ? Math.max(min, inner ? cw : min) : 0)
    const h = toPt(a['svg:height']) ?? toPt(a['fo:min-height']) ?? toPt(inner?.attrs['fo:min-height']) ?? 0
    return { w: Math.max(0, Math.min(w, 22 * 72)), h: Math.max(0, Math.min(h, 22 * 72)) }
  }

  private frame(fr: ONode, rPr: string, href?: string): string {
    const box = child(fr, 'draw:text-box')
    if (box) return this.textBox(fr, box, rPr)
    const formula = this.host.formula(fr, rPr)
    if (formula !== undefined) return formula
    // the picture: the frame's images (several: an SVG with a PNG fallback), else an object's replacement image
    const images = children(fr, 'draw:image')
    let pick: { bytes: Uint8Array; name: string; ext: string } | undefined
    let svg: { name: string } | undefined
    for (const im of images) {
      const bytes = this.host.imageBytes(im)
      const m = bytes && this.host.media.add(bytes)
      if (!m || !bytes) continue
      if (m.ext === 'svg') svg ??= m
      if (!pick || (pick.ext === 'svg' && m.ext !== 'svg') || (!RASTER.has(pick.ext) && RASTER.has(m.ext))) pick = { bytes, ...m }
    }
    const object = !!(child(fr, 'draw:object') ?? child(fr, 'draw:object-ole'))
    // (a chart or other object is not converted: its picture stands for it, else a box with its name)
    if (object) this.host.lost()
    if (!pick) {
      const label = this.host.objectLabel(fr)
      return label ? this.objectBox(fr, label, rPr) : ''
    }
    let { w, h } = this.size(fr)
    if (!w || !h) {
      const px = pixelSize(pick.bytes, pick.ext)
      if (px && px.w > 0 && px.h > 0) {
        if (!w && !h) [w, h] = [px.w * 0.75, px.h * 0.75]
        else if (!w) w = (h * px.w) / px.h
        else h = (w * px.h) / px.w
      }
      w ||= 72
      h ||= 72
    }
    const g = this.host.graphicProps(fr.attrs['draw:style-name'])
    const look = pictureLook(g, g['draw:image-opacity'])
    const spot = place(fr, w, h)
    const at = { ...spot, flipH: look.flipH, flipV: spot.flipV !== look.flipV }
    const part = this.host.part
    const rid = part.rel('image', 'media/' + pick.name)
    const svgExt =
      svg && svg.name !== pick.name
        ? svgBlipExt(part.rel('image', 'media/' + svg.name))
        : ''
    const n = ++this.id
    const title = textContent(child(fr, 'svg:title') ?? '').trim()
    const desc = textContent(child(fr, 'svg:desc') ?? '').trim() || title
    const graphic =
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
      `<pic:nvPicPr><pic:cNvPr id="${n}" name="Image ${n}"${desc ? ` descr="${escAttr(desc)}"` : ''}/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rid}">${look.effects}${svgExt}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm${turn(at)}><a:off x="0" y="0"/><a:ext cx="${emu(at.w)}" cy="${emu(at.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${this.border(g) ?? ''}</pic:spPr>` +
      '</pic:pic></a:graphicData></a:graphic>'
    const name = fr.attrs['draw:name'] || `Image ${n}`
    return this.drawing(fr, g, { at, n, name, descr: desc, graphic, href })
  }

  /** a box with a label, where a chart or an embedded object was */
  private objectBox(fr: ONode, label: string, rPr: string): string {
    const size = this.size(fr)
    const at = place(fr, size.w || 216, size.h || 144)
    if (this.boxDepth > 0) return `<w:r>${rPr}<w:t>${label}</w:t></w:r>`
    const n = ++this.id
    // (the label fits small frames; w:sz is in half points)
    const sz = Math.round(Math.max(4, Math.min(14, at.h * 0.4, at.w / (label.length * 0.7))) * 2)
    const text = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="6B7280"/><w:sz w:val="${sz}"/></w:rPr><w:t>${label}</w:t></w:r></w:p>`
    const line = '<a:ln w="9525"><a:solidFill><a:srgbClr val="9CA3AF"/></a:solidFill><a:prstDash val="dash"/></a:ln>'
    const graphic = this.wsp(at, RECT, '<a:solidFill><a:srgbClr val="F3F4F6"/></a:solidFill>', line, text, 'lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"', false)
    const descr = textContent(child(fr, 'svg:desc') ?? child(fr, 'svg:title') ?? '').trim()
    return this.drawing(fr, this.host.graphicProps(fr.attrs['draw:style-name']), { at, n, name: fr.attrs['draw:name'] || `${label} ${n}`, descr, graphic })
  }

  /**
   * a:ln of the border of a frame (undefined: none said). A frame has the border of its own properties: `draw:stroke` is
   * the line of drawn shapes, which the default style of Word's files says for every graphic.
   */
  private border(g: Record<string, string>): string | undefined {
    const b = border(g['fo:border'] ?? g['fo:border-top'])
    if (b && b.val !== 'nil') return `<a:ln w="${emu(b.sz / 8)}"><a:solidFill><a:srgbClr val="${b.color}"/></a:solidFill></a:ln>`
    return b && NO_LINE
  }

  /** a:ln of a shape: its own line, else its border (undefined: none said) */
  private line(g: Record<string, string>): string | undefined {
    const stroke = g['draw:stroke']
    if (stroke === 'solid' || stroke === 'dash') return lineXml(g, this.host.graphics, 'solid')
    return this.border(g) ?? (stroke === 'none' ? NO_LINE : undefined)
  }

  /** the fill of a text box of `w` × `h` points: like its border, that of its own properties before that of drawn shapes */
  private background(g: Record<string, string>, w: number, h: number): string | undefined {
    const bg = g['fo:background-color']
    if (bg === undefined || ['gradient', 'hatch', 'bitmap'].includes(g['draw:fill'])) return this.fill(g, w, h)
    return this.fill({ 'fo:background-color': bg }, w, h)
  }

  /** the fill of a frame or shape of `w` × `h` points (undefined: none said) */
  private fill(g: Record<string, string>, w: number, h: number): string | undefined {
    const kind = g['draw:fill']
    const color = toHex(g['draw:fill-color'])
    if (kind === 'none') return '<a:noFill/>'
    if (kind === 'solid' && color) return fillOf(g, this.host.graphics, 'solid')
    if (kind === 'gradient' || kind === 'bitmap' || (kind === 'hatch' && this.host.graphics.hatches.has(g['draw:fill-hatch-name'] ?? ''))) {
      const x = fillOf(g, this.host.graphics, 'solid', [w, h], this.fillImage(g))
      if (x) return x
    }
    const bg = g['fo:background-color']
    if (bg === 'transparent') return '<a:noFill/>'
    const c = toHex(bg) ?? (kind === undefined || kind === 'solid' ? undefined : color)
    return c && solid(c)
  }

  /** the picture of a picture fill, in the current part */
  private fillImage(g: Record<string, string>) {
    const el = fillImageOf(g, this.host.graphics)
    const bytes = el && this.host.imageBytes(el)
    const file = bytes && this.host.media.add(bytes)
    return file && { rid: this.host.part.rel('image', 'media/' + file.name), ...naturalSize(bytes) }
  }

  private textBox(fr: ONode, box: ONode, rPr: string): string {
    if (this.boxDepth > 0) return this.flatText(box, rPr)
    const { w: w0, h: h0 } = this.size(fr, box)
    const w = w0 || this.host.columnWidth
    const h = h0 || 14
    const g = this.host.graphicProps(fr.attrs['draw:style-name'])
    const { pad } = borders(g)
    const vert = turned(g)?.vert
    // (the lines of turned text are as long as the box is high)
    const room = vert ? h - (pad.top ?? 0) - (pad.bottom ?? 0) : w - (pad.left ?? 0) - (pad.right ?? 0)
    this.boxDepth++
    let body: string
    try {
      body = this.host.boxBlocks(box.kids, Math.max(12, room))
    } finally {
      this.boxDepth--
    }
    const n = ++this.id
    const at = place(fr, w, h)
    const auto = !toPt(fr.attrs['svg:height']) || g['draw:auto-grow-height'] === 'true'
    const va = g['draw:textarea-vertical-align']
    const anchor = va === 'middle' ? 'ctr' : va === 'bottom' ? 'b' : 't'
    const ins = (s: 'left' | 'top' | 'right' | 'bottom') => emu(pad[s] ?? 0)
    const graphic = this.wsp(at, RECT, this.background(g, w, h) ?? '<a:noFill/>', this.border(g) ?? this.line(g) ?? NO_LINE, body || '<w:p/>', `lIns="${ins('left')}" tIns="${ins('top')}" rIns="${ins('right')}" bIns="${ins('bottom')}"${boxColumns(this.host.graphicColumns(fr.attrs['draw:style-name']))} anchor="${anchor}"`, auto, vert)
    return this.drawing(fr, g, { at, n, name: fr.attrs['draw:name'] || `Text Box ${n}`, graphic })
  }

  /** a text box inside a text box: its text as line-broken runs */
  private flatText(box: ONode, rPr: string): string {
    const lines: string[] = []
    const walk = (n: ONode) => {
      for (const k of children(n)) {
        if (k.name === 'text:p' || k.name === 'text:h') lines.push(textContent(k))
        else walk(k)
      }
    }
    walk(box)
    const t = lines.join('\n').trim()
    if (!t) return ''
    return t
      .split('\n')
      .map((line, k) => `<w:r>${rPr}${k ? '<w:br/>' : ''}<w:t xml:space="preserve">${escAttr(line)}</w:t></w:r>`)
      .join('')
  }

  /** the outline of a shape of `w` × `h` points */
  private geom(el: ONode, w: number, h: number): Geom {
    const rect: Geom = { xml: RECT, flipH: false, flipV: false, open: false }
    const { outlines } = this.host.graphics
    switch (el.name) {
      case 'draw:custom-shape': {
        const eg = child(el, 'draw:enhanced-geometry')
        // (the path of Fontwork is what its text runs along: the text stands in a box)
        return isFontwork(eg) ? rect : customGeom(eg, w, h, outlines)
      }
      case 'draw:rect':
        return rectGeom(el, w, h)
      case 'draw:ellipse':
      case 'draw:circle':
        return ellipseGeom(el, w, h)
      case 'draw:polygon':
        return polyGeom(el, w, h, true, outlines) ?? rect
      default:
        return regularGeom(el, w, h, outlines)
    }
  }

  private shape(el: ONode, rPr: string): string {
    const { w, h } = this.size(el)
    if (!w || !h) return ''
    const g = this.host.graphicProps(el.attrs['draw:style-name'])
    const hasText = children(el).some((k) => k.name === 'text:p' || k.name === 'text:h' || k.name === 'text:list')
    if (hasText && this.boxDepth > 0) return this.flatText(el, rPr)
    const geom = this.geom(el, w, h)
    // (a shape is filled unless its style says otherwise: LibreOffice does not write that of one it has just drawn)
    const fill = geom.open ? undefined : (this.fill(g, w, h) ?? fillOf(g, this.host.graphics, 'solid'))
    const ln = this.line(g) ?? lineXml({ 'svg:stroke-color': '#3465a4', ...g }, this.host.graphics, 'solid')
    if (!hasText && (!fill || fill === '<a:noFill/>') && ln.includes('noFill')) return ''
    const vert = turned(g)?.vert
    let body = ''
    if (hasText) {
      this.boxDepth++
      try {
        body = this.host.boxBlocks(el.kids.filter((k) => !isEl(k) || k.name.startsWith('text:') || k.name === 'table:table'), vert ? h : w)
      } finally {
        this.boxDepth--
      }
    }
    const n = ++this.id
    const va = g['draw:textarea-vertical-align']
    const anchor = va === 'middle' || !va ? 'ctr' : va === 'bottom' ? 'b' : 't'
    const p = place(el, w, h)
    const at: Placed = { ...p, flipH: geom.flipH, flipV: p.flipV !== geom.flipV, rot: geom.turn ? (360 - p.rot) % 360 : p.rot }
    // the shape's text area inside its frame, as room at its edges
    const ins = geom.textArea ? SIDES.map((side, k) => ` ${side[0]}Ins="${emu((toPt(g[`fo:padding-${side}`]) ?? toPt(g['fo:padding']) ?? INSET[k]) + geom.textArea![k])}"`).join('') : ''
    const eg = child(el, 'draw:enhanced-geometry')
    // the text of a shape mirrored vertically is half a turn round as well: the flip says so, a path already mirrored does not
    const upended = eg?.attrs['draw:mirror-vertical'] === 'true' && !geom.flipV
    const text = (upended ? 180 : 0) - angleDeg(eg?.attrs['draw:text-rotate-angle'])
    const graphic = this.wsp(at, geom.xml, fill ?? '<a:noFill/>', ln, hasText ? body || '<w:p/>' : undefined, `anchor="${anchor}"${boxColumns(this.host.graphicColumns(el.attrs['draw:style-name']))}${ins}`, false, vert, text)
    return this.drawing(el, g, { at, n, name: el.attrs['draw:name'] || `Shape ${n}`, graphic })
  }

  private wsp(at: Placed, geom: string, fill: string, ln: string, body: string | undefined, bodyAttrs: string, auto: boolean, vert = 'horz', text = 0): string {
    const rot = Math.round((((text % 360) + 360) % 360) * 60000) % 21600000
    return (
      `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr${body !== undefined ? ' txBox="1"' : ''}/>` +
      `<wps:spPr><a:xfrm${turn(at)}><a:off x="0" y="0"/><a:ext cx="${emu(at.w)}" cy="${emu(at.h)}"/></a:xfrm>${geom}${fill}${ln}</wps:spPr>` +
      (body !== undefined ? `<wps:txbx><w:txbxContent>${body}</w:txbxContent></wps:txbx>` : '') +
      `<wps:bodyPr rot="${rot}" vert="${vert}" wrap="square" ${bodyAttrs}>${auto ? FIT_LEAST : '<a:noAutofit/>'}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic>`
    )
  }

  /** the w:drawing run: inline for objects anchored as characters, floating otherwise */
  private drawing(el: ONode, own: Record<string, string>, o: { at: Placed; n: number; name: string; descr?: string; graphic: string; href?: string }): string {
    const { at } = o
    const ext = `<wp:extent cx="${emu(at.w)}" cy="${emu(at.h)}"/>`
    // (what a turned frame takes beyond its own size)
    const r = (at.rot * Math.PI) / 180
    const [c, s] = [Math.abs(Math.cos(r)), Math.abs(Math.sin(r))]
    const dx = emu(Math.max(0, (at.w * c + at.h * s - at.w) / 2))
    const dy = emu(Math.max(0, (at.w * s + at.h * c - at.h) / 2))
    const effect = `<wp:effectExtent l="${dx}" t="${dy}" r="${dx}" b="${dy}"/>`
    let click = ''
    if (o.href) {
      const l = this.host.link(o.href)
      if (l.rid) click = `<a:hlinkClick ${A_NS} r:id="${l.rid}"/>`
    }
    const docPr = `<wp:docPr id="${o.n}" name="${escAttr(o.name)}"${o.descr ? ` descr="${escAttr(o.descr)}"` : ''}${click ? `>${click}</wp:docPr>` : '/>'}`
    const frameNs = `<wp:cNvGraphicFramePr><a:graphicFrameLocks ${A_NS}${o.graphic.includes('/picture"') ? ' noChangeAspect="1"' : ''}/></wp:cNvGraphicFramePr>`
    // a shape of an anchored group: where the group is anchored and wraps as it says, at its own offsets in it
    const { group } = this
    const anchored = group ?? el
    const g = group ? { ...this.host.graphicProps(group.attrs['draw:style-name']), 'style:horizontal-pos': 'from-left', 'style:vertical-pos': 'from-top' } : own
    const anchorType = anchored.attrs['text:anchor-type']
    const mark = this.boxDepth ? '' : this.mark
    if (anchorType === 'as-char' || this.boxDepth > 0 || anchorType === undefined) {
      return `<w:r${mark}><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${ext}${effect}${docPr}${frameNs}${o.graphic}</wp:inline></w:drawing></w:r>`
    }
    const page = anchorType === 'page'
    const hPos = g['style:horizontal-pos'] ?? (at.x !== undefined ? 'from-left' : 'center')
    const hRel = H_REL[g['style:horizontal-rel'] ?? (page ? 'page' : 'paragraph')] ?? 'column'
    const vPos = g['style:vertical-pos'] ?? (at.y !== undefined ? 'from-top' : 'top')
    const vRel = V_REL[g['style:vertical-rel'] ?? (page ? 'page' : 'paragraph')] ?? 'paragraph'
    const hAlign: Record<string, string> = { left: 'left', center: 'center', right: 'right', inside: 'inside', outside: 'outside' }
    const vAlign: Record<string, string> = { top: 'top', middle: 'center', center: 'center', bottom: 'bottom', below: 'bottom' }
    const posH = hAlign[hPos] ? `<wp:align>${hAlign[hPos]}</wp:align>` : `<wp:posOffset>${offset(at.x ?? 0)}</wp:posOffset>`
    // Word aligns nothing to a paragraph vertically: there the frame goes to the paragraph's top
    const posV = vAlign[vPos] && vRel !== 'paragraph' ? `<wp:align>${vAlign[vPos]}</wp:align>` : `<wp:posOffset>${vAlign[vPos] ? 0 : offset(at.y ?? 0)}</wp:posOffset>`
    const wrapMode = g['style:wrap'] ?? 'none'
    const behind = wrapMode === 'run-through' && g['style:run-through'] === 'background'
    let wrap: string
    switch (wrapMode) {
      case 'run-through':
        wrap = '<wp:wrapNone/>'
        break
      case 'left':
      case 'right':
        wrap = `<wp:wrapSquare wrapText="${wrapMode}"/>`
        break
      case 'parallel':
        wrap = '<wp:wrapSquare wrapText="bothSides"/>'
        break
      case 'dynamic':
      case 'biggest':
        wrap = '<wp:wrapSquare wrapText="largest"/>'
        break
      default:
        wrap = '<wp:wrapTopAndBottom/>'
    }
    const m = (k: string) => emu(Math.max(0, toPt(g[`fo:margin-${k}`] ?? g['fo:margin']) ?? 0))
    const z = Math.max(0, Math.min(1e6, Number(anchored.attrs['draw:z-index']) || 0))
    return (
      `<w:r${mark}><w:drawing><wp:anchor distT="${m('top')}" distB="${m('bottom')}" distL="${m('left')}" distR="${m('right')}" simplePos="0" relativeHeight="${251658240 + z * 1024}" ` +
      `behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
      `<wp:positionH relativeFrom="${hRel}">${posH}</wp:positionH><wp:positionV relativeFrom="${vRel}">${posV}</wp:positionV>` +
      `${ext}${effect}${wrap}${docPr}${frameNs}${o.graphic}</wp:anchor></w:drawing></w:r>`
    )
  }
}
