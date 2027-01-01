/** Pictures and shapes of a Word binary document → DrawingML (inline and anchored pictures, text boxes, shapes, lines). */
import { isLineType } from '../art/geometry'
import { patternBmp, rotationOf, turned } from '../art/paint'
import { P, Props } from '../art/props'
import { outlineRoom } from '../art/path'
import { colors, drawable, drawingXml, frameOf, groupGraphic, isHidden, isInline, isWordArt, placed, shapeGraphic, watermarkXml, type Anchor, type Content, type Graphic } from '../art/word'
import { placeable, readPicf, type Blip, type Fspa, type Shape } from './art'
import type { Chp } from './props'
import { clean } from './wml'
import type { StoryKind, Writer } from './writer'

const EMU = 635
/*
 * What a file may have written more often than it holds it: the text of a text box for every further box that shows it
 * (linked boxes share one text), and a shape for every further anchor or character that names it. A few bytes of a file
 * ask for each copy, so what the copies read and write together is bounded, far above what a document a person made
 * needs (and by four times the size of what is copied from). A shape or text written once never counts.
 */
const TEXT_SPARE = 32 << 20
const SHAPE_SPARE = 8 << 20
const REL_H = ['margin', 'page', 'column']
const REL_V = ['margin', 'page', 'paragraph']
const SIDE = ['bothSides', 'left', 'right', 'largest']

export interface MediaFile {
  name: string
  blip: Blip
}

/** Writes the pictures and shapes of the stories a Writer writes; collects the media files. */
export class Pictures {
  readonly media: MediaFile[] = []
  private mediaByData = new WeakMap<Uint8Array, string>()
  private docPr = 0
  private patterns = new Map<string, Blip | undefined>()
  private watermarks = 0
  private typedParts = new Set<object>()
  /** the shapes drawn: the shape, or where its records are in the Data stream */
  private drawn = new Set<Shape | number>()
  /** what was read and written for shapes that were drawn before */
  private shapesAgain = 0
  private weights = new WeakMap<Shape, number>()
  private plains = new WeakMap<Shape, Shape>()
  private outlines = outlineRoom()
  /** the text boxes' texts written, their length, and what was written for copies of them */
  private written = new Set<string>()
  private textLength = 0
  private textAgain = 0

  constructor(private w: Writer) {}

  private mediaName(blip: Blip): string {
    let name = this.mediaByData.get(blip.data)
    if (!name) {
      name = `image${this.media.length + 1}.${blip.ext === 'jpeg' ? 'jpeg' : blip.ext}`
      this.media.push({ name, blip })
      this.mediaByData.set(blip.data, name)
    }
    return name
  }

  /** an inline picture or shape (0x01 with sprmCPicLocation): from the Data stream, or an OLE object's preview */
  inlinePicture(chp: Chp, rPr: string, cp: number, kind: StoryKind): string {
    let pic = undefined as ReturnType<typeof readPicf>
    if (chp.ole2) pic = this.olePicture(chp.pic)
    if (!pic && this.w.m.data) pic = readPicf(this.w.m.data, chp.pic)
    if (!pic) return ''
    if (!pic.blip && pic.pib) pic.blip = this.w.m.drawings?.blip(pic.pib)
    const s: Shape = pic.shape ?? { spid: 0, spt: 75, props: new Props(new Map()), order: 0 }
    // (a hidden picture is kept, as it always was)
    if (isHidden(s.props) && !pic.blip) return ''
    let { w, h } = pic
    // a horizontal line (Borders > Horizontal Line): as wide as its share of the text
    const rule = !pic.blip && s.props.flag(P.groupBooleans, 11, false)
    if (rule) {
      const text = this.textWidth(cp, kind)
      const share = s.props.get(P.pctHR)
      w = share !== undefined ? (text * Math.min(1000, share)) / 1000 : s.props.num(P.dxWidthHR, 0) || text
      h = s.props.num(P.dxHeightHR, 0) || 30
    } else if (!pic.blip && !isWordArt(s) && !drawable(s) && !s.props.has(P.lTxid)) return ''
    if (!(w >= 1 && h >= 1)) return ''
    // (any number of characters may name the same shape; a picture is written as often as it stands there)
    const again = !pic.blip && this.drawn.has(chp.pic)
    if (!pic.blip) this.drawn.add(chp.pic)
    const shown = again && this.shapesSpent() ? this.plain(s) : s
    const f = frameOf(s, 0, 0, w * EMU, h * EMU)
    // (in the line a turned shape keeps the size it has before the turn)
    const size = { ...f, x: 0, y: 0, cx: Math.round(w * EMU), cy: Math.round(h * EMU) }
    let graphic: Graphic | undefined
    if (pic.blip) {
      const own = s.props.has(P.cropFromTop) || s.props.has(P.cropFromBottom) || s.props.has(P.cropFromLeft) || s.props.has(P.cropFromRight)
      // (without the properties, the crop of the picture header)
      const crop = !own && pic.crop ? cropXml(pic.crop) : undefined
      graphic = shapeGraphic(s, size, { picture: this.rel(pic.blip), crop, pictureName: 'Picture' })
    } else graphic = this.graphic(rule ? { ...shown, spt: 1 } : shown, size, kind, false, rule)
    if (!graphic) {
      if (again) this.shapesAgain += this.weight(shown)
      return ''
    }
    const run = `<w:r>${rPr}${drawingXml({ id: ++this.docPr, cx: size.cx, cy: size.cy, rot: size.rot, graphic, descr: description(shown) })}</w:r>`
    if (again) this.shapesAgain += run.length + this.weight(shown)
    return run
  }

  /** the width of the text of the section at `cp`, in twips */
  private textWidth(cp: number, kind: StoryKind): number {
    const sections = this.w.m.sections
    const sep = ((kind === 'main' && sections.find((s) => cp < s.cp1)) || sections[0])?.sep
    return sep ? Math.max(1, sep.w - sep.left - sep.right - sep.gutter) : 8640
  }

  /** the picture an embedded object shows: its size (\x03PIC) and metafile (\x03META) in the ObjectPool */
  private olePicture(id: number): ReturnType<typeof readPicf> {
    const dir = `ObjectPool/_${id}`
    const cfb = this.w.m.cfb
    if (!cfb.has(dir)) return undefined
    const pic = cfb.stream(dir + '/\u0003PIC')
    const meta = cfb.stream(dir + '/\u0003META')
    if (!pic || !meta || meta.length < 18) return undefined
    const b = new DataView(pic.buffer, pic.byteOffset, pic.byteLength)
    if (pic.length < 36) return undefined
    const mx = b.getUint16(32, true) || 1000
    const my = b.getUint16(34, true) || 1000
    const w = (b.getInt16(28, true) * mx) / 1000
    const h = (b.getInt16(30, true) * my) / 1000
    if (w <= 0 || h <= 0) return undefined
    return { w, h, blip: { ext: 'wmf', data: placeable(meta, w, h) } }
  }

  /** a floating shape (0x08): anchored where the original is (each shape of a group), or in the line */
  floating(cp: number, kind: StoryKind, rPr: string): string {
    const m = this.w.m
    const fspa = kind === 'main' ? m.spa.get(cp) : kind === 'hdr' ? m.spaHdr.get(cp) : undefined
    const dr = m.drawings
    if (!fspa || !dr) return ''
    const found = dr.shape0(fspa.spid)
    if (!found || isHidden(found.props)) return ''
    const again = this.drawn.has(found)
    this.drawn.add(found)
    const out = this.anchored(again && this.shapesSpent() ? this.plain(found) : found, fspa, kind, rPr)
    // (what a repeat reads counts too: a shape that cannot be seen writes nothing)
    if (again) this.shapesAgain += out.length + this.weight(found)
    return out
  }

  private anchored(shape: Shape, fspa: Fspa, kind: StoryKind, rPr: string): string {
    // the shapes of a group, placed in the group's area
    const leaves: { s: Shape; l: number; t: number; r: number; b: number }[] = []
    const collect = (s: Shape, l: number, t: number, r: number, b: number, depth: number) => {
      if (!s.kids?.length || depth > 8) {
        leaves.push({ s, l, t, r, b })
        return
      }
      const g = s.group ?? { l: 0, t: 0, r: 1, b: 1 }
      const sx = (r - l) / (g.r - g.l || 1)
      const sy = (b - t) / (g.b - g.t || 1)
      for (const k of s.kids) {
        if (isHidden(k.props)) continue
        const c = k.child ?? g
        collect(k, l + (c.l - g.l) * sx, t + (c.t - g.t) * sy, l + (c.r - g.l) * sx, t + (c.b - g.t) * sy, depth + 1)
      }
    }
    // a group in the line that is turned by about 90 degrees: the anchor has the turned box, its shapes stand in the
    // box it has before the turn
    let { l, t, r, b } = fspa
    if (shape.kids?.length && isInline(shape.props) && turned(rotationOf(shape.props))) {
      const [x, y, w, h] = [(l + r) / 2, (t + b) / 2, r - l, b - t]
      ;[l, t, r, b] = [x - h / 2, y - w / 2, x + h / 2, y + w / 2]
    }
    collect(shape, l, t, r, b, 0)
    const behind = fspa.wr === 3 && (fspa.below || shape.props.flag(P.groupBooleans, 5, false))
    const anchor: Anchor = placed(shape.props, {
      relH: REL_H[fspa.bx] ?? 'column',
      relV: REL_V[fspa.by] ?? 'paragraph',
      x: 0,
      y: 0,
      wrap: fspa.wr === 1 ? 'topAndBottom' : fspa.wr === 3 ? 'none' : 'square',
      side: SIDE[fspa.wrk],
      behind,
      z: 0,
    })
    // (an alignment is the whole group's: each of its shapes stands at its own offset)
    if (shape.kids?.length && !isInline(shape.props)) anchor.alignH = anchor.alignV = undefined
    const frame = (s: Shape, l: number, t: number, r: number, b: number) => frameOf(s, l * EMU, t * EMU, Math.max(1, (r - l) * EMU), Math.max(1, (b - t) * EMU))
    // a WordArt watermark behind the page's text: written the way Word writes one
    if (kind === 'hdr' && (fspa.below || behind) && isWordArt(shape) && !shape.kids?.length) {
      const type = !this.typedParts.has(this.w.part)
      this.typedParts.add(this.w.part)
      return `<w:r>${rPr}${watermarkXml(shape, frame(shape, fspa.l, fspa.t, fspa.r, fspa.b), anchor, ++this.watermarks, type)}</w:r>`
    }
    const drawing = (s: Shape, l: number, t: number, r: number, b: number, graphic: Graphic, inline: boolean) => {
      const f = frame(s, l, t, r, b)
      return `<w:r>${rPr}${drawingXml({ id: ++this.docPr, cx: f.cx, cy: f.cy, rot: f.rot, graphic, descr: description(s), anchor: inline ? undefined : { ...anchor, x: f.x, y: f.y, z: s.order } })}</w:r>`
    }
    if (isInline(shape.props)) {
      if (!shape.kids?.length) {
        const graphic = this.graphic(shape, frame(shape, fspa.l, fspa.t, fspa.r, fspa.b), kind)
        return graphic ? drawing(shape, fspa.l, fspa.t, fspa.r, fspa.b, graphic, true) : ''
      }
      // a group (a drawing canvas) in the line stays one drawing
      const children: string[] = []
      for (const leaf of leaves) {
        const f = frame(leaf.s, leaf.l - l, leaf.t - t, leaf.r - l, leaf.b - t)
        // (bare: the views show one box for the whole group, which is to hold what has text or a picture)
        const g = this.graphic(leaf.s, f, kind, true, true)
        if (g) children.push(g.xml(++this.docPr))
      }
      if (!children.length) return ''
      const [cx, cy] = [Math.max(1, Math.round((r - l) * EMU)), Math.max(1, Math.round((b - t) * EMU))]
      const turn = { rot: rotationOf(shape.props), flipH: shape.flipH, flipV: shape.flipV }
      return `<w:r>${rPr}${drawingXml({ id: ++this.docPr, cx, cy, rot: turn.rot, graphic: groupGraphic(children, cx, cy, turn), descr: description(shape) })}</w:r>`
    }
    let out = ''
    for (const leaf of leaves) {
      const graphic = this.graphic(leaf.s, frame(leaf.s, leaf.l, leaf.t, leaf.r, leaf.b), kind, false, behind)
      if (graphic) out += drawing(leaf.s, leaf.l, leaf.t, leaf.r, leaf.b, graphic, false)
    }
    return out
  }

  /** what drawing a shape reads: its properties and their data, and its shapes' */
  private weight(s: Shape): number {
    let n = this.weights.get(s)
    if (n === undefined) {
      n = 64
      for (const p of s.props.own.values()) n += 8 + (p.complex?.length ?? 0)
      for (const k of s.kids ?? []) n += this.weight(k)
      this.weights.set(s, n)
    }
    return n
  }

  private plain(s: Shape): Shape {
    let p = this.plains.get(s)
    if (!p) this.plains.set(s, (p = plain(s)))
    return p
  }

  private shapesSpent(): boolean {
    return this.shapesAgain >= SHAPE_SPARE + 4 * (this.w.m.data?.length ?? 0)
  }

  /**
   * The blocks of a text box's text, or undefined when it was written already and the room for copies is spent. (Texts
   * that overlap, which no document has, count as copies once they are longer than the document's text box text.)
   */
  private textOf([cp0, cp1]: [number, number]): string | undefined {
    const key = `${cp0} ${cp1}`
    const length = Math.max(0, cp1 - cp0)
    const { ccpTxbx, ccpHdrTxbx } = this.w.m.fib
    const once = !this.written.has(key) && this.textLength + length <= ccpTxbx + ccpHdrTxbx
    if (!once && this.textAgain >= TEXT_SPARE + 4 * (ccpTxbx + ccpHdrTxbx)) return undefined
    const body = this.w.story(cp0, cp1, 'txbx')
    if (once) {
      this.written.add(key)
      this.textLength += length
    } else this.textAgain += Math.max(body.length, length)
    return body
  }

  private rel(blip: Blip): string {
    return this.w.part.rel('image', 'media/' + this.mediaName(blip))
  }

  /** the graphic of a shape: its picture, its fill's picture and the text of its text box */
  private graphic(s: Shape, f: ReturnType<typeof frameOf>, kind: StoryKind, grouped = false, bare = false): Graphic | undefined {
    const content: Content = { bare, pictureName: 'Picture', outlines: this.outlines }
    const dr = this.w.m.drawings
    const pib = s.props.get(P.pib)
    const own = pib ? dr?.blip(pib) : undefined
    if (own) content.picture = this.rel(own)
    else {
      const type = s.props.num(P.fillType, 0)
      let fill = type >= 1 && type <= 3 ? dr?.blip(s.props.num(P.fillBlip, 0)) : undefined
      if (fill && type === 1) fill = this.pattern(s, fill)
      if (fill) content.fill = () => this.rel(fill)
      // (Word puts no text box into the text of a text box; one that names one there is not followed, which would
      // write a text into itself)
      const story = kind !== 'txbx' && s.props.has(P.lTxid) ? this.txbxStory(s, kind) : undefined
      if (story) content.body = this.textOf(story)
    }
    return shapeGraphic(s, f, content, grouped)
  }

  /** a pattern's bitmap in the fill's two colors */
  private pattern(s: Shape, blip: Blip): Blip {
    const { fill, fillBack } = colors(s.props)
    const key = `${s.props.get(P.fillBlip)} ${fill} ${fillBack}`
    if (!this.patterns.has(key)) {
      const data = patternBmp(blip, fill!, fillBack!)
      this.patterns.set(key, data && { ext: 'bmp', data })
    }
    return this.patterns.get(key) ?? blip
  }

  private txbxStory(s: Shape, kind: StoryKind): [number, number] | undefined {
    const m = this.w.m
    const byId = kind === 'hdr' ? m.hdrTxbx : m.txbx
    const list = kind === 'hdr' ? m.hdrTxbxList : m.txbxList
    const hit = byId.get(s.spid)
    if (hit) return hit
    return list[(s.props.num(P.lTxid, 0) >>> 16) - 1]
  }
}

/**
 * A shape without the data of its own that makes a copy large (vertices, gradient stops, WordArt and alternative text,
 * a group's shapes): a box or line in its place, which keeps its text box.
 */
const plain = (s: Shape): Shape => ({
  spid: s.spid,
  spt: isLineType(s.spt) ? s.spt : 1,
  flipH: s.flipH,
  flipV: s.flipV,
  order: s.order,
  props: new Props(new Map([...s.props.own].filter(([, p]) => !p.complex))),
})

/** the alternative text of a shape */
const description = (s: Shape) => clean(s.props.str(P.description) ?? '') || undefined

const cropXml = (c: { l: number; t: number; r: number; b: number }) => {
  const pct = (v: number) => Math.round(v * 100000)
  return `<a:srcRect l="${pct(c.l)}" t="${pct(c.t)}" r="${pct(c.r)}" b="${pct(c.b)}"/>`
}
