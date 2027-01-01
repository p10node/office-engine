/**
 * OfficeArt shapes of a PowerPoint drawing → PresentationML shapes: groups (their child coordinate space kept),
 * preset and freeform geometry, fills (solid, gradient, picture), lines, pictures, placeholders, text bodies,
 * click actions. Positions are master units (576 per inch), written as EMU, or in a group units of its own (`spaceOf`).
 */
import type { Part } from '../../ooxml'
import { escAttr, escText } from '../../raw'
import type { PptDocument, SlideRef } from './document'
import { artLines, artSize, warpXml } from '../art/wordart'
import { geomXml, isLineType } from '../art/geometry'
import { packageOf } from '../art/metro'
import { anchorAttrs, blipXml, fillXml, lineExplicit, lineXml, rotationOf, solid, srcRectXml, srgb, turned, xfrmXml } from '../art/paint'
import { P, Props, readFopt, shapeColors, type Prop } from '../art/props'
import type { BlipStore } from './escher'
import type { PackedShape, PackedShapes } from './packed'
import { paragraphsXml, type TextEnv } from './paragraphs'
import { Rec, RT } from './records'
import { ppt9, readStyle9, readText, type TextBlock } from './text'

const MAX_DEPTH = 32

/** left, top, right, bottom */
export type Anchor = [number, number, number, number]

export interface ShapeInfo {
  sp: Rec
  spid: number
  /** shape type (MSOSPT) */
  spt: number
  /** FSP flags: 1 group, 2 child, 4 patriarch, 8 deleted, 0x10 OLE, 0x40 flipH, 0x80 flipV, 0x400 background */
  flags: number
  props: Props
  /** where it stands (child anchor in groups, else the client anchor) */
  anchor?: Anchor
  clientData?: Rec
  textbox?: Rec
  /** OEPlaceholderAtom: placement id and placeholder type */
  ph?: { pos: number; type: number }
}

/** the anchor of a shape container */
function anchorOf(sp: Rec, child: boolean): Anchor | undefined {
  const ca = sp.kid(RT.ChildAnchor)
  const cl = sp.kid(RT.ClientAnchor)
  if (ca && (child || !cl)) return [ca.i32(0), ca.i32(4), ca.i32(8), ca.i32(12)]
  if (cl) return cl.len >= 16 ? [cl.i32(4), cl.i32(0), cl.i32(8), cl.i32(12)] : [cl.i16(2), cl.i16(0), cl.i16(4), cl.i16(6)]
  return undefined
}

/** reads a shape container (the master shapes table resolves hspMaster: properties it does not set) */
export function shapeInfo(sp: Rec, masters?: Map<number, Props>, child = false): ShapeInfo {
  const fsp = sp.kid(RT.FSP)
  const own = new Map<number, Prop>()
  for (const r of sp.kids()) if (r.type === RT.FOPT || r.type === RT.SecondaryFOPT || r.type === RT.TertiaryFOPT) readFopt(r, own)
  const hsp = own.get(P.hspMaster)?.value
  const props = new Props(own, hsp !== undefined ? masters?.get(hsp) : undefined)
  const clientData = sp.kid(RT.ClientData)
  const pa = clientData?.kid(RT.OEPlaceholderAtom)
  return {
    sp,
    spid: fsp?.u32(0) ?? 0,
    spt: fsp?.inst ?? 0,
    flags: fsp?.u32(4) ?? 0,
    props,
    anchor: anchorOf(sp, child),
    clientData,
    textbox: sp.kid(RT.ClientTextbox),
    ph: pa ? { pos: pa.i32(0), type: pa.u8(4) } : undefined,
  }
}

/** the text of a WordArt shape (it is not in a text block) */
export const wordArtText = (s: ShapeInfo) => (s.spt >= 136 && s.spt <= 175 ? s.props.str(P.gtextUNICODE) : undefined)

/** every shape container of a drawing (groups included), depth-first */
export function allShapes(dg: Rec | undefined, out: Rec[] = [], depth = 0): Rec[] {
  if (!dg || depth > MAX_DEPTH) return out
  for (const k of dg.kids()) {
    if (k.type === RT.SpContainer) out.push(k)
    else if (k.type === RT.SpgrContainer || k.type === RT.DgContainer) allShapes(k, out, depth + 1)
  }
  return out
}

/** the OfficeArtDgContainer of a slide, master or notes container */
export const drawingOf = (rec: Rec | undefined) => rec?.kid(RT.PPDrawing)?.kid(RT.DgContainer)

/** PresentationML placeholder of an OEPlaceholderAtom type: [type (none = object), idx from the placement id] */
const PH: Record<number, [string | undefined, 'pos' | number | undefined]> = {
  1: ['title', undefined], 2: ['body', 1], 3: ['ctrTitle', undefined], 4: ['subTitle', 1], 5: ['sldImg', undefined], 6: ['body', 1],
  7: ['dt', 10], 8: ['sldNum', 12], 9: ['ftr', 11], 10: ['hdr', 13], 11: ['sldImg', undefined], 12: ['body', 1],
  13: ['title', undefined], 14: ['body', 'pos'], 15: ['ctrTitle', undefined], 16: ['subTitle', 'pos'], 17: ['title', undefined],
  18: ['body', 'pos'], 19: [undefined, 'pos'], 20: ['chart', 'pos'], 21: ['tbl', 'pos'], 22: ['clipArt', 'pos'], 23: ['dgm', 'pos'],
  24: ['media', 'pos'], 25: [undefined, 'pos'], 26: ['pic', 'pos'],
}

/** the p:ph element of a placeholder (undefined: not one) */
export function phXml(ph: ShapeInfo['ph']): string | undefined {
  const m = ph && PH[ph.type]
  if (!m) return undefined
  const idx = m[1] === 'pos' ? Math.max(1, ph!.pos) : m[1]
  const vert = ph!.type === 17 || ph!.type === 18 || ph!.type === 25 ? ' orient="vert"' : ''
  return `<p:ph${m[0] ? ` type="${m[0]}"` : ''}${vert}${idx !== undefined ? ` idx="${idx}"` : ''}/>`
}


export interface DrawCtx {
  doc: PptDocument
  blips: BlipStore
  /** media file name of a picture (undefined: none a viewer can hold) */
  media: (pib: number) => Promise<string | undefined>
  /** media file name of a pattern bitmap in two colors */
  pattern: (pib: number, fore: string, back: string) => Promise<string | undefined>
  /** reads the shapes the file holds a second time, whole */
  packed: PackedShapes
  /** the colors of the file's theme (undefined: it has none) */
  theme: () => Promise<Record<string, string> | undefined>
  part: Part
  env: TextEnv
  /** the slide's text list (OutlineTextRefAtom indexes into it) */
  slide?: SlideRef
  masters: Map<number, Props>
  /** cNvPr ids */
  ids: { n: number }
  /** where a placeholder stands that has no position of its own: its anchor on the master (undefined: it has none there) */
  place?: (s: ShapeInfo) => Anchor | undefined
  /** shapes left out (placeholders of a master shown elsewhere…) */
  skip?: (s: ShapeInfo) => boolean
  /** a replacement text for a shape (footer values) */
  textFor?: (s: ShapeInfo, block: TextBlock | undefined) => TextBlock | undefined
}

/** the space a shape stands in: the slide's, in master units, or a group's own */
interface Space {
  /** what a unit is written as */
  unit: number
  /** how many master units a unit is on the slide, across and down */
  sx: number
  sy: number
}

const SLIDE: Space = { unit: 1587.5, sx: 1, sy: 1 }

interface Box {
  x: number
  y: number
  w: number
  h: number
  rot: number
  flipH: boolean
  flipV: boolean
  space: Space
}

/** the number PowerPoint writes for each side of the anchor of a shape that has no position */
const NOWHERE = -2147483647
/** the anchor holds a position */
export const placed = (a: Anchor) => a.every((v) => v > NOWHERE)

/** the shape's frame (rotated by 45-135 or 225-315 degrees the anchor holds the turned box: width and height swap) */
function frameOf(s: ShapeInfo, space: Space, [l, t, r, b]: Anchor): Box {
  let w = Math.max(0, r - l)
  let h = Math.max(0, b - t)
  let x = l
  let y = t
  const rot = rotationOf(s.props)
  if (turned(rot)) {
    const cx = x + w / 2
    const cy = y + h / 2
    ;[w, h] = [h, w]
    x = cx - w / 2
    y = cy - h / 2
  }
  return { x, y, w, h, rot, flipH: !!(s.flags & 0x40), flipV: !!(s.flags & 0x80), space }
}

/** the largest number a frame can hold: PowerPoint takes a file with a larger one for damaged */
const MAX = 0x7fffffff
const coord = (v: number, { unit }: Space) => Math.max(-MAX, Math.min(MAX, Math.round(v * unit)))
const ext = (v: number, space: Space) => Math.max(0, coord(v, space))

/**
 * How far from the slide's corner a shape on it may begin, and half of how far it may reach: many times a slide's size.
 * A shape that is said to be further away (one with no position, a chart PowerPoint took out of a group) is out of sight
 * all the same, and a group made of it and the others still has numbers PowerPoint reads.
 */
const FAR = 2 ** 28

/** the a:xfrm of a frame (of a group: with the space of its children) */
function frameXml(b: Box, child?: { at: Rect; space: Space }): string {
  const ch = child && { x: coord(child.at[0], child.space), y: coord(child.at[1], child.space), cx: ext(child.at[2], child.space), cy: ext(child.at[3], child.space) }
  const side = (at: number, size: number) => {
    const [p, n] = [coord(at, b.space), ext(size, b.space)]
    if (b.space !== SLIDE) return [p, n]
    const near = Math.max(-FAR, Math.min(FAR, p))
    return [near, Math.min(n, 2 * FAR - near)]
  }
  const [[x, cx], [y, cy]] = [side(b.x, b.w), side(b.y, b.h)]
  return xfrmXml({ x, y, cx, cy, rot: b.rot, flipH: b.flipH, flipV: b.flipV }, ch)
}

/** left, top, width, height */
type Rect = [number, number, number, number]

/** the size of a frame on the slide, in master units */
function sizeOf({ w, h, rot, space: { sx, sy } }: Box): [number, number] {
  return turned(rot) ? [w * sy, h * sx] : [w * sx, h * sy]
}

/**
 * The space of a group's children, which take `at` in it and are shown in the frame `f`. A group counts in units of its
 * own: master units mostly, but EMU too (PowerPoint keeps those of a group that comes from a .pptx). They are written
 * like the slide's where the numbers stay small enough, so that half a unit is not lost, and as they are where not (a
 * frame's far side has to be a small enough number too, also of a shape that is turned or moved later: half of `MAX`).
 */
function spaceOf(grp: Rec, at: Rect, f: Box): Space {
  const largest = ([l, t, r, b]: Anchor) => Math.max(...[l, t, r, b, r - l, b - t].map(Math.abs))
  let most = largest([at[0], at[1], at[0] + at[2], at[1] + at[3]])
  for (const k of grp.kids().slice(1)) {
    const a = anchorOf((k.type === RT.SpgrContainer && k.kids()[0]) || k, true)
    if (a && placed(a)) most = Math.max(most, largest(a))
  }
  const [w, h] = sizeOf(f)
  // (a group of one upright or level line has no width or height to tell the scale by: the other way's is taken)
  const [sx, sy] = [at[2] && w / at[2], at[3] && h / at[3]]
  return { unit: most * SLIDE.unit <= MAX / 2 ? SLIDE.unit : Math.min(1, MAX / 2 / most), sx: sx || sy || 1, sy: sy || sx || 1 }
}

/**
 * The frame of a shape from that of its picture (moved, sized and turned since, where another program did): the picture
 * is larger, by the room PowerPoint says it left on each side. One turned in the shape and not in the .ppt was drawn
 * turned: its picture is as large as the turned shape takes, around the same middle.
 */
function unpictured(f: Box, { rot, flipH, flipV, size: [w, h], room }: PackedShape): Box {
  const flips = { flipH: f.flipH !== flipH, flipV: f.flipV !== flipV }
  const [cx, cy] = [f.x + f.w / 2, f.y + f.h / 2]
  if (rot && !f.rot) {
    const [sin, cos] = [Math.abs(Math.sin((rot * Math.PI) / 180)), Math.abs(Math.cos((rot * Math.PI) / 180))]
    if (!w && !h) return { ...f, ...flips, rot }
    const scale = f.w / (w * cos + h * sin)
    return { ...f, ...flips, rot, x: cx - (w * scale) / 2, y: cy - (h * scale) / 2, w: w * scale, h: h * scale }
  }
  if (!room) return { ...f, ...flips }
  const [l, t, r, b] = room
  const [ow, oh] = [f.w / (1 - l + r), f.h / (1 - t + b)]
  // how far the middle of the picture is from the shape's, turned with it
  const [dx, dy] = [((l + r) / 2) * ow, ((t + b) / 2) * oh]
  const [sin, cos] = [Math.sin((f.rot * Math.PI) / 180), Math.cos((f.rot * Math.PI) / 180)]
  return { ...f, ...flips, x: cx - (dx * cos - dy * sin) - ow / 2, y: cy - (dx * sin + dy * cos) - oh / 2, w: ow, h: oh }
}

/** the bodyPr of WordArt: its warp, and no room taken from the frame */
const artBodyPr = (warp: string) => `<a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr" rtlCol="0" fromWordArt="1">${warp}<a:noAutofit/></a:bodyPr>`

/** Writes the shapes of drawings into one part (a slide, layout, master or notes page). */
export class DrawingWriter {
  constructor(private c: DrawCtx) {}

  /** the color context of a shape (its own fill and line colors for colors defined relative to them) */
  private colors(p: Props) {
    return shapeColors(p, this.c.env.scheme)
  }

  /** DrawingML fill of a shape (undefined: not filled) */
  async fill(p: Props, picture = true): Promise<string | undefined> {
    const ctx = this.colors(p)
    const type = p.num(P.fillType, 0)
    let name: string | undefined
    // a pattern's bitmap is recolored with the fill's colors and tiled; a picture fill takes the picture
    if (picture && p.flag(P.fillBooleans, 4, true)) {
      if (type === 1) name = await this.c.pattern(p.num(P.fillBlip, 0), ctx.fill ?? 'FFFFFF', ctx.fillBack ?? 'FFFFFF')
      else if (type === 2 || type === 3) name = await this.c.media(p.num(P.fillBlip, 0))
    }
    return fillXml(p, ctx, name ? () => this.c.part.rel('image', `../media/${name}`) : undefined)
  }

  /** DrawingML line (undefined: no line); `explicitOnly`: only a line turned on explicitly (pictures) */
  line(p: Props, explicitOnly = false): string | undefined {
    const on = explicitOnly ? lineExplicit(p) : p.flag(P.lineBooleans, 3, true)
    return on ? lineXml(p, this.colors(p)) : undefined
  }

  /** an outer shadow (effectLst) when the shape has one */
  private shadow(p: Props): string {
    if (!p.flag(0x023f, 1, false)) return ''
    const dx = p.int(0x0205, 25400)
    const dy = p.int(0x0206, 25400)
    const dist = Math.round(Math.min(2147483647, Math.hypot(dx, dy)))
    const dir = Math.round(((((Math.atan2(dy, dx) * 180) / Math.PI) % 360) + 360) % 360) * 60000
    return `<a:effectLst><a:outerShdw dist="${dist}" dir="${dir % 21600000}" algn="ctr" rotWithShape="0">${srgb(this.colors(p).shadow, p.fixed(0x0204, 1))}</a:outerShdw></a:effectLst>`
  }

  /** the shapes of a drawing (its group tree) */
  async drawing(dg: Rec | undefined): Promise<string> {
    const top = dg?.kid(RT.SpgrContainer)
    return top ? this.children(top, SLIDE, 0) : ''
  }

  /** the background shape's fill of a drawing */
  async background(dg: Rec | undefined): Promise<string | undefined> {
    const bg = dg?.kids().find((k) => k.type === RT.SpContainer)
    if (!bg) return undefined
    const s = shapeInfo(bg, this.c.masters)
    return this.fill(s.props)
  }

  private async children(grp: Rec, space: Space, depth: number): Promise<string> {
    if (depth > MAX_DEPTH) return ''
    let out = ''
    const kids = grp.kids()
    for (let i = 0; i < kids.length; i++) {
      const k = kids[i]
      // the first shape of a group container describes the group itself
      if (i === 0 && k.type === RT.SpContainer) continue
      try {
        if (k.type === RT.SpgrContainer) out += await this.group(k, space, depth + 1)
        else if (k.type === RT.SpContainer) out += await this.shape(shapeInfo(k, this.c.masters, space !== SLIDE), space)
      } catch {
        // a malformed shape must not break the slide
      }
    }
    return out
  }

  private nv(tag: string, s: ShapeInfo | undefined, name: string, extra: string, nvPr = '<p:nvPr/>'): string {
    const id = ++this.c.ids.n
    const own = s?.props.str(P.shapeName)
    const descr = s?.props.str(P.description)
    const click = s ? this.click(s) : ''
    const nm = escAttr(own || `${name} ${id}`)
    const cNvPr = `<p:cNvPr id="${id}" name="${nm}"${descr ? ` descr="${escAttr(descr)}"` : ''}${click ? `>${click}</p:cNvPr>` : '/>'}`
    return `<p:nv${tag}Pr>${cNvPr}${extra}${nvPr}</p:nv${tag}Pr>`
  }

  /** a shape's click action (hlinkClick) */
  private click(s: ShapeInfo): string {
    const info = s.clientData?.kid(RT.InteractiveInfo, 0)
    return info ? this.c.env.link(info) : ''
  }

  /** the frame of a shape: where it has no position, that of its placeholder on the master */
  private frame(s: ShapeInfo, space: Space): Box | undefined {
    const { anchor } = s
    if (!anchor) return undefined
    return frameOf(s, space, (space === SLIDE && !placed(anchor) && this.c.place?.(s)) || anchor)
  }

  private async group(grp: Rec, space: Space, depth: number): Promise<string> {
    const first = grp.kids()[0]
    if (!first || first.type !== RT.SpContainer) return this.children(grp, space, depth)
    const s = shapeInfo(first, this.c.masters, space !== SLIDE)
    if (this.hidden(s) || (this.c.skip && this.c.skip(s))) return ''
    const f = this.frame(s, space)
    let child: { at: Rect; space: Space } | undefined
    if (f) {
      let at: Rect = [f.x, f.y, f.w, f.h]
      const spgr = first.kid(RT.FSPGR)
      if (spgr) {
        const [l, t, r, b] = [spgr.i32(0), spgr.i32(4), spgr.i32(8), spgr.i32(12)]
        // (one upright or level line alone has no width or height)
        if (r >= l && b >= t && (r > l || b > t)) at = [l, t, r - l, b - t]
      }
      child = { at, space: spaceOf(grp, at, f) }
    }
    const kids = await this.children(grp, child?.space ?? space, depth)
    if (!kids || !f) return kids
    return `<p:grpSp>${this.nv('GrpSp', s, 'Group', '<p:cNvGrpSpPr/>')}<p:grpSpPr>${frameXml(f, child)}</p:grpSpPr>${kids}</p:grpSp>`
  }

  private hidden(s: ShapeInfo): boolean {
    return !!(s.flags & 0x8) || s.props.flag(P.groupBooleans, 1, false)
  }

  /** the text of a shape: its own text records, or its slide's placeholder text */
  textOf(s: ShapeInfo): TextBlock | undefined {
    const tb = s.textbox
    let block: TextBlock | undefined
    if (tb) {
      const ref = tb.kid(RT.OutlineTextRefAtom)
      const group = ref ? this.c.slide?.texts[ref.u32(0)] : undefined
      block = readText(group ?? [], tb.kids())
      if (block) {
        const own = ppt9(s.clientData).find((r) => r.type === 0x0fac)
        const outline = ref && !own ? this.c.doc.outline9.get(this.c.slide?.slideId ?? -1)?.find((o) => o.type === block!.type)?.style : undefined
        const style = own ?? outline
        if (style) block.pf9 = readStyle9(style)
      }
    }
    return this.c.textFor ? this.c.textFor(s, block) : block
  }

  private async shape(s: ShapeInfo, space: Space): Promise<string> {
    if (this.hidden(s) || (this.c.skip && this.c.skip(s))) return ''
    const f = this.frame(s, space)
    if (!f) return ''
    const p = s.props
    const ph = phXml(s.ph)
    const pib = p.get(P.pib)
    if (pib) {
      // (a shape with text of its own is what it says; the copy of it may be older)
      const blob = s.textbox ? undefined : packageOf(p, P.pib)
      const whole = blob && (await this.c.packed.read(blob, this.c.theme))
      if (whole) return this.packedShape(s, f, whole)
      const pic = await this.picture(s, f, pib)
      if (pic) return pic
    }
    // a picture frame or object whose picture is missing (or one no viewer shows) is left out
    if ((s.spt === 75 || s.flags & 0x10) && !s.textbox) return ''
    const block = this.textOf(s)
    const wordArt = wordArtText(s)
    const body = block && block.text.length ? paragraphsXml(block, this.c.env) : wordArt ? this.wordArt(s, wordArt, f) : ''
    const hasText = /<a:(r|fld)[ >]/.test(body)

    const fill = s.spt >= 136 && s.spt <= 175 && wordArt && !(block && block.text.length) ? undefined : await this.fill(p)
    const geom = () => geomXml(s.spt, p, f.w, f.h, !!fill, this.c.doc.outlines)
    // WordArt: the fill and line color the letters, not the frame
    const glyphs = !!wordArt && !(block && block.text.length)
    const ln = glyphs ? undefined : this.line(p)
    const line = isLineType(s.spt) && !hasText
    if (line) {
      if (!ln) return ''
      return `<p:cxnSp>${this.nv('CxnSp', s, 'Connector', '<p:cNvCxnSpPr/>')}<p:spPr>${frameXml(f)}${geom()}${ln}${this.shadow(p)}</p:spPr></p:cxnSp>`
    }
    if (!ph && !hasText && !fill && !ln) return ''
    const art = glyphs ? warpXml(s.spt, p, f.w, f.h) : ''
    const txBody = hasText || ph ? `<p:txBody>${art ? artBodyPr(art) : this.bodyPr(p, block === undefined && !!wordArt)}<a:lstStyle/>${body || '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>'}</p:txBody>` : ''
    const nvPr = ph ? `<p:nvPr>${ph}</p:nvPr>` : '<p:nvPr/>'
    const locks = ph ? '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' : `<p:cNvSpPr${hasText && !fill && !ln ? ' txBox="1"' : ''}/>`
    const kind = ph ? 'Placeholder' : hasText ? 'TextBox' : 'Shape'
    return (
      `<p:sp>${this.nv('Sp', s, kind, locks, nvPr)}<p:spPr>${frameXml(f)}${geom()}${fill ?? '<a:noFill/>'}${ln ?? '<a:ln><a:noFill/></a:ln>'}${this.shadow(p)}</p:spPr>` +
      `${txBody}</p:sp>`
    )
  }

  /** a shape the file has a picture of and holds as a package: where the picture is, called as it is */
  private packedShape(s: ShapeInfo, f: Box, whole: PackedShape): string {
    const ph = phXml(s.ph)
    const locks = ph ? '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' : `<p:cNvSpPr${whole.txBox ? ' txBox="1"' : ''}/>`
    const nv = this.nv('Sp', s, ph ? 'Placeholder' : 'TextBox', locks, ph ? `<p:nvPr>${ph}</p:nvPr>` : '<p:nvPr/>')
    return `<p:sp${whole.bgFill ? ' useBgFill="1"' : ''}>${nv}${whole.xml(frameXml(unpictured(f, whole)), (type, target, external) => this.c.part.rel(type, target, external))}</p:sp>`
  }

  /** a text body's bodyPr from the shape's text properties */
  private bodyPr(p: Props, wordArt = false): string {
    const fit = p.flag(P.textBooleans, 1, false)
    return `<a:bodyPr${anchorAttrs(p, wordArt)} rtlCol="0">${fit ? '<a:spAutoFit/>' : '<a:noAutofit/>'}</a:bodyPr>`
  }

  /** WordArt: its text in its font, colored like the shape's fill, sized to the frame */
  private wordArt(s: ShapeInfo, text: string, f: Box): string {
    const p = s.props
    const font = p.str(P.gtextFont)
    const color = this.colors(p).fill ?? '000000'
    const lines = artLines(text)
    const [w, h] = sizeOf(f)
    // (master units are eighths of a point)
    const size = Math.max(1, Math.min(4000, Math.floor(artSize(lines, w / 8, h / 8, font, p.flag(0x00ff, 5, false)))))
    const latin = font ? `<a:latin typeface="${escAttr(font)}"/>` : ''
    const bold = p.flag(0x00ff, 5, false) ? ' b="1"' : ''
    const italic = p.flag(0x00ff, 4, false) ? ' i="1"' : ''
    return lines
      .map((l) => `<a:p><a:pPr algn="ctr"><a:buNone/></a:pPr>${l ? `<a:r><a:rPr lang="en-US" sz="${size * 100}"${bold}${italic} dirty="0">${solid(color)}${latin}</a:rPr><a:t>${escText(l)}</a:t></a:r>` : ''}<a:endParaRPr lang="en-US" sz="${size * 100}" dirty="0"/></a:p>`)
      .join('')
  }

  /** a picture (also an OLE object's preview); undefined when its image is missing or not one Office or a browser shows */
  private async picture(s: ShapeInfo, f: Box, pib: number): Promise<string | undefined> {
    const name = await this.c.media(pib)
    if (!name) return undefined
    const p = s.props
    const rid = this.c.part.rel('image', `../media/${name}`)
    const src = srcRectXml(p)
    const ln = this.line(p, true)
    const ph = phXml(s.ph)
    return (
      `<p:pic>${this.nv('Pic', s, s.flags & 0x10 ? 'Object' : 'Picture', '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>', ph ? `<p:nvPr>${ph}</p:nvPr>` : '<p:nvPr/>')}` +
      `<p:blipFill>${blipXml(p, rid, this.colors(p))}${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr>${frameXml(f)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln ?? '<a:ln><a:noFill/></a:ln>'}${this.shadow(p)}</p:spPr></p:pic>`
    )
  }
}
