/**
 * A shape described by its OfficeArt properties → the DrawingML of a Word document: pictures, text boxes, shapes,
 * lines and groups, in the line or anchored; and a text watermark the way Word writes it. The Word binary and RTF
 * converters fill the description from their files, and everything a shape looks like is written here.
 */
import { FIT_LEAST } from '../../ooxml'
import { escAttr, escText } from '../../raw'
import { geomXml, isLineType } from './geometry'
import { artLines, artSize, warpXml } from './wordart'
import { anchorAttrs, blipXml, fillXml, lineExplicit, lineXml, rotationOf, srcRectXml, turned, xfrmXml, type Frame } from './paint'
import type { Room } from './path'
import { P, shapeColors, type Props } from './props'

export interface ArtShape {
  /** shape type (MSOSPT) */
  spt: number
  flipH?: boolean
  flipV?: boolean
  props: Props
}

export interface Content {
  /** the relationship id of the shape's own picture (`pib`) */
  picture?: string
  /** the picture's crop when the shape's properties do not say it (a:srcRect) */
  crop?: string
  /** relates the picture of a picture or pattern fill to the part, and gives its relationship id */
  fill?: () => string
  /** the blocks of the shape's text box */
  body?: string
  /**
   * a shape without text gets no empty text box: the views show a text box in the line, at least a line of text high,
   * which a horizontal line or a band behind the text must not be
   */
  bare?: boolean
  /** the name of a picture of its own (without it: "Picture" and its id) */
  pictureName?: string
  /** what is left for the outlines of the file */
  outlines?: Room
}

export interface Graphic {
  /** what the drawing is named after */
  name: string
  /**
   * the pic:pic, wps:wsp or wpg:wgp element, with `id` as its own id. (The id is given when the element is put
   * together, never put into the finished XML: that would change the document's text wherever it looks like the mark.)
   */
  xml: (id: number) => string
  uri: 'picture' | 'wordprocessingShape' | 'wordprocessingGroup'
}

const MAX_EMU = 27273042316900
const emu = (v: number) => Math.max(-MAX_EMU, Math.min(MAX_EMU, Math.round(v) || 0))

/** a floating shape's box: an anchor holds a shape turned by about 90 degrees as the turned box */
export function frameOf(s: ArtShape, x: number, y: number, cx: number, cy: number): Frame {
  const rot = rotationOf(s.props)
  if (turned(rot)) return { x: emu(x + (cx - cy) / 2), y: emu(y + (cy - cx) / 2), cx: Math.max(1, emu(cy)), cy: Math.max(1, emu(cx)), rot }
  return { x: emu(x), y: emu(y), cx: Math.max(1, emu(cx)), cy: Math.max(1, emu(cy)), rot }
}

export const isWordArt = (s: ArtShape) => s.spt >= 136 && s.spt <= 175 && s.props.has(P.gtextUNICODE)

/** a shape that is not shown */
export const isHidden = (p: Props) => p.flag(P.groupBooleans, 1, false)

/** "in line with text": the shape stands where its anchor is, like a character */
export const isInline = (p: Props) => p.flag(P.layoutBooleans, 0, false)

/** what a shape has when it says nothing: a fill and a line, but for a picture and for no shape type at all */
const painted = (s: ArtShape) => s.spt !== 75 && (s.spt !== 0 || s.props.has(P.pVertices))

/**
 * whether a shape without a picture of its own and without text is something to draw: not a picture frame whose
 * picture is missing, not a control (what stands for it is a picture), and a shape type or vertices
 */
export const drawable = (s: ArtShape) => painted(s) && s.spt !== 201

/** the colors of a shape (Word has no color scheme: a scheme color keeps the property's default) */
export const colors = (p: Props) => shapeColors(p)

const fillOf = (s: ArtShape, image?: () => string) => (s.props.flag(P.fillBooleans, 4, painted(s)) ? fillXml(s.props, colors(s.props), image) : undefined)
const lineOf = (s: ArtShape) => (s.props.flag(P.lineBooleans, 3, painted(s)) ? lineXml(s.props, colors(s.props)) : undefined)

/**
 * The page colour a document's background shape gives (undefined: white, or not filled). A page can only be given one
 * colour: of a gradient, a picture or a texture it is the fill colour.
 */
export function pageColor(s: ArtShape): string | undefined {
  // (9: filled with the background, so with nothing of its own)
  if (!s.props.flag(P.fillBooleans, 4, true) || s.props.num(P.fillType, 0) === 9) return undefined
  const color = colors(s.props).fill
  return color === 'FFFFFF' ? undefined : color
}

/** `<wps:cNvPr>` of a shape in a group (outside one, wp:docPr names the drawing) */
const inGroupPr = (grouped: boolean, name: string, id: number) => (grouped ? `<wps:cNvPr id="${id}" name="${name} ${id}"/>` : '')

/** the graphic of a picture: its crop, turn, mirroring, colors and border */
export function pictureGraphic(s: ArtShape, f: Frame, rid: string, crop = srcRectXml(s.props), named?: string): Graphic {
  const frame = { ...f, flipH: s.flipH, flipV: s.flipV }
  const ln = lineExplicit(s.props) ? lineXml(s.props, colors(s.props)) : ''
  return {
    name: 'Picture',
    uri: 'picture',
    xml: (id) =>
      `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${named ?? `Picture ${id}`}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill>${blipXml(s.props, rid)}${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr>${xfrmXml(frame)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln}</pic:spPr></pic:pic>`,
  }
}

/** a shape that is a picture, a line, WordArt or a box, or undefined when nothing of it can be seen */
export function shapeGraphic(s: ArtShape, f: Frame, content: Content = {}, grouped = false): Graphic | undefined {
  // a picture that stands in a group stands at its place in it
  const at = grouped ? f : { ...f, x: 0, y: 0 }
  if (content.picture) return pictureGraphic(s, at, content.picture, content.crop, content.pictureName)
  const frame = { ...at, flipH: s.flipH, flipV: s.flipV }
  const art = isWordArt(s) && !content.body
  const body = art ? wordArtBody(s, f) : (content.body ?? '')
  // WordArt: its fill and line color the letters, not the frame
  const fill = art ? undefined : fillOf(s, content.fill)
  const ln = art ? undefined : lineOf(s)
  const line = isLineType(s.spt) && !body
  // (what cannot be seen is left before its geometry is worked out, which may have thousands of points)
  if (line ? !ln : !body && !fill && !ln) return undefined
  // (worked out when it is written: some only ask whether there is something to see)
  const geom = () => geomXml(art ? 1 : s.spt, s.props, frame.cx, frame.cy, !!fill, content.outlines)
  if (line) {
    return {
      name: 'Connector',
      uri: 'wordprocessingShape',
      xml: (id) => `<wps:wsp>${inGroupPr(grouped, 'Connector', id)}<wps:cNvCnPr/><wps:spPr>${xfrmXml(frame)}${geom()}${ln}</wps:spPr><wps:bodyPr/></wps:wsp>`,
    }
  }
  // WordArt: its warp, and no room taken from the frame
  const warp = art ? warpXml(s.spt, s.props, frame.cx, frame.cy) : ''
  const attrs = warp ? ' wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr" fromWordArt="1"' : anchorAttrs(s.props, art)
  const name = art ? 'WordArt' : body ? 'Text Box' : 'Shape'
  // "fit shape to text", as the file says; where it says nothing the box grows rather than cut text that was shown whole
  const fits = (unsaid: boolean) => !!body && !art && s.props.flag(P.textBooleans, 1, unsaid)
  const fit = fits(false) ? '<a:spAutoFit/>' : fits(true) ? FIT_LEAST : '<a:noAutofit/>'
  return {
    name,
    uri: 'wordprocessingShape',
    xml: (id) =>
      `<wps:wsp>${inGroupPr(grouped, name, id)}<wps:cNvSpPr${body ? ' txBox="1"' : ''}/>` +
      `<wps:spPr>${xfrmXml(frame)}${geom()}${fill ?? '<a:noFill/>'}${ln ?? '<a:ln><a:noFill/></a:ln>'}</wps:spPr>` +
      // (a shape without text still gets an empty text box: views show its box)
      (body || !content.bare ? `<wps:txbx><w:txbxContent>${body || '<w:p/>'}</w:txbxContent></wps:txbx>` : '') +
      `<wps:bodyPr rot="0"${attrs.includes(' vert=') ? '' : ' vert="horz"'}${attrs}>${warp}${fit}</wps:bodyPr></wps:wsp>`,
  }
}

/** WordArt where it cannot be a watermark: its text in its font and fill color, as large as the frame takes */
function wordArtBody(s: ArtShape, f: Frame): string {
  const font = s.props.str(P.gtextFont)
  const lines = artLines(s.props.str(P.gtextUNICODE) ?? '')
  // half-points
  const size = Math.max(2, Math.min(3276, Math.floor(artSize(lines, f.cx / 12700, f.cy / 12700, font, s.props.flag(0x00ff, 5, false)) * 2)))
  const fonts = font ? `<w:rFonts w:ascii="${escAttr(font)}" w:hAnsi="${escAttr(font)}"/>` : ''
  const color = s.props.flag(P.fillBooleans, 4, true) ? `<w:color w:val="${colors(s.props).fill}"/>` : ''
  const rPr = `<w:rPr>${fonts}${color}<w:sz w:val="${size}"/></w:rPr>`
  return lines.map((l) => `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>${rPr}<w:t xml:space="preserve">${escText(l)}</w:t></w:r></w:p>`).join('')
}

/**
 * The shapes of a group as one graphic of the size `cx` × `cy`, their frames in its space; `turn`: the group's own
 * rotation and flips. `children`: the elements of the shapes, each with its id.
 */
export function groupGraphic(children: string[], cx: number, cy: number, turn: Pick<Frame, 'rot' | 'flipH' | 'flipV'> = {}): Graphic {
  return {
    name: 'Group',
    uri: 'wordprocessingGroup',
    xml: () =>
      '<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:cNvGrpSpPr/>' +
      `<wpg:grpSpPr>${xfrmXml({ x: 0, y: 0, cx, cy, ...turn }, { x: 0, y: 0, cx, cy })}</wpg:grpSpPr>${children.join('')}</wpg:wgp>`,
  }
}

/** where a floating shape stands */
export interface Anchor {
  relH: string
  relV: string
  /** EMU from `relH` / `relV`, unless aligned */
  x: number
  y: number
  alignH?: string
  alignV?: string
  wrap: 'square' | 'topAndBottom' | 'none'
  side?: string
  behind: boolean
  /** the stacking order */
  z: number
}

const REL_H = ['margin', 'page', 'column', 'character']
const REL_V = ['margin', 'page', 'paragraph', 'line']
const ALIGN_H = [undefined, 'left', 'center', 'right', 'inside', 'outside']
const ALIGN_V = [undefined, 'top', 'center', 'bottom', 'inside', 'outside']

/** what the position is measured from, and an alignment, as the shape's properties say (they win over the anchor's) */
export function placed(p: Props, a: Anchor): Anchor {
  const h = p.get(P.posrelh)
  const v = p.get(P.posrelv)
  return {
    ...a,
    relH: (h === undefined ? undefined : REL_H[h]) ?? a.relH,
    relV: (v === undefined ? undefined : REL_V[v]) ?? a.relV,
    alignH: ALIGN_H[p.num(P.posh, 0)],
    alignV: ALIGN_V[p.num(P.posv, 0)],
  }
}

export interface Drawing {
  id: number
  /** size in EMU, before the turn */
  cx: number
  cy: number
  rot?: number
  graphic: Graphic
  /** the alternative text */
  descr?: string
  /** none: in line with the text */
  anchor?: Anchor
}

/** a w:drawing: a wp:inline or wp:anchor around a graphic */
export function drawingXml(d: Drawing): string {
  const cx = Math.max(0, emu(d.cx))
  const cy = Math.max(0, emu(d.cy))
  // the room a turned shape takes beyond its frame
  const rad = ((d.rot ?? 0) * Math.PI) / 180
  const grow = (a: number, b: number) => Math.max(0, emu((Math.abs(a * Math.cos(rad)) + Math.abs(b * Math.sin(rad)) - a) / 2))
  const [ex, ey] = rad ? [grow(cx, cy), grow(cy, cx)] : [0, 0]
  const extent = `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="${ex}" t="${ey}" r="${ex}" b="${ey}"/>`
  const docPr = `<wp:docPr id="${d.id}" name="${d.graphic.name} ${d.id}"${d.descr ? ` descr="${escAttr(d.descr)}"` : ''}/>`
  const schema = d.graphic.uri === 'picture' ? 'http://schemas.openxmlformats.org/drawingml/2006/picture' : `http://schemas.microsoft.com/office/word/2010/${d.graphic.uri}`
  const graphic = `<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${schema}">${d.graphic.xml(d.id)}</a:graphicData></a:graphic>`
  const a = d.anchor
  if (!a) return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${extent}${docPr}${graphic}</wp:inline></w:drawing>`
  const pos = (tag: string, rel: string, align: string | undefined, off: number) =>
    `<wp:${tag} relativeFrom="${rel}">${align ? `<wp:align>${align}</wp:align>` : `<wp:posOffset>${Math.max(-2147483648, Math.min(2147483647, emu(off)))}</wp:posOffset>`}</wp:${tag}>`
  const wrap = a.wrap === 'none' ? '<wp:wrapNone/>' : a.wrap === 'topAndBottom' ? '<wp:wrapTopAndBottom/>' : `<wp:wrapSquare wrapText="${a.side ?? 'bothSides'}"/>`
  return (
    `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${Math.max(0, Math.min(0x7ffffff, a.z))}" ` +
    `behindDoc="${a.behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
    `${pos('positionH', a.relH, a.alignH, a.x)}${pos('positionV', a.relV, a.alignV, a.y)}${extent}${wrap}${docPr}${graphic}</wp:anchor></w:drawing>`
  )
}

const VML_NS = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"'

/**
 * The shape type of Word's plain-text WordArt. (Its textpath stands on the shape itself: a reader that takes the
 * first one finds the text.)
 */
const TEXT_PATH_TYPE =
  '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas>' +
  ['sum #0 0 10800', 'prod #0 2 1', 'sum 21600 0 @1', 'sum 0 0 @2', 'sum 21600 0 @3', 'if @0 @3 0', 'if @0 21600 @1', 'if @0 0 @2', 'if @0 @4 21600', 'mid @5 @6', 'mid @8 @5', 'mid @7 @8', 'mid @6 @7', 'sum @6 0 @5']
    .map((e) => `<v:f eqn="${e}"/>`)
    .join('') +
  '</v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/></v:shapetype>'

/**
 * A text watermark as Word writes it (VML), which Word goes on treating as one: the text, its font and color, how much
 * shows through, its turn and its place. `n` tells the watermarks of a document apart; `type`: the part has no shape
 * type yet.
 */
export function watermarkXml(s: ArtShape, f: Frame, a: Anchor, n: number, type: boolean): string {
  const pt = (v: number) => Math.round(v / 1270) / 10
  const rel = (v: string) => (v === 'column' || v === 'paragraph' || v === 'character' || v === 'line' ? 'text' : v)
  const pos = (axis: 'horizontal' | 'vertical', align: string | undefined, from: string) => `mso-position-${axis}:${align ?? 'absolute'};mso-position-${axis}-relative:${rel(from)}`
  const style =
    `position:absolute;margin-left:${a.alignH ? 0 : pt(f.x)}pt;margin-top:${a.alignV ? 0 : pt(f.y)}pt;width:${pt(f.cx)}pt;height:${pt(f.cy)}pt;` +
    `${f.rot ? `rotation:${Math.round(f.rot * 100) / 100};` : ''}z-index:-251657216;${pos('horizontal', a.alignH, a.relH)};${pos('vertical', a.alignV, a.relV)}`
  const opacity = Math.max(0, Math.min(1, s.props.fixed(P.fillOpacity, 1)))
  const font = s.props.str(P.gtextFont) ?? 'Arial'
  const text = (s.props.str(P.gtextUNICODE) ?? '').replace(/[\r\n]+$/, '')
  const fontStyle = `font-family:"${font.replace(/["';<>]/g, '')}";font-size:1pt${s.props.flag(0x00ff, 5, false) ? ';font-weight:bold' : ''}${s.props.flag(0x00ff, 4, false) ? ';font-style:italic' : ''}`
  return (
    `<w:pict ${VML_NS}>${type ? TEXT_PATH_TYPE : ''}` +
    `<v:shape id="PowerPlusWaterMarkObject${n}" o:spid="_x0000_s${2048 + n}" type="#_x0000_t136" style="${style}" o:allowincell="f" fillcolor="#${colors(s.props).fill}" stroked="f">` +
    `${opacity < 1 ? `<v:fill opacity="${Math.round(opacity * 1000) / 1000}"/>` : ''}<v:path textpathok="t"/>` +
    `<v:textpath on="t" fitshape="t" style="${escAttr(fontStyle)}" string="${escAttr(text)}"/><w10:wrap anchorx="${rel(a.relH) === 'text' ? 'text' : a.relH}" anchory="${rel(a.relV) === 'text' ? 'text' : a.relV}"/></v:shape></w:pict>`
  )
}
