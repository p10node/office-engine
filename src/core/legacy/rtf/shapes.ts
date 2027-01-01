/**
 * The drawings of an RTF file: `\shp` and `\shpgrp` shapes and pictures. RTF names the OfficeArt properties of the
 * binary formats (`{\sp{\sn fillType}{\sv 7}}`), so a shape is put into the same description and written by the same
 * functions as one of a .doc.
 */
import { isLineType } from '../art/geometry'
import { rotationOf, turned } from '../art/paint'
import { P, Props, type Prop } from '../art/props'
import { drawable, drawingXml, frameOf, groupGraphic, isHidden, isInline, isWordArt, placed, shapeGraphic, watermarkXml, type Anchor, type ArtShape, type Content, type Graphic } from '../art/word'
import type { Shape, Story } from './model'
import type { Image } from './pictures'
import type { RtfReader } from './reader'
import { D_STORY } from './text'

const EMU = 635

/** properties that are numbers; of these, the signed ones */
const NUMBERS = [
  'rotation', 'dxTextLeft', 'dyTextTop', 'dxTextRight', 'dyTextBottom', 'anchorText', 'txflTextFlow', 'cropFromTop', 'cropFromBottom', 'cropFromLeft',
  'cropFromRight', 'pictureContrast', 'pictureBrightness', 'geoLeft', 'geoTop', 'geoRight', 'geoBottom', 'shapePath', 'adjustValue', 'fillType', 'fillColor',
  'fillOpacity', 'fillBackColor', 'fillBackOpacity', 'fillAngle', 'fillFocus', 'fillToLeft', 'fillToTop', 'fillToRight', 'fillToBottom', 'lineColor', 'lineOpacity', 'lineBackColor', 'shadowColor', 'lineWidth', 'lineStyle',
  'lineDashing', 'lineStartArrowhead', 'lineEndArrowhead', 'lineStartArrowWidth', 'lineStartArrowLength', 'lineEndArrowWidth', 'lineEndArrowLength',
  'posh', 'posrelh', 'posv', 'posrelv', 'pctHR', 'alignHR', 'dxHeightHR', 'dxWidthHR',
] as const
const SIGNED = new Set<string>(['rotation', 'cropFromTop', 'cropFromBottom', 'cropFromLeft', 'cropFromRight', 'pictureBrightness', 'geoLeft', 'geoTop', 'geoRight', 'geoBottom', 'shapePath', 'adjustValue', 'fillAngle', 'fillFocus'])
const IDS: [string, number][] = NUMBERS.map((n) => [n, P[n]])
IDS.push(['WrapText', P.wrapText])
// (the further adjust values: adjust2Value … adjust8Value)
for (let k = 2; k <= 8; k++) {
  IDS.push([`adjust${k}Value`, P.adjustValue + k - 1])
  SIGNED.add(`adjust${k}Value`)
}

/** boolean properties: the set that holds each, and its bit */
const BOOLEANS: [string, number, number][] = [
  ['pictureGray', P.pictureBooleans, 2], ['pictureBiLevel', P.pictureBooleans, 1], ['fUseShapeAnchor', P.fillBooleans, 5],
  ['fFilled', P.fillBooleans, 4], ['fLine', P.lineBooleans, 3], ['fHidden', P.groupBooleans, 1], ['fBehindDocument', P.groupBooleans, 5],
  ['fHorizRule', P.groupBooleans, 11], ['fPseudoInline', P.layoutBooleans, 0], ['fFitShapeToText', P.textBooleans, 1], ['gtextFBold', 0x00ff, 5], ['gtextFItalic', 0x00ff, 4],
]

const STRINGS: [string, number][] = [['gtextUNICODE', P.gtextUNICODE], ['gtextFont', P.gtextFont], ['wzDescription', P.description]]

/** the points of a freeform: the format's description says the first, Word writes the second */
const POINTS = ['pVertices', 'pVerticies']
/** array properties */
const ARRAYS: [string, number][] = [
  ...POINTS.map((name): [string, number] => [name, P.pVertices]), ['pSegmentInfo', P.pSegmentInfo], ['pGuides', P.pGuides], ['pInscribe', P.pInscribe], ['fillShadeColors', P.fillShadeColors],
]

const utf16 = (s: string) => {
  const out = new Uint8Array(s.length * 2)
  for (let i = 0; i < s.length; i++) {
    out[2 * i] = s.charCodeAt(i) & 0xff
    out[2 * i + 1] = s.charCodeAt(i) >> 8
  }
  return out
}

/** bytes in hexadecimal */
const bytes = (hex: string) => Uint8Array.from({ length: hex.length >> 1 }, (_, i) => parseInt(hex.substr(2 * i, 2), 16))

/**
 * An array property, written `size;count;element;element…` with a pair as `(a,b)`, as the bytes the binary formats
 * hold: a header (count, count, element size) and the elements. Elements that are neither numbers nor pairs Word
 * writes as those bytes, in hexadecimal.
 */
function array(v: string): Uint8Array | undefined {
  const [sizeText, , ...elems] = v.split(';')
  if (elems.length === 1 && /^[0-9a-f]{12,}$/i.test(elems[0])) return bytes(elems[0])
  const size = Number(sizeText)
  if (size !== 2 && size !== 4 && size !== 8) return undefined
  const n = Math.min(0xffff, elems.length)
  const out = new Uint8Array(6 + n * size)
  const dv = new DataView(out.buffer)
  dv.setUint16(0, n, true)
  dv.setUint16(2, n, true)
  dv.setUint16(4, size, true)
  for (let i = 0; i < n; i++) {
    const [a, b] = elems[i].replace(/[()]/g, '').split(',').map((x) => Number(x) || 0)
    const at = 6 + i * size
    if (size === 2) dv.setUint16(at, a, true)
    else if (size === 4) {
      dv.setInt16(at, a, true)
      dv.setInt16(at + 2, b ?? 0, true)
    } else {
      dv.setInt32(at, a, true)
      dv.setInt32(at + 4, b ?? 0, true)
    }
  }
  return out
}

/** the named properties of a shape or picture → its description; `spt`: the shape type when the file says none */
export function artShape(named: Map<string, string>, spt: number): ArtShape {
  const map = new Map<number, Prop>()
  for (const [name, id] of IDS) {
    const v = named.get(name)
    const n = v === undefined || v === '' ? NaN : Number(v)
    if (!Number.isFinite(n) || n > 0xffffffff || n < (SIGNED.has(name) ? -0x80000000 : 0)) continue
    map.set(id, { value: n >>> 0 })
  }
  for (const [name, id, bit] of BOOLEANS) {
    const v = named.get(name)
    if (v === undefined) continue
    const set = map.get(id)?.value ?? 0
    map.set(id, { value: (set | (1 << (bit + 16)) | (v === '0' ? 0 : 1 << bit)) >>> 0 })
  }
  for (const [name, id] of STRINGS) {
    const v = named.get(name)
    if (v) map.set(id, { value: 0, complex: utf16(v) })
  }
  for (const [name, id] of ARRAYS) {
    const v = named.get(name)
    const complex = v ? array(v) : undefined
    if (complex) map.set(id, { value: 0, complex })
  }
  const metro = named.get('metroBlob')
  if (metro) map.set(P.metroBlob, { value: 0, complex: bytes(metro) })
  const type = Number(named.get('shapeType') ?? spt)
  // (a shape in a group has the names of its flips with `Rel`)
  const flip = (axis: string) => named.get(`fFlip${axis}`) === '1' || named.get(`fRelFlip${axis}`) === '1'
  return { spt: Number.isInteger(type) && type >= 0 && type < 0x1000 ? type : spt, flipH: flip('H'), flipV: flip('V'), props: new Props(map) }
}

const describe = (s: ArtShape) => s.props.str(P.description) || undefined

/** puts inline content where the shape stands */
function emit(r: RtfReader, story: Story, run: string) {
  if (r.st.dest === D_STORY && r.st.story === story) r.item(run)
  else {
    r.flushRun()
    story.items.push({ xml: run })
  }
}

/** a picture's crop from `\piccrop…` */
const cropXml = (img: Image) => (img.crop ? `<a:srcRect l="${img.crop.l}" t="${img.crop.t}" r="${img.crop.r}" b="${img.crop.b}"/>` : '')
const hasCrop = (p: Props) => p.has(P.cropFromTop) || p.has(P.cropFromBottom) || p.has(P.cropFromLeft) || p.has(P.cropFromRight)

/** the shape's picture as the content of its graphic */
function pictureContent(r: RtfReader, story: Story, s: ArtShape, img: Image): Content {
  return { picture: story.part.rel('image', 'media/' + r.media.name(img)), crop: hasCrop(s.props) ? undefined : cropXml(img) }
}

/** an inline picture (`\pict`), with the properties of its `\picprop` */
export function inlinePicture(r: RtfReader, story: Story, img: Image, named: Map<string, string> | undefined) {
  const s = artShape(named ?? new Map(), 75)
  const f = frameOf(s, 0, 0, 0, 0)
  const size = { x: 0, y: 0, cx: img.w * EMU, cy: img.h * EMU, rot: f.rot }
  const graphic = shapeGraphic({ ...s, spt: 75 }, size, pictureContent(r, story, s, img))!
  emit(r, story, `<w:r>${drawingXml({ id: r.media.id(), cx: size.cx, cy: size.cy, rot: size.rot, graphic, descr: describe(s) })}</w:r>`)
}

/** the description of a shape of the file */
function shapeOf(sh: Shape): ArtShape {
  // (without a shape type: a picture, a text box, else no shape in particular)
  return artShape(sh.props, sh.img ? 75 : sh.txt !== undefined ? 202 : 0)
}

/**
 * The description of a shape that others are in, made once: each of them asks for it, and a group may have thousands
 * of shapes and a geometry of thousands of points.
 */
const artOf = (sh: Shape): ArtShape => (sh.art ??= shapeOf(sh))

/** whether a shape shows: then `\shprslt`, what stands for it in a reader without shapes, is not read */
export function shows(sh: Shape): boolean {
  if (sh.img || sh.txt !== undefined || sh.shown) return true
  if (sh.group) return false
  // (once: a shape may have any number of `\shprslt`)
  return (sh.show ??= visible(sh))
}

function visible(sh: Shape): boolean {
  const s = shapeOf(sh)
  if (!isWordArt(s) && !drawable(s)) return false
  return isHidden(s.props) || !!shapeGraphic(s, { x: 0, y: 0, cx: 1, cy: 1 })
}

type Box = { l: number; t: number; r: number; b: number }

/** where a shape stands, in twips: its own `\shpleft`…, or its share of its group's area (undefined: not said) */
function boxOf(sh: Shape): Box | undefined {
  if (sh.box !== undefined) return sh.box ?? undefined
  let box: Box | undefined
  const parent = sh.parent
  if (!parent) {
    box = sh.r - sh.l > 0 || sh.b - sh.t > 0 ? { l: sh.l, t: sh.t, r: sh.r, b: sh.b } : undefined
    // a group in the line that is turned by about 90 degrees: the file has the turned box, its shapes stand in the
    // box it has before the turn
    if (box && sh.group) {
      const s = artOf(sh)
      if (isInline(s.props) && turned(rotationOf(s.props))) box = unturned(box)
    }
  }
  else {
    const at = boxOf(parent)
    const num = (of: Shape, name: string) => {
      const v = of.props.get(name)
      // (a longer text is no coordinate, and the group's are read for each of its shapes)
      return v === undefined || v.length > 32 ? NaN : Number(v)
    }
    const [gl, gt, gr, gb] = ['groupLeft', 'groupTop', 'groupRight', 'groupBottom'].map((n) => num(parent, n))
    const [l, t, r, b] = ['relLeft', 'relTop', 'relRight', 'relBottom'].map((n) => num(sh, n))
    if (at && gr - gl && gb - gt) {
      const sx = (at.r - at.l) / (gr - gl)
      const sy = (at.b - at.t) / (gb - gt)
      const mapped = { l: at.l + (l - gl) * sx, t: at.t + (t - gt) * sy, r: at.l + (r - gl) * sx, b: at.t + (b - gt) * sy }
      if (Object.values(mapped).every(Number.isFinite)) box = mapped
    }
  }
  sh.box = box ?? null
  return box
}

/** a box with its width and height changed over, around the same middle */
const unturned = ({ l, t, r, b }: Box): Box => {
  const [x, y, w, h] = [(l + r) / 2, (t + b) / 2, r - l, b - t]
  return { l: x - h / 2, t: y - w / 2, r: x + h / 2, b: y + w / 2 }
}

const REL_H = ['margin', 'page', 'column', 'character']
const REL_V = ['margin', 'page', 'paragraph', 'line']
const SIDE = ['bothSides', 'left', 'right', 'largest']

/** where the shape `sh` (the shape itself, or the group it is in) is anchored */
function anchorOf(sh: Shape, s: ArtShape): Anchor {
  const behind = sh.behind || s.props.flag(P.groupBooleans, 5, false)
  const wr = sh.wr ?? 2
  const anchor = placed(s.props, {
    relH: 'column',
    relV: 'paragraph',
    x: 0,
    y: 0,
    wrap: behind || wr === 3 ? 'none' : wr === 1 ? 'topAndBottom' : 'square',
    side: SIDE[sh.wrk ?? 0],
    behind,
    z: sh.z,
  })
  // (\shpbxpage and the like win over the properties)
  return { ...anchor, relH: sh.relH ?? REL_H[s.props.num(P.posrelh, 2)] ?? 'column', relV: sh.relV ?? REL_V[s.props.num(P.posrelv, 2)] ?? 'paragraph' }
}

/** the end of a `\shp` or `\shpgrp`: writes what it shows */
export function shapeEnd(r: RtfReader, sh: Shape) {
  const story = sh.story
  const parent = sh.parent
  if (!story) return
  if (sh.group && !sh.img && sh.txt === undefined) {
    if (sh.shown && parent) parent.shown = true
    // a group in the line (a drawing canvas): its shapes are one drawing
    if (sh.children?.length) {
      const box = boxOf(sh)!
      const [cx, cy] = [(box.r - box.l) * EMU, (box.b - box.t) * EMU]
      const g = artOf(sh)
      const turn = { rot: rotationOf(g.props), flipH: g.flipH, flipV: g.flipV }
      const id = r.media.id()
      emit(r, story, `<w:r>${drawingXml({ id, cx, cy, rot: turn.rot, graphic: groupGraphic(sh.children, Math.round(cx), Math.round(cy), turn) })}</w:r>`)
    }
    return
  }
  const s = shapeOf(sh)
  // (a picture frame whose picture cannot be read, a control: `\shprslt` stands for them)
  if (!sh.img && sh.txt === undefined && !isWordArt(s) && !drawable(s)) {
    // (one without a type and without points shows nothing anywhere)
    if (!sh.result && !isHidden(s.props) && (s.spt !== 0 || POINTS.some((name) => sh.props.has(name)))) r.lostShapes = true
    return
  }
  // (a hidden shape with a text or a picture is kept, as it always was)
  if (isHidden(s.props) && !sh.img && sh.txt === undefined) return
  let top = sh
  while (top.parent) top = top.parent
  const topShape = top === sh ? s : artOf(top)
  if (top !== sh && isHidden(topShape.props) && !sh.img && sh.txt === undefined) return

  const box = boxOf(sh)
  const line = isLineType(s.spt)
  let w = box ? box.r - box.l : 0
  let h = box ? box.b - box.t : 0
  // (a line may be flat)
  if (!box || (!line && !(w > 0))) w = sh.img?.w ?? 1440
  if (!box || (!line && !(h > 0))) h = sh.img?.h ?? 720

  const content: Content = sh.img ? pictureContent(r, story, s, sh.img) : { outlines: r.outlines }
  if (!sh.img) {
    const fill = sh.fillImg
    if (fill && s.props.num(P.fillType, 0) >= 1 && s.props.num(P.fillType, 0) <= 3) content.fill = () => story.part.rel('image', 'media/' + r.media.name(fill))
    if (sh.txt !== undefined) content.body = sh.txt
  }

  const inline = isInline(topShape.props)
  const anchored = parent ? !!box && !inline : !inline
  let anchor = anchored ? anchorOf(top, topShape) : undefined
  // (an alignment is the whole group's: each of its shapes stands at its own offset)
  if (anchor && parent) anchor = { ...anchor, alignH: undefined, alignV: undefined }
  // (as it always was, a shape without text or picture takes no room in the views; the document keeps it)
  content.bare = !sh.img && sh.txt === undefined
  const x = box?.l ?? sh.l
  const y = box?.t ?? sh.t

  // a shape in a group that stands in the line: gathered, and written with the group
  const grouped = !!parent && !!box && inline && !!boxOf(top)
  const origin = grouped ? boxOf(top)! : { l: 0, t: 0 }
  const f = frameOf(s, (x - origin.l) * EMU, (y - origin.t) * EMU, w * EMU, h * EMU)

  if (anchor && story.kind === 'hdr' && anchor.behind && isWordArt(s) && sh.txt === undefined) {
    if (parent) parent.shown = true
    const type = !r.typedParts.has(story.part)
    r.typedParts.add(story.part)
    emit(r, story, `<w:r>${watermarkXml(s, f, anchor, ++r.watermarks, type)}</w:r>`)
    return
  }
  const graphic: Graphic | undefined = shapeGraphic(s, f, content, grouped)
  if (!graphic) return
  if (parent) parent.shown = true
  if (grouped) {
    const list = (top.children ??= [])
    list.push(graphic.xml(r.media.id()))
    return
  }
  // (a picture and a text box in the line keep their size before the turn)
  const size = !anchor && !box && turned(f.rot ?? 0) ? { cx: f.cy, cy: f.cx } : f
  emit(r, story, `<w:r>${drawingXml({ id: r.media.id(), cx: size.cx, cy: size.cy, rot: f.rot, graphic, descr: describe(s), anchor: anchor && { ...anchor, x: f.x, y: f.y } })}</w:r>`)
}
