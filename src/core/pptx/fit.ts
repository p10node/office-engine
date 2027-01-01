/**
 * What typing does to a shape that fits its text. A shape that grows to its text (`spAutoFit`) is given the size its
 * text takes: the side the text is anchored to stays where it is on the slide, and the groups around the shape go on
 * holding what they hold. Text that shrinks to fit its shape (`normAutofit`) is given the scale it needs.
 */
import { percentage } from '../color'
import { el, getAttr, isNode, kidOf, kidsOf, local, prefixOf, setAttr, setOrdered, type RChild, type RNode } from '../raw'
import { EMU_PER_PX } from '../units'
import { acrossOf } from './direction'
import { heightFor, widthFor } from './textframe'
import type { SlideEl, SlideModel, TextBody } from './types'

/**
 * The size a text takes (px), its insets included and not the margins of its shape's text rectangle, which go by the
 * size the shape gets. `w`: of a text whose lines do not wrap. `box`: the sides of the shape's box themselves (an Undo
 * to the text as the edit began).
 */
export interface TextSize {
  w?: number
  h?: number
  box?: boolean
  /** of text that shrinks to fit its shape: the step it needs, as [fontScale, lnSpcReduction] in shares (see `FIT_STEPS`) */
  shrink?: [number, number]
}

interface Frame {
  x: number
  y: number
  w: number
  h: number
  /** radians */
  rot: number
}
/** a 2 × 2 matrix: a b / c d */
type M2 = [number, number, number, number]
const mul = (m: M2, n: M2): M2 => [m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3], m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3]]
const at = (m: M2, x: number, y: number): [number, number] => [m[0] * x + m[1] * y, m[2] * x + m[3] * y]
const turn = (a: number): M2 => [Math.cos(a), -Math.sin(a), Math.sin(a), Math.cos(a)]

const n = (node: RNode | undefined, name: string) => Number(node && getAttr(node, name)) || 0
const put = (node: RNode, x: Record<string, number>) => Object.entries(x).forEach(([k, v]) => setAttr(node, k, String(Math.round(v))))

/** the transform of a shape, picture, line, frame or group (of what stands for its kind in a wrapped one) */
function xfrmOf(node: RNode): RNode | undefined {
  const l = local(node.q)
  if (l === 'AlternateContent') {
    const first = kidsOf(kidOf(node, 'Choice') ?? node)[0]
    return first && first !== node ? xfrmOf(first) : undefined
  }
  return kidOf(l === 'graphicFrame' ? node : kidOf(node, l === 'grpSp' ? 'grpSpPr' : 'spPr'), 'xfrm')
}

function frameOf(xfrm: RNode | undefined): Frame | undefined {
  const off = kidOf(xfrm, 'off')
  const ext = kidOf(xfrm, 'ext')
  return off && ext && { x: n(off, 'x'), y: n(off, 'y'), w: n(ext, 'cx'), h: n(ext, 'cy'), rot: (n(xfrm, 'rot') / 60000 / 180) * Math.PI }
}

/** left, top, right and bottom of what group `g` holds, turned things by the room they take */
function heldBy(g: RNode): number[] | undefined {
  const out = [Infinity, Infinity, -Infinity, -Infinity]
  for (const c of kidsOf(g)) {
    const f = frameOf(xfrmOf(c))
    if (!f || c === g) continue
    const [cos, sin] = [Math.abs(Math.cos(f.rot)), Math.abs(Math.sin(f.rot))]
    const [w, h] = [f.w * cos + f.h * sin, f.w * sin + f.h * cos]
    const [cx, cy] = [f.x + f.w / 2, f.y + f.h / 2]
    ;[cx - w / 2, cy - h / 2].forEach((v, i) => (out[i] = Math.min(out[i], v)))
    ;[cx + w / 2, cy + h / 2].forEach((v, i) => (out[i + 2] = Math.max(out[i + 2], v)))
  }
  return out[0] <= out[2] ? out : undefined
}

/** the groups `node` is in, the innermost first */
function groupsOf(nodes: RChild[], node: RNode): RNode[] | undefined {
  for (const c of nodes) {
    if (!isNode(c)) continue
    if (c === node) return []
    const inner = groupsOf(c.c, node)
    if (inner) return local(c.q) === 'grpSp' ? [...inner, c] : inner
  }
  return undefined
}

/** how a group places what it holds: scaled, flipped, then turned */
function placing(xfrm: RNode | undefined): M2 {
  const [ext, chExt, f] = [kidOf(xfrm, 'ext'), kidOf(xfrm, 'chExt'), frameOf(xfrm)]
  if (!f) return [1, 0, 0, 1]
  const sx = n(chExt, 'cx') ? n(ext, 'cx') / n(chExt, 'cx') : 1
  const sy = n(chExt, 'cy') ? n(ext, 'cy') / n(chExt, 'cy') : 1
  const flip = (k: string) => (getAttr(xfrm!, k) === '1' ? -1 : 1)
  return mul(turn(f.rot), [sx * flip('flipH'), 0, 0, sy * flip('flipV')])
}

/** gives group `g` the frame of what it holds, on the sides where that was its frame or now goes over it */
function holdAll(g: RNode, was: number[]) {
  const xfrm = xfrmOf(g)
  const f = frameOf(xfrm)
  const now = heldBy(g)
  const chOff = kidOf(xfrm, 'chOff')
  const chExt = kidOf(xfrm, 'chExt')
  if (!f || !now || !chOff || !n(chExt, 'cx') || !n(chExt, 'cy')) return
  const old = [n(chOff, 'x'), n(chOff, 'y'), n(chOff, 'x') + n(chExt, 'cx'), n(chOff, 'y') + n(chExt, 'cy')]
  // (a side nothing moved at stays as it is, also in a frame that is a little off)
  const side = old.map((v, i) => (now[i] === was[i] ? v : Math.abs(v - was[i]) < EMU_PER_PX ? now[i] : i < 2 ? Math.min(v, now[i]) : Math.max(v, now[i])))
  if (side.every((v, i) => v === old[i])) return
  const [w, h] = [side[2] - side[0], side[3] - side[1]]
  const [sx, sy] = [f.w / n(chExt, 'cx'), f.h / n(chExt, 'cy')]
  const [dx, dy] = at(placing(xfrm), (side[0] + side[2] - old[0] - old[2]) / 2, (side[1] + side[3] - old[1] - old[3]) / 2)
  put(chOff, { x: side[0], y: side[1] })
  put(chExt!, { cx: w, cy: h })
  put(kidOf(xfrm, 'ext')!, { cx: w * sx, cy: h * sy })
  put(kidOf(xfrm, 'off')!, { x: f.x + f.w / 2 + dx - (w * sx) / 2, y: f.y + f.h / 2 + dy - (h * sy) / 2 })
}

/** where the box of text `t` stays as it changes size: 0 its left / top, 1 its right / bottom, 0.5 its middle */
function held(t: TextBody): [number, number] {
  const algn = t.paras[0]?.algn
  return [t.anchorCtr || algn === 'center' ? 0.5 : algn === 'right' ? 1 : 0, t.anchor === 'ctr' ? 0.5 : t.anchor === 'b' ? 1 : 0]
}

/**
 * Sizes `shape`, the shape with id `sid` of the slide `nodes` (read as `model`), to its text. Nothing is done for a
 * shape that does not grow to its text, for vertical text or columns, for upright text in a shape on its side, and for a size it has. Where Office keeps the text in
 * less than the whole shape (an ellipse), the shape gets the size that gives the text its room. Returns whether it changed.
 */
export function fitToText(nodes: RChild[], shape: RNode, model: SlideModel, sid: number, size: TextSize): boolean {
  const drawn = model.els.find((e): e is Extract<SlideEl, { t: 'shape' }> => e.t === 'shape' && e.sid === sid)
  const text = drawn?.text
  if (!drawn || !text || text.autofit !== 'shape' || text.vert || (text.upright && acrossOf(drawn.box.rot).side) || (text.cols && text.cols.n > 1)) return false
  const { box } = drawn
  const good = (v: unknown): v is number => typeof v === 'number' && v > 0 && v < 1e6
  // (the size comes from the client: what is not a number is none)
  const need = { w: !text.wrap && good(size.w) ? size.w : undefined, h: good(size.h) ? size.h : undefined }
  let [w, h] = [box.w, box.h]
  if (size.box) [w, h] = [need.w ?? box.w, need.h ?? box.h]
  // the width of lines that do not wrap goes by the height of the box, and the height by the width
  else
    for (let i = 0; i < 8; i++) {
      const nw = need.w === undefined ? box.w : (widthFor(drawn, h, need.w) ?? box.w)
      const nh = need.h === undefined ? box.h : (heightFor(drawn, nw, need.h) ?? box.h)
      const done = Math.abs(nw - w) < 0.05 && Math.abs(nh - h) < 0.05
      ;[w, h] = [nw, nh]
      if (done) break
    }
  if (Math.abs(w - box.w) <= 0.5) w = box.w
  if (Math.abs(h - box.h) <= 0.5) h = box.h
  if (h === box.h && w === box.w) return false
  const groups = groupsOf(nodes, shape) ?? []
  const pr = kidOf(shape, 'spPr')
  if (!pr) return false
  let xfrm = kidOf(pr, 'xfrm')
  if (!frameOf(xfrm)) {
    // (a placeholder where its layout puts it: it gets a place of its own)
    if (groups.length) return false
    const A = prefixOf(kidOf(kidOf(shape, 'txBody'), 'bodyPr')?.q ?? 'a:x')
    if (xfrm) pr.c.splice(pr.c.indexOf(xfrm), 1)
    xfrm = el(`${A}xfrm`, {}, [el(`${A}off`), el(`${A}ext`)])
    put(kidsOf(xfrm)[0], { x: box.x * EMU_PER_PX, y: box.y * EMU_PER_PX })
    put(kidsOf(xfrm)[1], { cx: box.w * EMU_PER_PX, cy: box.h * EMU_PER_PX })
    if (box.rot) put(xfrm, { rot: box.rot * 60000 })
    if (box.flipH) setAttr(xfrm, 'flipH', '1')
    if (box.flipV) setAttr(xfrm, 'flipV', '1')
    pr.c.unshift(xfrm)
    pr.self = false
  }
  const f = frameOf(xfrm)!
  const was = groups.map(heldBy)
  // on the slide, the middle moves away from the side that stays; said in the place the shape's groups give it
  // (of a shape flipped vertically the text is upside down, as is text that stands in a shape on its head: its sides are
  // the opposite ones of the shape)
  const [hx, hy] = held(text).map((v) => ((text.upright ? acrossOf(box.rot).over : box.flipV) ? 1 - v : v))
  const [dx, dy] = at(turn(((box.rot ?? 0) * Math.PI) / 180), (0.5 - hx) * (w - box.w), (0.5 - hy) * (h - box.h))
  const m = groups.reduce<M2>((k, g) => mul(placing(xfrmOf(g)), k), [EMU_PER_PX ** -1, 0, 0, EMU_PER_PX ** -1])
  const det = m[0] * m[3] - m[1] * m[2]
  if (!det) return false
  const [mx, my] = at([m[3] / det, -m[1] / det, -m[2] / det, m[0] / det], dx, dy)
  const cx = box.w ? (f.w * w) / box.w : w * EMU_PER_PX
  const cy = box.h ? (f.h * h) / box.h : h * EMU_PER_PX
  put(kidOf(xfrm, 'ext')!, { cx, cy })
  put(kidOf(xfrm, 'off')!, { x: f.x + f.w / 2 + mx - cx / 2, y: f.y + f.h / 2 + my - cy / 2 })
  groups.forEach((g, i) => was[i] && holdAll(g, was[i]))
  return true
}

/**
 * Writes the scale `size.shrink` of text that shrinks to fit its shape (`normAutofit`) into the shape's own body
 * properties, unless the text is drawn by it already. Returns whether it did. `strict`: as such a file has it.
 */
export function shrinkText(shape: RNode, model: SlideModel, sid: number, size: TextSize, strict: boolean): boolean {
  const text = model.els.find((e): e is Extract<SlideEl, { t: 'shape' }> => e.t === 'shape' && e.sid === sid)?.text
  const [scale, reduce] = Array.isArray(size.shrink) ? size.shrink : []
  // (the numbers come from the client: what is not a share is none)
  if (text?.autofit !== 'norm' || !(scale! >= 0.01 && scale! <= 1) || !(reduce! >= 0 && reduce! < 1)) return false
  if (Math.abs(scale! - (text.fontScale ?? 1)) < 1e-4 && Math.abs(reduce! - (text.lnReduce ?? 0)) < 1e-4) return false
  const body = kidOf(kidOf(shape, 'txBody'), 'bodyPr')
  if (!body) return false
  const A = prefixOf(body.q)
  const fit = el(`${A}normAutofit`, {
    ...(scale! < 1 ? { fontScale: percentage(scale!, strict) } : {}),
    ...(reduce! > 0 ? { lnSpcReduction: percentage(reduce!, strict) } : {}),
  })
  body.c = body.c.filter((c) => !(isNode(c) && /^(noAutofit|normAutofit|spAutoFit)$/.test(local(c.q))))
  setOrdered(body, fit, 'normAutofit', ['prstTxWarp', 'noAutofit', 'normAutofit', 'spAutoFit', 'scene3d', 'sp3d', 'flatTx', 'extLst'])
  return true
}
