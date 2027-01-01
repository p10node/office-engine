/**
 * The shapes of a slide as its commands see them: which can be selected, where each stands, and what a command on
 * several of them writes. Shapes are told by `top`, the id of the slide-level element (a group is one).
 */
import type { Box, ShapeOp, SlideModel } from '../../core/pptx/types'

interface Shapes {
  /** in drawing order */
  tops: number[]
  boxes: Map<number, Box>
}

const read = new WeakMap<SlideModel, Shapes>()

/** once per slide as read: a slide may hold hundreds of shapes, and every one of them asks */
function shapesOf(model: SlideModel): Shapes {
  let out = read.get(model)
  if (out) return out
  const held = new Map<number, Box[]>()
  const seen = new Set<number>()
  for (const e of model.els) {
    if (e.top === undefined) continue
    const list = held.get(e.top)
    if (list) list.push(e.box)
    else held.set(e.top, [e.box])
    // (a shape kept only for the click of a slide show is not there to be selected)
    if (!(e.t === 'shape' && e.unseen)) seen.add(e.top)
  }
  const boxes = new Map<number, Box>()
  for (const [top, list] of held) {
    // a group: its own frame, turned as the group is (not the boxes of what it holds, put together)
    boxes.set(top, model.groups?.[top] ?? (list.length === 1 ? list[0] : bounds(list)))
  }
  read.set(model, (out = { tops: [...held.keys()].filter((t) => seen.has(t)), boxes }))
  return out
}

/** the shapes that can be selected, in drawing order */
export const topsOf = (model: SlideModel | undefined): number[] => (model ? shapesOf(model).tops : [])

/** where shape `top` stands, with its own turn and flips */
export const boxOf = (model: SlideModel | undefined, top: number): Box | undefined => (model ? shapesOf(model).boxes.get(top) : undefined)

/** what a command goes to: those of the selected shapes that the slide still has, in drawing order */
export function targetsOf(model: SlideModel | undefined, picked: readonly number[]): number[] {
  const want = new Set(picked)
  return topsOf(model).filter((t) => want.has(t))
}

/** the upright rectangle around a box as it is turned */
export function extentOf(b: Box): Box {
  if (!b.rot) return { x: b.x, y: b.y, w: b.w, h: b.h }
  const r = (b.rot * Math.PI) / 180
  const w = Math.abs(b.w * Math.cos(r)) + Math.abs(b.h * Math.sin(r))
  const h = Math.abs(b.w * Math.sin(r)) + Math.abs(b.h * Math.cos(r))
  return { x: b.x + (b.w - w) / 2, y: b.y + (b.h - h) / 2, w, h }
}

/** the upright rectangle around all of them */
export function bounds(boxes: Box[]): Box {
  const all = boxes.map(extentOf)
  const x = Math.min(...all.map((b) => b.x))
  const y = Math.min(...all.map((b) => b.y))
  return { x, y, w: Math.max(...all.map((b) => b.x + b.w)) - x, h: Math.max(...all.map((b) => b.y + b.h)) - y }
}

/** the shapes that lie wholly in the rectangle `r`; `at`: where each stands, when that is not as the model says */
export function shapesIn(model: SlideModel | undefined, r: Box, at = (top: number) => boxOf(model, top)): number[] {
  // (a hair's breadth: sizes come from EMU)
  const e = 0.01
  return topsOf(model).filter((t) => {
    const b = extentOf(at(t)!)
    return b.x >= r.x - e && b.y >= r.y - e && b.x + b.w <= r.x + r.w + e && b.y + b.h <= r.y + r.h + e
  })
}

/** whether all of them may go into one group, as far as the slide as read says: PowerPoint takes no table and no placeholder */
export function canGroup(model: SlideModel | undefined, tops: number[]): boolean {
  return tops.length > 1 && !model!.els.some((e) => e.top !== undefined && tops.includes(e.top) && (e.t === 'table' ? !model!.groups?.[e.top] : e.t === 'shape' && !!e.text?.ph))
}

/** those of them that are groups, and can be taken apart */
export const groupsIn = (model: SlideModel | undefined, tops: number[]): number[] => tops.filter((t) => !!model?.groups?.[t] && !model.wrapped?.includes(t))

export type AlignTo = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom'

/** the boxes aligned by what is seen of each (turned as it is): several to one another, one alone to `slide` */
export function aligned(boxes: Box[], to: AlignTo, slide: Box): Box[] {
  const within = boxes.length > 1 ? bounds(boxes) : slide
  return boxes.map((b) => {
    const e = extentOf(b)
    if (to === 'left') return { ...b, x: b.x + within.x - e.x }
    if (to === 'center') return { ...b, x: b.x + within.x + within.w / 2 - e.x - e.w / 2 }
    if (to === 'right') return { ...b, x: b.x + within.x + within.w - e.x - e.w }
    if (to === 'top') return { ...b, y: b.y + within.y - e.y }
    if (to === 'middle') return { ...b, y: b.y + within.y + within.h / 2 - e.y - e.h / 2 }
    return { ...b, y: b.y + within.y + within.h - e.y - e.h }
  })
}

/**
 * The boxes with equal gaps between them along one side (they overlap equally where there is no room), in the order of
 * their centers, as in PowerPoint; the first and the last stay.
 */
export function distributed(boxes: Box[], side: 'x' | 'y'): Box[] {
  if (boxes.length < 3) return boxes
  const size = side === 'x' ? 'w' : 'h'
  const center = (e: Box) => e[side] + e[size] / 2
  const all = boxes.map((b, i) => ({ i, e: extentOf(b) })).sort((a, b) => center(a.e) - center(b.e))
  const last = all[all.length - 1].e
  const gap = (last[side] + last[size] - all[0].e[side] - all.reduce((n, x) => n + x.e[size], 0)) / (all.length - 1)
  const out = [...boxes]
  let at = all[0].e[side]
  for (const { i, e } of all) {
    out[i] = { ...boxes[i], [side]: boxes[i][side] + at - e[side] }
    at += e[size] + gap
  }
  return out
}

export type Arrange = 'front' | 'forward' | 'backward' | 'back'

/**
 * A change of the drawing order for the shapes `tops` (in drawing order), which keep their order among themselves. One
 * step forward or backward: a shape with nothing but selected ones beyond it has nowhere to go.
 */
export function orderOps(model: SlideModel | undefined, tops: number[], to: Arrange): ShapeOp[] {
  // (to the front from the lowest up, to the back from the highest down; a step, from the end it goes to)
  const list = to === 'front' || to === 'backward' ? [...tops] : [...tops].reverse()
  let stuck = 0
  const all = topsOf(model)
  if (to === 'forward') while (stuck < list.length && list[stuck] === all[all.length - 1 - stuck]) stuck++
  if (to === 'backward') while (stuck < list.length && list[stuck] === all[stuck]) stuck++
  return list.slice(stuck).map((top) => ({ op: 'order', top, to }))
}

export type Handle = 'n' | 's' | 'e' | 'w' | 'ne' | 'nw' | 'se' | 'sw'

/** a movement on the slide as it is along the axes of a box turned by `rot` degrees */
export function alongBox(rot: number | undefined, dx: number, dy: number): [number, number] {
  const r = ((rot ?? 0) * Math.PI) / 180
  return [dx * Math.cos(r) + dy * Math.sin(r), dy * Math.cos(r) - dx * Math.sin(r)]
}

/**
 * The box `b` with its `handle` moved by (`dx`, `dy`) along its own axes: the side or corner across from the handle
 * stays where it is on the slide. `keep`: a corner keeps the proportions. A handle taken past the other side flips the
 * box, where `flips` (a graphic frame has no flips: it stops short).
 */
export function resizeBox(b: Box, handle: Handle, dx: number, dy: number, keep: boolean, flips: boolean): Box {
  const sx = handle.includes('e') ? 1 : handle.includes('w') ? -1 : 0
  const sy = handle.includes('s') ? 1 : handle.includes('n') ? -1 : 0
  // (signed: below zero, the handle is past the other side)
  let w = b.w + sx * dx
  let h = b.h + sy * dy
  if (keep && sx && sy && b.w && b.h) {
    const k = Math.max(Math.abs(w) / b.w, Math.abs(h) / b.h)
    w = (w < 0 ? -k : k) * b.w
    h = (h < 0 ? -k : k) * b.h
  } else if (keep && sx && sy && (b.w || b.h)) {
    // (a level line stays level, an upright one upright)
    if (!b.h) h = 0
    else w = 0
  }
  if (!flips) {
    if (sx) w = Math.max(4, w)
    if (sy) h = Math.max(4, h)
  }
  const r = ((b.rot ?? 0) * Math.PI) / 180
  // where the point that stays is, from the centre it is turned about, and where the new centre is from that point
  const ax = (-sx * b.w) / 2
  const ay = (-sy * b.h) / 2
  const cx = b.x + b.w / 2 + (ax - (-sx * w) / 2) * Math.cos(r) - (ay - (-sy * h) / 2) * Math.sin(r)
  const cy = b.y + b.h / 2 + (ax - (-sx * w) / 2) * Math.sin(r) + (ay - (-sy * h) / 2) * Math.cos(r)
  // (no side gets shorter than a pixel, but the one of a level or an upright line that is not pulled out of it)
  const wide = sx && Math.abs(w - b.w) > 1e-6 ? Math.max(1, Math.abs(w)) : b.w
  const high = sy && Math.abs(h - b.h) > 1e-6 ? Math.max(1, Math.abs(h)) : b.h
  const out: Box = { ...b, x: cx - wide / 2, y: cy - high / 2, w: wide, h: high }
  if (sx && w < 0) out.flipH = !b.flipH
  if (sy && h < 0) out.flipV = !b.flipV
  return out
}

/**
 * `b` as it is seen in a mirror: a shape is flipped first and turned after that, so what is turned one way is turned as
 * far the other way (PowerPoint saves 270° for 90°). A group too: what it holds goes with it.
 */
export const flipBox = (b: Box, side: 'flipH' | 'flipV'): Box => ({ ...b, [side]: !b[side], ...(b.rot ? { rot: (360 - (b.rot % 360)) % 360 } : {}) })

/** `b` turned on by `by` degrees, in whole degrees, or in steps of `step` of them */
export function turnBox(b: Box, by: number, step = 1): Box {
  const rot = (Math.round(((b.rot ?? 0) + by) / step) * step) % 360
  return { ...b, rot: (rot + 360) % 360 }
}
