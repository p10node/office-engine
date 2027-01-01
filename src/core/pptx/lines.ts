/**
 * How a line of a slide (`a:ln`) is drawn: where it lies about the outline, its dashes, caps and corners, its ends, which
 * it stops short under, and compound lines (`cmpd`): the lines of one outline side by side. The screen and the PDF draw
 * what `outlineInks` says.
 */
import type { Seg } from '../draw/types'
import { subpaths } from './geometry'
import type { EndSize, Stroke } from './types'

/** for each line of a kind: its width and how far off the outline it runs, as parts of the line's whole width */
const COMPOUND: Record<string, [w: number, off: number][]> = Object.assign(Object.create(null), {
  dbl: [[1 / 3, 1 / 3], [1 / 3, -1 / 3]],
  thickThin: [[3 / 5, 1 / 5], [1 / 5, -2 / 5]],
  thinThick: [[1 / 5, 2 / 5], [3 / 5, -1 / 5]],
  tri: [[1 / 6, 5 / 12], [1 / 3, 0], [1 / 6, -5 / 12]],
})

/** what the gradient of the line `s` of a `w` × `h` box spans: the box with the line on it, inside it or outside */
export function lineArea(s: Stroke, w: number, h: number, place?: 'in' | 'out') {
  const out = place === 'in' ? 0 : place === 'out' ? s.w : s.w / 2
  return { x: -out, y: -out, w: w + 2 * out, h: h + 2 * out }
}

export const isCompound = (cmpd: string | undefined): boolean => !!cmpd && cmpd in COMPOUND

type Pt = { x: number; y: number }

/** an outline as polylines: curves in 16 steps, longer ones in more (so that none is seen: less than 0.1 px off) */
function flatten(d: Seg[]): { pts: Pt[]; closed: boolean }[] {
  const out: { pts: Pt[]; closed: boolean }[] = []
  let cur: { pts: Pt[]; closed: boolean } | undefined
  const add = (p: Pt) => {
    const last = cur!.pts[cur!.pts.length - 1]
    if (!last || Math.hypot(p.x - last.x, p.y - last.y) > 1e-6) cur!.pts.push(p)
  }
  for (const s of d) {
    if (s.k === 'M') out.push((cur = { pts: [{ x: s.x, y: s.y }], closed: false }))
    else if (!cur) continue
    else if (s.k === 'L') add({ x: s.x, y: s.y })
    else if (s.k === 'C') {
      const a = cur.pts[cur.pts.length - 1]
      const long = Math.hypot(s.x1 - a.x, s.y1 - a.y) + Math.hypot(s.x2 - s.x1, s.y2 - s.y1) + Math.hypot(s.x - s.x2, s.y - s.y2)
      const steps = Math.min(128, Math.max(16, Math.ceil(1.5 * Math.sqrt(long)))) || 16
      for (let i = 1; i <= steps; i++) {
        const t = i / steps
        const u = 1 - t
        add({ x: u * u * u * a.x + 3 * u * u * t * s.x1 + 3 * u * t * t * s.x2 + t * t * t * s.x, y: u * u * u * a.y + 3 * u * u * t * s.y1 + 3 * u * t * t * s.y2 + t * t * t * s.y })
      }
    } else cur.closed = true
  }
  for (const c of out) {
    const a = c.pts[0]
    const b = c.pts[c.pts.length - 1]
    if (c.pts.length > 2 && Math.hypot(a.x - b.x, a.y - b.y) < 1e-3) c.pts.pop(), (c.closed = true)
  }
  return out.filter((c) => c.pts.length > 1)
}

/** a polyline moved `off` px to the left of the way it runs, its corners mitred (a sharp one at most four times `off`) */
function moved({ pts, closed }: { pts: Pt[]; closed: boolean }, off: number): Seg[] {
  const n = pts.length
  const normal = (i: number): Pt | undefined => {
    if (!closed && (i < 0 || i >= n - 1)) return undefined
    const a = pts[(i + n) % n]
    const b = pts[(i + 1 + n) % n]
    const len = Math.hypot(b.x - a.x, b.y - a.y) || 1
    return { x: (b.y - a.y) / len, y: -(b.x - a.x) / len }
  }
  const out: Seg[] = pts.map((p, i) => {
    const a = normal(i - 1) ?? normal(i)!
    const b = normal(i) ?? a
    const k = off / Math.max(1 + a.x * b.x + a.y * b.y, 0.125)
    return { k: i ? 'L' : 'M', x: p.x + (a.x + b.x) * k, y: p.y + (a.y + b.y) * k }
  })
  if (closed) out.push({ k: 'Z' })
  return out
}

/** the lines a compound line of width `w` along `d` is drawn as */
export function compoundLines(d: Seg[], w: number, cmpd: string): { d: Seg[]; w: number }[] {
  const parts = flatten(d)
  return (COMPOUND[cmpd] ?? []).map(([k, off]) => ({ d: parts.flatMap((p) => moved(p, off * w)), w: k * w }))
}

/** subpaths past which an outline is not moved: which of them lie in another is asked for each two */
const MAX_MOVED = 64

/** how far a pointed corner of a moved outline goes, in parts of the way it is moved */
const MOST_POINTED = 10

/**
 * A closed polyline whose sides are moved `off` px to their left (of the way it runs, y down), its corners as sharp as
 * they were: undefined where nothing is left of it. A side that would run backwards, as one of a short edge or of a
 * tight curve does, is left out, and the two beside it meet.
 */
function shifted(pts: Pt[], off: number): Pt[] | undefined {
  const n = pts.length
  const dir = pts.map((p, i) => {
    const q = pts[(i + 1) % n]
    const len = Math.hypot(q.x - p.x, q.y - p.y) || 1
    return { x: (q.x - p.x) / len, y: (q.y - p.y) / len }
  })
  const [prev, next] = [pts.map((_, i) => (i + n - 1) % n), pts.map((_, i) => (i + 1) % n)]
  /** where the moved sides `i` and `j` meet */
  const meet = (i: number, j: number): Pt => {
    const [u, v, a, b] = [dir[i], dir[j], pts[i], pts[j]]
    const p = { x: a.x + u.y * off, y: a.y - u.x * off }
    const q = { x: b.x + v.y * off, y: b.y - v.x * off }
    const cross = u.x * v.y - u.y * v.x
    if (Math.abs(cross) < 1e-9) return q
    const k = ((q.x - p.x) * v.y - (q.y - p.y) * v.x) / cross
    return { x: p.x + u.x * k, y: p.y + u.y * k }
  }
  const at = pts.map((_, i) => meet(prev[i], i))
  let left = n
  let last = 0
  const gone = new Uint8Array(n)
  // (each side is looked at again only when one beside it goes)
  const ask = pts.map((_, i) => i)
  while (ask.length) {
    const i = ask.pop()!
    if (gone[i]) continue
    const j = next[i]
    if ((at[j].x - at[i].x) * dir[i].x + (at[j].y - at[i].y) * dir[i].y >= -1e-9) continue
    if (--left < 3) return undefined
    gone[i] = 1
    const h = prev[i]
    next[h] = j
    prev[j] = h
    at[j] = meet(h, j)
    ask.push(h, j)
    last = j
  }
  const out: Pt[] = []
  while (gone[last]) last = next[last]
  // (it begins where it began, for the dashes)
  let first = last
  for (let i = next[last]; i !== last; i = next[i]) if (i < first) first = i
  for (let i = first, k = 0; k < left; i = next[i], k++) {
    const [a, p, b] = [dir[prev[i]], at[i], dir[i]]
    const corner = pts[i]
    const far = Math.hypot(p.x - corner.x, p.y - corner.y)
    // (a corner that points out of the outline, very sharp: cut)
    if (far > MOST_POINTED * Math.abs(off) && (a.x * b.y - a.y * b.x) * off > 0) out.push({ x: corner.x + a.y * off, y: corner.y - a.x * off }, { x: corner.x + b.y * off, y: corner.y - b.x * off })
    else out.push(p)
  }
  return out
}

const areaOf = (pts: Pt[]) => pts.reduce((a, p, i) => a + p.x * pts[(i + 1) % pts.length].y - pts[(i + 1) % pts.length].x * p.y, 0) / 2

function holds(pts: Pt[], p: Pt): boolean {
  let inside = false
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const [a, b] = [pts[i], pts[j]]
    if (a.y > p.y !== b.y > p.y && p.x < a.x + ((p.y - a.y) / (b.y - a.y)) * (b.x - a.x)) inside = !inside
  }
  return inside
}

/**
 * The outline `d` moved `off` px into what it encloses, or out of it. Of a shape with a hole the hole's edge moves the
 * other way. What is open encloses nothing, and stays. `full`: the parts too narrow to be moved so far in, with the holes
 * in them.
 */
export function movedOutline(d: Seg[], off: number, place: 'in' | 'out'): { d: Seg[]; full: Seg[] } {
  const parts = flatten(d)
  const out = { d: [] as Seg[], full: [] as Seg[] }
  if (parts.length > MAX_MOVED || !(off > 0)) return { ...out, d }
  const all = parts.map(({ pts, closed }) => {
    const area = closed && pts.length > 2 ? areaOf(pts) : 0
    // (one with nothing in it is a line)
    if (Math.abs(area) < 1e-6) return { pts, closed, now: pts, around: [] }
    const around = parts.filter((o) => o.pts !== pts && o.closed && holds(o.pts, pts[0])).map((o) => parts.indexOf(o))
    const grows = (place === 'out') === (around.length % 2 === 0)
    // (run clockwise on the screen, the outside is on the left)
    const now = shifted(pts, area > 0 === grows ? off : -off)
    return { pts, closed, now: now ?? (grows ? pts : undefined), around }
  })
  const add = (to: Seg[], pts: Pt[], closed: boolean) => {
    pts.forEach((p, i) => to.push({ k: i ? 'L' : 'M', ...p }))
    if (closed) to.push({ k: 'Z' })
  }
  const narrow = (p: (typeof all)[number]) => place === 'in' && !p.now
  for (const p of all) {
    if (narrow(p) || p.around.some((i) => narrow(all[i]))) add(out.full, p.pts, true)
    // (else a hole that is closed by what grows into it)
    else if (p.now) add(out.d, p.now, p.closed)
  }
  return out
}

/** one thing an outline is drawn by: a path stroked as `line` says, or, without it, filled */
export interface Ink {
  d: Seg[]
  rule?: 'evenodd'
  line?: LineStyle & { w: number }
}

/** how far (px) the line around a picture lies over its edge: beside one another, both soft at the edge, they let the slide through between them */
const OVER = 1

/**
 * All that is drawn of the line `s` along `d`. `place`: it lies inside the outline (`algn="in"`) or, around a picture,
 * outside of it, as PowerPoint draws them: along the outline moved by half its width with its corners kept, which
 * themselves are then as round, or pointed, as the line's are. `head`, `tail`: the path is the one with that end.
 */
export function outlineInks(d: Seg[], s: Stroke, { place, head, tail }: { place?: 'in' | 'out'; head?: boolean; tail?: boolean } = {}): Ink[] {
  const over = place === 'out' ? Math.min(OVER, s.w / 4) : 0
  const w = s.w + over
  const { d: along, full } = place ? movedOutline(d, (s.w - over) / 2, place) : { d, full: [] }
  const ended = (head && s.head) || (tail && s.tail)
  const { line, heads } = ended ? withEnds(along, { ...s, head: head ? s.head : undefined, tail: tail ? s.tail : undefined }) : { line: along, heads: [] }
  const lines = !line.length ? [] : isCompound(s.cmpd) ? compoundLines(line, w, s.cmpd!) : [{ d: line, w }]
  return [
    // (a line wider than there is room for in the shape covers it)
    ...(full.length ? [{ d: full, rule: 'evenodd' as const }] : []),
    ...lines.map((l) => ({ d: l.d, line: { w: l.w, ...lineStyle(s, l.w) } })),
    ...heads.map((h): Ink => (h.open ? { d: h.d, line: { w: s.w, cap: 'round', join: 'miter', miter: 10 } } : { d: h.d })),
  ]
}

/** whether `outlineInks` is the path itself, stroked: nothing more need be asked */
export const plainOutline = (s: Stroke, place?: 'in' | 'out', head?: boolean, tail?: boolean): boolean => !place && !isCompound(s.cmpd) && !(head && s.head) && !(tail && s.tail)

export const pathData = (d: Seg[]): string =>
  d.map((s) => (s.k === 'Z' ? 'Z' : s.k === 'C' ? `C${[s.x1, s.y1, s.x2, s.y2, s.x, s.y].map((v) => +v.toFixed(2)).join(' ')}` : `${s.k}${+s.x.toFixed(2)} ${+s.y.toFixed(2)}`)).join(' ')

export interface LineStyle {
  dash?: number[]
  cap: 'butt' | 'round' | 'square'
  join: 'miter' | 'round' | 'bevel'
  /** how far a pointed corner may reach, in line widths (`a:miter lim`) */
  miter?: number
}

/**
 * The dashes of a line drawn `width` wide. PowerPoint's dash is as long as the file says with its caps in it, while
 * SVG and PDF add a round or square cap at both ends: the dash is made a width shorter and the gap as much longer (a
 * dash no longer than the line is wide is a dot, or a square).
 */
export function dashArray(s: Stroke, width = s.w): number[] | undefined {
  const d = s.dash?.split(/[\s,]+/).map(Number).filter((v) => Number.isFinite(v) && v >= 0)
  if (!d || d.length < 2 || !d.some((v) => v > 0)) return undefined
  if (!s.cap) return d
  // (not zero: a square cap on no length has no direction to be square to)
  return d.map((v, i) => +(i % 2 ? v + width : Math.max(v - width, 0.01)).toFixed(2))
}

/** how a line is stroked; `join`: what corners are where the file says nothing */
export function lineStyle(s: Stroke, width = s.w, join: 'miter' | 'round' = 'round'): LineStyle {
  const dash = dashArray(s, width)
  return { ...(dash ? { dash } : {}), cap: s.cap ?? 'butt', join: s.join ?? join, ...(s.miter !== undefined ? { miter: s.miter } : {}) }
}

const END_SIZE: Record<EndSize, number> = { sm: 2, med: 3, lg: 5 }
/** an open arrow's, from edge to edge of its strokes (measured in PowerPoint) */
const OPEN_SIZE: Record<EndSize, number> = { sm: 3.5, med: 4.5, lg: 6 }

/**
 * A line end at (x, y) pointing along (ux, uy), sized as PowerPoint sizes them (2, 3 or 5 times the line's width, a
 * width under 2 pt counted as 2 pt; an open arrow 3.5, 4.5 or 6 times): its outline, whether it is stroked (an open arrow), how far the line stops short
 * of its end under it, and how long it is behind that end
 */
export function lineEnd(kind: string, x: number, y: number, ux: number, uy: number, lineW: number, w?: EndSize, len?: EndSize): { d: Seg[]; open?: boolean; inset: number; length: number } | null {
  const base = Math.max(lineW, 8 / 3)
  const hw = (base * END_SIZE[w ?? 'med']) / 2
  const l = base * END_SIZE[len ?? 'med']
  // along the line (a) and across it (b) from the end
  const p = (a: number, b: number) => ({ x: x + ux * a - uy * b, y: y + uy * a + ux * b })
  const poly = (...q: { x: number; y: number }[]): Seg[] => [{ k: 'M', ...q[0] }, ...q.slice(1).map((v) => ({ k: 'L' as const, ...v })), { k: 'Z' }]
  switch (kind) {
    case 'triangle':
      return { d: poly(p(0, 0), p(-l, hw), p(-l, -hw)), inset: l * 0.9, length: l }
    case 'stealth':
      return { d: poly(p(0, 0), p(-l, hw), p(-l * 0.6, 0), p(-l, -hw)), inset: l * 0.55, length: l * 0.6 }
    case 'diamond':
      return { d: poly(p(l / 2, 0), p(0, hw), p(-l / 2, 0), p(0, -hw)), inset: 0, length: l / 2 }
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
      return { d, inset: 0, length: a }
    }
    case 'arrow': {
      // two strokes as wide as the line, round at the back; the point they meet in, not their middle, is the line's end
      const half = (base * (OPEN_SIZE[w ?? 'med'] - 1)) / 2
      const long = base * (OPEN_SIZE[len ?? 'med'] - 1.5)
      const back = (lineW / 2) * (Math.hypot(half, long) / half)
      return { d: [{ k: 'M', ...p(-back - long, half) }, { k: 'L', ...p(-back, 0) }, { k: 'L', ...p(-back - long, -half) }], open: true, inset: back, length: back + long }
    }
    default:
      return null
  }
}

type Drawn = Exclude<Seg, { k: 'Z' }>

/** an open subpath run the other way */
function reversed(segs: Drawn[]): Drawn[] {
  const last = segs[segs.length - 1]
  const out: Drawn[] = [{ k: 'M', x: last.x, y: last.y }]
  for (let i = segs.length - 1; i > 0; i--) {
    const s = segs[i]
    const { x, y } = segs[i - 1]
    out.push(s.k === 'C' ? { k: 'C', x1: s.x2, y1: s.y2, x2: s.x1, y2: s.y1, x, y } : { k: 'L', x, y })
  }
  return out
}

/** the part of `s`, from `a`, up to `t` of it */
function upTo(a: Pt, s: Drawn, t: number): Drawn {
  const mix = (p: Pt, q: Pt) => ({ x: p.x + (q.x - p.x) * t, y: p.y + (q.y - p.y) * t })
  if (s.k !== 'C') return { k: 'L', ...mix(a, s) }
  const p1 = { x: s.x1, y: s.y1 }
  const p2 = { x: s.x2, y: s.y2 }
  const q = mix(a, p1)
  const r = mix(p1, p2)
  const c2 = mix(q, r)
  const end = mix(c2, mix(r, mix(p2, s)))
  return { k: 'C', x1: q.x, y1: q.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y }
}

/** the point at `t` of `s`, from `a` */
function pointAt(a: Pt, s: Drawn, t: number): Pt {
  const e = upTo(a, s, t)
  return { x: e.x, y: e.y }
}

/** whether the way from `p` over `a` to `b` turns at `a` (a curve before `a` comes from its last control point) */
function turns(before: Drawn, a: Drawn, b: Pt): boolean {
  const p = a.k === 'C' ? { x: a.x2, y: a.y2 } : before
  const [ux, uy, vx, vy] = [a.x - p.x, a.y - p.y, b.x - a.x, b.y - a.y]
  return Math.abs(ux * vy - uy * vx) > 0.2 * Math.hypot(ux, uy) * Math.hypot(vx, vy)
}

/** an open subpath stopped where it is `dist` from its end, measured straight: what is nearer is under the head */
function stopShort(segs: Drawn[], dist: number): Drawn[] {
  const tip = segs[segs.length - 1]
  const far = (p: Pt) => Math.hypot(p.x - tip.x, p.y - tip.y) > dist
  for (let i = segs.length - 1; i > 0; i--) {
    const a = segs[i - 1]
    if (!far(a)) {
      // (a last straight leg shorter than the cut goes, up to its corner: cut into the leg before the corner, the line
      // would end away from its head)
      if (i > 1 && segs[i].k === 'L' && turns(segs[i - 2], a, segs[i])) return segs.slice(0, i)
      continue
    }
    // (a straight last part needs no search, and most arrows are on one)
    if (i === segs.length - 1 && segs[i].k === 'L') return [...segs.slice(0, i), upTo(a, segs[i], 1 - dist / Math.hypot(a.x - tip.x, a.y - tip.y))]
    // where this segment comes within `dist` of the tip, by halving
    let lo = 0
    let hi = 1
    for (let k = 0; k < 24; k++) {
      const mid = (lo + hi) / 2
      if (far(pointAt(a, segs[i], mid))) lo = mid
      else hi = mid
    }
    return [...segs.slice(0, i), upTo(a, segs[i], lo)]
  }
  return segs
}

/** where the line comes from as it reaches its end: the last point before the end that is not the end */
function comingFrom(segs: Drawn[]): Pt | undefined {
  const tip = segs[segs.length - 1]
  const apart = (p: Pt) => Math.hypot(p.x - tip.x, p.y - tip.y) > 1e-6
  for (let i = segs.length - 1; i > 0; i--) {
    const s = segs[i]
    if (s.k === 'C') {
      if (apart({ x: s.x2, y: s.y2 })) return { x: s.x2, y: s.y2 }
      if (apart({ x: s.x1, y: s.y1 })) return { x: s.x1, y: s.y1 }
    }
    if (apart(segs[i - 1])) return segs[i - 1]
  }
  return undefined
}

export interface LineEnds {
  /** the outline, stopped short under its heads */
  line: Seg[]
  heads: { d: Seg[]; open?: boolean }[]
}

/**
 * A path with the ends of line `s` on it: the head on the start of its first subpath, the tail on the end of its last,
 * where they are open. The line stops short under a head, so that a thick one does not run past the head's point.
 */
export function withEnds(d: Seg[], s: Stroke): LineEnds {
  const subs = subpaths(d).map((x) => ({ closed: x.closed, segs: x.segs }))
  const heads: LineEnds['heads'] = []
  const end = (segs: Drawn[], kind: string, w: EndSize | undefined, len: EndSize | undefined): Drawn[] => {
    const tip = segs[segs.length - 1]
    const from = comingFrom(segs)
    if (!from) return segs
    const size = Math.hypot(tip.x - from.x, tip.y - from.y)
    const shape = lineEnd(kind, tip.x, tip.y, (tip.x - from.x) / size, (tip.y - from.y) / size, s.w, w, len)
    if (!shape) return segs
    heads.push({ d: shape.d, ...(shape.open ? { open: true } : {}) })
    // (a round or square cap reaches half a width past where the line stops)
    const inset = s.cap ? Math.min(shape.length, shape.inset + s.w / 2) : shape.inset
    // no further than half of the line: of the straight way between its points
    let long = 0
    for (let i = 1; i < segs.length; i++) long += Math.hypot(segs[i].x - segs[i - 1].x, segs[i].y - segs[i - 1].y)
    const cut = Math.min(inset, long / 2)
    return cut > 0 ? stopShort(segs, cut) : segs
  }
  const last = subs[subs.length - 1]
  if (s.tail && last && !last.closed) last.segs = end(last.segs as Drawn[], s.tail, s.tailW, s.tailLen)
  const first = subs[0]
  if (s.head && first && !first.closed) first.segs = reversed(end(reversed(first.segs as Drawn[]), s.head, s.headW, s.headLen))
  return { line: subs.flatMap((x) => x.segs), heads }
}
