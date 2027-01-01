/** The path a shape of the binary formats draws itself with: vertices, segments and guides ([MS-ODRAW] 2.3.6) → DrawingML. */
import { coord, fillsFirst, PathBuilder, pathsXml, type Room } from './path'
import { msoArray, P, type Props } from './props'

export interface Freeform {
  /** the a:path elements */
  paths: string
  /** left, top, right, bottom of the text, in parts of 21600 of the frame; undefined: not said */
  area?: number[]
}

/** the path of a shape's properties, or undefined when it has none, or none that can be drawn (`room`: with what is left for outlines) */
export function freeform(props: Props, room?: Room): Freeform | undefined {
  const wide = msoArray(props.complex(P.pVertices))
  if (!wide.length) return undefined
  const guide = guides(props)
  // (a coordinate of 0x80000000 and up names a guide)
  const value = (n: number) => (n <= -0x80000000 + 0x7f ? guide(n + 0x80000000) : n)
  const verts = wide.map((e): [number, number] => (e.length >= 8 ? [value(i32(e, 0)), value(i32(e, 4))] : [i16(e, 0), i16(e, 2)]))
  const left = props.int(P.geoLeft, 0)
  const top = props.int(P.geoTop, 0)
  const w = Math.max(1, coord(props.int(P.geoRight, 21600) - left))
  const h = Math.max(1, coord(props.int(P.geoBottom, 21600) - top))
  // (points in a space of no size have no place in the frame; those of a flat line all lie on one side of it)
  if ((w === 1 && verts.some(([x]) => x - left > 1)) || (h === 1 && verts.some(([, y]) => y - top > 1))) return undefined
  const b = new PathBuilder((x, y) => [x - left, y - top], room)
  try {
    run(b, verts, segments(props, verts))
  } catch {
    return undefined
  }
  const paths = pathsXml(fillsFirst(b.paths), w, h)
  if (!paths) return undefined
  if (!props.has(P.pInscribe)) return { paths }
  // (one that is there and says nothing: the whole frame)
  const rect = msoArray(props.complex(P.pInscribe))[0]
  if (!rect || rect.length < 16) return { paths, area: [0, 0, 21600, 21600] }
  const [l, t, r, bottom] = [0, 4, 8, 12].map((k) => value(i32(rect, k)))
  return { paths, area: [((l - left) / w) * 21600, ((t - top) / h) * 21600, ((r - left) / w) * 21600, ((bottom - top) / h) * 21600] }
}

/** the segments of a path: as the file has them, or as it says the points are joined */
function segments(props: Props, verts: [number, number][]): number[] {
  const segs = msoArray(props.complex(P.pSegmentInfo)).map((e) => e[0] | (e[1] << 8))
  if (segs.length) return segs
  // With no segments the points are joined by straight lines, closed where the last is the first again; curves, and a
  // closing that is not in the points, are what `shapePath` says (0 to 3: lines, closed, curves, closed curves; closed
  // lines where it is not said, [MS-ODRAW] 2.3.6.5)
  const path = props.int(P.shapePath, 1)
  const [a, b] = [verts[0], verts[verts.length - 1]]
  const curved = path === 2 || path === 3
  const shut = path === 1 || path === 3 || (verts.length > 2 && a[0] === b[0] && a[1] === b[1])
  return [0x4000, ...(curved ? [0x2000 | Math.min(0x1fff, verts.length - 1)] : new Array<number>(verts.length - 1).fill(1)), ...(shut ? [0x6000] : []), 0x8000]
}

const RAD = Math.PI / 180
/** a sweep of more than a turn: what is over one turn is drawn again, any further turn is not */
const swept = (deg: number) => (Math.abs(deg) > 360 ? Math.sign(deg) * 360 + (deg % 360) : deg)

/** draws the vertices as the segments say */
function run(b: PathBuilder, verts: [number, number][], segs: number[]) {
  // (a path without a start of its own starts at the first point)
  ;[b.x, b.y] = verts[0]
  let k = 0
  for (const s of segs) {
    const type = s >> 13
    const escape = type === 5 ? (s >> 8) & 0x1f : 0
    // (the ends of a path, and what it is painted with, take no points)
    if (k >= verts.length && type !== 3 && type !== 4 && escape !== 0x0a && escape !== 0x0b) break
    const count = type === 5 ? s & 0xff : Math.max(1, s & 0x1fff)
    const end = k + count
    switch (type) {
      case 0: // lineTo
        for (; k < end && k < verts.length; k++) b.lineTo(...verts[k])
        break
      case 1: // curveTo
        for (let i = 0; i < count && k + 2 < verts.length; i++, k += 3) b.cubic(...verts[k], ...verts[k + 1], ...verts[k + 2])
        break
      case 2: // moveTo
        b.moveTo(...verts[k++])
        break
      case 3: // close
        b.close()
        break
      case 4: // end: the next path is painted over this one
        b.end()
        break
      case 5:
        k = escaped(b, escape, verts, k, count)
        break
    }
  }
  b.end()
}

/** an escape segment, which takes `count` vertices from the `k`th: the index of the vertex after them */
function escaped(b: PathBuilder, escape: number, verts: [number, number][], k: number, count: number): number {
  const end = Math.min(k + count, verts.length)
  switch (escape) {
    case 0x01: // an arc of an ellipse: its middle, radii, and angles (degrees, 16.16, counterclockwise); from the current point
    case 0x02: // the same as a path of its own
      for (; k + 2 < end; k += 3) {
        const [[cx, cy], [rx, ry], [from, sweep]] = [verts[k], verts[k + 1], verts[k + 2]]
        b.arc(cx, cy, Math.abs(rx), Math.abs(ry), (-from / 65536) * RAD, -swept(sweep / 65536) * RAD, escape === 0x02)
      }
      break
    case 0x03: // an arc between two rays: the ellipse's box and a point on each ray, counterclockwise; from the current point
    case 0x04: // the same as a path of its own
    case 0x05: // and both of them clockwise
    case 0x06:
      for (; k + 3 < end; k += 4) b.arcBetween(...verts[k], ...verts[k + 1], ...verts[k + 2], ...verts[k + 3], escape >= 0x05, escape === 0x04 || escape === 0x06)
      break
    case 0x07: // quarters of ellipses, that leave their first point along x
    case 0x08: // or along y, and the next one along the other
      for (let i = 0; k < end; k++, i++) b.quadrant(...verts[k], (escape === 0x07) === (i % 2 === 0))
      break
    case 0x09: // quadratic Béziers
      for (; k + 1 < end; k += 2) b.quad(...verts[k], ...verts[k + 1])
      break
    case 0x0a:
      b.noFill()
      break
    case 0x0b:
      b.noStroke()
      break
  }
  // (the others say how a point is edited, or its colors)
  return end
}

/** the values of a shape's guides: formulas of its adjust values, its coordinate space and other guides */
function guides(props: Props): (n: number) => number {
  const formulas = msoArray(props.complex(P.pGuides))
  // (undefined while it is worked out: a guide that is made of itself is 0)
  const known = new Map<number, number | undefined>()
  const property = (id: number): number => {
    if (id >= 0x0400 && id <= 0x047f) return guide(id - 0x0400)
    if (id === P.geoRight || id === P.geoBottom) return props.int(id, 21600)
    return id < 0x0400 ? props.int(id, 0) : 0
  }
  const guide = (n: number): number => {
    if (known.has(n)) return known.get(n) ?? 0
    const f = formulas[n]
    if (!f || f.length < 8) return 0
    known.set(n, undefined)
    const flags = u16(f, 0)
    const [a, b, c] = [0, 1, 2].map((i) => (flags & (0x2000 << i) ? property(u16(f, 2 + 2 * i)) : u16(f, 2 + 2 * i)))
    // (32 bits, as every number of the file)
    const v = Math.max(-0x7fffffff, Math.min(0x7fffffff, formula(flags & 0x1fff, a, b, c)))
    known.set(n, v)
    return v
  }
  return guide
}

/** a guide's formula ([MS-ODRAW] 2.2.58); its angles are degrees, 16.16 */
function formula(op: number, a: number, b: number, c: number): number {
  const angle = (deg: number) => (deg / 65536) * RAD
  switch (op) {
    case 0:
      return a + b - c
    case 1:
      return c ? (a * b) / c : a
    case 2:
      return (a + b) / 2
    case 3:
      return Math.abs(a)
    case 4:
      return Math.min(a, b)
    case 5:
      return Math.max(a, b)
    case 6:
      return a > 0 ? b : c
    case 7:
      return Math.hypot(a, b, c)
    case 8:
      return (Math.atan2(b, a) / RAD) * 65536
    case 9:
      return a * Math.sin(angle(b))
    case 10:
      return a * Math.cos(angle(b))
    case 11:
      return a * Math.cos(Math.atan2(c, b))
    case 12:
      return a * Math.sin(Math.atan2(c, b))
    case 13:
      return Math.sqrt(Math.max(0, a))
    case 14:
      return a + (b - c) * 65536
    case 15:
      return b ? c * Math.sqrt(Math.max(0, 1 - (a / b) ** 2)) : 0
    case 16:
      return a * Math.tan(angle(b))
    default:
      return 0
  }
}

const u16 = (b: Uint8Array, k: number) => b[k] | (b[k + 1] << 8)
const i16 = (b: Uint8Array, k: number) => (u16(b, k) << 16) >> 16
const i32 = (b: Uint8Array, k: number) => b[k] | (b[k + 1] << 8) | (b[k + 2] << 16) | (b[k + 3] << 24)
