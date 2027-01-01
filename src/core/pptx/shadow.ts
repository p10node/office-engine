/**
 * The shadow of a picture that is transparent in places: its alpha, made smaller, blurred and given the shadow's color,
 * written as a PNG of its own that is drawn under the picture (a PDF has no blur, and a shadow of the picture's frame
 * would show behind its transparent parts). What PowerPoint and the viewer's CSS `drop-shadow` draw.
 */
import { decodeGif, decodePng, sniffImage, type Pixels } from '../draw/image'
import { multiply } from '../draw/path'
import type { ImageData, Matrix, Rgba } from '../draw/types'
import { crc32 } from '../zipwrite'
import { ALIGN } from './picfill'
import { patternMix } from './paint'
import { parseColor } from '../draw/path'
import type { Box, Fill, Shadow, TCell } from './types'

/** whether a shadow is its shape scaled or slanted, not only moved */
export const slanted = (sh: Shadow): boolean => (sh.sx ?? 1) !== 1 || (sh.sy ?? 1) !== 1 || !!sh.kx || !!sh.ky

const covers = (fill: Fill | undefined) => fill?.t === 'solid' && parseColor(fill.patt ? patternMix(fill.c, fill.patt.bg, fill.patt.prst) : fill.c)?.a === 1

/** whether nothing is seen through a table, or through any cell of it: as a whole it casts the shadow, not each cell, line and letter */
export const solidTable = ({ rows, fill }: { rows: { cells: TCell[] }[]; fill?: Fill }): boolean => rows.length > 0 && (covers(fill) || rows.every((r) => r.cells.every((c) => c.hidden || covers(c.fill))))

/**
 * Where an outer shadow is, for a point of its shape, both in the box's own space (before the box's turn): scaled and
 * slanted about the point `algn` names, then moved
 */
export function shadowMatrix(sh: Shadow, box: Box): Matrix {
  const [ax, ay] = ALIGN[sh.algn ?? 'b'] ?? [0.5, 1]
  const tan = (deg = 0) => Math.tan((deg * Math.PI) / 180)
  let [a, b, c, d] = [sh.sx ?? 1, tan(sh.ky), tan(sh.kx), sh.sy ?? 1]
  let px = ax * box.w
  let py = ay * box.h
  if (sh.still && box.rot) {
    const r = (box.rot * Math.PI) / 180
    const [cos, sin] = [Math.cos(r), Math.sin(r)]
    // the point of the box around the turned shape, from the centre, turned back into the shape's space
    const x = (ax - 0.5) * (Math.abs(box.w * cos) + Math.abs(box.h * sin))
    const y = (ay - 0.5) * (Math.abs(box.w * sin) + Math.abs(box.h * cos))
    px = box.w / 2 + x * cos + y * sin
    py = box.h / 2 - x * sin + y * cos
    // the same change in the slide's directions, as seen from the shape: turned, changed, turned back
    const turned = multiply(multiply([cos, sin, -sin, cos, 0, 0], [a, b, c, d, 0, 0]), [cos, -sin, sin, cos, 0, 0])
    ;[a, b, c, d] = turned
  }
  return [a, b, c, d, px - a * px - c * py + sh.dx, py - b * px - d * py + sh.dy]
}

/** the shadow's longer side, in pixels: a blurred shadow needs no more */
const MAX_SIDE = 256

export interface PictureShadow {
  image: ImageData
  /** where it is drawn, in the picture's px: it spreads past the picture by its blur */
  x: number
  y: number
  w: number
  h: number
}

/**
 * The shadow of `image` drawn over `w` × `h` px, blurred by `blur` px, in `color` (its alpha too); `opaque` for a
 * picture with no transparent pixels (its frame's shadow is its shadow), null for one that cannot be read. `cut` is
 * the shape it is cut to (`inside`: 0-1 across and down the picture; `name`, what tells it from another in the key):
 * what it leaves out casts no shadow.
 */
export async function pictureShadow(image: ImageData, color: Rgba, blur: number, w: number, h: number, cut?: { name: string; inside: (u: number, v: number) => boolean }): Promise<PictureShadow | 'opaque' | null> {
  const inside = cut?.inside
  const kind = sniffImage(image.bytes)
  let px: Pixels
  try {
    if (kind === 'png') px = await decodePng(image.bytes)
    else if (kind === 'gif') px = decodeGif(image.bytes)
    else return null
  } catch {
    return null
  }
  if (!px.alpha) return 'opaque'
  if (!(w > 0) || !(h > 0)) return null
  // the alpha at the size it is drawn (square pixels, at most MAX_SIDE across), each pixel the mean of those it covers
  const k = Math.min(1, MAX_SIDE / Math.max(w, h))
  const sw = Math.max(1, Math.round(w * k))
  const sh = Math.max(1, Math.round(h * k))
  // the blur in the shadow's pixels, across and down (a picture stretched has pixels of two sizes): it spreads past the
  // picture
  const rx = Math.max(0, blur) * (sw / w)
  const ry = Math.max(0, blur) * (sh / h)
  const padX = Math.min(MAX_SIDE, Math.ceil(rx))
  const padY = Math.min(MAX_SIDE, Math.ceil(ry))
  const W = sw + 2 * padX
  const H = sh + 2 * padY
  const a = new Float32Array(W * H)
  for (let y = 0; y < sh; y++) {
    const y0 = Math.floor((y * px.h) / sh)
    const y1 = Math.max(y0 + 1, Math.floor(((y + 1) * px.h) / sh))
    for (let x = 0; x < sw; x++) {
      const x0 = Math.floor((x * px.w) / sw)
      const x1 = Math.max(x0 + 1, Math.floor(((x + 1) * px.w) / sw))
      let sum = 0
      for (let yy = y0; yy < y1; yy++) for (let xx = x0; xx < x1; xx++) sum += px.alpha[yy * px.w + xx]
      a[(y + padY) * W + x + padX] = inside && !inside((x + 0.5) / sw, (y + 0.5) / sh) ? 0 : sum / ((y1 - y0) * (x1 - x0) * 255)
    }
  }
  // a Gaussian of half the radius as its deviation, as three box blurs each way (a radius past the picture spreads it
  // no further than its whole size: the work stays bounded)
  const bx = Math.min(W, Math.round(rx / 2))
  const by = Math.min(H, Math.round(ry / 2))
  if (bx > 0 || by > 0) for (let pass = 0; pass < 3; pass++) boxBlur(a, W, H, bx, by)
  // RGBA rows of the shadow's color, its alpha the blurred one times the color's
  const raw = new Uint8Array(H * (1 + W * 4))
  for (let y = 0; y < H; y++) {
    let at = y * (1 + W * 4)
    raw[at++] = 0
    for (let x = 0; x < W; x++) {
      raw[at++] = color.r
      raw[at++] = color.g
      raw[at++] = color.b
      raw[at++] = Math.round(Math.max(0, Math.min(1, a[y * W + x])) * color.a * 255)
    }
  }
  const bytes = await png(W, H, raw)
  const sx = w / sw
  const sy = h / sh
  return {
    // (keyed by all that makes it: the same picture at another size is blurred by other pixels)
    image: { bytes, type: 'image/png', ...(image.key ? { key: `${image.key}#shadow:${w}x${h}:${blur}:${cut?.name ?? 'all'}:${color.r},${color.g},${color.b},${color.a}` } : {}) },
    x: padX ? -padX * sx : 0,
    y: padY ? -padY * sy : 0,
    w: W * sx,
    h: H * sy,
  }
}

/** a box blur of radius `rx` along the rows and then `ry` down the columns, in place */
function boxBlur(a: Float32Array, W: number, H: number, rx: number, ry: number) {
  const line = new Float32Array(Math.max(W, H))
  const run = (n: number, r: number, get: (i: number) => number, set: (i: number, v: number) => void) => {
    if (r <= 0) return
    for (let i = 0; i < n; i++) line[i] = get(i)
    let sum = 0
    for (let i = 0; i <= Math.min(r, n - 1); i++) sum += line[i]
    for (let i = 0; i < n; i++) {
      set(i, sum / (2 * r + 1))
      const out = i - r
      const inn = i + r + 1
      if (out >= 0) sum -= line[out]
      if (inn < n) sum += line[inn]
    }
  }
  for (let y = 0; y < H; y++) run(W, rx, (i) => a[y * W + i], (i, v) => (a[y * W + i] = v))
  for (let x = 0; x < W; x++) run(H, ry, (i) => a[i * W + x], (i, v) => (a[i * W + x] = v))
}

/** an 8-bit RGBA PNG of rows already filtered (filter 0) */
export async function png(w: number, h: number, rows: Uint8Array): Promise<Uint8Array> {
  const zlib = new Uint8Array(await new Response(new Blob([rows as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new CompressionStream('deflate') as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())
  const head = new Uint8Array(13)
  const dv = new DataView(head.buffer)
  dv.setUint32(0, w)
  dv.setUint32(4, h)
  head.set([8, 6, 0, 0, 0], 8)
  const chunks = [chunk('IHDR', head), chunk('IDAT', zlib), chunk('IEND', new Uint8Array(0))]
  const sig = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]
  const out = new Uint8Array(8 + chunks.reduce((n, c) => n + c.length, 0))
  out.set(sig)
  let at = 8
  for (const c of chunks) out.set(c, at), (at += c.length)
  return out
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length)
  const dv = new DataView(out.buffer)
  dv.setUint32(0, data.length)
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i)
  out.set(data, 8)
  dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)) >>> 0)
  return out
}
