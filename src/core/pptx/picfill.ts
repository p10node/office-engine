/**
 * Where a `blipFill` puts its picture, for the screen and the PDF alike.
 */
import { fraction } from '../color'
import { pictureInfo, printedSize, type PictureInfo } from '../picture'
import type { Box, Fill, Tiling } from './types'

/** the whole picture, in fractions of the box it fills: left, top, width, height */
export type Placed = [number, number, number, number]

/** the corner or side of the box a tiled picture starts from (`a:tile/@algn`), as fractions of the box */
export const ALIGN: Record<string, [number, number]> = Object.assign(Object.create(null), { tl: [0, 0], t: [0.5, 0], tr: [1, 0], l: [0, 0.5], ctr: [0.5, 0.5], r: [1, 0.5], bl: [0, 1], b: [0.5, 1], br: [1, 1] })

/** the four insets of an `a:srcRect` or `a:fillRect` (l, t, r, b), as fractions */
function insets(a: Record<string, string> | undefined): number[] {
  return ['l', 't', 'r', 'b'].map((k) => Math.max(-10, Math.min(10, fraction(a?.[k]) ?? 0)))
}

/**
 * A stretched picture: the part `a:srcRect` names fills the box inset by `a:stretch/a:fillRect` (a negative inset reaches
 * past the box, which cuts it). Undefined when the picture fills the box exactly.
 */
export function stretched(srcRect: Record<string, string> | undefined, fillRect: Record<string, string> | undefined): Placed | undefined {
  const [l, t, r, b] = insets(srcRect)
  const [fl, ft, fr, fb] = insets(fillRect)
  if (![l, t, r, b, fl, ft, fr, fb].some(Boolean)) return undefined
  const w = Math.max(0.01, 1 - fl - fr) / Math.max(0.01, 1 - l - r)
  const h = Math.max(0.01, 1 - ft - fb) / Math.max(0.01, 1 - t - b)
  return [fl - l * w, ft - t * h, w, h]
}

/**
 * The same for a picture in a frame, as the sides cut off it (a negative side leaves the frame empty there): the
 * numbers of `a:srcRect` as they are where the frame has no insets
 */
export function frameCrop(srcRect: Record<string, string> | undefined, fillRect: Record<string, string> | undefined): [number, number, number, number] | undefined {
  const [x, y, w, h] = stretched(undefined, fillRect) ? stretched(srcRect, fillRect)! : [0, 0, 0, 0]
  const crop = (w ? [-x / w, -y / h, 1 - (1 - x) / w, 1 - (1 - y) / h] : insets(srcRect)) as [number, number, number, number]
  return crop.some(Boolean) ? crop : undefined
}

/**
 * The place of the slide a fill of a shape at `box` is laid over when it is a picture that does not turn and flip with
 * its shape: the upright rectangle around the turned shape. Undefined where that is the shape's own box, and for other
 * fills.
 */
export function uprightArea(fill: Fill, box: Box): { x: number; y: number; w: number; h: number } | undefined {
  if (fill.t !== 'img' || !fill.still || !(box.rot || box.flipH || box.flipV)) return undefined
  const a = ((box.rot ?? 0) * Math.PI) / 180
  const [cos, sin] = [Math.abs(Math.cos(a)), Math.abs(Math.sin(a))]
  const [w, h] = [box.w * cos + box.h * sin, box.w * sin + box.h * cos]
  return { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h }
}

/** the size in px of a picture as a tile that is not scaled: at its resolution, 72 dpi when it says none, as PowerPoint has it */
export const tileUnit = (info: PictureInfo): { w: number; h: number } => printedSize(info, false, 72)

/** the size of one tile in px: the picture's size at its resolution, times the tile's scale */
export function tileSize(bytes: Uint8Array, tiling: Tiling | undefined): [number, number] | null {
  const info = pictureInfo(bytes)
  if (!info?.w || !info.h) return null
  const size = tileUnit(info)
  return [size.w * Math.abs(tiling?.sx ?? 1), size.h * Math.abs(tiling?.sy ?? 1)]
}
