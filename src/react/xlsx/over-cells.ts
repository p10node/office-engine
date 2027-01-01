import { shapeParts } from '../../core/pptx/geometry'
import type { Box, Fill, SlideEl } from '../../core/pptx/types'
import { parseColor } from '../../core/draw/path'
import { sheetPicture, sheetShapes } from '../../core/xlsx/drawing-el'
import { chartUrl } from '../common/chart'
import type { ShownDrawing } from './drawings'

/** as see-through as this, or more: the cells under it can be read */
const HIDES = 0.8

/** a point of an element's space in its own box, before it was turned and mirrored; undefined: it is not in it */
function within(box: Box, x: number, y: number): { x: number; y: number } | undefined {
  const [cx, cy] = [box.w / 2, box.h / 2]
  const turn = (-(box.rot ?? 0) * Math.PI) / 180
  const [dx, dy] = [x - box.x - cx, y - box.y - cy]
  const at = { x: dx * Math.cos(turn) - dy * Math.sin(turn) + cx, y: dx * Math.sin(turn) + dy * Math.cos(turn) + cy }
  if (at.x < 0 || at.y < 0 || at.x > box.w || at.y > box.h) return undefined
  return { x: box.flipH ? box.w - at.x : at.x, y: box.flipV ? box.h - at.y : at.y }
}

function opaque(fill: Fill | undefined): boolean {
  if (!fill || fill.t === 'none') return false
  if (fill.t === 'solid') return (parseColor(fill.c)?.a ?? 1) >= HIDES
  if (fill.t === 'img') return (fill.fx?.alpha ?? 1) >= HIDES
  return !fill.grad.stops.some(({ c }) => (parseColor(c)?.a ?? 1) < HIDES)
}

const canvas = () => {
  const c = document.createElement('canvas')
  c.width = c.height = 1
  return c.getContext('2d', { willReadFrequently: true })
}

/** whether an element drawn on the sheet hides what is under the point */
function covers(el: SlideEl, x: number, y: number): boolean {
  const at = within(el.box, x, y)
  if (!at) return false
  if (el.t !== 'shape' && el.t !== 'pic') return true
  if (el.t === 'shape' ? el.unseen || !opaque(el.fill) : (el.fx?.alpha ?? 1) < HIDES && !opaque(el.fill)) return false
  const ctx = canvas()
  return !ctx || shapeParts(el, el.box.w, el.box.h).some((p) => p.fill !== 'none' && ctx.isPointInPath(new Path2D(p.d), at.x, at.y))
}

/** whether the picture shown is clear at the point of a box of `w` × `h`; one that is not there yet, or cannot be read, is not */
function clearAt(img: HTMLImageElement | undefined, x: number, y: number, w: number, h: number, [l, t, r, b]: [number, number, number, number] = [0, 0, 0, 0]): boolean {
  const ctx = img?.complete && img.naturalWidth ? canvas() : null
  if (!ctx) return false
  const [fw, fh] = [w / Math.max(1e-3, 1 - l - r), h / Math.max(1e-3, 1 - t - b)]
  try {
    ctx.drawImage(img!, -Math.floor(x + l * fw), -Math.floor(y + t * fh), fw, fh)
    return ctx.getImageData(0, 0, 1, 1).data[3] < HIDES * 255
  } catch {
    return false
  }
}

/**
 * Whether a drawing hides the cells at (x, y), px from the top left of its box of `w` × `h`. They are seen inside an
 * outline without a fill, beside an oval in its box, and through the clear parts of a picture (one that has no fill under
 * it) or a chart: there a click is the cell's. `shown`: the pictures of the grid.
 */
export function hidesCells(d: ShownDrawing, x: number, y: number, w: number, h: number, shown: Iterable<HTMLImageElement>): boolean {
  if (x < 0 || y < 0 || x > w || y > h) return false
  if (d.els) return sheetShapes(d, w, h).els.some((el) => covers(el, x, y))
  const url = d.url ?? (d.model && chartUrl(d.model, w, h))
  if (!url) return true
  const img = [...shown].find((i) => i.src === url)
  if (!d.look) return !clearAt(img, x, y, w, h)
  const el = sheetPicture(d, w, h)
  const at = within(el.box, x, y)
  return !!at && covers(el, x, y) && (opaque(el.fill) || !clearAt(img, at.x, at.y, el.box.w, el.box.h, el.crop))
}
