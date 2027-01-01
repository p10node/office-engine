/** What of a picture is more than its bitmap in its box, for the views that keep a picture as such (documents, sheets) */
import type { PicLook } from '../docx/types'
import type { SlideEl } from './types'

/** what more than its bitmap and its crop is drawn of a picture, or undefined: it is drawn as it is */
export function lookOf(el: SlideEl | undefined): PicLook | undefined {
  if (el?.t !== 'pic' && el?.t !== 'shape') return undefined
  const { geom, adj, path: d, paths, stroke, shadow, effects } = el
  const fx = el.t === 'pic' ? el.fx : el.fill?.t === 'img' ? el.fill.fx : undefined
  // (a shape's is the picture itself)
  const fill = el.t === 'pic' ? el.fill : undefined
  const { flipH, flipV } = el.box
  const rot = (el.box.rot ?? 0) % 360
  const look: PicLook = {
    ...(geom !== 'rect' ? { geom, ...(adj ? { adj } : {}), ...(d ? { path: d } : {}), ...(paths ? { paths } : {}) } : {}),
    ...(fill ? { fill } : {}),
    ...(stroke ? { stroke } : {}),
    ...(shadow ? { shadow } : {}),
    ...(effects ? { effects } : {}),
    ...(fx ? { fx } : {}),
    ...(flipH ? { flipH } : {}),
    ...(flipV ? { flipV } : {}),
    ...(rot ? { rot } : {}),
  }
  return Object.keys(look).length ? look : undefined
}
