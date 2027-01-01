/** What the graphic properties of a picture change about it: one reading for text documents and presentations. */
import { fraction } from './odp-style'

export interface PictureLook {
  flipH: boolean
  flipV: boolean
  /** the effects in `a:blip`: colors, brightness and contrast, opacity (`opacity`: as the file writes it) */
  effects: string
}

export function pictureLook(g: Record<string, string>, opacity: string | undefined): PictureLook {
  const alpha = fraction(opacity)
  let effects = alpha !== undefined && alpha < 1 ? `<a:alphaModFix amt="${Math.round(alpha * 100000)}"/>` : ''
  const mode = g['draw:color-mode']
  if (mode === 'greyscale') effects += '<a:grayscl/>'
  else if (mode === 'mono') effects += '<a:biLevel thresh="50000"/>'
  else if (mode === 'watermark') effects += '<a:lum bright="70000" contrast="-70000"/>'
  const pct = (v: string | undefined) => Math.round(Math.max(-100, Math.min(100, parseFloat(v ?? '0') || 0)) * 1000)
  const bright = pct(g['draw:luminance'])
  const contrast = pct(g['draw:contrast'])
  if (mode !== 'watermark' && (bright || contrast)) effects += `<a:lum${bright ? ` bright="${bright}"` : ''}${contrast ? ` contrast="${contrast}"` : ''}/>`
  // (mirrored on left or on right pages only: Office has no word for it, the picture is shown as it is)
  const mirror = (g['style:mirror'] ?? '').split(/\s+/)
  return { flipH: mirror.includes('horizontal'), flipV: mirror.includes('vertical'), effects }
}
