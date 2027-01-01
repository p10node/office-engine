/**
 * The direction of a text (`vert` of `a:bodyPr` and `a:tcPr`) and whether it turns with its shape (`upright`): read here
 * alone, by the slide on screen and in the show, the text while it is edited, the thumbnails and the PDF.
 */
import type { Margins } from './textframe'

/** how the lines of a vertical text run: from the top down, but for `vert270`, which goes up */
export interface Flow {
  /** CSS `writing-mode` */
  mode: 'vertical-rl' | 'vertical-lr' | 'sideways-lr'
  /** `sideways`: all lie on their side; `mixed`: East Asian ones stand; `upright`: all stand, one below the other. CSS `text-orientation` */
  letters: 'sideways' | 'mixed' | 'upright'
}

const FLOWS: Record<string, Flow> = {
  vert: { mode: 'vertical-rl', letters: 'sideways' },
  vert270: { mode: 'sideways-lr', letters: 'sideways' },
  eaVert: { mode: 'vertical-rl', letters: 'mixed' },
  mongolianVert: { mode: 'vertical-lr', letters: 'mixed' },
  // (*Stacked*)
  wordArtVert: { mode: 'vertical-lr', letters: 'upright' },
  wordArtVertRtl: { mode: 'vertical-rl', letters: 'upright' },
}

/** the direction `vert` stands for; undefined for text that goes across (`horz`, none, one that is not known) */
export const flowOf = (vert: string | undefined): Flow | undefined => (vert !== undefined && Object.hasOwn(FLOWS, vert) ? FLOWS[vert] : undefined)

/**
 * Whether another line spacing than single is all above the lines (see `lineShift`). Of lines on their side or across; of
 * those that stack letters or go from left to right nothing is known, and they have it on both sides.
 */
export const spacedAbove = (flow: Flow | undefined): boolean => !flow || (flow.letters !== 'upright' && flow.mode !== 'vertical-lr')

/**
 * What PowerPoint leaves above each letter of stacked text, besides its font's own height, in shares of the text's size:
 * one letter of Arial is 1.3 of its size below the other, of which 1.117 are the font's.
 */
export const STACKED_GAP = 0.183

/** a box `rot` degrees round, in quarters: 1 and 3 lie on their side */
const quarter = (rot: number): number => Math.floor(((((rot % 360) + 360) % 360) + 45) / 90) % 4

/** whether text that does not turn with its shape stands across the shape's height, and whether its top is the shape's bottom */
export const acrossOf = (rot: number | undefined): { side: boolean; over: boolean } => ({ side: quarter(rot ?? 0) % 2 === 1, over: quarter(rot ?? 0) === 2 })

/**
 * The box, in the shape's own, of a text that does not turn with its shape (*Do not rotate text*), before it is turned
 * back by the shape's angle about its middle. Its middle is that of the shape's text rectangle (`frame`), which goes round
 * with the shape. In a shape on its side it is as wide as the rectangle is high.
 */
export function uprightBox(box: { w: number; h: number; rot?: number; flipV?: boolean }, frame: Margins | undefined): { x: number; y: number; w: number; h: number } {
  const [l, t, r, b] = frame ?? [0, 0, 0, 0]
  const [w, h] = [Math.max(0, box.w - l - r), Math.max(0, box.h - t - b)]
  let [cx, cy] = [l + w / 2, t + h / 2]
  // (a vertical flip turns the rectangle round, as it does a text that turns with its shape)
  if (box.flipV) [cx, cy] = [box.w - cx, box.h - cy]
  const [tw, th] = acrossOf(box.rot).side ? [h, w] : [w, h]
  return { x: cx - tw / 2, y: cy - th / 2, w: tw, h: th }
}
