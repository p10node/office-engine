/**
 * How large a text of a slide is as the browser lays it out, for the shapes that grow to their text (`spAutoFit`): of
 * the text being typed, and of a shape that is only selected, whose text gets another look or another width.
 */
import { createRoot } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { acrossOf } from '../../core/pptx/direction'
import type { TextSize } from '../../core/pptx/fit'
import { frameOfText, heightFor, type Framed } from '../../core/pptx/textframe'
import type { SlideEl, SlideModel, TextBody } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { SlideView } from './Slide'

type ShapeEl = Extract<SlideEl, { t: 'shape' }>

/**
 * Whether a shape turned by `rot` is given the size of its text: vertical text, columns and text that stays upright in a
 * shape on its side are left as the file has them
 */
export const growsToText = (body: TextBody, rot?: number) =>
  body.autofit === 'shape' && !body.vert && !(body.cols && body.cols.n > 1) && !(body.upright && acrossOf(rot).side)

/** a shape that grows to its text */
export type Growing = ShapeEl & { sid: number; top: number; text: TextBody }

/** the shapes of slide `model` that grow to their text, of the elements `tops` */
export const growing = (model: SlideModel | undefined, tops: number[]) =>
  (model?.els ?? []).filter((e): e is Growing => e.t === 'shape' && e.sid !== undefined && !!e.text && e.top !== undefined && tops.includes(e.top) && growsToText(e.text, e.box.rot))

/**
 * What the text drawn in `box` (a `.de-txt`) takes in `shape` (measured in a copy, which no box holds in). Where the
 * shape keeps its text in a rectangle, that of the size it will get wraps the lines: measured again until the two agree.
 */
export function textSizeOf(box: HTMLElement, body: TextBody, shape?: Framed): TextSize | undefined {
  if (!box.isConnected || !box.parentElement) return undefined
  const copy = box.cloneNode(true) as HTMLElement
  Object.assign(copy.style, { visibility: 'hidden', boxSizing: 'border-box', inset: '0 auto auto 0', width: body.wrap ? '100%' : 'max-content', height: 'auto' })
  box.parentElement.appendChild(copy)
  const [l, t, r, b] = body.ins
  const measure = (left: number, right: number) => {
    Object.assign(copy.style, { padding: `${t}px ${r + right}px ${b}px ${l + left}px` })
    const { width, height } = getComputedStyle(copy)
    return { w: parseFloat(width), h: parseFloat(height) }
  }
  let size: TextSize & { h: number }
  if (!body.wrap) size = measure(0, 0)
  else {
    let at = shape?.box.h ?? 0
    let sides = (shape && frameOfText(shape, shape.box.w, at)) ?? [0, 0, 0, 0]
    size = { h: measure(sides[0], sides[2]).h }
    for (let i = 0; shape && i < 12; i++) {
      const next = heightFor(shape, shape.box.w, size.h)
      if (next === undefined) break
      const then = frameOfText(shape, shape.box.w, next) ?? [0, 0, 0, 0]
      if (Math.abs(then[0] - sides[0]) + Math.abs(then[2] - sides[2]) < 0.25) break
      // (two heights whose lines ask for one another: the taller of them holds the text)
      if (i > 6 && next < at) break
      at = next
      sides = then
      size = { h: measure(sides[0], sides[2]).h }
    }
  }
  copy.remove()
  return size
}

/** what a text says and how, as far as its lines go by it */
export const textKey = (body: TextBody) => JSON.stringify([body.ins, body.wrap, body.paras.map(({ k, ver, runs, ...p }) => [p, runs.map(({ src, ...r }) => r)])])

/**
 * What the texts of `shapes`, of slide `model`, take in the boxes they are given here. Drawn aside in `host`, in the
 * page: its styles and its fonts, as they are now. `coming`: a font is on its way, and they may take another size with it.
 */
export function textSizes(host: HTMLElement, client: DocumentClient, model: SlideModel, shapes: Growing[]): { sizes: (TextSize | undefined)[]; coming: boolean } {
  const doc = host.ownerDocument
  const aside = doc.createElement('div')
  aside.setAttribute('aria-hidden', 'true')
  Object.assign(aside.style, { position: 'absolute', visibility: 'hidden', pointerEvents: 'none', left: '0', top: '0', width: '0', height: '0', overflow: 'hidden' })
  host.appendChild(aside)
  const root = createRoot(aside)
  try {
    // (each on a slide of its own: one may be asked for twice)
    flushSync(() => root.render(shapes.map((el, i) => <SlideView key={i} model={{ ...model, els: [el] }} client={client} scale={1} live={false} />)))
    const sizes = shapes.map((el, i) => {
      const box = aside.children[i]?.querySelector<HTMLElement>('.de-el > .de-txt')
      return box ? textSizeOf(box, el.text, el) : undefined
    })
    return { sizes, coming: doc.fonts?.status === 'loading' }
  } finally {
    root.unmount()
    aside.remove()
  }
}

/** whether two sizes of a text are two (what the eye sees, not what a browser rounds) */
export const differ = (a: TextSize | undefined, b: TextSize | undefined) => !!a && !!b && (Math.abs((a.w ?? 0) - (b.w ?? 0)) >= 0.5 || Math.abs((a.h ?? 0) - (b.h ?? 0)) >= 0.5)
