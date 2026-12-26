import { rotatedRowHeight } from '../../core/xlsx/rowfit'
import { fontPx } from './fit'

type Css = Record<string, string | number | undefined>
type Base = { fontFamily?: string; fontSize?: string | number }

let ctx: CanvasRenderingContext2D | null | undefined
const canvas = () => (ctx === undefined ? (ctx = typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d')) : ctx)

/** the CSS font of a cell: its style over the workbook's base font */
export function fontOf(css: Css, base: Base, basePx: number): string {
  const px = fontPx(css.fontSize as string | number | undefined, basePx)
  return `${css.fontStyle === 'italic' ? 'italic ' : ''}${css.fontWeight === 700 ? 'bold ' : ''}${px}px ${css.fontFamily ?? base.fontFamily ?? 'sans-serif'}`
}

/** width in px of the widest line of `text` as a cell with this style draws it */
export function textWidth(text: string, css: Css, base: Base, basePx: number): number {
  const c = canvas()
  if (!c) return text.length * fontPx(css.fontSize as string | number | undefined, basePx) * 0.56
  c.font = fontOf(css, base, basePx)
  let w = 0
  for (const line of text.split('\n')) w = Math.max(w, c.measureText(line).width)
  return w
}

/**
 * Height in px of `text` wrapped in a cell `width` px wide (the line height and bottom padding of `.de-cell`), for an
 * auto-fit that writes it. `breakWords`: a word wider than the cell breaks, as the grid shows it, so that the height
 * written cuts nothing the view showed (not for a number, which never wraps).
 */
export function wrapHeight(text: string, css: Css, base: Base, basePx: number, width: number, breakWords: boolean): number {
  const el = document.createElement('div')
  Object.assign(el.style, {
    position: 'fixed', left: '-9999px', top: '0', visibility: 'hidden', width: `${Math.max(1, width)}px`, whiteSpace: 'pre-wrap', lineHeight: '1.2',
    font: fontOf(css, base, basePx), fontSize: `${fontPx(css.fontSize as string | number | undefined, basePx)}px`,
  })
  el.style.lineHeight = '1.2'
  if (breakWords) el.style.overflowWrap = 'break-word'
  el.textContent = text
  document.body.appendChild(el)
  const h = el.getBoundingClientRect().height
  el.remove()
  return Math.ceil(h) + 1
}

/** a wrapped cell the view fits its row to: `width` px for its text; `parts`: a rich text, each part with its own style */
export interface Wrapped {
  text: string
  css: Css
  width: number
  parts?: { t: string; css?: object }[]
}

/** heights the view measured, by what decides them. Two halves: when the newer is full the older goes, never all */
const HALF = 50_000
let heights = new Map<string, number>()
let older = new Map<string, number>()
const keep = (key: string, h: number) => {
  if (heights.size >= HALF) {
    older = heights
    heights = new Map()
  }
  heights.set(key, h)
}

/** a font arrived: the heights measured before it are the fallback's */
export const forgetHeights = () => {
  heights.clear()
  older.clear()
}

/**
 * The heights in px of wrapped cells as the grid draws them (a word wider than its cell breaks). Those that have to be
 * laid out are all put in the document at once, so that the page is laid out once for them.
 */
export function wrapHeights(cells: Wrapped[], base: Base, basePx: number): number[] {
  const out = new Array<number>(cells.length)
  /** the elements to lay out, by key, with the cells that wait for each */
  const todo = new Map<string, { el: HTMLElement; at: number[] }>()
  cells.forEach(({ text, css, width, parts }, i) => {
    const font = fontOf(css, base, basePx)
    const px = fontPx(css.fontSize as string | number | undefined, basePx)
    const key = `${width} ${font} ${parts ? JSON.stringify(parts) : text}`
    const h = heights.get(key) ?? older.get(key)
    if (h !== undefined) {
      if (!heights.has(key)) keep(key, h)
      out[i] = h
    } else if (!parts && !/[\r\n]/.test(text) && textWidth(text, css, base, basePx) <= width - 1) {
      // one line that fits (most wrapped cells) is not laid out to be measured
      keep(key, (out[i] = Math.ceil(px * 1.2) + 1))
    } else if (todo.has(key)) todo.get(key)!.at.push(i)
    else {
      const el = document.createElement('div')
      Object.assign(el.style, { width: `${Math.max(1, width)}px`, whiteSpace: 'pre-wrap', overflowWrap: 'break-word', font, fontSize: `${px}px` })
      el.style.lineHeight = '1.2'
      if (parts)
        for (const p of parts) {
          const span = el.appendChild(document.createElement('span'))
          Object.assign(span.style, p.css)
          span.textContent = p.t
        }
      else el.textContent = text
      todo.set(key, { el, at: [i] })
    }
  })
  if (todo.size) {
    const box = document.createElement('div')
    Object.assign(box.style, { position: 'fixed', left: '-9999px', top: '0', visibility: 'hidden' })
    for (const { el } of todo.values()) box.appendChild(el)
    document.body.appendChild(box)
    for (const [key, { el, at }] of todo) {
      const h = Math.ceil(el.getBoundingClientRect().height) + 1
      keep(key, h)
      for (const i of at) out[i] = h
    }
    box.remove()
  }
  return out
}

/** height in px a row needs to show a line of `text` turned by `rot` degrees (255: stacked, a letter per line) */
export function rotatedHeight(text: string, css: Css, base: Base, basePx: number, rot: number): number {
  return rotatedRowHeight(textWidth(text, css, base, basePx), [...text].length, fontPx(css.fontSize as string | number | undefined, basePx), rot)
}
