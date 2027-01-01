/**
 * The room floats take of a paragraph of a page on screen: its strips (`bandsOf`, the rule of the PDF's lines), and the
 * floats of the browser that keep them free, which the lines of the paragraph then go round. Strips go about as a string,
 * so that a paragraph is drawn again only when they change.
 */
import type { CSSProperties, ReactNode } from 'react'
import type { Band } from '../../core/docx/wrap'
import type { ParaStyle } from '../../core/docx/types'

const PX = 96 / 72
/** px */
const SLACK = 0.25
const n2 = (v: number) => +v.toFixed(2)

/** strips of a column or cell `w` px wide, their places from the top of a block */
export const encodeStrips = (w: number, bands: readonly Band[]): string => (bands.length ? `${n2(w)};${bands.map((b) => `${n2(b.y)},${n2(b.h)},${n2(b.left)},${n2(b.right)}`).join(';')}` : '')

export function decodeStrips(s: string): { w: number; bands: Band[] } {
  const [w, ...rest] = s.split(';')
  return { w: Number(w), bands: rest.map((x) => x.split(',').map(Number)).map(([y, h, left, right]) => ({ y, h, left, right })) }
}

/** what of the strips of a paragraph is beside a part of it, which begins at `from` and ends at `end` (from its top, px) */
export function partStrips(s: string | undefined, from: number, end: number): string | undefined {
  if (!s) return undefined
  const { w, bands } = decodeStrips(s)
  const out = bands.flatMap((b) => {
    const y = Math.max(b.y, from)
    const h = Math.min(b.y + b.h, end) - y
    return h > 0.01 ? [{ ...b, y: y - from, h }] : []
  })
  return encodeStrips(w, out) || undefined
}

/**
 * The floats that keep the strips of a paragraph free, to be the first it holds, and the indent its first line has
 * beside them. `top`: how far below the paragraph's own top its lines begin (px); `first`: the part with its first line;
 * `clears`: the browser takes a line of it below the floats of one side (a text wrapping break): there is none after the
 * last strip of a side.
 */
export function stripsOf(sig: string, ps: ParaStyle, top: number, first: boolean, clears = false): { floats: ReactNode[]; textIndent?: string } {
  const { w, bands } = decodeStrips(sig)
  // (of a right-to-left paragraph the start is its right)
  const [start, end] = [(ps.indL ?? 0) * PX, (ps.indR ?? 0) * PX]
  const [indL, indR] = ps.bidi ? [end, start] : [start, end]
  const floats: ReactNode[] = []
  let at = 0
  let textIndent: string | undefined
  let indent: ReactNode
  const lastOf = (is: (b: Band) => boolean) => bands.reduce((last, b, i) => (is(b) ? i : last), -1)
  const [lastL, lastR] = !clears ? [bands.length, bands.length] : [lastOf((b) => b.left > 0), lastOf((b) => b.right > 0 && b.left < w - 0.01)]
  bands.forEach((b, i) => {
    let y = Math.max(0, b.y - top)
    let h = b.y + b.h - top - y
    if (h <= SLACK * 2) return
    const full = b.left >= w - 0.01
    // At the top of the paragraph, no line beside: a block, not a float, takes the lines down. (A browser sets text into
    // the overhang of a hanging indent beside a float of the whole width.) The indent of the first line is then given by
    // an element of its own, as `text-indent` is not applied after a block.
    if (full && first && y < 0.01) {
      floats.push(<span key={`l${i}`} className="de-wrap" aria-hidden contentEditable={false} style={{ height: n2(h) }} />)
      const ind = (ps.indFirst ?? 0) * PX
      if (ind) {
        indent = <span key="in" className="de-wrap-indent" aria-hidden contentEditable={false} style={{ marginLeft: ps.bidi ? undefined : n2(ind), marginRight: ps.bidi ? n2(ind) : undefined }} />
        textIndent = '0px'
      }
      at = y + h
      return
    }
    // (a strip is for the lines it was worked out for: the lines before and after, which end and begin where it does,
    // are not to be taken for the rounding of a browser's lengths)
    // (one of the whole width goes down to its end: the lines after it are counted from there)
    y += SLACK
    h -= full ? SLACK : SLACK * 2
    const left = full ? '100%' : b.left > 0 ? Math.max(0, b.left - indL) : 0
    const right = !full && b.right > 0 ? Math.max(0, b.right - indR) : 0
    const float = (key: string, side: 'left' | 'right', width: number | string, height: number) => (
      <span key={key} className="de-wrap" aria-hidden contentEditable={false} style={{ float: side, clear: side, width, height: n2(height) } as CSSProperties} />
    )
    // (down to the strip by floats of no width, which take nothing: a margin above a float would be taken with it)
    const add = (l: string, r: string, wl: number | string, wr: number, height: number) => {
      if (i <= lastL) floats.push(float(l, 'left', wl, height))
      if (i <= lastR) floats.push(float(r, 'right', wr, height))
    }
    if (y - at > 0.01) add(`a${i}`, `b${i}`, 0, 0, y - at)
    add(`l${i}`, `r${i}`, left, right, h)
    // the first line begins where the indent says or beside the float, whichever is further in (as in the PDF)
    const beside = ps.bidi ? b.right : b.left
    if (first && y < 1 && beside > 0 && !full) textIndent = `${n2(Math.max(beside, start + (ps.indFirst ?? 0) * PX) - Math.max(start, beside))}px`
    at = y + h
  })
  // (after the floats: one as wide as the column that comes after it would not keep the second line free)
  if (indent) floats.push(indent)
  return { floats, textIndent }
}
