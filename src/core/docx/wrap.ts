/**
 * Where a line of text can stand beside the floating objects that text goes around. One rule for the pages of a PDF, the
 * cells of its tables, and the pages on screen. All lengths are px but the distances of a float (pt).
 */
import { markOnly } from './sections'
import type { Block, Clear, Float, ParaStyle, Paragraph } from './types'

const PX = 96 / 72

/**
 * The drop cap a paragraph is: the letter or first word that stands large beside the paragraph after it, and takes no
 * height of its own. Only a few characters of plain text are one: a paragraph that body text was joined into is an
 * ordinary one again. (A right-to-left one is drawn as an ordinary paragraph.)
 */
export function capOf(p: Paragraph): ParaStyle['cap'] {
  if (!p.ps.cap || p.ps.bidi) return
  let n = 0
  for (const x of p.runs) {
    if (x.t !== 'text') return
    n += x.text.length
  }
  return n && n <= 20 ? p.ps.cap : undefined
}

/** a floating object where it stands */
export interface Placed {
  x: number
  y: number
  w: number
  h: number
  fl: Float
}

/** a drop cap as the float text goes around: on its right, `space` pt off */
export const capFloat = (space: number): Float => ({ hRel: 'column', x: 0, vRel: 'paragraph', y: 0, wrap: 'square', side: 'right', dist: [0, space, 0, 0], solid: true })

/**
 * A block that takes no height and stands beside the paragraph after it: a drop cap, a floating table. It goes where
 * that paragraph goes.
 */
export const rides = (b: Block): boolean => (b.t === 'tbl' ? !!b.fl : b.t === 'p' && !!capOf(b))

/** whether a paragraph comes for blocks[i] to go with: the first after it that is not another such block, before `end` */
export function anchorComes(blocks: readonly Block[], i: number, end: number, gone?: (j: number) => boolean): boolean {
  for (let j = i + 1; j < end; j++) {
    const b = blocks[j]
    if (rides(b) || gone?.(j)) continue
    return b.t === 'p' && !markOnly(b)
  }
  return false
}

/**
 * The top a block that is not text (a table) `h` high at [x, x + w) has from `y`: below the floating tables and drop
 * caps it would lie over
 */
export function belowSolid(floats: readonly Placed[], x: number, w: number, y: number, h: number): number {
  let top = y
  for (let again = true, guard = 0; again && guard < 50; guard++) {
    again = false
    for (const f of floats) {
      if (!f.fl.solid) continue
      const [dt, dr, db, dl] = f.fl.dist.map((d) => d * PX)
      const bottom = f.y + f.h + db
      if (bottom <= top + 0.01 || f.y - dt >= top + h - 0.01 || f.x - dl >= x + w - 0.01 || f.x + f.w + dr <= x + 0.01) continue
      top = bottom
      again = true
    }
  }
  return top
}

/** the widest stretch the floats leave of [x, x + w) for a line from `y`, h high; `below`: where the lowest of them ends */
function stretch(floats: readonly Placed[], x: number, w: number, y: number, h: number): { best?: [number, number]; below: number } {
  const end = x + w
  let below = -Infinity
  const blocked: [number, number][] = []
  for (const f of floats) {
    const [dt, dr, db, dl] = f.fl.dist.map((d) => d * PX)
    // (a line that begins at its lower edge is below it: places are sums, a hair apart)
    if (y + h <= f.y - dt || y + 0.01 >= f.y + f.h + db) continue
    const from = f.x - dl
    const to = f.x + f.w + dr
    if (to <= x || from >= end) continue
    below = Math.max(below, f.y + f.h + db)
    if (f.fl.wrap === 'topAndBottom') {
      blocked.push([x, end])
      continue
    }
    // (text on one side only: the other one is taken as well. 'largest': on the side with more room)
    const side = f.fl.side === 'largest' ? (from - x >= end - to ? 'left' : 'right') : f.fl.side
    blocked.push([side === 'right' ? x : from, side === 'left' ? end : to])
  }
  if (!blocked.length) return { below }
  blocked.sort((a, b) => a[0] - b[0])
  let best: [number, number] = [0, 0]
  let at = x
  for (const [a, b] of blocked) {
    if (a > at && a - at > best[1] - best[0]) best = [at, Math.min(a, end)]
    at = Math.max(at, b)
  }
  if (end - at > best[1] - best[0]) best = [at, end]
  return { best, below }
}

/** (a stretch narrower than an inch, or a third of a narrow column, is skipped: the line goes below the floats) */
const enough = (best: [number, number], column: number) => best[1] - best[0] >= Math.min(96, column / 3)

/**
 * Where a line from `top` (h high) can go in the column or cell that is `w` wide from `x`: the widest stretch the floats
 * leave of it, or below them. A float takes its frame and the distances around it, and the side of it that text does not
 * go on (w:wrapText): `x` of the result is measured from the column's.
 */
export function lineRoom(floats: readonly Placed[], x: number, w: number, top: number, h: number, column = w): { x: number; w: number; top: number } {
  let y = top
  for (let guard = 0; guard < 50; guard++) {
    const { best, below } = stretch(floats, x, w, y, h)
    if (!best) return { x: 0, w, top: y }
    if (enough(best, column)) return { x: best[0] - x, w: best[1] - best[0], top: y }
    if (!(below > y)) return { x: 0, w, top: y }
    y = below
  }
  return { x: 0, w, top: y }
}

/**
 * Where the line after a text wrapping break begins, whose place would be `top`: below the floats at that side of it, or
 * at both (`all`), and no lower than it has to.
 */
export function clearedTop(floats: readonly Placed[], x: number, w: number, top: number, h: number, side: Clear): number {
  const free = (y: number) => {
    const { best } = stretch(floats, x, w, y, h)
    return !best || (side !== 'all' && best[1] > best[0] && (side === 'left' ? best[0] <= x + 0.01 : best[1] >= x + w - 0.01))
  }
  const ends = floats.map((f) => f.y + f.h + f.fl.dist[2] * PX).filter((y) => y > top).sort((a, b) => a - b)
  return [top, ...ends].find(free) ?? top
}

/** the text wrapping breaks of a paragraph, in order */
export const clearsIn = (p: Paragraph): Clear[] => p.runs.flatMap((x) => (x.t === 'ref' && x.clears ? x.clears.filter((c) => c !== null) : []))

/**
 * A strip of a column beside floats, `h` high from `y` below the top of a block: how much of it they take at the left
 * and at the right (the whole width: no line stands there). What the pages on screen keep free, as `lineRoom` does.
 */
export interface Band {
  y: number
  h: number
  left: number
  right: number
}

/** the strips of a paragraph whose first line floats push down from its top (no room beside them): `by` further down (px) */
export function lowered(bands: Band[], w: number, by: number): Band[] {
  const first = bands[0]
  if (!by || !first || first.y > 0.01 || first.left < w - 0.01) return bands
  const end = first.h + by
  return [{ ...first, h: end }, ...bands.slice(1).flatMap((b) => (b.y + b.h > end + 0.01 ? [{ ...b, y: Math.max(b.y, end), h: b.y + b.h - Math.max(b.y, end) }] : []))]
}

/**
 * The strips beside the floats of the column or cell `w` wide from `x`, from `top` down, for lines `lh` high: each line
 * is asked for as the PDF asks (`lineRoom`), so two floats that leave different sides of one line leave it what they
 * leave it there. Empty where no float reaches.
 */
export function bandsOf(floats: readonly Placed[], x: number, w: number, top: number, lh: number, column = w): Band[] {
  const end = floats.reduce((y, f) => Math.max(y, f.y + f.h + f.fl.dist[2] * PX), top)
  const out: Band[] = []
  const add = (y: number, h: number, left: number, right: number) => {
    const last = out.at(-1)
    if (last && last.left === left && last.right === right && Math.abs(last.y + last.h - y) < 0.01) last.h += h
    else out.push({ y, h, left, right })
  }
  let y = top
  for (let guard = 0; y < end && lh > 0 && guard < 10_000; guard++) {
    const r = lineRoom(floats, x, w, y, lh, column)
    if (r.top > y + 0.01) {
      // (no room here: the line goes below)
      add(y - top, r.top - y, w, 0)
      y = r.top
      continue
    }
    const right = w - r.x - r.w
    if (r.x > 0.01 || right > 0.01) add(y - top, lh, r.x, right)
    y += lh
  }
  return out
}
