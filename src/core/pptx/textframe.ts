/**
 * Where the text of a shape stands, and the size a shape needs for its text: for the box as it is now, on screen, in a
 * PDF, while it is typed and when the shape is sized to it. The text rectangle depends on the size of the box and the
 * box of a shape that grows to its text on the rectangle, so the size is solved for, not worked out in one step.
 */
import { textMargins, type Adj, type GeomDef } from './geometry'
import type { TPara } from './types'

/** how far in from the box's left, top, right and bottom the text stands, before its own insets (px) */
export type Margins = [number, number, number, number]

/** what of a shape of a slide's model says where its text stands */
export interface Framed {
  geom: string
  adj?: Adj
  /** a custom geometry's definition, where it states a text rectangle */
  frame?: GeomDef
  box: { w: number; h: number; flipH?: boolean; flipV?: boolean }
}

/**
 * The margins of the text rectangle of `shape` at `w` × `h`; undefined where its text has the whole box. A flip mirrors
 * the rectangle with the outline and not the text, which a vertical one turns round: either flip alone swaps the sides.
 */
export function frameOfText(shape: Framed, w = shape.box.w, h = shape.box.h): Margins | undefined {
  const def = shape.geom === 'custom' ? shape.frame : shape.geom
  const m = def ? textMargins(def, w, h, shape.adj) : undefined
  return m && (!shape.box.flipH !== !shape.box.flipV ? [m[2], m[1], m[0], m[3]] : m)
}

/** no box is made larger than this (px) */
const MAX_SIDE = 1e6

/** the least side whose text rectangle has `need` of it (`inner`: the rectangle's side of a box's side, never more) */
function sideFor(need: number, inner: (v: number) => number): number | undefined {
  if (!(need > 0 && need < MAX_SIDE)) return undefined
  if (inner(need) >= need - 0.01) return need
  let lo = need
  let hi = need * 2
  while (inner(hi) < need) {
    if (hi >= MAX_SIDE) return undefined
    hi *= 2
  }
  for (let i = 0; i < 50 && hi - lo > 0.01; i++) {
    const mid = (lo + hi) / 2
    if (inner(mid) < need) lo = mid
    else hi = mid
  }
  return hi
}

/** the height of a box `w` wide whose text rectangle is `need` high */
export function heightFor(shape: Framed, w: number, need: number): number | undefined {
  return sideFor(need, (h) => ((m) => (m ? h - m[1] - m[3] : h))(frameOfText(shape, w, h)))
}

/** the width of a box `h` high whose text rectangle is `need` wide */
export function widthFor(shape: Framed, h: number, need: number): number | undefined {
  return sideFor(need, (w) => ((m) => (m ? w - m[0] - m[2] : w))(frameOfText(shape, w, h)))
}

/**
 * The steps by which the editor shrinks text to fit its shape (`normAutofit`), each as [fontScale, lnSpcReduction]:
 * the lines come closer first, then the text gets smaller, and the first step that fits is taken. No specification gives
 * such steps, and these are not checked against PowerPoint: they are of the kind its files hold, taken from general
 * knowledge of them, and nothing in this repository shows that PowerPoint would choose the same. A file's own values are
 * used as they are.
 */
export const FIT_STEPS: readonly (readonly [number, number])[] = [
  [1, 0], [1, 0.1], [0.925, 0.1], [0.925, 0.2], [0.9, 0.2], [0.85, 0.2], [0.775, 0.2], [0.7, 0.2],
  [0.625, 0.2], [0.55, 0.2], [0.475, 0.2], [0.4, 0.2], [0.325, 0.2], [0.25, 0.2],
]

/**
 * Whether a line from `top` to `bottom` has its place in a room that is `room` high. A quarter of it may be below: the
 * lines here are not of the very height PowerPoint gives them, and the last one of a box made to its text has to stay.
 */
export const lineFits = (top: number, bottom: number, room: number): boolean => bottom - (bottom - top) / 4 <= room

/** a word: letters up to a space, or one character of a writing that has no spaces (Chinese, Japanese, Korean) */
const WORD = /[\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\u{20000}-\u{323af}]|[^\s\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\u{20000}-\u{323af}]+/gu

/** where a text too long for its shape can end before a …, the longest part first: after each word of `line`, or (one word) each letter */
export function wordEnds(line: string): number[] {
  const words = [...line.matchAll(WORD)].map((m) => m.index + m[0].length)
  const first = [...(/^\s*\S+/.exec(line)?.[0] ?? '')]
  const letters: number[] = []
  let at = 0
  for (const c of first) if ((at += c.length) && c.trim()) letters.push(at)
  return [...new Set([...letters, ...words])].sort((a, b) => b - a)
}

/** the index of the first of `n` candidates that `fits`, each smaller than the one before; `n` when none does */
export function firstFit(n: number, fits: (i: number) => boolean): number {
  if (!n || fits(0)) return 0
  let lo = 1
  let hi = n
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (fits(mid)) hi = mid
    else lo = mid + 1
  }
  return lo
}

/**
 * The space above paragraph `i` of a text (px): none above the first one, whatever it says. PowerPoint leaves that out
 * (a box it made as high as its text is saved without it), in a shape and in a table cell.
 */
export const spaceAbove = (p: Pick<TPara, 'spcBef'>, i: number): number => (i ? p.spcBef : 0)

/** paragraph `p` with its text `size` times as large and its lines `line` times as high */
export function scalePara(p: TPara, size: number, line: number): TPara {
  if (size === 1 && line === 1) return p
  const sized = <T extends { sz: number }>(x: T): T => ({ ...x, sz: x.sz * size })
  return {
    ...p,
    runs: p.runs.map(sized),
    endSz: p.endSz * size,
    ...(p.bullet ? { bullet: sized(p.bullet) } : {}),
    ...(p.emptyBullet ? { emptyBullet: sized(p.emptyBullet) } : {}),
    ...(p.plain ? { plain: sized(p.plain) } : {}),
    ...(p.end ? { end: sized(p.end) } : {}),
    ...(line !== 1 ? { lnPct: (p.lnPct ?? 1) * line } : {}),
    spcBef: p.befPct ? p.spcBef * size : p.spcBef,
    spcAft: p.aftPct ? p.spcAft * size : p.spcAft,
  }
}
