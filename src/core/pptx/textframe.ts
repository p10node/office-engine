/**
 * Where the text of a shape stands, and the size a shape needs for its text: for the box as it is now, on screen, in a
 * PDF, while it is typed and when the shape is sized to it. The text rectangle depends on the size of the box and the
 * box of a shape that grows to its text on the rectangle, so the size is solved for, not worked out in one step.
 */
import { textMargins, type Adj, type GeomDef } from './geometry'
import type { Bullet, TPara, TRun } from './types'

/** how far in from the box's left, top, right and bottom the text stands, before its own insets (px) */
export type Margins = [number, number, number, number]

/** what of a shape of a slide's model says where its text stands */
export interface Framed {
  geom: string
  adj?: Adj
  /** a custom geometry's definition, where it states a text rectangle */
  frame?: GeomDef
  box: { w: number; h: number; rot?: number; flipH?: boolean; flipV?: boolean }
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

/**
 * How far the first line of a paragraph starts from its margin (px). One that hangs starts at the text area's side at the
 * furthest, whatever the file says: PowerPoint lets no line out of it.
 */
export const firstIndent = (p: Pick<TPara, 'indent' | 'marL'>): number => Math.max(p.indent, -p.marL)

/** a line of single spacing, in shares of its text's size */
export const LINE = 1.2

/**
 * How much more than for single spacing the first line of a text is moved down by a line height of `mult` single ones, in
 * shares of the text's size (less than 0 where it is moved up). Of the lines that follow, all of what the spacing adds or
 * takes is above them; the first has a little less added and a little more taken. Measured in PowerPoint with Arial at
 * 70 to 200 %: below 100 % by 1.06, above it by 0.83 of the size for each whole line.
 */
const firstLine = (mult: number) => (mult - 1) * (mult < 1 ? 1.06 : 0.83)

/** by how much less than its line is higher the first line of a text is moved down: the text begins that much higher */
export const firstLead = (mult: number) => firstLine(mult) - (mult - 1) * LINE

export const NO_SHIFT = { down: 0, lead: 0 }

/** the size of the largest text of a paragraph (px), which its lines' height goes by */
export function largest(p: Pick<TPara, 'runs' | 'endSz'>): number {
  let sz = 0
  for (const r of p.runs) if ((r.text || r.br || r.fld) && r.sz > sz && !r.baseline) sz = r.sz
  return ((sz || p.endSz) * 4) / 3
}

/**
 * What puts paragraph `i` of a text, drawn with the CSS `line-height` of its spacing, where PowerPoint has it (px): CSS
 * puts half of what a line is higher under the text, PowerPoint all of it above, so its lines go down by `down`; and the
 * text's first line has `lead` more room above it (or less). Nothing at single spacing. (Lines of one paragraph with text
 * of different sizes all go by the largest; a PDF has each by its own.)
 */
export function lineShift(p: Pick<TPara, 'runs' | 'endSz' | 'lnPct' | 'lnPx'>, i: number): { down: number; lead: number } {
  if (p.lnPx === undefined && (p.lnPct ?? 1) === 1) return NO_SHIFT
  const size = largest(p)
  const mult = p.lnPx !== undefined ? p.lnPx / (size * LINE) : p.lnPct!
  const px = (v: number) => +(v * size).toFixed(2)
  return { down: px(((mult - 1) * LINE) / 2), lead: i ? 0 : px(firstLead(mult)) }
}

/**
 * What a list's mark takes from `r`, the first text of its paragraph (or a line break before that): PowerPoint strikes any
 * mark through with its text, and draws a number bold, slanted and spaced as the text is. Not underlined, not in capitals,
 * not raised, not highlighted.
 */
export const markLook = (r: Partial<Pick<TRun, 'b' | 'i' | 'strike' | 'dstrike' | 'spc'>> | undefined, number: boolean): Pick<Bullet, 'b' | 'i' | 'strike' | 'dstrike' | 'spc'> => ({
  ...(number && r?.b ? { b: true } : {}),
  ...(number && r?.i ? { i: true } : {}),
  ...(number && r?.spc ? { spc: r.spc } : {}),
  ...(r?.strike ? { strike: true } : {}),
  ...(r?.dstrike ? { dstrike: true } : {}),
})

/**
 * Where a list item's mark begins, px from the side its paragraph begins at, and how much room it has: the text begins
 * behind that room, or behind a mark that is wider. PowerPoint puts the mark at the smaller of `marL` and the first line's
 * indent, never outside the box, and leaves no gap where there is no indent.
 */
export const markPlace = (p: Pick<TPara, 'marL' | 'indent'>): { at: number; room: number } => ({ at: Math.max(0, p.marL + Math.min(0, p.indent)), room: Math.abs(p.indent) })

/** paragraph `p` with its text `size` times as large and its lines `line` times as high */
export function scalePara(p: TPara, size: number, line: number): TPara {
  if (size === 1 && line === 1) return p
  const sized = <T extends { sz: number }>(x: T): T => ({ ...x, sz: x.sz * size })
  const mark = (b: Bullet): Bullet => (b.pts ? b : sized(b))
  return {
    ...p,
    runs: p.runs.map(sized),
    endSz: p.endSz * size,
    ...(p.bullet ? { bullet: mark(p.bullet) } : {}),
    ...(p.emptyBullet ? { emptyBullet: mark(p.emptyBullet) } : {}),
    ...(p.plain ? { plain: sized(p.plain) } : {}),
    ...(p.end ? { end: sized(p.end) } : {}),
    ...(line !== 1 ? { lnPct: (p.lnPct ?? 1) * line } : {}),
    spcBef: p.befPct ? p.spcBef * size : p.spcBef,
    spcAft: p.aftPct ? p.spcAft * size : p.spcAft,
  }
}
