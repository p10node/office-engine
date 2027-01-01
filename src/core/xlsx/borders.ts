/**
 * Which border is drawn on an edge between two places, for the grid (`XlsxView`) and the printed pages (`draw.ts`)
 * alike. Each cell's format has its own four sides, and the edge two cells share is one line, not one for each.
 *
 * A table style's line is the weakest there is: it shows on an edge only where neither a cell format nor a conditional
 * format gives a line, from either side of it, whatever the weight. Its sides are marked in the format (`weakSides`).
 *
 * A conditional format's line is the strongest: the cell on the other side of the edge does not take it away with the
 * border of its own format. Its sides are marked too (`ruleSides`).
 */
import type { BorderLine as GivenLine, CellCss, FmtPatch, Merge } from './types'

export type Side = 'borderTop' | 'borderBottom' | 'borderLeft' | 'borderRight'

/** a side as `styles.ts` writes it (`1px solid #000`) */
export interface BorderLine {
  w: number
  style: string
  color: string
  /** a table style's: it gives way to any line that is not */
  weak?: boolean
  /** a conditional format's: any line that is not gives way to it */
  rule?: boolean
}

/** the sides as bits of `weakSides` and `ruleSides` */
export const SIDE_BIT: Record<Side, number> = { borderTop: 1, borderBottom: 2, borderLeft: 4, borderRight: 8 }

const WEAK = new WeakMap<BorderLine, BorderLine>()
const RULE = new WeakMap<BorderLine, BorderLine>()

/** the line a format gives one side */
export function lineOf(css: CellCss | undefined, side: Side): BorderLine | undefined {
  const b = parseBorder(css?.[side])
  if (!b) return b
  if (Number(css!.ruleSides) & SIDE_BIT[side]) return marked(RULE, b, 'rule')
  return Number(css!.weakSides) & SIDE_BIT[side] ? marked(WEAK, b, 'weak') : b
}

/** `b` with its mark: one object for all the places that have it, as `b` is */
function marked(all: WeakMap<BorderLine, BorderLine>, b: BorderLine, mark: 'weak' | 'rule'): BorderLine {
  let out = all.get(b)
  if (!out) all.set(b, (out = { ...b, [mark]: true }))
  return out
}

/** of two lines one side may show (a merged cell's place and its first cell): `a`, unless only `b` is not a table's */
export const either = (a: BorderLine | undefined, b: BorderLine | undefined): BorderLine | undefined => (a && b && a.weak && !b.weak ? b : (a ?? b))

export function parseBorder(v: string | number | undefined): BorderLine | undefined {
  if (typeof v !== 'string') return undefined
  // (a sheet has a handful of borders, each asked for by every cell that has it and by its neighbours)
  if (PARSED.has(v)) return PARSED.get(v)
  const m = /^([\d.]+)px (solid|dashed|dotted|double) (.+)$/.exec(v.trim())
  const out = m ? { w: Number(m[1]), style: m[2], color: m[3] } : undefined
  if (PARSED.size >= 4096) PARSED.clear()
  PARSED.set(v, out)
  return out
}
const PARSED = new Map<string, BorderLine | undefined>()

/** how heavy a border is, for the one an edge shows: its width first, then double over single, solid over dashed over dotted */
const strength = (b: BorderLine) => b.w * 4 + (b.style === 'double' ? 3 : b.style === 'solid' ? 2 : b.style === 'dashed' ? 1 : 0)

/**
 * The border drawn on an edge two places share, seen from one of them: its own when it wins, else none. A table's line
 * gives way to any other, and any other to a conditional format's; else the heavier one wins, the right or lower place's
 * when they weigh the same. `first`: the place is left of / above the edge.
 */
export function sharedBorder(mine: BorderLine | undefined, other: BorderLine | undefined, first: boolean): BorderLine | undefined {
  if (!mine || !other) return mine
  if (!mine.weak !== !other.weak) return mine.weak ? undefined : mine
  if (!mine.rule !== !other.rule) return mine.rule ? mine : undefined
  const d = strength(mine) - strength(other)
  return d > 0 || (d === 0 && !first) ? mine : undefined
}

/** the one line of the edge between the place left of / above it (`a`) and the one right of / below it (`b`) */
export const edgeBorder = (a: BorderLine | undefined, b: BorderLine | undefined): BorderLine | undefined => (a && b ? sharedBorder(a, b, true) ?? b : (a ?? b))

/** the line the format of a place gives a side of it */
type Own = (r: number, c: number, side: Side) => BorderLine | undefined
/** whether the sheet has a cell there, if only one with a format */
type Held = (r: number, c: number) => boolean

/**
 * The border a place gives to one side: its own (`own`), and for the edge of a merged cell (`m`) the first cell's where
 * it has none. The right and the bottom edge belong to the cells along them: where there is one (`held`), it alone says
 * what the edge shows. A side inside a merged cell gives nothing.
 */
export function givenBorder(r: number, c: number, side: Side, m: Merge | undefined, own: Own, held: Held): BorderLine | undefined {
  if (!m) return own(r, c, side)
  const outward = side === 'borderLeft' ? c === m.c0 : side === 'borderRight' ? c === m.c1 : side === 'borderTop' ? r === m.r0 : r === m.r1
  if (!outward) return undefined
  return (side === 'borderRight' || side === 'borderBottom') && held(r, c) ? own(r, c, side) : either(own(r, c, side), own(m.r0, m.c0, side))
}

/**
 * What the place (r, c) turns to the row or column `next`, which may lie past hidden ones: a merged cell (`m`) gives
 * the border of its own edge there, also when the row or column of that edge is hidden.
 */
export function facingBorder(r: number, c: number, side: Side, next: number, m: Merge | undefined, own: Own, held: Held): BorderLine | undefined {
  if (m && side === 'borderBottom' && next > m.r1) r = m.r1
  else if (m && side === 'borderTop' && next < m.r0) r = m.r0
  else if (m && side === 'borderRight' && next > m.c1) c = m.c1
  else if (m && side === 'borderLeft' && next < m.c0) c = m.c0
  return givenBorder(r, c, side, m, own, held)
}

export type EdgeSide = 'top' | 'bottom' | 'left' | 'right'

const EDGES: EdgeSide[] = ['top', 'bottom', 'left', 'right']

/** the lines a format puts on the outer edges of its range (null: takes away); an edge it says nothing of is not named */
export function outerEdges(patch: FmtPatch): Partial<Record<EdgeSide, GivenLine | null>> {
  const out: Partial<Record<EdgeSide, GivenLine | null>> = {}
  if (patch.clear || patch.block || patch.xf !== undefined) return out
  for (const side of EDGES) {
    if (patch.lines) {
      if (patch.lines[side] !== undefined) out[side] = patch.lines[side]
    } else if (patch.border === 'none') out[side] = null
    else if (patch.border === 'all' || patch.border === 'outer' || patch.border === side) out[side] = { style: patch.borderStyle ?? 'thin', color: patch.borderColor ?? '#000000' }
  }
  return out
}
