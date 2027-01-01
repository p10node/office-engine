/**
 * A table row cut between lines of its cells, where a page ends: each cell goes on in a second part of the row. The
 * rules are those of the PDF (`take` in `core/docx/layout/blocks.ts`), on the lines the view measured: a cell is cut at
 * the last line that fits, without the widow control a paragraph of the body has.
 */

/** a paragraph, a nested table or anything else in a cell: where it can be cut (px from the row's top) */
export interface BlockUnits {
  /** the top of its box and the bottom of it, space around included */
  top: number
  bottom: number
  /** its lines (a paragraph) or rows (a nested table): the top of each and the bottom of the last */
  ys: number[]
  /** paragraph: the offset each line starts at, read for the rows a page cuts */
  at?: (number | undefined)[]
  /** a paragraph: its lines are of characters, `at` says which */
  text?: boolean
  /** a nested table: the rows it is not cut before, as a merged cell is over that place */
  joined?: Set<number>
}

export interface CellUnits {
  /** padding and border above and below the content (px) */
  pt: number
  pb: number
  blocks: BlockUnits[]
  /** merged down over several rows: all of it stays in the first part of the row it starts in */
  merged: boolean
}

export interface RowUnits {
  cells: CellUnits[]
  /** the height of the row (px) */
  h: number
  /** the height the file asks for (px), 0: none */
  want: number
  /** not split: "cant split" (still cut at the top of a page it does not fit), or a height that is exact (never) */
  cantSplit: boolean
  exact: boolean
  /** what the first part of the row has to hold at least, for the merged cells in it and above it (px) */
  min: number
}

/** where a cell goes on: line `l` of block `b`; `b` past the last block when it has all been shown */
export interface Cur {
  b: number
  l: number
}

export interface RowBreak {
  cur: Cur[]
  /** the height of the part above the break (px) */
  h: number
  /** how much of the row is above it, and the height of what is below */
  used: number
  rest: number
}

const EPS = 0.01

/** what a cell shows from `from` in `room` px: where it goes on, how far it reaches, whether anything of it is there */
function cellPart(c: CellUnits, from: Cur, room: number, force: boolean): { to: Cur; reach: number; some: boolean } {
  const n = c.blocks.length
  const fresh = !from.b && !from.l
  if (from.b >= n) return { to: from, reach: 0, some: false }
  const first = c.blocks[from.b]
  // (what goes on stands at the top of its part, without the cell's padding above)
  const origin = fresh ? 0 : from.l ? first.ys[from.l] : first.top
  let reach = fresh ? c.pt : 0
  let some = false
  for (let b = from.b; b < n; b++) {
    const x = c.blocks[b]
    const last = b === n - 1
    const k = b === from.b ? from.l : 0
    const lines = x.ys.length - 1
    // (the space after the last one needs no room)
    const end = (last ? x.ys[lines] + c.pb : x.bottom) - origin
    if (end <= room + EPS) {
      reach = end
      some = true
      continue
    }
    let j = 0
    for (let i = k + 1; i < lines && x.ys[i] - origin <= room + EPS; i++) if (!x.joined?.has(i)) j = i
    // (at the top of a page one line goes on it whatever its height)
    if (!j && force && !some) {
      let i = k + 1
      while (i < lines && x.joined?.has(i)) i++
      if (i >= lines) return { to: { b: b + 1, l: 0 }, reach: x.ys[lines] - origin, some: true }
      j = i
    }
    if (j) return { to: { b, l: j }, reach: x.ys[j] - origin, some: true }
    return { to: { b, l: k }, reach, some }
  }
  return { to: { b: n, l: 0 }, reach, some }
}

/**
 * The part of a row that goes into `room` px, from `at` (undefined: its start). `force`: it is at the top of a page. `to` undefined: all that is left is in it. Undefined: the row is not cut here — every cell
 * that starts in it shows its first line with the others.
 */
export function cutRow(row: RowUnits, at: RowBreak | undefined, room: number, force: boolean): { h: number; to?: RowBreak } | undefined {
  const used = at?.used ?? 0
  if (!at && row.min > room + EPS) {
    if (!force) return undefined
    // (as high as the text of a merged cell makes it: the others fill that)
    room = row.min
  }
  const cur: Cur[] = []
  let h = at ? 0 : row.min
  let some = false
  let each = true
  let all = true
  for (let i = 0; i < row.cells.length; i++) {
    const c = row.cells[i]
    const n = c.blocks.length
    const from = at?.cur[i] ?? { b: 0, l: 0 }
    if (c.merged) {
      cur.push({ b: n, l: 0 })
      continue
    }
    const part = cellPart(c, from, room, force)
    cur.push(part.to)
    h = Math.max(h, part.reach)
    some ||= part.some
    if (!at && n && !part.some) each = false
    if (part.to.b < n) all = false
  }
  // (a height the file asks for is there, over as many parts as it takes)
  const rest = row.want - used
  if (all && h < rest && rest <= room + EPS) h = rest
  else if (all && force && rest > room) h = Math.max(h, room)
  if (all && h >= rest - EPS) return { h }
  if (!force && (!some || !each || h > room + EPS || h <= EPS)) return undefined
  // (nothing left to show, and nowhere to go on: the row ends here)
  if (h <= EPS) return { h: Math.max(0, Math.min(room, rest)) }
  return { h, to: { cur, h, used: used + h, rest: restOf(row, cur, used + h) } }
}

/** the height of what is left of a row below a break */
function restOf(row: RowUnits, cur: Cur[], used: number): number {
  let h = Math.max(0, row.want - used)
  row.cells.forEach((c, i) => {
    const from = cur[i]
    const x = c.blocks[from.b]
    if (!x || c.merged) return
    const last = c.blocks[c.blocks.length - 1]
    h = Math.max(h, last.ys[last.ys.length - 1] + c.pb - (from.l ? x.ys[from.l] : x.top))
  })
  return h
}
