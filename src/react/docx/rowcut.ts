/**
 * A table row cut between lines of its cells, where a page ends: each cell goes on in a second part of the row. The
 * rules are those of the PDF (`take` in `core/docx/layout/blocks.ts`), on the lines the view measured: a cell is cut at
 * the last line that fits, without the widow control a paragraph of the body has. Of a table in a cell the first row
 * that does not fit is cut in the same way.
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
  /** a nested table: the rows it is not cut before, as what a merged cell holds reaches below that place */
  joined?: Set<number>
  /** a nested table: where each of its rows can be cut, and the room between two rows whose cells stand apart (px) */
  rows?: (RowUnits | undefined)[]
  gap?: number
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

/**
 * where a cell goes on: line `l` of block `b`; `b` past the last block when it has all been shown. `row`: row `l` of a
 * nested table goes on from that break
 */
export interface Cur {
  b: number
  l: number
  row?: RowBreak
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

/** where line or row `i` of a block begins, above it half the room between two rows that stand apart */
const edge = (x: BlockUnits, i: number): number => x.ys[i] - (i && i < x.ys.length - 1 ? (x.gap ?? 0) / 2 : 0)

/** where what a cell shows from `from` on begins (of a row that goes on only its rest is there) */
const startOf = (x: BlockUnits, { l, row }: Cur): number => (row ? x.ys[l + 1] - (l + 2 < x.ys.length ? (x.gap ?? 0) : 0) - row.rest : l ? edge(x, l) : x.top)

/** whether anything of the block a cell goes on with at `to` is shown above that, in a part that begins at `from` */
export const showsSome = (from: Cur | undefined, to: Cur): boolean => {
  const same = from?.b === to.b ? from : undefined
  return to.l > (same?.l ?? 0) || (to.row?.used ?? 0) > (same?.row?.used ?? 0)
}

/** whether a row cut at `brk` goes on with a line of which the offset it starts at is not read (see `BlockUnits.at`) */
export const unreadAt = (row: RowUnits | undefined, brk: RowBreak): boolean =>
  brk.cur.some((c, i) => {
    const x = row?.cells[i]?.blocks[c.b]
    return !!x && (c.row ? unreadAt(x.rows?.[c.l], c.row) : c.l > 0 && !!x.text && !x.at)
  })

/** what a cell shows from `from` in `room` px: where it goes on, how far it reaches, whether anything of it is there */
function cellPart(c: CellUnits, from: Cur, room: number, force: boolean): { to: Cur; reach: number; some: boolean } {
  const n = c.blocks.length
  const fresh = !from.b && !from.l && !from.row
  if (from.b >= n) return { to: from, reach: 0, some: false }
  // (what goes on stands at the top of its part, without the cell's padding above)
  const origin = fresh ? 0 : startOf(c.blocks[from.b], from)
  let reach = fresh ? c.pt : 0
  let some = false
  for (let b = from.b; b < n; b++) {
    const x = c.blocks[b]
    const last = b === n - 1
    const k = b === from.b ? from.l : 0
    const at = b === from.b ? from.row : undefined
    const lines = x.ys.length - 1
    // (the space after the last one needs no room)
    const end = (last ? x.ys[lines] + c.pb : x.bottom) - origin
    if (end <= room + EPS) {
      reach = end
      some = true
      continue
    }
    let j = 0
    let r = k
    // (rows that take no place show nothing: there is no cut below them alone)
    const bare = (i: number) => x.ys[i] - x.ys[k] < EPS
    for (let i = k + 1; i < lines && edge(x, i) - origin <= room + EPS; r = i++) if (!x.joined?.has(i) && !bare(i)) j = i
    // the row of a nested table that does not fit is cut itself: one that may not be split only where nothing is above it
    const row = x.rows?.[r]
    const alone = force && !some && bare(r)
    if (row && !row.exact && (alone || !row.cantSplit)) {
      const top = r === k && at ? 0 : x.ys[r] - origin
      const part = cutRow(row, r === k ? at : undefined, room - top, alone)
      if (part?.to) return { to: { b, l: r, row: part.to }, reach: top + part.h, some: true }
    }
    // (at the top of a page one line goes on it whatever its height)
    if (!j && force && !some) {
      let i = k + 1
      while (i < lines && (x.joined?.has(i) || bare(i))) i++
      if (i >= lines) return { to: { b: b + 1, l: 0 }, reach: x.ys[lines] - origin, some: true }
      j = i
    }
    if (j) return { to: { b, l: j }, reach: edge(x, j) - origin, some: true }
    return { to: { b, l: k, ...(at ? { row: at } : {}) }, reach, some }
  }
  return { to: { b: n, l: 0 }, reach, some }
}

/**
 * The part of a row that goes into `room` px, from `at` (undefined: its start). `force`: it is at the top of a page. `to` undefined: all that is left is in it. Undefined: the row is not cut here — every cell
 * that starts in it shows its first line with the others.
 */
export function cutRow(row: RowUnits, at: RowBreak | undefined, room: number, force: boolean): { h: number; to?: RowBreak } | undefined {
  const used = at?.used ?? 0
  if (!at && row.min > room + EPS && !force) return undefined
  const take = (force: boolean) => {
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
    return { cur, h, some, each, all }
  }
  let t = take(false)
  // (what no page has room for goes on one where no cell shows anything else)
  if (force && !(t.some && t.each)) t = take(true)
  const { cur, some, each, all } = t
  let { h } = t
  // (a height the file asks for is there, over as many parts as it takes)
  const rest = row.want - used
  if (all && h < rest && rest <= room + EPS) h = rest
  else if (all && force && rest > room) h = room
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
    h = Math.max(h, last.ys[last.ys.length - 1] + c.pb - startOf(x, from))
  })
  return h
}
