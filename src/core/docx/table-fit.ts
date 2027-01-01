import type { XEl } from '../xml'
import { shareOf } from './table-look'
import type { Block, Table, TableCell, TableFit } from './types'

/** a column too narrow for any text in it (pt): the narrowest the editor lets a column be dragged to */
const NARROW = 12
/** the widest a file can say a table or cell is (pt): Word's widest page */
const WIDEST = 1584
/** the width of the text where nothing says it (pt): a Letter page with margins of an inch */
export const TEXT_WIDTH = 468

/** a width as w:tblW and w:tcW say it: in pt, or a share of what is around it (1: all of it). Neither: left to Word */
export interface SaidWidth {
  pt?: number
  pct?: number
}

export const saidWidth = (el: XEl | undefined): SaidWidth => saidAs(el?.a.w, el?.a.type)

/** what `w` of the kind `as` says (`w:w` and `w:type`) */
export function saidAs(said: string | undefined, as: string | undefined): SaidWidth {
  const m = /^\s*(\d+(?:\.\d+)?)(%?)\s*$/.exec(said ?? '')
  const n = m ? Number(m[1]) : 0
  if (!(n > 0)) return {}
  const type = as ?? 'dxa'
  // ("50%", and 2500: fiftieths of a percent)
  if (m![2] || type === 'pct') {
    const pct = m![2] ? n / 100 : n / 5000
    return pct <= 2 ? { pct } : {}
  }
  return type === 'dxa' && n / 20 <= WIDEST ? { pt: n / 20 } : {}
}

/**
 * Whether the columns of a grid are placeholders in a table that is `said` wide: some programs write a grid of 100
 * twips a column, or of none, and leave the widths to Word, which makes the grid anew from the table and its cells.
 * (Many narrow columns are a grid when they add up to about the table.)
 */
export const noGrid = (cols: number[], said: number): boolean => said > 0 && cols.every((w) => !(w >= NARROW)) && said >= 2 * cols.reduce((a, b) => a + (b || 0), 0)

/**
 * The widths of a table whose grid holds only placeholders: the table's own (w:tblW), else what its cells add up to; a
 * column's is the widest cell in it alone, a cell over several shares the rest of its width among those that have none.
 * Undefined: the grid is one, or nothing says better. `blank`: columns a row leaves out (w:gridBefore, w:gridAfter), as
 * wide as it says of them; those no cell stands in and nothing speaks of stay as narrow as the grid has them. `room`: about how wide the text around the table is.
 */
export function tableFit(grid: number[], cells: { g: number; span: number; w: SaidWidth; blank?: boolean }[], table: SaidWidth, fixed: boolean, room: number): TableFit | undefined {
  if (grid.some((w) => w >= NARROW)) return undefined
  const n = cells.reduce((a, c) => Math.max(a, c.g + c.span), 0)
  // (a crafted span is no table)
  if (!n || n > 1000) return undefined
  // (shares and points do not add up: the cells' shares are taken where any has one)
  const kind = cells.some((c) => c.w.pct) ? 'pct' : 'pt'
  const cols = new Array<number>(n).fill(0)
  const over: { g: number; span: number; w: number }[] = []
  for (const { g, span, w } of cells) {
    const v = w[kind]
    if (!v) continue
    if (span === 1) cols[g] = Math.max(cols[g], v)
    else over.push({ g, span, w: v })
  }
  for (const { g, span, w } of over.sort((a, b) => a.span - b.span)) {
    const open: number[] = []
    let rest = w
    for (let k = g; k < g + span; k++) {
      if (cols[k]) rest -= cols[k]
      else open.push(k)
    }
    if (rest > 0) for (const k of open) cols[k] = rest / open.length
  }
  if (cells.some((c) => c.blank)) {
    const held = new Set(cells.flatMap((c) => (c.blank ? [] : Array.from({ length: c.span }, (_, k) => c.g + k))))
    for (let k = 0; k < n; k++) if (!cols[k] && !held.has(k)) cols[k] = Math.max(1, grid[k] ?? 0) / (kind === 'pct' ? room : 1)
  }
  const known = cols.reduce((a, b) => a + b, 0)
  const open = cols.filter((w) => !w).length
  if (open) {
    // the columns nothing speaks of share what the others leave of the table, else are as wide as those are
    const rest = (kind === 'pct' ? 1 : (table.pt ?? 0)) - known
    const each = rest > 0 ? rest / open : known / (n - open) || 1
    for (let k = 0; k < n; k++) cols[k] ||= each
  }
  const sum = cols.reduce((a, b) => a + b, 0)
  const total: SaidWidth = table.pt || table.pct ? table : known ? (kind === 'pct' ? { pct: Math.min(1, sum) } : { pt: Math.min(WIDEST, sum) }) : !fixed && grid.some((w) => w > 0) ? { pct: 1 } : {}
  if (!noGrid(grid, total.pt ?? (total.pct ?? 0) * room)) return undefined
  return { ...total, cols: cols.map((w) => w / sum) }
}

/**
 * Whether two widths of a table are far enough apart for the one it says to count, and not the one its grid has: Word's
 * own grids are not exact, and until Word 2013 a table as wide as the text reached over it by the margins of its cells, and by the room between them
 * (`room`).
 */
export const apart = (a: number, b: number, room = 0) => Math.abs(a - b) > Math.max(NARROW, 0.03 * Math.max(a, b)) + room

/**
 * The widths of a table with a grid, where the table says others: some programs write equal columns and put the real
 * widths into the table or its cells, and Word goes by these. Undefined: the grid counts.
 *
 * With a fixed layout a column is as wide as the first cell says that stands in it alone. Then the table is as wide as
 * w:tblW says, its columns in proportion. But the grid counts where the cells add up to it and the table says something
 * else: so this editor left a table whose columns were dragged. And without a fixed layout where a word would not fit
 * (`least`): Word makes a table wider then, and its grid says how wide.
 */
export function saidFit(grid: number[], cells: { g: number; span: number; w: SaidWidth; least: () => number }[], table: SaidWidth, fixed: boolean, room = 0): TableFit | undefined {
  const n = grid.length
  const sum = grid.reduce((a, b) => a + b, 0)
  const between = room ? { room } : {}
  if (!n || n > 1000 || !grid.every((w) => w > 0) || cells.some((c) => c.g + c.span > n)) return undefined
  const has = (g: number, span: number) => grid.slice(g, g + span).reduce((a, b) => a + b, 0)
  const near = (a: number, b: number) => Math.abs(a - b) <= Math.max(1.5, 0.03 * b)
  const points = cells.filter((c) => c.w.pt)
  // (its columns are those of the cells: what the table says is from before they were dragged)
  if (points.length && points.every((c) => near(c.w.pt!, has(c.g, c.span)))) return undefined
  // (the same, of cells that say shares of the table: those of a row no longer add up to all of it)
  let row = 0
  for (const [i, { g, w }] of cells.entries()) {
    row = (g ? row : 0) + (w.pct ?? 0)
    if (row && !(cells[i + 1]?.g > g) && !(Math.abs(row - 1) <= 0.03)) return undefined
  }
  const cols = [...grid]
  if (fixed) {
    // (a share is one of the table, which is as wide as it says, or as its grid)
    const own = new Array<number>(n).fill(0)
    for (const { g, span, w } of cells) if (span === 1) own[g] ||= w.pt ?? (w.pct ?? 0) * (table.pt ?? sum)
    for (let k = 0; k < n; k++) if (own[k] && !near(own[k], grid[k])) cols[k] = own[k]
  }
  const set = cols.reduce((a, b) => a + b, 0)
  const as = cols.map((w) => w / set)
  const total: SaidWidth = table.pt || table.pct ? table : { pt: Math.min(WIDEST, set) }
  // (about as wide as its grid: as that, as above)
  if (cols.some((w, k) => w !== grid[k])) return total.pct ? { ...total, cols: as, wide: sum, ...between } : { pt: table.pt && !apart(table.pt, sum, room) ? sum : total.pt, cols: as }
  let least = 0
  if (!fixed) for (const c of cells) least = Math.max(least, (c.least() * sum) / has(c.g, c.span))
  if (total.pct) return { ...total, cols: as, grid: { least }, ...between }
  return apart(total.pt!, sum, room) && (total.pt! > sum || total.pt! >= least) ? { ...total, cols: as } : undefined
}

/**
 * The widths a table goes by instead of its grid where the text is `width` pt wide; `reach`: how far it goes out past that
 * (see `tableReach`). There the width it says is known to the point, and Word goes by it where the grid has another.
 */
export function fitIn(t: Pick<Table, 'cols' | 'fit'>, width: number, reach?: readonly number[]): TableFit | undefined {
  const { fit } = t
  const said = (fit?.pct ?? 1) * shareOf(width, reach)
  const other = (grid: number) => (reach ? Math.abs(said - grid) > 4 : apart(said, grid, fit?.room))
  if (fit?.wide) return other(fit.wide) ? { pct: fit.pct, cols: fit.cols } : { pt: fit.wide, cols: fit.cols }
  if (!fit?.grid) return fit
  const has = t.cols.reduce((a, b) => a + b, 0)
  return other(has) && (said > has || said >= fit.grid.least) ? { pct: fit.pct, cols: fit.cols } : undefined
}

/** about how wide the longest word of a cell is, with what stands in the line (pt): what its column is at least, without a fixed layout */
export function leastWidth(blocks: Block[], usual: number): number {
  let most = 0
  for (const b of blocks) {
    if (b.t === 'tbl') most = Math.max(most, b.fit ? 0 : b.cols.reduce((a, c) => a + c, 0))
    if (b.t !== 'p') continue
    let word = 0
    for (const x of b.runs) {
      if (x.t === 'img') most = Math.max(most, 'fl' in x && x.fl ? 0 : x.w)
      if (x.t !== 'text') {
        word = 0
        continue
      }
      const sz = x.s.sz ?? usual
      // (East Asian text breaks anywhere)
      for (const [i, part] of x.text.split(/[\s\u00ad\u200b-]|(?<=[\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef])/).entries()) {
        if (i) word = 0
        word += part.length * sz * 0.5
        most = Math.max(most, word)
      }
    }
  }
  return most
}

/** the widths (pt) of a table's columns where the text is `width` pt wide; `reach`: see `fitIn` */
export function columnWidths(t: Pick<Table, 'cols' | 'fit'>, width: number, reach?: readonly number[]): number[] {
  const fit = fitIn(t, width, reach)
  if (!fit) return t.cols
  const total = fit.pt ?? (fit.pct ?? 1) * shareOf(width, reach)
  return fit.cols.map((c) => +(c * total).toFixed(2))
}

/**
 * The width (pt) a cell gives its content: the columns of the grid it spans (from column `g`, `span` of them), less its
 * margins. (A line of its border stands in the margin.) `cols`: the table's columns where the text is, see `columnWidths`.
 */
export const cellRoom = (cols: number[], g: number, span: number, pad: TableCell['pad']): number =>
  Math.max(1, cols.slice(g, g + Math.max(1, span)).reduce((a, b) => a + b, 0) - (pad?.[1] ?? 0) - (pad?.[3] ?? 0))
