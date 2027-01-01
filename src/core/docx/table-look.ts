/**
 * How a table looks: what its table style gives to each part of it (the whole table, bands, first and last row and
 * column, corners), what the table says itself (w:tblPr) and what each cell says (w:tcPr). The reader, the editor after
 * a command that moves cells, and the writer's reading back of paragraphs all go by the functions here, so that the
 * page shows what the saved file shows when it is opened again. ECMA-376 17.7.6.
 */
import { hexToRgb } from '../color'
import { lineCount, parseLine, styleRank } from './border-lines'
import { headerRows } from './structure'
import type { CellBorders, CellOwn, Table, TableCell, TableLook, TableRegion, TableRow, TableSide } from './types'

/** the columns at most a table is worked out for: Word has 63, a crafted span more than this counts as this */
const MOST = 1000

/** where each cell starts in the grid: its row, its place in the row and its column (row spans occupy following rows) */
export function placeCells<C extends { colSpan: number; rowSpan: number }>(rows: { cells: C[]; before?: number }[], fn: (cell: C, ri: number, ci: number, g: number) => void) {
  /** per grid column, the row after the last that a merged cell covers */
  const until: number[] = []
  rows.forEach((row, ri) => {
    let g = row.before ?? 0
    row.cells.forEach((cell, ci) => {
      while (until[g] > ri) g++
      fn(cell, ri, ci, g)
      const span = Math.max(1, Math.min(cell.colSpan, MOST))
      if (cell.rowSpan > 1) for (let k = g; k < g + span; k++) until[k] = Math.max(until[k] ?? 0, ri + cell.rowSpan)
      g += span
    })
  })
}

/** the columns of the grid: those of w:tblGrid, more where a row reaches further */
export function columnsOf(cols: number, rows: { cells: { colSpan: number; rowSpan: number }[]; before?: number }[]): number {
  let n = cols
  placeCells(rows, (c, _ri, _ci, g) => (n = Math.max(n, g + Math.min(c.colSpan, MOST))))
  return n
}

/** a part of a table with a format of its own, and the rows and columns it covers */
type Part = [type: string, r0: number, r1: number, g0: number, g1: number]

/**
 * The parts of the table the cell at (ri, g) is in, each over those before it: bands, first and last column, first and
 * last row, corners. Bands count from the first row and column after the first one, where that is set apart.
 * `heads`: the header rows at the top (`headerRows`). Word gives all of them the look of the first row, and begins the
 * bands below them (#1335; LibreOffice, DomainMapperTableHandler: "table header implies first row style must be applied").
 */
export function partsAt(look: TableLook, ri: number, g: number, span: number, rows: number, cols: number, heads: number): Part[] {
  const { on } = look
  const out: Part[] = []
  const band = (i: number, first: number, size: number, names: [string, string], put: (name: string, from: number, to: number) => Part) => {
    const k = i - first
    if (k < 0) return
    const n = Math.floor(k / size)
    const from = n * size + first
    out.push(put(names[n % 2], from, from + size - 1))
  }
  const top = on.firstRow ? Math.max(1, heads) : 0
  const right = cols - 1
  const bottom = rows - 1
  if (on.vBand) band(g, on.firstCol ? 1 : 0, look.band[1], ['band1Vert', 'band2Vert'], (name, a, b) => [name, 0, bottom, a, Math.min(b, right)])
  if (on.hBand) band(ri, top, look.band[0], ['band1Horz', 'band2Horz'], (name, a, b) => [name, a, Math.min(b, bottom), 0, right])
  const firstCol = on.firstCol && g === 0
  const lastCol = on.lastCol && cols > 0 && g + span >= cols
  const firstRow = ri < top
  const lastRow = on.lastRow && ri === bottom
  if (firstCol) out.push(['firstCol', 0, bottom, 0, 0])
  if (lastCol) out.push(['lastCol', 0, bottom, right, right])
  if (firstRow) out.push(['firstRow', 0, top - 1, 0, right])
  if (lastRow) out.push(['lastRow', bottom, bottom, 0, right])
  const corner = (name: string, row: boolean, col: boolean, r0: number, r1: number) => {
    if (row && col) out.push([name, r0, r1, g, g + span - 1])
  }
  corner('nwCell', firstRow, firstCol, 0, top - 1)
  corner('neCell', firstRow, lastCol, 0, top - 1)
  corner('swCell', lastRow, firstCol, ri, ri)
  corner('seCell', lastRow, lastCol, ri, ri)
  return out
}

const SIDES = [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const
/** the lines of a cell that stands apart from the others: the table's outer ones are around the table (`tableFrame`) */
const INSIDE = { t: 'insideH', b: 'insideH', l: 'insideV', r: 'insideV' } as const
const OPPOSITE = { t: 'b', b: 't', l: 'r', r: 'l' } as const

/** what a cell is worked out from, and what comes out */
interface Worked {
  cell: TableCell
  ri: number
  g: number
  span: number
  rows: number
  borders: CellBorders
  /** for each side, which part of the style gave its line (0: the table's own lines, or none; -1: the cell or the table said it) */
  rank: Record<TableSide, number>
}

/** `over` put on `under`: what it says (`null` too: none) wins */
const put = <T extends object>(under: T, over: T | undefined): T => (over ? { ...under, ...over } : under)

/**
 * The lines around a table whose cells stand apart (they have lines of their own then), by the sides of the page as
 * `shownCell`; undefined: it has none of its own
 */
export function tableFrame(t: Table): CellBorders | undefined {
  const { look } = t
  if (!look?.gap) return undefined
  const of = { ...look.style.wholeTable?.borders, ...look.own.borders }
  const [r, l] = t.bidi ? [of.left, of.right] : [of.right, of.left]
  return { t: of.top ?? undefined, r: r ?? undefined, b: of.bottom ?? undefined, l: l ?? undefined }
}

/** whether a row is left out. One in which a merged cell begins that goes on below stays: what the cell holds stands there */
export const isHidden = (row: TableRow): boolean => !!row.hidden && !row.cells.some((c) => c.rowSpan > 1)

/** how many of the rows [from, to) are shown */
export function shownRows(t: Table, from: number, to: number): number {
  let n = 0
  for (let r = from; r < Math.min(to, t.rows.length); r++) if (!isHidden(t.rows[r])) n++
  return n
}

const shownTables = new WeakMap<Table, Table>()

/** the table without its hidden rows: as it is on the page (the same one for the same table) */
export function withoutHidden(t: Table): Table {
  if (!t.rows.some(isHidden)) return t
  const have = shownTables.get(t)
  if (have) return have
  const out: Table = {
    ...t,
    rows: t.rows.flatMap((row, ri) => (isHidden(row) ? [] : [row.cells.some((c) => c.rowSpan > 1) ? { ...row, cells: row.cells.map((c) => (c.rowSpan > 1 ? { ...c, rowSpan: shownRows(t, ri, ri + c.rowSpan) } : c)) } : row])),
  }
  shownTables.set(t, out)
  return out
}

/** `t` with every merged cell ending at its last row: an operation may bring one that says it goes on below that */
function endingInside(t: Table): Table {
  const end = t.rows.length
  const over = (ri: number) => (c: TableCell) => ri + c.rowSpan > end
  if (!t.rows.some((row, ri) => row.cells.some(over(ri)))) return t
  return { ...t, rows: t.rows.map((row, ri) => (row.cells.some(over(ri)) ? { ...row, cells: row.cells.map((c) => (over(ri)(c) ? { ...c, rowSpan: end - ri } : c)) } : row)) }
}

/**
 * The fill, the vertical alignment, the margins and the lines of every cell of `t`, worked out from its look and what each
 * cell says itself. A cell with nothing new stays the object it is, so does a table without any new cell.
 * (Every table of the body comes into the document through here: its merged cells are made to end inside it too. For one
 * nested in a cell, `shownRows` stops at its last row.)
 */
export function dressTable(t: Table): Table {
  t = endingInside(t)
  const { look } = t
  if (!look) return t
  const rows = t.rows.length
  const cols = columnsOf(t.cols.length, t.rows)
  const heads = headerRows(t.rows)
  const all: Worked[] = []
  /** whether any part of the style draws lines: only then can two cells say different things of the line between them */
  let lined = false
  const out = new Map<TableCell, TableCell>()
  const dressed: { w: Worked; shd?: string; vAlign?: TableCell['vAlign']; pad: TableCell['pad'] }[] = []
  placeCells(t.rows, (cell, ri, _ci, g) => {
    const span = Math.max(1, Math.min(cell.colSpan, MOST))
    const down = Math.max(1, Math.min(cell.rowSpan, rows - ri))
    const own: CellOwn = cell.own ?? {}
    const w: Worked = { cell, ri, g, span, rows: down, borders: {}, rank: { t: 0, r: 0, b: 0, l: 0 } }
    let shd: string | null | undefined
    let vAlign: CellOwn['vAlign']
    let pad: TableRegion['mar'] = { top: 0, right: 5.4, bottom: 0, left: 5.4 }
    const parts: Part[] = [['wholeTable', 0, rows - 1, 0, cols - 1], ...partsAt(look, ri, g, span, rows, cols, heads)]
    parts.forEach(([type, r0, r1, g0, g1], rank) => {
      const region = look.style[type]
      if (!region) return
      if (region.shd !== undefined) shd = region.shd
      if (region.vAlign) vAlign = region.vAlign
      pad = put(pad!, region.mar)
      if (!region.borders) return
      // (inside the part, the lines between its cells are its insideH and insideV)
      const edge = !rank && look.gap ? INSIDE : ({ t: ri <= r0 ? 'top' : 'insideH', b: ri + down - 1 >= r1 ? 'bottom' : 'insideH', l: g <= g0 ? 'left' : 'insideV', r: g + span - 1 >= g1 ? 'right' : 'insideV' } as const)
      for (const [s] of SIDES) {
        const line = region.borders[edge[s]]
        if (line === undefined) continue
        w.borders[s] = line
        w.rank[s] = rank
        if (rank) lined = true
      }
    })
    // the table's own lines and margins, over the style's
    const edge = look.gap ? INSIDE : ({ t: ri === 0 ? 'top' : 'insideH', b: ri + down >= rows ? 'bottom' : 'insideH', l: g === 0 ? 'left' : 'insideV', r: g + span >= cols ? 'right' : 'insideV' } as const)
    for (const [s] of SIDES) {
      const line = look.own.borders?.[edge[s]]
      if (line !== undefined) (w.borders[s] = line), (w.rank[s] = -1)
    }
    pad = put(put(pad!, look.own.mar), own.mar)
    // what the cell says itself
    for (const [s] of SIDES) {
      const line = own.borders?.[s]
      if (line !== undefined) (w.borders[s] = line), (w.rank[s] = -1)
    }
    if (own.shd !== undefined) shd = own.shd
    if (own.vAlign) vAlign = own.vAlign
    all.push(w)
    dressed.push({
      w,
      // (what the user set here is the cell's own)
      shd: cell.set?.shd ? cell.shd : (shd ?? undefined),
      vAlign: cell.set?.vAlign ? cell.vAlign : vAlign === 'top' ? undefined : vAlign,
      pad: [pad!.top!, pad!.right!, pad!.bottom!, pad!.left!],
    })
  })
  if (lined && !look.gap) shareLines(all, cols)
  for (const { w, shd, vAlign, pad } of dressed) {
    const { cell, borders } = w
    if (cell.shd === shd && cell.vAlign === vAlign && cell.pad?.every((v, i) => v === pad[i]) && SIDES.every(([s]) => cell.borders[s] === borders[s])) continue
    out.set(cell, { ...cell, shd, vAlign, pad, borders })
  }
  if (!out.size) return t
  return {
    ...t,
    rows: t.rows.map((row): TableRow => (row.cells.some((c) => out.has(c)) ? { ...row, cells: row.cells.map((c) => out.get(c) ?? c) } : row)),
  }
}

/**
 * Two cells side by side share a line. Where a part of the style gave one of them a line there, the other takes the
 * same: else the one drawn later would cover it (the line under a first row, by the table's lines of the row below).
 */
function shareLines(all: Worked[], cols: number) {
  /** the last cell at each column, in the order of the rows */
  const at: (Worked | undefined)[] = new Array(cols)
  const meet = (a: Worked, sa: TableSide, b: Worked) => {
    const sb = OPPOSITE[sa]
    const [ra, rb] = [a.rank[sa], b.rank[sb]]
    if (ra === rb || ra < 0 || rb < 0) return
    const [from, side, to, other] = ra > rb ? [a, sa, b, sb] : [b, sb, a, sa]
    // (no line is not one that wins: where one cell says nil, the other's line shows, ECMA-376 17.4.66)
    if (from.borders[side] === 'none') return
    to.borders[other] = from.borders[side]
    to.rank[other] = from.rank[side]
  }
  for (const w of all) {
    const left = w.g > 0 ? at[w.g - 1] : undefined
    if (left && left.g + left.span === w.g && left.ri + left.rows > w.ri) meet(left, 'r', w)
    for (let k = w.g; k < w.g + w.span; k++) {
      const up = at[k]
      if (up && up !== w && up.ri + up.rows === w.ri) meet(up, 'b', w)
      at[k] = w
    }
  }
}

/**
 * The lines and margins of a cell by the sides of the page. A right-to-left table is said as if it were not one and shown
 * mirrored: the line left of a cell is on its right. Its margins are not: Word has them left and right as they are said,
 * if only by w:start and w:end. Screen and PDF both take them from here.
 */
export function shownCell(t: Table, c: TableCell): Pick<TableCell, 'borders' | 'pad'> {
  const borders = settledLines(t)?.get(c) ?? c.borders
  if (!t.bidi) return borders === c.borders ? c : { borders, pad: c.pad }
  return { borders: { t: borders.t, r: borders.l, b: borders.b, l: borders.r }, pad: c.pad }
}

/** a line of a cell as it is weighed: the whole thickness, the number of lines, the order of the kinds, how dark it is */
function weight(css: string | undefined): number[] | undefined {
  const line = parseLine(css)
  if (!line) return undefined
  const [r, g, b] = hexToRgb(line.color)
  return [line.w, lineCount(line.style), styleRank(line.style), -(r + b + 2 * g)]
}
const heavier = (a: number[], b: number[]) => {
  const i = a.findIndex((v, k) => v !== b[k])
  return i >= 0 && a[i] > b[i]
}

/** (lines that CSS and a PDF draw over each other as they should) */
const PLAIN = /^(?:none$|[\d.]+pt (?:solid|dashed|dotted) )/
const settled = new WeakMap<Table, Map<TableCell, TableCell['borders']> | null>()

/**
 * Two cells that have a line between them show the heavier one (ECMA-376 17.4.66). With single lines that can be left to
 * CSS and to the order of drawing; of several lines, or waves, the lighter one would show in the gaps, so both cells are
 * given the same. A side longer than the one it meets keeps its own. Undefined: nothing to settle.
 */
function settledLines(t: Table): Map<TableCell, TableCell['borders']> | undefined {
  let have = settled.get(t)
  if (have !== undefined) return have ?? undefined
  have = null
  const many = (c: TableCell) => SIDES.some(([s]) => c.borders[s] !== undefined && !PLAIN.test(c.borders[s]!))
  if (!t.look?.gap && t.rows.some((r) => r.cells.some(many))) {
    const out = new Map<TableCell, TableCell['borders']>()
    const of = (c: TableCell) => out.get(c) ?? c.borders
    type Placed = { cell: TableCell; ri: number; g: number; rows: number; span: number }
    /** `a`'s side `sa` meets the opposite one of `b` */
    const meet = (a: Placed, sa: 'r' | 'b', b: Placed) => {
      const sb = OPPOSITE[sa]
      const [wa, wb] = [weight(of(a.cell)[sa]), weight(of(b.cell)[sb])]
      /** whether the side of `x` that meets `y` is all within that of `y` */
      const within = (x: Placed, y: Placed) => (sa === 'r' ? x.ri >= y.ri && x.ri + x.rows <= y.ri + y.rows : x.g >= y.g && x.g + x.span <= y.g + y.span)
      const give = (to: Placed, side: TableSide, from: Placed, its: TableSide) => out.set(to.cell, { ...of(to.cell), [side]: of(from.cell)[its] })
      if (wa && (!wb || heavier(wa, wb))) within(b, a) && give(b, sb, a, sa)
      else if (wb && (!wa || heavier(wb, wa))) within(a, b) && give(a, sa, b, sb)
    }
    const at: (Placed | undefined)[] = []
    placeCells(t.rows, (cell, ri, _ci, g) => {
      const w: Placed = { cell, ri, g, rows: Math.max(1, Math.min(cell.rowSpan, t.rows.length - ri)), span: Math.max(1, Math.min(cell.colSpan, MOST)) }
      const left = g > 0 ? at[g - 1] : undefined
      if (left && left.g + left.span === g && left.ri + left.rows > ri) meet(left, 'r', w)
      let last: Placed | undefined
      for (let k = g; k < g + w.span; k++) {
        const up = at[k]
        if (up && up !== last && up.ri + up.rows === ri) meet(up, 'b', w)
        last = up
        at[k] = w
      }
    })
    if (out.size) have = out
  }
  settled.set(t, have)
  return have ?? undefined
}

/** the side of the text a table is at; its indent (`indL`, of one with no `align`) is from that side */
export const tableSide = (t: Table): 'left' | 'center' | 'right' => (t.align === 'center' ? 'center' : (t.align === 'right') !== !!t.bidi ? 'right' : 'left')

/**
 * How far a table reaches past the text around it in a document of Word 2010 or earlier (`DocxMeta.oldTables`), pt: at the
 * side its rows begin by the margin of its first cell, so that the text in it is in line with that around it, and at the
 * other, where its width is a share of the text's, by that of the last cell of the row. A table in a cell does not.
 */
export function tableReach(t: Table): [begin: number, end: number] {
  const cells = t.rows[0]?.cells ?? []
  const gap = t.look?.gap ?? 0
  return [(cells[0]?.pad[3] ?? 0) + gap, (cells[cells.length - 1]?.pad[1] ?? 0) + gap]
}

/** the width (pt) that a table's own is a share of, where the text is `width` wide; `reach`: see `tableReach` */
export const shareOf = (width: number, reach: readonly number[] | undefined): number => width + (reach ? reach[0] + reach[1] : 0)

/**
 * What a floating table of such a document has outside of the place it is given, left and right (pt): the margin of its
 * first cell, and that of the table, whatever its cells say. Its indent counts there, which Word 2013 leaves alone; a
 * right-to-left one keeps its left edge.
 */
export function floatReach(t: Table, reach: readonly number[]): [left: number, right: number] {
  const right = t.look?.own.mar?.right ?? t.look?.style.wholeTable?.mar?.right ?? 5.4
  return [t.bidi ? 0 : reach[0] - (t.indL ?? 0), right]
}

/**
 * How far out of the text a table of such a document begins (pt). One at the side its rows begin goes out only where an
 * indent is said, by it or by its style, if only 0: Word counts that one to the text of the first cell. With none (a file
 * without Word's own table style) it begins at the text itself, though a share of the width still has the margins in it.
 * One put to the other side goes out there, but not in a text box (`boxed`).
 */
export const tableShift = (t: Table, reach: readonly number[] | undefined, boxed?: boolean): number =>
  !reach || (t.align === 'right' ? boxed : t.look?.noIndent) ? 0 : reach[0]

/** where a table `total` wide begins in a column `width` wide, from the column's left edge (px); `reach`, `boxed`: see `tableShift` */
export function tableLeft(t: Table, total: number, width: number, reach?: readonly number[], boxed?: boolean): number {
  const side = tableSide(t)
  const indent = ((t.align ? 0 : (t.indL ?? 0)) - tableShift(t, reach, boxed)) * (4 / 3)
  return side === 'center' ? (width - total) / 2 : side === 'right' ? width - total - indent : indent
}

const lineRoom = (css: string | undefined) => (parseLine(css)?.w ?? 0) * (4 / 3)
const between = new WeakMap<Table, { lines: number[]; unders: number[] }>()

/**
 * The room the lines between the rows of a table take (px), which the rows' heights have in them as in Word: `lines[r]`
 * above row r (at the end, below the last), the widest border of the cells on both sides of it; `unders[r]`: of the cells
 * that end in row r alone. None where cells stand apart: each has its own lines.
 */
export function rowLines(t: Table): { lines: number[]; unders: number[] } {
  let have = between.get(t)
  if (have) return have
  const n = t.rows.length
  const lines = Array<number>(n + 1).fill(0)
  const unders = Array<number>(n).fill(0)
  if (!t.look?.gap)
    t.rows.forEach((row, ri) => {
      for (const cell of row.cells) {
        const last = Math.min(ri + Math.max(1, cell.rowSpan), n) - 1
        lines[ri] = Math.max(lines[ri], lineRoom(cell.borders.t))
        unders[last] = Math.max(unders[last], lineRoom(cell.borders.b))
      }
    })
  unders.forEach((v, ri) => (lines[ri + 1] = Math.max(lines[ri + 1], v)))
  between.set(t, (have = { lines, unders }))
  return have
}

/**
 * How high a row of no exact height is at least (px), 0 where the file does not say. Word gives the height a row says to
 * its text alone: the margins of the cells, the most any of them has, and the lines come on top. `line`: the room the
 * lines above and below the row take of it; the lines of cells that stand apart are added here, the room between them
 * is not.
 */
export function leastHeight(t: Table, ri: number, line: number): number {
  const row = t.rows[ri]
  if (!row.h) return 0
  const most = (of: (c: TableCell) => number) => row.cells.reduce((m, c) => Math.max(m, of(c)), 0)
  const own = t.look?.gap ? most((c) => lineRoom(c.borders.t) + lineRoom(c.borders.b)) : line
  return (row.h + most((c) => c.pad[0]) + most((c) => c.pad[2])) * (4 / 3) + own
}

/** the height (px) the file gives a row on the screen, 0 for none: CSS shares a line between two rows out among them */
export function rowHeight(t: Table, ri: number): number {
  const { lines } = rowLines(t)
  return t.rows[ri].exact ? (t.rows[ri].h ?? 0) * (4 / 3) : leastHeight(t, ri, (lines[ri] + lines[ri + 1]) / 2)
}
