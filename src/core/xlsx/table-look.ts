/**
 * The look a table style gives the cells of a table. It is a layer under the cells' own formats and under the
 * conditional formats, worked out for the block of rows asked for and put on it as looks (`RowOut.cf`), which the
 * grid, the printed pages, the PDF and the web page all draw. Nothing of it is written into a cell or the file.
 *
 * What a cell's format says wins over the table's, property by property: its fill, unless it is that of the Normal
 * style; its font color, unless it is the theme's text color or automatic (`XfInfo.ink`); bold, italic, underline and
 * strikethrough where it has them (a font without one says nothing); and each side of its border, also the side a
 * neighbor gives the same edge. A color of the number format (`[Red]`) shows over the table's font color too.
 *
 * The table's lines are only marked here as the table's (`weakSides`). Which line an edge shows is settled where edges
 * are (`borders.ts`), by those who draw: they know both sides of it, in this block or beside it, shown or hidden.
 */
import { sheetColor } from '../color'
import { borderCss } from './styles'
import { differential, EMPTY_COLS, readDxf } from './condfmt'
import { SIDE_BIT, type Side } from './borders'
import { runsOf, type RowRuns } from './filtered'
import { presetStyle, TABLE_ELEMENTS, type LineStyle, type TableEdge, type Tone } from './table-presets'
import { kid, kids, type XEl } from '../xml'
import type { CellCss, CellOut, CondLook, CondRun, RowOut } from './types'
import type { TableInfo } from './formula/types'
import type { SheetData, XlsxWorkbook } from './workbook'

/** what one element of a table style says */
interface Part {
  b?: boolean
  i?: boolean
  u?: boolean
  strike?: boolean
  color?: string
  background?: string
  /** its lines, as CSS borders */
  lines: Partial<Record<TableEdge, string>>
  /** the rows or columns of one stripe */
  size: number
}

/** a table style by the elements it has, in the order of `TABLE_ELEMENTS` */
type Style = (Part | undefined)[]

const LINE: Record<LineStyle, string> = { thin: '1px solid', medium: '2px solid', thick: '3px solid', double: '3px double' }

function preset(name: string, wb: XlsxWorkbook): Style | undefined {
  const by = presetStyle(name)
  if (!by) return undefined
  const color = ([theme, tint]: Tone) => sheetColor({ n: 'color', a: { theme: String(theme), ...(tint ? { tint: String(tint) } : {}) }, c: [], t: '' }, wb.theme)!
  return TABLE_ELEMENTS.map((element) => {
    const p = by[element]
    if (!p) return undefined
    const lines = Object.fromEntries(Object.entries(p.lines ?? {}).map(([edge, [style, tone]]) => [edge, `${LINE[style]} ${color(tone)}`]))
    return { b: p.b, ...(p.color ? { color: color(p.color) } : {}), ...(p.fill ? { background: color(p.fill) } : {}), lines, size: 1 }
  })
}

/** an element of a style the file defines itself: its differential format, the lines between cells included */
function part(dxf: XEl, col: (el: XEl | undefined) => string | undefined, size: number): Part {
  const { borders, numFmt: _, background, ...font } = readDxf(dxf, col)
  const lines: Part['lines'] = {}
  const set = (edge: TableEdge, line: string | number | undefined) => line !== undefined && (lines[edge] = String(line))
  set('left', borders?.borderLeft)
  set('right', borders?.borderRight)
  set('top', borders?.borderTop)
  set('bottom', borders?.borderBottom)
  for (const edge of ['vertical', 'horizontal'] as const) {
    const el = kid(kid(dxf, 'border'), edge)
    // (read as a side is)
    if (el) set(edge, borderCss({ n: 'border', a: {}, c: [{ ...el, n: 'left' }], t: '' }, col).borderLeft)
  }
  return { ...font, ...(background !== 'transparent' ? { background } : {}), lines, size }
}

const read = new WeakMap<XlsxWorkbook, Map<string, Promise<Style | undefined>>>()

/** the style of that name: the file's own, else the built-in one; undefined: nothing is drawn */
function styleNamed(wb: XlsxWorkbook, name: string): Promise<Style | undefined> {
  let all = read.get(wb)
  if (!all) read.set(wb, (all = new Map()))
  let had = all.get(name)
  if (!had) {
    had = (async () => {
      const { dxfs, col, tableStyles } = await differential(wb, wb.theme)
      const own = tableStyles.find((s) => s.a.name === name)
      if (!own) return preset(name, wb)
      const elements = kids(own, 'tableStyleElement')
      return TABLE_ELEMENTS.map((type) => {
        const el = elements.find((e) => e.a.type === type)
        const dxf = el && dxfs[Number(el.a.dxfId)]
        const size = Math.floor(Number(el?.a.size ?? 1))
        return dxf ? part(dxf, col, size >= 1 && size <= 9 ? size : 1) : undefined
      })
    })().catch((e: Error) => {
      console.warn('[office-engine] a table style is not shown:', e.message)
      return undefined
    })
    all.set(name, had)
  }
  return had
}

/** a shown row of a table, as far as its style tells rows apart */
interface Row {
  id: number
  header: boolean
  total: boolean
  data: boolean
  /** 1 or 2 in a banded table's data rows, 0 elsewhere */
  stripe: number
}

/** a shown column of a table */
interface Col {
  id: number
  first: boolean
  last: boolean
  stripe: number
}

type Has = (r: Row, c: Col) => boolean

/** where each element of the style of a table is, in the order of `TABLE_ELEMENTS` */
function places(look: NonNullable<TableInfo['look']>): Has[] {
  const { firstColumn, lastColumn } = look
  return [
    () => true,
    (r, c) => r.data && c.stripe === 1,
    (r, c) => r.data && c.stripe === 2,
    (r) => r.stripe === 1,
    (r) => r.stripe === 2,
    (_, c) => lastColumn && c.last,
    (_, c) => firstColumn && c.first,
    (r) => r.header,
    (r) => r.total,
    (r, c) => r.header && firstColumn && c.first,
    (r, c) => r.header && lastColumn && c.last,
    (r, c) => r.total && firstColumn && c.first,
    (r, c) => r.total && lastColumn && c.last,
  ]
}

/**
 * The line a style gives the edge between two shown places, `a` above (or left of) `b`; one of them may be outside the
 * table. Of the elements that say something about it, the last one wins.
 */
function edge(style: Style, has: Has[], a: [Row, Col] | undefined, b: [Row, Col] | undefined, inner: TableEdge, aSide: TableEdge, bSide: TableEdge): string | undefined {
  let out: string | undefined
  for (let i = 0; i < style.length; i++) {
    const p = style[i]
    if (!p) continue
    const inA = !!a && has[i](a[0], a[1])
    const inB = !!b && has[i](b[0], b[1])
    const line = inA && inB ? p.lines[inner] : inA ? p.lines[aSide] : inB ? p.lines[bSide] : undefined
    if (line !== undefined) out = line
  }
  return out
}

/** which of the two stripes the `k`-th shown row or column is in */
const stripeOf = (style: Style, first: number, k: number) => {
  const one = style[first]?.size ?? 1
  return k % (one + (style[first + 1]?.size ?? 1)) < one ? 1 : 2
}

const SIDES = Object.keys(SIDE_BIT) as Side[]

/** the rows hidden on a sheet, as runs, with how many are hidden above each */
interface Hidden {
  rev: number
  zero: boolean
  runs: RowRuns
  above: number[]
}

const hiddenBy = new WeakMap<SheetData['rowAttrs'], Hidden>()

/**
 * What a long table asks of the hidden rows (how many are above one, the next one shown) without walking them: found
 * once for the rows as they are.
 */
function hiddenRows(d: SheetData) {
  const rev = d.rowAttrs.rev ?? 0
  let had = hiddenBy.get(d.rowAttrs)
  if (had?.rev !== rev || had.zero !== d.zeroHeight) {
    const rows: number[] = []
    for (const [r, a] of d.rowAttrs) if (d.rowHidden(r, a) !== d.zeroHeight) rows.push(r)
    // (where the sheet hides what its file does not list, `rows` are those shown: hidden is all between them)
    let runs = runsOf(rows)
    if (d.zeroHeight) {
      let next = 0
      const between: [number, number][] = []
      for (const [a, b] of [...runs, [d.rowLimit, d.rowLimit] as const]) {
        if (a > next) between.push([next, a - 1])
        next = b + 1
      }
      runs = between
    }
    let sum = 0
    const above = runs.map(([a, b]) => (sum += b - a + 1) - (b - a + 1))
    hiddenBy.set(d.rowAttrs, (had = { rev, zero: d.zeroHeight, runs, above }))
  }
  const { runs, above } = had
  /** the first run that ends at `r` or after */
  const at = (r: number) => {
    let lo = 0
    let hi = runs.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (runs[mid][1] < r) lo = mid + 1
      else hi = mid
    }
    return lo
  }
  /** the run `r` is in */
  const holds = (r: number) => {
    const i = at(r)
    return runs[i] && runs[i][0] <= r ? runs[i] : undefined
  }
  return {
    shown: (r: number) => !holds(r),
    /** the first row shown after `r` (runs do not touch: the row past one is shown) */
    next: (r: number) => {
      const run = holds(r + 1)
      return run ? run[1] + 1 : r + 1
    },
    /** the number of hidden rows above `r` */
    before: (r: number) => {
      const i = at(r)
      if (i === runs.length) return i ? above[i - 1] + runs[i - 1][1] - runs[i - 1][0] + 1 : 0
      return above[i] + Math.max(0, r - runs[i][0])
    },
  }
}

/** the columns of a row, as spans in column order that do not touch */
type Spans = [number, number][]

/** the first span that ends at `c` or after */
function spanAt(taken: Spans, c: number): number {
  let lo = 0
  let hi = taken.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (taken[mid][1] < c) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** what of [c0, c1] the spans do not hold */
function gaps(taken: Spans, c0: number, c1: number): Spans {
  const out: Spans = []
  let from = c0
  for (let i = spanAt(taken, c0); i < taken.length && taken[i][0] <= c1; i++) {
    if (taken[i][0] > from) out.push([from, taken[i][0] - 1])
    from = taken[i][1] + 1
  }
  if (from <= c1) out.push([from, c1])
  return out
}

/** puts [c0, c1] among the spans, joined with those it touches: a row may have thousands, so they are not copied */
function add(taken: Spans, c0: number, c1: number) {
  const i = spanAt(taken, c0 - 1)
  let j = i
  while (j < taken.length && taken[j][0] <= c1 + 1) j++
  if (j > i) (c0 = Math.min(c0, taken[i][0])), (c1 = Math.max(c1, taken[j - 1][1]))
  taken.splice(i, j - i, [c0, c1])
}

/** the last column of a table that is looked at: a table of a crafted file may name far more than the sheet uses */
const endOf = (t: TableInfo, d: SheetData) => Math.min(t.c1, Math.max(d.maxCol, t.c0) + EMPTY_COLS)

/** the cell at column `c` of those of a row, which are in column order */
function cellAt(cells: CellOut[], c: number): CellOut | undefined {
  let lo = 0
  let hi = cells.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (cells[mid][0] < c) lo = mid + 1
    else hi = mid
  }
  return cells[lo]?.[0] === c ? cells[lo] : undefined
}

/** the looks of the cells of one table, by row: of those in `free`, the columns of each row that are its own */
function tableRuns(wb: XlsxWorkbook, d: SheetData, t: TableInfo, style: Style, free: Map<number, Spans>, own: Map<number, RowOut>): Map<number, CondRun[]> {
  const out = new Map<number, CondRun[]>()
  const look = t.look!
  const has = places(look)
  const xfs = wb.styles.xfs
  const hidden = hiddenRows(d)

  // of each column, what its <col> says, the last one that covers it (each column is visited once: `next` skips those done)
  const end = endOf(t, d)
  const n = end - t.c0 + 1
  const colStyle = new Array<number>(n).fill(0)
  const colHidden = new Array<boolean>(n).fill(false)
  const next = Array.from({ length: n + 1 }, (_, i) => i)
  const unseen = (i: number): number => {
    while (next[i] !== i) i = next[i] = next[next[i]]
    return i
  }
  for (let k = d.colInfo.length - 1; k >= 0; k--) {
    const ci = d.colInfo[k]
    const hi = Math.min(ci.max, end) - t.c0
    for (let i = unseen(Math.min(n, Math.max(0, ci.min - t.c0))); i <= hi; i = unseen(i)) {
      colStyle[i] = Number(ci.x?.style ?? 0) || 0
      colHidden[i] = ci.w === 0
      next[i] = i + 1
    }
  }
  /** the shown columns, and what the style tells them apart by; rows and columns are counted as they are shown */
  const cols: { c: number; col: Col }[] = []
  for (let i = 0; i < n; i++) {
    if (colHidden[i]) continue
    const stripe = look.columnStripes ? stripeOf(style, 1, cols.length) : 0
    cols.push({ c: t.c0 + i, col: { id: 0, first: !cols.length, last: false, stripe } })
  }
  if (!cols.length) return out
  if (end === t.c1) cols[cols.length - 1].col.last = true
  for (const { col } of cols) col.id = col.stripe + (col.first ? 3 : 0) + (col.last ? 6 : 0)

  /** the last of the columns side by side from the i-th on that the style and the columns' own formats treat alike */
  const till = cols.map((_, i) => i)
  const sig = (i: number) => `${cols[i - 1]?.col.id},${cols[i].col.id},${cols[i + 1]?.col.id},${colStyle[cols[i].c - t.c0]}`
  for (let i = cols.length - 2; i >= 0; i--) if (cols[i + 1].c === cols[i].c + 1 && sig(i) === sig(i + 1)) till[i] = till[i + 1]

  const dataFrom = t.r0 + t.headers
  const dataTo = t.r1 - t.totals
  const HEADER: Row = { id: 1, header: true, total: false, data: false, stripe: 0 }
  const TOTAL: Row = { id: 2, header: false, total: true, data: false, stripe: 0 }
  const DATA: Row[] = [0, 1, 2].map((stripe) => ({ id: 3 + stripe, header: false, total: false, data: true, stripe }))
  const dataRow = (k: number) => DATA[look.rowStripes ? stripeOf(style, 3, k) : 0]
  const header = t.headers && hidden.shown(t.r0) ? HEADER : undefined
  const total = t.totals && hidden.shown(t.r1) ? TOTAL : undefined

  const rowStyle = (r: number) => {
    const x = d.rowAttrs.get(r)?.x
    return x && (x.customFormat === '1' || x.customFormat === 'true') ? Number(x.s ?? 0) || 0 : 0
  }

  // one look for all the places alike, so that a block of a long table holds a handful
  const made = new Map<string, CondLook | null>()
  // and the rows without cells that are alike have the same runs: worked out once, however many columns they span
  const alike = new Map<string, CondRun[]>()
  for (const [r, spans] of free) {
    if (!hidden.shown(r)) continue
    const isHeader = r === t.r0 && t.headers > 0
    const isData = r >= dataFrom && r <= dataTo
    /** the data rows shown above this one: the stripes count those, not the ones a filter hides */
    const at = Math.max(dataFrom, Math.min(r, dataTo + 1))
    const k = at - dataFrom - (hidden.before(at) - hidden.before(dataFrom))
    const row = isHeader ? HEADER : isData ? dataRow(k) : TOTAL
    // the shown rows of the table above and below this one
    const up = isHeader ? undefined : k > 0 ? dataRow(k - 1) : header
    const down = isHeader ? (hidden.next(t.r0) <= dataTo ? dataRow(0) : total) : isData ? (hidden.next(r) <= dataTo ? dataRow(k + 1) : total) : undefined
    const cells = own.get(r)?.cells
    const rest = rowStyle(r)
    const kind = !cells?.length && spans.length === 1 && spans[0][0] === t.c0 && spans[0][1] === end ? `${row.id},${up?.id},${down?.id},${rest}` : undefined
    const same = kind === undefined ? undefined : alike.get(kind)
    if (same) {
      // (a copy of the list: the runs of the tables beside it are added to it)
      if (same.length) out.set(r, same.slice())
      continue
    }
    const runs: CondRun[] = []
    for (const [from, to] of spans) {
      let i = 0
      for (let hi = cols.length; i < hi; ) {
        const mid = (i + hi) >> 1
        if (cols[mid].c < from) i = mid + 1
        else hi = mid
      }
      for (; i < cols.length && cols[i].c <= to; i++) {
        const { c, col } = cols[i]
        const cell = cells && cellAt(cells, c)
        const s = cell ? cell[2] : rest || colStyle[c - t.c0]
        const left = cols[i - 1]
        const right = cols[i + 1]
        const formatColor = !!cell?.[4]
        const key = `${row.id},${up?.id},${down?.id},${col.id},${left?.col.id},${right?.col.id},${s},${formatColor}`
        let got = made.get(key)
        if (got === undefined) {
          const xf = xfs[s] ?? xfs[0]
          const css: CellCss = {}
          const said: Partial<Part> = {}
          for (let e = 0; e < style.length; e++) {
            const p = style[e]
            if (!p || !has[e](row, col)) continue
            const { lines: _, size: __, ...props } = p
            for (const [name, v] of Object.entries(props)) if (v !== undefined) (said as Record<string, unknown>)[name] = v
          }
          // (the fill of the Normal style, which every cell has, is none of the cell's own)
          if (said.background !== undefined && (xf.css.background === undefined || xf.css.background === xfs[0].css.background)) css.background = said.background
          if (said.color !== undefined && !formatColor) css.color = xf.ink ?? said.color
          if (said.b !== undefined && xf.css.fontWeight === undefined) css.fontWeight = said.b ? 700 : 400
          if (said.i !== undefined && xf.css.fontStyle === undefined) css.fontStyle = said.i ? 'italic' : 'normal'
          if (said.u || said.strike) {
            const had = String(xf.css.textDecoration ?? '')
            css.textDecoration = [said.u || had.includes('underline') ? 'underline' : '', said.strike || had.includes('line-through') ? 'line-through' : ''].filter(Boolean).join(' ')
          }
          const here: [Row, Col] = [row, col]
          // (in the order of `SIDES`)
          const lines = [
            edge(style, has, up && [up, col], here, 'horizontal', 'bottom', 'top'),
            edge(style, has, here, down && [down, col], 'horizontal', 'bottom', 'top'),
            edge(style, has, left && [row, left.col], here, 'vertical', 'right', 'left'),
            edge(style, has, here, right && [row, right.col], 'vertical', 'right', 'left'),
          ]
          let weak = 0
          SIDES.forEach((side, e) => {
            if (lines[e] === undefined || xf.css[side] !== undefined) return
            css[side] = lines[e]!
            weak |= SIDE_BIT[side]
          })
          if (weak) css.weakSides = weak
          made.set(key, (got = Object.keys(css).length ? { css } : null))
        }
        // past the row's last cell, the columns alike look alike: taken in one, however many they are
        let until = c
        if (till[i] > i && !(cells?.length && cells[cells.length - 1][0] >= c)) {
          let j = till[i]
          while (cols[j].c > to) j--
          until = cols[j].c
          i = j
        }
        if (!got) continue
        const last = runs[runs.length - 1]
        if (last && last[2] === got && last[1] === c - 1) last[1] = until
        else runs.push([c, until, got])
      }
    }
    if (kind !== undefined) alike.set(kind, runs.slice())
    if (runs.length) out.set(r, runs)
  }
  return out
}

/** what the conditional formats say (`over`) laid over what a table style says (`under`); both runs of one row */
function layered(under: CondRun[], over: CondRun[]): CondRun[] {
  const out: CondRun[] = []
  const put = (c0: number, c1: number, look: CondLook) => c0 <= c1 && out.push([c0, c1, look])
  let i = 0
  /** the first column of `under[i]` not put yet */
  let at = under[0]?.[0] ?? 0
  const rest = (until: number) => {
    for (; i < under.length && under[i][0] < until; i++, at = under[i]?.[0] ?? 0) {
      put(at, Math.min(under[i][1], until - 1), under[i][2])
      if (under[i][1] >= until) {
        at = until
        return
      }
    }
  }
  for (const [c0, c1, cf] of over) {
    rest(c0)
    let done = c0
    while (i < under.length && under[i][0] <= c1) {
      const [u0, u1, base] = under[i]
      const a = Math.max(at, u0, c0)
      const b = Math.min(u1, c1)
      put(done, a - 1, cf)
      const css: CellCss = { ...base.css, ...cf.css }
      // (a side the rule gives is its line, not the table's)
      for (const side of SIDES) if (cf.css?.[side] !== undefined && css.weakSides) css.weakSides = Number(css.weakSides) & ~SIDE_BIT[side]
      // (a number format's color, of a rule's number format, shows over the table's)
      if (cf.color !== undefined && cf.css?.color === undefined) delete css.color
      put(a, b, { ...cf, css })
      done = b + 1
      if (u1 > c1) {
        at = c1 + 1
        break
      }
      i++
      at = under[i]?.[0] ?? 0
    }
    put(done, c1, cf)
  }
  rest(Infinity)
  return out
}

/**
 * Puts the looks of the tables of a sheet on `rows` (the rows [r0, r1) of a block, in order), under the looks they
 * have already, adding the rows that have none. Returns whether the sheet has a styled table at all.
 */
export async function addTableLooks(wb: XlsxWorkbook, sheet: number, d: SheetData, r0: number, r1: number, rows: RowOut[]): Promise<boolean> {
  const name = wb.sheets[sheet]?.name
  const tables = wb.tables.filter((t) => t.look && t.sheet === name)
  if (!tables.length) return false
  const by = new Map(rows.map((x) => [x.r, x]))
  /** what the tables say of each row */
  const under = new Map<number, CondRun[]>()
  // Excel allows no table over another: of a file's that does so, a cell is the first one's that has it, and one with
  // nothing left in the block is not worked out
  const taken = new Map<number, Spans>()
  for (const t of tables) {
    const free = new Map<number, Spans>()
    const end = endOf(t, d)
    for (let r = Math.max(r0, t.r0), to = Math.min(r1 - 1, t.r1); r <= to; r++) {
      const had = taken.get(r)
      const left: Spans = had ? gaps(had, t.c0, end) : [[t.c0, end]]
      if (!left.length) continue
      free.set(r, left)
      if (tables.length < 2) continue
      if (had) add(had, t.c0, end)
      else taken.set(r, [[t.c0, end]])
    }
    if (!free.size) continue
    const style = await styleNamed(wb, t.look!.name)
    if (!style) continue
    for (const [r, runs] of tableRuns(wb, d, t, style, free, by)) {
      const had = under.get(r)
      if (had) for (const run of runs) had.push(run)
      else under.set(r, runs)
    }
  }
  let added = false
  for (const [r, runs] of under) {
    // (the tables of a row share no column, but may stand in any order)
    runs.sort((a, b) => a[0] - b[0])
    const row = by.get(r)
    if (row) row.cf = row.cf ? layered(runs, row.cf) : runs
    else {
      rows.push({ r, cells: [], cf: runs })
      added = true
    }
  }
  if (added) rows.sort((a, b) => a.r - b.r)
  return true
}
