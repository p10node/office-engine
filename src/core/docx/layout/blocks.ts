/**
 * Blocks laid out without pages: a paragraph's box (spacing, borders, shading around its lines), blocks stacked in a
 * box of a width (table cells, headers, footers, notes, text boxes) and tables (column widths, row heights, merged
 * cells, borders, shading). The page flow (`flow.ts`) places them and cuts them between lines and rows.
 */
import { rectPath } from '../../draw/path'
import type { DrawItem, Rgba, Seg } from '../../draw/types'
import type { Block, Border, NoteRef, Paragraph, ParaStyle, Table, TableCell } from '../types'
import type { Env, FieldValues } from './env'
import { breakPara, color, drawLine, lineFrom, measurePara, PX, type FloatObj, type Line, type MPara, type Room } from './para'

/** where what is drawn goes, and what the page is told of */
export interface Sink {
  /** in front of the floats behind the text */
  items: DrawItem[]
  /** behind the text */
  back: DrawItem[]
  /** a bookmark at y */
  anchor(name: string, y: number): void
  /** a heading (outline level 0-8) at y */
  heading(title: string, level: number, y: number): void
  /** a float of a paragraph whose top is at `y`, in a column whose left edge is at `x` */
  float(f: FloatObj, x: number, y: number): void
}

/** a paragraph laid out: its lines and the room around them */
export interface PBox {
  m: MPara
  lines: Line[]
  /** px: space above and below (after contextual spacing) */
  before: number
  after: number
  /** the border's room above and below the lines (borders and their padding) */
  padT: number
  padB: number
  /** joined with the paragraph above / below into one bordered box (same borders): no border between them */
  joinTop: boolean
  joinBottom: boolean
  /** the column's width */
  width: number
}

const bw = (b: Border | undefined) => (b ? b.w * PX : 0)
/** the room between a paragraph's text and a border (its w:space) */
const bs = (b: Border | undefined) => (b?.space ?? 0) * PX

const sameBorder = (a?: Border, b?: Border) => (!a && !b) || (!!a && !!b && a.w === b.w && a.style === b.style && a.color === b.color && a.space === b.space)

/** two paragraphs one below the other are one bordered box: the same borders and indents */
export function joined(a: ParaStyle, b: ParaStyle): boolean {
  if (!(a.bTop || a.bBottom || a.bLeft || a.bRight)) return false
  return sameBorder(a.bTop, b.bTop) && sameBorder(a.bBottom, b.bBottom) && sameBorder(a.bLeft, b.bLeft) && sameBorder(a.bRight, b.bRight) && (a.indL ?? 0) === (b.indL ?? 0) && (a.indR ?? 0) === (b.indR ?? 0)
}

/** a paragraph's own spacing, as its neighbors leave it (contextual spacing between paragraphs of one style) */
function spacing(p: Paragraph, prev: Block | undefined, next: Block | undefined): { before: number; after: number } {
  const ctx = p.ps.contextual
  const before = ctx && prev?.t === 'p' && prev.sid === p.sid ? 0 : (p.ps.before ?? 0) * PX
  const after = ctx && next?.t === 'p' && next.sid === p.sid ? 0 : (p.ps.after ?? 0) * PX
  return { before, after }
}

/** Lays a paragraph out `width` px wide (its column), the room floats leave given by `room`. */
export async function paraBox(env: Env, p: Paragraph, width: number, f: FieldValues, prev?: Block, next?: Block, room?: (top: number, h: number, first: boolean) => Room): Promise<PBox> {
  const m = await measurePara(env, p, f)
  const { before, after } = spacing(p, prev, next)
  const joinTop = prev?.t === 'p' && joined(prev.ps, p.ps)
  const joinBottom = next?.t === 'p' && joined(p.ps, next.ps)
  const padT = p.ps.bTop && !joinTop ? bw(p.ps.bTop) + bs(p.ps.bTop) : 0
  const padB = p.ps.bBottom && !joinBottom ? bw(p.ps.bBottom) + bs(p.ps.bBottom) : 0
  const lines = breakPara(m, width, room && ((top, h, first) => room(top + before + padT, h, first)))
  return { m, lines, before, after, padT, padB, joinTop, joinBottom, width }
}

/** the height of lines [from, to) of a paragraph box with what goes above the first and below the last */
export function partH(pb: PBox, from: number, to: number, withAfter = true): number {
  const n = pb.lines.length
  if (to <= from) return 0
  const top = from === 0 ? 0 : pb.lines[from].top
  const bottom = pb.lines[to - 1].top + pb.lines[to - 1].h
  return (from === 0 ? pb.before + pb.padT : 0) + bottom - top + (to === n ? pb.padB + (withAfter ? pb.after : 0) : 0)
}

/** the plain text of a paragraph (outline titles) */
export function paraText(p: Paragraph): string {
  let s = ''
  for (const x of p.runs) if (x.t === 'text' || x.t === 'ref') s += x.text
  return s.replace(/[\t\n\r]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 300)
}

/**
 * Draws lines [from, to) of a paragraph box with the top of the part at (x, y): x is its column's left edge. Returns
 * the height drawn.
 */
export function drawPara(pb: PBox, from: number, to: number, x: number, y: number, sink: Sink, withFloats = true): number {
  const p = pb.m.p
  const ps = p.ps
  const n = pb.lines.length
  const first = from === 0
  const last = to === n
  const h = partH(pb, from, to, false)
  const top = y + (first ? pb.before : 0)
  const shift = first ? pb.before + pb.padT : -pb.lines[from].top
  // the box of shading and borders: around the text between the indents, the borders' padding outside it
  const bl = ps.bLeft ? bs(ps.bLeft) + bw(ps.bLeft) / 2 : 0
  const br = ps.bRight ? bs(ps.bRight) + bw(ps.bRight) / 2 : 0
  const boxL = x + pb.m.padL - bl
  const boxR = x + pb.width - pb.m.padR + br
  // (a part joined to the one above / below reaches it: no gap between their shadings or side borders)
  const boxT = top - (first && pb.joinTop ? pb.before : 0)
  const boxB = y + h + (last && pb.joinBottom ? pb.after : 0)
  const shd = color(ps.shd)
  if (shd) sink.items.push({ t: 'path', d: rectPath(boxL, boxT, boxR - boxL, boxB - boxT), fill: { t: 'color', color: shd } })
  for (let k = from; k < to; k++) drawLine(pb.m, pb.lines[k], x, y + shift, sink.items)
  // a bookmark at the line its text begins on: what stands before a line break in its paragraph is above it
  p.bm?.forEach((name, i) => {
    const k = lineFrom(pb.m, pb.lines, pb.m.bm?.[i] ?? 0)
    if (k >= from && (k < to || last)) sink.anchor(name, k === 0 ? top : y + shift + pb.lines[k].top)
  })
  if (first) {
    if (ps.outline !== undefined && ps.outline < 9) {
      const title = paraText(p)
      if (title) sink.heading(title, ps.outline, top)
    }
    if (withFloats) for (const fo of pb.m.floats) sink.float(fo, x, top)
  }
  const line = (b: Border | undefined, x1: number, y1: number, x2: number, y2: number) => {
    if (b) sink.items.push(...borderLine(b, x1, y1, x2, y2))
  }
  if (first && !pb.joinTop) line(ps.bTop, boxL - bw(ps.bLeft) / 2, top + bw(ps.bTop) / 2, boxR + bw(ps.bRight) / 2, top + bw(ps.bTop) / 2)
  if (last && !pb.joinBottom) line(ps.bBottom, boxL - bw(ps.bLeft) / 2, y + h - bw(ps.bBottom) / 2, boxR + bw(ps.bRight) / 2, y + h - bw(ps.bBottom) / 2)
  line(ps.bLeft, boxL, boxT, boxL, boxB)
  line(ps.bRight, boxR, boxT, boxR, boxB)
  return h + (last ? pb.after : 0)
}

/** a border's line from (x1, y1) to (x2, y2): solid, double, dotted, dashed */
export function borderLine(b: Border, x1: number, y1: number, x2: number, y2: number): DrawItem[] {
  const c = color(b.color) ?? { r: 0, g: 0, b: 0, a: 1 }
  const w = b.w * PX
  const paint = { t: 'color' as const, color: c }
  const d: Seg[] = [{ k: 'M', x: x1, y: y1 }, { k: 'L', x: x2, y: y2 }]
  if (b.style === 'double') {
    const t = Math.max(w / 3, 0.5)
    const vertical = x1 === x2
    const off = (w - t) / 2
    const at = (o: number): Seg[] => (vertical ? [{ k: 'M', x: x1 + o, y: y1 }, { k: 'L', x: x2 + o, y: y2 }] : [{ k: 'M', x: x1, y: y1 + o }, { k: 'L', x: x2, y: y2 + o }])
    return [{ t: 'path', d: at(-off), stroke: { paint, width: t } }, { t: 'path', d: at(off), stroke: { paint, width: t } }]
  }
  const dash = b.style === 'dotted' ? [w, w * 1.5] : b.style === 'dashed' ? [w * 4, w * 2] : undefined
  return [{ t: 'path', d, stroke: { paint, width: w, ...(dash ? { dash } : {}) } }]
}

// ---- blocks stacked in a box ------------------------------------------------

export interface Stack {
  h: number
  /** where the stack may be cut: between lines and rows (px from its top, 0 and h included) */
  cuts: number[]
  /** draws the stack with its top left at (x, y); `range`: only what lies between these heights of it (more may be drawn) */
  draw(x: number, y: number, sink: Sink, range?: [number, number]): void
  /** the notes its text calls, with where their lines are (px from its top) */
  notes: { ref: NoteRef; y: number }[]
}

/** blocks one below the other in a box `width` px wide: table cells, headers, footers, notes, text boxes */
export async function stack(env: Env, blocks: Block[], width: number, f: FieldValues, depth = 0): Promise<Stack> {
  const parts: { y: number; h: number; draw: (x: number, y: number, sink: Sink, range?: [number, number]) => void; cuts: number[] }[] = []
  const notes: { ref: NoteRef; y: number }[] = []
  let y = 0
  const shown = blocks.filter((b) => b.t !== 'sect')
  for (let i = 0; i < shown.length; i++) {
    const b = shown[i]
    if (b.t === 'p') {
      const pb = await paraBox(env, b, width, f, shown[i - 1], shown[i + 1])
      const h = partH(pb, 0, pb.lines.length)
      const cuts = pb.lines.map((l) => pb.before + pb.padT + l.top)
      for (const l of pb.lines) for (const ref of l.notes) notes.push({ ref, y: y + pb.before + pb.padT + l.top })
      const n = pb.lines.length
      const draw = (x: number, yy: number, sink: Sink, range?: [number, number]) => {
        if (!range || !n) return void drawPara(pb, 0, n, x, yy, sink)
        // the lines in the range (a row cut across pages draws on each page only what shows there)
        const off = pb.before + pb.padT
        // (by halving: the lines are in order)
        const a = Math.min(n - 1, firstIndex(n, (k) => off + pb.lines[k].top + pb.lines[k].h > range[0]))
        const b = firstIndex(n, (k) => off + pb.lines[k].top >= range[1])
        if (b <= a) return
        drawPara(pb, a, b, x, a === 0 ? yy : yy + off + pb.lines[a].top, sink)
      }
      parts.push({ y, h, draw, cuts })
      y += h
    } else if (b.t === 'tbl') {
      // (tables nested past a depth are left out: a crafted file cannot nest them without end)
      if (depth > 12) continue
      const tb = await tableBox(env, b, width, f, depth + 1)
      const h = tb.rows.reduce((a, r) => a + r.h, 0)
      const cuts: number[] = []
      let ry = 0
      for (const r of tb.rows) {
        cuts.push(ry)
        for (const c of r.cells) for (const n of c.content.notes) notes.push({ ref: n.ref, y: y + ry + c.pad[0] + n.y })
        ry += r.h
      }
      parts.push({
        y, h, cuts,
        draw: (x, yy, sink, range) => {
          if (!range) return tb.draw(0, tb.rows.length, x, yy, sink)
          const nr = tb.rows.length
          const a = Math.min(nr - 1, firstIndex(nr, (k) => cuts[k] + tb.rows[k].h > range[0]))
          const b = firstIndex(nr, (k) => cuts[k] >= range[1])
          if (b > a) tb.draw(a, b, x, yy + cuts[a], sink)
        },
      })
      y += h
    }
  }
  const cuts = [0]
  for (const p of parts) for (const c of p.cuts) cuts.push(p.y + c)
  cuts.push(y)
  return {
    h: y,
    cuts,
    notes,
    draw: (x, yy, sink, range) => {
      // (a range: the parts in it found by halving, as they are in order)
      const from = range ? firstIndex(parts.length, (k) => parts[k].y + parts[k].h > range[0]) : 0
      for (let k = from; k < parts.length; k++) {
        const p = parts[k]
        if (range && p.y >= range[1]) break
        if (range && p.y + p.h <= range[0]) continue
        p.draw(x, yy + p.y, sink, range && [range[0] - p.y, range[1] - p.y])
      }
    },
  }
}

/** the first index of [0, n) where `pred` holds (it holds from there on), by halving; n when none */
function firstIndex(n: number, pred: (k: number) => boolean): number {
  let lo = 0
  let hi = n
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (pred(mid)) hi = mid
    else lo = mid + 1
  }
  return lo
}

// ---- tables ------------------------------------------------------------------

export interface CellBox {
  cell: TableCell
  ri: number
  /** grid column, and the x of its left edge from the table's (px) */
  g: number
  x: number
  w: number
  content: Stack
  /** padding px: top, right, bottom, left */
  pad: [number, number, number, number]
  shd?: Rgba
}

export interface RowBox {
  h: number
  /** the cells starting in this row */
  cells: CellBox[]
  header: boolean
  cantSplit: boolean
  exact: boolean
}

export interface TBox {
  /** from the column's left edge */
  x: number
  w: number
  rows: RowBox[]
  /** leading rows repeated at the top of each page the table goes on on, and their height */
  head: number
  headH: number
  /** draws rows [from, to) with the top of `from` at y (cells merged from above `from` go on, empty) */
  draw(from: number, to: number, x: number, y: number, sink: Sink): void
  /** draws row `ri` from `a` to `b` px of its height, its top at y (a row cut by a page end) */
  drawPart(ri: number, a: number, b: number, x: number, y: number, sink: Sink): void
  /** where row `ri` may be cut, the highest at most `room` px into it (0: nowhere) */
  cutIn(ri: number, room: number): number
  /** the cuts row `ri` allows, in order (px into it) */
  legal(ri: number): number[]
}

/** a CSS border of the model ('0.5pt solid #000000', 'none') as a Border */
function cssBorder(v: string | undefined): Border | undefined {
  if (!v || v === 'none') return undefined
  const m = /^([\d.]+)pt\s+(\w+)\s+(\S+)/.exec(v)
  if (!m) return undefined
  return { w: Number(m[1]), style: m[2], color: m[3] }
}

/** Lays a table out in a column `width` px wide. */
export async function tableBox(env: Env, t: Table, width: number, f: FieldValues, depth = 1): Promise<TBox> {
  let nCols = t.cols.length
  for (const r of t.rows) nCols = Math.max(nCols, r.cells.reduce((a, c) => a + Math.max(1, c.colSpan), 0))
  // (a crafted span does not make the grid larger than Word's 63 columns allow by much)
  nCols = Math.min(nCols, Math.max(t.cols.length, 1000))
  let cols = t.cols.map((w) => w * PX)
  if (cols.length < nCols || cols.reduce((a, b) => a + b, 0) <= 0) {
    // no grid: the cells' own widths, else the width shared out
    const known = cols.reduce((a, b) => a + b, 0)
    const missing = nCols - cols.length
    cols = [...cols, ...Array<number>(Math.max(0, missing)).fill(Math.max(0, width - known) / Math.max(1, missing))]
    if (cols.every((c) => c <= 0)) cols = Array<number>(nCols).fill(width / Math.max(1, nCols))
  }
  const edges = [0]
  for (const c of cols) edges.push(edges[edges.length - 1] + c)
  const total = edges[edges.length - 1]
  const x = t.align === 'center' ? (width - total) / 2 : t.align === 'right' ? width - total : (t.indL ?? 0) * PX
  // the grid: which columns each row's cells start at (cells merged from rows above take theirs)
  // (per grid column, the row after the last that a merge from above covers: not a grid of rows × columns)
  const covered = new Int32Array(nCols)
  const rows: RowBox[] = []
  for (let ri = 0; ri < t.rows.length; ri++) {
    const row = t.rows[ri]
    let g = 0
    const cells: CellBox[] = []
    for (const cell of row.cells) {
      while (g < nCols && covered[g] > ri) g++
      // (spans as the grid has room for: a crafted span of a billion columns is not one)
      const span = Math.max(1, Math.min(cell.colSpan, nCols - g))
      const rspan = Math.max(1, Math.min(cell.rowSpan, t.rows.length - ri))
      if (rspan > 1) for (let k = g; k < g + span; k++) covered[k] = Math.max(covered[k], ri + rspan)
      const cx = edges[Math.min(g, cols.length)]
      const cw = edges[Math.min(g + span, cols.length)] - cx
      const pad = cell.pad.map((v) => v * PX) as [number, number, number, number]
      const content = await stack(env, cell.blocks, Math.max(1, cw - pad[1] - pad[3]), f, depth)
      cells.push({ cell, ri, g, x: cx, w: cw, content, pad, ...(color(cell.shd) ? { shd: color(cell.shd) } : {}) })
      g += span
    }
    let h = 0
    for (const c of cells) if (c.cell.rowSpan <= 1) h = Math.max(h, c.content.h + c.pad[0] + c.pad[2])
    // an empty row is as high as its cells' padding and an empty line
    if (!cells.length) h = 0
    const want = (row.h ?? 0) * PX
    h = row.exact && want > 0 ? want : Math.max(h, want)
    rows.push({ h, cells, header: !!row.header, cantSplit: !!row.cantSplit || !!row.exact, exact: !!row.exact })
  }
  // merged cells: the last row they cover grows for what they hold
  for (let ri = 0; ri < rows.length; ri++) {
    for (const c of rows[ri].cells) {
      const span = Math.min(Math.max(1, c.cell.rowSpan), rows.length - ri)
      if (span <= 1) continue
      let h = 0
      for (let k = ri; k < ri + span; k++) h += rows[k].h
      const need = c.content.h + c.pad[0] + c.pad[2]
      if (need > h && !t.rows[ri + span - 1].exact) rows[ri + span - 1].h += need - h
    }
  }
  let head = 0
  while (head < rows.length && rows[head].header) head++
  /** for each row, the cells merged into it from rows above (a part of the table starting there draws them) */
  const into: CellBox[][] = []
  for (let ri = 0; ri < rows.length; ri++)
    for (const c of rows[ri].cells) for (let r = ri + 1; r < Math.min(ri + c.cell.rowSpan, rows.length); r++) (into[r] ??= []).push(c)
  // the rows' tops, summed once
  const tops = [0]
  for (const r of rows) tops.push(tops[tops.length - 1] + r.h)
  const rowTop = (from: number, k: number) => tops[k] - tops[from]
  const drawCell = (c: CellBox, cx: number, top: number, h: number, sink: Sink, content: boolean, clip?: [number, number]) => {
    const cell = c.cell
    if (c.shd) sink.items.push({ t: 'path', d: rectPath(cx, top, c.w, h), fill: { t: 'color', color: c.shd } })
    if (content) {
      const free = h - c.pad[0] - c.pad[2] - c.content.h
      const off = cell.vAlign === 'middle' ? Math.max(0, free / 2) : cell.vAlign === 'bottom' ? Math.max(0, free) : 0
      if (clip) {
        // a part of a row cut by a page end: the content moved up by what went before, clipped to the part
        const inner: Sink = { ...sink, items: [] }
        c.content.draw(cx + c.pad[3], top + c.pad[0] + off - clip[0], inner, [clip[0] - c.pad[0] - off, clip[1] - c.pad[0] - off])
        sink.items.push({ t: 'group', clip: rectPath(cx - 1, top, c.w + 2, h), items: inner.items })
      } else c.content.draw(cx + c.pad[3], top + c.pad[0] + off, sink)
    }
    const b = cell.borders
    const t0 = cssBorder(b.t)
    const r0 = cssBorder(b.r)
    const b0 = cssBorder(b.b)
    const l0 = cssBorder(b.l)
    if (t0) sink.items.push(...borderLine(t0, cx, top, cx + c.w, top))
    if (b0) sink.items.push(...borderLine(b0, cx, top + h, cx + c.w, top + h))
    if (l0) sink.items.push(...borderLine(l0, cx, top, cx, top + h))
    if (r0) sink.items.push(...borderLine(r0, cx + c.w, top, cx + c.w, top + h))
  }
  /** the cuts every cell of a row allows (between two of its lines, or past or before its content), in order: worked out once a row */
  const legalOf = new Map<number, number[]>()
  const legalCuts = (ri: number): number[] => {
    let legal = legalOf.get(ri)
    if (legal) return legal
    const row = rows[ri]
    const key = (v: number) => Math.round(v * 100)
    const sets = row.cells.map((c) => new Set(c.content.cuts.map(key)))
    const ok = (yy: number) =>
      row.cells.every((c, k) => {
        const at = yy - c.pad[0]
        return at <= 0 || at >= c.content.h || sets[k].has(key(at))
      })
    const all = new Set<number>()
    for (const c of row.cells) for (const k of c.content.cuts) {
      const yy = k + c.pad[0]
      if (yy > 0 && yy < row.h && ok(yy)) all.add(yy)
    }
    legalOf.set(ri, (legal = [...all].sort((a, b) => a - b)))
    return legal
  }
  const box: TBox = {
    x,
    w: total,
    rows,
    head,
    headH: tops[head],
    draw(from, to, x0, y, sink) {
      // (a merged cell begun on an earlier page goes on empty)
      for (const c of into[from] ?? []) {
        const end = Math.min(c.ri + Math.max(1, c.cell.rowSpan), to)
        drawCell(c, x0 + x + c.x, y, rowTop(from, end), sink, false)
      }
      for (let ri = from; ri < rows.length && ri < to; ri++) {
        for (const c of rows[ri].cells) {
          const end = Math.min(ri + Math.max(1, c.cell.rowSpan), to)
          drawCell(c, x0 + x + c.x, y + rowTop(from, ri), rowTop(ri, end), sink, true)
        }
      }
    },
    drawPart(ri, a, b, x0, y, sink) {
      for (const c of rows[ri].cells) drawCell(c, x0 + x + c.x, y, b - a, sink, true, [a, b])
    },
    legal: (ri) => legalCuts(ri),
    cutIn(ri, room) {
      const legal = legalCuts(ri)
      // the highest at most `room` (by halving: the cuts are in order)
      let lo = 0
      let hi = legal.length
      while (lo < hi) {
        const mid = (lo + hi) >> 1
        if (legal[mid] <= room + 0.01) lo = mid + 1
        else hi = mid
      }
      return lo ? legal[lo - 1] : 0
    },
  }
  return box
}
