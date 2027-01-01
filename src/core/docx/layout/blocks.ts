/**
 * Blocks laid out without pages: a paragraph's box (spacing, borders, shading around its lines), blocks stacked in a
 * box of a width (table cells, headers, footers, notes, text boxes) and tables (column widths, row heights, merged
 * cells, borders, shading). The page flow (`flow.ts`) places them and cuts them between lines and rows.
 */
import { rectPath } from '../../draw/path'
import type { DrawItem, Matrix, Rgba, TagNode } from '../../draw/types'
import { parseLine } from '../border-lines'
import { noteKey, type Block, type Border, type Clear, type NoteRef, type Paragraph, type Table, type TableCell } from '../types'
import { spaceOf, cellEdges, edgeStyle, type Edges } from '../spacing'
import { headerRows, headingLevel } from '../structure'
import { bordered, borderRoom, hangOf, joined, type Hang } from '../borders'
import { CHANGED_FILL, shownIn, TURNED, wrapsTurned } from '../spec'
import { columnWidths } from '../table-fit'
import { shownCell, tableFrame, tableLeft, withoutHidden } from '../table-look'
import type { ParaTags, Tagger } from './tags'
import { over, type Env, type FieldValues, inCell, unwrapped } from './env'
import { byCell as placedByCell, placeInCell } from './place'
import { clearedTop, lineRoom, type Placed, belowSolid, capFloat, capOf } from '../wrap'
import { atDecimal, before, borderLine, breakPara, color, drawLine, lineFrom, measurePara, pastRight, PX, type FloatObj, type Line, type MPara, type Pos, type RoomAt } from './para'

/** where what is drawn goes, and what the page is told of */
export interface Sink {
  /** in front of the floats behind the text */
  items: DrawItem[]
  /** behind the text */
  back: DrawItem[]
  /** what the text stands on, its shading and lines: where something goes between them and it (else with the text) */
  ground?: DrawItem[]
  /** a bookmark at y */
  anchor(name: string, y: number): void
  /** a heading (outline level 0-8) at y */
  heading(title: string, level: number, y: number): void
  /** a float of a paragraph whose top is at `y`, in a column whose left edge is at `x`; `at`: where its cell put it */
  float(f: FloatObj, x: number, y: number, tags?: ParaTags, at?: { x: number; y: number }): void
  /** where what is drawn stands in the structure of a tagged PDF; none: it is not tagged (headers, repeated rows) */
  tag?: { tagger: Tagger; in: TagNode }
}

/** a paragraph laid out: its lines and the room around them */
export interface PBox {
  m: MPara
  lines: Line[]
  /** px: space above and below (see `spaceOf`) */
  before: number
  after: number
  /** the border's room above and below the lines (borders and their padding) */
  padT: number
  padB: number
  /** joined with the paragraph above / below into one bordered box (same borders): no border between them */
  joinTop: boolean
  joinBottom: boolean
  /** how far its box goes out past its indents (see `boxHang`) */
  hang: Hang
  /** the column's width, and how far past it a tab stop may be (see `breakPara`) */
  width: number
  past?: number
  /** it is of a table cell */
  cell?: boolean
  /** in a table cell: where the floats placed by the cell stand, from the column's left edge and the paragraph's top */
  placed?: Map<FloatObj, { x: number; y: number }>
}

const bw = (b: Border | undefined) => (b ? b.w * PX : 0)
/** the room between a paragraph's text and a border (its w:space) */
const bs = (b: Border | undefined) => (b?.space ?? 0) * PX

const hangs = new WeakMap<Env, WeakMap<Paragraph, Hang>>()

/**
 * How far the box of shading and borders of blocks[i] goes out past its indents: to where a first line hangs out to (its
 * list marker is over the shading too), its own or that of another paragraph of the same box. Paragraphs one below the
 * other with the same shading and no borders have one straight edge as well.
 */
export function boxHang(env: Env, blocks: Block[], i: number): Hang {
  const p = blocks[i]
  if (p.t !== 'p') return { l: 0, r: 0 }
  let known = hangs.get(env)
  if (!known) hangs.set(env, (known = new WeakMap()))
  const had = known.get(p)
  if (had) return had
  const same = (a?: Block, b?: Block) =>
    a?.t === 'p' && b?.t === 'p' && (joined(a.ps, b.ps) || (!!a.ps.shd && a.ps.shd === b.ps.shd && !bordered(a.ps) && !bordered(b.ps) && (a.ps.indL ?? 0) === (b.ps.indL ?? 0) && (a.ps.indR ?? 0) === (b.ps.indR ?? 0)))
  let from = i
  let to = i
  while (same(blocks[from - 1], blocks[from])) from--
  while (same(blocks[to], blocks[to + 1])) to++
  let past: Hang = { l: 0, r: 0 }
  for (let k = from; k <= to; k++) past = hangOf((blocks[k] as Paragraph).ps, past)
  const hang: Hang = { l: past.l * PX, r: past.r * PX }
  // (found once for all of them: a box may be thousands of paragraphs)
  for (let k = from; k <= to; k++) known.set(blocks[k] as Paragraph, hang)
  return hang
}

/**
 * Lays a paragraph out `width` px wide (its column) with the space around it (pt, see `spaceOf`), the room floats leave
 * given by `room`; `past`: see `breakPara`; `cell`: in a table cell whose text is not turned.
 */
export async function paraBox(env: Env, p: Paragraph, width: number, f: FieldValues, hang: Hang, space: { before: number; after: number }, prev?: Block, next?: Block, room?: RoomAt, past = 0, cell = false): Promise<PBox> {
  const m = await measurePara(env, p, f, width - ((p.ps.indL ?? 0) + (p.ps.indR ?? 0)) * PX)
  const [before, after] = [space.before * PX, space.after * PX]
  const joinTop = prev?.t === 'p' && joined(prev.ps, p.ps)
  const joinBottom = next?.t === 'p' && joined(p.ps, next.ps)
  const frame = borderRoom(p.ps, joinTop, joinBottom)
  const [padT, padB] = [frame.top * PX, frame.bottom * PX]
  // (`room` counts from the top of the box, the lines from where the text begins in it)
  const beside =
    room &&
    ((top: number, h: number, first: boolean, clear?: Clear) => {
      const r = room(top + before + padT, h, first, clear)
      return { ...r, top: r.top - before - padT }
    })
  const broken = breakPara(m, width, beside, undefined, past)
  const lines = cell ? atDecimal(m, broken, width) : broken
  return { m, lines, before, after, padT, padB, joinTop, joinBottom, hang, width, past, ...(cell ? { cell } : {}) }
}

/** the height of lines [from, to) of a paragraph box with what goes above the first and below the last */
export function partH(pb: PBox, from: number, to: number, withAfter = true): number {
  const n = pb.lines.length
  if (to <= from) return 0
  const top = from === 0 ? 0 : pb.lines[from].top
  const bottom = pb.lines[to - 1].top + pb.lines[to - 1].h
  return (from === 0 ? pb.before + pb.padT : 0) + bottom - top + (to === n ? pb.padB + (withAfter ? pb.after : 0) : 0)
}

/**
 * The room lines [from, to) ask for at the foot of a page: the space the last one's spacing adds under its text may go
 * past it (Word), where no border is below it.
 */
export function fitH(pb: PBox, from: number, to: number): number {
  return partH(pb, from, to, false) - (to > from ? belowOf(pb, to - 1) : 0)
}

/** what of the height of line `k` of a paragraph may go past the foot of a page */
export const belowOf = (pb: PBox, k: number): number => (k === pb.lines.length - 1 && pb.padB ? 0 : (pb.lines[k].below ?? 0))

/** draws the floats anchored in a paragraph box whose text begins at `top` in the column or cell at `x` */
function drawFloats(pb: PBox, x: number, top: number, sink: Sink, tags?: ParaTags) {
  for (const fo of pb.m.floats) {
    const d = pb.placed?.get(fo)
    sink.float(fo, x, top, tags, d && { x: x + d.x, y: top + d.y })
  }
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
  const boxL = x + pb.m.padL + pb.hang.l - bl
  const boxR = x + pb.width - pb.m.padR + pb.hang.r + br
  // (a part joined to the one above / below reaches it: no gap between their shadings or side borders)
  const boxT = top - (first && pb.joinTop ? pb.before : 0)
  const boxB = y + h + (last && pb.joinBottom ? pb.after : 0)
  const shd = color(ps.shd)
  const ground = sink.ground ?? sink.items
  if (shd) ground.push({ t: 'path', d: rectPath(boxL, boxT, boxR - boxL, boxB - boxT), fill: { t: 'color', color: shd } })
  const tags = sink.tag?.tagger.para(p, sink.tag.in)
  for (let k = from; k < to; k++) drawLine(pb.m, pb.lines[k], x, y + shift, sink.items, tags)
  // a bookmark at the line its text begins on: what stands before a line break in its paragraph is above it
  p.bm?.forEach((name, i) => {
    const k = lineFrom(pb.m, pb.lines, pb.m.bm?.[i] ?? 0)
    if (k >= from && (k < to || last)) sink.anchor(name, k === 0 ? top : y + shift + pb.lines[k].top)
  })
  if (first) {
    const level = headingLevel(p)
    if (level) {
      const title = paraText(p)
      if (title) sink.heading(title, level - 1, top)
    }
    if (withFloats) drawFloats(pb, x, top, sink, tags)
  }
  const line = (b: Border | undefined, x1: number, y1: number, x2: number, y2: number, inner = false) => {
    if (b) ground.push(...borderLine(b, x1, y1, x2, y2, inner))
  }
  if (first && !pb.joinTop) line(ps.bTop, boxL - bw(ps.bLeft) / 2, top + bw(ps.bTop) / 2, boxR + bw(ps.bRight) / 2, top + bw(ps.bTop) / 2)
  if (first && pb.joinTop) line(ps.bBetween, boxL - bw(ps.bLeft) / 2, y + bw(ps.bBetween) / 2, boxR + bw(ps.bRight) / 2, y + bw(ps.bBetween) / 2)
  if (last && !pb.joinBottom) line(ps.bBottom, boxL - bw(ps.bLeft) / 2, y + h - bw(ps.bBottom) / 2, boxR + bw(ps.bRight) / 2, y + h - bw(ps.bBottom) / 2, true)
  line(ps.bLeft, boxL, boxT, boxL, boxB)
  line(ps.bRight, boxR, boxT, boxR, boxB, true)
  return h + (last ? pb.after : 0)
}

// ---- blocks stacked in a box ------------------------------------------------

/**
 * Whatever may be higher than what is left of a page (a paragraph, a stack of blocks, a table, its rows and cells) is
 * taken part by part: `take` gives what of it goes into a height from where the part before ended. Each line is in
 * one part, and what is not taken yet is what `next` says, so nothing is lost and nothing is drawn twice.
 */
export interface Part {
  h: number
  /** where the next part starts (undefined: all is taken) */
  next?: Cursor
  /** nothing is taken: there is no room for any of it */
  none: boolean
  /** the notes its lines call, with where they are (px from its top) */
  notes: Note[]
  draw(x: number, y: number, sink: Sink): void
}

/**
 * Where a part ended: a place in a paragraph's text (not a line of it: page fields in it change where its lines
 * break from page to page), a stack's block and where in it, a table's row and its cells
 */
export type Cursor = Pos | { i: number; sub?: Cursor } | TableAt

export interface TableAt {
  ri: number
  /** px of row `ri` that the parts before hold */
  used: number
  /** how far the cells that reach row `ri` are drawn: not there, not at all; null, all of it */
  cells: Map<TableCell, Cursor | null>
}

export interface Take {
  /** at the top of a page: what no page holds is taken all the same, one line of it */
  force?: boolean
  /** a row of exact height ends here: the line that crosses the end is taken too, to be clipped */
  over?: boolean
  /** a table of the body: how high a row can be on a page of its own, below the header rows */
  page?: number
}

export interface Note {
  ref: NoteRef
  y: number
}

export interface Stack {
  h: number
  /** text of it, a nested table's too, goes around floats */
  around?: boolean
  /** draws the stack with its top left at (x, y) */
  draw(x: number, y: number, sink: Sink): void
  /** what of the stack goes into `room` px, from `from` (undefined: its start) */
  take(from: Cursor | undefined, room: number, how?: Take): Part
  /** the notes its text calls, with where their lines are (px from its top) */
  notes: Note[]
}

/** the box with its first line at `at` in the text from line `k` on: broken again from there when no line starts there */
function linesFrom(pb: PBox, at: Pos | undefined): { pb: PBox; k: number } {
  if (!at) return { pb, k: 0 }
  const k = firstIndex(pb.lines.length, (j) => !before(pb.lines[j].from, at))
  const l = pb.lines[k]
  if (l && !before(at, l.from)) return { pb, k }
  const above = pb.lines.slice(0, k)
  const top = above.length ? above[k - 1].top + above[k - 1].h : 0
  const rest = breakPara(pb.m, pb.width, undefined, at, pb.past)
  return { pb: { ...pb, lines: [...above, ...(pb.cell ? atDecimal(pb.m, rest, pb.width) : rest).map((x) => ({ ...x, top: x.top + top }))] }, k }
}

/** a paragraph box's lines from the place `at` in its text, as many as go into `room` px */
function takePara(box: PBox, at: Pos | undefined, room: number, how: Take): Part {
  const { pb, k: from } = linesFrom(box, at)
  const n = pb.lines.length
  const whole = partH(pb, 0, n)
  const top = (k: number) => pb.before + pb.padT + pb.lines[k].top
  const start = from ? top(from) : 0
  // (by halving: the lines are in order. A line fits when the next one starts in the room, the last with what is below it)
  let to = from + firstIndex(n - from, (k) => (how.over ? top(from + k) - start >= room - 0.01 : (from + k + 1 < n ? top(from + k + 1) : whole) - start > room + 0.01))
  if (to === from && how.force && from < n) to = from + 1
  const notes: Note[] = []
  for (let k = from; k < to; k++) for (const ref of pb.lines[k].notes) notes.push({ ref, y: top(k) - start })
  return {
    h: (to < n ? top(to) : whole) - start,
    ...(to < n ? { next: pb.lines[to].from } : {}),
    none: to === from && from < n,
    notes,
    draw: (x, y, sink) => {
      if (to > from || !n) drawPara(pb, from, to, x, y, sink)
    },
  }
}

/**
 * blocks one below the other in a box `width` px wide: table cells, headers, footers, notes, text boxes (`past`: see
 * `breakPara`). In a cell (`byCell`) the floats anchored in it are placed by the cell, its text goes around them, and
 * it is as high as they reach. `limit`: the height of a cell in a row of exact height, which nothing makes higher.
 * `edge`: what is before and after the cell.
 */
export async function stack(env: Env, blocks: Block[], width: number, f: FieldValues, depth = 0, past = 0, byCell = depth > 0, limit?: number, edge?: Edges): Promise<Stack> {
  const s = await piled(env, blocks, width, f, depth, past, byCell, limit, edge)
  // where not all of the text goes into a row of exact height beside and below the floats, it stands where it would without them
  // (already laid out so: the same once more. And nothing was moved: once is all, or each table in a table doubles it)
  if (limit === undefined || env.unwrapped || !s.around || s.text <= limit + 0.01) return s
  return piled(unwrapped(env), blocks, width, f, depth, past, byCell, limit, edge)
}

/** `stack` laid out once: `text` is how far down its text goes, `around` whether floats may have moved it */
async function piled(env: Env, blocks: Block[], width: number, f: FieldValues, depth: number, past: number, byCell: boolean, limit: number | undefined, edge?: Edges): Promise<Stack & { text: number }> {
  const parts: { y: number; low?: number; floats?: (x: number, y: number, sink: Sink) => void; draw: (x: number, y: number, sink: Sink) => void; take: (from: Cursor | undefined, room: number, how: Take) => Part }[] = []
  const floats: Placed[] = []
  /** how far down the floats of the cell reach */
  let low = 0
  const notes: Note[] = []
  let y = 0
  let around = false
  /** a page's body less the room a cell's edges and a paragraph's space may take of it */
  const page = (env.tall ?? Infinity) - 48
  const shown = blocks.filter((b) => b.t !== 'sect')
  for (let i = 0; i < shown.length; i++) {
    const b = shown[i]
    if (b.t === 'p') {
      const [prev, next] = [shown[i - 1], shown[i + 1]]
      // (only a cell's text is nested in something)
      const space = spaceOf(b, prev, next, env.addSpace, depth > 0, edge)
      const cap = capOf(b)
      if (cap) {
        const pb = await paraBox(env, { ...b, ps: { ...b.ps, align: 'left' } }, width, f, boxHang(env, shown, i), space, prev, next, undefined, past)
        const h = partH(pb, 0, pb.lines.length)
        const w = (pb.lines[0]?.inked ?? 0) + pb.m.padL
        if (!cap.margin) {
          floats.push({ x: 0, y, w, h, fl: capFloat(cap.space) })
          around = true
          low = Math.max(low, y + h)
        }
        const dx = cap.margin ? -w - cap.space * PX : 0
        parts.push({
          y,
          ...(cap.margin || limit !== undefined ? {} : { low: h }),
          draw: (x, yy, sink) => void drawPara(pb, 0, pb.lines.length, x + dx, yy, sink),
          // (it is stacked as no height: what comes next begins where it does)
          take: (from, room, how) => {
            const part = takePara(pb, from as Pos | undefined, room, how)
            return part.none ? part : { ...part, h: 0, draw: (x, yy, sink) => part.draw(x + dx, yy, sink) }
          },
        })
        continue
      }
      let placed: Map<FloatObj, { x: number; y: number }> | undefined
      let reach: number | undefined
      if (byCell && b.runs.some((x) => 'fl' in x && x.fl)) {
        const m = await measurePara(env, b, f, width - ((b.ps.indL ?? 0) + (b.ps.indR ?? 0)) * PX)
        const paraTop = y + space.before * PX
        for (const fo of m.floats) {
          const fl = fo.inl.fl!
          if (!placedByCell(fl)) continue
          const at = placeInCell(fl, fo.w, fo.h, 0, width, paraTop, fo.lean)
          ;(placed ??= new Map()).set(fo, { x: at.x, y: at.y - paraTop })
          // (a float higher than a page is drawn only: what went below it would be off the page)
          if (fl.wrap === 'none' || env.unwrapped || fo.h > page) continue
          around = true
          floats.push({ ...at, w: fo.w, h: fo.h, fl })
          reach = Math.max(reach ?? 0, at.y - y + fo.h + fl.dist[2] * PX)
        }
      }
      const room = floats.length
        ? (t: number, h: number, _: boolean, clear?: Clear) => {
            const w = width + pastRight(b.ps)
            const r = lineRoom(floats, 0, w, clear ? clearedTop(floats, 0, w, y + t, h, clear) : y + t, h, width)
            // (nor is a line pushed further than a page has room for)
            if (r.top > y + t + 0.01 && r.top - y - t + h > page) return { x: 0, w, top: t }
            return { ...r, top: r.top - y }
          }
        : undefined
      const pb: PBox = await paraBox(env, b, width, f, boxHang(env, shown, i), space, prev, next, room, past, byCell && depth > 0)
      if (placed) pb.placed = placed
      if (reach !== undefined) low = Math.max(low, y + reach)
      for (const l of pb.lines) for (const ref of l.notes) notes.push({ ref, y: y + pb.before + pb.padT + l.top })
      parts.push({
        y,
        ...(reach !== undefined && limit === undefined ? { low: reach } : {}),
        floats: (x, yy, sink) => drawFloats(pb, x, yy + pb.before, sink, sink.tag?.tagger.para(b, sink.tag.in)),
        draw: (x, yy, sink) => void drawPara(pb, 0, pb.lines.length, x, yy, sink),
        take: (from, room, how) => takePara(pb, from as Pos | undefined, room, how),
      })
      y += partH(pb, 0, pb.lines.length)
    } else if (b.t === 'tbl') {
      // (tables nested past a depth are left out: a crafted file cannot nest them without end)
      if (depth > 12) continue
      const tb = await tableBox(env, b, width, f, depth + 1, i ? edgeStyle(shown[i - 1], -1) : edge?.before)
      around ||= tb.around
      // (it is not laid over a drop cap beside a short paragraph: it begins below)
      const gap = belowSolid(floats, tb.x, tb.w, y, tb.rows.reduce((a, r) => a + r.h, 0)) - y
      y += gap
      let ry = y
      for (const r of tb.rows) {
        for (const c of r.cells) for (const n of c.content.notes) notes.push({ ref: n.ref, y: ry + c.pad[0] + n.y })
        ry += r.h
      }
      parts.push({
        y,
        draw: (x, yy, sink) => tb.draw(0, tb.rows.length, x, yy, sink),
        take: (from, room, how) => {
          if (from || !gap) return tb.take(from as TableAt | undefined, room, how)
          const part = tb.take(undefined, room - gap, how)
          return part.none ? part : { ...part, h: part.h + gap, draw: (x, yy, sink) => part.draw(x, yy + gap, sink) }
        },
      })
      y = ry
    }
  }
  return {
    h: limit === undefined ? Math.max(y, low) : y,
    text: y,
    around,
    notes,
    draw: (x, yy, sink) => {
      for (const p of parts) p.draw(x, yy + p.y, sink)
    },
    take: (from, room, how = {}) => {
      const at = from as { i: number; sub?: Cursor } | undefined
      let i = at?.i ?? 0
      let sub = at?.sub
      let h = 0
      let next: Cursor | undefined
      const taken: { y: number; part: Part }[] = []
      const called: Note[] = []
      // (how far down a float of what is taken reaches)
      let reach = 0
      /** where the parts begin that nothing of was ever in the cell */
      let rest = parts.length
      for (; i < parts.length; i++, sub = undefined) {
        const part = parts[i].take(sub, room - h, { ...how, force: how.force && !taken.length })
        if (!part.none) {
          if (sub === undefined && parts[i].low !== undefined) reach = Math.max(reach, h + parts[i].low!)
          taken.push({ y: h, part })
          for (const n of part.notes) called.push({ ref: n.ref, y: h + n.y })
          h += part.h
        }
        if (part.next !== undefined || part.none) {
          next = { i, sub: part.next ?? sub }
          rest = part.none && sub === undefined ? i : i + 1
          break
        }
      }
      h = Math.max(h, Math.min(reach, room))
      /** of a row of exact height: the paragraphs no line of which is in it, whose floats are drawn all the same */
      const unseen = how.over && limit !== undefined && next !== undefined ? parts.slice(rest) : []
      return {
        h,
        ...(next !== undefined ? { next } : {}),
        none: !taken.length && next !== undefined,
        notes: called,
        draw: (x, yy, sink) => {
          for (const t of taken) t.part.draw(x, yy + t.y, sink)
          for (const p of unseen) p.floats?.(x, yy + p.y, sink)
        },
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
  /** what is before and after its content */
  edge: Edges
  /** padding px: top, right, bottom, left (with the room around the cell, `out`, and that of the lines above it and below the table) */
  pad: [number, number, number, number]
  /** cells that stand apart: from the grid's lines to the cell's own, as `pad` */
  out?: [number, number, number, number]
  shd?: Rgba
  /** over that: the cell, or its row, was put in or deleted (a tracked change) */
  tint?: Rgba
}

export interface RowBox {
  h: number
  /** the room its height has for the line above it: the widest border there, of its cells and of those that end above */
  line: number
  /** the cells starting in this row */
  cells: CellBox[]
  /** the least height the file asks for, 0: none */
  want: number
  header: boolean
  cantSplit: boolean
  exact: boolean
}

export interface TBox {
  /** text of a cell of it goes around floats */
  around: boolean
  /** from the column's left edge */
  x: number
  w: number
  rows: RowBox[]
  /** leading rows repeated at the top of each page the table goes on on, and their height */
  head: number
  headH: number
  /** the room more that the line under the repeated rows takes when row `ri` comes below them */
  headLine(ri: number): number
  /** draws rows [from, to) with the top of `from` at y (cells merged from above `from` go on, empty) */
  draw(from: number, to: number, x: number, y: number, sink: Sink): void
  /**
   * The rows that go into `room` px from `from`, the last one cut where each of its cells has its last line that
   * fits. `head`: leading rows that are not cut; `cost`: the room the notes called take at the foot of the page
   * (`last`: none goes after them)
   */
  take(from: TableAt | undefined, room: number, how?: Take & { upto?: number }, head?: number, cost?: NoteCost): TablePart
}

/** the room `notes` take at the foot of the page, below others when `more` (`last`: no more text goes after them) */
export type NoteCost = (notes: Note[], more: boolean) => { h: number; last?: boolean }

export interface TablePart extends Part {
  next?: TableAt
  /** the heights of its rows */
  rows: number[]
  /** what of its height may go past the foot of a page: the line that ends the table */
  below: number
  /** draws its rows [from, to), the top of `from` at y */
  drawRows(from: number, to: number, x: number, y: number, sink: Sink): void
  /** the rows that must stand together (a merged cell is in them): [from, to), in order, all the rows */
  joined: [number, number][]
}

/** a CSS border of the model ('0.5pt solid #000000', 'none') as a Border */
function cssBorder(v: string | undefined): Border | undefined {
  return parseLine(v)
}

/**
 * The content of a cell whose text is turned: laid out in lines `room` px long, or longer (no longer than `TURNED`):
 * where `grow` is `all` as long as its longest paragraph takes, where it is `fit` as long as its lines need to stand
 * beside one another in `width` px. Then it is turned. It is not cut between pages.
 */
async function turned(env: Env, cell: TableCell, blocks: Block[], width: number, room: number, grow: 'all' | 'fit' | undefined, f: FieldValues, depth: number, edge: Edges): Promise<Stack> {
  // (turned text: its floats are placed as before, not by a cell that lies on its side)
  const at = (l: number) => stack(over(inCell(env, l), cell.shd), blocks, l, f, depth, 0, false, undefined, edge)
  let len = Math.max(1, room)
  let s = await at(len)
  if (grow && len < TURNED && (grow === 'all' || s.h > width + 0.01)) {
    const least = await at(TURNED)
    /** what its lines may take beside one another */
    const most = grow === 'fit' ? Math.max(width, least.h) : least.h
    // (by halving: the shortest lines that take no more of them than that)
    if (most < s.h - 0.01) {
      let lo = len
      ;[s, len] = [least, TURNED]
      while (len - lo > 0.5) {
        const mid = (lo + len) / 2
        const m = await at(mid)
        if (m.h > most + 0.01) lo = mid
        else [s, len] = [m, mid]
      }
    }
  }
  const free = Math.max(0, width - s.h)
  const off = cell.vAlign === 'middle' ? free / 2 : cell.vAlign === 'bottom' ? free : 0
  const notes = s.notes.map((n) => ({ ref: n.ref, y: 0 }))
  const draw = (x: number, y: number, sink: Sink) => {
    const items: DrawItem[] = []
    const ground: DrawItem[] | undefined = sink.ground && []
    s.draw(0, off, { items, back: sink.back, ground, tag: sink.tag, anchor: (name) => sink.anchor(name, y), heading: (title, level) => sink.heading(title, level, y), float: (fo, _x, _y, tags) => sink.float(fo, x, y, tags) })
    const transform: Matrix = cell.turn === 'rl' ? [0, 1, -1, 0, x + width, y] : [0, -1, 1, 0, x, y + len]
    if (ground?.length) sink.ground!.push({ t: 'group', transform, items: ground })
    sink.items.push({ t: 'group', transform, items })
  }
  return {
    h: len,
    notes,
    draw,
    take: (_from, space, how = {}) => (len <= space + 0.01 || how.force || how.over ? { h: len, none: false, notes, draw } : { h: 0, next: { i: 0 }, none: true, notes: [], draw: () => {} }),
  }
}

/** the height a cell has where the last of its rows is of an exact one (`said`: of its first row, without the padding) */
function exactly(t: Table, ri: number, rspan: number, said: number): number | undefined {
  const last = t.rows[ri + rspan - 1]
  if (!last.exact || !last.h) return undefined
  let h = said
  for (let k = ri + 1; k < ri + rspan; k++) h += (t.rows[k].h ?? 0) * PX
  return Math.max(0, h)
}

/**
 * The room the lines between the rows of a table take (px), which the rows' heights have in them as in Word: `lines[r]`
 * above row r (at the end, below the last), the widest border of the cells on both sides of it; `unders[r]`: of the cells
 * that end in row r alone. None where cells stand apart: each has its own lines.
 */
function rowLines(t: Table, share: boolean): { lines: number[]; unders: number[] } {
  const n = t.rows.length
  const lines = Array<number>(n + 1).fill(0)
  const unders = Array<number>(n).fill(0)
  if (share)
    t.rows.forEach((row, ri) => {
      for (const cell of row.cells) {
        const last = Math.min(ri + Math.max(1, cell.rowSpan), n) - 1
        lines[ri] = Math.max(lines[ri], bw(cssBorder(cell.borders.t)))
        unders[last] = Math.max(unders[last], bw(cssBorder(cell.borders.b)))
      }
    })
  unders.forEach((v, ri) => (lines[ri + 1] = Math.max(lines[ri + 1], v)))
  return { lines, unders }
}

/** Lays a table out in a column `width` px wide. `prior`: the style of the paragraph before it (see `Edges`). */
export async function tableBox(env: Env, t: Table, width: number, f: FieldValues, depth = 1, prior?: string): Promise<TBox> {
  t = withoutHidden(t)
  const apart = (t.look?.gap ?? 0) * PX
  const grid = columnWidths(t, width / PX)
  let nCols = grid.length
  for (const r of t.rows) nCols = Math.max(nCols, r.cells.reduce((a, c) => a + Math.max(1, c.colSpan), r.before ?? 0))
  // (a crafted span does not make the grid larger than Word's 63 columns allow by much)
  nCols = Math.min(nCols, Math.max(grid.length, 1000))
  let cols = grid.map((w) => w * PX)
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
  const x = tableLeft(t, total, width)
  // the grid: which columns each row's cells start at (cells merged from rows above take theirs)
  // (per grid column, the row after the last that a merge from above covers: not a grid of rows × columns)
  const covered = new Int32Array(nCols)
  const rows: RowBox[] = []
  const { lines, unders } = rowLines(t, !apart)
  /** the room the last row has for the line that ends the table */
  const ending = lines[t.rows.length]
  for (let ri = 0; ri < t.rows.length; ri++) {
    const row = t.rows[ri]
    let g = Math.min(row.before ?? 0, nCols)
    const cells: CellBox[] = []
    for (const [ci, cell] of row.cells.entries()) {
      while (g < nCols && covered[g] > ri) g++
      // (spans as the grid has room for: a crafted span of a billion columns is not one)
      const span = Math.max(1, Math.min(cell.colSpan, nCols - g))
      const rspan = Math.max(1, Math.min(cell.rowSpan, t.rows.length - ri))
      if (rspan > 1) for (let k = g; k < g + span; k++) covered[k] = Math.max(covered[k], ri + rspan)
      const from = edges[Math.min(g, cols.length)]
      const cw = edges[Math.min(g + span, cols.length)] - from
      // (the columns of a right-to-left table stand from the right)
      const cx = t.bidi ? total - from - cw : from
      const pad = shownCell(t, cell).pad.map((v) => v * PX) as [number, number, number, number]
      // (half of the room between two cells is each one's; at the table's edge the cell has all of it)
      const out = apart ? ([!ri, g + span >= cols.length, ri + rspan >= t.rows.length, !g].map((edge) => (edge ? apart : apart / 2)) as [number, number, number, number]) : undefined
      // (the right edge of a right-to-left table is where its columns begin)
      if (out && t.bidi) [out[1], out[3]] = [out[3], out[1]]
      out?.forEach((v, i) => (pad[i] += v))
      // (its text stands below the line above it, as in Word, and the table ends below its last line)
      pad[0] += lines[ri]
      if (ri + rspan >= t.rows.length) pad[2] += ending
      const inner = Math.max(1, cw - pad[1] - pad[3])
      const shown = shownIn(t.rows, ri, cell)
      const said = (row.h ?? 0) * PX - (out ? pad[0] - out[0] + pad[2] - out[2] : pad[0] + pad[2])
      const edge = cellEdges(t, ri, ci, prior)
      const exact = row.exact && rspan === 1 && said > 0
      const content = cell.turn
        ? // (wrapped at the height of its rows: laid out below, when that is known)
          !exact && wrapsTurned(t.rows.slice(ri, ri + rspan))
          ? { ...(await stack(env, [], inner, f, depth)), h: 0 }
          : await turned(env, cell, shown, inner, rspan > 1 ? 0 : said, exact ? undefined : 'all', f, depth, edge)
        : await stack(over(inCell(env, inner), cell.shd), shown, inner, f, depth, 0, true, exactly(t, ri, rspan, said), edge)
      const tc = cell.tc ?? row.tc
      cells.push({ cell, ri, g, x: cx, w: cw, content, edge, pad, ...(out ? { out } : {}), ...(color(cell.shd) ? { shd: color(cell.shd) } : {}), ...(tc ? { tint: color(CHANGED_FILL[tc.k]) } : {}) })
      g += span
    }
    let h = 0
    for (const c of cells) if (c.cell.rowSpan <= 1) h = Math.max(h, c.content.h + c.pad[0] + c.pad[2])
    // an empty row is as high as its cells' padding and an empty line
    if (!cells.length) h = 0
    const want = (row.h ?? 0) * PX + (apart && row.h ? (ri ? apart / 2 : apart) + (ri === t.rows.length - 1 ? apart : apart / 2) : 0)
    h = row.exact && want > 0 ? want : Math.max(h, want)
    rows.push({ h, line: lines[ri], cells, want, header: !!row.header, cantSplit: !!row.cantSplit || !!row.exact, exact: !!row.exact })
  }
  /** how high the rows of a cell are, without the room around its text */
  const inside = (c: CellBox) => rows.slice(c.ri, c.ri + Math.max(1, c.cell.rowSpan)).reduce((a, x) => a + x.h, 0) - c.pad[0] - c.pad[2]
  const turn = (c: CellBox, grow?: 'fit') => turned(env, c.cell, shownIn(t.rows, c.ri, c.cell), Math.max(1, c.w - c.pad[1] - c.pad[3]), inside(c), grow, f, depth, c.edge)
  // (cells of one row first: what the merged ones need more goes to the last row they cover)
  for (const merged of [false, true])
    for (const r of rows)
      for (const c of r.cells) {
        const end = Math.min(c.ri + Math.max(1, c.cell.rowSpan), rows.length)
        if (c.cell.rowSpan > 1 !== merged) continue
        // (text wrapped at the height of its rows; where it has not the room, its rows grow)
        if (c.cell.turn && wrapsTurned(t.rows.slice(c.ri, end))) c.content = await turn(c, t.rows[end - 1].exact ? undefined : 'fit')
        else if (!merged) continue
        const more = c.content.h - inside(c)
        if (more > 0 && !t.rows[end - 1].exact) rows[end - 1].h += more
      }
  // (turned text is as long as its cell is high: its paragraphs stand at the top, in the middle or at the bottom of that)
  for (const r of rows) for (const c of r.cells) if (c.cell.turn && inside(c) > c.content.h + 0.01) c.content = await turn(c)
  let head = headerRows(rows)
  // (a table of header rows only has none to repeat: it is split like any other, as in the view)
  if (head === rows.length) head = 0
  /** for each row, the cells merged into it from rows above (a part of the table starting there draws them) */
  const into: CellBox[][] = []
  for (let ri = 0; ri < rows.length; ri++)
    for (const c of rows[ri].cells) for (let r = ri + 1; r < Math.min(ri + c.cell.rowSpan, rows.length); r++) (into[r] ??= []).push(c)
  // the rows' tops, summed once
  const tops = [0]
  for (const r of rows) tops.push(tops[tops.length - 1] + r.h)
  const rowTop = (from: number, k: number) => tops[k] - tops[from]
  /** for each row, the cells that end in it */
  const ends: CellBox[][] = rows.map(() => [])
  const lastRow = (c: CellBox) => Math.min(c.ri + Math.max(1, c.cell.rowSpan), rows.length) - 1
  for (const r of rows) for (const c of r.cells) ends[lastRow(c)].push(c)
  /** what of a cell's content a part of the table shows: from the cell's start or not, clipped or whole */
  interface Shown {
    part: Part
    fresh: boolean
    cut: boolean
  }
  /**
   * The cell as far as it goes in the rows drawn, from row `r` to before row `end`. `first`: they begin with `r`;
   * `open`: they end before `end`, and the table goes on on another page. Its lines go to `over`, to be drawn after the
   * cells: none of them covers the line of another with its shading.
   */
  const drawCell = (c: CellBox, cx: number, top: number, h: number, sink: Sink, over: DrawItem[], r: number, end: number, first: boolean, open: boolean, shown?: Shown) => {
    const cell = c.cell
    const node = sink.tag?.tagger.cell(t, cell, sink.tag.in)
    const inside: Sink = node ? { ...sink, tag: { tagger: sink.tag!.tagger, in: node } } : sink
    const [oT, oR, oB, oL] = c.out ?? [0, 0, 0, 0]
    /** the cell's own box */
    const [x1, y1, x2, y2] = [cx + oL, top + oT, Math.max(cx + oL, cx + c.w - oR), Math.max(top + oT, top + h - oB)]
    const b = shownCell(t, cell).borders
    const [t0, r0, b0, l0] = [cssBorder(b.t), cssBorder(b.r), cssBorder(b.b), cssBorder(b.l)]
    // (below repeated header rows a cell with no line of its own leaves theirs free)
    const fillTop = first && !t0 ? Math.min(y2, y1 + lines[r]) : y1
    const ground = sink.ground ?? sink.items
    for (const fill of [c.shd, c.tint]) if (fill) ground.push({ t: 'path', d: rectPath(x1, fillTop, x2 - x1, y2 - fillTop), fill: { t: 'color', color: fill } })
    for (const [line, a, b] of [[cssBorder(cell.cross?.down), y1, y2], [cssBorder(cell.cross?.up), y2, y1]] as const) if (line) ground.push(...borderLine(line, x1, a, x2, b))
    if (shown) {
      const { part, fresh } = shown
      // (what goes on on another page stands at the top of the cell, below its line)
      const padT = fresh ? c.pad[0] : lines[r]
      const free = fresh && part.next === undefined ? h - c.pad[0] - c.pad[2] - part.h : 0
      const off = cell.vAlign === 'middle' ? Math.max(0, free / 2) : cell.vAlign === 'bottom' ? Math.max(0, free) : 0
      if (shown.cut) {
        const inner: Sink = { ...inside, items: [], ground: sink.ground && [] }
        part.draw(cx + c.pad[3], top + padT + off, inner)
        const clip = rectPath(cx - 1, top, c.w + 2, h)
        if (inner.ground?.length) ground.push({ t: 'group', clip, items: inner.ground })
        sink.items.push({ t: 'group', clip, items: inner.items })
      } else part.draw(cx + c.pad[3], top + padT + off, inside)
    }
    // the line above stands at the top of the row, in the room that has for it, the line below in that of the next row: at
    // the end of the table in that of the last one, at the end of a page below the part
    const half = (b: Border | undefined) => (c.out ? 0 : bw(b) / 2)
    const yt = y1 + half(t0)
    const yb = y2 + half(b0) - (!c.out && !open && end >= rows.length ? ending : 0)
    const ye = b0 ? yb + half(b0) : y2
    if (t0) over.push(...borderLine(t0, x1, yt, x2, yt))
    if (b0) over.push(...borderLine(b0, x1, yb, x2, yb, true))
    if (l0) over.push(...borderLine(l0, x1, y1, x1, ye))
    if (r0) over.push(...borderLine(r0, x2, y1, x2, ye, true))
  }
  /** the lines around the table (its cells stand apart), or around the part of it from `y` down */
  const frame = tableFrame(t)
  const drawFrame = (x0: number, y: number, h: number, sink: Sink, top = true, bottom = true) => {
    if (!frame || h <= 0) return
    const [a, b] = [x0 + x, x0 + x + total]
    for (const [line, inner, ...at] of [[top ? frame.t : undefined, false, a, y, b, y], [bottom ? frame.b : undefined, true, a, y + h, b, y + h], [frame.l, false, a, y, a, y + h], [frame.r, true, b, y, b, y + h]] as const) {
      const css = cssBorder(line)
      if (css) (sink.ground ?? sink.items).push(...borderLine(css, ...at, inner))
    }
  }
  /**
   * All of a cell's content in `h` px of cell: a row of exact height shows what starts inside it (as do header rows
   * of a cell merged down past them, where they are repeated: `ends` false)
   */
  const whole = (c: CellBox, h: number, ends = true): Shown => {
    const cut = (!ends || rows[lastRow(c)].exact) && c.content.h + c.pad[0] + c.pad[2] > h + 0.01
    // (the notes of the lines that do not show are the page's all the same)
    const part = { ...(cut ? c.content.take(undefined, h - c.pad[0], { over: true }) : { h: c.content.h, none: false, draw: c.content.draw }), notes: c.content.notes }
    return { part, fresh: true, cut }
  }
  const take: TBox['take'] = (from, room, how = {}, head = 0, cost) => {
    const at = from ?? { ri: 0, used: 0, cells: new Map<TableCell, Cursor | null>() }
    /** how far the cells not done are */
    const state = new Map(at.cells)
    /** the line above the part, where a cell that goes on has it again (and a row that does, in what it has left) */
    const line = rows[at.ri]?.line ?? 0
    const padOf = (c: CellBox, fresh: boolean) => (fresh ? c.pad[0] : line)
    /** the tops of the part's rows, and its end */
    const top = [0]
    /** the cells of the part: its rows [s, e) they are in, and what they show */
    const cells: { c: CellBox; s: number; e: number; shown?: Shown }[] = []
    /** the cells that reach the row looked at, by the part's row each starts in */
    const open = new Map<CellBox, number>()
    for (const c of into[at.ri] ?? []) open.set(c, 0)
    const called: Note[] = []
    /** what the notes of the rows placed take at the foot of the page */
    let foot = 0
    let feet = false
    /** the notes that have their room there: one called again by a later row takes none */
    const held = new Set<string>()
    const unheld = (notes: Note[]) => notes.filter((n) => !held.has(noteKey(n.ref)))
    let next: TableAt | undefined
    /** what of a cell goes into the part when it ends `end` px from its top */
    const cellPart = (c: CellBox, s: number, end: number, h: Take): Shown | undefined => {
      const cur = state.get(c.cell)
      if (cur === null) return undefined
      const fresh = cur === undefined
      const part = c.content.take(cur, end - top[s] - padOf(c, fresh), h)
      return { part, fresh, cut: !fresh || part.next !== undefined }
    }
    /** how far a cell's part reaches down from the part's top */
    const reach = (c: CellBox, s: number, v: Shown) => top[s] + padOf(c, v.fresh) + v.part.h + (v.part.next === undefined ? c.pad[2] : 0)
    const notesOf = (c: CellBox, s: number, v: Shown) => v.part.notes.map((n) => ({ ref: n.ref, y: top[s] + padOf(c, v.fresh) + n.y }))
    const place = (c: CellBox, s: number, e: number, shown: Shown | undefined, done: boolean) => {
      cells.push({ c, s, e, shown })
      if (shown) called.push(...notesOf(c, s, shown))
      if (done) state.delete(c.cell)
      else state.set(c.cell, shown ? (shown.part.next ?? null) : null)
      open.delete(c)
    }

    /**
     * The notes of a merged cell take room as far as its lines go down the part, row by row: of each, how many of
     * them have theirs
     */
    const noted = new Map<CellBox, number>()
    const merged = (c: CellBox) => c.cell.rowSpan > 1 || c.ri < at.ri
    /** the notes of what `v` shows of a merged cell that have no room yet */
    const newNotes = (c: CellBox, s: number, v: Shown) => notesOf(c, s, v).slice(noted.get(c) ?? 0)

    for (let ri = at.ri; ri < rows.length; ri++) {
      // (the part ends before row `upto`, whatever room is left)
      if (ri === how.upto) {
        next = { ri, used: 0, cells: state }
        break
      }
      const row = rows[ri]
      const k = ri - at.ri
      const y = top[k]
      const used = k ? 0 : at.used
      const again = used ? line : 0
      const rest = Math.max(0, row.h - used) + again
      if (how.over) {
        // (in a row of exact height, a table in it: its rows that start inside, whole, clipped by that row)
        if (y >= room - 0.01) {
          next = { ri, used, cells: state }
          break
        }
        for (const c of row.cells) open.set(c, k)
        for (const c of ends[ri]) {
          const s = open.get(c)!
          // (from where the pages before left it)
          const v = state.get(c.cell) === undefined ? whole(c, y + rest - top[s]) : cellPart(c, s, y + rest, how)
          place(c, s, k + 1, v, true)
        }
        top.push(y + rest)
        continue
      }
      const forced = !!how.force && y === 0
      for (const c of row.cells) open.set(c, k)
      // does the row go in whole? (a cell merged down to it may need more of it, for what the pages before left)
      let h = rest
      // (the line that ends the table may go past the foot of a page, as the one below the last row of any page does)
      const past = ri === rows.length - 1 && !row.exact ? ending : 0
      let fits = y + h <= room + past + 0.01
      const done: [CellBox, number, Shown | undefined][] = []
      for (const c of fits ? ends[ri] : []) {
        const s = open.get(c)!
        if (row.exact) {
          const cur = state.get(c.cell)
          const v = cellPart(c, s, y + rest, { over: true })
          // (aligned as all of it would be, when it is here from its start)
          done.push([c, s, v && cur === undefined ? whole(c, y + rest - top[s]) : v])
          continue
        }
        const v = cellPart(c, s, room, {})
        done.push([c, s, v])
        if (!v) continue
        if (v.part.next !== undefined) fits = false
        else h = Math.max(h, reach(c, s, v) - y)
      }
      const adds: Note[] = []
      /** of merged cells, how many notes have room once the row is in */
      const counts: [CellBox, number][] = []
      if (cost && fits) {
        for (const c of row.cells) if (!merged(c) && state.get(c.cell) === undefined) for (const n of c.content.notes) adds.push({ ref: n.ref, y: y + c.pad[0] + n.y })
        for (const [c, s] of open) {
          if (!c.content.notes.length) continue
          const ended = done.find((d) => d[0] === c)
          // (a cell that goes on: its lines down to this row's end)
          const v = ended ? ended[2] : merged(c) ? cellPart(c, s, y + h, {}) : undefined
          if (!v || (!merged(c) && v.fresh)) continue
          const own = newNotes(c, s, v)
          adds.push(...own)
          counts.push([c, (noted.get(c) ?? 0) + own.length])
        }
      }
      const asks = unheld(adds)
      const under: { h: number; last?: boolean } | undefined = asks.length ? cost!(asks, feet) : undefined
      if (fits && y + h + foot + (under?.h ?? 0) <= room + past + 0.01) {
        for (const [c, s, v] of done) place(c, s, k + 1, v, true)
        foot += under?.h ?? 0
        feet ||= !!under?.h
        for (const n of asks) held.add(noteKey(n.ref))
        for (const [c, count] of counts) noted.set(c, count)
        top.push(y + h)
        if (under?.last && ri + 1 < rows.length) {
          next = { ri: ri + 1, used: 0, cells: state }
          break
        }
        continue
      }
      // the row is cut: each cell at its own last line that fits
      const cut = (avail: number, force: boolean) => {
        const takes: [CellBox, number, Shown | undefined][] = []
        let need = 0
        let some = false
        let all = true
        // (every cell that starts in the row shows its first line with the others, or the row is not cut here)
        let each = true
        for (const [c, s] of open) {
          const v = cellPart(c, s, y + avail, { force: force && s === 0 })
          takes.push([c, s, v])
          if (!v) continue
          if (!v.part.none) {
            some = true
            need = Math.max(need, Math.min(reach(c, s, v), force ? Infinity : y + avail) - y)
          } else if (c.ri === ri && lastRow(c) === ri && v.fresh) each = false
          if (lastRow(c) === ri && v.part.next !== undefined) all = false
        }
        // (at the top of a page, a row with nothing left to draw ends on it, however high it says it is)
        if (row.exact || (force && all)) need = Math.max(need, Math.min(avail, rest))
        const notes: Note[] = []
        for (const [c, s, v] of takes) if (v) notes.push(...newNotes(c, s, v))
        const under = foot + (cost && notes.length ? cost(unheld(notes), feet).h : 0)
        const end = row.exact ? need >= rest - 0.01 : all && (force || need >= rest - 0.01)
        const fit = y + need + under <= room + 0.01
        return { takes, need, end, fit, ok: fit && (force || (some && each)) }
      }
      const avail = room - y
      // (notes take room from the lines: by halving, as what goes in with its notes only grows with the height)
      const search = (force: boolean) => {
        const most = cut(avail, force)
        if (most.ok) return most
        let found: typeof most | undefined
        if (cost)
          for (let lo = 0, hi = avail, n = 0; n < 24 && hi - lo > 0.5; n++) {
            const mid = (lo + hi) / 2
            const c = cut(mid, force)
            if (c.fit) {
              lo = mid
              if (c.ok) found = c
            } else hi = mid
          }
        return found
      }
      let found: ReturnType<typeof cut> | undefined
      // (nor is a row begun where its least height does not go in, be there room for its text or not, as in Word; but for
      // one higher than a page, and the first one below the header rows at the top of a page)
      const low = row.want > avail - foot + 0.01 && row.want <= (how.page ?? 0) && !(how.force && ri === head)
      if (forced || (!row.cantSplit && !low && ri >= head && avail > 0)) {
        found = search(false)
        // (at the top of a page something is taken: the lines no page holds, and if their notes have no room, those go on)
        if (!found && forced) found = search(true) ?? cut(avail, true)
      }
      if (!found) {
        next = { ri, used, cells: state }
        for (const c of row.cells) open.delete(c)
        break
      }
      top.push(y + found.need)
      for (const [c, s, v] of found.takes) {
        if (lastRow(c) === ri && found.end) place(c, s, k + 1, v, true)
        else place(c, s, k + 1, v && { ...v, cut: true }, false)
      }
      if (!found.end) next = { ri, used: used + found.need - again, cells: state }
      else if (ri + 1 < rows.length) next = { ri: ri + 1, used: 0, cells: state }
      break
    }
    // the cells merged down past the part's last row: what goes into its rows
    const n = top.length - 1
    for (const [c, s] of open) if (s < n) place(c, s, n, cellPart(c, s, top[n], {}), false)
    const heights = top.slice(1).map((v, i) => v - top[i])
    const reaches: number[] = []
    for (const { s, e } of cells) reaches[s] = Math.max(reaches[s] ?? 0, e)
    const joined: [number, number][] = []
    for (let r = 0, from = 0, to = 0; r < n; r++) {
      to = Math.max(to, r + 1, reaches[r] ?? 0)
      if (to === r + 1) (joined.push([from, to]), (from = to))
    }
    const drawRows = (i0: number, i1: number, x0: number, y0: number, sink: Sink) => {
      const over: DrawItem[] = []
      for (const { c, s, e, shown } of cells) {
        const a = Math.max(s, i0)
        const b = Math.min(e, i1)
        if (a < b) drawCell(c, x0 + x + c.x, y0 + top[a] - top[i0], top[b] - top[a], sink, over, at.ri + a, at.ri + b, a === 0, b === n && !!next, s >= i0 ? shown : undefined)
      }
      for (const line of over) (sink.ground ?? sink.items).push(line)
      drawFrame(x0, y0, top[i1] - top[i0], sink, !i0, i1 === n)
    }
    return {
      h: top[n],
      ...(next ? { next } : {}),
      none: !n && !!next,
      notes: called.sort((a, b) => a.y - b.y),
      rows: heights,
      below: next || rows[rows.length - 1]?.exact ? 0 : ending,
      drawRows,
      joined,
      draw: (x0, y0, sink) => drawRows(0, n, x0, y0, sink),
    }
  }
  const box: TBox = {
    around: rows.some((r) => r.cells.some((c) => c.content.around)),
    x,
    w: total,
    rows,
    head,
    headH: tops[head],
    headLine: (ri) => (head ? Math.max(0, unders[head - 1] - (lines[ri] ?? 0)) : 0),
    draw(from, to, x0, y, sink) {
      const over: DrawItem[] = []
      const open = to < rows.length
      // (a merged cell begun on an earlier page goes on empty)
      for (const c of into[from] ?? []) {
        const end = Math.min(c.ri + Math.max(1, c.cell.rowSpan), to)
        drawCell(c, x0 + x + c.x, y, rowTop(from, end), sink, over, from, end, true, open && end === to)
      }
      for (let ri = from; ri < rows.length && ri < to; ri++) {
        for (const c of rows[ri].cells) {
          const h = rowTop(ri, Math.min(ri + Math.max(1, c.cell.rowSpan), to))
          drawCell(c, x0 + x + c.x, y + rowTop(from, ri), h, sink, over, ri, Math.min(lastRow(c) + 1, to), ri === from, open && lastRow(c) + 1 >= to, whole(c, h, lastRow(c) < to))
        }
      }
      for (const line of over) (sink.ground ?? sink.items).push(line)
      drawFrame(x0, y, rowTop(from, Math.min(to, rows.length)), sink)
    },
    take,
  }
  return box
}
