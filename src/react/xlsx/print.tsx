import { Fragment, type CSSProperties, type ReactNode } from 'react'
import { boxSize, CellBox } from './checkbox'
import { byCell, sparklineEl } from './sparklines'
import { drawingBox, PrintedDrawing, readDrawings, type ShownDrawing } from './drawings'
import { rotated, tilted } from './turned'
import type { DocumentClient } from '../../core/worker/client'
import type { ShownSigns } from '../../core/xlsx/numfmt'
import type { CellOut, Merge, WorkbookMeta } from '../../core/xlsx/types'
import type { Printable } from '../file/print'
import { edgeBorder, facingBorder, lineOf, type BorderLine, type Side } from '../../core/xlsx/borders'
import type { Axis } from './axis'
import { condDecor, ICON_ROOM, lookAt, lookCss, type Looks } from './cond'
import { fitCell, fontPx } from './fit'
import { indentOf } from '../../core/xlsx/fit'
import { fontOf, lineWidth, rotatedHeight, runCss, wrapHeights } from './measure'
import { oneLine, oneLineAt } from '../../core/xlsx/rowfit'
import { ownColor } from '../../core/xlsx/styles'
import { boxedHeight, cellAlign, cellPads, fills, fillTimes, mergedSpans, readsRtl, shrinkBy, spreadPitch, stopsOf, textPlace, textRoom, boxState } from '../../core/xlsx/textrun'
import { cssColor, cssPaint } from '../../core/color'
import { dict } from '../../core/dict'
import { findLinks, openHref } from '../../core/url'
import { type Strings } from '../strings/en'

export interface SheetLayout {
  /** the columns run from the right */
  rtl?: boolean
  rows: number
  cols: number
  rowAxis: Axis
  colAxis: Axis
  merges: Merge[]
  /** the columns that have a format of their own: [first, last, style index] */
  colStyles?: [number, number, number][]
  gridLines: boolean
  done: boolean
  /** why the sheet did not load completely */
  error?: string
}

const CHUNK = 2000
const MAX_PRINT_ROWS = 20_000
/** how far the table of a web page goes past the cells used to lie under a drawing: empty cells, rows and columns */
const DRAWN_CELLS = 20_000
const DRAWN_ROWS = 1000
const DRAWN_COLS = 200
/** Rows per `<table>`: Chrome paginates one long table in worse than linear time; short tables stay linear. */
const TABLE_ROWS = 100
/** printable width (px) of portrait / landscape paper after margins (A4 and Letter) */
const PORTRAIT_W = 700
const LANDSCAPE_W = 960

async function sheetRows(client: DocumentClient, sheet: () => number, rows: number, signs?: ShownSigns): Promise<{ data: Map<number, CellOut[]>; looks: Looks; rowStyles: Map<number, number> }> {
  const out = new Map<number, CellOut[]>()
  const looks: Looks = new Map()
  const rowStyles = new Map<number, number>()
  for (let r0 = 0; r0 < rows; r0 += CHUNK) {
    const b = await client.call('xlsx.block', sheet(), r0, Math.min(rows, r0 + CHUNK), true, signs)
    for (const row of b.rows) {
      out.set(row.r, row.cells)
      if (row.cf) looks.set(row.r, row.cf)
      if (row.s) rowStyles.set(row.r, row.s)
    }
  }
  return { data: out, looks, rowStyles }
}

/** the addresses the cells of the sheet lead to, by cell (row * 16384 + column): those a browser may open */
async function sheetHrefs(client: DocumentClient, sheet: () => number, rows: number): Promise<Map<number, string>> {
  const out = new Map<number, string>()
  for (let r0 = 0; r0 < rows; r0 += CHUNK) {
    for (const [r, c, address] of await client.call('xlsx.hrefs', sheet(), r0, Math.min(rows, r0 + CHUNK))) {
      const href = openHref(address)
      if (href) out.set(r * 16384 + c, href)
    }
  }
  return out
}

/** the text of a cell with the web and mail addresses in it made links; `own`: the cell has a color of its own */
function withLinks(text: string, raw: string, wraps: boolean, own: boolean): ReactNode {
  const out: ReactNode[] = []
  let at = 0
  for (const l of findLinks(raw)) {
    const href = openHref(l.href)
    if (!href) continue
    const [start, end] = wraps ? [l.start, l.end] : [oneLineAt(raw, l.start), oneLineAt(raw, l.end)]
    if (start > at) out.push(text.slice(at, start))
    out.push(
      <a key={start} href={href} className={own ? 'de-xlink de-xlink-own' : 'de-xlink'}>
        {text.slice(start, end)}
      </a>,
    )
    at = end
  }
  if (!out.length) return text
  if (at < text.length) out.push(text.slice(at))
  return out
}

/**
 * A sheet on paper, as the engine lays it out (print area, paper, scaling, titles, breaks, header and footer, charts
 * and pictures): the PDF file when `pdf` is asked and the engine can write it, else its pages to print. `signal` gives
 * the pages up.
 */
export async function sheetPaper(client: DocumentClient, sheet: number, pdf: boolean, title: string, t: Strings, signs?: ShownSigns, signal?: AbortSignal, showFormulas?: boolean): Promise<Printable | Blob> {
  signal?.throwIfAborted()
  // (the sheet on screen is printed, also one of a file whose sheets are all hidden)
  const pages = client.call('pages.svg', { sheets: [sheet], hidden: true, pdf, title, shown: signs, showFormulas, timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone })
  const given = new Promise<never>((_, reject) => {
    signal?.addEventListener('abort', () => (client.call('pages.cancel').catch(() => {}), reject(signal.reason)), { once: true })
  })
  const out = await Promise.race([pages, given])
  if ('pdf' in out) return out.pdf
  // (one sheet, one paper: its pages' size is the paper's, and they hold their own margins)
  const { w, h } = out.pages[0]
  return {
    node: null,
    paper: out.pages,
    size: `${w}px ${h}px`,
    margin: '0',
    fonts: out.fonts,
    notice: out.total > out.pages.length ? t.xlsx.printOnlyFirstPages(out.pages.length, out.total, t.locale) : undefined,
  }
}

/** how much wider a text may be in the font of who reads the web page */
const WIDER = 1.4
const MAX_ROW = 1_048_575
const MAX_COL = 16_383
const SIDES: Side[] = ['borderTop', 'borderBottom', 'borderLeft', 'borderRight']

/** the lines a place gives its sides, in the order of `SIDES` */
type Lines = (BorderLine | undefined)[]

/** the shown row or column before and after each of 0 … `last`: found once, however many are hidden */
function neighbours(axis: Axis, last: number, max: number): { prev: Int32Array; next: Int32Array } {
  const prev = new Int32Array(last + 1)
  const next = new Int32Array(last + 1)
  for (let i = 0, had = -1; i <= last; i++) {
    prev[i] = had
    if (axis.size(i) > 0) had = i
  }
  let had = last + 1
  while (had <= max && axis.size(had) === 0) had++
  for (let i = last; i >= 0; i--) {
    next[i] = had > max ? -1 : had
    if (axis.size(i) > 0) had = i
  }
  return { prev, next }
}

/**
 * Gives each `<td>` the line its edges show by the grid's rule (`borders.ts`), so that the two cells of an edge say the
 * same: left to collapsed CSS borders, the left or upper of two alike wins, a gridline beats a dotted line, and a
 * table's line is not told from a cell's. Undefined when nothing on the sheet has a border.
 */
function borderSettler(l: SheetLayout, meta: WorkbookMeta, data: Map<number, CellOut[]>, looks: Looks, rowStyles: Map<number, number>, lastR: number, lastC: number) {
  const bordered = (css: object | undefined) => !!css && SIDES.some((side) => side in css)
  if (!meta.styles.some(bordered) && ![...looks.values()].some((runs) => runs.some((run) => bordered(run[2].css)))) return undefined
  const rows = neighbours(l.rowAxis, lastR, MAX_ROW)
  const cols = neighbours(l.colAxis, lastC, MAX_COL)

  // what each place says of its sides, found once; places of one format share it
  const ofStyle: Lines[] = []
  const styleLines = (si: number) => (ofStyle[si] ??= SIDES.map((side) => lineOf(meta.styles[si], side)))
  const read: { cells: Map<number, number>; rest: number | undefined; lines: Lines[] }[] = []
  const own = (r: number, c: number): Lines => {
    const row = (read[r] ??= { cells: new Map(data.get(r)?.map((x) => [x[0], x[2] ?? 0])), rest: rowStyles.get(r), lines: [] })
    let out = row.lines[c]
    if (!out) {
      out = styleLines(row.cells.get(c) ?? (row.rest || l.colStyles?.find(([min, max]) => min <= c && c <= max)?.[2] || 0))
      const said = looks.size ? lookAt(looks.get(r), c)?.css : undefined
      if (said && bordered(said)) out = SIDES.map((side, i) => (said[side] !== undefined ? lineOf(said, side) : out![i]))
      row.lines[c] = out
    }
    return out
  }
  const ownSide = (r: number, c: number, side: Side) => own(r, c)[SIDES.indexOf(side)]
  // (`own` has read the row)
  const held = (r: number, c: number) => (own(r, c), read[r].cells.has(c))

  const merged = new Map<number, Merge>()
  const endR = Math.max(lastR, rows.next[lastR] ?? 0)
  const endC = Math.max(lastC, cols.next[lastC] ?? 0)
  for (const m of l.merges) for (let r = m.r0; r <= Math.min(m.r1, endR); r++) for (let c = m.c0; c <= Math.min(m.c1, endC); c++) merged.set(r * 16384 + c, m)
  /** what (r, c) says of its side `SIDES[i]`, which it turns to the row or column `next` */
  const facing = (r: number, c: number, i: number, next: number) => {
    const m = merged.size ? merged.get(r * 16384 + c) : undefined
    return m ? facingBorder(r, c, SIDES[i], next, m, ownSide, held) : own(r, c)[i]
  }
  /** the line of the edge at side `SIDES[i]` of (r, c): top, bottom, left, right */
  const edge = (r: number, c: number, i: number): BorderLine | undefined => {
    const down = i < 2
    const before = i === 0 || i === 2
    const n = down ? (before ? rows.prev[r] : rows.next[r]) : before ? cols.prev[c] : cols.next[c]
    if (n < 0) return facing(r, c, i, (down ? r : c) + (before ? -1 : 1))
    const mine = facing(r, c, i, n)
    const other = down ? facing(n, c, i ^ 1, r) : facing(r, n, i ^ 1, c)
    return before ? edgeBorder(other, mine) : edgeBorder(mine, other)
  }
  const written = new Map<BorderLine, string>()
  const css = (b: BorderLine | undefined) => {
    if (!b) return undefined
    let out = written.get(b)
    if (out === undefined) written.set(b, (out = `${b.w}px ${b.style} ${b.color}`))
    return out
  }
  const put = (style: Record<string, unknown>, side: Side, line: string | undefined) => {
    if (line !== undefined) style[side] = line
    else if (style[side] !== undefined) delete style[side]
  }
  return (style: Record<string, unknown>, r: number, c: number, m: Merge | undefined) => {
    if (style.weakSides !== undefined) delete style.weakSides
    if (style.ruleSides !== undefined) delete style.ruleSides
    if (!m) {
      for (let i = 0; i < 4; i++) put(style, SIDES[i], css(edge(r, c, i)))
      return
    }
    // (the rows and columns the `<td>` of a merged cell covers)
    const rs = [r]
    const cs = [c]
    for (let i = r + 1; i <= Math.min(m.r1, lastR); i++) if (l.rowAxis.size(i) > 0) rs.push(i)
    for (let i = c + 1; i <= Math.min(m.c1, lastC); i++) if (l.colAxis.size(i) > 0) cs.push(i)
    SIDES.forEach((side, i) => {
      const along = i < 2 ? cs.map((c) => css(edge(rs[i ? rs.length - 1 : 0], c, i))) : rs.map((r) => css(edge(r, cs[i === 3 ? cs.length - 1 : 0], i)))
      // where a merged cell's side has not one line, the cells across say each their part
      put(style, side, along.some((x) => x !== along[0]) ? 'none' : along[0])
    })
  }
}

const VALIGN: Record<string, CSSProperties['verticalAlign']> = dict({ 'flex-start': 'top', center: 'middle', 'flex-end': 'bottom' })

/** the index in [0, `max`] of the row or column the place `px` is in */
function lineAt(axis: Axis, px: number, max: number): number {
  let lo = 0
  let hi = max
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2)
    if (axis.pos(mid) <= px) lo = mid
    else hi = mid - 1
  }
  return lo
}

/** the first of `shown` (in order) at or after `i`, else the last */
function shownFrom(shown: number[], i: number): number | undefined {
  let lo = 0
  let hi = shown.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (shown[mid] < i) lo = mid + 1
    else hi = mid
  }
  return shown[Math.min(lo, shown.length - 1)]
}

/** the cells with a thread that is not resolved, by cell (row * 16384 + column): those the grid marks */
async function markedCells(client: DocumentClient, path: string | undefined): Promise<number[]> {
  if (!path) return []
  return (await client.call('comments.list')).flatMap((c) => (!c.parent && !c.done && c.at && 'sheet' in c.at && c.at.sheet === path && c.at.r < MAX_PRINT_ROWS ? [c.at.r * 16384 + c.at.c] : []))
}

/**
 * The web page of a sheet: a table of its cells (used range, hidden rows / columns left out), with its pictures, charts
 * and shapes over them, each in the cell it starts in, so that it stays with it in whatever font the rows are set.
 * Printed from a browser, it is fitted to the paper width.
 */
export async function sheetPrintable(client: DocumentClient, sheet: () => number, l: SheetLayout, meta: WorkbookMeta, t: Strings, signs?: ShownSigns): Promise<Printable> {
  if (!l.done) throw new Error(t.xlsx.sheetLoading)
  // (the rows that did not arrive would be gone from the file made, without a word)
  if (l.error) throw new Error(t.xlsx.notAllLoaded(l.rows, t.locale))
  const { data, looks, rowStyles } = await sheetRows(client, sheet, Math.min(l.rows, MAX_PRINT_ROWS), signs)
  const hrefs = await sheetHrefs(client, sheet, Math.min(l.rows, MAX_PRINT_ROWS))
  const sparks = byCell(await client.call('xlsx.sparklines', sheet()))
  // what stands over the cells is left out where it cannot be read, and said to be: the cells are the page all the same
  let unread = false
  const without = (e: Error): never[] => {
    console.warn('[office-engine] left out of the web page:', e.message)
    unread = true
    return []
  }
  const marks = await markedCells(client, meta.sheets[sheet()]?.path).catch(without)
  const drawings: ShownDrawing[] = await readDrawings(client, sheet(), signs).catch(without)
  // (rows out of view above frozen ones are printed all the same)
  l = { ...l, rowAxis: l.rowAxis.whole(), colAxis: l.colAxis.whole() }
  let lastR = -1
  let lastC = -1
  for (const [r, cells] of data) {
    for (const c of cells) {
      if (c[1] === '' && !c[2]) continue
      lastR = Math.max(lastR, r)
      lastC = Math.max(lastC, c[0])
    }
  }
  for (const s of sparks.list) if (s.r < MAX_PRINT_ROWS) (lastR = Math.max(lastR, s.r)), (lastC = Math.max(lastC, s.c))
  const boxes = drawings.flatMap((d) => {
    const box = drawingBox(d, l.colAxis, l.rowAxis)
    return box ? [{ d, box }] : []
  })
  // cells under the drawings and the marks of comments, as far as they are not too many: a drawing further out hangs
  // from the last cell, a mark further out is left out
  const maxC = lastC + Math.max(1, Math.min(DRAWN_COLS, Math.floor(DRAWN_CELLS / Math.max(1, lastR + 1))))
  const near = marks.filter((at) => at % 16384 <= maxC)
  let endC = boxes.reduce((n, { box }) => Math.max(n, lineAt(l.colAxis, box.x + Math.max(0, box.w - 0.5), MAX_COL)), -1)
  endC = near.reduce((n, at) => Math.max(n, at % 16384), endC)
  lastC = Math.max(lastC, Math.min(endC, maxC))
  const maxR = Math.min(MAX_PRINT_ROWS - 1, lastR + Math.max(1, Math.min(DRAWN_ROWS, Math.floor(DRAWN_CELLS / (lastC + 1)))))
  let endR = boxes.reduce((n, { box }) => Math.max(n, lineAt(l.rowAxis, box.y + Math.max(0, box.h - 0.5), MAX_ROW)), -1)
  endR = near.reduce((n, at) => (at < (maxR + 1) * 16384 ? Math.max(n, Math.floor(at / 16384)) : n), endR)
  lastR = Math.max(lastR, Math.min(endR, maxR))
  const merges = l.merges.filter((m) => m.r0 <= lastR && m.c0 <= lastC)
  for (const m of merges) {
    lastR = Math.max(lastR, Math.min(m.r1, MAX_PRINT_ROWS - 1))
    lastC = Math.max(lastC, m.c1)
  }
  const cols: number[] = []
  for (let c = 0; c <= lastC; c++) if (l.colAxis.size(c) > 0) cols.push(c)
  const anchors = new Map<number, Merge>()
  /** the places a merged cell covers, and where it is written */
  const covered = new Map<number, number>()
  const key = (r: number, c: number) => r * 16384 + c
  // a row may start a new table unless a merge runs across it
  const across = new Int32Array(lastR + 2)
  const firstShown = (axis: Axis, a: number, b: number) => {
    while (a < b && axis.size(a) === 0) a++
    return a
  }
  for (const m of merges) {
    const r1 = Math.min(m.r1, lastR)
    // (written where it begins to show: its first row or column may be hidden)
    const at = key(firstShown(l.rowAxis, m.r0, r1), firstShown(l.colAxis, m.c0, Math.min(m.c1, lastC)))
    anchors.set(at, m)
    for (let r = m.r0; r <= r1; r++) for (let c = m.c0; c <= m.c1; c++) if (key(r, c) !== at) covered.set(key(r, c), at)
    if (r1 > m.r0) {
      across[m.r0 + 1]++
      across[r1 + 1]--
    }
  }
  /** the merged cells of each row, as `textRoom` takes them */
  const mergedIn = new Map<number, Merge[]>()
  for (const m of merges) for (let r = m.r0; r <= Math.min(m.r1, lastR); r++) mergedIn.set(r, [...(mergedIn.get(r) ?? []), m])
  const visibleIn = (axis: Axis, a: number, b: number) => {
    let n = 0
    for (let i = a; i <= b; i++) if (axis.size(i) > 0) n++
    return Math.max(1, n)
  }

  // what stands over a cell (drawings, the mark of a comment), by the `<td>` it is written in
  const over = new Map<number, ReactNode[]>()
  const put = (at: number, node: ReactNode) => {
    const td = covered.get(at) ?? at
    const had = over.get(td)
    if (had) had.push(node)
    else over.set(td, [node])
  }
  const rows: number[] = []
  for (let r = 0; r <= lastR; r++) if (l.rowAxis.size(r) > 0) rows.push(r)
  boxes.forEach(({ d, box }, i) => {
    const r = shownFrom(rows, d.from?.r ?? lineAt(l.rowAxis, box.y, MAX_ROW))
    const c = shownFrom(cols, d.from?.c ?? lineAt(l.colAxis, box.x, MAX_COL))
    if (r === undefined || c === undefined) return
    const td = covered.get(key(r, c)) ?? key(r, c)
    const size = { width: box.w, height: box.h }
    // (a chart's picture of its own: drawn for this page, it leaves the one on screen as it is)
    const shown: ShownDrawing = d.model ? { ...d, model: { ...d.model, key: undefined } } : d
    put(
      td,
      <div
        key={'d' + i}
        className="de-print-drawing"
        // (from the side column A is at; said outright, as the cell it hangs from reads left to right)
        style={{ [l.rtl ? 'right' : 'insetInlineStart']: box.x - l.colAxis.pos(td % 16384), top: box.y - l.rowAxis.pos(Math.floor(td / 16384)), zIndex: i + 1, ...size }}
        {...(d.els && d.title ? { role: 'img', 'aria-label': d.title } : {})}
      >
        {/* (its insides read left to right, also in a sheet that is mirrored) */}
        <div style={{ direction: 'ltr', position: 'relative', ...size }}><PrintedDrawing d={shown} style={{ left: 0, top: 0, ...size }} client={client} /></div>
      </div>,
    )
  })
  for (const at of new Set(marks)) {
    const r = Math.floor(at / 16384)
    const c = at % 16384
    // (one on a hidden cell is hidden with it)
    if (!covered.has(at) && !(l.rowAxis.size(r) && l.colAxis.size(c))) continue
    put(at, <span key={'m' + at} className="de-print-mark" role="img" aria-label={t.xlsx.cellComment} style={{ zIndex: boxes.length + 1 }} />)
  }

  const colStyle = Array.from({ length: lastC + 1 }, (_, c) => l.colStyles?.find(([min, max]) => min <= c && c <= max)?.[2] ?? 0)
  /** the format of a place without a cell: that of its row, else of its column */
  const placeStyle = (r: number, c: number) => rowStyles.get(r) || colStyle[c]
  const settle = borderSettler(l, meta, data, looks, rowStyles, lastR, lastC)
  const base = meta.baseFont as Record<string, string>
  const basePx = fontPx(base.fontSize, 14.67)
  const tables: ReactNode[][] = []
  let trs: ReactNode[] = []
  let inMerge = 0
  /** by column, whether the `<td>` last written there has a line under it */
  const under: boolean[] = []
  for (let r = 0; r <= lastR; r++) {
    inMerge += across[r]
    if (!inMerge && trs.length >= TABLE_ROWS) {
      tables.push(trs)
      trs = []
    }
    const h = l.rowAxis.size(r)
    if (!h) continue
    const cells = new Map((data.get(r) ?? []).map((c) => [c[0], c]))
    // (what stops a text of the row, found once: as in the grid and the PDF, `textrun.ts`)
    const stops = stopsOf(data.get(r) ?? [])
    const spans = mergedSpans(mergedIn.get(r) ?? [])
    const tds: ReactNode[] = []
    cols.forEach((c) => {
      if (covered.has(key(r, c))) return
      const m = anchors.get(key(r, c))
      const cell = m ? data.get(m.r0)?.find((x) => x[0] === m.c0) : cells.get(c)
      const [, value = '', si = placeStyle(m?.r0 ?? r, m?.c0 ?? c), kind = 0, format, parts, held, filled] = cell ?? []
      const look = m ? lookAt(looks.get(m.r0), m.c0) : lookAt(looks.get(r), c)
      const raw = look?.text ?? value
      const color = look?.css?.color !== undefined ? undefined : look?.text !== undefined ? look.color : format
      const { textAlign, textRotate, shrinkToFit, centerAcross: _across, fillText: _fill, checkbox: _check, distributed, valignSpread, alignItems, whiteSpace, direction, autoColor: _auto, ...rest } = (lookCss(meta.styles[si], look) ?? {}) as Record<string, string | number>
      const taken = look?.icon && !look.hide ? ICON_ROOM : 0
      // like the grid: fewer decimals or ### when a number does not fit
      const w = m ? l.colAxis.pos(Math.min(m.c1, lastC) + 1) - l.colAxis.pos(m.c0) : l.colAxis.size(c)
      const rot = Number(textRotate ?? 0)
      const tall = m ? l.rowAxis.pos(Math.min(m.r1, lastR) + 1) - l.rowAxis.pos(m.r0) : h
      const fitted = !look?.hide && kind === 1 && raw ? fitCell(raw, { w: w - taken - indentOf(rest), h: tall, rot, format: look?.text === undefined ? meta.formats[si] : '0', px: fontPx(rest.fontSize, basePx), font: fontOf(rest, base, basePx), baseFont: fontOf({}, base, basePx), free: 6, whole: !!shrinkToFit, decimal: signs?.decimal }) : undefined
      const own = (lookCss(meta.styles[si], look) ?? {}) as Record<string, string | number>
      // (a place without a cell draws no box, as in the grid)
      const box = !cell || look?.hide || look?.text !== undefined ? undefined : boxState(own, kind, value, held)
      const text = look?.hide || box !== undefined ? '' : (fitted?.text ?? (whiteSpace ? raw : oneLine(raw)))
      const rtl = readsRtl(own, kind, raw)
      const align = cellAlign(own, kind, raw)
      // the columns the text may be seen over, by the rule of the grid and the PDF
      const place = textPlace(c, own, kind, m || taken ? undefined : textRoom(c, stops, spans), (cc) => meta.styles[cells.get(cc)?.[2] ?? placeStyle(r, cc)])
      /** the px the cell's padding and borders leave its text */
      const pads = cellPads(own)
      const inner = w - taken - pads.left - pads.right
      // like the grid: a number format that fills the width has its parts at the two edges, the character it repeats
      // between: as often as there is room for, once the page is laid out (`fitText`)
      const fill = look?.text === undefined ? filled : look.fill
      let content: ReactNode = box === undefined ? text : <CellBox on={box} size={boxSize(fontPx(own.fontSize, basePx))} label={t.xlsx.checkbox} />
      // (each run of a rich text with its own font)
      const inRuns = !!parts && look?.text === undefined && !!text
      if (inRuns) content = parts.map((x, i) => <span key={i} style={runCss(x)}>{whiteSpace ? x.t : oneLine(x.t)}</span>)
      if (fitted?.squeeze) content = <span style={{ whiteSpace: 'pre', ...(shrinkToFit ? { fontSize: `${fitted.squeeze}em` } : { display: 'inline-block', transform: `scaleX(${fitted.squeeze})`, transformOrigin: 'left' }) }}>{text}</span>
      if (fill && !rot && !fitted?.squeeze && !look?.hide && text === raw && (text || fill[1].trim()))
        content = (
          <span className="de-spread">
            <span>{text.slice(0, fill[0])}</span>
            <span className="de-spread-gap">{fill[1].trim()}</span>
            <span>{text.slice(fill[0])}</span>
          </span>
        )
      // (what a text that stays where it begins runs past its cell, as far as the cells are empty: it is cut at that,
      // `fitText`, to the left under 0; past the first or last column it runs on)
      const started = !whiteSpace && !rot && place.end === c && align === (rtl ? 'right' : 'left')
      /** px of the columns it may be seen over before and after its own, as the sheet counts them */
      const before = l.colAxis.pos(c) - l.colAxis.pos(place.left)
      const after = l.colAxis.pos(Math.min(place.right, MAX_COL) + 1) - l.colAxis.pos(c + 1)
      let spill = false
      let past: number | undefined
      if (text && started) {
        // (the columns it runs towards as the sheet counts them: the other way about in a sheet from the right)
        const on = rtl === !!l.rtl
        spill = on ? place.right > c : place.left < c
        // (nothing stops it: no cut)
        if (spill && (on ? place.right < MAX_COL : place.left > 0)) past = (rtl ? -1 : 1) * (on ? after : before)
      }
      // "Fill": the text again and again, over its cell or the empty ones after it set the same way
      if (text && !rot && !look?.hide && fills(own) && !fitted?.squeeze && !(fill && text === raw)) {
        const end = Math.max(c, Math.min(place.end, lastC))
        const room = (end > c ? l.colAxis.pos(end + 1) - l.colAxis.pos(c) : w) - taken - indentOf(rest) - 6
        const times = fillTimes(lineWidth(text, own, base, basePx), room)
        spill = end > c
        past = undefined
        if (times > 1) content = inRuns ? Array.from({ length: times }, (_, n) => <Fragment key={n}>{content}</Fragment>) : text.repeat(times)
        // (from the right, the cells the copies run over are to the left: they start at the left of the last of them)
        if (l.rtl && end > c) content = <span style={{ position: 'relative', left: w - (l.colAxis.pos(end + 1) - l.colAxis.pos(c)) }}>{content}</span>
      }
      const href = text ? hrefs.get(m ? key(m.r0, m.c0) : key(r, c)) : undefined
      if (href) content = <a href={href}>{content}</a>
      else if (kind === 0 && content === text && look?.text === undefined) content = withLinks(text, raw, !!whiteSpace, ownColor(own) || !!color)
      // "Distributed": every line to both edges, a lone word in the middle
      const lone = !!distributed && !/\s/.test(text)
      if (distributed && !rot) content = <span style={{ display: 'block', textAlign: lone ? 'center' : 'justify', textAlignLast: lone ? 'center' : 'justify' }}>{content}</span>
      // vertical Justify and Distributed: wrapped lines over the whole height, as in the grid
      if (text && !rot && valignSpread && whiteSpace) {
        const line = fontPx(own.fontSize, basePx) * 1.2
        const [high] = wrapHeights([{ text, css: own, width: inner }], base, basePx)
        const pitch = spreadPitch(tall - 1, line, Math.round((high - 1) / line))
        if (pitch !== undefined) content = <span style={{ display: 'block', lineHeight: `${pitch}px`, margin: `${(line - pitch) / 2}px 0` }}>{content}</span>
      }
      /** how far the text may be seen past its cell, to each side as it is seen; set where it is not where it begins */
      let clip: CSSProperties | undefined
      if (text && !rot && !whiteSpace && !fitted && !fills(own) && !distributed) {
        const width = () => lineWidth(text, own, base, basePx, inRuns ? parts.map((x) => ({ t: oneLine(x.t), css: runCss(x) })) : undefined)
        const wide = shrinkToFit ? width() : undefined
        const by = shrinkToFit ? shrinkBy(wide!, inner) : 1
        if (by < 1) content = <span style={{ display: 'inline-block', zoom: by }}>{content}</span>
        // text that is centred, or at the side it does not begin at, keeps that side when it is wider than its cell:
        // in a `<td>` it would begin at the cell's start and be cut at its end
        else if (!started && kind !== 1 && align !== 'justify' && (place.end > c || width() * WIDER > inner)) {
          const across = place.end > c ? l.colAxis.pos(Math.min(place.end, lastC) + 1) - l.colAxis.pos(c) : w
          const justify = place.end > c || align === 'center' ? 'center' : (align === 'right') !== rtl ? 'flex-end' : 'flex-start'
          // (centred across a selection: about the middle of all of it, which is to the left in a sheet from the right)
          const shift = ((l.rtl ? -1 : 1) * (across - w)) / 2
          content = (
            <span style={{ display: 'flex', justifyContent: justify, ...(shift ? { position: 'relative', left: shift } : {}) }}>
              <span style={{ flex: 'none' }}>{content}</span>
            </span>
          )
          const [left, right] = l.rtl ? [after, before] : [before, after]
          clip = left || right ? { clipPath: `inset(0 ${-right}px 0 ${-left}px)` } : { overflow: 'hidden' }
          spill = true
        }
      }
      // turned and stacked text: a box as high as the cell, set as the grid sets it
      if (text && rot) {
        const line = fontPx(own.fontSize, basePx) * 1.2
        const tilt = Math.abs(rot) < 90 && !whiteSpace && align === 'left'
        const turned = tilt ? tilted(rot, line) : rotated(rot, () => lineWidth(text, own, base, basePx, inRuns ? parts.map((x) => ({ t: oneLine(x.t), css: runCss(x) })) : undefined), line)
        // (a row of no height of its own grows for it, as the grid's does once it is seen)
        const high = !m && h === l.rowAxis.def ? Math.max(h, boxedHeight(rotatedHeight(text, own, base, basePx, rot), pads)) : tall
        const side = align === 'center' ? 'center' : (align === 'right') !== rtl ? 'flex-end' : 'flex-start'
        content = (
          <div style={{ display: 'flex', height: high - 1, alignItems: (alignItems as string) ?? 'flex-end', justifyContent: side, overflow: tilt ? 'visible' : 'hidden' }}>
            <span style={{ display: 'inline-block', ...turned }}>{content}</span>
          </div>
        )
      }
      // only what differs from the `.de-print-table td` defaults (bottom, pre, left): keeps a big sheet's DOM small
      const style = { ...rest } as CSSProperties
      if (style.background !== undefined) style.background = cssPaint(style.background)
      if (box !== undefined && !own.textAlign) style.textAlign = 'center'
      else if (align !== 'left' || rtl) style.textAlign = align as CSSProperties['textAlign']
      const valign = VALIGN[alignItems as string]
      if (valign && valign !== 'bottom') style.verticalAlign = valign
      if (whiteSpace) style.whiteSpace = whiteSpace as CSSProperties['whiteSpace']
      if (color) style.color = cssColor(color)
      if (rtl) style.direction = 'rtl'
      else if (direction) style.direction = 'ltr'
      if (settle) {
        settle(style as Record<string, unknown>, r, c, m)
        const end = m ? Math.min(m.c1, lastC) : c
        // two `<table>`s do not collapse the borders between them: the first row of the next does not say again what the
        // last row above it does (with gridlines they lie over each other there, and the later one's fill over the line)
        if (tables.length && !trs.length && !l.gridLines) {
          let said = true
          for (let i = c; i <= end; i++) said &&= l.colAxis.size(i) === 0 || under[i]
          if (said) style.borderTop = 'none'
        }
        const line = style.borderBottom !== undefined && style.borderBottom !== 'none'
        for (let i = c; i <= end; i++) under[i] = line
        // (the side towards column A is at the right where the columns run from there)
        if (l.rtl) {
          const { borderLeft, borderRight } = style
          delete style.borderLeft
          delete style.borderRight
          if (borderLeft !== undefined) style.borderRight = borderLeft
          if (borderRight !== undefined) style.borderLeft = borderRight
        }
      }
      const decor = look && (look.bar || look.icon) ? condDecor(look, l.rowAxis.size(r), align, alignItems as string | undefined, t) : undefined
      if (decor) style.position = 'relative'
      if (taken) style.paddingLeft = taken + 2
      const spark = sparks.rows.get(m?.r0 ?? r)?.get(m?.c0 ?? c)
      if (spark) style.position = 'relative'
      let body: ReactNode = (
        <>
          {decor}
          {spark && sparklineEl(spark, sparks, { left: 0, top: 0, width: Math.max(1, w - 1), height: Math.max(1, tall - 1) }, t)}
          {(decor || spark) && text ? <span style={{ position: 'relative' }}>{content}</span> : content}
        </>
      )
      let cut: Record<string, unknown> = text && !rot && !clip && (!spill || past !== undefined) ? { 'data-de-fit': kind === 1 ? '#' : inRuns ? 'runs' : '', 'data-de-over': past || undefined } : {}
      const on = over.get(key(r, c))
      if (clip && !on) Object.assign(style, clip)
      if (on) {
        // (a clip or a direction of the `<td>` would cut or mirror what stands over it: the text takes them)
        const { direction: reads, paddingLeft = 3, paddingRight = 3 } = style
        delete style.direction
        style.position = 'relative'
        // (the text's element takes the cell's padding too: it is cut where the text of any other cell is)
        if (text) {
          delete style.paddingLeft
          delete style.paddingRight
          style.padding = 0
        }
        body = (
          <>
            {text ? (
              <span className="de-print-text" style={{ paddingLeft, paddingRight, direction: reads, ...clip }} {...cut}>
                {body}
              </span>
            ) : (
              body
            )}
            {on}
          </>
        )
        cut = {}
      }
      tds.push(
        <td
          key={c}
          style={style}
          {...cut}
          colSpan={m ? visibleIn(l.colAxis, m.c0, Math.min(m.c1, lastC)) : undefined}
          rowSpan={m ? visibleIn(l.rowAxis, m.r0, Math.min(m.r1, lastR)) : undefined}
        >
          {body}
        </td>,
      )
    })
    trs.push(
      <tr key={r} style={{ height: h }}>
        {tds}
      </tr>,
    )
  }
  if (trs.length || !tables.length) tables.push(trs)

  const width = cols.reduce((w, c) => w + l.colAxis.size(c), 0)
  // room for what reaches past the table (below it no row grows, so it stays as far past)
  const right = boxes.reduce((n, { box }) => Math.max(n, box.x + box.w - width), 0)
  const bottom = boxes.reduce((n, { box }) => Math.max(n, box.y + box.h - l.rowAxis.pos(lastR + 1)), 0)
  const landscape = width + right > PORTRAIT_W
  const fit = Math.max(0.35, Math.min(1, (landscape ? LANDSCAPE_W : PORTRAIT_W) / Math.max(1, width + right)))
  const className = l.gridLines ? 'de-print-table de-print-grid' : 'de-print-table'
  const tableStyle = { width, ...(meta.baseFont as CSSProperties) }
  const colgroup = (
    <colgroup>
      {cols.map((c) => (
        <col key={c} style={{ width: l.colAxis.size(c) }} />
      ))}
    </colgroup>
  )
  const node = (
    // (`dir` puts column A of each table at the right of it, and the tables at the right of the page)
    <div className="de-print-sheet de-print-fit" dir={l.rtl ? 'rtl' : undefined} style={{ '--de-fit': fit } as CSSProperties}>
      <div style={right || bottom ? { paddingInlineEnd: right || undefined, paddingBottom: bottom || undefined } : undefined}>
        {tables.map((rows, i) => (
          <table key={i} className={className} style={tableStyle}>
            {colgroup}
            <tbody>{rows}</tbody>
          </table>
        ))}
      </div>
    </div>
  )
  return {
    node,
    ...(l.rtl ? { dir: 'rtl' as const } : {}),
    sharePictures: true,
    size: landscape ? 'landscape' : 'auto',
    margin: '12mm',
    notice: [l.rows > MAX_PRINT_ROWS && t.xlsx.printOnlyFirst(MAX_PRINT_ROWS, t.locale), unread && t.xlsx.webPageWithoutDrawings].filter(Boolean).join('. ') || undefined,
  }
}
