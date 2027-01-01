/**
 * What the measure pass reads of a rendered block beyond its height: where its rows (a table) or lines (a paragraph)
 * are, so that pagination can cut it between two of them.
 */
import type { Paragraph, Table, TableRow } from '../../core/docx/types'
import { headerRows } from '../../core/docx/structure'
import { rowHeight } from '../../core/docx/table-look'
import type { Lines, NoteMark } from './paginate'
import type { BlockUnits, CellUnits, RowUnits } from './rowcut'

/** the height of the element `scaleIn` reads (px) */
const PROBE = 1000
export const PROBE_CSS = { width: 1, height: PROBE }

/**
 * How large the blocks to measure are drawn, by an element among them of a known height (`PROBE_CSS`): 1, unless the
 * host shows the viewer scaled or zoomed. 0: they are not drawn (hidden), nothing can be measured.
 */
export function scaleIn(probe: Element | null): number {
  const k = probe ? probe.getBoundingClientRect().height / PROBE : 0
  // (a browser zoomed by 110 % says 1,000.00006)
  return Math.abs(k - 1) < 1e-4 ? 1 : k
}

/** a length read on screen, drawn `k` times as large, in the px it was laid out with (whole 64ths, as a browser lays out) */
export const unscaled = (v: number, k: number) => (k === 1 ? v : Math.round((v / k) * 64) / 64)

/**
 * The rows [from, to) of a top-level table, rendered alone in `el` (its block): their tops and the bottom of the last,
 * the leading header rows, and the row boundaries a merged cell spans when what it holds would not fit above them.
 * `keep` counts rows from the first of the table. `k`: how large it is drawn (see `scaleIn`), here and below.
 */
export function tableLines(el: HTMLElement, t: Table, from = 0, to = t.rows.length, k = 1, cut?: Set<number>): Lines | undefined {
  const trs = Array.from(el.querySelector('table')?.tBodies[0]?.rows ?? [])
  if (!trs.length || trs.length !== to - from) return undefined
  const top = el.getBoundingClientRect().top
  // (a row that takes no place, hidden or with nothing shown in it, stands where the next one does: its own box says nothing)
  const shown = (r: number) => !trs[r].hidden && !trs[r].classList.contains('de-gone')
  let last = trs.length - 1
  while (last > 0 && !shown(last)) last--
  const ys = new Array<number>(trs.length + 1).fill(shown(last) ? unscaled(trs[last].getBoundingClientRect().bottom - top, k) : 0)
  for (let r = last, y = ys[r]; r >= 0; r--) {
    if (shown(r)) y = unscaled(trs[r].getBoundingClientRect().top - top, k)
    ys[r] = y
  }
  const head = headerRows(t.rows)
  const keep = new Set<number>()
  const rows = trs.map((tr, r) => rowUnits(tr, t, from + r, ys[r + 1] - ys[r], !!cut?.has(from + r), k))
  trs.forEach((tr, r) => {
    for (const td of Array.from(tr.cells)) {
      if (td.rowSpan <= 1) continue
      // a merged cell going on on the next page keeps what it holds above the break
      const kids = td.children
      const cs = getComputedStyle(td)
      let need = parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom)
      if (kids.length) need += unscaled(kids[kids.length - 1].getBoundingClientRect().bottom - kids[0].getBoundingClientRect().top, k)
      for (let b = r + 1; b < Math.min(r + td.rowSpan, trs.length); b++) if (ys[b] - ys[r] < need - 0.5) keep.add(from + b)
      // (a row it is in may be cut only where the cell's content is above the cut)
      for (let b = r; b < Math.min(r + td.rowSpan, trs.length); b++) {
        const row = rows[b]
        if (row) row.min = Math.max(row.min, Math.min(need - (ys[b] - ys[r]), row.h))
      }
    }
  })
  return { ys, head: head < t.rows.length ? head : 0, keep: keep.size ? [...keep] : undefined, rows }
}

/** a paragraph that is plainly one line: empty, or one run of text the browser drew in one box */
function plainLine(el: Element): boolean {
  if (!el.classList.contains('de-p') || el.childNodes.length !== 1) return false
  const run = el.firstElementChild
  if (!run) return el.textContent === '\u200b'
  return run.childNodes.length === 1 && run.firstChild!.nodeType === Node.TEXT_NODE && run.getClientRects().length === 1
}

/**
 * A row no page end cuts, as seen without reading its lines (most of a long table, and reading them is most of the
 * cost of measuring it): one of exact height, or one plain line in each cell and no height asked for.
 */
const neverCut = (tr: HTMLTableRowElement, row: TableRow): boolean =>
  !!row.exact ||
  (!row.h &&
    Array.from(tr.cells).every((td) =>
      td.dataset.ci === undefined ? td.classList.contains('de-gap') : td.rowSpan === 1 && td.childElementCount === 1 && plainLine(td.firstElementChild!),
    ))

/** where a rendered row can be cut between lines of its cells; undefined for one that cannot */
function rowUnits(tr: HTMLTableRowElement, t: Table, ri: number, h: number, starts: boolean, k: number): RowUnits | undefined {
  const row = t.rows[ri]
  if (tr.hidden || tr.classList.contains('de-gone') || neverCut(tr, row)) return undefined
  const top = tr.getBoundingClientRect().top
  const cells: CellUnits[] = []
  for (const td of Array.from(tr.cells)) {
    // (a cell of this row: not one that comes from above, nor the place a row leaves out)
    if (td.dataset.ci === undefined) continue
    const cs = getComputedStyle(td)
    // (turned text is not cut, nor a row that holds any)
    if (td.querySelector(':scope > .de-turn')) return undefined
    const src = row.cells[Number(td.dataset.ci)]
    const blocks = Array.from(td.children as HTMLCollectionOf<HTMLElement>, (el, i): BlockUnits => {
      const box = el.getBoundingClientRect()
      const at = { top: unscaled(box.top - top, k), bottom: unscaled(box.bottom - top, k) }
      const b = src.blocks[i]
      if (b?.t === 'p' && !el.classList.contains('de-gone')) {
        const lines = paraLines(el, k).ys.map((v) => v + at.top)
        if (lines.length > 2 && starts) {
          const offsets = lineStarts(el, lines.map((v) => v - at.top), 0, k)
          if (offsets) return { ...at, ys: lines, at: offsets, text: true }
          // lines that cannot be told apart: the paragraph is not cut
          return { ...at, ys: [lines[0], lines[lines.length - 1]] }
        }
        return { ...at, ys: lines, text: true }
      }
      const inner = b?.t === 'tbl' ? el.querySelector('table')?.tBodies[0]?.rows : undefined
      if (inner?.length && inner.length === (b as Table).rows.length) {
        // (a row that takes no place, hidden or with nothing shown in it, is where the one before it ends)
        let end = at.top
        const ys = Array.from(inner, (x) => {
          if (x.hidden || x.classList.contains('de-gone')) return end
          const r = x.getBoundingClientRect()
          end = unscaled(r.bottom - top, k)
          return unscaled(r.top - top, k)
        })
        ys.push(end)
        const joined = new Set<number>()
        ;(b as Table).rows.forEach((r, i) => {
          for (const c of r.cells) for (let k = i + 1; k < i + c.rowSpan; k++) joined.add(k)
        })
        return { ...at, ys, ...(joined.size ? { joined } : {}) }
      }
      return { ...at, ys: [at.top, at.bottom] }
    })
    // (a border between two cells is half each one's; cells that stand apart have theirs whole)
    const half = getComputedStyle(td.closest('table')!).borderCollapse === 'collapse' ? 2 : 1
    const pt = parseFloat(cs.paddingTop) + parseFloat(cs.borderTopWidth) / half
    // (where the content would stand at the top of the cell: a cell aligned to the middle or the bottom moves it down)
    const down = blocks.length ? blocks[0].top - pt : 0
    for (const x of blocks) {
      x.top -= down
      x.bottom -= down
      x.ys = x.ys.map((v) => v - down)
    }
    cells.push({
      pt,
      pb: parseFloat(cs.paddingBottom) + parseFloat(cs.borderBottomWidth) / half,
      blocks,
      merged: td.rowSpan > 1,
    })
  }
  return { cells, h, want: rowHeight(t, ri), cantSplit: !!row.cantSplit, exact: !!row.exact, min: 0 }
}

/** what a top-level table's rows were last measured from, and in (`lines` carries over to the edited table) */
export interface MeasuredTable {
  table: Table
  width: number
  /** which fonts had arrived */
  fonts: number
  height: number
  /** the style of the paragraph before it (see `Space`) */
  prior?: string
}

/**
 * The rows of `now` that have to be measured again after it was `was`, as [a, b): those that are not the same objects,
 * with the rows a merged cell joins them to. a === b: none. Undefined: all of it — other columns, other rows, so many
 * of them changed that measuring them alone saves nothing, or columns whose widths the first row gives.
 */
export function changedRows(was: Table, now: Table): [number, number] | undefined {
  const n = now.rows.length
  if (was === now) return [0, 0]
  if (was.rows.length !== n || was.align !== now.align || was.indL !== now.indL || was.cols.length !== now.cols.length || was.cols.some((w, i) => w !== now.cols[i])) return undefined
  let a = 0
  while (a < n && was.rows[a] === now.rows[a]) a++
  if (a === n) return [0, 0]
  let b = n
  while (was.rows[b - 1] === now.rows[b - 1]) b--
  // (a fixed layout takes a column without a width from the cells of the first row, which is not the first measured)
  if (now.cols.some((w) => !w) || now.rows.some((r) => r.cells.reduce((s, c) => s + c.colSpan, 0) > now.cols.length)) return undefined
  // (a cell of a row above that reaches into them, or of one of them that reaches below: as it is, or as it was)
  for (const t of [was, now]) {
    let end = 0
    let start = 0
    for (let r = 0; r < n; r++) {
      if (r >= end) start = r
      for (const c of t.rows[r].cells) end = Math.max(end, r + c.rowSpan)
      if (r + 1 < end) continue
      // rows [start, r] are joined
      if (start < a && r >= a) a = start
      if (start < b && r >= b - 1) b = r + 1
    }
  }
  return b - a > Math.max(20, n / 2) ? undefined : [a, b]
}

/** the marks of footnotes drawn in `el`, with where the middle of each is below `top` */
function marksIn(el: HTMLElement, top: number, k: number): { mark: Element; y: number }[] {
  const out: { mark: Element; y: number }[] = []
  for (const mark of el.querySelectorAll('[data-note^="foot-"]')) {
    // (a hidden one has no box)
    const r = mark.getClientRects()[0]
    if (r?.height) out.push({ mark, y: unscaled((r.top + r.bottom) / 2 - top, k) })
  }
  return out
}

/**
 * What of the foot of each line of a measured paragraph is empty (px): what the highest text on it leaves (see `underLines`
 * of render.tsx), which is as much as it leaves above it. `ys` has two lines meet halfway between their texts: where they
 * leave different room that is not where they do, and what is empty above it is the mean of both.
 */
export function lineFeet(el: HTMLElement, ys: number[], k = 1): number[] {
  const top = el.getBoundingClientRect().top
  const highest = Array<number>(Math.max(0, ys.length - 1)).fill(0)
  const feet = [...highest]
  for (const x of el.querySelectorAll<HTMLElement>('[data-foot]')) {
    const [high, foot] = x.dataset.foot!.split(' ').map(Number)
    for (const r of x.getClientRects()) {
      const j = r.width ? unitAt(ys, unscaled((r.top + r.bottom) / 2 - top, k)) : -1
      if (high > highest[j]) (highest[j] = high), (feet[j] = foot)
    }
  }
  return feet.map((foot, j) => (j + 1 < feet.length ? (foot + feet[j + 1]) / 2 : foot))
}

const keyOfMark = (mark: Element) => mark.getAttribute('data-note')!.replace('-', ':')

/** the line or row of `ys` that holds `y` */
function unitAt(ys: number[], y: number): number {
  let u = 0
  while (u + 2 < ys.length && ys[u + 1] <= y) u++
  return u
}

/** the marks of footnotes in a measured paragraph (or any block cut at `ys` only), by the line each is on */
export function paraNotes(el: HTMLElement, ys: number[], k = 1): NoteMark[] | undefined {
  const out = marksIn(el, el.getBoundingClientRect().top, k).map(({ mark, y }) => {
    const unit = unitAt(ys, y)
    return { key: keyOfMark(mark), unit, line: unit }
  })
  return out.length ? out : undefined
}

/**
 * The marks of footnotes in a measured table (`l`: its lines, from `tableLines`): the row of each, and where the row can
 * be cut, the cell, block and line it is on, so that a note goes with its line.
 */
export function tableNotes(el: HTMLElement, l: Lines, k = 1): NoteMark[] | undefined {
  const body = el.querySelector('table')?.tBodies[0]
  if (!body) return undefined
  const top = el.getBoundingClientRect().top
  const out = marksIn(el, top, k).map(({ mark, y }) => {
    let tr: Element = mark
    while (tr.parentElement && tr.parentElement !== body) tr = tr.parentElement
    const unit = Math.max(0, Array.prototype.indexOf.call(body.rows, tr))
    const own = tr as HTMLTableRowElement
    const at: NoteMark = { key: keyOfMark(mark), unit, line: Math.round(y - l.ys[unit]) }
    const units = l.rows?.[unit]
    if (units) {
      const tds = Array.from(own.cells).filter((td) => td.dataset.ci !== undefined)
      const c = tds.findIndex((td) => td.contains(mark))
      const blocks = c < 0 ? [] : Array.from(tds[c].children)
      const b = blocks.findIndex((x) => x.contains(mark))
      const x = units.cells[c]?.blocks[b]
      if (x) {
        const inBlock = y - unscaled(blocks[b].getBoundingClientRect().top - top, k)
        at.cell = { c, b, l: unitAt(x.ys.map((v) => v - x.top), inBlock) }
      }
    }
    return at
  })
  return out.length ? out : undefined
}

/**
 * The lines of a table of which the rows [a, b) were measured again, `part`, with a row before and after them when
 * there is one (borders are shared between rows), and its height. The other rows keep their heights.
 */
export function joinRows(old: Lines, height: number, part: { lines: Lines; height: number }, a: number, b: number): { l: Lines; h: number } {
  const n = old.ys.length - 1
  const from = Math.max(0, a - 1)
  const at = (k: number) => part.lines.ys[k - from]
  const top = a ? old.ys[a] - at(a) : 0
  const ys = old.ys.slice(0, a)
  for (let k = a; k <= b; k++) ys.push(at(k) + top)
  const delta = ys[b] - old.ys[b]
  for (let k = b + 1; k <= n; k++) ys.push(old.ys[k] + delta)
  // (under the last row, its border: measured with it, or as it was)
  const h = ys[n] + (b === n ? part.height - at(n) : height - old.ys[n])
  const keep = [...(old.keep ?? []).filter((k) => k <= a || k >= b), ...(part.lines.keep ?? []).filter((k) => k > a && k < b)]
  // (what a row holds is counted from its own top)
  const rows = old.rows && part.lines.rows && [...old.rows.slice(0, a), ...part.lines.rows.slice(a - from, b - from), ...old.rows.slice(b)]
  // (the marks of the rows measured again, in place of what those rows had)
  const notes = [...(old.notes ?? []).filter((x) => x.unit < a || x.unit >= b), ...(part.lines.notes ?? []).map((x) => ({ ...x, unit: x.unit + from })).filter((x) => x.unit >= a && x.unit < b)]
  return { l: { ys, head: part.lines.head, keep: keep.length ? keep : undefined, ...(rows ? { rows } : {}), ...(notes.length ? { notes } : {}) }, h }
}

/**
 * The one range measuring uses. Every live Range is updated by the browser on each DOM removal: one per paragraph
 * measured, waiting for the garbage collector, would make removing the measured blocks slower and slower.
 */
let shared: Range | null = null
const theRange = () => (shared ??= document.createRange())

/** inline boxes measured as a whole (pictures, text boxes, list markers), not by the text inside them */
const ATOMIC = 'img, .de-pic, .de-rule, .de-tbox, .de-ddgm, .de-ph, .de-img-missing, .de-away, .de-marker-box'

/**
 * The lines of a rendered paragraph (`el`: its box): the top of the first, the boundary between each two, the bottom
 * of the last, from the top of the box (px). The text boxes are read in order: one whose middle is below the bottom of
 * the line so far starts the next line; two lines meet halfway between the bottom of the one and the top of the other.
 * (Small raised text a line begins with, as the number of a note, ends above the middle of the text after it: what goes
 * on right beside it is on its line all the same. Not so what begins at the other end of the paragraph: in lines set
 * closer than their text is high, a large word that begins a line may reach as far up as the end of the line before.)
 */
export function paraLines(el: HTMLElement, k = 1): Lines {
  const box = el.getBoundingClientRect()
  const cs = getComputedStyle(el)
  const top = parseFloat(cs.paddingTop) + parseFloat(cs.borderTopWidth)
  const bottom = unscaled(box.height, k) - parseFloat(cs.paddingBottom) - parseFloat(cs.borderBottomWidth)
  const lines: { t: number; b: number }[] = []
  let last: DOMRect | undefined
  const beside = (r: DOMRect, x: DOMRect) => {
    const gap = Math.max(r.left - x.right, x.left - r.right)
    return gap >= -1 && gap <= r.height / 2 && (x.top + x.bottom) / 2 >= r.top
  }
  const add = (r: DOMRect) => {
    if (!r.height) return
    const t = unscaled(r.top - box.top, k)
    const b = unscaled(r.bottom - box.top, k)
    const cur = lines[lines.length - 1]
    if (cur && ((t + b) / 2 <= cur.b || beside(r, last!))) {
      cur.t = Math.min(cur.t, t)
      cur.b = Math.max(cur.b, b)
    } else lines.push({ t, b })
    last = r
  }
  const range = theRange()
  const walk = (n: Node) => {
    for (let c = n.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3) {
        range.selectNodeContents(c)
        for (const r of range.getClientRects()) add(r)
      } else if (c.nodeType === 1) {
        // (a shape over or behind the text is on no line)
        if ((c as Element).matches('.de-float')) continue
        if ((c as Element).matches(ATOMIC)) add((c as Element).getBoundingClientRect())
        else walk(c)
      }
    }
  }
  walk(el)
  const ys = [top]
  for (let i = 1; i < lines.length; i++) {
    const y = (lines[i - 1].b + lines[i].t) / 2
    // lines that overlap that much are taken as one
    if (y > ys[ys.length - 1] + 0.5 && y < bottom - 0.5) ys.push(y)
  }
  ys.push(Math.max(bottom, top))
  return { ys }
}

/** where the line after each text wrapping break of a rendered paragraph begins (px from its top; -1: there is none) */
export function clearLines(el: HTMLElement, p: Paragraph, ys: number[], k = 1): number[] {
  const out: number[] = []
  const top = el.getBoundingClientRect().top
  const range = theRange()
  let o = 0
  for (const x of p.runs) {
    if (x.t === 'ref' && x.clears) {
      const sel = `[data-o="${o}"][data-obj]`
      const span = el.querySelector(`:scope > ${sel}, :scope > a > ${sel}, :scope > button > ${sel}`)
      const text = span && document.createTreeWalker(span, NodeFilter.SHOW_TEXT)
      let n = text?.nextNode() as Text | null | undefined
      let i = -1
      for (const c of x.clears) {
        while (n && (i = n.data.indexOf('\n', i + 1)) < 0) n = text!.nextNode() as Text | null
        if (c === null) continue
        let y = -1
        if (n) {
          range.setStart(n, i)
          range.setEnd(n, i + 1)
          const r = range.getClientRects()[0] ?? span!.getClientRects()[0]
          const mid = r && unscaled((r.top + r.bottom) / 2 - top, k)
          const next = r ? ys.findIndex((y) => y > mid + 0.5) : -1
          if (next > 0 && next < ys.length - 1) y = ys[next]
        }
        out.push(y)
      }
    }
    o += x.t === 'text' ? x.text.length : 1
  }
  return out
}

/**
 * What the line spacing adds under a picture on the last line of a rendered paragraph (px; `ys` from `paraLines`):
 * Word and the PDF let that go past the end of a page.
 */
export function spareRoom(el: HTMLElement, ys: number[], k = 1): number | undefined {
  const last = [...el.querySelectorAll<HTMLElement>(':scope > [data-spare]')].pop()
  if (!last || unscaled(last.getBoundingClientRect().bottom - el.getBoundingClientRect().top, k) <= ys[ys.length - 2]) return undefined
  return Number(last.hasAttribute('data-on-own') ? last.dataset.lone : last.dataset.spare) * (4 / 3)
}

/**
 * Where each line of a rendered paragraph starts (offsets in the paragraph; `ys` from `paraLines`): for each boundary,
 * the first character whose middle is below it (a binary search). Undefined when the characters cannot be told apart
 * that way. `from`: the paragraph is rendered from that character on.
 */
export function lineStarts(el: HTMLElement, ys: number[], from = 0, k = 1): number[] | undefined {
  const top = el.getBoundingClientRect().top
  // the paragraph's runs, each one element: an object, a tab laid out to its stop, or a text node
  const runs: { o: number; n: number; el: HTMLElement; text?: Text }[] = []
  for (const sp of el.querySelectorAll<HTMLElement>(':scope > [data-o], :scope > a > [data-o], :scope > button > [data-o], :scope > .de-on-grid > [data-o]')) {
    // (a float that takes no room is on no line, see `takesNoRoom`)
    if (sp.hasAttribute('data-empty') || sp.classList.contains('de-float')) continue
    let o = Number(sp.dataset.o)
    if (sp.hasAttribute('data-obj')) {
      runs.push({ o, n: 1, el: sp })
      continue
    }
    const within = (el: HTMLElement): boolean => {
      for (let c = el.firstChild; c; c = c.nextSibling) {
        const n = c.textContent!.length
        if (c.nodeType === 3) {
          if (n) runs.push({ o, n, el: sp, text: c as Text })
        } else if (c.nodeType !== 1) return false
        // (the tab has no width of its own: it is where the gap before it is)
        else if ((c as Element).classList.contains('de-tabchar') && c.textContent === '\t') runs.push({ o, n: 1, el: c as HTMLElement })
        // (an element for a look of the text, see `letters` in render.tsx)
        else if (c.nodeName === 'SPAN') {
          if (!within(c as HTMLElement)) return false
          continue
        } else return false
        o += n
      }
      return true
    }
    if (!within(sp)) return undefined
  }
  if (!runs.length) return undefined
  const len = runs[runs.length - 1].o + runs[runs.length - 1].n
  const { text: lastText, el: lastEl } = runs[runs.length - 1]
  const end = lastText ? lastText.data : lastEl.textContent
  const broken = !!end?.endsWith('\n')
  const range = theRange()
  const runAt = (o: number) => {
    let lo = 0
    let hi = runs.length - 1
    while (lo < hi) {
      const m = (lo + hi + 1) >> 1
      if (runs[m].o <= o) lo = m
      else hi = m - 1
    }
    return runs[lo]
  }
  /** the middle of the character at `o`, from the top of the paragraph */
  const mid = (o: number) => {
    const r = runAt(o)
    let rect: DOMRect
    if (!r.text) {
      // (what a text wrapping break at its end has on the line after it is not of its lines: see `belowFloats`)
      const below = r.el.textContent!.endsWith('\n') ? [...r.el.querySelectorAll('[data-below]')].at(-1) : undefined
      if (below) range.setStart(r.el, 0), range.setEndBefore(below)
      rect = (below ? range : r.el).getBoundingClientRect()
    }
    else {
      // (what comes before the first run is not drawn, as hidden text: it is where that begins)
      let i = Math.max(0, Math.min(o - r.o, r.n - 1))
      // the second half of a surrogate pair is where the first is
      if (i > 0 && (r.text.data.charCodeAt(i) & 0xfc00) === 0xdc00) i--
      range.setStart(r.text, i)
      range.setEnd(r.text, i + 1)
      rect = range.getBoundingClientRect()
    }
    return unscaled((rect.top + rect.bottom) / 2 - top, k)
  }
  const at = [from]
  for (let k = 1; k < ys.length - 1; k++) {
    let lo = at[k - 1] + 1
    let hi = len
    while (lo < hi) {
      const m = (lo + hi) >> 1
      if (mid(m) > ys[k]) hi = m
      else lo = m + 1
    }
    // a line break belongs to the line it ends
    const r = lo < len ? runAt(lo) : undefined
    if (r?.text && r.text.data[lo - r.o] === '\n') lo++
    // (nothing but the empty line after the break that ends the paragraph)
    if (lo >= len && !(k === ys.length - 2 && broken)) return undefined
    at.push(lo)
  }
  return at
}
