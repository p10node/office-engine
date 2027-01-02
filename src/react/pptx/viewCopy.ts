/**
 * Copying the text of slides that are shown, not edited (the viewer, a box nobody is in): from the model, as from the box
 * edited. The browser's own copy of the page has the look the slide is drawn with (sizes shrunk to fit, what a
 * placeholder gives) as if the text said it, and the bullets as characters of the text.
 */
import type { TextBody, TPara } from '../../core/pptx/types'
import { MAX_COPIED, PICTURES, shownPicture } from '../common/copied-pictures'
import { getSel } from '../edit/input'
import { clipHtml } from './clipboard'
import { copyShown, type TextPoint } from './PptxEditor'
import { shownText } from './Slide'

const boxOf = (n: Node) => {
  for (let e: Node | null = n; e; e = e.parentNode) if (e.nodeType === 1 && shownText.has(e as Element)) return e as Element
  return undefined
}

/**
 * Whether all the text `range` takes of the page is that of slide boxes, which is read from the model. One that begins or
 * ends outside them (all the slides' text selected) is then cut to them; anything else in it (a chart's labels, the page
 * around the slides) is the browser's to copy, or it would be left out.
 */
function boxesOnly(within: HTMLElement, range: Range): boolean {
  if (!within.contains(range.commonAncestorContainer)) return false
  const walk = document.createTreeWalker(within, NodeFilter.SHOW_TEXT)
  for (let n = walk.nextNode(); n; n = walk.nextNode()) {
    const e = n.parentElement!
    if (!n.textContent!.trim() || !range.intersectsNode(n) || boxOf(n) || e.closest('style, title, desc, defs')) continue
    // (what is not drawn or cannot be selected is no part of a copy)
    if (e.getClientRects().length && getComputedStyle(e).userSelect !== 'none') return false
  }
  return true
}

/** the runs of a paragraph as they are counted in it: a field is one thing */
const lengths = (p: TPara) => p.runs.map((r) => ({ len: r.fld || r.br ? 1 : r.text.length, whole: !!r.fld }))

/** where the end `node`, `offset` of a selection is in the paragraph drawn as `el`: characters before it */
function offsetIn(el: Element, runs: { len: number; whole: boolean }[], node: Node, offset: number, end: boolean): number {
  let o = 0
  for (const run of el.querySelectorAll('[data-r]')) {
    const { len, whole } = runs[Number(run.getAttribute('data-r'))]
    const r = document.createRange()
    r.selectNodeContents(run)
    const side = r.comparePoint(node, offset)
    if (side < 0) return o
    if (!side && run.tagName !== 'BR') {
      r.setEnd(node, offset)
      const into = r.toString().length
      // (a field is one thing: a selection that ends in it takes it)
      return o + (whole ? (into && (end || into === run.textContent!.length) ? 1 : 0) : Math.min(len, into))
    }
    o += len
  }
  return o
}

/** where in `text`, drawn in the page and not edited, the point `x`, `y` of the window is; undefined: in none of its characters */
export function shownPoint(doc: Document, text: TextBody, x: number, y: number): TextPoint | undefined {
  const d = doc as Document & { caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null }
  const at = d.caretPositionFromPoint?.(x, y)
  const range = at ? null : d.caretRangeFromPoint?.(x, y)
  const [node, offset] = at ? [at.offsetNode, at.offset] : [range?.startContainer, range?.startOffset ?? 0]
  const box = node && boxOf(node)
  if (!box || shownText.get(box) !== text) return undefined
  const para = Array.from(box.children).findIndex((el) => el.contains(node))
  return para < 0 ? undefined : { para, o: offsetIn(box.children[para], lengths(text.paras[para]), node, offset, false) }
}

/**
 * The rectangle of `table` that holds the selected `parts`, a row after the other: what is selected of each of its places,
 * nothing where nothing is, so that every cell stands under the one it was under.
 */
function cellRows<T extends { cell: HTMLTableCellElement | null }>(table: HTMLTableElement, parts: T[]): T[][][] {
  // (the column a cell begins in: the cells before it, merged ones over more than one, also from rows above)
  const taken: boolean[][] = []
  const at = new Map<HTMLTableCellElement, [number, number]>()
  Array.from(table.rows).forEach((tr, r) => {
    let c = 0
    for (const td of tr.cells) {
      while (taken[r]?.[c]) c++
      at.set(td, [r, c])
      for (let i = 0; i < td.rowSpan; i++) for (let j = 0; j < td.colSpan; j++) (taken[r + i] ??= [])[c + j] = true
      c += td.colSpan
    }
  })
  const places = parts.map((p) => at.get(p.cell!)!)
  const top = Math.min(...places.map(([r]) => r))
  const left = Math.min(...places.map(([, c]) => c))
  const rows = Math.max(...places.map(([r]) => r)) - top + 1
  const cols = Math.max(...places.map(([, c]) => c)) - left + 1
  return Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => parts.filter((_, i) => places[i][0] === top + r && places[i][1] === left + c)))
}

const escaped = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')

/** the pictures `range` takes of the slides, as HTML; without their bytes (`carry` false: the host's) they are only named */
function pictures(within: HTMLElement, range: Range, carry: boolean): { img: Element; html: string }[] {
  const room = { ...MAX_COPIED }
  return [...within.querySelectorAll<HTMLImageElement>(PICTURES)]
    .filter((img) => range.intersectsNode(img))
    .map((img) => {
      // (marked as ours, with a document's key where the picture has one: a paste without the bytes says it was left out)
      const own = img.dataset.oeOwn ?? ''
      const { data, size = { w: img.offsetWidth, h: img.offsetHeight } } = shownPicture(img, carry ? room : null)
      // (its size as seen, in px)
      return { img, html: `<img data-oe-own="${escaped(own)}"${data ? ` src="${data}"` : ''} alt="${escaped(img.alt)}" width="${Math.round(size.w)}" height="${Math.round(size.h)}">` }
    })
}

/**
 * Puts the selected text of the slides in `within` on the clipboard, and in its HTML the pictures selected with it
 * (`carry`: with their bytes); false: it takes other text too, or none of theirs.
 */
export function copyText(within: HTMLElement, data: DataTransfer, carry: boolean): boolean {
  const sel = getSel(within)
  if (!sel?.rangeCount || sel.isCollapsed) return false
  const range = sel.getRangeAt(0)
  const first = boxOf(range.startContainer)
  const last = boxOf(range.endContainer)
  if (!(first && last && within.contains(first) && within.contains(last)) && !boxesOnly(within, range)) return false
  const boxes = [...within.querySelectorAll('.de-txt, [data-cols], .de-txt > div')].filter((e) => shownText.has(e) && range.intersectsNode(e))
  const parts = boxes.flatMap((box) => {
    const text = shownText.get(box)!
    const cell = box.closest('td')
    // (an empty cell is drawn for its height: there is nothing in it to copy)
    if (cell && text.empty) return []
    let from: TextPoint | undefined
    let to: TextPoint | undefined
    Array.from(box.children).forEach((el, para) => {
      const p = text.paras[para]
      if (!p || !range.intersectsNode(el)) return
      const runs = lengths(p)
      const all = runs.reduce((n, r) => n + r.len, 0)
      from ??= { para, o: el.contains(range.startContainer) ? offsetIn(el, runs, range.startContainer, range.startOffset, false) : 0 }
      to = { para, o: el.contains(range.endContainer) ? offsetIn(el, runs, range.endContainer, range.endOffset, true) : all }
    })
    if (!from || !to) return []
    const { plain, paras } = copyShown(text, from, to)
    return [{ plain, html: clipHtml(paras), cell, box }]
  })
  if (!parts.some((p) => p.plain)) return false
  const drawn = pictures(within, range, carry)
  // (cells of one table go as a table: in a sheet each has its cell again)
  const table = parts[0].cell?.closest('table')
  if (parts.length > 1 && table && parts.every((p) => p.cell?.closest('table') === table)) {
    const rows = cellRows(table, parts)
    data.setData('text/plain', rows.map((r) => r.map((c) => c.map((p) => p.plain).join('\n')).join('\t')).join('\n'))
    data.setData('text/html', `<table>${rows.map((r) => `<tr>${r.map((c) => `<td>${c.map((p) => p.html).join('\n')}</td>`).join('')}</tr>`).join('')}</table>${drawn.map((d) => d.html).join('')}`)
  } else {
    data.setData('text/plain', parts.map((p) => p.plain).join('\n'))
    // (each where the page has it among the texts)
    const inOrder = [...parts.map((p) => ({ at: p.box, html: p.html })), ...drawn.map((d) => ({ at: d.img, html: d.html }))].sort((a, b) => (a.at.compareDocumentPosition(b.at) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1))
    data.setData('text/html', inOrder.map((x) => x.html).join('\n'))
  }
  return true
}
