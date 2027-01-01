/**
 * Tab stops. The browser lays the text out and only knows tabs every so many spaces from where the text of the
 * paragraph starts: that is where a tab of a Word document goes when the paragraph sets no stop and is not indented
 * (the document's default tab stop is its tab size). Else (the paragraph sets its own stops, holds an absolute position
 * tab, is indented: the default stops count from the text margin, and a hanging indent is a stop; or a tab has a line
 * under or through it, which a browser does not draw under a tab) each of its tabs is an element of no width of its
 * own, with the gap that brings the text after it to the stop before it: to the left of it, centered on it, ending at
 * it, or with its decimal symbol on it. Text at such a stop past the edge of the paragraph stays on its line, as in Word
 * (a page number at the margin, in a contents line whose text ends before it). Done on the elements as they are drawn (and as they are measured), again
 * after every change. A slide's paragraphs with tabs are laid out the same way.
 */
import { createElement, type ReactNode } from 'react'
import { decimalAt } from '../../core/decimal'
import type { ParaStyle } from '../../core/docx/types'

const PX = 96 / 72

type AbsTab = { a: string; indent?: boolean; ld?: string }

/**
 * Text with each of its tabs an element of its own, given its width by `layoutTabs`. An absolute position tab says
 * where it goes: `ptab` is the first tab's, `tabs` each one's when there are several (null: a tab to the next stop).
 * `apart`: the text between them is in elements too.
 */
export function tabPieces(text: string, ptab?: AbsTab, tabs?: (AbsTab | null)[], apart = false): ReactNode {
  if (!text.includes('\t')) return text
  const out: ReactNode[] = []
  text.split('\t').forEach((part, i) => {
    if (i > 0) {
      const abs = tabs ? tabs[i - 1] : i === 1 ? ptab : undefined
      out.push(createElement('span', { key: i, className: 'de-tabchar', 'data-ptab': abs?.a, 'data-rel': abs?.indent ? 'indent' : undefined, 'data-ld': abs?.ld }, '\t'))
    }
    if (part) out.push(apart ? createElement('span', { key: `t${i}` }, part) : part)
  })
  return out
}
/** where a tab goes without a stop set, in a document that does not say: the next half inch */
const DEFAULT_STOP = 36 * PX

/** px of a line given to what stands after a tab while it is measured: more than any page is wide */
const ROOM = 3000

/** the default tab stop of the document: the tab size of its paragraphs (a length) */
const defaultStop = (size: string | undefined) => (/px$/.test(size ?? '') && parseFloat(size!) >= 1 ? parseFloat(size!) : DEFAULT_STOP)

interface Stop {
  /** px from the text margin */
  pos: number
  a: string
  ld?: string
}

/** `data-tabs` of a paragraph element: "pos,a,ld;…" (pt), empty when it only holds absolute position tabs */
export function tabsAttr(tabs: { pos: number; a: string; ld?: string }[] | undefined): string {
  return (tabs ?? []).map((t) => `${+t.pos.toFixed(2)},${t.a}${t.ld ? ',' + t.ld : ''}`).join(';')
}

function stopsOf(attr: string): Stop[] {
  const out: Stop[] = []
  for (const part of attr.split(';')) {
    const [pos, a, ld] = part.split(',')
    if (a && Number.isFinite(Number(pos))) out.push({ pos: Number(pos) * PX, a, ld })
  }
  return out
}

/**
 * The width, on its first line, of what stands between the tab `from` and the tab `to` (the end of the paragraph
 * without one), px on screen; `upTo`: of so many characters of it (below 0: all). Read text by text: a range over the
 * elements between the two is not read the same by every browser.
 */
function widthBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined, upTo = -1): number {
  const doc = pel.ownerDocument
  const range = doc.createRange()
  const walker = doc.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let top: number | undefined
  let a = Infinity
  let b = -Infinity
  const add = (rects: Iterable<DOMRect>) => {
    for (const r of rects) {
      if (!r.width) continue
      top ??= r.top
      // (what goes on on the next line is not what stands at the stop)
      if (Math.abs(r.top - top) > r.height / 2) continue
      a = Math.min(a, r.left)
      b = Math.max(b, r.right)
    }
  }
  let started = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (n === from) started = true
    if (n === to) break
    if (!started || from.contains(n)) continue
    if (n.nodeType === 1) {
      // a picture, an equation, a drawing: its box, not what is in it (a cut picture holds a larger one)
      const e = n as Element
      const whole = e.matches('img, math, svg, .de-pic, .de-ddgm, .de-rule, .de-tbox')
      // (what floats over the page takes no width)
      const floats = e.matches('.de-float, .de-float-of, .de-flow-float, .de-flow-strut')
      if (whole && !floats) add([e.getBoundingClientRect()])
      if (whole || floats) walker.currentNode = lastIn(e)
      continue
    }
    const len = n.textContent?.length ?? 0
    range.setStart(n, 0)
    range.setEnd(n, upTo < 0 ? len : Math.min(upTo, len))
    add(range.getClientRects())
    if (upTo >= 0 && (upTo -= len) < 0) break
  }
  return b > a ? b - a : 0
}

/** where the text between two tabs goes on on the next line: the width of the space its first line ends with (else 0), px on screen */
function spaceAtEnd(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined): number {
  const range = pel.ownerDocument.createRange()
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT)
  walker.currentNode = from
  let last: DOMRect | undefined
  let space = 0
  for (let n = walker.nextNode(); n && !to?.contains(n); n = walker.nextNode()) {
    if (from.contains(n) || afloat(n)) continue
    for (const m of n.nodeValue!.matchAll(/\S+|\s+/g)) {
      range.setStart(n, m.index)
      range.setEnd(n, m.index + 1)
      const at = range.getBoundingClientRect()
      const ink = m[0].trim()
      if (last && ink && at.top > last.top + at.height / 2) return space
      if (!ink) {
        range.setEnd(n, m.index + m[0].length)
        space = range.getClientRects()[0]?.width ?? 0
      } else [last, space] = [at, 0]
    }
  }
  return 0
}

/** of a paragraph: how wide it is (`full`), how wide from text margin to text margin and where that begins (`edge`), and its indents; px of the page, before its zoom */
function widthsOf(pel: HTMLElement, cs: CSSStyleDeclaration, rtl: boolean) {
  const px = (v: string) => parseFloat(v) || 0
  // the text margins, and the paragraph's indents inside them (px of the page, before its zoom); one below zero is a
  // margin of the element, which then starts before the text margin or ends after it. (In a right-to-left paragraph
  // everything is measured from the right)
  const [outL, outR] = (rtl ? [cs.marginRight, cs.marginLeft] : [cs.marginLeft, cs.marginRight]).map((v) => Math.min(0, px(v)))
  const edge = px(rtl ? cs.borderRightWidth : cs.borderLeftWidth) - outL
  // (as wide as it is laid out: offsetWidth and clientWidth are rounded, and text at the right edge of a paragraph taken
  // for wider than it is goes to the next line)
  const borders = px(cs.borderLeftWidth) + px(cs.borderRightWidth)
  const full = px(cs.width) ? px(cs.width) + (cs.boxSizing === 'border-box' ? 0 : px(cs.paddingLeft) + px(cs.paddingRight) + borders) : pel.offsetWidth
  const width = full - borders + outL + outR
  const indL = px(rtl ? cs.paddingRight : cs.paddingLeft) + outL
  const indR = px(rtl ? cs.paddingLeft : cs.paddingRight) + outR
  return { edge, full, width, indL, indR }
}

/** whether a right stop past the margin is at the margin (Word from 2013 on; not in a right-to-left paragraph) */
const endsTabs = (cs: CSSStyleDeclaration): boolean => !!cs.getPropertyValue('--docx-tabs-end').trim()

/** in an object that is drawn elsewhere and is on no line (see `takesNoRoom`) */
const afloat = (n: Node): boolean => !!(n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest('.de-float, .de-float-of')

/** the last node of `n`'s content, `n` itself where it has none: where a walk goes on to pass it over */
const lastIn = (n: Node): Node => (n.lastChild ? lastIn(n.lastChild) : n)

/** the decimal symbol of the document, where that says it: `","` */
const symbolOf = (cs: CSSStyleDeclaration) => cs.getPropertyValue('--docx-decimal').trim().slice(1, -1) || undefined

/** the text between the tab `from` and the tab `to` (the end of the paragraph without one), up to a line break */
function textBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined): string {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = from
  let out = ''
  for (let n = walker.nextNode(); n && n !== to && !out.includes('\n'); n = walker.nextNode()) {
    if (n.nodeType === 3 && !from.contains(n) && !afloat(n)) out += n.nodeValue
    // (a slide's line break)
    else if (n.nodeName === 'BR') break
  }
  return out.split('\n', 1)[0]
}

/**
 * The elements that hold the text between the tab `from` and the tab `to` (the end of the line or paragraph without
 * one); undefined where text of it is not in elements of its own.
 */
function heldBy(pel: HTMLElement, from: HTMLElement, to: HTMLElement | undefined): HTMLElement[] | undefined {
  const out: HTMLElement[] = []
  /** the siblings from `n` on: 1 when the text ends in them, -1 when it cannot be told apart */
  const along = (n: ChildNode | null): number => {
    for (; n; n = n.nextSibling) {
      if (n === to) return 1
      if (n.nodeType === 3 && n.nodeValue) return -1
      if (n.nodeType !== 1) continue
      if (to && n.contains(to)) return along(n.firstChild)
      out.push(n as HTMLElement)
      if ((n as Element).matches('[data-obj], .de-float-of')) continue
      const br = n.textContent!.indexOf('\n')
      if (br >= 0) return br === n.textContent!.length - 1 ? 1 : -1
    }
    return 0
  }
  for (let n: HTMLElement = from; n !== pel; n = n.parentElement!) {
    const end = along(n.nextSibling)
    if (end) return end > 0 ? out : undefined
  }
  return out
}

/** whether a line break stands between the tab `from` and the tab `to` */
function brokenBetween(pel: HTMLElement, from: HTMLElement, to: HTMLElement): boolean {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT)
  walker.currentNode = from
  for (let n = walker.nextNode(); n && !to.contains(n); n = walker.nextNode()) if (n.nodeValue!.includes('\n') && !afloat(n)) return true
  return false
}

/** the text right before a tab that its run begins with: an element of the line, which can break the line behind it */
function runBefore(pel: HTMLElement, t: HTMLElement): HTMLElement | undefined {
  let n: HTMLElement = t
  while (n !== pel && !n.previousSibling) n = n.parentElement!
  const p = n === t || n === pel ? null : n.previousSibling
  return p instanceof (pel.ownerDocument.defaultView ?? window).HTMLElement && getComputedStyle(p).display === 'inline' ? p : undefined
}

/** moves the elements `by` px to the right of where the line has them */
function hold(els: HTMLElement[], by: number) {
  for (const el of els) {
    el.dataset.held = ''
    el.style.setProperty('--docx-held', `${by.toFixed(2)}px`)
  }
}

/**
 * The layout of one paragraph's tabs, as steps: each reads the page and hands back what to write for it, so that the
 * paragraphs of a text can be read together before any is written (see `layoutParas`).
 */
function* tabSteps(pel: HTMLElement): Generator<() => void, void> {
  const tabs = tabsOf(pel)
  if (!tabs.length) return
  const stops = stopsOf(pel.dataset.tabs ?? '')
  // (nothing of the page is read before the first write: that would lay it out once more)
  const doc = pel.classList.contains('de-p')
  // (what is in a cell of a right-to-left table says its own direction)
  const rtl = !!pel.closest('[dir="rtl"]:not(table)')
  // (a slide's tabs count from the paragraph's margin and the line they make is then aligned, as in its PDF: measured
  // with the line at the margin; so do those of a centred or right-aligned paragraph of a document)
  const align = !doc || (!rtl && /^(center|right)$/.test(pel.style.textAlign)) ? pel.style.textAlign : undefined
  // (a contents line whose text ends before its number: read with the room for that from the start, see below)
  const plain = doc && !rtl && pel.style.textAlignLast !== 'justify'
  const early = plain && parseFloat(pel.style.paddingRight) > 0 && (stops.length ? stops[stops.length - 1].a : tabs[0].dataset.ptab) === 'right'
  // (between two words of the other direction the gap of a tab would be a space of theirs: the columns of a header are
  // held apart by a mark of the paragraph's direction. Not with ordinary tabs, where the caret has to pass it)
  const dir = tabs.some((t) => t.dataset.ptab) ? (rtl ? 'rtl' : 'ltr') : undefined
  yield () => {
    if (align !== undefined) pel.style.textAlign = 'start'
    for (const t of tabs) {
      t.dataset.on = ''
      if (dir) t.dataset.dir = dir
      else delete t.dataset.dir
      t.style.setProperty('--docx-gap', '0px')
      if (t.style.marginLeft) t.style.marginLeft = ''
      if (doc) t.dataset.turn = ''
    }
    if (early) tabs[0].style.marginLeft = `${-ROOM}px`
  }
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const { edge, full, width, indL, indR } = widthsOf(pel, cs, rtl)
  const every = defaultStop(cs.tabSize)
  const symbol = symbolOf(cs)
  /** where the lines end, and how far out text at a stop past that may end (0: not at all, as where every line is stretched) */
  const right = width - indR
  const most = !plain || cs.direction === 'rtl' ? 0 : width + (pel.closest('td, th, .de-tbox') ? 0 : (parseFloat(cs.getPropertyValue('--docx-past')) || 0) * PX)
  // (in PowerPoint the text at a right, centre or decimal stop past a slide's box ends at the box's edge, on its line;
  // where lines do not wrap, the box goes as far as the stop)
  const clamps = !doc && !pel.closest('.de-nowrap')
  const ends = doc && !rtl && endsTabs(cs)
  if (ends) for (const s of stops) if (s.a === 'right') s.pos = Math.min(s.pos, Math.max(width, right))
  /** how far to the right of where the line has it the text stands since the last tab */
  let shift = 0
  /** what the tab's gap is so far */
  let had = 0
  for (const [i, t] of tabs.entries()) {
    const box = pel.getBoundingClientRect()
    const scale = full ? box.width / full : 1
    const own = tabBox(t)
    const bare = own.width / (scale || 1) - had
    had = 0
    // (the text moved is on the line above)
    if (shift && (brokenBetween(pel, tabs[i - 1], t) || (own.top + own.bottom) / 2 > tabBox(tabs[i - 1]).bottom)) shift = 0
    /** the next stop set; past the last one, the next default stop (they count from the text margin) */
    const stopAfter = (x: number): Stop => {
      let set = stops.find((s) => s.pos > x + 0.5)
      if (set && clamps && set.a !== 'left' && set.pos > right + 0.5) set = { ...set, pos: right, a: 'right' }
      // (a hanging indent is a stop too: the text after a tab on the first line starts where the other lines do)
      return x < indL - 0.5 && !(set && set.pos <= indL + 0.5) ? { pos: indL, a: 'left' } : (set ?? { pos: (Math.floor((x + 0.5) / every) + 1) * every, a: 'left' })
    }
    /** the place of the tab, and of its stop; `out`: how far the line has it to the left of where it is */
    const place = (out: number, at = tabBox(t)) => {
      const x = (rtl ? box.right - at.right : at.left - box.left) / (scale || 1) - edge + out
      const abs = t.dataset.ptab
      if (abs) {
        const [a, b] = t.dataset.rel === 'indent' ? [indL, width - indR] : [0, width]
        return { x, stop: { pos: abs === 'center' ? (a + b) / 2 : abs === 'right' ? b : a, a: abs } as Stop, leader: undefined }
      }
      const stop = stopAfter(x)
      return { x, stop, leader: stop.ld }
    }
    const next = tabs[i + 1]
    /** the gap before the text at a stop, and how wide all of the text is */
    const gapTo = ({ x, stop }: { x: number; stop: Stop }): [w: number, all: number] => {
      if (stop.a !== 'center' && stop.a !== 'right' && stop.a !== 'decimal') return [stop.pos - x, 0]
      const all = widthBetween(pel, t, next) / (scale || 1)
      // (a number without a decimal symbol ends at the stop)
      const upTo = stop.a === 'decimal' ? decimalAt(textBetween(pel, t, next), symbol) : -1
      // (at the margin what is too long goes on on the next line, and the last word on this one ends there)
      const seg = upTo >= 0 ? widthBetween(pel, t, next, upTo) / (scale || 1) : ends && stop.a === 'right' && stop.pos > Math.max(width, right) - 0.5 && all ? all - spaceAtEnd(pel, t, next) / (scale || 1) : all
      const gap = stop.pos - x - (stop.a === 'center' ? seg / 2 : seg)
      // (text that ends at the edge: a browser rounds what it lays out, a hair too long and it is on the next line)
      const over = x + gap + all - right + 0.05
      return [all && over > 0 && over < 1 ? gap - over : gap, all]
    }
    let at!: ReturnType<typeof place>
    let w = 0
    /** the tab's margin: it takes back how far the text before it was moved, unless the text after it is as well */
    let margin = 0
    let held: HTMLElement[] | undefined
    /** the text goes to a stop past the edge, and ends where it may (read with room for all of it on the line) */
    const holds = () => {
      const there = place(shift + ROOM)
      const [gap, text] = gapTo(there)
      const end = there.x + gap + text
      if (!text || gap <= 0 || end <= right || end > most + 0.5 || !(held = heldBy(pel, t, next))) return false
      ;[at, w, margin] = [there, gap, Math.min(shift, right - 0.5 - (there.x - shift) - gap - text)]
      return true
    }
    const tried = early && !i
    if (!tried || !holds()) {
      if (tried) yield () => (t.style.marginLeft = '')
      at = place(shift)
      const [gap, all] = gapTo(at)
      w = gap
      if (!tried && all && at.stop.pos + (at.stop.a === 'right' ? 0 : all) > right && at.stop.pos <= most + 0.5) {
        yield () => (t.style.marginLeft = `${-ROOM}px`)
        holds()
      }
    }
    // (after text past the edge there is no room but at a stop further out: the tab ends the line)
    if (!held && shift) w = 0
    // one that has no room begins the next line, and the text before it stays whole (where there is none either it ends this one)
    let turn = false
    if (doc && !held && !shift) {
      const text = textBefore(pel, t)
      turn = text === 'above'
      if (turn) {
        // (the browser ends the line before the tab's space, which can be wider than the room up to a stop at the edge)
        const up = place(0, t.getClientRects()[0])
        const [gap, all] = gapTo(up)
        if (up.x + gap <= right + 0.5 && (up.stop.a === 'left' || !all)) [at, w, turn] = [up, Math.max(0, Math.min(gap, right - 0.5 - up.x)), false]
      }
      const none = () => at.x + w > right + 0.5 && (at.stop.a === 'left' || !gapTo(at)[1])
      if (text === 'same' && none()) {
        // (a line stretched to the edge has its text further out than it is)
        const stretched = pel.style.textAlign
        if (stretched === 'justify') {
          yield () => (pel.style.textAlign = 'start')
          at = place(0)
          w = gapTo(at)[0]
        }
        turn = none() && at.stop.a === 'left' && stopAfter(indL).pos <= right + 0.5
        if (!turn && none()) w = Math.max(0, right - 0.5 - at.x)
        if (turn || stretched === 'justify') {
          yield () => {
            if (turn) t.dataset.turn = 'on'
            pel.style.textAlign = stretched
          }
        }
        if (turn) {
          at = place(0)
          w = gapTo(at)[0]
        }
      }
    }
    const by = shift - margin
    shift = held ? by : 0
    // (and the next tab, which is not laid out yet, takes no room there: it would take the text before it along to the next line)
    const after = held && next && (next.getBoundingClientRect().width / (scale || 1))
    if (after) had = -after
    const { leader } = at
    const abs = t.dataset.ptab
    // the gap is a no-break space (see .de-tabchar): what it lacks to be that wide is added to it
    const gap = `${(Math.max(0, w) - bare).toFixed(2)}px`
    // (the line breaks behind the text before it, in that text's size: the line it leaves would be as high as the tab)
    const before = turn ? runBefore(pel, t) : undefined
    yield () => {
      if (!abs) {
        if (leader) t.dataset.ld = leader
        else delete t.dataset.ld
      }
      t.style.setProperty('--docx-gap', gap)
      if (before) before.dataset.ends = ''
      if (turn) t.dataset.turn = before ? 'run' : 'on'
      else delete t.dataset.turn
      t.style.marginLeft = margin ? `${margin.toFixed(2)}px` : ''
      if (by > 0.01) hold([t, ...(held ?? [])], by)
      if (after) next.style.setProperty('--docx-gap', `${(-after).toFixed(2)}px`)
    }
  }
  if (align !== undefined) yield () => (pel.style.textAlign = align)
}

/**
 * Lays out the tabs of paragraphs that do not move one another's text sideways: the first tab of each, then the second
 * of each, so that the page is laid out once for every tab of the longest line and not once for every tab.
 */
export function layoutParas(paras: Iterable<HTMLElement>) {
  let live = Array.from(paras, tabSteps)
  while (live.length) {
    const writes: (() => void)[] = []
    live = live.filter((p) => {
      const step = p.next()
      if (step.done) return false
      writes.push(step.value)
      return true
    })
    for (const write of writes) write()
  }
}

/**
 * What `layoutMarkers` needs of a list item: "place of its number,hanging indent;stops" (pt), the indent being one of the
 * stops. A stop the text does not start at has its kind after its place: `300r`, `300c`, `300d`.
 */
export function markAttr(ps: ParaStyle, hang: number): string {
  const indL = ps.indL ?? 0
  const kind: Record<string, string> = { right: 'r', center: 'c', decimal: 'd' }
  const stops = (ps.tabs ?? []).filter((t) => t.a !== 'clear').map((t) => ({ pos: t.pos, a: kind[t.a] ?? '' }))
  if (hang) stops.push({ pos: indL, a: '' })
  return `${+(indL + (ps.indFirst ?? 0)).toFixed(2)},${hang};${stops.sort((a, b) => a.pos - b.pos).map((x) => +x.pos.toFixed(2) + x.a).join(',')}`
}

/** where a tab stands: one that a line ends before has a piece on that line too, of no width */
export function tabBox(t: HTMLElement): DOMRect {
  const all = t.getBoundingClientRect()
  if (t.dataset.turn === undefined) return all
  // (its space, its gap and the tab itself, of no width behind them, are pieces of their own)
  const pieces = Array.from(t.getClientRects())
  const line = pieces.at(-1)
  // (by their middles: lines of an exact height reach into each other)
  const on = line ? pieces.filter((r) => Math.abs(r.top + r.bottom - line.top - line.bottom) < line.height) : []
  if (!line || on.length === pieces.length) return all
  const left = Math.min(...on.map((r) => r.left))
  return new DOMRect(left, line.top, Math.max(...on.map((r) => r.right)) - left, line.height)
}

/** whether the line of the text right before a tab ends there ('above'), or the tab is on it ('same'); undefined without such text, or after a line break */
function textBefore(pel: HTMLElement, t: HTMLElement): 'same' | 'above' | undefined {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT)
  walker.currentNode = t
  let n = walker.previousNode()
  while (n && (!n.nodeValue || afloat(n))) n = walker.previousNode()
  if (!n || n.nodeValue!.endsWith('\n')) return undefined
  // (by its own two pieces: the text beside it can be of another size)
  const at = t.getClientRects()
  return at.length > 1 && at[at.length - 1].top > at[0].top + 0.5 ? 'above' : 'same'
}

/** the paragraph of a number's box */
const paraOf = (box: HTMLElement) => box.parentElement!.parentElement!

const tabsOf = (pel: HTMLElement) => Array.from(pel.querySelectorAll<HTMLElement>('.de-tabchar')).filter((t) => t.closest('.de-p, [data-tabs]') === pel)

/** where a line may end inside a text without spaces, or at one (not a no-break space): a hyphen, an ideograph */
const LINE_END = /[^\S\u00a0\u202f\u2007]|[\u00ad\u200b\u2010\u2013\u2014\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef-]|[\ud840-\ud8ff]/

/** whether the first word after the number of a list item is longer than a line (it is cut then, wherever it begins) */
function longWord(marker: HTMLElement, pel: HTMLElement, range: Range, scale: number): boolean {
  const walker = pel.ownerDocument.createTreeWalker(pel, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = marker
  let w = 0
  /** the bottom of the line it begins on */
  let line: number | undefined
  let cut = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (marker.contains(n) || afloat(n)) continue
    if (n.nodeType === 1) {
      if ((n as Element).matches('[data-obj], img, math, svg')) break
      continue
    }
    const text = n.nodeValue!
    const end = text.search(LINE_END)
    range.setStart(n, 0)
    range.setEnd(n, end < 0 ? text.length : end)
    const rects = range.getClientRects()
    for (const r of rects) {
      w += r.width
      // (it goes on on another line, inside this run or with this one)
      if (line === undefined) line = r.bottom
      else if ((r.top + r.bottom) / 2 > line) cut = true
    }
    if (end >= 0) break
  }
  // (one that stands on one line is not: most are)
  if (!cut) return false
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  return w / scale > pel.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0) + 0.5
}

/**
 * The room the numbers of list items take (`data-mark`): up to the tab stop after them. That is the hanging indent, which
 * the page has them at already, unless the number is wider or a stop is set before it. The text ends at a right stop, is
 * centred on a centre one, has its decimal point at a decimal one, as after any tab. The numbers are all read before
 * any is written: the page is laid out once for a list, however long (twice where such a stop is one's). An item that
 * begins with a word longer than a line begins it beside its number (`data-keep`).
 */
function layoutMarkers(root: ParentNode) {
  const markers = Array.from(root.querySelectorAll<HTMLElement>('.de-marker'))
  const all = Array.from(root.querySelectorAll<HTMLElement>('.de-marker-box[data-mark]'))
  const pel = markers[0]?.parentElement
  if (!pel) return
  const range = pel.ownerDocument.createRange()
  const scale = (pel.offsetWidth && pel.getBoundingClientRect().width / pel.offsetWidth) || 1
  const keep = markers.map((m) => longWord(m, m.parentElement!, range, scale))
  const cs = (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel)
  const every = defaultStop(cs.tabSize)
  const symbol = symbolOf(cs)
  const known = new Map<string, { at: number; hang: number; stops: { pos: number; a: string }[] }>()
  const read = (attr: string) => {
    const [own, stops] = attr.split(';')
    const [at, hang] = own.split(',').map(Number)
    const v = { at: at * PX, hang, stops: stops ? stops.split(',').map((x) => ({ pos: parseFloat(x) * PX, a: /[rcd]$/.exec(x)?.[0] ?? '' })) : [] }
    known.set(attr, v)
    return v
  }
  /** where a right stop past the margin of an item's paragraph stands, and where the paragraph's lines end */
  const marginOf = (el: HTMLElement, stops: { a: string }[]): [margin: number, end: number] => {
    const pel = paraOf(el)
    if (!stops.some((s) => s.a === 'r') || !endsTabs(cs) || pel.closest('[dir="rtl"]:not(table)')) return [Infinity, Infinity]
    const { width, indR } = widthsOf(pel, (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel), false)
    return [Math.max(width, width - indR), width - indR]
  }
  /** those whose text does not start at their stop: the number's width, the way from its end to the stop, the stop's kind, and for one at the margin how far that is past the end of the lines */
  const later: { el: HTMLElement; w: number; way: number; a: string; past?: number; tabs: HTMLElement[] }[] = []
  const takes = all.map((el): [room: string, half?: string] => {
    const num = el.firstElementChild as HTMLElement | null
    const jc = num?.dataset.jc
    range.selectNodeContents(num ?? el)
    const w = jc === 'right' ? 0 : range.getBoundingClientRect().width / scale / (jc ? 2 : 1)
    const half = jc === 'center' ? `${w.toFixed(2)}px` : undefined
    const attr = el.dataset.mark!
    if (!attr) return ['', half]
    const { at, hang, stops } = known.get(attr) ?? read(attr)
    const x = at + w + 0.01
    const [margin, end] = marginOf(el, stops)
    const placeOf = (s: { pos: number; a: string }) => (s.a === 'r' ? Math.min(s.pos, margin) : s.pos)
    const stop = stops.find((s) => placeOf(s) > x)
    if (stop?.a) {
      later.push({ el, w, way: placeOf(stop) - at - w, a: stop.a, ...(placeOf(stop) === margin ? { past: margin - end } : {}), tabs: tabsOf(paraOf(el)) })
      return ['0px', half]
    }
    const to = stop?.pos ?? (Math.floor(x / every) + 1) * every
    return [Math.abs(to - at - hang * PX) < 0.05 ? `${hang}pt` : `${(to - at).toFixed(2)}px`, half]
  })
  markers.forEach((m, i) => m.hasAttribute('data-keep') !== keep[i] && m.toggleAttribute('data-keep', keep[i]))
  all.forEach((el, i) => {
    const [room, half] = takes[i]
    if (el.style.minWidth !== room) el.style.minWidth = room
    if (half !== undefined) (el.firstElementChild as HTMLElement).style.width = half
  })
  // (the text up to the next tab, whose own gap, laid out after this, is not to push it to the next line)
  for (const { tabs } of later) {
    for (const t of tabs) {
      t.dataset.on = ''
      delete t.dataset.turn
      t.style.setProperty('--docx-gap', '0px')
    }
  }
  const rooms = later.map(({ el, w, way, a, past, tabs }): [room: string, held: HTMLElement[], by: number] => {
    const pel = paraOf(el)
    const seg = widthBetween(pel, el, tabs[0], a === 'd' ? decimalAt(textBetween(pel, el, tabs[0]), symbol) : -1) / scale
    // (at the margin: as for a tab, see `tabSteps`. A hair less than the line: a browser rounds what it lays out)
    if (past !== undefined) {
      const gap = way - past - 0.05 - seg + spaceAtEnd(pel, el, tabs[0]) / scale
      return [`${(w + Math.max(0, gap)).toFixed(2)}px`, (past > 0 && gap > 0 && !tabs.length && heldBy(pel, el, undefined)) || [], past]
    }
    return [`${(w + Math.max(0, way - (a === 'c' ? seg / 2 : seg))).toFixed(2)}px`, [], 0]
  })
  later.forEach(({ el }, i) => {
    const [room, held, by] = rooms[i]
    el.style.minWidth = room
    hold(held, by)
  })
}

/** what is of no line of its paragraph, or is no text of it */
const OFF_LINE = '.de-float, .de-float-of, .de-flow-float, .de-flow-strut'
/** an object whose text is not the line's */
const DRAWN = 'img, math, svg, .de-tbox, .de-ddgm'

/** the elements of a paragraph's text line by line, as its line breaks part them; undefined where one stands inside an element */
function brokenLines(pel: HTMLElement): { els: HTMLElement[]; text: string }[] | undefined {
  const out = [{ els: [] as HTMLElement[], text: '' }]
  for (const el of pel.querySelectorAll<HTMLElement>('[data-o]')) {
    if (el.closest('.de-p') !== pel || el.parentElement!.closest('[data-o]')?.closest('.de-p') === pel || pel.contains(el.closest(OFF_LINE))) continue
    const line = out[out.length - 1]
    line.els.push(el)
    const text = el.matches(DRAWN) || el.querySelector(DRAWN) ? '' : el.textContent!.replaceAll('\u200b', '')
    const br = text.indexOf('\n')
    if (br >= 0 && br < text.length - 1) return undefined
    line.text += br < 0 ? text : text.slice(0, br)
    if (br >= 0) out.push({ els: [], text: '' })
  }
  return out
}

/** where the elements of a line stand, px on screen; undefined where they are on more than one line */
function onOneLine(els: HTMLElement[]): { left: number; right: number } | undefined {
  let at: { left: number; right: number; top: number; bottom: number } | undefined
  for (const el of els) {
    for (const r of el.getClientRects()) {
      if (!at) at = { left: r.left, right: r.right, top: r.top, bottom: r.bottom }
      else if (r.width) {
        const middle = (r.top + r.bottom) / 2
        if (middle > at.bottom || (r.left < at.right - 1 && middle > (at.top + 3 * at.bottom) / 4)) return undefined
        at = { left: Math.min(at.left, r.left), right: Math.max(at.right, r.right), top: Math.min(at.top, r.top), bottom: Math.max(at.bottom, r.bottom) }
      }
    }
  }
  return at
}

/**
 * The numbers of a table's cells that stand at a decimal tab stop without a tab (`data-dec`: its place in pt, see
 * `cellDecimal`): each line of the paragraph goes to it, as after a tab, as far as there is room for all of the line. It
 * is moved by a margin before its first element, so no line ends elsewhere for it and the text is as it was.
 */
function layoutDecimals(root: ParentNode) {
  const had = new Set(root.querySelectorAll<HTMLElement>('[data-decimal]'))
  const paras = Array.from(root.querySelectorAll<HTMLElement>('.de-p[data-dec]')).filter((p) => p.closest('td, th, .de-tbox')?.matches('td, th'))
  const read = paras.map((pel) => ({ pel, lines: brokenLines(pel) }))
  const first = new Set(read.flatMap(({ lines }) => lines?.map((l) => l.els[0]) ?? []))
  for (const el of had) if (!first.has(el)) undecimal(el)
  if (!paras.length) return
  // (the line before a line break is stretched in a justified paragraph: read as wide as its text is)
  const stretched = paras.filter((p) => p.style.textAlign === 'justify' && p.textContent!.includes('\n'))
  for (const p of stretched) p.style.textAlign = 'start'
  // The margins of the time before stay while the lines are read, and most of them are right: a page of numbers is laid
  // out again at every key only where one changed. (Text that grew may be on two lines for its margin: read without it.)
  const moves: { el: HTMLElement; line: HTMLElement[]; to: string }[] = []
  let again = read
  for (const last of [false, true]) {
    const wrapped = new Map<HTMLElement, (typeof read)[number]>()
    for (const p of again) {
      const { pel, lines } = p
      const width = lines ? pel.offsetWidth : 0
      const cs = width ? (pel.ownerDocument.defaultView ?? window).getComputedStyle(pel) : undefined
      if (!lines || !cs || cs.writingMode !== 'horizontal-tb') continue
      const px = (v: string) => parseFloat(v) || 0
      const box = pel.getBoundingClientRect()
      const scale = box.width / width || 1
      const edge = px(cs.borderLeftWidth) - Math.min(0, px(cs.marginLeft))
      const [indL, end] = [edge + px(cs.paddingLeft) + Math.min(0, px(cs.marginLeft)), box.width / scale - px(cs.borderRightWidth) - px(cs.paddingRight)]
      const pos = parseFloat(pel.dataset.dec!) * PX + edge
      // (a part of a paragraph cut by a page: whether it begins and ends where a line of the text does)
      const [from, to] = [pel.dataset.dec!.includes('<') ? 1 : 0, lines.length - (pel.dataset.dec!.includes('>') ? 1 : 0)]
      const found: typeof moves = []
      for (let i = from; i < to; i++) {
        const { els, text } = lines[i]
        const own = els.length && !last && had.has(els[0]) ? marginNow(els[0], end - indL) : 0
        const at = els.length ? onOneLine(els) : undefined
        if (!at) {
          if (own) wrapped.set(pel, p)
          continue
        }
        const x = (at.left - box.left) / scale - own
        // (a hanging indent is a stop too: the text of the first line would go there)
        if (pos <= x + 0.5 || (!i && x < indL - 0.5 && pos > indL + 0.5)) continue
        const all = (at.right - at.left) / scale
        const n = decimalAt(text, symbolOf(cs))
        const seg = n < 0 ? all : widthOf(els, n) / scale
        const by = Math.min(pos - x - seg, end - x - all)
        // (never more than a line that got narrower has room for, as in a web page on a phone)
        if (by > 0.05) found.push({ el: els[0], line: els, to: `min(${by.toFixed(2)}px, max(0px, 100% - ${(all + x - indL + 0.05).toFixed(2)}px))` })
      }
      if (!wrapped.has(pel)) moves.push(...found)
    }
    again = [...wrapped.values()]
    if (!again.length) break
    for (const { lines } of again) for (const { els } of lines!) if (els.length) undecimal(els[0])
  }
  const goes = new Set(moves.map((m) => m.el))
  for (const el of had) if (!goes.has(el)) undecimal(el)
  for (const { el, to } of moves) {
    if (hasMargin(el, to)) continue
    el.dataset.decimal = ''
    el.style.setProperty('--docx-decimal-at', to)
  }
  for (const p of stretched) p.style.textAlign = 'justify'
  // (beside a float the line has less room than the paragraph is wide: one that does not go there stays where it was)
  const beside = moves.filter((m) => m.el.closest('td, th')!.querySelector('.de-wrap, .de-flow-float') && !onOneLine(m.line))
  for (const m of beside) undecimal(m.el)
}

/** the numbers in what `layoutDecimals` writes: how far, 0, 100 (%), and what the line takes */
const marginParts = (el: HTMLElement | string): number[] => ((typeof el === 'string' ? el : el.style.getPropertyValue('--docx-decimal-at')).match(/[\d.]+/g) ?? []).map(Number)

/** the margin an element has by it in a paragraph `room` px wide (the style of an inline element does not say it in px) */
const marginNow = (el: HTMLElement, room: number): number => {
  const [by = 0, , , taken = 0] = marginParts(el)
  return Math.min(by, Math.max(0, room - taken))
}

/** whether an element has this margin already, but for the rounding of what was measured */
const hasMargin = (el: HTMLElement, to: string): boolean => {
  const [m, n] = [marginParts(el), marginParts(to)]
  return m.length === n.length && m.every((v, i) => Math.abs(v - n[i]) < 0.05)
}

/** the width of the first `n` characters of what is in `els`, px on screen */
function widthOf(els: HTMLElement[], n: number): number {
  const range = els[0].ownerDocument.createRange()
  let left = Infinity
  let right = -Infinity
  for (const el of els) {
    const walker = el.ownerDocument.createTreeWalker(el, NodeFilter.SHOW_TEXT)
    const drawn = el.matches(DRAWN) || !!el.querySelector(DRAWN)
    const rects: DOMRect[] = drawn ? [el.getBoundingClientRect()] : []
    for (let t = drawn ? null : walker.nextNode(); t && n > 0; t = walker.nextNode()) {
      const text = t.nodeValue!.replaceAll('\u200b', '')
      if (!text) continue
      range.setStart(t, 0)
      range.setEnd(t, Math.min(n, text.length))
      n -= text.length
      rects.push(...range.getClientRects())
    }
    for (const r of rects) if (r.width) [left, right] = [Math.min(left, r.left), Math.max(right, r.right)]
    if (n <= 0) break
  }
  return right > left ? right - left : 0
}

const undecimal = (el: HTMLElement) => {
  delete el.dataset.decimal
  el.style.removeProperty('--docx-decimal-at')
}

/** lays out the numbers of list items under `root`, and the tabs of every paragraph whose tabs are elements (`data-tabs`: see `ParaView`) */
export function layoutTabs(root: ParentNode | null | undefined) {
  if (!root) return
  for (const el of root.querySelectorAll<HTMLElement>('[data-held]')) {
    delete el.dataset.held
    el.style.removeProperty('--docx-held')
    if (el.style.marginLeft) el.style.marginLeft = ''
  }
  for (const el of root.querySelectorAll<HTMLElement>('[data-ends]')) delete el.dataset.ends
  layoutMarkers(root)
  layoutDecimals(root)
  // (those of the page together; one in a table or a text box may move what is beside it)
  const apart: HTMLElement[] = []
  const paras = Array.from(root.querySelectorAll<HTMLElement>('.de-p[data-tabs]')).filter((p) => !p.closest('table, .de-tbox') || !apart.push(p))
  layoutParas(paras)
  for (const pel of apart) layoutParas([pel])
}

/** `k` shares of the paragraph's width and `c` px */
const fluid = (k: number, c: number) => `calc(${+(k * 100).toFixed(3)}cqw ${c < 0 ? '-' : '+'} ${Math.abs(c).toFixed(2)}px)`

/**
 * The tabs laid out by `layoutTabs`, for a page that is read at other widths (the web page, which runs no script): each
 * gap is said in CSS by what it was for. A tab to the right edge or the middle goes there on every narrower line;
 * another one keeps its width while the text after it fits, and gives way where it does not.
 */
export function flowTabs(root: ParentNode) {
  const paras = Array.from(root.querySelectorAll<HTMLElement>('.de-p[data-tabs]')).filter((p) => !p.closest('[data-cap]') && tabsOf(p).some((t) => t.hasAttribute('data-on')))
  // (the margins and held text of a stop past the edge: they are of one width of line)
  for (const pel of paras) {
    for (const t of tabsOf(pel)) t.style.marginLeft = ''
    for (const el of pel.querySelectorAll<HTMLElement>('[data-held]')) {
      delete el.dataset.held
      el.style.removeProperty('--docx-held')
    }
  }
  const writes: (() => void)[] = []
  for (const pel of paras) {
    const view = pel.ownerDocument.defaultView!
    const cs = view.getComputedStyle(pel)
    const px = (v: string) => parseFloat(v) || 0
    const rtl = cs.direction === 'rtl'
    const box = pel.getBoundingClientRect()
    const pad = [px(cs.paddingLeft) + px(cs.borderLeftWidth), px(cs.paddingRight) + px(cs.borderRightWidth)]
    const width = box.width - pad[0] - pad[1]
    const tabs = tabsOf(pel)
    /** where the text after the tab before starts on this line, as a measure and as it is said */
    let last: { top: number; at: number; k: number; c: number } | undefined
    for (const [i, t] of tabs.entries()) {
      const r = tabBox(t)
      const x = rtl ? box.right - pad[1] - r.right : r.left - box.left - pad[0]
      const gap = r.width
      const after = widthBetween(pel, t, tabs[i + 1])
      const same = last && Math.abs(r.top - last.top) < r.height / 2 ? last : undefined
      const [k, c] = same ? [same.k, same.c + x - same.at] : [0, x]
      const end = x + gap + after
      // (what the tab's own space takes without a gap set)
      const bare = gap - px(t.style.getPropertyValue('--docx-gap'))
      // (before the start of the lines, in a hanging indent, which a narrower page makes smaller)
      const from = k ? c : Math.max(0, c)
      // (never quite nothing: a number stays apart from the text before it)
      const most = (share: number, taken: number) => `min(${gap.toFixed(2)}px, max(${Math.min(gap, 6).toFixed(2)}px, ${fluid(share - k, -(from + taken) - 0.5)}))`
      let want: string
      let next: { k: number; c: number }
      if (end >= width - 2) {
        want = most(1, after)
        next = { k: 1, c: -after }
      } else if (after && Math.abs(x + gap + after / 2 - width / 2) < 2) {
        want = most(0.5, after / 2)
        next = { k: 0.5, c: -after / 2 }
      } else {
        want = most(1, after)
        next = { k, c: c + gap }
      }
      last = { top: r.top, at: x + gap, ...next }
      writes.push(() => t.style.setProperty('--docx-flow-gap', `calc(${want} - ${bare.toFixed(2)}px)`))
    }
    writes.push(() => (pel.dataset.flowTabs = ''))
  }
  for (const write of writes) write()
}
