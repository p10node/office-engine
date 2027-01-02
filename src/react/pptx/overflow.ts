/**
 * Where the text of a shape that leaves out the lines it has no room for (`TextBody.over`) ends on the screen, measured
 * in the page. A PDF works it out from its own lines (`lastLine` and `dotted` in core/pptx/draw.ts).
 */
import { RTL } from '../../core/bidi'
import { flowOf, spacedAbove, type Flow } from '../../core/pptx/direction'
import { LINE, lineFits, lineShift, NO_SHIFT, wordEnds } from '../../core/pptx/textframe'
import type { TextBody, TPara } from '../../core/pptx/types'

/** the last of the text that is shown: the first `n` characters of run `run` of paragraph `para` */
export interface TextEnd {
  para: number
  run: number
  n: number
  /** the paragraph goes on after it */
  within: boolean
}

export const isBefore = (a: TextEnd, b: TextEnd): boolean => (a.para - b.para || a.run - b.run || a.n - b.n) < 0

/** a rectangle as the text runs: from line to line (`top`, `bottom`), along a line in left-to-right text (`left`, `right`) */
interface Place {
  top: number
  bottom: number
  left: number
  right: number
}

type Sides = Pick<Place, 'left' | 'right'>

/** a character, or what is one thing in its line: an equation, a line break, a paragraph without text */
interface Unit extends Place {
  run: number
  from: number
  to: number
  text: string
}

interface Line {
  para: number
  units: Unit[]
  top: number
  bottom: number
  /** as high as this with single spacing */
  own: number
  /** about where its first character stands */
  base: number
  /** the column it is in, from the left */
  col: number
}

/** the most characters looked at: a text that shows more is left whole */
const MAX_UNITS = 20000

const placed = (r: DOMRect, flow: Flow | undefined): Place => {
  if (!flow) return r
  const [left, right] = flow.mode === 'sideways-lr' ? [-r.bottom, -r.top] : [r.top, r.bottom]
  return flow.mode === 'vertical-rl' ? { top: -r.right, bottom: -r.left, left, right } : { top: r.left, bottom: r.right, left, right }
}

let probe: Range | undefined
/** the one range all of it is measured with: a browser mends every range there is, until it is collected, at each change of the page */
const rangeIn = (doc: Document): Range => (probe?.startContainer.ownerDocument === doc ? probe : (probe = doc.createRange()))

/** what is drawn of a paragraph */
function* unitsOf(el: Element, p: TPara, flow: Flow | undefined): Generator<Unit & { of: Element }> {
  const doc = el.ownerDocument
  let some = false
  for (const drawn of el.querySelectorAll('[data-r], [data-c]')) {
    const run = Number(drawn.getAttribute('data-r') ?? drawn.getAttribute('data-c'))
    const r = p.runs[run]
    if (!r) continue
    some = true
    if (r.br || r.math) {
      yield { run, from: 0, to: r.text.length, text: r.br ? '' : 'x'.repeat(r.text.length), ...plain(placed(drawn.getBoundingClientRect(), flow)), of: drawn }
      continue
    }
    // (a symbol font's characters are other ones in the page, one for each)
    const typed = [...r.text]
    const range = rangeIn(doc)
    const texts = doc.createTreeWalker(drawn, NodeFilter.SHOW_TEXT)
    let at = 0
    let k = 0
    for (let node = texts.nextNode(); node; node = texts.nextNode()) {
      let i = 0
      for (const c of node.textContent!) {
        const own = typed[k++] ?? ''
        range.setStart(node, i)
        range.setEnd(node, (i += c.length))
        yield { run, from: at, to: (at += own.length), text: own, ...plain(placed(range.getBoundingClientRect(), flow)), of: node.parentElement! }
      }
    }
  }
  if (!some) yield { run: 0, from: 0, to: 0, text: '', ...plain(placed(el.getBoundingClientRect(), flow)), of: el }
}
const plain = ({ top, bottom, left, right }: Place): Place => ({ top, bottom, left, right })

/**
 * Where the text drawn whole in `el`, a block with an element for each paragraph, has to end; undefined: there is room for
 * all of it, null: it has no size yet. `box`: the text box, whose insets are its padding: `el` itself, or what
 * it is a block in (columns, a block centred between the sides).
 */
export function textEnd(el: HTMLElement, box: HTMLElement, text: TextBody): TextEnd | undefined | null {
  if (hasRoom(el, box, text)) return undefined
  const turned = new Map<HTMLElement, string>()
  // (what a shadow is made of is slanted or scaled as well)
  let held: HTMLElement | null = null
  for (let e: HTMLElement | null = el; e; e = e.parentElement) if (e.className === 'de-cast') held = e
  for (let e: HTMLElement | null = el; e; e = e.parentElement) if (held && e !== held && held.contains(e) ? e.style.transform : e.style.transform.includes('rotate')) turned.set(e, e.style.transform)
  // (measured upright, and each line at its start: how it is aligned says nothing of how long it is)
  const aligned = Array.from(el.children, (p) => [p as HTMLElement, (p as HTMLElement).style.textAlign] as const)
  for (const e of turned.keys()) e.style.transform = 'none'
  if (text.over === 'ellipsis') for (const [p, a] of aligned) if (a !== 'left' || p.style.direction === 'rtl') p.style.textAlign = 'start'
  try {
    return measured(el, box, text)
  } finally {
    // (nothing of a slide that goes is kept)
    probe?.selectNodeContents(el.ownerDocument.documentElement)
    for (const [p, a] of aligned) if (p.style.textAlign !== a) p.style.textAlign = a
    for (const [e, t] of turned) e.style.transform = t
  }
}

/** whether the paragraphs end inside the box, told without a look at their lines: so it is of nearly every text */
function hasRoom(el: HTMLElement, box: HTMLElement, text: TextBody): boolean {
  const first = el.firstElementChild as HTMLElement | null
  const last = el.lastElementChild as HTMLElement | null
  if (flowOf(text.vert) || text.cols || !first || !last || !box.offsetHeight) return false
  const pad = el.ownerDocument.defaultView!.getComputedStyle(box)
  return last.offsetTop + last.offsetHeight - first.offsetTop <= box.clientHeight - (parseFloat(pad.paddingTop) || 0) - (parseFloat(pad.paddingBottom) || 0)
}

function measured(el: HTMLElement, box: HTMLElement, text: TextBody): TextEnd | undefined | null {
  const flow = flowOf(text.vert)
  // (columns: what has no room in them stands beside them)
  const cols = !!text.cols && text.cols.n > 1
  const win = el.ownerDocument.defaultView!
  const outer = placed(box.getBoundingClientRect(), flow)
  // (a slide is drawn at its own size and scaled)
  const scale = (outer.bottom - outer.top) / (flow ? box.offsetWidth : box.offsetHeight)
  if (!(scale > 0) || !el.firstElementChild) return null
  const px = (v: string) => (parseFloat(v) || 0) * scale
  const pad = win.getComputedStyle(box)
  const room = outer.bottom - outer.top - px(pad.paddingBlockStart) - px(pad.paddingBlockEnd)
  const block = placed(el.getBoundingClientRect(), flow)
  // (lines are drawn further down than CSS has them where what their spacing adds is all above them)
  const shift = (i: number) => (spacedAbove(flow) ? lineShift(text.paras[i], i) : NO_SHIFT)
  const start = placed(el.firstElementChild.getBoundingClientRect(), flow).top - (shift(0).down + shift(0).lead) * scale
  const leading = new Map<Element, { line: number; own: number }>()
  const leadingOf = (e: Element) => {
    let of = leading.get(e)
    if (!of) {
      const st = win.getComputedStyle(e)
      leading.set(e, (of = { line: px(st.lineHeight), own: spacedAbove(flow) ? px(st.fontSize) * LINE : Infinity }))
    }
    return of
  }
  let before: Line | undefined
  let line: Line | undefined
  let left = MAX_UNITS
  /** the line just ended has no room: the text ends with the one before it */
  const over = (l: Line) => !!before && (cols ? l.units[0].left >= block.right - 0.5 || l.units[0].right <= block.left + 0.5 : !lineFits(l.top - start, l.bottom - start, room, l.own))
  const sides = (l: Line): Sides | undefined => {
    if (cols) return columnAt(l.units[0], block, text, scale)
    if (el === box) return undefined
    // (a block as wide as its widest line)
    const inner = outer.right - outer.left - px(pad.paddingInlineStart) - px(pad.paddingInlineEnd)
    return { left: block.right - inner, right: block.left + inner }
  }
  const endAt = (l: Line): TextEnd => {
    const b = before!
    // (not the spaces that end the line: they would move it where it is not at the left)
    const u = b.units.filter((x) => x.text.trim()).at(-1) ?? b.units.at(-1)!
    const within = b.para === l.para
    return text.over === 'ellipsis' ? dotted(el, b, text, sides(b), scale) : { para: b.para, run: u.run, n: u.to, within }
  }
  for (let para = 0; para < text.paras.length; para++) {
    const p = el.children[para]
    if (!p) break
    const down = shift(para).down * scale
    for (const { of, ...u } of unitsOf(p, text.paras[para], flow)) {
      if (!left--) return undefined
      const high = u.bottom - u.top
      // (a character that is not drawn: the spaces a line ends in)
      if (!high) {
        line?.units.push(u)
        continue
      }
      const base = u.bottom - 0.185 * high
      const { line: tall, own } = of === p ? { line: high, own: Infinity } : leadingOf(of)
      const [top, bottom] = [u.top - (tall - high) / 2 - down, u.bottom + (tall - high) / 2 - down]
      // (a line of the next column may stand as high as the one before)
      const col = cols ? columnOf(u, block, text, scale) : 0
      if (!line || line.para !== para || base - line.base > 0.3 * high || (cols && (line.base - base > high || col !== line.col))) {
        if (line) {
          if (over(line)) return endAt(line)
          before = line
        }
        line = { para, units: [], top, bottom, own, base, col }
      }
      line.units.push(u)
      line.top = Math.min(line.top, top)
      line.bottom = Math.max(line.bottom, bottom)
      line.own = Math.max(line.own, own)
    }
  }
  return line && over(line) ? endAt(line) : undefined
}

/** from the left of a column to that of the next one */
const columnStep = (block: Place, text: TextBody, scale: number) => (block.right - block.left + text.cols!.spc * scale) / text.cols!.n

/** the column `u` stands in, from the left */
const columnOf = (u: Place, block: Place, text: TextBody, scale: number) => Math.floor((u.left - block.left + 0.5) / columnStep(block, text, scale))

/** the sides of the column in which `u` stands */
const columnAt = (u: Place, block: Place, text: TextBody, scale: number): Sides => {
  const left = block.left + columnOf(u, block, text, scale) * columnStep(block, text, scale)
  return { left, right: left + columnStep(block, text, scale) - text.cols!.spc * scale }
}

let pen: CanvasRenderingContext2D | null | undefined
/** how wide a … is in the text of `el` (told without a change of the page, which would be laid out again for each shape) */
function dotsWidth(el: Element): number {
  const st = el.ownerDocument.defaultView!.getComputedStyle(el)
  const size = parseFloat(st.fontSize) || 16
  pen ??= el.ownerDocument.createElement('canvas').getContext('2d')
  if (!pen) return size
  pen.font = `${st.fontStyle} ${st.fontWeight} ${size}px ${st.fontFamily}`
  return pen.measureText('…').width + (parseFloat(st.letterSpacing) || 0)
}

/** the end of the text in `line`, after the last word that leaves room for a …; `sides`: where a line can go, if not as its paragraph says */
function dotted(el: HTMLElement, line: Line, text: TextBody, sides: Sides | undefined, scale: number): TextEnd {
  const p = text.paras[line.para]
  const drawn = el.children[line.para] as HTMLElement
  const last = line.units.filter((u) => u.text.trim()).at(-1) ?? line.units.at(-1)!
  const like = drawn.querySelector(`[data-r="${last.run}"], [data-c="${last.run}"]`)
  const seen = line.units.filter((u) => u.bottom > u.top)
  // (stacked letters: a … is as high as they are)
  const high = flowOf(text.vert)?.letters === 'upright' ? Math.max(0, ...seen.map((u) => u.right - u.left)) : 0
  const width = (high || dotsWidth(like && like.tagName !== 'BR' ? like : drawn) * scale) + 0.5 * scale
  const { left, right } = sides ?? placed(drawn.getBoundingClientRect(), flowOf(text.vert))
  const marR = (p.marR ?? 0) * scale
  const said = line.units.map((u) => u.text).join('')
  // (in a line with text of both directions what comes first is not what stands first: there it goes by how wide it is)
  const both = p.rtl || RTL.test(said)
  const room = p.rtl ? Math.max(...seen.map((u) => u.right)) - left - marR : right - marR - Math.min(...seen.map((u) => u.left))
  const ends = wordEnds(said).reverse()
  let n = text.wrap ? 0 : (ends.at(-1) ?? 0)
  if (text.wrap) {
    let [at, k, far, wide] = [0, 0, -Infinity, 0]
    for (const u of line.units) {
      at += u.text.length
      far = Math.max(far, u.right)
      wide += u.right - u.left
      for (; k < ends.length && ends[k] <= at; k++) if (both ? wide + width <= room : far + width <= right - marR) n = ends[k]
    }
  }
  let at = 0
  let end: TextEnd = { para: line.para, run: line.units[0].run, n: line.units[0].from, within: true }
  for (const u of line.units) {
    if (at >= n) break
    at += u.text.length
    end = { ...end, run: u.run, n: u.to }
  }
  return end
}
