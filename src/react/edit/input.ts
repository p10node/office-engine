/**
 * Controlled contentEditable: the DOM is only a view. Every mutation is taken from
 * `beforeinput` (cancelled) and applied to the model through a RichHost; IME
 * composition (Vietnamese Telex/VNI, CJK…) is committed on `compositionend`. It cannot be cancelled: the input method
 * writes into the DOM, and is kept to one paragraph element while it does (see `setAside`).
 */
import { flushSync } from 'react-dom'
import { collapsed, deleteRange, fieldUnits, firstText, insertText, linkOf, linkOver, lookAt, marksAt, nextBoundary, normalize, plen, prevBoundary, quiet, rlen, runAt, runsText, shiftPa, sliceRuns, staying, splitRuns, outOfField, outOfInstruction, outOfLink, standing, standsAt, textDiff, withMarks, type Pos, type RRun, type Sel } from './rich'
import { WayOut } from '../common/focus'
import { cmd, isApple, keyOf, repeatKey } from '../common/keys'
import { docOf, isShadow, getSel } from '../common/dom'

export interface RichPara {
  runs: RRun[]
}

export interface ReplaceOpts {
  label?: string
  /** rebuild paragraph DOM (after IME composition mutated it) */
  remount?: boolean
  /** how many characters at the start of the first paragraph and at the end of the last one the edit did not touch (below 0: not known) */
  keep?: [head: number, tail: number]
  /** how many of those at the end are between the edit and the caret (letters an input method left as they were) */
  after?: number
  /** how the new text looks is a guess: the paragraph is converted again (DOCX) */
  want?: boolean
  /** a step of its own for Undo, not one with typing before or after it (Replace) */
  apart?: boolean
  /** the link the new text is in, also when nothing of that is left beside it (see `linkFrom`); typed over, a link is gone with the last of its text */
  link?: string
}

/**
 * A note whose mark is text: its reference is at `at` and shows nothing, the mark is [at + 1, end). `live`: the places of
 * its letters that are not marked as deleted
 */
export interface NoteMark {
  at: number
  end: number
  live: number[]
}

export interface RichHost<P extends RichPara = RichPara> {
  para(pa: string): P | undefined
  /** inclusive list of paragraph addresses from a to b in one container, or null */
  span(a: string, b: string): string[] | null
  prev(pa: string): string | undefined
  next(pa: string): string | undefined
  cmp(a: string, b: string): number
  /**
   * replace contiguous paragraphs; `sel` is the selection afterwards. Returns the selection it left when that is
   * another one: what a tracked change deletes is still there.
   */
  replace(pas: string[], next: P[], sel: Sel, opts?: ReplaceOpts): Sel | void
  withRuns(p: P, runs: RRun[]): P
  /** the link that goes on over the start (-1) or the end (1) of this paragraph: a page break in it cuts it (DOCX) */
  linkPast?(pa: string, dir: 1 | -1): string | undefined
  split(p: P, left: RRun[], right: RRun[], atEnd: boolean): [P, P]
  /** what `p`, now at `pas`, has beside its text (bookmarks) goes with the text: cut at `o`, what is before that is in `first` now and what is after it in `last` */
  carryOver?(pas: string[], p: P, o: number, first: P, last: P): [P, P]
  join(a: P, b: P, runs: RRun[]): P
  /**
   * The paragraph `b` when the line before it, `a` at `pa`, goes: all of it is deleted and nothing of `b`, or it has
   * nothing in it. Undefined: they are joined like any two (none given: always)
   */
  without?(a: P, b: P, pa: string): P | undefined
  /** a paragraph that takes no place (hidden text): Backspace and Delete go past it, and it stays */
  unseen?(pa: string): boolean
  /** Delete at the end of a paragraph with no paragraph next to it (an empty one before a table); true when handled */
  deleteAtEnd?(pa: string, p: P): boolean
  /** Enter at offset 0 (above a table that begins the document); true when handled */
  enterAtStart?(pa: string, p: P): boolean
  /** Backspace at offset 0 (e.g. leave a list); true when handled */
  backspaceAtStart?(pa: string, p: P): boolean
  /** Tab inside a paragraph (e.g. indent list); true when handled. When not, Tab types a tab character */
  tab?(sel: Sel, shift: boolean): boolean
  /**
   * The input moved the caret itself (not the browser): an edit still to be drawn does not take it back. null: it holds
   * a select-all, which it draws again itself.
   */
  moved?(sel: Sel | null): void
  /** Enter in an empty paragraph (e.g. leave a list); true when handled */
  enterAtEmpty?(pa: string, p: P): boolean
  /** the box a task item begins with, not ticked: the item after it begins with one too (Markdown, where it is text); [] when it has none */
  taskBox?(p: P): RRun[]
  /** line breaks stay inside this paragraph (a code block): Enter and pasted lines make "\n", not paragraphs */
  keepsLines?(p: P): boolean
  /** content controls around paragraphs, see `control-edges.ts` */
  mayJoin?(a: string, b: string): boolean
  inPlainControl?(pa: string): boolean
  deleteApart?(list: string[], from: number, to: number): Pos | undefined
  /** Enter on the empty last line of such a paragraph: leave it for a new paragraph; true when handled */
  leaveLines?(pa: string, p: P): boolean
  /** the notes with a mark of their own in a paragraph: whoever edits has the reference and the mark for one (see `markWhole`) */
  noteMarks?(p: P): NoteMark[]
  /** ArrowRight / ArrowLeft with a caret that may have to leave a container (a table); true when handled */
  arrow?(sel: Sel, dir: 1 | -1): boolean
  /** ArrowDown / ArrowUp, likewise: a caret on the last or first line of a container may have to leave it */
  arrowLine?(sel: Sel, dir: 1 | -1): boolean
  /** copy / cut: puts the selection on the clipboard from the model; true when handled (the browser's own copy is skipped) */
  copy?(sel: Sel, data: DataTransfer, cut: boolean): boolean
  /** a selection is being dragged: what the browser's own copy of the page would not take along goes into `data` */
  drag?(sel: Sel, data: DataTransfer): void
  /**
   * A selection is moved (`copy`: copied) by a drop within the editor: what `pasteRich` puts there goes into `data`;
   * false: it cannot be moved. Without it the text is moved as the model has it.
   */
  carry?(sel: Sel, data: DataTransfer, copy: boolean): boolean
  /** whether `pa` is in what `sel` selects, where that is not what stands between its ends (cells of a table) */
  within?(sel: Sel, pa: string): boolean | undefined
  /** whether what `sel` selects can be taken out: what cannot is copied by a drag */
  removable?(sel: Sel): boolean
  /** where what stands behind `sel` in its last paragraph is once it is taken out, when that is not where `sel` begins (it begins in a cell) */
  joined?(sel: Sel): Pos
  /** where the paragraph `p` stands now, after an edit elsewhere */
  find?(p: P): string | undefined
  /** takes what was moved away out, as a cut does; without it, as a deletion does */
  remove?(sel: Sel): void
  /** whether what is deleted stays, marked as deleted */
  tracks?(): boolean
  /** what `fn` edits is one step to undo */
  together?(fn: () => void): void
  undo(): void
  /** forgets what `redo` would bring back next */
  dropRedo?(): void
  redo(): void
  /** F4 and Ctrl+Y: what was undone brought back, else the last command done again (see repeat.ts) */
  again?(): void
  /** `fn` takes out what is selected, by a key: a command that can be done again */
  deleting?(fn: () => void): void
  /**
   * The character at `o` of the paragraph at `pa` is an object that is drawn elsewhere and takes no room in the text (a
   * floating picture). No key of the text sees it: the arrows, Backspace and Delete act on what is beside it. It goes
   * only when it is selected itself, or with a range it is in.
   */
  floating?(p: P, o: number, pa: string): boolean
  toggle?(key: 'b' | 'i' | 'u'): void
  shortcut?(e: KeyboardEvent): boolean
  /** style for text typed into an empty paragraph */
  defaultRun?(p: P): Partial<RRun> | undefined
  /** paste with formatting / files; true when handled */
  pasteRich?(sel: Sel, data: DataTransfer): boolean
  /** caret style for the next typed text (set after formatting a collapsed selection) */
  pendingStyle?(): Partial<RRun> | undefined
  clearPending?(): void
  /** what the look of all text of a paragraph hangs on, besides what is set on the text: its style, the level of its list */
  styleKey?(p: P): string
  onSelection?(sel: Sel | null): void
  /** the whole document (select all); null when there is nothing to select */
  all?(): Sel | null
  /** the paragraph that takes text before (-1) or after (1) this one in the whole document, in a table or not */
  beyond?(pa: string, dir: 1 | -1): string | undefined
  /** moves the caret (or the selection) there and shows it; with it the caret is kept in the text (see `RichInput.keepIn`) */
  goTo?(sel: Sel): void
  /** all of the text is selected (see `RichInput.selectingAll`) */
  allSelected?(): boolean
  /** deletes a range that spans other blocks (tables): applies the change and returns the caret, or null when unsupported. `bare`: nothing is put in its place */
  deleteAcross?(s: Pos, e: Pos, bare?: boolean): Pos | null
  /**
   * Text was typed (not pasted) at `at`; `entered`: Enter was pressed there. What typing it finished (an address, a
   * quoted word) may be changed now, as a step of its own.
   */
  onTyped?(at: Pos, text: string, entered?: boolean): void
  /** an IME composition ended and its text was put in: what waited for the end of it can be applied */
  composed?(): void
}

/**
 * The edits a reader makes by a command: none is part of what an input method composes. What is composed is put in before
 * one of them (see `settle`). Not here, and left to the input method while it composes: insertCompositionText,
 * deleteCompositionText, deleteByComposition and insertFromComposition, and insertText, deleteContent,
 * deleteContentBackward and deleteContentForward, which some keyboards compose with. A format command is for the text
 * composed, and needs no end of it.
 */
const COMMAND_INPUT = new Set(['insertFromPaste', 'insertFromPasteAsQuotation', 'insertFromDrop', 'insertFromYank', 'insertReplacementText', 'insertParagraph', 'insertLineBreak', 'insertTranspose', 'deleteByCut', 'deleteByDrag', 'deleteWordBackward', 'deleteWordForward', 'deleteSoftLineBackward', 'deleteSoftLineForward', 'deleteHardLineBackward', 'deleteHardLineForward', 'deleteEntireSoftLine', 'historyUndo', 'historyRedo'])
/** the browser's own commands for a format */
const FORMAT_INPUT: Record<string, 'b' | 'i' | 'u'> = { formatBold: 'b', formatItalic: 'i', formatUnderline: 'u' }
const NAV = new Set(['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'])
/** keys that only hold or switch a modifier */
const MODIFIER_KEYS = new Set(['Shift', 'Control', 'Alt', 'Meta', 'AltGraph', 'CapsLock', 'NumLock', 'ScrollLock', 'Fn', 'FnLock', 'Hyper', 'Super', 'Symbol', 'SymbolLock', 'OS'])

export function ordered(host: RichHost, s: Sel): [Pos, Pos] {
  const c = host.cmp(s.a.pa, s.f.pa)
  if (c < 0 || (c === 0 && s.a.o <= s.f.o)) return [s.a, s.f]
  return [s.f, s.a]
}

/** `sel` goes over the end of a paragraph, or takes in all of one: Tab indents what it is in, as in Word (a tab character would take its place) */
export function holdsParas(host: RichHost, sel: Sel): boolean {
  const [s, e] = ordered(host, sel)
  if (s.pa !== e.pa) return true
  const p = host.para(s.pa)
  return !!p && !collapsed(sel) && !s.o && e.o >= plen(p.runs)
}

const caret = (p: Pos): Sel => ({ a: p, f: p })

/**
 * Where a caret at (node, offset) stands: at the side of the character after it where a line begins (the left, in
 * right-to-left text the right, as in `onLine`), else at the far side of the one before. (The box of a collapsed range is
 * none, or that of the whole element, at some of the places a caret is put.)
 */
function caretBox(node: Node, offset: number): { left: number; top: number; bottom: number } {
  const rtl = getComputedStyle(node.nodeType === 1 ? (node as Element) : node.parentElement!).direction === 'rtl'
  // (before or after an object: by the object's box)
  if (node.nodeType === 1) {
    for (const [at, after] of [[node.childNodes[offset], false], [node.childNodes[offset - 1], true]] as const) {
      const obj = at?.nodeType === 1 && ((at as Element).matches('[data-obj]') ? (at as Element) : (at as Element).querySelector('[data-obj]'))
      const box = obj && boxOf(obj)
      if (box) return { left: after !== rtl ? box.right : box.left, top: box.top, bottom: box.bottom }
    }
  }
  let text = node.nodeType === 3 ? (node as Text) : null
  if (!text) {
    let at = node.childNodes[offset] ?? node
    // (a float is drawn elsewhere: its text is not where the caret beside it stands)
    while (at.nodeType === 1 && (at as Element).matches('.de-float, .de-float-of') && at.previousSibling) at = at.previousSibling
    text = at.nodeType === 3 ? (at as Text) : (document.createTreeWalker(at, NodeFilter.SHOW_TEXT).nextNode() as Text | null)
    offset = 0
  } else if (offset && offset === text.length && text.data[offset - 1] === '\n') {
    // (behind a line break, where its text ends: at the start of the line after it, in the text that follows)
    const after = document.createTreeWalker(paraOf(text) ?? text, NodeFilter.SHOW_TEXT, (n) => (n.parentElement!.closest('.de-float, .de-float-of') ? NodeFilter.FILTER_SKIP : NodeFilter.FILTER_ACCEPT))
    after.currentNode = text
    const next = after.nextNode() as Text | null
    if (next) [text, offset] = [next, 0]
  }
  if (text?.length) {
    const range = document.createRange()
    const i = Math.min(offset, text.length - 1)
    range.setStart(text, i)
    range.setEnd(text, i + 1)
    const box = range.getBoundingClientRect()
    if (box.height) return { left: (offset > i) !== rtl ? box.right : box.left, top: box.top, bottom: box.bottom }
  }
  return (node.nodeType === 1 ? (node as Element) : node.parentElement!).getBoundingClientRect()
}

/**
 * What `el` and all in it take in the line, or null. An inline element's own box is that of its font, not of a picture
 * in it; what floats or is placed by itself is in no line.
 */
function boxOf(el: Element): { left: number; right: number; top: number; bottom: number } | null {
  const css = getComputedStyle(el)
  if (css.position === 'absolute' || css.position === 'fixed' || css.cssFloat !== 'none') return null
  const own = el.getBoundingClientRect()
  let box = own.width || own.height ? { left: own.left, right: own.right, top: own.top, bottom: own.bottom } : null
  for (const child of el.children) {
    const inner = boxOf(child)
    if (inner) box = box ? { left: Math.min(box.left, inner.left), right: Math.max(box.right, inner.right), top: Math.min(box.top, inner.top), bottom: Math.max(box.bottom, inner.bottom) } : inner
  }
  return box
}

/**
 * The place nearest to `x` on the first (or last) line of the rendered paragraph `p`, with the top and foot of that
 * line. A place is beside a character, or before or after an object (a picture, a formula, a field drawn as one, a text
 * box): an object is not gone into. A paragraph with neither has the one place at its start.
 */
function onLine(p: HTMLElement, first: boolean, x: number): { node: Node; offset: number; top: number; bottom: number } {
  const range = document.createRange()
  const rtl = getComputedStyle(p).direction === 'rtl'
  const found: { node: Node; offset: number; top: number; bottom: number; x: number }[] = []
  const characters = (n: Text) => {
    for (let i = 0; i < n.length; i++) {
      range.setStart(n, i)
      range.setEnd(n, i + 1)
      const box = range.getBoundingClientRect()
      if (!box.height) continue
      const at = { node: n, top: box.top, bottom: box.bottom }
      found.push({ ...at, offset: i, x: rtl ? box.right : box.left })
      // (after a break, a space or the filler of an empty line is the next place, or none)
      if (n.data[i] !== '\n' && n.data[i] !== ' ' && n.data[i] !== '\u200b') found.push({ ...at, offset: i + 1, x: rtl ? box.left : box.right })
    }
  }
  const walk = (el: Element) => {
    el.childNodes.forEach((n, i) => {
      if (n.nodeType === 3) return characters(n as Text)
      if (n.nodeType !== 1 || (n as Element).classList.contains('de-marker')) return
      if (!(n as Element).hasAttribute('data-obj')) return walk(n as Element)
      const box = boxOf(n as Element)
      if (!box) return
      const at = { node: el, top: box.top, bottom: box.bottom }
      found.push({ ...at, offset: i, x: rtl ? box.right : box.left }, { ...at, offset: i + 1, x: rtl ? box.left : box.right })
    })
  }
  walk(p)
  if (!found.length) {
    const [node, offset] = domIn(p, partOf(p)[0])
    const box = p.getBoundingClientRect()
    return { node, offset, top: box.top, bottom: box.bottom }
  }
  // the line of the place that ends highest (starts lowest), and what stands beside it: by half its height, as the
  // boxes of the letters of lines set close reach into each other
  const edge = found.reduce((a, b) => ((first ? b.bottom < a.bottom : b.top > a.top) ? b : a))
  const half = (edge.bottom - edge.top) / 2
  const line = found.filter((c) => (first ? c.top < edge.bottom - half : c.bottom > edge.top + half))
  const best = line.reduce((a, b) => (Math.abs(b.x - x) < Math.abs(a.x - x) ? b : a))
  return { node: best.node, offset: best.offset, top: Math.min(...line.map((c) => c.top)), bottom: Math.max(...line.map((c) => c.bottom)) }
}
/** the paragraph element a DOM node is in */
const paraOf = (n: Node | null | undefined) => (n && (n.nodeType === 1 ? (n as Element) : n.parentElement))?.closest<HTMLElement>('[data-pa]') ?? null

/** what `el` and everything in it hold now; the call returned puts that back, with the same nodes */
function keepDom(el: Node): () => void {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT)
  const kept: [Node, string | null, Node[]][] = []
  for (let n: Node | null = el; n; n = walker.nextNode()) kept.push([n, n.nodeValue, Array.from(n.childNodes)])
  return () => {
    for (const [n, text, children] of kept) {
      if (text !== null && n.nodeValue !== text) n.nodeValue = text
      if (n.childNodes.length !== children.length || children.some((c, i) => n.childNodes[i] !== c)) (n as Element).replaceChildren(...children)
    }
  }
}
/** `at` is in `s`, or at one of its ends, all in one paragraph */
const holds = (s: Sel, at: Pos) => s.a.pa === at.pa && s.f.pa === at.pa && Math.min(s.a.o, s.f.o) <= at.o && at.o <= Math.max(s.a.o, s.f.o)
const sameSel = (a: Sel, b: Sel) => a.a.pa === b.a.pa && a.a.o === b.a.o && a.f.pa === b.f.pa && a.f.o === b.f.o

// ---------------------------------------------------------------- model operations

interface Plan<P extends RichPara> {
  pas: string[]
  paras: P[]
  at: Pos
  /** the deletion is already applied (block-level, see RichHost.deleteAcross) */
  applied?: boolean
  /** see `ReplaceOpts.keep` */
  keep?: [head: number, tail: number]
  /** the paragraph is the one after what was deleted, as it was (see `RichHost.without`) */
  whole?: boolean
}

/** a place between a note's reference and its mark is the one before both: what is put in there would be read as the mark */
const beforeMark = <P extends RichPara>(host: RichHost<P>, p: P, o: number) => (host.noteMarks?.(p).some((m) => m.at + 1 === o) ? o - 1 : o)

/**
 * The range to delete, such that a note's reference goes with the last of its mark, and not without it (it is not seen).
 * What is left of a mark is what is not marked as deleted already.
 */
export function markWhole<P extends RichPara>(host: RichHost<P>, p: P, from: number, to: number): [number, number] {
  if (from === to) return [from, to]
  let [a, b] = [from, to]
  for (const m of host.noteMarks?.(p) ?? []) {
    if (b <= m.at || a >= m.end) continue
    // (a key at the reference: the letter after it is meant)
    if (a === m.at && b === a + 1) b = Math.min(m.end, nextBoundary(runsText(p.runs), b))
    if (!m.live.some((o) => o < a || o >= b)) a = Math.min(a, m.at)
    else if (b === m.at + 1) b = m.at
    else if (a === m.at) a++
  }
  return [a, b]
}

/** Removes the selected content (in memory); null when the selection spans containers. `bare`: nothing is put in its place */
function planDelete<P extends RichPara>(host: RichHost<P>, sel: Sel, bare = false): Plan<P> | null {
  const [s, e] = ordered(host, sel)
  if (s.pa === e.pa) {
    const p = host.para(s.pa)
    if (!p) return null
    const [a, b] = markWhole(host, p, s.o, e.o)
    return { pas: [s.pa], paras: [host.withRuns(p, deleteRange(p.runs, a, b))], at: { pa: s.pa, o: a }, keep: [a, plen(p.runs) - b] }
  }
  const list = host.span(s.pa, e.pa)
  if (!list) {
    const at = host.deleteAcross?.(s, e, bare)
    const p = at && host.para(at.pa)
    return at && p ? { pas: [at.pa], paras: [p], at, applied: true } : null
  }
  const first = host.para(list[0])!
  const last = host.para(list[list.length - 1])!
  const [o] = markWhole(host, first, s.o, plen(first.runs))
  const [, end] = markWhole(host, last, 0, e.o)
  const apart = host.deleteApart?.(list, o, end)
  if (apart) return { pas: [apart.pa], paras: [host.para(apart.pa)!], at: apart, applied: true }
  // (what the range takes is looked at as one: a field may begin in one of the paragraphs and end in another)
  const all = list.flatMap((pa) => host.para(pa)?.runs ?? [])
  const stays = staying(all, o, plen(all) - plen(last.runs) + end)
  const runs = normalize([...splitRuns(first.runs, o)[0], ...stays, ...splitRuns(last.runs, end)[1]])
  const next = bare && !o && !end && !stays.length ? host.without?.(first, last, s.pa) : undefined
  return { pas: list, paras: [next ?? host.join(first, last, runs)], at: { pa: s.pa, o }, keep: [o, plen(last.runs) - end], whole: !!next }
}

/** `over`: something is put in its place, as typing over it does */
export function opDelete(host: RichHost, sel: Sel, opts?: ReplaceOpts, over = false) {
  const within = linkIn(host, sel)
  const held = heldIn(host, sel)
  const gone = goneFrom(host, sel)
  const plan = planDelete(host, sel, !over)
  if (!plan || plan.applied) return
  const now = host.replace(plan.pas, plan.paras, caret(plan.at), { keep: plan.keep, ...opts })
  const at = now ? now.f : plan.at
  // (the caret is in the paragraph after what was deleted, of which nothing was: what is typed is like the text there)
  if (plan.whole) mend(host, at, undefined)
  else mend(host, at, within, held ?? null, gone)
}

/**
 * Where an end of a link was deleted, or typed over, and the caret still is: what is typed there puts that end right (a
 * letter of it corrected) and is part of the link, unlike what is typed beside a link the caret was put next to. `held`:
 * where the first character deleted there stood: what is typed in its place stands there too (a content control emptied
 * and filled again).
 */
const mending = new WeakMap<RichHost, { id: string; o: number; link?: string; held?: unknown }>()

/**
 * Where text was deleted, and the caret still is: the run its first character was in. What is typed there goes on in that
 * look, though none of the text that had it is left (the first letter of a bold word corrected), as in Word. `style`:
 * what the paragraph was then (`RichHost.styleKey`). With another style, given here or by someone else, the look is not
 * that of its text any more.
 */
const goingOn = new WeakMap<RichHost, { id: string; o: number; style: string | undefined; run: RRun }>()

const styleAt = (host: RichHost, pa: string) => {
  const p = host.para(pa)
  return p && host.styleKey?.(p)
}

/**
 * The paragraph a line begins in when `pos` is at its start; undefined when text is before it. (What is marked as deleted
 * is not there: struck text at the start, and paragraphs before it with their marks.)
 */
function lineStart(host: RichHost, { pa, o }: Pos): string | undefined {
  const deleted = (tc: object | undefined) => (tc as { k?: string } | undefined)?.k === 'del'
  while (sliceRuns(host.para(pa)?.runs ?? [], 0, o).every((r) => deleted(r.tc))) {
    const prev = host.prev(pa)
    const p = prev === undefined ? undefined : (host.para(prev) as (RichPara & { end?: object }) | undefined)
    if (!deleted(p?.end)) return pa
    pa = prev!
    o = plen(p!.runs)
  }
  return undefined
}

/**
 * What text typed or pasted over `sel` takes the place of. A triple click, or Shift+↓ from the start of a paragraph, ends
 * the selection at the start of a later one, of which nothing is selected: that one (`next`) stays a paragraph of its
 * own. (Not with all of the text selected, where an empty last paragraph goes too; and a deletion takes the paragraph's
 * end along.)
 */
export function typedOver(host: RichHost, sel: Sel): { sel: Sel; next?: string } {
  const [s, e] = ordered(host, sel)
  if (s.pa === e.pa || host.allSelected?.() || lineStart(host, s) === undefined || !host.span(s.pa, e.pa)) return { sel }
  const next = lineStart(host, e)
  const last = next === undefined || host.cmp(next, s.pa) <= 0 ? undefined : host.prev(next)
  return last === undefined ? { sel } : { sel: { a: s, f: { pa: last, o: plen(host.para(last)!.runs) } }, next }
}

/** the first text of [a, b) of `p` that says a look (see `firstText`): the mark of a note says its own, not that of text */
const saysLook = (host: RichHost, p: RichPara | undefined, a: number, b: number): RRun | undefined => (p ? firstText(p.runs, a, b, host.noteMarks?.(p)) : undefined)

/** the look of the text at [a, b) of `p` that is about to be deleted; undefined: no text, or a link's (what is typed where one was is not in it) */
function lookGone(host: RichHost, p: RichPara | undefined, a: number, b: number): RRun | undefined {
  const run = saysLook(host, p, a, b)
  if (!run || linkOf(run) !== undefined) return undefined
  const { tc: _tc, cm: _cm, ...look } = run
  return { ...look, text: '' }
}

/** the same for the selection `sel` */
function goneFrom(host: RichHost, sel: Sel): RRun | undefined {
  const [s, e] = ordered(host, sel)
  const p = host.para(s.pa)
  return lookGone(host, p, s.o, e.pa === s.pa ? e.o : plen(p?.runs ?? []))
}

/**
 * The look of what is put over the selection `sel`, one rule for typing, a paste and Replace: that of the first character
 * it replaces, as in Word. Not looked at: what is no text (a picture, a field, a note's reference, a symbol), a note's
 * own mark, text marked as deleted and a content control's prompt. Of a link that goes on beside what is replaced the
 * new text is a part; of one replaced whole it has the look without the link's. Undefined: a caret, or nothing replaced
 * says a look (it is then that at the caret). `within`: the link the new text is in
 */
export function lookOver(host: RichHost, sel: Sel, within = linkIn(host, sel)): RRun | undefined {
  if (collapsed(sel)) return undefined
  const [s, e] = ordered(host, sel)
  const p = host.para(s.pa)
  const runs = p?.runs ?? []
  // (over several paragraphs: of the first one. From its very end what is replaced first is its mark: the look at the caret)
  const b = e.pa === s.pa ? e.o : plen(runs)
  const first = saysLook(host, p, s.o, b)
  if (!first) {
    // (a prompt replaced: not its look, nor that of what is left of it beside the new text)
    if (!sliceRuns(runs, s.o, b).some((r) => r.ph)) {
      // (no text in what stays of that paragraph either: its own look, not that of the text of another one that comes to
      // stand beside the new one, which may be in a content control)
      const alone = e.pa !== s.pa && !splitRuns(runs, s.o)[0].some((r) => r.t === 'text')
      return p && alone ? plainRun(host, p) : undefined
    }
    const answered = runs.filter((r) => !r.ph)
    const near = lookAt(answered, plen(splitRuns(runs, s.o)[0].filter((r) => !r.ph)))
    return near && { ...near, tc: undefined, cm: undefined }
  }
  const { tc: _tc, cm: _cm, fld, fn, ...look } = first
  // (of a field's result only where that goes on before it: put at its start, the new text is no part of it)
  const before = splitRuns(runs, s.o)[0].at(-1)
  const result = fld && before?.fld === fld && before.fn === fn ? { fld, fn } : {}
  const link = linkOf(first)
  const own = link === undefined || link === within ? look : outOfLink<RRun>(look, runs.find((x) => x.t === 'text' && linkOf(x) === undefined))
  return { ...own, ...result }
}

/** the look the caret at `sel` keeps from what was deleted there (see `goingOn`) */
function lookKept(host: RichHost, sel: Sel): RRun | undefined {
  const g = goingOn.get(host)
  return g && collapsed(sel) && g.o === sel.a.o && g.id === idAt(host, sel.a.pa) && g.style === styleAt(host, sel.a.pa) ? g.run : undefined
}

/**
 * What names the paragraph at `pa`: in a document its id, as someone else's paragraph put in above gives it another
 * address (the parts a page break cuts it into share the id: which of them it is, too).
 */
function idAt(host: RichHost, pa: string): string {
  const pidOf = (at: string | undefined) => (at === undefined ? undefined : (host.para(at) as { pid?: number } | undefined)?.pid)
  const pid = pidOf(pa)
  if (pid === undefined) return pa
  let part = 0
  for (let at = host.prev(pa); pidOf(at) === pid; at = host.prev(at!)) part++
  return `#${pid}/${part}`
}

/** the link `text` put at `sel` goes on in though it is at an edge: one being put right (see `mending`), one that goes on past a page break */
function linkIn(host: RichHost, sel: Sel, text = ''): string | undefined {
  const [s, e] = ordered(host, sel)
  const runs = host.para(s.pa)?.runs ?? []
  if (!collapsed(sel)) return linkOver(runs, s.o, e.pa === s.pa ? e.o : undefined)
  const m = mending.get(host)
  // (a word put right: with a space the text goes on beside the link)
  if (m?.link !== undefined && m.o === s.o && m.id === idAt(host, s.pa) && !/^\s/.test(text)) return m.link
  const [l, r] = splitRuns(runs, s.o)
  const past = !r.length ? host.linkPast?.(s.pa, 1) : !l.length ? host.linkPast?.(s.pa, -1) : undefined
  return past !== undefined && linkOf(l[l.length - 1] ?? r[0]) === past ? past : undefined
}

/** the link the selection begins in: what puts its text right (Replace, a spelling chosen) only changes the text, also all of it */
export function linkFrom(host: RichHost, sel: Sel): string | undefined {
  if (collapsed(sel)) return undefined
  const [s] = ordered(host, sel)
  return linkOf(splitRuns(host.para(s.pa)?.runs ?? [], s.o)[1][0])
}

/** the run whose look text typed with the caret at `at` takes: what the toolbar shows there */
export function lookTyped(host: RichHost, at: Pos): RRun | undefined {
  const sel = caret(at)
  return lookKept(host, sel) ?? lookAt(host.para(at.pa)?.runs ?? [], at.o, linkIn(host, sel))
}

/** what is being put right at `at`, if the caret has not left it */
function mendingAt(host: RichHost, at: Pos) {
  const m = mending.get(host)
  return m && m.o === at.o && m.id === idAt(host, at.pa) ? m : undefined
}

/** where text put in place of `sel` stands (see `standing`): where what it replaces did */
function heldIn(host: RichHost, sel: Sel): unknown {
  if (collapsed(sel)) return mendingAt(host, sel.a)?.held ?? undefined
  const [s] = ordered(host, sel)
  return standsAt(splitRuns(host.para(s.pa)?.runs ?? [], s.o)[1][0])
}

/** where the character at `o` of `runs` stands */
const standsFrom = (runs: RRun[], o: number) => standsAt(splitRuns(runs, o)[1][0])

/**
 * An edit left the caret at `at`: in `link`, an end of it to be put right, and with the look `gone` of what it deleted
 * there. `held`: where that stood (`null`: nowhere in particular); undefined: nothing was deleted
 */
function mend(host: RichHost, at: Pos, link: string | undefined, held?: unknown, gone?: RRun) {
  const id = link === undefined && held === undefined && !gone ? '' : idAt(host, at.pa)
  if (link === undefined && held === undefined) mending.delete(host)
  else mending.set(host, { id, o: at.o, link, held })
  // (in a link that goes on, its look does)
  if (link !== undefined || !gone) goingOn.delete(host)
  else goingOn.set(host, { id, o: at.o, style: styleAt(host, at.pa), run: gone })
}

/** the caret is at `sel`: moved away from an end of a link being put right, or from where text was deleted, that is over */
function caretAt(host: RichHost, sel: Sel | null) {
  if (sel && goingOn.has(host) && !lookKept(host, sel)) goingOn.delete(host)
  const m = mending.get(host)
  if (m && sel && (sel.a.o !== m.o || idAt(host, sel.a.pa) !== m.id)) mending.delete(host)
}

/** what text takes the look of in a paragraph without any: not the link the last one there was in */
const plainRun = (host: RichHost, p: RichPara): RRun | undefined => {
  const r = host.defaultRun?.(p) as RRun | undefined
  return r && outOfLink(r)
}

/** `exact`: it goes where `sel` says, among the letters it is one of (see `newIn`) */
export function planAt(host: RichHost, sel: Sel, split = false, exact = false): Plan<RichPara> | null {
  if (!collapsed(sel)) {
    const plan = planDelete(host, sel)
    if (plan) plan.at = { pa: plan.at.pa, o: outOfInstruction(plan.paras[0].runs, plan.at.o, split) }
    return plan
  }
  const p = host.para(sel.a.pa)
  if (!p) return null
  if (exact) return { pas: [sel.a.pa], paras: [p], at: sel.a }
  let o = beforeMark(host, p, sel.a.o)
  // (where text was just deleted it is put back as it stood: a letter of a field's result corrected stays in it)
  if (!mendingAt(host, sel.a)) o = outOfField(p.runs, o)
  o = outOfInstruction(p.runs, o, split)
  return { pas: [sel.a.pa], paras: [p], at: { pa: sel.a.pa, o } }
}

/** the run whose look text put at `sel` has where it does not say its own (see `opInsertRuns`): that of what it replaces, or of the text beside it */
export function lookBeside(host: RichHost, sel: Sel): RRun | undefined {
  const within = linkIn(host, sel)
  const [s] = ordered(host, sel)
  const p = host.para(s.pa)
  if (!p) return undefined
  const near = lookKept(host, sel) ?? lookOver(host, sel, within) ?? lookAt(p.runs, s.o, within) ?? plainRun(host, p)
  // (its look, not its tracked change, nor that of a link: what is pasted is no part of it)
  const look = near && outOfLink<RRun>(near, p.runs.find((x) => x.t === 'text' && linkOf(x) === undefined))
  return look?.tc ? (({ tc: _tc, ...rest }) => rest as RRun)(look) : look
}

/**
 * Inserts runs at the selection; `lines[i]` (i > 0) start new paragraphs.
 * `props[i]` can adjust the paragraph created for line i (e.g. heading style from pasted HTML). One line alone is a
 * paragraph where it goes into an empty one, elsewhere it is text of the paragraph it goes into.
 */
export function opInsertRuns(
  host: RichHost,
  sel: Sel,
  lines: RRun[][],
  // (`dress`: what becomes of a pasted run, given the run that typed text would be like)
  opts: ReplaceOpts & { lone?: boolean; dress?: (run: RRun, typed: RRun | undefined) => RRun } = {},
  props?: ((p: RichPara) => RichPara)[],
) {
  // (over several paragraphs the text may go out in a step of its own, see `RichHost.deleteApart`: one Undo for both)
  if (sel.a.pa === sel.f.pa || !host.together) return opInsertRunsHere(host, sel, lines, opts, props)
  host.together(() => opInsertRunsHere(host, sel, lines, opts, props))
}

function opInsertRunsHere(
  host: RichHost,
  sel: Sel,
  lines: RRun[][],
  // (`dress`: what becomes of a pasted run, given the run that typed text would be like)
  opts: ReplaceOpts & { lone?: boolean; dress?: (run: RRun, typed: RRun | undefined) => RRun } = {},
  props?: ((p: RichPara) => RichPara)[],
) {
  const over = typedOver(host, sel)
  sel = over.sel
  // (what is pasted ends with a line break: the paragraph after it is there already, and the caret goes to it)
  const next = lines.length > 1 && !plen(lines[lines.length - 1]) && !props?.[lines.length - 1] ? over.next : undefined
  const after = next === undefined ? undefined : host.para(next)
  if (after) lines = lines.slice(0, -1)
  const within = opts.link ?? linkIn(host, sel)
  const held = heldIn(host, sel)
  const kept = lookKept(host, sel) ?? lookOver(host, sel, within)
  const plan = planAt(host, sel, lines.length > 1 || !!after)
  if (!plan) return
  const p = plan.paras[0]
  const o = plan.at.o
  const [left, right] = splitRuns(p.runs, o)
  const near = kept ?? lookAt(p.runs, o, within) ?? plainRun(host, p)
  // the look of the neighbouring run, not its tracked change
  const fallback = near?.tc ? (({ tc: _tc, ...rest }) => rest as RRun)(near) : near
  // pasted runs join the comment threads covering both sides of the paste, nothing else
  const cm = marksAt(p.runs, o)
  const worn = (r: RRun) => (opts.dress ? opts.dress(r, fallback) : r.t === 'text' && !r.s && fallback ? { ...fallback, ...r, s: fallback.s, src: fallback.src } : r)
  const fill = (runs: RRun[]) => runs.map((r) => standing(withMarks(worn(r), cm), held))
  if (lines.length === 1 && !after) {
    const ins = fill(lines[0])
    const runs = normalize([...left, ...ins, ...right])
    // (`lone`: the line is a paragraph of its own, and `props[0]` is for it too, as for an empty one)
    const now = host.withRuns(p, runs)
    host.replace(plan.pas, [props?.[0] && (opts.lone || !plen(p.runs)) ? props[0](now) : now], caret({ pa: plan.at.pa, o: o + plen(ins) }), { label: 'paste', ...opts, keep: [o, plen(right)] })
    return
  }
  const out: RichPara[] = []
  let cur = host.withRuns(p, normalize([...left, ...fill(lines[0])]))
  if (props?.[0]) cur = props[0](cur)
  for (let i = 1; i < lines.length; i++) {
    const isLast = i === lines.length - 1
    const body = fill(lines[i])
    const [a, b0] = host.split(cur, cur.runs, normalize([...body, ...(isLast ? right : [])]), !isLast)
    out.push(a)
    cur = props?.[i] ? props[i](b0) : b0
  }
  out.push(cur)
  if (host.carryOver) [out[0], out[out.length - 1]] = host.carryOver(plan.pas, p, o, out[0], cur)
  // (of the last paragraph nothing changed, nor of the line break before it)
  if (after) out.push(after)
  host.replace(after ? [...plan.pas, next!] : plan.pas, out, caret({ pa: shiftPa(plan.at.pa, out.length - 1), o: after ? 0 : plen(fill(lines[lines.length - 1])) }), { label: 'paste', ...opts, keep: [o, after ? plen(after.runs) + 1 : plen(right)] })
}

/**
 * Letters an input method took back at the caret and wrote anew (a word gone on with), and what of that is new. `over`: how
 * many of the new ones stand for one that was there, and keep its look (`look`); `after`: how far behind them the caret is.
 * `within`, `held`: the link and the content control these letters are in, which the new ones are in too.
 */
interface Rewritten {
  over: number
  after: number
  look?: RRun
  within?: string
  held?: unknown
}

/**
 * What is new in `text`, which an input method wrote in place of the letters in `sel`: the rest of them is not touched.
 * Null: something else than letters is to go with them (a field, a note's mark, a picture, a line break).
 */
function newIn(host: RichHost, sel: Sel, text: string): { sel: Sel; text: string; again: Rewritten } | null {
  const [s, e] = ordered(host, sel)
  const p = host.para(s.pa)
  if (s.pa !== e.pa || !p || /[\r\n\v]/.test(text)) return null
  // (what shows nothing, a field's mark or a bookmark, is not looked at here)
  const letters: { c: string; o: number; run: RRun; struck: boolean }[] = []
  let pos = 0
  for (const run of p.runs) {
    const from = pos
    pos += rlen(run)
    if (pos <= s.o || from >= e.o) continue
    if (run.t === 'text') for (let o = Math.max(from, s.o); o < Math.min(pos, e.o); o++) letters.push({ c: run.text![o - from], o, run, struck: (run.tc as { k?: string } | undefined)?.k === 'del' })
    else if (!quiet(run)) return null
  }
  if (!letters.length) return null
  const was = letters.map((l) => l.c).join('')
  if (was.includes('\n')) return null
  // (text marked as deleted is no longer there: a letter equal to one of it is new)
  const struck = letters.some((l) => l.struck)
  const d = struck ? { at: 0, del: was.length, ins: text.length } : textDiff(was, text) ?? { at: was.length, del: 0, ins: 0 }
  const gone = letters.slice(d.at, d.at + d.del)
  const end = letters[letters.length - 1].o + 1
  const a = gone[0]?.o ?? (d.at ? letters[d.at - 1].o + 1 : letters[0].o)
  const b = gone.length ? gone[gone.length - 1].o + 1 : a
  const marks = fieldUnits(p.runs)
  for (let o = a; o < b; o++) if (marks.has(o)) return null
  if (host.noteMarks?.(p).some((m) => m.at < end && m.end > letters[0].o)) return null
  const live = gone.filter((l) => !l.struck)
  const { run: near } = live[0] ?? gone[0] ?? letters[Math.max(0, d.at - 1)]
  const { tc: _tc, cm: _cm, ...look } = near
  const at = (o: number): Pos => ({ pa: s.pa, o })
  return {
    sel: { a: at(a), f: at(b) },
    text: text.slice(d.at, d.at + d.ins),
    again: { over: Math.min(live.length, d.ins), after: end - b, look: { ...look, text: '' }, within: linkOf(near), held: standsAt(near) },
  }
}

/** `again`: the text is written in place of letters taken back (see `newIn`) */
export function opInsert(host: RichHost, sel: Sel, text: string, opts?: ReplaceOpts, again?: Rewritten) {
  // (over several paragraphs the text may go out in a step of its own, see `RichHost.deleteApart`: one Undo for both)
  if (sel.a.pa === sel.f.pa || !host.together) return opInsertHere(host, sel, text, opts, again)
  host.together(() => opInsertHere(host, sel, text, opts, again))
}

function opInsertHere(host: RichHost, sel: Sel, text: string, opts?: ReplaceOpts, again?: Rewritten) {
  const chosen = sel
  if (text) sel = typedOver(host, sel).sel
  const within = again ? again.within : opts?.link ?? linkIn(host, sel, text)
  const held = again ? again.held : heldIn(host, sel)
  // (of letters an input method wrote again, the look is theirs: see `newIn`)
  const kept = lookKept(host, sel) ?? (again || !text ? undefined : lookOver(host, sel, within))
  const gone = text ? undefined : (lookKept(host, sel) ?? goneFrom(host, sel))
  const plan = planAt(host, sel, false, !!again)
  if (!plan) return
  const style = host.pendingStyle?.()
  // (a composition given up, or no letter more than were there: what was chosen is still for what is typed next)
  if (text.length > (again?.over ?? 0)) host.clearPending?.()
  const p = plan.paras[0]
  const o = plan.at.o
  // (a vertical tab is a line break within its paragraph: PowerPoint and Word write Shift+Enter so in plain text)
  const lines = text.replace(/\r\n?/g, '\n').split('\n').map((l) => l.replace(/\v/g, '\n'))
  if (lines.length === 1 || opts?.label === 'linebreak' || host.keepsLines?.(p)) {
    // (a code block keeps pasted lines as its own)
    const t = lines.join('\n')
    // (what was chosen at the caret is not for letters that were there)
    const old = style && again ? again.over : 0
    const before = insertText(p.runs, o, t.slice(0, old), undefined, plainRun(host, p), within, again?.look, held)
    const runs = insertText(before, o + old, t.slice(old), style, plainRun(host, p), within, kept ?? (old ? undefined : again?.look), held)
    // (typed out of a link: how it looks without that is the document's to say)
    const look = linkOf(kept ?? lookAt(p.runs, o, within))
    // (or a link replaced whole: how its text looks outside it is a guess too)
    const want = linkOf(runAt(p.runs, o) ?? (host.defaultRun?.(p) as RRun | undefined)) !== look || (kept?.d as { link?: unknown } | undefined)?.link === null
    const after = again?.after ?? 0
    const at = { pa: plan.at.pa, o: o + t.length + after }
    const now = host.replace(plan.pas, [host.withRuns(p, runs)], caret(at), { label: 'type', ...(want ? { want } : {}), ...opts, keep: [o, plen(p.runs) - o], ...(after ? { after } : {}) })
    // (nothing put in: what was there is still being put right)
    mend(host, now ? now.f : at, look === within && !/\s/.test(text) ? within : undefined, t ? undefined : (held ?? null), gone)
    return
  }
  const base = (style || (plan.applied && kept) ? { ...(kept ?? lookAt(p.runs, o, within) ?? plainRun(host, p) ?? {}), ...style } : undefined) as RRun | undefined
  // (the look of the text beside it, not its tracked change: put in among deleted text it is none)
  if (!style?.tc) delete base?.tc
  // (what a selection over a table held is out already: asked for again, it would be other text)
  opInsertRuns(host, plan.applied ? caret(plan.at) : chosen, lines.map((l) => (l ? [{ ...(base ?? {}), t: 'text', text: l } as RRun] : [])), opts)
}

export function opEnter(host: RichHost, sel: Sel) {
  // (over several paragraphs the text may go out in a step of its own, see `RichHost.deleteApart`: one Undo for both)
  if (sel.a.pa === sel.f.pa || !host.together) return opEnterHere(host, sel)
  host.together(() => opEnterHere(host, sel))
}

function opEnterHere(host: RichHost, sel: Sel) {
  const at = host.para(sel.a.pa)
  if (host.inPlainControl?.(sel.a.pa)) return opInsert(host, sel, '\n', { label: 'linebreak' })
  // (in a code block Enter is a new line of the same paragraph)
  const plan = planAt(host, sel, !(at && host.keepsLines?.(at)))
  if (!plan) return
  const p = plan.paras[0]
  const box = host.taskBox?.(p) ?? []
  const boxed = plen(box)
  // Enter in an empty paragraph of a list ends the list (Word, Docs)
  if (collapsed(sel) && plen(p.runs) <= boxed && host.enterAtEmpty?.(sel.a.pa, p)) return
  if (collapsed(sel) && !plan.at.o && host.enterAtStart?.(sel.a.pa, p)) return
  if (host.keepsLines?.(p)) {
    // a code block: a new line, indented as the one before; on an empty last line, out of the block
    const text = runsText(p.runs)
    const o = plan.at.o
    if (collapsed(sel) && o === text.length && text.endsWith('\n') && host.leaveLines?.(sel.a.pa, p)) return
    const start = text.lastIndexOf('\n', o - 1) + 1
    const indent = collapsed(sel) ? /^[ \t]*/.exec(text.slice(start, o))![0] : ''
    // (what a selection over a table held is out already, as in `opInsert`)
    opInsert(host, plan.applied ? caret(plan.at) : sel, '\n' + indent, { label: 'linebreak' })
    return
  }
  if (boxed) {
    // (before the text of the item: an empty one comes above it, and it keeps its own box, ticked or not)
    const o = plan.at.o > boxed ? plan.at.o : 0
    const [l, r] = splitRuns(p.runs, o)
    const halves = host.split(p, o ? l : box, o ? normalize([...box, ...r]) : r, o >= plen(p.runs))
    const [a, b] = host.carryOver?.(plan.pas, p, o, ...halves) ?? halves
    host.replace(plan.pas, [a, b], caret({ pa: shiftPa(plan.at.pa, 1), o: boxed }), { label: 'enter', keep: [o, plen(r)] })
    return
  }
  const [l, r] = splitRuns(p.runs, plan.at.o)
  const halves = host.split(p, l, r, plan.at.o >= plen(p.runs))
  const [a, b] = host.carryOver?.(plan.pas, p, plan.at.o, ...halves) ?? halves
  host.replace(plan.pas, [a, b], caret({ pa: shiftPa(plan.at.pa, 1), o: 0 }), { label: 'enter', keep: [plan.at.o, plen(r)] })
}

/** `p`'s runs without [from, to), all but the floating objects there */
function allButFloats(host: RichHost, p: RichPara, pa: string, from: number, to: number): RRun[] {
  const floats = (o: number) => !!host.floating?.(p, o, pa)
  let runs = p.runs
  // (from the end: the places before what is taken stay what they are)
  for (let b = to; b > from; ) {
    if (floats(b - 1)) {
      b--
      continue
    }
    let a = b - 1
    while (a > from && !floats(a - 1)) a--
    runs = deleteRange(runs, ...markWhole(host, p, a, b))
    b = a
  }
  return runs
}

/**
 * The end of the word that begins at `o` going `dir`, of the text without the floating objects: one in the middle of a
 * word does not end it
 */
function wordFrom(host: RichHost, p: RichPara, pa: string, o: number, dir: 1 | -1): number | undefined {
  const text = runsText(p.runs)
  const at: number[] = []
  for (let i = dir < 0 ? o - 1 : o; i >= 0 && i < text.length; i += dir) if (!host.floating?.(p, i, pa)) at.push(i)
  if (dir < 0) at.reverse()
  const seen = at.map((i) => text[i]).join('')
  const m = (dir < 0 ? /(\S+\s*|\s+)$/ : /^(\s*\S+|\s+)/).exec(seen)
  return m ? (dir < 0 ? at[at.length - m[0].length] : at[m[0].length - 1] + 1) : undefined
}

/**
 * A deletion the browser names by a range (of a line, from a caret): the floating objects in it stay. One that holds
 * nothing else is the key beside them, or goes on to the end of the line where that is known (of a "hard" line).
 */
function opDeleteLine(host: RichHost, sel: Sel, range: Sel, type: string) {
  let [s, e] = ordered(host, range)
  const forward = type.endsWith('Forward')
  const key = () => (forward ? opDeleteForward(host, sel) : opBackspace(host, sel))
  const count = (pa: string, from: number, to: number) => {
    const p = host.para(pa)
    return Array.from({ length: to - from }, (_, i) => from + i).filter((o) => p && host.floating?.(p, o, pa)).length
  }
  if (s.pa !== e.pa) {
    if (!type.includes('Line')) return opDelete(host, range)
    // (a line ends with its paragraph. Past that the browser goes where only floating objects are left of it, and then
    // takes from the next one what stands after those: the two are joined, as by the key)
    const at = forward ? s : e
    const own = host.para(at.pa)
    const [from, to] = forward ? [s.o, own ? plen(own.runs) : s.o] : [0, e.o]
    if (count(at.pa, from, to) === to - from) return key()
    s = { pa: at.pa, o: from }
    e = { pa: at.pa, o: to }
  }
  const p = host.para(s.pa)
  let floats = count(s.pa, s.o, e.o)
  if (!p || (!floats && e.o > s.o)) return opDelete(host, { a: s, f: e })
  if (floats === e.o - s.o && type.includes('Hard')) {
    // (the browser stops at them, or names a place out of the text where a paragraph has nothing else)
    const text = runsText(p.runs)
    const end = text.indexOf('\n', e.o)
    // (it takes the line break along)
    if (forward) e = { pa: e.pa, o: end < 0 ? text.length : end + 1 }
    else s = { pa: s.pa, o: Math.min(s.o, text.lastIndexOf('\n', e.o - 1) + 1) }
    floats = count(s.pa, s.o, e.o)
  }
  if (floats === e.o - s.o) return key()
  const runs = allButFloats(host, p, s.pa, s.o, e.o)
  host.replace([s.pa], [host.withRuns(p, runs)], caret({ pa: s.pa, o: s.o + (forward ? 0 : floats) }), { label: 'delete', keep: [s.o, plen(p.runs) - e.o] })
}

export function opBackspace(host: RichHost, sel: Sel, word = false) {
  if (!collapsed(sel)) return opDelete(host, sel)
  const { pa } = sel.a
  let { o } = sel.a
  const p = host.para(pa)
  if (!p) return
  // (a field's marks are not seen and stay, and a floating object is not in the text: the key goes past them to what is
  // before the caret on the page)
  const marks = fieldUnits(p.runs)
  let floats = 0
  for (;;) {
    if (marks.has(o - 1)) o--
    else if (o > 0 && host.floating?.(p, o - 1, pa)) {
      o--
      floats++
    } else break
  }
  if (o > 0) {
    const from = (word ? wordFrom(host, p, pa, o, -1) : undefined) ?? prevBoundary(runsText(p.runs), o)
    // (after a note's reference and before its mark: what is seen before the caret is what is before both)
    const at = beforeMark(host, p, o)
    if (at < o && !word) return opBackspace(host, caret({ pa, o: at }))
    const [a, b] = markWhole(host, p, from, o)
    const runs = word ? allButFloats(host, p, pa, from, o) : deleteRange(p.runs, a, b)
    // (the caret stays behind the objects it stood behind)
    const to = caret({ pa, o: word ? sel.a.o - (plen(p.runs) - plen(runs)) : a + floats })
    const now = host.replace([pa], [host.withRuns(p, runs)], to, { label: 'delete', keep: [a, plen(p.runs) - b] })
    mend(host, now ? now.f : to.f, linkOver(p.runs, a, b), standsFrom(p.runs, a) ?? null, lookGone(host, p, a, b))
    return
  }
  if (host.backspaceAtStart?.(pa, p)) return
  let prev = host.prev(pa)
  const between: string[] = []
  for (; prev && host.unseen?.(prev); prev = host.prev(prev)) between.unshift(prev)
  const pp = prev ? host.para(prev) : undefined
  if (!prev || !pp || host.mayJoin?.(prev, pa) === false) return
  const merged = (pp.runs.length ? undefined : host.without?.(pp, p, prev)) ?? host.join(pp, p, normalize([...pp.runs, ...p.runs]))
  // (what is hidden between them stays, after the two)
  const kept = between.map((x) => host.para(x)!)
  host.replace([prev, ...between, pa], [merged, ...kept], caret({ pa: prev, o: plen(pp.runs) + floats }), { label: 'merge', ...(kept.length ? {} : { keep: [plen(pp.runs), plen(p.runs)] }) })
}

export function opDeleteForward(host: RichHost, sel: Sel, word = false) {
  if (!collapsed(sel)) return opDelete(host, sel)
  const { pa } = sel.a
  let { o } = sel.a
  const p = host.para(pa)
  if (!p) return
  const len = plen(p.runs)
  // (as Backspace goes past a field's marks and floating objects)
  const marks = fieldUnits(p.runs)
  let floats = 0
  for (;;) {
    if (marks.has(o)) o++
    else if (o < len && host.floating?.(p, o, pa)) {
      o++
      floats++
    } else break
  }
  if (o < len) {
    const to = (word ? wordFrom(host, p, pa, o, 1) : undefined) ?? nextBoundary(runsText(p.runs), o)
    const [a, b] = markWhole(host, p, o, to)
    const kept = lookKept(host, sel)
    const runs = word ? allButFloats(host, p, pa, o, to) : deleteRange(p.runs, a, b)
    const at = caret({ pa, o: floats ? sel.a.o : a })
    const now = host.replace([pa], [host.withRuns(p, runs)], at, { label: 'delete', keep: [a, len - b] })
    // (the look at the caret is not the one of what is after it)
    mend(host, now ? now.f : at.f, linkOver(p.runs, a, b), standsFrom(p.runs, a) ?? null, kept)
    return
  }
  let next = host.next(pa)
  const between: string[] = []
  for (; next && host.unseen?.(next); next = host.next(next)) between.push(next)
  const np = next ? host.para(next) : undefined
  if (!next || !np) return void host.deleteAtEnd?.(pa, p)
  if (host.mayJoin?.(pa, next) === false) return
  const merged = (len ? undefined : host.without?.(p, np, pa)) ?? host.join(p, np, normalize([...p.runs, ...np.runs]))
  const kept = between.map((x) => host.para(x)!)
  host.replace([pa, ...between, next], [merged, ...kept], caret({ pa, o: floats ? sel.a.o : o }), { label: 'merge', ...(kept.length ? {} : { keep: [len, plen(np.runs)] }) })
}

// ---------------------------------------------------------------- DOM mapping

/** the object span (a text box) a run span is inside of, within `stop` */
const objAbove = (s: Element, stop: Element): HTMLElement | null => {
  const up = s.parentElement?.closest<HTMLElement>('[data-o]')
  return up && up !== stop && stop.contains(up) ? up : null
}

function runSpan(n: Node | null, stop: Element): HTMLElement | null {
  const el = n && (n.nodeType === 1 ? (n as Element) : n.parentElement)
  let s = el?.closest('[data-o]') as HTMLElement | null
  if (!s || !stop.contains(s)) return null
  // inside a text box (its paragraphs have runs of their own): the box is the run of this paragraph
  for (let up = objAbove(s, stop); up; up = objAbove(s, stop)) s = up
  return s
}

function spanEnd(s: HTMLElement): number {
  const o = Number(s.dataset.o)
  if (s.hasAttribute('data-obj')) return o + 1
  if (s.hasAttribute('data-empty')) return o
  return o + (s.textContent?.length ?? 0)
}

/** the run spans of a paragraph element itself: not those of the paragraphs inside a text box anchored in it */
const ownSpans = (pel: HTMLElement): HTMLElement[] => Array.from(pel.querySelectorAll<HTMLElement>('[data-o]')).filter((s) => !objAbove(s, pel) && !s.closest('.de-float-of'))

/** the offsets [from, to] a paragraph element shows: all of them, or those of its part when the paragraph is split */
const partOf = (el: HTMLElement): [number, number] => [Number(el.dataset.from ?? 0), el.dataset.to === undefined ? Infinity : Number(el.dataset.to)]

/**
 * The element of paragraph `pa` that shows offset `o`. A paragraph split across pages has one element per part, each
 * with the offsets it holds (`data-from`, `data-to`: absent for the first and the last). Where two parts meet the
 * offset is in both: the later one (the start of its first line), or with `upstream` the earlier one (the end of its
 * last line). Null when no element of the paragraph shows `o` (its page is not rendered).
 */
export function paraEl(root: ParentNode, pa: string, o: number, upstream = false): HTMLElement | null {
  let pick: HTMLElement | null = null
  for (const el of root.querySelectorAll<HTMLElement>(`[data-pa="${pa}"]`)) {
    const [from, to] = partOf(el)
    if (o >= from && o <= to && !(upstream && pick)) pick = el
  }
  return pick
}

/** the caret at a place is at the end of a part of its paragraph (the next part starts there) */
function atPartEnd(root: HTMLElement, node: Node | null, pos: Pos | null): boolean {
  const el = node && (node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest<HTMLElement>('[data-pa]')
  return !!el && !!pos && root.contains(el) && el.dataset.to !== undefined && pos.o === Number(el.dataset.to)
}

/**
 * DOM ranges over the offsets [a, b) of paragraph `pa`: one for each part of it shown, so that a range over the end of
 * a page does not take in what is between the parts (footer, header).
 */
export function paraRanges(root: HTMLElement, pa: string, a: number, b: number): Range[] {
  return rangesIn(root.querySelectorAll<HTMLElement>(`[data-pa="${pa}"]`), a, b)
}

/** `paraRanges` over the elements of a paragraph however they are found */
export function rangesIn(els: Iterable<HTMLElement>, a: number, b: number): Range[] {
  const out: Range[] = []
  for (const el of els) {
    const [from, to] = partOf(el)
    const x = Math.max(a, from)
    const y = Math.min(b, to)
    if (y < x || (y === x && b > a)) continue
    const s = domIn(el, x)
    const e = domIn(el, y)
    const r = document.createRange()
    r.setStart(s[0], s[1])
    r.setEnd(e[0], e[1])
    out.push(r)
  }
  return out
}

/** The text position at a point of the window, else the end of the paragraph nearest in height: where something dropped there goes. */
export function posAtPoint(root: HTMLElement, x: number, y: number): Pos | null {
  const at = pointIn(root, x, y)
  const pos = at && root.contains(at[0]) ? posFromDom(root, ...at) : null
  if (pos) return pos
  // no text there (between pages, beside them, on a header): the end of the paragraph nearest in height
  let best: HTMLElement | null = null
  let least = Infinity
  for (const p of root.querySelectorAll<HTMLElement>('[data-pa]')) {
    const r = p.getBoundingClientRect()
    // (not shown: in a hidden row of a table)
    if (!r.width && !r.height) continue
    const d = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0
    if (d < least) [best, least] = [p, d]
  }
  return best && posFromDom(root, best, best.childNodes.length)
}

/** a stretch of a paragraph on one line: the offsets [o, end) of it, or text whose offsets start at `o` */
interface Piece {
  box: DOMRect
  o: number
  end: number
  text?: Text
}

/** what a paragraph element shows, line by line in the order of its text; a floating picture is on no line */
function piecesOf(el: HTMLElement): Piece[] {
  const out: Piece[] = []
  for (const s of ownSpans(el)) {
    const o = Number(s.dataset.o)
    if (s.hasAttribute('data-obj') || s.hasAttribute('data-empty')) {
      const css = getComputedStyle(s)
      const box = s.getBoundingClientRect()
      if (css.float === 'none' && css.position !== 'absolute' && box.height) out.push({ box, o, end: spanEnd(s) })
      continue
    }
    let at = o
    const walker = document.createTreeWalker(s, NodeFilter.SHOW_TEXT)
    for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
      const r = document.createRange()
      r.selectNodeContents(t)
      for (const box of r.getClientRects()) if (box.height) out.push({ box, o: at, end: at + t.length, text: t })
      at += t.length
    }
  }
  return out
}

/** a place in the text found from a point; `wrapped`: the end of a line that goes on in the next one, which starts at the same offset */
interface Place {
  pos: Pos
  wrapped?: boolean
}

/** The place in paragraph element `el` on the line nearest to the height `y`: at `x`, else the end of the line `x` is beside. */
function placeOnLine(root: HTMLElement, el: HTMLElement, x: number, y: number): Place {
  const pa = el.dataset.pa!
  const [from, to] = partOf(el)
  const pieces = piecesOf(el)
  const off = (b: DOMRect) => (y < b.top ? b.top - y : y > b.bottom ? y - b.bottom : 0)
  let near: Piece | undefined
  for (const p of pieces) if (!near || off(p.box) < off(near.box)) near = p
  if (!near) return { pos: { pa, o: from } }
  const mid = (near.box.top + near.box.bottom) / 2
  const line = pieces.filter((p) => p.box.top <= mid && p.box.bottom >= mid)
  const left = Math.min(...line.map((p) => p.box.left))
  const right = Math.max(...line.map((p) => p.box.right))
  if (x > left && x < right) {
    const at = pointIn(root, x, mid)
    const pos = at && el.contains(at[0]) ? posFromDom(root, ...at) : null
    if (pos) return { pos }
  }
  const rtl = getComputedStyle(el).direction === 'rtl'
  /** the first character of a text on this line (`past`: on a later one); its length when there is none */
  const first = ({ text, o }: Piece, past: boolean) => {
    const r = document.createRange()
    let a = 0
    let b = text!.length
    while (a < b) {
      const m = (a + b) >> 1
      r.setStart(text!, m)
      r.setEnd(text!, m + 1)
      const box = r.getClientRects()[0]
      // (a character that is not drawn, a space the line break took, belongs to the line before)
      if (box && box.height && (past ? box.top > mid : box.bottom >= mid)) b = m
      else a = m + 1
    }
    return o + a
  }
  if (x > (left + right) / 2 === rtl) {
    const p = line[0]
    return { pos: { pa, o: p.text ? first(p, false) : p.o } }
  }
  const p = line[line.length - 1]
  let o = p.text ? first(p, true) : p.end
  // (before the line break that ends the line, not after it)
  if (p.text && p.text.data[o - p.o - 1] === '\n') return { pos: { pa, o: o - 1 } }
  if (p.text && /[\ud800-\udbff]/.test(p.text.data[o - p.o - 1] ?? '')) o++
  const last = pieces[pieces.length - 1]
  return { pos: { pa, o }, wrapped: o === to || last.box.top > mid }
}

const elementAt = (root: HTMLElement, x: number, y: number) => (root.getRootNode() as Document | ShadowRoot).elementFromPoint(x, y)

/** what the browser has at a point of the window */
function pointIn(root: HTMLElement, x: number, y: number): [Node, number] | null {
  const scope = root.getRootNode()
  const doc = root.ownerDocument as Document & { caretPositionFromPoint?: (x: number, y: number, o?: { shadowRoots: ShadowRoot[] }) => { offsetNode: Node; offset: number } | null }
  const at = doc.caretPositionFromPoint?.(x, y, isShadow(scope) ? { shadowRoots: [scope] } : undefined)
  if (at) return [at.offsetNode, at.offset]
  const range = doc.caretRangeFromPoint?.(x, y)
  return range ? [range.startContainer, range.startOffset] : null
}

/**
 * The place in the text for a point beside it (a page margin, a header, between two pages): on the nearest line of the
 * page and the column there, at the end the point is beside; in the empty part of a cell, of that cell. `takes`: which
 * paragraph elements take text.
 */
export function placeBeside(root: HTMLElement, x: number, y: number, takes: (el: HTMLElement) => boolean): Place | null {
  const cell = elementAt(root, x, y)?.closest<HTMLElement>('td')
  const inCell = cell && root.contains(cell) ? Array.from(cell.querySelectorAll<HTMLElement>('[data-pa]')).filter(takes) : []
  const all = inCell.length ? inCell : Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).filter(takes)
  const nearest = (els: HTMLElement[], across: boolean) => {
    let best: HTMLElement | undefined
    let least = [Infinity, Infinity]
    for (const el of els) {
      const r = el.getBoundingClientRect()
      const dx = x < r.left ? r.left - x : x > r.right ? x - r.right : 0
      const dy = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0
      const d = across ? [dx, dy] : [dy, dx]
      if (d[0] < least[0] || (d[0] === least[0] && d[1] < least[1])) [best, least] = [el, d]
    }
    return best
  }
  const within = (name: string, els: HTMLElement[], across: boolean) => {
    const boxes = new Set(els.flatMap((el) => el.closest<HTMLElement>(name) ?? []))
    const box = boxes.size > 1 ? nearest([...boxes], across) : undefined
    return box ? els.filter((el) => box.contains(el)) : els
  }
  const el = nearest(within('.de-page-col', within('.de-page', all, false), true), false)
  return el ? placeOnLine(root, el, x, y) : null
}

/**
 * The end of a selection that is before a table, in no paragraph (Chromium, a triple click on the paragraph above it):
 * the end of the text before the table.
 */
function aboveTable(root: HTMLElement, node: Node, offset: number): Pos | null {
  if (offset || node.nodeType !== 1 || !(node as Element).classList.contains('de-tbl-wrap')) return null
  let last: HTMLElement | undefined
  for (const p of root.querySelectorAll<HTMLElement>('[data-pa]')) {
    if (!(p.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING)) break
    last = p
  }
  return last ? posFromDom(root, last, last.childNodes.length) : null
}

export function posFromDom(root: HTMLElement, node: Node, offset: number): Pos | null {
  const start = node.nodeType === 1 ? (node as Element) : node.parentElement
  const pel = start?.closest('[data-pa]') as HTMLElement | null
  if (!pel && node === root) {
    // A point counted in the editing root itself, before or after its paragraphs: what Firefox gives for "select all"
    // (Chromium puts the ends inside the text). The start of the paragraph it is before, the end of the last one.
    let p: HTMLElement | null = null
    for (let c: Node | null = root.childNodes[offset] ?? null; c && !p; c = c.nextSibling) {
      if (c.nodeType === 1) p = (c as Element).matches('[data-pa]') ? (c as HTMLElement) : (c as Element).querySelector<HTMLElement>('[data-pa]')
    }
    if (p) return { pa: p.dataset.pa!, o: Number(p.dataset.from ?? 0) }
    const all = root.querySelectorAll<HTMLElement>('[data-pa]')
    const last = all[all.length - 1]
    if (!last) return null
    const spans = ownSpans(last)
    return { pa: last.dataset.pa!, o: spans.length ? spanEnd(spans[spans.length - 1]) : Number(last.dataset.from ?? 0) }
  }
  if (!pel || !root.contains(pel)) return null
  const pa = pel.dataset.pa!
  if (!runSpan(node, pel)) {
    // boundary between runs: end of the last run span before the point (the start of the part when none is)
    const r = document.createRange()
    r.setStart(node, offset)
    r.collapse(true)
    let o = Number(pel.dataset.from ?? 0)
    for (const sp of ownSpans(pel)) {
      if (r.comparePoint(sp, sp.childNodes.length) < 0) o = spanEnd(sp)
      else break
    }
    return { pa, o }
  }
  const span = runSpan(node, pel)!
  const base = Number(span.dataset.o)
  if (span.hasAttribute('data-empty')) return { pa, o: base }
  if (span.hasAttribute('data-obj')) return { pa, o: offset > 0 || node !== span ? base + 1 : base }
  if (node.nodeType === 3) {
    let o = 0
    const walker = document.createTreeWalker(span, NodeFilter.SHOW_TEXT)
    for (let t = walker.nextNode(); t; t = walker.nextNode()) {
      if (t === node) return { pa, o: base + o + Math.min(offset, (t.textContent ?? '').length) }
      o += t.textContent?.length ?? 0
    }
    return { pa, o: base + o }
  }
  // an element inside the run (a code block's colored token): the text of the run before that point
  if (node !== span) {
    const r = (node.ownerDocument ?? document).createRange()
    r.setStart(span, 0)
    r.setEnd(node, offset)
    return { pa, o: base + r.toString().length }
  }
  // offset is a child index inside the span
  let o = 0
  for (let i = 0; i < Math.min(offset, span.childNodes.length); i++) o += span.childNodes[i].textContent?.length ?? 0
  return { pa, o: base + o }
}

export function domFromPos(root: HTMLElement, pos: Pos, upstream = false): [Node, number] | null {
  const pel = paraEl(root, pos.pa, pos.o, upstream)
  return pel && domIn(pel, pos.o)
}

/** the DOM place of offset `o` in a paragraph element (or the part of one that holds it) */
function domIn(pel: HTMLElement, at: number): [Node, number] {
  const pos = { o: at }
  const spans = ownSpans(pel)
  if (!spans.length) return [pel, pel.childNodes.length]
  let pick: HTMLElement | undefined
  // (the empty line a line break leaves at the end of a paragraph, not the end of the line before)
  const tail = spans[spans.length - 1]
  if (tail.hasAttribute('data-empty') && pos.o >= Number(tail.dataset.o)) pick = tail
  for (const s of pick ? [] : spans) {
    const o = Number(s.dataset.o)
    const end = spanEnd(s)
    if (pos.o >= o && pos.o <= end) {
      pick = s
      // prefer the left run at boundaries unless it is an object
      if (pos.o < end || !s.hasAttribute('data-obj')) break
    }
  }
  pick ??= spans[spans.length - 1]
  const o = Number(pick.dataset.o)
  if (pick.hasAttribute('data-obj') || pick.hasAttribute('data-empty')) {
    const parent = pick.parentNode!
    const idx = Array.prototype.indexOf.call(parent.childNodes, pick)
    if (pick.hasAttribute('data-empty')) {
      const t = pick.firstChild
      return t ? [t, 0] : [parent, idx]
    }
    return [parent, pos.o > o ? idx + 1 : idx]
  }
  let rem = Math.max(0, pos.o - o)
  const walker = document.createTreeWalker(pick, NodeFilter.SHOW_TEXT)
  let last: Node | null = null
  for (let t = walker.nextNode(); t; t = walker.nextNode()) {
    const n = t.textContent?.length ?? 0
    if (rem <= n) return [t, rem]
    rem -= n
    last = t
  }
  return last ? [last, last.textContent?.length ?? 0] : [pick, 0]
}

export { getSel }

interface SelPoints {
  anchorNode: Node | null
  anchorOffset: number
  focusNode: Node | null
  focusOffset: number
}

/** the selection in pages that are not edited (no input is attached to them) */
export function selIn(root: HTMLElement): Sel | null {
  const s = selPoints(root)
  if (!s?.anchorNode || !s.focusNode || !root.contains(s.anchorNode) || !root.contains(s.focusNode)) return null
  const a = posFromDom(root, s.anchorNode, s.anchorOffset)
  const f = posFromDom(root, s.focusNode, s.focusOffset)
  return a && f ? { a, f } : null
}

/** both ends of the selection, as nodes inside the shadow root containing `root` when there is one */
export function selPoints(root: HTMLElement): SelPoints | null {
  const s = getSel(root)
  if (!s) return null
  // Firefox selects the cells of a table dragged over as cells: a range around each one, counted in its row. Read as
  // the selection from the start of the first cell to the end of the last one.
  const row = (n: Node | null) => n?.nodeType === 1 && (n as Element).tagName === 'TR'
  if (s.rangeCount > 1 || row(s.anchorNode) || row(s.focusNode)) {
    const first = s.getRangeAt(0)
    const last = s.getRangeAt(s.rangeCount - 1)
    const [anchorNode, anchorOffset] = intoCell(first.startContainer, first.startOffset, false)
    const [focusNode, focusOffset] = intoCell(last.endContainer, last.endOffset, true)
    return { anchorNode, anchorOffset, focusNode, focusOffset }
  }
  return s
}

/** a point counted in a table row (before / after a cell of it): the start of the cell's first paragraph, the end of its last */
function intoCell(node: Node, offset: number, end: boolean): [Node, number] {
  if (node.nodeType !== 1 || (node as Element).tagName !== 'TR') return [node, offset]
  const cell = node.childNodes[end ? offset - 1 : offset] as Element | undefined
  const paras = cell?.querySelectorAll?.('[data-pa]')
  const p = paras?.length ? paras[end ? paras.length - 1 : 0] : undefined
  return p ? [p, end ? p.childNodes.length : 0] : [node, offset]
}

// ---------------------------------------------------------------- controller

const attachedInputs = new WeakMap<HTMLElement, RichInput>()

/** Return keyboard focus from a toolbar field to the editor's current model selection. */
export function focusWithSelection(element: HTMLElement) {
  const input = attachedInputs.get(element)
  const selection = input?.formatSelection()
  element.focus({ preventScroll: true })
  if (selection) input?.restore(selection)
}

/** both ends of the selection are in paragraphs */
function inParas(root: HTMLElement): boolean {
  const s = selPoints(root)
  return !!s && !!paraOf(s.anchorNode) && !!paraOf(s.focusNode)
}

/**
 * Whether a press is on a picture, text box or shape of a header or footer. By where they are drawn: the zone for the
 * double click lies over them, and some take no pointer at all (what floats, the shapes under a text box).
 */
function onDrawn(t: Element, x: number, y: number): boolean {
  if (t.closest('.de-hf [data-drawn]')) return true
  const drawn = t.closest('.de-hf, .de-hf-zone')?.closest('.de-page')?.querySelectorAll('.de-hf [data-drawn], .de-hf [data-drawn] *')
  return Array.from(drawn ?? []).some((el) => {
    const r = el.getBoundingClientRect()
    return x >= r.left && x < r.right && y >= r.top && y < r.bottom
  })
}

const sameLine = (a: DOMRect | null, b: DOMRect | null) => !!a && !!b && a.top < b.bottom && b.top < a.bottom

export class RichInput {
  root: HTMLElement | null = null
  private out = new WayOut()
  /**
   * A press on an object of a header or footer left the text without a selection. The browser keeps a caret of its own
   * on the page container, and one at the top of the pages shown once they are scrolled: nothing is read from it, typed
   * at it or moved, until there is a selection in the text or a command selects (see `landed`, `restore`).
   */
  private left = false
  private composing: Sel | null = null
  /** the text composed, as the input method last told it */
  private composedSoFar = ''
  /** what is composed takes the place of letters the input method took back itself: the reader had a caret there, no selection */
  private takenBack = false
  /** the composition was kept away from a DOM selection: takes its text out of the DOM, selects again what was */
  private putBack: (() => void) | null = null
  private justComposed = ''
  private raf = 0
  private last: Sel | null = null
  /** the last selection known; assigning it makes it the selection (what an edit asked for no longer holds) */
  get lastSel(): Sel | null {
    return this.last
  }
  set lastSel(sel: Sel | null) {
    this.last = sel
    this.expected = null
    if (sel) this.left = false
  }
  /** A live formatting target remains valid while a focused host control owns DOM focus. */
  private formatTarget: Sel | null = null
  private attachedRoot: HTMLElement | null = null
  /** the document listened on: the one the root was in when it was attached */
  private doc: Document | null = null
  private commandSelection: Sel | null = null
  formatting = false
  /** select all: the model selection covers every paragraph, the DOM one only what is rendered (`acts`: when it was made) */
  private override: { model: Sel; dom: Sel; acts: number } | null = null
  /** presses in the text and keys that move the caret, so far: what the reader does to the selection comes with one */
  private acts = 0
  /**
   * A select-all of a host without `all`, which draws all of its text: the DOM selection it made. It is held while that
   * is the selection, whatever keys are pressed (copy, a function key); a press in the text ends it, as a triple click
   * before an empty last paragraph has the same two ends.
   */
  private whole: Sel | null = null
  /** the selection a select-all had, to be one again when it is next put back (Undo) */
  private back: Sel | null = null
  holdNext(sel: Sel) {
    this.back = sel
  }
  /** the pointer is down in the text */
  private held = false
  /** the press of the mouse that made the selection there is: where the mouse is now, and the end that stays put when that was made beside the text; `fresh`: the browser's own answer to it is not looked at yet; `off`: it was made outside the pages; `para`: the paragraph three clicks were made in */
  private press: { to: [x: number, y: number]; base?: Pos; clicks: number; fresh: boolean; off: boolean; by: MouseEvent; para?: string } | null = null
  /** paragraphs selected with three clicks of which a page is not shown: `lastSel` has it drawn, and they are selected on it then */
  private waits: Sel | null = null
  /** what three clicks in a paragraph selected: a click with Shift goes on from it by whole paragraphs, as long as it is the selection */
  private chosen: { pa: string; sel: Sel } | null = null
  /** the key that is about to move the caret, and from where */
  private step: { by: 'char' | 'line' | 'page'; dir: 1 | -1; extend: boolean; from: Sel } | null = null
  private onAct = () => {
    this.acts++
    // (no pointer is pressed during a drag: one that is says that one is over)
    this.dragged = null
    this.held = true
  }
  /** A press that selected whole paragraphs is over a moment after the button is up: the selection is not put back to them later */
  private pressOver(press: RichInput['press']) {
    if (press) setTimeout(() => press.para !== undefined && this.press === press && (this.press = null), 100)
  }

  private onRelease = () => {
    this.held = false
    // (what is selected later, by the browser's menu or a program, is not of that press; what the browser made of it is told a moment after)
    const { press } = this
    if (press?.off) setTimeout(() => (press.off = false), 100)
    this.pressOver(press)
  }
  /**
   * The caret an edit asked for, until the DOM shows it: the next key press can come before the view is rebuilt, and
   * the DOM caret is then still where the edit was made (typing without a pause across a paragraph break).
   */
  private expected: Sel | null = null
  /** where the DOM selection last was in a paragraph: a view update that removes this node leaves the caret on the page element */
  private seen: Node | null = null
  /** a selection change was not followed yet when the input was detached: the next attach reads the selection */
  private missedSel = false
  /**
   * The caret was last seen at the end of a part of a paragraph split across pages (the end of a page), not at the
   * start of the next part, which is the same offset: a caret put back there (after typing) stays on that side.
   */
  private upstream = false

  constructor(private host: RichHost) {}

  attach(root: HTMLElement) {
    if (this.root === root) return
    this.detach()
    if (this.attachedRoot !== root) this.clearSelection()
    this.attachedRoot = root
    this.root = root
    attachedInputs.set(root, this)
    root.addEventListener('beforeinput', this.onBeforeInput)
    root.addEventListener('compositionstart', this.onCompStart)
    root.addEventListener('compositionupdate', this.onCompUpdate)
    root.addEventListener('compositionend', this.onTold, true)
    root.addEventListener('compositionend', this.onCompEnd)
    root.addEventListener('keydown', this.onKeyDown)
    root.addEventListener('mousedown', this.onMouseDown)
    root.addEventListener('contextmenu', this.onMenu)
    root.addEventListener('pointerdown', this.onAct)
    root.addEventListener('selectstart', this.onSelectStart)
    root.addEventListener('focus', this.onFocus)
    root.addEventListener('copy', this.onCopy)
    root.addEventListener('cut', this.onCopy)
    root.addEventListener('paste', this.onPaste)
    root.addEventListener('dragstart', this.onDragStart)
    root.addEventListener('drop', this.onDrop)
    // (on the document: the element dragged may be drawn anew before its drag ends)
    const document = (this.doc = docOf(root))
    document.addEventListener('dragend', this.onDragEnd, true)
    document.addEventListener('selectionchange', this.onSelChange)
    document.addEventListener('pointerup', this.onRelease, true)
    document.addEventListener('pointercancel', this.onRelease, true)
    document.addEventListener('mousedown', this.onPressAnywhere, true)
    document.addEventListener('mousemove', this.onMouseMove)
    // a selection change whose frame a detach cancelled (a re-render re-attaching in between) is followed now
    if (this.missedSel) {
      this.missedSel = false
      this.onSelChange()
    }
  }

  detach() {
    const r = this.root
    if (!r) return
    if (attachedInputs.get(r) === this) attachedInputs.delete(r)
    r.removeEventListener('beforeinput', this.onBeforeInput)
    r.removeEventListener('compositionstart', this.onCompStart)
    r.removeEventListener('compositionupdate', this.onCompUpdate)
    r.removeEventListener('compositionend', this.onTold, true)
    r.removeEventListener('compositionend', this.onCompEnd)
    r.removeEventListener('keydown', this.onKeyDown)
    r.removeEventListener('mousedown', this.onMouseDown)
    r.removeEventListener('contextmenu', this.onMenu)
    r.removeEventListener('pointerdown', this.onAct)
    r.removeEventListener('selectstart', this.onSelectStart)
    r.removeEventListener('focus', this.onFocus)
    r.removeEventListener('copy', this.onCopy)
    r.removeEventListener('cut', this.onCopy)
    r.removeEventListener('paste', this.onPaste)
    r.removeEventListener('dragstart', this.onDragStart)
    r.removeEventListener('drop', this.onDrop)
    const document = this.doc!
    document.removeEventListener('dragend', this.onDragEnd, true)
    document.removeEventListener('selectionchange', this.onSelChange)
    document.removeEventListener('pointerup', this.onRelease, true)
    document.removeEventListener('pointercancel', this.onRelease, true)
    document.removeEventListener('mousedown', this.onPressAnywhere, true)
    document.removeEventListener('mousemove', this.onMouseMove)
    this.held = false
    if (this.raf) this.missedSel = true
    cancelAnimationFrame(this.raf)
    this.raf = 0 // or the next selection change waits forever for a frame that was cancelled
    this.root = null
    this.expected = null
    this.seen = null
    this.press = null
    this.step = null
    // the end of what an input method was composing there is not heard any more: what is typed in the next element would
    // be taken for more of it, and stay on the page alone
    const cut = !!this.composing
    this.composing = null
    this.putBack = null
    if (cut) this.host.composed?.()
  }

  /** the look of what was deleted at the caret is not that of the text any more (see `goingOn`) */
  forgetLook() {
    goingOn.delete(this.host)
  }

  clearSelection() {
    // (text of another box, which may have a caret at the same place)
    mending.delete(this.host)
    goingOn.delete(this.host)
    this.left = false
    this.override = null
    this.whole = null
    this.back = null
    this.formatTarget = null
    this.lastSel = null
    this.expected = null
    this.seen = null
  }

  get focused() {
    const root = this.root
    const active = (root?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement
    return !!root && (active === root || !!active && root.contains(active))
  }

  /** whether it is on the page */
  get attached() {
    return !!this.root
  }

  get isComposing() {
    return !!this.composing
  }

  /**
   * the selection the document has: while an input method composes, what it began over (the last selection counts the
   * letters composed, which are not in the document); of letters it took back itself, the end
   */
  get modelSel(): Sel | null {
    const c = this.composing
    if (!c) return this.lastSel
    return this.takenBack ? caret(ordered(this.host, c)[1]) : c
  }

  /** an input method is composing at `at` (or over it): for the document the caret is still there, though it moves with the text composed */
  composingAt(at: Pos): boolean {
    return !!this.composing && holds(this.composing, at)
  }

  /**
   * `sel`, or while an input method composes the caret its text is for: the browser moves its own through that text, of
   * which the document has nothing yet
   */
  placed(sel: Sel): Sel {
    const c = this.composing
    return c && collapsed(sel) && c.a.pa === sel.a.pa && c.f.pa === sel.a.pa ? caret(ordered(this.host, c)[1]) : sel
  }

  readSel(): Sel | null {
    const root = this.root
    const s = root ? selPoints(root) : null
    if (this.gone() || !root || !s || !s.anchorNode || !s.focusNode) return null
    if (!root.contains(s.anchorNode) || !root.contains(s.focusNode)) return null
    let a = posFromDom(root, s.anchorNode, s.anchorOffset)
    let f = posFromDom(root, s.focusNode, s.focusOffset)
    if (a && !f) f = aboveTable(root, s.focusNode, s.focusOffset)
    else if (f && !a) a = aboveTable(root, s.anchorNode, s.anchorOffset)
    if (a && f) {
      this.seen = s.anchorNode
      this.upstream = atPartEnd(root, s.focusNode, f)
    }
    return a && f ? { a, f } : null
  }

  /** a paragraph element that takes text (not a copy of a table's header row, nor text that is only shown) */
  private takes = (el: HTMLElement): boolean => {
    const shut = el.closest('[contenteditable="false"]')
    return !(shut && this.root?.contains(shut)) && !!this.host.para(el.dataset.pa!)
  }

  /**
   * The caret and both ends of a selection are places in the text. The pages are one editing area with their margins,
   * headers and the gaps between them, and the browser goes there with the pointer and with the keys: what it then
   * shows is not the selection an edit goes by. An end put beside the text by the pointer goes to the line it is beside
   * (`placeBeside`); one moved out by a key, to the next text that way, else to the start or the end of the document.
   */
  private keepIn() {
    const root = this.root
    // (a text box of a slide has nothing beside its text: only its paragraphs are selected here)
    if (!root || !(this.host.goTo || this.press?.para !== undefined) || this.composing || (this.override && this.press?.para === undefined)) return
    // (the view was built anew under the caret: `repair` puts it back)
    if (this.seen && !this.seen.isConnected) return
    const s = selPoints(root)
    const step = this.step
    this.step = null
    const inText = (n: Node | null) => {
      const el = paraOf(n)
      return !!el && root.contains(el)
    }
    if (step) {
      const now = this.readSel()
      // (Ctrl+← at the start of the document is the end of it for Chromium. Shift+Ctrl+← at the start of what a page shows of
      // a paragraph is where the selection began: it is gone)
      const { a, f: at } = step.from
      const el = step.extend && step.dir < 0 && at.o > 0 && now && collapsed(now) ? paraEl(root, at.pa, at.o) : null
      const gone = !!el && partOf(el)[0] === at.o && ordered(this.host, step.from)[0] !== a
      const back = gone || (!!now && this.host.cmp(now.f.pa, at.pa) * step.dir < 0)
      if (now && !back && (!collapsed(now) || (inText(s!.anchorNode) && inText(s!.focusNode)))) return
      // (the focus went to another field meanwhile: the caret is not taken from there)
      if (this.activeHost()) return
      const f = this.beyond(step, s?.focusNode ?? null)
      if (f) this.host.goTo?.(step.extend ? { a: step.from.a, f } : caret(f))
      return
    }
    const press = this.press
    // (a dialog the press opened has the focus: it is not taken from there)
    if (!press || !s?.anchorNode || !s.focusNode || this.activeHost()) return
    if (press.para !== undefined) return void (press.by.defaultPrevented || this.wholeParas(press.para, press.to))
    // text that is only shown can be selected to be copied
    const shut = (s.anchorNode.nodeType === 1 ? (s.anchorNode as Element) : s.anchorNode.parentElement)?.closest('[contenteditable="false"]')
    if (shut && root.contains(shut) && !shut.matches('.de-hf-zone')) return
    const [a, f] = [inText(s.anchorNode), inText(s.focusNode)]
    // (beside the text, but the browser found a place in it: in the empty part of a cell, below the last line. That one
    // counts, as for a press that is let go at once)
    if (press.fresh && a) press.base = undefined
    // (close beside a paragraph the browser takes three clicks for ones in it)
    if (press.fresh && a && press.clicks > 2 && !press.off && (s.anchorNode !== s.focusNode || s.anchorOffset !== s.focusOffset) && this.takes(paraOf(s.anchorNode)!)) return this.wholeParas((press.para = paraOf(s.anchorNode)!.dataset.pa!), press.to)
    press.fresh = false
    if (a && f && !press.off && (!this.held || !press.base)) return
    // (three clicks end the selection before the next block, which is read as it is)
    if (press.clicks > 1 && this.readSel()) return
    const base = press.base ?? (a ? posFromDom(root, s.anchorNode, s.anchorOffset) : null)
    const end = f ? { pos: posFromDom(root, s.focusNode, s.focusOffset)! } : placeBeside(root, ...press.to, this.takes)
    if (!end) return
    // (from a caret put here the browser begins the selection anew at the pointer: where it began is kept for the rest of the drag)
    if (this.held && !press.off) press.base ??= base ?? undefined
    this.put(press.off ? end.pos : (base ?? end.pos), end)
  }

  /**
   * Three clicks select the paragraph, and dragged on, those up to the pointer, to the start of the next one. The browser
   * ends it at what is not text (a note's mark, a picture, an equation, a field), at a line break, and at the page.
   */
  private wholeParas(from: string, [x, y]: [number, number]) {
    const root = this.root!
    const { host } = this
    const at = paraOf(elementAt(root, x, y))
    const to = (at && root.contains(at) && this.takes(at) ? at.dataset.pa : placeBeside(root, x, y, this.takes)?.pos.pa) ?? from
    const [first, last] = host.cmp(from, to) > 0 ? [to, from] : [from, to]
    const next = host.next(last)
    const el = next && paraEl(root, next, 0)
    const start: Pos = { pa: first, o: 0 }
    // (none in a cell's last one, or before a table; one that takes no text is not gone into)
    const end: Pos = next && (!el || this.takes(el)) ? { pa: next, o: 0 } : { pa: last, o: plen(host.para(last)!.runs) }
    const sel = first === from ? { a: start, f: end } : { a: end, f: start }
    this.chosen = { pa: from, sel }
    const now = this.readSel()
    if (now && sameSel(now, sel) && inParas(root)) return
    this.upstream = false
    this.waits = this.restore(sel) ? null : sel
  }

  /** selects from `a` to a place found from a point; a caret at the end of a wrapped line is shown there, not on the next line */
  private put(a: Pos, { pos, wrapped }: Place) {
    const root = this.root!
    const sel = { a, f: pos }
    const now = this.readSel()
    if (now && sameSel(now, sel) && inParas(root)) return
    this.upstream = !!wrapped
    this.restore(sel)
    if (!wrapped || !collapsed(sel) || !pos.o) return
    const s = getSel(root)
    const at = domFromPos(root, { pa: pos.pa, o: pos.o - 1 })
    if (!s || !at) return
    s.collapse(at[0], at[1])
    s.modify('move', 'forward', 'lineboundary')
    const got = this.readSel()
    if (!got || !sameSel(got, sel)) this.restore(sel)
  }

  /** the place a key that left the text goes to; `node`: where the browser put the caret */
  private beyond({ by, dir, from }: NonNullable<RichInput['step']>, node: Node | null): Pos | null {
    const root = this.root!
    const { host } = this
    const all = host.all?.()
    if (!all) return null
    const edge = dir < 0 ? all.a : all.f
    const start = (pa: string, d: 1 | -1): Pos => ({ pa, o: d > 0 ? 0 : plen(host.para(pa)!.runs) })
    if (by === 'page') {
      const els = Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).filter(this.takes)
      if (dir > 0) els.reverse()
      const past = dir < 0 ? Node.DOCUMENT_POSITION_FOLLOWING : Node.DOCUMENT_POSITION_PRECEDING
      const el = node && root.contains(node) ? els.find((p) => node.compareDocumentPosition(p) & past) : els[0]
      return el ? { pa: el.dataset.pa!, o: dir < 0 ? partOf(el)[0] : Math.min(partOf(el)[1], plen(host.para(el.dataset.pa!)!.runs)) } : edge
    }
    // (its own paragraph may go on on the next page, or begin on the one before)
    const own = paraEl(root, from.f.pa, from.f.o)
    const cut = own ? partOf(own)[dir > 0 ? 1 : 0] : 0
    const on = cut > 0 && cut < Infinity
    const pa = on ? from.f.pa : host.beyond?.(from.f.pa, dir)
    if (pa === undefined) return edge
    const o = on ? { pa, o: dir > 0 ? cut : prevBoundary(runsText(host.para(pa)!.runs), cut) } : start(pa, dir)
    const el = by === 'line' && paraEl(root, pa, o.o)
    const x = this.caretBox(from.f)
    if (!el || !x) return o
    const box = el.getBoundingClientRect()
    return placeOnLine(root, el, x.left, dir > 0 ? box.top : box.bottom).pos
  }

  /** the selection goes on to the text beside a point, as with Shift+click: over an object that is out of the text */
  extendTo(x: number, y: number): void {
    const root = this.root
    const sel = root && this.live()
    const to = root && sel && placeBeside(root, x, y, this.takes)
    if (!sel || !to) return
    this.put(sel.a, to)
    this.host.moved?.({ a: sel.a, f: to.pos })
  }

  /** where a place in the text is on screen; null when it is not drawn */
  caretBox(pos: Pos): DOMRect | null {
    const at = domFromPos(this.root!, pos, this.upstream)
    if (!at) return null
    const r = document.createRange()
    r.setStart(at[0], at[1])
    const box = r.getClientRects()[0] ?? r.getBoundingClientRect()
    return box.height ? box : (at[0].nodeType === 1 ? (at[0] as Element) : at[0].parentElement!).getBoundingClientRect()
  }

  /**
   * A key that moves the caret: the start and the end of the document are gone to here (the browser has only the pages
   * drawn), as is the text of a page not drawn yet, and the start and the end of a line on a Mac; else it is noted, for
   * `keepIn`. True: the key is done with.
   */
  private stepKey(e: KeyboardEvent, from: Sel | null): boolean {
    this.step = null
    const { host } = this
    const extend = e.shiftKey
    const apple = isApple()
    const mod = e.ctrlKey || e.metaKey
    // (a Mac's browser scrolls with Home and End, and leaves the caret: here they are those of other platforms)
    if (apple && !mod && !e.altKey && (e.key === 'Home' || e.key === 'End')) {
      const s = this.root && this.readSel() && getSel(this.root)
      if (s) {
        s.modify(extend ? 'extend' : 'move', e.key === 'Home' ? 'backward' : 'forward', 'lineboundary')
        this.reveal()
      } else if (from) host.goTo?.(from)
      return true
    }
    if (!host.goTo || !from || e.altKey && !e.key.startsWith('Arrow')) return false
    const all = host.all?.()
    const up = e.key === 'Home' || e.key === 'ArrowUp'
    if (all && !e.altKey && mod && (e.key === 'Home' || e.key === 'End' || (apple && e.metaKey && !e.ctrlKey && (up || e.key === 'ArrowDown')))) {
      const f = up ? all.a : all.f
      host.goTo(extend ? { a: from.a, f } : caret(f))
      return true
    }
    // (Apple's text keys are the arrows by other names)
    const name = apple && e.ctrlKey && !e.metaKey ? { p: 'ArrowUp', n: 'ArrowDown', b: 'ArrowLeft', f: 'ArrowRight' }[keyOf(e)] ?? e.key : e.key
    const by = /^Arrow(Up|Down)$/.test(name) ? 'line' : /^Arrow(Left|Right)$/.test(name) ? 'char' : /^Page/.test(name) ? 'page' : null
    if (!by) return false
    let dir: 1 | -1 = /Down$|Right$/.test(name) ? 1 : -1
    const el = this.root && paraEl(this.root, from.f.pa, from.f.o)
    if (by === 'char' && el && name === e.key && getComputedStyle(el).direction === 'rtl') dir = dir > 0 ? -1 : 1
    this.step = { by, dir, extend, from }
    if (this.seen && !this.seen.isConnected) this.seen = null
    if (!extend && !collapsed(from)) return false
    // the text that follows is on a page not drawn: the browser would stay where it is
    const next = host.beyond?.(from.f.pa, dir)
    if (!el || next === undefined || paraEl(this.root!, next, dir > 0 ? 0 : plen(host.para(next)!.runs))) return false
    const end = { pa: from.f.pa, o: dir > 0 ? plen(host.para(from.f.pa)!.runs) : 0 }
    if (by !== 'line' ? from.f.o !== end.o : !sameLine(this.caretBox(from.f), this.caretBox(end))) return false
    const f = this.beyond({ ...this.step, by: by === 'page' ? 'char' : by }, null)
    this.step = null
    if (!f) return false
    host.goTo(extend ? { a: from.a, f } : caret(f))
    return true
  }

  /** the text is left without a selection (see `left`), nor is one asked for; a key can come before the change of one is told */
  private gone(): boolean {
    if (this.left) this.landed()
    return this.left && !this.expected
  }

  /** the caret an edit asked for, which key presses go by until the view shows it (see `expected`) */
  expect(sel: Sel) {
    this.expected = sel
  }

  /** the edit was someone else's, and there is no caret here for it to keep */
  unexpect() {
    this.expected = null
  }

  /**
   * There is a selection in the text again (a press, a drag, a long press, a script): what the browser keeps by itself
   * is on an element around the pages' paragraphs, never in one
   */
  private landed() {
    const s = this.root && selPoints(this.root)
    const inText = (n: Node | null) => {
      const el = paraOf(n)
      return !!el && this.root!.contains(el) && !el.closest('.de-hf')
    }
    if (s && inText(s.anchorNode) && inText(s.focusNode)) this.left = false
  }

  /** where the caret is going to be: the one an edit asked for, else the last known */
  get caret(): Sel | null {
    return this.expected ?? this.last
  }

  /** the selection a key press acts on */
  private live(): Sel | null {
    return this.commandSelection ?? this.override?.model ?? this.expected ?? this.sel()
  }

  /**
   * After the view was rebuilt: a caret whose paragraph was removed from the DOM (it moved to another page) sits on the
   * page element, outside every paragraph. Puts it back at the last known place.
   */
  repair(): boolean {
    const root = this.root
    const { waits } = this
    if (waits && !this.composing) {
      if (!this.expected || !sameSel(waits, this.expected)) this.waits = null
      else if (this.restore(waits, false)) return (this.waits = null), true
    }
    const ov = this.override
    if (root && ov && !this.composing) {
      // a select-all the rebuilt pages no longer show: the nodes of its DOM range were replaced (pages cut again while a
      // long paste is laid out) and the browser left the selection collapsed, or shorter, somewhere in the text. It is
      // drawn again over the pages now shown, or a format right after it would go to that caret. Not when the reader
      // has pressed in the text or moved the caret since: that selection is theirs and takes the select-all's place
      // (onSelChange), as does one changed with no rebuild at all.
      const active = (root.getRootNode() as Document | ShadowRoot).activeElement
      const now = this.readSel()
      if (active !== root || this.acts !== ov.acts || (now && sameSel(now, ov.dom))) return false
      return this.selectAll()
    }
    const seen = this.seen
    if (!root || this.composing || this.override || !seen || seen.isConnected || !this.lastSel) return false
    const s = selPoints(root)
    if (!s?.anchorNode || !root.contains(s.anchorNode) || this.readSel()) return false
    this.seen = null
    return this.restore(this.lastSel, false)
  }

  /** current selection, falling back to the last known one (e.g. after focusing a toolbar control) */
  sel(): Sel | null {
    return this.commandSelection ?? this.override?.model ?? this.readSel() ?? this.lastSel
  }

  /** Keep a logical target for any focused host element, including keyboard-operated buttons and menus. */
  private activeHost(): Element | null {
    const root = this.root
    if (!root) return null
    let active = root.ownerDocument.activeElement
    while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement
    if (!active || root.contains(active)) return null
    // A focusable page wrapper is background, including ancestors outside a web component's shadow root.
    let scope: Node = root
    for (;;) {
      if (active.contains(scope)) return null
      const tree = scope.getRootNode()
      if (!isShadow(tree)) return active
      scope = tree.host
    }
  }

  /** Use the exact published logical target for one command, without affecting later undo/navigation. */
  withFormatSelection(sel: Sel, apply: () => void) {
    this.commandSelection = sel
    this.formatting = true
    this.lastSel = sel
    try { apply() } finally {
      this.commandSelection = null
      this.formatting = false
    }
  }

  formatSelection(): Sel | null {
    // a select-all covers the whole document, though only the rendered paragraphs are selected in the DOM (and lastSel)
    const sel = this.activeHost() ? (this.override?.model ?? (this.formatTarget && this.lastSel)) : (this.override?.model ?? this.readSel())
    return sel && this.host.para(sel.a.pa) && this.host.para(sel.f.pa) ? sel : null
  }

  /**
   * Selects the whole document. The browser's own select-all is useless here: the editing host holds
   * non-editable parts (headers, read-only paragraphs) and Chromium empties a selection that crosses them;
   * pages are also virtualized, so the DOM only ever holds a part of the document. (Not so in a host without `all`:
   * its text is drawn whole.)
   */
  selectAll(): boolean {
    const root = this.root
    if (root && !this.host.all) {
      getSel(root)?.selectAllChildren(root)
      this.whole = this.readSel()
      return true
    }
    const all = this.host.all?.()
    if (!root || !all) return false
    const paras = Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).filter((el) => {
      const ro = el.closest('[contenteditable="false"]')
      return this.host.para(el.dataset.pa!) && !(ro && root.contains(ro))
    })
    const first = paras[0]
    const last = paras[paras.length - 1]
    // (the first and last elements may be parts of paragraphs split across pages: what they show)
    const dom: Sel = first && last ? { a: { pa: first.dataset.pa!, o: partOf(first)[0] }, f: { pa: last.dataset.pa!, o: Math.min(partOf(last)[1], plen(this.host.para(last.dataset.pa!)!.runs)) } } : all
    this.restore(dom)
    this.override = { model: all, dom: this.readSel() ?? dom, acts: this.acts }
    this.host.moved?.(null)
    this.host.onSelection?.(all)
    return true
  }

  /** a select-all is held: the selection is the whole document, though the DOM holds only the pages shown */
  get selectingAll(): boolean {
    if (this.override) return true
    const now = this.whole && this.sel()
    return !!now && sameSel(now, this.whole!)
  }

  /** after the document changed under a held select-all (a collaborator's edit): it is the whole document as it is now */
  renewSelectAll(): Sel | null {
    const all = this.host.all?.()
    if (!this.override || !all) return null
    this.override = { ...this.override, model: all }
    return all
  }

  /**
   * The paragraphs holding the selection were laid out again (a page now ends elsewhere in them): when the DOM
   * selection no longer shows the model's, it is put back.
   */
  reflow(): boolean {
    const want = this.expected ?? this.last
    // Replacing the DOM selection can focus the editor. Keep the host's focus when wrapping changes.
    if (!this.focused || this.composing || this.override || !want) return false
    const now = this.readSel()
    if (now && sameSel(now, want)) return false
    // a selection in other paragraphs is a new one (its change is not read yet), not the model's moved by the cut
    if (now && (now.a.pa !== want.a.pa || now.f.pa !== want.f.pa)) return false
    return this.restore(want, false)
  }

  /**
   * Makes `sel` the selection while a field of the host keeps the keyboard (the Find bar): commands go by it and the
   * host is told, but it is not selected in the page, which would take the focus there. A held select-all ends.
   */
  target(sel: Sel) {
    if (!this.activeHost()) {
      this.restore(sel, false)
      return
    }
    // (Firefox keeps the caret of the text while a field has the keyboard: it would be the selection still)
    const dom = getSel(this.root!)
    if (dom?.anchorNode && this.root!.contains(dom.anchorNode)) dom.removeAllRanges()
    this.override = null
    this.back = null
    this.lastSel = sel
    this.formatTarget = sel
    this.host.onSelection?.(sel)
  }

  /** Applies a model selection to the DOM; false when its paragraph isn't rendered. */
  restore(sel: Sel | null, focus: boolean | 'preserve' = this.formatting ? 'preserve' : true): boolean {
    const root = this.root
    if (!root || !sel) return false
    this.left = false
    // (another selection than the one of three clicks: somebody's edit moved the paragraphs, and their numbers are other ones now)
    if (this.press?.para !== undefined && !(this.chosen && sameSel(sel, this.chosen.sel))) this.press = null
    const active = (root.getRootNode() as Document | ShadowRoot).activeElement
    if (focus === 'preserve' && active !== root && !root.contains(active)) {
      this.lastSel = sel
      return true
    }
    // putting back the selection a select-all holds keeps the select-all: an edit the worker reports after the
    // select-all rebuilds its paragraph, and the view then restores the selection around it
    const ov = this.override
    const held = ov && (sameSel(sel, ov.dom) || sameSel(sel, ov.model)) ? ov : null
    if (held) sel = held.dom
    this.override = null
    const up = this.upstream && collapsed(sel)
    const a = domFromPos(root, sel.a, up)
    const f = domFromPos(root, sel.f, up)
    if (!a || !f) {
      if (held) {
        this.override = held
        return true
      }
      // not in the DOM (its page is not shown): the DOM caret is somewhere else, and key presses go by this one
      this.last = sel
      this.expected = sel
      return false
    }
    if (focus === true && active !== root && !root.contains(active)) root.focus({ preventScroll: true })
    const s = getSel(root)
    // (a selection set while the mouse is down ends the browser's drag: it begins anew at the pointer. So not where it is
    // as asked already, and else its start is kept here for the rest of the drag: see `keepIn`)
    if (!(s?.anchorNode === a[0] && s.anchorOffset === a[1] && s.focusNode === f[0] && s.focusOffset === f[1])) {
      try {
        s?.setBaseAndExtent(a[0], a[1], f[0], f[1])
      } catch {
        /* node vanished */
      }
      if (this.held && this.press && !this.press.off) this.press.base = sel.a
    }
    if (this.back && sameSel(sel, this.back)) this.whole = this.readSel()
    this.back = null
    this.lastSel = sel
    this.expected = null
    this.formatTarget = held ? held.model : sel
    this.override = held
    return true
  }

  /**
   * A place read while an input method composes, found again once the composed text is in the document: paragraphs may
   * have been joined by then. A paragraph left as it was is looked for; in the one that was written in, or joined on,
   * what follows the composed text is as far from the paragraph's end as it was. null: the place was composed over.
   */
  private carry(sel: Sel | null): () => Sel | null {
    const root = this.root
    const composing = this.composing
    if (!root || !sel || !composing) return () => null
    const h = this.host
    const [a, b] = ordered(h, composing)
    const ends = [sel.a, sel.f].map((at) => {
      // (the page holds the composed text already, and the document does not yet)
      const parts = root.querySelectorAll(`[data-pa="${at.pa}"]`)
      const last = parts[parts.length - 1]
      const end = last && posFromDom(root, last, last.childNodes.length)
      return { at, para: h.para(at.pa), fromEnd: end ? end.o - at.o : -1 }
    })
    return () => {
      const caretNow = this.live()?.f
      const [from, to] = ends.map(({ at, para, fromEnd }): Pos | null => {
        if (!para) return null
        const found = h.find?.(para)
        if (found !== undefined && h.para(found) === para) return { pa: found, o: at.o }
        if ((h.cmp(at.pa, a.pa) || at.o - a.o) <= 0) return at
        if (at.pa !== b.pa || (a.pa !== b.pa && at.o < b.o) || fromEnd < 0) return null
        const pa = found ?? caretNow?.pa
        const p = pa === undefined ? undefined : h.para(pa)
        return p && plen(p.runs) >= fromEnd ? { pa: pa!, o: plen(p.runs) - fromEnd } : null
      })
      return from && to ? { a: from, f: to } : null
    }
  }

  private rangeSel(r: StaticRange | Range | undefined): Sel | null {
    if (!r || !this.root) return null
    const a = posFromDom(this.root, r.startContainer, r.startOffset)
    const f = posFromDom(this.root, r.endContainer, r.endOffset)
    return a && f ? { a, f } : null
  }

  /** `sel` is one floating object and nothing else */
  private isFloat(sel: Sel): boolean {
    const [s, e] = ordered(this.host, sel)
    const p = s.pa === e.pa && e.o === s.o + 1 ? this.host.para(s.pa) : undefined
    return !!p && !!this.host.floating?.(p, s.o, s.pa)
  }

  /**
   * A key that acts on a floating object that is selected. It is an object, not a range of text: what the browser would
   * make of its DOM range is nothing at all where its neighbours are another one, a field or a picture (no
   * `beforeinput` comes). False: the key goes on as any other.
   */
  private floatKey(e: KeyboardEvent, k: string): boolean {
    const del = e.key === 'Backspace' || e.key === 'Delete' || (isApple() && e.ctrlKey && !e.metaKey && !e.altKey && 'hdk'.includes(k))
    if (!del && e.key !== 'Enter') return false
    const sel = this.host.floating && this.live()
    if (!sel || !this.isFloat(sel)) return false
    // (text selected inside a box maps to the box's place: it is the text's, not the box's)
    const at = this.root && selPoints(this.root)?.anchorNode
    if (at && (at.nodeType === 1 ? (at as Element) : at.parentElement)?.closest('.de-float')) return false
    // (Shift+Delete cuts, on the keyboards that have it: the browser's `cut` comes)
    if (e.key === 'Delete' && e.shiftKey && !isApple()) return false
    const h = this.host
    if (del) {
      const fn = () => opDelete(h, sel)
      if (h.deleting) h.deleting(fn)
      else fn()
      return true
    }
    // Enter goes behind it, as typing does; with a modifier it is a command's, which finds the caret there
    const past = this.pastFloat(sel)
    if (e.metaKey || e.ctrlKey || e.altKey) return false
    if (e.shiftKey) this.type(past, '\n', { label: 'linebreak' })
    else {
      opEnter(h, past)
      h.onTyped?.(ordered(h, past)[0], '\n', true)
    }
    return true
  }

  /**
   * Typing with nothing but a floating object selected goes after it: it is drawn elsewhere on the page, and Backspace
   * only selected it. (A paste replaces it, as it replaces a picture in the line.)
   */
  private pastFloat(sel: Sel): Sel {
    if (!this.isFloat(sel)) return sel
    const next = caret(ordered(this.host, sel)[1])
    this.restore(next)
    this.host.moved?.(next)
    return next
  }

  private type(sel: Sel, text: string, opts?: ReplaceOpts) {
    sel = this.pastFloat(sel)
    opInsert(this.host, sel, text, opts)
    this.host.onTyped?.(ordered(this.host, sel)[0], text)
  }

  /**
   * The reader's edits come by these events, and the page is drawn before each handler returns: what comes next, a key in
   * the same millisecond, finds the caret where the edit left it. React does so by itself for an event it sees in
   * `window.event`, which is not set for one in a shadow root: in `<office-viewer>` the page was drawn after the keys
   * that followed, and they acted where the caret had been.
   */
  private onBeforeInput = (e: InputEvent) => flushSync(() => this.beforeInput(e))
  private onKeyDown = (e: KeyboardEvent) => flushSync(() => this.keyPressed(e))
  private onCopy = (e: ClipboardEvent) => flushSync(() => this.copy(e))
  private onDrop = (e: DragEvent) => flushSync(() => this.drop(e))

  /**
   * The end of a composition is also told of from inside a script: as React takes the focused text away or makes it
   * read-only while it commits, where nothing can be drawn at once, and by a `blur()` or `focus()` of our own or of the
   * host's. Only an event the browser tells of by itself has the microtask of one listener run before the next one.
   */
  private bare = false
  private onTold = () => {
    this.bare = false
    queueMicrotask(() => (this.bare = true))
  }
  private onCompEnd = (e: CompositionEvent) => {
    const end = () => this.endComposition(e.data ?? '')
    if (this.bare) flushSync(end)
    else end()
  }

  private beforeInput(e: InputEvent) {
    const t = e.inputType
    // (the browser tells of a selection a moment after it made it)
    this.keepIn()
    if (this.gone()) {
      if (e.cancelable) e.preventDefault()
      // (Undo and Redo of the browser's menu)
      if (t === 'historyUndo') this.host.undo()
      else if (t === 'historyRedo') this.host.redo()
      return
    }
    let target: Sel | null | undefined
    if (this.composing && COMMAND_INPUT.has(t)) {
      e.preventDefault()
      // (the command's place is one on the page as it is now; what is composed goes into the document first)
      const after = this.carry(this.rangeSel(e.getTargetRanges?.()[0]))
      this.settle()
      target = after()
    } else if (this.composing || t === 'insertCompositionText') {
      // (Ctrl+B while composing: for the text composed. Left to the browser it would be written into the page alone)
      const key = FORMAT_INPUT[t]
      if (key) {
        e.preventDefault()
        this.host.toggle?.(key)
      }
      return
    }
    if (t === 'deleteCompositionText' || t === 'insertFromComposition') {
      if (e.cancelable) e.preventDefault()
      if (t === 'insertFromComposition' && e.data && e.data !== this.justComposed) {
        const sel = this.live()
        if (sel) this.type(sel, e.data, { remount: true })
      }
      this.justComposed = ''
      return
    }
    e.preventDefault()
    if (target === undefined) target = this.rangeSel(e.getTargetRanges?.()[0])
    const sel = this.live()
    if (!sel) return
    const h = this.host
    // (Delete and Backspace over a selection are a command: see `deleting`)
    const del = (fn: () => void) => (!collapsed(sel) && h.deleting ? h.deleting(fn) : fn())
    switch (t) {
      case 'insertText':
      case 'insertReplacementText': {
        const text = e.data ?? e.dataTransfer?.getData('text/plain') ?? ''
        if (t === 'insertText') this.type(sel, text)
        else {
          const at = target ?? this.pastFloat(sel)
          opInsert(h, at, text, { link: linkFrom(h, at) })
        }
        break
      }
      case 'insertParagraph': {
        const at = this.pastFloat(sel)
        opEnter(h, at)
        h.onTyped?.(ordered(h, at)[0], '\n', true)
        break
      }
      case 'insertLineBreak':
        this.type(sel, '\n', { label: 'linebreak' })
        break
      case 'insertFromPaste':
      case 'insertFromDrop':
      case 'insertFromYank':
        // (what was dropped goes where it was dropped)
        this.takeIn(t === 'insertFromDrop' && target ? target : sel, e.dataTransfer, e.data)
        break
      case 'deleteContentBackward':
        del(() => opBackspace(h, sel))
        break
      case 'deleteWordBackward':
        del(() => opBackspace(h, sel, true))
        break
      case 'deleteContentForward':
        del(() => opDeleteForward(h, sel))
        break
      case 'deleteWordForward':
        del(() => opDeleteForward(h, sel, true))
        break
      case 'deleteSoftLineBackward':
      case 'deleteHardLineBackward':
      case 'deleteSoftLineForward':
      case 'deleteHardLineForward':
      case 'deleteByCut':
      case 'deleteByDrag':
      case 'deleteContent':
      case 'deleteEntireSoftLine':
        if (!collapsed(sel)) opDelete(h, sel)
        else if (target ? !collapsed(target) : t.includes('Hard')) opDeleteLine(h, sel, target ?? sel, t)
        break
      case 'historyUndo':
        h.undo()
        break
      case 'historyRedo':
        h.redo()
        break
      case 'formatBold':
      case 'formatItalic':
      case 'formatUnderline':
        h.toggle?.(FORMAT_INPUT[t])
        break
    }
  }

  private onCompStart = () => {
    this.keepIn()
    // (with nowhere to write, the input method writes nothing; it cannot be told no)
    if (this.gone() && this.root) getSel(this.root)?.removeAllRanges()
    const now = this.live()
    const sel = now && this.pastFloat(now)
    this.composing = sel
    this.composedSoFar = ''
    const was = this.last
    this.takenBack = !!sel && !!was && !collapsed(sel) && collapsed(was) && holds(sel, was.a)
    this.putBack = this.setAside(sel)
  }

  /**
   * An input method replaces the DOM selection by deleting it. Across paragraphs that takes out or moves elements React
   * put there, and the next render throws; where the model refuses the edit (from one table cell to another), it leaves
   * the page showing what the document does not hold. So before the input method writes (`compositionstart` cannot be
   * cancelled, but the browser reads the selection after it) the DOM selection is collapsed into one paragraph, and the
   * model keeps its own: the composed text goes over that at the end, exactly as a typed character does (one undo step,
   * tracked changes, what is refused).
   *
   * Decided by the DOM selection alone, which is what the browser deletes: the model's can be another (an end in a page
   * margin is no position of the model; a selection not followed yet). Only a range within one paragraph element is
   * left to the browser, so that the old text goes at once there. Null: nothing was done.
   */
  private setAside(sel: Sel | null): (() => void) | null {
    const root = this.root
    const points = root && selPoints(root)
    if (!root || !points) return null
    const { anchorNode: a, anchorOffset: ao, focusNode: f, focusOffset: fo } = points
    if (!a || !f || (a === f && ao === fo) || !(root.contains(a) || root.contains(f))) return null
    const from = paraOf(a)
    if (from && from === paraOf(f)) return null
    const range = document.createRange()
    range.setStart(a, ao)
    range.setEnd(f, fo)
    // (selected backwards: setting an end before the start collapses the range there)
    if (range.collapsed) range.setEnd(a, ao)
    /** the paragraph the DOM selection is a caret in, when it is one the input method can write in */
    const caretIn = () => {
      const now = selPoints(root)
      const el = now && now.anchorNode === now.focusNode && now.anchorOffset === now.focusOffset ? paraOf(now.anchorNode) : null
      return el && root.contains(el) && el.isContentEditable ? el : null
    }
    const held = this.override
    // where the model's selection starts, so that the composed text shows where it goes
    if (sel) this.restore(caret(ordered(this.host, sel)[0]), false)
    let at = caretIn()
    if (!at) {
      // that place is not drawn, or takes no text: the first paragraph the DOM range reaches
      const el = Array.from(root.querySelectorAll<HTMLElement>('[data-pa]')).find((p) => p.isContentEditable && range.intersectsNode(p))
      const inside = !!el && el.contains(range.startContainer)
      if (el) getSel(root)?.collapse(inside ? range.startContainer : el, inside ? range.startOffset : 0)
      at = caretIn()
    }
    // none: the range is taken away, so that at least nothing is deleted across paragraphs (the browser may still give
    // the composition a caret of its own)
    if (!at) getSel(root)?.removeAllRanges()
    const undom = at && keepDom(at)
    return () => {
      undom?.()
      this.override = held
      // (also what the edit goes by as the selection before it, which an undo selects again)
      if (sel) this.restore(sel, 'preserve')
    }
  }

  private onCompUpdate = (e: CompositionEvent) => {
    this.composedSoFar = e.data ?? ''
  }

  /**
   * What is composed is put in now, before an edit that is not the input method's (a paste, a cut, Enter): left to the
   * end of the composition, the paragraph written then would not hold that edit. A browser ends a composition when its
   * text loses the focus; one that does not tell of it at once has it put in here, and its later end finds nothing.
   * The page is drawn before the edit goes on: the input method wrote into its elements, and an Undo that follows at once
   * would give React the paragraph it still believes is there. Taking the focus away and back is the one way a page has
   * to end a composition, so the host hears a blur and a focus with such an edit.
   */
  private settle() {
    const root = this.root
    if (!root || !this.composing) return
    flushSync(() => {
      root.blur()
      if (this.composing) this.endComposition(this.composedSoFar)
    })
    root.focus({ preventScroll: true })
  }

  private endComposition(text: string) {
    const sel = this.composing
    this.composing = null
    this.putBack?.()
    this.putBack = null
    if (!sel) return
    this.justComposed = text
    // always rebuild the paragraph: the IME mutated its DOM
    const again = this.takenBack ? newIn(this.host, sel, text) : null
    if (again) {
      opInsert(this.host, again.sel, again.text, { remount: true }, again.again)
      this.host.onTyped?.(ordered(this.host, sel)[0], text)
    } else {
      if (this.takenBack) this.host.clearPending?.()
      if (text) this.type(sel, text, { remount: true })
      else opInsert(this.host, sel, '', { remount: true })
    }
    setTimeout(() => (this.justComposed = ''), 0)
    this.host.composed?.()
  }

  private keyPressed(e: KeyboardEvent) {
    this.keepIn()
    if (!MODIFIER_KEYS.has(e.key)) this.press = null
    this.keyDown(e)
    // a key left to the browser may move the caret by itself (an arrow, a key the IME takes, Ctrl+E on a Mac): that is
    // the reader's doing. Not one that only holds a modifier, nor a command handled here (Ctrl+B leaves the selection
    // where it is; what changes it says so through `restore`).
    if (!MODIFIER_KEYS.has(e.key) && !e.defaultPrevented) this.acts++
  }

  private keyDown(e: KeyboardEvent) {
    if (e.isComposing || this.composing) return
    const k = keyOf(e)
    if (!this.gone() && this.floatKey(e, k)) return e.preventDefault()
    // Tab after an Escape that nothing else used is the browser's: the keyboard's way out of the text
    const leaves = e.key !== 'Escape' && this.out.takes(e)
    if (this.host.shortcut?.(e)) {
      e.preventDefault()
      return
    }
    if (e.key === 'Escape') return this.out.arm(!e.defaultPrevented)
    if (leaves) return
    if (repeatKey(e) && this.host.again) {
      e.preventDefault()
      this.host.again()
      return
    }
    if (cmd(e) && !e.altKey) {
      if (k === 'z') {
        e.preventDefault()
        if (e.shiftKey) this.host.redo()
        else this.host.undo()
        return
      }
      if (k === 'y') {
        e.preventDefault()
        if (this.host.again) this.host.again()
        else this.host.redo()
        return
      }
      if (k === 'a' && !e.shiftKey) {
        if (this.selectAll()) e.preventDefault()
        return
      }
      if (k === 'b' || k === 'i' || k === 'u') {
        e.preventDefault()
        this.host.toggle?.(k)
        return
      }
    }
    // Apple's text keys (Ctrl+A, E: the start and end of the line; F, B, N, P: as the arrows) are left to the browser,
    // which moves the caret: what is typed next goes where it shows it, not where an edit not drawn yet left it
    const text = isApple() && e.ctrlKey && !e.metaKey && !e.altKey && 'aefbnp'.includes(k)
    if (text) this.expected = null
    // a modified arrow or Tab is not the plain key
    const mod = e.metaKey || e.ctrlKey
    if (this.gone()) return this.leftKey(e, text)
    // (where the caret is going to be, not where the view still shows it: the letter typed before may not be drawn yet)
    const due = this.expected
    const at = NAV.has(e.key) || text ? this.live() : null
    if (NAV.has(e.key)) this.expected = null
    if (this.stepKey(e, at)) return e.preventDefault()
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !mod && !e.altKey) {
      this.pastEmpty(e.key === 'ArrowRight', e.shiftKey)
      const dir = e.key === 'ArrowRight' ? 'right' : 'left'
      if (this.pastFloats(dir, e.shiftKey, due) || this.pastStrips(dir, e.shiftKey, due)) return e.preventDefault()
    }
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !mod && !e.altKey && this.crossPart(e.key === 'ArrowRight' ? 1 : -1, e.shiftKey, due)) {
      e.preventDefault()
      return
    }
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft' || e.key === 'ArrowDown' || e.key === 'ArrowUp') && !mod && !e.altKey && this.crossCell(e.key, e.shiftKey, due)) {
      e.preventDefault()
      return
    }
    if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !mod && !e.shiftKey && !e.altKey) {
      if (at && collapsed(at) && this.host.arrow?.(at, e.key === 'ArrowRight' ? 1 : -1)) e.preventDefault()
      return
    }
    if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && !mod && !e.shiftKey && !e.altKey) {
      if (at && collapsed(at) && this.host.arrowLine?.(at, e.key === 'ArrowDown' ? 1 : -1)) e.preventDefault()
      return
    }
    if (e.key === 'Tab' && !mod) {
      e.preventDefault()
      const sel = this.live()
      if (!sel) return
      if (!this.host.tab?.(sel, e.shiftKey) && !e.shiftKey) this.type(sel, '\t')
    }
  }

  /**
   * A key while there is no caret (see `left`): one that would move it, Shift held or not, scrolls, and one that would
   * edit does nothing. The browser would make a caret of its own, far from where the reader is.
   */
  private leftKey(e: KeyboardEvent, textKey: boolean) {
    // (a button in the pages keeps its Enter)
    if (e.target !== this.root) return
    if (textKey || e.key === 'Tab' || e.key === 'Enter' || e.key === 'Backspace' || e.key === 'Delete') return e.preventDefault()
    // (Alt+arrows are the browser's history, Ctrl+PageDown its next tab)
    if (!NAV.has(e.key) || e.altKey || (cmd(e) && e.key.startsWith('Page'))) return
    e.preventDefault()
    const view = this.root!.closest('.de-scroll')
    if (!view) return
    const page = view.clientHeight * 0.9
    const by: Record<string, number> = { ArrowUp: -40, ArrowDown: 40, PageUp: -page, PageDown: page, Home: -view.scrollHeight, End: view.scrollHeight }
    view.scrollBy({ top: by[e.key] ?? 0, left: e.key === 'ArrowLeft' ? -40 : e.key === 'ArrowRight' ? 40 : 0 })
  }

  /**
   * An empty line holds a character of no width, and the browser stops the caret on both sides of it: an arrow goes on
   * from its far side, or the first press would show nothing. The end of the text before the empty line a line break
   * leaves is in that line too (a selection taken over the break ends there).
   */
  private pastEmpty(right: boolean, extend: boolean) {
    const root = this.root
    const s = root && selPoints(root)
    const at = s?.focusNode
    if (!root || !s || at?.nodeType !== 3 || !root.contains(at)) return
    let span = at.parentElement!
    if (!span.hasAttribute('data-empty')) {
      const run = span.closest('[data-o]')
      let end: Node | null = run
      while (end?.lastChild) end = end.lastChild
      // (a run may be drawn in several pieces, as code is: the last of them)
      const next = at === end && s.focusOffset === (at as Text).length ? run?.nextElementSibling : null
      if (!next?.hasAttribute('data-empty')) return
      span = next as HTMLElement
    }
    const line = span.firstChild!
    const o = right !== (getComputedStyle(span).direction === 'rtl') ? 1 : 0
    if ((at === line && s.focusOffset === o) || (!extend && (s.anchorNode !== at || s.anchorOffset !== s.focusOffset))) return
    if (extend) getSel(root)?.extend(line, o)
    else getSel(root)?.collapse(line, o)
  }

  /**
   * A left or right arrow beside a floating object, taken by hand. Its character takes no room, so a step over it would
   * leave the caret where it is seen: the caret goes past it and one character more. (Left to the browser, it also
   * stops twice there, or goes one too far at the start of a paragraph.)
   */
  private pastFloats(dir: 'left' | 'right', extend: boolean, due: Sel | null): boolean {
    const root = this.root
    const sel = root && this.host.floating && this.readSel()
    let p = sel && this.host.para(sel.f.pa)
    if (!sel || !p || (!extend && !collapsed(sel)) || (due && !sameSel(sel, due))) return false
    let { pa, o } = sel.f
    const floats = (at: number) => this.host.floating!(p!, at, pa)
    if (!floats(o) && !floats(o - 1)) return false
    const el = paraEl(root!, pa, o)
    const step = (dir === 'right') !== (!!el && getComputedStyle(el).direction === 'rtl') ? 1 : -1
    while (floats(step > 0 ? o : o - 1)) o += step
    if (o === (step > 0 ? plen(p.runs) : 0)) {
      let to = step > 0 ? this.host.next(pa) : this.host.prev(pa)
      while (to && this.host.unseen?.(to)) to = step > 0 ? this.host.next(to) : this.host.prev(to)
      p = to ? this.host.para(to) : undefined
      if (to && p) {
        ;[pa, o] = [to, step > 0 ? 0 : plen(p.runs)]
        while (floats(step > 0 ? o : o - 1)) o += step
        // (a paragraph of floats alone: the caret stands after them, where its line is)
        if (!o) o = step < 0 && plen(p.runs) ? plen(p.runs) : o
      }
    } else o = step > 0 ? nextBoundary(runsText(p.runs), o) : prevBoundary(runsText(p.runs), o)
    const next = extend ? { a: sel.a, f: { pa, o } } : caret({ pa, o })
    // (the key is taken: there is no step of the browser's to look after, see `keepIn`)
    this.step = null
    if (this.restore(next)) {
      this.host.moved?.(next)
      this.reveal()
    }
    return true
  }

  /**
   * The same over the edge of a paragraph whose lines go round something: what keeps that room free is the first thing in
   * it (`stripsOf`), and the browser's caret stops before that, at a place that is the start of the text all the same, and
   * goes neither back nor on from there. The caret goes to the end of the text before, or to the start of the text after.
   */
  private pastStrips(dir: 'left' | 'right', extend: boolean, due: Sel | null): boolean {
    const root = this.root
    const sel = root && this.readSel()
    const p = sel && this.host.para(sel.f.pa)
    if (!root || !sel || !p || (!extend && !collapsed(sel)) || (due && !sameSel(sel, due))) return false
    const el = paraEl(root, sel.f.pa, sel.f.o)
    if (!el) return false
    const step = (dir === 'right') !== (getComputedStyle(el).direction === 'rtl') ? 1 : -1
    if (sel.f.o !== (step > 0 ? plen(p.runs) : 0)) return false
    const strips = (x: Element) => !!x.querySelector(':scope > .de-wrap')
    if (step < 0 && !strips(el)) return false
    // (the one before or after in the order of the text, so into the last cell of a table before, and not into what takes
    // no place. The page has the parts of a row that a page end cuts cell by cell, page by page: that is another order.)
    let to: HTMLElement | undefined
    for (const x of root.querySelectorAll<HTMLElement>('[data-pa]')) {
      if (Math.sign(this.host.cmp(x.dataset.pa!, sel.f.pa)) !== step || x.classList.contains('de-gone') || (x.closest('tr') as HTMLTableRowElement | null)?.hidden) continue
      // (of one in parts: its first where the caret goes on, its last where it goes back)
      const c = to ? this.host.cmp(x.dataset.pa!, to.dataset.pa!) * step : -1
      if (c < 0 || (!c && step < 0)) to = x
    }
    const other = to && this.host.para(to.dataset.pa!)
    if (!to || !other || (step > 0 && !strips(to))) return false
    const f = { pa: to.dataset.pa!, o: step > 0 ? 0 : plen(other.runs) }
    const next = extend ? { a: sel.a, f } : caret(f)
    // (as in `pastFloats`)
    this.step = null
    if (this.restore(next)) {
      this.host.moved?.(next)
      this.reveal()
    }
    return true
  }

  /**
   * ArrowRight at the end of a part of a paragraph split across pages, ArrowLeft at the start of one (the other way round
   * in right-to-left text): the browser would move to the other part at the same offset (the caret seems stuck). The caret
   * moves one character into it instead, as over the end of a line. `extend`: Shift, the selection grows. `due`: the caret
   * of an edit still to be drawn; while the DOM caret is another, no move is reckoned from it.
   */
  private crossPart(dir: 1 | -1, extend: boolean, due: Sel | null): boolean {
    const root = this.root
    const s = root && selPoints(root)
    const el = s?.focusNode && (s.focusNode.nodeType === 1 ? (s.focusNode as Element) : s.focusNode.parentElement)?.closest<HTMLElement>('[data-pa]')
    if (!root || !el || !root.contains(el) || (el.dataset.from === undefined && el.dataset.to === undefined)) return false
    const sel = this.readSel()
    const p = sel && this.host.para(sel.f.pa)
    if (!sel || !p || (!extend && !collapsed(sel)) || (due && !sameSel(sel, due))) return false
    const [from, to] = partOf(el)
    const text = runsText(p.runs)
    if (getComputedStyle(el).direction === 'rtl') dir = dir > 0 ? -1 : 1
    let o: number
    if (dir === 1 && to !== Infinity && sel.f.o >= to) o = nextBoundary(text, to)
    else if (dir === -1 && from > 0 && sel.f.o <= from) o = prevBoundary(text, from)
    else return false
    const f = { pa: sel.f.pa, o }
    const next = extend ? { a: sel.a, f } : caret(f)
    if (!this.restore(next)) return false
    this.host.moved?.(next)
    this.reveal()
    return true
  }

  /** the view scrolls to a caret put by hand (the browser does that for one it moves itself) */
  private reveal() {
    const root = this.root
    const n = root && getSel(root)?.focusNode
    if (!root || !n) return
    const box = caretBox(n, getSel(root)!.focusOffset)
    let sc = root.parentElement
    while (sc && !/(auto|scroll)/.test(getComputedStyle(sc).overflowY)) sc = sc.parentElement
    const view = sc?.getBoundingClientRect()
    if (!sc || !view || box.bottom <= box.top) return
    if (box.bottom > view.bottom - 8) sc.scrollTop += box.bottom - view.bottom + 48
    else if (box.top < view.top + 8) sc.scrollTop -= view.top - box.top + 48
  }

  /** where across the page an up / down arrow taken by hand was going, and the caret it left there */
  private goal: { x: number; at: Pos } | null = null

  /**
   * Where the line above a place is in the part of its paragraph on the page before, and ArrowUp has to be taken by hand:
   * that part, else null. The browser stops on no line of a text that ends with a line break at the end of its element, and
   * goes on above all of them.
   */
  private partAbove(at: [Node, number] | null): HTMLElement | null {
    const el = paraOf(at?.[0])
    const from = el ? partOf(el)[0] : 0
    const text = from > 0 ? runsText(this.host.para(el!.dataset.pa!)?.runs ?? []).slice(0, from) : ''
    if (!at || !text.endsWith('\n')) return null
    const part = paraEl(this.root!, el!.dataset.pa!, from, true)
    let end: Node | null = part
    while (end?.lastChild) end = end.lastChild
    // (a break alone in its text: it stops at the end of the text before)
    if (end?.textContent === '\n' && !text.endsWith('\n\n')) return null
    const box = caretBox(...at)
    return (box.top + box.bottom) / 2 > onLine(el!, true, box.left).bottom + 1 ? null : part
  }

  /**
   * The arrows in a table row cut by a page end. The parts of the row stand one after the other in the DOM (cell A, cell
   * B; on the next page cell A, cell B again), which is not the order of the text: the browser would go from one cell
   * into another. So at the edge of what a part shows of a cell the caret goes where the text goes on: down and up to the
   * cell's other part, else the row below or above, at the same place across; right and left to the next character. So it
   * is with ArrowUp over a page end in the text of the body, where the browser does not (`partAbove`).
   */
  private crossCell(key: 'ArrowUp' | 'ArrowDown' | 'ArrowLeft' | 'ArrowRight', extend: boolean, due: Sel | null): boolean {
    const root = this.root
    // (a plain up or down arrow with a selection goes from the end it points to: there first, then as from a caret)
    if (root && !extend && (key === 'ArrowUp' || key === 'ArrowDown')) {
      const sel = this.readSel()
      const rows = Array.from(root.querySelectorAll<HTMLElement>('tr[data-tr]'), (tr) => tr.dataset.tr)
      const to = sel && ordered(this.host, sel)[key === 'ArrowDown' ? 1 : 0]
      if (to && !collapsed(sel) && (!due || sameSel(sel, due)) && (new Set(rows).size < rows.length || (key === 'ArrowUp' && this.partAbove(domFromPos(root, to))))) {
        const end = caret(to)
        if (this.restore(end)) {
          this.host.moved?.(end)
          due = null
        }
      }
    }
    const s = root && selPoints(root)
    const node = s?.focusNode
    const el = node && (node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest<HTMLElement>('[data-pa]')
    if (!root || !s || !node || !el || !root.contains(el)) return false
    const sel = this.readSel()
    const para = sel && this.host.para(sel.f.pa)
    if (!sel || !para || (!extend && !collapsed(sel)) || (due && !sameSel(sel, due))) return false
    const path = sel.f.pa.split('.').map(Number)
    if (path.length !== 4 && path.length !== 1) return false
    const vertical = key === 'ArrowUp' || key === 'ArrowDown'
    const dir = vertical ? (key === 'ArrowDown' ? 1 : -1) : (key === 'ArrowRight') !== (getComputedStyle(el).direction === 'rtl') ? 1 : -1
    // (not into what takes no place: a hidden paragraph, a hidden row)
    const there = (x: Element) => !x.classList.contains('de-gone') && !(x.closest('tr') as HTMLTableRowElement | null)?.hidden
    const rowParts = (bi: number, ri: number) => [...root.querySelectorAll<HTMLTableRowElement>(`tr[data-tr="${bi}.${ri}"]`)]
    // (what turned text or a row of exact height stands in is between the cell and its paragraphs)
    const textIn = (td: Element) => [...td.querySelectorAll<HTMLElement>(':scope > [data-pa], :scope > .de-turn > [data-pa], :scope > .de-cut > [data-pa]')].filter(there)
    const [bi, ri, ci] = path
    const inTable = path.length === 4
    /** the row next to here in the direction of the arrow: of the body, only upwards into the table before */
    let row = inTable ? ri + dir : -1
    let table = bi
    const [from, to] = partOf(el)
    const above = !inTable && key === 'ArrowUp' ? this.partAbove([node, s.focusOffset]) : null
    if (!inTable) {
      // (above what goes on of a paragraph is its part before, not the table)
      if (dir > 0 || (from > 0 && !above)) return false
      table = bi - 1
      row = root.querySelectorAll(`tr[data-tr^="${table}."]`).length - 1
      while (row >= 0 && !rowParts(table, row).length) row--
    }
    if (!above && !(rowParts(table, row).length > 1 || (inTable && rowParts(bi, ri).length > 1))) return false

    // at the edge of what stands here? Up and down within a cell of a cut row, at the edge of the paragraph already:
    // the browser does not stop at one without text, and goes on into the other cell
    const mine = inTable ? textIn(el.closest('td')!) : [el]
    if (el !== mine[dir > 0 ? mine.length - 1 : 0]) {
      let beside = dir > 0 ? el.nextElementSibling : el.previousElementSibling
      while (beside && !there(beside)) beside = dir > 0 ? beside.nextElementSibling : beside.previousElementSibling
      if (!vertical || rowParts(bi, ri).length < 2 || beside !== mine[mine.indexOf(el) + dir]) return false
    }
    let x = 0
    // (a part that ends with a line break: before it is the end of the last line, and the browser goes on from there)
    const broken = !vertical && dir > 0 && to !== Infinity && sel.f.o === to - 1 && runsText(para.runs)[to - 1] === '\n'
    if (vertical) {
      const box = caretBox(node, s.focusOffset)
      x = this.goal && !extend && this.goal.at.pa === sel.f.pa && this.goal.at.o === sel.f.o ? this.goal.x : box.left
      const edge = onLine(el, dir < 0, x)
      const mid = (box.top + box.bottom) / 2
      if (mid < edge.top - 1 || mid > edge.bottom + 1) return false
    } else if (!broken && (dir > 0 ? to !== Infinity || sel.f.o < plen(para.runs) : from > 0 || sel.f.o > 0)) return false

    /** the paragraphs of a cell, over the parts of its row, in the order of the text */
    const cell = (t: number, r: number, c: number) => rowParts(t, r).flatMap((tr) => textIn(tr.querySelector(`:scope > td[data-ci="${c}"]`) ?? tr.ownerDocument.createElement('td')))
    const end = (list: HTMLElement[]) => list[dir > 0 ? 0 : list.length - 1]
    let target = above ?? undefined
    if (inTable) {
      const own = cell(bi, ri, ci)
      target = own[own.indexOf(el) + dir]
      for (let c = ci + dir; !target && !vertical && c >= 0 && rowParts(bi, ri).some((tr) => tr.querySelector(`:scope > td[data-ci="${c}"]`)); c += dir) target = end(cell(bi, ri, c))
    }
    for (let r = row; !target && r >= 0 && rowParts(table, r).length; r += dir) {
      const parts = rowParts(table, r)
      if (dir < 0) parts.reverse()
      const tds = parts.flatMap((tr) => [...tr.querySelectorAll<HTMLTableCellElement>(':scope > td[data-ci]')].filter((td) => textIn(td).length))
      if (!vertical) {
        const all = tds.map((td) => Number(td.dataset.ci))
        if (all.length) target = end(cell(table, r, dir > 0 ? Math.min(...all) : Math.max(...all)))
        continue
      }
      const under = tds.find((td) => {
        const box = td.getBoundingClientRect()
        return x >= box.left && x < box.right
      })
      const td = under ?? tds[0]
      if (td) target = end(textIn(td))
    }
    // out of the table: the paragraph of the body beside it
    if (!target && inTable) target = end([...root.querySelectorAll<HTMLElement>(`.de-page-inner [data-pa="${bi + dir}"]`)])
    if (!target && !broken) return false

    let f: Pos
    if (broken) f = { pa: sel.f.pa, o: to }
    else if (vertical) {
      const found = onLine(target!, dir > 0, x)
      getSel(root)?.collapse(found.node, found.offset)
      const read = this.readSel()
      if (!read) return false
      f = read.f
    } else {
      const other = this.host.para(target!.dataset.pa!)
      if (!other) return false
      f = { pa: target!.dataset.pa!, o: dir > 0 ? 0 : plen(other.runs) }
    }
    const next = extend ? { a: sel.a, f } : caret(f)
    if (!this.restore(next)) return false
    this.goal = vertical ? { x, at: f } : null
    this.host.moved?.(next)
    this.reveal()
    return true
  }

  /** a click moves the caret: what an edit asked for no longer holds */
  /** when the mouse was last pressed in the text (ms) */
  private pressed = -1e9

  private onMouseDown = (e?: MouseEvent) => {
    // (not the press that opens a menu over the selection)
    if (!e?.button) this.whole = null
    this.acts++
    this.out.arm(false)
    this.expected = null
    this.pressed = performance.now()
    if (!e || this.leave(e)) return
    const t = e.target as Element
    const at: [number, number] = [e.clientX, e.clientY]
    const own = paraOf(t)
    // (not one on a picture, or on the text of a text box, which is only shown: that is not the paragraph it stands in)
    const inText = !e.button && (!own || this.takes(own)) && !t.closest('[data-drawn]')
    const { chosen } = this
    const now = chosen && this.live()
    if (!e.shiftKey && !e.button) this.chosen = null
    const pa = e.shiftKey ? (now && sameSel(now, chosen!.sel) ? chosen!.pa : undefined) : e.detail > 2 ? own?.dataset.pa : undefined
    const para = inText ? pa : undefined
    if (this.seen && !this.seen.isConnected) this.seen = null
    if (!this.host.goTo) {
      this.press = para === undefined ? null : { to: at, clicks: e.detail, fresh: true, off: false, by: e, para }
      if (!this.held) this.pressOver(this.press)
      return
    }
    // (Shift+click with no caret: the browser would select from its own, at the top of the pages shown)
    if (this.gone() && e.shiftKey && !e.button) {
      e.preventDefault()
      const at = posAtPoint(this.root!, e.clientX, e.clientY)
      if (at && this.restore(caret(at))) this.host.moved?.(caret(at))
      return
    }
    const area = !!t.closest('.de-hf-zone')
    // (Shift: the selection grows from where it began)
    const base = !e.button && !e.shiftKey && (area || !own) ? placeBeside(this.root!, ...at, this.takes)?.pos : undefined
    // (beside the page itself, or between two: a drag from there selects nothing that a letter would replace, as before)
    const off = !e.button && !e.shiftKey && !t.closest('.de-page')
    // (in a header or footer the browser leaves the selection where it was: that says nothing of the press)
    const press = { to: at, base, clicks: e.detail, fresh: !area, off, by: e, para }
    this.press = press
    // (after a tap the button is up already)
    if (!this.held) this.pressOver(press)
    if (!area || e.button) return
    const from = e.shiftKey ? this.live()?.a : base
    // the browser leaves the selection as it is on a press in the header or the footer
    setTimeout(() => {
      const end = this.press === press && !e.defaultPrevented && this.root && !this.activeHost() && placeBeside(this.root, ...press.to, this.takes)
      if (end) this.put(from ?? end.pos, end)
    })
  }

  /** a long press opens the menu without a mouse press */
  private onMenu = (e: MouseEvent) => void this.leave(e)

  /**
   * A press on an object of a header or footer, which is not edited here: the text is left without a selection, also a
   * remembered one, so that no key and no command acts at a place the reader does not see. The keyboard stays with the
   * text, for Undo, Save and Find.
   */
  private leave(e: MouseEvent): boolean {
    const root = this.root
    if (!root || !this.host.goTo || !onDrawn(e.target as Element, e.clientX, e.clientY)) return false
    e.preventDefault()
    // (what an input method composes is put in first, where it was typed)
    if (this.composing) root.blur()
    // (focus gives the text a caret of its own: taken away after it)
    root.focus({ preventScroll: true })
    this.clearSelection()
    getSel(root)?.removeAllRanges()
    this.left = true
    // (a long press comes without a mouse press: the one before it says nothing any more)
    this.press = null
    this.step = null
    // (nor does an edit still to be drawn put a caret back)
    this.host.moved?.(null)
    this.host.onSelection?.(null)
    return true
  }

  private onPressAnywhere = () => {
    this.step = null
    this.press = null
  }

  /** the selection is dragged on: an end that is beside the text is put in it before the browser draws that */
  private onMouseMove = (e: MouseEvent) => {
    if (!this.press || !this.held) return
    this.press.to = [e.clientX, e.clientY]
    requestAnimationFrame(() => this.held && this.keepIn())
  }

  /**
   * The browser's own select-all (the selection menu of a phone, Edit > Select All), which no key press tells of.
   * Chromium and WebKit announce it on the editing root itself; a selection made with the keys starts at the node the
   * caret is in, and one dragged from beside the pages has the pointer down. Left to the browser it ends on a page
   * element, or nowhere when the page has a header (see `selectAll`), and an edit then went to the caret before it.
   */
  private onSelectStart = (e: Event) => {
    if (e.target !== this.root || this.held || this.composing) return
    if (this.selectAll()) e.preventDefault()
  }

  /**
   * The focus is back in the text without a place for the caret: it was in a field of a dialog (which took the
   * selection with it), or a script gave it back. The caret returns to where it last was, so that what is typed next
   * lands there. Not when a press of the mouse brings the focus: the caret goes where it was pressed.
   */
  private onFocus = () => {
    this.out.arm(false)
    if (performance.now() - this.pressed < 100 || this.composing || this.override || !this.lastSel || this.readSel()) return
    this.restore(this.lastSel, false)
  }

  /** the selection being dragged, from dragstart to the drop or the end of the drag */
  private dragged: Sel | null = null

  private onDragStart = (e: DragEvent) => {
    const sel = this.live()
    this.dragged = sel && !collapsed(sel) ? sel : null
    if (sel && e.dataTransfer) this.host.drag?.(sel, e.dataTransfer)
  }

  private onDragEnd = () => {
    this.dragged = null
  }

  /**
   * What was dragged from this text is moved here, in one step. The browser's own way is two edits, a deletion and an
   * insertion, the second at a place read after the first redrew the text, and sometimes only the first: not taken.
   * A drop from elsewhere is left to it (an `insertFromDrop`, a paste at the point), but in a shadow root: Chrome tells
   * the host element of that one, not this text, and would write into the page alone.
   */
  private drop(e: DragEvent) {
    const src = this.dragged
    this.dragged = null
    // (a file dropped is not put in here either, but is left to whoever opens files: see `beforeinput`)
    if (this.gone() && !e.dataTransfer?.types.includes('Files')) return e.preventDefault()
    const { root } = this
    if (!root || (!src && (root.getRootNode() === root.ownerDocument || !e.dataTransfer || e.dataTransfer.types.includes('Files')))) return
    e.preventDefault()
    // (a drop on what is not edited here, a header, a text box, a table in a cell: nothing, as the browser has it)
    const shut = (e.target as Element).closest?.('[contenteditable=false]')
    if (shut && shut !== root && root.contains(shut) && (shut.querySelector('p, table') || !shut.closest('[data-pa]'))) return
    const to = posAtPoint(root, e.clientX, e.clientY)
    if (!to) return
    const mac = /Mac|iPhone|iPad/.test(navigator.platform)
    if (src) return this.move(src, to, mac ? e.altKey : e.ctrlKey)
    let at: Sel | null = caret(to)
    if (this.composing) {
      const after = this.carry(at)
      this.settle()
      at = after() ?? this.live()
    }
    root.focus({ preventScroll: true })
    if (at) this.takeIn(at, e.dataTransfer)
  }

  /** puts in what was pasted, or dropped from elsewhere */
  private takeIn(at: Sel, data: DataTransfer | null, plain?: string | null) {
    if (data && this.host.pasteRich?.(at, data)) return
    const text = data?.getData('text/plain') ?? plain ?? ''
    if (text) opInsert(this.host, at, text)
  }

  /** moves (`copy`: copies) the selection `src` to `to`; into itself, nothing */
  private move(src: Sel, to: Pos, copy: boolean) {
    const h = this.host
    const [s, e] = ordered(h, src)
    const past = (a: Pos, b: Pos) => h.cmp(a.pa, b.pa) || a.o - b.o
    // (the paragraph itself, not its address: taking the source out moves those)
    const target = h.para(to.pa)
    if (!target || (h.within?.(src, to.pa) ?? (past(to, s) >= 0 && past(to, e) <= 0))) return
    if (h.removable && !h.removable(src)) copy = true
    const data = new DataTransfer()
    const carried = h.carry ? h.carry(src, data, copy) : !!h.copy?.(src, data, false)
    if (h.carry && !carried) return
    const lines = (h.span(s.pa, e.pa) ?? []).map((pa) => sliceRuns(h.para(pa)!.runs, pa === s.pa ? s.o : 0, pa === e.pa ? e.o : plen(h.para(pa)!.runs)))
    const put = (at: Pos) => {
      const p = h.para(at.pa)
      if (p && h.keepsLines?.(p)) opInsert(h, caret(at), data.getData('text/plain'))
      else if (!(carried && h.pasteRich?.(caret(at), data)) && lines.length) opInsertRuns(h, caret(at), lines)
    }
    const rest = h.joined?.(src) ?? s
    const take = () => (h.remove ? h.remove(src) : opDelete(h, src))
    let lost = false
    const step = () => {
      const after = past(to, e) > 0
      if (copy) return put(to)
      // (what comes before the source is unmoved by taking it out; so is the source by what goes in after it, which is
      // the order where what is taken out stays, marked deleted: nothing moves up there)
      if (after && h.tracks?.()) return void (put(to), take())
      take()
      if (!after) return put(to)
      // what stood after the source moved up
      if (to.pa === e.pa) return put({ pa: rest.pa, o: rest.o + to.o - e.o })
      const pa = h.find?.(target)
      if (pa !== undefined) return put({ pa, o: to.o })
      // (nowhere to put it: it is not taken out either)
      lost = true
    }
    if (h.together) h.together(step)
    else step()
    // (nothing happened: there is nothing to bring back either)
    if (lost) h.undo(), h.dropRedo?.()
  }

  private onPaste = (e: ClipboardEvent) => {
    if (this.gone()) e.preventDefault()
  }

  private copy(e: ClipboardEvent) {
    if (this.gone() && e.type === 'cut') return e.preventDefault()
    if (e.type === 'cut') this.settle()
    const sel = this.live()
    if (!e.clipboardData || !sel || collapsed(sel)) return
    if (this.host.copy?.(sel, e.clipboardData, e.type === 'cut')) e.preventDefault()
  }

  private onSelChange = () => {
    this.keepIn()
    // (at once, not in the frame: moved away and back to the same ends, a select-all is not one again)
    const at = this.whole && this.readSel()
    if (at && !sameSel(at, this.whole!)) this.whole = null
    if (this.raf) return
    this.raf = requestAnimationFrame(() => {
      this.raf = 0
      const dom = this.readSel()
      const control = this.activeHost()
      const ov = this.override
      const active = (this.root?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement
      // select all stays until the selection moves somewhere else (losing it to a re-render keeps it, like lastSel)
      if (ov && ((control && !!this.formatTarget) || (dom ? sameSel(dom, ov.dom) : this.root === active))) {
        this.formatTarget = ov.model
        this.host.onSelection?.(ov.model)
        return
      }
      this.override = null
      const s = control ? this.formatSelection() : dom
      if (s && this.expected && sameSel(s, this.expected)) this.expected = null
      if (s && !this.expected) this.lastSel = s
      this.formatTarget = this.expected ?? s
      // (an input method moves the caret with what it composes, which is put in only at its end)
      if (!this.composing) caretAt(this.host, this.expected ?? s)
      this.host.onSelection?.(this.expected ?? s)
    })
  }
}
