/**
 * What a save of an HTML file must not lose, whatever was edited: the comments, the scripts, what is not shown, and the
 * elements that say more than how text looks. A save writes the source it changed and checks it with this, so that a
 * fault of the writer is told of, or written another way, and never silent (see plainmerge.ts).
 */
import type { LElement } from './html'
import { hiddenBy } from './htmlcss'
import { safeHref } from './url'

/** elements whose whole source is to stay as it is */
const WHOLE = new Set(['SCRIPT', 'STYLE', 'TITLE', 'META', 'LINK', 'NOSCRIPT', 'TEMPLATE', 'IFRAME'])
/** elements that are something even without an attribute */
const THINGS = new Set(['FORM', 'FIELDSET', 'SELECT', 'OPTION', 'INPUT', 'TEXTAREA', 'BUTTON', 'LABEL', 'DETAILS', 'SUMMARY', 'IFRAME', 'SVG', 'VIDEO', 'AUDIO', 'OBJECT', 'CANVAS', 'HR'])
/** of them, those that hold no text of their own: they go with no text */
const CONTROLS = new Set(['FORM', 'FIELDSET', 'SELECT', 'INPUT', 'TEXTAREA', 'BUTTON', 'IFRAME', 'SVG', 'VIDEO', 'AUDIO', 'OBJECT', 'CANVAS'])
/** elements that are how text looks, when their attributes say only that */
const LOOKS = new Set(['B', 'STRONG', 'I', 'EM', 'U', 'INS', 'S', 'STRIKE', 'DEL', 'SUP', 'SUB', 'SPAN', 'FONT', 'CODE', 'KBD'])
/** what an edit changes */
const EDITED = new Set(['style', 'align', 'dir', 'colspan', 'rowspan', 'start', 'value', 'href', 'color', 'face'])

const ATTR = /([^\s"'<>/=]+)(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+))?/g

/** of a picture, what its commands change too: its text, its size, and the files it is shown from */
const PICTURE_EDITED = new Set(['alt', 'src', 'srcset', 'sizes', 'width', 'height'])

/** what tells an element of its kind: its attributes, but those an edit changes. '': nothing to keep */
function signature(src: string, el: LElement): string {
  // (a line break is content, edited as text is; a link goes when it is taken off)
  if (el.tagName === 'BR' || el.tagName === 'BODY' || el.tagName === 'HTML') return ''
  const picture = el.tagName === 'IMG'
  const attrs: string[] = []
  for (const m of src.slice(el.from + el.tagName.length + 1, el.inner).matchAll(ATTR)) {
    const name = m[1].toLowerCase()
    if (!EDITED.has(name) && !(picture && PICTURE_EDITED.has(name))) attrs.push(m[0])
  }
  if (picture) return attrs.length ? `<img ${attrs.sort().join(' ')}>` : ''
  if (THINGS.has(el.tagName)) return `<${el.tagName.toLowerCase()} ${attrs.sort().join(' ')}>`
  if (!attrs.length) return ''
  // (a link's other attributes are asked for while its address is in the document: see `items`)
  if (el.tagName === 'A' && el.getAttribute('href') !== null) return `<a ${attrs.sort().join(' ')} to ${el.getAttribute('href')!.trim()}>`
  // (the tag's name may change: a paragraph made a heading, a `<q>` whose marks are text now a `<span>`)
  return `<${LOOKS.has(el.tagName) ? el.tagName.toLowerCase() : el.tagName === 'Q' ? 'span' : ''} ${attrs.sort().join(' ')}>`
}

/** what of the source a paragraph of the file is: where it stands, and whether it is still in the document */
export interface KeptPara {
  el: LElement
  /** its text is in the document */
  alive: boolean
  /** and is an item of a list there */
  item: boolean
}

interface Item {
  key: string
  /** how it is named when it is not there */
  name: string
}

/** the comments, the scripts and hidden parts, and the signatures of the elements of `src` */
function items(src: string, root: LElement, skip: (from: number) => boolean, paras: Map<LElement, number>, unwrapped: Set<number>, links: Set<string>, pictures: Set<number>): Item[] {
  const out: Item[] = []
  const hidden = hiddenBy(sheetsOf(root))
  for (const m of src.matchAll(/<!--[\s\S]*?(?:-->|$)/g)) if (!skip(m.index)) out.push({ key: m[0], name: cut(m[0]) })
  const todo: [LElement, boolean][] = [[root, false]]
  while (todo.length) {
    const [el, dead] = todo.pop()!
    for (const k of el.childNodes) {
      if (k.nodeType !== 1) continue
      const child = k as LElement
      if (child.from < 0 || skip(child.from)) continue
      if (WHOLE.has(child.tagName) || (child.tagName !== 'HEAD' && hidden(child))) {
        const all = src.slice(child.from, child.to).trimEnd()
        out.push({ key: all, name: cut(all) })
        continue
      }
      const flags = paras.get(child)
      // (every paragraph it holds is gone: it may go with them)
      const gone = flags !== undefined && !(flags & ALIVE)
      // (a link taken off, or given another address, is an edit)
      const unlinked = child.tagName === 'A' && child.getAttribute('href') !== null && !links.has(safeHref(child.getAttribute('href')!.trim()) ?? '')
      const key = unwrapped.has(child.from) || unlinked ? '' : signature(src, child)
      // (a list none of whose items is one any more goes)
      // (what holds no text goes with no text)
      // (a picture is content, deleted as text is: what it says of itself is asked for while it is in the document)
      const asked = child.tagName === 'IMG' ? pictures.has(child.from) : (!dead && !gone) || CONTROLS.has(child.tagName) || (flags === undefined && !hasText(child))
      // (a picture's tag begins with its bytes: it is named by what else it says)
      if (key && asked && !((child.tagName === 'UL' || child.tagName === 'OL') && flags !== undefined && !(flags & ITEM))) out.push({ key, name: cut(child.tagName === 'IMG' ? key : src.slice(child.from, child.inner)) })
      todo.push([child, dead || gone])
    }
  }
  return out
}

/** whether the element holds any text */
function hasText(el: LElement): boolean {
  return el.childNodes.some((k) => (k.nodeType === 3 ? /[^ \t\r\n\f]/.test(k.textContent!) : hasText(k as LElement)))
}

const cut = (s: string) => (s.length <= 40 ? s : s.slice(0, 40) + '…')

function sheetsOf(root: LElement): string[] {
  const out: string[] = []
  const todo = [root]
  while (todo.length) {
    const el = todo.pop()!
    if (el.tagName === 'STYLE') out.push(el.css ?? '')
    else for (let k = el.childNodes.length - 1; k >= 0; k--) if (el.childNodes[k].nodeType === 1) todo.push(el.childNodes[k] as LElement)
  }
  return out
}

const HELD = 1
const ALIVE = 2
const ITEM = 4

/**
 * What of `source` is not in `text` (`written`: as it parses), which was written from it: by name. `removed`: the stretches of the source the edit
 * removed on purpose (deleted rows, columns and tables), in any order; `unwrapped`: where rows and cells begin that are
 * taken out, a merge's too: their own tags go; `links`: the addresses the document has; `pictures`: where the pictures
 * of the source that the document still has begin.
 */
export function missing(source: string, root: LElement, text: string, written: LElement, paras: KeptPara[], removed: [number, number][], unwrapped: Set<number>, links: Set<string>, pictures: Set<number>): string[] {
  const flags = new Map<LElement, number>()
  for (const p of paras) {
    const bits = HELD | (p.alive ? ALIVE : 0) | (p.item ? ITEM : 0)
    for (let el: LElement | undefined = p.el; el && el.from >= 0; el = el.parent) {
      const had = flags.get(el) ?? 0
      if ((had | bits) === had) break
      flags.set(el, had | bits)
    }
  }
  const stretches: [number, number][] = []
  for (const [a, b] of [...removed].sort((x, y) => x[0] - y[0])) {
    const last = stretches[stretches.length - 1]
    if (last && a <= last[1]) last[1] = Math.max(last[1], b)
    else stretches.push([a, b])
  }
  const skip = (at: number) => {
    let lo = 0
    let hi = stretches.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (stretches[mid][1] <= at) lo = mid + 1
      else hi = mid
    }
    return lo < stretches.length && stretches[lo][0] <= at
  }
  const want = items(source, root, skip, flags, unwrapped, links, pictures)
  if (!want.length) return []
  // (all the written file has, whatever it holds: nothing of it is let off)
  const have = new Map<string, number>()
  const count = (key: string) => key && have.set(key, (have.get(key) ?? 0) + 1)
  for (const m of text.matchAll(/<!--[\s\S]*?(?:-->|$)/g)) count(m[0])
  const hidden = hiddenBy(sheetsOf(written))
  const todo: LElement[] = [written]
  while (todo.length) {
    for (const k of todo.pop()!.childNodes) {
      if (k.nodeType !== 1) continue
      const child = k as LElement
      if (WHOLE.has(child.tagName) || (child.tagName !== 'HEAD' && hidden(child))) count(text.slice(child.from, child.to).trimEnd())
      else {
        count(signature(text, child))
        todo.push(child)
      }
    }
  }
  const out: string[] = []
  for (const x of want) {
    const n = have.get(x.key)
    if (n) have.set(x.key, n - 1)
    else out.push(x.name)
  }
  return out
}
