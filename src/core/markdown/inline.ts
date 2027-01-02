/**
 * The text of a block → inline nodes, by the algorithm of the CommonMark spec (appendix "A parsing strategy"): one
 * scan from left to right, a stack of delimiter runs for emphasis (and GitHub's strikethrough) and a stack of
 * brackets for links and pictures. Code spans, autolinks and HTML tags are read as they are met, so they bind
 * tighter than both. TeX math and GitHub's bare links are found before the scan, and taken whole when it reaches them.
 *
 * Every part of it reads the text a bounded number of times, whatever it holds.
 */
import { findMath } from '../math/scan'
import { namedReference } from './entities'
import type { Construct, Inline, NoteText } from './tree'

export interface Reference {
  href: string
  title?: string
  /** how many characters a use writes of the two, once counted */
  size?: number
}

export const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** an address as an attribute has it: what a URL cannot hold percent-encoded, `%xx` already there kept */
export function encodeUrl(url: string): string {
  let from = 0
  let to = url.length
  while (from < to && url.charCodeAt(from) <= 32) from++
  while (to > from && url.charCodeAt(to - 1) <= 32) to--
  const s = url.slice(from, to).replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '\ufffd')
  // (the brackets of an IPv6 host stay)
  const host = /^[a-z][a-z0-9+.-]*:\/\/\[[0-9a-f:.]+\]/i.exec(s)?.[0] ?? ''
  return host + s.slice(host.length).replace(/%[0-9a-f]{2}|[^a-z0-9;/?:@&=+$,\-_.!~*'()#%]+|%/gi, (m) => (m.length === 3 && m[0] === '%' ? m : encodeURIComponent(m)))
}

/** the link definitions of a document, and how much more their uses may write of them */
export interface References {
  defs: Map<string, Reference>
  /**
   * Characters of addresses and titles, as they are written, that the uses may still take (cmark has such a limit): a
   * long definition used many times made a page as large as their product. A use that does not fit is text.
   */
  left: number
  /** the footnotes defined, by their label with its `^`: what is read as a mark of one */
  notes?: Map<string, NoteText>
}

/** `[^label]`, what a footnote's mark is written as */
export const NOTE_MARK = /^\[(\^[^\]\s]{1,200})\]/

const PUNCTUATION = '!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~'
const isEscapable = (c: string | undefined) => !!c && PUNCTUATION.includes(c)
const isSpaceOrTab = (c: string | undefined) => c === ' ' || c === '\t'

/** an attribute's value as HTML reads it: its character references */
export const unescapeAttribute = (s: string): string => (s.includes('&') ? s.replace(/&(?:#\w+|\w+);/g, (m) => reference(m, 0)?.text ?? m) : s)

const ENTITY = /&(?:#[xX]([0-9a-fA-F]{1,6})|#([0-9]{1,7})|([a-zA-Z][a-zA-Z0-9]{1,31}));/y

/** the character reference that starts at `i`: what it stands for and where it ends */
function reference(s: string, i: number): { text: string; end: number } | null {
  ENTITY.lastIndex = i
  const m = ENTITY.exec(s)
  if (!m) return null
  let text: string | undefined
  if (m[3]) text = namedReference(m[3])
  else {
    const cp = m[1] ? parseInt(m[1], 16) : parseInt(m[2], 10)
    text = cp > 0 && cp <= 0x10ffff && (cp < 0xd800 || cp > 0xdfff) ? String.fromCodePoint(cp) : '\ufffd'
  }
  return text === undefined ? null : { text, end: ENTITY.lastIndex }
}

/** an address, a title or an info string as meant: backslash escapes and character references read */
export function unescapeText(s: string): string {
  if (!/[\\&]/.test(s)) return s
  let out = ''
  let last = 0
  for (let i = 0; i < s.length; i++) {
    if (s[i] === '\\' && isEscapable(s[i + 1])) {
      out += s.slice(last, i)
      last = ++i
    } else if (s[i] === '&') {
      const r = reference(s, i)
      if (!r) continue
      out += s.slice(last, i) + r.text
      last = r.end
      i = r.end - 1
    }
  }
  return out + s.slice(last)
}

// ---------------------------------------------------------------- the parts of a link (and of a definition)

/** a link label, as two are compared: white space collapsed, case folded */
export const normalizeLabel = (s: string) => s.replace(/^[ \t\n]+|[ \t\n]+$/g, '').replace(/[ \t\n]+/g, ' ').toLowerCase().toUpperCase()

/** where the label `[…]` that starts at `i` ends (after its `]`), or -1: no brackets in it, 999 characters at most */
export function labelEnd(s: string, i: number): number {
  if (s[i] !== '[') return -1
  for (let j = i + 1; j < s.length && j <= i + 1000; j++) {
    if (s[j] === ']') return j + 1
    if (s[j] === '[') return -1
    if (s[j] === '\\') j++
  }
  return -1
}

/**
 * Parentheses inside one another in an address, at most (as cmark has it): without a limit, each `[a](` of a long run
 * of them read to its end.
 */
const MAX_PARENS = 32

/** the address that starts at `i`, `<…>` or without spaces and with its parentheses in pairs */
export function destination(s: string, i: number): { url: string; end: number } | null {
  if (s[i] === '<') {
    for (let j = i + 1; j < s.length; j++) {
      const c = s[j]
      if (c === '>') return { url: s.slice(i + 1, j), end: j + 1 }
      if (c === '<' || c === '\n') return null
      if (c === '\\' && isEscapable(s[j + 1])) j++
    }
    return null
  }
  let depth = 0
  let j = i
  for (; j < s.length; j++) {
    const c = s[j]
    if (c <= ' ' || c === '\x7f') break
    if (c === '\\' && isEscapable(s[j + 1])) j++
    else if (c === '(') {
      if (++depth > MAX_PARENS) return null
    } else if (c === ')') {
      if (!depth) break
      depth--
    }
  }
  return depth ? null : { url: s.slice(i, j), end: j }
}

/** the title `"…"`, `'…'` or `(…)` that starts at `i` */
export function linkTitle(s: string, i: number): { title: string; end: number } | null {
  const q = s[i]
  if (q !== '"' && q !== "'" && q !== '(') return null
  const close = q === '(' ? ')' : q
  for (let j = i + 1; j < s.length; j++) {
    const c = s[j]
    if (c === '\\') j++
    else if (c === close) return { title: s.slice(i + 1, j), end: j + 1 }
    else if (c === '(' && q === '(') return null
  }
  return null
}

const skipSpace = (s: string, i: number) => {
  while (s[i] === ' ' || s[i] === '\t' || s[i] === '\n') i++
  return i
}

/** `(address "title")` at `i` */
function inlineTail(s: string, i: number): { href: string; title?: string; end: number } | null {
  if (s[i] !== '(') return null
  let j = skipSpace(s, i + 1)
  if (s[j] === ')') return { href: '', end: j + 1 }
  const d = destination(s, j)
  if (!d) return null
  j = skipSpace(s, d.end)
  const t = j > d.end ? linkTitle(s, j) : null
  if (t) j = skipSpace(s, t.end)
  return s[j] === ')' ? { href: unescapeText(d.url), title: t ? unescapeText(t.title) : undefined, end: j + 1 } : null
}

// ---------------------------------------------------------------- HTML tags and autolinks

const URI = /<([a-zA-Z][a-zA-Z0-9+.-]{1,31}:[^<>\u0000-\u0020]*)>/y
const EMAIL = /<([a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(?:\.[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*)>/y
const OPEN_TAG = /<[a-zA-Z][a-zA-Z0-9-]*/y
const ATTRIBUTE = /[ \t\n]+[a-zA-Z_:][a-zA-Z0-9_.:-]*(?:[ \t\n]*=[ \t\n]*(?:[^ \t\n"'=<>`]+|'[^']*'|"[^"]*"))?/y
const TAG_END = /[ \t\n]*\/?>/y
const CLOSE_TAG = /<\/[a-zA-Z][a-zA-Z0-9-]*[ \t\n]*>/y

/**
 * Where the HTML of a text ends: a tag, a comment, a declaration… The package shows HTML as text, but still reads it
 * as one piece, so that what stands in an attribute is not taken for Markdown.
 */
function htmlReader(s: string) {
  // where an end mark was last found: the next one from a later place is the same while it is not behind it
  const found = new Map<string, number>()
  const after = (mark: string, from: number): number => {
    let at = found.get(mark)
    if (at === undefined || (at >= 0 && at < from)) found.set(mark, (at = s.indexOf(mark, from)))
    return at < 0 ? -1 : at + mark.length
  }
  // the places between two attributes from which no tag was closed: the same every time they are reached
  const failed = new Set<number>()
  return (i: number): number => {
    const c = s[i + 1]
    if (c === '?') return after('?>', i + 2)
    if (c === '!') {
      if (s.startsWith('<!--', i)) return after('-->', i + 2)
      if (s.startsWith('<![CDATA[', i)) return after(']]>', i + 9)
      return /[a-zA-Z]/.test(s[i + 2] ?? '') ? after('>', i + 3) : -1
    }
    if (c === '/') {
      CLOSE_TAG.lastIndex = i
      return CLOSE_TAG.test(s) ? CLOSE_TAG.lastIndex : -1
    }
    OPEN_TAG.lastIndex = i
    if (!OPEN_TAG.test(s)) return -1
    let at = OPEN_TAG.lastIndex
    const seen: number[] = []
    while (!failed.has(at)) {
      seen.push(at)
      ATTRIBUTE.lastIndex = at
      if (ATTRIBUTE.test(s)) {
        at = ATTRIBUTE.lastIndex
        continue
      }
      TAG_END.lastIndex = at
      if (TAG_END.test(s)) return TAG_END.lastIndex
      break
    }
    for (const k of seen) failed.add(k)
    return -1
  }
}

// ---------------------------------------------------------------- what is found before the scan

/** a piece of the text the scan takes whole when it gets there */
type Found =
  | { start: number; kind: 'math'; end: number; tex: string; display: boolean }
  | { start: number; kind: 'web' }
  /** `at`: its "@" */
  | { start: number; kind: 'mail'; at: number; end: number }

/** GitHub's extended autolinks: `www.` or a scheme, at the start or after white space or one of `* _ ~ (` */
const WEB = /(?<![^\s*_~(])(?:https?:\/\/|www\.(?=[\p{L}\p{N}_-]))/giu
const HOST = /[\p{L}\p{N}_.-]*/uy
const MAIL_NAME = /[a-zA-Z0-9._+-]/
const MAIL_DOMAIN = /[a-zA-Z0-9_-]+(?:\.[a-zA-Z0-9_-]+)+/y

/** whether TeX math is read, and also between `\(…\)` and `\[…\]` */
export type MathMode = boolean | 'brackets'

function find(s: string, math: MathMode): Found[] {
  const out: Found[] = []
  if (math) for (const m of findMath(s, math === 'brackets')) out.push({ start: m.start, kind: 'math', end: m.end, tex: m.tex, display: m.delim === '$$' })
  // (the run of host characters is read once, however many addresses start in it)
  let hostTo = -1
  let hostOk = false
  for (const m of s.matchAll(WEB)) {
    const host = m.index + (m[0].toLowerCase() === 'www.' ? 0 : m[0].length)
    if (host >= hostTo) {
      HOST.lastIndex = host
      const run = HOST.exec(s)![0]
      hostTo = host + run.length
      // (without what closes emphasis or ends a sentence after it: `_www.a.com_`)
      let end = run.length
      while (end && '_*~.'.includes(run[end - 1])) end--
      // (GitHub: no "_" in the last two names of a host)
      hostOk = !run.slice(0, end).split('.').slice(-2).join('.').includes('_')
    }
    if (hostOk) out.push({ start: m.index, kind: 'web' })
  }
  // no mail address inside another address: `scheme://user:pw@host`, with nothing since its "://" that ends one
  // (`[site](https://a.com)，me@b.com` has two)
  const breaks = /[\s<>()[\]"`]|(?<=[a-zA-Z0-9+.-]):\/\//g
  let next = breaks.exec(s)
  let inAddress = false
  for (let at = s.indexOf('@'); at >= 0; at = s.indexOf('@', at + 1)) {
    for (; next && next.index < at; next = breaks.exec(s)) inAddress = next[0] === '://'
    if (inAddress) continue
    let start = at
    while (start > 0 && MAIL_NAME.test(s[start - 1])) start--
    if (start === at) continue
    MAIL_DOMAIN.lastIndex = at + 1
    if (!MAIL_DOMAIN.test(s)) continue
    const end = MAIL_DOMAIN.lastIndex
    // (the last name of a domain ends in a letter here: `pkg@1.2.3` and `root@10.0.0.1` are no addresses)
    if (!/[a-zA-Z]/.test(s[end - 1])) continue
    // (an XMPP address is no mail address, and its scheme is not one a link may have)
    if (s.slice(Math.max(0, start - 5), start).toLowerCase() === 'xmpp:') continue
    if (s.slice(Math.max(0, start - 7), start).toLowerCase() === 'mailto:' && !/[a-zA-Z0-9]/.test(s[start - 8] ?? '')) start -= 7
    out.push({ start, kind: 'mail', at, end })
  }
  return out.sort((a, b) => a.start - b.start)
}

/**
 * Where the bare address at `from` ends (-1: nothing of it is left): at white space, `<`, a backtick or the `\` of a
 * hard break, and inside brackets at the `]` that may close them; then without what the sentence around put after it.
 */
function webEnd(s: string, from: number, bracketed: boolean): number {
  const stop = bracketed ? /[\s<`\]]|\\(?=\n)/g : /[\s<`]|\\(?=\n)/g
  stop.lastIndex = from
  let end = stop.exec(s)?.index ?? s.length
  const prefix = from + (s[from] === 'w' || s[from] === 'W' ? 4 : s.indexOf('//', from) + 2 - from)
  // how many more ")" than "(" it has, counted when a ")" is first at its end
  let extra: number | undefined
  while (end > prefix) {
    const c = s[end - 1]
    if ('?!.,:*_~\'"]'.includes(c)) end--
    else if (c === ';') {
      // (with the whole of what looks like a character reference)
      let k = end - 2
      while (k >= prefix && /[a-zA-Z0-9#]/.test(s[k])) k--
      end = k >= prefix && s[k] === '&' ? k : end - 1
    } else if (c === ')') {
      if (extra === undefined) {
        extra = 0
        for (let k = from; k < end; k++) extra += s[k] === ')' ? 1 : s[k] === '(' ? -1 : 0
      }
      if (extra <= 0) break
      extra--
      end--
    } else break
  }
  return end > prefix ? end : -1
}

/** whether an address written bare, with white space around it, is read as a link of all of it, and as it stands (`a\(b` is taken for `a(b`) */
export function readBare(address: string): boolean {
  const [f] = find(address, false)
  return f?.start === 0 && (f.kind === 'web' ? webEnd(address, 0, false) : f.end) === address.length && unescapeText(address) === address
}

/** whether a text is read as it stands: but for its addresses, which are links, nothing of it is a mark, an escape or a character named */
export function readPlain(s: string): boolean {
  const words = (of: Inline[]): string => of.map((i) => (i.t === 'text' ? i.text : i.t === 'link' ? words(i.children) : '')).join('')
  return words(parseInline(s, { defs: new Map(), left: 0 }, true)) === s
}

// ---------------------------------------------------------------- the scan

type Mark = 'em' | 'strong' | 'del'

/** a run of `*`, `_` or `~` as it stands in the list being built: what closes there, what is left of it, what opens */
interface Run {
  t: 'run'
  char: string
  left: number
  closes: Mark[]
  /** the innermost first */
  opens: Mark[]
}

type Item = Inline | Run

interface Delimiter {
  run: Run
  /** how many the run had */
  length: number
  canOpen: boolean
  canClose: boolean
  /** its place among the delimiters */
  order: number
  prev: Delimiter | null
  next: Delimiter | null
}

interface Bracket {
  /** where its "[" or "![" stands in the list */
  item: number
  image: boolean
  /** where the text after it starts */
  from: number
  /** the last delimiter before it */
  below: number
  /** another "[" came after it: its text is then no label */
  nested: boolean
}

const WHITESPACE = /\s/
const UNICODE_PUNCTUATION = /[\p{P}\p{S}]/u
/**
 * Chinese, Japanese and Korean characters, their punctuation included. These languages put no space around a marked
 * word, so for emphasis such a character is as good as a space beside punctuation, and its punctuation does not ask for
 * one ("CJK-friendly emphasis"): `**注意:**这里` and `中文**「重要」**中文` are bold.
 */
const CJK = new RegExp(
  '[' +
    '\\u1100-\\u11ff' + // Hangul jamo
    '\\u2e80-\\u2fdf' + // radicals
    '\\u3000-\\u9fff' + // CJK punctuation, kana, bopomofo, Hangul compatibility jamo, Han
    '\\ua960-\\ua97f\\uac00-\\ud7ff' + // Hangul
    '\\uf900-\\ufaff' + // Han, compatibility
    '\\ufe10-\\ufe1f\\ufe30-\\ufe6f' + // vertical, compatibility and small forms
    '\\uff00-\\uffef' + // full-width and half-width forms
    '\\u{1aff0}-\\u{1b16f}' + // kana
    '\\u{20000}-\\u{3fffd}' + // Han
    ']',
  'u',
)

/**
 * Whether a run between these two characters may open what `inner` side it has: not before a space, and before
 * punctuation only after a space, punctuation or a CJK character. (The other side: the same, the two exchanged.)
 * `beyond` is the character past `inner`: punctuation with a CJK character there counts as CJK punctuation, as the
 * quotes, dashes and ellipsis Chinese shares with Latin text do in `**“设置”**App`.
 */
const flanks = (inner: string, outer: string, beyond: string) =>
  !WHITESPACE.test(inner) &&
  (!UNICODE_PUNCTUATION.test(inner) || CJK.test(inner) || CJK.test(beyond) || WHITESPACE.test(outer) || UNICODE_PUNCTUATION.test(outer) || CJK.test(outer))

/** the whole character that starts at `i`, or that ends before it; the ends of the text count as white space */
const charAt = (s: string, i: number) => (i < s.length ? String.fromCodePoint(s.codePointAt(i)!) : ' ')
const charBefore = (s: string, i: number) =>
  i <= 0 ? ' ' : i >= 2 && /[\udc00-\udfff]/.test(s[i - 1]) && /[\ud800-\udbff]/.test(s[i - 2]) ? s.slice(i - 2, i) : s[i - 1]

/** the items as a tree: what the delimiter runs open and close around the others */
function tree(items: Item[]): Inline[] {
  const root: Inline[] = []
  const stack = [root]
  const push = (n: Inline) => {
    const list = stack[stack.length - 1]
    const last = list[list.length - 1]
    if (n.t === 'text' && last?.t === 'text' && !n.tag && !last.tag && !n.made && !last.made) last.text += n.text
    else if (n.t !== 'text' || n.text) list.push(n)
  }
  for (const item of items) {
    if (item.t !== 'run') {
      push(item)
      continue
    }
    for (let k = 0; k < item.closes.length; k++) stack.pop()
    push({ t: 'text', text: item.char.repeat(item.left) })
    for (let k = item.opens.length - 1; k >= 0; k--) {
      const node: Inline = { t: item.opens[k], children: [] }
      push(node)
      stack.push(node.children)
    }
  }
  return root
}

/** the footnote that the brackets from `i` to `end`, `[^label]`, are a mark of, if they are */
function footnote(s: string, i: number, end: number, refs: References): NoteText | undefined {
  const note = refs.notes?.get(normalizeLabel(s.slice(i + 1, end - 1)))
  // (a link or a picture is one also with a footnote's label as its text)
  if (!note || (s[end] === '(' ? inlineTail(s, end) : s[end] === '[' && linked(s, end, refs))) return undefined
  return note
}

/** whether a footnote's mark stands at `i` */
function marked(s: string, i: number, refs: References): boolean {
  const mark = /\[\^[^\]\s]{1,200}\]/y
  mark.lastIndex = i
  return mark.test(s) && !!footnote(s, i, mark.lastIndex, refs)
}

/** whether the `[…]` at `i` names a link definition */
function linked(s: string, i: number, refs: References): boolean {
  const end = labelEnd(s, i)
  return end > 0 && refs.defs.has(normalizeLabel(s.slice(i + 1, end - 1)))
}

/** a text with nothing in it to read */
const MARKS = /[\n`\\&<[\]*_~$@!]|:\/\/|www\./i

/** the raw HTML the viewer reads as formatting, where each has its other end (`<sup>` and `<sub>`: Markdown has no marks for them) */
export const TAG = /^<\/?(strong|em|del|sup|sub)>$/

/** elements whose content is no text of the document */
const WHOLE = /^<(script|style|iframe|noembed|noframes|noscript|template|textarea|title|xmp)(?=[ \t\n/>])/i

/** the inline nodes of a block's text; `tags`: the tags of TAG are nodes of their own; `head`: a heading or a cell, where no footnote is defined */
export function parseInline(s: string, refs: References, math: MathMode, tags = false, made?: Construct[], head = false): Inline[] {
  const note = (kind: Construct['kind'], from: number, to: number, shown = s.slice(from, to), target?: string): Construct | undefined => {
    if (!made) return undefined
    const c: Construct = { kind, lit: s.slice(from, to), shown, target }
    made.push(c)
    return c
  }
  if (!MARKS.test(s)) return s ? [{ t: 'text', text: s }] : []
  const n = s.length
  const items: Item[] = []
  // (`<sup id="a">` or `<SUP>` and a plain `</sup>` are two ends of one element: all tags of such a name are read as HTML)
  const written = new Set<string>()
  if (tags) for (const [t, name] of s.matchAll(/<\/?(strong|em|del|sup|sub)(?=[ \t\n/>])[^<>]*>/gi)) if (!TAG.test(t)) written.add(name.toLowerCase())
  const plainTag = (t: string) => TAG.test(t) && !written.has(TAG.exec(t)![1])
  const text = (t: string, c?: Construct) => {
    items.push({ t: 'text', text: t, ...(c ? { made: c } : {}) })
  }

  const found = find(s, math)
  let f = 0

  // the runs of backticks of each length, in order, and how far each length has been searched
  let ticks: Map<number, { at: number[]; k: number }> | undefined
  const closingTicks = (length: number, after: number): number => {
    if (!ticks) {
      ticks = new Map()
      for (const m of s.matchAll(/`+/g)) {
        const same = ticks.get(m[0].length)
        if (same) same.at.push(m.index)
        else ticks.set(m[0].length, { at: [m.index], k: 0 })
      }
    }
    const runs = ticks.get(length)
    if (!runs) return -1
    while (runs.k < runs.at.length && runs.at[runs.k] < after) runs.k++
    return runs.k < runs.at.length ? runs.at[runs.k] : -1
  }

  const html = htmlReader(s)
  // where the end tag of each of the elements read whole was last found
  const ends = new Map<string, { at: number; to: number }>()
  const wholeEnd = (from: number, end: number): number => {
    const name = WHOLE.exec(s.slice(from, from + 10))?.[1].toLowerCase()
    if (!name || s[end - 2] === '/') return end
    let found = ends.get(name)
    if (!found || (found.at >= 0 && found.at < end)) {
      const close = new RegExp(`</${name}[ \\t\\n]*>`, 'gi')
      close.lastIndex = end
      const m = close.exec(s)
      ends.set(name, (found = m ? { at: m.index, to: close.lastIndex } : { at: -1, to: -1 }))
    }
    return found.at < 0 ? end : found.to
  }

  let last: Delimiter | null = null
  let order = 0
  const remove = (d: Delimiter) => {
    if (d.prev) d.prev.next = d.next
    if (d.next) d.next.prev = d.prev
    else last = d.prev
  }
  /** pairs the delimiters after `below` into emphasis, then forgets them */
  const emphasis = (below: number) => {
    let closer: Delimiter | null = null
    for (let d: Delimiter | null = last; d && d.order > below; d = d.prev) closer = d
    // for each kind of closer: how far back no opener of it was found, so that far is not searched again
    const bottom = new Map<string, number>()
    while (closer) {
      if (!closer.canClose) {
        closer = closer.next
        continue
      }
      const { char } = closer.run
      const strike = char === '~'
      const key = strike ? char + closer.length : char + (closer.canOpen ? 'o' : '') + (closer.length % 3)
      const floor = Math.max(below, bottom.get(key) ?? -1)
      let opener: Delimiter | null = closer.prev
      for (; opener && opener.order > floor; opener = opener.prev) {
        if (opener.run.char !== char || !opener.canOpen) continue
        // (GitHub: strikethrough runs match their own length only)
        if (strike ? opener.length === closer.length : !((closer.canOpen || opener.canClose) && closer.length % 3 && !((opener.length + closer.length) % 3))) break
      }
      if (!opener || opener.order <= floor) {
        bottom.set(key, closer.prev ? closer.prev.order : below)
        const next: Delimiter | null = closer.next
        if (!closer.canOpen) remove(closer)
        closer = next
        continue
      }
      const used = strike ? closer.length : opener.run.left >= 2 && closer.run.left >= 2 ? 2 : 1
      const mark: Mark = strike ? 'del' : used === 2 ? 'strong' : 'em'
      opener.run.left -= used
      closer.run.left -= used
      opener.run.opens.push(mark)
      closer.run.closes.push(mark)
      opener.next = closer
      closer.prev = opener
      if (!opener.run.left) remove(opener)
      if (!closer.run.left) {
        const next: Delimiter | null = closer.next
        remove(closer)
        closer = next
      }
    }
    while (last && (last as Delimiter).order > below) remove(last)
  }

  const brackets: Bracket[] = []
  // the "[" below this place in the stack are no link openers any more: a link was made after them (no links in links)
  let inactive = 0
  const openBracket = (image: boolean, from: number) => {
    if (brackets.length) brackets[brackets.length - 1].nested = true
    brackets.push({ item: items.length, image, from, below: last ? last.order : -1, nested: false })
  }
  /** `]` at `i`: a link or a picture when what follows says so; where the scan goes on */
  const closeBracket = (i: number): number => {
    const open = brackets.pop()
    if (!open) {
      text(']')
      return i + 1
    }
    const off = !open.image && brackets.length < inactive
    inactive = Math.min(inactive, brackets.length)
    let target: { href: string; title?: string; end: number; def?: Reference } | null = null
    if (!off) {
      target = inlineTail(s, i + 1)
      if (!target) {
        const after = labelEnd(s, i + 1)
        // `[text][label]`, `[label][]` or `[label]`
        // (brackets with only spaces in them are a label too, one nothing is defined as)
        const full = after > i + 3
        const own = !open.nested && i - open.from <= 999
        const label = full ? s.slice(i + 2, after - 1) : own ? s.slice(open.from, i) : null
        const def = label === null ? undefined : refs.defs.get(normalizeLabel(label))
        // (counted as written, encoded and escaped, and once for each definition)
        const size = def ? (def.size ??= esc(encodeUrl(def.href)).length + esc(def.title ?? '').length) : 0
        if (def && size <= refs.left) {
          refs.left -= size
          target = { def, href: def.href, title: def.title, end: full || after === i + 3 ? after : i + 1 }
        }
      }
    }
    if (!target) {
      text(']')
      return i + 1
    }
    emphasis(open.below)
    const children = tree(items.splice(open.item + 1))
    items.pop()
    const { href, title, def } = target
    const c = note(open.image ? 'picture' : def ? 'reference' : 'link', open.from - (open.image ? 2 : 1), target.end, s.slice(open.from, i) || href, href)
    if (c && title) c.title = title
    items.push(open.image ? { t: 'image', src: href, title, def, children, ...(c ? { made: c } : {}) } : { t: 'link', href, title, def, children, ...(c ? { made: c } : {}) })
    if (!open.image) inactive = brackets.length
    return target.end
  }

  const special = /[\n`\\&<[\]!*_~]/g
  let nextSpecial = -1
  let i = 0
  while (i < n) {
    // what was found before the place the scan is at is inside something already read
    while (f < found.length && found[f].start <= i) {
      const x = found[f]
      // (an address whose first characters went with an escape or a delimiter run keeps the rest)
      const late = x.start < i && !(x.kind === 'mail' && x.at > i)
      f++
      if (late) continue
      if (x.kind === 'math') {
        items.push({ t: 'math', tex: x.tex, display: x.display })
        note('math', x.start, x.end, x.tex, x.tex)
        i = x.end
        continue
      }
      const end = x.kind === 'mail' ? x.end : webEnd(s, i, brackets.length > 0)
      if (end < 0) continue
      // (escapes and references in it are read, as in any other text)
      const shown = unescapeText(s.slice(i, end))
      const low = shown.slice(0, 7).toLowerCase()
      const href = x.kind === 'mail' ? (low === 'mailto:' ? shown : 'mailto:' + shown) : low.startsWith('www.') ? 'http://' + shown : shown
      const c = note('link', i, end, shown, href)
      if (c) c.bare = true
      items.push({ t: 'link', href, children: [{ t: 'text', text: shown }], ...(c ? { made: c } : {}) })
      i = end
    }
    if (i >= n) break
    if (nextSpecial < i) {
      special.lastIndex = i
      nextSpecial = special.exec(s)?.index ?? n
    }
    const stop = f < found.length ? Math.min(nextSpecial, found[f].start) : nextSpecial
    if (stop > i) {
      text(s.slice(i, stop))
      i = stop
      continue
    }
    const c = s[i]
    if (c === '\n') {
      // two spaces or more just before it: a hard break; the spaces and tabs at the line's end go either way
      let spaces = 0
      while (s[i - 1 - spaces] === ' ') spaces++
      let blank = spaces
      while (isSpaceOrTab(s[i - 1 - blank])) blank++
      const before = items[items.length - 1]
      // (the text before ends in them)
      if (blank && before?.t === 'text') before.text = before.text.slice(0, -blank)
      if (spaces >= 2) items.push({ t: 'br' })
      else text('\n')
      for (i++; isSpaceOrTab(s[i]); ) i++
    } else if (c === '\\') {
      if (s[i + 1] === '\n') {
        items.push({ t: 'br' })
        for (i += 2; isSpaceOrTab(s[i]); ) i++
      } else if (isEscapable(s[i + 1])) {
        text(s[i + 1])
        i += 2
      } else {
        text('\\')
        i++
      }
    } else if (c === '`') {
      let j = i + 1
      while (s[j] === '`') j++
      const close = closingTicks(j - i, j)
      if (close < 0) text(s.slice(i, j))
      else {
        let code = s.slice(j, close).replace(/\n/g, ' ')
        if (code.startsWith(' ') && code.endsWith(' ') && /[^ ]/.test(code)) code = code.slice(1, -1)
        items.push({ t: 'code', text: code })
        j = close + j - i
      }
      i = j
    } else if (c === '&') {
      const r = reference(s, i)
      const c = r ? note('charref', i, r.end, r.text) : undefined
      text(r ? r.text : '&', c)
      i = r ? r.end : i + 1
    } else if (c === '<') {
      URI.lastIndex = EMAIL.lastIndex = i
      const uri = URI.exec(s)
      const m = uri ?? EMAIL.exec(s)
      if (m) {
        const c = note('link', i, i + m[0].length, m[1], uri ? m[1] : 'mailto:' + m[1])
        items.push({ t: 'link', href: uri ? m[1] : 'mailto:' + m[1], children: [{ t: 'text', text: m[1] }], angle: true, ...(c ? { made: c } : {}) })
        i += m[0].length
      } else {
        const end = html(i)
        // (one with no end here may still begin a block of HTML to another reader, at the start of a line)
        // (a script, a style, a frame: none of what it holds is text, and all of it is one piece)
        const to = tags && end > 0 ? wholeEnd(i, end) : end
        const c = to > 0 ? note(plainTag(s.slice(i, to)) ? 'tag' : 'html', i, to) : undefined
        if (to < 0 && /[a-zA-Z!?/]/.test(s[i + 1] ?? '')) note('html', i, Math.min(n, i + 12))
        if (tags && to > 0 && plainTag(s.slice(i, to))) items.push({ t: 'text', text: s.slice(i, to), tag: true })
        else if (tags && c) items.push({ t: 'html', lit: c.lit, made: c })
        else text(to < 0 ? '<' : s.slice(i, to), c && c.kind !== 'tag' ? c : undefined)
        i = to < 0 ? i + 1 : to
      }
    } else if (c === '!') {
      if (s[i + 1] === '[' && !(refs.notes && marked(s, i + 1, refs))) {
        openBracket(true, i + 2)
        text('![')
        i += 2
      } else {
        text('!')
        i++
      }
    } else if (c === '[') {
      if ((made || refs.notes) && s[i + 1] === '^') {
        const mark = /\[\^[^\]\s]{1,200}\]/y
        mark.lastIndex = i
        if (mark.test(s)) {
          const end = mark.lastIndex
          // (a second definition of a label is text, and no mark of the first)
          if (i === 0 && !head && s[end] === ':' && refs.notes?.has(normalizeLabel(s.slice(1, end - 1)))) {
            text(s.slice(0, end))
            i = end
            continue
          }
          const c = note('footnote', i, end)
          const of = footnote(s, i, end, refs)
          if (of) {
            items.push({ t: 'note', note: of, ...(c ? { made: c } : {}) })
            i = end
            continue
          }
          // (nothing makes a link of it: it is one piece of the text, a footnote's mark behind it too)
          if (c && s[end] !== '(' && (s[end] !== '[' || marked(s, end, refs)) && !refs.defs.has(normalizeLabel(s.slice(i + 1, end - 1)))) {
            text(s.slice(i, end), c)
            i = end
            continue
          }
        }
      }
      openBracket(false, i + 1)
      text('[')
      i++
    } else if (c === ']') {
      i = closeBracket(i)
    } else {
      // `*`, `_` or `~`
      let j = i + 1
      while (s[j] === c) j++
      const length = j - i
      const before = charBefore(s, i)
      const after = charAt(s, j)
      // the character past the one beside the run; `……` and `——` are one mark written twice
      let out = j + after.length
      if (s.startsWith(after, out)) out += after.length
      let back = i - before.length
      if (s.startsWith(before, back - before.length)) back -= before.length
      const left = flanks(after, before, charAt(s, out))
      const right = flanks(before, after, charBefore(s, back))
      // (`_`, and here a single `~`, mark nothing inside a word or a number: `a_b_c`, `10~20`, `H~2~O`)
      const whole = c === '_' || (c === '~' && length === 1)
      const canOpen = whole ? left && (!right || UNICODE_PUNCTUATION.test(before)) : left
      const canClose = whole ? right && (!left || UNICODE_PUNCTUATION.test(after)) : right
      // (GitHub: a run of three tildes or more is text)
      if ((canOpen || canClose) && !(c === '~' && length > 2)) {
        const run: Run = { t: 'run', char: c, left: length, closes: [], opens: [] }
        items.push(run)
        const d: Delimiter = { run, length, canOpen, canClose, order: order++, prev: last, next: null }
        if (last) last.next = d
        last = d
      } else text(s.slice(i, j))
      i = j
    }
  }
  emphasis(-1)
  return tree(items)
}
