import { nextMatch } from './scan'

/** Link schemes a document may open; any other (javascript:, data:, vbscript:, file:…) is shown as plain text. */
const SAFE_SCHEMES = new Set(['http', 'https', 'mailto', 'tel', 'sms', 'ftp', 'ftps'])

/** an address as a browser reads it, with the scheme it has (lower-cased; none: a relative address) */
function readUrl(href: string): { url: string; scheme: string | undefined } {
  // A target read from HTML by a reader that knows the XML entities only may still hold others ("javascript&colon;…",
  // "&NewLine;javascript:…"), which whatever reads the link next (a Markdown renderer) turns into their characters.
  const plain = href.replace(/&(colon|newline|tab|#x[0-9a-f]+|#\d+);?/gi, (m, e: string) => {
    const k = e.toLowerCase()
    if (k === 'colon') return ':'
    if (k === 'newline') return '\n'
    if (k === 'tab') return '\t'
    const code = k[1] === 'x' ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10)
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : m
  })
  // browsers drop leading / trailing controls and spaces, and tabs / newlines anywhere: "java\tscript:" is a script link
  // (trimmed by hand: `[\u0000- ]+$` reads a run of spaces inside the address again from each of them)
  let from = 0
  let to = plain.length
  while (from < to && plain.charCodeAt(from) <= 32) from++
  while (to > from && plain.charCodeAt(to - 1) <= 32) to--
  const url = plain.slice(from, to).replace(/[\t\n\r]/g, '')
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(url)?.[1].toLowerCase()
  return { url, scheme }
}

/**
 * A document's link target as it may be kept in a document or in a Markdown / HTML source, or undefined when following
 * it could run code: web, mail, phone and FTP links, and relative or in-document (`#bookmark`) targets are kept. What a
 * view may follow is narrower: `openHref`, `anchorName`.
 */
export function safeHref(href: string | null | undefined): string | undefined {
  if (!href) return undefined
  const { scheme } = readUrl(href)
  return !scheme || SAFE_SCHEMES.has(scheme) ? href : undefined
}

/** an address as a browser takes it: without the spaces and controls around it and the tabs and line breaks in it */
function stripped(s: string): string {
  let from = 0
  let to = s.length
  while (from < to && s.charCodeAt(from) <= 32) from++
  while (to > from && s.charCodeAt(to - 1) <= 32) to--
  return s.slice(from, to).replace(/[\t\n\r]/g, '')
}

/**
 * The address a link of a file opens, or undefined: only an absolute one with a safe scheme. A relative one (`/path`,
 * `page.html`, `?q`, `//host`, `#/route`) would be read against the address of the application the viewer runs in,
 * which is not where the file came from.
 *
 * It is read as the browser will read it: nothing decoded. A target that has its scheme only once an entity is decoded
 * (`mailto&colon;/../x`) is a relative path to the browser that gets it, whatever `safeHref` makes of it; that one is
 * asked too, for what reads the link after the viewer. What is given back is the address as the browser takes it,
 * so that what follows can tell its scheme from its start.
 */
export function openHref(href: string | null | undefined): string | undefined {
  if (!href || !safeHref(href)) return undefined
  const url = stripped(href)
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(url)?.[1].toLowerCase()
  if (!scheme || !SAFE_SCHEMES.has(scheme)) return undefined
  // "https:path", of the page's own scheme, is relative to a browser too: a web address names its host after "//"
  return /^(?:https?|ftps?)$/.test(scheme) && !/^[a-z]+:[\\/]{2}/i.test(url) ? undefined : url
}

/**
 * The place in the same document a target names (`#bookmark`), or undefined. The viewer goes there itself: such a
 * target is never given to the browser, which would change the address of the host page. A route (`#/…`, `#!…`) is not
 * a place in a document.
 */
export function anchorName(href: string | null | undefined): string | undefined {
  return href ? /^#([^!/?&=][^/?&=]*)$/.exec(href)?.[1] : undefined
}

/** an address without its scheme: a mail address (its `?subject=…` too); a host with a dot, localhost or [::1], then a port and a path */
const TYPED_MAIL = /^[^\s@:/\\?#]+@[^\s@:/\\?#]+(?:\?.*)?$/
const TYPED_HOST = /^(?:[^\s@:/\\?#]+@)?(?:[\p{L}\p{M}\p{N}_\u200c\u200d·・-]+(?:[.\u3002\uff0e\uff61][\p{L}\p{M}\p{N}_\u200c\u200d·・-]+)+[.\u3002\uff0e\uff61]?|localhost|\[[\da-f:.]+\])(?::\d+)?(?:[/?#].*)?$/iu
/**
 * the name of an office file, a picture… next to the document, which reads as a host, or as a mail address (`logo@2x.png`).
 * (None of these ends a real host: `.md` and `.zip` do, and are not here.)
 */
const TYPED_FILE = /^[^/\\?#:]+\.(?:docx?|docm|dot[xm]?|rtf|od[tsp]|ot[tsp]|fod[tsp]|xlsx?|xls[mb]|xlt[xm]?|csv|tsv|pptx?|pptm|pp[st]x|pps|pot[xm]?|pdf|txt|json|xml|html?|jpe?g|png|gif|svg|webp|bmp|tiff?)(?:#.*)?$/i

/**
 * `v1.2/plan.docx`: the folder before the file ends in a number. No host does but an address of four numbers (a browser
 * refuses `https://v1.2/`), so it is a file.
 */
const NUMBERED = /^(?!\d+\.\d+\.\d+\.\d+(?:[/?#]|$))[^\s@:/\\?#]*\.\d+(?:[/\\?#].*)?$/

/** an address as it stands in a file: no spaces */
const unspaced = (t: string) => t.replace(/\s/g, '%20')

/** the first folder of a path relative to the document, or undefined */
const firstFolder = (t: string) => (t[0] === '#' || readUrl(t).scheme ? undefined : /^[^/\\?#]+(?=[/\\])/.exec(t)?.[0])

/**
 * The target a text typed as a link names: a known scheme and a `#name` stay, a mail address and a web address get
 * theirs, anything else is a file, relative to the document. What names a place that is not relative (`C:\…`,
 * `/folder/…`, `\\server\…`) or another scheme comes back as one `safeHref` refuses. `was`: the target the text was
 * edited from. One of a file stays one in the same folder, though the folder reads as a host (`files.old/report.xlsx`).
 */
export function typedHref(text: string, was?: string): string {
  const t = text.trim()
  if (t.startsWith('#')) return t
  const folder = was === undefined ? undefined : firstFolder(was)
  if (!NUMBERED.test(t) && (folder === undefined || firstFolder(t) !== folder)) {
    if (TYPED_FILE.test(t)) return unspaced(t)
    if (TYPED_MAIL.test(t)) return 'mailto:' + unspaced(t)
    if (TYPED_HOST.test(t)) return 'https://' + unspaced(t)
  }
  const { scheme } = readUrl(t)
  // (a phone number is written with its spaces)
  if (scheme) return /^(?:https?|ftps?|mailto)$/.test(scheme) ? unspaced(t) : t
  // (a path of Windows is written with slashes in a file)
  const path = unspaced(t.replace(/\\/g, '/'))
  return path.startsWith('/') ? 'file:' + path : path
}

/** a web or mail address written in a text: where it is (`start` ≤ i < `end`), and the link it makes */
export interface TextLink {
  start: number
  end: number
  href: string
}

/** what may be a web address or a mailto:; what ends it is checked after (`trimLink`). E-mail addresses: `nextMail` */
const WEB = /\b(?:(?:https?|ftps?):\/\/[^\s<>"]+|www\.[^\s<>"]+|mailto:[^\s<>"]+)/giu
/** a character of the name before the @, the run of characters a host after it is made of, letters */
const NAME_CHAR = /[\p{L}\p{N}._%+-]/iu
const HOST_RUN = /[\p{L}\p{N}.-]*/iuy
const LETTERS = /\p{L}*/iuy
const WORD_CHAR = /\w/iu
/** `\b` at a place of a text */
const boundary = (s: string, i: number) => WORD_CHAR.test(s[i - 1] ?? '') !== WORD_CHAR.test(s[i] ?? '')

/** where the host after the @ at `at` ends: after the last `.tld` (two letters or more) that ends a word; -1: none */
function hostEnd(s: string, at: number): number {
  HOST_RUN.lastIndex = at + 1
  let run = HOST_RUN.exec(s)![0]
  if (run.startsWith('.')) return -1
  const empty = run.indexOf('..')
  if (empty >= 0) run = run.slice(0, empty)
  for (let dot = run.lastIndexOf('.'); dot > 0; dot = run.lastIndexOf('.', dot - 1)) {
    const start = at + dot + 2
    LETTERS.lastIndex = start
    const letters = LETTERS.exec(s)![0]
    // (the shortest: two letters, each of one or two units)
    const two = [...letters.slice(0, 4)].slice(0, 2)
    if (two.length < 2) continue
    for (let end = start + letters.length; end >= start + two.join('').length; end--) if (boundary(s, end)) return end
  }
  return -1
}

/**
 * The first e-mail address that starts at `from` or later, found from its @. As one pattern (`name@host.tld`) it was
 * tried from every word of a long name, and read the rest of the text each time: the square of its length.
 */
function nextMail(s: string, from: number): { index: number; end: number } | null {
  for (let at = s.indexOf('@', from + 1); at >= 0; at = s.indexOf('@', at + 1)) {
    const end = hostEnd(s, at)
    if (end < 0) continue
    // the name: back from the @, as far as its characters go; it starts at the first word boundary in them
    let index = -1
    for (let i = at; i > from; ) {
      let j = i - 1
      if (j > from && /[\udc00-\udfff]/.test(s[j]) && /[\ud800-\udbff]/.test(s[j - 1])) j--
      if (!NAME_CHAR.test(s.slice(j, i))) break
      i = j
      if (boundary(s, i)) index = i
    }
    if (index >= 0) return { index, end }
  }
  return null
}

/** the parts of an address a sentence puts after it: a stop, a comma, quotes */
const TRAILING = /[.,;:!?'"*_~]$/
const OPENER: Record<string, string> = { ')': '(', ']': '[', '}': '{' }

const count = (s: string, ch: string) => s.split(ch).length - 1

/** an address without what the sentence around it put at its end: a stop, a bracket it opened before it */
function trimLink(s: string): string {
  // how many more of each closing bracket than of its opening one; counted once, however many are at the end
  const extra: Record<string, number> = {}
  let end = s.length
  for (;;) {
    const last = s[end - 1]
    if (TRAILING.test(last)) end--
    else if (Object.hasOwn(OPENER, last) && (extra[last] ??= count(s, last) - count(s, OPENER[last])) > 0) {
      extra[last]--
      end--
    } else return s.slice(0, end)
  }
}

/**
 * The web and mail addresses a text holds, as a reader takes them: `https://…`, `ftp://…`, `www.…` (a web link),
 * `mailto:…` and `name@host.tld` (a mail link). What a sentence puts after one (a stop, a closing bracket it did not
 * open) is not part of it. At most `max` of them.
 */
export function findLinks(text: string, max = 20): TextLink[] {
  // (most texts have none: the look for them is skipped)
  if (!text || (text.indexOf(':') < 0 && text.indexOf('@') < 0 && !/www\./i.test(text))) return []
  const out: TextLink[] = []
  const web = nextMatch(text, WEB)
  let mail: ReturnType<typeof nextMail> | undefined
  for (let from = 0; out.length < max; ) {
    const w = web(from)
    if (mail === undefined || (mail && mail.index < from)) mail = nextMail(text, from)
    // the one that starts first; of two at one place, the web address
    const m = w && (!mail || w.index <= mail.index) ? { index: w.index, end: w.index + w[0].length } : mail
    if (!m) break
    from = m.end
    const s = trimLink(text.slice(m.index, m.end))
    const low = s.toLowerCase()
    let href: string
    if (/^(?:https?|ftps?):\/\//.test(low)) {
      // a host after the scheme
      if (!/^[a-z]+:\/\/[^/?#\s]/.test(low)) continue
      href = s
    } else if (low.startsWith('www.')) {
      // a host of two names at least after www.
      if (!/^www\.[^./?#\s]+\.[^./?#\s]/.test(low)) continue
      href = 'https://' + s
    } else if (low.startsWith('mailto:')) {
      if (s.length < 8) continue
      href = s
    } else href = 'mailto:' + s
    out.push({ start: m.index, end: m.index + s.length, href })
  }
  return out
}

/**
 * Punctuation other than ASCII: what ends an address wherever it stands (a full stop or a comma of Chinese and Japanese,
 * curly and angled quotes), and what does at its end only or in its host. (Not the points inside a word: `l·l`, `ア・イ`)
 */
const STOPS = /[。、，；｡､“”„‟«»‹›‚‛‘]/g
const FOREIGN = /(?![\0-\x7F·・׳״])[\p{Po}\p{Pi}\p{Pf}\p{Ps}\p{Pe}\p{Pd}]/gu
const FOREIGN_END = /(?![\0-\x7F·・׳״])[\p{Po}\p{Pi}\p{Pf}\p{Ps}\p{Pd}]$/u
const BRACKETS: Record<string, string> = { '）': '（', '］': '［', '｝': '｛', '」': '「', '』': '『', '】': '【', '》': '《', '〉': '〈', '〕': '〔' }

/** `text` with a space for each sign that ends an address before it; as long as it was */
function parted(text: string): string {
  if (!/[^\0-\x7F]/.test(text)) return text
  const out = text.replace(STOPS, ' ').replace(/((?:https?|ftps?):\/\/|www\.)([^\s/?#]+)/giu, (_, scheme: string, host: string) => {
    const h = host.replace(FOREIGN, ' ')
    // (a sentence of a script without spaces goes on behind the host: `a.comを見て`)
    return scheme + h.replace(/^([a-z0-9-]+(?:\.[a-z0-9-]+)+)(\p{Lo}[^\s.]*)/iu, (all, ascii: string, rest: string) => (/^www\.$/i.test(scheme) || ascii.includes('.') ? ascii + ' '.repeat(rest.length) : all))
  })
  // a closing bracket whose opening one is not in the address; how many of each are open in it
  let open: Record<string, number> = {}
  return out.replace(/:\/|www|[\s（）［］｛｝「」『』【】《》〈〉〔〕]/gi, (c) => {
    const of = BRACKETS[c]
    if (of && !open[of]) return ' '
    if (of) open[of]--
    else if (Object.values(BRACKETS).includes(c)) open[c] = (open[c] ?? 0) + 1
    else open = {}
    return c
  })
}

/** `l` without the punctuation at its end; null: no address is left */
function trimmed(l: TextLink, text: string): TextLink | null {
  let end = l.end
  while (end > l.start && FOREIGN_END.test(text.slice(end - 1, end))) end--
  if (end === l.end) return l
  const again = findLinks(text.slice(l.start, end), 1)[0]
  return again?.start === 0 ? { start: l.start, end: l.start + again.end, href: again.href } : null
}

/** As `findLinks`, in a text of any script: the signs other than ASCII that a sentence puts after an address are not part of it either. */
export function sentenceLinks(text: string, max = 20): TextLink[] {
  // (most texts have none, and are not read for the rest)
  if (!/:\/\/|www\.|mailto:|@/i.test(text)) return []
  const s = parted(text)
  return findLinks(s, max).flatMap((l) => trimmed(l, s) ?? [])
}

/** whether a link's text is its own address, as one written bare in a text is read */
export const bare = (t: string, href: string) =>
  (href === t && /^https?:\/\/\S+$/i.test(t)) || (href === 'http://' + t && /^www\.\S+$/i.test(t)) || (href === 'mailto:' + t && /^[\w.+-]+@[\w.-]+$/.test(t))
