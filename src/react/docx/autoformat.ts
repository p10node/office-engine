/**
 * What a document changes in the text as it is typed: a web or mail address becomes a link, a paragraph begun with `1. `
 * or `- ` an item of a list, straight quotes, `--`, `...`,
 * `(c)`, `1/2` and `1st` what typography has for them. Read from the text before the caret; `DocxEditor.onTyped` puts it in.
 */
import { findLinks, type TextLink } from '../../core/url'

/** what stands in the text for what is not the author's plain text: an object, a part of a link or of code, deleted text (suggested) */
export const OBJECT = '\uFFFC'
export const TAKEN = '\uE000'
export const GONE = '\uE001'

/** an address longer than this is not looked for */
const MAX_WORD = 2000

/** the word before the space, tab or line break `text` ends with; null: there is none, or it goes on what is no plain text */
function lastWord(text: string): { at: number; word: string } | null {
  let at = text.length - 1
  while (at > 0 && !/[\s\uFFFC\uE000\uE001]/.test(text[at - 1])) if (text.length - --at > MAX_WORD) return null
  if (/[\uE000\uE001]/.test(text[at - 1] ?? '')) return null
  return at < text.length - 1 ? { at, word: text.slice(at, -1) } : null
}

/**
 * Punctuation other than ASCII: what ends an address wherever it stands (a full stop or a comma of Chinese and Japanese,
 * curly and angled quotes), and what does at its end only or in its host. (Not the points inside a word: `l·l`, `ア・イ`)
 */
const STOPS = /[。、，；｡､“”„‟«»‹›‚‛‘]/g
const FOREIGN = /(?![\0-\x7F·・׳״])[\p{Po}\p{Pi}\p{Pf}\p{Ps}\p{Pe}\p{Pd}]/gu
const FOREIGN_END = /(?![\0-\x7F·・׳״])[\p{Po}\p{Pi}\p{Pf}\p{Ps}\p{Pd}]$/u
const BRACKETS: Record<string, string> = { '）': '（', '］': '［', '｝': '｛', '」': '「', '』': '『', '】': '【', '》': '《', '〉': '〈', '〕': '〔' }

/** `word` with a space for each sign that ends an address before it; as long as it was */
function parted(word: string): string {
  if (!/[^\0-\x7F]/.test(word)) return word
  const out = word.replace(STOPS, ' ').replace(/((?:https?|ftps?):\/\/|www\.)([^\s/?#]+)/giu, (_, scheme: string, host: string) => {
    const h = host.replace(FOREIGN, ' ')
    // (a sentence of a script without spaces goes on behind the host: `a.comを見て`)
    return scheme + h.replace(/^([a-z0-9-]+(?:\.[a-z0-9-]+)+)(\p{Lo}[^\s.]*)/iu, (all, ascii: string, rest: string) => (/^www\.$/i.test(scheme) || ascii.includes('.') ? ascii + ' '.repeat(rest.length) : all))
  })
  // a closing bracket whose opening one is not in the address
  let s = ''
  let open: string[] = []
  for (const c of out) {
    if (/\s/.test(c) || /(?::\/|www)$/i.test(s.slice(-3))) open = []
    const of = BRACKETS[c]
    if (of && !open.includes(of)) s += ' '
    else {
      if (of) open.splice(open.lastIndexOf(of), 1)
      else if (Object.values(BRACKETS).includes(c)) open.push(c)
      s += c
    }
  }
  return s
}

/** `l` without the punctuation at its end; null: no address is left */
function trimmed(l: TextLink, word: string): TextLink | null {
  let end = l.end
  while (end > l.start && FOREIGN_END.test(word.slice(end - 1, end))) end--
  if (end === l.end) return l
  const again = findLinks(word.slice(l.start, end), 1)[0]
  return again?.start === 0 ? { start: l.start, end: l.start + again.end, href: again.href } : null
}

/** whether a Markdown file can say that `text` is a link from `l.start` on: elsewhere it is text, whatever it looks like */
function bareAt(l: TextLink, text: string): boolean {
  const before = text[l.start - 1] ?? ' '
  return l.href.startsWith('mailto:') ? !/[\w.+/-]/.test(before) : /[\s*_~(]/.test(before)
}

/**
 * The addresses in the word just finished: `text` is the paragraph up to the space (or line break) after it. `markdown`:
 * only those a Markdown file can hold where they stand.
 */
export function typedLinks(text: string, markdown = false): TextLink[] {
  const w = lastWord(text)
  if (!w) return []
  const word = parted(w.word)
  return findLinks(word).flatMap((l) => {
    const t = trimmed(l, word)
    const at = t && { ...t, start: w.at + t.start, end: w.at + t.end }
    return at && (!markdown || bareAt(at, text)) ? [at] : []
  })
}

/** the list a paragraph is begun as, when the space just typed ends `1. `, `- ` or `* ` at its start: `text` is all before the caret */
export const typedList = (text: string): 'bullet' | 'number' | undefined => (text === '1. ' ? 'number' : text === '- ' || text === '* ' ? 'bullet' : undefined)

/** the quotes of a language: opening and closing double, opening and closing single; `''`: left as typed */
const QUOTES: [langs: string, quotes: string][] = [
  ['de-ch de-li fr-ch it-ch rm', '«»‹›'],
  ['pt-br es-mx es-us es-419 es-ar es-co es-cl es-pe', '“”‘’'],
  ['de cs sk sl bg is lt et mk', '„“‚‘'],
  ['pl hr bs', '„”‚’'],
  ['hu', '„”»«'],
  ['ro', '„”«»'],
  ['es it pt ca gl eu el', '«»“”'],
  ['ru uk be', '«»„“'],
  ['no nb nn', '«»‘’'],
  ['fr', '«»‘’'],
  ['sv fi', '””’’'],
  ['ar fa he iw ur ja', ''],
]

export function quotesOf(lang: string | undefined): string {
  const tag = (lang ?? '').toLowerCase().replace(/_/g, '-')
  const of = (l: string) => QUOTES.find(([langs]) => langs.split(' ').includes(l))?.[1]
  return of(tag) ?? of(tag.split('-')[0]) ?? '“”‘’'
}

/** a change of the text [at, end): other text in its place, or (`sup`) set as superscript */
export interface Retyped {
  at: number
  end: number
  text?: string
  sup?: boolean
}

const SIGNS: Record<string, string> = { c: '©', r: '®', tm: '™' }
const HALVES: Record<string, string> = { '1/2': '½', '1/4': '¼', '3/4': '¾' }

/** what the character just typed changes: `text` is the paragraph up to it */
export function retyped(text: string, lang: string | undefined): Retyped | null {
  const end = text.length
  const c = text[end - 1]
  if (c === '"' || c === "'") return quote(text, lang)
  if (c === '.') return /(?:^|[^.])\.\.\.$/.test(text) && !address(text) ? { at: end - 3, end, text: '…' } : null
  if (c === ')') {
    // (not a function of one letter: f(c))
    const m = /(?:^|[^\p{L}\p{N}]|[\p{L}\p{N}]{2})\((c|r|tm)\)$/iu.exec(text)
    return m && !address(text) ? { at: end - m[1].length - 2, end, text: SIGNS[m[1].toLowerCase()] } : null
  }
  if (!/\s/.test(c)) return null
  const w = lastWord(text)
  if (!w || findLinks(w.word, 1).length) return null
  const { at, word } = w
  if (word === '--') return c !== '\n' && /\S[^\S\n]+$/.test(text.slice(0, at)) ? { at, end: at + 2, text: '–' } : null
  const dash = /(?<=[\p{L}\p{N}.,!?)”’“»])--(?=[\p{L}\p{N}(“„«‘])/u.exec(word)
  if (dash) return { at: at + dash.index, end: at + dash.index + 2, text: '—' }
  const [, open, core] = /^([([„“"«‘']*)(.*?)[.,;:!?)\]”“"»’']*$/su.exec(word)!
  const from = at + open.length
  if (Object.hasOwn(HALVES, core)) return { at: from, end: from + 3, text: HALVES[core] }
  // (1st, 22nd, 13th: as English has them, in an English text)
  const n = /^(?:en\b|$)/i.test(lang ?? '') ? /^(\d{1,9})(st|nd|rd|th)$/.exec(core) : null
  if (n && n[2] === (/1\d$/.test(n[1]) ? 'th' : (['th', 'st', 'nd', 'rd'][Number(n[1].slice(-1))] ?? 'th'))) return { at: from + n[1].length, end: from + core.length, sup: true }
  return null
}

/** whether the word `text` ends in is an address, or the start of one */
const address = (text: string) => /(?:^|[^\p{L}])(?:[a-z][a-z0-9+.-]*:\/\/|www\.|mailto:)\S*$/iu.test(text.slice(-MAX_WORD))

function quote(text: string, lang: string | undefined): Retyped | null {
  const end = text.length
  const at = end - 1
  const of = quotesOf(lang)
  if (!of) return null
  const double = text[at] === '"'
  const [open, close] = double ? of : of.slice(2)
  let kept = at
  while (text[kept - 1] === GONE) kept--
  const before = text.slice(0, kept)
  const prev = before.at(-1) ?? ' '
  // (an apostrophe is no quote that closes: only where one was opened are the two told apart)
  const pending = open !== close && before.lastIndexOf(open) > before.lastIndexOf(close)
  if (address(text)) {
    // right behind an address it closes the quote opened before that; one of the address itself is as typed
    const word = /\S*$/.exec(before.slice(-MAX_WORD))![0]
    const start = before.length - word.length
    // (what opened it stands before the address; an apostrophe closes nothing)
    const lead = before.slice(0, start + /^[^\p{L}\p{N}]*/u.exec(word)![0].length).replace(/(\p{L})’(?=\p{L})/gu, '$1')
    const opened = open !== close ? lead.lastIndexOf(open) > lead.lastIndexOf(close) && word.lastIndexOf(close) <= word.lastIndexOf(open) : double ? lead.split(open).length % 2 === 0 : lead.endsWith(open)
    if (!opened || /[=&]$/.test(word) || word.split(text[at]).length % 2 === 0) return null
    return { at, end, text: (double && /^fr\b/i.test(lang ?? '') && of === '«»‘’' ? '\u00A0' : '') + close }
  }
  // French has a space inside its quotes, one the line does not break at
  const spaced = double && /^fr\b/i.test(lang ?? '') && of === '«»‘’'
  if (spaced && pending && prev === ' ') return { at: before.length - 1, end, text: '\u00A0' + close }
  const starts = /[\s([{<„“«‹‘‚/]/.test(prev) || (/[–—-]/.test(prev) && !pending) || (open !== '’' && prev === open)
  if (starts) return { at, end, text: open + (spaced ? '\u00A0' : '') }
  if (!double && !pending) return { at, end, text: '’' }
  return { at, end, text: (spaced ? '\u00A0' : '') + close }
}
