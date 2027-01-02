/**
 * The quotation marks of `<q>`. The source has none: a browser puts them around what the element holds
 * (`q::before { content: open-quote }`, HTML Standard, 15.3.4), by the language of the text around it or as the page's
 * style sheets say. For the reader they are text at the two ends of the element.
 */
import type { HElement, HNode } from './html'
import { declaredBy, unescapeCss } from './htmlcss'

/** by language: the mark that opens a quotation, those of one inside it, the mark that closes it (CLDR's, as Chromium has them) */
const MARKS = new Map(
  [
    ['„‚‘“', 'cs de et hr sk sl'], ['«“”»', 'ca el it pt-pt'], ['«‹›»', 'am fa fr-ch'], ['”’’”', 'fi he sv'], ['««»»', 'fr'],
    ['«‘’»', 'nb nn no'], ['„«»”', 'pl ro'], ['„’’”', 'sr'], ['”’‘“', 'ar ur'], ['„„““', 'bg lt'], ['「『』」', 'ja zh-hant'],
    ['‘‘’’', 'nl'], ['«„“»', 'ru uk'], ['„»«”', 'hu'], ['«”“»', 'fr-ca'],
  ].flatMap(([marks, langs]) => langs.split(' ').map((lang) => [lang, pairs(marks)] as const)),
)
const USUAL = pairs('“‘’”')

/** what opens and what closes a quotation, and then one inside it */
function pairs(marks: string): string[] {
  return [marks[0], marks[3], marks[1], marks[2]]
}

function marksIn(lang: string): string[] {
  for (let l = lang.slice(0, 35).toLowerCase().replace(/_/g, '-'); l; l = l.slice(0, Math.max(0, l.lastIndexOf('-')))) {
    const marks = MARKS.get(l)
    if (marks) return marks
  }
  return USUAL
}

/** the words of a value of `quotes` or `content`, and its strings as `"` and what they say */
const pieces = (value: string) => [...value.matchAll(/"(?:\\[^]|[^"\\])*"|'(?:\\[^]|[^'\\])*'|[^\s"']+/g)].map(([x]) => (/["']/.test(x[0]) ? `"${unescapeCss(x)}` : x.toLowerCase()))
/** a string that can stand in a text: no sign of a font of icons, nor a text put there without end */
const TEXT = /^"[^\p{C}]{0,16}$/u

/** the marks an element has by its `quotes`, as `pairs` has them (none: it shows none); undefined: by the language. `outer`: those of the element around it */
function marksOf(value: string | undefined, outer: string[] | undefined): string[] | undefined {
  const said = value === undefined ? [] : pieces(value)
  if (said[0] === 'none') return []
  if (said[0] === 'auto' || said[0] === 'initial') return undefined
  return said.length && said.length % 2 === 0 && said.every((x) => TEXT.test(x)) ? said.map((x) => x.slice(1)) : outer
}

/** the marks of a `<q>`: what it has before and behind what it holds ('': nothing); `fixed`: a style sheet says what they are, whatever its `quotes` are */
export interface QuoteMarks { open: string; close: string; fixed: boolean }

/**
 * Tells `put` of the marks of each `<q>` of the page. One around whole paragraphs, which HTML does not know, is left as
 * it is: its marks would be lines of their own. `block`: whether an element is one that ends the line.
 */
export function quoteMarks(page: HNode, sheets: string[], block: (el: HElement) => boolean, put: (q: HElement, marks: QuoteMarks) => void): void {
  const css = declaredBy(sheets)
  const sides = { open: declaredBy(sheets, 'before'), close: declaredBy(sheets, 'after') }
  /** how many quotations are open: a mark tells of it, whatever element it is of */
  let depth = 0
  const say = (q: HElement, marks: string[], side: 'open' | 'close') => {
    const rules = sides[side](q)
    let content = pieces(rules.get('content')?.value ?? `${side}-quote`)
    if (rules.get('display')?.value === 'none') content = []
    else if (!content.every((x) => /^(?:none|normal|(?:no-)?(?:open|close)-quote)$/.test(x) || TEXT.test(x))) content = [`${side}-quote`]
    let text = ''
    for (const x of content) {
      if (x[0] === '"') text += x.slice(1)
      const closes = x.endsWith('close-quote')
      if (closes && !depth) continue
      if (closes) depth--
      // (deeper than the marks go, the last two are said again)
      if (x === 'open-quote' || x === 'close-quote') text += marks[Math.min(depth * 2, marks.length - 2) + +closes] ?? ''
      if (x.endsWith('open-quote')) depth++
    }
    return { text, fixed: content.some((x) => /^"./u.test(x)) }
  }
  /** `outer`: the marks of the element around; whether the node holds a block */
  const walk = (node: HNode, lang: string, outer: string[] | undefined): boolean => {
    let blocks = false
    for (const k of Array.from(node.childNodes)) {
      if (k.nodeType !== 1) continue
      const el = k as HElement
      const marks = marksOf(css(el).get('quotes')?.value, outer)
      const into = () => walk(el, el.getAttribute('lang') ?? lang, marks)
      let holds: boolean
      if (el.tagName === 'Q') {
        // (the marks are those of the text it stands in, not of its own language)
        const shown = marks ?? marksIn(lang)
        const open = say(el, shown, 'open')
        holds = into()
        const close = say(el, shown, 'close')
        if (!holds && (open.text || close.text)) put(el, { open: open.text, close: close.text, fixed: open.fixed || close.fixed })
      } else holds = into()
      blocks ||= holds || block(el)
    }
    return blocks
  }
  walk(page, '', undefined)
}
