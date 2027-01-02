/**
 * The text of a slide on the clipboard, for other boxes and other programs: written and read by what writes and reads a
 * document's (`docxBodyHtml`, `htmlToParas`), with the sizes and fonts the text itself has. A list's bullet or number
 * is the list item's, never a character of the text.
 */
import { htmlToParas, type PastedPara } from '../../core/html'
import { dict } from '../../core/dict'
import { formatNumber } from '../../core/docx/numbering'
import { AUTO_TYPES, listCounter } from '../../core/pptx/numbering'
import { isSymbolFont } from '../../core/symbol'
import type { Block, Inline, RunSet, RunStyle } from '../../core/docx/types'
import type { TPara, PRunSet } from '../../core/pptx/types'
import { docxBodyHtml } from '../file/text'

/** the kind of number of a scheme, in a document's words; any other is written as 1., 2., 3. */
const NUM_FMTS: Record<string, string> = dict({ alphaLc: 'lowerLetter', alphaUc: 'upperLetter', romanLc: 'lowerRoman', romanUc: 'upperRoman' })

/** a run as it is copied: its characters, what is set on it (sizes as the file counts them, a font by its name) and its address */
export interface ClipRun {
  text: string
  set: PRunSet
  href?: string
}

export interface ClipPara {
  runs: ClipRun[]
  list?: 'bullet' | 'number'
  lvl: number
  /** the number of a numbered paragraph */
  n?: number
  /** the scheme of its number (`a:buAutoNum`), where it is not one of a list 1., 2., 3. */
  type?: string
  /** the mark of a bulleted one where it is not •; `own`: the page says it, it is not only the one of its depth */
  mark?: { text: string; own: boolean }
  algn?: TPara['algn']
}

export function clipHtml(paras: ClipPara[]): string {
  // An empty line the text begins or ends with is a line break of what was copied. As an empty list item, or as a last
  // paragraph, it would be written and read as nothing: it is a paragraph of its own, each said
  const empty = paras.map((p) => !p.runs.some((r) => r.text))
  let lead = 0
  while (lead < paras.length && empty[lead]) lead++
  let end = paras.length
  while (paras.length > 1 && end && empty[end - 1]) end--
  const blocks = paras.slice(0, end).map((q, i): Block => {
    const p = paras.length > 1 && i < lead ? { ...q, list: undefined, algn: undefined } : q
    const runs = p.runs.map((r): Inline => {
      const { b, i, u, strike, color, sz, font, hl, baseline } = r.set
      const s: RunStyle = { b, i, u: u ? 'single' : undefined, strike, color: color ?? undefined, sz, font, hl: hl ?? undefined, va: baseline ? (baseline > 0 ? 'sup' : 'sub') : undefined }
      return { t: 'text', text: r.text, s, ...(r.href ? { href: r.href } : {}) }
    })
    const fmt = NUM_FMTS[/^(?:alpha|roman)[LU]c/.exec(p.type ?? '')?.[0] ?? ''] ?? 'decimal'
    const list = p.list && { marker: { text: p.list === 'number' ? `${formatNumber(p.n ?? 1, fmt)}.` : '•', s: {}, tab: true, ...(p.list === 'number' ? { num: { n: p.n ?? 1, fmt } } : {}) }, lst: p.list === 'number' ? ('number' as const) : ('bullet' as const) }
    // (a list's depth is told by its indent, in the steps of a document's)
    return { t: 'p', ps: { ...(p.list ? { indL: 36 * (p.lvl + 1) } : {}), ...(p.algn && p.algn !== 'left' ? { align: p.algn === 'dist' ? 'distribute' : p.algn } : {}) }, runs, ...list }
  })
  return docxBodyHtml(blocks, undefined, 'clipboard', true) + '\n<p><br></p>'.repeat(paras.length - end)
}

/** the font a style names first: its name alone */
const fontName = (css: string) => css.split(',')[0].replace(/['"]/g, '').trim()

/** what is set on a run that was read: nothing it does not say */
function setOf(d: RunSet, href: string | undefined): PRunSet {
  const set: PRunSet = {}
  if (d.b != null) set.b = d.b
  if (d.i != null) set.i = d.i
  if (d.strike != null) set.strike = d.strike
  // (a link's own colour and underline are the deck's to give)
  if (d.u && !href) set.u = d.u !== 'none'
  if (d.color && d.color !== 'auto' && !href) set.color = d.color
  if (d.sz) set.sz = d.sz
  if (d.font) set.font = fontName(d.font)
  if (d.hl && d.hl !== 'none') set.hl = d.hl
  if (d.va && d.va !== 'baseline') set.baseline = d.va === 'sup' ? 30 : -25
  if (href) set.link = href
  return set
}

const MARKS = { disc: undefined, circle: '○', square: '■' }

/** what is said of the lists of a paste: the numbers their items have on the page, and the marks */
function lists(paras: PastedPara[]): Pick<ClipPara, 'n' | 'type' | 'mark'>[] {
  const last = new Map<object | undefined, number[]>()
  // (as a slide counts the items of lists that begin at 1)
  const count = listCounter()
  return paras.map((p) => {
    const lvl = Math.min(8, p.level ?? 0)
    if (p.list !== 'number') {
      count({ lvl, plain: !p.list, text: !!p.runs.length })
      if (p.list !== 'bullet') return {}
      const text = p.mark ? MARKS[p.mark] : lvl ? (lvl > 1 ? '■' : '○') : undefined
      return text ? { mark: { text, own: !!p.mark } } : {}
    }
    let of = last.get(p.listId)
    if (!of) last.set(p.listId, (of = []))
    const n = p.down ?? p.start ?? (of[lvl] ?? 0) + 1
    of[lvl] = n
    of.length = lvl + 1
    const type = AUTO_TYPES[p.fmt ?? 'decimal'] ?? 'arabicPeriod'
    const startAt = type === 'arabicPeriod' ? count.startFor(lvl, type, n) : n
    count({ lvl, auto: { type, startAt }, plain: false, text: true })
    return { n, ...(type === 'arabicPeriod' && startAt === 1 ? {} : { type }) }
  })
}

/** the paragraphs of HTML from the clipboard: their text. Pictures are left out, a table is its lines */
export function clipRead(html: string): ClipPara[] {
  const read = htmlToParas(html, true, { tables: false, paste: true })
  const said = lists(read)
  const paras = read.map((p, i): ClipPara => {
    const runs: ClipRun[] = []
    for (const r of p.runs) {
      if (r.t !== 'text' && r.t !== 'ref') continue
      const href = r.t === 'text' ? r.href : undefined
      const set = setOf((r.t === 'text' && r.d) || {}, href)
      // (the drawn character of a symbol font, as `clipHtml` writes it: that font has no such character)
      if (set.font && isSymbolFont(set.font) && !/[\u0000-\u00ff\uf000-\uf0ff]/.test(r.text)) delete set.font
      // (no formula is put into a slide: its TeX, between the delimiters that say it is one)
      const text = r.t === 'ref' && r.math ? r.math.delim + r.text + r.math.delim : r.text
      if (text) runs.push({ text, set, ...(href ? { href } : {}) })
    }
    return { runs, lvl: Math.min(8, p.level ?? 0), ...(p.list ? { list: p.list } : {}), ...said[i], ...(p.align ? { algn: p.align } : {}) }
  })
  return paras.some((p) => p.runs.length) ? paras : []
}
