/**
 * A Markdown file saved after it was edited as a document. The save is a function of the file it was opened from and
 * the document as it is now, never of an earlier save: each unit of the document (see held.ts) is tied to the unit of
 * the file whose paragraph number it has, and
 *   - one that is as the file has it keeps its lines;
 *   - an edited one gets the changed characters written into its lines, escaped for where they go;
 *   - if that does not pass, the unit is written again behind the marks its lines had;
 *   - and last from the document alone.
 * Each unit is judged by itself (see `judge`): the text written must read as the unit of the document, hold nothing
 * live (HTML, a link, a picture, a reference…) that neither its source nor the document has, and keep what of the source
 * the edit did not touch. Only the units that fail are written another way, and their neighbours when nothing else
 * helps: never the whole file. Lines that are no unit (blank lines, link definitions, front matter) stay as they are.
 */
import { awayWords, cleanAddress, cleanAlt, refusedAddress } from '../docx/away'
import { bare, safeHref } from '../url'
import type { Block, Inline } from '../docx/types'
import { BOLD, CODE, ITALIC, ITEM_PID, key, marksKey, nothing, numberOf, ownLine, pictureId, same, settle, STRIKE, SUB, SUP, unitsOfDoc, unitsOfSource, type DocUnit, type PictureIds, type Run, type SourceNote, type SourceUnit, type SourceUnits, type Unit, type Unsaid, type Whole } from './held'
import { frontLines, htmlBlockLines, ruledFront } from './blocks'
import { rulesApart, saysNothing, type RuleNumbers } from './rules'
import { mergeSource, type MadeTable } from '../plainmerge'
import { paragraphOrder, type ImportPara } from '../convert'
import { citedIn, htmlPids, innerKey, takeOut, unnumbered, type PartSaved, type SavePart } from './cellsave'
import { filledParas, MARKED } from './htmlcells'
import { htmlBlock } from './htmlblock'
import { grantedBits } from './inlinehtml'
import { heldText } from './control'
import { destination, escape, WORD } from './escape'
import { NOTE_MARK, normalizeLabel, TAG } from './inline'
import type { Construct } from './tree'
import { constructOf, idsOf, placesOf, resolve, runLists, titleOf, type Resolved, type Table as Constructs } from './marks'
import { quoted, titleIn } from './titles'
import { findMath } from '../math/scan'

/** what of the file or the document the saved text does not hold */
export type Loss = 'link' | 'picture' | 'html' | 'footnote' | 'math' | 'charref' | 'container' | 'content' | Unsaid

export interface Lost {
  what: Loss
  /** the first words of the paragraph it is in */
  at: string
}

export interface Saved {
  text: string
  lost: Lost[]
  /** the paragraphs of the document that are of blocks of HTML of the file, by their ids: see `unlooked` */
  html?: Set<number>
}

interface Line {
  text: string
  /** its line break; undefined: the file's usual one */
  eol?: string
}

interface File {
  lines: string[]
  eols: string[]
  units: SourceUnit[]
  cut: Int32Array
  front: number
  /** it is no file but the Markdown in a cell of one */
  part: boolean
  /** the lines of each footnote the document still has a mark of; `text`: only in a code block, where it is text, and so is the footnote */
  notes: { from: number; to: number; text: boolean }[]
  /** the lines of the others, which go with their last mark */
  gone: Uint8Array
  /** the lines that are a block of HTML */
  html: Set<number>
}

/**
 * How an edited unit is written: the changed characters in its lines, found from the nearer end (0) or the other (1);
 * anew behind the marks its lines had (2); anew altogether (3). One as the file has it keeps its lines up to 2.
 */
type Level = 0 | 1 | 2 | 3

// ---------------------------------------------------------------- inline text

/** a line's first characters that would make it a heading, a quote, a list item, a rule or a table's line */
function lead(line: string): string {
  return line.replace(/^(\s*)(#{1,6}(?=\s|$)|>|[-+*](?=\s|$)|\d+(?=[.)](\s|$))|=+\s*$|-+\s*$|\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$|:(?=-))/, (_, sp: string, m: string) =>
    /^\d/.test(m) ? `${sp}${m}\\` : `${sp}\\${m}`,
  )
}

/** HTML that only its own end closes (a comment, `<pre>`…) and has not got it: all below it would be in it */
const unclosed = (lit: string) =>
  [[/^<!--/, /-->/], [/^<\?/, /\?>/], [/^<!\[CDATA\[/, /\]\]>/], [/^<(?:script|pre|style|textarea)(?=[\s>]|$)/i, /<\/(?:script|pre|style|textarea)>/i]].some(([open, end]) => open.test(lit) && !end.test(lit))

/** `s` without the spaces at its end (a pattern would look for them in all of it) */
function unspaced(s: string): string {
  let n = s.length
  while (n && (s[n - 1] === ' ' || s[n - 1] === '\t')) n--
  return s.slice(0, n)
}

function codeSpan(text: string, cell: boolean): string {
  let n = 0
  for (const m of text.matchAll(/`+/g)) n = Math.max(n, m[0].length)
  const fence = '`'.repeat(n + 1)
  const pad = text.startsWith('`') || text.endsWith('`') || (text.startsWith(' ') && text.endsWith(' ') && text.trim()) ? ' ' : ''
  return `${fence}${pad}${cell ? text.replace(/\|/g, '\\|') : text}${pad}${fence}`
}

/** of the elements around a run, the outermost whose tags are not yet written around it (`used`): see `inline` */
const within = (r: Run, used: Set<Construct>): Construct | undefined => r.wraps?.find((w) => !used.has(w))

/** (those with no mark are said by their tag everywhere) */
const MARKS: [number, string, string][] = [
  [BOLD, '**', 'strong'],
  [ITALIC, '*', 'em'],
  [STRIKE, '~~', 'del'],
  [SUP, '', 'sup'],
  [SUB, '', 'sub'],
]

const PUNCT = /[\p{P}\p{S}]/u

/**
 * Whether marks around the runs from `from` to `to` would not be read: inside a word, next to punctuation, `**(a)**`
 * stays text (CommonMark's flanking rules). A tag says it there.
 */
function unflanked(runs: Run[], from: number, to: number, used: number): boolean {
  const edge = (r: Run, last: boolean) => (r.m & (SUP | SUB) & ~used || r.wraps || (last ? r.post : r.pre) ? '<' : r.math ? '$' : r.pic !== undefined ? '!' : r.m & CODE ? '`' : r.href ? '[' : (r.t.at(last ? -1 : 0) ?? ''))
  const beside = (r: Run | undefined, last: boolean) => !!r && !r.math && r.pic === undefined && !r.href && !(r.m & CODE) && WORD.test(r.t.at(last ? -1 : 0) ?? '')
  // (a space at an edge: the run beside it has the mark too, inside another one that ends there)
  if (/\s/.test(edge(runs[from], false)) || /\s/.test(edge(runs[to - 1], true))) return true
  return (PUNCT.test(edge(runs[from], false)) && beside(runs[from - 1], true)) || (PUNCT.test(edge(runs[to - 1], true)) && beside(runs[to], false))
}

interface Picture {
  /** the `<img>` tag the file writes it as, and the alt text that tag says */
  tag?: { lit: string; alt: string }
  alt: string
  src: string
}

/** what a writing looks up: the pictures by number, and the constructs of the file by mark */
class Known extends Map<number, Picture> {
  /** the labels of the footnotes: of those with a mark, and of the definitions that are text while nothing calls them */
  readonly called = new Set<string>()
  readonly uncalled = new Set<string>()
  constructor(readonly table: Constructs) {
    super()
  }
}

/**
 * the Markdown of runs; a hard break is "\\\n". `html`: they stand in a block of HTML (see `escape`), where marks are tags.
 * `tags`: the marks written as tags all the same
 */
function inline(runs: Run[], pictures: Known, cell = false, html = false, head = cell, tags = 0): string {
  runs = resolve({ k: 'text', q: 0, depth: 0, h: 0, list: 0, num: 0, runs }, pictures.table).unit.runs as Run[]
  // (two "$" of different runs may make a formula of what stands between)
  const dollars = findMath(runs.map((r) => (r.m & CODE ? ' ' : r.t)).join('')).length > 0
  const text = (t: string): string => bareLinks(t, cell, dollars, html)
  // the elements of HTML that are around what is being written
  const around = new Set<Construct>()
  const write = (from: number, to: number, link: boolean, used: number): string => {
    let out = ''
    for (let i = from; i < to; ) {
      const r = runs[i]
      // the mark that goes on longest from here is written around the others
      let end = i
      let wrap: ((s: string) => string) | null = null
      let flag = 0
      let linked = false
      let element: Construct | undefined
      // (an address that would take what follows it into itself stands in angle brackets: `<http://a.com>x`)
      const own = !!r.href && !r.link && r.raw === undefined && bare(r.t, r.href) && !titleOf(r, pictures.table)
      const angle = own && !link && !html && (r.angle || !startsThere(r, runs[i - 1]) || !endsThere(runs, i + 1)) && (r.href === r.t || r.href === 'mailto:' + r.t) && !/[\s<>]/.test(r.t)
      // (bold, or in an element, that is not written yet: that goes around the brackets)
      if (angle && !MARKS.some(([bit]) => r.m & bit & ~used) && !within(r, around)) {
        out += `<${cell ? r.t.replace(/\|/g, '\\|') : r.t}>`
        i++
        continue
      }
      // (the address of an `<a>` is in its tag)
      if (!link && r.href && !angle && !(own && (html || startsThere(r, runs[i - 1])) && endsThere(runs, i + 1)) && !r.wraps?.some((w) => w.href)) {
        let j = i
        // (a formula and a footnote's mark have no address of their own; the link of the file goes around them)
        const within = (x: Run) => x.link === r.link && (x.href === r.href || (!!r.link && !!(x.math || x.note)))
        // (two links to one address are one only with one title; what was typed into a link says none)
        let title: string | undefined
        let copy: string | undefined
        for (; j < to && within(runs[j]); j++) {
          const of = titleOf(runs[j], pictures.table)
          // (one of the file and a copy of it are two)
          const id = r.link && idsOf(runs[j]).find((x) => constructOf(pictures.table, x) === r.link)
          if ((of !== undefined && title !== undefined && of !== title) || (id && copy && id !== copy)) break
          title ??= of
          copy ??= id
        }
        const href = r.href
        const c = r.link
        const noted = !!runs[i - 1]?.note && out.endsWith(']')
        end = j
        linked = true
        wrap = (s) => {
          // (a reference stays one, a title stays: the link as it was, when its text and its address are)
          // (its line breaks, where it stands in a block of HTML, are `SOFT` here)
          const as = (lit: string) => (s.includes(SOFT) ? lit.replace(/\n/g, SOFT) : lit)
          // (right behind a footnote's mark `[label]` would be the address of the mark: its first letter is written as a number, and the link says its own)
          const alone = noted && c?.kind === 'reference' && (c.lit === `[${s}]` || c.lit === `[${s}][]`)
          if (alone) s = s.replace(/^[\p{L}\p{N}]/u, (x) => `&#${x.codePointAt(0)};`)
          if (c && !alone && (as(c.lit).startsWith(`[${s}]`) || c.lit === `<${s}>`))
            // (`[label]` alone would take a link, a footnote's mark or a bracket behind it for its address)
            return as(c.lit) + (c.kind === 'reference' && c.lit === `[${s}]` && (runs[j]?.href || runs[j]?.note || (runs[j]?.raw?.[0] === '[' && !(runs[j].m & ~runs[j - 1].m)) || runs[j]?.t[0] === '(') ? '[]' : '')
          if (c?.kind === 'reference' && !alone) {
            const label = /\]\[([^[\]]+)\]$/.exec(c.lit)?.[1] ?? c.shown
            return `[${s}][${as(cell ? label.replace(/\|/g, '\\|') : label)}]`
          }
          return `[${s}](${destination(href, cell, html)}${title ? quoted(title, cell, html) : ''})`
        }
      }
      for (const [bit, mark, tag] of MARKS) {
        if (used & bit || !(r.m & bit)) continue
        let j = i
        while (j < to && runs[j].m & bit) j++
        if (j > end) {
          end = j
          flag = bit
          linked = false
          wrap = html || !mark || tags & bit || unflanked(runs, i, j, used) ? (s) => `<${tag}>${s}</${tag}>` : (s) => `${mark}${s}${mark}`
        }
      }
      // (an element goes around what it was around, and says the marks it gives: before a sign that says the same)
      const w = within(r, around)
      if (w) {
        let j = i
        while (j < to && runs[j].wraps?.includes(w)) j++
        if (j >= end) {
          end = j
          flag = w.bits ?? 0
          linked = false
          element = w
          const bar = (s: string) => (cell ? s.replace(/\|/g, '\\|') : s)
          wrap = (s) => `${bar(w.lit)}${s}${bar(w.end!)}`
        }
      }
      if (wrap) {
        if (element) around.add(element)
        const inner = write(i, end, link || linked || !!element?.href, used | flag)
        if (element) around.delete(element)
        // (a "!" before a link would make a picture of it)
        if (linked && /(?<!\\)!$/.test(out)) out = out.slice(0, -1) + '\\!'
        out += wrap(inner)
        i = end
        continue
      }
      if (r.pre) out += cell ? r.pre.replace(/\|/g, '\\|') : r.pre
      // (a "$" against a formula would be read as part of its marks)
      if (r.raw !== undefined && !r.note && calls(r.raw, !i && !head && runs[1]?.t[0] === ':', pictures)) out += text(r.t)
      else if (r.raw !== undefined) {
        const raw = r.t.includes(SOFT) ? r.raw.replace(/\n/g, SOFT) : r.raw
        // (a `|` would end a cell, inside what is written as it was too)
        out += cell ? raw.replace(/\|/g, '\\|') : raw
      }
      else if (r.math) {
        // (a `$$` on a line of its own stays one, whatever now stands before or behind the formula)
        if (!cell && out && ownLine(r, false) && !out.endsWith('\n')) out = `${unspaced(out)}\n`
        const tex = r.math.tex.replace(/\n/g, TEX)
        out = `${out.replace(/(?<!\\)\$$/, '\\$')}${r.math.delim}${tex}${r.math.delim}`
        // (a tag on a line of its own would begin a block of HTML, which ends the paragraph: it stays behind the `$$`)
        const next = runs.slice(i + 1, i + 3).find((x) => x.math || x.pic !== undefined || x.t.trim())
        if (!cell && ownLine(r, true) && runs[i + 1] && runs[i + 1].t !== '\n' && !/^\s*<[A-Za-z!?/]/.test(next?.raw ?? next?.t ?? '')) out += '\n'
      }
      else if (r.pic !== undefined) {
        const p = pictures.get(r.pic)
        const title = titleOf(r, pictures.table, 'p')
        // (a picture the file has as a tag is written as that tag, with its width)
        if (p?.tag && p.tag.alt === (r.alt ?? '')) out += cell ? p.tag.lit.replace(/\|/g, '\\|') : p.tag.lit
        else if (p) out += `![${escape(r.alt ?? '', cell, undefined, html)}](${destination(p.src, cell, html)}${title ? quoted(title, cell, html) : ''})`
      } else if (r.t === '\n') out += cell ? '<br>' : '\\\n'
      else if (r.m & CODE & ~used) out += codeSpan(r.t, cell)
      else {
        let t = text(r.t)
        if (runs[i - 1]?.math && r.t.startsWith('$')) t = t.replace(/^\$/, '\\$')
        // (against a footnote's mark a "(" would make a link of it, and a ":" behind the first of a paragraph a definition)
        if (!html && runs[i - 1]?.note && (t[0] === '(' || (i === 1 && !head && t[0] === ':'))) t = '\\' + t
        // (an address against the "[" of a link would take that into itself: it is text, and no address)
        if (!html && !r.href && (runs[i + 1]?.href || runs[i + 1]?.pic !== undefined)) {
          let word = t.length
          while (word && !/[\s<`]/.test(t[word - 1])) word--
          t = t.slice(0, word) + t.slice(word).replace(/https?(?=:\/\/)|www(?=\.)/i, '$&\\')
        }
        out += t
      }
      if (r.post) out += cell ? r.post.replace(/\|/g, '\\|') : r.post
      i++
    }
    return out
  }
  return respaced(write(0, runs.length, false, 0), runs)
}

/** a comment that had a space on each side goes between the two again */
function respaced(text: string, runs: Run[]): string {
  const comments = runs.flatMap((r) => r.spaced ?? [])
  if (!comments.length) return text
  let out = ''
  // (they stand in the order of the runs: one pass over the text)
  let [taken, from] = [0, 0]
  for (const c of comments) {
    const at = text.indexOf(c, from)
    if (at < 0) continue
    const end = at + c.length
    from = end
    if (at - 2 >= taken && text[at - 1] === ' ' && text[at - 2] === ' ') {
      out += `${text.slice(taken, at - 1)}${c} `
      taken = end
    } else if (text[end] === ' ' && text[end + 1] === ' ') {
      out += `${text.slice(taken, at)} ${c} `
      taken = end + 2
    }
  }
  return (out + text.slice(taken)).replace(/^ +/, '')
}

/** whether an address written bare before the runs at `from` ends where it does: what follows would not be read into it (of a `*`, the backslash before it would) */
function endsThere(runs: Run[], from: number): boolean {
  let next = ''
  for (let i = from; i < runs.length && !/\s/.test(next); i++) next += runs[i].math || runs[i].pic !== undefined ? '$' : runs[i].t
  return /^[?!.,:'"]*(\s|<|$)/.test(next)
}

/** the label of a mark `[^label]`, as labels compare */
const labelIn = (mark: string) => normalizeLabel(mark.slice(1, -1))

/** whether the text `raw`, a `[^label]`, would be a footnote's mark in the file; `first`: with a ":" behind it, at the start of a paragraph */
function calls(raw: string, first: boolean, known: Known): boolean {
  if (NOTE_MARK.exec(raw)?.[0] !== raw) return false
  return known.called.has(labelIn(raw)) || (!first && known.uncalled.has(labelIn(raw)))
}

/** whether an address written bare behind the run `before` is read as one from its first character on */
function startsThere(r: Run, before: Run | undefined): boolean {
  if (!before) return true
  if (before.math || before.pic !== undefined || before.href || before.m & CODE) return false
  const last = before.t.at(-1) ?? ''
  return r.href!.startsWith('mailto:') ? !/[\w.+/-]/.test(last) : /[\s*_~(]/.test(last)
}

/** text with addresses written bare: they are read as links of themselves, which is the text to the reader */
function bareLinks(s: string, cell: boolean, dollars?: boolean, html = false): string {
  let out = ''
  let last = 0
  for (const m of s.matchAll(/(?:https?:\/\/|www\.)[^\s<`]+|[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g)) {
    out += escape(s.slice(last, m.index), cell, dollars, html) + m[0]
    last = m.index + m[0].length
  }
  return out + escape(s.slice(last), cell, dollars, html)
}

// ---------------------------------------------------------------- the changed characters

/** a unit's text as one string, a formula or a picture one character */
const flat = (u: Unit): string => (u.k === 'code' ? u.text : u.k === 'text' ? u.runs.map((r) => (r.math || r.pic !== undefined ? '\uFFFC' : r.t)).join('') : '')

/** what stands beside each formula on lines of its own */
function ownNeighbours(u: Unit): string {
  if (u.k !== 'text') return ''
  const text = flat(u)
  let at = 0
  let out = ''
  for (const r of u.runs) {
    const n = r.math || r.pic !== undefined ? 1 : r.t.length
    if (ownLine(r, true)) out += `>${text.charAt(at + 1)}`
    if (ownLine(r, false)) out += `<${text.charAt(at - 1)}`
    at += n
  }
  return out
}

/** a formula, or a picture by its address or by reference, in a line of the source; and the last one of a line */
const OBJECT = /\$\$?[^$]*\$\$?|!\[[^\]]*\](?:\([^)]*\)|\[[^\]]*\])?/
const LAST_OBJECT = new RegExp(`(${OBJECT.source})(?![^]*(\\$|!\\[))`)

/**
 * The lines of an edited unit with the changed characters written into them, or null. Where they stand is found by
 * walking the unit's text through its own lines: a proposal, which the reader then judges.
 */
function splice(file: File, o: SourceUnit, u: DocUnit, other: boolean, cell = false, html = false): string[] | null {
  const a = flat(o)
  const b = flat(u)
  if (a === b || !a) return null
  // (the writing anew gives a formula on lines of its own its lines; characters put beside it would join them)
  if (ownNeighbours(o) !== ownNeighbours(u)) return null
  let at = 0
  while (at < a.length && a[at] === b[at]) at++
  let end = 0
  while (end < a.length - at && end < b.length - at && a[a.length - 1 - end] === b[b.length - 1 - end]) end++
  const lines = file.lines.slice(o.from, o.to + 1)
  const fenced = o.k === 'code' && /^(```|~~~)/.test(file.lines[o.from].slice(Math.max(0, file.cut[o.from])))
  const first = fenced ? 1 : 0
  const last = fenced && lines.length > 1 ? lines.length - 2 : lines.length - 1
  // (the characters of the text are looked for in the lines without their HTML: a `<br>` there is the break it is)
  const { seen, width } = stepped(lines, o.made)
  // where each character of the text stands: line and column
  const pos: [number, number][] = []
  const skip = /^[☐☑] /.test(a) && o.k === 'text' && o.list ? 2 : 0
  // from the end nearer the change, so that what is far from it (a reference, an escape) need not be understood
  const backward = end <= at !== other
  if (backward) {
    let k = a.length - 1
    for (let y = last; y >= first && k >= skip; y--) {
      const line = seen[y]
      const start = Math.max(0, file.cut[o.from + y])
      let j = line.length
      // (a line's end is a line break of the text, or the space between two lines of a paragraph)
      if (y < last && (a[k] === '\n' || a[k] === ' ')) pos[k--] = [y, line.length]
      for (; k >= skip; k--) {
        const c = a[k]
        // (a `<br>` in the line, else the line's end)
        if (c === '\n' && !(j > start && line.lastIndexOf('\n', j - 1) >= start)) break
        if (c === '\uFFFC') {
          const m = LAST_OBJECT.exec(line.slice(start, j))
          if (!m) break
          j = start + m.index
          pos[k] = [y, j + m[0].length - 1]
          continue
        }
        const found = j > start ? line.lastIndexOf(c, j - 1) : -1
        if (found < start) break
        pos[k] = [y, found]
        j = found
      }
    }
  } else {
    let k = skip
    for (let y = first; y <= last && k < a.length; y++) {
      const line = seen[y]
      let j = Math.max(0, file.cut[o.from + y])
      for (; k < a.length; k++) {
        const c = a[k]
        // (a line's end is a line break, or a space between two lines of a paragraph)
        if (y < last && ((c === '\n' && !line.includes('\n', j)) || (c === ' ' && !line.slice(j).includes(' ')))) {
          pos[k++] = [y, line.length]
          break
        }
        if (c === '\uFFFC') {
          const m = OBJECT.exec(line.slice(j))
          if (!m) break
          pos[k] = [y, j + m.index + m[0].length - 1]
          j += m.index + m[0].length
          continue
        }
        const found = line.indexOf(c, j)
        if (found < 0) break
        pos[k] = [y, found]
        j = found + 1
      }
    }
  }
  // which characters of the new text are code, where nothing is escaped
  const code: boolean[] = []
  // (in a `<code>` element Markdown is read, unlike in a code span)
  if (u.k === 'text') for (const r of u.runs) for (let n = r.math || r.pic !== undefined ? 1 : r.t.length; n > 0; n--) code.push(!!(r.m & CODE & ~grantedBits(r.mk)))
  const dollars = findMath(b).length > 0
  // each stretch changed, the last first, so that where the earlier ones stand holds
  const out = [...lines]
  for (const [a0, a1, b0, b1] of hunks(a, b, at, end).reverse()) {
    // from just after the character before the change to the last one changed
    const before = a0 ? pos[a0 - 1] : undefined
    const from: [number, number] | undefined = a0 ? before && [before[0], before[1] + (width.get(`${before[0]},${before[1]}`) ?? 1)] : pos[0]
    const lastOld = a1 > a0 ? pos[a1 - 1] : undefined
    const to: [number, number] | undefined = lastOld ? [lastOld[0], lastOld[1] + (width.get(`${lastOld[0]},${lastOld[1]}`) ?? 1)] : from
    if (!from || !to) return null
    let put = b.slice(b0, b1)
    if (o.k !== 'code' && /[\n\uFFFC]/.test(put)) return null
    // (typed after an address in angle brackets: after the bracket, or it is part of the address)
    // (in an address in angle brackets what is typed against its end is of it, but for a sentence's punctuation)
    if (a1 === a0 && out[from[0]][from[1]] === '>' && /<[^<>\s]+$/.test(out[from[0]].slice(0, from[1])) && (/^[\s.,;:!?)\]'"<]/.test(put) || !/<(?:[a-z][a-z0-9+.-]+:|[^<>\s]+@)[^<>\s]*$/i.test(out[from[0]].slice(0, from[1])))) from[1] = to[1] = from[1] + 1
    // (typed at the edge of something shown as text is outside it: it is one piece)
    if (a1 === a0 && from[0] === to[0]) from[1] = to[1] = beside(out[from[0]], from[1], o.made)
    if (o.k !== 'code') {
      if (b1 > b0 && code.slice(b0, b1).every(Boolean)) put = cell ? put.replace(/\|/g, '\\|') : put
      else {
        put = escapeTyped(out[from[0]].slice(0, from[1]), put, out[to[0]].slice(to[1]), cell, dollars, html)
        if (from[1] <= Math.max(0, file.cut[o.from + from[0]])) put = lead(put)
      }
    }
    // (typed against an address written bare, which would take it in: angle brackets close the address)
    const grown = a1 === a0 && /^[^\s<]/.test(put) && /(?<![<(\w])(https?:\/\/[^\s<>]*[^\s<>?!.,:*_~'"])([?!.,:*_~'"]+)$/.exec(out[from[0]].slice(0, from[1]))
    if (grown) {
      out[from[0]] = out[from[0]].slice(0, grown.index) + `<${grown[1]}>` + out[from[0]].slice(grown.index + grown[1].length)
      from[1] += 2
      to[1] = from[1]
    }
    const joined = out[from[0]].slice(0, from[1]) + put + out[to[0]].slice(to[1])
    const prefix = lines[from[0]].slice(0, Math.max(0, file.cut[o.from + from[0]])).replace(/[^>\t]/g, ' ')
    out.splice(from[0], to[0] - from[0] + 1, ...joined.split('\n').map((l, i) => (i ? prefix + l : l)))
  }
  return out
}

/** an address as a reader takes it where it stands bare or in angle brackets */
const ADDRESS = /(?<![^\s*_~(<])(?:https?:\/\/|www\.)[^\s<>`]+|[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g

/**
 * Text typed between `before` and `after`, escaped, but for what of it is of an address there: an address is read as it
 * stands, so a backslash written into it would be part of it.
 */
function escapeTyped(before: string, put: string, after: string, cell: boolean, dollars: boolean, html: boolean): string {
  let out = ''
  let done = 0
  for (const m of (before + put + after).matchAll(ADDRESS)) {
    const a = Math.max(done, m.index - before.length)
    const b = Math.min(put.length, m.index + m[0].length - before.length)
    if (b <= a) continue
    out += escape(put.slice(done, a), cell, dollars, html) + put.slice(a, b)
    done = b
  }
  return out + escape(put.slice(done), cell, dollars, html)
}

/** the lines with their HTML blanked, a `<br>` as a line break of the length of its tag (`width`, by line and column) */
function stepped(lines: string[], made: Construct[]): { seen: string[]; width: Map<string, number> } {
  const width = new Map<string, number>()
  const html = made.filter((c) => c.id && (c.kind === 'wrap' || c.kind === 'point' || c.kind === 'br' || (c.kind === 'picture' && c.lit.startsWith('<'))))
  const ends = made.filter((c) => c.kind === 'end')
  if (!html.length && !ends.length) return { seen: lines, width }
  const whole = lines.join('\n')
  const starts = [0]
  for (let i = whole.indexOf('\n'); i >= 0; i = whole.indexOf('\n', i + 1)) starts.push(i + 1)
  const lineOf = (at: number) => {
    let [lo, hi] = [0, starts.length - 1]
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1
      if (starts[mid] <= at) lo = mid
      else hi = mid - 1
    }
    return lo
  }
  // where each was last found, so that many of one are each found once
  const found = new Map<string, number>()
  const masked: { at: number; to: number; br: boolean }[] = []
  for (const c of [...html, ...ends].flatMap((c) => (c.kind === 'wrap' ? [c, { ...c, lit: c.end! }] : [c]))) {
    const at = whole.indexOf(c.lit, found.get(c.lit) ?? 0)
    if (at < 0) continue
    found.set(c.lit, at + c.lit.length)
    masked.push({ at, to: at + c.lit.length, br: c.kind === 'br' })
    if (c.kind === 'br') width.set(`${lineOf(at)},${at - starts[lineOf(at)]}`, c.lit.length)
  }
  let seen = ''
  let done = 0
  for (const m of masked.sort((a, b) => a.at - b.at)) {
    if (m.at < done) continue
    const blanked = whole.slice(m.at, m.to).replace(/[^\n]/g, '\0')
    seen += whole.slice(done, m.at) + (m.br ? '\n' + blanked.slice(1) : blanked)
    done = m.to
  }
  seen += whole.slice(done)
  // (the break of a `<br>` is not a line's end: the lines are as many as they were)
  const out: string[] = []
  let from = 0
  for (const line of lines) {
    out.push(seen.slice(from, from + line.length))
    from += line.length + 1
  }
  return { seen: out, width }
}

/** where text typed at column `col` of a line goes: not between what a construct shows and its own marks */
function beside(line: string, col: number, made: Construct[]): number {
  for (const c of made) {
    if (c.kind === 'link' || c.kind === 'reference' || c.kind === 'math' || !c.shown) continue
    for (let at = line.indexOf(c.lit); at >= 0 && at < col; at = line.indexOf(c.lit, at + 1)) {
      const end = at + c.lit.length
      if (col >= end) continue
      if (line.slice(at, col).endsWith(c.shown)) return end
      if (line.slice(col, end).startsWith(c.shown)) return at
    }
  }
  return col
}

/**
 * The stretches that differ, as [from, to) in the old text and in the new one: what is the same between two of them
 * stays where it is (the end of a line between two words typed). `at` and `end`: what the texts share at their ends.
 */
function hunks(a: string, b: string, at: number, end: number): [number, number, number, number][] {
  const n = a.length - at - end
  const m = b.length - at - end
  const whole: [number, number, number, number][] = [[at, at + n, at, at + m]]
  // (past this, one stretch: the time of a save stays in proportion to the file)
  if (!n || !m || n * m > 250_000) return whole
  const same = new Uint32Array((n + 1) * (m + 1))
  const w = m + 1
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--) same[i * w + j] = a[at + i] === b[at + j] ? same[(i + 1) * w + j + 1] + 1 : Math.max(same[(i + 1) * w + j], same[i * w + j + 1])
  const out: [number, number, number, number][] = []
  let open: [number, number] | null = null
  for (let i = 0, j = 0; i < n || j < m; ) {
    if (i < n && j < m && a[at + i] === b[at + j]) {
      if (open) out.push([at + open[0], at + i, at + open[1], at + j])
      open = null
      i++
      j++
      continue
    }
    open ??= [i, j]
    if (j >= m || (i < n && same[(i + 1) * w + j] >= same[i * w + j + 1])) i++
    else j++
  }
  if (open) out.push([at + open[0], at + n, at + open[1], at + m])
  return out
}

// ---------------------------------------------------------------- a unit written anew

interface Item {
  q: number
  list: 1 | 2
  /** the marker as written: "-", "3." */
  marker: string
  num: number
  /** the column its text begins at, past the quote marks */
  column: number
  /** what stands before every line in it but its first: spaces, and the marks of the quotes around it */
  inside: string
}

/** the marks of a line that begins an item, as they are before its other lines */
const insideOf = (first: string) => first.replace(/[^>\t]/g, ' ')

interface Writing {
  /** the items open above the unit being written, by depth */
  items: (Item | undefined)[]
}

const quotes = (q: number) => '> '.repeat(q)

/**
 * The marks of what stands in the item above of depth `depth`, `q` quotes around it, where quotes begin in an item
 * (`- > text`): the item's own, and those of the quotes in it. Undefined where all quotes are around the items: there the
 * marks of the quotes come first, then the indent.
 */
function inItem(w: Writing, q: number, depth: number): string | undefined {
  const item = w.items[depth]
  if (!item || q < item.q || (q === item.q && !/(?:^|>)[ \t]{2,}>/.test(item.inside))) return undefined
  return item.inside + quotes(q - item.q)
}

/** the marks before the first line of a unit, and before its others */
function marksFor(w: Writing, u: Unit): { first: string; rest: string; item?: Item } {
  const q = quotes(u.q)
  if (u.k === 'text' && u.list) {
    const above = u.depth > 1 ? w.items[u.depth - 1] : undefined
    const indent = above?.column ?? 2 * (u.depth - 1)
    const before = w.items[u.depth]
    const sibling = before && before.q === u.q && before.list === u.list ? before : undefined
    let marker = sibling?.marker ?? '-'
    if (u.list === 2) {
      const delimiter = sibling?.marker.slice(-1) ?? '.'
      const follows = sibling && u.num === sibling.num + 1
      // (a list that does not follow on is another one: another delimiter says so)
      const mark = sibling && !follows ? (delimiter === '.' ? ')' : '.') : delimiter
      // (a list written "1." at every item goes on so)
      const repeated = follows && Number(sibling.marker.slice(0, -1)) !== sibling.num
      marker = (repeated ? sibling.marker.slice(0, -1) : String(u.num)) + mark
    } else if (before && before.q === u.q && before.list !== u.list) marker = '-'
    const column = indent + marker.length + 1
    const lead = inItem(w, u.q, u.depth - 1) ?? q + ' '.repeat(indent)
    const first = `${lead}${marker} `
    return { first, rest: insideOf(first), item: { q: u.q, list: u.list, marker, num: u.num, column, inside: insideOf(first) } }
  }
  const lead = inItem(w, u.q, u.depth)
  if (lead !== undefined) return { first: lead, rest: lead }
  const indent = u.depth ? (w.items[u.depth]?.column ?? 2 * u.depth) : 0
  const marks = q + ' '.repeat(indent)
  return { first: marks, rest: marks }
}

// ---------------------------------------------------------------- links that are their own address

/** a link of the file whose text is its address: written bare, or in angle brackets */
interface Address {
  href: string
  text: string
  /** what stood against it, without a space */
  left: string
  right: string
  angle: boolean
}

/** those, by their marks */
type Addresses = Map<string, Address>

/** the mark of a run that says it is such a link's */
const addressMark = (r: Run, table: Constructs) =>
  idsOf(r).find((id) => {
    const c = constructOf(table, id)
    return !!c && c.kind === 'link' && (c.bare || c.lit === `<${c.shown}>`)
  })

/**
 * Runs as one text, a formula or a picture one character, and where each of its links is. What stands against a link
 * is the text beside it: not code, and not what is HTML or a footnote of the file.
 */
function linkGroups(runs: Run[], table: Constructs) {
  let text = ''
  let beside = ''
  const at: Run[] = []
  const groups: { from: number; to: number; href: string; mark?: string; text: string; left: string; right: string }[] = []
  for (const r of runs) {
    const object = !!r.math || r.pic !== undefined
    const t = object ? '\uFFFC' : r.t
    const other = !!(r.m & CODE) || idsOf(r).some((id) => ['html', 'tag', 'footnote', 'wrap'].includes(constructOf(table, id)?.kind ?? ''))
    const pos = text.length
    text += t
    beside += other ? '\uFFFC'.repeat(t.length) : t
    for (let k = 0; k < t.length; k++) at.push(r)
    const href = object ? undefined : r.href
    if (!href) continue
    const mark = addressMark(r, table)
    const last = groups[groups.length - 1]
    // (what was typed into it has no mark at all; one from another file is a link of its own)
    if (last?.href === href && last.to === pos && (last.mark === mark || !r.mk)) last.to += t.length
    else groups.push({ from: pos, to: pos + t.length, href, mark, text: '', left: '', right: '' })
  }
  for (const g of groups) {
    g.text = text.slice(g.from, g.to)
    let a = g.from
    while (a > 0 && !at[a - 1].href && !/[\s\uFFFC]/.test(beside[a - 1])) a--
    let b = g.to
    while (b < text.length && !at[b].href && !/[\s\uFFFC]/.test(beside[b])) b++
    g.left = beside.slice(a, g.from)
    g.right = beside.slice(g.to, b)
  }
  return { text, at, groups }
}

/** the links of the file written as their address, which follow their text */
function addressesOf(units: SourceUnit[], table: Constructs): Addresses {
  const out: Addresses = new Map()
  for (const u of units) {
    for (const runs of runLists(u)) {
      for (const g of linkGroups(runs, table).groups) {
        const c = g.mark ? constructOf(table, g.mark) : undefined
        if (c) out.set(g.mark!, { href: g.href, text: g.text, left: g.left, right: g.right, angle: !c.bare })
      }
    }
  }
  return out
}

/** whether a link's text is still of the address it had: the address, a part of it, it with more, or another address */
function ofAddress(t: string, was: string): boolean {
  let head = 0
  while (head < t.length && t[head] === was[head]) head++
  let tail = 0
  while (tail < t.length && t[t.length - 1 - tail] === was[was.length - 1 - tail]) tail++
  return /^(?:[a-z][a-z0-9+.-]*:|www\.)|@/i.test(t) || t.includes(was) || (t.length * 2 >= was.length && was.includes(t)) || head >= 4 || tail >= 4
}

/**
 * Runs of the document with each link that was its own address made what its text now says. Bare, it is plain text,
 * which a reader takes as a link where it reads as one, what was typed against it included. In angle brackets, it is
 * the address between them while that is one.
 */
function followed(runs: Run[], addresses: Addresses, table: Constructs): Run[] {
  const { text, groups } = linkGroups(runs, table)
  /** what becomes of each character that changes */
  const to = new Map<number, { href?: string; angle?: boolean }>()
  for (const g of groups) {
    // (a link the user made is as made, whatever the file has at the same address)
    const had = g.mark ? addresses.get(g.mark.split('~', 1)[0]) : undefined
    if (!had || had.href !== g.href) continue
    // what stands against it now that did not in the file
    const before = had.left ? !g.left.endsWith(had.left) : !!g.left
    const after = had.right ? !g.right.startsWith(had.right) : !!g.right
    // (what goes on as an address does, `/docs`, `?a=b`, `.html`, makes a longer one of it; any other text is text, and so is the star of a note)
    if (had.text === g.text && !(after && /^(?:[/?#&=_~%+@$.:-]|\*+[\w/])/.test(g.right))) {
      if (had.angle) for (let k = g.from; k < g.to; k++) to.set(k, { href: g.href, angle: true })
      continue
    }
    if (!ofAddress(g.text, had.text)) continue
    for (let k = g.from; k < g.to; k++) to.set(k, {})
    // (bare, right behind a word, it would be read as text)
    if (!had.angle && !before) continue
    // (punctuation around it is the sentence's)
    let a = before ? g.from : g.from - g.left.length
    let b = g.to + g.right.length
    for (let k = a; k < b; k++) to.set(k, {})
    while (a < b && /[("'[{]/.test(text[a])) a++
    let open = 0
    for (let k = a; k < b; k++) open += text[k] === '(' ? 1 : text[k] === ')' ? -1 : 0
    for (; b > a && (/[.,;:!?'"\]}]/.test(text[b - 1]) || (text[b - 1] === ')' && open < 0)); b--) if (text[b - 1] === ')') open++
    const inner = text.slice(a, b)
    const mail = /^[\w.+-]+@[\w-]+(?:\.[\w-]+)+$/.test(inner)
    const href = mail ? `mailto:${inner}` : /^[a-z][a-z0-9+.-]{1,31}:[^\s<>]*$/i.test(inner) ? safeHref(inner) : undefined
    if (href) for (let k = a; k < b; k++) to.set(k, { href, angle: true })
  }
  if (!to.size) return runs
  const out: Run[] = []
  const add = (run: Run) => {
    const last = out[out.length - 1]
    const plain = (r: Run) => !r.math && r.pic === undefined && r.t !== '\n'
    if (last && plain(last) && plain(run) && last.m === run.m && last.href === run.href && last.mk === run.mk && !last.angle === !run.angle) last.t += run.t
    else out.push(run)
  }
  let pos = 0
  for (const r of runs) {
    if (r.math || r.pic !== undefined) {
      pos++
      out.push(r)
      continue
    }
    for (let k = 0; k < r.t.length; k++, pos++) {
      const change = to.get(pos)
      const { href, angle, ...rest } = r
      const now = change ?? { href, angle }
      add({ ...rest, t: r.t[k], ...(now.href ? { href: now.href } : {}), ...(now.angle ? { angle: true } : {}) })
    }
  }
  return out
}

/** the unit with its links that were their own address following their text */
function follow(u: DocUnit, addresses: Addresses, table: Constructs): DocUnit {
  let changed = false
  const of = (runs: Run[]) => {
    const now = followed(runs, addresses, table)
    changed ||= now !== runs
    return now
  }
  const now = u.k === 'text' ? { ...u, runs: of(u.runs) } : u.k === 'table' ? { ...u, rows: u.rows.map((r) => r.map(of)) } : u
  return changed ? now : u
}

/** whether the unit is as the file has it, what its text stands for too */
const asWas = (u: Unit & { ruled?: boolean }, o: Unit) => !u.ruled && same(u, o, false) && marksKey(u) === marksKey(o)

// ---------------------------------------------------------------- the line breaks of the source

/** stands in a run's text for a line break of the source, which the document shows as a space */
const SOFT = '\u2028'
/** stands for a line break inside a formula while a unit is written: its lines are not text, and are not escaped */
const TEX = '\u2029'
const texLines = (s: string) => s.split(TEX).join('\n')

/** a word as it is compared between the file and the document: without what Markdown writes into it */
const bared = (word: string) => word.replace(/<((?:[a-z][a-z\d+.-]*:|[^\s<>@]+@)[^\s<>]*)>/gi, '$1').replace(/<\/?(?:strong|em|del|sup|sub)>|\]\([^()\s]*\)|\]\[[^\]]*\]|!(?=\[)|\\(?=[!-/:-@[-`{-~])|[*~`[\]]/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')

/** a picture as a line of the source has it */
const PICTURE = /!\[(?:[^[\]\\]|\\.)*\](?:\((?:[^()\\]|\\.|\([^()]*\))*\)|\[[^\]]*\])/g

/** a source line's break as the document still has it: the space of its text that stands for it */
interface Break {
  /** in `flat` of the unit */
  at: number
  /** what the source has before the text of the line after it: quote marks, indents */
  prefix: string
  /** that line's first word */
  word: string
  /** how the line before it ends when the break is a hard one: two spaces, a backslash */
  end: string
}

/**
 * Where the line breaks of the source's lines `from` to `to` stand in the unit `u` made of them, found by the words
 * either side of each. `unsure`: one has no word left on either side to say where it was. A break whose space the edit
 * took out is gone by the user's hand, and is not listed.
 */
function breaksOf(file: File, o: SourceUnit, u: DocUnit): { breaks: Break[]; unsure: boolean; other: boolean } {
  const ids = new Map<string, string>()
  const id = (w: string) => ids.get(w) ?? (ids.set(w, String.fromCharCode(0xe000 + ids.size)), ids.get(w)!)
  const words: string[] = []
  const starts: { word: number; prefix: string; first: string; end: string }[] = []
  for (let k = o.from; k <= o.to; k++) {
    const cut = Math.max(0, file.cut[k])
    const own = file.lines[k].slice(cut).replace(PICTURE, '\uFFFC').split(/\s+/).map(bared).filter(Boolean)
    if (k > o.from && own.length) starts.push({ word: words.length, prefix: file.lines[k].slice(0, cut), first: own[0], end: /(?:\\| {2,})?$/.exec(file.lines[k - 1])![0] })
    words.push(...own)
  }
  const now = [...flat(u).matchAll(/\S+/g)].map((m) => ({ a: m.index, b: m.index + m[0].length, w: m[0] }))
  const x = words.map(id).join('')
  const y = now.map((n) => id(bared(n.w))).join('')
  let at = 0
  while (at < x.length && x[at] === y[at]) at++
  let end = 0
  while (end < x.length - at && end < y.length - at && x[x.length - 1 - end] === y[y.length - 1 - end]) end++
  /** for each word of the source, the word of the unit it is */
  const match = new Array<number | undefined>(x.length)
  let i = 0
  let j = 0
  for (const [a0, a1, b0, b1] of [...hunks(x, y, at, end), [x.length, x.length, y.length, y.length]]) {
    while (i < a0 && j < b0) match[i++] = j++
    // (words the edit only took out: their breaks went with them)
    if (b0 === b1) while (i < a1) match[i++] = -1
    i = a1
    j = b1
  }
  const text = flat(u)
  const breaks: Break[] = []
  let unsure = false
  for (const s of starts) {
    const [was, next] = [match[s.word - 1], match[s.word]]
    const before = was === -1 ? undefined : was
    const after = next === -1 ? undefined : next
    // (the space after the word before it, or the one before the word after it)
    const space = after !== undefined ? now[after].a - 1 : before !== undefined ? now[before].b : undefined
    if (space === undefined) unsure ||= was !== -1 || next !== -1
    else if (/^\s$/.test(text.charAt(space))) breaks.push({ at: space, prefix: s.prefix, word: s.first, end: text[space] === '\n' ? s.end || '  ' : '' })
  }
  // (lines taken out between two that stay leave one break: the later line's)
  // (not one word of the source: it is other text, as what is pasted into a block that was split off one of HTML)
  const other = !match.some((m) => m !== undefined && m >= 0)
  return { breaks: breaks.filter((b, k) => b.at !== breaks[k + 1]?.at), unsure, other }
}

/** the unit with `SOFT` in the place of the spaces that were line breaks */
function broken(u: DocUnit & { k: 'text' }, breaks: Break[]): DocUnit {
  const at = new Set(breaks.map((b) => b.at))
  let pos = 0
  return {
    ...u,
    runs: u.runs.map((r) => {
      if (r.math || r.pic !== undefined) {
        pos++
        return r
      }
      let t = ''
      for (let k = 0; k < r.t.length; k++, pos++) t += at.has(pos) ? SOFT : r.t[k]
      return { ...r, t }
    }),
  }
}

/** whether a line break of a block of HTML that the unit still has is not in the lines written of it */
function unbroken(file: File, o: SourceUnit, u: DocUnit, written: string[]): boolean {
  const { breaks, unsure, other } = breaksOf(file, o, u)
  if (other) return false
  const text = flat(u)
  /** the first word of a text, as it is compared */
  const first = (t: string) => bared(/\S*/.exec(t.trimStart())![0])
  let k = 1
  for (const b of breaks) {
    const word = first(text.slice(b.at))
    while (k < written.length && !(written[k].startsWith(b.prefix) && [word, b.word].includes(first(written[k].slice(b.prefix.length))))) k++
    if (k++ >= written.length) return true
  }
  return unsure
}

/**
 * The marks written as tags, tried in turn when signs beside one another are read as others: `**` that ends where an
 * `*` begins makes one run with it, which CommonMark may not pair (its rule of three), so the reader says.
 */
const TAGGED = [BOLD, BOLD | ITALIC | STRIKE]

/** what begins a block of HTML at the start of a paragraph */
const OPENS_BLOCK = /^(?:<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>|<![a-zA-Z][^>]*>|<(script|style|textarea)\b[\s\S]*?<\/\1>)/i

/**
 * A line that begins with a comment begins a block of HTML, and the text behind it would be none of Markdown: the
 * comment that stands first in a paragraph (the text before it deleted) goes behind the first word, or behind the line.
 */
function behindAWord(text: string): string {
  const comment = OPENS_BLOCK.exec(text)?.[0]
  if (!comment) return text
  const rest = text.slice(comment.length).replace(/^[ \t]+/, '')
  if (!rest || rest[0] === '\n') return text
  const at = /^[\p{L}\p{N}]+(?=[ \n]|$)/u.exec(rest)?.[0].length ?? (rest.indexOf('\n') < 0 ? rest.length : rest.indexOf('\n'))
  return behindAWord(rest.slice(0, at)) + comment + rest.slice(at)
}

/** the lines of a unit without the marks of its containers */
function body(u: Unit, pictures: Known, html = false, tags = 0): string[] {
  if (u.k === 'rule') return ['---']
  if (u.k === 'html') return u.text.split('\n')
  if (u.k === 'code') {
    const tick = u.lang.includes('`') ? '~' : '`'
    let n = 2
    for (const m of u.text.matchAll(tick === '`' ? /^ {0,3}(`+)/gm : /^ {0,3}(~+)/gm)) n = Math.max(n, m[1].length)
    const fence = tick.repeat(n + 1)
    return [fence + u.lang, ...(u.text ? u.text.split('\n') : []), fence]
  }
  if (u.k === 'table') {
    const row = (cells: Run[][]) => `|${cells.map((c) => ` ${inline(c, pictures, true, html, true, tags)} `.replace(/^ {2}$/, ' ')).join('|')}|`
    const marks = u.align.map((a) => (a === 'center' ? ':---:' : a === 'right' ? '---:' : a === 'left' ? ':---' : '---'))
    return [row(u.rows[0]), `| ${marks.join(' | ')} |`, ...u.rows.slice(1).map(row)].map((l) => texLines(l))
  }
  let runs = u.runs
  let task = ''
  if (u.list && runs.length && /^[☐☑]( |$)/.test(runs[0].t)) {
    task = runs[0].t[0] === '☐' ? '[ ] ' : '[x] '
    // (not `settle`, which would forget what the runs stand for)
    runs = [{ ...runs[0], t: runs[0].t.slice(1) }, ...runs.slice(1)]
    if (runs.length > 1 && !runs[0].t.trim()) runs = runs.slice(1)
    if (runs[0].raw === undefined) runs = [{ ...runs[0], t: runs[0].t.replace(/^ +/, '') }, ...runs.slice(1)]
  }
  const text = inline(runs, pictures, false, html, !!u.h || !!task, tags)
  if (u.h) return [`${task}${'#'.repeat(u.h)} ${texLines(text).replace(/\\\n/g, ' ').replace(/(\s)(#+)$/, '$1\\$2')}`]
  return behindAWord(task + text).split('\n').flatMap((l, i) => texLines(i || !task ? lead(l) : l).split('\n'))
}

/**
 * A table with only the changed cells written into its rows, or null when its shape changed. `way` as a unit's level:
 * the changed characters into the cell's source (0, 1), else the cell anew. `anew`: a cell was.
 */
function cells(file: File, o: SourceUnit, u: DocUnit, pictures: Known, way: Level, how: Forms): { lines: string[]; anew: boolean } | null {
  const html = !!how.html
  if (o.k !== 'table' || u.k !== 'table' || o.align.join() !== u.align.join() || o.rows[0].length !== u.rows[0].length) return null
  const lines = file.lines.slice(o.from, o.to + 1)
  const out = lines.slice(0, 2)
  const prefix = lines[0].slice(0, Math.max(0, file.cut[o.from]))
  const rowKey = (r: Run[][]) => {
    const row: Unit = { k: 'table', q: 0, depth: 0, align: [], rows: [r] }
    return key(row) + marksKey(row)
  }
  const had = new Map<string, string>()
  o.rows.forEach((r, y) => had.set(rowKey(r), lines[y ? y + 1 : 0]))
  let anew = false
  const cell = (runs: Run[], was: Run[], source: string): string => {
    if (rowKey([runs]) === rowKey([was])) return source
    if (way < 2) {
      // (the cell's source as a unit of one line of its own)
      const one = { k: 'text' as const, q: 0, depth: 0, h: 0, list: 0 as const, num: 0 }
      const own: File = { ...file, lines: [source], cut: Int32Array.of(/^\s*/.exec(source)![0].length) }
      const spliced = splice(own, { ...one, runs: was, from: 0, to: 0, pid: 0, paras: 1, made: o.made, around: '' }, { ...one, runs, pid: 0 }, way === 1, true, html)
      if (spliced?.length === 1) return spliced[0]
    }
    anew = true
    return ` ${texLines(inline(runs, pictures, true, html, true, how.tags))} `
  }
  for (let y = 0; y < u.rows.length; y++) {
    let line = had.get(rowKey(u.rows[y]))
    if (line === undefined) {
      const from = o.rows[y] ? lines[y ? y + 1 : 0] : undefined
      // the cells of the row as it was: the text between its bars
      const parts = from?.split(/(?<!\\)\|/)
      const lead = from && /^[ >]*\|/.test(from) ? 1 : 0
      if (parts && parts.length - lead - (/\|\s*$/.test(from!) ? 1 : 0) === u.rows[y].length)
        line = parts.map((p, i) => (i < lead || i - lead >= u.rows[y].length ? p : cell(u.rows[y][i - lead], o.rows[y][i - lead], p))).join('|')
      else {
        anew = true
        line = prefix + texLines(`|${u.rows[y].map((c) => ` ${inline(c, pictures, true, html, true, how.tags)} `).join('|')}|`)
      }
    }
    // (a row with no bar at an end loses the cell there when it is empty: that row gets the bar)
    const was = o.rows[y] ? lines[y ? y + 1 : 0] : undefined
    const cellsOf = u.rows[y]
    if (was !== undefined && line !== was) {
      if (!cellsOf[0].length && !/^[ >]*\|/.test(was)) line = prefix + `| ${line.slice(prefix.length).replace(/^\s+/, '')}`
      if (!cellsOf[cellsOf.length - 1].length && !/\|\s*$/.test(was)) line = `${line.replace(/\s+$/, '')} |`
    }
    if (y) out.push(line)
    else out[0] = line
  }
  return { lines: out, anew }
}

/** the lines of an item's first block without the marks of the item, which stands on a line of its own */
const unmarked = (lines: string[], cut: number) => [lines[0].replace(new RegExp(`^(.{0,${Math.max(0, cut)}})`), (m) => m.replace(/[^>\t]/g, ' ')), ...lines.slice(1)]

/** the content of a paragraph's or a heading's lines, without the marks of its containers and its kind */
function content(file: File, o: SourceUnit): string[] {
  const lines = file.lines.slice(o.from, o.to + 1).map((l, i) => l.slice(Math.max(0, file.cut[o.from + i])))
  if (o.k !== 'text') return lines
  if (o.list) lines[0] = lines[0].replace(/^\[[ xX]\][ \t]+/, '')
  if (!o.h) return lines.map((l) => l.replace(/^[ \t]+/, ''))
  if (/^ {0,3}#/.test(lines[0])) return [lines[0].replace(/^ {0,3}#{1,6}[ \t]*/, '').replace(/[ \t]+#+[ \t]*$/, '')]
  return lines.slice(0, -1)
}

interface Written {
  lines: string[]
  item?: Item
  /** written from the document, in part or whole */
  anew: boolean
}

/**
 * A drawing with text typed beside it, which a file can only say as two blocks: the drawing (the source of it), and a
 * paragraph after it; text with a rule under it: the paragraph, and the rule. Any other unit is one.
 */
function blocksOf(u: DocUnit, o: SourceUnit | undefined): DocUnit[] {
  if (u.ruled) return [...blocksOf({ ...u, ruled: false }, o), { k: 'rule', q: u.q, depth: u.depth, pid: u.pid }]
  if (!o?.image || u.k !== 'text') return [u]
  const picture = u.runs.filter((r) => r.pic !== undefined)
  const typed = settle(u.runs.filter((r) => r.pic === undefined))
  if (!picture.length || !typed.length) return [u]
  return [
    { ...u, runs: picture },
    { ...u, h: 0, list: 0, num: 0, runs: typed },
  ]
}

/** a unit written anew that can stand behind the marks its lines had */
const behind = (file: File, u: DocUnit, o: SourceUnit): boolean =>
  !o.shares && u.k === o.k && u.q === o.q && u.depth === o.depth && (u.k !== 'text' || (o.k === 'text' && u.list === o.list)) && o.k !== 'table' && file.cut[o.from] >= 0

/** the other forms a unit is written in when it is read back as something else in the usual one */
interface Forms {
  /** it stands in a block of HTML, where marks are tags */
  html?: boolean
  /** a paragraph on one line: the source's line breaks do not fit it any more */
  flat?: boolean
  /** marks written as tags (see `TAGGED`) */
  tags?: number
  /** a table in a list item: the column of the item's text */
  indent?: number
}

/** the unit's lines, and the item it opens */
function unitLines(file: File, w: Writing, u: DocUnit, o: SourceUnit | undefined, level: Level, pictures: Known, from: SourceUnit | undefined, how: Forms): Written {
  const html = !!how.html
  if (u.k === 'text' && u.ruled) {
    const text = unitLines(file, w, { ...u, ruled: false }, o, level, pictures, from, how)
    const mark = marksFor(w, u).first
    return { lines: [...text.lines, mark.trimEnd(), `${mark}---`], item: text.item, anew: true }
  }
  /** the item as its own lines have it */
  const had = (first: string): Item | undefined => {
    if (u.k !== 'text' || !u.list) return undefined
    // (the quotes of a tag or a comment the item begins with are not its own)
    if (o?.hides) first = first.replace(/((?:[-*+]|\d+[.)])[ \t]+)(?:>[ \t]*)+$/, '$1')
    const m = /([-*+]|\d+[.)])(?:[ \t]+(?:\[[ xX]\])?[ \t]*)?$/.exec(first)
    const marker = m?.[1] ?? (u.list === 2 ? `${u.num}.` : '-')
    const column = (m ? m.index + marker.length + 1 : first.length) - (/^(?: {0,3}> ?)*/.exec(first)?.[0].length ?? 0)
    // (what follows a marker without a space, as at the end of its line, begins one column behind it)
    const inside = insideOf(first)
    return { q: u.q, list: u.list, marker, num: u.num, column, inside: /[ \t]$/.test(first) ? inside : `${inside} ` }
  }
  const marksOf = (line: number) => file.lines[line].slice(0, Math.max(0, file.cut[line]))
  if (u.k === 'html') {
    const marks = marksFor(w, u)
    if (o && !o.shares && asWas(u, o)) return { lines: file.lines.slice(o.from, o.to + 1), item: undefined, anew: false }
    // behind what its lines had before them
    const first = o && !o.shares ? marksOf(o.from) : marks.first
    const rest = o && o.to > o.from && file.cut[o.from + 1] > 0 ? marksOf(o.from + 1) : first.replace(/[^>\t]/g, ' ')
    const lines = u.text.split('\n')
    const had = o?.k === 'html' ? linesFrom(lines, o.text.split('\n')) : []
    // (a line that is still there is as the file has it, the spaces of a blank one and the marks before it too)
    return { lines: lines.map((l, i) => (had[i] ? file.lines[o!.from + had[i]] : l || !i ? (i ? rest : first) + l : rest.trimEnd())), item: marks.item, anew: true }
  }
  // (an item whose first line was its first block's too cannot keep that line by itself)
  if (o && level < 3 && !o.shares) {
    if (asWas(u, o)) return { lines: file.lines.slice(o.from, o.to + 1), item: had(marksOf(o.from)), anew: false }
    if (u.k === 'table') {
      const table = cells(file, o, u, pictures, level, how)
      if (table) return table
    } else if (level < 2 && u.k === o.k) {
      const placed = u.q === o.q && u.depth === o.depth && (u.k !== 'text' || (o.k === 'text' && u.h === o.h && u.list === o.list))
      if (placed) {
        const lines = splice(file, o, u, level === 1, false, html)
        if (lines) return { lines, item: had(marksOf(o.from)), anew: false }
      } else if (u.k === 'text' && o.k === 'text' && !o.image && key({ ...o, q: 0, depth: 0, h: 0, list: 0 }) === key({ ...u, q: 0, depth: 0, h: 0, list: 0 })) {
        // only its place or kind changed: its own text behind the new marks
        const marks = marksFor(w, u)
        let task = ''
        const text = content(file, o)
        if (u.list && /^[☐☑]( |$)/.test(u.runs[0]?.t ?? '')) {
          task = u.runs[0].t[0] === '☐' ? '[ ] ' : '[x] '
          text[0] = text[0].replace(/^[☐☑] ?/, '')
        }
        const lines = u.h ? [`${'#'.repeat(u.h)} ${text.join(' ')}`] : text
        return { lines: lines.map((l, i) => (i ? marks.rest : marks.first + task) + l), item: marks.item, anew: false }
      }
    }
  }
  // a drawing is nothing the document can write: it is its source, wherever it went
  if (o?.image) {
    const strip = marksOf(o.from).length
    const marks = marksFor(w, u)
    const lines = file.lines.slice(o.from, o.to + 1).map((l, i) => {
      // (its own marks come off: what its first line has, and as much of the others' indent)
      const cut = file.cut[o.from + i]
      return (i ? marks.rest : marks.first) + l.slice(cut >= 0 ? cut : Math.min(strip, /^[ >]*/.exec(l)![0].length))
    })
    // (what was typed beside it stands in the lines after: a paragraph of its own)
    const [, typed] = blocksOf(u, o)
    return typed ? { lines: [...lines, marks.rest.trimEnd(), ...body(typed, pictures, html).map((l) => marks.rest + l)], item: marks.item, anew: true } : { lines, item: marks.item, anew: false }
  }
  // the lines of a paragraph stay the source's where its words stay: a diff shows what was edited, and GitHub, in a
  // `<pre>` of a block of HTML, shows the lines as they are
  const source = o ?? from
  const soft = !how.flat && u.k === 'text' && !u.h && source?.k === 'text' && !source.h && u.q === source.q && u.depth === source.depth ? breaksOf(file, source, u).breaks : []
  const written = body(soft.length ? broken(u as DocUnit & { k: 'text' }, soft) : u, pictures, html, how.tags)
  const prefixes: (string | undefined)[] = []
  const ends: (string | undefined)[] = []
  let next = 0
  const text = written.flatMap((line) =>
    line.split(SOFT).map((l, k) => {
      if (!k) {
        prefixes.push(undefined)
        return l
      }
      const b = soft[next++]
      // (a hard break stays written as it was: in such a block a backslash shows, and two spaces do not)
      ends[prefixes.length - 1] = b.end
      prefixes.push(b.prefix)
      // (a line that begins as the source's did needs no escape there)
      return bared(l).charAt(0) === b.word.charAt(0) ? l : lead(l)
    }),
  )
  ends.forEach((end, i) => (text[i] += end ?? ''))
  const marks = marksFor(w, u)
  let { first, rest } = marks
  let item = marks.item
  if (u.k === 'table' && how.indent) first = rest = ' '.repeat(how.indent)
  // behind the marks the lines had, while they still say what the unit is
  if (o && level < 3 && behind(file, u, o)) {
    first = marksOf(o.from)
    if (u.k === 'text' && u.list) {
      first = first.replace(/\[[ xX]\][ \t]+$/, '')
      if (u.list === 2 && o.k === 'text' && u.num !== o.num) first = first.replace(/\d+(?=[.)][ \t]+$)/, String(u.num))
      if (!/[ \t]$/.test(first)) first += ' '
      item = had(first)
    }
    rest = o.to > o.from && file.cut[o.from + 1] > 0 ? marksOf(o.from + 1) : first.replace(/[^>\t]/g, ' ')
  }
  return { lines: text.map((l, i) => (i ? (l ? (prefixes[i] ?? rest) + l : rest.trimEnd()) : l ? first + l : first.trimEnd())), item, anew: true }
}

// ---------------------------------------------------------------- the file

const blank = (s: string) => /^[ \t>]*$/.test(s)

/** the saved text, and the lines [first, after the last] each unit of the document has in it, those of footnotes that are text now */
function write(file: File, doc: DocUnit[], tie: (number | undefined)[], levels: Level[], pictures: Known, from: (u: DocUnit) => SourceUnit | undefined, forms: Forms[]): { text: string; ranges: [number, number][]; texts: Set<number>; made: boolean[] } {
  const out: Line[] = []
  const ranges: [number, number][] = []
  const w: Writing = { items: [] }
  /** lines of the file that are written or are a unit's */
  const done = new Uint8Array(file.lines.length)
  for (const u of file.units) for (let k = u.from; k <= u.to; k++) done[k] = 1
  /** the first lines of the footnotes that are text now, and the lines written of them */
  const plain = new Map(file.notes.filter((n) => n.text).map((n) => [n.from, n.to]))
  const texts = new Set<number>()
  const copy = (a: number, b: number) => {
    for (let k = a; k < b; k++) {
      if (file.gone[k]) continue
      const to = plain.get(k)
      if (to !== undefined) {
        // (it begins a paragraph of its own no more)
        if (out.length && !blank(out[out.length - 1].text)) out.push({ text: /^[ \t>]*/.exec(file.lines[k])![0].trimEnd() })
        for (let y = k; y <= to; y++) texts.add(out.length + y - k)
      }
      out.push({ text: file.lines[k], eol: file.eols[k] })
      done[k] = 1
    }
  }
  const unit = (i: number) => (tie[i] === undefined ? undefined : file.units[tie[i]!])
  /** how many of the file's units had the HTML that stands before them looked at */
  let passed = 0
  // A block of HTML that shows nothing (a comment, the start or end of an element around other blocks) is no unit, and
  // stands before the unit of the file it stood before, or before the first behind it that is still there.
  const hidden = (to: number) => {
    for (; passed <= to; passed++) {
      let a = passed ? file.units[passed - 1].to + 1 : file.front
      let b = file.units[passed].from
      let html = false
      for (let k = a; k < b && !html; k++) html = !done[k] && file.html.has(k) && !file.gone[k]
      if (!html) continue
      while (a < b && blank(file.lines[a])) a++
      while (b > a && blank(file.lines[b - 1])) b--
      if (out.length && !markerAbove() && !blank(out[out.length - 1].text)) out.push({ text: '' })
      copy(a, b)
      out.push({ text: '' })
    }
  }
  /**
   * An item and the block that begins on its line, which has its marks: written once, by the block. (On a line of its
   * own the item lost a quote that began on it: `- > [a](u)`, typed after.)
   */
  const together = (i: number): boolean => {
    const o = unit(i)
    if (!o?.shares || levels[i] > 1 || !asWas(doc[i], o) || tie[i + 1] !== tie[i]! + 1) return false
    const next = unit(i + 1)!
    return next.shares ? together(i + 1) : levels[i + 1] < 2 || (levels[i + 1] === 2 && !next.image && behind(file, doc[i + 1], next))
  }
  // (a blank line below an item without text ends it)
  const bareItem = (u: DocUnit) => u.k === 'text' && !!u.list && !u.runs.length
  /** the line above is an item's marker alone, which the item has since it was written anew */
  const markerAbove = () => apart && !!prev && bareItem(prev)
  /** an empty line between two units, with the marks of the quotes both are in */
  const between = (a: DocUnit, b: DocUnit) => {
    const q = Math.min(a.q, b.q)
    return (inItem(w, q, Math.min(a.depth, b.k === 'text' && b.list ? b.depth - 1 : b.depth)) ?? '>'.repeat(q)).trimEnd()
  }
  /** an item written anew that begins with the block behind it: its marker goes before that block's first line */
  const begins = (i: number): boolean => {
    const u = doc[i]
    if (!u || u.leads === undefined || doc[i + 1]?.pid !== u.pid + ITEM_PID || together(i)) return false
    const o = unit(i)
    return !o || !!o.shares || levels[i] > 1 || !asWas(u, o)
  }
  copy(0, file.front)
  // (a file that shows nothing but has HTML: a comment stays above what is written into it)
  if (!file.units.length && file.html.size && doc.length) {
    copy(file.front, file.lines.length)
    if (out.length && !blank(out[out.length - 1].text)) out.push({ text: '' })
  }
  let prevK: number | undefined
  let prev: DocUnit | undefined
  let apart = false
  /** the marks of an item that `begins` with the next block */
  let opened = ''
  /** the empty line that must stand above an item written by its block */
  let owed: string | undefined
  /** the units written from the document, in part or whole */
  const made: boolean[] = []
  doc.forEach((u, i) => {
    const k = tie[i]
    const o = unit(i)
    const begun = begins(i)
    const silent = begun || together(i)
    const joins = i > 0 && together(i - 1)
    /** the marks of the item above, which has no line of its own */
    const opens = i > 0 && begins(i - 1) ? opened : undefined
    // (lines two drawings of one block share are written once)
    const again = !!o?.image && prevK !== undefined && !!file.units[prevK].image && o.from === file.units[prevK].from
    // (a table between items of a list, which goes on behind it, is one of the item above: at the margin it ended the
    // list, and what was nested behind it was read as code)
    if (u.k === 'table') {
      let next = i + 1
      while (doc[next]?.k === 'table') next++
      const level = doc[next] && !doc[next].q ? Math.min(w.items.length - 1, doc[next].depth) : 0
      const item = level > 0 ? w.items[level] : undefined
      forms[i].indent = item && !item.q ? item.column : 0
    }
    let { lines, item, anew } = unitLines(file, w, u, o, levels[i], pictures, from(u), forms[i])
    made.push(anew)
    // (written anew behind the marks it had, as a block of HTML is, too)
    const asItWas = !anew || (o?.k === u.k && !(u.k === 'text' && u.list) && lines[0].startsWith(file.lines[o.from].slice(0, Math.max(1, file.cut[o.from]))))
    if (asItWas && o && !joins && i > 0 && tie[i - 1] !== undefined && unit(i - 1)!.shares && unit(i - 1)!.from === o.from) {
      // (the item above stands on a line of its own now)
      lines = unmarked(lines, file.cut[o.from])
      anew = true
    }
    if (opens) {
      const inside = insideOf(opens)
      // (kept with the marks it had, which are not those of the item any more: written with the new ones)
      if (!lines[0].startsWith(inside)) ({ lines, item } = unitLines(file, w, u, o, 3, pictures, from(u), forms[i]))
      // (never: the block's marks are the item's and its own)
      lines = lines[0].startsWith(inside) ? [opens + lines[0].slice(inside.length), ...lines.slice(1)] : [opens.trimEnd(), ...lines]
      anew = true
    }
    if (begun) opened = lines[0].replace(/[ \t]*$/, ' ')
    // (the first block of an item that has a line of its own now follows right after it)
    const inItem = i > 0 && tie[i - 1] !== undefined && k === tie[i - 1]! + 1 && !!unit(i - 1)!.shares
    // right under the text of the item above, a nested item that is empty would make a heading of that text, and one
    // numbered other than 1 would be more of it: a line between
    const apartNeeded = u.k === 'text' && !!u.list && prev?.k === 'text' && prev.q === u.q && !prev.h && !!prev.runs.length && u.depth > prev.depth && ((!u.runs.length && !silent && (anew || !o?.hides)) || (u.list === 2 && !/^[> \t]*1[.)]/.test(lines[0] ?? '')))
    // the lines between it and the one before: as the file has them when they were neighbours there
    if (joins || inItem || opens) {
      // nothing: it is on the line the item above would have had
    } else if (k !== undefined && levels[i] < 3 && (k === 0 ? !prev : prevK === k - 1)) {
      let a = k ? file.units[k - 1].to + 1 : file.front
      if (markerAbove()) while (a < o!.from && blank(file.lines[a])) a++
      // (-1: a `# heading` is above it, which is one line and takes no other)
      const had = prev?.k === 'text' && prev.h && /^[> \t]*(?:(?:[-*+]|\d+[.)])[ \t]+)*#/.test(out[out.length - 1]?.text ?? '') ? -1 : out.length
      copy(a, o!.from)
      passed = Math.max(passed, k + 1)
      // (written anew, it may run into the one above where nothing stood between)
      if (prev && out.length === had && (apart || levels[i] === 2) && !(prev.k === 'text' && prev.list && u.k === 'text' && u.list)) out.push({ text: between(prev, u) })
    } else if (k !== undefined && k >= passed && (hidden(k), out.length && blank(out[out.length - 1].text))) {
      // what was hidden before it is written, and a blank line
    } else if (prev) {
      const items = u.k === 'text' && u.list ? (prev.k === 'text' && prev.list && prev.q === u.q) || (doc[i - 2]?.leads !== undefined && doc[i - 2].pid + ITEM_PID === prev.pid && prev.depth === u.depth && prev.q >= u.q) : bareItem(prev) && prev.depth === u.depth
      if (!items) out.push({ text: between(prev, u) })
    } else if (file.front) out.push({ text: '' })
    // (one on the line of the item above has what that one needs)
    // (a comment of the file between the two parts them)
    if (!joins && !opens) owed = apartNeeded && out.length === ranges[i - 1][1] ? between(prev!, u) : undefined
    if (owed !== undefined && !silent && out.length && !blank(out[out.length - 1].text)) out.push({ text: owed })
    const start = out.length
    if (!silent && !again) lines.forEach((text, y) => out.push({ text, eol: anew || !o ? undefined : file.eols[o.from + y] }))
    ranges.push(again ? ranges[i - 1] : [start, out.length])
    if (u.k === 'text' && u.list) {
      w.items.length = u.depth
      w.items[u.depth] = item
    } else if (u.k === 'table') {
      // (the items the table is indented into are still open behind it)
      const column = /^ */.exec(lines[0])![0].length
      let open = 1
      while (open < w.items.length && (w.items[open]?.column ?? Infinity) <= column) open++
      w.items.length = open
    } else w.items.length = u.depth + 1
    prev = u
    prevK = k
    apart = levels[i] >= 2
  })
  // (an item written by its block has the block's lines)
  for (let i = doc.length - 2; i >= 0; i--) if (together(i) || begins(i)) ranges[i] = ranges[i + 1]
  // the end of the file: its own when the last unit is its last
  const after = file.units.length ? file.units[file.units.length - 1].to + 1 : file.front
  if (file.units.length ? prevK === file.units.length - 1 : !doc.length) copy(after, file.lines.length)
  // what is no unit and was not written (link definitions, comments of the source) is not lost with its neighbours
  const apart_ = () => void (out.length && !blank(out[out.length - 1].text) && out.push({ text: '' }))
  const note = new Map(file.notes.filter((n) => !done[n.from]).map((n) => [n.from, n]))
  let begun = false
  for (let k = file.front; k < file.lines.length; k++) {
    const n = note.get(k)
    if (n) {
      // (a footnote is taken whole, blank lines too, and by itself: a line right under it would be of its text)
      apart_()
      // (without the marks of the quote or the item it stood in)
      const lead = (line: string) => /^[ >\t]*/.exec(line)![0].length
      const in_ = lead(file.lines[k])
      for (; k <= n.to; k++) {
        if (n.text) texts.add(out.length)
        out.push({ text: file.lines[k].slice(Math.min(in_, lead(file.lines[k]))), eol: file.eols[k] })
      }
      k--
      begun = false
    } else if (!done[k] && !file.gone[k] && !blank(file.lines[k])) {
      if (!begun) apart_()
      begun = true
      out.push({ text: file.lines[k], eol: file.eols[k] })
    }
  }
  // (a rule `---` as the first line may begin front matter the file did not have, and what follows would not show; one
  // that was not the first is not left there for other programs either, some take it for that whatever follows)
  if (!file.part && !file.front && /^---[ \t]*$/.test(out[0]?.text ?? '')) {
    const now = out.map((l) => l.text)
    if (/^---[ \t]*$/.test(file.lines[0] ?? '') ? frontLines(now) > 0 : ruledFront(now)) out[0] = { ...out[0], text: '***' }
  }
  const usual = file.eols.find((e) => e) ?? '\n'
  const ended = !file.eols.length || !!file.eols[file.eols.length - 1]
  return { text: out.map((l, i) => l.text + (i < out.length - 1 ? l.eol || usual : ended ? l.eol || usual : '')).join(''), ranges, texts, made }
}

const ALL_MARKED = new RegExp(MARKED.source, 'g')

/** the HTML of a block without the Markdown in its cells */
const htmlOf = (u: SourceUnit & { k: 'html' }): string => u.html?.filled?.html ?? u.text

/** the addresses of the pictures in the units, those in the cells of blocks of HTML too */
const everyPicture = (units: SourceUnit[]): string[] =>
  units.flatMap((u) => (u.k === 'html' ? (u.html?.filled?.stretches ?? []).flatMap((s) => everyPicture(s.read.units)) : [...picturesOf({ units: [u] }).values()].map((p) => p.src)))

/** units with their pictures numbered by what they show */
function numbered(units: SourceUnit[], pictures: Map<number, Picture>, ids: PictureIds): SourceUnit[] {
  const id = (pic: number) => numberOf(ids, pictures.get(pic)?.src ?? `?${pic}`)
  const run = (r: Run): Run => (r.pic === undefined ? r : { ...r, pic: id(r.pic) })
  return units.map((u) => (u.k === 'text' ? { ...u, runs: u.runs.map(run) } : u.k === 'table' ? { ...u, rows: u.rows.map((r) => r.map((c) => c.map(run))) } : u))
}

const picturesOf = ({ units }: Pick<SourceUnits, 'units'>): Map<number, Picture> => {
  const out = new Map<number, Picture>()
  for (const u of units) {
    for (const p of u.pictures ?? []) out.set(p.pic, p)
    if (u.image && u.k === 'text') out.set(u.runs[0].pic!, { alt: u.runs[0].alt ?? '', src: u.image.svg })
  }
  // (two tags of one picture that differ: neither is known to be the one of a run, and it is written as Markdown; the app
  // says that the sizes are not as shown, see `unlooked`)
  const tags = new Map<string, string>()
  for (const p of out.values()) if (p.tag) tags.set(p.src, (tags.get(p.src) ?? p.tag.lit) === p.tag.lit ? p.tag.lit : '')
  for (const [pic, p] of out) if (p.tag && !tags.get(p.src)) out.set(pic, { ...p, tag: undefined })
  return out
}

// ---------------------------------------------------------------- judging a unit

const runsOfUnit = (u: Unit): Run[] => (u.k === 'text' ? u.runs : u.k === 'table' ? u.rows.flat(2) : [])

/** the addresses a unit links to, an address written bare too, and how many links each has (runs side by side are one) */
function links(u: Unit): Map<string, number> {
  const out = new Map<string, number>()
  let last: string | undefined
  for (const { href } of runsOfUnit(u)) {
    if (href && href !== last) out.set(href, (out.get(href) ?? 0) + 1)
    last = href
  }
  return out
}

const KINDS = ['l', 'p'] as const

/** whether each link and picture of `want` has the title it is to have, where the same text stands in `have` */
function titled(want: Unit, table: Constructs, have: Unit, written: Constructs): boolean {
  const there = runLists(have)
  return runLists(want).every((runs, k) => {
    if (!runs.some((r) => r.mk)) return true
    // the run of what was read that the scan is in, where it ends, and its titles
    let i = -1
    let end = 0
    let has: (string | undefined)[] = []
    let at = 0
    for (const r of runs) {
      const titles = KINDS.map((kind) => titleOf(r, table, kind))
      for (const to = at + size(r); at < to; at++) {
        while (end <= at && i + 1 < there[k].length) {
          const next = there[k][++i]
          end += size(next)
          has = KINDS.map((kind) => titleOf(next, written, kind))
        }
        // (a space between two links is of neither)
        if (r.t[r.t.length - (to - at)] !== ' ' && titles.some((title, n) => title !== undefined && (has[n] ?? '') !== title)) return false
      }
    }
    return true
  })
}

/** how much of a unit's text a run is: a formula or a picture is one character */
const size = (r: Run) => (r.math || r.pic !== undefined ? 1 : r.t.length)

/**
 * Whether what was read is the unit wanted: the same, and each link of it there. (A bare address is the text to `same`,
 * which would pass `<http://a.com/p!>` for the link to `/p` with a `!` after it.)
 */
function reads(want: Unit, have: Unit, written: Constructs, table: Constructs): boolean {
  if (!same(want, have)) return false
  const there = links(have)
  if ([...links(want)].some(([href, n]) => (there.get(href) ?? 0) < n) || !titled(want, table, have, written)) return false
  // (a tag, a picture, a footnote stands where it stood, not only among the same words)
  const places = new Set(placesOf(resolve(have, written).unit))
  return placesOf(resolve(want, table).unit).every((p) => places.has(p))
}

/** the marks of each character of a unit but those that may be signs */
const marked = (u: Unit) => runsOfUnit(u).map((r) => String(r.m & (BOLD | ITALIC | STRIKE)).repeat(r.math ? 1 : plain(r.t).length)).join('')

/** whether what was read is the unit but for its marks: signs that were not paired show, or paired as others */
const unpaired = (want: Unit, have: Unit) => want.k === have.k && plain(textOf(want)) === plain(textOf(have)) && marked(want) !== marked(have)

/** text without what Markdown may write around or into it */
const plain = (s: string) => s.replace(/[\\*_~`\s]/g, '')

const textOf = (u: Unit): string => (u.k === 'code' ? u.text : runsOfUnit(u).map((r) => (r.math ? r.math.tex : r.pic !== undefined ? ' ' : r.t)).join(''))

/** how often each thing a construct could stand for is in a unit of the document */
function holds(u: Unit, ids: PictureIds): (c: Construct) => number {
  const hrefs = new Map<string, number>()
  const maths = new Map<string, number>()
  const pictures = new Map<number, number>()
  const add = <K>(m: Map<K, number>, k: K) => m.set(k, (m.get(k) ?? 0) + 1)
  let last: string | undefined
  for (const r of runsOfUnit(u)) {
    // (runs of one link count once)
    if (r.href && r.href !== last) add(hrefs, r.href)
    last = r.href
    if (r.math) add(maths, r.math.tex)
    if (r.pic !== undefined) add(pictures, r.pic)
  }
  let text: string | undefined
  return (c) => {
    if (c.kind === 'link' || c.kind === 'reference') {
      const href = safeHref(c.target)
      if (href) return hrefs.get(href) ?? 0
    }
    if (c.kind === 'math') return maths.get(c.target!) ?? 0
    if (c.kind === 'picture') return pictures.get(ids.get(pictureId(c.target!)) ?? 0) ?? 0
    const shown = plain(c.shown)
    text ??= plain(textOf(u))
    if (!shown) return 0
    let n = 0
    for (let at = text.indexOf(shown); at >= 0; at = text.indexOf(shown, at + shown.length)) n++
    return n
  }
}

/** two ways one thing is written, the second a change inside the first */
function altered(a: Construct, b: Construct): boolean {
  if (a.kind !== b.kind) return false
  const n = Math.min(a.lit.length, b.lit.length)
  let head = 0
  while (head < n && a.lit[head] === b.lit[head]) head++
  let tail = 0
  while (tail < n - head && a.lit[a.lit.length - 1 - tail] === b.lit[b.lit.length - 1 - tail]) tail++
  return head >= 1 && tail >= 1 && (head + tail) * 2 >= a.lit.length
}

interface Verdict {
  /** live in the text, and neither in its source nor in the document */
  added: Construct[]
  /** of the source, untouched by the edit, and not in the text */
  missing: Construct[]
  /** of the source, changed by an edit inside it */
  changed: Construct[]
}

/**
 * What the constructs of a unit as written say: `made` against those of its source, and the document's unit. A new unit
 * made from another (`apart`) may hold what that one had; it need not.
 */
function judge(u: DocUnit, o: SourceUnit | undefined, unmarked: Construct[], made: Construct[], ids: PictureIds, marks: Resolved<unknown>, known: Known): Verdict {
  // what the text stands for by its marks, and what the document says by itself (formulas, pictures it holds)
  const source = [...unmarked, ...marks.shown]
  const from = new Set(marks.shown)
  const out: Verdict = { added: [], missing: [], changed: [] }
  if (!made.length && !source.length && !marks.altered.length) return out
  const id = (c: Construct) => `${c.kind}\0${c.lit}`
  // (which text is the mark of a footnote the file defines is told by `same`; any other `[^label]` is text to be written as it was)
  const told = (c: Construct) => c.kind === 'footnote' && (known.called.has(labelIn(c.lit)) || known.uncalled.has(labelIn(c.lit)))
  // (one construct copied is there as often as its mark is)
  const left = new Map<string, Construct[]>()
  for (const c of source) {
    const list = left.get(id(c))
    if (list) list.push(c)
    else left.set(id(c), [c])
  }
  const extra: Construct[] = []
  for (const c of made) if (!left.get(id(c))?.pop()) extra.push(c)
  const now = holds(u, ids)
  const noted = runsOfUnit(u).some((r) => r.note)
  const had = o ? holds(o, ids) : undefined
  const gone: Construct[] = [...marks.altered]
  // (an element around nothing but formulas, footnotes' marks or pictures the document holds: no run says it, so while they are there it is to be)
  const objects = (x: Unit) => runsOfUnit(x).filter((r) => r.math || r.note || r.pic !== undefined).length
  for (const list of left.values()) {
    for (const c of list) {
      if (TAG.test(c.lit) || told(c) || c.kind === 'end' || c.kind === 'br') continue
      // (it came with the text the unit holds)
      if (from.has(c) || (o && c.kind === 'wrap' && objects(u) >= objects(o))) out.missing.push(c)
      else if (had) {
        // (a link around a footnote's mark only is not seen in the document: it can be gone from the text alone)
        if ((now(c) >= had(c) && now(c) > 0) || (!had(c) && (c.kind === 'link' || c.kind === 'reference'))) out.missing.push(c)
        else gone.push(c)
      }
      // (split off another paragraph: what it says of that one's text must still stand)
      else if ((c.kind === 'html' || c.kind === 'tag' || c.kind === 'footnote') && now(c)) out.missing.push(c)
    }
  }
  /** elements around text of the unit: where two cross, one of them is written in two pieces */
  const elements = new Set(marks.shown.flatMap((c) => (c.kind === 'wrap' && !/\s(?:id|name)\s*=/i.test(c.lit) ? [c.lit] : [])))
  for (const c of extra) {
    if (c.kind === 'wrap' && elements.has(c.lit)) continue
    // (a line break typed in a cell or a heading is a `<br>`: Markdown has no other there)
    if (c.kind === 'br' || c.kind === 'end') continue
    // (formatting, the escapes a block of HTML needs, and a letter written as a number behind a footnote's mark)
    if (TAG.test(c.lit) || told(c) || (noted && c.kind === 'charref' && /^&#\d+;$/.test(c.lit) && /[\p{L}\p{N}]/u.test(c.shown)) || (c.kind === 'charref' && /^&(lt|gt|amp);$/.test(c.lit))) continue
    // (what the document itself asks for)
    if ((c.kind === 'link' || c.kind === 'reference' || c.kind === 'math' || c.kind === 'picture') && now(c)) {
      // (the same link with other text: its address, its title stand)
      // (one by reference says its address itself where it stands right behind a footnote's mark)
      const same_ = out.missing.findIndex((g) => (g.kind === c.kind || (g.kind === 'reference' && c.kind === 'link' && noted)) && g.target === c.target && (g.title ?? '') === (c.title ?? ''))
      if (same_ >= 0) out.missing.splice(same_, 1)
      continue
    }
    const n = gone.findIndex((g) => altered(g, c))
    // (written as before though edited in the view: the edit is not in the text, which `reads` says)
    if (n >= 0) {
      const [g] = gone.splice(n, 1)
      // (another alt text is all there is to say of a picture; HTML edited, a tag or a comment, and written as the page
      // now shows it, lost nothing)
      const shown = (c.kind === 'html' || c.kind === 'tag') && /^<[\s\S]*>$/.test(c.lit) && textOf(u).includes(c.lit.replace(/\n/g, ' ')) && !unclosed(c.lit) && [/-->/, /\]\]>/, /<\/(?:script|pre|style|textarea)>/i].every((end) => !end.test(g.lit) || end.test(c.lit))
      if ((c.kind !== 'picture' || g.target !== c.target) && !shown) out.changed.push(c)
    } else out.added.push(c)
  }
  return out
}

const KIND: Record<Construct['kind'], Loss> = { wrap: 'html', point: 'html', br: 'html', end: 'html', html: 'html', tag: 'html', link: 'link', reference: 'link', picture: 'picture', footnote: 'footnote', math: 'math', charref: 'charref' }

/** what Markdown, or a tag not meant as one, would be in lines of HTML */
const IN_HTML = [/\\/g, /\*/g, /~~/g, /`/g, /\]\(/g, /<(?!\/?(?:strong|em|del|sup|sub)>)[A-Za-z!/?]/g, /^[ >]*(?:#{1,6} |[-+] |\d+[.)] )/gm]

/** how often each of those is in the lines */
const markdown = (lines: string[]): number[] => IN_HTML.map((what) => lines.join('\n').match(what)?.length ?? 0)

const noteText = (n: SourceNote) => n.units.map((u) => key(u)).join('\n')

/** the first words of a unit, to say which one */
function words(u: Unit): string {
  const shown = u.k === 'code' ? u.text : u.k === 'html' ? u.text.replace(/<[^>]*>/g, ' ') : runsOfUnit(u).map((r) => r.math?.tex ?? (r.pic !== undefined ? (r.alt ?? ' ') : r.t)).join('')
  const s = shown.trim().replace(/\s+/g, ' ')
  if (s.length <= 32) return s
  const cut = s.slice(0, 33)
  return cut.slice(0, cut.lastIndexOf(' ') > 12 ? cut.lastIndexOf(' ') : 32) + '…'
}

/**
 * The blocks without the pictures that may not be written: an address of a refused scheme (see `refusedAddress`) that
 * the file does not name itself came from outside (a room's operation or snapshot). Its words stay.
 */
function vetted(blocks: Block[], own: Set<string>): Block[] {
  const run = (r: Inline): Inline =>
    r.t === 'img' && r.away !== undefined && refusedAddress(r.away) && !own.has(cleanAddress(r.away))
      ? ({ t: 'text', text: cleanAlt(awayWords({ alt: r.alt, away: r.away })), s: {} } as Inline)
      : r
  return blocks.map((b) =>
    b.t === 'p' ? { ...b, runs: b.runs.map(run) } : b.t === 'tbl' ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: vetted(c.blocks, own) })) })) } : b,
  )
}

// ---------------------------------------------------------------- blocks of HTML

/** the comments of a text, each as it is written (by `indexOf`: a pattern takes the square of many with no end) */
function commentsIn(text: string): string[] {
  const out: string[] = []
  for (let at = text.indexOf('<!--'); at >= 0; ) {
    const end = text.indexOf('-->', at + 2)
    if (end < 0) break
    const one = text.slice(at, end + 3)
    // (one that stands for Markdown in a cell that shows nothing is none of the file)
    if (!MARKED.test(one)) out.push(one)
    at = text.indexOf('<!--', end + 3)
  }
  return out
}

/** the numbers of the paragraphs of a block of the document, those in the cells of a table too */
function pidsOf(b: Block, out: number[] = []): number[] {
  if (b.t === 'p') {
    if (b.pid !== undefined) out.push(b.pid)
  } else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) for (const p of c.blocks) pidsOf(p, out)
  return out
}

/** the block numbered as in a document of its HTML alone, and out of the quote or the item all of it stands in */
function alone(b: Block, number: (pid: number) => number, q: number, depth: number): Block {
  if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map((p) => alone(p, number, 0, 0)) })) })) }
  if (b.t !== 'p') return b
  let ps = b.ps
  if (q || depth) {
    const indL = (ps.indL ?? 0) - (q ? q * 18 : 0) - (b.lst ? 0 : depth * 36)
    ps = { ...ps, bLeft: undefined, indL: indL > 0.5 ? indL : undefined }
  }
  return { ...b, ps, ...(b.pid !== undefined ? { pid: number(b.pid) } : {}), ...(b.from !== undefined ? { from: number(b.from) } : {}) }
}

/**
 * What paragraphs say, a line each, as two writings of a block of HTML are compared: kind, text, and italic, struck and
 * linked text (not the italic of a heading of level 5 or 6, whose style is italic)
 */
function says(lines: string[]): string {
  // (a space the writer has to keep is written `&nbsp;`)
  return lines.map((l) => l.replace(/[ \t\u00a0]+/g, ' ').trim()).filter(Boolean).join('\n')
}
const letters = (text: string, i: boolean, strike: boolean, href: string | undefined) => (i || strike || href ? Array.from(text, (c) => (/\s/.test(c) ? c : `${c}${+i}${+strike}${safeHref(href) ?? ''}`)).join('') : text)

// (as the document has them: with the empty paragraph of each cell that a short row is filled up with)
const parasLines = (paras: ImportPara[]): string[] =>
  paragraphOrder(paras, true).map((p) => (p?.rule ? '\uFFFCrule' : p ? `${p.code !== undefined ? 'code ' : ''}${p.heading ?? 0} ${p.list ?? ''} ${p.image ? '\uFFFC' : ''}${p.runs.map((r) => (r.note ? '' : r.math || r.picture || r.away ? '\uFFFC' : letters(r.text, !!r.set?.i && !((p.heading ?? 0) > 4), !!r.set?.strike, r.href))).join('')}` : '0  '))

// (the lines are collected first and made one text once: at each cell it cost the square of a table)
function blocksLines(blocks: Block[], out: string[] = []): string[] {
  for (const b of blocks) {
    if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) blocksLines(c.blocks, out)
    else if (b.t === 'p') {
      if (b.ps.bBottom && saysNothing(b)) {
        out.push('\uFFFCrule')
        continue
      }
      const h = b.ps.outline !== undefined && b.ps.outline < 6 ? b.ps.outline + 1 : 0
      const list = b.lst === 'number' ? 'number' : b.lst === 'bullet' ? 'bullet' : ''
      out.push(`${b.code !== undefined ? 'code ' : ''}${h} ${list} ${b.runs.map((r) => (r.tc?.k === 'del' ? '' : r.t === 'img' || (r.t === 'ref' && r.math) ? '\uFFFC' : r.t === 'text' && !r.s.vanish ? letters(r.text, !!r.s.i && h < 5, !!r.s.strike, r.href) : '')).join('')}`)
      if (b.ps.bBottom) out.push('\uFFFCrule')
    }
  }
  return out
}

/** the paragraphs of a block of HTML in the cells they stand in, as two writings of one are compared: see `says` */
// (but for the empty ones: Markdown has none, and the document has one behind a table at the end of a cell)
const parasIn = (paras: ImportPara[]): string => paras.map((p) => (p.table ? rowsOf(p.table.rows.map((r) => r.map((c): CellOf => [c.colSpan ?? 1, c.rowSpan ?? 1, parasIn(c.paras)]))) : saysIn(parasLines([p])))).filter(Boolean).join('\n')
const blocksIn = (blocks: Block[]): string => blocks.map((b) => (b.t === 'tbl' ? rowsOf(b.rows.map((r) => r.cells.map((c): CellOf => [c.colSpan, c.rowSpan, blocksIn(c.blocks)]))) : saysIn(blocksLines([b])))).filter(Boolean).join('\n')
const saysIn = (lines: string[]): string => says(lines).replace(/^0$/gm, '').replace(/\n{2,}/g, '\n').replace(/^\n|\n$/g, '')

/** where each of the lines `now` stood among `was`, in the same order; undefined: it is a new one */
function linesFrom(now: string[], was: string[]): (number | undefined)[] {
  const out = new Array<number | undefined>(now.length).fill(undefined)
  let [a, b] = [0, was.length]
  let end = now.length
  while (a < b && a < end && now[a] === was[a]) out[a] = a++
  while (b > a && end > a && now[end - 1] === was[b - 1]) out[--end] = --b
  // (between the two, each is the next of its kind that is not far on)
  for (let i = a; i < end; i++) {
    for (let k = a; k < b && k < a + 200; k++) {
      if (now[i] !== was[k]) continue
      out[i] = k
      a = k + 1
      break
    }
  }
  return out
}

/** whether `all` has the lines of `some`, in their order */
function linesIn(some: string, all: string): boolean {
  const lines = all.split('\n')
  let k = 0
  return some.split('\n').every((l) => (k = lines.indexOf(l, k) + 1) > 0)
}

type CellOf = [colSpan: number, rowSpan: number, text: string]
/** (a span is cut where the table ends; the cells a short row is filled up with say nothing) */
const rowsOf = (rows: CellOf[][]): string =>
  `{${rows
    .map((r, y) => {
      const cells = r.map(([cols, down, text]) => `${Math.max(1, cols)}x${Math.min(Math.max(1, down), rows.length - y)}[${text}]`)
      while (cells[cells.length - 1] === '1x1[]') cells.pop()
      return cells.join('')
    })
    .join('/')}}`

/** how a unit of a file is aligned, as `DocUnit.shownAl` has it */
const alignmentOf = (u: SourceUnit): string => (u.k === 'table' ? u.align.map((a) => (a === 'left' ? '' : a || (u.al ?? ''))).join() : (u.al ?? ''))

/** an element that holds what follows is begun in the block of HTML and not ended there, or ended and not begun */
const leftOpen = (html: string): boolean => ['details', 'div', 'center'].some((name) => html.split(new RegExp(`<${name}(?=[\\s/>])`, 'i')).length !== html.split(new RegExp(`</${name}(?=[\\s>])`, 'i')).length)

/** a link of the blocks has a title that the HTML does not say */
function untitledLinks(blocks: Block[], html: string): boolean {
  return blocks.some((b) => {
    if (b.t === 'tbl') return b.rows.some((r) => r.cells.some((c) => untitledLinks(c.blocks, html)))
    return b.t === 'p' && b.runs.some((r) => {
      const title = r.t === 'text' && r.href ? titleIn(r.mk, 'l', r.href) : undefined
      return !!title && !html.includes(title)
    })
  })
}

/**
 * The numbers `rulesApart` gives in a block of HTML: a rule has that of its `<hr>`, and text that has it (typed on the
 * rule, or left where the line was taken away) has the one it had before, or a new one. `isRule`: the number is that of
 * an `<hr>` of the block; `has`: the numbers the document has.
 */
function ruleNumbers(isRule: (pid: number) => boolean, has: Set<number>): RuleNumbers {
  let made = 0
  const taken = new Set<number>()
  /** numbers of rules that only text has now */
  const left = new Set<number>()
  const free = (pid: number | undefined): pid is number => pid !== undefined && (!has.has(pid) || left.has(pid)) && !taken.has(pid)
  const take = (pid: number) => (taken.add(pid), pid)
  return (p, text, rule) => {
    const on = p.pid !== undefined && isRule(p.pid)
    if (!text) return [undefined, on || !free(p.from) || !isRule(p.from) ? p.pid : take(p.from)]
    if (!on) return [p.pid, !rule ? undefined : free(p.from) && isRule(p.from) ? take(p.from) : --made]
    if (!rule) left.add(p.pid!)
    return [free(p.from) && !isRule(p.from) ? take(p.from) : --made, rule ? p.pid : undefined]
  }
}

/** what the editor notes of a paragraph for itself: two that differ in nothing else are the same */
const NOTED = new Set(['edited', 'ver', 'caret', 'orig', 'marker', 'ro'])

/** blocks as one text, to be compared: the same for the same content, however its text is cut into runs */
const alike = (blocks: Block[]): string =>
  JSON.stringify(blocks, (name, v) => {
    if (NOTED.has(name)) return undefined
    if (name !== 'runs' || !Array.isArray(v)) return v
    const out: [look: string, text: string][] = []
    for (const run of v as Inline[]) {
      const { text = '', ...look } = run as { text?: string }
      const id = JSON.stringify(look)
      const last = out[out.length - 1]
      if (last && last[0] === id && run.t === 'text') last[1] += text
      else if (text || run.t !== 'text') out.push([id, text])
    }
    return out
  })

/**
 * The blocks of the document with those of each block of HTML of the file as one unit: its source, changed where they
 * were edited as an HTML file is (see plainmerge.ts). One none of whose paragraphs is left is gone. `opened`: the blocks
 * each opened as, by the number of its first paragraph; one that is still that is its source.
 */
function htmlUnits(blocks_: Block[], units: SourceUnit[], images: Map<string, string>, table: MadeTable, found: Set<number>, opened: Map<number, Block[]> | undefined, part: SavePart, read: (text: string, al: SourceUnit['al'], inside?: number) => SourceUnit[]): (Block | { html: DocUnit })[] {
  const of = new Map<number, SourceUnit>()
  for (const u of units) if (u.k === 'html') for (let k = 0; k < u.paras; k++) of.set(u.pid + k, u)
  if (!of.size) return blocks_
  const byPid = new Map(units.flatMap((u) => Array.from({ length: u.paras }, (_, k): [number, SourceUnit] => [u.pid + k, u])))
  // (what stood before a rule deleted up to it, with the paragraph's mark: the paragraph is the rule, under the number of
  // the text that is gone)
  const rules = new Set<number>()
  for (const u of units) {
    if (u.k === 'rule') rules.add(u.pid)
    if (u.k === 'html') paragraphOrder(u.html!.paras).forEach((p, k) => p?.rule && rules.add(u.pid + k))
  }
  const has = new Set(blocks_.flatMap((b) => pidsOf(b)))
  const blocks = blocks_.map((b) => (b.t === 'p' && b.ps.bBottom && b.from !== undefined && !has.has(b.from) && saysNothing(b) && rules.has(b.from) ? { ...b, pid: b.from, from: undefined } : b))
  const pids = blocks.map((b) => pidsOf(b))
  const owner: (SourceUnit | undefined)[] = pids.map((list) => list.map((p) => of.get(p)).find(Boolean))
  // (a rule of HTML deleted with Backspace behind it: the text that was behind it has its number, and is none of the block)
  blocks.forEach((b, i) => {
    const o = owner[i]
    if (o?.k === 'html' && b.t === 'p' && b.from !== undefined && of.get(b.from) !== o && !b.ps.bBottom && rules.has(b.pid!)) owner[i] = undefined
  })
  // (a paragraph made inside one: Enter between its paragraphs, at the end of an aligned one or one that runs right to left, or on a rule)
  blocks.forEach((b, i) => {
    if (owner[i] || b.t !== 'p' || b.pid === undefined || b.from === undefined || byPid.has(b.pid)) return
    const o = of.get(b.from)
    const before = blocks[i - 1]
    if (o && owner[i - 1] === o && (owner[i + 1] === o || (b.ps.align && b.ps.align !== 'left') || b.ps.bidi || (before.t === 'p' && !before.runs.length) || (b.ps.bBottom && rules.has(b.from)))) owner[i] = o
  })
  const out: (Block | { html: DocUnit })[] = []
  const done = new Set<SourceUnit>()
  const asIs = (o: SourceUnit & { k: 'html' }): { html: DocUnit } => ({ html: { k: 'html', q: o.q, depth: o.depth, pid: o.pid, text: o.text, ...(o.html!.filled ? { cites: [...citedIn([o])], inner: innerKey(o) } : {}) } })
  for (let i = 0; i < blocks.length; ) {
    const o = owner[i]
    if (!o || o.k !== 'html' || done.has(o)) {
      out.push(blocks[i++])
      continue
    }
    done.add(o)
    let j = i + 1
    while (j < blocks.length && owner[j] === o) j++
    const was = opened?.get(o.pid)
    if (was && alike(was) === alike(blocks.slice(i, j))) {
      for (const pid of htmlPids(o)) found.add(pid)
      out.push(asIs(o))
      i = j
      continue
    }
    const { filled } = o.html!
    const cells = filled && takeOut(o, blocks.slice(i, j), was, part, (text) => read(text, o.al, 1))
    let made = o.paras
    const numbers = new Map<number, number>()
    const number = cells ? cells.number : (pid: number) => {
      if (pid >= o.pid && pid < o.pid + o.paras) return pid - o.pid + 1
      return numbers.get(pid) ?? (numbers.set(pid, ++made), made)
    }
    for (const pid of cells ? cells.html : pids.slice(i, j).flat()) found.add(pid)
    let group = rulesApart(cells ? cells.blocks : blocks.slice(i, j), blocks[j], ruleNumbers((pid) => rules.has(pid) && of.get(pid) === o, has)).map((b) => alone(b, number, o.q, o.depth))
    // (the alignment of what is around the block is not the block's to say; a paragraph that lost it says so)
    let misaligned = false
    if (o.al) {
      const own = paragraphOrder((filled ?? o.html!).paras)
      const without = (b: Block): Block => {
        if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map(without) })) })) }
        // (a stretch of Markdown says how it is aligned itself)
        if (b.t !== 'p' || (cells && b.runs.some((r) => r.t === 'text' && MARKED.test(r.text)))) return b
        // (but one whose own tag says it keeps it: else the save would take the attribute out of the file)
        if (b.ps.align === o.al) return own[(b.pid ?? 0) - 1]?.align === o.al ? b : { ...b, ps: { ...b.ps, align: undefined } }
        // (a rule is aligned by nothing)
        if ((!b.ps.align || b.ps.align === 'left') && b.runs.some((r) => r.t !== 'text' || r.text.trim()) && own[(b.pid ?? 0) - 1]?.align !== 'left') misaligned = true
        return b
      }
      group = group.map(without)
    }
    const merged = mergeSource(filled?.html ?? o.text, group, table, images, [], true)
    // (a blank line would end a block that had none)
    let text = merged.text.replace(/\r\n?/g, '\n').replace(/\n+$/, '')
    if (!/\n[ \t]*\n/.test(o.text)) text = text.replace(/\n(?:[ \t]*\n)+/g, '\n')
    // (the number of a stretch that is not as it was: its paragraphs stand in a cell that aligns them otherwise, or that
    // has another color, which is not for them to say)
    const moved = merged.lost.filter((l) => cells && MARKED.test(l) && !l.replace(MARKED, '').trim())
    if (moved.length) {
      const sides = new Map(paragraphOrder(htmlBlock(merged.text)?.paras ?? []).flatMap((p) => [...(p?.runs[0]?.text ?? '').matchAll(ALL_MARKED)].map(([, n]) => [n, p!.align] as const)))
      const aligned = (bs: Block[]): boolean => bs.some((b) => (b.t === 'tbl' ? b.rows.some((r) => r.cells.some((c) => aligned(c.blocks))) : b.t === 'p' && b.runs.some((r) => {
        const n = r.t === 'text' ? MARKED.exec(r.text)?.[1] : undefined
        return n !== undefined && cells!.aligned.has(Number(n)) && (b.ps.align ?? 'left') !== (sides.get(n) ?? 'left')
      })))
      if (aligned(group)) misaligned = true
    }
    const unkept = merged.lost.filter((l) => !moved.includes(l))
    // (the title of a pasted link is not written in HTML: see titles.ts)
    const untitled = untitledLinks(group, text)
    // (it says what the document holds, or the save says that it does not)
    let more: Pick<DocUnit, 'cites' | 'noted' | 'inner' | 'lost'> = {}
    if (cells) {
      const html = text
      let inner = ''
      // what was edited stands as close to what is beside it as it did, and where it reads otherwise so, between blank lines
      const holds = (close: boolean): boolean => {
        const back = cells.putBack(html, close)
        text = back.text.replace(/\n[ \t\n]*$/, '')
        const [now] = read(text, o.al)
        const paras = now?.k === 'html' ? (now.html!.filled ?? now.html!).paras : []
        inner = back.inner
        if (unnumbered(parasIn(paras)) === blocksIn(cells.said(group))) return true
        // (two stretches with nothing between them are one now, or text put beside a picture in a line of HTML of its own
        // made that line one of the Markdown: nothing else changed)
        inner = now ? innerKey(now) : ''
        return !!now?.html?.filled && linesIn(back.inner, inner) && parasIn(filledParas(now.html.filled)) === blocksIn(blocks.slice(i, j))
      }
      if (!holds(true) && !holds(false)) unkept.push('')
      more = { cites: cells.cites, noted: cells.noted, inner, lost: cells.lost }
    } else if (!unkept.length && says(parasLines(htmlBlock(text)?.paras ?? [])) !== says(blocksLines(group))) unkept.push('')
    out.push({ html: { k: 'html', q: o.q, depth: o.depth, pid: o.pid, text, ...more, ...(unkept.length ? { unkept } : {}), ...(untitled ? { untitled } : {}), ...(misaligned ? { extra: ['format' as const] } : {}) } })
    i = j
  }
  return out
}

/** the blocks of each block of HTML of the file, in the document it opened as, by the number of its first paragraph */
function htmlOpened(opened: Block[], units: SourceUnit[]): Map<number, Block[]> {
  const of = new Map<number, number>()
  for (const u of units) if (u.k === 'html') for (let k = 0; k < u.paras; k++) of.set(u.pid + k, u.pid)
  const out = new Map<number, Block[]>()
  if (!of.size) return out
  for (const b of opened) {
    const pid = pidsOf(b).map((p) => of.get(p)).find((p) => p !== undefined)
    if (pid !== undefined) (out.get(pid) ?? out.set(pid, []).get(pid)!).push(b)
  }
  return out
}

/** a unit of the document that says what the unit `o` of the file does, as the file says it */
function asInFile(u: DocUnit, o: SourceUnit): DocUnit {
  const { shownAl: al, extra: _extra, ruled: _ruled, unkept: _unkept, untitled: _untitled, ...rest } = u as DocUnit & Record<string, unknown>
  const own = o.k === 'text' ? { k: o.k, h: o.h, q: o.q, depth: o.depth, list: o.list, num: u.k === 'text' ? u.num : o.num, runs: o.runs } : o.k === 'code' ? { k: o.k, q: o.q, depth: o.depth, lang: o.lang, text: o.text } : o.k === 'table' ? { k: o.k, q: o.q, depth: o.depth, align: o.align, rows: o.rows } : o.k === 'html' ? { k: o.k, q: o.q, depth: o.depth, text: o.text } : { k: o.k, q: o.q, depth: o.depth }
  // (how it is aligned is compared with the saved file only where the file and the document agreed on it)
  return { ...rest, ...own, ...(al !== undefined && al === alignmentOf(o) ? { shownAl: al } : {}) } as DocUnit
}

/**
 * The text of the Markdown file `source` after the document it opened as was edited into `blocks`. `images`: the
 * document's pictures by the part that holds them, as data: URLs. `opened`: the document `source` opens as. With it, a
 * paragraph that still is what it was then is the one of the file, whatever a Markdown file could say of what it shows:
 * without it, that is told by reading the file's text and the document's as the same or not, and where the two readings
 * differ by a detail the paragraph is written anew though nobody edited it.
 */
export function saveMarkdown(source: string, blocks: Block[], images: Map<string, string> = new Map(), table: MadeTable = () => '', opened?: Block[]): Saved {
  const held = heldText(source)
  const { text, lost, html } = savedText(held.text, blocks, images, table, opened)
  return { text: held.file(text), lost, ...(html ? { html } : {}) }
}

/** a text that is a stretch of Markdown in a cell: what it was read as (undefined: it is a new one), and the text it is a part of */
interface AsPart {
  read?: SourceUnits
  whole: Whole
  /** the addresses of pictures the file names */
  named: Set<string>
}

function savedText(source: string, blocks: Block[], images: Map<string, string>, table_: MadeTable, opened?: Block[], part?: AsPart): Saved & PartSaved {
  /** another text of it, read as this one is (each reading has marks of its own) */
  const again = (text: string) => unitsOfSource(text, part && { ...part.whole, marked: new Map() })
  const read = part?.read ?? (part ? { ...again(source), marked: part.whole.marked } : unitsOfSource(source))
  const parts = source.match(/[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+$/g) ?? []
  const eols = parts.map((l) => /(\r\n|\r|\n)$/.exec(l)?.[0] ?? '')
  const lines = parts.map((l, k) => l.slice(0, l.length - eols[k].length))
  // (a byte order mark stays at the start of the file, outside every unit's columns)
  const bom = lines[0]?.startsWith('\uFEFF') ? '\uFEFF' : ''
  if (bom) lines[0] = lines[0].slice(1)
  const ids: PictureIds = new Map()
  const sourcePictures = picturesOf(read)
  // (a paragraph that shows nothing is no unit of the document: its lines stay, as blank ones do)
  let units = numbered(read.units.filter((u) => !nothing(u)), sourcePictures, ids)
  const file: File = { lines, eols, units, cut: read.source.cut, front: read.source.front, part: !!part, notes: [], gone: new Uint8Array(lines.length), html: htmlBlockLines(source, true) }
  const table = read.marked
  const addresses = addressesOf(units, table)
  /** the units in which a link followed its text */
  const moved = new WeakSet<DocUnit>()
  const named = part?.named ?? new Set(everyPicture(read.units))
  const centered = new Map(units.flatMap((u): [number, SourceUnit][] => (u.k === 'table' && u.al ? [[u.pid, u]] : [])))
  const inBlocks = new Set<number>()
  const openedHtml = opened && htmlOpened(opened, units)
  const deep = part?.whole.deep ?? 0
  const wholeFor = (al: Whole['al'], marked = table, inside = 0): Whole => ({ refs: read.source.refs, marked, notes: read.notes, al, deep: deep + inside })
  /** a stretch of Markdown in a cell: a file of its own */
  const inCell: SavePart = (s, document, was, al) => savedText(s ? s.read.source.lines.join('\n') : '', document, images, table_, was, { read: s?.read, whole: wholeFor(s?.alone ?? al, table, 1), named })
  const unitsIn = (document: Block[], found: Set<number>) =>
    unitsOfDoc(htmlUnits(vetted(document, named), units, images, table_, found, openedHtml, inCell, (text, al, inside) => unitsOfSource(text, wholeFor(al ?? '', new Map(), inside)).units.filter((u) => !nothing(u))), images, ids, read.notes).map((v) => {
      // (a column of a table aligned by what is around it in the file is not aligned by its own line)
      const o = v.k === 'table' ? centered.get(v.pid) : undefined
      const u = o?.k === 'table' && v.k === 'table' ? { ...v, align: v.align.map((a, x) => (!o.align[x] && a === o.al ? '' : a)) } : v
      const now = follow(u, addresses, table)
      if (now !== u) moved.add(now)
      return now
    })
  let followedUnits = unitsIn(blocks, inBlocks)
  /** the units of the file that show nothing, by what they are read as */
  const silent = new Set<string>()
  if (opened) {
    // what is as the document was when it was opened is as the file has it
    const id = (u: DocUnit) => JSON.stringify([key(u, false), marksKey(u), u.extra, u.ruled, u.shownAl])
    const was = new Map(unitsIn(opened, new Set()).map((u) => [u.pid, id(u)]))
    const byPid = new Map(units.map((u) => [u.pid, u]))
    const here = new Set(followedUnits.map((u) => u.pid))
    // (one that was moved or pasted has another number: it is the first with that content which is nowhere else)
    const gone = new Map<string, SourceUnit>()
    for (const u of [...units].reverse()) if (!here.has(u.pid) && was.has(u.pid)) gone.set(was.get(u.pid)!, u)
    followedUnits = followedUnits.map((u) => {
      if (u.k === 'html') return u
      const it = id(u)
      const o = was.get(u.pid) === it ? byPid.get(u.pid) : gone.get(it)
      return o && o.k !== 'html' ? asInFile(u, o) : u
    })
    // (and one of which the document has nothing is no paragraph anybody could have deleted: its lines stay)
    units = units.filter((u) => {
      if (was.has(u.pid) || u.k !== 'text' || runsOfUnit(u).some((r) => r.math || r.pic !== undefined || r.t.trim())) return true
      silent.add(key(u, false))
      for (let y = u.from; y <= u.to; y++) file.html.add(y)
      return false
    })
    file.units = units
  }
  const marks: Resolved<DocUnit>[] = followedUnits.map((u) => resolve(u, table))
  const doc = marks.map((m) => (m.from as DocUnit))
  const pictures = new Known(read.marked)
  for (const p of sourcePictures.values()) pictures.set(numberOf(ids, p.src), p)
  for (const u of doc) for (const p of u.pictures ?? []) pictures.set(p.pic, { ...pictures.get(p.pic), alt: p.alt, src: pictures.get(p.pic)?.src ?? p.src })

  // a footnote goes with the last of its marks, as in a Word document; with it one blank line of those around it
  const cited = new Map<number, DocUnit>()
  for (const u of doc) for (const r of runsOfUnit(u)) if (r.note && !cited.has(r.note)) cited.set(r.note, u)
  const noted = new Set(doc.flatMap((u) => u.noted ?? []))
  const cites = [...cited.keys(), ...doc.flatMap((u) => u.cites ?? [])]
  // (those with a mark in a cell of a block of HTML: what is said of them is said there)
  const inCells = new Set(doc.flatMap((u) => u.cites ?? []))
  read.notes.forEach(({ from, to, mark }, k) => {
    // (of a part, the footnotes stand outside it)
    if (part) return void pictures.called.add(labelIn(mark))
    const called = cited.has(k + 1) || inCells.has(k + 1)
    if (called || noted.has(k + 1)) {
      pictures[called ? 'called' : 'uncalled'].add(labelIn(mark))
      return void file.notes.push({ from, to, text: !called })
    }
    file.gone.fill(1, from, to + 1)
    const free = (y: number) => y < 0 || y >= lines.length || !!file.gone[y] || blank(lines[y])
    if (free(from - 1) && to + 1 < lines.length && blank(lines[to + 1])) file.gone[to + 1] = 1
    else if (to + 1 >= lines.length && from > 0 && blank(lines[from - 1])) file.gone[from - 1] = 1
  })

  for (const u of doc) {
    // (none is defined in a heading, nor on the line of an item's marker)
    const said = u.k === 'text' && !u.h && !u.list ? textOf(u) : ''
    const mark = said[0] === '[' && NOTE_MARK.exec(said)?.[0]
    if (mark && said[mark.length] === ':') pictures.uncalled.add(labelIn(mark))
  }

  // the unit of the file each unit of the document is: by its paragraph's number
  const byPid = new Map<number, number>()
  units.forEach((u, k) => byPid.set(u.pid, k))
  const here = new Set(doc.map((u) => u.pid))
  const taken = new Set<number>()
  const tie: (number | undefined)[] = doc.map((u) => {
    const k = byPid.get(u.pid)
    if (k === undefined || taken.has(k) || !asWas(u, units[k])) return undefined
    taken.add(k)
    return k
  })
  // one moved or pasted, or one that took the number of a paragraph deleted before it, is the unit of the file it
  // equals in all, if that one is nowhere else
  const free = new Map<string, number[]>()
  units.forEach((u, k) => {
    if (taken.has(k)) return
    const id = key(u, false) + marksKey(u)
    const list = free.get(id)
    if (list) list.push(k)
    else free.set(id, [k])
  })
  doc.forEach((u, i) => {
    if (tie[i] !== undefined) return
    const k = free.get(key(u, false) + marksKey(u))?.shift()
    if (k !== undefined) taken.add((tie[i] = k))
  })
  // and what is left, edited, by its number
  doc.forEach((u, i) => {
    if (tie[i] !== undefined) return
    let k = byPid.get(u.pid)
    // (Enter at the start of a paragraph: its number stays with the empty one, its text goes to a new one made from it)
    if (k === undefined && u.from !== undefined && !here.has(u.from)) k = byPid.get(u.from)
    if (k !== undefined && !taken.has(k)) taken.add((tie[i] = k))
  })
  const madeFrom = (u: DocUnit) => (u.from === undefined ? undefined : units[byPid.get(u.from) ?? -1])

  /** the units of the document that are not as the file has them */
  const changed = doc.flatMap((u, i) => (tie[i] === undefined || !asWas(u, units[tie[i]!]) ? [i] : []))

  const levels: Level[] = doc.map((_, i) => (tie[i] === undefined ? 3 : 0))
  /** what is wrong with each unit of the document in a text written of it */
  const check = (text: string, ranges: [number, number][], texts: Set<number>) => {
    const got = again(text)
    const own = picturesOf(got)
    const have = numbered(got.units.filter((u) => !nothing(u) && !texts.has(u.from)), own, ids).filter((u) => !silent.size || !silent.has(key(u, false)))
    const wrong = new Array<boolean>(doc.length).fill(false)
    const verdicts = new Array<Verdict | undefined>(doc.length)
    const around = new Array<boolean>(doc.length).fill(false)
    const signs = new Array<boolean>(doc.length).fill(false)
    const unaligned = new Array<boolean>(doc.length).fill(false)
    // the units of the document that have the same lines are read together
    let n = 0
    for (let i = 0; i < doc.length; ) {
      let j = i + 1
      const [a] = ranges[i]
      let b = ranges[i][1]
      while (j < doc.length && ranges[j][0] < b) b = Math.max(b, ranges[j++][1])
      const read: SourceUnit[] = []
      // (lines that are no unit's, at the end, count with the last)
      while (n < have.length && (have[n].from < b || j === doc.length)) read.push(have[n++])
      const wanted = doc.slice(i, j).map((u, k) => blocksOf(u, tie[i + k] === undefined ? undefined : units[tie[i + k]!]))
      const fits = read.length === wanted.reduce((n, p) => n + p.length, 0)
      let r = 0
      for (let k = i; k < j; k++) {
        const o = tie[k] === undefined ? undefined : units[tie[k]!]
        const want = wanted[k - i]
        const got_ = read.slice(r, (r += want.length))
        if (!fits || got_.some((g, p) => g.from < a || !reads(want[p], g, got.marked, table))) {
          wrong[k] = true
          signs[k] = fits && got_.some((g, p) => unpaired(want[p], g))
          continue
        }
        // (what the Markdown in its cells says may be said with what stands elsewhere: a link's definition)
        const { inner } = doc[k]
        if (inner !== undefined && innerKey(got_[0]) !== inner) wrong[k] = true
        // (angle brackets left around what the text no longer gives as an address would make a link of it)
        const own = moved.has(doc[k]) ? links(want[0]) : null
        // (not counted: one with a full stop typed behind it is text here, and a link of the file again)
        if (own && got_[0].made.some((c) => c.kind === 'link' && c.lit.startsWith('<') && !own.has(c.target!))) wrong[k] = true
        const shownAl = doc[k].shownAl
        unaligned[k] = shownAl !== undefined && got_.some((x) => alignmentOf(x) !== shownAl)
        const g = got_[0]
        const src = o ?? madeFrom(doc[k])
        // (and what stands for spaces only, as `&#x20;` at an end or an element around one: no run keeps its mark)
        const carried = new Set(src ? runLists(src).flatMap((rs) => rs.flatMap(idsOf)) : [])
        const unmarked = (src?.made ?? []).filter((c) => !c.bare && (!c.id || (!carried.has(c.id) && !carried.has(`${c.id}b`))))
        // (one that is as it was, and is read as it was, lost nothing and gained nothing)
        const lits = (cs: Construct[]) => cs.map((c) => `${c.kind} ${c.lit}`).join('\0')
        if (o && got_.length === 1 && asWas(doc[k], o) && lits(g.made) === lits(o.made)) verdicts[k] = { added: [], missing: [], changed: [] }
        else verdicts[k] = judge(doc[k], o, unmarked, got_.flatMap((x) => x.made).filter((c) => !c.bare), ids, marks[k], pictures)
        // (a table takes its quote along only while its lines do)
        around[k] = !!o && o.q === doc[k].q && o.depth === doc[k].depth && o.around.includes('q') && o.around !== g.around && !(o.k === 'text' && doc[k].k === 'text' && o.list !== (doc[k] as typeof o).list)
      }
      i = j
    }
    return { wrong, verdicts, around, signs, unaligned }
  }

  let text = ''
  let result: ReturnType<typeof check>
  let ranges: [number, number][] = []
  let texts: Set<number>
  let made: boolean[] = []
  // the units that stand in a block of HTML as CommonMark reads the text, which this reader shows as any other
  const sourceHtml = htmlBlockLines(source, true)
  // (one that stood in such a block is written so from the start: written as any other it might leave it)
  const forms: Forms[] = doc.map((u, i) => {
    const src = tie[i] === undefined ? madeFrom(u) : units[tie[i]!]
    return { html: !!src && src.k !== 'html' && u.k !== 'html' && lines.slice(src.from, src.to + 1).some((_, k) => sourceHtml.has(src.from + k)) }
  })
  let htmlLines = new Set<number>()
  const inHtml = ([a, b]: [number, number]) => Array.from({ length: b - a }, (_, k) => a + k).filter((k) => htmlLines.has(k))
  // the units written another way only to help one beside them, and the level they had
  const helped = new Map<number, Level>()
  // each round parses the whole text once: so many rounds at most, however many units changed. A large file gets two,
  // its failing units going at once to being written anew.
  const large = source.length > 1_000_000
  const rounds = large ? 2 : 8
  for (let round = 0; ; round++) {
    ;({ text, ranges, texts, made } = write(file, doc, tie, levels, pictures, madeFrom, forms))
    text = bom + text
    result = check(text, ranges, texts)
    htmlLines = htmlBlockLines(text, true)
    if (round === rounds) break
    const failed = doc.map((_, i) => result.wrong[i] || !!result.verdicts[i]?.added.length || (levels[i] < 3 && !!(result.verdicts[i]?.missing.length || result.around[i])))
    let moved = false
    // (first how it is written there; another way of writing is for what is wrong after that)
    // (a unit that another writing took out of the block is written as any other again)
    ranges.forEach((range, i) => {
      const now = inHtml(range).length > 0
      if (now === forms[i].html) return
      forms[i].html = now
      moved = true
    })
    if (moved) continue
    // (before another way of writing the unit: signs that were not paired are written as tags)
    result.signs.forEach((bad, i) => {
      const next = bad && made[i] ? TAGGED.find((t) => t > (forms[i].tags ?? 0)) : undefined
      if (next) moved = !!(forms[i].tags = next)
    })
    if (moved) continue
    const up = (i: number) => {
      if (i < 0 || i >= doc.length) return false
      // (written anew it has one more form: without the line breaks of its source)
      if (levels[i] === 3) return !forms[i].flat && doc[i].k === 'text' ? (moved = forms[i].flat = true) : false
      // (a unit kept as it was goes to being written anew only when the units beside it cannot help it)
      levels[i] = (large ? Math.max(levels[i] + 1, 2) : levels[i] + 1) as Level
      return (moved = true)
    }
    const untouched = (i: number) => tie[i] !== undefined && asWas(doc[i], units[tie[i]!])
    failed.forEach((bad, i) => {
      if (!bad) return
      // the unit itself; when it is as it was, or has no other way left, the edited ones beside it first
      if (!untouched(i) && up(i)) return
      const beside_ = [i - 1, i + 1].filter((k) => k >= 0 && k < doc.length)
      const near = beside_.filter((k) => !untouched(k))
      if (near.map(up).some(Boolean)) return
      if (up(i)) return
      for (const k of beside_) {
        const was = levels[k]
        if (up(k) && !helped.has(k)) helped.set(k, was)
      }
    })
    if (!moved) break
  }
  // (what did not help is as it was: a unit no writing can say takes nothing with it)
  if (helped.size && result.wrong.some(Boolean)) {
    for (const [k, level] of helped) levels[k] = level
    ;({ text, ranges, texts } = write(file, doc, tie, levels, pictures, madeFrom, forms))
    text = bom + text
    result = check(text, ranges, texts)
    htmlLines = htmlBlockLines(text, true)
  }

  const written = text.split(/\r\n|\r|\n/)
  const lost: Lost[] = []
  const said = new Set<string>()
  const say = (what: Loss, u: Unit) => {
    const at = words(u)
    if (!said.has(`${what}\0${at}`)) lost.push({ what, at })
    said.add(`${what}\0${at}`)
  }
  doc.forEach((u, i) => {
    const v = result.verdicts[i]
    if (result.wrong[i] || v?.added.length) say('content', u)
    if (result.unaligned[i]) say('format', u)
    if (blocksOf({ ...u, ruled: false }, tie[i] === undefined ? undefined : units[tie[i]!]).length > 1) say('break', u)
    for (const c of [...(v?.missing ?? []), ...(v?.changed ?? [])]) say(KIND[c.kind], u)
    if (result.around[i]) say('container', u)
    // (in a block of HTML nothing is Markdown: what was written as that there, GitHub shows as typed)
    const o = tie[i] === undefined ? undefined : units[tie[i]!]
    const there = inHtml(ranges[i])
    // (the empty item before a block of HTML that begins on its line is written with it)
    if (there.length && u.k !== 'html' && !(o?.shares && doc[i + 1]?.k === 'html')) {
      const had = markdown(o ? lines.slice(o.from, o.to + 1).filter((_, k) => sourceHtml.has(o.from + k)) : [])
      if (markdown(there.map((k) => written[k])).some((n, k) => n > had[k])) say('html', u)
    }
    // (nor is a line break lost there, however the unit was written)
    const src = o ?? madeFrom(u)
    if (src?.k === 'text' && u.k === 'text' && src.to > src.from && lines.slice(src.from, src.to + 1).some((_, k) => sourceHtml.has(src.from + k)) && written.slice(...ranges[i]).join('\n') !== lines.slice(src.from, src.to + 1).join('\n') && unbroken(file, src, u, written.slice(...ranges[i]))) say('html', u)
    if (u.unkept) say('html', u)
    for (const l of u.lost ?? []) if (!said.has(`${l.what}\0${l.at}`)) said.add(`${l.what}\0${l.at}`), lost.push(l)
    // (written anew, an item does not keep the hidden block its line began)
    if (o?.hides && !asWas(u, o)) say('html', u)
    if (u.untitled) say('link', u)
    for (const e of u.extra ?? []) if (!(e === 'break' && o?.broke && asWas(u, o))) say(e, u)
  })
  // (the text of a footnote is not edited: what the file says of it is what it said)
  if (cited.size) {
    const now = new Map(again(text).notes.map((n) => [n.mark, noteText(n)]))
    for (const [k, u] of cited) if (now.get(read.notes[k - 1].mark) !== noteText(read.notes[k - 1])) say('footnote', u)
  }
  // a piece of HTML cut in two, which no unit holds whole
  const whole = new Set(marks.flatMap((m) => m.shown))
  const cut = new Map<Construct, { text: string; i: number }>()
  marks.forEach((m, i) => {
    for (const { c, text } of m.pieces) {
      const has = cut.get(c)
      if (has) has.text += text
      else cut.set(c, { text, i })
    }
  })
  for (const [c, part] of cut) if ((c.kind === 'html' || c.kind === 'tag') && !whole.has(c) && plain(part.text).includes(plain(c.shown))) say(KIND[c.kind], doc[part.i])
  // a block of HTML none of whose paragraphs is left goes whole, the elements it begins or ends for what is around too
  const blockLeft = new Set(doc.flatMap((u) => (u.k === 'html' ? [u.pid] : [])))
  for (const u of units) if (u.k === 'html' && !blockLeft.has(u.pid) && leftOpen(htmlOf(u))) say('html', u)
  // a comment, or an element with nothing in it, that is in the file less often than it was. And an element around text
  // whose tag says what a link may lead to, or a title: gone with its link or its look, that goes too
  const counted = (c: Construct) => c.kind === 'point' || (c.kind === 'wrap' && /\s(?:id|name|title)\s*=/i.test(c.lit))
  const points = (all: SourceUnit[]) => {
    const count = new Map<string, number>()
    for (const u of all) for (const c of u.made) if (counted(c)) count.set(c.lit, (count.get(c.lit) ?? 0) + 1)
    return count
  }
  const had = points(units)
  if (had.size && text !== source) {
    const have = points(again(text).units)
    for (const [lit, n] of had) {
      if ((have.get(lit) ?? 0) >= n) continue
      const unit = units.find((u) => u.made.some((c) => c.lit === lit))!
      say('html', unit)
    }
  }
  // (and one in a block of HTML, which is no construct: the block joined to the paragraph before it takes it along)
  if (text !== source && units.some((u) => u.k === 'html' && htmlOf(u).includes('<!--'))) {
    const count = (all: SourceUnit[]) => {
      const out = new Map<string, number>()
      for (const u of all) for (const c of u.k === 'html' ? commentsIn(htmlOf(u)) : u.made.flatMap((x) => commentsIn(x.lit))) out.set(c, (out.get(c) ?? 0) + 1)
      return out
    }
    const [was, is] = [count(read.units), count(again(text).units)]
    for (const u of units) if (u.k === 'html') for (const c of commentsIn(htmlOf(u))) if ((is.get(c) ?? 0) < was.get(c)!) say('html', u)
  }
  const html = { ...(inBlocks.size ? { html: inBlocks } : {}), cites, noted: [...noted] }
  // (a file saved as it is lost nothing)
  if (!changed.length && text === source) return { text, lost: lost.filter((l) => l.what === 'format' || l.what === 'indent' || l.what === 'break' || l.what === 'cells'), ...html }
  return { text, lost, ...html }
}
