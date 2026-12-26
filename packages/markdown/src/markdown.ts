/**
 * Markdown → HTML for showing in a page: CommonMark blocks (headings, paragraphs, nested lists, quotes, code,
 * rules) and GitHub's tables, task lists, strikethrough and bare links. The HTML is safe to set as innerHTML:
 * text is escaped, raw HTML in the source is shown as text, and links / images keep only harmless URLs.
 * ```mermaid / ```plantuml / ```dot code blocks become SVG drawings, `$…$` / `$$…$$` TeX math MathML.
 */
import { DIAGRAM_NAME, FENCE_LANG, renderDiagrams } from '../../../src/core/diagram'
import { displayEnd, findMath } from '../../../src/core/math/scan'
import { texMathml } from '../../../src/core/math/tex'
import { highlight, languageOf } from '../../../src/core/syntax'
import { safeHref } from '../../../src/core/url'

export interface MarkdownOptions {
  /** Draw ```mermaid, ```plantuml / ```puml and ```dot / ```graphviz code blocks as SVG. Default true. */
  diagrams?: boolean
  /** `id` attributes on headings (from their text) so `#links` reach them. Default true. */
  headingIds?: boolean
  /** `$…$` and `$$…$$` TeX math as MathML (the TeX kept in an annotation). Default true. */
  math?: boolean
  /** Color code blocks in a known language: `<span class="hl-keyword">` and the like around their tokens. Default false. */
  highlight?: boolean
}

interface Ctx {
  refs: Map<string, { href: string; title?: string }>
  diagrams: boolean
  ids: boolean
  math: boolean
  slugs: Map<string, number>
  highlight: boolean
  /** quotes and lists the block being read is inside */
  depth: number
  /** empty cells added so far to the rows of tables that were shorter than their header */
  filled: number
}

/** the class of each token kind (see src/core/syntax) */
const HL: Record<string, string> = {
  c: 'comment', k: 'keyword', s: 'string', n: 'number', o: 'operator', a: 'attr', t: 'tag', m: 'meta', f: 'function', y: 'type', h: 'heading', b: 'bold', i: 'italic',
}

/** a code block's text as HTML: escaped, its tokens in spans when it is in a language the highlighter knows */
function codeHtml(body: string, lang: string, ctx: Ctx): string {
  const id = languageOf(lang)
  if (!ctx.highlight || !id || id === 'text') return esc(body)
  return highlight(id, body)
    .map(([c, t]) => (c && HL[c] ? `<span class="hl-${HL[c]}">${esc(t)}</span>` : esc(t)))
    .join('')
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
/** `esc` undone */
const unesc = (s: string) => s.replace(/&(amp|lt|gt|quot);/g, (_, e: string) => ({ amp: '&', lt: '<', gt: '>', quot: '"' })[e]!)

// (Each of these reads a line once whatever it holds: a pattern where two runs may share the same spaces, as
// `[ \t]*…[ \t]*$`, tries every way to share them, the square of their count.)
const FENCE = /^( {0,3})(`{3,}|~{3,})(?![^`\n]*`)[ \t]*([^\s`]*)/
const ATX_OPEN = /^ {0,3}(#{1,6})(?=[ \t]|$)/

/**
 * A heading line `## text ##`: its level and text, the closing #s and the spaces around left out. Read by hand: the
 * pattern `(.*?)(?:[ \t]+#+)?[ \t]*$` looks for the end again from each character, so a long run of spaces in
 * the text took the square of its length.
 */
function atx(line: string): { level: number; text: string } | null {
  const m = ATX_OPEN.exec(line)
  if (!m) return null
  const sp = (c: string) => c === ' ' || c === '\t'
  let from = m[0].length
  while (from < line.length && sp(line[from])) from++
  let to = line.length
  while (to > from && sp(line[to - 1])) to--
  // closing #s: only after a space (`# a#` and `# ###` keep theirs)
  let h = to
  while (h > from && line[h - 1] === '#') h--
  if (h < to && h > from && sp(line[h - 1])) {
    to = h
    while (to > from && sp(line[to - 1])) to--
  }
  return { level: m[1].length, text: line.slice(from, to) }
}
const SETEXT = /^ {0,3}(=+|-+)[ \t]*$/
const HR = /^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$/
const QUOTE = /^ {0,3}> ?(.*)$/
const LIST = /^( {0,3})([-*+]|\d{1,9}[.)])(?:([ \t]{1,4})(.*)|[ \t]*)$/
const DELIM = /^ {0,3}\|?[ \t]*:?-+:?(?:[ \t]*\|[ \t]*:?-+:?)*[ \t]*(?:\|[ \t]*)?$/
const REF = /^ {0,3}\[([^\]]+)\]:[ \t]*<?([^\s>]+)>?(?:[ \t]+(?:"([^"]*)"|'([^']*)'|\(([^)]*)\)))?[ \t]*$/

const label = (s: string) => s.trim().replace(/\s+/g, ' ').toLowerCase()

/** Markdown text → HTML. */
export function markdownToHtml(md: string, opts: MarkdownOptions = {}): string {
  const lines = md.replace(/^﻿/, '').replace(/\r\n?/g, '\n').replace(/\t/g, '    ').split('\n')
  const ctx: Ctx = { refs: new Map(), diagrams: opts.diagrams !== false, ids: opts.headingIds !== false, math: opts.math !== false, slugs: new Map(), highlight: !!opts.highlight, depth: 0, filled: 0 }
  // link reference definitions (outside code blocks) are read first and leave no text
  const kept: string[] = []
  let fence: string | null = null
  for (const l of lines) {
    const f = FENCE.exec(l)
    if (fence) {
      if (f && f[2][0] === fence[0] && f[2].length >= fence.length && !f[3]) fence = null
      kept.push(l)
      continue
    }
    if (f) fence = f[2]
    const r = !fence && REF.exec(l)
    if (r) {
      const key = label(r[1])
      if (!ctx.refs.has(key)) ctx.refs.set(key, { href: r[2], title: r[3] ?? r[4] ?? r[5] })
      continue
    }
    kept.push(l)
  }
  return blocks(kept, ctx, false)
}

/** a line that starts a block other than a paragraph (ends a lazy continuation) */
const startsBlock = (l: string) => FENCE.test(l) || ATX_OPEN.test(l) || HR.test(l) || QUOTE.test(l) || LIST.test(l)

/**
 * Quotes and lists inside one another, at most: each level is read by a call of `blocks` and reads its lines again, so
 * a line of thousands of `>` overflowed the stack. What is deeper stays as text.
 */
const MAX_NESTING = 100

/** the blocks inside a quote or a list item */
function nested(lines: string[], ctx: Ctx, tight: boolean): string {
  ctx.depth++
  const html = blocks(lines, ctx, tight)
  ctx.depth--
  return html
}

function blocks(lines: string[], ctx: Ctx, tight: boolean): string {
  const deep = ctx.depth >= MAX_NESTING
  const out: string[] = []
  let para: string[] = []
  const flush = () => {
    if (!para.length) return
    const html = inline(para.map((l) => l.replace(/^ +/, '')).join('\n').trimEnd(), ctx)
    out.push(tight ? html : `<p>${html}</p>`)
    para = []
  }
  let i = 0
  while (i < lines.length) {
    const line = lines[i]
    if (!line.trim()) {
      flush()
      i++
      continue
    }
    let m: RegExpExecArray | null
    if ((m = FENCE.exec(line))) {
      flush()
      const indent = m[1].length
      const mark = m[2]
      const close = new RegExp(`^ {0,3}${mark[0] === '`' ? '`' : '~'}{${mark.length},}[ \\t]*$`)
      const body: string[] = []
      i++
      while (i < lines.length && !close.test(lines[i])) body.push(lines[i++].replace(new RegExp(`^ {0,${indent}}`), ''))
      i++
      out.push(code(body.join('\n'), m[3], ctx))
      continue
    }
    if (!para.length && /^ {4}/.test(line)) {
      const body: string[] = []
      while (i < lines.length && (/^ {4}/.test(lines[i]) || !lines[i].trim())) body.push(lines[i++].slice(4))
      while (body.length && !body[body.length - 1].trim()) body.pop()
      out.push(`<pre><code>${esc(body.join('\n'))}\n</code></pre>`)
      continue
    }
    // a $$ formula over several lines: they are the paragraph's, whatever they start with
    const dm = ctx.math ? displayEnd(lines, i) : -1
    if (dm > i) {
      para.push(...lines.slice(i, dm + 1))
      i = dm + 1
      continue
    }
    const h = atx(line)
    if (h) {
      flush()
      out.push(heading(h.level, h.text, ctx))
      i++
      continue
    }
    if (para.length && (m = SETEXT.exec(line))) {
      const text = para.join('\n')
      para = []
      out.push(heading(m[1][0] === '=' ? 1 : 2, text, ctx))
      i++
      continue
    }
    if (HR.test(line)) {
      flush()
      out.push('<hr>')
      i++
      continue
    }
    if (!deep && QUOTE.test(line)) {
      flush()
      const inner: string[] = []
      while (i < lines.length) {
        const q = QUOTE.exec(lines[i])
        if (q) inner.push(q[1])
        // lazy continuation of a paragraph in the quote
        else if (lines[i].trim() && inner.length && inner[inner.length - 1].trim() && !startsBlock(lines[i])) inner.push(lines[i])
        else break
        i++
      }
      out.push(`<blockquote>\n${nested(inner, ctx, false)}\n</blockquote>`)
      continue
    }
    if (!deep && (m = LIST.exec(line))) {
      // a list interrupts a paragraph only with content, and (numbered) from 1
      const empty = m[4] === undefined || !m[4].trim()
      if (!para.length || (!empty && (!/\d/.test(m[2]) || parseInt(m[2], 10) === 1))) {
        flush()
        i = list(lines, i, out, ctx)
        continue
      }
    }
    // (a table as GitHub has it: as many cells in the header as in the line under it; `a | b` over `---` is a heading)
    if (line.includes('|') && i + 1 < lines.length && DELIM.test(lines[i + 1]) && (lines[i + 1].includes('|') || !line.trim().startsWith('|')) && tableCells(line).length === tableCells(lines[i + 1]).length) {
      flush()
      i = table(lines, i, out, ctx)
      continue
    }
    para.push(line)
    i++
  }
  flush()
  return out.join('\n')
}

function list(lines: string[], start: number, out: string[], ctx: Ctx): number {
  const first = LIST.exec(lines[start])!
  const ordered = /\d/.test(first[2])
  const delim = first[2].slice(-1)
  const items: string[][] = []
  let loose = false
  let i = start
  while (i < lines.length) {
    const m = LIST.exec(lines[i])
    if (!m || /\d/.test(m[2]) !== ordered || m[2].slice(-1) !== delim) break
    // content starts after the marker and 1–4 spaces (more: one space, the rest is indented code)
    const gap = m[3] === undefined ? 1 : m[3].length > 4 ? 1 : m[3].length
    const width = m[1].length + m[2].length + gap
    const item = [m[3] === undefined ? '' : m[3].length > 4 ? m[3].slice(1) + m[4] : m[4]]
    i++
    let blank = false
    while (i < lines.length) {
      const l = lines[i]
      if (!l.trim()) {
        item.push('')
        blank = true
        i++
        continue
      }
      const lead = l.length - l.trimStart().length
      if (lead >= width) {
        item.push(l.slice(width))
        blank = false
        i++
        continue
      }
      if (blank) break
      // lazy continuation of the item's paragraph
      if (!startsBlock(l) && item[item.length - 1].trim()) {
        item.push(l)
        i++
        continue
      }
      break
    }
    let trailing = false
    while (item.length > 1 && !item[item.length - 1].trim()) {
      item.pop()
      trailing = true
    }
    // a blank line between two blocks of the item: a loose list (paragraphs)
    for (let k = 1; k + 1 < item.length; k++) if (!item[k].trim() && item[k + 1].trim() && !/^\s/.test(item[k + 1]) && !LIST.test(item[k + 1])) loose = true
    items.push(item)
    if (trailing) {
      const next = i < lines.length ? LIST.exec(lines[i]) : null
      if (next && /\d/.test(next[2]) === ordered && next[2].slice(-1) === delim) loose = true
    }
  }
  const startNo = ordered ? parseInt(first[2], 10) : 1
  out.push(ordered ? `<ol${startNo !== 1 ? ` start="${startNo}"` : ''}>` : '<ul>')
  for (const item of items) {
    const task = /^\[([ xX])\][ \t]+/.exec(item[0])
    if (task) item[0] = item[0].slice(task[0].length)
    const body = nested(item, ctx, !loose)
    const box = task ? `<input type="checkbox" disabled${task[1] === ' ' ? '' : ' checked'}> ` : ''
    out.push(task ? `<li class="task-list-item">${box}${body}</li>` : `<li>${body}</li>`)
  }
  out.push(ordered ? '</ol>' : '</ul>')
  return i
}

/** the cells of a table row: split at the `|` that are not escaped, those at its ends left out */
function tableCells(l: string): string[] {
  let s = l.trim()
  if (s.startsWith('|')) s = s.slice(1)
  if (s.endsWith('|') && !s.endsWith('\\|')) s = s.slice(0, -1)
  return s.split(/(?<!\\)\|/).map((c) => c.trim().replace(/\\\|/g, '|'))
}

/**
 * Empty cells added to the short rows of a document's tables, at most: a wide header over many short rows made a page
 * as large as their product.
 */
const MAX_FILLED_CELLS = 500_000

function table(lines: string[], i: number, out: string[], ctx: Ctx): number {
  const cells = tableCells
  const head = cells(lines[i])
  const align = cells(lines[i + 1]).map((c) => (c.startsWith(':') && c.endsWith(':') ? 'center' : c.endsWith(':') ? 'right' : c.startsWith(':') ? 'left' : ''))
  i += 2
  const rows: string[][] = []
  while (i < lines.length && lines[i].trim() && !startsBlock(lines[i])) rows.push(cells(lines[i++]))
  const cell = (tag: string, c: string | undefined, k: number) => `<${tag}${align[k] ? ` style="text-align:${align[k]}"` : ''}>${inline(c ?? '', ctx)}</${tag}>`
  let html = `<table>\n<thead>\n<tr>${head.map((c, k) => cell('th', c, k)).join('')}</tr>\n</thead>`
  /** a row's cells: as many as the header's, the missing ones empty while the document has not had too many of those */
  const row = (r: string[]) => {
    const empty = Math.min(Math.max(0, head.length - r.length), MAX_FILLED_CELLS - ctx.filled)
    ctx.filled += empty
    return head.slice(0, r.length + empty).map((_, k) => cell('td', r[k], k)).join('')
  }
  if (rows.length) html += `\n<tbody>\n${rows.map((r) => `<tr>${row(r)}</tr>`).join('\n')}\n</tbody>`
  out.push(html + '\n</table>')
  return i
}

function heading(level: number, text: string, ctx: Ctx): string {
  const html = inline(text.trim(), ctx)
  if (!ctx.ids) return `<h${level}>${html}</h${level}>`
  const base =
    html
      .replace(/<annotation\b[\s\S]*?<\/annotation>/g, '')
      .replace(/<[^>]*>/g, '')
      .replace(/&\w+;|&#\d+;/g, '')
      .toLowerCase()
      .replace(/[^\p{L}\p{N}\s_-]/gu, '')
      .trim()
      .replace(/\s+/g, '-') || 'section'
  const n = ctx.slugs.get(base) ?? 0
  ctx.slugs.set(base, n + 1)
  return `<h${level} id="${esc(n ? `${base}-${n}` : base)}">${html}</h${level}>`
}

function code(body: string, info: string, ctx: Ctx): string {
  const lang = info.toLowerCase().replace(/[^\w+#.-]/g, '')
  const diagram = FENCE_LANG[lang]
  if (diagram && ctx.diagrams) {
    try {
      return renderDiagrams(diagram, body)
        .map((d) => `<figure class="md-diagram md-${diagram}">${d.svg}</figure>`)
        .join('\n')
    } catch (e) {
      return (
        `<div class="md-diagram-error"><p>${esc(DIAGRAM_NAME[diagram])} diagram not drawn: ${esc((e as Error).message)}</p>` +
        `<pre><code class="language-${lang}">${esc(body)}\n</code></pre></div>`
      )
    }
  }
  return `<pre><code${lang ? ` class="language-${lang}"` : ''}>${codeHtml(body, lang, ctx)}${body ? '\n' : ''}</code></pre>`
}

/** URLs a picture may load: web, relative, and data: images */
function safeSrc(src: string): string | undefined {
  const s = src.trim()
  if (/^data:image\/(png|jpe?g|gif|webp|svg\+xml|avif|bmp);/i.test(s)) return s
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(s.replace(/[\u0000- ]/g, ''))?.[1].toLowerCase()
  return !scheme || scheme === 'http' || scheme === 'https' ? s : undefined
}

const PUNCT = /\\([!"#$%&'()*+,\-./:;<=>?@[\\\]^_`{|}~])/g
const REF_LINK = /(!?)\[((?:[^[\]\\]|\\.)*)\](?:\[((?:[^[\]\\]|\\.)*)\])?/g

function inline(src: string, ctx: Ctx): string {
  const slots: string[] = []
  const hold = (html: string) => `\u0000${slots.push(html) - 1}\u0001`
  const unwrap = (u: string) => u.replace(/^<|>$/g, '')
  /**
   * An address as it is meant, its held parts (escaped punctuation: "javascript\:") put back: what is checked is what
   * the page gets, not text a held part hides a scheme in
   */
  const literal = (u: string) => {
    for (let k = 0; k < 4 && u.includes('\u0000'); k++) u = u.replace(/\u0000(\d+)\u0001/g, (_, n: string) => unesc(slots[Number(n)] ?? ''))
    // (a part that cannot be put back is no address)
    return u.includes('\u0000') ? '\u0000' : u.replace(PUNCT, '$1')
  }
  const link = (href: string, html: string, title?: string) => {
    const h = safeHref(literal(href))
    // `html` is markup already: held whole so it is not escaped again
    return hold(h ? `<a href="${esc(h)}"${title ? ` title="${esc(title)}"` : ''}>${html}</a>` : html)
  }
  const image = (src: string, alt: string, title?: string) => {
    const s = safeSrc(literal(src))
    const a = esc(alt.replace(PUNCT, '$1').replace(/[*_~`]/g, ''))
    return hold(s ? `<img src="${esc(s)}" alt="${a}"${title ? ` title="${esc(title)}"` : ''}>` : a)
  }
  let s = src.replace(/[\u0000\u0001]/g, '�')
  // TeX math first: between its $ / $$ is TeX, not Markdown (code spans are skipped there, escaped dollars too)
  if (ctx.math) {
    const spans = findMath(s)
    if (spans.length) {
      let t = ''
      let at = 0
      for (const m of spans) {
        t += s.slice(at, m.start) + hold(texMathml(m.tex, m.delim === '$$'))
        at = m.end
      }
      s = t + s.slice(at)
    }
  }
  // code spans first: nothing inside them is markup
  s = codeSpans(s, (c) => {
    const t = c.replace(/\n/g, ' ')
    return hold(`<code>${esc(/^ .* $/.test(t) && t.trim() ? t.slice(1, -1) : t)}</code>`)
  })
  s = s.replace(/\\\n/g, () => hold('<br>\n'))
  s = s.replace(PUNCT, (_, c: string) => hold(esc(c)))
  s = s.replace(/<((?:https?|ftp):\/\/[^\s<>]+|mailto:[^\s<>]+)>/gi, (_, u: string) => link(u, esc(u)))
  s = s.replace(/<([\w.+-]+@[\w-]+(?:\.[\w-]+)+)>/g, (_, e: string) => link('mailto:' + e, esc(e)))
  s = links(s, '![', (alt, u, title) => image(unwrap(u), alt, title))
  s = links(s, '[', (text, u, title) => link(unwrap(u), emphasis(text), title))
  s = s.replace(REF_LINK, (m, bang: string, text: string, ref?: string) => {
    const def = ctx.refs.get(label(ref || text))
    if (!def) return m
    return bang ? image(def.href, text, def.title) : link(def.href, emphasis(text), def.title)
  })
  // bare web addresses
  s = s.replace(/(^|[\s(*_~])((?:https?:\/\/|www\.)[^\s<\u0000]*[^\s<\u0000.,:;"')\]!?*_~])/g, (_, pre: string, u: string) => pre + link(u.startsWith('www.') ? 'http://' + u : u, esc(u)))
  s = emphasis(s)
  // put the held parts back (they may hold others)
  for (let k = 0; k < 4 && s.includes('\u0000'); k++) s = s.replace(/\u0000(\d+)\u0001/g, (_, n: string) => slots[Number(n)])
  return s
}

// The scans below read a text once, whatever it holds. The patterns they stand for, as `(`+)([\s\S]*?)\1` or
// `\[(…)\]\(…\)`, read on to the end of the text from every mark that opens and finds nothing to close it: a
// megabyte of `**a `, of backticks or of `[` kept the page for minutes. What they match is the same.

const isSpace = (c: string | undefined) => c !== undefined && /\s/.test(c)

/**
 * Code spans: backticks, and the next run of as many. A run that no other closes is tried without its first
 * backtick, then without two…: "``a`" is a backtick and the code "a".
 */
function codeSpans(s: string, wrap: (code: string) => string): string {
  if (!s.includes('`')) return s
  // the runs of backticks: where each starts and how long it is; those of each length, in order
  const starts: number[] = []
  const lens: number[] = []
  const ofLen = new Map<number, number[]>()
  for (let i = s.indexOf('`'); i >= 0; ) {
    let j = i + 1
    while (s[j] === '`') j++
    const same = ofLen.get(j - i)
    if (same) same.push(starts.length)
    else ofLen.set(j - i, [starts.length])
    starts.push(i)
    lens.push(j - i)
    i = s.indexOf('`', j)
  }
  // (the runs are gone through in order: where the search of a length stopped, the next one goes on)
  const at = new Map<number, number>()
  const next = (len: number, after: number): number => {
    const runs = ofLen.get(len)
    if (!runs) return -1
    let k = at.get(len) ?? 0
    while (k < runs.length && runs[k] <= after) k++
    at.set(len, k)
    return k < runs.length ? runs[k] : -1
  }
  let out = ''
  let last = 0
  for (let k = 0; k < starts.length; k++) {
    let len = lens[k]
    let close = -1
    for (; len >= 1 && close < 0; len--) close = next(len, k)
    if (close < 0) continue
    const end = starts[k] + lens[k]
    // (`len` went one past the length that closed)
    out += s.slice(last, end - len - 1) + wrap(s.slice(end, starts[close]))
    last = starts[close] + lens[close]
    k = close
  }
  return out + s.slice(last)
}

const LINE_END = /[\n\r\u2028\u2029]/

/**
 * `[text](address "title")`, or `![alt](…)` with `open` "![": the text may hold `[pairs]` (not nested), the address
 * is `<…>` on one line or has no space (its parentheses in pairs), the title is in "…", '…' or (…).
 */
function links(s: string, open: '[' | '![', repl: (text: string, url: string, title: string | undefined) => string): string {
  if (!s.includes('](')) return s
  const n = s.length
  // where the next of some characters is, from each place (-1: nowhere); made when first asked for
  const tables = new Map<string, Int32Array>()
  const next = (chars: string): Int32Array => {
    let t = tables.get(chars)
    if (!t) {
      t = new Int32Array(n + 2).fill(-1)
      for (let i = n - 1; i >= 0; i--) t[i] = chars.includes(s[i]) ? i : t[i + 1]
      tables.set(chars, t)
    }
    return t
  }
  const bracket = next(']')
  // where the text that starts at a place ends: the ] that is not of a pair inside it (-1: it does not end, -2: not looked at yet)
  const ends = new Int32Array(n + 2).fill(-2)
  const textEnd = (from: number): number => {
    const seen: number[] = []
    let i = from
    let end = -1
    for (;;) {
      if (ends[i] !== -2) {
        end = ends[i]
        break
      }
      seen.push(i)
      if (i >= n) break
      const c = s[i]
      if (c === ']') {
        end = i
        break
      }
      if (c === '[') {
        const j = bracket[i + 1]
        if (j < 0) break
        i = j + 1
      } else if (c === '\\') {
        if (i + 1 >= n || LINE_END.test(s[i + 1])) break
        i += 2
      } else i++
    }
    // (every text that starts on the way ends there too)
    for (const k of seen) ends[k] = end
    return end
  }
  const plain = (c: string | undefined) => c !== undefined && c !== '(' && c !== ')' && !isSpace(c)
  /** after an address that ends before `d`: a title after white space, or none, then the `)` */
  const rest = (d: number, url: string): { end: number; url: string; title?: string } | null => {
    let k = d
    while (isSpace(s[k])) k++
    if (s[k] === ')') return { end: k + 1, url }
    const q = s[k]
    if (k === d || (q !== '"' && q !== "'" && q !== '(')) return null
    const close = next(q === '(' ? ')' : q)[k + 1]
    if (close < 0) return null
    let e = close + 1
    while (isSpace(s[e])) e++
    return s[e] === ')' ? { end: e + 1, url, title: s.slice(k + 1, close) } : null
  }
  /** `(address "title")` at `i` */
  const tail = (i: number) => {
    let j = i + 1
    while (isSpace(s[j])) j++
    if (s[j] === '<') {
      const g = next('>\n')[j + 1]
      const r = g >= 0 && s[g] === '>' ? rest(g + 1, s.slice(j, g + 1)) : null
      if (r) return r
    }
    let d = j
    for (;;) {
      while (plain(s[d])) d++
      if (s[d] !== '(') break
      let c = d + 1
      while (plain(s[c])) c++
      if (s[c] !== ')') break
      d = c + 1
    }
    return rest(d, s.slice(j, d))
  }
  let out = ''
  let last = 0
  let p = s.indexOf(open)
  while (p >= 0) {
    const from = p + open.length
    const end = textEnd(from)
    const t = end >= 0 && s[end + 1] === '(' ? tail(end + 1) : null
    if (t) {
      out += s.slice(last, p) + repl(s.slice(from, end), t.url, t.title)
      last = t.end
      p = s.indexOf(open, last)
    } else p = s.indexOf(open, p + 1)
  }
  return out + s.slice(last)
}

const WORD = /[\p{L}\p{N}_]/u
/** the character (a whole one, of two units too) that ends before `i` / starts at `i`; '' at the ends */
const before = (s: string, i: number) => (i >= 2 && /[\udc00-\udfff]/.test(s[i - 1]) && /[\ud800-\udbff]/.test(s[i - 2]) ? s.slice(i - 2, i) : s.slice(Math.max(0, i - 1), i))
const after = (s: string, i: number) => (i < s.length ? String.fromCodePoint(s.codePointAt(i)!) : '')

interface Mark {
  mark: string
  /** underscores: only at the edges of words */
  word?: boolean
  /** what the text between the marks may not start or end with, besides white space */
  not?: string
  wrap: (inner: string) => string
}

/**
 * The spans between a mark and the next one that may close it, in one pass: `close[i]` is the first place from `i`
 * where the mark closes, so a mark that nothing closes costs one look. As the pattern
 * `mark(?=\S)([\s\S]*?\S)mark` does, which reads on to the end of the text from every mark that opens:
 * `**a **a **a …` took the square of its length.
 */
function spans(s: string, m: Mark): string {
  const mark = m.mark
  if (!s.includes(mark)) return s
  const n = s.length
  const len = mark.length
  const edge = (c: string) => c !== '' && !isSpace(c) && c !== m.not
  const close = new Int32Array(n + 2).fill(-1)
  for (let i = n - len; i >= 1; i--) close[i] = s.startsWith(mark, i) && edge(s[i - 1]) && !(m.word && WORD.test(after(s, i + len))) ? i : close[i + 1]
  let out = ''
  let last = 0
  let p = s.indexOf(mark)
  while (p >= 0 && p + len < n) {
    const q = edge(s[p + len]) && !(m.word && WORD.test(before(s, p))) ? close[p + len + 1] : -1
    if (q < 0) {
      p = s.indexOf(mark, p + 1)
      continue
    }
    out += s.slice(last, p) + m.wrap(s.slice(p + len, q))
    last = q + len
    p = s.indexOf(mark, last)
  }
  return out + s.slice(last)
}

const MARKS: Mark[] = [
  { mark: '***', wrap: (x) => `<strong><em>${x}</em></strong>` },
  { mark: '**', wrap: (x) => `<strong>${x}</strong>` },
  { mark: '__', word: true, wrap: (x) => `<strong>${x}</strong>` },
  { mark: '*', not: '*', wrap: (x) => `<em>${x}</em>` },
  { mark: '_', word: true, not: '_', wrap: (x) => `<em>${x}</em>` },
  { mark: '~~', wrap: (x) => `<del>${x}</del>` },
]

/** escapes text (held parts aside) and marks strong / emphasis / strikethrough and hard breaks */
function emphasis(t: string): string {
  let s = esc(t)
  for (const m of MARKS) s = spans(s, m)
  // (from the first space of a run only: the run is not read again from each of its spaces)
  return s.replace(/(?<! ) {2,}\n/g, '<br>\n')
}
