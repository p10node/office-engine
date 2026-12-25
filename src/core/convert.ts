/**
 * Builds new Office files from plain formats (File → Open of CSV / text / Markdown / HTML).
 * DOM-free: HTML is turned into paragraphs on the React side (react/docx/html.ts).
 */
import { officeHex } from './color'
import { dict } from './dict'
import { codeStyleName, HIGHLIGHT } from './docx/styles'
import type { RunSet, TexMath } from './docx/types'
import { M_NS, MC_NS, mathOmml, OE_NS } from './math/omml'
import { displayEnd, findMath } from './math/scan'
import { OoxmlPack, Part, PKG_REL_NS as PKG_REL, PML_CT, pmlLayoutXml, pmlMasterXml, pmlPresentationXml, pmlSlideXml, REL_NS as REL, SML_CT, SML_NS, SML_NS_R, THEME_CT, WML_CT, XML_HEAD as XML } from './ooxml'
import { escAttr, escText } from './raw'
import { safeHref } from './url'

/** rows as delimited text: a field is quoted when it holds the separator, a quote, a line break or outer spaces */
export function toCsv(rows: string[][], sep = ','): string {
  const q = (v: string) => (v.includes(sep) || /["\r\n]/.test(v) || /^\s|\s$/.test(v) ? `"${v.replace(/"/g, '""')}"` : v)
  return rows.map((r) => r.map(q).join(sep)).join('\r\n') + '\r\n'
}

const DOCX_MIME = `${WML_CT}.document`
const XLSX_MIME = `${SML_CT}.sheet`

// ---------------------------------------------------------------- CSV → XLSX

const SEPARATORS = ['\t', ';', ',', '|'] as const

/**
 * Excel's `sep=X` first line (optional UTF-8 BOM, optional quotes, single ASCII separator other than `"`):
 * returns the separator and the character offset where the next line starts, or null.
 */
export function sepDirective(text: string): { sep: string; next: number } | null {
  const start = text.charCodeAt(0) === 0xfeff ? 1 : 0
  const m = /^(?:"sep=([\t\x20-\x21\x23-\x7e])"|sep=([\t\x20-\x21\x23-\x7e]))(?:\r\n|\r|\n|$)/i.exec(text.slice(start, start + 10))
  if (!m) return null
  return { sep: m[1] ?? m[2], next: start + m[0].length }
}

/** counts fields per non-empty row over the first rows of `text` for one candidate separator, respecting quotes */
function scoreSeparator(text: string, sep: string): { freq: number; mode: number; broken: number } {
  const maxRows = 40
  const limit = Math.min(text.length, 32768)
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0
  let rows = 0
  let fields = 1
  let fieldEmpty = true
  let rowContent = false
  let quoted = false
  let afterClose = false
  let broken = 0
  const counts = new Map<number, number>()
  const finishRow = () => {
    if (rowContent) {
      rows++
      if (fields > 1) counts.set(fields, (counts.get(fields) ?? 0) + 1)
    }
    fields = 1
    fieldEmpty = true
    rowContent = false
    quoted = false
    afterClose = false
  }
  while (i < limit && rows < maxRows) {
    const ch = text[i]
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') i += 2
        else {
          quoted = false
          afterClose = true
          i++
        }
      } else {
        rowContent = true
        i++
      }
      continue
    }
    if (ch === sep) {
      fields++
      fieldEmpty = true
      rowContent = true
      afterClose = false
      i++
      continue
    }
    if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++
      finishRow()
      i++
      continue
    }
    if (afterClose) {
      broken++
      afterClose = false
    }
    if (ch === '"' && fieldEmpty) {
      quoted = true
      fieldEmpty = false
      rowContent = true
      i++
      continue
    }
    if (ch === '"') broken++
    fieldEmpty = false
    rowContent = true
    i++
  }
  if ((i >= text.length || rows === 0) && rows < maxRows) {
    if (i >= text.length && quoted) broken++
    finishRow()
  }
  let freq = 0
  let mode = 0
  for (const [k, n] of counts) {
    if (n > freq || (n === freq && k > mode)) {
      freq = n
      mode = k
    }
  }
  return { freq, mode, broken }
}

/**
 * Separator of a delimited text file: an Excel `sep=X` first line, else the candidate (tab, semicolon, comma, pipe)
 * that splits the most of the first rows into the same number of fields (> 1), respecting quoted fields.
 */
export function detectSeparator(text: string): string {
  const dir = sepDirective(text)
  if (dir) return dir.sep
  let best: string = ','
  let bestScore = { freq: 0, mode: 0, broken: Infinity }
  for (const sep of SEPARATORS) {
    const s = scoreSeparator(text, sep)
    if (!s.freq) continue
    if (
      s.freq > bestScore.freq ||
      (s.freq === bestScore.freq && (s.broken < bestScore.broken || (s.broken === bestScore.broken && s.mode > bestScore.mode)))
    ) {
      best = sep
      bestScore = s
    }
  }
  return best
}

/** RFC 4180 parser (quoted fields, escaped quotes, CRLF / LF, newlines inside quotes, Excel `sep=` header). */
export function parseCsv(text: string, sep?: string): string[][] {
  const dir = sepDirective(text)
  const useSep = sep ?? dir?.sep ?? detectSeparator(text)
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let quoted = false
  let i = dir && useSep === dir.sep ? dir.next : text.charCodeAt(0) === 0xfeff ? 1 : 0
  const n = text.length
  for (; i < n; i++) {
    const ch = text[i]
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"'
          i++
        } else quoted = false
      } else field += ch
    } else if (ch === '"' && field === '') quoted = true
    else if (ch === useSep) {
      row.push(field)
      field = ''
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++
      row.push(field)
      rows.push(row)
      row = []
      field = ''
    } else field += ch
  }
  if (field !== '' || row.length) {
    row.push(field)
    rows.push(row)
  }
  return rows
}

function colName(c: number): string {
  let s = ''
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s
  return s
}

const NUMBER = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/

/**
 * What a delimited text field holds: a number (not a code like "007", nor one of more than 15 digits), a boolean, or
 * text (null). `decimalComma`: "12,5" is a number. Cheap for the common case: text allocates nothing.
 */
export function fieldValue(v: string, decimalComma = false): number | boolean | null {
  let t = v
  if (t.charCodeAt(0) <= 32 || t.charCodeAt(t.length - 1) <= 32) t = t.trim()
  const n = t.length
  if (!n) return null
  const c0 = t.charCodeAt(0)
  // a digit, a sign or a decimal point first: a number, or text that looks like one
  if ((c0 >= 48 && c0 <= 57) || c0 === 45 || c0 === 43 || c0 === 46 || (decimalComma && c0 === 44)) {
    if (decimalComma && /^[-+]?\d*,\d+$/.test(t)) t = t.replace(',', '.')
    if (!NUMBER.test(t) || /^[-+]?0\d/.test(t)) return null
    let digits = 0
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i)
      if (c >= 48 && c <= 57) digits++
    }
    // (1e999 is a number of no cell: "Infinity" written into the workbook, which Excel calls damaged)
    if (digits > 15) return null
    const x = Number(t)
    return Number.isFinite(x) ? x : null
  }
  if ((n === 4 || n === 5) && (c0 === 116 || c0 === 84 || c0 === 102 || c0 === 70)) {
    const l = t.toLowerCase()
    if (l === 'true') return true
    if (l === 'false') return false
  }
  return null
}

/** Value written for a CSV field: numbers (but not codes like "007") and booleans keep their type. */
function cellXml(ref: string, v: string, decimalComma: boolean): string {
  if (v === '') return ''
  const k = fieldValue(v, decimalComma)
  if (typeof k === 'number') return `<c r="${ref}"><v>${k}</v></c>`
  if (typeof k === 'boolean') return `<c r="${ref}" t="b"><v>${k ? 1 : 0}</v></c>`
  return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escText(v)}</t></is></c>`
}

/**
 * Builds a one-sheet workbook from rows of text.
 * `decimalComma`: "12,5" is a number (semicolon-separated files from comma-decimal locales).
 */
export function rowsToXlsx(rows: string[][], sheetName = 'Sheet1', decimalComma = false): Promise<Blob> {
  const widths: number[] = []
  let data = ''
  rows.forEach((row, r) => {
    let cells = ''
    row.forEach((v, c) => {
      cells += cellXml(colName(c) + (r + 1), v, decimalComma)
      const len = Math.max(...v.split('\n').map((l) => l.length))
      if (len > (widths[c] ?? 0)) widths[c] = len
    })
    if (cells) data += `<row r="${r + 1}">${cells}</row>`
  })
  let cols = ''
  widths.forEach((len, c) => {
    if (len > 9) cols += `<col min="${c + 1}" max="${c + 1}" width="${Math.min(60, len + 2)}" customWidth="1"/>`
  })
  const name = sheetName.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31).trim() || 'Sheet1'
  const pack = new OoxmlPack('xl/workbook.xml', XLSX_MIME)
  const wb = new Part('xl/workbook.xml')
  wb.rel('worksheet', 'worksheets/sheet1.xml')
  wb.rel('styles', 'styles.xml')
  pack.addMain(wb, `${XML}<workbook ${SML_NS_R}><bookViews><workbookView/></bookViews><sheets><sheet name="${escAttr(name)}" sheetId="1" r:id="rId1"/></sheets></workbook>`)
  pack.add(
    'xl/worksheets/sheet1.xml',
    `${XML}<worksheet ${SML_NS_R}><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${data}</sheetData></worksheet>`,
    `${SML_CT}.worksheet+xml`,
  )
  pack.add(
    'xl/styles.xml',
    `${XML}<styleSheet ${SML_NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>` +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    `${SML_CT}.styles+xml`,
  )
  return pack.pack()
}

// ---------------------------------------------------------------- text / Markdown → DOCX

export interface ImportRun {
  text: string
  set?: RunSet
  href?: string
  /** a TeX formula (written as an equation; `text` is not used) */
  math?: TexMath
  /** a picture in the line (`text` is not used) */
  picture?: ImportPicture
}

/** a PNG / JPEG / GIF / BMP / WebP picture, in the line of text */
export interface ImportPicture {
  data: Uint8Array
  /** its file extension: 'png', 'jpeg', 'gif', 'bmp', 'webp' */
  ext: string
  /** size in px (1/96 in) */
  w: number
  h: number
  alt?: string
}

/** a table: rows of cells, each holding paragraphs */
export interface ImportTable {
  rows: ImportCell[][]
  /** hairlines around and between the cells (else none) */
  borders?: boolean
  /** each column's share of the text width (they add up to 1), else columns of one width */
  widths?: number[]
}

export interface ImportCell {
  paras: ImportPara[]
  colSpan?: number
  rowSpan?: number
  /** background, '#rrggbb' */
  fill?: string
}

/** a picture of its own paragraph: an SVG drawing (diagrams) */
export interface ImportImage {
  svg: string
  /** size in px (1/96 in) */
  w: number
  h: number
  alt?: string
}

export interface ImportPara {
  runs: ImportRun[]
  /** heading level 1-6 */
  heading?: number
  list?: 'bullet' | 'number'
  /** nesting of the list item (0: first level) */
  level?: number
  /** a numbered list that does not count from 1: the number of its first item */
  start?: number
  align?: 'center'
  image?: ImportImage
  /** a table in place of the paragraph (`runs` is not used) */
  table?: ImportTable
  /** a hairline under the paragraph */
  rule?: boolean
  /** space after the paragraph in pt (else the document's 8 pt) */
  after?: number
  /**
   * A code block, in this language ('' for none): written in a "Source Code" paragraph style named after it, which
   * the reader turns back into `Paragraph.code` (see codeStyleName)
   */
  code?: string
}

export interface DocxOptions {
  /** Letter landscape instead of portrait */
  landscape?: boolean
}

/** One paragraph per line. */
export function textToParas(text: string): ImportPara[] {
  return text
    .replace(/^﻿/, '')
    .split(/\r\n|\r|\n/)
    .map((line) => ({ runs: line ? [{ text: line }] : [] }))
}

const escHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** a space-like character (JS `\s`) */
const isSp = (c: string) => /\s/.test(c)
/** the character at `i` / that ends before `i`, whole when it is of two units (a letter past U+FFFF is a letter) */
const charAt = (s: string, i: number): string | undefined => (i < s.length ? String.fromCodePoint(s.codePointAt(i)!) : undefined)
const charBefore = (s: string, i: number): string => (i >= 2 && /[\udc00-\udfff]/.test(s[i - 1]) && /[\ud800-\udbff]/.test(s[i - 2]) ? s.slice(i - 2, i) : s[i - 1])

/**
 * Emphasis spans in one left-to-right pass. `close[k][i]` is the first index >= i where a valid closer of mark k starts, so
 * an opener with no closer costs O(1): the lazy regexes this replaces rescanned the rest of the line from every opener (quadratic).
 * Same matching as `(mark)(?=\S)(.+?)(?<=\S)mark` with an optional `(^|[^mark\w])` before the opener.
 */
function spans(s: string, marks: string[], prefix: RegExp | null, closeOk: (next: string | undefined) => boolean, wrap: (inner: string) => string): string {
  const n = s.length
  if (!marks.some((m) => s.includes(m))) return s
  const close = marks.map((m) => {
    const a = new Int32Array(n + 2).fill(-1)
    for (let i = n - 1; i >= 0; i--) a[i] = i >= 1 && s.startsWith(m, i) && !isSp(s[i - 1]) && closeOk(charAt(s, i + m.length)) ? i : a[i + 1]
    return a
  })
  let out = ''
  let last = 0
  let p = 0
  while (p < n) {
    let hit = false
    if (!prefix || p === 0 || (p - 1 >= last && prefix.test(charBefore(s, p)))) {
      for (let k = 0; k < marks.length && !hit; k++) {
        const m = marks[k]
        if (!s.startsWith(m, p) || p + m.length >= n || isSp(s[p + m.length])) continue
        const q = close[k][p + m.length + 1]
        if (q < 0) continue
        out += s.slice(last, p) + wrap(s.slice(p + m.length, q))
        p = last = q + m.length
        hit = true
      }
    }
    if (!hit) p++
  }
  return out + s.slice(last)
}

/** `[text](url …)` links, or `![alt](url …)` images; one pass, the `]` and `)` searches are remembered so unclosed ones stay linear */
function links(s: string, image: boolean, repl: (text: string, url: string) => string): string {
  const open = image ? '![' : '['
  let out = ''
  let last = 0
  let p = s.indexOf(open)
  const memo = { b: [-2, -2], r: [-2, -2] }
  const find = (ch: string, from: number, c: number[]) => {
    if (c[0] <= from && (c[1] === -1 || c[1] >= from)) return c[1]
    c[0] = from
    return (c[1] = s.indexOf(ch, from))
  }
  while (p >= 0) {
    const t = p + open.length
    const q = find(']', t, memo.b)
    if (q < 0) break
    const u = q + 2
    if ((image || q > t) && s[q + 1] === '(' && u < s.length && s[u] !== ')' && !isSp(s[u])) {
      // the address: its parentheses in pairs, as in https://en.wikipedia.org/wiki/Foo_(bar) (it ended at the first
      // `)`, which left one in the text). Looked through for 2048 characters at most: a text of `[a](x(x(…` stays linear.
      let e = u
      let depth = 0
      for (const stop = Math.min(s.length, u + 2048); e < stop && !isSp(s[e]); e++) {
        if (s[e] === '(') depth++
        else if (s[e] === ')' && depth-- === 0) break
      }
      const r = s[e] === ')' ? e : find(')', e, memo.r)
      if (r < 0) {
        // no `)` anywhere after: nothing later can match either
        break
      }
      out += s.slice(last, p) + repl(s.slice(t, q), s.slice(u, e))
      last = r + 1
      p = s.indexOf(open, last)
      continue
    }
    p = s.indexOf(open, p + 1)
  }
  return out + s.slice(last)
}

/** a character that is no part of a word: what may stand before an underscore that opens emphasis */
const NOT_WORD = /[^\p{L}\p{N}_]/u
/** what follows an underscore that closes emphasis: the end, or no part of a word */
const endsWord = (c: string | undefined) => c === undefined || NOT_WORD.test(c)

/** bold, italic and strikethrough of a text without a line terminator */
function emph(s: string): string {
  s = spans(s, ['**'], null, () => true, (x) => `<b>${x}</b>`)
  // underscores mark only at the edges of words (letters of any script): snake__case__name and tên_biến are text
  s = spans(s, ['__'], NOT_WORD, endsWord, (x) => `<b>${x}</b>`)
  s = spans(s, ['*'], /[^*\w]/, (c) => c !== '*', (x) => `<i>${x}</i>`)
  s = spans(s, ['_'], NOT_WORD, endsWord, (x) => `<i>${x}</i>`)
  return spans(s, ['~~'], null, () => true, (x) => `<s>${x}</s>`)
}

/** inline Markdown: code, links, bold, italic, strikethrough (input already HTML-escaped) */
function mdInline(s: string): string {
  const code: string[] = []
  s = s.replace(/`([^`]+)`/g, (_, c: string) => `\u0000${code.push(c) - 1}\u0000`)
  // a backslash before punctuation: the character itself, never markup (an entity of the escaping stays whole)
  const lit: string[] = []
  s = s.replace(/\\(&(?:amp|lt|gt|quot);|[!-/:-@[-`{-~])/g, (_, c: string) => `\u0001${lit.push(c) - 1}\u0001`)
  s = links(s, true, (t) => t)
  // (the address checked as it will be, its escaped punctuation put back: "javascript\:" is a script link)
  s = links(s, false, (t, u) => (safeHref(u.replace(/\u0001(\d+)\u0001/g, (_, n: string) => lit[Number(n)] ?? '')) ? `<a href="${u}">${t}</a>` : t))
  // A span does not go over a line terminator: the marks are looked for between two of them. (A line has none; a text
  // given whole may, and a line separator in a megabyte of `**a ` was read with the patterns `spans` stands for.)
  s = s
    .split(/([\n\r\u2028\u2029])/)
    .map((part, k) => (k % 2 ? part : emph(part)))
    .join('')
  return s.replace(/\u0000(\d+)\u0000/g, (_, i: string) => `<code>${code[Number(i)]}</code>`).replace(/\u0001(\d+)\u0001/g, (_, i: string) => lit[Number(i)])
}

/**
 * Inline Markdown of source text (the lines of a paragraph are joined), its `$…$` / `$$…$$` formulas (see findMath) as
 * `<math>` elements holding the TeX as written; `math` false: none (an indented code block).
 */
function mathInline(src: string, math = true): string {
  const spans = math ? findMath(src) : []
  const held: string[] = []
  let text = src
  if (spans.length) {
    text = ''
    let at = 0
    for (const m of spans) {
      const html = `<math${m.delim === '$$' ? ' display="block"' : ''}><annotation encoding="application/x-tex">${escHtml(m.tex)}</annotation></math>`
      text += src.slice(at, m.start).replace(/\u0002/g, '�') + `\u0002${held.push(html) - 1}\u0002`
      at = m.end
    }
    text += src.slice(at).replace(/\u0002/g, '�')
  }
  const html = mdInline(escHtml(text.split('\n').map((l) => l.trim()).join(' ')))
  return held.length ? html.replace(/\u0002(\d+)\u0002/g, (_, k: string) => held[Number(k)]) : html
}

/** Small CommonMark subset → HTML: headings, paragraphs, lists, quotes, code blocks, rules, tables, TeX math. */
export function markdownToHtml(md: string): string {
  const lines = md.replace(/^﻿/, '').split(/\r\n|\r|\n/)
  const out: string[] = []
  let para: string[] = []
  let list: 'ul' | 'ol' | null = null
  const flush = () => {
    // the lines as written (a $$ formula keeps its line breaks); a paragraph indented as code has no math
    if (para.length) out.push(`<p>${mathInline(para.join('\n'), !/^(?: {4}|\t)/.test(para[0]))}</p>`)
    para = []
  }
  const closeList = () => {
    if (list) out.push(`</${list}>`)
    list = null
  }
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    const fence = /^\s*(```|~~~)/.exec(line)
    if (fence) {
      flush()
      closeList()
      const body: string[] = []
      while (++i < lines.length && !lines[i].trimStart().startsWith(fence[1])) body.push(lines[i])
      out.push(`<pre><code>${escHtml(body.join('\n'))}</code></pre>`)
      continue
    }
    if (!line.trim()) {
      flush()
      closeList()
      continue
    }
    // a $$ formula over several lines: they are the paragraph's, whatever they start with
    const dm = list ? -1 : displayEnd(lines, i)
    if (dm > i) {
      para.push(...lines.slice(i, dm + 1))
      i = dm
      continue
    }
    const h = /^\s{0,3}(#{1,6})\s+(.*)$/.exec(line)
    if (h) {
      // closing #s and the spaces around them off, by hand: a lazy `(.*?)\s*#*\s*$` is quadratic on a long run of spaces
      let e = h[2].trimEnd().length
      while (e > 0 && h[2][e - 1] === '#') e--
      h[2] = h[2].slice(0, e).trimEnd()
      flush()
      closeList()
      out.push(`<h${h[1].length}>${mathInline(h[2])}</h${h[1].length}>`)
      continue
    }
    if (/^\s{0,3}([-*_])(\s*\1){2,}\s*$/.test(line)) {
      flush()
      closeList()
      continue
    }
    // table: header row + separator row
    if (line.includes('|') && /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$/.test(lines[i + 1] ?? '')) {
      flush()
      closeList()
      const cells = (l: string) => l.trim().replace(/^\||\|$/g, '').split('|').map((c) => mathInline(c.trim()))
      const rows = [`<tr>${cells(line).map((c) => `<th><b>${c}</b></th>`).join('')}</tr>`]
      i++
      while (i + 1 < lines.length && lines[i + 1].includes('|') && lines[i + 1].trim()) rows.push(`<tr>${cells(lines[++i]).map((c) => `<td>${c}</td>`).join('')}</tr>`)
      out.push(`<table>${rows.join('')}</table>`)
      continue
    }
    const li = /^\s*(?:([-*+])|(\d+)[.)])\s+(.*)$/.exec(line)
    if (li) {
      flush()
      const kind = li[1] ? 'ul' : 'ol'
      if (list !== kind) {
        closeList()
        // a numbered list counts from its first number: "3. x", or the rest of a list a code block cut ("2. next")
        const n = kind === 'ol' ? Number(li[2]) : 1
        out.push(`<${kind}${n !== 1 && n <= 32767 ? ` start="${n}"` : ''}>`)
        list = kind
      }
      out.push(`<li>${mathInline(li[3].replace(/^\[[ xX]\]\s+/, (m) => (m[1] === ' ' ? '☐ ' : '☑ ')))}</li>`)
      continue
    }
    const q = /^\s*>\s?(.*)$/.exec(line)
    if (q) {
      flush()
      closeList()
      out.push(`<blockquote><i>${mathInline(q[1])}</i></blockquote>`)
      continue
    }
    if (list && /^\s{2,}\S/.test(line)) {
      // lazy continuation of the previous item
      out[out.length - 1] = out[out.length - 1].replace(/<\/li>$/, () => ` ${mathInline(line.trim())}</li>`)
      continue
    }
    closeList()
    para.push(line)
  }
  flush()
  closeList()
  return out.join('\n')
}

const HL_NAME: Record<string, string> = dict(Object.fromEntries(Object.entries(HIGHLIGHT).map(([k, v]) => [v, k])))

function rPrXml(set: RunSet | undefined): string {
  if (!set) return ''
  let x = ''
  if (set.font) x += `<w:rFonts w:ascii="${escAttr(set.font)}" w:hAnsi="${escAttr(set.font)}" w:eastAsia="${escAttr(set.font)}" w:cs="${escAttr(set.font)}"/>`
  if (set.b) x += '<w:b/>'
  if (set.i) x += '<w:i/>'
  if (set.strike) x += '<w:strike/>'
  const color = officeHex(set.color)
  if (color) x += `<w:color w:val="${color}"/>`
  if (set.sz) x += `<w:sz w:val="${Math.round(set.sz * 2)}"/><w:szCs w:val="${Math.round(set.sz * 2)}"/>`
  const hl = set.hl ? HL_NAME[set.hl.toLowerCase()] : undefined
  if (hl) x += `<w:highlight w:val="${hl}"/>`
  if (set.u && set.u !== 'none') x += `<w:u w:val="${set.u}"/>`
  const fill = hl ? undefined : officeHex(set.hl)
  if (fill) x += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
  if (set.va) x += `<w:vertAlign w:val="${set.va === 'sup' ? 'superscript' : 'subscript'}"/>`
  return x ? `<w:rPr>${x}</w:rPr>` : ''
}

function runXml(r: ImportRun): string {
  if (r.math) return mathOmml(r.math)
  let body = ''
  for (const piece of r.text.split(/(\t|\n)/)) {
    if (!piece) continue
    if (piece === '\t') body += '<w:tab/>'
    else if (piece === '\n') body += '<w:br/>'
    else body += `<w:t xml:space="preserve">${escText(piece)}</w:t>`
  }
  return body ? `<w:r>${rPrXml(r.set)}${body}</w:r>` : ''
}

function headingStyles(): string {
  const sizes = [20, 16, 14, 12, 11, 11]
  let x = ''
  sizes.forEach((sz, k) => {
    const n = k + 1
    x +=
      `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
      `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${n <= 2 ? 360 : 240}" w:after="${n <= 2 ? 120 : 80}"/><w:outlineLvl w:val="${k}"/></w:pPr>` +
      `<w:rPr>${n <= 4 ? '<w:b/>' : ''}${n >= 5 ? '<w:i/>' : ''}<w:color w:val="${n <= 2 ? '1F3864' : '2F5496'}"/><w:sz w:val="${sz * 2}"/><w:szCs w:val="${sz * 2}"/></w:rPr></w:style>`
  })
  return x
}

function numberingXml(nums: { kind: 'bullet' | 'number'; start?: number }[]): string {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const BULLETS = ['•', '◦', '▪']
  const FORMATS = ['decimal', 'lowerLetter', 'lowerRoman']
  const lvls = (kind: 'bullet' | 'number') =>
    Array.from({ length: 9 }, (_, l) => {
      const fmt = kind === 'bullet' ? 'bullet' : FORMATS[l % 3]
      const text = kind === 'bullet' ? BULLETS[l % 3] : `%${l + 1}.`
      const font = kind === 'bullet' ? '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>' : ''
      return `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr>${font}</w:lvl>`
    }).join('')
  let x = `${XML}<w:numbering xmlns:w="${W}">`
  x += `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('bullet')}</w:abstractNum>`
  x += `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('number')}</w:abstractNum>`
  // one instance per list, numbered lists restart at 1
  nums.forEach(({ kind, start }, k) => {
    x += `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="${kind === 'bullet' ? 0 : 1}"/>`
    if (kind === 'number') x += `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="${start ?? 1}"/></w:lvlOverride>`
    x += '</w:num>'
  })
  return x + '</w:numbering>'
}

const EMU_PX = 9525

/** an inline picture scaled down to fit `maxW` × `maxH` px; `name`: what it is called in the document ("Diagram", "Picture") and its file */
function drawingXml(img: { w: number; h: number; alt?: string }, rid: string, id: number, maxW: number, maxH: number, name = 'Diagram', file = `diagram${id}.svg`): string {
  const scale = Math.min(1, maxW / img.w, maxH / img.h)
  const cx = Math.max(1, Math.round(img.w * scale * EMU_PX))
  const cy = Math.max(1, Math.round(img.h * scale * EMU_PX))
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
  const descr = img.alt ? ` descr="${escAttr(img.alt)}"` : ''
  return (
    `<w:r><w:drawing><wp:inline xmlns:wp="${WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${id}" name="${name} ${id}"${descr}/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}"><pic:nvPicPr><pic:cNvPr id="${id}" name="${escAttr(file)}"${descr}/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  )
}

/**
 * The paragraph styles of code blocks: "Source Code" (a code font, no proofing), and one based on it per language,
 * named after it. The colors of the code are not in the document: they are drawn from the language when shown.
 */
function codeStylesXml(ids: Map<string, string>): string {
  if (!ids.size) return ''
  const font = 'Courier New'
  let x =
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="SourceCode"><w:name w:val="${codeStyleName('')}"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/>` +
    `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${font}"/><w:noProof/></w:rPr></w:style>`
  for (const [lang, id] of ids) {
    if (lang) x += `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${escAttr(id)}"><w:name w:val="${escAttr(codeStyleName(lang))}"/><w:basedOn w:val="SourceCode"/><w:uiPriority w:val="99"/></w:style>`
  }
  return x
}

const PICTURE_TYPES: Record<string, string> = { svg: 'image/svg+xml', png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' }

/** twentieths of a point in a px */
const TW_PX = 15

/** The body of a document built from paragraphs, and the links, pictures, lists and code styles it refers to. */
class BodyWriter {
  readonly links: string[] = []
  /** pictures (diagrams as SVG text, pictures as bytes): their part names and data */
  readonly media: { name: string; data: string | Uint8Array }[] = []
  readonly nums: { kind: 'bullet' | 'number'; start?: number }[] = []
  /** code paragraph styles by language: their ids */
  readonly codeIds = new Map<string, string>()
  /** an equation was written (the document declares Office Math) */
  math = false

  /** `areaW` × `areaH`: the text area in px; `rels`: false for a body put in another document (no links, pictures or lists, which need its parts) */
  constructor(private areaW: number, private areaH: number, private rels = true) {}

  private codeId(lang: string) {
    let id = this.codeIds.get(lang)
    if (id === undefined) {
      // "SourceCode" is the style of code in no language, the others are based on it
      const base = 'SourceCode' + (lang ? lang.replace(/[^A-Za-z0-9]/g, '').replace(/^[a-z]/, (c) => c.toUpperCase()) || 'Lang' : '')
      const taken = new Set([...this.codeIds.values(), ...(lang ? ['SourceCode'] : [])])
      id = base
      for (let k = 2; taken.has(id); k++) id = base + k
      this.codeIds.set(lang, id)
    }
    return id
  }

  /** paragraphs and tables; `width`: the px they are laid out in (a table cell's) */
  blocks(paras: ImportPara[], width = this.areaW): string {
    let prevList: 'bullet' | 'number' | undefined
    let body = ''
    let table = false
    for (const p of paras) {
      if (p.table) {
        // (a table of no rows is none: Word refuses one; two tables in a row are kept apart, or Word makes them one)
        if (!p.table.rows.length) continue
        if (table) body += '<w:p><w:pPr><w:spacing w:after="0" w:line="120" w:lineRule="exact"/></w:pPr></w:p>'
        body += this.table(p.table, width)
        prevList = undefined
        table = true
        continue
      }
      table = false
      let pPr = ''
      const list = this.rels ? p.list : undefined
      if (p.code !== undefined) pPr += `<w:pStyle w:val="${this.codeId(p.code)}"/>`
      else if (p.heading && p.heading >= 1 && p.heading <= 6) pPr += `<w:pStyle w:val="Heading${p.heading}"/>`
      else if (list) pPr += '<w:pStyle w:val="ListParagraph"/>'
      if (list) {
        if (list !== prevList || p.start !== undefined) this.nums.push({ kind: list, ...(p.start !== undefined && list === 'number' ? { start: p.start } : {}) })
        pPr += `<w:numPr><w:ilvl w:val="${Math.max(0, Math.min(8, p.level ?? 0))}"/><w:numId w:val="${this.nums.length}"/></w:numPr>`
      }
      prevList = list
      if (p.rule) pPr += '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="BFBFBF"/></w:pBdr>'
      if (p.after !== undefined) pPr += `<w:spacing w:after="${Math.round(p.after * 20)}"/>`
      if (p.align === 'center') pPr += '<w:jc w:val="center"/>'
      let runs = ''
      if (p.image && this.rels) {
        this.media.push({ name: `diagram${this.media.length + 1}.svg`, data: p.image.svg })
        runs += drawingXml(p.image, `rIdM${this.media.length}`, this.media.length, width, this.areaH)
      }
      for (let i = 0; i < p.runs.length; ) {
        const href = this.rels ? p.runs[i].href : undefined
        if (!href) {
          runs += this.run(p.runs[i++], width)
          continue
        }
        let inner = ''
        while (i < p.runs.length && p.runs[i].href === href) inner += this.run(p.runs[i++], width)
        if (!safeHref(href)) runs += inner
        else {
          this.links.push(href)
          runs += `<w:hyperlink r:id="rIdL${this.links.length}" w:history="1">${inner}</w:hyperlink>`
        }
      }
      body += `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`
    }
    return body
  }

  private run(r: ImportRun, width: number): string {
    if (r.math) {
      // (a body for another document has no Office Math namespace: its TeX as text)
      if (!this.rels) return runXml({ text: r.math.delim + r.math.tex + r.math.delim, set: r.set })
      this.math = true
    }
    const pic = r.picture
    if (!pic) return runXml(r)
    if (!this.rels || !PICTURE_TYPES[pic.ext] || !(pic.w > 0) || !(pic.h > 0)) return ''
    const n = this.media.length + 1
    const name = `image${n}.${pic.ext}`
    this.media.push({ name, data: pic.data })
    return drawingXml(pic, `rIdM${n}`, n, width, this.areaH, 'Picture', name)
  }

  /** a table filling `width` px: its cells laid out on a grid (spans merge grid cells) */
  private table(t: ImportTable, width: number): string {
    // the grid: where each cell starts, past the cells of rows above that span down into the row
    const below: number[] = []
    // (which cell each grid column is under, while one spans down into it)
    const owner: (ImportCell | undefined)[] = []
    const placed = t.rows.map((row) => {
      const out: { cell: ImportCell | null; col: number; span: number }[] = []
      let col = 0
      const skipMerged = () => {
        while ((below[col] ?? 0) > 0) {
          // one continuation as wide as the cell it continues: Word merges down only cells of the same span
          let span = 1
          while ((below[col + span] ?? 0) > 0 && owner[col + span] === owner[col]) span++
          out.push({ cell: null, col, span })
          for (let k = 0; k < span; k++) below[col + k]--
          col += span
        }
      }
      for (const cell of row) {
        skipMerged()
        const span = Math.max(1, Math.min(64, cell.colSpan ?? 1))
        out.push({ cell, col, span })
        for (let k = 0; k < span; k++) {
          below[col + k] = Math.max(0, Math.min(1000, cell.rowSpan ?? 1) - 1)
          owner[col + k] = cell
        }
        col += span
      }
      skipMerged()
      return out
    })
    const cols = Math.max(1, ...placed.map((r) => r.reduce((n, c) => Math.max(n, c.col + c.span), 0)))
    const total = Math.round(width * TW_PX)
    const shares = t.widths?.length === cols ? t.widths : Array.from({ length: cols }, () => 1 / cols)
    const grid = shares.map((f) => Math.max(1, Math.round(f * total)))
    const line = t.borders ? 'w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"' : 'w:val="nil"'
    const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} ${line}/>`).join('')
    let x = `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblLook w:val="0000"/></w:tblPr>`
    x += `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    placed.forEach((row, r) => {
      x += '<w:tr>'
      let end = 0
      for (const { cell, col, span } of row) {
        const w = grid.slice(col, col + span).reduce((a, b) => a + b, 0)
        let tcPr = `<w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}`
        // a cell of a row above, spanning down: its continuation
        if (!cell) x += `<w:tc><w:tcPr>${tcPr}<w:vMerge/></w:tcPr><w:p/></w:tc>`
        else {
          if ((cell.rowSpan ?? 1) > 1 && r + 1 < placed.length) tcPr += '<w:vMerge w:val="restart"/>'
          const fill = officeHex(cell.fill)
          if (fill) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
          const inner = this.blocks(cell.paras, Math.max(16, w / TW_PX - 14))
          // a cell ends with a paragraph
          x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner.endsWith('</w:p>') ? inner : inner + '<w:p/>'}</w:tc>`
        }
        end = col + span
      }
      // a short row: empty cells to the grid's end
      for (let col = end; col < cols; col++) x += `<w:tc><w:tcPr><w:tcW w:w="${grid[col]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`
      x += '</w:tr>'
    })
    return x + '</w:tbl>'
  }
}

/**
 * The body XML of paragraphs put into another document (the RTF body of a mail message): formatting, tables and
 * rules; no links, pictures or lists, which need parts of the document they are in.
 */
export function parasXml(paras: ImportPara[], opts: DocxOptions = {}): string {
  return new BodyWriter(opts.landscape ? 864 : 624, opts.landscape ? 600 : 840, false).blocks(paras)
}

/** Builds a document (Letter, 1" margins, Calibri 11) from paragraphs of formatted runs, tables and pictures. */
export function parasToDocx(paras: ImportPara[], opts: DocxOptions = {}): Promise<Blob> {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  // the text area in px: 6.5" × 9" (portrait), 9" × 6.5" (landscape)
  const out = new BodyWriter(opts.landscape ? 864 : 624, opts.landscape ? 600 : 840)
  const body = out.blocks(paras) || '<w:p/>'
  const { links, media, nums, codeIds } = out
  // equations (TeX math): Office Math, with the TeX in attributes Word is told it may ignore
  // (wherever one is: a table cell too)
  const math = out.math ? ` xmlns:m="${M_NS}" xmlns:mc="${MC_NS}" xmlns:oe="${OE_NS}" mc:Ignorable="oe"` : ''
  const sect = `<w:sectPr>${opts.landscape ? '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>' : '<w:pgSz w:w="12240" w:h="15840"/>'}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const styles =
    `${XML}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>` +
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    headingStyles() +
    '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="40"/><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>' +
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
    codeStylesXml(codeIds) +
    '</w:styles>'
  const rels =
    `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` +
    links.map((u, k) => `<Relationship Id="rIdL${k + 1}" Type="${REL}/hyperlink" Target="${escAttr(u)}" TargetMode="External"/>`).join('') +
    media.map((m, k) => `<Relationship Id="rIdM${k + 1}" Type="${REL}/image" Target="media/${m.name}"/>`).join('') +
    '</Relationships>'
  const pack = new OoxmlPack('word/document.xml', DOCX_MIME)
  pack.add('word/document.xml', `${XML}<w:document xmlns:w="${W}" xmlns:r="${REL}"${math}><w:body>${body}${sect}</w:body></w:document>`)
  pack.add('word/_rels/document.xml.rels', rels)
  pack.add('word/styles.xml', styles, `${WML_CT}.styles+xml`)
  pack.add('word/numbering.xml', numberingXml(nums), `${WML_CT}.numbering+xml`)
  for (const m of media) pack.addMedia(`word/media/${m.name}`, m.data)
  return pack.pack()
}

// ---------------------------------------------------------------- blank presentation

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

/** placeholder shape; `xfrm` [x, y, w, h] in EMU (omitted: inherited), `body` extra txBody content */
function ph(id: number, name: string, type: string | null, idx: number | null, xfrm?: number[], body = '<a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>'): string {
  const attrs = (type ? ` type="${type}"` : '') + (idx !== null ? ` idx="${idx}"` : '')
  const sp = xfrm ? `<p:spPr><a:xfrm><a:off x="${xfrm[0]}" y="${xfrm[1]}"/><a:ext cx="${xfrm[2]}" cy="${xfrm[3]}"/></a:xfrm></p:spPr>` : '<p:spPr/>'
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${attrs}/></p:nvPr></p:nvSpPr>${sp}<p:txBody>${body}</p:txBody></p:sp>`
}

/** the Office theme of new presentations (also used by converted Keynote files) */
export const THEME =
  `${XML}<a:theme xmlns:a="${NS_A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office">` +
  '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
  '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
  '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office">' +
  '<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="60000"/></a:schemeClr></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:fillStyleLst>' +
  '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
  '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"><a:shade val="90000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'

const lvl = (n: number, sz: number, bullet: boolean) =>
  `<a:lvl${n}pPr marL="${bullet ? 228600 + (n - 1) * 457200 : 0}" indent="${bullet ? -228600 : 0}" algn="l">` +
  (bullet ? '<a:buFont typeface="Arial"/><a:buChar char="•"/>' : '<a:buNone/>') +
  `<a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${n}pPr>`

/** One empty title slide, 16:9, Office theme; layouts: title, title and content, blank. */
export function blankPptx(): Promise<Blob> {
  const W = 12192000
  const H = 6858000
  const pack = new OoxmlPack('ppt/presentation.xml', `${PML_CT}.presentation`)
  const master = new Part('ppt/slideMasters/slideMaster1.xml')
  const layoutIds = [1, 2, 3].map((n) => `<p:sldLayoutId id="${2147483648 + n}" r:id="${master.rel('slideLayout', `../slideLayouts/slideLayout${n}.xml`)}"/>`).join('')
  master.rel('theme', '../theme/theme1.xml')
  pack.addPart(
    master,
    pmlMasterXml({
      bg: '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>',
      shapes:
        ph(2, 'Title Placeholder 1', 'title', null, [838200, 365125, 10515600, 1325563], '<a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>') +
        ph(3, 'Text Placeholder 2', 'body', 1, [838200, 1825625, 10515600, 4351338]),
      layoutIds,
      txStyles:
        '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>' +
        `<p:bodyStyle>${lvl(1, 2800, true)}${lvl(2, 2400, true)}${lvl(3, 2000, true)}${lvl(4, 1800, true)}${lvl(5, 1800, true)}</p:bodyStyle>` +
        `<p:otherStyle>${lvl(1, 1800, false)}</p:otherStyle></p:txStyles>`,
    }),
    `${PML_CT}.slideMaster+xml`,
    true,
  )
  const center = (sz: number, anchor: string) => `<a:bodyPr anchor="${anchor}"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:buNone/><a:defRPr sz="${sz}"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p>`
  const layouts: [string, string, string][] = [
    ['title', 'Title Slide', ph(2, 'Title 1', 'ctrTitle', null, [1524000, 1122363, 9144000, 2387600], center(6000, 'b')) + ph(3, 'Subtitle 2', 'subTitle', 1, [1524000, 3602038, 9144000, 1655762], center(2400, 't'))],
    ['obj', 'Title and Content', ph(2, 'Title 1', 'title', null) + ph(3, 'Content Placeholder 2', null, 1)],
    ['blank', 'Blank', ''],
  ]
  layouts.forEach(([type, name, shapes], i) => {
    const lp = new Part(`ppt/slideLayouts/slideLayout${i + 1}.xml`)
    lp.rel('slideMaster', '../slideMasters/slideMaster1.xml')
    pack.addPart(lp, pmlLayoutXml(shapes, { type, name }), `${PML_CT}.slideLayout+xml`, true)
  })
  const slide = new Part('ppt/slides/slide1.xml')
  slide.rel('slideLayout', '../slideLayouts/slideLayout1.xml')
  pack.addPart(slide, pmlSlideXml(ph(2, 'Title 1', 'ctrTitle', null) + ph(3, 'Subtitle 2', 'subTitle', 1)), `${PML_CT}.slide+xml`, true)
  pack.add('ppt/theme/theme1.xml', THEME, THEME_CT)
  const pres = new Part('ppt/presentation.xml')
  const mRid = pres.rel('slideMaster', 'slideMasters/slideMaster1.xml')
  const sRid = pres.rel('slide', 'slides/slide1.xml')
  pres.rel('theme', 'theme/theme1.xml')
  pack.addMain(pres, pmlPresentationXml({ masterIds: `<p:sldMasterId id="2147483648" r:id="${mRid}"/>`, sldIds: `<p:sldId id="256" r:id="${sRid}"/>`, cx: W, cy: H }))
  return pack.pack()
}
