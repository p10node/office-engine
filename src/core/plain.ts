/**
 * Plain formats opened as Office files: CSV / TSV become a workbook, text / Markdown / HTML a document, an SVG file
 * and Mermaid / PlantUML / Graphviz diagrams a document with the picture (Markdown code blocks in those languages
 * are drawn too), a source file (code) a document of its code, shown as code. A gzip-compressed plain file (.svgz,
 * .csv.gz) is unpacked first.
 * Used by the engine (a source that is not an Office package) and by File → Open.
 */
import { cleanAddress, cleanAlt, awayWords, webAddress } from './docx/away'
import { detectSeparator, parasToDocx, parseCsv, rowsToXlsx, sepDirective, sheetsToXlsx, textToParas, type ImportPara, type ImportRun } from './convert'
import type { DateColumns } from './date-columns'
import { diagramAlt, DIAGRAM_EXT, DIAGRAM_NAME, FENCE_LANG, renderDiagrams, sniffDiagram, type DiagramLang } from './diagram'
import type { RunSet } from './docx/types'
import { fileParas, htmlToSheets, parseHtml, styleOf, type Ctx, type LElement, type LNode, type LText, type PastedPara, type Read } from './html'
import { gunzip, isGzip } from './gzip'
import { BlobSource, type ByteSource } from './source'
import { isSvg, svgImage } from './svgfile'
import { dict } from './dict'
import { extOf, fileBase, unpackedName } from './names'
import { readText } from './textfile'
import { utf8Stats } from './encoding'
import { describeBinary, isMhtml, isZip, pageInstead, unreadText } from './filetype'
import { CODE_EXT, CODE_MIME, languageOfName, MORE_CODE_EXT } from './syntax'
import { dataPicture, importParas } from './htmlimport'
import { endOfText, heldText } from './markdown/control'
import { ruledFront } from './markdown/blocks'
import { titlesOf } from './markdown/titles'
import { filledParas } from './markdown/htmlcells'
import { BOLD, CODE, HIGHLIGHT, ITALIC, SMALL, STRIKE, SUB, SUP, UNDER, unitsOfSource, type Run, type SourceUnit, type SourceUnits } from './markdown/held'

export type PlainFormat = 'csv' | 'tsv' | 'text' | 'markdown' | 'html' | 'svg' | DiagramLang | 'code'

export const PLAIN_EXT: Record<string, PlainFormat> = dict({
  ...Object.fromEntries(Object.keys(CODE_EXT).map((e) => [e, 'code' as const])),
  csv: 'csv',
  tsv: 'tsv',
  tab: 'tsv',
  txt: 'text',
  text: 'text',
  log: 'text',
  md: 'markdown',
  markdown: 'markdown',
  html: 'html',
  htm: 'html',
  xhtml: 'html',
  svg: 'svg',
  svgz: 'svg',
  ...DIAGRAM_EXT,
})

/**
 * Names of the old Word / Excel files that are often something else: a web page or a table saved as .doc / .xls (accounting
 * software, "Save as Web Page"), plain text exported as .rtf. Their bytes decide; the other package names are always read as packages, so an error
 * page served for a missing .docx still fails.
 */
const SNIFFED_EXT = new Set(['doc', 'rtf', 'xls', 'xlt'])

const EXCEL_MIME = new Set([
  'application/vnd.ms-excel',
  'application/msexcel',
  'application/x-msexcel',
  'application/x-ms-excel',
  'application/x-excel',
  'application/xls',
  'application/x-xls',
])

const isExcelMime = (type?: string) => EXCEL_MIME.has((type ?? '').split(';')[0].trim().toLowerCase())

/** True when an HTML file is meant to open as an Excel workbook (web "Export to Excel" as .xls/.xlt or Excel MIME). */
export function isExcelHtml(name?: string, type?: string): boolean {
  const ext = extOf(name)
  if (ext === 'xls' || ext === 'xlt') return true
  return !PLAIN_EXT[ext] && !PACKAGE_EXT.has(ext) && isExcelMime(type)
}

/** packages (Office, iWork, OpenDocument, Visio), the legacy binary formats and RTF: never read as text */
const PACKAGE_EXT = new Set([
  'docx', 'dotx', 'docm', 'dotm', 'xlsx', 'xltx', 'xlsm', 'xltm', 'pptx', 'potx', 'pptm', 'potm', 'ppsx', 'ppsm',
  // (.dot is also Graphviz: a Word 97 template is told apart by its bytes)
  'pages', 'key', 'numbers', 'doc', 'xls', 'xlt', 'ppt', 'pot', 'pps', 'rtf',
  'odt', 'ott', 'fodt', 'ods', 'ots', 'fods', 'odp', 'otp', 'fodp',
  'vsdx', 'vsdm', 'vstx', 'vstm', 'vssx', 'vssm',
])

const MIME: Record<string, PlainFormat> = dict({
  ...Object.fromEntries(Object.keys(CODE_MIME).map((m) => [m, 'code' as const])),
  'text/csv': 'csv',
  'application/csv': 'csv',
  'text/comma-separated-values': 'csv',
  'text/tab-separated-values': 'tsv',
  'text/plain': 'text',
  'text/markdown': 'markdown',
  'text/x-markdown': 'markdown',
  'text/html': 'html',
  'application/xhtml+xml': 'html',
  'image/svg+xml': 'svg',
  'text/vnd.graphviz': 'graphviz',
  'text/x-mermaid': 'mermaid',
  'text/vnd.mermaid': 'mermaid',
  'text/x-plantuml': 'plantuml',
})

/** plain formats saved back as themselves: Markdown and HTML built again from the document when it was edited, SVG and source files from their text */
export const SAVES_SOURCE = new Set<PlainFormat>(['markdown', 'html', 'svg', 'code'])

/** formats whose text is kept to be shown: next to the document (and edited there), or (code) as the view itself */
export const HAS_SOURCE = new Set<PlainFormat>(['markdown', 'html', 'svg', 'mermaid', 'plantuml', 'graphviz', 'code'])

/** a file name extension and MIME type for each plain format (sources saved from the editor) */
export const PLAIN_FILE: Record<PlainFormat, { ext: string; mime: string }> = {
  csv: { ext: 'csv', mime: 'text/csv' },
  tsv: { ext: 'tsv', mime: 'text/tab-separated-values' },
  text: { ext: 'txt', mime: 'text/plain' },
  markdown: { ext: 'md', mime: 'text/markdown' },
  html: { ext: 'html', mime: 'text/html' },
  svg: { ext: 'svg', mime: 'image/svg+xml' },
  mermaid: { ext: 'mmd', mime: 'text/plain' },
  plantuml: { ext: 'puml', mime: 'text/plain' },
  graphviz: { ext: 'dot', mime: 'text/vnd.graphviz' },
  // (a source file keeps its own name)
  code: { ext: 'txt', mime: 'text/plain' },
}

/** extensions of a format besides those a file is opened by (told by its type): a file named so keeps its own */
const ALSO_EXT: Record<string, PlainFormat> = dict({ mdown: 'markdown', mkd: 'markdown', mkdn: 'markdown', mdwn: 'markdown', xht: 'html', shtml: 'html' })

/**
 * The name of a file of `format` called `name`, as base and extension: the one place that says what such a file is
 * called when saved. Its own extension where it is one of the format (`.markdown`, `.htm`, `.svgz`, `.md.gz`), else
 * the usual one in place of what it has.
 */
export function fileNameAs(name: string, format: PlainFormat): { base: string; ext: string } {
  const inner = unpackedName(name) ?? name
  const own = extOf(inner)
  if (PLAIN_EXT[own] === format || ALSO_EXT[own] === format) {
    const base = inner.slice(0, -own.length - 1)
    return { base, ext: name.slice(base.length) }
  }
  return { base: name.replace(/\.[^.]+$/, ''), ext: `.${PLAIN_FILE[format].ext}` }
}

/** what a plain format opens as */
export const PLAIN_KIND: Record<PlainFormat, 'xlsx' | 'docx'> = {
  csv: 'xlsx',
  tsv: 'xlsx',
  text: 'docx',
  markdown: 'docx',
  html: 'docx',
  svg: 'docx',
  mermaid: 'docx',
  plantuml: 'docx',
  graphviz: 'docx',
  code: 'docx',
}

export { extOf, unpackedName }

/** A gzip-compressed source (.svgz, .csv.gz) unpacked whole into memory; any other source as it is. Past `limit` unpacked bytes it fails. */
export async function ungzipped(source: ByteSource, limit = Infinity): Promise<ByteSource> {
  if (!isGzip(await source.read(0, 2))) return source
  return new BlobSource(await gunzip(await source.read(0, source.size), limit, source.type), source.name)
}

/** false for a name that says Office / iWork package: no need to look at its bytes */
export const mayBePlain = (name?: string) => !PACKAGE_EXT.has(extOf(name))

/**
 * No control characters a text file would not have (UTF-16 has a byte order mark). `named`: its name or type says it is
 * text, so some are allowed: the separators in a scanned barcode, the Ctrl+Z an old DOS program ends a file with. A NUL,
 * or many of them, still say it is something else.
 */
function isText(b: Uint8Array, named = false): boolean {
  if ((b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff)) return true
  if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) return false // %PDF
  // (DOS programs fill up the last block of a file with it)
  let end = b.length
  while (named && end && b[end - 1] === 0x1a) end--
  let odd = 0
  for (let i = 0; i < end; i++) {
    const x = b[i]
    if (!(x < 9 || (x > 13 && x < 32 && x !== 27) || x === 0x7f)) continue
    if (!named || !x) return false
    odd++
  }
  // (one in five: a barcode of short fields. Compressed or encrypted bytes have one in ten, but are no UTF-8 either)
  return odd < 3 || odd * (utf8Stats(b).bad > 3 ? 20 : 5) <= end
}

/** the text of a file, in the encoding `readText` reads it in */
export const decodeText = (b: Uint8Array, type?: string, encoding?: string, onWarning?: (text: string) => void): string => readText(b, type, encoding, onWarning).text

export { isMhtml }

/** extensions that do not tell what a text is, and those of web pages that are not in PLAIN_EXT: the content decides */
const UNTOLD_EXT = new Set(['dat', 'data', 'prn', 'tmp', 'shtml', 'xht', 'mht', 'mhtml'])

/** the names browsers and Word give a web page saved as one file */
const MHTML_EXT = new Set(['mht', 'mhtml'])

/** a name with an extension that says its text is something else than a page or a table (not `Report 12.2026`, `v1.2`) */
const saysOther = (name?: string) => /\.[a-z][\w+-]{0,15}$/i.test(name ?? '') && !UNTOLD_EXT.has(extOf(name))

/**
 * A file with neither a known extension nor a MIME type: MHTML, SVG, HTML, delimited rows, or text. `other`: its extension
 * says it is no page and no table, so it is code (`x = f(a, b)` on each line is not two columns).
 */
function sniff(text: string, whole: boolean, other = false): PlainFormat {
  // trimStart also drops a byte order mark
  const t = text.trimStart()
  const diagram = sniffDiagram(t)
  if (diagram) return diagram
  if (isSvg(t)) return 'svg'
  if (other) return 'code'
  if (isMhtml(t)) return 'html'
  const lead = t.replace(/^(?:<!--[\s\S]*?-->\s*)+/, '')
  if (
    /^<(!doctype\s+html|html|head|body|table|meta|style|link)[\s>]/i.test(lead) ||
    (lead[0] === '<' && /<\/(p|div|h[1-6]|table|tr|td|th|ul|ol|li|span|a|b|i|em|strong)>/i.test(t))
  ) {
    return 'html'
  }
  const directive = sepDirective(t)
  if (directive) return directive.sep === '\t' ? 'tsv' : 'csv'
  const lines = t.split(/\r\n|\r|\n/)
  // the head ends mid-line
  if (!whole) lines.pop()
  const rows = lines.filter((l) => l.trim()).slice(0, 20)
  if (rows.length >= 2) {
    const sep = detectSeparator(rows.join('\n'))
    const cols = (l: string) => parseCsv(l, sep)[0]?.length ?? 0
    const n = cols(rows[0])
    // (`--|--` under the first line is a table of Markdown)
    if (n >= 2 && rows.every((l) => cols(l) === n) && !(sep === '|' && /^[\s:|-]+$/.test(rows[1]))) return sep === '\t' ? 'tsv' : 'csv'
  }
  return 'text'
}

/**
 * The plain format of a file from its name, MIME type and first bytes (`whole`: they are the whole file), or null
 * for an Office / iWork package or a binary file. `language` (a host's hint): a text file is source code in it.
 */
export function plainFormat(name: string | undefined, type: string | undefined, head: Uint8Array, whole: boolean, language?: string): PlainFormat | null {
  // ZIP (a package, whatever its name says); OLE: legacy binary Office or encrypted, the ZIP reader says so
  if (isZip(head) || (head[0] === 0xd0 && head[1] === 0xcf)) return null
  const ext = extOf(name)
  if (PACKAGE_EXT.has(ext)) {
    // .doc / .xls that is HTML, CSV, TSV, MHTML or plain text: read as what it is; XML 2003 and the like say what they are
    if (!SNIFFED_EXT.has(ext) || !head.length || isGzip(head) || !isText(head)) return null
    const text = decodeText(head, type)
    // (RTF under one of these names is converted, not read as text)
    if (/^\s*\{\\(u?rtf|pwd)/.test(text)) return null
    const unread = unreadText(text)
    if (unread) throw new Error(unread)
    return sniff(text, whole)
  }
  // a gzip-compressed plain file (.svgz, .csv.gz): the name inside says the format, also once the server has unpacked it
  const inner = unpackedName(name)
  const byExt = language ? 'code' : PLAIN_EXT[ext] ?? (inner ? PLAIN_EXT[extOf(inner)] : undefined)
  const code = !!(MORE_CODE_EXT[inner ? extOf(inner) : ext] ?? languageOfName(inner ?? name))
  if (isGzip(head)) {
    if (byExt) return byExt
    if (code && inner) return 'code'
    throw new Error(`${name ? `“${name}”` : 'The file'} is a gzip file: only gzip-compressed CSV / text / Markdown / HTML / SVG and diagram files open (.svgz, .csv.gz…)`)
  }
  // (an SVG picture under the name of another one is shown, as a browser shows it)
  const page = language || isSvg(new TextDecoder().decode(head)) ? null : pageInstead(ext, head)
  if (page) throw new Error(page)
  const mime = MIME[(type ?? '').split(';')[0].trim().toLowerCase()]
  if (!isText(head, !!byExt || code || !!mime)) {
    if (byExt) {
      const what = describeBinary(head)
      throw new Error(`“${name}” is ${what ? `${what}, not a text file` : 'not a text file'}`)
    }
    return null
  }
  if (byExt) return byExt
  // (also where a server that does not know the name calls it plain text)
  if (MHTML_EXT.has(ext) && isMhtml(new TextDecoder('windows-1252').decode(head))) return 'html'
  if (code && (!mime || mime === 'text') && !isExcelMime(type)) return 'code'
  if (!head.length) return null
  // a diagram or an SVG served as plain text
  if (mime === 'text') {
    const text = new TextDecoder().decode(head)
    return sniffDiagram(text) ?? (isSvg(text) ? 'svg' : saysOther(inner ?? name) ? 'code' : mime)
  }
  if (!mime && isExcelMime(type)) {
    const text = decodeText(head, type)
    const unread = unreadText(text)
    if (unread) throw new Error(unread)
    return sniff(text, whole)
  }
  return mime ?? sniff(new TextDecoder().decode(head), whole, saysOther(inner ?? name))
}

/** a diagram's pictures, or (when it cannot be drawn) why, and its source; `undrawn` is told why */
function diagramParas(lang: DiagramLang, src: string, undrawn?: (why: string) => void): ImportPara[] {
  try {
    return renderDiagrams(lang, src).map((img) => ({ runs: [], align: 'center', image: { ...img, alt: diagramAlt(lang, img) } }))
  } catch (e) {
    const why = `${DIAGRAM_NAME[lang]} diagram not drawn: ${(e as Error).message || 'unknown error'}`
    undrawn?.(why)
    return [
      { runs: [{ text: why, set: { i: true, color: '#9c2a2a' } }] },
      { runs: [{ text: src.trimEnd(), set: { font: 'Courier New', sz: 10 } }] },
    ]
  }
}

/** the runs of a unit of a Markdown file as the document's */
function importRuns(runs: Run[], pictures: SourceUnit['pictures'], head: boolean, notes: ImportPara[][]): ImportRun[] {
  return runs.map((r): ImportRun => {
    const set = {
      ...(r.m & BOLD || head ? { b: true } : {}),
      ...(r.m & ITALIC ? { i: true } : {}),
      ...(r.m & STRIKE ? { strike: true } : {}),
      ...(r.m & CODE ? { font: 'Courier New' } : {}),
      ...(r.m & SUP ? { va: 'sup' as const } : r.m & SUB ? { va: 'sub' as const } : {}),
      ...(r.m & UNDER ? { u: 'single' as const } : {}),
      ...(r.m & HIGHLIGHT ? { hl: '#ffff00' } : {}),
      ...(r.m & SMALL ? { sz: 9 } : {}),
    }
    const link = { ...(r.href ? { href: r.href } : {}), ...(r.mk ? { mk: r.mk } : {}) }
    if (r.href) Object.assign(set, { u: 'single', color: '#0563c1' })
    if (r.note && notes[r.note - 1]) return { text: '', set, note: { id: r.note, paras: notes[r.note - 1] } }
    if (r.math) return { text: '', math: r.math, ...link }
    if (r.pic !== undefined) {
      const found = pictures?.find((p) => p.pic === r.pic)
      // (two of one address may have two alt texts: the run has its own)
      // (px as the file says them, as points here)
      const picture = found && dataPicture(found.src, (found.width ?? 0) * 0.75, (found.height ?? 0) * 0.75, r.alt)
      if (picture) return { text: '', picture, ...link }
      // (not in the document: its words, which the editor shows as a box)
      if (found) {
        const [at, alt] = [cleanAddress(found.src), cleanAlt(r.alt ?? '')]
        const away = { at, ...(alt ? { alt } : {}), ...(r.href ? { linked: true } : {}) }
        const to = r.href ?? webAddress(at)
        return { text: awayWords({ alt, away: at }), away, set: { ...set, ...(to ? { u: 'single', color: '#0563c1' } : {}) }, ...link, ...(to ? { href: to } : {}) }
      }
    }
    return { text: r.t, set, ...link }
  })
}

/** the paragraphs of the document a Markdown file opens as, one for each unit of it */
function markdownDocument({ units, notes }: SourceUnits): ImportPara[] {
  return unitParas(units, notes.map((n) => unitParas(n.units, [])))
}

/** a paragraph of a block of HTML, or the cells of a table of one, aligned as what is around it in the file says */
function aligned(p: ImportPara, al: NonNullable<SourceUnit['al']>): ImportPara {
  if (p.table) return { ...p, table: { ...p.table, rows: p.table.rows.map((r) => r.map((c) => ({ ...c, paras: c.paras.map((q) => aligned(q, al)) }))) } }
  // (code stands at the left wherever it is)
  return p.align || p.rule || p.code !== undefined ? p : { ...p, align: al }
}

/** paragraphs of Markdown in a cell that is aligned to the left, in a block that is not: they say it, or they would be as the block is */
function toTheLeft(p: ImportPara): ImportPara {
  if (p.table) return { ...p, table: { ...p.table, rows: p.table.rows.map((r) => r.map((c) => ({ ...c, paras: c.paras.map(toTheLeft) }))) } }
  return p.align || p.rule ? p : { ...p, align: 'left' }
}

/** `notes`: the text of each footnote, by its number */
export function unitParas(units: SourceUnit[], notes: ImportPara[][]): ImportPara[] {
  const begun = new Set<object>()
  return units.flatMap((u, at): ImportPara | ImportPara[] => {
    // (the block behind it is a paragraph with its marker)
    if (u.leads !== undefined) return []
    if (u.k === 'html') {
      // (in a quote or an item all of it stands in as far as they do)
      const place = { ...(u.q ? { quote: u.q } : {}), ...(u.depth ? { indent: u.depth } : {}) }
      // (GitHub draws lines between the cells of every table)
      const { paras: own, filled } = u.html!
      const paras = (filled && (u.al || notes.length) ? filledParas(filled, (s) => unitParas(s.read.units, notes).map((p) => (s.al === 'left' && u.al ? toTheLeft(p) : p))) : own).map((p) => (u.al ? aligned(p, u.al) : p)).map((p) => (p.table ? { ...p, table: { ...p.table, borders: true } } : p))
      // (an indent of its own comes on top: replaced, the save would take it out of the file)
      return u.q || u.depth ? paras.map((p) => (p.table || p.list ? p : { ...p, ...place, ...(p.quote ? { quote: u.q + p.quote } : {}), ...(u.depth ? { indent: (p.indent ?? 0) + u.depth } : {}) })) : paras
    }
    if (u.k === 'table') {
      const rows = u.rows.map((r, y) => r.map((runs, x) => ({ paras: [{ runs: importRuns(runs, u.pictures, !y, notes), ...(u.align[x] || u.al ? { align: (u.align[x] || u.al) as 'left' } : {}) }] })))
      return { runs: [], table: { borders: true, rows } }
    }
    const place = { ...(u.q ? { quote: u.q } : {}), ...(u.depth && !(u.k === 'text' && u.list) ? { indent: u.depth } : {}) }
    if (u.k === 'rule') return { runs: [], rule: true, ...place }
    const item = units[at - 1]?.leads !== undefined ? units[at - 1] : u
    const first = item.listId && !begun.has(item.listId)
    if (item.listId) begun.add(item.listId)
    const marker = item.k === 'text' && item.list ? { list: item.list === 2 ? ('number' as const) : ('bullet' as const), level: item.depth - 1, listId: item.listId, ...(first && item.list === 2 && item.start !== 1 ? { start: item.start } : {}), ...(item.leads ? { quoteIn: item.leads } : {}) } : {}
    if (u.k === 'code') return { runs: u.text ? [{ text: u.text }] : [], code: u.lang, ...marker, ...place }
    if (u.image) return { runs: [], align: 'center', image: { ...u.image, alt: u.runs[0].alt }, ...place }
    return {
      runs: importRuns(u.runs, u.pictures, false, notes),
      ...(u.h ? { heading: u.h } : {}),
      ...marker,
      ...(u.al ? { align: u.al } : {}),
      ...place,
    }
  })
}

/** what is said of a Markdown file beside its document: the titles of its links and pictures (see markdown/titles), that an item of a list has a heading for its text, that text between two rules at the start shows, and that a table of HTML in it goes on over blank lines (see `OpenResult.itemHeads`, `OpenResult.firstRule`, `OpenResult.readCells`) */
export interface MarkdownSays {
  titles?: Record<string, string>
  itemHeads?: true
  firstRule?: true
  readCells?: true
}

/** Markdown: the document of the blocks the Markdown reader finds; the source of a diagram (```mermaid, ```plantuml, ```dot) as its drawing */
export function markdownParas(md: string, says?: (of: MarkdownSays) => void): ImportPara[] {
  const read = unitsOfSource(heldText(md).text)
  const titles = says && titlesOf(read.marked)
  const any = (is: (u: SourceUnit) => boolean) => [read.units, ...read.notes.map((n) => n.units)].some((units) => units.some(is))
  says?.({
    ...(titles ? { titles } : {}),
    ...(any((u) => u.k === 'text' && !!u.h && !!u.list) ? { itemHeads: true } : {}),
    ...(!read.source.front && ruledFront(read.source.lines) ? { firstRule: true } : {}),
    ...(any((u) => !!u.html?.apart) ? { readCells: true } : {}),
  })
  return markdownDocument(read)
}

const DIAGRAM_CLASS = /\b(mermaid|plantuml|graphviz)\b/gi
const LANGUAGE_CLASS = /\blang(?:uage)?-(?=[\w-])/gi

/** the last `word` in the element's class, with what follows it there */
function classWord(el: LElement, word: RegExp): { match: RegExpMatchArray; rest: string } | null {
  const value = el.getAttribute('class') ?? ''
  const match = [...value.matchAll(word)].at(-1)
  return match ? { match, rest: value.slice(match.index! + match[0].length) } : null
}

/** the text of a diagram's source: its tags are not of it, and `<br>` ends a line */
const diagramSource = (n: LNode): string => (n.nodeType === 3 ? (n as LText).textContent : (n as LElement).tagName === 'BR' ? '\n' : (n as LElement).childNodes.map(diagramSource).join(''))

/** a diagram block of a web page: <pre class="mermaid">, <div class="mermaid">, <pre><code class="language-plantuml"> */
function diagramBlock(el: LElement): PastedPara[] | null {
  if ((el.tagName !== 'PRE' && el.tagName !== 'DIV') || el.to === el.innerEnd) return null
  let lang = classWord(el, DIAGRAM_CLASS)?.match[1]
  if (!lang && el.tagName === 'PRE') {
    const [code, ...others] = el.childNodes.filter((k) => k.nodeType !== 3 || !!(k as LText).textContent.trim())
    if (others.length || code?.nodeType !== 1 || (code as LElement).tagName !== 'CODE') return null
    const found = classWord(code as LElement, LANGUAGE_CLASS)
    lang = found ? /^[\w-]+/.exec(found.rest)![0] : undefined
  }
  const known = lang ? FENCE_LANG[lang.toLowerCase()] : undefined
  return known ? diagramParas(known, diagramSource(el)).map((atom) => ({ runs: [], atom, el })) : null
}

/** of a block of HTML of a Markdown file, an `<hr>` too: a rule, one thing that is kept or deleted as a whole */
const markdownBlock = (el: LElement): PastedPara[] | null => (el.tagName === 'HR' ? [{ runs: [], atom: { runs: [], rule: true }, el }] : diagramBlock(el))

/** a web page read: its paragraphs, its diagram blocks as drawings; `from`: told where each run is read from; `away`: a block of HTML of a Markdown file */
export function readPage(html: string, from?: Read['from'], away?: boolean): { root: LElement; paras: PastedPara[] } {
  const root = parseHtml(html, true)
  return { root, paras: fileParas(root, { from, special: away ? markdownBlock : diagramBlock, away }) }
}

/** what a page gives all its text by its `<html>` and `<body>`: a font, a size, a color, a background */
export function pageLook(root: LElement): RunSet {
  const kid = (el: LElement, tag: string) => el.childNodes.find((k) => k.nodeType === 1 && (k as LElement).tagName === tag) as LElement | undefined
  const html = kid(root, 'HTML')
  const body = kid(html ?? root, 'BODY')
  const { fontName, sz, color, hl } = [html, body].reduce<Ctx>((c, el) => (el ? styleOf(el, c) : c), {})
  return { ...(fontName ? { font: fontName } : {}), ...(sz ? { sz } : {}), ...(color ? { color } : {}), ...(hl ? { hl } : {}) }
}

function htmlDocx(html: string): Promise<Blob> {
  const { root, paras } = readPage(html)
  const look = pageLook(root)
  return parasToDocx(importParas(paras, { levels: true, look }), { page: { look } })
}

/** HTML: the page's text, its lists with their levels, its tables, its diagram blocks as drawings */
export function htmlParas(html: string): ImportPara[] {
  return importParas(readPage(html).paras, { levels: true })
}

/** an SVG file's picture, or (when it has no <svg> element) why, and its text */
function svgParas(src: string, undrawn?: (why: string) => void): ImportPara[] {
  try {
    return [{ runs: [], align: 'center', image: svgImage(src) }]
  } catch (e) {
    const why = `SVG picture not drawn: ${(e as Error).message}`
    undrawn?.(why)
    return [
      { runs: [{ text: why, set: { i: true, color: '#9c2a2a' } }] },
      { runs: [{ text: src.trimEnd(), set: { font: 'Courier New', sz: 10 } }] },
    ]
  }
}

/** a document of a file's pictures (an SVG, a diagram's drawings): landscape when they are wide */
function pictureDocx(paras: ImportPara[]): Promise<Blob> {
  const wide = paras.some((p) => p.image && p.image.w > 640 && p.image.w > p.image.h * 1.25)
  return parasToDocx(paras, { landscape: wide })
}

/**
 * Builds the workbook (CSV, TSV) or document (text, Markdown, HTML, SVG, diagrams, code) a plain file opens as; `name`
 * names the sheet, `language` is a source file's; `undrawn` is told why an SVG or diagram file has no picture.
 */
export function plainToOffice(text: string, format: PlainFormat, name = '', language = '', type = '', undrawn?: (why: string) => void, says?: (of: MarkdownSays) => void, dates?: DateColumns): Promise<Blob> {
  switch (format) {
    case 'csv':
    case 'tsv': {
      const sep = format === 'tsv' ? '\t' : detectSeparator(text)
      return rowsToXlsx(parseCsv(text, sep), fileBase(name) || 'Sheet1', sep === ';', dates)
    }
    case 'text':
      // (the Ctrl+Z an old DOS program ends a file with is no paragraph)
      return parasToDocx(textToParas(text.slice(0, endOfText(text))))
    case 'markdown':
      return parasToDocx(markdownParas(text, says))
    case 'html':
      if (isExcelHtml(name, type)) {
        const sheets = htmlToSheets(text)
        if (sheets.length === 1 && !sheets[0].name) {
          sheets[0] = { ...sheets[0], name: fileBase(name) || 'Sheet1' }
        }
        return sheetsToXlsx(sheets)
      }
      return htmlDocx(text)
    case 'svg':
      return pictureDocx(svgParas(text, undrawn))
    case 'mermaid':
    case 'plantuml':
    case 'graphviz':
      return pictureDocx(diagramParas(format, text, undrawn))
    case 'code': {
      // one code paragraph (Download as Word); the code view shows the file's own text
      const code = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n')
      return parasToDocx([{ runs: code ? [{ text: code }] : [], code: language }])
    }
  }
}
