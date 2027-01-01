/**
 * Builds new Office files from plain formats (File → Open of CSV / text / Markdown / HTML).
 * DOM-free: HTML is turned into paragraphs on the React side (react/docx/html.ts).
 */
import type { Fresh } from './blank'
import { officeHex } from './color'
import { dateColumns, dateFormat, readDate, type DateColumns, type DateOptions } from './date-columns'
import { dict } from './dict'
import { codeStyleName, HIGHLIGHT, mirrored } from './docx/styles'
import type { RunSet, TexMath } from './docx/types'
import { addDocProps, type DocProps } from './legacy/props'
import { quoteColor } from './markdown/quotebar'
import { M_NS, MC_NS, mathOmml, OE_NS } from './math/omml'
import { sheetName } from './names'
import { OoxmlPack, Part, PKG_REL_NS as PKG_REL, PML_CT, pmlLayoutXml, pmlMasterXml, pmlPresentationXml, pmlSlideXml, REL_NS as REL, SML_CT, SML_NS, SML_NS_R, THEME_CT, WML_CT, XML_HEAD as XML, wmlNotesXml } from './ooxml'
import { escAttr, escText } from './raw'
import { safeHref } from './url'

/** whether a field of delimited text has to be in quotes: it holds the separator, a quote, a line break or outer spaces */
export const needsQuotes = (v: string, sep: string): boolean => v.includes(sep) || /["\r\n]/.test(v) || /^\s|\s$/.test(v)

export const inQuotes = (v: string): string => `"${v.replace(/"/g, '""')}"`

/** rows as delimited text: a field is quoted when it has to be */
export function toCsv(rows: string[][], sep = ','): string {
  const q = (v: string) => (needsQuotes(v, sep) ? inQuotes(v) : v)
  return rows.map((r) => r.map(q).join(sep)).join('\r\n') + '\r\n'
}

const DOCX_MIME = `${WML_CT}.document`
const XLSX_MIME = `${SML_CT}.sheet`

// ---------------------------------------------------------------- CSV → XLSX

/**
 * Excel's first line `sep=X`: the separator of the file, and no row of it. `next`: where the line after it starts.
 * (In quotes it is the text of a cell. A letter or a digit is no separator.)
 */
export function sepDirective(text: string): { sep: string; next: number; eol: string } | null {
  const start = text.charCodeAt(0) === 0xfeff ? 1 : 0
  const m = /^sep=([\t !#-/:-@[-`{-~])(\r\n|\r|\n|$)/i.exec(text.slice(start, start + 8))
  return m && { sep: m[1], next: start + m[0].length, eol: m[2] }
}

/** how much of a file says which separator it has: its first rows, within these many characters */
const SEPARATOR_SAMPLE = 1 << 16
export const SEPARATOR_ROWS = 40
/** so many lines of one field, at most, stand above a table as its titles */
const TITLE_ROWS = 10

interface SampleRow {
  /** as the file has it, without its line break */
  raw: string
  fields: string[]
  /** an empty line stands before it */
  gap: boolean
}

/**
 * The first rows of `text` with `sep` between their fields, quotes read as `parseCsv` reads them; empty lines are left
 * out. `cut`: the text goes on, so what it ends in the middle of is no row. `most`: how many rows at most.
 */
function sampleRows(text: string, sep: string, cut: boolean, most = SEPARATOR_ROWS, rest?: (from: number) => void): SampleRow[] {
  const rows: SampleRow[] = []
  let fields: string[] = []
  let field = ''
  let quoted = false
  let gap = false
  let from = text.charCodeAt(0) === 0xfeff ? 1 : 0
  const end = (at: number) => {
    fields.push(field)
    if (at > from) {
      rows.push({ raw: text.slice(from, at), fields, gap })
      gap = false
    } else gap = true
    fields = []
    field = ''
  }
  for (let i = from; i < text.length && rows.length < most; i++) {
    const ch = text[i]
    if (quoted) {
      if (ch !== '"') field += ch
      else if (text[i + 1] === '"') field += text[++i]
      else quoted = false
    } else if (ch === '"' && field === '') quoted = true
    else if (ch === sep) {
      fields.push(field)
      field = ''
    } else if (ch === '\n' || ch === '\r') {
      end(i)
      if (ch === '\r' && text[i + 1] === '\n') i++
      from = i + 1
    } else field += ch
  }
  if (!cut && rows.length < most && from < text.length) end(text.length)
  rest?.(from)
  return rows
}

/** where the last row that `text` has whole ends, read as `sampleRows` reads them; it begins with a row */
function rowsEnd(text: string, sep: string): number {
  if (!text.includes('"')) return Math.max(text.lastIndexOf('\n'), text.lastIndexOf('\r')) + 1
  const sign = sep.charCodeAt(0)
  let from = 0
  let quoted = false
  let start = true
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i)
    if (quoted) {
      if (ch !== 34) continue
      if (text.charCodeAt(i + 1) === 34) i++
      else quoted = false
    } else if (ch === 34 && start) {
      quoted = true
      start = false
    } else if (ch === 10 || ch === 13) {
      from = i + 1
      start = true
    } else start = ch === sign
  }
  return from
}

/** tab, semicolon or comma, by which the first row has most of. A line break in a quoted field does not end that row. */
function headSeparator(text: string): string {
  const head = text.slice(0, SEPARATOR_SAMPLE).replace(/^\ufeff?[\r\n]*/, '')
  let quoted = false
  let i = 0
  for (; i < head.length; i++) {
    const ch = head[i]
    if (quoted) {
      if (ch === '"') {
        if (head[i + 1] === '"') i++
        else quoted = false
      }
    } else if (ch === '"' && (i === 0 || '\t;,|'.includes(head[i - 1]))) quoted = true
    else if (ch === '\n' || ch === '\r') break
  }
  // (a quote never closed: the first line)
  const line = (quoted ? head.split(/[\r\n]/, 1)[0] : head.slice(0, i)).replace(/"(?:[^"]|"")*"/g, '')
  const count = (ch: string) => line.split(ch).length - 1
  const tabs = count('\t')
  const semis = count(';')
  const commas = count(',')
  if (tabs > 0 && tabs >= semis && tabs >= commas) return '\t'
  return semis > commas ? ';' : ','
}

/**
 * What told the separator before revision 107: the most of tab, semicolon and comma in the first line, quoted parts of
 * that line taken out. It stays, to tell the files that open as another table now than the one the history of a room of
 * theirs was made on (`readAnew`, `CSV_REV`). Not to be improved: it says what was.
 */
export function separatorBefore107(text: string): string {
  const line = text.slice(0, 4096).split(/\r?\n/, 1)[0].replace(/"(?:[^"]|"")*"/g, '')
  const count = (ch: string) => line.split(ch).length - 1
  const tabs = count('\t')
  const semis = count(';')
  const commas = count(',')
  if (tabs > 0 && tabs >= semis && tabs >= commas) return '\t'
  return semis > commas ? ';' : ','
}

/** a number or a date, as a column of figures has them */
const FIGURE = /^\s*(?:[-+]?\s?[$€£¥]?\s?\d[\d.,\u00a0 ]*(?:[eE][-+]?\d+)?\s?[%$€£¥₫]?|\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}(?:[ T]\d{1,2}:\d\d(?::\d\d)?)?)\s*$/

// (no figure is longer, and a long field would be tried from each of its spaces)
const isFigure = (v: string) => v.length <= 40 && FIGURE.test(v)

/** every `sep` in these rows is followed by a space or ends its row, as in a sentence */
const inProse = (rows: SampleRow[], sep: string) => rows.every((r) => r.raw.split(sep).slice(1).every((s) => !s || s[0] === ' '))

/** a row that can name the columns of a table: something in each field, and no figure */
const named = (r: SampleRow) => r.fields.every((f) => f.trim() && !isFigure(f))

/** a column with a name in the first row and figures in all the others that have something there */
function namesFigures(rows: SampleRow[]): boolean {
  return rows[0].fields.some((name, c) => {
    if (!name.trim() || isFigure(name)) return false
    const below = rows.slice(1).map((r) => r.fields[c] ?? '').filter((v) => v.trim())
    return below.length > 0 && below.every((v) => isFigure(v))
  })
}

/**
 * The table `sep` makes of the first rows: titles (one field), then rows of the same number of fields, at least two.
 * Null when it makes none. `share`: how many of the rows under the titles have that number.
 */
function tableOf(rows: SampleRow[], sep: string) {
  let titles = 0
  while (titles < rows.length && rows[titles].fields.length === 1) titles++
  const body = rows.slice(titles)
  if (titles > TITLE_ROWS || body.length < 2) return null
  const fields = body[0].fields.length
  const same = body.filter((r) => r.fields.length === fields).length
  // (a report may end in a line of its own)
  if (same < body.length && (body.length < 10 || same < body.length * 0.9)) return null
  // `; ` and ` | ` are how text is written, not how a table is
  if (sep === ';' || sep === '|') {
    let all = 0
    let spaced = 0
    for (const { fields: f } of body) {
      for (let c = 1; c < f.length; c++) {
        all++
        if (f[c][0] === ' ' && (sep === ';' || f[c - 1].endsWith(' '))) spaced++
      }
    }
    if (spaced * 2 >= all) return null
  }
  return { titles, body, fields, share: same / body.length }
}

/**
 * Separator of a delimited text file: that of its `sep=` line, else what the first row says (tab, semicolon or comma),
 * unless the first rows show clearly that another one makes a table of them (which may be `|`). `cut`: `text` is the
 * start of a longer file.
 */
export function detectSeparator(text: string, cut = false): string {
  const directive = sepDirective(text)
  if (directive) return directive.sep
  const first = headSeparator(text)
  const sample = text.slice(0, SEPARATOR_SAMPLE)
  const partial = cut || text.length > SEPARATOR_SAMPLE
  const top = sampleRows(sample, first, partial)[0]
  if (!top) return first
  const splits = top.fields.length > 1
  /** the fields `first` makes of a row */
  const width = (r: SampleRow) => sampleRows(r.raw, first, false)[0]?.fields.length ?? 1
  let best: { sep: string; share: number; fields: number } | undefined
  for (const sep of ['\t', ';', ',', '|']) {
    if (sep === first) continue
    const rows = sampleRows(sample, sep, partial)
    const table = tableOf(rows, sep)
    if (!table) continue
    const { titles, body, fields, share } = table
    /** what says that lines of one field stand above a table, and are not the start of a single column */
    const underTitles = () =>
      // (tabs that only stand before the text of a line indent it)
      (sep === '\t' && body.some((r) => r.fields[0].trim() !== '')) ||
      namesFigures(body) ||
      // (a title is some words; a line of one word is more likely the name of a single column)
      (body.length > 2 && rows.slice(0, titles).some((r) => /\S \S/.test(r.raw)) && (body[0].gap || (fields > 2 && named(body[0]))))
    /** `first` makes a table of the rows too: the one under the titles has as many fields as most rows below it */
    const ofFirst = () => {
      const n = width(body[0])
      return n > 1 && body.slice(1).filter((r) => width(r) === n).length * 2 > body.length - 1
    }
    let clear: boolean
    if (!splits) {
      // the first row is one field for `first`: a title, the name of a single column, or a row with `|`
      // (with no title: names over figures, or names over enough rows that it is not two lines that look alike)
      clear = !ofFirst() && (titles ? underTitles() : share === 1 && named(body[0]) && (body.length > 3 || namesFigures(body)))
    } else if (titles) {
      // a title with a comma or a semicolon in its words
      clear = inProse(rows.slice(0, titles), first) && !ofFirst() && underTitles()
    } else if (share < 1) {
      clear = false
    } else {
      const below = body.slice(1)
      const like = below.filter((r) => width(r) === top.fields.length).length
      // `first` does not explain the rows, and `sep` explains them all
      clear = like * 2 <= below.length && (inProse([top], first) || body.length > 3)
      // `Name;Price, EUR` over `Pen;1,5`: commas of words above, decimal commas below
      clear ||=
        sep === ';' && first === ',' && inProse([top], ',') && below.some((r) => r.raw.includes(',')) && below.every((r) => !/(?<!\d),|,(?!\d)/.test(r.raw))
    }
    if (clear && (!best || share > best.share || (share === best.share && fields > best.fields))) best = { sep, share, fields }
  }
  return best?.sep ?? first
}

/**
 * RFC 4180 parser (quoted fields, escaped quotes, CRLF / LF, newlines inside quotes). Excel's `sep=` line is no row,
 * unless `sep` says another separator than it does.
 */
export function parseCsv(text: string, sep?: string): string[][] {
  const directive = sepDirective(text)
  const between = sep ?? detectSeparator(text)
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let quoted = false
  let i = directive && between === directive.sep ? directive.next : text.charCodeAt(0) === 0xfeff ? 1 : 0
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
    else if (ch === between) {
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

// (the point before the digits after it: `\d+\.?\d*` splits a run of digits every way, quadratic on a long one)
const NUMBER = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/

/** the digits of a number as written: those of its mantissa, without the zeros at either end */
function significant(t: string): string {
  const d = t.replace(/[eE].*$/, '').replace(/\D/g, '')
  let a = 0
  let b = d.length
  while (a < b && d[a] === '0') a++
  while (b > a && d[b - 1] === '0') b--
  return d.slice(a, b)
}

/**
 * Whether number `x` keeps what the field `t` (of more than 15 digits) says. A whole number written out is a code (a
 * card number, an id). With a point or an exponent: up to 15 significant digits, or the digits the double itself is
 * written with (the 16 or 17 that programs write for one).
 */
function held(t: string, x: number): boolean {
  // (also written with `.00`: a card number a program took for an amount)
  if (!/[.eE]/.test(t) || /^[-+]?\d{16,}\.0*$/.test(t)) return false
  // (written as the double writes itself, as programs do: most of such a column)
  if (String(x) === t) return true
  const own = significant(t)
  return own.length <= 15 || (own.length <= 17 && (own === significant(String(x)) || own === significant(x.toPrecision(own.length))))
}

/**
 * What a delimited text field holds: a number (not a code like "007", nor one with more digits than a number keeps),
 * a boolean, or text (null). `decimalComma`: "12,5" is a number. Cheap for the common case: text allocates nothing.
 */
export function fieldValue(v: string, decimalComma = false): number | boolean | null {
  let t = v
  if (t.charCodeAt(0) <= 32 || t.charCodeAt(t.length - 1) <= 32) t = t.trim()
  const n = t.length
  if (!n) return null
  const c0 = t.charCodeAt(0)
  // a digit, a sign or a decimal point first: a number, or text that looks like one
  if ((c0 >= 48 && c0 <= 57) || c0 === 45 || c0 === 43 || c0 === 46 || (decimalComma && c0 === 44)) {
    if (decimalComma && /^[-+]?\d*,\d+(?:[eE][-+]?\d+)?$/.test(t)) t = t.replace(',', '.')
    if (!NUMBER.test(t) || /^[-+]?0\d/.test(t)) return null
    let digits = 0
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i)
      if (c >= 48 && c <= 57) digits++
    }
    // (1e999 is a number of no cell: "Infinity" written into the workbook, which Excel calls damaged)
    const x = Number(t)
    return Number.isFinite(x) && (digits <= 15 || held(t, x)) ? x : null
  }
  if ((n === 4 || n === 5) && (c0 === 116 || c0 === 84 || c0 === 102 || c0 === 70)) {
    const l = t.toLowerCase()
    if (l === 'true') return true
    if (l === 'false') return false
  }
  return null
}

const zeros = (n: number) => (n ? '.' + '0'.repeat(n) : '')

/** the currency signs a number may begin with, and those it may end with after a space */
const BEFORE = ['$', '€', '£', '¥']
const AFTER = ['€', '₫']
const AMOUNT = ['0', '0.00', '#,##0', '#,##0.00']
const AMOUNTS = [...BEFORE.flatMap((s) => AMOUNT.map((f) => `"${s}"${f}`)), ...AFTER.flatMap((s) => AMOUNT.map((f) => `${f} "${s}"`))]
/** `5.5 %` */
const SPACED = Array.from({ length: 5 }, (_, i) => `0${zeros(i)} %`)
/** the formats of the numbers that are read in parentheses too, as accounting writes a negative one: `(40)`, `(1,234.50)` */
const IN_PARENTHESES = [
  'General',
  ...Array.from({ length: 7 }, (_, i) => '0' + zeros(i)),
  ...Array.from({ length: 7 }, (_, i) => '#,##0' + zeros(i)),
  ...Array.from({ length: 5 }, (_, i) => '0' + zeros(i) + '%'),
  ...SPACED,
  ...AMOUNTS,
]
const parenthesized = (f: string) => `${f};(${f})`

/**
 * The number formats a field of a text file can be given, so that its number is written as the file has it. A fixed
 * list: a sheet read as it streams has no formats made for it one by one.
 */
export const FIELD_FORMATS: readonly string[] = [
  // (trailing zeros: `1.10`, `100.00`)
  ...Array.from({ length: 15 }, (_, i) => '0' + zeros(i + 1)),
  ...Array.from({ length: 7 }, (_, i) => '#,##0' + zeros(i)),
  ...Array.from({ length: 5 }, (_, i) => '0' + zeros(i) + '%'),
  ...AMOUNTS,
  // (`+1.5`: a number with the sign it was written with)
  ...Array.from({ length: 7 }, (_, i) => `+0${zeros(i)};-0${zeros(i)}`),
  ...SPACED,
  ...IN_PARENTHESES.map(parenthesized),
]
const FIELD_FORMAT = new Map(FIELD_FORMATS.map((f, i) => [f, i + 1]))
/** the format of a number in parentheses, by that of the number alone (0: none) */
const PARENTHESIZED = ['General', ...FIELD_FORMATS].map((f) => FIELD_FORMAT.get(parenthesized(f)) ?? 0)

/** how the numbers of a text file are written: the one decimal mark it has where its separator is `;` */
export interface FieldSigns {
  /** a comma is read as a decimal mark, and so is a point where it groups nothing */
  decimalComma: boolean
  /** the file's decimal mark is the comma, and a point between groups of three digits is its thousands separator; else a comma is */
  pointGroups: boolean
  /** its columns of dates (see `date-columns.ts`), where it has any */
  dates?: DateColumns
}

/** the number format `id` (from 1) of the cells of a text file: of `FIELD_FORMATS`, then of its columns of dates */
export const fieldFormat = (id: number, signs?: Pick<FieldSigns, 'dates'>): string =>
  id <= FIELD_FORMATS.length ? FIELD_FORMATS[id - 1] : signs!.dates!.formats[id - 1 - FIELD_FORMATS.length]

/** what `fieldSigns` is told beside the text */
export interface SignOptions extends DateOptions {
  /** the characters at the start of the sample that are no row: the `sep=` line */
  skip?: number
}

/**
 * The signs of a text file (and its columns of dates), for reading it and for writing it again (`FormReader`). `cut`: `sample` is the start of a
 * longer text, and may end inside a field.
 */
export const fieldSigns = (sep: string, sample: string, cut = false, opts: SignOptions = {}): FieldSigns => {
  // (a `;` file is one of a comma-decimal country, unless its numbers say the point is the decimal mark)
  const comma = sep === ';'
  const pointGroups = comma && !writesPoint(sample, cut)
  const rows = sampleRows(sample.slice(opts.skip ?? 0, SIGNS_SAMPLE), sep, cut || sample.length > SIGNS_SAMPLE, Infinity).map((r) => r.fields)
  return { decimalComma: comma, pointGroups, dates: dateColumns(rows, pointGroups, FIELD_FORMATS.length, opts) }
}

/** a date between slashes, dashes or points with a number above 12 before its year */
const SAYS_ORDER = /(?<!\d)(?:(?:1[3-9]|[23]\d)([-./])\d\d?\1|\d\d?([-./])(?:1[3-9]|[23]\d)\2)\d\d/

/**
 * The rows of a text file of which one may say the order of day and month (`orderIn`), a piece of it at a time. `push`
 * takes the next piece (`end`: the last one) and gives those of the rows it ends, with what each is long in the file;
 * `left`: how much is held of a row not ended.
 */
export function datedRows(sep: string): { push: (text: string, end: boolean) => { fields: string[]; length: number }[]; left: () => number } {
  let left = ''
  return {
    left: () => left.length,
    push: (piece, end) => {
      const text = left + piece
      // (few rows of a file say it: the others are not taken apart)
      let from = end ? text.length : 0
      const says = SAYS_ORDER.test(text)
      if (!says && !end) from = rowsEnd(text, sep)
      const rows = says ? sampleRows(text, sep, !end, Infinity, (at) => (from = end ? text.length : at)) : []
      left = text.slice(from)
      return rows.map((r) => ({ fields: r.fields, length: r.raw.length }))
    },
  }
}

/** how much of a file says which decimal mark it has: the same part for everyone who reads it */
export const SIGNS_SAMPLE = 1 << 16

/** a number with a decimal comma */
const DECIMAL_COMMA = /^-?(?:\d+,(?:\d{1,2}|\d{4,})|0,\d+|[1-9]\d{0,2}(?:\.\d{3})+,\d+)$/
/** points that group thousands: they say the comma is the decimal mark too */
const GROUPED_BY_POINTS = /^-?[1-9]\d{0,2}(?:\.\d{3})+$/
/** an address of four numbers, also padded (`192.168.001.010`), which is no number grouped by points (`1.200.000.000` is one: no address is written with `000`) */
const ADDRESS = /^(?:(?:25[0-5]|2[0-4]\d|1\d\d|0?[1-9]\d|(?:00)?[1-9]|0)(?:\.(?!$)|$)){4}$/
/** and one that says it is the point (`2,000` says nothing: among decimal commas it is two) */
const SAYS_POINT = /^-?(?:\d+\.(?:\d{1,2}|\d{4,})|0\.\d+|[1-9]\d{0,2}(?:,\d{3})+\.\d+|[1-9]\d{0,2}(?:,\d{3}){2,})$/

function writesPoint(sample: string, cut: boolean): boolean {
  const fields = sample.slice(0, SIGNS_SAMPLE).split(/[;\r\n]/)
  // (`25.000` cut after `25.00` would say the opposite)
  if (cut || sample.length > SIGNS_SAMPLE) fields.pop()
  let points = 0
  // One number that only a decimal point can be in (`1.25`) says it for all, however many `3.141` are beside it, where
  // none has a decimal comma and none is grouped twice (`1.250.000`; what begins `0.` says it beside those too). Not
  // beside round ones alone (`1.500`, `12.000`): those are thousands, and `2.10` a version, a time or a chapter.
  let point = false
  let below = false
  let comma = false
  let twice = false
  let round = true
  for (const raw of fields) {
    // (by steps: a pattern for spaces at the end is tried from every one of them, over a run of them quadratic)
    let f = raw.trim()
    if (f[0] === '"') f = f.slice(1)
    if (f.endsWith('"')) f = f.slice(0, -1)
    if (f[0] === '(' && f.endsWith(')')) f = f.slice(1, -1)
    if (f.endsWith('%')) f = f.slice(0, -1)
    if (DECIMAL_COMMA.test(f)) {
      comma = true
      points--
    } else if (GROUPED_BY_POINTS.test(f)) {
      if (ADDRESS.test(f)) continue
      twice ||= f.indexOf('.') !== f.lastIndexOf('.')
      round &&= f.endsWith('0')
      points--
    } else if (SAYS_POINT.test(f)) {
      point = true
      below ||= /^-?0\./.test(f)
      points++
    }
  }
  return points > 0 || (!comma && (below || (point && !twice && !round)))
}

/**
 * The formats of `FIELD_FORMATS` (from 1) by what a field shows: its sign (none, `%`, one before, one after), whether
 * it is grouped, its decimals. Looked up so, a large file builds no format code for each of its numbers.
 */
const SHAPES: number[][][] = ['', '%', ...BEFORE.map((s) => `"${s}"`), ...AFTER.map((s) => ` "${s}"`)].map((sign, i) =>
  ['0', '#,##0'].map((base) =>
    Array.from({ length: 16 }, (_, d) => {
      const n = base + zeros(d)
      return FIELD_FORMAT.get(i === 1 ? n + '%' : i < 2 + BEFORE.length ? sign + n : n + sign) ?? 0
    }),
  ),
)

const digit = (t: string, i: number) => {
  const d = t.charCodeAt(i) - 48
  return d >= 0 && d <= 9 ? d : -1
}

/**
 * A field of a text file as its cell holds it: its value (null: text) and the format of `FIELD_FORMATS` (from 1; 0:
 * none) that writes that value as the field is. A number no format writes so stays text where its spelling is part of
 * what it says (`+84…`, `1E5`). Amounts, percentages and grouped numbers are numbers with their format.
 */
export function fieldForm(v: string, signs: FieldSigns): { k: number | boolean | null; fmt: number } {
  let k = fieldValue(v, signs.decimalComma)
  const c0 = v.charCodeAt(0)
  // (most of a large file: a number that ends in no zero, or has no mark at all, is written as it is, unless a mark
  // before its last three digits groups them)
  if (typeof k === 'number' && c0 !== 43 && (v.charCodeAt(v.length - 1) > 48 || (Number.isInteger(k) && !v.includes('.') && !v.includes(','))) && !(signs.decimalComma && v.charCodeAt(v.length - 4) === (signs.pointGroups ? 46 : 44)) && !/[eE]/.test(v)) return { k, fmt: 0 }
  if (typeof k === 'boolean' || (k === null && !/^\s*[-$€£¥\d(]/.test(v))) return { k, fmt: 0 }
  const t = v.trim()
  if (t[0] === '(') return inParentheses(t, signs) ?? { k, fmt: 0 }
  // (a `+` before seven digits or more is a telephone number)
  if (typeof k === 'number' && ((t[0] === '+' && t.replace(/\D/g, '').length >= 7) || /^-?\d+[eE]\d+$/.test(t))) return { k: null, fmt: 0 }
  if (typeof k === 'number' && t[0] === '+') {
    const m = (signs.decimalComma ? /^(?:0|[1-9]\d*)(?:[.,](\d+))?$/ : /^(?:0|[1-9]\d*)(?:\.(\d+))?$/).exec(t.slice(1))
    return { k, fmt: (m && FIELD_FORMAT.get(`+0${zeros(m[1]?.length ?? 0)};-0${zeros(m[1]?.length ?? 0)}`)) || 0 }
  }
  // one pass over the field, with no string of its own made (a file may hold millions of these)
  let i = 0
  let end = t.length
  let minus = t[0] === '-'
  let spaced = false
  if (minus) i++
  let shape = BEFORE.indexOf(t[i]) + 2
  if (shape > 1) {
    i++
    if (!minus && t[i] === '-') {
      minus = true
      i++
    }
  } else {
    shape = 0
    if (t[end - 1] === '%') {
      shape = 1
      end--
      if (t[end - 1] === ' ') {
        spaced = true
        end--
      }
    } else if (t[end - 2] === ' ' && AFTER.includes(t[end - 1])) {
      shape = 2 + BEFORE.length + AFTER.indexOf(t[end - 1])
      end -= 2
    }
  }
  const group = signs.pointGroups ? '.' : ','
  const first = i
  let x = 0
  /** digits from the first that is not 0 */
  let significant = 0
  const take = (d: number) => {
    x = x * 10 + d
    if (significant || d) significant++
  }
  for (let d; (d = digit(t, i)) >= 0; i++) take(d)
  const whole = i - first
  if (!whole) return { k, fmt: 0 }
  let grouped = false
  if (whole <= 3 && t[first] !== '0')
    while (t[i] === group && digit(t, i + 1) >= 0 && digit(t, i + 2) >= 0 && digit(t, i + 3) >= 0 && digit(t, i + 4) < 0) {
      for (let j = 1; j <= 3; j++) take(digit(t, i + j))
      i += 4
      grouped = true
    }
  // (`007` is a code)
  if (!grouped && whole > 1 && t[first] === '0') return { k, fmt: 0 }
  let decimals = 0
  let zero = false
  if (grouped ? t[i] === (signs.pointGroups ? ',' : '.') : t[i] === '.' || (signs.decimalComma && t[i] === ',')) {
    i++
    for (let d; (d = digit(t, i)) >= 0; i++, decimals++) {
      take(d)
      zero = d === 0
    }
    if (!decimals) return { k, fmt: 0 }
  }
  // (`100.00`, `12,50`: the zeros are written by the format; `.5` and the like are left as they were read. More digits
  // than a number keeps: as it was read.)
  if (grouped && signs.pointGroups && ADDRESS.test(t)) return { k, fmt: 0 }
  if (i !== end || (!grouped && !shape && !zero) || significant > 15 || decimals > 15 || (!x && minus)) return { k, fmt: 0 }
  const fmt = spaced ? (grouped ? 0 : (FIELD_FORMAT.get(SPACED[decimals]) ?? 0)) : SHAPES[shape][grouped ? 1 : 0][decimals]
  if (!fmt) return { k, fmt: 0 }
  // (a whole number of up to 15 digits over a power of ten: rounded once, as reading the text rounds)
  const value = x / 10 ** (decimals + (shape === 1 ? 2 : 0))
  return { k: minus ? -value : value, fmt }
}

/** `(40)`, `(1,234.50)`, `($20.00)`, `(5%)`: a negative number, where a format writes it so again; else undefined */
function inParentheses(t: string, signs: FieldSigns): { k: number; fmt: number } | undefined {
  const inner = t.slice(1, -1)
  if (!t.endsWith(')') || !/^[$€£¥]?[\d.,]/.test(inner) || /[eE]/.test(inner)) return undefined
  const { k, fmt } = fieldForm(inner, signs)
  // (a number without a format is shown as it is read: `.5` and `5.` would be written in other digits)
  if (typeof k !== 'number' || !k || (!fmt && String(k) !== (signs.decimalComma ? inner.replace(',', '.') : inner))) return undefined
  // (General writes 11 characters: a longer number has a format of its decimals)
  const own = fmt || inner.length <= 11 ? PARENTHESIZED[fmt] : FIELD_FORMAT.get(parenthesized('0' + zeros(inner.split(/[.,]/)[1]?.length ?? 0)))
  return own ? { k: -k, fmt: own } : undefined
}

/** Value written for a CSV field: numbers (but not codes like "007") and booleans keep their type. */
function cellXml(ref: string, v: string, c: number, decimalComma: boolean, signs?: FieldSigns, styles?: Map<number, number>): string {
  if (v === '') return ''
  const column = signs?.dates?.cols[c]
  const date = column ? readDate(v, column) : NaN
  const form = !Number.isNaN(date) ? { k: date, fmt: dateFormat } : signs ? fieldForm(v, signs) : undefined
  const k = form ? form.k : fieldValue(v, decimalComma)
  let style = 0
  if (form?.fmt) {
    style = styles!.get(form.fmt) ?? 0
    if (!style) styles!.set(form.fmt, (style = styles!.size + 1))
  }
  if (typeof k === 'number') return `<c r="${ref}"${style ? ` s="${style}"` : ''}><v>${k}</v></c>`
  if (typeof k === 'boolean') return `<c r="${ref}" t="b"><v>${k ? 1 : 0}</v></c>`
  return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escText(v)}</t></is></c>`
}

export interface ImportSheet {
  name?: string
  rows: string[][]
  merges?: { r0: number; c0: number; r1: number; c1: number }[]
}

function uniqueSheetName(raw: string, used: Set<string>, fallback: string): string {
  const base = sheetName(raw) || fallback
  let name = base
  for (let k = 2; used.has(name.toLowerCase()); k++) {
    const suffix = ` (${k})`
    name = base.slice(0, Math.max(1, 31 - suffix.length)).trimEnd() + suffix
  }
  used.add(name.toLowerCase())
  return name
}

/**
 * Builds a workbook of one or more sheets from rows of text and optional merged ranges.
 * `decimalComma`: "12,5" is a number (semicolon-separated files from comma-decimal locales).
 */
export function sheetsToXlsx(sheets: ImportSheet[], decimalComma = false, props?: DocProps, signs?: FieldSigns): Promise<Blob> {
  const list = sheets.length ? sheets : [{ name: 'Sheet1', rows: [] }]
  const pack = new OoxmlPack('xl/workbook.xml', XLSX_MIME)
  const wb = new Part('xl/workbook.xml')
  const used = new Set<string>()
  let sheetTags = ''
  // the formats of a text file's fields that cells take, by their place in `FIELD_FORMATS`, in the order they are
  // first taken; all of them where there are no rows: a workbook the rows of the file are then read into
  const every = FIELD_FORMATS.length + (signs?.dates?.formats.length ?? 0)
  const taken = new Map<number, number>(signs && !list.some((s) => s.rows.length) ? Array.from({ length: every }, (_, i) => [i + 1, i + 1]) : [])
  list.forEach((sheet, idx) => {
    const n = idx + 1
    const name = uniqueSheetName(sheet.name ?? '', used, `Sheet${n}`)
    const rid = wb.rel('worksheet', `worksheets/sheet${n}.xml`)
    sheetTags += `<sheet name="${escAttr(name)}" sheetId="${n}" r:id="${rid}"/>`
    const widths: number[] = []
    let data = ''
    sheet.rows.forEach((row, r) => {
      let cells = ''
      row.forEach((v, c) => {
        cells += cellXml(colName(c) + (r + 1), v, c, decimalComma, signs, taken)
        const len = v.split('\n').reduce((n, l) => Math.max(n, l.length), 0)
        if (len > (widths[c] ?? 0)) widths[c] = len
      })
      if (cells) data += `<row r="${r + 1}">${cells}</row>`
    })
    let cols = ''
    widths.forEach((len, c) => {
      if (len > 9) cols += `<col min="${c + 1}" max="${c + 1}" width="${Math.min(60, len + 2)}" customWidth="1"/>`
    })
    const merges = sheet.merges?.length
      ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${colName(m.c0)}${m.r0 + 1}:${colName(m.c1)}${m.r1 + 1}"/>`).join('')}</mergeCells>`
      : ''
    pack.add(
      `xl/worksheets/sheet${n}.xml`,
      `${XML}<worksheet ${SML_NS_R}><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${data}</sheetData>${merges}</worksheet>`,
      `${SML_CT}.worksheet+xml`,
    )
  })
  wb.rel('styles', 'styles.xml')
  const formats = Array.from(taken.keys(), (f) => fieldFormat(f, signs))
  pack.addMain(wb, `${XML}<workbook ${SML_NS_R}><bookViews><workbookView/></bookViews><sheets>${sheetTags}</sheets></workbook>`)
  pack.add(
    'xl/styles.xml',
    `${XML}<styleSheet ${SML_NS}>` +
      (formats.length ? `<numFmts count="${formats.length}">${formats.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${escAttr(f)}"/>`).join('')}</numFmts>` : '') +
      `<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>` +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      // (of a text file: the formats of `FIELD_FORMATS` after the plain one, in their order)
      `<cellXfs count="${1 + formats.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      formats.map((_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('') +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    `${SML_CT}.styles+xml`,
  )
  addDocProps(pack, props)
  return pack.pack()
}

/**
 * Builds a one-sheet workbook from rows of text.
 * `decimalComma`: "12,5" is a number (semicolon-separated files from comma-decimal locales).
 * `dates`: the order of day and month (`dateOrder`), or, for a workbook without rows that a file is then read into, the
 * columns of dates found in that file, whose formats it gets too.
 */
export function rowsToXlsx(rows: string[][], name = 'Sheet1', decimalComma = false, dates?: DateOptions | DateColumns): Promise<Blob> {
  const sep = decimalComma ? ';' : ','
  // (the start of the text the rows came from, so far as they tell it: what the file is read by when it streams)
  let sample = ''
  let r = 0
  for (; r < rows.length && sample.length < SIGNS_SAMPLE; r++) sample += rows[r].map((v) => (needsQuotes(v, sep) ? inQuotes(v) : v)).join(sep) + '\n'
  const found = dates && 'formats' in dates ? dates : undefined
  const signs = fieldSigns(sep, sample, r < rows.length, found ? {} : { ...(dates as DateOptions | undefined), further: rows })
  if (found) signs.dates = found
  return sheetsToXlsx([{ name, rows }], signs.decimalComma, undefined, signs)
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
  /** a run of a Markdown file: the mark of the constructs it shows (see `Run.mk` of markdown/held) */
  mk?: string
  /** the mark of a footnote (`text` is not used): its number, the same for each mark of one, and its text */
  note?: { id: number; paras: ImportPara[] }
  /** the text is what stands for a picture that is not in the document: see docx/away.ts */
  away?: { at: string; alt?: string; linked?: boolean }
}

/** a PNG / JPEG / GIF / BMP / WebP picture, in the line of text */
export interface ImportPicture {
  /** its bytes: pictures of one array (the same object: equal bytes are not looked for) share a part of the document */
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
  /** the look of its line where it holds no text */
  mark?: RunSet
  /** heading level 1-6 */
  heading?: number
  list?: 'bullet' | 'number'
  /** nesting of the list item (0: first level) */
  level?: number
  /** a numbered list that does not count from 1: the number of its first item */
  start?: number
  /** the list the item is one of, when that is known: its items are numbered together, whatever stands between them */
  listId?: object
  /** an item of a numbered list: the kind of its number, where it is not the one its level has by itself (a `w:numFmt`) */
  fmt?: string
  /** its text runs right to left (`align` is the side of the page all the same) */
  bidi?: boolean
  align?: 'left' | 'center' | 'right' | 'justify'
  /** block quotes around it: a bar at its left, which says how many */
  quote?: number
  /** of an item: how many of these begin in it (`- > text`; none in `> - text`) */
  quoteIn?: number
  /** how deep in list items a paragraph that is no item itself is (a second paragraph or a code block of one) */
  indent?: number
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
  /** a new document, not one made of a file: its paper, its language, its settings and properties (see blank.ts) */
  fresh?: Fresh
  /** the room its tables and pictures are made for, px (else that of a Letter page): text to stand in another document */
  area?: { w: number; h: number }
  /**
   * Made of a web page: its numbered lists count `1.`, `2.` at every level, where nothing says otherwise, as a browser
   * numbers them. `look`: what the page gives all its text, which what is typed in it has too (the *Normal* style)
   */
  page?: { look?: RunSet }
}

/** One paragraph per line. */
export function textToParas(text: string): ImportPara[] {
  return text
    .replace(/^﻿/, '')
    // (a form feed ends a line as well: the words of two pages are not one; one beside a line break adds no line)
    .split(/\r\n|\r|\n|\f(?:\r\n|\r|\n)?/)
    .map((line) => ({ runs: line ? [{ text: line }] : [] }))
}

const HL_NAME: Record<string, string> = dict(Object.fromEntries(Object.entries(HIGHLIGHT).map(([k, v]) => [v, k])))

/** `shade`: the background as shading, which a run with a background of its own covers whichever way that one is written */
function rPrXml(set: RunSet = {}, mk?: string, away?: ImportRun['away'], shade = false): string {
  let x = ''
  if (set.font) x += `<w:rFonts w:ascii="${escAttr(set.font)}" w:hAnsi="${escAttr(set.font)}" w:eastAsia="${escAttr(set.font)}" w:cs="${escAttr(set.font)}"/>`
  // (said to be off too: in a heading, whose style has them, a run of a web page may be neither)
  // (bold and italic of complex scripts, Hebrew and Arabic among them, are properties of their own)
  if (set.b) x += '<w:b/><w:bCs/>'
  else if (set.b === false) x += '<w:b w:val="0"/><w:bCs w:val="0"/>'
  if (set.i) x += '<w:i/><w:iCs/>'
  else if (set.i === false) x += '<w:i w:val="0"/><w:iCs w:val="0"/>'
  if (set.strike) x += '<w:strike/>'
  const color = officeHex(set.color)
  if (color) x += `<w:color w:val="${color}"/>`
  if (set.sz) x += `<w:sz w:val="${Math.round(set.sz * 2)}"/><w:szCs w:val="${Math.round(set.sz * 2)}"/>`
  const hl = set.hl && !shade ? HL_NAME[set.hl.toLowerCase()] : undefined
  if (hl) x += `<w:highlight w:val="${hl}"/>`
  if (set.u && set.u !== 'none') x += `<w:u w:val="${set.u}"/>`
  const fill = hl ? undefined : officeHex(set.hl)
  if (fill) x += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
  if (set.va) x += `<w:vertAlign w:val="${set.va === 'sup' ? 'superscript' : set.va === 'sub' ? 'subscript' : 'baseline'}"/>`
  if (mk) x += `<oe:mdMark v="${escAttr(mk)}"/>`
  if (away) x += mdPicXml(away)
  return x ? `<w:rPr>${x}</w:rPr>` : ''
}

/**
 * What says, in the run properties of a picture's words, that the editor shows a picture: its address, its alt text,
 * and whether the link around the words is one of its own (else it is the picture's address).
 */
export const mdPicXml = (p: { at: string; alt?: string; linked?: boolean }): string =>
  `<oe:mdPic u="${escAttr(p.at)}"${p.alt ? ` a="${escAttr(p.alt)}"` : ''}${p.linked ? ' l="1"' : ''}/>`

function runXml(r: ImportRun): string {
  if (r.math) return mathOmml(r.math)
  if (r.note) return `<w:r>${rPrXml(r.set).replace(/^(<w:rPr>)?/, '<w:rPr><w:rStyle w:val="FootnoteReference"/>').replace(/(<\/w:rPr>)?$/, '</w:rPr>')}<w:footnoteReference w:id="${r.note.id}"/></w:r>`
  let body = ''
  for (const piece of r.text.split(/(\t|\n)/)) {
    if (!piece) continue
    if (piece === '\t') body += '<w:tab/>'
    else if (piece === '\n') body += '<w:br/>'
    else body += `<w:t xml:space="preserve">${escText(piece)}</w:t>`
  }
  return body ? `<w:r>${rPrXml(r.set, r.mk, r.away)}${body}</w:r>` : ''
}

/** what the style of a heading of this level (1-6) gives all its text: what a run of it need not say */
export const headingLook = (level: number) => ({ b: level >= 1 && level <= 4, i: level >= 5 })

/** what a heading of level `n` looks like without anything said of its text */
export const headingRun = (n: number) => ({ ...headingLook(n), sz: [20, 16, 14, 12, 11, 11][n - 1], color: n <= 2 ? '1F3864' : '2F5496' })

function headingStyles(): string {
  let x = ''
  ;[1, 2, 3, 4, 5, 6].map((n) => headingRun(n).sz).forEach((sz, k) => {
    const n = k + 1
    x +=
      `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
      `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${n <= 2 ? 360 : 240}" w:after="${n <= 2 ? 120 : 80}"/><w:outlineLvl w:val="${k}"/></w:pPr>` +
      `<w:rPr>${headingLook(n).b ? '<w:b/><w:bCs/>' : ''}${headingLook(n).i ? '<w:i/><w:iCs/>' : ''}<w:color w:val="${headingRun(n).color}"/><w:sz w:val="${sz * 2}"/><w:szCs w:val="${sz * 2}"/></w:rPr></w:style>`
  })
  return x
}

/** a list of the text: the level of its first item and what that counts from; `more`: the other levels it has items at */
interface ListNum {
  kind: 'bullet' | 'number'
  start?: number
  level?: number
  more?: number[]
  /** the kinds of number it has, by the level, where its items say one */
  fmts?: string[]
  /** it goes on after another list counted there, or has kinds of number of its own: with a definition of its own, as the lists of one count together */
  own?: boolean
}

/** `decimal`: at every level, as a web page numbers its lists; else `1.`, `a.`, `i.` by the level */
function numberingXml(nums: ListNum[], decimal = false): string {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const BULLETS = ['•', '◦', '▪']
  const FORMATS = decimal ? ['decimal'] : ['decimal', 'lowerLetter', 'lowerRoman']
  const lvls = (kind: 'bullet' | 'number', fmts: string[] = []) =>
    Array.from({ length: 9 }, (_, l) => {
      const fmt = kind === 'bullet' ? 'bullet' : (fmts[l] ?? FORMATS[l % FORMATS.length])
      const text = kind === 'bullet' ? BULLETS[l % 3] : `%${l + 1}.`
      const font = kind === 'bullet' ? '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>' : ''
      return `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr>${font}</w:lvl>`
    }).join('')
  let x = `${XML}<w:numbering xmlns:w="${W}">`
  x += `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('bullet')}</w:abstractNum>`
  x += `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('number')}</w:abstractNum>`
  let own = 1
  for (const n of nums) if (n.own) x += `<w:abstractNum w:abstractNumId="${++own}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('number', n.fmts)}</w:abstractNum>`
  own = 1
  // one instance per list, numbered lists restart at 1
  nums.forEach(({ kind, start, level = 0, more = [], own: apart }, k) => {
    x += `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="${kind === 'bullet' ? 0 : apart ? ++own : 1}"/>`
    if (kind === 'number') for (const l of [level, ...more].sort()) x += `<w:lvlOverride w:ilvl="${l}"><w:startOverride w:val="${l === level ? (start ?? 1) : 1}"/></w:lvlOverride>`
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
  /** the pictures that have a part, and its number: one used many times is written once */
  private readonly parts = new Map<Uint8Array, number>()
  /** the drawings written: each has an id of its own, also two of one picture */
  private drawings = 0
  readonly nums: ListNum[] = []
  /** the numbered list that counted last at each level, and when; when each list did */
  private countedAt: { num: number; turn: number }[] = []
  private turns = new Map<number, number>()
  private turn = 0
  /** the number (w:numId) of each list that says which items are its own */
  private readonly listNums = new Map<object, number>()
  /** code paragraph styles by language: their ids */
  readonly codeIds = new Map<string, string>()
  /** the footnotes its text has a mark of, by their number */
  readonly notes = new Map<number, ImportPara[]>()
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

  /** told of each `<w:p>` written, in order: the paragraph it is of, null for one the layout of a table needs */
  onPara?: (p: ImportPara | null, covered?: boolean) => void

  /** an item of the numbered list `num` at `level` (see `ListNum`) */
  private counts(num: number, level: number, fmt?: string) {
    const n = this.nums[num - 1]
    // (a level has one kind: the one its first item says)
    if (fmt && !this.turns.has(num) || (fmt && level !== (n.level ?? 0) && !n.more?.includes(level))) {
      ;(n.fmts ??= [])[level] = fmt!
      n.own = true
    }
    const last = this.turns.get(num)
    if (level !== (n.level ?? 0) && !n.more?.includes(level)) (n.more ??= []).push(level)
    if (last !== undefined && this.countedAt.some((x, l) => l <= level && x.num !== num && x.turn > last)) n.own = true
    this.turns.set(num, ++this.turn)
    this.countedAt[level] = { num, turn: this.turn }
  }

  /** paragraphs and tables; `width`: the px they are laid out in (a table cell's) */
  blocks(paras: ImportPara[], width = this.areaW): string {
    let prevList: 'bullet' | 'number' | undefined
    let prevNum = 0
    let body = ''
    let table = false
    for (const p of paras) {
      if (p.table) {
        // (a table of no rows is none: Word refuses one; two tables in a row are kept apart, or Word makes them one)
        if (!p.table.rows.length) continue
        if (table) {
          this.onPara?.(null)
          body += '<w:p><w:pPr><w:spacing w:after="0" w:line="120" w:lineRule="exact"/></w:pPr></w:p>'
        }
        body += this.table(p.table, width)
        prevList = undefined
        table = true
        continue
      }
      table = false
      if (this.onPara) {
        // (only the order is asked for)
        this.onPara(p)
        body = '</w:p>'
        continue
      }
      let pPr = ''
      const list = this.rels ? p.list : undefined
      if (p.code !== undefined) pPr += `<w:pStyle w:val="${this.codeId(p.code)}"/>`
      else if (p.heading && p.heading >= 1 && p.heading <= 6) pPr += `<w:pStyle w:val="Heading${p.heading}"/>`
      else if (list) pPr += '<w:pStyle w:val="ListParagraph"/>'
      if (list) {
        const level = Math.max(0, Math.min(8, p.level ?? 0))
        // (bullets count nothing: those of one look share a number as long as they follow each other)
        const own = list === 'number' ? p.listId : undefined
        let num = own ? this.listNums.get(own) : list === prevList ? prevNum : undefined
        if (num === undefined || p.start !== undefined) {
          num = this.nums.push({ kind: list, ...(p.start !== undefined && list === 'number' ? { start: p.start } : {}), ...(level ? { level } : {}) })
          if (own) this.listNums.set(own, num)
        }
        prevNum = num
        if (list === 'number') this.counts(num, level, p.fmt)
        pPr += `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${num}"/></w:numPr>`
      }
      prevList = list
      // (a quote within a quote has two bars; the space after the bar says how deep it is to whoever reads it back)
      const quote = p.quote ? `<w:left w:val="${p.quote > 1 ? 'double' : 'single'}" w:sz="${p.quote > 1 ? 36 : 18}" w:space="${Math.min(31, 6 + p.quote)}" w:color="${quoteColor(p.quoteIn)}"/>` : ''
      const rule = p.rule ? '<w:bottom w:val="single" w:sz="4" w:space="4" w:color="BFBFBF"/>' : ''
      if (quote || rule) pPr += `<w:pBdr>${quote}${rule}</w:pBdr>`
      if (p.bidi) pPr += '<w:bidi/>'
      if (p.after !== undefined) pPr += `<w:spacing w:after="${Math.round(p.after * 20)}"/>`
      // (a quote's text stands a step to the right of what is around it; an item's own indent comes from its list)
      const step = list ? 0 : (p.indent ?? 0) * 720 + (p.quote ?? 0) * 360
      if (step) pPr += `<w:ind w:left="${step}"/>`
      if (p.align) pPr += `<w:jc w:val="${p.align === 'justify' ? 'both' : mirrored(p.align, p.bidi)}"/>`
      if (p.mark) pPr += rPrXml(p.mark)
      let runs = ''
      if (p.image && this.rels) {
        this.media.push({ name: `diagram${this.media.length + 1}.svg`, data: p.image.svg })
        runs += drawingXml(p.image, `rIdM${this.media.length}`, ++this.drawings, width, this.areaH)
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
    if (r.note) {
      if (!this.rels) return ''
      if (!this.notes.has(r.note.id)) this.notes.set(r.note.id, r.note.paras)
    }
    const pic = r.picture
    if (!pic) return runXml(r)
    if (!this.rels || !PICTURE_TYPES[pic.ext] || !(pic.w > 0) || !(pic.h > 0)) return ''
    let n = this.parts.get(pic.data)
    if (n === undefined) {
      n = this.media.push({ name: `image${this.media.length + 1}.${pic.ext}`, data: pic.data })
      this.parts.set(pic.data, n)
    }
    return drawingXml(pic, `rIdM${n}`, ++this.drawings, width, this.areaH, 'Picture', this.media[n - 1].name)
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
    // (said here: without it, and with no style of tables in the document, Word leaves none)
    const cellSpace = '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
    let x = `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/>${cellSpace}<w:tblLook w:val="0000"/></w:tblPr>`
    x += `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    placed.forEach((row, r) => {
      x += '<w:tr>'
      let end = 0
      for (const { cell, col, span } of row) {
        const w = grid.slice(col, col + span).reduce((a, b) => a + b, 0)
        let tcPr = `<w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}`
        // a cell of a row above, spanning down: its continuation
        if (!cell) {
          this.onPara?.(null, true)
          x += `<w:tc><w:tcPr>${tcPr}<w:vMerge/></w:tcPr><w:p/></w:tc>`
        } else {
          if ((cell.rowSpan ?? 1) > 1 && r + 1 < placed.length) tcPr += '<w:vMerge w:val="restart"/>'
          const fill = officeHex(cell.fill)
          if (fill) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
          const inner = this.blocks(cell.paras, Math.max(16, w / TW_PX - 14))
          // a cell ends with a paragraph
          if (!inner.endsWith('</w:p>')) this.onPara?.(null)
          x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner.endsWith('</w:p>') ? inner : inner + '<w:p/>'}</w:tc>`
        }
        end = col + span
      }
      // a short row: empty cells to the grid's end
      for (let col = end; col < cols; col++) this.onPara?.(null)
      for (let col = end; col < cols; col++) x += `<w:tc><w:tcPr><w:tcW w:w="${grid[col]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`
      x += '</w:tr>'
    })
    return x + '</w:tbl>'
  }
}

/**
 * The paragraphs of the document `parasToDocx` builds, in order (the order their ids count in): which of `paras` each
 * is of, null for one of no paragraph of the source. `seen`: without those under a cell that spans down, which the
 * document counts and does not have.
 */
export function paragraphOrder(paras: ImportPara[], seen = false): (ImportPara | null)[] {
  if (!paras.some((p) => p.table)) return paras.slice()
  const out: (ImportPara | null)[] = []
  const writer = new BodyWriter(624, 840, false)
  writer.onPara = (p, covered) => void (seen && covered ? 0 : out.push(p))
  writer.blocks(paras)
  return out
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
  const area = opts.area ?? (opts.landscape ? { w: 864, h: 600 } : { w: 624, h: 840 })
  const out = new BodyWriter(area.w, area.h)
  const body = out.blocks(paras) || '<w:p/>'
  // (their pictures, links and lists are counted with the body's; a footnote's text has no marks of footnotes)
  const look = '<w:pStyle w:val="FootnoteText"/>'
  const mark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>'
  const notes = [...out.notes].map(([id, paras]) => {
    const text = out
      .blocks(paras)
      .replace(/<w:pStyle w:val="ListParagraph"\/>/g, look)
      .replace(/<w:p>(?!<w:pPr><w:pStyle )(<w:pPr>)?/g, (_, pPr) => `<w:p><w:pPr>${look}${pPr ? '' : '</w:pPr>'}`)
    // (what begins with a list item, a table, a code block has its number on a line above)
    const p = paras[0]
    const own = !!p && !p.table && !p.list && !p.heading && !p.rule && !p.image && p.code === undefined && !p.quote
    return `<w:footnote w:id="${id}">${own ? text.replace('</w:pPr>', `</w:pPr>${mark}`) : `<w:p><w:pPr>${look}</w:pPr>${mark}</w:p>${text}${text && !text.endsWith('</w:p>') ? '<w:p/>' : ''}`}</w:footnote>`
  }).join('')
  const { links, media, nums, codeIds } = out
  // equations (TeX math): Office Math, with the TeX in attributes Word is told it may ignore
  // (wherever one is: a table cell too)
  const spaces = (xml: string) => (/<(?:oe|m):/.test(xml) ? ` xmlns:m="${M_NS}" xmlns:mc="${MC_NS}" xmlns:oe="${OE_NS}" mc:Ignorable="oe"` : '')
  const { fresh } = opts
  const sect = `<w:sectPr>${fresh ? `<w:pgSz w:w="${fresh.page[0]}" w:h="${fresh.page[1]}"/>` : opts.landscape ? '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>' : '<w:pgSz w:w="12240" w:h="15840"/>'}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const styles =
    `${XML}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang ${fresh?.lang ?? 'w:val="en-US"'}/></w:rPr></w:rPrDefault>` +
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>${rPrXml(opts.page?.look, undefined, undefined, true)}</w:style>` +
    headingStyles() +
    '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="40"/><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>' +
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
    codeStylesXml(codeIds) +
    (notes
      ? '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>' +
        '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:uiPriority w:val="99"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
      : '') +
    '</w:styles>'
  /** the relationships of a part: the links and pictures it names, after `first` */
  const relsXml = (part: string, first: string) => {
    const named = new Set([...part.matchAll(/ r:(?:id|embed|link)="([^"]+)"/g)].map((m) => m[1]))
    return (
      `${XML}<Relationships xmlns="${PKG_REL}">${first}` +
      links.map((u, k) => (named.has(`rIdL${k + 1}`) ? `<Relationship Id="rIdL${k + 1}" Type="${REL}/hyperlink" Target="${escAttr(u)}" TargetMode="External"/>` : '')).join('') +
      media.map((m, k) => (named.has(`rIdM${k + 1}`) ? `<Relationship Id="rIdM${k + 1}" Type="${REL}/image" Target="media/${m.name}"/>` : '')).join('') +
      '</Relationships>'
    )
  }
  const rels = relsXml(
    body,
    `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` + (fresh ? `<Relationship Id="rId3" Type="${REL}/settings" Target="settings.xml"/>` : '') + (notes ? `<Relationship Id="rId4" Type="${REL}/footnotes" Target="footnotes.xml"/>` : ''),
  )
  const pack = new OoxmlPack('word/document.xml', DOCX_MIME)
  pack.add('word/document.xml', `${XML}<w:document xmlns:w="${W}" xmlns:r="${REL}"${spaces(body)}><w:body>${body}${sect}</w:body></w:document>`)
  pack.add('word/_rels/document.xml.rels', rels)
  pack.add('word/styles.xml', styles, `${WML_CT}.styles+xml`)
  pack.add('word/numbering.xml', numberingXml(nums, !!opts.page), `${WML_CT}.numbering+xml`)
  if (notes) {
    pack.add('word/footnotes.xml', wmlNotesXml('footnote', notes, `xmlns:w="${W}" xmlns:r="${REL}"${spaces(notes)}`), `${WML_CT}.footnotes+xml`)
    pack.add('word/_rels/footnotes.xml.rels', relsXml(notes, ''))
  }
  if (fresh) {
    // (what Word 2013 and later write in theirs: without it a document opens in compatibility mode)
    const compat = [['compatibilityMode', 15], ['overrideTableStyleFontSizeAndJustification', 1], ['enableOpenTypeFeatures', 1], ['doNotFlipMirrorIndents', 1], ['differentiateMultirowTableHeaders', 1]]
    pack.add(
      'word/settings.xml',
      `${XML}<w:settings xmlns:w="${W}"><w:characterSpacingControl w:val="doNotCompress"/><w:compat>${compat.map(([k, v]) => `<w:compatSetting w:name="${k}" w:uri="http://schemas.microsoft.com/office/word" w:val="${v}"/>`).join('')}</w:compat></w:settings>`,
      `${WML_CT}.settings+xml`,
    )
    addDocProps(pack, fresh.props)
  }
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

/** One empty title slide, 16:9, Office theme; layouts: title, title and content, blank. `fresh`: a new one (see blank.ts), its texts in the language `lang` */
export function blankPptx(fresh?: { lang: string; props: DocProps }): Promise<Blob> {
  const own = (xml: string) => (fresh ? xml.replaceAll('lang="en-US"', `lang="${escAttr(fresh.lang)}"`) : xml)
  const W = 12192000
  const H = 6858000
  const pack = new OoxmlPack('ppt/presentation.xml', `${PML_CT}.presentation`)
  const master = new Part('ppt/slideMasters/slideMaster1.xml')
  const layoutIds = [1, 2, 3].map((n) => `<p:sldLayoutId id="${2147483648 + n}" r:id="${master.rel('slideLayout', `../slideLayouts/slideLayout${n}.xml`)}"/>`).join('')
  master.rel('theme', '../theme/theme1.xml')
  pack.addPart(
    master,
    own(pmlMasterXml({
      bg: '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>',
      shapes:
        ph(2, 'Title Placeholder 1', 'title', null, [838200, 365125, 10515600, 1325563], '<a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>') +
        ph(3, 'Text Placeholder 2', 'body', 1, [838200, 1825625, 10515600, 4351338]),
      layoutIds,
      txStyles:
        '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>' +
        `<p:bodyStyle>${lvl(1, 2800, true)}${lvl(2, 2400, true)}${lvl(3, 2000, true)}${lvl(4, 1800, true)}${lvl(5, 1800, true)}</p:bodyStyle>` +
        `<p:otherStyle>${lvl(1, 1800, false)}</p:otherStyle></p:txStyles>`,
    })),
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
    pack.addPart(lp, own(pmlLayoutXml(shapes, { type, name })), `${PML_CT}.slideLayout+xml`, true)
  })
  const slide = new Part('ppt/slides/slide1.xml')
  slide.rel('slideLayout', '../slideLayouts/slideLayout1.xml')
  pack.addPart(slide, own(pmlSlideXml(ph(2, 'Title 1', 'ctrTitle', null) + ph(3, 'Subtitle 2', 'subTitle', 1))), `${PML_CT}.slide+xml`, true)
  pack.add('ppt/theme/theme1.xml', THEME, THEME_CT)
  const pres = new Part('ppt/presentation.xml')
  const mRid = pres.rel('slideMaster', 'slideMasters/slideMaster1.xml')
  const sRid = pres.rel('slide', 'slides/slide1.xml')
  pres.rel('theme', 'theme/theme1.xml')
  pack.addMain(pres, pmlPresentationXml({ masterIds: `<p:sldMasterId id="2147483648" r:id="${mRid}"/>`, sldIds: `<p:sldId id="256" r:id="${sRid}"/>`, cx: W, cy: H }))
  addDocProps(pack, fresh?.props)
  return pack.pack()
}
