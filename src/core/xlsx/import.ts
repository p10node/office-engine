/**
 * Delimited text (CSV / TSV) streamed into a sheet. The bytes are read in chunks, cut at row ends, and the rows go
 * straight into the sheet's model, the way a worksheet's XML does, so a file of a million rows is never a string, a
 * table of strings or a workbook XML on the way in. The sheet is marked structural: saving writes every row from the
 * model.
 *
 * Past a budget of cells the rows stay in the file: the loader keeps where each page of rows starts and goes on
 * counting rows, and a page is read again when its rows are shown, edited, searched or saved, the least recently
 * used pages making room (`RowPages`). A sheet under the budget is not affected: all its rows are in memory.
 */
import { SIGNS_SAMPLE, detectSeparator, fieldForm, fieldFormat, datedRows, fieldSigns, separatorBefore107, sepDirective, type FieldSigns } from '../convert'
import { dateFormat, orderIn, readDate, type DateColumn, type DateColumns, type DateOrder, type OpenColumn } from '../date-columns'
import { composes, isMostlyUtf8, isWindows1258, knownEncoding, UTF8_REPLACEMENT_WARNING, utf8Stats } from '../encoding'
import { fileBase } from '../names'
import type { ByteSource } from '../source'
import type { CellInput, ColInfo } from './types'
import { joinCols, saysNothing } from './layout'
import { columnPx } from './digits'
import { cellText, MAX_CELL_TEXT } from './limits'
import type { CellXtra } from './cellxtra'
import { FormReader } from './dialect'
import { followColumns, colName, MAX_COL, MAX_ROWS, SheetData, T_BOOL, T_NUM, T_STR } from './workbook'

export interface DelimitedImport {
  /** the workbook's style of each of `FIELD_FORMATS`; left out in a workbook made for the file, which has them in that order */
  styles?: number[]
  /** makes the style of a number format not in `styles` yet, as the first cell takes it */
  styleOf?: (code: string) => number
  /** only to tell which formats the file's cells take (by their number, see `fieldFormat`), in the order they first do: no rows are kept */
  formats?: Map<number, string>
  /** the order of day and month in the file's dates, where the file does not say it */
  dateOrder?: DateOrder
  /** the workbook the rows go into counts its days from 1904 */
  date1904?: boolean
  /** the text's bytes (a File, a buffer, a URL) */
  source: ByteSource
  /** field separator; told from the start of the file when missing (`detectSeparator`) */
  sep?: string
  /** cells kept in memory at a time (RESIDENT_CELLS); past it the rows are read from the file as they are needed */
  budget?: number
  /** rows read from the file at a time, past the budget (PAGE_ROWS) */
  pageRows?: number
  /** the text's encoding (a `TextDecoder` label), instead of the byte order mark / declared charset / guess */
  encoding?: string
  /** told when the file holds more than the sheet does (more columns than a sheet has): what is missing from the document */
  onWarning?: (text: string) => void
}

/** what a loader reports while it fills a sheet */
export interface LoadReport {
  /** rows came in (the first call also means the header — column widths — is known); lets the view catch up */
  chunk(): Promise<void>
  /** the rows reported so far were dropped and are being read again (another encoding): cached rows are stale */
  reset(): void
  bytes?(loaded: number, total: number): void
}

/** fills a sheet from something else than its XML (a text file being imported) */
export type SheetLoader = (d: SheetData, report: LoadReport) => Promise<void>

/** cells a sheet holds in memory: a million rows of 12 columns (about 300 MB in Chrome, three times that in Safari) */
export const RESIDENT_CELLS = 12_000_000
/** rows per page read from the file */
export const PAGE_ROWS = 1024
/** pages that can always be read, whatever the pages with edits hold: what a view, a save or an export take at a time */
const FREE_PAGES = 4
/** how many times the cells it may hold a sheet read by pages takes when an operation of a room needs all of it (`RowPages.all`) */
const WHOLE_TIMES = 4
/** rows read before the header (column widths) is reported, when the file has that many */
const HEADER_ROWS = 5000
/** the widest a column is made for its text, in characters */
const MAX_WIDTH_CHARS = 60
/** texts this short are shared between the cells holding the same one */
const INTERN_MAX = 40
const POOL_MAX = 100_000

class BadEncoding extends Error {
  constructor(readonly offset: number) {
    super()
  }
}

interface Encoding {
  label: string
  /** bytes of a byte order mark */
  skip: number
  /** a guess: decoding fails on bytes that are not UTF-8 (the file is then read as Windows-1252) */
  strict: boolean
  /** bytes per code unit (2 for UTF-16), and their order */
  unit: 1 | 2
  le: boolean
  /** the decoded text is put in NFC (Windows-1258 writes a letter and its tone mark apart) */
  compose?: boolean
}

/** byte order mark, then the declared charset, then UTF-8 (Windows-1252 when the bytes are not UTF-8: Excel's CSV on Windows) */
function encodingOf(head: Uint8Array, type?: string, explicit?: string): Encoding {
  if (explicit) {
    const label = knownEncoding(explicit)
    if (!label) throw new Error(`Unknown text encoding “${explicit}”`)
    const utf16 = /^utf-16/.test(label)
    const bom = label === 'utf-8' ? head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf : utf16 && ((head[0] === 0xff && head[1] === 0xfe) || (head[0] === 0xfe && head[1] === 0xff))
    return { label, skip: bom ? (utf16 ? 2 : 3) : 0, strict: false, unit: utf16 ? 2 : 1, le: label !== 'utf-16be', compose: composes(label) }
  }
  if (head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf) return { label: 'utf-8', skip: 3, strict: false, unit: 1, le: true }
  if (head[0] === 0xff && head[1] === 0xfe) return { label: 'utf-16le', skip: 2, strict: false, unit: 2, le: true }
  if (head[0] === 0xfe && head[1] === 0xff) return { label: 'utf-16be', skip: 2, strict: false, unit: 2, le: false }
  const charset = /;\s*charset=["']?([^;"'\s]+)/i.exec(type ?? '')?.[1]
  if (charset) {
    try {
      new TextDecoder(charset)
      const utf16 = /^utf-?16/i.test(charset)
      return { label: charset, skip: 0, strict: false, unit: utf16 ? 2 : 1, le: !utf16 || !/be$/i.test(charset) }
    } catch {
      // unknown label: guess below
    }
  }
  return { label: 'utf-8', skip: 0, strict: true, unit: 1, le: true }
}

/** the rows of a page as the file has them, and what their cells hold besides (by cell key in the page) */
interface PageRows {
  rows: (unknown[] | undefined)[]
  xtra: Map<number, CellXtra>
}

/** where parsed rows go: the sheet, or a page of it */
export interface RowSink {
  rows: (unknown[] | undefined)[]
  maxRow: number
  maxCol: number
  /** px of a digit of the workbook's font, and of a column without a width of its own (`SheetData`) */
  digit: number
  defaultColW: number
  /** how the fields are read; `styles`: the workbook's style of each of `FIELD_FORMATS` (left out: its place + 1); `used`: told which of them cells take */
  read?: FieldSigns & { styles?: number[]; styleOf?: (code: string) => number; used?: Map<number, string> }
}

/** the separator of a file whose start reads `sample`, and the characters of its `sep=` line that are no row */
function separatorOf(imp: DelimitedImport, sample: string, cut: boolean): { sep: string; skipped: number; eol?: string } {
  const directive = sepDirective(sample)
  const sep = imp.sep ?? directive?.sep ?? detectSeparator(sample, cut)
  return directive && sep === directive.sep ? { sep, skipped: directive.next, eol: directive.eol } : { sep, skipped: 0 }
}

/** how much of a file is looked through at once for the order of day and month its start does not say */
const PART = 1 << 18
/** a row longer than this ends the search: a quote that is never closed makes one of all that follows */
const LONGEST = 1 << 24

/** the rows that say the order of day and month in the columns `open`, each the first that does: as far down the file as they are */
async function rowsOfOrder(imp: DelimitedImport, enc: Encoding, total: number, sep: string, open: OpenColumn[]): Promise<string[][]> {
  const found: string[][] = []
  const decoder = new TextDecoder(enc.label)
  const rows = datedRows(sep)
  const reader = imp.source.stream(enc.skip, total - enc.skip).getReader()
  try {
    for (let text = '', done = false; !done && open.length; ) {
      const next = await reader.read()
      done = next.done
      text += decoder.decode(next.value, { stream: !done })
      // (a row longer than a part is read again with the next one: not until there is twice as much of it)
      if (!done && text.length < Math.max(PART, rows.left())) continue
      const said = rows.push(text, done)
      text = ''
      for (const { fields, length } of said) {
        if (length > LONGEST) return found
        const still = open.filter((col) => orderIn(fields, col, imp.date1904) === undefined)
        if (still.length < open.length) found.push(fields)
        open = still
        if (!open.length) break
      }
      if (rows.left() > LONGEST) return found
    }
    return found
  } finally {
    void reader.cancel().catch(() => {})
  }
}

/** what `rowsOfOrder` found in a file, which is asked for before it is read and when it is */
const orders = new WeakMap<ByteSource, { of: string; rows: Promise<string[][]> }>()

/** the signs of the file whose start reads `sample`, and its columns of dates: the same for everyone who reads it, whole or by pages */
async function signsOfFile(imp: DelimitedImport, enc: Encoding, total: number, sep: string, sample: string, skip: number): Promise<FieldSigns> {
  const cut = total - enc.skip > SIGNS_SAMPLE
  const open: OpenColumn[] = []
  const opts = { skip, order: imp.dateOrder, date1904: imp.date1904, onOpen: (col: OpenColumn) => void open.push(col) }
  const signs = fieldSigns(sep, sample, cut, opts)
  if (!open.length || !cut) return signs
  const of = JSON.stringify([enc.label, enc.skip, sep, skip, !!imp.date1904])
  let known = orders.get(imp.source)
  if (known?.of !== of) {
    orders.set(imp.source, (known = { of, rows: rowsOfOrder(imp, enc, total, sep, open.slice()) }))
    // (a part that did not come: asked for again the next time)
    known.rows.catch(() => orders.delete(imp.source))
  }
  return fieldSigns(sep, sample, cut, { ...opts, onOpen: undefined, further: await known.rows })
}

/**
 * What is to be told of a file before its rows are read. `anew`: it opens as another table than
 * before revision 107, with another separator or without its `sep=` line: the history of a room made on the table of
 * before does not fit it (see `CSV_REV`). `dates`: its columns of dates.
 */
export async function startOf(imp: DelimitedImport): Promise<{ anew: boolean; dates?: DateColumns }> {
  const src = imp.source
  const enc = encodingOf(src.size ? await src.read(0, Math.min(src.size, 3)) : new Uint8Array(0), src.type, imp.encoding)
  const total = await textEnd(src, enc)
  const bytes = await src.read(enc.skip, Math.min(total - enc.skip, SIGNS_SAMPLE))
  let sample: string
  try {
    // (`stream`: the sample may end in the middle of a letter)
    sample = new TextDecoder(enc.label, { fatal: enc.strict }).decode(bytes, { stream: true })
  } catch {
    sample = new TextDecoder('windows-1252').decode(bytes)
  }
  const cut = total - enc.skip > SIGNS_SAMPLE
  const { sep, skipped } = separatorOf(imp, sample, cut)
  const { dates } = await signsOfFile(imp, enc, total, sep, sample, skipped)
  return { anew: skipped > 0 || sep !== (imp.sep ?? separatorBefore107(sample)), dates }
}

/** Streams a delimited text file into `d`; the rows are reported as they come. */
export async function loadDelimited(d: SheetData, imp: DelimitedImport, report: LoadReport): Promise<void> {
  const src = imp.source
  d.fromText = true
  let enc = encodingOf(src.size ? await src.read(0, Math.min(src.size, 3)) : new Uint8Array(0), src.type, imp.encoding)
  const notes: string[] = []
  for (;;) {
    try {
      await parseStream(d, imp, enc, report, notes)
      return
    } catch (e) {
      if (!(e instanceof BadEncoding)) throw e
      // start over: keep UTF-8 (with U+FFFD) when mostly valid UTF-8, else Windows-1258 / Windows-1252
      d.rows = []
      d.maxRow = -1
      d.maxCol = -1
      d.colInfo = []
      d.pages = undefined
      d.read = undefined
      d.xtra.clear()
      report.reset()
      const size = Math.min(src.size, 1 << 22)
      let sample = await src.read(0, size)
      if (size < src.size) {
        const { valid, bad } = utf8Stats(sample)
        if (!valid && !bad) {
          const from = Math.max(0, e.offset - (1 << 21))
          sample = await src.read(from, Math.min(src.size - from, 1 << 22))
        }
      }
      if (isMostlyUtf8(sample)) {
        notes.push(UTF8_REPLACEMENT_WARNING)
        imp.onWarning?.(UTF8_REPLACEMENT_WARNING)
        enc = { label: 'utf-8', skip: 0, strict: false, unit: 1, le: true }
      } else {
        const vi = isWindows1258(sample)
        enc = { label: vi ? 'windows-1258' : 'windows-1252', skip: 0, strict: false, unit: 1, le: true, compose: vi }
      }
    }
  }
}

/** where the text ends: the Ctrl+Z an old DOS program ends a file with, or fills up its last block with, is no row */
async function textEnd(src: ByteSource, enc: Encoding): Promise<number> {
  let end = src.size
  while (enc.unit === 1 && end > enc.skip) {
    const from = Math.max(enc.skip, end - 4096)
    const tail = await src.read(from, end - from)
    let n = tail.length
    while (n && tail[n - 1] === 0x1a) n--
    end = from + n
    if (n) break
  }
  return end
}

/** the name of the sheet a file is imported in: the one given, as it is, else the file's without its extension */
export const importName = (source: ByteSource, name?: string): string => (name ?? fileBase(source.name)).trim()

/** what a delimited text file puts in a sheet, as a shared session sends it (see `readFields`) */
export interface FileFields {
  /** the sheet's name */
  name: string
  /** the cells that hold something, each with what it is (`CellInput.read`), in parts that fit a message */
  parts: CellInput[][]
  cols: ColInfo[]
}

/** what the cells of a part take up in a message, at most about (a hub refuses messages past 16 MiB, or less) */
const PART_BYTES = 4 << 20

/**
 * The cells `loadDelimited` makes of a file, for a shared session: the others have no file to stream, they are sent
 * what this copy read in it. A file that fits no sheet is refused. `digit`: px of a digit of the workbook's font.
 */
export async function readFields(imp: DelimitedImport, name?: string, digit?: number): Promise<FileFields> {
  const d = new SheetData(digit)
  // (all of them at once: there is no sheet to read the rest for later)
  await loadDelimited(d, { ...imp, budget: Infinity }, { chunk: async () => {}, reset: () => {} })
  if (d.maxRow >= MAX_ROWS) throw new Error(`The file has ${(d.maxRow + 1).toLocaleString('en-US')} rows: a sheet holds at most ${MAX_ROWS.toLocaleString('en-US')}, so it cannot be imported in a shared document. Nothing was added.`)
  const parts: CellInput[][] = []
  let size = Infinity
  for (let r = 0; r <= d.maxRow; r++) {
    const row = d.rows[r]
    if (!row) continue
    for (let k = 0; k < row.length; k += 4) {
      const [c, t, v, st] = [row[k] as number, row[k + 1], row[k + 2], row[k + 3] as number]
      // (-0 is 0 to everybody, as it is once sent)
      const cell: CellInput =
        // (read into a sheet of its own here, a cell's style is the number of its format, see `fieldFormat`)
        t === T_NUM ? { r, c, input: String(v), read: ['n', (v as number) + 0, st ? fieldFormat(st, d.read) : ''] } : t === T_BOOL ? { r, c, input: v ? 'TRUE' : 'FALSE', read: ['b', !!v] } : { r, c, input: v as string, read: ['s'] }
      // (its keys and numbers, and three bytes for a letter)
      const bytes = 64 + cell.input.length * 3
      if (size + bytes > PART_BYTES) {
        parts.push([])
        size = 0
      }
      parts[parts.length - 1].push(cell)
      size += bytes
    }
  }
  // (the widths are sent as set ones: what is there for a view to measure only is none, and nothing of it goes along)
  return { name: importName(imp.source, name), parts, cols: d.colInfo.filter((c) => !saysNothing(c, d.defaultColW)).map(({ fit: _, ...c }) => c) }
}

async function parseStream(d: SheetData, imp: DelimitedImport, enc: Encoding, report: LoadReport, notes: string[]): Promise<void> {
  const src = imp.source
  const total = await textEnd(src, enc)
  // (the start of the file says which decimal mark a `;` file has: read ahead, the same for every page of it)
  const sample = new TextDecoder(enc.label).decode(await src.read(enc.skip, Math.min(total - enc.skip, SIGNS_SAMPLE)))
  const budget = imp.formats ? Infinity : (imp.budget ?? RESIDENT_CELLS)
  const page = imp.pageRows ?? PAGE_ROWS
  const decoder = new TextDecoder(enc.label, { fatal: enc.strict })
  const decode = (b: Uint8Array, offset: number): string => {
    try {
      const t = decoder.decode(b)
      // (in UTF-8 any other letter takes more bytes than it has characters)
      if (t.length !== b.length) form.ascii = false
      return enc.compose ? t.normalize('NFC') : t
    } catch {
      throw new BadEncoding(offset)
    }
  }
  /** a guessed encoding is checked against every byte, also those of the rows that stay in the file */
  const check = (b: Uint8Array, offset: number, more = true): void => {
    // (whether it holds more than ASCII is not looked for in the rows that stay in the file)
    if (!enc.strict) {
      form.ascii = false
      return
    }
    try {
      if (decoder.decode(b, { stream: more }).length !== b.length) form.ascii = false
    } catch {
      throw new BadEncoding(offset)
    }
  }
  const pool = new Map<string, string>()
  /** said once, whenever the row is read: the rows that stay in the file are cut as they are read */
  let toldCut = false
  const noteCut = (cut: Parser['cut'], first = 0): boolean => {
    if (!cut || toldCut) return false
    toldCut = true
    notes.push(cutWarning(colName(cut.c) + (first + cut.r + 1), cut.length))
    return true
  }
  /** everything said of the file so far, in one message: a view shows the last one it was given */
  const tell = () => imp.onWarning?.(notes.join(' '))
  const { sep, skipped, eol } = separatorOf(imp, sample, total - enc.skip > SIGNS_SAMPLE)
  const start = enc.skip + skipped * enc.unit
  d.read = { ...(await signsOfFile(imp, enc, total, sep, sample, skipped)), styles: imp.styles, styleOf: imp.styleOf, used: imp.formats }
  const form = (d.form = new FormReader(sep, new TextDecoder(enc.label).encoding, enc.skip > 0, d.xtra, d.read.pointGroups ? ',' : '.', !!skipped))
  /** bytes scanned but not yet parsed (parsing stops at row ends, and at the first page that stays in the file) */
  const queue = new ByteQueue(start)
  const scanner = new RowScanner(sep.charCodeAt(0), enc.unit, enc.le, page, start)
  const parser = new Parser(d, sep, pool, true, form)
  const reader = src.stream(start, total - start).getReader()
  let loaded = start
  let header = false
  /** the first page whose rows stay in the file (-1: every row so far is in memory) */
  let stop = -1
  /** rows of pages from `stop` on, read from the file when needed */
  const readPage = async (p: number): Promise<PageRows> => {
    const a = scanner.starts[p]
    const b = scanner.starts[p + 1]
    const sink: RowSink = { rows: [], maxRow: -1, maxCol: -1, digit: d.digit, defaultColW: d.defaultColW, read: d.read }
    const xtra = new Map<number, CellXtra>()
    const ps = new Parser(sink, sep, pool, false, form.again(xtra))
    const t = new TextDecoder(enc.label).decode(await src.read(a, b - a))
    ps.push(enc.compose ? t.normalize('NFC') : t)
    ps.end()
    if (noteCut(ps.cut, p * page)) tell()
    return { rows: sink.rows, xtra }
  }
  for (;;) {
    const { done, value } = await reader.read()
    if (value) {
      loaded += value.length
      scanner.scan(value, loaded - value.length)
      if (!d.pages) queue.push(value)
      else check(value, loaded - value.length)
    }
    if (done) {
      scanner.end(total)
      // The scanner starts after the directive, which may itself be the last line.
      form.open = scanner.open || eol === ''
    }
    if (!d.pages) {
      // the complete rows so far, up to the page that stays in the file (its start, once the scan reached it)
      const limit = stop >= 0 && scanner.starts.length > stop ? scanner.starts[stop] : Infinity
      const to = Math.min(scanner.cut, limit)
      if (to > queue.start) {
        const at = queue.start
        parser.push(decode(queue.take(to), at))
      }
      if (stop < 0 && parser.cells > budget) stop = Math.ceil(parser.r / page)
      if (stop >= 0 && queue.start >= limit && !(done && scanner.starts.length <= stop + 1)) {
        // from here on the rows stay in the file: the pages read so far are the first ones in memory
        const at = queue.start
        check(queue.take(loaded), at)
        queue.clear()
        d.pages = new RowPages(d, page, budget, scanner.starts, readPage)
        d.pages.adopt(stop)
      }
    }
    if (d.pages) {
      if (scanner.lastContent > d.maxRow) d.maxRow = scanner.lastContent
      if (Math.min(scanner.maxFields, MAX_COL) - 1 > d.maxCol) d.maxCol = Math.min(scanner.maxFields, MAX_COL) - 1
    }
    if (imp.formats) d.rows = []
    if (done) break
    report.bytes?.(loaded, total)
    if (header || parser.r >= HEADER_ROWS) {
      if (!header) {
        d.colInfo = joinCols(parser.header())
        header = true
      }
      await report.chunk()
    }
  }
  // (a character the file ends in the middle of)
  if (d.pages) check(new Uint8Array(0), total, false)
  parser.end()
  // (of a file with no line break but that of its `sep=` line)
  if (eol) form.eol ??= eol
  const before = notes.length
  if (scanner.unclosed) notes.push(quoteWarning(scanner.unclosed + (skipped ? 1 : 0)))
  if (parser.widest) notes.push(columnsWarning(parser.widest))
  else if (d.pages && scanner.maxFields > MAX_COL) notes.push(columnsWarning(scanner.maxFields))
  noteCut(parser.cut)
  if (notes.length > before) tell()
  if (!header) d.colInfo = joinCols(parser.header())
  d.pages?.finish()
  // no XML to patch: saving writes every row (and the column widths) from the model
  d.structural = true
  d.dirtyCols = true
}

/** said when the text ends inside quotes: everything from the quote on is one field, and that row is the one to correct */
const quoteWarning = (row: number) =>
  `A quote in row ${row.toLocaleString('en-US')} of the file is never closed: everything after it is in one cell. Correct that row and open the file again.`

/** said when a field holds more than a cell does */
const cutWarning = (cell: string, length: number) =>
  `Cell ${cell} of the file holds ${length.toLocaleString('en-US')} characters: a cell holds at most ${MAX_CELL_TEXT.toLocaleString('en-US')}, so it was cut, as is every longer one. What is saved from here holds the cut text; the file itself is unchanged.`

/** said when a file has more columns than a sheet can hold: the rest are not in the document (and not in what is saved) */
const columnsWarning = (n: number) =>
  `The file has ${n.toLocaleString('en-US')} columns: a sheet holds at most ${MAX_COL.toLocaleString('en-US')} (up to column XFD), so the columns after it were not loaded.`


/** bytes held from offset `start` on, handed out up to an offset */
class ByteQueue {
  private parts: Uint8Array[] = []
  constructor(public start: number) {}

  push(b: Uint8Array): void {
    if (b.length) this.parts.push(b)
  }

  /** the bytes before offset `to` (the rest stays) */
  take(to: number): Uint8Array {
    const n = to - this.start
    this.start = to
    const first = this.parts[0]
    if (this.parts.length === 1 && n <= first.length) {
      const rest = first.subarray(n)
      this.parts = rest.length ? [rest] : []
      return first.subarray(0, n)
    }
    const out = new Uint8Array(n)
    let o = 0
    while (o < n) {
      const p = this.parts[0]
      const k = Math.min(p.length, n - o)
      out.set(p.subarray(0, k), o)
      o += k
      if (k === p.length) this.parts.shift()
      else this.parts[0] = p.subarray(k)
    }
    return out
  }

  clear(): void {
    this.parts = []
  }
}

/**
 * Finds the row ends in the bytes (the same rules as `Parser`: a quote opens a quoted field only when the field is
 * still empty, `""` in it is a quote, CR, LF and CR LF end a row) and where each page of rows starts.
 */
class RowScanner {
  /** rows ended so far: the index of the row in progress */
  rows = 0
  /** the last row with something in it */
  lastContent = -1
  maxFields = 0
  /** the row (from 1) holding a quote the text ends inside of; 0: every quote is closed */
  unclosed = 0
  /** the last line has no line break */
  open = false
  /** byte offset of each page's first row; one more, the end, once the scan is done */
  readonly starts: number[] = []
  /** the start of the row after the last complete one: parsing can go this far */
  cut: number
  private quoted = false
  /** in a quoted field, a quote was the last unit: an escaped quote if the next one is a quote, else the closing one */
  private pendingQuote = false
  private skipLF = false
  private fieldEmpty = true
  private rowContent = false
  private fields = 1
  private inRow = false
  private startedPage = false
  /** the first byte of a 2-byte unit split between chunks */
  private half = -1

  constructor(
    private readonly sep: number,
    private readonly unit: 1 | 2,
    private readonly le: boolean,
    private readonly page: number,
    first: number,
  ) {
    this.cut = first
  }

  /** `base`: the offset of `b[0]` in the source */
  scan(b: Uint8Array, base: number): void {
    const n = b.length
    const unit = this.unit
    let i = 0
    if (unit === 1) {
      for (; i < n; i++) this.step(b[i], base + i)
      return
    }
    if (this.half >= 0 && n) {
      this.step(this.le ? this.half | (b[0] << 8) : (this.half << 8) | b[0], base - 1)
      this.half = -1
      i = 1
    }
    for (; i + 1 < n; i += 2) this.step(this.le ? b[i] | (b[i + 1] << 8) : (b[i] << 8) | b[i + 1], base + i)
    if (i < n) this.half = b[i]
  }

  private step(code: number, at: number): void {
    if (this.skipLF) {
      this.skipLF = false
      if (code === 10) return
    }
    if (!this.inRow) {
      this.inRow = true
      if (this.rows % this.page === 0) {
        this.starts.push(at)
        this.startedPage = true
      }
    }
    if (this.quoted) {
      if (this.pendingQuote) {
        this.pendingQuote = false
        if (code === 34) {
          this.content()
          return
        }
        // the quote closed the field; this unit is plain
        this.quoted = false
      } else {
        if (code === 34) this.pendingQuote = true
        else this.content()
        return
      }
    }
    if (code === 34 && this.fieldEmpty) {
      this.quoted = true
      return
    }
    if (code === this.sep) {
      this.fields++
      this.fieldEmpty = true
      return
    }
    if (code === 10 || code === 13) {
      this.endRow(at + this.unit)
      if (code === 13) this.skipLF = true
      return
    }
    this.content()
  }

  private content(): void {
    this.fieldEmpty = false
    this.rowContent = true
  }

  private endRow(next: number): void {
    if (this.rowContent) this.lastContent = this.rows
    this.rows++
    if (this.fields > this.maxFields) this.maxFields = this.fields
    this.fields = 1
    this.fieldEmpty = true
    this.rowContent = false
    this.quoted = false
    this.pendingQuote = false
    this.inRow = false
    this.startedPage = false
    this.cut = next
  }

  /** the end of the bytes (`at`): a last line without a line break is a row too, when there is something on it */
  end(at: number): void {
    if (this.pendingQuote) {
      this.pendingQuote = false
      this.quoted = false
    }
    if (this.quoted) this.unclosed = this.rows + 1
    if (this.inRow && (this.fields > 1 || !this.fieldEmpty)) {
      this.endRow(at)
      this.open = true
    }
    else if (this.startedPage) this.starts.pop()
    this.inRow = false
    this.cut = at
    this.starts.push(at)
  }
}

/** the length of the longest line of a text (a loop: a field can have more lines than a call takes arguments) */
export const longestLine = (text: string): number => text.split('\n').reduce((n, l) => Math.max(n, l.length), 0)

/** RFC 4180 state machine fed the text in pieces (a quote or CR ending a piece waits for the next one) */
class Parser {
  private readonly sepCode: number
  private readonly decimalComma: boolean
  /** the columns of dates, by column */
  private readonly dates?: (DateColumn | undefined)[]
  private field = ''
  private quoted = false
  /** the field was opened with a quote */
  private wasQuoted = false
  /** a quote ended the piece: an escaped quote if the next piece starts with one, else the closing quote */
  private pendingQuote = false
  /** a CR ended the piece: a LF starting the next one belongs to it */
  private skipLF = false
  private row: unknown[] = []
  private c = 0
  /** lines seen (the next row's index) */
  r = 0
  /** cells stored */
  cells = 0
  /** longest text per column, until the header is reported */
  private widths: number[] | null
  /** the longest text of each column so far, for a view to measure (`ColInfo.fit`) */
  private longest: string[] = []
  /** columns of the widest row that had text past the last column a sheet has (0: none did) */
  widest = 0
  /** the first field that was cut to what a cell holds: where it is in the text parsed, and how long it was */
  cut?: { r: number; c: number; length: number }

  constructor(
    private sink: RowSink,
    sep: string,
    private pool: Map<string, string>,
    widths: boolean,
    private readonly form: FormReader,
  ) {
    this.sepCode = sep.charCodeAt(0)
    this.decimalComma = sep === ';'
    this.dates = sink.read?.dates?.cols
    this.widths = widths ? [] : null
  }

  push(s: string): void {
    const n = s.length
    if (!n) return
    let i = 0
    if (this.skipLF) {
      this.skipLF = false
      if (s.charCodeAt(0) === 10) i = 1
      this.form.eol ??= i ? '\r\n' : '\r'
    }
    if (this.pendingQuote) {
      this.pendingQuote = false
      if (i < n && s.charCodeAt(i) === 34) {
        this.field += '"'
        i++
      } else this.quoted = false
    }
    const sep = this.sepCode
    while (i < n) {
      if (this.quoted) {
        const q = s.indexOf('"', i)
        if (q < 0) {
          this.field += s.slice(i)
          return
        }
        if (q > i) this.field += s.slice(i, q)
        if (q + 1 >= n) {
          this.pendingQuote = true
          return
        }
        if (s.charCodeAt(q + 1) === 34) {
          this.field += '"'
          i = q + 2
        } else {
          this.quoted = false
          i = q + 1
        }
        continue
      }
      let ch = s.charCodeAt(i)
      // a quote opens a quoted field only at the field's start (parseCsv does the same)
      if (ch === 34 && this.field === '') {
        this.quoted = this.wasQuoted = true
        i++
        continue
      }
      let j = i
      while (j < n) {
        ch = s.charCodeAt(j)
        if (ch === sep || ch === 10 || ch === 13) break
        j++
      }
      if (j > i) this.field += s.slice(i, j)
      if (j >= n) return
      i = j + 1
      if (ch === sep) this.pushField(true)
      else {
        this.endRow()
        if (ch === 13) {
          if (i < n) {
            if (s.charCodeAt(i) === 10) i++
            this.form.eol ??= s.charCodeAt(i - 1) === 10 ? '\r\n' : '\r'
          } else this.skipLF = true
        } else this.form.eol ??= '\n'
      }
    }
  }

  private pushField(sep = false): void {
    const v = this.field
    this.field = ''
    const quoted = this.wasQuoted
    this.wasQuoted = false
    const c = this.c++
    if (v === '') {
      // (an empty line has no field)
      if (c || quoted || sep) this.form.field('blanks', quoted, v)
      return
    }
    if (c >= MAX_COL) {
      if (c + 1 > this.widest) this.widest = c + 1
      return
    }
    const column = this.dates?.[c]
    const date = column ? readDate(v, column) : NaN
    const form = Number.isNaN(date) ? fieldForm(v, this.sink.read ?? { decimalComma: this.decimalComma, pointGroups: this.decimalComma }) : null
    const k = form ? form.k : date
    const fmt = form ? form.fmt : dateFormat
    if (k === null) {
      let text = v
      if (v.length > MAX_CELL_TEXT) {
        this.cut ??= { r: this.r, c, length: v.length }
        text = cellText(v)
      }
      if (v.length <= INTERN_MAX) {
        const shared = this.pool.get(v)
        if (shared !== undefined) text = shared
        else if (this.pool.size < POOL_MAX) this.pool.set(v, v)
      }
      this.form.field('texts', quoted, v)
      this.row.push(c, T_STR, text, 0)
    } else if (typeof k === 'boolean') this.row.push(c, T_BOOL, k ? 1 : 0, 0)
    else {
      const read = this.sink.read
      if (fmt && read?.used && !read.used.has(fmt)) read.used.set(fmt, fieldFormat(fmt, read))
      this.form.field(form ? 'numbers' : 'dates', quoted, v)
      if (form && this.decimalComma) this.form.number(this.r * MAX_COL + c, k, v, fmt ? fieldFormat(fmt, read) : undefined)
      this.row.push(c, T_NUM, k, fmt && (read?.styles ? (read.styles[fmt - 1] ??= read.styleOf?.(fieldFormat(fmt, read)) ?? 0) : fmt))
    }
    this.cells++
    if (c > this.sink.maxCol) this.sink.maxCol = c
    const w = this.widths
    if (w && v.length > (w[c] ?? 0)) {
      // a multi-line text is as wide as its longest line
      const len = v.includes('\n') ? longestLine(v) : v.length
      if (len > (w[c] ?? 0)) {
        w[c] = len
        // (of a multi-line text, the longest line)
        if (len <= MAX_WIDTH_CHARS - 2) this.longest[c] = v.length === len ? v : v.split('\n').find((l) => l.length >= len)!
      }
    }
  }

  private endRow(): void {
    this.pushField()
    if (this.row.length) {
      this.sink.rows[this.r] = this.row
      this.sink.maxRow = this.r
      this.row = []
    }
    this.c = 0
    this.r++
  }

  /** the end of the text: a last line without a line break is a row too */
  end(): void {
    if (this.pendingQuote) {
      this.pendingQuote = false
      this.quoted = false
    }
    if (this.field !== '' || this.c > 0) this.endRow()
  }

  /** the column widths from the rows so far; later rows leave them alone */
  header(): ColInfo[] {
    const w = this.widths
    this.widths = null
    const info: ColInfo[] = []
    const { digit, defaultColW } = this.sink
    w?.forEach((len, c) => {
      // (the width is a guess from the digits of the workbook's font: the view measures the text in the font it draws with. A column
      // of 8 or 9 characters keeps the default width here, and may want more there. One cut off at the cap stays.)
      if (len > 7) info.push({ min: c, max: c, w: len > 9 ? columnPx(Math.min(MAX_WIDTH_CHARS, len + 2), digit) : defaultColW, ...(len <= MAX_WIDTH_CHARS - 2 ? { fit: this.longest[c] } : {}) })
    })
    this.longest = []
    return info
  }
}

/**
 * The pages that work under way has brought into memory: they stay there until it is done (`release`), whatever is
 * read meanwhile. An edit makes several calls before it writes, and a view reads rows between any two of them.
 */
export class PageLease {
  private kept: (() => void)[] = []

  add(release: () => void): void {
    this.kept.push(release)
  }

  release(): void {
    for (const release of this.kept.splice(0)) release()
  }
}

/**
 * The rows of a sheet too large for memory, by pages: the pages in memory are in `d.rows` like any row, the others
 * are read from the file when `ensure`d, the least recently used ones leaving when the cells in memory pass the budget.
 * Pages with edits are pinned: they never leave (the file does not have their rows). An edit that would pin so much
 * that the rest could not be read is refused before it is made; `FREE_PAGES` pages can always be read besides.
 */
export class RowPages {
  /** cells in memory, over the pages here */
  cells = 0
  /** all the rows are counted and every page can be read */
  complete = false
  /** page → its cells, in order of use (the first is the least recently used) */
  private resident = new Map<number, number>()
  private pinned = new Set<number>()
  /** pages wanted by work under way (page → by how many): they do not leave */
  private held = new Map<number, number>()
  private loading = new Map<number, Promise<void>>()
  private readPages = 0
  private readCells = 0
  /** the rows the file has something in: a page that starts past them holds edits only, and is in memory */
  private fileRows = Infinity

  constructor(
    private d: SheetData,
    /** rows per page */
    readonly size: number,
    /** cells to hold at most (pinned pages may exceed it) */
    readonly budget: number,
    /** byte offset of each page's first row; one more, the end, once the file is scanned */
    readonly starts: number[],
    private read: (p: number) => Promise<PageRows>,
  ) {}

  pageOf(r: number): number {
    return Math.floor(r / this.size)
  }

  /** the pages in memory */
  get count(): number {
    return this.resident.size
  }

  /** rows that can be read now: every row once the scan is done, else those of the pages the scan passed */
  get scanned(): number {
    return this.complete ? this.d.maxRow + 1 : Math.max(0, (this.starts.length - 1) * this.size)
  }

  finish(): void {
    this.complete = true
    this.fileRows = this.d.maxRow + 1
  }

  /** whether the file has rows of page `p`, to be read from it when the page is not in memory */
  private inFile(p: number): boolean {
    return p * this.size < (this.complete ? this.fileRows : this.d.maxRow + 1)
  }

  /** row `r` is in memory (rows of pages past the file's are: they are only ever edits) */
  has(r: number): boolean {
    const p = this.pageOf(r)
    return this.resident.has(p) || !this.inFile(p)
  }

  /** the row's page never leaves memory (an edit went in, in a row of the file or one added past them) */
  pin(r: number): void {
    this.pinned.add(this.pageOf(r))
  }

  /** the first `n` pages, read while the file streamed in, are in memory */
  adopt(n: number): void {
    for (let p = 0; p < n; p++) {
      const cells = this.countCells(p)
      this.resident.set(p, cells)
      this.cells += cells
      this.readPages++
      this.readCells += cells
    }
  }

  private countCells(p: number): number {
    let cells = 0
    const end = (p + 1) * this.size
    for (let r = p * this.size; r < end; r++) {
      const row = this.d.rows[r]
      if (row) cells += row.length >> 2
    }
    return cells
  }

  /** what a page costs, from those read so far (else the sheet's width) */
  private perPage(): number {
    return this.readPages ? Math.max(1, this.readCells / this.readPages) : (this.d.maxCol + 1) * this.size
  }

  /** `ensureAll` of one run of rows */
  ensure(r0: number, r1: number): Promise<void> {
    return this.ensureAll([[r0, r1]])
  }

  private hold(pages: Set<number>, by: 1 | -1): void {
    for (const p of pages) {
      const n = (this.held.get(p) ?? 0) + by
      if (n) this.held.set(p, n)
      else this.held.delete(p)
    }
  }

  /**
   * The rows of all the runs `spans` ([first, last]) in memory at once, the least recently used other pages leaving
   * once the cells pass the budget. `edited`: the runs an edit is about to write, whose pages will be pinned. Throws,
   * before anything is read, when the rows cannot all be held, or the edit would leave no room to read the rest.
   * None of them leaves while the others are read, nor after that for as long as `lease` is held.
   */
  async ensureAll(spans: [number, number][], edited: [number, number][] = [], lease?: PageLease): Promise<void> {
    const per = this.perPage()
    const fit = (cells: number) => Math.max(this.size, Math.floor(Math.max(0, cells) / per) * this.size).toLocaleString()
    const rows = () => (this.d.maxRow + 1).toLocaleString()
    const cost = (p: number) => this.resident.get(p) ?? per
    const fresh = new Set<number>()
    for (const [r0, r1] of edited) for (let p = this.pageOf(Math.max(0, r0)); p <= this.pageOf(r1); p++) if (!this.pinned.has(p)) fresh.add(p)
    if (fresh.size) {
      let held = 0
      for (const p of this.pinned) held += cost(p)
      const room = this.budget - Math.min(FREE_PAGES * per, this.budget / 4)
      let after = held
      for (const p of fresh) after += cost(p)
      if (after > room) throw new Error(`Edited rows stay in memory, and a sheet of ${rows()} rows has no room for this many more (about ${fit(room - held)} more rows)`)
    }
    const want = this.wanted([...spans, ...edited])
    // (from here on, before anything is waited for: those in memory must not leave while the others are read)
    this.hold(want, 1)
    try {
      await this.bring(want)
    } catch (e) {
      this.hold(want, -1)
      throw e
    }
    if (lease) lease.add(() => this.hold(want, -1))
    else this.hold(want, -1)
  }

  /** the pages of the rows `spans`: those the file has, of the rows that can be read now (those past them are in memory as they are) */
  private wanted(spans: [number, number][]): Set<number> {
    const end = this.complete ? Math.ceil(this.fileRows / this.size) : this.starts.length - 1
    const want = new Set<number>()
    for (const [r0, r1] of spans) for (let p = this.pageOf(Math.max(0, r0)); p < end && p <= this.pageOf(r1); p++) want.add(p)
    return want
  }

  /** the cells the pages `want` would take, with the pinned ones beside them; `need`: those of them to be read */
  private taking(want: Set<number>): { need: number[]; cells: number; pinned: number } {
    const per = this.perPage()
    const need = [...want].filter((p) => !this.resident.has(p))
    let pinned = 0
    for (const p of this.pinned) if (!want.has(p)) pinned += this.resident.get(p) ?? per
    let cells = pinned + need.length * per
    for (const p of want) cells += this.resident.get(p) ?? 0
    return { need, cells, pinned }
  }

  /** whether the rows of all the runs `spans` can be in memory at once (what `ensureAll` refuses) */
  fits(spans: [number, number][]): boolean {
    const want = this.wanted(spans)
    const { need, cells } = this.taking(want)
    return !need.length || want.size <= FREE_PAGES || cells <= this.budget
  }

  /**
   * Every row in memory, past what the pages may hold: they are not needed any more then, and whoever asks takes them
   * off the sheet (none leaves before that). Refused for a sheet of many times that: it is somebody else's operation
   * that asks for it, and a page that runs out of memory loses all.
   */
  async all(): Promise<void> {
    const want = this.wanted([[0, this.d.maxRow]])
    const { need, cells } = this.taking(want)
    if (need.length && cells > WHOLE_TIMES * this.budget) throw new Error(`A sheet of ${(this.d.maxRow + 1).toLocaleString()} rows cannot be held in memory as a whole`)
    this.hold(want, 1)
    try {
      await this.read4(need)
    } catch (e) {
      this.hold(want, -1)
      throw e
    }
  }

  private async read4(need: number[]): Promise<void> {
    for (let i = 0; i < need.length; i += 4) await Promise.all(need.slice(i, i + 4).map((p) => this.load(p)))
  }

  /** the pages `want`, which are held, in memory */
  private async bring(want: Set<number>): Promise<void> {
    const { need, cells, pinned } = this.taking(want)
    if (need.length) {
      if (want.size > FREE_PAGES && cells > this.budget) {
        const fit = Math.max(this.size, Math.floor(Math.max(0, this.budget - pinned) / this.perPage()) * this.size)
        throw new Error(`More rows at once than a sheet of ${(this.d.maxRow + 1).toLocaleString()} rows can hold in memory (about ${fit.toLocaleString()} rows)`)
      }
      await this.read4(need)
    }
    for (const p of want) this.touch(p)
    this.evict(want)
  }

  private load(p: number): Promise<void> {
    let job = this.loading.get(p)
    if (!job) {
      job = this.fromFile(p)
        .then((rows) => this.install(p, rows))
        .finally(() => this.loading.delete(p))
      this.loading.set(p, job)
    }
    return job
  }

  private install(p: number, { rows, xtra }: PageRows): void {
    if (this.resident.has(p)) return
    let cells = 0
    const base = p * this.size
    for (let k = 0; k < rows.length; k++) {
      const row = rows[k]
      if (!row) continue
      this.d.rows[base + k] = row
      cells += row.length >> 2
    }
    for (const [key, x] of xtra) this.d.xtra.set(base * MAX_COL + key, x)
    this.resident.set(p, cells)
    this.cells += cells
    this.readPages++
    this.readCells += cells
  }

  private touch(p: number): void {
    const c = this.resident.get(p)
    if (c === undefined) return
    this.resident.delete(p)
    this.resident.set(p, c)
  }

  /** the least recently used pages not in `keep` leave until the cells are within the budget */
  private evict(keep: Set<number>): void {
    if (this.cells <= this.budget) return
    for (const [p, c] of this.resident) {
      if (this.pinned.has(p) || keep.has(p) || this.held.has(p)) continue
      const end = (p + 1) * this.size
      const { rows, xtra } = this.d
      for (let r = p * this.size; r < end; r++) {
        const row = rows[r]
        if (row === undefined) continue
        if (xtra.size) for (let k = 0; k < row.length; k += 4) if (row[k + 1] === T_NUM) xtra.delete(r * MAX_COL + (row[k] as number))
        delete rows[r]
      }
      this.resident.delete(p)
      this.cells -= c
      if (this.cells <= this.budget) return
    }
  }

  /** the rows of page `p` for a look (a search, the save) without keeping them: those in memory, else read */
  async peek(p: number): Promise<(unknown[] | undefined)[]> {
    if (this.resident.has(p) || !this.inFile(p)) {
      const base = p * this.size
      const out: (unknown[] | undefined)[] = []
      for (let k = 0; k < this.size; k++) out.push(this.d.rows[base + k])
      return out
    }
    return (await this.fromFile(p)).rows
  }

  /** the rows of page `p` as the file has them, in their columns' formats */
  private async fromFile(p: number): Promise<PageRows> {
    const page = await this.read(p)
    followColumns(page.rows, [], this.d.colInfo)
    return page
  }
}
