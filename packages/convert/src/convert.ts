/**
 * One file in, one file out, on this thread: the engine opens the file (any format the viewer opens), waits until the
 * document is read and writes the format asked for. No DOM, no worker: Bun and Node run it as it is.
 */
import type { CoreProps } from '../../../src/core/coreprops'
import { noteNumbers } from '../../../src/core/docx/note-numbers'
import type { Block, DocxMeta } from '../../../src/core/docx/types'
import type { SlideModel } from '../../../src/core/pptx/types'
import type { SheetProgress } from '../../../src/core/xlsx/types'
import { Engine } from '../../../src/core/worker/engine'
import { isPdf, namedPdf, PasswordError } from '../../../src/core/filetype'
import { checkTimeZone } from '../../../src/core/draw/zone'
import { isBareBiff, isCfb, isRtf, LEGACY_KIND } from '../../../src/core/legacy'
import { Cfb } from '../../../src/core/legacy/cfb'
import { odfFormatOf } from '../../../src/core/legacy/odf'
import { OpcPackage } from '../../../src/core/opc'
import { ZipArchive } from '../../../src/core/zip'
import { BlobSource } from '../../../src/core/source'
import { isVisioZip } from '../../../src/core/visio'
import { isIworkZip } from '../../../src/core/iwork'
import type { Events, OpenResult } from '../../../src/core/worker/protocol'
import { viewSections } from '../../../src/react/docx/paginate'
import type { Notes } from '../../../src/react/docx/walk'
import { docxToHtml, docxToMarkdown, docxToText, pictureData, slidesToText, withNumbers, type Around } from '../../../src/react/file/text'
import { readFontFile, systemFonts, type FontFile } from './fonts'

/** the formats a file is converted to: an Office file, or the text of the document */
export type Target = 'docx' | 'xlsx' | 'pptx' | 'pdf' | 'txt' | 'md' | 'html' | 'csv' | 'tsv'

export const TARGETS: readonly Target[] = ['docx', 'xlsx', 'pptx', 'pdf', 'txt', 'md', 'html', 'csv', 'tsv']

/** what a file opens as: a document, a workbook or a presentation */
export type Kind = 'docx' | 'xlsx' | 'pptx'

/** what each kind of document can be written as; the first is what it opens as (`docx` for a .doc, an .odt, a .md…) */
export const WRITES: Record<Kind, readonly Target[]> = {
  docx: ['docx', 'pdf', 'txt', 'md', 'html'],
  xlsx: ['xlsx', 'pdf', 'csv', 'tsv'],
  pptx: ['pptx', 'pdf', 'txt'],
}

/** the issue PDF output of a kind of document waits for: none now, every kind is written (kept for a kind added before its PDF) */
const PDF_LATER: Partial<Record<Kind, string>> = {}

const MIME: Record<string, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: 'application/pdf',
  txt: 'text/plain;charset=utf-8',
  md: 'text/markdown;charset=utf-8',
  html: 'text/html;charset=utf-8',
  csv: 'text/csv;charset=utf-8',
  tsv: 'text/tab-separated-values;charset=utf-8',
}

export interface ConvertOptions {
  /** the format to write (default: the Office format the file opens as: `docx` for a .doc, `xlsx` for a .csv…) */
  to?: Target
  /** the file's name: its extension helps tell the format of text files (.md, .csv, .puml…) and names the result */
  name?: string
  /**
   * CSV / TSV output: the sheet written (its index or its name; default the sheet the file was saved on). PDF output:
   * the one sheet written (default every sheet but the hidden ones)
   */
  sheet?: number | string
  /** text files: the encoding the bytes are read in (a `TextDecoder` label), instead of a guess */
  encoding?: string
  /** the file is source code in this language ("typescript", "py"…), whatever its name says */
  language?: string
  /**
   * The password a protected .docx, .xlsx, .pptx, .doc, .xls or .ppt opens with (another file ignores it). Without the right one the
   * conversion fails with a `ConvertError` `password-required` or `wrong-password`. What is written has none.
   */
  password?: string
  /** bytes the file written may have (default 1 GB): a larger one fails with a `ConvertError` `too-large` */
  maxOutput?: number
  /** bytes a gzip-compressed input (.csv.gz, .svgz) may unpack to (default 1 GB) */
  maxUnpacked?: number
  /**
   * PDF output: the font files text is set in (paths or bytes; default the system's, `systemFonts()`). Text no file
   * serves is set in Helvetica, with a warning.
   */
  fonts?: FontFile[]
  /**
   * PDF output of a presentation: the slides written, by index from 0 (default all); hidden ones only with `hidden`.
   * Of a document or a workbook: its pages (as `pages`)
   */
  slides?: number[]
  /**
   * PDF output of a document or a workbook: the pages written, by index from 0 (default all); a workbook's among all
   * the pages of its sheets
   */
  pages?: number[]
  /** PDF output: hidden slides or sheets are written too (default false: not even when `slides` / `sheet` names them) */
  hidden?: boolean
  /** PDF output of a presentation: notes pages after the slides (`true`), or instead of them (`'only'`) */
  notes?: boolean | 'only'
  /**
   * PDF output: the IANA time zone the file's dates are written in (DATE and TIME fields, `&D` and `&T` of a header or
   * footer, automatic dates on slides): "Europe/Berlin". Default the process's own, usually UTC on a server. An unknown
   * one fails with a `ConvertError` `unsupported`.
   */
  timeZone?: string
  /** gives up the conversion: the promise rejects with an `AbortError` */
  signal?: AbortSignal
}

export interface Converted {
  data: Uint8Array
  /** the name the file is given: the input's, with the extension of what was written */
  name: string
  /** the file's MIME type */
  type: string
  /** the format written; an Office file may keep its own variant (`docm`, `xltx`…) */
  ext: string
  /** what the file opened as */
  kind: Kind
  /** the format the file was read from when it is not an Office Open XML file ('doc', 'odt', 'pages', 'csv', 'markdown'…) */
  from?: string
  /** what the document lost on the way (more columns than a sheet holds…) */
  warnings: string[]
}

/**
 * A request the converter cannot do (a format it does not write, from this kind of document): the HTTP service answers
 * 400 / 501; or a protected file, and the password that opens it was not given: 422, as for any file it cannot read
 */
export class ConvertError extends Error {
  constructor(
    message: string,
    readonly code: 'unsupported' | 'not-implemented' | 'too-large' | 'password-required' | 'wrong-password',
  ) {
    super(message)
    this.name = 'ConvertError'
  }
}

/** `to` read from a request or a command line: lower case, without a dot; null when it names no format */
export function targetOf(s: string | null | undefined): Target | null {
  const t = (s ?? '').trim().toLowerCase().replace(/^\./, '')
  const alias: Record<string, Target> = { markdown: 'md', text: 'txt', htm: 'html' }
  const v = alias[t] ?? t
  return (TARGETS as readonly string[]).includes(v) ? (v as Target) : null
}

/**
 * What a file opens as, read the way the engine reads it but without parsing its content: an old Office file by its
 * document stream, RTF by its first bytes, a ZIP by its OpenDocument mimetype or its Office main part (the package's
 * relationships and content types). Undefined when that does not say (text formats, Apple's files, a damaged file,
 * something else): the engine decides those.
 */
export async function kindOfBytes(b: Uint8Array): Promise<Kind | undefined> {
  try {
    if (isRtf(b)) return 'docx'
    if (isBareBiff(b)) return 'xlsx'
    if (isCfb(b)) {
      if (b.length > PEEK.cfb) return undefined
      const cfb = Cfb.open(b)
      if (cfb.has('EncryptedPackage') || cfb.has('EncryptionInfo')) return undefined
      return cfb.has('WordDocument') ? 'docx' : cfb.has('Workbook') || cfb.has('Book') ? 'xlsx' : cfb.has('PowerPoint Document') ? 'pptx' : undefined
    }
    if (b[0] !== 0x50 || b[1] !== 0x4b || !(zipEntries(b) <= PEEK.entries)) return undefined
    const zip = await ZipArchive.open(new BlobSource(new Blob([b as BlobPart])))
    // (only small parts are read: the ones that say what the package is)
    for (const part of ['mimetype', 'META-INF/manifest.xml', '_rels/.rels', '[Content_Types].xml']) if ((zip.get(part)?.size ?? 0) > PEEK.part) return undefined
    const odf = await odfFormatOf(zip)
    if (odf) return LEGACY_KIND[odf]
    if (isVisioZip(zip)) return 'pptx'
    if (isIworkZip(zip)) return undefined
    return (await new OpcPackage(zip).mainPart()).kind
  } catch {
    return undefined
  }
}

/**
 * How much of a file `kindOfBytes` looks at: it runs on the server's own thread, before a conversion's time limit, so
 * past these it says nothing and the engine decides, in a thread
 */
const PEEK = { cfb: 32 * 1024 * 1024, entries: 4096, part: 1024 * 1024 }

/** the entries a ZIP's end record announces (the classic record; a ZIP64 file gives 0xffff, past the limit); NaN without one */
function zipEntries(b: Uint8Array): number {
  for (let i = b.length - 22, end = Math.max(0, b.length - 22 - 0xffff); i >= end; i--)
    if (b[i] === 0x50 && b[i + 1] === 0x4b && b[i + 2] === 0x05 && b[i + 3] === 0x06) return b[i + 10] | (b[i + 11] << 8)
  return NaN
}

/** the refusal of PDF output for a kind of document that has none yet; undefined when it has */
export function pdfLater(kind: Kind | undefined): ConvertError | undefined {
  const issue = kind && PDF_LATER[kind]
  return issue ? new ConvertError(`PDF output of a ${KIND_NAME[kind]} is not available yet: it comes with ${issue}`, 'not-implemented') : undefined
}

const pdfInput = () => new ConvertError('A PDF file cannot be converted: it is only shown, as it is, by the viewer', 'unsupported')

/**
 * What the input's own bytes already refuse, before a thread or the font list is waited for: a PDF file (nothing reads
 * its pages here), and PDF output of a kind of document that has none yet (`PDF_LATER`: the file's kind is looked for
 * only when one waits). Undefined when the engine has to decide.
 */
export async function refusedBytes(data: Uint8Array, name: string | undefined, to: Target | undefined): Promise<ConvertError | undefined> {
  return pdfRefused(data, name) ?? (to === 'pdf' && Object.keys(PDF_LATER).length ? pdfLater(await kindOfBytes(data)) : undefined)
}

/** a PDF file as input, which is never converted: told at once, by its first bytes */
export function pdfRefused(data: Uint8Array, name: string | undefined): ConvertError | undefined {
  return isPdf(data.subarray(0, 1024), namedPdf(name, undefined)) ? pdfInput() : undefined
}

/** pages a list may name, and the highest page number read: no presentation has more */
const MAX_PAGES = 100_000

/**
 * Pages as people and Gotenberg's `nativePageRanges` write them: "1-3, 5" (from 1), as indexes from 0, in order,
 * each once; null for text that is not that, or names more pages than a presentation has
 */
export function pageRanges(s: string): number[] | null {
  const out = new Set<number>()
  let named = 0
  for (const part of s.split(',')) {
    const m = /^\s*0*(\d{1,6})\s*(?:-\s*0*(\d{1,6})\s*)?$/.exec(part)
    if (!m) return null
    const a = Number(m[1])
    const b = m[2] === undefined ? a : Number(m[2])
    if (a < 1 || b < a || b > MAX_PAGES || (named += b - a + 1) > MAX_PAGES) return null
    for (let p = a; p <= b; p++) out.add(p - 1)
  }
  return out.size ? [...out].sort((x, y) => x - y) : null
}

/** a time zone asked for, by its IANA name; a request that names none the runtime knows is refused */
export function zoneOf(name: string): string {
  try {
    return checkTimeZone(name)
  } catch (e) {
    throw new ConvertError((e as Error).message, 'unsupported')
  }
}

const baseName = (name: string | undefined) => (name ?? '').replace(/^.*[\\/]/, '').replace(/\.[^.]*$/, '') || 'document'

const GB = 1024 * 1024 * 1024

const tooLarge = (max: number) => new ConvertError(`The converted file would be larger than ${Math.round(max / (1024 * 1024))} MB`, 'too-large')

const aborted = (signal?: AbortSignal) => {
  if (signal?.aborted) throw signal.reason instanceof Error ? signal.reason : new DOMException('The conversion was aborted', 'AbortError')
}

/** Converts one file: opens it, waits until it is read whole, writes it as `to`. */
export async function convert(input: Uint8Array | ArrayBuffer | Blob, opts: ConvertOptions = {}): Promise<Converted> {
  aborted(opts.signal)
  const timeZone = opts.timeZone === undefined ? undefined : zoneOf(opts.timeZone)
  const maxOutput = opts.maxOutput ?? GB
  const warnings: string[] = []
  const listeners = new Set<(event: keyof Events, data: unknown) => void>()
  const engine = new Engine((event, data) => {
    if (event === 'warning') warnings.push((data as Events['warning']).text)
    for (const fn of listeners) fn(event, data)
  })
  const stop = () => engine.dispose()
  opts.signal?.addEventListener('abort', stop, { once: true })
  try {
    const name = opts.name ?? (typeof File !== 'undefined' && input instanceof File ? input.name : undefined)
    const info = await engine.open(input, { ...(name ? { name } : {}), ...(opts.encoding ? { encoding: opts.encoding } : {}), ...(opts.language ? { language: opts.language } : {}), ...(opts.password !== undefined ? { password: opts.password } : {}), nativeOdf: false, maxUnpacked: opts.maxUnpacked ?? GB }).catch((e: unknown) => {
      throw e instanceof PasswordError ? new ConvertError(e.message, e.code) : e
    })
    aborted(opts.signal)
    // (the viewer shows a PDF as it is, through pdf.js: nothing here reads its pages)
    if (info.kind === 'pdf') throw pdfInput()
    const to = opts.to ?? info.kind
    if (to === 'pdf' && PDF_LATER[info.kind]) throw pdfLater(info.kind)!
    if (!WRITES[info.kind].includes(to)) {
      throw new ConvertError(`A ${KIND_NAME[info.kind]} cannot be written as ${to.toUpperCase()}: ${WRITES[info.kind].map((t) => t.toUpperCase()).join(', ')}`, 'unsupported')
    }
    const call = (method: string, ...args: unknown[]) => engine.call(method as never, args)

    let out: Blob | string
    /** the font files PDFs are set in: the fonts given, else the system's */
    const pdfFonts = async () => {
      // the fonts read from the disk by their paths, files no conversion has to read twice
      engine.readFont = readFontFile
      listeners.add((event, data) => {
        if (event === 'font:error') warnings.push(`The font file of ${(data as Events['font:error']).family} could not be read: ${(data as Events['font:error']).message}`)
      })
      await call('fonts.set', opts.fonts ?? (await systemFonts()))
      aborted(opts.signal)
    }
    if (info.kind === 'docx') {
      // the blocks come as events while the body is read; `docx.start` resolves once it is read whole
      let blocks: Block[] = []
      let failed: string | undefined
      let meta = null as DocxMeta | null
      listeners.add((event, data) => {
        if (event === 'docx:meta') meta = data as DocxMeta
        if (event === 'docx:blocks') blocks.push(...(data as Block[]))
        else if (event === 'docx:done') failed = (data as Events['docx:done']).error
      })
      await call('docx.start')
      aborted(opts.signal)
      if (failed) throw new Error(failed)
      if (to === 'docx') out = (await call('save')) as Blob
      else if (to === 'pdf') {
        await pdfFonts()
        const pages = opts.pages ?? opts.slides
        if (pages?.some((i) => !Number.isInteger(i) || i < 0)) throw new ConvertError('Pages are counted from 0', 'unsupported')
        out = (await call('pdf', { ...(pages ? { pages } : {}), ...(timeZone ? { timeZone } : {}), fallbackTitle: baseName(name) }).catch((e: unknown) => {
          // (pages the document does not have: the request's, not the file's)
          throw e instanceof RangeError ? new ConvertError(e.message, 'unsupported') : e
        })) as Blob
      } else {
        // with its headers, footers and notes, as the viewer's downloads (a file built from a plain one is its body, but
        // for the footnotes of a Markdown file)
        let around: Around | undefined
        if (!info.imported || info.imported === 'markdown') {
          const notes = (await call('docx.notes').catch((e: Error): Notes => {
            warnings.push(`The footnotes and endnotes could not be read: ${e.message}`)
            return { foot: new Map(), end: new Map() }
          })) as Notes
          // (there are no pages here: numbers that start again on each go on)
          ;[blocks, around] = withNumbers(blocks, { meta, notes }, noteNumbers(blocks, viewSections(blocks, meta), meta?.notePr))
        }
        if (to === 'txt') out = docxToText(blocks, around)
        else {
          const images = await pictureData(blocks, (t) => call('part', t) as Promise<Blob>, around)
          const props = (await call('props')) as CoreProps
          out = to === 'md' ? docxToMarkdown(blocks, images, { around }) : docxToHtml(blocks, { title: props.title ?? baseName(name), images, lang: (info.imported || info.from ? undefined : meta?.lang) ?? props.lang, back: meta?.back, around })
        }
      }
    } else if (info.kind === 'xlsx') {
      if (to === 'xlsx') out = (await call('save')) as Blob
      else if (to === 'pdf') {
        await pdfFonts()
        // one sheet when one is named, else every sheet shown; `slides` (Gotenberg's page ranges) are the PDF's pages
        const pages = opts.pages ?? opts.slides
        const sheets = opts.sheet !== undefined && opts.sheet !== '' ? [sheetIndex(info, opts.sheet)] : 'all'
        if (Array.isArray(sheets) && info.xlsx!.sheets[sheets[0]].hidden && !opts.hidden) throw new ConvertError('The sheet asked for is hidden: ask for it with `hidden: true`', 'unsupported')
        if (sheets === 'all' && !info.xlsx!.sheets.length) throw new ConvertError('The workbook has no worksheets to print: its chart sheets are not printed', 'unsupported')
        if (sheets === 'all' && !opts.hidden && info.xlsx!.sheets.every((s) => s.hidden)) throw new ConvertError('Every sheet is hidden: ask for them with `hidden: true`', 'unsupported')
        out = (await call('pdf', { sheets, ...(pages ? { pages } : {}), ...(opts.hidden ? { hidden: true } : {}), ...(timeZone ? { timeZone } : {}), fallbackTitle: baseName(name) }).catch((e: Error) => {
          // pages asked for that the sheets do not have: the request's mistake
          throw /^No page \d+/.test(e.message) ? new ConvertError(e.message, 'unsupported') : e
        })) as Blob
      } else {
        const sheet = sheetIndex(info, opts.sheet)
        await loaded(engine, listeners, sheet, opts.signal)
        // (refused while it is written, or before when the cells in use cannot fit: one at XFD1048576)
        out = (await call('xlsx.text', sheet, to, maxOutput).catch((e: Error) => {
          throw e instanceof RangeError ? tooLarge(maxOutput) : e
        })) as Blob
      }
    } else {
      if (to === 'pptx') out = (await call('save')) as Blob
      else if (to === 'pdf') {
        await pdfFonts()
        const all = info.pptx!.slides
        if (opts.slides) for (const i of opts.slides) if (!Number.isInteger(i) || i < 0 || i >= all.length) throw new ConvertError(`No slide ${i + 1}: the presentation has ${all.length}`, 'unsupported')
        // every slide hidden, or none asked for: the request, not the file. Seen here, in the slides the file has, not
        // read back from the words of an error of the engine (any other failure of it is the file's, or ours)
        const written = (opts.slides ?? all.map((s) => s.index)).filter((i) => opts.hidden || !all[i].hidden)
        if (!written.length) {
          const what = opts.slides?.length ? 'Every slide asked for is hidden: ask for them with `hidden: true`' : opts.slides ? 'No slides were asked for' : 'Every slide is hidden: ask for them with `hidden: true`'
          throw new ConvertError(what, 'unsupported')
        }
        out = (await call('pdf', { ...(opts.slides ? { slides: opts.slides } : {}), ...(opts.hidden ? { hidden: true } : {}), ...(opts.notes ? { notes: opts.notes } : {}), ...(timeZone ? { timeZone } : {}), fallbackTitle: baseName(name) })) as Blob
      } else {
        const slides: SlideModel[] = []
        for (const s of info.pptx!.slides) {
          aborted(opts.signal)
          slides.push((await call('pptx.slide', s.index)) as SlideModel)
        }
        out = slidesToText(slides)
      }
    }
    aborted(opts.signal)
    if ((typeof out === 'string' ? out.length : out.size) > maxOutput) throw tooLarge(maxOutput)
    const data = typeof out === 'string' ? new TextEncoder().encode(out) : new Uint8Array(await out.arrayBuffer())
    if (data.byteLength > maxOutput) throw tooLarge(maxOutput)
    // an Office file keeps its variant (macros, template): the engine says which
    const ext = to === info.kind && info.ext ? info.ext : to
    const from = info.from ?? info.converted ?? info.imported
    return { data, name: `${baseName(name)}.${ext}`, type: (typeof out !== 'string' && out.type) || MIME[to], ext, kind: info.kind, ...(from ? { from } : {}), warnings }
  } finally {
    opts.signal?.removeEventListener('abort', stop)
    engine.dispose()
  }
}

const KIND_NAME: Record<Kind, string> = { docx: 'document', xlsx: 'workbook', pptx: 'presentation' }

function sheetIndex(info: OpenResult, sheet: number | string | undefined): number {
  const sheets = info.xlsx!.sheets
  if (sheet === undefined || sheet === '') return info.xlsx!.active ?? 0
  // A name first, then an index (from 0): a sheet may be called "2024", or "2". Read as an index before the names
  // were looked at, such a name gave no sheet, or another one.
  const named = typeof sheet === 'string' ? sheets.findIndex((s) => s.name === sheet) : -1
  const n = typeof sheet === 'number' ? sheet : named >= 0 ? named : /^\d+$/.test(sheet) ? Number(sheet) : -1
  if (!Number.isInteger(n) || n < 0 || n >= sheets.length) throw new ConvertError(`No sheet “${sheet}”: ${sheets.map((s) => s.name).join(', ')}`, 'unsupported')
  return n
}

/** loads a sheet and resolves once it is read whole (or rejects with what stopped it) */
function loaded(engine: Engine, listeners: Set<(event: keyof Events, data: unknown) => void>, sheet: number, signal?: AbortSignal): Promise<void> {
  return new Promise<void>((resolve, reject) => {
    const done = (event: keyof Events, data: unknown) => {
      const p = data as SheetProgress & { error?: string }
      if (event !== 'xlsx:progress' || p.sheet !== sheet || !p.done) return
      listeners.delete(done)
      signal?.removeEventListener('abort', stop)
      if (p.error) reject(new Error(p.error))
      else resolve()
    }
    const stop = () => {
      listeners.delete(done)
      reject(signal!.reason instanceof Error ? signal!.reason : new DOMException('The conversion was aborted', 'AbortError'))
    }
    signal?.addEventListener('abort', stop, { once: true })
    listeners.add(done)
    engine.call('xlsx.load', [sheet]).catch(reject)
  })
}
