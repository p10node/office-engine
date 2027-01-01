import { DocxDocument } from '../docx/parser'
import { coreProps, markSaved, type SaveMark } from '../coreprops'
import { cleanLang } from '../docx/structure'
import { hasChunks, withChunks } from '../docx/chunk'
import { addImage, addLink, applyEdit, applyTable, convertParas, docxDigest, docxPlaces, ensureStyle, DOCX_MIME, saveDocx, withoutMdMarks, setHeaderFooter, sectionSetups, setPage, setStyleLook } from '../docx/writer'
import { changesLeft, settleChanges } from '../docx/settle'
import type { Block, CanonStyle, EditOp, HFSet, PageSet, ParaSpec, StyleLook, TableOp } from '../docx/types'
import { OpcPackage } from '../opc'
import { PptxPresentation } from '../pptx/parser'
import { BlobSource, BufferSource, HttpRangeSource, openSource, type ByteSource, type DocSource } from '../source'
import { decryptPackage } from '../crypto/office'
import { isPdf, isZip, namedPdf } from '../filetype'
import { extOf, HAS_SOURCE, isExcelHtml, isMhtml, mayBePlain, PLAIN_EXT, plainFormat, plainToOffice, ungzipped, unpackedName, type MarkdownSays } from '../plain'
import { mhtmlToHtml } from '../mhtml'
import { declaredEncoding, readText, redeclare } from '../textfile'
import { languageOf, languageOfFile } from '../syntax'
import { knownEncoding } from '../encoding'
import { XlsxWorkbook } from '../xlsx/workbook'
import { XlsxEditor } from '../xlsx/editor'
import { noteBoxes } from '../xlsx/comments'
import { refuseLongComment } from '../xlsx/comment-limit'
import { readChartSheet, readSheetDrawings } from '../xlsx/drawings'
import { readSparklines } from '../xlsx/sparkline-read'
import { loadDelimited, readFields, startOf, type DelimitedImport } from '../xlsx/import'
import { checkSheetName } from '../names'
import { signsOf } from '../xlsx/numfmt'
import { nameOf, placeOfText } from '../xlsx/named'
import type { BookOp, CellInput, FindOptions, FindPart, FmtPatch, Range, RangeStats, SetOptions, SheetOp, PastedSheetCell, XlsxEditResult } from '../xlsx/types'
import type { TextSize } from '../pptx/fit'
import type { PParaSpec, ShapeOp, SlideOp } from '../pptx/types'
import { addSlideImage, shapeOps, copyShapes, layoutsOf, slideOp, undoShapes } from '../pptx/edit'
import { ZipArchive } from '../zip'
import { readable, TEXT_BYTES, tooLarge, ZIP_LIMITS } from '../limits'
import { isIworkZip, isLegacyIwork, openIwork } from '../iwork'
import { isVisioZip, openVisio } from '../visio'
import { isMsg, mailTextFormat, openMail, type OpenedMail } from '../mail'
import { convertBiff, convertCfb, convertFlatOdf, convertOdfZip, convertRtf, isCfb, legacyFormatOf, type Converted } from '../legacy'
import { unmarked } from '../legacy/odf/odt-record'
import { docxToOdt } from '../legacy/odf/odt-write'
import { XlsxCollabWorker, xlsxDigest } from '../../collab/xlsx-worker'
import type { XOp } from '../../collab/xlsx-ops'
import type { ApplyKind } from '../../collab/session'
import { PptxCollabWorker, pptxDigest } from '../../collab/pptx-worker'
import type { POp } from '../../collab/pptx-ops'
import type { Events, FileKind, MeasuredText, Methods, OpenParams, OpenResult, PdfExport, SvgPages, TextFile } from './protocol'
import type { FontSource } from '../fonts'
import { FontBook, type TextSpec } from '../font/book'
import type { Font } from '../font/font'
import { canvasMeasurer, type PlatformMeasurer } from '../font/platform'
import { isPlatformFont } from '../draw/types'
import type { Shaper } from '../font/text'
import { checkedComment, type CommentStore } from '../comments'
import { notesPage, slidePage, slideShare, type SlideShare } from '../pptx/draw'
import { writePdf, type PdfOptions } from '../pdf/writer'
import { docxPages, pickPages, readDocx } from '../docx/layout'
import { checkTimeZone, inTimeZone } from '../draw/zone'
import { pageToSvg } from '../draw/svg'
import { toPortable } from '../draw/portable'
import type { DrawItem } from '../draw/types'
import type { Page } from '../draw/types'
import type { SlideModel } from '../pptx/types'
import { workbookPages, type SheetDrawOptions } from '../xlsx/draw'
import { drawsStored } from '../stored'

const WRITES = new Set<string>([
  'comments.set', 'xlsx.comment',
  // `docx.convert` only reads, but what it reads (styles, lists) is what the writes before it set
  'docx.edit', 'docx.table', 'docx.image', 'docx.link', 'docx.style', 'docx.styleSet', 'docx.page', 'docx.hf', 'docx.settle', 'docx.changes', 'docx.convert', 'save',
  'xlsx.set', 'xlsx.format', 'xlsx.sheetOp', 'xlsx.sheetOps', 'xlsx.pasteTable', 'xlsx.tableOps', 'xlsx.bookOp', 'xlsx.import', 'xlsx.replace', 'xlsx.undo', 'xlsx.redo', 'collab.xlsx.apply', 'collab.xlsx.revert', 'collab.xlsx.sequenced',
  'pptx.setText', 'pptx.shapes', 'pptx.slides', 'pptx.image', 'pptx.undo', 'pptx.forget', 'collab.pptx.apply', 'collab.pptx.revert',
  // (a fingerprint of the document between two writes, never half-way through one)
  // (a copy is of the cells between two writes: what the view hears after its answer is all that changed them since)
  'xlsx.copy', 'xlsx.formats', 'xlsx.formatOf', 'xlsx.checks',
  // (all the pages are of the cells between two writes, though they are drawn in turns)
  'pages.svg',
  'collab.digest', 'collab.docx.places', 'collab.xlsx.vet', 'collab.xlsx.holds', 'collab.xlsx.results', 'collab.xlsx.lost', 'collab.xlsx.whole', 'collab.xlsx.records', 'xlsx.vet', 'xlsx.tableRow', 'xlsx.addRow',
])

type Emit = <K extends keyof Events>(event: K, data: Events[K]) => void

/** the answers of two edits made one after the other, as one */
function joined(a: XlsxEditResult, b: XlsxEditResult): XlsxEditResult {
  const both = <T>(x: T[] | undefined, y: T[] | undefined) => (x || y ? [...new Set([...(x ?? []), ...(y ?? [])])] : undefined)
  return { ...a, ...b, sheetwide: true, layout: b.layout ?? a.layout, recalc: both(a.recalc, b.recalc), styles: both(a.styles, b.styles), relocated: b.relocated ?? a.relocated, ...(a.tablesAlso || b.tablesAlso ? { tablesAlso: b.tablesAlso ?? a.tablesAlso } : {}) }
}

/**
 * Pages `pages.svg` answers as pictures, at most, and the drawing items they hold together (as `MAX_ITEMS` counts them):
 * a browser holds each as elements of the page it prints, and lays all of them out again for the paper, in a time that
 * grows faster than their number (Chromium: 5 s for 445 pages of 10 columns, 14 s more for 1,000).
 */
const MAX_PAINTED_PAGES = 1000
const MAX_PAINTED_ITEMS = 1_500_000
/** pages drawn between two looks at what else was asked of the engine (to give the pages up, for one) */
const PAGES_A_TURN = 10

/** which of the pages a browser is to paint are drawn, and how many there are in all (a sheet's) */
interface Paint {
  take: (held: number) => boolean
  total: number
  between: () => Promise<void>
}

/** what the text of pages is set in */
interface PagesText {
  /** each file's name in the pictures: its own, as an installed font or another file may have the file's family */
  files: Map<Font, string>
  /** the families of the text no file serves, painted by the platform */
  platform: Set<string>
  /** some text is in a PDF's built-in font */
  builtIn: boolean
}

function pagesText(pages: Page[]): PagesText {
  const out: PagesText = { files: new Map(), platform: new Set(), builtIn: false }
  const look = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') look(it.items)
      if (it.t !== 'text') continue
      if (typeof it.font === 'string') out.builtIn = true
      // (the family the text asked for, as the document names it: the first of the list)
      else if (isPlatformFont(it.font)) out.platform.add(it.font.css.split(',')[0].replace(/["']/g, '').trim())
      else if (!out.files.has(it.font)) out.files.set(it.font, `de-pf${out.files.size}`)
    }
  }
  for (const p of pages) look(p.items)
  return out
}

/** a tag, a comment or another piece of raw HTML may stand in a Markdown text (an address in angle brackets is none) */
const RAW_HTML = /<(?:[!?]|\/?[a-zA-Z][a-zA-Z0-9-]*(?=[\s/>]))/

/** a code fence of Mermaid or PlantUML, or an element of a class with their names, may stand in a Markdown or HTML text */
const UML_BLOCK = /(?:```|~~~)[^\S\n]*(?:mermaid|mmd|plantuml|puml|uml)\b|\bclass\s*=\s*(?:"[^"]*|'[^']*|[^\s"'>]{0,99})\b(?:mermaid|mmd|plantuml|puml|uml)\b/i

/** Format-agnostic engine; runs inside the worker (or directly, e.g. in tests). */
export class Engine {
  private pkg?: OpcPackage
  private kind?: FileKind
  private docx?: DocxDocument
  private xlsx?: XlsxWorkbook
  private xlsxEd?: XlsxEditor
  private pptx?: PptxPresentation
  private abort = new AbortController()
  private plainText: string | null = null
  private markdown = false
  /** shown as a browser or a mail program shows it: a photo's EXIF turn is done, on screen and in the PDF */
  private turnPhotos = false
  private original: Blob | null = null
  /** a plain file saved in its own format: its bytes and how they are written (see textfile.ts) */
  private textFile: TextFile | null = null
  /** a PDF file: read as the view asks (pdf.js draws it on the main thread) */
  private pdfFile?: ByteSource
  private mail: OpenedMail | null = null
  /** an OpenDocument text file saved in its own format: the file as opened (`docx` is what it is edited as) */
  private odt?: Blob
  /** told once the document is read (nothing listens before) */
  private notice?: string

  constructor(private emit: Emit) {}

  async open(src: DocSource, params: OpenParams = {}): Promise<OpenResult> {
    try {
      return await this.read(src, params)
    } catch (e) {
      throw readable(e)
    }
  }

  private async read(src: DocSource, params: OpenParams): Promise<OpenResult> {
    // an engine opened again keeps nothing of the file before, also when this one fails to open
    this.forget()
    if (params.encoding && !knownEncoding(params.encoding)) throw new Error(`Unknown text encoding “${params.encoding}”`)
    // (what a request needs and no more: the source keeps its options, and the password is not to be kept)
    let source = await openSource(src, {
      headers: params.headers,
      credentials: params.credentials,
      signal: this.abort.signal,
      onProgress: (loaded, total) => this.emit('progress', { phase: 'download', loaded, total }),
    })
    const name = params.name ?? source.name
    const size = source.size
    // the first bytes say the format, whatever the name says (a real .doc named .docx, a web page named .xls): a ZIP is a package
    let first = source.size ? await source.read(0, Math.min(source.size, 4096)) : new Uint8Array(0)
    // a PDF file: shown as it is, nothing converted or read here (its pages are read where they are drawn)
    if (isPdf(first, namedPdf(name, source.type))) {
      this.kind = 'pdf'
      this.pdfFile = source
      if (source instanceof HttpRangeSource) source.watch()
      return { kind: 'pdf', name, size }
    }
    // a .docx / .xlsx / .pptx with a password to open: what is encrypted in it is read from here on, as a file without one
    // (from memory: a Blob may be written to the disk, where the document was not without its password)
    let encrypted = false
    let whole: Uint8Array | null = null
    if (isCfb(first)) {
      whole = await source.read(0, source.size)
      const inside = await decryptPackage(whole, params.password, this.abort.signal)
      if (inside) {
        encrypted = inside.byPassword
        whole = null
        source = new BufferSource(inside.data, name)
        first = inside.data.subarray(0, 4096)
      }
    }
    const head = isZip(first) && !mayBePlain(name) ? null : first
    // Word / Excel / PowerPoint 97-2003, RTF, flat OpenDocument: converted to the Office Open XML file they open as (editable)
    const legacy = head && legacyFormatOf(head)
    let converted: Converted | null = null
    // mail messages: an Outlook item (a compound file) or an Internet message (text), shown read-only as a document
    const mailText = head && !legacy && !params.language?.trim() ? mailTextFormat(name, source.type, head) : null
    let mail: OpenedMail | null = null
    if (legacy || mailText) {
      const bytes = whole ?? (await source.read(0, source.size))
      if (mailText || (legacy === 'cfb' && isMsg(bytes))) mail = await openMail(bytes, mailText ?? 'msg', params.mail?.texts, params.mail?.locale)
      else converted = legacy === 'cfb' ? await convertCfb(bytes, params.password) : legacy === 'rtf' ? await convertRtf(bytes) : legacy === 'biff' ? await convertBiff(bytes, params.password) : await convertFlatOdf(bytes)
    }
    if (converted?.encrypted) encrypted = true
    this.mail = mail
    // CSV / TSV / text / Markdown / HTML / SVG / diagrams / source code: converted to a workbook / document
    const imported = head && !converted && !mail ? plainFormat(name, source.type, head, source.size <= 4096, params.language?.trim() || undefined) : null
    // CSV / TSV: an empty workbook whose sheet streams the rows in when it is loaded (the text is never read whole)
    const tabular = imported === 'csv' || imported === 'tsv'
    const most = tabular ? Infinity : TEXT_BYTES
    // gzip-compressed (.svgz, .csv.gz): unpacked whole, then read like the file inside
    if (imported) source = await ungzipped(source, Math.min(params.maxUnpacked ?? Infinity, most))
    if (imported && source.size > most) throw tooLarge('The file', most, 'of text')
    const bytes = imported && !tabular ? await source.read(0, source.size) : null
    const hint = params.language?.trim()
    // (also one shown as its code because the host says so)
    const page = imported === 'html' || (imported === 'code' && !!hint && (languageOf(hint) === 'html' || PLAIN_EXT[extOf(unpackedName(name) ?? name)] === 'html'))
    // a PHP page, or another template of no known language, that says its encoding in a <meta>
    const template = !page && imported === 'code' && !hint && !!bytes && ['php', undefined].includes(languageOfFile(unpackedName(name) ?? name, source.type)) && !!declaredEncoding(new TextDecoder('windows-1252').decode(bytes.subarray(0, 4096)), true)
    // a web page saved as one file (MHTML, often named .doc): its HTML, read from the bytes, as each part is in an encoding of its own
    const inOne = page && !!bytes && isMhtml(new TextDecoder('windows-1252').decode(bytes.subarray(0, 4096)))
    let mhtml = imported === 'html' && inOne ? bytes : null
    const read = bytes && !mhtml ? readText(bytes, source.type, params.encoding, (w) => this.warn(w), template || (page && !inOne)) : null
    // (one saved as UTF-16, or with a byte order mark)
    if (read && imported === 'html' && isMhtml(read.text)) mhtml = new TextEncoder().encode(read.text)
    let text = read?.text ?? null
    // a text saved as such: its bytes and their form, which writing it needs
    let file = read && { bytes: new Blob([bytes as BlobPart], { type: source.type }), form: read.form }
    // (the HTML taken out of an MHTML file is no longer in the file's bytes: it is written as UTF-8, and says so)
    if (mhtml) {
      text = redeclare(mhtmlToHtml(mhtml, { pictures: !isExcelHtml(name, source.type), encoding: params.encoding, decoded: !!read, warn: (w) => this.warn(w) }), 'utf-8', true)
      file = { bytes: new Blob([new TextEncoder().encode(text)], { type: 'text/html' }), form: { encoding: 'utf-8', bom: false, html: true } }
    }
    // kept for the source view: formats whose text is worth reading next to the document
    this.plainText = imported && HAS_SOURCE.has(imported) && !(imported === 'html' && isExcelHtml(name, source.type)) ? text : null
    this.markdown = imported === 'markdown'
    this.textFile = this.plainText === null ? null : file
    // (a Markdown file is saved over itself: its byte order mark, which decoding took off, stays)
    if (imported === 'markdown' && this.plainText !== null && bytes && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf && !this.plainText.startsWith('\uFEFF')) this.plainText = '\uFEFF' + this.plainText
    // a source file: its language (the host's hint, else its name, else its type) and its bytes, saved as they are when not edited
    const language = imported === 'code' ? (hint ? (languageOf(hint) ?? hint.toLowerCase()) : (languageOfFile(unpackedName(name) ?? name, source.type) ?? '')) : undefined
    this.original = imported === 'code' && bytes ? new Blob([bytes as BlobPart], { type: source.type || 'text/plain' }) : null
    let undrawn: string | undefined
    let says: MarkdownSays = {}
    const imp: DelimitedImport | null = tabular ? { source, sep: imported === 'tsv' ? '\t' : undefined, budget: params.residentCells, pageRows: params.pageRows, encoding: params.encoding, dateOrder: params.dateOrder, onWarning: (text: string) => this.emit('warning', { text }) } : null
    // (an encoding nobody knows is said when the sheet is loaded)
    const start = imp ? await startOf(imp).catch(() => undefined) : undefined
    let zip = mail
      ? await ZipArchive.open(new BlobSource(mail.docx))
      : converted
        ? await ZipArchive.open(new BlobSource(converted.file))
        : imported
          ? await ZipArchive.open(new BlobSource(await plainToOffice(text ?? '', imported, name, language, source.type, (why) => (undrawn = why), (of) => (says = of), start?.dates)))
          : await ZipArchive.open(source)
    // OpenDocument text / spreadsheet / presentation packages
    if (!converted && !imported && !mail) {
      converted = await convertOdfZip(zip, params.nativeOdf)
      if (converted?.native) this.odt = new Blob([(await source.read(0, source.size)) as BlobPart])
      if (converted?.notNative) this.notice = `This OpenDocument file is saved as a Word document: ${converted.notNative}`
      if (converted) zip = await ZipArchive.open(new BlobSource(converted.file))
    }
    this.lost = converted?.lost
    let from: OpenResult['from'] = mail?.from
    // Apple Pages / Keynote / Numbers: converted to a Word document / PowerPoint presentation / Excel workbook, shown read-only
    if (isIworkZip(zip)) ({ zip, from } = await openIwork(zip))
    else if (isLegacyIwork(zip)) throw new Error('iWork ’09 (and older) Pages, Keynote and Numbers files are not supported')
    // Microsoft Visio drawings: converted to a PowerPoint presentation (a slide per page), shown read-only
    else if (isVisioZip(zip)) ({ zip, from } = await openVisio(zip))
    let pkg = (this.pkg = new OpcPackage(zip))
    this.fileName = name
    this.turnPhotos = !drawsStored({ imported, from, converted: converted?.format })
    this.builtHere = !!(imported || from)
    const main = await pkg.mainPart()
    await pkg.assertXml(main.path, main.kind === 'docx' ? ZIP_LIMITS.body : undefined)
    this.kind = main.kind
    // (a workbook, a presentation: a copy that joins a room opens a snapshot of it, see `OpcPackage.ownOrder`)
    pkg.ownOrder = main.kind !== 'docx'
    const flavor = await pkg.flavor()
    const res: OpenResult = {
      kind: main.kind, name, size, ...(start?.anew ? { readAnew: true as const } : {}), ...(imported === 'markdown' && this.plainText !== null && RAW_HTML.test(this.plainText) ? { readHtml: true as const } : {}), ...((imported === 'markdown' || imported === 'html') && this.plainText !== null && UML_BLOCK.test(this.plainText) ? { umlBlocks: true as const } : {}), ...(start?.dates ? { dateColumns: start.dates.byOrder ? ('order' as const) : ('file' as const) } : {}), ...(from ? { from } : {}), ...(imported ? { imported } : {}), ...(undrawn ? { undrawn } : {}), ...says, ...(language !== undefined ? { language } : {}), ...(converted ? { converted: converted.format } : {}),
      ...(this.odt ? { ext: 'odt' } : flavor ? { ext: flavor.ext } : {}),
      ...(encrypted ? { encrypted } : {}),
      ...(mail ? { mail: mail.info } : {}),
    }
    if (main.kind === 'docx') {
      // (files embedded in its text become part of it, as in Word: the document is the one with them)
      if (await hasChunks(pkg, main.path)) {
        const read = await withChunks(pkg, main.path)
        this.pkg = pkg = read.pkg
        if (read.notes.length) this.notice = [this.notice, ...read.notes].filter(Boolean).join('\n')
      }
      this.docx = await DocxDocument.open(pkg, main.path)
      this.docx.markdown = this.markdown
      if (this.docx.protection) res.protection = this.docx.protection
      if (this.docx.trackRevisions && !this.odt) res.trackRevisions = true
    }
    else if (main.kind === 'xlsx') {
      const wb = (this.xlsx = await XlsxWorkbook.open(pkg, main.path))
      wb.onValues = (p) => this.emit('xlsx:progress', p)
      if (imp) {
        wb.loaders.set(wb.sheets[0].path, (d, report) => loadDelimited(d, imp, report).then(() => void (wb.form = d.form)))
      }
      res.xlsx = wb.meta()
    }
    else res.pptx = (this.pptx = await PptxPresentation.open(pkg, main.path)).meta
    if (await pkg.signed()) {
      res.signed = true
      pkg.onUnsigned = () => this.warn('The digital signature is not in the saved file: it was for the file as it was before the changes', { unsigned: true })
    }
    // comment changes (also those made by edits, like rows deleted) reach the views
    this.comments()
    return res
  }

  private writes: Promise<unknown> = Promise.resolve()

  call<M extends keyof Methods>(method: M, args: unknown[]): Promise<unknown> {
    // document writes run one at a time, in call order: they await internally (list / style
    // parts, sheet loading) and a later edit reads state (paragraph locations…) the previous one sets
    if (!WRITES.has(method)) return this.dispatch(method, args)
    // (pages wait their turn too: a cancel heard meanwhile counts, so what had been given up by now is kept)
    if (method === 'pages.svg') args = [args[0], this.pagesGiven]
    const run = this.writes.then(async () => {
      // (a change of a slide may move the shape a comment is on, or take it away: where it was is known then)
      const slides = /^(collab\.)?pptx\./.test(method) ? this.pptx?.comments : undefined
      if (slides?.unsettled) await slides.settle()
      const done = await this.dispatch(method, args)
      await slides?.settle()
      return done
    })
    this.writes = run.catch(() => {})
    return run
  }

  private async dispatch<M extends keyof Methods>(method: M, args: unknown[]): Promise<unknown> {
    switch (method) {
      case 'open':
        return this.open(args[0] as DocSource, args[1] as OpenParams)
      case 'part':
        return this.need(this.pkg).blob(args[0] as string)
      case 'props':
        return this.pkg ? coreProps(this.pkg) : {}
      case 'plain.source':
        return this.plainText
      case 'text.reread':
        return reread(args[0] as string, args[1] as string)
      case 'plain.original':
        return this.original
      case 'plain.file':
        return this.textFile
      case 'pdf.read': {
        const pdf = this.need(this.pdfFile)
        const [a, b] = args as [number, number]
        if (!Number.isFinite(a) || !Number.isFinite(b)) throw new Error('Invalid range')
        const start = Math.max(0, Math.min(pdf.size, Math.floor(a)))
        return pdf.read(start, Math.max(0, Math.min(pdf.size, Math.ceil(b)) - start))
      }
      case 'mail.attachment': {
        const a = this.mail?.attachments[args[0] as number]
        const data = a?.data ?? a?.file?.write()
        if (!a || !data) throw new Error('No such attachment')
        return new Blob([data as BlobPart], { type: a.type || 'application/octet-stream' })
      }
      case 'docx.start': {
        const doc = this.need(this.docx)
        try {
          await doc.stream({
            signal: this.abort.signal,
            onBlocks: (b) => this.emit('docx:blocks', b),
            onMeta: (m) => this.emit('docx:meta', m),
            onProgress: (loaded, total) => this.emit('progress', { phase: 'parse', loaded, total }),
          })
          if (this.notice) this.warn(this.notice)
          this.emit('docx:done', {})
        } catch (e) {
          this.emit('docx:done', { error: readable(e).message })
        }
        return
      }
      case 'docx.edit':
        if (this.odt && JSON.stringify((args[0] as EditOp).list).includes('"tc":')) this.warn('Tracked changes cannot be saved in an OpenDocument file: accept or reject them before saving')
        return applyEdit(this.need(this.docx), args[0] as EditOp)
      case 'docx.table':
        return applyTable(this.need(this.docx), args[0] as TableOp)
      case 'docx.image':
        return addImage(this.need(this.docx), new Uint8Array(args[0] as ArrayBuffer), args[1] as string, args[2] ? new Uint8Array(args[2] as ArrayBuffer) : undefined)
      case 'docx.link':
        return addLink(this.need(this.docx), args[0] as string)
      case 'docx.style':
        return ensureStyle(this.need(this.docx), args[0] as CanonStyle)
      case 'docx.styleSet':
        return setStyleLook(this.need(this.docx), args[0] as string, args[1] as StyleLook)
      // (with what a save writes into every section: the view shows each of them so)
      case 'docx.page': {
        this.notInOdt('The page setup')
        const doc = this.need(this.docx)
        return setPage(doc, args[0] as PageSet).then((res) => ({ ...res, sects: sectionSetups(doc) }))
      }
      case 'docx.hf': {
        this.notInOdt('Headers and footers')
        const doc = this.need(this.docx)
        return setHeaderFooter(doc, args[0] as HFSet).then((res) => ({ ...res, sects: sectionSetups(doc) }))
      }
      case 'docx.settle':
        return settleChanges(this.need(this.docx), args[0] as string, args[1] as boolean | null, args[2] as boolean | undefined)
      case 'docx.changes':
        return changesLeft(this.need(this.docx), args[0] as boolean)
      case 'docx.notes': {
        const doc = this.need(this.docx)
        const marks = args[0] === true
        return { foot: await doc.notes('foot', marks), end: await doc.notes('end', marks) }
      }
      case 'docx.convert':
        return convertParas(this.need(this.docx), args[0] as ParaSpec[], args[1] as boolean | undefined)
      case 'comments.list': {
        const store = this.comments()
        // (nothing to wait for: answered at once, a change made next is not later for it)
        if (this.pptx?.comments.unsettled) await this.pptx.comments.settle()
        return store.list().map((c) => store.said(c))
      }
      case 'comments.set':
      case 'xlsx.comment': {
        const id = args[0] as string
        if (this.xlsx) refuseLongComment(this.xlsx.comments.list(), id, args[1])
        const c = args[1] === null ? null : checkedComment(args[1])
        // (the comment is the one named: by the id it is kept under, which a format may make from the one given)
        if (args[1] !== null && (!c || this.comments().key(c.id) !== this.comments().key(id))) throw new Error('Invalid comment')
        if (method === 'xlsx.comment') return this.withHistory(this.xed().setComment(id, c, false, args[2] === true))
        const store = this.comments()
        const at = this.pptx && c?.at && 'slide' in c.at ? c.at : undefined
        if (at?.on) this.pptx!.comments.seen({ ...at, on: at.on })
        // (at once: what asks next whether the document changed sees it)
        const prev = store.put(id, c, args[2] === true)
        const was = prev && store.said(prev)
        // (what the views are told of a comment on a shape is where that shape is)
        if (this.pptx) await this.pptx.comments.settle(at?.on && at.slide)
        return was
      }
      case 'save':
        return this.save(args[0] as 'docx' | undefined, args[1] as SaveMark | undefined).catch((e: unknown) => {
          throw readable(e, 'save')
        })
      case 'dirty':
        return this.pdfFile ? false : this.docx ? this.docx.dirty : this.xlsxEd ? this.xlsxEd.dirty : this.pptx ? this.pptx.dirty : this.need(this.pkg).dirty
      case 'xlsx.load': {
        const wb = this.need(this.xlsx)
        void wb.loadSheet(
          args[0] as number,
          (p) => this.emit('xlsx:progress', p),
          (phase, loaded, total) => this.emit('progress', { phase, loaded, total }),
        )
        return
      }
      case 'xlsx.set': {
        // what a person types where a list says which values a cell takes, and a pasted text that would reach what is
        // below a filtered list: refused before anything changes
        const asked = args[2] as SetOptions | undefined
        const no = (asked?.validate || asked?.around) && (await this.xed().refused(args[0] as number, args[1] as CellInput[], args[2] as SetOptions | undefined))
        if (no) throw new Error(no.title ? `${no.title}: ${no.message}` : no.message)
        const sheet = args[0] as number
        const grows = asked?.grow ? await this.xed().growthOfInputs(sheet, args[1] as CellInput[]) : undefined
        const res = await this.grown(sheet, await this.xed().setCells(sheet, args[1] as CellInput[], asked), grows)
        // (only now that the entry is written: a refused one has thrown, and nothing follows it)
        return this.withHistory(asked?.addRow ? ((await this.addRow(sheet, asked.addRow, res)) as XlsxEditResult) : res)
      }
      case 'xlsx.refused':
        return this.xed().refused(args[0] as number, args[1] as CellInput[], args[2] as SetOptions | undefined)
      case 'xlsx.vet':
        return this.xed().vet(args[0] as number, args[1] as SheetOp[])
      case 'xlsx.listValues':
        return this.xed().listValues(args[0] as number, args[1] as number, args[2] as number, signsOf(args[3]))
      case 'xlsx.copy':
        return this.xed().copy(args[0] as number, args[1] as Range, args[2] as boolean | undefined, signsOf(args[3]), args[4] as boolean | undefined)
      case 'xlsx.checks':
        return this.xed().checks(args[0] as number, args[1] as Range[])
      case 'xlsx.formatOf':
        return this.xed().formatOf(args[0] as number, args[1] as Range)
      case 'xlsx.formats':
        return this.xed().formats(args[0] as number, args[1] as Range)
      case 'xlsx.region':
        return this.xed().region(args[0] as number, args[1] as Range)
      case 'xlsx.filterValues':
        return this.xed().filterValues(args[0] as number, args[1] as number, signsOf(args[2]))
      case 'xlsx.format':
        return this.withHistory(this.xed().formatAll(args[0] as number, args[1] as Range | Range[], args[2] as FmtPatch))
      case 'xlsx.sheetOp':
        return this.withHistory(this.sheetOp(args[0] as number, args[1] as SheetOp))
      case 'xlsx.sheetOps':
        return this.withHistory(this.xed().sheetOps(args[1] as SheetOp[], (op) => this.sheetOp(args[0] as number, op)))
      case 'xlsx.tableOps':
        return this.xed().tableOps(args[0] as number, args[1] as { r: number; c: number }, args[2] as (PastedSheetCell | null)[][], args[3] as SetOptions)
      case 'xlsx.pasteTable':
        return this.withHistory(this.xed().tableOps(args[0] as number, args[1] as { r: number; c: number }, args[2] as (PastedSheetCell | null)[][], args[3] as SetOptions).then((ops) => this.xed().sheetOps(ops, (op) => this.sheetOp(args[0] as number, op), (op) => op.op === 'merge')))
      case 'xlsx.tableRow':
        return this.xed().tableRow(args[0] as number, args[1] as string)
      case 'xlsx.addRow':
        return this.withHistory(this.addRow(args[0] as number, args[1] as string, null))
      case 'xlsx.replace':
        return this.withHistory(this.xed().replace(args[0] as number, args[1] as string, args[2] as string, args[3] as FindOptions, args[4] as { r: number; c: number } | undefined))
      case 'xlsx.bookOp':
        checkSheetName(args[0] as BookOp)
        return this.withHistory(this.xed().bookOp(args[0] as BookOp))
      case 'xlsx.import': {
        const p = (args[2] ?? {}) as { name?: string; sep?: string; residentCells?: number; pageRows?: number; encoding?: string; dateOrder?: DelimitedImport['dateOrder'] }
        const source = await ungzipped(await openSource(args[1] as DocSource, { signal: this.abort.signal }))
        return this.withHistory(await this.xed().importText(args[0] as number, { source, sep: p.sep, budget: p.residentCells, pageRows: p.pageRows, encoding: p.encoding, dateOrder: p.dateOrder, onWarning: (text) => this.emit('warning', { text }) }, p.name))
      }
      case 'xlsx.undo':
        return this.withHistory(this.xed().recompute(this.xed().undo(args[0] as number | undefined)))
      case 'xlsx.redo':
        return this.withHistory(this.xed().recompute(this.xed().redo()))
      case 'collab.xlsx.apply':
        return this.xc().apply(args[0] as XOp, args[1] as ApplyKind | undefined, args[2] as boolean | undefined)
      case 'collab.xlsx.vet':
        return this.xc().vet(args[0] as XOp)
      case 'collab.xlsx.fields': {
        const p = (args[1] ?? {}) as { name?: string; sep?: string; encoding?: string; dateOrder?: DelimitedImport['dateOrder'] }
        const source = await ungzipped(await openSource(args[0] as DocSource, { signal: this.abort.signal }))
        return readFields({ source, sep: p.sep, encoding: p.encoding, dateOrder: p.dateOrder, date1904: this.xlsx?.date1904, onWarning: (text) => this.emit('warning', { text }) }, p.name, this.xlsx?.styles.digit)
      }
      case 'collab.xlsx.holds':
        return this.xc().holds(args[0] as XOp)
      case 'collab.xlsx.results':
        return this.xc().results(args[0] as XOp[])
      case 'collab.xlsx.whole':
        return this.xc().whole(args[0] as string[], args[1] as 'prev' | 'next', args[2] as string | undefined, args[3] as string | undefined)
      case 'collab.xlsx.lost':
        return this.xc().lost(args[0] as string[])
      case 'collab.xlsx.records':
        return this.xc().records(args[0] as string[])
      case 'collab.xlsx.sequenced':
        return this.xc().sequenced(args[0] as number[])
      case 'fonts.set':
        this.fonts = new FontBook(args[0] as FontSource[], { shaper: this.shaper, ...(this.readFont ? { fetch: this.readFont } : {}), onError: (e, src) => this.emit('font:error', { family: src.family, message: e.message }) })
        return
      case 'fonts.measure':
        return this.measure(args[0] as TextSpec[])
      case 'pdf':
        return this.pdf((args[0] ?? {}) as PdfExport)
      case 'pages.svg':
        return this.svgPages((args[0] ?? {}) as PdfExport & { pdf?: boolean }, args[1] as number)
      case 'pages.cancel':
        return void this.pagesGiven++
      case 'pages':
        return toPortable(await this.pages((args[0] ?? {}) as PdfExport))
      case 'pptx.svg':
        return pageToSvg(await this.slidePage(await this.need(this.pptx).slide(args[0] as number)))
      case 'xlsx.svg': {
        const page = (args[1] as number | undefined) ?? 0
        const { pages, count } = await workbookPages(this.need(this.xlsx), [args[0] as number], this.sheetDrawOptions(), (i) => i === page)
        if (!pages.length) throw new Error(`No page #${page}: the sheet is printed on ${count}`)
        return pageToSvg(pages[0])
      }
      case 'collab.xlsx.revert':
        return this.xc().revert(args[0] as number)
      case 'collab.pptx.apply':
        return (this.pcollab ??= new PptxCollabWorker(this.need(this.pptx))).apply(args[0] as POp)
      case 'collab.pptx.revert':
        return (this.pcollab ??= new PptxCollabWorker(this.need(this.pptx))).revert(args[0] as number)
      case 'collab.pptx.keep':
        this.need(this.pptx).keepDeleted = args[0] as boolean
        return
      case 'collab.digest':
        return this.xlsx ? xlsxDigest(this.xed()) : this.pptx ? pptxDigest(this.pptx) : this.docx ? docxDigest(this.docx) : null
      case 'collab.docx.places':
        return docxPlaces(this.need(this.docx))
      case 'xlsx.block':
        return this.need(this.xlsx).block(args[0] as number, args[1] as number, args[2] as number, args[3] ? 'whole' : true, signsOf(args[4]), args[5] === true)
      case 'xlsx.cell':
        // (the formula of a hidden cell does not leave the worker)
        return this.need(this.xlsx).cell(args[0] as number, args[1] as number, args[2] as number).then((d) => (d?.hidden ? { ...d, value: '', formula: undefined } : d))
      case 'xlsx.unlocked': {
        const wb = this.need(this.xlsx)
        const d = wb.sheetsData.get(args[0] as number)
        return d?.done ? wb.unlocked(args[0] as number, d) : undefined
      }
      case 'xlsx.hrefs':
        return this.need(this.xlsx).hrefs(args[0] as number, args[1] as number, args[2] as number)
      case 'xlsx.stats':
        return this.need(this.xlsx).stats(args[0] as number, args[1] as Range | Range[], undefined, { at: args[2] as { r: number; c: number } | undefined, signs: signsOf(args[3]) })
      case 'xlsx.figures':
        return this.need(this.xlsx).figures(args[0] as number, args[1] as { r: number; c: number }, args[2] as RangeStats, signsOf(args[3]))
      case 'xlsx.names':
        return this.need(this.xlsx).bookNames(args[0] as number)
      case 'xlsx.nameOf':
        return nameOf(this.need(this.xlsx), args[0] as number, args[1] as Range)
      case 'xlsx.placeOf': {
        const at = args[2] as { r: number; c: number }
        return placeOfText(this.need(this.xlsx), args[0] as number, args[1] as string, at.r, at.c)
      }
      case 'xlsx.fillTarget':
        return this.need(this.xlsx).fillTarget(args[0] as number, args[1] as Range)
      case 'xlsx.totals':
        return this.need(this.xlsx).totals(args[0] as number, args[1] as Range, args[2] as boolean | undefined)
      case 'xlsx.noteBoxes': {
        const wb = this.need(this.xlsx)
        const at = wb.sheets[args[0] as number]
        return at ? noteBoxes(wb.pkg, wb.comments, at.path) : []
      }
      case 'xlsx.sparklines':
        return readSparklines(this.need(this.xlsx), args[0] as number)
      case 'xlsx.drawings':
        return readSheetDrawings(this.need(this.xlsx), args[0] as number, signsOf(args[1]))
      case 'xlsx.tabColors':
        return this.need(this.xlsx).tabColors(args[0] as string[])
      case 'xlsx.outline':
        return this.need(this.xlsx).outline(args[0] as number)
      case 'xlsx.chartSheet':
        return readChartSheet(this.need(this.xlsx), args[0] as string)
      case 'xlsx.find':
        return (await this.need(this.xlsx).find(args[0] as number, args[1] as string, args[2] as FindOptions, { first: true })).matches
      case 'xlsx.findPart':
        return this.need(this.xlsx).find(args[0] as number, args[1] as string, args[2] as FindOptions, args[3] as FindPart)
      case 'xlsx.text':
        return this.need(this.xlsx).text(args[0] as number, args[1] as string, args[2] as number | undefined, signsOf(args[3]))
      case 'pptx.setText':
        return this.need(this.pptx).setText(args[0] as number, args[1] as number, args[2] as PParaSpec[], args[3] as [number, number] | undefined, !!args[4], args[5] as TextSize | undefined)
      case 'pptx.shapes':
        return shapeOps(this.need(this.pptx), args[0] as number, args[1] as ShapeOp[])
      case 'pptx.layouts':
        return layoutsOf(this.need(this.pptx), this.need(this.pptx).meta.slides[args[0] as number]?.path)
      case 'pptx.copy':
        return copyShapes(this.need(this.pptx), args[0] as number, args[1] as number[])
      case 'pptx.slides':
        return slideOp(this.need(this.pptx), args[0] as SlideOp)
      case 'pptx.image':
        return addSlideImage(this.need(this.pptx), args[0] as number, new Uint8Array(args[1] as ArrayBuffer), args[2] as string, args[3] ? new Uint8Array(args[3] as ArrayBuffer) : undefined)
      case 'pptx.slide':
        return this.need(this.pptx).slide(args[0] as number).catch((e: unknown) => {
          throw readable(e)
        })
      case 'pptx.titles':
        return this.need(this.pptx).titles()
      case 'pptx.undo':
        return undoShapes(this.need(this.pptx), !!args[0])
      case 'pptx.history': {
        const pres = this.need(this.pptx)
        return { undo: pres.undoStack.length, redo: pres.redoStack.length }
      }
      case 'pptx.stamp':
        return 0
      case 'pptx.entered':
        return this.need(this.pptx).enteredAt
      case 'pptx.forget':
        return this.need(this.pptx).forgetText()
    }
    throw new Error(`Unknown method ${String(method)}`)
  }

  /**
   * A shaping engine for the text `fonts.measure` cannot lay out from the font tables alone (Arabic, the Indic
   * scripts…): set before `fonts.set`. A function does not cross to a worker, so this is for an engine that runs
   * where its host does (a server, `worker: false`); in a browser's worker such text is said not to be exact.
   */
  shaper?: Shaper
  /**
   * Reads a font file `fonts.set` names by a string (default: `fetch`): on a server, a path read from the disk. Set
   * before `fonts.set`, on an engine that runs where its host does.
   */
  readFont?: (src: string) => Promise<ArrayBuffer | Uint8Array>
  /**
   * Writes the PDF file of `pdf` instead of the library's writer (a PDF library of the host's own: PDF/A, signing…):
   * given the pages of drawing commands and the file's details. Set on an engine that runs where its host does; in a
   * browser's worker, the host takes the pages with `pages` and runs its backend on its side.
   */
  pdfBackend?: (pages: Page[], info: PdfOptions) => Promise<Uint8Array | Blob> | Uint8Array | Blob
  /** the font files of `fonts.set` */
  private fonts = new FontBook([])

  private async measure(texts: TextSpec[]): Promise<MeasuredText[]> {
    const out: MeasuredText[] = []
    for (const t of texts) {
      const m = await this.fonts.measure(t)
      out.push({ ...m, pieces: m.pieces.map(({ from, to, family, width }) => ({ from, to, family, width })) })
    }
    return out
  }

  /** a slide laid out as a page, its text in the font files of `fonts.set` */
  private slidePage(slide: SlideModel, share?: SlideShare, fonts = this.fonts): Promise<Page> {
    const pkg = this.need(this.pkg)
    return slidePage(slide, {
      fonts,
      part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null),
      onWarning: (text) => this.warn(text),
      ...(share ? { share } : {}),
    })
  }

  /** what of the file is not in the one it was converted to (see `Converted.lost`) */
  private lost?: string
  private warned = new Set<string>()
  /** the package was built here from a file that is no Office document: the language in its styles is none of that file's */
  private builtHere = false
  /** the name the open file was given (`&F` of a sheet's header or footer) */
  private fileName?: string

  /** a warning told once per document */
  private warn(text: string, more: { unsigned?: true } = {}) {
    if (this.warned.has(text)) return
    this.warned.add(text)
    this.emit('warning', { text, ...more })
  }

  /** how the pages of a sheet are drawn: in the font files of `fonts.set`, their pictures read from the package */
  private sheetDrawOptions(timeZone?: string, fonts = this.fonts): SheetDrawOptions {
    const pkg = this.need(this.pkg)
    return {
      ...(timeZone ? { timeZone } : {}),
      fonts,
      part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null),
      onWarning: (text) => this.warn(text),
      ...(this.fileName ? { file: this.fileName.replace(/^.*[\\/]/, '') } : {}),
    }
  }

  /** a workbook's sheets as pages (#47): the sheets and pages asked for, numbered through */
  private async sheetPages(wb: XlsxWorkbook, opts: PdfExport, fonts: FontBook, paint?: Paint): Promise<Page[]> {
    const all = wb.sheets
    const asked = opts.sheets ?? 'all'
    if (asked !== 'all' && asked !== 'active' && !Array.isArray(asked)) throw new Error('`sheets` is a list of sheet indices, \'active\' or \'all\'')
    // (chart sheets are not worksheets: a workbook of them alone has none to print)
    if (!all.length) throw new Error('The workbook has no worksheets to print: its chart sheets are not printed')
    if (opts.pages !== undefined && !Array.isArray(opts.pages)) throw new Error('`pages` is a list of page numbers counted from 0')
    if (Array.isArray(asked)) for (const i of asked) if (!all[i]) throw new Error(`No sheet #${i}`)
    // hidden sheets only when asked for, even when named, as hidden slides
    const which = asked === 'active' ? [wb.active ?? all.findIndex((s) => !s.hidden)] : (asked === 'all' ? all.map((s) => s.index) : asked).filter((i) => i >= 0 && (opts.hidden || !all[i].hidden))
    if (!which.length || which[0] < 0) throw new Error(Array.isArray(asked) && asked.length ? 'Every sheet asked for is hidden: ask for them with `hidden: true`' : Array.isArray(asked) ? 'No sheets were asked for' : 'Every sheet is hidden: ask for them with `hidden: true`')
    if (opts.pages) {
      if (!opts.pages.length) throw new Error('No pages were asked for')
      for (const p of opts.pages) if (!Number.isInteger(p) || p < 0) throw new Error(`No page ${p}: pages are counted from 0`)
    }
    const wanted = opts.pages ? new Set(opts.pages) : undefined
    const { pages, count } = await workbookPages(wb, [...new Set(which)], { ...this.sheetDrawOptions(opts.timeZone, fonts), signs: signsOf(opts.shown), ...(opts.showFormulas !== undefined ? { showFormulas: opts.showFormulas } : {}), ...(paint ? { between: paint.between } : {}) }, wanted || paint ? (i, held) => (!wanted || wanted.has(i)) && (!paint || paint.take(held)) : undefined)
    if (paint) paint.total = wanted ? wanted.size : count
    if (wanted) for (const p of wanted) if (p >= count) throw new Error(`No page ${p + 1}: the sheets are printed on ${count}`)
    // nothing to print (empty sheets): one empty page, as a printer gives
    if (!count) {
      this.warn('The sheets have nothing to print: the PDF has one empty page')
      pages.push({ w: 816, h: 1056, items: [] })
    }
    return pages
  }

  /**
   * the pages of `pdf`: a document's pages (`documentPages`), a workbook's (`sheetPages`), or the slides asked for,
   * their notes pages, links between slides as links between pages
   */
  private async pages(opts: PdfExport, fonts = this.fonts, paint?: Paint, tagged = false): Promise<Page[]> {
    // (a zone the runtime does not know is the request's mistake, whatever the file is)
    if (opts.timeZone !== undefined) opts = { ...opts, timeZone: checkTimeZone(opts.timeZone) }
    if (this.docx) return this.documentPages(opts, fonts, tagged)
    if (this.xlsx) return this.sheetPages(this.xlsx, opts, fonts, paint)
    const pres = this.pptx
    if (!pres) throw new Error('PDF output is written for documents, workbooks and presentations')
    const all = pres.meta.slides
    if (!all.length) throw new Error('The presentation has no slides')
    for (const i of opts.slides ?? []) if (!all[i]) throw new Error(`No slide #${i}`)
    // hidden slides only when asked for, even when named: a list of pages does not show what was hidden
    const which = (opts.slides ?? all.map((s) => s.index)).filter((i) => opts.hidden || !all[i].hidden)
    if (!which.length) throw new Error(opts.slides?.length ? 'Every slide asked for is hidden: ask for them with `hidden: true`' : opts.slides ? 'No slides were asked for' : 'Every slide is hidden: ask for them with `hidden: true`')
    const slides: Page[] = []
    const notes: Page[] = []
    // a link to a slide goes to its page; to one not written, nowhere
    const at = new Map<number, number>()
    if (opts.notes !== 'only') which.forEach((s, k) => at.set(s, k))
    const share = slideShare()
    // (one moment for all of them)
    const now = opts.timeZone ? inTimeZone(new Date(), opts.timeZone) : new Date()
    for (const i of which) {
      const model = await pres.slide(i, now)
      const page = await this.slidePage(model, share, fonts)
      if (opts.notes !== 'only') slides.push({ ...page, items: retarget(page.items, at) })
      if (opts.notes) {
        const np = await notesPage(page, model.notes, { fonts, w: pres.meta.notesW, h: pres.meta.notesH, onWarning: (text) => this.warn(text) })
        // after the slides, a notes page is no second bookmark of its slide's title: the slide's own page has it
        notes.push(opts.notes === 'only' ? np : untitled(np))
      }
    }
    return [...slides, ...notes]
  }

  /** what the PDF says of itself: what the call names, else what the file says (`docProps/core.xml`, a document's language) */
  private async pdfProps(opts: PdfExport): Promise<PdfOptions> {
    const own = this.pkg ? await coreProps(this.pkg) : {}
    const said = {
      title: opts.title || own.title || opts.fallbackTitle,
      author: opts.author || own.author,
      subject: opts.subject || own.subject,
      keywords: opts.keywords || own.keywords,
      lang: cleanLang(opts.lang) || own.lang || (this.docx && !this.builtHere ? cleanLang(this.docx.styles.lang) : undefined),
    }
    return Object.fromEntries(Object.entries(said).filter(([, v]) => v))
  }

  private async pdf(opts: PdfExport): Promise<Blob> {
    return this.pdfFileOf(await this.pages(opts, this.fonts, undefined, this.tags(opts)), opts)
  }

  /** whether a document's PDF says its structure: not for a backend of the host's, which takes plain pages (it may copy or serialize them) */
  private tags(opts: PdfExport): boolean {
    return opts.tagged !== false && !this.pdfBackend
  }

  private async pdfFileOf(pages: Page[], opts: PdfExport, onRefused?: () => void): Promise<Blob> {
    const info: PdfOptions = { ...(await this.pdfProps(opts)), onWarning: (text) => this.warn(text), ...(this.turnPhotos ? { turnPhotos: true } : {}), ...(onRefused ? { onRefused } : {}) }
    const bytes = this.pdfBackend ? await this.pdfBackend(pages, info) : await writePdf(pages, info)
    return bytes instanceof Blob ? (bytes.type ? bytes : new Blob([bytes], { type: 'application/pdf' })) : new Blob([bytes as Uint8Array<ArrayBuffer>], { type: 'application/pdf' })
  }

  /** the canvas that measures text no file serves (none on a server), made when first asked for, its cache kept */
  private measurer?: { measure: PlatformMeasurer | undefined }

  /** how often the pages being drawn were given up (`pages.cancel`) */
  private pagesGiven = 0

  /**
   * `pages.svg`: one layout, with the platform measuring what no file serves. The PDF file is written from these same
   * pages only when font files serve all the text: a browser gives no bytes of its installed fonts.
   */
  private async svgPages(opts: PdfExport & { pdf?: boolean }, given: number): Promise<SvgPages | { pdf: Blob }> {
    const check = () => {
      if (this.pagesGiven !== given) throw new Error('The pages were given up')
    }
    check()
    const { measure } = (this.measurer ??= { measure: canvasMeasurer() })
    let measured = false
    const fonts = this.fonts.forPlatform(measure && ((t) => ((measured = true), measure(t))))
    // a sheet's pages past what a browser can paint are drawn only while a PDF file may still come of them all
    let drawn = 0
    let turn = 0
    const paint: Paint = {
      take: (held) => (drawn < MAX_PAINTED_PAGES && held < MAX_PAINTED_ITEMS && ++drawn > 0) || (!!opts.pdf && !measured && !fonts.unshaped),
      total: 0,
      between: async () => {
        if (++turn % PAGES_A_TURN) return
        // (a turn of the thread, not only of the microtasks: a message is heard there)
        await new Promise((r) => setTimeout(r))
        check()
      },
    }
    // (a PDF file asked for says its structure as `pdf`'s does; the pictures of the pages have no use for it)
    const tagged = !!opts.pdf && this.tags(opts)
    let pages = await this.pages(opts, fonts, paint, tagged)
    if (opts.pdf) {
      const exact = (text: PagesText) =>
        // (text a shaper is needed for reads wrong from the glyphs of a file, as marks without one do: the browser
        // draws it. That is all Hebrew and Arabic, which the file's order and joining alone would not make right)
        !text.builtIn && !text.platform.size && !fonts.unshaped && [...text.files.keys()].every((f) => f.embeddable && !(f.fsType & 0x0200))
      let file = exact(pagesText(pages))
      // (the platform measured text that is on no page: the pages left out are drawn after all)
      if (file && pages.length < paint.total) {
        pages = await this.pages(opts, fonts, { ...paint, take: () => true }, tagged)
        file = exact(pagesText(pages))
      }
      if (file) {
        const pdf = await this.pdfFileOf(pages, opts, () => (file = false))
        if (file) return { pdf }
      }
    }
    const total = Math.max(paint.total, pages.length)
    // (at least one: the empty page of sheets with nothing to print)
    pages = pages.slice(0, Math.max(1, drawn))
    const { files, platform } = pagesText(pages)
    return {
      pages: pages.map((p, i) => ({ w: p.w, h: p.h, svg: pageToSvg(p, { words: true, fontFamily: (f) => files.get(f)!, idPrefix: `p${i}-`, ...(this.turnPhotos ? { turnPhotos: true } : {}) }) })),
      fonts: [...files].map(([f, family]) => ({ family, bytes: f.sfnt(), weight: f.weight, italic: f.italic })),
      platform: [...platform],
      total,
    }
  }

  /**
   * A document's pages for its PDF (#48): laid out by the library, its text in the font files of `fonts.set`. Read
   * again from the file as it would be saved, so the view's own state is not touched.
   */
  private async documentPages(opts: PdfExport, fonts: FontBook, tagged: boolean): Promise<Page[]> {
    const doc = this.need(this.docx)
    const pkg = doc.dirty ? new OpcPackage(await ZipArchive.open(new BlobSource(await saveDocx(doc)))) : this.need(this.pkg)
    const copy = await DocxDocument.open(pkg, doc.mainPath)
    copy.markdown = doc.markdown
    copy.oldTables = doc.oldTables
    const all = await docxPages(await readDocx(copy), {
      fonts,
      part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null),
      onWarning: (text) => this.warn(text),
      ...(opts.timeZone ? { timeZone: opts.timeZone } : {}),
      tagged,
    })
    // (pages the document does not have are the request's mistake: a RangeError)
    for (const i of opts.pages ?? []) if (!all[i]) throw new RangeError(`No page ${i + 1}: the document has ${all.length}`)
    const pages = opts.pages ? pickPages(all, opts.pages) : all
    if (!pages.length) throw new RangeError('No pages were asked for')
    return pages
  }

  /** the comments of the open document */
  private comments(): CommentStore {
    const store = this.docx?.comments ?? this.xlsx?.comments ?? this.pptx?.comments
    if (!store) throw new Error('Document not opened')
    store.onChange ??= (id, c) => this.emit('comment', { id, c: c && store.said(c) })
    return store
  }

  private xcollab?: XlsxCollabWorker
  private pcollab?: PptxCollabWorker
  private xc(): XlsxCollabWorker {
    return (this.xcollab ??= new XlsxCollabWorker(this.xed(), this.need(this.xlsx), (p) => this.emit('xlsx:progress', p)))
  }

  private xed(): XlsxEditor {
    return (this.xlsxEd ??= Object.assign(new XlsxEditor(this.need(this.xlsx)), { onWarning: (text: string) => this.emit('warning', { text }) }))
  }

  /** an edit's result with the undo / redo steps the workbook holds after it */
  /** `res`, and the growth of a table it asks for (a step of Undo after it), as one answer */
  private async grown(sheet: number, res: XlsxEditResult, grows: SheetOp | undefined): Promise<XlsxEditResult> {
    if (!grows) return res
    const more = await this.xed().sheetOp(sheet, grows)
    return more.layout ? { ...joined(res, more), range: res.range } : res
  }

  /** one operation of a sheet, with the growth of the table it asks for */
  private async sheetOp(sheet: number, op: SheetOp): Promise<XlsxEditResult> {
    let grows: SheetOp | undefined
    const growth = async () => void (grows = op.op === 'paste' && op.grow ? await this.xed().growthOfPaste(sheet, op) : undefined)
    // (cells cut are gone from where they were when it is asked what a table takes in)
    if (op.op === 'paste' && op.moved && op.clears) return this.xed().pasteCut(sheet, op, growth).then((res) => this.grown(sheet, res, grows))
    await growth()
    return this.grown(sheet, await this.xed().sheetOp(sheet, op), grows)
  }

  /**
   * The new row `Tab` adds to table `table` (a row of the sheet inserted for it where needed), after `before`: one call,
   * so nothing asked for meanwhile comes between. `before` as it was when the table takes no row.
   */
  private async addRow(sheet: number, table: string, before: XlsxEditResult | null): Promise<XlsxEditResult | null> {
    let res = before
    try {
      const plan = await this.xed().tableRow(sheet, table)
      if (!plan) return res
      const and = (more: XlsxEditResult) => (res = res ? joined(res, more) : more)
      if (plan.insert) and(await this.xed().sheetOp(sheet, { op: 'insertRows', at: plan.at, n: 1 }))
      and(await this.xed().sheetOp(sheet, { op: 'table', table, down: [plan.at, plan.at], rows: [plan.at, plan.at] }))
      return { ...res!, addedRow: plan.at }
    } catch (e) {
      // (the entry is written: what cannot follow it does not take it back)
      if (!res) throw e
      return { ...res, rowRefused: true }
    }
  }

  private async withHistory<T>(edit: T | Promise<T>): Promise<T> {
    let res: T
    try {
      res = await edit
    } catch (e) {
      this.xed().tellFormats(true)
      throw e
    }
    this.xed().tellCircles(res as XlsxEditResult | null)
    this.xed().tellFormats()
    if (res && typeof res === 'object') (res as { history?: { undo: number; redo: number } }).history = this.xed().history
    return res
  }

  private async save(as?: 'docx', mark?: SaveMark): Promise<Blob> {
    // (nothing is edited in a PDF: the file as it is)
    if (this.pdfFile) return new Blob([(await this.pdfFile.read(0, this.pdfFile.size)) as BlobPart], { type: 'application/pdf' })
    // (saved as .odt, the file keeps what was not converted)
    if (this.lost && !(this.odt && as !== 'docx')) this.warn(this.lost)
    // (the .odt writer takes a note or a header part that lost something for a change it cannot write)
    if (this.docx && this.odt && as !== 'docx') return docxToOdt(this.odt, await saveDocx(this.docx, true), (text) => this.warn(text))
    /** says in an Office file that it was changed, when it was: `from` is the save before what is no edit of its own */
    const marked = (file: Blob, from = file) => (mark ? markSaved(file, this.need(this.pkg).zip, mark, from) : file)
    if (this.docx && (this.odt || this.markdown)) {
      // (what ties the text to the Markdown file, or the .odt, is of the editor alone: a Word file has none of it)
      const docx = await saveDocx(this.docx)
      const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(docx)))
      const main = await pkg.text(this.docx.mainPath)
      pkg.setPart(this.docx.mainPath, this.odt ? unmarked(main) : withoutMdMarks(main))
      return marked(await pkg.save(DOCX_MIME), docx)
    }
    if (this.docx) return marked(await saveDocx(this.docx))
    if (this.xlsx) return marked(await this.xed().save())
    if (this.pptx) return marked(await this.pptx.save())
    throw new Error('Saving is not supported for this document yet')
  }

  /** refuses a change that could not be saved in the OpenDocument file, before it is made */
  private notInOdt(what: string) {
    if (!this.odt) return
    const text = `${what} of an OpenDocument file cannot be changed here`
    this.emit('warning', { text })
    throw new Error(text)
  }

  dispose() {
    this.abort.abort()
  }

  /** the document opened, gone: what is read, edited, shared live, saved */
  private forget() {
    this.pkg = this.kind = this.docx = this.xlsx = this.xlsxEd = this.pptx = this.pdfFile = this.xcollab = this.pcollab = undefined
    this.plainText = this.original = this.textFile = this.mail = null
    this.markdown = false
    this.fileName = this.odt = this.notice = this.lost = undefined
    this.warned.clear()
  }

  private need<T>(v: T | undefined): T {
    if (!v) throw new Error(this.kind ? `Operation not available for ${this.kind}` : 'Document not opened')
    return v
  }
}

/** a page without its title: no bookmark of the outline goes to it */
function untitled(page: Page): Page {
  const { title: _title, ...rest } = page
  return rest
}

/** links to slides made links to the pages they are written on (`at`: slide → page); those to no page dropped */
function retarget(items: DrawItem[], at: Map<number, number>): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'group') out.push({ ...it, items: retarget(it.items, at) })
    else if (it.t === 'link' && it.dest) {
      const page = at.get(it.dest.page)
      if (page !== undefined) out.push({ ...it, dest: { ...it.dest, page } })
    } else out.push(it)
  }
  return out
}

/** the blocks a file of this name and text opens as */
async function reread(text: string, name: string): Promise<Block[]> {
  const blocks: Block[] = []
  const engine = new Engine((event, data) => void (event === 'docx:blocks' && blocks.push(...(data as Block[]))))
  await engine.open(new TextEncoder().encode(text), { name, encoding: 'utf-8' })
  await engine.call('docx.start', [])
  return blocks
}
