import { DocxDocument } from '../docx/parser'
import { addImage, addLink, applyEdit, applyTable, convertParas, docxDigest, docxPlaces, ensureStyle, saveDocx, setHeaderFooter, setPage, setStyleLook } from '../docx/writer'
import type { CanonStyle, EditOp, HFSet, PageSet, ParaSpec, StyleLook, TableOp } from '../docx/types'
import { OpcPackage } from '../opc'
import { PptxPresentation } from '../pptx/parser'
import { BlobSource, BufferSource, openSource, type ByteSource, type DocSource } from '../source'
import { decryptPackage } from '../crypto/office'
import { isPdf, namedPdf } from '../filetype'
import { decodeText, HAS_SOURCE, isMhtml, mayBePlain, mhtmlToHtml, plainFormat, plainToOffice, ungzipped, unpackedName } from '../plain'
import { languageOf, languageOfFile } from '../syntax'
import { knownEncoding } from '../encoding'
import { XlsxWorkbook } from '../xlsx/workbook'
import { XlsxEditor } from '../xlsx/editor'
import { readSheetDrawings } from '../xlsx/drawings'
import { loadDelimited } from '../xlsx/import'
import type { BookOp, CellInput, FindOptions, FmtPatch, Range, SetOptions, SheetOp } from '../xlsx/types'
import type { PParaSpec, ShapeOp, SlideOp } from '../pptx/types'
import { addSlideImage, shapeOps, slideOp, undoShapes } from '../pptx/edit'
import { ZipArchive } from '../zip'
import { isIworkZip, isLegacyIwork, openIwork } from '../iwork'
import { isVisioZip, openVisio } from '../visio'
import { isMsg, mailTextFormat, openMail, type OpenedMail } from '../mail'
import { convertBiff, convertCfb, convertFlatOdf, convertOdfZip, convertRtf, isCfb, legacyFormatOf, type Converted } from '../legacy'
import { XlsxCollabWorker, xlsxDigest } from '../../collab/xlsx-worker'
import type { XOp } from '../../collab/xlsx-ops'
import type { ApplyKind } from '../../collab/session'
import { PptxCollabWorker, pptxDigest } from '../../collab/pptx-worker'
import type { POp } from '../../collab/pptx-ops'
import type { Events, FileKind, MeasuredText, Methods, OpenParams, OpenResult, PdfExport, SvgPages } from './protocol'
import type { FontSource } from '../fonts'
import { FontBook, type TextSpec } from '../font/book'
import type { Font } from '../font/font'
import { canvasMeasurer, type PlatformMeasurer } from '../font/platform'
import { isPlatformFont } from '../draw/types'
import { RTL } from '../draw/glyphs'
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

const WRITES = new Set<string>([
  'comments.set',
  // `docx.convert` only reads, but what it reads (styles, lists) is what the writes before it set
  'docx.edit', 'docx.table', 'docx.image', 'docx.link', 'docx.style', 'docx.styleSet', 'docx.page', 'docx.hf', 'docx.convert', 'save',
  'xlsx.set', 'xlsx.format', 'xlsx.sheetOp', 'xlsx.bookOp', 'xlsx.import', 'xlsx.replace', 'xlsx.undo', 'xlsx.redo', 'collab.xlsx.apply', 'collab.xlsx.revert', 'collab.xlsx.sequenced',
  'pptx.setText', 'pptx.shapes', 'pptx.slides', 'pptx.image', 'pptx.undo', 'collab.pptx.apply', 'collab.pptx.revert',
  // (a fingerprint of the document between two writes, never half-way through one)
  'collab.digest', 'collab.docx.places',
])

type Emit = <K extends keyof Events>(event: K, data: Events[K]) => void

/** pages `pages.svg` answers as pictures, at most: a browser holds each as elements of the page it prints */
const MAX_PAINTED_PAGES = 2000

/** which of the pages a browser is to paint are drawn, and how many there are in all (a sheet's) */
interface Paint {
  take: () => boolean
  total: number
}

/** what the text of pages is set in */
interface PagesText {
  /** each file's name in the pictures: its own, as an installed font or another file may have the file's family */
  files: Map<Font, string>
  /** the families of the text no file serves, painted by the platform */
  platform: Set<string>
  /** some text is in a PDF's built-in font */
  builtIn: boolean
  rtl: boolean
}

function pagesText(pages: Page[]): PagesText {
  const out: PagesText = { files: new Map(), platform: new Set(), builtIn: false, rtl: false }
  const look = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') look(it.items)
      if (it.t !== 'text') continue
      out.rtl ||= RTL.test(it.text)
      if (typeof it.font === 'string') out.builtIn = true
      // (the family the text asked for, as the document names it: the first of the list)
      else if (isPlatformFont(it.font)) out.platform.add(it.font.css.split(',')[0].replace(/["']/g, '').trim())
      else if (!out.files.has(it.font)) out.files.set(it.font, `de-pf${out.files.size}`)
    }
  }
  for (const p of pages) look(p.items)
  return out
}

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
  private original: Blob | null = null
  /** a PDF file: read as the view asks (pdf.js draws it on the main thread) */
  private pdfFile?: ByteSource
  private mail: OpenedMail | null = null

  constructor(private emit: Emit) {}

  async open(src: DocSource, params: OpenParams = {}): Promise<OpenResult> {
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
        encrypted = true
        whole = null
        source = new BufferSource(inside, name)
        first = inside.subarray(0, 4096)
      }
    }
    const head = first[0] === 0x50 && first[1] === 0x4b && !mayBePlain(name) ? null : first
    // Word / Excel / PowerPoint 97-2003, RTF, flat OpenDocument: converted to the Office Open XML file they open as (editable)
    const legacy = head && legacyFormatOf(head)
    let converted: Converted | null = null
    // mail messages: an Outlook item (a compound file) or an Internet message (text), shown read-only as a document
    const mailText = head && !legacy && !params.language?.trim() ? mailTextFormat(name, source.type, head) : null
    let mail: OpenedMail | null = null
    if (legacy || mailText) {
      const bytes = whole ?? (await source.read(0, source.size))
      if (mailText || (legacy === 'cfb' && isMsg(bytes))) mail = await openMail(bytes, mailText ?? 'msg', params.mail?.texts, params.mail?.locale)
      else converted = legacy === 'cfb' ? await convertCfb(bytes) : legacy === 'rtf' ? await convertRtf(bytes) : legacy === 'biff' ? await convertBiff(bytes) : await convertFlatOdf(bytes)
    }
    this.mail = mail
    // CSV / TSV / text / Markdown / HTML / SVG / diagrams / source code: converted to a workbook / document
    const imported = head && !converted && !mail ? plainFormat(name, source.type, head, source.size <= 4096, params.language?.trim() || undefined) : null
    // gzip-compressed (.svgz, .csv.gz): unpacked whole, then read like the file inside
    if (imported) source = await ungzipped(source, params.maxUnpacked)
    // CSV / TSV: an empty workbook whose sheet streams the rows in when it is loaded (the text is never read whole)
    const tabular = imported === 'csv' || imported === 'tsv'
    const bytes = imported && !tabular ? await source.read(0, source.size) : null
    let text = bytes ? decodeText(bytes, source.type, params.encoding, (w) => this.warn(w)) : null
    // a web page saved as one file (MHTML, often named .doc): its HTML
    if (imported === 'html' && text && isMhtml(text)) text = mhtmlToHtml(text)
    // kept for the source view: formats whose text is worth reading next to the document
    this.plainText = imported && HAS_SOURCE.has(imported) ? text : null
    // a source file: its language (the host's hint, else its name, else its type) and its bytes, saved as they are when not edited
    const hint = params.language?.trim()
    const language = imported === 'code' ? (hint ? (languageOf(hint) ?? hint.toLowerCase()) : (languageOfFile(unpackedName(name) ?? name, source.type) ?? '')) : undefined
    this.original = imported === 'code' && bytes ? new Blob([bytes as BlobPart], { type: source.type || 'text/plain' }) : null
    let zip = mail
      ? await ZipArchive.open(new BlobSource(mail.docx))
      : converted
        ? await ZipArchive.open(new BlobSource(converted.file))
        : imported
          ? await ZipArchive.open(new BlobSource(await plainToOffice(text ?? '', imported, name, language)))
          : await ZipArchive.open(source)
    // OpenDocument text / spreadsheet / presentation packages
    if (!converted && !imported && !mail) {
      converted = await convertOdfZip(zip)
      if (converted) zip = await ZipArchive.open(new BlobSource(converted.file))
    }
    let from: OpenResult['from'] = mail?.from
    // Apple Pages / Keynote / Numbers: converted to a Word document / PowerPoint presentation / Excel workbook, shown read-only
    if (isIworkZip(zip)) ({ zip, from } = await openIwork(zip))
    else if (isLegacyIwork(zip)) throw new Error('iWork ’09 (and older) Pages, Keynote and Numbers files are not supported')
    // Microsoft Visio drawings: converted to a PowerPoint presentation (a slide per page), shown read-only
    else if (isVisioZip(zip)) ({ zip, from } = await openVisio(zip))
    const pkg = (this.pkg = new OpcPackage(zip))
    this.fileName = name
    const main = await pkg.mainPart()
    await pkg.assertXml(main.path)
    this.kind = main.kind
    // (a workbook, a presentation: a copy that joins a room opens a snapshot of it, see `OpcPackage.ownOrder`)
    pkg.ownOrder = main.kind !== 'docx'
    const flavor = await pkg.flavor()
    const res: OpenResult = {
      kind: main.kind, name, size, ...(from ? { from } : {}), ...(imported ? { imported } : {}), ...(language !== undefined ? { language } : {}), ...(converted ? { converted: converted.format } : {}),
      ...(flavor ? { ext: flavor.ext } : {}),
      ...(encrypted ? { encrypted } : {}),
      ...(mail ? { mail: mail.info } : {}),
    }
    if (main.kind === 'docx') this.docx = await DocxDocument.open(pkg, main.path)
    else if (main.kind === 'xlsx') {
      const wb = (this.xlsx = await XlsxWorkbook.open(pkg, main.path))
      wb.onValues = (p) => this.emit('xlsx:progress', p)
      if (tabular) {
        const imp = { source, sep: imported === 'tsv' ? '\t' : undefined, budget: params.residentCells, pageRows: params.pageRows, encoding: params.encoding, onWarning: (text: string) => this.emit('warning', { text }) }
        wb.loaders.set(wb.sheets[0].path, (d, report) => loadDelimited(d, imp, report))
      }
      res.xlsx = wb.meta()
    }
    else res.pptx = (this.pptx = await PptxPresentation.open(pkg, main.path)).meta
    // comment changes (also those made by edits, like rows deleted) reach the views
    this.comments()
    return res
  }

  private writes: Promise<unknown> = Promise.resolve()

  call<M extends keyof Methods>(method: M, args: unknown[]): Promise<unknown> {
    // document writes run one at a time, in call order: they await internally (list / style
    // parts, sheet loading) and a later edit reads state (paragraph locations…) the previous one sets
    if (!WRITES.has(method)) return this.dispatch(method, args)
    const run = this.writes.then(() => this.dispatch(method, args))
    this.writes = run.catch(() => {})
    return run
  }

  private async dispatch<M extends keyof Methods>(method: M, args: unknown[]): Promise<unknown> {
    switch (method) {
      case 'open':
        return this.open(args[0] as DocSource, args[1] as OpenParams)
      case 'part':
        return this.need(this.pkg).blob(args[0] as string)
      case 'plain.source':
        return this.plainText
      case 'plain.original':
        return this.original
      case 'pdf.read': {
        const pdf = this.need(this.pdfFile)
        const [a, b] = args as [number, number]
        if (!Number.isFinite(a) || !Number.isFinite(b)) throw new Error('Invalid range')
        const start = Math.max(0, Math.min(pdf.size, Math.floor(a)))
        return pdf.read(start, Math.max(0, Math.min(pdf.size, Math.ceil(b)) - start))
      }
      case 'mail.attachment': {
        const a = this.mail?.attachments[args[0] as number]
        if (!a?.data) throw new Error('No such attachment')
        return new Blob([a.data as BlobPart], { type: a.type || 'application/octet-stream' })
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
          this.emit('docx:done', {})
        } catch (e) {
          this.emit('docx:done', { error: (e as Error).message })
        }
        return
      }
      case 'docx.edit':
        return applyEdit(this.need(this.docx), args[0] as EditOp)
      case 'docx.table':
        return applyTable(this.need(this.docx), args[0] as TableOp)
      case 'docx.image':
        return addImage(this.need(this.docx), new Uint8Array(args[0] as ArrayBuffer), args[1] as string)
      case 'docx.link':
        return addLink(this.need(this.docx), args[0] as string)
      case 'docx.style':
        return ensureStyle(this.need(this.docx), args[0] as CanonStyle)
      case 'docx.styleSet':
        return setStyleLook(this.need(this.docx), args[0] as string, args[1] as StyleLook)
      case 'docx.page':
        return setPage(this.need(this.docx), args[0] as PageSet)
      case 'docx.hf':
        return setHeaderFooter(this.need(this.docx), args[0] as HFSet)
      case 'docx.convert':
        return convertParas(this.need(this.docx), args[0] as ParaSpec[], args[1] as boolean | undefined)
      case 'comments.list':
        return this.comments().list()
      case 'comments.set': {
        const id = args[0] as string
        const c = args[1] === null ? null : checkedComment(args[1])
        // (the comment is the one named: by the id it is kept under, which a format may make from the one given)
        if (args[1] !== null && (!c || this.comments().key(c.id) !== this.comments().key(id))) throw new Error('Invalid comment')
        return this.comments().put(id, c)
      }
      case 'save':
        return this.save()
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
        // what a person types where a list says which values a cell takes: refused before anything changes
        const no = (args[2] as SetOptions | undefined)?.validate && (await this.xed().refused(args[0] as number, args[1] as CellInput[], args[2] as SetOptions | undefined))
        if (no) throw new Error(no.title ? `${no.title}: ${no.message}` : no.message)
        return this.withHistory(this.xed().setCells(args[0] as number, args[1] as CellInput[], args[2] as SetOptions | undefined))
      }
      case 'xlsx.refused':
        return this.xed().refused(args[0] as number, args[1] as CellInput[], args[2] as SetOptions | undefined)
      case 'xlsx.listValues':
        return this.xed().listValues(args[0] as number, args[1] as number, args[2] as number)
      case 'xlsx.copy':
        return this.xed().copy(args[0] as number, args[1] as Range)
      case 'xlsx.region':
        return this.xed().region(args[0] as number, args[1] as Range)
      case 'xlsx.filterValues':
        return this.xed().filterValues(args[0] as number, args[1] as number)
      case 'xlsx.format':
        return this.withHistory(this.xed().format(args[0] as number, args[1] as Range, args[2] as FmtPatch))
      case 'xlsx.sheetOp':
        return this.withHistory(this.xed().sheetOp(args[0] as number, args[1] as SheetOp))
      case 'xlsx.replace':
        return this.withHistory(this.xed().replace(args[0] as number, args[1] as string, args[2] as string, args[3] as FindOptions, args[4] as { r: number; c: number } | undefined))
      case 'xlsx.bookOp':
        return this.withHistory(this.xed().bookOp(args[0] as BookOp))
      case 'xlsx.import': {
        const p = (args[2] ?? {}) as { name?: string; sep?: string; residentCells?: number; pageRows?: number; encoding?: string }
        const source = await ungzipped(await openSource(args[1] as DocSource, { signal: this.abort.signal }))
        return this.withHistory(await this.xed().importText(args[0] as number, { source, sep: p.sep, budget: p.residentCells, pageRows: p.pageRows, encoding: p.encoding, onWarning: (text) => this.emit('warning', { text }) }, p.name))
      }
      case 'xlsx.undo':
        return this.withHistory(this.xed().undo())
      case 'xlsx.redo':
        return this.withHistory(this.xed().redo())
      case 'collab.xlsx.apply':
        return this.xc().apply(args[0] as XOp, args[1] as ApplyKind | undefined)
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
        return this.svgPages((args[0] ?? {}) as PdfExport & { pdf?: boolean })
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
      case 'collab.digest':
        return this.xlsx ? xlsxDigest(this.xed()) : this.pptx ? pptxDigest(this.pptx) : this.docx ? docxDigest(this.docx) : null
      case 'collab.docx.places':
        return docxPlaces(this.need(this.docx))
      case 'xlsx.block':
        return this.need(this.xlsx).block(args[0] as number, args[1] as number, args[2] as number)
      case 'xlsx.cell':
        return this.need(this.xlsx).cell(args[0] as number, args[1] as number, args[2] as number)
      case 'xlsx.stats':
        return this.need(this.xlsx).stats(args[0] as number, args[1] as Range)
      case 'xlsx.fillTarget':
        return this.need(this.xlsx).fillTarget(args[0] as number, args[1] as Range)
      case 'xlsx.drawings':
        return readSheetDrawings(this.need(this.xlsx), args[0] as number)
      case 'xlsx.find':
        return this.need(this.xlsx).find(args[0] as number, args[1] as string, args[2] as FindOptions)
      case 'xlsx.text':
        return this.need(this.xlsx).text(args[0] as number, args[1] as string, args[2] as number | undefined)
      case 'pptx.setText':
        return this.need(this.pptx).setText(args[0] as number, args[1] as number, args[2] as PParaSpec[], args[3] as [number, number] | undefined, !!args[4])
      case 'pptx.shapes':
        return shapeOps(this.need(this.pptx), args[0] as number, args[1] as ShapeOp[])
      case 'pptx.slides':
        return slideOp(this.need(this.pptx), args[0] as SlideOp)
      case 'pptx.image':
        return addSlideImage(this.need(this.pptx), args[0] as number, new Uint8Array(args[1] as ArrayBuffer), args[2] as string)
      case 'pptx.slide':
        return this.need(this.pptx).slide(args[0] as number)
      case 'pptx.titles':
        return this.need(this.pptx).titles()
      case 'pptx.undo':
        return undoShapes(this.need(this.pptx), !!args[0])
      case 'pptx.history': {
        const pres = this.need(this.pptx)
        return { undo: pres.undoStack.length, redo: pres.redoStack.length }
      }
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

  private warned = new Set<string>()
  /** the name the open file was given (`&F` of a sheet's header or footer) */
  private fileName?: string

  /** a warning told once per document */
  private warn(text: string) {
    if (this.warned.has(text)) return
    this.warned.add(text)
    this.emit('warning', { text })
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
    const { pages, count } = await workbookPages(wb, [...new Set(which)], this.sheetDrawOptions(opts.timeZone, fonts), wanted || paint ? (i) => (!wanted || wanted.has(i)) && (!paint || paint.take()) : undefined)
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
  private async pages(opts: PdfExport, fonts = this.fonts, paint?: Paint): Promise<Page[]> {
    // (a zone the runtime does not know is the request's mistake, whatever the file is)
    if (opts.timeZone !== undefined) opts = { ...opts, timeZone: checkTimeZone(opts.timeZone) }
    if (this.docx) return this.documentPages(opts, fonts)
    if (this.xlsx) return this.sheetPages(this.xlsx, opts, fonts, paint)
    const pres = this.pptx
    if (!pres) throw new Error('PDF output is written for documents, workbooks and presentations')
    const all = pres.meta.slides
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

  private async pdf(opts: PdfExport): Promise<Blob> {
    return this.pdfFileOf(await this.pages(opts), opts)
  }

  private async pdfFileOf(pages: Page[], opts: PdfExport, onRefused?: () => void): Promise<Blob> {
    const info: PdfOptions = { ...(opts.title ? { title: opts.title } : {}), onWarning: (text) => this.warn(text), ...(onRefused ? { onRefused } : {}) }
    const bytes = this.pdfBackend ? await this.pdfBackend(pages, info) : await writePdf(pages, info)
    return bytes instanceof Blob ? (bytes.type ? bytes : new Blob([bytes], { type: 'application/pdf' })) : new Blob([bytes as Uint8Array<ArrayBuffer>], { type: 'application/pdf' })
  }

  /** the canvas that measures text no file serves (none on a server), made when first asked for, its cache kept */
  private measurer?: { measure: PlatformMeasurer | undefined }

  /**
   * `pages.svg`: one layout, with the platform measuring what no file serves. The PDF file is written from these same
   * pages only when font files serve all the text: a browser gives no bytes of its installed fonts.
   */
  private async svgPages(opts: PdfExport & { pdf?: boolean }): Promise<SvgPages | { pdf: Blob }> {
    const { measure } = (this.measurer ??= { measure: canvasMeasurer() })
    let measured = false
    const fonts = this.fonts.forPlatform(measure && ((t) => ((measured = true), measure(t))))
    // a sheet's pages past what a browser can paint are drawn only while a PDF file may still come of them all
    let drawn = 0
    const paint: Paint = { take: () => drawn++ < MAX_PAINTED_PAGES || (!!opts.pdf && !measured && !fonts.unshaped), total: 0 }
    let pages = await this.pages(opts, fonts, paint)
    if (opts.pdf) {
      const exact = (text: PagesText) =>
        // (text a shaper is needed for reads wrong from the glyphs of a file, right-to-left words are out of order:
        // the browser draws both)
        !text.builtIn && !text.platform.size && !text.rtl && !fonts.unshaped && [...text.files.keys()].every((f) => f.embeddable && !(f.fsType & 0x0200))
      let file = exact(pagesText(pages))
      // (the platform measured text that is on no page: the pages left out are drawn after all)
      if (file && pages.length < paint.total) {
        pages = await this.pages(opts, fonts)
        file = exact(pagesText(pages))
      }
      if (file) {
        const pdf = await this.pdfFileOf(pages, opts, () => (file = false))
        if (file) return { pdf }
      }
    }
    const total = Math.max(paint.total, pages.length)
    pages = pages.slice(0, MAX_PAINTED_PAGES)
    const { files, platform, rtl } = pagesText(pages)
    return {
      pages: pages.map((p, i) => ({ w: p.w, h: p.h, svg: pageToSvg(p, { words: true, fontFamily: (f) => files.get(f)!, idPrefix: `p${i}-` }) })),
      fonts: [...files].map(([f, family]) => ({ family, bytes: f.sfnt(), weight: f.weight, italic: f.italic })),
      platform: [...platform],
      rtl,
      total,
    }
  }

  /**
   * A document's pages for its PDF (#48): laid out by the library, its text in the font files of `fonts.set`. Read
   * again from the file as it would be saved, so the view's own state is not touched.
   */
  private async documentPages(opts: PdfExport, fonts: FontBook): Promise<Page[]> {
    const doc = this.need(this.docx)
    const pkg = doc.dirty ? new OpcPackage(await ZipArchive.open(new BlobSource(await saveDocx(doc)))) : this.need(this.pkg)
    const copy = await DocxDocument.open(pkg, doc.mainPath)
    const all = await docxPages(await readDocx(copy), {
      fonts,
      part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null),
      onWarning: (text) => this.warn(text),
      ...(opts.timeZone ? { timeZone: opts.timeZone } : {}),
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
    store.onChange ??= (id, c) => this.emit('comment', { id, c })
    return store
  }

  private xcollab?: XlsxCollabWorker
  private pcollab?: PptxCollabWorker
  private xc(): XlsxCollabWorker {
    return (this.xcollab ??= new XlsxCollabWorker(this.xed(), this.need(this.xlsx), (p) => this.emit('xlsx:progress', p)))
  }

  private xed(): XlsxEditor {
    return (this.xlsxEd ??= new XlsxEditor(this.need(this.xlsx)))
  }

  /** an edit's result with the undo / redo steps the workbook holds after it */
  private async withHistory<T>(edit: T | Promise<T>): Promise<T> {
    const res = await edit
    if (res && typeof res === 'object') (res as { history?: { undo: number; redo: number } }).history = this.xed().history
    return res
  }

  private async save(): Promise<Blob> {
    // (nothing is edited in a PDF: the file as it is)
    if (this.pdfFile) return new Blob([(await this.pdfFile.read(0, this.pdfFile.size)) as BlobPart], { type: 'application/pdf' })
    if (this.docx) return saveDocx(this.docx)
    if (this.xlsx) return this.xed().save()
    if (this.pptx) return this.pptx.save()
    throw new Error('Saving is not supported for this document yet')
  }

  dispose() {
    this.abort.abort()
  }

  /** the document opened, gone: what is read, edited, shared live, saved */
  private forget() {
    this.pkg = this.kind = this.docx = this.xlsx = this.xlsxEd = this.pptx = this.pdfFile = this.xcollab = this.pcollab = undefined
    this.plainText = this.original = this.mail = null
    this.fileName = undefined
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
