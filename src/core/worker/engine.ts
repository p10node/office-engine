import { DocxDocument } from '../docx/parser'
import { addImage, addLink, applyEdit, applyTable, convertParas, ensureStyle, saveDocx, setHeaderFooter, setPage, setStyleLook } from '../docx/writer'
import type { CanonStyle, EditOp, HFSet, PageSet, ParaSpec, StyleLook, TableOp } from '../docx/types'
import { OpcPackage } from '../opc'
import { PptxPresentation } from '../pptx/parser'
import { BlobSource, openSource, type ByteSource, type DocSource } from '../source'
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
import { convertBiff, convertCfb, convertFlatOdf, convertOdfZip, convertRtf, legacyFormatOf, type Converted } from '../legacy'
import { XlsxCollabWorker } from '../../collab/xlsx-worker'
import type { XOp } from '../../collab/xlsx-ops'
import { PptxCollabWorker } from '../../collab/pptx-worker'
import type { POp } from '../../collab/pptx-ops'
import type { Events, FileKind, MeasuredText, Methods, OpenParams, OpenResult, PdfExport } from './protocol'
import type { FontSource } from '../fonts'
import { FontBook, type TextSpec } from '../font/book'
import type { Shaper } from '../font/text'
import { checkedComment, type CommentStore } from '../comments'
import { notesPage, slidePage } from '../pptx/draw'
import { writePdf, type PdfOptions } from '../pdf/writer'
import { pageToSvg } from '../draw/svg'
import { toPortable } from '../draw/portable'
import type { DrawItem } from '../draw/types'
import type { Page } from '../draw/types'
import type { SlideModel } from '../pptx/types'

const WRITES = new Set<string>([
  'comments.set',
  // `docx.convert` only reads, but what it reads (styles, lists) is what the writes before it set
  'docx.edit', 'docx.table', 'docx.image', 'docx.link', 'docx.style', 'docx.styleSet', 'docx.page', 'docx.hf', 'docx.convert', 'save',
  'xlsx.set', 'xlsx.format', 'xlsx.sheetOp', 'xlsx.bookOp', 'xlsx.import', 'xlsx.replace', 'xlsx.undo', 'xlsx.redo', 'collab.xlsx.apply', 'collab.xlsx.revert',
  'pptx.setText', 'pptx.shapes', 'pptx.slides', 'pptx.image', 'pptx.undo', 'collab.pptx.apply', 'collab.pptx.revert',
])

type Emit = <K extends keyof Events>(event: K, data: Events[K]) => void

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
    let source = await openSource(src, {
      ...params,
      signal: this.abort.signal,
      onProgress: (loaded, total) => this.emit('progress', { phase: 'download', loaded, total }),
    })
    const name = params.name ?? source.name
    const size = source.size
    // the first bytes say the format, whatever the name says (a real .doc named .docx, a web page named .xls): a ZIP is a package
    const first = source.size ? await source.read(0, Math.min(source.size, 4096)) : new Uint8Array(0)
    // a PDF file: shown as it is, nothing converted or read here (its pages are read where they are drawn)
    if (isPdf(first, namedPdf(name, source.type))) {
      this.kind = 'pdf'
      this.pdfFile = source
      return { kind: 'pdf', name, size }
    }
    const head = first[0] === 0x50 && first[1] === 0x4b && !mayBePlain(name) ? null : first
    // Word / Excel / PowerPoint 97-2003, RTF, flat OpenDocument: converted to the Office Open XML file they open as (editable)
    const legacy = head && legacyFormatOf(head)
    let converted: Converted | null = null
    // mail messages: an Outlook item (a compound file) or an Internet message (text), shown read-only as a document
    const mailText = head && !legacy && !params.language?.trim() ? mailTextFormat(name, source.type, head) : null
    let mail: OpenedMail | null = null
    if (legacy || mailText) {
      const bytes = await source.read(0, source.size)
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
    let text = bytes ? decodeText(bytes, source.type, params.encoding) : null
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
    const main = await pkg.mainPart()
    await pkg.assertXml(main.path)
    this.kind = main.kind
    const flavor = await pkg.flavor()
    const res: OpenResult = {
      kind: main.kind, name, size, ...(from ? { from } : {}), ...(imported ? { imported } : {}), ...(language !== undefined ? { language } : {}), ...(converted ? { converted: converted.format } : {}),
      ...(flavor ? { ext: flavor.ext } : {}),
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
        if (args[1] !== null && (!c || c.id !== id)) throw new Error('Invalid comment')
        return this.comments().set(id, c)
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
        return this.xc().apply(args[0] as XOp)
      case 'fonts.set':
        this.fonts = new FontBook(args[0] as FontSource[], { shaper: this.shaper, ...(this.readFont ? { fetch: this.readFont } : {}), onError: (e, src) => this.emit('font:error', { family: src.family, message: e.message }) })
        return
      case 'fonts.measure':
        return this.measure(args[0] as TextSpec[])
      case 'pdf':
        return this.pdf((args[0] ?? {}) as PdfExport)
      case 'pages':
        return toPortable(await this.pages((args[0] ?? {}) as PdfExport))
      case 'pptx.svg':
        return pageToSvg(await this.slidePage(await this.need(this.pptx).slide(args[0] as number)))
      case 'collab.xlsx.revert':
        return this.xc().revert(args[0] as number)
      case 'collab.pptx.apply':
        return (this.pcollab ??= new PptxCollabWorker(this.need(this.pptx))).apply(args[0] as POp)
      case 'collab.pptx.revert':
        return (this.pcollab ??= new PptxCollabWorker(this.need(this.pptx))).revert(args[0] as number)
      case 'xlsx.block':
        return this.need(this.xlsx).block(args[0] as number, args[1] as number, args[2] as number)
      case 'xlsx.cell':
        return this.need(this.xlsx).cell(args[0] as number, args[1] as number, args[2] as number)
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
  private slidePage(slide: SlideModel): Promise<Page> {
    const pkg = this.need(this.pkg)
    return slidePage(slide, {
      fonts: this.fonts,
      part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null),
      onWarning: (text) => this.warn(text),
    })
  }

  private warned = new Set<string>()

  /** a warning told once per document */
  private warn(text: string) {
    if (this.warned.has(text)) return
    this.warned.add(text)
    this.emit('warning', { text })
  }

  /** the pages of `pdf`: the slides asked for, their notes pages, links between slides as links between pages */
  private async pages(opts: PdfExport): Promise<Page[]> {
    const pres = this.pptx
    if (!pres) throw new Error('PDF output is written for presentations only so far (p10node/office-engine#44)')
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
    for (const i of which) {
      const model = await pres.slide(i)
      const page = await this.slidePage(model)
      if (opts.notes !== 'only') slides.push({ ...page, items: retarget(page.items, at) })
      if (opts.notes) notes.push(await notesPage(page, model.notes, { fonts: this.fonts, w: pres.meta.notesW, h: pres.meta.notesH, onWarning: (text) => this.warn(text) }))
    }
    return [...slides, ...notes]
  }

  private async pdf(opts: PdfExport): Promise<Blob> {
    const pages = await this.pages(opts)
    const info: PdfOptions = { ...(opts.title ? { title: opts.title } : {}), onWarning: (text) => this.warn(text) }
    const bytes = this.pdfBackend ? await this.pdfBackend(pages, info) : await writePdf(pages, info)
    return bytes instanceof Blob ? (bytes.type ? bytes : new Blob([bytes], { type: 'application/pdf' })) : new Blob([bytes as Uint8Array<ArrayBuffer>], { type: 'application/pdf' })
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
    this.warned.clear()
  }

  private need<T>(v: T | undefined): T {
    if (!v) throw new Error(this.kind ? `Operation not available for ${this.kind}` : 'Document not opened')
    return v
  }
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
