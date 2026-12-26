import type { DocKind } from '../opc'
import type { DocComment } from '../comments'
import type { PasswordErrorCode } from '../filetype'
import type { PlainFormat } from '../plain'
import type { LegacyFormat } from '../legacy'
import type { MailInfo, MailTexts } from '../mail'
import type { XOp } from '../../collab/xlsx-ops'
import type { POp } from '../../collab/pptx-ops'
import type { PCarried, PptxCollabResult } from '../../collab/pptx-worker'
import type { Carried } from '../../collab/xlsx-worker'
import type { ApplyKind } from '../../collab/session'
import type { CanonStyle, DocxMeta, Block, EditOp, EditResult, HFSet, HFSetResult, PageSet, PageSetResult, ParaSpec, StyleInfo, StyleLook, StyleSetResult, TableOp } from '../docx/types'
import type { BlockOut, BookOp, CellDetail, CellInput, FilterValues, FindMatch, FindOptions, FmtPatch, ListValues, Range, RangeStats, Refused, SetOptions, SheetOp, SheetProgress, WorkbookMeta, XlsxClip, XlsxEditResult } from '../xlsx/types'
import type { SheetDrawing } from '../xlsx/drawings'
import type { PortablePages } from '../draw/portable'
import type { PParaSpec, PresentationMeta, ShapeOp, SlideModel, SlideOp } from '../pptx/types'
import type { FontSource } from '../fonts'
import type { TextMeasure, TextSpec } from '../font/book'

/** a text measured in the font files of `fonts.set`: `TextMeasure` as plain data (its pieces without their font and glyphs) */
export interface MeasuredText extends Omit<TextMeasure, 'pieces'> {
  pieces: { from: number; to: number; family: string; width: number }[]
}

/**
 * What a file opens as: a Word document, an Excel workbook, a PowerPoint presentation (also the files converted to
 * them), or a PDF file, shown as it is (view only: pdf.js, which the host gives the viewer, draws its pages)
 */
export type FileKind = DocKind | 'pdf'

export interface PdfExport {
  /** presentations: the slides written, by index (default all); hidden ones only with `hidden` */
  slides?: number[]
  /** hidden slides (or sheets) are written too (default false: not even when `slides` / `sheets` names them) */
  hidden?: boolean
  /** a workbook: the sheets written, by index, or the active one, or all of them (default all); hidden ones only with `hidden` */
  sheets?: number[] | 'active' | 'all'
  /**
   * a document or a workbook: the pages written, from 0 (default all); a workbook's by their place among all the
   * pages of the sheets written
   */
  pages?: number[]
  /** the document's title in the file's metadata */
  title?: string
  /**
   * the IANA time zone ("Europe/Berlin") the file's dates are written in: DATE and TIME fields, `&D` and `&T` of a
   * sheet's header or footer, automatic dates on slides (default the process's own, usually UTC on a server); an unknown one
   * is a RangeError
   */
  timeZone?: string
  /**
   * notes pages (each slide smaller at the top, its notes under it): `true` after all the slides (as LibreOffice
   * writes them), `'only'` instead of the slides
   */
  notes?: boolean | 'only'
}

/** the pages of `pages.svg`, as pictures a browser paints or prints */
export interface SvgPages {
  /** each page (sizes in px) as an SVG picture, to be set inline in a page: the names inside differ from page to page */
  pages: { w: number; h: number; svg: string }[]
  /** the font files the pages' text is set in, each under the family name the SVG uses for it */
  fonts: { family: string; bytes: Uint8Array; weight: number; italic: boolean }[]
  /** the families of the text no file serves */
  platform: string[]
  /**
   * some text item of the pages has a character of a right-to-left script: the layout has no bidirectional
   * ordering and sets its words from left to right, so these pages read wrong (the viewer prints a table instead)
   */
  rtl: boolean
  /** how many pages there are in all: `pages` holds the first 2,000 of them at most */
  total: number
}

export interface OpenParams {
  name?: string
  headers?: Record<string, string>
  credentials?: RequestCredentials
  /**
   * CSV / TSV: cells kept in memory at a time (default 12 million, about 300 MB); the rows past them are read from
   * the file as they are shown, edited, searched or saved
   */
  residentCells?: number
  /** CSV / TSV: rows read from the file at a time past `residentCells` (default 1024) */
  pageRows?: number
  /**
   * Text files (CSV, TSV, text, Markdown, HTML…): the encoding the bytes are read in (a `TextDecoder` label such as
   * `windows-1258`), instead of the byte order mark, the declared charset or a guess (UTF-8, else Windows-1258 for
   * Vietnamese text, else Windows-1252)
   */
  encoding?: string
  /**
   * The file is source code in this language ("typescript", "py", "c++"…): a text file opens in the code view,
   * colored in it, whatever its name and type say. Without it, the name (main.ts) or MIME type tells a source file.
   */
  language?: string
  /**
   * The password that opens the file (.docx, .xlsx, .pptx encrypted by Office 2007 and later); one that needs none
   * opens as ever. Without it, or with another, `open` fails with an error whose `code` is 'password-required' or
   * 'wrong-password'. It is used to open the file and not kept.
   */
  password?: string
  /** gzip-compressed files (.csv.gz, .svgz): bytes they may unpack to (default: no limit) */
  maxUnpacked?: number
  /**
   * Mail messages (.eml, .msg): the words of the header written into the document ("From", "To"…), and the locale its
   * dates are written in (default: the browser's). The viewer gives its own UI texts.
   */
  mail?: { texts?: Partial<MailTexts>; locale?: string }
}

export interface OpenResult {
  kind: FileKind
  name?: string
  size: number
  /**
   * the file was converted from another format (shown read-only): Apple Pages (as docx), Keynote (as pptx), Numbers
   * (as xlsx), Microsoft Visio (as pptx), a mail message (as docx): Internet message (.eml, .emlx), Outlook item (.msg, .oft)
   */
  from?: 'pages' | 'keynote' | 'numbers' | 'visio' | 'eml' | 'msg'
  /** a mail message (`from` 'eml' / 'msg'): its subject and the attachments `mail.attachment` saves */
  mail?: MailInfo
  /** built from a plain file, editable: CSV / TSV (as xlsx), text / Markdown / HTML (as docx); saving writes the Office format */
  imported?: PlainFormat
  /** a source file (`imported` 'code'): its language ("typescript", "python"…; a hint's own word when the language is not known) */
  language?: string
  /**
   * converted from another format, editable: Word / Excel / PowerPoint 97-2003 (doc, xls, ppt), RTF, OpenDocument
   * (odt, ods, odp); saving writes the Office Open XML file (docx, xlsx, pptx)
   */
  converted?: LegacyFormat
  /** the file was encrypted and opened with its password: what `save` writes is not encrypted, it has no password */
  encrypted?: true
  /**
   * The file is not the plain document of its kind but a variant: with macros (docm, xlsm, pptm), a template (dotx,
   * xltx, potx and their macro forms), a slide show (ppsx, ppsm). Saving keeps it that: this is the extension of the
   * saved file (the macros, which the engine does not read, are kept in it).
   */
  ext?: string
  xlsx?: WorkbookMeta
  pptx?: PresentationMeta
}

export interface Methods {
  open(src: Blob | ArrayBuffer | string, params: OpenParams): OpenResult
  part(path: string): Blob
  /** the text of a plain file opened as a document (Markdown, HTML, diagrams, source code), null otherwise */
  'plain.source'(): string | null
  /** a source file's bytes as they were opened (saved unchanged when its code was not edited), null otherwise */
  'plain.original'(): Blob | null
  /** a mail message's attachment (its index in `OpenResult.mail.attachments`), as a file */
  'mail.attachment'(index: number): Blob
  'docx.start'(): void
  'docx.edit'(op: EditOp): EditResult
  'docx.table'(op: TableOp): EditResult
  'docx.image'(bytes: ArrayBuffer, ext: string): { rid: string; path: string }
  'docx.link'(url: string): string
  /** id of a built-in paragraph style, created in styles.xml when missing */
  'docx.style'(kind: CanonStyle): { id: string; styles: StyleInfo[] }
  /** gives paragraph style `id` a look ("update style to match"); only the document's own styles part is written */
  'docx.styleSet'(id: string, look: StyleLook): StyleSetResult
  /** changes the page setup of every section (size, orientation, margins, columns) */
  'docx.page'(set: PageSet): PageSetResult
  /** changes the headers / footers (text, page numbers, different first page) */
  'docx.hf'(set: HFSet): HFSetResult
  /** the blocks each paragraph converts to with the styles as they are now; `bare`: as it looks outside its table */
  'docx.convert'(specs: ParaSpec[], bare?: boolean): Block[][]
  /** the document's comments (threads: roots and their replies) */
  'comments.list'(): DocComment[]
  /** sets comment `id` (null deletes it; a root's replies are left out of the file with it); returns what it was */
  'comments.set'(id: string, c: DocComment | null): DocComment | null
  /** builds the edited file */
  save(): Blob
  dirty(): boolean
  'xlsx.load'(sheet: number): void
  'xlsx.block'(sheet: number, r0: number, r1: number): BlockOut
  'xlsx.cell'(sheet: number, r: number, c: number): CellDetail | undefined
  /** count and sum of the cells in a range, for the sheet's status bar */
  'xlsx.stats'(sheet: number, range: Range): RangeStats
  /** the last row a double-click on the fill handle fills down to: the neighbouring data's end, else null */
  'xlsx.fillTarget'(sheet: number, range: Range): number | null
  /** the sheet's pictures and charts, where they are anchored */
  'xlsx.drawings'(sheet: number): SheetDrawing[]
  /** cells whose shown value (or formula) contains the text */
  'xlsx.find'(sheet: number, query: string, opts?: FindOptions): FindMatch[]
  /** the sheet as delimited text (the values as shown, a General number with its digits; texts a spreadsheet would run as formulas with a `'` in front), after a byte order mark: `sep` a comma, a semicolon or a tab */
  'xlsx.text'(sheet: number, sep: string, limit?: number): Blob
  /** replaces text in matching cells (or only `at`); null when nothing changed */
  'xlsx.replace'(sheet: number, query: string, by: string, opts?: FindOptions, at?: { r: number; c: number }): XlsxEditResult | null
  /**
   * what was typed into cells; `opts.locale`: the BCP 47 tag numbers were typed in (`1,5` in `de-DE`), a decimal point
   * without one; `opts.validate`: fails, changing nothing, when a cell's list refuses its input (what a person types)
   */
  'xlsx.set'(sheet: number, cells: CellInput[], opts?: SetOptions): XlsxEditResult
  /**
   * the values of the list cell (r, c) takes (its data validation), for a dropdown: typed in the rule, or what the
   * cells it names show (2,000 at most: `capped` past it); none when the cell has no list
   */
  'xlsx.listValues'(sheet: number, r: number, c: number): ListValues
  /**
   * what the lists of the sheet refuse of what would be typed (`xlsx.set` with `validate` asks by itself): the first input that is
   * not a value of its cell's list, where the list stops the others; null when none is refused
   */
  'xlsx.refused'(sheet: number, cells: CellInput[], opts?: SetOptions): Refused | null
  /** the block of filled cells a range is part of (the table around it), and whether its first row reads as a header */
  'xlsx.region'(sheet: number, range: Range): { range: Range; header: boolean }
  /** the cells of a range as they are (values, formulas, formats) for the `paste` sheet operation, and as text for the clipboard; rows not shown yet included */
  'xlsx.copy'(sheet: number, range: Range): XlsxClip
  'xlsx.format'(sheet: number, range: Range, patch: FmtPatch): XlsxEditResult
  'xlsx.sheetOp'(sheet: number, op: SheetOp): XlsxEditResult
  /**
   * the values of a column of the sheet's filter, for its list: the distinct ones the cells show (10,000 at most:
   * `capped` past it) in the rows the other columns let through, and those whose rows are shown
   */
  'xlsx.filterValues'(sheet: number, col: number): FilterValues
  'xlsx.bookOp'(op: BookOp): XlsxEditResult
  /**
   * a new sheet after `after` holding the rows of a delimited text file (CSV / TSV), streamed in when the sheet is
   * loaded; `sep` is detected from the first line when missing, `name` defaults to the file's
   */
  'xlsx.import'(after: number, src: Blob | ArrayBuffer | string, params?: { name?: string; sep?: string; residentCells?: number; pageRows?: number; encoding?: string }): XlsxEditResult
  'xlsx.undo'(): XlsxEditResult | null
  'xlsx.redo'(): XlsxEditResult | null
  'pptx.slide'(index: number): SlideModel
  /** every slide's title placeholder text ('' where there is none), read without laying out the slides */
  'pptx.titles'(): string[]
  /** `cell`: [row, column] of a table cell (`sid` is then the table's graphic frame) */
  /** `step`: the edit is an undo step of its own (the text was just entered), not one with the edit before it of the same text */
  'pptx.setText'(index: number, sid: number, paras: PParaSpec[], cell?: [number, number], step?: boolean): SlideModel
  'pptx.shapes'(index: number, ops: ShapeOp[]): SlideModel
  'pptx.slides'(op: SlideOp): PresentationMeta
  'pptx.image'(index: number, bytes: ArrayBuffer, ext: string): string
  /** undo (or redo) the last edit; `meta` when it changed the slide list */
  'pptx.undo'(redo?: boolean): { index: number; model: SlideModel; meta?: PresentationMeta } | null
  /** how many edits `pptx.undo` can take back, and bring back */
  'pptx.history'(): { undo: number; redo: number }
  /**
   * The font files text is measured in (the list DocViewer's `fonts` takes), instead of any set before. Nothing is
   * fetched until text asks for a file. No document has to be open.
   */
  'fonts.set'(fonts: FontSource[]): void
  /**
   * Each text measured from the font files themselves (glyph widths, kerning, ligatures, line metrics): the same
   * numbers in every browser and on a server. `exact` is false, and `unsure` says why, where a browser would set the
   * text differently or no declared file serves it.
   */
  'fonts.measure'(texts: TextSpec[]): MeasuredText[]
  /**
   * The open document as a PDF file, its text set in the files of `fonts.set` (Helvetica where none serves it):
   * presentations for now (#44). What could not be drawn as it is comes as `warning` events.
   */
  pdf(opts?: PdfExport): Blob
  /**
   * The pages `pdf` would write, for a browser to paint or print: each an SVG picture. Text in a declared font file is
   * written in a family named in `fonts` (register each with FontFace before painting); text no file serves is measured
   * and drawn in the platform's own fonts (`platform` lists their families), or in Helvetica where the engine has no
   * canvas. With `pdf: true`, the PDF file instead when the font files serve all the text and none of it is right to
   * left.
   */
  'pages.svg'(opts?: PdfExport & { pdf?: boolean }): SvgPages | { pdf: Blob }
  /** a slide as an SVG picture, drawn as the PDF draws it */
  'pptx.svg'(index: number): string
  /** a page of a sheet (from 0; the sheet printed alone) as an SVG picture, drawn as the PDF draws it */
  'xlsx.svg'(sheet: number, page?: number): string
  /**
   * The pages `pdf` would write, as drawing commands for a backend of the host's own (see `fromPortable`): font files
   * once, text naming them by index
   */
  pages(opts?: PdfExport): PortablePages
  /** a PDF file's bytes from `start` to `end` (excluded), as pdf.js asks for them */
  'pdf.read'(start: number, end: number): Uint8Array
  /** collaboration (src/collab): a shared XLSX operation, outside the undo history; `rec` reverts it */
  'collab.xlsx.apply'(op: XOp, kind?: ApplyKind): { res: XlsxEditResult | null; rec: number | null; carried?: Carried }
  'collab.xlsx.revert'(rec: number): XlsxEditResult | null
  /** collaboration: these ops (by `rec`) were sequenced by the hub, they are never taken back (see `Adapter.sequenced`) */
  'collab.xlsx.sequenced'(recs: number[]): void
  /** collaboration: a shared PPTX operation (recorded as slide snapshots) */
  'collab.pptx.apply'(op: POp): { res: PptxCollabResult; rec: number | null; carried?: PCarried }
  'collab.pptx.revert'(rec: number): PptxCollabResult
  /**
   * collaboration: a fingerprint (16 hex digits) of the shared document as this copy holds it: equal on every copy that
   * applied the same operations, whatever order it got them in (null: a kind without one). See `Adapter.digest`.
   */
  'collab.digest'(): string | null
  /** paragraph of a DOCX file → the ids of what a save writes where it stood, for those that are not there alone (for a snapshot, see `docxInit`) */
  'collab.docx.places'(): Record<number, number[]>
}

export interface Events {
  progress: { phase: string; loaded: number; total: number }
  'docx:blocks': Block[]
  'docx:meta': DocxMeta
  'docx:done': { error?: string }
  'xlsx:progress': SheetProgress
  /** collaboration: remote (or rebased) XLSX changes applied on this client */
  'collab:xlsx': XlsxEditResult
  /** collaboration: a slide (or the slide list) changed remotely */
  'collab:pptx': PptxCollabResult
  /** the document opened, but not whole: what is missing from it (more columns in a CSV than a sheet holds…) */
  warning: { text: string }
  /** a font file of `fonts.set` could not be fetched or read: text asking for it is measured in the next font of its list */
  'font:error': { family: string; message: string }
  /** a comment was set or deleted (by this client or a collaborator) */
  comment: { id: string; c: DocComment | null }
}

export type Req = { id: number; method: keyof Methods; args: unknown[] }
export type Res = { id: number; ok: true; result: unknown } | { id: number; ok: false; error: string; code?: PasswordErrorCode }
export type Evt = { event: keyof Events; data: unknown }
