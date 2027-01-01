import type { ShownSigns } from '../xlsx/numfmt'
import type { CoreProps, SaveMark } from '../coreprops'
import type { SheetOutline } from '../xlsx/outline'
import type { TextForm } from '../textfile'
import type { DocKind } from '../opc'
import type { DocComment } from '../comments'
import type { PlainFormat } from '../plain'
import type { LegacyFormat } from '../legacy'
import type { MailInfo, MailTexts } from '../mail'
import type { Peer, XOp } from '../../collab/xlsx-ops'
import type { XRec } from '../xlsx/editor'
import type { POp } from '../../collab/pptx-ops'
import type { PCarried, PptxCollabResult } from '../../collab/pptx-worker'
import type { Carried } from '../../collab/xlsx-worker'
import type { FileFields } from '../xlsx/import'
import type { ApplyKind } from '../../collab/session'
import type { CanonStyle, ChangesLeft, DocxMeta, DocxSettled, Block, EditOp, EditResult, HFSet, HFSetResult, PageSet, PageSetResult, ParaSpec, Protection, StyleInfo, StyleLook, StyleSetResult, TableOp } from '../docx/types'
import type { BlockOut, BookName, BookOp, CellDetail, CellFormat, CellInput, FilterValues, FindMatch, FindOptions, FindPart, FindResult, FmtBlock, FmtPatch, ListValues, Range, RangeStats, Refused, Region, SetOptions, SheetOp, SheetProgress, UnlockedRows, WorkbookMeta, XlsxClip, XlsxEditResult, PastedSheetCell } from '../xlsx/types'
import type { TotalAt } from '../xlsx/totals'
import type { NoteBox } from '../xlsx/comments'
import type { SheetDrawing } from '../xlsx/drawings'
import type { SheetSparklines } from '../xlsx/sparkline'
import type { PortablePages } from '../draw/portable'
import type { TextSize } from '../pptx/fit'
import type { ShapeClip, LayoutInfo, PParaSpec, PresentationMeta, ShapeOp, SlideModel, SlideOp } from '../pptx/types'
import type { FontSource } from '../fonts'
import type { TextMeasure, TextSpec } from '../font/book'

/** a plain file as it was opened (see textfile.ts) */
export interface TextFile {
  bytes: Blob
  form: TextForm
}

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
  /** a workbook: every sheet written with its formulas in place of their values, or none (default: as each sheet's view says) */
  showFormulas?: boolean
  /**
   * a document or a workbook: the pages written, from 0 (default all); a workbook's by their place among all the
   * pages of the sheets written
   */
  pages?: number[]
  /**
   * the file's metadata: its title, author, subject, keywords and the language of its text (a tag, "de-DE"). What is
   * not given is what the document says of itself (`docProps/core.xml`; of a Word file, else its default language)
   */
  title?: string
  author?: string
  subject?: string
  keywords?: string
  lang?: string
  /**
   * documents: the PDF says its structure (headings, lists, tables, pictures' descriptions, links, notes) to screen
   * readers, a tagged PDF (default true); false writes the pages only, a smaller file
   */
  tagged?: boolean
  /** a title for a document that has none and none given (a converter's: the file's name) */
  fallbackTitle?: string
  /**
   * the IANA time zone ("Europe/Berlin") the file's dates are written in: DATE and TIME fields, `&D` and `&T` of a
   * sheet's header or footer, automatic dates on slides (default the process's own, usually UTC on a server); an unknown one
   * is a RangeError
   */
  timeZone?: string
  /** a workbook: the signs numbers are written with, and the date a format leaves to the reader (default: as the file writes them) */
  shown?: ShownSigns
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
  /** how many pages there are in all: `pages` holds the first of them, 1,000 at most */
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
   * CSV / TSV: which comes first in dates such as `05/12/2026`, where the file does not say it itself (by a value with a
   * number above 12, by points between the parts, or by semicolons and a decimal comma). Without it such a column stays
   * text. In a room every copy reads the file for itself: give all of them, and the server that compacts it, the same.
   */
  dateOrder?: 'dmy' | 'mdy'
  /**
   * The file is source code in this language ("typescript", "py", "c++"…): a text file opens in the code view,
   * colored in it, whatever its name and type say. Without it, the name (main.ts) or MIME type tells a source file.
   */
  language?: string
  /**
   * The password that opens the file (.docx, .xlsx, .pptx encrypted by Office 2007 and later; .doc, .xls, .ppt); one that needs none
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
  /**
   * OpenDocument files are saved in their own format: what was edited is written into the file itself, the rest of it
   * is kept as it is. Text documents (.odt) only for now; templates (.ott), flat files (.fodt), spreadsheets and
   * presentations are saved as Office files whatever this says. `OpenResult.ext` tells which it is. Default: false.
   */
  nativeOdf?: boolean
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
  /** a CSV / TSV file that opens as another table than before revision 107 of the shared operations (see `CSV_REV`) */
  readAnew?: true
  /** a Markdown file with HTML in it, read as another document before revision 138 (see `MARKDOWN_HTML_REV`) */
  readHtml?: true
  /** a Markdown file with a heading as the text of a list item (`- ## Fruit`), which was an empty item and a heading below it before revision 162 (see `MARKDOWN_ITEM_REV`) */
  itemHeads?: true
  /** a Markdown file that begins with a rule (`---`), whose text down to the next one was front matter, not shown, before revision 164 (see `MARKDOWN_RULE_REV`) */
  firstRule?: true
  /** an HTML file, a Markdown file with HTML in it or a document with a page embedded, that was read as another document before revision 165: it has tags out of place (`<table><td>`, a `</div>` in a cell for one around the table), the foot of a table before its rows, `&copy2024`, a `<q>` (see `MISNESTED_REV`) */
  misnested?: true
  /** a Markdown or HTML file with a block of Mermaid or PlantUML, drawn or not (see `DRAWN_REV`) */
  umlBlocks?: true
  /**
   * A CSV / TSV file with columns read as dates: 'file' where the file itself says how, 'order' where
   * `OpenParams.dateOrder` decided for one of them (see `DATES_REV`)
   */
  dateColumns?: 'file' | 'order'
  /** an SVG or diagram file whose picture could not be drawn: why (the document holds that line and the source) */
  undrawn?: string
  /** a Markdown file: the titles of its links and pictures, by the mark of each (see markdown/titles) */
  titles?: Record<string, string>
  /** a source file (`imported` 'code'): its language ("typescript", "python"…; a hint's own word when the language is not known) */
  language?: string
  /**
   * converted from another format, editable: Word / Excel / PowerPoint 97-2003 (doc, xls, ppt), RTF, OpenDocument
   * (odt, ods, odp); saving writes the Office Open XML file (docx, xlsx, pptx), or the .odt (see `ext`) with `nativeOdf`
   */
  converted?: LegacyFormat
  /** the file was encrypted and opened with its password: what `save` writes is not encrypted, it has no password */
  encrypted?: true
  /**
   * The file is not the plain document of its kind but a variant: with macros (docm, xlsm, pptm), a template (dotx,
   * xltx, potx and their macro forms), a slide show (ppsx, ppsm). Saving keeps it that: this is the extension of the
   * saved file (the macros, which the engine does not read, are kept in it). 'odt': a text document saved as the
   * OpenDocument file it is (`OpenParams.nativeOdf`).
   */
  ext?: string
  /** a Word document that says how it may be changed: the viewer follows it */
  protection?: Protection
  /** a Word document whose changes are to be tracked: the editor opens with tracking on */
  trackRevisions?: true
  /** the file is digitally signed (not checked): a save after a change takes the signatures out */
  signed?: true
  xlsx?: WorkbookMeta
  pptx?: PresentationMeta
}

/** the calls of one format: what a collaboration session has to know each of (see `DOCX_CALLS`) */
export type CallsOf<F extends string> = Extract<keyof Methods, `${F}.${string}`>

export interface Methods {
  open(src: Blob | ArrayBuffer | string, params: OpenParams): OpenResult
  part(path: string): Blob
  /** what the open file says of itself (`docProps/core.xml`); of a file that says nothing, nothing */
  props(): CoreProps
  /** the text of a plain file opened as a document (Markdown, HTML, diagrams, source code), null otherwise */
  'plain.source'(): string | null
  /** a source file's bytes as they were opened, null otherwise */
  'plain.original'(): Blob | null
  /** the blocks a file of this name and text would open as: what a save wrote is checked against the document */
  'text.reread'(text: string, name: string): Block[]
  /** what writing the text of `plain.source` back needs: the file's bytes and their form; null when that is */
  'plain.file'(): TextFile | null
  /** a mail message's attachment (its index in `OpenResult.mail.attachments`), as a file */
  'mail.attachment'(index: number): Blob
  'docx.start'(): void
  'docx.edit'(op: EditOp): EditResult
  'docx.table'(op: TableOp): EditResult
  /** `svg`: the SVG that `bytes` is the raster of, kept beside it */
  'docx.image'(bytes: ArrayBuffer, ext: string, svg?: ArrayBuffer): { rid: string; path: string }
  'docx.link'(url: string): string
  /** id of a built-in paragraph style, created in styles.xml when missing */
  'docx.style'(kind: CanonStyle): { id: string; styles: StyleInfo[]; marks?: Record<string, string> }
  /** gives paragraph style `id` a look ("update style to match"); only the document's own styles part is written */
  'docx.styleSet'(id: string, look: StyleLook): StyleSetResult
  /** changes the page setup of every section (size, orientation, margins, columns) */
  'docx.page'(set: PageSet): PageSetResult
  /** changes the headers / footers (text, page numbers, different first page) */
  'docx.hf'(set: HFSet): HFSetResult
  /**
   * accepts / rejects the tracked changes the editor's model does not have (headers, notes, tables of contents, changes
   * of format), under a name; null takes that back
   */
  'docx.settle'(key: string, accept: boolean | null, same?: boolean): DocxSettled | null
  /** how many tracked changes a save would write, and whether there are some for `docx.settle` to accept / reject */
  'docx.changes'(accept: boolean): ChangesLeft
  /** the blocks each paragraph converts to with the styles as they are now; `bare`: as it looks outside its table */
  'docx.convert'(specs: ParaSpec[], bare?: boolean): Block[][]
  /** the footnotes and endnotes by their w:id, in the order of their references; `marks`: each starts with its own mark */
  'docx.notes'(marks?: boolean): { foot: Map<string, Block[]>; end: Map<string, Block[]> }
  /** the document's comments (threads: roots and their replies) */
  'comments.list'(): DocComment[]
  /**
   * sets comment `id` (null deletes it); returns what it was. In a workbook or a presentation a thread is kept whole: deleted,
   * its replies go with it, and a reply to a thread that is not there is not kept (in a document a root's replies are left out
   * of the file with it).
   * `kept`: the text and mentions of the comment stay as they are (`keptText`). In a workbook a text longer than Excel
   * reads (32,767 characters) is refused, here and by `xlsx.comment`, but where the comment has it already
   */
  'comments.set'(id: string, c: DocComment | null, kept?: boolean): DocComment | null
  /**
   * the file with its changes. `'docx'`: an .odt saved in its own format (`OpenParams.nativeOdf`) as the Word document
   * it is edited as. With `mark`, an Office file that the save changes says so: when (`modified`) and, `by` given, by
   * whom (see `markSaved`); without it the save writes no date and no name
   */
  save(as?: 'docx', mark?: SaveMark): Blob
  dirty(): boolean
  'xlsx.load'(sheet: number): void
  /** `whole`: what the conditional formats wait for (another sheet, values being computed) is waited for, as for print */
  'xlsx.block'(sheet: number, r0: number, r1: number, whole?: boolean, shown?: ShownSigns, formulas?: boolean): BlockOut
  'xlsx.cell'(sheet: number, r: number, c: number): CellDetail | undefined
  /** the cells of a protected sheet that can be typed in, in runs of rows; undefined: it is not protected, or not read yet */
  'xlsx.unlocked'(sheet: number): UnlockedRows[] | undefined
  /** the addresses the cells of rows [r0, r1) link to, as [row, column, address] (see `hrefsIn`) */
  'xlsx.hrefs'(sheet: number, r0: number, r1: number): [number, number, string][]
  /** count and sum of the cells in a range, or in several (a cell in two of them once), for the sheet's status bar */
  'xlsx.stats'(sheet: number, range: Range | Range[], at?: { r: number; c: number }, shown?: ShownSigns): RangeStats
  /** `sumText` and `averageText` of figures counted before, as the active cell moves within the selection */
  'xlsx.figures'(sheet: number, at: { r: number; c: number }, of: RangeStats, shown?: ShownSigns): Pick<RangeStats, 'sumText' | 'averageText'>
  /** the defined names and tables a formula of the sheet can use: offered while one is typed */
  'xlsx.names'(sheet: number): BookName[]
  /** the name of exactly these cells: a defined name, or the table whose data they are */
  'xlsx.nameOf'(sheet: number, range: Range): string | undefined
  /** the cells a text names, read at `at`: an address (`B7`, `'Sheet 2'!A1:C9`, `A:A`), a defined name, a table; `more`: the further areas of a list of addresses or of a name of several */
  'xlsx.placeOf'(sheet: number, text: string, at: { r: number; c: number }): (Range & { sheet: number; more?: Range[] }) | undefined
  /** the last row a double-click on the fill handle fills down to: the neighbouring data's end, else null */
  'xlsx.fillTarget'(sheet: number, range: Range): number | null
  /** where the functions menu writes for a selection, and over what (`whole`: whole rows or columns are selected) */
  'xlsx.totals'(sheet: number, range: Range, whole?: boolean): TotalAt[]
  /** the sheet's pictures and charts, where they are anchored */
  'xlsx.drawings'(sheet: number, signs?: ShownSigns): SheetDrawing[]
  /** the sparklines in the sheet's cells, with their values as they are computed now */
  'xlsx.sparklines'(sheet: number): SheetSparklines
  /** the tab colors of the sheets and chart sheets at `paths` (`WorkbookMeta.tabColorsLater`): a few at a time */
  'xlsx.tabColors'(paths: string[]): (string | null)[]
  /** the grouped rows and columns of a loaded sheet, null where there are none */
  'xlsx.outline'(sheet: number): SheetOutline | null
  /** the chart of a chart sheet, by the path of its part */
  'xlsx.chartSheet'(path: string): SheetDrawing | null
  /** the notes of the sheet that are set to stay visible, with their boxes */
  'xlsx.noteBoxes'(sheet: number): NoteBox[]
  /** cells whose shown value (or formula) contains the text, in row order: the first 20,000 */
  'xlsx.find'(sheet: number, query: string, opts?: FindOptions): FindMatch[]
  /** as `xlsx.find`, with how many there are: those from `part.from` on among the matches of the rows from `part.r0` on */
  'xlsx.findPart'(sheet: number, query: string, opts: FindOptions, part: FindPart): FindResult
  /** the sheet as delimited text (the values as shown, a General number with its digits; texts a spreadsheet would run as formulas with a `'` in front). `as`: 'csv' or 'tsv': in the form of the text file of that kind the sheet was read from (separator, decimal mark, quotes, line breaks, encoding), else after a byte order mark with commas or tabs, or for CSV with semicolons and decimal commas where the numbers of `shown` have one. Another text is the separator (a comma, a semicolon, a tab), with a decimal point and the byte order mark. Past `limit` characters it fails */
  'xlsx.text'(sheet: number, as: string, limit?: number, shown?: ShownSigns): Blob
  /**
   * sets (null: deletes) a comment of a workbook as a step of Undo (`comments.set` is none); `join`: one step with the
   * comment set just before it, which opened the thread it answers. Null when nothing changed
   */
  'xlsx.comment'(id: string, c: DocComment | null, join?: boolean): XlsxEditResult | null
  /** replaces text in matching cells (or only `at`); null when nothing changed */
  'xlsx.replace'(sheet: number, query: string, by: string, opts?: FindOptions, at?: { r: number; c: number }): XlsxEditResult | null
  /**
   * what was typed into cells; `opts.locale`: the BCP 47 tag numbers were typed in (`1,5` in `de-DE`), a decimal point
   * without one; `opts.validate`: fails, changing nothing, when a cell's list refuses its input or a
   * formula is over one of Excel's limits (what a person types)
   */
  'xlsx.set'(sheet: number, cells: CellInput[], opts?: SetOptions): XlsxEditResult
  /**
   * the values of the list cell (r, c) takes (its data validation), for a dropdown: typed in the rule, or what the
   * cells it names show (2,000 at most: `capped` past it); none when the cell has no list
   */
  'xlsx.listValues'(sheet: number, r: number, c: number, shown?: ShownSigns): ListValues
  /**
   * what is refused of what would be typed (`xlsx.set` with `validate` asks by itself): the first formula over one of
   * Excel's limits, else the first input that is not a value of its cell's list, where the list stops the others; null
   * when none is refused
   */
  'xlsx.refused'(sheet: number, cells: CellInput[], opts?: SetOptions): Refused | null
  /** throws what `xlsx.sheetOp` would refuse of the first of `ops` it would refuse; changes nothing */
  'xlsx.vet'(sheet: number, ops: SheetOp[]): void
  /**
   * where Tab in the last cell of a table puts its new row: the row `at` (a row of the sheet to be inserted there first,
   * when `insert`), in the columns `c0` to `c1`; null when the table takes no row
   */
  'xlsx.tableRow'(sheet: number, table: string): { at: number; insert: boolean; c0: number; c1: number } | null
  /** adds that row to the table (`addedRow`), as `Tab` in its last cell does; null, and nothing changed, when it takes none */
  'xlsx.addRow'(sheet: number, table: string): XlsxEditResult | null
  /** the block of filled cells a range is part of (the table around it), and whether its first row reads as a header */
  'xlsx.region'(sheet: number, range: Range): Region
  /** the cells of a range as they are (values, formulas, formats) for the `paste` sheet operation, and as text for the clipboard; rows not shown yet included */
  /** `hidden`: the rows the sheet's filter hides are copied too (the cells are cut); else they are left out */
  /** `whole`: with the formulas a protected sheet hides, which are copied as their values else (cut, `XlsxClip.hidden` has them), and without the values a formula outside the range spilled into it; for a fill */
  'xlsx.copy'(sheet: number, range: Range, hidden?: boolean, shown?: ShownSigns, whole?: boolean): XlsxClip
  /** several ranges (100 at most) are formatted as one step of undo, each with borders of its own */
  'xlsx.format'(sheet: number, range: Range | Range[], patch: FmtPatch): XlsxEditResult
  /** what the cells of a range have of their formats; what they differ in is left out (`CellFormat`) */
  /** the checkboxes of `ranges` that can be turned, and whether each is ticked */
  'xlsx.checks'(sheet: number, ranges: Range[]): { r: number; c: number; on: boolean }[]
  'xlsx.formatOf'(sheet: number, range: Range): CellFormat
  /** the formats of the cells of a range, to be given to others (`FmtPatch.block`) */
  'xlsx.formats'(sheet: number, range: Range): FmtBlock
  'xlsx.sheetOp'(sheet: number, op: SheetOp): XlsxEditResult
  /**
   * operations made one after the other as one step of undo, 100 at most (`earlier` of the result: what those before the
   * last did); one that is refused refuses them all. In a room each is an operation of its own, checked against the
   * sheet as it was before the first: one that only those before it make impossible is left out, and those are made.
   * `joined`: operations on cells (none that moves rows or columns) that a room takes all or none, in one batch and as
   * one step of undo: one command on several ranges
   */
  'xlsx.sheetOps'(sheet: number, ops: SheetOp[], joined?: boolean): XlsxEditResult | null
  /** the operations `xlsx.pasteTable` makes, without making them (a shared session sends them) */
  'xlsx.tableOps'(sheet: number, at: { r: number; c: number }, table: (PastedSheetCell | null)[][], opts?: SetOptions): SheetOp[]
  /** a table of another program pasted with its values, formats, merged cells and links, as one step of Undo (`rows`: the row each of its rows goes to) */
  'xlsx.pasteTable'(sheet: number, at: { r: number; c: number }, table: (PastedSheetCell | null)[][], opts?: SetOptions): XlsxEditResult | null
  /**
   * the values of a column of the sheet's filter, for its list: the distinct ones the cells show (10,000 at most:
   * `capped` past it) in the rows the other columns let through, and those whose rows are shown
   */
  'xlsx.filterValues'(sheet: number, col: number, shown?: ShownSigns): FilterValues
  'xlsx.bookOp'(op: BookOp): XlsxEditResult
  /**
   * a new sheet after `after` holding the rows of a delimited text file (CSV / TSV), streamed in when the sheet is
   * loaded; `sep` is detected from the first line when missing, `name` defaults to the file's
   */
  'xlsx.import'(after: number, src: Blob | ArrayBuffer | string, params?: { name?: string; sep?: string; residentCells?: number; pageRows?: number; encoding?: string; dateOrder?: 'dmy' | 'mdy' }): XlsxEditResult
  /** `only`: that step (`XlsxEditResult.step`) or nothing */
  'xlsx.undo'(only?: number | string): XlsxEditResult | null
  'xlsx.redo'(): XlsxEditResult | null
  'pptx.slide'(index: number): SlideModel
  /** every slide's title placeholder text ('' where there is none), read without laying out the slides */
  'pptx.titles'(): string[]
  /** `cell`: [row, column] of a table cell (`sid` is then the table's graphic frame) */
  /** `step`: the edit is an undo step of its own (the text was just entered), not one with the edit before it of the same text */
  /** (here and of `pptx.shapes`, undefined: in a room, the shape or its slide is gone by now, and nothing was changed) */
  'pptx.setText'(index: number, sid: number, paras: PParaSpec[], cell?: [number, number], step?: boolean, size?: TextSize, was?: PParaSpec[], back?: boolean): SlideModel | undefined
  'pptx.shapes'(index: number, ops: ShapeOp[]): SlideModel | undefined
  /** the layouts a slide can have (those of its master), and the one it has */
  'pptx.layouts'(index: number): { layouts: LayoutInfo[]; current?: string }
  /** the shapes `tops` of a slide as they go on the clipboard (null: too much for one) */
  'pptx.copy'(index: number, tops: number[]): ShapeClip | null
  'pptx.slides'(op: SlideOp): PresentationMeta
  'pptx.image'(index: number, bytes: ArrayBuffer, ext: string, svg?: ArrayBuffer): string
  /** undo (or redo) the last edit; `meta` when it changed the slide list */
  'pptx.undo'(redo?: boolean): { index: number; model: SlideModel; meta?: PresentationMeta } | null
  /** how many edits `pptx.undo` can take back, and bring back */
  'pptx.history'(): { undo: number; redo: number }
  /** how many of those it can take back are from before the text entered last (`pptx.setText` with `step`) */
  'pptx.entered'(stamp?: number): number
  /** what `pptx.entered` and `pptx.forget` are to be given: taken as a text is entered, it says when that was (in a room) */
  'pptx.stamp'(): number
  /**
   * The text entered last is back to what it was: the steps made on it are dropped from the history. Its slide when that
   * changed it
   */
  'pptx.forget'(stamp?: number): { index: number; model: SlideModel } | null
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
   * canvas. With `pdf: true`, the PDF file instead when the font files serve all the text and none of it needs a
   * shaping engine. Edits asked for meanwhile wait, so that all the pages show the same cells.
   */
  'pages.svg'(opts?: PdfExport & { pdf?: boolean }): SvgPages | { pdf: Blob }
  /** gives up the `pages.svg` calls in progress: they fail */
  'pages.cancel'(): void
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
  'collab.xlsx.apply'(op: XOp, kind?: ApplyKind, before?: boolean): { res: XlsxEditResult | null; rec: number | null; carried?: Carried }
  'collab.xlsx.vet'(op: XOp): void
  /** what `xlsx.import` would put in the new sheet, for the room; nothing is changed */
  'collab.xlsx.fields'(src: Blob | ArrayBuffer | string, params?: { name?: string; sep?: string; encoding?: string; dateOrder?: 'dmy' | 'mdy' }): FileFields
  /** collaboration: whether the rows / columns `op` deletes hold something put in them */
  'collab.xlsx.holds'(op: XOp): boolean
  /** collaboration: whether one of the operations writes among the cells that a formula fills (see `XlsxCollabWorker.results`) */
  'collab.xlsx.results'(ops: XOp[]): boolean
  /** of the operations named, those whose change a structural change has left nothing of (see `XlsxCollabWorker.lost`) */
  'collab.xlsx.lost'(ops: string[]): string[]
  /** whether a step of several operations can be taken whole (see `XlsxCollabWorker.whole`) */
  'collab.xlsx.whole'(ops: string[], which: 'prev' | 'next', cut?: string, paste?: string): (Peer | null)[] | null
  /** what the operations changed, as one that takes them back says it (null: nothing is known of it here) */
  'collab.xlsx.records'(ops: string[]): (XRec | null)[]
  'collab.xlsx.revert'(rec: number): XlsxEditResult | null
  /** collaboration: these ops (by `rec`) were sequenced by the hub, they are never taken back (see `Adapter.sequenced`) */
  'collab.xlsx.sequenced'(recs: number[]): void
  /** collaboration: a shared PPTX operation (recorded as slide snapshots) */
  'collab.pptx.apply'(op: POp): { res: PptxCollabResult; rec: number | null; carried?: PCarried }
  'collab.pptx.revert'(rec: number): PptxCollabResult
  /** collaboration: whether this copy's saves are files others join from, which keep what was deleted from the slides (see `compact`) */
  'collab.pptx.keep'(keep: boolean): void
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
  /** a step of this person's in a room that Undo or Redo left as it is: others have changed its cells since */
  'collab:left': 'undo' | 'redo'
  /** collaboration: a slide (or the slide list) changed remotely */
  'collab:pptx': PptxCollabResult
  /** the document opened, but not whole: what is missing from it (more columns in a CSV than a sheet holds…) */
  /** `unsigned`: the file just saved has not the digital signature of the one opened */
  warning: { text: string; unsigned?: true }
  /** a font file of `fonts.set` could not be fetched or read: text asking for it is measured in the next font of its list */
  'font:error': { family: string; message: string }
  /** a comment was set or deleted (by this client or a collaborator) */
  comment: { id: string; c: DocComment | null }
}

export type Req = { id: number; method: keyof Methods; args: unknown[] }
export type Res = { id: number; ok: true; result: unknown } | { id: number; ok: false; error: string; code?: string /* a PasswordError's or a SourceError's */ }
export type Evt = { event: keyof Events; data: unknown }
