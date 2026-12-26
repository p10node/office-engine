import type { ChartModel } from '../xlsx/chart'
/** All lengths in points unless stated otherwise. */

export interface RunStyle {
  b?: boolean
  i?: boolean
  /** underline kind ('single', 'double', …) or 'none' */
  u?: string
  strike?: boolean
  dstrike?: boolean
  color?: string
  sz?: number
  font?: string
  hl?: string
  shd?: string
  va?: 'sup' | 'sub'
  caps?: boolean
  smallCaps?: boolean
  vanish?: boolean
  spacing?: number
}

export interface Border {
  w: number
  style: string
  color: string
  /** pt between the border and the text (w:space), when set */
  space?: number
}

/** what fills the gap of a tab */
export type TabLeader = 'dot' | 'hyphen' | 'underscore' | 'middleDot'

/**
 * A tab stop: where it is (pt from the text margin) and how the text after the tab stands to it. `clear` (while the
 * styles of a paragraph are put together): the stop of a style it is based on is taken away.
 */
export interface TabStop {
  pos: number
  a: 'left' | 'center' | 'right' | 'decimal' | 'clear'
  ld?: TabLeader
}

/** an absolute position tab (w:ptab): to the left, the middle or the right of the text margins (`indent`: of the paragraph's indents) */
export interface PTab {
  a: 'left' | 'center' | 'right'
  ld?: TabLeader
  indent?: boolean
}

export interface ParaStyle {
  /** 'distribute' (w:jc distribute): every line stretched, the last one too */
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute'
  /** the tab stops set (w:tabs), by position; past the last one, and without any, a tab goes to the next half inch */
  tabs?: TabStop[]
  indL?: number
  indR?: number
  /** positive: first line indent; negative: hanging */
  indFirst?: number
  before?: number
  after?: number
  line?: number
  lineRule?: 'auto' | 'exact' | 'atLeast'
  shd?: string
  bTop?: Border
  bBottom?: Border
  bLeft?: Border
  bRight?: Border
  keepNext?: boolean
  /** the paragraph is not split across pages (w:keepLines) */
  keepLines?: boolean
  /** widow / orphan control (w:widowControl); absent: on, as in Word */
  widowControl?: boolean
  pageBreakBefore?: boolean
  outline?: number
  contextual?: boolean
  /** a right-to-left paragraph (w:bidi): read for the PDF layout */
  bidi?: boolean
}

/**
 * [paragraph id, run ordinal] of the source run in the original XML. A run that holds several objects (two pictures, a
 * footnote and an endnote reference), or text next to an object, gives each object a third number: which of the run's
 * objects it is, so that it is written back alone.
 */
export type SrcRef = [pid: number, run: number, obj?: number]

/** run children that become an object of their own in the model (local names) */
export const RUN_OBJECTS: ReadonlySet<string> = new Set(['drawing', 'pict', 'object', 'footnoteReference', 'endnoteReference', 'sym'])
/** run children that become text in the model (local names) */
export const RUN_TEXT: ReadonlySet<string> = new Set(['t', 'delText', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'])

/**
 * Direct formatting changed by the user (written back as explicit run properties).
 * null: the run stops setting the property itself, the paragraph style decides.
 */
export interface RunSet {
  b?: boolean | null
  i?: boolean | null
  u?: string | null
  strike?: boolean | null
  color?: string | null
  sz?: number | null
  /** raw font name */
  font?: string | null
  hl?: string | null
  va?: 'sup' | 'sub' | null
}

/** a tracked change on a run: inserted or deleted text, by whom and when (Word's w:ins / w:del) */
export interface TrackMark {
  k: 'ins' | 'del'
  /** the change's w:id in the file */
  id?: string
  author?: string
  /** ISO date */
  date?: string
  /** a deletion of text someone inserted (Word's w:ins around w:del): that insertion, still to be accepted or rejected */
  ins?: TrackMark
  /** the change is a move (w:moveFrom / w:moveTo), written back as one */
  mv?: boolean
}

/**
 * Inline content. Tabs and line breaks are carried as '\t' / '\n' inside text.
 * Everything that isn't 'text' counts as one character when editing.
 * `cm`: the comment threads (root ids) whose range covers the run.
 */
export type Inline =
  | {
      t: 'text'
      text: string
      s: RunStyle
      href?: string
      lk?: string
      src?: SrcRef
      d?: RunSet
      cm?: string[]
      tc?: TrackMark
      /** the source run's own properties (all of them, a signature) and wrappers: runs differing in it are not merged, however alike they look */
      rp?: string
      /** the text is the result of a field the PDF layout works out again (PAGEREF, DATE…): the field's instruction */
      fld?: string
      /** which field it is the result of (its number in the document) */
      fn?: number
    }
  | {
      t: 'img'
      cm?: string[]
      target: string
      w: number
      h: number
      alt?: string
      href?: string
      src?: SrcRef
      rid?: string
      resized?: boolean
      /** alt text changed by the user */
      altSet?: boolean
      /** picture replaced (rid points to the new image part) */
      repl?: boolean
      tc?: TrackMark
      /** a floating picture (wp:anchor): where it stands on the page, and how text goes around it (the view shows it in line) */
      fl?: Float
      /** the part of the picture shown: fractions cut off the left, top, right and bottom (a:srcRect) */
      crop?: [number, number, number, number]
    }
  /** `instr`: what the file says more than the kind (`PAGE \* roman`, `SECTIONPAGES`): written back with the field */
  | { t: 'field'; kind: 'PAGE' | 'NUMPAGES'; instr?: string; s: RunStyle; src?: SrcRef; tc?: TrackMark }
  | { t: 'box'; w: number; h: number; blocks: Block[]; fill?: string; border?: string; src?: SrcRef; tc?: TrackMark; fl?: Float }
  /** `chart`: a chart's model, drawn in place of its label; `wm`: WordArt text (a watermark), drawn by the PDF layout */
  | { t: 'shape'; w: number; h: number; label?: string; chart?: ChartModel; src?: SrcRef; tc?: TrackMark; fl?: Float; wm?: WordArt; geo?: ShapeGeo }
  /**
   * kept whole and written back as it is (an equation, a field result, ruby…); `text` is what it reads as.
   * `math`: a TeX formula (Markdown `$…$` / `$$…$$`), drawn from its TeX and saved back as it was written
   */
  /** `fld`: a simple field the PDF layout works out again (PAGEREF, DATE…), by its instruction */
  | { t: 'ref'; text: string; s: RunStyle; src?: SrcRef; tc?: TrackMark; math?: TexMath; ptab?: PTab; note?: NoteRef; fld?: string; sym?: SymChar }

/**
 * A symbol character (w:sym): a glyph of a symbol font picked by its code, not a letter. `char` is the code as the file
 * has it ("F0E0" is Wingdings' arrow, which reads as "à" in any other font), so it is written back as it was and never
 * turned into text; the object shows the glyph in its font and counts as one character when editing.
 */
export interface SymChar {
  font?: string
  char: string
}

/** a footnote / endnote reference: the kind and the note's w:id */
export type NoteRef = ['foot' | 'end', string]

/**
 * Where a floating object stands (pt) and how text flows around it: read for the PDF layout, which places it; the
 * view shows it in line.
 */
export interface Float {
  /** what `x` is from: 'page', 'margin', 'column', 'character', 'leftMargin', 'rightMargin', 'insideMargin', 'outsideMargin' */
  hRel: string
  x: number
  /** placed in its frame instead of at `x`: 'left', 'center', 'right', 'inside', 'outside' */
  hAlign?: string
  /** what `y` is from: 'page', 'margin', 'paragraph', 'line', 'topMargin', 'bottomMargin', 'insideMargin', 'outsideMargin' */
  vRel: string
  y: number
  /** 'top', 'center', 'bottom', 'inside', 'outside' */
  vAlign?: string
  /** how text goes around it: 'square', 'tight', 'through', 'topAndBottom', 'none' (over or behind the text) */
  wrap: 'square' | 'tight' | 'through' | 'topAndBottom' | 'none'
  /** the sides text goes on: 'bothSides', 'left', 'right', 'largest' */
  side?: string
  /** behind the text (wrap 'none') */
  behind?: boolean
  /** room kept free around it: top, right, bottom, left (pt) */
  dist: [number, number, number, number]
}

/** a drawing shape of no text (a rectangle, a line, an arrow): its preset outline, fill and line, drawn by the PDF layout */
export interface ShapeGeo {
  prst: string
  /** '#rrggbb'; none when absent */
  fill?: string
  line?: string
  /** the line's width, pt */
  lw?: number
  flipH?: boolean
  flipV?: boolean
}

/** WordArt text drawn across a shape (a VML textpath: watermarks) */
export interface WordArt {
  text: string
  /** a CSS font list */
  font?: string
  /** '#rrggbb' */
  color?: string
  /** 0-1 */
  opacity?: number
  /** degrees, clockwise */
  rot?: number
}

/** a section's properties the view does not use and the PDF layout does (Word's sectPr) */
export interface SectExtra {
  /** the header / footer parts by relationship id; a kind not set is the section before's */
  hf: Partial<Record<'header' | 'footer' | 'firstHeader' | 'firstFooter' | 'evenHeader' | 'evenFooter', string>>
  titlePg?: boolean
  /** page numbers start again at this number (w:pgNumType w:start) */
  pgStart?: number
  /** page number format (w:pgNumType w:fmt): 'decimal', 'lowerRoman', 'upperLetter'… */
  pgFmt?: string
  /** page borders (w:pgBorders) */
  borders?: PageBorders
  /** the text's place between the margins (w:vAlign) */
  vAlign?: 'top' | 'center' | 'bottom' | 'both'
}

export interface PageBorders {
  top?: Border
  right?: Border
  bottom?: Border
  left?: Border
  /** pt from the edge of the page, or from the text ('text'): top, right, bottom, left */
  space: [number, number, number, number]
  from: 'page' | 'text'
  /** 'allPages', 'firstPage', 'notFirstPage' */
  display?: string
}

/** a TeX formula and the delimiters it was written with */
export interface TexMath {
  tex: string
  delim: '$' | '$$'
}

export interface ListMarker {
  text: string
  s: RunStyle
  /** marker followed by tab (default) */
  tab: boolean
}

export interface Paragraph {
  t: 'p'
  ps: ParaStyle
  runs: Inline[]
  marker?: ListMarker
  /** font size of the paragraph mark, for empty paragraph height */
  markSz?: number
  markFont?: string
  /** explicit page break before this paragraph (from w:br type=page or pageBreakBefore) */
  pb?: boolean
  /** paragraph id (editable paragraphs only); split parts share it */
  pid?: number
  /** the bookmarks that start in the paragraph (links and PAGEREF fields of the PDF layout point at them) */
  bm?: string[]
  /** for each of `bm`, the run of the paragraph it stands before (left out when all stand before the first) */
  bmAt?: number[]
  /** read-only (inside fields spanning paragraphs, text boxes, nested tables…) */
  ro?: boolean
  /** paragraph style id */
  sid?: string
  /** list kind + level when numbered */
  lst?: 'bullet' | 'number'
  ilvl?: number
  /**
   * A code block (its paragraph style is "Source Code", or "Source Code (<language>)"): the language its code is
   * colored in when shown ('' : none) and written back with, as a Markdown fence. The colors are never in the runs.
   */
  code?: string
  // ---- editor bookkeeping (main thread) ----
  /** template paragraph (original pid) */
  from?: number
  /** original paragraphs whose bookmarks/comments this one carries */
  orig?: number[]
  /** paragraph-level changes */
  pd?: ParaDirty
  /** changed since load */
  edited?: boolean
  /** render version (bumped to force DOM rebuild after IME composition) */
  ver?: number
  /** formatting for text typed into this (empty) paragraph */
  caret?: Inline
}

/** null (alignment, spacing, page break): the paragraph stops setting the property itself, its style decides. */
export interface ParaDirty {
  style?: string
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute' | null
  list?: 'bullet' | 'number' | 'none'
  ilvl?: number
  indL?: number
  /** line spacing multiple (1, 1.15, 1.5, 2…) */
  line?: number | null
  /** spacing before / after in pt */
  before?: number | null
  after?: number | null
  /** "page break before"; false: none, also when the style has it */
  pageBreak?: boolean | null
}

export type SpecRun =
  | { text: string; src?: SrcRef; set?: RunSet; lk?: string; cm?: string[]; tc?: TrackMark }
  | { obj: 'copy'; src: SrcRef; size?: [number, number]; alt?: string; rid?: string; cm?: string[]; tc?: TrackMark }
  | { obj: 'image'; rid: string; w: number; h: number; name?: string; alt?: string; cm?: string[] }
  /** `src`: the field of the file it is, for the mark a converter left on it (see `legacy/odf/odt-record.ts`) */
  | { obj: 'field'; kind: 'PAGE' | 'NUMPAGES'; instr?: string; src?: SrcRef; set?: RunSet; cm?: string[] }
  /** a TeX formula with no source run (pasted): written as a new equation */
  | { obj: 'math'; math: TexMath; cm?: string[]; tc?: TrackMark }
  /** a symbol character with no source run (pasted from another document): written as a new w:sym */
  | { obj: 'sym'; sym: SymChar; cm?: string[]; tc?: TrackMark }

export interface ParaSpec {
  pid: number
  from: number
  orig?: number[]
  pd?: ParaDirty
  /** page-break separated parts */
  parts: SpecRun[][]
  pristine?: boolean
  /** the section break it ends with: that of a paragraph of the file (`SectionBreak.from`), or none; not said: its own, when it is the file's */
  keepSect?: number | boolean
}

export interface CellSpec {
  src?: [number, number]
  colSpan: number
  rowSpan: number
  paras: ParaSpec[]
  /**
   * Tables of the file inside the cell, written back as they are in it (they are not edited): each before the
   * paragraph `at` of `paras` (after the last one when `at` is their count), `src` as `Table.nest`
   */
  tables?: { at: number; src: [number, number, number] }[]
  /** fill colour; 'none' writes "no fill" (over the table style) */
  shd?: string
  /** CSS lines set by the user, per side ('none' for no line) */
  borders?: CellBorders
  vAlign?: 'top' | 'middle' | 'bottom'
  /** a new cell, like the one `src` is: noted on the mark a converter left on that (see `legacy/odf/odt-record.ts`) */
  made?: boolean
}

export interface TableSpec {
  tid: number
  item?: number
  cols: number[]
  rows: { src?: number; cells: CellSpec[] }[]
}

/**
 * Where blocks go in the body: next to the first of these that the worker has a place for. A block is named by its id: a
 * paragraph, a table new to the file (its `tid`), a table of the file (`fileTable`).
 */
export interface BlockPlace {
  /** the block they follow */
  anchor?: number
  /** the block they come before: the block before them has no place, or there is none */
  before?: number
  /** the nearest paragraph before them (the tables next to them may be gone by now: a collaborator deleted them) */
  near?: number
}

/** `BlockPlace`: for a table the worker has not (one new to the file, or one of the file brought back) */
export interface TableOp extends BlockPlace {
  tid: number
  item?: number
  /** null deletes the table */
  spec: TableSpec | null
  /** paragraphs of the table whose re-converted blocks to return (after style / list changes), as `EditOp.want` */
  want?: number[]
}

export interface EditOp {
  anchor: number
  list: ParaSpec[]
  remove?: number[]
  /** return re-converted blocks (needed after style/list changes) */
  want?: boolean
  /** where `list` goes when no paragraph is next to it (`anchor` only gives it what a new paragraph is made from) */
  beside?: BlockPlace
}

export interface EditResult {
  blocks: Record<number, Block[]>
  markers: Record<number, { text: string; s: RunStyle; tab: boolean; lst?: 'bullet' | 'number' } | null>
}

/** built-in paragraph styles the picker always offers (created on first use when missing) */
export type CanonStyle = 'normal' | 'title' | 'subtitle' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6'

export interface StyleInfo {
  id: string
  name: string
  next?: string
  canon?: CanonStyle
  /** heading level 0-8 (outline) */
  outline?: number
  /** run look of the style, for the style picker */
  preview?: { b?: boolean; i?: boolean; color?: string; sz?: number; font?: string }
}

/**
 * The look given to a paragraph style ("update style to match"). Only the properties present are touched;
 * null: the style stops defining the property and takes it from the style it is based on.
 */
export interface StyleLook {
  b?: boolean | null
  i?: boolean | null
  /** underline kind, 'none' for no underline */
  u?: string | null
  strike?: boolean | null
  /** '#rrggbb', or 'auto' */
  color?: string | null
  sz?: number | null
  /** raw font name */
  font?: string | null
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute' | null
  /** line spacing: a multiple, or pt when `lineRule` says so */
  line?: number | null
  lineRule?: 'exact' | 'atLeast'
  /** spacing before / after in pt */
  before?: number | null
  after?: number | null
}

export type HeaderFooters = Pick<DocxMeta, 'header' | 'footer' | 'firstHeader' | 'firstFooter' | 'evenHeader' | 'evenFooter'>

export type HFKind = 'header' | 'footer' | 'firstHeader' | 'firstFooter'

/** one paragraph of a header / footer; `text` may hold {PAGE} and {NUMPAGES} (page number, page count) */
export interface HFLine {
  text: string
  align?: 'left' | 'center' | 'right'
  b?: boolean
  /** font size, pt */
  sz?: number
}

/** a change of the headers / footers of the document (the final section's, used by every page) */
export interface HFSet {
  /** new content per kind; [] empties it */
  parts?: Partial<Record<HFKind, HFLine[]>>
  /** a part's XML as it was (undo) */
  raw?: Partial<Record<HFKind, string>>
  /** different first page */
  titlePg?: boolean
}

export interface HFSetResult {
  headers: HeaderFooters
  titlePg: boolean
  /** the change that puts the headers / footers back */
  undo: HFSet
}

export interface StyleSetResult {
  styles: StyleInfo[]
  /** paragraph styles that look different now (the style and those based on it); empty when nothing changed */
  changed: string[]
  /** the look that puts the style back as it was */
  undo: StyleLook
  /** the document has no such paragraph style */
  missing?: boolean
  /** headers / footers converted again, when the document has any */
  headers?: HeaderFooters
}

export interface CellBorders {
  t?: string
  r?: string
  b?: string
  l?: string
}

export interface TableCell {
  blocks: Block[]
  /** [row, tc] index in the original table XML (template for cell properties) */
  src?: [number, number]
  colSpan: number
  rowSpan: number
  w?: number
  shd?: string
  vAlign?: 'top' | 'middle' | 'bottom'
  borders: CellBorders
  pad: [number, number, number, number]
  /** properties changed by the user, written back as the cell's own */
  set?: { shd?: boolean; borders?: boolean; vAlign?: boolean }
  /** made in the editor, like the cell `src` */
  made?: boolean
}

export interface TableRow {
  cells: TableCell[]
  /** original row index */
  src?: number
  h?: number
  exact?: boolean
  header?: boolean
  /** the row is not split across pages (w:cantSplit) */
  cantSplit?: boolean
}

export interface Table {
  t: 'tbl'
  /** what names a table of the file at the top level: its body item, and which of that item's tables it is (see `tableId`) */
  item?: number
  /** set once the table is regenerated by the editor (new or structurally changed) */
  tid?: number
  /**
   * A table inside a cell: where it is in the XML of the table of the file that holds it (row, cell, which of the
   * cell's tables). When that table is written again from the editor's model, this one is copied from there
   */
  nest?: [number, number, number]
  cols: number[]
  rows: TableRow[]
  align?: 'left' | 'center' | 'right'
  indL?: number
  w?: number
}

export interface PageSetup {
  w: number
  h: number
  mt: number
  mr: number
  mb: number
  ml: number
  header: number
  footer: number
  /** text columns (absent: one) and the gap between them, in pt */
  cols?: number
  colGap?: number
}

/** a change of the page setup, applied to every section (Word's "whole document"); only the keys present change */
export interface PageSet {
  w?: number
  h?: number
  mt?: number
  mr?: number
  mb?: number
  ml?: number
  cols?: number
  colGap?: number
}

export interface PageSetResult {
  page: PageSetup
  /** the change that puts the page setup back */
  undo: PageSet
}

export interface SectionBreak {
  t: 'sect'
  page: PageSetup
  /**
   * how the section this block ends starts after the one before it: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage'
   * (the break after this block is the next section's kind)
   */
  kind: string
  sx?: SectExtra
  /** the paragraph of the file whose properties hold it (w:sectPr): the paragraph before this block is written with it */
  from?: number
}

export type Block = Paragraph | Table | SectionBreak

export interface DocxMeta {
  page: PageSetup
  /** quick paragraph styles for the style picker */
  styles?: StyleInfo[]
  header?: Block[]
  footer?: Block[]
  firstHeader?: Block[]
  firstFooter?: Block[]
  /** the header / footer of even pages (used when `evenOdd`) */
  evenHeader?: Block[]
  evenFooter?: Block[]
  titlePg?: boolean
  /** different headers / footers for odd and even pages (w:evenAndOddHeaders) */
  evenOdd?: boolean
  /** body default font (CSS) and size */
  font?: string
  sz?: number
  /** where a tab goes without a tab stop set: every so many pt from the text margin (w:defaultTabStop); absent: half an inch */
  tab?: number
  /** lines under text go on under the spaces a line ends with (w:ulTrailSpace: Word's "draw underline on trailing spaces") */
  ulTrail?: boolean
  /** final page setup known (end of document reached) */
  final?: boolean
  /** how the last section (the body's sectPr) starts after the one before it: 'nextPage', 'continuous'… */
  sectKind?: string
  /** the last section's properties the PDF layout uses */
  sx?: SectExtra
}

export const DEFAULT_PAGE: PageSetup = { w: 612, h: 792, mt: 72, mr: 72, mb: 72, ml: 72, header: 36, footer: 36 }
