import { awayWords, cleanAddress, cleanAlt } from './away'
import { hasMoves, moveGroups } from './moves'
import { drawsNothing } from './hidden'
import { linkedFrame } from '../pptx/linked'
import { plainStream } from '../xmlform'
import { diagramBudget, diagramFrames, DiagramParts, type ShownDiagram } from '../pptx/diagram'
import { diagramElements } from '../pptx/parser'
import type { Box, SlideEl } from '../pptx/types'
import { chartKeys, pointBudget, readSavedChart, showable, type ChartModel } from '../xlsx/chart'
import { chartTheme } from '../xlsx/chart-theme'
import { cssFont } from '../fonts'
import { decimalOf } from '../number-input'
import { OpcPackage, relOfType, SKIP_EXT, type Rels } from '../opc'
import type { RNode } from '../raw'
import { parseTheme, type Theme } from '../theme'
import { latinLook, wholeLook } from './scripts'
import { emuToPt } from '../units'
import { lookOf } from '../pptx/look'
import { PART_SHAPES, readDrawing, type DrawingHost, type ReadDrawing } from './drawing'
import { PLACES } from './layout/place'
import { plainFrame } from './shapes'
import { artPath, vmlArt, vmlColor, vmlElements, vmlHidden, vmlRotation, vmlShape, type VmlShape } from './vml'
import { desc, descAll, embedOf, kid, kids, num, onOff, DOCX_UNDERSTOOD, parseXml, parseXmlStream, path, TreeBuilder, type SaxHandler, type XEl } from '../xml'
import { tooLarge, ZIP_LIMITS } from '../limits'
import { formatNumber, Numbering } from './numbering'
import { ommlText } from '../math/linear'
import { symbolFontOf } from '../draw/symbol'
import { isSymbolFont, symbolChar } from '../symbol'
import { mathOf } from '../math/omml'
import { readDocxComments, type DocxComments } from './comments'
import {
  border, borderCss, hexColor, merge, mergePs, readMargins, readPPr, readRPr, readTableBorders, shading, StyleSheet, tabLeader, themeHex, type NumPr,
  mirrored,
} from './styles'
import type {
  Clear,
  Block, CellBorders, DocxMeta, Float, Share, HeaderFooters, HFKind, Inline, ListMarker, NotePr, NoteRef, PageBorders, PageSet, PageSetup, Paragraph, PriorLook, ParaStyle, Protection, PTab, RunSet, RunStyle, SectExtra, SrcRef, SymChar, Table, TextFrame, TrackMark, TableCell, TableRow, WordArt, PageBreak, CellOwn, Stands, PicLook, TableFit,
} from './types'
import { BLOCK_WRAPS, DEFAULT_PAGE, noteKey, RUN_OBJECTS, RUN_TEXT, runText } from './types'
import { overStyles } from './toggle'
import { headerRows, spoken } from './structure'
import { dressTable, partsAt, tableReach } from './table-look'
import { dict } from '../dict'
import { leastWidth, noGrid, saidFit, saidWidth, TEXT_WIDTH, tableFit, type SaidWidth } from './table-fit'
import { columnsBefore, fileTable, goesWith, markId, PAGE_FIELD, placeOfTable, tableId, tableOf } from './spec'
import { partFieldList, partLines } from './hf-fields'
import { BoundText } from './bound'
import { CLOSE, isPageValue, MAX_CODE, OPEN, resolveStyles } from './page-values'
import { formFields } from './form'
import { sameRecord } from '../same'
import { hash128, hexOf } from '../hash'

interface FieldState {
  instr: string
  /** `instr` with the fields nested in it (see `page-values.ts`); set once there is one */
  code?: string
  /** the instruction holds what cannot be read into `code`: its result is shown as stored */
  unread?: boolean
  /** what `fld` of its result's text says, where that is worked out again */
  value?: string
  /** such a field had text in its result */
  resulted?: boolean
  phase: 'instr' | 'result'
  kind?: 'PAGE' | 'NUMPAGES'
  href?: string
  /** the field's number among the document's (two fields of one instruction side by side are two results) */
  n: number
  /**
   * the text of its instruction is not shown: always, but in a part read by the rule for fields that are never ended
   * (`fieldsCut`), where it is so for a field that ends in the paragraph it begins in
   */
  closed?: boolean
  /** a PAGE / NUMPAGES field the layout works out (under `fieldsCut`: one that ends in the paragraph it begins in) */
  paged?: boolean
  // (what the fields from the outermost up to this one hold, worked out once as each is opened or reaches its result:
  // the lookups of a run then cost nothing however deep the fields are nested)
  /** one of them is in its instruction, or is a page field */
  hid?: boolean
  /** one of them is in its instruction */
  instrAny?: boolean
  /** the innermost of them in its result whose result the PDF layout works out again */
  late?: FieldState
  /** the innermost link */
  link?: string
  /** of a page number field: the tracked changes its runs are in (each once, undefined: none), and its object */
  marks?: Map<string, TrackMark | undefined>
  made?: Inline
  /** its instruction where it is deleted text (`w:delInstrText`) */
  gone?: string
  /** it ends in the paragraph it begins in: only such a one is named by deleted text */
  whole?: boolean
  /** of a header or footer: what its runs say they are of (see `Stands.fi`), and whether one was made that does */
  fi?: [n: number, token: string]
  /** the one of the fields it is in, or itself, that has a `fi` */
  told?: FieldState
  named?: boolean
  /** of a page number field: the text of its result, each piece with the tracked change it is in */
  shown?: [string, TrackMark | undefined][]
}

/** the instruction that names a field: the one that stands, or, of a field deleted whole, the one that was */
const instrOf = (f: { instr: string; gone?: string; whole?: boolean; ended?: boolean }) => (f.instr.trim() || !(f.whole || f.ended) ? f.instr : (f.gone ?? ''))

/** what the result `shown` of a page field reads with its changes accepted, and rejected */
const sidesOf = (shown: [string, TrackMark | undefined][]): [string, string] => {
  const side = (accept: boolean) => shown.map(([text, tc]) => (tc && goesWith(tc, accept) ? '' : text)).join('')
  return [side(true), side(false)]
}

/** records that a run of field `f` is in the change `tc`, or in none */
const inChange = (f: FieldState, tc: TrackMark | undefined) => (f.marks ??= new Map()).set(JSON.stringify(tc) ?? '', tc)

/** whether the content control `el` shows its prompt: what the file has in it is that, not an answer */
const showsPrompt = (el: XEl): boolean => {
  const is = kid(kid(el, 'sdtPr'), 'showingPlcHdr')
  return !!is && !/^(0|false|off)$/.test(is.a.val ?? '')
}

/** the object of a page number field whose runs are not all in its own change says so (`other`): accepting or rejecting changes acts on it */
function otherChanges(f: FieldState): void {
  const x = f.made
  if (x?.t !== 'field') return
  if (f.shown) x.result = sidesOf(f.shown)[0]
  if (!f.marks) return
  const own = JSON.stringify(x.tc) ?? ''
  if ([...f.marks.keys()].every((k) => k === own)) return
  const other = [...f.marks].find(([k, tc]) => k !== own && tc)?.[1] ?? x.tc
  if (other) x.other = other
  if (other && f.shown) x.sides = sidesOf(f.shown)
}

function settle(f: FieldState, below: FieldState | undefined): void {
  f.hid = !!below?.hid || (f.phase === 'instr' && !!f.closed) || !!f.kind
  f.instrAny = !!below?.instrAny || (f.phase === 'instr' && !!f.closed)
  f.late = f.phase === 'result' && f.value !== undefined ? f : below?.late
  f.link = f.href ?? below?.link
}

/** an object that takes no room and shows nothing: a field's mark, markup that is only carried along */
const hidden = (x: Inline): boolean => x.t === 'shape' && !x.w && !x.h

const sameSrc = (a: SrcRef | undefined, b: SrcRef | undefined) => a?.[0] === b?.[0] && a?.[1] === b?.[1] && a?.[2] === b?.[2]

/** the elements that are a point between two runs, which the writer places by the source runs it stood between */
const POINTS = new Set(['commentRangeStart', 'commentRangeEnd', 'bookmarkStart', 'bookmarkEnd', 'permStart', 'permEnd', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd'])
const hasPoint = (el: XEl): boolean => el.c.some((c) => POINTS.has(c.n) || hasPoint(c))

interface Sink {
  push(x: Inline): void
  pageBreak(br: PageBreak): void
  /** the object pushed last */
  last(): Inline | undefined
  /** the last character pushed joins comment `id` (a comment without a range of its own) */
  markLast(id: string): void
  /** a bookmark starts here: it stands where the next content is, after a page break before it */
  bookmark(name: string): void
}

export type Layer = { ps: ParaStyle; rs: RunStyle }

export interface ParaRecord {
  layer?: Layer
  num?: NumPr
  ro: boolean
  sid: string
  lst?: 'bullet' | 'number'
  marker?: ListMarker
  /** the look of the paragraph mark, which its list marker takes (see `markerOf`) */
  markRs?: RunStyle
  /** it takes no place, hidden whole (`goneParagraph`): it takes no number */
  gone?: boolean
  /** it is empty and ends a section: it has no number, and is not counted */
  ends?: boolean
  /** the references to footnotes and endnotes in it, in order */
  notes?: NoteMark[]
  /** the runs in a tracked change that show nothing, or may, and that something is made of: hidden ones, those of a page number */
  held?: number[]
}

/** a reference to a note, and the mark it has instead of a number (`own`) */
export type NoteMark = { ref: NoteRef; own?: string }

/** run ordinal → original source (reconversion of generated XML) */
export interface GenRun {
  src?: SrcRef
  d?: RunSet
  /** comment threads covering the run */
  cm?: string[]
  /** see `Stands.in` */
  in?: SrcRef
}

export interface ConvHooks {
  /** the document was read from a Markdown file: its markers (`mdMark`, `mdPic`) count, in no other */
  markdown?: boolean
  /** registers an editable paragraph; returns its id */
  para?(el: XEl, rec: ParaRecord, inner: boolean): number | undefined
  /** whether the paragraph of the file `pid` has a point between its runs (see `POINTS`) */
  pointed?(pid: number): boolean
  forced?: {
    pid: number
    root: XEl
    map: GenRun[]
    layer?: Layer
    marker?: ListMarker
    rec?: ParaRecord
    /** the look (`w:rPr`) of text typed in it while it is empty: not that of its mark */
    typed?: XEl
    /**
     * The XML is the file's own paragraph: its comment marks are read, as when the file was opened, from the threads
     * open where it stands in the file (`open`) and those whose range began before it (`before`). Generated XML instead
     * has them in `map`.
     */
    asRead?: { open: readonly string[]; before: (id: string) => boolean }
  }
  /** see `DocxDocument.decided` */
  decided?: Set<string>
  /** registers a table of the body (not one in a cell or a text box); returns what names it */
  table?(el: XEl): number
  /** the widths such a table goes by instead of its grid */
  fit?(table: number, t: Table): void
  /** comment ranges in the body: the thread root of a w:id (undefined: not a known comment) */
  comment?(num: string | undefined): string | undefined
  /** a thread's range or reference is met in the body for the first time */
  seen?(id: string): void
  /** the comment threads of a paragraph of the body, read (see `ParaCm`) */
  paraCm?(pid: number, cm: ParaCm): void
  /** the number a footnote / endnote reference shows (its place among the document's notes); `own`: the mark it has instead */
  note?(kind: 'foot' | 'end', id: string | undefined, own?: string): string | undefined
  /** the chart read from the chart part at `target`, where it could be */
  chart?(target: string): ChartModel | undefined
  /** the shapes of the diagram whose data is `data`, in the colors of the part `colors`, where it may be drawn */
  diagram?(data: string, colors: string): SlideEl[] | undefined
  /** a section ends in the paragraph being read: its properties */
  section?(sectPr: XEl, pid?: number): void
  /** a note's own mark (w:footnoteRef / w:endnoteRef), when notes are read for the PDF layout */
  noteMark?(): string | undefined
  /**
   * The part is known to hold a field it never ends (it was read once, and one was left open): a field then counts
   * as one only when it ends in the paragraph it begins in, and nothing is hidden for one that does not. Not the rule
   * for a sound file, where a field may well end in a later paragraph (an IF over several, a table of contents).
   */
  fieldsCut?: boolean
  /**
   * a header or footer: runs say which field they are of (see `Stands.fi`), by the element that begins it (see
   * `partFieldList`)
   */
  partFields?: Map<XEl, [n: number, token: string]>
  /** a header or footer: the text of its paragraphs as the dialog shows it (see `partLines`) */
  partLines?: Map<XEl, string>
}

/**
 * The comment threads a paragraph of the file has to do with, as read: those whose range is open at its start, those
 * covering text of it, those whose range starts or ends in it. (Empty ones are left out.)
 */
export interface ParaCm {
  open?: string[]
  text?: string[]
  start?: string[]
  end?: string[]
}

const sameMarks = (a: string[] | undefined, b: string[] | undefined) => (a?.length ?? 0) === (b?.length ?? 0) && (!a || a.every((x, i) => b![i] === x))

/** fields whose result the PDF layout works out again: their result text carries the instruction (`fld`) */
const LATE_FIELD = /^\s*(PAGEREF|NOTEREF|DATE|TIME)\b/i

/** the field `f` ends inside the instruction of `around`: its own instruction is part of that one */
function nest(around: FieldState, f: FieldState): void {
  const code = f.code ?? instrOf(f)
  const all = around.code ?? around.instr
  if (f.unread || all.length + code.length >= MAX_CODE) around.unread = true
  else around.code = all + OPEN + code + CLOSE
}

/**
 * Text a field the file never ends is marked with is shown as written: a begin with no end is not a field the layout
 * works out again, so neither its cached result nor the text after it is replaced by what it computes.
 */
function unfield(blocks: Block[], open: ReadonlySet<number>): void {
  for (const b of blocks) {
    if (b.t === 'p') {
      for (const r of b.runs) {
        if (r.t === 'text' && r.fn !== undefined && open.has(r.fn)) {
          delete r.fld
          delete r.fn
        } else if (r.t === 'box') unfield(r.blocks, open)
      }
    } else if (b.t === 'tbl') for (const row of b.rows) for (const cell of row.cells) unfield(cell.blocks, open)
  }
}

/** what a run of a field's instruction holds that loses nothing of it */
const INSTR: ReadonlySet<string> = new Set(['rPr', 'fldChar', 'instrText', 'delInstrText', 'lastRenderedPageBreak'])

/** what the places of diagrams in one reading of a part may show: shapes, and bytes of drawings */
const documentBudget = () => diagramBudget(20000, 32 << 20)

/** the address of the link a field of instruction `instr` makes of its result (a bookmark: with `#`), if it is one */
export function linkField(instr: string): string | undefined {
  const link = /HYPERLINK\s+(?:\\l\s+)?"([^"]+)"/.exec(instr)
  return link ? (/\\l/.test(instr) ? '#' + link[1] : link[1]) : undefined
}

export function fieldKind(instr: string): 'PAGE' | 'NUMPAGES' | undefined {
  const m = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(instr)
  if (!m) return undefined
  return m[1].toUpperCase() === 'PAGE' ? 'PAGE' : 'NUMPAGES'
}

export function fieldInstr(instr: string): { instr: string } | undefined {
  const text = instr.trim().replace(/\s+/g, ' ')
  return PAGE_FIELD.test(text) && !/^(PAGE|NUMPAGES)$/i.test(text) ? { instr: text } : undefined
}

function cssLen(style: string | undefined, prop: string): number | undefined {
  if (!style) return undefined
  const m = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([\\d.]+)\\s*(pt|in|px|cm|mm)?`, 'i').exec(style)
  if (!m) return undefined
  const v = Number(m[1])
  switch ((m[2] ?? 'px').toLowerCase()) {
    case 'pt': return v
    case 'in': return v * 72
    case 'cm': return (v * 72) / 2.54
    case 'mm': return (v * 72) / 25.4
    default: return v * 0.75
  }
}

const PROTECTS = new Set<string | undefined>(['readOnly', 'comments', 'trackedChanges', 'forms'])

/** what w:documentProtection asks for: nothing unless it is enforced */
function protectionOf(e: XEl | undefined): Protection | undefined {
  const by = e?.a.enforcement
  if (!e || !PROTECTS.has(e.a.edit) || !(by === '1' || by === 'true' || by === 'on')) return undefined
  // (Word 2007 writes w:hash, the standard w:hashValue)
  return { edit: e.a.edit as Protection['edit'], ...(e.a.hash || e.a.hashValue ? { password: true as const } : {}) }
}

/** what the document's settings say about the margins of every section */
export interface MarginSettings {
  mirror?: boolean
  gutterAtTop?: boolean
}

export function pageSetup(sectPr: XEl | undefined, how: MarginSettings = {}): PageSetup {
  const mirror = how.mirror ? { mirror: true } : {}
  if (!sectPr) return { ...DEFAULT_PAGE, ...mirror }
  const sz = kid(sectPr, 'pgSz')
  const mar = kid(sectPr, 'pgMar')
  const t = (v: string | undefined, d: number) => (v === undefined ? d : Math.abs(Number(v)) / 20)
  let w = t(sz?.a.w, DEFAULT_PAGE.w)
  let h = t(sz?.a.h, DEFAULT_PAGE.h)
  if (sz?.a.orient === 'landscape' && h > w) [w, h] = [h, w]
  const cols = kid(sectPr, 'cols')
  // (columns with widths of their own are as many as have one; `num` counts equal ones. Damaged ones are equal)
  const own = cols && ['0', 'false', 'off'].includes(cols.a.equalWidth ?? '') ? kids(cols, 'col').map((c): [number, number] => [t(c.a.w, 0), t(c.a.space, 0)]) : []
  const uneven = own.length > 1 && own.length <= 12 && own.every(([cw, gap]) => cw >= 1 && cw < 1584 && gap < 1584)
  const n = own.length > 1 ? own.length : Number(cols?.a.num ?? 1)
  const gutter = num(mar?.a.gutter, 0)! / 20
  const [mt, mb] = [t(mar?.a.top, 72), t(mar?.a.bottom, 72)]
  // (facing pages have it between them, never at the top)
  const at = how.gutterAtTop && !how.mirror ? 'top' : onOff(kid(sectPr, 'rtlGutter')) ? 'right' : undefined
  return {
    w, h,
    mt, mr: t(mar?.a.right ?? mar?.a.end, 72), mb, ml: t(mar?.a.left ?? mar?.a.start, 72),
    header: t(mar?.a.header, 36), footer: t(mar?.a.footer, 36),
    ...(Number(mar?.a.top) < 0 ? { fixedTop: mt } : {}), ...(Number(mar?.a.bottom) < 0 ? { fixedBottom: mb } : {}),
    ...(gutter > 0 && gutter < Infinity ? { gutter, ...(at ? { gutterAt: at } : {}) } : {}), ...mirror,
    ...(n > 1 && n <= 12 ? { cols: n, colGap: t(cols?.a.space, 36), ...(uneven ? { colOwn: own } : {}) } : {}),
    ...(['1', 'true', 'on'].includes(cols?.a.sep ?? '') ? { colSep: true } : {}),
  }
}

/** what a `w:footnotePr` / `w:endnotePr` says of the numbers; undefined: nothing */
function notePr(pr: XEl | undefined): NotePr | undefined {
  const fmt = kid(pr, 'numFmt')?.a.val
  const start = num(kid(pr, 'numStart')?.a.val)
  const restart = kid(pr, 'numRestart')?.a.val
  const out: NotePr = {
    ...(fmt ? { fmt } : {}),
    ...(start !== undefined ? { start: Math.max(1, Math.min(start, 999_999)) } : {}),
    ...(restart === 'continuous' || restart === 'eachSect' || restart === 'eachPage' ? { restart } : {}),
  }
  return Object.keys(out).length ? out : undefined
}

/** a section's headers / footers, page numbers, page borders, vertical alignment and line numbers */
export function sectExtra(sectPr: XEl): SectExtra {
  const hf: SectExtra['hf'] = {}
  for (const tag of ['headerReference', 'footerReference'] as const) {
    for (const r of kids(sectPr, tag)) {
      const id = r.a['r:id']
      if (!id) continue
      const type = r.a.type ?? 'default'
      const base = tag === 'headerReference' ? 'header' : 'footer'
      const key = type === 'first' ? (base === 'header' ? 'firstHeader' : 'firstFooter') : type === 'even' ? (base === 'header' ? 'evenHeader' : 'evenFooter') : base
      hf[key] = id
    }
  }
  const out: SectExtra = { hf }
  if (onOff(kid(sectPr, 'titlePg'))) out.titlePg = true
  const pn = kid(sectPr, 'pgNumType')
  const start = num(pn?.a.start)
  if (start !== undefined && Number.isFinite(start)) out.pgStart = Math.max(0, Math.min(start, 1e6))
  if (pn?.a.fmt) out.pgFmt = pn.a.fmt
  const pb = kid(sectPr, 'pgBorders')
  if (pb) {
    const side = (n: string) => border(kid(pb, n)) ?? undefined
    const sp = (n: string) => Math.max(0, Math.min(num(kid(pb, n)?.a.space, 0)!, 31))
    const borders: PageBorders = {
      top: side('top'), right: side('right'), bottom: side('bottom'), left: side('left'),
      space: [sp('top'), sp('right'), sp('bottom'), sp('left')],
      from: pb.a.offsetFrom === 'page' ? 'page' : 'text',
      ...(pb.a.display ? { display: pb.a.display } : {}),
    }
    if (borders.top || borders.right || borders.bottom || borders.left) out.borders = borders
  }
  const va = kid(sectPr, 'vAlign')?.a.val
  if (va === 'center' || va === 'bottom' || va === 'both') out.vAlign = va
  const footnotes = notePr(kid(sectPr, 'footnotePr'))
  const endnotes = notePr(kid(sectPr, 'endnotePr'))
  if (footnotes) out.footnotePr = footnotes
  if (endnotes) out.endnotePr = endnotes
  const ln = kid(sectPr, 'lnNumType')
  const by = num(ln?.a.countBy)
  if (by !== undefined && by >= 1 && by <= 1e6) {
    // (the file gives the number before the first one)
    const before = num(ln!.a.start)
    const at = num(ln!.a.distance)
    const restart = ln!.a.restart
    out.lineNumbers = {
      by: Math.floor(by),
      first: before !== undefined && before >= 0 && before <= 1e6 ? Math.floor(before) + 1 : 1,
      restart: restart === 'newSection' || restart === 'continuous' ? restart : 'newPage',
      ...(at !== undefined && at > 0 ? { distance: Math.min(at, 31680) / 20 } : {}),
    }
  }
  // (without a type it says nothing: Word writes one of 18 pt into every document)
  const grid = kid(sectPr, 'docGrid')?.a
  const pitch = num(grid?.linePitch, 0)! / 20
  if (['lines', 'linesAndChars', 'snapToChars'].includes(grid?.type ?? '') && pitch >= 1 && pitch <= 1584) out.grid = pitch
  // (in 4096ths of a point)
  const chars = num(grid?.charSpace, 0)! / 4096
  if (grid?.type === 'linesAndChars' && chars && Math.abs(chars) <= 1584) out.chars = chars
  return out
}

type Crop = [number, number, number, number]

/** a picture's cut (parts of it: left, top, right, bottom); none where it cuts nothing, or would leave nothing of it */
function cropOf(c: Crop): Crop | undefined {
  const [l, t, r, b] = c
  return c.some((v) => v) && Math.max(l, t, r, b, l + r, t + b) < 1 ? c : undefined
}

const saysTrue = (v: string | undefined) => v === '1' || v === 'true'

/** whether a shape, picture or group says it is hidden, by its `cNvPr` */
const isHidden = (e: XEl | undefined) => !!e && saysTrue((kid(e, 'cNvPr') ?? kid(e.c[0], 'cNvPr'))?.a.hidden)

/** the text contents of the hidden members of a drawing */
function hiddenTexts(e: XEl | undefined, out = new Set<XEl>()): Set<XEl> {
  for (const c of e?.c ?? []) {
    if (isHidden(c)) for (const t of descAll(c, 'txbxContent')) out.add(t)
    else if (c.n !== 'txbxContent') hiddenTexts(c, out)
  }
  return out
}

/** the shapes, pictures and charts a group or a canvas holds, at any depth */
const shapeCount = (e: XEl): number => e.c.reduce((n, c) => n + (c.n === 'wsp' || c.n === 'pic' || c.n === 'graphicFrame' ? 1 : shapeCount(c)), 0)

/**
 * How high a float stands over others (`relativeHeight`; the `z-index` of VML counts the same way, from below zero for
 * those behind the text), as Word has it: 0 is as good as 1, and all from the highest place on are one
 */
const stackOf = (v: number): Pick<Float, 'z'> => (v > 1 ? { z: Math.min(Math.round(v), PLACES - 1) } : {})

/** where a DrawingML anchor stands and how text goes around it */
function anchorFloat(a: XEl): Float {
  const emu = (v: string | undefined) => emuToPt(num(v, 0))
  const pos = (tag: string) => {
    const e = kid(a, tag)
    const off = kid(e, 'posOffset')
    const al = kid(e, 'align')
    const pct = kid(e, tag === 'positionH' ? 'pctPosHOffset' : 'pctPosVOffset')
    return { rel: e?.a.relativeFrom ?? (tag === 'positionH' ? 'column' : 'paragraph'), off: off ? emuToPt(Number(off.t.trim()) || 0) : 0, al: al ? al.t.trim() : undefined, pct: pct ? (Number(pct.t.trim()) || 0) / 100000 : undefined }
  }
  const h = pos('positionH')
  const v = pos('positionV')
  // (in thousandths of a percent; 0: none is said, and `wp:extent` is the size)
  const share = (tag: string, of: string, from: string): Share | undefined => {
    const e = kid(a, tag)
    const n = Number(kid(e, of)?.t.trim()) / 100000
    return n > 0 ? [Math.min(n, 100), e!.a.relativeFrom ?? from] : undefined
  }
  const [sw, sh] = [share('sizeRelH', 'pctWidth', 'margin'), share('sizeRelV', 'pctHeight', 'margin')]
  const simple = a.a.simplePos === '1' ? kid(a, 'simplePos') : undefined
  let wrap: Float['wrap'] = 'none'
  let side: string | undefined
  for (const c of a.c) {
    if (c.n === 'wrapSquare' || c.n === 'wrapTight' || c.n === 'wrapThrough') {
      wrap = c.n === 'wrapSquare' ? 'square' : c.n === 'wrapTight' ? 'tight' : 'through'
      side = c.a.wrapText
    } else if (c.n === 'wrapTopAndBottom') wrap = 'topAndBottom'
  }
  return {
    hRel: simple ? 'page' : h.rel, x: simple ? emu(simple.a.x) : h.off, ...(h.al && !simple ? { hAlign: h.al } : {}),
    vRel: simple ? 'page' : v.rel, y: simple ? emu(simple.a.y) : v.off, ...(v.al && !simple ? { vAlign: v.al } : {}),
    wrap, ...(side ? { side } : {}),
    ...(h.pct !== undefined && !simple ? { xPct: h.pct } : {}), ...(v.pct !== undefined && !simple ? { yPct: v.pct } : {}),
    ...(sw || sh ? { size: { ...(sw ? { w: sw } : {}), ...(sh ? { h: sh } : {}) } } : {}),
    ...(a.a.behindDoc === '1' || a.a.behindDoc === 'true' ? { behind: true } : {}),
    ...stackOf(num(a.a.relativeHeight, 0)!),
    ...(a.a.layoutInCell === '0' || a.a.layoutInCell === 'false' ? { outOfCell: true } : {}),
    dist: [emu(a.a.distT), emu(a.a.distR), emu(a.a.distB), emu(a.a.distL)],
  }
}

/** a VML shape's CSS position as a float (absolute only), with the Office properties of its style */
function vmlFloat(style: string | undefined, wrapEl: XEl | undefined): Float | undefined {
  if (!style || !/position\s*:\s*absolute/i.test(style)) return undefined
  const prop = (k: string) => new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([^;]+)`, 'i').exec(style)?.[1].trim()
  const len = (k: string) => {
    const v = prop(k)
    const neg = v?.startsWith('-')
    const l = v ? cssLen(`${k}:${neg ? v.slice(1) : v}`, k) ?? 0 : 0
    return neg ? -l : l
  }
  const hAl = prop('mso-position-horizontal')
  const vAl = prop('mso-position-vertical')
  const z = Number(prop('z-index') ?? 0)
  const wt = wrapEl?.a.type
  const wrap: Float['wrap'] = wt === 'square' ? 'square' : wt === 'tight' ? 'tight' : wt === 'through' ? 'through' : wt === 'topAndBottom' ? 'topAndBottom' : 'none'
  return {
    hRel: prop('mso-position-horizontal-relative') ?? 'column', x: len('margin-left') + len('left'), ...(hAl && hAl !== 'absolute' ? { hAlign: hAl } : {}),
    vRel: prop('mso-position-vertical-relative') ?? 'paragraph', y: len('margin-top') + len('top'), ...(vAl && vAl !== 'absolute' ? { vAlign: vAl } : {}),
    wrap, ...(wrap === 'none' && z < 0 ? { behind: true } : {}), ...stackOf(z < 0 ? z + PLACES : z), dist: [0, 9, 0, 9],
  }
}

// runs inside w:del / w:moveFrom count: deleted text is shown (tracked changes) and written back
const RUN_STOP = new Set(['p', 'oMath', 'oMathPara', 'pPr', 'rPr', 'r', 'fldSimple'])
/** inline elements that stand in the run order like a run: kept as a whole, copied verbatim on write-back */
const RUN_LIKE = new Set(['r', 'oMath', 'oMathPara', 'fldSimple'])

/** Runs of a paragraph in preorder (the ordinal is the run's identity for write-back). */
export function collectRuns(p: XEl): Map<XEl, number> {
  const m = new Map<XEl, number>()
  const rec = (n: XEl) => {
    for (const c of n.c) {
      if (RUN_LIKE.has(c.n)) m.set(c, m.size)
      if (!RUN_STOP.has(c.n)) rec(c)
    }
  }
  rec(p)
  return m
}

/** the text of an element made of runs (a simple field, ruby), tabs and breaks as the converter reads them */
function textOfRuns(e: XEl): string {
  let s = ''
  for (const c of e.c) if (!/^(rPr|rubyPr|rt)$/.test(c.n)) s += runText(c.n, () => c.t, c.a.type) ?? textOfRuns(c)
  return s
}

/**
 * What the converter knows of the complex fields of one paragraph before it reads them: the runs lying inside a PAGE /
 * NUMPAGES field (begin … end), which the converter models as one field (every other field run is kept as it is); the
 * `begin` marks of the fields that end in the paragraph, and of those PAGE / NUMPAGES ones. A field left open at the
 * end of the list is none of them: the file never ends it, as far as can be told, and nothing is hidden because of it.
 */
function pageFieldRuns(runs: Iterable<XEl>, cut = false): { runs: Set<XEl>; closed: Set<XEl>; paged: Set<XEl>; form?: boolean } {
  type Open = { instr: string; gone?: string; from: number; phase: 'instr' | 'result'; mark: XEl; ended?: boolean }
  const out = new Set<XEl>()
  const closed = new Set<XEl>()
  const paged = new Set<XEl>()
  // (the runs read so far, once; a field keeps where its own start: the work does not grow with the fields left open)
  const all: XEl[] = []
  /** one of them has the data of a form field */
  let form = false
  const open: Open[] = []
  /** the open fields still in their instruction (the last is the innermost) */
  const inInstr: Open[] = []
  // (the runs of each such field, as where they start and end: fields inside one another share their runs, which are
  // put in the set once at the end, not once for each field around them)
  const found: { f: Open; to: number; around: Open | undefined }[] = []
  for (const r of runs) {
    if (r.n !== 'r') continue
    all.push(r)
    for (const c of r.c) {
      if (c.n === 'fldChar') {
        if (c.a.fldCharType === 'begin') {
          const f: Open = { instr: '', from: all.length - 1, phase: 'instr', mark: c }
          open.push(f)
          inInstr.push(f)
          form ||= c.c.some((x) => x.n === 'ffData')
        } else if (c.a.fldCharType === 'separate' && open.length) {
          const top = open[open.length - 1]
          if (top.phase === 'instr') inInstr.pop()
          top.phase = 'result'
        } else if (c.a.fldCharType === 'end') {
          const f = open.pop()
          if (f?.phase === 'instr') inInstr.pop()
          if (f) {
            f.ended = true
            closed.add(f.mark)
            if (fieldKind(instrOf(f))) found.push({ f, to: all.length, around: inInstr[inInstr.length - 1] })
          }
        }
      } else if ((c.n === 'instrText' || c.n === 'delInstrText') && open.length && open[open.length - 1].phase === 'instr') {
        const f = open[open.length - 1]
        if (c.n === 'instrText') f.instr += c.t
        else f.gone = (f.gone ?? '') + c.t
      }
    }
  }
  // (a field inside the instruction of another is not one the converter models: its runs are kept as they are; in a
  // part with fields that are never ended (`cut`), inside one of those it is: nothing makes it part of an instruction)
  const spans = found.filter(({ around }) => (cut ? !around?.ended : !around))
  for (const { f } of spans) paged.add(f.mark)
  if (!spans.length) return { runs: out, closed, paged, form }
  const edge = new Int32Array(all.length + 1)
  for (const { f, to } of spans) {
    edge[f.from]++
    edge[to]--
  }
  for (let i = 0, inside = 0; i < all.length; i++) {
    inside += edge[i]
    if (inside > 0) out.add(all[i])
  }
  return { runs: out, closed, paged, form }
}

/**
 * The source run's own properties, all of them, as a signature: runs read from source runs that hold different ones are
 * not joined. Two runs can look alike and write differently: bold of the run's own under a bold style looks as the
 * style's bold does, and joined, the run took its neighbour's source and lost its own bold (seen when the style went).
 * A hash: only compared, it carries none of the file's values to the views.
 */
function rprSig(rPr: XEl | undefined): string | undefined {
  let sig: string | undefined
  for (const c of rPr?.c ?? []) (sig ??= ''), (sig += c.n + JSON.stringify(c.a) + ';')
  return sig === undefined ? undefined : hexOf(hash128(sig), 16)
}

const pick = (o: { src?: SrcRef }, _k: 'src'): { src?: SrcRef } => (o.src ? { src: o.src } : {})

/** what the words of one line are written as in a run: text, and the two hyphens that are elements of their own */
const WORDS = new Set(['t', 'delText', 'noBreakHyphen', 'softHyphen'])
/** run children the converter reads (or that carry nothing): any other child makes the run one to keep as it is */
const RUN_KNOWN = new Set([
  'rPr', 'fldChar', 'instrText', 'delInstrText', 't', 'delText', 'tab', 'ptab', 'br', 'cr', 'noBreakHyphen', 'softHyphen', 'sym', 'drawing', 'commentReference',
  'pict', 'object', 'footnoteReference', 'endnoteReference', 'lastRenderedPageBreak', 'annotationRef', 'footnoteRef', 'endnoteRef', 'separator',
  'continuationSeparator', 'contentPart', 'ruby',
])
// (not w:pgNum, w:dayShort, w:monthLong…: the current page number and date of the legacy header fields are shown by Word and
// carry no text here, so a run of one is kept as it is, or an edit of the paragraph would drop it)

/** Paragraphs of a body item (root included) in preorder. */
export function collectParas(roots: XEl[], into = new Map<XEl, number>()): Map<XEl, number> {
  const rec = (n: XEl) => {
    if (n.n === 'p') into.set(n, into.size)
    for (const c of n.c) rec(c)
  }
  for (const r of roots) rec(r)
  return into
}

/** the look of a list marker: the paragraph mark's (`markRs`) with its level's, never underlined, highlighted or boxed */
export function markerLook(markRs: RunStyle, levelRs: RunStyle | undefined): RunStyle {
  const ms = merge<RunStyle>(markRs, levelRs)
  for (const k of ['u', 'uc', 'hl', 'bdr', 'em'] as const) delete ms[k]
  return ms
}

export function markerOf(numbering: Numbering, num: NumPr, markRs: RunStyle): { marker: ListMarker; lst: 'bullet' | 'number' } | undefined {
  const listed = numbering.next(num.numId, num.ilvl)
  if (!listed) return undefined
  const s = markerLook(markRs, listed.level.rs)
  const font = /^[!-\xff\uf021-\uf0ff]$/.test(listed.level.text) ? symbolFontOf(s.font) : undefined
  return {
    marker: { text: listed.level.suff === 'space' ? listed.text + ' ' : listed.text, ...(font ? { sym: { font, char: (0xf000 | listed.level.text.charCodeAt(0)).toString(16).toUpperCase() } } : {}), s, tab: listed.level.suff === 'tab', ...(listed.level.jc ? { jc: listed.level.jc } : {}), ...(listed.level.fmt === 'bullet' ? {} : { num: { n: listed.n, fmt: listed.fmt } }), list: num.numId },
    lst: listed.level.fmt === 'bullet' ? 'bullet' : 'number',
  }
}

const CHANGE_NAMES: ReadonlySet<string> = new Set(['ins', 'moveTo', 'del', 'moveFrom'])

/** the mark of what stands in the change element `c`, inside what has the mark `around` */
function changeMark(c: XEl, around: TrackMark | undefined): TrackMark {
  const id = markId(c.a.id)
  const tc: TrackMark = { k: c.n === 'ins' || c.n === 'moveTo' ? 'ins' : 'del', id, author: c.a.author, date: c.a.date, ...(c.a.dateUtc ? { utc: c.a.dateUtc } : {}), ...(c.n === 'moveTo' || c.n === 'moveFrom' ? { mv: true } : {}) }
  // a deletion inside an insertion: both stay (rejecting everything must take the text out)
  if (tc.k === 'del' && around?.k === 'ins') tc.ins = around
  return tc
}

/** the tracked change of a row or a cell, as its properties `pr` have it: put in (`ins`), deleted (`del`), or put in and deleted since */
function changeIn(pr: XEl | undefined, ins: string, del: string): TrackMark | undefined {
  const mark = (name: string, k: TrackMark['k']): TrackMark | undefined => {
    const c = kid(pr, name)
    return c && { k, id: markId(c.a.id), author: c.a.author, date: c.a.date, ...(c.a.dateUtc ? { utc: c.a.dateUtc } : {}) }
  }
  const [put, gone] = [mark(ins, 'ins'), mark(del, 'del')]
  return gone && put ? { ...gone, ins: put } : (gone ?? put)
}

/** whether the paragraph has, beside its text, something that goes with it when it is removed (see `Paragraph.holds`) */
function holdsMarks(el: XEl): boolean {
  // (Word's own `_GoBack`, where the caret was last, is nothing to keep)
  const skipped = new Set<string | undefined>()
  const walk = (x: XEl): boolean =>
    x.c.some((c) => {
      if (c.n === 'bookmarkStart' && c.a.name === '_GoBack') {
        skipped.add(c.a.id)
        return false
      }
      if (c.n === 'bookmarkEnd') return !skipped.has(c.a.id)
      return c.n === 'bookmarkStart' || c.n === 'commentRangeStart' || c.n === 'commentRangeEnd' || c.n === 'commentReference' || c.n === 'sectPr' || walk(c)
    })
  return walk(el)
}

/** what a WordArt shape says of its text; its turn is its own, not that of a group it is in */
function wordArt(art: XEl): WordArt {
  const tp = artPath(art)!
  const font = /font-family\s*:\s*&quot;([^&;]+)&quot;|font-family\s*:\s*"?([^";]+)"?/i.exec(tp.a.style ?? '')
  const says = (what: string, value: RegExp) => value.test(new RegExp(`(?:^|;)\\s*font-${what}\\s*:\\s*([^;]+)`, 'i').exec(tp.a.style ?? '')?.[1] ?? '')
  const rot = vmlRotation(/(?:^|;)\s*rotation\s*:\s*([^;]+)/i.exec(art.a.style ?? '')?.[1]?.trim())
  // (one with no fill is an outline: drawn in the color of its line)
  const color = /^f/i.test(art.a.filled ?? '') ? (vmlColor(art.a.strokecolor) ?? '#000000') : vmlColor(art.a.fillcolor)
  const op = desc(art, 'fill')?.a.opacity
  const part = op ? (op.endsWith('f') ? Number(op.slice(0, -1)) / 65536 : op.endsWith('%') ? Number(op.slice(0, -1)) / 100 : Number(op)) : NaN
  return {
    text: tp.a.string!.replace(/\r\n?/g, '\n').trim(),
    ...(font ? { font: cssFont((font[1] ?? font[2]).trim()) } : {}),
    ...(says('weight', /^\s*(bold|[6-9]00)/i) ? { b: true } : {}),
    ...(says('style', /^\s*(italic|oblique)/i) ? { i: true } : {}),
    ...(color ? { color } : {}),
    ...(Number.isFinite(part) ? { opacity: Math.max(0, Math.min(1, part)) } : {}),
    ...(rot ? { rot } : {}),
  }
}

const isClear = (v: string | undefined): v is Clear => v === 'all' || v === 'left' || v === 'right'

export class Converter {
  /** the mark left behind a page break takes no line: said of the body's converter, unless the file asks for one */
  markFree = false
  /** the text is that of the document's columns: a column break splits a paragraph, as a page break does */
  columns = false
  /** how the margins of the sections are meant: of the body's converter (`DocxDocument.margins`) */
  margins: MarginSettings = {}
  private fields: FieldState[] = []
  private fieldSeq = 0
  /** the numbers of the fields begun and not ended (yet): once everything is read, those of fields the file never ends */
  readonly openFields = new Set<number>()

  /** the text of fields the file never ends, in `blocks` read by this converter, as written (see `unfield`) */
  unfield(blocks: Block[]): void {
    if (this.openFields.size) unfield(blocks, this.openFields)
  }
  private tableLayer?: Layer
  /** the tracked change (w:ins / w:del) the runs being read belong to */
  private tc?: TrackMark
  /** the w:hyperlink the runs being read lie in */
  private lk?: string
  private boxDepth = 0
  /** the wrapper elements (content control, smart tag…) the runs being read lie in, by number */
  private wraps: number[] = []
  /** how many content controls that show their prompt the runs being read lie in */
  private prompts = 0
  /** how many of them are content controls or tags, which text can be put back into (see `Stands.sd`) */
  private tagged = 0
  private wrapSeq = 0
  /** points (bookmarks, ranges…) met so far: the text either side of one is not one run (see `rp`) */
  private pointSeq = 0
  private tableDepth = 0
  /** what is read is the text of a table cell, not of a text box in it: Word breaks no page and no column there */
  private inCell = false
  /** the shapes the groups of this part's drawings may still hold together (see `PART_SHAPES`) */
  private shapesLeft = { shapes: PART_SHAPES }
  /** about how wide (pt) the text is where a table is read: in a cell of one with a grid, the cell */
  private room = TEXT_WIDTH
  private cur?: { pid?: number; runs: Map<XEl, number>; forced?: ConvHooks['forced']; rec: ParaRecord }
  /** inlines made so far (a run that makes none is kept as an opaque one) */
  private made = 0
  /** runs of the paragraph being read that lie inside a field modeled as one */
  private inField = new Set<XEl>()
  /** the `begin` marks of the paragraph being read: those of fields that end in it, and of PAGE / NUMPAGES ones among them */
  private fieldMarks = { closed: new Set<XEl>(), paged: new Set<XEl>() }
  /** what the check boxes and lists of a form in it show, by the mark of their field (see `formFields`) */
  private forms?: ReturnType<typeof formFields>['shown']
  /** comment threads whose range is open at this point of the body, in the order they opened */
  private open: string[] = []
  /** threads whose range was seen */
  readonly seen = new Set<string>()
  /** the comment marks met in the paragraph of the body being read, whose own they are (a text box's are its paragraph's) */
  private paraMarks?: { start: Set<string>; end: Set<string> }

  constructor(
    private styles: StyleSheet,
    private numbering: Numbering,
    private theme: Theme,
    private rels: Rels,
    private hooks: ConvHooks = {},
  ) {
    if (hooks.forced?.asRead) this.open = [...hooks.forced.asRead.open]
  }

  /** comment marks are read from the XML: the body's, and a paragraph of the file converted again as read */
  private get readsMarks(): boolean {
    return !!this.hooks.comment && (!this.hooks.forced || !!this.hooks.forced.asRead)
  }

  /** a thread's range or reference was met: whether it was the first time */
  private see(id: string): boolean {
    if (this.seen.has(id) || this.hooks.forced?.asRead?.before(id)) return false
    this.seen.add(id)
    this.hooks.seen?.(id)
    return true
  }

  blocks(el: XEl, out: Block[]): void {
    switch (el.n) {
      case 'p':
        this.paragraph(el, out)
        break
      case 'tbl':
        out.push(this.table(el))
        break
      case 'sdt': {
        const prompt = showsPrompt(el) ? 1 : 0
        this.prompts += prompt
        for (const c of kid(el, 'sdtContent')?.c ?? []) this.blocks(c, out)
        this.prompts -= prompt
        break
      }
      case 'commentRangeStart':
      case 'commentRangeEnd':
        this.rangeMark(el)
        break
      case 'bookmarkStart':
        // (between paragraphs: it marks the next one)
        if (el.a.name && el.a.name !== '_GoBack' && this.bookmarks.length < 10_000) this.bookmarks.push(el.a.name)
        break
      default:
        if (BLOCK_WRAPS.has(el.n)) for (const c of el.c) this.blocks(c, out)
    }
  }

  /** bookmarks met between blocks, given to the next paragraph */
  private bookmarks: string[] = []

  /** a comment range opens or closes (generated paragraphs carry their marks in `forced.map` instead) */
  private rangeMark(el: XEl) {
    if (!this.readsMarks) return
    const id = this.hooks.comment!(el.a.id)
    if (!id) return
    if (el.n === 'commentRangeStart') {
      if (!this.open.includes(id)) this.open.push(id)
      this.see(id)
      this.paraMarks?.start.add(id)
    } else {
      this.open = this.open.filter((x) => x !== id)
      this.paraMarks?.end.add(id)
    }
  }

  /** comment threads covering what is converted now */
  private marks(): string[] | undefined {
    return this.open.length ? [...this.open] : undefined
  }

  /** how the properties `pPr` make a paragraph look */
  private paraLook(pPr: XEl | undefined, layer: ParaRecord['layer']) {
    const d = readPPr(pPr)
    const st = this.styles.para(d.styleId)
    const numPr = d.numPr ?? st.numPr
    const level = numPr && numPr.numId !== '0' ? this.numbering.level(numPr.numId, numPr.ilvl) : undefined
    const ps = mergePs(this.styles.docPs, layer?.ps, st.ps, level?.ps, d.ps)
    // (the stops taken away are not stops of the paragraph)
    if (ps.tabs) {
      const tabs = ps.tabs.filter((t) => t.a !== 'clear')
      if (tabs.length) ps.tabs = tabs
      else delete ps.tabs
    }
    // (only now: the alignment may be a style's, and the direction the paragraph's)
    if (ps.bidi && ps.align) ps.align = mirrored(ps.align, true)
    return { d, st, numPr, level, ps }
  }

  paragraph(el: XEl, out: Block[]): void {
    const pPr = kid(el, 'pPr')
    const forced = this.hooks.forced?.root === el ? this.hooks.forced : undefined
    const layer = forced ? forced.layer : this.tableLayer
    const { d, st, numPr, level, ps } = this.paraLook(pPr, layer)
    const base = overStyles(merge<RunStyle>(this.styles.docRs, layer?.rs), st.rs, this.styles.docRs)
    const markRs = merge<RunStyle>(base, readRPr(kid(pPr, 'rPr'), this.theme))
    const markLook = wholeLook(markRs)
    const sid = d.styleId ?? this.styles.defaultPara ?? ''
    const code = this.styles.code(sid)
    let cur: Paragraph = { t: 'p', ps, runs: [], markSz: markLook.sz, markFont: markLook.font, sid, ...(code !== undefined ? { code } : {}) }
    if (ps.pageBreakBefore) cur.pb = true
    const line = this.hooks.partLines?.get(el)
    if (line !== undefined) cur.line = line
    // the bookmarks starting in it (or just before it), for links and page references of the PDF layout
    const bm = this.bookmarks
    this.bookmarks = []
    // where each stands: the part (a page break begins another) and the run of it. One met waits for the next content
    const stands = new Map<string, { part: Paragraph; run: number }>()
    const waits = [...bm]
    const stand = (run: number) => {
      for (const name of waits.splice(0)) if (!stands.has(name)) stands.set(name, { part: cur, run })
    }
    for (const b of descAll(el, 'bookmarkStart')) if (b.a.name && b.a.name !== '_GoBack' && bm.length < 1000) bm.push(b.a.name)
    let lst: 'bullet' | 'number' | undefined
    const numberIt = () => {
      if (!level || !numPr) return
      if (forced) {
        lst = level.fmt === 'bullet' ? 'bullet' : 'number'
        if (forced.marker) first.marker = forced.marker
        else first.marker = { text: level.fmt === 'bullet' ? '•' : '', s: markerLook(markRs, level.rs), tab: level.suff === 'tab' }
      } else {
        const m = markerOf(this.numbering, numPr, markRs)
        if (m) {
          first.marker = m.marker
          lst = m.lst
        }
      }
      if (lst) {
        first.lst = lst
        first.ilvl = numPr.ilvl
      }
    }
    // (a paragraph whose mark is hidden takes its number once it is known that something of it shows)
    const first = cur
    // (nor is it known yet of one that ends a section whether it is empty; one with a text box is not)
    const late = !!markRs.vanish || (!!d.sectPr && !descAll(el, 'txbxContent').length)
    if (!late) numberIt()
    const rec: ParaRecord = {
      layer,
      num: numPr && numPr.numId !== '0' ? numPr : undefined,
      ro: this.fields.length > 0 || this.boxDepth > 0 || this.tableDepth > 1,
      sid,
      lst,
      marker: cur.marker,
      markRs,
    }
    if (forced) forced.rec = rec
    const pid = forced ? forced.pid : this.hooks.para?.(el, rec, this.tableDepth + this.boxDepth > 0)
    if (pid !== undefined) cur.pid = pid
    // a paragraph of the body, read: the threads it has to do with (see `ParaCm`)
    const cmOf = !forced && pid !== undefined && this.hooks.paraCm ? { open: this.open.length ? [...this.open] : undefined, outer: this.paraMarks } : undefined
    if (cmOf) this.paraMarks = { start: new Set(), end: new Set() }
    const saved = this.cur
    this.cur = { pid, runs: collectRuns(el), forced, rec }
    // (one converted again by itself: only a cell gives its text a layer)
    if (forced) this.inCell = !!layer
    const savedField = this.inField
    const savedMarks = this.fieldMarks
    const scan = pageFieldRuns(this.cur.runs.keys(), !!this.hooks.fieldsCut)
    this.inField = scan.runs
    this.fieldMarks = scan
    // (not in what is not shown, or is a page number's: the instruction of a field begun in a paragraph before)
    const savedForms = this.forms
    const form = scan.form && !this.fields[this.fields.length - 1]?.hid ? formFields(el, this.cur.runs.keys(), (instr) => !!fieldKind(instr), (r) => !!this.lookOf(r, base).vanish) : undefined
    this.forms = form?.shown
    for (const r of form?.runs ?? []) scan.runs.add(r)
    const parts: Paragraph[] = [cur]
    // comments without a range whose reference stands before any text: they take the next character
    let waiting: string[] = []
    const sink: Sink = {
      push: (x) => {
        if (waiting.length && (x.t === 'text' ? x.text : !hidden(x))) {
          const cm = [...new Set([...(x.cm ?? []), ...waiting])]
          waiting = []
          if (x.t === 'text' && x.text.length > 1) {
            sink.push({ ...x, text: x.text.slice(0, 1), cm })
            sink.push({ ...x, text: x.text.slice(1) })
            return
          }
          x = { ...x, cm }
        }
        this.made++
        if (x.t === 'text' || x.t === 'ref' || x.t === 'field') x = { ...x, s: spoken(x.s, x.t === 'field' ? '' : x.text, this.styles.docRs) }
        // pictures, boxes, fields, note references inside w:ins / w:del belong to the change too
        if (this.tc && x.t !== 'text' && !x.tc) x = { ...x, tc: this.tc } as Inline
        // and those in a link are part of it, as its text is
        if (this.lk && x.t !== 'text') x = { ...x, lk: this.lk } as Inline
        const runs = cur.runs
        const last = runs[runs.length - 1]
        if (x.t === 'text' && !x.cm) delete x.cm
        if (
          x.t === 'text' && last?.t === 'text' && last.href === x.href && last.lk === x.lk && last.rp === x.rp && last.mk === x.mk && last.fld === x.fld && last.fn === x.fn &&
          sameRecord(last.s, x.s) && sameRecord(last.d, x.d) && sameMarks(last.cm, x.cm) && sameSrc(last.in, x.in) && (!(this.hooks.forced || (last.src && this.hooks.pointed?.(last.src[0]))) || sameSrc(last.src, x.src)) && last.fi?.[0] === x.fi?.[0] && sameRecord(last.tc, x.tc)
        )
          last.text += x.text
        else runs.push(x)
        // (an object of no size is what a run holds that is not shown: the break's own run is one)
        if (waits.length && !(x.t === 'shape' && !x.w && !x.h)) stand(cur.runs.length - 1)
      },
      bookmark: (name) => {
        if (waits.length < 1000) waits.push(name)
      },
      markLast: (id) => {
        const runs = cur.runs
        const i = runs.length - 1
        const last = runs[i]
        if (!last || hidden(last)) {
          waiting.push(id)
          return
        }
        if (last.cm?.includes(id)) return
        const cm = [...(last.cm ?? []), id]
        if (last.t !== 'text' || last.text.length <= 1) runs[i] = { ...last, cm }
        else runs.splice(i, 1, { ...last, text: last.text.slice(0, -1) }, { ...last, text: last.text.slice(-1), cm })
      },
      last: () => cur.runs[cur.runs.length - 1],
      pageBreak: (br) => {
        // (the paragraph goes on in the next column: no first line, and no space above it)
        const { before, indFirst: _indFirst, ...rest } = ps
        // (the space above a paragraph that begins with a break goes with its text)
        const leads = this.columns && !this.boxDepth && !cur.runs.length && (parts.length === 1 || !!cur.leads)
        const on = br.col ? { ...rest, ...(leads && before !== undefined ? { before } : {}) } : ps
        cur = { t: 'p', ps: on, runs: [], ...(leads ? { leads } : {}), markSz: markLook.sz, markFont: markLook.font, pb: true, sid, ...(code !== undefined ? { code } : {}), ...(br.src || br.tc || br.lk || br.cm || br.col ? { br } : {}) }
        if (pid !== undefined) cur.pid = pid
        parts.push(cur)
      },
    }
    this.inlines(el.c, base, undefined, undefined, sink)
    stand(cur.runs.length)
    if (markRs.vanish) {
      // (one the editor wrote with nothing in it is where its caret is, not hidden text)
      if (parts.length === 1 && !first.pb && first.runs.every(drawsNothing) && !(forced && !first.runs.length)) {
        first.gone = rec.gone = true
        delete first.marker
      }
    }
    if (late && !rec.gone) {
      if (d.sectPr && parts.length === 1 && !first.runs.length) rec.ends = true
      else {
        numberIt()
        rec.lst = first.lst
        rec.marker = first.marker
      }
    }
    // an empty line of which the mark has a look of its own: what is typed there is written with it, and shown so at once
    if (pid !== undefined && kid(pPr, 'rPr')?.c.length) for (const part of parts) if (!part.runs.length) part.caret = { t: 'text', text: '', s: forced?.typed ? merge<RunStyle>(base, this.styles.char(kid(forced.typed, 'rStyle')?.a.val), readRPr(forced.typed, this.theme)) : markRs }
    // (one not met among the runs, in a text box say, stands at the paragraph's start)
    for (const part of parts) {
      const here = bm.filter((name) => (stands.get(name)?.part ?? parts[0]) === part)
      if (!here.length) continue
      part.bm = here
      const at = here.map((name) => stands.get(name)?.run ?? 0)
      if (at.some((run) => run)) part.bmAt = at
    }
    this.cur = saved
    this.inField = savedField
    this.fieldMarks = savedMarks
    this.forms = savedForms
    // the change of the paragraph mark: w:ins / w:del (or a move) in its properties, both for a deleted insertion
    let end: TrackMark | undefined
    for (const c of kid(pPr, 'rPr')?.c ?? []) if (CHANGE_NAMES.has(c.n)) end = changeMark(c, end)
    if (end) parts[parts.length - 1].end = end
    if (holdsMarks(el)) for (const part of parts) part.holds = true
    const change = pid !== undefined ? kid(pPr, 'pPrChange') : undefined
    if (change) {
      const { d, numPr, level, ps } = this.paraLook(kid(change, 'pPr'), layer)
      const { author, date, utc } = changeMark(change, undefined)
      const past: PriorLook = { from: pid!, pd: { old: true }, sid: d.styleId ?? this.styles.defaultPara ?? '', ps, ...(level ? { lst: level.fmt === 'bullet' ? 'bullet' : 'number', ilvl: numPr!.ilvl } : {}), ...(ps.pageBreakBefore ? { pb: true } : {}), author, date, utc }
      for (const part of parts) part.past = past
    }
    if (this.fields.length > 0) rec.ro = true
    if (cmOf) {
      const text = new Set<string>()
      for (const p of parts) for (const r of [...(p.br ? [p.br] : []), ...p.runs]) for (const id of r.cm ?? []) text.add(id)
      const list = (s: Set<string>) => (s.size ? [...s] : undefined)
      const cm: ParaCm = { open: cmOf.open, text: list(text), start: list(this.paraMarks!.start), end: list(this.paraMarks!.end) }
      this.paraMarks = cmOf.outer
      if (cm.open || cm.text || cm.start || cm.end) this.hooks.paraCm!(pid!, cm)
    }
    // (a page break that ends its paragraph leaves its mark alone behind it)
    // (of the body: not in a table cell, which has its layer, or a text box; headers and notes have their own converter)
    // (behind a column break it takes a line of the new column)
    if (parts.length > 1 && !cur.runs.length && this.markFree && !cur.br?.col && !layer && !this.boxDepth) {
      cur.mark = true
      delete cur.leads
    }
    for (const p of parts) {
      if (rec.ro) p.ro = true
      out.push(p)
    }
    if (d.sectPr) {
      this.hooks.section?.(d.sectPr, pid)
      out.push({ t: 'sect', page: pageSetup(d.sectPr, this.margins), kind: kid(d.sectPr, 'type')?.a.val ?? 'nextPage', sx: sectExtra(d.sectPr), ...(pid !== undefined ? { from: pid } : {}) })
    }
  }

  /** the text of a simple field's result, each piece with the tracked change it is in (`tc`: the one around `e`) */
  private resultOf(e: XEl, tc: TrackMark | undefined, out: [string, TrackMark | undefined][] = []): [string, TrackMark | undefined][] {
    for (const c of e.c) {
      if (c.n === 't' || c.n === 'delText') out.push([c.t, tc])
      else if (c.n !== 'rPr') this.resultOf(c, CHANGE_NAMES.has(c.n) ? changeMark(c, tc) : tc, out)
    }
    return out
  }

  /** source reference + user formatting (+ comment marks) of a run element */
  private srcOf(r: XEl): { src?: SrcRef; d?: RunSet; cm?: string[]; in?: SrcRef } {
    const cur = this.cur
    if (!cur) return { cm: this.marks() }
    const k = cur.runs.get(r)
    if (cur.forced) {
      const g = k === undefined ? undefined : cur.forced.map[k]
      // (the file's own paragraph: its marks are read, as from the file)
      if (cur.forced.asRead) return g ? { src: g.src, d: g.d, cm: this.marks() } : { cm: this.marks() }
      return g ? { src: g.src, d: g.d, cm: g.cm, ...(g.in ? { in: g.in } : {}) } : {}
    }
    if (k === undefined) return { cm: this.marks() }
    return cur.pid !== undefined ? { src: [cur.pid, k], cm: this.marks() } : { cm: this.marks() }
  }

  /** what an object made from element `e` carries: its source, the formatting the user gave it, the comment ranges it is in and where it stands */
  private objOf(e: XEl): { src?: SrcRef; d?: RunSet; cm?: string[]; in?: SrcRef } {
    const { src, d, cm, in: at } = this.srcOf(e)
    return { ...(src ? { src } : {}), ...(d ? { d } : {}), ...(cm ? { cm } : {}), ...(at ? { in: at } : {}) }
  }

  /** what `fld` says of a field's result: its instruction, where the layout or the view works the result out again */
  private lateValue(instr: string): string | undefined {
    if (LATE_FIELD.test(instr)) return instr.trim().slice(0, 200)
    if (instr.length > MAX_CODE || fieldKind(instr)) return undefined
    const code = resolveStyles(instr.trim(), (name) => this.styles.paragraphStyle(name))
    // (headers and footers only: in the body the result is text that is typed in, and the page shows what it holds)
    return this.hooks.partFields && isPageValue(code) ? code : undefined
  }

  /** the field the runs read now are of, where the part's fields are named (see `Stands.fi`) */
  private inPartField(): Stands['fi'] {
    const f = this.fields[this.fields.length - 1]?.told
    if (f) f.named = true
    return f?.fi
  }

  private inlines(children: XEl[], base: RunStyle, href: string | undefined, lk: string | undefined, sink: Sink): void {
    for (const c of children) {
      switch (c.n) {
        case 'r':
          this.run(c, base, href, lk, sink)
          break
        case 'hyperlink': {
          const id = c.a['r:id']
          const target = id ? this.rels.get(id)?.target : c.a.anchor ? '#' + c.a.anchor : undefined
          const link = id ? 'r:' + id : c.a.anchor ? 'a:' + c.a.anchor : undefined
          // (each w:hyperlink is its own: two of one target can differ in tooltip, frame…, and the writer carries those along)
          this.wraps.push(++this.wrapSeq)
          const outer = this.lk
          this.lk = link ?? lk
          this.inlines(c.c, base, target ?? href, link ?? lk, sink)
          this.lk = outer
          this.wraps.pop()
          break
        }
        case 'fldSimple': {
          // (one inside an instruction: that instruction is not read whole)
          const outer = this.fields[this.fields.length - 1]
          if (outer?.phase === 'instr') outer.unread = true
          const kind = fieldKind(c.a.instr ?? '')
          const r = kid(c, 'r')
          const s = merge(base, readRPr(kid(r, 'rPr'), this.theme))
          // changes that all of its result is in are the field's, as if they stood around it; others are only said of it
          const prev = this.tc
          let n = c
          const whole = () => {
            for (;;) {
              const inner = n.c.filter((x) => x.n !== 'proofErr')
              if (inner.length !== 1 || !CHANGE_NAMES.has(inner[0].n)) break
              this.tc = changeMark((n = inner[0]), this.tc)
            }
          }
          if (kind) {
            whole()
            const within = [...CHANGE_NAMES].map((name) => desc(n, name)).find(Boolean)
            const other = within ? changeMark(within, this.tc) : undefined
            const shown = this.resultOf(c, prev)
            const sides = shown.length ? sidesOf(shown) : undefined
            const fi = this.inPartField() ?? this.hooks.partFields?.get(c)
            sink.push({ t: 'field', kind, ...(fi ? { fi } : {}), ...fieldInstr(c.a.instr ?? ''), s, ...this.srcOf(c), ...(sides ? { result: sides[0] } : {}), ...(other ? { other, ...(sides ? { sides } : {}) } : {}) })
            this.tc = prev
          } else if (this.cur && !desc(c, 'drawing') && !desc(c, 'pict')) {
            const fi = this.inPartField() ?? this.hooks.partFields?.get(c)
            whole()
            // a field (DATE, MERGEFIELD…) shows its result and stays whole: one object, written back as it is
            const text = textOfRuns(c)
            const late = this.lateValue(c.a.instr ?? '')
            // (in a header, a result that is empty on one page may show text on another)
            if (text || (this.hooks.partFields && isPageValue(late))) sink.push({ t: 'ref', text, s, ...this.objOf(c), ...(this.tc ? { tc: this.tc } : {}), ...(late ? { fld: late } : {}), ...(fi ? { fi } : {}) })
            else {
              // (nothing is shown: there is no look for a format to change)
              const { d: _d, ...at } = this.objOf(c)
              sink.push({ t: 'shape', w: 0, h: 0, ...at, ...(this.tc ? { tc: this.tc } : {}), ...(fi ? { fi } : {}) })
            }
            this.tc = prev
          } else {
            this.inlines(c.c, base, href, lk, sink)
            // (one of a picture has its place in a header, as one with marks)
            const fi = this.inPartField() ?? this.hooks.partFields?.get(c)
            if (fi) sink.push({ t: 'shape', w: 0, h: 0, fi })
          }
          break
        }
        case 'ins':
        case 'moveTo':
        case 'del':
        case 'moveFrom': {
          const prev = this.tc
          this.tc = changeMark(c, prev)
          this.inlines(c.c, base, href, lk, sink)
          this.tc = prev
          break
        }
        case 'smartTag':
        case 'customXml':
        case 'bdo':
        case 'dir':
        case 'sdt': {
          // (the wrappers are kept by the writer; runs in different ones must not merge, see `rp`)
          this.wraps.push(++this.wrapSeq)
          this.tagged++
          const prompt = c.n === 'sdt' && showsPrompt(c) ? 1 : 0
          this.prompts += prompt
          this.inlines(c.n === 'sdt' ? kid(c, 'sdtContent')?.c ?? [] : c.c, base, href, lk, sink)
          this.prompts -= prompt
          this.tagged--
          this.wraps.pop()
          break
        }
        case 'commentRangeStart':
        case 'commentRangeEnd':
          this.rangeMark(c)
          break
        // a bookmark, a permission range, a move range: a point between two runs. The text on its two sides must not join
        // into one run (see `rp`), or the point would have no place left: the writer puts it back between the source runs
        // it stood between ("Pre <bookmarkStart/>marked<bookmarkEnd/> post" is not "Pre marked post")
        case 'bookmarkStart':
          if (c.a.name) sink.bookmark(c.a.name)
          this.pointSeq++
          break
        case 'bookmarkEnd':
        case 'permStart':
        case 'permEnd':
        case 'moveFromRangeStart':
        case 'moveFromRangeEnd':
        case 'moveToRangeStart':
        case 'moveToRangeEnd':
          this.pointSeq++
          break
        case 'oMath':
        case 'oMathPara': {
          const text = ommlText(c)
          // (the runs of an equation say their look each for itself: it is shown as the first says)
          const s = { ...latinLook(kids(desc(c, 'r'), 'rPr').reduce((all, rPr) => merge(all, readRPr(rPr, this.theme)), base)), i: true, font: '"Cambria Math", "STIX Two Math", serif' }
          // a formula of a Markdown file (ours): its TeX comes along, to be drawn and saved as it was written
          const math = mathOf(c.a)
          // an equation is one object: it is written back as it was, not as the flat text shown here
          if (this.cur) sink.push({ t: 'ref', text, s, eq: true, ...this.objOf(c), ...(this.tc ? { tc: this.tc } : {}), ...(math ? { math } : {}) })
          else if (text) sink.push({ t: 'text', text, s })
          break
        }
      }
    }
  }

  /** the look of a run, in text of the look `base` */
  private lookOf(r: XEl, base: RunStyle): RunStyle {
    const rPr = kid(r, 'rPr')
    return merge<RunStyle>(overStyles(base, this.styles.char(kid(rPr, 'rStyle')?.a.val), this.styles.docRs), readRPr(rPr, this.theme))
  }

  private run(r: XEl, base: RunStyle, href: string | undefined, lk: string | undefined, out: Sink): void {
    const rPr = kid(r, 'rPr')
    const s = this.lookOf(r, base)
    const { src, d, cm, in: stands } = this.srcOf(r)
    // every object of the run is in the comment ranges its text is in, and stands where it does
    const sink: Sink =
      cm || stands || this.tagged || this.hooks.partFields
        ? {
            ...out,
            push: (x) => {
              const fi = this.inPartField()
              out.push({ ...(x.t !== 'text' && cm ? { cm } : {}), ...(x.t !== 'text' && stands ? { in: stands } : {}), ...(this.tagged ? { sd: true } : {}), ...(fi ? { fi } : {}), ...x })
            },
          }
        : out
    const tc = this.tc
    const made = this.made
    // several objects in one run, or text next to one: each object is told which it is, or saving would write the whole run once per object
    const objs = src && src.length === 2 ? r.c.filter((c) => RUN_OBJECTS.has(c.n)) : []
    // (a comment's reference too: the writer writes it with its range, so no object of the run may carry it along)
    // (a page or column break in a table cell does nothing: the text around it goes on, and the break is kept as a piece of its own)
    const idle = (c: XEl) => this.inCell && c.n === 'br' && (c.a.type === 'page' || c.a.type === 'column')
    const shared =
      objs.length > 1 ||
      (objs.length === 1 && r.c.some((c) => RUN_TEXT.has(c.n) || (this.readsMarks && c.n === 'commentReference'))) ||
      (src?.length === 2 && r.c.some(idle) && r.c.filter((c) => RUN_TEXT.has(c.n) || RUN_OBJECTS.has(c.n)).length > 1)
    const texts = shared ? r.c.filter((c) => RUN_TEXT.has(c.n)) : []
    const marks = objs.some((c) => c.n === 'fldChar' || c.n === 'instrText' || c.n === 'delInstrText')
    const absTab = (pt: XEl): PTab => {
      const al = pt.a.alignment
      const ld = tabLeader(pt.a.leader)
      return { a: al === 'center' ? 'center' : al === 'right' ? 'right' : 'left', ...(ld ? { ld } : {}), ...(pt.a.relativeTo === 'indent' ? { indent: true } : {}) }
    }
    const objSrc = (c: XEl): SrcRef | undefined => (shared && src ? [src[0], src[1], objs.indexOf(c)] : src)
    /** the link the field whose separate mark `fc` ends with makes of its result */
    const linkOf = (fc = '') => {
      const f = fc.endsWith('s') ? this.fields[this.fields.length - 1] : undefined
      return f?.href !== undefined && f.whole && !this.lk ? { link: 'f:' + f.href } : {}
    }
    // what the run holds that is not read into text or an object is not lost: the run stays as an object that is written back as it is
    const keep = () => {
      if (this.made !== made || !src) return
      const fc = r.c.map((c) => (c.n === 'fldChar' ? (c.a.fldCharType?.[0] ?? '') : '')).join('')
      sink.push({ t: 'shape', w: 0, h: 0, src, ...(tc ? { tc } : {}), ...(fc ? { fc } : {}), ...linkOf(fc) })
    }
    if (tc && src && (s.vanish || this.inField.has(r))) (this.cur!.rec.held ??= []).push(src[1])
    if (s.vanish) return keep()
    if (r.c.some((c) => c.n === 'ruby')) {
      // ruby: the base text is shown, the run with its annotation stays whole
      const el = kid(r, 'ruby')!
      const text = textOfRuns(kid(el, 'rubyBase') ?? r)
      const guide = kid(el, 'rt')
      const rt = guide ? textOfRuns(guide).replace(/\s+/g, ' ').trim() : ''
      // (the size of the guide text is its runs' own, else that of the ruby, else half the text's)
      const pr = kid(el, 'rubyPr')
      // (where it stands is the ruby's to say, by the text below: raised with that once, not again by its own runs)
      const { pos: _pos, va: _va, ...own } = readRPr(kid(kid(guide, 'r'), 'rPr'), this.theme)
      const sz = own.sz ?? ((num(kid(pr, 'hps')?.a.val) ?? 0) / 2 || (s.sz ?? 11) / 2)
      const { u, uc, hl, shd, bdr, pos, em, va, rtl, cs, ...look } = s
      sink.push({ t: 'ref', text, s, ...(rt ? { ruby: { text: rt, s: { ...look, ...own, sz, szCs: own.szCs ?? sz } } } : {}), ...(src ? { src } : {}), ...(d ? { d } : {}), ...(tc ? { tc } : {}) })
      return
    }
    // a column break where text is in no column of the page (a header, a text box), a break that clears a float, an
    // absolute position tab: the run is kept whole (the text model has only '\n' and '\t')
    // (not an absolute tab beside a field's mark, which has a piece of its own, below)
    const inColumns = this.columns && !this.cur?.rec.layer && !this.tableDepth && !this.boxDepth
    const special = r.c.some((c) => c.n === 'br' && !idle(c) && (c.a.type === 'column' ? !inColumns : c.a.clear !== undefined))
    if (src && !this.fields.length && (special || (!marks && r.c.some((c) => c.n === 'ptab')))) {
      const pt = r.c.find((c) => c.n === 'ptab')
      const ptab = pt && absTab(pt)
      // several tabs in the run: what kind each is, in their order (null: a tab to the next stop)
      const all = pt ? r.c.filter((c) => c.n === 'ptab' || c.n === 'tab') : []
      const tabs = all.length > 1 ? all.map((c) => (c.n === 'ptab' ? absTab(c) : null)) : undefined
      const text = textOfRuns(r)
      const breaks = r.c.flatMap((c) => (c.n === 'cr' || (c.n === 'br' && c.a.type !== 'page') ? [c.n === 'br' && (c.a.type ?? 'textWrapping') === 'textWrapping' && isClear(c.a.clear) ? c.a.clear : null] : []))
      // (as many as the text has: else it is not known which is which)
      const clears = breaks.some((x) => x) && breaks.length === text.split('\n').length - 1 ? breaks : undefined
      sink.push({ t: 'ref', text, s, src, ...(d ? { d } : {}), ...(tc ? { tc } : {}), ...(ptab ? { ptab } : {}), ...(tabs ? { tabs } : {}), ...(clears ? { clears } : {}) })
      return
    }
    const rp = (rprSig(rPr) ?? '') + (this.wraps.length ? '|w' + this.wraps.join('.') : '') + (this.pointSeq ? '|m' + this.pointSeq : '') + (src && this.hooks.decided?.has(`${src[0]}:${src[1]}`) ? `|c${src[0]}.${src[1]}` : '') + (src && this.hooks.pointed?.(src[0]) ? '|p' : '') || undefined
    const mk = this.hooks.markdown ? kid(rPr, 'mdMark')?.a.v : undefined
    // the words of a picture a Markdown file names by an address: one picture, not text (see `away` of `Inline`)
    const away = this.hooks.markdown && !this.fields.length ? kid(rPr, 'mdPic')?.a : undefined
    // (it stands for the run whole: only for one that holds those words and nothing else)
    if (away?.u !== undefined && r.c.every((c) => c.n === 'rPr' || WORDS.has(c.n)) && textOfRuns(r) === awayWords({ alt: away.a, away: away.u })) {
      // (the link around the words is the picture's own only where it says so: else it is for who reads the file)
      const own = away.l ? href : undefined
      const alt = cleanAlt(away.a ?? '')
      sink.push({ t: 'img', target: '', w: 0, h: 0, away: cleanAddress(away.u), ...(alt ? { alt } : {}), ...(own ? { href: own } : {}), ...(lk ? { lk } : {}), ...(mk ? { mk } : {}), ...(cm ? { cm } : {}), ...(tc ? { tc } : {}) })
      return
    }
    const text = (t: string, style = s, link = href, fld?: string, fn?: number) =>
      sink.push({ t: 'text', text: t, s: style, href: link, lk: fieldLink && link !== href ? fieldLink : link === href ? lk : undefined, src, d, cm, ...(stands ? { in: stands } : {}), ...(this.tagged ? { sd: true } : {}), ...(this.prompts ? { ph: true } : {}), ...(tc ? { tc } : {}), ...(rp ? { rp } : {}), ...(fld ? { fld, fn } : {}), ...(mk ? { mk } : {}) })
    /** a field's mark or instruction that shares its run: a piece of its own (that of a page field is part of its one object) */
    const part = (c: XEl, fc?: string) => {
      if (shared && !this.inField.has(r)) sink.push({ t: 'shape', w: 0, h: 0, src: objSrc(c), ...(tc ? { tc } : {}), ...(fc ? { fc } : {}), ...linkOf(fc) })
    }
    /** what else of a shared run is in an instruction: not shown, and kept as a piece of its own */
    const unseen = (c: XEl, idle = false) => {
      if (shared && src && !this.inField.has(r)) sink.push({ t: 'shape', w: 0, h: 0, ...(idle ? { idle } : {}), src: [src[0], src[1], objs.length + texts.indexOf(c)], ...(tc ? { tc } : {}) })
    }
    /** a tab, a break or a hyphen: part of the result of a field worked out on each page where it is in one */
    const pageText = (t: string) => {
      const late = this.fields[this.fields.length - 1]?.late
      if (late && isPageValue(late.value)) text(t, s, href, late.value, late.n)
      else text(t)
    }
    const open = this.fields[this.fields.length - 1]
    if (open) inChange(open, tc)
    // the link a field whose marks are all in the paragraph makes of its result: the model names it `f:` and the address,
    // so that it can be removed and changed like a w:hyperlink's (the writer then takes the field's marks out)
    let fieldLink: string | undefined
    for (const c of r.c) {
      const f = this.fields[this.fields.length - 1]
      // only the result of the outermost field is shown: no instruction, and nothing of a field inside an instruction
      const hidden = !!f?.hid
      const inInstr = (n: number) => !!this.fields[n - 1]?.instrAny
      // (a tab, a hyphen, a symbol… in an instruction: not read into it, so its result is not worked out)
      if (f?.phase === 'instr' && !INSTR.has(c.n)) f.unread = true
      switch (c.n) {
        case 'fldChar': {
          const type = c.a.fldCharType
          // (a check box or a list of a form: one object, which stands for its field)
          const form = this.forms?.get(c)
          if (type === 'begin') {
            // (a sound part: every field is one, wherever it ends)
            const cut = !!this.hooks.fieldsCut
            const g: FieldState = { fi: this.hooks.partFields?.get(c), instr: '', whole: this.fieldMarks.closed.has(c), phase: 'instr', n: ++this.fieldSeq, closed: !cut || this.fieldMarks.closed.has(c), paged: !cut || this.fieldMarks.paged.has(c) }
            g.told = f?.told ?? (g.fi ? g : undefined)
            settle(g, f)
            inChange(g, tc)
            this.fields.push(g)
            this.openFields.add(g.n)
          } else if (type === 'separate' && f) {
            f.phase = 'result'
            f.kind = f.paged ? fieldKind(instrOf(f)) : undefined
            const link = linkField(f.instr)
            if (link) f.href = link
            if (!f.kind && !inInstr(this.fields.length - 1)) {
              // (one worked out on each page has to end where it begins: else each paragraph of its result showed it all)
              const value = this.lateValue(f.code ?? f.instr)
              if (value !== undefined && ((f.whole && !f.unread) || !isPageValue(value))) f.value = value
            }
            settle(f, this.fields[this.fields.length - 2])
            if (f.kind && !inInstr(this.fields.length - 1)) {
              sink.push({ t: 'field', kind: f.kind, ...fieldInstr(instrOf(f)), s, src, ...(d ? { d } : {}) })
              f.made = sink.last()
            }
          } else if (type === 'end') {
            if (f && f.phase === 'instr') {
              const kind = f.paged ? fieldKind(instrOf(f)) : undefined
              if (kind && !inInstr(this.fields.length - 1)) {
                sink.push({ t: 'field', kind, ...fieldInstr(instrOf(f)), s, src, ...(d ? { d } : {}) })
                f.made = sink.last()
              }
            }
            if (f) {
              // (a field nothing was made of, one with an empty result, still has its place in a header)
              // (in a header, a result that is empty on one page may show text on another)
              if (this.hooks.partFields && !f.resulted && isPageValue(f.value)) sink.push({ t: 'ref', text: '', s, src, fld: f.value, ...(d ? { d } : {}), ...(f.fi ? { fi: f.fi } : {}) })
              else if (f.fi && !f.named && !f.kind && !form) sink.push({ t: 'shape', w: 0, h: 0, fi: f.fi })
              otherChanges(f)
              // (the runs of a field inside another are that one's too)
              const around = this.fields[this.fields.length - 2]
              if (around) for (const x of f.marks?.values() ?? []) inChange(around, x)
              if (around?.phase === 'instr') nest(around, f)
            }
            this.fields.pop()
            this.openFields.delete(f?.n ?? 0)
          }
          part(c, type?.[0])
          // (at its end the field is no longer an open one, and says itself which it is)
          if (form) sink.push({ t: 'ref', text: form.text, s: form.sz ? { ...s, sz: form.sz } : s, form: true, src, ...(d ? { d } : {}), ...(f?.fi && f.told === f ? { fi: f.fi } : {}) })
          break
        }
        case 'instrText':
          if (f) f.instr += c.t
          if (f?.code !== undefined && f.code.length < MAX_CODE) f.code += c.t
          part(c)
          break
        case 'delInstrText':
          if (f) f.gone = (f.gone ?? '') + c.t
          part(c)
          break
        case 't':
        case 'delText':
          if (f?.kind && f.phase === 'result' && c.t) (f.shown ??= []).push([c.t, tc])
          if (hidden) {
            unseen(c)
            break
          }
          if (c.t) {
            fieldLink = f?.link !== undefined && f.whole && !this.lk ? 'f:' + f.link : undefined
            // (the result of a field the PDF layout works out again: its instruction comes along)
            const late = f?.late
            if (late) late.resulted = true
            text(c.t, s, f?.link ?? href, late?.value, late?.n)
          }
          break
        case 'ptab':
          if (hidden) part(c)
          // (a header is not read by the runs of its paragraphs: there each such tab is one all the same, and goes to its place)
          else if (shared || !src) sink.push({ t: 'ref', text: '\t', s, ptab: absTab(c), src: objSrc(c), ...(d ? { d } : {}), ...(tc ? { tc } : {}) })
          else text('\t')
          break
        case 'tab':
        case 'br':
        case 'cr':
        case 'noBreakHyphen':
        case 'softHyphen':
          if (idle(c)) {
            if (shared) unseen(c, true)
            else if (src) sink.push({ t: 'shape', w: 0, h: 0, idle: true, src, ...(tc ? { tc } : {}) })
          } else if (c.n === 'br' && (c.a.type === 'page' || (c.a.type === 'column' && inColumns))) sink.pageBreak({ ...(c.a.type === 'column' ? { col: true } : {}), ...pick({ src }, 'src'), ...(tc ? { tc } : {}), ...(this.lk ? { lk: this.lk } : {}), ...(cm ? { cm } : {}) })
          else if (hidden) unseen(c)
          else pageText(runText(c.n, () => '')!)
          break
        case 'sym': {
          // a symbol is an object of its own: shown as its glyph, but kept as the code and font the file has
          // (as text it was written back as the letter the code reads as in a normal font: Wingdings F0E0, an arrow, became "à")
          if (hidden) {
            part(c)
            break
          }
          const code = parseInt(c.a.char ?? '', 16)
          if (!code) break
          const font = c.a.font
          const sy: SymChar = { ...(font ? { font } : {}), char: c.a.char!.toUpperCase() }
          const picture = isSymbolFont(font)
          const shown = picture ? symbolChar(font!, code) : String.fromCharCode(code >= 0xf000 ? code - 0xf000 : code)
          // (a picture that is a character of Unicode is set in the font of the text: it shows where there is no symbol font too;
          // a space is as wide as that of the symbol font)
          const plain = picture && !/[\uE000-\uF8FF]/.test(shown)
          const style = { ...s, font: font && (!plain || shown === ' ') ? `"${font}", ${s.font ?? 'serif'}` : s.font, fontEa: undefined, fontCs: undefined, ...(picture ? { caps: false, smallCaps: false } : {}) }
          sink.push({ t: 'ref', text: shown, s: style, sym: sy, ...pick({ src: objSrc(c) }, 'src'), ...(d ? { d } : {}), ...(tc ? { tc } : {}) })
          break
        }
        case 'drawing':
          this.drawing(c, href, sink, objSrc(c), cm)
          break
        case 'commentReference': {
          // a comment without a range: it covers the character before it
          const id = this.readsMarks ? this.hooks.comment!(c.a.id) : undefined
          if (id && this.see(id)) sink.markLast(id)
          break
        }
        case 'pict':
        case 'object':
          this.vml(c, href, sink, objSrc(c))
          break
        case 'footnoteReference':
        case 'endnoteReference':
          sink.push({ t: 'ref', ...this.noteRef(c, r), s: { ...s, va: 'sup' }, src: objSrc(c), ...(d ? { d } : {}) })
          break
        case 'footnoteRef':
        case 'endnoteRef': {
          // a note's own mark (notes read for the PDF layout only)
          const mark = this.hooks.noteMark?.()
          if (mark) sink.push({ t: 'text', text: mark, s: { ...s, va: 'sup' }, nm: true })
          break
        }
      }
    }
    // the runs of a field the converter does not model as one (DATE, MERGEFIELD, TOC…), and runs made of markup it does not read
    // (and the text of a field nested in an instruction, which is not shown)
    if (r.c.some((c) => !RUN_KNOWN.has(c.n) || ((c.n === 'fldChar' || c.n === 'instrText' || c.n === 'delInstrText' || c.n === 't' || c.n === 'delText' || c.n === 'tab' || c.n === 'ptab') && !this.inField.has(r))) || r.a['#mc']) keep()
  }

  /**
   * What a note reference of the run `r` shows, and the note it calls: its number, or nothing where the note has a mark of
   * its own (w:customMarkFollows: `*`, `†`), which is the text after it.
   */
  private noteRef(c: XEl, r: XEl): { text: string; note?: NoteRef; own?: string } {
    const kind = c.n === 'footnoteReference' ? 'foot' : 'end'
    let own: string | undefined
    if (/^(1|true|on)$/.test(c.a.customMarkFollows ?? '')) {
      own = ''
      for (let i = r.c.indexOf(c) + 1; r.c[i]?.n === 't'; i++) own += r.c[i].t
      // (text that goes on in its run is not part of it)
      own = /^\S*/.exec(own)![0]
    }
    const shown = this.hooks.note?.(kind, c.a.id, own)
    if (this.cur && c.a.id !== undefined) (this.cur.rec.notes ??= []).push({ ref: [kind, c.a.id], own })
    return { text: own === undefined ? (shown ?? c.a.id ?? '*') : '', ...(c.a.id !== undefined ? { note: [kind, c.a.id] } : {}), ...(own === undefined ? {} : { own }) }
  }

  private target(id: string | undefined): string | undefined {
    if (!id) return undefined
    const rel = this.rels.get(id)
    return rel && !rel.external ? rel.target : undefined
  }

  private boxBlocks(roots: XEl[]): Block[] {
    const blocks: Block[] = []
    const saved = this.cur
    // (a link around the box is not one around what is written in it)
    const link = this.lk
    this.lk = undefined
    const { inCell } = this
    this.inCell = false
    this.boxDepth++
    for (const t of roots) for (const c of t.c) this.blocks(c, blocks)
    this.boxDepth--
    this.inCell = inCell
    this.lk = link
    this.cur = saved
    return blocks
  }

  private drawing(d: XEl, href: string | undefined, sink: Sink, src?: SrcRef, cm?: string[]): void {
    const box = kid(d, 'inline') ?? kid(d, 'anchor')
    if (!box) return
    const ext = kid(box, 'extent')
    const w = emuToPt(num(ext?.a.cx, 0))
    const h = emuToPt(num(ext?.a.cy, 0))
    const docPr = kid(box, 'docPr')
    const gd = path(box, 'graphic', 'graphicData')
    const fl = box.n === 'anchor' ? anchorFloat(box) : undefined
    // a shape, a group or a canvas of shapes: what a slide would draw of them
    const node = kid(gd, 'wsp') ?? kid(gd, 'wgp') ?? kid(gd, 'wpc')
    const read = (n: XEl) => this.readDrawing(n, w, h)
    // (a decorative picture has none, whatever a program left there)
    const alt = desc(docPr, 'decorative')?.a.val === '1' ? undefined : docPr?.a.descr || docPr?.a.title || undefined
    // hidden: the run is kept, and nothing of it is drawn (ECMA-376 `docPr/@hidden`)
    const hidden = saysTrue(docPr?.a.hidden) || isHidden(node ?? kid(gd, 'pic'))
    let txbx = descAll(gd, 'txbxContent')
    if (txbx.length) {
      if (hidden) return void sink.push({ t: 'box', w: 0, h: 0, blocks: [], hidden, src })
      // (nor the texts of the hidden members of a group)
      const unseen = hiddenTexts(gd)
      txbx = txbx.filter((t) => !unseen.has(t))
      return this.textBox(txbx, node ? read(node) : undefined, w, h, sink, src, fl, alt)
    }
    // (a shape filled with a picture is that picture, in the shape's outline; a group or a canvas with a picture is its
    // first picture's run, and is drawn whole)
    const blip = node?.n === 'wsp' ? desc(kid(node, 'spPr'), 'blip') : desc(gd, 'blip')
    const target = this.target(embedOf(blip))
    if (target) {
      const click = this.rels.get(kid(docPr, 'hlinkClick')?.a['r:id'] ?? '')?.target
      const sr = desc(gd, 'srcRect')
      const cut = (v: string | undefined) => Math.max(0, Math.min(num(v, 0)! / 100000, 1))
      const crop = sr && cropOf([cut(sr.a.l), cut(sr.a.t), cut(sr.a.r), cut(sr.a.b)])
      const pic = hidden ? undefined : (node ?? kid(gd, 'pic'))
      const drawn = pic && this.drawnPicture(read(pic), target)
      const several = node && node.n !== 'wsp' && shapeCount(node) > 1
      const held = several ? (node.n === 'wpc' ? 'canvas' : 'group') : undefined
      sink.push({ t: 'img', target, w, h, alt, href: click ?? href, src, rid: embedOf(blip), ...(cm ? { cm } : {}), ...(fl ? { fl } : {}), ...(crop ? { crop } : {}), ...drawn, ...(held ? { held } : {}), ...(hidden ? { hidden } : {}) })
      return
    }
    if (hidden) return void sink.push({ t: 'shape', w: 0, h: 0, hidden, src })
    // a linked picture: its frame (see `linkedFrame`), which says the address; nothing is fetched
    const linked = !node && kid(gd, 'pic') ? read(kid(gd, 'pic')!)?.drawing : undefined
    const at = linked?.els[0]
    if (linked && at?.t === 'shape' && at.linked) {
      const frame = linkedFrame(at.box, at.linked, alt)
      return void sink.push({ t: 'shape', w, h, diagram: { ...linked, els: [frame] }, alt: frame.alt, src, ...(fl ? { fl } : {}) })
    }
    const chart = desc(gd, 'chart')
    // (a chart or a diagram of a group or canvas is drawn in its frame there; one with no frame to draw it in is shown
    // as the drawing, as it was)
    const framed = !!node && !!(chart || desc(gd, 'relIds')) && !!read(node)?.drawing.els.some((e) => e.t === 'chart' || e.t === 'diagram' || e.t === 'placeholder')
    if (chart && !framed) {
      const model = this.hooks.chart?.(this.target(chart.a['r:id']) ?? '')
      sink.push({ t: 'shape', w, h, label: 'Chart', ...(model ? { chart: model } : {}), ...(alt ? { alt } : {}), src, ...(fl ? { fl } : {}) })
    }
    else if (desc(gd, 'relIds') && !framed) {
      const els = w && h ? this.hooks.diagram?.(this.target(desc(gd, 'relIds')!.a['r:dm']) ?? '', this.target(desc(gd, 'relIds')!.a['r:cs']) ?? '') : undefined
      // (drawn: it floats as its frame says; its label stays in the line, as it did)
      if (els) {
        const size = { w: (w * 4) / 3, h: (h * 4) / 3 }
        sink.push({ t: 'shape', w, h, label: 'Diagram', diagram: { t: 'diagram', box: { x: 0, y: 0, ...size }, ...size, els }, src, ...(fl ? { fl } : {}) })
      } else sink.push({ t: 'shape', w, h, label: 'Diagram', src })
    }
    else {
      // a shape of no text; one that says no outline, or a group that shows nothing, takes no room
      const drawing = node && read(node)?.drawing
      const outlined = !!(node && (node.n !== 'wsp' || path(node, 'spPr', 'prstGeom') || path(node, 'spPr', 'custGeom')))
      sink.push(outlined ? { t: 'shape', w, h, src, ...(drawing?.els.length ? { diagram: drawing } : {}), ...(alt ? { alt } : {}), ...(fl ? { fl } : {}) } : { t: 'shape', w: 0, h: 0, src })
    }
  }

  private readDrawing(node: XEl, w: number, h: number): ReadDrawing | undefined {
    const host: DrawingHost = {
      left: this.shapesLeft,
      chart: (target) => this.hooks.chart?.(target),
      diagram: (data, colors) => this.hooks.diagram?.(data, colors),
    }
    return readDrawing(node, this.rels, this.theme, w, h, host)
  }

  /** of a picture's run, what is drawn beyond its bitmap and crop: its look, or the whole group it stands in */
  private drawnPicture(read: ReadDrawing | undefined, target: string): Pick<Extract<Inline, { t: 'img' }>, 'look' | 'group'> {
    if (!read) return {}
    const { els } = read.drawing
    const shows = (e: SlideEl) => (e.t === 'pic' && e.target === target) || (e.t === 'shape' && e.fill?.t === 'img' && e.fill.target === target)
    if (els.length === 1 && shows(els[0])) {
      const look = lookOf(els[0])
      return look ? { look } : {}
    }
    // (-1 where the picture itself is a hidden member of its group: the others are drawn, it is not)
    const first = els.findIndex(shows)
    return { group: { drawing: read.drawing, first, alts: els.map((e) => e.alt) } }
  }

  /** a text box, or a group with text boxes: the blocks of each `txbxContent`, and where on the drawing they stand */
  private textBox(contents: XEl[], read: ReadDrawing | undefined, w: number, h: number, sink: Sink, src?: SrcRef, fl?: Float, alt?: string): void {
    const blocks: Block[] = []
    const frames: TextFrame[] = []
    // (where the drawing is not read, its texts are one, over the whole of it)
    if (!read) {
      const all = this.boxBlocks(contents)
      return void sink.push({ t: 'box', w, h, blocks: all, frames: [plainFrame(w, h, all.length)], src, ...(fl ? { fl } : {}) })
    }
    for (const content of contents) {
      const own = this.boxBlocks([content])
      for (const b of own) blocks.push(b)
      const at = read.texts.get(content)
      frames.push(at ? { ...at, n: own.length } : plainFrame(w, h, own.length))
    }
    const fill = frames[0]?.fill
    // (the pictures a group holds beside its texts: their alternative texts go with what is downloaded)
    const alts = read.drawing.els.map((e) => e.alt)
    sink.push({ t: 'box', w, h, blocks, frames, ...(fill ? { fill } : {}), drawing: read.drawing, ...(alt ? { alt } : {}), ...(alts.some(Boolean) ? { alts } : {}), src, ...(fl ? { fl } : {}) })
  }

  private vml(el: XEl, href: string | undefined, sink: Sink, src?: SrcRef): void {
    const tb = desc(el, 'txbxContent')
    // (nothing of a `w:pict` whose shapes are all hidden is drawn)
    const elements = vmlElements(el)
    const hidden = elements.length > 0 && elements.every(vmlHidden)
    if (hidden) {
      const data = desc(el, 'imagedata')
      const target = this.target(data?.a['r:id'])
      if (tb) return void sink.push({ t: 'box', w: 0, h: 0, blocks: [], hidden, src })
      // (a picture's run is kept: it is copied and saved as any other)
      if (target) return void sink.push({ t: 'img', target, w: 0, h: 0, alt: elements[0].a.alt || undefined, href, src, rid: data!.a['r:id'], hidden })
      return void sink.push({ t: 'shape', w: 0, h: 0, hidden, src })
    }
    const picture = tb ? undefined : desc(el, 'imagedata')
    // WordArt: a shape with a text of its own on its path. One in a group is drawn with the group, whose numbers its size is
    // in (a group that holds a text box too is that text box)
    const arts = this.target(picture?.a['r:id']) ? [] : vmlArt(elements)
    const art = !tb && elements.includes(arts[0]) ? arts[0] : undefined
    // shapes and groups are read as their DrawingML would be; a `w:pict` that holds a picture is that picture's run
    if (!this.target(picture?.a['r:id']) && !art && !(tb && arts.length)) {
      const drawn = vmlShape(el, elements, arts.length > 0)
      const unseen = new Set(elements.filter(vmlHidden).flatMap((e) => descAll(e, 'txbxContent')))
      if (drawn) return this.vmlDrawn(drawn, desc(el, 'wrap') ?? desc(drawn.from, 'wrap'), tb ? descAll(el, 'txbxContent').filter((t) => !unseen.has(t)) : [], sink, src)
    }
    const shape = art ?? desc(el, 'shape') ?? desc(el, 'rect')
    const style = shape?.a.style
    const w = cssLen(style, 'width') ?? 0
    const h = cssLen(style, 'height') ?? 0
    const fl = vmlFloat(style, (art && desc(art, 'wrap')) ?? desc(el, 'wrap'))
    if (tb) {
      return this.textBox([tb], undefined, w, h, sink, src, fl)
    }
    const data = desc(el, 'imagedata')
    const target = this.target(data?.a['r:id'])
    const link = !target ? this.rels.get(data?.a['r:href'] ?? data?.a['r:id'] ?? '') : undefined
    if (link?.external && w && h) {
      const box = { x: 0, y: 0, w: (w * 4) / 3, h: (h * 4) / 3 }
      const frame = linkedFrame(box, link.target, shape?.a.alt)
      return void sink.push({ t: 'shape', w, h, diagram: { t: 'diagram', box, w: box.w, h: box.h, els: [frame] }, alt: frame.alt, src, ...(fl ? { fl } : {}) })
    }
    // (a fraction, or with `f` in 65536ths)
    const cut = (v: string | undefined) => {
      const n = v?.endsWith('f') ? Number(v.slice(0, -1)) / 65536 : Number(v ?? 0)
      return Number.isFinite(n) ? Math.max(-1, Math.min(n, 1)) : 0
    }
    const crop = cropOf(['cropleft', 'croptop', 'cropright', 'cropbottom'].map((k) => cut(data?.a[k])) as Crop)
    if (target && w && h) {
      const around = desc(el, 'textpath') ? undefined : this.vmlAround(el, data!, target)
      // (turned and mirrored as its shape's style says; a picture of a group is drawn with the group)
      const rot = vmlRotation(/(?:^|;)\s*rotation\s*:\s*([^;]+)/i.exec(style ?? '')?.[1]?.trim())
      const flip = /(?:^|;)\s*flip\s*:\s*([^;]+)/i.exec(style ?? '')?.[1] ?? ''
      const look: PicLook = { ...(flip.includes('x') ? { flipH: true } : {}), ...(flip.includes('y') ? { flipV: true } : {}), ...(rot ? { rot } : {}) }
      const turned = !around?.group && Object.keys(look).length ? { look } : {}
      sink.push({ t: 'img', target, w, h, alt: shape?.a.alt || undefined, href, src, rid: data?.a['r:id'], ...(fl ? { fl } : {}), ...(crop ? { crop } : {}), ...turned, ...around })
    } else if (art) {
      sink.push({ t: 'shape', w, h, src, wm: wordArt(art), ...(fl ? { fl } : {}) })
    } else sink.push({ t: 'shape', w: 0, h: 0, src })
  }

  private vmlDrawn({ node, w, h, dx, dy, from, rule }: VmlShape, wrap: XEl | undefined, contents: XEl[], sink: Sink, src?: SrcRef): void {
    const placed = vmlFloat(from.a.style, wrap)
    const fl = placed && { ...placed, x: placed.x + dx, y: placed.y + dy }
    // (a rule across the text has no width in the file: it takes its share of the line it is in)
    if (rule && !w && !contents.length) return void sink.push({ t: 'shape', w: 0, h, rule, src })
    // (a text box whose width the file leaves out, or gives as a share: its text is shown over what room there is)
    if (contents.length && !w) return this.textBox(contents, undefined, w, h, sink, src, fl)
    const read = this.readDrawing(node, w, h)
    const arts = this.artsOf(read)
    if (contents.length) return this.textBox(contents, read, w, h, sink, src, fl)
    const alt = from.a.alt || undefined
    sink.push({ t: 'shape', w, h, src, ...(read?.drawing.els.length || arts.length ? { diagram: read!.drawing } : {}), ...(arts.length ? { arts } : {}), ...(alt ? { alt } : {}), ...(fl ? { fl } : {}) })
  }

  /** the WordArt of a group (see `vmlShape`): each where the group has it, turned as the group turns it; its frames are taken out of the drawing */
  private artsOf(read: ReadDrawing | undefined): { wm: WordArt; box: Box }[] {
    const out: { wm: WordArt; box: Box }[] = []
    for (const [content, { box }] of read?.texts ?? []) {
      const art = content.c.length === 1 && artPath(content.c[0]) ? content.c[0] : undefined
      if (!art) continue
      const { rot: _, ...wm } = wordArt(art)
      if (box.w && box.h) out.push({ wm: { ...wm, ...(box.rot ? { rot: box.rot } : {}) }, box })
    }
    if (out.length) read!.drawing.els = read!.drawing.els.filter((e) => !(e.t === 'shape' && e.unseen))
    return out
  }

  /** of a VML picture's run, the rest of its `w:pict`: the group it stands in, and the shapes beside it */
  private vmlAround(pict: XEl, data: XEl, target: string): Partial<Extract<Inline, { t: 'img' }>> {
    const elements = vmlElements(pict)
    const at = elements.findIndex((e) => e === data || !!descAll(e, 'imagedata').includes(data))
    if (at < 0) return {}
    const beside = (some: XEl[]) => {
      const drawn = some.length ? vmlShape(pict, some) : undefined
      return drawn && this.readDrawing(drawn.node, drawn.w, drawn.h)?.drawing
    }
    const before = beside(elements.slice(0, at))
    const after = beside(elements.slice(at + 1))
    const out: Partial<Extract<Inline, { t: 'img' }>> = before || after ? { beside: { ...(before ? { before } : {}), ...(after ? { after } : {}) } } : {}
    if (elements[at].n !== 'group') return { ...out, ...(vmlHidden(elements[at]) ? { hidden: true } : {}) }
    // (the writer writes nothing of a picture in a VML group)
    out.held = 'vmlGroup'
    const drawn = vmlShape(pict, [elements[at]])
    const got = drawn && this.drawnPicture(this.readDrawing(drawn.node, drawn.w, drawn.h), target)
    // (a group of more than its picture is as large as the group is; the run of its one picture is as it was)
    return got?.group && drawn!.w && drawn!.h ? { ...out, group: got.group, w: drawn!.w, h: drawn!.h } : { ...out, ...(vmlHidden(elements[at]) ? { hidden: true } : {}) }
  }

  table(el: XEl): Table {
    this.tableDepth++
    const id = this.tableDepth === 1 && !this.boxDepth ? this.hooks.table?.(el) : undefined
    try {
      const t = this.tableInner(el)
      if (id !== undefined) t.item = id
      if (id !== undefined && t.fit) this.hooks.fit?.(id, t)
      return t
    } finally {
      this.tableDepth--
    }
  }

  private tableInner(el: XEl): Table {
    const tblPr = kid(el, 'tblPr')
    const styleId = kid(tblPr, 'tblStyle')?.a.val
    const look = this.styles.tableLook(tblPr)
    const cols = kids(kid(el, 'tblGrid'), 'gridCol').map((g) => (num(g.a.w) ?? 0) / 20)
    const jc = kid(tblPr, 'jc')?.a.val
    const rowEls = flatten(el, 'tr')

    interface Tmp extends TableCell { gs: number; vm?: 'restart' | 'continue'; gone?: boolean; said: SaidWidth }
    // (the columns of all of the table, known before its cells are read: the last one has a look of its own)
    const wide = rowEls.reduce((n, tr) => {
      const trPr = kid(tr, 'trPr')
      return Math.max(n, flatten(tr, 'tc').reduce((g, tc) => g + Math.max(1, num(kid(kid(tc, 'tcPr'), 'gridSpan')?.a.val, 1)!), columnsBefore(kid(trPr, 'gridBefore')?.a.val, cols.length)))
    }, cols.length)
    const grid: { row: TableRow; cells: Tmp[] }[] = []
    /** the columns the rows leave out before and after their cells */
    const blanks: { g: number; span: number; w: SaidWidth; blank: true }[] = []
    const hasGrid = !noGrid(cols, this.room)
    const heads = headerRows(rowEls.map((tr) => ({ header: onOff(kid(kid(tr, 'trPr'), 'tblHeader')) })))
    rowEls.forEach((tr, ri) => {
      const trPr = kid(tr, 'trPr')
      const th = kid(trPr, 'trHeight')
      const row: TableRow = { cells: [], src: ri }
      if (th?.a.val) {
        row.h = Number(th.a.val) / 20
        row.exact = th.a.hRule === 'exact'
      }
      if (onOff(kid(trPr, 'tblHeader'))) row.header = true
      const change = changeIn(trPr, 'ins', 'del')
      if (change) row.tc = change
      if (onOff(kid(trPr, 'cantSplit'))) row.cantSplit = true
      if (onOff(kid(trPr, 'hidden'))) row.hidden = true
      let col = columnsBefore(kid(trPr, 'gridBefore')?.a.val, cols.length)
      if (col) {
        row.before = col
        blanks.push({ g: 0, span: col, w: saidWidth(kid(trPr, 'wBefore')), blank: true })
      }
      const cells: Tmp[] = []
      for (const [tci, tc] of flatten(tr, 'tc').entries()) {
        const tcPr = kid(tc, 'tcPr')
        const span = Math.max(1, num(kid(tcPr, 'gridSpan')?.a.val, 1)!)
        const vmEl = kid(tcPr, 'vMerge')
        const prev = this.tableLayer
        this.tableLayer = this.styles.tableLayer(styleId, partsAt(look, ri, col, span, rowEls.length, wide, heads).map((p) => p[0]))
        const blocks: Block[] = []
        const { room, inCell } = this
        this.inCell = true
        if (hasGrid) this.room = cols.slice(col, col + span).reduce((a, b) => a + b, 0) || room
        for (const c of tc.c) if (c.n !== 'tcPr') this.blocks(c, blocks)
        this.room = room
        this.inCell = inCell
        this.tableLayer = prev
        // (the tables it holds are found again in the XML by their place, when the table around them is written)
        let nested = 0
        for (const b of blocks) if (b.t === 'tbl') b.nest = [ri, tci, nested++]
        const va = kid(tcPr, 'vAlign')?.a.val
        const tcW = kid(tcPr, 'tcW')
        const own: CellOwn = {}
        const shd = kid(tcPr, 'shd')
        if (shd) own.shd = shading(shd) ?? null
        if (va) own.vAlign = va === 'center' ? 'middle' : va === 'bottom' ? 'bottom' : 'top'
        const tcB = readTableBorders(kid(tcPr, 'tcBorders'))
        const borders: CellBorders = {}
        for (const [side, name] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const) if (tcB[name] !== undefined) borders[side] = borderCss(tcB[name])
        if (Object.keys(borders).length) own.borders = borders
        const down = tcB.tl2br && borderCss(tcB.tl2br)
        const up = tcB.tr2bl && borderCss(tcB.tr2bl)
        const turn = TURNS[kid(tcPr, 'textDirection')?.a.val ?? '']
        const mar = kid(tcPr, 'tcMar')
        const put = changeIn(tcPr, 'cellIns', 'cellDel')
        if (mar) own.mar = readMargins(mar)
        cells.push({
          blocks,
          src: [ri, tci],
          colSpan: span,
          rowSpan: 1,
          w: tcW && (tcW.a.type ?? 'dxa') === 'dxa' ? Number(tcW.a.w) / 20 : undefined,
          ...(Object.keys(own).length ? { own } : {}),
          ...(turn ? { turn } : {}),
          ...(down || up ? { cross: { ...(down ? { down } : {}), ...(up ? { up } : {}) } } : {}),
          borders: {},
          pad: [0, 5.4, 0, 5.4],
          ...(put ? { tc: put } : {}),
          gs: col,
          vm: vmEl ? (vmEl.a.val === 'restart' ? 'restart' : 'continue') : ({ rest: 'restart', cont: 'continue' } as const)[kid(tcPr, 'cellMerge')?.a.vMerge ?? ''],
          said: saidWidth(tcW),
        })
        col += span
      }
      const after = columnsBefore(kid(trPr, 'gridAfter')?.a.val, cols.length)
      if (after) blanks.push({ g: col, span: after, w: saidWidth(kid(trPr, 'wAfter')), blank: true })
      grid.push({ row, cells })
    })

    // vertical merges
    for (let ri = 0; ri < grid.length; ri++) {
      for (const cell of grid[ri].cells) {
        if (cell.gone || !cell.vm) continue
        for (let rj = ri + 1; rj < grid.length; rj++) {
          const below = grid[rj].cells.find((c) => c.gs === cell.gs)
          if (!below || below.vm !== 'continue') break
          below.gone = true
          cell.rowSpan++
        }
      }
    }
    const rows: TableRow[] = grid.map(({ row, cells }) => {
      for (const c of cells) {
        if (c.gone) continue
        const { gs: _gs, vm: _vm, gone: _g, said: _said, ...cell } = c
        row.cells.push(cell)
      }
      return row
    })
    const said = saidWidth(kid(tblPr, 'tblW'))
    const fixed = kid(tblPr, 'tblLayout')?.a.type === 'fixed'
    const fit = hasGrid
      ? saidFit(cols, grid.flatMap((r) => r.cells.map((c) => ({ g: c.gs, span: c.colSpan, w: c.said, least: () => leastWidth(c.blocks, this.styles.docRs.sz ?? 10) + 10.8 }))), said, fixed, 6 * (saidWidth(kid(tblPr, 'tblCellSpacing')).pt ?? 0))
      : tableFit(cols, [...grid.flatMap((r) => r.cells.map((c) => ({ g: c.gs, span: c.colSpan, w: c.said }))), ...blanks], said, fixed, this.room)
    const alt = kid(tblPr, 'tblDescription')?.a.val || kid(tblPr, 'tblCaption')?.a.val
    return dressTable({
      t: 'tbl',
      ...(alt ? { alt } : {}),
      cols,
      ...(fit ? { fit } : {}),
      look,
      rows,
      align: jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : undefined,
      indL: this.styles.tableIndent(tblPr),
      ...(onOff(kid(tblPr, 'bidiVisual')) ? { bidi: true } : {}),
      ...tablePlace(tblPr),
    })
  }
}

/**
 * Where a floating table stands (w:tblpPr). Omitted attributes are as Word takes them ([MS-OI29500] 17.4.57, which
 * differs from the standard's `page`): from the margin down, from the column across. It writes a distance of 0 as 1, and
 * reads 1 as 0, because one with all of this at 0 across the column is no floating table to it.
 */
function tablePlace(tblPr: XEl | undefined): { fl: Float } | undefined {
  const el = kid(tblPr, 'tblpPr')
  const a = el?.a
  if (!a || !Object.keys(a).length) return undefined
  const hRel = a.horzAnchor === 'page' || a.horzAnchor === 'margin' ? a.horzAnchor : 'column'
  const vRel = a.vertAnchor === 'page' ? 'page' : a.vertAnchor === 'text' ? 'paragraph' : 'margin'
  const x = num(a.tblpX) ?? 0
  const y = num(a.tblpY) ?? 0
  // (a side or place said by name says where it stands)
  if (!a.tblpXSpec && !a.tblpYSpec && !x && !y && hRel === 'column' && vRel !== 'paragraph') return undefined
  const pt = (v: number) => (Math.abs(v) === 1 ? 0 : v / 20)
  const gap = (v: string | undefined) => Math.max(0, num(v) ?? 0) / 20
  return {
    fl: {
      hRel,
      x: pt(x),
      ...(a.tblpXSpec ? { hAlign: a.tblpXSpec } : {}),
      vRel,
      y: pt(y),
      // (from the paragraph it is a distance only: a place by name is ignored, as is 'inline')
      ...(a.tblpYSpec && a.tblpYSpec !== 'inline' && vRel !== 'paragraph' ? { vAlign: a.tblpYSpec } : {}),
      wrap: 'square',
      dist: [gap(a.topFromText), gap(a.rightFromText), gap(a.bottomFromText), gap(a.leftFromText)],
      solid: true,
      ...(kid(tblPr, 'tblOverlap')?.a.val === 'never' ? { noOverlap: true } : {}),
    },
  }
}

/** the directions of a cell's text that turn it, by the names of both editions of the format (the others are read as text is) */
const TURNS: Record<string, TableCell['turn']> = dict({ tbRl: 'rl', rl: 'rl', tbRlV: 'rl', rlV: 'rl', tbLrV: 'rl', lrV: 'rl', btLr: 'lr', lr: 'lr' })

function flatten(el: XEl, name: string): XEl[] {
  const out: XEl[] = []
  for (const c of el.c) {
    if (c.n === name) out.push(c)
    else if (c.n === 'sdt') out.push(...flatten(kid(c, 'sdtContent') ?? c, name))
    else if (c.n === 'customXml' || c.n === 'sdtContent') out.push(...flatten(c, name))
  }
  return out
}

// ---------------------------------------------------------------------------

export interface DocxStreamCallbacks {
  onBlocks(blocks: Block[]): void
  onMeta(meta: DocxMeta): void
  onProgress?(loaded: number, total: number): void
  signal?: AbortSignal
  /** Hold blocks until this much time passed so small docs render in one go (ms). */
  initialHoldMs?: number
}

export interface PInfo extends ParaRecord {
  item: number
  ord: number
  /** a paragraph of a table the editor regenerates: the XML it was last converted from (not converted again while the same) */
  xml?: string
}

/** Splits document.xml into prefix / body items / suffix while streaming, keeping exact source text. */
class Capture implements SaxHandler {
  prefix = ''
  items: string[] = []
  suffix = ''
  private buf = ''
  private tail = ''
  private pending = ''
  private inItem = false
  private depth = 0
  private els: XEl[] = []
  /** characters since the last tag */
  private run = 0
  /** characters so far, all of which are kept */
  private size = 0

  constructor(
    private tb: TreeBuilder,
    private onItem: (index: number, els: XEl[]) => void,
    /** the part, for the error of one that is too large */
    private name = 'The document',
  ) {}

  raw = (seg: string) => {
    this.flush()
    this.pending = seg
    // (gigabytes of spaces, or a comment of them, unpack from a small file: refused before they are gathered)
    if ((this.run += seg.length) > ZIP_LIMITS.run) throw tooLarge(this.name, ZIP_LIMITS.run)
    // (in characters: a letter takes up to three of the bytes the stream counts)
    if ((this.size += seg.length) > ZIP_LIMITS.string) throw tooLarge(this.name, ZIP_LIMITS.string)
  }

  /** TreeBuilder onElement target */
  element = (el: XEl) => {
    this.els.push(el)
  }

  private flush() {
    if (!this.pending) return
    if (this.inItem) this.buf += this.pending
    else this.tail += this.pending
    this.pending = ''
  }

  open(name: string, attrs: Record<string, string>): boolean | void {
    this.run = 0
    if (this.depth === 2) {
      const last = this.items.length - 1
      if (last >= 0) this.items[last] += this.tail
      else this.prefix += this.tail
      this.tail = ''
      this.inItem = true
      this.buf = ''
      this.els = []
    }
    this.flush()
    const skip = this.tb.open(name, attrs)
    if (!skip) this.depth++
    // (the tags inside what is skipped are not told: they do not end a run, so none is counted)
    else this.run = -Infinity
    return skip
  }

  close(name: string): void {
    this.run = 0
    this.flush()
    this.tb.close(name)
    this.depth--
    if (this.depth === 2 && this.inItem) {
      this.inItem = false
      this.items.push(this.buf)
      this.buf = ''
      this.onItem(this.items.length - 1, this.els)
      this.els = []
    }
  }

  text(t: string): void {
    this.flush()
    this.tb.text(t)
  }

  finish() {
    this.flush()
    if (!this.items.length) this.prefix += this.tail
    else this.suffix = this.tail
    this.tail = ''
  }
}

export class DocxDocument {
  /** read from a Markdown file: its runs may carry marks (see `Run.mk` of markdown/held) */
  markdown = false

  // ---- edit state ----
  /** of the pictures put in that have an SVG version: the relationship of the raster → that of the SVG (see `addImage`) */
  svgOf = new Map<string, string>()
  /** raw XML of each body child (exact source) */
  items: string[] = []
  prefix = ''
  suffix = ''
  info = new Map<number, PInfo>()
  /** where each original paragraph lives in the source (never changes); `inner`: in a table or a text box, not in the body itself; `read`: what it was read as */
  origLoc = new Map<number, { item: number; ord: number; inner?: boolean; read: PInfo }>()
  /** original paragraph id per (item, ord) */
  ordPid = new Map<string, number>()
  itemParas = new Map<number, number[]>()
  /** (item:ord) → blocks now standing in for that original paragraph (ord -1, -2…: for the first, second… table of the item) */
  groups = new Map<string, number[]>()
  /** the body items that are one table and nothing else: what is put next to it goes next to the item, not into a content control around it */
  tableItems = new Set<number>()
  /** paragraphs → the other paragraph they were made from, as nearly all are that are new to the file (see `ParaSpec.from`) */
  madeFrom = new Map<number, number>()
  /** paragraphs removed with nothing in their place → the member of their group they followed (undefined: none), see applyEdit */
  gone = new Map<number, number | undefined>()
  /** lists made to start at 1 again: `ParaDirty.restart` and the list its items were in → the new one */
  restarted = new Map<string, string>()
  /** lists that were pasted: `ParaDirty.restart.apart` and the definition they were made from → their own */
  apart = new Map<string, string>()
  /** the XML of the paragraphs written otherwise than as read (new ones, those whose content changed), see `paraXml` */
  genXml = new Map<number, string>()
  /** the paragraphs of the file with a point between their runs */
  readonly pointed = new Set<number>()
  /** the paragraphs written as read but for the section break they end with → the paragraph of the file that has it there (undefined: none) */
  sectFrom = new Map<number, number | undefined>()
  /** the paragraphs written otherwise than as read that end with a section break → the paragraph of the file it is from */
  genSect = new Map<number, number>()
  /** the comment threads of each paragraph of the file, as read (those that have to do with none are left out) */
  cmFile = new Map<number, ParaCm>()
  /** the paragraphs of the file each thread has to do with (text or marks), in the file's order */
  cmParas = new Map<string, number[]>()
  /**
   * Where a thread's range (or reference) is first met in the body: the id the next paragraph of the file has (ids
   * are given in the file's order). A paragraph converted again as read has the threads met before it.
   */
  cmSeen = new Map<string, number>()
  /** the tables of each body item, in order: what names each (`tableId`), and its paragraphs (their ords: `from` up to `to`) */
  tables = new Map<number, { id: number; from: number; to: number }[]>()
  /** the widths tables of the body go by instead of their grids, by what names the table, and how far it reaches past the text (see `tableReach`) */
  tableFits = new Map<number, { fit: TableFit; reach?: readonly number[] }>()
  /** tables of the file replaced by the editor, by what names them (regenerated; '' = deleted): each in its place in its item */
  itemXml = new Map<number, string>()
  /**
   * The paragraphs of the tables the editor regenerates, in document order (list numbering counts them there; those
   * `within` them too): a table of the file by what names it (none once deleted), a new one by its id (placed in a
   * paragraph group).
   */
  itemTables = new Map<number, number[]>()
  newTables = new Map<number, number[]>()
  /** the paragraphs of tables and text boxes in the cells of those tables: written with what they are in, as the file has it */
  within = new Set<number>()
  /**
   * The paragraphs in the text boxes of each paragraph that was converted again, as the editor has them since: the
   * paragraph of the file each is, and its id (another than that one's when the box was copied or moved).
   */
  boxParas = new Map<number, { of?: number; id?: number }[]>()
  /** those among them that lost a box since the editor last asked for their conversion (see `convertsBoxes`) */
  boxesMoved = new Set<number>()
  /** styles the editor changed → their definition in the file as opened (parsed, and as source) */
  styleOrig = new Map<string, { x: XEl; raw: RNode }>()
  /** page setup of the final section as opened, and the changes made to it (written to every section on save) */
  page: PageSetup = { ...DEFAULT_PAGE }
  pageSet?: PageSet
  /** w:id of the next tracked change written (high: clear of the file's own ids) */
  nextTrackId = 900_000
  private nextPid = 1
  private captured = false
  private edited = false

  private constructor(
    readonly pkg: OpcPackage,
    readonly mainPath: string,
    public rels: Rels,
    readonly styles: StyleSheet,
    public numbering: Numbering,
    readonly theme: Theme,
    readonly comments: DocxComments,
  ) {}

  /** the body's charts by part, read from the values saved with them; a part not read has none (its label shows) */
  readonly charts = new Map<string, ChartModel>()

  private async readCharts() {
    // the document's charts share a budget of points: one read past it keeps its label
    const budget = pointBudget()
    const key = chartKeys()
    for (const rel of this.rels.values()) {
      if (rel.external || !rel.type.endsWith('/chart') || !this.pkg.has(rel.target) || this.charts.has(rel.target)) continue
      // (a chart part that is broken itself costs the document that chart, no more)
      const read = async () => readSavedChart(await this.pkg.chartXml(rel.target), { theme: await chartTheme(this.pkg, rel.target, this.theme), left: !(await this.pkg.ofOffice2007()), budget })
      const model = await read().catch((e: Error) => {
        console.warn('[office-engine] chart not read:', e.message)
        return null
      })
      if (model) this.charts.set(rel.target, { ...model, key: key(rel.target) })
    }
  }

  /** the parts of the document's diagrams, each read once */
  private diagramParts?: DiagramParts
  /** by the path of a part of the document (its `rels` are read anew after an edit): what its places of diagrams may show */
  private readonly placed = new Map<string, Map<string, ShownDiagram>>()
  /** the shapes of a drawing in the colors of a part (none where it draws nothing: the label shows) */
  private readonly diagrams = new Map<string, SlideEl[]>()

  /** reads what the diagrams of `part` (with `rels`) show: as far as the budget of its places goes */
  private async readDiagrams(part: string, rels: Rels) {
    // (most documents have none: their text is not read twice)
    if (![...rels.values()].some((r) => r.type.endsWith('/diagramData'))) return
    const at = (id: string | undefined) => {
      const rel = id ? rels.get(id) : undefined
      return rel && !rel.external ? rel.target : undefined
    }
    const parts = (this.diagramParts ??= new DiagramParts(this.pkg))
    const budget = documentBudget()
    const shown = new Map<string, ShownDiagram>()
    for (const frame of diagramFrames(await this.pkg.text(part))) {
      const data = at(frame.dm)
      const colors = at(frame.cs)
      const got = data ? await parts.place(budget, rels, data, colors) : undefined
      if (got) shown.set(`${data}\n${colors ?? ''}`, got)
    }
    this.placed.set(part, shown)
  }

  /**
   * The hook that draws diagrams in one reading of the text of `part`. Its places share a budget: many may
   * show one drawing, and each is drawn for itself.
   */
  private drawDiagrams(part: string): NonNullable<ConvHooks['diagram']> {
    const budget = documentBudget()
    return (data, colors) => {
      const got = this.placed.get(part)?.get(`${data}\n${colors}`)
      if (!got || !budget.pay(got.drawing)) return undefined
      const key = `${got.drawing.path}\n${data}\n${colors}`
      let els = this.diagrams.get(key)
      if (!els) this.diagrams.set(key, (els = diagramElements(got.drawing, this.theme, got.colors)))
      return els.length ? els : undefined
    }
  }

  static async open(pkg: OpcPackage, mainPath: string): Promise<DocxDocument> {
    const rels = await pkg.rels(mainPath)
    const themeRel = relOfType(rels, 'theme')
    const setRel = relOfType(rels, 'settings')
    const settings = setRel ? await pkg.xml(setRel.target).catch(() => undefined) : undefined
    const langs = kid(settings, 'themeFontLang')?.a
    const theme = parseTheme(themeRel ? await pkg.xml(themeRel.target) : undefined, { ea: langs?.eastAsia, cs: langs?.bidi })
    const stylesRel = relOfType(rels, 'styles')
    const numRel = relOfType(rels, 'numbering')
    const styles = new StyleSheet(stylesRel ? await pkg.xml(stylesRel.target) : undefined, theme)
    const numbering = new Numbering(numRel ? await pkg.xml(numRel.target) : undefined, theme)
    const comments = await readDocxComments(pkg, mainPath, rels).catch((e: Error) => {
      console.warn('[office-engine] comments not read:', e.message)
      return readDocxComments(pkg, mainPath, new Map())
    })
    const doc = new DocxDocument(pkg, mainPath, rels, styles, numbering, theme, comments)
    await doc.readCharts()
    await doc.readDiagrams(mainPath, rels)
    if (settings) {
      const on = (e: XEl | undefined) => !!e && e.a.val !== '0' && e.a.val !== 'false' && e.a.val !== 'off'
      doc.evenOdd = on(kid(settings, 'evenAndOddHeaders'))
      doc.trackRevisions = on(kid(settings, 'trackRevisions'))
      doc.protection = protectionOf(kid(settings, 'documentProtection'))
      doc.margins = { mirror: on(kid(settings, 'mirrorMargins')), gutterAtTop: on(kid(settings, 'gutterAtTop')) }
      // (a stop every 0 pt is none: Word's half inch then; 22 in is the widest page Word has)
      const tab = num(kid(settings, 'defaultTabStop')?.a.val)
      if (tab !== undefined && tab >= 20 && tab <= 31680) doc.tabStop = tab / 20
      // (one character, and a mark: a damaged value says nothing)
      const decimal = kid(settings, 'decimalSymbol')?.a.val
      if (decimal?.length === 1 && /[^\s\p{L}\p{N}"\\]/u.test(decimal)) doc.decimal = decimal
      doc.addSpace = on(path(settings, 'compat', 'doNotUseHTMLParagraphAutoSpacing'))
      doc.ulTrail = on(path(settings, 'compat', 'ulTrailSpace'))
      doc.breakShort = on(path(settings, 'compat', 'doNotExpandShiftReturn'))
      doc.modern = kids(kid(settings, 'compat'), 'compatSetting').some((e) => e.a.name === 'compatibilityMode' && num(e.a.val, 0)! >= 15)
      // (Word 2013 and later do not go by these)
      doc.unbalanced = !doc.modern && on(path(settings, 'compat', 'noColumnBalance'))
      doc.splitMark = !doc.modern && on(path(settings, 'compat', 'splitPgBreakAndParaMark'))
      doc.oldTables = !doc.modern
      doc.strict = on(kid(settings, 'strictFirstAndLastChars'))
      doc.gridCells = on(path(settings, 'compat', 'adjustLineHeightInTable'))
      doc.showsBack = on(kid(settings, 'displayBackgroundShape'))
      for (const [k, tag] of [['foot', 'footnotePr'], ['end', 'endnotePr']] as const) {
        const pr = kid(settings, tag)
        const fmt = kid(pr, 'numFmt')?.a.val
        if (fmt) doc.noteFmt[k] = fmt
        doc.noteStart[k] = Math.max(1, Math.min(num(kid(pr, 'numStart')?.a.val, 1)!, 999_999))
        const said = notePr(pr)
        if (said) doc.notePr[k] = said
      }
    }
    doc.decimal ??= decimalOf(styles.lang)
    doc.bound = await BoundText.read(pkg, rels)
    return doc
  }

  get dirty() {
    return this.edited || this.pkg.dirty || this.comments.dirty
  }

  markEdited() {
    this.edited = true
  }

  /** tracked changes were accepted or rejected in the XML the document is read from (see `settleChanges`) */
  settled = false

  /** the runs of the file (`pid:run`) that had a change of format decided: not joined to others alike, or that could not be taken back */
  decided = new Set<string>()
  /** the properties of paragraphs of the file as they were read, of those with a tracked change of them that may be decided in the file since */
  changedPPr = new Map<number, RNode>()

  /** relationship ids of the headers / footers shown (final section) */
  hfRefs?: Record<HFKind, string | undefined>
  /** every header / footer part a section of the body names */
  private sectRefs = new Set<string>()
  /** the paragraphs of the file that end a section */
  sectPids = new Set<number>()
  /** the parts of even pages (shown when `evenOdd`); the editor does not change them */
  evenRefs: { header?: string; footer?: string } = {}
  /** what the content controls bound to a property or to custom XML show, where the file has such places */
  bound?: BoundText
  /** the file sets different headers / footers for odd and even pages */
  evenOdd = false
  /** how the margins of every section are meant */
  margins: MarginSettings = {}
  /** the default tab stop of the file, pt (w:defaultTabStop); undefined: Word's half inch */
  tabStop?: number
  /** what stands before the decimals of a number (w:decimalSymbol, else by the language of the text); undefined: nothing says it */
  decimal?: string
  /** the file has the lines under text drawn under the spaces a line ends with (w:ulTrailSpace) */
  ulTrail = false
  /** the file has the spaces of two paragraphs added up (w:doNotUseHTMLParagraphAutoSpacing) */
  addSpace = false
  /** the file does not have a justified line that ends with a line break stretched (w:doNotExpandShiftReturn) */
  breakShort = false
  /** the file has the columns before a continuous section break filled one after the other (w:noColumnBalance) */
  unbalanced = false
  /** the file is laid out as Word lays it out from 2013 on: the spaces of justified lines give way (w:compatSetting compatibilityMode) */
  modern = false
  /** its tables stand as in Word 2010 and earlier, which wrote a lower compatibilityMode or none (see `DocxMeta`) */
  oldTables = true
  /** the lines in table cells are on the line grid too (w:adjustLineHeightInTable) */
  gridCells = false
  /** see `DocxMeta.strict` */
  strict = false
  /** the file has the color of its pages shown (w:displayBackgroundShape) */
  private showsBack = false
  /** number format and first number of footnotes / endnotes (settings.xml; Word's defaults otherwise) */
  noteFmt = { foot: 'decimal', end: 'lowerRoman' }
  noteStart = { foot: 1, end: 1 }
  /** what settings.xml says of the numbers of notes, for those who number them by sections and pages */
  private notePr: NonNullable<DocxMeta['notePr']> = {}
  /** the file has a paragraph mark after a page break start the new page with a line (w:splitPgBreakAndParaMark) */
  splitMark = false
  /** the notes in the order of their references: the number of each, or the mark of its own it has instead */
  private noteSeq = { foot: new Map<string, number | string>(), end: new Map<string, number | string>() }
  private noteCount = { foot: 0, end: 0 }

  /**
   * what a footnote / endnote reference shows: its place among the numbered notes of the document, in the format of its
   * kind. `own`: the note has this mark in place of a number, and none is counted for it.
   */
  noteText = (kind: 'foot' | 'end', id: string | undefined, own?: string): string | undefined => {
    if (id === undefined) return undefined
    const seq = this.noteSeq[kind]
    let n = seq.get(id)
    if (own !== undefined) {
      if (n === undefined) seq.set(id, (n = own))
      return own
    }
    if (typeof n !== 'number') seq.set(id, (n = this.noteStart[kind] + this.noteCount[kind]++))
    return formatNumber(n, this.noteFmt[kind])
  }
  /** Counts the notes again, in the order their references have now; the references that show something else, by `noteKey`. */
  recountNotes(): Map<string, string> {
    const shown = () => {
      const out = new Map<string, string>()
      for (const kind of ['foot', 'end'] as const) for (const [id, n] of this.noteSeq[kind]) out.set(noteKey([kind, id]), typeof n === 'number' ? formatNumber(n, this.noteFmt[kind]) : n)
      return out
    }
    const was = shown()
    this.noteSeq = { foot: new Map(), end: new Map() }
    this.noteCount = { foot: 0, end: 0 }
    for (const pid of this.order()) for (const { ref, own } of this.info.get(pid)?.notes ?? []) this.noteText(...ref, own)
    const now = shown()
    for (const [key, text] of now) if (was.get(key) === text) now.delete(key)
    return now
  }
  /** headers / footers created by the editor: referenced from the sections on save */
  hfNew = new Map<HFKind, string>()
  /** "different first page" as set by the editor (undefined: as in the file) */
  titlePgSet?: boolean
  /** changes are to be tracked (w:trackRevisions) */
  trackRevisions = false
  protection?: Protection
  /** "different first page" in the file */
  titlePg = false
  /** page setup or header / footer references were changed in this session (sections rebuilt on save) */
  sectTouched = false

  /** the converter that read the body (stream), for what it knows once the whole body is read */
  private bodyConv?: Converter

  /**
   * Set before `stream`: the body is read by the rule for a file with fields it never ends (`ConvHooks.fieldsCut`).
   * The PDF layout reads such a body a second time this way (`cutFields` says it is one once it was read).
   */
  fieldsCut = false

  /** the body, read by `stream`, left a field open: the file never ends it */
  get cutFields(): boolean {
    return !!this.bodyConv && this.bodyConv.openFields.size > 0
  }

  /** the same file opened again, nothing of it read yet (to read its body by another rule: `fieldsCut`) */
  async again(): Promise<DocxDocument> {
    const doc = await DocxDocument.open(this.pkg, this.mainPath)
    doc.markdown = this.markdown
    return doc
  }

  /** the text of fields the body never ends, in `blocks` streamed from it, as written (they are known once it is all read) */
  unfield(blocks: Block[]): void {
    this.bodyConv?.unfield(blocks)
  }

  /** the headers / footers, converted with the styles as they are now; undefined when the document has none */
  async headers(): Promise<HeaderFooters | undefined> {
    const r = this.hfRefs
    if (!r || !(Object.values(r).some(Boolean) || this.evenRefs.header || this.evenRefs.footer || this.sectRefs.size)) return undefined
    // each part read once, however many sections and kinds name it
    const read = new Map<string, Block[] | undefined>()
    const part = async (id: string | undefined) => {
      const target = id ? this.rels.get(id)?.target : undefined
      if (!target) return undefined
      if (!read.has(target)) read.set(target, await this.headerFooter(id))
      return read.get(target)
    }
    const out: HeaderFooters = {
      header: await part(r.header),
      footer: await part(r.footer),
      firstHeader: await part(r.firstHeader),
      firstFooter: await part(r.firstFooter),
      evenHeader: await part(this.evenRefs.header),
      evenFooter: await part(this.evenRefs.footer),
      parts: new Map(),
      refs: { ...r },
    }
    for (const id of [...Object.values(r), this.evenRefs.header, this.evenRefs.footer, ...this.sectRefs]) {
      if (!id || out.parts!.has(id)) continue
      // (a part of an earlier section that cannot be read does not keep the document from opening)
      const blocks = await part(id).catch((e: Error) => void console.warn('[office-engine] header / footer not read:', e.message))
      if (blocks) out.parts!.set(id, blocks)
    }
    return out
  }

  /** a header / footer part's blocks, by its relationship id */
  async headerFooter(id: string | undefined): Promise<Block[] | undefined> {
    const rel = id ? this.rels.get(id) : undefined
    if (!rel) return undefined
    const now = await this.bound?.part(this.pkg, rel.target)
    const root = now !== undefined ? parseXml(now, SKIP_EXT, DOCX_UNDERSTOOD) : await this.pkg.xmlFor(rel.target, DOCX_UNDERSTOOD)
    if (!root) return undefined
    const rels = await this.pkg.rels(rel.target)
    await this.readDiagrams(rel.target, rels)
    const tree = { name: (n: XEl) => n.n, attr: (n: XEl, k: string) => n.a['w:' + k] ?? n.a[k], kids: (n: XEl) => n.c, text: (n: XEl) => n.t }
    const partFields = new Map(partFieldList(root.c, tree, this.styles).map((f, i) => [f.at, [i, f.token] as [number, string]]))
    const lines = new Map(partLines(root.c, tree, this.styles).map((l) => [l.p, l.text]))
    const read = (fieldsCut: boolean) => {
      // (its comment marks are read for the list of comments; its threads are none of the body's)
      const conv = new Converter(this.styles, this.numbering, this.theme, rels, { partFields, partLines: lines, comment: (num) => this.comments.rootOfNum(num), diagram: this.drawDiagrams(rel.target), ...(fieldsCut ? { fieldsCut } : {}) })
      const out: Block[] = []
      for (const c of root.c) conv.blocks(c, out)
      conv.unfield(out)
      return { out, cut: conv.openFields.size > 0 }
    }
    // (the lists of the part are numbered from where the counters stand, and leave them there: the part is read once
    // for each layout pass, and again when it is shown or edited, and its items are the same numbers each time)
    const lists = this.numbering.counted()
    try {
      // (a part with a field it never ends is read again by the rule for those: see `ConvHooks.fieldsCut`)
      const first = read(false)
      if (!first.cut) return first.out
      this.numbering.recount(lists)
      return read(true).out
    } finally {
      this.numbering.recount(lists)
    }
  }

  /**
   * The footnotes or endnotes of the document by their w:id (in the order of their references), each as blocks whose first paragraph starts with the
   * note's mark (the number its reference shows) unless `marks` is false. Read after `stream` (which numbers the notes):
   * for the PDF layout, the downloads and the list of comments.
   */
  async notes(kind: 'foot' | 'end', marks = true): Promise<Map<string, Block[]>> {
    const rel = relOfType(this.rels, kind === 'foot' ? 'footnotes' : 'endnotes')
    if (!rel || !this.pkg.has(rel.target)) return new Map()
    const now = await this.bound?.part(this.pkg, rel.target)
    const root = now !== undefined ? parseXml(now, SKIP_EXT, DOCX_UNDERSTOOD) : await this.pkg.xmlFor(rel.target, DOCX_UNDERSTOOD)
    if (!root) return new Map()
    const rels = await this.pkg.rels(rel.target)
    await this.readDiagrams(rel.target, rels)
    const read = (fieldsCut: boolean) => {
      const out = new Map<string, Block[]>()
      let mark: string | undefined
      const conv = new Converter(this.styles, this.numbering, this.theme, rels, { noteMark: () => (marks ? mark : undefined), comment: (num) => this.comments.rootOfNum(num), chart: (target) => this.charts.get(target), diagram: this.drawDiagrams(rel.target), ...(fieldsCut ? { fieldsCut } : {}) })
      for (const n of root.c) {
        if (n.n !== 'footnote' && n.n !== 'endnote') continue
        const id = n.a.id
        // (the separators are drawn by the layout; a note no reference shows is not drawn)
        if (id === undefined || (n.a.type && n.a.type !== 'normal') || !this.noteSeq[kind].has(id)) continue
        const own = this.noteSeq[kind].get(id)
        mark = typeof own === 'string' ? own : this.noteText(kind, id)
        const blocks: Block[] = []
        for (const c of n.c) conv.blocks(c, blocks)
        out.set(id, blocks)
      }
      for (const blocks of out.values()) conv.unfield(blocks)
      return { out, cut: conv.openFields.size > 0 }
    }
    // (notes with a field they never end are read again by the rule for those: see `ConvHooks.fieldsCut`; their
    // lists are numbered from where the counters stand each time, and leave them there)
    const lists = this.numbering.counted()
    const first = read(false)
    if (first.cut) this.numbering.recount(lists)
    const out = first.cut ? read(true).out : first.out
    this.numbering.recount(lists)
    // (listed in the order the references stand in the text, as they are numbered: not in the file's order)
    const ordered = new Map<string, Block[]>()
    for (const id of this.noteSeq[kind].keys()) {
      const blocks = out.get(id)
      if (blocks) ordered.set(id, blocks)
    }
    return ordered
  }

  async stream(cb: DocxStreamCallbacks): Promise<void> {
    let item = 0
    let ords = new Map<XEl, number>()
    // the places charts are shown at share a budget of points: one past it keeps its label
    const shown = pointBudget()
    // The headers and footers the sections so far name, by kind: a section that names none of a kind has the one of
    // the section before it ("link to previous": Word writes the reference once, in the first section).
    const carried = new Map<string, string>()
    let lastTitlePg = false
    const sectHf: NonNullable<DocxMeta['sectHf']> = []
    /** nothing comes after the last section break: the body's own section has no page */
    let endsWithBreak = false
    const hooks: ConvHooks = {
      markdown: this.markdown,
      table: (el) => {
        let list = this.tables.get(item)
        if (!list) this.tables.set(item, (list = []))
        const id = tableId(item, list.length)
        const paras = [...collectParas([el]).keys()]
        // (one with no paragraph: after those read before it)
        const from = paras.length ? ords.get(paras[0])! : (this.itemParas.get(item)?.length ?? 0)
        list.push({ id, from, to: from + paras.length })
        return id
      },
      fit: (id, t) => this.tableFits.set(id, { fit: t.fit!, ...(this.oldTables ? { reach: tableReach(t) } : {}) }),
      section: (sectPr, pid) => {
        if (pid !== undefined) this.sectPids.add(pid)
        if (pid !== undefined) sectHf.push({ from: pid, hf: sectExtra(sectPr).hf })
        lastTitlePg = !!onOff(kid(sectPr, 'titlePg'))
        for (const tag of ['headerReference', 'footerReference'])
          for (const r of kids(sectPr, tag))
            if (r.a['r:id']) {
              carried.set(`${tag}:${r.a.type ?? 'default'}`, r.a['r:id'])
              this.sectRefs.add(r.a['r:id'])
            }
      },
      para: (el, rec, inner) => {
        const ord = ords.get(el)
        if (ord === undefined) return undefined
        const pid = this.nextPid++
        const info = rec as PInfo
        info.item = item
        info.ord = ord
        this.info.set(pid, info)
        this.origLoc.set(pid, { item, ord, read: info, ...(inner ? { inner } : {}) })
        this.ordPid.set(`${item}:${ord}`, pid)
        let list = this.itemParas.get(item)
        if (!list) this.itemParas.set(item, (list = []))
        list[ord] = pid
        if (hasPoint(el)) this.pointed.add(pid)
        return pid
      },
      pointed: (pid) => this.pointed.has(pid),
      comment: (num) => this.comments.rootOfNum(num),
      seen: (id) => {
        if (!this.cmSeen.has(id)) this.cmSeen.set(id, this.nextPid)
      },
      paraCm: (pid, cm) => {
        this.cmFile.set(pid, cm)
        for (const id of new Set([...(cm.text ?? []), ...(cm.start ?? []), ...(cm.end ?? [])])) {
          let list = this.cmParas.get(id)
          if (!list) this.cmParas.set(id, (list = []))
          list.push(pid)
        }
      },
      note: this.noteText,
      chart: (target) => {
        const model = this.charts.get(target)
        return model && showable(shown, model)
      },
      diagram: this.drawDiagrams(this.mainPath),
    }
    if (this.fieldsCut) hooks.fieldsCut = true
    const conv = new Converter(this.styles, this.numbering, this.theme, this.rels, hooks)
    conv.markFree = !this.splitMark
    conv.columns = true
    conv.margins = this.margins
    const listPara = this.styles.listPara()
    const baseMeta = {
      font: this.styles.docRs.font ?? '"Times New Roman", serif',
      sz: this.styles.docRs.sz ?? 10,
      ...this.styles.told(),
      ...(listPara !== undefined ? { listPara } : {}),
      ...(this.styles.lang ? { lang: this.styles.lang } : {}),
      ...(this.tabStop !== undefined ? { tab: this.tabStop } : {}),
      ...(this.decimal !== undefined ? { decimal: this.decimal } : {}),
      ...(this.ulTrail ? { ulTrail: true } : {}),
      ...(this.addSpace ? { addSpace: true } : {}),
      ...(this.breakShort ? { breakShort: true } : {}),
      ...(this.unbalanced ? { unbalanced: true } : {}),
      ...(this.modern ? { modern: true } : {}),
      ...(this.oldTables ? { oldTables: true } : {}),
      ...(this.strict ? { strict: true } : {}),
      ...(this.gridCells ? { gridCells: true } : {}),
      ...(this.notePr.foot || this.notePr.end ? { notePr: this.notePr } : {}),
    }
    let pending: Block[] = []
    let finalSect: XEl | undefined
    let firstSect: PageSetup | undefined
    const started = Date.now()
    const hold = cb.initialHoldMs ?? 350
    let lastFlush = 0
    let held = true
    const onItem = (index: number, els: XEl[]) => {
      item = index
      // (a control bound to a value shows that, whatever text the file left in it)
      const was = capture!.items[index]
      const now = this.bound?.item(was, index) ?? was
      if (now !== was) {
        capture!.items[index] = now
        els = parseXml(`<x>${now}</x>`, undefined, DOCX_UNDERSTOOD)!.c
      }
      // (read again when the document is streamed a second time)
      this.itemParas.delete(index)
      this.tables.delete(index)
      this.tableItems.delete(index)
      ords = collectParas(els)
      const before = pending.length
      for (const el of els) {
        if (el.n === 'sectPr') finalSect = el
        else conv.blocks(el, pending)
      }
      if (capture!.items[index].includes('sdtContent')) this.stampControls(index, els, ords, pending.slice(before))
      // (all an item gives at once: an mc:AlternateContent is read as the elements of its branch)
      const made = pending.slice(before)
      if (made.length === 1 && made[0].t === 'tbl') this.tableItems.add(index)
      if (made.length) endsWithBreak = made[made.length - 1].t === 'sect'
      if (!firstSect) for (const b of made) if (b.t === 'sect') firstSect = b.page
    }
    let capture: Capture | undefined
    /** the color of the pages, which stands before the body */
    let back: { back?: string } = {}
    const tb = new TreeBuilder({
      understood: DOCX_UNDERSTOOD,
      emitDepth: 2,
      onElement: (el) => capture!.element(el),
      onShallowOpen: (name, a, depth) => {
        if (depth !== 1 || name !== 'background' || !this.showsBack) return
        const color = hexColor(a.color) ?? themeHex(this.theme, a)
        back = color ? { back: color } : {}
      },
    })
    capture = new Capture(tb, onItem, this.mainPath)
    const flush = () => {
      if (!pending.length) return
      cb.onBlocks(pending)
      pending = []
      lastFlush = Date.now()
    }
    const stream = plainStream(await this.pkg.zip.stream(this.mainPath, cb.onProgress, ZIP_LIMITS.body))
    await parseXmlStream(stream, capture, {
      signal: cb.signal,
      raw: capture.raw,
      onChunk: async () => {
        const now = Date.now()
        if (held) {
          if (now - started < hold) return
          held = false
          cb.onMeta({ page: firstSect ?? { ...DEFAULT_PAGE }, ...baseMeta, ...back })
          flush()
          return
        }
        if (pending.length >= 400 || (pending.length && now - lastFlush > 120)) {
          flush()
          // yield so RPC requests (images, etc.) get served during long parses
          await new Promise((r) => setTimeout(r, 0))
        }
      },
    })
    capture.finish()
    this.bodyConv = conv
    for (const id of conv.seen) this.comments.inBody.add(id)
    this.items = capture.items
    this.prefix = capture.prefix
    this.suffix = capture.suffix
    // tracked changes written later get ids above every annotation id of the file (one saved here before included)
    let maxId = 0
    for (const x of this.items) for (const m of x.matchAll(/:id="(\d{1,9})"/g)) maxId = Math.max(maxId, Number(m[1]))
    this.nextTrackId = Math.max(this.nextTrackId, maxId + 1)
    this.captured = true
    const sect = finalSect
    this.page = pageSetup(sect, this.margins)
    // (a style may have been changed since the first part was shown)
    const meta: DocxMeta = { page: { ...this.page }, ...baseMeta, ...back, ...this.styles.told(), final: true }
    const moves = this.items.some(hasMoves) ? moveGroups(this.items.join('')) : undefined
    if (moves) Object.assign(meta, moves)
    if (sect) {
      meta.sectKind = kid(sect, 'type')?.a.val ?? 'nextPage'
      // The headers and footers the editor changes are those of the last section with a page. That is the body's own,
      // unless the document ends with a section break: then the one that break ends.
      const ref = (tag: string, type: string) => (endsWithBreak ? undefined : kids(sect, tag).find((r) => (r.a.type ?? 'default') === type)?.a['r:id']) ?? carried.get(`${tag}:${type}`)
      meta.titlePg = endsWithBreak ? lastTitlePg : !!onOff(kid(sect, 'titlePg'))
      this.titlePg = meta.titlePg
      // first-page parts are known even when "different first page" is off (turning it on shows them)
      const first = (tag: string) => ref(tag, 'first')
      this.evenRefs = { header: ref('headerReference', 'even'), footer: ref('footerReference', 'even') }
      if (this.evenOdd) meta.evenOdd = true
      this.hfRefs = { header: ref('headerReference', 'default'), footer: ref('footerReference', 'default'), firstHeader: first('headerReference'), firstFooter: first('footerReference') }
      Object.assign(meta, await this.headers())
      meta.sx = sectExtra(sect)
    }
    if (sectHf.some((s) => Object.keys(s.hf).length)) meta.sectHf = sectHf
    cb.onMeta(meta)
    flush()
  }

  get ready() {
    return this.captured
  }

  /**
   * Re-converts generated paragraph XML into blocks (styles, list levels resolved by the engine). `asRead`: the XML is
   * the file's own paragraph `pid`, which has the comment threads it had when the file was read. `inBoxes`: the
   * paragraphs in its text boxes. `typed`: the look of text typed in it while it is empty, where that is not its mark's.
   */
  reconvert(pid: number, xml: string, map: GenRun[], layer: Layer | undefined, marker?: ListMarker, asRead = false, inBoxes: (number | undefined)[] = [], typed?: string): { blocks: Block[]; rec: ParaRecord } {
    const root = parseXml(xml, undefined, DOCX_UNDERSTOOD)
    const forced: NonNullable<ConvHooks['forced']> = { pid, root, map, layer, marker, ...(typed ? { typed: parseXml(typed, undefined, DOCX_UNDERSTOOD) } : {}) }
    const hooks: ConvHooks = { markdown: this.markdown, forced, pointed: (of) => this.pointed.has(of), decided: this.decided, note: this.noteText, chart: (target) => this.charts.get(target), diagram: this.drawDiagrams(this.mainPath) }
    if (inBoxes.length) {
      const ords = collectParas([root])
      // (the first is the paragraph itself; a box in a box is read twice: an id is given once)
      const given = new Set<number>()
      hooks.para = (el) => {
        const id = inBoxes[ords.get(el)! - 1]
        if (id === undefined || given.has(id)) return undefined
        given.add(id)
        return id
      }
    }
    if (asRead) {
      forced.asRead = { open: this.cmFile.get(pid)?.open ?? [], before: (id) => (this.cmSeen.get(id) ?? Infinity) <= pid }
      hooks.comment = (num) => this.comments.rootOfNum(num)
    }
    const conv = new Converter(this.styles, this.numbering, this.theme, this.rels, hooks)
    conv.markFree = !this.splitMark
    conv.columns = true
    conv.margins = this.margins
    const out: Block[] = []
    conv.paragraph(root, out)
    return { blocks: out, rec: forced.rec! }
  }

  /**
   * What body item `i` shows once its XML was changed (see `settleChanges`), its tables above all: `para` is told of each
   * paragraph in it. The lists are counted as they were (see `recomputeMarkers`).
   */
  reread(i: number, para: (pid: number, rec: ParaRecord) => void): Block[] {
    const root = parseXml(`<item>${this.items[i]}</item>`, undefined, DOCX_UNDERSTOOD)
    const ords = collectParas(root.c)
    let nth = 0
    const conv = new Converter(this.styles, this.numbering, this.theme, this.rels, {
      markdown: this.markdown,
      decided: this.decided,
      table: () => tableId(i, nth++),
      para: (el, rec) => {
        const pid = this.ordPid.get(`${i}:${ords.get(el)}`)
        if (pid !== undefined) para(pid, rec)
        return pid
      },
      comment: (num) => this.comments.rootOfNum(num),
      note: this.noteText,
      chart: (target) => this.charts.get(target),
      diagram: this.drawDiagrams(this.mainPath),
    })
    conv.markFree = !this.splitMark
    conv.columns = true
    const lists = this.numbering.counted()
    const out: Block[] = []
    for (const el of root.c) conv.blocks(el, out)
    this.stampControls(i, root.c, ords, out)
    this.numbering.recount(lists)
    return out
  }

  /** says on each paragraph of body item `i` which content controls stand around it (see `Paragraph.cc`) */
  private stampControls(i: number, els: XEl[], ords: Map<XEl, number>, blocks: Block[]): void {
    const chains = new Map<number, string>()
    let nth = 0
    const walk = (el: XEl, chain: string) => {
      if (el.n === 'p') {
        const pid = this.ordPid.get(`${i}:${ords.get(el)}`)
        if (pid !== undefined && chain) chains.set(pid, chain)
        return
      }
      const pr = el.n === 'sdt' ? kid(el, 'sdtPr') : undefined
      // (one that shows its prompt is not marked: Enter beside the prompt puts an empty line there, as anywhere)
      const inside = el.n === 'sdt' ? `${chain}${chain ? ' ' : ''}${i}.${nth++}${kid(pr, 'text') && !kid(pr, 'showingPlcHdr') ? '!' : ''}` : chain
      for (const c of el.c) if (typeof c !== 'string') walk(c, inside)
    }
    for (const el of els) walk(el, '')
    if (!chains.size) return
    const stamp = (list: Block[]) => {
      for (const b of list) {
        if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) stamp(c.blocks)
        else if (b.t === 'p' && b.pid !== undefined && chains.has(b.pid)) b.cc = chains.get(b.pid)
      }
    }
    stamp(blocks)
  }

  /**
   * The paragraphs of the body as they stand, in order: a table the editor regenerated by the paragraphs in its cells.
   * Those of the file that no edit reached included. (What a save writes them in: the order the editor's model must have.)
   */
  order(): number[] {
    const { out, block, paras } = this.standing()
    for (let i = 0; i < this.items.length; i++) {
      let ord = 0
      this.tables.get(i)?.forEach((t, nth) => {
        paras(i, ord, t.from)
        for (const id of this.groups.get(`${i}:${-1 - nth}`) ?? [fileTable(t.id)]) block(id)
        ord = t.to
      })
      paras(i, ord)
    }
    return out
  }

  /** the paragraphs in the table of the file that `item` names, as they stand: those put in since and what is in its new tables included */
  tableHolds(item: number): number[] {
    const { out, block } = this.standing()
    block(fileTable(item))
    return out
  }

  /** for `order`: puts the paragraphs of a block, and those that stand where `from` up to `to` of item `item` stood, in `out` */
  private standing() {
    const out: number[] = []
    /** the tables of the file named so far: each stands in one place */
    const named = new Set<number>()
    const block = (id: number) => {
      if (id >= 0) out.push(...(this.newTables.get(id) ?? [id]))
      else if (!named.has(id)) {
        named.add(id)
        const { item, nth } = placeOfTable(tableOf(id))
        const t = this.tables.get(item)?.[nth]
        if (this.itemXml.has(tableOf(id))) out.push(...(this.itemTables.get(tableOf(id)) ?? []))
        else if (t) paras(item, t.from, t.to)
      }
    }
    const paras = (item: number, from: number, to = Infinity) => {
      const pids = this.itemParas.get(item) ?? []
      for (let ord = from; ord < Math.min(to, pids.length); ord++) {
        const own = pids[ord]
        for (const id of this.groups.get(`${item}:${ord}`) ?? (own !== undefined ? [own] : [])) block(id)
      }
    }
    return { out, block, paras }
  }

  /** Recomputes list markers in document order; returns changed ones. */
  recomputeMarkers(): Map<number, PInfo> {
    const changed = new Map<number, PInfo>()
    this.numbering.reset()
    const visit = (pid: number) => {
      const inf = this.info.get(pid)
      if (!inf) return
      let next: ListMarker | undefined
      let lst: 'bullet' | 'number' | undefined
      if (inf.num && !inf.gone && !inf.ends) {
        // (its look from the paragraph's mark as last converted: never the one it had, which another history gave it)
        const m = markerOf(this.numbering, inf.num, inf.markRs ?? {})
        if (m) {
          next = m.marker
          lst = m.lst
        }
      }
      if (JSON.stringify(next ?? null) !== JSON.stringify(inf.marker ?? null) || lst !== inf.lst) {
        inf.marker = next
        inf.lst = lst
        changed.set(pid, inf)
      }
    }
    this.order().forEach(visit)
    return changed
  }
}
