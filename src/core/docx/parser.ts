import { chartKeys, pointBudget, readSavedChart, showable, type ChartModel } from '../xlsx/chart'
import { fileHex } from '../color'
import { cssFont } from '../fonts'
import { OpcPackage, relOfType, type Rels } from '../opc'
import type { RNode } from '../raw'
import { parseTheme, type Theme } from '../theme'
import { emuToPt } from '../units'
import { desc, descAll, kid, kids, num, onOff, DOCX_UNDERSTOOD, parseXml, parseXmlStream, path, TreeBuilder, type SaxHandler, type XEl } from '../xml'
import { formatNumber, Numbering } from './numbering'
import { ommlText } from './omml'
import { mathOf } from '../math/omml'
import { readDocxComments, type DocxComments } from './comments'
import {
  border, borderCss, merge, mergePs, readMargins, readPPr, readRPr, readTableBorders, shading, StyleSheet, tabLeader, type NumPr,
} from './styles'
import type {
  Block, CellBorders, DocxMeta, Float, ShapeGeo, HeaderFooters, HFKind, Inline, ListMarker, PageBorders, PageSet, PageSetup, Paragraph, ParaStyle, PTab, RunSet, RunStyle, SectExtra, SrcRef, SymChar, Table, TrackMark, TableCell, TableRow, WordArt,
} from './types'
import { DEFAULT_PAGE, RUN_OBJECTS, RUN_TEXT } from './types'
import { fileTable, PAGE_FIELD, placeOfTable, tableId, tableOf, TRACK_SLOT } from './spec'
import { sameRecord } from '../same'
import { hash128, hexOf } from '../hash'

interface FieldState {
  instr: string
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
}

function settle(f: FieldState, below: FieldState | undefined): void {
  f.hid = !!below?.hid || (f.phase === 'instr' && !!f.closed) || !!f.kind
  f.instrAny = !!below?.instrAny || (f.phase === 'instr' && !!f.closed)
  f.late = f.phase === 'result' && LATE_FIELD.test(f.instr) ? f : below?.late
  f.link = f.href ?? below?.link
}

interface Sink {
  push(x: Inline): void
  pageBreak(): void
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
}

/** run ordinal → original source (reconversion of generated XML) */
export interface GenRun {
  src?: SrcRef
  d?: RunSet
  /** comment threads covering the run */
  cm?: string[]
}

export interface ConvHooks {
  /** registers an editable paragraph; returns its id */
  para?(el: XEl, rec: ParaRecord, inner: boolean): number | undefined
  forced?: {
    pid: number
    root: XEl
    map: GenRun[]
    layer?: Layer
    marker?: ListMarker
    rec?: ParaRecord
    /**
     * The XML is the file's own paragraph: its comment marks are read, as when the file was opened, from the threads
     * open where it stands in the file (`open`) and those whose range began before it (`before`). Generated XML instead
     * has them in `map`.
     */
    asRead?: { open: readonly string[]; before: (id: string) => boolean }
  }
  /** registers a table of the body (not one in a cell or a text box); returns what names it */
  table?(el: XEl): number
  /** comment ranges in the body: the thread root of a w:id (undefined: not a known comment) */
  comment?(num: string | undefined): string | undefined
  /** a thread's range or reference is met in the body for the first time */
  seen?(id: string): void
  /** the comment threads of a paragraph of the body, read (see `ParaCm`) */
  paraCm?(pid: number, cm: ParaCm): void
  /** the number a footnote / endnote reference shows (its place among the document's notes) */
  note?(kind: 'foot' | 'end', id: string | undefined): string | undefined
  /** the chart read from the chart part at `target`, where it could be */
  chart?(target: string): ChartModel | undefined
  /** a section ends in the paragraph being read: its properties */
  section?(sectPr: XEl): void
  /** a note's own mark (w:footnoteRef / w:endnoteRef), when notes are read for the PDF layout */
  noteMark?(): string | undefined
  /**
   * The part is known to hold a field it never ends (it was read once, and one was left open): a field then counts
   * as one only when it ends in the paragraph it begins in, and nothing is hidden for one that does not. Not the rule
   * for a sound file, where a field may well end in a later paragraph (an IF over several, a table of contents).
   */
  fieldsCut?: boolean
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
const LATE_FIELD = /^\s*(PAGEREF|DATE|TIME)\b/i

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

function fieldKind(instr: string): 'PAGE' | 'NUMPAGES' | undefined {
  const m = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(instr)
  if (!m) return undefined
  return m[1].toUpperCase() === 'PAGE' ? 'PAGE' : 'NUMPAGES'
}

function fieldInstr(instr: string): { instr: string } | undefined {
  const text = instr.trim().replace(/\s+/g, ' ')
  return PAGE_FIELD.test(text) && !/^(PAGE|NUMPAGES)$/i.test(text) ? { instr: text } : undefined
}

const VML_COLORS: Record<string, string> = { silver: '#c0c0c0', gray: '#808080', grey: '#808080', black: '#000000', white: '#ffffff', red: '#ff0000', blue: '#0000ff', green: '#008000', yellow: '#ffff00' }

/** a VML color ('#rrggbb', '#rgb', a name; anything after it, such as '[4]', left out) as '#rrggbb' */
function vmlColor(v: string | undefined): string | undefined {
  const c = v?.trim().split(/\s/)[0].toLowerCase()
  if (!c) return undefined
  if (/^#[0-9a-f]{6}$/.test(c)) return c
  if (/^#[0-9a-f]{3}$/.test(c)) return '#' + [...c.slice(1)].map((x) => x + x).join('')
  return VML_COLORS[c]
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

export function pageSetup(sectPr: XEl | undefined): PageSetup {
  if (!sectPr) return { ...DEFAULT_PAGE }
  const sz = kid(sectPr, 'pgSz')
  const mar = kid(sectPr, 'pgMar')
  const t = (v: string | undefined, d: number) => (v === undefined ? d : Math.abs(Number(v)) / 20)
  let w = t(sz?.a.w, DEFAULT_PAGE.w)
  let h = t(sz?.a.h, DEFAULT_PAGE.h)
  if (sz?.a.orient === 'landscape' && h > w) [w, h] = [h, w]
  const cols = kid(sectPr, 'cols')
  const n = Number(cols?.a.num ?? 1)
  return {
    w, h,
    mt: t(mar?.a.top, 72), mr: t(mar?.a.right ?? mar?.a.end, 72), mb: t(mar?.a.bottom, 72), ml: t(mar?.a.left ?? mar?.a.start, 72),
    header: t(mar?.a.header, 36), footer: t(mar?.a.footer, 36),
    ...(n > 1 && n <= 12 ? { cols: n, colGap: t(cols?.a.space, 36) } : {}),
  }
}

/** a section's headers / footers, page numbers, page borders and vertical alignment (for the PDF layout) */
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
  const tp = kid(sectPr, 'titlePg')
  if (tp && tp.a.val !== '0' && tp.a.val !== 'false' && tp.a.val !== 'off') out.titlePg = true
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
  return out
}

/** where a DrawingML anchor stands and how text goes around it */
function anchorFloat(a: XEl): Float {
  const emu = (v: string | undefined) => emuToPt(num(v, 0))
  const pos = (tag: string) => {
    const e = kid(a, tag)
    const off = kid(e, 'posOffset')
    const al = kid(e, 'align')
    return { rel: e?.a.relativeFrom ?? (tag === 'positionH' ? 'column' : 'paragraph'), off: off ? emuToPt(Number(off.t.trim()) || 0) : 0, al: al ? al.t.trim() : undefined }
  }
  const h = pos('positionH')
  const v = pos('positionV')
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
    ...(a.a.behindDoc === '1' || a.a.behindDoc === 'true' ? { behind: true } : {}),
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
    wrap, ...(wrap === 'none' && z < 0 ? { behind: true } : {}), dist: [0, 9, 0, 9],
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
  for (const c of e.c) {
    switch (c.n) {
      case 't': case 'delText': s += c.t; break
      case 'tab': case 'ptab': s += '\t'; break
      case 'br': if (c.a.type !== 'page') s += '\n'; break
      case 'cr': s += '\n'; break
      case 'noBreakHyphen': s += '\u2011'; break
      case 'softHyphen': s += '\u00AD'; break
      case 'rPr': case 'rubyPr': case 'rt': break
      default: s += textOfRuns(c)
    }
  }
  return s
}

/**
 * What the converter knows of the complex fields of one paragraph before it reads them: the runs lying inside a PAGE /
 * NUMPAGES field (begin … end), which the converter models as one field (every other field run is kept as it is); the
 * `begin` marks of the fields that end in the paragraph, and of those PAGE / NUMPAGES ones. A field left open at the
 * end of the list is none of them: the file never ends it, as far as can be told, and nothing is hidden because of it.
 */
function pageFieldRuns(runs: Iterable<XEl>, cut = false): { runs: Set<XEl>; closed: Set<XEl>; paged: Set<XEl> } {
  type Open = { instr: string; from: number; phase: 'instr' | 'result'; mark: XEl; ended?: boolean }
  const out = new Set<XEl>()
  const closed = new Set<XEl>()
  const paged = new Set<XEl>()
  // (the runs read so far, once; a field keeps where its own start: the work does not grow with the fields left open)
  const all: XEl[] = []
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
            if (fieldKind(f.instr)) found.push({ f, to: all.length, around: inInstr[inInstr.length - 1] })
          }
        }
      } else if (c.n === 'instrText' && open.length && open[open.length - 1].phase === 'instr') open[open.length - 1].instr += c.t
    }
  }
  // (a field inside the instruction of another is not one the converter models: its runs are kept as they are; in a
  // part with fields that are never ended (`cut`), inside one of those it is: nothing makes it part of an instruction)
  const spans = found.filter(({ around }) => (cut ? !around?.ended : !around))
  for (const { f } of spans) paged.add(f.mark)
  if (!spans.length) return { runs: out, closed, paged }
  const edge = new Int32Array(all.length + 1)
  for (const { f, to } of spans) {
    edge[f.from]++
    edge[to]--
  }
  for (let i = 0, inside = 0; i < all.length; i++) {
    inside += edge[i]
    if (inside > 0) out.add(all[i])
  }
  return { runs: out, closed, paged }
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

/** run children the converter reads (or that carry nothing): any other child makes the run one to keep as it is */
const RUN_KNOWN = new Set([
  'rPr', 'fldChar', 'instrText', 't', 'delText', 'tab', 'ptab', 'br', 'cr', 'noBreakHyphen', 'softHyphen', 'sym', 'drawing', 'commentReference',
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

/** the look of a list marker: the paragraph mark's (`markRs`) with its level's, never underlined or highlighted */
export function markerLook(markRs: RunStyle, levelRs: RunStyle | undefined): RunStyle {
  const ms = merge<RunStyle>(markRs, levelRs)
  delete ms.u
  delete ms.hl
  return ms
}

export function markerOf(numbering: Numbering, num: NumPr, markRs: RunStyle): { marker: ListMarker; lst: 'bullet' | 'number' } | undefined {
  const listed = numbering.next(num.numId, num.ilvl)
  if (!listed) return undefined
  return {
    marker: { text: listed.level.suff === 'space' ? listed.text + ' ' : listed.text, s: markerLook(markRs, listed.level.rs), tab: listed.level.suff === 'tab' },
    lst: listed.level.fmt === 'bullet' ? 'bullet' : 'number',
  }
}

export class Converter {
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
  private boxDepth = 0
  /** the wrapper elements (content control, smart tag…) the runs being read lie in, by number */
  private wraps: number[] = []
  private wrapSeq = 0
  /** points (bookmarks, ranges…) met so far: the text either side of one is not one run (see `rp`) */
  private pointSeq = 0
  private tableDepth = 0
  private cur?: { pid?: number; runs: Map<XEl, number>; forced?: ConvHooks['forced'] }
  /** inlines made so far (a run that makes none is kept as an opaque one) */
  private made = 0
  /** runs of the paragraph being read that lie inside a field modeled as one */
  private inField = new Set<XEl>()
  /** the `begin` marks of the paragraph being read: those of fields that end in it, and of PAGE / NUMPAGES ones among them */
  private fieldMarks = { closed: new Set<XEl>(), paged: new Set<XEl>() }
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
      case 'sdt':
        for (const c of kid(el, 'sdtContent')?.c ?? []) this.blocks(c, out)
        break
      case 'customXml':
      case 'ins':
      case 'smartTag':
      case 'sdtContent':
        for (const c of el.c) this.blocks(c, out)
        break
      case 'commentRangeStart':
      case 'commentRangeEnd':
        this.rangeMark(el)
        break
      case 'bookmarkStart':
        // (between paragraphs: it marks the next one)
        if (el.a.name && el.a.name !== '_GoBack' && this.bookmarks.length < 10_000) this.bookmarks.push(el.a.name)
        break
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

  paragraph(el: XEl, out: Block[]): void {
    const pPr = kid(el, 'pPr')
    const d = readPPr(pPr)
    const st = this.styles.para(d.styleId)
    const forced = this.hooks.forced?.root === el ? this.hooks.forced : undefined
    const layer = forced ? forced.layer : this.tableLayer
    const numPr = d.numPr ?? st.numPr
    const level = numPr && numPr.numId !== '0' ? this.numbering.level(numPr.numId, numPr.ilvl) : undefined
    const ps = mergePs(this.styles.docPs, layer?.ps, st.ps, level?.ps, d.ps)
    // (the stops taken away are not stops of the paragraph)
    if (ps.tabs) {
      const tabs = ps.tabs.filter((t) => t.a !== 'clear')
      if (tabs.length) ps.tabs = tabs
      else delete ps.tabs
    }
    const base = merge<RunStyle>(this.styles.docRs, layer?.rs, st.rs)
    const markRs = merge<RunStyle>(base, readRPr(kid(pPr, 'rPr'), this.theme))
    const sid = d.styleId ?? this.styles.defaultPara ?? ''
    const code = this.styles.code(sid)
    let cur: Paragraph = { t: 'p', ps, runs: [], markSz: markRs.sz, markFont: markRs.font, sid, ...(code !== undefined ? { code } : {}) }
    if (ps.pageBreakBefore) cur.pb = true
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
    if (level && numPr) {
      if (forced) {
        lst = level.fmt === 'bullet' ? 'bullet' : 'number'
        if (forced.marker) cur.marker = forced.marker
        else cur.marker = { text: level.fmt === 'bullet' ? '•' : '', s: markerLook(markRs, level.rs), tab: level.suff === 'tab' }
      } else {
        const m = markerOf(this.numbering, numPr, markRs)
        if (m) {
          cur.marker = m.marker
          lst = m.lst
        }
      }
      if (lst) {
        cur.lst = lst
        cur.ilvl = numPr.ilvl
      }
    }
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
    this.cur = { pid, runs: collectRuns(el), forced }
    const savedField = this.inField
    const savedMarks = this.fieldMarks
    const scan = pageFieldRuns(this.cur.runs.keys(), !!this.hooks.fieldsCut)
    this.inField = scan.runs
    this.fieldMarks = scan
    const parts: Paragraph[] = [cur]
    // comments without a range whose reference stands before any text: they take the next character
    let waiting: string[] = []
    const sink: Sink = {
      push: (x) => {
        if (waiting.length && (x.t === 'img' || (x.t === 'text' && x.text))) {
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
        // pictures, boxes, fields, note references inside w:ins / w:del belong to the change too
        if (this.tc && x.t !== 'text' && !x.tc) x = { ...x, tc: this.tc } as Inline
        const runs = cur.runs
        const last = runs[runs.length - 1]
        if (x.t === 'text' && !x.cm) delete x.cm
        if (
          x.t === 'text' && last?.t === 'text' && last.href === x.href && last.lk === x.lk && last.rp === x.rp && last.fld === x.fld && last.fn === x.fn &&
          sameRecord(last.s, x.s) && sameRecord(last.d, x.d) && sameMarks(last.cm, x.cm) && sameRecord(last.tc, x.tc)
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
        if (!last || (last.t !== 'text' && last.t !== 'img')) {
          waiting.push(id)
          return
        }
        if (last.cm?.includes(id)) return
        const cm = [...(last.cm ?? []), id]
        if (last.t === 'img' || last.text.length <= 1) runs[i] = { ...last, cm }
        else runs.splice(i, 1, { ...last, text: last.text.slice(0, -1) }, { ...last, text: last.text.slice(-1), cm })
      },
      pageBreak: () => {
        cur = { t: 'p', ps, runs: [], markSz: markRs.sz, markFont: markRs.font, pb: true, sid, ...(code !== undefined ? { code } : {}) }
        if (pid !== undefined) cur.pid = pid
        parts.push(cur)
      },
    }
    this.inlines(el.c, base, undefined, undefined, sink)
    stand(cur.runs.length)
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
    if (this.fields.length > 0) rec.ro = true
    if (cmOf) {
      const text = new Set<string>()
      for (const p of parts) for (const r of p.runs) if (r.t === 'text' || r.t === 'img') for (const id of r.cm ?? []) text.add(id)
      const list = (s: Set<string>) => (s.size ? [...s] : undefined)
      const cm: ParaCm = { open: cmOf.open, text: list(text), start: list(this.paraMarks!.start), end: list(this.paraMarks!.end) }
      this.paraMarks = cmOf.outer
      if (cm.open || cm.text || cm.start || cm.end) this.hooks.paraCm!(pid!, cm)
    }
    for (const p of parts) {
      if (rec.ro) p.ro = true
      out.push(p)
    }
    if (d.sectPr) {
      this.hooks.section?.(d.sectPr)
      out.push({ t: 'sect', page: pageSetup(d.sectPr), kind: kid(d.sectPr, 'type')?.a.val ?? 'nextPage', sx: sectExtra(d.sectPr) })
    }
  }

  /** source reference + user formatting (+ comment marks) of a run element */
  private srcOf(r: XEl): { src?: SrcRef; d?: RunSet; cm?: string[] } {
    const cur = this.cur
    if (!cur) return { cm: this.marks() }
    const k = cur.runs.get(r)
    if (cur.forced) {
      const g = k === undefined ? undefined : cur.forced.map[k]
      // (the file's own paragraph: its marks are read, as from the file)
      if (cur.forced.asRead) return g ? { src: g.src, d: g.d, cm: this.marks() } : { cm: this.marks() }
      return g ? { src: g.src, d: g.d, cm: g.cm } : {}
    }
    if (k === undefined) return { cm: this.marks() }
    return cur.pid !== undefined ? { src: [cur.pid, k], cm: this.marks() } : { cm: this.marks() }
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
          this.inlines(c.c, base, target ?? href, link ?? lk, sink)
          this.wraps.pop()
          break
        }
        case 'fldSimple': {
          const kind = fieldKind(c.a.instr ?? '')
          const r = kid(c, 'r')
          const s = merge(base, readRPr(kid(r, 'rPr'), this.theme))
          if (kind) sink.push({ t: 'field', kind, ...fieldInstr(c.a.instr ?? ''), s, ...this.srcOf(c) })
          else if (this.cur && !desc(c, 'drawing') && !desc(c, 'pict')) {
            // a field (DATE, MERGEFIELD…) shows its result and stays whole: one object, written back as it is
            const text = textOfRuns(c)
            const late = LATE_FIELD.test(c.a.instr ?? '') ? (c.a.instr ?? '').trim().slice(0, 200) : undefined
            if (text) sink.push({ t: 'ref', text, s, ...pick(this.srcOf(c), 'src'), ...(this.tc ? { tc: this.tc } : {}), ...(late ? { fld: late } : {}) })
            else sink.push({ t: 'shape', w: 0, h: 0, ...pick(this.srcOf(c), 'src'), ...(this.tc ? { tc: this.tc } : {}) })
          } else this.inlines(c.c, base, href, lk, sink)
          break
        }
        case 'ins':
        case 'moveTo':
        case 'del':
        case 'moveFrom': {
          const prev = this.tc
          // (a change the editor made has no id of the file: the one it is written with until the save numbers it is not its own)
          const id = c.a.id?.startsWith(TRACK_SLOT) ? undefined : c.a.id
          this.tc = { k: c.n === 'ins' || c.n === 'moveTo' ? 'ins' : 'del', id, author: c.a.author, date: c.a.date, ...(c.n === 'moveTo' || c.n === 'moveFrom' ? { mv: true } : {}) }
          // a deletion inside an insertion: both stay (rejecting everything must take the text out)
          if (this.tc.k === 'del' && prev?.k === 'ins') this.tc.ins = prev
          this.inlines(c.c, base, href, lk, sink)
          this.tc = prev
          break
        }
        case 'smartTag':
        case 'customXml':
        case 'bdo':
        case 'dir':
        case 'sdt':
          // (the wrappers are kept by the writer; runs in different ones must not merge, see `rp`)
          this.wraps.push(++this.wrapSeq)
          this.inlines(c.n === 'sdt' ? kid(c, 'sdtContent')?.c ?? [] : c.c, base, href, lk, sink)
          this.wraps.pop()
          break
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
          const s = { ...base, i: true, font: '"Cambria Math", "STIX Two Math", serif' }
          // a formula of a Markdown file (ours): its TeX comes along, to be drawn and saved as it was written
          const math = mathOf(c.a)
          // an equation is one object: it is written back as it was, not as the flat text shown here
          if (this.cur) sink.push({ t: 'ref', text, s, ...pick(this.srcOf(c), 'src'), ...(this.tc ? { tc: this.tc } : {}), ...(math ? { math } : {}) })
          else if (text) sink.push({ t: 'text', text, s })
          break
        }
      }
    }
  }

  private run(r: XEl, base: RunStyle, href: string | undefined, lk: string | undefined, sink: Sink): void {
    const rPr = kid(r, 'rPr')
    const s = merge<RunStyle>(base, this.styles.char(kid(rPr, 'rStyle')?.a.val), readRPr(rPr, this.theme))
    const { src, d, cm } = this.srcOf(r)
    const tc = this.tc
    const made = this.made
    // several objects in one run, or text next to one: each object is told which it is, or saving would write the whole run once per object
    const objs = src && src.length === 2 && !this.cur?.forced ? r.c.filter((c) => RUN_OBJECTS.has(c.n)) : []
    const shared = objs.length > 1 || (objs.length === 1 && r.c.some((c) => RUN_TEXT.has(c.n)))
    const objSrc = (c: XEl): SrcRef | undefined => (shared && src ? [src[0], src[1], objs.indexOf(c)] : src)
    // what the run holds that is not read into text or an object is not lost: the run stays as an object that is written back as it is
    const keep = () => {
      if (this.made === made && src) sink.push({ t: 'shape', w: 0, h: 0, src, ...(tc ? { tc } : {}) })
    }
    if (s.vanish) return keep()
    if (r.c.some((c) => c.n === 'ruby')) {
      // ruby: the base text is shown, the run with its annotation stays whole
      const text = textOfRuns(kid(r, 'ruby')!.c.find((c) => c.n === 'rubyBase') ?? r)
      sink.push({ t: 'ref', text, s, ...(src ? { src } : {}), ...(tc ? { tc } : {}) })
      return
    }
    // a column break, a break that clears a float, an absolute position tab: the run is kept whole (the text model has only '\n' and '\t')
    if (src && !this.fields.length && r.c.some((c) => c.n === 'ptab' || (c.n === 'br' && (c.a.type === 'column' || c.a.clear !== undefined)))) {
      const pt = r.c.find((c) => c.n === 'ptab')
      const al = pt?.a.alignment
      const ld = tabLeader(pt?.a.leader)
      const ptab: PTab | undefined = pt ? { a: al === 'center' ? 'center' : al === 'right' ? 'right' : 'left', ...(ld ? { ld } : {}), ...(pt.a.relativeTo === 'indent' ? { indent: true } : {}) } : undefined
      sink.push({ t: 'ref', text: textOfRuns(r), s, src, ...(tc ? { tc } : {}), ...(ptab ? { ptab } : {}) })
      return
    }
    const rp = (rprSig(rPr) ?? '') + (this.wraps.length ? '|w' + this.wraps.join('.') : '') + (this.pointSeq ? '|m' + this.pointSeq : '') || undefined
    const text = (t: string, style = s, link = href, fld?: string, fn?: number) =>
      sink.push({ t: 'text', text: t, s: style, href: link, lk: link === href ? lk : undefined, src, d, cm, ...(tc ? { tc } : {}), ...(rp ? { rp } : {}), ...(fld ? { fld, fn } : {}) })
    for (const c of r.c) {
      const f = this.fields[this.fields.length - 1]
      // only the result of the outermost field is shown: no instruction, and nothing of a field inside an instruction
      const hidden = !!f?.hid
      const inInstr = (n: number) => !!this.fields[n - 1]?.instrAny
      switch (c.n) {
        case 'fldChar': {
          const type = c.a.fldCharType
          if (type === 'begin') {
            // (a sound part: every field is one, wherever it ends)
            const cut = !!this.hooks.fieldsCut
            const g: FieldState = { instr: '', phase: 'instr', n: ++this.fieldSeq, closed: !cut || this.fieldMarks.closed.has(c), paged: !cut || this.fieldMarks.paged.has(c) }
            settle(g, f)
            this.fields.push(g)
            this.openFields.add(g.n)
          } else if (type === 'separate' && f) {
            f.phase = 'result'
            f.kind = f.paged ? fieldKind(f.instr) : undefined
            const link = /HYPERLINK\s+(?:\\l\s+)?"([^"]+)"/.exec(f.instr)
            if (link) f.href = /\\l/.test(f.instr) ? '#' + link[1] : link[1]
            settle(f, this.fields[this.fields.length - 2])
            if (f.kind && !inInstr(this.fields.length - 1)) sink.push({ t: 'field', kind: f.kind, ...fieldInstr(f.instr), s, src })
          } else if (type === 'end') {
            if (f && f.phase === 'instr') {
              const kind = f.paged ? fieldKind(f.instr) : undefined
              if (kind && !inInstr(this.fields.length - 1)) sink.push({ t: 'field', kind, ...fieldInstr(f.instr), s, src })
            }
            this.fields.pop()
            this.openFields.delete(f?.n ?? 0)
          }
          break
        }
        case 'instrText':
          if (f) f.instr += c.t
          break
        case 't':
        case 'delText':
          if (hidden) break
          if (c.t) {
            // (the result of a field the PDF layout works out again: its instruction comes along)
            const late = f?.late
            text(c.t, s, f?.link ?? href, late?.instr.trim(), late?.n)
          }
          break
        case 'tab':
        case 'ptab':
          if (!hidden) text('\t')
          break
        case 'br':
          if (c.a.type === 'page') sink.pageBreak()
          else text('\n')
          break
        case 'cr':
          text('\n')
          break
        case 'noBreakHyphen':
          text('\u2011')
          break
        case 'softHyphen':
          text('\u00AD')
          break
        case 'sym': {
          // a symbol is an object of its own: shown as its glyph in its font, but kept as the code and font the file has
          // (as text it was written back as the letter the code reads as in a normal font: Wingdings F0E0, an arrow, became "à")
          if (hidden) break
          const code = parseInt(c.a.char ?? '', 16)
          if (!code) break
          const font = c.a.font
          const sy: SymChar = { ...(font ? { font } : {}), char: c.a.char!.toUpperCase() }
          const style = { ...s, font: font ? `"${font}", ${s.font ?? 'serif'}` : s.font }
          sink.push({ t: 'ref', text: String.fromCharCode(code >= 0xf000 ? code - 0xf000 : code), s: style, sym: sy, ...pick({ src: objSrc(c) }, 'src'), ...(tc ? { tc } : {}) })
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
          sink.push({
            t: 'ref', text: this.hooks.note?.(c.n === 'footnoteReference' ? 'foot' : 'end', c.a.id) ?? c.a.id ?? '*', s: { ...s, va: 'sup' }, src: objSrc(c),
            ...(c.a.id !== undefined ? { note: [c.n === 'footnoteReference' ? 'foot' : 'end', c.a.id] as ['foot' | 'end', string] } : {}),
          })
          break
        case 'footnoteRef':
        case 'endnoteRef': {
          // a note's own mark (notes read for the PDF layout only)
          const mark = this.hooks.noteMark?.()
          if (mark) sink.push({ t: 'text', text: mark, s: { ...s, va: 'sup' } })
          break
        }
      }
    }
    // the runs of a field the converter does not model as one (DATE, MERGEFIELD, TOC…), and runs made of markup it does not read
    // (and the text of a field nested in an instruction, which is not shown)
    if (r.c.some((c) => !RUN_KNOWN.has(c.n) || ((c.n === 'fldChar' || c.n === 'instrText' || c.n === 't' || c.n === 'delText' || c.n === 'tab' || c.n === 'ptab') && !this.inField.has(r))) || r.a['#mc']) keep()
  }

  private target(id: string | undefined): string | undefined {
    if (!id) return undefined
    const rel = this.rels.get(id)
    return rel && !rel.external ? rel.target : undefined
  }

  private boxBlocks(roots: XEl[]): Block[] {
    const blocks: Block[] = []
    const saved = this.cur
    this.boxDepth++
    for (const t of roots) for (const c of t.c) this.blocks(c, blocks)
    this.boxDepth--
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
    const txbx = descAll(gd, 'txbxContent')
    if (txbx.length) {
      const blocks = this.boxBlocks(txbx)
      const spPr = desc(gd, 'spPr')
      // hex digits only: the fill becomes a CSS background, where anything more (a url()) would be loaded
      const fill = fileHex(path(spPr, 'solidFill', 'srgbClr')?.a.val)
      const ln = fileHex(path(spPr, 'ln', 'solidFill', 'srgbClr')?.a.val)
      sink.push({ t: 'box', w, h, blocks, fill, border: ln ? `1px solid ${ln}` : undefined, src, ...(fl ? { fl } : {}) })
      return
    }
    const blip = desc(gd, 'blip')
    const target = this.target(blip?.a['r:embed'])
    if (target) {
      const click = this.rels.get(kid(docPr, 'hlinkClick')?.a['r:id'] ?? '')?.target
      const sr = desc(gd, 'srcRect')
      const cut = (v: string | undefined) => Math.max(0, Math.min(num(v, 0)! / 100000, 1))
      const crop: [number, number, number, number] | undefined = sr && (sr.a.l || sr.a.t || sr.a.r || sr.a.b) ? [cut(sr.a.l), cut(sr.a.t), cut(sr.a.r), cut(sr.a.b)] : undefined
      sink.push({ t: 'img', target, w, h, alt: docPr?.a.descr || docPr?.a.title || undefined, href: click ?? href, src, rid: blip?.a['r:embed'], ...(cm ? { cm } : {}), ...(fl ? { fl } : {}), ...(crop ? { crop } : {}) })
      return
    }
    const chart = desc(gd, 'chart')
    if (chart) {
      const model = this.hooks.chart?.(this.target(chart.a['r:id']) ?? '')
      sink.push({ t: 'shape', w, h, label: 'Chart', ...(model ? { chart: model } : {}), src, ...(fl ? { fl } : {}) })
    }
    else if (desc(gd, 'relIds')) sink.push({ t: 'shape', w, h, label: 'Diagram', src })
    else {
      // a shape of no text: its outline, for the PDF layout (the view shows nothing of it)
      const geo = this.shapeGeo(gd)
      sink.push(geo ? { t: 'shape', w, h, src, geo, ...(fl ? { fl } : {}) } : { t: 'shape', w: 0, h: 0, src })
    }
  }

  /** a DrawingML shape's preset geometry, fill and line (its own, else its style's theme colors) */
  private shapeGeo(gd: XEl | undefined): ShapeGeo | undefined {
    // (a group of shapes is not drawn: its children are placed in the group's own space)
    if (desc(gd, 'wgp') || desc(gd, 'grpSp')) return undefined
    const sp = desc(gd, 'wsp')
    const spPr = kid(sp, 'spPr')
    const prst = kid(spPr, 'prstGeom')?.a.prst
    if (!sp || !spPr || !prst) return undefined
    const color = (e: XEl | undefined): string | undefined => {
      const srgb = kid(e, 'srgbClr')
      if (srgb) return fileHex(srgb.a.val)
      const sch = kid(e, 'schemeClr')?.a.val
      return sch ? this.theme.colors[sch === 'tx1' ? 'dk1' : sch === 'bg1' ? 'lt1' : sch === 'tx2' ? 'dk2' : sch === 'bg2' ? 'lt2' : sch] : undefined
    }
    const style = kid(sp, 'style')
    const fill = kid(spPr, 'noFill') ? undefined : (color(kid(spPr, 'solidFill')) ?? (kid(spPr, 'solidFill') || kid(spPr, 'gradFill') ? undefined : color(kid(style, 'fillRef'))))
    const ln = kid(spPr, 'ln')
    const line = kid(ln, 'noFill') ? undefined : (color(kid(ln, 'solidFill')) ?? color(kid(style, 'lnRef')))
    const xfrm = kid(spPr, 'xfrm')
    const lw = num(ln?.a.w)
    return {
      prst, ...(fill ? { fill } : {}), ...(line ? { line } : {}), ...(lw !== undefined ? { lw: emuToPt(lw) } : {}),
      ...(xfrm?.a.flipH === '1' ? { flipH: true } : {}), ...(xfrm?.a.flipV === '1' ? { flipV: true } : {}),
    }
  }

  private vml(el: XEl, href: string | undefined, sink: Sink, src?: SrcRef): void {
    const tb = desc(el, 'txbxContent')
    const shape = desc(el, 'shape') ?? desc(el, 'rect')
    const style = shape?.a.style
    const w = cssLen(style, 'width') ?? 0
    const h = cssLen(style, 'height') ?? 0
    const fl = vmlFloat(style, desc(el, 'wrap'))
    if (tb) {
      sink.push({ t: 'box', w, h, blocks: this.boxBlocks([tb]), src, ...(fl ? { fl } : {}) })
      return
    }
    const target = this.target(desc(el, 'imagedata')?.a['r:id'])
    const tp = desc(el, 'textpath')
    if (target && w && h) sink.push({ t: 'img', target, w, h, href, src, ...(fl ? { fl } : {}) })
    else if (tp?.a.string && shape) {
      // WordArt (a watermark): its text across the shape, for the PDF layout; the view shows nothing of it
      const font = /font-family\s*:\s*&quot;([^&;]+)&quot;|font-family\s*:\s*"?([^";]+)"?/i.exec(tp.a.style ?? '')
      const rot = /rotation\s*:\s*(-?[\d.]+)/i.exec(style ?? '')
      const fill = desc(el, 'fill')
      const op = fill?.a.opacity
      const wm: WordArt = {
        text: tp.a.string,
        ...(font ? { font: cssFont((font[1] ?? font[2]).trim()) } : {}),
        ...(vmlColor(shape.a.fillcolor) ? { color: vmlColor(shape.a.fillcolor) } : {}),
        ...(op ? { opacity: Math.max(0, Math.min(1, op.endsWith('f') ? Number(op.slice(0, -1)) / 65536 : Number(op))) || 1 } : {}),
        ...(rot ? { rot: Number(rot[1]) } : {}),
      }
      sink.push({ t: 'shape', w, h, src, wm, ...(fl ? { fl } : {}) })
    } else sink.push({ t: 'shape', w: 0, h: 0, src })
  }

  table(el: XEl): Table {
    this.tableDepth++
    const id = this.tableDepth === 1 && !this.boxDepth ? this.hooks.table?.(el) : undefined
    try {
      const t = this.tableInner(el)
      if (id !== undefined) t.item = id
      return t
    } finally {
      this.tableDepth--
    }
  }

  private tableInner(el: XEl): Table {
    const tblPr = kid(el, 'tblPr')
    const ts = this.styles.table(kid(tblPr, 'tblStyle')?.a.val)
    const look = readLook(kid(tblPr, 'tblLook'))
    const borders = { ...ts.borders, ...readTableBorders(kid(tblPr, 'tblBorders')) }
    const mar = { top: 0, bottom: 0, left: 5.4, right: 5.4, ...ts.cellMar, ...readMargins(kid(tblPr, 'tblCellMar')) }
    const cols = kids(kid(el, 'tblGrid'), 'gridCol').map((g) => (num(g.a.w) ?? 0) / 20)
    const jc = kid(tblPr, 'jc')?.a.val
    const ind = kid(tblPr, 'tblInd')
    const rowEls = flatten(el, 'tr')

    interface Tmp extends TableCell { gs: number; vm?: 'restart' | 'continue'; tcB: ReturnType<typeof readTableBorders>; gone?: boolean; ri: number }
    const grid: { row: TableRow; cells: Tmp[] }[] = []
    let nCols = cols.length
    rowEls.forEach((tr, ri) => {
      const trPr = kid(tr, 'trPr')
      const th = kid(trPr, 'trHeight')
      const row: TableRow = { cells: [], src: ri }
      if (th?.a.val) {
        row.h = Number(th.a.val) / 20
        row.exact = th.a.hRule === 'exact'
      }
      if (kid(trPr, 'tblHeader')) row.header = true
      if (onOff(kid(trPr, 'cantSplit'))) row.cantSplit = true
      let col = num(kid(trPr, 'gridBefore')?.a.val, 0)!
      const cells: Tmp[] = []
      for (const [tci, tc] of flatten(tr, 'tc').entries()) {
        const tcPr = kid(tc, 'tcPr')
        const span = Math.max(1, num(kid(tcPr, 'gridSpan')?.a.val, 1)!)
        const vmEl = kid(tcPr, 'vMerge')
        const conds: string[] = []
        if (!look.noVBand) conds.push((col - (look.firstCol ? 1 : 0)) % 2 === 0 ? 'band1Vert' : 'band2Vert')
        if (!look.noHBand) {
          const bi = ri - (look.firstRow ? 1 : 0)
          if (bi >= 0) conds.push(bi % 2 === 0 ? 'band1Horz' : 'band2Horz')
        }
        if (look.firstCol && col === 0) conds.push('firstCol')
        if (look.lastCol && nCols && col + span >= nCols) conds.push('lastCol')
        if (look.firstRow && ri === 0) conds.push('firstRow')
        if (look.lastRow && ri === rowEls.length - 1) conds.push('lastRow')
        let shd = ts.shd
        let crs: RunStyle = {}
        for (const k of conds) {
          const cf = ts.cond[k]
          if (!cf) continue
          if (cf.shd) shd = cf.shd
          crs = merge(crs, cf.rs)
        }
        shd = shading(kid(tcPr, 'shd')) ?? shd
        const prev = this.tableLayer
        this.tableLayer = { ps: ts.ps, rs: merge(ts.rs, crs) }
        const blocks: Block[] = []
        for (const c of tc.c) if (c.n !== 'tcPr') this.blocks(c, blocks)
        this.tableLayer = prev
        // (the tables it holds are found again in the XML by their place, when the table around them is written)
        let nested = 0
        for (const b of blocks) if (b.t === 'tbl') b.nest = [ri, tci, nested++]
        const cm = readMargins(kid(tcPr, 'tcMar'))
        const va = kid(tcPr, 'vAlign')?.a.val
        const tcW = kid(tcPr, 'tcW')
        cells.push({
          blocks,
          src: [ri, tci],
          colSpan: span,
          rowSpan: 1,
          w: tcW && (tcW.a.type ?? 'dxa') === 'dxa' ? Number(tcW.a.w) / 20 : undefined,
          shd,
          vAlign: va === 'center' ? 'middle' : va === 'bottom' ? 'bottom' : undefined,
          borders: {},
          pad: [cm.top ?? mar.top, cm.right ?? mar.right, cm.bottom ?? mar.bottom, cm.left ?? mar.left],
          gs: col,
          vm: vmEl ? (vmEl.a.val === 'restart' ? 'restart' : 'continue') : undefined,
          tcB: readTableBorders(kid(tcPr, 'tcBorders')),
          ri,
        })
        col += span
      }
      nCols = Math.max(nCols, col)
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
    const nRows = grid.length
    const rows: TableRow[] = grid.map(({ row, cells }) => {
      for (const c of cells) {
        if (c.gone) continue
        const lastRow = c.ri + c.rowSpan - 1 === nRows - 1
        const b: CellBorders = {
          t: borderCss(c.tcB.top !== undefined ? c.tcB.top : c.ri === 0 ? borders.top : borders.insideH),
          b: borderCss(c.tcB.bottom !== undefined ? c.tcB.bottom : lastRow ? borders.bottom : borders.insideH),
          l: borderCss(c.tcB.left !== undefined ? c.tcB.left : c.gs === 0 ? borders.left : borders.insideV),
          r: borderCss(c.tcB.right !== undefined ? c.tcB.right : c.gs + c.colSpan >= nCols ? borders.right : borders.insideV),
        }
        const { gs: _gs, vm: _vm, tcB: _tcB, gone: _g, ri: _ri, ...cell } = c
        row.cells.push({ ...cell, borders: b })
      }
      return row
    })
    return {
      t: 'tbl',
      cols,
      rows,
      align: jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : undefined,
      indL: ind && (ind.a.type ?? 'dxa') === 'dxa' ? Number(ind.a.w) / 20 : undefined,
    }
  }
}

function flatten(el: XEl, name: string): XEl[] {
  const out: XEl[] = []
  for (const c of el.c) {
    if (c.n === name) out.push(c)
    else if (c.n === 'sdt') out.push(...flatten(kid(c, 'sdtContent') ?? c, name))
    else if (c.n === 'customXml' || c.n === 'sdtContent') out.push(...flatten(c, name))
  }
  return out
}

function readLook(el: XEl | undefined) {
  const look = { firstRow: true, lastRow: false, firstCol: true, lastCol: false, noHBand: false, noVBand: true }
  if (!el) return look
  const hex = el.a.val
  if (hex && /^[0-9a-fA-F]+$/.test(hex) && el.a.firstRow === undefined) {
    const v = parseInt(hex, 16)
    return {
      firstRow: !!(v & 0x20), lastRow: !!(v & 0x40), firstCol: !!(v & 0x80), lastCol: !!(v & 0x100),
      noHBand: !!(v & 0x200), noVBand: !!(v & 0x400),
    }
  }
  const b = (k: string, d: boolean) => (el.a[k] === undefined ? d : el.a[k] === '1' || el.a[k] === 'true')
  return {
    firstRow: b('firstRow', true), lastRow: b('lastRow', false), firstCol: b('firstColumn', true),
    lastCol: b('lastColumn', false), noHBand: b('noHBand', false), noVBand: b('noVBand', true),
  }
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

  constructor(
    private tb: TreeBuilder,
    private onItem: (index: number, els: XEl[]) => void,
  ) {}

  raw = (seg: string) => {
    this.flush()
    this.pending = seg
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
    if (this.depth === 2) {
      if (this.items.length) this.items[this.items.length - 1] += this.tail
      else this.prefix += this.tail
      this.tail = ''
      this.inItem = true
      this.buf = ''
      this.els = []
    }
    this.flush()
    const skip = this.tb.open(name, attrs)
    if (!skip) this.depth++
    return skip
  }

  close(name: string): void {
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
  // ---- edit state ----
  /** raw XML of each body child (exact source) */
  items: string[] = []
  prefix = ''
  suffix = ''
  info = new Map<number, PInfo>()
  /** where each original paragraph lives in the source (never changes); `inner`: in a table or a text box, not in the body itself */
  origLoc = new Map<number, { item: number; ord: number; inner?: boolean }>()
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
  /** the XML of the paragraphs written otherwise than as read (new ones, those whose content changed), see `paraXml` */
  genXml = new Map<number, string>()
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
      const model = await readSavedChart(await this.pkg.xml(rel.target), this.theme, budget).catch((e: Error) => {
        console.warn('[office-engine] chart not read:', e.message)
        return null
      })
      if (model) this.charts.set(rel.target, { ...model, key: key(rel.target) })
    }
  }

  static async open(pkg: OpcPackage, mainPath: string): Promise<DocxDocument> {
    const rels = await pkg.rels(mainPath)
    const themeRel = relOfType(rels, 'theme')
    const theme = parseTheme(themeRel ? await pkg.xml(themeRel.target) : undefined)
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
    const setRel = relOfType(rels, 'settings')
    const settings = setRel ? await pkg.xml(setRel.target).catch(() => undefined) : undefined
    if (settings) {
      const on = (e: XEl | undefined) => !!e && e.a.val !== '0' && e.a.val !== 'false' && e.a.val !== 'off'
      doc.evenOdd = on(kid(settings, 'evenAndOddHeaders'))
      // (a stop every 0 pt is none: Word's half inch then; 22 in is the widest page Word has)
      const tab = num(kid(settings, 'defaultTabStop')?.a.val)
      if (tab !== undefined && tab >= 20 && tab <= 31680) doc.tabStop = tab / 20
      doc.ulTrail = on(path(settings, 'compat', 'ulTrailSpace'))
      for (const [k, tag] of [['foot', 'footnotePr'], ['end', 'endnotePr']] as const) {
        const pr = kid(settings, tag)
        const fmt = kid(pr, 'numFmt')?.a.val
        if (fmt) doc.noteFmt[k] = fmt
        doc.noteStart[k] = Math.max(1, Math.min(num(kid(pr, 'numStart')?.a.val, 1)!, 999_999))
      }
    }
    return doc
  }

  get dirty() {
    return this.edited || this.pkg.dirty || this.comments.dirty
  }

  markEdited() {
    this.edited = true
  }

  /** relationship ids of the headers / footers shown (final section) */
  hfRefs?: Record<HFKind, string | undefined>
  /** the parts of even pages (shown when `evenOdd`); the editor does not change them */
  evenRefs: { header?: string; footer?: string } = {}
  /** the file sets different headers / footers for odd and even pages */
  evenOdd = false
  /** the default tab stop of the file, pt (w:defaultTabStop); undefined: Word's half inch */
  tabStop?: number
  /** the file has the lines under text drawn under the spaces a line ends with (w:ulTrailSpace) */
  ulTrail = false
  /** number format and first number of footnotes / endnotes (settings.xml; Word's defaults otherwise) */
  noteFmt = { foot: 'decimal', end: 'lowerRoman' }
  noteStart = { foot: 1, end: 1 }
  private noteSeq = { foot: new Map<string, number>(), end: new Map<string, number>() }

  /** what a footnote / endnote reference shows: its place among the notes of the document, in the format of its kind */
  noteText = (kind: 'foot' | 'end', id: string | undefined): string | undefined => {
    if (id === undefined) return undefined
    const seq = this.noteSeq[kind]
    let n = seq.get(id)
    if (n === undefined) seq.set(id, (n = seq.size + this.noteStart[kind]))
    return formatNumber(n, this.noteFmt[kind])
  }
  /** headers / footers created by the editor: referenced from the sections on save */
  hfNew = new Map<HFKind, string>()
  /** "different first page" as set by the editor (undefined: as in the file) */
  titlePgSet?: boolean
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
  again(): Promise<DocxDocument> {
    return DocxDocument.open(this.pkg, this.mainPath)
  }

  /** the text of fields the body never ends, in `blocks` streamed from it, as written (they are known once it is all read) */
  unfield(blocks: Block[]): void {
    this.bodyConv?.unfield(blocks)
  }

  /** the headers / footers, converted with the styles as they are now; undefined when the document has none */
  async headers(): Promise<HeaderFooters | undefined> {
    const r = this.hfRefs
    if (!r || !(Object.values(r).some(Boolean) || this.evenRefs.header || this.evenRefs.footer)) return undefined
    return {
      header: await this.headerFooter(r.header),
      footer: await this.headerFooter(r.footer),
      firstHeader: await this.headerFooter(r.firstHeader),
      firstFooter: await this.headerFooter(r.firstFooter),
      evenHeader: await this.headerFooter(this.evenRefs.header),
      evenFooter: await this.headerFooter(this.evenRefs.footer),
    }
  }

  /** a header / footer part's blocks, by its relationship id */
  async headerFooter(id: string | undefined): Promise<Block[] | undefined> {
    const rel = id ? this.rels.get(id) : undefined
    if (!rel) return undefined
    const root = await this.pkg.xml(rel.target)
    if (!root) return undefined
    const rels = await this.pkg.rels(rel.target)
    const read = (fieldsCut: boolean) => {
      const conv = new Converter(this.styles, this.numbering, this.theme, rels, fieldsCut ? { fieldsCut } : {})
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
   * note's mark (the number its reference shows). Read for the PDF layout, after `stream` (which numbers the notes).
   */
  async notes(kind: 'foot' | 'end'): Promise<Map<string, Block[]>> {
    const rel = relOfType(this.rels, kind === 'foot' ? 'footnotes' : 'endnotes')
    if (!rel || !this.pkg.has(rel.target)) return new Map()
    const root = await this.pkg.xml(rel.target)
    if (!root) return new Map()
    const rels = await this.pkg.rels(rel.target)
    const read = (fieldsCut: boolean) => {
      const out = new Map<string, Block[]>()
      let mark: string | undefined
      const conv = new Converter(this.styles, this.numbering, this.theme, rels, { noteMark: () => mark, chart: (target) => this.charts.get(target), ...(fieldsCut ? { fieldsCut } : {}) })
      for (const n of root.c) {
        if (n.n !== 'footnote' && n.n !== 'endnote') continue
        const id = n.a.id
        // (the separators are drawn by the layout; a note no reference shows is not drawn)
        if (id === undefined || (n.a.type && n.a.type !== 'normal') || !this.noteSeq[kind].has(id)) continue
        mark = this.noteText(kind, id)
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
    const hooks: ConvHooks = {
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
      section: (sectPr) => {
        for (const tag of ['headerReference', 'footerReference']) for (const r of kids(sectPr, tag)) if (r.a['r:id']) carried.set(`${tag}:${r.a.type ?? 'default'}`, r.a['r:id'])
      },
      para: (el, rec, inner) => {
        const ord = ords.get(el)
        if (ord === undefined) return undefined
        const pid = this.nextPid++
        const info = rec as PInfo
        info.item = item
        info.ord = ord
        this.info.set(pid, info)
        this.origLoc.set(pid, inner ? { item, ord, inner } : { item, ord })
        this.ordPid.set(`${item}:${ord}`, pid)
        let list = this.itemParas.get(item)
        if (!list) this.itemParas.set(item, (list = []))
        list[ord] = pid
        return pid
      },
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
        return model && showable(shown, model) ? model : undefined
      },
    }
    if (this.fieldsCut) hooks.fieldsCut = true
    const conv = new Converter(this.styles, this.numbering, this.theme, this.rels, hooks)
    const baseMeta = {
      font: this.styles.docRs.font ?? '"Times New Roman", serif',
      sz: this.styles.docRs.sz ?? 10,
      styles: this.styles.quickStyles(),
      ...(this.tabStop !== undefined ? { tab: this.tabStop } : {}),
      ...(this.ulTrail ? { ulTrail: true } : {}),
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
      // (all an item gives at once: an mc:AlternateContent is read as the elements of its branch)
      const made = pending.slice(before)
      if (made.length === 1 && made[0].t === 'tbl') this.tableItems.add(index)
      if (!firstSect) for (const b of made) if (b.t === 'sect') firstSect = b.page
    }
    let capture: Capture | undefined
    const tb = new TreeBuilder({ understood: DOCX_UNDERSTOOD, emitDepth: 2, onElement: (el) => capture!.element(el) })
    capture = new Capture(tb, onItem)
    const flush = () => {
      if (!pending.length) return
      cb.onBlocks(pending)
      pending = []
      lastFlush = Date.now()
    }
    const stream = await this.pkg.zip.stream(this.mainPath, cb.onProgress)
    await parseXmlStream(stream, capture, {
      signal: cb.signal,
      raw: capture.raw,
      onChunk: async () => {
        const now = Date.now()
        if (held) {
          if (now - started < hold) return
          held = false
          cb.onMeta({ page: firstSect ?? { ...DEFAULT_PAGE }, ...baseMeta })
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
    this.page = pageSetup(sect)
    const meta: DocxMeta = { page: { ...this.page }, ...baseMeta, final: true }
    if (sect) {
      meta.sectKind = kid(sect, 'type')?.a.val ?? 'nextPage'
      const ref = (tag: string, type: string) => kids(sect, tag).find((r) => (r.a.type ?? 'default') === type)?.a['r:id'] ?? carried.get(`${tag}:${type}`)
      meta.titlePg = !!kid(sect, 'titlePg') && kid(sect, 'titlePg')?.a.val !== '0' && kid(sect, 'titlePg')?.a.val !== 'false'
      this.titlePg = meta.titlePg
      // first-page parts are known even when "different first page" is off (turning it on shows them)
      const first = (tag: string) => ref(tag, 'first')
      this.evenRefs = { header: ref('headerReference', 'even'), footer: ref('footerReference', 'even') }
      if (this.evenOdd) meta.evenOdd = true
      this.hfRefs = { header: ref('headerReference', 'default'), footer: ref('footerReference', 'default'), firstHeader: first('headerReference'), firstFooter: first('footerReference') }
      Object.assign(meta, await this.headers())
      meta.sx = sectExtra(sect)
    }
    cb.onMeta(meta)
    flush()
  }

  get ready() {
    return this.captured
  }

  /**
   * Re-converts generated paragraph XML into blocks (styles, list levels resolved by the engine). `asRead`: the XML is
   * the file's own paragraph `pid`, which has the comment threads it had when the file was read. `inBoxes`: the
   * paragraphs in its text boxes.
   */
  reconvert(pid: number, xml: string, map: GenRun[], layer: Layer | undefined, marker?: ListMarker, asRead = false, inBoxes: (number | undefined)[] = []): { blocks: Block[]; rec: ParaRecord } {
    const root = parseXml(xml, undefined, DOCX_UNDERSTOOD)
    const forced: NonNullable<ConvHooks['forced']> = { pid, root, map, layer, marker }
    const hooks: ConvHooks = { forced, note: this.noteText, chart: (target) => this.charts.get(target) }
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
    const out: Block[] = []
    conv.paragraph(root, out)
    return { blocks: out, rec: forced.rec! }
  }

  /**
   * The paragraphs of the body as they stand, in order: a table the editor regenerated by the paragraphs in its cells.
   * Those of the file that no edit reached included. (What a save writes them in: the order the editor's model must have.)
   */
  order(): number[] {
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

  /** Recomputes list markers in document order; returns changed ones. */
  recomputeMarkers(): Map<number, PInfo> {
    const changed = new Map<number, PInfo>()
    this.numbering.reset()
    const visit = (pid: number) => {
      const inf = this.info.get(pid)
      if (!inf) return
      let next: ListMarker | undefined
      let lst: 'bullet' | 'number' | undefined
      if (inf.num) {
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
