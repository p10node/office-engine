import { useCallback, useEffect, useId, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react'
import { capOf, clearsIn } from '../../core/docx/wrap'
import type { Block, DocxMeta, Inline, HFKind, ListMarker, PageBorders, PageSetup, Paragraph, Table } from '../../core/docx/types'
import { DEFAULT_PAGE, noteKey } from '../../core/docx/types'
import { columnsIn, borderBox, dropOf, flatEnd, isSectionPages, lineNumberGap, numFormat, pageNumber, sidesOf, LEAST_TEXT, movesText, textArea, type HFPageKind } from '../../core/docx/sections'
import { beside } from '../../core/docx/spacing'
import { screenLine, type LineSide } from '../../core/docx/border-lines'
import { fitBody, fitParts } from '../../core/docx/rel-size'
import { isHidden } from '../../core/docx/table-look'
import { cssColor } from '../../core/color'
import { anchorName, openHref } from '../../core/url'
import { pictureInfo, printedSize } from '../../core/picture'
import { SAVES_SOURCE } from '../../core/plain'
import { photoTurn } from '../edit/picture'
import { turnedSize } from '../../core/docx/shapes'
import { headingLevel, listPlaces, type ListPlace } from '../../core/docx/structure'
import type { DocumentClient } from '../../core/worker/client'
import { claimFocus, lowerIndex, useForceUpdate, useIsoLayoutEffect, useLatest, useSize } from '../common/hooks'
import { useDropPictures, useFileOps, useFind, useSelectAll, useViewer } from '../common/Slots'
import { Status } from '../common/Status'
import { ZoomControl, type Zoom } from '../common/ZoomControl'
import { useViewCommands, useControllerObserved } from '../controller'
import { applyDocx, docxFormat } from '../edit/format'
import { ContextMenu, type MenuItem } from '../common/ContextMenu'
import { PromptDialog, Toast, type PromptSpec } from '../common/Dialog'
import { domFromPos, getSel, opInsert, paraRanges, posAtPoint, posFromDom, rangesIn, selIn, selPoints } from '../edit/input'
import { download, Icon, pickFiles } from '../edit/Toolbar'
import { collapsed, runsText, type RRun, type Sel } from '../edit/rich'
import { readsAs, sameBlock, type Place } from './place'
import { movedBy, placeAt, scrolledFrom, TRIES, type ZoomPlace } from './zoom-place'
import type { DocxEditor, FormatState } from './DocxEditor'
import type { CommentRange } from './held'
import { forgetWraps, takesTrackedOnly, useOpenDocx, type DocxWatch, type OpenDocx } from './open'
import { markCss, useCommentsCtl, useCommentsState, type CommentHost, type CommentsCtl, type PlacedThread } from '../comments/Comments'
import { commentKeys } from '../comments/CommentsPanel'
import { DocxToolbar, styleChoices, type ImageActions } from './DocxToolbar'
import { FindBar, type Match } from './FindBar'
import { findRuby, intoRuby, markGuides, type RubyMatch } from './ruby-find'
import { findLive } from './track'
import { findAll } from '../../core/find'
import { swapHighlight } from './highlight'
import { drawnKey, eachParagraph, headerFooters, noteStories, type Notes, type Spot, type Story } from './walk'
import { notesList } from './NotesList'
import { flowDocument } from './flow-doc'
import { domKey, MeasureNotes, PageFoot, setEndSizes, useNoteIds, usePageNotes, type PageNotesView } from './page-notes'
import { numbered as numberedBlocks, numberedNotes, type NoteNumbers } from '../../core/docx/note-numbers'
import { pageObjects, styledOn, stylesShown, type PageAt, type StyledPages } from '../../core/docx/page-values'
import { cellPage, notesOnPages, numberedBlock, pageBlocks, styledOnPages } from './page-values'
import { HeaderFooterDialog } from './HeaderFooterDialog'
import { PageSetupDialog } from './PageSetupDialog'
import { ParagraphDialog } from './ParagraphDialog'
import { saveHtml, saveMarkdownFile } from '../../core/htmlcheck'
import { docxToHtml, docxToMarkdown, docxToText, fileTable, pictureData } from '../file/text'
import { BlockView, ctxIn, frameOf, joinsOf, inkOver, placeOf, spaceAround, type RenderCtx, type Space } from './render'
import { shownText, anchorPlace, headingsIn } from './anchors'
import { PLACED } from './float'
import { drawsNothing, gone, goneParagraph } from '../../core/docx/hidden'
import { columnAt, columnsOf, endBefore, floatsOf, headOf, lineNumbers, numberPages, pageAt, pageHF, pagesOf, paginate, pieceOf, sameWidths, sectionOf, secsFor, viewSections, type LineNo, type Lines, type Sized, type Uneven, type PageSlice, type ViewPage, type ViewSection, type SectionCache, type PageAreas, type PageWraps } from './paginate'
import { partStrips } from './beside'
import { changedRows, clearLines, joinRows, lineStarts, paraLines, paraNotes, PROBE_CSS, scaleIn, tableLines, tableNotes, unscaled, type MeasuredTable } from './measure'
import { useLongScroll } from './longscroll'
import { live } from './rows'
import { layoutTabs } from './tabs'
import { formatCount, formatNumber, langOf, useStrings } from '../strings'
import { docxFonts, docxPageFonts } from '../../core/fonts'
import { lineRatio } from './line-height'
import { useDocFonts } from '../common/fonts'
import { tally, uncounted, withNotes, type Count } from './count'
import { cmd, keyOf, shortcut } from '../common/keys'
import { textCommand, type TextCommand } from '../edit/text-keys'
import { docOf, isElement, winOf } from '../common/dom'

const PX = 4 / 3
const GAP = 16
const PAD = 24
// Stay below browser element-height limits, as the spreadsheet view does.
const MAX_SCROLL_PX = 12_000_000
/** matches of Find kept to be shown and stepped through */
const MAX_SHOWN_MATCHES = 5000

/**
 * A match of Find. `out`: it is not in text the editor changes (`pa` is then ""): a text box, a table in a table, a
 * field over paragraphs, or (`part`) a header or footer
 */
type DocMatch = Match & { ruby?: RubyMatch; out?: { key: string; at: string; o: number; part?: Block[] } }

/** the style of the element that draws the lines around a page */
function pageLines(pb: PageBorders): CSSProperties {
  const sides = (['top', 'right', 'bottom', 'left'] as LineSide[]).map((side) => (pb[side as 'top'] ? screenLine(pb[side as 'top']!, side) : undefined))
  const layers = sides.flatMap((s) => s?.layer ?? [])
  return { borderTop: sides[0]?.border, borderRight: sides[1]?.border, borderBottom: sides[2]?.border, borderLeft: sides[3]?.border, ...(layers.length ? { background: layers.join(', ') } : {}) }
}

/** the elements drawn for the paragraphs that have no address, by `drawnKey` (header rows shown again left out) */
function drawnUnaddressed(root: Element): Map<string, HTMLElement[]> {
  const out = new Map<string, HTMLElement[]>()
  for (const el of root.querySelectorAll<HTMLElement>('[data-at]')) {
    if (el.closest('.de-head-copy')) continue
    const of = out.get(el.dataset.at!)
    if (of) of.push(el)
    else out.set(el.dataset.at!, [el])
  }
  return out
}

/** the rendered element of the inline object at (pa, o) — its <img> when it is a picture */
function findObj(root: HTMLElement, pa: string, o: number): HTMLElement | null {
  for (const p of root.querySelectorAll<HTMLElement>(`[data-pa="${pa}"]`)) {
    // (of a paragraph a page cuts, a float is drawn in the first part, wherever its character is)
    for (const sp of p.querySelectorAll<HTMLElement>(`[data-obj][data-o="${o}"]:not(.de-float-mark), .de-float-of[data-float="${o}"] > .de-float`)) {
      if (sp.closest('[data-pa]') !== p) continue
      // (of a floating text box or shape the box itself, not a picture that is in it)
      if (sp.classList.contains('de-float') && !sp.matches('.de-float-pic, .de-float-row')) return sp
      return sp.querySelector('.de-pic') ?? sp.querySelector('img') ?? sp
    }
  }
  return null
}

/** (x, y) is on a letter of a floating text box: a press there is for its text, which the browser selects */
function onText(float: Element, x: number, y: number): boolean {
  const range = document.createRange()
  for (const box of float.querySelectorAll('.de-tbox')) {
    const walk = document.createTreeWalker(box, NodeFilter.SHOW_TEXT)
    for (let n = walk.nextNode(); n; n = walk.nextNode()) {
      if (!n.textContent!.trim()) continue
      range.selectNodeContents(n)
      if ([...range.getClientRects()].some((r) => x >= r.left && x < r.right && y >= r.top && y < r.bottom)) return true
    }
  }
  return false
}

/**
 * The floating object of the body a press is on: the one pressed, or one behind the text where no paragraph lies over it.
 * `behind`: that one is selected by a click only, a press that moves is for the text. `through`: what is meant is the one
 * behind the text, also where a paragraph lies over it
 */
function floatPressed(t: HTMLElement, x: number, y: number, through = false): { el: HTMLElement; behind: boolean } | null {
  let el = t.closest<HTMLElement>('.de-float')
  if (el?.closest('.de-hf')) return null
  if (!el) {
    const page = t.closest('.de-page')
    if (!page || t.closest('.de-hf, .de-page-notes, .de-endnote') || (!through && t.closest('[data-pa]'))) return null
    // (the one that is drawn on top there: of those with one place in the order the later one)
    let top = -Infinity
    for (const f of page.querySelectorAll<HTMLElement>('.de-page-body .de-float[data-behind]')) {
      const r = f.getBoundingClientRect()
      const z = Number(f.style.zIndex)
      if (z >= top && x >= r.left && x < r.right && y >= r.top && y < r.bottom) [el, top] = [f, z]
    }
  }
  return el && (through || !onText(el, x, y)) ? { el, behind: el.hasAttribute('data-behind') } : null
}

/** where the floating object `el` is in the text: of a paragraph a page cuts, it may be drawn in another part than its character is in */
function floatPlace(root: HTMLElement, el: HTMLElement) {
  const of = el.closest<HTMLElement>('.de-float-of')
  return of ? { pa: of.closest<HTMLElement>('[data-pa]')!.dataset.pa!, o: Number(of.dataset.float) } : posFromDom(root, el, 0)
}

interface Box {
  x: number
  y: number
  w: number
  h: number
}
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const

/**
 * The frame of the selected picture: the box on screen; of a turned picture, its own frame, turned, in the middle of that
 * box (which is the room the turned frame takes)
 */
function selStyle(box: Box, img: FormatState['img'] | null): CSSProperties {
  if (!img?.rot) return { left: box.x, top: box.y, width: box.w, height: box.h }
  const k = box.w / Math.max(1, turnedSize(img.w, img.h, img.rot).w)
  const [w, h] = [img.w * k, img.h * k]
  return { left: box.x + (box.w - w) / 2, top: box.y + (box.h - h) / 2, width: w, height: h, transform: `rotate(${img.rot}deg)` }
}

/** the pointer of a resize handle, turned with its picture */
function handleCursor(d: (typeof HANDLES)[number], rot: number) {
  const at = ['n', 'ne', 'e', 'se', 's', 'sw', 'w', 'nw'].indexOf(d)
  return ['ns-resize', 'nesw-resize', 'ew-resize', 'nwse-resize'][((Math.round(at + rot / 45) % 4) + 4) % 4]
}

/** an entry of the outline: the path of the heading, its level and text */
interface OutlineItem {
  pa: string
  lvl: number
  text: string
}

/** heading entries for the outline panel; `cells`: with those in tables, which Word leaves out and GitHub does not */
function outlineOf(blocks: Block[], titleId: string | undefined, cells: boolean) {
  const out: OutlineItem[] = []
  const add = (b: Block, pa: string) => {
    if (b.t !== 'p' || b.pid === undefined) return
    const title = !!titleId && b.sid === titleId
    const level = headingLevel(b)
    const lvl = title ? 0 : level !== undefined && level <= 6 ? level - 1 : undefined
    if (lvl === undefined) return
    // (what stands for a picture or a note mark is no text)
    const text = shownText(b).replace(/\uFFFC/g, '').trim()
    const number = b.marker?.num && b.marker.num.fmt !== 'bullet' ? b.marker.text.trim() : ''
    if (text) out.push({ pa, lvl: title ? 0 : lvl + (titleId ? 1 : 0), text: number ? `${number} ${text}` : text })
  }
  blocks.forEach((b, bi) => {
    if (b.t !== 'tbl') add(b, String(bi))
    else if (cells) for (const { pa, p } of headingsIn([b])) add(p, `${bi}${pa.slice(1)}`)
  })
  return out
}
/** the last of them that does not stand behind the paragraph `pa` */
const headingAt = (items: OutlineItem[], pa: string) => {
  const at = pa.split('.').map(Number)
  return items.reduce((acc, h, i) => {
    const d = h.pa.split('.').map((n, k) => Number(n) - (at[k] ?? 0)).find((x) => x)
    return !d || d < 0 ? i : acc
  }, -1)
}
/**
 * Whether what reaches past the foot of page `p` is a picture or another object higher than a page's text (`avail`, px)
 * and nothing else: it is in a paragraph of the body, the last on the page, which shows nothing else there. What has
 * anything else in it (text beside the picture, a table around it) is never cut off.
 */
function onlyPicture(p: PageSlice, blocks: Block[], lines: WeakMap<Block, Lines>, avail: number): boolean {
  if (p.cols) return false
  let bi = p.end - 1
  while (bi > p.start && gone(blocks, bi)) bi--
  const b = blocks[bi]
  if (b?.t !== 'p') return false
  const at = lines.get(b)?.at
  const from = bi === p.start && p.from ? (at?.[p.from] ?? 0) : 0
  const to = bi === p.end - 1 && p.to !== undefined ? (at?.[p.to] ?? Infinity) : Infinity
  let o = 0
  let tall = false
  for (const x of b.runs) {
    const n = x.t === 'text' ? x.text.length : 1
    if (o < to && o + n > from) {
      if (!tall && (x.t === 'img' || x.t === 'box' || x.t === 'shape') && !('fl' in x && x.fl) && x.h * PX > avail + 0.5) tall = true
      else if (x.t === 'text' ? x.text.replace(/\n/g, '') : !drawsNothing(x)) return false
    }
    o += n
  }
  return tall
}
const editable = (b: Block | undefined): b is Paragraph => !!b && b.t === 'p' && b.pid !== undefined && !b.ro

/** what a block waiting to be measured is drawn and found by (`w`: in that width; `from`: from that character on) */
const measureKey = (i: number, w: number | undefined, from: number | undefined, sig?: string) => (sig !== undefined ? `${i}:${sig}` : w === undefined ? `${i}` : `${i}:${w}:${from ?? ''}`)

export interface DocxViewProps {
  client: DocumentClient
  onStatus?: (s: string) => void
  initialZoom?: Zoom
}

export function DocxView(props: DocxViewProps) {
  const open = useOpenDocx(props.client)
  return open && <Pages key={open.key} {...props} open={open} />
}

function Pages({ client, open, onStatus, initialZoom = 'fit' }: DocxViewProps & { open: OpenDocx }) {
  const viewer = useViewer()
  const str = useStrings()
  const names = useId()
  const { st, editor } = open
  const tables = useRef(new WeakMap<Lines, MeasuredTable>()).current
  const [version, bump] = useForceUpdate()
  const [meta, setMeta] = useState<DocxMeta | null>(open.meta)
  /** how often the text of footnotes or endnotes has changed in the file: what was read of them before is old */
  const [noteText, setNoteText] = useState(0)
  const [pageDlg, setPageDlg] = useState(false)
  /** the paragraphs the Paragraph dialog is open for */
  const [paraDlg, setParaDlg] = useState<ReturnType<DocxEditor['paraShape']>>(null)
  /** header / footer dialog, opened on that part */
  const [hfDlg, setHfDlg] = useState<HFKind | null>(null)
  // an OpenDocument file saved as one: its page styles, headers and footers are kept as they are, changes are not tracked
  const nativeOdt = client.info?.ext === 'odt'
  const openHF = useCallback((k: HFKind) => setHfDlg(k), [])
  const [done, setDone] = useState<{ error?: string } | null>(open.done)
  const [zoom, setZoom] = useState<Zoom>(initialZoom)
  const [scrollRef, size] = useSize<HTMLDivElement>()
  const scroll = useLongScroll(scrollRef, '.de-page')
  const pagesRef = useRef<HTMLDivElement>(null)
  const [domSel, setDomSel] = useState<number[]>([])
  // (the comments controller, for the editor to tell of each change as it is made)
  const cmRef = useRef<CommentsCtl | null>(null)
  /** the document takes tracked changes only */
  const tracksOnly = takesTrackedOnly(client)
  editor.autoFormat = { links: viewer.autoLinks, lists: viewer.autoLists, typography: viewer.typography, lang: (client.info?.imported || client.info?.from ? undefined : meta?.lang) ?? str.locale }
  /**
   * The block at the top of the box and how far below the box's top it starts: put back after the next layout. `y`:
   * where the box was scrolled to on the way there
   */
  const held = useRef<{ b: Block; sub: string; dy: number; y?: number } | null>(null)
  const scrolledTo = useRef<() => number>(() => 0)
  /**
   * The place the view this one replaces was read at, until this one is there (see `KeptView`). `to`: its block here,
   * known once every block has come; `y`: where the box was scrolled to on the way there
   */
  const returning = useRef<{ place: Place; to?: number; y: number; tries: number } | null>(null)
  const holdPlace = useCallback(() => {
    // (the place to be at is the one still being gone to)
    if (returning.current) return
    const sc = scrollRef.current
    const h = held.current
    if ((h && (h.y === undefined || Math.abs(scrolledTo.current() - h.y) <= 1)) || !sc || !pagesRef.current) return
    held.current = null
    const top = sc.getBoundingClientRect().top
    for (const el of pagesRef.current.querySelectorAll<HTMLElement>('[data-pa]:not([data-from])')) {
      const r = el.getBoundingClientRect()
      if (r.bottom <= top + 1) continue
      const pa = el.dataset.pa!
      const bi = parseInt(pa, 10)
      if (st.blocks[bi]) held.current = { b: st.blocks[bi], sub: pa.slice(String(bi).length), dy: r.top - top }
      return
    }
  }, [st, scrollRef])
  scrolledTo.current = scroll.now
  const colResize = useCallback((bi: number, cols: number[]) => editor.setColumnWidths(bi, cols), [editor])
  const isEditing = viewer.editable && !!done && !done.error
  const editingRef = useRef(isEditing)
  editingRef.current = isEditing
  const takesComments = client.info?.protection?.edit === 'comments'
  const [find, setFind] = useState<{ open: boolean; q: string; idx: number; tick: number; page?: number; replace?: boolean }>({ open: false, q: '', idx: 0, tick: 0 })
  const openFind = (replace = false) => setFind((f) => ({ ...f, open: true, replace, tick: f.tick + 1 }))
  /** `behind`: the object behind the text there */
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; behind: { pa: string; o: number } | null } | null>(null)
  const [prompt, setPrompt] = useState<PromptSpec | null>(null)
  const [toast, setToast] = useState<string | null>(null)
  useEffect(() => {
    editor.refusedPictures = (formats) => setToast(str.edit.pictureRefused([...new Set(formats)].join(', ')))
  }, [editor, str])
  // (what a refused command says: in the language of now)
  const strNow = useLatest(str)
  const [outline, setOutline] = useState(false)
  const [painter, setPainter] = useState(!!editor.painter)
  const [img, setImg] = useState<FormatState['img'] | null>(null)
  const [imgBox, setImgBox] = useState<Box | null>(null)
  /** a selected object that is drawn out of the text, of any kind */
  const [float, setFloat] = useState<FormatState['float'] | null>(null)
  /** raised when floats are placed: the frame of a selected one goes there too */
  const [, setPlaced] = useState(0)
  const resizing = useRef(false)
  /** pt per screen px of the picture being resized */
  const resizeRatio = useRef<number | null>(null)

  useEffect(() => {
    editor.onRefused = (why) => setToast(why === 'untracked' ? strNow.current.docx.notTracked : strNow.current.docx.pictureHeld[why])
    editor.onImage = (x) => setImg((p) => (p?.pa === x?.pa && p?.o === x?.o && p?.w === x?.w && p?.h === x?.h && p?.target === x?.target && p?.alt === x?.alt && p?.held === x?.held && p?.rot === x?.rot ? p : x))
    editor.onFloat = (x) => setFloat((p) => (p?.pa === x?.pa && p?.o === x?.o ? p : x))
    editor.onMoveLost = () => setToast(str.docx.moveFirst)
    editor.onMoveWaits = (all) => setToast(all ? strNow.current.docx.reviewWaits : strNow.current.docx.moveWaits)
    editor.onNoteText = () => setNoteText((n) => n + 1)
    editor.onPainter = setPainter
    return () => {
      editor.onRefused = editor.onImage = editor.onFloat = editor.onPainter = undefined
    }
  }, [editor])

  // collaboration sessions edit through this editor once the document is fully loaded
  useEffect(() => {
    if (done && !done.error) open.register()
  }, [open, done])

  useEffect(() => {
    const watch: DocxWatch = {
      hold: holdPlace,
      read: bump,
      edited: () => {
        cmRef.current?.changed()
        bump()
      },
      meta: setMeta,
      done: setDone,
    }
    open.watch = watch
    // (told before this view was there to hear it)
    setMeta(open.meta)
    setDone(open.done)
    bump()
    open.start()
    return () => {
      if (open.watch === watch) open.watch = undefined
    }
  }, [open, bump, holdPlace])

  // (the body's: the Page Setup dialog and the document's properties speak of it)
  const page: PageSetup = meta?.page ?? DEFAULT_PAGE
  // every section's page setup: its text is measured, and its pages are cut, by it
  const sectionCache = useRef<SectionCache>(undefined)
  const secs = secsFor(st.blocks, meta, version, sectionCache)
  // sizes said as a share of the page are made of the page of their section, once all of it is read: again when the page
  // setup changes, or a block comes to stand in another section
  const fittedTo = useRef(new WeakMap<Block, PageSetup>())
  if (done && !done.error)
    fitBody(st.blocks, secs, fittedTo.current, (next, old) => {
      const h = st.heights.get(old)
      if (h !== undefined) st.heights.set(next, h)
      st.dirty.add(next)
    })
  // (the headers and footers, which are fitted to the page of the first section that shows each)
  const shownMeta = useMemo(() => meta && fitParts(meta, secs), [meta, secs])
  const areasRef = useRef<PageAreas>(undefined)
  const metaRef = useRef(meta)
  const cut = useRef<{ version: number; key: string; total: number; pages: PageSlice[]; wants: { b: Block; i: number; o: number; w: number }[]; round: { b: Block; i: number; sig: string }[] } | null>(null)
  metaRef.current = meta
  useEffect(() => {
    editor.widthAt = (bi) => {
      const now = viewSections(st.blocks, metaRef.current)
      const { width, widths } = now[sectionOf(now, bi)]
      return widths?.[columnAt(cut.current?.pages ?? [], bi)] ?? width
    }
    editor.heightAt = (bi) => {
      const now = viewSections(st.blocks, metaRef.current)
      const at = sectionOf(now, bi)
      const { mt, mb } = areasRef.current?.of(at, 'default', now[at].box) ?? now[at].box
      return Math.max(LEAST_TEXT * 0.75, now[at].box.h - mt - mb)
    }
  }, [editor, st])

  // ---- measurement (see below, once the pages shown are known) ----
  const [batch, setBatch] = useState(40)
  /** printing waits until the line starts of every paragraph a page cuts are read */
  const printWait = useRef<(() => void) | null>(null)
  /** the document a Markdown file opened as, for its saves: read again from the file once, not at each */
  const openedAs = useRef<{ file: string; blocks: Promise<Block[]> } | null>(null)
  /** how often in a row such rests were measured */
  const settling = useRef(0)
  /** the pages are laid out again before this render is painted: what depends on where things are waits for that */
  const relayout = useRef(false)
  const measureRef = useRef<HTMLDivElement>(null)
  const fontKey = `${meta?.font}|${meta?.sz}|${meta?.tab}|${meta?.addSpace}`
  const lastKey = useRef(fontKey)
  // Columns that are not equal: each block is measured in every width they have, and a paragraph that goes on in a
  // column of another width once more from where it does (which is known only once the pages are cut up to there)
  const sized = useRef(new WeakMap<Block, Map<string, Sized>>())
  if (lastKey.current !== fontKey) {
    lastKey.current = fontKey
    st.heights = new WeakMap()
    st.lines = new WeakMap()
    sized.current = new WeakMap()
    forgetWraps(st)
    st.dirty.clear()
    st.frontier = 0
  }
  const total = st.blocks.length
  // measured first: edited blocks
  // (`w`: in this width, one of columns that are not equal; `from`: a paragraph from that character on)
  // (`sig`: beside floats, with their strips)
  const queue: { b: Block; i: number; at: ViewSection; starts?: boolean; w?: number; from?: number; sig?: string }[] = []
  const queued = new Set<Block>()
  /** of each table block, the rows the pages cut as they are: where their lines start is read with them */
  const cutRows = useRef(new Map<number, Set<number>>()).current
  /** of each table block, the first row a shown page cuts before where its lines start is read */
  const unreadRow = new Map<number, number>()
  const enqueue = (b: Block, i: number, starts?: boolean) => {
    if (queued.has(b)) return
    queued.add(b)
    const at = secs[sectionOf(secs, i)]
    if (at.widths) for (const w of new Set(at.widths)) queue.push({ b, i, at, starts: true, w })
    else queue.push({ b, i, at, starts })
  }
  // Blocks measured in another width than their section now has (its end has arrived, or the page setup changed) are
  // measured again, the pages keeping their old setup until then. A few are treated as edited ones, more in slices
  const stale = useRef<{ secs: ViewSection[] | null; from: number; left: boolean }>({ secs: null, from: 0, left: false })
  const isStale = (i: number) => {
    const was = st.measuredIn.get(st.blocks[i])
    return !!was && !st.dirty.has(st.blocks[i]) && !sameWidths(was, secs[sectionOf(secs, i)])
  }
  if (stale.current.secs !== secs) {
    const found: number[] = []
    // (one section, the same width: nothing to look for)
    for (let i = 0; i < Math.min(st.frontier, total) && found.length <= 10; i++) if (isStale(i)) found.push(i)
    if (found.length <= 10) for (const i of found) st.dirty.add(st.blocks[i])
    stale.current = { secs, from: found[0] ?? 0, left: found.length > 10 }
  }
  /** the space around block `i` of the body */
  const spaceIn = (i: number): Space => ({ ...spaceAround(st.blocks[i], beside(st.blocks, i, -1), beside(st.blocks, i, 1), meta?.addSpace), flat: flatEnd(st.blocks, i, meta?.modern) })
  /** the paragraph beside block `i` is measured again when that one leaves it another space than it was measured with */
  const respaced = (i: number, d: 1 | -1) => {
    const b = beside(st.blocks, i, d)
    const was = b && st.spaced.get(b)
    if (!was || queued.has(b)) return
    const at = d < 0 ? st.blocks.lastIndexOf(b, i) : st.blocks.indexOf(b, i)
    const now = spaceIn(at)
    if (now.above !== was.above || now.below !== was.below || now.prior !== was.prior) enqueue(b, at, true)
    }
  // (a paragraph with borders, when one beside it has come into its box or left it: its lines above and below are others)
  for (let i = 0; i < Math.min(st.frontier, total); i++) {
    const was = st.framed.get(st.blocks[i])
    if (was && was !== joinsOf(st.blocks, i)) st.dirty.add(st.blocks[i])
    // (an empty paragraph, when it has come to end a section or to be one like others: it takes no line, or one again)
    const b = st.blocks[i]
    const space = b.t === 'p' && !b.runs.length ? st.spaced.get(b) : undefined
    if (space && space.flat !== flatEnd(st.blocks, i, meta?.modern)) st.dirty.add(b)
  }
  for (const b of st.dirty) {
    if (queue.length >= 50) break
    const i = st.blocks.indexOf(b)
    if (i < 0) st.dirty.delete(b)
    else {
      enqueue(b, i, true)
      respaced(i, -1)
      respaced(i, 1)
    }
  }
  const edited = queue.length
  // A few edited blocks (typing) are measured again before this render is painted, and the pages cut again then (see
  // the measure effect): until that, the pages stay as they were cut. Else they are cut again on every update.
  const soon = edited > 0 && edited <= 10
  // (the last block measured, when what follows it has just been read)
  if (st.frontier < total) respaced(st.frontier, -1)
  // (found here, before what asks whether any are left)
  if (stale.current.left) {
    const end = Math.min(st.frontier, total)
    let n = 0
    // (on from where the last slice was found; round once more for what an edit moved before that)
    for (let round = 0; !n && round < 2; round++) {
      for (let i = stale.current.from; i < end && n < batch; i++)
        if (isStale(i)) {
          if (!n++) stale.current.from = i
          enqueue(st.blocks[i], i, st.lines.get(st.blocks[i])?.at !== undefined)
        }
      if (!n) stale.current.from = 0
    }
    if (!n) stale.current.left = false
  }
  // ---- headers and footers taller than their margin: the text starts below the one and ends above the other. How high a
  // part is drawn is read once for each width it has (again when its fonts have come), before the pages are painted ----
  const fonts = useDocFonts()
  const hfRead = useRef(new WeakMap<Block[], Map<number, { h: number; by: string }>>()).current
  const [hfVersion, setHfVersion] = useState(0)
  const hfBy = `${fontKey}|${fonts.gen}`
  const hfWanted = useMemo(() => {
    const out: { part: Block[]; w: number; past: number }[] = []
    const seen = new Map<Block[], Set<number>>()
    for (const s of secs) {
      const own = sidesOf(s.page)
      const w = own.w - own.ml - own.mr
      for (const kind of ['default', ...(s.sx?.titlePg ? ['first'] : []), ...(meta?.evenOdd ? ['even'] : [])] as HFPageKind[]) {
        const { header, footer } = pageHF(shownMeta ?? undefined, { hfKind: kind, refs: s.hf })
        for (const part of [movesText(own) && header, movesText(own, true) && footer]) {
          if (!part || !part.length || seen.get(part)?.has(w) || hfRead.get(part)?.get(w)?.by === hfBy) continue
          seen.set(part, (seen.get(part) ?? new Set()).add(w))
          out.push({ part, w, past: own.mr })
          if (out.length >= 50) return out
        }
      }
    }
    return out
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [secs, meta, hfVersion, hfBy, hfRead])
  const areas = useMemo<PageAreas>(() => {
    const high = (part: Block[] | undefined, w: number) => (part && hfRead.get(part)?.get(w)?.h) || 0
    return {
      evenOdd: meta?.evenOdd,
      of: (sec, kind, box) => {
        const s = secs[Math.min(sec, secs.length - 1)]
        const { header, footer } = pageHF(shownMeta ?? undefined, { hfKind: kind, refs: s.hf })
        const own = sidesOf(s.page)
        const w = own.w - own.ml - own.mr
        return textArea(box, high(header, w), high(footer, w))
      },
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [secs, meta, hfVersion, hfRead])
  areasRef.current = areas
  // ---- footnotes and endnotes: read and measured where the text calls some (`page-notes.tsx`) ----
  const noteNumsRef = useRef<NoteNumbers>(undefined)
  const pageNotes = usePageNotes({ client, blocks: st.blocks, version, meta, secs, done: !!done, laidOut: !!done && st.frontier >= total, fonts, fontKey, numbers: noteNumsRef, textAt: noteText })
  setEndSizes(pageNotes, st.heights, st.lines, noteNumsRef.current)
  /** what the pages show: the body, then the blocks of the endnotes */
  const allBlocks = pageNotes.ends.length ? [...st.blocks, ...pageNotes.ends] : st.blocks
  const noteIds = useNoteIds()
  const cutKey = useMemo(() => `${meta?.final}|${meta?.modern}|${hfVersion}|${secs.map((s) => `${s.avail},${s.widths ?? s.cols},${+s.breaks}`).join(';')}`, [meta, secs, hfVersion]) + `|${pageNotes.version}|${pageNotes.ends.length}|${pageNotes.footnotes ? 1 : 0}`
  const c0 = cut.current
  let laid: PageSlice[]
  if (c0 && c0.key === cutKey && c0.total === total && (c0.version === version || soon)) laid = c0.pages
  else {
    const wants: { b: Block; i: number; o: number; w: number }[] = []
    // (a page is cut more than once over: a rest is asked for once)
    const asked = new Set<string>()
    const round = new Map<Block, { b: Block; i: number; sig: string }>()
    const wraps: PageWraps = {
      plain: (b) => st.plain.get(b),
      sized: (b, sig) => st.banded.get(b)?.get(sig),
      want: (b, i, sig) => void round.set(b, { b, i, sig }),
      beside: st.beside,
    }
    const uneven: Uneven | undefined = secs.some((s) => s.widths)
      ? {
          whole: (b, w) => sized.current.get(b)?.get(`${w}`),
          rest: (b, o, w) => sized.current.get(b)?.get(`${w}:${o}`),
          want: (b, i, o, w) => {
            const key = measureKey(i, w, o)
            if (asked.has(key)) return
            asked.add(key)
            wants.push({ b, i, o, w })
          },
        }
      : undefined
    laid = paginate(allBlocks, st.heights, pageNotes.ends.length ? allBlocks.length : Math.min(st.frontier, total), secs[0].avail, secs[0].cols, undefined, st.lines, secs, st.measuredIn, uneven, areas, pageNotes.footnotes, wraps, meta ?? undefined)
    cut.current = { version, key: cutKey, total, pages: laid, wants, round: [...round.values()] }
  }
  const wants = cut.current!.wants.filter((x) => st.blocks[x.i] === x.b && !queued.has(x.b) && !sized.current.get(x.b)?.has(`${x.w}:${x.o}`))
  for (const { b, i, o, w } of wants) queue.push({ b, i, at: secs[sectionOf(secs, i)], starts: true, w, from: o })
  const round = cut.current!.round.filter((x) => st.blocks[x.i] === x.b && !queued.has(x.b) && !st.banded.get(x.b)?.has(x.sig))
  for (const { b, i, sig } of round) queue.push({ b, i, at: secs[sectionOf(secs, i)], starts: true, sig })
  // while an input method composes, the pages stay as they are: a paragraph cut elsewhere would be rebuilt under it
  const frozen = useRef<{ pages: PageSlice[]; total: number } | null>(null)
  const composing = isEditing && editor.input.isComposing
  const pages = composing && frozen.current?.total === total ? frozen.current.pages : laid
  if (!composing) frozen.current = { pages, total }

  // ---- layout ----
  const numbered = numberPages(pages, secs, meta)
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const lineNos = useMemo(() => lineNumbers(pages, st.blocks, st.heights, st.lines, secs), [pages, st, secs, version])
  /** the section page `pi` shows, with the setup the page was cut with */
  const sectionAt = (pi: number): ViewSection => {
    const now = secs[numbered[pi].sec]
    const was = pages[pi].setup
    return !was || sameWidths(was, now) ? now : { ...now, box: was.box, evenBox: was.evenBox, avail: was.avail, width: was.width, widths: was.widths, cols: was.cols }
  }
  const boxes = numbered.map((_, i) => sectionAt(i).box)
  // the paragraphs the headers and footers show by their style (STYLEREF), by the page each begins on
  const shownStyles = useMemo(() => stylesShown(meta?.parts?.values() ?? []), [meta])
  // (a note asked for in a width that is not measured: measured, and the pages cut again)
  useEffect(() => pageNotes.unmeasured())
  // the numbers of footnotes and endnotes where sections or pages set them
  const noteNums = useMemo(() => notesOnPages(st.blocks, secs, meta?.notePr, pages, st.lines), [st.blocks, st.lines, secs, meta, pages, version])
  noteNumsRef.current = noteNums
  /** what the pages draw their notes from */
  const notesView: PageNotesView | undefined = pageNotes.footnotes && { state: pageNotes, numbers: noteNums, ids: noteIds }
  // (`pages` is another list when the document was laid out again; an edit that moves nothing changes `version`)
  const styled = useMemo(() => styledOnPages(st.blocks, shownStyles, pages, st.lines), [st.blocks, shownStyles, st.lines, pages, version])
  // the widest and the highest paper: what the box fits, and how far above the view a page may still reach into it
  const pageW = boxes.reduce((a, b) => Math.max(a, b.w * PX), 0)
  const pageH = boxes.reduce((a, b) => Math.max(a, b.h * PX), 0)
  // (hidden, the box has no width: the pages stay as they were)
  const fitted = useRef(1)
  const fit = size.w ? Math.max(0.2, Math.min(2, (size.w - PAD * 2) / pageW)) : fitted.current
  fitted.current = fit
  const z = zoom === 'fit' ? Math.min(fit, 1.25) : zoom
  const complete = !!done && st.frontier >= total && !stale.current.left && !wants.length && !round.length
  /** a page's height at zoom 1: its paper's, or what a row taller than it needs */
  const heightOf = (p: PageSlice, box: PageSetup) => Math.max(box.h * PX, ((p.area?.mt ?? box.mt) + (p.area?.mb ?? box.mb)) * PX + p.used + (p.notesH ?? 0))
  const pageHeights = pages.map((p, i) => heightOf(p, boxes[i]) * z)
  const tops: number[] = []
  let acc = PAD
  for (const h of pageHeights) {
    tops.push(acc)
    acc += h + GAP
  }
  const skeleton = complete ? 0 : 1
  const lastBox = boxes[boxes.length - 1]
  const totalH = acc + skeleton * (lastBox.h * PX * z + GAP) + PAD - GAP
  const spacerH = Math.min(totalH, MAX_SCROLL_PX)
  const maxLogicalY = Math.max(0, totalH - size.h)
  // Past the cap the box scrolls over less than the document is long. `scroll.map` says which place of the document
  // (a position in `tops`) a scroll position shows, and the pages are drawn `scrollOffset` higher in the box than they
  // are in the document. That only changes on a jump (the scrollbar) or when the box rests: a step of the reader, or of
  // the browser for the caret, scrolls the pages by itself, once and as far as it goes, like in a short document.
  scroll.map.fit(maxLogicalY, Math.max(0, spacerH - size.h), size.h, z)
  const capped = scroll.map.capped
  const scrollOffset = capped ? scroll.off : 0
  /** the place of the document at the top of the box, as drawn */
  const scrollY = Math.max(0, Math.min(maxLogicalY, scroll.y + scrollOffset))
  const scrollToY = scroll.to
  /** by `px` on screen, which are more or fewer of the box where the host shows the viewer scaled */
  const scrollByY = (px: number) => {
    const sc = scrollRef.current
    if (sc) scroll.by((px * sc.offsetHeight) / (sc.getBoundingClientRect().height || sc.offsetHeight))
  }
  const renderedScroll = useRef(scroll.y)
  useIsoLayoutEffect(() => { renderedScroll.current = scroll.y })
  // A native scroll changes the viewport before useScroll's frame-batched
  // update repositions the pages. Measure a target only after that commit.
  // A jump (Find, the outline, a comment) ends there, a few frames later, and Find and the outline then select their
  // target. What happens meanwhile comes first, and the rest of the jump is dropped: a newer jump (a page or a comment
  // too), a new query in Find, or a click, a key or the wheel in the document (`dropJump`). Else the match was
  // selected over the caret the reader had just clicked in, and the next key typed replaced the word. (Not the event
  // that began the jump, as a host's shortcut listening before the document: it is older than the jump.)
  const jump = useRef({ id: 0, at: 0 })
  const dropJump = (e?: { timeStamp: number }) => {
    returning.current = null
    if (!e || e.timeStamp >= jump.current.at) jump.current = { id: jump.current.id + 1, at: 0 }
  }
  const afterScroll = (run: () => void) => {
    const id = jump.current.id + 1
    jump.current = { id, at: performance.now() }
    let frames = 0
    const tick = () => {
      const sc = scrollRef.current
      if (!sc || id !== jump.current.id || ++frames > 120) return
      if (Math.abs(sc.scrollTop - renderedScroll.current) > 1) requestAnimationFrame(tick)
      else run()
    }
    requestAnimationFrame(tick)
  }
  // The selection a jump puts in place at its end is not put where the reader has gone since it began: the focus has
  // moved (into the text, set there by the host, or into a field of the Find bar or the toolbar), unless the element
  // that had it is gone (the Find bar closed). Nor in a paragraph whose text has changed since: the offsets are out of
  // date. `jumpFrom` is taken when the jump begins, `jumpLands` asked at its end, each with what the target's
  // offsets depend on (`stamp`).
  const focused = () => (pagesRef.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? null
  const jumpFrom = (stamp: string) => ({ active: focused(), stamp })
  const jumpLands = (from: ReturnType<typeof jumpFrom>, stamp: string) => {
    const now = focused()
    return isEditing && stamp === from.stamp && (now === from.active || (!!from.active && !from.active.isConnected && (!now || now === docOf(pagesRef.current).body)))
  }
  const stampOf = (b: Block | undefined, text = true) => (!b ? '' : b.t === 'p' ? `${b.pid}` + (text ? `\n${runsText(b.runs as RRun[])}` : '') : b.t === 'tbl' ? `t${b.tid}` : b.t)
  const totalW = Math.max(size.w, pageW * z + PAD * 2)
  const leftOf = (box: PageSetup) => Math.max(PAD, (totalW - box.w * PX * z) / 2)

  const first = tops.length ? lowerIndex(tops, scrollY - pageH * z) : 0
  const last = tops.length ? lowerIndex(tops, scrollY + size.h + 200) : -1
  // measured again for a font: the first block in view stays where it is on screen, until the measuring is done or the
  // reader scrolls. Found by the model (blocks stacked from the top margin, a block begun on the page before by the part
  // of it on this page): the text on screen is already in the new font while the pages are not. Put back by what is
  // drawn once it is: the model's heights are measured at zoom 1, and a page at another zoom rounds its lines a little
  // differently, which adds up over the blocks above
  const anchor = useRef<{ gen: number; bi: number; dy: number; y: number } | null>(null)
  /** the height block `bi` takes on page `pi`: one begun on the page before, from the cut (its space after kept) */
  const partH = (pi: number, bi: number) => {
    const b = st.blocks[bi]
    const h = st.heights.get(b) ?? 0
    const from = bi === pages[pi].start ? pages[pi].from : 0
    const brk = bi === pages[pi].start ? pages[pi].fromRow : undefined
    const l = from || brk ? st.lines.get(b) : undefined
    return (l ? h - l.ys[from] - (brk?.used ?? 0) : h) - (from ? 0 : (pages[pi].bare?.[bi] ?? 0))
  }
  const blockTop = (pi: number, bi: number) => {
    let y = tops[pi] + (pages[pi].area?.mt ?? boxes[pi].mt) * PX * z
    for (let i = pages[pi].start; i < bi; i++) y += partH(pi, i) * z
    return y
  }
  useIsoLayoutEffect(() => {
    const sc = scrollRef.current
    const root = pagesRef.current
    const a = anchor.current
    if (!sc || !root || !tops.length || returning.current) return
    if (again.current.next === 0 && a?.gen !== fonts.gen) {
      // (nothing measured again yet: these are the pages the reader sees)
      const y = scroll.now()
      const pi = lowerIndex(tops, y)
      let bi = pages[pi].start
      while (bi < pages[pi].end - 1 && blockTop(pi, bi + 1) <= y) bi++
      anchor.current = { gen: fonts.gen, bi, dy: blockTop(pi, bi) - y, y }
    } else if (a && Math.abs(scroll.now() - a.y) <= 1) {
      const pi = pages.findIndex((p) => a.bi >= p.start && a.bi < p.end)
      // the first part of the block as drawn; not there while where its lines start is read, or when its page is out of view
      const el = root.querySelector<HTMLElement>(`[data-pa="${a.bi}"]:not([data-from])`)
      if (el) scrollByY(el.getBoundingClientRect().top - sc.getBoundingClientRect().top - a.dy)
      else if (pi >= 0) scrollToY(blockTop(pi, a.bi) - a.dy)
      a.y = scroll.now()
      // (released once the block is placed by what is drawn)
      if (again.current.next < 0 && el) anchor.current = null
    } else anchor.current = null
  })
  useIsoLayoutEffect(() => {
    const sc = scrollRef.current
    const h = held.current
    if (!h) return
    const bi = st.blocks.indexOf(h.b)
    // (not after the reader has scrolled on)
    if (!sc || !pagesRef.current || !tops.length || bi < 0 || (h.y !== undefined && Math.abs(scroll.now() - h.y) > 1)) {
      held.current = null
      return
    }
    const el = pagesRef.current.querySelector<HTMLElement>(`[data-pa="${bi}${h.sub}"]:not([data-from])`)
    if (el) {
      scrollByY(el.getBoundingClientRect().top - sc.getBoundingClientRect().top - h.dy)
      held.current = null
      return
    }
    // its page is not drawn yet: there by what was measured, and by what is drawn after the next render
    const pi = pages.findIndex((p) => bi >= p.start && bi < p.end)
    if (pi < 0) return
    scrollToY(blockTop(pi, bi) - h.dy)
    h.y = scroll.now()
  })
  // Another zoom (the control, *Fit* in a box of another width) keeps what is being read where it is on screen: looked
  // up while the pages are still drawn at the zoom before (`zoomPlace`, below), and put back here, before anything is
  // painted. It stays the place meant until the reader scrolls or goes elsewhere: zoomed in and out, the view is where it was
  const zoomed = useRef<{ z: number; place?: ZoomPlace }>({ z }).current
  useIsoLayoutEffect(() => {
    const p = zoomed.place
    const sc = scrollRef.current
    const root = pagesRef.current
    if (!p || p.tries < 0 || !sc || !root || !tops.length) return
    // (scrolled by the reader while its page was on its way)
    if (scrolledFrom(p, sc, scroll.now())) return void (zoomed.place = undefined)
    held.current = null
    const by = movedBy(root, sc, st.blocks, p)
    if (by) {
      scrollToY(scroll.now() + by.y, true)
      sc.scrollLeft += by.x
    } else {
      // its page is not drawn yet: there by where it was on it, and by what is drawn after the next render
      const pi = Math.min(p.page, tops.length) - 1
      scrollToY(tops[pi] + p.down * pageHeights[pi] + p.over - p.dy, true)
    }
    p.y = scroll.now()
    p.x = sc.scrollLeft
    // (once more where the pages drawn changed with the scroll; to the end where a font that came has them measured again)
    const measuring = again.current.next >= 0
    p.tries = !measuring && (by ? Math.abs(by.y) < 1 || p.tries > 3 : p.tries > TRIES) ? -1 : p.tries + 1
  })
  // ---- the same document built again from its source (the Code pane): what the view before this one leaves ----
  /** the block at the top of the view and where it stands; nothing at the start of the document */
  const placeNow = (): Place | undefined => {
    const sc = scrollRef.current
    if (!sc || (scroll.now() < 1 && sc.scrollLeft < 1)) return
    const top = sc.getBoundingClientRect().top
    for (const el of pagesRef.current?.querySelectorAll<HTMLElement>('[data-pa]') ?? []) {
      const r = el.getBoundingClientRect()
      if (r.bottom <= top + 1 || el.closest('.de-head-copy')) continue
      const pa = el.dataset.pa!
      const bi = parseInt(pa, 10)
      return { sigs: st.blocks.map(readsAs), bi, sub: pa.slice(String(bi).length), line: lineOf(bi, el), dy: r.top - top, left: sc.scrollLeft }
    }
  }
  /** how far into block `bi` the part of it drawn as `el` starts (px at zoom 1) */
  const lineOf = (bi: number, el: HTMLElement) => {
    const l = el.dataset.from ? st.lines.get(st.blocks[bi]) : undefined
    return l?.ys[l.at?.indexOf(Number(el.dataset.from)) ?? -1] ?? 0
  }
  /** what is shown beside the text, for the view that comes after this one */
  const shown = useRef({ zoom, outline, find })
  shown.current = { zoom, outline, find }
  /** the caret of the Find field that had the keyboard, until the field is there */
  const typing = useRef<[number, number]>(undefined)
  const leave = useRef<() => void>(undefined)
  leave.current = () => {
    const sc = scrollRef.current
    const view = sc?.parentElement
    if (!sc || !view) return
    const active = (sc.getRootNode() as Document | ShadowRoot).activeElement
    const field = active?.tagName === 'INPUT' && view.contains(active) && active.closest('.de-find') ? (active as HTMLInputElement) : null
    const { zoom, outline, find } = shown.current
    viewer.kept.current = {
      focused: !!active && view.contains(active),
      typing: typing.current ?? (field ? [field.selectionStart ?? 0, field.selectionEnd ?? 0] : undefined),
      docx: { zoom, outline, find: { open: find.open, q: find.q, idx: find.idx }, place: returning.current?.place ?? placeNow() },
    }
  }
  // (taken and left in layout effects: the view before has left by then, and this one's pages are still there)
  useIsoLayoutEffect(() => {
    const was = viewer.rebuilt ? viewer.kept.current : undefined
    if (was?.docx) {
      const { place, ...beside } = was.docx
      shown.current = { ...beside, find: { ...beside.find, tick: 0 } }
      setZoom(shown.current.zoom)
      setOutline(shown.current.outline)
      setFind(shown.current.find)
      if (place) returning.current = { place, y: 0, tries: 0 }
    }
    if (was?.focused) {
      typing.current = was.typing
      scrollRef.current?.focus({ preventScroll: true })
    }
    return () => leave.current!()
  }, []) // eslint-disable-line react-hooks/exhaustive-deps
  useIsoLayoutEffect(() => {
    const at = typing.current
    const field = at && scrollRef.current?.parentElement?.querySelector<HTMLInputElement>('.de-find input')
    if (!field) return
    typing.current = undefined
    field.focus({ preventScroll: true })
    field.setSelectionRange(...at)
  })
  // to the place left, as soon as its block is drawn, and again as what is above it arrives
  useIsoLayoutEffect(() => {
    const r = returning.current
    const sc = scrollRef.current
    const root = pagesRef.current
    if (!r || !sc || !root || !tops.length) return
    // (the reader has scrolled meanwhile)
    if (Math.abs(scroll.now() - r.y) > 1) return void (returning.current = null)
    if (done && r.to === undefined) r.to = sameBlock(r.place.sigs, r.place.bi, st.blocks.map(readsAs))
    const { sub, line, dy, left } = r.place
    const bi = r.to ?? r.place.bi
    const lines = st.blocks[bi] && st.lines.get(st.blocks[bi])
    let k = 0
    while (lines && k < lines.ys.length - 2 && lines.ys[k + 1] <= line + 0.5) k++
    const pi = st.blocks[bi] ? pageOfPos(`${bi}${sub}`, lines?.at?.[k] ?? 0) : -1
    if (pi < 0) {
      if (complete) returning.current = null
      return
    }
    const drawn = (pa: string) => [...root.querySelectorAll<HTMLElement>(pa)].filter((el) => !el.closest('.de-head-copy'))
    let parts = drawn(`[data-pa="${bi}${sub}"]`)
    // (the cell is gone: the table it was in)
    if (!parts.length && sub) parts = drawn(`[data-pa^="${bi}."]`).slice(0, 1)
    const el = parts.filter((p) => lineOf(bi, p) <= line + 0.5).pop()
    // (not drawn yet: there by what was measured, and by what is drawn after the next render)
    if (el) scrollByY(el.getBoundingClientRect().top - sc.getBoundingClientRect().top - dy + (line - lineOf(bi, el)) * z)
    else scrollToY(blockTop(pi, bi) - dy)
    sc.scrollLeft = left
    r.y = scroll.now()
    // (with every page laid out there is nothing more to come)
    if (complete && (el || ++r.tries > 2)) returning.current = null
  })
  const pageCount = complete ? pages.length : 0
  // Both ends of the selection stay mounted, so the DOM selection survives scrolling. A removed page moves its end of
  // the range to the pages container, and a page mounted again there lands after that point: outside a range that ends on it.
  const pinned = new Set<number>(domSel)
  const lastSel = isEditing ? editor.input.lastSel : null
  const caretBi = lastSel ? Number(lastSel.f.pa.split('.')[0]) : -1
  /** the page showing a place: of a block split across pages, the one holding that line / row */
  const pageOfPos = (pa: string, o = 0) => {
    const [bi, ri] = pa.split('.').map(Number)
    const [a, b] = pagesOf(pages, bi)
    if (a === b) return a
    if (ri === undefined) return pageAt(pages, bi, o, st.lines.get(st.blocks[bi]))
    const [, , ci, cp] = pa.split('.').map(Number)
    return cellPage(pages, bi, ri, ci, cp, o, st.blocks[bi], st.lines.get(st.blocks[bi]))
  }
  // (an offset where a page cuts a paragraph is shown at the end of one page and the start of the next)
  for (const p of lastSel ? [lastSel.a, lastSel.f] : []) pinned.add(pageOfPos(p.pa, p.o)).add(pageOfPos(p.pa, Math.max(0, p.o - 1)))
  /** where `cut` pages break each block holding the selection: the caret is put back when that changes */
  const cutsOf = (cut: typeof pages) =>
    new Map(
      (lastSel ? [lastSel.a.pa, lastSel.f.pa] : []).map((pa) => {
        const bi = Number(pa.split('.')[0])
        const [a, b] = pagesOf(cut, bi)
        const at = st.lines.get(st.blocks[bi])?.at
        let sig = ''
        for (let pi = a; pi >= 0 && pi < b; pi++) sig += `:${cut[pi].to === undefined ? '' : at?.[cut[pi].to!]}${cut[pi].toRow ? JSON.stringify(cut[pi].toRow!.cur) : ''}`
        return [bi, sig]
      }),
    )
  const selCuts = cutsOf(pages)
  const lastCuts = useRef({ pages, cuts: selCuts })

  // then the paragraphs a page shown ends in (where their lines start is read), then the not-yet-measured tail
  // (time-sliced)
  /** the paragraphs page `pi` cuts whose line starts are not read yet */
  const unread = (pi: number, out: Map<Block, number>) => {
    for (const c of pages[pi] ? columnsOf(pages[pi]) : []) {
      for (const bi of c.end - 1 > c.start ? [c.start, c.end - 1] : [c.start]) {
        const b = st.blocks[bi]
        const { from, to, fromRow, toRow } = pieceOf(c, bi)
        if (b?.t === 'tbl') {
          const rows = st.lines.get(b)?.rows
          for (const [brk, ri] of [[fromRow, from], [toRow, (to ?? 0) - 1]] as const) {
            const unread = brk?.cur.some((x, ci) => x.l > 0 && rows?.[ri]?.cells[ci]?.blocks[x.b]?.text && !rows[ri]!.cells[ci].blocks[x.b].at)
            if (unread) {
              out.set(b, bi)
              unreadRow.set(bi, Math.min(ri, unreadRow.get(bi) ?? ri))
            }
          }
          continue
        }
        if (b?.t !== 'p') continue
        const at = st.lines.get(b)?.at
        if ((from && at?.[from] === undefined) || (to !== undefined && at?.[to] === undefined)) out.set(b, bi)
      }
    }
  }
  cutRows.clear()
  for (const p of pages)
    for (const c of p.fromRow || p.toRow || p.cols ? columnsOf(p) : []) {
      const add = (bi: number, ri: number) => (cutRows.get(bi) ?? cutRows.set(bi, new Set()).get(bi)!).add(ri)
      if (c.fromRow) add(c.start, c.from)
      if (c.toRow) add(c.end - 1, c.to! - 1)
    }
  const shownUnread = new Map<Block, number>()
  for (let pi = first; pi <= last; pi++) unread(pi, shownUnread)
  for (const pi of pinned) unread(pi, shownUnread)
  for (const [b, i] of shownUnread) enqueue(b, i, true)
  // printing: every page
  const allUnread = new Map<Block, number>()
  if (printWait.current) for (let pi = 0; pi < pages.length && allUnread.size < 200; pi++) unread(pi, allUnread)
  for (const [b, i] of allUnread) enqueue(b, i, true)
  const tailEnd = Math.min(total, st.frontier + batch)
  for (let i = st.frontier; i < tailEnd; i++) enqueue(st.blocks[i], i)
  // ---- fonts: blocks are measured once the host's fonts they are set in are ready (loaded, failed or timed out). A
  // font that arrives later (one that timed out, the page's own web font) has the measured blocks measured again in
  // slices, their old heights and lines kept meanwhile: the pages stay, and so do the caret and the page in view ----
  const again = useRef({ gen: fonts.gen, next: -1 })
  if (again.current.gen !== fonts.gen) again.current = { gen: fonts.gen, next: st.frontier > 0 ? 0 : -1 }
  const againFrom = again.current.next
  const againTo = st.frontier
  const againEnd = againFrom < 0 ? -1 : Math.min(againTo, againFrom + batch)
  // (a paragraph a page cuts has where its lines start read again with it, so the cut does not wait for a second pass)
  for (let i = Math.max(0, againFrom); i < againEnd; i++) if (!st.dirty.has(st.blocks[i])) enqueue(st.blocks[i], i, st.lines.get(st.blocks[i])?.at !== undefined)
  const fontsReady = !queue.length || !meta || fonts.ready(docxFonts(queue.map((q) => q.b), docxPageFonts(meta)))
  // An edited table is measured in the rows the edit changed: it is one block, and a long one (a price list) cost a
  // whole measure for a letter typed in a cell, or for one typed beside it
  // (a table of which only the lines of a cut row are to be read: that row is measured, as an edited one is)
  const parts = queue.map(({ b, i, at, w }) => {
    const read = b.t === 'tbl' && !st.dirty.has(b) ? unreadRow.get(i) : undefined
    const l = b.t === 'tbl' && w === undefined && (st.dirty.has(b) || read !== undefined) ? st.lines.get(b) : undefined
    const was = l && tables.get(l)
    // (the first cell has another space above it where what is before the table has changed)
    if (!was || was.width !== at.width || was.fonts !== fonts.gen || was.prior !== spaceIn(i).prior) return undefined
    const now = b as Table
    const rows = changedRows(was.table, read === undefined ? now : { ...now, rows: now.rows.map((r, k) => (k === read ? { ...r } : r)) })
    return rows && { rows, lines: l!, height: was.height }
  })
  const renderStart = performance.now()
  // (a font that arrives has its own line height: what is drawn is drawn again, with a context of its own)
  const measureCtx = useMemo<RenderCtx>(() => ({ client, page: -1, pages: 0, measuring: true, stale: () => void (staleBoxes.current = true), editable: false, addSpace: meta?.addSpace, sz: meta?.sz, font: meta?.font, float: 'body' }), [client, meta?.addSpace, meta?.sz, meta?.font, fonts.gen])

  // (a text box in a cell was of another height than its cell was laid out by: laid out again, before it is read)
  const staleBoxes = useRef(false)
  const [, measureAgain] = useForceUpdate()
  const inLineMeasureCtx = useMemo<RenderCtx>(() => ({ ...measureCtx, inLine: true }), [measureCtx])
  const noteMeasureCtx = useMemo<RenderCtx>(() => ({ ...measureCtx, edge: true, noteBack: '', float: undefined }), [measureCtx])
  const hfRef = useRef<HTMLDivElement>(null)
  const hfReady = hfWanted.length > 0 && !!meta && fonts.ready(docxPageFonts(meta))
  useIsoLayoutEffect(() => {
    const el = hfRef.current
    if (!el || !hfReady) return
    layoutTabs(el)
    let moved = false
    let any = false
    hfWanted.forEach(({ part, w }, i) => {
      const r = el.children[i].getBoundingClientRect()
      // (hidden: nothing can be read; shown scaled by the host: brought back to the px of the page)
      if (!r.width) return
      const h = (r.height * w) / r.width
      const was = hfRead.get(part)
      moved ||= was?.get(w)?.h !== h
      any = true
      hfRead.set(part, (was ?? new Map()).set(w, { h, by: hfBy }))
    })
    if (!any) return
    if (moved) {
      holdPlace()
      relayout.current = true
    }
    setHfVersion((n) => n + 1)
  })

  // the tabs of the pages drawn go to their tab stops: after every render (typing before a tab moves it), and before
  // the caret is put back
  useIsoLayoutEffect(() => {
    layoutTabs(pagesRef.current)
  })

  useIsoLayoutEffect(() => {
    const el = measureRef.current
    if (!el || !queue.length || !meta || !fontsReady) return
    if (staleBoxes.current) {
      staleBoxes.current = false
      relayout.current = true
      return void measureAgain()
    }
    // The host may show the viewer scaled: what is read on screen is brought back to the px of the page. Hidden, nothing
    // can be read: the blocks wait. A box that has a size again is told of (`useSize`), one scaled up from nothing (a
    // dialog that opens) is looked at until it is there
    const probe = el.lastElementChild
    // (a CSS `zoom` of the host lays out with other roundings, and makes no line of a table thinner than a pixel: taken back)
    const zoomed = (scrollRef.current as { currentCSSZoom?: number } | null)?.currentCSSZoom ?? 1
    if (zoomed !== 1 || el.style.zoom) el.style.zoom = String(1 / zoomed)
    const k = scaleIn(probe)
    if (!k) {
      if (!scrollRef.current?.clientWidth) return
      let raf = requestAnimationFrame(function look() {
        if (scaleIn(probe)) bump()
        else raf = requestAnimationFrame(look)
      })
      return () => cancelAnimationFrame(raf)
    }
    // (tab stops change where the lines break: laid out before the lines are read)
    layoutTabs(el)
    const spaces = queue.map((q) => spaceIn(q.i))
    // (each block's by its key, never by its place: one read for another would be a wrong height)
    const drawn = new Map(([...el.children] as HTMLElement[]).map((c) => [c.dataset.measure, c]))
    const res = queue.map((q, n) => {
      const c = drawn.get(measureKey(q.i, q.w, q.from, q.sig))?.firstElementChild as HTMLElement | undefined
      let l: Lines | undefined
      const part = parts[n]
      if (part) {
        const [a, b] = part.rows
        if (a === b) return { h: part.height, l: part.lines }
        const rows = c && tableLines(c, q.b as Table, Math.max(0, a - 1), Math.min((q.b as Table).rows.length, b + 1), k, cutRows.get(q.i))
        if (rows) return joinRows(part.lines, part.height, { lines: { ...rows, notes: tableNotes(c!, rows, k) }, height: unscaled(c!.getBoundingClientRect().height, k) }, a, b)
      }
      if (c && q.b.t === 'tbl') l = tableLines(c, q.b, 0, q.b.rows.length, k, cutRows.get(q.i))
      else if (c && q.b.t === 'p' && !c.classList.contains('de-gone')) {
        l = paraLines(c, k)
        const clears = clearsIn(q.b).length ? clearLines(c, q.b, l.ys, k) : undefined
        // (one line starts where the paragraph does)
        if (q.w !== undefined && l.ys.length === 2) l.at = [q.from ?? 0]
        else if (q.starts && l.ys.length > 2) {
          const at = lineStarts(c, l.ys, q.from, k)
          // lines that cannot be told apart: the paragraph is not cut
          l = at ? { ys: l.ys, at } : { ys: [l.ys[0], l.ys[l.ys.length - 1]] }
        }
        if (clears) l = { ...l, clears }
      }
      // (how high the text boxes that text goes round have grown)
      if (l && c && q.b.t === 'p' && floatsOf(q.b).length) {
        const grown = Object.fromEntries(Array.from(c.querySelectorAll<HTMLElement>('[data-grown]'), (x) => [x.dataset.grown, unscaled(x.getBoundingClientRect().height, k)]))
        l = { ...l, grown }
      }
      if (l && c && q.b.t === 'p' && capOf(q.b)) l = { ...l, cap: unscaled(c.getBoundingClientRect().width, k) }
      // (where the marks of footnotes are, for the notes to go with their lines)
      if (l && c && q.b.t === 'tbl') l = { ...l, notes: tableNotes(c, l, k) }
      else if (l && c) l = { ...l, notes: paraNotes(c, l.ys, k) }
      return { h: c ? unscaled(c.getBoundingClientRect().height, k) : 0, l }
    })
    const dt = performance.now() - renderStart
    const save = () => {
      // (the pages are about to be cut again with other paper for some of them)
      if (stale.current.left) holdPlace()
      const begun = new Set<Block>()
      queue.forEach((q, k) => {
        if (q.sig !== undefined) {
          // (a few of each block: typing above it moves it past floats, one set of strips after the other; and one more
          // for each line put below floats by a break)
          const known = st.banded.get(q.b) ?? new Map<string, Sized>()
          if (known.size >= 8 + (q.b.t === 'p' ? 2 * clearsIn(q.b).length : 0)) known.delete(known.keys().next().value!)
          st.banded.set(q.b, known.set(q.sig, res[k]))
          return
        }
        if (q.w === undefined) {
          st.plain.set(q.b, res[k])
          st.banded.delete(q.b)
        }
        if (q.w !== undefined) {
          // (measured again: what is known of the rests was of the block as it was)
          if (q.from === undefined && !begun.has(q.b)) sized.current.set(q.b, new Map())
          sized.current.get(q.b)?.set(q.from === undefined ? `${q.w}` : `${q.w}:${q.from}`, res[k])
          if (q.from !== undefined || begun.has(q.b)) return
          begun.add(q.b)
        }
        st.heights.set(q.b, res[k].h)
        st.measuredIn.set(q.b, q.at)
        st.spaced.set(q.b, spaces[k])
        const frame = joinsOf(st.blocks, q.i)
        if (frame) st.framed.set(q.b, frame)
        else st.framed.delete(q.b)
        if (res[k].l) st.lines.set(q.b, res[k].l!)
        else st.lines.delete(q.b)
        if (res[k].l && q.b.t === 'tbl' && q.w === undefined) tables.set(res[k].l!, { table: q.b, width: q.at.width, fonts: fonts.gen, height: res[k].h, prior: spaces[k].prior })
        st.dirty.delete(q.b)
      })
      if (tailEnd > st.frontier) st.frontier = tailEnd
      if (againEnd >= 0) again.current.next = againEnd >= againTo ? -1 : againEnd
      setBatch((b) => (dt < 10 ? Math.min(b * 2, 1500) : dt > 30 ? Math.max(10, b >> 1) : b))
      bump()
    }
    // a page shown waits for these, and a few edited blocks (typing) are laid out again before anything is painted: no
    // page shows them where they were (the caret is put back once, after that)
    // (a paragraph cut between columns of different widths too, but not for as long as a document has many of them)
    const waiting = wants.length + round.length
    settling.current = waiting ? settling.current + 1 : 0
    if (shownUnread.size || soon || (waiting && settling.current < 20)) {
      relayout.current = true
      return void save()
    }
    const id = setTimeout(save, 0)
    return () => clearTimeout(id)
  })
  useEffect(() => {
    if (!printWait.current || allUnread.size || wants.length || round.length) return
    const done = printWait.current
    printWait.current = null
    done()
  })

  editor.defaultFont = meta?.font
  editor.defaultSz = meta?.sz
  // the page in view: the one a third down the view. Over the last of the way (a view's height less that third, or all
  // the way there is) the place looked at goes on down to the foot of the view, which is on the last page at the end:
  // each page before it has its turn, a short one too. (A pixel of the way may be missing: scroll positions are rounded.)
  const third = scrollY + size.h / 3
  const below = (size.h * 2) / 3
  const way = Math.min(maxLogicalY - 1, below)
  const seen = way > 0 ? third + below * Math.max(0, 1 - Math.max(0, maxLogicalY - 1 - scrollY) / way) : third
  // a page a host went to is the current one where that left the view, though the end of the document kept it from the
  // top (its button for the page before would go nowhere). It is until the view moves, its size or the pages change
  const [wentTo, setWentTo] = useState<{ n: number; top: number; y: number; h: number; z: number } | null>(null)
  const went = wentTo && tops[wentTo.n - 1] === wentTo.top && wentTo.h === size.h && wentTo.z === z && Math.abs(scrollY - wentTo.y) <= 1
  const wentThere = useRef(wentTo)
  useIsoLayoutEffect(() => {
    // (the pages drawn follow the scroll position a frame late: not there yet is not gone away)
    if (went) wentThere.current = wentTo
    else if (wentTo && (wentThere.current === wentTo || Math.abs(scroll.now() - wentTo.y) > 1 || tops[wentTo.n - 1] !== wentTo.top || wentTo.h !== size.h || wentTo.z !== z)) setWentTo(null)
  })
  const cur = !tops.length ? 0 : went ? wentTo.n : lowerIndex(tops, seen) + 1
  // word count: as soon as the document is loaded, then when the typing pauses, but every few seconds at the latest
  const [words, setWords] = useState<number>()
  const counting = useRef({ known: new WeakMap<Block, Count>(), due: 0, asked: '' }).current
  // (the notes are read once, when the text has any, and again when it calls one that was not there)
  const [notesRead, setNotesRead] = useState(0)
  const counted = words !== undefined
  useEffect(() => {
    if (!done) return
    const count = () => {
      counting.due = 0
      const c = tally(st.blocks, counting.known)
      const missing = uncounted(c, readNotes()).join()
      if (missing && missing !== counting.asked) {
        const again = !!readNotes()
        counting.asked = missing
        void askNotes.current(again)?.then(() => setNotesRead((n) => n + 1))
      }
      // (the first number said has the notes in it)
      if (!counted && missing && notesRef.current?.waits) return
      setWords(withNotes(c, readNotes(), counting.known))
    }
    if (!counted) return count()
    const now = performance.now()
    counting.due ||= now + 3000
    const id = setTimeout(count, Math.max(0, Math.min(600, counting.due - now)))
    return () => clearTimeout(id)
  }, [version, done, st, counted, counting, notesRead])
  // the words of what is selected, beside those of the document
  const [picked, setPicked] = useState<number>()
  useEffect(() => {
    if (!counted) return
    let id = 0
    const read = () => {
      id = 0
      const root = pagesRef.current
      const s = root && !isEditing ? selPoints(root) : null
      const ends = root && s?.anchorNode && s.focusNode && [posFromDom(root, s.anchorNode, s.anchorOffset), posFromDom(root, s.focusNode, s.focusOffset)]
      const sel = isEditing ? editor.input.sel() : ends && ends[0] && ends[1] ? { a: ends[0], f: ends[1] } : null
      const c = sel && editor.count(sel, counting.known)
      setPicked((c && withNotes(c, readNotes(), counting.known)) || undefined)
    }
    const later = () => void (id ||= window.setTimeout(read, 150))
    later()
    const doc = docOf(pagesRef.current)
    doc.addEventListener('selectionchange', later)
    const off = editor.subscribeState(later)
    return () => {
      clearTimeout(id)
      doc.removeEventListener('selectionchange', later)
      off()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [counted, words, isEditing, editor, counting])
  const status = done?.error
    ? str.common.error(done.error)
    : complete && words !== undefined
      ? str.docx.status(cur, pages.length, words, str.locale, picked)
      : str.docx.statusLoading(cur, pages.length, str.locale)

  // A selection within one cell of a row cut by a page end goes, in the DOM, through the other cells of that row (the
  // parts of the row stand one after the other): they are not part of it, and are not shown as selected
  const unmarked = (root: HTMLElement, s: ReturnType<typeof selPoints>) => {
    const cellOf = (n: Node | null | undefined) => (n && root.contains(n) ? (isElement(n) ? n : n.parentElement)?.closest<HTMLTableCellElement>('tr[data-tr] > td[data-ci]') : null)
    const a = cellOf(s?.anchorNode)
    const b = cellOf(s?.focusNode)
    const row = (td: HTMLTableCellElement) => (td.parentElement as HTMLElement).dataset.tr!
    const across = !!a && !!b && a !== b && row(a) === row(b) && a.dataset.ci === b.dataset.ci
    const out = across ? [...root.querySelectorAll(`tr[data-tr="${row(a)}"] > td`)].filter((td) => (td as HTMLElement).dataset.ci !== a.dataset.ci) : []
    for (const td of root.querySelectorAll('td.de-unmarked')) if (!out.includes(td)) td.classList.remove('de-unmarked')
    for (const td of out) td.classList.add('de-unmarked')
  }

  // the pages holding the ends of a ranged DOM selection (viewing has no model selection to tell them)
  useEffect(() => {
    const pageOf = (root: HTMLElement, n: Node | null) => {
      const el = n && root.contains(n) ? (isElement(n) ? n : n.parentElement)?.closest<HTMLElement>('.de-page') : null
      return el ? Number(el.dataset.page) - 1 : -1
    }
    const onSel = () => {
      const root = pagesRef.current
      const s = root && selPoints(root)
      if (root) unmarked(root, s)
      const ranged = !!s && (s.anchorNode !== s.focusNode || s.anchorOffset !== s.focusOffset)
      const next = root && ranged ? [pageOf(root, s.anchorNode), pageOf(root, s.focusNode)].filter((i) => i >= 0) : []
      setDomSel((cur) => (next.length === cur.length && next.every((x, i) => x === cur[i]) ? cur : next))
    }
    const doc = docOf(pagesRef.current)
    doc.addEventListener('selectionchange', onSel)
    return () => doc.removeEventListener('selectionchange', onSel)
  }, [])

  // ---- editing wiring ----
  useEffect(() => {
    const el = pagesRef.current
    if (!isEditing || !el) { editor.input.clearSelection(); return }
    editor.input.attach(el)
    return () => editor.input.detach()
  }, [isEditing, editor])

  // Host callback updates must not detach the input and cancel a queued selection update.
  const setDirty = viewer.setDirty
  useEffect(() => {
    // (comments are made where they are all that is allowed, too)
    if (isEditing || takesComments) editor.onDirty = () => setDirty(true)
  }, [editor, isEditing, takesComments, setDirty])

  // Ctrl/⌘+A: every paragraph when editing, the rendered pages' text when viewing (not the viewer around them)
  useSelectAll(() => {
    if (isEditing) editor.selectAll()
    else if (pagesRef.current) {
      for (const x of pagesRef.current.querySelectorAll('[data-pick]')) x.removeAttribute('data-pick')
      getSel(pagesRef.current)?.selectAllChildren(pagesRef.current)
    }
  })

  useFind(() => openFind())
  const closeFind = () => {
    setFind((f) => ({ ...f, open: false, idx: 0 }))
    // the keyboard goes back to where it was in the document (a caret on a page not shown stays there, without a scroll)
    if (!isEditing) scrollRef.current?.focus({ preventScroll: true })
    else if (!editor.input.restore(editor.input.caret)) pagesRef.current?.focus({ preventScroll: true })
  }

  // keyboard first: shortcuts and typing work without a click (a focused host page control keeps the focus)
  const rendered = pages.some((p) => p.end > p.start)
  // A view of the document built again from its source (the Code pane) claims nothing as it appears: the keyboard
  // stays where it is, and comes to this view only from the one it replaces. From when edit mode is turned on or off
  // it is as any other.
  const quiet = useRef(viewer.rebuilt ? viewer.editable : null)
  useEffect(() => {
    if (quiet.current === viewer.editable) return
    quiet.current = null
    if (!isEditing) {
      claimFocus(scrollRef.current)
      return
    }
    // typing needs a caret: at the start of the document once its first page has content
    if (!rendered || !claimFocus(pagesRef.current) || editor.input.readSel()) return
    const at = editor.textStart()
    if (at && !editor.input.restore({ a: at, f: at })) editor.pendingSel = { a: at, f: at }
  }, [isEditing, rendered]) // eslint-disable-line react-hooks/exhaustive-deps

  /** a command given with one of Word's keys */
  const onCommand = (c: TextCommand) => {
    switch (c) {
      case 'replace': return openFind(true)
      case 'left': case 'center': case 'right': case 'justify': {
        // (pressed again it is taken off, as in Word)
        const align = editor.state()?.align === c ? 'left' : c
        return editor.setPara({ align }, { align })
      }
      case 'single': case 'double': case 'oneAndHalf': {
        const line = c === 'single' ? 1 : c === 'double' ? 2 : 1.5
        return editor.setPara({ line }, { line, lineRule: 'auto' })
      }
      case 'indent': return editor.indent(1)
      case 'outdent': return editor.indent(-1)
      case 'normal': return void editor.applyCanon('normal')
      case 'bullets': return editor.toggleList('bullet')
      // (Word's Font dialog: here the list of fonts, where the toolbar shows it)
      case 'font': {
        const bar = pagesRef.current?.closest('.de-root')?.querySelectorAll<HTMLElement>('.de-ebar button')
        return [...(bar ?? [])].find((b) => b.title === str.edit.font)?.click()
      }
      case 'larger': return editor.growFont(1)
      case 'smaller': return editor.growFont(-1)
      case 'sub': case 'sup': return editor.toggleScript(c)
      case 'clear': return editor.clearFormat()
      case 'case': return editor.changeCase()
      case 'copyFormat': return editor.copyKeyFormat()
      case 'pasteFormat': return editor.pasteKeyFormat()
      case 'nbsp': return editor.insertText('\u00a0')
      case 'nbHyphen': return editor.insertText('\u2011')
    }
  }

  useEffect(() => {
    editor.shortcut = (e: KeyboardEvent) => {
      const command = textCommand(e)
      if (command) {
        onCommand(command)
        return true
      }
      const mod = cmd(e)
      const k = keyOf(e)
      if (mod && k === 's') {
        void viewer.save()
        return true
      }
      if (mod && k === 'f') {
        openFind()
        return true
      }
      if (mod && e.key === 'Enter') {
        editor.insertPageBreak()
        return true
      }
      if (mod && k === 'k') {
        askLink()
        return true
      }
      // Ctrl/⌘+Alt+0…6: Normal text, Heading 1…6
      if (mod && e.altKey && /^Digit[0-6]$/.test(e.code)) {
        const n = Number(e.code.slice(5))
        void editor.applyCanon(n ? (`h${n}` as 'h1') : 'normal')
        return true
      }
      if (mod && e.key === '\\') {
        editor.clearFormat()
        return true
      }
      if (e.key === 'Escape' && editor.painter) {
        editor.copyFormat()
        return true
      }
      return false
    }
  }, [editor, viewer, str]) // eslint-disable-line react-hooks/exhaustive-deps

  useIsoLayoutEffect(() => {
    if (relayout.current) {
      relayout.current = false
      return
    }
    // (of a block the selection has just come to, against how the pages of the last draw cut it: a selection that
    // moved is no cut that did, and putting the caret back then would take back what the reader has just done)
    const { pages: before, cuts } = lastCuts.current
    const was = cutsOf(before)
    const cutsMoved = [...selCuts].some(([bi, sig]) => (cuts.get(bi) ?? was.get(bi)) !== sig)
    lastCuts.current = { pages, cuts: selCuts }
    const sel = editor.pendingSel
    if (!sel || !pagesRef.current) {
      // a paragraph that moved to another page took the caret with it: it goes back to where it was; so does a caret
      // in a paragraph now cut elsewhere by the end of a page (its text moved from one part to the other)
      if (isEditing && !editor.input.repair() && cutsMoved) editor.input.reflow()
      return
    }
    // (a selected float is seen where it is drawn: its character may be pages away, and nothing scrolls to that)
    const float = editor.floatIn(sel)
    const drawn = float && findObj(pagesRef.current, float.pa, float.o)
    if (drawn) {
      editor.pendingNoRefocus = false
      editor.pendingSel = null
      editor.input.restore(sel, 'preserve')
      const [r, view] = [drawn.getBoundingClientRect(), scrollRef.current!.getBoundingClientRect()]
      if (r.bottom <= view.top || r.top >= view.bottom) drawn.scrollIntoView({ block: 'nearest' })
      return
    }
    const pi = pageOfPos(sel.f.pa, sel.f.o)
    if (pi >= 0 && (pi < first || pi > last)) {
      scrollToY(tops[pi] - 16)
      return
    }
    const noRefocus = editor.pendingNoRefocus
    editor.pendingNoRefocus = false
    if (!editor.input.restore(sel, noRefocus ? 'preserve' : true)) {
      // caret paragraph not rendered (scrolled away): bring its page into view, retry next render
      if (pi >= 0) scrollToY(tops[pi] - 16)
      if (pi < 0 || (pi >= first && pi <= last)) editor.pendingSel = null
      return
    }
    editor.pendingSel = null
    if (noRefocus) return
    // keep the caret visible
    const ds = getSel(pagesRef.current)
    const range = ds?.rangeCount ? ds.getRangeAt(0) : null
    const sc = scrollRef.current
    if (range && sc) {
      let r = range.getBoundingClientRect()
      const box = sc.getBoundingClientRect()
      // (of a selection higher than the view, or an empty line: where the caret is)
      if (!r.height || r.height > box.height) r = editor.input.caretBox(sel.f) ?? r
      if (r.height && r.bottom > box.bottom - 24) scrollByY(r.bottom - box.bottom + 48)
      else if (r.height && r.top < box.top + 8) scrollByY(-(box.top - r.top + 48))
    }
  })

  // ---- find ----
  /** what the query shown was found to match in each text searched: a search costs what is new since the last one */
  const searched = useRef({ q: '', texts: new Map<string, [number, number][]>() })
  const searchText = (text: string, q: string): [number, number][] => {
    if (searched.current.q !== q) searched.current = { q, texts: new Map() }
    let found = searched.current.texts.get(text)
    if (!found) searched.current.texts.set(text, (found = findAll(text, q, MAX_SHOWN_MATCHES + 1)))
    return found
  }
  /** the pages that show each header and footer part, as they are drawn */
  const pagesShowing = () => {
    const out = new Map<Block[], number[]>()
    numbered.forEach((n, i) => {
      const { header, footer } = pageHF(shownMeta ?? undefined, { hfKind: n.hfKind, refs: sectionAt(i).hf })
      for (const part of [header, footer]) {
        if (!part) continue
        const on = out.get(part)
        if (on) on.push(i)
        else out.set(part, [i])
      }
    })
    return out
  }
  /** of `on`, the page in view or the nearest to it */
  const inView = (on: number[]) => on.reduce((a, b) => (Math.abs(b - (cur - 1)) < Math.abs(a - (cur - 1)) ? b : a))
  const hfShown = find.open && find.q ? pagesShowing() : new Map<Block[], number[]>()
  const hfKey = [...hfShown.keys()].map(drawnKey).join()
  /** the body's matches in reading order, then the headers', then the footers' (each once, however many pages show it) */
  const collectMatches = (q: string, max: number): DocMatch[] => {
    const out: DocMatch[] = []
    // one function searches every text, here and behind `findLive`
    // (every match, as Replace all asks, is searched anew)
    const search = max > MAX_SHOWN_MATCHES + 1 ? findAll : searchText
    // (edited, text marked as deleted is no longer part of the text: a replacement would be put into it. Where the
    // document is only read, what the page shows is found)
    const scan = (p: Paragraph) =>
      out.length >= max ? [] : findRuby(p.runs, q, max - out.length, (runs) => (isEditing ? findLive(runs, q, max - out.length, search) : search(runsText(runs as RRun[]), q, max - out.length)), search)
    // (a text box no page shows holds nothing to find)
    const skip = (box: Inline) => box.t === 'box' && (!!box.hidden || (isEditing && box.tc?.k === 'del'))
    eachParagraph(st.blocks, (p, s) => {
      if (s.hidden) return
      const pa = s.box === undefined && editable(p) ? s.pa : undefined
      for (const m of scan(p)) if (out.length < max) out.push(pa !== undefined ? { pa, ...m, bi: s.bi } : { pa: '', ...m, bi: s.bi, out: { key: drawnKey(p), at: s.at, o: s.box ?? m.a } })
    }, skip)
    if (hfShown.size)
      for (const { blocks: part } of headerFooters(st.blocks, meta)) {
        if (!hfShown.has(part)) continue
        eachParagraph(part, (p, s) => {
          if (s.hidden) return
          // (a field each page shows its own result of is one object, as on the page)
          for (const m of scan(pageObjects(p, () => undefined))) if (out.length < max) out.push({ pa: '', ...m, bi: -1, out: { key: drawnKey(p), at: '', o: 0, part } })
        }, skip)
      }
    return out
  }
  // the matches shown: one more than the limit tells that the list is cut
  const found = useMemo<DocMatch[]>(
    () => (find.open && find.q ? collectMatches(find.q, MAX_SHOWN_MATCHES + 1) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [find.q, find.open, version, isEditing, hfKey, meta],
  )
  const moreMatches = found.length > MAX_SHOWN_MATCHES
  const matches = useMemo(() => (moreMatches ? found.slice(0, MAX_SHOWN_MATCHES) : found), [found, moreMatches])

  /** `keys`: the keyboard goes back to where it is, on the Replace button: selecting in the text takes it, and the next Enter with it */
  const gotoMatch = (idx: number, keys = false) => {
    const m = matches[idx]
    const sc = scrollRef.current
    if (!m || !sc) return
    const out = m.out
    const on = out?.part && hfShown.get(out.part)
    const pi = on ? inView(on) : out ? pageOfPos(out.at, out.o) : pageOfPos(m.pa, m.a)
    if (pi >= 0) scrollToY(tops[pi] - 16)
    setFind((f) => ({ ...f, idx, page: on ? pi : undefined }))
    // a match that is only shown: the match selected before it does not stay selected, out of view, to be typed over
    const was = out && isEditing ? editor.input.lastSel : null
    if (was && !collapsed(was)) editor.input.restore({ a: was.a, f: was.a }, false)
    if (out)
      return afterScroll(() => {
        const scope = on ? pagesRef.current?.querySelector(`.de-page[data-page="${pi + 1}"]`) : pagesRef.current
        const r = scope && rangesIn(drawnUnaddressed(scope).get(out.key) ?? [], m.a, m.b)[0]
        if (r) scrollByY(r.getBoundingClientRect().top - sc.getBoundingClientRect().top - sc.getBoundingClientRect().height / 3)
      })
    const from = jumpFrom(stampOf(editor.para(m.pa)))
    afterScroll(() => {
      const root = pagesRef.current
      const r = root && paraRanges(root, m.pa, m.a, m.b)[0]
      if (!r) return
      const rect = r.getBoundingClientRect()
      const box = sc.getBoundingClientRect()
      scrollByY(rect.top - box.top - box.height / 3)
      if (!jumpLands(from, stampOf(editor.para(m.pa)))) return
      const sel = { a: { pa: m.pa, o: m.a }, f: { pa: m.pa, o: m.b } }
      // while editing, the Find bar keeps the keyboard: in the text, the next Enter would replace the match
      if (isEditing && !keys) return editor.input.target(sel)
      editor.input.restore(sel, false)
      if (keys) (from.active as HTMLElement | null)?.focus({ preventScroll: true })
    })
  }

  // highlight visible matches (CSS Custom Highlight API)
  const shownRanges = useRef<Record<string, readonly Range[]>>({})
  const showRanges = (name: string, ranges: readonly Range[]) => {
    shownRanges.current[name] = swapHighlight(name, shownRanges.current[name] ?? [], ranges)
  }
  useEffect(
    () => () => {
      for (const name of Object.keys(shownRanges.current)) showRanges(name, [])
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [],
  )
  useIsoLayoutEffect(() => {
    const root = pagesRef.current
    const all: Range[] = []
    let curR: Range[] = []
    let unaddressed: Map<string, HTMLElement[]> | undefined
    const guides: Parameters<typeof markGuides>[1] = []
    if (root) matches.forEach((m, i) => {
      if (!m.out?.part && (m.bi < (pages[first]?.start ?? 0) || m.bi >= (pages[last]?.end ?? 0))) return
      let els = m.out && (unaddressed ??= drawnUnaddressed(root)).get(m.out.key)
      if (m.out && !els) return
      const parts = () => els ?? root.querySelectorAll<HTMLElement>(`[data-pa="${m.pa}"]`)
      if (m.ruby?.guide) return void guides.push({ parts: parts(), o: m.a, current: i === find.idx })
      // a header or footer is drawn on many pages: the current match is the one on the page gone to
      if (m.out?.part && i === find.idx) {
        const page = String((find.page ?? Number(els![0].closest<HTMLElement>('.de-page')!.dataset.page) - 1) + 1)
        const here = els!.filter((el) => el.closest<HTMLElement>('.de-page')!.dataset.page === page)
        const others = els!.filter((el) => !here.includes(el))
        all.push(...intoRuby(rangesIn(others, m.a, m.b), others, m))
        els = here
      }
      // a match over the end of a page: one range on each page
      const rs = intoRuby(els ? rangesIn(els, m.a, m.b) : paraRanges(root, m.pa, m.a, m.b), parts(), m)
      if (i === find.idx) curR = rs
      else all.push(...rs)
    })
    showRanges('de-find', all)
    showRanges('de-find-cur', curR)
    if (root) markGuides(root, guides)
  })

  /** the match Replace goes on to, gone to once the matches are those of the new text */
  const goOn = useRef<number | null>(null)
  useIsoLayoutEffect(() => {
    const idx = goOn.current
    goOn.current = null
    if (idx !== null) gotoMatch(idx, true)
  }, [matches]) // eslint-disable-line react-hooks/exhaustive-deps
  /** replaces the match `m`, the `at`th one shown: the search goes on behind the text put in, also where that holds what is sought */
  const replaceMatch = (m: DocMatch, at: number, text: string) => {
    const end = editor.replaceText(m.pa, m.a, m.b, text)
    if (!end) return
    const now = collectMatches(find.q, MAX_SHOWN_MATCHES + 1).slice(0, MAX_SHOWN_MATCHES)
    let next = at
    while (now[next]?.pa === end.pa && now[next].a < end.o) next++
    const idx = next < now.length ? next : 0
    setFind((f) => ({ ...f, idx, page: undefined }))
    goOn.current = idx
  }
  /** a command of the Find bar that leaves the keyboard there: Escape closes the bar, Ctrl/⌘+Z goes on */
  const fromBar = (apply: () => void) => {
    const sel = editor.input.sel() ?? editor.all()
    if (sel) editor.input.withFormatSelection(sel, apply)
  }

  // (the document's font and its size, which the runs of a paragraph of exact lines go by, its default tab stop, its decimal symbol, and its lines under the spaces a line ends with: read by `.de-p`)
  const docStyle = {
    fontFamily: meta?.font,
    fontSize: meta ? `${meta.sz}pt` : undefined,
    '--docx-ratio': meta?.font ? lineRatio(meta.font) : undefined,
    '--docx-base': meta?.font ? lineRatio(meta.font) : undefined,
    imageOrientation: photoTurn(client.info),
    '--docx-font': meta?.font,
    '--docx-size': meta ? `${meta.sz}pt` : undefined,
    '--docx-tab': meta?.tab ? `${meta.tab}pt` : undefined,
    '--docx-decimal': meta?.decimal ? `"${meta.decimal}"` : undefined,
    '--docx-ul-trail': meta?.ulTrail ? 'none' : undefined,
    ...inkOver(meta?.back),
  } as CSSProperties

  // a document built here from a plain file or a message has no language of its own: the one written into it is ours
  const lang = client.info?.imported || client.info?.from ? undefined : meta?.lang

  // where each list item stands in its list: told to screen readers, and what the web page makes its lists of
  const places = useMemo(() => listPlaces(st.blocks), [st, version])

  // ---- File → Download as / Print: the pages as laid out on screen ----
  useFileOps({
    printable: async (web) => {
      if (!complete || pageNotes.pending) throw new Error(str.common.stillLoading)
      await new Promise<void>((resolve) => {
        printWait.current = resolve
        bump()
      })
      // paper of several sizes: a named @page each, which its pages ask for
      const sizes = boxes.map((b) => `${b.w}pt ${b.h}pt`)
      const names = new Map([...new Set(sizes)].map((s, i) => [s, `de-paper-${i}`]))
      const notes = (await client.call('docx.notes')) as Notes
      const props = await client.call('props')
      if (web) {
        // one continuous page that reflows, not the pages of the screen (see flow-doc.tsx)
        const body = noteNums ? numberedBlocks(st.blocks, noteNums) : st.blocks
        const ctxOf = (i: number): RenderCtx => {
          const n = numbered[i]
          const fmt = n && sectionAt(i).sx?.pgFmt
          const field = (kind: 'PAGE' | 'NUMPAGES', instr: string | undefined) =>
            kind === 'PAGE' ? pageNumber(n?.number ?? 1, numFormat(instr, fmt)) : pageNumber((pages.length && (isSectionPages(instr) ? n?.sectionPages : n?.docPages)) || 1, numFormat(instr, undefined))
          return { client, page: i, pages: pages.length, field, measuring: false, editable: false, addSpace: meta?.addSpace, sz: meta?.sz, font: meta?.font, web: true, t: str }
        }
        const partOf = (part: Block[], i: number) => {
          const n = numbered[i]
          return pageBlocks(part, { page: n.number, fmt: sectionAt(i).sx?.pgFmt, pages: n.docPages || 1, sectionPages: n.sectionPages || 1, section: n.sec + 1, styled: (id, last) => styledOn(styled, i, id, last) })
        }
        const flow = flowDocument({ blocks: body, meta: shownMeta, secs, pages, numbered, ctxOf, partOf, docStyle })
        return {
          after: notesList(body, notes, { ...ctxOf(0), flow: { width: (secs[secs.length - 1].page.w - secs[secs.length - 1].page.ml - secs[secs.length - 1].page.mr) * PX, page: secs[secs.length - 1].page } }, { ...docStyle, ...flow.last }, meta?.back),
          size: flow.size,
          margin: flow.margin,
          lang: lang ?? props.lang,
          title: props.title,
          node: flow.node,
          flow: { css: flow.css, width: flow.width },
        }
      }
      return {
        size: sizes[0],
        margin: '0',
        named: names.size > 1 ? Object.fromEntries([...names].map(([s, n]) => [n, s])) : undefined,
        lang: lang ?? props.lang,
        title: props.title,
        node: pages.flatMap((p, i) => {
          const box = boxes[i]
          const paper = names.size > 1 ? names.get(sizes[i]) : undefined
          // a page whose content is taller than the sheet (a table row taller than a page) is as tall as it is, and the
          // browser cuts it into sheets: nothing is clipped at the sheet's edge. Not for a picture higher than the page,
          // which is cut at the foot of its own, as in Word and in the PDF: the browser would move it to a sheet of its
          // own and leave the one before empty
          let h = heightOf(p, box)
          if (h > box.h * PX && onlyPicture(p, st.blocks, st.lines, sectionAt(i).avail)) h = box.h * PX
          const tall = h > box.h * PX
          return [
            // (the sheet left empty for a section to begin on an odd or even page)
            numbered[i].afterBlank && <div key={`b${i}`} className="de-print-page" style={{ width: `${box.w}pt`, height: `${box.h}pt`, page: paper }} />,
            <div key={i} className={tall ? 'de-print-page de-print-tall' : 'de-print-page'} style={{ width: `${box.w}pt`, height: tall ? `${h}px` : `${box.h}pt`, page: paper }}>
              <PageView index={i} count={pages.length} places={places} slice={p.all ?? p} blocks={allBlocks} meta={shownMeta!} at={numbered[i]} styled={styled} noteNums={noteNums} section={sectionAt(i)} top={0} left={0} height={h} zoom={1} client={client} docStyle={docStyle} editing={false} web lines={st.lines} lineNos={lineNos?.[i]} notes={notesView && { ...notesView, ids: '' }} />
            </div>,
          ]
        }),
      }
    },
    text: async (format, base) => {
      if (!done) throw new Error(str.common.stillLoading)
      // (the document as it is at the call: the pictures are read before the text is made, typing goes on)
      // (a Markdown or HTML file has no tracked changes: what is deleted in a table is not saved, as deleted text is not)
      let blocks = base === undefined ? st.blocks.slice() : live(st.blocks)
      // a download of a document has its headers, footers and notes too; a file built from a plain one is its body
      // (but for the footnotes of a Markdown file)
      const whole = !client.info?.imported || (client.info.imported === 'markdown' && !!pageNotes.footnotes)
      const around = base === undefined && whole ? { meta, notes: (await client.call('docx.notes')) as Notes } : undefined
      // (with the numbers of notes the pages show)
      if (around && noteNums) {
        blocks = numberedBlocks(blocks, noteNums)
        around.notes = { foot: numberedNotes(around.notes.foot, 'foot', noteNums), end: numberedNotes(around.notes.end, 'end', noteNums) }
      }
      if (format === 'txt') return docxToText(blocks, around)
      const rest = around ? [...headerFooters(blocks, meta, true), ...noteStories(around.notes)].flatMap((s) => s.blocks) : []
      const images = await pictureData([...blocks, ...rest], (t) => client.call('part', t) as Promise<Blob>)
      // a Markdown / HTML file edited here: what was not edited stays as the file has it
      // a Markdown file has its own save, from the file as it was opened; what it could not keep is said
      if (format === 'md' && base !== undefined) {
        const reopen = (text: string) => client.call('text.reread', text, 'a.md') as Promise<Block[]>
        if (openedAs.current?.file !== base) {
          const read = { file: base, blocks: reopen(base) }
          openedAs.current = read
          read.blocks.catch(() => openedAs.current === read && (openedAs.current = null))
        }
        const opened = await openedAs.current!.blocks.catch(() => undefined)
        const { text, lost } = await saveMarkdownFile(base, blocks, fileTable(images), images, opened, reopen)
        if (lost.length) {
          // (the first few by name, so the toast stays readable)
          const said = lost.slice(0, 3).map((l) => str.docx.markdownLossAt(str.docx.markdownLoss[l.what], l.at))
          setToast(str.docx.markdownLost(said.join('; ') + (lost.length > 3 ? '; +' + (lost.length - 3) : '')))
        }
        return text
      }
      // an HTML file is changed where the document was edited, from the file as it was opened
      if (format === 'html' && base !== undefined) {
        // (the file written is opened again: nothing the document holds is left out of it without a word)
        const reopen = (text: string) => client.call('text.reread', text, 'a.html') as Promise<Block[]>
        const { text, lost } = await saveHtml(base, blocks, fileTable(images), images, reopen)
        if (lost.length) setToast(str.docx.htmlLost(lost.slice(0, 3).join('; ') + (lost.length > 3 ? '; +' + (lost.length - 3) : '')))
        return text
      }
      if (format !== 'html') return docxToMarkdown(blocks, images, { saved: base !== undefined, around, marks: editor.marks })
      const props = await client.call('props')
      return docxToHtml(blocks, { title: props.title ?? (client.name ?? '').replace(/\.[^.]+$/, ''), images, lang: lang ?? props.lang, back: meta?.back, asStored: photoTurn(client.info) === 'none' })
    },
    stats: () => {
      let chars = 0
      let paras = 0
      const count = (b: Block) => {
        if (b.t === 'p') {
          if (goneParagraph(b)) return
          const t = runsText(b.runs as RRun[])
          chars += t.length
          if (t.trim()) paras++
        } else if (b.t === 'tbl') for (const r of b.rows) if (!isHidden(r)) for (const c of r.cells) c.blocks.forEach(count)
      }
      st.blocks.forEach(count)
      const more = complete ? '' : '+'
      return [
        [str.docx.pages, formatCount(str, pages.length) + more],
        [str.docx.words, formatCount(str, withNotes(tally(st.blocks, counting.known), readNotes(), counting.known)) + more],
        [str.docx.characters, formatCount(str, chars) + more],
        [str.docx.paragraphs, formatCount(str, paras) + more],
        [str.docx.pageSize, str.format.inches(formatNumber(str, +(page.w / 72).toFixed(2)), formatNumber(str, +(page.h / 72).toFixed(2)))],
      ]
    },
  })

  editor.onPicturesLeft = (n) => setToast(str.docx.picturesLeft(n))

  // ---- dialogs / clipboard ----
  const askLink = () => {
    // the selection now, which goes with what is written from here on: the dialog takes the focus
    const held = editor.holdLink()
    if (!held) return
    const sel = editor.asked.selOf(held)
    const cur = editor.state(sel)?.link
    const set = (url: string | null) =>
      void editor
        .setLink(url, sel, held)
        .catch((e: Error) => setToast(e.message))
        .finally(() => editor.asked.drop(held))
    const drop = () => editor.asked.drop(held)
    editor.asked.onLinkGone = (gone) => {
      if (gone === held) setPrompt((p) => (p === spec ? null : p))
      setToast(str.edit.linkGone)
    }
    const spec: PromptSpec = {
      title: cur ? str.edit.editLink : str.edit.link,
      placeholder: str.edit.linkPlaceholder,
      initial: cur,
      ok: str.common.apply,
      // (a link given back as it was stays)
      onOk: (v) => (cur && v === cur ? drop() : set(v.trim() || null)),
      onCancel: drop,
      extra: cur ? { label: str.common.remove, run: () => set(null) } : undefined,
    }
    setPrompt(spec)
  }
  const askAlt = () => {
    const cur = editor.state()?.img
    if (!cur || editor.refused(cur, 'alt')) return
    setPrompt({
      title: str.edit.altText,
      label: str.edit.altLabel,
      initial: cur.alt ?? '',
      area: true,
      ok: str.common.save,
      onOk: (v) => editor.setAltText(v.trim()),
    })
  }
  const paste = async (plain: boolean) => {
    const sel = editor.input.sel()
    if (!sel) return
    try {
      if (!plain && navigator.clipboard?.read) {
        for (const it of await navigator.clipboard.read()) {
          if (!editingNow.current) return
          const pic = it.types.find((t) => t.startsWith('image/'))
          if (pic) return void editor.insertImages([await it.getType(pic)], sel)
          if (it.types.includes('text/html')) {
            const html = await (await it.getType('text/html')).text()
            const dt = { files: [] as unknown as FileList, getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer
            if (editor.pasteRich(sel, dt)) return
          }
        }
      }
      const text = await navigator.clipboard.readText()
      if (text && editingNow.current) opInsert(editor, sel, text)
    } catch {
      setToast(str.edit.clipboardBlocked(shortcut('mod+v', str)))
    }
  }
  const copyCut = (cmd: 'copy' | 'cut') => {
    if (!docOf(pagesRef.current).execCommand(cmd)) setToast(str.edit.useKeys(shortcut(cmd === 'copy' ? 'mod+c' : 'mod+x', str)))
  }
  // (a picker or the clipboard answers later: the document may be read-only by then)
  const editingNow = useLatest(isEditing)
  const pickImage = () => void pickFiles().then((f) => void (f.length && editingNow.current ? editor.insertImages(f) : undefined))
  const imgEl = () => (img && pagesRef.current ? (findObj(pagesRef.current, img.pa, img.o) as HTMLImageElement | null) : null)
  const imageActions: ImageActions = {
    original: () => {
      const el = imgEl()
      // (a picture cut, grouped or with shapes beside it is in a frame: its own `<img>` is the one with its key)
      const own = el?.tagName === 'IMG' ? el : el?.querySelector<HTMLImageElement>('img[data-oe-own]')
      // (what the file says of its size comes first: a resolution, a turn. A picture that fills a shape of a group has
      // no `<img>`: it is read from the file in any case)
      if (!img) return
      void (client.call('part', img.target) as Promise<Blob>)
        .then(async (blob) => {
          const is = pictureInfo(new Uint8Array(await blob.arrayBuffer()))
          if (is?.w && (is.dpiX || is.orientation > 1) && !(client.info?.imported && SAVES_SOURCE.has(client.info.imported))) {
            const size = printedSize(is, false)
            return editor.imageOriginal(size.w, size.h)
          }
          if (own?.naturalWidth) return editor.imageOriginal(own.naturalWidth, own.naturalHeight)
          const bitmap = await createImageBitmap(blob)
          editor.imageOriginal(bitmap.width, bitmap.height)
        })
        .catch(() => {})
    },
    replace: () => {
      // (said before a file is asked for)
      const x = img && { held: img.held }
      if (x && editor.refused(x, 'replace')) return
      void pickFiles('image/*', false).then((f) => (f[0] && editingNow.current ? editor.replaceImage(f[0]) : undefined))
    },
    alt: askAlt,
    download: !viewer.canDownload
      ? undefined
      : () => {
          if (!img) return
          // from the file, not from the page: an SVG is shown from a data: URL, which a host's content policy may not let be fetched
          void (client.call('part', img.target) as Promise<Blob>).then((b) => download(b, img.target.split('/').pop() ?? 'image'))
        },
  }

  // ---- pictures dropped on the pages: inserted at the point ----
  const dropPictures = async (files: File[], at: { x: number; y: number }) => {
    const root = pagesRef.current
    if (!root) return
    const pos = posAtPoint(root, at.x, at.y)
    if (!pos) return
    if (editor.para(pos.pa)?.code !== undefined) return setToast(str.file.dropNotHere)
    root.focus({ preventScroll: true })
    await editor.insertImages(files, { a: pos, f: pos })
  }
  useDropPictures(isEditing ? dropPictures : undefined)

  // read-only from now on: the menu and the dialogs that edit go, and do not come back with edit mode
  // (the header and footer typed in their dialog are applied first: see its `done`)
  useEffect(() => {
    if (isEditing) return
    setCtxMenu(null)
    setPrompt(null)
    setPageDlg(false)
  }, [isEditing])

  // ---- image selection overlay (resize handles) ----
  useIsoLayoutEffect(() => {
    if (resizing.current) return
    const root = pagesRef.current
    const sc = scrollRef.current
    let box: Box | null = null
    const sel = img ?? float
    if (isEditing && sel && root && sc) {
      const el = findObj(root, sel.pa, sel.o)
      if (el) {
        const r = el.getBoundingClientRect()
        const b = sc.getBoundingClientRect()
        box = { x: r.left - b.left + sc.scrollLeft, y: r.top - b.top + sc.scrollTop, w: r.width, h: r.height }
      }
    }
    setImgBox((p) => (p === box || (p && box && p.x === box.x && p.y === box.y && p.w === box.w && p.h === box.h) ? p : box))
  })

  useEffect(() => {
    const root = pagesRef.current
    const placed = () => setPlaced((n) => n + 1)
    root?.addEventListener(PLACED, placed)
    return () => root?.removeEventListener(PLACED, placed)
  })

  // floats in a range that is selected are tinted, as a picture in the line is: what Delete takes is seen
  const tintHeld = useRef(() => {})
  tintHeld.current = () => {
    for (const el of pagesRef.current?.querySelectorAll<HTMLElement>('.de-page-body .de-float:not(.de-float-mark)') ?? []) {
      const pa = el.closest<HTMLElement>('[data-pa]')?.dataset.pa
      const o = el.closest<HTMLElement>('.de-float-of')?.dataset.float ?? el.dataset.o
      el.toggleAttribute('data-held', isEditing && pa !== undefined && editor.inRange(pa, Number(o)))
    }
  }
  useEffect(() => tintHeld.current())
  useEffect(() => {
    const tint = () => tintHeld.current()
    document.addEventListener('selectionchange', tint)
    return () => document.removeEventListener('selectionchange', tint)
  }, [])

  // a float selected by a key may be far from the caret: it is brought into view
  useEffect(() => {
    const el = float && pagesRef.current && findObj(pagesRef.current, float.pa, float.o)
    const view = scrollRef.current?.getBoundingClientRect()
    if (!el || !view) return
    const r = el.getBoundingClientRect()
    if (r.bottom <= view.top || r.top >= view.bottom) el.scrollIntoView({ block: 'nearest' })
  }, [float])

  const startResize = (dir: (typeof HANDLES)[number], e: React.MouseEvent) => {
    e.preventDefault()
    e.stopPropagation()
    const el = imgEl()
    if (!img || !imgBox || !el || editor.refused(img, 'size')) return
    const rot = img.rot ?? 0
    const room = turnedSize(img.w, img.h, rot)
    const ptPerPx = room.w / Math.max(1, imgBox.w)
    // the drag is measured along the picture's own sides; `imgBox` is the frame on screen, turned with it
    const [w0, h0] = rot ? [img.w / ptPerPx, img.h / ptPerPx] : [imgBox.w, imgBox.h]
    const [x0, y0] = [imgBox.x, imgBox.y]
    const [cos, sin] = [Math.cos((rot * Math.PI) / 180), Math.sin((rot * Math.PI) / 180)]
    const sx = e.clientX
    const sy = e.clientY
    let w = w0
    let h = h0
    resizing.current = true
    resizeRatio.current = ptPerPx
    const win = winOf(el)
    const move = (ev: MouseEvent) => {
      const [px, py] = [ev.clientX - sx, ev.clientY - sy]
      const dx = px * cos + py * sin
      const dy = py * cos - px * sin
      let nw = w0 + (dir.includes('e') ? dx : dir.includes('w') ? -dx : 0)
      let nh = h0 + (dir.includes('s') ? dy : dir.includes('n') ? -dy : 0)
      if (dir.length === 2 && !ev.shiftKey) {
        const k = Math.max(nw / w0, nh / h0)
        nw = w0 * k
        nh = h0 * k
      }
      const maxW = (editor.widthAt(Number(img.pa.split('.')[0])) / ptPerPx) * 1.0
      w = Math.max(8, Math.min(nw, maxW * 2))
      h = Math.max(8, nh)
      const took = turnedSize(w, h, rot)
      el.style.width = `${took.w * ptPerPx}pt`
      el.style.height = `${took.h * ptPerPx}pt`
      setImgBox({ x: x0, y: y0, ...took })
    }
    const up = () => {
      win.removeEventListener('mousemove', move)
      win.removeEventListener('mouseup', up)
      resizing.current = false
      resizeRatio.current = null
      if (w !== w0 || h !== h0) editor.setImageSize(w * ptPerPx, h * ptPerPx)
      else setImgBox(null)
    }
    win.addEventListener('mousemove', move)
    win.addEventListener('mouseup', up)
  }

  /** whether the floating object there is what is selected */
  const floatSelected = (at: { pa: string; o: number } | null) => {
    const sel = editor.input.sel()
    const on = at && sel && editor.floatIn(sel)
    return !!on && on.pa === at.pa && on.o === at.o
  }

  // ---- context menu ----
  const ctxItems = (): MenuItem[] => {
    const s = editor.state()
    const sel = editor.input.sel()
    const ranged = !!sel && (sel.a.pa !== sel.f.pa || sel.a.o !== sel.f.o)
    const items: MenuItem[] = []
    if (cm?.canComment) items.push({ label: str.edit.comment, icon: 'commentAdd', hint: commentKeys(str), run: () => cm.start(), disabled: !s })
    if (s?.img) {
      items.push(
        { head: str.docx.imageHead, label: str.docx.originalSize, icon: 'imgOrig', disabled: tracksOnly, run: imageActions.original },
        { label: str.docx.fitWidthMenu, icon: 'fit', disabled: tracksOnly, run: () => editor.resizeImage('fit') },
        { label: str.docx.replaceImageMenu, icon: 'imgReplace', disabled: tracksOnly, run: imageActions.replace },
        { label: str.edit.altTextMenu, icon: 'alt', disabled: tracksOnly, run: askAlt },
        ...(imageActions.download ? [{ label: str.docx.downloadImage, icon: 'save', run: imageActions.download } as MenuItem] : []),
        { label: str.docx.deleteImage, icon: 'trash', run: () => editor.deleteSelection() },
      )
    }
    const behind = ctxMenu?.behind
    if (behind && !floatSelected(behind)) items.push({ label: str.docx.selectBehind, icon: 'image', sep: items.length > 0, run: () => editor.selectObject(behind.pa, behind.o) })
    items.push(
      { label: str.edit.cut, icon: 'cut', hint: shortcut('mod+x', str), disabled: !ranged, run: () => copyCut('cut'), sep: items.length > 0 },
      { label: str.edit.copy, icon: 'copy', hint: shortcut('mod+c', str), disabled: !ranged, run: () => copyCut('copy') },
      { label: str.edit.paste, icon: 'paste', hint: shortcut('mod+v', str), disabled: !s, run: () => void paste(false) },
      { label: str.edit.pastePlain, icon: 'pastePlain', hint: shortcut('mod+shift+v', str), disabled: !s, run: () => void paste(true) },
      { label: str.common.delete, icon: 'trash', disabled: !ranged || !!s?.img, run: () => editor.deleteSelection() },
    )
    if (s?.link) {
      // the target comes from the file (or a peer): opened only when it is a web, mail or phone link, like a click on it
      const href = openHref(s.link)
      const anchor = anchorName(s.link)
      const open = () => {
        if (href) window.open(href, '_blank', 'noopener,noreferrer')
        else if (anchor) gotoAnchor(anchor)
      }
      items.push(
        { label: str.edit.openLink, icon: 'external', sep: true, disabled: !href && !anchor, run: open },
        { label: str.edit.editLinkMenu, icon: 'link', hint: shortcut('mod+k', str), disabled: tracksOnly, run: askLink },
        { label: str.edit.removeLink, icon: 'unlink', disabled: tracksOnly, run: () => void editor.setLink(null) },
      )
    } else items.push({ label: str.edit.insertLinkMenu, icon: 'link', hint: shortcut('mod+k', str), sep: true, run: askLink, disabled: !s || (tracksOnly && ranged) })
    items.push({ label: str.docx.paragraphMenu, icon: 'lineSpacing', run: () => setParaDlg(editor.paraShape()), disabled: !s || tracksOnly })
    if (s?.inTable) {
      const op = (k: Parameters<DocxEditor['tableOp']>[0]) => () => void (editor.tableOp(k) || setToast(tracksOnly ? str.docx.notTracked : str.docx.columnNotTracked))
      items.push(
        { head: str.table.menu, label: str.table.rowAbove, icon: 'rowAbove', sep: true, run: op('rowAbove') },
        { label: str.table.rowBelow, icon: 'rowBelow', run: op('rowBelow') },
        { label: str.table.colLeft, icon: 'colLeft', run: op('colLeft') },
        { label: str.table.colRight, icon: 'colRight', run: op('colRight') },
        { label: str.table.delRow, icon: 'delRow', run: op('delRow') },
        { label: str.table.delCol, icon: 'delCol', run: op('delCol') },
        { label: str.table.delTable, icon: 'trash', run: op('delTable') },
        ...(s.cells && s.cells.n > 1 ? [{ label: str.table.merge, icon: 'merge', disabled: tracksOnly, run: () => editor.mergeCells() } as MenuItem] : []),
        ...(s.cells?.merged && s.cells.n < 2 ? [{ label: str.table.unmerge, icon: 'merge', disabled: tracksOnly, run: () => editor.unmergeCell() } as MenuItem] : []),
        { label: str.table.distribute, icon: 'colAdd', disabled: tracksOnly, run: () => editor.distributeColumns() },
      )
    } else {
      items.push(
        { label: str.edit.imageMenu, icon: 'image', sep: true, run: pickImage, disabled: !s },
        { label: str.table.insert, icon: 'table', run: () => editor.insertTable(3, 3), disabled: !s },
        { label: str.docx.pageBreak, icon: 'pagebreak', hint: shortcut('mod+↵', str), run: () => editor.insertPageBreak(), disabled: !s || tracksOnly },
      )
    }
    if (editor.restartable()) items.push({ label: str.docx.restartList, icon: 'numbers', sep: true, disabled: tracksOnly, run: () => editor.restartList() })
    // the style takes the look of the selection; every paragraph of that style follows
    const match = (label: string, value: string) => () =>
      void editor
        .updateStyle(value)
        .then((changed) => changed !== undefined && setToast(changed ? str.docx.styleUpdated(label) : str.docx.styleSame(label)))
        .catch((e) => console.error('[office-engine] style update failed', e))
    items.push(
      {
        label: str.docx.updateStyle,
        icon: 'styleMatch',
        sep: true,
        disabled: !s || !!s.img || tracksOnly,
        items: styleChoices(meta?.styles ?? [], str).map((o) => ({ label: o.label, own: !o.k, hint: o.value === s?.style ? str.docx.currentStyle : undefined, sep: o.sep, run: match(o.label, o.value) })),
      },
      { label: str.edit.clearFormat, icon: 'clear', hint: shortcut('mod+\\', str), run: () => editor.clearFormat(), disabled: !s || tracksOnly },
      { label: str.edit.selectAll, icon: 'selectAll', hint: shortcut('mod+a', str), run: () => editor.selectAll() },
    )
    return items
  }

  // ---- comments: threads mark their text; the panel asks the editor where they are ----
  const cm = useCommentsCtl()
  cmRef.current = cm
  // tracked changes are signed like comments: the collaboration user, else "Me"
  editor.author = () => cm?.me.name ?? 'Me'
  const cmState = useCommentsState(cm)
  // (a comment written here is the last thing done, and none that is done again)
  useEffect(() => cm?.onOwnWrite(() => editor.forgetCommand()), [cm, editor])
  // the footnotes and endnotes, read once a thread is found nowhere else (a failed reading leaves those unlisted)
  const notesRef = useRef<{ client: DocumentClient; notes?: Notes; waits?: Promise<void> } | null>(null)
  const readNotes = () => (notesRef.current?.client === client ? notesRef.current.notes : undefined)
  /** headers, footers and notes: where a comment can be besides the body */
  const storiesRef = useRef<() => Story[]>(() => [])
  storiesRef.current = () => {
    const notes = readNotes()
    return [...headerFooters(st.blocks, meta), ...(notes ? noteStories(notes) : [])]
  }
  /** reads the notes (once; `again`: anew); what it gives back is done when they are there, or cannot be read */
  const askNotes = useRef((_again?: boolean): Promise<void> | undefined => undefined)
  // (changes decided in the file: the list of comments and the word count have the text that was)
  useEffect(() => {
    if (noteText && notesRef.current) void askNotes.current(true)?.then(() => setNotesRead((n) => n + 1))
  }, [noteText])
  askNotes.current = (again) => {
    if (!done || done.error) return undefined
    const had = notesRef.current?.client === client ? notesRef.current : null
    if (had && !again) return had.waits ?? Promise.resolve()
    const asked: NonNullable<typeof notesRef.current> = (notesRef.current = { client, notes: had?.notes })
    return (asked.waits = client.call('docx.notes').then(
      (notes) => {
        asked.waits = undefined
        asked.notes = notes
        cmRef.current?.touch()
      },
      (e: Error) => {
        asked.waits = undefined
        console.warn('[office-engine] notes not read:', e.message)
      },
    ))
  }
  const revealRef = useRef<(id: string) => void>(() => {})
  revealRef.current = (id: string) => {
    const place = editor.commentPlaces(storiesRef.current()).get(id)
    const sc = scrollRef.current
    if (!place || !sc) return
    const story = place.story
    let pi: number
    let shown: (root: HTMLElement) => Element | Range | null | undefined = (root) => root.querySelector(`[data-cm~="${CSS.escape(id)}"]`)
    if (story?.id !== undefined) {
      // the view shows no note text: to the reference of the note
      const kind = story.kind === 'footnote' ? 'foot' : 'end'
      let ref: { p: Paragraph; s: Spot; o: number } | undefined
      eachParagraph(st.blocks, (p, s) => {
        let o = 0
        for (const r of p.runs) {
          if (!ref && r.t === 'ref' && r.note?.[0] === kind && r.note[1] === story.id) ref = { p, s, o }
          o += r.t === 'text' ? r.text.length : 1
        }
      })
      if (!ref) return
      const { p, s, o } = ref
      const pa = s.box === undefined && editable(p) ? s.pa : undefined
      pi = pageOfPos(s.at, s.box ?? o)
      shown = (root) => (pa !== undefined ? paraRanges(root, pa, o, o + 1) : rangesIn(drawnUnaddressed(root).get(drawnKey(p)) ?? [], o, o + 1))[0]
    } else if (story) {
      const on = pagesShowing().get(story.blocks)
      if (!on) return
      pi = inView(on)
      shown = (root) => root.querySelector(`.de-page[data-page="${pi + 1}"] .de-hf [data-cm~="${CSS.escape(id)}"]`)
    } else pi = pageOfPos(place.pa, place.o)
    if (pi < 0) return
    dropJump()
    const show = () => {
      const el = pagesRef.current && shown(pagesRef.current)
      if (!el) return false
      const r = el.getBoundingClientRect()
      const box = sc.getBoundingClientRect()
      if (r.top < box.top + 24 || r.bottom > box.bottom - 24) scrollByY(r.top - box.top - box.height / 3)
      return true
    }
    if (show()) return
    scrollToY(tops[pi] - 16)
    afterScroll(() => void show())
  }
  useEffect(() => {
    if (!cm) return
    const host: CommentHost = {
      kind: 'docx',
      hint: () => cm.t.docx.commentHint,
      pending: () => {
        const r = editor.commentRange(editingRef.current || !pagesRef.current ? undefined : selIn(pagesRef.current))
        return r ? { quote: r.quote, range: r } : null
      },
      attach: (id, p) => editor.markComment(id, p.range as CommentRange),
      keep: (drafts) => editor.asked.keep(drafts.map((d) => d.range as CommentRange)),
      locate: (drafts) =>
        drafts.map((d) => {
          const range = d.range as CommentRange
          return range.gone ? null : { quote: range.quote, range }
        }),
      placed: (threads) => {
        const places = editor.commentPlaces(storiesRef.current())
        if (threads.some((t) => !places.has(t.root.id))) void askNotes.current()
        const order = new Map([...places.keys()].map((id, i) => [id, i]))
        return threads
          .filter((t) => places.has(t.root.id))
          .map((t): PlacedThread => {
            const { quote, where, story } = places.get(t.root.id)!
            // (outside the body a reply would have no mark in the file, and a deleted comment would leave its own)
            return { ...t, quote, ...(where ? { where } : {}), ...(story ? { fixed: true } : {}) }
          })
          .sort((a, b) => order.get(a.root.id)! - order.get(b.root.id)!)
      },
      reveal: (id) => revealRef.current(id),
    }
    editor.asked.onDrafts = () => cm.changed()
    cm.setHost(host)
    return () => cm.setHost(null)
  }, [cm, editor])
  useEffect(() => cm?.touch(), [cm, version, meta, done])
  const cmMarks = cm ? cm.threads().filter((t) => !t.root.done || t.root.id === cmState.active).map((t) => t.root.id) : []
  // the text a thread being written covers stays highlighted while the box has the focus
  useIsoLayoutEffect(() => {
    // (a draft that is not shown, or has no place, marks nothing)
    const draft = cmState.open && cm?.canComment && !cmState.draft?.unplaced ? cmState.draft : null
    const range = draft?.range as CommentRange | undefined
    const root = pagesRef.current
    const at = range && editor.asked.at(range)
    const da = root && at && domFromPos(root, at.a)
    const df = root && at && domFromPos(root, at.f)
    if (!da || !df) return showRanges('de-cm-draft', [])
    // within one paragraph, a range on each page it is on
    if (at!.a.pa === at!.f.pa) return showRanges('de-cm-draft', paraRanges(root!, at!.a.pa, at!.a.o, at!.f.o))
    const r = document.createRange()
    r.setStart(da[0], da[1])
    r.setEnd(df[0], df[1])
    showRanges('de-cm-draft', [r])
  })

  // ---- outline ----
  const titleId = meta?.styles?.find((x) => x.canon === 'title')?.id
  const inCells = client.info?.imported === 'markdown'
  const headings = useMemo(
    () => (outline ? outlineOf(st.blocks, titleId, inCells) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [outline, version, titleId],
  )
  // the heading jumped to counts as current while its page is the one in view, though it may sit
  // below headings further up that page
  const [jumpPa, setJumpPa] = useState('')
  const jumpBi = jumpPa ? parseInt(jumpPa) : -1
  // until the caret goes somewhere else on that page: then the heading above the caret is current again
  useEffect(() => {
    if (caretBi >= 0 && caretBi !== jumpBi) setJumpPa('')
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [caretBi])
  const curPage = pages[Math.max(0, lowerIndex(tops, third))]
  const topBlock = curPage?.start ?? 0
  const jumped = curPage && jumpBi >= curPage.start && jumpBi < curPage.end ? jumpBi : -1
  const atBlock = Math.max(topBlock, caretBi, jumped)
  const atPa = atBlock === caretBi ? lastSel!.f.pa : atBlock === jumped ? jumpPa : String(atBlock)
  const activeHeading = headingAt(headings, atPa)
  // A block past what is laid out yet (a long document still being measured, a slow machine) is gone to once its page is
  // there, unless something else has happened meanwhile (`dropJump`, a newer jump): the click was not lost.
  const waiting = useRef<{ block: Block; id: number; from: ReturnType<typeof jumpFrom>; sub: string } | null>(null)
  // (the caret goes to the start of the block: only which block it is matters)
  // `pa`: a paragraph in it, of a table
  const gotoBlock = (bi: number, from = jumpFrom(stampOf(st.blocks[bi], false)), pa = String(bi)) => {
    const sc = scrollRef.current
    // (a table goes over many pages, and only those in view are drawn: the one with the paragraph)
    const pi = st.blocks[bi]?.t === 'tbl' ? pageOfPos(pa) : pagesOf(pages, bi)[0]
    waiting.current = null
    if (!sc || !st.blocks[bi]) return
    if (pi < 0) {
      const id = jump.current.id + 1
      jump.current = { id, at: performance.now() }
      waiting.current = { block: st.blocks[bi], id, from, sub: pa.slice(String(bi).length) }
      return
    }
    setJumpPa(pa)
    scrollToY(tops[pi] - 16)
    afterScroll(() => {
      const el = pagesRef.current?.querySelector(`[data-pa="${pa}"]`)
      if (el) scrollByY(el.getBoundingClientRect().top - sc.getBoundingClientRect().top - 24)
      if (jumpLands(from, stampOf(st.blocks[bi], false))) editor.input.restore({ a: { pa, o: 0 }, f: { pa, o: 0 } })
    })
  }
  const gotoPa = (pa: string) => gotoBlock(parseInt(pa), undefined, pa)
  useEffect(() => {
    const w = waiting.current
    if (!w) return
    // (the block itself is looked for: blocks put in or taken out before it meanwhile change where it is, and one
    // rewritten or gone is no longer what was clicked)
    const bi = w.id === jump.current.id ? st.blocks.indexOf(w.block) : -1
    if (bi < 0) waiting.current = null
    else if (pagesOf(pages, bi)[0] >= 0) gotoBlock(bi, w.from, `${bi}${w.sub}`)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pages])

  /** a link to a place in the document: the view goes there (the address of the host page is left as it is) */
  /** puts `find`'s element in view, on page `pi` when it is not drawn yet; read only, the keyboard goes with it */
  const gotoDrawn = (pi: number, find: (root: HTMLElement) => HTMLElement | null) => {
    const sc = scrollRef.current
    if (!sc || pi < 0) return
    dropJump()
    const show = () => {
      const el = pagesRef.current && find(pagesRef.current)
      if (!el) return false
      const r = el.getBoundingClientRect()
      const box = sc.getBoundingClientRect()
      if (r.top < box.top + 24 || r.bottom > box.bottom - 24) scrollByY(r.top - box.top - box.height / 3)
      if (!isEditing) el.focus({ preventScroll: true })
      return true
    }
    if (show()) return
    scrollToY(tops[pi] - 16)
    afterScroll(() => void show())
  }
  /** a click or Enter on the mark of a note goes to the note, one on the note's number back; false: it was neither */
  const followNote = (target: Element): boolean => {
    // (the key of the note whose element or mark this is)
    const back = target.closest('.de-note-back')?.closest<HTMLElement>('[data-footnote], [data-endnote]')
    if (back) {
      const { footnote, endnote } = back.dataset
      const key = footnote !== undefined ? `foot:${footnote}` : `end:${endnote}`
      let pi = -1
      eachParagraph(st.blocks, (p, s) => {
        let o = 0
        for (const r of p.runs) {
          if (pi < 0 && r.t === 'ref' && r.note && noteKey(r.note) === key) pi = pageOfPos(s.at, s.box ?? o)
          o += r.t === 'text' ? r.text.length : 1
        }
      })
      gotoDrawn(pi, (root) => root.querySelector<HTMLElement>(`.de-page a[data-note-to]:has([data-note="${CSS.escape(domKey(key))}"]), .de-page [data-note="${CSS.escape(domKey(key))}"]`))
      return true
    }
    // (editing, a mark is no link: a click on it puts the caret there, as on any text)
    const dom = target.closest('a[data-note-to]')?.querySelector<HTMLElement>('[data-note]')?.dataset.note
    if (!dom) return false
    const key = dom.replace('-', ':')
    const [kind, id] = [key.slice(0, key.indexOf(':')), key.slice(key.indexOf(':') + 1)]
    const pi = pages.findIndex((p) => {
      if (p.notes?.some((n) => n.key === key && !n.from)) return true
      const all = p.all
      return !!all && allBlocks.slice(Math.max(all.start, total), all.end).some((b) => pageNotes.endOf.get(b) === key)
    })
    gotoDrawn(pi, (root) => root.querySelector<HTMLElement>(`[data-${kind}note="${CSS.escape(id)}"]`))
    return true
  }
  const gotoAnchor = (name: string) => {
    const pa = anchorPlace(st.blocks, name)
    if (pa !== undefined) gotoPa(pa)
  }
  const anchorOf = (t: EventTarget) => (t as Element).closest?.<HTMLElement>('a[data-anchor]')?.dataset.anchor

  // ---- controller: zoom, page, headings, undo ----
  const { ctl, headless } = viewer
  // the headings for the controller: read again once the document stops changing, not on every keystroke
  const observed = useControllerObserved(ctl)
  const [ctlHeadings, setCtlHeadings] = useState<OutlineItem[]>([])
  useEffect(() => {
    if (!observed) return
    const id = setTimeout(() => setCtlHeadings(outlineOf(st.blocks, titleId, inCells)), 150)
    return () => clearTimeout(id)
  }, [observed, version, titleId, st, inCells])
  const ctlActive = headingAt(ctlHeadings, atPa)
  useEffect(() => {
    ctl?.update({ zoom: { value: zoom, effective: z } })
  }, [ctl, zoom, z])
  useEffect(() => {
    ctl?.update({ page: { current: cur, count: pageCount } })
  }, [ctl, cur, pageCount])
  useEffect(() => {
    ctl?.update({ outline: { kind: 'headings', items: ctlHeadings.map((h, i) => ({ id: h.pa, title: h.text, level: h.lvl, current: i === ctlActive })) } })
  }, [ctl, ctlHeadings, ctlActive])
  // undo and redo run only while editing (below), so they are offered only then
  useEffect(() => {
    if (!ctl) return
    const publish = (canUndo: boolean, canRedo: boolean) => ctl.update({ canUndo: isEditing && canUndo, canRedo: isEditing && canRedo })
    publish(editor.canUndo, editor.canRedo)
    editor.onHistory = publish
    return () => {
      editor.onHistory = undefined
    }
  }, [ctl, editor, isEditing])
  const publishedSelection = useRef<Sel | null>(null)
  const publishFormat = useViewCommands(ctl, {
    setZoom,
    goto: gotoPa,
    gotoPage: (n) => {
      dropJump()
      const at = Math.min(Math.max(1, n), tops.length)
      const top = tops[at - 1]
      if (top === undefined) return
      scrollToY(top - 16)
      setWentTo({ n: at, top, y: scroll.now(), h: size.h, z })
    },
    undo: () => {
      if (isEditing) editor.undo()
    },
    redo: () => {
      if (isEditing) editor.redo()
    },
    format: (c) => {
      const sel = publishedSelection.current
      if (isEditing && sel) editor.input.withFormatSelection(sel, () => applyDocx(editor, c))
    },
  })
  useEffect(() => {
    if (!ctl) return
    if (!isEditing) return publishFormat(null)
    const off = editor.subscribeState((s) => {
      const sel = s && editor.input.formatSelection()
      publishedSelection.current = sel
      const current = sel && editor.state(sel, { pendingList: true })
      publishFormat(current ? docxFormat(current) : null)
    })
    return () => {
      off()
      publishedSelection.current = null
      publishFormat(null)
    }
  }, [ctl, editor, isEditing, publishFormat])

  /** what stays in place at a zoom `k` times this one: `was`, the place of the last zoom, as long as nothing has moved since */
  const zoomPlace = (was: ZoomPlace | undefined, k: number): ZoomPlace | undefined => {
    const sc = scrollRef.current
    const root = pagesRef.current
    if (!sc || !root) return
    const box = sc.getBoundingClientRect()
    const seen = (r: DOMRect | undefined) => (r && r.height > 0 && r.top >= box.top && r.bottom <= box.bottom && r.left >= box.left && r.right <= box.right ? r : undefined)
    // (as the page has it: a click just made is not told of yet)
    const sel = isEditing ? editor.input.sel() : null
    const of = JSON.stringify([sel?.f, find.open && [find.q, find.idx], jumpPa])
    if (was?.y !== undefined && was.of === of && !scrolledFrom(was, sc, scroll.now())) return { ...was, y: undefined, x: undefined, tries: 0 }
    // what the reader is at, when it is in view: the caret, else the match of Find, else the heading gone to
    let at: DOMRect | undefined
    const caret = sel && domFromPos(root, sel.f)
    if (caret) {
      const range = document.createRange()
      range.setStart(caret[0], caret[1])
      // (none in an empty paragraph)
      at = seen(range.getClientRects()[0] ?? (isElement(caret[0]) ? caret[0] : caret[0].parentElement)?.closest('[data-pa]')?.getBoundingClientRect())
    }
    if (find.open) at ??= seen(shownRanges.current['de-find-cur']?.[0]?.getBoundingClientRect())
    let y = at && (at.top + at.bottom) / 2
    if (jumpBi >= 0) at ??= seen(root.querySelector(`[data-pa="${jumpPa}"]`)?.getBoundingClientRect())
    // (a document at its start stays there, unless that takes the caret out of the view)
    if (scroll.now() < 1 && !(at && (at.bottom - box.top) * k > box.height)) {
      if (Math.abs(sc.scrollLeft) < 1) return
      // (scrolled across: its start, and the middle of the view across)
      at = undefined
      y = box.top
    }
    y ??= at?.top
    // else the middle of the view
    return placeAt(root, sc, st.blocks, at?.left ?? (box.left + box.right) / 2, y ?? (box.top + box.bottom) / 2, of, !at)
  }
  if (zoomed.z !== z) {
    if (!returning.current) zoomed.place = zoomPlace(zoomed.place, z / zoomed.z)
    zoomed.z = z
  }

  return (
    <div style={{ position: 'relative', flex: 1, minWidth: 0, minHeight: 0, display: 'flex' }}>
      <div
        ref={scrollRef}
        className="de-scroll"
        tabIndex={-1}
        onPointerDownCapture={dropJump}
        onKeyDownCapture={dropJump}
        onWheelCapture={dropJump}
        onKeyDown={(e) => {
          // DocxView without DocViewer has no other way to Find while reading; DocViewer skips a key taken here
          if (cmd(e) && keyOf(e) === 'f') {
            e.preventDefault()
            openFind()
          }
        }}
      >
        {meta && queue.length > 0 && fontsReady && (
          <div ref={measureRef} className="de-measure de-doc" style={docStyle} lang={lang}>
            {queue.map(({ b, i, at, w, from }, k) => {
              const rows = parts[k]?.rows
              return (
                // each in the width of its section (of a table, the rows to measure and one on each side of them)
                <div key={measureKey(i, w, from, queue[k].sig)} data-measure={measureKey(i, w, from, queue[k].sig)} style={{ display: 'flow-root', width: `${w ?? at.width}pt`, ...pastCss(at) }}>
                  {!(rows && rows[0] === rows[1]) && (
                    <BlockView
                      block={b}
                      ctx={ctxIn(at.widths ? inLineMeasureCtx : measureCtx, w ?? at.width)}
                      {...spaceIn(i)}
                      gone={gone(st.blocks, i)}
                      frame={frameOf(st.blocks, i)}
                      strips={queue[k].sig}
                      from={from ?? (rows && Math.max(0, rows[0] - 1))}
                      to={rows && rows[1] + 1}
                    />
                  )}
                </div>
              )
            })}
            <div style={PROBE_CSS} />
          </div>
        )}
        {meta && notesView && (
          <MeasureNotes state={pageNotes} ctx={noteMeasureCtx} docStyle={docStyle} lang={lang} scroller={scrollRef} cssZoom={() => (scrollRef.current as { currentCSSZoom?: number } | null)?.currentCSSZoom ?? 1} beforeMove={holdPlace} />
        )}
        {hfReady && (
          <div ref={hfRef} className="de-measure de-doc" style={docStyle}>
            {hfWanted.map(({ part, w, past }, i) => (
              <div key={i} style={{ display: 'flow-root', width: `${w}pt`, '--docx-past': `${past}pt` } as CSSProperties}>
                <HFBlocks blocks={unfloated(pageBlocks(part))} ctx={ctxIn(measureCtx, w)} />
              </div>
            ))}
          </div>
        )}
        <div
          ref={pagesRef}
          className={isEditing ? 'de-pages de-editing' : 'de-pages'}
          // (what the editable area is, and its name: asked for by screen readers)
          role={isEditing ? 'textbox' : 'document'}
          aria-multiline={isEditing || undefined}
          aria-labelledby={`${names}a`}
          lang={lang}
          data-drop={isEditing || undefined}
          // (capped: a page drawn past the end of the box's range must not lengthen it, and the box is scrolled by `ScrollMap` alone when pages move in it)
          style={{ height: spacerH, width: totalW, overflow: capped ? 'clip' : undefined, overflowAnchor: capped ? 'none' : undefined }}
          contentEditable={isEditing || undefined}
          suppressContentEditableWarning
          spellCheck={false}
          // (before the input sees the press: it would put the caret beside the text, see `RichInput`)
          onMouseDownCapture={(e) => {
            const root = pagesRef.current
            if (!isEditing || !root) return
            // (with Alt it is for what is behind the text; so is the press for the menu of that one while it is selected)
            const [t, own] = [e.target as HTMLElement, e.button === 2 ? floatPressed(e.target as HTMLElement, e.clientX, e.clientY, true) : null]
            const on = own && floatSelected(floatPlace(root, own.el)) ? own : floatPressed(t, e.clientX, e.clientY, e.altKey)
            const at = on && floatPlace(root, on.el)
            if (!at) return
            const select = () => editor.selectObject(at.pa, at.o)
            // (at the release Chromium may put a caret where the pointer is, beside a picture behind the text, whatever was
            // made of the press: the float is selected then)
            const released = (then: (u: MouseEvent) => void) => window.addEventListener('mouseup', then, { capture: true, once: true })
            const { clientX: x, clientY: y, detail } = e
            // behind the text: the press is one on the page, and a drag from it selects text. A click selects the object
            if (on.behind && e.button === 0 && !e.shiftKey) {
              if (detail === 1) released((u) => Math.abs(u.clientX - x) + Math.abs(u.clientY - y) < 4 && select())
              return
            }
            e.preventDefault()
            e.stopPropagation()
            root.focus({ preventScroll: true })
            if (e.shiftKey) return editor.extendTo(x, y)
            select()
            if (e.button === 0) released(select)
          }}
          onMouseDown={(e) => {
            const t = e.target as HTMLElement
            // the text of a note is selected from inside it only: Select all and a drag over the pages leave it out
            for (const x of pagesRef.current?.querySelectorAll('[data-pick]') ?? []) x.removeAttribute('data-pick')
            if (!isEditing) t.closest('.de-page-notes, .de-endnote')?.setAttribute('data-pick', '')
            if (!isEditing) return
            // a copy of a table's header rows on a following page shows them, the rows themselves are edited on the first
            if (t.closest('.de-head-copy')) return void e.preventDefault()
            // clicking a picture selects it (resize handles, image tools)
            const obj = t.tagName === 'IMG' || t.classList.contains('de-away') || t.closest('.de-pic') ? t.closest<HTMLElement>('[data-obj]') : null
            const pos = obj && pagesRef.current ? posFromDom(pagesRef.current, obj, 0) : null
            if (pos) {
              e.preventDefault()
              editor.selectObject(pos.pa, pos.o)
            }
          }}
          onMouseUp={() => {
            if (editor.painter) setTimeout(() => editor.applyPainter(), 0)
          }}
          onKeyDown={(e) => {
            // (the number of a note is a button: Enter on it is a click)
            if (e.key === 'Enter' && !(e.target as Element).closest('.de-note-back') && followNote(e.target as Element)) return void e.preventDefault()
            const name = e.key === 'Enter' ? anchorOf(e.target) : undefined
            if (name === undefined) return
            e.preventDefault()
            gotoAnchor(name)
          }}
          onClick={(e) => {
            const name = anchorOf(e.target)
            // (a press that selected text in the link is no click on it)
            if (name !== undefined && (getSel(e.currentTarget)?.isCollapsed ?? true)) gotoAnchor(name)
            if (getSel(e.currentTarget)?.isCollapsed ?? true) followNote(e.target as Element)
            if (!cm) return
            // a click on commented text shows its thread
            const ids = (e.target as HTMLElement).closest?.<HTMLElement>('[data-cm]')?.dataset.cm?.split(' ') ?? []
            const id = ids.find((x) => cmMarks.includes(x))
            if (id) cm.select(id, false)
            else if (cmState.active) cm.select(null)
          }}
          onContextMenu={(e) => {
            if (!isEditing) return
            e.preventDefault()
            const root = pagesRef.current
            const under = root && floatPressed(e.target as HTMLElement, e.clientX, e.clientY, true)
            setCtxMenu({ x: e.clientX, y: e.clientY, behind: under?.behind ? floatPlace(root!, under.el) : null })
          }}
        >
          {pages.map((p, i) =>
            (i < first || i > last) && !pinned.has(i) ? null : (
              <PageView
                key={i}
                places={places}
                names={names}
                index={i}
                count={pageCount}
                slice={p.all ?? p}
                blocks={allBlocks}
                notes={notesView}
                meta={shownMeta!}
                at={numbered[i]}
                styled={styled}
                noteNums={noteNums}
                section={sectionAt(i)}
                top={tops[i] - scrollOffset}
                left={leftOf(boxes[i])}
                height={pageHeights[i]}
                zoom={z}
                client={client}
                docStyle={docStyle}
                fontGen={fonts.gen}
                editing={isEditing}
                colResize={tracksOnly ? undefined : colResize}
                onHF={isEditing && done && !nativeOdt && !tracksOnly ? openHF : undefined}
                lines={st.lines}
                lineNos={lineNos?.[i]}
              />
            ),
          )}
          {skeleton > 0 && <div className="de-page-skeleton" contentEditable={false} style={{ top: acc - scrollOffset, left: leftOf(lastBox), width: lastBox.w * PX * z, height: lastBox.h * PX * z }} />}
        </div>
        {imgBox && (
          <div className="de-img-sel" style={selStyle(imgBox, img)}>
            {(tracksOnly || !img ? [] : HANDLES).map((d) => (
              <span key={d} className={`de-img-h de-img-${d}`} style={img?.rot ? { cursor: handleCursor(d, img.rot) } : undefined} onMouseDown={(e) => startResize(d, e)} />
            ))}
            {resizeRatio.current && (
              <span className="de-img-size">
                {Math.round(imgBox.w * resizeRatio.current)} × {Math.round(imgBox.h * resizeRatio.current)} pt
              </span>
            )}
          </div>
        )}
      </div>
      {outline && !headless && (
        <nav className="de-outline" aria-label={str.docx.outline}>
          <div className="de-outline-head" lang={langOf(str)}>
            <span>{str.docx.outlineHead}</span>
            <button type="button" className="de-tb" title={str.docx.closeOutline} aria-label={str.docx.closeOutline} onClick={() => setOutline(false)}>
              <Icon name="close" size={16} />
            </button>
          </div>
          {headings.length ? (
            headings.map((h, i) => (
              <button key={h.pa} type="button" className={i === activeHeading ? 'de-outline-item on' : 'de-outline-item'} style={{ paddingLeft: 10 + h.lvl * 14 }} onClick={() => gotoPa(h.pa)}>
                {h.text}
              </button>
            ))
          ) : (
            <div className="de-outline-empty" lang={langOf(str)}>{str.docx.outlineEmpty}</div>
          )}
        </nav>
      )}
      {find.open && (
        <FindBar
          query={find.q}
          index={find.idx}
          count={matches.length}
          more={moreMatches}
          editable={isEditing}
          onQuery={(q) => {
            dropJump()
            setFind((f) => ({ ...f, open: true, q, idx: 0, page: undefined }))
          }}
          onNav={(d) => matches.length && gotoMatch((find.idx + d + matches.length) % matches.length)}
          onFirst={() => gotoMatch(0)}
          onClose={closeFind}
          tick={find.tick}
          replace={find.replace}
          onUndo={(redo) => fromBar(() => (redo ? editor.redo() : editor.undo()))}
          onReplace={(text, all) => {
            if (!matches.length) return
            // (all: over the whole document, not only the matches shown. Those outside the text the editor changes stay,
            // and the user is told how many)
            const at = Math.min(find.idx, matches.length - 1)
            const list = all ? collectMatches(find.q, Infinity) : [matches[at]]
            // (a ruby is kept whole and written back as the file has it: neither its base nor its guide is changed here)
            const stays = (m: DocMatch) => !!m.out || !!m.ruby
            const can = list.filter((m) => !stays(m))
            if (all) fromBar(() => editor.replaceAll(can, text))
            else if (can.length) fromBar(() => replaceMatch(can[0], at, text))
            if (can.length === list.length) return
            // one that stays is passed over, while there is one left to replace; with none, Replace stays where it is
            const left = all ? [] : matches.filter((m) => !stays(m))
            if (left.length) gotoMatch((at + 1) % matches.length, true)
            setToast(str.docx.notReplaced(all ? list.length - can.length : left.length ? 1 : matches.length))
          }}
        />
      )}
      {isEditing && (
        <DocxToolbar
          editor={editor}
          styles={meta?.styles ?? []}
          onFind={() => openFind()}
          outline={outline}
          onOutline={headless ? undefined : () => setOutline((o) => !o)}
          painter={painter}
          onLink={askLink}
          image={imageActions}
          onParagraph={() => setParaDlg(editor.paraShape())}
          onPageSetup={done && !nativeOdt && !tracksOnly ? () => setPageDlg(true) : undefined}
          onHeaderFooter={done && !nativeOdt && !tracksOnly ? () => setHfDlg('header') : undefined}
          noTracking={nativeOdt}
          tracksOnly={tracksOnly}
          onNotice={setToast}
        />
      )}
      {!isEditing && done && !headless && (
        <button type="button" lang={langOf(str)} className={outline ? 'de-outline-toggle on' : 'de-outline-toggle'} title={str.docx.outline} onClick={() => setOutline((o) => !o)}>
          <Icon name="outline" />
        </button>
      )}
      {isEditing && pageDlg && <PageSetupDialog page={page} onClose={() => setPageDlg(false)} onOk={(set) => void editor.setPage(set).catch((e) => console.error('[office-engine] page setup failed', e))} />}
      {isEditing && paraDlg && <ParagraphDialog shape={paraDlg.shape} onClose={() => setParaDlg(null)} onOk={(set) => editor.setShape(paraDlg.paras, set)} />}
      {hfDlg && meta && (
        <HeaderFooterDialog done={!isEditing} meta={meta} focus={hfDlg} onClose={() => setHfDlg(null)} onOk={(set) => void editor.setHeaderFooter(set).catch((e) => console.error('[office-engine] header / footer change failed', e))} />
      )}
      {isEditing && ctxMenu && <ContextMenu x={ctxMenu.x} y={ctxMenu.y} items={ctxItems()} onClose={() => setCtxMenu(null)} />}
      {isEditing && prompt && <PromptDialog spec={prompt} onClose={() => setPrompt(null)} />}
      {toast && <Toast text={toast} onDone={() => setToast(null)} />}
      {cmMarks.length > 0 && <style>{markCss('.de-pages', cmMarks, cmState.active)}</style>}
      {!headless && <ZoomControl zoom={zoom} effective={z} onChange={setZoom} />}
      {/* the names of the document's parts, in the language of the interface: said of a part itself it would pass to
          the document's text in it. Outside the pages, so that they are no text of the document */}
      <div hidden lang={langOf(str)}>
        <span id={`${names}a`}>{str.docx.documentArea}</span>
        <span id={`${names}h`}>{str.headerFooter.kinds.header}</span>
        <span id={`${names}f`}>{str.headerFooter.kinds.footer}</span>
        {pages.map((_, i) =>
          (i < first || i > last) && !pinned.has(i) ? null : (
            <span key={i} id={`${names}p${i}`}>
              {str.docx.pageLabel(i + 1, pageCount, str.locale)}
            </span>
          ),
        )}
      </div>
      <Status text={status} onStatus={onStatus} />
    </div>
  )
}

interface PageViewProps {
  /** the start of the ids of the hidden names (none: a page drawn for print or the web, which has no names here) */
  names?: string
  index: number
  count: number
  slice: PageSlice
  blocks: Block[]
  meta: DocxMeta | null
  /** the page's number and kind, and the section it takes its setup and headers from */
  at: ViewPage
  styled: StyledPages
  noteNums?: NoteNumbers
  section: ViewSection
  top: number
  left: number
  height: number
  zoom: number
  client: DocumentClient
  docStyle: CSSProperties
  /** of `useDocFonts`: what is drawn is drawn again when a font arrives, whose lines are as high as it says */
  fontGen?: number
  editing: boolean
  /** for paper and the web page (see RenderCtx.web) */
  web?: boolean
  colResize?: RenderCtx['colResize']
  /** editing: a double click on the header / footer area edits it */
  onHF?: (k: HFKind) => void
  /** where the blocks' lines / rows are */
  lines: WeakMap<Block, Lines>
  /** where each list item of the body stands in its list (`listPlaces`) */
  places?: Map<ListMarker, ListPlace>
  /** the numbers of its lines, where its section numbers them */
  lineNos?: LineNo[]
  /** what its footnotes and endnotes are drawn from */
  notes?: PageNotesView
}

/** the blocks of a header or footer: measured and drawn by this alone, so that both are of one height */
const HFBlocks = ({ blocks, ctx }: { blocks: Block[]; ctx: RenderCtx }) =>
  blocks.map((b, i) => <BlockView key={i} block={b} ctx={ctx} {...spaceAround(b, beside(blocks, i, -1), beside(blocks, i, 1), ctx.addSpace)} frame={frameOf(blocks, i)} />)

/** a header or footer without what floats in it: that makes it no taller (a letterhead's picture behind the whole page) */
const unfloated = (blocks: Block[]): Block[] =>
  blocks.map((b) => {
    if (b.t === 'p') return b.runs.some((x) => 'fl' in x && x.fl) ? { ...b, runs: b.runs.filter((x) => !('fl' in x && x.fl)) } : b
    return b.t === 'tbl' ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: unfloated(c.blocks) })) })) } : b
  })

/** how far past the text a tab stop may be that text still stands at (read by `.de-p`): the margin, none beside a text column */
const pastCss = ({ box, cols }: ViewSection, { mr } = box) => ({ '--docx-past': `${cols > 1 ? 0 : mr}pt` }) as CSSProperties

function PageView({ index, count, slice, blocks, meta, at, styled, noteNums, section, top, left, height, zoom, client, docStyle, fontGen, editing, web, colResize, onHF, lines, lineNos, places, names, notes }: PageViewProps) {
  const str = useStrings()
  const { number, sectionPages, docPages } = at
  const avail = slice.area?.avail ?? section.avail
  const page = (number % 2 === 0 && section.evenBox) || section.box
  // (its header and footer stand by its own margins, not by those of a section a continuous break brings onto it)
  const own = sidesOf(section.page, number)
  const hfPad = `0 ${own.mr}pt 0 ${own.ml}pt`
  // (a tall header or footer moves the text)
  const { mt, mb } = slice.area ?? page
  const fmt = section.sx?.pgFmt
  const noteIds = notes?.ids
  const ctx = useMemo<RenderCtx>(() => {
    // (the count, and a section's, once every page is known; 1 until then, as while loading a document of one section)
    const field = (kind: 'PAGE' | 'NUMPAGES', instr: string | undefined) =>
      kind === 'PAGE' ? pageNumber(number, numFormat(instr, fmt)) : pageNumber((count && (isSectionPages(instr) ? sectionPages : docPages)) || 1, numFormat(instr, undefined))
    return { client, page: index, pages: count, field, measuring: false, editable: editing, addSpace: meta?.addSpace, sz: meta?.sz, font: meta?.font, web, colResize: editing ? colResize : undefined, t: str, noteId: web ? undefined : noteIds, notes: !web && !editing && !!notes, float: 'body', inLine: !!section.widths }
  }, [client, index, count, number, sectionPages, docPages, fmt, editing, meta?.addSpace, meta?.sz, meta?.font, !!section.widths, web, colResize, str, noteIds, !!notes, fontGen])
  const noteCtx = useMemo<RenderCtx>(() => ({ ...ctx, editable: false, edge: true, colResize: undefined, noteId: undefined, notes: false, float: undefined }), [ctx])
  // (headers and footers are on every page: no headings and no ids of theirs)
  const hfCtx = useMemo<RenderCtx>(() => ({ ...ctx, editable: false, web: false, edge: true, float: 'hf' }), [ctx])
  // the section's first page's, even pages' (when the file has different odd and even ones) or default ones
  const { header: headerPart, footer: footerPart, hk, fk, editHeader, editFooter } = pageHF(meta ?? undefined, { hfKind: at.hfKind, refs: section.hf })
  const where: PageAt = { page: number, fmt, pages: (count && docPages) || 1, sectionPages: (count && sectionPages) || 1, section: at.sec + 1, styled: (id, last) => styledOn(styled, index, id, last) }
  const header = headerPart && pageBlocks(headerPart, where)
  const footer = footerPart && pageBlocks(footerPart, where)
  // a double click edits only a part it shows: another section's cannot be changed here
  const onHeader = onHF && editHeader ? () => onHF(hk) : undefined
  const onFooter = onHF && editFooter ? () => onHF(fk) : undefined
  // each column's blocks; a block split across pages (or columns) shows the lines / rows it has here
  const endsAt = notes?.state.footnotes?.ends
  const columns = columnsOf(slice).map((c, k) => {
    const width = section.widths?.[k] ?? section.width
    const items: ReactNode[] = []
    /** the blocks of the endnote being gathered */
    let endnote: { key: string; first: boolean; items: ReactNode[] } | undefined
    const closeEndnote = () => {
      if (!endnote) return
      const { key, first, items: of } = endnote
      const dom = domKey(key)
      const label = notes!.state.view(key, notes!.numbers)?.label ?? ''
      items.push(
        <div key={`end:${key}`} className="de-endnote" contentEditable={false} role="doc-endnote" aria-label={str.docx.endnote(label)} id={first ? `${notes!.ids}note-${dom}` : undefined} data-endnote={key.slice(key.indexOf(':') + 1)} tabIndex={-1}>
          {of}
        </div>,
      )
      endnote = undefined
    }
    for (let i = c.start; i < c.end; i++) {
      const b = blocks[i]
      const piece = pieceOf(c, i)
      let { from, to }: { from?: number; to?: number } = piece
      const { fromRow, toRow } = piece
      let head: number | undefined
      let height: number | undefined
      const cutAt = fromRow || toRow ? `:${fromRow ? JSON.stringify(fromRow.cur) : ''}:${toRow ? JSON.stringify(toRow.cur) : ''}` : ''
      // (what of its strips is beside the lines shown here, before `from` and `to` are told as characters)
      const linesAt = slice.wraps?.[i] === undefined ? undefined : lines.get(b)
      // (at the top of a page or column it may stand without the space above it)
      const bare = from ? 0 : (slice.bare?.[i] ?? 0)
      const strips = linesAt && partStrips(slice.wraps![i], from ? linesAt.ys[from] : bare, endBefore(linesAt, to ?? linesAt.ys.length - 1) - 0.5)
      if (b.t === 'tbl' && (from || to !== undefined || fromRow)) head = from ? headOf(lines.get(b), avail) : undefined
      else if (b.t === 'p' && (from || to !== undefined)) {
        // lines [from, to): the characters they hold, the height they take
        const l = lines.get(b)
        const a = from ? l?.at?.[from] : 0
        const z = to !== undefined ? l?.at?.[to] : undefined
        if (!l || a === undefined || (to !== undefined && z === undefined)) {
          // where its lines start is being read (before this is painted): the place is kept
          items.push(<div key={`${i}:wait:${from}:${to}`} style={{ height: l ? endBefore(l, to ?? l.ys.length - 1) - (from ? l.ys[from] : bare) : 0 }} />)
          continue
        }
        if (to !== undefined) height = endBefore(l, to) - (from ? l.ys[from] : bare)
        from = a
        to = z
      } else from = to = undefined
      // (an endnote's block: after the body, below a separator of their own)
      const note = endsAt !== undefined && i >= endsAt ? notes!.state.endOf.get(b) : undefined
      if (note !== endnote?.key) closeEndnote()
      if (note !== undefined) {
        if (i === endsAt && !from) items.push(<div key="endsep" className="de-note-sep" contentEditable={false} aria-hidden style={{ height: notes!.state.footnotes!.sep }} />)
        endnote ??= { key: note, first: !from && notes!.state.endOf.get(blocks[i - 1]) !== note, items: [] }
      }
      ;(endnote?.items ?? items).push(
        <BlockView
          // a part that starts or ends elsewhere is a new element (the caret is put back in it)
          key={`${i}:${b.t === 'p' ? (b.ver ?? 0) : 0}:${from ?? ''}:${to ?? ''}${cutAt}`}
          block={noteNums && note === undefined ? numberedBlock(b, noteNums) : b}
          // (an endnote is text of the body in the PDF: its floats stand where they do there)
          ctx={ctxIn(note === undefined ? ctx : { ...noteCtx, noteBack: domKey(note), float: 'body' }, width)}
          pa={note === undefined && (editable(b) || b.t === 'tbl') ? String(i) : undefined}
          {...spaceAround(b, beside(blocks, i, -1), beside(blocks, i, 1), ctx.addSpace)}
          {...(bare ? { above: 0 } : {})}
          flat={note === undefined && flatEnd(blocks, i, meta?.modern)}
          gone={gone(blocks, i)}
          frame={frameOf(blocks, i)}
          from={from || undefined}
          to={to}
          head={head}
          fromRow={fromRow}
          toRow={toRow}
          units={fromRow || toRow ? lines.get(b)?.rows : undefined}
          height={height}
          place={placeOf(places, b)}
          strips={strips}
          stand={slice.stand?.[i]}
          down={slice.down?.[i]}
        />,
      )
    }
    closeEndnote()
    return items
  })
  const cols = columnsIn(page)
  const nCols = cols.length
  // (the text of a section that has it in the middle or at the bottom of the page)
  const drop = dropOf(section.sx, height / zoom - (mt + mb) * PX - slice.used - (slice.notesH ?? 0))
  const bodyTop = drop > 0 ? `calc(${mt}pt + ${drop}px)` : `${mt}pt`
  const box = borderBox(section.sx, at, page)
  const pb = section.sx?.borders
  const half = (w: number | undefined) => (w ?? 0) / 2
  return (
    <div className="de-page" style={{ top, left, width: page.w * PX * zoom, height, background: cssColor(meta?.back) }} data-page={index + 1} {...(web ? {} : { role: 'group', 'aria-labelledby': `${names}p${index}` })}>
      <div className="de-page-inner de-doc" data-setup={JSON.stringify({ w: page.w, h: page.h, ml: page.ml, mr: page.mr, mt: page.mt, mb: page.mb, even: !!page.mirror && number % 2 === 0 })} style={{ ...docStyle, '--docx-past': `${own.mr}pt`, width: `${page.w}pt`, height: height / zoom, zoom } as CSSProperties}>
        {onHeader && <div className="de-hf-zone" lang={langOf(str)} contentEditable={false} title={str.docx.editHeader} style={{ top: 0, height: `${mt}pt` }} onDoubleClick={onHeader} />}
        {onFooter && <div className="de-hf-zone" lang={langOf(str)} contentEditable={false} title={str.docx.editFooter} style={{ bottom: 0, height: `${mb}pt` }} onDoubleClick={onFooter} />}
        {header && (
          <div className="de-hf" {...(web ? {} : { role: 'group', 'aria-labelledby': `${names}h` })} contentEditable={editing ? false : undefined} style={{ top: `${page.header}pt`, padding: hfPad }} onDoubleClick={onHeader}>
            <HFBlocks blocks={header} ctx={ctxIn(hfCtx, page.w - own.ml - own.mr)} />
          </div>
        )}
        {box && pb && (
          <div
            className="de-page-lines"
            contentEditable={false}
            style={{
              left: `${box[0] - half(pb.left?.w)}pt`, top: `${box[1] - half(pb.top?.w)}pt`, width: `${box[2] - box[0] + half(pb.left?.w) + half(pb.right?.w)}pt`, height: `${box[3] - box[1] + half(pb.top?.w) + half(pb.bottom?.w)}pt`,
              ...pageLines(pb),
            }}
          />
        )}
        {!!lineNos?.length && (
          <div className="de-line-nos" contentEditable={false} aria-hidden style={{ top: bodyTop }}>
            {lineNos.map(({ col, y, h, n, size }) => {
              // (as pseudo text: neither copied nor found; on the line of the text, which is at the foot of a high one)
              const high = `min(${h}px, ${size ? `${2.5 * size}px` : '2.5em'})`
              return <span key={`${col}:${n}:${y}`} data-n={n} style={{ top: `calc(${y + h}px - ${high})`, lineHeight: high, ...(size ? { transform: `translateY(calc(${size}px * 0.34 - 0.34em))` } : {}), right: `calc(100% - ${page.ml + cols[Math.min(col, nCols - 1)].x - lineNumberGap(section.sx?.lineNumbers ?? { by: 1, first: 1, restart: 'newPage' }, nCols)}pt)` }} />
            })}
          </div>
        )}
        <div
          className={nCols > 1 ? 'de-page-body de-page-cols' : 'de-page-body'}
          style={{ position: 'absolute', top: bodyTop, left: `${page.ml}pt`, width: `${page.w - page.ml - page.mr}pt`, ...pastCss(section, page), ...(nCols > 1 ? { display: 'flex' } : {}) }}
        >
          {nCols > 1
            ? columns.map((items, c) => {
                const { x, w } = cols[Math.min(c, nCols - 1)]
                const gap = c && c < nCols ? x - cols[c - 1].x - cols[c - 1].w : 0
                return (
                  <div key={c} className={page.colSep && c ? 'de-page-col de-col-sep' : 'de-page-col'} style={{ width: `${w}pt`, flex: 'none', ...(gap ? { marginLeft: `${gap}pt`, '--docx-col-gap': `${gap / 2}pt` } : {}) } as CSSProperties}>
                    {items}
                  </div>
                )
              })
            : columns[0]}
        </div>
        {notes &&
          // (each column's under it)
          cols.map((c, k) => {
            const own = slice.notes?.filter((n) => (n.col ?? 0) === k)
            return !!own?.length && <PageFoot key={k} notes={own} view={notes} ctx={ctxIn(noteCtx, c.w)} style={{ bottom: `${mb}pt`, left: `${page.ml + c.x}pt`, width: `${c.w}pt`, ...pastCss(section, page) }} />
          })}
        {footer && (
          <div className="de-hf" {...(web ? {} : { role: 'group', 'aria-labelledby': `${names}f` })} contentEditable={editing ? false : undefined} style={{ bottom: `${page.footer}pt`, padding: hfPad }} onDoubleClick={onFooter}>
            <HFBlocks blocks={footer} ctx={ctxIn(hfCtx, page.w - own.ml - own.mr)} />
          </div>
        )}
      </div>
    </div>
  )
}
