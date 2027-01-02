import { cloneElement, Fragment, useCallback, useEffect, useId, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type CSSProperties, type MutableRefObject, type ReactElement, type ReactNode, type RefObject } from 'react'
import { boxSize, CellBox } from './checkbox'
import type { ChartSheetInfo, ColInfo, SheetInfo, BookName, BookOp, CellDetail, CellFormat, CellLink, CellValidation, ClipCell, CellInput, CellOut, CondRun, FilterValues, FindMatch, FindOptions, FmtBlock, FmtPatch, ListValues, FrozenPanes, LinkHeld, Merge, Range, RangeStats, Region, SheetFilter, SheetOp, SheetProgress, WorkbookMeta, XlsxClip, TextFollows, XlsxEditResult, PastedSheetCell } from '../../core/xlsx/types'
import { condDecor, hasBorders, ICON_ROOM, lookAt, lookCss, looksOf, type Looks } from './cond'
import { RANGE_LINES, ARRAY_MERGE, ARRAY_PART, ARRAY_SORT, COPY_LARGE, COPY_LONG, extentOf, HIDDEN_BELOW, HIDDEN_MERGE, HIDDEN_PASTE, INSERT_KEPT, LIMIT_MESSAGE, LINK_PART, LINKS_FULL, MAX_JOINED, MAX_LINK, PIVOT_PART, PIVOT_WHOLE, TABLE_FILTER, TABLE_HEADER, TABLE_MERGE, TABLE_OVERLAP, FAULT_MESSAGE } from '../../core/xlsx/types'
import { carriedCopy, copiedBlock, copiedCells, cutAfter, cutEdited, noteChange, cutFrom, movedCells, parseTsv, pasteCopy, pasteCut, pendingCut, shiftedClip, tsvCell, type CopyChanges, type PendingCut } from '../../core/xlsx/clip'
import type { TotalAt } from '../../core/xlsx/totals'
import { colName, MAX_ROWS, T_BOOL, T_DATE, T_NUM, T_STR } from '../../core/xlsx/workbook'
import { isoToSerial } from '../../core/xlsx/formula/dates'
import { bandsOf, overlaps, within, without } from '../../core/xlsx/areas'
import { closeFormula, followTyped, formulaContext, isBookName, isFormula, rangeText, suggestWords, type FormulaContext, type Suggestion } from '../../core/xlsx/formula/assist'
import { translateFormula } from '../../core/xlsx/formula'
import { argSlot, commonFunctions, functionInfo } from '../../core/xlsx/formula/catalog'
import { MAX_COL, MAX_ROW } from '../../core/xlsx/formula/types'
import type { DocumentClient } from '../../core/worker/client'
import { getPeers, publishLocal, subscribePeers, getLocalHistory, subscribeLocalHistory, getLocalWaits } from '../../collab/hosts'
import { TOO_LARGE } from '../../collab/protocol'
import { claimFocus, isTextEntry, useForceUpdate, useSize } from '../common/hooks'
import { Finder, type FindState } from './finder'
import { useLongScroll } from '../docx/longscroll'
import { useFileOps, useViewer, useSelectAll } from '../common/Slots'
import { useViewCommands, type FormatCommand, type TextFormat } from '../controller'
import { cellFormat, cellPatch, marksAfter } from '../edit/format'
import { Status } from '../common/Status'
import { ZoomControl } from '../common/ZoomControl'
import { ContextMenu, type MenuItem } from '../common/ContextMenu'
import { ConfirmDialog, PromptDialog, Toast, type PromptSpec } from '../common/Dialog'
import { FindBar } from '../docx/FindBar'
import { XlsxToolbar, type MergeMode } from './XlsxToolbar'
import { FilterCard, FILTER_CARD_W } from './FilterCard'
import { Btn, Icon } from '../edit/Toolbar'
import { sheetNameFault } from '../../core/names'
import { findLinks, openHref, safeHref, typedHref, type TextLink } from '../../core/url'
import { useLocale } from '../common/locale'
import { formatValue, isDateFormat, type ShownSigns } from '../../core/xlsx/numfmt'
import { serialFrom1900, shownSigns } from '../../core/xlsx/typed-date'
import { numberText, percentText } from '../../core/number-input'
import { isPercentFormat } from '../../core/xlsx/numfmt'
import { seriesNames } from '../../core/xlsx/series'
import { dateEditText, dateOrderOf, readDateTime } from '../../core/xlsx/typed-date'
import { Axis } from './axis'
import { ListCard, ValidationDialog } from './Validation'
import { BLACK_INK, hexToRgb, WHITE_INK } from '../../core/color'
import { noteFunctions, recentFunctions } from './recent'
import { LIST_REFUSED, LIST_SOURCE_BAD } from '../../core/xlsx/validation'
import { outlineAlong, outlineLevels, outlineSides, type FoldAsked } from './outline-margin'
import type { SheetOutline } from '../../core/xlsx/outline'
import { chartPrintable, ChartSheetView } from './ChartSheetView'
import { CELL_TOO_LONG } from '../../core/xlsx/limits'
import { drawingBox, drawingEl, drawingExtent, useSheetDrawings, type ShownDrawing } from './drawings'
import { hidesCells } from './over-cells'
import { sparklineEl, useSheetSparklines } from './sparklines'
import { photoTurn } from '../edit/picture'
import { fitsItsBox, NoteCard, NoteOnSheet, NoteSaid, shownNotes, useNoteBoxes, useResting, type ShownNote } from './Notes'
import { fitCell, fontPx, forgetWidths } from './fit'
import { useEditBox } from './editbox'
import { indentOf, tiltsOut, widenedColumn } from '../../core/xlsx/fit'
import { edgeBorder, facingBorder, lineOf, parseBorder, type BorderLine, type Side } from '../../core/xlsx/borders'
import { leanBy, leanOf, tiltOf } from '../../core/xlsx/slant'
import { MergeIndex } from '../../core/xlsx/merge-index'
import { filteredRow, inRuns } from '../../core/xlsx/filtered'
import { ownColor } from '../../core/xlsx/styles'
import { boxState, boxedHeight, cellAlign, cellPads, type CellPads, crossedColumns, fills, fillTimes, firstFrom, mergedSpans, readsRtl, shrinkBy, spreadPitch, textPlace, textRoom, textStart } from '../../core/xlsx/textrun'
import { addArea, addressed, addsRange, areasOf, filledNow, heldAfter, inPlace, linesOf, ofAreas, onColumns, peerRanges, runAfter, takeOut, withoutDeleted, type Area, type CellsHeld, type Filled, type Selection } from './selection'
import { PlaceBlocks } from './blocks'
import { borderLines, paneSide, rowIndex, samePanes, useAriaSelected, type Line, type Pane } from './layers'
import { nextCell } from './walk'
import { isUnlocked, nextUnlocked } from './unlocked'
import { lineWidth, runCss } from './measure'
import { useDocFonts } from '../common/fonts'
import { copyHtml, copyIdOf, holdsCopy, htmlToTsv, laterCopy, newCopyId, readClipboard, readTable, sameText, SHORT_DATE, type CopiedCell, type CopyOnClipboard, type LaterCopy } from './html'
import { MAX_FIT_ROW, cellAsks, cellFit, fittedHeight, fontRowHeight, oneLine, oneLineAt, shownText } from '../../core/xlsx/rowfit'
import { fontOf, forgetHeights, rotatedHeight, textWidth, wrapHeight, wrapHeights, type Wrapped } from './measure'
import { sheetPaper, sheetPrintable } from './print'
import { FormatCellsDialog } from './FormatCellsDialog'
import { leaned, rotated, tilted } from './turned'
import { useCommentsCtl, useCommentsState, type CommentsCtl, type PendingComment, type PlacedThread } from '../comments/Comments'
import { commentKeys } from '../comments/CommentsPanel'
import type { CommentThread } from '../../core/comments'
import { cssColor, cssPaint } from '../../core/color'
import { PeersAt } from '../PeersAt'
import { dict } from '../../core/dict'
import { flushSync } from 'react-dom'
import type { SetOptions, TableEnd, UnlockedRows } from '../../core/xlsx/types'
import { enterGathered, Held, type Gathered, type GridNow, type Pick, type RowOutcome, type Turn } from './held'
import { formatCount, formatNumber, langOf, useStrings } from '../strings'
import { cmd, isApple, keyOf, repeatKey, shortcut } from '../common/keys'
import { byKeyboard, leaveSurface, returnToDocument, WayOut } from '../common/focus'
import { useRoving } from '../common/roving'
import { Repeat } from '../edit/repeat'
import { sheetCommand } from './sheet-keys'
import { docOf, sizeObserver, winOf } from '../common/dom'

const BLOCK = 128
/** a stretch of rows over fewer blocks than this is read whole, the hidden ones with it */
const WHOLE_SPAN = 32
/** the height of the column headings */
const HEAD_H = 22
const MAX_SCROLL_PX = 12_000_000
/** a drag held past an edge of the grid scrolls the sheet this often (ms), by this many pixels at most */
const EDGE_SCROLL_MS = 40
const EDGE_SCROLL_MAX = 60
/** rows above and below the view fitted to their text with it, at least: they scroll in at their height */
const FIT_MARGIN = 20
/** rows of a pasted text looked at for numbers their column is too narrow for */
const PASTED_ROWS = 20_000
const NO_CELLS: CellOut[] = []

/** a cached block whose rows changed in the worker: to read again (see `stale`) */
function outdate(b: CachedBlock | undefined) {
  if (!b) return
  b.complete = false
  b.stale = true
}

/**
 * What was read of a sheet, after an edit that changed its layout: shown until it is read again, each cell where the
 * edit put it (`by`: the rows or columns it put in or took out; `emptied`: the row before them stayed, without its
 * cells). Cleared, the sheet would blink at every row put in, column widened and row hidden.
 */
function carried(blocks: Map<number, CachedBlock>, by?: { axis: 'row' | 'col'; at: number; n: number }, emptied?: boolean): Map<number, CachedBlock> {
  for (const b of blocks.values()) outdate(b)
  if (!by) return new Map(blocks)
  const to = (i: number) => runAfter(i, i, by.at, by.n)?.[0]
  const out = new Map<number, CachedBlock>()
  if (by.axis === 'col') {
    // (a long sheet that was scrolled through has a million cells here: those before the column are left as they are)
    const cellsAfter = (cells: CellOut[]) => {
      const out: CellOut[] = []
      for (const cell of cells) {
        const c = cell[0] < by.at ? cell[0] : to(cell[0])
        if (c === cell[0]) out.push(cell)
        else if (c !== undefined) {
          const moved = cell.slice() as CellOut
          moved[0] = c
          out.push(moved)
        }
      }
      return out
    }
    const runsAfter = (runs: CondRun[]) => runs.flatMap(([c0, c1, look]): CondRun[] => {
      const run = runAfter(c0, c1, by.at, by.n)
      return run ? [[...run, look]] : []
    })
    const each = <T,>(rows: Map<number, T>, fn: (x: T) => T) => new Map(Array.from(rows, ([r, x]) => [r, fn(x)]))
    for (const [k, b] of blocks) out.set(k, { ...b, rows: each(b.rows, cellsAfter), drawn: b.drawn && each(b.drawn, cellsAfter), cf: b.cf && each(b.cf, runsAfter) })
    return out
  }
  for (const b of blocks.values()) {
    const put = (r: number, into: (x: CachedBlock, r: number) => void) => {
      const now = to(r)
      if (now === undefined) return
      const k = Math.floor(now / BLOCK)
      if (!out.has(k)) out.set(k, { ...b, rows: new Map(), drawn: new Map(), own: new Map(), fixed: new Set(), cf: new Map() })
      into(out.get(k)!, now)
    }
    const kept = (r: number, cells: CellOut[]) => (emptied && r === by.at - 1 ? [] : cells)
    for (const [r, cells] of b.rows) put(r, (x, now) => x.rows.set(now, kept(r, cells)))
    for (const [r, cells] of b.drawn ?? []) put(r, (x, now) => x.drawn!.set(now, kept(r, cells)))
    for (const [r, style] of b.own) put(r, (x, now) => x.own.set(now, style))
    for (const r of b.fixed) put(r, (x, now) => x.fixed.add(now))
    for (const [r, runs] of b.cf ?? []) put(r, (x, now) => x.cf!.set(now, runs))
  }
  return out
}

const showsFormulas = (s: { formulas?: boolean; savedFormulas: boolean }) => s.formulas ?? s.savedFormulas
/**
 * what several ranges have of their formats: what they differ in is left out, a line at a time of their lines (a range of
 * one row has none inside it to differ in, nor one of one column); protected where any says so
 */
function sharedFormat(formats: CellFormat[], ranges: Range[]): CellFormat {
  const [first] = formats
  const same = (values: unknown[]) => values.every((v) => JSON.stringify(v) === JSON.stringify(values[0]))
  const out = Object.fromEntries(Object.entries(first).filter(([k]) => same(formats.map((f) => f[k as keyof CellFormat])))) as CellFormat
  const lines = RANGE_LINES.flatMap((k) => {
    const there = formats.filter((_, i) => (k !== 'insideH' || ranges[i].r1 > ranges[i].r0) && (k !== 'insideV' || ranges[i].c1 > ranges[i].c0))
    const values = there.map((f) => f.lines[k])
    return values.length && values[0] !== undefined && same(values) ? [[k, values[0]] as const] : []
  })
  return { ...out, lines: Object.fromEntries(lines), ...(formats.some((f) => f.sheetProtected) ? { sheetProtected: true } : {}) }
}
const colScale = (s: { formulas?: boolean; savedFormulas: boolean }) => (showsFormulas(s) ? 2 : 1)

interface CachedBlock {
  rows: Map<number, CellOut[]>
  /** `RowOut.drawn`, by row, where the block was read with the sheet showing formulas */
  drawn?: Map<number, CellOut[]>
  /** the format (style index) of the rows that have one of their own */
  own: Map<number, number>
  /** the rows that are not fitted to their text (`RowOut.fixed`) */
  fixed: Set<number>
  /** what the conditional formats make of the places of its rows */
  cf?: Looks
  /** `BlockOut.setRows` */
  setRows?: boolean
  complete: boolean
  rowsAt: number
  /**
   * edited since it was read: its rows are read again, and shown as they were until they are back. Not as nothing:
   * the cells would blink, and the format of the cell in hand would be that of an empty place for a moment (in the
   * toolbar, and in a host's controls).
   */
  stale?: boolean
}

class SheetState {
  /** the zoom the sheet was saved at, and the one the user has set for it since (kept while the document is open) */
  savedZoom = 1
  zoom?: number
  /** whether the file has the sheet show its formulas, and what the user has set since (of the view alone, as the zoom) */
  savedFormulas = false
  formulas?: boolean
  headings = true
  rtl = false
  /** its grouped rows and columns (null: none; undefined: not read yet) */
  outline?: SheetOutline | null
  /** how often its rows and columns were laid out anew, and how often when `outline` was read: it is read again after each, the one read before shown until then */
  layouts = 0
  outlineAt = -1
  rows = 0
  cols = 0
  done = false
  /** its rows are read from the file by pages (see `extentOf`) */
  paged = false
  error?: string
  header = false
  rowAxis = new Axis(20)
  /** the heights the file gives rows; `rowAxis` has over them those of rows fitted to their text */
  rowBase = new Map<number, number>()
  /** `rowAxis`, once a row of it was fitted */
  fitted?: Axis
  /** the height each row's cells need, by the cells as read; `needsFor`: what else it was found from */
  needs = new WeakMap<CellOut[], number>()
  needsFor: unknown[] = []
  colAxis = new Axis(64)
  /** the columns whose width is a guess for a text (`ColInfo.fit`), and the widths they were given for it */
  fits: ColInfo[] = []
  widened = new Map<number, number>()
  merges: Merge[] = []
  /** the sheet's filter: its cells, the columns with a criterion */
  filter: SheetFilter | null = null
  /** the cells of the filters of its tables */
  tableFilters: Merge[] = []
  tableEnds: TableEnd[] = []
  /** a protected sheet: the cells that can be typed in */
  unlocked?: UnlockedRows[]
  /** the count of edits (`edits`) they are of */
  unlockedAt = 0
  /** the columns that have a format of their own: [first, last, style index] */
  colStyles: [number, number, number][] = []
  frozen: FrozenPanes = { rows: 0, cols: 0 }
  gridLines = true
  /** the sheet has conditional formats (`BlockOut.cond`); some of them give borders */
  cond = false
  condBorders = false
  /** the sheet's default row height was set by hand (`BlockOut.setRows`; kept while the blocks are read again) */
  setRows = false
  blocks = new Map<number, CachedBlock>()
  inflight = new Set<number>()
  /** how many edits changed rows here: a block asked for before one holds the rows of before it */
  edits = 0
  /** the rows the view asked for since the last edit (what it shows, and a margin) */
  asked?: [number, number]
  /** the widths (px) columns were given to show the numbers typed in them: still theirs to grow, until the user sets one */
  autoW = new Map<number, number>()
  /** view state kept while another sheet is shown */
  sel?: Selection
  scrollPos?: { x: number; y: number }
  /** a cell to select and scroll to (a comment shown from the panel), or with `to` the range from it to there; gone once the grid did it */
  goto?: { r: number; c: number; to?: { r: number; c: number }; more?: Range[] }

  /** the frozen panes: what is above or before them is out of view */
  freeze(f: FrozenPanes = this.frozen) {
    this.frozen = f
    this.rowAxis.skip = f.top ?? 0
    this.colAxis.skip = f.left ?? 0
  }
}

/** the columns of a sheet that have a format of their own (`<col style>`) */
function colStylesOf(cols: SheetProgress['colInfo']): [number, number, number][] {
  const out: [number, number, number][] = []
  for (const ci of cols ?? []) {
    const st = Number(ci.x?.style ?? 0)
    if (st > 0) out.push([ci.min, ci.max, st])
  }
  return out
}

/**
 * The blocks to read for the rows r0..r1. Of a long stretch, only those with a row that shows, and those of its two
 * ends: rows hidden by the hundred thousand between two that show would be more blocks than are kept, each read again
 * as soon as it is thrown out. (What is wanted of a hidden row, the text of a merged cell, is asked for by itself.)
 */
function blocksOf(axis: Axis, r0: number, r1: number): number[] {
  const first = Math.floor(r0 / BLOCK)
  const last = Math.floor(r1 / BLOCK)
  if (last - first < WHOLE_SPAN) return Array.from({ length: Math.max(0, last - first + 1) }, (_, i) => first + i)
  const out = [first]
  for (let r = axis.next((first + 1) * BLOCK); r < last * BLOCK; r = axis.next((out[out.length - 1] + 1) * BLOCK)) out.push(Math.floor(r / BLOCK))
  out.push(last)
  return out
}

/** whether a format shows in a cell that holds nothing: a fill, a border */
function shows(css: unknown): boolean {
  if (!css || typeof css !== 'object') return false
  for (const k in css as object) if (k.startsWith('background') || k.startsWith('border')) return true
  return false
}

/**
 * How many of the `n` frozen rows / columns are shown as such: those that fit in most of the view. A pane frozen
 * past it leaves nothing to scroll (the rest of the sheet could not be reached), and a file may freeze a million
 * rows: every one of them would be read and drawn.
 */
function frozenShown(axis: Axis, n: number, view: number): number {
  if (!(n > 0)) return 0
  const room = view * 0.75
  const first = axis.skip
  let k = first
  while (k < n && k - first < 4096 && axis.pos(k + 1) <= room) k++
  return k > first ? k : 0
}

/** the threads on cells of sheet `path` (not resolved, or the current one), by cell key */
function commentCells(cm: CommentsCtl | null, path: string | undefined, active: string | null): Map<number, string> {
  const out = new Map<number, string>()
  if (!cm || !path) return out
  for (const t of cm.threads()) {
    const a = t.root.at
    if (!a || !('sheet' in a) || a.sheet !== path || (t.root.done && t.root.id !== active)) continue
    if (!out.has(a.r * 16384 + a.c)) out.set(a.r * 16384 + a.c, t.root.id)
  }
  return out
}

/** the shown sheet nearest to place `at` of `sheets`, the one before it first */
function shownNear(sheets: WorkbookMeta['sheets'], at: number): number {
  at = Math.max(0, Math.min(at, sheets.length - 1))
  const shown = (i: number) => !!sheets[i] && !sheets[i].hidden
  for (let d = 0; d < sheets.length; d++) {
    if (shown(at - d)) return at - d
    if (shown(at + d)) return at + d
  }
  return at
}

/**
 * The cells copied or cut, where they are now: they are marked, and a cut moves them when pasted (`pending` null:
 * forgotten, and the paste of a cut is that of a copy). `cells`: what a paste of them as a copy writes; `later`:
 * the changes made to the workbook since `cells` was read (`bringUp`). One object for a clip and the copies made of it: what changes while a paste is
 * on its way is not lost. `sent`: edits of cells sent since and not answered yet, which will forget them. `whole`: taken
 * by a column or row head, so not grown to the merged cells it crosses.
 */
type ClipFrom = { pending: PendingCut | null; cells: PendingCut | null; later: CopyChanges; version: number; now?: { version: number; cells: PendingCut }; sent: number; whole?: boolean; escaped?: boolean }

/**
 * `from.now`: the cells of a copy brought up to the changes made since. They are carried into them when they are
 * pasted, not as they are made: a long column copied would otherwise hold up every row inserted from then on. Where
 * that takes more than a moment it is done in turns, the page going on between them: then a promise of it.
 */
function bringUp(from: ClipFrom): Promise<void> | undefined {
  if (from.now?.version === from.version) return
  const version = from.version
  const turns = carriedCopy(from.cells!, [...from.later.list])
  const turn = (ms: number) => {
    for (const end = performance.now() + ms; performance.now() < end; ) {
      const next = turns.next()
      if (next.done) return (from.now = { version, cells: next.value })
    }
  }
  if (turn(50)) return
  return new Promise((done, failed) => {
    const go = () => {
      try {
        if (turn(30)) done()
        else setTimeout(go)
      } catch (e) {
        failed(e)
      }
    }
    setTimeout(go)
  })
}

/**
 * The last copy or cut (of any sheet of the workbook), there from the moment of the key: `data` once the worker has
 * read the cells (`ready`; still null after that: the copy failed, and there is none).
 */
interface Clip extends CopyOnClipboard {
  data: XlsxClip | null
  ready: Promise<unknown>
  cut: boolean
  from: ClipFrom
  /** the cells selected when it was made */
  range: Range
}

/** the operations that change the look of a sheet or where its rows and columns are, and write no cell: a cut goes on */
/** the commands that move cells: in a room they are applied only once the hub has ordered them */
const SHIFTS = new Set<SheetOp['op']>(['insertRows', 'deleteRows', 'insertCols', 'deleteCols'])
const CELLS_KEPT = new Set<SheetOp['op']>(['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'hideRows', 'hideCols', 'outline', 'gridlines', 'colWidth', 'widen', 'rowHeight', 'rowHeights', 'freeze', 'filter', 'filterBy'])

/** how long a key waits for an edit on its way, see `afterEdits` */
const EDIT_WAIT = 15_000

/** folding an outline is no edit: it leaves the last command to be repeated (not Freeze, Gridlines or a filter, after which F4 does nothing) */
const VIEW_OPS = new Set<SheetOp['op']>(['outline'])

/** where a command is done again (see repeat.ts): the grid as it is then, with its selection */
interface SheetNow {
  fmt(patch: FmtPatch): unknown
  clearRange(): void
  rowsOp(k: string): void
  merge(mode: MergeMode): unknown
  sortBy(desc: boolean): unknown
  fillFrom(dir: 'down' | 'right'): void
  sizePicked(axis: 'col' | 'row', px: number): void
}

/**
 * Something under way that says where the selection goes only when its answer is here: a key that reads the cells
 * before it moves (Ctrl+Arrow, End), an Undo or a Redo. What is typed, pressed, copied or clicked meanwhile is kept,
 * and done after it, in order: each on what the ones before it left.
 *
 * It waits for what this machine answers by itself, never for the network: a change the room has to order first is not
 * waited for (`localAnswer`). And what is kept always has somebody to do it: the grid, or, the grid gone, the workbook
 * (`handOver`).
 */
interface Walk {
  queue: Gathered[]
  /** how many are under way: nothing kept is done while there is one */
  busy: number
  /** those that are Undos and Redos, which are not to be given up */
  steps: number
  /** the grid was left with something typed for where this was going: entered there from here (`held.ts`) */
  gone?: Held
  /** an Undo is showing another sheet: the grid of that one goes on with what is kept */
  moving?: boolean
}

class XlsxStore {
  walk: Walk | null = null
  /** by the sheet's place in the list now (what the worker's calls take): moved along when the list changes */
  sheets = new Map<number, SheetState>()
  /**
   * The sheets as listed last, each with the id it keeps while it is listed: what the view holds a sheet by, as its
   * place in the list moves when sheets are added, moved or deleted. Not its part path alone: a new sheet may be
   * given the path of a deleted one.
   */
  private listed: { path: string; id: string }[] = []
  private born = 0
  /** the id of the sheet shown (the grid that asked for something may be gone when the answer comes) */
  shown = ''
  /** what the next sheet grid does as it mounts: true, it takes the keyboard; 'name', its Name box does; 'left', nothing */
  focusGrid: boolean | 'name' | 'left' = false
  /** a table's new row is awaited: what is done meanwhile is its (`held.ts`) */
  held: Held | null = null
  /** rows the user went away from, with something still to enter: a save waits for them */
  leaving = new Set<Held>()
  /** the shown grid's: it is known what became of the row it waits for (set as it renders) */
  grid: (h: Held) => void = () => {}
  /** the view's: enters what was gathered for a row the user has gone away from */
  away: (h: Held) => void = (h) => h.close()

  know(h: Held, outcome: RowOutcome) {
    if (h.outcome || (!h.ended && this.held !== h)) return
    h.know(outcome)
    if (h.ended) this.away(h)
    else this.grid(h)
  }

  /** the last command, for F4: the workbook's, so that it is done again on another sheet too */
  readonly lastCommand = new Repeat<SheetNow>()
  /** Undos and Redos asked and not answered: until then the history is not known */
  taking = 0

  release(h: Held) {
    if (this.held === h) this.held = null
    h.close()
    this.emit()
  }

  /** something done waits for a row and is nowhere else: it would be lost with the document */
  get waiting(): boolean {
    return !!this.held?.queue.length || [...this.leaving].some((h) => h.queue.length > 0)
  }

  /** the user has gone elsewhere: the row still comes, and what was gathered for it is entered there */
  detach(resume?: { r: number; c: number }) {
    const h = this.held
    if (!h) return
    this.held = null
    h.ended = true
    h.resume = resume
    this.leave(h)
    if (h.outcome) this.away(h)
  }
  /** `h` is no grid's any more: a save waits until what it has is entered */
  leave(h: Held) {
    this.leaving.add(h)
    void h.done.then(() => {
      this.leaving.delete(h)
      this.emit()
    })
  }
  /** the signs cells are shown with (`shownSigns`): those of the viewer's locale */
  signs?: ShownSigns
  /** cells are shown with `signs` from here on: what was read with others is read again */
  showWith(signs: ShownSigns | undefined) {
    if (JSON.stringify(signs) === JSON.stringify(this.signs)) return
    this.signs = signs
    for (const s of this.sheets.values()) {
      s.edits++
      for (const b of s.blocks.values()) outdate(b)
    }
  }

  /** edit results applied (here or a collaborator's): charts read their cells again */
  edits = 0
  /** edits that undo / redo can still take back (counted here: the worker's history says nothing until asked) */
  private standaloneHistory = { undo: 0, redo: 0 }
  get history() { return getLocalHistory(this.client) ?? this.standaloneHistory }
  set history(history: { undo: number; redo: number }) {
    if (!getLocalHistory(this.client)) this.standaloneHistory = history
  }
  private listeners = new Set<() => void>()
  /** how many times the view was told of a change: what it drew from the store is drawn again when this moves on */
  revision = 0
  private editListeners = new Set<() => void>()
  private off: () => void

  constructor(private client: DocumentClient) {
    this.relist((client.info.xlsx as WorkbookMeta).sheets)
    const offs = [
      subscribeLocalHistory(client, () => {
        this.standaloneHistory = { undo: 0, redo: 0 }
        this.emit()
      }),
      client.on('xlsx:progress', (p) => this.onProgress(p)),
      // edits of collaborators (src/collab)
      client.on('collab:xlsx', (res) => this.applied(res, client.info.xlsx as WorkbookMeta)),
    ]
    this.off = () => offs.forEach((f) => f())
  }

  subscribe(fn: () => void) {
    this.listeners.add(fn)
    return () => {
      this.listeners.delete(fn)
    }
  }

  onEdit(fn: () => void) {
    this.editListeners.add(fn)
    return () => { this.editListeners.delete(fn) }
  }

  edited() {
    for (const fn of this.editListeners) fn()
    this.emit()
  }

  emit() {
    this.revision++
    for (const fn of this.listeners) fn()
  }

  /** the id of the sheet at place `i` */
  idOf(i: number): string {
    return this.listed[i]?.id ?? ''
  }

  /** where the sheet `id` is now: -1 when it was deleted */
  indexOf(id: string): number {
    return this.listed.findIndex((x) => x.id === id)
  }

  /** the list of sheets changed: what is held of a sheet (its selection, its scroll position…) goes where the sheet went */
  private relist(sheets: WorkbookMeta['sheets']) {
    const was = this.listed
    const ids = new Map(was.map((x) => [x.path, x.id]))
    this.listed = sheets.map((x) => ({ path: x.path, id: ids.get(x.path) ?? `${++this.born}:${x.path}` }))
    const states = new Map<number, SheetState>()
    for (const [i, s] of this.sheets) {
      const j = was[i] ? this.indexOf(was[i].id) : -1
      if (j < 0) continue
      states.set(j, s)
      // its cells are read again (formulas may name what changed), shown as they were meanwhile; what was asked by the
      // old place answers into the maps dropped here
      s.edits++
      for (const b of s.blocks.values()) outdate(b)
      s.blocks = new Map(s.blocks)
      s.inflight = new Set()
      s.asked = undefined
      if (!s.done) this.load(j, s)
    }
    this.sheets = states
  }

  /** Show formulas, on or off, for a sheet: its cells are read again, its columns drawn twice as wide or as they are */
  toggleFormulas(sheet: number) {
    const s = this.sheet(sheet)
    s.formulas = !showsFormulas(s)
    s.colAxis.scale = colScale(s)
    s.edits++
    for (const b of s.blocks.values()) outdate(b)
    this.emit()
  }

  /** the user's zoom of a sheet: of the view alone, the file keeps its own */
  /** the tabs whose color was read or is being read, by their parts' paths (where the workbook did not bring them) */
  colored = new Set<string>()
  /** what was read of them, by path: put on the list of sheets again when an edit replaces it */
  tabColors = new Map<string, string>()

  private colorTab(sheet: number, color: string | null) {
    const meta = this.client.info.xlsx as WorkbookMeta
    const path = meta.sheets[sheet]?.path
    if (!path) return
    this.colored.add(path)
    if (color) this.tabColors.set(path, color)
  }

  zoomTo(sheet: number, zoom: number) {
    this.sheet(sheet).zoom = zoom
    this.emit()
  }

  sheet(i: number): SheetState {
    let s = this.sheets.get(i)
    if (!s) {
      s = new SheetState()
      this.sheets.set(i, s)
      this.load(i, s)
    }
    return s
  }

  private load(i: number, s: SheetState) {
    this.client.call('xlsx.load', i).catch((e) => {
      s.error = (e as Error).message
      s.done = true
      this.emit()
    })
  }

  private onProgress(p: SheetProgress) {
    const s = this.sheet(p.sheet)
    if (p.defaultRowH !== undefined && !s.header) {
      s.header = true
      s.rowAxis = new Axis(p.defaultRowH || 20, p.zeroHeight ? 0 : undefined)
      s.colAxis.def = p.defaultColW || 64
      for (const ci of p.colInfo ?? []) s.colAxis.setRange(ci.min, ci.max, ci.w)
      s.colStyles = colStylesOf(p.colInfo)
      s.fits = p.colInfo?.filter((ci) => ci.fit !== undefined && ci.w > 0) ?? []
      s.freeze(p.frozen)
      s.gridLines = p.gridLines ?? true
      s.savedZoom = p.zoom ?? 1
      s.savedFormulas = p.showFormulas ?? false
      s.colAxis.scale = colScale(s)
      s.headings = p.headings ?? true
      s.rtl = p.rtl ?? false
    }
    if (p.tabColor !== undefined) this.colorTab(p.sheet, p.tabColor)
    for (const [r, px] of p.rowSizes) {
      s.rowAxis.set(r, px)
      s.rowBase.set(r, px)
    }
    // values computed after the sheet was read: its rows are fetched again, and the charts read their cells again
    if (p.recalc) {
      s.edits++
      for (const b of s.blocks.values()) outdate(b)
      this.edits++
    }
    if (p.recalc || p.restyled) this.restyle(p.restyled ? s : undefined)
    s.rows = Math.max(s.rows, p.rows)
    s.cols = Math.max(s.cols, p.cols)
    if (p.merges) s.merges = p.merges
    if (p.filter !== undefined) s.filter = p.filter
    if (p.tableFilters) s.tableFilters = p.tableFilters
    if (p.tableEnds) s.tableEnds = p.tableEnds
    if (p.unlocked) [s.unlocked, s.unlockedAt] = [p.unlocked, s.edits]
    if (p.error) s.error = p.error
    s.paged = !!p.paged
    s.done = p.done
    this.emit()
  }

  ensure(sheet: number, r0: number, r1: number) {
    const s = this.sheet(sheet)
    s.asked = [Math.min(r0, s.asked?.[0] ?? r0), Math.max(r1, s.asked?.[1] ?? r1)]
    if (!s.header && !s.done) return
    for (const b of blocksOf(s.rowAxis, r0, r1)) {
      const cached = s.blocks.get(b)
      if (s.inflight.has(b)) continue
      if (cached && !cached.stale && (cached.complete || (cached.rowsAt === s.rows && !s.done))) continue
      if (b * BLOCK > s.rows && !s.done && cached && !cached.stale) continue
      const { blocks, inflight } = s
      inflight.add(b)
      const rowsAt = s.rows
      const edits = s.edits
      this.client
        .call('xlsx.block', sheet, b * BLOCK, (b + 1) * BLOCK, false, this.signs, showsFormulas(s))
        .then((res) => {
          const rows = new Map<number, CellOut[]>()
          const own = new Map<number, number>()
          const fixed = new Set<number>()
          const drawn = new Map<number, CellOut[]>()
          for (const r of res.rows) {
            rows.set(r.r, r.cells)
            if (r.drawn) drawn.set(r.r, r.drawn)
            if (r.fixed) fixed.add(r.r)
            if (r.s) own.set(r.r, r.s)
          }
          // (asked before an edit that came meanwhile: these are the rows of before it, to read once more)
          const old = edits !== s.edits
          const cf = looksOf(res.rows)
          if (res.cond) s.cond = true
          s.setRows = !!res.setRows
          s.condBorders ||= hasBorders(cf)
          blocks.set(b, { rows, drawn, own, fixed, cf, setRows: res.setRows, complete: res.complete && !old, rowsAt, ...(old ? { stale: true } : {}) })
          if (blocks.size > 400) {
            const firstKey = blocks.keys().next().value as number
            blocks.delete(firstKey)
          }
        })
        .catch(() => {})
        .finally(() => {
          inflight.delete(b)
          this.emit()
        })
    }
  }

  /** drop cached rows so they are fetched again (after edits) */
  invalidate(sheet: number, r0: number, r1: number) {
    const s = this.sheet(sheet)
    s.edits++
    for (let b = Math.floor(r0 / BLOCK); b <= Math.floor(r1 / BLOCK); b++) outdate(s.blocks.get(b))
    // (a range of whole columns reaches the last row of the sheet, not of what there is)
    if (r0 > 0 || r1 !== MAX_ROW) s.rows = Math.max(s.rows, r1 + 1)
    // the rows the view asked for are read again now, not after it has drawn once more with the old ones
    const asked = s.asked
    s.asked = undefined
    if (asked && asked[0] <= r1 && asked[1] >= r0) this.ensure(sheet, Math.max(r0, asked[0]), Math.min(r1, asked[1]))
    this.emit()
  }

  /**
   * An edit may change the look of any cell of a sheet with conditional formats (the largest of a range, a value now
   * there twice, a formula of a rule that reads another sheet): what is kept of such sheets is read again, shown as it
   * is meanwhile. `also`: a sheet that has just got them.
   */
  private restyle(also?: SheetState) {
    for (const s of this.sheets.values()) {
      if (!s.cond && s !== also) continue
      s.edits++
      for (const b of s.blocks.values()) outdate(b)
    }
  }

  /** told of the circular references an action of this user left without a value */
  onCircles?: (res: XlsxEditResult) => void

  /** applies an edit result: new styles, layout, sheet list + refetch of touched rows */
  applied(res: XlsxEditResult | null, meta: WorkbookMeta) {
    if (!res) return
    // (several operations made as one: each moves what the one before left)
    for (const one of res.earlier ?? []) this.applied(one, meta)
    // (circular references: said to the one whose action it was, not for what others did or for an edit made again)
    if ((res.circular || res.uncomputed || res.staleTables) && !res.remote && !res.rebased) this.onCircles?.(res)
    // cells copied or cut go through what someone else changed in a room, and what changed no cell (the list of sheets,
    // a width, rows put in, also by Undo); an edit of cells made here forgets them
    const from = this.clip?.from
    const { relocated, renamed, sheets, remote, undone } = res
    for (const watch of this.watching) watch(res)
    // (`rebased`: an edit made again around a collaborator's, which moves nothing anew)
    if (!res.rebased) for (const h of this.holding.keys()) this.moved(h, h.cells && (h.place && relocated?.kind !== 'shift' ? h.cells : heldAfter(h.cells, res, meta.sheets[this.indexOf(h.sheet)]?.path)))
    if (remote) for (const w of this.waitingPastes) if (w.theirs(res)) w.stale = true
    if (from?.cells && !res.rebased && noteChange(from.later, { res: { relocated, renamed, sheets, remote, undone }, sheets: meta.sheets })) from.version++
    if (from?.pending && !res.rebased) {
      if (res.remote || res.imported || res.sheets || res.sheetwide) from.pending = cutEdited(from.pending, res, meta.sheets)
      else if (res !== this.kept) from.pending = null
      if (!from.pending?.at) from.pending = null
    }
    this.edits++
    for (const st of res.styles ?? []) {
      meta.styles[st.index] = st.css
      meta.formats[st.index] = st.format
      if (st.local) (meta.local ??= {})[st.index] = st.local
    }
    if (res.sheets) {
      meta.sheets = res.sheets
      meta.chartSheets = res.chartSheets
      // (the path of a part that is gone may be given to a later sheet)
      const paths = new Set([...res.sheets, ...(res.chartSheets ?? [])].map((x) => x.path))
      for (const p of this.colored) if (!paths.has(p)) this.colored.delete(p)
      for (const p of this.tabColors.keys()) if (!paths.has(p)) this.tabColors.delete(p)
      this.relist(res.sheets)
      for (const h of this.holding.keys()) if (this.indexOf(h.sheet) < 0) this.moved(h)
      this.emit()
      return
    }
    this.restyle()
    for (const i of res.recalc ?? []) {
      const x = this.sheets.get(i)
      if (!x) continue
      x.edits++
      for (const b of x.blocks.values()) outdate(b)
    }
    for (const other of res.tablesAlso ?? []) {
      const x = this.sheet(other.sheet)
      if (other.tableFilters) x.tableFilters = other.tableFilters
      if (other.tableEnds) x.tableEnds = other.tableEnds
    }
    const s = this.sheet(res.sheet)
    if (res.layout) {
      const l = res.layout
      s.layouts++
      s.rowAxis = new Axis(l.defaultRowH || s.rowAxis.def, l.zeroHeight ? 0 : undefined)
      s.colAxis = new Axis(l.defaultColW || s.colAxis.def)
      for (const ci of l.colInfo ?? []) s.colAxis.setRange(ci.min, ci.max, ci.w)
      s.colAxis.scale = colScale(s)
      s.colStyles = colStylesOf(l.colInfo)
      s.fits = l.colInfo?.filter((ci) => ci.fit !== undefined && ci.w > 0) ?? []
      for (const [r, px] of l.rowSizes) s.rowAxis.set(r, px)
      s.rowBase = new Map(l.rowSizes)
      s.merges = l.merges ?? []
      if (l.filter !== undefined) s.filter = l.filter
      if (l.tableFilters) s.tableFilters = l.tableFilters
      if (l.tableEnds) s.tableEnds = l.tableEnds
      s.freeze(l.frozen)
      if (l.gridLines !== undefined) s.gridLines = l.gridLines
      s.rows = l.rows
      s.cols = l.cols
      s.edits++
      // (what was asked before it answers with the rows as they were: into the maps dropped here)
      const shift = relocated?.kind === 'shift' && relocated.sheet === meta.sheets[res.sheet]?.path ? relocated : undefined
      s.blocks = carried(s.blocks, shift, res.keptRow)
      s.inflight = new Set()
      s.asked = undefined
      this.emit()
      return
    }
    // (a formula filled cells past the last row / column: the grid reaches them)
    if (res.grown) {
      s.rows = Math.max(s.rows, res.grown.rows)
      s.cols = Math.max(s.cols, res.grown.cols)
    }
    // (a range of whole rows reaches the last column of the sheet, not of what there is)
    if (res.range.c1 < 16383) s.cols = Math.max(s.cols, res.range.c1 + 1)
    this.invalidate(res.sheet, ...(res.rows ?? ([res.range.r0, res.range.r1] as const)))
  }

  row(sheet: number, r: number): CellOut[] | undefined {
    return this.sheets.get(sheet)?.blocks.get(Math.floor(r / BLOCK))?.rows.get(r)
  }

  /** the cells of a row as the grid draws them: its values, or its formulas where the sheet shows those */
  drawnRow(sheet: number, r: number): CellOut[] | undefined {
    const s = this.sheets.get(sheet)
    const block = s?.blocks.get(Math.floor(r / BLOCK))
    return (s && showsFormulas(s) ? block?.drawn?.get(r) : undefined) ?? block?.rows.get(r)
  }

  /** what the conditional formats make of a place */
  look(sheet: number, r: number, c: number) {
    return lookAt(this.sheets.get(sheet)?.blocks.get(Math.floor(r / BLOCK))?.cf?.get(r), c)
  }

  /**
   * The format (style index) a place without a cell shows: its row's own, else its column's (0: none). What a
   * whole row / column / sheet was formatted with, without a cell for every place.
   */
  placeStyle(sheet: number, r: number, c: number): number {
    const s = this.sheets.get(sheet)
    if (!s) return 0
    const own = s.blocks.get(Math.floor(r / BLOCK))?.own.get(r)
    if (own) return own
    for (const [min, max, st] of s.colStyles) if (min <= c && c <= max) return st
    return 0
  }

  /** whether the rows r0..r1 are here as the worker has them now (not being read, none missing) */
  loaded(sheet: number, r0: number, r1: number): boolean {
    const s = this.sheets.get(sheet)
    if (!s || !s.done) return false
    for (let b = Math.floor(r0 / BLOCK); b <= Math.floor(r1 / BLOCK); b++) if (s.inflight.has(b) || !s.blocks.get(b)?.complete) return false
    return true
  }

  /**
   * The cells copied or cut last. A paste of a clipboard that still holds them (`holdsCopy`) pastes them (values,
   * formulas, formats) instead of its text.
   */
  clip: Clip | null = null
  /**
   * Pastes that wait: for their copy to be read, for edits on their way, for the cells copied to be brought up to date.
   * `stale`: the sheet was edited since, what they would write over (any edit made here counts; one by someone else in
   * a room when it meets the cells they are for, `theirs`). `cancelled`: given up with Escape.
   */
  waitingPastes = new Set<{ stale: boolean; cancelled: boolean; theirs: (res: XlsxEditResult) => boolean }>()
  /** the last of them, until it is made or given up: a copy made meanwhile is read after it */
  pasting: Promise<unknown> | null = null
  /** the last edit sent to the worker, on whatever sheet (a save waits for it) */
  lastRun: { current: Promise<unknown> } = { current: Promise.resolve() }
  /** gives up the pastes that wait: whether there was one */
  giveUpPastes(): boolean {
    let any = false
    for (const w of this.waitingPastes) {
      any ||= !w.cancelled
      w.cancelled = true
    }
    return any
  }
  /** says a message, whichever sheet is shown (set by the workbook as it renders) */
  say: (text: string | null) => void = () => {}
  /** one of them is being made: what it sends is no edit made while the others wait */
  resuming = false
  /** the results of what those sent */
  ofPaste = new WeakSet<XlsxEditResult>()
  /** told of every result: where the cells of a copy are that waits to be read */
  watching = new Set<(res: XlsxEditResult) => void>()
  /** the cells something is asked for, and who is told when none is left */
  private holding = new Map<CellsHeld, (() => void) | undefined>()
  /** keeps `h` where its cells are, whoever moves them, until `letGo`; `gone`: none of them is left (or it is not known where) */
  hold(h: CellsHeld, gone?: () => void): CellsHeld {
    this.holding.set(h, gone)
    return h
  }
  letGo(h: CellsHeld) {
    this.holding.delete(h)
  }
  private moved(h: CellsHeld, cells?: Range[]) {
    h.cells = cells
    if (cells) return
    const gone = this.holding.get(h)
    this.holding.delete(h)
    gone?.()
  }
  /** how many edits of cells or sheets have been sent */
  sent = 0
  /** whether the view edits now (set by the workbook as it renders) */
  editable = true
  private edit() {
    this.sent++
    if (!this.resuming) for (const w of this.waitingPastes) w.stale = true
  }
  /** the result of an edit that does not forget the cells copied: their paste, the columns widened after it */
  kept: XlsxEditResult | null = null
  /**
   * Sends an edit after which cells cut are cut no longer. That is known of the edit, not seen in its answer: one that
   * makes a table grow says as much of the sheet as a column's width does. (Those cut after it was sent stay so.)
   */
  async forgets(p: Promise<XlsxEditResult | null>): Promise<XlsxEditResult | null> {
    this.edit()
    const from = this.clip?.from
    if (!from) return p
    from.sent++
    const res = await p.catch((e) => {
      from.sent--
      throw e
    })
    if (res) from.pending = null
    else from.sent--
    return res
  }

  /** edits sent and not answered yet that may take the cells cut elsewhere: their paste waits to hear where they are */
  carrying = new Set<Promise<unknown>>()

  /** sends such an edit: `p`, until what it did is `applied` */
  async carry<T>(p: Promise<T>): Promise<T> {
    this.edit()
    this.carrying.add(p)
    try {
      return await p
    } finally {
      this.carrying.delete(p)
    }
  }

  dispose() {
    this.off()
    this.listeners.clear()
  }
}

const stores = new WeakMap<DocumentClient, XlsxStore>()
function storeFor(client: DocumentClient) {
  let s = stores.get(client)
  if (!s) stores.set(client, (s = new XlsxStore(client)))
  return s
}

export interface XlsxViewProps {
  client: DocumentClient
  onStatus?: (s: string) => void
  initialSheet?: number
}

/** what was gathered for a table's new row that no grid waits for any more */
async function enterAway(store: XlsxStore, client: DocumentClient, meta: WorkbookMeta, h: Held, notEntered: (text: string) => void, say: (text: string) => void, notUndone: () => void) {
  /** says what would have been entered, cell by cell */
  const lost = async () => {
    const texts: string[] = []
    await enterGathered(h.queue.splice(0), h.from, undefined, async (cells) => void texts.push(...cells.map((x) => x.input)))
    const text = texts.join(' ').trim()
    if (text) notEntered(text)
  }
  try {
    const index = store.indexOf(h.sheet)
    // (what was typed for a place that does not come is written nowhere else)
    if (h.outcome === 'refused' || index < 0) return await lost()
    const added = typeof h.outcome === 'object' ? h.outcome.added : undefined
    const end = store.sheet(index).tableEnds.find((x) => x.table === h.table.name)
    const table = added === undefined ? undefined : { name: h.table.name, c0: end?.c0 ?? h.table.c0, c1: end?.c ?? h.table.c1 }
    const at = h.resume ?? (table ? { r: added!, c: table.c0 } : { r: h.from.r, c: h.from.c + 1 })
    await enterGathered(h.queue.splice(0), at, table, async (cells, addRow) => {
      const sheet = store.indexOf(h.sheet)
      if (sheet < 0) return void notEntered(cells.map((x) => x.input).join(' '))
      try {
        const res = await store.forgets(
          cells.length ? client.call('xlsx.set', sheet, cells, { ...h.options, validate: true, ...(addRow ? { addRow } : {}) }) : client.call('xlsx.addRow', sheet, addRow!),
        )
        store.applied(res, meta)
        store.lastCommand.forget()
        if (res?.history) store.history = res.history
        store.edited()
        return res?.addedRow
      } catch (e) {
        say((e as Error).message)
        notEntered(cells.map((x) => x.input).join(' '))
        return undefined
      }
    }, notUndone, async ({ copy, later }, r, c) => {
      try {
        const data = await client.call('xlsx.copy', store.indexOf(h.sheet), { r0: r, c0: c, r1: r, c1: c }, copy, store.signs)
        await later.write(data.text, undefined, store.signs)
      } catch (e) {
        later.drop()
        say((e as Error).message)
      }
    })
  } finally {
    h.close()
  }
}

/** how many tabs' colors are read together, where the file comes by ranges */
const TABS_AT_ONCE = 4

/** the tabs, in the file's order: the sheets that show, the chart sheets among them */
function tabsOf(meta: WorkbookMeta): (SheetInfo | ChartSheetInfo)[] {
  const charts = meta.chartSheets?.filter((c) => !c.hidden) ?? []
  const at = (i: number) => charts.filter((c) => Math.min(c.before, meta.sheets.length) === i)
  return [...meta.sheets.flatMap((s, i) => [...at(i), ...(s.hidden ? [] : [s])]), ...at(meta.sheets.length)]
}

/** a tab of the color the file gives it: filled with it, a line of it under the selected one; its name in black or white, whichever reads */
function tabLook(color: string | undefined): { className: string; style?: CSSProperties } {
  if (!color) return { className: 'de-tab' }
  const [r, g, b] = hexToRgb(color).map((v) => (v <= 10 ? v / 3294.6 : ((v / 255 + 0.055) / 1.055) ** 2.4))
  // (WCAG's relative luminance: under this, white has the higher contrast)
  const ink = 0.2126 * r + 0.7152 * g + 0.0722 * b < 0.179 ? WHITE_INK : BLACK_INK
  return { className: 'de-tab de-tab-colored', style: { '--xlsx-tab': color, '--xlsx-tab-ink': ink } as CSSProperties }
}

/**
 * Whether a command that every copy of a room has to apply in the same order (rows, columns, sheets, a file imported)
 * cannot be given now: the room is not connected, and the command would wait without a word while what is typed next
 * goes into cells that will have moved. Said.
 */
function unlinked(client: DocumentClient, say: (text: string) => void, text: string) {
  if (!client.link || client.link.live()) return false
  say(text)
  return true
}

/** The row under the grid: the sheets' tabs and the selection's figures, which have a line of their own in a narrow viewer. */
function TabBar({ hidden, children }: { hidden: boolean; children: ReactNode }) {
  const [ref, size] = useSize<HTMLDivElement>()
  // What the tabs take side by side, for the part of the row they keep (`--xlsx-tabs-need` in styles.css). Each tab is
  // watched, whose width the row has no say in: a new name, another font. Set before the browser paints.
  const watch = useRef<{ ro: ResizeObserver; tabs: Set<Element>; measure: () => void } | null>(null)
  useLayoutEffect(() => {
    const row = ref.current?.querySelector('.de-tabs')
    if (!row) return
    if (!watch.current) {
      const measure = () => {
        const css = getComputedStyle(row)
        const own = [...row.children].map((t) => t.getBoundingClientRect().width)
        const need = own.reduce((sum, w) => sum + w, 0) + (own.length - 1) * (parseFloat(css.columnGap) || 0) + parseFloat(css.paddingLeft) + parseFloat(css.paddingRight)
        ref.current?.style.setProperty('--xlsx-tabs-need', `${Math.ceil(need)}px`)
      }
      watch.current = { ro: sizeObserver(row, measure), tabs: new Set(), measure }
    }
    const { ro, tabs, measure } = watch.current
    const now = new Set(row.children)
    const gone = [...tabs].filter((t) => !now.has(t))
    for (const t of gone) (tabs.delete(t), ro.unobserve(t))
    for (const t of now) if (!tabs.has(t)) (tabs.add(t), ro.observe(t))
    // (the observer says nothing of a tab that went when no other changes its width)
    if (gone.length) measure()
  })
  useEffect(
    () => () => {
      watch.current?.ro.disconnect()
      watch.current = null
    },
    [],
  )
  return (
    <div ref={ref} className={size.w > 0 && size.w < 640 ? 'de-tab-bar de-tab-bar-narrow' : 'de-tab-bar'} hidden={hidden}>
      {children}
    </div>
  )
}

export function XlsxView({ client, onStatus, initialSheet }: XlsxViewProps) {
  const meta = client.info.xlsx as WorkbookMeta
  const visible = meta.sheets.filter((s) => !s.hidden)
  const store = useMemo(() => storeFor(client), [client])
  // cells are shown with the signs they are typed with (set before the grid asks for its rows)
  const viewLocale = useLocale()
  store.showWith(useMemo(() => shownSigns(viewLocale), [viewLocale]))
  // (where the host says, else the sheet the file was saved on, else the first one shown)
  const [first] = useState(() => Math.min(initialSheet ?? (meta.active !== undefined && meta.sheets[meta.active] && !meta.sheets[meta.active].hidden ? meta.active : undefined) ?? visible[0]?.index ?? 0, meta.sheets.length - 1))
  /** the open sheet, by its id: a collaborator's sheets added, moved or deleted leave the reader on it */
  const [active, setActive] = useState(() => store.idOf(first))
  const lastAt = useRef(first)
  let cur = store.indexOf(active)
  // (deleted: on to its neighbour, as after deleting it here)
  if (cur < 0) cur = shownNear(meta.sheets, lastAt.current - 1)
  lastAt.current = cur
  const curId = store.idOf(cur)
  if (curId !== active) setActive(curId)
  store.shown = curId
  /** the chart sheet shown in place of the sheet, by the path of its part */
  const [chartPath, setChartPath] = useState(() => (initialSheet === undefined ? meta.activeChart : undefined))
  const chartSheet = meta.chartSheets?.find((c) => c.path === chartPath && !c.hidden)
  // (a chart sheet has no cells: the text of the sheet selected before is not offered in its place)
  const onChart = !!chartSheet
  const { setNoText } = useViewer()
  useEffect(() => {
    if (!onChart) return
    setNoText(true)
    return () => setNoText(false)
  }, [onChart, setNoText])
  /** opens the sheet at place `i` */
  const show = (i: number) => {
    setChartPath(undefined)
    setActive((store.shown = store.idOf(i)))
  }
  const [, bump] = useForceUpdate()
  useEffect(() => store.subscribe(bump), [store, bump])
  const state = store.sheet(cur)
  const str = useStrings()
  const n = (v: number) => formatCount(str, v)
  /** a sum or an average of cells without a number format (15 significant digits: no noise of binary fractions) */
  const figure = (v: number) => formatNumber(str, Number(v.toPrecision(15)), { useGrouping: true, maximumFractionDigits: 6 })

  const status = state.error
    ? str.common.error(state.error)
    : `${str.xlsx.status(state.rows, state.cols, str.locale)}${state.done ? '' : str.xlsx.statusLoading}${state.rows > MAX_ROWS ? str.xlsx.overLimit(MAX_ROWS, str.locale) : ''}`

  const viewer = useViewer()
  // The workbook owns completion publication even when the grid that began the edit changed sheets.
  // Layout cleanup removes this listener before a replacement document can receive late dirty state.
  useLayoutEffect(() => store.onEdit(() => viewer.setDirty(true)), [store, viewer.setDirty])
  store.away = (h) => void enterAway(store, client, meta, h, (text) => setNote(str.xlsx.notEntered(text)), setNote, () => setNote(str.xlsx.notUndone))
  /** a cell is being typed in (set as this renders) */
  const typingIn = useRef(false)
  /** the shown grid's: writes the cell being typed in and waits for its last edit (set by the grid as it renders) */
  const flushGrid = useRef<(keepTyped?: boolean) => Promise<void>>(() => Promise.resolve())
  useFileOps({
    // a save or an export that does not blur the cell being typed in (the host's own, through the controller, at any time): it is written first
    flush: (keepTyped) => flushGrid.current(keepTyped),
    paper: chartSheet ? undefined : (pdf, title, signal) => sheetPaper(client, store.indexOf(curId), pdf, title, str, store.signs, signal, showsFormulas(store.sheet(cur))),
    printable: () => (chartSheet ? chartPrintable(client, chartSheet) : sheetPrintable(client, () => store.indexOf(curId), store.sheet(cur), meta, str, store.signs)),
    text: (format) => client.call('xlsx.text', cur, format, undefined, store.signs),
    stats: () => {
      const s = store.sheet(cur)
      return [
        [str.xlsx.sheets, `${n(meta.sheets.length)}${meta.sheets.some((x) => x.hidden) ? str.xlsx.hiddenSheets(meta.sheets.filter((x) => x.hidden).length, str.locale) : ''}`],
        [str.xlsx.currentSheet, chartSheet?.name ?? meta.sheets[cur]?.name ?? ''],
        [str.xlsx.usedRange, `${str.xlsx.usedRangeValue(s.rows, s.cols, str.locale)}${s.done ? '' : str.xlsx.usedRangeLoading}`],
      ]
    },
    importText: async (file, name) => {
      const sep = /\.(tsv|tab)$/i.test((file as File).name ?? '') ? '\t' : undefined
      // the worker streams the file into the new sheet, like a sheet's XML (a million rows is fine); in a shared session
      // the others are sent its cells, and this answers once they are in
      // The sheet is shown once, as soon as it is in the list (by its path: the one it was put after may be gone, and so
      // may it), but not to somebody who is typing in a cell by then: what comes next would go into another sheet.
      if (unlinked(client, store.say, str.xlsx.offlineStructure)) return
      let shown = false
      const reveal = (res: XlsxEditResult) => {
        const at = shown || !res.added ? -1 : meta.sheets.findIndex((x) => x.path === res.added)
        if (at < 0) return
        shown = true
        if (!typingIn.current) show(at)
      }
      const off = client.on('collab:xlsx', (res) => !res.remote && reveal(res))
      try {
        // (the importer reads the file, and in a room sends its cells: their own order of day and month will do)
        const res = await client.call('xlsx.import', cur, file, { name, sep, dateOrder: client.dateOrder ?? dateOrderOf(viewLocale) })
        store.applied(res, meta)
        store.lastCommand.forget()
        historyCleared()
        viewer.setDirty(true)
        reveal(res)
      } finally {
        off()
      }
    },
  })
  // a sheet added, copied, deleted, moved or renamed clears the worker's undo history (hidden or shown, it does not)
  const historyCleared = () => {
    store.history = { undo: 0, redo: 0 }
    viewer.ctl?.update({ canUndo: false, canRedo: false })
  }
  // (the sheet a rename, a menu or a question is about, by id: the list may change while it is open)
  const [renaming, setRenaming] = useState<string | null>(null)
  /** a message about a sheet action (a name refused or changed) */
  const [note, setNote] = useState<string | null>(null)
  /** a message of the shown grid's, or of one since gone (a copy or a paste done with after another sheet is shown) */
  const [said, setSaid] = useState<string | null>(null)
  store.say = setSaid
  store.editable = viewer.editable
  /** circular references the last action left without a value */
  const [circles, setCircles] = useState<string | null>(null)
  useEffect(() => {
    store.onCircles = (res) => {
      const sheets = res.sheets ?? meta.sheets
      const list = (cells: NonNullable<XlsxEditResult['circular']>) => cells.map((x) => `${x.sheet === res.sheet ? '' : `${sheets[x.sheet]?.name}!`}${colName(x.c)}${x.r + 1}`).join(', ')
      setCircles([res.circular && str.xlsx.circular(list(res.circular)), res.uncomputed && str.xlsx.circularShared(list(res.uncomputed)), res.staleTables && str.xlsx.staleTables(list(res.staleTables))].filter(Boolean).join(' '))
    }
    return () => void (store.onCircles = undefined)
  }, [store, meta, str])
  const [tabMenu, setTabMenu] = useState<{ id: string; x: number; y: number } | null>(null)
  /** the sheet about to be deleted: asked first, a deleted sheet does not come back with Undo */
  const [deleting, setDeleting] = useState<string | null>(null)
  /** `goTo`: the sheet to show after it, asked for once the list has changed */
  const bookOp = (op: BookOp, goTo?: () => string) => store.carry(changeBook(op, goTo))
  const changeBook = async (op: BookOp, goTo?: () => string) => {
    if (unlinked(client, setSaid, str.xlsx.offlineStructure)) return
    const gone = op.op === 'delete' ? store.idOf(op.index) : ''
    try {
      const res = await client.call('xlsx.bookOp', op)
      // (a sheet deleted here takes what was being typed in it: that is no news to the one who deleted it)
      if (gone && res) setEdit((e) => (e?.sheet === gone ? null : e))
      store.applied(res, meta)
      store.lastCommand.forget()
      if (op.op !== 'hide') historyCleared()
      viewer.setDirty(true)
      // (only to the one who duplicated: the others of a room did not ask for the copy)
      if (res?.notCopied) setNote(str.xlsx.notCopied(res.notCopied.map((w) => str.xlsx.lacked[w]).join(str.xlsx.lackedSeparator)))
      if (goTo && res) setActive(goTo())
      bump()
    } catch (e) {
      alertError(e)
      const said = (e as Error).message
      setNote(said === COPY_LARGE ? str.xlsx.copyLarge : said === COPY_LONG ? str.xlsx.copyLong : said)
    }
  }
  /** the sheet whose tab is next to that of sheet `index`, on the left (-1) or the right (1): -1 when there is none */
  const tabBeside = (index: number, dir: -1 | 1): number => {
    for (let i = index + dir; i >= 0 && i < meta.sheets.length; i += dir) if (!meta.sheets[i].hidden) return i
    return -1
  }
  /** renames sheet `id` to what was typed: an empty or taken name is refused with the reason, a name that is cut or changed says so */
  const renameSheet = (id: string, raw: string) => {
    const index = store.indexOf(id)
    const old = meta.sheets[index]
    if (!old || raw === old.name) return
    // (a name a sheet cannot have is refused, not changed: a formula typed with it would name no sheet)
    const fault = sheetNameFault(raw)
    const faults = { empty: str.xlsx.sheetNameEmpty, long: str.xlsx.sheetNameTooLong, chars: str.xlsx.sheetNameInvalidChars, quote: str.xlsx.sheetNameQuote, reserved: str.xlsx.sheetNameReserved }
    if (fault) return setNote(faults[fault])
    const name = raw.trim()
    if ([...meta.sheets.filter((x) => x.index !== index), ...(meta.chartSheets ?? [])].some((x) => x.name.toLowerCase() === name.toLowerCase())) return setNote(str.xlsx.sheetNameTaken(name))
    if (name !== old.name) void bookOp({ op: 'rename', index, name })
  }
  /** the sheet added right after sheet `id` (a new one, or its copy) */
  const after = (id: string) => () => store.idOf(store.indexOf(id) + 1)
  const addSheet = () => void bookOp({ op: 'add', after: cur }, after(curId))
  const duplicate = (id: string) => void bookOp({ op: 'duplicate', index: store.indexOf(id) }, after(id))
  const moveSheet = (id: string, dir: -1 | 1) => {
    const from = store.indexOf(id)
    void bookOp({ op: 'move', from, to: tabBeside(from, dir) }, () => id)
  }
  const deleteSheet = (id: string) => {
    const index = store.indexOf(id)
    // the neighbour, the one before it first: not a hidden one (the last of three deleted, the hidden second was
    // shown, with no tab of its own)
    const rest = meta.sheets.filter((_, i) => i !== index)
    const next = store.idOf(rest[shownNear(rest, index - 1)]?.index ?? 0)
    void bookOp({ op: 'delete', index }, () => next)
  }
  const hideSheet = (id: string) => {
    const index = store.indexOf(id)
    const rest = meta.sheets.filter((_, i) => i !== index)
    const next = store.idOf(rest[shownNear(rest, index - 1)]?.index ?? 0)
    void bookOp({ op: 'hide', index, hidden: true }, () => next)
  }
  const unhideSheet = (id: string) => void bookOp({ op: 'hide', index: store.indexOf(id), hidden: false }, () => id)
  const curRef = useRef(cur)
  curRef.current = cur

  // ---- the selected range's figures, shown at the right of the sheet tabs ----
  const [selRects, setSelRects] = useState<Range[]>(() => [{ r0: 0, c0: 0, r1: 0, c1: 0 }])
  const selRectsKey = selRects.map((g) => `${g.r0},${g.c0},${g.r1},${g.c1}`).join(';')
  /** its active cell, in whose number format the figures are shown */
  const [selAt, setSelAt] = useState({ r: 0, c: 0 })
  /** the selection is of whole columns: it runs to the last row, whichever that turns out to be */
  const [toLastRow, setToLastRow] = useState(false)
  const onSelection = useCallback((r: Range[], at: { r: number; c: number }, open: boolean) => {
    setSelRects(r)
    setSelAt(at)
    setToLastRow(open)
  }, [])
  /** the figures of the selection, and the active cell they are written for */
  const [counted, setCounted] = useState<{ stats: RangeStats; at: { r: number; c: number } } | null>(null)
  const stats = counted?.stats ?? null
  const atRef = useRef(selAt)
  atRef.current = selAt
  useEffect(() => {
    // (nothing shows the figures: no work for them)
    if (viewer.headless) return
    let live = true
    setCounted(null)
    // (whole columns are not all there while the sheet is read: their figures would be those of a part)
    if (!state.done && toLastRow) return
    // a drag changes the selection many times a second: only the settled one is counted
    const timer = setTimeout(() => {
      const at = atRef.current
      client.call('xlsx.stats', cur, selRects.length === 1 ? selRects[0] : selRects, at, store.signs).then((res) => live && setCounted({ stats: res, at }), () => {})
    }, 80)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [client, cur, selRectsKey, state.done, toLastRow, store.edits, viewer.headless])
  // the active cell moved within the selection: the figures stay, only the format they are written in may change
  useEffect(() => {
    if (!counted || (counted.at.r === selAt.r && counted.at.c === selAt.c)) return
    client.call('xlsx.figures', cur, selAt, counted.stats, store.signs).then((texts) => {
      const { sumText: _, averageText: __, ...rest } = counted.stats
      // (nothing, when the selection has been counted anew meanwhile)
      setCounted((now) => (now === counted ? { stats: { ...rest, ...texts }, at: selAt } : now))
    }, () => {})
  }, [client, cur, counted, selAt.r, selAt.c, store])

  // ---- comments: a thread points at a cell ----
  const cm = useCommentsCtl()
  useEffect(() => {
    if (!cm) return
    const sheetOf = (t: CommentThread) => {
      const a = t.root.at
      const i = a && 'sheet' in a ? meta.sheets.findIndex((s) => s.path === a.sheet) : -1
      return i >= 0 ? { i, a: a as { sheet: string; r: number; c: number } } : null
    }
    /** the cell of a comment being written, where it is now; null: it is gone, or its sheet is */
    const placeOf = (h: CellsHeld): PendingComment | null => {
      const sh = meta.sheets[store.indexOf(h.sheet)]
      const [g] = h.cells ?? []
      return sh && g ? { quote: `${sh.name}!${colName(g.c0)}${g.r0 + 1}`, at: { sheet: sh.path, r: g.r0, c: g.c0 }, range: h } : null
    }
    let kept = new Set<CellsHeld>()
    cm.setHost({
      kind: 'xlsx',
      hint: () => cm.t.xlsx.commentHint,
      write: async (id, c, join) => {
        const res = await client.call('xlsx.comment', id, c, join)
        if (res?.history) store.history = res.history
        if (res) store.edited()
      },
      pending: () => {
        const i = curRef.current
        const sh = meta.sheets[i]
        if (!sh) return null
        const sel = store.sheet(i).sel ?? { ar: 0, ac: 0 }
        // one thread per cell: commenting on a cell that has one answers it
        const had = cm.threads().find((t) => {
          const x = sheetOf(t)
          return x?.i === i && x.a.r === sel.ar && x.a.c === sel.ac
        })
        return { ...placeOf({ sheet: store.idOf(i), cells: [{ r0: sel.ar, c0: sel.ac, r1: sel.ar, c1: sel.ac }] })!, existing: had?.root.id }
      },
      keep: (drafts) => {
        const now = new Set(drafts.map((d) => d.range as CellsHeld))
        for (const h of kept) if (!now.has(h)) store.letGo(h)
        for (const h of now) store.hold(h)
        kept = now
      },
      locate: (drafts) => drafts.map((d) => placeOf(d.range as CellsHeld)),
      placed: (threads) => {
        const out: (PlacedThread & { k: number[] })[] = []
        for (const t of threads) {
          const x = sheetOf(t)
          if (x) out.push({ ...t, quote: `${meta.sheets[x.i].name}!${colName(x.a.c)}${x.a.r + 1}`, k: [x.i, x.a.r, x.a.c] })
        }
        return out.sort((a, b) => a.k[0] - b.k[0] || a.k[1] - b.k[1] || a.k[2] - b.k[2])
      },
      reveal: (id) => {
        const t = cm.threads().find((x) => x.root.id === id)
        const x = t && sheetOf(t)
        if (!x) return
        const s = store.sheet(x.i)
        s.sel = { ar: x.a.r, ac: x.a.c, fr: x.a.r, fc: x.a.c }
        s.goto = { r: x.a.r, c: x.a.c }
        show(x.i)
        store.emit()
      },
    })
    // sheet names / order show in the panel
    const off = store.subscribe(() => {
      // (the list of sheets changes only in `store.applied`, which tells: a draft on a sheet gone is seen to be)
      cm.changed()
      cm.touch()
    })
    return () => {
      off()
      cm.setHost(null)
      for (const h of kept) store.letGo(h)
    }
  }, [cm, store, meta])

  const [edit, setEdit] = useState<EditState | null>(null)
  typingIn.current = !!edit
  // The shown sheet was hidden (by someone else in a room): on to one with a tab, as after hiding it here, once nothing
  // is being typed. A hidden sheet the view was opened on stays.
  const wasShown = useRef<string | null>(null)
  useLayoutEffect(() => {
    if (!meta.sheets[cur]?.hidden) wasShown.current = curId
    else if (wasShown.current === curId && !edit) show(shownNear(meta.sheets, cur))
  })
  // The sheet of the cell being typed in was deleted by someone else: its text goes into no other sheet, and is said,
  // not lost without a word.
  useLayoutEffect(() => {
    if (!edit || store.indexOf(edit.sheet) >= 0) return
    setEdit(null)
    if (edit.value !== edit.initial) setNote(str.xlsx.sheetGone(edit.value))
  })
  // what is typed and not yet written to the cell is work that leaving the page or another file would lose
  const draft = (!!edit && edit.value !== edit.initial) || store.waiting
  useEffect(() => {
    viewer.setTyping(draft)
    return () => viewer.setTyping(false)
  }, [draft, viewer.setTyping])
  /** the field a sheet's name is typed in */
  const nameField = useRef<HTMLInputElement | null>(null)
  // read-only from now on: a name typed is taken, and what was opened to edit goes (a command of it would still edit)
  useEffect(() => {
    if (viewer.editable) return
    // (the field is gone by now, its value is not)
    if (renaming !== null && nameField.current) renameSheet(renaming, nameField.current.value)
    nameField.current = null
    setTabMenu(null)
    setDeleting(null)
    setRenaming(null)
  }, [viewer.editable])
  /** set while switching sheets during a formula edit: blur must not commit */
  const hold = useRef(false)
  const keepEditing = !!edit && isFormula(edit.value) && canPoint(edit, formulaContext(edit.value, edit.caret))

  // ---- controller: the sheets as the outline, sheet switching, undo ----
  const { ctl, headless } = viewer
  const sheetItems = meta.sheets.filter((s) => !s.hidden).map((s) => ({ id: String(s.index), title: s.name, level: 0, current: s.index === cur && !chartSheet }))
  useEffect(() => {
    const h = store.history
    ctl?.update({ outline: { kind: 'sheets', items: sheetItems }, canUndo: viewer.editable && h.undo > 0 && !chartSheet, canRedo: viewer.editable && h.redo > 0 && !chartSheet, pointing: keepEditing })
  })
  const tabStrip = useRef<HTMLDivElement>(null)
  const tabsName = useId()
  // (the tab list is one tab stop)
  const tabKeys = useRoving(tabStrip)
  // where the file comes by ranges the tabs' colors are read once it is open: those of the tabs in view first, a few at a time
  const uncolored = !!meta.tabColorsLater && !headless ? tabsOf(meta).filter((t) => !store.colored.has(t.path)).length : 0
  useEffect(() => {
    if (!uncolored) return
    let live = true
    void (async () => {
      while (live) {
        const tabs = tabsOf(meta)
        const strip = tabStrip.current?.getBoundingClientRect()
        const at = [...(tabStrip.current?.querySelectorAll('[role="tab"], .de-tab-input') ?? [])].map((e) => e.getBoundingClientRect())
        const unread = tabs.flatMap((t, i) => (store.colored.has(t.path) ? [] : [{ path: t.path, away: strip && at[i] && at[i].right > strip.left && at[i].left < strip.right ? 0 : 1 }]))
        const batch = unread.sort((a, b) => a.away - b.away).slice(0, TABS_AT_ONCE).map((t) => t.path)
        if (!batch.length) return
        batch.forEach((p) => store.colored.add(p))
        const colors = await client.call('xlsx.tabColors', batch).catch(() => undefined)
        if (!colors) return
        batch.forEach((p, i) => colors[i] && store.tabColors.set(p, colors[i]!))
        store.emit()
      }
    })()
    return () => void (live = false)
  }, [!!uncolored, client]) // eslint-disable-line react-hooks/exhaustive-deps
  // the selected tab is brought into the strip's view (by the strip's own scroll: a host's page does not move)
  const shownTab = chartSheet?.path ?? curId
  const tabCount = tabsOf(meta).length
  useLayoutEffect(() => {
    const strip = tabStrip.current
    if (!strip) return
    const reveal = () => {
      const tab = strip.querySelector<HTMLElement>('[aria-selected="true"]')
      if (!tab) return
      const box = strip.getBoundingClientRect()
      const at = tab.getBoundingClientRect()
      if (at.left < box.left) strip.scrollLeft += at.left - box.left
      else if (at.right > box.right) strip.scrollLeft += at.right - box.right
    }
    // (and when the strip's width changes: the figures beside it come after it is first laid out)
    const sized = sizeObserver(strip, reveal)
    sized.observe(strip)
    return () => sized.disconnect()
  }, [shownTab, tabCount, headless])
  /** a formula being typed stays open when another tab is taken, for references to cells of other sheets */
  const keepTyping = (e: { preventDefault(): void }, away: boolean) => {
    if (!keepEditing) return
    e.preventDefault()
    if (away) hold.current = true
  }
  const gotoSheet = (id: string) => {
    const i = Number(id)
    if (!meta.sheets[i] || meta.sheets[i].hidden) return
    // a formula being typed stays open on the other sheet, for cross-sheet references, as with the built-in tabs
    if (keepEditing && i !== cur) hold.current = true
    show(i)
  }
  const takeFocus = (el: HTMLElement | null) => {
    if (!store.focusGrid) return void claimFocus(el) // keyboard first: a focused host page control keeps the focus
    const left = store.focusGrid === 'left'
    store.focusGrid = false
    if (!left) el?.focus({ preventScroll: true })
  }
  /** the tab after (1) or before (-1) the shown one, by the keyboard: it stays with the document */
  const turnTab = (d: 1 | -1) => {
    const tabs = tabsOf(meta)
    const to = tabs[tabs.findIndex((t) => (chartSheet ? t === chartSheet : 'index' in t && t.index === cur)) + d]
    if (!to) return
    store.focusGrid = true
    if ('index' in to) gotoSheet(String(to.index))
    else setChartPath(to.path)
  }

  return (
    <div className="de-xlsx" style={{ imageOrientation: photoTurn(client.info) }}>
      <Status text={status} onStatus={onStatus} />
      {chartSheet ? (
        <ChartSheetView key={chartSheet.path} client={client} sheet={chartSheet} edits={store.edits} goto={gotoSheet} turnTab={turnTab} takeFocus={takeFocus} />
      ) : (
      <SheetGrid
        key={curId}
        store={store}
        sheet={cur}
        meta={meta}
        client={client}
        edit={edit}
        setEdit={setEdit}
        hold={hold}
        flush={flushGrid}
        onSheet={show}
        gotoSheet={gotoSheet}
        turnTab={turnTab}
        takeFocus={takeFocus}
        onAddSheet={addSheet}
        onSelection={onSelection}
        said={said}
      />
      )}
      <TabBar hidden={headless}>
        {/* the list's name, in its own language: said of the list itself it would pass to the sheets' names */}
        <span id={tabsName} hidden lang={langOf(str)}>{str.xlsx.sheets}</span>
        <div ref={tabStrip} className="de-tabs" role="tablist" aria-labelledby={tabsName} onKeyDown={tabKeys}>
          {viewer.editable && (
          <button type="button" className="de-tab de-tab-add" lang={langOf(str)} title={str.xlsx.addSheet} onClick={addSheet}>
            <Icon name="sheetAdd" size={16} />
          </button>
        )}
        {tabsOf(meta).map((tab) => {
          if (!('index' in tab))
            return (
              <button key={tab.path} type="button" role="tab" {...tabLook(tab.tabColor ?? store.tabColors.get(tab.path))} aria-selected={tab === chartSheet} onMouseDown={(e) => keepTyping(e, tab !== chartSheet)} onClick={() => setChartPath(tab.path)}>
                {tab.name}
              </button>
            )
          const s = tab
          const id = store.idOf(s.index)
          return renaming === id && viewer.editable ? (
            <input
              key={id}
              ref={(el) => {
                if (el) nameField.current = el
              }}
              className="de-tab-input"
              autoFocus
              defaultValue={s.name}
              onBlur={(e) => {
                setRenaming(null)
                renameSheet(id, e.target.value)
              }}
              onKeyDown={(e) => {
                if (e.key !== 'Enter' && e.key !== 'Escape') return
                e.preventDefault()
                // (the field goes, and the keyboard goes back to the sheet)
                returnToDocument(e.currentTarget)
                if (e.key === 'Enter') e.currentTarget.blur()
                else setRenaming(null)
              }}
            />
          ) : (
            <button
              key={id}
              type="button"
              role="tab"
              {...tabLook(s.tabColor ?? store.tabColors.get(s.path))}
              aria-selected={s.index === cur && !chartSheet}
              onMouseDown={(e) => keepTyping(e, s.index !== cur)}
              onClick={() => {
                setChartPath(undefined)
                setActive(id)
              }}
              onDoubleClick={() => viewer.editable && setRenaming(id)}
              onContextMenu={(e) => {
                if (!viewer.editable) return
                e.preventDefault()
                setTabMenu({ id, x: e.clientX, y: e.clientY })
              }}
            >
              {s.name}
              <PeersAt client={client} prop="sheet" part={s.path} />
            </button>
          )
        })}
        </div>
        <div className="de-tab-stats" lang={langOf(str)} aria-live="polite" hidden={!!chartSheet}>
          {stats?.partial && <span>{str.xlsx.selectionPartial}</span>}
          {/* (with an error among the cells there is no sum, as a formula over them would give none: how many there are) */}
          {!stats?.errors && <span>{str.xlsx.selectionSum}: {stats ? (stats.sumText ?? figure(stats.sum)) : '…'}</span>}
          <span>{str.xlsx.selectionCount}: {stats ? formatCount(str, stats.count) : '…'}</span>
          {!stats?.errors && <span>{str.xlsx.selectionAverage}: {stats ? (stats.numericCount ? (stats.averageText ?? figure(stats.sum / stats.numericCount)) : '—') : '…'}</span>}
          {!!stats?.errors && <span>{str.xlsx.selectionErrors}: {formatCount(str, stats.errors)}</span>}
        </div>
        {!chartSheet && <ZoomControl zoom={state.zoom ?? state.savedZoom} effective={state.zoom ?? state.savedZoom} onChange={(z) => store.zoomTo(cur, z === 'fit' ? 1 : z)} />}
      </TabBar>
      {viewer.editable && tabMenu && store.indexOf(tabMenu.id) >= 0 && (
        <ContextMenu
          x={tabMenu.x}
          y={tabMenu.y}
          onClose={() => setTabMenu(null)}
          items={[
            { label: str.xlsx.renameSheet, run: () => setRenaming(tabMenu.id) },
            { label: str.xlsx.duplicateSheet, run: () => duplicate(tabMenu.id) },
            // (to the other side of the tab next to it: over the hidden sheets between them, or nothing would be seen to move)
            { label: str.xlsx.moveLeft, disabled: tabBeside(store.indexOf(tabMenu.id), -1) < 0, run: () => moveSheet(tabMenu.id, -1) },
            { label: str.xlsx.moveRight, disabled: tabBeside(store.indexOf(tabMenu.id), 1) < 0, run: () => moveSheet(tabMenu.id, 1) },
            { label: str.xlsx.deleteSheet, disabled: meta.sheets.length <= 1, run: () => setDeleting(tabMenu.id) },
            { label: str.xlsx.hideSheet, sep: true, disabled: meta.sheets.filter((s) => !s.hidden).length <= 1, run: () => hideSheet(tabMenu.id) },
            {
              label: str.xlsx.unhideSheet,
              disabled: !meta.sheets.some((s) => s.hidden && !s.veryHidden),
              items: meta.sheets.filter((s) => s.hidden && !s.veryHidden).map((s) => ({ label: s.name, run: () => unhideSheet(store.idOf(s.index)) })),
            },
          ]}
        />
      )}
      {viewer.editable && deleting !== null && store.indexOf(deleting) >= 0 && (
        <ConfirmDialog
          title={str.xlsx.deleteSheetTitle(meta.sheets[store.indexOf(deleting)]?.name ?? '')}
          message={str.xlsx.deleteSheetNote}
          ok={str.xlsx.deleteSheetOk}
          onOk={() => deleteSheet(deleting)}
          onClose={() => setDeleting(null)}
        />
      )}
      {note && <Toast text={note} onDone={() => setNote(null)} />}
      {circles && <Toast text={circles} ms={9000} onDone={() => setCircles(null)} />}
    </div>
  )
}

function alertError(e: unknown) {
  console.error('[office-engine]', e)
}

/** the first of `texts`, short, for a question about their row */
const shortList = (texts: string[]) => texts.slice(0, 3).map((t) => (t.length > 30 ? `${t.slice(0, 29).trimEnd()}…` : t)).join(' · ') + (texts.length > 3 ? ' …' : '')

export { ContextMenu, type MenuItem } from '../common/ContextMenu'

interface GridProps {
  store: XlsxStore
  sheet: number
  meta: WorkbookMeta
  client: DocumentClient
  edit: EditState | null
  setEdit: React.Dispatch<React.SetStateAction<EditState | null>>
  hold: MutableRefObject<boolean>
  /** set to what writes the cell being typed in and waits for the last edit sent, before the document is saved */
  flush: MutableRefObject<(keepTyped?: boolean) => Promise<void>>
  onSheet: (i: number) => void
  gotoSheet: (id: string) => void
  /** Ctrl+PageDown (1), Ctrl+PageUp (-1) */
  turnTab: (d: 1 | -1) => void
  /** as it is shown: the keyboard comes to it where it was asked for, or where nothing else has it */
  takeFocus: (el: HTMLElement | null) => void
  /** a new sheet after this one (Shift+F11) */
  onAddSheet: () => void
  /** the shown selection's ranges (merged cells included), for the status figures beside the tabs */
  /** `at` is the active cell; `toLastRow`: whole columns, down to the last row there will be */
  onSelection: (r: Range[], at: { r: number; c: number }, toLastRow: boolean) => void
  said: string | null
}

/** a cell's text with the addresses in it underlined: in the color of links, unless the cell has a color of its own */
function linked(text: string, links: TextLink[], own: boolean): ReactNode[] {
  const out: ReactNode[] = []
  let at = 0
  for (const l of links) {
    if (l.start > at) out.push(text.slice(at, l.start))
    out.push(
      <span key={l.start} className={own ? 'de-xlink de-xlink-own' : 'de-xlink'}>
        {text.slice(l.start, l.end)}
      </span>,
    )
    at = l.end
  }
  if (at < text.length) out.push(text.slice(at))
  return out
}

/** the address of a link a click may open: one with a scheme that runs no code (not another file's path, not `javascript:`) */
function openable(l: CellLink): string | undefined {
  return openHref(l.href)
}

/** the width of the card of a cell's links */
const LINK_CARD_W = 340
/** width of the input message of a cell, at most */
const PROMPT_W = 260
/** the card with the note of a cell, at most */
const NOTE_CARD_W = 280
const NOTE_CARD_H = 260

/** height the list of a cell's values takes at most (px): past it, it scrolls */
const LIST_CARD_H = 240

/**
 * The Name box: the address or the name of what is selected; an address or a name typed in it is gone to with Enter.
 * The text is shown as text, and the field lies over it, seen while it is typed in. `onGo`: whether it went there; null:
 * there is no such place, and nothing else was chosen since.
 */
function NameBox({ text, field, follow, onGo, onLeave }: { text: string; field: RefObject<HTMLInputElement | null>; follow: (apply: (change: (body: string) => string) => void) => () => void; onGo: (text: string) => Promise<boolean | null>; onLeave: () => void }) {
  const str = useStrings()
  const [typed, setTyped] = useState<string | null>(null)
  // (an address typed and not gone to yet goes with its cells)
  useEffect(() => follow((change) => setTyped((v) => (v === null ? null : change(v)))), [follow])
  /** what is on its way and not found yet: it stays to be read while the keyboard is with the cells. Typed in again: none */
  const going = useRef<object | null>(null)
  const label = useId()
  const go = (text: string, el: HTMLInputElement) => {
    const now = (going.current = {})
    void onGo(text).then((went) => {
      if (going.current !== now) return
      going.current = null
      // (to be put right; not where the user, or the keyboard, has gone elsewhere since)
      if (went === null) el.focus({ preventScroll: true })
      if (went || docOf(el).activeElement !== el) setTyped(null)
      else el.select()
    })
  }
  return (
    <>
      {/* (its text is of the document, its name is not) */}
      <span id={label} hidden lang={langOf(str)}>{str.xlsx.nameBox}</span>
      <div className="de-fx-ref" title={text}>
        <span aria-hidden>{text}</span>
        <input
          ref={field}
          aria-labelledby={label}
          value={typed ?? text}
          data-typed={typed !== null || undefined}
          spellCheck={false}
          autoComplete="off"
          autoCapitalize="off"
          enterKeyHint="go"
          onFocus={(e) => e.currentTarget.select()}
          onChange={(e) => {
            going.current = null
            setTyped(e.target.value)
          }}
          onBlur={() => going.current || setTyped(null)}
          onKeyDown={(e) => {
            if (e.nativeEvent.isComposing) return
            // (Tab: back to the cells too, not into the formula bar, where the cell would be edited)
            if (e.key === 'Escape' || (e.key === 'Tab' && !e.shiftKey)) {
              e.preventDefault()
              e.stopPropagation()
              setTyped(null)
              onLeave()
            } else if (e.key === 'Enter') {
              e.preventDefault()
              if (typed === null || !typed.trim()) return onLeave()
              go(typed, e.currentTarget)
            }
          }}
        />
      </div>
    </>
  )
}

/**
 * The links of the selected cell, under it (as in Google Sheets): each opens (a web page in a new tab, a mail to
 * write, a place in the workbook), and is copied; a link of the text or of a formula is edited with the cell. No icon
 * of the site: one would be fetched from the site's own server, which would learn the sheet was looked at.
 */
function LinkCard(props: {
  links: CellLink[]
  style: CSSProperties
  /** the sheets a place may be on (a hidden one is not gone to) */
  sheets: WorkbookMeta['sheets']
  onGoto: (to: NonNullable<CellLink['goto']>) => void
  onCopy: (text: string) => void
  /** the cell can be edited: the link of its text or formula with it */
  onEdit?: () => void
  /** the address of a link of the file can be changed */
  onLink?: () => void
}) {
  const str = useStrings()
  return (
    <div
      className="de-linkcard"
      lang={langOf(str)}
      style={props.style}
      role="group"
      aria-label={str.edit.openLink}
      // the card is not the cells under it: a click on it selects none, and the keyboard stays with the grid (a link
      // still opens: its click is not the mouse button going down)
      onMouseDown={(e) => {
        e.stopPropagation()
        e.preventDefault()
      }}
      onDoubleClick={(e) => e.stopPropagation()}
      onContextMenu={(e) => e.stopPropagation()}
    >
      {props.links.map((l, i) => {
        const href = openable(l)
        const text = l.href ? l.href.replace(/^mailto:/i, '') : (l.location ?? '')
        const to = l.goto && !props.sheets[l.goto.sheet]?.hidden ? l.goto : undefined
        return (
          <div key={i} className="de-linkcard-row">
            <span className="de-linkcard-icon">
              <Icon name={l.href ? 'link' : 'table'} size={16} />
            </span>
            <div className="de-linkcard-text" lang="">
              {href ? (
                <a href={href} target={/^(?:https?|ftps?):/i.test(href) ? '_blank' : undefined} rel="noopener noreferrer" title={l.href}>
                  {text}
                </a>
              ) : to ? (
                <button type="button" className="de-linkcard-goto" title={text} onClick={() => props.onGoto(to)}>
                  {text}
                </button>
              ) : (
                <span title={text}>{text}</span>
              )}
              {l.tooltip && <div className="de-linkcard-hint">{l.tooltip}</div>}
            </div>
            <Btn icon="copy" title={str.edit.copyLink} onClick={() => props.onCopy(l.href ?? l.location ?? '')} />
            {l.from === 'file' ? props.onLink && <Btn icon="edit" title={str.edit.editLink} onClick={props.onLink} /> : props.onEdit && <Btn icon="edit" title={str.edit.editLink} onClick={props.onEdit} />}
          </div>
        )
      })}
    </div>
  )
}

/** each side of a cell with the padding on it */
const PADS = [['borderTop', 'paddingTop', 'top'], ['borderBottom', 'paddingBottom', 'bottom'], ['borderLeft', 'paddingLeft', 'left'], ['borderRight', 'paddingRight', 'right']] as const

/** what a format gives a cell's box, found once a format: a scroll draws thousands of boxes */
const BOXES = new WeakMap<object, CSSProperties>()
/**
 * The style of a cell's box. Its borders are lines of their own, over all cells, one an edge: the box only keeps the
 * room they take about its text.
 */
function boxOf(css: Record<string, string | number>): CSSProperties {
  let box = BOXES.get(css)
  if (!box) {
    const { textAlign: _a, direction: _di, textRotate: _r, alignItems: _v, whiteSpace: _w, shrinkToFit: _s, centerAcross: _c, fillText: _f, distributed: _d, valignSpread: _vs, borderTop: _t, borderBottom: _b, borderLeft: _l, borderRight: _rt, weakSides: _k, ruleSides: _rs, autoColor: _ac, ...rest } = css
    // the fill is a color or a gradient of colors, never more: `background` would load a url() in it
    if (rest.background !== undefined) rest.background = cssPaint(rest.background) as string
    const pads = cellPads(css)
    for (const [side, pad, at] of PADS) if (parseBorder(css[side])) rest[pad] = pads[at]
    BOXES.set(css, (box = rest as CSSProperties))
  }
  return box
}

/** a border along its edge (`layers.ts`), over the cells and their text */
const borderEl = ({ key, across, at, from, to, css }: Line, ox: number, oy: number, start: Start) => (
  // (a line along y stands from its x on; placed from the right, it takes its width from the right of that)
  <div key={key} className="de-bd" style={across ? { top: at - oy, [start]: from - ox, width: to - from, borderTop: css } : { [start]: at - ox, top: from - oy, height: to - from, borderLeft: css }} />
)

/**
 * The side of the grid a sheet begins at. The grid's x is the distance from the start of column A, and what it places is
 * `[start]: x`: nothing else of it knows which way the columns run. What is in a cell is not turned round.
 */
export type Start = 'left' | 'right'

const JUSTIFY: Record<string, string> = dict({ center: 'center', right: 'flex-end', left: 'flex-start', justify: 'flex-start' })

interface EditState {
  /** sheet of the edited cell, by id (may differ from the shown sheet while pointing) */
  sheet: string
  r: number
  c: number
  value: string
  initial: string
  /** editing in the formula bar */
  bar: boolean
  /** 'enter': started by typing (arrows point / commit), 'edit': F2, double click, formula bar */
  mode: 'enter' | 'edit'
  /** opened by Backspace: whether the cell held something (one that was empty and is left so is not written: no step of Undo) */
  held?: Promise<boolean>
  /** what the cell holds is hidden by its sheet: `initial` is empty for that, and is not what the cell is to hold */
  hidden?: boolean
  /** what the cell's list did not take, put back to be put right: entered again as it is, it is let go */
  refused?: string
  caret: number
  caretEnd: number
  /** bump to push caret/focus into the input */
  sync: number
  /** reference inserted by pointing: span in `value` + pointed block */
  point?: { s: number; e: number; sheet: string; ar: number; ac: number; fr: number; fc: number }
  /** autocomplete dismissed (Escape) for the word starting here (0, where no word starts: the functions offered as the formula begins) */
  noSuggest?: number
  /** the date or time put in by a key: entered as it is, the cell gets that number in that format, whatever its own is */
  stamp?: { text: string; value: number; fmt: string; time?: boolean }
  /** the name taken from the list, and where: nothing more is offered for it as it stands */
  chosen?: { s: number; text: string }
}

/** the editor's formula after somebody else's change (`TextFollows`): the text, the caret and what is being pointed at */
function followEdit(e: EditState, f: TextFollows, pathOf: (id: string) => string, idAt: (path: string) => string): EditState {
  const home = pathOf(e.sheet)
  const move = (text: string, places: number[] = []) => {
    // ("+A1", "-A1" and "@SUM(A1)" are entered as formulas too; "- buy A4 paper" is text, and stays)
    if (!isFormula(text) && !(/^[+@-](?=[\p{L}\p{N}_$'(])/u.test(text) && !/[\p{L}\p{N}]\s+[\p{L}$]/u.test(text))) return { text, at: places }
    const x = followTyped(text.slice(1), (g) => f.text(g, home, { r: e.r, c: e.c }), places.map((p) => Math.max(0, p - 1)))
    return { text: text[0] + x.text, at: x.at.map((p, i) => (places[i] ? p + 1 : 0)) }
  }
  const p = e.point
  const value = move(e.value, [e.caret, e.caretEnd, p?.s ?? 0, p?.e ?? 0, e.noSuggest ?? 0])
  const initial = move(e.initial).text
  const refused = e.refused === undefined ? undefined : move(e.refused).text
  let point = p
  if (p) {
    const path = pathOf(p.sheet)
    const a = f.cell(path, p.ar, p.ac)
    const b = f.cell(path, p.fr, p.fc)
    point = a && b && a.path === b.path ? { s: value.at[2], e: value.at[3], sheet: a.path === path ? p.sheet : idAt(a.path), ar: a.r, ac: a.c, fr: b.r, fc: b.c } : undefined
  }
  const [caret, caretEnd] = value.at
  const same = value.text === e.value && caret === e.caret && caretEnd === e.caretEnd
  if (same && initial === e.initial && refused === e.refused && JSON.stringify(point) === JSON.stringify(p)) return e
  return { ...e, value: value.text, initial, caret, caretEnd, sync: same ? e.sync : e.sync + 1, point, ...(refused === undefined ? {} : { refused }), ...(e.noSuggest ? { noSuggest: value.at[4] } : {}) }
}

const NO_NAMES: BookName[] = []
const NO_MATCHES: FindMatch[] = []

/** pointing a reference is possible at the caret */
function canPoint(e: EditState, fc: FormulaContext | null): boolean {
  if (!fc) return false
  if (e.point && e.point.e === e.caret && e.caret === e.caretEnd) return true
  if (e.caret !== e.caretEnd) return fc.refs.some((r) => r.s === e.caret && r.e === e.caretEnd)
  return fc.pointable
}

const REF_COLORS = ['#1a73e8', '#e8710a', '#9334e6', '#188038', '#d93025', '#12a4b8', '#e52592', '#b08800']
/** what SUBTOTAL calls the functions AutoSum writes */
const SUBTOTALS: Record<string, number> = dict({ SUM: 9, AVERAGE: 1, COUNT: 2, MAX: 4, MIN: 5 })
const refKey = (t: string) => t.replace(/\$/g, '').toUpperCase()

const ARROWS: Record<string, [number, number]> = dict({ ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] })

export const rectOf = (s: Selection): Range => {
  const { r, c } = s.from ?? { r: s.ar, c: s.ac }
  return { r0: Math.min(r, s.fr), c0: Math.min(c, s.fc), r1: Math.max(r, s.fr), c1: Math.max(c, s.fc) }
}
/**
 * Whole columns, rows or the sheet run to the sheet's last row and column as they are now, not as they were at the
 * click: rows still come in while a sheet is read, and a whole column is all of it.
 */
const toSheetEnd = (s: Selection, rows: number, cols: number): Selection => {
  const current = areaToEnd(s, rows, cols)
  const rest = current.rest?.map((a) => areaToEnd(a, rows, cols))
  return rest?.some((a, i) => a !== current.rest![i]) ? { ...current, rest } : current
}
const areaToEnd = <A extends Area>(s: A, rows: number, cols: number): A => {
  if (!s.whole) return s
  const fr = s.whole === 'row' ? s.fr : Math.max(s.fr, rows - 1)
  const fc = s.whole === 'col' ? s.fc : Math.max(s.fc, cols - 1)
  return fr === s.fr && fc === s.fc ? s : { ...s, fr, fc }
}
/**
 * The cells a command on `s` is meant for: whole columns, rows or the sheet as far as a sheet goes, not as far as this one
 * has rows so far. `rect`: the cells of it that there are.
 */
const meantRange = (s: Selection, rect: Range): Range =>
  s.whole === 'all' ? { r0: 0, c0: 0, r1: MAX_ROW, c1: MAX_COL } : s.whole === 'col' ? { ...rect, r0: 0, r1: MAX_ROW } : s.whole === 'row' ? { ...rect, c0: 0, c1: MAX_COL } : rect
/** Enter (`down`) or Tab, `back` with Shift */
interface Go {
  down: boolean
  back: boolean
}
/** the cells selected: whole columns / rows are the ones picked, a merged title across them does not widen the selection to all it spans */
const selectedCells = (s: Selection, merges: Merge[]): Range => (s.whole === 'col' || s.whole === 'row' ? rectOf(s) : withMerges(rectOf(s), merges))
/** one cell, or exactly one merged cell */
const isOneCell = (g: Range, merges: Merge[]) => (g.r0 === g.r1 && g.c0 === g.c1) || merges.some((m) => m.r0 === g.r0 && m.c0 === g.c0 && m.r1 === g.r1 && m.c1 === g.c1)

/**
 * The selection after Enter or Tab in a sheet where several cells are selected: they stay selected, the
 * active cell goes on to the next one (`walk.ts`), after the last of a range to the first of the next range.
 * null: one cell is selected, the keys go on from it.
 */
function walked(s: SheetState, sel: Selection, go: Go): Selection | null {
  if (!sel.rest) return walkedIn(s, sel, go)
  const list = areasOf(sel)
  const at = sel.at ?? list.length - 1
  const next = walkedIn(s, list[at], go)
  // (not one that went round to the start of its range)
  const along = next && (go.down ? next.ac - sel.ac || next.ar - sel.ar : next.ar - sel.ar || next.ac - sel.ac)
  if (next && (go.back ? along! < 0 : along! > 0)) return inPlace(sel, next)
  // (a range whose rows or columns are all hidden is passed over, as hidden cells are)
  const hidden = (a: Area) => {
    const g = selectedCells(a, s.merges)
    const none = (axis: Axis, from: number, to: number) => axis.next(from) > to
    return none(s.rowAxis, g.r0, g.r1) || none(s.colAxis, g.c0, g.c1)
  }
  let to = at
  do to = (to + (go.back ? -1 : 1) + list.length) % list.length
  while (to !== at && hidden(list[to]))
  if (to === at) return next ?? sel
  return ofAreas(list.map((a, i) => (i === to ? enteredAt(s, a, go) : a)), to)
}

/** the range `a`, the active cell the first one Enter or Tab reaches in it (the last one, going back) */
function enteredAt(s: SheetState, a: Area, go: Go): Area {
  const g = selectedCells(a, s.merges)
  let [r, c] = go.back ? [g.r1, g.c1] : [g.r0, g.c0]
  const m = s.merges.find((m) => within(m, r, c))
  if (m) [r, c] = [m.r0, m.c0]
  const there: Area = { ar: r, ac: c, from: { r: g.r0, c: g.c0 }, fr: g.r1, fc: g.c1, whole: a.whole }
  const shown = s.rowAxis.size(r) > 0 && s.colAxis.size(c) > 0 && (!s.unlocked || isUnlocked(s.unlocked, r, c))
  return shown ? there : (walkedIn(s, there, go) ?? there)
}

function walkedIn(s: SheetState, sel: Selection, { down, back }: Go): Selection | null {
  const rect = selectedCells(sel, s.merges)
  if (!sel.whole && isOneCell(rect, s.merges)) return null
  const end = { r: sel.whole === 'col' || sel.whole === 'all' ? Math.max(MAX_ROW, rect.r1) : rect.r1, c: sel.whole === 'row' || sel.whole === 'all' ? MAX_COL : rect.c1 }
  const hidden = (axis: 'row' | 'col', i: number) => (axis === 'row' ? s.rowAxis : s.colAxis).size(i) === 0
  const block = { rect, end, merges: s.merges, hidden }
  const first = nextCell(block, { r: sel.ar, c: sel.ac }, down, back)
  let at = first
  // (in a protected sheet to the next one that can be typed in, where there is one)
  for (let n = 0; s.unlocked && !isUnlocked(s.unlocked, at.r, at.c); n++) {
    at = n < 10_000 ? nextCell(block, at, down, back) : first
    if (at.r === first.r && at.c === first.c) break
  }
  return { ...sel, ar: at.r, ac: at.c, from: sel.from ?? { r: sel.ar, c: sel.ac }, fr: Math.max(sel.fr, at.r > rect.r1 ? at.r : 0), fc: Math.max(sel.fc, at.c > rect.c1 ? at.c : 0) }
}

/** grows a range until it holds every merged cell it touches (like Excel / Sheets selections) */
export function withMerges(r: Range, merges: Merge[]): Range {
  let out = r
  for (let changed = true; changed; ) {
    changed = false
    for (const m of merges) {
      if (m.r1 < out.r0 || m.r0 > out.r1 || m.c1 < out.c0 || m.c0 > out.c1) continue
      if (m.r0 >= out.r0 && m.r1 <= out.r1 && m.c0 >= out.c0 && m.c1 <= out.c1) continue
      out = { r0: Math.min(out.r0, m.r0), c0: Math.min(out.c0, m.c0), r1: Math.max(out.r1, m.r1), c1: Math.max(out.c1, m.c1) }
      changed = true
    }
  }
  return out
}

/** the hidden input field of a grid at rest: inside the view, so that nothing scrolls to it */
const SINK_STYLE: CSSProperties = { left: 4, top: 4, width: 1, height: 1 }

function SheetGrid({ store, sheet, meta, client, edit, setEdit, hold, flush, onSheet, gotoSheet, turnTab, takeFocus, onAddSheet, onSelection, said }: GridProps) {
  const viewer = useViewer()
  const str = useStrings()
  const editable = viewer.editable
  // numbers typed are read in it, and a number edited is shown in it (1,5 in de-DE: what is shown is read back the same)
  const locale = useLocale()
  // (what a person enters here: a table beside takes it in, see `SetOptions.grow`)
  const typed: SetOptions = { grow: true, ...(locale ? { locale } : {}) }
  const s = store.sheet(sheet)
  /** this grid's sheet: `sheet` is its place when drawn; what goes on after an await asks for its place then (`place`) */
  const sid = store.idOf(sheet)
  const place = () => store.indexOf(sid)
  const [scrollRef, size] = useSize<HTMLDivElement>()
  // Zoomed, the grid is laid out in the sheet's own pixels and drawn scaled: only what the pointer says is converted
  // (`cellAt`, a drag of an edge), and what is over the grid keeps its size (`unzoomed`).
  const zoom = s.zoom ?? s.savedZoom
  const start: Start = s.rtl ? 'right' : 'left'
  /** 1, or -1 where the sheet runs from the right: what the screen says of x, a key or the scroll bar, in the grid's */
  const way = s.rtl ? -1 : 1
  const unzoomed = (style: CSSProperties): CSSProperties => (zoom === 1 ? style : { ...style, transform: `scale(${1 / zoom})`, transformOrigin: `${start} ${style.bottom === undefined ? 'top' : 'bottom'}` })
  const scroll = useLongScroll(scrollRef)
  const [picked, setPicked] = useState<Selection>(() => s.sel ?? { ar: 0, ac: 0, fr: 0, fc: 0 })
  /** the selection as last set, drawn or not: until it is drawn, nothing kept is played into the grid */
  const wanted = useRef(picked)
  const setSelState = (next: Selection | ((was: Selection) => Selection)) => {
    wanted.current = typeof next === 'function' ? next(wanted.current) : next
    setPicked(wanted.current)
  }
  const sel = toSheetEnd(picked, s.rows, s.cols)
  // (the sheet starts further down or to the right: the cell selected as it opens is the first one in view)
  const { skip: top } = s.rowAxis
  const { skip: left } = s.colAxis
  useEffect(() => {
    if (top || left) setSelState((x) => (x.ar || x.ac || x.fr || x.fc || x.whole ? x : { ar: top, ac: left, fr: top, fc: left }))
  }, [top, left])
  s.sel = sel
  // The active cell: the selection's first cell until Enter or Tab goes on in it. Whole columns / rows keep the corner they were picked at, which a
  // merged title may cover: the merged cell is the active one then (it is typed in, shown in the formula bar).
  const actM = s.merges.find((m) => sel.ar >= m.r0 && sel.ar <= m.r1 && sel.ac >= m.c0 && sel.ac <= m.c1)
  const act = actM ? { r: actM.r0, c: actM.c0 } : { r: sel.ar, c: sel.ac }
  const [detailState, setDetail] = useState<{ r: number; c: number; d?: CellDetail } | null>(null)
  const detailReady = detailState?.r === act.r && detailState.c === act.c
  const detail = detailReady ? detailState.d : undefined
  const [detailTick, setDetailTick] = useState(0)
  /**
   * the card of the selected cell's links is put away: until a cell is selected (the one selected when the sheet
   * shows has none, it was not picked), and again after Escape until another one is, or a click
   */
  const [linkOff, setLinkOff] = useState(true)
  const linkCell = useRef(`${act.r}:${act.c}`)
  useEffect(() => {
    const k = `${act.r}:${act.c}`
    if (linkCell.current === k) return
    linkCell.current = k
    setLinkOff(false)
  }, [act.r, act.c])
  const dragging = useRef<'cell' | 'col' | 'row' | null>(null)
  const editRef = useRef<HTMLTextAreaElement>(null)
  const hlRef = useRef<HTMLDivElement>(null)
  const rulerRef = useRef<HTMLDivElement>(null)
  const fxRef = useRef<HTMLTextAreaElement>(null)
  /** the Name box */
  const nameRef = useRef<HTMLInputElement>(null)
  /** the function the keys are on in the list offered, for the text it was offered for (`key`); `keyed`: the keys went there */
  const [sugAt, setSugAt] = useState<{ key: string; idx: number; keyed: boolean } | null>(null)
  /** the names a formula of the sheet can use, read when one is begun */
  const [names, setNames] = useState<BookName[]>([])
  const [ctx, setCtx] = useState<{ x: number; y: number } | null>(null)
  /** paint format: the formats of the block that was selected, as they were then, to be given to the next selection */
  const [painter, setPainter] = useState<Promise<FmtBlock> | null>(null)
  /** whether the selection is whole columns, rows or the sheet, as of the last render (see `paintOn`) */
  const wholeRef = useRef<Selection['whole']>(undefined)
  /** the list of the selected cell (its data validation) is open: its values once they are read, the one the keys are on */
  const [listAt, setListAt] = useState<{ r: number; c: number; data?: ListValues; idx: number } | null>(null)
  const list = listAt && listAt.r === act.r && listAt.c === act.c && !edit && !ctx ? listAt : null
  useEffect(() => {
    // (only when one is open: setting it draws the grid again, at every cell selected)
    if (listAt) setListAt(null)
  }, [sid, act.r, act.c, !!edit]) // eslint-disable-line react-hooks/exhaustive-deps
  /** the Data validation dialog: the cells it is for, the validation their first cell has */
  /** a list to be sorted whose first row may be its header or not: asked */
  const [headAsk, setHeadAsk] = useState<{ row: number; says: string[]; desc: boolean } | null>(null)
  const [ruleFor, setRuleFor] = useState<{ held: CellsHeld; had?: CellValidation } | null>(null)
  /** the address of the selected cells' link is asked for */
  const [linkAsk, setLinkAsk] = useState<PromptSpec | null>(null)
  /** the cells a dialog, a menu or a card of this grid is open for: they stay where they are, whatever is done in the sheet meanwhile */
  const holds = useRef(new Set<CellsHeld>())
  const holdCells = (cells: Range[], gone?: () => void, place?: boolean): CellsHeld => {
    const held = store.hold({ sheet: sid, cells, place }, gone)
    holds.current.add(held)
    return held
  }
  const letGo = (held: CellsHeld | undefined) => {
    if (!held) return
    store.letGo(held)
    holds.current.delete(held)
  }
  useEffect(() => () => {
    for (const h of holds.current) store.letGo(h)
  }, [store])
  /** those a link is asked for, and those the menu was opened on */
  const linkHeld = useRef<{ dialog?: CellsHeld; menu?: CellsHeld }>({})
  const afterDrag = useRef<(() => void) | null>(null)
  /** the fill handle being dragged: the cells it started from, and those as far as it is now, whatever rows and columns a collaborator puts in or deletes */
  const fillRef = useRef<{ src: CellsHeld; to?: CellsHeld } | null>(null)
  /** a `Ctrl`+drag begun on a selected cell or heading: what was selected, and where it began */
  const taking = useRef<{ was: Selection; r: number; c: number; axis: 'cell' | 'col' | 'row' } | null>(null)
  const [fillTo, setFillTo] = useState<{ r: number; c: number } | null>(null)
  /** the cell the handle is over; one above or left of the first cells is as good as their last */
  const fillEnd = () => {
    const [to] = fillRef.current?.to?.cells ?? []
    return to && { r: to.r1, c: to.c1 }
  }
  const endFill = () => {
    letGo(fillRef.current?.src)
    letGo(fillRef.current?.to)
    fillRef.current = null
    setFillTo(null)
  }
  /** ends the watch of a drag that may go past the grid's edge (`followOut`) */
  const stopOut = useRef<(() => void) | null>(null)
  /** one step of a drag that is past the edge, with the sheet as it was drawn last; false: the pointer is over the cells */
  const stepOut = useRef<(x: number, y: number) => boolean>(() => false)
  /**
   * the tag a finished fill leaves at the corner of the filled cells, with what it filled and the mode it used (what a
   * drag amounted to, when it chose); `step`: the fill recorded a history step, which the tag's menu takes back first.
   * `held`: where the cells it filled from (`src`) and filled (together `ext`, as they were then) are now
   */
  const [fillTag, setFillTag] = useState<(Filled & { mode: 'copy' | 'series'; step?: XlsxEditResult['step'] }) | null>(null)
  const tagNow = useRef(fillTag)
  tagNow.current = fillTag
  useEffect(() => () => letGo(fillTag?.held), [fillTag?.held]) // eslint-disable-line react-hooks/exhaustive-deps
  /** the result of the last edit `run` made (what an automatic fill amounted to is read from it) */
  const lastEdit = useRef<XlsxEditResult | null>(null)
  const [fillMenu, setFillMenu] = useState<{ x: number; y: number } | null>(null)
  /** set while the tag's own menu re-applies the fill: that edit keeps the tag */
  const refilling = useRef(false)
  useEffect(() => {
    if (edit) {
      setFillTag(null)
      setFillMenu(null)
    }
  }, [!!edit]) // eslint-disable-line react-hooks/exhaustive-deps
  /** the column a row of entries began in: Enter after Tab goes back to it */
  const tabStart = useRef<number | null>(null)
  const lastRun = store.lastRun
  /** settles with the last edit sent, undo and redo too, as far as this machine answers it; null once it is answered */
  const unanswered = useRef<Promise<unknown> | null>(null)
  /** an emptied cell whose write waits to hear whether it held something: Undo and Redo come after it */
  const asking = useRef<EditState['held'] | null>(null)
  const [find, setFind] = useState<{ open: boolean; q: string; idx: number; replace: boolean; tick: number }>({ open: false, q: '', idx: 0, replace: false, tick: 0 })
  const [findOpts, setFindOpts] = useState<FindOptions>({})
  /** what Find found */
  const [found, setFound] = useState<FindState | null>(null)
  const finder = useRef<Finder | null>(null)
  const matches = found?.matches ?? NO_MATCHES
  // (kept by the workbook, shown by whichever grid is there)
  const setToast = (text: string | null) => store.say(text)
  /** the filter column whose list is open, and its values once they are read */
  const [filterAt, setFilterAt] = useState<{ held: CellsHeld; opened: number; data?: FilterValues } | null>(null)
  const filterCol = filterAt?.held.cells?.[0].c0
  /** the column whose filter button was pressed while its card was open */
  const closing = useRef(-1)
  // A collaborator inserted or deleted rows / columns, or sorted rows: the selection and the cell being typed in stay
  // with their cells (typed on in its old place, the text would go to another record).
  const editNow = useRef(edit)
  editNow.current = edit
  const cellGone = str.xlsx.cellGone
  // (a step Undo or Redo left as it is in a room: said, or the key would seem to have done nothing)
  const { stepLeftUndo, stepLeftRedo } = str.xlsx
  useEffect(() => client.on('collab:left', (kind) => store.say(kind === 'undo' ? stepLeftUndo : stepLeftRedo)), [client, store, stepLeftUndo, stepLeftRedo])
  useEffect(
    () =>
      client.on('collab:xlsx', (res) => {
        const m = res.moved
        const order = res.sorted
        if (!m && !order) return
        const shift = (x: number): number | null => {
          if (!m) return x
          if (m.n >= 0) return x >= m.at ? x + m.n : x
          return x < m.at ? x : x < m.at - m.n ? null : x + m.n
        }
        // where a cell is now; null: its row or column is gone
        const now = (r: number, c: number): [number, number] | null => {
          if (m) {
            const x = shift(m.axis === 'row' ? r : c)
            return x === null ? null : m.axis === 'row' ? [x, c] : [r, x]
          }
          const g = res.range
          if (r < g.r0 || r > g.r1 || c < g.c0 || c > g.c1) return [r, c]
          const k = order!.indexOf(r - g.r0)
          return [k < 0 ? r : g.r0 + k, c]
        }
        const e = editNow.current
        if (e && e.sheet === store.idOf(res.sheet)) {
          const to = now(e.r, e.c)
          if (!to) {
            setEdit(null)
            setToast(cellGone)
          } else if (to[0] !== e.r || to[1] !== e.c) setEdit((was) => was && { ...was, r: to[0], c: to[1] })
        }
        // (so does one whose value is still being asked of the worker, the reader in that cell or gone from it: see `opening`)
        for (const w of openings.current) {
          if (w.sheet !== store.idOf(res.sheet)) continue
          const to = now(w.r, w.c)
          const at = here.current
          if (to && at.sheet === w.sheet && at.r === w.r && at.c === w.c) here.current = { ...at, r: to[0], c: to[1] }
          if (!to && w.typed) setToast(cellGone)
          Object.assign(w, to ? { r: to[0], c: to[1], moved: true } : { gone: true })
        }
        if (res.sheet !== place()) return
        // (the row the view keeps on top goes with its cells: the rows above it are not all as high as each other)
        if (m?.axis === 'row') {
          if (anchor.current) anchor.current = { ...anchor.current, r: shift(anchor.current.r) ?? m.at }
          // (the selection moving with its cells is not the reader's doing)
          if (pin.current) pin.current = { ...pin.current, r: shift(pin.current.r) ?? m.at, at: null }
        }
        const follow = <A extends Area>(was: A): A => {
          const one = !was.from && was.ar === was.fr && was.ac === was.fc
          // (rows sorted: one cell follows its row; a range stays the place it is)
          if (!m && !one) return was
          const corner = (r: number, c: number): [number, number] => now(r, c) ?? (m!.axis === 'row' ? [Math.max(0, m!.at), c] : [r, Math.max(0, m!.at)])
          const [ar, ac] = corner(was.ar, was.ac)
          const [fr, fc] = one ? [ar, ac] : corner(was.fr, was.fc)
          const [r, c] = was.from ? corner(was.from.r, was.from.c) : [0, 0]
          return ar === was.ar && ac === was.ac && fr === was.fr && fc === was.fc && (!was.from || (r === was.from.r && c === was.from.c)) ? was : { ...was, ar, ac, fr, fc, from: was.from && { r, c } }
        }
        const followAll = (was: Selection): Selection => {
          const current: Selection = follow(was)
          const rest = current.rest?.map(follow)
          return rest?.some((a, i) => a !== current.rest![i]) ? { ...current, rest } : current
        }
        setSelState(followAll)
        const t = taking.current
        const from = t && now(t.r, t.c)
        if (t) taking.current = { ...t, was: followAll(t.was), ...(from && { r: from[0], c: from[1] }) }
        // (the edge being dragged is that of its column or row, wherever that is by now)
        setResizing((was) => {
          if (!was || m?.axis !== was.axis) return was
          const i = shift(was.i)
          return i === null ? null : i === was.i ? was : { ...was, i, on: undefined }
        })
      }),
    [client, sheet, setEdit, cellGone],
  )
  /** the tag of a fill is taken away; the keyboard, when it is on the tag or in its menu, goes back to the cells */
  const tagKeyed = useRef(false)
  const dropTag = () => {
    if (fillTag) tagKeyed.current = !!keyboardAt()?.closest(fillMenu ? '[data-fill-tag], .de-ctx' : '[data-fill-tag]')
    setFillTag(null)
    setFillMenu(null)
  }
  // (once they are gone: the menu, drawn again, would take it back)
  useLayoutEffect(() => {
    if (!fillTag && tagKeyed.current) focusGrid()
    tagKeyed.current = false
  }, [fillTag]) // eslint-disable-line react-hooks/exhaustive-deps
  const dropTagNow = useRef(dropTag)
  dropTagNow.current = dropTag
  // What is being filled goes with its rows and columns (`holdCells`); nothing is filled from cells that are gone, deleted
  // or cut away. The tag of a fill goes as after an edit made here: it would write over what somebody else did.
  useEffect(
    () =>
      client.on('collab:xlsx', (res) => {
        const x = res.relocated
        const [from] = fillRef.current?.src.cells ?? []
        if (fillRef.current && (!from || (x?.kind === 'move' && !res.rebased && x.from === pathOf(sid) && overlaps(x.range, from)))) endFill()
        else if (fillRef.current) {
          const to = fillEnd()
          setFillTo((was) => (to ? (was?.r === to.r && was.c === to.c ? was : to) : null))
        }
        const tag = tagNow.current
        if (!tag) return
        const ext = filledNow(tag)?.ext
        // (`sheetwide`: the range stands for the sheet, a column's width say; rows put in or deleted move them, no more)
        const theirs = res.remote && !res.sheets && (res.relocated ? res.relocated.kind !== 'shift' : !res.sheetwide) && res.sheet === place()
        if (ext && !(theirs && overlaps(res.range, ext))) return
        tag.held.cells = undefined
        dropTagNow.current()
      }),
    [client, sheet], // eslint-disable-line react-hooks/exhaustive-deps
  )
  // What is typed and not entered holds addresses as a cell's formula does: the formula in the editor, with the
  // reference being pointed at, and the text of a box that takes one, follow what a collaborator moves or renames.
  const pathOf = useCallback((id: string) => (client.info.xlsx as WorkbookMeta).sheets[store.indexOf(id)]?.path ?? '', [client, store])
  useEffect(
    () =>
      client.on('collab:xlsx', (res) => {
        const f = res.follows
        if (!f) return
        const idAt = (path: string) => store.idOf((client.info.xlsx as WorkbookMeta).sheets.findIndex((x) => x.path === path))
        const pd = pointDrag.current
        const on = editNow.current?.point?.sheet
        const at = pd && on !== undefined ? f.cell(pathOf(on), pd.ar, pd.ac) : null
        if (pd && at) pointDrag.current = { ...pd, ar: at.r, ac: at.c }
        setEdit((e) => e && followEdit(e, f, pathOf, idAt))
      }),
    [client, store, setEdit, pathOf],
  )
  /** a box that takes a reference follows too (`change` is given the reference, without `=` or `#`) */
  const followBox = useCallback(
    (apply: (change: (body: string) => string) => void) =>
      client.on('collab:xlsx', ({ follows: f }) => {
        if (f) apply((body) => followTyped(body, (g) => f.text(g, pathOf(sid))).text)
      }),
    [client, pathOf, sid],
  )
  // (before the selection follows what a collaborator moved: told in the order the listeners were added)
  useEffect(() => {
    const drop = (res: XlsxEditResult) => {
      const x = res.relocated
      // (`rebased`: an edit made again around a collaborator's, which the selection has followed already)
      if (x?.kind !== 'shift' || x.n >= 0 || res.rebased || x.sheet !== meta.sheets[sheet]?.path) return
      setSelState((was) => withoutDeleted(was, x.axis, x.at, -x.n))
    }
    store.watching.add(drop)
    return () => void store.watching.delete(drop)
  }, [store, meta, sheet])
  const cm = useCommentsCtl()
  // (a comment written here is the last thing done, and none that is done again)
  useEffect(() => cm?.onOwnWrite(() => {
    store.lastCommand.forget()
    // (as after any edit: the fill is no longer the last step, which is all the tag could take back)
    setFillTag(null)
    setFillMenu(null)
  }), [cm, store])
  const cmState = useCommentsState(cm)
  const cmCells = useMemo(() => commentCells(cm, meta.sheets[sheet]?.path, cmState.active), [cm, cmState, meta.sheets, sheet])
  const cmAt = (r: number, c: number) => {
    const m = mergeAt(r, c)
    return cmCells.get(m ? m.r0 * 16384 + m.c0 : r * 16384 + c)
  }
  const resting = useResting()
  // (a cell the keyboard came to shows its note as one the pointer rests on; a click shows the thread in the panel)
  const byKey = useRef(false)
  /** the edge being dragged; `px`: what it was dragged to, and `on`: the sizes that was given to */
  const [resizing, setResizing] = useState<{ axis: 'col' | 'row'; i: number; start: number; size: number; px?: number; on?: Axis } | null>(null)

  const { rowAxis, colAxis } = s
  const drawings = useSheetDrawings(client, sheet, store.edits, store.signs)
  // the sheet reaches as far as its drawings, past its last filled cell
  const boxes = useNoteBoxes(client, sheet, meta.sheets[sheet]?.path, cmState.rev)
  const notes = useMemo(() => (boxes.length ? shownNotes(boxes, cm?.threads() ?? []) : []), [boxes, cm, cmState])
  const sparks = useSheetSparklines(client, sheet, store.edits)
  const sparkCells = useMemo(() => sparks.list.map((x) => ({ from: { c: x.c, r: x.r, dx: 0, dy: 0 }, to: { c: x.c + 1, r: x.r + 1, dx: 0, dy: 0 } })), [sparks])
  const drawn = drawingExtent([...drawings, ...notes, ...sparkCells], colAxis, rowAxis)
  // (a sheet may be saved without headings: nothing of them takes room then)
  const headW = s.headings ? Math.max(40, 12 + 7 * String(Math.max(s.rows, 1000)).length) : 0
  const headH = s.headings ? HEAD_H : 0
  // the margin of the outline, beside the row headers and above the column headers (with room for its level buttons)
  const outline = useMemo(() => outlineSides(s.outline), [s.outline])
  /** a button of the margin pressed while the outline is read again */
  const foldLater = useRef<{ s: SheetState; axis: 'rows' | 'cols'; asked: FoldAsked } | null>(null)
  const MW = Math.max(outline.rows.size, outline.cols.size && !headW ? 16 : 0)
  const MH = Math.max(outline.cols.size, outline.rows.size && !headH ? 16 : 0)
  const HW = MW + headW
  const HH = MH + headH
  useEffect(() => {
    const at = s.layouts
    if (!s.done || s.outlineAt === at) return
    client.call('xlsx.outline', place()).then(
      (o) => {
        if (s.layouts !== at || s.outlineAt === at) return
        s.outline = o
        s.outlineAt = at
        store.emit()
      },
      (e: Error) => {
        foldLater.current = null
        console.warn('[office-engine] outline not read:', e.message)
      },
    )
  }, [s, s.done, s.layouts]) // eslint-disable-line react-hooks/exhaustive-deps
  const viewW = Math.max(0, size.w - HW)
  const viewH = Math.max(0, size.h - HH)
  // the rows / columns frozen, as far as they are shown: see `frozenShown`
  const frozen = { rows: frozenShown(rowAxis, s.frozen.rows, viewH), cols: frozenShown(colAxis, s.frozen.cols, viewW) }
  rowAxis.count = Math.max(s.rows + (s.done ? 20 : 1), rowAxis.end(), Math.ceil(viewH / rowAxis.def) + 1, frozen.rows + 1, sel.fr + 2, drawn.rows + 1)
  colAxis.count = Math.max(s.cols + 3, 26, Math.ceil(viewW / Math.max(1, colAxis.def)) + 1, frozen.cols + 1, sel.fc + 2, drawn.cols + 1)
  const frozenW = colAxis.pos(frozen.cols)
  const frozenH = rowAxis.pos(frozen.rows)
  const totalW = colAxis.total()
  const totalH = rowAxis.total()

  // virtual scroll with clamped spacer height (browsers cap element size)
  const spacerW = HW + totalW
  const spacerH = Math.min(HH + totalH, MAX_SCROLL_PX)
  const maxLogicalY = Math.max(0, HH + totalH - size.h)
  const maxScrollY = Math.max(0, spacerH - size.h)
  // Past the spacer's cap the wheel and the keys still move by the pixels they say, and the scroll bar spans the sheet
  // (`ScrollMap`): the place in the sheet is the box's scroll position and a difference
  scroll.map.fit(maxLogicalY, maxScrollY, size.h, 1)
  const scrollY = Math.max(0, Math.min(maxLogicalY, scroll.map.capped ? scroll.y + scroll.off : scroll.y))
  /** the place in the sheet shown now, which `scrollY` follows a frame later */
  const placeNow = () => Math.min(maxLogicalY, scroll.now())
  // (from the right, the browser counts from 0 down)
  const scrollX = way * scroll.x

  const mainOx = frozenW + scrollX
  const mainOy = frozenH + scrollY
  const mainW = Math.max(0, viewW - frozenW)
  const mainH = Math.max(0, viewH - frozenH)
  const r0 = rowAxis.index(mainOy)
  const r1 = Math.min(rowAxis.count - 1, rowAxis.index(mainOy + mainH))
  const c0 = colAxis.index(mainOx)
  const c1 = Math.min(colAxis.count - 1, colAxis.index(mainOx + mainW))
  // the rows fitted beyond the view: a page each way at least, so that PageDown / PageUp know how high they are
  const margin = Math.max(FIT_MARGIN, Math.ceil(mainH / rowAxis.def) + 1)

  // merges touching the visible area (+ frozen panes)
  const visMerges = useMemo(() => {
    const inRange = (m: Merge) =>
      (m.r1 >= r0 && m.r0 <= r1) || m.r0 < frozen.rows ? (m.c1 >= c0 && m.c0 <= c1) || m.c0 < frozen.cols : false
    return s.merges.filter(inRange)
  }, [s.merges, r0, r1, c0, c1, frozen.rows, frozen.cols])

  useEffect(() => {
    if (frozen.rows) store.ensure(sheet, rowAxis.skip, frozen.rows - 1)
    store.ensure(sheet, Math.max(0, r0 - margin), r1 + Math.max(40, margin))
    // (what a merged cell shows is in its first row: above the view, or hidden in a stretch that is not read whole)
    for (const m of visMerges) store.ensure(sheet, m.r0, m.r0)
  })

  useEffect(() => {
    let live = true
    const { r: ar, c: ac } = act
    client.call('xlsx.cell', place(), ar, ac).then((d) => live && setDetail({ r: ar, c: ac, d }), () => {})
    return () => {
      live = false
    }
    // (and again after an edit of the sheet, a collaborator's too, or values computed again: the bar showed what was there before)
  }, [client, sheet, act.r, act.c, s.done, detailTick, s.edits, store.edits]) // eslint-disable-line react-hooks/exhaustive-deps

  // (a format pasted, taken back, or changed by somebody else may lock a cell, or open one)
  useEffect(() => {
    const at = s.edits
    if (!s.unlocked || at === s.unlockedAt) return
    let live = true
    // (not at each of the entries of somebody who types: a sheet may have many rows)
    const wait = setTimeout(() => void client.call('xlsx.unlocked', place()).then((u) => live && u && ([s.unlocked, s.unlockedAt] = [u, at]), () => {}), 200)
    return () => {
      live = false
      clearTimeout(wait)
    }
  }, [client, sid, s.edits]) // eslint-disable-line react-hooks/exhaustive-deps

  const styles = meta.styles
  const basePx = fontPx(meta.baseFont.fontSize, 14.67)
  // the host's fonts the workbook is set in are loaded: numbers fitted to their columns before one arrived (or before
  // the page's own web font did) are fitted again
  const fonts = useDocFonts()
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const stacks = useMemo(() => new Set([meta.baseFont, ...styles].map((x) => x?.fontFamily).filter((f): f is string => typeof f === 'string')), [styles.length])
  // (a workbook without a border has no edges to look for)
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const bordered = useMemo(() => styles.some((x) => x && PADS.some(([side]) => x[side] !== undefined)), [styles.length])
  // how far a tilted text or box may reach past its cell, to the right and to the left as seen, in heights of its row
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const tilts = useMemo(() => {
    const cot = (rot: number) => leanBy(Math.abs(rot), 1)
    const rots = styles.map((x) => tiltOf(x)).filter((x) => x)
    return rots.length ? { right: Math.max(...rots.map(cot)), left: Math.max(0, ...rots.filter((x) => x < 0).map(cot)) } : undefined
  }, [styles.length])
  const fontsKey = `${fonts.ready(stacks)}|${fonts.gen}`
  const lastFonts = useRef(fontsKey)
  if (lastFonts.current !== fontsKey) {
    lastFonts.current = fontsKey
    forgetWidths()
    forgetHeights()
  }
  const mergeAt = (r: number, c: number) => s.merges.find((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1)

  // A width of an imported text file is made wide enough for its longest text in the font drawn with (a fallback for
  // Calibri is wider, and cut the last digit of a code). The view's alone: nothing is written, the file is not edited.
  const measured = useRef(new Map<string, number>())
  useLayoutEffect(() => {
    let changed = false
    for (const f of s.fits) {
      const key = `${fontsKey} ${f.fit}`
      let text = measured.current.get(key)
      if (text === undefined) measured.current.set(key, (text = Math.ceil(textWidth(f.fit!, {}, meta.baseFont as Record<string, string>, basePx))))
      const px = widenedColumn(text, f.w)
      for (let c = f.min; c <= f.max; c++) {
        const now = s.colAxis.own(c)
        // (only a width that is still the file's guess, or what was given here before: not one a drag is setting)
        if (now === px || (now !== f.w && now !== s.widened.get(c))) continue
        s.colAxis.set(c, px)
        s.widened.set(c, px)
        // (a column of the default width stays one that grows for the numbers typed in it)
        if (f.w === s.colAxis.def) s.autoW.set(c, px)
        changed = true
      }
    }
    if (changed) store.emit()
    // (again when the columns to measure, a font or the widths changed: not at every draw, scrolling ones too)
  }, [s.fits, fontsKey, colAxis, colAxis.version, meta.baseFont, basePx]) // eslint-disable-line react-hooks/exhaustive-deps

  // what a row needs is found once: until its cells are read again, a column's width or a merge changes, a font arrives
  const needsFor = [colAxis, colAxis.version, s.merges, fontsKey]
  if (needsFor.some((x, i) => x !== s.needsFor[i])) {
    s.needs = new WeakMap()
    s.needsFor = needsFor
  }
  /** the height the largest font of a row's cells needs */
  const fontNeed = (cells: CellOut[]) =>
    cells.reduce((h, x) => {
      const size = (styles[x[2]] as Record<string, string | number> | undefined)?.fontSize
      return size === undefined ? h : Math.max(h, fontRowHeight(fontPx(size, basePx), basePx))
    }, 0)
  /** finds what the fonts and the turned and wrapped cells of these rows need (`rowfit.ts`), and keeps it in `s.needs` */
  const findNeeds = (rows: { r: number; cells: CellOut[]; setRows?: boolean }[]) => {
    if (!rows.length) return
    const first = rows.reduce((a, x) => Math.min(a, x.r), Infinity)
    const last = rows.reduce((a, x) => Math.max(a, x.r), 0)
    const merges = s.merges.filter((m) => m.r1 >= first && m.r0 <= last)
    const base = meta.baseFont as Record<string, string>
    const need = rows.map((x) => fontNeed(x.cells))
    const wrapped: Wrapped[] = []
    const rowOf: number[] = []
    const pads: CellPads[] = []
    rows.forEach(({ r, cells, setRows }, i) => {
      for (const [c, text, si, kind, , runs] of cells) {
        const own = styles[si] as Record<string, string | number> | undefined
        const fit = cellFit(own, kind, text)
        if (!fit || !cellAsks(fit, merges.find((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1), !!setRows)) continue
        // the box the cell is drawn in (`boxOf`): with what a conditional format gives it, borders and an icon
        const look = store.look(sheet, r, c)
        const css = (lookCss(own, look) ?? {}) as Record<string, string | number>
        const box = cellPads(css)
        if (fit === 'turned') need[i] = Math.max(need[i], boxedHeight(rotatedHeight(shownText(text, css), css, base, basePx, Number(css.textRotate)), box))
        // (a hidden column shows nothing to make room for)
        else if (!colAxis.hidden(c)) {
          const width = colAxis.own(c) * colAxis.scale - box.left - box.right - (look?.icon && !look.hide ? ICON_ROOM : 0)
          wrapped.push({ text, css, width, parts: runs?.map((x) => ({ t: x.t, css: runCss(x) })) })
          rowOf.push(i)
          pads.push(box)
        }
      }
    })
    wrapHeights(wrapped, base, basePx).forEach((h, k) => (need[rowOf[k]] = Math.max(need[rowOf[k]], boxedHeight(h, pads[k]))))
    rows.forEach((x, i) => s.needs.set(x.cells, need[i]))
  }

  // Rows that say no height show their turned and wrapped text whole, as Excel fits them when it opens the file. In the
  // view only: nothing is written, and the file still leaves the height to who opens it. A row grown above what is in
  // view must not move it: the scroll position follows the first row that starts in view.
  const scrollTo = useRef<number | null>(null)
  const anchor = useRef<{ axis: Axis; r: number; off: number } | null>(null)
  // After the rows were sized anew: the row that was on top and where it was, held while the rows of the view are read
  // again. The hold ends when they are read, and at once when the reader scrolls (the grid is no longer where the view
  // put it: `top`) or selects another cell (`at`); nothing else is waited for.
  const pin = useRef<{ r: number; off: number; top: number | null; at: string | null } | null>(null)
  /** a scroll that is not the view's own ends what it holds (`pin`) */
  const onScrolled = () => {
    const top = pin.current?.top
    if (top != null && Math.abs(placeNow() - top) > 2) pin.current = null
  }
  // the note of the active cell, which describes it to a screen reader
  const noted = cmAt(act.r, act.c)
  const notedThread = useMemo(() => (noted ? cm?.threads().find((t) => t.root.id === noted) : undefined), [cm, cmState, noted])
  // (what is typed puts the note of the cell away, and it stays away after Escape, till the cell is come to again)
  useEffect(() => void (edit && resting.hide()), [!edit]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (byKey.current) resting.rest(cmAt(act.r, act.c) ?? null)
  }, [act.r, act.c]) // eslint-disable-line react-hooks/exhaustive-deps
  const selected = `${sel.ar} ${sel.ac} ${sel.fr} ${sel.fc}`
  useLayoutEffect(() => {
    const to = scrollTo.current
    const el = scrollRef.current
    // (taken or dropped at once: a sheet too small to scroll now must not be scrolled when it grows again)
    scrollTo.current = null
    if (to === null || !el) return
    // (moved by a fit of rows: drawn where it is now, not a frame later when the scroll is read)
    if (maxLogicalY > 0) scroll.to(Math.max(0, Math.min(to, maxLogicalY)), true)
    if (pin.current) pin.current.top = placeNow()
  })
  useLayoutEffect(() => {
    const el = scrollRef.current
    if (!el) return
    const hold = pin.current
    if (hold) {
      hold.at ??= selected
      if (hold.at !== selected || (hold.top !== null && Math.abs(placeNow() - hold.top) > 2)) pin.current = null
    }
    const was = anchor.current
    // the rows were sized anew (an edit of the layout): those fitted above the view are not yet, the same row stays on top
    if (was && was.axis !== rowAxis && (s.fitted === was.axis || pin.current) && scrollY > 0) {
      anchor.current = null
      // (the sheet may end above that row now)
      const r = Math.max(0, Math.min(was.r, s.rows - 1))
      pin.current = { r, off: was.off, top: null, at: selected }
      scrollTo.current = rowAxis.pos(r) - frozenH - was.off
      store.emit()
      return
    }
    const held = pin.current
    let at = held?.r ?? Math.max(frozen.rows, rowAxis.index(mainOy))
    if (!held && rowAxis.pos(at) < mainOy) at++
    const off = held?.off ?? rowAxis.pos(at) - mainOy
    anchor.current = { axis: rowAxis, r: at, off }
    // (a scroll not read yet: what is drawn is not what shows; fitted when it is)
    if (Math.abs(placeNow() - scrollY) > 2) return
    // the selected cell, shown whole, stays so (the keys just went to it, and rows above it grow now that they are read)
    const seen = act.r >= at && rowAxis.pos(act.r + 1) <= mainOy + mainH
    let grew = false
    const fit: { r: number; base: number; cells: CellOut[]; setRows?: boolean }[] = []
    for (const [a, b] of [[rowAxis.skip, frozen.rows - 1], [Math.max(frozen.rows, r0 - margin), Math.min(rowAxis.count - 1, r1 + margin)]]) {
      for (const r of rowAxis.shown(a, b)) {
        const block = s.blocks.get(Math.floor(r / BLOCK))
        if (!block || block.stale || (!block.complete && !block.rows.has(r))) continue
        // (a hidden row is not fitted: it would show again)
        if (rowAxis.hidden(r) || block.fixed.has(r) || (resizing?.axis === 'row' && resizing.i === r)) continue
        const base = rowAxis.def
        if (base) fit.push({ r, base, cells: store.drawnRow(sheet, r) ?? NO_CELLS, setRows: block.setRows })
      }
    }
    findNeeds(fit.filter((x) => x.cells.length && !s.needs.has(x.cells)))
    for (const { r, base, cells } of fit) {
      const h = fittedHeight(base, s.needs.get(cells) ?? 0)
      if (h === rowAxis.size(r)) continue
      rowAxis.set(r, h)
      grew = true
    }
    if (held) {
      // (read and fitted: the view is held by what is in it again. Rows past the sheet's last are never asked for)
      let read = true
      for (const b of blocksOf(rowAxis, r0, Math.min(r1, s.rows - 1))) read &&= s.blocks.has(b) && !s.blocks.get(b)!.stale
      if (read) pin.current = null
    }
    if (!grew) return
    s.fitted = rowAxis
    anchor.current = { axis: rowAxis, r: at, off }
    if (scrollY > 0) {
      const top = rowAxis.pos(frozen.rows)
      let to = rowAxis.pos(at) - top - off
      if (seen) to = Math.max(to, Math.min(rowAxis.pos(act.r) - top, rowAxis.pos(act.r + 1) - top - mainH))
      scrollTo.current = to
    }
    store.emit()
  })
  const rect = selectedCells(sel, s.merges)
  // several ranges (`selection.ts`): `rect` is the one with the active cell, `rects` all of them
  const many = !!sel.rest
  const others = useMemo(() => sel.rest?.map((a) => selectedCells(a, s.merges)), [sel.rest, s.merges])
  const rects = useMemo(() => {
    const all = others ? [...others] : []
    all.splice(sel.at ?? all.length, 0, rect)
    return all
  }, [others, sel.at, rect.r0, rect.c0, rect.r1, rect.c1]) // eslint-disable-line react-hooks/exhaustive-deps
  const rectsKey = many ? rects.map((g) => `${g.r0},${g.c0},${g.r1},${g.c1}`).join(';') : ''
  const picks = (r: number, c: number) => rects.some((g) => within(g, r, c))
  /** what the selected rows / columns are, where all ranges are of a kind */
  const whole = areasOf(sel).every((a) => a.whole === sel.whole) ? sel.whole : undefined
  const toLastRow = areasOf(sel).some((a) => a.whole === 'col' || a.whole === 'all')
  useEffect(() => onSelection(rects, { r: act.r, c: act.c }, toLastRow), [onSelection, rect.r0, rect.c0, rect.r1, rect.c1, rectsKey, act.r, act.c, toLastRow]) // eslint-disable-line react-hooks/exhaustive-deps
  const oneCell = isOneCell(rect, s.merges)
  // the name of the cells selected, in the Name box instead of their address
  const [named, setNamed] = useState<{ of: string; name?: string } | null>(null)
  const pickedAt = { r0: rect.r0, c0: rect.c0, r1: sel.whole === 'col' ? MAX_ROW : rect.r1, c1: sel.whole === 'row' ? MAX_COL : rect.c1 }
  const pickedKey = `${sid}:${pickedAt.r0}:${pickedAt.c0}:${pickedAt.r1}:${pickedAt.c1}:${many}`
  useEffect(() => {
    let live = true
    // (several ranges show their active cell)
    if (many) return setNamed(null)
    const ask = (g: Range) => client.call('xlsx.nameOf', place(), g)
    void (async () => {
      // (a merged cell is named by all of its cells, or by its first)
      const name = (await ask(pickedAt)) ?? (oneCell && actM ? await ask({ r0: act.r, c0: act.c, r1: act.r, c1: act.c }) : undefined)
      if (live) setNamed(name ? { of: pickedKey, name } : null)
    })().catch(() => {})
    return () => {
      live = false
    }
  }, [client, pickedKey, oneCell, s.edits, store.edits]) // eslint-disable-line react-hooks/exhaustive-deps
  const selectedName = named?.of === pickedKey ? named.name : undefined
  // What a command is used on later (after a wait, at the end of a drag) is kept as what was meant, the selection or its
  // whole range: a rectangle taken now stops at the rows there are now.
  const selRef = useRef(rect)
  selRef.current = meantRange(sel, rect)
  /** every selected range, with what each is whole of */
  const areasRef = useRef((): [Range, Selection['whole']][] => [])
  areasRef.current = () => areasOf(sel).map((a) => [meantOf(a), a.whole])
  wholeRef.current = sel.whole
  // collaboration: share the selection, show the collaborators' ones
  useEffect(() => publishLocal(client, { sheet, range: rect, ar: sel.ar, ac: sel.ac, ...(many ? { ranges: [rect, ...rects.filter((g) => g !== rect)].slice(0, MAX_JOINED) } : {}) }), [client, sheet, rect.r0, rect.c0, rect.r1, rect.c1, rectsKey, sel.ar, sel.ac]) // eslint-disable-line react-hooks/exhaustive-deps
  const peers = useSyncExternalStore(
    (fn) => subscribePeers(client, fn),
    () => getPeers(client),
  )
  const sheetPath = meta.sheets[sheet]?.path
  const peerSels = peers.flatMap((p) => {
    const x = p.presence as { k?: string; sheet?: string; range?: Range; ranges?: Range[]; ar?: number; ac?: number } | undefined
    if (x?.k !== 'xlsx' || x.sheet !== sheetPath || !x.range) return []
    return [{ ...p, ranges: peerRanges(x.ranges, x.range, MAX_JOINED), ar: x.ar ?? x.range.r0, ac: x.ac ?? x.range.c0 }]
  })

  useLayoutEffect(() => {
    hold.current = false
    const el = scrollRef.current
    if (el && s.scrollPos) {
      el.scrollLeft = s.scrollPos.x
      scroll.to(s.scrollPos.y, true)
    }
    // the grid's keyboard input is a hidden text field (see `de-cell-sink`): a view that cannot edit has none
    const target = (editable ? editRef.current : null) ?? el ?? null
    const to = store.focusGrid
    if (to === 'name' || to === 'left') {
      store.focusGrid = false
      if (to === 'name') nameRef.current?.focus({ preventScroll: true })
      // (the field that was clicked went with the grid before, a font size: the keyboard is not left nowhere. Asked after
      // the click: while the cell is left, nothing has the keyboard yet)
      else setTimeout(() => (!docOf(target).activeElement || docOf(target).activeElement === docOf(target).body) && target?.isConnected && target.focus({ preventScroll: true }))
    } else takeFocus(target)
    return () => {
      if (el?.isConnected) s.scrollPos = { x: el.scrollLeft, y: scroll.now() }
    }
  }, []) // eslint-disable-line react-hooks/exhaustive-deps

  // The last press was on a chart, a picture or a shape over the cells. It selects nothing here, and no key empties
  // or writes over a cell until one is chosen again, or that drawing is gone (another in the room removed it).
  const aside = useRef<{ like: string; count: number } | null>(null)
  const like = (d: ShownDrawing) => [d.kind, d.chart, d.target].join('|')
  /** how many of its kind lie on the sheet (one whose rows are deleted or hidden does not) */
  const alike = (k: string) => drawings.filter((d) => like(d) === k && drawingBox(d, colAxis, rowAxis)).length
  const isAside = () => {
    const a = aside.current
    if (a && alike(a.like) < a.count) aside.current = null
    return !!aside.current
  }
  const refuseAside = () => {
    if (isAside()) setToast(str.xlsx.overCells)
    return isAside()
  }
  const setSel = (next: Selection) => {
    // (whole columns / rows keep their corner: moved to the first cell of a merged title, it would take the title's other columns in)
    const m = next.whole === 'col' || next.whole === 'row' ? undefined : mergeAt(next.ar, next.ac)
    if (m) next = { ...next, ar: m.r0, ac: m.c0 }
    setFillTag(null)
    setFillMenu(null)
    aside.current = null
    setSelState(next)
  }
  /**
   * the selection from the active cell to this one, of cells: a selection made by cells is one of cells. `keys`: how
   * many rows and columns the keyboard moved its end by; whole columns taken further to the side stay whole columns,
   * rows alike.
   */
  const extendTo = (r: number, c: number, keys?: { dr: number; dc: number }) => {
    aside.current = null
    setSelState((p) => {
      const at = toSheetEnd(p, s.rows, s.cols)
      const whole = (at.whole === 'col' && keys?.dr === 0) || (at.whole === 'row' && keys?.dc === 0) ? at.whole : undefined
      return { ...p, fr: whole === 'col' ? at.fr : r, fc: whole === 'row' ? at.fc : c, from: undefined, whole }
    })
  }
  /**
   * While a sheet is read, the last row of a selection of whole columns is not known, nor the last column of whole
   * rows (both of the whole sheet). What has to name such an end waits for it, and says so: `names`, the end the
   * command names (`any`: either). True: not now.
   */
  const unended = (names: 'rows' | 'cols' | 'any' = 'any', meant: Selection = sel) => {
    const rows = areasOf(meant).some((a) => a.whole === 'col' || a.whole === 'all')
    const cols = areasOf(meant).some((a) => a.whole === 'row' || a.whole === 'all')
    if (s.done || !(names === 'rows' ? rows : names === 'cols' ? cols : rows || cols)) return false
    store.say(str.xlsx.sheetLoading)
    return true
  }

  /**
   * `Shift+F8`, the way to several ranges without a mouse: `new`, the next cell gone to is one more range; `moving`,
   * it is that range that is moved about. `addOn` shows it.
   */
  const adding = useRef<'new' | 'moving' | null>(null)
  const [addOn, setAddOn] = useState(false)
  const setAdding = (mode: 'new' | 'moving' | null) => {
    adding.current = mode
    setAddOn(!!mode)
  }
  useEffect(() => setAdding(null), [sid])
  /** to one cell, by the keys: it is the selection, or in add mode one of its ranges */
  const moveTo = (r: number, c: number) => {
    const cell = { ar: r, ac: c, fr: r, fc: c }
    if (!adding.current) return setSel(cell)
    setSel(adding.current === 'new' ? addArea(sel, cell) : inPlace(sel, cell))
    setAdding('moving')
  }

  // ---------------------------------------------------------------- several ranges

  /** a command that takes one range: said, and not done, of several */
  const oneRange = () => {
    if (many) setToast(str.xlsx.oneRange)
    return !many
  }
  /**
   * The rows (columns) a command on rows (columns) is for, as runs: every such command asks here. null: a selected range
   * names no rows (columns) of its own and would stand for all of them, so the command is not offered, and not done:
   * whole columns (rows) always, the whole sheet beside other ranges or when a command is done again (F4).
   */
  const linesFor = (axis: 'row' | 'col', unhide = false) => (!unhide && areasOf(sel).some((a) => a.whole === (axis === 'row' ? 'col' : 'row') || (a.whole === 'all' && (many || store.lastCommand.repeating))) ? null : linesOf(rects, axis))
  /** one command writes so many ranges at most: said, and not done, of more */
  const fewEnough = (n: number) => {
    if (n > MAX_JOINED) setToast(str.xlsx.tooManyRanges(MAX_JOINED))
    return n <= MAX_JOINED
  }
  /** one command on each of several ranges: done all or none, one step of Undo (in a room too) */
  const onEach = async (ops: SheetOp[]) =>
    fewEnough(ops.length) && (ops.some((op) => SHIFTS.has(op.op)) ? inTurn(sendEach(ops)) : sendEach(ops)())
  const sendEach = (ops: SheetOp[]) => () => run(client.call('xlsx.sheetOps', place(), ops, true), 'edit', ops.every((op) => CELLS_KEPT.has(op.op)) ? 'carries' : 'forgets')
  /** the cells a command on `a` is meant for (see `meantRange`) */
  const meantOf = (a: Area) => meantRange(a, selectedCells(a, s.merges))

  // ---------------------------------------------------------------- rendering helpers

  // Frozen panes split a row between regions. Keep the painted cells where they are and let
  // the row next to its header own them in column order. The headers take index 1 on each axis.
  const gridId = useId()
  const listId = useId()
  /** the last key pressed was Ctrl+Shift+V */
  const valuesKey = useRef(false)
  const [wayOut] = useState(() => new WayOut())
  const noteId = useId()
  const cellId = (r: number, c: number) => `${gridId}-${r}-${c}`

  /** the format of a place: its cell's, else its row's or column's own */
  const styleAt = (r: number, c: number): number => {
    const row = store.row(sheet, r)
    return (row && rowIndex(row).at.get(c)?.[2]) ?? store.placeStyle(sheet, r, c)
  }

  // (asked for each tilted cell and those beside it: a sheet may have very many merged ones)
  const mergeIndex = useMemo(() => (tilts ? new MergeIndex(s.merges) : undefined), [tilts, s.merges])
  /** the degrees the box of a place leans by: one with a text, not merged (`slant.ts`) */
  const leans = (r: number, c: number): number => {
    const row = tilts && store.drawnRow(sheet, r)
    const cell = row && rowIndex(row).at.get(c)
    if (!cell || cell[1] === '' || !tiltOf(styles[cell[2]])) return 0
    const rot = leanOf(lookCss(styles[cell[2]], store.look(sheet, r, c)))
    return rot && !mergeIndex!.over(r, r).some((m) => m.c0 <= c && m.c1 >= c) ? rot : 0
  }

  /** the lines of the borders about the cells [rr0, rr1] × [cc0, cc1] */
  function edges(rr0: number, rr1: number, cc0: number, cc1: number, rowSide: [number, number], colSide: [number, number], ox: number, oy: number): Line[] {
    // the shown rows / columns, with the one before and the one after
    const shown = (axis: Axis, a: number, b: number) => [axis.prev(a - 1), ...axis.shown(a, b), Math.min(MAX_ROWS, axis.next(b + 1))]
    const rows = shown(rowAxis, rr0, rr1)
    const cols = shown(colAxis, cc0, cc1)
    const near = s.merges.filter((m) => m.r1 >= rows[0] && m.r0 <= rows[rows.length - 1] && m.c1 >= cols[0] && m.c0 <= cols[cols.length - 1])
    const merged = new Map<number, Merge>()
    for (const m of near)
      for (const r of rowAxis.shown(Math.max(m.r0, rows[0]), Math.min(m.r1, rows[rows.length - 1])))
        for (const c of colAxis.shown(Math.max(m.c0, cols[0]), Math.min(m.c1, cols[cols.length - 1]))) merged.set(r * 16384 + c, m)
    const own = (r: number, c: number, side: Side) => {
      const said = store.look(sheet, r, c)?.css
      const line = lineOf(said?.[side] !== undefined ? said : styles[styleAt(r, c)], side)
      // (of a box that leans, only the bottom is on the edge of its place)
      return line && tilts && side !== 'borderBottom' && leans(r, c) ? undefined : line
    }
    const held = (r: number, c: number) => {
      const row = store.row(sheet, r)
      return !!row && rowIndex(row).at.has(c)
    }
    return borderLines(rows, cols, (r) => rowAxis.pos(r), (c) => colAxis.pos(c), (r, c, side, next) => {
      // (nothing across a freeze line that does not show beside this pane: `paneSide`)
      if (r < Math.max(0, rowSide[0]) || r > rowSide[1] || c < Math.max(0, colSide[0]) || c > colSide[1]) return undefined
      // (a merged cell's edge rows / columns may be hidden: theirs is the edge all the same)
      return facingBorder(r, c, side, next, merged.get(r * 16384 + c), own, held)
    }, ox, oy)
  }

  /**
   * The cells, gridlines and borders of a pane, kept while nothing they are drawn from changes: moving the selection
   * draws the same ones, so no text run and no border is found again (and React leaves them as they are).
   */
  const drawnLayers = useRef(new Map<string, { from: unknown[]; pane: Pane }>())
  /** the panes of this render: what each of them painted, for what is said of the cells outside their elements */
  const panes: Pane[] = []
  function layers(key: string, rr0: number, rr1: number, cc0: number, cc1: number, ox: number, oy: number, h: number): ReactNode {
    // (the store counts its changes: cells read, edits, sizes, merges; the rest is what a scroll or a font changes)
    const from = [s, store.revision, sparks, rowAxis, rowAxis.version, colAxis, colAxis.version, s.merges, styles.length, fontsKey, rr0, rr1, cc0, cc1, ox, oy, h, frozen.rows, frozen.cols, scrollX > 0, scrollY > 0, start]
    const had = drawnLayers.current.get(key)
    let pane = had && had.from.length === from.length && had.from.every((x, i) => x === from[i]) ? had.pane : undefined
    if (!pane) {
      const cells = new Map<number, number[]>()
      pane = { el: <Fragment key="layers">{cellLayers(rr0, rr1, cc0, cc1, ox, oy, h, cells)}</Fragment>, cells }
      for (const cols of cells.values()) cols.sort((a, b) => a - b)
      drawnLayers.current.set(key, { from, pane })
    }
    panes.push(pane)
    return pane.el
  }

  function fittedNumber(raw: string, w: number, h: number, css: Record<string, string | number>, format: string | undefined) {
    const base = meta.baseFont as Record<string, string>
    return fitCell(raw, { w: w - indentOf(css), h, format, px: fontPx(css.fontSize, basePx), font: fontOf(css, base, basePx), baseFont: fontOf({}, base, basePx), digit: meta.digit, rot: Number(css.textRotate ?? 0), out: tiltsOut(css), decimal: store.signs?.decimal })
  }

  function cellLayers(rr0: number, rr1: number, cc0: number, cc1: number, ox: number, oy: number, h: number, painted: Map<number, number[]>): ReactNode[] {
    // (the pane's side of each freeze line, once the other side is scrolled: the one place that says it)
    const rowSide = paneSide(frozen.rows, scrollY, rr1 < frozen.rows)
    const colSide = paneSide(frozen.cols, scrollX, cc1 < frozen.cols)
    const out: ReactNode[] = []
    /** cells whose text runs on: after all the others, so that no fill lies over it */
    const running: ReactNode[] = []
    /** by the column a gridline is at the right of, the rows where text runs over it */
    const crossed = new Map<number, Set<number>>()
    const covered = new Set<number>()
    const anchors: Merge[] = []
    /** the boxes that lean with their text: their fills, over those of the cells, their lines, over all, and their rows */
    const leanFills: ReactNode[] = []
    const leanLines: ReactNode[] = []
    const leanRows = new Set<number>()
    for (const m of visMerges) {
      if (m.r1 < rr0 || m.r0 > rr1 || m.c1 < cc0 || m.c0 > cc1) continue
      anchors.push(m)
      for (const r of rowAxis.shown(Math.max(m.r0, rr0), Math.min(m.r1, rr1)))
        for (const c of colAxis.shown(Math.max(m.c0, cc0), Math.min(m.c1, cc1))) covered.add(r * 16384 + c)
    }
    // `room`: the columns a text may run over, from the one after the cell that stops it on the left to the one before
    // that on the right
    const cellEl = (r: number, cell: CellOut, wOverride?: number, hOverride?: number, room?: { left: number; right: number }, merged?: Merge) => {
      const [c, value, si, kind, format, parts, held, filled] = cell
      const cw = wOverride ?? colAxis.size(c)
      const ch = hOverride ?? rowAxis.size(r)
      if (!cw || !ch) return null
      // (a formula shown is not hidden or written over by a rule, nor given an icon; it is at the left)
      const shown = store.look(sheet, r, c)
      const asFormulas = showsFormulas(s)
      const look: typeof shown = asFormulas && shown ? { css: shown.css, bar: shown.bar } : shown
      const spark = sparks.rows.get(r)?.get(c)
      const raw = look?.text ?? value
      const runs = look?.text === undefined ? parts : undefined
      const fill = look?.text === undefined ? filled : look.fill
      // (a rule's font color goes over the one the number format gives)
      const color = look?.css?.color !== undefined ? undefined : look?.text !== undefined ? look.color : format
      const styled = (lookCss(styles[si], look) ?? {}) as Record<string, string | number>
      const css: Record<string, string | number> = asFormulas ? { ...styled, textAlign: 'left' } : styled
      // (the room an icon takes from the text)
      const taken = look?.icon && !look.hide ? ICON_ROOM : 0
      const { textAlign, textRotate, alignItems, whiteSpace, shrinkToFit } = css
      const rot = Number(textRotate ?? 0)
      // a checkbox in place of TRUE or FALSE (its value is what formulas and copies have)
      const box = asFormulas || look?.hide || look?.text !== undefined ? undefined : boxState(css, kind, value, held)
      // (one shrunk to its cell is shown whole; what a rule writes has its own number format)
      const fitted = kind === 1 && raw && (rot || !shrinkToFit) ? fittedNumber(raw, cw - taken, ch, css, look?.text === undefined ? meta.formats[si] : '0') : undefined
      const text = box === undefined ? shownText(fitted?.text ?? raw, css) : ''
      // (the side of the cell its text is at, and whether it reads right to left: `textrun.ts`)
      const rtl = readsRtl(css, kind, raw)
      const justify = JUSTIFY[cellAlign(css, kind, raw)] || 'flex-start'
      // a line of text wider than its cell, or centred over the cells after it, runs over the empty ones (`textrun.ts`)
      let over: { clipPath: string; shift: number } | undefined
      const textW = () => lineWidth(text, css as Record<string, string | number>, meta.baseFont as Record<string, string>, basePx, runs?.map((p) => ({ t: oneLine(p.t), css: runCss(p) })))
      // the box the text is drawn in, and the columns it may be seen over (`textrun.ts`: the PDF and the web page too)
      const pads = cellPads(css)
      const place = textPlace(c, css, kind, taken ? undefined : room, (cc) => styles[styleAt(r, cc)])
      // "Fill": the text again and again, over its cell or the empty ones after it set the same way
      let times = 1
      // text runs over neighbours as it is seen, and they are next to each other as the sheet counts them: offsets as
      // seen, from the grid's ones and back (a box `w` wide at `a`; in a sheet from the left, `a` itself)
      const seen = (a: number, w = 0) => (s.rtl ? -a - w : a)
      if (text && !look?.hide && fills(css) && !fitted?.squeeze && !(fill && text === raw)) {
        const x = colAxis.pos(c)
        const span = place.across === 'fillText' ? colAxis.pos(place.end + 1) - x : cw
        const padL = pads.left + taken
        const padR = pads.right
        const tw = textW()
        times = fillTimes(tw, span - padL - padR)
        if (span > cw) {
          const cell = seen(x, cw)
          const from = seen(x, span)
          // (where the copies are, as the sheet counts)
          const [a, b] = [from + padL, Math.min(from + span, from + padL + tw * times)]
          const lo = seen(a, b - a)
          if ((c < cc0 && lo + b - a <= colAxis.pos(cc0)) || (c > cc1 && x >= colAxis.pos(cc1 + 1))) return null
          over = { clipPath: `inset(0 ${cell + cw - from - span}px 0 ${from - cell}px)`, shift: from - cell }
          if (s.gridLines)
            for (const cc of crossedColumns(c, place.right, lo, lo + b - a, (i) => colAxis.pos(i))) {
              let rows = crossed.get(cc - 1)
              if (!rows) crossed.set(cc - 1, (rows = new Set()))
              rows.add(r)
            }
        }
      } else if (text && !look?.hide && (place.left < c || place.right > c)) {
        const x = colAxis.pos(c)
        const span = place.across ? colAxis.pos(place.end + 1) - x : cw
        const { left: padL, right: padR } = pads
        const tw = textW()
        if (tw > cw - padL - padR + 0.5 || span > cw) {
          const cell = seen(x, cw)
          const from = seen(x, span)
          const x0 = colAxis.pos(place.left)
          const x1 = colAxis.pos(place.right + 1)
          // (where the flex box puts the text)
          const at = from + textStart(span > cw ? 'center' : justify === 'flex-end' ? 'right' : justify === 'center' ? 'center' : 'left', span, tw, padL, padR)
          const lo = seen(at, tw)
          // a cell off the view matters only when its text reaches it
          if ((c < cc0 && Math.min(lo + tw, x1) <= colAxis.pos(cc0)) || (c > cc1 && Math.max(lo, x0) >= colAxis.pos(cc1 + 1))) return null
          const edge = seen(x0, x1 - x0)
          over = { clipPath: `inset(0 ${cell + cw - edge - (x1 - x0)}px 0 ${edge - cell}px)`, shift: from + span / 2 - cell - cw / 2 }
          if (s.gridLines)
            for (const cc of crossedColumns(place.left, place.right, lo, lo + tw, (i) => colAxis.pos(i))) {
              let rows = crossed.get(cc - 1)
              if (!rows) crossed.set(cc - 1, (rows = new Set()))
              rows.add(r)
            }
        }
      }
      if (!over && (c < cc0 || c > cc1) && !merged && room && !tiltOf(css)) return null
      const lean = text ? leans(r, c) : 0
      const style: CSSProperties = {
        ...boxOf(css),
        [start]: colAxis.pos(c) - ox,
        top: rowAxis.pos(r) - oy,
        width: cw,
        height: ch,
        // (`direction: rtl` turns the box's main axis around too)
        justifyContent: rtl ? (justify === 'flex-start' ? 'flex-end' : justify === 'flex-end' ? 'flex-start' : justify) : justify,
        alignItems: (alignItems as string) ?? 'flex-end',
        textAlign: (textAlign as CSSProperties['textAlign']) ?? (rtl ? (cellAlign(css, kind, raw) as CSSProperties['textAlign']) : undefined),
        direction: rtl ? 'rtl' : css.direction ? 'ltr' : undefined,
      }
      // (a box is in the middle of its cell, as TRUE is, unless the cell is aligned)
      if (box !== undefined && !textAlign) style.justifyContent = 'center'
      if (color) style.color = cssColor(color)
      if (taken) style.paddingLeft = pads.left + taken
      // (a word wider than its cell breaks, as on the printed page)
      if (whiteSpace) Object.assign(style, { whiteSpace, overflowWrap: 'break-word' })
      // a merged cell hides the gridlines inside it (its own right / bottom edge lines stay visible)
      if (merged && (!css.background || css.background === 'transparent')) style.background = `linear-gradient(#fff, #fff) ${s.rtl ? '100%' : '0'} 0 / calc(100% - 1px) calc(100% - 1px) no-repeat`
      if (over) Object.assign(style, { overflow: 'visible', clipPath: over.clipPath })
      if (lean) leanBox(r, c, css, lean, cw, ch, style)
      // tilted text goes out over the cells to the right, not over the rows above and below
      const tilt = !lean && !!text && rot !== 0 && Math.abs(rot) < 90 && !whiteSpace && justify === 'flex-start'
      if (tilt) Object.assign(style, { overflow: 'visible', clipPath: 'inset(0 -4000px 0 0)' })
      // shrink to fit: the text scaled down until it fits the cell
      let shrink: CSSProperties | undefined
      const scaled = (by: string): CSSProperties => ({ transform: by, transformOrigin: justify === 'flex-end' ? 'right center' : justify === 'center' ? 'center' : 'left center', whiteSpace: 'nowrap', flex: 'none' })
      // (the spaces a number format leaves at an end are part of its width)
      if (fitted?.squeeze) shrink = { ...scaled(`scaleX(${fitted.squeeze})`), whiteSpace: 'pre' }
      else if (shrinkToFit && text && !rot && !whiteSpace) {
        const w = textWidth(text, css, meta.baseFont as Record<string, string>, basePx)
        const by = shrinkBy(w, cw - pads.left - pads.right - taken)
        if (by < 1) shrink = scaled(`scale(${by})`)
      }
      // vertical Justify and Distributed: wrapped lines over the whole height of the cell (not a text of several sizes,
      // whose lines differ in height)
      let spreadLines: CSSProperties | undefined
      if (text && css.valignSpread && whiteSpace && !look?.hide && !runs?.some((p) => runCss(p)?.fontSize !== undefined)) {
        const line = fontPx(css.fontSize, basePx) * 1.2
        const inner = cw - pads.left - pads.right - taken
        const [high] = wrapHeights([{ text, css, width: inner, parts: runs?.map((p) => ({ t: p.t, css: runCss(p) })) }], meta.baseFont as Record<string, string>, basePx)
        const pitch = spreadPitch(ch - pads.top - pads.bottom, line, Math.round((high - 1) / line))
        // (a line box puts half of what it has over the text above it, half below: taken off the first and the last)
        if (pitch !== undefined) spreadLines = { lineHeight: `${pitch}px`, margin: `${(line - pitch) / 2}px 0` }
      }
      // "Distributed": each line's words spread to both edges, the last line's too; a lone word in the middle
      const lone = !!css.distributed && !/\s/.test(text)
      const block: CSSProperties | undefined =
        css.distributed || spreadLines ? { flex: 'none', width: '100%', ...spreadLines, ...(css.distributed ? { textAlign: lone ? 'center' : 'justify', textAlignLast: lone ? 'center' : 'justify' } : {}) } : undefined
      // a line that does not fit stays at the side it is aligned to, as on paper (`textStart`): shrunk to its cell by
      // the flex box, it would show its start
      // (and a right-to-left one that is at the left: shrunk, it would show its end)
      const anchored: CSSProperties | undefined = !whiteSpace && (rtl || justify !== 'flex-start') ? { flex: 'none' } : undefined
      // the web and mail addresses of a text: links, as the card under the cell says when it is selected
      // (found in the text as it is, where a line break ends an address, and placed in the text as shown)
      const links = kind === 0 && !runs && text ? findLinks(raw).map((l) => (whiteSpace ? l : { ...l, start: oneLineAt(raw, l.start), end: oneLineAt(raw, l.end) })) : undefined
      // Text spilling into the pane and a merge crossing a frozen edge can be painted twice: the pane whose own the
      // cell is names it.
      const visible = r >= rr0 && r <= rr1 && c >= cc0 && c <= cc1
      if (visible) {
        const cells = painted.get(r)
        if (cells) cells.push(c)
        else painted.set(r, [c])
      }
      // the number format fills the width between two parts of the text: one at each edge (a currency sign, its number)
      // (a format of nothing but a fill, `**`, has no text and still shows)
      const spread = fill && text === raw && (text || fill[1].trim()) && !rot && !shrink && !look?.hide ? fill : undefined
      return (
        <div
          key={`${r}:${c}`}
          className={over || lean ? 'de-cell de-ov' : 'de-cell'}
          style={style}
          id={visible ? cellId(r, c) : undefined}
          role="gridcell"
          aria-hidden={!visible || undefined}
          aria-rowindex={r + 2}
          aria-colindex={c + 2}
          aria-rowspan={merged && merged.r1 - r + 1}
          aria-colspan={merged && merged.c1 - c + 1}
        >
          {look && (look.bar || look.icon) && condDecor(look, ch, textAlign as string | undefined, alignItems as string | undefined, str)}
          {/* (in the cell, so over its fill and under its text; of a merged cell, as large as the whole of it) */}
          {spark && sparklineEl(spark, sparks, { left: 0, top: 0, width: cw - 1, height: ch - 1 }, str)}
          {/* (a value its bar or icon stands for is not seen, and still said) */}
          {box !== undefined ? <CellBox on={box} size={boxSize(fontPx(css.fontSize, basePx))} label={str.xlsx.checkbox} onTurn={editable ? (e) => turnClicked(e, r, c) : undefined} /> : text && look?.hide ? <span className="de-cf-said">{text}</span> : spread ? (
            <span className="de-spread">
              <span>{text.slice(0, spread[0])}</span>
              <span className="de-spread-gap" aria-hidden data-with={spread[1].trim() ? spread[1].repeat(Math.min(1000, Math.ceil(cw / 2))) : undefined} />
              <span>{text.slice(spread[0])}</span>
            </span>
          ) : text && (
            <span style={lean ? leaned(lean, cw, ch, textW(), fontPx(css.fontSize, basePx) * 1.2, style.justifyContent, alignItems as string | undefined, pads) : tilt ? tilted(rot, fontPx(css.fontSize, basePx) * 1.2) : rot ? rotated(rot, textW, fontPx(css.fontSize, basePx) * 1.2) : over ? { flex: 'none', ...(over.shift ? { position: 'relative', left: over.shift } : {}) } : (block ?? shrink ?? anchored)}>
              {times > 1 ? (runs ? Array.from({ length: times }, (_, n) => runs.map((x, i) => <span key={`${n}:${i}`} style={runCss(x)}>{oneLine(x.t)}</span>)) : text.repeat(times)) : runs ? runs.map((x, i) => <span key={i} style={runCss(x)}>{whiteSpace ? x.t : oneLine(x.t)}</span>) : links?.length ? linked(text, links, ownColor(css) || !!color) : text}
            </span>
          )}
        </div>
      )
    }
    /** draws the box of a cell that leans by `rot` degrees; `style` keeps what is the text's */
    const leanBox = (r: number, c: number, css: Record<string, string | number>, rot: number, w: number, h: number, style: CSSProperties) => {
      const by = leanBy(rot, h)
      const at = { [start]: colAxis.pos(c) - ox, top: rowAxis.pos(r) - oy, width: w, height: h }
      if (style.background !== undefined) leanFills.push(<div key={`lf${r}:${c}`} className="de-lean" style={{ ...at, background: style.background, transform: `skewX(${-Math.atan(by / h)}rad)` }} aria-hidden />)
      // (Excel shows no diagonal line in such a cell)
      delete style.background
      delete style.backgroundImage
      // the text goes as far as the box does: not over the rows above and below
      Object.assign(style, { overflow: 'visible', clipPath: 'inset(0 -4000px)' })
      leanRows.add(r)
      // the line between two that lean the same way is one, of the right one of them
      const side = (mine: 'borderLeft' | 'borderRight') => {
        const own = lineOf(css, mine)
        const next = mine === 'borderLeft' ? colAxis.prev(c - 1) : colAxis.next(c + 1)
        if (next < 0 || next < colSide[0] || next > colSide[1] || leans(r, next) !== rot) return own
        return mine === 'borderRight' ? undefined : edgeBorder(lineOf(lookCss(styles[styleAt(r, next)], store.look(sheet, r, next)), 'borderRight'), own)
      }
      const drawn = (b: BorderLine) => `${b.w}px ${b.style} ${b.color}`
      const slope = (b: BorderLine | undefined, x: number, key: string) => b && <div key={key} className="de-bd" style={{ left: x - 0.5, bottom: -b.w / 2, width: Math.hypot(by, h), borderTop: drawn(b), transformOrigin: '0 50%', transform: `rotate(${Math.atan2(-h, by)}rad)` }} />
      const top = lineOf(css, 'borderTop')
      const [left, right] = s.rtl ? [w, 0] : [0, w]
      leanLines.push(
        <div key={`ll${r}:${c}`} className="de-bd" style={at}>
          {slope(side('borderLeft'), left, 'l')}
          {slope(side('borderRight'), right, 'r')}
          {/* (not before the pane's first px, as `borderLines`) */}
          {top && <div className="de-bd" style={{ left: by - 1, width: w + 1, top: rowAxis.pos(r) === oy ? 0 : -1 - Math.floor((top.w - 1) / 2), borderTop: drawn(top) }} />}
        </div>,
      )
      if (!s.gridLines) return
      const x = colAxis.pos(c) + Math.min(0, s.rtl ? -by : by)
      const end = x + w + Math.abs(by)
      for (const cc of crossedColumns(colAxis.index(x), colAxis.index(end), x, end, (i) => colAxis.pos(i))) {
        let rows = crossed.get(cc - 1)
        if (!rows) crossed.set(cc - 1, (rows = new Set()))
        rows.add(r)
      }
    }
    for (const m of anchors) {
      const row = store.drawnRow(sheet, m.r0)
      const cell = row?.find((x) => x[0] === m.c0) ?? ([m.c0, '', 0, 0] as CellOut)
      out.push(cellEl(m.r0, cell, colAxis.pos(m.c1 + 1) - colAxis.pos(m.c0), rowAxis.pos(m.r1 + 1) - rowAxis.pos(m.r0), undefined, m))
    }
    // the places without a cell in rows / columns that have a format of their own show it (a fill, borders), and all
    // others that of the Normal style, the workbook's first
    const normal = shows(styles[0])
    const color = cssColor((styles[0] as Record<string, string | undefined> | undefined)?.background)
    // that is one color all over the sheet: painted a block at a time, as an element for every empty place in view would
    // make the scrolling slow (a gradient is that of each place)
    const flat = new PlaceBlocks()
    const block = (r: number) => s.blocks.get(Math.floor(r / BLOCK))
    if (normal || s.colStyles.length || s.cond || [...new Set([block(rr0), block(rr1)])].some((b) => b?.own.size)) {
      for (const r of rowAxis.shown(rr0, rr1)) {
        const own = block(r)?.own.get(r)
        if (!normal && !own && !s.colStyles.length && !block(r)?.cf?.has(r)) continue
        const row = store.drawnRow(sheet, r)
        const has = row?.length ? new Set(row.map((x) => x[0])) : undefined
        for (const c of colAxis.shown(cc0, cc1)) {
          const empty = !has?.has(c) && !covered.has(r * 16384 + c)
          const st = own || store.placeStyle(sheet, r, c)
          const look = empty && store.look(sheet, r, c)
          const plain = empty && !st && !look && !!color
          flat.place(r, c, plain)
          if (empty && !plain && (shows(styles[st]) || look)) out.push(cellEl(r, [c, '', st, 0]))
        }
        flat.endRow()
      }
      for (const { r0, r1, c0, c1 } of flat.all) {
        const [x, y] = [colAxis.pos(c0), rowAxis.pos(r0)]
        out.push(<div key={`f${r0}:${c0}`} className="de-cell-fill" style={{ [start]: x - ox, top: y - oy, width: colAxis.pos(c1 + 1) - x, height: rowAxis.pos(r1 + 1) - y, background: color }} aria-hidden />)
      }
    }
    /** the columns from which what is tilted in row `r` may reach into the pane */
    const reaching = (r: number): [number, number] => {
      const h = rowAxis.size(r)
      const [before, after] = s.rtl ? [tilts!.left, tilts!.right] : [tilts!.right, tilts!.left]
      // (at least 8: a text longer than its row has room for reaches further than its row says)
      return [before ? Math.max(0, Math.min(cc0 - 8, colAxis.index(colAxis.pos(cc0) - before * h))) : cc0, after ? Math.max(cc1 + 8, colAxis.index(colAxis.pos(cc1 + 1) + after * h)) : cc1]
    }
    const near = s.merges.filter((m) => m.r1 >= rr0 && m.r0 <= rr1)
    for (const r of rowAxis.shown(rr0, rr1)) {
      const row = store.drawnRow(sheet, r)
      if (!row) continue
      const { cells, at, stops } = rowIndex(row)
      const merged = mergedSpans(near.filter((m) => m.r0 <= r && m.r1 >= r))
      const draw = (cell: CellOut) => {
        const c = cell[0]
        if (c < colSide[0] || c > colSide[1] || covered.has(r * 16384 + c) || anchors.some((m) => m.r0 === r && m.c0 === c)) return
        // (off the view, only a text can reach it)
        if ((c < cc0 || c > cc1) && (!cell[1] || (cell[3] === 1 && !leans(r, c)))) return
        // the text's room: up to the next cell that stops it, or a merged cell (`textrun.ts`)
        const room = textRoom(c, stops, merged)
        // (a cell under a merged one shows nothing)
        if (!room) return
        const el = cellEl(r, cell, undefined, undefined, room)
        if (el) (el.props.className === 'de-cell' ? out : running).push(el)
      }
      // the cells left and right of the view whose text may run into it: the nearest that stops text on each side
      const left = stops[firstFrom(stops, cc0, (x) => x) - 1]
      const right = stops[firstFrom(stops, cc1 + 1, (x) => x)]
      // (and those further off whose tilted text or box may)
      const [from, to] = tilts ? reaching(r) : [cc0, cc1]
      if (left !== undefined && left < from) draw(at.get(left)!)
      for (let k = firstFrom(cells, from, (x) => x[0]); k < cells.length && cells[k][0] <= to; k++) if ((cells[k][0] >= cc0 && cells[k][0] <= cc1) || cells[k][0] === left || cells[k][0] === right || tiltOf(styles[cells[k][2]])) draw(cells[k])
      if (right !== undefined && right > to) draw(at.get(right)!)
    }
    // a cell that holds nothing but its sparkline is painted for it, under the texts that run over it
    for (const r of sparks.rows.size ? rowAxis.shown(rr0, rr1) : []) {
      for (const c of sparks.rows.get(r)?.keys() ?? []) {
        if (c < cc0 || c > cc1 || covered.has(r * 16384 + c) || painted.get(r)?.includes(c)) continue
        out.push(cellEl(r, [c, '', store.placeStyle(sheet, r, c), 0]))
      }
    }
    if (leanRows.size) {
      // a box that leans lies over the fill of a cell beside it, not over its text: in such rows the two are apart
      const under: ReactNode[] = []
      const texts: ReactNode[] = []
      for (const el of out as ReactElement<{ className?: string; style: CSSProperties; 'aria-rowindex': number; 'aria-rowspan'?: number }>[]) {
        if (!el) continue
        const { className, style, 'aria-rowindex': row, 'aria-rowspan': span = 1 } = el.props
        if (className !== 'de-cell') under.push(el)
        else if (style.background === undefined || ![...leanRows].some((r) => r >= row - 2 && r < row - 2 + span)) texts.push(el)
        else {
          const { background, ...rest } = style
          under.push(<div key={`bg${el.key}`} className="de-cell-fill" style={{ [start]: style[start], top: style.top, width: style.width, height: style.height, background }} aria-hidden />)
          texts.push(cloneElement(el, { style: rest }))
        }
      }
      out.splice(0, out.length, ...under, ...leanFills, ...texts)
    }
    out.push(...running)
    if (s.gridLines) {
      // under the cells: a fill covers them, and those a text runs over are left out
      const lines: ReactNode[] = []
      for (const r of rowAxis.shown(rr0, rr1)) lines.push(<div key={'h' + r} className="de-gl-h" style={{ top: rowAxis.pos(r + 1) - oy - 1 }} />)
      for (const c of colAxis.shown(cc0, cc1)) {
        const x = colAxis.pos(c + 1) - ox - 1
        const rows = crossed.get(c)
        if (!rows) {
          lines.push(<div key={'v' + c} className="de-gl-v" style={{ [start]: x }} />)
          continue
        }
        let from = 0
        for (const r of [...rows].sort((a, b) => a - b).concat(-1)) {
          const to = r < 0 ? h : rowAxis.pos(r) - oy
          if (to > from) lines.push(<div key={`v${c}:${r}`} className="de-gl-v" style={{ [start]: x, top: from, bottom: 'auto', height: to - from }} />)
          if (r >= 0) from = rowAxis.pos(r + 1) - oy
        }
      }
      out.unshift(...lines)
    }
    if (bordered || s.condBorders) for (const line of edges(rr0, rr1, cc0, cc1, rowSide, colSide, ox, oy)) out.push(borderEl(line, ox, oy, start))
    out.push(...leanLines)
    return out
  }

  /** the ids of the cells painted in row `r`, in column order: found anew only when a pane was drawn anew */
  const ownedIds = useRef({ of: [] as Pane[], rows: new Map<number, string>() })
  function ownedBy(r: number): string | undefined {
    const had = ownedIds.current
    if (!samePanes(had.of, panes)) ownedIds.current = { of: [...panes], rows: new Map() }
    let ids = ownedIds.current.rows.get(r)
    if (ids === undefined) {
      ids = panes.flatMap((p) => p.cells.get(r) ?? []).sort((a, b) => a - b).map((c) => cellId(r, c)).join(' ')
      ownedIds.current.rows.set(r, ids)
    }
    return ids || undefined
  }
  useAriaSelected(scrollRef, panes, rects, cellId)

  function region(key: string, rr0: number, rr1: number, cc0: number, cc1: number, ox: number, oy: number, left: number, top: number, w: number, h: number) {
    if (w <= 0 || h <= 0 || rr1 < rr0 || cc1 < cc0) return null
    const out: ReactNode[] = [layers(key, rr0, rr1, cc0, cc1, ox, oy, h)]
    // pictures and charts over the cells, where they reach into this pane
    const px0 = colAxis.pos(cc0)
    const px1 = colAxis.pos(cc1 + 1)
    const py0 = rowAxis.pos(rr0)
    const py1 = rowAxis.pos(rr1 + 1)
    drawings.forEach((d, i) => {
      const b = drawingBox(d, colAxis, rowAxis)
      if (!b || b.x > px1 || b.x + b.w < px0 || b.y > py1 || b.y + b.h < py0) return
      out.push(drawingEl('dr' + i, d, { [start]: b.x - ox, top: b.y - oy, width: b.w, height: b.h }, str, client))
    })
    // the notes that stay visible (one on a hidden cell is hidden with it)
    for (const n of notes) {
      const b = rowAxis.size(n.r) && colAxis.size(n.c) ? drawingBox(n, colAxis, rowAxis) : null
      const m = mergeAt(n.r, n.c)
      const tip = { x: colAxis.pos((m ? m.c1 : n.c) + 1), y: rowAxis.pos(n.r) }
      if (!b || Math.min(b.x, tip.x) > px1 || Math.max(b.x + b.w, tip.x) < px0 || Math.min(b.y, tip.y) > py1 || Math.max(b.y + b.h, tip.y) < py0) continue
      out.push(<NoteOnSheet key={'note' + n.id} start={start} note={n} box={{ ...b, x: b.x - ox, y: b.y - oy }} tip={{ x: tip.x - ox, y: tip.y - oy }} />)
    }
    // the cells copied or cut (as far as this pane goes: a border past it is not seen)
    const taken = store.clip?.from.pending?.at
    if (taken && taken.sheet === meta.sheets[sheet].path) {
      // (what is copied ends with the last cell that holds something: a merged cell is marked as large as it is shown)
      const cells = { r0: taken.r0, c0: taken.c0, r1: taken.r0 + taken.h - 1, c1: taken.c0 + taken.w - 1 }
      const at = store.clip!.from.whole ? cells : withMerges(cells, s.merges)
      const [r0, r1] = [Math.max(at.r0, rr0 - 1), Math.min(at.r1 + 1, rr1 + 2)]
      const [c0, c1] = [Math.max(at.c0, cc0 - 1), Math.min(at.c1 + 1, cc1 + 2)]
      if (r0 < r1 && c0 < c1) out.push(<div key="taken" className="de-taken" style={{ [start]: colAxis.pos(c0) - ox - 1, top: rowAxis.pos(r0) - oy - 1, width: colAxis.pos(c1) - colAxis.pos(c0) + 1, height: rowAxis.pos(r1) - rowAxis.pos(r0) + 1 }} />)
    }
    // the cells the formula of the active one spills over
    const over = detail?.filled?.spills ? detail.filled.range : undefined
    if (over) {
      const [r0, r1] = [Math.max(over.r0, rr0 - 1), Math.min(over.r1 + 1, rr1 + 2)]
      const [c0, c1] = [Math.max(over.c0, cc0 - 1), Math.min(over.c1 + 1, cc1 + 2)]
      if (r0 < r1 && c0 < c1) out.push(<div key="filled" className="de-filled" style={{ [start]: colAxis.pos(c0) - ox - 1, top: rowAxis.pos(r0) - oy - 1, width: colAxis.pos(c1) - colAxis.pos(c0) + 1, height: rowAxis.pos(r1) - rowAxis.pos(r0) + 1 }} />)
    }
    // the fill handle: the corner of the selection, dragged to copy it down or to the right
    if (editable && !many && !edit && !fillRef.current && rect.r1 >= rr0 && rect.r1 <= rr1 && rect.c1 >= cc0 && rect.c1 <= cc1 && rect.r1 - rect.r0 < 5000 && rect.c1 - rect.c0 < 200) {
      out.push(<div key="fillh" data-fill className="de-fill-handle" style={{ [start]: colAxis.pos(rect.c1 + 1) - ox - 4, top: rowAxis.pos(rect.r1 + 1) - oy - 4 }} />)
    }
    if (fillTo) {
      const f = fillExtent(fillTo)
      if (f) {
        out.push(
          <div key="fillp" className="de-fill-preview" style={{ [start]: colAxis.pos(f.c0) - ox - 1, top: rowAxis.pos(f.r0) - oy - 1, width: colAxis.pos(f.c1 + 1) - colAxis.pos(f.c0) + 1, height: rowAxis.pos(f.r1 + 1) - rowAxis.pos(f.r0) + 1 }} />,
        )
      }
    }
    // Excel's fill-options tag: floats at the bottom-right of the *visible* part of the filled range,
    // so a long fill keeps its tag on screen instead of losing it past the viewport edge
    const tagged = fillTag && editable && !edit && !fillRef.current ? filledNow(fillTag)?.ext : undefined
    if (tagged && tagged.r0 <= rr1 && tagged.r1 >= rr0 && tagged.c0 <= cc1 && tagged.c1 >= cc0) {
      const tagR = Math.min(tagged.r1, rr1)
      const tagC = Math.min(tagged.c1, cc1)
      out.push(
        <button
          key="filltag"
          type="button"
          data-fill-tag
          className="de-fill-tag"
          lang={langOf(str)}
          title={str.xlsx.fillOptions}
          aria-label={str.xlsx.fillOptions}
          style={{
            [start]: Math.max(0, Math.min(colAxis.pos(tagC + 1) - ox + 3, w - 18)),
            top: Math.max(0, Math.min(rowAxis.pos(tagR + 1) - oy + 3, h - 18)),
          }}
          onMouseDown={(e) => e.stopPropagation()}
          onDoubleClick={(e) => e.stopPropagation()}
          // (Enter and Space on the tag are its own: the grid would take them for the cells and move the selection)
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') e.stopPropagation()
          }}
          onClick={(e) => {
            e.stopPropagation()
            // (from the keyboard the click has no pointer position: the menu opens under the tag)
            const b = e.currentTarget.getBoundingClientRect()
            setFillMenu({ x: b.left, y: b.bottom })
          }}
        >
          <Icon name="chevron" size={12} />
        </button>,
      )
    }
    // selection range + active cell
    if (many) {
      // (tinted as one layer, so that ranges over one another are no darker; the active cell is left clear)
      const clear = actM ?? { r0: act.r, c0: act.c, r1: act.r, c1: act.c }
      const tint = rects.flatMap((g) => without(g, clear)).filter((g) => g.r1 >= rr0 && g.r0 <= rr1 && g.c1 >= cc0 && g.c0 <= cc1)
      out.push(
        <div key="ranges" className="de-ranges">
          {tint.map((g, i) => (
            <div key={i} style={{ [start]: colAxis.pos(g.c0) - ox, top: rowAxis.pos(g.r0) - oy, width: colAxis.pos(g.c1 + 1) - colAxis.pos(g.c0), height: rowAxis.pos(g.r1 + 1) - rowAxis.pos(g.r0) }} />
          ))}
        </div>,
      )
    } else if (rect.r1 >= rr0 && rect.r0 <= rr1 && rect.c1 >= cc0 && rect.c0 <= cc1 && !oneCell) {
      out.push(
        <div
          key="range"
          className="de-range"
          style={{
            [start]: colAxis.pos(rect.c0) - ox,
            top: rowAxis.pos(rect.r0) - oy,
            width: colAxis.pos(rect.c1 + 1) - colAxis.pos(rect.c0),
            height: rowAxis.pos(rect.r1 + 1) - rowAxis.pos(rect.r0),
          }}
        />,
      )
    }
    if (act.r >= rr0 - 1 && act.r <= rr1 && act.c >= cc0 - 1 && act.c <= cc1) {
      const m = actM
      const sw = m ? colAxis.pos(m.c1 + 1) - colAxis.pos(m.c0) : colAxis.size(act.c)
      const sh = m ? rowAxis.pos(m.r1 + 1) - rowAxis.pos(m.r0) : rowAxis.size(act.r)
      out.push(<div key="sel" className="de-sel" style={{ [start]: colAxis.pos(act.c) - ox - 1, top: rowAxis.pos(act.r) - oy - 1, width: sw + 1, height: sh + 1 }} />)
    }
    // cells with comments: a mark in the top right corner
    for (const [k, id] of cmCells) {
      const r = Math.floor(k / 16384)
      const c = k % 16384
      if (r < rr0 || r > rr1 || c < cc0 || c > cc1) continue
      const m = mergeAt(r, c)
      const right = colAxis.pos((m ? m.c1 : c) + 1)
      out.push(<div key={'cm' + id} className={'de-cm-mark' + (cmState.active === id ? ' on' : '')} style={{ [start]: right - ox - 8, top: rowAxis.pos(r) - oy }} />)
    }
    // the sheet's filter: a button in each cell of its header row, marked where the column has a criterion
    const flt = s.filter
    if (flt && flt.range.r0 >= rr0 && flt.range.r0 <= rr1 && rowAxis.size(flt.range.r0) > 0) {
      const fr0 = flt.range.r0
      for (const c of colAxis.shown(Math.max(cc0, flt.range.c0), Math.min(cc1, flt.range.c1))) {
        const sz = Math.min(18, rowAxis.size(fr0) - 2, colAxis.size(c) - 2)
        if (sz < 8) continue
        const on = flt.cols.includes(c)
        out.push(
          <button
            key={'flt' + c}
            type="button"
            tabIndex={-1}
            data-filter-col={c}
            lang={langOf(str)}
            className={'de-filter-btn' + (on ? ' on' : '') + (filterCol === c ? ' open' : '')}
            title={(on ? str.xlsx.filterColumnOn : str.xlsx.filterColumn)(colName(c))}
            aria-label={(on ? str.xlsx.filterColumnOn : str.xlsx.filterColumn)(colName(c))}
            aria-haspopup="dialog"
            aria-expanded={filterCol === c}
            // (a view that cannot edit shows which columns are filtered: the filter is not its to set)
            disabled={!editable}
            style={{ [start]: colAxis.pos(c + 1) - ox - sz - 2, top: rowAxis.pos(fr0 + 1) - oy - sz - 2, width: sz, height: sz }}
            // the button is not the cell under it: a click on it selects none, the keyboard stays with the grid
            onMouseDown={(e) => {
              e.stopPropagation()
              e.preventDefault()
              // (the card of this column closes on this press, as on any outside it: the click after is not to open it again)
              closing.current = filterCol === c ? c : -1
            }}
            onDoubleClick={(e) => e.stopPropagation()}
            onClick={() => {
              const was = closing.current === c
              closing.current = -1
              if (was || filterCol === c) closeFilter()
              else openFilter(c)
            }}
          >
            <Icon name={on ? 'filter' : 'chevron'} size={Math.min(14, sz)} />
          </button>,
        )
      }
    }
    // collaborators' selections
    for (const p of peerSels) {
      // a peer's color is what the peer chose: used only when it is a color
      const pc = cssColor(p.color)
      const tagged = p.ranges.findIndex((g) => within(g, p.ar, p.ac))
      p.ranges.forEach((b, i) => {
        if (b.r1 < rr0 || b.r0 > rr1 || b.c1 < cc0 || b.c0 > cc1) return
        const x0 = colAxis.pos(b.c0)
        const y0 = rowAxis.pos(b.r0)
        const x1 = colAxis.pos(b.c1 + 1)
        const y1 = rowAxis.pos(b.r1 + 1)
        out.push(
          <div key={`peer${p.site}:${i}`} className="de-peer-range" style={{ [start]: x0 - ox - 1, top: y0 - oy - 1, width: x1 - x0 + 1, height: y1 - y0 + 1, borderColor: pc, background: pc && pc + '12' }}>
            {i === Math.max(0, tagged) && p.ar >= rr0 && p.ar <= rr1 && p.ac >= cc0 && p.ac <= cc1 && (
              <span className="de-peer-tag" style={{ background: pc }}>
                {p.name}
              </span>
            )}
          </div>,
        )
      })
    }
    // find matches
    findBoxes.forEach((m, i) => {
      if (m.r < rr0 || m.r > rr1 || m.c < cc0 || m.c > cc1) return
      out.push(
        <div
          key={'fm' + i}
          className={i + (found?.from ?? 0) === find.idx ? 'de-findcell on' : 'de-findcell'}
          style={{ [start]: colAxis.pos(m.c) - ox, top: rowAxis.pos(m.r) - oy, width: colAxis.size(m.c), height: rowAxis.size(m.r) }}
        />,
      )
    })
    // references of the formula being edited
    refBoxes.forEach((b, i) => {
      if (b.r1 < rr0 || b.r0 > rr1 || b.c1 < cc0 || b.c0 > cc1) return
      const y0 = rowAxis.pos(Math.max(b.r0, rr0 - 1))
      const y1 = rowAxis.pos(Math.min(b.r1, rr1 + 1) + 1)
      const x0 = colAxis.pos(Math.max(b.c0, cc0 - 1))
      const x1 = colAxis.pos(Math.min(b.c1, cc1 + 1) + 1)
      out.push(
        <div
          key={'fr' + i}
          className={b.point ? 'de-fref de-fref-pt' : 'de-fref'}
          style={{ [start]: x0 - ox - 1, top: y0 - oy - 1, width: x1 - x0 + 1, height: y1 - y0 + 1, borderColor: b.color, background: b.color + '14' }}
        />,
      )
    })
    return (
      <div key={key} className="de-region" style={{ [start]: left, top, width: w, height: h }}>
        {out}
      </div>
    )
  }

  function colHeaders(key: string, cc0: number, cc1: number, ox: number, left: number, w: number) {
    if (w <= 0) return null
    const out: ReactNode[] = []
    for (const c of colAxis.shown(cc0, cc1)) {
      const cw = colAxis.size(c)
      out.push(
        <div key={c} data-col={c} role="columnheader" aria-colindex={c + 2} className={rects.some((g) => c >= g.c0 && c <= g.c1) ? 'de-head-c de-head-on' : 'de-head-c'} style={{ [start]: colAxis.pos(c) - ox, top: MH, width: cw, height: headH }}>
          {colName(c)}
        </div>,
      )
      if (editable) out.push(<div key={'g' + c} data-grip-col={c} className="de-grip-c" style={{ [start]: colAxis.pos(c + 1) - ox - 3, top: MH, height: headH }} />)
    }
    out.unshift(...outlineAlong(outline.cols, 'cols', colAxis, cc0, cc1, ox, (f) => fold('cols', f), str, start))
    return (
      <div key={key} role="presentation" className="de-region" style={{ [start]: left, top: 0, width: w, height: HH }}>
        {out}
      </div>
    )
  }

  function rowHeaders(key: string, rr0: number, rr1: number, oy: number, top: number, h: number) {
    if (h <= 0) return null
    const out: ReactNode[] = []
    for (const r of rowAxis.shown(rr0, rr1)) {
      const rh = rowAxis.size(r)
      const owned = ownedBy(r)
      out.push(
        <div key={r} role="row" aria-rowindex={r + 2} aria-owns={owned}>
          <div data-row={r} role="rowheader" aria-colindex={1} className={rects.some((g) => r >= g.r0 && r <= g.r1) ? 'de-head-r de-head-on' : 'de-head-r'} style={{ [start]: MW, top: rowAxis.pos(r) - oy, width: headW, height: rh }}>
            {r + 1}
          </div>
        </div>,
      )
      if (editable) out.push(<div key={'g' + r} data-grip-row={r} className="de-grip-r" style={{ [start]: MW, top: rowAxis.pos(r + 1) - oy - 3, width: headW }} />)
    }
    out.unshift(...outlineAlong(outline.rows, 'rows', rowAxis, rr0, rr1, oy, (f) => fold('rows', f), str, start))
    return (
      <div key={key} role="rowgroup" className="de-region" style={{ [start]: 0, top, width: HW, height: h }}>
        {out}
      </div>
    )
  }

  /** folds groups: an edit of the file where it can be edited, else only what is shown here changes */
  const fold = (axis: 'rows' | 'cols', asked: FoldAsked) => {
    // the lines of before the sheet was last laid out may not be where they were: done once the outline is read again
    if (s.outlineAt !== s.layouts) return void (foldLater.current = { s, axis, asked })
    // (as it was read last, which may not be drawn yet)
    const f = asked(outlineSides(s.outline)[axis])
    if (!f) return
    if (editable) return void sheetOp({ op: 'outline', axis, ...f })
    const o = s.outline
    if (!o) return
    const marks = new Map(f.marks)
    const lines = o[axis].map((l) => {
      const hidden = inRuns(f.hide, l.i) ? true : inRuns(f.show, l.i) && !l.filtered ? false : l.hidden
      if (hidden !== l.hidden) {
        const px = hidden ? 0 : l.px
        if (axis === 'rows') {
          s.rowAxis.set(l.i, px)
          s.rowBase.set(l.i, px)
        } else s.colAxis.setRange(l.i, l.i, px)
      }
      return { ...l, hidden, collapsed: marks.get(l.i) ?? l.collapsed }
    })
    s.outline = { ...o, [axis]: lines }
    store.emit()
  }
  useEffect(() => {
    const later = foldLater.current
    if (!later || (later.s === s && s.outlineAt !== s.layouts)) return
    foldLater.current = null
    if (later.s === s) fold(later.axis, later.asked)
  }, [s, s.outlineAt, s.layouts]) // eslint-disable-line react-hooks/exhaustive-deps

  const fr = frozen.rows
  const fc = frozen.cols
  const fw = Math.min(frozenW, viewW)
  const fh = Math.min(frozenH, viewH)

  /** cell rectangle in grid-view coordinates (frozen-pane aware) */
  const cellBox = (r: number, c: number) => {
    const m = mergeAt(r, c)
    const x = HW + colAxis.pos(c) - (c >= fc ? scrollX : 0)
    const y = HH + rowAxis.pos(r) - (r >= fr ? scrollY : 0)
    return {
      x,
      y,
      w: m ? colAxis.pos(m.c1 + 1) - colAxis.pos(m.c0) : colAxis.size(c),
      h: m ? rowAxis.pos(m.r1 + 1) - rowAxis.pos(m.r0) : rowAxis.size(r),
    }
  }

  /** where the grid is scrolled to now, as `scrollX` and `scrollY` (which follow a frame later, and start at 0) */
  const scrolledTo = (el: HTMLElement) => ({ sx: way * el.scrollLeft, sy: placeNow() })

  /** whether some of these cells are shown now */
  const inView = (r0: number, c0: number, r1: number, c1: number) => {
    const el = scrollRef.current
    if (!el) return false
    const { sx, sy } = scrolledTo(el)
    return (
      (r0 < fr || (rowAxis.pos(r0) < frozenH + sy + mainH && rowAxis.pos(r1 + 1) > frozenH + sy)) &&
      (c0 < fc || (colAxis.pos(c0) < frozenW + sx + mainW && colAxis.pos(c1 + 1) > frozenW + sx))
    )
  }

  const scrollIntoView = (r: number, c: number) => {
    const el = scrollRef.current
    if (!el) return
    const x = colAxis.pos(c)
    const y = rowAxis.pos(r)
    const { sx, sy } = scrolledTo(el)
    // a cell of a frozen pane is always in view: going there brings the sheet back to its top / left, as Excel does
    if (c < fc && sx > 0) el.scrollLeft = 0
    if (r < fr && sy > 0) scroll.to(0)
    if (c >= fc) {
      if (x - frozenW < sx) el.scrollLeft = way * (x - frozenW)
      else if (x + colAxis.size(c) > frozenW + sx + mainW) el.scrollLeft = way * (x + colAxis.size(c) - frozenW - mainW)
    }
    if (r >= fr && maxLogicalY > 0) {
      let ty = sy
      if (y - frozenH < sy) ty = y - frozenH
      else if (y + rowAxis.size(r) > frozenH + sy + mainH) ty = y + rowAxis.size(r) - frozenH - mainH
      if (ty !== sy) scroll.to(ty)
    }
  }

  // a comment shown from the panel: its cell selected and in view; the cells an undo or a redo changed
  // (the grid of a sheet just shown first gets its size: what is in view is known only then)
  const going = s.goto
  const sized = size.h > 0
  useEffect(() => {
    const g = s.goto
    if (!g || !sized) return
    // (done once: the sheet shown again later keeps the selection it had)
    s.goto = undefined
    // (also where that cell is selected already: it is chosen again)
    aside.current = null
    // (whole columns / rows are selected as a header selects them: down to the last row there is)
    const areaAt = (r0: number, c0: number, r1: number, c1: number): Area => {
      const all = { col: r0 === 0 && r1 >= MAX_ROW, row: c0 === 0 && c1 >= MAX_COL }
      const whole = all.col && all.row ? 'all' : all.col ? 'col' : all.row ? 'row' : undefined
      return { ar: r0, ac: c0, fr: all.col ? Math.max(0, s.rows - 1) : r1, fc: all.row ? Math.max(0, s.cols - 1) : c1, whole }
    }
    const area = areaAt(g.r, g.c, (g.to ?? g).r, (g.to ?? g).c)
    const to = { r: area.fr, c: area.fc }
    if (g.more?.length) setSel(ofAreas([area, ...g.more.map((m) => areaAt(m.r0, m.c0, m.r1, m.c1))], 0))
    // (selected already: the active cell stays)
    else if (many || rect.r0 !== g.r || rect.c0 !== g.c || rect.r1 !== to.r || rect.c1 !== to.c || sel.whole !== area.whole) setSel(area)
    // (past the end of the sheet as it is drawn: the grid is as large as that only once the cell is selected)
    if (g.r >= rowAxis.count || g.c >= colAxis.count) far.current = { r: g.r, c: g.c }
    else if (!g.to || !inView(g.r, g.c, to.r, to.c)) scrollIntoView(g.r, g.c)
  }, [going, sized]) // eslint-disable-line react-hooks/exhaustive-deps
  const far = useRef<{ r: number; c: number } | null>(null)
  useLayoutEffect(() => {
    const at = far.current
    if (!at || act.r !== at.r || act.c !== at.c) return
    far.current = null
    scrollIntoView(at.r, at.c)
  })

  /** the cell a link of the workbook leads to: selected and in view, on its sheet */
  const gotoPlace = (to: { sheet: number; r: number; c: number }) => {
    const r = Math.min(Math.max(0, to.r), MAX_ROW)
    const c = Math.min(Math.max(0, to.c), MAX_COL)
    if (to.sheet === sheet) {
      setSel({ ar: r, ac: c, fr: r, fc: c })
      if (r >= rowAxis.count || c >= colAxis.count) far.current = { r, c }
      else scrollIntoView(r, c)
      focusGrid()
      return
    }
    const t = store.sheet(to.sheet)
    t.sel = { ar: r, ac: c, fr: r, fc: c }
    t.goto = { r, c }
    store.focusGrid = true
    onSheet(to.sheet)
  }

  /**
   * The place a text typed in the Name box names: selected and in view, on its sheet; none: said, and the text stays to
   * be put right. A name is looked up by the worker, which may be busy for seconds: what is typed, pressed or clicked
   * meanwhile is for the place named, not for the cell selected until then, and waits for it (`Walk`).
   */
  const gotoText = (text: string) =>
    new Promise<boolean | null>((told) => {
      // (at once, also where this place waits for one before it: the next key is for the cells)
      focusGrid()
      inOrder((grid) => grid.goTo(text).then(told), 'place')
    })
  const goTo = (text: string) => {
    const grid = scrollRef.current?.closest('.de-xlsx')
    return inStep(async (w) => arriveAt(text, addressed(text, meta.sheets, place()) ?? (await client.call('xlsx.placeOf', place(), text, act).catch(() => undefined)), grid, w))
  }
  const arriveAt = (text: string, to: (Range & { sheet: number; more?: Range[] }) | undefined, grid: Element | null | undefined, w: Walk): boolean | null => {
    // (typed for that place, and the grid gone since: entered there, or said to be nowhere)
    if (w.gone) {
      if (to?.sheet === place()) enterAt(w.gone, { r: to.r0, c: to.c0 })
      else lostWith(w.gone)
    }
    // (cells on a hidden sheet are not gone to, as by a link)
    if (!to || meta.sheets[to.sheet]?.hidden) {
      setToast(str.xlsx.noPlace(text.trim()))
      // what was meant for that place is for no other; what the user chose since stays
      const next = w.queue.findIndex((g) => 'back' in g || ownPlace(g))
      for (const g of w.queue.splice(0, next < 0 ? w.queue.length : next)) if ('copy' in g) g.later.drop()
      return next < 0 && grid?.contains(docOf(grid).activeElement) ? null : false
    }
    const one = to.r0 === to.r1 && to.c0 === to.c1
    const t = store.sheet(to.sheet)
    t.goto = { r: to.r0, c: to.c0, ...(one ? {} : { to: { r: to.r1, c: to.c1 } }), more: to.more }
    // (gone to with the keyboard: its note shows, as after an arrow key)
    byKey.current = true
    if (to.sheet === place()) store.emit()
    // (not where the user went to another sheet meanwhile)
    else if (scrollRef.current) {
      // (the keys stay where they are: with the grid, in the Name box typed in again, or in a field of the page)
      const on = grid && docOf(grid).activeElement
      store.focusGrid = on && on === nameRef.current ? 'name' : !!grid?.contains(on ?? null)
      // (what is kept goes on in the grid of that sheet)
      if (store.walk) store.walk.moving = true
      onSheet(to.sheet)
    }
    return true
  }

  /** a point of the window in the grid's own pixels, from the corner of its cells: the grid may be drawn scaled, its rectangle on screen is */
  const pointIn = (clientX: number, clientY: number, el: HTMLElement) => {
    const b = el.getBoundingClientRect()
    const kx = b.width && el.offsetWidth ? b.width / el.offsetWidth : 1
    const ky = b.height && el.offsetHeight ? b.height / el.offsetHeight : 1
    return { x: (s.rtl ? b.right - clientX : clientX - b.left) / kx - HW, y: (clientY - b.top) / ky - HH }
  }
  /** the cell at such a point, -1 for the headings, with the sheet scrolled to `sx`, `sy` */
  const cellIn = (x: number, y: number, sx: number, sy: number) => ({
    r: y < 0 ? -1 : rowAxis.index(y < frozenH ? y : y + sy),
    c: x < 0 ? -1 : colAxis.index(x < frozenW ? x : x + sx),
  })
  const cellAt = (clientX: number, clientY: number, el: HTMLElement) => {
    const { x, y } = pointIn(clientX, clientY, el)
    return cellIn(x, y, scrollX, scrollY)
  }
  /** the chart, picture or shape that hides the cells at this point of the window */
  const coveredBy = (clientX: number, clientY: number, el: HTMLElement) => {
    const { x, y } = pointIn(clientX, clientY, el)
    if (x < 0 || y < 0) return undefined
    const at = { x: x < frozenW ? x : x + scrollX, y: y < frozenH ? y : y + scrollY }
    return drawings.find((d) => {
      const b = drawingBox(d, colAxis, rowAxis)
      // (a sheet from the right counts from there; a drawing is not mirrored)
      return !!b && hidesCells(d, s.rtl ? b.x + b.w - at.x : at.x - b.x, at.y - b.y, b.w, b.h, el.querySelectorAll('img'))
    })
  }

  // ---------------------------------------------------------------- editing

  /** what was kept is played, and the keyboard is by now in a field of the toolbar or of the page: it stays there */
  const awayMeanwhile = () => {
    const now = draining.current && (scrollRef.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement
    return !!now && now !== docOf(now).body && leaves(now)
  }
  const focusGrid = () => awayMeanwhile() || ((editable ? editRef.current : null) ?? scrollRef.current)?.focus({ preventScroll: true })
  const selectSheet = () => setSel({ ar: 0, ac: 0, fr: Math.max(0, s.rows - 1), fc: Math.max(0, s.cols - 1), whole: 'all' })
  /**
   * Ctrl/⌘+A, as in Excel: the block of filled cells the active one is in, the whole sheet when that is selected
   * already, when the active cell is in none, or where the rows are not all at hand to find its blocks in (a sheet that
   * is still read, or read by pages).
   * The whole sheet is selected at once, and narrowed to the block when that is told: what is pressed next (a copy)
   * never acts on less than was asked for.
   */
  const selectAll = async () => {
    if (sel.whole || !s.done || s.paged) return selectSheet()
    const had = rect
    const all: Selection = { ar: act.r, ac: act.c, from: { r: 0, c: 0 }, fr: Math.max(0, s.rows - 1), fc: Math.max(0, s.cols - 1), whole: 'all' }
    setSel(all)
    const found = await client.call('xlsx.region', place(), had).then((x) => withMerges(x.range, s.merges), () => undefined)
    // (the selection has moved on meanwhile: left as it is)
    if (s.sel !== all) return
    const holds = (a: Range, b: Range) => a.r0 <= b.r0 && a.c0 <= b.c0 && a.r1 >= b.r1 && a.c1 >= b.c1
    if (!found || isOneCell(found, s.merges) || !holds(found, { r0: act.r, c0: act.c, r1: act.r, c1: act.c }) || holds(had, found)) return selectSheet()
    // (the active cell stays: the block is from one corner to the other beside it)
    setSel({ ar: act.r, ac: act.c, from: { r: found.r0, c: found.c0 }, fr: found.r1, fc: found.c1 })
  }
  // Ctrl/⌘+A from the viewer chrome / the page; a cell being edited keeps its own select-all. From the page the focus
  // stays where the key found it: a host's button must not hand the sheet the keyboard (and its next Delete)
  useSelectAll((fromPage) => {
    if (edit) return
    if (!fromPage) focusGrid()
    void selectAll()
  })
  const styleOf = (r: number, c: number) => store.row(sheet, r)?.find((x) => x[0] === c)?.[2] ?? store.placeStyle(sheet, r, c)

  /**
   * `clip`: what the edit does to the cells copied or cut: it forgets them, `keeps` them (see `XlsxStore.kept`), or
   * may only `carry` them elsewhere (what an undo does is known when it is done)
   */
  const run = (p: Promise<XlsxEditResult | null>, kind: 'edit' | 'undo' | 'redo' = 'edit', clip: 'forgets' | 'keeps' | 'carries' = kind === 'edit' ? 'forgets' : 'carries', follows = false) => {
    // (an edit by no command leaves none to repeat; not what only finishes one, as the rows of a wrapped text)
    const refused = kind === 'edit' && !follows ? store.lastCommand.edited() : undefined
    const sent = store.resuming ? p.then((res) => (res && store.ofPaste.add(res), res)) : p
    const done = () => ran(sent, kind, clip, refused, follows)
    const result = clip === 'carries' ? store.carry(done()) : done()
    const local: Promise<unknown> = localAnswer(Promise.resolve(result).then(answered, answered))
    function answered() {
      if (unanswered.current === local) unanswered.current = null
    }
    unanswered.current = local
    return result
  }
  /**
   * Resolves once `p`, just asked for, is answered (false), or once the room holds what it asked for (true): that is
   * answered when the hub has ordered it, and nothing typed here waits for the network
   */
  const localAnswer = (p: Promise<unknown>) =>
    new Promise<boolean>((done) => {
      const link = client.link
      const before = link?.ordering() ?? 0
      const off = link?.pending(() => link.ordering() > before && end(true))
      const end = (held: boolean) => {
        off?.()
        done(held)
      }
      void p.then(() => end(false), () => end(false))
    })
  const ran = async (p: Promise<XlsxEditResult | null>, kind: 'edit' | 'undo' | 'redo', clip: 'forgets' | 'keeps' | 'carries', refused?: () => void, follows = false) => {
    try {
      const res = await (clip === 'forgets' ? store.forgets(p) : p)
      if (clip === 'keeps') store.kept = res
      lastEdit.current = res
      store.applied(res, meta)
      // the tag offers to redo the fill it came from: after an undo, a redo or any other edit it would write over them
      if (res && !refilling.current) dropTag()
      const h = store.history
      // the worker's own count where it gives one: an edit that changed nothing records no step
      if (res?.history) store.history = res.history
      else if (res) {
        if (kind === 'edit') store.history = { undo: h.undo + 1, redo: 0 }
        else if (kind === 'undo') store.history = { undo: Math.max(0, h.undo - 1), redo: h.redo + 1 }
        else store.history = { undo: h.undo + 1, redo: Math.max(0, h.redo - 1) }
      }
      // nothing to undo or redo: the worker's history is shorter than counted (it keeps the last 200 edits)
      // (one that only follows another, the refill's, asks for a step by name: none says nothing of the others)
      else if (kind === 'undo' && !follows) store.history = { ...h, undo: 0 }
      else if (kind === 'redo') store.history = { ...h, redo: 0 }
      // The current workbook view publishes dirty/history; a detached store has no listeners.
      if (res) store.edited()
      else store.emit()
      setDetailTick((t) => t + 1)
      return true
    } catch (e) {
      refused?.()
      sayRefused(e)
      return false
    }
  }

  /** what was said of the last change refused: a dialog that stays open says it too */
  const refusedText = useRef('')
  /** why an edit was not made, said in the view's language */
  const sayRefused = (e: unknown) => {
    console.error('[office-engine]', e)
    const said = (e as Error).message
    // (why an edit would cut through an array, a table or a pivot table: see `whole.ts`; why inserted rows stay; why one
    // cannot go around the rows a filter hides)
    const cut: Record<string, string> = { [ARRAY_PART]: str.xlsx.arrayPart, [ARRAY_SORT]: str.xlsx.arraySort, [ARRAY_MERGE]: str.xlsx.arrayMerge, [TABLE_MERGE]: str.xlsx.tableMerge, [TABLE_HEADER]: str.xlsx.tableHeader, [TABLE_OVERLAP]: str.xlsx.tableOverlap, [PIVOT_PART]: str.xlsx.pivotPart, [PIVOT_WHOLE]: str.xlsx.pivotWhole, [INSERT_KEPT]: str.xlsx.insertKept, [HIDDEN_PASTE]: str.xlsx.hiddenPaste, [HIDDEN_MERGE]: str.xlsx.hiddenMerge, [HIDDEN_BELOW]: str.xlsx.hiddenBelow, [LINK_PART]: str.xlsx.linkPart, [LINKS_FULL]: str.xlsx.linksFull, [LIST_SOURCE_BAD]: str.xlsx.listSourceBad, [LIMIT_MESSAGE.chars]: str.xlsx.limitChars, [LIMIT_MESSAGE.nest]: str.xlsx.limitNest, [LIMIT_MESSAGE.args]: str.xlsx.limitArgs, [LIMIT_MESSAGE.text]: str.xlsx.limitText, [TOO_LARGE]: str.collab.tooLarge }
    // (what keeps a formula from being one of Excel, after the name of the function at fault)
    const fault = (Object.keys(FAULT_MESSAGE) as (keyof typeof FAULT_MESSAGE)[]).find((k) => said === FAULT_MESSAGE[k] || said.endsWith(`: ${FAULT_MESSAGE[k]}`))
    // (the file's own message is said as it is)
    const text = fault ? said.slice(0, -FAULT_MESSAGE[fault].length) + str.xlsx.formulaFault[fault] : Object.hasOwn(cut, said) ? cut[said] : said === TABLE_FILTER ? str.xlsx.filterTable : said.endsWith(LIST_REFUSED) ? said.slice(0, -LIST_REFUSED.length) + str.xlsx.listRefused : said.endsWith(CELL_TOO_LONG) ? said.slice(0, -CELL_TOO_LONG.length) + str.xlsx.cellTooLong : said
    refusedText.current = text
    setToast(text)
  }

  const shown = (d: CellDetail | undefined, r: number, c: number) => {
    if (!d || d.hidden) return ''
    if (d.formula) return d.formula
    if (d.quoted) return `'${d.value}`
    // dates & times: what reads as the value again in the viewer's locale, not the serial number (but of a negative one,
    // whose text is read as none)
    const fmt = meta.formats[styleOf(r, c)] ?? ''
    if (d.type === 'number' && Number(d.value) >= 0 && /[dmyhs]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]/g, ''))) {
      const text = store.row(sheet, r)?.find((x) => x[0] === c)?.[1] ?? d.value
      // (one its format hides, and that is no date of the calendar: the number)
      return dateEditText(Number(d.value), fmt, String(text), { date1904: !!meta.date1904, locale, year: new Date().getFullYear() }) ?? (String(text) || (locale ? numberText(Number(d.value), locale) : d.value))
    }
    if (d.type !== 'number' || d.value === '' || !Number.isFinite(Number(d.value))) return d.value
    // (a percentage as one, as Excel does: a number of 1 or more typed in such a cell is that many percent)
    return (isPercentFormat(fmt) && percentText(Number(d.value), locale)) || (locale ? numberText(Number(d.value), locale) : d.value)
  }

  // F2 on a cell whose value is still being asked of the worker: what is typed meanwhile goes after that value once it
  // is there, as it would a moment later, instead of starting an edit that replaces it (a busy worker, quick fingers).
  // Only while the reader stays in that cell: Escape, another cell or another sheet let it go.
  const [formatting, setFormatting] = useState<{ held: CellsHeld; format: CellFormat; sample: number | string }>()
  // `leave`: the reader has left the cell after typing; `moved`, `gone`: a collaborator moved the cell, or deleted it.
  type Opening = { typed: string; sheet: string; r: number; c: number; leave?: boolean; moved?: boolean; gone?: boolean }
  const opening = useRef<Opening | null>(null)
  /** all that wait for the worker, those of cells left meanwhile too */
  const openings = useRef(new Set<Opening>())
  const here = useRef({ sheet: sid, r: act.r, c: act.c })
  here.current = { sheet: sid, r: act.r, c: act.c }
  /** the reader leaves the cell: what was typed before the worker said what it holds is entered there, not dropped */
  const leaveOpening = () => {
    if (opening.current?.typed) opening.current.leave = true
    opening.current = null
  }
  /** the edit F2 is opening, when it is still for the cell the reader is in */
  const pendingEdit = () => {
    const w = opening.current
    const at = here.current
    if (w && (w.sheet !== at.sheet || w.r !== at.r || w.c !== at.c)) leaveOpening()
    return opening.current
  }
  // (another cell, but not where a collaborator moved the cell and the selection with it; or another sheet: this grid is
  // then gone)
  useLayoutEffect(() => void pendingEdit(), [act.r, act.c])
  useLayoutEffect(() => leaveOpening, [])
  const locked = () => !!s.unlocked && !isUnlocked(s.unlocked, act.r, act.c)
  /** the active cell cannot be typed in: said at the first key, not once a value was typed */
  const refuseLocked = () => {
    const no = editable && s.done && locked()
    if (no) setToast(str.xlsx.cellLocked)
    return no
  }
  const startEdit = async (initial?: string, bar = false, held?: EditState['held']) => {
    // (a sheet still being read cannot be typed in yet: said, where the keys would otherwise go nowhere without a word)
    if (editable && !s.done && !edit) setToast(str.xlsx.sheetLoading)
    if (!editable || !s.done || edit || refuseLocked()) return
    let { r: ar, c: ac } = act
    const begin = (value: string, initialText: string, mode: EditState['mode'], hidden?: boolean) => {
      aside.current = null
      setEdit({ sheet: sid, r: ar, c: ac, value, initial: initialText, held, hidden, bar, mode, caret: value.length, caretEnd: value.length, sync: bar ? 0 : 1 })
    }
    // typing replaces the content: no need to know the current value
    if (initial !== undefined) {
      opening.current = null
      return begin(initial, '\u0000', 'enter')
    }
    // (hidden, on a sheet that is not protected: read while that was not known yet)
    // (played right behind another edit of what was kept: the cell as that one leaves it)
    const before = draining.current && unanswered.current
    const known = !before && !!detailState && detailState.r === ar && detailState.c === ac && !(detailState.d?.hidden && !s.unlocked)
    let d = known ? detailState.d : undefined
    // (asked again for the same cell, F2 twice or the formula bar after it: what was typed so far goes on to this one,
    // and the first is not called back)
    let typed = pendingEdit()?.typed ?? ''
    opening.current = null
    if (!known) {
      const wait: Opening = { typed, sheet: sid, r: ar, c: ac }
      opening.current = wait
      openings.current.add(wait)
      if (before) await Promise.race([before, new Promise((r) => setTimeout(r, EDIT_WAIT))])
      // (moved by a collaborator while it was asked for: the answer may be of the cell that is there now)
      do {
        wait.moved = false
        d = await client.call('xlsx.cell', place(), wait.r, wait.c).catch(() => undefined)
      } while (wait.moved && !wait.gone)
      openings.current.delete(wait)
      if (wait.gone) return void (opening.current === wait && (opening.current = null))
      // (another edit begun meanwhile comes first; the reader gone elsewhere or out by Escape is not called back)
      if (pendingEdit() !== wait) {
        // (the reader left this cell, and typed while its content was still unknown: enter that text after the content)
        if (wait.leave && wait.typed) {
          const current = shown(d, wait.r, wait.c)
          const value = current + wait.typed
          if (value !== current) {
            const e: EditState = { sheet: wait.sheet, r: wait.r, c: wait.c, value, initial: current, bar: false, mode: 'edit', caret: value.length, caretEnd: value.length, sync: 0, hidden: d?.hidden }
            lastRun.current = write(e, [{ r: wait.r, c: wait.c, ...typedInput(e, value) }], { r0: wait.r, c0: wait.c, r1: wait.r, c1: wait.c })
          }
        }
        return
      }
      opening.current = null
      typed = wait.typed
      ;[ar, ac] = [wait.r, wait.c]
    }
    const current = shown(d, ar, ac)
    const open = () => begin(current + typed, current, 'edit', d?.hidden)
    // (drawn at once where it was waited for: what is kept goes on into this edit, not over the cell)
    if (known) open()
    else flushSync(open)
  }

  /** what was typed, written; a value the cell's list does not take is back in its cell, to be put right (Escape lets it go) */
  const write = async (e: EditState, cells: CellInput[], range: Range | Range[], row?: Held) => {
    if (e.held && cells.length === 1 && !cells[0].input) {
      asking.current = e.held
      const held = await e.held
      if (asking.current === e.held) asking.current = null
      if (!held) return row && rowIs(row, null)
    }
    let step: XlsxEditResult['step']
    let res: XlsxEditResult | null = null
    const set = client.call('xlsx.set', store.indexOf(e.sheet), cells, { ...typed, validate: true, ...(row ? { addRow: row.table.name } : {}) })
    if (await run(set.then((r) => ((step = r?.step), (res = r))))) {
      if (row) rowIs(row, res)
      return widen(range, step, e.sheet)
    }
    // (the row does not come: what was typed for it is said. The entry is back in its cell, to be put right, unless
    // the user has gone elsewhere)
    if (row) {
      const gone = row.ended
      store.know(row, 'refused')
      if (gone) return
    }
    const no = await client.call('xlsx.refused', store.indexOf(e.sheet), cells, typed).catch(() => null)
    // (typing in another cell by now, or gone to another sheet: not called back)
    const page = docOf(scrollRef.current)
    const at = (scrollRef.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? page.activeElement
    if (!no || !editableNow.current || e.refused === e.value || editNow.current || sid !== e.sheet || !scrollRef.current) return
    // (a dialog or a field of the page has the keyboard by now: the cell is open again, the keyboard is not taken from there)
    unasked.current = !!at && at !== page.body && (!!at.closest('[role="dialog"]') || !scrollRef.current.closest('.de-root')?.contains(at))
    // (the block it was typed in is selected again, that cell the active one)
    if (cells.length === 1) setSel(sel)
    setEdit({ ...e, refused: e.value, caret: e.value.length, caretEnd: e.value.length, sync: e.sync + 1 })
  }

  // Enter / Escape and the editor's blur all run before React re-renders: the first
  // one closes the edit, the blur that follows must neither write nor write twice
  const closed = useRef<EditState | null>(null)
  /** the edit that opens next does not take the keyboard */
  const unasked = useRef(false)
  /** a button of the mouse is down */
  const pressing = useRef(false)
  useEffect(() => {
    const on = (e: MouseEvent) => void (pressing.current = e.type === 'mousedown')
    const win = winOf(scrollRef.current)
    for (const t of ['mousedown', 'mouseup'] as const) win.addEventListener(t, on, true)
    return () => {
      for (const t of ['mousedown', 'mouseup'] as const) win.removeEventListener(t, on, true)
    }
  }, [])
  /** `to`: what takes the keyboard from the field that is left */
  const commit = (move?: [number, number] | Go, row?: Held, to?: EventTarget | null) => {
    const e = edit
    // (its sheet deleted: nothing is written, the view says so)
    if (!e || closed.current === e || store.indexOf(e.sheet) < 0) return
    closed.current = e
    setEdit(null)
    const value = closeFormula(e.value)
    if (value !== e.initial) {
      noteFunctions(value)
      lastRun.current = write(e, [{ r: e.r, c: e.c, ...typedInput(e, value) }], { r0: e.r, c0: e.c, r1: e.r, c1: e.c }, row)
    } else if (row) lastRun.current = addRowFor(row)
    // (a save enters it while a field of the page is typed in: `to` is not told, so where the keyboard is counts)
    const now = to === undefined ? ((scrollRef.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? docOf(scrollRef.current).activeElement) : to
    const left = now !== docOf(scrollRef.current).body && leaves(now)
    // (the grid of the other sheet has a Name box and a toolbar of its own)
    if (e.sheet !== sid) return backTo(e, move, left && (to === nameRef.current ? 'name' : !scrollRef.current?.closest('.de-xlsx')?.contains(to as Element) && 'left'))
    if (Array.isArray(move)) moveBy(move[0], move[1], false)
    else if (move) goOn(move)
    if (!left) focusGrid()
  }

  /**
   * Whether the keyboard goes where it is to stay when a cell is left for `to`: a text field (the Name box, one of the
   * toolbar), a dialog, anything of the page around the viewer. A button of the viewer gives it back to the grid.
   */
  const leaves = (to?: EventTarget | null) => {
    const el = to as Element | null | undefined
    if (!el?.closest || el === editRef.current || el === fxRef.current) return false
    return isTextEntry(el) || !!el.closest('[role="dialog"]') || !scrollRef.current?.closest('.de-root')?.contains(el)
  }

  const cancel = () => {
    const e = edit
    if (!e || closed.current === e) return
    closed.current = e
    setEdit(null)
    if (e.sheet !== sid) return backTo(e)
    focusGrid()
  }

  /** whether something done in the grid waits for a table's new row, to be entered */
  const unentered = () => !!store.held || store.leaving.size > 0
  /** enters it: resolves once all of it is in the grid or with the worker */
  const enterWaiting = async () => {
    for (let h = store.held; h; h = store.held) {
      await h.arrived
      await new Promise((r) => setTimeout(r))
      api.current.drain()
      // (nor is it played before the grid is drawn at the row; one that is not drawn is not waited for for ever)
      for (let tries = 0; store.walk?.busy || (store.held === h && !isDrawn() && ++tries < 50); ) {
        await new Promise((r) => setTimeout(r, 20))
        api.current.drain()
      }
      // (the playing waits for something of the user's own, as a composition: entered from here)
      if (store.held === h) {
        api.current.end()
        break
      }
    }
    await Promise.all([...store.leaving].map((h) => h.done))
  }

  // before a save: the cell being typed in is written (as Enter would) and the edits sent are waited for
  flush.current = async (keepTyped) => {
    // (kept: what is typed, or waits for a row, since the save was called is no part of it)
    if (!keepTyped) {
      // (what waits for a Ctrl+Arrow or an Undo is played once that is done, which waits for nobody else; where the
      // grid cannot play it, a composition that does not end or a grid that is not drawn, it is entered from here)
      for (let tries = 0, w = store.walk; w; w = store.walk) {
        if (!w.busy) {
          api.current.drain()
          if (store.walk !== w) continue
          if (++tries > 50) {
            handOver(w)
            break
          }
        }
        await new Promise((r) => setTimeout(r, 20))
      }
      if (unentered()) await enterWaiting()
      api.current.commit()
    }
    await lastRun.current.catch(() => {})
  }

  // ---------------------------------------------------------------- a table's new row (held.ts)
  /** an IME composes text in the grid's field */
  const composing = useRef(false)
  /** what the hidden field holds while it may not be emptied: text composed while a row is awaited */
  const [sinkText, setSinkText] = useState('')
  const draining = useRef(false)
  const [, setPlayTick] = useState(0)
  /**
   * The wait that takes what the user does now, for a table's new row or for what else is under way (`Walk`): none
   * while what it took is being played
   */
  const gathering = (): { queue: Gathered[] } | null => (draining.current ? null : store.held?.sheet === sid ? store.held : store.walk)
  const gather = (g: Gathered) => {
    const h = gathering()!
    h.queue.push(g)
    // (from here on the document has something that is not saved, and would be lost with it)
    if ((h === store.held && h.queue.length === 1) || 'text' in g || 'paste' in g) store.edited()
  }
  /** the text of the hidden field, taken out of it */
  const takeSink = (el: HTMLTextAreaElement) => {
    const v = el.value
    el.value = ''
    setSinkText('')
    if (v) gather({ text: v })
  }
  const awaitRow = (t: TableEnd): Held => {
    const was = store.held
    const h = new Held(sid, { r: t.r, c: t.c }, { name: t.table, c0: t.c0, c1: t.c })
    h.options = typed
    // (`Tab` played from what was gathered: the rest of it belongs to the row after)
    if (was) {
      h.queue = was.queue.splice(0)
      was.close()
    } else if (store.walk) h.queue = store.walk.queue.splice(0)
    store.held = h
    h.unwatch = client.link?.watch((live) => {
      if (!live) store.know(h, 'refused')
    })
    return h
  }
  /** the answer to what was to add the row */
  const rowIs = (h: Held, res: XlsxEditResult | null | undefined) =>
    store.know(h, res === undefined || res?.rowRefused ? 'refused' : res?.addedRow !== undefined ? { added: res.addedRow } : 'plain')
  const addRowFor = async (h: Held) => {
    let res: XlsxEditResult | null | undefined
    await run(client.call('xlsx.addRow', place(), h.table.name).then((r) => (res = r)))
    rowIs(h, res)
  }
  store.grid = (h) => {
    const { from, outcome } = h
    const aside = () => lineMove({ down: false, back: false }, from.c)
    // (no row for what was typed: the selection stays, and it is said, as for a row the user has gone away from)
    if (outcome === 'refused') {
      end()
      setSinkText('')
      return
    }
    if (outcome === 'plain' || !outcome) moveBy(...aside(), false)
    else {
      const c = store.sheet(place()).tableEnds.find((x) => x.table === h.table.name)?.c0 ?? h.table.c0
      tabStart.current = null
      setSel({ ar: outcome.added, ac: c, fr: outcome.added, fc: c })
      scrollIntoView(outcome.added, c)
    }
    h.playing = true
    setPlayTick((n) => n + 1)
  }
  /** something sets out: the wait it starts, or goes on in, when it is one of those kept */
  const startWalk = () => {
    const w = (store.walk ??= { queue: [], busy: 0, steps: 0 })
    w.busy++
    return w
  }
  /** it is done: what was kept for it is played, once the grid is drawn with the selection there */
  const walkOver = (w: Walk) => {
    if (store.walk !== w || --w.busy) return
    // (text still being composed is in the hidden field, not kept yet: `drainWalk` gives it to the cell)
    const more = w.queue.length > 0 || composing.current
    if (!more) store.walk = null
    // (the grid that is there now draws, an Undo's may be of another sheet)
    if (more || store.held) store.emit()
  }
  /** something the worker is asked for, which what is typed and pressed next waits for */
  const inStep = async <T,>(run: (w: Walk) => Promise<T>): Promise<T> => {
    const w = startWalk()
    w.steps++
    try {
      return await run(w)
    } finally {
      // (a turn later: the grid has drawn its selection)
      setTimeout(() => {
        w.steps--
        walkOver(w)
      })
    }
  }
  /** it chooses by itself which cells it is for */
  const ownPlace = (g: Gathered) => ('run' in g && g.from === 'place') || ('pick' in g && !g.pick.shift && !g.pick.add)
  /** a key that moves about and writes nothing */
  const moves = (g: Gathered) => 'key' in g && (/^(Arrow|Home|End|Page)/.test(g.key.key) || (!g.key.ctrlKey && !g.key.metaKey && /^(Tab|Enter|Escape)$/.test(g.key.key)))
  /** whether all that waits for a key only moves about: nothing typed, pasted, copied or written would be lost with it */
  const onlyMoves = (w: Walk) => !w.steps && !composing.current && w.queue.every(moves)
  /** Escape, or a press of the mouse, where the keys only move about: they do not any more */
  const endWalk = () => {
    if (!store.walk || !onlyMoves(store.walk)) return false
    store.walk = null
    setSinkText('')
    return true
  }
  useEffect(() => {
    const press = () => {
      // (the user goes to a field: no command did)
      beneath.current = null
      endWalk()
    }
    const win = winOf(scrollRef.current)
    win.addEventListener('pointerdown', press, true)
    return () => win.removeEventListener('pointerdown', press, true)
  }, [store]) // eslint-disable-line react-hooks/exhaustive-deps
  /**
   * Whether the grid is drawn with the selection as it was set last: what is played goes by what was drawn. A slow
   * machine draws it a while after a jump, an Undo or a table's new row has set it, and an effect of the drawing before
   * may ask for the playing in between (a key went on from the cell before, what was typed for the row wrote over it).
   */
  const isDrawn = () => wanted.current === api.current.picked
  /**
   * The grid cannot do what is kept: it is going (another sheet, a chart sheet, the view itself), or cannot be drawn.
   * What was typed is for where the key or the Undo under way goes, and is entered there once that says; with nothing
   * under way, in the selected cell.
   */
  const handOver = (w: Walk) => {
    store.walk = null
    // (what follows another name typed is for cells only a grid can find: it is not written into those of the first)
    const named = w.queue.findIndex((g) => 'run' in g && g.from === 'place')
    if (named >= 0) {
      const lost = new Held(sid, { r: 0, c: 0 }, { name: '', c0: 0, c1: 0 })
      lost.queue = w.queue.splice(named)
      lost.outcome = 'refused'
      store.leave(lost)
      store.away(lost)
    }
    if (w.queue.every((g) => moves(g) || 'pick' in g || 'back' in g || 'press' in g || 'run' in g)) return
    const at = isDrawn() ? s.sel : wanted.current
    const h = new Held(sid, { r: at?.ar ?? 0, c: at?.ac ?? 0 }, { name: '', c0: 0, c1: 0 })
    h.queue = w.queue.splice(0)
    h.options = typed
    store.leave(h)
    if (w.busy) w.gone = h
    else enterAt(h, h.from)
  }
  const enterAt = (h: Held, at: { r: number; c: number }) => {
    if (h.resume) return
    h.resume = at
    store.away(h)
  }
  useLayoutEffect(() => {
    // (a grid that is new draws the sheet's selection: nothing asked of the one before is waited for)
    if (store.walk) store.walk.moving = false
    return () => {
      const w = store.walk
      if (w && !w.moving) handOver(w)
    }
  }, [store]) // eslint-disable-line react-hooks/exhaustive-deps
  /** a key has found where it goes: there, or, its grid gone, what was typed for it is entered there */
  const arrive = (w: Walk, r: number, c: number, extend: boolean) => {
    if (w.gone) enterAt(w.gone, { r, c })
    else if (store.walk === w) gotoCell(r, c, extend)
  }
  /** what was typed for a place that is not found is entered nowhere, and it is said */
  const lostWith = (h: Held) => {
    if (h.resume) return
    h.outcome = 'refused'
    store.away(h)
  }
  /** a key that found no way (its rows could not be read) */
  const lostWay = (w: Walk) => {
    if (w.gone) lostWith(w.gone)
    walkOver(w)
  }
  /** text played last, and the keyboard elsewhere by now: entered, as when a cell being typed in is left */
  const leaveEdit = () => void (awayMeanwhile() && !opening.current && flushSync(() => api.current.commit()))
  /** where the keyboard was when the last command was played: elsewhere now, that command has opened something */
  const beneath = useRef<Element | null>(null)
  const keyboardAt = () => (scrollRef.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? null
  /** a dialog whose contents the worker is asked for: what is typed meanwhile is not for the cells */
  const opens = (open: () => Promise<void>) => {
    beneath.current = keyboardAt()
    return inStep(open)
  }
  /** plays the first of what is kept; false: there is none. Typed behind what opened a field, it is for that field, and behind a dialog or a menu for nothing, never for a cell */
  const playNext = (queue: Gathered[]) => {
    const now = keyboardAt()
    const was = beneath.current
    if (now && was && now !== was && ![docOf(now).body, scrollRef.current, editRef.current, fxRef.current].includes(now as HTMLElement)) {
      const next = queue.findIndex((g) => !('text' in g || 'paste' in g || 'key' in g))
      const typed = queue.splice(0, next < 0 ? queue.length : next).map((g) => ('text' in g ? g.text : 'paste' in g ? g.paste : ''))
      // (a list to choose from takes no text, and the browser would write it where text was typed last)
      if (isTextEntry(now) && now.tagName !== 'SELECT') docOf(now).execCommand('insertText', false, typed.join(''))
    }
    beneath.current = now
    const g = queue.shift()
    if (g) flushSync(() => api.current.play(g))
    return !!g
  }
  const drainWalk = () => {
    const w = store.walk
    if (!w || w.busy || draining.current) return
    draining.current = true
    try {
      while (store.walk === w && !w.busy && scrollRef.current && !s.goto && !composing.current && !opening.current && isDrawn()) {
        if (!playNext(w.queue)) break
      }
      if (!w.queue.length) leaveEdit()
    } finally {
      draining.current = false
    }
    if (store.walk !== w || w.busy || w.queue.length || opening.current || !isDrawn()) return
    store.walk = null
    if (composing.current && editRef.current) api.current.sinkStart(editRef.current, true)
    setSinkText('')
  }
  /** plays what was gathered into the grid, one thing at a time, nothing of the user's coming between */
  const drain = () => {
    const h = store.held
    if (!h) return drainWalk()
    if (!h.playing || h.sheet !== sid || draining.current || !isDrawn()) return
    draining.current = true
    try {
      while (store.held === h && !store.walk?.busy && !s.goto && !composing.current && !opening.current && isDrawn()) {
        if (!playNext(h.queue)) break
      }
      if (!h.queue.length) leaveEdit()
    } finally {
      draining.current = false
    }
    if (store.held !== h || h.queue.length || store.walk?.busy || opening.current || !isDrawn()) return
    store.release(h)
    // (text still being composed stays in the field, which becomes the editor of the cell)
    if (composing.current && editRef.current) api.current.sinkStart(editRef.current, true)
    setSinkText('')
  }
  /** the user goes elsewhere while the row is awaited */
  const end = () => {
    const h = store.held
    if (!h) return
    if (composing.current && editRef.current) {
      composing.current = false
      takeSink(editRef.current)
    }
    // (the row is there: from its cell on, drawn there yet or not)
    const at = isDrawn() ? act : { r: wanted.current.ar, c: wanted.current.ac }
    store.detach(h.playing ? { r: at.r, c: at.c } : undefined)
  }
  /** keeps a key that ends or moves an entry, or is a command of the grid's, in its order with the text */
  const keepKey = (e: React.KeyboardEvent) => {
    if (e.nativeEvent.isComposing || e.keyCode === 229) return
    const mod = e.metaKey || e.ctrlKey
    const queue = gathering()!.queue
    const last = queue[queue.length - 1]
    // (a character: it comes as text. Shift+Space after text is one; else it selects the row)
    if (e.key.length === 1 && (!mod || (e.ctrlKey && e.altKey)) && !(e.code === 'Space' && e.shiftKey && (!last || 'key' in last))) {
      // (a command of a menu leaves the keys with the grid itself: the field takes the character from there)
      if (editRef.current && e.target !== editRef.current) editRef.current.focus({ preventScroll: true })
      return
    }
    const k = keyOf(e)
    const ours = mod
      ? ['z', 'y', 'b', 'i', 'u', 'd', 'r', 'k', '\\', 'x', 'f', 'h', 'a', 's', 'l', ';', ' '].includes(k) || e.code === 'Semicolon' || e.code === 'Space' || /^(Enter|Arrow|Home|End|Page|Delete|Backspace)/.test(e.key)
      : /^(Enter|Tab|Escape|Delete|Backspace|Arrow|Home|End|Page|F2$|F4$|F8$| $)/.test(e.key) || (e.altKey && e.code === 'Equal')
    // (copy, cut and paste come as events of their own; the rest is the browser's)
    if ((!ours && !sheetCommand(e, whole)) || (mod && k === 'x' && !e.shiftKey)) return
    e.preventDefault()
    if (e.repeat && mod && e.code === 'Semicolon') return
    const { key, code, shiftKey, ctrlKey, metaKey, altKey } = e
    gather({ key: { key, code, shiftKey, ctrlKey, metaKey, altKey } })
  }
  /** one thing gathered, done as if done now */
  const play = (g: Gathered) => {
    const insert = (v: string) =>
      setEdit((p) => (p ? { ...p, value: p.value.slice(0, p.caret) + v + p.value.slice(p.caretEnd), caret: p.caret + v.length, caretEnd: p.caret + v.length, sync: p.sync + 1, point: undefined } : p))
    // (`Space` comes as the text it types: on a checkbox it turns it, as the key does when nothing waits)
    if ('text' in g && g.text === ' ' && !edit && editable && boxAt(act.r, act.c)) return void (!refuseAside() && inStep(turnSelected))
    if ('text' in g) return edit ? insert(g.text) : void (!refuseAside() && startEdit(g.text))
    if ('paste' in g) return edit ? insert(g.paste) : void (!refuseAside() && (g.values ? pasteValues(g.paste) : pasteText(g.paste, g.html)))
    if ('copy' in g) return oneRange() && !(g.copy && refuseAside()) ? takeCopy(g.copy, g.later) : g.later.drop()
    if ('pick' in g) return pressedCell(g.pick)
    if ('back' in g) return takeBack(g.back)
    // (text not ended with Enter is of the cell it was typed for)
    if ('run' in g && g.from) commit()
    if ('run' in g) return void g.run(api.current)
    if ('press' in g) {
      // (a button of the bar of another sheet is gone with it: the same one of this sheet's)
      const { isConnected, title } = g.press
      return (isConnected ? g.press : [...(viewer.bar?.querySelectorAll('button') ?? [])].find((b) => title && b.title === title))?.click()
    }
    let taken = false
    const el = editRef.current
    const e = { ...g.key, keyCode: 0, nativeEvent: { isComposing: false }, target: el, currentTarget: el, preventDefault: () => (taken = true), stopPropagation: () => {} } as unknown as React.KeyboardEvent<HTMLTextAreaElement>
    if (!edit) return onKeyDown(e)
    editKeys(e)
    if (taken || g.key.ctrlKey || g.key.metaKey) return
    // (what the field itself does with a key)
    const { key } = g.key
    let { caret: a, caretEnd: b, value } = edit
    if (key === 'Backspace') a = a === b ? Math.max(0, a - 1) : a
    else if (key === 'Delete') b = a === b ? Math.min(value.length, b + 1) : b
    else if (key === 'ArrowLeft') a = b = Math.max(0, a - 1)
    else if (key === 'ArrowRight') a = b = Math.min(value.length, b + 1)
    else return
    if (key === 'Backspace' || key === 'Delete') {
      value = value.slice(0, a) + value.slice(b)
      b = a
    }
    setEdit((p) => (p ? { ...p, value, caret: a, caretEnd: b, sync: p.sync + 1, point: undefined } : p))
  }
  useEffect(() => {
    if (store.held?.playing ? store.held.sheet === sid : !store.held && store.walk && !store.walk.busy) setTimeout(() => api.current.drain())
  })
  useLayoutEffect(() => {
    if (editable) return
    api.current.end()
    // (and Format cells goes: it does not come back when editing does)
    letGo(formatting?.held)
    setFormatting(undefined)
  }, [editable])
  useLayoutEffect(() => () => api.current.end(), [])

  /** the cells of the filters on the sheet: its own and its tables' */
  const listsNow = () => (s.filter ? [s.filter.range, ...s.tableFilters] : s.tableFilters)
  const lists = listsNow()
  /**
   * whether a filter hides row `r`: what is typed or pasted into a selection goes past it (`filtered.ts`). As the sheet
   * is when asked, not as it was drawn: a paste that waited goes by the filter of then.
   */
  const filtered = (r: number) => filteredRow(listsNow(), r, s.rowAxis.hidden(r))
  /** the first `n` rows from `from` on that the filter does not hide */
  const shownRows = (from: number, n: number) => {
    const out: number[] = []
    for (let r = from; out.length < n; r++) if (!filtered(r)) out.push(r)
    return out
  }
  const shownWithin = (r0: number, r1: number) => {
    let n = 0
    for (let r = r0; r <= r1; r++) if (!filtered(r)) n++
    return n
  }

  /** Ctrl+Enter: the entry goes into every cell of the selection (a formula keeps its relative references) */
  const commitFill = () => {
    const e = edit
    if (!e || closed.current === e || store.indexOf(e.sheet) < 0) return
    // (every cell of the ranges, each once)
    const R = e.sheet === sid ? rects : [{ r0: e.r, c0: e.c, r1: e.r, c1: e.c }]
    const bands = bandsOf(R)
    if (bands.reduce((n, b) => n + (b.r1 - b.r0 + 1) * b.cols.reduce((w, [c0, c1]) => w + c1 - c0 + 1, 0), 0) > 100_000) return setToast(str.xlsx.fillLimit(100_000, str.locale))
    // (the entry stays open)
    if (e.sheet === sid && unended()) return
    closed.current = e
    setEdit(null)
    const value = closeFormula(e.value)
    const cells: CellInput[] = []
    for (const band of bands)
      for (let r = band.r0; r <= band.r1; r++) {
        if (e.sheet === sid && filtered(r)) continue
        for (const [c0, c1] of band.cols)
          for (let c = c0; c <= c1; c++) {
            const m = e.sheet === sid ? mergeAt(r, c) : undefined
            if (m && (m.r0 !== r || m.c0 !== c)) continue
            let input = value
            if (isFormula(value) && (r !== e.r || c !== e.c)) {
              try {
                input = '=' + translateFormula(value.slice(1), r - e.r, c - e.c)
              } catch {
                input = value
              }
            }
            cells.push({ r, c, ...typedInput(e, input) })
          }
      }
    // (nothing was typed, and what the cell holds is not said: the empty text shown for it is not written in its place)
    if (!e.hidden || value !== e.initial) {
      noteFunctions(value)
      lastRun.current = write(e, cells, R)
    }
    if (e.sheet !== sid) return backTo(e)
    focusGrid()
  }

  /** text arrived in the hidden field of the selected cell (an IME, a virtual keyboard, an emoji picker, a key): the edit starts with it */
  const sinkStart = (el: HTMLTextAreaElement, composing = false) => {
    if (gathering()) return composing ? setSinkText(el.value) : takeSink(el)
    const v = el.value
    if (v && editable && !s.done) {
      // not kept for later: it would be entered, unseen, with the first key after the sheet is ready
      el.value = ''
      setToast(str.xlsx.sheetLoading)
    }
    if (!v || !editable || !s.done) return
    if (!edit && (refuseAside() || refuseLocked())) {
      el.value = ''
      return
    }
    const wait = pendingEdit()
    // (text being composed is not taken out of the field under the IME: the edit starts with it, as without F2, and
    // the keys kept so far are let go with the edit that was being opened)
    if (wait && composing) opening.current = null
    else if (wait) {
      wait.typed += v
      el.value = ''
      return
    }
    scrollIntoView(act.r, act.c)
    // (an edit begun by F2 that is not drawn yet, the field emptied for it above: the text goes at its caret)
    setEdit((p) =>
      p && p.mode === 'edit'
        ? { ...p, value: p.value.slice(0, p.caret) + v + p.value.slice(p.caretEnd), caret: p.caret + v.length, caretEnd: p.caret + v.length, sync: p.sync + 1 }
        : { sheet: sid, r: act.r, c: act.c, value: v, initial: '\u0000', bar: false, mode: 'enter', caret: el.selectionStart ?? v.length, caretEnd: el.selectionEnd ?? v.length, sync: 0 },
    )
  }

  /** F4: the reference at the caret goes relative → $A$1 → A$1 → $A1 → relative, both ends of a range alike */
  const cycleAbsolute = () => {
    if (!edit || !fctx) return
    const f = fctx.refs.find((x) => edit.caret >= x.s && edit.caretEnd <= x.e)
    if (!f) return
    const bang = f.text.lastIndexOf('!')
    const parts = f.text.slice(bang + 1).split(':')
    const m = /^(\$?)([A-Za-z]*)(\$?)(\d*)$/.exec(parts[0])
    if (!m) return
    const [, col, , row] = m
    const state = `${col ? 1 : 0}${row ? 1 : 0}`
    const next = state === '00' ? '11' : state === '11' ? '01' : state === '01' ? '10' : '00'
    const text = f.text.slice(0, bang + 1) + parts.map((x) => x.replace(/^(\$?)([A-Za-z]*)(\$?)(\d*)$/, (_, _c: string, letters: string, _r: string, digits: string) => (letters && next[0] === '1' ? '$' : '') + letters + (digits && next[1] === '1' ? '$' : '') + digits)).join(':')
    setEdit((p) => (p ? { ...p, value: p.value.slice(0, f.s) + text + p.value.slice(f.e), caret: f.s + text.length, caretEnd: f.s + text.length, sync: p.sync + 1, point: undefined } : p))
  }

  /** formula edited from another sheet: return to the edited cell's sheet */
  const backTo = (e: EditState, go?: [number, number] | Go, keys?: 'name' | 'left' | false) => {
    const to = store.indexOf(e.sheet)
    if (to < 0) return
    const t = store.sheet(to)
    // (the cell is one of several selected: they stay so)
    const block = t.sel?.ar === e.r && t.sel.ac === e.c ? (go && !Array.isArray(go) ? walked(t, t.sel, go) : t.sel) : null
    const move = Array.isArray(go) ? go : go && !block ? lineMove(go, e.c) : [0, 0]
    const r = Math.max(0, e.r + move[0])
    const c = Math.max(0, e.c + move[1])
    t.sel = (!Array.isArray(go) && block) || { ar: r, ac: c, fr: r, fc: c }
    store.focusGrid = keys || true
    onSheet(to)
  }

  // ---------------------------------------------------------------- formula assist

  const own = !!edit && edit.sheet === sid
  const inCell = own && !edit?.bar
  const fctx = edit && isFormula(edit.value) ? formulaContext(edit.value, edit.caret) : null
  const pointOk = !!edit && canPoint(edit, fctx)
  const pointActive = !!edit?.point && edit.point.e === edit.caret && edit.caret === edit.caretEnd

  // references of the formula being edited: colored spans + boxes on this sheet
  const refSpans: { s: number; e: number; color: string }[] = []
  const refBoxes: { r0: number; c0: number; r1: number; c1: number; color: string; point: boolean }[] = []
  if (fctx && edit) {
    const colors = new Map<string, string>()
    for (const f of fctx.refs) {
      const k = refKey(f.text)
      let color = colors.get(k)
      if (!color) colors.set(k, (color = REF_COLORS[colors.size % REF_COLORS.length]))
      refSpans.push({ s: f.s, e: f.e, color })
      const sh = f.ref.sheet
      const target = sh === undefined ? store.indexOf(edit.sheet) : meta.sheets.findIndex((x) => x.name.toLowerCase() === sh.toLowerCase())
      if (target === sheet) refBoxes.push({ r0: f.ref.r0, c0: f.ref.c0, r1: f.ref.r1, c1: f.ref.c1, color, point: pointActive && f.s === edit.point!.s })
    }
  }

  // (a reference pointed at is no word being typed: the arrows go on pointing, also at Q1 beside a name Q1_Sales)
  const typing = fctx?.word && !pointActive && edit?.noSuggest !== fctx.word.s && edit?.caret === edit?.caretEnd ? fctx.word : undefined
  const word = typing && edit?.chosen?.s === typing.s && edit.chosen.text === typing.text ? undefined : typing
  // (before a parenthesis only a function can stand; a reference typed, `=Q1` beside a name Q1_Sales, is one)
  const offered = word?.call || word?.ref ? NO_NAMES : names
  // a formula that begins ("=" and nothing after it yet): the functions the reader enters most are offered
  const begun = !!edit && !!fctx && edit.noSuggest !== 0 && edit.caret === edit.caretEnd && edit.caret > 0 && !edit.value.slice(1).trim()
  // (TRUE and FALSE are values as they stand: no function is offered for them, Enter enters "=A1=TRUE")
  const wordText = word?.text ?? ''
  const sugg = useMemo<Suggestion[]>(() => (begun ? commonFunctions(recentFunctions(), 8) : /^(true|false)$/i.test(wordText) ? [] : suggestWords(wordText, offered, 8)), [begun, wordText, offered])
  const hint = !sugg.length && fctx?.call ? functionInfo(fctx.call.name) : undefined
  const sugKey = begun ? '=' : word ? `${word.s}:${word.text}` : ''
  // The function the keys are on: the first one of a name being typed. Of the functions offered as a formula begins,
  // none (-1) until Alt+Down goes into the list: the arrows still point at cells there, and Enter enters what is typed.
  const sugIdx = sugAt?.key === sugKey ? Math.min(sugAt.idx, sugg.length - 1) : begun ? -1 : 0
  /** Enter enters what is typed (`=Rate`, not a function it is the start of), but for a function the keys went to in the list */
  const keyed = sugAt?.key === sugKey && sugAt.keyed
  const setSugIdx = (idx: number, by?: 'keys') => setSugAt({ key: sugKey, idx, keyed: by === 'keys' || keyed })
  // (the list opened with the keys is over cells: another sheet is shown to click in it)
  useEffect(() => setSugAt(null), [sugKey, sid])

  const naming = !!fctx
  const nameSheet = edit?.sheet
  useEffect(() => {
    if (!naming || nameSheet === undefined) return
    let live = true
    client.call('xlsx.names', store.indexOf(nameSheet)).then((n) => live && setNames(n), () => {})
    return () => {
      live = false
    }
  }, [naming, nameSheet])

  const inputEl = (): HTMLTextAreaElement | null => (inCell ? editRef.current : fxRef.current)

  // push focus + caret into the active input (start, pointing, autocomplete, sheet switch)
  useLayoutEffect(() => {
    if (!edit) return
    const el = inputEl()
    if (!el) return
    if (unasked.current) return void (unasked.current = false)
    if (awayMeanwhile()) return
    const root = el.getRootNode() as Document | ShadowRoot
    if (root.activeElement !== el) el.focus({ preventScroll: true })
    else if (edit.sync && el === editRef.current && typeof matchMedia === 'function' && matchMedia('(pointer: coarse)').matches) {
      // the field had the focus without an on-screen keyboard (`inputMode` none): focus it again, now that the edit opens it
      hold.current = true
      el.blur()
      el.focus({ preventScroll: true })
      hold.current = false
    }
    if (!edit.sync) return
    el.setSelectionRange(edit.caret, edit.caretEnd)
    // (a value that is refused while the mouse is still down on what was clicked: the way it moves is no selection in here)
    if (!edit.refused || !pressing.current) return
    const { caret, caretEnd } = edit
    const up = () => setTimeout(() => el.isConnected && root.activeElement === el && el.setSelectionRange(caret, caretEnd))
    const win = winOf(el)
    win.addEventListener('mouseup', up, { once: true, capture: true })
    return () => win.removeEventListener('mouseup', up, true)
  }, [edit?.sync, inCell, edit !== null]) // eslint-disable-line react-hooks/exhaustive-deps

  // (told during the key that set another caret, F2 after the keyboard came from elsewhere: that one is not in the field
  // yet, and what is read there is the caret of before)
  const readCaret = (el: HTMLTextAreaElement) => {
    const a = el.selectionStart ?? el.value.length
    const b = el.selectionEnd ?? a
    setEdit((p) => (p && p.sync === edit?.sync && (p.caret !== a || p.caretEnd !== b) ? { ...p, caret: a, caretEnd: b } : p))
  }

  const onInput = (el: HTMLTextAreaElement) => {
    const v = el.value
    const a = el.selectionStart ?? v.length
    const b = el.selectionEnd ?? a
    setEdit((p) => (p ? { ...p, value: v, caret: a, caretEnd: b, point: undefined } : p))
  }

  /** inserts / replaces the pointed reference at the caret */
  const pointAt = (ar: number, ac: number, fr: number, fc: number) => {
    setEdit((p) => {
      if (!p) return p
      const text = rangeText(ar, ac, fr, fc, sid !== p.sheet ? meta.sheets[sheet]?.name : undefined)
      const live = p.point && p.point.e === p.caret && p.caret === p.caretEnd
      const s0 = live ? p.point!.s : p.caret
      const e0 = live ? p.point!.e : p.caretEnd
      if (live && p.value.slice(s0, e0) === text) return p
      const end = s0 + text.length
      return { ...p, value: p.value.slice(0, s0) + text + p.value.slice(e0), caret: end, caretEnd: end, sync: p.sync + 1, point: { s: s0, e: end, sheet: sid, ar, ac, fr, fc } }
    })
  }

  const pointDrag = useRef<{ ar: number; ac: number; axis: 'cell' | 'col' | 'row' } | null>(null)

  /** keyboard pointing (Enter mode): arrows move the reference, Shift extends it */
  const movePoint = (dr: number, dc: number, extend: boolean) => {
    const p = edit?.point && pointActive && edit.point.sheet === sid ? edit.point : null
    const baseR = p ? p.ar : own ? edit!.r : sel.ar
    const baseC = p ? p.ac : own ? edit!.c : sel.ac
    const clampR = (r: number) => Math.max(0, Math.min(rowAxis.count - 1, r))
    const clampC = (c: number) => Math.max(0, Math.min(colAxis.count - 1, c))
    if (extend) {
      const fr = clampR((p ? p.fr : baseR) + dr)
      const fc = clampC((p ? p.fc : baseC) + dc)
      pointAt(baseR, baseC, fr, fc)
      scrollIntoView(fr, fc)
    } else {
      const r = clampR(baseR + dr)
      const c = clampC(baseC + dc)
      pointAt(r, c, r, c)
      scrollIntoView(r, c)
    }
  }

  const accept = (f: Suggestion) => {
    // (a formula that begins has no word yet: the name goes in at the caret)
    const w = word ?? (begun && edit ? { s: edit.caret, e: edit.caret, call: false } : undefined)
    if (!w) return
    setEdit((p) => {
      if (!p) return p
      if (f.of !== undefined) {
        const at = w.s + f.name.length
        return { ...p, value: p.value.slice(0, w.s) + f.name + p.value.slice(w.e), caret: at, caretEnd: at, sync: p.sync + 1, point: undefined, chosen: { s: w.s, text: f.name } }
      }
      const noArgs = !f.args.length && !f.variadic
      const ins = f.name + (w.call ? '' : noArgs ? '()' : '(')
      const caret = w.s + f.name.length + (noArgs && !w.call ? 2 : 1)
      return { ...p, value: p.value.slice(0, w.s) + ins + p.value.slice(w.e), caret, caretEnd: caret, sync: p.sync + 1, point: undefined }
    })
  }

  /**
   * How many rows PageDown (`dir` 1) or PageUp goes: as many as are one view high together, as high as they are (with
   * rows of one height, the rows that fit less one). No row is passed over.
   */
  const pageRows = (dir: 1 | -1, extend: boolean): number => {
    const m = !extend ? mergeAt(sel.ar, sel.ac) : undefined
    return pageOf(rowAxis, frozen.rows, mainH, m && dir > 0 ? m.r1 : extend ? sel.fr : sel.ar, dir)
  }
  /** the same sideways (Alt+PageDown, Alt+PageUp) */
  const pageCols = (dir: 1 | -1): number => {
    const m = mergeAt(sel.ar, sel.ac)
    return pageOf(colAxis, frozen.cols, mainW, m && dir > 0 ? m.c1 : sel.ac, dir)
  }
  const pageOf = (axis: Axis, held: number, view: number, from: number, dir: 1 | -1): number => {
    if (dir > 0) {
      const top = Math.max(from, held)
      const end = axis.pos(top) + view
      let to = (end >= axis.total() ? axis.count : axis.index(end)) - 1
      if (to > top + 1) to = Math.max(top + 1, axis.prev(to))
      return Math.max(1, to - from)
    }
    const start = axis.pos(from + 1) - view
    let to = start <= 0 ? 0 : axis.index(start - 1) + 1
    if (to < from - 1) to = Math.min(from - 1, axis.next(to))
    return Math.min(-1, to - from)
  }

  /**
   * The row or column a move by `d` from `from` to `to` ends on: `to`, or when that is hidden the next shown one
   * further on; where none is, the last shown one on the way, else `from`, or when that is hidden (a sheet opens on A1)
   * the shown one next to it. (What is typed into a hidden cell is not seen.)
   */
  const stepped = (axis: Axis, to: number, from: number, d: number): number => {
    const on = d < 0 ? axis.prev(to) : axis.next(to)
    if (on >= 0 && on < axis.count) return on
    const last = from === to ? from : from < to ? Math.max(from, axis.prev(to)) : Math.min(from, axis.next(to))
    if (!axis.hidden(last)) return last
    const near = d < 0 ? axis.next(from) : axis.prev(from)
    return near >= 0 && near < axis.count ? near : from
  }

  const moveBy = (dr: number, dc: number, extend: boolean) => {
    const baseR = extend ? sel.fr : sel.ar
    const baseC = extend ? sel.fc : sel.ac
    const m = !extend ? mergeAt(sel.ar, sel.ac) : undefined
    let r = baseR + dr
    let c = baseC + dc
    if (m && dr > 0) r = m.r1 + dr
    if (m && dc > 0) c = m.c1 + dc
    r = stepped(rowAxis, Math.max(0, Math.min(rowAxis.count - 1, r)), baseR, dr)
    c = stepped(colAxis, Math.max(0, Math.min(colAxis.count - 1, c)), baseC, dc)
    if (extend) extendTo(r, c, { dr, dc })
    else moveTo(r, c)
    scrollIntoView(r, c)
    return { r, c }
  }

  /** the rows r0..r1 of this sheet, or of sheet `of`, as the worker has them (the cached blocks where they are whole, else read); `fixed` gets those with a height of their own */
  const rowsOf = async (r0: number, r1: number, fixed?: Set<number>, of = sid): Promise<Map<number, CellOut[]>> => {
    const held = of === sid ? s : store.sheet(store.indexOf(of))
    const out = new Map<number, CellOut[]>()
    for (let b = Math.floor(r0 / BLOCK); b <= Math.floor(r1 / BLOCK); b++) {
      const cached = held.blocks.get(b)
      let rows = cached?.complete && !cached.stale ? cached.rows : undefined
      if (rows) cached!.fixed.forEach((r) => fixed?.add(r))
      else {
        const read = (await client.call('xlsx.block', store.indexOf(of), b * BLOCK, (b + 1) * BLOCK, false, store.signs)).rows
        rows = new Map(read.map((x) => [x.r, x.cells]))
        if (fixed) for (const x of read) if (x.fixed) fixed.add(x.r)
      }
      for (const [r, cells] of rows) if (r >= r0 && r <= r1) out.set(r, cells)
    }
    return out
  }

  /**
   * The row or column a jump to `to` (from `from`) ends on: `to`, or when it is hidden the shown one nearest to it on
   * the way there. (Ctrl+Down in a filtered list went to its last row, filtered out: what was typed next went into a
   * cell that does not show.)
   */
  const shownOn = (axis: Axis, to: number, from: number): number => {
    const on = to >= from ? axis.prev(to) : axis.next(to)
    if (to >= from ? on >= from : on <= from) return on
    // (none on the way: the first one past it)
    return to >= from ? Math.min(axis.count - 1, axis.next(from)) : Math.max(0, axis.prev(from))
  }

  const gotoCell = (r: number, c: number, extend: boolean) => {
    const keys = { dr: r - sel.fr, dc: c - sel.fc }
    r = shownOn(rowAxis, r, extend ? sel.fr : sel.ar)
    c = shownOn(colAxis, c, extend ? sel.fc : sel.ac)
    if (extend) extendTo(r, c, keys)
    else moveTo(r, c)
    scrollIntoView(r, c)
  }

  /**
   * Ctrl+Arrow, as Excel has it: from a filled cell with a filled neighbour to the last cell of that block; else to
   * the next filled cell, or to the end of the data when there is none.
   */
  const jump = async (dr: number, dc: number, extend: boolean, waited?: Walk) => {
    const w = waited ?? startWalk()
    if (!waited && afterEdits(w, () => void api.current.jump(dr, dc, extend, w))) return
    try {
      await jumpTo(dr, dc, extend, w)
    } finally {
      lostWay(w)
    }
  }
  const jumpTo = async (dr: number, dc: number, extend: boolean, w: Walk) => {
    const lastR = Math.max(0, s.rows - 1)
    const lastC = Math.max(0, s.cols - 1)
    let r = extend ? sel.fr : sel.ar
    let c = extend ? sel.fc : sel.ac
    const inside = (a: number, b: number) => a >= 0 && b >= 0 && a <= lastR && b <= lastC
    const seen = new Map<number, CellOut[]>()
    let reads = 0
    const filled = async (a: number, b: number) => {
      if (!seen.has(a)) {
        const from = Math.floor(a / BLOCK) * BLOCK
        reads++
        const rows = await rowsOf(from, from + BLOCK - 1)
        for (let k = from; k < from + BLOCK; k++) seen.set(k, rows.get(k) ?? [])
      }
      return seen.get(a)!.some((x) => x[0] === b && x[1] !== '')
    }
    if (!inside(r + dr, c + dc)) return
    if ((await filled(r, c)) && (await filled(r + dr, c + dc))) {
      while (inside(r + dr, c + dc) && (await filled(r + dr, c + dc))) {
        r += dr
        c += dc
      }
    } else {
      do {
        r += dr
        c += dc
      } while (inside(r, c) && reads < 300 && !(await filled(r, c)))
      // nothing filled ahead (or too far to look): the end of the data
      if (!inside(r, c) || reads >= 300) {
        r = dr > 0 ? lastR : dr < 0 ? 0 : Math.max(0, Math.min(lastR, r))
        c = dc > 0 ? lastC : dc < 0 ? 0 : Math.max(0, Math.min(lastC, c))
      }
    }
    arrive(w, r, c, extend)
  }

  /**
   * A key that goes by what the cells hold, pressed while an edit is on its way, is done once that is in (a recalculation
   * may take seconds; in a room an edit may wait for the connection, so not for ever). False when there is none to wait
   * for. Left out when the selection moved meanwhile: the key was pressed on another cell.
   */
  const afterEdits = (w: Walk, go: () => void): boolean => {
    const sent = unanswered.current
    if (!sent) return false
    const on = s.sel
    // (a turn later: the grid has drawn what the edit changed, and `go` is of that drawing)
    // (its grid gone meanwhile, it still finds where it was going for what was typed: `w.gone`)
    void Promise.race([sent, new Promise((r) => setTimeout(r, EDIT_WAIT))]).then(() => setTimeout(() => (store.walk === w || w.gone) && (s.sel === on ? go() : lostWay(w))))
    return true
  }

  /** Home / End / Ctrl+Home / Ctrl+End */
  const homeEnd = async (end: boolean, mod: boolean, extend: boolean, waited?: Walk) => {
    // (End asks what is filled: Home does not)
    if (!end) return homeEndTo(end, mod, extend)
    const w = waited ?? startWalk()
    if (!waited && afterEdits(w, () => void api.current.homeEnd(end, mod, extend, w))) return
    try {
      await homeEndTo(end, mod, extend, w)
    } finally {
      lostWay(w)
    }
  }
  const homeEndTo = async (end: boolean, mod: boolean, extend: boolean, w?: Walk) => {
    const row = extend ? sel.fr : sel.ar
    // (Ctrl+Home with frozen panes: the first cell that scrolls)
    if (mod) return gotoCell(end ? Math.max(0, s.rows - 1) : Math.max(rowAxis.skip, frozen.rows), end ? Math.max(0, s.cols - 1) : Math.max(colAxis.skip, frozen.cols), extend)
    if (!end) return gotoCell(row, colAxis.skip, extend)
    // End: the last filled cell of the row (the last column of the sheet when the row is empty)
    const cells = (await rowsOf(row, row)).get(row) ?? []
    const last = cells.reduce((m, x) => (x[1] !== '' ? Math.max(m, x[0]) : m), -1)
    const to = last >= 0 ? last : Math.max(0, s.cols - 1)
    if (w) arrive(w, row, to, extend)
    else gotoCell(row, to, extend)
  }

  /**
   * Where Enter or Tab goes from one cell, in a row of entries: Enter goes back to the column the Tabs began in (and a
   * Shift+Enter or an arrow forgets it)
   */
  const lineMove = ({ down, back }: Go, col: number): [number, number] => {
    const start = tabStart.current
    tabStart.current = down ? null : (start ?? col)
    if (!down) return [0, back ? -1 : 1]
    return [back ? -1 : 1, start !== null && !back ? start - col : 0]
  }
  /** Enter, Tab: to the next cell, within the selection when that is several */
  const goOn = (go: Go) => {
    const next = walked(s, sel, go)
    const field = !next && !go.down ? nextUnlocked(s, { r: sel.ar, c: sel.ac }, go.back) : undefined
    if (field) {
      lineMove(go, sel.ac)
      setSel({ ar: field.r, ac: field.c, fr: field.r, fc: field.c })
      return scrollIntoView(field.r, field.c)
    }
    if (!next) return moveBy(...lineMove(go, sel.ac), false)
    tabStart.current = null
    setSel(next)
    scrollIntoView(next.ar, next.ac)
  }

  /** an edit that writes numbers, then the columns that show #### for them widened (a save waits for both); whether it was made */
  const runWide = async (p: Promise<XlsxEditResult | null>, range: Range | Range[], of = sid, most?: number) => {
    let step: XlsxEditResult['step']
    if (!(await run(p.then((r) => ((step = r?.step), r))))) return false
    await widen(range, step, of, most)
    return true
  }

  /**
   * columns that show #### for the numbers written in `range` (its first `most` rows) are widened, as Excel does (a
   * width set by hand stays), as a part of the step `joins` that wrote them. `of`: the sheet they are on, which is not
   * the one shown when a formula was finished on another sheet it points at
   */
  const widen = async (range: Range | Range[], joins: XlsxEditResult['step'], of = sid, most = 1000) => {
    // it runs after the edit's result: the document may have been closed (another one opened) meanwhile
    if (!editable || client.closed || store.indexOf(of) < 0) return
    const live = store.sheet(store.indexOf(of))
    const need = new Map<number, number>()
    for (const g of Array.isArray(range) ? range : [range]) {
      const rows = await rowsOf(g.r0, Math.min(g.r1, g.r0 + most - 1), undefined, of).catch((e: Error) => {
        if (client.closed) return null
        throw e
      })
      if (!rows) return
      for (const [, cells] of rows) {
        for (const [c, text, si, kind] of cells) {
          // (a column widened here for an earlier number grows again for a longer one; a width from the file or the user stays)
          const size = live.colAxis.own(c)
          if (c < g.c0 || c > g.c1 || kind !== 1 || !text || (meta.formats[si] ?? 'General') === 'General' || (size !== live.colAxis.def && live.autoW.get(c) !== size)) continue
          const css = (styles[si] ?? {}) as Record<string, string | number>
          // (turned or shrunk, it is not the width that shows it)
          if (css.textRotate || css.shrinkToFit) continue
          const whole = (w: number) => fittedNumber(text, w, live.rowAxis.def, css, meta.formats[si]).text === text
          if (whole(size)) continue
          // as wide as the text, and as wide as the grid needs to show it whole (it decides, by its own measure, between the number and ####)
          let w = Math.ceil(textWidth(text, css, meta.baseFont as Record<string, string>, basePx)) + 12
          while (w < 400 && !whole(w)) w += 6
          need.set(c, Math.max(need.get(c) ?? 0, w))
        }
      }
    }
    if (client.closed || !need.size || store.indexOf(of) < 0) return
    const cols = [...need].map(([c, px]) => ({ c, px: Math.min(px, 400) }))
    // (a protected sheet that keeps its widths takes what was written all the same: nothing to say)
    await run(client.call('xlsx.sheetOp', store.indexOf(of), { op: 'widen', cols, joins }).catch(() => null), 'edit', 'keeps', true)
    // (one that has another width by now was set by hand meanwhile)
    for (const { c, px } of cols) if (live.colAxis.own(c) === px) live.autoW.set(c, px)
  }

  /** the rows read at a time to fit rows or columns, and how long one is measured before the view has its turn (ms) */
  const FIT_CHUNK = 1000
  const FIT_SLICE = 50
  /** the fits by a double click that are being measured (a second click on the same edge does not start another) */
  const fitting = useRef(new Set<string>())

  /**
   * Runs `measure`, which may take long, and makes the one operation it answers, if any: one step of Undo. `measure`
   * asks `go` as it goes on: it gives the view its turn, and says false when the fit is given up: the rows (the columns,
   * by `axis`) have moved meanwhile, so what was measured is of others (that is said), or the sheet or the document is gone.
   */
  const fit = async (axis: 'row' | 'col', key: string | undefined, measure: (go: () => Promise<boolean>) => Promise<SheetOp | undefined>) => {
    if (key && fitting.current.has(key)) return
    if (key) fitting.current.add(key)
    const path = meta.sheets[place()]?.path
    let moved = false
    const watch = (res: XlsxEditResult) => {
      const m = res.relocated
      // (one of ours taken back and made again around another's moves nothing by itself)
      if (!m || res.rebased) return
      if (m.kind === 'move') moved ||= m.from === path || m.to === path
      else if (m.kind === 'sort') moved ||= axis === 'row' && m.sheet === path
      else if (m.kind === 'shift') moved ||= m.axis === axis && m.sheet === path
    }
    store.watching.add(watch)
    let since = performance.now()
    const go = async () => {
      if (performance.now() - since > FIT_SLICE) {
        await new Promise((done) => setTimeout(done))
        since = performance.now()
      }
      return !moved && !client.closed && place() >= 0
    }
    try {
      const op = await measure(go)
      if (op && (await go())) await sheetOp(op)
      else if (moved) store.say(str.xlsx.fitGivenUp)
    } catch (e) {
      if (!client.closed) sayRefused(e)
    } finally {
      store.watching.delete(watch)
      if (key) fitting.current.delete(key)
    }
  }

  /**
   * The widths of the runs of columns for their longest texts, down to the last row (double click on an edge). One of
   * headings merged across only keeps its width, as does an empty one of the default width.
   */
  const fitCols = (runs: [number, number][]) =>
    fit('col', `col ${sid} ${runs.join(' ')}`, async (go) => {
      const live = s
      const meant = (c: number) => runs.some(([a, b]) => c >= a && c <= b)
      const best = new Map<number, number>()
      // (a heading merged across columns has them all, as in Excel)
      const across = live.merges.filter((m) => m.c1 > m.c0 && runs.some(([a, b]) => m.c0 <= b && a <= m.c1))
      const headed = new Set<number>()
      const over = new Map<number, Merge[]>()
      for (let from = 0; from < live.rows; from += FIT_CHUNK) {
        const held = await rowsOf(from, Math.min(live.rows, from + FIT_CHUNK) - 1)
        for (const [r, cells] of held) {
          if (!(await go())) return
          for (const [c, text, si] of cells) {
            if (!text || !meant(c)) continue
            let merges = over.get(c)
            if (!merges) over.set(c, (merges = across.filter((m) => m.c0 <= c && c <= m.c1)))
            if (merges.some((m) => m.r0 <= r && r <= m.r1)) {
              headed.add(c)
              continue
            }
            const css = (styles[si] ?? {}) as Record<string, string | number>
            if (css.whiteSpace !== 'pre-wrap') best.set(c, Math.max(best.get(c) ?? 0, textWidth(oneLine(text), css, meta.baseFont as Record<string, string>, basePx)))
          }
        }
        if (!(await go())) return
      }
      const cols: { c: number; px: number }[] = []
      for (const [a, b] of runs) for (let c = a; c <= b; c++) {
        const w = best.get(c)
        if (!w && (headed.has(c) || live.colAxis.own(c) === colAxis.def)) continue
        cols.push({ c, px: w ? Math.min(600, Math.ceil(w) + 12) : colAxis.def })
      }
      if (cols.length === 1) return { op: 'colWidth', c0: cols[0].c, c1: cols[0].c, px: cols[0].px }
      return cols.length ? { op: 'widen', cols } : undefined
    })

  /**
   * The rows of `range` that are not fitted to a wrapped text (`rowfit.ts`) are given its height: those of wrapped
   * merged cells, and every row of a sheet whose default height was set by hand. All in one operation, a part of the step
   * `joins` (Wrap text turned on, heights taken away by a double click on an edge): one Undo takes back both.
   * `autoFit` (the double click): in such a sheet a large font gets its height written too.
   */
  const wrapUnfitted = async (ranges: Range | Range[], joins: XlsxEditResult['step'], autoFit?: boolean) => {
    const found: [number, number][] = []
    for (const range of Array.isArray(ranges) ? ranges : [ranges]) {
      // (not asked of the blocks: the edit just laid out may have dropped them all)
      if (s.setRows) found.push([range.r0, range.r1])
      else for (const m of s.merges) if (m.r1 === m.r0 && m.r0 >= range.r0 && m.r0 <= range.r1 && m.c0 <= range.c1 && m.c1 >= range.c0) found.push([m.r0, m.r0])
    }
    // (joined where they touch or overlap: a row is read and measured once, however many ranges hold it)
    const spans: [number, number][] = []
    for (const [r0, r1] of found.sort((a, b) => a[0] - b[0])) {
      const run = spans[spans.length - 1]
      if (run && r0 <= run[1] + 1) run[1] = Math.max(run[1], r1)
      else spans.push([r0, r1])
    }
    if (!spans.length) return
    const measure = async (go: () => Promise<boolean>): Promise<SheetOp | 'widened' | undefined> => {
      const live = s
      /** rows one after another of one height are one entry */
      const sizes: [number, number, number][] = []
      // to the last row that holds something or has a height of its own: a column selected whole ends far past it
      let end = live.rows - 1
      for (const r of live.rowBase.keys()) if (r > end) end = r
      /** the widths the text was first wrapped in, by column */
      const widths = new Map<number, number>()
      const widthOf = (c: number) => {
        const w = live.colAxis.own(c)
        if (!widths.has(c)) widths.set(c, w)
        return w
      }
      const widened = () => [...widths].some(([c, w]) => live.colAxis.own(c) !== w)
      for (const [r0, r1] of spans) {
        // (hidden rows are not fitted: a long stretch of them is not read either)
        for (let from = live.rowAxis.next(r0, 0); from <= Math.min(r1, end) && !widened(); from = live.rowAxis.next(from + FIT_CHUNK, 0)) {
          const last = Math.min(r1, end, from + FIT_CHUNK - 1)
          const own = new Set<number>()
          const held = await rowsOf(from, last, own)
          for (let r = live.rowAxis.next(from, 0); r <= last; r = live.rowAxis.next(r + 1, 0)) {
            if (!(await go())) return
            const cells = held.get(r) ?? []
            let h = 0
            // whether the row is one that is not fitted by itself, and needs its height written
            let unfitted = live.setRows
            // the row's height without the view's fit to wrapped text (turned text had one before): an edit writes what it did
            let now = (own.has(r) ? live.rowBase.get(r) : undefined) ?? live.rowAxis.def
            // (one without a height of its own is as high as its largest font needs)
            const font = fontNeed(cells)
            if (!own.has(r)) now = Math.max(now, font)
            // the line of a large font, of an empty cell too (1.2 of it and 3), where only a written height makes room
            let line = 0
            for (const [c, text, si, kind] of cells) {
              const css = (styles[si] ?? {}) as Record<string, string | number>
              if (autoFit && live.setRows) {
                const px = fontPx(css.fontSize, basePx)
                if (fontRowHeight(px, basePx)) line = Math.max(line, Math.ceil(px * 1.2) + 3)
              }
              if (!text || (!css.textRotate && css.whiteSpace !== 'pre-wrap')) continue
              const merge = live.merges.find((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1)
              // (a cell merged over several rows has them all to show its text: it says the height of none)
              if (merge && merge.r1 > merge.r0) continue
              if (css.textRotate) {
                const turned = Math.min(MAX_FIT_ROW, boxedHeight(rotatedHeight(text, css, meta.baseFont as Record<string, string>, basePx, Number(css.textRotate)), cellPads(css)))
                h = Math.max(h, turned)
                if (!own.has(r) && cellAsks('turned', merge, false)) now = Math.max(now, turned)
              } else {
                // (a merged cell has the width of all its columns; with all of them hidden it shows nothing to make room for)
                const across = merge && merge.c0 === c ? merge : undefined
                let width = widthOf(c)
                for (let k = c + 1; across && k <= across.c1; k++) width += widthOf(k)
                if (across && !width) continue
                const box = cellPads(css)
                h = Math.max(h, boxedHeight(wrapHeight(text, css, meta.baseFont as Record<string, string>, basePx, width - box.left - box.right, kind !== 1), box))
                unfitted ||= kind !== 1 && !!across
              }
            }
            h = Math.max(h, line)
            // (`now` has the room the view gives a large font, more than its line)
            if (!unfitted || !(line ? h !== now : h > now)) continue
            const px = line ? h : Math.max(h, font)
            const run = sizes[sizes.length - 1]
            if (run && run[1] === r - 1 && run[2] === px) run[1] = r
            else sizes.push([r, r, px])
          }
        }
      }
      if (widened()) return 'widened'
      return sizes.length ? { op: 'rowHeights', rows: sizes, ...(joins === undefined ? {} : { joins }) } : undefined
    }
    // (a column made wider or narrower meanwhile wraps the text another way: measured again, for the widths of now)
    await fit('row', undefined, async (go) => {
      let op = await measure(go)
      while (op === 'widened') op = await measure(go)
      return op
    })
  }

  /**
   * The step that edits made as one are named by, for what joins them: that of the last of them that changed something
   * (one of several ranges may have had nothing to change).
   */
  const stepOf = (res: XlsxEditResult | null): XlsxEditResult['step'] => res?.step ?? [...(res?.earlier ?? [])].reverse().find((x) => x.step !== undefined)?.step

  /**
   * AutoFit of the runs of rows (double click on an edge): their heights are taken away, so that each follows its cells
   * by itself (`rowfit.ts`), here, on paper and in Excel; those that cannot are measured, as for *Wrap text*. One step.
   */
  const autoFitRows = async (runs: [number, number][]) => {
    const key = `row ${sid} ${runs.join(' ')}`
    if (!fewEnough(runs.length) || fitting.current.has(key)) return
    fitting.current.add(key)
    let step: XlsxEditResult['step']
    try {
      const ops = runs.map(([r0, r1]): SheetOp => ({ op: 'rowHeight', r0, r1 }))
      const sent = ops.length > 1 ? client.call('xlsx.sheetOps', place(), ops, true) : client.call('xlsx.sheetOp', place(), ops[0])
      if (await run(sent.then((r) => ((step = stepOf(r)), r)), 'edit', 'carries')) await wrapUnfitted(runs.map(([r0, r1]) => ({ r0, r1, c0: 0, c1: MAX_COL })), step, true)
    } finally {
      fitting.current.delete(key)
    }
  }

  const activeCss = (styles[styleOf(act.r, act.c)] ?? {}) as Record<string, string | number>
  // whole columns / rows / the sheet go to the worker as such, not as the rows at hand: what clears, copies or formats
  // them reaches every row, those still being read and those another copy of a room has added
  const fmtRange = () => meantRange(sel, rect)
  const fmtRanges = () => (many ? areasOf(sel).map(meantOf) : fmtRange())
  const fmt = (patch: FmtPatch) => {
    // (kept from a field of the toolbar, and read only since)
    if (!editableNow.current) return Promise.resolve(false)
    if (patch.clear) pendingFmt.current = null
    return fmtAt(fmtRanges(), patch)
  }
  const openFormatCells = () => opens(async () => {
    if (!editable || !s.done) return
    const ranges = chosen()
    if (!fewEnough(ranges.length)) return
    const held = holdCells(ranges, () => {
      setFormatting(undefined)
      setToast(str.xlsx.cellsGone)
    })
    const [formats, cell] = await Promise.all([Promise.all(ranges.map((range) => client.call('xlsx.formatOf', place(), range))), client.call('xlsx.cell', place(), act.r, act.c)])
    // (another sheet meanwhile: the dialog would be of cells that are not seen)
    if (here.current.sheet !== sid || !held.cells) return letGo(held)
    const value = cell?.value ?? ''
    flushSync(() => setFormatting({ held, format: sharedFormat(formats, ranges), sample: value !== '' && Number.isFinite(Number(value)) && cell?.type !== 'string' ? Number(value) : value || 1234.5678 }))
  })
  const toggling = useRef<Promise<unknown>>(Promise.resolve())
  /** every checkbox of `ranges` to one value: ticked, but all unticked where one is ticked (as Excel turns several) */
  const turnBoxes = (ranges: Range[], sheet = place()) => {
    if (!s.done || !editableNow.current) return Promise.resolve()
    // (one turn after the other: a second press reads what the first wrote)
    toggling.current = toggling.current
      .then(async () => {
        const cells = await client.call('xlsx.checks', sheet, ranges)
        if (!cells.length) return
        const input = cells.some((x) => x.on) ? 'FALSE' : 'TRUE'
        await run(client.call('xlsx.set', sheet, cells.map(({ r, c }) => ({ r, c, input }))))
      })
      .catch(sayRefused)
    return toggling.current
  }
  /** `Space` on a box */
  const turnSelected = () => turnBoxes(many ? areasOf(sel).map(meantOf) : [fmtRange()])
  /** a click on a box turns that one; with a key held it only selects, as on the cell beside it */
  const turnClicked = (e: React.MouseEvent, r: number, c: number) => {
    if (edit || !s.done || e.shiftKey || addsRange(e, isApple())) return
    // (behind what is kept for something under way, as the press on its cell is)
    const on = place()
    inOrder((grid) => grid.turnBox({ r0: r, c0: c, r1: r, c1: c }, on))
  }
  const turnBox = (range: Range, sheet: number) => void inStep(() => turnBoxes([range], sheet))
  /** whether the cell (r, c) is drawn as a checkbox */
  const boxAt = (r: number, c: number) => {
    const cell = store.row(sheet, r)?.find((x) => x[0] === c)
    const look = store.look(sheet, r, c)
    return !!cell && !look?.hide && look?.text === undefined && boxState(lookCss(styles[cell[2]], look) as Record<string, string | number>, cell[3], cell[1], cell[6]) !== undefined
  }
  const clearRange = () => store.lastCommand.command((g) => g.clearRange(), () => void (many ? onEach(areasOf(sel).map((a): SheetOp => ({ op: 'clear', range: meantOf(a), checks: true }))) : sheetOp({ op: 'clear', range: fmtRange(), checks: true })))
  /** `focus`: the grid takes the focus back (the built-in toolbar); a host's control keeps it */
  const fmtAt = (range: Range | Range[], patch: FmtPatch, focus = true) => {
    if (Array.isArray(range) && !fewEnough(range.length)) return Promise.resolve(false)
    let step: XlsxEditResult['step']
    const send = () => run(client.call('xlsx.format', place(), range, patch).then((r) => ((step = stepOf(r)), r)))
    // (a painted block is not a command to repeat: its place in the selection is worked out as it is painted)
    const done = 'block' in patch ? send() : store.lastCommand.command((g) => g.fmt(patch), send)
    // Wrap text shows all of the text: a row without a height of its own follows by itself (`rowfit.ts`), and none is
    // written but where no row is fitted so (see `wrapUnfitted`). A number format shows its numbers: the columns widen
    if (patch.wrap) void done.then((ok) => (ok ? wrapUnfitted(range, step) : undefined))
    if (patch.numFmt !== undefined) void done.then((ok) => (ok ? widen(range, step) : undefined))
    if (focus) focusGrid()
    return done
  }
  /**
   * Gives the painted block's formats to the selection, as a paste of cells goes: repeated where the selection holds it
   * a whole number of times, else once from its first cell (so a click on a cell puts the whole block there).
   */
  const paintOn = (block: FmtBlock) => {
    const list = areasRef.current().map(([at, whole]) => painted(block, at, whole))
    void fmtAt(list.length === 1 ? list[0] : list, { block })
  }
  /** the cells of one selected range the painted block is given to */
  const painted = (block: FmtBlock, at: Range, whole: Selection['whole']): Range => {
    const [tall, wide] = [!!block.cols, !!block.rows]
    const h = block.xfs.length
    const w = block.cols?.length ?? block.xfs[0]?.length ?? 0
    // (where the block has no end, or the selection none: one row or column of it goes down every one of them)
    let [r0, r1] = [at.r0, at.r1]
    if (tall || (!wide && (whole === 'col' || whole === 'all') && h === 1)) [r0, r1] = [0, MAX_ROW]
    else if (whole === 'col' || whole === 'all') [r0, r1] = [0, h - 1]
    else if (!wide && shownWithin(r0, r1) % h) r1 = shownRows(r0, h)[h - 1]
    else if (wide && shownWithin(r0, r1) % block.rows!.length) r1 = shownRows(r0, block.rows!.length)[block.rows!.length - 1]
    let [c0, c1] = [at.c0, at.c1]
    if (wide || (!tall && (whole === 'row' || whole === 'all') && w === 1)) [c0, c1] = [0, MAX_COL]
    else if (whole === 'row' || whole === 'all') [c0, c1] = [0, w - 1]
    else if ((c1 - c0 + 1) % w) c1 = Math.min(MAX_COL, c0 + w - 1)
    return { r0, c0, r1, c1 }
  }
  /** undo or redo, then to the cells it changed, on their sheet: nobody takes back what they do not see (as Excel does) */
  const step = async (kind: 'undo' | 'redo') => {
    const grid = scrollRef.current?.closest('.de-xlsx')
    // what the grid has in flight goes first: what waits for a table's new row (a key played from it is in its order
    // already), then an emptied cell's write
    if (!draining.current && unentered()) {
      await enterWaiting()
      api.current.commit()
    }
    // (what is done before the grid shows where this went waits for it)
    const w = startWalk()
    w.steps++
    const on = s.sel
    let released = false
    /** `at`: where this went, for what was typed with the grid gone */
    const release = (at?: { r: number; c: number }) => {
      if (w.gone) enterAt(w.gone, at ?? w.gone.from)
      if (released) return
      released = true
      // (a turn later: the grid has drawn its selection)
      setTimeout(() => {
        w.steps--
        walkOver(w)
      })
    }
    // (the selection moved on meanwhile, where the room made this wait: it stays where it is by then)
    const shifts = getLocalWaits(client)?.[kind]
    const off = shifts ? whenLost(w, () => release()) : undefined
    const done = stepBack(kind, grid, w, () => released && s.sel !== on)
    // (another step the room holds back is taken when the hub has ordered it, however long that is: nothing typed waits
    // for it, as it moves no cells)
    if (!shifts) void localAnswer(done).then((held) => held && release())
    let at: { r: number; c: number } | undefined
    try {
      at = await done
    } finally {
      off?.()
      release(at)
    }
  }
  const stepBack = async (kind: 'undo' | 'redo', grid: Element | null | undefined, w: Walk, stays: () => boolean) => {
    if (asking.current) await asking.current
    if (!(await run(client.call(`xlsx.${kind}`), kind))) return
    const res = lastEdit.current
    if (!res || meta.sheets[res.sheet]?.hidden) return
    const changed = res.sheet === store.indexOf(sid) ? { r: res.range.r0, c: res.range.c0 } : undefined
    if (w.gone || stays()) return changed
    const { r0, c0, r1, c1 } = res.range
    const t = store.sheet(res.sheet)
    // (several ranges that hold all it changed stay: the command on them is taken back where they are)
    const holds = (g: Range) => !!t.sel?.rest && areasOf(t.sel).map((a) => meantRange(a, selectedCells(a, t.merges))).some((x) => within(x, g.r0, g.c0) && within(x, g.r1, g.c1))
    const kept = [...(res.earlier ?? []), res].every((x) => x.sheet === res.sheet && holds(x.range))
    // (rows, columns or their sizes: the sheet is shown, the selection stays)
    if (!res.sheetwide && !kept) t.goto = { r: r0, c: c0, to: { r: r1, c: c1 } }
    if (res.sheet === store.indexOf(store.shown)) store.emit()
    else {
      // (the keys stay with the grid where it had them: the next Ctrl+Z goes on)
      store.focusGrid = !!grid?.contains(docOf(grid).activeElement)
      // (what is kept goes on in the grid of that sheet)
      if (store.walk) store.walk.moving = true
      onSheet(res.sheet)
    }
    return changed
  }
  const toggle = (k: 'b' | 'i' | 'u' | 'strike') => {
    // (played right behind another of what was kept, or a command of the host: the cell does not show that one yet)
    if (draining.current || pendingFmt.current) return formatNow({ op: 'toggle', mark: ({ b: 'bold', i: 'italic', u: 'underline', strike: 'strike' } as const)[k] }, true)
    const on = cellFmt[k === 'b' ? 'bold' : k === 'i' ? 'italic' : k === 'u' ? 'underline' : 'strike']
    fmt({ [k]: !on })
  }
  /** Undo or Redo, by a button too: behind what is kept for something under way */
  const takeBack = (kind: 'undo' | 'redo') => {
    if (getLocalWaits(client)?.[kind] && unlinked(client, store.say, str.xlsx.offlineStructure)) return
    if (!draining.current && store.walk) return gather({ back: kind })
    pendingFmt.current = null
    store.taking++
    void step(kind).finally(() => store.taking--)
  }
  const undo = () => takeBack('undo')
  const redo = () => takeBack('redo')
  /** F4, and Ctrl+Y: what was undone is brought back, else the last command is done again */
  const again = () => {
    if (store.history.redo > 0 || store.taking) redo()
    else store.lastCommand.repeat(api.current)
  }
  // the controller's undo / redo and formatting: this sheet's grid runs them while it is shown
  const cellFmt = cellFormat(activeCss, meta.baseFont as { fontFamily?: string; fontSize?: string | number })
  // Commands sent faster than the cell shows their effect (a quick second or third toggle) go by the marks the earlier
  // ones left, not by the format last read from the cell: the worker answers each in turn, and the cell's rows are read
  // again after that. Those marks are kept while any command is unanswered and until the cell shows them; another
  // selection, undo and redo drop them (an undo can bring back the very format they were worked out from).
  const selKey = `${sheet}:${rect.r0}:${rect.c0}:${rect.r1}:${rect.c1}:${sel.whole ?? ''}:${rectsKey}`
  const marks = (f: TextFormat) => `${f.bold}${f.italic}${f.underline}${f.strike}`
  const pendingFmt = useRef<{ sel: string; fmt: TextFormat; waiting: number } | null>(null)
  {
    const p = pendingFmt.current
    if (p && (p.sel !== selKey || (p.waiting === 0 && marks(p.fmt) === marks(cellFmt)))) pendingFmt.current = null
  }
  const publishFormat = useViewCommands(viewer.ctl, {
    goto: gotoSheet,
    // (a sheet has no width to fit: `fit` is 100%)
    setZoom: (z) => store.zoomTo(sheet, z === 'fit' ? 1 : z),
    undo: () => {
      if (editable) undo()
    },
    redo: () => {
      if (editable) redo()
    },
    format: (c) => inOrder((grid) => grid.formatNow(c)),
  })
  const formatNow = (c: FormatCommand, focus = false) => {
    const p = pendingFmt.current && pendingFmt.current.sel === selKey ? pendingFmt.current : null
    const now = p ? p.fmt : cellFmt
    const patch = editable && cellPatch(c, now)
    if (!patch) return
    const q = p ?? { sel: selKey, fmt: now, waiting: 0 }
    q.fmt = marksAfter(c, now)
    q.waiting++
    pendingFmt.current = q
    void fmtAt(fmtRanges(), patch, focus).finally(() => {
      q.waiting--
    })
  }
  useEffect(() => {
    publishFormat(editable ? cellFmt : null)
    const h = store.history
    viewer.ctl?.update({ canUndo: editable && h.undo > 0, canRedo: editable && h.redo > 0, zoom: { value: zoom, effective: zoom } })
  })

  /** the selection as clipboard text, when all its rows are at hand (else null: the worker has them) */
  const tsv = (cut: boolean): string | null => {
    // (whole columns or rows of a sheet still being read: what is here is not all of them)
    if (sel.whole && !s.done) return null
    const r1 = Math.min(rect.r1, s.rows - 1)
    const c1 = Math.min(rect.c1, s.cols - 1)
    if (r1 - rect.r0 > 2000 || !store.loaded(sheet, rect.r0, Math.max(rect.r0, r1))) return null
    const lines: string[] = []
    for (let r = rect.r0; r <= Math.max(rect.r0, r1); r++) {
      // (cells cut go all, those of the rows the filter hides too)
      if (!cut && filtered(r)) continue
      const row = store.row(sheet, r)
      const vals: string[] = []
      for (let c = rect.c0; c <= Math.max(rect.c0, c1); c++) vals.push(tsvCell(row?.find((x) => x[0] === c)?.[1] ?? ''))
      lines.push(vals.join('\t'))
    }
    return lines.join('\n')
  }

  /**
   * The formats of copied cells for the HTML of the clipboard. `rows` are those of the sheet its rows are, `c0` its
   * first column, `at` the format (style index) of a place and what it holds: text, or which number or truth value.
   */
  const copiedLook = (rows: number[], c0: number, at: (i: number, j: number) => { style: number; text?: boolean; value?: number | boolean } | undefined) => {
    const spans = new Map<string, CopiedCell | 'covered'>()
    const line = new Map(rows.map((r, i) => [r, i]))
    for (const m of s.merges ?? []) {
      const i = line.get(m.r0)
      // (a merged cell that is not all copied, or has rows the filter hides inside, is copied cell by cell)
      if (i === undefined || m.c0 < c0 || line.get(m.r1) !== i + m.r1 - m.r0) continue
      for (let y = 0; y <= m.r1 - m.r0; y++) for (let x = 0; x <= m.c1 - m.c0; x++) spans.set(`${i + y},${m.c0 - c0 + x}`, x || y ? 'covered' : { span: [m.r1 - m.r0 + 1, m.c1 - m.c0 + 1] })
    }
    // (other programs count their days from 1900)
    const from1900 = (v: number | boolean | undefined, fmt: string | undefined) => (typeof v === 'number' ? serialFrom1900(v, fmt, !!meta.date1904) : v)
    return (i: number, j: number): CopiedCell | 'covered' | undefined => {
      const merged = spans.get(`${i},${j}`)
      if (merged === 'covered') return merged
      const cell = at(i, j)
      return cell ? { ...merged, css: meta.styles[cell.style], numFmt: meta.local?.[cell.style] === 14 ? SHORT_DATE : meta.formats[cell.style], text: cell.text, value: from1900(cell.value, meta.formats[cell.style]) } : merged
    }
  }

  /** the number or truth value of a copied cell */
  const valueIn = (cell: NonNullable<ClipCell>) =>
    cell[0] === T_NUM ? Number(cell[1]) : cell[0] === T_BOOL ? !!Number(cell[1]) : cell[0] === T_DATE && isDateFormat(meta.formats[cell[2]] ?? '') ? (isoToSerial(String(cell[1]), !!meta.date1904) ?? undefined) : undefined

  /** the formats of the cells `tsv` wrote, from the rows at hand */
  const shownLook = (cut: boolean) => {
    const rows: number[] = []
    for (let r = rect.r0; r <= Math.max(rect.r0, Math.min(rect.r1, s.rows - 1)); r++) if (cut || !filtered(r)) rows.push(r)
    return copiedLook(rows, rect.c0, (i, j) => {
      const cell = store.row(sheet, rows[i])?.find((x) => x[0] === rect.c0 + j)
      // (the number itself, with the digits its format leaves out: its text goes along as it is shown)
      const n = cell?.[3] === 1 ? (cell[8] ?? Number(cell[1])) : NaN
      const value = cell?.[3] === 2 && /^(?:TRUE|FALSE)$/.test(cell[1]) ? cell[1] === 'TRUE' : Number.isNaN(n) ? undefined : n
      return cell && { style: cell[2], text: cell[3] === 0, value }
    })
  }

  /**
   * The cells of a copy made while a paste waits: read once that is done, where they are by then. They are followed
   * from the key on as cells cut are (`cutEdited`). Fails where they are not that block any more, or were written over
   * by something other than the pastes waited for: nothing else is read in their place.
   */
  const readBehind = async (behind: Promise<unknown>, range: Range, clip: Clip): Promise<XlsxClip> => {
    let cells = copiedCells({ text: '', sheet: meta.sheets[store.indexOf(sid)]?.path ?? '', range, cells: [] })
    // (of whole columns / rows: what is put in or taken out along them leaves them the same columns / rows)
    const whole = { row: range.r0 === 0 && range.r1 >= MAX_ROWS - 1, col: range.c0 === 0 && range.c1 >= MAX_COL }
    const round = () => client.call('xlsx.vet', Math.max(0, store.indexOf(sid)), []).catch(() => {})
    // (what was sent before the key and is answered after it has written the cells the user saw)
    let armed = false
    void round().then(() => (armed = true))
    const watch = (res: XlsxEditResult) => {
      const change = res.relocated
      if (!cells.at || res.rebased) return
      if (change?.kind === 'shift' && whole[change.axis]) return
      if (store.ofPaste.has(res)) {
        // (a paste waited for writes where it writes; cells it moves as a whole are followed)
        const to = change?.kind === 'move' ? cutAfter(cells.at, change) : null
        if (to) cells = { ...cells, at: to }
      } else if (armed || change || res.sheets) cells = cutEdited(cells, res, meta.sheets)
    }
    store.watching.add(watch)
    try {
      await behind.catch(() => {})
      // (and once all that was sent is told)
      for (let sent = -1; sent !== store.sent; ) {
        sent = store.sent
        await round()
      }
    } finally {
      store.watching.delete(watch)
    }
    const at = cells.at
    const index = at ? meta.sheets.findIndex((x) => x.path === at.sheet) : -1
    if (!at || index < 0) throw new Error(str.xlsx.copyLate)
    return client.call('xlsx.copy', index, { r0: at.r0, c0: at.c0, r1: at.r0 + at.h - 1, c1: at.c0 + at.w - 1 }, clip.cut, store.signs)
  }

  /**
   * Copy / cut: the cells are read in the worker as they are (values, formulas, formats: what Paste writes here),
   * all of them, the rows not shown yet included. The clipboard gets their text and HTML with the id of this copy: at
   * once when the rows are at hand, as the event wants it, else the id alone (a paste meanwhile waits for the cells)
   * and the rest when the worker has read them.
   */
  const copySel = (e: React.ClipboardEvent, cut: boolean) => {
    e.preventDefault()
    // (the clipboard stays as it is)
    if (!oneRange()) return
    const local = store.pasting ? null : tsv(cut)
    if (local === null) return takeCopy(cut, laterCopy(e.clipboardData))
    const id = newCopyId()
    const html = copyHtml(id, local, shownLook(cut), store.signs)
    e.clipboardData.setData('text/plain', local)
    if (html) e.clipboardData.setData('text/html', html)
    takeCopy(cut, undefined, { id, text: local, marked: !!html })
  }

  /** the selected cells are the copy at hand: their text is on the clipboard (`there`), or is read and written `later` */
  const takeCopy = (cut: boolean, later?: LaterCopy, there?: { id: string; text: string; marked: boolean }) => {
    // (whole columns / rows reach the last row / column: what is past the last cell is copied as the empty cells it is)
    const range = { ...fmtRange() }
    const whole = !!sel.whole
    // (made while a paste waits: read after it, the cells as it leaves them)
    const behind = store.pasting
    const id = there?.id ?? later!.id
    const clip: Clip = { id, range, text: there?.text ?? null, marked: there?.marked ?? true, data: null, ready: Promise.resolve(), cut, from: { pending: null, cells: null, later: { list: [], sealed: 0 }, version: 0, sent: 0, whole } }
    store.clip = clip
    store.emit()
    const asked = behind ? readBehind(behind, range, clip) : client.call('xlsx.copy', sheet, range, clip.cut, store.signs)
    clip.ready = asked.then(
      (data) => {
        const g = data.range
        const name = meta.sheets.find((x) => x.path === data.sheet)?.name ?? ''
        clip.data = data
        clip.text ??= data.text
        clip.from.cells = copiedBlock(data, name)
        clip.from.pending = clip.from.escaped ? null : clip.cut ? pendingCut(movedCells(data), data.sheet, name, g.r0, g.c0) : copiedCells(data)
        store.emit()
        const failed = (err: Error) => setToast(err.name === 'NotAllowedError' || !navigator.clipboard ? str.xlsx.clipboardCopyBlocked : err.message)
        // (not over what was copied since)
        // (what a browser leaves of HTML written this way is not counted on: without the id, the text tells the copy)
        if (later && store.clip === clip) void later.write(data.text, copiedLook(data.rows ?? data.cells.map((_, i) => g.r0 + i), g.c0, (i, j) => {
          const cell = data.cells[i]?.[j]
          return cell ? { style: cell[2], text: cell[0] === T_STR, value: valueIn(cell) } : undefined
        }), store.signs).then(() => (clip.marked = false), failed)
        else later?.drop()
        // (cells that cannot be cleared are not cut: what is pasted is a copy)
        if (clip.cut) void client.call('xlsx.vet', store.indexOf(sid), [{ op: 'clear', range: cutFrom({ from: g, cells: data.cells }), hidden: true }]).catch((e) => ((clip.cut = false), sayRefused(e)))
      },
      (err: Error) => {
        later?.drop()
        if (store.clip === clip) store.clip = null
        setToast(err.message)
      },
    )
  }

  /** whether what is done to the cells selected, or chooses others, waits behind something under way */
  const waits = () => !draining.current && !!store.walk && !store.held
  const inOrder = (run: Turn['run'], from?: Turn['from']) => void (waits() ? gather({ run, from }) : run(api.current))
  const keepPress = (e: React.MouseEvent) => {
    const press = (e.target as Element).closest('button')
    if (!press || !waits()) return
    e.preventDefault()
    e.stopPropagation()
    gather({ press })
  }

  /** a copy made while something is under way: of what is selected when its turn comes. The clipboard is its at once */
  const keepCopy = (e: React.ClipboardEvent, cut: boolean) => {
    e.preventDefault()
    if (!cut || editable) gather({ copy: cut, later: laterCopy(e.clipboardData) })
  }

  const onKeyDown = (e: React.KeyboardEvent) => {
    valuesKey.current = cmd(e) && e.shiftKey && keyOf(e) === 'v'
    // (an edit F2 asked for and the worker has not answered yet is let go, whatever else Escape closes)
    if (e.key === 'Escape') opening.current = null
    if (edit) return
    if (e.key === 'Escape') aside.current = null
    if (e.key === 'Escape' && !store.held && !draining.current && endWalk()) return e.preventDefault()
    if (gathering()) return keepKey(e)
    // Shift+F8: one more range, gone to with the keys; again, one more; Escape ends it. So does any other command.
    if (e.key === 'F8' && e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault()
      setAdding(adding.current === 'new' ? null : 'new')
      return
    }
    if (adding.current && e.key === 'Escape') {
      e.preventDefault()
      setAdding(null)
      return
    }
    if (adding.current && !/^(Arrow|Page|Home$|End$|Shift$|Control$|Alt|Meta$)/.test(e.key)) setAdding(null)
    if (e.key !== 'Escape' && wayOut.takes(e)) {
      if (scrollRef.current && leaveSurface(scrollRef.current, e.shiftKey)) e.preventDefault()
      return
    }
    // letters are commands with the platform's command key; Ctrl with a key that is no letter (arrows, Home, Space, `;`)
    // is Excel's on every platform
    const mod = cmd(e)
    const ctrl = e.metaKey || e.ctrlKey
    const k = keyOf(e)
    if (list) {
      // the list of the cell is open: the arrows walk it, Enter takes the value, Escape closes it
      const n = list.data?.values.length ?? 0
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault()
        if (n) setListAt({ ...list, idx: e.key === 'ArrowDown' ? Math.min(n - 1, list.idx + 1) : Math.max(0, list.idx - 1) })
        return
      }
      if (e.key === 'Enter' || e.key === 'Escape') {
        e.preventDefault()
        if (e.key === 'Enter' && list.idx >= 0) pickList(list.idx)
        else closeList()
        return
      }
      // (any other key is the grid's; a modifier pressed alone is the start of one, as Alt of Alt+Down)
      if (e.key !== 'Shift' && e.key !== 'Alt' && e.key !== 'Control' && e.key !== 'Meta') setListAt(null)
    }
    // Space turns the checkboxes of the selection where the active cell is one
    const turns = editable && e.key === ' ' && !ctrl && !e.altKey && !e.shiftKey && !e.metaKey && !e.nativeEvent.isComposing && boxAt(act.r, act.c)
    if (editable && isAside()) {
      const empties = e.key === 'Delete' || (e.key === 'Backspace' && !ctrl) || (whole && ctrl && e.key === '-')
      const writes = turns || e.key === 'F2' || repeatKey(e) || (mod && !e.altKey && (k === 'd' || k === 'r' || (k === 'y' && !store.history.redo))) || (ctrl && !e.altKey && e.code === 'Semicolon') || (e.altKey && e.code === 'Equal')
      if (empties || writes) {
        e.preventDefault()
        refuseAside()
        return
      }
    }
    // Alt+Down on a cell that takes a value of a list opens the list (as in Excel)
    if (editable && e.altKey && !ctrl && e.key === 'ArrowDown' && detail?.validation?.type === 'list') {
      e.preventDefault()
      openList()
      return
    }
    if (mod && k === 's') {
      e.preventDefault()
      void viewer.save()
      return
    }
    if (mod && k === 'a' && !e.altKey && !e.shiftKey) {
      e.preventDefault()
      void selectAll()
      return
    }
    // (a formula being typed has its own F4: see `editKeys`)
    if (editable && repeatKey(e)) {
      e.preventDefault()
      again()
      return
    }
    if (editable && mod && !e.altKey) {
      if (k === 'z') {
        e.preventDefault()
        if (e.shiftKey) redo()
        else undo()
        return
      }
      if (k === 'y') {
        e.preventDefault()
        again()
        return
      }
      if (k === 'b' || k === 'i' || k === 'u') {
        e.preventDefault()
        toggle(k)
        return
      }
      if (k === 'd' || k === 'r') {
        e.preventDefault()
        // (with Shift they fill nothing: what a cell holds is not lost to a slip of the finger, nor the page read again by the browser)
        if (!e.shiftKey) fillFrom(k === 'd' ? 'down' : 'right')
        return
      }
      if (k === 'k' && !e.shiftKey) {
        e.preventDefault()
        void askLink()
        return
      }
      if (k === '\\') {
        e.preventDefault()
        fmt({ clear: true })
        return
      }
      if (k === 'x' && e.shiftKey) {
        e.preventDefault()
        toggle('strike')
        return
      }
    }
    // (⌘H hides the application on a Mac: Replace stays on Ctrl+H, as in Excel there)
    if ((mod && k === 'f') || ((mod || (isApple() && e.ctrlKey)) && k === 'h')) {
      e.preventDefault()
      setFind((f) => ({ ...f, open: true, replace: k === 'h' || f.replace, tick: f.tick + 1 }))
      return
    }
    // Shift+Space selects the row(s), Ctrl+Space the column(s) of the selection
    if (e.code === 'Space' && (e.shiftKey || ctrl) && !e.altKey) {
      e.preventDefault()
      if (ctrl) setSel(inPlace(sel, columns(rect.c0, rect.c1)))
      else setSel(inPlace(sel, rowsPicked(rect.r0, rect.r1)))
      return
    }
    if (e.key === 'Escape' && painter) {
      setPainter(null)
      return
    }
    if (e.key === 'Escape') {
      // (a paste that waits is given up, and the cut with it, also one still being read)
      const gaveUp = store.giveUpPastes()
      const clip = store.clip
      if (clip && (clip.from.pending || (clip.cut && (gaveUp || !clip.data)))) {
        // (what was cut is on the clipboard still: pasted from now on, it is a copy)
        clip.cut = false
        clip.from.pending = null
        clip.from.escaped = true
        store.emit()
        return
      }
      if (gaveUp) return
    }
    if (editable && mod && e.shiftKey && !e.altKey && k === 'l') {
      e.preventDefault()
      void toggleFilter()
      return
    }
    // Alt+Down on a header cell of the sheet's filter opens the list of its column (as in Excel)
    if (editable && e.altKey && !ctrl && e.key === 'ArrowDown' && s.filter && act.r === s.filter.range.r0 && act.c >= s.filter.range.c0 && act.c <= s.filter.range.c1) {
      e.preventDefault()
      openFilter(act.c)
      return
    }
    if (e.key === 'Escape') {
      // Escape with no other use: Tab and Shift+Tab then leave the grid. (One that closed something does not arm it.)
      wayOut.arm(!linkCard && !promptCard && resting.shown === null)
      // (the note and the message under it go one at a time, the note first)
      if (!stacked && (linkCard || promptCard)) setLinkOff(true)
      resting.hide()
    }
    byKey.current = true
    const command = sheetCommand(e, whole)
    if (command && 'do' in command && command.do !== 'addSheet') {
      e.preventDefault()
      if (command.do === 'showActive') scrollIntoView(act.r, act.c)
      else if (command.do === 'showFormulas') store.toggleFormulas(sheet)
      else if (command.do === 'formatCells') void openFormatCells()
      else {
        tabStart.current = null
        moveBy(0, pageCols(command.do === 'screenRight' ? way : (-way as 1 | -1)), false)
      }
      return
    }
    if (command && editable) {
      e.preventDefault()
      if ('numFmt' in command) fmt({ numFmt: command.numFmt })
      else if ('rows' in command) rowsOp(command.rows)
      else onAddSheet()
      return
    }
    // Ctrl+PageDown / PageUp: the next / previous sheet, as in Excel; with Alt too, as in Excel for the web, since a
    // browser may keep Ctrl+PageDown for its own tabs
    if (e.ctrlKey && !e.metaKey && !e.shiftKey && (e.key === 'PageDown' || e.key === 'PageUp')) {
      e.preventDefault()
      turnTab(e.key === 'PageDown' ? 1 : -1)
      return
    }
    // (an arrow goes where it points: from the right, the next column is to the left)
    const moves: Record<string, [number, number]> = {
      ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -way], ArrowRight: [0, way],
      PageDown: [pageRows(1, e.shiftKey), 0], PageUp: [pageRows(-1, e.shiftKey), 0],
    }
    if (moves[e.key]) {
      e.preventDefault()
      tabStart.current = null
      const [dr, dc] = moves[e.key]
      if (ctrl && !e.key.startsWith('Page')) void jump(dr, dc, e.shiftKey)
      else moveBy(dr, dc, e.shiftKey)
      return
    }
    if (e.key === 'Home' || e.key === 'End') {
      e.preventDefault()
      tabStart.current = null
      void homeEnd(e.key === 'End', ctrl, e.shiftKey)
      return
    }
    // (read-only, Tab on one cell leaves the grid, the arrows move in it; in a selected block it goes round, as when editing)
    if (e.key === 'Enter' || (e.key === 'Tab' && (editable || !oneCell || many))) {
      e.preventDefault()
      const t = e.key === 'Tab' && !e.shiftKey ? tabInTable(sel.ar, sel.ac) : undefined
      if (t) lastRun.current = addRowFor(awaitRow(t))
      else goOn({ down: e.key === 'Enter', back: e.shiftKey })
      return
    }
    // Alt+Shift+O: into the outline's margin (Tab and the arrows walk the cells)
    if (e.altKey && e.shiftKey && !ctrl && e.code === 'KeyO') {
      const stop = scrollRef.current?.querySelector<HTMLElement>('.de-ol-btn[tabindex="0"]')
      if (stop) {
        e.preventDefault()
        stop.focus({ preventScroll: true })
      }
      return
    }
    if (!editable) return
    if (e.altKey && e.code === 'Equal') {
      // AutoSum
      e.preventDefault()
      void autoFn('SUM')
      return
    }
    if (ctrl && !e.altKey && e.code === 'Semicolon') {
      e.preventDefault()
      // (once, however long it is held)
      if (!e.repeat) stamp(e.shiftKey)
      return
    }
    if (turns) {
      e.preventDefault()
      if (!e.repeat) void turnSelected()
    } else if (e.key === 'F2') {
      e.preventDefault()
      void startEdit()
    } else if (e.key === 'Delete') {
      e.preventDefault()
      clearRange()
    } else if (e.key === 'Backspace' && !ctrl && !e.altKey && !e.shiftKey && !e.nativeEvent.isComposing) {
      // the active cell alone is emptied, and open to type in: what it held is gone once that is entered
      e.preventDefault()
      // (asked now, before anything typed after it is written; not known: it is written)
      const held = client.call('xlsx.cell', place(), act.r, act.c).then((d) => !!d?.hidden || shown(d, act.r, act.c) !== '', () => true)
      void startEdit('', false, held)
    }
    // (a key that types is not handled here: its text lands in the hidden field of the grid, which starts the edit, so that
    // what an IME or a virtual keyboard composes there is not cut in two)
  }

  /**
   * The date (time) of now at the caret of the cell being typed in; none is: the active cell is opened with it, in place
   * of what it holds. So the date, a space and the time go into one cell, as in Excel.
   */
  const stamp = (time: boolean) => {
    const d = new Date()
    // (a workbook that counts its days from 1904 is 1462 days behind one that counts from 1900: today, not a day four years on)
    const serial = time ? (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400 : Math.floor(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000) + 25569 - (meta.date1904 ? 1462 : 0)
    // (in a locale the short date of whoever reads the file, the built-in format 14)
    const fmt = time ? 'hh:mm' : locale ? 'm/d/yyyy' : 'yyyy-mm-dd'
    const text = formatValue(serial, (!time && store.signs?.date) || fmt, !!meta.date1904).text
    // (F2 whose value is not there yet: after that value, as what is typed meanwhile)
    const opened = !edit && pendingEdit()
    if (opened) return void (opened.typed += text)
    if (!edit) void startEdit('')
    setEdit((p) => {
      if (!p) return p
      const [before, after] = [p.value.slice(0, p.caret), p.value.slice(p.caretEnd)]
      const value = before + text + after
      const both = time && !after && p.stamp && !p.stamp.time && before === `${p.stamp.text} ` ? readDateTime(value, { date1904: !!meta.date1904, locale, year: d.getFullYear() }) : undefined
      const alone = before || after ? undefined : { text, value: serial, fmt, time }
      const caret = p.caret + text.length
      return { ...p, value, caret, caretEnd: caret, sync: p.sync + 1, point: undefined, stamp: both ? { text: value, value: both.serial, fmt: both.fmt, time } : alone }
    })
  }
  /** what a cell is given: the number itself where a key put it in and nothing else was typed */
  const typedInput = (e: EditState, input: string): Omit<CellInput, 'r' | 'c'> => (e.stamp?.text === input ? { input, value: e.stamp.value, fmt: e.stamp.fmt } : { input, link: true })

  /** the cells the handle would fill if let go over `to`: down or right of the selection, whichever it is further along */
  const fillExtent = (to: { r: number; c: number }, from?: Range): Range | null => {
    const src = from ?? fillRef.current?.src.cells?.[0] ?? rect
    const dr = to.r - src.r1
    const dc = to.c - src.c1
    if (dr > 0 && dr >= dc) return { r0: src.r0, c0: src.c0, r1: to.r, c1: src.c1 }
    if (dc > 0) return { r0: src.r0, c0: src.c0, r1: src.r1, c1: to.c }
    return null
  }

  /**
   * Fill handle: the cells copied down or to the right as far as the handle was dragged. One row (column) is the
   * `fill` operation; several are repeated, as a block of copied cells is.
   */
  const doFill = async (src: Range, to: { r: number; c: number }, mode: 'auto' | 'copy' | 'series', showTag = true) => {
    const ext = fillExtent(to, src)
    if (!ext) return
    const down = ext.r1 > src.r1
    const dir = down ? 'down' : 'right'
    const h = src.r1 - src.r0 + 1
    const w = src.c1 - src.c0 + 1
    const before = store.history.undo
    lastEdit.current = null
    // (a collaborator may move them before the fill is answered)
    const tag = { held: holdCells([ext]), src, ext }
    let ok: boolean
    // (the drag decides per column what Excel would: the worker does, from the cells, so every replica agrees)
    // (the names of days and months of the reader's language go with it: the others' copies may not know them)
    if (mode !== 'copy') ok = await sheetOp({ op: 'fill', range: ext, dir, mode, src, names: seriesNames(locale ?? navigator.language) })
    else if (down ? h === 1 : w === 1) ok = await sheetOp({ op: 'fill', range: ext, dir })
    else {
      const clip = await client.call('xlsx.copy', place(), src, false, store.signs, true)
      // (the rows the filter hides are not there: the block is of the source rows shown, repeated over the rows shown)
      const sh = clip.size?.[0] ?? clip.cells.length
      const rows = down ? shownWithin(src.r1 + 1, ext.r1) : sh
      const cols = down ? w : ext.c1 - src.c1
      const cells: ClipCell[][] = []
      const origins: number[] = []
      for (let i = 0; i < rows && sh; i++) {
        const line: ClipCell[] = []
        for (let j = 0; j < cols; j++) {
          const cell = clip.cells[i % sh]?.[down ? j : j % w] ?? null
          // (a formula is moved down by the paste, from the row it was copied from)
          line.push(shiftedClip(cell, 0, down ? 0 : Math.floor(j / w) * w))
        }
        cells.push(line)
        origins.push(clip.rows?.[i % sh] ?? src.r0 + (i % sh))
      }
      const range = down ? { r0: src.r1 + 1, c0: src.c0, r1: ext.r1, c1: src.c1 } : { r0: src.r0, c0: src.c1 + 1, r1: src.r1, c1: ext.c1 }
      ok = await sheetOp({ op: 'paste', range, cells, from: { sheet: clip.sheet, r0: src.r0, c0: src.c0, rows: origins } })
    }
    const res = lastEdit.current as XlsxEditResult | null
    const now = filledNow(tag)
    // (a fill that was refused, a protected sheet's say, filled nothing: no tag offers to make it again)
    if (!ok || !res || !now) {
      letGo(tag.held)
      setFillTag(null)
      return
    }
    // the mode an automatic fill amounted to is the worker's to say (it read the cells); an edit that changed nothing records no step
    const used = mode === 'auto' ? (res.filled ?? 'copy') : mode
    const after = store.history.undo
    const step = after > before || after >= 200 ? res.step : undefined
    setSelState({ ar: now.src.r0, ac: now.src.c0, fr: now.ext.r1, fc: now.ext.c1 })
    if (showTag) return setFillTag({ ...tag, mode: used, step })
    letGo(tag.held)
    setFillTag((t) => (t ? { ...t, mode: used, step } : t))
  }

  /** the tag's menu: the finished fill is taken back (one step) and made again with the mode picked, so Undo takes it all back at once */
  const refill = async (mode: 'copy' | 'series') => {
    const tag = fillTag
    setFillMenu(null)
    // (one pick at a time: a second one while the first is taking the fill back would take back a step that is not the fill's)
    if (!tag || refilling.current || !filledNow(tag)) return
    refilling.current = true
    try {
      if (tag.step !== undefined) {
        const undone = (await run(client.call('xlsx.undo', tag.step), 'undo', 'carries', true)) && lastEdit.current
        // (nothing was taken back: the fill's step is no longer the last one, a host's edit say, or is gone)
        if (!undone) {
          setFillTag(null)
          return
        }
      }
      // (where they are by now: a collaborator may have moved them, or written in them, while it was taken back)
      const at = filledNow(tag)
      if (at) await doFill(at.src, { r: at.ext.r1, c: at.ext.c1 }, mode, false)
    } finally {
      refilling.current = false
    }
  }

  /** double click on the handle: fill down to the end of the data beside the selection (as Excel does) */
  const autoFill = async () => {
    if (!oneRange() || unended()) return
    const to = await client.call('xlsx.fillTarget', place(), rect)
    if (to !== null) await doFill(rect, { r: to, c: rect.c1 }, 'auto')
  }

  /** double click on the edge of a column / row: it is as wide / high as what it holds (all the selected ones, when they are) */
  const fitGrip = async (grip: HTMLElement) => {
    const col = grip.dataset.gripCol
    const i = Number(col ?? grip.dataset.gripRow)
    if (col !== undefined) await fitCols(sizedWith('col', i))
    // (the whole sheet selected reaches every row, those still being read too)
    else await autoFitRows(sizedWith('row', i).map(([a, b]): [number, number] => [a, !many && sel.whole === 'all' ? Math.max(b, MAX_ROW) : b]))
  }
  /** the columns (rows) sized with `i` when its edge is dragged: all that are selected whole, where it is one of them */
  const sizedWith = (axis: 'col' | 'row', i: number): [number, number][] => {
    if (!linesFor(axis)) return [[i, i]]
    const full = rects.filter((g) => (axis === 'col' ? g.r0 === 0 && g.r1 >= s.rows - 1 : g.c0 === 0 && g.c1 >= s.cols - 1))
    const runs = linesOf(full, axis)
    return runs.some(([a, b]) => i >= a && i <= b) ? runs : [[i, i]]
  }

  const onMouseDown = (e: React.MouseEvent) => {
    end()
    if (e.button !== 0) return
    if (gathering()) {
      e.preventDefault()
      // (a drag of the fill handle or of a size cannot wait its turn: not begun)
      if ((e.target as HTMLElement).closest('[data-fill],[data-grip-col],[data-grip-row]')) return
      const el = e.currentTarget as HTMLElement
      const at = cellAt(e.clientX, e.clientY, el)
      const hides = editable && at.r >= 0 && at.c >= 0 ? coveredBy(e.clientX, e.clientY, el) : undefined
      gather({ pick: { ...at, shift: e.shiftKey, add: addsRange(e, isApple()), over: hides && like(hides) } })
      focusGrid()
      if (hides) return
      // (dragged: the range reaches to where the button is let go, taken in its turn or, nothing waiting by then, now)
      winOf(el).addEventListener('mouseup', (up) => {
        const to = cellAt(up.clientX, up.clientY, el)
        if (to.r === at.r && to.c === at.c) return
        const g: Gathered = { pick: { ...to, shift: true, add: false } }
        if (gathering()) gather(g)
        else flushSync(() => api.current.play(g))
      }, { once: true, capture: true })
      return
    }
    if (listAt) setListAt(null)
    setFillTag(null)
    setFillMenu(null)
    setAdding(null)
    // Ctrl (⌘ on a Mac) adds a range to the selection, or takes a selected cell out of it
    const add = addsRange(e, isApple())
    if ((e.target as HTMLElement).closest('[data-fill]') && !edit) {
      e.preventDefault()
      // (what is filled on from is taken now: not from a column or row whose end is still to come)
      if (unended()) return
      endFill()
      fillRef.current = { src: holdCells([{ ...rect }], undefined, true) }
      followOut()
      afterDrag.current = () => {
        const src = fillRef.current?.src.cells?.[0]
        const to = fillEnd()
        endFill()
        if (src && to) void doFill(src, to, 'auto')
      }
      return
    }
    tabStart.current = null
    const grip = (e.target as HTMLElement).closest('[data-grip-col],[data-grip-row]') as HTMLElement | null
    if (grip) {
      e.preventDefault()
      const col = grip.dataset.gripCol
      const i = Number(col ?? grip.dataset.gripRow)
      setResizing(col !== undefined ? { axis: 'col', i, start: e.clientX, size: colAxis.size(i) } : { axis: 'row', i, start: e.clientY, size: rowAxis.size(i) })
      return
    }
    const el = e.currentTarget as HTMLElement
    const { r, c } = cellAt(e.clientX, e.clientY, el)
    byKey.current = false
    resting.hide()
    if (edit && pointOk) {
      // formula: clicking / dragging cells inserts references, the input keeps focus
      e.preventDefault()
      if (r < 0 && c < 0) return
      const axis = r < 0 ? 'col' : c < 0 ? 'row' : 'cell'
      let [ar, ac] = [Math.max(r, 0), Math.max(c, 0)]
      const m = axis === 'cell' ? mergeAt(r, c) : undefined
      if (m) [ar, ac] = [m.r0, m.c0]
      const p = e.shiftKey && pointActive && edit.point!.sheet === sid ? edit.point! : null
      if (p) [ar, ac] = [p.ar, p.ac]
      // Ctrl+click after a reference pointed at: a comma and the next one
      if (add && pointActive) setEdit((q) => (q ? { ...q, value: q.value.slice(0, q.caret) + ',' + q.value.slice(q.caretEnd), caret: q.caret + 1, caretEnd: q.caret + 1, sync: q.sync + 1, point: undefined } : q))
      pointDrag.current = { ar, ac, axis }
      pointRange(ar, ac, r, c, axis)
      followOut()
      return
    }
    if (edit) commit()
    e.preventDefault()
    const over = editable && r >= 0 && c >= 0 ? coveredBy(e.clientX, e.clientY, el) : undefined
    if (over) {
      focusGrid()
      aside.current = { like: like(over), count: alike(like(over)) }
      return
    }
    if (painter) {
      afterDrag.current = () => {
        setPainter(null)
        void painter.then((block) => paintOn(block), () => {})
      }
    }
    focusGrid()
    if (r < 0 && c < 0) {
      setSel({ ar: 0, ac: 0, fr: Math.max(0, s.rows - 1), fc: Math.max(0, s.cols - 1), whole: 'all' })
      return
    }
    // (on a Mac, Control+click opens the menu: of several ranges it is in, they stay)
    if (many && isApple() && e.ctrlKey && picks(r, c)) return
    // (with Shift, the whole columns / rows from the one the selection began at)
    const from = sel.from ?? { r: sel.ar, c: sel.ac }
    const axis = r < 0 ? 'col' : c < 0 ? 'row' : 'cell'
    const picked = axis === 'cell' ? picks(r, c) : areasOf(sel).some((a, i) => a.whole === axis && (axis === 'col' ? c >= rects[i].c0 && c <= rects[i].c1 : r >= rects[i].r0 && r <= rects[i].r1))
    if (add && picked) {
      taking.current = { was: sel, r, c, axis }
      takeTo(r, c)
    } else if (axis !== 'cell') {
      const to = axis === 'col' ? columns(e.shiftKey ? from.c : c, c) : rowsPicked(e.shiftKey ? from.r : r, r)
      setSel(add ? addArea(sel, to) : e.shiftKey ? inPlace(sel, to) : to)
    } else if (e.shiftKey) extendTo(r, c)
    else {
      const cell = { ar: r, ac: c, fr: r, fc: c }
      setSel(add ? addArea(sel, cell) : cell)
      setLinkOff(false)
      // a cell with a comment shows its thread
      const id = cmAt(r, c)
      if (id) cm?.select(id, false)
      else if (cmState.active) cm?.select(null)
    }
    dragging.current = r < 0 ? 'col' : c < 0 ? 'row' : 'cell'
    followOut()
  }

  /** a press that waited its turn: what was being typed is entered, and the cell is selected */
  const pressedCell = ({ r, c, shift, add, over }: Pick) => {
    if (edit) commit()
    tabStart.current = null
    byKey.current = false
    if (over) return void (aside.current = { like: over, count: alike(over) })
    if (r < 0 && c < 0) return selectSheet()
    if (r < 0 || c < 0) {
      const from = sel.from ?? { r: sel.ar, c: sel.ac }
      const to = r < 0 ? columns(shift ? from.c : c, c) : rowsPicked(shift ? from.r : r, r)
      return setSel(add ? addArea(sel, to) : shift ? inPlace(sel, to) : to)
    }
    if (shift) return extendTo(r, c)
    const cell = { ar: r, ac: c, fr: r, fc: c }
    setSel(add ? addArea(sel, cell) : cell)
  }

  /** the columns `a` to `b` whole, as their headings pick them; `rowsPicked`: the rows */
  const columns = (a: number, b: number): Selection => ({ ar: 0, ac: a, fr: Math.max(0, s.rows - 1), fc: b, whole: 'col' })
  const rowsPicked = (a: number, b: number): Selection => ({ ar: a, ac: 0, fr: b, fc: Math.max(0, s.cols - 1), whole: 'row' })

  /** takes out of the selection the cells from where the `Ctrl`+drag began to (r, c); nothing left: it stays as it was */
  const takeTo = (r: number, c: number) => {
    const t = taking.current!
    const [r0, r1, c0, c1] = [Math.min(t.r, Math.max(0, r)), Math.max(t.r, r), Math.min(t.c, Math.max(0, c)), Math.max(t.c, c)]
    const hole = t.axis === 'col' ? { r0: 0, r1: MAX_ROW, c0, c1 } : t.axis === 'row' ? { r0, r1, c0: 0, c1: MAX_COL } : withMerges({ r0, r1, c0, c1 }, s.merges)
    const list = takeOut(areasOf(t.was), meantOf, hole, s.rows, s.cols, s.merges)
    if (!list?.length) return setSelState(t.was)
    // (the active cell stays where it is selected still)
    const { ar, ac } = t.was
    let at = list.findIndex((a) => within(meantOf(a), ar, ac))
    if (at >= 0) {
      const g = selectedCells(list[at], s.merges)
      list[at] = { ar, ac, from: { r: g.r0, c: g.c0 }, fr: g.r1, fc: g.c1, whole: list[at].whole }
    } else at = list.length - 1
    setSel(ofAreas(list, at))
  }

  /** pointed block from the drag anchor to (r, c); header drags select whole columns / rows */
  const pointRange = (ar: number, ac: number, r: number, c: number, axis: 'cell' | 'col' | 'row') => {
    if (axis === 'col') pointAt(0, ac, MAX_ROW, Math.max(0, c))
    else if (axis === 'row') pointAt(ar, 0, Math.max(0, r), MAX_COL)
    else {
      const m0 = mergeAt(r, c)
      // inside the anchor's merge: just the anchor cell
      const m = m0 && !(ar >= m0.r0 && ar <= m0.r1 && ac >= m0.c0 && ac <= m0.c1) ? m0 : undefined
      // dragging over a merge takes all of it
      const fr = m ? (m.r0 < ar ? m.r0 : m.r1) : Math.max(0, r)
      const fc = m ? (m.c0 < ac ? m.c0 : m.c1) : Math.max(0, c)
      pointAt(ar, ac, fr, fc)
    }
  }

  useEffect(() => {
    const up = () => {
      dragging.current = null
      pointDrag.current = null
      taking.current = null
      stopOut.current?.()
      const fn = afterDrag.current
      afterDrag.current = null
      if (fn) setTimeout(fn, 0)
    }
    const win = winOf(scrollRef.current)
    win.addEventListener('mouseup', up)
    return () => {
      win.removeEventListener('mouseup', up)
      stopOut.current?.()
    }
  }, [])

  // (with the page: the button may be let go before an effect that waits for the paint has seen what a collaborator changed)
  useLayoutEffect(() => {
    if (!resizing) return
    const axis = resizing.axis === 'col' ? colAxis : rowAxis
    // The sizes were read anew, a collaborator put in a column say: it stays as wide as it was dragged, unless it was
    // hidden. (Once for each: a column of a text file that is as wide as was guessed is widened again, see `fits`.)
    if (resizing.px !== undefined && resizing.on !== axis) {
      if (resizing.size && !axis.own(resizing.i)) return setResizing(null)
      resizing.on = axis
      axis.set(resizing.i, resizing.px)
      setDetailTick((t) => t + 1)
    }
    const move = (e: MouseEvent) => {
      const d = (resizing.axis === 'col' ? way * (e.clientX - resizing.start) : e.clientY - resizing.start) / zoom
      if (!d && resizing.px === undefined) return
      resizing.px = Math.max(resizing.axis === 'col' ? 8 : 6, Math.round((resizing.size + d) / axis.scale))
      resizing.on = axis
      axis.set(resizing.i, resizing.px)
      setDetailTick((t) => t + 1)
    }
    const up = () => {
      const { px } = resizing
      setResizing(null)
      // a click on an edge is not a resize: nothing is written, as in Excel
      if (px === undefined) return
      // resize every selected full column / row together
      const runs = sizedWith(resizing.axis, resizing.i)
      // the dragged row has a height of its own from now on: it is not fitted while the edit is on its way
      if (resizing.axis === 'row') {
        s.rowBase.set(resizing.i, px)
        s.blocks.get(Math.floor(resizing.i / BLOCK))?.fixed.add(resizing.i)
      }
      const along = resizing.axis
      const ops = runs.map(([a, b]): SheetOp => (along === 'col' ? { op: 'colWidth', c0: a, c1: b, px } : { op: 'rowHeight', r0: a, r1: b, px }))
      store.lastCommand.command((g) => g.sizePicked(along, px), () => void (ops.length > 1 ? onEach(ops) : sheetOp(ops[0])))
    }
    const win = winOf(scrollRef.current)
    win.addEventListener('mousemove', move)
    win.addEventListener('mouseup', up, { once: true })
    return () => {
      win.removeEventListener('mousemove', move)
      win.removeEventListener('mouseup', up)
    }
  })

  const sheetOp = (op: SheetOp) => {
    const send = () => run(client.call('xlsx.sheetOp', place(), op), 'edit', CELLS_KEPT.has(op.op) ? 'carries' : 'forgets', VIEW_OPS.has(op.op) || ('joins' in op && !!op.joins))
    return SHIFTS.has(op.op) ? inTurn(send) : send()
  }
  /** what is typed behind rows or columns sent to a room waits for them; when the connection is lost first, it is said and not entered */
  const whenLost = (w: Walk, release: () => void) =>
    client.link?.watch((live) => {
      if (live || store.walk !== w) return
      const typed = w.queue.some((g) => !moves(g))
      w.queue.splice(0)
      setSinkText('')
      if (typed) store.say(str.xlsx.lostBehind)
      release()
    })
  /** `send` moves rows or columns: in a room, what is typed until the hub has ordered it goes in behind it */
  const inTurn = async <T,>(send: () => Promise<T>): Promise<T | false> => {
    if (!client.link) return send()
    if (unlinked(client, store.say, str.xlsx.offlineStructure)) return false
    const w = startWalk()
    w.steps++
    let released = false
    const release = () => {
      if (released) return
      released = true
      off?.()
      // (a turn later: the grid has drawn its selection)
      setTimeout(() => {
        w.steps--
        walkOver(w)
      })
    }
    const off = whenLost(w, release)
    try {
      return await send()
    } finally {
      release()
    }
  }
  /** the selected columns or rows as wide or high as a command gave them */
  const sizePicked = (axis: 'col' | 'row', px: number) => {
    const lines = linesFor(axis)
    if (!lines) return
    const ops = lines.map(([a, b]): SheetOp => (axis === 'col' ? { op: 'colWidth', c0: a, c1: b, px } : { op: 'rowHeight', r0: a, r1: b, px }))
    store.lastCommand.command((g) => g.sizePicked(axis, px), () => void (ops.length > 1 ? onEach(ops) : sheetOp(ops[0])))
  }
  /**
   * The table whose new row `Tab` asks for at (r, c): its last data cell. Not with several cells selected: there `Tab`
   * walks among them.
   */
  const tabInTable = (r: number, c: number) => (editable && oneCell && !many ? s.tableEnds.find((x) => x.r === r && x.c === c) : undefined)
  /**
   * Fill down / right: the first row (column) of the selection into the others. One row alone takes the row shown
   * above it, one column the column to its left. undefined: there is none.
   */
  const fillOp = (dir: 'down' | 'right'): SheetOp | undefined => {
    const down = dir === 'down'
    if (!oneCell && (down ? rect.r1 > rect.r0 : rect.c1 > rect.c0)) return { op: 'fill', range: rect, dir }
    let from = (down ? rect.r0 : rect.c0) - 1
    while (down && from >= 0 && filtered(from)) from--
    if (from < 0) return undefined
    // A merged cell as wide as the selection holds what it shows in its first row. One that goes out of the selection, or
    // begins further up, has empty cells there that nobody sees: nothing is filled from them.
    const over = s.merges.filter((m) => (down ? m.r0 <= from && from <= m.r1 && m.c0 <= rect.c1 && m.c1 >= rect.c0 : m.c0 <= from && from <= m.c1 && m.r0 <= rect.r1 && m.r1 >= rect.r0))
    if (over.length === 1 && (down ? over[0].c0 === rect.c0 && over[0].c1 === rect.c1 : over[0].r0 === rect.r0 && over[0].r1 === rect.r1)) from = down ? over[0].r0 : over[0].c0
    else if (over.some((m) => (down ? m.c0 < rect.c0 || m.c1 > rect.c1 || m.r0 < from : m.r0 < rect.r0 || m.r1 > rect.r1 || m.c0 < from))) return undefined
    if (!down) return { op: 'fill', range: { ...rect, c0: from }, dir, src: { ...rect, c0: from, c1: from } }
    return { op: 'fill', range: { ...rect, r0: from }, dir, src: { ...rect, r0: from, r1: from }, ...(from < rect.r0 - 1 ? { skip: [[from + 1, rect.r0 - 1]] } : {}) }
  }
  const fillFrom = (dir: 'down' | 'right') =>
    store.lastCommand.command((g) => g.fillFrom(dir), () => {
      if (!oneRange() || unended()) return
      const op = fillOp(dir)
      if (op) void sheetOp(op)
    })
  /** opens the list of the selected cell: its values are read from the worker (the cells that hold them may be on another sheet) */
  const openList = () => {
    const { r, c } = act
    setListAt({ r, c, idx: -1 })
    setLinkOff(true)
    client.call('xlsx.listValues', place(), r, c, store.signs).then(
      // (the keys start on the value the cell holds)
      (data) => setListAt((p) => (p && p.r === r && p.c === c && !p.data ? { ...p, data, idx: data.values.indexOf(String(store.row(place(), r)?.find((x) => x[0] === c)?.[1] ?? '')) } : p)),
      (e: Error) => {
        setListAt(null)
        setToast(e.message)
      },
    )
  }
  const closeList = () => {
    setListAt(null)
    focusGrid()
  }
  /** a value of the list goes into the cell as one typed there would (the list refuses none of its own) */
  const pickList = (i: number) => {
    const l = listAt
    if (!l?.data || i < 0 || i >= l.data.inputs.length) return
    closeList()
    lastRun.current = runWide(client.call('xlsx.set', place(), [{ r: l.r, c: l.c, input: l.data.inputs[i] }], { year: 0, grow: true }), { r0: l.r, c0: l.c, r1: l.r, c1: l.c })
  }
  // (whole columns are given the list down to the last row; what it starts from is the rule of their first cell)
  const openRules = () => opens(async () => {
    const { r0, c0 } = fmtRange()
    const held = holdCells(chosen(), () => {
      setRuleFor(null)
      setToast(str.xlsx.cellsGone)
    })
    const first = await client.call('xlsx.cell', place(), r0, c0).catch(() => undefined)
    if (!held.cells) return
    if (!editableNow.current) return letGo(held)
    flushSync(() => setRuleFor({ held, had: first?.validation }))
  })
  /** the selected cells, each range */
  const chosen = () => (many ? areasOf(sel).map(meantOf) : [fmtRange()])
  /** the cells of `held` where they are now, for a command; undefined: there is nothing left to give one to */
  const stillThere = (held: CellsHeld): Range[] | undefined => {
    // (cells somebody merged into another are gone, too)
    const ranges = held.cells?.filter((g) => !s.merges.some((m) => g.r0 >= m.r0 && g.r1 <= m.r1 && g.c0 >= m.c0 && g.c1 <= m.c1 && (g.r0 > m.r0 || g.c0 > m.c0)))
    return ranges?.length ? ranges : undefined
  }
  /** gives the cells of `held` this link, where they are now; null takes theirs off */
  const setLink = (held: CellsHeld, link: LinkHeld | null, text?: string) => {
    const ranges = stillThere(held)
    if (!ranges) return setToast(str.edit.linkGone)
    const ops = ranges.map((range): SheetOp => ({ op: 'link', range, link, ...(text ? { text } : {}) }))
    void (ops.length > 1 ? onEach(ops) : sheetOp(ops[0]))
  }
  useEffect(() => {
    letGo(linkHeld.current.menu)
    linkHeld.current.menu = ctx ? holdCells(chosen()) : undefined
  }, [ctx]) // eslint-disable-line react-hooks/exhaustive-deps
  // (only read from now on: a dialog that was open does not come back with the right to edit)
  useEffect(() => {
    if (editable) return
    endLink()
  }, [editable]) // eslint-disable-line react-hooks/exhaustive-deps
  const endLink = () => {
    letGo(linkHeld.current.dialog)
    linkHeld.current.dialog = undefined
    setLinkAsk(null)
  }
  /**
   * The link of the selected cells: an address (as typed: `site.test` too), or `#` and a place in the workbook. What it
   * starts from is the link of the active cell, else the address its text is. A link given back as it was changes
   * nothing. `on`: the cells it is for, where they were taken before (the menu).
   */
  const askLink = (on: CellsHeld = { sheet: sid, cells: chosen() }) => opens(async () => {
    if (!on.cells) return setToast(str.edit.linkGone)
    endLink()
    const held = (linkHeld.current.dialog = holdCells(on.cells, () => {
      endLink()
      setToast(str.edit.linkGone)
    }))
    // (at once where the cell is known: what is typed next is for the dialog)
    const links = (detailReady ? detail : await client.call('xlsx.cell', place(), act.r, act.c).catch(() => undefined))?.links
    if (linkHeld.current.dialog !== held) return
    if (!editableNow.current) return endLink()
    const had = links?.find((l) => l.from === 'file')
    const from = had ?? links?.find((l) => l.from === 'text')
    let initial = from && (from.href ?? `#${from.location}`)
    const show = (ask: NonNullable<typeof linkAsk>) => flushSync(() => setLinkAsk(ask))
    show({
      title: had ? str.edit.editLink : str.edit.link,
      placeholder: str.edit.linkPlaceholder,
      initial,
      note: client.info.imported ? `${str.xlsx.linkNote}. ${str.xlsx.linkPlain}` : str.xlsx.linkNote,
      ok: str.common.apply,
      // (a place in the workbook goes with its cells; given back as it then is, it changes nothing: the link followed too)
      follow: (set) =>
        followBox((change) => {
          const moved = (v: string) => (v.startsWith('#') ? '#' + change(v.slice(1)) : v)
          if (initial !== undefined) initial = moved(initial)
          set(moved)
        }),
      onOk: (v) => {
        const text = v.trim()
        if (had && v === initial) return
        if (!text) return void (had && setLink(held, null))
        const to = typedHref(text, had?.href)
        if (!safeHref(to) || to === '#') return setToast(str.edit.badLink)
        if (to.replace(/^#/, '').length > MAX_LINK) return setToast(str.xlsx.linkLong)
        setLink(held, to[0] === '#' ? { at: to.slice(1) } : { to }, to[0] === '#' ? to.slice(1) : text)
      },
      extra: had ? { label: str.common.remove, run: () => setLink(held, null) } : undefined,
    })
  })
  // the selection holds merged cells (it always covers them whole): Unmerge / toggle unmerges them all
  const merged = s.merges.some((m) => rects.some((g) => m.r0 >= g.r0 && m.r1 <= g.r1 && m.c0 >= g.c0 && m.c1 <= g.c1))
  const toggleMerge = () => merge(merged ? 'unmerge' : 'all')
  const merge = async (mode: MergeMode) => {
    // (one cell with nothing merged: the menu offers no merge, and none is done again on it)
    if (!many && oneCell && !merged) return
    if (mode === 'unmerge') return void store.lastCommand.command((g) => g.merge(mode), () => void (many ? onEach(rects.map((range): SheetOp => ({ op: 'unmerge', range }))) : sheetOp({ op: 'unmerge', range: rect })))
    if (unended()) return
    // (each range is merged by itself: two that share cells would undo each other)
    if (many && !fewEnough(rects.length)) return
    if (many && rects.some((a, i) => rects.some((b, j) => j > i && overlaps(a, b)))) return setToast(str.xlsx.mergeOverlap)
    const ops = rects.map((range): SheetOp => ({ op: 'merge', range: { ...range }, mode }))
    // (a merge that is refused has dropped nothing: its reason stays said)
    if (!(await store.lastCommand.command((g) => g.merge(mode), () => (ops.length > 1 ? onEach(ops) : sheetOp(ops[0]))))) return
    // like Excel, only the first value of each merged block survives: say how many went (Undo brings them back)
    const res = lastEdit.current
    const dropped = [...(res?.earlier ?? []), ...(res ? [res] : [])].reduce((n, x) => n + (x.dropped ?? 0), 0)
    if (dropped) setToast(str.xlsx.mergeDropped(dropped, shortcut('mod+z', str)))
  }
  const freeze = (kind: 'none' | 'row' | 'col' | 'sel') =>
    void sheetOp({ op: 'freeze', rows: kind === 'row' ? 1 : kind === 'sel' ? sel.ar : 0, cols: kind === 'col' ? 1 : kind === 'sel' ? sel.ac : 0 })
  /** AutoSum-style: the function over the numbers above (or left of) the active cell */
  const autoFn = async (fn = 'SUM') => {
    if (!oneRange() || unended()) return
    // (what is typed until the worker has answered comes after the function, as what is typed after F2)
    const wait = (opening.current = { typed: '', sheet: sid, r: act.r, c: act.c })
    // (the worker has every row; the view only those that were scrolled to)
    const totals = await client.call('xlsx.totals', place(), { ...rect }, !!sel.whole).catch((e: Error) => e)
    // (gone elsewhere, out by Escape, or in an edit begun meanwhile: no editor opens)
    const stays = pendingEdit() === wait
    if (stays) opening.current = null
    const goOn = (before: string) => void (stays && before + wait.typed && startEdit(before + wait.typed))
    if (totals instanceof Error) {
      setToast(totals.message)
      return goOn('')
    }
    if (!totals.length) return goOn(`=${fn}(`)
    // Over a filtered list the total under a column is of the rows it shows: SUBTOTAL, as Excel writes it there. Not a
    // sum across a row, whose own row the filter may hide, nor one beside the list.
    const input = ({ r, of }: TotalAt) => {
      const { r0, r1, c0, c1 } = of
      const f = r > r1 ? lists.find((f) => r0 >= f.r0 && r1 <= f.r1 && c0 >= f.c0 && c1 <= f.c1) : undefined
      // (of a table's filter the view knows the cells alone: it counts where it hides a row)
      let filtering = !!f && f === s.filter?.range && s.filter.cols.length > 0
      for (let k = r0; f && k <= r1 && !filtering; k++) filtering = filtered(k)
      const ref = `${colName(c0)}${r0 + 1}:${colName(c1)}${r1 + 1}`
      return filtering && SUBTOTALS[fn] ? `=SUBTOTAL(${SUBTOTALS[fn]},${ref})` : `=${fn}(${ref})`
    }
    void run(client.call('xlsx.set', place(), totals.map((t) => ({ r: t.r, c: t.c, input: input(t) }))))
    goOn('')
  }
  /** `head`: the answer to whether the first row is a header, where the worker could not tell */
  /**
   * Whether what takes a table's rows together cannot here, which is said: the rows are not all there while the sheet
   * is read, and those of a sheet read by pages are never at hand to find the table in, or to take a whole column of.
   */
  const notWhole = (paged: string, whileLoading: boolean) => {
    const extent = extentOf(s.done, s.paged)
    const all = rect.r0 === rect.r1 || sel.whole === 'col' || sel.whole === 'all'
    const why = extent === 'loading' && (all || whileLoading) ? str.xlsx.sheetLoading : extent === 'paged' && all ? paged : undefined
    if (why) setToast(why)
    return !!why
  }
  const sortBy = async (desc: boolean, head?: 'keep' | 'sort') => {
    if (!oneRange() || notWhole(str.xlsx.sortPaged, true)) return
    // The rows of the table around the selection, whole (the selected cells alone would be parted from their rows):
    // all of them when the selection is in one row, else the selected ones. Its header stays on top, like frozen rows.
    const picked = { ...rect }
    const col = sel.ac
    let table: Region
    try {
      table = await client.call('xlsx.region', place(), picked)
    } catch (e) {
      return setToast((e as Error).message)
    }
    const R = table.range
    let r0 = picked.r0 === picked.r1 ? R.r0 : Math.max(picked.r0, R.r0)
    // (a whole column goes on past Excel's last row in a large text file)
    const r1 = picked.r0 === picked.r1 || (picked.r0 === 0 && picked.r1 >= MAX_ROW) ? R.r1 : Math.min(picked.r1, R.r1)
    if (r0 === R.r0 && (table.header || (table.unsure && head === 'keep'))) r0++
    // (nor is a table's header sorted, where the rows were found without it)
    while (table.headerRows?.includes(r0)) r0++
    // (those of a table that begins above the first row in view are not its header)
    if (r0 >= rowAxis.skip) r0 = Math.max(r0, s.frozen.rows)
    if (r1 <= r0) return
    if (r0 === R.r0 && table.unsure && !head) return setHeadAsk({ row: r0, says: table.unsure, desc })
    void store.lastCommand.command((g) => g.sortBy(desc), () => sheetOp({ op: 'sort', range: { r0, c0: R.c0, r1, c1: R.c1 }, col, desc }))
  }
  /** the sheet's filter: taken off when it has one, else put on the table around the selection (on the selection, when it is several rows) */
  const toggleFilter = async () => {
    closeFilter()
    if (s.filter) return void sheetOp({ op: 'filter', range: null })
    // (rows picked by their headers: the columns of the list are still coming)
    if (!oneRange() || unended('cols')) return
    if (notWhole(str.xlsx.filterPaged, false)) return
    let range: Range = { ...rect }
    if (range.r0 === range.r1) {
      try {
        const table = await client.call('xlsx.region', place(), range)
        range = oneCell ? table.range : { ...range, r1: Math.max(range.r1, table.range.r1) }
      } catch (e) {
        return setToast((e as Error).message)
      }
    }
    void sheetOp({ op: 'filter', range })
  }
  /** `refocus`: the keyboard goes back to the grid (not when a click outside the card gave it to something else) */
  const closeFilter = (refocus = true) => {
    if (!filterAt) return
    dropFilter()
    if (refocus) focusGrid()
  }
  /** a press outside the filter card put the keyboard somewhere that is neither the card nor the grid: a box of the bar */
  const keyboardElsewhere = () => {
    const page = docOf(scrollRef.current)
    const a = page.activeElement
    return !!a && a !== page.body && !a.closest('.de-filtercard') && !scrollRef.current?.contains(a) && a !== editRef.current
  }
  /** opens the list of a filter column: the values are read from the worker (the rows not shown yet included) */
  const openFilter = (col: number) => {
    letGo(filterAt?.held)
    const r = s.filter?.range.r0 ?? 0
    const held = holdCells([{ r0: r, r1: r, c0: col, c1: col }], () => setFilterAt(null))
    setFilterAt({ held, opened: ++filtersOpened.current })
    setLinkOff(true)
    client.call('xlsx.filterValues', place(), col, store.signs).then(
      (data) => setFilterAt((p) => (p?.held === held && !p.data ? { ...p, data } : p)),
      (e: Error) => {
        letGo(held)
        setFilterAt(null)
        setToast(e.message)
      },
    )
  }
  const filtersOpened = useRef(0)
  const dropFilter = () => {
    letGo(filterAt?.held)
    setFilterAt(null)
  }
  /** the selected rows deleted: the ones the filter hides among them stay */
  const deleteShown = async (rows: [number, number][]) => {
    const runs: [number, number][] = []
    for (const [r0, r1] of rows)
      for (let r = r0; r <= r1; r++) {
        if (filtered(r)) continue
        const last = runs[runs.length - 1]
        if (last && last[1] === r - 1) last[1] = r
        else runs.push([r, r])
      }
    if (runs.length > MAX_JOINED) return setToast(str.xlsx.filterDelete)
    const ops = runs.reverse().map(([a, b]): SheetOp => ({ op: 'deleteRows', at: a, n: b - a + 1 }))
    // (one deletion to the reader: one step to undo, and where one of its runs is refused, no row goes)
    if (ops.length) await run(client.call('xlsx.sheetOps', place(), ops), 'edit', 'carries')
  }
  const rowsOp = (k: string) => store.lastCommand.command((g) => g.rowsOp(k), () => rowsDo(k))
  const rowsDo = (k: string) => {
    const ofCols = onColumns(k)
    // (unhiding takes nothing from anybody: with whole columns selected it gives all rows back, and the other way round)
    const lines = linesFor(ofCols ? 'col' : 'row', k.startsWith('unhide'))
    if (!lines) return setToast(ofCols ? str.xlsx.noColumnsNamed : str.xlsx.noRowsNamed)
    // (a command on columns names no row, one on rows no column)
    if (unended(ofCols ? 'cols' : 'rows')) return
    if (k === 'delRow' && lists.length) return void deleteShown(lines)
    const opOf = ([a, b]: [number, number]): SheetOp | undefined => {
      const n = b - a + 1
      const ops: Record<string, SheetOp> = {
        rowAbove: { op: 'insertRows', at: a, n },
        rowBelow: { op: 'insertRows', at: b + 1, n },
        colLeft: { op: 'insertCols', at: a, n },
        colRight: { op: 'insertCols', at: b + 1, n },
        delRow: { op: 'deleteRows', at: a, n },
        delCol: { op: 'deleteCols', at: a, n },
        hideRows: { op: 'hideRows', a, b, hidden: true },
        hideCols: { op: 'hideCols', a, b, hidden: true },
        // unhide what lies inside (or right around) the selection
        unhideRows: { op: 'hideRows', a: Math.max(0, a - (n === 1 ? 1 : 0)), b: b + (n === 1 ? 1 : 0), hidden: false },
        unhideCols: { op: 'hideCols', a: Math.max(0, a - (n === 1 ? 1 : 0)), b: b + (n === 1 ? 1 : 0), hidden: false },
      }
      return ops[k]
    }
    // the rows (columns) of all ranges, from the last run up: an insert or a delete leaves those before it where they are
    const ops = lines.reverse().flatMap((run) => opOf(run) ?? [])
    if (ops.length === 1) return void sheetOp(ops[0])
    if (!ops.length || !fewEnough(ops.length)) return
    // (inserts and deletes are made as those of a filtered delete are; the others are done all or none)
    if (/^(row|col[LR]|del)/.test(k)) void run(client.call('xlsx.sheetOps', place(), ops), 'edit', 'carries')
    else void onEach(ops)
  }
  /** merged cells that the block `r0..r1` × `c0..c1` would fill in other cells than their first, with something */
  const mergedHit = (rows: number[], c0: number, c1: number, filledAt: (i: number, j: number) => boolean) => {
    const at = new Map(rows.map((r, i) => [r, i]))
    const [r0, r1] = [rows[0], rows[rows.length - 1]]
    return s.merges.some((m) => {
      if (m.r1 < r0 || m.r0 > r1 || m.c1 < c0 || m.c0 > c1) return false
      for (let r = Math.max(m.r0, r0); r <= Math.min(m.r1, r1); r++) {
        const i = at.get(r)
        if (i !== undefined) for (let c = Math.max(m.c0, c0); c <= Math.min(m.c1, c1); c++) if ((r !== m.r0 || c !== m.c0) && filledAt(i, c - c0)) return true
      }
      return false
    })
  }
  const MERGED_PASTE = str.xlsx.mergedPaste
  /**
   * Makes a paste once `until` has resolved, unless it was given up meanwhile (Escape). `theirs`: it is also dropped,
   * with a message, where what it would write over was edited meanwhile (`XlsxStore.waitingPastes`).
   */
  const defer = (until: Promise<unknown>, again: () => void, theirs?: (res: XlsxEditResult) => boolean) => {
    const wait = { stale: false, cancelled: false, theirs: theirs ?? (() => false) }
    store.waitingPastes.add(wait)
    // (and once what someone else in a room wrote meanwhile is told: it waits behind what was asked, in the worker and
    // in the session, which may have more than one thing to ask the worker for it)
    const told = () => client.call('xlsx.vet', place(), []).catch(() => {}).then(() => client.link?.idle())
    const made: Promise<unknown> = until.then(theirs && told).then(() => {
      store.waitingPastes.delete(wait)
      const before = lastRun.current
      if (!client.closed && !wait.cancelled && store.editable) {
        if (theirs && wait.stale) setToast(str.xlsx.pasteLate)
        else {
          store.resuming = true
          try {
            again()
          } finally {
            store.resuming = false
          }
        }
      }
      return lastRun.current === before ? undefined : lastRun.current
    })
      // (whatever fails, no later copy or paste waits for this one)
      .catch(sayRefused)
      .finally(() => store.waitingPastes.delete(wait))
    lastRun.current = store.pasting = made
    void made.finally(() => store.pasting === made && (store.pasting = null))
  }
  /**
   * pastes a clipboard where `meant` is, as the sheet is when the paste is made (it may wait, and rows come in meanwhile): `html` undefined where only its text could be read. `clip`: the copy it holds, if it holds one.
   * `tries`: how often it has waited for the cells copied to be brought up to date
   */
  const pasteText = (raw: string, html?: string, clip = store.clip && holdsCopy(store.clip, raw, html) ? store.clip : null, tries = 0, meant: Selection = sel) => {
    if (meant.rest) return setToast(str.xlsx.oneRange)
    const rect = selectedCells(toSheetEnd(meant, s.rows, s.cols), s.merges)
    const oneCell = isOneCell(rect, s.merges)
    const at = { r: rect.r0, c: rect.c0 }
    // (the mark of a copy still being read, or that of another viewer: nothing to paste yet)
    if (!clip && !raw && html && copyIdOf(html)) return
    // the cells copied here: as they were (values, formulas, formats), not as the text of them
    if (clip) {
      // (where it is to go, as far as is known before the cells are: the selection, and no less than what was copied)
      const [path, g] = [meta.sheets[place()]?.path, clip.range]
      const into = meantRange(meant, rect)
      const to = { r0: into.r0, c0: into.c0, r1: into.r0 + Math.max(into.r1 - into.r0, g.r1 - g.r0), c1: into.c0 + Math.max(into.c1 - into.c0, g.c1 - g.c0) }
      // (cells written there, or moved by rows or columns put in; not a width or a row's height)
      const theirs = (res: XlsxEditResult) => !res.sheets && (!res.sheetwide || !!res.relocated) && meta.sheets[res.sheet]?.path === path && res.range.r0 <= to.r1 && res.range.r1 >= to.r0 && res.range.c0 <= to.c1 && res.range.c1 >= to.c0
      // (its cells are still being read: once they are)
      if (!clip.data) return defer(clip.ready, () => pasteText(raw, html, clip.data ? clip : null, 0, meant), theirs)
      // (an edit on its way that may take the cells elsewhere, rows put in above them say: once it is done. Not for
      // cells cut that an edit sent since has let go of)
      if (store.carrying.size && !(clip.cut && (!clip.from.pending || clip.from.sent))) return defer(Promise.all([...store.carrying].map((p) => p.catch(() => null))), () => pasteText(raw, html, clip, tries, meant))
      // (cells cut that are about to move are written from `pending`; copied ones as they are by now)
      const moving = clip.cut && !clip.from.sent ? clip.from.pending : null
      if (!moving?.at && !clip.from.later.lost) {
        const more = bringUp(clip.from)
        // (still being changed by others after a few goes: said, as of any paste overtaken by edits)
        if (more) return tries > 2 ? setToast(str.xlsx.pasteLate) : defer(more, () => pasteText(raw, html, clip, tries + 1, meant), theirs)
      }
      if (!moving?.at && clip.from.later.lost) {
        setToast(str.xlsx.pasteAsText)
        return pasteText(raw, undefined, null, 0, meant)
      }
      const copy = moving?.at ? { cells: clip.data.cells, rows: [] as number[], c0: clip.data.range.c0, sheet: '', names: undefined } : pasteCopy(clip.from.now!.cells)
      const { range } = clip.data
      const copied = moving?.at ? clip.data.cells : copy.cells
      const h = copied.length
      const w = copied.reduce((m, row) => Math.max(m, row.length), 1)
      // (the block with the empty cells at its end, which the clip does not write out; of whole columns / rows it
      // runs to the end of the sheet, and is not repeated that way)
      const [H, W] = clip.data.size ?? [h, w]
      const open = { r: range.r0 + H >= MAX_ROWS, c: range.c0 + W > MAX_COL }
      // one copied block into a selection that holds a whole number of them: it fills the selection (copied cells are not cut ones)
      // (the rows of it the filter does not hide). Each direction on its own: one row (column) selected takes the block's
      const shown = shownWithin(rect.r0, rect.r1)
      const selH = shown === 1 ? H : shown
      const selW = rect.c1 === rect.c0 ? W : rect.c1 - rect.c0 + 1
      // cells cut: a move, unless it was forgotten, or is about to be
      const pending = moving
      const moved = pending?.at
      // (put where they are: they stay, and are no longer cut)
      if (moved && moved.sheet === meta.sheets[place()]?.path && moved.r0 === at.r && moved.c0 === at.c) {
        clip.from.pending = null
        return store.emit()
      }
      // Into whole columns or rows the block is repeated as far as they go: how often is not known while the sheet is
      // read, unless they are too many cells to repeat into already.
      if (!moved && h > 0 && selH * selW <= 100_000 && ((!open.r && unended('rows', meant)) || (!open.c && unended('cols', meant)))) return
      const many = { r: open.r ? 1 : selH / H, c: open.c ? 1 : selW / W }
      const tiles = !moved && !oneCell && h > 0 && Number.isInteger(many.r) && Number.isInteger(many.c) && many.r * (open.r ? h : H) * many.c * (open.c ? w : W) <= 100_000 ? many : { r: 1, c: 1 }
      const cells: ClipCell[][] = []
      // (repeated, each copy of the block is written whole)
      const [high, wide] = [tiles.r > 1 ? H * tiles.r : h, tiles.c > 1 ? W * tiles.c : w]
      for (let i = 0; i < high; i++) {
        const line: ClipCell[] = []
        for (let j = 0; j < wide; j++) {
          const src = copied[i % H]?.[j % W] ?? null
          line.push(shiftedClip(src, 0, Math.floor(j / W) * W))
        }
        cells.push(line)
      }
      const size: [number, number] | undefined = H * tiles.r > high || W * tiles.c > wide ? [H * tiles.r, W * tiles.c] : undefined
      // (a formula is moved down by the paste, from the row it is in: not the next one in a filtered list)
      const apart = copy.rows.some((r, i) => r !== copy.rows[0] + i)
      const rows = apart || tiles.r > 1 ? cells.map((_, i) => copy.rows[i % H] ?? range.r0 + (i % H)) : undefined
      const dest = { r0: at.r, c0: at.c, r1: at.r + cells.length - 1, c1: at.c + wide - 1 }
      // where its rows go: cells cut stay one block
      const goes = moved ? cells.map((_, i) => at.r + i) : shownRows(at.r, cells.length)
      if (cells.length * wide > 1 && mergedHit(goes, dest.c0, dest.c1, (i, j) => !!cells[i]?.[j] && cells[i][j]![1] !== '')) return setToast(MERGED_PASTE)
      const names = moved ? pending?.names : copy.names
      const from = { ...(names !== undefined ? { names } : {}), ...(moved ? { sheet: moved.sheet, r0: moved.r0, c0: moved.c0 } : { sheet: copy.sheet, r0: copy.rows[0] ?? range.r0, c0: copy.c0, ...(rows ? { rows } : {}) }) }
      // (made after a newer copy or cut: that one is not this paste's to forget)
      const newer = !!store.clip && store.clip.id !== clip.id
      if (newer && moved) clip.from.pending = null
      // their formulas as they are by now: for where the block is (the move takes them on), or for where they go
      const carried = pending && moved && pasteCut(s.unlocked ? pending : { ...pending, cells: movedCells(clip.data, pending.cells) }, moved, pending.name)
      let step: XlsxEditResult['step']
      const pasted = run(client.call('xlsx.sheetOp', place(), { op: 'paste', range: dest, cells: carried ?? cells, from, ...(size ? { size } : {}), ...(moved ? { moved: true, clears: true } : {}), grow: true }).then((r) => ((step = r?.step), r)), 'edit', moved && !newer ? 'forgets' : 'keeps')
      // (their numbers may be too long for the columns they are in now)
      lastRun.current = pasted.then((done) => (done ? widen({ ...dest, r1: goes[goes.length - 1] }, step, sid, PASTED_ROWS) : undefined))
      // moved once: pasted again, they are copied. A paste that is refused has moved nothing: they are still cut.
      if (clip.cut && store.clip?.id === clip.id) {
        const used = (store.clip = { ...clip, cut: false })
        void pasted.then((done) => {
          if (!done && store.clip === used) store.clip = clip
        })
      }
      return
    }
    // a table of another program: its values as it says them, its looks, merged cells and links
    const table = html ? readTable(html, raw) : null
    if (table) return pasteTable(table, rect, oneCell, meant)
    const rows = parseTsv(raw)
    // one value into a selection of several cells: all of them get it
    if (rows.length === 1 && rows[0].length === 1 && !oneCell) {
      const cells: CellInput[] = []
      if ((rect.r1 - rect.r0 + 1) * (rect.c1 - rect.c0 + 1) <= 100_000 && unended('any', meant)) return
      if ((rect.r1 - rect.r0 + 1) * (rect.c1 - rect.c0 + 1) > 100_000) return setToast(str.xlsx.fillLimit(100_000, str.locale))
      for (let r = rect.r0; r <= rect.r1; r++) {
        if (filtered(r)) continue
        for (let c = rect.c0; c <= rect.c1; c++) {
          const m = mergeAt(r, c)
          if (!m || (m.r0 === r && m.c0 === c)) cells.push({ r, c, input: rows[0][0] })
        }
      }
      const all = { ...rect }
      lastRun.current = runWide(client.call('xlsx.set', place(), cells, typed), all, sid, PASTED_ROWS)
      return
    }
    // (the lines of a text go to the rows shown, past those the filter hides)
    const goes = shownRows(at.r, rows.length)
    const cells = rows.flatMap((line, i) => line.map((v, j) => ({ r: goes[i], c: at.c + j, input: v })))
    const c1 = at.c + rows.reduce((m, l) => Math.max(m, l.length), 1) - 1
    if (cells.length > 1 && mergedHit(goes, at.c, c1, (i, j) => (rows[i]?.[j] ?? '') !== '')) return setToast(str.xlsx.mergedPaste)
    if (cells.length > 100_000) setToast(str.xlsx.pasteLimit(100_000, cells.length, str.locale))
    if (!cells.length) return
    // Lines that go past a hidden row: the worker refuses them where that would write over what is below the list. In the
    // same call, sent at once: a save, an undo or a key that follows comes after the paste.
    const around = goes[goes.length - 1] !== at.r + rows.length - 1
    // (then the columns of pasted dates and amounts are as wide as typed ones make them; a save waits for it)
    const dest = { r0: at.r, c0: at.c, r1: goes[goes.length - 1], c1 }
    lastRun.current = runWide(client.call('xlsx.set', place(), cells.slice(0, 100_000), around ? { ...typed, around } : typed), dest, sid, PASTED_ROWS)
  }
  /**
   * Paste without formats (Ctrl+Shift+V: the browser gives the text alone). The text of the copy made here stands for its
   * cells: their values go in with every digit, not as far as they are shown; a date is one that shows as a date.
   */
  const pasteValues = (raw: string, clip = store.clip && sameText(store.clip, raw) ? store.clip : null, meant: Selection = sel): void => {
    if (clip && !clip.data) return defer(clip.ready, () => pasteValues(raw, clip.data ? clip : null, meant))
    const lines = clip ? parseTsv(raw) : []
    if (!clip || meant.rest || lines.reduce((n, l) => n + l.length, 0) > 100_000) return pasteText(raw, '', null, 0, meant)
    const table = lines.map((line, i) =>
      line.map((text, j): PastedSheetCell => {
        const cell = clip.data!.cells[i]?.[j]
        const v = cell && (cell[0] === T_STR ? String(cell[1]) : valueIn(cell))
        const fmt = cell ? meta.formats[cell[2]] : undefined
        if (v === undefined || v === null) return { text }
        return typeof v === 'number' && fmt && isDateFormat(fmt) ? { text, v: serialFrom1900(v, fmt, !!meta.date1904), numFmt: fmt } : { text, v, sure: true }
      }),
    )
    const rect = selectedCells(toSheetEnd(meant, s.rows, s.cols), s.merges)
    pasteTable(table, rect, isOneCell(rect, s.merges), meant)
  }
  /** `pasteText` of a table: one into a selection that holds a whole number of it fills it, as a copy of the sheet's does */
  const pasteTable = (table: (PastedSheetCell | null)[][], rect: Range, oneCell: boolean, meant: Selection) => {
    const h = table.length
    const w = table.reduce((m, line) => Math.max(m, line.length), 1)
    const single = h === 1 && w === 1
    if (!oneCell && unended('any', meant)) return
    const many = { r: shownWithin(rect.r0, rect.r1) / h, c: (rect.c1 - rect.c0 + 1) / w }
    const tiles = !oneCell && Number.isInteger(many.r) && Number.isInteger(many.c) && many.r * h * many.c * w <= 100_000 ? many : { r: 1, c: 1 }
    if (single && !oneCell && tiles !== many) return setToast(str.xlsx.fillLimit(100_000, str.locale))
    const goes = shownRows(rect.r0, h * tiles.r)
    // (one value over a selection passes over the places merged cells cover, as a typed one does)
    const covered = (r: number, c: number) => {
      const m = single && !oneCell ? mergeAt(r, c) : undefined
      return !!m && (m.r0 !== r || m.c0 !== c)
    }
    const cells = Array.from({ length: h * tiles.r }, (_, i) => Array.from({ length: w * tiles.c }, (_, j) => (covered(goes[i], rect.c0 + j) ? null : (table[i % h][j % w] ?? null))))
    const c1 = rect.c0 + w * tiles.c - 1
    if (cells.length * cells[0].length > 1 && mergedHit(goes, rect.c0, c1, (i, j) => !!cells[i]?.[j]?.text)) return setToast(str.xlsx.mergedPaste)
    const dest = { r0: goes[0], c0: rect.c0, r1: goes[goes.length - 1], c1 }
    // (the merged cells are steps of their own, joined to the paste: so many at most, see `tableOps`)
    if (cells.reduce((n, line) => n + line.reduce((m, x) => m + (x?.span ? 1 : 0), 0), 0) >= MAX_JOINED) setToast(str.xlsx.mergeLimit(MAX_JOINED - 1, str.locale))
    lastRun.current = runWide(client.call('xlsx.pasteTable', place(), { r: rect.r0, c: rect.c0 }, cells, typed), dest, sid, PASTED_ROWS)
  }
  const rowLabel = () => rect.r0 === rect.r1 ? str.xlsx.row(String(rect.r0 + 1)) : str.xlsx.rows(String(rect.r0 + 1), String(rect.r1 + 1))
  const colLabel = () => rect.c0 === rect.c1 ? str.xlsx.col(colName(rect.c0)) : str.xlsx.cols(colName(rect.c0), colName(rect.c1))
  const ctxItems = (): MenuItem[] => {
    const count = (axis: 'row' | 'col') => (linesFor(axis) ?? []).reduce((n, [a, b]) => n + b - a + 1, 0)
    const nr = count('row')
    const nc = count('col')
    const rows = many ? str.xlsx.selectedRows : rowLabel()
    const cols = many ? str.xlsx.selectedCols : colLabel()
    const single = nr === 1 && nc === 1
    const onLink = !!detail?.links?.some((l) => l.from === 'file')
    const thread = cmAt(sel.ar, sel.ac)
    const comment: MenuItem[] = thread
      ? [{ label: str.edit.showComment, icon: 'comment', run: () => cm?.select(thread) }]
      : cm?.canComment
        ? [{ label: str.edit.comment, icon: 'commentAdd', hint: commentKeys(str), run: () => cm.start() }]
        : []
    // rows picked by their headers span every column, columns every row: their menu does not offer to insert or delete those
    const forRows = whole !== 'col' && !!linesFor('row')
    const forCols = whole !== 'row' && !!linesFor('col')
    const items: (MenuItem | false)[] = [
      ...comment,
      { label: onLink ? str.edit.editLinkMenu : str.edit.insertLinkMenu, icon: 'link', hint: shortcut('mod+k', str), run: () => void askLink(linkHeld.current.menu) },
      onLink && { label: str.edit.removeLink, icon: 'unlink', run: () => setLink(linkHeld.current.menu ?? { sheet: sid, cells: chosen() }, null) },
      { label: str.edit.cut, icon: 'cut', hint: shortcut('mod+x', str), sep: true, run: () => docOf(scrollRef.current).execCommand('cut') },
      { label: str.edit.copy, icon: 'copy', hint: shortcut('mod+c', str), run: () => docOf(scrollRef.current).execCommand('copy') },
      {
        label: str.edit.paste,
        icon: 'paste',
        hint: shortcut('mod+v', str),
        run: () => {
          if (!navigator.clipboard) return
          void readClipboard()
            .then(({ text, html }) => pasteText(text || (html ? htmlToTsv(html) : ''), html))
            .catch(() => setToast(str.edit.clipboardBlocked(shortcut('mod+v', str))))
        },
      },
      forRows && { label: str.xlsx.rowsAbove(nr), icon: 'rowAbove', sep: true, run: () => rowsOp('rowAbove') },
      forRows && { label: str.xlsx.rowsBelow(nr), icon: 'rowBelow', run: () => rowsOp('rowBelow') },
      forCols && { label: str.xlsx.colsLeft(nc), icon: 'colLeft', sep: !forRows, run: () => rowsOp('colLeft') },
      forCols && { label: str.xlsx.colsRight(nc), icon: 'colRight', run: () => rowsOp('colRight') },
      forRows && { label: str.xlsx.deleteWhat(rows), icon: 'delRow', sep: true, run: () => rowsOp('delRow') },
      forCols && { label: str.xlsx.deleteWhat(cols), icon: 'delCol', sep: !forRows, run: () => rowsOp('delCol') },
      forRows && { label: str.xlsx.hideWhat(rows), icon: 'hide', sep: true, run: () => rowsOp('hideRows') },
      forCols && { label: str.xlsx.hideWhat(cols), icon: 'hide', sep: !forRows, run: () => rowsOp('hideCols') },
      whole !== 'col' && { label: str.xlsx.unhideRows, icon: 'view', run: () => rowsOp('unhideRows') },
      whole !== 'row' && { label: str.xlsx.unhideCols, icon: 'view', run: () => rowsOp('unhideCols') },
      { label: merged ? str.table.unmerge : str.table.merge, icon: 'merge', sep: true, run: toggleMerge, disabled: single && !merged },
      { label: (single ? str.xlsx.sortSheetAsc : str.xlsx.sortRangeAsc)(colName(sel.ac)), icon: 'sortAZ', run: () => sortBy(false) },
      { label: (single ? str.xlsx.sortSheetDesc : str.xlsx.sortRangeDesc)(colName(sel.ac)), icon: 'sortZA', run: () => sortBy(true) },
      { label: s.filter ? str.xlsx.filterOff : str.xlsx.filterOn, icon: 'filter', run: () => void toggleFilter() },
      { label: str.xlsx.fillDown, icon: 'down', hint: shortcut('mod+d', str), run: () => fillFrom('down'), disabled: !fillOp('down') },
      { label: str.xlsx.fillRight, hint: shortcut('mod+r', str), run: () => fillFrom('right'), disabled: !fillOp('right') },
      { label: str.xlsx.clearContents, icon: 'trash', hint: str.edit.delKey, sep: true, run: clearRange },
      { label: str.edit.clearFormat, icon: 'clear', hint: shortcut('mod+\\', str), run: () => fmt({ clear: true }) },
      { label: str.formatCells.menu, hint: shortcut('mod+1', str), run: () => void openFormatCells() },
      { label: str.xlsx.freezeAt(`${colName(sel.ac)}${sel.ar + 1}`), icon: 'freeze', sep: true, run: () => freeze('sel') },
      { label: str.xlsx.unfreeze, run: () => freeze('none'), disabled: !s.frozen.rows && !s.frozen.cols },
      { label: str.xlsx.validation, icon: 'validation', sep: true, run: () => void openRules() },
    ]
    return items.filter((x): x is MenuItem => !!x)
  }

  // ---------------------------------------------------------------- find & replace
  const findAt = useRef(find.idx)
  findAt.current = find.idx
  const findNow = useRef(find)
  findNow.current = find
  useEffect(() => {
    if (!find.open || !find.q) {
      setFound(null)
      return
    }
    const [query, opts] = [find.q, { ...findOpts, shown: store.signs }]
    const mine = new Finder({
      search: (part) => client.call('xlsx.findPart', place(), query, opts, part),
      stamp: () => store.sheet(sheet).edits,
      extent: () => `${store.sheet(sheet).rows} ${store.sheet(sheet).done}`,
      at: () => findAt.current,
      show: setFound,
      pause: () => new Promise((r) => setTimeout(r, 150)),
    })
    finder.current = mine
    const id = setTimeout(() => void mine.run().catch(() => {}), 150)
    return () => {
      clearTimeout(id)
      mine.stop()
    }
  }, [client, sheet, find.open, find.q, find.tick, findOpts, store.signs])
  // the sheet changed, by this user or another, or rows came in: it is counted on, or again
  useEffect(() => finder.current?.wake(), [s.rows, s.done, s.edits])
  const gotoMatch = (i: number) => {
    if (!found || i >= found.total) return
    setFind((f) => ({ ...f, idx: i }))
    void finder.current?.matchAt(i).then((m) => {
      if (!m) return
      setSel({ ar: m.r, ac: m.c, fr: m.r, fc: m.c })
      scrollIntoView(m.r, m.c)
    }, () => {})
  }
  /**
   * After Replace of the one cell `m`, the `at`th match: the search goes on behind it, also when it still matches (cat
   * replaced by cats); before it when the matches were being gone through upward (`back`). Asked of the worker for the
   * sheet as it is now: the count shown may still be that of before.
   */
  const findOn = async (m: FindMatch, at: number, back: boolean) => {
    const opts = { ...findOpts, shown: store.signs }
    let stays = false
    /** rows of a sheet still being read are yet to be searched */
    let more = false
    /** the first match of the rows from `r0` on that `is` one */
    const first = async (r0: number, is: (x: FindMatch) => boolean) => {
      for (;;) {
        const res = await client.call('xlsx.findPart', place(), find.q, opts, { ms: 50, r0, limit: 20_000, first: true })
        stays ||= res.matches.some((x) => x.r === m.r && x.c === m.c)
        const found = res.matches.find(is)
        more = !found && !res.done && res.rows === r0
        if (found || res.done || more) return found
        r0 = res.rows
      }
    }
    /** the match before `m`, else the last one (`m` itself where no other is left), and its place among them */
    const previous = async (): Promise<[FindMatch | undefined, number]> => {
      const before = (x: FindMatch) => x.r < m.r || (x.r === m.r && x.c < m.c)
      let found: FindMatch | undefined
      let self: FindMatch | undefined
      let n = 0
      for (let r0 = 0; ; ) {
        const res = await client.call('xlsx.findPart', place(), find.q, opts, { ms: 50, r0, limit: 20_000 })
        for (const x of res.matches) {
          // (past `m` with one before it: that one)
          if (!before(x) && found && before(found)) return [found, n - 1]
          if (x.r === m.r && x.c === m.c) {
            stays = true
            self = x
          } else {
            found = x
            n++
          }
        }
        // (one after `m` is the last of the sheet: `m` is counted before it, where it still matches)
        if (res.done || res.rows === r0) return found ? [found, n - 1 + (stays && !before(found) ? 1 : 0)] : [self, 0]
        r0 = res.rows
      }
    }
    let next: FindMatch | undefined
    let idx: number
    if (back) [next, idx] = await previous()
    else {
      next = await first(m.r, (x) => x.r > m.r || x.c > m.c)
      // (none among the rows read, and more to come: the first of the sheet is not the next one)
      const waits = !next && more
      idx = next || waits ? at + (stays ? 1 : 0) : 0
      if (!waits) next ??= await first(0, () => true)
    }
    // (the bar was closed, or another word typed, meanwhile: nothing is moved)
    if (!findNow.current.open || findNow.current.q !== find.q) return
    setFind((f) => ({ ...f, idx }))
    if (!next) return
    setSel({ ar: next.r, ac: next.c, fr: next.r, fc: next.c })
    scrollIntoView(next.r, next.c)
  }
  const findBoxes = find.open ? matches : []

  /** the drag that is under way has come to the cell (r, c), -1 where that is a heading */
  const dragTo = (r: number, c: number) => {
    const pd = pointDrag.current
    const fill = fillRef.current
    if (taking.current) return r >= 0 || c >= 0 ? takeTo(r, c) : undefined
    if (pd) return pointRange(pd.ar, pd.ac, r, c, pd.axis)
    if (fill) {
      const [src] = fill.src.cells ?? []
      if (r < 0 || c < 0 || !src) return
      const [at, to] = [fillEnd(), { r: Math.max(r, src.r1), c: Math.max(c, src.c1) }]
      if (at?.r === to.r && at.c === to.c) return
      letGo(fill.to)
      // (with the cells on the way there: when the last of them are deleted, it is as far as those before)
      fill.to = holdCells([{ ...src, r1: to.r, c1: to.c }], undefined, true)
      setFillTo(to)
    } else if (dragging.current === 'col') {
      // (a drag begun on a heading goes on over the headings, wherever the pointer is beside them)
      if (c >= 0 && c !== sel.fc) setSelState((p) => inPlace(p, columns(sel.ac, c)))
    } else if (dragging.current === 'row') {
      if (r >= 0 && r !== sel.fr) setSelState((p) => inPlace(p, rowsPicked(sel.ar, r)))
    } else if (r >= 0 && c >= 0 && (r !== sel.fr || c !== sel.fc)) extendTo(r, c)
  }
  const onMouseMove = (e: React.MouseEvent) => {
    const { r, c } = cellAt(e.clientX, e.clientY, e.currentTarget as HTMLElement)
    if (pointDrag.current || fillRef.current || dragging.current) return dragTo(r, c)
    if (cmCells.size && !e.buttons) resting.rest((r >= 0 && c >= 0 && cmAt(r, c)) || null)
  }

  /**
   * A drag held past an edge of the cells: the sheet scrolls that way, faster the further out the pointer is, and the
   * drag goes on to the cell that is at the edge then (#719).
   */
  stepOut.current = (clientX, clientY) => {
    const el = scrollRef.current
    const axis = pointDrag.current?.axis ?? (fillRef.current ? 'cell' : dragging.current)
    if (!el || !axis) return false
    let { x, y } = pointIn(clientX, clientY, el)
    const [w, h] = [el.clientWidth - HW, el.clientHeight - HH]
    const past = (v: number, end: number) => (v < 0 ? v : v > end ? v - end : 0)
    // (whole columns are picked beside their headings, up and down is no way there; rows alike)
    const dx = axis === 'row' ? 0 : past(x, w)
    const dy = axis === 'col' ? 0 : past(y, h)
    if (!dx && !dy) return false
    const pace = (d: number) => Math.sign(d) * Math.min(EDGE_SCROLL_MAX, 2 + Math.abs(d) / 4)
    if (dx) el.scrollLeft += way * pace(dx)
    if (dy) scroll.by(pace(dy))
    const { sx, sy } = scrolledTo(el)
    // the cell at that edge: under frozen panes while there is something to scroll back to, in them after it
    x = Math.max(dx < 0 && sx > 0 ? frozenW : 0, Math.min(x, w - 1))
    y = Math.max(dy < 0 && sy > 0 ? frozenH : 0, Math.min(y, h - 1))
    const at = cellIn(x, y, sx, sy)
    dragTo(at.r, at.c)
    return true
  }
  /** follows the drag that begins, wherever the pointer goes, until the button is up */
  const followOut = () => {
    stopOut.current?.()
    let timer = 0
    let at = { x: 0, y: 0 }
    const step = () => {
      timer = stepOut.current(at.x, at.y) ? window.setTimeout(step, EDGE_SCROLL_MS) : 0
    }
    const move = (e: MouseEvent) => {
      // (let go where no event told of it)
      if (!(e.buttons & 1)) return stopOut.current?.()
      at = { x: e.clientX, y: e.clientY }
      if (!timer) step()
    }
    // (another window, a message of the browser: the button may be let go there; the next move tells)
    const rest = () => {
      window.clearTimeout(timer)
      timer = 0
    }
    const win = winOf(scrollRef.current)
    win.addEventListener('mousemove', move)
    win.addEventListener('blur', rest)
    stopOut.current = () => {
      rest()
      win.removeEventListener('mousemove', move)
      win.removeEventListener('blur', rest)
      stopOut.current = null
    }
  }

  const box = edit && own ? cellBox(edit.r, edit.c) : null
  // (a cell another one's formula fills has no content of its own: the bar shows that formula, greyed)
  const filler = !edit && detail?.filled && (detail.filled.r !== act.r || detail.filled.c !== act.c) ? detail.filled : undefined
  const fx = edit ? edit.value : filler ? filler.formula : shown(detail, act.r, act.c)
  const editKeys = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (!edit || e.nativeEvent.isComposing || e.keyCode === 229) return
    const mod = e.metaKey || e.ctrlKey
    if (cmd(e) && keyOf(e) === 's' && !e.altKey) {
      // the cell is written, then the document: the browser's own "Save page as" stays closed
      e.preventDefault()
      commit()
      // (its column could not be measured, the sheet being gone: saved all the same)
      void lastRun.current.catch(() => {}).then(() => viewer.save())
      return
    }
    // (not a letter at the place of `;`, as M on a French keyboard)
    if (mod && !e.altKey && e.code === 'Semicolon' && !/^[a-z]$/i.test(e.key)) {
      e.preventDefault()
      // (once, however long it is held)
      if (!e.repeat) stamp(e.shiftKey)
      return
    }
    if (sugg.length) {
      if (sugIdx < 0) {
        // the functions offered as a formula begins: Alt+Down goes into the list (as it opens a cell's list of values);
        // until then the arrows, Tab and Enter are the cell's
        if (e.key === 'ArrowDown' && e.altKey && !mod) {
          e.preventDefault()
          setSugIdx(0, 'keys')
          return
        }
      } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault()
        const n = sugg.length
        setSugIdx((sugIdx + (e.key === 'ArrowDown' ? 1 : n - 1)) % n, 'keys')
        return
      } else if (e.key === 'Tab' ? keyed || !word || !isBookName(word.text, offered) : e.key === 'Enter' && keyed && !e.altKey && !e.shiftKey && !mod) {
        e.preventDefault()
        accept(sugg[sugIdx])
        return
      }
      if (e.key === 'Escape') {
        e.preventDefault()
        const at = begun ? 0 : word?.s
        setEdit((p) => (p ? { ...p, noSuggest: at } : p))
        return
      }
    }
    const pressed = ARROWS[e.key]
    const arrow: [number, number] | undefined = pressed && [pressed[0], pressed[1] * way]
    if (arrow && !mod && !e.altKey && edit.mode === 'enter') {
      if (pointOk) {
        e.preventDefault()
        movePoint(arrow[0], arrow[1], e.shiftKey)
        return
      }
      if (inCell && !e.shiftKey) {
        e.preventDefault()
        tabStart.current = null
        commit(arrow)
        return
      }
    }
    if ((e.key === 'Home' || e.key === 'End') && !mod && !e.altKey) {
      // macOS scrolls the page on Home/End: move the caret instead
      e.preventDefault()
      const el = e.currentTarget
      const len = el.value.length
      if (e.key === 'Home') el.setSelectionRange(0, e.shiftKey ? (el.selectionEnd ?? 0) : 0, e.shiftKey ? 'backward' : 'none')
      else el.setSelectionRange(e.shiftKey ? (el.selectionStart ?? len) : len, len)
      readCaret(el)
    } else if (e.key === 'F2') {
      e.preventDefault()
      setEdit((p) => (p ? { ...p, mode: p.mode === 'enter' ? 'edit' : 'enter' } : p))
    } else if (e.key === 'F4') {
      e.preventDefault()
      cycleAbsolute()
    } else if (e.key === 'Enter' && mod && !e.altKey) {
      // Ctrl+Enter: the entry into every cell of the selection
      e.preventDefault()
      commitFill()
    } else if (e.key === 'Enter' && (e.altKey || e.shiftKey)) {
      // line break inside the cell: Alt+Enter as in Excel, Shift+Enter as in most text inputs
      e.preventDefault()
      const el = e.currentTarget
      // execCommand keeps the native undo history; setRangeText where it is gone
      if (!el.ownerDocument.execCommand?.('insertText', false, '\n')) {
        el.setRangeText('\n', el.selectionStart, el.selectionEnd, 'end')
        onInput(el)
      }
    } else if (e.key === 'Enter') {
      e.preventDefault()
      commit({ down: true, back: false })
    } else if (e.key === 'Tab') {
      e.preventDefault()
      const t = !e.shiftKey && edit.sheet === sid ? tabInTable(edit.r, edit.c) : undefined
      if (t) commit(undefined, awaitRow(t))
      else commit({ down: false, back: e.shiftKey })
    } else if (e.key === 'Escape') {
      e.preventDefault()
      cancel()
    }
  }

  /** the menu of the cells: at a press on one, else (the Menu key, Shift+F10) at the active cell */
  const openMenu: GridNow['openMenu'] = (at) => {
    if (!at) {
      const view = viewRef.current!.getBoundingClientRect()
      const b = cellBox(act.r, act.c)
      const within = (v: number, most: number) => Math.max(0, Math.min(v, most - 8))
      setCtx({ x: (s.rtl ? view.right : view.left) + way * within(b.x, size.w) * zoom, y: view.top + within(b.y + b.h, size.h) * zoom })
      return
    }
    const { r, c } = at
    if (r >= 0 && c >= 0 && !picks(r, c)) setSel({ ar: r, ac: c, fr: r, fc: c })
    // a header: the menu is that column's / row's, unless it is one of the columns / rows selected
    else if (r < 0 && c >= 0 && !areasOf(sel).some((a, i) => a.whole === 'col' && c >= rects[i].c0 && c <= rects[i].c1)) setSel({ ar: 0, ac: c, fr: Math.max(0, s.rows - 1), fc: c, whole: 'col' })
    else if (c < 0 && r >= 0 && !areasOf(sel).some((a, i) => a.whole === 'row' && r >= rects[i].r0 && r <= rects[i].r1)) setSel({ ar: r, ac: 0, fr: r, fc: Math.max(0, s.cols - 1), whole: 'row' })
    // (under a chart too the menu is the cell's, whose address is shown: so are the keys after it)
    aside.current = null
    setCtx({ x: at.x, y: at.y })
  }

  const viewRef = useRef<HTMLDivElement>(null)
  /** what outlives the render it was made in calls the grid as it is now */
  const latest = { picked, play, drain, end, sinkStart, commit, fmt, clearRange, rowsOp, merge, sortBy, fillFrom, sizePicked, jump, homeEnd, goTo, openMenu, formatNow, turnBox }
  const api = useRef(latest)
  api.current = latest

  // autocomplete list / argument hint under the active input
  let assist: ReactNode = null
  // The functions offered as a formula begins, which nobody asked for: in the formula bar, beside the "=". Under the cell
  // they would lie over cells, and a cell is what is clicked next most often. Alt+Down opens the list itself there.
  let offer: ReactNode = null
  if (edit && begun && sugIdx < 0) {
    offer = (
      <div className="de-foffer" role="listbox" aria-label={str.xlsx.functions}>
        {sugg.map((f) => (
          // (the field keeps the keyboard)
          <div key={f.name} role="option" aria-selected={false} lang="en" className="de-fsug" title={f.desc} onMouseDown={(e) => e.preventDefault()} onClick={() => accept(f)}>
            <span className="de-fsug-name">{f.name}</span>
          </div>
        ))}
      </div>
    )
  } else if (edit && (sugg.length || hint)) {
    const slot = hint && fctx?.call ? argSlot(hint, fctx.call.arg) : -1
    assist = sugg.length ? (
      <div
        className={'de-fassist' + (begun ? ' de-fbegin' : '')}
        role="listbox"
        // the field keeps the keyboard, and the list is not the cells under it: a click picks a function, it does not point at a cell or end the edit
        onMouseDown={(e) => {
          e.preventDefault()
          e.stopPropagation()
        }}
      >
        {sugg.map((f, i) => {
          const on = i === sugIdx
          return (
            <div key={f.of === undefined ? f.name : `name ${f.name}`} role="option" aria-selected={on} className={on ? 'de-fsug on' : 'de-fsug'} onMouseEnter={() => setSugIdx(i)} onClick={() => accept(f)}>
              <span className="de-fsug-name" lang={f.of === undefined ? 'en' : undefined}>{f.name}</span>
              {f.of === undefined && <span className="de-fsug-args" lang="en">({[...f.args, ...(f.variadic ? ['...'] : [])].join(', ')})</span>}
              {on && <div className="de-fsug-desc" lang="en">{f.desc}</div>}
            </div>
          )
        })}
      </div>
    ) : (
      <div className="de-fassist de-fhint" lang="en" onMouseDown={(e) => e.preventDefault()}>
        <div>
          {hint!.name}(
          {[...hint!.args, ...(hint!.variadic ? ['...'] : [])].map((a, i, all) => (
            <span key={i}>
              {i === slot ? <b>{a}</b> : a}
              {i < all.length - 1 ? ', ' : ''}
            </span>
          ))}
          )
        </div>
        <div className="de-fsug-desc">{hint!.desc}</div>
      </div>
    )
  }

  // in-cell editor geometry (shared by the textarea and its highlight layer)
  const edBox = useEditBox(rulerRef, edit?.value ?? '', inCell ? box : null, size)
  const edScrolls = !!edBox?.scrolls
  // (what does not fit is scrolled to; the highlight layer has the bar too: its lines break where the field's do)
  const edStyle: CSSProperties | undefined = edBox && { [start]: edBox.left, top: edBox.top, width: edBox.width, height: edBox.height, ...(edScrolls ? { overflowY: 'scroll' } : {}), ...(meta.baseFont as CSSProperties) }
  // (the field took the caret when it was not that size yet: the end of a text longer than the grid is scrolled to again)
  useLayoutEffect(() => {
    const el = editRef.current
    if (el && edScrolls && el.selectionEnd === el.value.length) el.scrollTop = el.scrollHeight
  }, [edScrolls, edBox?.width]) // eslint-disable-line react-hooks/exhaustive-deps
  const hlParts: ReactNode[] = []
  if (edit && refSpans.length) {
    let at = 0
    for (const r of refSpans) {
      if (r.s > at) hlParts.push(edit.value.slice(at, r.s))
      hlParts.push(
        <span key={r.s} style={{ color: r.color }}>
          {edit.value.slice(r.s, r.e)}
        </span>,
      )
      at = r.e
    }
    hlParts.push(edit.value.slice(at) + '\u200b')
  }
  /** the cell is being edited in its own box (not in the formula bar, not on another sheet) */
  const editing = !!edit && !!edStyle
  const assistPos = (() => {
    if (!edStyle || !assist) return undefined
    const above = edStyle.top as number
    const top = above + (edStyle.height as number) + 2
    // (over the editor, where there is more room than under it)
    return top + 200 > size.h && above > Math.min(200, size.h - top) ? { [start]: edBox!.left, bottom: size.h - above + 2 } : { [start]: edBox!.left, top }
  })()

  // the links of the selected cell: a card under it (above it, where there is no room under it)
  let linkCard: ReactNode = null
  const cellLinks = !edit && oneCell && !many && !sel.whole && !linkOff && !ctx && !resizing && !fillTo ? detail?.links : undefined
  if (cellLinks?.length) {
    const b = cellBox(act.r, act.c)
    // (a cell scrolled under the frozen rows / columns, or out of the view, has none)
    const shown = b.x + b.w > HW + (act.c >= fc ? fw : 0) && b.x < size.w && b.y + b.h > HH + (act.r >= fr ? fh : 0) && b.y < size.h
    if (shown) {
      // (no wider than the view: a phone's is narrower than the card)
      const w = Math.max(160, Math.min(LINK_CARD_W, (size.w - HW - 8) * zoom))
      const left = Math.max(HW, Math.min(b.x, size.w - w / zoom - 8))
      const tall = (12 + cellLinks.length * 44) / zoom
      const pos: CSSProperties = b.y + b.h + 4 + tall > size.h && b.y - HH > tall ? { [start]: left, bottom: size.h - b.y + 4 } : { [start]: left, top: b.y + b.h + 4 }
      linkCard = (
        <LinkCard
          links={cellLinks}
          style={unzoomed({ ...pos, width: w })}
          sheets={meta.sheets}
          onGoto={gotoPlace}
          onCopy={(text) => {
            void navigator.clipboard?.writeText(text).then(
              () => setToast(str.edit.linkCopied),
              () => {},
            )
            focusGrid()
          }}
          onEdit={editable ? () => void startEdit() : undefined}
          onLink={editable ? () => void askLink() : undefined}
        />
      )
    }
  }

  /** a note that stays visible can be read where it is: its whole box is on the screen (no column of it hidden, not scrolled away), and its text ends in it */
  const readOnSheet = (n: ShownNote) => {
    const b = drawingBox(n, colAxis, rowAxis)
    // (the frozen part is seen always, the rest as far as it is scrolled to)
    const seen = (at: number, size: number, held: number, scroll: number, view: number) =>
      Math.max(0, Math.min(at + size, held) - at) + Math.max(0, Math.min(at + size, held + scroll + view) - Math.max(at, held + scroll))
    return !!b && b.w > 0 && b.h > 0 && seen(b.x, b.w, fw, scrollX, mainW) > b.w - 1 && seen(b.y, b.h, fh, scrollY, mainH) > b.h - 1 && fitsItsBox(scrollRef.current, n.id)
  }

  // the list the selected cell takes (its data validation): a button at the cell, the values under it
  let listUi: ReactNode = null
  const listRule = editable && !edit && !resizing && !fillTo && detail?.validation?.type === 'list' ? detail.validation : undefined
  if (listRule) {
    const b = cellBox(act.r, act.c)
    const shown = b.x + b.w > HW + (act.c >= fc ? fw : 0) && b.x < size.w && b.y + b.h > HH + (act.r >= fr ? fh : 0) && b.y < size.h
    if (shown) {
      const sz = Math.max(14, Math.min(20, b.h))
      // right of the cell, as Excel has it; inside its right edge where the view ends there
      const bx = b.x + b.w + 3 + sz <= size.w ? b.x + b.w + 3 : b.x + b.w - sz - 1
      const w = Math.max(120, Math.min(320, (b.w + sz + 3) * zoom, (size.w - HW - 8) * zoom))
      const left = Math.max(HW, Math.min(b.x, size.w - w / zoom - 8))
      const tall = Math.min(LIST_CARD_H, 10 + Math.max(1, list?.data?.values.length ?? 1) * 26) / zoom
      const pos: CSSProperties = b.y + b.h + 2 + tall > size.h && b.y - HH > tall ? { [start]: left, bottom: size.h - b.y + 2 } : { [start]: left, top: b.y + b.h + 2 }
      listUi = (
        <>
          {/* (a file can say to hide the button: the list still opens from the keyboard) */}
          {listRule.dropdown !== false && (
            <button
              type="button"
              tabIndex={-1}
              lang={langOf(str)}
              className={'de-list-btn' + (list ? ' open' : '')}
              title={`${str.xlsx.listOpen} (${shortcut('alt+↓', str)})`}
              aria-label={str.xlsx.listOpen}
              aria-haspopup="listbox"
              aria-expanded={!!list}
              style={{ [start]: bx, top: b.y + b.h - sz, width: sz, height: sz }}
              // the button is not a cell: a click on it selects none, the keyboard stays with the grid
              onMouseDown={(e) => {
                e.stopPropagation()
                e.preventDefault()
              }}
              onDoubleClick={(e) => e.stopPropagation()}
              onClick={() => (list ? closeList() : openList())}
            >
              <Icon name="chevron" size={Math.min(14, sz - 2)} />
            </button>
          )}
          {list && <ListCard id={listId} style={unzoomed({ ...pos, width: w, maxHeight: LIST_CARD_H })} data={list.data} index={list.idx} onPick={pickList} />}
        </>
      )
    }
  }

  // what the file says to enter in the selected cell (the input message of its validation), beside the cell: also
  // while it is typed in, until a list or the help for a formula takes the place
  let promptCard: ReactNode = null
  /** the message without a place of its own, for the card of the cell's note (below) */
  let promptText: ReactNode = null
  const promptId = `${gridId}-prompt`
  const prompt = (oneCell || edit) && !sel.whole && (!linkOff || edit) && !ctx && !resizing && !fillTo && !list && !assist && !(edit && edit.sheet !== sid) ? detail?.validation?.prompt : undefined
  if (prompt) {
    const b = cellBox(act.r, act.c)
    const shown = b.x + b.w > HW + (act.c >= fc ? fw : 0) && b.x < size.w && b.y + b.h > HH + (act.r >= fr ? fh : 0) && b.y < size.h
    if (shown) {
      const w = Math.min(PROMPT_W / zoom, size.w - HW - 8)
      // (under the editor of the cell while it is open, which may be larger than the cell)
      const [y, h] = editing ? [edStyle!.top as number, edStyle!.height as number] : [b.y, b.h]
      const left = Math.max(HW, Math.min(b.x + 12, size.w - w - 8))
      // (the card of its links is under the cell: over it then)
      const over = y - HH > 60 / zoom && (!!linkCard || size.h - y - h < Math.min(120 / zoom, y - HH))
      // (a view with little room over and under the cell, a phone on its side: beside it)
      const right = b.x + b.w + (listRule ? 32 : 8)
      const beside = !editing && Math.max(y - HH, size.h - y - h) < 120 / zoom && right + w + 8 < size.w
      // (a note of the cell that is always drawn on the sheet stays readable: the message goes under it, or over it)
      const drawn = notes.find((n) => n.id === noted)
      const nb = drawn && drawingBox(drawn, colAxis, rowAxis)
      const [nx, ny] = nb ? [HW + nb.x - (nb.x < fw ? 0 : scrollX), HH + nb.y - (nb.y < fh ? 0 : scrollY)] : [0, 0]
      const inWay = !!nb && nb.w > 0 && nb.h > 0 && nx < left + w && nx + nb.w > left && (over ? ny < y : ny + nb.h > y + h)
      const clear: CSSProperties | undefined = !inWay || beside
        ? undefined
        : size.h - ny - nb!.h > 70 / zoom && !(linkCard && over)
          ? { [start]: left, top: Math.max(y + h, ny + nb!.h) + 6, maxHeight: size.h - Math.max(y + h, ny + nb!.h) - 10 }
          : Math.min(y, ny) - HH > 70 / zoom
            ? { [start]: left, bottom: size.h - Math.min(y, ny) + 6, maxHeight: Math.min(y, ny) - HH - 8 }
            : undefined
      const pos: CSSProperties = clear ?? (beside ? { [start]: right, top: HH + 4, maxHeight: size.h - HH - 8 } : over ? { [start]: left, bottom: size.h - y + 6, maxHeight: y - HH - 8 } : { [start]: left, top: y + h + 6, maxHeight: Math.max(40 / zoom, size.h - y - h - 10) })
      const card = (style?: CSSProperties) => (
        <div id={promptId} className="de-prompt-card" style={style}>
          {prompt.title && <b>{prompt.title}</b>}
          {prompt.text}
        </div>
      )
      promptText = card()
      if (over || beside || !linkCard) promptCard = card(unzoomed({ ...pos, maxWidth: w * zoom, maxHeight: (pos.maxHeight as number) * zoom }))
    }
  }

  // the note, or the thread, of the cell the pointer rests on: beside it, where there is more room
  let noteCard: ReactNode = null
  /** the note's card has the input message in it */
  let stacked = false
  const drawnNote = resting.shown ? notes.find((n) => n.id === resting.shown) : undefined
  const over = resting.shown && !edit && !ctx && !resizing && !fillTo && !(cmState.open && cmState.active === resting.shown) && !(drawnNote && readOnSheet(drawnNote)) ? cm?.threads().find((t) => t.root.id === resting.shown) : undefined
  const overAt = over?.root.at
  if (over && overAt && 'sheet' in overAt && cmAt(overAt.r, overAt.c) === over.root.id) {
    const b = cellBox(overAt.r, overAt.c)
    const inView = b.x + b.w > HW + (overAt.c >= fc ? fw : 0) && b.x < size.w && b.y + b.h > HH + (overAt.r >= fr ? fh : 0) && b.y < size.h
    const [left, right] = [b.x - HW, size.w - b.x - b.w]
    const w = Math.max(120, Math.min(NOTE_CARD_W / zoom, Math.max(left, right) - 12))
    const down = size.h - Math.max(HH, b.y) - 8
    const up = Math.min(size.h, b.y + b.h) - HH - 8
    const below = down >= Math.min(NOTE_CARD_H / zoom, up)
    const place: CSSProperties = {
      // (past the cell, else before it: `left` and `right` as the sheet counts them)
      ...(right >= Math.min(w + 12, left) ? { [start]: b.x + b.w + 6 } : { [s.rtl ? 'left' : 'right']: size.w - b.x + 6 }),
      ...(below ? { top: Math.max(HH, b.y), maxHeight: Math.min(NOTE_CARD_H, down * zoom) } : { bottom: size.h - Math.min(size.h, b.y + b.h), maxHeight: Math.min(NOTE_CARD_H, up * zoom) }),
      maxWidth: w * zoom,
    }
    // (the input message of the same cell stands under its note)
    if (inView && promptText && noted === over.root.id) {
      stacked = true
      noteCard = (
        <div className="de-card-stack" style={unzoomed({ ...place, maxHeight: (below ? down : up) * zoom })}>
          <NoteCard thread={over} style={{ maxHeight: NOTE_CARD_H }} />
          {promptText}
        </div>
      )
      promptCard = null
    } else noteCard = inView && <NoteCard thread={over} style={unzoomed(place)} />
  }
  /** what describes the selected cell to a screen reader: its note, and what is to be entered */
  const described = [!edit && notedThread && noteId, (promptCard || stacked) && promptId].filter(Boolean).join(' ') || undefined

  const editableNow = useRef(editable)
  editableNow.current = editable
  // read-only from now on: what was typed while editing was allowed is written, as when its field is left (a value
  // that is refused is dropped, and why is said); the menus and dialogs that edit go, and do not come back with edit mode
  useEffect(() => {
    if (editable) return
    commit()
    setCtx(null)
    setFillMenu(null)
    letGo(ruleFor?.held)
    setRuleFor(null)
    letGo(filterAt?.held)
    setFilterAt(null)
    setListAt(null)
  }, [editable])

  // the list of a filter column: a card under its header cell
  let filterCard: ReactNode = null
  const fcol = filterCol !== undefined && s.filter && filterCol >= s.filter.range.c0 && filterCol <= s.filter.range.c1 ? filterCol : undefined
  // (the filter taken off, or its column deleted, by someone else: the list goes with it)
  useEffect(() => {
    if (filterAt && fcol === undefined) dropFilter()
  }, [filterAt, fcol])
  if (editable && fcol !== undefined && s.filter) {
    const b = cellBox(s.filter.range.r0, fcol)
    const w = Math.max(160, Math.min(FILTER_CARD_W, (size.w - HW - 8) * zoom))
    const left = Math.max(HW, Math.min(b.x, size.w - w / zoom - 8))
    const top = Math.max(HH, Math.min(b.y + b.h + 2, size.h - 120 / zoom))
    filterCard = (
      <FilterCard
        key={filterAt!.opened}
        style={unzoomed({ [start]: left, top, width: w, maxHeight: Math.max(160, (size.h - top - 8) * zoom) })}
        data={filterAt!.data}
        onClose={() => closeFilter(!keyboardElsewhere())}
        onApply={(shown) => {
          dropFilter()
          focusGrid()
          void sheetOp({ op: 'filterBy', col: fcol, shown })
        }}
      />
    )
  }

  // Focus stays on the same field as the selection moves. Read the formatted result in
  // the grid, not the formula in the bar. A cell still being read isn't known to be blank.
  const address = (r: number, c: number) => `${colName(c)}${r + 1}`
  const rangeAddress = (g: Range) => (g.r0 === g.r1 && g.c0 === g.c1 ? address(g.r0, g.c0) : `${address(g.r0, g.c0)}:${address(g.r1, g.c1)}`)
  const selectionLabel = () => {
    if (many) return str.xlsx.rangesSelected(rects.length, rects.slice(0, 5).map(rangeAddress).join(', '), rects.length > 5, address(act.r, act.c))
    if (sel.whole === 'row') return rowLabel()
    if (sel.whole === 'col') return colLabel()
    if (!oneCell) return str.xlsx.cellRange(address(rect.r0, rect.c0), address(rect.r1, rect.c1))
    const text = store.row(sheet, act.r)?.find((cell) => cell[0] === act.c)?.[1] ?? detail?.value
    return [
      address(act.r, act.c),
      text || (detailReady && str.xlsx.cellBlank),
      detail?.formula && str.xlsx.cellFormula,
      filler && str.xlsx.cellFilled(address(filler.r, filler.c)),
      cmAt(act.r, act.c) && str.xlsx.cellComment,
      detail?.links?.length && str.xlsx.cellLink,
    ].filter(Boolean).join(', ')
  }
  const sheetName = meta.sheets[sheet]?.name ?? str.xlsx.sheets

  return (
    <>
      {/* data-shown: the cell whose content the bar shows, once it is read (what tests wait for) */}
      <div className="de-fx" data-shown={detailReady ? `${colName(sel.ac)}${sel.ar + 1}` : undefined}>
        <NameBox text={selectedName ?? (oneCell || many ? address(sel.ar, sel.ac) : `${address(rect.r0, rect.c0)}:${address(rect.r1, rect.c1)}`)} field={nameRef} follow={followBox} onGo={gotoText} onLeave={focusGrid} />
        {editable ? (
          <textarea
            ref={fxRef}
            className={filler ? 'de-fx-val de-fx-input de-fx-ghost' : 'de-fx-val de-fx-input'}
            value={fx}
            rows={1}
            wrap="off"
            spellCheck={false}
            // (what a locked cell holds can still be selected there, to be copied)
            readOnly={!edit && locked()}
            aria-label={str.xlsx.cellContent}
            onFocus={() => {
              end()
              // (a locked cell: said at the first key, not to one who clicks here to read or copy it)
              // (with something under way: the cell it leads to is the one edited, once it is there)
              if (!edit && waits()) {
                gather({ key: { key: 'F2', code: 'F2', shiftKey: false, ctrlKey: false, metaKey: false, altKey: false } })
                focusGrid()
              } else if (!edit && !locked()) void startEdit(undefined, true)
            }}
            onChange={(e) => onInput(e.target)}
            onSelect={(e) => readCaret(e.currentTarget)}
            onKeyDown={(e) => {
              if (!edit && !e.metaKey && !e.ctrlKey && (e.key.length === 1 || /^(Backspace|Delete|F2)$/.test(e.key))) refuseLocked()
              editKeys(e)
            }}
            onPaste={() => void (!edit && refuseLocked())}
            onScroll={(e) => {
              // one line shows at a time: the caret's, whole (the browser scrolls just enough to reveal the caret)
              const el = e.currentTarget
              const lh = parseFloat(getComputedStyle(el).lineHeight) || el.clientHeight
              const top = Math.round(el.scrollTop / lh) * lh
              if (Math.abs(top - el.scrollTop) >= 1) el.scrollTop = top
            }}
            onBlur={(e) => {
              if (hold.current) return
              // back to the first line for the next cell
              e.currentTarget.scrollTop = 0
              if (edit && (edit.bar || !own)) commit(undefined, undefined, e.relatedTarget)
            }}
          />
        ) : (
          <div className={filler ? 'de-fx-val de-fx-ghost' : 'de-fx-val'} title={fx}>
            {fx}
          </div>
        )}
        {offer}
        {edit && !inCell && assist && <div className="de-fassist-at" style={{ left: 88, top: 30 }}>{assist}</div>}
      </div>
      <div className="de-grid-zoom">
      <div
        ref={scrollRef}
        className="de-grid"
        data-rtl={s.rtl || undefined}
        style={zoom === 1 ? undefined : { width: `${100 / zoom}%`, height: `${100 / zoom}%`, transform: `scale(${zoom})` }}
        data-drop={editable || undefined}
        // (an Escape pressed before the keyboard went elsewhere arms nothing)
        onBlur={(e) => !e.currentTarget.contains(e.relatedTarget) && wayOut.arm(false)}
        role={editable ? undefined : 'group'}
        aria-label={editable ? undefined : `${sheetName}, ${selectionLabel()}`}
        aria-describedby={editable ? undefined : described}
        onScroll={onScrolled}
        tabIndex={0}
        onKeyDown={onKeyDown}
        onCopy={(e) => {
          if (gathering()) keepCopy(e, false)
          else if (!edit) copySel(e, false)
        }}
        onCut={(e) => {
          if (gathering()) keepCopy(e, true)
          else if (!edit && editable) {
            if (refuseAside()) e.preventDefault()
            else copySel(e, true)
          }
        }}
        onFocus={(e) => {
          // the grid itself (a click on its scroll bar) hands the keyboard to the hidden field that types into the cells
          if (e.target === e.currentTarget && editable && !edit) editRef.current?.focus({ preventScroll: true })
        }}
        onPaste={(e) => {
          if (edit || !editable) return
          e.preventDefault()
          if (refuseAside()) return
          // other programs may put only HTML on the clipboard (a table): its cells
          const html = e.clipboardData.getData('text/html')
          const text = e.clipboardData.getData('text/plain')
          const cells = text || (html ? htmlToTsv(html) : '')
          // (a picture or files, a picture copied in a browser with its <img>: an empty text would empty the selected cells)
          if (!cells && (!html || e.clipboardData.types.includes('Files'))) return
          const values = valuesKey.current && !html
          valuesKey.current = false
          if (gathering()) gather({ paste: cells, html, ...(values ? { values } : {}) })
          else if (values) pasteValues(cells)
          else pasteText(cells, html)
        }}
      >
        <div style={{ position: 'relative', width: Math.max(spacerW, size.w), height: Math.max(spacerH, size.h) }}>
          <div
            ref={viewRef}
            className="de-grid-view"
            style={{ width: size.w, height: size.h, ...(meta.baseFont as CSSProperties) }}
            onMouseDown={onMouseDown}
            onMouseMove={onMouseMove}
            onMouseLeave={() => resting.rest(null)}
            onContextMenu={(e) => {
              if (!editable) return
              e.preventDefault()
              // the Menu key, Shift+F10: the field that has the keyboard is parked in a corner. The menu is the active cell's
              const at = byKeyboard() ? undefined : { ...cellAt(e.clientX, e.clientY, e.currentTarget as HTMLElement), x: e.clientX, y: e.clientY }
              inOrder((grid) => grid.openMenu(at), at && 'place')
            }}
            onDoubleClick={(e) => {
              if (edit) return
              const el = e.target as HTMLElement
              // (its two presses wait their turn: so does the entry it opens)
              if (gathering()) return void (editable && !el.closest('[data-fill],[data-grip-col],[data-grip-row]') && gather({ key: { key: 'F2', code: 'F2', shiftKey: false, ctrlKey: false, metaKey: false, altKey: false } }))
              if (el.closest('[data-fill]')) {
                e.preventDefault()
                e.stopPropagation()
                void autoFill()
                return
              }
              const grip = el.closest('[data-grip-col],[data-grip-row]') as HTMLElement | null
              if (grip) void fitGrip(grip)
              else if (!isAside()) void startEdit()
            }}
          >
            {region('main', r0, r1, c0, c1, mainOx, mainOy, HW + fw, HH + fh, mainW, mainH)}
            {fr > 0 && region('top', rowAxis.skip, fr - 1, c0, c1, mainOx, 0, HW + fw, HH, mainW, fh)}
            {fc > 0 && region('left', r0, r1, colAxis.skip, fc - 1, 0, mainOy, HW, HH + fh, fw, mainH)}
            {fr > 0 && fc > 0 && region('tl', rowAxis.skip, fr - 1, colAxis.skip, fc - 1, 0, 0, HW, HH, fw, fh)}
            <div
              id={gridId}
              role="grid"
              aria-label={sheetName}
              aria-readonly={!editable}
              aria-multiselectable="true"
              aria-rowcount={s.done ? rowAxis.count + 1 : -1}
              aria-colcount={s.done ? colAxis.count + 1 : -1}
              style={{ height: '100%' }}
            >
              <div role="row" aria-rowindex={1}>
                {fc > 0 && colHeaders('chf', colAxis.skip, fc - 1, 0, HW, fw)}
                {colHeaders('ch', c0, c1, mainOx, HW + fw, mainW)}
              </div>
              {fr > 0 && rowHeaders('rhf', rowAxis.skip, fr - 1, 0, HH, fh)}
              {rowHeaders('rh', r0, r1, mainOy, HH + fh, mainH)}
            </div>
            {addOn && (
              <div className="de-addmode" role="status">
                {str.xlsx.addingRange}
              </div>
            )}
            {fr > 0 && <div className="de-freeze-h" style={{ left: 0, top: HH + fh - 1, width: size.w, height: 2 }} />}
            {fc > 0 && <div className="de-freeze-v" style={{ [start]: HW + fw - 1, top: 0, width: 2, height: size.h }} />}
            {(s.headings || MW > 0 || MH > 0) && <div className="de-corner" style={{ width: HW, height: HH }} />}
            {outlineLevels(outline.rows, 'rows', MH + Math.max(0, (headH - 13) / 2), (f) => fold('rows', f), str, true, start)}
            {outlineLevels(outline.cols, 'cols', MW + Math.max(0, (headW - 13) / 2), (f) => fold('cols', f), str, !outline.rows.size, start)}
            {editing && <div ref={rulerRef} className="de-cell-edit de-cell-ruler" style={meta.baseFont as CSSProperties} aria-hidden />}
            {editing && hlParts.length > 0 && (
              <div ref={hlRef} className="de-cell-edit de-cell-hl" style={edStyle} aria-hidden>
                {hlParts}
              </div>
            )}
            {/* The one text field of the grid, always there when the sheet can be edited: it is the cell editor while a cell is
                being edited, and else a hidden field that has the keyboard. Text typed, composed (IME), inserted (emoji picker,
                virtual keyboard) into it starts the edit of the selected cell, in this same field: a composition in progress
                is not cut when the editor opens. */}
            {editable && (
              <textarea
                ref={editRef}
                className={editing ? (hlParts.length ? 'de-cell-edit de-cell-edit-fx' : 'de-cell-edit') : 'de-cell-sink'}
                spellCheck={false}
                autoComplete="off"
                autoCapitalize="off"
                aria-label={editing ? str.xlsx.cell : selectionLabel()}
                aria-describedby={described}
                aria-controls={list ? `${gridId} ${listId}` : gridId}
                // no on-screen keyboard until a cell is being edited (it would open as the sheet does)
                inputMode={edit ? undefined : 'none'}
                value={editing ? edit.value : sinkText}
                onCompositionStart={() => (composing.current = true)}
                onCompositionEnd={(e) => {
                  composing.current = false
                  if (!gathering()) return
                  takeSink(e.currentTarget)
                  setPlayTick((n) => n + 1)
                }}
                style={editing ? edStyle : SINK_STYLE}
                onMouseDown={(e) => e.stopPropagation()}
                onChange={(e) => (edit ? onInput(e.target) : sinkStart(e.target, (e.nativeEvent as InputEvent).isComposing))}
                onSelect={(e) => readCaret(e.currentTarget)}
                onScroll={(e) => {
                  if (hlRef.current) hlRef.current.scrollTop = e.currentTarget.scrollTop
                }}
                onKeyDown={editKeys}
                // (the list of the cell is this field's: the value the arrows are on is said)
                aria-activedescendant={list && list.data?.values[list.idx] !== undefined ? `${listId}-${list.idx}` : undefined}
                onBlur={(e) => {
                  // (the keyboard gone to another field of the page: a row awaited is left to come)
                  if (e.relatedTarget && (e.relatedTarget as Element).matches('input, textarea, select')) end()
                  if (!edit || !inCell || hold.current) return
                  // moving into the formula bar keeps editing there
                  if (e.relatedTarget && e.relatedTarget === fxRef.current) return setEdit((p) => (p ? { ...p, bar: true, sync: 0 } : p))
                  commit(undefined, undefined, e.relatedTarget)
                }}
              />
            )}
            {listUi}
            {editing && assist && assistPos && (
              <div className="de-fassist-at" style={unzoomed(assistPos)}>
                {assist}
              </div>
            )}
            {linkCard}
            {promptCard}
            {noteCard}
            {notedThread && <NoteSaid id={noteId} thread={notedThread} />}
            {filterCard}
          </div>
        </div>
      </div>
      </div>
      {editable && (
        // (a button pressed while something typed waits for its turn takes its own after it)
        <div style={{ display: 'contents' }} onClickCapture={keepPress}>
        <XlsxToolbar
          css={activeCss}
          base={meta.baseFont as { fontFamily?: string; fontSize?: string | number }}
          format={meta.formats[styleOf(act.r, act.c)] ?? 'General'}
          shownNumber={() => {
            const cell = store.row(sheet, act.r)?.find((x) => x[0] === act.c)
            if (cell?.[3] !== 1) return ''
            const w = actM ? colAxis.pos(actM.c1 + 1) - colAxis.pos(actM.c0) : colAxis.size(act.c)
            const look = store.look(sheet, act.r, act.c)
            const css = (lookCss(styles[cell[2]], look) ?? {}) as Record<string, string | number>
            const taken = look?.icon && !look.hide ? ICON_ROOM : 0
            if (css.shrinkToFit && !css.textRotate) return look?.text ?? cell[1]
            const h = actM ? rowAxis.pos(actM.r1 + 1) - rowAxis.pos(actM.r0) : rowAxis.size(act.r)
            const text = fittedNumber(look?.text ?? cell[1], w - taken, h, css, meta.formats[cell[2]]).text
            // (the places are counted after a point)
            return store.signs ? text.replace(store.signs.decimal, '.') : text
          }}
          merged={merged}
          frozen={!!(s.frozen.rows || s.frozen.cols)}
          gridlines={s.gridLines}
          painter={!!painter}
          onToggle={toggle}
          onFormat={(p) => inOrder((grid) => grid.fmt(p), 'field')}
          canUndo={store.history.undo > 0}
          canRedo={store.history.redo > 0}
          onUndo={undo}
          onRedo={redo}
          onPaint={() => {
            if (painter) setPainter(null)
            else if (oneRange()) {
              let range = fmtRange()
              // (one merged cell is one cell: its own format is painted, not those of the cells it covers)
              const one = s.merges.find((m) => m.r0 === range.r0 && m.c0 === range.c0 && m.r1 === range.r1 && m.c1 === range.c1)
              if (one) range = { r0: one.r0, c0: one.c0, r1: one.r0, c1: one.c0 }
              const block = client.call('xlsx.formats', place(), range)
              // (one that cannot be read, too large say, is told of, and no brush is held)
              block.catch((e: Error) => {
                setPainter(null)
                setToast(e.message)
              })
              setPainter(block)
            }
            focusGrid()
          }}
          onMerge={merge}
          onFreeze={freeze}
          onGridlines={() => void sheetOp({ op: 'gridlines', show: !s.gridLines })}
          onFunc={(fn) => void (fn ? autoFn(fn) : startEdit('='))}
          onSort={sortBy}
          filtered={!!s.filter}
          onFilter={() => void toggleFilter()}
          onRows={rowsOp}
          noRows={!linesFor('row')}
          noColumns={!linesFor('col')}
          onFind={() => setFind((f) => ({ ...f, open: true, tick: f.tick + 1 }))}
          onValidation={() => void openRules()}
          onLink={() => void askLink()}
        />
        </div>
      )}
      {find.open && (
        <FindBar
          query={find.q}
          index={find.idx}
          count={found?.total ?? 0}
          more={!!found && !found.done}
          editable={editable}
          replace={find.replace}
          placeholder={str.xlsx.findPlaceholder}
          tick={find.tick}
          onQuery={(q) => setFind((f) => ({ ...f, q, idx: 0 }))}
          onNav={(d) => found?.total && gotoMatch((Math.min(find.idx, found.total - 1) + d + found.total) % found.total)}
          onFirst={() => gotoMatch(0)}
          onClose={() => {
            setFind((f) => ({ ...f, open: false }))
            focusGrid()
          }}
          onUndo={(again) => void step(again ? 'redo' : 'undo')}
          onReplace={async (text, all, back) => {
            const at = Math.min(find.idx, (found?.total ?? 0) - 1)
            // (all of them needs none held; one of them is asked for where it is not)
            const m = all ? undefined : await finder.current?.matchAt(at).catch(() => undefined)
            if (!all && !m) return
            void run(client.call('xlsx.replace', place(), find.q, text, { ...findOpts, shown: store.signs }, m && { r: m.r, c: m.c })).then((done) => {
              // (also from a match that is not replaced in, a result of a formula, or Replace would stay on it)
              if (done && m) void findOn(m, at, back).catch(() => {})
              if (done && all) {
                const { cells, left, long } = lastEdit.current?.replaced ?? { cells: 0, left: text.toLowerCase() === find.q.toLowerCase() ? 0 : found!.total, long: undefined }
                setToast([str.xlsx.replacedCells(cells), left && str.xlsx.replaceLeft(left), long && str.xlsx.replaceTooLong(long.slice(0, 3).join(', '), long.length - 3)].filter(Boolean).join(' '))
              }
            })
          }}
          options={
            <>
              {(
                [
                  ['matchCase', str.xlsx.matchCase],
                  ['whole', str.xlsx.entireCell],
                  ['formulas', str.xlsx.inFormulas],
                ] as const
              ).map(([k, label]) => (
                <label key={k} className="de-find-opt">
                  <input type="checkbox" checked={!!findOpts[k]} onChange={(e) => setFindOpts((o) => ({ ...o, [k]: e.target.checked }))} />
                  {label}
                </label>
              ))}
            </>
          }
        />
      )}
      {editable && ruleFor?.held.cells && (
        <ValidationDialog
          cells={ruleFor.held.cells.map(rangeAddress).join(', ')}
          had={ruleFor.had}
          follow={followBox}
          onClose={() => {
            letGo(ruleFor.held)
            setRuleFor(null)
            focusGrid()
          }}
          onApply={async (rule) => {
            const ops = stillThere(ruleFor.held)?.map((range): SheetOp => ({ op: 'validate', range, rule }))
            if (!ops) return void setToast(str.xlsx.cellsGone)
            refusedText.current = ''
            return (await (ops.length > 1 ? onEach(ops) : sheetOp(ops[0]))) ? undefined : refusedText.current
          }}
        />
      )}
      {editable && linkAsk && (
        <PromptDialog
          spec={linkAsk}
          onClose={() => {
            endLink()
            focusGrid()
          }}
        />
      )}
      {editable && headAsk && (
        <ConfirmDialog
          title={str.xlsx.sortHeadTitle(headAsk.row + 1)}
          message={str.xlsx.sortHeadNote(shortList(headAsk.says))}
          ok={str.xlsx.sortHeadKeep}
          onOk={() => void sortBy(headAsk.desc, 'keep')}
          other={{ label: str.xlsx.sortHeadSort, run: () => void sortBy(headAsk.desc, 'sort') }}
          onClose={() => {
            setHeadAsk(null)
            focusGrid()
          }}
        />
      )}
      {said && <Toast text={said} onDone={() => store.say(null)} />}
      {editable && ctx && <ContextMenu x={ctx.x} y={ctx.y} items={ctxItems()} onClose={() => setCtx(null)} />}
      {editable && formatting?.held.cells && formatting.held.sheet === sid && (
        <FormatCellsDialog
          format={formatting.format}
          rows={formatting.held.cells.some((g) => g.r1 > g.r0)}
          cols={formatting.held.cells.some((g) => g.c1 > g.c0)}
          sample={formatting.sample}
          date1904={!!meta.date1904}
          signs={store.signs}
          onOk={(patch) => {
            const ranges = formatting.held.cells
            if (ranges) fmtAt(ranges.length > 1 ? ranges : ranges[0], patch)
          }}
          onClose={() => {
            letGo(formatting.held)
            setFormatting(undefined)
          }}
        />
      )}
      {editable && fillMenu && fillTag && (
        <ContextMenu
          x={fillMenu.x}
          y={fillMenu.y}
          onClose={() => setFillMenu(null)}
          items={[
            { label: str.xlsx.fillCopyCells, icon: fillTag.mode === 'copy' ? 'check' : undefined, run: () => void refill('copy') },
            { label: str.xlsx.fillSeries, icon: fillTag.mode === 'series' ? 'check' : undefined, run: () => void refill('series') },
          ]}
        />
      )}
    </>
  )
}
