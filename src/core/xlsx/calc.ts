/**
 * Workbook recalculation: formula values are kept in the cell entries; after an edit
 * only the dependents (transitively) of the changed cells are re-evaluated.
 */
import {
  EvalSignal,
  evaluate,
  evaluateAreas,
  evaluateArray,
  evaluateDynamic,
  FormulaError,
  isVolatile,
  movedBy,
  readsAnywhere,
  readsOn,
  readsSheetOrder,
  namesIn,
  parseFormula,
  parseStructured,
  references,
  resolveStructured,
  spills,
  UnsupportedFormula,
  wholeColumns,
  type Ast,
  type CellProvider,
  type CellRef,
  type EvalContext,
  type RangeRef,
  type TableInfo,
  type Value,
  nameSheets,
} from './formula'
import { Cells, keep, work } from './formula/kept'
import { isoToSerial } from './formula/dates'
import { ofAnotherBook } from './formula/refs'
import { expandShared, formulaAt } from './structure'
import { saysNothing } from './layout'
import type { Merge } from './types'
import { filteredRow } from './filtered'
import { externalKnown } from './external'
import { MAX_CELL_TEXT } from './limits'
import { dataTableHeld, dataTablesOf, type DataTable } from './datatable'
import { colAt, ownRow, wrote, CLOCK, MAX_COL, MAX_ROWS, T_BOOL, T_DATE, T_EMPTY, T_ERR, T_NUM, T_SST, T_STR, type SheetData, type XlsxWorkbook } from './workbook'

type Id = string // `${sheet}:${key}`
/** rows `r0` to `r1` of a sheet */
type Span = { sheet: number; r0: number; r1: number }
/** a formula that is a total: it calls SUBTOTAL or AGGREGATE, the latter also as a file and a sheet hold it, `_xlfn.AGGREGATE` */
const SUBTOTAL = /(?:^|[^A-Za-z0-9_.])(?:SUBTOTAL|AGGREGATE)\s*\(/i
const AGGREGATE = /(?:^|[^A-Za-z0-9_.])_xlfn\.AGGREGATE\s*\(/i

const meets = (a: Merge, b: Merge) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0
const idOf = (sheet: number, key: number) => `${sheet}:${key}`
const at = (id: Id) => {
  const i = id.indexOf(':')
  return { sheet: Number(id.slice(0, i)), key: Number(id.slice(i + 1)) }
}

/** a range some formulas read, and those formulas (many read the same one: a table looked up from every row) */
interface RangeDep {
  r0: number
  c0: number
  r1: number
  c1: number
  deps: Set<Id>
}

/**
 * Ranges by the rows they cover, to find those holding a cell without looking at them all (a sheet may have one per
 * formula): `fine` by blocks of 128 rows for the ranges of few blocks, `coarse` by blocks of 16 384 for the others.
 */
interface RangeIndex {
  fine: Map<number, RangeDep[]>
  coarse: Map<number, RangeDep[]>
}

/** the ranges read of one sheet: those a few columns wide under each of their columns, the wide ones apart */
interface SheetRanges {
  byKey: Map<string, RangeDep>
  cols: Map<number, RangeIndex>
  wide: RangeIndex
}

const FINE = 7
const COARSE = 14
/** blocks of rows a range is listed under, at most (a whole column: 64 of the coarse ones) */
const MAX_BLOCKS = 64
/** columns a range is listed under each of, at most */
const NARROW = 16

const newIndex = (): RangeIndex => ({ fine: new Map(), coarse: new Map() })

function listRange(ix: RangeIndex, g: RangeDep) {
  const add = (m: Map<number, RangeDep[]>, b: number) => {
    const list = m.get(b)
    if (list) list.push(g)
    else m.set(b, [g])
  }
  // (a whole column has no last row: the block the rows past Excel's last are looked up in covers them)
  const last = g.r1 === Infinity ? MAX_ROWS - 1 : g.r1
  if (g.r1 !== Infinity && last >> FINE <= (g.r0 >> FINE) + MAX_BLOCKS - 1) for (let b = g.r0 >> FINE; b <= last >> FINE; b++) add(ix.fine, b)
  else for (let b = Math.min(g.r0 >> COARSE, MAX_BLOCKS - 1); b <= Math.min(last >> COARSE, MAX_BLOCKS - 1); b++) add(ix.coarse, b)
}

/** what a formula reads, as listed (to take it back when the formula changes) */
interface Reads {
  cells: Id[]
  ranges: RangeDep[]
}

/** who reads a cell: formulas listed under the cells and ranges they read */
class Readers {
  readonly cells = new Map<Id, Set<Id>>()
  /** by sheet read */
  readonly ranges = new Map<number, SheetRanges>()
  private listed = new Map<Id, Reads>()
  /** ranges no formula reads any more, still listed (dropped when they are many) */
  private idle = 0

  get empty(): boolean {
    return !this.listed.size
  }

  /** `dep` reads these cells of `sheet`, besides what it is listed under already */
  add(dep: Id, sheet: number, r0: number, c0: number, r1: number, c1: number) {
    let reads = this.listed.get(dep)
    if (!reads) this.listed.set(dep, (reads = { cells: [], ranges: [] }))
    if (r0 === r1 && c0 === c1) {
      const id = idOf(sheet, r0 * MAX_COL + c0)
      let set = this.cells.get(id)
      if (!set) this.cells.set(id, (set = new Set()))
      set.add(dep)
      reads.cells.push(id)
      return
    }
    let sr = this.ranges.get(sheet)
    if (!sr) this.ranges.set(sheet, (sr = { byKey: new Map(), cols: new Map(), wide: newIndex() }))
    const k = `${r0}:${c0}:${r1}:${c1}`
    let g = sr.byKey.get(k)
    if (!g) {
      g = { r0, c0, r1, c1, deps: new Set() }
      sr.byKey.set(k, g)
      listColumns(sr, g)
    } else if (!g.deps.size) this.idle--
    g.deps.add(dep)
    reads.ranges.push(g)
  }

  remove(dep: Id) {
    const was = this.listed.get(dep)
    if (!was) return
    this.listed.delete(dep)
    for (const c of was.cells) {
      const set = this.cells.get(c)
      if (set?.delete(dep) && !set.size) this.cells.delete(c)
    }
    for (const g of was.ranges) if (g.deps.delete(dep) && !g.deps.size) this.idle++
    if (this.idle > 8192) this.sweep()
  }

  /** lists the ranges anew without those no formula reads: many, where formulas change over and over, each with its own range */
  private sweep() {
    for (const [s, sr] of this.ranges) {
      const next: SheetRanges = { byKey: new Map(), cols: new Map(), wide: newIndex() }
      for (const [k, g] of sr.byKey) {
        if (!g.deps.size) continue
        next.byKey.set(k, g)
        listColumns(next, g)
      }
      this.ranges.set(s, next)
    }
    this.idle = 0
  }

  clear() {
    this.cells.clear()
    this.ranges.clear()
    this.listed.clear()
    this.idle = 0
  }
}

function listColumns(sr: SheetRanges, g: RangeDep) {
  if (g.c1 - g.c0 >= NARROW) return listRange(sr.wide, g)
  for (let c = g.c0; c <= g.c1; c++) {
    let ix = sr.cols.get(c)
    if (!ix) sr.cols.set(c, (ix = newIndex()))
    listRange(ix, g)
  }
}

/** ranges noted of a formula's askings that a new one is tried against */
const RECENT = 4

/**
 * A formula computed at every change asks for cells: noted with what it asked before, five numbers each (sheet, r0, c0,
 * r1, c1), as few as say it (a range asked whole and then read row by row, cells one after another).
 */
function note(asks: number[], s: number, r0: number, c0: number, r1: number, c1: number) {
  for (let i = asks.length - 5; i >= 0 && i >= asks.length - 5 * RECENT; i -= 5) {
    if (asks[i] !== s) continue
    const [a0, b0, a1, b1] = [asks[i + 1], asks[i + 2], asks[i + 3], asks[i + 4]]
    if (r0 >= a0 && r1 <= a1 && c0 >= b0 && c1 <= b1) return
    if (c0 === b0 && c1 === b1 && r0 >= a0 && r0 <= a1 + 1) {
      asks[i + 3] = Math.max(a1, r1)
      return
    }
    if (r0 === a0 && r1 === a1 && c0 >= b0 && c0 <= b1 + 1) {
      asks[i + 4] = Math.max(b1, c1)
      return
    }
  }
  asks.push(s, r0, c0, r1, c1)
}

/**
 * Formulas computing one another, nested: past this many the innermost is computed on its own first (see `settle`).
 * A chain of a few hundred would otherwise overflow the stack: a column where every row adds to the one above.
 */
const MAX_DEPTH = 48

/** open formulas up to which a range asked for is looked for among them one by one */
const FEW = 8

/** cells of an array formula followed one by one (dependents, order of computing): a larger array is taken as its first cell alone */
const MAX_FILL = 250_000

/** blocks wider than this are not kept (each of their columns is checked for what was stored since) */
const KEPT_COLS = 16
/** except for what takes them whole (a table looked up in, see `CellProvider.block`), up to this */
const WIDE_COLS = 256
/** rows from which a range that shares its start with others of other lengths is read once for all (`running`) */
const RUN_ROWS = 32
/**
 * The lengths asked of the ranges that start alike before they are read as one running range: it reads again what
 * the first of them did, and holds it, which pays only when many more follow.
 */
const RUN_LENGTHS = 8
/** what a run costs beyond its cells, in cells: what is made to hold them */
const RUN_COST = 128
/**
 * A run shorter than this serves few formulas for what it holds: such runs (one from every row of a column) have a
 * quarter of `KEPT_CELLS`, so that they do not multiply what a recalculation holds; a long one has all of it.
 */
const LONG_RUN = 4096
/** runs are listed by the blocks of 2^this rows they have taken cells of, to find those a value stored is in */
const RUN_BLOCK = 7
/** cells kept in all, at most (8 bytes each and more) */
const KEPT_CELLS = 4_000_000

/**
 * A formula being computed. Formulas that read one another (a circle) are found while they are computed, as the strong
 * components of what is read (Tarjan): `low` is the first formula still open that it reads, through others or not, and
 * one that reads an earlier one waits, computed but not stored, until that one is done and the circle is whole.
 */
interface Node {
  id: Id
  sheet: number
  key: number
  index: number
  low: number
  /** it reads itself */
  self: boolean
  /** in a circle being iterated: what it holds is the value of the round, which is what reading it gives */
  live: boolean
  /** the last row and column it fills: those of its own cell, but for an array */
  r1: number
  c1: number
  /** what a formula computed at every change has asked for (see `note`) */
  asks: number[] | undefined
  /** a dynamic array formula that gives several values: the cells it fills, or would fill */
  want: Merge | undefined
}

/** what a cell of a circle held before a pass computed it: row entry type and value */
export interface CircleCell {
  d: SheetData
  key: number
  f: string | undefined
  t: number
  v: unknown
}

/** cells by sheet and column: the rows holding one in order, and the formula each stands for, with a way past those done */
type Columns = Map<number, { cols: number[]; by: Map<number, { rows: number[]; ids: Id[]; next: number[] }> }>

/**
 * The work of iterating a circle (`calcPr iterate`), in cells read: each formula computed counts `FORMULA_COST` besides.
 * No round starts that would take it past this, so a change costs seconds at most whatever the file asks for.
 */
const ITERATION_WORK = 6_000_000
const FORMULA_COST = 5
/** rounds a circle of a shared workbook gets at most (Excel's default): its values must not follow from anything else */
const SHARED_ROUNDS = 100
/** circle cells named in the message */
const NAMED = 8

/** the formula `id` is too deep in the stack to compute now */
class Deep extends EvalSignal {
  /** the formulas given up on the way out, the innermost first */
  path: Id[] = []
  constructor(readonly id: Id) {
    super()
  }
}

/**
 * The formula reads a row that is not in memory (a sheet read from its file by pages). A signal, so that no IFERROR
 * takes it for an error of the data.
 */
class NotHeld extends EvalSignal {
  /** the formula that was being computed (the innermost one) */
  id?: string
  constructor(
    readonly sheet: number,
    readonly r0: number,
    readonly r1: number,
  ) {
    super('Row not in memory')
  }
}

/** a result of a what-if data table cannot be computed here (see `whatIf`) */
class NoTable extends EvalSignal {}

/**
 * The work a what-if data table may take, counted as `ITERATION_WORK` is, and that of all of a workbook: one past it
 * keeps the values it has. It is found from the formulas before the table is begun (see `light`); what cannot be seen
 * there (what an OFFSET reads, a formula begun again) may come to as much again.
 */
const TABLE_WORK = 1_500_000
const TABLES_WORK = 2 * TABLE_WORK
/** times one of them is computed for one change (its formula may read another one, computed after it) */
const TABLE_ROUNDS = 3

/** a running range met an error: it is read as it is, cell by cell, up to where the formula stops */
class Stop extends Error {}

/** the first rows of the ranges that start alike (`SUM(A$1:A7)` filled down), read once: it grows as longer ones ask */
interface Run {
  cells: Cells
  r0: number
  rows: number
  /** a cell already taken was stored in: what was read is not what the cells hold */
  stale: boolean
}

export class Calc {
  private asts = new Map<Id, Ast | null>()
  /** who reads what, by the references the formulas are written with */
  private reading = new Readers()
  /**
   * And by what those computed at every change asked for when last computed: only so is it known what INDIRECT and
   * OFFSET read. `askings` holds what each is listed under.
   */
  private hearing = new Readers()
  private askings = new Map<Id, number[]>()
  /**
   * Formulas computed anew at every change: what they read is only known when they run (INDIRECT, OFFSET), or what
   * they give changes by itself (NOW, RAND). As in Excel.
   */
  private volatile = new Set<Id>()
  /** the cells an array formula fills (other than its own) → the formula's cell: reading one waits for the formula */
  private filledBy = new Map<Id, Id>()
  /** formulas that read sheets by their order (3-D references, `SHEET`, `SHEETS`) */
  private ordered = new Set<Id>()
  /** the formulas open while computing, in the order they were met (see `Node`), and the one being computed */
  private found: Node[] = []
  private at: Node | undefined
  private met = 0
  /** of this pass: the members of spill circles computed again, those to compute in the next round, those settled */
  private restarted = new Set<Id>()
  private redo = new Map<Id, { sheet: number; key: number }>()
  private stopped = new Set<Id>()
  /** of this pass: there are dynamic array formulas, what they held before it, and whether its rounds ran out */
  private spilling = false
  private had = new Map<Id, boolean>()
  /** of this pass: the most cells each dynamic array formula has filled or would have (in a circle it reads 0 for the open ones, and wants less) */
  private wanted = new Map<Id, Merge>()
  private last = false
  /** what the change reaches, not counting what is only computed at every change: a circle among these is computed */
  private dirty = new Set<Id>()
  /** those computed at every change that it does not reach so far, and what reads them */
  private woken = new Set<Id>()
  /** the cells of the formulas to compute in this pass (made when a range is first asked for, see `due`) */
  private columns: Columns | undefined
  /** those of `dirty` (made when a range first asks, see `dirtyIn`) */
  private dirtyColumns: Map<number, Map<number, number[]>> | undefined
  /** by sheet and cell, the open formula whose cell it is, or that fills it */
  private openCells = new Map<number, Map<number, Node>>()
  /** by range, the first open formula with a cell in it, and how far `found` has been looked through */
  private seen = new Map<string, { first: Node | undefined; upTo: number }>()
  /** the formulas the action entered or rewrote (the editor says, see `takeCircles`) */
  entered = new Set<Id>()
  /** what the circles the action computed held before, for taking it back exactly (see `CircleCell`) */
  computed: CircleCell[] = []
  /** while an operation is taken back: what the circles it computed held, which they get again */
  givenBack: CircleCell[] | undefined
  /** single cells read while computing, and the iteration work of this pass (see `ITERATION_WORK`) */
  private singles = 0
  private spent = 0
  /**
   * The workbook is shared (a room): a circle starts from zero each time it is iterated, so that what it gives follows
   * from its inputs alone, the same in every copy, however often each computed it.
   */
  shared = false
  /** cells of the circles an action left without a value (they show 0, or are not computed in a room), for its message */
  private circle: { sheet: number; key: number }[] | undefined
  private uncomputed: { sheet: number; key: number }[] | undefined
  private names = new Map<string, number>()
  /** blocks of cells kept while a pass computes (`block`), those asked for once, and the cells they hold in all */
  private kept = new Map<string, { rows: Value[][]; at: number }>()
  private asked = new Set<string>()
  private keptCells = 0
  /** the wide blocks among them (by key), and the cells those and the runs hold, at most `KEPT_CELLS` too */
  private wide = new Set<string>()
  private wideCells = 0
  /** `KEPT_CELLS` (a test sets less) */
  private limit = KEPT_CELLS
  /** by sheet, first cell and last column: the last rows of the ranges asked so far, or the run */
  private runs = new Map<string, number[] | Run>()
  /** the runs by column (sheet * MAX_COL + column), then by block of rows: one is met only by what is stored near it */
  private running = new Map<number, Map<number, Run[]>>()
  /** a recalculation is on: nothing is kept outside one (an edit between two readings would not be noticed) */
  private passing = false
  /** the records chosen for the database functions of a recalculation (see `CellProvider.chosen`) */
  private chosen = new Map<string, Value[][]>()
  /** a clock of the values stored in this pass, and when one was last stored in a column (sheet * MAX_COL + column) */
  private clock = 0
  private stored = new Map<number, number>()
  private indexed = false
  /** whether the cells computed now are noted to be written again (`SheetData.revalued`): not those computed when a file is read */
  private track = true
  private depth = 0
  /**
   * The cells a dynamic array formula could not spill over (it shows #SPILL!), by sheet and by the formula's cell:
   * when one of them changes the formula is computed again.
   */
  private blockedAt = new Map<number, Map<number, Merge>>()
  /**
   * The formulas showing #SPILL! are not known by the cells they wait for (the index was built anew, a file was
   * just read): they are computed again at the next change, which finds those cells again.
   */
  private respill = true
  /** the merged cells of each sheet as they were when its formulas were computed last (each change of them makes a new list) */
  private mergedThen = new WeakMap<SheetData, Merge[]>()
  /** cells a spill filled or emptied: what reads them is computed (again) after the formulas of the pass */
  private spilt: { sheet: number; key: number }[] = []
  /** the defined names, parsed (null: text that is not a formula) */
  private nameAsts = new Map<string, Ast | null>()
  /** the names local to a sheet there are or were since the file was opened, each with its sheet (see `lost`) */
  private known = new Set<string>()
  /** those of them with relative parts, which move with the cell that uses the name */
  private relative = new Set<Ast>()

  constructor(private wb: XlsxWorkbook) {}

  /** the sheets changed (one loaded, added, moved, renamed, deleted) or formulas did under the index: it is built anew */
  invalidate(keepWaiting = false) {
    this.edition++
    this.indexed = false
    this.asts.clear()
    this.reading.clear()
    this.hearing.clear()
    this.askings.clear()
    this.volatile.clear()
    this.filledBy.clear()
    this.ordered.clear()
    this.names.clear()
    // (who waits for which cells is not in the file: after computing it all, kept, as the next change may need it)
    if (!keepWaiting) {
      this.blockedAt.clear()
      this.respill = true
    }
    this.forget()
  }

  /** the defined names or the tables changed: what the formulas read through them is looked up again */
  namesChanged() {
    this.nameAsts.clear()
    this.relative.clear()
    for (const [name, list] of this.wb.names) for (const d of list) if (d.local !== undefined) this.known.add(`${name} ${this.wb.sheets[d.local]?.name}`)
    if (this.indexed) this.invalidate()
  }

  /**
   * Whether the formula of a cell reads a name that was there and is not any more (one of a query's cells, cut to
   * another sheet): the value it has was computed here, and is none the file gave.
   */
  private lost(sheet: number, key: number): boolean {
    const a = this.ast(sheet, key)
    return !!a && namesIn(a).some((n) => {
      if (n.call || n.name.includes('[')) return false
      const on = n.sheet !== undefined ? this.sheetIndex(n.sheet, sheet) : sheet
      const of = this.wb.sheets[on]?.name
      const name = n.name.toLowerCase()
      // (a name of another workbook is none of these; one that is there and says nothing that reads is there)
      if (of === undefined || this.wb.names.get(name)?.some((d) => d.local === undefined || d.local === on)) return false
      return this.known.has(`${name} ${of}`)
    })
  }

  /**
   * Table `was` is `now`: it took rows or columns in, or gave them back. The formulas that read what changed are looked
   * up again, and returned to be computed with those the change wakes: those that read the table other than by their own
   * row, or by a column it got or lost, those in the rows it took or gave (their own row of it is there now, or gone),
   * and those in the cells of the columns. A formula that reads its own row in a row that stays is left as it is.
   */
  tableResized(was: TableInfo, now: TableInfo): { sheet: number; key: number }[] {
    this.index()
    const name = now.name.toLowerCase()
    const columns = (t: TableInfo) => t.columns.map((c) => c.toLowerCase())
    const [before, after] = [new Set(columns(was)), new Set(columns(now))]
    const changed = new Set([...before, ...after].filter((c) => !before.has(c) || !after.has(c)))
    const [r0, r1] = [Math.min(was.r1, now.r1), Math.max(was.r1, now.r1)]
    const [c0, c1] = [Math.min(was.c1, now.c1), Math.max(was.c1, now.c1)]
    // Most formulas of a large table read it by their own row alone, or not at all, and their text says so: only the
    // others are walked. (`rest`: the formula without its own-row references; a defined name may read the table too,
    // by itself or by another name.)
    const ownRef = new RegExp(`(?<![\\w.\\]])${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\[\\[#this row\\],\\[([^\\[\\]']*)\\]\\]`, 'g')
    const through = [...this.wb.names.keys()]
    const out: { sheet: number; key: number }[] = []
    let said: string | undefined
    let [own, other] = [false, false]
    for (const [sheet, d] of this.wb.sheetsData) {
      const on = this.wb.sheets[sheet]?.name === now.sheet
      for (const [key, f] of d.formulas) {
        // (the rows of a calculated column hold one text)
        if (f !== said) {
          said = f
          own = other = false
          const rest = f.toLowerCase().replace(ownRef, (_, column: string) => {
            if (changed.has(column)) other = true
            else own = true
            return '0'
          })
          other ||= rest.includes('[') || rest.includes(name) || through.some((n) => rest.includes(n))
        }
        if (!own && !other) continue
        const r = Math.floor(key / MAX_COL)
        const c = key % MAX_COL
        // (its own row is read from other sheets too; a column taken in holds its own cells only)
        const taken = (r > r0 && r <= r1) || (on && c > c0 && c <= c1 && r >= now.r0 && r <= r1)
        if (!other && !taken) continue
        const a = this.ast(sheet, key)
        const how = a ? this.readsTable(a, sheet, name, changed) : 0
        if (!how || (how === 1 && !taken)) continue
        this.formulaChanged(sheet, key, d.dynamic.has(key))
        out.push({ sheet, key })
      }
    }
    return out
  }

  /** how formula `a` reads table `name`: 0 not at all, 1 by its own row only, 2 more than that (or by a column of `changed`) */
  private readsTable(a: Ast, sheet: number, name: string, changed: Set<string>, depth = 0): 0 | 1 | 2 {
    let how: 0 | 1 | 2 = 0
    for (const n of namesIn(a)) {
      if (!n.call && n.sheet === undefined && n.name.includes('[')) {
        const s = parseStructured(n.name)
        if (!s || (s.table !== undefined && s.table.toLowerCase() !== name)) continue
        const own = s.thisRow && s.col0 !== undefined && ![s.col0, s.col1].some((c) => c !== undefined && changed.has(c.toLowerCase()))
        if (!own) return 2
        how = 1
        continue
      }
      if (ofAnotherBook(n.sheet)) continue
      const def = depth > 8 ? undefined : this.defined(n.name, n.sheet !== undefined ? this.sheetIndex(n.sheet, sheet) : sheet)
      if (def ? this.readsTable(def, sheet, name, changed, depth + 1) : !n.call && n.name.toLowerCase() === name) return 2
    }
    return how
  }

  /**
   * What a defined name stands for, for a formula on `sheet`: the name local to that sheet first, then the workbook's.
   * `key`: the formula's cell, which the relative parts move with (a file writes them as seen from A1).
   */
  private defined(name: string, sheet: number, key?: number): Ast | undefined {
    const list = this.wb.names.get(name.toLowerCase())
    if (!list) return undefined
    // (a name of the workbook may be written with a sheet before it too)
    const def = list.find((d) => d.local === sheet) ?? list.find((d) => d.local === undefined)
    if (!def) return undefined
    const id = `${def.local ?? -1}:${name.toLowerCase()}`
    let a = this.nameAsts.get(id)
    if (a === undefined) {
      // (the names a sheet's own name uses are that sheet's, wherever it is read from: written with it)
      const home = def.local === undefined ? undefined : this.wb.sheets[def.local]?.name
      const text = home === undefined ? def.text : nameSheets(def.text, home, this.wb.localNames(def.local!))
      try {
        a = parseFormula(text, undefined, this.wb.callable)
      } catch {
        // several areas (`S!$B$1,S!$B$2`) are a union, which only parses inside parentheses
        try {
          a = parseFormula(`(${text})`, undefined, this.wb.callable)
        } catch {
          a = null
        }
      }
      this.nameAsts.set(id, a)
      if (a && movedBy(a, 1, 1) !== a) this.relative.add(a)
    }
    if (!a) return undefined
    return key !== undefined && this.relative.has(a) ? movedBy(a, Math.floor(key / MAX_COL), key % MAX_COL) : a
  }

  /** a table by its name, or the one holding a cell */
  private table(name: string | undefined, sheet: number, r: number, c: number): TableInfo | undefined {
    if (name !== undefined) {
      const lc = name.toLowerCase()
      return this.wb.tables.find((t) => t.name.toLowerCase() === lc)
    }
    const on = this.wb.sheets[sheet]?.name
    return this.wb.tables.find((t) => t.sheet === on && r >= t.r0 && r <= t.r1 && c >= t.c0 && c <= t.c1)
  }

  /**
   * Every cell and range the formula at (sheet, key) reads: those it names, and those the defined names, tables and
   * structured references it uses stand for. `volatile` is set when one of them is computed at every change, `anywhere`
   * when one may read any sheet.
   */
  private refs(a: Ast, sheet: number, key: number, acc: { refs: (CellRef | RangeRef)[]; volatile: boolean; anywhere: boolean; ordered: boolean } = { refs: [], volatile: false, anywhere: false, ordered: false }, depth = 0, past = true) {
    if (isVolatile(a)) acc.volatile = true
    if (readsAnywhere(a)) acc.anywhere = true
    if (readsSheetOrder(a)) acc.ordered = true
    for (const ref of references(a)) acc.refs.push(ref)
    // (`past`: with the cells read past a range of results; not where only the size of what is named is asked for)
    for (const call of past ? readsOn(a) : []) {
      const more = this.readOn(call, sheet, key, depth)
      if (more) acc.refs.push(more)
    }
    if (depth > 8 || (!this.wb.names.size && !this.wb.tables.length)) return acc
    const r = Math.floor(key / MAX_COL)
    const c = key % MAX_COL
    for (const n of namesIn(a)) {
      if (!n.call && n.sheet === undefined && n.name.includes('[')) {
        const sr = parseStructured(n.name)
        const tb = sr && this.table(sr.table, sheet, r, c)
        const rg = sr && tb ? resolveStructured(sr, tb, r) : null
        if (tb && rg && rg !== 'row') acc.refs.push({ sheet: tb.sheet, ...rg })
        continue
      }
      if (ofAnotherBook(n.sheet)) continue
      const def = this.defined(n.name, n.sheet !== undefined ? this.sheetIndex(n.sheet, sheet) : sheet, key)
      if (def) this.refs(def, sheet, key, acc, depth + 1, past)
      else if (!n.call) {
        const tb = this.table(n.name, sheet, r, c)
        if (tb) acc.refs.push({ sheet: tb.sheet, r0: tb.r0 + tb.headers, c0: tb.c0, r1: Math.max(tb.r0 + tb.headers, tb.r1 - tb.totals), c1: tb.c1 })
      }
    }
    return acc
  }

  /** the cells a function reads whose range of results is shorter than the one it searches (see `readsOn`); none: it is not */
  private readOn({ name, searched, results }: ReturnType<typeof readsOn>[number], sheet: number, key: number, depth: number): RangeRef | undefined {
    if (depth > 8) return undefined
    const span = (x: Ast) => this.refs(x, sheet, key, undefined, depth + 1, false).refs.map((r) => ('r' in r ? { sheet: r.sheet, r0: r.r, c0: r.c, r1: r.r, c1: r.c } : r))
    const to = span(results)
    if (to.length !== 1) return undefined
    const [{ r0, c0, r1, c1 }] = to
    // (a list made of a range, 1/(A1:A9="x"), is as long as that)
    let [h, w] = searched.type === 'array' ? [searched.rows.length, searched.rows[0].length] : [1, 1]
    for (const r of span(searched)) [h, w] = [Math.max(h, r.r1 - r.r0 + 1), Math.max(w, r.c1 - r.c0 + 1)]
    if (name === 'LOOKUP') {
      const down = r1 > r0 || (c1 === c0 && h > 1)
      ;[h, w] = down ? [h * w, 1] : [1, h * w]
    }
    if (h <= r1 - r0 + 1 && w <= c1 - c0 + 1) return undefined
    return { sheet: to[0].sheet, r0, c0, r1: Math.min(MAX_ROWS - 1, Math.max(r1, r0 + h - 1)), c1: Math.min(MAX_COL - 1, Math.max(c1, c0 + w - 1)) }
  }

  /** the sheets a reference is on: its own, or each of a 3-D reference `First:Last` */
  private sheetsOf(name: string | undefined, self: number): number[] {
    const s = this.sheetIndex(name, self)
    if (s >= 0 || !name) return s >= 0 ? [s] : []
    const at = name.indexOf(':')
    if (at < 0) return []
    const a = this.sheetIndex(name.slice(0, at), -1)
    const b = this.sheetIndex(name.slice(at + 1), -1)
    if (a < 0 || b < 0) return []
    const out: number[] = []
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) out.push(i)
    return out
  }

  /** the cells the array formula at (sheet, key) fills, when it is one */
  private arrayAt(sheet: number, key: number) {
    const d = this.wb.sheetsData.get(sheet)
    const rg = d?.arrays.get(key)
    return rg && d!.formulas.has(key) ? rg : undefined
  }

  private sheetIndex(name: string | undefined, self: number): number {
    if (!name) return self
    let i = this.names.get(name)
    if (i === undefined) {
      const lc = name.toLowerCase()
      i = this.wb.sheets.findIndex((s) => s.name.toLowerCase() === lc)
      this.names.set(name, i)
    }
    return i
  }

  private ast(sheet: number, key: number): Ast | null {
    const id = idOf(sheet, key)
    let a = this.asts.get(id)
    if (a === undefined) {
      const f = this.wb.sheetsData.get(sheet)?.formulas.get(key)
      try {
        a = f ? parseFormula(f, undefined, this.wb.callable) : null
      } catch {
        a = null
      }
      this.asts.set(id, a)
    }
    return a
  }

  private index() {
    if (this.indexed) return
    this.indexed = true
    for (const [sheet, d] of this.wb.sheetsData) {
      // the cells of a shared formula each compute: they are given their own text
      expandShared(d)
      for (const key of d.formulas.keys()) this.addDeps(sheet, key)
    }
  }

  private addDeps(sheet: number, key: number) {
    const a = this.ast(sheet, key)
    if (!a) return
    const dep = idOf(sheet, key)
    const read = this.refs(a, sheet, key)
    for (const ref of read.refs) for (const s of this.sheetsOf(ref.sheet, sheet)) {
      if ('r' in ref) this.reading.add(dep, s, ref.r, ref.c, ref.r, ref.c)
      // (a whole column reaches the rows past Excel's last, which a sheet read from a large text file has)
      else this.reading.add(dep, s, ref.r0, ref.c0, wholeColumns(ref) ? Infinity : ref.r1, ref.c1)
    }
    if (read.volatile) this.volatile.add(dep)
    // (no sheet name holds a colon: this is `First:Last`)
    if (read.ordered || read.refs.some((r) => r.sheet?.includes(':'))) this.ordered.add(dep)
    const rg = this.arrayAt(sheet, key)
    // (an array over a sheet's worth of cells is not mapped: what reads its cells then reads them as they are)
    if (rg && (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) <= MAX_FILL) {
      for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) if (r * MAX_COL + c !== key) this.filledBy.set(idOf(sheet, r * MAX_COL + c), dep)
    }
  }

  /**
   * A formula was added / changed / removed at (sheet, key). `dynamic`: whether it is a dynamic array formula, when
   * that is known (a formula copied is what the one it was copied from is; one put back is what it was); left out,
   * the formula says (one typed: dynamic when it may give several values).
   */
  formulaChanged(sheet: number, key: number, dynamic?: boolean) {
    const d = this.wb.sheetsData.get(sheet)
    if (d) this.redefine(sheet, d, key, dynamic)
    this.edition++
    if (!this.indexed) return
    const id = idOf(sheet, key)
    this.asts.delete(id)
    this.volatile.delete(id)
    this.ordered.delete(id)
    this.reading.remove(id)
    this.hearing.remove(id)
    this.askings.delete(id)
    this.addDeps(sheet, key)
  }

  /**
   * The formula of a cell is another one (or gone): whether it is a dynamic array formula now. One that was and is
   * no more gives back the cells it filled.
   */
  private redefine(sheet: number, d: SheetData, key: number, dynamic?: boolean) {
    const f = d.formulas.get(key)
    const was = d.dynamic.has(key)
    let now = false
    // (an array formula entered over a range keeps its cells, whatever its text becomes)
    if (f !== undefined && (was || !d.arrays.has(key))) {
      if (dynamic !== undefined) now = dynamic
      else try {
        now = spills(parseFormula(f, undefined, this.wb.callable), (name, on) => ofAnotherBook(on) ? undefined : this.defined(name, on !== undefined ? this.sheetIndex(on, sheet) : sheet))
      } catch {
        now = false
      }
    }
    if (was && !now) this.unspill(sheet, d, key, undefined)
    this.letGo(sheet, key)
    if (now) d.dynamic.add(key)
    else d.dynamic.delete(key)
  }

  /**
   * The record of the cells a formula fills (`SheetData.arrays`) belongs to one of two things, and `dynamic` says
   * which: the spill of a dynamic array formula, whose cells hold its result, or an array formula entered over them,
   * whose cells are its own. Before a change writes such a formula anew, or puts an array where it is, the owner lets
   * the record go: a spill empties what it filled, so that what the change writes over those cells afterwards stays.
   */
  release(sheet: number, key: number) {
    const d = this.wb.sheetsData.get(sheet)
    if (!d) return
    if (d.dynamic.delete(key)) {
      this.letGo(sheet, key)
      return this.unspill(sheet, d, key, undefined)
    }
    const rg = d.arrays.get(key)
    if (!rg) return
    if ((rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) <= MAX_FILL) {
      for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) this.filledBy.delete(idOf(sheet, r * MAX_COL + c))
    }
    d.arrays.delete(key)
  }

  /** empties what the dynamic array formulas that reach into `range` have filled: they fill again at the next recalculation */
  unfill(sheet: number, range: Merge) {
    const d = this.wb.sheetsData.get(sheet)
    if (!d) return
    for (const key of d.dynamic) {
      const rg = d.arrays.get(key)
      if (rg && rg.r1 >= range.r0 && rg.r0 <= range.r1 && rg.c1 >= range.c0 && rg.c0 <= range.c1) this.unspill(sheet, d, key, undefined)
    }
  }

  /** empties the cells a dynamic array formula filled (not those of `keep`, not those holding a formula); they are noted in `spilt` */
  private unspill(sheet: number, d: SheetData, key: number, keep: Set<Id> | undefined) {
    const rg = d.arrays.get(key)
    if (!rg) return
    for (let r = rg.r0; r <= rg.r1; r++) {
      for (let c = rg.c0; c <= rg.c1; c++) {
        const k = r * MAX_COL + c
        if (k === key) continue
        const id = idOf(sheet, k)
        this.filledBy.delete(id)
        if (keep?.has(id) || d.formulas.has(k)) continue
        if (empty(d, k)) d.edited.add(k)
        this.spilt.push({ sheet, key: k })
      }
    }
    d.arrays.delete(key)
    d.edited.add(key)
  }

  /** the cell of the dynamic array formula that spilled the value a cell holds (not for the formula's own cell); undefined when none did */
  spillOwner(sheet: number, key: number): number | undefined {
    const d = this.wb.sheetsData.get(sheet)
    if (!d || !d.dynamic.size || d.formulas.has(key)) return undefined
    if (this.indexed) {
      const owner = this.filledBy.get(idOf(sheet, key))
      if (owner === undefined) return undefined
      const at = owner.indexOf(':')
      const k = Number(owner.slice(at + 1))
      return Number(owner.slice(0, at)) === sheet && d.dynamic.has(k) ? k : undefined
    }
    const r = Math.floor(key / MAX_COL)
    const c = key % MAX_COL
    for (const k of d.dynamic) {
      const rg = d.arrays.get(k)
      if (rg && r >= rg.r0 && r <= rg.r1 && c >= rg.c0 && c <= rg.c1) return k
    }
    return undefined
  }

  /**
   * The cells a formula names when read at cell (r, c) of `sheet`: the source of a list (a range, a defined name,
   * OFFSET, INDIRECT). Undefined when it gives no cells, or does not read.
   */
  cellsOf(sheet: number, text: string, r: number, c: number): { sheet: number; r0: number; c0: number; r1: number; c1: number } | undefined {
    const all = this.areasOf(sheet, text, r, c)
    return all?.length === 1 ? all[0] : undefined
  }

  /** the same where it may name several areas (`(A1:B9,D1:E9)`, a name for such a list): all of them */
  areasOf(sheet: number, text: string, r: number, c: number): { sheet: number; r0: number; c0: number; r1: number; c1: number }[] | undefined {
    const prev = this.cur
    this.cur = sheet
    // (a list's source is asked for once a cell of its rule: what it reads is kept until the next recalculation, or
    // the index is built anew, as every change of cells ends in one of them)
    this.passing = true
    try {
      const all = evaluateAreas(parseFormula(text, undefined, this.wb.callable), { provider: this.provider(new Set(), new Map()), sheet: this.wb.sheets[sheet]?.name, r, c })
      const areas = all?.map((g) => ({ ...g, sheet: this.sheetIndex(g.sheet, sheet) }))
      return areas?.every((g) => g.sheet >= 0) ? areas : undefined
    } catch {
      return undefined
    } finally {
      this.cur = prev
      this.passing = false
    }
  }

  /** whether a cell holds a value a dynamic array formula spilled there (not the formula's own cell) */
  spilledAt(sheet: number, key: number): boolean {
    return this.spillOwner(sheet, key) !== undefined
  }

  /** whether the formula of a cell is a dynamic array formula */
  isDynamic(sheet: number, key: number): boolean {
    return !!this.wb.sheetsData.get(sheet)?.dynamic.has(key)
  }

  /**
   * The dynamic array formulas a change disturbs: those with a changed cell among the cells they fill (written over:
   * the formula gives the others back and shows #SPILL! while the cell holds something), and those that could not
   * spill over a cell that changed. Returns the formulas to compute again, and the cells emptied on the way.
   */
  private disturbed(changed: { sheet: number; key: number }[], formulas: { sheet: number; key: number }[]): { sheet: number; key: number }[] {
    const out: { sheet: number; key: number }[] = []
    // (no dynamic array formula anywhere: nothing to look for, however many cells changed)
    if (!this.blockedAt.size && ![...this.wb.sheetsData.values()].some((d) => d.dynamic.size)) return out
    const cells = [...changed, ...formulas]
    const touched = new Set<Id>()
    for (const c of cells) touched.add(idOf(c.sheet, c.key))
    const done = new Set<Id>()
    for (const ch of cells) {
      const owner = this.filledBy.get(idOf(ch.sheet, ch.key))
      if (owner !== undefined && !done.has(owner)) {
        done.add(owner)
        const [s, k] = owner.split(':').map(Number)
        const d = this.wb.sheetsData.get(s)
        if (d?.dynamic.has(k)) {
          this.unspill(s, d, k, touched)
          out.push({ sheet: s, key: k })
        }
      }
    }
    out.push(...this.unblocked(cells))
    return out
  }

  /** the formulas showing #SPILL! that wait for one of the cells (they could not fill it): to compute again now that it changed */
  private unblocked(cells: { sheet: number; key: number }[]): { sheet: number; key: number }[] {
    const out: { sheet: number; key: number }[] = []
    if (!this.blockedAt.size || !cells.length) return out
    // by sheet: the cells changed, and the block of the sheet they are all in
    const by = new Map<number, { keys: Set<number>; r0: number; c0: number; r1: number; c1: number }>()
    for (const ch of cells) {
      if (!this.blockedAt.get(ch.sheet)?.size) continue
      const r = Math.floor(ch.key / MAX_COL)
      const c = ch.key % MAX_COL
      const b = by.get(ch.sheet)
      if (!b) by.set(ch.sheet, { keys: new Set([ch.key]), r0: r, c0: c, r1: r, c1: c })
      else {
        b.keys.add(ch.key)
        if (r < b.r0) b.r0 = r
        if (r > b.r1) b.r1 = r
        if (c < b.c0) b.c0 = c
        if (c > b.c1) b.c1 = c
      }
    }
    for (const [sheet, b] of by) {
      for (const [k, rg] of this.blockedAt.get(sheet)!) {
        if (rg.r1 < b.r0 || rg.r0 > b.r1 || rg.c1 < b.c0 || rg.c0 > b.c1) continue
        // the fewer of the two to go through: the cells it waits for, or the cells changed
        let hit = false
        if ((rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) <= b.keys.size) {
          for (let r = rg.r0; r <= rg.r1 && !hit; r++) for (let c = rg.c0; c <= rg.c1 && !hit; c++) hit = b.keys.has(r * MAX_COL + c)
        } else {
          for (const key of b.keys) {
            const r = Math.floor(key / MAX_COL)
            const c = key % MAX_COL
            if (r >= rg.r0 && r <= rg.r1 && c >= rg.c0 && c <= rg.c1) {
              hit = true
              break
            }
          }
        }
        if (hit) out.push({ sheet, key: k })
      }
    }
    return out.sort(inOrder)
  }

  /** whether cells of a sheet with dynamic array formulas were merged or unmerged since the last pass: one is needed */
  get remerged(): boolean {
    for (const d of this.wb.sheetsData.values()) if (d.dynamic.size && this.mergedThen.get(d) !== d.merges) return true
    return false
  }

  /**
   * The dynamic array formulas that fill, or wait for, cells merged or unmerged since they were computed: a merge is in
   * the way of a spill as a value is, but no cell of it need change. Asked of the lists themselves, at each pass, so that
   * it holds for whatever changes them: a merge, its Undo, a paste, an operation of somebody else.
   */
  private remergedOver(): { sheet: number; key: number }[] {
    const out: { sheet: number; key: number }[] = []
    for (const [sheet, d] of this.wb.sheetsData) {
      const was = this.mergedThen.get(d) ?? []
      if (was === d.merges) continue
      this.mergedThen.set(d, d.merges)
      if (!d.dynamic.size) continue
      const id = (m: Merge) => `${m.r0}:${m.c0}:${m.r1}:${m.c1}`
      const [had, have] = [new Set(was.map(id)), new Set(d.merges.map(id))]
      const areas = [...was.filter((m) => !have.has(id(m))), ...d.merges.filter((m) => !had.has(id(m)))]
      if (!areas.length) continue
      for (const key of d.dynamic) {
        const g = d.arrays.get(key) ?? this.blockedAt.get(sheet)?.get(key)
        if (g && areas.some((m) => m.r1 >= g.r0 && m.r0 <= g.r1 && m.c1 >= g.c0 && m.c0 <= g.c1)) out.push({ sheet, key })
      }
    }
    return out
  }

  /**
   * Whether a dynamic array formula cannot fill `want`: a cell there holds something that is not its own, a formula, or
   * is merged, or is a table's (no spill fits in a table, not even from its own cell over empty ones: Excel shows
   * #SPILL! too, and takes a file where one did for damaged).
   */
  private obstructed(sheet: number, d: SheetData, id: Id, key: number, want: Merge, prev: Merge | undefined): boolean {
    if (this.inTable(sheet, want)) return true
    for (const m of d.merges) if (m.r1 >= want.r0 && m.r0 <= want.r1 && m.c1 >= want.c0 && m.c0 <= want.c1) return true
    const others = this.filledBy.size > 0
    for (let r = want.r0; r <= want.r1; r++) {
      if (d.pages && !d.pages.has(r)) return true
      const base = r * MAX_COL
      if (d.formulas.size || others) {
        for (let c = want.c0; c <= want.c1; c++) {
          const k = base + c
          if (k === key) continue
          if (d.formulas.has(k)) return true
          if (others) {
            const owner = this.filledBy.get(idOf(sheet, k))
            if (owner !== undefined && owner !== id) return true
          }
        }
      }
      const row = d.rows[r]
      if (!row) continue
      const mine = !!prev && r >= prev.r0 && r <= prev.r1
      for (let i = colAt(row, want.c0); i < row.length && (row[i] as number) <= want.c1; i += 4) {
        const c = row[i] as number
        if (base + c === key) continue
        const t = row[i + 1]
        if (t === T_EMPTY || (t === T_STR && row[i + 2] === '')) continue
        // (what it filled the last time is its own)
        if (mine && c >= prev!.c0 && c <= prev!.c1) continue
        return true
      }
    }
    return false
  }

  /** whether a table has cells of `area` */
  private inTable(sheet: number, area: Merge): boolean {
    if (!this.wb.tables.length) return false
    const on = this.wb.sheets[sheet]?.name
    return this.wb.tables.some((t) => t.sheet === on && meets(t, area))
  }

  /**
   * Gives the values of a dynamic array formula to the cells next to it. When they do not fit (a cell in the way,
   * the edge of the sheet) the formula's cell shows #SPILL! and fills nothing. The cells it filled before and does
   * not now are emptied.
   */
  private spill(sheet: number, d: SheetData, key: number, data: Value[][]) {
    const r0 = Math.floor(key / MAX_COL)
    const c0 = key % MAX_COL
    const h = data.length
    const w = data[0].length
    const id = idOf(sheet, key)
    const prev = d.arrays.get(key)
    const want: Merge = { r0, c0, r1: r0 + h - 1, c1: c0 + w - 1 }
    const multi = h > 1 || w > 1
    const blocked = multi && (want.r1 >= MAX_ROWS || want.c1 >= MAX_COL || h * w > MAX_FILL || this.obstructed(sheet, d, id, key, want, prev))
    const next = multi && !blocked ? want : undefined
    if (multi) this.wanted.set(id, union(this.wanted.get(id), want)!)
    if (prev) {
      for (let r = prev.r0; r <= prev.r1; r++) {
        for (let c = prev.c0; c <= prev.c1; c++) {
          const k = r * MAX_COL + c
          if (k === key || (next && r <= next.r1 && c <= next.c1)) continue
          this.filledBy.delete(idOf(sheet, k))
          if (d.formulas.has(k)) continue
          if (empty(d, k)) {
            d.edited.add(k)
            this.touched(sheet, c, r)
          }
          this.spilt.push({ sheet, key: k })
        }
      }
    }
    store(d, key, blocked ? new FormulaError('#SPILL!') : data[0][0])
    this.noted(d, key)
    this.touched(sheet, c0, r0)
    if (next) {
      // (the sheet reaches as far as the cells filled: a whole column read, the rows shown and saved)
      if (next.r1 > d.maxRow) d.maxRow = next.r1
      if (next.c1 > d.maxCol) d.maxCol = next.c1
      for (let c = next.c0; c <= next.c1; c++) this.touched(sheet, c, next.r0, next.r1)
      for (let r = next.r0; r <= next.r1; r++) {
        for (let c = next.c0; c <= next.c1; c++) {
          const k = r * MAX_COL + c
          if (k === key) continue
          // A cell it did not fill before is another's to ask for now, whatever it holds: what read it is computed
          // again. One it filled already needs nothing: who reads it depends on this formula, and so is computed with
          // it and after it, however its value changes.
          const mine = !!prev && r <= prev.r1 && c <= prev.c1
          this.filledBy.set(idOf(sheet, k), id)
          store(d, k, data[r - r0][c - c0])
          if (!mine) this.spilt.push({ sheet, key: k })
          this.noted(d, k)
        }
      }
    }
    const same = prev ? !!next && prev.r1 === next.r1 && prev.c1 === next.c1 : !next
    if (!same) {
      if (next) d.arrays.set(key, next)
      else d.arrays.delete(key)
      // (the cells it fills are part of how the formula is written in the file)
      d.edited.add(key)
    }
    if (blocked) this.waitsFor(sheet, key, { r0, c0, r1: Math.min(want.r1, MAX_ROWS - 1), c1: Math.min(want.c1, MAX_COL - 1) })
    else this.blockedAt.get(sheet)?.delete(key)
  }

  private waitsFor(sheet: number, key: number, cells: Merge) {
    let waiting = this.blockedAt.get(sheet)
    if (!waiting) this.blockedAt.set(sheet, (waiting = new Map()))
    waiting.set(key, cells)
  }

  /**
   * The cells that those of these formulas showing 0 for a circle through their spill would fill: computed again, such a
   * formula may fill them after all, so what reads them (the circle's members) is computed with it.
   */
  private ownedBy(ids: Id[]): { sheet: number; key: number }[] {
    const out: { sheet: number; key: number }[] = []
    if (![...this.blockedAt.values()].some((m) => m.size)) return out
    for (const id of ids) {
      const { sheet, key } = at(id)
      const rg = this.blockedAt.get(sheet)?.get(key)
      const d = this.wb.sheetsData.get(sheet)
      if (!rg || !d || !zeroAt(d, key) || (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) > MAX_FILL) continue
      for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) if (r * MAX_COL + c !== key) out.push({ sheet, key: r * MAX_COL + c })
    }
    return out
  }

  /** a formula that waited for cells is no more: what read them as its own to fill is computed again */
  private letGo(sheet: number, key: number) {
    const rg = this.blockedAt.get(sheet)?.get(key)
    if (!rg) return
    this.blockedAt.get(sheet)!.delete(key)
    if ((rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) > MAX_FILL) return
    for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) if (r * MAX_COL + c !== key) this.spilt.push({ sheet, key: r * MAX_COL + c })
  }

  /** the value of a cell entry (its type and what it holds) as the formula engine sees it */
  private entryValue(t: number, v: unknown): Value {
    switch (t) {
      case T_NUM:
        return v as number
      case T_SST:
        return this.wb.sst[v as number] ?? ''
      case T_STR:
        return String(v)
      case T_BOOL:
        return !!v
      case T_ERR:
        return new FormulaError(String(v) as ConstructorParameters<typeof FormulaError>[0])
      case T_EMPTY:
        return null
      case T_DATE:
        // an ISO date is the number of its day (and time), as for a date typed in
        return isoToSerial(String(v), this.wb.date1904) ?? String(v)
      default:
        return String(v)
    }
  }

  /** current value of a cell as the formula engine sees it */
  private value(sheet: number, r: number, c: number): Value {
    const d = this.wb.sheetsData.get(sheet)
    // a row of a page not in memory (a sheet read from its file by pages): not a blank (see `evaluate`)
    if (d?.pages && !d.pages.has(r)) throw new NotHeld(sheet, r, r)
    const row = d?.rows[r]
    if (!row) return null
    const k = colAt(row, c)
    return k < row.length && row[k] === c ? this.entryValue(row[k + 1] as number, row[k + 2]) : null
  }

  /**
   * The formula being computed reads a cell of the open formula `o`: they are in a circle, or may be.
   */
  private meets(o: Node) {
    if (!this.at) return
    this.at.low = Math.min(this.at.low, o.low)
    if (o === this.at) this.at.self = true
  }

  /**
   * What reading cell (r, c) of `s`, a cell of the open formula `o`, gives: 0 until the circle is iterated, but alone
   * with iterative calculation what it holds, and in a round what the round has made it.
   */
  private holding(o: Node, s: number, r: number, c: number): Value {
    if (!o.live && (this.shared || !this.wb.iterate)) return 0
    const d = this.wb.sheetsData.get(s)
    const key = r * MAX_COL + c
    return d?.formulas.has(key) && !cached(d, key) ? 0 : this.value(s, r, c)
  }

  /**
   * A formula asks for cell (r, c) of `s`: the formula whose cell it is, or that fills it, is computed first if it has
   * yet to be, and the asker depends on it. Returns that formula while it is open.
   */
  private ask(s: number, r: number, c: number, pending: Set<Id>, open: Map<Id, Node>): Node | undefined {
    const own = idOf(s, r * MAX_COL + c)
    // a cell an array formula fills has its value once that formula is computed
    const id = this.filledBy.size ? (this.filledBy.get(own) ?? own) : own
    this.singles++
    if (this.at?.asks) this.asks(this.at.asks, s, r, c, r, c)
    let o = open.get(id)
    if (o || pending.has(id)) this.waitsOn(id)
    if (!o && pending.has(id)) {
      this.compute(id, pending, open)
      o = open.get(id)
    }
    if (this.at && this.woken.has(this.at.id) && (this.dirty.has(own) || this.dirty.has(id))) this.reached(this.at)
    if (o) this.meets(o)
    return o
  }

  /**
   * A formula asks for the cells of a range: every one of them, whatever they hold and however far the function gets
   * with them (an error ends its arithmetic, not the asking). Those to compute are computed, and the asker depends on
   * the open ones: it is in a circle with them. This and `ask` are where a formula comes to depend on another: what
   * then gives the values (the cells, a block kept, a running range) has no part in it, so who is in a circle follows
   * from the workbook alone. Returns whether a cell of the range is of an open formula.
   */
  private askRange(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, open: Map<Id, Node>): boolean {
    this.due(s, r0, c0, r1, c1, pending, open)
    const at = this.at
    if (at?.asks) this.asks(at.asks, s, r0, c0, r1, c1)
    if (at && this.woken.has(at.id) && !this.dirty.has(at.id) && this.dirtyIn(s, r0, c0, r1, c1)) this.reached(at)
    if (!this.found.length) return false
    const first = this.firstOpen(s, r0, c0, r1, c1, open)
    if (first && at) {
      this.waitsOn(first.id)
      at.low = Math.min(at.low, first.index)
      if (at.sheet === s) {
        const r = Math.floor(at.key / MAX_COL)
        const c = at.key % MAX_COL
        if (r <= r1 && at.r1 >= r0 && c <= c1 && at.c1 >= c0) at.self = true
      }
    }
    return !!first
  }

  /** notes what is asked for: what reaches the sheet's end reaches it still when the sheet has grown (a spill) */
  private asks(list: number[], s: number, r0: number, c0: number, r1: number, c1: number) {
    const d = this.wb.sheetsData.get(s)
    if (r1 >= (d?.maxRow ?? -1) && (r1 > r0 || !r0)) r1 = Infinity
    if (c1 >= (d?.maxCol ?? -1) && (c1 > c0 || !c0)) c1 = MAX_COL - 1
    note(list, s, r0, c0, r1, c1)
  }

  /** lists a formula computed at every change under what it asked for, in place of what it asked before */
  private listen(id: Id, asks: number[]) {
    const was = this.askings.get(id)
    if (was && was.length === asks.length && was.every((v, i) => v === asks[i])) return
    this.hearing.remove(id)
    this.askings.set(id, asks)
    for (let i = 0; i < asks.length; i += 5) this.hearing.add(id, asks[i], asks[i + 1], asks[i + 2], asks[i + 3], asks[i + 4])
  }

  /** computes the formulas with a cell in the range that have yet to be; each cell is gone past once in a pass */
  private due(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, open: Map<Id, Node>) {
    this.columns ??= this.columnsOf(pending)
    const sheet = this.columns.get(s)
    if (!sheet) return
    for (let at = lowerBound(sheet.cols, c0); at < sheet.cols.length && sheet.cols[at] <= c1; at++) {
      const { rows, ids, next } = sheet.by.get(sheet.cols[at])!
      const wanted = (i: number) => pending.has(ids[i]) && !open.has(ids[i])
      /** the first row from the `i`th on with a formula to compute */
      const from = (i: number) => {
        const passed: number[] = []
        while (i < rows.length) {
          let to = next[i]
          if (to === i) {
            if (wanted(i)) break
            to = i + 1
          }
          passed.push(i)
          i = to
        }
        for (const p of passed) next[p] = i
        return i
      }
      for (let i = from(lowerBound(rows, r0)); i < rows.length && rows[i] <= r1; i = from(i + 1)) {
        this.waitsOn(ids[i])
        this.compute(ids[i], pending, open)
        const o = open.get(ids[i])
        if (o && this.at) this.at.low = Math.min(this.at.low, o.low)
      }
    }
  }

  /** the cells the formulas of `ids` are in, and those their arrays fill, by sheet and column */
  private cellsByColumn(ids: Iterable<Id>, add: (sheet: number, r: number, c: number, id: Id) => void) {
    for (const id of ids) {
      const at = id.indexOf(':')
      const s = Number(id.slice(0, at))
      const key = Number(id.slice(at + 1))
      const r = Math.floor(key / MAX_COL)
      const c = key % MAX_COL
      add(s, r, c, id)
      const d = this.wb.sheetsData.get(s)
      const rg = d?.formulas.has(key) ? d.arrays.get(key) : undefined
      if (!rg || (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) > MAX_FILL) continue
      for (let ar = rg.r0; ar <= rg.r1; ar++) {
        for (let ac = rg.c0; ac <= rg.c1; ac++) if ((ar !== r || ac !== c) && !d!.formulas.has(ar * MAX_COL + ac)) add(s, ar, ac, id)
      }
    }
  }

  private columnsOf(pending: Set<Id>): Columns {
    const cells = new Map<number, Map<number, [number, Id][]>>()
    this.cellsByColumn(pending, (s, r, c, id) => {
      let sheet = cells.get(s)
      if (!sheet) cells.set(s, (sheet = new Map()))
      const col = sheet.get(c)
      if (col) col.push([r, id])
      else sheet.set(c, [[r, id]])
    })
    const out: Columns = new Map()
    for (const [s, sheet] of cells) {
      const by = new Map<number, { rows: number[]; ids: Id[]; next: number[] }>()
      for (const [c, list] of sheet) {
        list.sort((a, b) => a[0] - b[0])
        by.set(c, { rows: list.map((x) => x[0]), ids: list.map((x) => x[1]), next: list.map((_, i) => i) })
      }
      out.set(s, { cols: [...by.keys()].sort((a, b) => a - b), by })
    }
    return out
  }

  /**
   * The open formula met first that has a cell in the range: the one that says how far back the circle of who asks
   * reaches. Formulas are closed from the last met back, so it stays the answer while it is open, and only those met
   * since the last asking are looked at.
   */
  private firstOpen(s: number, r0: number, c0: number, r1: number, c1: number, open: Map<Id, Node>): Node | undefined {
    const has = (n: Node) => {
      if (n.sheet !== s) return false
      const r = Math.floor(n.key / MAX_COL)
      const c = n.key % MAX_COL
      return r <= r1 && n.r1 >= r0 && c <= c1 && n.c1 >= c0
    }
    // (a few, as where nothing is nested deep: looked at each time, which costs less than keeping the answer)
    if (this.found.length <= FEW) return this.found.find(has)
    const range = `${s}:${r0}:${c0}:${r1}:${c1}`
    let kept = this.seen.get(range)
    if (!kept) this.seen.set(range, (kept = { first: undefined, upTo: 0 }))
    if (kept.first) {
      if (open.get(kept.first.id) === kept.first) return kept.first
      kept.first = undefined
    }
    let lo = 0
    for (let hi = this.found.length; lo < hi; ) {
      const mid = (lo + hi) >> 1
      if (this.found[mid].index <= kept.upTo) lo = mid + 1
      else hi = mid
    }
    for (let i = lo; i < this.found.length; i++) {
      const n = this.found[i]
      kept.upTo = n.index
      if (has(n)) return (kept.first = n)
    }
    return undefined
  }

  /** a formula computed at every change (INDIRECT…) is reached by this one: what it asks for is */
  private reached(at: Node) {
    if (this.dirty.has(at.id)) return
    this.dirty.add(at.id)
    if (!this.dirtyColumns) return
    this.cellsByColumn([at.id], (s, r, c) => {
      const rows = this.dirtyColumns!.get(s)?.get(c)
      if (rows) rows.splice(lowerBound(rows, r), 0, r)
      else {
        let sheet = this.dirtyColumns!.get(s)
        if (!sheet) this.dirtyColumns!.set(s, (sheet = new Map()))
        sheet.set(c, [r])
      }
    })
  }

  /** whether the change reaches a formula being computed: all of them where none is computed at every change (`dirty` is not filled then) */
  private isDirty(id: Id): boolean {
    return !this.volatile.size || this.dirty.has(id)
  }

  /** whether the change reaches a cell of the range */
  private dirtyIn(s: number, r0: number, c0: number, r1: number, c1: number): boolean {
    if (!this.dirtyColumns) {
      const columns: Map<number, Map<number, number[]>> = new Map()
      this.cellsByColumn(this.dirty, (s, r, c) => {
        let sheet = columns.get(s)
        if (!sheet) columns.set(s, (sheet = new Map()))
        const rows = sheet.get(c)
        if (rows) rows.push(r)
        else sheet.set(c, [r])
      })
      for (const sheet of columns.values()) for (const rows of sheet.values()) rows.sort((a, b) => a - b)
      this.dirtyColumns = columns
    }
    for (const [c, rows] of this.dirtyColumns.get(s) ?? []) {
      if (c < c0 || c > c1) continue
      const i = lowerBound(rows, r0)
      if (i < rows.length && rows[i] <= r1) return true
    }
    return false
  }

  /**
   * The cells of a block, as `provider.value` gives them one by one, without what that costs per cell (an id made
   * for each, the row searched from its start): a sum down a column of 10 000 rows, in each of 10 000 rows, is fifty
   * million of them.
   */
  private read(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, open: Map<Id, Node>, cb: (v: Value, i: number, j: number) => void) {
    const opened = this.askRange(s, r0, c0, r1, c1, pending, open) ? this.openCells.get(s) : undefined
    const d = this.wb.sheetsData.get(s)
    work.read += (r1 - r0 + 1) * (c1 - c0 + 1)
    for (let r = r0; r <= r1; r++) {
      if (d?.pages && !d.pages.has(r)) throw new NotHeld(s, r0, r1)
      const row = d?.rows[r]
      let k = row ? colAt(row, c0) : 0
      const base = r * MAX_COL
      for (let c = c0; c <= c1; c++) {
        let v: Value = null
        if (row && k < row.length && row[k] === c) {
          v = this.entryValue(row[k + 1] as number, row[k + 2])
          k += 4
        }
        const o = opened?.get(base + c)
        cb(o ? this.holding(o, s, r, c) : v, r - r0, c - c0)
      }
    }
  }

  /**
   * A cell was computed: it is written again when the workbook is saved (`SheetData.revalued`), whether its value is
   * another or the one it had. Which cells an edit has computed again is the cells that read what it changed, whatever
   * else was edited before it; which of them got another value is not: of two edits made at once to two cells one
   * formula reads (`MIN(B1,C1)`), the copy that applied one first may see the value change and change back where the
   * other sees it stay. Marked by its value, the cell was then written again by one copy (in this engine's spelling of
   * the number) and left as the file has it by the other (in Excel's: 17 digits), the same value in other bytes. So is
   * it for a pending edit that is rolled back: a collaborator's edit applied on top of it computed the cell too, and
   * the mark is its own.
   */
  private noted(d: SheetData, key: number) {
    if (this.track) d.revalued.add(key)
  }

  /** see `CellProvider.block`: kept from the second time a block is asked for, while nothing is stored in its columns */
  private block(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, open: Map<Id, Node>, whole: boolean): Value[][] | undefined {
    const wide = c1 - c0 >= KEPT_COLS
    if (!this.passing || (wide && (!whole || c1 - c0 >= WIDE_COLS))) return undefined
    // (before anything kept is given: see `askRange`)
    this.askRange(s, r0, c0, r1, c1, pending, open)
    const key = `${s}:${r0}:${c0}:${r1}:${c1}`
    const cells = (r1 - r0 + 1) * (c1 - c0 + 1)
    const hit = this.kept.get(key)
    if (hit) {
      let fresh = true
      for (let c = c0; c <= c1 && fresh; c++) fresh = (this.stored.get(s * MAX_COL + c) ?? 0) <= hit.at
      if (fresh) return hit.rows
      this.kept.delete(key)
      if (wide) this.wideCells -= cells
      else this.keptCells -= cells
    }
    // (a block asked for once is not kept: a running total has one of its own per row)
    if (!this.asked.has(key)) {
      this.asked.add(key)
      return undefined
    }
    if ((wide ? this.wideCells : this.keptCells) + cells > this.limit) return undefined
    const at = this.clock
    const rows: Value[][] = []
    const last = c1 - c0
    let row: Value[] = []
    this.read(s, r0, c0, r1, c1, pending, open, (v, _i, j) => {
      row.push(v)
      if (j === last) {
        rows.push(row)
        row = []
      }
    })
    if (wide) {
      // (a wide block is kept only when nothing was stored in it on the way: it is what reading it again gives)
      for (let c = c0; c <= c1; c++) if ((this.stored.get(s * MAX_COL + c) ?? 0) > at) return rows
      this.wide.add(key)
      this.wideCells += cells
    } else this.keptCells += cells
    work.charged = Math.max(work.charged, this.wideCells)
    keep(rows)
    this.kept.set(key, { rows, at: this.clock })
    return rows
  }

  /** a value was stored in column `c` of `sheet`, rows `r0` to `r1`: what was kept of those cells is stale */
  private touched(sheet: number, c: number, r0: number, r1 = r0) {
    const col = sheet * MAX_COL + c
    this.stored.set(col, ++this.clock)
    const blocks = this.running.get(col)
    if (!blocks) return
    for (let b = r0 >> RUN_BLOCK; b <= r1 >> RUN_BLOCK; b++) {
      for (const run of blocks.get(b) ?? []) {
        work.met++
        if (r1 >= run.r0 && r0 < run.r0 + run.rows) run.stale = true
      }
    }
  }

  private forget() {
    this.kept.clear()
    this.asked.clear()
    this.stored.clear()
    this.keptCells = 0
    this.forgetRead()
  }

  /** the runs and wide blocks: what stands for reading the cells again, which cells to be computed anew end */
  private forgetRead() {
    for (const key of this.wide) this.kept.delete(key)
    this.wide.clear()
    this.runs.clear()
    this.running.clear()
    this.chosen.clear()
    this.wideCells = 0
  }

  /** `run` has taken cells of a block of rows: a value stored there is to find it (see `touched`) */
  private list(s: number, c0: number, c1: number, block: number, run: Run) {
    for (let c = c0; c <= c1; c++) {
      let blocks = this.running.get(s * MAX_COL + c)
      if (!blocks) this.running.set(s * MAX_COL + c, (blocks = new Map()))
      const runs = blocks.get(block)
      if (runs) runs.push(run)
      else blocks.set(block, [run])
    }
  }

  /** a run that is read anew: the old one is let go */
  private unlist(s: number, c0: number, c1: number, was: Run) {
    this.wideCells -= was.rows * (c1 - c0 + 1) + RUN_COST
    for (let c = c0; c <= c1; c++) {
      const blocks = this.running.get(s * MAX_COL + c)
      for (let b = was.r0 >> RUN_BLOCK; b <= (was.r0 + was.rows - 1) >> RUN_BLOCK; b++) {
        const runs = blocks?.get(b)
        const at = runs?.indexOf(was) ?? -1
        if (at >= 0) runs!.splice(at, 1)
      }
    }
  }

  /** the cells that may be held, the wide blocks and the runs together, when a run of `cells` cells takes more */
  private allowance(cells: number): number {
    return cells < LONG_RUN ? this.limit / 4 : this.limit
  }

  /** see `CellProvider.running` */
  private run(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, open: Map<Id, Node>): Cells | undefined {
    const h = r1 - r0 + 1
    const w = c1 - c0 + 1
    if (!this.passing || h < RUN_ROWS || w > KEPT_COLS) return undefined
    this.askRange(s, r0, c0, r1, c1, pending, open)
    // a range asked for before is a block to keep, not a longer or shorter one of a run (see `block`)
    const range = `${s}:${r0}:${c0}:${r1}:${c1}`
    if (this.asked.has(range)) return undefined
    const key = `${s}:${r0}:${c0}:${c1}`
    let run = this.runs.get(key)
    // (a few lengths asked so far: ranges of their own, not running ones)
    if (run === undefined) this.runs.set(key, (run = []))
    if (Array.isArray(run)) {
      if (run.includes(r1)) return undefined
      if (run.length < RUN_LENGTHS - 1) {
        run.push(r1)
        return undefined
      }
    }
    if (Array.isArray(run) || run.stale) {
      const was = Array.isArray(run) ? undefined : run
      // (no run that could not hold the range: its cells would be read for nothing)
      if (this.wideCells + RUN_COST + h * w > this.allowance(h * w)) return undefined
      this.wideCells += RUN_COST
      work.runs++
      run = { cells: new Cells([], w, true), r0, rows: 0, stale: false }
      this.runs.set(key, run)
      if (was) this.unlist(s, c0, c1, was)
    }
    // (asked for from here on, as by the one reading `block` leaves to `read`: one of the cells read may ask for it)
    this.asked.add(range)
    while (run.rows < h) {
      if (this.wideCells + w > this.allowance((run.rows + 1) * w)) return this.unasked(range)
      const r = r0 + run.rows
      const row: Value[] = []
      try {
        this.read(s, r, c0, r, c1, pending, open, (v) => {
          if (v instanceof FormulaError) throw new Stop()
          row.push(v)
        })
      } catch (e) {
        if (e instanceof Stop) return this.unasked(range)
        throw e
      }
      if (run.stale) return this.unasked(range)
      // (computing a cell of the row may have taken the run further already)
      if (run.r0 + run.rows === r) {
        for (const v of row) run.cells.list.push(v)
        work.listed += w
        if (!run.rows || r % (1 << RUN_BLOCK) === 0) this.list(s, c0, c1, r >> RUN_BLOCK, run)
        run.rows++
        this.wideCells += w
        work.charged = Math.max(work.charged, this.wideCells)
      }
    }
    work.served++
    return run.cells
  }

  /** a run did not serve a range after all: `block` is asked for it next, as for the first time */
  private unasked(range: string): undefined {
    this.asked.delete(range)
  }

  private provider(pending: Set<Id>, open: Map<Id, Node>): CellProvider {
    return {
      value: (sheetName, r, c) => {
        const s = this.sheetIndex(sheetName, this.cur)
        if (s < 0) {
          const other = this.external(sheetName)
          return other ? (other.cells.get(r * MAX_COL + c) ?? null) : new FormulaError('#REF!')
        }
        const o = this.ask(s, r, c, pending, open)
        return o ? this.holding(o, s, r, c) : this.value(s, r, c)
      },
      read: (sheetName, r0, c0, r1, c1, cb) => {
        const s = this.sheetIndex(sheetName, this.cur)
        if (s >= 0) return this.read(s, r0, c0, r1, c1, pending, open, cb)
        const other = this.external(sheetName)
        const err = new FormulaError('#REF!')
        for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) cb(other ? (other.cells.get(r * MAX_COL + c) ?? null) : err, r - r0, c - c0)
      },
      ask: (sheetName, r0, c0, r1, c1) => {
        const s = this.sheetIndex(sheetName, this.cur)
        if (s >= 0) this.askRange(s, r0, c0, r1, c1, pending, open)
      },
      block: (sheetName, r0, c0, r1, c1, whole) => {
        const s = this.sheetIndex(sheetName, this.cur)
        return s < 0 ? undefined : this.block(s, r0, c0, r1, c1, pending, open, !!whole)
      },
      running: (sheetName, r0, c0, r1, c1) => {
        const s = this.sheetIndex(sheetName, this.cur)
        return s < 0 ? undefined : this.run(s, r0, c0, r1, c1, pending, open)
      },
      bounds: (sheetName) => {
        const other = this.external(sheetName)
        if (other) return { rows: other.rows, cols: other.cols }
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        return { rows: (d?.maxRow ?? -1) + 1, cols: (d?.maxCol ?? -1) + 1 }
      },
      hasSheet: (name) => this.sheetIndex(name, -1) >= 0,
      date1904: this.wb.date1904,
      dayFirst: this.wb.dayFirst,
      sheetNames: () => this.wb.sheets.map((s) => s.name),
      formula: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        return d ? formulaAt(d, r * MAX_COL + c) : undefined
      },
      parsed: (sheetName, r, c) => {
        const s = this.sheetIndex(sheetName, this.cur)
        const d = this.wb.sheetsData.get(s)
        const key = r * MAX_COL + c
        const ast = d?.formulas.has(key) ? this.ast(s, key) : null
        return ast ? { ast, legacy: !d!.dynamic.has(key) && !this.arrayAt(s, key) } : undefined
      },
      chosen: () => (this.passing ? this.chosen : undefined),
      formulaHidden: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        return !!d && this.wb.hides(d, r * MAX_COL + c)
      },
      name: (name, sheetName, _local, r, c) => this.defined(name, this.sheetIndex(sheetName, this.cur), r === undefined ? undefined : r * MAX_COL + c!),
      // (the workbook's own name, not one of another sheet, was declared and could not be read)
      elsewhere: (name, on) => {
        const lc = name.toLowerCase()
        const here = this.sheetIndex(on, this.cur)
        return this.wb.macros || this.wb.converted || this.wb.skippedNames.has(lc) || !!this.wb.names.get(lc)?.some((d) => d.local === undefined || d.local === here)
      },
      external: (name, r0, c0, r1, c1) => externalKnown(this.wb.externals.get(name.toLowerCase()), r0, c0, r1, c1),
      table: (name, sheetName, r, c) => this.table(name, this.sheetIndex(sheetName, this.cur), r, c),
      rowHidden: (sheetName, r, filtered) => {
        const s = this.sheetIndex(sheetName, this.cur)
        const d = this.wb.sheetsData.get(s)
        if (!d?.rowHidden(r)) return false
        if (!filtered) return true
        return filteredRow(this.wb.filters(s), r, true)
      },
      spill: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        const key = r * MAX_COL + c
        return d?.dynamic.has(key) ? d.arrays.get(key) : undefined
      },
      pivot: (sheetName, r, c) => {
        const on = this.wb.sheets[this.sheetIndex(sheetName, this.cur)]?.name
        return this.wb.pivots.find((p) => p.sheet === on && r >= p.r0 && r <= p.r1 && c >= p.c0 && c <= p.c1)
      },
      isSubtotal: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        if (!d?.formulas.size) return false
        const key = r * MAX_COL + c
        const f = formulaAt(d, key)
        if (f === undefined) return false
        if (SUBTOTAL.test(f)) return true
        // (a formula that gives a list, as FILTER(…, … > AGGREGATE(…)), is no total: its cells are added like any others)
        const over = d.arrays.get(key)
        return AGGREGATE.test(f) && !d.dynamic.has(key) && !(over && (over.r1 > over.r0 || over.c1 > over.c0))
      },
      cellInfo: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        const row = d?.rows[r]
        const k = row ? colAt(row, c) : 0
        const xf = this.wb.styles.xfs[row && k < row.length && row[k] === c ? (row[k + 3] as number) : 0]
        // (not an element that says a text to measure and nothing else: that column has no width of its own)
        const col = d?.colInfo.find((ci) => c >= ci.min && c <= ci.max && !saysNothing(ci, d.defaultColW))
        return { format: xf?.numFmt, align: xf?.hAlign, locked: xf?.locked, width: col ? col.w / this.wb.styles.digit : undefined }
      },
    }
  }

  private cur = 0

  /**
   * The sheets `a` reads at a cell, that of the cell included: all of them when it calls a function that may read any
   * (INDIRECT).
   */
  sheetsRead(sheet: number, key: number, a: Ast): number[] {
    const { refs, anywhere } = this.refs(a, sheet, key)
    if (anywhere) return this.wb.sheets.map((s) => s.index)
    return [...new Set([sheet, ...refs.flatMap((r) => this.sheetsOf(r.sheet, sheet))])]
  }

  /**
   * What `a`, a part of the formula of a cell, gives there over the values the cells hold now (undefined: it calls a
   * function there is not here). `rows`: rows it reads that are not in memory.
   */
  partOf(sheet: number, key: number, a: Ast): { value?: Value; rows?: { sheet: number; r0: number; r1: number } } {
    const d = this.wb.sheetsData.get(sheet)
    if (!d) return {}
    const prev = this.cur
    this.cur = sheet
    // (what is read is kept as for the source of a list, see `cellsOf`: a page of the PDF asks for one cell after another)
    this.passing = true
    try {
      const dynamic = d.dynamic.has(key)
      const array = !dynamic && !!this.arrayAt(sheet, key)
      const ctx: EvalContext = { provider: this.provider(new Set(), new Map()), sheet: this.wb.sheets[sheet]?.name, r: Math.floor(key / MAX_COL), c: key % MAX_COL, strict: true, legacy: !dynamic && !array }
      return { value: dynamic ? evaluateDynamic(a, ctx)[0][0] : array ? evaluateArray(a, ctx, 1, 1)[0][0] : evaluate(a, ctx) }
    } catch (e) {
      return e instanceof NotHeld ? { rows: { sheet: e.sheet, r0: e.r0, r1: e.r1 } } : {}
    } finally {
      this.cur = prev
      this.passing = false
    }
  }

  /** the sheet of a linked workbook (`[1]Sheet1`), as far as the file keeps its values */
  private external(name: string | undefined) {
    return name?.startsWith('[') ? this.wb.externals.get(name.toLowerCase()) : undefined
  }

  /**
   * Runs `work` with a reader of the formulas of the conditional formats of `sheet`: each as an array formula of one
   * cell (as Excel reads the formula of a rule), over the values the cells hold now.
   */
  judging(sheet: number, work: (value: (a: Ast, r: number, c: number) => Value) => void): void {
    const prev = this.cur
    this.forget()
    this.cur = sheet
    // (no cell changes while the rules are judged: a range they read is kept from one cell to the next)
    this.passing = true
    const provider = this.provider(new Set(), new Map())
    try {
      work((a, r, c) => {
        try {
          return evaluateArray(a, { provider, sheet: this.wb.sheets[sheet]?.name, r, c, strict: true }, 1, 1)[0][0]
        } catch {
          // (a function this engine does not have: the rule does not hold)
          return new FormulaError('#NAME?')
        }
      })
    } finally {
      this.cur = prev
      this.passing = false
      this.forget()
    }
  }

  private compute(id: Id, pending: Set<Id>, open: Map<Id, Node>) {
    const [sheet, key] = id.split(':').map(Number)
    const d = this.wb.sheetsData.get(sheet)
    if (!d || !d.formulas.has(key)) {
      pending.delete(id)
      this.unread.delete(id)
      return
    }
    if (this.depth >= MAX_DEPTH) throw new Deep(id)
    pending.delete(id)
    this.unread.delete(id)
    // (one given up for being too deep is open already: it goes on)
    const node = open.get(id) ?? this.enter(id, open)
    let result: Result
    try {
      result = this.evaluate(sheet, key, d, node, pending, open)
    } catch (e) {
      // not computed: as it was, for the next try (open meanwhile: what is computed first is read by it)
      if (e instanceof Deep) {
        pending.add(id)
        e.path.push(id)
      }
      throw e
    }
    // it reads a formula met before it: stored when that one is done, with the whole circle
    if (node.low < node.index) return
    const at = this.found.lastIndexOf(node)
    if (at === this.found.length - 1 && !node.self) {
      this.found.pop()
      this.close(node, open)
      // Once a formula has wanted rows, one computed after it may have read what that one holds meanwhile: a value is
      // not stored where it would be taken for one (a formula with none yet), nor where an iteration would start from
      // it. It is computed with that one, by `computeUnread`.
      if (!this.retrying && this.unread.size && (this.wb.iterate || !cached(d, key))) return void this.unread.add(id)
      return this.write(sheet, key, d, result)
    }
    this.resolve(node, at, pending, open)
  }

  private enter(id: Id, open: Map<Id, Node>): Node {
    const [sheet, key] = id.split(':').map(Number)
    const d = this.wb.sheetsData.get(sheet)!
    const rg = d.arrays.get(key)
    const r = Math.floor(key / MAX_COL)
    const c = key % MAX_COL
    const node = { id, sheet, key, index: ++this.met, low: this.met, self: false, live: false, r1: rg ? Math.max(r, rg.r1) : r, c1: rg ? Math.max(c, rg.c1) : c, asks: undefined as number[] | undefined, want: undefined as Merge | undefined }
    this.found.push(node)
    open.set(id, node)
    let cells = this.openCells.get(sheet)
    if (!cells) this.openCells.set(sheet, (cells = new Map()))
    this.filledCells(node, (k) => cells!.set(k, node))
    return node
  }

  private filledCells(node: Node, each: (key: number) => void) {
    const r0 = Math.floor(node.key / MAX_COL)
    const c0 = node.key % MAX_COL
    if ((node.r1 - r0 + 1) * (node.c1 - c0 + 1) > MAX_FILL) return each(node.key)
    for (let r = r0; r <= node.r1; r++) for (let c = c0; c <= node.c1; c++) each(r * MAX_COL + c)
  }

  private close(node: Node, open: Map<Id, Node>) {
    open.delete(node.id)
    const cells = this.openCells.get(node.sheet)!
    this.filledCells(node, (k) => {
      if (cells.get(k) === node) cells.delete(k)
    })
  }

  /** what the formula of a cell gives now (`v` undefined: this engine cannot say) */
  private evaluate(sheet: number, key: number, d: SheetData, node: Node | undefined, pending: Set<Id>, open: Map<Id, Node>): Result {
    const a = this.ast(sheet, key)
    const prev = this.cur
    const at = this.at
    this.cur = sheet
    this.at = node
    this.depth++
    const dynamic = d.dynamic.has(key)
    const rg = dynamic ? undefined : this.arrayAt(sheet, key)
    try {
      // text the parser does not read (a reference to another workbook…) is not computed either
      if (!a) throw new UnsupportedFormula()
      // What the engine does not know stops a formula that has a value to keep (the file's: there is no better one).
      // With none (typed, pasted, filled), or one made here without knowing all, it is an error the formula may catch.
      const provider = this.provider(pending, open)
      const ctx: EvalContext = { provider: this.onlyTexts ? this.wary(provider, idOf(sheet, key)) : provider, sheet: this.wb.sheets[sheet]?.name, r: Math.floor(key / MAX_COL), c: key % MAX_COL, strict: true, written: d.formulas.get(key), legacy: !dynamic && !rg }
      if (node) node.asks = this.volatile.has(node.id) ? [] : undefined
      const filled = dynamic ? evaluateDynamic(a, ctx) : rg ? evaluateArray(a, ctx, rg.r1 - rg.r0 + 1, rg.c1 - rg.c0 + 1) : undefined
      const v = filled ? filled[0][0] : evaluate(a, ctx)
      if (node) {
        const h = (dynamic && filled?.length) || 1
        const w = (dynamic && filled?.[0].length) || 1
        node.want = h > 1 || w > 1 ? { r0: ctx.r, c0: ctx.c, r1: Math.min(ctx.r + h, MAX_ROWS) - 1, c1: Math.min(ctx.c + w, MAX_COL) - 1 } : undefined
        if (node.asks) this.listen(node.id, node.asks)
      }
      return { v, filled, dynamic, rg, missed: ctx.missed }
    } catch (e) {
      if (e instanceof Deep) throw e
      if (node?.asks) this.listen(node.id, node.asks)
      if (e instanceof NotHeld) {
        const id = idOf(sheet, key)
        e.id ??= id
        if (this.retrying) throw e
        // the value it has is kept, for `computeUnread` to compute it with its rows; one never computed has none
        this.unread.add(id)
        if (cached(d, key)) return { v: undefined, dynamic, rg }
      }
      return { v: e instanceof UnsupportedFormula ? undefined : new FormulaError('#VALUE!'), dynamic, rg }
    } finally {
      this.depth--
      this.cur = prev
      this.at = at
    }
  }

  /** stores what a formula gave */
  private write(sheet: number, key: number, d: SheetData, { v, filled, dynamic, rg, missed }: Result) {
    // only texts are asked for (`textsOf`), only of some cells, and none from what could not be had
    if (this.onlyTexts) {
      const { cells, texts, doubt, misled } = this.onlyTexts
      const known = !missed?.size && !misled.has(idOf(sheet, key))
      const take = (k: number, x: Value | undefined) => {
        const id = idOf(sheet, k)
        if (!cells.has(id)) return
        // (what the 0 there stands for is not known: a formula that reads it knows no more)
        if (!known || x === undefined || x instanceof FormulaError) return doubt.add(sheet, Math.floor(k / MAX_COL), k % MAX_COL)
        if (typeof x !== 'string') return
        texts.set(id, x)
        store(d, k, x)
      }
      if (!rg) return take(key, v)
      for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) take(r * MAX_COL + c, filled ? filled[r - rg.r0]?.[c - rg.c0] : v)
      return
    }
    // nothing in the formula caught the error of what it could not have: the value there is says more
    if (v instanceof FormulaError && missed?.has(v.code) && cached(d, key) && !this.lost(sheet, key)) return
    // a function this engine does not have, a defined name: the value the file holds is the best there is. One the
    // engine computed in its place (#NAME?) would be saved over it, and read by what does not compute for itself.
    if (v === undefined) {
      if (cached(d, key)) return
      v = new FormulaError('#NAME?')
      filled = undefined
      d.uncomputed.add(key)
    }
    this.note(idOf(sheet, key), d, key)
    if (this.unfit.size) this.unfit.delete(idOf(sheet, key))
    // a dynamic array formula gives the cells next to it their values, as many as it has
    if (dynamic) {
      // (the rounds ran out: one that would still fill other cells than it does is given up, as in a circle)
      if (this.last && this.resizes(sheet, d, key, filled)) {
        this.stopped.add(idOf(sheet, key))
        if (this.track) this.circle ??= [{ sheet, key }]
        return this.spill(sheet, d, key, [[0]])
      }
      return this.spill(sheet, d, key, filled ?? [[v]])
    }
    this.put(sheet, d, key, v)
    // an array formula gives each cell it fills its value
    if (rg && filled) {
      for (let c = rg.c0; c <= rg.c1; c++) this.touched(sheet, c, rg.r0, rg.r1)
      for (let r = rg.r0; r <= rg.r1; r++) {
        for (let c = rg.c0; c <= rg.c1; c++) {
          const k = r * MAX_COL + c
          if (k === key || d.formulas.has(k)) continue
          store(d, k, filled[r - rg.r0][c - rg.c0])
          this.noted(d, k)
        }
      }
    }
  }

  /** whether what a dynamic array formula gives now takes other cells than it holds */
  private resizes(sheet: number, d: SheetData, key: number, filled: Value[][] | undefined): boolean {
    const h = filled?.length ?? 1
    const w = filled?.[0].length ?? 1
    const r = Math.floor(key / MAX_COL)
    const c = key % MAX_COL
    const was = d.arrays.get(key)
    if ((was ? was.r1 - r + 1 : 1) === h && (was ? was.c1 - c + 1 : 1) === w) return false
    const want: Merge = { r0: r, c0: c, r1: r + h - 1, c1: c + w - 1 }
    // (one that does not fit fills nothing either way: #SPILL!)
    return !!was || !(want.r1 >= MAX_ROWS || want.c1 >= MAX_COL || h * w > MAX_FILL || this.obstructed(sheet, d, idOf(sheet, key), key, want, was))
  }

  /** notes whether a formula held something other than a lone 0 before this pass (where spills may make it compute twice) */
  private note(id: Id, d: SheetData, key: number) {
    if (this.spilling && !this.had.has(id)) this.had.set(id, !zeroAt(d, key) || d.arrays.has(key))
  }

  private put(sheet: number, d: SheetData, key: number, v: Value) {
    store(d, key, v)
    this.noted(d, key)
    this.touched(sheet, key % MAX_COL, Math.floor(key / MAX_COL))
  }

  /**
   * The circle whose first formula is `root`: it and those waiting above it, `found` from `from` on. Without iterative
   * calculation a circle has no value: one a change reaches shows 0 in every cell, one of the file that none reaches
   * keeps what the file has. (A change that recalculates the whole workbook reaches them all: rows inserted, a sort, a
   * sheet deleted…) With it the circle is iterated (`iterate`), but not one of a shared workbook that reads
   * the time or a random number, which no two copies would compute alike.
   */
  private resolve(root: Node, from: number, pending: Set<Id>, open: Map<Id, Node>) {
    const cells = this.circleCells(from)
    // One of them wants rows: the circle has no values yet, and `computeUnread` computes all of it. So with iteration
    // while any formula wants rows, as one the circle reads may: iterated now and again then, it would have had more
    // rounds than in a sheet held whole.
    const waiting = !this.retrying && (this.wb.iterate ? this.unread.size > 0 : cells.some((c) => this.unread.has(c.id)))
    if (!waiting && spilling(cells)) return this.spillCircle(from, cells, open)
    const uncached = cells.filter((c) => !cached(c.d, c.key))
    const reached = cells.some((c) => this.isDirty(c.id))
    const it = this.wb.iterate
    const named = () => cells.slice(0, NAMED).map(({ sheet, key }) => ({ sheet, key }))
    let kept = false
    if (waiting) {
      for (const c of cells) this.unread.add(c.id)
      kept = true
    } else if (!this.track && !uncached.length) {
      // a file read: what it holds stands
      kept = true
    } else if (this.givenBack && this.giveBack(cells)) {
      kept = true
    } else if (!it) {
      if (!this.track) this.zero(uncached)
      else if (reached) {
        // said when a value goes to 0, or a formula in it was entered: not again while the circle stays
        this.remember(cells)
        const news = cells.some((c) => this.entered.has(c.id) || c.slots.some((k) => !zeroAt(c.d, k)) || (c.d.dynamic.has(c.key) && c.d.arrays.has(c.key)))
        this.zero(cells)
        if (news) this.circle ??= named()
      } else kept = true
    } else if (this.shared && cells.some((c) => CLOCK.test(c.d.formulas.get(c.key)!))) {
      // (one typed here holds nothing yet: 0 in every copy)
      if (uncached.length) {
        this.remember(cells)
        this.zero(cells)
      } else kept = true
      if (reached && this.track) this.uncomputed ??= named()
    } else {
      this.remember(cells)
      const done = this.iterate(root, from, it, pending, open)
      // it reads a formula met before it after all (in a later round): that one's circle takes it
      if (done === 'part') return
      if (done === 'spill') return this.spillCircle(from, this.circleCells(from), open)
    }
    // (what was kept of these cells while they were open holds 0 for each)
    if (kept) for (const c of cells) for (const k of c.slots) if (!zeroAt(c.d, k)) this.touched(c.sheet, k % MAX_COL, Math.floor(k / MAX_COL))
    for (const n of this.found.splice(from)) this.close(n, open)
  }

  /**
   * A circle that a dynamic array formula is in with a spill: what it fills would follow from itself, so it has no
   * values to go round with, whatever `calcPr` says. The first time one is met, its members give up what they fill
   * and are computed again together (`redo`), from what a copy that opens the file has; met again, every member shows
   * 0, fills nothing and stays so for the rest of the pass. So what a change leaves does not follow from what was
   * filled before it, and computing the saved file gives the same.
   */
  private spillCircle(from: number, cells: ReturnType<Calc['circleCells']>, open: Map<Id, Node>) {
    for (const c of cells) this.note(c.id, c.d, c.key)
    const again = !cells.every((c) => this.restarted.has(c.id))
    if (!again) {
      const before = this.spilt.length
      const settled = [...this.stopped]
      const news = cells.some((c) => this.entered.has(c.id) || this.had.get(c.id))
      for (const c of cells) {
        if (c.d.dynamic.has(c.key)) {
          this.spill(c.sheet, c.d, c.key, [[0]])
          // it waits for those cells as one showing #SPILL! does: a change there may be what ends the circle
          const want = union(this.wanted.get(c.id), c.node.want)
          if (want) this.waitsFor(c.sheet, c.key, { ...want, r1: Math.min(want.r1, MAX_ROWS - 1), c1: Math.min(want.c1, MAX_COL - 1) })
        }
        this.stopped.add(c.id)
      }
      for (const c of cells) {
        if (c.d.dynamic.has(c.key)) continue
        for (const k of c.slots) {
          // (what read it in an earlier round is computed again)
          if (store(c.d, k, 0)) this.spilt.push({ sheet: c.sheet, key: k })
          this.noted(c.d, k)
          this.touched(c.sheet, k % MAX_COL, Math.floor(k / MAX_COL))
        }
      }
      // (one settled before that read what is given up now was in a circle that only stood while these filled it)
      const given = settled.length ? this.spilt.slice(before) : []
      if (given.length) {
        const reached = new Set(this.affected(given, [], false, false))
        for (const id of settled) {
          if (!reached.has(id) || cells.some((c) => c.id === id)) continue
          this.stopped.delete(id)
          this.restarted.delete(id)
        }
      }
      if (news && this.track) this.circle ??= cells.slice(0, NAMED).map(({ sheet, key }) => ({ sheet, key }))
    }
    for (const n of this.found.splice(from)) this.close(n, open)
    if (!again) return
    for (const c of cells) {
      // (one just typed holds its text: what reads it before it is computed again reads 0, as of an open formula)
      for (const k of c.slots) if (c.d.formulas.has(k) && !cached(c.d, k)) store(c.d, k, 0)
      this.restarted.add(c.id)
      this.redo.set(c.id, { sheet: c.sheet, key: c.key })
      if (c.d.dynamic.has(c.key)) {
        const was = c.d.arrays.get(c.key)
        if (!was) continue
        this.unspill(c.sheet, c.d, c.key, undefined)
        for (let col = was.c0; col <= was.c1; col++) this.touched(c.sheet, col, was.r0, was.r1)
      }
    }
  }

  private remember(cells: { d: SheetData; slots: number[] }[]) {
    if (!this.track) return
    for (const { d, slots } of cells) {
      for (const key of slots) {
        const v = held(d, key)
        if (v) this.computed.push({ d, key, f: d.formulas.get(key), t: v[0], v: v[1] })
      }
    }
  }

  /**
   * A circle met while an operation is taken back gets what it held before it, when the operation computed every cell
   * of it: an operation that others' overtake is taken back and made again, or dropped, and a circle of the file it
   * computed must not stay computed on this copy alone.
   */
  private giveBack(cells: { d: SheetData; slots: number[] }[]): boolean {
    const found: CircleCell[] = []
    for (const { d, slots } of cells) {
      for (const key of slots) {
        // (the first one noted is what it held before all of it)
        const was = this.givenBack!.find((x) => x.key === key && x.d === d && x.f === d.formulas.get(key))
        if (!was) return false
        found.push(was)
      }
    }
    for (const { d, key, t, v } of found) {
      const row = d.rows[Math.floor(key / MAX_COL)]
      const k = row ? colAt(row, key % MAX_COL) : 0
      if (!row || row[k] !== key % MAX_COL) continue
      row[k + 1] = t
      row[k + 2] = v as number | string
      d.edited.add(key)
    }
    return true
  }

  /** the formulas of the circle in order (sheet, row, column), each with the cells it gives a value (`slots`) */
  private circleCells(from: number) {
    return this.found
      .slice(from)
      .map((node) => {
        const { id, sheet, key } = node
        const d = this.wb.sheetsData.get(sheet)!
        const rg = d.dynamic.has(key) ? undefined : this.arrayAt(sheet, key)
        const slots = [key]
        if (rg && (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) <= MAX_FILL) {
          for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) if (r * MAX_COL + c !== key && !d.formulas.has(r * MAX_COL + c)) slots.push(r * MAX_COL + c)
        }
        return { node, id, sheet, key, d, slots }
      })
      .sort((a, b) => a.sheet - b.sheet || a.key - b.key)
  }

  /**
   * The cells of the circle show 0; a dynamic array formula among them then fills no more than its own. What was kept
   * of them while they were open holds that already (a running total that holds itself is not read anew for it).
   */
  private zero(cells: { sheet: number; d: SheetData; key: number; slots: number[] }[]) {
    for (const c of cells) {
      if (c.d.dynamic.has(c.key)) this.spill(c.sheet, c.d, c.key, [[0]])
      else {
        for (const k of c.slots) {
          store(c.d, k, 0)
          this.noted(c.d, k)
        }
      }
    }
  }

  /**
   * Computes the formulas of a circle in turn, each from what the others hold by then, until a round moves no value by
   * more than `delta`, or for `count` rounds. They stay open meanwhile: a formula a round reads for the first time and
   * that reads one of them waits above, is in the circle, and the rounds start again with it (from zero in a room, where
   * the values follow from the formulas and their inputs alone). False when one of them reads a formula met before the
   * circle: it is part of that one's.
   */
  private iterate(root: Node, from: number, { count, delta }: { count: number; delta: number }, pending: Set<Id>, open: Map<Id, Node>): 'whole' | 'part' | 'spill' {
    // no block of cells is kept while the values move under it
    const passing = this.passing
    const depth = this.depth
    this.passing = false
    this.forget()
    const rounds = this.shared ? Math.min(count, SHARED_ROUNDS) : count
    // (alone, the circles of one change share the bound)
    const allowed = this.shared ? ITERATION_WORK : ITERATION_WORK - this.spent
    let used = 0
    let whole = true
    // (a member gives several values after all: see `spillCircle`)
    let spread = false
    // what the members held before: an iteration that stops for want of rows starts again from that
    const started = new Map<number, Map<SheetData, [number, unknown]>>()
    const save = (cells: { d: SheetData; slots: number[] }[]) => {
      for (const { d, slots } of cells) {
        for (const key of slots) {
          let at = started.get(key)
          if (!at) started.set(key, (at = new Map()))
          if (at.has(d)) continue
          const row = d.rows[Math.floor(key / MAX_COL)]
          const k = row ? colAt(row, key % MAX_COL) : 0
          at.set(d, row && row[k] === key % MAX_COL ? [row[k + 1] as number, row[k + 2]] : [T_EMPTY, ''])
        }
      }
    }
    for (let joined = true; joined && whole && !spread; ) {
      joined = false
      const cells = this.circleCells(from)
      if (spilling(cells)) {
        spread = true
        break
      }
      for (const c of cells) c.node.live = true
      if (this.retrying) save(cells)
      // (the #VALUE! of one that did not fit, and what was made of it, is no value to go on from)
      this.zero(this.shared || cells.some((c) => this.unfit.has(c.id)) ? cells : cells.filter((c) => !cached(c.d, c.key)))
      for (let round = 0, moved = true, last = 0; moved && whole && !joined && !spread && round < rounds && (!round || used + last <= allowed); round++) {
        moved = false
        const before = work.read + this.singles
        for (const c of cells) {
          const was = c.slots.map((k) => held(c.d, k))
          let result: Result
          try {
            for (;;) {
              this.depth = 0
              try {
                result = this.evaluate(c.sheet, c.key, c.d, c.node, pending, open)
                break
              } catch (e) {
                if (!(e instanceof Deep)) throw e
                this.settle([...e.path.reverse(), e.id], pending, open)
              }
            }
          } catch (e) {
            if (e instanceof NotHeld) this.restore(started)
            throw e
          }
          if ((spread = !!c.node.want)) break
          this.write(c.sheet, c.key, c.d, result)
          root.low = Math.min(root.low, c.node.low)
          moved ||= c.slots.some((k, i) => {
            const a = was[i]
            const b = held(c.d, k)
            return a?.[0] === T_NUM && b?.[0] === T_NUM ? Math.abs((a[1] as number) - (b[1] as number)) > delta : a?.[0] !== b?.[0] || a?.[1] !== b?.[1]
          })
        }
        last = work.read + this.singles - before + cells.length * FORMULA_COST
        used += last
        whole = root.low === root.index
        // (those that wait now are in the circle too; past twice the bound it is left as it is)
        joined = this.found.length > from + cells.length && used <= 2 * ITERATION_WORK
      }
      if (!whole || spread) for (const c of cells) c.node.live = false
    }
    this.spent += used
    this.passing = passing
    this.depth = depth
    return spread ? 'spill' : whole ? 'whole' : 'part'
  }

  /**
   * Computes the last formula of `stack` and what it reads, then those under it. Formulas nested too deep are computed
   * from the innermost out: `stack` holds the ones given up for now, each reading the next. They stay open meanwhile,
   * so one of them read again is known to be in a circle.
   */
  private settle(stack: Id[], pending: Set<Id>, open: Map<Id, Node>) {
    const depth = this.depth
    const at = this.at
    this.at = undefined
    while (stack.length) {
      const id = stack[stack.length - 1]
      if (!pending.has(id)) {
        stack.pop()
        continue
      }
      try {
        this.depth = 0
        this.compute(id, pending, open)
        stack.pop()
        const child = open.get(id)
        const parent = child && stack.length ? open.get(stack[stack.length - 1]) : undefined
        if (parent) parent.low = Math.min(parent.low, child!.low)
      } catch (e) {
        if (!(e instanceof Deep)) throw e
        // (the outermost given up is the one on top already)
        for (let i = e.path.length - 2; i >= 0; i--) stack.push(e.path[i])
        stack.push(e.id)
      }
    }
    this.depth = depth
    this.at = at
  }

  /**
   * The cells of the circles the action left without a value, to be said once: `circular` show 0 (no iterative
   * calculation), `uncomputed` are not computed in a shared workbook.
   */
  takeCircles() {
    const out = { circular: this.circle, uncomputed: this.uncomputed }
    this.forgetCircles()
    return out
  }

  /** an action starts: what it finds is its own */
  forgetCircles() {
    this.circle = this.uncomputed = undefined
    this.entered.clear()
    this.computed = []
  }

  /** whether any formula reads sheets by their order (a 3-D reference, `SHEET`, `SHEETS`) */
  readsSheetOrder(): boolean {
    this.index()
    return this.ordered.size > 0
  }

  /**
   * The sheets were added, copied, moved or renamed: what reads them by their order is computed again, with what is
   * volatile (`INDIRECT` of a name of a sheet). Returns the sheets computed in. `copy`: the sheet that is a copy of
   * another, all of whose formulas are computed: one that reads the original (by a name) need not give what was copied,
   * and a copy that opens the file computes it.
   */
  resorted(copy?: number): Set<number> {
    this.index()
    const cells = [...this.ordered].map((id) => {
      const [sheet, key] = id.split(':').map(Number)
      return { sheet, key }
    })
    for (const key of (copy !== undefined && this.wb.sheetsData.get(copy)?.formulas.keys()) || []) {
      if (!this.ordered.has(idOf(copy!, key))) cells.push({ sheet: copy!, key })
    }
    return this.recalc([], cells.sort(inOrder), true, true)
  }

  /** the rows the references of a formula name, to `out` */
  private collect(a: Ast, self: number, key: number, out: Span[]) {
    for (const ref of this.refs(a, self, key).refs) for (const s of this.sheetsOf(ref.sheet, self)) {
      const max = this.wb.sheetsData.get(s)?.maxRow ?? -1
      if ('r' in ref) out.push({ sheet: s, r0: ref.r, r1: ref.r })
      else out.push({ sheet: s, r0: ref.r0, r1: wholeColumns(ref) ? max : Math.min(ref.r1, max) })
    }
  }

  private readsOf(id: Id): Span[] {
    const [sheet, key] = id.split(':').map(Number)
    const a = this.ast(sheet, key)
    const out: Span[] = []
    if (a) this.collect(a, sheet, key, out)
    return out
  }

  /**
   * The rows that computing the formulas a change touches would read: the formulas given (added: their text, not yet
   * in the sheet) and those depending on the changed cells. For sheets read from their file by pages, to have those
   * rows in memory first.
   */
  reads(changed: { sheet: number; key: number }[], added: { sheet: number; key: number; text: string }[]): Span[] {
    this.index()
    const out: Span[] = []
    const collect = (a: Ast, self: number, key: number) => this.collect(a, self, key, out)
    for (const f of added) {
      try {
        collect(parseFormula(f.text, undefined, this.wb.callable), f.sheet, f.key)
      } catch {
        // not a formula after all: nothing read
      }
    }
    for (const id of this.affected(changed, [])) {
      const [s, key] = id.split(':').map(Number)
      const a = this.ast(s, key)
      if (a) collect(a, s, key)
    }
    return out
  }

  /** the formula cells to compute after `changed` cells change: the given ones, then every dependent (transitively) */
  private affected(changed: { sheet: number; key: number }[], formulas: { sheet: number; key: number }[], volatile = false, wake = true, reached?: Set<Id>): Id[] {
    // (where the volatile ones are all woken anyway, what they asked for adds nothing, and is not what the change reaches)
    const lists = wake || this.hearing.empty ? [this.reading] : [this.reading, this.hearing]
    const pending = new Set<Id>()
    const queue: Id[] = []
    const push = (id: Id) => {
      if (pending.has(id)) return
      pending.add(id)
      queue.push(id)
    }
    for (const f of formulas) push(idOf(f.sheet, f.key))
    const seen = new Set<Id>()
    // not recursive: a column where each row reads the one above is as deep as the sheet is long
    const todo: Id[] = []
    // the ranges whose readers are all in already (one read by every row is met once per row otherwise)
    const fired = new Set<RangeDep>()
    const hit = (list: RangeDep[] | undefined, r: number, c: number) => {
      if (!list) return
      for (const g of list) {
        if (r < g.r0 || r > g.r1 || c < g.c0 || c > g.c1 || fired.has(g)) continue
        fired.add(g)
        for (const dep of g.deps) {
          push(dep)
          todo.push(dep)
        }
      }
    }
    const visit = (first: Id) => {
      todo.push(first)
      while (todo.length) {
        const id = todo.pop()!
        if (seen.has(id)) continue
        seen.add(id)
        const at = id.indexOf(':')
        const s = Number(id.slice(0, at))
        const key = Number(id.slice(at + 1))
        const r = Math.floor(key / MAX_COL)
        const c = key % MAX_COL
        // what reads a cell an array formula fills depends on that formula
        const rg = pending.has(id) ? this.arrayAt(s, key) : undefined
        if (rg && (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) <= MAX_FILL) {
          for (let ar = rg.r0; ar <= rg.r1; ar++) for (let ac = rg.c0; ac <= rg.c1; ac++) if (ar !== r || ac !== c) todo.push(idOf(s, ar * MAX_COL + ac))
        }
        for (const list of lists) {
          for (const dep of list.cells.get(id) ?? []) {
            push(dep)
            todo.push(dep)
          }
          const sr = list.ranges.get(s)
          if (!sr) continue
          const col = sr.cols.get(c)
          if (col) {
            hit(col.fine.get(r >> FINE), r, c)
            hit(col.coarse.get(Math.min(r >> COARSE, MAX_BLOCKS - 1)), r, c)
          }
          hit(sr.wide.fine.get(r >> FINE), r, c)
          hit(sr.wide.coarse.get(Math.min(r >> COARSE, MAX_BLOCKS - 1)), r, c)
        }
      }
    }
    for (const ch of changed) visit(idOf(ch.sheet, ch.key))
    for (const f of formulas) visit(idOf(f.sheet, f.key))
    if (reached) {
      for (const ch of changed) reached.add(idOf(ch.sheet, ch.key))
      for (const id of queue) reached.add(id)
    }
    // whatever changed, the volatile ones may give something else now, and what reads them with them
    if (wake && (changed.length || formulas.length || volatile)) {
      for (const id of this.volatile) {
        push(id)
        visit(id)
      }
    }
    return queue
  }

  /**
   * The formulas to compute, those that may fill other cells before the rest and `inOrder` among themselves: `affected`
   * comes on them in the order they were entered in.
   */
  private fillsFirst(ids: Id[]): Id[] {
    let some = false
    for (const d of this.wb.sheetsData.values()) some ||= d.dynamic.size > 0
    if (!some) return ids
    const fills: { sheet: number; key: number; id: Id }[] = []
    const rest: Id[] = []
    for (const id of ids) {
      const at = id.indexOf(':')
      const sheet = Number(id.slice(0, at))
      const key = Number(id.slice(at + 1))
      if (this.wb.sheetsData.get(sheet)?.dynamic.has(key)) fills.push({ sheet, key, id })
      else rest.push(id)
    }
    return fills.length > 1 ? [...fills.sort(inOrder).map((f) => f.id), ...rest] : ids
  }

  /** what a pass starts from; returns the rounds it may follow spills for before giving up */
  private startPass(): number {
    this.columns = this.dirtyColumns = undefined
    this.openCells.clear()
    this.seen.clear()
    this.spent = 0
    this.restarted.clear()
    this.redo.clear()
    this.stopped.clear()
    this.had.clear()
    this.wanted.clear()
    this.last = false
    this.found = []
    this.at = undefined
    this.depth = 0
    let dynamics = 0
    for (const d of this.wb.sheetsData.values()) dynamics += d.dynamic.size
    this.spilling = dynamics > 0
    // (a row of formulas each filling what the next reads takes a round each)
    return Math.min(8 + 2 * dynamics, 100)
  }

  /**
   * The formulas of the next round of a pass, added to `pending`: those reading the cells a spill filled or emptied,
   * and those of a circle through a spill, computed again. The sheets of those cells go to `sheets`.
   */
  private nextRound(last: boolean, pending: Set<Id>, sheets: Set<number>): Id[] {
    this.last = last
    const cells = this.spilt.splice(0)
    for (const c of cells) sheets.add(c.sheet)
    const redo = [...this.redo.values()]
    this.redo.clear()
    // (and the formulas that could not fill one of those cells)
    const add = [...redo, ...this.unblocked(cells)]
    const reach = () => this.affected(cells, add, false, false, this.volatile.size ? this.dirty : undefined)
    let found = reach()
    const theirs = this.ownedBy(found)
    if (theirs.length) {
      cells.push(...theirs)
      found = reach()
    }
    const more = this.fillsFirst(this.stopped.size ? found.filter((id) => !this.stopped.has(id)) : found)
    for (const id of more) pending.add(id)
    // (those are to be computed again: what was kept of them is let go, and asking for them computes them first)
    this.columns = this.dirtyColumns = undefined
    this.seen.clear()
    this.forget()
    return more
  }

  /** the formulas not computed for want of rows, since they were asked for last */
  private unread = new Set<Id>()
  /** `computeUnread` is on: a formula that wants rows stops the computing, for them to be brought into memory */
  private retrying = false
  /** while it is: by formula, those it was found to read before they were computed */
  private waits = new Map<Id, Set<Id>>()
  /** the formulas showing #VALUE! because their rows did not fit */
  private unfit = new Set<Id>()

  /** the formula being computed reads `id`, which is not computed yet */
  private waitsOn(id: Id) {
    if (!this.retrying || !this.at) return
    const on = this.waits.get(this.at.id)
    if (on) on.add(id)
    else this.waits.set(this.at.id, new Set([id]))
  }

  /** those of `pending` in one circle with `id`, as far as who reads whom is known, and `id` itself */
  private circleOf(id: Id, pending: Set<Id>): Id[] {
    const readers = new Map<Id, Id[]>()
    const ahead = new Set([id])
    for (const from of ahead) {
      for (const to of this.waits.get(from) ?? []) {
        if (!pending.has(to)) continue
        const list = readers.get(to)
        if (list) list.push(from)
        else readers.set(to, [from])
        ahead.add(to)
      }
    }
    const circle = new Set([id])
    for (const to of circle) for (const from of readers.get(to) ?? []) circle.add(from)
    return [...circle]
  }

  takeUnread(): Id[] {
    const was = [...this.unread]
    this.unread.clear()
    return was
  }

  /**
   * Computes the formulas `takeUnread` gave, and those depending on them: the others read values they had before.
   * `hold` brings into memory the rows the next one reads, so that those that fit are right however many there are.
   * One that wants rows stops the computing: nothing stays open, and it is computed first once its rows are in. Those
   * of a circle each want theirs in turn, and then the rows of all of the circle are held together; those of a chain
   * are only ever held one formula at a time. One whose rows do not fit shows #VALUE!: the value it had is of the cells as they were,
   * and in an exported file nothing would tell it from a right one. `failed`: how many of those.
   */
  async computeUnread(ids: Id[], hold: (reads: Span[]) => Promise<void>): Promise<{ sheets: Set<number>; failed: number }> {
    this.index()
    const cells = ids.map((id) => {
      const [sheet, key] = id.split(':').map(Number)
      return { sheet, key }
    })
    const rounds = this.startPass()
    const queue = this.fillsFirst(this.affected([], cells, false, false))
    const pending = new Set<Id>(queue)
    const open = new Map<Id, Node>()
    const sheets = new Set<number>()
    // by formula, the rows it was found to want while computed (those of an INDIRECT are not known before)
    const wants = new Map<Id, Map<string, Span>>()
    // the formulas whose rows are in memory
    const held = new Set<Id>()
    const bring = async (ids: Id[]) => {
      held.clear()
      try {
        await hold(ids.flatMap((id) => [...this.readsOf(id), ...wants.get(id)!.values()]))
      } catch {
        return false
      }
      for (const id of ids) held.add(id)
      return true
    }
    // Those open when rows were last wanted, the one wanting them on top: computed first, the innermost before the one
    // reading it, so that the two need not fit together, and a chain is gone along once.
    const first: Id[] = []
    this.waits.clear()
    // (a circle the last pass did not reach keeps its values; all else here is to be computed, as reached)
    for (const id of queue) if (!this.woken.has(id)) this.dirty.add(id)
    let failed = 0
    let at = 0
    let round = 0
    for (;;) {
      let want: NotHeld | undefined
      this.passing = true
      this.retrying = true
      this.forget()
      try {
        for (;;) {
          for (; first.length; first.pop()) {
            const id = first[first.length - 1]
            if (pending.has(id)) this.settle([id], pending, open)
          }
          for (; at < queue.length; at++) if (pending.has(queue[at])) this.settle([queue[at]], pending, open)
          if (!(this.spilt.length || this.redo.size) || round >= 2 * rounds) break
          for (const id of this.nextRound(round++ >= rounds, pending, sheets)) queue.push(id)
        }
      } catch (e) {
        if (!(e instanceof NotHeld)) throw e
        want = e
        // nothing stays open: each is computed from the start again
        if (first[first.length - 1] === this.found[0]?.id) first.pop()
        for (const node of this.found) first.push(node.id)
        first.push(e.id!)
        for (const node of this.found) {
          pending.add(node.id)
          queue.push(node.id)
        }
        open.clear()
        this.openCells.clear()
        this.seen.clear()
        this.columns = this.dirtyColumns = undefined
        this.found = []
        this.at = undefined
        this.depth = 0
      } finally {
        this.retrying = false
        this.passing = false
        this.forget()
      }
      if (!want) break
      const id = want.id!
      let rows = wants.get(id)
      if (!rows) wants.set(id, (rows = new Map()))
      const span = `${want.sheet}:${want.r0}:${want.r1}`
      const known = rows.has(span)
      rows.set(span, { sheet: want.sheet, r0: want.r0, r1: want.r1 })
      // Rows it has not wanted before: its own are brought in. Rows it wanted, and that left for another's: those of
      // its circle are needed at once (in none, its own again). Wanted while in memory, they will not come.
      if (known ? !held.has(id) && (await bring(this.circleOf(id, pending))) : await bring([id])) continue
      this.fail(id)
      pending.delete(id)
      failed++
    }
    this.waits.clear()
    this.spilt = []
    for (const id of queue) sheets.add(Number(id.slice(0, id.indexOf(':'))))
    return { sheets, failed }
  }

  /** #VALUE! for a formula that cannot be computed, and for the cells it fills */
  private fail(id: Id) {
    const [sheet, key] = id.split(':').map(Number)
    const d = this.wb.sheetsData.get(sheet)
    if (!d || !d.formulas.has(key)) return
    const v = new FormulaError('#VALUE!')
    const dynamic = d.dynamic.has(key)
    const rg = dynamic ? undefined : this.arrayAt(sheet, key)
    this.write(sheet, key, d, { v, dynamic, rg, filled: rg && Array.from({ length: rg.r1 - rg.r0 + 1 }, () => Array<Value>(rg.c1 - rg.c0 + 1).fill(v)) })
    this.unfit.add(id)
  }

  /** puts back the values cells held (see `iterate`) */
  private restore(before: Map<number, Map<SheetData, [number, unknown]>>) {
    for (const [key, sheets] of before) {
      for (const [d, [t, v]] of sheets) {
        const row = d.rows[Math.floor(key / MAX_COL)]
        const k = row ? colAt(row, key % MAX_COL) : 0
        if (!row || row[k] !== key % MAX_COL) continue
        row[k + 1] = t
        row[k + 2] = v as number | string
        wrote(d, key % MAX_COL)
      }
    }
  }

  /**
   * Evaluates the given formula cells and everything that depends on the changed cells. `track`: the cells computed
   * are noted for the next save (not when the values are those a file left out).
   */
  recalc(changed: { sheet: number; key: number }[], formulas: { sheet: number; key: number }[] = [], track = true, volatile = false): Set<number> {
    const sheets = this.pass(changed, formulas, track, volatile)
    // what-if data tables: computed after what they read, then what reads their results, which may be another one of them
    const times = new Map<object, number>()
    for (let now = changed; ; ) {
      const cells: { sheet: number; key: number }[] = []
      this.ends.clear()
      const due = this.tablesDue(now, now === changed)
      const light = due.length ? this.light() : undefined
      for (const t of due) {
        if (!light!.has(idOf(t.sheet, t.key))) continue
        const n = times.get(t.dt) ?? 0
        times.set(t.dt, n + 1)
        if (n >= TABLE_ROUNDS) continue
        const values = this.whatIf(t)
        if (!values) continue
        for (const key of this.fillTable(t, values, track)) cells.push({ sheet: t.sheet, key })
        this.ends.clear()
      }
      if (!cells.length) return sheets
      for (const s of this.pass(cells, [], track, false, false)) sheets.add(s)
      for (const c of cells) sheets.add(c.sheet)
      now = cells
    }
  }

  /** the formulas of the last pass */
  private queued: Id[] = []

  /**
   * The data tables with a formula or a value at their edge that the last pass reached, in their order in the workbook;
   * `back`: and those that are among the cells changed (cleared, and brought back after what they read has changed).
   */
  private tablesDue(changed: { sheet: number; key: number }[], back: boolean): (DataTable & { sheet: number })[] {
    const out: (DataTable & { sheet: number })[] = []
    let typed: Set<Id> | undefined
    let queued: Set<Id> | undefined
    for (const [sheet, d] of this.wb.sheetsData) {
      for (const t of dataTablesOf(d)) {
        typed ??= new Set(changed.map((c) => idOf(c.sheet, c.key)))
        queued ??= new Set(this.queued)
        let due = back && typed.has(idOf(sheet, t.key))
        // (one that reads the time or an OFFSET is computed at every change, as those are)
        for (const key of [...edge(t.range, 'top'), ...edge(t.range, 'left'), ...edge(t.range, 'corner')]) {
          const own = idOf(sheet, key)
          const id = this.filledBy.get(own) ?? own
          if (due) break
          due = typed.has(own) || queued.has(id)
        }
        if (due) out.push({ ...t, sheet })
      }
    }
    return out.sort(inOrder)
  }

  /** counts the changes of the formulas */
  private edition = 0
  /** the data tables found light, and what that was found from (`ends`: how far the sheets went that are read by whole columns or rows) */
  private weighed: { of: string; ends: [number, Axis, number][]; light: Set<Id> } | undefined
  /** see `endOf` */
  private ends = new Map<string, number>()

  /**
   * The last row or column of a sheet with a value or a formula, -1 without one. `maxRow` and `maxCol` do not say it:
   * they stay where a cell was that is cleared again, which a copy opened from the file does not know.
   */
  private endOf(sheet: number, axis: Axis): number {
    const k = `${sheet}:${axis}`
    const had = this.ends.get(k)
    if (had !== undefined) return had
    const d = this.wb.sheetsData.get(sheet)
    const rows = d?.rows ?? []
    let end = -1
    for (let r = rows.length - 1; r >= 0; r--) {
      const row = rows[r]
      if (!row) continue
      for (let i = row.length - 4; i >= 0 && (axis === 'row' || (row[i] as number) > end); i -= 4) {
        if (row[i + 1] === T_EMPTY && !d!.formulas.has(r * MAX_COL + (row[i] as number))) continue
        end = axis === 'row' ? r : (row[i] as number)
        break
      }
      if (axis === 'row' && end >= 0) break
    }
    this.ends.set(k, end)
    return end
  }

  /**
   * The data tables that are computed, by their first cell: those within `TABLE_WORK`, in their order in the workbook
   * and as far as `TABLES_WORK` goes. That follows from what the workbook holds alone, and is found again when the
   * formulas, the tables or the ends of the sheets are other ones. What an earlier change came to is not asked for: a copy that joined a room later has not
   * seen it, and must have the same values.
   */
  private light(): Set<Id> {
    const tables: (DataTable & { sheet: number })[] = []
    const of: unknown[] = [this.edition]
    for (const [sheet, d] of this.wb.sheetsData) {
      for (const key of d.dynamic) of.push(key, d.arrays.get(key))
      for (const t of dataTablesOf(d)) {
        tables.push({ ...t, sheet })
        of.push(sheet, t.range, t.inputs)
      }
    }
    const is = JSON.stringify(of)
    if (this.weighed?.of === is && this.weighed.ends.every(([s, axis, end]) => this.endOf(s, axis) === end)) return this.weighed.light
    const ends: [number, Axis, number][] = []
    const endOf = (s: number, axis: Axis) => {
      const end = this.endOf(s, axis)
      ends.push([s, axis, end])
      return end
    }
    const light = new Set<Id>()
    const models = new Map<string, Model | undefined>()
    let all = 0
    for (const t of tables.sort(inOrder)) {
      const p = partsOf(t)
      if (!p || p.runs > TABLE_WORK) continue
      const k = `${t.sheet}:${p.input}`
      if (!models.has(k)) models.set(k, this.modelOf(t.sheet, p.input))
      const model = models.get(k)
      const work = model ? this.workOf(t.sheet, p, model, endOf) : Infinity
      if (work > TABLE_WORK || all + work > TABLES_WORK) continue
      all += work
      light.add(idOf(t.sheet, t.key))
    }
    this.weighed = { of: is, ends, light }
    return light
  }

  /** about the work of a data table: its formulas and those they follow from, with the cells each reads, for each of its results (past `TABLE_WORK` it is not counted on) */
  private workOf(sheet: number, { runs, asked, input }: Parts, { model, over }: Model, endOf: (sheet: number, axis: Axis) => number): number {
    let each = 0
    // (what follows from the input cells is gone through a few times before)
    let once = runs + 8 * model.size
    const seen = new Set<Id>()
    const met = new Set<string>()
    const todo = asked.map((key) => this.ownerOf(sheet, key))
    let any = false
    while (todo.length && each * runs + once <= TABLE_WORK) {
      const id = todo.pop()!
      if (seen.has(id) || !model.has(id)) continue
      seen.add(id)
      each += FORMULA_COST
      const { sheet: self, key } = at(id)
      const a = this.ast(self, key)
      if (!a) continue
      const read = this.refs(a, self, key)
      // (an OFFSET may read any of them)
      if (read.volatile && !any) {
        any = true
        for (const m of model) todo.push(m)
      }
      // (whole columns are read as far as the longest of their sheets goes, and rows: see `clip` in evaluate.ts)
      const last = { row: -1, col: -1 }
      for (const axis of ['row', 'col'] as const) {
        const open = read.refs.filter((ref): ref is RangeRef => 'r1' in ref && (ref.r1 >= MAX_ROWS - 1 || ref.c1 === MAX_COL - 1))
        if (!open.some((ref) => (axis === 'row' ? ref.r1 >= MAX_ROWS - 1 : ref.c1 === MAX_COL - 1))) continue
        for (const s of new Set(open.flatMap((ref) => this.sheetsOf(ref.sheet, self)))) last[axis] = Math.max(last[axis], endOf(s, axis), s === sheet ? endOfInput(input, axis) : -1)
      }
      for (const ref of read.refs) for (const s of this.sheetsOf(ref.sheet, self)) {
        const set = over.get(s)
        if ('r' in ref) {
          each++
          if (set?.has(ref.r * MAX_COL + ref.c)) todo.push(this.ownerOf(s, ref.r * MAX_COL + ref.c))
          continue
        }
        const r1 = ref.r1 >= MAX_ROWS - 1 ? Math.max(ref.r0, last.row) : ref.r1
        const c1 = ref.c1 === MAX_COL - 1 ? Math.max(ref.c0, last.col) : ref.c1
        const area = (r1 - ref.r0 + 1) * (c1 - ref.c0 + 1)
        const inside: number[] = []
        if (set) {
          each += Math.min(area, set.size)
          if (each * runs + once > TABLE_WORK) break
          if (area <= set.size) {
            for (let r = ref.r0; r <= r1; r++) for (let c = ref.c0; c <= c1; c++) if (set.has(r * MAX_COL + c)) inside.push(r * MAX_COL + c)
          } else for (const k of set) if (k % MAX_COL >= ref.c0 && k % MAX_COL <= c1 && k >= ref.r0 * MAX_COL && k < (r1 + 1) * MAX_COL) inside.push(k)
        }
        if (inside.length) {
          each += area
          for (const k of inside) todo.push(this.ownerOf(s, k))
        } else {
          // (read once and kept: no result has another value there)
          each++
          const k = `${s}:${ref.r0}:${ref.c0}:${r1}:${c1}`
          if (!met.has(k)) once += area
          met.add(k)
        }
      }
    }
    return each * runs + once
  }

  /** the formula that gives a cell its value: its own, or the array formula that fills it */
  private ownerOf(sheet: number, key: number): Id {
    const own = idOf(sheet, key)
    return this.filledBy.get(own) ?? own
  }

  /** the formulas that follow from the input cells of a data table; undefined where an array among them is too large to look into */
  private modelOf(sheet: number, input: number[]): Model | undefined {
    const model = new Set(this.affected(input.map((key) => ({ sheet, key })), [], true))
    const over: Model['over'] = new Map([[sheet, new Set(input)]])
    for (const id of model) {
      const { sheet: s, key } = at(id)
      let set = over.get(s)
      if (!set) over.set(s, (set = new Set()))
      set.add(key)
      const rg = this.arrayAt(s, key)
      if (rg && (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) > MAX_FILL) return undefined
      if (rg) for (let r = rg.r0; r <= rg.r1; r++) for (let c = rg.c0; c <= rg.c1; c++) set.add(r * MAX_COL + c)
    }
    return { model, over }
  }

  /** gives the cells of a data table their values; returns those that got another one */
  private fillTable(t: DataTable & { sheet: number }, values: Value[][], track: boolean): number[] {
    const d = this.wb.sheetsData.get(t.sheet)!
    const out: number[] = []
    this.track = track
    values.forEach((row, i) =>
      row.forEach((v, j) => {
        const key = (t.range.r0 + i) * MAX_COL + t.range.c0 + j
        if (store(d, key, v)) out.push(key)
        this.noted(d, key)
      }),
    )
    this.track = true
    dataTableHeld(d, t)
    return out
  }

  /**
   * The results of a what-if data table: each value at its edge is put in the place of the input cell, and what the
   * formula at the edge then gives is computed on the side, with the formulas between the two; no cell changes. All of
   * them, or undefined where one cannot be known: the formula reads the table itself or a circle, or not the input
   * cell, a function this engine does not have, a spill whose size may be another, a file read by pages, or it is too
   * much work.
   */
  private whatIf(t: DataTable & { sheet: number }): Value[][] | undefined {
    const { sheet, range, dt } = t
    const d = this.wb.sheetsData.get(sheet)!
    const parts = partsOf(t)
    if (!parts) return undefined
    const { both, across, h, w, input, top, left, asked } = parts
    for (let r = range.r0; d.formulas.size && r <= range.r1; r++) for (let c = range.c0; c <= range.c1; c++) if (d.formulas.has(r * MAX_COL + c)) return undefined
    const cells = input.map((key) => ({ sheet, key }))
    // (a value at the edge that follows from the input cell itself: what would be put there is another one each time)
    const follows = new Set(this.affected(cells, [], false, false))
    if ([...(both || across ? top : []), ...(both || !across ? left : [])].some((key) => follows.has(this.ownerOf(sheet, key)))) return undefined
    // (an input cell none of the formulas follows from, as one that was cut and pasted elsewhere: the results would all be alike)
    if (cells.some((c) => { const own = new Set(this.affected([c], [], false, false)); return !asked.some((key) => own.has(this.ownerOf(sheet, key))) })) return undefined
    const found = this.modelOf(sheet, input)
    if (!found) return undefined
    const { model, over } = found
    const cover = (s: number, key: number) => {
      let set = over.get(s)
      if (!set) over.set(s, (set = new Set()))
      set.add(key)
    }
    // (the results themselves, and those of another table whose formula or values follow from the input)
    for (const [s, x] of this.wb.sheetsData) {
      for (const o of dataTablesOf(x)) {
        const own = o.dt === dt
        if (!own && ![...edge(o.range, 'top'), ...edge(o.range, 'left'), ...edge(o.range, 'corner')].some((key) => over.get(s)?.has(key))) continue
        for (let r = o.range.r0; r <= o.range.r1; r++) for (let c = o.range.c0; c <= o.range.c1; c++) cover(s, r * MAX_COL + c)
      }
    }

    let given = new Map<number, Value>()
    let known = new Map<Id, Value>()
    const open = new Set<Id>()
    let depth = 0
    let spent = 0
    const spend = (n: number) => {
      spent += n
      if (spent > 2 * TABLE_WORK) throw new NoTable()
    }
    const base = this.provider(new Set(), new Map())
    const valueOf = (s: number, key: number): Value => {
      if (s === sheet && given.has(key)) return given.get(key)!
      const own = idOf(s, key)
      const v = known.get(own)
      if (v !== undefined) return v
      const id = this.filledBy.get(own) ?? own
      if (!model.has(id)) throw new NoTable()
      run(id)
      return known.get(own) ?? null
    }
    const touches = (s: number, r0: number, c0: number, r1: number, c1: number): boolean => {
      const set = over.get(s)
      if (!set) return false
      spend(Math.min((r1 - r0 + 1) * (c1 - c0 + 1), set.size))
      if ((r1 - r0 + 1) * (c1 - c0 + 1) <= set.size) {
        for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) if (set.has(r * MAX_COL + c)) return true
        return false
      }
      for (const key of set) {
        const r = Math.floor(key / MAX_COL)
        const c = key % MAX_COL
        if (r >= r0 && r <= r1 && c >= c0 && c <= c1) return true
      }
      return false
    }
    // (whether a row is in memory is another matter in each copy of a workbook)
    const whole = (s: number) => {
      if (this.wb.sheetsData.get(s)?.pages) throw new NoTable()
    }
    const provider: CellProvider = {
      ...base,
      chosen: undefined,
      // (as far as there is something now, see `endOf`; an input cell may be past that)
      bounds: (name) => {
        const s = this.sheetIndex(name, this.cur)
        if (s < 0) return base.bounds!(name)
        const size = (axis: Axis) => Math.max(this.endOf(s, axis), s === sheet ? endOfInput(input, axis) : -1) + 1
        return { rows: size('row'), cols: size('col') }
      },
      value: (name, r, c) => {
        spend(1)
        const s = this.sheetIndex(name, this.cur)
        whole(s)
        return over.get(s)?.has(r * MAX_COL + c) ? valueOf(s, r * MAX_COL + c) : base.value(name, r, c)
      },
      read: (name, r0, c0, r1, c1, cb) => {
        spend((r1 - r0 + 1) * (c1 - c0 + 1))
        const s = this.sheetIndex(name, this.cur)
        whole(s)
        const set = over.get(s)
        base.read!(name, r0, c0, r1, c1, set ? (v, i, j) => cb(set.has((r0 + i) * MAX_COL + c0 + j) ? valueOf(s, (r0 + i) * MAX_COL + c0 + j) : v, i, j) : cb)
      },
      ask: () => {},
      block: (name, r0, c0, r1, c1, all) => {
        const s = this.sheetIndex(name, this.cur)
        whole(s)
        return touches(s, r0, c0, r1, c1) ? undefined : base.block!(name, r0, c0, r1, c1, all)
      },
      running: (name, r0, c0, r1, c1) => {
        const s = this.sheetIndex(name, this.cur)
        whole(s)
        return touches(s, r0, c0, r1, c1) ? undefined : base.running!(name, r0, c0, r1, c1)
      },
    }
    /** computes a formula of the model with the inputs given, and what it reads before it */
    const run = (id: Id) => {
      if (open.has(id)) throw new NoTable()
      if (depth >= MAX_DEPTH) throw new Deep(id)
      const { sheet: s, key } = at(id)
      const x = this.wb.sheetsData.get(s)!
      const a = this.ast(s, key)
      const dynamic = x.dynamic.has(key)
      const rg = dynamic ? undefined : this.arrayAt(s, key)
      if (!a || (dynamic && x.arrays.has(key))) throw new NoTable()
      spend(FORMULA_COST)
      const prev = this.cur
      this.cur = s
      depth++
      open.add(id)
      try {
        const ctx: EvalContext = { provider, sheet: this.wb.sheets[s]?.name, r: Math.floor(key / MAX_COL), c: key % MAX_COL, strict: true, written: x.formulas.get(key), legacy: !dynamic && !rg }
        const filled = dynamic ? evaluateDynamic(a, ctx) : rg ? evaluateArray(a, ctx, rg.r1 - rg.r0 + 1, rg.c1 - rg.c0 + 1) : [[evaluate(a, ctx)]]
        const v = filled[0][0]
        if ((dynamic && (filled.length > 1 || filled[0].length > 1)) || (v instanceof FormulaError && ctx.missed?.has(v.code))) throw new NoTable()
        // (as a cell holds it: nothing is 0)
        const set = (k: number, v: Value) => known.set(idOf(s, k), shownValue(x, k, v ?? 0))
        if (rg) filled.forEach((row, i) => row.forEach((v, j) => set((rg.r0 + i) * MAX_COL + rg.c0 + j, v)))
        else set(key, v)
      } catch (e) {
        if (e instanceof EvalSignal) throw e
        if (e instanceof UnsupportedFormula) throw new NoTable()
        known.set(id, new FormulaError('#VALUE!'))
      } finally {
        open.delete(id)
        depth--
        this.cur = prev
      }
    }
    /** what a cell at the edge gives with these inputs (a long chain of formulas from its far end, see `MAX_DEPTH`) */
    const result = (key: number): Value => {
      if (!over.get(sheet)!.has(key)) return base.value(undefined, Math.floor(key / MAX_COL), key % MAX_COL) ?? 0
      for (const stack: Id[] = []; ; ) {
        try {
          if (!stack.length) return valueOf(sheet, key) ?? 0
          if (!known.has(stack[stack.length - 1])) run(stack[stack.length - 1])
          stack.pop()
        } catch (e) {
          if (!(e instanceof Deep)) throw e
          stack.push(e.id)
        }
      }
    }

    const [prev, was] = [this.cur, this.at]
    this.cur = sheet
    this.at = undefined
    this.columns = undefined
    this.forget()
    // (no cell changes meanwhile: a range outside the model is read once)
    this.passing = true
    const values = (keys: number[]) => keys.map((key) => this.value(sheet, Math.floor(key / MAX_COL), key % MAX_COL))
    try {
      const [ups, sides] = [values(top), values(left)]
      const out: Value[][] = Array.from({ length: h }, () => new Array<Value>(w))
      const with_ = (...v: Value[]) => {
        given = new Map(input.map((key, i) => [key, v[i]]))
        known = new Map()
      }
      if (both) {
        const [corner] = edge(range, 'corner')
        for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) {
          with_(ups[j], sides[i])
          out[i][j] = result(corner)
        }
      } else if (across) {
        for (let j = 0; j < w; j++) {
          with_(ups[j])
          for (let i = 0; i < h; i++) out[i][j] = result(left[i])
        }
      } else {
        for (let i = 0; i < h; i++) {
          with_(sides[i])
          for (let j = 0; j < w; j++) out[i][j] = result(top[j])
        }
      }
      return out
    } catch (e) {
      if (e instanceof EvalSignal) return undefined
      throw e
    } finally {
      this.cur = prev
      this.at = was
      this.passing = false
      this.columns = undefined
      this.forget()
    }
  }

  /** a recalculation but for the what-if data tables; `wake`: with what is computed at every change */
  private pass(changed: { sheet: number; key: number }[], formulas: { sheet: number; key: number }[], track: boolean, volatile: boolean, wake = true): Set<number> {
    this.index()
    // the cells a formula gave back when it stopped being a dynamic array changed too
    const emptied = this.spilt.splice(0)
    const again = [...this.disturbed(changed, formulas), ...this.remergedOver()]
    if (this.respill) {
      this.respill = false
      for (const [sheet, d] of this.wb.sheetsData) {
        for (const key of d.dynamic) {
          if (this.blockedAt.get(sheet)?.has(key)) continue
          const row = d.rows[Math.floor(key / MAX_COL)]
          const i = row ? colAt(row, key % MAX_COL) : 0
          // (one a version before let spill in a table)
          const area = d.arrays.get(key)
          if (area && this.inTable(sheet, area)) again.push({ sheet, key })
          // (#SPILL!, or a lone 0: what a circle through its spill leaves)
          else if (row && row[i] === key % MAX_COL && ((row[i + 1] === T_ERR && row[i + 2] === '#SPILL!') || (zeroAt(d, key) && !d.arrays.has(key)))) again.push({ sheet, key })
        }
      }
    }
    const gone = this.spilt.splice(0)
    if (emptied.length || gone.length) again.push(...this.unblocked([...emptied, ...gone]))
    again.sort(inOrder)
    this.dirty = new Set()
    const rounds = this.startPass()
    const given = emptied.length || gone.length ? [...changed, ...emptied, ...gone] : changed
    const asked = again.length ? [...formulas, ...again] : formulas
    let reached = this.affected(given, asked, volatile, wake, this.volatile.size ? this.dirty : undefined)
    const owned = this.ownedBy(reached)
    if (owned.length) reached = this.affected([...given, ...owned], asked, volatile, wake, this.volatile.size ? this.dirty : undefined)
    const queue = this.fillsFirst(reached)
    const pending = new Set<Id>(queue)
    this.woken = new Set(this.volatile.size ? queue.filter((id) => !this.dirty.has(id)) : [])
    this.passing = true
    const sheets = new Set<number>()
    const open = new Map<Id, Node>()
    this.track = track
    // (what was kept of the last pass is of the cells as they were then)
    this.forget()
    try {
      for (const id of queue) {
        if (pending.has(id)) this.settle([id], pending, open)
      }
      // The cells a spill filled or emptied, or gave another owner: what reads them was computed before it, or not
      // known to depend on it. All of those are computed in the next round together, so that a circle among them shows.
      for (let round = 0; (this.spilt.length || this.redo.size) && round < 2 * rounds; round++) {
        const more = this.nextRound(round >= rounds, pending, sheets)
        for (const id of more) {
          if (!pending.has(id)) continue
          this.settle([id], pending, open)
        }
        for (const id of more) queue.push(id)
      }
    } finally {
      this.track = true
      this.spilt = []
      this.passing = false
      this.forget()
    }
    for (const id of queue) sheets.add(Number(id.slice(0, id.indexOf(':'))))
    this.queued = queue
    return sheets
  }

  /**
   * The formulas of sheet `d` whose value here says nothing of theirs: those that could not be computed, and all that
   * read them (an IFERROR around one is no more known than it is). By cell.
   */
  unknownIn(d: SheetData): Set<number> {
    const cells: { sheet: number; key: number }[] = []
    let own: number | undefined
    for (const [sheet, x] of this.wb.sheetsData) {
      if (x === d) own = sheet
      for (const key of x.uncomputed) cells.push({ sheet, key })
    }
    const out = new Set(d.uncomputed)
    if (!cells.length) return out
    const indexed = this.indexed
    this.index()
    for (const id of this.affected(cells, [], false, false)) {
      const [sheet, key] = id.split(':').map(Number)
      if (sheet === own) out.add(key)
    }
    if (!indexed) this.invalidate()
    return out
  }

  /**
   * The texts the formulas `formulas` give in `cells` (their own, and those an array formula fills). No cell that is
   * not asked for gets another value, and one asked for only a text. What reads one whose result is not known (`lost`,
   * and those this engine cannot compute) gives none.
   */
  textsOf(formulas: { sheet: number; key: number }[], cells: { sheet: number; key: number }[], lost: { sheet: number; key: number }[]): { sheet: number; key: number; text: string }[] {
    const texts = new Map<Id, string>()
    const doubt = new Marks()
    for (const { sheet, key } of lost) doubt.add(sheet, Math.floor(key / MAX_COL), key % MAX_COL)
    this.onlyTexts = { cells: new Set(cells.map((c) => idOf(c.sheet, c.key))), texts, doubt, misled: new Set() }
    try {
      this.computeMissing(formulas)
    } finally {
      this.onlyTexts = undefined
    }
    return [...texts].map(([id, text]) => ({ ...at(id), text }))
  }

  /** `doubt`: cells asked for whose result could not be had; `misled`: the formulas that read one of them */
  private onlyTexts?: { cells: Set<Id>; texts: Map<Id, string>; doubt: Marks; misled: Set<Id> }

  /** `p` for the formula `id`, which is noted as misled when it reads a cell in doubt */
  private wary(p: CellProvider, id: Id): CellProvider {
    const { doubt, misled } = this.onlyTexts!
    // (after the reading: what is read may have been computed for it)
    const seen = <T>(got: T, on: string | undefined, r0: number, c0: number, r1: number, c1: number): T => {
      if (doubt.any(this.sheetIndex(on, this.cur), r0, c0, r1, c1)) misled.add(id)
      return got
    }
    return {
      ...p,
      chosen: undefined,
      value: (on, r, c) => seen(p.value(on, r, c), on, r, c, r, c),
      read: (on, r0, c0, r1, c1, cb) => seen(p.read!(on, r0, c0, r1, c1, cb), on, r0, c0, r1, c1),
      block: (on, r0, c0, r1, c1, whole) => seen(p.block!(on, r0, c0, r1, c1, whole), on, r0, c0, r1, c1),
      running: (on, r0, c0, r1, c1) => seen(p.running!(on, r0, c0, r1, c1), on, r0, c0, r1, c1),
    }
  }

  /**
   * Formulas whose value is missing or not to be trusted (files written without cached values); `clock`: and those
   * whose value is of the moment (TODAY, NOW, RAND…), with what reads them. Returns the sheets computed in.
   */
  computeMissing(cells: { sheet: number; key: number }[], clock = false): Set<number> {
    if (!cells.length && !clock) return new Set()
    return this.recalc([], cells, false, clock)
  }
}

/**
 * By place in the workbook. Of two formulas that would fill one cell the first computed does, so where several are
 * computed they go in this order: not in the one they were entered in, which a copy opened from the file does not know.
 */
export const inOrder = (a: { sheet: number; key: number }, b: { sheet: number; key: number }) => a.sheet - b.sheet || a.key - b.key

type Axis = 'row' | 'col'
const endOfInput = (input: number[], axis: Axis) => Math.max(...input.map((key) => (axis === 'row' ? Math.floor(key / MAX_COL) : key % MAX_COL)))

/** what follows from the input cells of a data table: the formulas, and by sheet the cells that have another value with other inputs */
interface Model {
  model: Set<Id>
  over: Map<number, Set<number>>
}

/** a data table taken apart: `asked`, the formulas at its edge; `runs`, how many times they are computed */
interface Parts {
  both: boolean
  across: boolean
  h: number
  w: number
  input: number[]
  top: number[]
  left: number[]
  asked: number[]
  runs: number
}

/** undefined: it has no input cell any more, or no room for its edge */
function partsOf({ range, inputs, dt }: DataTable): Parts | undefined {
  const yes = (v: string | undefined) => v === '1' || v === 'true'
  const [both, across] = [yes(dt.dt2D), yes(dt.dtr)]
  const [h, w] = [range.r1 - range.r0 + 1, range.c1 - range.c0 + 1]
  if (inputs.length !== (both ? 2 : 1) || !range.r0 || !range.c0 || h * w * FORMULA_COST > TABLE_WORK) return undefined
  const [top, left] = [[...edge(range, 'top')], [...edge(range, 'left')]]
  return { both, across, h, w, input: inputs.map((i) => i.r0 * MAX_COL + i.c0), top, left, asked: both ? [...edge(range, 'corner')] : across ? left : top, runs: both ? h * w : across ? w : h }
}

/** the cells a data table over `rg` reads beside it: the row above, the column to the left, the cell where they meet */
function* edge(rg: Merge, side: 'top' | 'left' | 'corner'): Generator<number> {
  if (side === 'corner') {
    if (rg.r0 && rg.c0) yield (rg.r0 - 1) * MAX_COL + rg.c0 - 1
  } else if (side === 'top') for (let c = rg.c0; rg.r0 && c <= rg.c1; c++) yield (rg.r0 - 1) * MAX_COL + c
  else for (let r = rg.r0; rg.c0 && r <= rg.r1; r++) yield r * MAX_COL + rg.c0 - 1
}

/** cells that are marked, by sheet and column, to ask whether a range holds one of them */
class Marks {
  private readonly rows = new Map<number, Map<number, number[]>>()

  /** the first of `list` (in order) that is `r` or after it */
  private static from(list: number[], r: number): number {
    let [lo, hi] = [0, list.length]
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (list[mid] < r) lo = mid + 1
      else hi = mid
    }
    return lo
  }

  add(sheet: number, r: number, c: number) {
    let columns = this.rows.get(sheet)
    if (!columns) this.rows.set(sheet, (columns = new Map()))
    const list = columns.get(c)
    if (!list) return void columns.set(c, [r])
    const i = Marks.from(list, r)
    if (list[i] !== r) list.splice(i, 0, r)
  }

  any(sheet: number, r0: number, c0: number, r1: number, c1: number): boolean {
    for (const [c, list] of this.rows.get(sheet) ?? []) if (c >= c0 && c <= c1 && list[Marks.from(list, r0)] <= r1) return true
    return false
  }
}

/** what a formula gave */
interface Result {
  v: Value | undefined
  filled?: Value[][]
  dynamic: boolean
  rg: Merge | undefined
  /** the errors it went on with in place of what the engine does not have or know */
  missed?: Set<string>
}

/** the block of cells that holds both (each starting at its formula's cell) */
function union(a: Merge | undefined, b: Merge | undefined): Merge | undefined {
  return a && b ? { r0: a.r0, c0: a.c0, r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1) } : (a ?? b)
}

/** whether a circle has a dynamic array formula that fills, or would fill, several cells */
function spilling(cells: { d: SheetData; key: number; node: Node }[]): boolean {
  return cells.some((c) => c.d.dynamic.has(c.key) && (!!c.node.want || c.d.arrays.has(c.key)))
}

/** the type and value a cell holds now (undefined: no cell, or a formula not computed yet) */
function held(d: SheetData, key: number): [number, unknown] | undefined {
  if (d.formulas.has(key) && !cached(d, key)) return undefined
  const row = d.rows[Math.floor(key / MAX_COL)]
  const c = key % MAX_COL
  const k = row ? colAt(row, c) : 0
  return row && row[k] === c ? [row[k + 1] as number, row[k + 2]] : undefined
}

/** whether a cell holds the number 0 */
function zeroAt(d: SheetData, key: number): boolean {
  const v = held(d, key)
  return v?.[0] === T_NUM && v[1] === 0
}

/** the first place in numbers in order that is not below `x` */
function lowerBound(list: number[], x: number): number {
  let lo = 0
  let hi = list.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (list[mid] < x) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** whether a formula cell holds a value (read from the file, or computed): not one just typed, shown as its text meanwhile */
function cached(d: SheetData, key: number): boolean {
  const row = d.rows[Math.floor(key / MAX_COL)]
  const c = key % MAX_COL
  if (!row) return false
  for (let k = 0; k < row.length; k += 4) {
    if (row[k] !== c) continue
    const t = row[k + 1]
    // (a formula just typed holds its own text, "=" before it, until it is computed: a text result may start with "=" too)
    return t !== T_EMPTY && !(t === T_STR && row[k + 2] === '=' + d.formulas.get(key))
  }
  return false
}

/** empties a cell (its format stays); false when it held nothing */
function empty(d: SheetData, key: number): boolean {
  const r = Math.floor(key / MAX_COL)
  const c = key % MAX_COL
  if (d.pages && !d.pages.has(r)) return false
  const row = ownRow(d, r)
  if (!row) return false
  const i = colAt(row, c)
  if (i >= row.length || row[i] !== c) return false
  const held = row[i + 1] !== T_EMPTY
  if (held) wrote(d, c)
  if (row[i + 3]) {
    row[i + 1] = T_EMPTY
    row[i + 2] = ''
  } else {
    row.splice(i, 4)
    if (!row.length) d.rows[r] = undefined
  }
  return held
}

/** `v` as the cell `key` holds it: what its format shows of it, in a workbook computed with "precision as displayed" */
function shownValue<V extends Value>(d: SheetData, key: number, v: V): V | number {
  if (typeof v !== 'number' || !d.asShown) return v
  const row = d.rows[Math.floor(key / MAX_COL)]
  const k = row ? colAt(row, key % MAX_COL) : 0
  const style = row && row[k] === key % MAX_COL ? (row[k + 3] as number) : 0
  return style ? d.asShown(v, style) : v
}

/** sets the value of a formula cell; false when it is the one it had */
function store(d: SheetData, key: number, v: Value): boolean {
  const r = Math.floor(key / MAX_COL)
  const c = key % MAX_COL
  // a formula cell was edited: its page is in memory for good
  if (d.pages && !d.pages.has(r)) throw new Error('Row not in memory')
  d.pages?.pin(r)
  let row = ownRow(d, r)
  if (!row) d.rows[r] = row = []
  let t: number
  let val: unknown
  if (v instanceof FormulaError) {
    t = T_ERR
    val = v.code
  } else if (typeof v === 'number') {
    t = T_NUM
    val = Number.isFinite(v) ? shownValue(d, key, v) : 0
  } else if (typeof v === 'boolean') {
    t = T_BOOL
    val = v ? 1 : 0
  } else if (v === null) {
    // (what a query found empty: see `Ev.blanks`)
    t = T_EMPTY
    val = ''
  } else if (v.length > MAX_CELL_TEXT) {
    // as Excel has it: a formula that gives more than a cell holds (`&`, SUBSTITUTE…) is #VALUE!
    t = T_ERR
    val = '#VALUE!'
  } else {
    t = T_STR
    val = v
  }
  for (let k = 0; k < row.length; k += 4) {
    if (row[k] === c) {
      if (row[k + 1] === t && row[k + 2] === val) return false
      wrote(d, c)
      row[k + 1] = t
      row[k + 2] = val
      return true
    }
  }
  let k = 0
  while (k < row.length && (row[k] as number) < c) k += 4
  row.splice(k, 0, c, t, val, 0)
  wrote(d, c)
  return true
}
