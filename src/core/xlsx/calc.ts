/**
 * Workbook recalculation: formula values are kept in the cell entries; after an edit
 * only the dependents (transitively) of the changed cells are re-evaluated.
 */
import {
  EvalSignal,
  evaluate,
  evaluateArray,
  evaluateDynamic,
  evaluateRange,
  FormulaError,
  isVolatile,
  namesIn,
  parseFormula,
  parseStructured,
  references,
  resolveStructured,
  spills,
  UnsupportedFormula,
  type Ast,
  type CellProvider,
  type CellRef,
  type RangeRef,
  type TableInfo,
  type Value,
} from './formula'
import { Cells, keep, work } from './formula/kept'
import { isoToSerial } from './formula/dates'
import { expandShared, formulaAt } from './structure'
import type { Merge } from './types'
import { filteredRow } from './filtered'
import { colAt, ownRow, wrote, MAX_COL, MAX_ROWS, T_BOOL, T_DATE, T_EMPTY, T_ERR, T_NUM, T_SST, T_STR, type SheetData, type XlsxWorkbook } from './workbook'

type Id = string // `${sheet}:${key}`
const idOf = (sheet: number, key: number) => `${sheet}:${key}`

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
  const last = Math.min(g.r1, MAX_ROWS - 1)
  if (last >> FINE <= (g.r0 >> FINE) + MAX_BLOCKS - 1) for (let b = g.r0 >> FINE; b <= last >> FINE; b++) add(ix.fine, b)
  else for (let b = Math.min(g.r0 >> COARSE, MAX_BLOCKS - 1); b <= Math.min(last >> COARSE, MAX_BLOCKS - 1); b++) add(ix.coarse, b)
}

/** what a formula reads, as registered (to take it back when the formula changes) */
interface Reads {
  cells: Id[]
  ranges: RangeDep[]
}

/**
 * Formulas computing one another, nested: past this many the innermost is computed on its own first (see `settle`).
 * A chain of a few hundred would otherwise overflow the stack: a column where every row adds to the one above.
 */
const MAX_DEPTH = 48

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

/** the formula `id` is too deep in the stack to compute now */
class Deep extends EvalSignal {
  constructor(readonly id: Id) {
    super()
  }
}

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
  private cellDeps = new Map<Id, Set<Id>>()
  /** by sheet read */
  private rangeDeps = new Map<number, SheetRanges>()
  private registered = new Map<Id, Reads>()
  /** ranges no formula reads any more, still listed (dropped when they are many) */
  private idle = 0
  /**
   * Formulas computed anew at every change: what they read is only known when they run (INDIRECT, OFFSET), or what
   * they give changes by itself (NOW, RAND). As in Excel.
   */
  private volatile = new Set<Id>()
  /** the cells an array formula fills (other than its own) → the formula's cell: reading one waits for the formula */
  private filledBy = new Map<Id, Id>()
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
  /** cells a spill filled or emptied: what reads them is computed (again) after the formulas of the pass */
  private spilt: { sheet: number; key: number }[] = []
  /** the defined names, parsed (null: text that is not a formula) */
  private nameAsts = new Map<string, Ast | null>()

  constructor(private wb: XlsxWorkbook) {}

  /** the sheets changed (one loaded, added, moved, renamed, deleted) or formulas did under the index: it is built anew */
  invalidate() {
    this.indexed = false
    this.asts.clear()
    this.cellDeps.clear()
    this.rangeDeps.clear()
    this.registered.clear()
    this.volatile.clear()
    this.filledBy.clear()
    this.names.clear()
    this.blockedAt.clear()
    this.respill = true
    this.idle = 0
    this.forget()
  }

  /** the defined names or the tables changed: what the formulas read through them is looked up again */
  namesChanged() {
    this.nameAsts.clear()
    if (this.indexed) this.invalidate()
  }

  /** what a defined name stands for, for a formula on `sheet`: the name local to that sheet first, then the workbook's */
  private defined(name: string, sheet: number): Ast | undefined {
    const list = this.wb.names.get(name.toLowerCase())
    if (!list) return undefined
    // (a name of the workbook may be written with a sheet before it too)
    const def = list.find((d) => d.local === sheet) ?? list.find((d) => d.local === undefined)
    if (!def) return undefined
    const key = `${def.local ?? -1}:${name.toLowerCase()}`
    let a = this.nameAsts.get(key)
    if (a === undefined) {
      try {
        a = parseFormula(def.text)
      } catch {
        // several areas (`S!$B$1,S!$B$2`) are a union, which only parses inside parentheses
        try {
          a = parseFormula(`(${def.text})`)
        } catch {
          a = null
        }
      }
      this.nameAsts.set(key, a)
    }
    return a ?? undefined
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
   * structured references it uses stand for. `volatile` is set when one of them is computed at every change.
   */
  private refs(a: Ast, sheet: number, key: number, acc: { refs: (CellRef | RangeRef)[]; volatile: boolean } = { refs: [], volatile: false }, depth = 0) {
    if (isVolatile(a)) acc.volatile = true
    for (const ref of references(a)) acc.refs.push(ref)
    if (depth > 8 || (!this.wb.names.size && !this.wb.tables.length)) return acc
    const r = Math.floor(key / MAX_COL)
    const c = key % MAX_COL
    const on = this.wb.sheets[sheet]?.name
    for (const n of namesIn(a)) {
      if (!n.call && n.sheet === undefined && n.name.includes('[')) {
        const sr = parseStructured(n.name)
        const tb = sr && this.table(sr.table, sheet, r, c)
        const rg = sr && tb ? resolveStructured(sr, tb, tb.sheet === on ? r : -1) : null
        if (tb && rg && rg !== 'row') acc.refs.push({ sheet: tb.sheet, ...rg })
        continue
      }
      const def = this.defined(n.name, n.sheet !== undefined ? this.sheetIndex(n.sheet, sheet) : sheet)
      if (def) this.refs(def, sheet, key, acc, depth + 1)
      else if (!n.call) {
        const tb = this.table(n.name, sheet, r, c)
        if (tb) acc.refs.push({ sheet: tb.sheet, r0: tb.r0 + tb.headers, c0: tb.c0, r1: Math.max(tb.r0 + tb.headers, tb.r1 - tb.totals), c1: tb.c1 })
      }
    }
    return acc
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
        a = f ? parseFormula(f) : null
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
    const reads: Reads = { cells: [], ranges: [] }
    const read = this.refs(a, sheet, key)
    for (const ref of read.refs) for (const s of this.sheetsOf(ref.sheet, sheet)) {
      if ('r' in ref) {
        const id = idOf(s, ref.r * MAX_COL + ref.c)
        let set = this.cellDeps.get(id)
        if (!set) this.cellDeps.set(id, (set = new Set()))
        set.add(dep)
        reads.cells.push(id)
      } else {
        let sr = this.rangeDeps.get(s)
        if (!sr) this.rangeDeps.set(s, (sr = { byKey: new Map(), cols: new Map(), wide: newIndex() }))
        const k = `${ref.r0}:${ref.c0}:${ref.r1}:${ref.c1}`
        let g = sr.byKey.get(k)
        if (!g) {
          // (a whole column reaches the rows past Excel's last, which a sheet read from a large text file has)
          g = { r0: ref.r0, c0: ref.c0, r1: ref.r1 >= MAX_ROWS - 1 ? Infinity : ref.r1, c1: ref.c1, deps: new Set() }
          sr.byKey.set(k, g)
          if (g.c1 - g.c0 >= NARROW) listRange(sr.wide, g)
          else {
            for (let c = g.c0; c <= g.c1; c++) {
              let ix = sr.cols.get(c)
              if (!ix) sr.cols.set(c, (ix = newIndex()))
              listRange(ix, g)
            }
          }
        } else if (!g.deps.size) this.idle--
        g.deps.add(dep)
        reads.ranges.push(g)
      }
    }
    if (reads.cells.length || reads.ranges.length) this.registered.set(dep, reads)
    if (read.volatile) this.volatile.add(dep)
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
    if (!this.indexed) return
    const id = idOf(sheet, key)
    this.asts.delete(id)
    this.volatile.delete(id)
    const was = this.registered.get(id)
    if (was) {
      this.registered.delete(id)
      for (const c of was.cells) this.cellDeps.get(c)?.delete(id)
      for (const g of was.ranges) if (g.deps.delete(id) && !g.deps.size) this.idle++
    }
    this.addDeps(sheet, key)
    if (this.idle > 8192) this.sweep()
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
        now = spills(parseFormula(f), (name, on) => this.defined(name, on !== undefined ? this.sheetIndex(on, sheet) : sheet))
      } catch {
        now = false
      }
    }
    if (was && !now) this.unspill(sheet, d, key, undefined)
    if (now) d.dynamic.add(key)
    else {
      d.dynamic.delete(key)
      this.blockedAt.get(sheet)?.delete(key)
    }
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
    if (d.dynamic.delete(key)) return this.unspill(sheet, d, key, undefined)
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
        if (empty(d, k)) {
          d.edited.add(k)
          this.spilt.push({ sheet, key: k })
        }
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
    const prev = this.cur
    this.cur = sheet
    // (a list's source is asked for once a cell of its rule: what it reads is kept until the next recalculation, or
    // the index is built anew, as every change of cells ends in one of them)
    this.passing = true
    try {
      const rg = evaluateRange(parseFormula(text), { provider: this.provider(new Set(), new Set()), sheet: this.wb.sheets[sheet]?.name, r, c })
      const s = rg ? this.sheetIndex(rg.sheet, sheet) : -1
      return rg && s >= 0 ? { sheet: s, r0: rg.r0, c0: rg.c0, r1: rg.r1, c1: rg.c1 } : undefined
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

  /** whether a dynamic array formula cannot fill `want`: a cell there holds something that is not its own, a formula, or is merged */
  private obstructed(sheet: number, d: SheetData, id: Id, key: number, want: Merge, prev: Merge | undefined): boolean {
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
    if (prev) {
      for (let r = prev.r0; r <= prev.r1; r++) {
        for (let c = prev.c0; c <= prev.c1; c++) {
          const k = r * MAX_COL + c
          if (k === key || (next && r <= next.r1 && c <= next.c1)) continue
          this.filledBy.delete(idOf(sheet, k))
          if (!d.formulas.has(k) && empty(d, k)) {
            d.edited.add(k)
            this.touched(sheet, c, r)
            this.spilt.push({ sheet, key: k })
          }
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
          this.filledBy.set(idOf(sheet, k), id)
          if (store(d, k, data[r - r0][c - c0])) this.spilt.push({ sheet, key: k })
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
    let waiting = this.blockedAt.get(sheet)
    if (blocked) {
      if (!waiting) this.blockedAt.set(sheet, (waiting = new Map()))
      waiting.set(key, { r0, c0, r1: Math.min(want.r1, MAX_ROWS - 1), c1: Math.min(want.c1, MAX_COL - 1) })
    } else waiting?.delete(key)
  }

  /** drops the ranges no formula reads any more, once they are many (formulas changed over and over, each with its own range) */
  private sweep() {
    for (const [s, sr] of this.rangeDeps) {
      const next: SheetRanges = { byKey: new Map(), cols: new Map(), wide: newIndex() }
      for (const [k, g] of sr.byKey) {
        if (!g.deps.size) continue
        next.byKey.set(k, g)
        if (g.c1 - g.c0 >= NARROW) listRange(next.wide, g)
        else {
          for (let c = g.c0; c <= g.c1; c++) {
            let ix = next.cols.get(c)
            if (!ix) next.cols.set(c, (ix = newIndex()))
            listRange(ix, g)
          }
        }
      }
      this.rangeDeps.set(s, next)
    }
    this.idle = 0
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
    // a row of a page not in memory (a sheet read from its file by pages): the formula gets #VALUE!, not a blank
    if (d?.pages && !d.pages.has(r)) throw new Error('Row not in memory')
    const row = d?.rows[r]
    if (!row) return null
    const k = colAt(row, c)
    return k < row.length && row[k] === c ? this.entryValue(row[k + 1] as number, row[k + 2]) : null
  }

  /**
   * The cells of a block, as `provider.value` gives them one by one, without what that costs per cell (an id made
   * for each, the row searched from its start): a sum down a column of 10 000 rows, in each of 10 000 rows, is fifty
   * million of them. Only the cells holding a formula go the long way (they may be still to compute, or part of a
   * circular reference). Returns whether a cell was one being computed (read as #REF!, for now only).
   */
  private read(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, visiting: Set<Id>, cb: (v: Value, i: number, j: number) => void): boolean {
    const d = this.wb.sheetsData.get(s)
    const filled = this.filledBy.size > 0
    let circular = false
    work.read += (r1 - r0 + 1) * (c1 - c0 + 1)
    for (let r = r0; r <= r1; r++) {
      if (d?.pages && !d.pages.has(r)) throw new Error('Row not in memory')
      let row = d?.rows[r]
      let k = row ? colAt(row, c0) : 0
      const base = r * MAX_COL
      for (let c = c0; c <= c1; c++) {
        let v: Value = null
        if (d && (d.formulas.has(base + c) || (filled && this.filledBy.has(idOf(s, base + c))))) {
          let id = idOf(s, base + c)
          if (filled) id = this.filledBy.get(id) ?? id
          if (visiting.has(id)) {
            v = new FormulaError('#REF!')
            circular = true
          } else {
            if (pending.has(id)) this.compute(id, pending, visiting)
            v = this.value(s, r, c)
          }
          // computing may have given the row cells
          row = d.rows[r]
          k = row ? colAt(row, c + 1) : 0
        } else if (row && k < row.length && row[k] === c) {
          v = this.entryValue(row[k + 1] as number, row[k + 2])
          k += 4
        }
        cb(v, r - r0, c - c0)
      }
    }
    return circular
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
  private block(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, visiting: Set<Id>, whole: boolean): Value[][] | undefined {
    const wide = c1 - c0 >= KEPT_COLS
    if (!this.passing || (wide && (!whole || c1 - c0 >= WIDE_COLS))) return undefined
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
    const circular = this.read(s, r0, c0, r1, c1, pending, visiting, (v, _i, j) => {
      row.push(v)
      if (j === last) {
        rows.push(row)
        row = []
      }
    })
    // (what a circular reference reads is #REF! while it is computed, not after)
    if (circular) return rows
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
  private run(s: number, r0: number, c0: number, r1: number, c1: number, pending: Set<Id>, visiting: Set<Id>): Cells | undefined {
    const h = r1 - r0 + 1
    const w = c1 - c0 + 1
    if (!this.passing || h < RUN_ROWS || w > KEPT_COLS) return undefined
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
      let circular = false
      try {
        circular = this.read(s, r, c0, r, c1, pending, visiting, (v) => {
          if (v instanceof FormulaError) throw new Stop()
          row.push(v)
        })
      } catch (e) {
        if (e instanceof Stop) return this.unasked(range)
        throw e
      }
      if (circular || run.stale) return this.unasked(range)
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

  private provider(pending: Set<Id>, visiting: Set<Id>): CellProvider {
    return {
      value: (sheetName, r, c) => {
        const s = this.sheetIndex(sheetName, this.cur)
        if (s < 0) return new FormulaError('#REF!')
        let id = idOf(s, r * MAX_COL + c)
        // a cell an array formula fills has its value once that formula is computed
        if (this.filledBy.size) id = this.filledBy.get(id) ?? id
        // circular reference: an error, not the cell's previous value (which would make results depend on history)
        if (visiting.has(id)) return new FormulaError('#REF!')
        if (pending.has(id)) this.compute(id, pending, visiting)
        return this.value(s, r, c)
      },
      read: (sheetName, r0, c0, r1, c1, cb) => {
        const s = this.sheetIndex(sheetName, this.cur)
        if (s >= 0) return void this.read(s, r0, c0, r1, c1, pending, visiting, cb)
        const err = new FormulaError('#REF!')
        for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) cb(err, r - r0, c - c0)
      },
      block: (sheetName, r0, c0, r1, c1, whole) => {
        const s = this.sheetIndex(sheetName, this.cur)
        return s < 0 ? undefined : this.block(s, r0, c0, r1, c1, pending, visiting, !!whole)
      },
      running: (sheetName, r0, c0, r1, c1) => {
        const s = this.sheetIndex(sheetName, this.cur)
        return s < 0 ? undefined : this.run(s, r0, c0, r1, c1, pending, visiting)
      },
      bounds: (sheetName) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        return { rows: (d?.maxRow ?? -1) + 1, cols: (d?.maxCol ?? -1) + 1 }
      },
      hasSheet: (name) => this.sheetIndex(name, -1) >= 0,
      date1904: this.wb.date1904,
      sheetNames: () => this.wb.sheets.map((s) => s.name),
      formula: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        return d ? formulaAt(d, r * MAX_COL + c) : undefined
      },
      name: (name, sheetName) => this.defined(name, this.sheetIndex(sheetName, this.cur)),
      table: (name, sheetName, r, c) => this.table(name, this.sheetIndex(sheetName, this.cur), r, c),
      rowHidden: (sheetName, r, filtered) => {
        const s = this.sheetIndex(sheetName, this.cur)
        const d = this.wb.sheetsData.get(s)
        if (!d?.rowAttrs.get(r)?.hidden) return false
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
        const f = d && d.formulas.size ? formulaAt(d, r * MAX_COL + c) : undefined
        return f !== undefined && /(?:^|[^A-Za-z0-9_.])(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(f)
      },
      cellInfo: (sheetName, r, c) => {
        const d = this.wb.sheetsData.get(this.sheetIndex(sheetName, this.cur))
        const row = d?.rows[r]
        const k = row ? colAt(row, c) : 0
        const xf = this.wb.styles.xfs[row && k < row.length && row[k] === c ? (row[k + 3] as number) : 0]
        const col = d?.colInfo.find((ci) => c >= ci.min && c <= ci.max)
        return { format: xf?.numFmt, align: xf?.hAlign, locked: xf?.locked, width: col ? col.w / 7 : undefined }
      },
    }
  }

  private cur = 0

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
    const provider = this.provider(new Set(), new Set())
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

  private compute(id: Id, pending: Set<Id>, visiting: Set<Id>) {
    const [sheet, key] = id.split(':').map(Number)
    const d = this.wb.sheetsData.get(sheet)
    if (!d || !d.formulas.has(key)) {
      pending.delete(id)
      return
    }
    if (this.depth >= MAX_DEPTH) throw new Deep(id)
    pending.delete(id)
    visiting.add(id)
    const a = this.ast(sheet, key)
    const prev = this.cur
    this.cur = sheet
    this.depth++
    let v: Value | undefined
    const dynamic = d.dynamic.has(key)
    const rg = dynamic ? undefined : this.arrayAt(sheet, key)
    let filled: Value[][] | undefined
    try {
      // text the parser does not read (a reference to another workbook…) is not computed either
      if (!a) throw new UnsupportedFormula()
      const ctx = { provider: this.provider(pending, visiting), sheet: this.wb.sheets[sheet]?.name, r: Math.floor(key / MAX_COL), c: key % MAX_COL, strict: true, legacy: !dynamic && !rg }
      if (dynamic) {
        filled = evaluateDynamic(a, ctx)
        v = filled[0][0]
      } else if (rg) {
        filled = evaluateArray(a, ctx, rg.r1 - rg.r0 + 1, rg.c1 - rg.c0 + 1)
        v = filled[0][0]
      } else v = evaluate(a, ctx)
    } catch (e) {
      if (e instanceof Deep) {
        // not computed: as it was, for the next try
        pending.add(id)
        throw e
      }
      v = e instanceof UnsupportedFormula ? undefined : new FormulaError('#VALUE!')
    } finally {
      this.depth--
      this.cur = prev
      visiting.delete(id)
    }
    // a function this engine does not have, a defined name: the value the file holds is the best there is. One the
    // engine computed in its place (#NAME?) would be saved over it, and read by what does not compute for itself.
    if (v === undefined) {
      if (cached(d, key)) return
      v = new FormulaError('#NAME?')
      filled = undefined
    }
    // a dynamic array formula gives the cells next to it their values, as many as it has
    if (dynamic) return this.spill(sheet, d, key, filled ?? [[v]])
    store(d, key, v)
    this.noted(d, key)
    this.touched(sheet, key % MAX_COL, Math.floor(key / MAX_COL))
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

  /**
   * Computes `start` and what it reads. Formulas nested too deep are computed from the innermost out: `stack` holds
   * the ones given up for now, each read (through others) by the one under it. So what the top one reads is never
   * one of those below, unless the reference is circular: they are `visiting` meanwhile, and read as such.
   */
  private settle(start: Id, pending: Set<Id>, visiting: Set<Id>) {
    const stack: Id[] = [start]
    while (stack.length) {
      const id = stack[stack.length - 1]
      visiting.delete(id)
      if (!pending.has(id)) {
        stack.pop()
        continue
      }
      try {
        this.depth = 0
        this.compute(id, pending, visiting)
        stack.pop()
      } catch (e) {
        if (!(e instanceof Deep)) throw e
        visiting.add(id)
        stack.push(e.id)
      }
    }
  }

  /**
   * The rows that computing the formulas a change touches would read: the formulas given (added: their text, not yet
   * in the sheet) and those depending on the changed cells. For sheets read from their file by pages, to have those
   * rows in memory first.
   */
  reads(changed: { sheet: number; key: number }[], added: { sheet: number; key: number; text: string }[]): { sheet: number; r0: number; r1: number }[] {
    this.index()
    const out: { sheet: number; r0: number; r1: number }[] = []
    const collect = (a: Ast, self: number, key: number) => {
      for (const ref of this.refs(a, self, key).refs) for (const s of this.sheetsOf(ref.sheet, self)) {
        const max = this.wb.sheetsData.get(s)?.maxRow ?? -1
        if ('r' in ref) out.push({ sheet: s, r0: ref.r, r1: ref.r })
        else out.push({ sheet: s, r0: ref.r0, r1: ref.r1 >= MAX_ROWS - 1 ? max : Math.min(ref.r1, max) })
      }
    }
    for (const f of added) {
      try {
        collect(parseFormula(f.text), f.sheet, f.key)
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
  private affected(changed: { sheet: number; key: number }[], formulas: { sheet: number; key: number }[], volatile = false, wake = true): Id[] {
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
        for (const dep of this.cellDeps.get(id) ?? []) {
          push(dep)
          todo.push(dep)
        }
        const sr = this.rangeDeps.get(s)
        if (sr) {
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

  /**
   * Evaluates the given formula cells and everything that depends on the changed cells. `track`: the cells computed
   * are noted for the next save (not when the values are those a file left out).
   */
  recalc(changed: { sheet: number; key: number }[], formulas: { sheet: number; key: number }[] = [], track = true, volatile = false): Set<number> {
    this.index()
    // the cells a formula gave back when it stopped being a dynamic array changed too
    const emptied = this.spilt.splice(0)
    const again = this.disturbed(changed, formulas)
    if (this.respill) {
      this.respill = false
      for (const [sheet, d] of this.wb.sheetsData) {
        for (const key of d.dynamic) {
          if (this.blockedAt.get(sheet)?.has(key)) continue
          const row = d.rows[Math.floor(key / MAX_COL)]
          const i = row ? colAt(row, key % MAX_COL) : 0
          if (row && row[i] === key % MAX_COL && row[i + 1] === T_ERR && row[i + 2] === '#SPILL!') again.push({ sheet, key })
        }
      }
    }
    const gone = this.spilt.splice(0)
    if (emptied.length || gone.length) again.push(...this.unblocked([...emptied, ...gone]))
    again.sort(inOrder)
    const queue = this.fillsFirst(this.affected(emptied.length || gone.length ? [...changed, ...emptied, ...gone] : changed, again.length ? [...formulas, ...again] : formulas, volatile))
    const pending = new Set<Id>(queue)
    this.passing = true
    const sheets = new Set<number>()
    const visiting = new Set<Id>()
    this.track = track
    // (what was kept of the last pass is of the cells as they were then)
    this.forget()
    try {
      for (const id of queue) {
        if (!pending.has(id)) continue
        this.settle(id, pending, visiting)
      }
      // The cells a spill filled or emptied: what reads them was computed before it, or not known to depend on it.
      // (A formula that reads what it spills goes round a few times and stops.)
      for (let round = 0; this.spilt.length && round < 8; round++) {
        const cells = this.spilt.splice(0)
        for (const c of cells) sheets.add(c.sheet)
        // (and the formulas that could not fill one of those cells)
        const more = this.fillsFirst(this.affected(cells, this.unblocked(cells), false, false))
        for (const id of more) pending.add(id)
        // (those are to be computed again: what stands for reading them is let go, and reading computes them first)
        this.forgetRead()
        for (const id of more) {
          if (!pending.has(id)) continue
          this.settle(id, pending, visiting)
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
    return sheets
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
    val = Number.isFinite(v) ? v : 0
  } else if (typeof v === 'boolean') {
    t = T_BOOL
    val = v ? 1 : 0
  } else if (v === null) {
    t = T_NUM
    val = 0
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
