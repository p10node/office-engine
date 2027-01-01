/** Cells as text on the clipboard: tab separated, a line per row, as spreadsheet programs write and read them. */
import { isRuns, type RowRuns } from './filtered'
import { columnRenamer, dropSheetInFormula, landed, landing, moveRefsInFormula, renameSheetInFormula, shiftFormula, shiftFormulaBy, translateFormula, type Lost, type MoveOp, type ShiftOp } from './formula'
import { MAX_COL, MAX_TEXT_ROWS } from './limits'
import type { ClipCell, HeaderRename, Range, Relocation, XlsxClip, XlsxEditResult } from './types'

/** the block of cells a cut is to move when it is pasted: its sheet (part path), top left cell and size */
export interface CutSource {
  sheet: string
  r0: number
  c0: number
  h: number
  w: number
}

/**
 * Where the cells of a cut are after a change made before it is pasted (by anyone: here, by undo or redo, in a room
 * by another copy). Null: they are not one block any more (rows or columns inserted or deleted among them, sorted,
 * partly moved or written over by a move, their sheet deleted), so the paste is a plain one of what the clip holds.
 */
export function cutAfter(cut: CutSource, change: Relocation): CutSource | null {
  const { r0, c0, h, w } = cut
  const g: Range = { r0, c0, r1: r0 + h - 1, c1: c0 + w - 1 }
  const meets = (a: Range) => a.r0 <= g.r1 && a.r1 >= g.r0 && a.c0 <= g.c1 && a.c1 >= g.c0
  switch (change.kind) {
    case 'drop':
      return change.sheet === cut.sheet ? null : cut
    case 'sort':
      return change.sheet === cut.sheet && meets(change.range) ? null : cut
    case 'shift': {
      if (change.sheet !== cut.sheet) return cut
      const { at, n } = change
      const [first, last] = change.axis === 'row' ? [g.r0, g.r1] : [g.c0, g.c1]
      // all of it after what was inserted or deleted goes along; all of it before stays
      if (n > 0 ? at > first && at <= last : at <= last && at - n > first) return null
      if (first < at) return cut
      return change.axis === 'row' ? { ...cut, r0: r0 + n } : { ...cut, c0: c0 + n }
    }
    case 'move': {
      const { range, dr, dc, lost } = change
      const move = { r0: range.r0, c0: range.c0, dr, dc, lost }
      if (change.from === cut.sheet && g.r0 >= range.r0 && g.r1 <= range.r1 && g.c0 >= range.c0 && g.c1 <= range.c1) {
        const to = landed(move, g)
        return to && to.r1 - to.r0 === h - 1 && to.c1 - to.c0 === w - 1 ? { ...cut, sheet: change.to, r0: to.r0, c0: to.c0 } : null
      }
      return (change.from === cut.sheet && meets(range)) || (change.to === cut.sheet && meets(landing(move, range))) ? null : cut
    }
  }
}

/*
 * A cut is pending while its cells are as they were cut: they stay where they are until the paste. A change elsewhere
 * carries it along: where the block is, and what the formulas cut read. A change in those cells ends the move for good
 * (`at` null). The editor ends it with any edit of cells of its own as well: what it carries there is what others in a
 * room do, and what writes no cell.
 */

/** what references among the cut cells are written on: a name no sheet can have, so no later change takes them */
const AMONG = '*'

export interface PendingCut {
  /**
   * Set for cells copied (`copiedBlock`): the row each row of `cells` is at now, and the column each column is at.
   * `lost`: those deleted since. A copy does not end: what is deleted is pasted as it was.
   */
  lines?: CopyLines
  /** where the block is; null: the move has ended */
  at: CutSource | null
  /** the block as it was cut */
  block: Range
  /** the sheet the formulas are read on: its path and name */
  sheet: string
  name: string
  /** the sheet whose own names the formulas use, where that is another by now: the one the cells were on first (its path) */
  names?: string
  cells: ClipCell[][]
  /**
   * The cut as it was before each of the last changes of this copy that moved cells, oldest first: an Undo of the last
   * one puts its block and formulas back. (Carried back through the change instead, a formula would not get back what
   * a delete took out of it: so it is past the ones kept.) A change by someone else in a room empties the list: from
   * there on every change is carried, an Undo too.
   */
  before?: Omit<PendingCut, 'before'>[]
}

export interface CopyLines {
  rows: number[]
  cols: number[]
  /** indexes into `rows` and `cols` */
  lostRows?: ReadonlySet<number>
  lostCols?: ReadonlySet<number>
}

/** how many states of a cut are kept: as many as there can be to undo, fewer of a large block */
const keptOf = (block: Range) => Math.min(200, Math.max(1, Math.floor(1_000_000 / ((block.r1 - block.r0 + 1) * (block.c1 - block.c0 + 1)))))

/** a copied cell with its formula and the place its link names mapped; the cell itself where both stay as they are */
export function mappedClip(cell: ClipCell, map: (f: string, keep?: boolean) => string): ClipCell {
  if (!cell) return cell
  const [f, held] = [cell[3], cell[5]]
  const at = held?.link?.at
  const to = typeof f !== 'string' ? f : map(f)
  // (a place in the workbook is read as a formula is, and goes on naming its sheet: `keep`)
  const goes = typeof at !== 'string' ? at : map(at, true)
  if (to === f && goes === at) return cell
  const out: NonNullable<ClipCell> = [...cell]
  out[3] = to
  if (goes !== at) out[5] = { ...held!, link: { ...held!.link, at: goes } }
  return out
}

/** the cells with their formulas mapped. A row whose formulas stay as they are is the same row: the states kept share it. */
const mapClip = (cells: ClipCell[][], map: (f: string, keep: boolean | undefined, i: number, j: number) => string): ClipCell[][] =>
  cells.map((row, r) => {
    let out = row
    row.forEach((c, i) => {
      const to = mappedClip(c, (f, keep) => map(f, keep, r, i))
      if (to === c) return
      if (out === row) out = row.slice()
      out[i] = to
    })
    return out
  })

export function pendingCut(cells: ClipCell[][], sheet: string, name: string, r0: number, c0: number, lost?: Lost): PendingCut {
  const block = cutFrom({ from: { r0, c0, lost }, cells })
  const among: MoveOp = { from: name, to: AMONG, ...block, dr: 0, dc: 0 }
  return { at: { sheet, r0, c0, h: block.r1 - r0 + 1, w: block.c1 - c0 + 1 }, block, sheet, name, cells: mapClip(cells, (f, keep) => moveRefsInFormula(f, among, name, name, keep)) }
}

/**
 * The cells of a cut as they are moved: with the formulas the sheet hides, which a copy of them does not have. `open`:
 * those `cells` for a sheet that is not protected, where the formulas would be read: their values instead.
 */
export function movedCells(clip: XlsxClip, open?: ClipCell[][]): ClipCell[][] {
  const cells = open ?? clip.cells
  if (!clip.hidden) return cells
  const out = cells.map((row) => row.slice())
  for (const [i, j, cell] of clip.hidden) out[i][j] = open ? clip.cells[i][j] : cell
  return out
}

/** cells copied, as a cut waiting to be pasted: followed for where they are, not for what they read */
export const copiedCells = ({ sheet, range: g }: XlsxClip): PendingCut => ({ at: { sheet, r0: g.r0, c0: g.c0, h: g.r1 - g.r0 + 1, w: g.c1 - g.c0 + 1 }, block: g, sheet, name: '', cells: [] })

/**
 * Cells copied, as they are kept until the next copy. Carried through changes like a pending cut (`carryCut`,
 * `cutEdited`), they read what the cells they were copied from read: a paste of them is a copy made at that moment.
 */
export function copiedBlock({ sheet, range: g, cells, rows }: XlsxClip, name: string): PendingCut {
  const w = cells.reduce((m, row) => Math.max(m, row.length), 0)
  const lines = { rows: rows ?? cells.map((_, i) => g.r0 + i), cols: Array.from({ length: w }, (_, j) => g.c0 + j) }
  return { at: null, block: g, sheet, name, cells, lines }
}

/**
 * Cells copied as a paste writes them: its formulas are moved from row `rows[i]` and column `c0 + j`. (Columns
 * inserted among those copied leave them further apart than the block is: the formulas make up for it.)
 */
export function pasteCopy({ sheet, names, cells, lines }: PendingCut): { cells: ClipCell[][]; sheet: string; names?: string; rows: number[]; c0: number } {
  const { rows, cols } = lines!
  const c0 = cols.reduce((m, c, j) => Math.max(m, c - j), 0)
  return { cells: cols.every((c, j) => c - j === c0) ? cells : cells.map((row) => row.map((x, j) => shiftedClip(x, 0, c0 + j - cols[j]))), sheet, ...(names !== undefined ? { names } : {}), rows, c0 }
}

/** what a change does to the formulas of cells copied: a shift (the lines gone by then), or else each in its own way */
type Step = { shift: ShiftOp & { sheet: string }; lines: CopyLines } | { map: (f: string, keep: boolean | undefined, i: number, j: number) => string }

/** `names` of cells that went from their sheet to sheet `to` */
const namesOf = (at: Pick<PendingCut, 'sheet' | 'names'>, to: string) => (at.sheet === to ? {} : { names: at.names ?? at.sheet })

/** `sheet` and `names` of cells when sheet `gone` is deleted: a path that no sheet has, as the next one added may get its path */
const without = (at: Pick<PendingCut, 'sheet' | 'names'>, gone: string) => ({ sheet: at.sheet === gone ? '' : at.sheet, ...(at.names === gone ? { names: '' } : {}) })

/** where cells copied are: their sheet and lines */
type Copied = Pick<PendingCut, 'sheet' | 'name' | 'names'> & { lines: CopyLines }

/**
 * What a change does to cells copied: where they are then, and what becomes of their formulas. The cells are not
 * looked at, so that changes can be taken one after another and the formulas gone through once.
 */
function copyStep(copy: Copied, change: CutChange, nameOf: (path: string) => string | undefined): { copy: Copied; step?: Step } {
  const { lines } = copy
  const { rows, cols } = lines
  const name = (path: string) => (path === copy.sheet ? copy.name : nameOf(path))
  if (change.kind === 'rename') return { copy: change.sheet === copy.sheet ? { ...copy, name: change.name } : copy, step: { map: (f) => renameSheetInFormula(f, change.was, change.name) } }
  if (change.kind === 'columns') {
    // (a reference without a table's name is of the table its cell was copied from)
    const rename = columnRenamer(change.renames)
    const here = (r: number, c: number) => change.renames.find((x) => x.sheet === copy.sheet && r >= x.area.r0 && r <= x.area.r1 && c >= x.area.c0 && c <= x.area.c1)?.table
    return { copy, step: { map: (f, keep, i, j) => (keep ? f : rename(f, here(rows[i], cols[j]))) } }
  }
  if (change.kind === 'drop') {
    const gone = name(change.sheet)
    // (copied from the sheet deleted: the next one to have its file name is another)
    return { copy: change.sheet === copy.sheet || change.sheet === copy.names ? { ...copy, ...without(copy, change.sheet) } : copy, ...(gone === undefined ? {} : { step: { map: (f: string) => dropSheetInFormula(f, gone, change.order) } }) }
  }
  // (a sort puts the cells of a copy elsewhere and moves their relative references with them: pasted, they are the same)
  if (change.kind === 'sort') return { copy }
  if (change.kind === 'shift') {
    const on = name(change.sheet)
    if (on === undefined) return { copy }
    const { axis, at, n, rows: long } = change
    let next = lines
    if (change.sheet === copy.sheet) {
      const [was, key] = axis === 'row' ? [rows, 'lostRows' as const] : [cols, 'lostCols' as const]
      let lost = lines[key]
      const now = was.map((p, i) => {
        if (lost?.has(i) || p < at) return p
        if (n < 0 && p < at - n) {
          if (lost === lines[key]) lost = new Set(lost)
          ;(lost as Set<number>).add(i)
          return p
        }
        return p + n
      })
      next = { ...lines, [axis === 'row' ? 'rows' : 'cols']: now, ...(lost ? { [key]: lost } : {}) }
    }
    return { copy: { ...copy, lines: next }, step: { shift: { sheet: on, formulaSheet: copy.name, axis, at, delta: n, rows: long }, lines: next } }
  }
  const [from, to] = [name(change.from), name(change.to)]
  if (from === undefined || to === undefined) return { copy }
  const { range: g, dr, dc, lost } = change
  const op: MoveOp = { from, to, ...g, dr, dc, lost }
  // (the place a link names, `keep`, stays one when it is written over)
  const lands = (keep?: boolean) => !!change.over && !keep
  const within = (r: number, c: number, by = 0, over = 0) => r >= g.r0 + by && r <= g.r1 + by && c >= g.c0 + over && c <= g.c1 + over
  const live = (list: number[], lost?: ReadonlySet<number>) => list.filter((_, i) => !lost?.has(i))
  const [rs, cs] = [live(rows, lines.lostRows), live(cols, lines.lostCols)]
  // all of them moved: the copy is of the cells where they are now
  if (change.from === copy.sheet && !lost && rs.length && cs.length && rs.every((r) => cs.every((c) => within(r, c)))) {
    return { copy: { sheet: change.to, name: to, ...namesOf(copy, change.to), lines: { ...lines, rows: rows.map((r) => r + dr), cols: cols.map((c) => c + dc) } }, step: { map: (f, keep) => moveRefsInFormula(f, { ...op, over: lands(keep) }, to, copy.name, keep) } }
  }
  // else those that stayed read what they read now; those moved away or written over are pasted as they were
  const gone = (i: number, j: number) => !!lines.lostRows?.has(i) || !!lines.lostCols?.has(j) || (change.from === copy.sheet && within(rows[i], cols[j])) || (change.to === copy.sheet && within(rows[i], cols[j], dr, dc))
  return { copy, step: { map: (f, keep, i, j) => moveRefsInFormula(f, { ...op, fixed: !keep && gone(i, j), over: lands(keep) }, copy.name, copy.name, keep) } }
}

/** the formula of cell (i, j) through `steps`: shifts that follow each other are made in one reading of it */
function through(steps: Step[]): (f: string, keep: boolean | undefined, i: number, j: number) => string {
  const runs: (Extract<Step, { map: unknown }>['map'])[] = []
  for (let k = 0; k < steps.length; ) {
    const step = steps[k]
    if ('map' in step) {
      runs.push(step.map)
      k++
      continue
    }
    const ops: ShiftOp[] = []
    const then: CopyLines[] = []
    for (let x = steps[k]; x && 'shift' in x; x = steps[++k]) ops.push(x.shift), then.push(x.lines)
    // (the place a link names, `keep`, is no distance from its cell: it follows, also where the cell is no more)
    runs.push((f, keep, i, j) => shiftFormulaBy(f, ops, (n) => !keep && (then[n].lostRows?.has(i) || then[n].lostCols?.has(j))))
  }
  return runs.length === 1 ? runs[0] : (f, keep, i, j) => runs.reduce((x, run) => run(x, keep, i, j), f)
}

/** an edit made since cells were copied, and the sheets there were before it */
export interface CopyChange {
  res: Pick<XlsxEditResult, 'relocated' | 'renamed' | 'sheets' | 'remote' | 'undone'>
  sheets: { path: string; name: string }[]
}

/**
 * The edits made since cells were copied that may have changed them. `sealed`: how many of them no Undo made here
 * takes back any more. `lost`: there were more than are kept, so the cells cannot be told any longer.
 */
export interface CopyChanges {
  list: CopyChange[]
  sealed: number
  lost?: boolean
}

export const COPY_CHANGES = 1000

/** two shifts that are one, exactly: rows put in among those just put in, or taken out around those just taken out */
function oneShift(a: Relocation | undefined, b: Relocation | undefined): Relocation | undefined {
  if (a?.kind !== 'shift' || b?.kind !== 'shift' || a.sheet !== b.sheet || a.axis !== b.axis) return
  if (a.n > 0 && b.n > 0 && b.at >= a.at && b.at <= a.at + a.n) return { ...a, n: a.n + b.n }
  if (a.n < 0 && b.n < 0 && b.at <= a.at && a.at <= b.at - b.n) return { ...b, n: a.n + b.n }
}

/** notes an edit for cells copied before it. Whether it changed what is noted. */
export function noteChange(changes: CopyChanges, { res, sheets }: CopyChange): boolean {
  if (changes.lost) return false
  const { list } = changes
  const renames = !!res.sheets?.some((s) => sheets.some((x) => x.path === s.path && x.name !== s.name))
  if (res.remote) changes.sealed = list.length
  if (!res.relocated && !res.renamed?.length && !renames) return false
  const last = list[list.length - 1]
  let next: CopyChange | null = { res, sheets }
  // (an Undo takes back the last change that moved cells: it is as if neither had been made)
  const back = !!(res.undone && res.relocated && list.length > changes.sealed && last.res.relocated)
  if (back) {
    list.pop()
    next = renames || res.renamed?.length ? { res: { ...res, relocated: undefined }, sheets } : null
  } else if (res.remote && last?.res.remote && !renames && !res.renamed?.length && !last.res.renamed?.length && !last.res.sheets) {
    // (those of others are never taken back: two of a kind are kept as one)
    const one = oneShift(last.res.relocated, res.relocated)
    if (one) {
      list[list.length - 1] = { res: { ...last.res, relocated: one }, sheets: last.sheets }
      return true
    }
  }
  if (next) list.push(next)
  // (an Undo of what was done before the copy is a change like any other, and what came before it stays)
  if (res.remote || (res.undone && res.relocated && !back)) changes.sealed = list.length
  if (list.length > COPY_CHANGES) Object.assign(changes, { list: [], sealed: 0, lost: true })
  return true
}

/**
 * `copy` through the edits made since it was taken, as `cutEdited` would take them one by one, the cells gone through
 * once. Yields every few hundred of them, for the caller to let others run.
 */
export function* carriedCopy(copy: PendingCut, changes: readonly CopyChange[]): Generator<void, PendingCut> {
  let now: Copied = { sheet: copy.sheet, name: copy.name, lines: copy.lines! }
  const steps: Step[] = []
  for (const { res, sheets } of changes) {
    const nameOf = (path: string) => sheets.find((s) => s.path === path)?.name
    const todo: CutChange[] = res.relocated ? [res.relocated] : []
    if (res.renamed?.length) todo.push({ kind: 'columns', renames: res.renamed })
    for (const s of res.sheets ?? []) {
      const was = nameOf(s.path)
      if (was !== undefined && was !== s.name) todo.push({ kind: 'rename', sheet: s.path, was, name: s.name })
    }
    for (const change of todo) {
      const made = copyStep(now, change, nameOf)
      now = made.copy
      if (made.step) steps.push(made.step)
    }
    yield
  }
  if (!steps.length) return { ...copy, ...now }
  const map = through(steps)
  const cells: ClipCell[][] = []
  let done = 0
  for (let r = 0; r < copy.cells.length; r++) {
    cells.push(mapClip([copy.cells[r]], (f, keep, _, j) => map(f, keep, r, j))[0])
    done += copy.cells[r].length
    if (done >= 200) {
      done = 0
      yield
    }
  }
  return { ...copy, ...now, cells }
}

/** where cells were cut, as a paste of them says it */
type CutPlace = { r0: number; c0: number; lost?: Lost }

/** the lines of cells cut that a paste does not have (`from.lost`); none where a peer sent something else in their place */
export function lostLines({ lost }: CutPlace): Lost | undefined {
  return lost && isRuns(lost.rows, MAX_TEXT_ROWS) && isRuns(lost.cols, MAX_COL) ? lost : undefined
}

/** the block cut of which `h` rows and `w` columns are pasted: with the lines of it that are not */
export function cutOf(from: CutPlace, h: number, w: number): Range {
  const lost = lostLines(from)
  const all = (n: number, runs: RowRuns = []) => runs.reduce((k, [a, b]) => (a <= k ? k + b - a + 1 : k), n)
  return { r0: from.r0, c0: from.c0, r1: from.r0 + all(h, lost?.rows) - 1, c1: from.c0 + all(w, lost?.cols) - 1 }
}

/** the cells that a paste of cells cut takes away: from where they are, as large as the block it carries */
export function cutFrom({ from, cells }: { from: CutPlace; cells: ClipCell[][] }): Range {
  return cutOf(from, cells.length, cells.reduce((m, row) => Math.max(m, row.length), 0))
}

/** `cutFrom` with the empty rows and columns the selection ended in (`size`): a table with an empty last row lies whole in it */
export function cutBlock(op: { from: CutPlace; cells: ClipCell[][]; size?: unknown }): Range {
  const { h, w } = blockSize(op.cells, op.size, op.from.r0, op.from.c0, MAX_TEXT_ROWS)
  return cutOf(op.from, h, w)
}

/** cells cut from the sheet at path `sheet`, named `name`, once clearing them there renamed columns of a table (its header cells were among them) */
export function clearedClip(cells: ClipCell[][], from: { sheet: string; r0: number; c0: number }, name: string, renames: HeaderRename[]): ClipCell[][] {
  return pasteCut(carryCut(pendingCut(cells, from.sheet, name, from.r0, from.c0), { kind: 'columns', renames }, () => undefined), from, name)
}

/** what the paste of cells cut changed, `res`, with what clearing them where they were did */
export const withCleared = (res: XlsxEditResult, cleared: XlsxEditResult | null | undefined): XlsxEditResult =>
  cleared ? { ...res, recalc: [...new Set([...(res.recalc ?? []), ...(cleared.recalc ?? []), cleared.sheet])] } : res

/** the formulas of a paste for cells whose top left one is `to`, on the sheet named `here` (`lost`: the lines of the block that are not pasted) */
export function pasteCut(cut: PendingCut, to: { r0: number; c0: number }, here: string, lost?: Lost): ClipCell[][] {
  const back: MoveOp = { from: AMONG, to: here, ...cut.block, dr: to.r0 - cut.block.r0, dc: to.c0 - cut.block.c0, lost }
  return mapClip(cut.cells, (f, keep) => moveRefsInFormula(f, back, here, cut.name, keep))
}

/** a change of the sheets' cells or names, as a pending cut is told of it */
export type CutChange = Relocation | { kind: 'rename'; sheet: string; was: string; name: string } | { kind: 'columns'; renames: HeaderRename[] }

/** the pending cut after a change elsewhere, or after one that ends the move. `nameOf`: a sheet's name before it. */
export function carryCut(cut: PendingCut, change: CutChange, nameOf: (path: string) => string | undefined): PendingCut {
  if (cut.lines) {
    const was = { sheet: cut.sheet, name: cut.name, names: cut.names, lines: cut.lines }
    const { copy, step } = copyStep(was, change, nameOf)
    if (copy === was && !step) return cut
    return { ...cut, ...copy, cells: step ? mapClip(cut.cells, through([step])) : cut.cells }
  }
  if (change.kind === 'rename') {
    const cells = mapClip(cut.cells, (f) => renameSheetInFormula(f, change.was, change.name))
    return { ...cut, cells, name: change.sheet === cut.sheet ? change.name : cut.name }
  }
  if (change.kind === 'columns') {
    // (a reference without a table's name is of the table its cell was cut from)
    const rename = columnRenamer(change.renames)
    const here = (r: number, c: number) => change.renames.find((x) => x.sheet === cut.sheet && r >= x.area.r0 && r <= x.area.r1 && c >= x.area.c0 && c <= x.area.c1)?.table
    return { ...cut, cells: mapClip(cut.cells, (f, keep, i, j) => (keep ? f : rename(f, here(cut.block.r0 + i, cut.block.c0 + j)))) }
  }
  const next = { ...cut, at: cut.at && cutAfter(cut.at, change) }
  const name = (path: string) => (path === cut.sheet ? cut.name : nameOf(path))
  if (change.kind === 'shift') {
    const on = name(change.sheet)
    if (on !== undefined) next.cells = mapClip(cut.cells, (f) => shiftFormula(f, { sheet: on, formulaSheet: cut.name, axis: change.axis, at: change.at, delta: change.n, rows: change.rows }))
  } else if (change.kind === 'drop') {
    const gone = name(change.sheet)
    // (cut from the sheet deleted: the next one to have its file name is another)
    Object.assign(next, without(cut, change.sheet))
    // (of the sheet deleted, the references name it before it goes: written for another sheet, moving nothing)
    const named: MoveOp = { from: '?', to: '?', r0: 0, c0: 0, r1: 0, c1: 0, dr: 0, dc: 0 }
    if (gone !== undefined) next.cells = mapClip(cut.cells, (f, keep) => dropSheetInFormula(change.sheet === cut.sheet ? moveRefsInFormula(f, named, '?', cut.name, keep) : f, gone, change.order))
  } else if (change.kind === 'move') {
    const [from, to] = [name(change.from), name(change.to)]
    // (the emptied cells went along to another sheet: what they read is read from there)
    if (next.at && cut.at && next.at.sheet !== cut.at.sheet) Object.assign(next, { sheet: change.to, name: to ?? cut.name, ...namesOf(cut, change.to) })
    const { range, dr, dc, lost } = change
    if (from !== undefined && to !== undefined) next.cells = mapClip(cut.cells, (f, keep) => moveRefsInFormula(f, { from, to, ...range, dr, dc, lost, over: !!change.over && !keep }, next.name, cut.name, keep))
  }
  return next
}

/** the pending cut after an edit of this document, as its result says it (`sheets`: those there were before it) */
export function cutEdited(cut: PendingCut, res: XlsxEditResult, sheets: { path: string; name: string }[]): PendingCut {
  const nameOf = (path: string) => sheets.find((s) => s.path === path)?.name
  let next = res.remote || res.sheets ? { ...cut, before: undefined } : cut
  // (an Undo takes changes back last first: only the last one is asked for, and it is no change to undo itself.
  // A move that has ended stays ended)
  const last = next.before?.at(-1)
  if (res.relocated && res.undone && last) next = { ...last, at: next.at && last.at, before: next.before!.slice(0, -1) }
  else if (res.relocated) {
    const { before = [], ...was } = next
    next = { ...carryCut(was, res.relocated, nameOf), before: res.remote || res.undone ? undefined : [...before, was].slice(-keptOf(cut.block)) }
  }
  if (res.renamed?.length) {
    const columns: CutChange = { kind: 'columns', renames: res.renamed }
    next = { ...carryCut(next, columns, nameOf), before: next.before?.map((x) => carryCut(x, columns, nameOf)) }
  }
  for (const s of res.sheets ?? []) {
    const was = nameOf(s.path)
    if (was !== undefined && was !== s.name) next = carryCut(next, { kind: 'rename', sheet: s.path, was, name: s.name }, nameOf)
  }
  const { at } = next
  const g = res.range
  // (of a table's last rows the first one stays, emptied, before those that went: an edit of its cells)
  if (at && res.keptRow && res.relocated?.kind === 'shift' && res.relocated.sheet === at.sheet && at.r0 < res.relocated.at && at.r0 + at.h >= res.relocated.at) return { ...next, at: null }
  // an edit of cells that meets the emptied ones. (`sheetwide`: its range stands for the sheet, a column's width say)
  const here = at && !res.relocated && !res.sheets && !res.sheetwide && sheets[res.sheet]?.path === at.sheet
  return here && g.r0 < at.r0 + at.h && g.r1 >= at.r0 && g.c0 < at.c0 + at.w && g.c1 >= at.c0 ? { ...next, at: null } : next
}

/** what takes a change of where cells are back (a sort puts rows elsewhere again: among the same cells) */
export function relocationBack(change: Relocation): Relocation {
  if (change.kind === 'shift') return { ...change, n: -change.n }
  if (change.kind !== 'move') return change
  const { range: g, dr, dc } = change
  return { kind: 'move', from: change.to, to: change.from, range: { r0: g.r0 + dr, c0: g.c0 + dc, r1: g.r1 + dr, c1: g.c1 + dc }, dr: -dr, dc: -dc }
}

/**
 * A copied cell repeated `dr` rows and `dc` columns further than the first copy of a block (the worker moves every
 * formula by the distance of the first block): its formula moved by what is left. The rest is as copied, the flag
 * of a dynamic array formula with it.
 */
export function shiftedClip(cell: ClipCell, dr: number, dc: number): ClipCell {
  if (!cell || typeof cell[3] !== 'string' || (!dr && !dc)) return cell
  const out: NonNullable<ClipCell> = [...cell]
  out[3] = translateFormula(cell[3], dr, dc)
  return out
}

/**
 * Rows and columns of the block a paste writes: those of its cells, or of `size` where that is larger (empty cells at
 * the end of what was copied), as far as the sheet, which ends before row `rows`, goes from (r0, c0).
 */
export function blockSize(cells: ClipCell[][], size: unknown, r0: number, c0: number, rows: number): { h: number; w: number } {
  const said = (i: number, room: number) => {
    const n = Array.isArray(size) ? size[i] : 0
    return Number.isInteger(n) ? Math.min(n as number, room) : 0
  }
  const w = cells.reduce((m, row) => Math.max(m, row.length), 0)
  return cells.length && w ? { h: Math.max(cells.length, said(0, rows - r0)), w: Math.max(w, said(1, MAX_COL - c0)) } : { h: cells.length, w }
}

/** the row the `n`th line (from 0) of a block from row `r0` goes to, around the rows of `skip` (in order), before row `rows`, the sheet's end */
export function lineRow(r0: number, n: number, skip: [number, number][] = [], rows: number): number {
  let r = r0 + n
  for (const [a, b] of skip) if (b >= r0 && a <= r) r += b - Math.max(a, r0) + 1
  return Math.min(r, rows - 1)
}

/** a cell written for other programs: quoted when it holds what separates cells and rows there */
export const tsvCell = (s: string) => (/["\t\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s)

/**
 * The rows of cells of clipboard text. A cell holding line breaks or tabs comes quoted (Excel, Google Sheets,
 * LibreOffice all do it), its own quotes doubled: read as one cell, not as the start of the next rows.
 */
export function parseTsv(raw: string): string[][] {
  const text = raw.replace(/\r\n?/g, '\n').replace(/\n$/, '')
  const rows: string[][] = []
  let row: string[] = []
  let i = 0
  const n = text.length
  for (;;) {
    let cell = ''
    if (text[i] === '"') {
      // quoted, when the quote that closes it ends the cell; else a cell that merely starts with a quote
      let j = i + 1
      let v = ''
      let closed = false
      while (j < n) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') {
            v += '"'
            j += 2
            continue
          }
          closed = j + 1 === n || text[j + 1] === '\t' || text[j + 1] === '\n'
          break
        }
        v += text[j++]
      }
      if (closed) {
        cell = v
        i = j + 1
      }
    }
    if (i < n && text[i] !== '\t' && text[i] !== '\n' && !(cell && text[i - 1] === '"')) {
      let j = i
      while (j < n && text[j] !== '\t' && text[j] !== '\n') j++
      cell = text.slice(i, j)
      i = j
    }
    row.push(cell)
    if (i >= n) break
    if (text[i] === '\n') {
      rows.push(row)
      row = []
    }
    i++
  }
  rows.push(row)
  return rows
}
