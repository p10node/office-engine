/**
 * The layout of a sheet (merges, column and row sizes, panes, gridlines, filter) as a change records it: a delta of
 * the keys the change touched, each with its value before and after.
 *
 * A change used to keep the whole layout before and after. Undoing it (a rollback in a room, a shared undo) then put
 * back every merge, width and hidden row as it was at that moment, taking away what others did to other keys since:
 * a pending column width rolled back erased the merge a collaborator made meanwhile, for good (the two documents
 * stayed apart). A delta puts back what the change changed and nothing else.
 */
import { samePanes } from './panes'
import type { ColInfo, FrozenPanes, Merge, RowAttrs } from './types'
import type { FilterCol, SheetData } from './workbook'

export interface LayoutState {
  merges?: Merge[]
  colInfo?: ColInfo[]
  rowAttrs?: [number, RowAttrs][]
  frozen?: FrozenPanes
  gridLines?: boolean
  /** whether the sheet hides the rows its file does not list (`zeroHeight`) */
  zero?: boolean
  /** the sheet's filter: its cells and the criteria of its columns (null: none) */
  filter?: { range: Merge; cols: [number, FilterCol][] } | null
}

/** what a `<col>` says apart from the columns it covers */
export type ColProps = Omit<ColInfo, 'min' | 'max'>

type FilterState = NonNullable<LayoutState['filter']> | null

export interface LayoutDelta {
  /** merges that were taken away (`gone`) and made (`made`) */
  merges?: { gone: Merge[]; made: Merge[] }
  /** runs of columns whose `<col>` changed (null: the columns have none), in the order they did: a column may be in two of them */
  cols?: { min: number; max: number; before: ColProps | null; after: ColProps | null }[]
  /** rows whose attributes changed (null: the row has none) */
  rows?: { r: number; before: RowAttrs | null; after: RowAttrs | null }[]
  frozen?: { before: FrozenPanes; after: FrozenPanes }
  grid?: { before: boolean; after: boolean }
  zero?: { before: boolean; after: boolean }
  filter?: { before: FilterState; after: FilterState }
}

export function filterState(d: SheetData): FilterState {
  // (the columns in their order, not in the order their criteria were set: two copies that hold the same filter say
  // the same state, whichever way they came by it)
  return d.filter ? { range: { r0: d.filter.r0, c0: d.filter.c0, r1: d.filter.r1, c1: d.filter.c1 }, cols: [...d.filterCols].sort((a, b) => a[0] - b[0]) } : null
}

export function layoutState(d: SheetData): LayoutState {
  return {
    merges: d.merges.map((m) => ({ ...m })),
    colInfo: d.colInfo.map((c) => ({ ...c })),
    rowAttrs: [...d.rowAttrs].map(([k, v]) => [k, { ...v }]),
    frozen: { ...d.frozen },
    gridLines: d.gridLines,
    zero: d.zeroHeight,
    filter: filterState(d),
  }
}

// ---------------------------------------------------------------- equality (by content, whatever the key order)

const stable = (x?: Record<string, string>) => (x ? Object.entries(x).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)) : undefined)

/** a key that is the same for two `<col>`s that say the same of their columns */
export function colKey(p: ColProps | null): string {
  return p ? JSON.stringify([p.w, p.prevW, p.fit, stable(p.x)]) : ''
}

/**
 * A key that is the same for two rows that say the same (also of what hides them, which no file says: `kept`). Not of
 * what folding found (`fold`): only the copy that saw the fold has it, so nothing that every copy does may turn on it.
 */
export function rowKey(a: RowAttrs | null | undefined): string {
  if (!a) return ''
  const x = stable(a.x)
  // (a row that says nothing is as no row: one read from a file has an entry where a copy that edited it may have none)
  return a.ht === undefined && !a.auto && !a.hidden && !a.kept && !a.shown && !x?.length ? '' : JSON.stringify([a.ht, a.auto, a.hidden, a.kept, x, ...(a.shown ? [true] : [])])
}

const withKept = ({ kept: _k, ...a }: RowAttrs, kept?: boolean): RowAttrs => (kept ? { ...a, kept } : a)

const mergeKey = (m: Merge) => `${m.r0},${m.c0},${m.r1},${m.c1}`

const props = (c: ColInfo): ColProps => {
  const { min: _a, max: _b, ...rest } = c
  return rest
}

const cloneProps = (p: ColProps | null): ColProps | null => (p ? { ...p, ...(p.x ? { x: { ...p.x } } : {}) } : null)
const cloneRow = (a: RowAttrs | null): RowAttrs | null => (a ? { ...a, ...(a.x ? { x: { ...a.x } } : {}) } : null)

/** the `<col>` of each run of columns between the boundaries of `list` and `other`: [min, max, props of list] */
function runs(list: ColInfo[], at: number[]): { min: number; max: number; p: ColProps | null }[] {
  const out: { min: number; max: number; p: ColProps | null }[] = []
  let k = 0
  for (let i = 0; i + 1 < at.length; i++) {
    const [min, max] = [at[i], at[i + 1] - 1]
    while (k < list.length && list[k].max < min) k++
    const ci = list[k]
    out.push({ min, max, p: ci && ci.min <= min && ci.max >= max ? props(ci) : null })
  }
  return out
}

/** the sorted boundaries (first column of each run) the entries of the lists make */
function bounds(...lists: ColInfo[][]): number[] {
  const s = new Set<number>()
  for (const l of lists) for (const c of l) (s.add(c.min), s.add(c.max + 1))
  return [...s].sort((a, b) => a - b)
}

const sorted = (l: ColInfo[]) => (l.every((c, i) => !i || l[i - 1].min <= c.min) ? l : [...l].sort((a, b) => a.min - b.min))

// ---------------------------------------------------------------- delta

/**
 * What changed between two states, key by key. Only the keys both states have are compared (a state of rows alone,
 * as a cell edit that grew a row makes). Undefined: nothing changed.
 */
export function layoutDelta(before: LayoutState, after: LayoutState): LayoutDelta | undefined {
  const out: LayoutDelta = {}
  if (before.merges && after.merges) {
    const was = new Set(before.merges.map(mergeKey))
    const is = new Set(after.merges.map(mergeKey))
    const gone = before.merges.filter((m) => !is.has(mergeKey(m))).map((m) => ({ ...m }))
    const made = after.merges.filter((m) => !was.has(mergeKey(m))).map((m) => ({ ...m }))
    if (gone.length || made.length) out.merges = { gone, made }
  }
  if (before.colInfo && after.colInfo) {
    const [a, b] = [sorted(before.colInfo), sorted(after.colInfo)]
    const at = bounds(a, b)
    const [ra, rb] = [runs(a, at), runs(b, at)]
    const cols: NonNullable<LayoutDelta['cols']> = []
    for (let i = 0; i < ra.length; i++) {
      if (colKey(ra[i].p) === colKey(rb[i].p)) continue
      const last = cols[cols.length - 1]
      // (runs next to each other that changed alike are one)
      if (last && last.max + 1 === ra[i].min && colKey(last.before) === colKey(ra[i].p) && colKey(last.after) === colKey(rb[i].p)) last.max = ra[i].max
      else cols.push({ min: ra[i].min, max: ra[i].max, before: cloneProps(ra[i].p), after: cloneProps(rb[i].p) })
    }
    if (cols.length) out.cols = cols
  }
  if (before.rowAttrs && after.rowAttrs) {
    const was = new Map(before.rowAttrs)
    const is = new Map(after.rowAttrs)
    const rows: NonNullable<LayoutDelta['rows']> = []
    for (const [r, a] of was) {
      const b = is.get(r)
      if (rowKey(a) !== rowKey(b) || a?.fold !== b?.fold) rows.push({ r, before: cloneRow(a), after: cloneRow(b ?? null) })
    }
    for (const [r, b] of is) if (!was.has(r)) rows.push({ r, before: null, after: cloneRow(b) })
    if (rows.length) out.rows = rows
  }
  if (before.frozen && after.frozen && !samePanes(before.frozen, after.frozen)) out.frozen = { before: { ...before.frozen }, after: { ...after.frozen } }
  if (before.gridLines !== undefined && after.gridLines !== undefined && before.gridLines !== after.gridLines) out.grid = { before: before.gridLines, after: after.gridLines }
  if (before.zero !== undefined && after.zero !== undefined && before.zero !== after.zero) out.zero = { before: before.zero, after: after.zero }
  if (before.filter !== undefined && after.filter !== undefined && JSON.stringify(before.filter) !== JSON.stringify(after.filter)) out.filter = { before: before.filter, after: after.filter }
  return Object.keys(out).length ? out : undefined
}

/** gives the columns min..max the `<col>` `p` says (null: none), the others as they are */
function setCols(list: ColInfo[], min: number, max: number, p: ColProps | null): ColInfo[] {
  const out: ColInfo[] = []
  for (const ci of list) {
    if (ci.max < min || ci.min > max) out.push(ci)
    else {
      if (ci.min < min) out.push({ ...ci, max: min - 1 })
      if (ci.max > max) out.push({ ...ci, min: max + 1 })
    }
  }
  if (p) out.push({ ...(cloneProps(p) as ColProps), min, max })
  return out.sort((a, b) => a.min - b.min)
}

/** neighbours that say the same are one `<col>` again (what a change undone leaves split) */
function joined(list: ColInfo[]): ColInfo[] {
  const out: ColInfo[] = []
  for (const ci of list) {
    const last = out[out.length - 1]
    if (last && last.max + 1 === ci.min && colKey(props(last)) === colKey(props(ci))) out[out.length - 1] = { ...last, max: ci.max }
    else out.push(ci)
  }
  return out
}

/** sets what `delta` touched to its state `which` (`prev`: before, `next`: after); the rest of the layout stays */
export function applyDelta(d: SheetData, delta: LayoutDelta, which: 'prev' | 'next') {
  const next = which === 'next'
  if (delta.merges) {
    const [drop, add] = next ? [delta.merges.gone, delta.merges.made] : [delta.merges.made, delta.merges.gone]
    const dropped = new Set(drop.map(mergeKey))
    const merges = d.merges.filter((m) => !dropped.has(mergeKey(m)))
    const have = new Set(merges.map(mergeKey))
    for (const m of add) if (!have.has(mergeKey(m))) merges.push({ ...m })
    d.merges = merges
    d.dirtyMerges = true
  }
  if (delta.cols) {
    let list = d.colInfo
    for (const c of next ? delta.cols : [...delta.cols].reverse()) list = setCols(list, c.min, c.max, next ? c.after : c.before)
    d.colInfo = joinCols(list)
    d.dirtyCols = true
  }
  if (delta.rows) {
    for (const { r, before, after } of delta.rows) {
      const to = next ? after : before
      if (to) d.rowAttrs.set(r, cloneRow(to)!)
      else d.rowAttrs.delete(r)
      d.dirtyRows.add(r)
    }
  }
  if (delta.frozen) {
    d.frozen = { ...(next ? delta.frozen.after : delta.frozen.before) }
    d.dirtyView = true
  }
  if (delta.grid) {
    d.gridLines = next ? delta.grid.after : delta.grid.before
    d.dirtyView = true
  }
  if (delta.zero) {
    d.zeroHeight = next ? delta.zero.after : delta.zero.before
    d.dirtyView = true
  }
  if (delta.filter) {
    const to = next ? delta.filter.after : delta.filter.before
    d.filter = to ? { ...to.range } : undefined
    d.filterCols = new Map(to?.cols)
    d.dirtyFilter = true
  }
}

/** the format (0: none) of a column or a row that has `now`, where a change that left `left` goes back to `to`: see `StyleEditor.partsBack` */
export type FormatBack = (now: number, left: number, to: number) => number

/** the properties of a column or a row (`@`: in its `x`) that are one thing, its format the last; each other one is its own */
const FORMAT = ['@style', '@s', '@customFormat']
const ONE = [['w', 'prevW', 'fit'], ['ht', 'auto'], ['hidden', 'kept', 'shown', 'fold'], FORMAT]

/**
 * The column or row `now` with what `left` and `to` have different as in `to`, property by property. One that is not as
 * in `left` any more is somebody else's: a row hidden by one person and painted by another is shown again, in its color.
 */
function propsBack<P extends ColProps | RowAttrs>(now: P, left: P, to: P, format: FormatBack): P {
  type Bag = Record<string, unknown>
  const flat = ({ x, ...p }: P): Bag => ({ ...p, ...Object.fromEntries(Object.entries(x ?? {}).map(([k, v]) => ['@' + k, v])) })
  const [n, l, t] = [flat(now), flat(left), flat(to)]
  const says = (p: Bag, keys: string[]) => JSON.stringify(keys.map((k) => p[k]))
  const look = (p: Bag) => Number(p['@style'] ?? (/^(1|true)$/.test(String(p['@customFormat'])) ? p['@s'] : 0)) || 0
  const others = new Set([...Object.keys(l), ...Object.keys(t)].filter((k) => !ONE.flat().includes(k)))
  for (const keys of [...ONE, ...[...others].map((k) => [k])]) {
    if (says(l, keys) === says(t, keys)) continue
    let from = t
    // (what folding found goes with its row, without a say: see `rowKey`)
    const told = keys.filter((k) => k !== 'fold')
    if (says(n, told) !== says(l, told)) {
      if (keys !== FORMAT) continue
      const st = format(look(n), look(l), look(t))
      if (st === look(n)) continue
      if (st !== look(t)) from = !st ? {} : 'w' in now ? { '@style': String(st) } : { '@s': String(st), '@customFormat': '1' }
    }
    for (const k of keys) n[k] = from[k]
  }
  const has = Object.entries(n).filter(([, v]) => v !== undefined)
  const x = has.filter(([k]) => k[0] === '@').map(([k, v]) => [k.slice(1), v])
  return { ...Object.fromEntries(has.filter(([k]) => k[0] !== '@')), ...(x.length ? { x: Object.fromEntries(x) } : {}) } as P
}

/**
 * The delta that sets what `delta` touched to its state `which` from the state the sheet is in now: only the keys
 * that still hold what the change left in them. A key somebody else changed since is theirs (as a cell somebody
 * typed over is, see `restoreRecord`), of a column and a row each property; a merge that cannot come back because
 * another one covers its cells stays out. `format`: what goes back of a format that is another by now.
 */
export function restoreDelta(d: SheetData, delta: LayoutDelta, which: 'prev' | 'next', format: FormatBack = (now, left, to) => (now === left ? to : now)): LayoutDelta | undefined {
  const next = which === 'next'
  const out: LayoutDelta = {}
  if (delta.merges) {
    // undone: the merges the change made go, those it took away come back (redone: the other way)
    const [remove, bring] = next ? [delta.merges.gone, delta.merges.made] : [delta.merges.made, delta.merges.gone]
    const have = new Set(d.merges.map(mergeKey))
    const gone = remove.filter((m) => have.has(mergeKey(m)))
    const goneKeys = new Set(gone.map(mergeKey))
    const rest = d.merges.filter((m) => !goneKeys.has(mergeKey(m)))
    const meets = (a: Merge, b: Merge) => a.r1 >= b.r0 && a.r0 <= b.r1 && a.c1 >= b.c0 && a.c0 <= b.c1
    const made: Merge[] = []
    for (const m of bring) {
      if (have.has(mergeKey(m)) && !goneKeys.has(mergeKey(m))) continue
      if (rest.some((x) => meets(x, m)) || made.some((x) => meets(x, m))) continue
      made.push({ ...m })
    }
    if (gone.length || made.length) out.merges = { gone: gone.map((m) => ({ ...m })), made }
  }
  if (delta.cols) {
    const cols: NonNullable<LayoutDelta['cols']> = []
    // (what a column without an entry says)
    const usual: ColProps = { w: d.defaultColW }
    for (const c of delta.cols) {
      const [left, to] = next ? [c.before, c.after] : [c.after, c.before]
      // (the run as it is now, piece by piece: part of it may be somebody else's by now)
      const here = d.colInfo.filter((ci) => ci.max >= c.min && ci.min <= c.max)
      const at = [...new Set([c.min, c.max + 1, ...here.flatMap((ci) => [Math.max(ci.min, c.min), Math.min(ci.max, c.max) + 1])])].sort((a, b) => a - b)
      for (const run of runs(sorted(here), at)) {
        if (run.max < c.min || run.min > c.max) continue
        let back = to
        if (colKey(run.p) !== colKey(left)) {
          back = propsBack(run.p ?? usual, left ?? usual, to ?? usual, format)
          if (colKey(back) === colKey(run.p ?? usual)) continue
          if (colKey(back) === colKey(usual)) back = null
        }
        if (colKey(run.p) === colKey(back)) continue
        cols.push({ min: run.min, max: run.max, before: cloneProps(run.p), after: cloneProps(back) })
      }
    }
    if (cols.length) out.cols = cols
  }
  if (delta.rows) {
    const rows: NonNullable<LayoutDelta['rows']> = []
    for (const { r, before, after } of delta.rows) {
      let [left, to] = next ? [before, after] : [after, before]
      const cur = d.rowAttrs.get(r) ?? null
      // What hides the row (`kept`) is asked about only when the step changed it: a filter may note it later of a row this
      // step hid, which is still the row it hid. A row that stays hidden keeps what is noted of it by now.
      if (left && !left.kept === !to?.kept && !left.kept !== !cur?.kept) {
        left = withKept(left, cur?.kept)
        to = to && withKept(to, to.hidden && cur?.kept)
      }
      // (what folding found goes back and forth with its row, without a say in whether the row does)
      const back = rowKey(cur) === rowKey(left) ? to : propsBack(cur ?? {}, left ?? {}, to ?? {}, format)
      if (rowKey(cur) !== rowKey(back) || cur?.fold !== back?.fold) rows.push({ r, before: cloneRow(cur), after: rowKey(back) ? cloneRow(back) : null })
    }
    if (rows.length) out.rows = rows
  }
  if (delta.frozen) {
    const [left, to] = next ? [delta.frozen.before, delta.frozen.after] : [delta.frozen.after, delta.frozen.before]
    if (samePanes(d.frozen, left) && !samePanes(left, to)) out.frozen = { before: { ...d.frozen }, after: { ...to } }
  }
  if (delta.grid) {
    const [left, to] = next ? [delta.grid.before, delta.grid.after] : [delta.grid.after, delta.grid.before]
    if (d.gridLines === left && left !== to) out.grid = { before: d.gridLines, after: to }
  }
  if (delta.zero) {
    const [left, to] = next ? [delta.zero.before, delta.zero.after] : [delta.zero.after, delta.zero.before]
    if (d.zeroHeight === left && left !== to) out.zero = { before: left, after: to }
  }
  if (delta.filter) {
    const [left, to] = next ? [delta.filter.before, delta.filter.after] : [delta.filter.after, delta.filter.before]
    const cur = filterState(d)
    if (JSON.stringify(cur) === JSON.stringify(left) && JSON.stringify(left) !== JSON.stringify(to)) out.filter = { before: cur, after: to }
  }
  return Object.keys(out).length ? out : undefined
}

/**
 * The columns of a sheet in their one form: in order, neighbours that say the same joined. The model holds them so from
 * the time the sheet is read, after every edit: what an edit does may depend on where a run of alike columns ends (columns
 * inserted inside a run are of it, those inserted where two runs meet get the width and format of the left one; a format of whole rows makes cells
 * where a short run of formatted columns crosses them), and the same columns cut in other runs by the edits that made
 * them (a rollback joins what it puts back) would then come out otherwise on two replicas.
 */
export function joinCols(list: ColInfo[]): ColInfo[] {
  const s = sorted(list)
  // (elements of a file may overlap: a column is what the last one over it says, as Excel reads them)
  if (s.every((c, i) => !i || c.min > s[i - 1].max)) return joined(s)
  return joined(resolved(list))
}

/**
 * The columns `list` says, each as the last element over it has it, as runs that do not overlap (in order). From the
 * last element back, each gives the columns no later one took: as many runs as there are, however many elements cover
 * the whole sheet.
 */
function resolved(list: ColInfo[]): ColInfo[] {
  // the columns taken so far: runs in order, apart
  const taken: { min: number; max: number }[] = []
  const out: ColInfo[] = []
  for (let i = list.length - 1; i >= 0; i--) {
    const ci = list[i]
    if (ci.max < ci.min) continue
    // the first run taken that ends at or after the element's first column
    let lo = 0
    let hi = taken.length
    while (lo < hi) {
      const m = (lo + hi) >> 1
      if (taken[m].max < ci.min) lo = m + 1
      else hi = m
    }
    let at = ci.min
    let j = lo
    for (; j < taken.length && taken[j].min <= ci.max; j++) {
      if (taken[j].min > at) out.push({ ...ci, min: at, max: taken[j].min - 1 })
      at = Math.max(at, taken[j].max + 1)
    }
    if (at <= ci.max) out.push({ ...ci, min: at, max: ci.max })
    // the runs it meets are one with it now (and so are runs it touches)
    let a = lo
    if (a > 0 && taken[a - 1].max + 1 === ci.min) a--
    let b = j
    if (b < taken.length && taken[b].min === ci.max + 1) b++
    const min = Math.min(ci.min, a < taken.length ? taken[a].min : ci.min)
    const max = Math.max(ci.max, b > a ? taken[b - 1].max : ci.max)
    taken.splice(a, b - a, { min, max })
  }
  return out.sort((x, y) => x.min - y.min)
}

/** the `<col>`s of a sheet in their one canonical form (see `joinCols`), for a digest */
export function canonCols(list: ColInfo[], usual: number): { min: number; max: number; p: ColProps }[] {
  // (a text to measure is for the view: copies whose columns were read in other pieces may hold another one)
  const said = list.filter((c) => !saysNothing(c, usual)).map(({ fit: _, ...c }) => c)
  return joinCols(said).map((c) => ({ min: c.min, max: c.max, p: props(c) }))
}

/** an element that is there for the text a view measures only (`usual`, the width of a column without one, and nothing else): not the sheet's */
export const saysNothing = (c: ColInfo, usual: number) => c.fit !== undefined && c.w === usual && !c.x
