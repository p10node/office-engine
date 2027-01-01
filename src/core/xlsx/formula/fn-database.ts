/** Database functions (DSUM, DGET, …): a list with a header row, a field, a range of criteria. */
import { A, grid, sum, variance, type Ev, type FnDef } from './fn'
import { ERR, FormulaError, type Value } from './types'
import { compareText, criteria, maxOf, minOf, RangeV, toStr, whole, type Matcher, type Val } from './values'

/** the text of a header, by which a field and a criterion name a column: they are equal as texts are to `=`, and every space counts */
const label = (v: Value): string => {
  const s = toStr(v)
  return s instanceof FormulaError ? '' : s
}

/** whether what a computed criterion gives for a record takes it: TRUE (the text too), or a number other than 0 */
const taken = (v: Value) => v === true || (typeof v === 'number' && v !== 0) || (typeof v === 'string' && v.toUpperCase() === 'TRUE')

/**
 * The rows of the list, down to the last one with something in it: those below are no records, or `<>Apple` would count
 * them. (Excel ends the list with the rows its sheet uses: a cell in another column, or a format, makes it longer. That
 * is of cells the formula does not name, and of what was there before, which a copy opened from the file does not know.)
 */
function rowsOf(v: Val, ev: Ev): Value[][] {
  if (!(v instanceof RangeV)) return grid(v, ev)
  const last = Math.min(v.r1, Math.max(v.r0, (ev.provider.bounds?.(v.sheet).rows ?? Infinity) - 1))
  const rows = grid(new RangeV(v.sheet, v.r0, v.c0, last, v.c1), ev)
  let n = rows.length
  while (n > 1 && rows[n - 1].every((c) => c === null || c === undefined)) n--
  return n < rows.length ? rows.slice(0, n) : rows
}

const height = (v: Val, rows: Value[][]) => (v instanceof RangeV ? v.h : rows.length)

/** The records (rows below the header) that satisfy the criteria range, and the column of `field` (-1: none is given). */
function select(a: Val[], ev: Ev, optionalField: boolean): { col: number; recs: Value[][] } {
  const list = a[0]
  const db = rowsOf(list, ev)
  const crit = grid(a[2], ev)
  const head = db[0].map(label)
  const known = new Map<string, number | undefined>()
  /** the first column with a label */
  const columnOf = (l: string): number | undefined => {
    if (!known.has(l)) {
      const at = l === '' ? -1 : head.findIndex((h) => h !== '' && compareText(h, l) === 0)
      known.set(l, at < 0 ? undefined : at)
    }
    return known.get(l)
  }
  let col = -1
  // (a field left out is none; an empty cell or an empty text names no column)
  if (a[1] !== null || !optionalField) {
    const f = ev.scalar(a[1])
    if (f instanceof FormulaError) throw f
    if (typeof f === 'string') col = columnOf(f) ?? -1
    else col = whole(f) - 1
    if (col < 0 || col >= head.length) throw ERR.VALUE
  }
  const rowsAsked = height(a[2], crit)
  if (rowsAsked < 2 || height(list, db) < 2) throw ERR.VALUE

  // (a total, a count and an average of one choice: the records are chosen once)
  const [chosen, key] = [ev.provider.chosen?.(), [list, a[2]].map((v) => (v instanceof RangeV ? [v.sheet ?? ev.sheet, v.r0, v.c0, v.r1, v.c1].join() : '')).join('|')]
  const kept = chosen && list instanceof RangeV && a[2] instanceof RangeV
  const before = kept && chosen.get(key)
  if (before) return { col, recs: before }

  const at = a[2] instanceof RangeV ? a[2] : undefined
  // (as far as the list is asked for: a formula of the last record may read the empty row below it, but not past the list)
  const records = list instanceof RangeV ? new RangeV(list.sheet, list.r0 + 1, list.c0, list.r1, list.c1) : undefined
  /** a criterion under a header that names no column: a condition of its own, worked out for each record when it is a formula */
  const computed = (c: Value, i: number, j: number): ((rec: number) => boolean) => {
    const cell = at && new RangeV(at.sheet, at.r0 + i, at.c0 + j, at.r0 + i, at.c0 + j)
    const value = cell && records && ev.perRecord(cell, records, columnOf)
    if (value) return (rec) => taken(value(rec))
    const all = taken(c)
    return () => all
  }
  const target = crit[0].map((l) => columnOf(label(l)))
  // of the conditions of a row, those on a column come first: they cost less than a formula
  const rows = crit.slice(1).map((row, i) => {
    const tests: { col: number; test: Matcher }[] = []
    const formulas: ((rec: number) => boolean)[] = []
    row.forEach((c, j) => {
      if (c === null) return
      const to = target[j]
      if (to === undefined) formulas.push(computed(c, i + 1, j))
      else tests.push({ col: to, test: criteria(c, true) })
    })
    return { tests, formulas }
  })
  // (a row of criteria without a condition takes every record: so do those of a whole column below the last one read)
  const recs = db.slice(1).filter((rec, i) => rowsAsked > crit.length || rows.some(({ tests, formulas }) => tests.every((t) => t.test(rec[t.col] ?? null)) && formulas.every((f) => f(i))))
  if (kept) chosen.set(key, recs)
  return { col, recs }
}

/** Numbers of the field among the matched records; an error there is the result. */
function numbers(a: Val[], ev: Ev): number[] {
  const { col, recs } = select(a, ev, false)
  const out: number[] = []
  for (const r of recs) {
    const v = r[col] ?? null
    if (v instanceof FormulaError) throw v
    if (typeof v === 'number') out.push(v)
  }
  return out
}

const D = (f: (xs: number[]) => number): FnDef => A(3, 3, (a, ev) => f(numbers(a, ev)))

export const DATABASE: Record<string, FnDef> = {
  DSUM: D(sum),
  DAVERAGE: D((xs) => {
    if (!xs.length) throw ERR.DIV0
    return sum(xs) / xs.length
  }),
  DMAX: D((xs) => (xs.length ? maxOf(xs) : 0)),
  DMIN: D((xs) => (xs.length ? minOf(xs) : 0)),
  DPRODUCT: D((xs) => (xs.length ? xs.reduce((p, x) => p * x, 1) : 0)),
  DSTDEV: D((xs) => Math.sqrt(variance(xs, true))),
  DSTDEVP: D((xs) => Math.sqrt(variance(xs, false))),
  DVAR: D((xs) => variance(xs, true)),
  DVARP: D((xs) => variance(xs, false)),
  // a blank field counts the records
  DCOUNT: A(3, 3, (a, ev) => {
    const { col, recs } = select(a, ev, true)
    return col < 0 ? recs.length : recs.filter((r) => typeof r[col] === 'number').length
  }),
  DCOUNTA: A(3, 3, (a, ev) => {
    const { col, recs } = select(a, ev, true)
    return col < 0 ? recs.length : recs.filter((r) => (r[col] ?? null) !== null).length
  }),
  DGET: A(3, 3, (a, ev) => {
    const { col, recs } = select(a, ev, false)
    // (a record whose field is empty has nothing to give: it is neither the one found nor one too many)
    const filled = recs.filter((r) => (r[col] ?? null) !== null)
    if (!filled.length) throw ERR.VALUE
    if (filled.length > 1) throw ERR.NUM
    return filled[0][col]
  }),
}
