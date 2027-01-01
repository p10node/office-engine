/** Aggregate, statistical and criteria (*IF/*IFS) functions. */
import { A, below, eachNum, flat, grid, INF, lift, mean, median, middle, nums, place, sortedNums, sum, total, variance, visit, type Ev, type FnDef } from './fn'
import { getDayFirst } from './dates'
import { distinct } from './fn-math'
import { blockId, cellsOf, type Tally } from './kept'
import { ERR, FormulaError, type Value } from './types'
import { ArrayV, criteria, num, parseNumberText, RangeV, settled, type Matcher, type Val } from './values'

function mode(xs: number[]): number {
  const counts = new Map<number, number>()
  let best = 0
  let bestN = 1
  for (const x of xs) {
    const n = (counts.get(x) ?? 0) + 1
    counts.set(x, n)
    if (n > bestN) {
      best = x
      bestN = n
    }
  }
  if (bestN < 2) throw ERR.NA
  // first value reaching the max count in order of appearance
  for (const x of xs) if (counts.get(x) === bestN) return x
  return best
}

/**
 * The totals of an argument that is one range, when they are kept (a total many formulas divide by, a running total):
 * a formula per row then reads the range once. Otherwise null when `each` was given its cells, and undefined when the
 * arguments are not one range.
 */
function tally(a: Val[], ev: Ev, each: (v: Value) => void): Tally | null | undefined {
  if (a.length !== 1 || !(a[0] instanceof RangeV)) return undefined
  return ev.tally(a[0], each) ?? null
}

/** `add` the numbers among cells; an error among them is the result */
const numbersTo = (add: (n: number) => void) => (v: Value) => {
  if (typeof v === 'number') add(v)
  else if (v instanceof FormulaError) throw v
}

/** the totals of a range the aggregates of numbers may take: one without an error */
function numbersIn(t: Tally): Tally {
  if (t.error) throw t.error
  return t
}

/** the sum of the numbers of a range (see `settled`) */
const sumOf = (t: Tally) => settled(t.sum - t.last, t.sum)

function kth(a: Val[], ev: Ev, largest: boolean): number {
  const xs = sortedNums(a[0], ev)
  return xs[place(num(ev.scalar(a[1])), xs.length, largest)]
}

function rank(a: Val[], ev: Ev): number {
  const x = num(ev.scalar(a[0]))
  const xs = sortedNums(a[1], ev)
  const asc = a.length > 2 && num(ev.scalar(a[2])) !== 0
  const lo = below(xs, x)
  if (xs[lo] !== x) throw ERR.NA
  return 1 + (asc ? lo : xs.length - below(xs, x, true))
}

/** Value range of SUMIF/AVERAGEIF: resized to the criteria range's shape from its top-left. */
function resized(v: Val, h: number, w: number, ev: Ev): Value[][] {
  if (v instanceof RangeV) return ev.toArray(new RangeV(v.sheet, v.r0, v.c0, v.r0 + h - 1, v.c0 + w - 1))
  return grid(v, ev)
}

/** the (range, criteria) pairs of a conditional function, read */
interface Conditions {
  values: Value[][] | null
  ranges: Value[][][]
  tests: Matcher[]
  criteria: Value[]
}

/** Shapes must agree (#VALUE!). */
function conditions(values: Value[][] | null, pairs: Val[], ev: Ev, base?: Value[][]): Conditions {
  const ranges: Value[][][] = []
  const tests: Matcher[] = []
  const crits: Value[] = []
  for (let i = 0; i < pairs.length; i += 2) {
    ranges.push(i === 0 && base ? base : grid(pairs[i], ev))
    const c = ev.scalar(pairs[i + 1])
    crits.push(c)
    tests.push(criteria(c))
  }
  const h = ranges[0].length
  const w = ranges[0][0].length
  for (const r of ranges) if (r.length !== h || r[0].length !== w) throw ERR.VALUE
  if (values && (values.length !== h || values[0].length !== w)) throw ERR.VALUE
  return { values, ranges, tests, criteria: crits }
}

/**
 * The cells that can match at all, when a condition is an equality over a range formulas share: those equal to its
 * value (the fewest of them, of several such conditions). `rest`: the conditions still to try on them.
 */
function candidates({ ranges, tests }: Conditions): { at: number[]; rest: number[] } | undefined {
  let at: number[] | undefined
  let by = -1
  for (let k = 0; k < ranges.length; k++) {
    const eq = tests[k].equals
    const kept = eq && cellsOf(ranges[k])
    if (!kept?.ready()) continue
    const found = kept.where(eq!)
    if (found && (!at || found.length < at.length)) {
      at = found
      by = k
    }
  }
  return at && { at, rest: tests.map((_, k) => k).filter((k) => k !== by) }
}

/** Values of `values` where every (range, criteria) pair matches. */
function matched({ values, ranges, tests }: Conditions, found = candidates({ values, ranges, tests, criteria: [] })): Value[] {
  const h = ranges[0].length
  const w = ranges[0][0].length
  const out: Value[] = []
  if (found) {
    for (const p of found.at) {
      const i = Math.floor(p / w)
      const j = p % w
      let ok = true
      for (let n = 0; ok && n < found.rest.length; n++) ok = tests[found.rest[n]](ranges[found.rest[n]][i][j])
      if (ok) out.push(values ? values[i][j] : true)
    }
    return out
  }
  for (let i = 0; i < h; i++)
    for (let j = 0; j < w; j++) {
      let ok = true
      for (let k = 0; ok && k < ranges.length; k++) ok = tests[k](ranges[k][i][j])
      if (ok) out.push(values ? values[i][j] : true)
    }
  return out
}

/** matches past this many are added up once for all the formulas that ask the same (ten categories, 6,000 rows each) */
const SHARED_MATCHES = 32

/**
 * `of` the values that match: worked out once for the formulas of a recalculation that ask the same of the same ranges.
 */
function aggregate(c: Conditions, name: string, of: (vs: Value[]) => number): number {
  const found = candidates(c)
  const ids = found && found.at.length > SHARED_MATCHES ? [...c.ranges, c.values ?? c.ranges[0]].map(blockId) : undefined
  if (!ids || ids.includes(undefined)) return of(matched(c, found))
  const kept = cellsOf(c.ranges[0])!
  const key = JSON.stringify([name, getDayFirst(), ids, c.criteria.map((v) => (v instanceof FormulaError ? { e: v.code } : typeof v === 'number' ? String(v) : [v]))])
  let result = kept.results.get(key)
  if (result === undefined) {
    try {
      result = of(matched(c, found))
    } catch (e) {
      if (!(e instanceof FormulaError)) throw e
      result = e
    }
    kept.results.set(key, result)
  }
  if (result instanceof FormulaError) throw result
  return result
}

/**
 * Whole columns and rows are read down to the last used cell only: how many of the cells below it match, `read` being
 * the size of the part that was read. All of them are empty, so they match when every condition holds for an empty cell.
 */
function emptyMatches(ranges: Val[], tests: Matcher[], read: number): number {
  const first = ranges[0]
  if (!(first instanceof RangeV) || !ranges.every((r) => r instanceof RangeV && r.h === first.h && r.w === first.w)) return 0
  return tests.every((test) => test(null)) ? Math.max(0, first.h * first.w - read) : 0
}

/** how many cells match */
function count(a: Val[], ev: Ev): number {
  // a running count (COUNTIF(A$1:A7,A7) filled down): the range first, as it is read, then what is looked for
  if (a.length === 2 && a[0] instanceof RangeV) {
    const run = ev.running(a[0])
    if (run) {
      const c = ev.scalar(a[1])
      const test = criteria(c)
      const at = test.equals && run.cells.where(test.equals)
      const found = at ? below(at, run.n) : matched(conditions(null, [a[0], c], ev)).length
      return found + emptyMatches([a[0]], [test], run.n)
    }
  }
  const c = conditions(null, a, ev)
  const found = candidates(c)
  const read = c.ranges[0].length * c.ranges[0][0].length
  return (found && !found.rest.length ? found.at.length : matched(c, found).length) + emptyMatches(a.filter((_, i) => i % 2 === 0), c.tests, read)
}

/** Numbers among matched values (errors propagate). */
function numsOf(vs: Value[]): number[] {
  const out: number[] = []
  for (const v of vs) {
    if (typeof v === 'number') out.push(v)
    else if (v instanceof FormulaError) throw v
  }
  return out
}

/** *IF(range, criteria, [value_range]) */
function ifOne(a: Val[], ev: Ev, name: string, of: (xs: number[]) => number): number {
  const base = grid(a[0], ev)
  const values = a.length > 2 && a[2] !== null ? resized(a[2], base.length, base[0].length, ev) : base
  return aggregate(conditions(values, [a[0], a[1]], ev, base), name, (vs) => of(numsOf(vs)))
}

/** *IFS(value_range, range1, crit1, ...) */
function ifMany(a: Val[], ev: Ev, name: string, of: (xs: number[]) => number): number {
  if (a.length % 2 === 0) throw ERR.VALUE
  return aggregate(conditions(grid(a[0], ev), a.slice(1), ev), name, (vs) => of(numsOf(vs)))
}

function sumproduct(a: Val[], ev: Ev): number {
  const arrays = a.map((v) => grid(v, ev))
  const h = arrays[0].length
  const w = arrays[0][0].length
  for (const d of arrays) if (d.length !== h || d[0].length !== w) throw ERR.VALUE
  let s = 0
  for (let i = 0; i < h; i++)
    for (let j = 0; j < w; j++) {
      let p = 1
      for (const d of arrays) {
        const v = d[i][j]
        if (v instanceof FormulaError) throw v
        p *= typeof v === 'number' ? v : 0
      }
      s += p
    }
  return s
}

function minmax(xs: number[], max: boolean): number {
  if (!xs.length) return 0
  let m = xs[0]
  for (const x of xs) if (max ? x > m : x < m) m = x
  return m
}

// the arguments that are single values (see `lift`)
const first = (i: number) => i === 0
const second = (i: number) => i === 1
/** the criteria of SUMIFS(values, range1, criteria1, …) */
const criteriaOfMany = (i: number) => i >= 2 && i % 2 === 0

export const STATS: Record<string, FnDef> = {
  SUM: A(0, INF, (a, ev) => {
    let s = 0
    let last = 0
    const add = (n: number) => {
      s += n
      last = n
    }
    const t = tally(a, ev, numbersTo(add))
    if (t === undefined) eachNum(a, ev, add)
    return t ? sumOf(numbersIn(t)) : settled(s - last, s)
  }),
  PRODUCT: A(0, INF, (a, ev) => {
    const xs = nums(a, ev)
    return xs.length ? xs.reduce((p, x) => p * x, 1) : 0
  }),
  AVERAGE: A(1, INF, (a, ev) => {
    const xs: number[] = []
    const add = (n: number) => xs.push(n)
    const t = tally(a, ev, numbersTo(add))
    if (t === undefined) eachNum(a, ev, add)
    if (!t) return mean(xs, total)
    if (!numbersIn(t).count) throw ERR.DIV0
    return sumOf(t) / t.count
  }),
  MIN: A(1, INF, (a, ev) => {
    let m = INF
    const add = (n: number) => (m = Math.min(m, n))
    const t = tally(a, ev, numbersTo(add))
    if (t === undefined) eachNum(a, ev, add)
    if (t) m = numbersIn(t).min
    return m === INF ? 0 : m
  }),
  MAX: A(1, INF, (a, ev) => {
    let m = -INF
    const add = (n: number) => (m = Math.max(m, n))
    const t = tally(a, ev, numbersTo(add))
    if (t === undefined) eachNum(a, ev, add)
    if (t) m = numbersIn(t).max
    return m === -INF ? 0 : m
  }),
  COUNT: A(0, INF, (a, ev) => {
    let n = 0
    const add = (v: Value) => typeof v === 'number' && n++
    const t = tally(a, ev, add)
    if (t === undefined)
      for (const x of a)
        visit(
          x,
          ev,
          add,
          (v) =>
            (typeof v === 'number' || typeof v === 'boolean' || (typeof v === 'string' && parseNumberText(v) !== null)) &&
            n++,
        )
    return t ? t.count : n
  }),
  // (an empty cell of a range is not counted; one that SORT, FILTER… took over into an array is)
  COUNTA: A(1, INF, (a, ev) => {
    let n = 0
    const add = (v: Value) => v !== null && n++
    const t = tally(a, ev, add)
    if (t === undefined) for (const x of a) x instanceof ArrayV && !x.cells && !ev.blanks ? (n += x.h * x.w) : visit(x, ev, add, () => n++)
    return t ? t.filled : n
  }),
  COUNTBLANK: A(1, 1, ([x], ev) => {
    if (x instanceof RangeV) {
      let seen = 0
      let blanks = 0
      ev.forEach(x, (v) => {
        seen++
        if (v === null || v === '') blanks++
      })
      return blanks + (x.h * x.w - seen)
    }
    if (x instanceof ArrayV) return flat(x.data).filter((v) => v === null || v === '').length
    throw x instanceof FormulaError ? x : ERR.VALUE
  }),
  MEDIAN: A(1, INF, (a, ev) => (a.length === 1 && a[0] instanceof RangeV ? middle(sortedNums(a[0], ev)) : median(nums(a, ev)))),
  MODE: A(1, INF, (a, ev) => mode(nums(a, ev))),
  'MODE.SNGL': A(1, INF, (a, ev) => mode(nums(a, ev))),
  STDEV: A(1, INF, (a, ev) => Math.sqrt(variance(nums(a, ev), true))),
  'STDEV.S': A(1, INF, (a, ev) => Math.sqrt(variance(nums(a, ev), true))),
  'STDEV.P': A(1, INF, (a, ev) => Math.sqrt(variance(nums(a, ev), false))),
  STDEVP: A(1, INF, (a, ev) => Math.sqrt(variance(nums(a, ev), false))),
  VAR: A(1, INF, (a, ev) => variance(nums(a, ev), true)),
  'VAR.S': A(1, INF, (a, ev) => variance(nums(a, ev), true)),
  'VAR.P': A(1, INF, (a, ev) => variance(nums(a, ev), false)),
  VARP: A(1, INF, (a, ev) => variance(nums(a, ev), false)),
  LARGE: A(2, 2, lift(second, (a, ev) => kth(a, ev, true))),
  SMALL: A(2, 2, lift(second, (a, ev) => kth(a, ev, false))),
  RANK: A(2, 3, lift(first, rank)),
  'RANK.EQ': A(2, 3, lift(first, rank)),
  SUMPRODUCT: A(1, INF, sumproduct),
  SUMIF: A(2, 3, lift(second, (a, ev) => ifOne(a, ev, 'sum', sum))),
  SUMIFS: A(3, INF, lift(criteriaOfMany, (a, ev) => ifMany(a, ev, 'sum', sum))),
  AVERAGEIF: A(2, 3, lift(second, (a, ev) => ifOne(a, ev, 'mean', mean))),
  AVERAGEIFS: A(3, INF, lift(criteriaOfMany, (a, ev) => ifMany(a, ev, 'mean', mean))),
  COUNTIF: A(2, 2, lift(second, count)),
  COUNTIFS: A(2, INF, lift((i) => i % 2 === 1, (a, ev) => {
    if (a.length % 2) throw ERR.VALUE
    return count(a, ev)
  })),
  // Google Sheets: how many different values the rows have that match
  COUNTUNIQUEIFS: A(3, INF, lift(criteriaOfMany, (a, ev) => {
    if (a.length % 2 === 0) throw ERR.VALUE
    return aggregate(conditions(grid(a[0], ev), a.slice(1), ev), 'unique', (vs) => {
      const all = distinct()
      for (const v of vs) all.add(v)
      return all.count()
    })
  })),
  MINIFS: A(3, INF, lift(criteriaOfMany, (a, ev) => ifMany(a, ev, 'min', (xs) => minmax(xs, false)))),
  MAXIFS: A(3, INF, lift(criteriaOfMany, (a, ev) => ifMany(a, ev, 'max', (xs) => minmax(xs, true)))),
}
