/**
 * What the formulas of one recalculation work out of the cells of a range, once for all that read it: where each value
 * is, the values in order, the totals. A column of n lookups over n rows read the range once but searched it n times.
 *
 * Nothing here is ever brought up to date: it is made from values that do not change. A block of cells the provider
 * keeps (`keep`) is an array of its own, dropped with all made from it when one of its columns is stored in; a running
 * range only grows, and is dropped when a cell already taken is stored in. Every answer is the one that reading the
 * cells one by one gives; where that cannot be told (`undefined`), the function reads them.
 */
import { getDayFirst } from './dates'
import { FormulaError, type Value } from './types'
import { compare, compareText, digits15, fold, latin, manyDigits, near, numEq, plain, valueEq, type Equality } from './values'

/** ranges of fewer cells are read as they are: nothing made of them would pay */
const SMALL = 32

/** the totals of a running range are marked every this many cells, and added up from the last mark */
const MARK_CELLS = 64

/**
 * The work done, counted, for the tests of its cost (a time says little on a busy machine): cells read by ranges,
 * cells walked to make something of them, answers taken from what was made, the running ranges, what they hold and
 * how many of them a value stored looked at, and texts compared to put them in order or to find one.
 */
export const work = { read: 0, walked: 0, served: 0, runs: 0, met: 0, listed: 0, marks: 0, charged: 0, compared: 0 }

/** where a value is: one position, or several (most values of a list of keys are there once) */
type Where = number | number[]

function put<K>(m: Map<K, Where>, k: K, i: number) {
  const w = m.get(k)
  if (w === undefined) m.set(k, i)
  else if (typeof w === 'number') m.set(k, [w, i])
  else w.push(i)
}

const all = (w: Where | undefined): number[] => (w === undefined ? [] : typeof w === 'number' ? [w] : w)

/** two lists of positions, each in order, as one in order */
function merge(a: number[], b: number[]): number[] {
  if (!a.length || !b.length) return a.length ? a : b
  const out: number[] = []
  for (let i = 0, j = 0; i < a.length || j < b.length; ) out.push(j >= b.length || a[i] < b[j] ? a[i++] : b[j++])
  return out
}

/** what the aggregates of one range need of it */
export interface Tally {
  sum: number
  /** the number added last (see `settled`) */
  last: number
  /** the numbers, and the cells that hold anything */
  count: number
  filled: number
  min: number
  max: number
  /** the first error, row by row */
  error?: FormulaError
}

export const newTally = (): Tally => ({ sum: 0, last: 0, count: 0, filled: 0, min: Infinity, max: -Infinity })

function tallyValue(t: Tally, v: Value) {
  if (v === null) return
  t.filled++
  if (typeof v === 'number') {
    t.count++
    t.sum += v
    t.last = v
    t.min = Math.min(t.min, v)
    t.max = Math.max(t.max, v)
  } else if (v instanceof FormulaError) t.error ??= v
}

/** the number a double is next to, away from zero or towards it */
const f64 = new Float64Array(1)
const u32 = new Uint32Array(f64.buffer)
const LOW = new Uint8Array(new Uint32Array([1]).buffer)[0] === 1 ? 0 : 1
function beside(x: number, away: boolean): number {
  f64[0] = x
  if (away) {
    if (u32[LOW] === 0xffffffff) u32[1 - LOW]++
    u32[LOW]++
  } else {
    if (u32[LOW] === 0) u32[1 - LOW]--
    u32[LOW]--
  }
  return f64[0]
}

/** the first place in a list where `after` holds; it holds of everything past there too */
function firstWhere(n: number, after: (i: number) => boolean): number {
  let lo = 0
  let hi = n
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (after(mid)) hi = mid
    else lo = mid + 1
  }
  return lo
}

/** the order of texts, counted: beyond plain ASCII it is by far the most of the work */
const order = (a: string, b: string): number => {
  work.compared++
  return compareText(a, b)
}

/** puts texts in order into a list in order, from the last on: each finds its place, and what is behind it moves once */
function insert(list: string[], more: string[]) {
  let end = list.length
  for (const t of more) list.push(t)
  for (let i = more.length - 1; i >= 0; i--) {
    const at = firstWhere(end, (k) => order(list[k], more[i]) > 0)
    while (end > at) list[end + i] = list[--end]
    list[at + i] = more[i]
  }
}

/** more than any row or column there is */
const MAX = 0x7fffffff

/** whether the cell after `i` holds the same value (a number that is not finite is `numEq` to every other: it does not) */
const equalBeside = (list: Value[], i: number): boolean => valueEq(list[i], list[i + 1]) && list[i] !== Infinity && list[i] !== -Infinity

/**
 * The approximate match of a list in ascending order, searched by halves as Excel does it: the last cell not above
 * `x`, -1 if none. A list in no order gives the cell the halves lead to. In the middle the first cell of the type of
 * `x` from there on counts; with none up to the end of the part, the search goes on below. A cell equal to `x` ends it:
 * the answer is the last of the equal ones that follow without a gap. `n`: the length of the list with the empty cells
 * after it that are not in `list` (a whole column). `next`: the first cell of that type from one on; `end`: the last of
 * the equal ones from one on.
 *
 * (The steps are those of `MATCH` in ClosedXML, compared there with Excel at random, and XLibur, which has them for
 * VLOOKUP, HLOOKUP and LOOKUP too.)
 */
export function halves(list: Value[], x: Value, n: number, next?: (i: number) => number, end?: (i: number) => number): number {
  // (an empty value is of no type: no cell is like it)
  if (!ordered(x)) return -1
  const like = (i: number) => typeof list[i] === typeof x
  next ??= (i) => {
    while (i < list.length && !like(i)) i++
    return i < list.length ? i : n
  }
  end ??= (i) => {
    while (i + 1 < list.length && equalBeside(list, i)) i++
    return i
  }
  let lo = 0
  let hi = n - 1
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    const i = next(mid)
    const c = i > hi ? 1 : compare(list[i], x)
    if (c === 0) return end(i)
    if (c > 0) hi = Math.max(lo, (i > hi ? mid : i) - 1)
    else lo = Math.min(hi, i + 1)
  }
  // (what stands before `lo` was looked at last and is below `x`: two steps at most)
  for (let i = Math.min(lo, list.length - 1); i >= 0; i--) if (like(i) && compare(list[i], x) <= 0) return end(i)
  return -1
}

type Ordered = number | string | boolean
/** the types in the order of `compare` */
const TYPES = ['number', 'string', 'boolean'] as const
const ordered = (x: Value): x is Ordered => typeof x === 'number' || typeof x === 'string' || typeof x === 'boolean'

/** the values of one type, smallest first, each with the first and the last cell it is in */
interface Groups {
  value: Ordered[]
  first: number[]
  last: number[]
}

export class Cells {
  private uses = 0
  /** by value, up to `indexed` of the list */
  private indexed = 0
  private numbers!: Map<number, Where>
  /** the numbers with more than 15 digits, by what they are to the 15th */
  private longer!: Map<number, Set<number>>
  private texts!: Map<string, Where>
  private others!: Map<boolean | string | null, Where>
  private errors!: Map<string, Where>
  /** a text beyond plain ASCII (the collator says what it equals), a number that is not finite (it "equals" every other) */
  private odd = false
  private wild = false
  /** a text that may equal another than `fold` makes one with it (see `latin`) */
  private mixed = false
  /** the texts there are, one of each that `fold` makes one: those met since it was last asked, the others in order (see `equalTexts`) */
  private met: string[] = []
  private inOrder: string[] = []
  /** and the newer of them, in order too */
  private newer: string[] = []
  /** the numbers that texts read as, for the formulas that read a date with the month first and for those with the day first */
  private asNumber: Partial<Record<'month' | 'day', { upTo: number; where: Map<number, Where> }>> = {}
  private sortedBy?: Map<string, Groups | null>
  private runs?: Map<string, { at: number[]; best: Ordered[] } | null>
  /** for `upTo`: the next cell of a type, by type, and the last of the equal cells one after another each is in */
  private nexts?: Map<string, Int32Array>
  private ends?: Int32Array
  /** the totals of all the cells; those of a running range are marked as they are asked: see `tally` */
  private total?: Tally
  private marks: number[] = []
  private sorted?: number[] | FormulaError | null
  /** lists put together from several (empty cells and empty texts, a number and the texts reading as it), by condition */
  private joined?: Map<string, { upTo: number; at: number[] }>
  /** results worked out of these cells (SUMIF of a value), by what was asked */
  private made?: Map<string, number | FormulaError>
  get results(): Map<string, number | FormulaError> {
    return (this.made ??= new Map())
  }

  /** `list`: the cells row by row, `w` to a row; that of a running range (`grows`) is appended to, by whole rows */
  constructor(
    readonly list: Value[],
    readonly w: number,
    private readonly grows = false,
  ) {}

  /** whether to go by what can be made of the cells: not for few of them, nor the first time (one formula reads them once) */
  ready(): boolean {
    const ready = this.list.length >= SMALL && ++this.uses > 1
    if (ready) work.served++
    return ready
  }

  private index() {
    // (made when first asked: most running ranges are only added up)
    if (!this.numbers) [this.numbers, this.longer, this.texts, this.others, this.errors] = [new Map(), new Map(), new Map(), new Map(), new Map()]
    work.walked += this.list.length - this.indexed
    for (let i = this.indexed; i < this.list.length; i++) {
      const v = this.list[i]
      if (typeof v === 'number') {
        if (!Number.isFinite(v)) this.wild = true
        put(this.numbers, v, i)
        const short = digits15(v)
        if (short !== v) this.longer.set(short, (this.longer.get(short) ?? new Set()).add(v))
      } else if (typeof v === 'string') {
        if (!plain(v)) this.odd = true
        const key = fold(v)
        if (!this.texts.has(key)) {
          this.met.push(v)
          if (!latin(v)) this.mixed = true
        }
        put(this.texts, key, i)
      } else if (v instanceof FormulaError) put(this.errors, v.code, i)
      else put(this.others, v, i)
    }
    this.indexed = this.list.length
  }

  /** the cells holding a number equal to `x` as `numEq` has it: the number, the doubles next to it, those with its 15 digits */
  private equalNumbers(x: number): number[] {
    const short = digits15(x)
    const found = new Set([x, short, ...(this.longer.get(short) ?? [])])
    if (x !== 0) {
      for (const away of [true, false]) {
        for (let y = beside(x, away); y !== x && near(y, x); y = beside(y, away)) found.add(y)
      }
    }
    return [...found].reduce<number[]>((at, y) => merge(at, all(this.numbers.get(y))), [])
  }

  /** the first cell equal to `x` as a lookup has it (`valueEq`), or the last one; -1 if none; undefined: read them */
  find(x: Value, last: boolean): number | undefined {
    this.index()
    let where: number[]
    if (x === null || typeof x === 'boolean') where = all(this.others.get(x))
    else if (typeof x === 'number') {
      if (this.wild || !Number.isFinite(x)) return undefined
      where = manyDigits(x) ? all(this.numbers.get(x)) : []
      if (!where.length) where = this.equalNumbers(x)
    } else if (typeof x !== 'string') return -1
    else if (!this.odd && plain(x)) where = all(this.texts.get(fold(x)))
    else {
      // (beyond ASCII equality is the collator's: found among the texts in its order)
      const g = this.groups('string')!
      const i = firstWhere(g.value.length, (k) => compareText(g.value[k] as string, x) >= 0)
      if (i >= g.value.length || compareText(g.value[i] as string, x) !== 0) return -1
      return last ? g.last[i] : g.first[i]
    }
    return where.length ? where[last ? where.length - 1 : 0] : -1
  }

  /**
   * The cells holding a text equal to `x` as `compareText` has it. More texts may be equal than `fold` makes one (`é`
   * written as two characters, and as one): they stand side by side among the texts in order.
   */
  private equalTexts(x: string): number[] {
    if (!this.mixed && latin(x)) return all(this.texts.get(fold(x)))
    // (of a range that grows some are new each time: they join a short list, and that one the long one when it has
    // grown, so that neither is put in order again or moved for each of them)
    if (this.met.length) {
      insert(this.newer, this.met.sort(order))
      this.met = []
      if (this.newer.length ** 2 > this.inOrder.length) {
        insert(this.inOrder, this.newer)
        this.newer = []
      }
    }
    let at: number[] = []
    for (const list of [this.inOrder, this.newer]) {
      for (let k = firstWhere(list.length, (i) => order(list[i], x) >= 0); k < list.length && order(list[k], x) === 0; k++) at = merge(at, all(this.texts.get(fold(list[k]))))
    }
    return at
  }

  /** the values of a type in order (null: they cannot be put in one, or two numbers are so close as to be equal) */
  private groups(type: 'number' | 'string' | 'boolean'): Groups | null {
    let g = (this.sortedBy ??= new Map()).get(type)
    if (g !== undefined) return g
    work.walked += this.list.length
    const at: number[] = []
    for (let i = 0; i < this.list.length; i++) if (typeof this.list[i] === type) at.push(i)
    const order = (i: number, j: number) => (type === 'string' ? compareText(this.list[i] as string, this.list[j] as string) : Number(this.list[i]) - Number(this.list[j]))
    at.sort((i, j) => order(i, j) || i - j)
    g = { value: [], first: [], last: [] }
    for (let k = 0; k < at.length; k++) {
      const i = at[k]
      const v = this.list[i] as Ordered
      if (k && order(at[k - 1], i) === 0) g.last[g.last.length - 1] = i
      else {
        if (type === 'number' && k && numEq(this.list[at[k - 1]] as number, v as number)) {
          g = null
          break
        }
        g.value.push(v)
        g.first.push(i)
        g.last.push(i)
      }
    }
    if (type === 'number' && at.some((i) => !Number.isFinite(this.list[i]))) g = null
    this.sortedBy!.set(type, g)
    return g
  }

  /** the approximate match of a list in ascending order (see `halves`): its cells and what follows them, `n` in all */
  upTo(x: Value, n: number): number {
    const { list } = this
    if (!ordered(x)) return -1
    const next = (this.nexts ??= new Map()).get(typeof x) ?? this.nextOf(typeof x)
    if (!this.ends) {
      this.ends = new Int32Array(list.length)
      work.walked += list.length
      for (let i = list.length - 1; i >= 0; i--) this.ends[i] = i + 1 < list.length && equalBeside(list, i) ? this.ends[i + 1] : i
    }
    return halves(list, x, n, (i) => (i < list.length ? next[i] : n), (i) => this.ends![i])
  }

  /** for each cell the first one of `type` from it on; past the end of the sheet's rows where there is none */
  private nextOf(type: string): Int32Array {
    const next = new Int32Array(this.list.length)
    work.walked += next.length
    let at = MAX
    for (let i = next.length - 1; i >= 0; i--) {
      if (typeof this.list[i] === type) at = i
      next[i] = at
    }
    this.nexts!.set(type, next)
    return next
  }

  /**
   * The approximate match of data in descending order: of the cells of the type of `x`, the first one equal to it, else
   * the last one before the first that is below it; -1 if none. (The data need not be in order: the answer is the one a
   * walk from the start gives. The first cell not above `x` is where the smallest so far first is not.)
   */
  downTo(x: Value): number | undefined {
    if (!ordered(x)) return -1
    // (a number that is not finite is `numEq` to every other: there is no order to go by)
    if (typeof x === 'number' && !Number.isFinite(x)) return undefined
    let run = (this.runs ??= new Map()).get(typeof x)
    if (run === undefined) {
      work.walked += this.list.length
      run = { at: [], best: [] }
      let best: Ordered | undefined
      for (let i = 0; i < this.list.length; i++) {
        const v = this.list[i]
        if (typeof v !== typeof x) continue
        if (typeof v === 'number' && !Number.isFinite(v)) {
          run = null
          break
        }
        const o = v as Ordered
        // (numbers by their exact value: the smallest, not one `numEq` to it that came before)
        if (best === undefined || (typeof o === 'string' ? compareText(o, best as string) < 0 : Number(o) < Number(best))) best = o
        run.at.push(i)
        run.best.push(best)
      }
      this.runs!.set(typeof x, run)
    }
    if (!run) return undefined
    const k = firstWhere(run.at.length, (i) => compare(run!.best[i], x) <= 0)
    if (k < run.at.length && compare(run.best[k], x) === 0) return run.at[k]
    return k ? run.at[k - 1] : -1
  }

  /** the cell holding the smallest value above `x` (`dir` 1) or the largest below it: the first such cell, or the last */
  beyond(x: Value, dir: 1 | -1, last: boolean): number | undefined {
    if (!ordered(x)) return -1
    // (with none of its own type there, the nearest of the types that come after it, or before: `compare`)
    for (let t = TYPES.indexOf(typeof x as 'number'); TYPES[t]; t += dir) {
      const g = this.groups(TYPES[t])
      if (!g) return undefined
      const n = g.value.length
      const i = dir === 1 ? firstWhere(n, (k) => compare(g.value[k], x) > 0) : firstWhere(n, (k) => compare(g.value[k], x) >= 0) - 1
      if (i >= 0 && i < n) return last ? g.last[i] : g.first[i]
    }
    return -1
  }

  /** the cells a condition that is an equality holds of, in order; undefined: read them */
  where(eq: Equality): number[] | undefined {
    this.index()
    if (eq.type === 'text') return this.equalTexts(eq.text)
    if (eq.type === 'boolean') return all(this.others.get(eq.value))
    if (eq.type === 'error') return all(this.errors.get(eq.code))
    if (eq.type === 'blank') {
      const empty = all(this.others.get(null))
      return eq.text ? this.join('blank', () => merge(empty, all(this.texts.get('')))) : empty
    }
    const n = eq.n
    if (this.wild || !Number.isFinite(n)) return undefined
    // a text that reads as the number is equal to it too
    const order = getDayFirst() ? 'day' : 'month'
    const t = (this.asNumber[order] ??= { upTo: 0, where: new Map() })
    work.walked += this.list.length - t.upTo
    for (let i = t.upTo; i < this.list.length; i++) {
      const v = this.list[i]
      if (typeof v !== 'string') continue
      const read = eq.read(v)
      if (read !== null) put(t.where, read, i)
    }
    t.upTo = this.list.length
    return this.join(`${order}${n}`, () => merge(this.equalNumbers(n), all(t.where.get(n))))
  }

  /** what `make` puts together, once for as long as the list is */
  private join(key: string, make: () => number[]): number[] {
    let j = (this.joined ??= new Map()).get(key)
    if (j?.upTo !== this.list.length) this.joined!.set(key, (j = { upTo: this.list.length, at: make() }))
    return j.at
  }

  /** the totals of the first `h` rows */
  tally(h: number): Tally {
    work.served++
    if (!this.grows) {
      if (!this.total) {
        this.total = newTally()
        for (const v of this.list) tallyValue(this.total, v)
        work.walked += this.list.length
      }
      return this.total
    }
    // six numbers every `stride` rows (a running range holds no error): a total of each row would cost many times
    // the cells themselves, over the many ranges that each start at a row of their own
    const stride = Math.max(1, Math.ceil(MARK_CELLS / this.w))
    const marked = () => this.marks.length / 6
    const upTo = (mark: number, rows: number): Tally => {
      const m = this.marks
      const at = mark * 6 - 6
      const t = mark ? { sum: m[at], last: m[at + 1], count: m[at + 2], filled: m[at + 3], min: m[at + 4], max: m[at + 5] } : newTally()
      for (let i = mark * stride * this.w; i < rows * this.w; i++) tallyValue(t, this.list[i])
      work.walked += (rows - mark * stride) * this.w
      return t
    }
    while ((marked() + 1) * stride <= h) {
      const t = upTo(marked(), (marked() + 1) * stride)
      this.marks.push(t.sum, t.last, t.count, t.filled, t.min, t.max)
      work.marks += 6
    }
    return upTo(Math.floor(h / stride), h)
  }

  /** the numbers, smallest first (shared: not to be changed), or the first error; undefined: they cannot be put in order */
  numbersSorted(): number[] | undefined {
    work.served++
    if (this.sorted === undefined) {
      work.walked += this.list.length
      const out: number[] = []
      let failed: FormulaError | undefined
      let nan = false
      for (const v of this.list) {
        if (typeof v === 'number') {
          if (Number.isNaN(v)) nan = true
          out.push(v)
        } else if (v instanceof FormulaError) {
          failed = v
          break
        }
      }
      this.sorted = failed ?? (nan ? null : out.sort((a, b) => a - b))
    }
    if (this.sorted instanceof FormulaError) throw this.sorted
    return this.sorted ?? undefined
  }
}

/** a block the provider keeps, and what was made of its cells: all of them, or one of its rows or columns */
interface Block {
  id: number
  lines: Map<string, Cells>
}

const blocks = new WeakMap<Value[][], Block>()
let ids = 0

/** the rows are kept by the provider and never change: what is made of them is kept with them */
export function keep(rows: Value[][]) {
  blocks.set(rows, { id: ++ids, lines: new Map() })
}

/** a number that tells a kept block from every other; undefined for rows that are not kept */
export const blockId = (rows: Value[][]) => blocks.get(rows)?.id

/** the cells of a kept block (all of them, row by row, or its column / row `at`); undefined for rows that are not kept */
export function cellsOf(rows: Value[][], line: 'all' | 'col' | 'row' = 'all', at = 0): Cells | undefined {
  const b = blocks.get(rows)
  if (!b) return undefined
  const key = line === 'all' ? line : line + at
  let c = b.lines.get(key)
  if (!c) {
    if (line === 'col') c = new Cells(rows.map((row) => row[at]), 1)
    else if (line === 'row') c = new Cells(rows[at], rows[at].length)
    else c = new Cells(rows.length === 1 ? rows[0] : rows.flat(), rows[0]?.length ?? 1)
    b.lines.set(key, c)
  }
  return c
}
