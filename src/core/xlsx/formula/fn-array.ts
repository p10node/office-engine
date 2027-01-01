/** Dynamic array functions: sequences, filtering, sorting, reshaping, stacking, grouping, the LAMBDA helpers, matrices. */
import { A, C, guard, INF, L, nums, ofRanges, total as sum, type Call, type Ev, type FnDef } from './fn'
import { ERR, FormulaError, type Value } from './types'
import { ArrayV, bool, compare, LambdaV, num, RangeV, RefsV, UnionV, whole, type Val } from './values'

/** cells an array made from nothing may have (SEQUENCE, MAKEARRAY, EXPAND…): past it #NUM!, not a tab out of memory */
const MAX_CELLS = 10_000_000

type Grid = Value[][]

function grid(v: Val, ev: Ev): Grid {
  if (v instanceof UnionV) throw ERR.VALUE
  const d = ev.toArray(v)
  if (!d.length || !d[0].length) throw ERR.CALC
  return d
}

/** a single value of an argument (errors thrown) */
function one(v: Val, ev: Ev): Value {
  const x = ev.scalar(v)
  if (x instanceof FormulaError) throw x
  return x
}

const given = (a: Val[], i: number) => a.length > i && a[i] !== null

/** whole number argument `i`, or `def` when it is left out */
function cut(a: Val[], i: number, ev: Ev, def: number): number {
  return given(a, i) ? Math.trunc(num(one(a[i], ev))) : def
}

function flag(a: Val[], i: number, ev: Ev, def = false): boolean {
  return given(a, i) ? bool(one(a[i], ev)) : def
}

/** an array as the value a function gives (never empty: #CALC!) */
function out(rows: Grid): Val {
  if (!rows.length || !rows[0].length) throw ERR.CALC
  return new ArrayV(rows)
}

function sized(h: number, w: number) {
  if (h < 1 || w < 1) throw ERR.CALC
  if (h * w > MAX_CELLS) throw ERR.NUM
}

const transpose = (d: Grid): Grid => d[0].map((_, j) => d.map((row) => row[j]))

// ---------------------------------------------------------------- order

const kind = (v: Value) => (v === null ? 4 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3)

/** sort order of two values: numbers, text, logicals, errors; empty cells last whatever the direction (`dir` -1: descending) */
export function order(a: Value, b: Value, dir = 1): number {
  const ka = kind(a)
  const kb = kind(b)
  if (ka === 4 || kb === 4) return ka === kb ? 0 : ka === 4 ? 1 : -1
  if (ka !== kb) return (ka - kb) * dir
  if (ka === 3) return 0
  return compare(a, b) * dir
}

/** the rows of `d` in the order of the keys (each: the values to sort by, one per row, and a direction) */
function sortRows(d: Grid, keys: { by: Value[]; dir: number }[]): Grid {
  const idx = d.map((_, i) => i)
  idx.sort((x, y) => {
    for (const k of keys) {
      const c = order(k.by[x], k.by[y], k.dir)
      if (c) return c
    }
    return x - y
  })
  return idx.map((i) => d[i])
}

const direction = (v: Value) => {
  const n = whole(v)
  if (n !== 1 && n !== -1) throw ERR.VALUE
  return n
}

/** the values of an argument as a flat list (a single value: a list of one) */
function list(v: Val, ev: Ev): Value[] {
  const d = grid(v, ev)
  return d.length === 1 ? d[0] : d.flat()
}

function sort(a: Val[], ev: Ev): Val {
  let d = grid(a[0], ev)
  const byCol = flag(a, 3, ev)
  if (byCol) d = transpose(d)
  const idx = given(a, 1) ? list(a[1], ev).map(whole) : [1]
  const dirs = given(a, 2) ? list(a[2], ev).map(direction) : [1]
  if (dirs.length !== 1 && dirs.length !== idx.length) throw ERR.VALUE
  const keys = idx.map((k, i) => {
    if (k < 1 || k > d[0].length) throw ERR.VALUE
    return { by: d.map((row) => row[k - 1]), dir: dirs.length === 1 ? dirs[0] : dirs[i] }
  })
  const res = sortRows(d, keys)
  return out(byCol ? transpose(res) : res)
}

function sortBy(a: Val[], ev: Ev): Val {
  const d = grid(a[0], ev)
  const keys: { by: Value[]; dir: number }[] = []
  let byCol: boolean | undefined
  for (let i = 1; i < a.length; i += 2) {
    const g = grid(a[i], ev)
    // a column as long as the array sorts its rows, a row as wide sorts its columns
    const col = g[0].length === 1 && g.length === d.length
    const row = g.length === 1 && g[0].length === d[0].length
    if (!col && !row) throw ERR.VALUE
    const cols = col && (byCol === undefined || !byCol) ? false : true
    if (byCol !== undefined && byCol !== cols) throw ERR.VALUE
    byCol = cols
    keys.push({ by: cols ? g[0] : g.map((r) => r[0]), dir: given(a, i + 1) ? direction(one(a[i + 1], ev)) : 1 })
  }
  if (byCol) return out(transpose(sortRows(transpose(d), keys)))
  return out(sortRows(d, keys))
}

/** for each of `by` a name that equal values share: text without regard to case, an empty cell as "", an error by its code */
function classes(by: Value[]): (number | string)[] {
  const names: (number | string)[] = []
  const idx = by.map((_, i) => i).sort((x, y) => order(by[x], by[y]))
  idx.forEach((x, i) => {
    const v = by[x]
    names[x] = v === null || v === '' ? '' : v instanceof FormulaError ? v.code : i && order(by[idx[i - 1]], v) === 0 ? names[idx[i - 1]] : i
  })
  return names
}

const rowKey = (row: Value[], empty = '') =>
  row.map((v) => (v === null ? empty : v instanceof FormulaError ? `e${v.code}` : typeof v === 'string' ? `s${v.toLowerCase()}` : typeof v === 'number' ? `n${v}` : `b${v}`)).join('\u0001')

/** the distinct rows, in the order they first come, with how many times each is there */
function distinct(d: Grid): { row: Value[]; n: number; first: number }[] {
  const seen = new Map<string, { row: Value[]; n: number; first: number }>()
  d.forEach((row, i) => {
    const k = rowKey(row)
    const hit = seen.get(k)
    if (hit) hit.n++
    else seen.set(k, { row, n: 1, first: i })
  })
  return [...seen.values()]
}

function unique(a: Val[], ev: Ev): Val {
  let d = grid(a[0], ev)
  const byCol = flag(a, 1, ev)
  const once = flag(a, 2, ev)
  if (byCol) d = transpose(d)
  const res = distinct(d)
    .filter((x) => !once || x.n === 1)
    .map((x) => x.row)
  if (!res.length) throw ERR.CALC
  return out(byCol ? transpose(res) : res)
}

function filter(a: Val[], ev: Ev): Val {
  const d = grid(a[0], ev)
  const inc = grid(a[1], ev)
  const keep = (v: Value): boolean => {
    if (v instanceof FormulaError) throw v
    if (typeof v === 'string') throw ERR.VALUE
    return v === true || (typeof v === 'number' && v !== 0)
  }
  let res: Grid
  if (inc[0].length === 1 && inc.length === d.length) res = d.filter((_, i) => keep(inc[i][0]))
  else if (inc.length === 1 && inc[0].length === d[0].length) {
    const cols = inc[0].map(keep)
    res = cols.some(Boolean) ? d.map((row) => row.filter((_, j) => cols[j])) : []
  } else throw ERR.VALUE
  if (!res.length) {
    if (a.length > 2) return a[2]
    throw ERR.CALC
  }
  return out(res)
}

// ---------------------------------------------------------------- shape

/** 1-based positions (negative: from the end) among `n`, as indexes */
function positions(args: Val[], ev: Ev, n: number): number[] {
  const res: number[] = []
  for (const x of args) {
    for (const v of list(x, ev)) {
      const k = Math.trunc(num(v))
      if (k === 0 || Math.abs(k) > n) throw ERR.VALUE
      res.push(k > 0 ? k - 1 : n + k)
    }
  }
  return res
}

/** the rows / columns TAKE keeps (`drop`: DROP leaves) of `n`, as [from, to) */
function span(n: number, k: number | undefined, drop: boolean): [number, number] {
  if (k === undefined) return [0, n]
  if (drop) return k >= 0 ? [Math.min(k, n), n] : [0, Math.max(0, n + k)]
  if (k === 0) throw ERR.CALC
  return k > 0 ? [0, Math.min(k, n)] : [Math.max(0, n + k), n]
}

function takeDrop(a: Val[], ev: Ev, drop: boolean): Val {
  const d = grid(a[0], ev)
  const [r0, r1] = span(d.length, given(a, 1) ? cut(a, 1, ev, 0) : undefined, drop)
  const [c0, c1] = span(d[0].length, given(a, 2) ? cut(a, 2, ev, 0) : undefined, drop)
  if (r1 <= r0 || c1 <= c0) throw ERR.CALC
  const src = a[0]
  // of a range, a range: what takes a reference (OFFSET, ROW…) still can
  if (src instanceof RangeV) return new RangeV(src.sheet, src.r0 + r0, src.c0 + c0, src.r0 + r1 - 1, src.c0 + c1 - 1)
  return out(d.slice(r0, r1).map((row) => row.slice(c0, c1)))
}

/** the arrays an argument of VSTACK, HSTACK, TOCOL and TOROW is: a range over several sheets is one of each, in their order (#1587) */
const grids = (v: Val, ev: Ev): Grid[] => (v instanceof UnionV && v.sheets ? v.areas.map((x) => grid(x, ev)) : [grid(v, ev)])

function stack(a: Val[], ev: Ev, vertical: boolean): Val {
  if (a.some((x) => x instanceof LambdaV)) return functions(a, ev, vertical)
  const parts = a.flatMap((x) => grids(x, ev).map((d) => (vertical ? d : transpose(d))))
  const w = Math.max(...parts.map((p) => p[0].length))
  const rows: Grid = []
  for (const p of parts) for (const row of p) rows.push(row.length === w ? row : [...row, ...new Array<Value>(w - row.length).fill(ERR.NA)])
  sized(rows.length, w)
  return out(vertical ? rows : transpose(rows))
}

/** functions side by side or one below the other, as GROUPBY and PIVOTBY take them: HSTACK(SUM, COUNT); names may stand with them */
function functions(a: Val[], ev: Ev, vertical: boolean): Val {
  const flip = <T>(d: T[][]): T[][] => (vertical ? d : d[0].map((_, j) => d.map((row) => row[j])))
  const rows = a.flatMap((x) => flip<LambdaV | Value>(x instanceof LambdaV ? (x.many ?? [[x]]) : grid(x, ev)))
  if (rows.some((row) => row.length !== rows[0].length)) throw ERR.VALUE
  return new LambdaV(() => ERR.VALUE, 0, INF, undefined, flip(rows))
}

/** TOCOL / TOROW: the values one after another (`ignore` 1: not the empty ones, 2: not the errors, 3: neither) */
function flatten(a: Val[], ev: Ev): Value[] {
  const ignore = cut(a, 1, ev, 0)
  if (ignore < 0 || ignore > 3) throw ERR.VALUE
  const byColumn = flag(a, 2, ev)
  const res: Value[] = []
  for (const row of grids(a[0], ev).flatMap((d) => (byColumn ? transpose(d) : d)))
    for (const v of row) {
      if (ignore & 1 && v === null) continue
      if (ignore & 2 && v instanceof FormulaError) continue
      res.push(v)
    }
  if (!res.length) throw ERR.CALC
  return res
}

function wrap(a: Val[], ev: Ev, byRows: boolean): Val {
  const d = grid(a[0], ev)
  if (d.length > 1 && d[0].length > 1) throw ERR.VALUE
  const xs = d.length === 1 ? d[0] : d.map((r) => r[0])
  const n = cut(a, 1, ev, 0)
  if (n < 1) throw ERR.NUM
  const pad: Value = a.length > 2 ? ev.scalar(a[2]) : ERR.NA
  // (a vector shorter than a line is one line, as long as it is)
  const width = Math.min(n, xs.length)
  const lines: Grid = []
  for (let i = 0; i < xs.length; i += n) {
    const line = xs.slice(i, i + n)
    while (line.length < width) line.push(pad)
    lines.push(line)
  }
  return out(byRows ? lines : transpose(lines))
}

function expand(a: Val[], ev: Ev): Val {
  const d = grid(a[0], ev)
  const h = given(a, 1) ? cut(a, 1, ev, 0) : d.length
  const w = given(a, 2) ? cut(a, 2, ev, 0) : d[0].length
  if (h < d.length || w < d[0].length) throw ERR.VALUE
  sized(h, w)
  const pad: Value = a.length > 3 ? ev.scalar(a[3]) : ERR.NA
  return out(Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => (i < d.length && j < d[0].length ? d[i][j] : pad))))
}

function trimRange(a: Val[], ev: Ev): Val {
  const src = a[0]
  const d = grid(src, ev)
  const rows = cut(a, 1, ev, 3)
  const cols = cut(a, 2, ev, 3)
  if (rows < 0 || rows > 3 || cols < 0 || cols > 3) throw ERR.VALUE
  const emptyRow = (i: number) => d[i].every((v) => v === null)
  const emptyCol = (j: number) => d.every((row) => row[j] === null)
  let r0 = 0
  let r1 = d.length - 1
  let c0 = 0
  let c1 = d[0].length - 1
  if (rows & 1) while (r0 <= r1 && emptyRow(r0)) r0++
  if (rows & 2) while (r1 >= r0 && emptyRow(r1)) r1--
  if (cols & 1) while (c0 <= c1 && emptyCol(c0)) c0++
  if (cols & 2) while (c1 >= c0 && emptyCol(c1)) c1--
  if (r1 < r0 || c1 < c0) throw ERR.REF
  if (src instanceof RangeV) return new RangeV(src.sheet, src.r0 + r0, src.c0 + c0, src.r0 + r1, src.c0 + c1)
  return out(d.slice(r0, r1 + 1).map((row) => row.slice(c0, c1 + 1)))
}

// ---------------------------------------------------------------- LAMBDA helpers

/** the value a function value gives for one cell: a single value (an array inside an array is #CALC!) */
function cellOf(v: Val, ev: Ev): Value {
  if (v instanceof LambdaV || v instanceof UnionV) return ERR.CALC
  if (v instanceof RefsV) return ERR.VALUE
  if (v instanceof RangeV || v instanceof ArrayV) {
    if (v.h !== 1 || v.w !== 1) return ERR.CALC
    return v instanceof RangeV ? ev.cell(v.sheet, v.r0, v.c0) : v.data[0][0]
  }
  return v
}

function fn(v: Val): LambdaV {
  if (v instanceof FormulaError) throw v
  if (!(v instanceof LambdaV)) throw ERR.VALUE
  return v
}

/** element (i, j) of an argument for a function value: of a range, the cell itself (a reference) */
function item(src: Val, d: Grid, i: number, j: number): Val {
  if (src instanceof RangeV) return new RangeV(src.sheet, src.r0 + i, src.c0 + j, src.r0 + i, src.c0 + j)
  return d[i][j]
}

/** row i (`vertical` false: column i) of an argument, a reference when the argument is one */
function line(src: Val, d: Grid, i: number, row: boolean): Val {
  if (src instanceof RangeV) return row ? new RangeV(src.sheet, src.r0 + i, src.c0, src.r0 + i, src.c1) : new RangeV(src.sheet, src.r0, src.c0 + i, src.r1, src.c0 + i)
  return new ArrayV(row ? [d[i]] : d.map((r) => [r[i]]))
}

/** an array of h × w, each of its values what `f` gives with the arguments `args` says */
function* made(h: number, w: number, f: LambdaV, args: (i: number, j: number) => Val[], ev: Ev): Generator<Call, Val, Val> {
  const res: Grid = []
  for (let i = 0; i < h; i++) {
    const row: Value[] = []
    for (let j = 0; j < w; j++) row.push(cellOf(yield { f, args: args(i, j) }, ev))
    res.push(row)
  }
  return out(res)
}

function map(a: Val[], ev: Ev) {
  const f = fn(a[a.length - 1])
  const srcs = a.slice(0, -1)
  const ds = srcs.map((x) => grid(x, ev))
  const h = Math.max(...ds.map((d) => d.length))
  const w = Math.max(...ds.map((d) => d[0].length))
  // (arrays of different sizes: #N/A where one has no value)
  return made(h, w, f, (i, j) => ds.map((d, k): Val => (i < d.length && j < d[0].length ? item(srcs[k], d, i, j) : ERR.NA)), ev)
}

function* reduce(a: Val[], ev: Ev, scan: boolean): Generator<Call, Val, Val> {
  const f = fn(a[2])
  const d = grid(a[1], ev)
  let acc: Val | undefined = a[0] === null ? undefined : a[0]
  const res: Grid = []
  for (let i = 0; i < d.length; i++) {
    const row: Value[] = []
    for (let j = 0; j < d[0].length; j++) {
      const x = item(a[1], d, i, j)
      // without a start, the first value is the start
      acc = acc === undefined ? (x instanceof RangeV ? ev.cell(x.sheet, x.r0, x.c0) : x) : yield { f, args: [acc, x] }
      if (scan) row.push(cellOf(acc, ev))
    }
    res.push(row)
  }
  if (scan) return out(res)
  return acc === undefined ? ERR.CALC : acc
}

function byLine(a: Val[], ev: Ev, rows: boolean) {
  const f = fn(a[1])
  const d = grid(a[0], ev)
  const n = rows ? d.length : d[0].length
  return made(rows ? n : 1, rows ? 1 : n, f, (i, j) => [line(a[0], d, rows ? i : j, rows)], ev)
}

// ---------------------------------------------------------------- matrices

function matrix(v: Val, ev: Ev): number[][] {
  return grid(v, ev).map((row) =>
    row.map((x) => {
      if (x instanceof FormulaError) throw x
      if (typeof x !== 'number') throw ERR.VALUE
      return x
    }),
  )
}

/** LU decomposition with partial pivoting, in place: the sign of the permutation, 0 when the matrix is singular */
function lu(m: number[][], perm: number[]): number {
  const n = m.length
  let sign = 1
  for (let k = 0; k < n; k++) {
    let p = k
    for (let i = k + 1; i < n; i++) if (Math.abs(m[i][k]) > Math.abs(m[p][k])) p = i
    if (m[p][k] === 0) return 0
    if (p !== k) {
      ;[m[p], m[k]] = [m[k], m[p]]
      ;[perm[p], perm[k]] = [perm[k], perm[p]]
      sign = -sign
    }
    for (let i = k + 1; i < n; i++) {
      const f = (m[i][k] /= m[k][k])
      if (f !== 0) for (let j = k + 1; j < n; j++) m[i][j] -= f * m[k][j]
    }
  }
  return sign
}

function determinant(src: number[][]): number {
  const n = src.length
  if (src.some((r) => r.length !== n)) throw ERR.VALUE
  const m = src.map((r) => r.slice())
  const sign = lu(
    m,
    m.map((_, i) => i),
  )
  if (!sign) return 0
  let det = sign
  for (let i = 0; i < n; i++) det *= m[i][i]
  return det
}

function inverse(src: number[][]): number[][] {
  const n = src.length
  if (src.some((r) => r.length !== n)) throw ERR.VALUE
  const m = src.map((r) => r.slice())
  const perm = m.map((_, i) => i)
  if (!lu(m, perm)) throw ERR.NUM
  // what is left of the pivots against the size of the matrix tells a singular one from rounding
  const scale = Math.max(...src.map((r) => Math.max(...r.map(Math.abs))))
  for (let i = 0; i < n; i++) if (Math.abs(m[i][i]) < scale * 1e-15) throw ERR.NUM
  const inv: number[][] = Array.from({ length: n }, () => new Array<number>(n).fill(0))
  for (let c = 0; c < n; c++) {
    // solve L U x = P e_c
    const x = new Array<number>(n).fill(0)
    for (let i = 0; i < n; i++) {
      let s = perm[i] === c ? 1 : 0
      for (let j = 0; j < i; j++) s -= m[i][j] * x[j]
      x[i] = s
    }
    for (let i = n - 1; i >= 0; i--) {
      let s = x[i]
      for (let j = i + 1; j < n; j++) s -= m[i][j] * x[j]
      x[i] = s / m[i][i]
    }
    for (let i = 0; i < n; i++) inv[i][c] = x[i]
  }
  return inv
}

// ---------------------------------------------------------------- GROUPBY / PIVOTBY

/** what GROUPBY and PIVOTBY work out of a group: one function, or several beside each other (HSTACK) or below (VSTACK) */
interface Work {
  list: { f: LambdaV; label: Value }[]
  /** undefined: one function, whose name is not said */
  along?: 'row' | 'column'
}

function works(v: Val): Work {
  const f = fn(v)
  if (!f.many) return { list: [{ f, label: null }] }
  const t = f.many
  const named = (x: LambdaV | Value | undefined, label?: LambdaV | Value) => {
    if (x instanceof FormulaError) throw x
    if (!(x instanceof LambdaV) || x.many || label instanceof LambdaV) throw ERR.VALUE
    // (a LAMBDA has no name of its own)
    return { f: x, label: label ?? x.name ?? 'CUSTOM' }
  }
  const [h, w] = [t.length, t[0].length]
  // (the names may be said in a second row, or column: VSTACK(HSTACK(SUM, MAX), {"Sum","Most"}))
  if (h === 1 || (h === 2 && t[1].every((x) => !(x instanceof LambdaV)))) return { along: 'row', list: t[0].map((x, j) => named(x, t[1]?.[j])) }
  if (w === 1 || (w === 2 && t.every((row) => !(row[1] instanceof LambdaV)))) return { along: 'column', list: t.map((row) => named(row[0], row[1])) }
  throw ERR.VALUE
}

/** the aggregate a function value gives of the values of a group (and of those it is a part of, for one that takes both: PERCENTOF) */
const aggregate = (f: LambdaV, ev: Ev, vals: ArrayV, all: () => ArrayV): Value => cellOf(ev.within(f, f.min === 2 ? [vals, all()] : [vals]), ev)

/** a row or a column of the result: the rows of the data with the fields `key` in common, all of them at first (no key) */
interface Group {
  /** how many of the fields its rows have in common: the first ones */
  at: number
  /** what they have in the last of those (the ones before it are those of the groups it is in: one key each would grow with their square) */
  last: Value
  rows: number[]
  /** the group it is a part of */
  of?: Group
  /** its parts, in the order they are shown; none: it is one for all of the fields */
  parts?: Group[]
}

/** the first fields of the rows of a group */
function keyOf(g: Group): Value[] {
  const key: Value[] = new Array<Value>(g.at)
  for (let x: Group | undefined = g; x?.at; x = x.of) key[x.at - 1] = x.last
  return key
}

/** the groups of `rows` by the fields, each in those of the fields before it (one level at a time: there may be thousands) */
function tree(fields: Grid, n: number, rows: number[]): Group {
  const all: Group = { at: 0, last: null, rows }
  for (let level = [all], at = 0; at < n; at++) {
    const next: Group[] = []
    for (const g of level) {
      if (g.rows.length === 1) g.parts = [{ at: at + 1, last: fields[g.rows[0]][at], rows: g.rows, of: g }]
      else {
        const seen = new Map<string, number[]>()
        for (const i of g.rows) {
          // (an empty cell and an empty text are one group)
          const k = rowKey([fields[i][at]], 's')
          const same = seen.get(k)
          if (same) same.push(i)
          else seen.set(k, [i])
        }
        g.parts = [...seen.values()].map((part) => ({ at: at + 1, last: fields[part[0]][at], rows: part.length === g.rows.length ? g.rows : part, of: g }))
      }
      for (const p of g.parts) next.push(p)
    }
    level = next
  }
  return all
}

/**
 * The parts of every group in the order `spec` asks for: numbers of fields, and past those of values (`value` gives the
 * one of a group: its total), negative for descending; what they leave open goes by the field. So the groups of the first
 * field stay together, in the order of their totals, and the ones inside each are ordered in it (#1583).
 */
function arrange(all: Group, spec: number[], n: number, value: (g: Group, k: number) => Value) {
  for (let level = [all]; level.length; level = level.flatMap((g) => g.parts ?? [])) for (const g of level) if (g.parts && g.parts.length > 1) arrangeParts(g, spec, n, value)
}

function arrangeParts(g: Group, spec: number[], n: number, value: (g: Group, k: number) => Value) {
  if (!g.parts) return
  const { at } = g
  const keys = spec.filter((s) => Math.abs(s) === at + 1 || Math.abs(s) > n)
  const found = new Map<Group, Value[]>()
  if (keys.length) for (const p of g.parts) found.set(p, keys.map((s) => (Math.abs(s) > n ? value(p, Math.abs(s) - n - 1) : p.last)))
  g.parts.sort((x, y) => {
    for (let i = 0; i < keys.length; i++) {
      const c = order(found.get(x)![i], found.get(y)![i], Math.sign(keys[i]))
      if (c) return c
    }
    return order(x.last, y.last)
  })
}

/** the last groups of a tree, for all of the fields */
function leaves(of: Group): Group[] {
  const out: Group[] = []
  const left = [of]
  for (let g = left.pop(); g; g = left.pop()) {
    if (!g.parts) out.push(g)
    else for (let i = g.parts.length - 1; i >= 0; i--) left.push(g.parts[i])
  }
  return out
}

/** numbers of `sort_order`; one past the fields and the values is #VALUE! */
function sortSpec(a: Val[], i: number, ev: Ev, most: number): number[] {
  if (!given(a, i)) return []
  return list(a[i], ev).map((v) => {
    const k = Math.trunc(num(v))
    if (!k || Math.abs(k) > most) throw ERR.VALUE
    return k
  })
}

/**
 * The lines shown of a tree. `depth`: 0 the groups alone, 1 the total of all as well, 2 those of the groups of the first
 * field, 3 of the first two…; the totals after what they add up, before it when negative.
 */
function shown(all: Group, depth: number, n: number): Group[] {
  const levels = Math.abs(depth)
  // (each needs a field more)
  if (levels > Math.max(1, n)) throw ERR.VALUE
  const out: Group[] = []
  const walk = (g: Group) => {
    if (g.at >= levels || !g.parts) {
      for (const p of leaves(g)) out.push(p)
      return
    }
    if (depth < 0) out.push(g)
    for (const p of g.parts) walk(p)
    if (depth > 0) out.push(g)
  }
  walk(all)
  return out
}

/** what stands in the `n` cells for the fields of a line: its fields, and the word for the total of all */
const named = (g: Group, depth: number, n: number): Value[] =>
  g.at || !n ? [...keyOf(g), ...new Array<Value>(n - g.at).fill('')] : [Math.abs(depth) > 1 ? 'Grand Total' : 'Total', ...new Array<Value>(n - 1).fill('')]

/** the fields or the values of an argument: their names (made up where the data have none), and the rows */
interface Part {
  n: number
  names: Value[]
  body: Grid
}

function part(v: Val, ev: Ev, has: boolean, kind: string): Part {
  const d = grid(v, ev)
  return { n: d[0].length, names: d[0].map((x, i) => (has ? (x ?? '') : `${kind} ${i + 1}`)), body: has ? d.slice(1) : d }
}

/** the rows of the data `filter_array` keeps */
function included(a: Val[], i: number, ev: Ev, n: number, has: boolean): number[] {
  const all = Array.from({ length: n }, (_, k) => k)
  if (!given(a, i)) return all
  let f = list(a[i], ev)
  if (has && f.length === n + 1) f = f.slice(1)
  if (f.length !== n) throw ERR.VALUE
  return all.filter((k) => {
    const v = f[k]
    if (v instanceof FormulaError) throw v
    return v === true || (typeof v === 'number' && v !== 0)
  })
}

interface Asked {
  rows?: Val
  cols?: Val
  values: Val
  f: Val
  headers: number
  depth: [number, number]
  /** the arguments with the order of the rows, and of the columns */
  sort: [number, number]
  filter: number
  /** the rows are ordered as they are, not in the groups of the fields before */
  table?: boolean
  /** which values the second argument of the function is given: 0 of the column, 1 the row, 2 all, 3 the column's group, 4 the row's */
  relative: number
}

/**
 * GROUPBY and PIVOTBY, which without columns is the same. The result as Excel lays it out: over the values a line with the
 * names of the column fields, one for each column field, one with the names of several functions, one with those of the row
 * fields and the values. (Measured, but for: the names of more than one column field, subtotals of columns, several
 * functions with another number of columns of values.)
 */
function pivot(a: Val[], ev: Ev, ask: Asked): Val {
  const work = works(ask.f)
  const values = grid(ask.values, ev)
  // the headers: 0 none, 1 yes (not shown), 2 none (made up), 3 yes (shown); left out: yes when the values start with a text
  // over a number, and shown where there are several functions
  const headers = given(a, ask.headers) ? cut(a, ask.headers, ev, 0) : undefined
  if (headers !== undefined && (headers < 0 || headers > 3)) throw ERR.VALUE
  const has = headers === undefined ? values.length > 1 && typeof values[0][0] === 'string' && typeof values[1][0] === 'number' : headers % 2 === 1
  const show = headers === undefined ? has && work.list.length > 1 : headers >= 2
  const vs = part(ask.values, ev, has, 'Value')
  const none: Part = { n: 0, names: [], body: vs.body.map(() => []) }
  const rf = ask.rows === undefined ? none : part(ask.rows, ev, has, 'Row Field')
  const cf = ask.cols === undefined ? none : part(ask.cols, ev, has, 'Column Field')
  if (rf.body.length !== vs.body.length || cf.body.length !== vs.body.length || !(rf.n + cf.n)) throw ERR.VALUE
  const kept = included(a, ask.filter, ev, vs.body.length, has)
  if (!kept.length) throw ERR.CALC
  const [rowDepth, colDepth] = ask.depth.map((i) => (given(a, i) ? cut(a, i, ev, 0) : 1))
  const relative = given(a, ask.relative) ? cut(a, ask.relative, ev, 0) : 0
  if (relative < 0 || relative > 4) throw ERR.VALUE

  // what stands side by side for one group of columns: a function of a column of values (as many functions as columns: one each)
  const { list: fs, along } = work
  const beside: { f: number; v: number }[] =
    along !== 'row' ? vs.names.map((_, v) => ({ f: 0, v }))
    : fs.length === vs.n ? fs.map((_, f) => ({ f, v: f }))
    : fs.flatMap((_, f) => vs.names.map((_, v) => ({ f, v })))
  const below = along === 'column' ? fs.length : 1
  // (what many cells are compared with, a total say, is read once)
  const read = new WeakMap<number[], ArrayV[]>()
  const column = (v: number, of: number[]): ArrayV => {
    let got = read.get(of)
    if (!got) read.set(of, (got = []))
    return (got[v] ??= new ArrayV(of.map((i) => [vs.body[i][v]]), true))
  }
  // (a share is of a sum: that is added up once, not for each cell)
  const sums = new WeakMap<ArrayV, ArrayV>()
  const compareWith = (f: LambdaV, v: number, of: number[]): ArrayV => {
    const all = column(v, of)
    if (f.name !== 'PERCENTOF') return all
    let one = sums.get(all)
    if (!one) sums.set(all, (one = new ArrayV([[guard(() => sum(nums([all], ev)))]], true)))
    return one
  }
  const total = (g: Group, k: number) => aggregate(fs[beside[k].f].f, ev, column(beside[k].v, g.rows), () => compareWith(fs[beside[k].f].f, beside[k].v, kept))

  const rows = tree(rf.body, rf.n, kept)
  const cols = tree(cf.body, cf.n, kept)
  const rowSort = sortSpec(a, ask.sort[0], ev, rf.n + beside.length)
  if (ask.table) {
    if (Math.abs(rowDepth) > 1) throw ERR.VALUE
    const flat = leaves(rows)
    const keys = new Map(flat.map((g) => [g, keyOf(g)]))
    const by = new Map(flat.map((g) => [g, rowSort.map((s) => (Math.abs(s) > rf.n ? total(g, Math.abs(s) - rf.n - 1) : keys.get(g)![Math.abs(s) - 1]))]))
    flat.sort((x, y) => {
      for (let i = 0; i < rowSort.length; i++) {
        const c = order(by.get(x)![i], by.get(y)![i], Math.sign(rowSort[i]))
        if (c) return c
      }
      for (let i = 0; i < rf.n; i++) {
        const c = order(keys.get(x)![i], keys.get(y)![i])
        if (c) return c
      }
      return 0
    })
    rows.parts = flat
  } else arrange(rows, rowSort, rf.n, total)
  arrange(cols, sortSpec(a, ask.sort[1], ev, cf.n + beside.length), cf.n, total)
  const rowLines = rf.n ? shown(rows, rowDepth, rf.n) : [rows]
  const colLines = cf.n ? shown(cols, colDepth, cf.n) : [cols]
  const left = rf.n + (along === 'column' ? 1 : 0)
  sized(rowLines.length * below, left + colLines.length * beside.length)

  const res: Grid = []
  const blanks = (k: number) => new Array<Value>(k).fill('')
  const across = (at: (g: Group, k: number) => Value) => colLines.flatMap((g) => beside.map((_, k) => at(g, k)))
  if (cf.n) {
    if (show) {
      const w = colLines.length * beside.length
      res.push([...blanks(left), ...cf.names.slice(0, w), ...blanks(Math.max(0, w - cf.n))])
    }
    const names = new Map(colLines.map((g) => [g, named(g, colDepth, cf.n)]))
    for (let k = 0; k < cf.n; k++) res.push([...blanks(left), ...across((g) => names.get(g)![k] ?? '')])
  }
  if (along === 'row') res.push([...blanks(left), ...across((_, k) => fs[beside[k].f].label)])
  if (show) res.push([...rf.names, ...blanks(left - rf.n), ...across((_, k) => vs.names[beside[k].v])])

  // the rows of the data in each last group of columns, for one line of rows at a time
  const ends = leaves(cols)
  const endOf = new Int32Array(vs.body.length)
  const within = new Map<Group, number[]>()
  ends.forEach((g, j) => {
    for (const i of g.rows) endOf[i] = j
    for (let of: Group | undefined = g; of; of = of.of) within.get(of)?.push(j) ?? within.set(of, [j])
  })
  const inLine = (line: Group) => {
    if (!cf.n) return () => line.rows
    const by = new Map<number, number[]>()
    for (const i of line.rows) {
      const j = endOf[i]
      const same = by.get(j)
      if (same) same.push(i)
      else by.set(j, [i])
    }
    return (g: Group): number[] => {
      if (g === cols) return line.rows
      const js = within.get(g)!
      if (js.length === 1) return by.get(js[0]) ?? []
      // (in the order of the data: what joins texts goes by it)
      return js.flatMap((j) => by.get(j) ?? []).sort((x, y) => x - y)
    }
  }
  // the rows of the group a line is in, by columns: the same for all lines of it
  let above: { of: Group; at: (g: Group) => number[] } | undefined
  const parent = (of: Group, g: Group): number[] => {
    if (above?.of !== of) {
      const hit = inLine(of)
      const kept = new Map<Group, number[]>()
      above = { of, at: (g) => kept.get(g) ?? kept.set(g, hit(g)).get(g)! }
    }
    return above.at(g)
  }
  for (const line of rowLines) {
    const hit = inLine(line)
    // (what `relative_to` names)
    const compared = (g: Group): number[] =>
      relative === 0 ? g.rows
      : relative === 1 ? line.rows
      : relative === 2 ? kept
      : relative === 3 ? hit(g.of ?? g)
      : line.of && line.of !== rows ? parent(line.of, g) : g.rows
    for (let b = 0; b < below; b++)
      res.push([
        ...named(line, rowDepth, rf.n),
        ...(along === 'column' ? [fs[b].label] : []),
        ...across((g, k) => {
          const of = hit(g)
          if (!of.length) return ''
          const { f, v } = beside[k]
          const work = fs[along === 'column' ? b : f].f
          return aggregate(work, ev, column(v, of), () => compareWith(work, v, compared(g)))
        }),
      ])
  }
  return out(res)
}

const groupBy = (a: Val[], ev: Ev): Val => {
  const table = given(a, 7) ? cut(a, 7, ev, 0) : 0
  if (table !== 0 && table !== 1) throw ERR.VALUE
  return pivot(a, ev, { rows: a[0], values: a[1], f: a[2], headers: 3, depth: [4, 99], sort: [5, 99], filter: 6, table: table === 1, relative: 99 })
}
const pivotBy = (a: Val[], ev: Ev): Val =>
  pivot(a, ev, { rows: a[0] ?? undefined, cols: a[1] ?? undefined, values: a[2], f: a[3], headers: 4, depth: [5, 7], sort: [6, 8], filter: 9, relative: 10 })

// ---------------------------------------------------------------- registry

export const ARRAY: Record<string, FnDef> = {
  SEQUENCE: A(1, 4, (a, ev) => {
    const h = given(a, 0) ? whole(one(a[0], ev)) : 1
    const w = given(a, 1) ? whole(one(a[1], ev)) : 1
    const start = given(a, 2) ? num(one(a[2], ev)) : 1
    const step = given(a, 3) ? num(one(a[3], ev)) : 1
    if (h < 0 || w < 0) throw ERR.VALUE
    sized(h, w)
    return out(Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => start + step * (i * w + j))))
  }),
  RANDARRAY: A(0, 5, (a, ev) => {
    const h = given(a, 0) ? whole(one(a[0], ev)) : 1
    const w = given(a, 1) ? whole(one(a[1], ev)) : 1
    const lo = given(a, 2) ? num(one(a[2], ev)) : 0
    const hi = given(a, 3) ? num(one(a[3], ev)) : 1
    const int = flag(a, 4, ev)
    if (h < 0 || w < 0 || lo > hi || (int && (!Number.isInteger(lo) || !Number.isInteger(hi)))) throw ERR.VALUE
    sized(h, w)
    return out(Array.from({ length: h }, () => Array.from({ length: w }, () => (int ? lo + Math.floor(Math.random() * (hi - lo + 1)) : lo + Math.random() * (hi - lo)))))
  }),
  TRANSPOSE: A(1, 1, ([v], ev) => out(transpose(grid(v, ev)))),
  FILTER: A(2, 3, ofRanges(2, filter)),
  SORT: A(1, 4, sort),
  SORTBY: A(2, INF, ofRanges(INF, sortBy)),
  UNIQUE: A(1, 3, unique),
  CHOOSECOLS: A(2, INF, (a, ev) => {
    const d = grid(a[0], ev)
    const idx = positions(a.slice(1), ev, d[0].length)
    return out(d.map((row) => idx.map((j) => row[j])))
  }),
  CHOOSEROWS: A(2, INF, (a, ev) => {
    const d = grid(a[0], ev)
    return out(positions(a.slice(1), ev, d.length).map((i) => d[i]))
  }),
  HSTACK: A(1, INF, (a, ev) => stack(a, ev, false)),
  VSTACK: A(1, INF, (a, ev) => stack(a, ev, true)),
  TOCOL: A(1, 3, (a, ev) => out(flatten(a, ev).map((v) => [v]))),
  TOROW: A(1, 3, (a, ev) => out([flatten(a, ev)])),
  WRAPCOLS: A(2, 3, (a, ev) => wrap(a, ev, false)),
  WRAPROWS: A(2, 3, (a, ev) => wrap(a, ev, true)),
  TAKE: A(2, 3, (a, ev) => takeDrop(a, ev, false)),
  DROP: A(2, 3, ofRanges(1, (a, ev) => takeDrop(a, ev, true))),
  EXPAND: A(2, 4, expand),
  TRIMRANGE: A(1, 3, trimRange),
  // `A1:.A10`, `A.:.A` as a file writes them (`withTrims`)
  _TRO_ALL: A(1, 1, (a, ev) => trimRange([a[0], 3, 3], ev)),
  _TRO_LEADING: A(1, 1, (a, ev) => trimRange([a[0], 1, 1], ev)),
  _TRO_TRAILING: A(1, 1, (a, ev) => trimRange([a[0], 2, 2], ev)),
  GROUPBY: A(3, 8, ofRanges(2, groupBy)),
  PIVOTBY: A(4, 11, ofRanges(3, pivotBy)),

  MAP: C(2, INF, map),
  REDUCE: C(3, 3, (a, ev) => reduce(a, ev, false)),
  SCAN: C(3, 3, (a, ev) => reduce(a, ev, true)),
  BYROW: C(2, 2, (a, ev) => byLine(a, ev, true)),
  BYCOL: C(2, 2, (a, ev) => byLine(a, ev, false)),
  MAKEARRAY: C(3, 3, (a, ev) => {
    const h = cut(a, 0, ev, 0)
    const w = cut(a, 1, ev, 0)
    const f = fn(a[2])
    if (h < 1 || w < 1) throw ERR.VALUE
    sized(h, w)
    return made(h, w, f, (i, j) => [i + 1, j + 1], ev)
  }),

  MMULT: A(2, 2, (a, ev) => {
    const x = matrix(a[0], ev)
    const y = matrix(a[1], ev)
    if (x[0].length !== y.length) throw ERR.VALUE
    return out(
      x.map((row) =>
        y[0].map((_, j) => {
          let s = 0
          for (let k = 0; k < y.length; k++) s += row[k] * y[k][j]
          if (!Number.isFinite(s)) throw ERR.NUM
          return s
        }),
      ),
    )
  }),
  MDETERM: A(1, 1, ([v], ev) => {
    const d = determinant(matrix(v, ev))
    if (!Number.isFinite(d)) throw ERR.NUM
    return d
  }),
  MINVERSE: A(1, 1, ([v], ev) => out(inverse(matrix(v, ev)))),
  MUNIT: A(1, 1, ([v], ev) => {
    const n = Math.trunc(num(one(v, ev)))
    if (n < 1) throw ERR.VALUE
    sized(n, n)
    return out(Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))))
  }),

  // Google Sheets
  ARRAYFORMULA: L(1, 1, (a, ev) => ev.evaluate(a[0], false)),
  FLATTEN: A(1, INF, (a, ev) => out(a.flatMap((x) => grid(x, ev).flat()).map((v) => [v]))),
  ARRAY_CONSTRAIN: A(3, 3, (a, ev) => {
    const d = grid(a[0], ev)
    const h = cut(a, 1, ev, 0)
    const w = cut(a, 2, ev, 0)
    if (h < 1 || w < 1) throw ERR.VALUE
    return out(d.slice(0, h).map((row) => row.slice(0, w)))
  }),
  SORTN: A(1, INF, (a, ev) => {
    const d = grid(a[0], ev)
    const n = cut(a, 1, ev, 1)
    const ties = cut(a, 2, ev, 0)
    if (n < 0 || ties < 0 || ties > 3) throw ERR.VALUE
    const keys: { by: Value[]; dir: number }[] = []
    for (let i = 3; i < a.length; i += 2) {
      const col = grid(a[i], ev)
      // a column of the range by its number, or a column of values as long as it
      const by = col.length === 1 && col[0].length === 1 ? d.map((row) => row[Math.trunc(num(col[0][0])) - 1]) : col.map((r) => r[0])
      if (by.length !== d.length || by.some((v) => v === undefined)) throw ERR.VALUE
      keys.push({ by, dir: flag(a, i + 1, ev, true) ? 1 : -1 })
    }
    // no column named: the first one, and the others in turn where rows tie
    if (!keys.length) keys.push(...d[0].map((_, c) => ({ by: d.map((row) => row[c]), dir: 1 })))
    const idx = d.map((_, i) => i)
    const cmp = (x: number, y: number) => {
      for (const k of keys) {
        const c = order(k.by[x], k.by[y], k.dir)
        if (c) return c
      }
      return 0
    }
    idx.sort((x, y) => cmp(x, y) || x - y)
    let pick: number[]
    if (ties === 0) pick = idx.slice(0, n)
    // 1: and the rows that tie with the last one; 2: the first row of each of the first n values of the sort columns; 3: all rows of them
    else if (ties === 1) pick = idx.filter((x, i) => i < n || (n > 0 && cmp(x, idx[n - 1]) === 0))
    else {
      const parts = keys.map((k) => classes(k.by))
      const key = idx.map((x) => parts.map((p) => p[x]).join())
      const kept = new Set([...new Set(key)].slice(0, n))
      // (a value is taken out of the set with its first row)
      pick = idx.filter((_, i) => (ties === 2 ? kept.delete(key[i]) : kept.has(key[i])))
    }
    if (!pick.length) throw ERR.NA
    return out(pick.map((i) => d[i]))
  }),
}
