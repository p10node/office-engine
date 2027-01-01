/** Lookup & reference functions. */
import { A, flat, grid, guard, lift, pick, type Ev, type FnDef } from './fn'
import { cellsOf, halves, type Cells } from './kept'
import { INTERSECT } from './parser'
import { regexOf } from './regex'
import { sameSheet, type RefAddr } from './refs'
import { ERR, FormulaError, MAX_COL, MAX_ROW, type Value } from './types'
import { ArrayV, bool, compare, hasWildcard, int, manyDigits, num, RangeV, RefsV, str, UnionV, valueEq, whole, wildcard, type Val } from './values'

/** a row or column to search: its values, and what is kept of them when formulas share the range */
interface Line {
  list: Value[]
  kept?: Cells
}

/** the cells of a range as one line (`all`), or its column / row `at` */
function line(d: Value[][], which: 'all' | 'col' | 'row', at = 0): Line {
  const kept = cellsOf(d, which, at)
  if (kept) return { list: kept.list, kept }
  return { list: which === 'all' ? flat(d) : which === 'col' ? d.map((row) => row[at]) : d[at] }
}

/** the first cell (the last, searching from the end) that `is`; -1 if none */
function findWhere(list: Value[], last: boolean, is: (v: Value) => boolean): number {
  if (!last) return list.findIndex(is)
  for (let i = list.length - 1; i >= 0; i--) if (is(list[i])) return i
  return -1
}

/** Index of the first exact match (case-insensitive; wildcards when `wild` and x is text), -1 if none. */
function findExact({ list, kept }: Line, x: Value, wild: boolean, last = false): number {
  if (wild && typeof x === 'string' && hasWildcard(x)) {
    const re = wildcard(x)
    return findWhere(list, last, (v) => typeof v === 'string' && re.test(v))
  }
  const known = kept?.ready() ? kept.find(x, last) : undefined
  if (known !== undefined) return known
  // (among card numbers of 16 digits, more than `=` tells apart, the very one comes first)
  const same = manyDigits(x) ? findWhere(list, last, (v) => v === x) : -1
  return same >= 0 ? same : findWhere(list, last, (v) => valueEq(v, x))
}

/** the first text (the last, searching from the end) in which the regular expression `x` finds something; -1 if none */
function findRegex({ list }: Line, x: Value, last: boolean): number {
  const re = regexOf(str(x))
  // (what the search may cost grows with the texts it goes through)
  const meter = { left: 1_000_000 }
  return findWhere(list, last, (v) => {
    if (typeof v !== 'string') return false
    meter.left += 100 + 50 * v.length
    return re.test(v, meter)
  })
}

/**
 * Approximate match on sorted data. dir=1: last value <= x (ascending), `n` cells in all (see `halves`); dir=-1: the
 * first value equal to x, else the last one above it (descending). Values of another type are skipped, as Excel does.
 */
function findApprox({ list, kept }: Line, x: Value, dir: 1 | -1, n: number): number {
  if (dir === 1) return kept?.ready() ? kept.upTo(x, n) : halves(list, x, n)
  const known = kept?.ready() ? kept.downTo(x) : undefined
  if (known !== undefined) return known
  let best = -1
  for (let i = 0; i < list.length; i++) {
    const v = list[i]
    if (v === null || v instanceof FormulaError || typeof v !== typeof x) continue
    const c = compare(v, x)
    if (c === 0) return i
    if (c < 0) break
    best = i
  }
  return best
}

/** how many cells a line of `v` has as it is written: those of a whole column are more than the ones read of it */
const length = (v: Val, { list }: Line, line: 'col' | 'row' | 'all'): number => (v instanceof RangeV ? (line === 'all' ? v.h * v.w : line === 'col' ? v.h : v.w) : list.length)

/**
 * The exact match, else the next larger (dir 1) or next smaller (-1) value: the first of it in the order searched. Every
 * text is larger than every number, and TRUE than both (#1699).
 */
function findNear(of: Line, x: Value, dir: 1 | -1, last: boolean): number {
  const exact = findExact(of, x, false, last)
  if (exact >= 0) return exact
  const known = of.kept?.ready() ? of.kept.beyond(x, dir, last) : undefined
  if (known !== undefined) return known
  const { list } = of
  if (x === null) return -1
  let best: Value = null
  let i = -1
  for (let n = 0; n < list.length; n++) {
    const k = last ? list.length - 1 - n : n
    const v = list[k]
    if (v === null || v instanceof FormulaError) continue
    const c = compare(v, x)
    if (dir === 1 ? c > 0 && (best === null || compare(v, best) < 0) : c < 0 && (best === null || compare(v, best) > 0)) {
      best = v
      i = k
    }
  }
  return i
}

function lookupValue(v: Val, ev: Ev): Value {
  const x = ev.scalar(v)
  if (x instanceof FormulaError) throw x
  return x
}

/** the longest text MATCH, VLOOKUP and HLOOKUP look for in cells in no order; a longer one is #VALUE! (#1699) */
const MAX_SOUGHT = 255
const sought = (x: Value): Value => {
  if (typeof x === 'string' && x.length > MAX_SOUGHT) throw ERR.VALUE
  return x
}

function vhlookup(a: Val[], ev: Ev, vertical: boolean): Value {
  // (an empty lookup value is 0 here and in MATCH; XLOOKUP and XMATCH look for an empty cell)
  const x = lookupValue(a[0], ev) ?? 0
  const d = grid(a[1], ev)
  const idx = whole(ev.scalar(a[2]))
  const approx = a.length > 3 ? bool(ev.scalar(a[3])) : true
  if (idx < 1) throw ERR.VALUE
  const keys = line(d, vertical ? 'col' : 'row')
  const i = approx ? findApprox(keys, x, 1, length(a[1], keys, vertical ? 'col' : 'row')) : findExact(keys, sought(x), true)
  if (i < 0) throw ERR.NA
  // (only now, as Excel: a value that is not in the list is #N/A whatever the column, and IFNA catches it)
  if (idx > (vertical ? d[0].length : d.length)) throw ERR.REF
  return vertical ? d[i][idx - 1] : d[idx - 1][i]
}

function match(a: Val[], ev: Ev): number {
  const x = lookupValue(a[0], ev) ?? 0
  const d = grid(a[1], ev)
  if (d.length > 1 && d[0].length > 1) throw ERR.NA
  const list = line(d, 'all')
  const type = a.length > 2 ? Math.sign(num(ev.scalar(a[2]))) : 1
  const i = type === 0 ? findExact(list, sought(x), true) : findApprox(list, x, type as 1 | -1, length(a[1], list, 'all'))
  if (i < 0) throw ERR.NA
  return i + 1
}

/** Row i (vertical) or column i of a range/array, as a reference when possible. */
function slice(v: Val, d: Value[][], i: number, vertical: boolean): Val {
  if (v instanceof RangeV)
    return vertical ? new RangeV(v.sheet, v.r0 + i, v.c0, v.r0 + i, v.c1) : new RangeV(v.sheet, v.r0, v.c0 + i, v.r1, v.c0 + i)
  const out = vertical ? [d[i]] : d.map((row) => [row[i]])
  return out[0].length === 1 && out.length === 1 ? out[0][0] : new ArrayV(out)
}

function xlookup(a: Val[], ev: Ev): Val {
  const x = lookupValue(a[0], ev)
  const look = grid(a[1], ev)
  const ret = grid(a[2], ev)
  const vertical = look[0].length === 1
  if (!vertical && look.length !== 1) throw ERR.VALUE
  if (vertical ? ret.length !== look.length : ret[0].length !== look[0].length) throw ERR.VALUE
  const notFound = a.length > 3 && a[3] !== null ? a[3] : undefined
  const mode = a.length > 4 ? whole(ev.scalar(a[4])) : 0
  const search = a.length > 5 ? whole(ev.scalar(a[5])) : 1
  // (there is no search by halves for a pattern, #1699)
  if (mode === 2 && Math.abs(search) === 2) throw ERR.VALUE
  const list = line(look, 'all')
  const last = search < 0
  let i = -1
  if (mode === 0 || mode === 2) i = findExact(list, x, mode === 2, last)
  else if (mode === 1 || mode === -1) i = findNear(list, x, mode, last)
  else if (mode === 3) i = findRegex(list, x, last)
  else throw ERR.VALUE
  if (i < 0) {
    if (notFound !== undefined) return notFound
    throw ERR.NA
  }
  return slice(a[2], ret, i, vertical)
}

/** XMATCH(value, array, [match_mode], [search_mode]): the position of a value in a row or column */
function xmatch(a: Val[], ev: Ev): number {
  const x = lookupValue(a[0], ev)
  const d = grid(a[1], ev)
  if (d.length > 1 && d[0].length > 1) throw ERR.VALUE
  const mode = a.length > 2 && a[2] !== null ? whole(ev.scalar(a[2])) : 0
  const search = a.length > 3 && a[3] !== null ? whole(ev.scalar(a[3])) : 1
  if (search !== 1 && search !== -1 && search !== 2 && search !== -2) throw ERR.VALUE
  if (mode === 2 && Math.abs(search) === 2) throw ERR.VALUE
  const list = line(d, 'all')
  const last = search === -1
  let i = -1
  if (mode === 0 || mode === 2) i = findExact(list, x, mode === 2, last)
  else if (mode === 1 || mode === -1) i = findNear(list, x, mode, last)
  else if (mode === 3) i = findRegex(list, x, last)
  else throw ERR.VALUE
  if (i < 0) throw ERR.NA
  return i + 1
}

function lookup(a: Val[], ev: Ev): Value {
  const x = lookupValue(a[0], ev)
  const d = grid(a[1], ev)
  let keys: Line
  let vals: Value[]
  let along: 'col' | 'row' | 'all' = 'all'
  if (a.length > 2) {
    keys = line(d, 'all')
    vals = line(grid(a[2], ev), 'all').list
  } else if (d[0].length > d.length) {
    keys = line(d, (along = 'row'))
    vals = d[d.length - 1]
  } else {
    keys = line(d, (along = 'col'))
    vals = line(d, 'col', d[0].length - 1).list
  }
  const i = findApprox(keys, x, 1, length(a[1], keys, along))
  if (i < 0) throw ERR.NA
  if (i < vals.length) return vals[i]
  // a row or a column of results shorter than that of the values goes on in the cells after it, as in Excel (#1707)
  const to = a[2]
  if (!(to instanceof RangeV) || (to.h > 1 && to.w > 1)) throw ERR.NA
  const down = to.h > 1 || (to.w === 1 && d.length > 1)
  const [r, c] = down ? [to.r0 + i, to.c0] : [to.r0, to.c0 + i]
  if (r > MAX_ROW || c > MAX_COL) throw ERR.NA
  return ev.cell(to.sheet, r, c)
}

function index(a: Val[], ev: Ev): Val {
  let src = a[0]
  if (src instanceof UnionV) {
    const k = a.length > 3 ? int(ev.scalar(a[3])) : 1
    if (k < 1 || k > src.areas.length) throw ERR.REF
    src = src.areas[k - 1]
  } else if (a.length > 3 && a[3] !== null && whole(ev.scalar(a[3])) !== 1) throw ERR.REF
  const h = src instanceof RangeV || src instanceof ArrayV ? src.h : 1
  const w = src instanceof RangeV || src instanceof ArrayV ? src.w : 1
  let r = whole(ev.scalar(a[1]))
  let c: number
  if (a.length > 2) c = whole(ev.scalar(a[2]))
  else if (h === 1) [r, c] = [1, r]
  else if (w === 1) c = 1
  else c = 0
  if (r < 0 || c < 0) throw ERR.VALUE
  if (r > h || c > w) throw ERR.REF
  if (src instanceof RangeV) {
    const [r0, r1] = r ? [src.r0 + r - 1, src.r0 + r - 1] : [src.r0, src.r1]
    const [c0, c1] = c ? [src.c0 + c - 1, src.c0 + c - 1] : [src.c0, src.c1]
    return new RangeV(src.sheet, r0, c0, r1, c1)
  }
  if (src instanceof ArrayV) {
    const rows = r ? [src.data[r - 1]] : src.data
    const out = rows.map((row) => (c ? [row[c - 1]] : row))
    return out.length === 1 && out[0].length === 1 ? out[0][0] : new ArrayV(out)
  }
  return src
}

/** the reference `ref` moved by the rows and columns, resized to the height and width (undefined: its own) */
function moved(ref: RangeV, rows: Value, cols: Value, height: Value | undefined, width: Value | undefined): RangeV {
  const dr = int(rows)
  const dc = int(cols)
  const h = height === undefined ? ref.h : int(height)
  const w = width === undefined ? ref.w : int(width)
  if (h === 0 || w === 0) throw ERR.REF
  let r0 = ref.r0 + dr
  let c0 = ref.c0 + dc
  let r1 = r0 + h - 1
  let c1 = c0 + w - 1
  if (h < 0) [r0, r1] = [r0 + h + 1, r0]
  if (w < 0) [c0, c1] = [c0 + w + 1, c0]
  if (r0 < 0 || c0 < 0 || r1 > MAX_ROW || c1 > MAX_COL) throw ERR.REF
  return new RangeV(ref.sheet, r0, c0, r1, c1)
}

function offset(a: Val[], ev: Ev, top: boolean): Val {
  const ref = a[0]
  if (ref instanceof FormulaError) throw ref
  if (!(ref instanceof RangeV)) throw ERR.VALUE
  // the rows and columns, and the height and width where given: with an array among them, one reference per element
  const nums = [1, 2, 3, 4].map((i) => (i < 3 || (a.length > i && a[i] !== null) ? ev.single(a[i], top) : undefined))
  let h = 0
  let w = 0
  for (const n of nums) {
    if (!Array.isArray(n)) continue
    h = Math.max(h, n.length)
    w = Math.max(w, n[0].length)
  }
  const at = (i: number, j: number) => {
    const [dr, dc, height, width] = nums.map((n) => (Array.isArray(n) ? pick(n, i, j) : n))
    return moved(ref, dr as Value, dc as Value, height, width)
  }
  if (!h) return at(0, 0)
  return new RefsV(Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => guard(() => at(i, j)))))
}

const R1C1 = '(?:R(\\[-?\\d+\\]|\\d*))?(?:C(\\[-?\\d+\\]|\\d*))?'
const RE_R1C1 = new RegExp(`^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?(?=[RC])${R1C1}(?:(:)(?=[RC])${R1C1})?$`, 'i')

/**
 * R1C1 text (absolute R2C3 or relative R[1]C[-1]) relative to the formula cell; without its row a whole column (`C5`),
 * without its column a whole row (#1705).
 */
function parseR1C1(text: string, ev: Ev): RefAddr | null {
  const m = RE_R1C1.exec(text.trim())
  if (!m) return null
  const [, , , row, col, two, row2 = two ? undefined : row, col2 = two ? undefined : col] = m
  // (`R1C1:C3` is none)
  if ((row === undefined) !== (row2 === undefined) || (col === undefined) !== (col2 === undefined)) return null
  const part = (t: string, base: number) => (t === '' ? base : t[0] === '[' ? base + Number(t.slice(1, -1)) : Number(t) - 1)
  const [r0, r1] = row === undefined ? [0, MAX_ROW] : [part(row, ev.r), part(row2!, ev.r)]
  const [c0, c1] = col === undefined ? [0, MAX_COL] : [part(col, ev.c), part(col2!, ev.c)]
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]
  return {
    sheet,
    kind: 'area',
    r0: Math.min(r0, r1),
    c0: Math.min(c0, c1),
    r1: Math.max(r0, r1),
    c1: Math.max(c0, c1),
    ar0: true,
    ac0: true,
    ar1: true,
    ac1: true,
  }
}

function indirect(a: Val[], ev: Ev, top: boolean): Val {
  // the text: one for each element when it is an array (as OFFSET's offsets are), else the one value
  const texts = ev.single(a[0], top)
  const a1 = a.length > 1 ? bool(ev.scalar(a[1])) : true
  const ref = (t: Value): Val => {
    const text = str(t)
    // (nothing may stand before it, not a space either)
    if (/^\s/.test(text)) throw ERR.REF
    // (R1C1 text may also be a name or a table's: what is no R1C1 cell is read as A1 text is)
    const r = a1 ? null : parseR1C1(text, ev)
    if (!r) return ev.reference(text, a1)
    if (r.r0 < 0 || r.c0 < 0 || r.r1 > MAX_ROW || r.c1 > MAX_COL) throw ERR.REF
    if (r.sheet !== undefined && !ev.hasSheet(r.sheet)) throw ERR.REF
    return new RangeV(r.sheet ?? ev.sheet, r.r0, r.c0, r.r1, r.c1)
  }
  if (!Array.isArray(texts)) return ref(texts)
  if (texts.length === 1 && texts[0].length === 1) return ref(texts[0][0])
  // a reference for each element; a multi-area one (a name for a union) has no place in a RefsV: #VALUE!
  return new RefsV(
    texts.map((row) =>
      row.map((t) =>
        guard(() => {
          const v = ref(t)
          if (!(v instanceof RangeV)) throw ERR.VALUE
          return v
        }),
      ),
    ),
  )
}

function rowcol(a: Val[], ev: Ev, top: boolean, isRow: boolean): Val {
  if (!a.length || a[0] === null) return (isRow ? ev.r : ev.c) + 1
  const v = a[0]
  if (!(v instanceof RangeV)) throw v instanceof FormulaError ? v : ERR.VALUE
  const start = isRow ? v.r0 : v.c0
  const n = isRow ? v.h : v.w
  if (n === 1 || top) return start + 1
  const seq = Array.from({ length: n }, (_, k) => start + k + 1)
  return new ArrayV(isRow ? seq.map((x) => [x]) : [seq])
}

function dims(v: Val, rows: boolean): number {
  if (v instanceof RangeV || v instanceof ArrayV) return rows ? v.h : v.w
  if (v instanceof UnionV) throw ERR.REF
  if (v instanceof FormulaError) throw v
  return 1
}

/** the cells two references both have; none: #NULL! */
function intersection(a: Val[]): Val {
  const [x, y] = a
  if (x instanceof FormulaError) throw x
  if (y instanceof FormulaError) throw y
  if (!(x instanceof RangeV) || !(y instanceof RangeV) || !sameSheet(x.sheet, y.sheet)) throw ERR.VALUE
  const r0 = Math.max(x.r0, y.r0)
  const c0 = Math.max(x.c0, y.c0)
  const r1 = Math.min(x.r1, y.r1)
  const c1 = Math.min(x.c1, y.c1)
  if (r0 > r1 || c0 > c1) throw ERR.NULL
  return new RangeV(x.sheet, r0, c0, r1, c1)
}

export const LOOKUP: Record<string, FnDef> = {
  [INTERSECT]: A(2, 2, intersection),
  // the value looked up, and the column / row to give: one result each when they are arrays
  VLOOKUP: A(3, 4, lift((i) => i === 0 || i === 2, (a, ev) => vhlookup(a, ev, true))),
  HLOOKUP: A(3, 4, lift((i) => i === 0 || i === 2, (a, ev) => vhlookup(a, ev, false))),
  XLOOKUP: A(3, 6, lift((i) => i === 0, xlookup)),
  MATCH: A(2, 3, lift((i) => i === 0, match)),
  XMATCH: A(2, 4, lift((i) => i === 0, xmatch)),
  // (the value looked up; the row and the column number: whole rows and columns for an array of those)
  LOOKUP: A(2, 3, lift((i) => i === 0, lookup, true)),
  INDEX: A(2, 4, lift((i) => i === 1 || i === 2, index, true)),
  OFFSET: A(3, 5, offset),
  INDIRECT: A(1, 2, indirect),
  ROW: A(0, 1, (a, ev, top) => rowcol(a, ev, top, true)),
  COLUMN: A(0, 1, (a, ev, top) => rowcol(a, ev, top, false)),
  ROWS: A(1, 1, ([v]) => dims(v, true)),
  COLUMNS: A(1, 1, ([v]) => dims(v, false)),
}
