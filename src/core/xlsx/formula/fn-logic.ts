/** Logical and information functions. */
import { A, guard, INF, L, pick, S, spread, visit, type Ev, type FnDef } from './fn'
import type { Ast } from './parser'
import { ERR, ERROR_CODES, ERROR_TYPE_EXTRA, FormulaError, type Value } from './types'
import { ArrayV, bool, compare, int, num, RangeV, toBool, toNum, valueEq, type Val } from './values'

/** N and T take a reference: a range gives them its first cell, not the one of the formula's row, nor one result for each cell (#1707). */
function firstCell(def: FnDef): FnDef {
  if (def.kind !== 'eager') return def
  return { ...def, fn: (a: Val[], ev: Ev, top: boolean) => def.fn(a[0] instanceof RangeV ? [ev.cell(a[0].sheet, a[0].r0, a[0].c0)] : a, ev, top) }
}

/** Evaluate an argument that IFS, SWITCH or an array takes over (left out => 0). */
const arg = (a: Ast, ev: Ev, top: boolean): Val => ev.filled(a, top)

/**
 * Evaluate the argument IF, CHOOSE, IFERROR or IFNA hand on because of `by`. One left out is an empty value; 0 if `by`
 * is an array: that holds no empty values, one of a single element neither.
 */
const handedOn = (by: Val, a: Ast, ev: Ev, top: boolean): Val => (by instanceof ArrayV ? arg(a, ev, top) : ev.evaluate(a, top))

function logicals(args: Val[], ev: Ev): boolean[] {
  const out: boolean[] = []
  for (const a of args)
    visit(
      a,
      ev,
      (v) => {
        if (typeof v === 'boolean') out.push(v)
        else if (typeof v === 'number') out.push(v !== 0)
        else if (v instanceof FormulaError) throw v
      },
      // (a text that is not TRUE or FALSE is left out, "5" too, as one in a range is)
      (v) => {
        const b = toBool(v)
        if (!(b instanceof FormulaError)) out.push(b)
        else if (typeof v !== 'string') throw b
      },
    )
  if (!out.length) throw ERR.VALUE
  return out
}

/**
 * Each element of `picked` names the argument its own element of the result is taken from (else it is the element: an
 * error, say). An argument is computed once, and only when an element names it, unless `vals` has it already. The
 * result has the common shape of `picked` and those arguments, a single row or column repeated. An empty cell taken into
 * it is the number 0, as in Excel: an average counts it (but one of a query stays empty, see `Ev.blanks`).
 */
function chosen(a: Ast[], picked: Value[][], ev: Ev, vals = new Map<number, Value | Value[][]>()): Val {
  for (const row of picked) for (const k of row) if (typeof k === 'number' && !vals.has(k)) vals.set(k, ev.operand(arg(a[k], ev, false), false))
  let h = picked.length
  let w = picked[0].length
  for (const v of vals.values()) {
    if (!Array.isArray(v)) continue
    h = Math.max(h, v.length)
    w = Math.max(w, v[0].length)
  }
  return spread(ev, h, w, (i, j) => {
    const k = pick(picked, i, j)
    const v = typeof k === 'number' ? vals.get(k)! : k
    return (Array.isArray(v) ? pick(v, i, j) : v) ?? (ev.blanks ? null : 0)
  })
}

/**
 * IFS and SWITCH once a test is an array: each element takes the value of the first test that holds for it. `tests`
 * are the arguments at `at`, the value of each the argument after it; `holds` says whether a test does (an error: the
 * element's result), and `none` is what an element takes when no test holds.
 */
function firstOf(a: Ast[], at: number[], tests: (Value | Value[][])[], holds: (test: Value, i: number, j: number) => boolean | FormulaError, none: number | FormulaError, shape: Value[][], ev: Ev): Val {
  const grids = tests.map((t) => (Array.isArray(t) ? t : [[t]]))
  const h = Math.max(shape.length, ...grids.map((g) => g.length))
  const w = Math.max(shape[0].length, ...grids.map((g) => g[0].length))
  const picked = Array.from({ length: h }, (_, i) =>
    Array.from({ length: w }, (_, j): Value => {
      for (let k = 0; k < grids.length; k++) {
        const is = holds(pick(grids[k], i, j), i, j)
        if (is instanceof FormulaError) return is
        if (is) return at[k] + 1
      }
      return none
    }),
  )
  return chosen(a, picked, ev)
}

/** IF; element-wise when the condition is an array (array formulas). */
const IF = L(2, 3, (a, ev, top) => {
  const by = ev.evaluate(a[0], top)
  const cond = ev.operand(by, top || ev.intersects())
  const thenA = a[1]
  const elseA = a[2] as Ast | undefined
  if (!Array.isArray(cond)) {
    const b = toBool(cond)
    if (b instanceof FormulaError) return b
    if (b) return handedOn(by, thenA, ev, top)
    return elseA ? handedOn(by, elseA, ev, top) : false
  }
  // (the condition and both values are spread over one shape, so both are computed, the one no element takes too)
  const picked = cond.map((row) =>
    row.map((c): Value => {
      const b = toBool(c)
      return b instanceof FormulaError ? b : b ? 1 : elseA ? 2 : false
    }),
  )
  const both = (elseA ? [1, 2] : [1]).map((k): [number, Value | Value[][]] => [k, ev.operand(arg(a[k], ev, false), false)])
  return chosen(a, picked, ev, new Map(both))
})

/** IFERROR / IFNA; element-wise over arrays. */
function iferror(naOnly: boolean) {
  return L(2, 2, (a, ev, top) => {
    const raw = ev.evaluate(a[0], top)
    const v = ev.operand(raw, top || ev.intersects())
    const hit = (x: Value) => x instanceof FormulaError && (!naOnly || x.code === '#N/A')
    if (Array.isArray(v)) {
      if (!v.some((row) => row.some(hit))) {
        // (the values of a range, not the range, an error in it or not; one longer than the cells that are read of it stays
        // the range, for its length. Its empty cells are 0, as in `chosen`)
        const read = raw instanceof RangeV ? !ev.naming && raw.h === v.length && raw.w === v[0].length : v.some((row) => row.includes(null))
        return read ? new ArrayV(v.map((row) => row.map((x) => x ?? (ev.blanks ? null : 0)))) : raw
      }
      // the value and the other one are spread over one shape, as by IF (past the value's own cells is #N/A)
      const alt = ev.single(arg(a[1], ev, false), false)
      const h = Math.max(v.length, Array.isArray(alt) ? alt.length : 1)
      const w = Math.max(v[0].length, Array.isArray(alt) ? alt[0].length : 1)
      const picked = Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j): Value => (hit(pick(v, i, j)) ? 1 : 0)))
      return chosen(a, picked, ev, new Map([[0, v], [1, alt]]))
    }
    return hit(v) ? handedOn(raw, a[1], ev, top) : v
  })
}

export const LOGIC: Record<string, FnDef> = {
  IF,
  // names for values inside one formula, and functions made of formulas (the evaluator keeps the names)
  LET: L(3, INF, (a, ev, top) => ev.letIn(a, top)),
  LAMBDA: L(1, INF, (a, ev) => ev.lambda(a)),
  ISOMITTED: L(1, 1, (a, ev) => ev.omitted(a[0])),
  IFS: L(2, INF, (a, ev, top) => {
    if (a.length % 2) return ERR.VALUE
    const test = (i: number) => ev.single(ev.evaluate(a[i], top), top)
    for (let i = 0; i < a.length; i += 2) {
      const c = test(i)
      if (Array.isArray(c)) {
        // (the tests before it held for no element)
        const at = Array.from({ length: (a.length - i) / 2 }, (_, k) => i + 2 * k)
        const tests = at.map((j) => (j === i ? c : guard(() => test(j))))
        return firstOf(a, at, tests, (t) => toBool(t), ERR.NA, c, ev)
      }
      if (c instanceof FormulaError) return c
      if (bool(c)) return arg(a[i + 1], ev, top)
    }
    return ERR.NA
  }),
  IFERROR: iferror(false),
  IFNA: iferror(true),
  AND: A(1, INF, (a, ev) => logicals(a, ev).every(Boolean)),
  OR: A(1, INF, (a, ev) => logicals(a, ev).some(Boolean)),
  XOR: A(1, INF, (a, ev) => logicals(a, ev).filter(Boolean).length % 2 === 1),
  NOT: S(1, 1, ([x]) => !bool(x)),
  TRUE: A(0, 0, () => true),
  FALSE: A(0, 0, () => false),
  SWITCH: L(3, INF, (a, ev, top) => {
    const x = ev.single(ev.evaluate(a[0], top), top)
    if (!Array.isArray(x) && x instanceof FormulaError) return x
    const match = (i: number) => ev.single(arg(a[i], ev, top), top)
    // (an empty value is 0 here: `SWITCH(A1,"",…)` is of a text of no characters, not of an empty cell)
    const same = (y: Value, v: Value) => valueEq(y, v) || (y === null && v !== '' && compare(y, v) === 0)
    let i = 1
    for (; i + 1 < a.length; i += 2) {
      const v = match(i)
      if (Array.isArray(x) || Array.isArray(v)) {
        const at = Array.from({ length: Math.floor((a.length - i) / 2) }, (_, k) => i + 2 * k)
        const tests = at.map((j) => (j === i ? v : guard(() => match(j))))
        const grid = Array.isArray(x) ? x : [[x]]
        const holds = (t: Value, r: number, c: number) => {
          const y = pick(grid, r, c)
          return y instanceof FormulaError ? y : t instanceof FormulaError ? t : same(y, t)
        }
        return firstOf(a, at, tests, holds, a.length % 2 ? ERR.NA : a.length - 1, grid, ev)
      }
      if (v instanceof FormulaError) return v
      if (same(x as Value, v)) return arg(a[i + 1], ev, top)
    }
    return i < a.length ? arg(a[i], ev, top) : ERR.NA
  }),
  CHOOSE: L(2, INF, (a, ev, top) => {
    const by = ev.evaluate(a[0], top)
    const sel = ev.operand(by, top || ev.intersects())
    if (!Array.isArray(sel)) {
      const i = int(sel)
      if (i < 1 || i >= a.length) return ERR.VALUE
      return handedOn(by, a[i], ev, top)
    }
    // an array of indexes: each cell takes from the value it names, that value's own cell there when it is an array.
    // CHOOSE({1,2},names,ids) is names and ids side by side (a table for VLOOKUP to look up to the left).
    const picked = sel.map((row) =>
      row.map((x): Value => {
        const n = toNum(x)
        if (n instanceof FormulaError) return n
        const k = Math.trunc(n)
        return k < 1 || k >= a.length ? ERR.VALUE : k
      }),
    )
    return chosen(a, picked, ev)
  }),

  ISBLANK: S(1, 1, ([x]) => x === null),
  ISNUMBER: S(1, 1, ([x]) => typeof x === 'number'),
  ISTEXT: S(1, 1, ([x]) => typeof x === 'string'),
  ISNONTEXT: S(1, 1, ([x]) => typeof x !== 'string'),
  ISLOGICAL: S(1, 1, ([x]) => typeof x === 'boolean'),
  ISERROR: S(1, 1, ([x]) => x instanceof FormulaError),
  ISERR: S(1, 1, ([x]) => x instanceof FormulaError && x.code !== '#N/A'),
  ISNA: S(1, 1, ([x]) => x instanceof FormulaError && x.code === '#N/A'),
  // (these two allow less than others do for a number just below a whole one)
  ISEVEN: S(1, 1, ([x]) => Math.trunc(Math.abs(num(x)) + 1e-10) % 2 === 0),
  ISODD: S(1, 1, ([x]) => Math.trunc(Math.abs(num(x)) + 1e-10) % 2 === 1),
  NA: A(0, 0, () => ERR.NA),
  'ERROR.TYPE': S(1, 1, ([x]) => (x instanceof FormulaError ? (ERROR_TYPE_EXTRA[x.code] ?? ERROR_CODES.indexOf(x.code) + 1) : ERR.NA)),
  N: firstCell(
    S(1, 1, ([x]) => {
      if (x instanceof FormulaError) return x
      return typeof x === 'number' ? x : typeof x === 'boolean' ? (x ? 1 : 0) : 0
    }),
  ),
  T: firstCell(S(1, 1, ([x]) => (x instanceof FormulaError ? x : typeof x === 'string' ? x : ''))),
}
