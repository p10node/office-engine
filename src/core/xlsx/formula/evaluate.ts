/** Tree-walking evaluator. Top-level operands use implicit intersection; inside functions ranges are array-evaluated. */
import { getDate1904, getDayFirst, hasOrder, setDate1904, setDayFirst, setThisYear, writtenOrder, type DayFirst } from './dates'
import { eachRef, guard, pick, type Calling, type Ev, type FnDef } from './fn'
import { FUNCTIONS } from './functions'
import { cellsOf, type Cells, type Tally } from './kept'
import { FormulaSyntaxError, parseRefText, stripFnPrefix, tokenize, type Token } from './lexer'
import { binop } from './ops'
import { INTERSECT, movedBy, parseFormula, type Ast } from './parser'
import { ofAnotherBook, sameSheet, THIS_BOOK, type RefAddr } from './refs'
import { constantLists, takesArrays } from './spill'
import { parseStructured, resolveStructured } from './structured'
import { isVolatile, namesIn, references } from './transform'
import { ERR, EvalSignal, FormulaError, MAX_COL, MAX_ROW, UnsupportedFormula, wholeColumns, type CellProvider, type EvalContext, type Value } from './types'
import { ArrayV, LambdaV, RangeV, RefsV, toNum, UnionV, type Val } from './values'

/** functions that give another value each time they are asked */
const RANDOM = new Set(['RAND', 'RANDBETWEEN', 'RANDARRAY'])

/** the parts of a formula that take work: not a value, nor a reference by itself */
const WORK = new Set<Ast['type']>(['call', 'name', 'binary', 'unary', 'percent'])

/** the record a criterion of a database function is worked out for (see `Evaluator.perRecord`) */
interface ListRecord {
  /** the rows of the list below its header */
  rows: RangeV
  /** the column of the list under a header, as its label is written in a formula */
  labels: (name: string) => number | undefined
  i: number
  /** the parts of the criterion that are the same for every record (`AVERAGE($B$2:$B$9)`), with what they gave once worked out */
  still: Map<Ast, Val | undefined>
  /** those of them whose value is that of an argument left out (see `Evaluator.filled`) */
  left: Set<Ast>
}

/** a name of LET or a parameter of LAMBDA, and what it stands for (undefined: an argument left out) */
interface Scope {
  name: string
  value: Val | undefined
  parent: Scope | undefined
}

/** a name of LET / LAMBDA as it is looked up: without regard to case, nor to the prefix a file gives it */
const local = (name: string) => name.toLowerCase().replace(/^_xlpm\./, '')

/**
 * Calls of function values and readings of defined names one formula may make in all: past it the result is #NUM!.
 * (The depth alone does not bound the work: a function that calls itself twice at each level is 2^depth calls.)
 */
const MAX_STEPS = 10_000_000

/**
 * Function values calling one another, nested: past this many the result is #NUM! (a LAMBDA that calls itself without
 * end). Excel computes 400, and not 1000.
 */
const MAX_CALLS = 1000
/**
 * From this depth on a call is three steps, as one off the stack takes about three times as long. (Not by whether it is
 * off the stack: that depends on the cells that wait for this one, and what a formula gives must not.)
 */
const FAR = 32
/**
 * So deep, a formula has this many steps left: half a million calls for one that is meant to go so deep, and a function
 * that calls itself twice at each level is soon done.
 */
const DEEP = 192
const DEEP_STEPS = 1_500_000
/** The calls that wait, so deep, keep this many values of arrays at most: each has those it is not done with. */
const MAX_KEPT = 20_000_000
/** Names defined by names: the same. */
const MAX_NAMES = 192
/**
 * GROUPBY and PIVOTBY, each in the function of another (in a LAMBDA that calls itself): the same. They call it by
 * themselves, on the stack.
 */
const MAX_INNER = 16
/** lists of turns (see `Evaluator.inTurn`), each in one of another: one for each of those, and the first */
const MAX_TURNS = MAX_INNER + 1
/** an argument left out that a name hands on, among what is kept of a turn */
const LEFT = new FormulaError('#NULL!')

/**
 * Parts of formulas being evaluated inside one another, in all the formulas open: each takes up to 1.4 KB of the stack
 * of the machine (0.6 KB once the code is warm). How large that is no program can ask: in a worker of Chromium 500 KB.
 */
let deep = 0
/** with so many, a LAMBDA is called off that stack (see `Evaluator.inTurn`) */
const ROOM = 100
/** and with so many, no other formula is begun (see `Calc.settle`): one that such a LAMBDA reads still is */
export const crowded = () => deep >= ROOM + 50

/** What the calls, functions and names in the body of a turn gave so far, by where they are in it: each is set once */
class Kept extends Map<object, Val> {
  /** how many values the arrays among them have */
  cells = 0
  override set(at: object, v: Val): this {
    if (v instanceof ArrayV) this.cells += v.h * v.w
    return super.set(at, v)
  }
  override delete(at: object): boolean {
    const v = this.get(at)
    if (v instanceof ArrayV) this.cells -= v.h * v.w
    return super.delete(at)
  }
}

/** A call that has its turn: see `Evaluator.inTurn`. Thrown, it is what the turn of another comes to. */
class Turn {
  constructor(
    /** goes on, with what the call it came to gave */
    readonly go: (got: Val) => Val,
    /** where the turn it was thrown in keeps what it gives: the arguments of the call */
    readonly at?: Ast[],
    /** of a call of a function value */
    readonly kept?: Kept,
  ) {}
}

type Operand = Value | Value[][]
type Operation = Extract<Ast, { type: 'binary' }>

function map1(v: Operand, f: (x: Value) => Value): Val {
  return Array.isArray(v) ? new ArrayV(v.map((row) => row.map(f))) : f(v)
}

function map2(a: Operand, b: Operand, f: (x: Value, y: Value) => Value): Val {
  if (!Array.isArray(a) && !Array.isArray(b)) return f(a, b)
  const da = Array.isArray(a) ? a : [[a]]
  const db = Array.isArray(b) ? b : [[b]]
  const h = Math.max(da.length, db.length)
  const w = Math.max(da[0].length, db[0].length)
  const out: Value[][] = []
  for (let i = 0; i < h; i++) {
    const row: Value[] = []
    for (let j = 0; j < w; j++) row.push(f(pick(da, i, j), pick(db, i, j)))
    out.push(row)
  }
  return new ArrayV(out)
}

export { binop }

/**
 * Functions that take text, or tell what a value is: an argument left out that IF and the like hand on (`IF(TRUE,,1)`)
 * is an empty value to them, as to `&` and `=`. To all others it is the number 0.
 */
const TAKE_EMPTY = new Set(
  ('ARRAYTOTEXT ASC CLEAN CODE CONCAT CONCATENATE DBCS ENCODEURL EXACT FIND FINDB JIS JOIN LEFT LEFTB LEN LENB LOWER MID MIDB PROPER REGEXEXTRACT ' +
    'REGEXMATCH REGEXREPLACE REGEXTEST REPLACE REPLACEB REPT RIGHT RIGHTB SEARCH SEARCHB SUBSTITUTE T TEXT TEXTJOIN TRIM UNICODE UPPER VALUETOTEXT ' +
    'ISBLANK ISNONTEXT ISNUMBER ISTEXT').split(' '),
)
/** the functions whose value is that of the argument they evaluate last, left out if that is (see `Evaluator.filled`) */
const GIVES_LEFT = new Set(['IF', 'CHOOSE', 'IFERROR', 'IFNA', 'LET', 'ARRAYFORMULA'])
/** what an argument left out is to them, where no empty value: a number that counts, no factor (as an empty cell of a range) */
const LEFT_OUT = new Map<string, Val>([['COUNT', 0], ['PRODUCT', new ArrayV([[null]])]])

export class Evaluator implements Ev {
  readonly provider: CellProvider
  readonly sheet: string | undefined
  readonly r: number
  readonly c: number
  blanks = false
  /** the cells a formula names are asked for (see `evaluateRange`), not what it gives: IFERROR keeps a range */
  naming = false
  private readonly strict: boolean
  private legacy: boolean
  /** arguments that take arrays being evaluated (SUMPRODUCT): the older formula language works on arrays there */
  private arrays = 0
  /** the formula being evaluated */
  private root: Ast | undefined
  /** the larger extent of the sheets the whole columns / rows of the formula are on (see `clip`) */
  private extent: { rows: number; cols: number } | undefined
  /** the names in reach of what is being evaluated (LET, LAMBDA) */
  private scope: Scope | undefined
  /** the INDIRECTs that take a constant list whole in the older language: looked for when one is given an array */
  private lists: ReadonlySet<Ast[]> | undefined
  private calls = 0
  private names = 0
  private inner = 0
  private turns = 0
  private steps = 0
  /** of the turn being had (see `inTurn`) */
  private kept: Kept | undefined
  /** how many values of arrays the turns below it keep */
  private held = 0

  private record: ListRecord | undefined

  private readonly ctx: EvalContext

  /** the order that the dates in the text being evaluated say, the formula or the definition of a name in it; undefined when it has none */
  private own: () => boolean | undefined

  constructor(ctx: EvalContext, root: Ast, own: () => boolean | undefined) {
    this.root = root
    this.ctx = ctx
    this.provider = ctx.provider
    this.sheet = ctx.sheet
    this.r = ctx.r
    this.c = ctx.c
    this.strict = !!ctx.strict
    this.legacy = !!ctx.legacy
    this.own = own
  }

  intersects(): boolean {
    return this.legacy && !this.arrays
  }

  single(v: Val, top: boolean): Operand {
    // (the older language: one value of a range or of an array alike)
    if (this.intersects()) return this.scalar(v)
    return v instanceof RangeV && top ? this.intersect(v) : this.operand(v, false)
  }

  /**
   * What the engine does not have or know. `catchable`: known to have no answer anywhere, so it is its error, noted in
   * `EvalContext.missed`; else the answer may be had elsewhere, which stops a `strict` evaluation.
   */
  private unknown(catchable: boolean, error: FormulaError = ERR.NAME): Val {
    if (!catchable && this.strict) throw new UnsupportedFormula()
    ;(this.ctx.missed ??= new Set()).add(error.code)
    return error
  }

  /** an operand of an operator, a condition: one value of a range in the older language (`intersects`) */
  value(v: Val, top: boolean): Operand {
    return this.operand(v, top || this.intersects())
  }

  /** of an empty value `evaluate` gave last: whether it is that of an argument left out, not of a cell */
  private left = false

  /** the value of `ast`; an argument left out that IF and the like hand on is the number 0 to what asks here */
  filled(ast: Ast, top: boolean): Val {
    const v = this.evaluate(ast, top)
    return v === null && this.left ? 0 : v
  }

  evaluate(ast: Ast, top: boolean): Val {
    this.left = ast.type === 'missing'
    const { still, left } = this.record ?? {}
    if (!still?.has(ast)) {
      // (one that an error ends is taken off where the error is caught)
      deep++
      const v = this.evaluated(ast, top)
      deep--
      return v
    }
    let v = still.get(ast)
    if (v !== undefined) this.left = left!.has(ast)
    else {
      still.set(ast, (v = guard(() => this.evaluated(ast, top))))
      if (this.left) left!.add(ast)
    }
    return v
  }

  private evaluated(ast: Ast, top: boolean): Val {
    switch (ast.type) {
      case 'num':
      case 'str':
      case 'bool':
        return ast.value
      case 'err':
        return new FormulaError(ast.code)
      case 'missing':
        return null
      case 'value':
        return ast.value
      case 'name':
        return this.named(ast, top)
      case 'invoke':
        return this.calling(this.evaluate(ast.fn, false), ast.args)
      case 'array':
        return new ArrayV(ast.rows)
      case 'ref':
        return this.ref(ast.ref)
      case 'range':
        return this.rangeOp(ast.left, ast.right)
      case 'union': {
        const areas: RangeV[] = []
        for (const it of ast.items) {
          const v = this.evaluate(it, false)
          if (v instanceof RangeV) areas.push(v)
          else if (v instanceof UnionV) areas.push(...v.areas)
          else return v instanceof FormulaError ? v : ERR.VALUE
        }
        return new UnionV(areas)
      }
      case 'unary': {
        const v = this.value(this.evaluate(ast.arg, top), top)
        if (ast.op === '+') return Array.isArray(v) ? new ArrayV(v) : v
        return map1(v, (x) => {
          const n = toNum(x)
          return n instanceof FormulaError ? n : n === 0 ? 0 : -n
        })
      }
      case 'percent':
        return map1(this.value(this.evaluate(ast.arg, top), top), (x) => {
          const n = toNum(x)
          return n instanceof FormulaError ? n : n / 100
        })
      case 'binary': {
        if (ast.left.type === 'binary') return this.chain(ast, top)
        const l = this.value(this.evaluate(ast.left, top), top)
        const r = this.value(this.evaluate(ast.right, top), top)
        const op = ast.op
        return map2(l, r, (a, b) => binop(op, a, b, ast.last))
      }
      case 'call':
        return this.call(ast.name, ast.args, top)
    }
  }

  /** `a+b+c…`, a tree that leans to the left: from its first part on, so that a long one does not nest */
  private chain(ast: Operation, top: boolean): Val {
    const rest = [ast]
    let first = ast.left
    for (; first.type === 'binary' && !this.record?.still.has(first); first = first.left) rest.push(first)
    let v = this.evaluate(first, top)
    for (let at = rest.pop(); at; at = rest.pop()) {
      const { op, last } = at
      const l = this.value(v, top)
      const r = this.value(this.evaluate(at.right, top), top)
      v = map2(l, r, (a, b) => binop(op, a, b, last))
    }
    return v
  }

  /** the values of the arguments of a function value (one left out is undefined) */
  private args(args: Ast[]): (Val | undefined)[] {
    return args.map((a) => (a.type === 'missing' ? undefined : this.filled(a, false)))
  }

  private bound(name: string): Scope | undefined {
    const lc = local(name)
    for (let s = this.scope; s; s = s.parent) if (s.name === lc) return s
    return undefined
  }

  /** evaluates outside the names of LET / LAMBDA in reach: a defined name does not see those of the formula using it */
  private apart<T>(f: () => T): T {
    if (this.names >= MAX_NAMES) this.runaway()
    if (this.names >= MAX_NAMES || ++this.steps > MAX_STEPS) throw ERR.NUM
    const { scope, kept } = this
    const at = deep
    this.names++
    this.scope = undefined
    this.kept = undefined
    // (Excel works on arrays in a definition, whatever the formula naming it is: see `intersects`)
    const legacy = this.legacy
    this.legacy = false
    try {
      return f()
    } finally {
      this.legacy = legacy
      this.names--
      this.scope = scope
      this.kept = kept
      deep = at
    }
  }

  /** evaluates what stands in a text of the order `own`, its dates read in `order` */
  private reading<T>(own: () => boolean | undefined, order: DayFirst, f: () => T): T {
    const outer = this.own
    const before = setDayFirst(order)
    try {
      this.own = own
      return f()
    } finally {
      this.own = outer
      setDayFirst(before)
    }
  }

  /** what a name is defined as: a formula of its own, of one value whatever the dates in the formula that uses it */
  private defined(def: Ast, top: boolean): Val {
    const own = orderOf(def, this.ctx)
    return this.reading(own, () => !!own(), () => this.evaluate(def, top))
  }

  /** a name: of LET / LAMBDA, a structured reference, a defined name, a table, or a function named as a value */
  private named(ast: Extract<Ast, { type: 'name' }>, top: boolean): Val {
    const { name, sheet } = ast
    if (sheet === undefined) {
      const s = this.bound(name)
      if (s) return s.value === undefined ? null : s.value
      if (name.includes('[')) return this.structured(name)
    }
    // (a name of another workbook: the file keeps no definition to compute it by here)
    if (ofAnotherBook(sheet)) return this.unknown(false)
    // the label of a column of the list is the record's cell in it, before a defined name of that name
    const col = this.record?.labels(name)
    if (col !== undefined) {
      const { rows, i } = this.record!
      return new RangeV(rows.sheet, rows.r0 + i, rows.c0 + col, rows.r0 + i, rows.c0 + col)
    }
    const def = this.definition(name, sheet)
    if (def) return this.once(ast, () => guard(() => this.apart(() => this.defined(def, top))))
    if (sheet === undefined || sheet === THIS_BOOK) {
      const tb = this.provider.table?.(name, this.sheet, this.r, this.c)
      if (tb) return new RangeV(tb.sheet, tb.r0 + tb.headers, tb.c0, Math.max(tb.r0 + tb.headers, tb.r1 - tb.totals), tb.c1)
    }
    if (sheet === undefined) {
      const fn = stripFnPrefix(name)
      if (Object.hasOwn(FUNCTIONS, fn)) return this.builtin(fn)
    }
    // a name the workbook does not have is known to mean nothing; `_xl…` is a function written as a value
    return this.unknown(/^__?xludf\./i.test(name) || (!/^_xl/i.test(name) && !this.provider.elsewhere?.(name, sheet ?? this.sheet)))
  }

  /** what a name is defined as, its relative parts moved with the formula's cell; those in the list of a record, with the record (`ofRecord`) */
  private definition(name: string, sheet: string | undefined): Ast | undefined {
    if (this.record) {
      const def = this.provider.name?.(name, sheet ?? this.sheet, sheet !== undefined)
      if (def && movedBy(def, 1, 0) !== def && references(def).some((a) => this.inList(a.sheet))) return def
    }
    return this.provider.name?.(name, sheet ?? this.sheet, sheet !== undefined, this.r, this.c)
  }

  private structured(text: string): Val {
    const ref = parseStructured(text)
    if (!ref || !this.provider.table) return this.unknown(false)
    const tb = this.provider.table(ref.table, this.sheet, this.r, this.c)
    if (!tb) return ref.table === undefined ? ERR.REF : this.unknown(false)
    // (`@` is the row of the formula's cell, also where the table is on another sheet, as in Excel)
    const rg = resolveStructured(ref, tb, this.r)
    if (rg === 'row') return ERR.VALUE
    if (!rg) return ERR.REF
    return new RangeV(tb.sheet, rg.r0, rg.c0, rg.r1, rg.c1)
  }

  /**
   * INDIRECT: the reference a text is, resolved as one of a formula is. The text is cells (`A1`, `A1:B2`, a 3-D
   * reference), a name or a table reference, and nothing besides: no parentheses, operators or calls.
   */
  reference(text: string, a1: boolean): Val {
    // (what a text names stays where it is, in the criterion of a database function too)
    const record = this.record
    this.record = undefined
    try {
      return this.referenceOf(text, a1)
    } finally {
      this.record = record
    }
  }

  private referenceOf(text: string, a1: boolean): Val {
    const cells = a1 ? parseRefText(text) : null
    if (cells) {
      if (cells.r0 < 0 || cells.c0 < 0 || cells.r1 > MAX_ROW || cells.c1 > MAX_COL) throw ERR.REF
      return this.read({ type: 'ref', ref: cells })
    }
    let toks: Token[]
    try {
      toks = tokenize(text.trim()).filter((t) => t.t !== 'ws')
    } catch {
      throw ERR.REF
    }
    const t = toks.length === 1 ? toks[0] : undefined
    const name: Ast | undefined = t?.t === 'name' ? { type: 'name', name: t.v, ...(t.sheet === undefined ? {} : { sheet: t.sheet }) } : undefined
    if (!name || !this.refers(name, a1, 0)) throw ERR.REF
    return this.read(name)
  }

  private read(ast: Ast): Val {
    const v = this.apart(() => this.evaluate(ast, false))
    if (!(v instanceof RangeV || v instanceof UnionV)) throw ERR.REF
    return v
  }

  /**
   * Whether a formula is a reference as written: cells, a table or its columns, a name defined as one of these (a
   * name that computes, `OFFSET(…)`, is not: as in Excel). Cells written A1 are none for R1C1 text (`a1` false).
   */
  private refers(a: Ast, a1: boolean, depth: number): boolean {
    switch (a.type) {
      case 'ref':
        return a1
      case 'range':
        return this.refers(a.left, a1, depth) && this.refers(a.right, a1, depth)
      // (several areas: what a name may stand for)
      case 'union':
        return depth > 0 && a.items.every((x) => this.refers(x, a1, depth))
      case 'call':
        return a.name === INTERSECT && a.args.every((x) => this.refers(x, a1, depth))
      case 'name': {
        if (a.sheet !== undefined && a.sheet !== THIS_BOOK && !this.hasSheet(a.sheet)) return false
        if (a.sheet === undefined && a.name.includes('[')) {
          const ref = parseStructured(a.name)
          return !!ref && !!this.provider.table?.(ref.table, this.sheet, this.r, this.c)
        }
        const def = this.provider.name?.(a.name, a.sheet ?? this.sheet, a.sheet !== undefined, this.r, this.c)
        // (A1 text in a definition is what it is, however the text naming it is read)
        if (def) return depth < 8 && this.refers(def, true, depth + 1)
        return a.sheet === undefined && !!this.provider.table?.(a.name, this.sheet, this.r, this.c)
      }
      default:
        return false
    }
  }

  /** a function of the engine as a value (`BYROW(rows, SUM)`) */
  private builtin(name: string): LambdaV {
    return new LambdaV((args) => {
      const def = FUNCTIONS[name]
      if (args.length < def.min || args.length > def.max) return ERR.VALUE
      if (def.kind === 'lazy') return def.fn(args.map((v): Ast => (v === undefined ? { type: 'missing' } : { type: 'value', value: v })), this, false)
      return def.fn(args.map((v, i) => {
        if (v !== undefined) return v
        return def.omittedAsTrue?.includes(i) ? true : def.omittedAsNA?.includes(i) ? ERR.NA : null
      }), this, false)
    }, FUNCTIONS[name].min, FUNCTIONS[name].max, name)
  }

  /**
   * The calls went as deep as they may: a function that calls itself without end. What is left of the evaluation
   * gets few calls more (every level of it may be calling itself again and again: 2^depth calls).
   */
  private runaway(left = 10_000) {
    this.steps = Math.max(this.steps, MAX_STEPS - left)
  }

  /** whether one call more is too many */
  private full(): boolean {
    const deepest = this.calls >= MAX_CALLS || (this.calls >= DEEP && this.held > MAX_KEPT)
    if (this.calls >= DEEP) this.runaway(deepest ? undefined : DEEP_STEPS)
    return deepest || (this.steps += this.calls >= FAR ? 3 : 1) > MAX_STEPS
  }

  invoke(f: Val, args: (Val | undefined)[]): Val {
    if (!(f instanceof LambdaV)) return f instanceof FormulaError ? f : ERR.VALUE
    if (this.full()) return ERR.NUM
    if (deep >= ROOM && f.name === undefined) return this.inTurn(f, args)
    const at = deep
    this.calls++
    try {
      return f.fn(args)
    } catch (e) {
      return ended(e)
    } finally {
      this.calls--
      deep = at
    }
  }

  /** the same, for a function that waits for it on the stack */
  within(f: LambdaV, args: (Val | undefined)[]): Val {
    if (f.name !== undefined) return this.invoke(f, args)
    if (this.inner >= MAX_INNER) {
      this.runaway()
      return ERR.NUM
    }
    this.inner++
    try {
      return this.invoke(f, args)
    } finally {
      this.inner--
    }
  }

  /** a call written in the formula: in a turn, it is waited for */
  private calling(f: Val, args: Ast[]): Val {
    const { kept } = this
    if (!kept || !(f instanceof LambdaV)) return this.invoke(f, this.args(args))
    if (f.name !== undefined) return this.once(args, () => this.byName(f, args))
    const had = kept.get(args)
    if (had !== undefined) return had
    const vals = this.args(args)
    throw this.turn(() => f.fn(vals), args, new Kept())
  }

  /** the same of a function of the engine, given as a value (`LET(f,MAP,f(…))`) */
  private byName(f: LambdaV, args: Ast[]): Val {
    const vals = this.args(args)
    const def = FUNCTIONS[f.name!]
    if (def.kind === 'eager' && def.calling && args.length >= def.min && args.length <= def.max) throw this.turnOf(def.calling, vals.map((v) => v ?? null), args, new Kept())
    const v = this.invoke(f, vals)
    for (const x of args) this.drop(x, this.kept!)
    return v
  }

  /** the turn of what is written here: dates in it are read as they are here */
  private turn(go: (got: Val) => Val, at?: Ast[], kept?: Kept): Turn {
    const { own } = this
    const order = getDayFirst()
    return new Turn((got) => this.reading(own, order, () => go(got)), at, kept)
  }

  /** the turn of a function that calls a function value for each of many (`kept`: it is called as one is) */
  private turnOf(calling: Calling, vals: Val[], at: Ast[], kept?: Kept): Turn {
    let calls: ReturnType<Calling> | undefined
    return this.turn((got) => {
      calls ??= calling(vals, this)
      const next = calls.next(got)
      if (next.done) return next.value
      const { f, args } = next.value
      throw this.turn(() => (f as LambdaV).fn(args), undefined, new Kept())
    }, at, kept)
  }

  /** what was kept of the arguments of a call that is done: its own result is kept now */
  private drop(a: Ast, kept: Kept): void {
    if (a.type === 'name') return void kept.delete(a)
    for (const v of Object.values(a)) {
      if (!v || typeof v !== 'object') continue
      if (Array.isArray(v)) {
        if (!kept.delete(v)) for (const x of v) if (x && typeof x === 'object' && 'type' in x) this.drop(x as Ast, kept)
      } else if ('type' in v) this.drop(v as Ast, kept)
    }
  }

  /** what `f` gives; in a turn that began again, what it gave before */
  private once(at: object, f: () => Val): Val {
    const { kept } = this
    if (!kept) return f()
    let v = kept.get(at)
    if (v === undefined) kept.set(at, (v = f()) === null && this.left ? LEFT : v)
    else if ((this.left = v === LEFT)) v = null
    return v as Val
  }

  /**
   * A call of a LAMBDA there is no room for on the stack of the machine. The calls it comes to have their turns in a
   * list, one at a time: a body that waits for one is left, and begun again when it is there, with all that was worked
   * out in it before. So one that calls itself takes as much of the stack at the last level as at the first (the way
   * `Calc.settle` computes a chain of formulas).
   */
  private inTurn(f: LambdaV, args: (Val | undefined)[]): Val {
    if (this.turns >= MAX_TURNS) {
      this.runaway()
      return ERR.NUM
    }
    const { kept, calls, held, legacy } = this
    const at = deep
    this.legacy = false
    const open = [this.turn(() => f.fn(args), undefined, new Kept())]
    this.turns++
    this.calls++
    try {
      for (let got: Val = null; ; ) {
        const turn = open[open.length - 1]
        this.kept = turn.kept
        try {
          got = turn.go(got)
        } catch (e) {
          deep = at
          if (e instanceof Turn) {
            // (a call of a function value: one too many is an error)
            if (!e.kept || !this.full()) {
              open.push(e)
              this.held += turn.kept?.cells ?? 0
              if (e.kept) this.calls++
            } else if (e.at) turn.kept!.set(e.at, ERR.NUM)
            else got = ERR.NUM
            continue
          }
          got = ended(e)
        }
        open.pop()
        if (turn.kept) this.calls--
        if (!open.length) return got
        const waited = open[open.length - 1].kept
        this.held -= waited?.cells ?? 0
        if (turn.at && waited) {
          for (const x of turn.at) this.drop(x, waited)
          waited.set(turn.at, got)
        }
      }
    } finally {
      this.turns--
      this.legacy = legacy
      this.calls = calls
      this.held = held
      this.kept = kept
      deep = at
    }
  }

  letIn(a: Ast[], top: boolean): Val {
    if (a.length % 2 === 0) return ERR.VALUE
    const saved = this.scope
    try {
      for (let i = 0; i + 1 < a.length; i += 2) {
        const n = a[i]
        if (n.type !== 'name' || n.sheet !== undefined || n.name.includes('[')) return ERR.VALUE
        // (each value sees the names before it)
        const value = a[i + 1].type === 'missing' ? null : this.filled(a[i + 1], false)
        this.scope = { name: local(n.name), value, parent: this.scope }
      }
      return this.evaluate(a[a.length - 1], top)
    } finally {
      this.scope = saved
    }
  }

  lambda(a: Ast[]): Val {
    const params: { name: string; optional: boolean }[] = []
    for (let i = 0; i < a.length - 1; i++) {
      const n = a[i]
      if (n.type !== 'name' || n.sheet !== undefined) return ERR.VALUE
      // [name]: a parameter the call may leave out
      const m = /^\[([^\[\]]+)\]$/.exec(n.name)
      if (!m && n.name.includes('[')) return ERR.VALUE
      params.push({ name: local((m ? m[1] : n.name).trim()), optional: !!m })
    }
    const body = a[a.length - 1]
    const closure = this.scope
    const own = this.own
    const need = params.filter((p) => !p.optional).length
    return new LambdaV((args) => {
      if (args.length > params.length || args.length < need) return ERR.VALUE
      let scope = closure
      for (let i = 0; i < params.length; i++) scope = { name: params[i].name, value: args[i], parent: scope }
      const saved = this.scope
      const legacy = this.legacy
      this.scope = scope
      // (LAMBDA is of the newer language alone: its body works on arrays)
      this.legacy = false
      try {
        // (written in a text without dates, it reads those it is given as the formula that calls it does)
        return this.reading(own, own() ?? getDayFirst(), () => this.filled(body, false))
      } finally {
        this.scope = saved
        this.legacy = legacy
      }
    }, need, params.length)
  }

  omitted(arg: Ast): Val {
    if (arg.type !== 'name' || arg.sheet !== undefined) return ERR.VALUE
    const s = this.bound(arg.name)
    return s ? s.value === undefined : false
  }

  /** the sheets of a 3-D reference `First:Last`, in the order of the workbook */
  private span(sheets: string): string[] | undefined {
    const at = sheets.indexOf(':')
    const names = this.provider.sheetNames?.()
    if (at < 0 || !names) return undefined
    const find = (n: string) => names.findIndex((x) => x.toLowerCase() === n.toLowerCase())
    const a = find(sheets.slice(0, at))
    const b = find(sheets.slice(at + 1))
    if (a < 0 || b < 0) return undefined
    return names.slice(Math.min(a, b), Math.max(a, b) + 1)
  }

  /** whether a reference in the criterion of a database function is to the sheet of the list: one that names no sheet is */
  private inList(sheet: string | undefined): boolean {
    return sheet === undefined || sameSheet(sheet, this.record!.rows.sheet)
  }

  private stays(a: RefAddr): boolean {
    return (a.ar0 && a.ar1) || a.kind === 'cols' || !this.inList(a.sheet)
  }

  /**
   * Whether a part of the criterion is the same for every record. The largest parts that are, and that take work, go
   * to `still`: in `B2>AVERAGE($B$2:$B$20001)` the average is worked out once, not for each of 20,000 records.
   * `named`: inside LET or LAMBDA, where a name may be one of theirs.
   */
  private isStill(ast: Ast, named = false): boolean {
    const inner = (parts: Ast[], own = true, bound = named): boolean => {
      const same = parts.map((p) => this.isStill(p, bound))
      if (own && same.every(Boolean)) return true
      parts.forEach((p, i) => same[i] && WORK.has(p.type) && this.record!.still.set(p, undefined))
      return false
    }
    switch (ast.type) {
      case 'ref':
        return this.stays(ast.ref)
      case 'name': {
        if (named || this.record!.labels(ast.name) !== undefined) return false
        if (ast.sheet === undefined && ast.name.includes('[')) return true
        const def = this.definition(ast.name, ast.sheet)
        return !!def && !namesIn(def).some((n) => !n.call || !Object.hasOwn(FUNCTIONS, n.name) || RANDOM.has(n.name)) && references(def).every((a) => !this.inList(a.sheet) || movedBy(def, 1, 0) === def)
      }
      case 'unary':
      case 'percent':
        return inner([ast.arg])
      case 'binary':
      case 'range':
        return inner([ast.left, ast.right])
      case 'union':
        return inner(ast.items)
      case 'call':
        return inner(ast.args, Object.hasOwn(FUNCTIONS, ast.name) && !RANDOM.has(ast.name), named || ast.name === 'LET' || ast.name === 'LAMBDA')
      case 'invoke':
        return inner([ast.fn, ...ast.args], false, true)
      default:
        return true
    }
  }

  /**
   * A reference with a relative row in the criterion of a database function, as Excel reads it: written for the first
   * record, it moves down with the records, and is of the cells of the list alone (its header is none of them), #REF!
   * where it leaves them. Undefined for one that stays where it is: to another sheet, or with its rows fixed.
   */
  private ofRecord(a: RefAddr): Val | undefined {
    if (this.stays(a)) return undefined
    const { rows, i } = this.record!
    const r0 = a.r0 + (a.ar0 ? 0 : i)
    const r1 = a.r1 + (a.ar1 ? 0 : i)
    const rg = new RangeV(rows.sheet, Math.max(rows.r0, Math.min(r0, r1)), Math.max(rows.c0, a.c0), Math.min(rows.r1, Math.max(r0, r1)), Math.min(rows.c1, a.c1))
    return rg.h > 0 && rg.w > 0 ? rg : ERR.REF
  }

  private ref(a: RefAddr): Val {
    const own = this.record && this.ofRecord(a)
    if (own !== undefined) return own
    // another workbook (`[1]Sheet1`): as far as its values are known
    if (a.sheet?.startsWith('[')) return this.provider.external?.(a.sheet, a.r0, a.c0, a.r1, a.c1) ? new RangeV(a.sheet, a.r0, a.c0, a.r1, a.c1) : this.unknown(true, ERR.REF)
    if (a.sheet !== undefined && !this.hasSheet(a.sheet)) {
      const span = this.span(a.sheet)
      if (!span) return ERR.REF
      return new UnionV(span.map((s) => new RangeV(s, a.r0, a.c0, a.r1, a.c1)), true)
    }
    // past Excel's last row only a sheet read from a large text file has such rows: no row there, no cell (a name, as in Excel)
    if (a.r1 > MAX_ROW && a.r1 >= (this.provider.bounds?.(a.sheet ?? this.sheet).rows ?? 0)) return ERR.NAME
    return new RangeV(a.sheet ?? this.sheet, a.r0, a.c0, a.r1, a.c1)
  }

  private rangeOp(left: Ast, right: Ast): Val {
    const l = this.evaluate(left, false)
    if (l instanceof FormulaError) return l
    const r = this.evaluate(right, false)
    if (r instanceof FormulaError) return r
    if (!(l instanceof RangeV) || !(r instanceof RangeV) || !sameSheet(l.sheet, r.sheet)) return ERR.VALUE
    return new RangeV(l.sheet, Math.min(l.r0, r.r0), Math.min(l.c0, r.c0), Math.max(l.r1, r.r1), Math.max(l.c1, r.c1))
  }

  private call(name: string, args: Ast[], top: boolean): Val {
    // a name of LET / LAMBDA called as a function comes before a function of that name
    if (this.scope) {
      const s = this.bound(name)
      if (s) return this.calling(s.value === undefined ? null : s.value, args)
    }
    if (!Object.hasOwn(FUNCTIONS, name)) {
      // a defined name that is a LAMBDA
      const def = this.provider.name?.(name, this.sheet, false, this.r, this.c)
      if (def) {
        // (a call that is done does not ask for the name again)
        const had = this.kept?.get(args)
        if (had !== undefined) return had
        const f = guard(() => this.apart(() => this.defined(def, false)))
        if (f instanceof LambdaV) return this.calling(f, args)
      }
      // only what a file writes as a function of no program (`_xludf.`, Google's `__xludf.`) is known to have no answer
      return this.unknown(name.startsWith('__XLUDF.') || !!this.ctx.written?.toUpperCase().includes(`_XLUDF.${name}(`))
    }
    const def = FUNCTIONS[name]
    if (args.length < def.min || args.length > def.max) return ERR.VALUE
    if (def.kind === 'lazy') {
      // (IF and the like do not hand down the work on arrays of what they are in: see `spills`)
      const arrays = this.arrays
      const at = deep
      this.arrays = 0
      try {
        return guard(() => def.fn(args, this, top))
      } finally {
        deep = at
        this.arrays = arrays
        if (!GIVES_LEFT.has(name)) this.left = false
      }
    }
    const had = this.kept?.get(args)
    if (had !== undefined) {
      this.left = false
      return had
    }
    let refs = false
    const vals = args.map((a, i) => {
      if (a.type === 'missing' && def.omittedAsTrue?.includes(i)) return true
      if (a.type === 'missing' && def.omittedAsNA?.includes(i)) return ERR.NA
      const arrays = takesArrays(name, i, args) ? 1 : 0
      this.arrays += arrays
      try {
        const v = this.evaluate(a, def.scalarArgs && top)
        if (v === null && this.left) return a.type === 'missing' ? (LEFT_OUT.get(name) ?? null) : TAKE_EMPTY.has(name) ? null : 0
        if (v instanceof RefsV) refs = true
        return v
      } finally {
        this.arrays -= arrays
      }
    })
    const list = name === 'INDIRECT' && vals[0] instanceof ArrayV && this.intersects() && this.constantList(args) ? 1 : 0
    this.arrays += list
    if (this.kept && def.calling && !refs) {
      // (it reads all of its ranges whatever it gives)
      if (this.provider.ask) this.askRest(name, def, vals, top)
      throw this.turnOf(def.calling, vals, args)
    }
    let out: Val
    try {
      out = guard(() => (refs ? eachRef(def.fn, vals, this, top) : def.fn(vals, this, top)))
    } finally {
      this.arrays -= list
    }
    this.left = false
    if (this.provider.ask && !def.scalarArgs && !LOOKS.has(name) && failed(out)) this.askRest(name, def, vals, top)
    if (this.kept) {
      for (const x of args) this.drop(x, this.kept)
      this.kept.set(args, out)
    }
    return out
  }

  /** whether these arguments of an INDIRECT are a constant list that gives a reference for each (see `constantLists`) */
  private constantList(args: Ast[]): boolean {
    this.lists ??= this.root ? constantLists(this.root, (name, sheet) => this.provider.name?.(name, sheet ?? this.sheet, sheet !== undefined, this.r, this.c)) : new Set()
    return this.lists.has(args)
  }

  perRecord(cell: RangeV, records: RangeV, labels: (name: string) => number | undefined): ((i: number) => Value) | undefined {
    const f = this.provider.parsed?.(cell.sheet, cell.r0, cell.c0)
    if (!f || (movedBy(f.ast, 1, 0) === f.ast && !namesIn(f.ast).some((n) => !n.call || !Object.hasOwn(FUNCTIONS, n.name)) && !isVolatile(f.ast))) return undefined
    const ctx: EvalContext = { provider: this.provider, sheet: cell.sheet, r: cell.r0, c: cell.c0, strict: this.strict, legacy: f.legacy }
    const own = orderOf(f.ast, ctx)
    const ev = new Evaluator(ctx, f.ast, own)
    const record: ListRecord = { rows: records, labels, i: 0, still: new Map(), left: new Set() }
    ev.record = record
    if (ev.isStill(f.ast)) record.still.set(f.ast, undefined)
    const value = () => ev.reading(own, () => !!own(), () => ev.scalar(ev.evaluate(f.ast, f.legacy)))
    ev.calls = this.calls
    ev.names = this.names
    ev.inner = this.inner
    ev.turns = this.turns
    return (i) => {
      const at = deep
      record.i = i
      // (the steps are those of the whole function: past them its result is #NUM!, not that of the records so far)
      ev.steps = this.steps
      const v = guard(value)
      deep = at
      this.steps = ev.steps
      if (this.steps > MAX_STEPS) throw ERR.NUM
      return v
    }
  }

  hasSheet(name: string): boolean {
    return this.provider.hasSheet ? this.provider.hasSheet(name) : true
  }

  now(): Date {
    return this.provider.now?.() ?? new Date()
  }

  cell(sheet: string | undefined, r: number, c: number): Value {
    const v = this.provider.value(sheet, r, c)
    return v === undefined ? null : v
  }

  /**
   * The rows and columns of the longest sheet among those the formula has whole columns / rows of: `A:A` and `B:B` of
   * two sheets must have the same size (SUMPRODUCT(Data!C:C,T!A:A)), as they do in Excel, without reading the blank
   * rows of a million.
   */
  private wholeExtent(): { rows: number; cols: number } {
    if (this.extent) return this.extent
    let rows = 0
    let cols = 0
    if (this.root && this.provider.bounds) {
      const seen = new Set<string>()
      for (const ref of references(this.root)) {
        if (!('r0' in ref) || (ref.r1 < MAX_ROW && ref.c1 < MAX_COL)) continue
        const key = (ref.sheet ?? this.sheet ?? '').toLowerCase()
        if (seen.has(key)) continue
        seen.add(key)
        const b = this.provider.bounds(ref.sheet ?? this.sheet)
        rows = Math.max(rows, b.rows)
        cols = Math.max(cols, b.cols)
      }
    }
    return (this.extent = { rows, cols })
  }

  /** Clip whole-row/whole-column style ranges to the provider's used extent. */
  private clip(rg: RangeV): { r1: number; c1: number } {
    let { r1, c1 } = rg
    if ((r1 >= MAX_ROW || c1 === MAX_COL) && this.provider.bounds) {
      const b = this.provider.bounds(rg.sheet)
      const ext = this.wholeExtent()
      // A whole column is all the rows the sheet has: more than Excel's when it was read from a large text file. A range
      // that only ends that far down ends where it says, or with the sheet.
      if (r1 >= MAX_ROW) {
        const last = Math.max(b.rows, ext.rows) - 1
        r1 = Math.max(rg.r0, wholeColumns(rg) ? last : Math.min(r1, last))
      }
      if (c1 === MAX_COL) c1 = Math.max(rg.c0, Math.min(c1, Math.max(b.cols, ext.cols) - 1))
    }
    return { r1, c1 }
  }

  /**
   * A function that stopped at an error has asked for the values of its other ranges all the same: an error ends its
   * arithmetic, not the asking, or who reads whom would follow from where an error is. (Not of an argument it takes
   * one cell of: by the formula's own row or column, or, XLOOKUP's results, by what it finds.)
   */
  private askRest(name: string, def: Extract<FnDef, { kind: 'eager' }>, vals: Val[], top: boolean) {
    vals.forEach((v, i) => {
      if ((name === 'XLOOKUP' && i === 2) || ((top || this.intersects()) && def.single?.(i, vals.length))) return
      const ranges = v instanceof UnionV ? v.areas : v instanceof RangeV ? [v] : v instanceof RefsV ? v.data.flat().filter((x) => x instanceof RangeV) : []
      for (const rg of ranges) {
        const { r1, c1 } = this.clip(rg)
        this.provider.ask!(rg.sheet, rg.r0, rg.c0, r1, c1)
      }
    })
  }

  forEach(rg: RangeV, cb: (v: Value, i: number, j: number) => void): void {
    const { r1, c1 } = this.clip(rg)
    const p = this.provider
    const kept = p.block?.(rg.sheet, rg.r0, rg.c0, r1, c1)
    if (kept) {
      for (let i = 0; i < kept.length; i++) for (let j = 0, row = kept[i]; j < row.length; j++) cb(row[j], i, j)
      return
    }
    if (p.read) return p.read(rg.sheet, rg.r0, rg.c0, r1, c1, cb)
    for (let r = rg.r0; r <= r1; r++) for (let c = rg.c0; c <= c1; c++) cb(this.cell(rg.sheet, r, c), r - rg.r0, c - rg.c0)
  }

  tally(rg: RangeV, each: (v: Value) => void): Tally | undefined {
    const run = this.running(rg)
    if (run) return run.cells.tally(run.h)
    return this.shared(rg, each)?.tally(this.clip(rg).r1 - rg.r0 + 1)
  }

  shared(rg: RangeV, each: (v: Value) => void): Cells | undefined {
    const { r1, c1 } = this.clip(rg)
    const p = this.provider
    const kept = p.block?.(rg.sheet, rg.r0, rg.c0, r1, c1)
    if (kept) {
      const cells = cellsOf(kept)
      if (cells) return cells
      // (read, but not to be kept: something was stored in it on the way)
      for (const row of kept) row.forEach(each)
    } else if (p.read) p.read(rg.sheet, rg.r0, rg.c0, r1, c1, each)
    else for (let r = rg.r0; r <= r1; r++) for (let c = rg.c0; c <= c1; c++) each(this.cell(rg.sheet, r, c))
    return undefined
  }

  running(rg: RangeV): { cells: Cells; n: number; h: number } | undefined {
    const { r1, c1 } = this.clip(rg)
    const cells = this.provider.running?.(rg.sheet, rg.r0, rg.c0, r1, c1)
    const h = r1 - rg.r0 + 1
    return cells && { cells, h, n: h * (c1 - rg.c0 + 1) }
  }

  /** The values of a range / array / scalar as rows. Those of a range may be shared (see `CellProvider.block`): read, never changed. */
  toArray(v: Val): Value[][] {
    if (v instanceof RangeV) {
      const { r1, c1 } = this.clip(v)
      const p = this.provider
      // (a table is taken whole however wide it is; the cells visited one by one are kept only of a few columns)
      const kept = p.block?.(v.sheet, v.r0, v.c0, r1, c1, true)
      if (kept) return kept
      const out: Value[][] = []
      if (p.read) {
        const last = c1 - v.c0
        let row: Value[] = []
        p.read(v.sheet, v.r0, v.c0, r1, c1, (x, _i, j) => {
          row.push(x)
          if (j === last) {
            out.push(row)
            row = []
          }
        })
        return out
      }
      for (let r = v.r0; r <= r1; r++) {
        const row: Value[] = []
        for (let c = v.c0; c <= c1; c++) row.push(this.cell(v.sheet, r, c))
        out.push(row)
      }
      return out
    }
    if (v instanceof ArrayV) return v.data
    if (v instanceof UnionV || v instanceof RefsV) throw ERR.VALUE
    if (v instanceof LambdaV) throw ERR.CALC
    return [[v]]
  }

  /** Implicit intersection of a range with the formula cell's row/column. */
  intersect(rg: RangeV): Value {
    if (rg.h === 1 && rg.w === 1) return this.cell(rg.sheet, rg.r0, rg.c0)
    if (rg.w === 1 && this.r >= rg.r0 && this.r <= rg.r1) return this.cell(rg.sheet, this.r, rg.c0)
    if (rg.h === 1 && this.c >= rg.c0 && this.c <= rg.c1) return this.cell(rg.sheet, rg.r0, this.c)
    return ERR.VALUE
  }

  scalar(v: Val): Value {
    if (v instanceof RangeV) return this.intersect(v)
    if (v instanceof ArrayV) return v.data[0][0]
    if (v instanceof UnionV || v instanceof RefsV) return ERR.VALUE
    if (v instanceof LambdaV) return ERR.CALC
    return v
  }

  operand(v: Val, top: boolean): Operand {
    if (v instanceof RangeV) {
      if (v.h === 1 && v.w === 1) return this.cell(v.sheet, v.r0, v.c0)
      return top ? this.intersect(v) : this.toArray(v)
    }
    if (v instanceof ArrayV) return v.h === 1 && v.w === 1 ? v.data[0][0] : v.data
    if (v instanceof UnionV || v instanceof RefsV) return ERR.VALUE
    if (v instanceof LambdaV) return ERR.CALC
    return v
  }
}

/** what a call gives that an error ended; #NUM! where the stack of the machine ran out all the same */
function ended(e: unknown): Val {
  if (e instanceof FormulaError) return e
  if (e instanceof RangeError) return ERR.NUM
  throw e
}

/** the functions that only look at where a reference is, or pick cells of it */
const LOOKS = new Set(['ANCHORARRAY', 'AREAS', 'CELL', 'COLUMN', 'COLUMNS', 'FORMULATEXT', 'GETPIVOTDATA', 'INDEX', 'ISFORMULA', 'ISREF', 'OFFSET', 'ROW', 'ROWS', 'SHEET', 'SHEETS'])

function failed(v: Val): boolean {
  return v instanceof FormulaError || (v instanceof ArrayV && v.data.some((row) => row.some((x) => x instanceof FormulaError)))
}

/** a value as a cell holds it: an empty one is 0 (or stays empty, see `Ev.blanks`), a number that is not one is #NUM! */
function settle(x: Value, blanks = false): Value {
  if (x === null) return blanks ? null : 0
  if (typeof x === 'number') return Number.isFinite(x) ? x + 0 : ERR.NUM
  return x
}

/** functions that give a text of the texts they are given, or one of their arguments: what comes of it says whether it is read as a date */
const HANDS_ON = new Set(
  ('IF IFS IFERROR IFNA SWITCH CHOOSE LAMBDA INDEX FILTER HSTACK VSTACK SINGLE UPLUS HYPERLINK T CONCATENATE CONCAT TEXTJOIN JOIN LEFT LEFTB RIGHT RIGHTB MID MIDB UPPER LOWER PROPER TRIM CLEAN SUBSTITUTE ' +
    'REPLACE REPLACEB REPT ASC DBCS JIS PHONETIC TEXTBEFORE TEXTAFTER TEXTSPLIT REGEXREPLACE REGEXEXTRACT VALUETOTEXT TO_TEXT').split(' '),
)
/** functions that look at a text, or for it, as the text it is */
const LOOKS_AT = new Set(
  ('LEN LENB FIND FINDB SEARCH SEARCHB EXACT CODE UNICODE NUMBERVALUE ENCODEURL REGEXTEST REGEXMATCH MATCH XMATCH LOOKUP VLOOKUP HLOOKUP XLOOKUP GETPIVOTDATA INDIRECT COUNTA COUNTUNIQUE N TYPE ISBLANK ISTEXT ISNONTEXT ISNUMBER ISLOGICAL ' +
    'EQ NE GT GTE LT LTE').split(' '),
)
/** the arguments a lookup gives back, or takes what it gives back of */
const FOUND: Record<string, number[]> = { LOOKUP: [1, 2], VLOOKUP: [1], HLOOKUP: [1], XLOOKUP: [2, 3] }

/** what the texts written in a formula say of the order of day and month */
interface Written {
  /** one is a date with the day first only */
  day: boolean
  /** one with the month first only */
  month: boolean
  /** the order matters to one */
  date: boolean
  /** the order matters to one that is read as a date */
  open: boolean
  /** or to one that is what the formula gives: read, or not, where the formula is used (that of a defined name) */
  given: boolean
  /** the names in it that LET and LAMBDA do not bind there: they may be defined ones. `read`: as that of a text (see `ownTexts`) */
  names: { name: string; sheet?: string; read: boolean | undefined }[]
}

/** of each formula, by whether days are counted from 1904: what is a date is not the same then */
const written = [new WeakMap<Ast, Written>(), new WeakMap<Ast, Written>()]

/** a text counts as open only where it is read as a date: an operand of arithmetic, an argument of a function but those above, not a part number compared, joined or looked up */
function ownTexts(ast: Ast): Written {
  const known = written[getDate1904() ? 1 : 0]
  const had = known.get(ast)
  if (had) return had
  const w: Written = { day: false, month: false, date: false, open: false, given: false, names: [] }
  // (`read`: what becomes of it there. Undefined: what becomes of what the formula gives)
  const text = (t: string, read: boolean | undefined) => {
    const order = writtenOrder(t)
    if (order) w[order] = true
    if (!hasOrder(t)) return
    w.date = true
    if (read !== false) w[read ? 'open' : 'given'] = true
  }
  const walk = (a: Ast, read: boolean | undefined, bound: string[]): void => {
    switch (a.type) {
      case 'str':
        return text(a.value, read)
      case 'array':
        for (const row of a.rows) for (const v of row) if (typeof v === 'string') text(v, read)
        return
      case 'name':
        if (a.sheet !== undefined || !bound.includes(local(a.name))) w.names.push({ name: a.name, sheet: a.sheet, read })
        return
      case 'unary':
        return walk(a.arg, a.op === '+' ? read : true, bound)
      case 'percent':
        return walk(a.arg, true, bound)
      case 'binary': {
        const of = a.op === '&' ? read : '+-*/^'.includes(a.op)
        walk(a.left, of, bound)
        return walk(a.right, of, bound)
      }
      case 'range':
        walk(a.left, read, bound)
        return walk(a.right, read, bound)
      case 'union':
        for (const x of a.items) walk(x, read, bound)
        return
      case 'invoke':
        walk(a.fn, read, bound)
        for (const x of a.args) walk(x, true, bound)
        return
      case 'call': {
        if (!Object.hasOwn(FUNCTIONS, a.name) && !bound.includes(local(a.name))) w.names.push({ name: a.name, read })
        const binds = a.name === 'LET' ? 2 : a.name === 'LAMBDA' ? 1 : 0
        let name = ''
        a.args.forEach((x, i) => {
          const last = i === a.args.length - 1
          if (binds && !last && i % binds === 0) name = x.type === 'name' ? local(x.name.replace(/^\[|\]$/g, '').trim()) : ''
          // (what LET names is taken for read: where the name goes is not followed)
          else walk(x, HANDS_ON.has(a.name) || FOUND[a.name]?.includes(i) || (binds && last) ? read : !LOOKS_AT.has(a.name), bound)
          // (the value of a name of LET sees those before it, not itself)
          if (binds && !last && i % binds === binds - 1) bound = [...bound, name]
        })
      }
    }
  }
  walk(ast, undefined, [])
  known.set(ast, w)
  return w
}

/**
 * `ast`'s own texts, and what the names in it add: one that is only a text is one of its own (`">="&From`), and one that
 * computes may give a text that nothing in it says the order of. `seen`: what the definitions met on the way say.
 */
function writtenIn(ast: Ast, ctx: EvalContext, seen = new Map<Ast, Written>()): Written {
  const own = ownTexts(ast)
  if (!own.names.length || !ctx.provider.name) return own
  const all = { ...own }
  seen.set(ast, all)
  for (const n of own.names) {
    // (as it is defined, not moved to the cell: the same object each time)
    const def = ofAnotherBook(n.sheet) ? undefined : ctx.provider.name(n.name, n.sheet ?? ctx.sheet, n.sheet !== undefined)
    if (!def) continue
    const its = seen.get(def) ?? writtenIn(def, ctx, seen)
    if (def.type === 'str' || def.type === 'array' || def.type === 'name') {
      all.day ||= its.day
      all.month ||= its.month
      all.date ||= its.date
    }
    if (its.given && !its.day && !its.month && n.read !== false) all[n.read ? 'open' : 'given'] = true
  }
  return all
}

/**
 * Whether the dates a formula reads in texts have the day first: one written in it can only be read so (`25/12/2026`),
 * and none only with the month first. All its texts are then read alike: of `>=01/12/2026` and `<=31/12/2026` the
 * second says what the first means. Where nothing written says (`>=01/12/2026` alone), the workbook does
 * (`CellProvider.dayFirst`). It never goes by who looks at it: every copy of a shared workbook computes for itself, and all
 * have to come to the same value. Undefined when no text in it is such a date.
 */
function dayFirst(ast: Ast, ctx: EvalContext): boolean | undefined {
  const w = writtenIn(ast, ctx)
  if (w.day || w.month) return !w.month
  return w.open ? !!ctx.provider.dayFirst : w.date ? false : undefined
}

/** a text that may be a date with two numbers before its year, in the text of a formula: most have none and are not parsed */
const MAY_BE_OPEN = /["\s<>=]\d{1,2}[-/]\d{1,2}[-/](?:\d{4}|\d{2})["\s]/

/**
 * Whether the workbook says in which order dates in the texts of `formula` are read: they are not the same day in both, and
 * nothing in it says. `from1904`: how the workbook counts days. `named`: it is that of a defined name, whose result may be
 * read as a date.
 */
export function dateOrderOpen(formula: string, from1904: boolean, named = false): boolean {
  if (!MAY_BE_OPEN.test(formula)) return false
  const system = getDate1904()
  setDate1904(from1904)
  try {
    // (without a sheet's or a column's name in it, what is between the quotes are its texts: often enough to say no)
    if (!/['[]/.test(formula)) {
      const texts = (formula.match(/"(?:[^"]|"")*"/g) ?? []).map((t) => t.slice(1, -1))
      if (!texts.some(hasOrder) || texts.some(writtenOrder)) return false
    }
    const w = ownTexts(parseFormula(formula, undefined, () => true))
    return !w.day && !w.month && (w.open || (named && w.given))
  } catch {
    return false
  } finally {
    setDate1904(system)
  }
}

/** `dayFirst` of a text, worked out when first asked for */
function orderOf(ast: Ast, ctx: EvalContext): () => boolean | undefined {
  let known = false
  let order: boolean | undefined
  return () => {
    if (!known) {
      order = dayFirst(ast, ctx)
      known = true
    }
    return order
  }
}

/** what the dates are read by outside the formula, to be put back when it is done */
function datesBefore(): () => void {
  const system = getDate1904()
  const order = setDayFirst(false)
  const year = setThisYear(() => new Date().getFullYear())
  const at = deep
  // (what computes it and asks for it, too)
  deep += 3
  return () => {
    deep = at
    setDate1904(system)
    setDayFirst(order)
    setThisYear(year)
  }
}

/** an evaluator of `ast`; from here on dates are read in the date system of the workbook and the order of the formula */
function reader(ast: Ast, ctx: EvalContext): Evaluator {
  const own = orderOf(ast, ctx)
  setDate1904(!!ctx.provider.date1904)
  setDayFirst(() => !!own())
  const ev = new Evaluator(ctx, ast, own)
  setThisYear(() => ev.now().getFullYear())
  return ev
}

/**
 * Evaluate a parsed formula for the cell at ctx.{sheet,r,c}. Errors come back as FormulaError; it throws nothing but
 * an `EvalSignal` (one the provider throws, or `UnsupportedFormula` when `ctx.strict`).
 */
export function evaluate(ast: Ast, ctx: EvalContext): Value {
  let leave: (() => void) | undefined
  try {
    leave = datesBefore()
    const ev = reader(ast, ctx)
    const v = ev.evaluate(ast, true)
    return settle(v instanceof RangeV ? ev.intersect(v) : v instanceof ArrayV ? v.data[0][0] : ev.scalar(v), ev.blanks)
  } catch (e) {
    if (e instanceof EvalSignal) throw e
    return e instanceof FormulaError ? e : ERR.VALUE
  } finally {
    leave?.()
  }
}

/**
 * Evaluate an array formula (entered over `h` × `w` cells): no implicit intersection at the top, and a value for
 * each cell. A result of one row / column / value repeats over the cells; cells past a larger one are #N/A.
 */
export function evaluateArray(ast: Ast, ctx: EvalContext, h: number, w: number): Value[][] {
  let leave: (() => void) | undefined
  const fill = (f: (i: number, j: number) => Value) => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => f(i, j)))
  try {
    leave = datesBefore()
    const ev = reader(ast, ctx)
    const v = ev.evaluate(ast, false)
    const data = v instanceof UnionV || v instanceof RefsV ? [[ERR.VALUE as Value]] : ev.toArray(v)
    return fill((i, j) => settle(pick(data, i, j), ev.blanks))
  } catch (e) {
    if (e instanceof EvalSignal) throw e
    const err = e instanceof FormulaError ? e : ERR.VALUE
    return fill(() => err)
  } finally {
    leave?.()
  }
}

/**
 * Evaluate a dynamic array formula: no implicit intersection, and all the values it gives, as rows (one row of one
 * value when it gives a single one). Those spill over the cells next to the formula's.
 */
export function evaluateDynamic(ast: Ast, ctx: EvalContext): Value[][] {
  let leave: (() => void) | undefined
  try {
    leave = datesBefore()
    const ev = reader(ast, ctx)
    const v = ev.evaluate(ast, false)
    if (v instanceof UnionV || v instanceof RefsV) return [[ERR.VALUE]]
    const data = ev.toArray(v)
    if (!data.length || !data[0].length) return [[ERR.CALC]]
    return data.map((row) => row.map((x) => settle(x, ev.blanks)))
  } catch (e) {
    if (e instanceof EvalSignal) throw e
    return [[e instanceof FormulaError ? e : ERR.VALUE]]
  } finally {
    leave?.()
  }
}

/**
 * The cells a formula gives, when it gives a range (a reference, a defined name, OFFSET, INDIRECT…): what the source
 * of a list names. `sheet` as the formula says it (undefined: its own). Undefined when it gives values, or an error.
 */
export function evaluateRange(ast: Ast, ctx: EvalContext): { sheet: string | undefined; r0: number; c0: number; r1: number; c1: number } | undefined {
  let leave: (() => void) | undefined
  try {
    leave = datesBefore()
    const ev = reader(ast, ctx)
    ev.naming = true
    const v = ev.evaluate(ast, false)
    return v instanceof RangeV ? { sheet: v.sheet, r0: v.r0, c0: v.c0, r1: v.r1, c1: v.c1 } : undefined
  } catch (e) {
    if (e instanceof EvalSignal) throw e
    return undefined
  } finally {
    leave?.()
  }
}

/** Parse + evaluate. Syntax errors evaluate to #NAME?. */
export function evaluateFormula(text: string, ctx: EvalContext): Value {
  let ast: Ast
  try {
    ast = parseFormula(text)
  } catch (e) {
    if (e instanceof FormulaSyntaxError) return ERR.NAME
    return ERR.VALUE
  }
  return evaluate(ast, ctx)
}
