/**
 * Which formulas are dynamic array formulas: those whose value may be many (they spill over the cells next to them),
 * and those that work on an array where one value goes. The older formula language of Excel intersects there instead
 * (the cell of the formula's own row or column), so without the mark such a formula is another one.
 * https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2
 */
import { RANGE_ARGS } from './excel'
import type { FnDef } from './fn'
import { FUNCTIONS } from './functions'
import { INTERSECT, type Ast } from './parser'
import { parseStructured } from './structured'

/**
 * What a part of a formula may give: one value; the several of an array constant, which the older language works on
 * too; several cells or values; an array of references (OFFSET of arrays, INDIRECT of several texts).
 */
const ONE = 0
const CONSTANT = 1
const MANY = 2
const REFS = 3
type Kind = typeof ONE | typeof CONSTANT | typeof MANY | typeof REFS

/** functions that give an array or a reference whatever they are given */
const ARRAYS = new Set(
  (
    'SEQUENCE RANDARRAY TRANSPOSE FILTER SORT SORTBY UNIQUE CHOOSECOLS CHOOSEROWS HSTACK VSTACK TOCOL TOROW WRAPCOLS WRAPROWS TAKE DROP EXPAND TRIMRANGE _TRO_ALL _TRO_LEADING _TRO_TRAILING GROUPBY PIVOTBY ' +
    'MAP REDUCE SCAN BYROW BYCOL MAKEARRAY MMULT MINVERSE MUNIT ARRAYFORMULA FLATTEN ARRAY_CONSTRAIN SORTN QUERY FILTERXML TEXTSPLIT SPLIT REGEXEXTRACT ' +
    'FREQUENCY MODE.MULT LINEST LOGEST TREND GROWTH INDIRECT ANCHORARRAY'
  ).split(' '),
)

/**
 * The parameters that take arrays. Two public tables say what class Excel's file format gives each: Apache POI's
 * (poi/src/main/resources/org/apache/poi/ss/formula/function/functionMetadata.txt, class `A`) and LibreOffice's import
 * and export of the format (sc/source/filter/excel/xlformula.cxx). The fits (LINEST, TREND, GROWTH, LOGEST,
 * FREQUENCY) are references in the first and arrays in the second, which is followed. Neither says anything of the
 * functions that were add-ins (GCD, XNPV…): their lists are taken whole, as before. The functions that came after the
 * tables take what Microsoft's page of each says they do, the arrays of their older forms (COVARIANCE.P of COVAR).
 */
const ARRAY_PARAMS: Record<string, (i: number) => boolean> = Object.fromEntries(
  (
    [
      ['SUMPRODUCT SUMX2MY2 SUMX2PY2 SUMXMY2 MMULT MINVERSE MDETERM TRANSPOSE ROWS COLUMNS', () => true],
      ['CORREL PEARSON SLOPE INTERCEPT RSQ STEYX COVAR COVARIANCE.P COVARIANCE.S CHITEST CHISQ.TEST FTEST F.TEST', () => true],
      ['MODE MODE.SNGL MODE.MULT', () => true],
      ['TTEST T.TEST PROB', (i: number) => i < 2],
      ['FORECAST FORECAST.LINEAR', (i: number) => i > 0],
      ['IRR MIRR', (i: number) => i === 0],
      ['FREQUENCY', () => true],
      ['LINEST LOGEST', (i: number) => i < 2],
      ['TREND GROWTH', (i: number) => i < 3],
      ['GCD LCM MULTINOMIAL IMSUM IMPRODUCT', () => true],
      ['XNPV', (i: number) => i > 0],
      ['XIRR', (i: number) => i < 2],
      ['FVSCHEDULE', (i: number) => i === 1],
      ['SERIESSUM', (i: number) => i === 3],
    ] as const
  ).flatMap(([names, is]) => names.split(' ').map((n) => [n, is])),
)

/** the functions whose arguments the older formula language works on as arrays through and through */
export const SUMS_OF_ARRAYS = new Set('SUMPRODUCT SUMX2MY2 SUMX2PY2 SUMXMY2'.split(' '))

/** whether the arguments of AGGREGATE are those of its forms that take an array: 14 to 19 */
const ofArray = ([code]: Ast[]) => code?.type === 'num' && code.value >= 14

/**
 * Whether argument `i` of a function is worked on as an array by the older formula language too: what it holds is
 * not intersected, whatever it computes (`SUMPRODUCT((A1:A3="x")*B1:B3)`, `LOOKUP(2,1/(A1:A9<>""),A1:A9)`).
 */
function arrayParam(name: string, i: number, args: Ast[]): boolean {
  if (Object.hasOwn(ARRAY_PARAMS, name)) return ARRAY_PARAMS[name](i)
  switch (name) {
    // (the table has these two as references; Excel works on the arrays computed there all the same)
    case 'LOOKUP':
      return i > 0
    case 'INDEX':
      return i === 0
    case 'AGGREGATE':
      return i === 2 && ofArray(args)
  }
  return false
}

/**
 * The functions newer than the format's table that work on arrays: what a formula without the mark gives them is taken
 * whole. (Excel marks the formulas it writes with them; a file of another writer may not.)
 */
const NEWER_ARRAYS = new Set(
  'FILTER SORT SORTBY UNIQUE CHOOSECOLS CHOOSEROWS HSTACK VSTACK TOCOL TOROW WRAPCOLS WRAPROWS TAKE DROP EXPAND TRIMRANGE _TRO_ALL _TRO_LEADING _TRO_TRAILING GROUPBY PIVOTBY MAP REDUCE SCAN BYROW BYCOL ARRAYFORMULA FLATTEN ARRAY_CONSTRAIN SORTN QUERY'.split(' '),
)

/** whether the older formula language takes an array for argument `i` when it computes a formula of a file */
export function takesArrays(name: string, i: number, args: Ast[]): boolean {
  // (N and T take a reference, and give its first cell)
  if (name === 'N' || name === 'T' || NEWER_ARRAYS.has(name) || (name === 'XLOOKUP' && (i === 1 || i === 2)) || (name === 'XMATCH' && i === 1)) return true
  return arrayParam(name, i, args)
}

/** what Google Sheets writes for a function Excel does not have, inside an IFERROR with the value it computed */
export const PLACEHOLDER = '__XLUDF.DUMMYFUNCTION'

/** the functions that compute their arguments only when they take them: which of those take one value */
const CHOOSING: Record<string, (i: number, n: number) => boolean> = {
  IF: (i) => i === 0,
  IFERROR: () => true,
  IFNA: () => true,
  CHOOSE: (i) => i === 0,
  IFS: (i) => i % 2 === 0,
  SWITCH: (i, n) => i === 0 || (i % 2 === 1 && i < n - 1),
}

/**
 * The functions that take one value of a range or an array in a formula of the older language, a constant one too,
 * wherever they stand but in `SUMS_OF_ARRAYS` (see `Ev.single`): typed with one, the formula needs the mark.
 */
const MARKED_FOR_CONSTANTS = new Set('IFS SWITCH LOOKUP INDEX OFFSET IFERROR IFNA'.split(' '))

/**
 * The functions that count or add up cells and take nothing but cells for them (`RANGE_ARGS`): given a list of
 * references there, they work on each. (SUM and the like take arrays too: Excel gives them the first cell of each
 * reference, which is not done here.)
 */
const OF_EACH = new Set('SUMIF SUMIFS COUNTIF COUNTIFS COUNTBLANK AVERAGEIF AVERAGEIFS MAXIFS MINIFS SUBTOTAL'.split(' '))

/** whether argument `i` takes one value: an array there gives a result for each element */
function takesOne(name: string, def: FnDef, i: number, args: Ast[]): boolean {
  const n = args.length
  if (def.kind === 'lazy') return !!CHOOSING[name]?.(i, n)
  // (not lifted as values are: an array among its numbers gives a reference for each, see `offset`)
  if (name === 'OFFSET') return i > 0
  // (the rank of its array forms; the others take cells there)
  if (name === 'AGGREGATE') return i === 3 && ofArray(args)
  return def.scalarArgs || !!def.single?.(i, n)
}

/** rows and columns of a reference written as such (undefined: not one, its size is not known before it is evaluated) */
function shape(a: Ast | undefined): { h: number; w: number } | undefined {
  return a?.type === 'ref' ? { h: a.ref.r1 - a.ref.r0 + 1, w: a.ref.c1 - a.ref.c0 + 1 } : undefined
}

const isNumber = (a: Ast, n: number) => a.type === 'num' && a.value === n

/**
 * The functions that give one cell or several depending on what they are asked: several when their arguments say so
 * as written (a whole row of INDEX, a height of OFFSET, a return range of XLOOKUP wider than a cell). `kinds`: what
 * each argument may give.
 */
function lookupKind(name: string, args: Ast[], kinds: Kind[]): Kind | undefined {
  const many = (i: number) => kinds[i] !== undefined && kinds[i] !== ONE
  switch (name) {
    case 'INDEX': {
      if (kinds.slice(1, 3).some((k) => k !== ONE)) return MANY
      const src = shape(args[0])
      const twoD = src ? src.h > 1 && src.w > 1 : false
      // row or column 0 (or left out): the whole column / row
      if (args.slice(1, 3).some((a) => a.type === 'missing' || isNumber(a, 0))) return !src || src.h > 1 || src.w > 1 ? MANY : ONE
      return args.length === 2 && twoD ? MANY : ONE
    }
    case 'OFFSET': {
      if (kinds.slice(1).some((k) => k !== ONE)) return REFS
      const size = args.slice(3).filter((a) => a.type !== 'missing')
      if (size.some((a) => !isNumber(a, 1))) return MANY
      return size.length < 2 && many(0) ? MANY : ONE
    }
    case 'XLOOKUP': {
      if (many(0)) return MANY
      const look = shape(args[1])
      const ret = shape(args[2])
      if (!look || !ret) return ONE
      // looked up down a column: a row of the return range; along a row: a column of it
      return (look.w === 1 ? ret.w > 1 : ret.h > 1) ? MANY : ONE
    }
    case 'ROW':
    case 'COLUMN':
      return many(0) ? MANY : ONE
  }
  return undefined
}

/** what a name of the workbook stands for (a defined name), for `spills` to look into; undefined when there is none */
export type NameOf = (name: string, sheet: string | undefined) => Ast | undefined

/** a name of LET / LAMBDA as it is looked up */
const key = (name: string) => name.toLowerCase().replace(/^\[|\]$/g, '').trim().replace(/^_xlpm\./, '')

/** `Table[@Qty]`, `[@Qty]`: the one cell of a column in the formula's own row */
function ownCell(name: string): boolean {
  const ref = name.includes('[') ? parseStructured(name) : null
  return !!ref && ref.thisRow && ref.col0 !== undefined && ref.col1 === undefined
}

interface Walk {
  names: NameOf | undefined
  /** an array was found where one value goes */
  lifted: boolean
  /** what each name looked into gives: a definition is walked once, however often it is named */
  known: Map<string, Kind>
  /** the arguments of each INDIRECT that gives a reference for every text of a constant list (see `constantLists`) */
  lists: Set<Ast[]>
}

/** where an expression stands: in a place the older language intersects, in an array parameter, in a sum of arrays */
const PLAIN = 0
const ARRAY = 1
const SUMMED = 2

/**
 * What `ast` may give. `inArray`: whether the older language works on arrays where it stands; `each`: whether the
 * function it is given to works on each reference of a list there (`OF_EACH`).
 */
function kindOf(ast: Ast, walk: Walk, scope: ReadonlyMap<string, Kind>, inArray: number, depth: number, each = false): Kind {
  const go = (a: Ast) => kindOf(a, walk, scope, inArray, depth)
  const most = (kinds: Kind[]) => kinds.reduce<Kind>((m, k) => (k > m ? k : m), ONE)
  /** a place for one value */
  const taken = (k: Kind, arrays = inArray > PLAIN) => {
    if (k >= MANY && !arrays) walk.lifted = true
    return k
  }
  /** a definition read on its own: Excel works on arrays in it, whatever it is named in */
  const named = (def: Ast, name: string, sheet?: string): Kind => {
    const id = `${sheet ?? ''}!${name.toLowerCase()}`
    const known = walk.known.get(id)
    if (known !== undefined) return known
    // (one met again while it is walked names itself: as one not known)
    walk.known.set(id, MANY)
    const kind = kindOf(def, { ...walk, lifted: false }, new Map(), SUMMED, depth + 1)
    walk.known.set(id, kind)
    return kind
  }
  switch (ast.type) {
    case 'ref':
      return ast.ref.r1 > ast.ref.r0 || ast.ref.c1 > ast.ref.c0 ? MANY : ONE
    case 'array':
      return ast.rows.length > 1 || ast.rows[0].length > 1 ? CONSTANT : ONE
    case 'range':
      go(ast.left)
      go(ast.right)
      return MANY
    case 'union':
      ast.items.forEach(go)
      return MANY
    case 'name': {
      if (ast.sheet === undefined && scope.has(key(ast.name))) return scope.get(key(ast.name))!
      if (ownCell(ast.name)) return ONE
      // a defined name: what it stands for; a table, a structured reference, a name not known: several cells, maybe
      const def = depth < 8 && !ast.name.includes('[') ? walk.names?.(ast.name, ast.sheet) : undefined
      return def ? named(def, ast.name, ast.sheet) : MANY
    }
    case 'invoke':
      return most([go(ast.fn), ...ast.args.map(go)])
    case 'unary':
    case 'percent':
      return taken(go(ast.arg))
    case 'binary':
      return most([taken(go(ast.left)), taken(go(ast.right))])
    case 'call': {
      const { name, args } = ast
      // (the placeholder is an error, one value, not a function that may give anything)
      if (name === 'ISOMITTED' || name === PLACEHOLDER) return ONE
      if (name === 'SINGLE') {
        args.forEach(go)
        return ONE
      }
      // the cells two references both have: several, maybe
      if (name === INTERSECT) return MANY
      // a name of LET called as a function gives what its function gives
      if (scope.has(key(name))) return most([scope.get(key(name))!, ...args.map(go)])
      if (name === 'LET') {
        // each name is what its value is; the formula is what its last part is. (Its parts intersect in the older
        // language also inside a sum of arrays, as they are computed: see `call` in `evaluate.ts`.)
        const inner = new Map(scope)
        let last: Kind = ONE
        for (let i = 0; i < args.length; i++) {
          last = kindOf(args[i], walk, inner, PLAIN, depth)
          const n = args[i - 1]
          if (i % 2 === 1 && n.type === 'name') inner.set(key(n.name), last)
        }
        return last
      }
      if (name === 'LAMBDA') {
        // (what its parameters will be is not known: single values, as most are)
        const inner = new Map(scope)
        for (const p of args.slice(0, -1)) if (p.type === 'name') inner.set(key(p.name), ONE)
        return args.length > 0 ? kindOf(args[args.length - 1], walk, inner, PLAIN, depth) : ONE
      }
      if (!Object.hasOwn(FUNCTIONS, name)) {
        // a defined name that is a LAMBDA: what its formula gives; a function not known: anything
        const def = depth < 8 ? walk.names?.(name, undefined) : undefined
        const kinds = args.map(go)
        return def ? most([named(def, name), ...kinds]) : MANY
      }
      const def = FUNCTIONS[name]
      // (IF and the like do not hand down the work on arrays of what they are in: SUMPRODUCT(IF(…)) needs the mark)
      const choosing = def.kind === 'lazy'
      const here = choosing ? PLAIN : inArray
      const kinds = args.map((a, i) => kindOf(a, walk, scope, SUMS_OF_ARRAYS.has(name) ? SUMMED : arrayParam(name, i, args) ? Math.max(here, ARRAY) : here, depth, OF_EACH.has(name) && RANGE_ARGS[name](i)))
      if (name === 'INDIRECT' && each && kinds[0] !== ONE) {
        if (taken(kinds[0]) === CONSTANT) walk.lists.add(args)
        return REFS
      }
      const ones: Kind[] = []
      kinds.forEach((k, i) => {
        if (!takesOne(name, def, i, args)) return
        // (those of `MARKED_FOR_CONSTANTS` work on arrays in a sum of arrays alone, not in any array parameter)
        const own = MARKED_FOR_CONSTANTS.has(name)
        ones.push(taken(own && k === CONSTANT ? MANY : k, own ? here === SUMMED : here > PLAIN))
      })
      // (ROW and COLUMN of several cells are an array they compute: the older language takes one of it)
      if ((name === 'ROW' || name === 'COLUMN') && kinds.length) taken(kinds[0])
      if (ARRAYS.has(name)) return MANY
      const lookup = lookupKind(name, args, kinds)
      if (lookup !== undefined) return lookup
      // given an array of references, a function works on each
      if (!choosing && kinds.includes(REFS)) return MANY
      // IF, IFERROR, CHOOSE…: what they give is one of their arguments
      return choosing ? most(kinds) : most(ones)
    }
    default:
      return ONE
  }
}

const start = (names: NameOf | undefined): Walk => ({ names, lifted: false, known: new Map(), lists: new Set() })

/**
 * The INDIRECTs of a formula, by their arguments, that give a reference for each text of an array constant in the older
 * language too: `SUM(SUMIF(INDIRECT({"Jan","Feb"}&"!B:B"),">0"))` adds up both sheets without being an array formula.
 */
export function constantLists(ast: Ast, names?: NameOf): ReadonlySet<Ast[]> {
  const walk = start(names)
  kindOf(ast, walk, new Map(), PLAIN, 0)
  return walk.lists
}

/**
 * Whether a formula is a dynamic array formula: it may give several values, or it works on a range or an array where
 * one value goes. `names`: the defined names of the workbook (without it any name may stand for a range).
 */
export function spills(ast: Ast, names?: NameOf): boolean {
  const walk = start(names)
  const kind = kindOf(ast, walk, new Map(), PLAIN, 0)
  return kind !== ONE || walk.lifted
}
