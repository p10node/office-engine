/**
 * COUNTIF, SUMIF and AVERAGEIF over values that are worked out first: `COUNTIF(YEAR(A1:A9),2026)`. A file of Excel has
 * no such formula (they take cells only), so what was typed is written as one that it has and that gives the same:
 * `SUM(IFERROR(--(YEAR(A1:A9)=2026),0*ROWS(A1:A9)))`. (The ROWS is 0 times a number, but an error where the cells are
 * gone, or a name is none: that is no count of 0.) Only where it is known to be the same in every case: which kind of
 * values are counted, and what the criterion asks of them, which is a constant. The rest stays as typed, and is refused.
 */
import { formatValue } from '../numfmt'
import { tokenize } from './lexer'
import { parseFormula, type Ast } from './parser'
import { MAX_COL, MAX_ROW } from './types'
import { parseNumberText } from './values'

type Kind = 'number' | 'text' | 'logical'

const names = (s: string) => new Set(s.split(' '))
/** the functions that give a number, a text or TRUE and FALSE for each value they are given, or an error, and nothing else */
const KINDS: [Kind, Set<string>][] = [
  ['number', names('ABS CEILING DATE DATEVALUE DAY DAYS EXP FIND FLOOR HOUR INT ISOWEEKNUM LEN LN LOG LOG10 MINUTE MOD MONTH POWER ROUND ROUNDDOWN ROUNDUP SEARCH SECOND SIGN SQRT TIME TIMEVALUE TRUNC VALUE WEEKDAY YEAR')],
  ['text', names('CONCATENATE LEFT LOWER MID PROPER REPLACE REPT RIGHT SUBSTITUTE TEXT TRIM UPPER')],
  ['logical', names('EXACT ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNONTEXT ISNUMBER ISTEXT')],
]
/** the functions that give one number, whatever they are given */
const ONE_NUMBER = names('AVERAGE COUNT COUNTA COUNTBLANK MAX MEDIAN MIN NOW PI PRODUCT SUM SUMPRODUCT TODAY')

const COMPARES = names('= <> < > <= >=')

/** a column of a table, `Sales[Date]`: as many cells as another one of it */
const COLUMN = /^([^[\]]+)\[[^[\]#@]+\]$/

/** the kind of every value of `a` that is no error; undefined: not known, or several */
function kindOf(a: Ast): Kind | undefined {
  switch (a.type) {
    case 'num':
    case 'percent':
      return 'number'
    case 'str':
      return 'text'
    case 'bool':
      return 'logical'
    case 'unary':
      return a.op === '-' ? 'number' : kindOf(a.arg)
    case 'binary':
      return a.op === '&' ? 'text' : COMPARES.has(a.op) ? 'logical' : 'number'
    case 'call': {
      const kind = KINDS.find(([, of]) => of.has(a.name))?.[0] ?? (ONE_NUMBER.has(a.name) ? 'number' : undefined)
      if (kind || a.args.length < 2) return kind
      const [x, y] = a.name === 'IF' && a.args.length === 3 ? [a.args[1], a.args[2]] : a.name === 'IFERROR' || a.name === 'IFNA' ? a.args : []
      const same = x && kindOf(x)
      return same && y && kindOf(y) === same ? same : undefined
    }
    default:
      return undefined
  }
}

/** whether all of `a` is known here: cells, names, constants and the functions above, which work value by value */
function known(a: Ast): boolean {
  switch (a.type) {
    case 'num':
    case 'str':
    case 'bool':
    case 'ref':
    case 'name':
      return true
    case 'unary':
    case 'percent':
      return known(a.arg)
    case 'binary':
      return known(a.left) && known(a.right)
    case 'call': {
      if (!a.args.every(known)) return false
      if (ONE_NUMBER.has(a.name) || KINDS.some(([, of]) => of.has(a.name))) return true
      if ((a.name !== 'IF' && a.name !== 'IFERROR' && a.name !== 'IFNA') || !a.args.length) return false
      // (`IF(E1>5,A1:A4*1,0)` is four values, or one)
      const of = sizes(a.args[0])
      return a.args.slice(1).every((x) => [...sizes(x)].every((s) => s !== '?' && of.has(s)))
    }
    default:
      return false
  }
}

/** the cells and names `a` works through value by value: not those one number is made of (`MAX(A1:A9)`) */
function worked(a: Ast): Ast[] {
  switch (a.type) {
    case 'ref':
    case 'name':
      return [a]
    case 'unary':
    case 'percent':
      return worked(a.arg)
    case 'binary':
      return [...worked(a.left), ...worked(a.right)]
    case 'call':
      return ONE_NUMBER.has(a.name) ? [] : a.args.flatMap(worked)
    default:
      return []
  }
}

/** the sizes of the ranges `a` works through, each as rows × columns less one; of a column of a table, its table; `?`: of a name, not known */
const sizes = (a: Ast) =>
  new Set(
    worked(a).flatMap((x) => {
      if (x.type === 'name') return [COLUMN.exec(x.name)?.[1].toLowerCase() ?? '?']
      return x.type === 'ref' && (x.ref.r0 !== x.ref.r1 || x.ref.c0 !== x.ref.c1) ? [`${x.ref.r1 - x.ref.r0}x${x.ref.c1 - x.ref.c0}`] : []
    }),
  )

/** the size of the ranges `a` works through, where they are all alike; undefined: of none, of several sizes, or not known */
function size(a: Ast): string | undefined {
  const [one, other] = sizes(a)
  return other === undefined && one !== '?' ? one : undefined
}

/** whether `a` may work through whole columns or rows, or to the last one there can be (a name: not known) */
function whole(a: Ast): boolean {
  switch (a.type) {
    case 'ref':
      return a.ref.r1 >= MAX_ROW || a.ref.c1 >= MAX_COL
    case 'name':
      return !COLUMN.test(a.name)
    case 'unary':
    case 'percent':
      return whole(a.arg)
    case 'binary':
      return whole(a.left) || whole(a.right)
    case 'call':
      return !ONE_NUMBER.has(a.name) && a.args.some(whole)
    default:
      return false
  }
}

/** what these give for an empty cell (a year and a day: in each of the two date systems) */
const OF_EMPTY: [(number | string | boolean)[], Set<string>][] = [
  [[1900, 1904], names('YEAR')],
  [[1], names('MONTH')],
  [[0, 1], names('DAY')],
  [[0], names('ABS HOUR INT LEN MINUTE ROUND SECOND TRUNC')],
  [[''], names('LEFT LOWER PROPER RIGHT TRIM UPPER')],
  [[false], names('ISERR ISERROR ISLOGICAL ISNA ISNUMBER ISTEXT')],
]

/**
 * Whether no empty cell of the whole columns or rows in `a` is counted by `ask`. (Formulas work through these as far
 * as the sheet has cells; Excel counts the empty ones below too.)
 */
function skipsEmpty(a: Ast, ask: Asked): boolean {
  const call = a.type === 'call' && (a.name === 'IFERROR' || a.name === 'IFNA') ? a.args[0] : a
  const of = call.type === 'call' && (call.args[0]?.type === 'ref' || call.args[0]?.type === 'name') && !call.args.slice(1).some(whole) && OF_EMPTY.find(([, of]) => of.has(call.name))?.[0]
  if (!of) return false
  if (ask.kind !== 'number') return ask.op === '=' && (ask.kind === 'text' || ask.to === 'TRUE')
  const to = ask.value
  return to !== undefined && of.every((v) => typeof v !== 'number' || !(ask.op === '=' ? v === to : ask.op === '<>' ? v !== to : ask.op === '<' ? v < to : ask.op === '>' ? v > to : ask.op === '<=' ? v <= to : v >= to))
}

interface Asked {
  op: string
  /** what it is compared to, as it stands in the formula */
  to: string
  kind: Kind
  /** a text written in the formula, without its quotes */
  text?: string
  /** the number, or one it is like (this year: 2026) */
  value?: number
}

const OPERATOR = /^(?:<>|<=|>=|=|<|>)/
/** a number as it is written in a formula too */
const PLAIN = /^-?\d+(?:\.\d+)?$/

/** the number `c` always is, which can be no error: from numbers written, and from today. NaN: it is one that depends on the day; undefined: not known */
function constant(c: Ast): number | undefined {
  switch (c.type) {
    case 'num':
      return c.value
    case 'unary': {
      const n = constant(c.arg)
      return n === undefined ? undefined : c.op === '-' ? -n : n
    }
    case 'binary': {
      if (c.op !== '+' && c.op !== '-' && c.op !== '*') return undefined
      const [x, y] = [constant(c.left), constant(c.right)]
      if (x === undefined || y === undefined) return undefined
      const n = c.op === '+' ? x + y : c.op === '-' ? x - y : x * y
      return Math.abs(n) === Infinity ? undefined : n
    }
    case 'call': {
      if (c.name === 'TODAY' || c.name === 'NOW') return c.args.length ? undefined : NaN
      const [x] = c.args
      if (c.args.length === 1 && x.type === 'call' && (x.name === 'TODAY' || x.name === 'NOW') && !x.args.length) return c.name === 'YEAR' ? 2026 : c.name === 'MONTH' || c.name === 'DAY' ? NaN : undefined
      // (a day of the calendar written in numbers)
      if (c.name !== 'DATE' || c.args.length !== 3) return undefined
      const [y, m, d] = c.args.map((a) => (a.type === 'num' && Number.isInteger(a.value) ? a.value : NaN))
      return y >= 1905 && y <= 9999 && m >= 1 && m <= 12 && d >= 1 && d <= 28 ? NaN : undefined
    }
    default:
      return undefined
  }
}

/** what the criterion `c` (written `src`) asks; undefined: not known before it is worked out */
function asked(c: Ast, src: string): Asked | undefined {
  if (c.type === 'bool') return { op: '=', to: src, kind: 'logical' }
  const number = (x: Ast, op: string, to: string): Asked | undefined => {
    const n = constant(x)
    return n === undefined ? undefined : { op, to: x.type === 'binary' ? `(${to})` : to, kind: 'number', value: Number.isNaN(n) ? undefined : n }
  }
  // (`">="&TODAY()`)
  if (c.type === 'binary' && c.op === '&' && c.left.type === 'str' && OPERATOR.exec(c.left.value)?.[0] === c.left.value) {
    const right = src.slice(/^\s*"[^"]*"\s*&/.exec(src)?.[0].length)
    return right.length < src.length ? number(c.right, c.left.value, right.trim()) : undefined
  }
  if (c.type !== 'str') return number(c, '=', src)
  const op = OPERATOR.exec(c.value)?.[0] ?? '='
  const text = c.value.slice(OPERATOR.exec(c.value)?.[0].length ?? 0)
  if (PLAIN.test(text)) return { op, to: text, kind: 'number', value: Number(text) }
  if (/^(?:true|false)$/i.test(text)) return { op, to: text.toUpperCase(), kind: 'logical' }
  // (an empty text asks for empty cells, a pattern for many texts, and `#N/A` for errors)
  return text === '' || /[*?~]|^#/.test(text) ? undefined : { op, to: `"${text.replace(/"/g, '""')}"`, kind: 'text', text }
}

/**
 * Whether the texts `a` gives are the criterion `text` only where they are written as it is. One that reads as a number
 * or a date is equal to all that read as the same one ("0:00" to "00:00"): it has to be what `TEXT` writes of that. (And
 * as a number no text is equal to it: all of them are `<>` to it.)
 */
function writtenAlike(a: Ast, text: string, op: string): boolean {
  const n = parseNumberText(text)
  if (n === null) return true
  if (op === '<>') return false
  const code = a.type === 'call' && a.name === 'TEXT' ? a.args[1] : undefined
  return code?.type === 'str' && formatValue(n, code.value, false).text === text
}

/**
 * The call `name` of `args` (`src`: as each is written) as a formula that works the values out itself; undefined where
 * that is not known to give the same.
 */
export function countedCall(name: string, args: Ast[], src: string[]): string | undefined {
  if (!(name === 'COUNTIF' ? args.length === 2 : (name === 'SUMIF' || name === 'AVERAGEIF') && (args.length === 2 || args.length === 3))) return undefined
  const [a, , cells] = args
  const kind = known(a) ? kindOf(a) : undefined
  const ask = kind && asked(args[1], src[1])
  if (!ask) return undefined
  // (an empty cell adds nothing to a sum of cells)
  if (!cells && whole(a) && !skipsEmpty(a, ask)) return undefined
  // (the last + or - of a cell leaves no 1E-17 of two numbers that are the same, and in the middle of a formula it does)
  if (a.type === 'binary' && (a.op === '+' || a.op === '-') && (name !== 'COUNTIF' || !(Math.abs(ask.value ?? 0) > 1e-6))) return undefined
  const equal = ask.op === '=' || ask.op === '<>'
  let values = a.type === 'binary' && COMPARES.has(a.op) ? `(${src[0]})` : src[0]
  if (kind !== ask.kind) {
    // (a text that reads as a number is one to a number asked for, but is none to `>5`, and is counted by `<>5`. Of more
    // than 15 digits it is one to the very same text alone.)
    if (kind !== 'text' || ask.kind !== 'number' || ask.op !== '=' || !PLAIN.test(ask.to) || /\d{16}/.test(ask.to.replace('.', ''))) return undefined
    values = `--${a.type === 'binary' ? `(${src[0]})` : src[0]}`
  } else if (kind !== 'number' && !equal) return undefined
  else if (ask.text !== undefined && !writtenAlike(a, ask.text, ask.op)) return undefined
  // the cells and the names in what is counted, each as it is written
  const read = [...new Set(tokenize(src[0]).flatMap((t) => (t.t === 'ref' || t.t === 'name' ? [src[0].slice(t.s, t.e)] : [])))]
  // (of constants alone nothing is worked out)
  if (!read.length) return undefined
  // (an error is not equal to anything)
  const not = ask.op === '<>'
  const fits = `${values}${ask.op}${ask.to}`
  const rows = read.map((x) => `ROWS(${x})`).join('*')
  if (name === 'COUNTIF') return `SUM(IFERROR(--(${fits}),${not ? '1+' : ''}0*${rows}))`
  // (`""`: of one value AVERAGE takes FALSE for a 0)
  const total = (test: string, of: string) => (name === 'SUMIF' ? `SUM(IF(${test},${of}))` : `AVERAGE(IF(${test},${of},""))`)
  // (a text or TRUE in a cell adds nothing to a sum, and one that is no longer in a cell may. And an average of one cell
  // is that, or says that there is none to take one of.)
  if (!cells) return kind === 'number' && (name === 'SUMIF' || size(a) !== undefined) ? total(`IFERROR(${fits},${rows}${not ? '>' : '='}0)`, src[0]) : undefined
  // (they take as many cells from there on as there are values)
  const as = cells.type === 'ref' || cells.type === 'name' ? size(cells) : undefined
  if (as === undefined || as !== size(a)) return undefined
  // Divided by TRUE. Where rows are deleted so that the ranges are no longer of one size, an error: one value would be
  // taken for all rows. (A column stays one; and cells that one number is made of may be fewer.)
  const ways = as.startsWith('0x') ? ['COLUMNS'] : /^\d+x[1-9]/.test(as) ? ['ROWS', 'COLUMNS'] : ['ROWS']
  const each = new Set(worked(a).flatMap((x) => (size(x) === as ? [JSON.stringify(x)] : [])))
  const alike = read.flatMap((x) => (each.has(JSON.stringify(parseFormula(x))) ? ways.map((f) => `(${f}(${x})=${f}(${src[2]}))`) : [`(ROWS(${x})>0)`]))
  const test = `IFERROR(${fits},${not ? 'TRUE' : 'FALSE'})/${alike.join('/')}`
  // (an empty cell is no 0 in an average)
  return total(name === 'SUMIF' ? test : `${test}*(1-ISBLANK(${src[2]}))`, src[2])
}
