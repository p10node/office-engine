/**
 * What Excel's grammar takes of a formula. Our parser reads more than Excel does, and a formula Excel cannot read makes
 * it repair the whole file. One gate on the way in (`asExcel`, then `excelFault`) and one on the way out
 * (`formulaForFile`). The rules are those of ECMA-376 part 1, 18.17, [MS-XLSX] and the documentation of the functions.
 */
import { countedCall } from './counted'
import { excelArity, MACRO_NAMES } from './excel-names'
import { FUNCTIONS } from './functions'
import { stripFnPrefix, tokenize, type Token } from './lexer'
import { INTERSECT, parseFormula, type Ast, type Callable } from './parser'
import { colIndex, isR1C1, quotePrefix, THIS_BOOK } from './refs'
import { withFunctionPrefixes } from './transform'
import { MAX_COL, MAX_ROW } from './types'
import { EXCEL_ARGS, EXCEL_CHARS, EXCEL_NEST, EXCEL_TEXT } from '../types'

/** functions whose arguments come in pairs: an odd count (1) or an even one (0) */
const PAIRS: Record<string, number> = { COUNTIFS: 0, IFS: 0, SUMIFS: 1, AVERAGEIFS: 1, MAXIFS: 1, MINIFS: 1, LET: 1, SORTBY: 1 }

/** whether a count of arguments leaves a pair half given (the order of SORTBY may be left out after a single array) */
const halfPair = (name: string, n: number) => PAIRS[name] !== undefined && n % 2 !== PAIRS[name] && !(name === 'SORTBY' && n === 2)

/**
 * The arguments that have to be cells: Excel takes no value, sum or array there. (Not here: AGGREGATE, and the criteria
 * of the database functions, where it opens a file with any of them.)
 */
export const RANGE_ARGS: Record<string, (i: number) => boolean> = {
  SUMIF: (i) => i === 0 || i === 2,
  AVERAGEIF: (i) => i === 0 || i === 2,
  COUNTIF: (i) => i === 0,
  COUNTBLANK: (i) => i === 0,
  COUNTIFS: (i) => i % 2 === 0,
  SUMIFS: (i) => i === 0 || i % 2 === 1,
  AVERAGEIFS: (i) => i === 0 || i % 2 === 1,
  MAXIFS: (i) => i === 0 || i % 2 === 1,
  MINIFS: (i) => i === 0 || i % 2 === 1,
  RANK: (i) => i === 1,
  'RANK.EQ': (i) => i === 1,
  'RANK.AVG': (i) => i === 1,
  SUBTOTAL: (i) => i > 0,
  OFFSET: (i) => i === 0,
  ROW: (i) => i === 0,
  COLUMN: (i) => i === 0,
  AREAS: (i) => i === 0,
  CELL: (i) => i === 1,
  ISFORMULA: (i) => i === 0,
  FORMULATEXT: (i) => i === 0,
  PHONETIC: (i) => i === 0,
  ANCHORARRAY: (i) => i === 0,
}
for (const name of 'DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP'.split(' ')) RANGE_ARGS[name] = (i) => i === 0

/**
 * The functions of Excel that may give cells (any that is not Excel's may, too). What IFERROR, IFNA, CHOOSECOLS,
 * CHOOSEROWS and EXPAND give is an array to Excel, also where it is the cells they were given.
 */
const GIVE_CELLS = new Set('_TRO_ALL _TRO_LEADING _TRO_TRAILING ANCHORARRAY CHOOSE DROP IF IFS INDEX INDIRECT LAMBDA LET OFFSET REDUCE SINGLE SWITCH TAKE TRIMRANGE XLOOKUP'.split(' '))

/** the largest number Excel takes, and the one closest to 0 (one below 2.2E-308 it reads as 0, down to this) */
const MAX_NUMBER = 9.99999999999999e307
const MIN_NUMBER = 1e-309

/** the errors the grammar has no word for: a cell shows them, a formula cannot say them */
const NO_CONSTANT = new Set(['#SPILL!', '#CALC!'])

/** what a formula is read with: the workbook's sheets, defined names and tables (lower case) */
export interface Book {
  sheets?: ReadonlySet<string>
  names?: { has(name: string): boolean }
  tables?: { has(name: string): boolean }
  /** the other workbooks it links to, by the number formulas give them */
  links?: { has(n: number): boolean }
  /** the names that can be called with their sheet before them (see `parseFormula`) */
  callable?: Callable
}

// ---------------------------------------------------------------- the signs as they are meant

/** signs of running text that stand for one of a formula, and spaces that are none of its own */
const SIGNS: Record<string, string> = {
  '\u2010': '-', '\u2011': '-', '\u2012': '-', '\u2013': '-', '\u2014': '-', '\u2015': '-', '\u2212': '-',
  '\u2265': '>=', '\u2264': '<=', '\u2260': '<>', '\u00d7': '*', '\u00f7': '/',
  '\u00a0': ' ', '\u2000': ' ', '\u2001': ' ', '\u2002': ' ', '\u2003': ' ', '\u2004': ' ', '\u2005': ' ', '\u2006': ' ', '\u2007': ' ', '\u2008': ' ', '\u2009': ' ', '\u200a': ' ', '\u202f': ' ', '\u205f': ' ', '\u3000': ' ',
  '\u200b': '', '\ufeff': '',
  // (as a Chinese or Japanese keyboard types them)
  '\uff08': '(', '\uff09': ')', '\uff0c': ',', '\uff1a': ':', '\uff1b': ';', '\uff0b': '+', '\uff0d': '-', '\uff0a': '*', '\uff0f': '/', '\uff1d': '=', '\uff1c': '<', '\uff1e': '>', '\uff06': '&', '\uff05': '%',
}

const RUN = /[\w.$\\\u00a1-\uffff]/
const ERROR_LITERAL = /#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!|SPILL!|CALC!)/iy
/** a sheet name Excel reads without quotes has nothing but these (`quoteSheet` asks more of one it writes) */
const UNQUOTED = /^[\p{L}\p{N}\p{M}_.]*$/u
/** “ ” „: a text of a formula between them */
const OPEN_DOUBLE = '\u201c\u201d\u201e'
const CLOSE_DOUBLE = '\u201d\u201c'

const END = String.raw`(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)`
/** a trimmed reference (`A1:.A10`, `A.:.A`): its sheet, its ends and its colon */
const TRIMMED = new RegExp(String.raw`((?:(?:'(?:''|[^'])*'|[\p{L}\p{N}_.]+)!)?)${END}(\.:\.|\.:|:\.)${END}(?![\p{L}\p{N}_.(!$])`, 'uy')
/** a range that is open at the end of its column (`A2:A`, as Google Sheets writes it) */
const OPEN_END = /(\$?)([A-Za-z]{1,3})(\$?)(\d+):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.(!$[:])/uy
const TRO: Record<string, string> = { '.:.': 'ALL', '.:': 'LEADING', ':.': 'TRAILING' }

const isRun = (ch: string | undefined) => ch !== undefined && RUN.test(ch) && !OPEN_DOUBLE.includes(ch) && ch !== '\u2018' && !(ch in SIGNS)

/** past the text in quotes `q` that starts at `i` (doubled quotes are one in it); the end when it does not close */
function quoted(s: string, i: number, q: string): number {
  for (let j = i + 1; j < s.length; j++) {
    if (s[j] !== q) continue
    if (s[j + 1] !== q) return j + 1
    j++
  }
  return s.length
}

/** past the brackets that open at `i` (`'` escapes the next character) */
function bracketed(s: string, i: number): number {
  let depth = 0
  for (let j = i; j < s.length; j++) {
    if (s[j] === "'") j++
    else if (s[j] === '[') depth++
    else if (s[j] === ']' && --depth === 0) return j + 1
  }
  return s.length
}

const isFunction = (name: string) => {
  const n = stripFnPrefix(name)
  return excelArity(n) !== undefined || Object.hasOwn(FUNCTIONS, n)
}

/**
 * The formula with what was meant written as Excel reads it: a long dash, "≥" or curly quotes of a document as the
 * plain signs, no space between a function and its bracket, quotes round a sheet name that needs them, a trimmed
 * reference as the function a file writes for it, an open end of a column as its last row. What stands in quotes or in
 * the brackets of a structured reference is never touched.
 */
export function plainSigns(f: string, book: Book = {}): string {
  let out = ''
  let i = 0
  const n = f.length
  const at = (re: RegExp) => {
    re.lastIndex = i
    return re.exec(f)
  }
  /** whether a name may start here (not in the middle of one, and no second part of a range) */
  const starts = () => i === 0 || !/[\p{L}\p{N}_.$!:]/u.test(f[i - 1])
  const plain = (c: string | undefined) => (c === undefined ? undefined : (SIGNS[c] ?? c))
  while (i < n) {
    const ch = f[i]
    let j = i + 1
    if (ch !== '"' && ch !== '#' && (starts() || f[i - 1] === '!')) {
      // (its sheet is a part of it: with one before it, it is no trimmed reference that starts here)
      const t = f[i - 1] === '!' ? null : at(TRIMMED)
      if (t) {
        out += `_xlfn._TRO_${TRO[t[3]]}(${t[1]}${t[2]}:${t[4]})`
        i += t[0].length
        continue
      }
      const o = at(OPEN_END)
      if (o && colIndex(o[2]) <= MAX_COL && colIndex(o[6]) <= MAX_COL && !book.names?.has(o[6].toLowerCase())) {
        out += `${o[0]}$${MAX_ROW + 1}`
        i += o[0].length
        continue
      }
    }
    if (ch === '"' || ch === "'") {
      j = quoted(f, i, ch)
      // (what follows the name of a sheet is of the sheet: not looked at as the start of a reference)
      if (ch === "'" && f[j] === '!') j++
    } else if (ch === '[' && !/^\[\d+\][\w.\u00a1-\uffff]+(?::[\w.\u00a1-\uffff]+)?!/.test(f.slice(i))) j = bracketed(f, i)
    else if (ch === '#') {
      if (at(ERROR_LITERAL)) j = ERROR_LITERAL.lastIndex
    } else if (OPEN_DOUBLE.includes(ch)) {
      let k = i + 1
      while (k < n && !CLOSE_DOUBLE.includes(f[k])) k++
      if (k < n) {
        // (a straight quote inside is one of the text, written twice)
        out += `"${f.slice(i + 1, k).replace(/""?/g, '""')}"`
        i = k + 1
        continue
      }
    } else if (ch === '\u2018') {
      const k = f.indexOf('\u2019!', i + 1)
      if (k > 0) {
        out += `'${f.slice(i + 1, k).replace(/'/g, "''")}'`
        i = k + 1
        continue
      }
    } else if (ch === '[' || RUN.test(ch)) {
      // a sheet (or First:Last, or one of another workbook) before "!": its name is taken whole, signs and all
      const prefix = at(/(?:\[\d+\])?[\w.$\\\u00a1-\uffff]+(?::[\w.$\\\u00a1-\uffff]+)?!/y)
      if (prefix) {
        const sheet = prefix[0].slice(0, -1)
        const parts = sheet.replace(/^\[\d+\]/, '').split(':')
        if (parts.every((p) => UNQUOTED.test(p))) {
          // (`2026!A1`: no reference our tokenizer reads without quotes; the other names that need them get them there)
          out += /^\d/.test(parts[0]) && f[i - 1] !== '!' ? `${quotePrefix(sheet)}!` : prefix[0]
          i += prefix[0].length
          continue
        }
        // ("=A1–Sheet2!B1": a sum with a sheet after it, not a sheet of that name)
        const sum = !!book.sheets && !parts.some((p) => book.sheets!.has(p.toLowerCase())) && [...sheet].some((c, k) => c in SIGNS && book.sheets!.has(sheet.slice(k + 1).toLowerCase()))
        if (!sum) {
          out += `'${sheet}'!`
          i += prefix[0].length
          continue
        }
      }
      if (ch in SIGNS) {
        out += SIGNS[ch]
        i++
        continue
      }
      if (ch !== '[') {
        while (isRun(f[j])) j++
        const word = f.slice(i, j)
        let k = j
        while (k < n && (/\s/.test(f[k]) || SIGNS[f[k]] === '')) k++
        if (k > j && plain(f[k]) === '(' && isFunction(word)) {
          out += word
          i = k
          continue
        }
      }
    } else if (ch in SIGNS) {
      out += SIGNS[ch]
      i++
      continue
    }
    out += f.slice(i, j)
    i = j
  }
  return out
}

// ---------------------------------------------------------------- calls, and the names of LET and LAMBDA

interface Read {
  toks: Token[]
  close: Int32Array
}
/** the formula read last: what mends one, checks it and writes it asks for the same text, one after the other */
let last: { f: string; read: Read | undefined } | undefined

/** the tokens without white space, and for each `(` or `{` the place of what closes it (not to be changed) */
function read(f: string): Read | undefined {
  if (last?.f !== f) last = { f, read: readNow(f) }
  return last.read
}

function readNow(f: string): Read | undefined {
  let toks: Token[]
  try {
    toks = tokenize(f).filter((t) => t.t !== 'ws')
  } catch {
    return undefined
  }
  const close = new Int32Array(toks.length).fill(-1)
  const open: number[] = []
  toks.forEach((t, i) => {
    if (t.t !== 'punc') return
    if (t.v === '(' || t.v === '{') open.push(i)
    else if ((t.v === ')' || t.v === '}') && open.length) close[open.pop()!] = i
  })
  return { toks, close }
}

/** the arguments of the call whose name is token `i`: [first, past the last) of each */
function argsOf(toks: Token[], close: Int32Array, i: number): [number, number][] | undefined {
  const end = close[i + 1] ?? -1
  if (end < 0) return undefined
  if (end === i + 2) return []
  const out: [number, number][] = []
  let from = i + 2
  for (let k = from; k <= end; k++) {
    const t = toks[k]
    if (k === end || (t.t === 'punc' && t.v === ',')) {
      out.push([from, k])
      from = k + 1
    } else if (t.t === 'punc' && close[k] > k) k = close[k]
  }
  return out
}

function splice(f: string, edits: Map<Token, string>): string {
  let out = ''
  let pos = 0
  for (const [t, now] of [...edits].sort((a, b) => a[0].s - b[0].s)) {
    out += f.slice(pos, t.s) + now
    pos = t.e
  }
  return out + f.slice(pos)
}

/** a name of LET / LAMBDA without what a file puts around it (lower case) */
const bare = (name: string) => name.replace(/^\[|\]$/g, '').trim().replace(/^_xl(?:pm|op)\./i, '').toLowerCase()

/**
 * A name of LET or a parameter of LAMBDA that is the address of a cell ("x1", "qty1") is none Excel takes: it gets a
 * "_" after it, everywhere it stands for the name.
 */
export function renameCellNames(f: string): string {
  if (!/\b(?:LET|LAMBDA)\s*\(/i.test(f)) return f
  const r = read(f)
  if (!r) return f
  const { toks, close } = r
  const src = (t: Token) => f.slice(t.s, t.e)
  const edits = new Map<Token, string>()
  const taken = new Set(toks.map((t) => src(t).toLowerCase()))
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.t !== 'func' || (t.v !== 'LET' && t.v !== 'LAMBDA')) continue
    const args = argsOf(toks, close, i)
    if (!args) continue
    args.forEach(([from, to], a) => {
      if (a === args.length - 1 || (t.v === 'LET' && a % 2) || to !== from + 1) return
      const name = toks[from]
      if (name.t !== 'ref' || name.ref.kind !== 'cell' || !/^[A-Za-z]+\d+$/.test(src(name))) return
      const word = src(name).toLowerCase()
      let now = `${src(name)}_`
      while (taken.has(now.toLowerCase())) now += '_'
      const scope = toks.slice(t.v === 'LET' ? args[a + 1][1] : to, close[i + 1])
      // ("x1:B9" may mean the name or the cell: not decided here, and Excel takes no such name)
      if (scope.some((x) => x.t === 'ref' && x.ref.kind !== 'cell' && !x.ref.sheet && src(x).toLowerCase().split(':').includes(word))) return
      taken.add(now.toLowerCase())
      edits.set(name, now)
      // (a value of LET is read before its name is one: there the address still means the cell)
      for (const x of scope) {
        if (!edits.has(x) && ((x.t === 'ref' && !x.ref.sheet && src(x).toLowerCase() === word) || (x.t === 'func' && src(x).toLowerCase() === word))) edits.set(x, now)
      }
    })
  }
  return edits.size ? splice(f, edits) : f
}

// ---------------------------------------------------------------- names that stand alone

/**
 * The names of `f` that stand alone and that nothing in the formula says the meaning of, with whether each is an
 * argument of a call: of a function (LET too), a LAMBDA, a name of a sheet.
 */
function bareNames(f: string): { t: Token & { t: 'name' }; argument: boolean }[] {
  const out: { t: Token & { t: 'name' }; argument: boolean }[] = []
  const toks = read(f)?.toks ?? []
  // for each bracket that is open, whether it holds the arguments of a call
  const calls: boolean[] = []
  const is = (i: number, v: string) => toks[i]?.t === 'punc' && (toks[i] as { v: string }).v === v
  toks.forEach((t, i) => {
    if (t.t === 'punc') {
      const before = toks[i - 1]
      if (t.v === '(') calls.push(!!before && (before.t === 'func' || (before.t === 'name' && before.sheet !== undefined) || is(i - 1, ')')))
      else if (t.v === '{') calls.push(false)
      else if (t.v === ')' || t.v === '}') calls.pop()
      return
    }
    if (t.t !== 'name' || t.sheet !== undefined || /^_xl/i.test(f.slice(t.s, t.e))) return
    // (in brackets of its own it is still the argument)
    let [a, b, depth] = [i - 1, i + 1, calls.length - 1]
    while (depth >= 0 && !calls[depth] && is(a, '(') && is(b, ')')) [a, b, depth] = [a - 1, b + 1, depth - 1]
    out.push({ t, argument: !!calls[depth] && (is(a, '(') || is(a, ',')) && (is(b, ')') || is(b, ',')) })
  })
  return out
}

/** the names LET and LAMBDA give in `f` (lower case) */
function givenNames(f: string): Set<string> {
  const params = new Set<string>()
  if (/\b(?:LET|LAMBDA)\s*\(/i.test(f)) callFaults(f, () => {}, params)
  return params
}

/** a function that stands where a value goes in capitals, as a call of it: `BYROW(B2:C4,sum)` */
export function capitalFunctions(f: string, book: Book | undefined): string {
  if (!/[(,]\s*[A-Za-z][A-Za-z\d.]*\s*[),]/.test(f)) return f
  const edits = new Map<Token, string>()
  let params: Set<string> | undefined
  for (const { t, argument } of bareNames(f)) {
    const [low, up] = [t.v.toLowerCase(), t.v.toUpperCase()]
    if (!argument || up === t.v || !excelArity(up) || book?.names?.has(low) || book?.tables?.has(low)) continue
    if (!(params ??= givenNames(f)).has(low)) edits.set(t, up)
  }
  return edits.size ? splice(f, edits) : f
}

/**
 * The names of a formula as a file says what each is (`withFunctionPrefixes` leaves them as they are typed): `Stock[]`
 * for a table, `_xleta.SUM` for a function that is an argument. Excel takes either without its mark for a defined name,
 * and shows #NAME? when it is none.
 */
function markedNames(f: string, book: Book): string {
  const edits = new Map<Token, string>()
  for (const { t, argument } of bareNames(f)) {
    const now = marked(t.v, argument, book)
    if (now !== undefined) edits.set(t, now)
  }
  return edits.size ? splice(f, edits) : f
}

function marked(written: string, argument: boolean, book: Book): string | undefined {
  const open = written.indexOf('[')
  if (open === 0 || (open > 0 && written.slice(open) !== '[]')) return undefined
  const name = open < 0 ? written : written.slice(0, open)
  const low = name.toLowerCase()
  // (a table that is no more)
  if (open > 0) return book.tables && !book.tables.has(low) ? name : undefined
  if (book.names?.has(low)) return undefined
  if (book.tables?.has(low)) return `${name}[]`
  return argument && excelArity(name.toUpperCase()) ? `_xleta.${name}` : undefined
}

// ---------------------------------------------------------------- what Excel does not take and has a way to say

/** the argument other programs let one leave out of these, and Excel does not */
const DEFAULTS: Record<string, string> = { ROUND: ',0', ROUNDUP: ',0', ROUNDDOWN: ',0', CEILING: ',1', FLOOR: ',1' }

/** the names a formula has that are not called where they stand, in capitals: one may be a function of its own (`LET(round,LAMBDA(x,x*2),round(5))`) */
const ownNames = (toks: Token[]) => new Set(toks.flatMap((t) => (t.t === 'name' ? [t.v.toUpperCase()] : [])))

/** `f` with the arguments `defaults` has for a call that gives one only */
function withDefaults(f: string, defaults: Record<string, string>): string {
  const r = f.includes('(') ? read(f) : undefined
  const edits = new Map<Token, string>()
  const own = r && ownNames(r.toks)
  r?.toks.forEach((t, i) => {
    if (t.t !== 'func' || !Object.hasOwn(defaults, t.v) || own!.has(t.v) || argsOf(r.toks, r.close, i)?.length !== 1) return
    const end = r.toks[r.close[i + 1]]
    edits.set(end, defaults[t.v] + ')')
  })
  return edits.size ? splice(f, edits) : f
}

/** the operators a text joined from two goes beside without brackets of its own */
const LOOSE = new Set(['&', '=', '<>', '<', '>', '<=', '>='])

/** `f` with a text too long for a formula of Excel as several joined: `"…"&"…"`. (One in an array stays: nothing is joined there.) */
function inParts(f: string): string {
  const r = f.length > EXCEL_TEXT ? read(f) : undefined
  if (!r) return f
  const edits = new Map<Token, string>()
  const tight = (t: Token | undefined) => t?.t === 'op' && !LOOSE.has(t.v)
  let past = -1
  r.toks.forEach((t, i) => {
    if (t.t === 'punc' && t.v === '{') past = Math.max(past, r.close[i])
    if (t.t !== 'str' || t.e - t.s - 2 <= EXCEL_TEXT || i < past) return
    const text = f.slice(t.s + 1, t.e - 1)
    // (a doubled quote, and a character of two units, stay whole)
    const most = /["\ud800-\udfff]/.test(text) ? EXCEL_TEXT >> 1 : EXCEL_TEXT
    const parts = text.match(new RegExp(`(?:""|[\\ud800-\\udbff][\\udc00-\\udfff]|[^"]){1,${most}}`, 'g'))!
    const joined = parts.map((p) => `"${p}"`).join('&')
    edits.set(t, tight(r.toks[i - 1]) || tight(r.toks[i + 1]) ? `(${joined})` : joined)
  })
  return edits.size ? splice(f, edits) : f
}

/** `f` with a COUNTIF, SUMIF or AVERAGEIF over values that are worked out first as a formula that Excel has (see `countedCall`) */
function counted(f: string, book?: Book): string {
  // (from the last call on: one inside another is written first)
  for (let i = read(f)?.toks.length ?? 0; i-- > 0 && f.length < EXCEL_CHARS; ) {
    const { toks, close } = read(f)!
    const t = toks[i]
    if (t?.t !== 'func' || (t.v !== 'COUNTIF' && t.v !== 'SUMIF' && t.v !== 'AVERAGEIF') || ownNames(toks).has(t.v)) continue
    const args = argsOf(toks, close, i)
    if (!args?.length || args.some(([from, to]) => from === to)) continue
    const src = args.map(([from, to]) => f.slice(toks[from].s, toks[to - 1].e))
    let asts: Ast[]
    try {
      asts = src.map((s) => parseFormula(s, undefined, book?.callable))
    } catch {
      continue
    }
    // (cells themselves are of no known kind, and stay. `IF(A1:A9>5,"yes","no")` is none: Excel takes it, as it may give cells, and has #VALUE!)
    const now = countedCall(t.v, asts, src)
    if (now === undefined) continue
    f = f.slice(0, t.s) + now + f.slice(toks[close[i + 1]].e)
  }
  return f
}

/** a formula that says what Excel has no word for, or takes in another way only, as it takes it */
function said(f: string, book?: Book): string {
  let out = inParts(f)
  if (/\b(?:ROUND(?:UP|DOWN)?|CEILING|FLOOR)\s*\(/i.test(out)) out = withDefaults(out, DEFAULTS)
  if (/\b(?:COUNT|SUM|AVERAGE)IF\s*\(/i.test(out)) out = counted(out, book)
  // (not where it would be over a limit of Excel then)
  return out === f || (out.length < EXCEL_CHARS && functionsDeep(out) <= EXCEL_NEST) ? out : f
}

/** how many functions of `f` are inside one another, also where it is nested too deep to be read */
export function functionsDeep(f: string): number {
  const open: boolean[] = []
  let deep = 0
  let most = 0
  let called = false
  for (const t of tokenize(f)) {
    if (t.t === 'punc' && t.v === '(') {
      open.push(called)
      if (called) most = Math.max(most, ++deep)
    } else if (t.t === 'punc' && t.v === ')' && open.pop()) deep--
    called = t.t === 'func'
  }
  return most
}

/** a formula that reads, as it is taken from typing: what was meant, written as Excel reads it (`plainSigns` comes before) */
export const asMeant = (f: string, book?: Book): string => said(capitalFunctions(renameCellNames(f), book), book)

/** `asMeant`, of a formula as typed */
export const asExcel = (f: string, book?: Book): string => asMeant(plainSigns(f, book), book)

// ---------------------------------------------------------------- what cannot be a formula of Excel

export type ExcelFault =
  /**
   * too few or too many arguments, a value where a function takes cells, a name of LET / LAMBDA used twice or none at
   * all, nothing to calculate, "C" or "R" taken for a name (they mean a column and a row)
   */
  | { kind: 'few' | 'many' | 'range' | 'twice' | 'noName' | 'empty' | 'rc'; name: string }
  /** an error no formula can say, a workbook there is no link to */
  | { kind: 'error' | 'link'; name: string }
  /** a number larger than Excel takes, or closer to 0; a `#` after what gives no cells */
  | { kind: 'big' | 'small' | 'spill'; name?: undefined }
  /** no formula of Excel's grammar: there is nothing to say of it but that */
  | { kind: 'grammar'; name?: undefined }

/** the faults a function that Excel does not know would not have: written so, the formula stays in the file */
const OF_ARGS = new Set<ExcelFault['kind']>(['few', 'many', 'range', 'spill'])

/** what an argument that has to be cells may not be */
const VALUES = new Set<Ast['type']>(['num', 'str', 'bool', 'array', 'unary', 'percent', 'binary'])

const isValue = (a: Ast): boolean =>
  VALUES.has(a.type) ||
  // (a reference that was deleted is the one error that stands for cells)
  (a.type === 'err' && a.code !== '#REF!') ||
  (a.type === 'call' && a.name !== INTERSECT && excelArity(a.name) !== undefined && !GIVE_CELLS.has(a.name))

/** the faults of the calls of a formula; `params`: gets the names LET and LAMBDA give (lower case) */
function callFaults(f: string, each: (t: Token & { t: 'func' }, fault: 'few' | 'many' | 'range' | 'twice' | 'noName' | 'empty') => void, params?: Set<string>): void {
  const r = read(f)
  if (!r) return
  const { toks, close } = r
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    // (what a file marks as a function of no program takes what it takes)
    if (t.t !== 'func' || /^__?xludf\./i.test(f.slice(t.s, t.e))) continue
    const count = excelArity(t.v)
    const args = count && argsOf(toks, close, i)
    if (!args) continue
    if (args.length < count[0]) each(t, 'few')
    // (more than any function takes is said by the limits of a formula)
    else if (args.length > count[1] && count[1] < 255) each(t, 'many')
    else if (halfPair(t.v, args.length)) each(t, 'few')
    else if (t.v === 'LET' || t.v === 'LAMBDA') {
      const seen = new Set<string>()
      for (let a = 0; a < args.length - 1; a += t.v === 'LET' ? 2 : 1) {
        const [from, to] = args[a]
        const name = toks[from]
        if (to !== from + 1 || name.t !== 'name' || name.sheet !== undefined) each(t, 'noName')
        else if (seen.has(bare(name.v))) each(t, 'twice')
        else seen.add(bare(name.v))
      }
      seen.forEach((name) => params?.add(name))
      const [from, to] = args[args.length - 1]
      if (from === to) each(t, 'empty')
    } else {
      const cells = RANGE_ARGS[t.v]
      const bad =
        cells &&
        args.some(([from, to], a) => {
          if (!cells(a)) return false
          // (left empty between its commas it is a value, too)
          if (from === to) return true
          try {
            return isValue(parseFormula(f.slice(toks[from].s, toks[to - 1].e)))
          } catch {
            return false
          }
        })
      if (bad) each(t, 'range')
    }
  }
}

/** what keeps a number, as it is written, from being one Excel reads */
function numberFault(text: string): ExcelFault | undefined {
  const n = Number(text)
  if (n > MAX_NUMBER) return { kind: 'big' }
  if (n >= MIN_NUMBER) return undefined
  const [, digits, power = '0'] = /^([^e]*)(?:e(.*))?$/i.exec(text)!
  // (1E-400 is none of ours either: it is read as 0)
  if (/[1-9]/.test(digits)) return { kind: 'small' }
  // (nor does Excel read every 0: not 0E-400 and 0E400)
  const last = Number(power) - (digits.split('.')[1]?.length ?? 0)
  return Math.abs(last) > 308 ? { kind: 'grammar' } : undefined
}

/** a name of these holds a sign no name of Excel does */
const NO_NAME = /^[.\d]|\$|[\p{Sm}\p{Pd}\p{Pi}\p{Pf}\p{Ps}\p{Pe}\p{Zs}\u2018\u201a\u201e\u2026\u3001\u3002\uff01\uff0c\uff1a\uff1b\uff1f]/u

/** whether the tree is one of Excel's grammar: what a colon, a space or a comma in brackets join are cells */
function grammar(a: Ast, book: Book, params: Set<string>): ExcelFault | undefined {
  const first = (list: Ast[], not?: (x: Ast) => boolean): ExcelFault | undefined => {
    for (const x of list) {
      const fault = not?.(x) ? ({ kind: 'grammar' } as const) : grammar(x, book, params)
      if (fault) return fault
    }
    return undefined
  }
  const linked = (sheet: string | undefined): ExcelFault | undefined => {
    const at = book.links && sheet ? sheet.indexOf('[') : -1
    if (at < 0 || sheet!.startsWith(THIS_BOOK)) return undefined
    const n = /^\[(\d+)\]/.exec(sheet!)
    // (`'C:\Data\[Book.xlsx]Sheet1'!A1`: a file gives a link a number, and has the path elsewhere)
    return n && book.links!.has(Number(n[1])) ? undefined : { kind: 'link', name: sheet!.slice(at, sheet!.indexOf(']') + 1) }
  }
  const named = (name: string): ExcelFault | undefined => {
    const open = name.indexOf('[')
    // (`RC[-1]`: no column of a table, which cannot be called RC)
    if (open > 0 && isR1C1(name.slice(0, open))) return { kind: 'rc', name: name.toUpperCase() }
    if (open >= 0 || book.names?.has(name.toLowerCase()) || params.has(bare(name))) return undefined
    if (isR1C1(name)) return { kind: 'rc', name: name.toUpperCase() }
    return NO_NAME.test(name) ? { kind: 'grammar' } : undefined
  }
  switch (a.type) {
    case 'ref':
      return linked(a.ref.sheet)
    case 'name':
      return linked(a.sheet) ?? named(a.name)
    case 'unary':
    case 'percent':
      return grammar(a.arg, book, params)
    case 'binary':
      return first([a.left, a.right])
    case 'range':
      return first([a.left, a.right], isValue)
    case 'union':
      return first(a.items, isValue)
    case 'invoke':
      return first([a.fn], (x) => VALUES.has(x.type)) ?? first(a.args)
    case 'call':
      if (a.name === INTERSECT) return first(a.args, isValue)
      if (a.name === 'ANCHORARRAY' && a.args.some(isValue)) return { kind: 'spill' }
      return named(a.name) ?? first(a.args)
    default:
      return undefined
  }
}

/** an error of those, or a number with an exponent or with hundreds of digits: most formulas have none */
const MAY_NOT_BE = /#(?:SPILL|CALC)!|\d\.?E[+-]?\d|[\d.]{300}/i
/** what of the constants of a formula Excel does not take, those of its arrays too */
function constantFault(f: string): ExcelFault | undefined {
  if (!MAY_NOT_BE.test(f)) return undefined
  for (const t of read(f)?.toks ?? []) {
    if (t.t === 'err' && NO_CONSTANT.has(t.v)) return { kind: 'error', name: t.v }
    const fault = t.t === 'num' ? numberFault(f.slice(t.s, t.e)) : undefined
    if (fault) return fault
  }
  return undefined
}

/** what keeps a formula that parses from being one of Excel (`f` without "=", as `asExcel` gives it) */
export function excelFault(f: string, book: Book = {}): ExcelFault | undefined {
  let fault: ExcelFault | undefined
  const params = new Set<string>()
  callFaults(f, (t, kind) => (fault ??= { kind, name: t.v }), params)
  fault ??= constantFault(f)
  if (fault) return fault
  try {
    return grammar(parseFormula(f, undefined, book.callable), book, params)
  } catch {
    return undefined
  }
}

// ---------------------------------------------------------------- the way out

/** "-5:00", "+7:00" with a sign: an offset or a time, never meant as rows */
export const SIGNED_TIME = /^[+-]\s*\d{1,4}:[0-5]\d(?::[0-5]\d(?:\.\d+)?)?$/

/**
 * A command of Excel's old macros (`SPLIT`, `EVALUATE`), or a function with arguments Excel does not take, written as a
 * function of no program (`_xludf.`), which Excel opens and shows as #NAME?. Any other name it does not have stays: it
 * may be a function of an add-in, which has it on the writer's computer, and else it is #NAME? as it is.
 */
export function xludf(f: string, book: Book = {}): string {
  if (!f.includes('(')) return f
  const r = read(f)
  if (!r) return f
  const params = new Set<string>()
  const edits = new Map<number, Token>()
  callFaults(
    f,
    (t, kind) => {
      if (OF_ARGS.has(kind)) edits.set(t.s, t)
    },
    params,
  )
  for (const t of r.toks) {
    if (t.t !== 'func') continue
    const src = f.slice(t.s, t.e)
    // (C and R are no names of a function either way: `excelFault` says so)
    if (src.startsWith('_') || excelArity(t.v) || /^[cr]$/i.test(src) || book.names?.has(src.toLowerCase()) || params.has(src.toLowerCase())) continue
    if (MACRO_NAMES.has(t.v)) edits.set(t.s, t)
  }
  return edits.size ? splice(f, new Map([...edits.values()].map((t) => [t, `_xludf.${f.slice(t.s, t.e).replace(/^(?:_xlfn\.|_xlws\.)+/i, '')}`]))) : f
}

/**
 * The row of an address, up to the last one of a sheet in any case. Formulas that differ in such rows only are right or
 * wrong alike, and the rows of a column are full of them. (`YTD2024` is past the last column: a name, or a table.)
 */
const ROW = /(?<![\w.])(\$?(?:[A-Z]{1,2}|[A-W][A-Z]{2}|X[A-E][A-Z]|XF[A-D])\$?)[1-9]\d{0,5}(?![\w.(!])/g
/**
 * The shapes of formulas that needed nothing, in a workbook that gives them no names to lean on; what is still asked of
 * each workbook: the names that stand alone in it (see `marked`), and the workbooks it takes to be linked.
 */
const right = new Map<string, { names: [string, boolean][]; links: number[] }>()

/**
 * The formula as a file holds it (`withFunctionPrefixes`, `markedNames`), made one Excel reads where it came from elsewhere (a file of
 * another program, an older version, a room). `text`: nothing Excel would take is left of it, and the cell is written
 * as that text.
 */
export function formulaForFile(f: string, book: Book = {}, table?: string): { f: string } | { text: string } {
  // (longer than Excel takes anyway: not gone through)
  if (f.length > EXCEL_CHARS) return { f: markedNames(withFunctionPrefixes(f, table, book.names), book) }
  const shape = f.replace(ROW, '$11')
  const known = right.get(shape)
  if (known && (!known.links.length || !book.links || known.links.every((n) => book.links!.has(n)))) {
    const out = withFunctionPrefixes(f, table, book.names)
    return { f: known.names.some(([name, argument]) => marked(name, argument, book) !== undefined) ? markedNames(out, book) : out }
  }
  // (names of the workbook only excuse a formula: one that is right without them is right in every workbook)
  if (asExcel(f) === f) {
    const out = withFunctionPrefixes(f, table, book.names)
    const links = new Set<number>()
    if (!known && xludf(out) === out && !excelFault(out, { links: { has: (n) => !!links.add(n) } })) {
      if (right.size >= 2000) right.clear()
      right.set(shape, { names: bareNames(out).map(({ t, argument }) => [t.v, argument]), links: [...links] })
      return formulaForFile(f, book, table)
    }
  }
  const out = xludf(withFunctionPrefixes(asExcel(f, book), table, book.names), book)
  const fault = excelFault(out, book)
  // (a workbook said by its name, in a file of another program: what Excel makes of it is not known, and it stays)
  if (!fault || OF_ARGS.has(fault.kind) || (fault.kind === 'link' && !/^\[\d+\]$/.test(fault.name))) return { f: markedNames(out, book) }
  return { text: SIGNED_TIME.test(f) ? f : `=${f}` }
}

/** the argument LibreOffice leaves out and Excel needs, as LibreOffice writes it into a workbook of its own */
const LEFT_OUT: Record<string, string> = { ...DEFAULTS, IF: ',TRUE()' }

/**
 * The commas between cells taken before the signs around them, as Excel does and our parser does not: `(A2,A2+1)`, which
 * Excel opens, becomes `((A2,A2)+1)`, and what is next to a comma can be judged. Undefined when a sign is next to one.
 */
function commasFirst(f: string): string | undefined {
  const r = read(f)
  if (!r) return f
  const { toks, close } = r
  const puts: [at: number, sign: '(' | ')'][] = []
  for (let i = 0; i < toks.length; i++) {
    const open = toks[i]
    const before = toks[i - 1]
    if (open.t !== 'punc' || open.v !== '(' || close[i] < 0 || before?.t === 'func' || (before?.t === 'punc' && before.v === ')')) continue
    let from = i + 1
    let commas = false
    for (let j = from; j <= close[i]; j++) {
      const t = toks[j]
      if (t.t === 'punc' && t.v === ',') commas = true
      if (j < close[i] && t.t !== 'op') {
        if (close[j] > j) j = close[j]
        continue
      }
      // (a part between two signs)
      if (commas) {
        const [first, last] = [toks[from], toks[j - 1]]
        if ([first, last].some((x) => x.t === 'punc' && x.v === ',')) return undefined
        puts.push([first.s, '('], [last.e, ')'])
      }
      from = j + 1
      commas = false
    }
  }
  let out = ''
  let pos = 0
  for (const [at, sign] of puts.sort((x, y) => x[0] - y[0])) {
    out += f.slice(pos, at) + sign
    pos = at
  }
  return out + f.slice(pos)
}

/** whether a call has more arguments, or is deeper in others, than Excel takes in a file (one level more than in typing) */
function overLimits(f: string): boolean {
  // (that many calls take twice as many characters, and the arguments too)
  const r = f.length > 2 * EXCEL_NEST ? read(f) : undefined
  const open: number[] = []
  return !!r?.toks.some((t, i) => {
    if (t.t !== 'func') return false
    while (open.length && open[open.length - 1] < i) open.pop()
    return open.push(r.close[i + 1]) > EXCEL_NEST + 1 || (argsOf(r.toks, r.close, i)?.length ?? 0) > EXCEL_ARGS
  })
}

/**
 * A formula of another program (ODS) as a file of Excel holds it: with the arguments it leaves out given, and what Excel
 * does not have marked. Undefined when it is still none of Excel (`(A2,3)`, a constant among cells; 256
 * arguments): in a file it makes Excel repair all of it.
 */
export function foreignFormula(f: string): string | undefined {
  // (a function that is an argument, `BYROW(B2:C4,_xleta.SUM)`, keeps its mark: a sheet holds it without, a file does not)
  const marks = new Set(Array.from(f.matchAll(/\b_xleta\.([\w.]+)/gi), (m) => m[1].toLowerCase()))
  const out = xludf(withDefaults(inParts(withFunctionPrefixes(f, undefined, marks)), LEFT_OUT))
  // (in brackets: a name may stand for cells joined by commas without any)
  const joined = commasFirst(`(${out})`)
  const fault = joined === undefined ? { kind: 'grammar' as const } : excelFault(joined)
  return (fault && !OF_ARGS.has(fault.kind)) || overLimits(out) ? undefined : out
}

/**
 * The formula of a validation as a file holds it: Excel takes no structured reference there, so a table or a column of
 * one is read through INDIRECT, which goes on growing with the table.
 */
export function ruleForFile(f: string, tables: readonly string[], book: Book = {}): string {
  const g = asExcel(f, book)
  const r = read(g)
  const names = new Set(tables.map((n) => n.toLowerCase()))
  const edits = new Map<Token, string>()
  for (const t of r?.toks ?? []) {
    if (t.t !== 'name' || t.sheet !== undefined) continue
    const table = t.v.slice(0, t.v.indexOf('[') < 0 ? undefined : t.v.indexOf('[')).toLowerCase()
    if (names.has(table)) edits.set(t, `INDIRECT("${g.slice(t.s, t.e).replace(/"/g, '""')}")`)
  }
  return xludf(edits.size ? splice(g, edits) : g, book)
}
