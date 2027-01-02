/**
 * The results of fields that only the pages know (#773, #321): `= { PAGE } - 1`, `IF { PAGE } > 1 …`, `STYLEREF`,
 * `SECTION`. One evaluator for the PDF layout and for the view. An instruction is that of the file with each field
 * nested in it between `OPEN` and `CLOSE`; the style a `STYLEREF` names is its id after `STYLE` (`resolveStyles`).
 * Anything not known in full keeps the result the file has. The instruction is of a stranger's file: nothing of it is
 * run, and its length and depth are bounded.
 */
import { fixedDecimal } from '../xlsx/numfmt'
import { numFormat, pageNumber } from './sections'
import type { Block, Inline, Paragraph } from './types'

export const OPEN = '\u0001'
export const CLOSE = '\u0002'
const STYLE = '\u0003'
export const MAX_CODE = 1000
const MAX_DEPTH = 8
/** what a STYLEREF shows of a paragraph at most */
const MAX_TEXT = 255

/** a paragraph a STYLEREF can show */
export interface Styled {
  text: string
  /** its list number without a trailing period (none: not numbered, or a bullet) */
  num?: string
  /** its list level */
  level?: number
}

/** what is known where a field is shown */
export interface PageAt {
  page: number
  /** the section's format of page numbers */
  fmt?: string
  pages: number
  sectionPages: number
  /** the section's number, from 1 */
  section: number
  /** the paragraph of style `id` this page's header shows (`last`: the last on the page); absent: not known here */
  styled?(id: string, last: boolean): Styled | undefined
}

type Count = 'PAGE' | 'NUMPAGES' | 'SECTIONPAGES' | 'SECTION'
type Expr = number | Node | { op: '+' | '-' | '*' | '/' | 'neg'; a: Expr; b?: Expr }
type Parts = (string | Node)[]
type Node =
  | { f: Count; fmt?: string; pic?: string }
  | { f: '='; e: Expr; fmt?: string; pic?: string }
  | { f: 'IF'; a: Parts; cmp: string; b: Parts; yes: Parts; no: Parts }
  | { f: 'STYLEREF'; id: string; last: boolean; num?: 'n' | 'r' | 'w'; to?: 'upper' | 'lower' }

type Token = { k: 'str'; parts: (string | { code: string })[] } | { k: 'word' | 'op' | 'sw'; v: string } | { k: 'field'; code: string }

/** where the field opened at `i` ends */
function closeOf(code: string, i: number): number {
  for (let depth = 0; i < code.length; i++) {
    if (code[i] === OPEN) depth++
    else if (code[i] === CLOSE && !--depth) return i
  }
  return -1
}

const QUOTES = '"\u201c\u201d'

function tokens(code: string): Token[] | undefined {
  const out: Token[] = []
  for (let i = 0; i < code.length; ) {
    const c = code[i]
    if (/\s/.test(c)) i++
    else if (c === OPEN) {
      const end = closeOf(code, i)
      if (end < 0) return
      out.push({ k: 'field', code: code.slice(i + 1, end) })
      i = end + 1
    } else if (QUOTES.includes(c)) {
      const parts: (string | { code: string })[] = []
      let text = ''
      for (i++; i < code.length && !QUOTES.includes(code[i]); i++) {
        if (code[i] === OPEN) {
          const end = closeOf(code, i)
          if (end < 0) return
          parts.push(text, { code: code.slice(i + 1, end) })
          text = ''
          i = end
        } else text += code[i] === '\\' && i + 1 < code.length ? code[++i] : code[i]
      }
      if (i >= code.length) return
      parts.push(text)
      out.push({ k: 'str', parts })
      i++
    } else if (c === '\\') {
      if (i + 1 >= code.length) return
      out.push({ k: 'sw', v: code[i + 1].toLowerCase() })
      i += 2
    } else {
      const op = /^(<>|<=|>=|[=<>+\-*/()])/.exec(code.slice(i, i + 2))?.[0]
      const v = op ?? /^[^\s=<>+\-*/()\\\u0001\u0002"\u201c\u201d]+/.exec(code.slice(i))?.[0]
      if (!v) return
      out.push({ k: op ? 'op' : 'word', v })
      i += v.length
    }
  }
  return out
}

/** `\* roman` and the other number formats; MERGEFORMAT and CHARFORMAT change nothing */
const FORMATS = /^(arabic|arabicdash|roman|alphabetic|cardtext|ordtext|ordinal)$/i
const KEPT = /^(mergeformat|charformat)$/i

/** the switches `\*` and `\#` a number takes; undefined: one that is not known */
function numberSwitches(list: Token[]): { fmt?: string; pic?: string } | undefined {
  const out: { fmt?: string; pic?: string } = {}
  for (let i = 0; i < list.length; i += 2) {
    const sw = list[i]
    const v = list[i + 1]
    if (sw.k !== 'sw' || !v) return
    const arg = v.k === 'word' ? v.v : v.k === 'str' && v.parts.length === 1 ? (v.parts[0] as string) : undefined
    if (arg === undefined) return
    if (sw.v === '#' && /^[#0,]{1,20}(\.[#0]{1,10})?$/.test(arg)) out.pic = arg
    else if (sw.v === '*' && FORMATS.test(arg)) out.fmt = `\\* ${arg}`
    else if (sw.v !== '*' || !KEPT.test(arg)) return
  }
  return out
}

function parse(code: string, depth: number): Node | undefined {
  if (depth > MAX_DEPTH) return
  // (`=` may be written against what follows it)
  const all = tokens(code)
  const head = all?.[0]
  if (!all || !head || (head.k !== 'word' && !(head.k === 'op' && head.v === '='))) return
  const name = head.v.toUpperCase()
  const rest = all.slice(1)
  switch (name) {
    case 'PAGE':
    case 'NUMPAGES':
    case 'SECTIONPAGES':
    case 'SECTION': {
      const sw = numberSwitches(rest)
      return sw && { f: name, ...sw }
    }
    case '=': {
      let i = 0
      const is = (v: string) => rest[i]?.k === 'op' && (rest[i] as { v: string }).v === v
      const atom = (d: number): Expr | undefined => {
        if (d > 32) return
        if (is('-') || is('+')) {
          const neg = is('-')
          i++
          const a = atom(d + 1)
          return a === undefined ? undefined : neg ? { op: 'neg', a } : a
        }
        if (is('(')) {
          i++
          const e = sum(d + 1)
          if (!is(')')) return
          i++
          return e
        }
        const t = rest[i++]
        if (t?.k === 'field') return parse(t.code, depth + 1)
        return t?.k === 'word' && /^\d{1,15}(\.\d{1,10})?$/.test(t.v) ? Number(t.v) : undefined
      }
      const chain = (ops: ['+', '-'] | ['*', '/'], next: (d: number) => Expr | undefined, d: number): Expr | undefined => {
        let a = next(d)
        for (let n = 0; a !== undefined && (is(ops[0]) || is(ops[1])); n++) {
          // (a bound on the depth of the tree, which is what is walked for each page)
          if (n > 64) return
          const op = (rest[i++] as { v: '+' }).v
          const b = next(d)
          a = b === undefined ? undefined : { op, a, b }
        }
        return a
      }
      const product = (d: number) => chain(['*', '/'], atom, d)
      const sum = (d: number): Expr | undefined => chain(['+', '-'], product, d)
      const e = sum(0)
      const sw = numberSwitches(rest.slice(i))
      return e === undefined || !sw ? undefined : { f: '=', e, ...sw }
    }
    case 'IF': {
      const parts = (t: Token | undefined): Parts | undefined => {
        if (!t || t.k === 'op' || t.k === 'sw') return
        const list = t.k === 'str' ? t.parts : t.k === 'field' ? [{ code: t.code }] : [t.v]
        const out: Parts = []
        for (const x of list) {
          const v = typeof x === 'string' ? x : parse(x.code, depth + 1)
          if (v === undefined) return
          out.push(v)
        }
        return out
      }
      let end = rest.findIndex((t) => t.k === 'sw')
      if (end < 0) end = rest.length
      if (rest.slice(end).length && !numberSwitches(rest.slice(end))) return
      const [x, o, y, yes, no, more] = rest.slice(0, end)
      if (more || o?.k !== 'op' || !/^(=|<>|<|<=|>|>=)$/.test(o.v)) return
      // (a bare word that is no number names a bookmark or a property, whose value is not known here)
      if ([x, y].some((v) => v?.k === 'word' && !/^\d{1,15}(\.\d{1,10})?$/.test(v.v))) return
      const a = parts(x)
      const b = parts(y)
      const t = parts(yes)
      const f = no ? parts(no) : []
      return a && b && t && f ? { f: 'IF', a, cmp: o.v, b, yes: t, no: f } : undefined
    }
    case 'STYLEREF': {
      const t = rest[0]
      const style = t?.k === 'str' && t.parts.length === 1 ? (t.parts[0] as string) : ''
      if (!style.startsWith(STYLE)) return
      const out: Node = { f: 'STYLEREF', id: style.slice(1), last: false }
      for (let i = 1; i < rest.length; i++) {
        const sw = rest[i]
        if (sw.k !== 'sw') return
        if (sw.v === 'l') out.last = true
        else if (sw.v === 'n' || sw.v === 'r' || sw.v === 'w') out.num = sw.v
        else if (sw.v === '*') {
          const v = rest[++i]
          const arg = v?.k === 'word' ? v.v.toLowerCase() : ''
          if (arg === 'upper' || arg === 'lower') out.to = arg
          else if (!KEPT.test(arg)) return
        } else return
      }
      return out
    }
  }
}

const parsed = new Map<string, Node | null>()

function nodeOf(code: string): Node | undefined {
  if (code.length > MAX_CODE) return
  let n = parsed.get(code)
  if (n === undefined) {
    if (parsed.size >= 500) parsed.clear()
    parsed.set(code, (n = parse(code, 0) ?? null))
  }
  return n ?? undefined
}

function uses(x: Node | Expr | Parts, what: (n: Node) => boolean): boolean {
  if (typeof x !== 'object') return false
  if (Array.isArray(x)) return x.some((p) => typeof p !== 'string' && uses(p, what))
  if ('op' in x) return uses(x.a, what) || (x.b !== undefined && uses(x.b, what))
  if (what(x)) return true
  if (x.f === '=') return uses(x.e, what)
  return x.f === 'IF' && [x.a, x.b, x.yes, x.no].some((p) => uses(p, what))
}

/** the instruction is one that is worked out on each page: all of it is known, and the page has a say in it */
export const isPageValue = (code: string | undefined): boolean => {
  const n = code === undefined ? undefined : nodeOf(code)
  return !!n && uses(n, (x) => x.f !== '=' && x.f !== 'IF')
}

/** every style the STYLEREFs of `code` name, those in its nested fields too */
function stylesIn(code: string, into: Set<string>) {
  const n = nodeOf(code)
  if (n)
    uses(n, (x) => {
      if (x.f === 'STYLEREF') into.add(x.id)
      return false
    })
}

/** the styles named in the instruction, each by its id (`id` answers for a name); one of no such style stays as written */
export function resolveStyles(code: string, id: (name: string) => string | undefined): string {
  return code.replace(/(\bSTYLEREF\s+)(?:["\u201c\u201d]([^"\u201c\u201d\u0001\u0002]*)["\u201c\u201d]|([^\s\\"\u201c\u201d\u0001\u0002]+))/gi, (all, head: string, quoted?: string, bare?: string) => {
    const found = id(quoted ?? bare ?? '')
    return found === undefined || /["\u201c\u201d\\]/.test(found) ? all : `${head}"${STYLE}${found}"`
  })
}

/** `n` as the picture of `\#` writes it */
function pictured(n: number, pic: string): string {
  const [whole, frac = ''] = pic.split('.')
  const [int, dec = ''] = fixedDecimal(Math.abs(n), frac.length).split('.')
  let i = int.padStart(whole.split('0').length - 1, '0')
  if (whole.includes(',')) i = i.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
  const least = frac.lastIndexOf('0') + 1
  const d = dec.slice(0, Math.max(least, dec.replace(/0+$/, '').length))
  return (n < 0 && Number(int + '.' + dec) ? '-' : '') + i + (d ? '.' + d : '')
}

interface Value {
  text: string
  num?: number
}

const number = (n: number, x: { fmt?: string; pic?: string }, fmt: string | undefined): Value | undefined => {
  if (!Number.isFinite(n) || Math.abs(n) > 1e15) return
  // (7 * 0.01 * 100 is 7, without the noise of the binary digits)
  n = Number(n.toPrecision(15))
  if (x.pic) return { text: pictured(n, x.pic), num: n }
  // (without a picture, what a fraction looks like is the writer's locale's: not known here)
  if (!Number.isInteger(n)) return
  return { text: pageNumber(n, numFormat(x.fmt, fmt)), num: n }
}

function textOf(parts: Parts, at: PageAt): Value | undefined {
  if (parts.length === 1 && typeof parts[0] !== 'string') return value(parts[0], at)
  let text = ''
  for (const p of parts) {
    const v = typeof p === 'string' ? p : value(p, at)?.text
    if (v === undefined) return
    text += v
  }
  return { text, ...(/^\s*-?\d{1,15}(\.\d{1,10})?\s*$/.test(text) ? { num: Number(text) } : {}) }
}

function calc(e: Expr, at: PageAt): number | undefined {
  if (typeof e === 'number') return e
  if (!('op' in e)) return value(e, at)?.num
  const a = calc(e.a, at)
  if (a === undefined) return
  if (e.op === 'neg') return -a
  const b = calc(e.b!, at)
  if (b === undefined || (e.op === '/' && !b)) return
  return e.op === '+' ? a + b : e.op === '-' ? a - b : e.op === '*' ? a * b : a / b
}

function value(n: Node, at: PageAt): Value | undefined {
  switch (n.f) {
    case 'PAGE':
      return number(at.page, n, at.fmt)
    case 'NUMPAGES':
      return number(at.pages, n, undefined)
    case 'SECTIONPAGES':
      return number(at.sectionPages, n, undefined)
    case 'SECTION':
      return number(at.section, n, undefined)
    case '=': {
      const v = calc(n.e, at)
      return v === undefined ? undefined : number(v, n, undefined)
    }
    case 'IF': {
      const a = textOf(n.a, at)
      const b = textOf(n.b, at)
      if (!a || !b) return
      let d: number
      if (a.num !== undefined && b.num !== undefined) d = a.num - b.num
      else {
        // (texts are told apart only; an order of them, or a pattern, is not worked out)
        if ((n.cmp !== '=' && n.cmp !== '<>') || /[*?]/.test(b.text)) return
        d = a.text === b.text ? 0 : 1
      }
      const yes = n.cmp === '=' ? !d : n.cmp === '<>' ? !!d : n.cmp === '<' ? d < 0 : n.cmp === '<=' ? d <= 0 : n.cmp === '>' ? d > 0 : d >= 0
      return textOf(yes ? n.yes : n.no, at)
    }
    case 'STYLEREF': {
      const s = at.styled?.(n.id, n.last)
      if (!s) return
      let text: string | undefined = s.text
      // (all the levels of a number are known only at the top one, which has no others)
      if (n.num) text = n.num === 'n' || !s.level ? s.num : undefined
      if (text === undefined) return
      return { text: n.to === 'upper' ? text.toUpperCase() : n.to === 'lower' ? text.toLowerCase() : text }
    }
  }
}

/** what the field of instruction `code` shows at `at`; undefined: the result the file has */
export function pageValue(code: string, at: PageAt): string | undefined {
  const n = nodeOf(code)
  return n && value(n, at)?.text
}

// ---------------------------------------------------------------- styled paragraphs

/** what a STYLEREF shows of `p` */
function styledOf(p: Paragraph): Styled | undefined {
  let text = ''
  for (const r of p.runs) {
    if (r.t === 'field') text += r.s.vanish || r.tc?.k === 'del' ? '' : (r.result ?? '')
    else if ((r.t === 'text' || r.t === 'ref') && !r.s.vanish && r.tc?.k !== 'del' && !(r.t === 'ref' && r.note)) text += r.text
    if (text.length > MAX_TEXT) break
  }
  text = text.replace(/\n/g, ' ').slice(0, MAX_TEXT).trim()
  if (!text) return
  const num = p.marker && p.lst !== 'bullet' ? p.marker.text.trim().replace(/\.$/, '') : ''
  return { text, ...(num ? { num, level: p.ilvl ?? 0 } : {}) }
}

/** the paragraphs of the styles `wanted` in `blocks`, cells of tables too, in reading order; `row`: of the table at the top */
export function eachStyled(blocks: Block[], wanted: ReadonlySet<string>, see: (id: string, s: Styled, block: number, row: number, p: Paragraph) => void): void {
  const walk = (b: Block, block: number, row: number, depth: number) => {
    if (b.t === 'p') {
      const s = b.sid !== undefined && wanted.has(b.sid) ? styledOf(b) : undefined
      if (s) see(b.sid!, s, block, row, b)
    } else if (b.t === 'tbl' && depth < 12) b.rows.forEach((r, ri) => r.cells.forEach((c) => c.blocks.forEach((x) => walk(x, block, depth ? row : ri, depth + 1))))
  }
  blocks.forEach((b, i) => walk(b, i, 0, 0))
}

/** the paragraphs of each style by the page they begin on, in reading order */
export type StyledPages = Map<string, { page: number; s: Styled }[]>

/**
 * What the header of `page` shows, as Word searches ([MS-OI29500], STYLEREF): the first (or `last`) on the page, else
 * the last before it, else the first after it
 */
export function styledOn(of: StyledPages, page: number, id: string, last: boolean): Styled | undefined {
  const list = of.get(id)
  if (!list) return
  let lo = 0
  let hi = list.length
  const end = last ? page + 1 : page
  // the first at or after `end`
  while (lo < hi) {
    const m = (lo + hi) >> 1
    if (list[m].page < end) lo = m + 1
    else hi = m
  }
  if (!last && list[lo]?.page === page) return list[lo].s
  return (list[lo - 1] ?? list[lo])?.s
}

/** the name of the anchor that says on which page a styled paragraph begins (no bookmark of a file has this name) */
const MARK = '\0styled:'

/** the body for the pages: each paragraph of a style `wanted` has an anchor, by which its page is found (`styledPages`) */
export function markStyled(blocks: Block[], wanted: ReadonlySet<string>): { blocks: Block[]; marks: { id: string; s: Styled }[] } {
  const marks: { id: string; s: Styled }[] = []
  if (!wanted.size) return { blocks, marks }
  const found = new Map<Paragraph, { id: string; s: Styled }>()
  eachStyled(blocks, wanted, (id, s, _block, _row, p) => found.set(p, { id, s }))
  const out = mapParagraphs(blocks, (p, was) => {
    const mark = found.get(was)
    if (!mark) return p
    const name = MARK + (marks.push(mark) - 1)
    return { ...p, bm: [name, ...(p.bm ?? [])], ...(p.bmAt ? { bmAt: [0, ...p.bmAt] } : {}) }
  })
  return { blocks: out, marks }
}

/** where the marks of `markStyled` came to stand: `pages`, the anchors of each */
export function styledPages(pages: readonly { anchors: readonly { name: string }[] }[], marks: { id: string; s: Styled }[]): StyledPages {
  const out: StyledPages = new Map()
  if (!marks.length) return out
  pages.forEach((p, page) => {
    for (const { name } of p.anchors) {
      const mark = name.startsWith(MARK) ? marks[Number(name.slice(MARK.length))] : undefined
      if (!mark) continue
      let list = out.get(mark.id)
      if (!list) out.set(mark.id, (list = []))
      list.push({ page, s: mark.s })
    }
  })
  return out
}

// ---------------------------------------------------------------- blocks

/** the run is of the result of a field worked out on each page */
export const isPageRun = (r: Inline): r is Extract<Inline, { t: 'text' | 'ref' }> => (r.t === 'text' || r.t === 'ref') && isPageValue(r.fld)

function eachRun(blocks: Block[], see: (r: Inline) => void, depth = 0): void {
  if (depth > 12) return
  for (const b of blocks) {
    if (b.t === 'p')
      for (const r of b.runs) {
        see(r)
        if (r.t === 'box') eachRun(r.blocks, see, depth + 1)
      }
    else if (b.t === 'tbl') for (const row of b.rows) for (const c of row.cells) eachRun(c.blocks, see, depth + 1)
  }
}

/** the styles the STYLEREFs of these parts name */
export function stylesShown(parts: Iterable<Block[]>): Set<string> {
  const out = new Set<string>()
  for (const part of parts) eachRun(part, (r) => isPageRun(r) && stylesIn(r.fld!, out))
  return out
}

/**
 * `blocks` with each paragraph `change` makes another of (it returns the same one where it does not), tables and boxes
 * too; `was`: the paragraph as it stood, where one in a box of it was changed already
 */
export function mapParagraphs(blocks: Block[], change: (p: Paragraph, was: Paragraph) => Paragraph, depth = 0): Block[] {
  if (depth > 12) return blocks
  let changed = false
  const out = blocks.map((b): Block => {
    let now: Block = b
    if (b.t === 'p') {
      let boxed = false
      const runs = b.runs.map((r) => {
        if (r.t !== 'box') return r
        const inner = mapParagraphs(r.blocks, change, depth + 1)
        if (inner === r.blocks) return r
        boxed = true
        return { ...r, blocks: inner }
      })
      now = change(boxed ? { ...b, runs } : b, b)
    } else if (b.t === 'tbl') {
      let inRows = false
      const rows = b.rows.map((row) => {
        let inCells = false
        const cells = row.cells.map((c) => {
          const inner = mapParagraphs(c.blocks, change, depth + 1)
          if (inner === c.blocks) return c
          inCells = inRows = true
          return { ...c, blocks: inner }
        })
        return inCells ? { ...row, cells } : row
      })
      if (inRows) now = { ...b, rows }
    }
    if (now !== b) changed = true
    return now
  })
  return changed ? out : blocks
}

/**
 * `p` with the result of each field worked out on a page as one object that shows `show`'s answer (undefined: the
 * stored result): a result in several runs is one, so its place counts as one character whatever it shows.
 */
export function pageObjects(p: Paragraph, show: (code: string) => string | undefined): Paragraph {
  if (!p.runs.some(isPageRun)) return p
  const runs: Inline[] = []
  // (the result of each field so far: one object, where its first run stood)
  const made = new Map<string, { at: number; stored: string }>()
  for (const r of p.runs) {
    if (!isPageRun(r)) {
      runs.push(r)
      continue
    }
    const key = r.t === 'text' ? `${(r as { fn?: number }).fn}\0${r.fld}` : ''
    const had = key ? made.get(key) : undefined
    if (had) had.stored += r.text
    else {
      if (key) made.set(key, { at: runs.length, stored: r.text })
      const { t: _t, ...rest } = r as Extract<Inline, { t: 'ref' }>
      runs.push({ ...rest, t: 'ref', text: key ? r.text : (show(r.fld!) ?? r.text) })
    }
  }
  for (const { at, stored } of made.values()) {
    const r = runs[at] as Extract<Inline, { t: 'ref' }>
    runs[at] = { ...r, text: show(r.fld!) ?? stored }
  }
  return { ...p, runs }
}
