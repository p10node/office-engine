/** Reading OpenDocument spreadsheet cells: dates, durations, errors, text, links; Excel's names for sheets and names. */
import { isR1C1 } from '../../xlsx/formula/refs'
import { descendants, textContent, type ONode } from './common'

/** a repeat count attribute (1 when absent or not one) */
export const rep = (v: string | undefined) => {
  if (v === undefined) return 1
  const n = Number.parseInt(v, 10)
  return Number.isFinite(n) && n > 0 ? n : 1
}

/** day count of an ISO date (and time) since `base` (ms): the day and the part of it, as a date typed is; undefined when not one */
export function serial(v: string | undefined, base: number): number | undefined {
  const m = /^(-?\d{1,6})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d)(?:[.,](\d+))?)?)?/.exec(v ?? '')
  if (!m) return undefined
  const day = Date.UTC(+m[1], +m[2] - 1, +m[3])
  if (!Number.isFinite(day)) return undefined
  const ms = (+(m[4] ?? 0) * 3600 + +(m[5] ?? 0) * 60 + +(m[6] ?? 0)) * 1000 + (m[7] ? Math.round(Number(`0.${m[7]}`) * 1000) : 0)
  return (day - base) / 86_400_000 + ms / 86_400_000
}

/** an ISO 8601 duration ("PT13H45M00S", "-P1DT2H") in days */
export function duration(v: string | undefined): number | undefined {
  const m = /^\s*(-)?P(?:(\d+(?:[.,]\d+)?)D)?(?:T(?:(\d+(?:[.,]\d+)?)H)?(?:(\d+(?:[.,]\d+)?)M)?(?:(\d+(?:[.,]\d+)?)S)?)?\s*$/.exec(v ?? '')
  if (!m) return undefined
  const n = (s: string | undefined) => (s ? Number(s.replace(',', '.')) : 0)
  const d = n(m[2]) + (n(m[3]) * 3600 + n(m[4]) * 60 + n(m[5])) / 86400
  return Number.isFinite(d) ? (m[1] ? -d : d) : undefined
}

const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'])
/** a LibreOffice error text as an Excel error */
export const excelError = (t: string) => {
  const s = t.trim().toUpperCase()
  if (ERRORS.has(s)) return s
  if (s === 'ERR:525') return '#NAME?'
  if (s === 'ERR:532') return '#DIV/0!'
  if (s === 'ERR:524') return '#REF!'
  if (s === 'ERR:502' || s === 'ERR:503' || s === 'ERR:523') return '#NUM!'
  return '#VALUE!'
}

/** Excel sheet names: no []:*?/\, at most 31 characters, unique */
export { smlSheetName as sheetName } from '../../ooxml'

/** a defined name as Excel takes it */
export function definedName(name: string): string {
  let n = name.replace(/[^\w.\\\u00c0-\uffff]/g, '_')
  if (!/^[A-Za-z_\\\u00c0-\uffff]/.test(n) || /^[A-Za-z]{1,3}\d+$/.test(n) || /^[RC]$/i.test(n) || /^R\d*C\d*$/i.test(n) || isR1C1(n)) n = '_' + n
  return n.slice(0, 255)
}

/** text of the paragraphs of a cell or annotation */
export function paragraphs(n: ONode): string[] {
  const out: string[] = []
  for (const k of n.kids) {
    if (typeof k === 'string') continue
    // most paragraphs are one run of text
    if (k.name === 'text:p' || k.name === 'text:h') out.push(k.kids.length === 1 && typeof k.kids[0] === 'string' ? k.kids[0] : textContent(k))
    else if (k.name === 'text:list') for (const p of descendants(k, 'text:p')) out.push(textContent(p))
  }
  return out
}

/** the target of the first link in a cell's paragraphs */
export function linkOf(n: ONode): string | undefined {
  for (const k of n.kids) {
    if (typeof k === 'string' || (k.name !== 'text:p' && k.name !== 'text:h')) continue
    const a = descendants(k, 'text:a')[0]
    if (a?.attrs['xlink:href']) return a.attrs['xlink:href']
  }
  return undefined
}

const CONTENT = new Set(['text:p', 'text:h', 'text:list', 'office:annotation'])

/** a cell with something to show (a value, a formula, text, a comment, a merge) */
export function hasContent(k: ONode): boolean {
  const a = k.attrs
  if (a['office:value-type'] || a['table:formula'] || rep(a['table:number-columns-spanned']) > 1 || rep(a['table:number-rows-spanned']) > 1) return true
  for (const x of k.kids) if (typeof x !== 'string' && CONTENT.has(x.name)) return true
  return false
}
