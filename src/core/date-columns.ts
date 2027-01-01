/**
 * The columns of dates of a delimited text file (CSV, TSV). The start of the file says which they are and in which form,
 * as it says its decimal mark (`fieldSigns`), so that everyone who reads the file has the same cells: the sheet as it
 * streams in, a page of it read later, an import, every copy of a room.
 *
 * A date becomes its serial number with a format that writes it as the file has it, so that it is shown, found and saved
 * with the same characters. No pattern is run and no string made for a field: a file has millions.
 */

/** which of the two comes first in `05/12/2026` */
export type DateOrder = 'dmy' | 'mdy'

export interface DateColumn {
  /** `2026-12-05`, else the year last */
  yearFirst: boolean
  /** the character between the parts of the date */
  sep: number
  /** the year has two digits */
  short: boolean
  /** a time of day follows, after a space */
  time: boolean
  dayFirst: boolean
  /** day, month and hour are written with two digits, where a value itself does not tell (it is 10 or more) */
  pad: [day: boolean, month: boolean, hour: boolean]
  /** the format (from 1, see `DateColumns.formats`) by how a field writes the date (`variantOf`) */
  fmt: number[]
  /** what the workbook counts its days from (25569; 24107 where from 1904) */
  epoch: number
}

export interface DateColumns {
  /** by column index */
  cols: (DateColumn | undefined)[]
  /** the number formats of these columns: they are the ones after `after` formats of the file's */
  formats: string[]
  /** the order of day and month given (`dateOrder`) decided a column: the file itself does not say */
  byOrder: boolean
}

/** a column of dates whose order of day and month the rows read so far leave open */
export interface OpenColumn {
  c: number
  form: string
  /** how many fields a row of the table has */
  width: number
}

export interface DateOptions {
  /** the order where the file does not say it */
  order?: DateOrder
  /** rows from further down the file: the first that says the order of a column whose first dates do not (`orderIn`) decides it */
  further?: string[][]
  /** told of every such column: `further` is worth reading */
  onOpen?: (col: OpenColumn) => void
  /** the workbook counts its days from 1904 */
  date1904?: boolean
}

/** the parts of a field that has the shape of a date: filled by `parse`, one for all fields */
const P = { yearFirst: false, sep: 0, short: false, time: false, y: 0, a: 0, al: 0, b: 0, bl: 0, h: 0, hl: 0, mi: 0, s: 0, sec: false }

let at = 0
/** the digits of `v` from `at`, up to `most`; how many there were */
let count = 0
function digits(v: string, most: number): number {
  let x = 0
  count = 0
  for (; count < most; count++, at++) {
    const d = v.charCodeAt(at) - 48
    if (!(d >= 0 && d <= 9)) break
    x = x * 10 + d
  }
  return x
}

/** two digits after a `:` */
function pair(v: string): number {
  if (v.charCodeAt(at++) !== 58) return -1
  const x = digits(v, 2)
  return count === 2 && x < 60 ? x : -1
}

const DASH = 45
const POINT = 46
const SLASH = 47

/** whether `v` is written as a date (of the calendar or not), with or without a time: its parts in `P` */
function parse(v: string): boolean {
  const n = v.length
  // (`1/2/26` to `2026-12-05 10:00:00`)
  if (n < 6 || n > 19) return false
  at = 0
  const first = digits(v, 4)
  const fl = count
  if (!fl || fl === 3) return false
  const sep = v.charCodeAt(at++)
  if (sep !== DASH && sep !== POINT && sep !== SLASH) return false
  const second = digits(v, 2)
  const sl = count
  if (!sl || v.charCodeAt(at++) !== sep) return false
  const yearFirst = fl === 4
  const third = digits(v, yearFirst ? 2 : 4)
  const tl = count
  if (yearFirst) {
    if (!tl) return false
    P.y = first
    P.a = second
    P.al = sl
    P.b = third
    P.bl = tl
    P.short = false
  } else {
    // two digits of a year: not with dashes (`10-20-30` is a code), and with points only as `28.11.26` (`2.15.24` is a version)
    if (tl !== 4 && !(tl === 2 && (sep === SLASH || (sep === POINT && fl === 2 && sl === 2)))) return false
    P.y = third
    P.a = first
    P.al = fl
    P.b = second
    P.bl = sl
    P.short = tl === 2
  }
  P.yearFirst = yearFirst
  P.sep = sep
  P.time = at < n
  if (!P.time) return true
  if (v.charCodeAt(at++) !== 32) return false
  P.h = digits(v, 2)
  P.hl = count
  if (!count || P.h > 23) return false
  P.mi = pair(v)
  if (P.mi < 0) return false
  P.sec = at < n
  P.s = P.sec ? pair(v) : 0
  return P.s >= 0 && at === n
}

const MONTH_DAYS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]

/** the days from 1970 to a day of the calendar */
function unixDays(y: number, m: number, d: number): number {
  const year = m > 2 ? y : y - 1
  const era = Math.floor(year / 400)
  const yoe = year - era * 400
  const doy = Math.floor((153 * (m > 2 ? m - 3 : m + 9) + 2) / 5) + d - 1
  return era * 146097 + yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy - 719468
}

/**
 * The serial number of a day, as for a date typed (`typed-date.ts`); NaN for no day of the calendar, for one before
 * March 1900 (Excel counts a February 29 that year) and for one a workbook counting from 1904 does not have.
 */
function serialOf(y: number, m: number, d: number, epoch: number): number {
  if (y < (epoch === 25569 ? 1900 : 1904) || y > 9999 || m < 1 || m > 12 || d < 1) return NaN
  if (d > MONTH_DAYS[m - 1] && !(m === 2 && d === 29 && y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0))) return NaN
  const serial = unixDays(y, m, d) + epoch
  return epoch === 25569 && serial < 61 ? NaN : serial
}

/** what a workbook counts its days from */
const epochOf = (date1904?: boolean) => (date1904 ? 24107 : 25569)

const fullYear = (y: number, short: boolean) => (short ? y + (y < 30 ? 2000 : 1900) : y)

/** which of a column's formats writes the parts in `P` */
function variantOf(col: DateColumn, day: number, dayLen: number, month: number, monthLen: number): number {
  const pad = (x: number, len: number, usual: boolean) => (x < 10 ? len === 2 : usual)
  return (
    (pad(day, dayLen, col.pad[0]) ? 1 : 0) |
    (pad(month, monthLen, col.pad[1]) ? 2 : 0) |
    (col.time && pad(P.h, P.hl, col.pad[2]) ? 4 : 0) |
    (col.time && P.sec ? 8 : 0)
  )
}

/** the format of the field `readDate` last read */
export let dateFormat = 0

/** the serial number of field `v` of column `col` (its format: `dateFormat`); NaN when it is no date of that form */
export function readDate(v: string, col: DateColumn): number {
  if (!parse(v) || P.yearFirst !== col.yearFirst || P.sep !== col.sep || P.short !== col.short || P.time !== col.time) return NaN
  const dayA = !col.yearFirst && col.dayFirst
  const day = dayA ? P.a : P.b
  const month = dayA ? P.b : P.a
  const serial = serialOf(fullYear(P.y, P.short), month, day, col.epoch)
  if (serial !== serial) return NaN
  dateFormat = col.fmt[variantOf(col, day, dayA ? P.al : P.bl, month, dayA ? P.bl : P.al)]
  if (!col.time) return serial
  // (the day and the part of it, as a date typed is: the same serial to the last bit)
  return serial + (P.h * 3600 + P.mi * 60 + P.s) / 86400
}

/** the formats that write a column's dates, by `variantOf` */
function codesOf(col: DateColumn): string[] {
  const sep = '\\' + String.fromCharCode(col.sep)
  const year = col.short ? 'yy' : 'yyyy'
  return Array.from({ length: col.time ? 16 : 4 }, (_, v) => {
    const d = v & 1 ? 'dd' : 'd'
    const m = v & 2 ? 'mm' : 'm'
    // (escaped: a bare `/` is Excel's "the separator of this computer")
    const date = col.yearFirst ? [year, m, d] : col.dayFirst ? [d, m, year] : [m, d, year]
    return date.join(sep) + (col.time ? ` ${v & 4 ? 'hh' : 'h'}:mm${v & 8 ? ':ss' : ''}` : '')
  })
}

/** whether `fmt` is written as those of a column of dates are (`codesOf`) */
export const ofDateColumn = (fmt: string): boolean => /^(?:dd?|mm?|yy(?:yy)?)(\\[-./])(?:dd?|mm?)\1(?:dd?|mm?|yy(?:yy)?)(?: hh?:mm(?::ss)?)?$/.test(fmt)

/** the format `fmt` of a column of dates, with a time of day after it, to the second where `seconds` */
export const withTime = (fmt: string, seconds: boolean): string => (!fmt.includes(':') ? `${fmt} hh:mm${seconds ? ':ss' : ''}` : seconds && !fmt.includes('ss') ? `${fmt}:ss` : fmt)

/** what people write in a column for "none" */
const NONE = new Set(['', '-', 'n/a', 'N/A', '#N/A', 'NULL', 'null'])

interface Seen {
  /** the form of its dates, undefined before the first */
  form?: string
  col?: DateColumn
  /** year, first and second number of each date (month and day where the year is first) */
  dates: [number, number, number][]
  /** a value has a first part, a second part above 12 */
  day1?: boolean
  day2?: boolean
  /** whether day, month and hour (of the two numbers: first, second, hour) were written `05` or `5` */
  padded: (boolean | undefined)[]
  no?: boolean
}

const formOf = () => `${P.yearFirst}${P.sep}${P.short}${P.time}`

/** what a row further down says of the order in such a column: the day first, the month first, or (undefined) nothing */
export function orderIn(row: string[], col: OpenColumn, date1904?: boolean): boolean | undefined {
  if (row.length !== col.width || !parse(row[col.c]) || formOf() !== col.form || (P.a < 13 && P.b < 13)) return undefined
  const y = fullYear(P.y, P.short)
  const epoch = epochOf(date1904)
  if (!Number.isNaN(serialOf(y, P.b, P.a, epoch))) return true
  return Number.isNaN(serialOf(y, P.a, P.b, epoch)) ? undefined : false
}

function note(s: Seen) {
  const { y, a, b } = P
  s.dates.push([fullYear(y, P.short), a, b])
  if (!P.yearFirst) {
    if (a > 12) s.day1 = true
    if (b > 12) s.day2 = true
  }
  const pad = (i: number, x: number, len: number) => {
    if (x < 10 && !s.padded[i]) s.padded[i] = len === 2
  }
  pad(0, a, P.al)
  pad(1, b, P.bl)
  if (P.time) pad(2, P.h, P.hl)
}

/**
 * The columns of dates among `rows`, the first rows of a file. A column is one when every field of it that says anything
 * is a date of one form, but for the heading, and there are two at least (or one, in a file of one row of data).
 * `pointGroups`: the file's decimal mark is the comma (a `;` file): of a country that writes the day first. `after`: how
 * many formats the file's cells have before these.
 */
export function dateColumns(rows: string[][], pointGroups: boolean, after: number, opts: DateOptions = {}): DateColumns | undefined {
  const full = rows.filter((r) => r.some((v) => v !== ''))
  // (titles of one field above a table are not its heading)
  const head = Math.max(0, full.findIndex((r) => r.length > 1))
  const below = full.length - head - 1
  const seen: Seen[] = []
  for (let r = head + 1; r < full.length; r++) {
    full[r].forEach((v, c) => {
      if (NONE.has(v)) return
      const s = (seen[c] ??= { dates: [], padded: [] })
      if (s.no) return
      if (!parse(v) || (s.form ??= formOf()) !== formOf()) s.no = true
      else {
        s.col ??= newColumn(opts)
        note(s)
      }
    })
  }
  // the first row is the heading, unless it is a date like those below it
  full[head]?.forEach((v, c) => {
    if (!parse(v)) return
    // (below the heading there is nothing to tell its column by: unless it is the only row)
    const s = below ? seen[c] : (seen[c] ??= { dates: [], padded: [] })
    if (!s || s.no || (s.form ??= formOf()) !== formOf()) return
    s.col ??= newColumn(opts)
    note(s)
  })

  const epoch = epochOf(opts.date1904)
  // The first dates of a list sorted by day may all be of the first twelve days of a month: rows further down tell then.
  for (const [c, s] of seen.entries()) {
    if (!s?.col || s.no || s.day1 || s.day2 || s.col.yearFirst || s.col.sep === POINT) continue
    const open = { c, form: s.form!, width: full[head].length }
    opts.onOpen?.(open)
    for (const row of opts.further ?? []) {
      const dayFirst = orderIn(row, open, opts.date1904)
      if (dayFirst === undefined) continue
      if (dayFirst) s.day1 = true
      else s.day2 = true
      break
    }
  }
  /** every date of the column is a day of the calendar, read in this order */
  const valid = (s: Seen, dayFirst: boolean) => s.dates.every(([y, a, b]) => !Number.isNaN(serialOf(y, dayFirst ? b : a, dayFirst ? a : b, epoch)))
  const columns: [number, Seen][] = []
  seen.forEach((s, c) => {
    if (s && !s.no && s.col && (s.dates.length > 1 || below <= 1) && !(s.day1 && s.day2)) columns.push([c, s])
  })
  /** the orders that columns of this file say themselves */
  const said = new Set<boolean>()
  // (numbers between points say nothing of those between slashes: they may be versions)
  for (const [, s] of columns) if ((s.day1 || s.day2) && (s.col!.sep !== POINT || s.col!.yearFirst) && valid(s, !!s.day1)) said.add(!!s.day1)
  const out: DateColumns = { cols: [], formats: [], byOrder: false }
  const ids = new Map<string, number>()
  for (const [c, s] of columns) {
    const col = s.col!
    let dayFirst: boolean
    let given = false
    if (col.yearFirst) dayFirst = false
    else if (s.day1 || s.day2) dayFirst = !!s.day1
    // (two digits of a year: only a column that says its order)
    else if (col.short) continue
    else if (col.sep === POINT) dayFirst = true
    else if (said.size === 1) dayFirst = said.has(true)
    else if (pointGroups) dayFirst = true
    else if (opts.order) {
      dayFirst = opts.order === 'dmy'
      given = true
    } else continue
    // (between points the month is never first; and with the year first the month is)
    if (col.sep === POINT && !col.yearFirst && !dayFirst) continue
    if (!valid(s, dayFirst)) continue
    col.dayFirst = dayFirst
    const [first = true, second = true, hour = true] = s.padded
    col.pad = col.yearFirst || !dayFirst ? [second, first, hour] : [first, second, hour]
    col.fmt = codesOf(col).map((code) => {
      let id = ids.get(code)
      if (id === undefined) ids.set(code, (id = after + out.formats.push(code)))
      return id
    })
    out.cols[c] = col
    out.byOrder ||= given
  }
  return out.formats.length ? out : undefined
}

/** a column of the form of the date in `P` */
function newColumn(opts: DateOptions): DateColumn {
  return { yearFirst: P.yearFirst, sep: P.sep, short: P.short, time: P.time, dayFirst: false, pad: [true, true, true], fmt: [], epoch: epochOf(opts.date1904) }
}
