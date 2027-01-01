/** Date & time functions (serial numbers; 1900 system with Lotus bug or 1904). */
import { dateToSerial, daysInMonth, getDate1904, parseDateText, serialSeconds, serialToYmd, ymdToSerial } from './dates'
import { days360, yearfrac } from './daycount'
import { A, opt, S, type Ev, type FnDef } from './fn'
import { ERR, FormulaError, type Value } from './types'
import { bool, num, RangeV, str, UnionV, whole, type Val } from './values'

/** 31/12/9999: past it Excel has no date (a code like 20240115 is not one) */
const MAX_SERIAL = 2958466

function serial(v: Value): number {
  const n = num(v)
  if (n < 0 || n >= MAX_SERIAL) throw ERR.NUM
  return n
}
const day = (v: Value) => Math.floor(serial(v))

/** the day a date is shown as: a time less than half a second before midnight is midnight, as HOUR and a format have it (#1681) */
function shownDay(v: Value): number {
  const n = serial(v)
  const d = Math.floor(n)
  return Math.round((n - d) * 86400) === 86400 ? serial(d + 1) : d
}

function addMonths(start: number, months: number, eom: boolean): number {
  const p = serialToYmd(start)
  const total = p.y * 12 + (p.m - 1) + Math.trunc(months)
  const y = Math.floor(total / 12)
  const m = (total % 12) + 1
  const d = eom ? daysInMonth(y, m) : Math.min(p.d, daysInMonth(y, m))
  const s = ymdToSerial(y, m, d)
  // (past 31/12/9999 there is no date: EDATE(2958465, 1) gave a serial no cell can show)
  if (s < 0 || s > lastDay()) throw ERR.NUM
  return s
}

/** the serial of 31/12/9999, the last date (of the workbook's calendar, 1900 or 1904) */
const lastDay = () => ymdToSerial(9999, 12, 31)

const WEEKDAY_START: Record<number, [number, number]> = {
  // type: [day the week starts on (0=Sun), number of the first day]
  1: [0, 1],
  2: [1, 1],
  3: [1, 0],
  11: [1, 1],
  12: [2, 1],
  13: [3, 1],
  14: [4, 1],
  15: [5, 1],
  16: [6, 1],
  17: [0, 1],
}

function datedif(s: number, e: number, unit: string): number {
  if (s > e) throw ERR.NUM
  const a = serialToYmd(s)
  const b = serialToYmd(e)
  const months = (b.y - a.y) * 12 + (b.m - a.m) - (b.d < a.d ? 1 : 0)
  const days = () => (b.d >= a.d ? b.d - a.d : (b.m === 1 ? 31 : daysInMonth(b.y, b.m - 1)) - a.d + b.d)
  switch (unit.toUpperCase()) {
    case 'D':
      return e - s
    case 'M':
      return months
    case 'Y':
      return Math.floor(months / 12)
    case 'YM':
      return months % 12
    case 'MD':
      return days()
    case 'YD':
      // Excel counts the whole months of YM in the year of the first date, not in that of the second, and then the days of
      // MD (#1685)
      return ymdToSerial(a.y, a.m + (months % 12), a.d) - s + days()
  }
  throw ERR.NUM
}

function networkdays(s: number, e: number, holidays: Set<number>): number {
  const sign = s <= e ? 1 : -1
  const [lo, hi] = s <= e ? [s, e] : [e, s]
  // whole weeks by count, the days left one by one (never the span day by day: it can be as long as the numbers go)
  const days = hi - lo + 1
  let n = Math.floor(days / 7) * 5
  for (let d = hi - (days % 7) + 1; d <= hi; d++) {
    const dow = serialToYmd(d).dow
    if (dow !== 0 && dow !== 6) n++
  }
  for (const h of holidays) {
    if (h < lo || h > hi) continue
    const dow = serialToYmd(h).dow
    if (dow !== 0 && dow !== 6) n--
  }
  return sign * n
}

export const DATE: Record<string, FnDef> = {
  TODAY: A(0, 0, (_a, ev) => Math.floor(dateToSerial(ev.now()))),
  NOW: A(0, 0, (_a, ev) => dateToSerial(ev.now())),
  DATE: S(3, 3, ([y, m, d]) => {
    let yy = whole(y)
    if (yy >= 0 && yy < 1900) yy += 1900
    if (yy < 0 || yy > 9999) throw ERR.NUM
    const s = ymdToSerial(yy, whole(m), whole(d))
    if (s < 0 || s > lastDay()) throw ERR.NUM
    return s
  }),
  // (Excel keeps hours, minutes and seconds in 16 bits each: TIME(0,0,40000) is no time there)
  TIME: S(3, 3, (a) => {
    const [h, m, s] = a.map(whole)
    if ([h, m, s].some((x) => x < -32768 || x > 32767)) throw ERR.NUM
    const t = h * 3600 + m * 60 + s
    if (t < 0) throw ERR.NUM
    // (past a day, the days are taken off the result, as Excel does it: to the last digit what its lookups find)
    return t / 86400 - Math.floor(t / 86400)
  }),
  YEAR: S(1, 1, ([x]) => serialToYmd(shownDay(x)).y),
  MONTH: S(1, 1, ([x]) => serialToYmd(shownDay(x)).m),
  DAY: S(1, 1, ([x]) => serialToYmd(shownDay(x)).d),
  HOUR: S(1, 1, ([x]) => Math.floor(serialSeconds(serial(x)) / 3600)),
  MINUTE: S(1, 1, ([x]) => Math.floor((serialSeconds(serial(x)) % 3600) / 60)),
  SECOND: S(1, 1, ([x]) => serialSeconds(serial(x)) % 60),
  WEEKDAY: S(1, 2, (a) => {
    const dow = serialToYmd(shownDay(a[0])).dow
    const spec = WEEKDAY_START[a.length > 1 ? whole(a[1]) : 1]
    if (!spec) throw ERR.NUM
    return ((dow - spec[0] + 7) % 7) + spec[1]
  }),
  EDATE: S(2, 2, ([s, m]) => addMonths(day(s), num(m), false)),
  EOMONTH: S(2, 2, ([s, m]) => addMonths(day(s), num(m), true)),
  DATEDIF: S(3, 3, ([s, e, u]) => datedif(day(s), day(e), str(u))),
  DAYS: S(2, 2, ([e, s]) => Math.floor(num(e)) - Math.floor(num(s))),
  NETWORKDAYS: A(2, 3, (a, ev) => {
    const hol = new Set(a.length > 2 ? holidays(a[2], ev) : [])
    return networkdays(day(ev.scalar(a[0])), day(ev.scalar(a[1])), hol)
  }),
  'NETWORKDAYS.INTL': A(2, 4, (a, ev) => {
    const off = weekend(a.length > 2 ? ev.scalar(a[2]) : 1, true)
    const hol = new Set(a.length > 3 ? holidays(a[3], ev) : [])
    const s = day(ev.scalar(a[0]))
    const e = day(ev.scalar(a[1]))
    const [lo, hi] = s <= e ? [s, e] : [e, s]
    // whole weeks by count, the days left one by one
    const days = hi - lo + 1
    let n = Math.floor(days / 7) * off.filter((x) => !x).length
    for (let d = hi - (days % 7) + 1; d <= hi; d++) if (!off[serialToYmd(d).dow]) n++
    for (const h of hol) if (h >= lo && h <= hi && !off[serialToYmd(h).dow]) n--
    return s <= e ? n : 0 - n
  }),
  WORKDAY: A(2, 3, (a, ev) => workday(day(ev.scalar(a[0])), Math.trunc(num(ev.scalar(a[1]))), weekend(1), a.length > 2 ? holidays(a[2], ev) : [])),
  'WORKDAY.INTL': A(2, 4, (a, ev) =>
    workday(day(ev.scalar(a[0])), Math.trunc(num(ev.scalar(a[1]))), weekend(a.length > 2 ? ev.scalar(a[2]) : 1), a.length > 3 ? holidays(a[3], ev) : []),
  ),
  DATEVALUE: S(1, 1, ([x], ev) => {
    if (typeof x !== 'string') throw ERR.VALUE
    const t = x.trim()
    let n = parseDateText(t)
    // a day and a month in numbers, without a year (7/5): of this year, as one with the name of its month
    // (`5` is a number, not the May of `5/2026`)
    if (n === null && !/^\d+$/.test(t)) n = parseDateText(`${t}/${ev.now().getFullYear()}`)
    if (n === null) throw ERR.VALUE
    return Math.floor(n)
  }),
  TIMEVALUE: S(1, 1, ([x]) => {
    if (typeof x !== 'string') throw ERR.VALUE
    const n = parseDateText(x.trim())
    if (n === null) throw ERR.VALUE
    return n - Math.floor(n)
  }),
  DAYS360: S(2, 3, (a) => days360(shownDay(a[0]), shownDay(a[1]), a.length > 2 && bool(a[2]))),
  YEARFRAC: S(2, 3, (a) => {
    const basis = Math.trunc(opt(a, 2, 0))
    if (basis < 0 || basis > 4) throw ERR.NUM
    return yearfrac(day(a[0]), day(a[1]), basis)
  }),
  ISOWEEKNUM: S(1, 1, ([x]) => isoWeek(day(x))),
  WEEKNUM: S(1, 2, (a) => {
    const d = day(a[0])
    const type = Math.trunc(opt(a, 1, 1))
    if (type === 21) return isoWeek(d)
    // the day the week starts on (0 = Sunday); week 1 is the week 1 January is in
    const start = type === 1 || type === 17 ? 0 : type === 2 || type === 11 ? 1 : type >= 12 && type <= 16 ? type - 10 : -1
    if (start < 0) throw ERR.NUM
    const jan1 = ymdToSerial(serialToYmd(d).y, 1, 1)
    const lead = (serialToYmd(jan1).dow - start + 7) % 7
    return Math.floor((d - jan1 + lead) / 7) + 1
  }),
  // Google Sheets: a Unix time (seconds, 2: milliseconds, 3: microseconds) as a date, in UTC
  EPOCHTODATE: S(1, 2, (a) => {
    const unit = Math.trunc(opt(a, 1, 1))
    if (unit < 1 || unit > 3) throw ERR.NUM
    const t = num(a[0])
    if (t < 0) throw ERR.NUM
    return 25569 - (getDate1904() ? 1462 : 0) + t / (86400 * Math.pow(1000, unit - 1))
  }),
}

/**
 * The days of a list of holidays: numbers, and dates written as text ({"2006/1/2","2006/1/16"}). A text that is no date is
 * #VALUE!, in a range too: left out without a word, a day off would be missing (#1680). An empty cell is passed over.
 */
function holidays(v: Val, ev: Ev): number[] {
  const out: number[] = []
  const take = (x: Value, strict: boolean) => {
    if (x instanceof FormulaError) throw x
    if (typeof x === 'number') out.push(Math.floor(x))
    else if (typeof x === 'string') {
      const n = parseDateText(x.trim())
      if (n !== null) out.push(Math.floor(n))
      else if (x !== '') throw ERR.VALUE
    } else if (typeof x === 'boolean' && strict) throw ERR.VALUE
  }
  if (v instanceof RangeV) ev.forEach(v, (x) => take(x, false))
  else if (v instanceof UnionV) for (const rg of v.areas) ev.forEach(rg, (x) => take(x, false))
  else for (const row of ev.toArray(v)) for (const x of row) take(x, true)
  return out
}

/**
 * The days off of a week, by day (0 = Sunday): a number (1 Saturday-Sunday, 2 Sunday-Monday … 7 Friday-Saturday,
 * 11 Sunday only … 17 Saturday only) or seven characters, Monday first, `1` for a day off.
 * `allOff` takes seven days off (NETWORKDAYS.INTL counts 0; WORKDAY.INTL could never get there).
 */
function weekend(v: Value, allOff = false): boolean[] {
  const off = [false, false, false, false, false, false, false]
  if (v === null) v = 1
  if (typeof v === 'string') {
    if (!/^[01]{7}$/.test(v) || (v === '1111111' && !allOff)) throw ERR.VALUE
    for (let i = 0; i < 7; i++) if (v[i] === '1') off[(i + 1) % 7] = true
    return off
  }
  const n = Math.trunc(num(v))
  if (n >= 1 && n <= 7) {
    // 1: Saturday (6) and Sunday (0); each next number a day later
    off[(n + 5) % 7] = true
    off[(n + 6) % 7] = true
  } else if (n >= 11 && n <= 17) off[(n - 11) % 7] = true
  else throw ERR.NUM
  return off
}

/** the working day `n` working days after (before, when negative) `start` */
function workday(start: number, n: number, off: boolean[], holidays: number[]): number {
  const hol = new Set(holidays.map(Math.floor))
  const work = off.filter((x) => !x).length
  const step = n < 0 ? -1 : 1
  let left = Math.abs(n)
  let d = start
  // whole weeks at once while no holiday can be among them
  if (!hol.size) {
    const weeks = Math.floor(left / work)
    if (weeks > 1) {
      d += step * (weeks - 1) * 7
      left -= (weeks - 1) * work
    }
  }
  while (left > 0) {
    d += step
    if (d < 0 || d >= MAX_SERIAL) throw ERR.NUM
    if (!off[serialToYmd(d).dow] && !hol.has(d)) left--
  }
  return d
}

/** ISO 8601 week: weeks start on Monday, the first is the one holding the year's first Thursday */
function isoWeek(d: number): number {
  const dow = (serialToYmd(d).dow + 6) % 7
  // the Thursday of this week tells the year the week belongs to
  const thursday = d - dow + 3
  const jan1 = ymdToSerial(serialToYmd(thursday).y, 1, 1)
  return Math.floor((thursday - jan1) / 7) + 1
}
