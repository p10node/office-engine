/**
 * Dates and times typed by a person, read in a locale as Excel reads them: the order of day and month, the separator
 * and the month names are the locale's, as `Intl.DateTimeFormat` gives them. Its date data differs between browsers,
 * between them and a server, and between versions of one, so a text is read where it is typed and nowhere else: a
 * shared cell edit carries what was read there (`CellInput.read`).
 * What is not certainly a date or a time stays text. (Formulas and text files have readers of their own.)
 */
import { inputLocale, numberSyntax, readTyped } from '../number-input'
import { parseTime, year2 } from './formula/dates'
import { isDateFormat, type ShownSigns } from './numfmt'

export interface DateContext {
  date1904: boolean
  /** the BCP 47 tag it is typed in (undefined: day before month, English month names) */
  locale?: string
  /**
   * The year of a date typed without one. 0: not typed now (the fields of a text file, an edit made by an older
   * version): only `yyyy-mm-dd` and `d/m/yyyy` are read, whatever the locale.
   */
  year: number
}

export interface TypedDate {
  serial: number
  /** the format that shows it, for a cell that has none */
  fmt: string
}

interface DateSyntax {
  dayFirst: boolean
  /** the separator of the locale's short date */
  sep: string
  /** the format code of its short date */
  short: string
  /** what its short date ends with after the year ("." in "23.11.2025.", "г." in Bulgarian), '' for nothing */
  tail: string
  /** month names, lower case, without a closing dot */
  months: Map<string, number>
  /** "Jan 5" as well as "5 Jan" */
  monthFirstNames: boolean
  /** 2025年1月2日 and 1月2日 */
  cjk: boolean
  /** the time of day is typed with AM / PM */
  twelveHour: boolean
}

const ENGLISH = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december']
const englishMonths = (): [string, number][] => [...ENGLISH.flatMap((m, i): [string, number][] => [[m, i + 1], [m.slice(0, 3), i + 1]]), ['sept', 9]]

/** what is read without a locale: the order `dd/mm/yyyy` the engine always read, and English */
const NONE: DateSyntax = { dayFirst: true, sep: '/', short: 'dd/mm/yyyy', tail: '', months: new Map(englishMonths()), monthFirstNames: true, cjk: false, twelveHour: false }

/** what was taken from `Intl`, by locale (exported for a test to give two replicas different date data) */
export const syntaxes = new Map<string, DateSyntax>()

export function dateSyntax(locale?: string): DateSyntax {
  const tag = inputLocale(locale)
  if (!tag) return NONE
  let s = syntaxes.get(tag)
  if (!s) syntaxes.set(tag, (s = syntaxOf(tag)))
  return s
}

function syntaxOf(tag: string): DateSyntax {
  // (the calendar of the file and its digits, not the locale's own: Thai and Persian dates count other years)
  const loc = new Intl.Locale(tag, { calendar: 'gregory', numberingSystem: 'latn' })
  const format = (o: Intl.DateTimeFormatOptions) => new Intl.DateTimeFormat(loc, { ...o, timeZone: 'UTC' })
  const parts = format({ dateStyle: 'short' }).formatToParts(Date.UTC(2001, 0, 2))
  let short = ''
  let sep = ''
  const order: string[] = []
  let tail = ''
  for (const p of parts) {
    const value = p.value.replace(/[\u061c\u200e\u200f]/g, '')
    if (p.type === 'year') short += 'yyyy'
    else if (p.type === 'month') short += value.length > 1 ? 'mm' : 'm'
    else if (p.type === 'day') short += value.length > 1 ? 'dd' : 'd'
    else {
      if (order.length === 1) sep = value.trim()
      if (order.length === 3) tail = value.trim()
      short += /^[-/. ]*$/.test(value) ? value : `"${value}"`
      continue
    }
    order.push(p.type)
  }
  const lang = loc.language
  const months = new Map(lang === 'en' ? englishMonths() : [])
  const cjk = lang === 'zh' || lang === 'ja'
  for (const month of cjk ? [] : ['long', 'short'] as const) {
    for (let m = 0; m < 12; m++) {
      const at = Date.UTC(2001, m, 2)
      // (alone, and as it stands in a date: "März" and "Mär")
      for (const o of [{ month }, { month, day: 'numeric', year: 'numeric' }] as const) {
        const name = format(o).formatToParts(at).find((p) => p.type === 'month')?.value.toLowerCase().replace(/\.$/, '')
        if (name && /^\p{L}+$/u.test(name)) months.set(name, m + 1)
      }
    }
  }
  const dayFirst = order.indexOf('day') < order.indexOf('month')
  const hour = new Intl.DateTimeFormat(loc, { hour: 'numeric' }).resolvedOptions().hourCycle
  return { dayFirst, sep, short, tail, months, monthFirstNames: lang === 'en' || !dayFirst, cjk, twelveHour: lang === 'en' && (hour === 'h12' || hour === 'h11') }
}

/**
 * Which of day and month comes first where `locale` writes a date (`OpenParams.dateOrder`); undefined: no locale, and one
 * that writes the year first, which says nothing of a date with the year last.
 */
export const dateOrderOf = (locale?: string): 'dmy' | 'mdy' | undefined =>
  !inputLocale(locale) || dateSyntax(locale).short[0] === 'y' ? undefined : dateSyntax(locale).dayFirst ? 'dmy' : 'mdy'

/** the signs cells are shown with in `locale`: those what is typed there is read with. Undefined: no locale */
export function shownSigns(locale?: string | null): ShownSigns | undefined {
  const tag = inputLocale(locale)
  if (!tag) return undefined
  const { decimal, group } = numberSyntax(tag)
  // (a number is not broken at the space between its thousands)
  const sep = group[0] === ' ' ? '\u00a0' : (group[0] ?? '')
  return { decimal, group: sep, date: dateSyntax(tag).short }
}

/** the serial of a day of the calendar; undefined for no day, and for those before March 1900 (see below) */
function daySerial(y: number, mo: number, d: number, date1904: boolean): number | undefined {
  if (y < (date1904 ? 1904 : 1900) || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > new Date(Date.UTC(y, mo, 0)).getUTCDate()) return undefined
  // a workbook counting its dates from 1904 holds them 1462 days lower
  const serial = Date.UTC(y, mo - 1, d) / 86400000 + 25569 - (date1904 ? 1462 : 0)
  // (the dates before March 1900 are off by the day Excel adds to February 1900: left as text)
  return !date1904 && serial < 61 ? undefined : serial
}

/** the format of a duration typed: it counts the hours on, where one of a time of day runs round (40:00 is not 16:00) */
export const DURATION = '[h]:mm:ss'

/** whether `fmt` counts hours, minutes or seconds on */
export const countsOn = (fmt: string): boolean => /\[[hms]+\]/i.test(fmt.replace(/"[^"]*"|\\./g, ''))

/** whether a date format shows hours, minutes or seconds and no day, month or year (`m` beside hours or seconds is minutes) */
export const timeOnly = (fmt: string): boolean => {
  const f = fmt.replace(/"[^"]*"|\\.|[_*]./g, '').replace(/\[(?![hms]+\])[^\]]*\]/gi, '')
  return /[hs]|\[m/i.test(f) && !/[dyebg]/i.test(f.replace(/general/gi, ''))
}

/**
 * h:mm, h:mm:ss, with AM / PM (or A / P) after a space, and an hour alone with AM / PM: the fraction of the day, and its
 * format. From 24:00 on, up to the 9999 hours Excel takes, it is a duration: days and a part of one, in a format that
 * counts the hours on.
 */
function timeInput(t: string): TypedDate | undefined {
  const m = /^(?:(?:\d{1,2}|[1-9]\d{2,3}):[0-5]\d(:\d{2})?(\s+[ap]m?)?|\d{1,2}(\s+[ap]m))$/i.exec(t)
  const serial = m && parseTime(t)
  if (!m || serial === null) return undefined
  return serial >= 1 ? { serial, fmt: DURATION } : { serial, fmt: `h:mm${m[1] ? ':ss' : ''}${m[2] || m[3] ? ' AM/PM' : ''}` }
}

/** `-1:30`, `-40:00:15`: fewer hours than none, in a format that counts them (LibreOffice and Google Sheets show a time of day in any other) */
function fewerHours(t: string): TypedDate | undefined {
  const time = /^-\d[\d:]*$/.test(t) ? timeInput(t.slice(1)) : undefined
  return time && { serial: 0 - time.serial, fmt: t.split(':').length > 2 || time.serial >= 1 ? DURATION : '[h]:mm' }
}

/** a day without its time: the parts, its format, and whether it is one of the forms read in a text file too */
function dayInput(t: string, ctx: DateContext, s: DateSyntax): TypedDate | undefined {
  const typed = ctx.year !== 0
  const day = (y: number, mo: number, d: number, fmt: string): TypedDate | undefined => {
    const serial = daySerial(y, mo, d, ctx.date1904)
    return serial === undefined ? undefined : { serial, fmt }
  }
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t)
  if (m) return day(Number(m[1]), Number(m[2]), Number(m[3]), 'yyyy-mm-dd')
  // "/" in every locale, the locale's own separator ("2.1.2025" in German), and a dash where the day comes first
  const seps = '/' + (typed && s.sep === '.' ? '|\\.\\s?' : '') + (typed && (s.sep === '-' || s.dayFirst) ? '|-' : '')
  m = new RegExp(`^(\\d{4})(${seps})(\\d{1,2})\\2(\\d{1,2})\\.?$`).exec(t)
  // (with the locale's separator only where the locale writes the year first: "2024.1.2" elsewhere may be a version)
  if (m && typed && (m[2] === '/' ? !t.endsWith('.') : s.short.startsWith('yyyy'))) return day(Number(m[1]), Number(m[3]), Number(m[4]), 'yyyy/mm/dd')
  // (after a year, what the locale's short date ends with: "23.11.2025." in Croatian)
  const tail = typed && s.tail ? `(?:\\s*${s.tail.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')})?` : ''
  m = new RegExp(`^(\\d{1,2})(${seps})(\\d{1,2})(?:\\2(\\d{4}|\\d{2})${tail})?$`).exec(t)
  if (m) {
    const [a, b] = [Number(m[1]), Number(m[3])]
    // (without its year only "1/2": "1.2" is a number or a version)
    if (m[4] === undefined && (!typed || m[2] !== '/')) return undefined
    if (m[4]?.length === 2 && !typed) return undefined
    // (with a dash that is not the locale's only a full date: "10-11-12" is a number of a part)
    if (m[2] === '-' && s.sep !== '-' && m[4]?.length !== 4) return undefined
    const y = m[4] === undefined ? ctx.year : year2(m[4])
    const dayFirst = typed ? s.dayFirst : true
    let [d, mo] = dayFirst ? [a, b] : [b, a]
    let swapped = false
    // The other order when only that one is a date: of a full date (13/2/2025 in en-US), and without a locale, where
    // nothing says which order was meant.
    if (mo > 12 && d <= 12 && (m[4]?.length === 4 || s === NONE)) {
      ;[d, mo] = [mo, d]
      swapped = true
    }
    const full = typed && s !== NONE ? s.short : swapped ? 'mm/dd/yyyy' : 'dd/mm/yyyy'
    return day(y, mo, d, m[4] === undefined ? 'd-mmm' : full)
  }
  if (!typed) return undefined
  // 1/2026: the first of the month (a year of our time: `1/5000` is a scale)
  m = /^(\d{1,2})\/((?:19|20)\d{2})$/.exec(t)
  if (m) return day(Number(m[2]), Number(m[1]), 1, 'mmm-yy')
  if (s.cjk) {
    m = /^(?:(\d{4})年)?(\d{1,2})月(\d{1,2})日$/.exec(t)
    if (m) return day(m[1] ? Number(m[1]) : ctx.year, Number(m[2]), Number(m[3]), m[1] ? 'yyyy"年"m"月"d"日"' : 'm"月"d"日"')
  }
  // 5 Jan, 5-Jan-2025, 5. März 2025
  // (an abbreviation is closed by a dot where dates are written with dots: "5. Jan. 2025")
  const dot = s.sep === '.' ? '\\.?' : ''
  m = new RegExp(`^(\\d{1,2})(?:${s.sep === '.' ? '\\.\\s?|' : ''}[-/]|\\s+)(\\p{L}+)${dot}(?:(?:\\s*,\\s*|[-/]|\\s+)(\\d{4}|\\d{2}))?$`, 'u').exec(t)
  let name = m?.[2]
  let [d, y] = [m?.[1], m?.[3]]
  if (!m && s.monthFirstNames) {
    // Jan 5, January 5, 2025
    m = new RegExp(`^(\\p{L}+)${dot}(?:\\s+|[-/])(\\d{1,2})(?:(?:\\s*,\\s*|[-/]|\\s+)(\\d{4}|\\d{2}))?$`, 'u').exec(t)
    ;[name, d, y] = [m?.[1], m?.[2], m?.[3]]
  }
  const mo = name && s.months.get(name.toLowerCase())
  return mo ? day(y ? year2(y) : ctx.year, mo, Number(d), y ? 'd-mmm-yy' : 'd-mmm') : undefined
}

/**
 * A date, a time of day or both, typed: its serial number and the format that shows it. Undefined for what is none
 * (31/02/2024, 15/15/2024, 12:60): it stays text, never another date.
 */
export function readDateTime(t: string, ctx: DateContext): TypedDate | undefined {
  // (what is not typed now is read the same everywhere: without the locale)
  const s = ctx.year !== 0 ? dateSyntax(ctx.locale) : NONE
  if (ctx.year !== 0) {
    const time = timeInput(t) ?? fewerHours(t)
    if (time) return time
  }
  const whole = dayInput(t, ctx, s)
  if (whole) return whole
  // a day, then the time (an ISO date also with a "T" between them)
  const m = /^(.+?)(?: |(?<=^\d{4}-\d{1,2}-\d{1,2})T)(\d{1,2}(?::\d{2}(?::\d{2})?(?:\s+[ap]m?)?|\s+[ap]m))$/i.exec(t)
  if (!m) return undefined
  const day = dayInput(m[1], ctx, s)
  const time = timeInput(m[2])
  // (a day without its year takes no time, and no day takes 25 hours)
  if (!day || !time || time.serial >= 1 || !/y/.test(day.fmt) || (ctx.year === 0 && /[ap]/i.test(m[2]))) return undefined
  const [hm, ampm] = [time.fmt.replace(' AM/PM', ''), time.fmt.endsWith('AM/PM')]
  const local = s !== NONE && ctx.year !== 0 && day.fmt === s.short
  // (the day and the part of it, as Excel adds them up: a lookup compares to the last bit)
  const serial = day.serial + Math.round(time.serial * 86400) / 86400
  return { serial, fmt: `${day.fmt} ${local ? hm : 'h' + hm}${ampm ? ' AM/PM' : ''}` }
}

/**
 * What the editor of a cell holding a date or a time starts with, so that entering it again gives the same value:
 * in a locale the short date with its time, or the time alone, as Excel shows them; without one the text the cell
 * shows. Each is read back before it is given, and where it is not the value again `yyyy-mm-dd` (or `hh:mm:ss`),
 * which is read in every locale, stands instead. A duration is its hours, minutes and seconds (`40:00:00`) where the
 * cell shows it as what would be read as another time: `90:30` for minutes and seconds, 16:00 for 40 hours. Undefined:
 * keep what the cell shows (a number that is no date of the calendar, a duration that reads back); of a negative one:
 * it has no text but its number.
 */
export function dateEditText(serial: number, fmt: string, shown: string, ctx: DateContext): string | undefined {
  // (what is in brackets is a color, a currency or a locale here: `[Red]` has no day)
  const code = fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')
  if (!isDateFormat(fmt)) return undefined
  const s = dateSyntax(ctx.locale)
  // (to the second, which is what a time is typed to; a cell reads a number first)
  const total = Math.round(serial * 86400)
  const reads = (text: string) => !readTyped(text, ctx.locale) && Math.round((readDateTime(text, ctx)?.serial ?? NaN) * 86400) === total
  if (serial < 0) {
    const secs = -total
    const text = `-${Math.floor(secs / 3600)}:${String(Math.floor(secs / 60) % 60).padStart(2, '0')}:${String(secs % 60).padStart(2, '0')}`
    return timeOnly(fmt) ? [shown, text].find(reads) : undefined
  }
  if (s === NONE && reads(shown)) return shown
  const days = Math.floor(total / 86400)
  const secs = total - days * 86400
  const two = (n: number) => String(n).padStart(2, '0')
  const [h, mi, sec] = [Math.floor(secs / 3600), Math.floor(secs / 60) % 60, secs % 60]
  const clock = `${two(h)}:${two(mi)}:${two(sec)}`
  const hours = `${days * 24 + h}:${two(mi)}:${two(sec)}`
  if (countsOn(fmt)) return reads(shown) ? undefined : [hours].find(reads)
  const time = s.twelveHour ? `${h % 12 || 12}:${two(mi)}:${two(sec)} ${h < 12 ? 'AM' : 'PM'}` : clock
  if (days === 0 && /[hs]/i.test(code)) return [time, clock].find(reads)
  const at = new Date((days - 25569 + (ctx.date1904 ? 1462 : 0)) * 86400000)
  const [y, mo, d] = [at.getUTCFullYear(), at.getUTCMonth() + 1, at.getUTCDate()]
  if (daySerial(y, mo, d, ctx.date1904) !== days) return /[hs]/i.test(code) && !/[yd]/i.test(code) ? [hours].find(reads) : undefined
  const part: Record<string, string> = { yyyy: String(y), mm: two(mo), m: String(mo), dd: two(d), d: String(d) }
  const local = s.short.replace(/"([^"]*)"|yyyy|mm|m|dd|d/g, (k, lit: string | undefined) => lit ?? part[k])
  const iso = `${y}-${two(mo)}-${two(d)}`
  return (s === NONE ? [] : [secs ? `${local} ${time}` : local]).concat(secs ? `${iso} ${clock}` : iso).find(reads)
}

/** whether `v` in the format `fmt` is a day of a calendar, not a number, a time of day or a duration */
const isDay = (v: number, fmt: string | undefined): boolean =>
  !!fmt && isDateFormat(fmt) && !countsOn(fmt) && (v >= 1 || /[yd]/i.test(fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')))

/** the days from 1900 to 1904, the two years a workbook may count from */
const YEARS = 1462

/** A number of a workbook counting from 1904 as other programs count it, from 1900: a day moves, a time of day and a duration stay. */
export const serialFrom1900 = (v: number, fmt: string | undefined, date1904: boolean): number => (date1904 && isDay(v, fmt) ? v + YEARS : v)

/** The other way: undefined for a day such a workbook does not have, before 1904. */
export const serialFrom1904 = (v: number, fmt: string | undefined): number | undefined => (!isDay(v, fmt) ? v : v < YEARS ? undefined : v - YEARS)
