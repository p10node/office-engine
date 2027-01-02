/**
 * The criteria of a filter column that are not set here (a comparison, dates by year, month or day, a top 10, above
 * average): kept in the file as read, and evaluated for the rows of which the file does not say whether they hide them.
 */
import { serialSeconds, serialToYmd } from './formula/dates'
import { compareNumbers, compareText, isPattern, wildcard } from './formula/values'

export type Criterion =
  /** `>= 10`, `begins with A` (wildcards), one or two of them */
  | { custom: { op: string; val: string }[]; and: boolean }
  /** dates of a year, a month of it…: as many of the numbers as its grouping says; and values as shown ('' blank) */
  | { dates: number[][]; shown: string[] }
  /** a number between two (a top 10, an average, a day, a month: as the file has it worked out) */
  | { min?: number; max?: number; open?: boolean }
  /** every January, every first quarter: the months */
  | { months: number[] }

type Attrs = Record<string, string | undefined>
const yes = (v: string | undefined, or = false) => (v === undefined ? or : v === '1' || v === 'true')
const numberOf = (v: string | undefined) => (v?.trim() && Number.isFinite(Number(v)) ? Number(v) : undefined)

const PARTS = ['year', 'month', 'day', 'hour', 'minute', 'second']

/** `<dateGroupItem>`: undefined when it does not say what its grouping needs */
export function dateGroup(a: Attrs): number[] | undefined {
  const n = PARTS.indexOf(a.dateTimeGrouping ?? '') + 1
  const out = PARTS.slice(0, n).map((p) => numberOf(a[p]))
  return n && out.every((x) => x !== undefined) ? (out as number[]) : undefined
}

/** `<top10>`, `<dynamicFilter>`: undefined for what cannot be told from what the file says */
export function limits(name: string, a: Attrs): Criterion | undefined {
  if (name === 'top10') {
    const at = numberOf(a.filterVal)
    return at === undefined ? undefined : yes(a.top, true) ? { min: at } : { max: at }
  }
  const [val, max] = [numberOf(a.val), numberOf(a.maxVal)]
  const type = a.type ?? ''
  if (type === 'aboveAverage' || type === 'belowAverage') return val === undefined ? undefined : type === 'aboveAverage' ? { min: val, open: true } : { max: val, open: true }
  const [, unit, n] = /^([QM])(\d{1,2})$/.exec(type) ?? []
  if (unit === 'M' && +n >= 1 && +n <= 12) return { months: [+n] }
  if (unit === 'Q' && +n >= 1 && +n <= 4) return { months: [+n * 3 - 2, +n * 3 - 1, +n * 3] }
  // (a day, a week, a month, a year: from its first moment to that of the next)
  return val === undefined || max === undefined ? undefined : { min: val, max: max - 1e-9 }
}

/** the day a number shows as: a time that rounds to midnight is the next day's */
const shownDay = (num: number) => (serialSeconds(num) === 0 ? Math.round(num) : num)

/** a test of one cell by what it shows and the number behind it (NaN: it is none); `date1904`: the workbook's date system */
export function criterionTest(c: Criterion, date1904: boolean): (text: string, num: number) => boolean {
  if ('custom' in c) {
    const tests = c.custom.map(({ op, val }) => customTest(op, val))
    return (text, num) => (c.and ? tests.every((t) => t(text, num)) : tests.some((t) => t(text, num)))
  }
  if ('dates' in c) {
    const shown = new Set(c.shown.map((v) => v.toLowerCase()))
    const keys = new Set(c.dates.map((d) => d.join()))
    const lengths = [...new Set(c.dates.map((d) => d.length))]
    return (text, num) => {
      if (shown.has(text.toLowerCase())) return true
      if (!(num >= 0)) return false
      const sec = serialSeconds(num)
      const { y, m, d } = serialToYmd(shownDay(num), date1904)
      const parts = [y, m, d, Math.floor(sec / 3600), Math.floor(sec / 60) % 60, sec % 60]
      return lengths.some((n) => keys.has(parts.slice(0, n).join()))
    }
  }
  if ('months' in c) return (_, num) => num >= 0 && c.months.includes(serialToYmd(shownDay(num), date1904).m)
  const { min, max, open } = c
  const within = (d: number) => (open ? d > 0 : d >= 0)
  return (_, num) => !Number.isNaN(num) && (min === undefined || within(compareNumbers(num, min))) && (max === undefined || within(compareNumbers(max, num)))
}

function customTest(op: string, val: string): (text: string, num: number) => boolean {
  const n = numberOf(val)
  // (numbers as a formula compares them: 0.1+0.2 is `= 0.3`, and not `> 0.3`)
  const same = (num: number) => n !== undefined && !Number.isNaN(num) && compareNumbers(num, n) === 0
  if (op === 'equal' || op === 'notEqual') {
    const is = op === 'equal'
    // (a blank cell: Excel writes a space for it)
    if (!val.trim()) return (text) => !text === is
    const re = isPattern(val) ? wildcard(val) : undefined
    const low = val.toLowerCase()
    // (a number kept as text is `equal` to the number and `notEqual` to it alike, as for COUNTIF)
    if (!is && n !== undefined) return (text, num) => !same(num) && (Number.isNaN(num) || text.toLowerCase() !== low)
    return (text, num) => (re ? Number.isNaN(num) && re.test(text) : same(num) || text.toLowerCase() === low) === is
  }
  const holds = (d: number) => (op === 'greaterThan' ? d > 0 : op === 'greaterThanOrEqual' ? d >= 0 : op === 'lessThan' ? d < 0 : d <= 0)
  if (n !== undefined) return (_, num) => !Number.isNaN(num) && holds(compareNumbers(num, n))
  // (texts by their order; a number is neither before nor after a text)
  return (text, num) => !!text && Number.isNaN(num) && holds(compareText(text, val))
}
