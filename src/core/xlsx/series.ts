/**
 * The series a fill continues beyond numbers (Excel's own lists and its month steps): the names of days and months,
 * quarters, ordinals, and dates that are whole months apart.
 */
import { daysInMonth, serialToYmd, ymdToSerial } from './formula/dates'

/** English names, which every fill knows (short before long, as `May` is both) */
const ENGLISH = [
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
]

/** the names of the days and months in the language `tag`, for a fill to carry (`names` of the operation); undefined for English, and for a tag that is none */
export function seriesNames(tag: string | undefined): string[][] | undefined {
  if (!tag || /^en\b/i.test(tag)) return undefined
  try {
    const of = (n: number, opts: Intl.DateTimeFormatOptions, day: (i: number) => number) => {
      const f = new Intl.DateTimeFormat(tag, { ...opts, timeZone: 'UTC', calendar: 'gregory' })
      return Array.from({ length: n }, (_, i) => f.format(day(i)))
    }
    // (1 January 2023 is a Sunday)
    const day = (i: number) => Date.UTC(2023, 0, i + 1)
    const month = (i: number) => Date.UTC(2023, i, 1)
    return [of(7, { weekday: 'short' }, day), of(7, { weekday: 'long' }, day), of(12, { month: 'short' }, month), of(12, { month: 'long' }, month)]
  } catch {
    return undefined
  }
}

/** a name without the dot of its abbreviation ("janv."), which people leave out */
const undotted = (name: string) => name.replace(/\.$/, '')
const mod = (n: number, by: number) => ((n % by) + by) % by

/** one letter of an alphabet: what people write for themselves (Y, N, a grade). A Chinese or Korean character is a word */
const LETTER = /^[\p{Lu}\p{Ll}\p{Script=Arabic}\p{Script=Hebrew}]$/u

/**
 * Not the name of a day or a month: what reads as a number (`11`, the short month of Lithuanian and Bulgarian), as a
 * label with one (`P1`, `M11`, unlike `Tháng 11` or `11月`), or as a single letter (the short days of Estonian).
 */
const noName = (key: string): boolean => !/\p{L}/u.test(key) || (/\d$/.test(key) && (key.match(/\p{L}/gu)?.length ?? 0) < 3) || LETTER.test(key)

/** a name → the lists it is in, and its place there; the lists an operation brings (a language's, a peer's, a host's: checked) before the English ones */
export type NameIndex = Map<string, { list: string[]; i: number }[]>
export function nameIndex(given: unknown): NameIndex {
  const ok = (l: unknown): l is string[] => {
    if (!Array.isArray(l) || l.length < 2 || l.length > 12 || !l.every((x) => typeof x === 'string' && x.length > 0 && x.length <= 40)) return false
    const keys = l.map((x: string) => undotted(x).toLowerCase())
    return new Set(keys).size === l.length && !keys.some(noName)
  }
  const out: NameIndex = new Map()
  for (const list of [...(Array.isArray(given) ? given.slice(0, 8).filter(ok) : []), ...ENGLISH])
    list.forEach((name, i) => {
      for (const key of new Set([name.toLowerCase(), undotted(name).toLowerCase()])) out.set(key, [...(out.get(key) ?? []), { list, i }])
    })
  return out
}

/** `name` in the case `like` is written in: all small, all capitals, or its first letter a capital */
function inCaseOf(like: string, name: string): string {
  const [low, up] = [like.toLowerCase(), like.toUpperCase()]
  if (like === low) return like === up ? name : name.toLowerCase()
  if (like === up) return name.toUpperCase()
  return like[0] === low[0] ? name : name[0].toUpperCase() + name.slice(1)
}

/**
 * Places on a circle of `n` (December is followed by January), at even steps: the place `k` steps after the last.
 * `repeat` when the steps are uneven, or none: Excel then repeats the cells.
 */
function around(at: number[], n: number, write: (i: number) => string): Next {
  const step = at.length > 1 ? mod(at[1] - at[0], n) : 1
  if (!step || at.some((x, i) => i > 1 && mod(x - at[i - 1], n) !== step)) return 'repeat'
  return (k) => write(mod(at[at.length - 1] + step * k, n))
}

/** the text `k` cells after the source, or that the source is repeated */
export type Next = ((k: number) => string) | 'repeat'

const QUARTERS = [
  // Q1, Qtr 1, Quarter 1, Q1 2026, Q1/26, Q1 FY26
  /^(?<a>(?:q|qtr|quarter) ?)(?<q>[1-4])(?:(?<b>[ /.'’_-]{1,3}(?:[fc]y ?)?)(?<y>\d{4}|\d\d))?(?<c>)$/i,
  // 2026 Q1, 2026Q1, FY26-Q1
  /^(?<a>(?:[fc]y ?)?)(?<y>\d{4}|\d\d)(?<b>[ /._-]{0,3}(?:q|qtr|quarter) ?)(?<q>[1-4])(?<c>)$/i,
  // 1Q, 1Q26, 1Q 2026
  /^(?<a>)(?<q>[1-4])(?<b>q(?:tr)?)(?:(?<c>[ /.'’_-]{0,3})(?<y>\d{4}|\d\d))?$/i,
]

/** two digits after a dot, a hyphen or an underscore number a question or a part (`Q1.01`, `Q1-10`): a year has four there, or says it is one (`Q1-FY26`, `Q1-'26`) */
const partNumber = (g: Record<string, string | undefined>) => {
  const between = (g.b ?? '') + (g.c ?? '')
  return g.y?.length === 2 && /[._-]/.test(between) && !/['’]|[fc]y/i.test((g.a ?? '') + between)
}

/** quarters: after the fourth the first, of the next year when they say one */
function quarters(texts: string[]): Next | null {
  for (const re of QUARTERS) {
    const first = re.exec(texts[0])?.groups
    if (!first || partNumber(first)) continue
    const { a, b = '', c = '', y } = first
    const at: number[] = []
    for (const t of texts) {
      const g = re.exec(t)?.groups
      if (!g || g.a !== a || (g.b ?? '') !== b || (g.c ?? '') !== c || g.y?.length !== y?.length) return null
      at.push(Number(g.y ?? 0) * 4 + Number(g.q) - 1)
    }
    const digits = y?.length ?? 0
    return around(at, 4 * 10 ** digits, (i) => {
      const [q, year] = [String((i % 4) + 1), digits ? String(Math.floor(i / 4)).padStart(digits, '0') : '']
      return re === QUARTERS[0] ? a + q + b + year : re === QUARTERS[1] ? a + year + b + q : q + b + c + year
    })
  }
  return null
}

/** the letters after a number in English: 1st, 2nd, 3rd, 4th, 11th */
const ordinal = (n: number) => (n % 100 > 10 && n % 100 < 14 ? 'th' : (['th', 'st', 'nd', 'rd'][n % 10] ?? 'th'))

/** an ordinal, alone or before a space and a word (`1st`, `1st Floor`). A text that ends in a number counts by that one (`1st Floor 2`) */
function ordinalIn(text: string): { n: number; letters: string; after: string } | null {
  const [, digits, letters, after = ''] = /^([1-9]\d{0,14})(st|nd|rd|th)(\s+[^\d\s].*)?$/is.exec(text) ?? []
  const n = Number(digits)
  return letters?.toLowerCase() === ordinal(n) && !/\d$/.test(after) ? { n, letters, after } : null
}

/** ordinals, with the same words after them: they count on, at the step they have (down to 0th, and up again, as text with a number does) */
function ordinals(texts: string[]): Next | null {
  const at: number[] = []
  const first = ordinalIn(texts[0])
  for (const t of texts) {
    const o = ordinalIn(t)
    if (!o || o.after !== first!.after) return null
    at.push(o.n)
  }
  const write = (n: number) => n + inCaseOf(first!.letters, ordinal(n)) + first!.after
  // (after the 4th Quarter comes the 1st)
  if (/^\s+quarter$/i.test(first!.after) && at.every((n) => n <= 4)) return around(at.map((n) => n - 1), 4, (i) => write(i + 1))
  const step = at.length > 1 ? at[1] - at[0] : 1
  if (!step || at.some((n, i) => i > 1 && n - at[i - 1] !== step)) return 'repeat'
  return (k) => write(Math.abs(at[at.length - 1] + step * k))
}

/** how texts go on when they are names of days or months, quarters or ordinals; null: they are none of these */
export function textSeries(texts: string[], names: NameIndex): Next | null {
  const found = texts.map((t) => (t.length <= 40 ? names.get(t.toLowerCase()) : undefined))
  // (a list that has them all: `April, May` are of the long names)
  for (const { list } of found[0] ?? []) {
    const at = found.map((f) => f?.find((x) => x.list === list)?.i ?? -1)
    if (at.includes(-1)) continue
    const bare = texts.some((t, j) => !t.endsWith('.') && list[at[j]].endsWith('.'))
    return around(at, list.length, (i) => inCaseOf(texts[0], bare ? undotted(list[i]) : list[i]))
  }
  return quarters(texts) ?? ordinals(texts)
}

/** what quarters have alike that are written in one form (`Q1 2026` and `Q3 2026`); undefined: no quarter */
function quarterForm(text: string): string | undefined {
  for (const [i, re] of QUARTERS.entries()) {
    const g = re.exec(text)?.groups
    if (g && !partNumber(g)) return JSON.stringify([i, g.a, g.b ?? '', g.c ?? '', g.y?.length ?? 0])
  }
}

/** a text that counts up by the whole number it ends in (`Item 1`), or else begins with, before a space and a word (`2 pcs`) */
export interface NumberedText {
  before: string
  digits: string
  after: string
}
/** (more than 15 digits are no number; `1 1/2 cups` and `2.5 kg` begin with none that is whole) */
export function numberedText(text: string): NumberedText | null {
  const end = /^(.*\D)?(\d{1,15})$/s.exec(text)
  if (end) return { before: end[1] ?? '', digits: end[2], after: '' }
  const start = /^(\d{1,15})(\s+[^\d\s].*)$/s.exec(text)
  return start && { before: '', digits: start[1], after: start[2] }
}

/** whether numbers are at the same distance, each from the one before it */
export function evenSteps(nums: number[]): boolean {
  const tiny = 1e-9 * nums.reduce((m, n) => Math.max(m, Math.abs(n)), 1)
  return nums.every((n, i) => i < 2 || Math.abs(n - nums[i - 1] - (nums[1] - nums[0])) <= tiny)
}

/** what comes before the number a text ends in (null: it ends in none) */
const stemOf = (text: string): string | null => {
  const m = numberedText(text)
  return m && !m.after ? m.before : null
}

/** the places of `texts` by what `keys` says of each */
function placesBy<K>(texts: (string | null)[], from: Iterable<number>, keys: (text: string) => K[]): Map<K, number[]> {
  const m = new Map<K, number[]>()
  for (const i of from) for (const k of keys(texts[i]!)) m.has(k) ? m.get(k)!.push(i) : m.set(k, [i])
  return m
}

/**
 * The names, quarters and ordinals that go on together among other cells (`Jan`, nothing, `Feb`, nothing): two or more
 * of a kind at an even step, by their places in `texts` (null: no text), and how they go on. One by itself is a word
 * like any other, unless the cells beside it are empty (`lone`); so are those at uneven steps.
 */
export function seriesAmong(texts: (string | null)[], names: NameIndex, lone: boolean): { at: number[]; next: (k: number) => string }[] {
  const out: { at: number[]; next: (k: number) => string }[] = []
  const left = new Set(texts.flatMap((t, i) => (t === null ? [] : [i])))
  const take = (at: number[]) => {
    const next = at.length > (lone ? 0 : 1) ? textSeries(at.map((i) => texts[i]!), names) : null
    if (!next || next === 'repeat') return
    out.push({ at, next })
    for (const i of at) left.delete(i)
  }
  // (`May` is of two lists: the one that has most of the names is theirs)
  const lists = placesBy(texts, left, (t) => (t.length <= 40 ? (names.get(t.toLowerCase()) ?? []).map((x) => x.list) : []))
  const seen = new Set<number>()
  for (const at of [...lists.values()].sort((a, b) => b.length - a.length)) {
    const own = at.filter((i) => !seen.has(i))
    if (own.length < 2 && !lone) continue
    take(own)
    for (const i of own) seen.add(i)
  }
  // (`Q4 2026`, `Q1 2027` differ in what comes before the year; `Q1, Q2, Q5` are numbered questions, all of them)
  const stems = placesBy(texts, left, (t) => [stemOf(t)])
  for (const [form, at] of placesBy(texts, left, (t) => [quarterForm(t)])) {
    if (form === undefined) continue
    const mine = placesBy(texts, at, (t) => [stemOf(t)])
    if ([...mine].every(([stem, l]) => stem === null || l.length === stems.get(stem)!.length)) take(at)
  }
  // (those with the same words: `1st Floor`, `1st Room`, `2nd Floor`, `2nd Room`)
  for (const [words, at] of placesBy(texts, left, (t) => [ordinalIn(t)?.after])) if (words !== undefined) take(at)
  return out
}

/** the last day a sheet can show, 31 December 9999 (1900 or 1904 days) */
const lastDay = () => ymdToSerial(9999, 12, 31)

/**
 * Dates the same number of months apart, all on the same day of the month (which they keep: 28 Feb of two years, then
 * 28 Feb of a leap year), or else all on the last one: the serial `k`
 * steps after the last (null past the days there are). null: no such dates. In the date system set (`setDate1904`).
 */
export function monthSeries(serials: number[]): ((k: number) => number | null) | null {
  if (serials.length < 2) return null
  const time = serials[0] - Math.floor(serials[0])
  if (serials.some((n) => n < 1 || Math.abs(n - Math.floor(n) - time) > 1e-6)) return null
  const days = serials.map((n) => serialToYmd(n))
  const month = days.map((p) => p.y * 12 + p.m - 1)
  const step = month[1] - month[0]
  if (!step || month.some((m, i) => i > 1 && m - month[i - 1] !== step)) return null
  const ends = days.some((p) => p.d !== days[0].d)
  if (ends && days.some((p) => p.d !== daysInMonth(p.y, p.m))) return null
  return (k) => {
    const m = month[month.length - 1] + step * k
    const [y, of] = [Math.floor(m / 12), mod(m, 12) + 1]
    // (the 30th of February is its last day, and the 30th again in March)
    const n = y < 1900 || y > 9999 ? -1 : ymdToSerial(y, of, ends ? daysInMonth(y, of) : Math.min(days[0].d, daysInMonth(y, of)))
    return n < 1 || n > lastDay() ? null : n + time
  }
}
