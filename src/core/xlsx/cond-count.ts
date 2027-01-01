/**
 * Which cells Duplicate and Unique Values take for the same. Excel counts a value in the range as COUNTIF does with the
 * value of the cell as its condition, but for `<5` and `=a`, which are texts here: a text with `*` or `?` is a pattern
 * (`a*` is there twice beside `abc`, which is there once). What is written here was measured in Excel.
 */
import { wildcard } from './formula/values'

/** the letters lower case alone makes equal, and nothing else: what most texts are made of (Latin, Vietnamese, Cyrillic) */
const SIMPLE = /^[\x00-\x7f\u00c0-\u00de\u00e0-\u012f\u0131\u0134-\u013e\u0141-\u0148\u014a-\u017e\u01a0\u01a1\u01af\u01b0\u1ea0-\u1eff\u0400-\u04ff]*$/
/** characters that are not seen. Those that end a text count, one as good as another; the fillers of Hangul always do */
const UNSEEN = /(?![\u115f\u1160])\p{Default_Ignorable_Code_Point}/gu
const UNSEEN_END = /(?:(?![\u115f\u1160\u3164\uffa0])\p{Default_Ignorable_Code_Point})+$/u
/** a small letter as its other forms are compared: katakana as hiragana, the sigma at the end of a word as any */
const plainForm = (s: string) => s.replace(/[\u30a1-\u30f6\u30fd\u30fe]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0x60)).replace(/ς/g, 'σ')

/**
 * The same for texts Excel takes for equal: whatever the case, the width or the form of their letters (`Ａ`, `ﬁ`,
 * `x²`), how an accent is written, a no-break space, characters in it that are not seen; `ß` is `ss`. An accent counts, and
 * so does `æ`, which is not `ae`.
 */
export function textKey(s: string): string {
  if (SIMPLE.test(s)) return s.toLowerCase()
  const end = UNSEEN_END.exec(s)?.[0] ?? ''
  const seen = s.slice(0, s.length - end.length)
  return plainForm(seen.normalize('NFKC').toLowerCase()).replace(/ß/g, 'ss').replace(UNSEEN, '') + '\u200b'.repeat([...end].length)
}

/**
 * A text as a pattern compares it: character by character, so `ß` is one, and an accent written by itself is one too.
 * `sign`: what stands before a wide `＊`, `？` or `～`, which is no wildcard in a pattern but the character itself.
 */
function byUnit(s: string, sign = ''): string {
  if (SIMPLE.test(s)) return s.toLowerCase()
  const one = (c: string, as: string) => (as.length !== 1 ? c : as !== c && '*?~'.includes(as) ? sign + as : as)
  let out = ''
  for (const c of s.split('')) {
    const wide = one(c, c.normalize('NFKC'))
    out += plainForm(one(wide, wide.toLowerCase()))
  }
  return out
}

/** whether a text of a cell is a pattern: one with `~` alone is a text like others */
export const isPattern = (s: string) => /[*?]/.test(s)
/** characters of a pattern past which COUNTIF takes none: such a cell is there not even once */
const MAX_PATTERN = 255

/**
 * As many texts are tried for the patterns of a range, all of them together: this is what `* 17 *` in each of 20,000
 * rows would take 400 million of. A number of texts, not a time: what a cell shows may not depend on the computer.
 */
const MAX_TRIED = 10_000_000
/** so few that begin as the pattern does are tried without asking which end as it does */
const FEW = 100

const backwards = (s: string) => s.split('').reverse().join('')

/** those of the ascending `list` that begin with `head`: from which on, and up to which */
function beginning(list: string[], head: string): [number, number] {
  const first = (past: (start: string) => boolean) => {
    let [lo, hi] = [0, list.length]
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (past(list[mid].slice(0, head.length))) hi = mid
      else lo = mid + 1
    }
    return lo
  }
  return [first((t) => t >= head), first((t) => t > head)]
}

/** The texts of a range, for how many a pattern fits */
export class Texts {
  /** how often each is there: a long text in every row is held once, not once a row */
  private readonly times = new Map<string, number>()
  /** each once, in order, and written backwards in order: what a pattern fits begins and ends as it does */
  private readonly texts: string[]
  private ends?: string[]
  /** as many are tried for one pattern */
  private readonly most: number
  private readonly found = new Map<string, number | undefined>()

  constructor(texts: string[]) {
    const each = new Map<string, number>()
    for (const t of texts) each.set(t, (each.get(t) ?? 0) + 1)
    let patterns = 0
    for (const [t, n] of each) {
      const unit = byUnit(t)
      this.times.set(unit, (this.times.get(unit) ?? 0) + n)
      if (isPattern(t)) patterns++
    }
    this.texts = [...this.times.keys()].sort()
    this.most = Math.floor(MAX_TRIED / patterns)
  }

  /** how many texts `pattern` fits: 0, 1, or 2 for more; undefined: too many would have to be tried (see `MAX_TRIED`) */
  fit(pattern: string): number | undefined {
    if (pattern.length > MAX_PATTERN) return 0
    // (`~` before another character than the three it stands before in a pattern is not read)
    const p = byUnit(pattern.replace(/~([*?~]?)/g, (_, c: string) => (c ? `~${c}` : '')), '~')
    if (!this.found.has(p)) this.found.set(p, this.count(p))
    return this.found.get(p)
  }

  private count(p: string): number | undefined {
    // what the pattern says between its wildcards
    const parts = ['']
    for (const x of p.match(/~[*?~]|[^]/g) ?? []) {
      if (x === '*' || x === '?') parts.push('')
      else parts[parts.length - 1] += x.length > 1 ? x[1] : x
    }
    let list = this.texts
    let [from, to] = beginning(list, parts[0])
    if (to - from > FEW) {
      this.ends ??= this.texts.map(backwards).sort()
      const [a, b] = beginning(this.ends, backwards(parts[parts.length - 1]))
      if (b - a < to - from) [list, from, to] = [this.ends, a, b]
    }
    const { test } = wildcard(p)
    let n = 0
    // (most of them are told by the longest part, without the pattern being gone through)
    const most = parts.reduce((x, y) => (y.length > x.length ? y : x))
    const part = list === this.texts ? most : backwards(most)
    const end = Math.min(to, from + this.most)
    for (let i = from; i < end && n < 2; i++) {
      if (!list[i].includes(part)) continue
      const text = list === this.texts ? list[i] : backwards(list[i])
      if (test(text)) n += this.times.get(text)!
    }
    return n < 2 && end < to ? undefined : Math.min(n, 2)
  }
}
