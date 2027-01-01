/**
 * The cells of a rule that is on many ranges (rules cut up by years of copying are on thousands): kept so that what is
 * on a row or a cell is found without going through them all.
 */
import type { Range } from './types'

/** columns (or rows) from the first to the last, apart from one another and in order */
export type Span = [number, number]

/** by row, then column */
export const byTop = (a: Range, b: Range) => a.r0 - b.r0 || a.c0 - b.c0

/**
 * The cell the formulas of a rule (conditional format, validation) are written for: the top left corner of the box
 * around all its ranges, which may be on none of them, in whatever order they are listed. So Excel reads and writes
 * them: `B3>5` on `D3:D9 B6:B12` compares each cell with 5.
 */
export type Corner = Pick<Range, 'r0' | 'c0'>
export const originOf = (ranges: Corner[]): Corner => ranges.reduce((a, g) => ({ r0: Math.min(a.r0, g.r0), c0: Math.min(a.c0, g.c0) }), ranges[0])

/** `spans` (in any order; reused) as spans apart from one another, in order */
function merged(spans: Span[]): Span[] {
  spans.sort((a, b) => a[0] - b[0])
  const out: Span[] = []
  for (const s of spans) {
    const last = out[out.length - 1]
    if (last && s[0] <= last[1] + 1) last[1] = Math.max(last[1], s[1])
    else out.push(s)
  }
  return out
}

/** how many of the ascending `list` are at most `x` */
function upTo(list: ArrayLike<number>, x: number): number {
  let lo = 0
  let hi = list.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (list[mid] <= x) lo = mid + 1
    else hi = mid
  }
  return lo
}

export function within(spans: Span[], x: number): boolean {
  let lo = 0
  let hi = spans.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (spans[mid][1] < x) lo = mid + 1
    else hi = mid
  }
  return lo < spans.length && spans[lo][0] <= x
}

export class Area {
  /** the cell the rule's formulas are written for */
  readonly origin: Corner
  /** the rows the ranges are on */
  readonly rows: Span[]
  readonly lastRow: number
  private readonly list: Range[]
  private readonly starts: Int32Array
  /** a tree over `list`: the lowest row any range under a node ends on */
  private readonly ends: Int32Array
  /** the rows at which what is on a row changes */
  private readonly edges: Int32Array
  private readonly cols: Span[]
  private seg = -1
  private spans: Span[] = []
  /** the spans of the same rows, those of each range, where two ranges have a cell in common */
  private over: Span[] | undefined
  /** the cells of all the ranges, one that is in two of them twice */
  readonly size: number

  constructor(ranges: Range[]) {
    const list = (this.list = [...ranges].sort(byTop))
    this.origin = originOf(list)
    this.starts = Int32Array.from(list, (g) => g.r0)
    this.ends = new Int32Array(4 * list.length)
    const build = (node: number, lo: number, hi: number): number => {
      if (hi - lo === 1) return (this.ends[node] = list[lo].r1)
      const mid = (lo + hi) >> 1
      return (this.ends[node] = Math.max(build(2 * node, lo, mid), build(2 * node + 1, mid, hi)))
    }
    this.lastRow = build(1, 0, list.length)
    this.rows = merged(list.map((g): Span => [g.r0, g.r1]))
    this.cols = merged(list.map((g): Span => [g.c0, g.c1]))
    this.size = list.reduce((n, g) => n + (g.r1 - g.r0 + 1) * (g.c1 - g.c0 + 1), 0)
    this.edges = Int32Array.from(list.flatMap((g) => [g.r0, g.r1 + 1])).sort()
  }

  /** the columns of row `r` the rule is on */
  row(r: number): Span[] {
    const seg = upTo(this.edges, r)
    if (seg === this.seg) return this.spans
    const n = upTo(this.starts, r)
    const found: Span[] = []
    const walk = (node: number, lo: number, hi: number) => {
      if (lo >= n || this.ends[node] < r) return
      if (hi - lo === 1) {
        found.push([this.list[lo].c0, this.list[lo].c1])
        return
      }
      const mid = (lo + hi) >> 1
      walk(2 * node, lo, mid)
      walk(2 * node + 1, mid, hi)
    }
    walk(1, 0, this.list.length)
    this.seg = seg
    const width = (spans: Span[]) => spans.reduce((n, [a, b]) => n + b - a + 1, 0)
    const each = found.length > 1 ? found.map(([a, b]): Span => [a, b]) : found
    this.spans = merged(found)
    this.over = found.length > 1 && width(each) > width(this.spans) ? each : undefined
    return this.spans
  }

  /** how many of the ranges a cell the rule is on is in: Excel counts it as often */
  times(r: number, c: number): number {
    this.row(r)
    return this.over ? this.over.filter(([a, b]) => c >= a && c <= b).length : 1
  }

  has(r: number, c: number): boolean {
    return within(this.row(r), c)
  }

  /** whether any range is on column `c` */
  column(c: number): boolean {
    return within(this.cols, c)
  }

  /** whether any range is on the rows [r0, r1) */
  touches(r0: number, r1: number): boolean {
    let lo = 0
    let hi = this.rows.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.rows[mid][1] < r0) lo = mid + 1
      else hi = mid
    }
    return lo < this.rows.length && this.rows[lo][0] < r1
  }
}
