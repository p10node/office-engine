/**
 * Table rows at the end of a page, as the view cuts them, where something else of the table or the page has a say: a
 * long footnote, a merged cell, rows kept with the next, pages that are not equally high. The pages are the PDF's.
 */
import { describe, expect, test } from 'bun:test'
import { unitsBody } from '../src/core/docx/notes-room'
import type { Block, Inline } from '../src/core/docx/types'
import { DEFAULT_PAGE } from '../src/core/docx/types'
import { notesOnPages } from '../src/react/docx/page-values'
import { columnsOf, headOf, pagesOf, paginate, pieceOf, type Lines, type PageAreas, type PageSlice, type ViewSection } from '../src/react/docx/paginate'
import type { Cur, RowUnits } from '../src/react/docx/rowcut'

/** a row of `n` lines */
interface Row {
  n: number
  head?: boolean
  /** its first paragraph keeps with the next */
  next?: boolean
  /** its first paragraph begins a page */
  begins?: boolean
  /** it may not be split */
  cant?: boolean
  /** the lines it is high at least */
  least?: number
  /** a merged cell begins here: so many lines, over so many rows */
  merged?: [lines: number, rows: number]
  /** the lines that call a footnote, and how many lines that has */
  notes?: [line: number, lines: number][]
}
interface Of {
  /** lines of text above the table; `kept`: the last so many of them are a paragraph that keeps with it */
  before?: number
  kept?: number
  cols?: number
  /** how many lines the first page holds, and how many the others */
  tall?: [first: number, others: number]
}

const text = (n: number) => Array.from({ length: n + 1 }, (_, i) => i * 10)
/** text of lines of 10 characters that calls a note in the middle of each of these */
const calls = (r: number, notes: Row['notes'] = []): Inline[] =>
  notes.flatMap(([line], i): Inline[] => [{ t: 'text', s: {}, text: 'x'.repeat((line - (i ? notes[i - 1][0] : 0.5)) * 10 - (i ? 1 : 0)) }, { t: 'ref', s: {}, text: '', note: ['foot', `${r}:${line}`] }])

/** the document, its lines 10 px high, cut into pages of 100 px */
function cut(rows: Row[], { before = 0, kept = 0, cols = 1, tall }: Of = {}) {
  const ys = [0]
  for (const { n, least = 0 } of rows) ys.push(ys[ys.length - 1] + Math.max(n, least) * 10)
  const units = rows.map(({ n, least = 0, cant }, r): RowUnits => ({ cells: [{ pt: 0, pb: 0, merged: false, blocks: [{ top: 0, bottom: n * 10, ys: text(n), at: text(n), text: true }] }], h: ys[r + 1] - ys[r], want: least * 10, cantSplit: !!cant, exact: false, min: 0 }))
  const keep: number[] = []
  // (as `measure.ts` has them: all of a merged cell's text is on the page it begins on)
  rows.forEach(({ merged }, i) => {
    for (let r = i; merged && r < i + merged[1]; r++) {
      const need = merged[0] * 10 - (ys[r] - ys[i])
      units[r].min = Math.max(0, Math.min(need, units[r].h))
      if (r > i && need > 0) keep.push(r)
    }
  })
  const marks = rows.flatMap(({ notes }, r) => (notes ?? []).map(([line, n]) => ({ key: `${r}:${line}`, n, unit: r, line: line * 10 - 5, cell: { c: 0, b: 0, l: line - 1 } })))
  const para = (n: number, keepNext: boolean): [Block, number, Lines] => [{ t: 'p', ps: { widowControl: false, keepNext }, runs: [] }, n * 10, { ys: text(n) }]
  const table: Block = { t: 'tbl', cols: [100], rows: rows.map((r, i) => ({ header: r.head, cantSplit: r.cant, cells: [{ colSpan: 1, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0], blocks: [{ t: 'p', ps: { keepNext: r.next, pageBreakBefore: r.begins }, runs: calls(i, r.notes) }] }] })) }
  const lines: Lines = { ys, head: rows.filter((r) => r.head).length, keep, rows: units, notes: marks }
  const all: [Block, number, Lines][] = [para(before - kept, false), para(kept, kept > 0), [table, ys[rows.length], lines]]
  const secs = tall && ([{ box: DEFAULT_PAGE, page: DEFAULT_PAGE, kind: 'nextPage', sx: { titlePg: true }, end: 3, width: 100, avail: 100, cols: 1, breaks: true }] as unknown as ViewSection[])
  const areas: PageAreas | undefined = tall && { of: (_, kind, { h, mb }) => ({ mt: h - mb - tall[kind === 'first' ? 0 : 1] * 7.5, mb }) }
  const notes = { sep: 10, body: (key: string) => unitsBody(text(marks.find((m) => m.key === key)!.n)) }
  const pages = paginate(all.map((x) => x[0]), new WeakMap(all.map(([b, h]) => [b, h])), 3, 100, cols, 'nextPage', new WeakMap(all.map(([b, , l]) => [b, l])), secs, undefined, undefined, areas, notes)
  return { pages, all: all.map((x) => x[0]), lines }
}

/**
 * What is on each page (or in each column): the lines of each row, `a` the first, header rows that are repeated in
 * brackets; those of the paragraph kept with the table (`k`), and of a note after the letter of its row; and how many
 * lines it is longer than its paper.
 */
function shown(rows: Row[], of: Of = {}): string[] {
  const { before = 0, kept = 0, cols, tall = [10, 10] } = of
  const { pages, lines } = cut(rows, of)
  const letter = (r: number) => String.fromCharCode(97 + r)
  return pages.flatMap((p: PageSlice, pi) =>
    columnsOf(p).map((c, col) => {
      let high = 0
      const some = (name: string, from: number, to: number, h = to - from) => {
        high += h
        return name + (to - from > 1 ? `${from + 1}-${to}` : to > from ? to : '')
      }
      const out: string[] = []
      if (c.start === 0) some('', 0, before - kept)
      if (kept && c.start < 2 && c.end > 1) out.push(some('k', 0, kept))
      if (c.end === 3) {
        const { from, to = rows.length, fromRow, toRow } = pieceOf(c, 2)
        // (drawn as `TableView` does)
        const head = from && to > from ? Math.min(headOf(lines, p.area?.avail ?? 100, from), from) : 0
        for (let r = 0; r < head; r++) out.push(`(${some(letter(r), 0, 0, rows[r].n)})`)
        const at = high
        /** how far down the text of a merged cell goes */
        let low = 0
        for (let r = from; r < to; r++) {
          const [a, z] = [r === from ? fromRow : undefined, r === to - 1 ? toRow : undefined]
          const line = (x: Cur | undefined, all: number) => (x ? (x.b ? rows[r].n : x.l) : all)
          const [first, last] = [line(a?.cur[0], 0), line(z?.cur[0], rows[r].n)]
          if (!a && rows[r].merged) low = high + rows[r].merged![0]
          out.push(some(letter(r), first, last, Math.max(last - first, (z ? z.h : a ? a.rest : lines.ys[r + 1] - lines.ys[r]) / 10)))
        }
        high = Math.max(at, high, low)
      }
      const notes = (p.notes ?? []).filter((n) => (n.col ?? 0) === col)
      if (notes.length) high++
      for (const n of notes) out.push(some(`note ${letter(Number(n.key.split(':')[0]))}`, n.from, n.to))
      const over = high - tall[pi ? 1 : 0]
      // (what the view takes the page for: its paper is as long)
      const taken = (p.used + (p.notesH ?? 0)) / 10
      return out.join(' ') + (over > 0 ? `, ${over} too long` : '') + (cols || Math.abs(taken - high) < 0.01 ? '' : `, ${high} taken for ${taken}`)
    }),
  )
}

const short = (n: number): Row[] => Array.from({ length: n }, () => ({ n: 2 }))

describe('a long footnote that goes on at the foot of the next pages', () => {
  test('a row cut above it goes on where it was cut, on the page that has room again', () => {
    // (the note ends above the foot of a page, leaves less than a line there, and fills its last page)
    expect(shown([{ n: 12, notes: [[2, 24]] }], { before: 3 })).toEqual(['a1-5 note a1', 'note a2-10', 'note a11-19', 'a6-9 note a20-24', 'a10-12'])
    expect(shown([{ n: 12, notes: [[2, 28]] }], { before: 3 })).toEqual(['a1-5 note a1', 'note a2-10', 'note a11-19', 'note a20-28', 'a6-12'])
    expect(shown([{ n: 12, notes: [[2, 19]] }], { before: 3 })).toEqual(['a1-5 note a1', 'note a2-10', 'note a11-19', 'a6-12'])
  })

  test('has the rest of the page it starts on: no line of the next row goes there', () => {
    expect(shown([{ n: 2, notes: [[1, 9]] }, { n: 12 }])).toEqual(['a1-2 note a1-7', 'b1-7 note a8-9', 'b8-12'])
    // (nor below header rows at the top of a page, which share it with the note)
    expect(shown([{ n: 2, head: true, notes: [[1, 9]] }, { n: 12 }])).toEqual(['a1-2 note a1-7', '(a) b1-5 note a8-9', '(a) b6-12'])
    expect(shown([{ n: 1, head: true, notes: [[1, 9]] }, { n: 1, head: true }, { n: 12 }], { before: 9 })).toEqual(['', 'a1 note a1-8', 'note a9', 'b1 c1-9', '(a) (b) c10-12'])
    // (nor of one that a merged cell joins to that row: both go to the next page, where there is no other way)
    expect(shown([{ n: 3 }, { n: 1, merged: [2, 2], notes: [[1, 9]] }, { n: 9 }])).toEqual(['a1-3', 'b1 c1-7 note b1', 'c8 note b2-9', 'c9'])
  })

  test('a row that begins a page stands below the end of it, in the column that has room again', () => {
    expect(shown([{ n: 1, notes: [[1, 28]] }, { n: 3, begins: true }], { cols: 2 })).toEqual(['a1 note a1-8', 'note a9-17', 'note a18-26', 'b1-3 note a27-28'])
  })

  test('a column that holds only the rest of it shows nothing of the table', () => {
    expect(shown([{ n: 1, head: true }, { n: 30, notes: [[2, 20]] }], { cols: 2 })).toEqual(['a1 b1-7 note b1', 'note b2-10', 'note b11-19', '(a) b8-14 note b20', '(a) b15-23', '(a) b24-30'])
  })

  test('the pages with only the rest of it are among those of the table or paragraph above it, which goes on behind them', () => {
    /** the pages of block `bi`, and the numbers its notes have that begin at 1 on every page */
    const numbered = (pages: PageSlice[], blocks: Block[], bi: number, l: Lines) => [pagesOf(pages, bi), [...notesOnPages(blocks, [], { foot: { restart: 'eachPage' } }, pages, new WeakMap([[blocks[bi], l]]))!.labels.values()]]
    const table = (rows: Row[], of?: Of) => {
      const { pages, all, lines } = cut(rows, of)
      return numbered(pages, all, 2, lines)
    }
    expect(table([{ n: 12, notes: [[2, 24], [7, 1], [8, 1], [12, 1]] }], { before: 3 })).toEqual([[0, 4], ['1', '1', '1', '2']])
    expect(table([{ n: 1, notes: [[1, 24]] }, { n: 1, notes: [[1, 1]] }])).toEqual([[0, 2], ['1', '1']])
    const notes: Row['notes'] = [[1, 24], [9, 1], [10, 1]]
    const para: Block = { t: 'p', ps: { widowControl: false }, runs: calls(0, notes) }
    const l: Lines = { ys: text(12), at: text(12), notes: notes.map(([line]) => ({ key: `0:${line}`, unit: line, line })) }
    const pages = paginate([para], new WeakMap([[para, 120]]), 1, 100, 1, 'nextPage', new WeakMap([[para, l]]), undefined, undefined, undefined, undefined, { sep: 10, body: (key) => unitsBody(text(notes.find(([line]) => key === `0:${line}`)![1])) })
    expect(numbered(pages, [para], 0, l)).toEqual([[0, 4], ['1', '1', '2']])
  })
})

describe('a long row that a merged cell joins to the one above', () => {
  const pair = (n: number, more: Partial<Row> = {}): Row[] => [{ n: 1, merged: [2, 2] }, { n, ...more }]

  test('is cut at the foot of the page, which is no longer than its paper', () => {
    expect(shown(pair(14))).toEqual(['a1 b1-9', 'b10-14'])
    // (one that may not be split too: there is no cut above it)
    expect(shown(pair(10, { cant: true }))).toEqual(['a1 b1-9', 'b10'])
    expect(shown([{ n: 2, head: true }, ...pair(14)])).toEqual(['a1-2 b1 c1-7', '(a) c8-14'])
  })

  test('is cut where that cell has all its text, which stays on one page', () => {
    // (higher than the page: no longer than that text needs)
    expect(shown([{ n: 20, merged: [30, 2] }, { n: 20 }])).toEqual(['a1-20 b1-10, 20 too long', 'b11-20'])
    expect(shown([{ n: 1, merged: [12, 2], least: 30 }, { n: 1 }])).toEqual(['a1, 2 too long', 'a', 'a b1'])
  })

  test('does not take the rows above it to the next page', () => {
    expect(shown([{ n: 3 }, ...pair(7)])).toEqual(['a1-3 b1 c1-6', 'c7'])
    expect(shown([{ n: 3 }, ...pair(14)], { before: 2 })).toEqual(['a1-3 b1 c1-4', 'c5-14'])
    // (the text of the merged cell stays on one page)
    expect(shown([{ n: 3 }, ...pair(7)], { before: 6 })).toEqual(['a1-3', 'b1 c1-7'])
  })

  test('what keeps with the rows above it goes to their page', () => {
    expect(shown(pair(9), { before: 10, kept: 3 })).toEqual(['', 'k1-3 a1 b1-6', 'b7-9'])
    expect(shown([{ n: 1, next: true }, ...pair(12)], { before: 9 })).toEqual(['', 'a1 b1 c1-8', 'c9-12'])
  })

  test('is not cut where the row right above it keeps with it, be it one of merged cells only and without height', () => {
    const below = (...above: Row[]) => shown([...above, { n: 9 }], { before: 4 })
    expect(below({ n: 1 }, { n: 0, next: true, merged: [3, 2] })).toEqual(['a1', 'b c1-9'])
    // (the one above that keeps with it, not with the long row)
    expect(below({ n: 1, next: true }, { n: 0, merged: [3, 2] })).toEqual(['a1 b c1-5', 'c6-9'])
    expect(below({ n: 1 }, { n: 0, next: true, merged: [3, 3] }, { n: 0 })).toEqual(['a1 b c d1-5', 'd6-9'])
  })
})

test('rows that keep with the next move together below a row that goes on from the page before', () => {
  expect(shown([{ n: 7 }, { n: 4 }, { n: 2, next: true }, { n: 3 }], { before: 6 })).toEqual(['a1-4', 'a5-7 b1-4', 'c1-2 d1-3'])
  expect(shown([{ n: 12 }, { n: 1, next: true }, { n: 3 }], { before: 5 })).toEqual(['a1-5', 'a6-12', 'b1 c1-3'])
})

describe('header rows', () => {
  test('are repeated by the height of the page they stand on again, not of the first', () => {
    const rows = [{ n: 4, head: true }, ...short(6)]
    expect(shown(rows, { tall: [6, 10] })).toEqual(['a1-4 b1-2', '(a) c1-2 d1-2 e1-2', '(a) f1-2 g1-2'])
    expect(shown(rows, { tall: [10, 6] })).toEqual(['a1-4 b1-2 c1-2 d1-2', 'e1-2 f1-2 g1-2'])
    // (the page on which they go on themselves has none of them twice)
    expect(shown([{ n: 3, head: true }, { n: 2, head: true }, ...short(6)], { tall: [4, 12] })).toEqual(['a1-3', 'b1-2 c1-2 d1-2 e1-2 f1-2 g1-2', '(a) (b) h1-2'])
    expect(shown([{ n: 3, head: true }, { n: 2, head: true }, { n: 19 }], { tall: [4, 12] })).toEqual(['a1-3', 'b1-2 c1-10', '(a) (b) c11-17', '(a) (b) c18-19'])
  })

  test('that fill a page have the row below them on the next', () => {
    expect(shown([{ n: 10, head: true }, { n: 3 }])).toEqual(['a1-10', 'b1-3'])
  })

  test('that are higher than a page, or call a footnote there is no room for, have none of the row below them either', () => {
    // (nor of the rows that a merged cell joins to it)
    const below: Row[][] = [[{ n: 3 }], [{ n: 1, merged: [5, 2] }, { n: 9 }]]
    for (const rows of below) expect(shown([{ n: 11, head: true }, ...rows])[0]).not.toContain('b')
    expect(below.map((rows) => shown([{ n: 10, head: true, notes: [[1, 1]] }, ...rows]))).toEqual([['a1-10', 'b1-3 note a1'], ['a1-10', 'b1 c1-7 note a1', 'c8-9']])
  })
})
