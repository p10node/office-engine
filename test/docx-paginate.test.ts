import { describe, expect, test } from 'bun:test'
import type { Block, PageSetup, ParaStyle } from '../src/core/docx/types'
import { DEFAULT_PAGE } from '../src/core/docx/types'
import { unitsBody } from '../src/core/docx/notes-room'
import { columnsOf, pageAt, pagesOf, paginate, pieceOf, type Lines, type PageSlice, type ViewSection } from '../src/react/docx/paginate'

const page: PageSetup = { ...DEFAULT_PAGE }

interface Spec {
  /** paragraph: line heights; table: row heights */
  p?: number[]
  t?: number[]
  /** space before / after a paragraph */
  before?: number
  after?: number
  head?: number
  keep?: number[]
  pb?: boolean
  ps?: ParaStyle
  sect?: string
  /** a block measured as a whole only (no lines read) */
  h?: number
}

/** blocks with their measures: lines / rows of the given heights */
function doc(specs: Spec[]) {
  const blocks: Block[] = []
  const heights = new WeakMap<Block, number>()
  const lines = new WeakMap<Block, Lines>()
  for (const s of specs) {
    if (s.sect) {
      const b: Block = { t: 'sect', page, kind: s.sect }
      blocks.push(b)
      heights.set(b, 0)
      continue
    }
    // (widow / orphan control off unless a test turns it on: the cuts are then where the lines end)
    const b: Block = s.t ? { t: 'tbl', cols: [100], rows: s.t.map(() => ({ cells: [] })) } : { t: 'p', ps: s.ps ?? { widowControl: false }, runs: [], pb: s.pb }
    blocks.push(b)
    if (s.h !== undefined) {
      heights.set(b, s.h)
      continue
    }
    const units = s.p ?? s.t!
    const ys = [s.before ?? 0]
    for (const u of units) ys.push(ys[ys.length - 1] + u)
    heights.set(b, ys[ys.length - 1] + (s.after ?? 0))
    lines.set(b, { ys, head: s.head, keep: s.keep })
  }
  return { blocks, heights, lines }
}

const run = (specs: Spec[], avail = 100, cols = 1, lastKind?: string) => {
  const d = doc(specs)
  return paginate(d.blocks, d.heights, d.blocks.length, avail, cols, lastKind, d.lines)
}

/** each page as its pieces: `b` (whole block b) or `b:from-to` (lines / rows of block b) */
function pieces(pages: PageSlice[]): string[][] {
  return pages.map((p) =>
    columnsOf(p).flatMap((c) => {
      const out: string[] = []
      for (let bi = c.start; bi < c.end; bi++) {
        const { from, to } = pieceOf(c, bi)
        out.push(from === 0 && to === undefined ? String(bi) : `${bi}:${from}-${to ?? 'end'}`)
      }
      return out
    }),
  )
}

const lines = (n: number, h = 10) => Array<number>(n).fill(h)

describe('paragraphs split between lines', () => {
  test('the lines that fit stay, the rest goes on on the next page', () => {
    // 6 lines of 10 fit under 40: 4 stay
    const pages = run([{ p: [60] }, { p: lines(6) }])
    expect(pieces(pages)).toEqual([['0', '1:0-4'], ['1:4-end']])
    expect(pages.map((p) => p.used)).toEqual([100, 20])
  })

  test('a paragraph longer than a page is cut on every page', () => {
    expect(pieces(run([{ p: lines(25) }]))).toEqual([['0:0-10'], ['0:10-20'], ['0:20-end']])
  })

  test('the space before counts on its first page only; the space after needs no room', () => {
    // before 15: 15 + 8 lines = 95, the 9th line does not fit
    expect(pieces(run([{ p: lines(12), before: 15 }]))).toEqual([['0:0-8'], ['0:8-end']])
    // the lines fit, the space after does not: the paragraph stays whole, the next one starts the next page
    const pages = run([{ p: lines(9), after: 20 }, { p: lines(2) }])
    expect(pieces(pages)).toEqual([['0'], ['1']])
    expect(pages[0].used).toBe(100)
  })

  test('a paragraph measured as a whole (lines not read yet) moves whole', () => {
    expect(pieces(run([{ p: [70] }, { h: 50 }]))).toEqual([['0'], ['1']])
  })

  test('a line taller than the page: its page grows, nothing is lost', () => {
    const pages = run([{ p: [30] }, { p: [10, 150, 10] }])
    expect(pieces(pages)).toEqual([['0', '1:0-1'], ['1:1-2'], ['1:2-end']])
    expect(pages.map((p) => p.used)).toEqual([40, 150, 10])
  })
})

describe('tables split between rows', () => {
  test('rows that fit stay; the header rows repeat on each following page', () => {
    // 25 rows of 10, one header row: 10 rows on page 1, then the header + 9 rows per page
    const pages = run([{ t: lines(25), head: 1 }])
    expect(pieces(pages)).toEqual([['0:0-10'], ['0:10-19'], ['0:19-end']])
    expect(pages.map((p) => p.used)).toEqual([100, 100, 70])
  })

  test('a table after a paragraph starts on its page when its header and a row fit there', () => {
    expect(pieces(run([{ p: lines(8) }, { t: lines(5), head: 1 }]))).toEqual([['0', '1:0-2'], ['1:2-end']])
    // only the header would fit: the table starts on the next page
    expect(pieces(run([{ p: lines(9) }, { t: lines(5), head: 1 }]))).toEqual([['0'], ['1']])
  })

  test('a header taller than the page is not repeated', () => {
    expect(pieces(run([{ t: [120, 10, 10], head: 1 }]))).toEqual([['0:0-1'], ['0:1-end']])
  })

  test('a row is never split: one taller than the page makes its page grow', () => {
    const pages = run([{ t: [10, 130, 10] }])
    expect(pieces(pages)).toEqual([['0:0-1'], ['0:1-2'], ['0:2-end']])
    expect(pages.map((p) => p.used)).toEqual([10, 130, 10])
    // with a header row: it comes first on the grown page
    const h = run([{ t: [10, 20, 130, 10], head: 1 }])
    expect(pieces(h)).toEqual([['0:0-2'], ['0:2-3'], ['0:3-end']])
    expect(h.map((p) => p.used)).toEqual([30, 140, 20])
  })

  test('boundaries a merged cell spans are kept together', () => {
    // rows 3-6 hold a merged cell too tall to be cut at 4, 5 or 6: 5 rows would fit, 3 stay
    expect(pieces(run([{ t: lines(12), keep: [4, 5, 6] }], 55))).toEqual([['0:0-3'], ['0:3-8'], ['0:8-end']])
  })
})

describe('breaks, sections, columns', () => {
  test('a forced page break and a section break still start a page, after split blocks too', () => {
    expect(pieces(run([{ p: lines(15) }, { p: lines(2), pb: true }, { p: lines(2) }]))).toEqual([['0:0-10'], ['0:10-end'], ['1', '2']])
    expect(pieces(run([{ p: lines(15) }, { sect: 'nextPage' }, { p: lines(2) }], 100, 1, 'nextPage'))).toEqual([['0:0-10'], ['0:10-end', '1'], ['2']])
    expect(pieces(run([{ p: lines(15) }, { sect: 'nextPage' }, { p: lines(2) }], 100, 1, 'continuous'))).toEqual([['0:0-10'], ['0:10-end', '1', '2']])
  })

  test('text columns are filled one after the other, blocks split between them', () => {
    const pages = run([{ p: lines(8) }, { p: lines(6) }, { t: lines(30), head: 1 }], 100, 2)
    // column 1: block 0 and 2 lines of block 1; column 2: the rest of block 1 and the table up to row 6; then the
    // header and 9 rows in each column
    expect(pieces(pages)).toEqual([
      ['0', '1:0-2', '1:2-end', '2:0-6'],
      ['2:6-15', '2:15-24'],
      ['2:24-end'],
    ])
    expect(columnsOf(pages[0]).map((c) => [c.start, c.from, c.end, c.to])).toEqual([
      [0, 0, 2, 2],
      [1, 2, 3, 6],
    ])
  })

  test('the pages of a block, the page of an offset', () => {
    const d = doc([{ p: [50] }, { p: lines(24) }, { p: [10] }])
    const pages = paginate(d.blocks, d.heights, d.blocks.length, 100, 1, undefined, d.lines)
    expect(pieces(pages)).toEqual([['0', '1:0-5'], ['1:5-15'], ['1:15-end', '2']])
    expect(pagesOf(pages, 0)).toEqual([0, 0])
    expect(pagesOf(pages, 1)).toEqual([0, 2])
    expect(pagesOf(pages, 2)).toEqual([2, 2])
    expect(pagesOf(pages, 3)).toEqual([-1, -1])
    const l = d.lines.get(d.blocks[1])!
    // line starts not read yet: the first page
    expect(pageAt(pages, 1, 400, l)).toBe(0)
    l.at = []
    l.at[5] = 100
    l.at[15] = 300
    expect([0, 99, 100, 299, 300, 500].map((o) => pageAt(pages, 1, o, l))).toEqual([0, 0, 1, 1, 2, 2])
  })
})

describe('keep rules', () => {
  const wc: ParaStyle = {}
  const off: ParaStyle = { widowControl: false }

  test('orphan control: the first line of a paragraph is not left alone at the bottom of a page', () => {
    expect(pieces(run([{ p: lines(9) }, { p: lines(5), ps: wc }]))).toEqual([['0'], ['1']])
    expect(pieces(run([{ p: lines(9) }, { p: lines(5), ps: off }]))).toEqual([['0', '1:0-1'], ['1:1-end']])
  })

  test('widow control: nor its last line alone at the top of the next', () => {
    expect(pieces(run([{ p: lines(6) }, { p: lines(5), ps: wc }]))).toEqual([['0', '1:0-3'], ['1:3-end']])
    expect(pieces(run([{ p: lines(6) }, { p: lines(5), ps: off }]))).toEqual([['0', '1:0-4'], ['1:4-end']])
    // three lines with room for two: neither cut is allowed, the paragraph moves whole
    expect(pieces(run([{ p: lines(8) }, { p: lines(3), ps: wc }]))).toEqual([['0'], ['1']])
    // a paragraph longer than a page: its last page keeps two lines
    expect(pieces(run([{ p: lines(21), ps: wc }]))).toEqual([['0:0-10'], ['0:10-19'], ['0:19-end']])
  })

  test('at the top of a page the rules give way: a line too tall for two to fit', () => {
    expect(pieces(run([{ p: [60, 60, 60], ps: wc }]))).toEqual([['0:0-1'], ['0:1-2'], ['0:2-end']])
  })

  test('keep lines together: the paragraph moves whole; one longer than a page begins at the top of one and is cut there', () => {
    expect(pieces(run([{ p: lines(6) }, { p: lines(5), ps: { keepLines: true } }]))).toEqual([['0'], ['1']])
    expect(pieces(run([{ p: lines(2) }, { p: lines(15), ps: { keepLines: true } }]))).toEqual([['0'], ['1:0-10'], ['1:10-end']])
  })

  test('keep with next: a heading goes with the first lines of what follows it', () => {
    const heading: ParaStyle = { keepNext: true, widowControl: false }
    // room for 2 lines after the heading: the paragraph's first part is 2 lines (orphan control), they fit
    expect(pieces(run([{ p: lines(7) }, { p: [10], ps: heading }, { p: lines(5), ps: wc }]))).toEqual([['0', '1', '2:0-2'], ['2:2-end']])
    // room for one: the heading starts the next page with the paragraph
    expect(pieces(run([{ p: lines(8) }, { p: [10], ps: heading }, { p: lines(5), ps: wc }]))).toEqual([['0'], ['1', '2']])
    // a chain of two headings: both move
    expect(pieces(run([{ p: lines(7) }, { p: [10], ps: heading }, { p: [10], ps: heading }, { p: lines(5), ps: wc }]))).toEqual([['0'], ['1', '2', '3']])
    // before a table: with its header row and first row
    expect(pieces(run([{ p: lines(8) }, { p: [10], ps: heading }, { t: lines(5), head: 1 }]))).toEqual([['0'], ['1', '2']])
    expect(pieces(run([{ p: lines(7) }, { p: [10], ps: heading }, { t: lines(5), head: 1 }]))).toEqual([['0', '1', '2:0-2'], ['2:2-end']])
    // a page break after the chain: nothing to keep it with on this page
    expect(pieces(run([{ p: lines(8) }, { p: [10], ps: heading }, { p: lines(5), pb: true }]))).toEqual([['0', '1'], ['2']])
  })

  test('a chain of paragraphs kept with the next taller than a page is cut like any: no page pushed on forever', () => {
    const heading: ParaStyle = { keepNext: true, widowControl: false }
    const specs: Spec[] = [{ p: lines(5) }, ...Array.from({ length: 15 }, () => ({ p: [10], ps: heading })), { p: lines(3) }]
    expect(pieces(run(specs))).toEqual([['0', '1', '2', '3', '4', '5'], ['6', '7', '8', '9', '10', '11', '12', '13', '14', '15'], ['16']])
    // every paragraph kept with the next: the document is cut into full pages
    const all = run(Array.from({ length: 40 }, () => ({ p: [10], ps: heading })))
    expect(all.map((p) => p.end - p.start)).toEqual([10, 10, 10, 10])
  })
})

describe('footnotes at the foot of their pages (#158)', () => {
  /** paragraphs of lines of 10 px; `marks`: the lines that call a note of so many lines */
  const cut = (p: number[][], marks: Record<number, [string, number, number]>, ends?: number) => {
    const d = doc(p.map((x) => ({ p: x })))
    const notes = new Map<string, number>()
    for (const [bi, [key, line, size]] of Object.entries(marks)) {
      const b = d.blocks[Number(bi)]
      d.lines.set(b, { ...d.lines.get(b)!, notes: [{ key, unit: line, line }] })
      notes.set(key, size)
    }
    const body = (key: string) => (notes.has(key) ? unitsBody(Array.from({ length: notes.get(key)! + 1 }, (_, i) => i * 10)) : undefined)
    return paginate(d.blocks, d.heights, d.blocks.length, 100, 1, 'nextPage', d.lines, undefined, undefined, undefined, undefined, { sep: 10, body, ends })
  }
  const notesOf = (pages: PageSlice[]) => pages.map((p) => (p.notes ?? []).map((n) => `${n.key} ${n.from}-${n.to}`))
  const ten = Array<number>(12).fill(10)

  test('a line goes to the next page where there is no room for its note below it', () => {
    const pages = cut([ten], { 0: ['a', 6, 3] })
    expect(pieces(pages)).toEqual([['0:0-6'], ['0:6-end']])
    expect(notesOf(pages)).toEqual([[], ['a 0-3']])
  })

  test('a note that stands on the page takes its room from the text', () => {
    const pages = cut([ten], { 0: ['a', 1, 3] })
    expect(pieces(pages)).toEqual([['0:0-6'], ['0:6-end']])
    expect(notesOf(pages)).toEqual([['a 0-3'], []])
  })

  test('a note longer than a page goes on over the next ones', () => {
    const pages = cut([ten], { 0: ['a', 2, 20] })
    expect(pieces(pages)[0]).toEqual(['0:0-3'])
    expect(notesOf(pages).flat()).toEqual(['a 0-6', 'a 6-15', 'a 15-20'])
  })

  test('a note that is not measured yet takes no room', () => {
    const d = doc([{ p: ten }])
    d.lines.set(d.blocks[0], { ...d.lines.get(d.blocks[0])!, notes: [{ key: 'a', unit: 1, line: 1 }] })
    const pages = paginate(d.blocks, d.heights, 1, 100, 1, 'nextPage', d.lines, undefined, undefined, undefined, undefined, { sep: 10, body: () => undefined })
    expect(pieces(pages)).toEqual([['0:0-10'], ['0:10-end']])
  })

  /** one paragraph of lines of the given heights, with marks [key, line, lines of its note] */
  const many = (p: number[], marks: [string, number, number][], cols = 1) => {
    const d = doc([{ p }])
    d.lines.set(d.blocks[0], { ...d.lines.get(d.blocks[0])!, notes: marks.map(([key, line]) => ({ key, unit: line, line })) })
    const body = (key: string) => unitsBody(Array.from({ length: marks.find((m) => m[0] === key)![2] + 1 }, (_, i) => i * 10))
    return paginate(d.blocks, d.heights, 1, 100, cols, 'nextPage', d.lines, undefined, undefined, undefined, undefined, { sep: 10, body })
  }

  test('a high line whose notes do not fit whole: no later line goes on whose note would not start', () => {
    const pages = many([40, 10, 40, 10], [['a', 0, 2], ['b', 0, 4], ['c', 1, 4]])
    expect(pieces(pages)[0]).toEqual(['0:0-1'])
    expect(notesOf(pages)[0].map((x) => x.split(' ')[0])).toEqual(['a', 'b'])
  })

  /** of each page, its notes as `column: key from-to`, and the height its columns reach with them */
  const inColumns = (pages: PageSlice[]) => pages.map((p) => [(p.notes ?? []).map((n) => `${n.col ?? 0}: ${n.key} ${n.from}-${n.to}`), p.used + (p.notesH ?? 0)])

  test('each column has a foot of its own: a note takes room under the column of its mark only', () => {
    const lines = Array<number>(20).fill(10)
    const first = many(lines, [['a', 2, 3]], 2)
    expect(columnsOf(first[0]).map((c) => [c.from, c.to])).toEqual([[0, 6], [6, 16]])
    expect(inColumns(first)[0]).toEqual([['0: a 0-3'], 100])
    const second = many(lines, [['a', 12, 3]], 2)
    expect(columnsOf(second[0]).map((c) => [c.from, c.to])).toEqual([[0, 10], [10, 16]])
    expect(inColumns(second)[0]).toEqual([['1: a 0-3'], 100])
  })

  test('a note longer than a column goes on under the next one, then on the next page', () => {
    const pages = many(Array<number>(30).fill(10), [['a', 2, 20]], 2)
    expect(inColumns(pages).map((x) => x[0])).toEqual([['0: a 0-6', '1: a 6-15'], ['0: a 15-20'], []])
    for (const [, reach] of inColumns(pages)) expect(reach).toBeLessThanOrEqual(100)
  })

  test('a note that goes on behind the last of the text takes the next column before a new page', () => {
    const pages = many([10, 10, 10], [['a', 2, 12]], 2)
    expect(inColumns(pages).map((x) => x[0])).toEqual([['0: a 0-6', '1: a 6-12']])
  })

  test('the separator of the endnotes is counted on the page their first block goes to', () => {
    const d = doc([{ p: Array<number>(9).fill(10) }, { h: 100 }])
    const pages = paginate(d.blocks, d.heights, 2, 100, 1, 'nextPage', d.lines, undefined, undefined, undefined, undefined, { sep: 10, body: () => undefined, ends: 1 })
    expect(pages.map((p) => p.used)).toEqual([90, 110])
  })
})

describe('a note called twice (#158)', () => {
  test('stands once, at its first mark', () => {
    const d = doc([{ p: [10, 10] }, { p: [10] }])
    d.lines.set(d.blocks[0], { ...d.lines.get(d.blocks[0])!, notes: [{ key: 'a', unit: 0, line: 0 }, { key: 'a', unit: 1, line: 1 }] })
    d.lines.set(d.blocks[1], { ...d.lines.get(d.blocks[1])!, notes: [{ key: 'a', unit: 0, line: 0 }] })
    const pages = paginate(d.blocks, d.heights, 2, 100, 1, 'nextPage', d.lines, undefined, undefined, undefined, undefined, { sep: 10, body: () => unitsBody([0, 10]) })
    expect(pages.map((p) => [p.notes?.map((n) => n.key), p.notesH])).toEqual([[['a'], 20]])
  })
})

describe('a measure that says nothing of the lines makes no pages without end (#158)', () => {
  // (columns that are not equal: the rest of a paragraph is measured apart, and could be read wrong)
  const secs = [{ box: DEFAULT_PAGE, width: 300, widths: [300, 100], avail: 100, cols: 2, breaks: true, end: 1, page: DEFAULT_PAGE, kind: 'nextPage' }] as unknown as ViewSection[]
  for (const [name, rest] of [
    ['no height', { h: 0, l: { ys: [0, 0], at: [0] } }],
    ['no number', { h: NaN, l: { ys: [0, NaN], at: [0] } }],
    ['less than nothing', { h: -500, l: { ys: [0, -500], at: [0] } }],
    ['no lines', { h: 1e9 }],
  ] as const)
    test(name, () => {
      const d = doc([{ p: Array<number>(40).fill(10) }])
      d.lines.set(d.blocks[0], { ...d.lines.get(d.blocks[0])!, at: Array.from({ length: 40 }, (_, i) => i * 5), notes: [{ key: 'a', unit: 2, line: 2 }] })
      const uneven = { whole: () => undefined, rest: () => rest as never, want: () => {} }
      const pages = paginate(d.blocks, d.heights, 1, 100, 2, 'nextPage', d.lines, secs, undefined, uneven, undefined, { sep: 10, body: () => unitsBody(Array.from({ length: 31 }, (_, i) => i * 10)) })
      expect(pages.length).toBeLessThan(50)
    })
})
