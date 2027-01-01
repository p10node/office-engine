/** A table in a cell of a table, where a page ends in it (#1937): its rows are cut between lines of their cells, on screen as in the PDF */
import { beforeEach, describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Paragraph, Table } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { cellPage } from '../src/react/docx/page-values'
import { paginate, pieceOf, type Lines, type PageFootnotes } from '../src/react/docx/paginate'
import { cutRow, showsSome, unreadAt, type BlockUnits, type CellUnits, type Cur, type RowBreak, type RowUnits } from '../src/react/docx/rowcut'
import { bareDocx } from './docx-builder'
import { testFont } from './font-builder'

/** every line is 12 pt (16 px) high, and a page holds 10 of them */
const LINE = 16
const PAGE = 10
const PARTS = {
  pPrDefault: '<w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>',
  rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="20"/>',
  sectPr: `<w:pgSz w:w="8000" w:h="${PAGE * 240 + 800}"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>`,
}
const FONT = testFont({ family: 'Test Em', advance: 300, space: 200 })

let named = 0
beforeEach(() => void (named = 0))
/** a paragraph of `n` lines: those of the first one of a test are a1, a2 …, of the next b1 … */
const p = (n: number) => {
  const of = [Math.floor(named / 26) - 1, named++ % 26].map((i) => (i < 0 ? '' : String.fromCharCode(97 + i))).join('')
  return `<w:p><w:r>${Array.from({ length: n }, (_, i) => `${i ? '<w:br/>' : ''}<w:t>${of}${i + 1}</w:t>`).join('')}</w:r></w:p>`
}
const row = (cells: string[], trPr = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join('')}</w:tr>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>${rows.join('')}</w:tbl>`
const WHOLE = '<w:cantSplit/>'

async function open(body: string) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, PARTS))))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}

const textOf = (b: Paragraph) => b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('').split('\n')

/** what the view measures of such a table: where its rows are, and where the lines of their cells */
function measured(t: Table): { ys: number[]; rows: RowUnits[] } {
  const ys = [0]
  const rows = t.rows.map((r): RowUnits => {
    const cells = r.cells.map((c): CellUnits => {
      let y = 0
      const blocks = c.blocks.map((b): BlockUnits => {
        const top = y
        if (b.t === 'tbl') {
          const m = measured(b)
          y += m.ys.at(-1)!
          return { top, bottom: y, ys: m.ys.map((v) => v + top), rows: m.rows }
        }
        const n = textOf(b as Paragraph).length
        y += n * LINE
        return { top, bottom: y, ys: Array.from({ length: n + 1 }, (_, i) => top + i * LINE), text: true }
      })
      return { pt: 0, pb: 0, blocks, merged: false }
    })
    const want = (r.h ?? 0) * (4 / 3)
    const h = Math.max(want, ...cells.map((c) => c.blocks.at(-1)!.bottom))
    ys.push(ys.at(-1)! + h)
    return { cells, h, want, cantSplit: !!r.cantSplit, exact: !!r.exact, min: 0 }
  })
  return { ys, rows }
}

/** the lines of the rows [from, to) of a table, as `TableView` shows them: of a row that is cut those of the part */
function linesIn(t: Table, from = 0, to = t.rows.length, fromRow?: RowBreak, toRow?: RowBreak): string[] {
  const inCell = (c: Table['rows'][0]['cells'][0], a?: Cur, z?: Cur) =>
    c.blocks.flatMap((b, i) => {
      if ((a && i < a.b) || (z && (i > z.b || (i === z.b && !showsSome(a, z))))) return []
      const [s, e] = [a?.b === i ? a : undefined, z?.b === i ? z : undefined]
      return b.t === 'tbl' ? linesIn(b, s?.l, e ? (e.row ? e.l + 1 : e.l) : undefined, s?.row, e?.row) : textOf(b as Paragraph).slice(s?.l ?? 0, e?.l)
    })
  return t.rows.slice(from, to).flatMap((r, i) => r.cells.flatMap((c, ci) => inCell(c, i ? undefined : fromRow?.cur[ci], from + i === to - 1 ? toRow?.cur[ci] : undefined)))
}

/** the pages of the view, by its own pagination: the lines on each and how high they are */
async function view(body: string, notes?: (table: Table) => Lines['notes'], footnotes?: PageFootnotes) {
  const { blocks } = await open(body)
  const heights = new WeakMap(), lines = new WeakMap<object, Lines>()
  for (const b of blocks) {
    const l: Lines = b.t === 'tbl' ? { ...measured(b), head: 0, notes: notes?.(b) } : { ys: b.t === 'p' ? textOf(b).map((_, i) => i * LINE).concat(textOf(b).length * LINE) : [0, 0] }
    lines.set(b, l)
    heights.set(b, l.ys.at(-1)!)
  }
  const pages = paginate(blocks, heights, blocks.length, PAGE * LINE, 1, undefined, lines, undefined, undefined, undefined, undefined, footnotes)
  const words = pages.map((page) =>
    blocks.slice(page.start, page.end).flatMap((b, i) => {
      const { from, to, fromRow, toRow } = pieceOf(page, page.start + i)
      return b.t === 'tbl' ? linesIn(b, from, to, fromRow, toRow) : b.t === 'p' ? textOf(b).slice(from, to) : []
    }),
  )
  return { pages, blocks, lines, words }
}

async function pdf(body: string): Promise<string[][]> {
  const pages = await docxPages(await open(body), { fonts: new FontBook([{ family: 'Test Em', src: FONT }]), part: async () => null })
  return pages.map((page) => {
    const out: string[] = []
    const walk = (items: DrawItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' ? out.push(it.text) : undefined))
    walk(page.items)
    return out
  })
}

/** the lines of each page shortly, by paragraph: `a1-3 b1` */
const short = (pages: string[][]) =>
  pages.map((words) => {
    const of = new Map<string, number[]>()
    for (const w of words) {
      const [, name, n] = /^([a-z]+)(\d+)$/.exec(w)!
      of.set(name, [...(of.get(name) ?? []), Number(n)])
    }
    const sorted = [...of].sort(([a], [b]) => a.length - b.length || (a < b ? -1 : 1))
    return sorted.map(([name, ns]) => `${name}${Math.min(...ns)}${ns.length > 1 ? `-${Math.max(...ns)}` : ''}`).join(' ')
  })

/** the pages by both, which agree: none of the view's is longer than its paper */
async function pagesOf(body: string) {
  const v = await view(body)
  expect(short(v.words)).toEqual(short(await pdf(body)))
  expect(Math.max(...v.pages.map((x) => x.used))).toBeLessThanOrEqual(PAGE * LINE + 0.01)
  return short(v.words)
}

describe('a table in a cell that a page cuts', () => {
  test('the long text of the issue goes on over three pages, and the rows after it follow', async () => {
    expect(await pagesOf(p(3) + tbl(row([tbl(row([p(22)])) + p(1), p(1)]), row([p(1), p(1)])))).toEqual(['a1-3 b1-7 d1', 'b8-17', 'b18-22 c1 e1 f1'])
  })

  test('its rows that fit stay, and each cell of the one that does not goes on from its own line', async () => {
    expect(await pagesOf(tbl(row([p(2) + tbl(row([p(3), p(1)]), row([p(8), p(2) + p(5)]), row([p(4), p(1)])) + p(2)])) + p(1))).toEqual(['a1-2 b1-3 c1 d1-5 e1-2 f1-3', 'd6-8 f4-5 g1-4 h1 i1-2 j1'])
  })

  test('a row of it whose cells do not all show a line there goes to the next page, as one that may not be split', async () => {
    const two = (trPr: string) => tbl(row([p(8) + tbl(row([p(1)]), row([p(3), p(1)], trPr)) + p(1)]))
    expect(await pagesOf(two(''))).toEqual(['a1-8 b1 c1 d1', 'c2-3 e1'])
    named = 0
    expect(await pagesOf(two(WHOLE))).toEqual(['a1-8 b1', 'c1-3 d1 e1'])
  })

  test('one that may not be split is cut where it is higher than a page, when nothing else is on it', async () => {
    expect(await pagesOf(tbl(row([p(2) + tbl(row([p(13)], WHOLE)) + p(1)])))).toEqual(['a1-2', 'b1-10', 'b11-13 c1'])
    named = 0
    // (the cell beside it has more to show first)
    expect(await pagesOf(tbl(row([tbl(row([p(1)]), row([p(12)], WHOLE)) + p(1), p(11)])))).toEqual(['a1 d1-10', 'd11', 'b1-10', 'b11-12 c1'])
  })

  test('a table in a table in a cell is cut too', async () => {
    const deep = tbl(row([p(1), tbl(row([p(6)]), row([tbl(row([p(2), p(9)]), row([p(3)])) + p(1)])) + p(1)]))
    expect(await pagesOf(tbl(row([deep + p(1)])) + p(1))).toEqual(['a1 b1-6 c1-2 d1-4', 'd5-9 e1-3 f1 g1', 'h1 i1'])
  })

  test('rows with a height, and the height of a row that is cut', async () => {
    expect(await pagesOf(p(4) + tbl(row([tbl(row([p(1)], '<w:trHeight w:val="960"/>'), row([p(6)], '<w:trHeight w:val="1920"/>')) + p(1)]), row([p(2)])))).toEqual(['a1-4 b1 c1-2', 'c3-6 d1 e1-2'])
  })

  test('made-up documents: both make the same pages, none longer than its paper', async () => {
    let seed = 1937
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const text = () => p(1 + rnd(rnd(3) ? 3 : 14))
    const table = (deep: number): string => {
      const cols = 1 + rnd(2)
      const rows = Array.from({ length: 1 + rnd(4) }, () => {
        const cells = Array.from({ length: cols }, () => (deep < 3 && rnd(5) < 2 ? (rnd(2) ? text() : '') + table(deep + 1) + text() : rnd(3) ? text() : text() + text()))
        return row(cells, `${rnd(6) ? '' : WHOLE}${rnd(6) ? '' : `<w:trHeight w:val="${240 * (1 + rnd(6))}"/>`}`)
      })
      return tbl(...rows)
    }
    for (let d = 0; d < 150; d++) {
      named = 0
      await pagesOf((rnd(3) ? text() : '') + table(1) + text())
    }
  })
})

test('a footnote goes with the line of its mark', async () => {
  const body = p(1) + tbl(row([tbl(row([p(1)]), row([p(20)])) + p(1)]))
  const NOTE = { h: 2 * LINE, take: (_: number | undefined, room: number) => (room < 2 * LINE ? { h: 0, none: true, from: 0, to: 0 } : { h: 2 * LINE, none: false, from: 0, to: 2 }) }
  const on = async (line: number) => {
    const v = await view(body, () => [{ key: 'foot:1', unit: 0, line: 0, cell: { c: 0, b: 0, l: 1, in: { c: 0, b: 0, l: line } } }], { sep: LINE, body: () => NOTE })
    return v.pages.map((x, i) => `${short(v.words)[i]}${x.notes ? ' +note' : ''}`)
  }
  named = 0
  // (three lines of the page less where it is)
  expect(await on(3)).toEqual(['a1 b1 c1-5 +note', 'c6-15', 'c16-20 d1'])
  expect(await on(10)).toEqual(['a1 b1 c1-8', 'c9-15 +note', 'c16-20 d1'])
  // (on no page that has not the room for it)
  expect(await on(5)).toEqual(['a1 b1 c1-5', 'c6-12 +note', 'c13-20 d1'])
})

test('the page of a place in it, and whether the lines it is cut at are read', async () => {
  const v = await view(p(1) + tbl(row([p(1) + tbl(row([p(1)]), row([p(3), p(20)])) + p(1)])))
  const l = v.lines.get(v.blocks[1])!
  const page = (o: number, ci = 0, at = 0) => cellPage(v.pages, 1, 0, { ci: 0, cp: 1, o, in: { ci, cp: 0, o: at } }, l)
  expect(short(v.words)).toEqual(['a1 b1 c1 d1-3 e1-7', 'e8-17', 'e18-20 f1'])
  const brk = v.pages[1].fromRow!
  expect(unreadAt(l.rows![0], brk)).toBe(true)
  // (each line of the long text is 3 characters and its break)
  l.rows![0]!.cells[0].blocks[1].rows![1]!.cells[1].blocks[0].at = Array.from({ length: 20 }, (_, i) => i * 4)
  expect(unreadAt(l.rows![0], brk)).toBe(false)
  expect([page(0), page(1), page(1, 0, 9), page(1, 1, 0), page(1, 1, 27), page(1, 1, 28), page(1, 1, 68)]).toEqual([0, 0, 0, 0, 0, 1, 2])
  // (the paragraphs of the cell around it)
  expect([0, 2].map((cp) => cellPage(v.pages, 1, 0, { ci: 0, cp, o: 0 }, l))).toEqual([0, 2])
})

test('rows that stand apart: a part has half of the room between two of them at its end and at its start, none beside a row that is cut', () => {
  const text = (top: number, n: number): BlockUnits => ({ top, bottom: top + n * 10, ys: Array.from({ length: n + 1 }, (_, i) => top + i * 10), text: true })
  const units = (blocks: BlockUnits[], cantSplit = false): RowUnits => ({ cells: [{ pt: 0, pb: 0, merged: false, blocks }], h: blocks.at(-1)!.bottom, want: 0, cantSplit, exact: false, min: 0 })
  // (rows of 30, 30 and 50 px, 4 px between them and around them, and a line below them)
  const outer = units([{ top: 0, bottom: 126, ys: [4, 38, 72, 122], rows: [units([text(0, 3)], true), units([text(0, 3)], true), units([text(0, 5)])], gap: 4 }, text(126, 1)])
  expect(cutRow(outer, undefined, 35, false)).toBeUndefined()
  const first = cutRow(outer, undefined, 36, false)!
  expect(first).toMatchObject({ h: 36, to: { cur: [{ b: 0, l: 1 }], rest: 100 } })
  const next = cutRow(outer, first.to, 56, false)!
  // (2 of the room above the second row, 30, the 4 to the third and two lines of that)
  expect(next).toMatchObject({ h: 56, to: { cur: [{ b: 0, l: 2, row: { h: 20, rest: 30 } }], rest: 44 } })
  expect(cutRow(outer, next.to, 44, false)).toEqual({ h: 44 })
})

test('a footnote in a row that may not be split and is higher than a page: the page has room for it', async () => {
  const body = p(1) + tbl(row([tbl(row([p(20)], WHOLE)) + p(1)]))
  const NOTE = { h: 2 * LINE, take: (_: number | undefined, room: number) => (room < 2 * LINE ? { h: 0, none: true, from: 0, to: 0 } : { h: 2 * LINE, none: false, from: 0, to: 2 }) }
  const v = await view(body, () => [{ key: 'foot:1', unit: 0, line: 0, cell: { c: 0, b: 0, l: 0, in: { c: 0, b: 0, l: 3 } } }], { sep: LINE, body: () => NOTE })
  expect(v.pages.map((x, i) => `${short(v.words)[i]}${x.notes ? ' +note' : ''}`)).toEqual(['a1', 'b1-7 +note', 'b8-17', 'b18-20 c1'])
})

test('a row that takes no place above one that may not be split', () => {
  const text = (top: number, n: number): BlockUnits => ({ top, bottom: top + n * 10, ys: Array.from({ length: n + 1 }, (_, i) => top + i * 10), text: true })
  const units = (cells: BlockUnits[][], cantSplit = false): RowUnits => ({ cells: cells.map((blocks) => ({ pt: 0, pb: 0, merged: false, blocks })), h: Math.max(...cells.map((c) => c.at(-1)!.bottom)), want: 0, cantSplit, exact: false, min: 0 })
  const inner: BlockUnits = { top: 0, bottom: 50, ys: [0, 0, 50], rows: [undefined, units([[text(0, 5)]], true)] }
  // (higher than the page it is at the top of: cut, as without the hidden row)
  expect(cutRow(units([[inner]]), undefined, 30, true)).toMatchObject({ h: 30, to: { cur: [{ b: 0, l: 1, row: { h: 30, rest: 20 } }], rest: 20 } })
  // (the cell has nothing to show in what is left of a page: the row is not cut there)
  expect(cutRow(units([[inner], [text(0, 9)]]), undefined, 30, false)).toBeUndefined()
})
