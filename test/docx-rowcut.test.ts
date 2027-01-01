/** A table row cut by a page end (#766): which line each of its cells goes on from, and the pages that makes */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { testFont } from './font-builder'
import type { Block } from '../src/core/docx/types'
import { columnsOf, paginate, pieceOf, type Lines } from '../src/react/docx/paginate'
import { cutRow, type RowUnits } from '../src/react/docx/rowcut'

/** a row whose cells hold one paragraph of so many lines of 10 px */
const row = (cells: number[], o: Partial<RowUnits> = {}): RowUnits => ({
  cells: cells.map((n) => ({ pt: 0, pb: 0, merged: false, blocks: [{ top: 0, bottom: n * 10, ys: Array.from({ length: n + 1 }, (_, i) => i * 10), text: true }] })),
  h: Math.max(...cells) * 10,
  want: 0,
  cantSplit: false,
  exact: false,
  min: 0,
  ...o,
})

/** the pages of a table of these rows after `before` px, on pages 100 px high */
function pages(rows: RowUnits[], before = 0, head = 0) {
  const ys = [0]
  for (const r of rows) ys.push(ys[ys.length - 1] + r.h)
  const lead: Block = { t: 'p', ps: {}, runs: [] }
  const table: Block = { t: 'tbl', cols: [100], rows: rows.map((r, i) => ({ cells: [], cantSplit: r.cantSplit, exact: r.exact, header: i < head })) }
  const heights = new WeakMap<Block, number>([
    [lead, before],
    [table, ys[ys.length - 1]],
  ])
  const lines = new WeakMap<Block, Lines>([[table, { ys, head, rows }]])
  return paginate([lead, table], heights, 2, 100, 1, undefined, lines).map((p) => {
    const c = columnsOf(p)[0]
    const { from, to, fromRow, toRow } = pieceOf(c, 1)
    return c.end < 2 ? '' : `${from}${fromRow ? `+${fromRow.used}` : ''}-${to ?? rows.length}${toRow ? `:${toRow.cur.map((x) => x.l).join(',')}` : ''}`
  })
}

describe('a row cut by a page end', () => {
  test('each cell goes on from its own line; one that has ended shows no more', () => {
    const part = cutRow(row([3, 30]), undefined, 100, false)!
    expect(part.h).toBe(100)
    expect(part.to!.cur).toEqual([{ b: 1, l: 0 }, { b: 0, l: 10 }])
    expect(part.to!.rest).toBe(200)
    const next = cutRow(row([3, 30]), part.to, 100, true)!
    expect(next.to!.cur[1]).toEqual({ b: 0, l: 20 })
    expect(cutRow(row([3, 30]), next.to, 100, true)).toEqual({ h: 100 })
  })

  test('every cell shows its first line with the others, or the row is not cut there', () => {
    const tall = row([1, 5])
    tall.cells[0].blocks[0] = { top: 0, bottom: 40, ys: [0, 40] }
    expect(cutRow(tall, undefined, 30, false)).toBeUndefined()
    expect(cutRow(tall, undefined, 40, false)!.to!.cur[1]).toEqual({ b: 0, l: 4 })
  })

  test('over three pages, after what is on the first', () => {
    expect(pages([row([25])], 30)).toEqual(['0-1:7', '0+70-1:17', '0+170-1'])
  })

  test('not a row that may not be split, unless it is higher than a page and at the top of one', () => {
    expect(pages([row([8], { cantSplit: true })], 30)).toEqual(['', '0-1'])
    expect(pages([row([15], { cantSplit: true })], 30)).toEqual(['', '0-1:10', '0+100-1'])
    expect(pages([row([15], { exact: true })], 30)).toEqual(['', '0-1'])
  })

  test('not a header row, which is repeated above what goes on', () => {
    expect(pages([row([2]), row([20])], 0, 1)).toEqual(['0-2:8', '1+80-2:16', '1+160-2'])
    // (the header rows do not stand alone with the start of the first row below the text before, as in the PDF)
    expect(pages([row([2]), row([20])], 30, 1)).toEqual(['', '0-2:8', '1+80-2:16', '1+160-2'])
    expect(pages([row([8]), row([2])], 30, 1)).toEqual(['', '0-2'])
  })

  test('header rows too high to be repeated do not stand alone at the foot of a page either, nor part there (#1936)', () => {
    // (lower than half a page they are repeated, and did not before)
    expect(pages([row([4]), row([2]), row([2])], 50, 1)).toEqual(['', '0-3'])
    for (const h of [5, 6]) expect(pages([row([h]), row([2]), row([2])], 40, 1)).toEqual(['', '0-3'])
    expect(pages([row([5]), row([1]), row([2])], 40, 1)).toEqual(['0-2', '2-3'])
    // all three fit, and two of three
    for (const before of [40, 60]) expect(pages([row([2]), row([3]), row([1]), row([2])], before, 3)).toEqual(['', '0-4'])
    // (rows below them that take no place stand with them)
    expect(pages([row([6]), row([0]), row([0]), row([2])], 40, 1)).toEqual(['', '0-4'])
  })

  test('header rows that fill a page stand on it alone, and no line of the next row makes it higher; one higher than a page is cut (#1936)', () => {
    expect(pages([row([10]), row([2]), row([2])], 30, 1)).toEqual(['', '0-1', '1-3'])
    expect(pages([row([9]), row([2]), row([2])], 0, 1)).toEqual(['0-2:1', '1+10-3'])
    expect(pages([row([25]), row([2]), row([2])], 30, 1)).toEqual(['', '0-1:10', '0+100-1:20', '0+200-3'])
    expect(pages([row([3]), row([25]), row([2])], 30, 2)).toEqual(['', '0-1', '1-2:10', '1+100-2:20', '1+200-3'])
  })

  test('rows that take no place at the top of a table begin no page of their own (#1936)', () => {
    // hidden header rows, and a first row they stand above: it begins where the text above ends, or is cut there
    expect(pages([row([0]), row([25]), row([2])], 30, 2)).toEqual(['', '0-2:10', '1+100-2:20', '1+200-3'])
    expect(pages([row([0]), row([0]), row([8]), row([2])], 60, 1)).toEqual(['0-3:4', '2+40-4'])
  })

  test('a height asked for that is higher than a page goes on over as many as it takes', () => {
    expect(pages([row([1], { want: 250, h: 250 })])).toEqual(['0-1:0', '0+100-1:0', '0+200-1'])
  })

  test('pages of a very long row take time with their number, not its square', () => {
    const time = (n: number) => {
      const rows = [row([n])]
      const at = performance.now()
      for (let i = 0; i < 5; i++) pages(rows)
      return performance.now() - at
    }
    time(2000)
    expect(time(32_000)).toBeLessThan(time(4000) * 40 + 50)
  })
})

// Cells that stand apart: the view draws the whole gap above and below a part of a table, the PDF has only what is of its
// rows there. The view's cuts are those of the PDF, on rows as the browser draws them: 8 px apart, lines of 16 px
describe('a table whose cells stand apart', () => {
  const GAP = 8
  /** rows of cells, each the line counts of its paragraphs; `head`: leading header rows */
  type Rows = number[][][]
  const names = 'abcdefghij'
  const xml = (lead: number, table: Rows, head: number) => {
    const para = (of: string, from: number, n: number) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/><w:widowControl w:val="0"/></w:pPr>${Array.from({ length: n }, (_, i) => `<w:r><w:t>${of}${from + i}</w:t>${i < n - 1 ? '<w:br/>' : ''}</w:r>`).join('')}</w:p>`
    const rows = table.map((cells, r) => `<w:tr>${r < head ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cells.map((ps, c) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${ps.map((n, p) => para(`r${r}${names[c]}${names[p]}x`, 1, n)).join('')}</w:tc>`).join('')}</w:tr>`)
    const before = Array.from({ length: lead }, (_, i) => para('p', i + 1, 1)).join('')
    return `${before}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblCellSpacing w:w="60" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`
  }
  const pdf = async (body: string) => {
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body))))
    const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
    const pages = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 300, space: 200 }) }]), part: async () => null })
    return pages.map((page) => {
      const out: string[] = []
      const walk = (items: DrawItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' ? out.push(...it.text.split(/\s+/).filter((w) => /^r/.test(w))) : undefined))
      walk(page.items)
      return out.sort()
    })
  }
  /** the table's lines on each page as the view cuts it, from the geometry the browser gives such a table */
  const view = (lead: number, table: Rows, head: number) => {
    const count = (c: number[]) => c.reduce((a, b) => a + b, 0)
    const units: RowUnits[] = table.map((cells, r) => {
      const h = Math.max(...cells.map(count)) * 16
      return {
        cells: cells.map((ps) => {
          let top = 0
          const blocks = ps.map((n) => {
            const b = { top, bottom: top + n * 16, ys: Array.from({ length: n + 1 }, (_, i) => top + i * 16), text: true }
            top = b.bottom
            return b
          })
          return { pt: 0, pb: 0, merged: false, blocks }
        }),
        h: h + (r < table.length - 1 ? GAP : 0),
        want: 0,
        cantSplit: false,
        exact: false,
        min: 0,
      }
    })
    const ys = [GAP]
    for (const u of units) ys.push(ys[ys.length - 1] + u.h)
    const paras: Block[] = Array.from({ length: lead }, () => ({ t: 'p', ps: {}, runs: [] }))
    const block = { t: 'tbl', cols: [200, 200], look: { gap: (GAP * 3) / 4 }, rows: table.map((_, r) => ({ cells: [], header: r < head })) } as unknown as Block
    const heights = new WeakMap<Block, number>([...paras.map((p) => [p, 16] as const), [block, ys[ys.length - 1] + GAP]])
    const lines = new WeakMap<Block, Lines>([[block, { ys, head, rows: units }]])
    const out: string[][] = []
    for (const page of paginate([...paras, block], heights, lead + 1, 864, 1, undefined, lines)) {
      const c = columnsOf(page)[0]
      const got: string[] = []
      if (c.end > lead) {
        const { from, to, fromRow, toRow } = pieceOf(c, lead)
        for (let r = 0; r < table.length; r++) {
          const repeated = !!from && r < head
          if (!repeated && (r < from || r >= (to ?? table.length))) continue
          table[r].forEach((ps, ci) =>
            ps.forEach((n, p) => {
              const a = r === from && fromRow ? fromRow.cur[ci] : undefined
              const z = r === (to ?? 0) - 1 && toRow ? toRow.cur[ci] : undefined
              for (let i = 0; i < n; i++) if ((!a || p > a.b || (p === a.b && i >= a.l)) && (!z || p < z.b || (p === z.b && i < z.l))) got.push(`r${r}${names[ci]}${names[p]}x${i + 1}`)
            }),
          )
        }
      }
      out.push(got.sort())
    }
    return out
  }
  const check = async (lead: number, table: Rows, head = 0) => expect(view(lead, table, head)).toEqual(await pdf(xml(lead, table, head)))

  test('rows cut between lines, after body text', () => check(40, [[[30], [20]], [[70], [1, 40]], [[1], [1]]]))
  test('many short rows', () => check(30, Array.from({ length: 12 }, () => [[4], [2]])))
  test('with header rows repeated, and rows that move whole', async () => {
    await check(20, [[[2], [1]], [[60], [3]], [[40], [50]], [[2], [2]]], 1)
    await check(3, Array.from({ length: 30 }, (_, i) => [[(i % 5) + 1], [2]]), 2)
  })
})
