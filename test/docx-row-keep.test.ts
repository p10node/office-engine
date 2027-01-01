/**
 * "Keep with next" on the paragraphs of table rows (#754): the rows stay on one page, in the PDF and by the view's
 * pagination, which decide by `keep-rows.ts`. And "Page break before" on them (#1734).
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { DrawItem, Page } from '../src/core/draw/types'
import type { Block } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { paginate, type Lines } from '../src/react/docx/paginate'
import { bareDocx, para } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
/** a character 16 px wide, a line 16 px high: a letter page with margins of an inch holds 54 */
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const PAGE = 54

async function open(body: string) {
  const blob = await bareDocx(body, { rPrDefault: RPR })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}

/** the words of each page of the PDF */
async function pdf(body: string): Promise<string[][]> {
  const pages = await docxPages(await open(body), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  return pages.map((p) => {
    const found: { x: number; y: number; text: string }[] = []
    const walk = (items: DrawItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' ? found.push(it) : undefined))
    walk((p as Page).items)
    return found.sort((a, b) => a.y - b.y || a.x - b.x).map((t) => t.text)
  })
}

/** the same pages by the view's pagination, with the heights of one line a paragraph, and of its first cell's a row (or of `tall` lines) */
async function view(body: string, tall: Record<string, number> = {}, cols = 1): Promise<string[][]> {
  const { blocks } = await open(body)
  const text = (b: Block): string => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
  const rowText = (b: Block & { t: 'tbl' }, r: number) => text(b.rows[r].cells[0].blocks[0])
  const heights = new WeakMap<Block, number>()
  const lines = new WeakMap<Block, Lines>()
  for (const b of blocks) {
    const ys = [0]
    if (b.t === 'tbl') {
      b.rows.forEach((_, r) => ys.push(ys[r] + 16 * (tall[rowText(b, r)] ?? rowText(b, r).split('\n').length)))
      let head = 0
      while (b.rows[head]?.header) head++
      lines.set(b, { ys, head })
    } else ys.push(16)
    heights.set(b, ys[ys.length - 1])
    if (b.t === 'p') lines.set(b, { ys })
  }
  return paginate(blocks, heights, blocks.length, PAGE * 16, cols, undefined, lines).map((p) => {
    const out: string[] = []
    for (let i = p.start; i < p.end; i++) {
      const b = blocks[i]
      if (b.t !== 'tbl') out.push(text(b))
      else {
        const from = i === p.start ? p.from : 0
        const to = i === p.end - 1 && p.to !== undefined ? p.to : b.rows.length
        for (let r = from; r < to; r++) out.push(...rowText(b, r).split('\n'))
      }
    }
    return out.filter(Boolean)
  })
}

const KEEP = '<w:keepNext/>'
const cell = (text: string, pPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(text, pPr)}</w:tc>`
const row = (text: string, pPr = '', trPr = '<w:cantSplit/>', second = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cell(text, pPr)}${second}</w:tr>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`
const before = (n: number) => Array.from({ length: n }, (_, i) => para(`p${i}`)).join('')
/** the text of a row of `n` lines */
const high = (text: string, n: number) => Array.from({ length: n }, (_, i) => `${text}${i + 1}`).join('\n')
const signature = tbl(row('Title', KEEP), row('Sign', KEEP), row('Name', KEEP)) + para('End')

/** the page each of `words` is on, by both, which agree */
async function pages(body: string, words: string[], tall?: Record<string, number>, cols?: number) {
  const of = (got: string[][]) => words.map((w) => got.findIndex((p) => p.includes(w)) + 1)
  const a = of(await pdf(body))
  expect(of(await view(body, tall, cols))).toEqual(a)
  return a
}

describe('rows kept with the next', () => {
  const rows = ['Title', 'Sign', 'Name', 'End']

  test('the rows of the issue move together', async () => {
    expect(await pages(before(PAGE - 4) + signature, rows)).toEqual([1, 1, 1, 1])
    expect(await pages(before(PAGE - 3) + signature, rows)).toEqual([2, 2, 2, 2])
    expect(await pages(before(PAGE - 2) + signature, rows)).toEqual([2, 2, 2, 2])
    expect(await pages(before(PAGE - 1) + signature, rows)).toEqual([2, 2, 2, 2])
  })

  test('the paragraph before goes with them', async () => {
    expect(await pages(before(PAGE - 4) + para('Lead', KEEP) + signature, ['Lead', ...rows])).toEqual([2, 2, 2, 2, 2])
  })

  test('the last row goes with the paragraph after the table only when it keeps with next', async () => {
    const t = tbl(row('a', KEEP), row('b')) + para('End')
    expect(await pages(before(PAGE - 2) + t, ['a', 'b', 'End'])).toEqual([1, 1, 2])
    const k = tbl(row('a', KEEP), row('b', KEEP)) + para('End')
    expect(await pages(before(PAGE - 2) + k, ['a', 'b', 'End'])).toEqual([2, 2, 2])
    const alone = tbl(row('a'), row('b', KEEP)) + para('End')
    expect(await pages(before(PAGE - 2) + alone, ['a', 'b', 'End'])).toEqual([1, 2, 2])
  })

  test('only the first paragraph of the first cell counts', async () => {
    const other = tbl(row('a', '', '<w:cantSplit/>', cell('x', KEEP)), row('b')) + para('End')
    expect(await pages(before(PAGE - 1) + other, ['a', 'b'])).toEqual([1, 2])
  })

  test('rows higher than a page are let go', async () => {
    const long = tbl(...Array.from({ length: 70 }, (_, i) => row(`r${i}`, KEEP))) + para('End')
    expect(await pages(before(10) + long, ['r0', 'r43', 'r44', 'r69', 'End'])).toEqual([1, 1, 2, 2, 2])
    // (a paragraph before it that keeps with next is let go too, and stays with the first row)
    expect(await pages(before(10) + para('Lead', KEEP) + long, ['Lead', 'r0'])).toEqual([1, 1])
  })

  test('header rows go with the rows kept, and repeat above them', async () => {
    const head = '<w:cantSplit/><w:tblHeader/>'
    const t = tbl(row('H', '', head), row('a'), row('b'), row('c', KEEP), row('d')) + para('End')
    expect(await pages(before(PAGE - 4) + t, ['b', 'c', 'd'])).toEqual([1, 2, 2])
    expect((await pdf(before(PAGE - 4) + t))[1].slice(0, 2)).toEqual(['H', 'c'])
    // kept from the first body row on: the header rows are not left alone at the foot
    const from = tbl(row('H', '', head), row('a', KEEP), row('b', KEEP), row('c')) + para('End')
    expect(await pages(before(PAGE - 3) + from, ['H', 'a', 'c'])).toEqual([2, 2, 2])
  })

  test('a paragraph kept with a table goes with its header rows and the first row below them, however high they are (#1936)', async () => {
    const t = (n: number) => tbl(row(high('H', n), '', '<w:cantSplit/><w:tblHeader/>'), row('a'), row('b')) + para('End')
    for (const n of [5, 30]) {
      expect(await pages(before(PAGE - n - 2) + para('Lead', KEEP) + t(n), ['Lead', 'H1', 'a', 'b'])).toEqual([1, 1, 1, 2])
      expect(await pages(before(PAGE - n - 1) + para('Lead', KEEP) + t(n), ['Lead', 'H1', 'a', 'b'])).toEqual([2, 2, 2, 2])
    }
  })

  test('in text columns the rows move to the next page together from the last column', async () => {
    const two = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/></w:sectPr></w:pPr></w:p>'
    expect(await pages(before(PAGE * 2 - 2) + signature + two, rows.slice(0, 3), undefined, 2)).toEqual([2, 2, 2])
    expect(await pages(before(PAGE - 2) + signature + two, rows.slice(0, 3), undefined, 2)).toEqual([1, 1, 1])
  })

  test('without "keep with next" the table is cut as before', async () => {
    const t = tbl(row('a'), row('b'), row('c')) + para('End')
    expect(await pages(before(PAGE - 1) + t, ['a', 'b', 'c'])).toEqual([1, 2, 2])
  })
})

describe('header rows of any height (#1936)', () => {
  const HEAD = '<w:cantSplit/><w:tblHeader/>'

  test('go to the next page with the first row below them, where that does not fit', async () => {
    const t = (...heads: number[]) => tbl(...heads.map((n, i) => row(high(`H${i}-`, n), '', HEAD)), row('a'), row('b')) + para('End')
    // (the first is lower than half a page: repeated)
    for (const heads of [[20], [27], [40], [10, 20, 5]]) {
      const n = heads.reduce((a, b) => a + b, 0)
      const first = heads.map((_, i) => `H${i}-1`)
      expect(await pages(before(PAGE - n - 1) + t(...heads), [...first, 'a', 'b'])).toEqual([...first.map(() => 1), 1, 2])
      for (const less of [0, 2, 9]) expect(await pages(before(PAGE - n + less) + t(...heads), [...first, 'a', 'b'])).toEqual([...first.map(() => 2), 2, 2])
    }
    // those that fill a page have it alone
    expect(await pages(before(3) + t(30, 24), ['p2', 'H0-1', 'H1-24', 'a', 'b'])).toEqual([1, 2, 2, 3, 3])
  })

  test('made-up documents: both make the same pages, and a header row ends one only at its top', async () => {
    let seed = 1936
    const rnd = (n: number) => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n
    for (let d = 0; d < 80; d++) {
      const words: string[] = []
      const heads = new Set<string>()
      let body = ''
      for (let t = 0; t < 3; t++) {
        for (let i = rnd(50); i > 0; i--) body += para((words.push(`p${words.length}`), words.at(-1)!), rnd(8) ? '' : KEEP)
        const k = 1 + rnd(3)
        const rows = Array.from({ length: k + 1 + rnd(30) }, (_, r) => {
          const text = high(`r${words.length}-`, r < k ? 1 + rnd(18) : 1 + rnd(3))
          words.push(...text.split('\n'))
          if (r < k) for (const w of text.split('\n')) heads.add(w)
          return row(text, '', r < k ? HEAD : '<w:cantSplit/>')
        })
        body += tbl(...rows) + para((words.push(`e${words.length}`), words.at(-1)!))
      }
      const [a, b] = [await pdf(body), await view(body)]
      const of = (got: string[][]) => words.map((w) => `${w} ${got.findIndex((p) => p.includes(w)) + 1}`)
      expect({ d, pages: of(b) }).toEqual({ d, pages: of(a) })
      expect({ d, ends: b.filter((p) => heads.has(p.at(-1)!) && !p.every((w) => heads.has(w))) }).toEqual({ d, ends: [] })
    }
  })
})

const PB = '<w:pageBreakBefore/>'
describe('rows that begin a page', () => {
  const HEAD = '<w:cantSplit/><w:tblHeader/>'

  test('a row goes to a new page, with the rows after it', async () => {
    const t = (split: string) => para('p') + tbl(row('a', '', split), row('b', '', split), row('c', PB, split), row('d', '', split), row('e', PB, split)) + para('End')
    for (const split of ['<w:cantSplit/>', '']) expect(await pages(t(split), ['p', 'a', 'b', 'c', 'd', 'e', 'End'])).toEqual([1, 1, 1, 2, 2, 3, 3])
  })

  test('so does the table when it is its first row, but no page is left empty', async () => {
    const t = tbl(row('a', PB), row('b')) + para('End')
    expect(await pages(para('p') + t, ['p', 'a', 'b', 'End'])).toEqual([1, 2, 2, 2])
    expect(await pages(t, ['a', 'b', 'End'])).toEqual([1, 1, 1])
    // (where the page is full already the row begins the next one, not the one after it)
    expect(await pages(before(PAGE) + t, ['p53', 'a', 'End'])).toEqual([1, 2, 2])
    expect(await pages(before(PAGE - 1) + tbl(row('x'), row('a', PB)), ['x', 'a'])).toEqual([1, 2])
  })

  test('the paragraph of any cell counts, but only the first of it', async () => {
    const other = tbl(row('a'), row('b', '', '', cell('x', PB))) + para('End')
    expect(await pages(other, ['a', 'b', 'End'])).toEqual([1, 2, 2])
    const later = tbl(row('a'), `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para('b')}${para('later', PB)}</w:tc></w:tr>`, row('c'))
    expect(await pages(later, ['a', 'b', 'c'], { b: 2 })).toEqual([1, 1, 1])
    const inner = tbl(row('a'), `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${tbl(row('in', PB))}${para('')}</w:tc></w:tr>`, row('c'))
    expect((await pdf(inner)).length).toBe(1)
  })

  test('header rows repeat above it, and do not begin a page themselves but for the first', async () => {
    const t = tbl(row('H', '', HEAD), row('a'), row('b', PB)) + para('End')
    expect(await pages(para('p') + t, ['a', 'b', 'End'])).toEqual([1, 2, 2])
    expect((await pdf(para('p') + t))[1]).toEqual(['H', 'b', 'End'])
    const first = tbl(row('H', '', HEAD), row('a', PB), row('b')) + para('End')
    expect(await pages(para('p') + first, ['a', 'b', 'End'])).toEqual([2, 2, 2])
    expect(await pdf(para('p') + first)).toEqual([['p', 'H'], ['H', 'a', 'b', 'End']])
    const two = tbl(row('H', PB, HEAD), row('I', PB, HEAD), row('a')) + para('End')
    expect(await pages(para('p') + two, ['p', 'H', 'I', 'a', 'End'])).toEqual([1, 2, 2, 2, 2])
  })

  test('nothing is kept with it', async () => {
    const t = tbl(row('a', KEEP), row('b', KEEP), row('c', PB + KEEP), row('d')) + para('End')
    expect(await pages(before(PAGE - 2) + t, ['a', 'b', 'c', 'd'])).toEqual([1, 1, 2, 2])
    expect(await pages(before(3) + para('Lead', KEEP) + tbl(row('a', PB)), ['Lead', 'a'])).toEqual([1, 2])
  })

  test('long tables, a row after a page end and several columns', async () => {
    const long = (at: number[]) => tbl(...Array.from({ length: 130 }, (_, i) => row(`r${i}`, at.includes(i) ? PB : ''))) + para('End')
    expect(await pages(long([10, 70]), ['r9', 'r10', 'r63', 'r64', 'r69', 'r70', 'r123', 'r124', 'End'])).toEqual([1, 2, 2, 3, 3, 4, 4, 5, 5])
    // (the row that begins a page where one begins anyway)
    expect(await pages(long([54, 108]), ['r53', 'r54', 'r107', 'r108', 'End'])).toEqual([1, 2, 2, 3, 3])
  })

  test('a cell merged down past it, and a floating table, which stands where it is placed', async () => {
    const m = (text: string, v: string, pPr = '') => `<w:tr>${`<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:vMerge${v}/></w:tcPr>${para(v ? 'M' : '')}</w:tc>`}${cell(text, pPr)}</w:tr>`
    const got = await pdf(para('p') + tbl(m('a', ' w:val="restart"'), m('b', ''), m('c', '', PB)) + para('End'))
    expect(got).toEqual([['p', 'M', 'a', 'b'], ['c', 'End']])
    const float = tbl(row('a'), row('b', PB)).replace('<w:tblPr>', '<w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="5000" w:tblpY="5000"/>')
    expect((await pdf(para('p') + float + para('End'))).length).toBe(1)
  })

  test('made-up documents: such a row is the first of its page, and both make the same pages', async () => {
    let seed = 1734
    const rnd = (n: number) => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n
    for (let d = 0; d < 120; d++) {
      const words: string[] = []
      const begin: string[] = []
      let body = ''
      for (let t = 0; t < 3; t++) {
        for (let i = rnd(3) ? rnd(40) : 0; i > 0; i--) body += para((words.push(`p${words.length}`), words.at(-1)!), rnd(9) ? '' : KEEP)
        const heads = rnd(3) ? 0 : 1 + rnd(2)
        const n = heads + 1 + rnd(rnd(3) ? 6 : 90)
        const rows = Array.from({ length: n }, (_, r) => {
          const text = `r${words.length}`
          words.push(text)
          const pb = !rnd(n > 10 ? 12 : 4)
          if (pb && (!r || r >= heads)) begin.push(text)
          return row(text, (pb ? PB : '') + (rnd(5) ? '' : KEEP), `<w:cantSplit/>${r < heads ? '<w:tblHeader/>' : ''}`)
        })
        body += tbl(...rows) + para((words.push(`e${words.length}`), words.at(-1)!))
      }
      const [a, b] = [await pdf(body), await view(body)]
      const of = (got: string[][]) => words.map((w) => `${w} ${got.findIndex((p) => p.includes(w)) + 1}`)
      expect({ d, pages: of(b) }).toEqual({ d, pages: of(a) })
      // (the view's pages are without the header rows shown again)
      expect({ d, first: begin.filter((w) => !b.some((p) => p[0] === w)) }).toEqual({ d, first: [] })
    }
  })
})
