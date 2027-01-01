/** Line numbers, the lines around a page, text in the middle of a page and the empty page before a section (#329) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem } from '../src/core/draw/types'
import { borderBox, countLine, dropOf, type LineCount } from '../src/core/docx/sections'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { Block, LineNumbers, Paragraph, SectExtra } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { lineNumbers, numberPages, paginate, viewSections, type Lines } from '../src/react/docx/paginate'
import { bareDocx, para, table } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const sect = (extra = '', before = '') => `${before}<w:pgSz w:w="6000" w:h="4320"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${extra}`
const NUM = (pr: string) => sect(`<w:lnNumType ${pr}/>`)
const brk = (s: string) => `<w:p><w:pPr><w:sectPr>${s}</w:sectPr></w:pPr></w:p>`

const read = async (body: string, sectPr: string) => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, sectPr }))))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}
/** the numbers each page of the PDF has in its left margin, with the text of the line they stand at */
async function numbers(body: string, sectPr: string): Promise<string[][]> {
  const pages = await docxPages(await read(body, sectPr), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  return pages.map((p) => {
    const all: { s: string; x: number; y: number }[] = []
    const walk = (items: DrawItem[]) => items.forEach((i) => (i.t === 'group' ? walk(i.items) : i.t === 'text' && all.push({ s: i.text, x: i.x, y: Math.round(i.y) })))
    walk(p.items)
    return all.filter((t) => t.x < 96).map((t) => `${t.s}:${all.filter((o) => o.x >= 96 && o.y === t.y).map((o) => o.s).join('')}`)
  })
}
const ps = (...t: string[]) => t.map((x) => para(x)).join('')

describe('line numbers (#329)', () => {
  test('what the section says is read; damaged values count as not said', async () => {
    const of = async (pr: string) => (await read(para('a'), NUM(pr))).meta.sx?.lineNumbers
    expect(await of('w:countBy="1"')).toEqual({ by: 1, first: 1, restart: 'newPage' })
    expect(await of('w:countBy="5" w:start="9" w:distance="360" w:restart="continuous"')).toEqual({ by: 5, first: 10, restart: 'continuous', distance: 18 })
    expect(await of('w:countBy="1" w:start="-4" w:distance="-1" w:restart="odd"')).toEqual({ by: 1, first: 1, restart: 'newPage' })
    for (const none of ['', 'w:start="3"', 'w:countBy="0"', 'w:countBy="-1"', 'w:countBy="x"', 'w:countBy="99999999999"']) expect(await of(none)).toBeUndefined()
  })

  test('counting: again on each page, in each section, or on and on', () => {
    const run = (ln: Partial<LineNumbers>, at: [number, number][]) => {
      const c: LineCount = { n: 0 }
      return at.map(([page, sec]) => countLine(c, { by: 1, first: 1, restart: 'newPage', ...ln }, page, sec))
    }
    const at: [number, number][] = [[0, 0], [0, 0], [1, 0], [1, 1], [2, 1]]
    expect(run({}, at)).toEqual([1, 2, 1, 2, 1])
    expect(run({ restart: 'newSection' }, at)).toEqual([1, 2, 3, 1, 2])
    expect(run({ restart: 'continuous', first: 7 }, at)).toEqual([7, 8, 9, 10, 11])
    expect(run({ by: 2 }, at)).toEqual([undefined, 2, undefined, 2, undefined])
  })

  // (a page has room for six lines)
  test('in the PDF they stand beside their lines, on each page from the first', async () => {
    expect(await numbers(ps('a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'), NUM('w:countBy="1"'))).toEqual([['1:a', '2:b', '3:c', '4:d', '5:e', '6:f'], ['1:g', '2:h']])
    expect(await numbers(ps('a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'), NUM('w:countBy="2" w:restart="continuous"'))).toEqual([['2:b', '4:d', '6:f'], ['8:h']])
  })

  test('tables and paragraphs that are said to have none are not counted, empty ones are', async () => {
    expect(await numbers(para('a') + table([['t']]) + para('b', '<w:suppressLineNumbers/>') + para('') + para('c'), NUM('w:countBy="1"'))).toEqual([['1:a', '2:', '3:c']])
    expect(await numbers(ps('a', 'b'), sect())).toEqual([[]])
  })

  test('the view numbers the same lines at their places', async () => {
    const body = para('a') + table([['t']]) + para('b', '<w:suppressLineNumbers/>') + para('') + para('c')
    const { blocks, meta } = await read(body, NUM('w:countBy="1"'))
    const secs = viewSections(blocks, { ...meta, final: true } as never)
    const heights = new WeakMap<Block, number>(blocks.map((b) => [b, b.t === 'tbl' ? 30 : 20]))
    const lines = new WeakMap<Block, Lines>()
    lines.set(blocks[4], { ys: [4, 20, 36] })
    heights.set(blocks[4], 40)
    const pages = paginate(blocks, heights, blocks.length, 0, 1, 'nextPage', lines, secs)
    expect(pages.length).toBe(2)
    expect(lineNumbers(pages, blocks, heights, lines, secs)).toEqual([
      [{ col: 0, y: 0, h: 20, n: 1, size: 16 }, { col: 0, y: 70, h: 20, n: 2, size: 16 }],
      [{ col: 0, y: 4, h: 16, n: 1, size: 16 }, { col: 0, y: 20, h: 16, n: 2, size: 16 }],
    ])
    const plain = await read(body, sect())
    expect(lineNumbers(pages, plain.blocks, heights, lines, viewSections(plain.blocks, plain.meta as never))).toBeUndefined()
  })

  test('the view counts the lines no page can begin with too: those of a text kept whole over several', async () => {
    const { blocks, meta } = await read(para('a') + para('b'), NUM('w:countBy="1" w:restart="continuous"'))
    const secs = viewSections(blocks, { ...meta, final: true } as never)
    const heights = new WeakMap<Block, number>([[blocks[0], 140], [blocks[1], 20]])
    const lines = new WeakMap<Block, Lines>([[blocks[0], { ys: [0, 20, 80, 100, 140], at: [0, 2, 3, 5], inside: [40, 60, 120] }]])
    const pages = paginate(blocks, heights, blocks.length, 0, 1, 'nextPage', lines, secs)
    expect(lineNumbers(pages, blocks, heights, lines, secs)!.map((p) => p.map((l) => [l.n, l.y, l.h]))).toEqual([
      [[1, 0, 20], [2, 20, 20], [3, 40, 20], [4, 60, 20]],
      [[5, 0, 20], [6, 20, 20], [7, 40, 20], [8, 60, 20]],
    ])
  })

  test('so it does where the paragraph goes on in a column of another width, in other lines', async () => {
    const cols = '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="1000" w:space="500"/><w:col w:w="1500"/></w:cols>'
    const { blocks, meta } = await read(para('a'), sect(`<w:lnNumType w:countBy="1"/>${cols}`))
    const secs = viewSections(blocks, { ...meta, final: true } as never)
    const heights = new WeakMap<Block, number>([[blocks[0], 180]])
    const lines = new WeakMap<Block, Lines>([[blocks[0], { ys: [0, 20, 80, 100, 160, 180], at: [0, 2, 3, 5, 8], inside: [40, 60, 120, 140] }]])
    // (what follows line four, in the width of the second column: a text kept whole over three lines, and one line more)
    const rest = { h: 80, l: { ys: [0, 60, 80], at: [3, 8], inside: [20, 40] } }
    const pages = paginate(blocks, heights, 1, 0, 2, 'nextPage', lines, secs, undefined, { whole: () => undefined, rest: () => rest, want: () => {} })
    expect(lineNumbers(pages, blocks, heights, lines, secs)!.map((p) => p.map((l) => [l.col, l.n, l.y, l.h]))).toEqual([
      [[0, 1, 0, 20], [0, 2, 20, 20], [0, 3, 40, 20], [0, 4, 60, 20], [1, 5, 0, 20], [1, 6, 20, 20], [1, 7, 40, 20], [1, 8, 60, 20]],
    ])
  })
})

describe('the page (#329)', () => {
  const page = { w: 300, h: 400, ml: 50, mr: 40, mt: 30, mb: 20 }
  const b = (more: Partial<NonNullable<SectExtra['borders']>>): Pick<SectExtra, 'borders'> => ({ borders: { space: [1, 2, 3, 4], from: 'text', ...more } })

  test('where its lines are: from the text or the edge, on the pages they are for', () => {
    expect(borderBox(b({}), { inSection: 0 }, page)).toEqual([46, 29, 262, 383])
    expect(borderBox(b({ from: 'page' }), { inSection: 0 }, page)).toEqual([4, 1, 298, 397])
    expect([0, 1].map((inSection) => !!borderBox(b({ display: 'firstPage' }), { inSection }, page))).toEqual([true, false])
    expect([0, 1].map((inSection) => !!borderBox(b({ display: 'notFirstPage' }), { inSection }, page))).toEqual([false, true])
    expect(borderBox(b({}), { inSection: 0, blank: true }, page)).toBeUndefined()
    expect(borderBox({}, { inSection: 0 }, page)).toBeUndefined()
  })

  test('where its text begins', () => {
    expect([dropOf({ vAlign: 'center' }, 100), dropOf({ vAlign: 'bottom' }, 100), dropOf({ vAlign: 'both' }, 100), dropOf({}, 100), dropOf(undefined, 100), dropOf({ vAlign: 'center' }, -5)]).toEqual([50, 100, 0, 0, 0, 0])
  })

  test('the empty page before a section on an odd page is known, and counted', async () => {
    const { blocks, meta } = await read(para('a') + brk(sect()) + para('b') + brk(sect('', '<w:type w:val="oddPage"/>')) + para('c'), sect('', '<w:type w:val="evenPage"/>'))
    const secs = viewSections(blocks, { ...meta, final: true } as never)
    const heights = new WeakMap<Block, number>(blocks.map((x) => [x, 20]))
    const pages = paginate(blocks, heights, blocks.length, 0, 1, 'nextPage', undefined, secs)
    expect(numberPages(pages, secs, { ...meta, final: true } as never).map((p) => [p.number, !!p.afterBlank, p.docPages])).toEqual([[1, false, 4], [3, true, 4], [4, false, 4]])
    expect(pages.map((p) => (blocks[p.start] as Paragraph).t)).toEqual(['p', 'p', 'p'])
  })
})
