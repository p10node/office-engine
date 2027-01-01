/**
 * "Keep lines together" on a paragraph longer than a page (#1732): it begins at the top of a page and is cut there, by
 * one rule in the view (`paginate`) and in the PDF (`docxPages`).
 */
import { describe, expect, test } from 'bun:test'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { Block, Paragraph, ParaStyle, Table } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { columnsOf, paginate, pieceOf, type Lines } from '../src/react/docx/paginate'
import { bareDocx } from './docx-builder'
import { floatParts, floatPicture } from './floats-fixtures'
import { testFont } from './font-builder'

/** a paragraph `n` lines long, a line 20 px high; `cut`: a table with `n` rows instead */
interface Spec {
  n: number
  ps?: ParaStyle
  rows?: boolean
  /** a continuous section break in it */
  sect?: boolean
  /** cm of a picture at its first line, text above and below it (the PDF only: the view measures it) */
  pic?: number
}
const plain = (n: number): Spec => ({ n })
const head = (n = 1): Spec => ({ n, ps: { keepNext: true } })
const kept = (n: number): Spec => ({ n, ps: { keepLines: true } })
const both = (n: number): Spec => ({ n, ps: { keepLines: true, keepNext: true } })
const table = (n: number, keepNext = false): Spec => ({ n, rows: true, ps: { keepNext } })

/** pages of ten lines, as the view cuts them: "0" is block 0 whole, "1:0-10" its lines 0 to 10 */
function view(specs: Spec[], cols = 1): string[] {
  const heights = new WeakMap<Block, number>()
  const lines = new WeakMap<Block, Lines>()
  /** which of `specs` each block is (-1: a section break) */
  const of: number[] = []
  const blocks = specs.flatMap((s, i): Block[] => {
    const para: Paragraph = { t: 'p', ps: s.ps ?? {}, runs: [] }
    const b = s.rows ? ({ t: 'tbl', cols: [100], rows: Array.from({ length: s.n }, () => ({ cells: [{ blocks: [para] }] })) } as unknown as Table) : para
    heights.set(b, s.n * 20)
    lines.set(b, { ys: Array.from({ length: s.n + 1 }, (_, i) => i * 20) })
    of.push(i, ...(s.sect ? [-1] : []))
    return s.sect ? [b, { t: 'sect', kind: 'continuous' } as unknown as Block] : [b]
  })
  return paginate(blocks, heights, blocks.length, 200, cols, 'continuous', lines).flatMap((p) =>
    columnsOf(p).map((c) => {
      const out: string[] = []
      for (let i = c.start; i < c.end; i++) {
        const { from, to } = pieceOf(c, i)
        if (of[i] >= 0) out.push(from === 0 && to === undefined ? `${of[i]}` : `${of[i]}:${from}-${to ?? specs[of[i]].n}`)
      }
      return out.join(' ')
    }),
  )
}

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
/** the same pages in the PDF: a page is 200 px high, a line 20 px */
async function pdf(specs: Spec[], cols = 1): Promise<string[]> {
  const spacing = '<w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/>'
  const sect = '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12000" w:h="5000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>'
  const body = specs
    .map((s, i) => {
      const pPr = `<w:pPr>${s.ps?.keepNext ? '<w:keepNext/>' : ''}${s.ps?.keepLines ? '<w:keepLines/>' : ''}${spacing}${s.sect ? sect : ''}</w:pPr>`
      const line = (l: number) => `<w:t>${i}:${l}</w:t>`
      if (s.rows) return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${Array.from({ length: s.n }, (_, l) => `<w:tr><w:tc><w:p>${pPr}<w:r>${line(l)}</w:r></w:p></w:tc></w:tr>`).join('')}</w:tbl>`
      return `<w:p>${pPr}${s.pic ? floatPicture({ w: 5, h: s.pic, x: 0, y: 0, wrap: '<wp:wrapTopAndBottom/>' }) : ''}<w:r>${Array.from({ length: s.n }, (_, l) => line(l)).join('<w:br/>')}</w:r></w:p>`
    })
    .join('')
  const sectPr = `<w:type w:val="continuous"/><w:pgSz w:w="12000" w:h="5000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="${cols}" w:space="0"/>`
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="16"/>', sectPr, ...(await floatParts()) }))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
  const texts = (items: DrawItem[]): { text: string; x: number }[] => items.flatMap((it) => (it.t === 'text' ? [{ text: it.text, x: it.x }] : it.t === 'group' ? texts(it.items) : []))
  const width = 10000 / 15 / cols
  return pages.flatMap((p) => {
    const all = texts(p.items)
    return Array.from({ length: cols }, (_, c) => {
      const of = new Map<number, number[]>()
      for (const t of all) {
        if (Math.floor((t.x + 1 - 1000 / 15) / width) !== c) continue
        const [i, l] = t.text.split(':').map(Number)
        of.set(i, [...(of.get(i) ?? []), l])
      }
      return [...of].map(([i, l]) => (l.length === specs[i].n ? `${i}` : `${i}:${l[0]}-${l[l.length - 1] + 1}`)).join(' ')
    }).filter((c, k) => c || !k)
  })
}

const CASES: [string, Spec[], string[], number?][] = [
  ['it begins on the next page, and is cut where that one ends', [plain(4), kept(24)], ['0', '1:0-10', '1:10-20', '1:20-24']],
  ['one that fits a page to the line moves whole', [plain(4), kept(10)], ['0', '1']],
  ['one line more than a page', [plain(4), kept(11)], ['0', '1:0-9', '1:9-11']],
  ['at the top of the first page it stays', [kept(24), plain(2)], ['0:0-10', '0:10-20', '0:20-24 1']],
  ['two of them, one after the other', [kept(12), kept(12)], ['0:0-10', '0:10-12', '1:0-10', '1:10-12']],
  ['without the setting it goes on below the text', [plain(4), plain(24)], ['0 1:0-6', '1:6-16', '1:16-24']],
  ['a heading that keeps with it goes along, and stands above it', [plain(4), head(), kept(24)], ['0', '1 2:0-9', '2:9-19', '2:19-24']],
  ['two headings', [plain(4), head(), head(2), kept(24)], ['0', '1 2 3:0-7', '3:7-17', '3:17-24']],
  ['a heading at the top of a page: both stay', [head(), kept(24)], ['0 1:0-9', '1:9-19', '1:19-24']],
  ['a heading that does not keep with it stays behind', [plain(4), plain(1), kept(24)], ['0 1', '2:0-10', '2:10-20', '2:20-24']],
  ['it keeps with the next one too', [plain(4), both(24), plain(2)], ['0', '1:0-10', '1:10-20', '1:20-24 2']],
  ['a heading before one that keeps with the next too', [plain(4), head(), both(24), plain(2)], ['0', '1 2:0-9', '2:9-19', '2:19-24 3']],
  ['headings that take the page: the chain is let go', [plain(4), head(9), kept(24)], ['0 1:0-6', '1:6-9 2:0-7', '2:7-17', '2:17-24']],
  ['paragraphs that keep with the next, longer than a page with it: all of them are let go', [plain(6), head(12), head(4), kept(11)], ['0 1:0-4', '1:4-12 2:0-2', '2:2-4 3:0-8', '3:8-11']],
  ['the same before a paragraph without the setting', [plain(6), head(12), head(4), plain(4)], ['0 1:0-4', '1:4-12 2:0-2', '2:2-4 3']],
  ['the same from the top of a page on', [head(4), head(4), head(4), plain(2)], ['0 1 2:0-2', '2:2-4 3']],
  ['one that keeps with the next and is the last has nothing to keep with', [plain(3), head(9)], ['0 1:0-7', '1:7-9']],
  ['the one before it does not stay alone', [plain(9), head(), head(5)], ['0', '1 2']],
  ['after a table', [table(3), kept(24)], ['0', '1:0-10', '1:10-20', '1:20-24']],
  ['after a table that keeps with it: it stays with the table', [plain(2), table(3, true), kept(24)], ['0 1 2:0-5', '2:5-15', '2:15-24']],
  ['a heading at the top that ends a section on the page: both stay', [{ ...head(), sect: true }, kept(24)], ['0 1:0-9', '1:9-19', '1:19-24']],
  ['text, then such a heading', [plain(3), { ...head(), sect: true }, kept(24)], ['0 1', '2:0-10', '2:10-20', '2:20-24']],
  ['in two columns: the next column', [plain(4), kept(24)], ['0', '1:0-10', '1:10-20', '1:20-24'], 2],
  ['a heading in two columns', [plain(4), head(), kept(24)], ['0', '1 2:0-9', '2:9-19', '2:19-24'], 2],
]

describe('keep lines together, longer than a page (#1732)', () => {
  for (const [name, specs, pages, cols] of CASES)
    test(name, async () => {
      expect(view(specs, cols)).toEqual(pages)
      expect(await pdf(specs, cols)).toEqual(pages)
    })

  test('a heading stays where its paragraph has a picture that leaves no room below the heading', async () => {
    expect(await pdf([plain(3), head(), { ...kept(21), pic: 3 }])).toEqual(['0', '1 2:0-3', '2:3-13', '2:13-21'])
    expect(await pdf([plain(3), head(), { ...kept(21), pic: 4.5 }])).toEqual(['0 1', '2:0-1', '2:1-11', '2:11-21'])
  })

  test('the view and the PDF cut random documents alike', async () => {
    let seed = 1732
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let d = 0; d < 150; d++) {
      const cols = rnd(4) ? 1 : 2
      const specs = [...Array.from({ length: 2 + rnd(6) }, () => [plain(1 + rnd(9)), head(), kept(1 + rnd(30)), kept(11 + rnd(15))][rnd(4)]), plain(2)]
      const got = view(specs, cols)
      expect({ d, specs, pages: await pdf(specs, cols) }).toEqual({ d, specs, pages: got })
      // (nothing is lost, and no page is left empty)
      expect(got.every(Boolean)).toBe(true)
    }
  })

  test('so too with long headings, more of them than a page holds, and at the end of the document', async () => {
    let seed = 31003
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let d = 0; d < 200; d++) {
      const specs = Array.from({ length: 3 + rnd(6) }, () => [plain, head, head, both, kept][rnd(5)]([1, 1, 2, 3, 4, 5, 8, 9, 10, 11, 12, 15, 21][rnd(13)]))
      expect({ d, specs, pages: await pdf(specs) }).toEqual({ d, specs, pages: view(specs) })
    }
  })
})
