/**
 * Where the pages of a PDF file end at a table's header rows and on pages with footnotes: as in the view
 * (`react/docx/paginate.ts`), whose rules these are.
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart } from './docx-builder'
import { testFont } from './font-builder'

/** so many lines */
interface Text {
  n: number
  /** of them those that call a footnote, and how many lines that has */
  notes?: [line: number, lines: number][]
  /** it keeps with the next, or its lines together */
  keep?: 'Next' | 'Lines'
  /** the height of its lines, in lines as all others are */
  high?: number
}
interface Row extends Text {
  head?: boolean
  /** it may not be split */
  cant?: boolean
}
/** a paragraph, the rows of a table (`float`: with text around it), or the end of a section, after which the next one begins on the same page */
type Block = Text | Row[] | { float: Row[] } | 'section'

/**
 * The pages (or columns) of a PDF file of these blocks, on paper that holds 14 lines: the lines of each paragraph and
 * row there, `a` the first of the document, and in brackets those of a note, by the line that calls it
 */
async function pages(blocks: Block[], cols = 1): Promise<string[]> {
  let names = 0
  const notes: string[] = []
  const lines = (name: string, n: number, after = (_: number) => '') => Array.from({ length: n }, (_, i) => `<w:r>${i ? '<w:br/>' : ''}<w:t>${name}_${i + 1}</w:t></w:r>${after(i + 1)}`).join('')
  const para = ({ n, notes: calls = [], keep, high }: Text) => {
    const name = String.fromCharCode(97 + names++)
    const called = (line: number) => calls.filter((c) => c[0] === line).map(([, size]) => `<w:r><w:footnoteReference w:id="${notes.push(`<w:p>${lines(`[${name}${line}]`, size)}</w:p>`)}"/></w:r>`)
    return `<w:p><w:pPr>${keep ? `<w:keep${keep}/>` : ''}${high ? `<w:spacing w:line="${high * 240}" w:lineRule="exact"/>` : ''}</w:pPr>${lines(name, n, (line) => called(line).join(''))}</w:p>`
  }
  const row = (r: Row) => `<w:tr><w:trPr>${r.cant ? '<w:cantSplit/>' : ''}${r.head ? '<w:tblHeader/>' : ''}</w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(r)}</w:tc></w:tr>`
  const table = (rows: Row[], place = '') => `<w:tbl><w:tblPr>${place}<w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows.map(row).join('')}</w:tbl>`
  const sect = `<w:type w:val="continuous"/><w:pgSz w:w="6000" w:h="${14 * 240 + 1040}"/><w:pgMar w:top="500" w:right="500" w:bottom="500" w:left="500" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="${cols}" w:space="400"/>`
  const block = (b: Block) => (b === 'section' ? `<w:p><w:pPr><w:sectPr>${sect}</w:sectPr></w:pPr></w:p>` : Array.isArray(b) ? table(b) : 'float' in b ? table(b.float, '<w:tblpPr w:vertAnchor="text" w:horzAnchor="text" w:tblpY="1"/>') : para(b))
  const blob = await bareDocx(blocks.map(block).join(''), {
    pPrDefault: '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/><w:widowControl w:val="0"/>',
    rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="20"/>',
    sectPr: sect,
    files: { 'word/footnotes.xml': wordPart('footnotes', notes.map((x, i) => `<w:footnote w:id="${i + 1}">${x}</w:footnote>`).join('')) },
    rels: '<Relationship Id="rN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
  })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const found = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 300, space: 200 }) }]), part: async () => null })
  return found.flatMap((page) => {
    const at = Array.from({ length: cols }, () => new Map<string, number[]>())
    const walk = (items: DrawItem[]) =>
      items.forEach((it) => {
        if (it.t === 'group') walk(it.items)
        else if (it.t === 'text')
          for (const [, name, n] of it.text.matchAll(/([a-z]|\[[a-z]\d+\])_(\d+)/g)) {
            const of = at[it.x > 200 ? 1 : 0]
            of.set(name, [...(of.get(name) ?? []), Number(n)])
          }
      })
    walk(page.items)
    // (the lines in the order they are drawn in)
    const span = (ns: number[]) => (ns.every((n, i) => n === ns[0] + i) ? (ns.length > 1 ? `${ns[0]}-${ns.at(-1)}` : `${ns[0]}`) : ns.join())
    return at.map((of) => [...of].map(([name, ns]) => (name[0] === '[' ? `${name.slice(0, -1)}: ${span(ns)}]` : name + span(ns))).join(' '))
  })
}

const H: Row = { n: 1, head: true }

describe('header rows in a PDF file', () => {
  test('do not stand alone on a page above a row that may not be split and is too high for the page with them', async () => {
    expect(await pages([[H, { n: 14, cant: true }]])).toEqual(['a1 b1-13', 'a1 b14'])
    expect(await pages([{ n: 3 }, [{ n: 2, head: true }, H, { n: 30, cant: true }, { n: 2 }]])).toEqual(['a1-3', 'b1-2 c1 d1-11', 'b1-2 c1 d12-22', 'b1-2 c1 d23-30 e1-2'])
  })

  test('nor above a line (or picture) that is too high for the page with them', async () => {
    expect(await pages([[H, { n: 1, high: 13.5 }, { n: 2 }]])).toEqual(['a1 b1', 'a1 c1-2'])
  })

  test('are not parted where one of them keeps with the next', async () => {
    expect(await pages([[H, H, H, { ...H, keep: 'Next' }, { n: 12 }]])).toEqual(['a1 b1 c1 d1 e1-10', 'a1 b1 c1 d1 e11-12'])
  })

  test('are repeated on a page or in a column at whose foot a footnote goes on', async () => {
    const rows: Row[] = [H, { n: 20, notes: [[2, 20]] }, { n: 2 }]
    expect(await pages([rows])).toEqual(['a1 b1-11 [b2: 1]', '[b2: 2-14]', 'a1 b12-17 [b2: 15-20]', 'a1 b18-20 c1-2'])
    expect(await pages([rows], 2)).toEqual(['a1 b1-11 [b2: 1]', '[b2: 2-14]', 'a1 b12-17 [b2: 15-20]', 'a1 b18-20 c1-2'])
  })
})

describe('what keeps together in a PDF file goes to the next page where that one has room for it', () => {
  /** so many rows, all but the last kept with the next */
  const kept = (n: number): Row[] => Array.from({ length: n }, (_, i) => ({ n: 1, ...(i < n - 1 ? { keep: 'Next' as const } : {}) }))
  const noted: Text = { n: 2, notes: [[1, 5]] }

  test('from above a footnote', async () => {
    expect(await pages([noted, kept(10)])).toEqual(['a1-2 [a1: 1-5]', 'b1 c1 d1 e1 f1 g1 h1 i1 j1 k1'])
    expect(await pages([noted, { n: 8, keep: 'Next' }, { n: 2 }])).toEqual(['a1-2 [a1: 1-5]', 'b1-8 c1-2'])
    expect(await pages([noted, { n: 9, keep: 'Lines' }])).toEqual(['a1-2 [a1: 1-5]', 'b1-9'])
  })

  test('a table with text around it too, which is not cut', async () => {
    expect(await pages([noted, { float: [{ n: 9 }] }, { n: 2 }])).toEqual(['a1-2 [a1: 1-5]', 'b1-9 c1-2'])
  })

  test('but not the last of a run that is longer than a page: all of that is cut like other text', async () => {
    /** so many paragraphs of two lines, each kept with the next, and the lines of the note that the 8th calls */
    const run = (length: number, note = 0): Text[] => Array.from({ length }, (_, i) => ({ n: 2, keep: 'Next', ...(note && i === 7 ? { notes: [[1, note]] } : {}) }))
    expect(await pages([{ n: 4 }, ...run(12), { n: 1 }])).toEqual(['a1-4 b1-2 c1-2 d1-2 e1-2 f1-2', 'g1-2 h1-2 i1-2 j1-2 k1-2 l1-2 m1-2', 'n1'])
    expect(await pages([{ n: 1 }, ...run(12, 6), { n: 2 }])).toEqual(['a1 b1-2 c1-2 d1-2 e1-2 f1-2 g1-2 h1', 'h2 i1-2 j1-2 k1-2 [i1: 1-6]', 'l1-2 m1-2 n1-2'])
    // (one that begins with the page)
    expect(await pages([...run(7), { n: 2 }])).toEqual(['a1-2 b1-2 c1-2 d1-2 e1-2 f1-2 g1-2', 'h1-2'])
  })

  test('from a section that begins in the middle of a page', async () => {
    expect(await pages([{ n: 5 }, 'section', kept(10)])).toEqual(['a1-5', 'b1 c1 d1 e1 f1 g1 h1 i1 j1 k1'])
    expect(await pages([{ n: 5 }, 'section', { n: 10, keep: 'Lines' }])).toEqual(['a1-5', 'b1-10'])
  })
})

test('a row that fits is not cut for the footnotes that wait for the next pages, behind one that goes on there', async () => {
  expect(await pages([[{ n: 3, notes: [[1, 20], [2, 5], [3, 5]] }, { n: 2 }]])).toEqual(['a1-3 [a1: 1-10]', '[a1: 11-20] [a2: 1-3]', 'b1-2 [a2: 4-5] [a3: 1-5]'])
  expect(await pages([{ n: 3 }, [{ n: 4, notes: [[2, 20], [3, 8]] }, { n: 2 }]])).toEqual(['a1-3 b1-4 [b2: 1-6]', '[b2: 7-19]', 'c1-2 [b2: 20] [b3: 1-8]'])
})
