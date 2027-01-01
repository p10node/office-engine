/**
 * The empty page between two odd or two even pages (#1629), where these are the two sides of a sheet: by one rule in the
 * pages of the view and in the PDF.
 */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block } from '../src/core/docx/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { numberPages, paginate, viewSections } from '../src/react/docx/paginate'
import { bareDocx, para, wordPart } from './docx-builder'
import { testFont } from './font-builder'

interface Sect {
  /** how many pages of text it has */
  n: number
  start?: number
  kind?: string
  /** its first page has a header of its own */
  title?: boolean
  wide?: number
}
const EVEN_ODD = '<w:evenAndOddHeaders/>'
const MIRROR = '<w:mirrorMargins/>'
const FONT = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** the pages in the view (empty ones as they count) and in the PDF: "header|text", a header says "kind number/pages" */
async function pages(sects: Sect[], settings?: string) {
  const head = (kind: string) => wordPart('hdr', `<w:p><w:r><w:t xml:space="preserve">${kind} </w:t></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>?</w:t></w:r></w:fldSimple><w:r><w:t>/</w:t></w:r><w:fldSimple w:instr="NUMPAGES"><w:r><w:t>?</w:t></w:r></w:fldSimple></w:p>`)
  const sectPr = (s: Sect, i: number) =>
    `${i ? '' : '<w:headerReference w:type="default" r:id="rH1"/><w:headerReference w:type="even" r:id="rH2"/><w:headerReference w:type="first" r:id="rH3"/>'}<w:type w:val="${s.kind ?? 'nextPage'}"/><w:pgSz w:w="${s.wide ?? 8000}" w:h="6000"/><w:pgMar w:top="1400" w:right="700" w:bottom="700" w:left="2000" w:header="300" w:footer="300" w:gutter="0"/><w:pgNumType${s.start === undefined ? '' : ` w:start="${s.start}"`}/>${s.title ? '<w:titlePg/>' : ''}`
  const body = sects
    .map((s, i) => Array.from({ length: s.n }, (_, k) => {
      const end = k === s.n - 1 && i < sects.length - 1 ? `<w:sectPr>${sectPr(s, i)}</w:sectPr>` : ''
      return para(`${i}${'abc'[k]}`, `${k ? '<w:pageBreakBefore/>' : ''}${end}`)
    }).join(''))
    .join('')
  const blob = await bareDocx(body, {
    rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="16"/>',
    sectPr: sectPr(sects.at(-1)!, sects.length - 1),
    settings,
    files: { 'word/header1.xml': head('odd'), 'word/header2.xml': head('even'), 'word/header3.xml': head('first') },
    rels: [1, 2, 3].map((n) => `<Relationship Id="rH${n}" Type="${R}/header" Target="header${n}.xml"/>`).join(''),
    types: [1, 2, 3].map((n) => `<Override PartName="/word/header${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join(''),
  })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const drawn = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: FONT }]), part: async () => null })
  const pdf = drawn.map((p) => {
    const texts = p.items.flatMap((x) => (x.t === 'text' ? [x] : []))
    const top = Math.min(...texts.map((x) => x.y))
    const of = (is: (y: number) => boolean) => texts.filter((x) => is(x.y)).map((x) => x.text).join('')
    return texts.length ? `${of((y) => y < top + 5).replace(/\s+/g, ' ')}|${of((y) => y >= top + 5)}` : ''
  })
  /** the left margin of the text on each page that has some (px) */
  const left = drawn.flatMap((p) => p.items.flatMap((x) => (x.t === 'text' && /^\d[abc]$/.test(x.text) ? [Math.round(x.x)] : [])))

  const { blocks, meta } = input
  const secs = viewSections(blocks, meta ?? null)
  const heights = new WeakMap<Block, number>(blocks.map((b) => [b, b.t === 'sect' ? 0 : 20]))
  const cut = paginate(blocks, heights, blocks.length, secs[0].avail, secs[0].cols, meta?.sectKind, undefined, secs)
  const text = (b: Block) => (b.t === 'p' ? b.runs.map((x) => (x.t === 'text' ? x.text : '')).join('') : '')
  const view = numberPages(cut, secs, meta ?? null).flatMap((p, i) => [
    ...(p.afterBlank ? [''] : []),
    `${{ default: 'odd', even: 'even', first: 'first' }[p.hfKind]} ${p.number}/${p.docPages}|${blocks.slice(cut[i].start, cut[i].end).map(text).join('')}`,
  ])
  return { pdf, view, left }
}

const CASES: [string, Sect[], string | undefined, string[]][] = [
  ['the preface of one page, then page 1 again', [{ n: 1 }, { n: 1, start: 1 }], EVEN_ODD, ['odd 1/3|0a', '', 'odd 1/3|1a']],
  ['with mirror margins', [{ n: 1 }, { n: 2, start: 1 }], MIRROR, ['odd 1/4|0a', '', 'odd 1/4|1a', 'odd 2/4|1b']],
  ['neither: no sides, no empty page', [{ n: 1 }, { n: 1, start: 1 }], undefined, ['odd 1/2|0a', 'odd 1/2|1a']],
  ['after an even page none is needed', [{ n: 2 }, { n: 1, start: 1 }], EVEN_ODD, ['odd 1/3|0a', 'even 2/3|0b', 'odd 1/3|1a']],
  ['two even pages', [{ n: 2 }, { n: 2, start: 4 }], EVEN_ODD, ['odd 1/5|0a', 'even 2/5|0b', '', 'even 4/5|1a', 'odd 5/5|1b']],
  ['a section that goes on with the numbers', [{ n: 1 }, { n: 2 }], EVEN_ODD, ['odd 1/3|0a', 'even 2/3|1a', 'odd 3/3|1b']],
  ['again and again', [{ n: 1 }, { n: 1, start: 1 }, { n: 1, start: 1 }], EVEN_ODD, ['odd 1/5|0a', '', 'odd 1/5|1a', '', 'odd 1/5|2a']],
  ['from page 0', [{ n: 2 }, { n: 2, start: 0 }], EVEN_ODD, ['odd 1/5|0a', 'even 2/5|0b', '', 'even 0/5|1a', 'odd 1/5|1b']],
  ['the first page of the section has its own header', [{ n: 1 }, { n: 2, start: 1, title: true }], EVEN_ODD, ['odd 1/4|0a', '', 'first 1/4|1a', 'even 2/4|1b']],
  ['on an odd page that starts at 1', [{ n: 1 }, { n: 1, start: 1, kind: 'oddPage' }], EVEN_ODD, ['odd 1/3|0a', '', 'odd 1/3|1a']],
  ['on an odd page, as the numbers go on: one empty page, not two', [{ n: 1 }, { n: 1, kind: 'oddPage' }], EVEN_ODD, ['odd 1/3|0a', '', 'odd 3/3|1a']],
  ['on other paper', [{ n: 1 }, { n: 1, start: 1, kind: 'continuous', wide: 9000 }], EVEN_ODD, ['odd 1/3|0a', '', 'odd 1/3|1a']],
  ['on the same page: no page begins', [{ n: 1 }, { n: 1, start: 1, kind: 'continuous' }], EVEN_ODD, ['odd 1/1|0a1a']],
  ['the document starts at an even number', [{ n: 1, start: 2 }, { n: 1 }], EVEN_ODD, ['even 2/2|0a', 'odd 3/2|1a']],
]
for (const [name, sects, settings, want] of CASES)
  test(name, async () => {
    const { pdf, view } = await pages(sects, settings)
    expect({ pdf, view }).toEqual({ pdf: want, view: want })
  })

test('facing pages: the margins are those of the number shown, after an empty page too', async () => {
  const { left } = await pages([{ n: 1 }, { n: 2, start: 1 }], MIRROR)
  expect(left).toEqual([133, 133, 47])
})
