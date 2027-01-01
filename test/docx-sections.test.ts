import { describe, expect, test } from 'bun:test'
import type { Block, DocxMeta, PageSetup, Paragraph, SectExtra } from '../src/core/docx/types'
import { DEFAULT_PAGE } from '../src/core/docx/types'
import { numberPage, numFormat, pageNumber, sectionsOf, type PageNumbering } from '../src/core/docx/sections'
import { numberPages, pageHF, paginate, sectionOf, viewSections, type ViewSection } from '../src/react/docx/paginate'
import { Engine } from '../src/core/worker/engine'
import { bareDocx, para as xml, wordPart } from './docx-builder'

const page: PageSetup = { ...DEFAULT_PAGE }
const para = (): Block => ({ t: 'p', ps: {}, runs: [] }) as unknown as Block
const sect = (kind: string): Block => ({ t: 'sect', page, kind })

/** page starts of a list of blocks, each paragraph 10 high, pages 100 high */
function starts(blocks: Block[], lastKind?: string): number[] {
  const heights = new WeakMap<Block, number>()
  for (const b of blocks) heights.set(b, b.t === 'sect' ? 0 : 10)
  return paginate(blocks, heights, blocks.length, 100, 1, lastKind).map((p) => p.start)
}

describe('section breaks', () => {
  test("the break after a section is the next section's type", () => {
    // section 1 (nextPage) ends at 1, section 2 is continuous: no new page before it
    expect(starts([para(), sect('nextPage'), para(), sect('continuous'), para()], 'nextPage')).toEqual([0, 4])
    // section 1 is continuous (its own type says how it starts), section 2 starts on a new page
    expect(starts([para(), sect('continuous'), para(), sect('nextPage'), para()], 'nextPage')).toEqual([0, 2, 4])
  })

  test("the last section's type comes from the body", () => {
    expect(starts([para(), sect('nextPage'), para()], 'continuous')).toEqual([0])
    expect(starts([para(), sect('continuous'), para()])).toEqual([0, 2])
  })
})

const paper = (w: number, h: number, more: Partial<PageSetup> = {}): PageSetup => ({ ...DEFAULT_PAGE, w, h, ...more })
const end = (p: PageSetup, kind: string, sx?: SectExtra): Block => ({ t: 'sect', page: p, kind, ...(sx ? { sx } : {}) })

describe('the sections of a document', () => {
  test('headers and footers a section does not set are those of the section before; added parts fill the gaps', () => {
    const blocks = [para(), end(page, 'nextPage', { hf: { header: 'h1', firstFooter: 'f9' } }), para(), end(page, 'nextPage', { hf: { footer: 'f2' } }), para()]
    const secs = sectionsOf(blocks, { page, sx: { hf: { header: 'h3' } } })
    expect(secs.map((s) => [s.end, s.hf.header, s.hf.footer, s.hf.firstFooter])).toEqual([
      [1, 'h1', undefined, 'f9'],
      [3, 'h1', 'f2', 'f9'],
      [5, 'h3', 'f2', 'f9'],
    ])
    // a change made here has a break otherwise than its block says, by the paragraph the break is from
    const from = [para(), { ...end(page, 'nextPage'), from: 7 } as Block, para()]
    expect(sectionsOf(from, { page, sects: new Map([[7, { page: { ...page, mt: 1 }, sx: { hf: { footer: 'new' } } }]]) }).map((s) => [s.page.mt, s.hf.footer])).toEqual([[1, 'new'], [page.mt, 'new']])
    // the body's own section has no blocks when the document ends with a break
    expect(sectionsOf([para(), end(page, 'nextPage')], { page }).map((s) => s.end)).toEqual([1])
    expect(sectionsOf([], { page }).map((s) => s.end)).toEqual([0])
  })

  test('page numbers: start, going on, first and even pages', () => {
    const at = (secs: number[], sx: SectExtra[], evenOdd = false) => {
      let prev: PageNumbering | undefined
      return secs.map((s) => (prev = numberPage(prev, s, sx[s], evenOdd))).map((p) => `${p.number} ${p.hfKind}`)
    }
    const sx: SectExtra[] = [{ hf: {}, pgStart: 5, titlePg: true }, { hf: {} }, { hf: {}, pgStart: 0, titlePg: true }]
    expect(at([0, 0, 1, 2, 2], sx)).toEqual(['5 first', '6 default', '7 default', '0 first', '1 default'])
    // odd and even by the number shown, not by the place in the document
    expect(at([0, 0, 1, 2, 2], sx, true)).toEqual(['5 first', '6 even', '7 default', '0 first', '1 default'])
  })

  test("formats: the field's switch, else the section's", () => {
    const show = (n: number, instr?: string, fmt?: string) => pageNumber(n, numFormat(instr, fmt))
    expect(show(5, 'PAGE \\* ROMAN', 'lowerRoman')).toBe('V')
    expect(show(5, undefined, 'lowerRoman')).toBe('v')
    expect(show(5, 'PAGE \\* MERGEFORMAT', 'upperLetter')).toBe('E')
    expect(show(5, 'PAGE \\* ArabicDash')).toBe('- 5 -')
    expect(show(0, undefined, 'upperRoman')).toBe('0')
  })
})

describe('pages of sections of different sizes', () => {
  /** page ranges of paragraphs 100 px high: a page takes as many as its section's paper holds */
  const cut = (blocks: Block[], meta: DocxMeta) => {
    const heights = new WeakMap<Block, number>()
    for (const b of blocks) heights.set(b, b.t === 'sect' ? 0 : 100)
    const secs = viewSections(blocks, meta)
    const pages = paginate(blocks, heights, blocks.length, secs[0].avail, secs[0].cols, undefined, undefined, secs)
    return { secs, pages, at: pages.map((p) => [p.start, p.end, p.sec]) }
  }
  // text heights 300, 150 and 600 px at 96 dpi
  const tall = paper(400, 225, { mt: 0, mb: 0 })
  const wide = paper(600, 112.5, { mt: 0, mb: 0 })
  const big = paper(400, 450, { mt: 0, mb: 0 })

  test('each page is filled to the height of its section', () => {
    const para = (): Block => ({ t: 'p', ps: {}, runs: [{ t: 'text', text: 'x', s: {} }] })
    const blocks = [...Array.from({ length: 4 }, para), end(tall, 'nextPage'), ...Array.from({ length: 2 }, para), end(wide, 'nextPage'), ...Array.from({ length: 7 }, para)]
    const { secs, pages, at } = cut(blocks, { page: big, sectKind: 'nextPage', final: true })
    expect(secs.map((s) => [s.box.w, s.avail])).toEqual([[400, 300], [600, 150], [400, 600]])
    expect(at).toEqual([[0, 3, 0], [3, 5, 0], [5, 6, 1], [6, 8, 1], [8, 14, 2], [14, 15, 2]])
    expect(numberPages(pages, secs, null).map((p) => [p.number, p.sectionPages])).toEqual([[1, 2], [2, 2], [3, 2], [4, 2], [5, 2], [6, 2]])
    expect([0, 4, 5, 7, 8, 14].map((i) => sectionOf(secs, i))).toEqual([0, 0, 1, 1, 2, 2])
  })

  test('a continuous section stays on the page on the same paper only, with the side margins of the last', () => {
    const narrow = { ...tall, ml: 100 }
    const blocks = [para(), end(tall, 'nextPage'), para(), end(narrow, 'continuous'), para()]
    const same = cut(blocks, { page: tall, sectKind: 'continuous', final: true })
    expect(same.secs.map((s) => [s.breaks, s.box.ml, s.width])).toEqual([[true, 72, 256], [false, 72, 256], [false, 72, 256]])
    expect(same.at).toEqual([[0, 5, 0]])
    expect(cut(blocks, { page: wide, sectKind: 'continuous', final: true }).at).toEqual([[0, 4, 0], [4, 5, 2]])
    // how the last section starts is not known while the file is read: on a new page
    expect(cut(blocks, { page: tall, sectKind: 'continuous' }).at).toEqual([[0, 4, 0], [4, 5, 2]])
  })

  test('a header is offered for editing only where the part shown is the one the editor changes', () => {
    const block = (text: string): Block[] => [{ t: 'p', ps: {}, runs: [{ t: 'text', text, s: {} }] } as unknown as Block]
    const meta: DocxMeta = { page, titlePg: true, parts: new Map([['h1', block('one')], ['h2', block('two')], ['e', block('even')]]), refs: { header: 'h2' } }
    const at = (hfKind: 'default' | 'even' | 'first', refs: SectExtra['hf']) => pageHF(meta, { hfKind, refs })
    expect(at('default', { header: 'h1' })).toMatchObject({ editHeader: false, editFooter: true, hk: 'header' })
    expect(at('default', { header: 'h2' })).toMatchObject({ editHeader: true })
    expect(at('default', {}).editHeader).toBe(false)
    expect(at('even', { header: 'h2', evenHeader: 'e' }).header).toBe(meta.parts!.get('e')!)
    expect(at('first', { header: 'h1' })).toMatchObject({ editHeader: true, hk: 'firstHeader', header: undefined })
    // the dialog has no first page tab without "different first page": it would change the default header
    meta.titlePg = false
    expect(at('first', {}).editHeader).toBe(false)
  })
})

describe('a change made here, before and after saving', () => {
  const brk = (s: string) => `<w:p><w:pPr><w:sectPr>${s}</w:sectPr></w:pPr></w:p>`
  const ref = (tag: string, id: string) => `<w:${tag}Reference w:type="default" r:id="${id}"/>`
  const parts = (ids: string[]) => ({
    files: Object.fromEntries(ids.map((id) => [`word/${id}.xml`, wordPart('hdr', xml(id))])),
    rels: ids.map((id) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${id}.xml"/>`).join(''),
  })
  const load = async (file: Blob) => {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(file, {})
    await engine.call('docx.start', [])
    const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
    const meta: DocxMeta = events.filter((e) => e.event === 'docx:meta').at(-1)!.data
    return { engine, blocks, meta }
  }
  const shown = (blocks: Block[], meta: DocxMeta) =>
    viewSections(blocks, meta).map((s) => [s.box, s.width, ((meta.parts?.get(s.hf.header ?? '') ?? [])[0] as Paragraph | undefined)?.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') ?? ''])

  // sections with no margins of their own get all of the body's when margins are changed
  for (const [name, mar] of [['with no margins of their own', ''], ['with margins', '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/>']]) {
    test(`sections ${name} are laid out as the saved file is read`, async () => {
      const file = await bareDocx(`${xml('a')}${brk(`<w:pgSz w:w="16838" w:h="11906"/>${mar}`)}${xml('b')}`, {
        sectPr: '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2000" w:right="1000" w:bottom="1000" w:left="1000" w:header="200" w:footer="200" w:gutter="0"/>',
      })
      const { engine, blocks, meta } = await load(file)
      const paged: any = await engine.call('docx.page', [{ mt: 50, cols: 2 }])
      const hfed: any = await engine.call('docx.hf', [{ parts: { header: [{ text: 'new' }] } }])
      const now: DocxMeta = { ...meta, page: paged.page, ...hfed.headers, sects: hfed.sects }
      const again = await load((await engine.call('save', [])) as Blob)
      expect(shown(blocks, now)).toEqual(shown(again.blocks, again.meta))
    })
  }

  test('a document that ends with a section break: the header edited is that of the last section with a page', async () => {
    const file = await bareDocx(`${xml('a')}${brk(ref('header', 'one'))}`, { sectPr: ref('header', 'body'), ...parts(['one', 'body']) })
    const { engine, blocks, meta } = await load(file)
    expect(meta.refs?.header).toBe('one')
    const res: any = await engine.call('docx.hf', [{ parts: { header: [{ text: 'edited' }] } }])
    expect(shown(blocks, { ...meta, ...res.headers, sects: res.sects }).map((s) => s[2])).toEqual(['edited'])
    const again = await load((await engine.call('save', [])) as Blob)
    expect(shown(again.blocks, again.meta).map((s) => s[2])).toEqual(['edited'])
  })
})

describe('numbers and pages the view does not draw or has not measured', () => {
  const block = () => ({ t: 'p', ps: {}, runs: [] }) as unknown as Block
  const paged = (blocks: Block[], meta: DocxMeta, measuredIn?: WeakMap<Block, ViewSection>) => {
    const heights = new WeakMap<Block, number>(blocks.map((b) => [b, b.t === 'sect' ? 0 : 100]))
    const secs = viewSections(blocks, meta)
    return { secs, pages: paginate(blocks, heights, blocks.length, secs[0].avail, secs[0].cols, undefined, undefined, secs, measuredIn) }
  }

  test('the page left out before an odd section has its number, as in the PDF', () => {
    const meta: DocxMeta = { page, sectKind: 'oddPage', final: true }
    const { secs, pages } = paged([block(), { t: 'sect', page, kind: 'nextPage' } as Block, block()], meta)
    expect(numberPages(pages, secs, meta).map((p) => [p.number, p.docPages, p.sectionPages])).toEqual([[1, 3, 1], [3, 3, 2]])
    // the section begins on the page drawn: that one has its first page's header
    const titled: DocxMeta = { ...meta, sx: { hf: {} }, titlePg: true }
    expect(numberPages(pages, viewSections([block(), { t: 'sect', page, kind: 'nextPage' } as Block, block()], titled), titled).map((p) => [p.inSection, p.hfKind])).toEqual([[0, 'default'], [0, 'first']])
  })

  test('pages keep their paper until their blocks are measured in the new width', () => {
    const tall = { ...page, w: 400, h: 225, mt: 0, mb: 0 }
    const blocks = Array.from({ length: 9 }, block)
    const before = paged(blocks, { page: tall })
    const measuredIn = new WeakMap(blocks.map((b) => [b, before.secs[0]]))
    const wide = { page: { ...tall, w: 600, h: 112.5 } }
    expect(paged(blocks, wide, measuredIn).pages.map((p) => [p.start, p.end])).toEqual(before.pages.map((p) => [p.start, p.end]))
    for (const b of blocks.slice(0, 3)) measuredIn.delete(b)
    expect(paged(blocks, wide, measuredIn).pages.map((p) => p.setup!.box.w)).toEqual([600, 600, 600, 400, 400])
  })
})
