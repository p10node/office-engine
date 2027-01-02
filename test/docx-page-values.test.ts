/** Fields whose result only the pages know: formulas and IF around page numbers (#773), STYLEREF (#321) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem, Page } from '../src/core/draw/types'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { CLOSE, isPageValue, OPEN, pageObjects, pageValue, resolveStyles, type PageAt } from '../src/core/docx/page-values'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, Paragraph } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, listParts, item, para, table, wordPart, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'
import { docxToText } from '../src/react/file/text'
import { formatNumber } from '../src/core/docx/numbering'
import { noteNumbers, numbered, numberedNotes } from '../src/core/docx/note-numbers'
import { sectionsOf } from '../src/core/docx/sections'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="12"/>'

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const t = (s: string) => `<w:r><w:t xml:space="preserve">${esc(s)}</w:t></w:r>`
const instr = (s: string) => `<w:r><w:instrText xml:space="preserve">${esc(s)}</w:instrText></w:r>`
/** a complex field: `code` the pieces of its instruction (a string, or a nested field as made by this) */
const field = (code: string | string[], result: string) => `${chr('begin')}${(typeof code === 'string' ? [code] : code).map((c) => (c.startsWith('<') ? c : instr(c))).join('')}${chr('separate')}${result ? t(result) : ''}${chr('end')}`
const PAGE = field(' PAGE ', '2')
const PAGES = field(' NUMPAGES ', '2')

const heading = (text: string, more = '') => para(text, `<w:pStyle w:val="Heading1"/>${more}`)
const STYLES = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style>'
const BREAK = '<w:pageBreakBefore/>'

/** the parts of a document with a header and a footer of these paragraphs */
const edges = (header: string, footer = '', more: DocxParts = {}): DocxParts => ({
  ...more,
  styles: STYLES + (more.styles ?? ''),
  files: { ...more.files, 'word/header1.xml': wordPart('hdr', header || '<w:p/>'), 'word/footer1.xml': wordPart('ftr', footer || '<w:p/>') },
  rels: `<Relationship Id="rH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rF" Type="${R}/footer" Target="footer1.xml"/>${more.rels ?? ''}`,
  sectPr: more.sectPr ?? `<w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`,
})
const p = (...x: string[]) => `<w:p>${x.join('')}</w:p>`

async function open(body: string, parts: DocxParts) {
  const blob = await bareDocx(body, { rPrDefault: RPR, ...parts })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  return { pkg, doc: await DocxDocument.open(pkg, (await pkg.mainPart()).path) }
}

async function layout(body: string, parts: DocxParts): Promise<Page[]> {
  const { doc } = await open(body, parts)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
}

/** the lines of a page, top to bottom */
function lines(page: Page): string[] {
  const out: { x: number; y: number; text: string }[] = []
  const walk = (items: DrawItem[]) => items.forEach((i) => (i.t === 'text' ? out.push(i) : i.t === 'group' && walk(i.items)))
  walk(page.items)
  // (a note's mark is a little above the baseline of its line)
  const rows: (typeof out)[] = []
  for (const it of out.sort((a, b) => a.y - b.y)) {
    const row = rows.at(-1)
    if (row && it.y - row[row.length - 1].y < 4) row.push(it)
    else rows.push([it])
  }
  return rows.map((r) => r.sort((a, b) => a.x - b.x).map((x) => x.text).join(''))
}
const heads = (pages: Page[]) => pages.map((x) => lines(x)[0])
const feet = (pages: Page[]) => pages.map((x) => lines(x).at(-1))
const three = p(t('one')) + para('two', BREAK) + para('three', BREAK)
const MINUS = (of: string) => field([' = ', of, ' - 1 '], '1')

describe('formulas and IF around page numbers (#773)', () => {
  test('the rows of the issue: "Page { = { PAGE } - 1 } of { = { NUMPAGES } - 1 }" and IF { PAGE } > 1', async () => {
    const pages = await layout(three, edges(p(field([' IF ', PAGE, ' > 1 "continued" "first page" '], 'continued')), p(t('Page '), MINUS(PAGE), t(' of '), MINUS(PAGES))))
    expect(heads(pages)).toEqual(['first page', 'continued', 'continued'])
    expect(feet(pages)).toEqual(['Page 0 of 2', 'Page 1 of 2', 'Page 2 of 2'])
  })

  test('nested twice, parentheses, a format of numbers, a text with a field in it, and a simple field', async () => {
    const inner = field([' = ', PAGE, ' * 2 '], '2')
    const header = p(field([' = (', inner, ' + 1) * 10 \\# "000" '], 'x')) + p(field([' IF ', PAGE, ' <> 2 "no ', PAGE, '" "two" \\* MERGEFORMAT '], 'x')) + p(field([' = ', PAGE, ' \\* roman '], 'x'))
    const pages = await layout(three, edges(header, p(`<w:fldSimple w:instr=" = 7 - 1 ">${t('stored')}</w:fldSimple>`, t('|'), field(' SECTION ', '9'))))
    expect(pages.map((x) => lines(x).slice(0, 3))).toEqual([
      ['030', 'no 1', 'i'],
      ['050', 'two', 'ii'],
      ['070', 'no 3', 'iii'],
    ])
    // (a formula the pages have no say in keeps what the file has)
    expect(feet(pages)).toEqual(['stored|1', 'stored|1', 'stored|1'])
  })

  test('what is not known in full keeps the stored result', async () => {
    const cases = [
      [' = ', PAGE, ' / 0 '],
      [' = ', PAGE, ' + total '],
      [' = SUM(ABOVE) + ', PAGE],
      [' = ', field(' DOCPROPERTY Pages ', '3'), ' - 1 '],
      [' = ', PAGE, ' / 2 '],
      [' = ', PAGE, ' \\x '],
      [' IF ', PAGE, ' = "1*" "a" "b" '],
      [' IF ', PAGE, ' > "a" "a" "b" '],
      [' = ', PAGE, ` ${'+ 1 '.repeat(500)}`],
    ]
    const pages = await layout(para('one') + para('two', BREAK), edges(cases.map((c, i) => p(t(`${i}:`), field(c, 'stored'))).join('')))
    const shown = lines(pages[1]).slice(0, cases.length)
    // (dividing 2 by 2 gives a whole number)
    expect(shown).toEqual(cases.map((_, i) => `${i}:${i === 4 ? '1' : 'stored'}`))
    expect(lines(pages[0])[4]).toBe('4:stored')
  })

  test('a result that is empty in the file shows on the pages that have one; one of several runs shows once', async () => {
    const header = p(t('a'), field([' IF ', PAGE, ' > 1 "more" "" '], ''))
    const footer = p(chr('begin'), instr(' = '), PAGE, instr(' + 10 '), chr('separate'), t('1'), '<w:r><w:tab/></w:r>', '<w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r>', chr('end'))
    const pages = await layout(three, edges(header, footer))
    expect(heads(pages)).toEqual(['a', 'amore', 'amore'])
    expect(feet(pages)).toEqual(['11', '12', '13'])
  })

  test('the body keeps the stored result, as the page does: it is text that is typed in', async () => {
    const own = p(t('See '), field([' = ', PAGE, ' + 10 '], 'typed'), t('|'), field(' STYLEREF 1 ', 'too'))
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>${own}</w:tc></w:tr></w:tbl>`
    const pages = await layout(heading('One') + own + cell + p(`<w:fldSimple w:instr=" = 5 + 5 ">${t('x')}</w:fldSimple>`), edges(''))
    expect(lines(pages[0])).toEqual(['One', 'See typed|too', 'See typed|too', 'x'])
  })

  test('a bare word names a bookmark or a property: the stored result', async () => {
    const cases: [(string | string[])[number][], string][] = [
      [[' IF Status = "Draft" "Draft ', PAGE, '" "Final ', PAGE, '" '], 'Draft 2'],
      [[' IF Chapter <> "" "', PAGE, '" "" '], 'kept'],
      [[' IF ', PAGE, ' <> a "yes" "no" '], 'kept'],
      [[' = total + ', PAGE], 'kept'],
    ]
    // (as the text to show, a bare word is itself)
    const header = cases.map(([code, stored]) => p(field(code, stored))).join('') + p(field([' IF ', PAGE, ' = 2 two other '], 'x'))
    const pages = await layout(three, edges(header))
    expect(lines(pages[1]).slice(0, 5)).toEqual(['Draft 2', 'kept', 'kept', 'kept', 'two'])
  })

  test('a tab, a hyphen, a symbol or a break in an instruction: the stored result, tabs and all', async () => {
    const odd = ['<w:r><w:tab/></w:r>', '<w:r><w:noBreakHyphen/></w:r>', '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>', '<w:r><w:br/></w:r>']
    const code = (x: string) => `${chr('begin')}${instr(' IF ')}${PAGE}${instr(' > 1 "a')}${x}${instr('b" "no" ')}${chr('separate')}${t('left')}<w:r><w:tab/></w:r>${t('right')}${chr('end')}`
    const header = odd.map((x) => p(code(x))).join('')
    const pages = await layout(three, edges(header))
    const plain = await layout(three, edges(odd.map(() => p(t('left'), '<w:r><w:tab/></w:r>', t('right'))).join('')))
    expect(lines(pages[1]).slice(0, 4)).toEqual(lines(plain[1]).slice(0, 4))
    expect(pages[1].items.length).toBe(plain[1].items.length)
  })

  test('the file is saved with the fields as they were', async () => {
    const parts = edges(p(field([' IF ', PAGE, ' > 1 "x" "" '], '')), p(MINUS(PAGE)))
    const { doc, pkg } = await open(p(MINUS(PAGE)), parts)
    await doc.stream({ onBlocks: () => {}, onMeta: () => {}, initialHoldMs: 0 })
    expect(await pkg.text('word/footer1.xml')).toContain('instrText')
    expect(doc.dirty).toBe(false)
  })

  test('a number picture rounds the number as it is written, half up', () => {
    const at: PageAt = { page: 1, pages: 3, sectionPages: 3, section: 1 }
    const shown = (sum: string, pic: string) => pageValue(`= ${OPEN}PAGE${CLOSE} * ${sum} \\# "${pic}"`, at)
    // (1.005 is a little less than that as a binary number)
    expect(['1.005', '2.675', '0.125', '1.255', '8.345'].map((x) => shown(x, '0.00'))).toEqual(['1.01', '2.68', '0.13', '1.26', '8.35'])
    expect([shown('0.5', '0'), shown('1.5', '#'), shown('2.45', '0.0'), shown('999.995', '#,##0.00')]).toEqual(['1', '2', '2.5', '1,000.00'])
    expect([shown('1.004', '0.00'), shown('-1.005', '0.00'), shown('-0.001', '0.00')]).toEqual(['1.00', '-1.01', '0.00'])
    // a whole number without the noise of its binary digits needs no picture
    expect(pageValue(`= ${OPEN}PAGE${CLOSE} * 0.07 * 100`, at)).toBe('7')
  })

  test('evaluation is bounded', () => {
    const at: PageAt = { page: 3, pages: 9, sectionPages: 4, section: 2 }
    const nest = (code: string) => `= ${OPEN}${code}${CLOSE} + 1`
    let code = 'PAGE'
    for (let i = 0; i < 8; i++) code = nest(code)
    expect(pageValue(code, at)).toBe('11')
    expect(pageValue(nest(code), at)).toBeUndefined()
    expect(pageValue(`= ${'('.repeat(200)}PAGE`, at)).toBeUndefined()
    expect(pageValue(`= ${'-'.repeat(400)}${OPEN}PAGE${CLOSE}`, at)).toBeUndefined()
    expect(isPageValue('= 2 + 3')).toBe(false)
    expect(isPageValue('DOCPROPERTY x')).toBe(false)
    expect(pageValue(`= ${OPEN}SECTIONPAGES${CLOSE} * 1000 \\# "#,##0.00"`, at)).toBe('4,000.00')
  })
})

describe('STYLEREF and SECTIONPAGES (#321)', () => {
  const chapters = heading('Alpha chapter') + para('text') + heading('Beta chapter', BREAK) + para('text') + heading('Gamma chapter', BREAK)
  const ref = (code: string) => p(t('Chapter: '), field(` STYLEREF ${code} `, 'stored'))

  test('the row of the issue: a header shows the heading of each page', async () => {
    const pages = await layout(chapters, edges(ref('"heading 1"')))
    expect(heads(pages)).toEqual(['Chapter: Alpha chapter', 'Chapter: Beta chapter', 'Chapter: Gamma chapter'])
  })

  test('by number, by the id, as another language calls it; a simple field', async () => {
    const header = ref('1') + ref('"Heading1"') + ref('"Überschrift 1"') + p(`<w:fldSimple w:instr=" STYLEREF &quot;Heading 1&quot; \\* Upper ">${t('stored')}</w:fldSimple>`)
    const pages = await layout(chapters, edges(header))
    expect(lines(pages[1]).slice(0, 4)).toEqual(['Chapter: Beta chapter', 'Chapter: Beta chapter', 'Chapter: Beta chapter', 'BETA CHAPTER'])
  })

  test('the first on the page, \\l the last, else the last before it, else the first after it; no such style: the stored text', async () => {
    const body = para('cover') + heading('One', BREAK) + heading('Two') + para('more', BREAK) + heading('Three', BREAK) + heading('')
    const pages = await layout(body, edges(ref('"heading 1"') + ref('"heading 1" \\l') + ref('"no such style"') + ref('"heading 1" \\p')))
    expect(pages.map((x) => lines(x).slice(0, 4).join('|'))).toEqual([
      // (none on or before the first page: the first after it)
      'Chapter: One|Chapter: One|Chapter: stored|Chapter: stored',
      'Chapter: One|Chapter: Two|Chapter: stored|Chapter: stored',
      'Chapter: Two|Chapter: Two|Chapter: stored|Chapter: stored',
      'Chapter: Three|Chapter: Three|Chapter: stored|Chapter: stored',
    ])
  })

  test('its number (\\n), in a table, without what is deleted or hidden', async () => {
    const lvl = (fmt: string, text: string) => `<w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/>`
    const list = listParts(lvl('decimal', '%1.'), lvl('lowerLetter', '(%2)'))
    const styled = '<w:pStyle w:val="Heading1"/>'
    const gone = `<w:p><w:pPr>${styled}</w:pPr>${t('Kept')}<w:del w:id="1" w:author="a"><w:r><w:delText> gone</w:delText></w:r></w:del><w:r><w:rPr><w:vanish/></w:rPr><w:t> unseen</w:t></w:r></w:p>`
    const body =
      item('Top', 0).replace('<w:pPr>', `<w:pPr>${styled}`) +
      item('Deep', 1).replace('<w:pPr>', `<w:pPr>${styled}`) +
      `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` + table([['x']]).replace(para('x'), gone)
    const pages = await layout(body, edges(ref('"heading 1" \\n') + ref('"heading 1" \\l \\w') + ref('"heading 1" \\l'), '', { files: list.files, rels: list.rels, types: list.types }))
    expect(lines(pages[0]).slice(0, 3)).toEqual(['Chapter: 1', 'Chapter: stored', 'Chapter: Deep'])
    expect(lines(pages[1]).slice(0, 3)).toEqual(['Chapter: stored', 'Chapter: stored', 'Chapter: Kept'])
  })

  test('a heading that goes on over a page is that page\'s until another begins', async () => {
    const long = heading(Array.from({ length: 150 }, (_, i) => `l${i}`).join('\n'))
    const pages = await layout(long, edges(ref('1')))
    expect(pages.length).toBe(2)
    expect(lines(pages[1])[0]).toStartWith('Chapter: l0 l1')
  })

  test('SECTIONPAGES counts the section', async () => {
    const sect = '<w:footerReference w:type="default" r:id="rF"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
    const body = para('a') + para('b', `<w:pageBreakBefore/><w:sectPr>${sect}</w:sectPr>`) + para('c')
    const pages = await layout(body, edges('', p(PAGE, t(' of '), field(' SECTIONPAGES ', '3'))))
    expect(feet(pages)).toEqual(['1 of 2', '2 of 2', '3 of 1'])
  })

  test('styles are resolved where a field names them, and no further', () => {
    const id = (n: string) => (n.toLowerCase() === 'heading 1' ? 'H1' : undefined)
    expect(resolveStyles('STYLEREF "heading 1" \\l', id)).toBe('STYLEREF "\u0003H1" \\l')
    expect(resolveStyles('STYLEREF Nowhere', id)).toBe('STYLEREF Nowhere')
  })
})

test('a result in several runs is one object where it is shown', () => {
  const run = (text: string, fn: number): Paragraph['runs'][number] => ({ t: 'text', text, s: {}, fld: `= ${OPEN}PAGE${CLOSE}`, fn })
  const para: Paragraph = { t: 'p', ps: {}, runs: [run('1', 1), { t: 'text', text: ' | ', s: {} }, run('2', 2), run('0', 2)] }
  const shown = (show: (code: string) => string | undefined) => pageObjects(para, show).runs.map((r) => (r.t === 'ref' || r.t === 'text' ? `${r.t}:${r.text}` : r.t))
  expect(shown(() => '7')).toEqual(['ref:7', 'text: | ', 'ref:7'])
  expect(shown(() => undefined)).toEqual(['ref:1', 'text: | ', 'ref:20'])
  const none: Block = { t: 'p', ps: {}, runs: [] }
  expect(pageObjects(none as Paragraph, () => '1')).toBe(none as Paragraph)
})

test('the text download leaves out of a header what only a page knows, as it does a page number', async () => {
  const header = p(field(' STYLEREF 1 ', 'Stored title')) + p(t('Kept')) + p(field([' = ', PAGE, ' - 1 '], '7'))
  const { doc } = await open(heading('One'), edges(header))
  const input = await readDocx(doc)
  const parts = new Map([['rH', (await doc.headerFooter('rH'))!]])
  const text = docxToText(input.blocks, { meta: { ...input.meta, parts }, notes: input.notes })
  expect(text).toBe('Kept\n\nOne\n')
})

// ---------------------------------------------------------------- the numbers of notes (#774)

const noteRef = (id: number, kind = 'footnote', own = '') => `<w:r><w:${kind}Reference${own ? ' w:customMarkFollows="1"' : ''} w:id="${id}"/>${own ? `<w:t>${own}</w:t>` : ''}</w:r>`

/** a document with footnotes (or endnotes) 1 to `n`, each "note <id>" */
function noted(n: number, kind = 'footnote', more: DocxParts = {}): DocxParts {
  const notes = Array.from({ length: n }, (_, i) => `<w:${kind} w:id="${i + 1}"><w:p><w:r><w:${kind}Ref/></w:r><w:r><w:t xml:space="preserve"> note ${i + 1}</w:t></w:r></w:p></w:${kind}>`)
  return {
    ...more,
    files: { [`word/${kind}s.xml`]: wordPart(`${kind}s`, notes.join('')), ...more.files },
    rels: `<Relationship Id="rN" Type="${R}/${kind}s" Target="${kind}s.xml"/>${more.rels ?? ''}`,
  }
}
const SIZE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const PR = (inner: string, kind = 'footnote') => `<w:${kind}Pr>${inner}</w:${kind}Pr>`
/** two pages, two notes on each */
const TWO = p(t('a'), noteRef(1), t(' b'), noteRef(2)) + para('', BREAK) + p(t('c'), noteRef(3), t(' d'), noteRef(4))

/** the marks on each page: of the references in the text, and of the notes at its foot */
async function marks(body: string, parts: DocxParts) {
  return (await layout(body, parts)).map((page) => lines(page).join(' ').replace(/note \d+/g, ''))
}

describe('footnotes and endnotes numbered as sections and pages say (#774)', () => {
  const rows: [string, DocxParts, string[]][] = [
    ['eachPage', { sectPr: PR('<w:numRestart w:val="eachPage"/>') + SIZE }, ['a1 b2 1 2', 'c1 d2 1 2']],
    ['lowerLetter', { sectPr: PR('<w:numFmt w:val="lowerLetter"/>') + SIZE }, ['aa bb a b', 'cc dd c d']],
    ['numStart', { sectPr: PR('<w:numStart w:val="5"/>') + SIZE }, ['a5 b6 5 6', 'c7 d8 7 8']],
    ['eachPage in the settings', { settings: PR('<w:numRestart w:val="eachPage"/>') }, ['a1 b2 1 2', 'c1 d2 1 2']],
    ['the section over the settings', { settings: PR('<w:numFmt w:val="upperRoman"/><w:numStart w:val="3"/>'), sectPr: PR('<w:numFmt w:val="decimal"/>') + SIZE }, ['a3 b4 3 4', 'c5 d6 5 6']],
  ]
  for (const [name, parts, want] of rows)
    test(name, async () => {
      expect((await marks(TWO, noted(4, 'footnote', parts))).map((x) => x.replace(/ +/g, ' ').trim())).toEqual(want)
    })

  test('eachSect in two sections; a mark of its own counts for none', async () => {
    const first = p(t('a'), noteRef(1), t(' x'), noteRef(9, 'footnote', '*'), t(' b'), noteRef(2)) + `<w:p><w:pPr><w:sectPr>${PR('<w:numRestart w:val="eachSect"/>')}${SIZE}</w:sectPr></w:pPr></w:p>`
    const body = first + p(t('c'), noteRef(3), t(' d'), noteRef(4))
    const got = await marks(body, noted(9, 'footnote', { sectPr: PR('<w:numRestart w:val="eachSect"/>') + SIZE }))
    expect(got.map((x) => x.replace(/ +/g, ' ').trim())).toEqual(['a1 x* b2 1 * 2', 'c1 d2 1 2'])
  })

  test('endnotes in decimal from the section', async () => {
    const got = await marks(TWO.replace(/footnoteReference/g, 'endnoteReference'), noted(4, 'endnote', { sectPr: PR('<w:numFmt w:val="decimal"/>', 'endnote') + SIZE }))
    expect(got.join(' ').replace(/ +/g, ' ')).toContain('a1 b2 ')
    expect(got.join(' ')).toContain('c3 d4')
  })

  test('a note that the layout moves to the next page is numbered there', async () => {
    const body = p(t('a'), noteRef(1)) + Array.from({ length: 150 }, (_, i) => para(`l${i}`)).join('') + p(t('z'), noteRef(2))
    const got = await marks(body, noted(2, 'footnote', { sectPr: PR('<w:numRestart w:val="eachPage"/>') + SIZE }))
    expect(got.length).toBe(2)
    expect(got[1]).toContain('z1')
  })

  test('NOTEREF shows the number its note has', async () => {
    const around = `<w:bookmarkStart w:id="0" w:name="_Ref1"/>${noteRef(2)}<w:bookmarkEnd w:id="0"/>`
    const body = p(t('a'), noteRef(1), t(' b'), around) + p(t('see '), field(' NOTEREF _Ref1 \\h ', '2'), t(' and '), `<w:fldSimple w:instr=" NOTEREF _Ref1 ">${t('2')}</w:fldSimple>`)
    // (a simple field is one object and shows any number; text that was typed over, or of another length, stays)
    const typed = p(field(' NOTEREF _Ref1 ', 'below'), t('|'), field(' NOTEREF _Ref1 ', '22'))
    const got = await layout(body + typed, noted(2, 'footnote', { sectPr: PR('<w:numFmt w:val="lowerLetter"/>') + SIZE }))
    expect(lines(got[0]).slice(1, 3)).toEqual(['see b and b', 'below|22'])
  })

  test('the text download has the page\'s numbers, told apart where they start again; nothing is written', async () => {
    const parts = noted(4, 'footnote', { sectPr: PR('<w:numRestart w:val="eachSect"/><w:numFmt w:val="lowerLetter"/>') + SIZE })
    const body = p(t('a'), noteRef(1)) + `<w:p><w:pPr><w:sectPr>${PR('<w:numRestart w:val="eachSect"/><w:numFmt w:val="lowerLetter"/>')}${SIZE}</w:sectPr></w:pPr></w:p>` + p(t('b'), noteRef(2)) + p(t('c'), noteRef(3))
    const { doc } = await open(body, parts)
    const input = await readDocx(doc)
    const n = noteNumbers(input.blocks, sectionsOf(input.blocks, input.meta), input.meta.notePr)!
    expect([...n.labels.values()]).toEqual(['a', 'a', 'b'])
    const notes = { foot: numberedNotes(await doc.notes('foot', false), 'foot', n), end: new Map() }
    expect(docxToText(numbered(input.blocks, n), { meta: input.meta, notes })).toBe('a[a]\n\nb[a#2]\nc[b]\n\n----------\n[a] note 1\n[a#2] note 2\n[b] note 3\n')
    expect(doc.dirty).toBe(false)
  })

  test('nothing set by a section or a page: the numbers the file was read with', async () => {
    const { doc } = await open(TWO, noted(4, 'footnote', { settings: PR('<w:numFmt w:val="upperRoman"/>') }))
    const input = await readDocx(doc)
    expect(noteNumbers(input.blocks, sectionsOf(input.blocks, input.meta), input.meta.notePr)).toBeUndefined()
  })
})

test('repeated numbers of both kinds are told apart by one rule, however many', () => {
  const ref = (kind: 'foot' | 'end', id: number, text: string): Paragraph['runs'][number] => ({ t: 'ref', text, s: {}, note: [kind, String(id)] })
  const notes = { foot: new Map<string, Block[]>(), end: new Map<string, Block[]>() }
  const runs = [ref('foot', 1, '1'), ref('end', 1, '1'), ref('foot', 2, '1'), ref('end', 2, '1'), ref('foot', 3, '1')]
  for (const r of runs) if (r.t === 'ref') notes[r.note![0]].set(r.note![1], [])
  const text = docxToText([{ t: 'p', ps: {}, runs }], { meta: null, notes })
  expect(text.split('\n')[0]).toBe('[1][e1][1#2][1#3][1#4]')
  const many = Array.from({ length: 30_000 }, (_, i) => ref('foot', i, ''))
  for (let i = 0; i < 30_000; i++) notes.foot.set(String(i), [])
  const at = performance.now()
  expect(docxToText([{ t: 'p', ps: {}, runs: many }], { meta: null, notes })).toContain('[#30000]')
  expect(performance.now() - at).toBeLessThan(2000)
})

describe('a page restart settles: no page shows a number that is not its own (#774)', () => {
  for (const fmt of ['upperRoman', 'decimal'])
    test(`random documents, ${fmt}`, async () => {
      // (of the reviewer's 60 such documents, those that did not settle)
      for (const trial of [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39])
        expect({ trial, wrong: await wrongPages(trial, fmt, 30) }).toEqual({ trial, wrong: [] })
    }, 60_000)

  test('300 pages', async () => {
    expect(await wrongPages(3, 'upperRoman', 400)).toEqual([])
  }, 60_000)
})

/** the pages of a random document with footnotes whose marks or notes do not count 1, 2, 3 from the page's first */
async function wrongPages(trial: number, fmt: string, paragraphs: number): Promise<string[]> {
  let seed = trial + 7
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  let id = 0
  let body = ''
  const some = (keep: boolean) => {
    let x = keep ? '<w:pPr><w:keepNext/></w:pPr>' : ''
    for (let w = 0, n = 5 + rnd(60); w < n; w++) x += t('word ') + (!rnd(12) ? noteRef(++id) : '')
    return `<w:p>${x}</w:p>`
  }
  for (let i = 0; i < paragraphs; i++) {
    if (!rnd(7)) body += `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>${[0, 1, 2].map(() => `<w:tr><w:tc>${some(false)}</w:tc></w:tr>`).join('')}</w:tbl>`
    else body += some(!rnd(5))
  }
  const pages = await layout(body, noted(id, 'footnote', { sectPr: `${PR(`<w:numRestart w:val="eachPage"/><w:numFmt w:val="${fmt}"/>`)}<w:pgSz w:w="8000" w:h="5000"/><w:pgMar w:top="500" w:right="500" w:bottom="500" w:left="500"/>` }))
  const mark = (n: number) => formatNumber(n, fmt)
  const isMark = fmt === 'decimal' ? /^\d+$/ : /^[IVXLCDM]+$/
  const wrong: string[] = []
  pages.forEach((page, k) => {
    const items: { x: number; y: number; text: string }[] = []
    const walk = (list: DrawItem[]) => list.forEach((i) => (i.t === 'text' ? items.push(i) : i.t === 'group' && walk(i.items)))
    walk(page.items)
    items.sort((a, b) => a.y - b.y || a.x - b.x)
    const notes = lines(page).filter((l) => /note \d+/.test(l))
    const top = Math.min(...items.filter((i) => /note/.test(i.text)).map((i) => i.y - 6), 1e9)
    const inText = items.filter((i) => i.y < top && isMark.test(i.text.trim())).map((i) => i.text.trim())
    if (inText.some((m, i) => m !== mark(i + 1))) wrong.push(`page ${k}: ${inText.join(' ')}`)
    if (notes.some((l, i) => !l.trim().startsWith(mark(i + 1) + ' ') && !l.trim().startsWith(mark(i + 1) + 'note'))) wrong.push(`page ${k}: ${notes.join(' | ')}`)
  })
  return wrong
}
