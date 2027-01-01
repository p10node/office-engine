/**
 * Lists in what a document is downloaded as: how deep an item stands is what its list says (`ListLevels`), for the
 * Markdown, the web page, the PDF's tags and the view alike; and the Markdown reads back as the same lists.
 * (#1272 #1356 #1360; links to places in Markdown: #1405)
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { listPlaces } from '../src/core/docx/structure'
import type { Block, ListMarker } from '../src/core/docx/types'
import { unitsOfSource } from '../src/core/markdown/held'
import { anchorBlock } from '../src/react/docx/anchors'
import { docxBodyHtml, docxToHtml, docxToMarkdown } from '../src/react/file/text'
import { bareDocx, para, wordPart } from './docx-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

const DEC = '<w:numFmt w:val="decimal"/>'
const BUL = '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'
const ind = (left: number, hanging = 360) => `<w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr>`
/** the lists of `numbering.xml`: `w:numId` i + 1 has the levels of lists[i], each `[look, indent, start]` */
const lists = (...of: [look: string, left: number, start?: number][][]) => {
  const abs = of.map((levels, a) => `<w:abstractNum w:abstractNumId="${a}">${levels.map(([look, left, start = 1], l) => `<w:lvl w:ilvl="${l}"><w:start w:val="${start}"/>${look}${ind(left)}</w:lvl>`).join('')}</w:abstractNum>`)
  const nums = of.map((_, a) => `<w:num w:numId="${a + 1}"><w:abstractNumId w:val="${a}"/></w:num>`)
  return {
    files: { 'word/numbering.xml': wordPart('numbering', abs.join('') + nums.join('')) },
    rels: '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
    types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
    styles: [1, 2].map((l) => `<w:style w:type="paragraph" w:styleId="H${l}"><w:name w:val="heading ${l}"/><w:pPr><w:outlineLvl w:val="${l - 1}"/></w:pPr></w:style>`).join(''),
  }
}
const li = (text: string, list = 1, ilvl = 0, pPr = '') => para(text, `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${list}"/></w:numPr>${pPr}`)
const read = (md: string) => unitsOfSource(md).units.map((u) => (u.k === 'text' ? `${u.depth}${u.list === 2 ? ` ${u.num}.` : u.list ? ' •' : ''} ${u.runs.map((r) => r.t).join('')}` : u.k))
const doc = async (body: string, of: Parameters<typeof lists>) => (await open(await bareDocx(body, lists(...of)))).st.blocks
/** the levels a screen reader is told, `-` for what is no item */
const levels = (blocks: Block[]) => {
  const at = listPlaces(blocks)
  return blocks.map((b) => (b.t === 'p' && b.marker ? (at.get(b.marker as ListMarker)?.level ?? '-') : '-'))
}
/** the lists of a web page as they are nested: `(` and `)` for each list, the text of each item */
const nested = (html: string) => html.slice(html.indexOf('<body>')).replace(/<(ul|ol)[^>]*>/g, '(').replace(/<\/(ul|ol)>/g, ')').replace(/<\/li>/g, '').replace(/<li[^>]*>/g, ' ').replace(/<[^>]*>/g, '').replace(/\s+/g, ' ').trim()

/** Word's own multilevel list: 1. / 1.1. / 1.1.1., in by 21.6 pt a level */
const OUTLINE: [string, number][] = [
  [`${DEC}<w:lvlText w:val="%1."/>`, 360],
  [`${DEC}<w:lvlText w:val="%1.%2."/>`, 792],
  [`${DEC}<w:lvlText w:val="%1.%2.%3."/>`, 1224],
]

describe('how deep an item stands', () => {
  test("Word's own 1. / 1.1. / 1.1.1. list, whose levels are not 36 pt apart", async () => {
    const blocks = await doc(li('Delivery') + li('Packing', 1, 1) + li('Boxes', 1, 2) + li('Labels', 1, 2) + li('Transport', 1, 1) + li('Payment'), [OUTLINE])
    expect(levels(blocks)).toEqual([1, 2, 3, 3, 2, 1])
    expect(docxToMarkdown(blocks)).toBe('1. Delivery\n   - 1.1. Packing\n      - 1.1.1. Boxes\n      - 1.1.2. Labels\n   - 1.2. Transport\n2. Payment\n')
    expect(nested(docxToHtml(blocks))).toBe('( Delivery ( 1.1. Packing ( 1.1.1. Boxes 1.1.2. Labels) 1.2. Transport) Payment)')
  })

  test('the web page: a list that goes on behind a deeper item, after a paragraph, goes on with its number', async () => {
    const blocks = await doc(li('Delivery') + li('Payment') + para('text') + li('Deposit', 1, 1) + li('Warranty') + li('Law'), [[OUTLINE[0], [`${DEC}<w:lvlText w:val="%2)"/>`, 792]]])
    expect(docxToHtml(blocks)).toContain('<li value="3">Warranty</li>\n<li>Law</li>')
  })

  test('bullets of another list under an item stand in it, as the page shows them; those beside it do not', async () => {
    const of: Parameters<typeof lists> = [OUTLINE, [[BUL, 720], [BUL, 1440]], [[BUL, 1584]]]
    const blocks = await doc(li('one') + li('in it', 2) + li('and in that', 2, 1) + li('two') + li('sub', 1, 1) + li('beside sub', 2) + li('three') + li('deep', 1, 2) + li('in deep', 3), of)
    expect(levels(blocks)).toEqual([1, 2, 3, 1, 2, 2, 1, 3, 4])
    expect(read(docxToMarkdown(blocks))).toEqual(['1 1. one', '2 • in it', '3 • and in that', '1 2. two', '2 • 2.1. sub', '2 • beside sub', '1 3. three', '2 • 3.1.1. deep', '3 • in deep'])
  })

  test('after a paragraph a list goes on at its levels; another one is where its own indent has it', async () => {
    const of: Parameters<typeof lists> = [OUTLINE, [[BUL, 720]]]
    const blocks = await doc(li('one') + li('sub', 1, 1) + para('text') + li('sub two', 1, 1) + para('text') + li('beside', 2) + li('two'), of)
    expect(levels(blocks)).toEqual([1, 2, '-', 2, '-', 1, 1])
  })

  test('an item set further in by hand, and a list moved in whole, are as before', async () => {
    const by = (left: number) => `<w:ind w:left="${left}" w:hanging="360"/>`
    const flat: [string, number][] = [[`${DEC}<w:lvlText w:val="%1."/>`, 720], [`${DEC}<w:lvlText w:val="%2)"/>`, 1440]]
    const blocks = await doc(li('one') + li('two', 1, 0, by(1440)) + li('three') + para('x') + li('a', 2) + li('b', 2, 1) + li('c', 2), [flat, [[BUL, 1440], [BUL, 1800]]])
    expect(levels(blocks)).toEqual([1, 2, 1, '-', 2, 3, 2])
  })
})

describe('a list with a level left out, as a web page and on the clipboard', () => {
  /** a list of 1. a. i., of a. a. a. or of bullets */
  const kinds = (...fmts: string[]) => fmts.map((fmt, l): [string, number] => [fmt === 'bullet' ? BUL : `<w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${l + 1}."/>`, 720 * (l + 1)])
  const MIXED = kinds('decimal', 'lowerLetter', 'lowerRoman')
  const LETTERS = kinds('lowerLetter', 'lowerLetter', 'lowerLetter')
  /** items at these levels (1 the top), "A", "B", … */
  const items = (levels: number[]) => levels.map((l, i) => li(String.fromCharCode(65 + i), 1, l - 1)).join('')
  const labels = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'p' && b.marker ? [b.marker.text] : []))
  /** the tags of the lists, and the texts */
  const tags = (html: string) => html.replace(/<(?!\/?(?:ol|ul|li)\b)[^>]*>|\n/g, '')

  /** the lists are `html` in both; the page opened again has the numbers of the document */
  async function written(at: number[], list: [string, number][], html: string) {
    const blocks = await doc(items(at), [list])
    expect(tags(docxBodyHtml(blocks))).toBe(html)
    expect(tags(docxBodyHtml(blocks, undefined, 'clipboard'))).toBe(html)
    const again = (await open(new Blob([docxToHtml(blocks)]), {}, 'a.html')).st.blocks
    if (list[0][0] !== BUL) expect(labels(again)).toEqual(labels(blocks))
    expect(levels(again)).toEqual(at)
  }

  test('no item ends that never began: the list between two levels has none', async () => {
    await written([1, 3, 1], MIXED, '<ol><li>A<ol><ol type="i"><li>B</li></ol></ol></li><li>C</li></ol>')
    await written([1, 3, 2, 1], MIXED, '<ol><li>A<ol><ol type="i"><li>B</li></ol></ol><ol type="a" start="2"><li>C</li></ol></li><li>D</li></ol>')
    await written([1, 3, 2, 2, 1], kinds('bullet', 'bullet', 'bullet'), '<ul><li>A<ul><ul><li>B</li></ul><li>C</li><li>D</li></ul></li><li>E</li></ul>')
    await written([3, 1], MIXED, '<ol><ol><ol type="i"><li>A</li></ol></ol><li value="2">B</li></ol>')
  })

  test('an item with a letter behind a deeper one has its letter, not a number', async () => {
    await written([1, 3, 2, 2, 1], LETTERS, '<ol type="a"><li>A<ol><ol type="a"><li>B</li></ol></ol><ol type="a" start="2"><li>C</li><li>D</li></ol></li><li>E</li></ol>')
    await written([3, 2, 1], LETTERS, '<ol><ol><ol type="a"><li>A</li></ol></ol><ol type="a" start="2"><li>B</li></ol></ol><ol type="a" start="2"><li>C</li></ol>')
  })
})

describe('the Markdown reads as the same lists', () => {
  const COUNTS: [string, number][] = [
    ['<w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/>', 720],
    [`${DEC}<w:lvlRestart w:val="0"/><w:lvlText w:val="%2."/>`, 1440],
  ]

  test('a sub-list that goes on counting (3, 4) is one, not text of the line above it', async () => {
    const blocks = await doc(li('Delivery') + li('packed', 1, 1) + li('shipped', 1, 1) + li('Payment') + li('deposit', 1, 1) + li('balance', 1, 1) + li('Warranty'), [COUNTS])
    const md = docxToMarkdown(blocks)
    expect(md).toBe('- I. Delivery\n   1. packed\n   2. shipped\n- II. Payment\n\n   3. deposit\n   4. balance\n- III. Warranty\n')
    expect(read(md)).toEqual(['1 • I. Delivery', '2 1. packed', '2 2. shipped', '1 • II. Payment', '2 3. deposit', '2 4. balance', '1 • III. Warranty'])
  })

  test('an item without text under one with text is an item: a dash right below a line would make it a heading', async () => {
    const blocks = await doc(li('one') + li('', 1, 1) + li('') + li('', 1, 1) + li('two', 1, 1), [[[BUL, 720], [BUL, 1440]]])
    const md = docxToMarkdown(blocks)
    expect(md).toBe('- one\n\n   - \n- \n   - \n   - two\n')
    expect(read(md)).toEqual(['1 • one', '2 • ', '1 • ', '2 • ', '2 • two'])
  })

  test('a second numbered list after an empty paragraph starts at 1', async () => {
    const num: [string, number][] = [[`${DEC}<w:lvlText w:val="%1."/>`, 720], [`${DEC}<w:lvlText w:val="%2."/>`, 1440]]
    const blocks = await doc(li('room') + li('agenda') + para('') + li('open', 2) + li('budget', 2) + para('') + para('') + li('close', 2) + para('') + li('sub', 2, 1), [num, num])
    const md = docxToMarkdown(blocks)
    expect(md).toBe('1. room\n2. agenda\n\n1) open\n2) budget\n\n3) close\n\n   1. sub\n')
    expect(read(md)).toEqual(['1 1. room', '1 2. agenda', '1 1. open', '1 2. budget', '1 3. close', '2 1. sub'])
  })
})

describe('links to places in the document, in Markdown', () => {
  const mark = (name: string, text: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}<w:bookmarkStart w:id="${name.length}" w:name="${name}"/>${text && `<w:r><w:t>${text}</w:t></w:r>`}<w:bookmarkEnd w:id="${name.length}"/></w:p>`
  const to = (name: string, text: string) => `<w:p><w:hyperlink w:anchor="${name}"><w:r><w:t>${text}</w:t></w:r></w:hyperlink></w:p>`
  const H = '<w:pStyle w:val="H1"/>'
  const NUMBERED = `${H}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>`

  test('a heading is named by its words, as GitHub and this viewer find it; any other place is not linked', async () => {
    const body = [
      to('_Toc1', 'There'), to('_toc22', 'Costs'), to('_Toc333', 'Costs again'), to('_Toc4444', 'Terms'), to('_Before', 'After it'), to('Table_', 'table'), to('nowhere', 'gone'), to('_top', 'up'),
      mark('_Toc1', 'How to get there?', H), para('text'), mark('_Toc22', 'Costs', H), mark('Table_', 'a line'), mark('_Toc333', 'Costs', H), mark('_Toc4444', 'Terms &amp; Größe', NUMBERED), mark('_Before', ''), para('Last one', H),
    ].join('')
    const md = docxToMarkdown(await doc(body, [OUTLINE]))
    const links = md.split('\n\n').slice(0, 8)
    expect(links).toEqual(['[There](#how-to-get-there)', '[Costs](#costs)', '[Costs again](#costs-1)', '[Terms](#1-terms--größe)', '[After it](#last-one)', 'table', '[gone](#nowhere)', 'up'])
    // the file opened here: each of them goes to its heading
    const again = (await open(new Blob([md]), {}, 'a.md')).st
    const goes = links.flatMap((l) => (/#([^)]*)/.exec(l) ? [anchorBlock(again.blocks, /#([^)]*)/.exec(l)![1])] : []))
    const text = (i: number) => (again.blocks[i] as unknown as { runs: { text: string }[] } | undefined)?.runs.map((r) => r.text).join('')
    expect(goes.map((i) => text(i))).toEqual(['How to get there?', 'Costs', 'Costs', '1. Terms & Größe', 'Last one', undefined])
    expect(goes[1]).toBeLessThan(goes[2])
  })
})
