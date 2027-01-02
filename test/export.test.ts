import { describe, expect, test } from 'bun:test'
import type { Block, DocxMeta, Paragraph, RunStyle } from '../src/core/docx/types'
import { htmlToParas } from '../src/core/html'
import { Engine } from '../src/core/worker/engine'
import { markdownParas } from '../src/core/plain'
import { saveMarkdown } from '../src/core/markdown/save'
import { docxBodyHtml, docxToHtml, docxToMarkdown, docxToText, pictureData } from '../src/react/file/text'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'

const enc = (s: string) => new TextEncoder().encode(s)

async function blocksOf(text: string, name: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(enc(text), { name })
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return { engine, blocks }
}

const MD = '# Title\n\nSome **bold** and *it* with a [link](https://example.com) and `code`.\n\n- one\n- two\n\n1. first\n2. second\n\n```mermaid\ngraph LR\n  A --> B\n```\n'

/** a paragraph of plain runs, as the engine sends them */
const para = (text: string, extra: Partial<Paragraph> = {}): Paragraph => ({ t: 'p', ps: {}, runs: [{ t: 'text', text, s: {} }], ...extra })
const item = (text: string, depth: number, ordered = false): Paragraph => para(text, { ps: { indL: 36 * (depth + 1) }, marker: { text: ordered ? '1.' : '•', s: {}, tab: true } })

describe('a document saved as HTML', () => {
  test('headings, formatting, links, code, lists and the pictures of a Markdown file', async () => {
    const { engine, blocks } = await blocksOf(MD, 'notes.md')
    const images = await pictureData(blocks, (t) => engine.call('part', [t]) as Promise<Blob>)
    expect([...images.keys()]).toEqual(['word/media/diagram1.svg'])
    expect(images.get('word/media/diagram1.svg')).toStartWith('data:image/svg+xml;base64,')
    const html = docxToHtml(blocks, { title: 'notes', images })
    expect(html).toStartWith('<!doctype html>\n<html><head><meta charset="utf-8">')
    expect(html).toContain('<title>notes</title>')
    // the heading's own color and the link's underline are not formatting of the text
    expect(html).toContain('<h1>Title</h1>')
    expect(html).toContain('<p>Some <strong>bold</strong> and <em>it</em> with a <a href="https://example.com">link</a> and <code>code</code>.</p>')
    expect(html).toContain('<ul>\n<li>one</li>\n<li>two</li></ul>\n<ol>\n<li>first</li>\n<li>second</li></ol>')
    expect(html).toMatch(/<p style="text-align:center"><img src="data:image\/svg\+xml;base64,[A-Za-z0-9+/=]+" alt="Mermaid diagram" width="\d+" height="\d+"><\/p>/)
    // read back, the page holds the same text
    const texts = htmlToParas(html).map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))
    expect(texts.filter(Boolean)).toEqual(['Title', 'Some bold and it with a link and code.', 'one', 'two', 'first', 'second'])
    // Markdown keeps the picture too, and inline code
    const md = docxToMarkdown(blocks, images)
    expect(md).toContain('with a [link](https://example.com) and `code`.')
    expect(md).toMatch(/\n!\[Mermaid diagram\]\(data:image\/svg\+xml;base64,[A-Za-z0-9+/=]+\)\n/)
    // without pictures given, none is written
    expect(docxToHtml(blocks)).not.toContain('<img')
  })

  test('nested lists, a list of another kind, tables, alignment, escaping', () => {
    const blocks: Block[] = [
      item('a', 0),
      item('b', 0),
      item('b.1', 1),
      item('b.1.x', 2),
      item('b.2', 1),
      item('c', 0),
      item('n1', 0, true),
      para('x < y & "z"', { ps: { align: 'right' } }),
      { t: 'tbl', rows: [{ cells: [{ blocks: [para('A')] }, { blocks: [para('B'), para('C')] }] }] } as unknown as Block,
      para(''),
    ]
    const html = docxToHtml(blocks)
    expect(html).toContain(
      '<ul>\n<li>a</li>\n<li>b\n<ul>\n<li>b.1\n<ul>\n<li>b.1.x</li></ul></li>\n<li>b.2</li></ul></li>\n<li>c</li></ul>\n<ol>\n<li>n1</li></ol>\n<p style="text-align:right">x &lt; y &amp; &quot;z&quot;</p>\n<table>\n<tr><td>A</td><td>B<br>C</td></tr>\n</table>',
    )
  })

  test('a table with merged cells: every text in its column, as text, Markdown and a web page', () => {
    const cell = (text: string, colSpan = 1, rowSpan = 1) => ({ blocks: [para(text)], colSpan, rowSpan })
    // A over two columns, B over two rows; a cell with what Markdown would read as marks
    const t = { t: 'tbl', rows: [{ cells: [cell('A', 2), cell('B', 1, 2)] }, { cells: [cell('c'), cell('d')] }, { cells: [cell('e'), cell('*f* _g_ [h](i) <b> $1 | 2'), cell('j')] }] } as unknown as Block
    expect(docxToText([t])).toBe('A\t\tB\nc\td\t\ne\t*f* _g_ [h](i) <b> $1 | 2\tj\n')
    expect(docxToMarkdown([t])).toContain(
      ['| A |   | B |', '| --- | --- | --- |', '| c | d |   |', String.raw`| e | \*f\* \_g\_ \[h\](i) \<b\> $1 \| 2 | j |`].join('\n'),
    )
    expect(docxToHtml([t])).toContain('<tr><td colspan="2">A</td><td rowspan="2">B</td></tr>\n<tr><td>c</td><td>d</td></tr>')
  })

  test('run formatting: underline, strike, super / subscript, colors, line breaks; deleted text left out', () => {
    const p: Paragraph = {
      t: 'p',
      ps: {},
      runs: [
        { t: 'text', text: 'u', s: { u: 'single' } },
        { t: 'text', text: 's', s: { strike: true } },
        { t: 'text', text: '2', s: { va: 'sup' } },
        { t: 'text', text: 'red', s: { color: '#ff0000', hl: 'yellow' } },
        { t: 'text', text: 'gone', s: {}, tc: { k: 'del' } },
        { t: 'text', text: 'a\nb', s: {} },
        { t: 'text', text: 'bo', s: { b: true } },
        { t: 'text', text: 'ld', s: { b: true } },
      ],
    }
    expect(docxToHtml([p])).toContain('<p><u>u</u><s>s</s><sup>2</sup><span style="color:#ff0000;background:yellow">red</span>a<br>b<strong>bold</strong></p>')
  })
})

/** the blocks of a Word document with this body */
async function docxBlocks(body: string, parts: DocxParts = {}) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new Uint8Array(await (await bareDocx(body, parts)).arrayBuffer()), { name: 'a.docx' })
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return { blocks, meta: events.filter((e) => e.event === 'docx:meta').at(-1)!.data as DocxMeta }
}

const wp = (inner: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`
const wr = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</w:t></w:r>`
const wtbl = (rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`
const wtr = (cells: string[], trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.map((c) => `<w:tc>${c}</w:tc>`).join('')}</w:tr>`

/** numbering 1: a multi-level list `1.`, `1.1`; numbering 2: `(1)` with `(i)` under it; 3: `1.`, `a.` */
const NUMBERING = (() => {
  const lvl = (i: number, fmt: string, text: string) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`
  const lists = [
    lvl(0, 'decimal', '%1.') + lvl(1, 'decimal', '%1.%2'),
    lvl(0, 'decimal', '(%1)') + lvl(1, 'lowerRoman', '(%2)'),
    lvl(0, 'decimal', '%1.') + lvl(1, 'lowerLetter', '%2.'),
  ]
  return wordPart('numbering', lists.map((l, k) => `<w:abstractNum w:abstractNumId="${k}">${l}</w:abstractNum>`).join('') + lists.map((_, k) => `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="${k}"/></w:num>`).join(''))
})()
const numbered = (text: string, numId: number, ilvl = 0, pPr = '') => wp(wr(text), `${pPr}<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`)
const parts: DocxParts = {
  files: { 'word/numbering.xml': NUMBERING },
  rels: '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
  types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
}

describe('what a download of a document holds', () => {
  test('text boxes and tables inside table cells are in all three, deleted rows in none (#285, #402)', async () => {
    const box = `<w:r><w:pict><v:shape style="width:100pt;height:40pt"><v:textbox><w:txbxContent>${wp(wr('TEXTBOXWORD'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const inner = wtbl([wtr([wp(wr('NESTEDWORD')), wp(wr('N2'))])])
    const gone = `<w:del w:id="9" w:author="a"><w:r><w:delText>GONE</w:delText></w:r></w:del>`
    const { blocks } = await docxBlocks(
      wp(wr('Body start.')) + wp(box) + wtbl([wtr([wp(wr('OUTERCELL')) + inner + wp(''), wp(box)]), wtr([wp(gone), wp(gone)], '<w:del w:id="8" w:author="a"/>'), wtr([wp(wr('last')), wp('')])]) + wp(wr('Body end.')),
    )
    expect(docxToText(blocks)).toBe('Body start.\nTEXTBOXWORD\nOUTERCELL NESTEDWORD N2\tTEXTBOXWORD\nlast\t\nBody end.\n')
    expect(docxToMarkdown(blocks)).toBe('Body start.\n\nTEXTBOXWORD\n\n| OUTERCELL NESTEDWORD N2 | TEXTBOXWORD |\n| --- | --- |\n| last |   |\n\nBody end.\n')
    const html = docxToHtml(blocks)
    expect(html).toContain('<p>TEXTBOXWORD</p>\n<table>\n<tr><td><p>OUTERCELL</p>\n<table>\n<tr><td>NESTEDWORD</td><td>N2</td></tr>\n</table></td><td>TEXTBOXWORD</td></tr>\n<tr><td>last</td><td></td></tr>\n</table>')
    expect(html).not.toContain('GONE')
  })

  test('list markers, links and bold in table cells (#402)', async () => {
    const link = `<w:hyperlink w:anchor="here">${wr('link')}</w:hyperlink>`
    const { blocks } = await docxBlocks(wtbl([wtr([numbered('second para', 2), wp(link + wr(' and ') + wr('bold', '<w:b/>'))])]), parts)
    expect(docxToText(blocks)).toBe('(1) second para\tlink and bold\n')
    expect(docxToMarkdown(blocks)).toContain('| (1) second para | [link](#here) and **bold** |')
    expect(docxToHtml(blocks)).toContain('<td><ul style="list-style-type:none">\n<li>(1) second para</li></ul></td><td><a href="#here">link</a> and <strong>bold</strong></td>')
  })

  test('Markdown: a link has its address again when the file is read, with a parenthesis, a backslash or a reference in it', async () => {
    const at = 'https://example.org/'
    const written: [address: string, as?: string][] = [
      // (in pairs they need nothing, as it was)
      [`${at}Rome_(city)`],
      [`${at}(a(b))?c=(d)`],
      [`${at}a)`, `<${at}a)>`],
      [`${at}?q=(a`, `<${at}?q=(a>`],
      [`${at})a(`, `<${at})a(>`],
      // (a reader may stop at three in one another)
      [`${at}((((a))))`, `<${at}((((a))))>`],
      ['mailto:ann@example.org?subject=Order 12) now', '<mailto:ann@example.org?subject=Order%2012)%20now>'],
      ['docs\\_plan (1).docx', 'docs\\\\_plan%20(1).docx'],
      [`${at}a\\`, `${at}a\\\\`],
      // (GitHub reads the names in an address before its backslashes)
      [`${at}?a=1&copy;=2`, `${at}?a=1&amp;copy;=2`],
      [`${at}a|b)`, `<${at}a|b)>`],
    ]
    for (const [address, as = address] of written) {
      const p: Paragraph = { t: 'p', ps: {}, runs: [{ t: 'text', text: 'See ', s: {} }, { t: 'text', text: 'page', s: {}, href: address }, { t: 'text', text: ' for more', s: {} }] }
      const md = docxToMarkdown([p, { t: 'tbl', rows: [{ cells: [{ blocks: [p] }] }] } as unknown as Block])
      expect(md).toBe(`See [page](${as}) for more\n\n| See [page](${as.replace('|', '\\|')}) for more |\n| --- |\n`)
      const { blocks } = await blocksOf(md, 'a.md')
      const runs = blocks.flatMap((b) => (b.t === 'p' ? b.runs : b.t === 'tbl' ? (b.rows[0].cells[0].blocks[0] as Paragraph).runs : []))
      const same = ['See ', 'page', address.replace(/ /g, '%20'), ' for more']
      expect(runs.flatMap((r) => (r.t !== 'text' ? [] : r.href ? [r.text, r.href] : [r.text]))).toEqual([...same, ...same])
    }
  })

  test('Markdown: an address in the text is the one of the document, with no backslash of ours in it or behind it', async () => {
    const at = 'https://example.org/'
    const written: [text: string, as?: string][] = [
      // (as it was: nothing in it to escape)
      [`See ${at}snake_case, "${at}a(b)" or www.example.org.`],
      [`See ${at}~ann/, for`, `See <${at}~ann/>, for`],
      [`"${at}Rome_(city)"`, `"<${at}Rome_(city)>"`],
      [`见“${at}#a.__b”。`, `见“<${at}#a.__b>”。`],
      ['HTTPS://example.org/[a]', '<HTTPS://example.org/[a]>'],
      ['ftp://example.org/~ann/', '<ftp://example.org/~ann/>'],
      // (GitHub takes what is right behind it up to the next space)
      [`Ann <${at}x> and ${at}y*`, `Ann \\<<${at}x>\\> and <${at}y>\\*`],
      // (what angle brackets do not say)
      ['Look!www.example.org/~ann/ now', 'Look\\![www.example.org/\\~ann/](https://www.example.org/~ann/) now'],
      [`${at}?a=1&copy;=2`, `[${at}?a=1\\&copy;=2](${at}?a=1&amp;copy;=2)`],
      // (a mail address is read from the text, without its backslashes)
      ['ann_@example.org ~', 'ann\\_@example.org \\~'],
    ]
    for (const [text, as = text] of written) {
      const p: Paragraph = { t: 'p', ps: {}, runs: [{ t: 'text', text, s: {} }] }
      const md = docxToMarkdown([p, { t: 'tbl', rows: [{ cells: [{ blocks: [p] }] }] } as unknown as Block])
      expect(md).toBe(`${as}\n\n| ${as} |\n| --- |\n`)
      const { blocks } = await blocksOf(md, 'a.md')
      const words = (b: Block) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
      expect(blocks.map((b) => (b.t === 'tbl' ? words(b.rows[0].cells[0].blocks[0]) : words(b)))).toEqual([text, text])
    }
    // (in bold text, and in the words of a link, where an address is text)
    const runs = (...of: Paragraph['runs']) => docxToMarkdown([{ t: 'p', ps: {}, runs: of }])
    expect(runs({ t: 'text', text: `See ${at}~ann/`, s: { b: true } }, { t: 'text', text: ' now', s: {} })).toBe(`**See <${at}~ann/>** now\n`)
    expect(runs({ t: 'text', text: `See ${at}~ann/`, s: {}, href: `${at}x` } as never)).toBe(`[See ${at}\\~ann/](${at}x)\n`)
  })

  test('a numbered heading is a heading with its number; lists keep their numbers and markers (#401)', async () => {
    const h = (n: number) => `<w:outlineLvl w:val="${n}"/>`
    const { blocks } = await docxBlocks(
      numbered('Scope', 1, 0, h(0)) +
        numbered('Terms', 1, 1, h(1)) +
        numbered('clause one', 2) +
        numbered('sub', 2, 1) +
        numbered('one', 3) +
        numbered('two', 3) +
        numbered('under', 3, 1) +
        numbered('three', 3) +
        wp(wr('Between.')) +
        numbered('four', 3),
      parts,
    )
    expect(docxToMarkdown(blocks)).toBe('# 1. Scope\n\n## 1.1 Terms\n\n- (1) clause one\n   - (i) sub\n1. one\n2. two\n   1. under\n3. three\n\nBetween.\n\n4. four\n')
    const html = docxBodyHtml(blocks)
    expect(html).toContain('<h1>1. Scope</h1>\n<h2>1.1 Terms</h2>')
    expect(html).toContain('<ul style="list-style-type:none">\n<li>(1) clause one\n<ul style="list-style-type:none">\n<li>(i) sub</li></ul></li></ul>')
    expect(html).toContain('<li>two\n<ol type="a">\n<li>under</li></ol></li>\n<li>three</li></ol>\n<p>Between.</p>\n<ol start="4">\n<li>four</li></ol>')
    // on the clipboard a marker written as text is not text to the one who pastes it
    const pasted = htmlToParas(docxBodyHtml(blocks, undefined, 'clipboard'))
    expect(pasted.map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('').trim()).slice(0, 4)).toEqual(['Scope', 'Terms', 'clause one', 'sub'])
    expect(pasted.slice(0, 4).map((p) => p.heading ?? p.list)).toEqual([1, 2, 'number', 'number'])
  })

  test('a web page: places that links go to, language, right to left, capitals, spaces, alignment (#405, #402)', async () => {
    const { blocks, meta } = await docxBlocks(
      wp(`<w:hyperlink w:anchor="_Toc1">${wr('Contents')}</w:hyperlink>`) +
        `<w:p><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:bookmarkEnd w:id="1"/>${wr('Target')}</w:p>` +
        wp(wr('שלום'), '<w:bidi/>') +
        wp(wr('a  b', '<w:caps/>'), '<w:jc w:val="both"/>') +
        wtbl([wtr([wp(wr('n'), '<w:jc w:val="right"/>'), wp('')])]),
      { rPrDefault: '<w:lang w:val="vi-VN"/>' },
    )
    expect(meta.lang).toBe('vi-VN')
    const html = docxToHtml(blocks, { lang: meta.lang })
    expect(html).toContain('<html lang="vi-VN">')
    expect(html).toContain('<p><a href="#_Toc1">Contents</a></p>\n<p><a id="_Toc1"></a>Target</p>\n<p dir="rtl">שלום</p>')
    expect(html).toContain('<p style="text-align:justify"><span style="text-transform:uppercase"><span style="white-space:pre-wrap">a  b</span></span></p>')
    expect(html).toContain('<td style="text-align:right">n</td>')
  })
})

describe('the Markdown a saved file is written with', () => {
  test('a save keeps the numbers of a list edited in its text, and a download numbers it all', async () => {
    // (with a table right under it too: only the edited line is written again)
    for (const src of ['1. a\n1. b\n1. c\n', '1. a\n2. b\n3. c\n', '1. a\n2. b\n3. c\n| x |\n| --- |\n']) {
      const { blocks } = await blocksOf(src, 'a.md')
      const b = blocks[1] as Paragraph
      ;(b.runs[0] as { text: string }).text += 'X'
      // only the edited line is written again, with the marker it had
      expect(saveMarkdown(src, blocks).text).toBe(src.replace('b', 'bX'))
      if (!src.includes('|')) expect(docxToMarkdown(blocks)).toBe('1. a\n2. bX\n3. c\n')
    }
  })

  test('keeps the lines after a break in their item, and a backtick inside its code', () => {
    const item = para('one\n# two', { ps: { indL: 36 }, lst: 'bullet', marker: { text: '•', s: {}, tab: true } })
    const code: Paragraph = { t: 'p', ps: {}, runs: [{ t: 'text', text: 'a`b', s: { font: 'Courier New' } }] }
    const bold: Paragraph = { t: 'p', ps: {}, runs: [{ t: 'text', text: 'c\nd', s: { b: true } }] }
    expect(docxToMarkdown([item], undefined, { saved: true })).toBe('- one  \n  \\# two\n')
    expect(docxToMarkdown([code], undefined, { saved: true })).toBe('``a`b``\n')
    expect(docxToMarkdown([bold], undefined, { saved: true })).toBe('**c**  \n**d**\n')
  })
})

describe('code in a table cell, and long paragraphs', () => {
  test('a code paragraph in a cell keeps its link, footnote number and formula in all three', () => {
    const code: Paragraph = {
      t: 'p',
      ps: {},
      code: '',
      runs: [
        { t: 'text', text: 'curl ', s: {} },
        { t: 'text', text: 'HOSTLINK', s: {}, href: '#a' },
        { t: 'ref', text: '1', s: { va: 'sup' }, note: ['foot', '1'] },
        { t: 'ref', text: 'x^2', s: {}, math: { tex: 'x^2', delim: '$$' } },
      ],
    }
    const t = { t: 'tbl', rows: [{ cells: [{ blocks: [code], colSpan: 1, rowSpan: 1 }] }] } as unknown as Block
    expect(docxToText([t])).toBe('curl HOSTLINK1$$x^2$$\n')
    expect(docxToMarkdown([t])).toBe('| curl [HOSTLINK](#a)<sup>1</sup>$$x^2$$ |\n| --- |\n')
    expect(docxBodyHtml([t])).toContain('<td>curl <a href="#a">HOSTLINK</a><sup>1</sup><math')
  })

  test('the Markdown of a paragraph of many runs takes time in proportion to them', () => {
    const of = (n: number): Block[] => [{ t: 'p', ps: {}, runs: Array.from({ length: n }, (_, k) => ({ t: 'text' as const, text: 'word ', s: k % 2 ? { b: true } : {} })) }]
    const small = of(4000)
    const large = of(32000)
    const time = (blocks: Block[]) => {
      // (the best of three: a pause of the machine is not the writer's)
      let best = Infinity
      for (let k = 0; k < 3; k++) {
        const t = performance.now()
        docxToMarkdown(blocks)
        best = Math.min(best, performance.now() - t)
      }
      return best
    }
    time(small)
    // eight times the runs: in proportion about 8 times as long, by the square 64 times
    expect(time(large) / Math.max(1, time(small))).toBeLessThan(30)
  })
})

describe('the Markdown of a document reads back as the document (#403)', () => {
  const run = (text: string, s: RunStyle = {}) => ({ t: 'text' as const, text, s })
  const p = (...runs: ReturnType<typeof run>[]): Paragraph => ({ t: 'p', ps: {}, runs })
  /** each paragraph read: its heading and list, then its text with the look of each stretch */
  const read = (md: string) =>
    markdownParas(md).map((q) => {
      // (runs alike are one, however many the reader made)
      const out: [string, string][] = []
      for (const r of q.runs) {
        const look = `${r.set?.b ? 'b' : ''}${r.set?.i ? 'i' : ''}${r.set?.font ? 'c' : ''}${r.href ? 'a' : ''}`
        if (out.at(-1)?.[0] === look) out[out.length - 1][1] += r.text
        else out.push([look, r.text])
      }
      return `${q.heading ?? ''}${q.list ?? ''}:${out.map(([look, text]) => `${look}[${text}]`).join('')}`
    })

  test('lines after a break that look like blocks, tight bold, backticks, entities', () => {
    const cases: [Paragraph, string, string[]][] = [
      [p(run('line one\n# second\n- third\n===')), 'line one  \n\\# second  \n\\- third  \n\\===\n', [':[line one\n# second\n- third\n===]']],
      [p(run('x'), run('(paren)', { b: true }), run('y')), 'x<strong>(paren)</strong>y\n', [':[x]b[(paren)][y]']],
      [p(run('a`b', { font: 'Courier New' })), '``a`b``\n', [':c[a`b]']],
      [p(run('&copy; AT&T')), '\\&copy; AT&T\n', [':[&copy; AT&T]']],
      [p(run('one\n\ntwo')), 'one  \n\\\ntwo\n', [':[one\n\ntwo]']],
      [p(run('!'), { t: 'text', text: 'x', s: {}, href: 'https://e.com' } as never), '\\![x](https://e.com)\n', [':[!]a[x]']],
    ]
    for (const [para, md, paras] of cases) {
      expect(docxToMarkdown([para])).toBe(md)
      expect(read(md)).toEqual(paras)
    }
  })

  test('code of two backticks at the start of a line is a code span, not a fence', () => {
    const code = p(run('a``b', { font: 'Courier New' }))
    const md = docxToMarkdown([code, p(run('after'))])
    expect(md).toBe('<em></em>```a``b```\n\nafter\n')
    expect(read(md)).toEqual([':c[a``b]', ':[after]'])
  })

  test('headings ending in #, items of dashes, bars in table cells', () => {
    const h: Paragraph = { ...p(run('about ##')), ps: { outline: 0 } }
    expect(read(docxToMarkdown([h, { ...p(run('C#')), ps: { outline: 1 } }]))).toEqual(['1:[about ##]', '2:[C#]'])
    const item: Paragraph = { ...p(run('--')), marker: { text: '•', s: {}, tab: true }, lst: 'bullet' }
    expect(read(docxToMarkdown([item]))).toEqual(['bullet:[--]'])
    const t = { t: 'tbl', rows: [{ cells: [{ blocks: [p(run('a|b', { font: 'Courier New' }))], colSpan: 1, rowSpan: 1 }] }] } as unknown as Block
    expect(docxToMarkdown([t])).toContain('| `a\\|b` |')
    // (a table of one row, its header, as GFM reads it)
    const [cell] = markdownParas(docxToMarkdown([t]))[0].table!.rows[0]
    expect(cell.paras[0].runs.map((r) => [r.text, !!r.set?.font])).toEqual([['a|b', true]])
  })

  test('a run struck inside a word, next to punctuation, takes a tag: `~~` is not strikethrough there', () => {
    const struck = (md: string) => markdownParas(md).map((q) => `${q.heading ?? ''}:${q.runs.map((r) => (r.set?.strike ? `~${r.text}~` : r.text)).join('')}`)
    const runs = [run('a'), run('(b)', { strike: true }), run('c')]
    for (const outline of [0, undefined]) {
      const md = docxToMarkdown([{ ...p(...runs), ps: outline === undefined ? {} : { outline } }])
      expect(md).toBe(`${outline === 0 ? '# ' : ''}a<del>(b)</del>c\n`)
      expect(struck(md)).toEqual([`${outline === 0 ? 1 : ''}:a~(b)~c`])
    }
    // tags of a file are formatting, in a heading as anywhere (CommonMark's raw HTML); one without its end is text
    expect(struck('# a <del>d</del> <strong>s</strong> b <del>\n')).toEqual(['1:a ~d~ s b <del>'])
    expect(struck('\\<del>d\\</del> <del a="1">e</del>\n')).toEqual([':<del>d</del> ~e~'])
  })
})

describe('a code span over a line that ends in a hard break', () => {
  test('is one code span, the line end a space after the spaces before it', () => {
    const read = (md: string) => markdownParas(md).map((q) => q.runs.map((r) => [r.text, r.set?.font ? 'code' : '']))
    // (CommonMark keeps the two spaces a hard break is written with: in code they are spaces of code)
    expect(read('code `a  \nb` end').flat()).toContainEqual(['a   b', 'code'])
    expect(read('code `a\\\nb` end').flat()).toContainEqual(['a\\ b', 'code'])
    expect(read('- `a  \n  b` end').flat().map((r) => r[0]).join('')).not.toContain('\n')
  })
})
