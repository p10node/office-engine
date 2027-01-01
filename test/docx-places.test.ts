/** Text outside the body's own paragraphs: found by the walker, and its comments listed (#286, #351) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, DocxMeta, Inline, Paragraph } from '../src/core/docx/types'
import { runsText, type RRun } from '../src/react/edit/rich'
import { docxBodyHtml, docxToHtml, docxToMarkdown, docxToText, type Around } from '../src/react/file/text'
import { eachParagraph, headerFooters, noteStories, type Notes, type Story } from '../src/react/docx/walk'
import { COMMENTED, placesDocx } from './docx-places-builder'
import { closeAll, open, zipOf } from './odt-check'

afterEach(closeAll)

async function places() {
  const d = await open(await placesDocx(), {}, 'a.docx')
  return d
}

/** the document, and the properties its view has of it (streamed once more for them) */
async function metaOf(src: Blob) {
  const d = await open(src, {}, 'a.docx')
  const again = await open(src, {}, 'a.docx')
  let meta: DocxMeta | null = null
  again.client.on('docx:meta', (m) => (meta = { ...meta!, ...m }))
  await again.client.call('docx.start')
  return { d, meta: meta! as DocxMeta }
}

test('every place with text is walked, in reading order', async () => {
  const d = await places()
  const seen: string[] = []
  eachParagraph(d.st.blocks, (p, s) => {
    const text = runsText(p.runs as RRun[]).replace(/\uFFFC/g, '').trim()
    if (text) seen.push(`${text}${s.box !== undefined ? ' (box)' : s.pa === undefined ? ' (nested)' : ''}`)
  })
  expect(seen).toEqual([
    'BODYWORD starts the body.',
    'A clause with a note and an endnote.',
    'Holds a box',
    'TEXTBOXWORD (box)',
    'BOXCELL (box)',
    'b2 (box)',
    'OUTERCELL',
    'NESTEDWORD (nested)',
    'N2 (nested)',
    'first item',
    'second',
    'LINKWORD and BOLDWORD',
    'GONEROW',
    'gone too',
    'LASTCELL',
    'x',
    'Page  of',
    'Body end.',
  ])
})

test('headers, footers and notes are stories of the document', async () => {
  const { d, meta } = await metaOf(await placesDocx())
  const words = (s: Story) => {
    const out: string[] = []
    eachParagraph(s.blocks, (p) => void out.push(runsText(p.runs as RRun[]).replace(/\uFFFC/g, '').trim()))
    return `${s.kind}: ${out.filter(Boolean).join(' / ')}`
  }
  const notes = (await d.client.call('docx.notes')) as Notes
  expect([...headerFooters(d.st.blocks, meta), ...noteStories(notes)].map(words)).toEqual([
    'header: HEADERWORD top / HEADERBOXWORD',
    'footer: FOOTERWORD bottom',
    'footnote: The FOOTNOTEWORD text.',
    'endnote: The ENDNOTEWORD text.',
  ])
})

test('every comment of the file has a place: nested table, header, footnote, text box', async () => {
  const { d, meta } = await metaOf(await placesDocx())
  const others = [...headerFooters(d.st.blocks, meta), ...noteStories((await d.client.call('docx.notes')) as Notes)]
  const list = (await d.client.call('comments.list')) as { id: string; text: string }[]
  const found = d.ed.commentPlaces(others)
  expect([...found.keys()].map((id) => list.find((c) => c.id === id)!.text)).toEqual(['body', 'text box', 'nested table', 'header', 'footnote'].map((w) => `On the ${w}`))
  expect([...found.values()].map((p) => [p.where, p.quote, p.pa])).toEqual([
    [undefined, 'BODYWORD', '0'],
    ['textbox', 'TEXTBOXWORD', '2'],
    [undefined, 'NESTEDWORD', '3.0'],
    ['header', 'HEADERWORD', ''],
    ['footnote', 'FOOTNOTEWORD', ''],
  ])
  expect(list.length).toBe(COMMENTED.length)
})

test('a thread outside the body resolved and edited, one in a nested table answered and deleted: saved as such', async () => {
  const d = await open(await placesDocx(), {}, 'a.docx')
  const list = (await d.client.call('comments.list')) as { id: string; text: string; done?: boolean; parent?: string }[]
  const on = (w: string) => list.find((c) => c.text === `On the ${w}`)!
  await d.client.call('comments.set', on('header').id, { ...on('header'), done: true } as never)
  await d.client.call('comments.set', on('footnote').id, { ...on('footnote'), text: 'Changed' } as never)
  await d.client.call('comments.set', 'AAAA0001', { id: 'AAAA0001', parent: on('nested table').id, author: { name: 'Z' }, time: '2026-11-07T09:00:00Z', text: 'Answer' } as never)
  const saved = await d.client.call('save')
  const again = await open(saved, {}, 'a.docx')
  const now = (await again.client.call('comments.list')) as typeof list
  expect(now.map((c) => [c.text, !!c.done, !!c.parent]).sort()).toEqual(
    [
      ['Answer', false, true],
      ['Changed', false, false],
      ['On the body', false, false],
      ['On the header', true, false],
      ['On the nested table', false, false],
      ['On the text box', false, false],
    ].sort(),
  )
  // the answer has its own marks next to those of its thread, in the table inside the table
  const xml = await (await zipOf(saved)).text('word/document.xml')
  expect(xml.match(/<w:commentReference w:id="(\d+)"\/>/g)!.length).toBe(4)
})

/** the body and what a download reads besides it */
async function download(extra = '') {
  const { d, meta } = await metaOf(await placesDocx(extra))
  const around: Around = { meta, notes: (await d.client.call('docx.notes')) as Notes }
  return { d, around }
}

test('plain text: headers before, footers after, the notes under a rule by their marks, a field its result', async () => {
  const { d, around } = await download()
  expect(docxToText(d.st.blocks, around)).toBe(
    'HEADERWORD top \nHEADERBOXWORD\n\nBODYWORD starts the body. \nA clause with a note[1] and an endnote[i].\nHolds a box \nTEXTBOXWORD\nBOXCELL\tb2\n' +
      'OUTERCELL NESTEDWORD N2\t(1) first item (2) second LINKWORD and BOLDWORD\nLASTCELL\tx\nPage 3 of 7\nBody end.\n\nFOOTERWORD bottom\n\n----------\n[1] The FOOTNOTEWORD text.\n[i] The ENDNOTEWORD text.\n',
  )
  // what is copied, and what a file is saved as, is the body: no header, no note, the mark as the page has it
  expect(docxToText(d.st.blocks)).toStartWith('BODYWORD starts the body. \nA clause with a note1 and an endnotei.\n')
  expect(docxToText(d.st.blocks)).not.toContain('WORD text')
  expect(docxToText(d.st.blocks)).toContain('Page 3 of 7')
  expect(docxBodyHtml(d.st.blocks)).toContain('<p>Page 3 of 7</p>')
})

test('Markdown: notes as footnotes, headers and footers once', async () => {
  const { d, around } = await download()
  const md = docxToMarkdown(d.st.blocks, undefined, { around })
  expect(md).toStartWith('HEADERWORD top\n\nHEADERBOXWORD\n\nBODYWORD starts the body.\n\nA clause with a note[^1] and an endnote[^e1].\n')
  expect(md).toEndWith('Page 3 of 7\n\nBody end.\n\nFOOTERWORD bottom\n\n[^1]: The FOOTNOTEWORD text.\n\n[^e1]: The ENDNOTEWORD text.\n')
  expect(docxToMarkdown(d.st.blocks)).not.toContain('[^')
  expect(docxToMarkdown(d.st.blocks)).toContain('Page 3 of 7')
})

test('a note in a table cell, one of several paragraphs, and one before a bracket', async () => {
  const text = (t: string): Inline => ({ t: 'text', text: t, s: {} })
  const ref = (id: string, shown: string): Inline => ({ t: 'ref', text: shown, s: { va: 'sup' }, note: ['foot', id] })
  const p = (...runs: Inline[]): Paragraph => ({ t: 'p', ps: {}, runs })
  const cell = (...blocks: Block[]) => ({ blocks, colSpan: 1, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0] as [number, number, number, number] })
  const blocks: Block[] = [{ t: 'tbl', cols: [100], rows: [{ cells: [cell(p(text('in a cell'), ref('2', '1')))] }] }, p(text('said!'), ref('5', '2'), text('(twice)'), ref('2', '1'))]
  const around: Around = { meta: null, notes: { foot: new Map([['2', [p(text(' one')), p(text('more of it'))]], ['5', [p(text('- not a list'))]]]), end: new Map() } }
  expect(docxToMarkdown(blocks, undefined, { around })).toBe('| in a cell[^1] |\n| --- |\n\nsaid\\![^2]\\(twice)[^1]\n\n[^1]: one\n\n    more of it\n\n[^2]: \\- not a list\n')
  expect(docxToText(blocks, around)).toBe('in a cell[1]\nsaid![2](twice)[1]\n\n----------\n[1] one\nmore of it\n[2] - not a list\n')
})

test('a header of several sections is written once, and a line of it that is only the page number not at all', async () => {
  const p = (...runs: Inline[]): Paragraph => ({ t: 'p', ps: {}, runs })
  const head: Block[] = [p({ t: 'text', text: 'Same head', s: {} }), p({ t: 'field', kind: 'PAGE', s: {}, result: '1' })]
  const meta = { page: { w: 612, h: 792, mt: 72, mr: 72, mb: 72, ml: 72, header: 36, footer: 36 }, sx: { hf: { header: 'b', firstHeader: 'c' } }, parts: new Map([['a', head], ['b', [...head]], ['c', [p({ t: 'text', text: 'First page only', s: {} })]]]) } as unknown as DocxMeta
  const blocks: Block[] = [p({ t: 'text', text: 'one', s: {} }), { t: 'sect', page: meta.page, kind: 'nextPage', sx: { hf: { header: 'a' } } }, p({ t: 'text', text: 'two', s: {} })]
  // (no section has "different first page": its header is on no page)
  expect(docxToText(blocks, { meta, notes: { foot: new Map(), end: new Map() } })).toBe('Same head\n\none\ntwo\n')
})

const para1 = (...runs: Inline[]): Paragraph => ({ t: 'p', ps: {}, runs })
const word = (t: string): Inline => ({ t: 'text', text: t, s: {} })
const noteRef = (id: string, more: { text?: string; own?: string } = {}): Inline => ({ t: 'ref', text: more.text ?? '1', s: { va: 'sup' }, note: ['foot', id], ...(more.own !== undefined ? { own: more.own } : {}) })
const feet = (...ids: string[]): Around => ({ meta: null, notes: { foot: new Map(ids.map((id) => [id, [para1(word(`Note ${id}.`))]])), end: new Map() } })

test('page fields of a footer are left out of the text and Markdown downloads with what stands beside them, not written with their cached numbers', () => {
  const field = (kind: 'PAGE' | 'NUMPAGES', result: string): Inline => ({ t: 'field', kind, s: {}, result })
  const foot = [para1(word('Page '), field('PAGE', '3'), word(' of '), field('NUMPAGES', '7')), para1(word('Report 7\tDraft\tPage '), field('PAGE', '3')), para1(word('Page '), field('PAGE', '3'), word('\t\tKept'))]
  const meta = { page: { w: 612, h: 792, mt: 72, mr: 72, mb: 72, ml: 72, header: 36, footer: 36 }, sx: { hf: { footer: 'f' } }, parts: new Map([['f', foot]]) } as unknown as DocxMeta
  const around: Around = { meta, notes: { foot: new Map(), end: new Map() } }
  expect(docxToText([para1(word('body'))], around)).toBe('body\n\nReport 7\tDraft\nKept\n')
  expect(docxToMarkdown([para1(word('body'))], undefined, { around })).toBe('body\n\nReport 7 Draft\n\nKept\n')
})

test('Markdown: a note marked in a code block has its reference after the block, and its text', () => {
  const code = (...runs: Inline[]): Paragraph => ({ ...para1(...runs), code: 'ts' })
  const md = docxToMarkdown([code(word('let a'), noteRef('1')), code(word('let b'))], undefined, { around: feet('1') })
  expect(md).toBe('```ts\nlet a\nlet b\n```\n\n[^1]\n\n[^1]: Note 1.\n')
})

test('Markdown: a note with a mark of its own is a numbered reference, without the mark', () => {
  const blocks = [para1(word('starred'), noteRef('1', { text: '', own: '*' }), word('* and on'))]
  expect(docxToMarkdown(blocks, undefined, { around: feet('1') })).toBe('starred[^1] and on\n\n[^1]: Note 1.\n')
  const symbol = [para1(word('crossed'), noteRef('1', { text: '', own: '' }), { t: 'ref', text: '†', s: {}, sym: { font: 'Symbol', char: 'F0B1' } } as Inline, word(' on'))]
  expect(docxToMarkdown(symbol, undefined, { around: feet('1') })).toBe('crossed[^1] on\n\n[^1]: Note 1.\n')
  // plain text keeps the document's mark
  expect(docxToText(blocks, feet('1'))).toStartWith('starred* and on\n')
})

describe('the notes of a web page', () => {
  const page = (blocks: Block[], around: Around) => /<body>\n(.*)\n<\/body>/s.exec(docxToHtml(blocks, { around }))![1]
  const listed = (id: string, mark: string, text: string, more = '') => `<div class="note" id="note-${id}"${more}><a href="#noteref-${id}">${mark} ↩</a><div>\n${text}\n</div></div>`

  test('a note called twice leads back to the first place; one called in a block of code is called after it', () => {
    const blocks: Block[] = [para1(word('one'), noteRef('1')), { ...para1(word('let a'), noteRef('7', { text: '2' })), code: 'ts' }, para1(word('two'), noteRef('1'), { ...noteRef('8', { text: '3' }), tc: { k: 'del' } } as Inline)]
    expect(page(blocks, feet('1', '7', '8'))).toBe(
      '<p>one<a href="#note-foot-1" id="noteref-foot-1"><sup>1</sup></a></p>\n<pre><code class="language-ts">let a</code></pre>\n<p><a href="#note-foot-2" id="noteref-foot-2"><sup>2</sup></a></p>\n<p>two<a href="#note-foot-1"><sup>1</sup></a></p>\n<hr>\n' +
        [listed('foot-1', '1', '<p>Note 1.</p>'), listed('foot-2', '2', '<p>Note 7.</p>')].join('\n'),
    )
    // (and a page without notes has nothing of them)
    expect(docxToHtml([para1(word('one'))], { around: feet('1') })).toBe(docxToHtml([para1(word('one'))]))
  })

  test('a mark of its own is the link, text or symbol', () => {
    const symbol = { t: 'ref', text: '†', s: {}, sym: { font: 'Symbol', char: 'F0B1' } } as Inline
    const html = page([para1(word('starred'), noteRef('1', { text: '', own: '<*' }), word('<* and on')), para1(word('crossed'), noteRef('2', { text: '', own: '' }), symbol, word(' on'))], feet('1', '2'))
    expect(html).toContain('<p>starred<a href="#note-foot-1" id="noteref-foot-1">&lt;*</a> and on</p>\n<p>crossed<a href="#note-foot-2" id="noteref-foot-2">†</a> on</p>')
    expect(html).toContain(listed('foot-1', '&lt;*', '<p>Note 1.</p>'))
  })

  test('a bookmark keeps its id, and stays with the text it is at', () => {
    const named = (text: string, bm: string): Paragraph => ({ ...para1(word(text)), bm: [bm] })
    const around = feet('1')
    around.notes.foot.set('1', [named('Note', 'in a note')])
    const html = page([para1(word('see'), noteRef('1')), named('Note foot 1', 'note-foot-1')], around)
    expect(html).toBe(`<p>see<a href="#note-foot-1_" id="noteref-foot-1_"><sup>1</sup></a></p>\n<p><a id="note-foot-1"></a>Note foot 1</p>\n<hr>\n${listed('foot-1_', '1', '<p><a id="in a note"></a>Note</p>')}`)
  })

  test('beside a note that runs right to left its mark is at the right', () => {
    const around = feet('1')
    around.notes.foot.set('1', [{ ...para1(word('הערה')), ps: { bidi: true } }])
    expect(page([para1(noteRef('1'))], around)).toEndWith(listed('foot-1', '1', '<p dir="rtl">הערה</p>', ' style="flex-direction:row-reverse"'))
  })

  test('a header of several sections is there once, without its page number and bookmarks', () => {
    const field: Inline = { t: 'field', kind: 'PAGE', s: {}, result: '3' }
    const head = (bm?: string): Block[] => [{ ...para1(word('Report 7\tPage '), field), ...(bm ? { bm: [bm] } : {}) }, para1(field)]
    const meta = { page: { w: 612, h: 792, mt: 72, mr: 72, mb: 72, ml: 72, header: 36, footer: 36 }, sx: { hf: { header: 'b' } }, parts: new Map([['a', head('_GoBack')], ['b', head()]]) } as unknown as DocxMeta
    const blocks: Block[] = [para1(word('one')), { t: 'sect', page: meta.page, kind: 'nextPage', sx: { hf: { header: 'a' } } }, para1(word('two'))]
    expect(page(blocks, { ...feet(), meta })).toBe('<header>\n<p>Report 7</p>\n</header>\n<p>one</p>\n<p>two</p>')
    // (a table for the page number alone is no empty table then)
    const cells = (...runs: Inline[][]): Block[] => [{ t: 'tbl', grid: [1, 1], rows: [{ cells: runs.map((r) => ({ colSpan: 1, rowSpan: 1, blocks: [para1(...r)] })) }] } as unknown as Block]
    const foot = (...runs: Inline[][]): Around => ({ ...feet(), meta: { ...meta, sx: { hf: { footer: 'c' } }, parts: new Map([['c', cells(...runs)]]) } as unknown as DocxMeta })
    const one = [para1(word('one'))]
    expect([page(one, foot([], [field])), docxToMarkdown(one, undefined, { around: foot([], [field]) }), docxToText(one, foot([], [field]))]).toEqual(['<p>one</p>', 'one\n', 'one\n'])
    expect(docxToMarkdown(one, undefined, { around: foot([word('Draft')], [field]) })).toContain('| Draft |')
  })
})
