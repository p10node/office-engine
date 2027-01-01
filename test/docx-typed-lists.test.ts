/** `1. `, `- ` and `* ` typed at the start of a paragraph make it an item of a list (#346) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { saveMarkdown } from '../src/core/markdown/save'
import { mergeSource } from '../src/core/plainmerge'
import { typedList } from '../src/react/docx/autoformat'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import { opEnter, opInsert, ordered } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, item, listParts, para, table, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load } from './docx-table-harness'

const open: { close: () => void }[] = []
afterEach(() => open.splice(0).forEach((x) => x.close()))

/** each paragraph, with `[1.]` or `•` before the text of an item */
const shown = (blocks: Block[]): string[] =>
  blocks.flatMap((b) => {
    if (b.t === 'tbl') return b.rows.flatMap((r) => r.cells.flatMap((c) => shown(c.blocks)))
    if (b.t !== 'p') return []
    return [(!b.marker ? '' : b.marker.num && b.marker.num.fmt !== 'bullet' ? `[${b.marker.text.trim()}] ` : '• ') + runsText(b.runs as RRun[])]
  })
/** `text` typed at the caret as the page does it: a character at a time */
function typeIn(ed: DocxEditor, sel: Sel, text: string) {
  let at = (ed.input.lastSel = sel)
  ed.input.sel = () => at
  for (const c of text) {
    if (c === '\n') opEnter(ed, at)
    else opInsert(ed, at, c)
    ed.onTyped(ordered(ed, at)[0], c, c === '\n')
    at = ed.input.caret ?? at
  }
}
async function editor(src: Blob) {
  const d = await load(src)
  open.push(d)
  return { ...d, type: (pa: string, text: string, o = 0) => typeIn(d.ed, caret(pa, o), text), doc: () => shown(d.blocks) }
}
const docx = async (body: string, parts: DocxParts = {}) => editor(await bareDocx(body, parts))
const NUMBERS = listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>')

test('what begins a list', () => {
  for (const [text, want] of [['1. ', 'number'], ['- ', 'bullet'], ['* ', 'bullet'], ['2. ', undefined], ['1.', undefined], ['1) ', undefined], [' - ', undefined], ['-', undefined], ['-- ', undefined], ['11. ', undefined], ['a - ', undefined], ['1. x ', undefined]] as const)
    expect([text, typedList(text)]).toEqual([text, want])
})

for (const [typed, want] of [
  ['1. ', ['[1.] one', '[2.] two', 'last']],
  ['- ', ['• one', '• two', 'last']],
  ['* ', ['• one', '• two', 'last']],
] as const)
  test(`"${typed}" makes the paragraph an item, Enter goes on with the list; the file has it`, async () => {
    const d = await docx(para('') + para('last'))
    d.type('0', `${typed}one\ntwo`)
    await d.settle()
    expect(d.doc()).toEqual([...want])
    const again = await editor(await d.save())
    expect(again.doc()).toEqual([...want])
  })

test('one Undo gives the text back, and it stays text when typing goes on; Redo makes the item again', async () => {
  const d = await docx(para('') + para('last'))
  d.type('0', '- ')
  await d.settle()
  expect(d.doc()).toEqual(['• ', 'last'])
  d.ed.undo()
  await d.settle()
  expect(d.doc()).toEqual(['- ', 'last'])
  d.ed.redo()
  await d.settle()
  expect(d.doc()).toEqual(['• ', 'last'])
  d.ed.undo()
  d.type('0', 'a - b 1. c ', 2)
  await d.settle()
  expect(d.doc()).toEqual(['- a - b 1. c ', 'last'])
  while (d.ed.canUndo) d.ed.undo()
  await d.settle()
  expect(d.doc()).toEqual(['', 'last'])
})

test('before text that is there; its look stays', async () => {
  const d = await docx('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t xml:space="preserve"> plain</w:t></w:r></w:p>')
  d.type('0', '* ')
  await d.settle()
  expect(d.doc()).toEqual(['• bold plain'])
  expect(d.blocks[0].t === 'p' && d.blocks[0].runs.map((r) => r.t === 'text' && [r.text, !!r.s.b])).toEqual([['bold', true], [' plain', false]])
})

test('"1. " starts at 1 beside the lists the document has, and those keep their numbers, however long it gets', async () => {
  const old = item('a') + item('b') + para('') + item('c') + item('d') + para('')
  for (const [typed, got] of [['1. x', ['[1.] x']], ['1. x\ny', ['[1.] x', '[2.] y']], ['1. x\ny\nz', ['[1.] x', '[2.] y', '[3.] z']], ['- x', ['• x']]] as const) {
    const d = await docx(old, NUMBERS)
    expect(d.doc()).toEqual(['[1.] a', '[2.] b', '', '[3.] c', '[4.] d', ''])
    d.type('2', typed)
    await d.settle()
    const want = ['[1.] a', '[2.] b', ...got, '[3.] c', '[4.] d', '']
    expect(d.doc()).toEqual(want)
    // (another one behind them, and one in front of all)
    d.type(String(want.length - 1), '1. e')
    d.type('0', '- ')
    await d.settle()
    want.splice(0, 1, '[1.] - a')
    want.splice(-1, 1, '[1.] e')
    expect(d.doc()).toEqual(want)
    expect((await editor(await d.save())).doc()).toEqual(want)
  }
  const d = await docx(para('Title') + item('a') + item('b'), NUMBERS)
  d.type('0', '1. ')
  await d.settle()
  expect(d.doc()).toEqual(['[1.] Title', '[1.] a', '[2.] b'])
})

test('it stays text in an item, a heading, code, while changes are tracked, and with the option off; a table cell takes it', async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
  const mono = '<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr><w:t>x</w:t></w:r></w:p>'
  const d = await docx(item('i') + para('h', '<w:pStyle w:val="Heading1"/>') + mono + table([['']]) + para('t') + para('o'), { ...NUMBERS, styles })
  d.type('0', '- ')
  d.type('1', '1. ')
  d.type('2', '- ', 0)
  d.type('3.0.0.0', '- cell')
  d.ed.setTracking(true)
  d.type('4', '- ')
  d.ed.setTracking(false)
  d.ed.autoFormat = { links: true, lists: false, typography: true }
  d.type('5', '1. ')
  await d.settle()
  expect(d.doc()).toEqual(['[1.] - i', '1. h', '- x', '• cell', '- t', '1. o'])
})

test('a tab, a line break or Enter after it leaves it as it is', async () => {
  const d = await docx(para('') + para(''))
  d.type('0', '-\nx')
  d.type('2', '1.')
  opInsert(d.ed, caret('2', 2), '\n', { label: 'linebreak' })
  await d.settle()
  expect(d.doc()).toEqual(['-', 'x', '1.\n'])
})

describe('text files', () => {
  test('Markdown: a typed list is a list of the file, a table cell keeps its text', async () => {
    const text = 'one\n\n1. a\n2. b\n\ntwo\n\nthree\n\n| h |\n| - |\n| c |\n'
    const d = await editor(new File([text], 'a.md'))
    expect(d.doc()).toEqual(['one', '[1.] a', '[2.] b', 'two', 'three', 'h', 'c'])
    d.type('0', '- ')
    d.type('3', '1. ')
    d.type('5.1.0.0', '- ')
    await d.settle()
    expect(d.doc()).toEqual(['• one', '[1.] a', '[2.] b', '[1.] two', 'three', 'h', '- c'])
    const out = saveMarkdown(text, d.blocks)
    expect(out.lost).toEqual([])
    const again = await editor(new File([out.text], 'a.md'))
    expect(again.doc()).toEqual(['• one', '[1.] a', '[2.] b', '[1.] two', 'three', 'h', '- c'])
  })

  test('HTML: it is a list of the page', async () => {
    const text = '<p>one</p>\n<p>two</p>\n<p><code>code</code></p>\n<pre>a: 1\nb: 2</pre>\n'
    const d = await editor(new File([text], 'a.html'))
    d.type('0', '1. ')
    d.type('1', '- ')
    d.type('2', '- ')
    // (as a list its two lines would be one)
    d.type('3', '- ')
    await d.settle()
    const out = mergeSource(text, d.blocks, () => '', new Map())
    expect(out.lost).toEqual([])
    expect((await editor(new File([out.text], 'a.html'))).doc()).toEqual(['[1.] one', '• two', '- code', '- a: 1\nb: 2'])
    expect(out.text).toContain('<pre>- a: 1\nb: 2</pre>')
  })
})

test('in a room: each begins a list, and one types in the paragraph the other makes an item', async () => {
  const { a, b, shows } = await docxRoom(para('') + para('mid') + para(''), shown)
  typeIn(a.ed, caret('0'), '1. a')
  await shows()
  typeIn(b.ed, caret('2'), '1. b')
  typeIn(b.ed, caret('1', 3), 'dle')
  typeIn(a.ed, caret('1'), '- ')
  expect(await shows()).toEqual(['[1.] a', '• middle', '[1.] b'])
})

for (const [typed, mark, at] of [['1. ', '[1.] ', 3], ['- ', '• ', 0], ['* ', '• ', 1]] as const)
  test(`in a room: Undo of "${typed}" takes the item back too when another one typed in its text since; Redo makes it again`, async () => {
    const { a, b, shows } = await docxRoom(para('mid') + para('last'), shown)
    typeIn(a.ed, caret('0'), typed)
    await shows()
    typeIn(b.ed, caret('0', at), 'zz')
    const both = `${'mid'.slice(0, at)}zz${'mid'.slice(at)}`
    expect(await shows()).toEqual([mark + both, 'last'])
    a.ed.undo()
    expect(await shows()).toEqual([at ? typed + both : `zz${typed}mid`, 'last'])
    a.ed.redo()
    expect(await shows()).toEqual([mark + both, 'last'])
  })

test('in a room: Undo leaves the alignment another one gave the paragraph since', async () => {
  const { a, b, shows } = await docxRoom(para('mid') + para('last'), (blocks) => blocks.map((x) => (x.t === 'p' ? [x.ps.align ?? '', ...shown([x])] : [])))
  typeIn(a.ed, caret('0'), '1. ')
  await shows()
  b.ed.setPara({ align: 'center' }, {}, caret('0'))
  typeIn(b.ed, caret('0', 3), 'zz')
  expect(await shows()).toEqual([['center', '[1.] midzz'], ['', 'last']])
  a.ed.undo()
  expect(await shows()).toEqual([['center', '1. midzz'], ['', 'last']])
})
