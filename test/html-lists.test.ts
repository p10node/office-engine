/**
 * Lists of an HTML page with their levels, edited by the real editor and saved: the exact file, and that it reads as the
 * page showed it (#1361, #1403). What the page gives all its text is not written at a cell or a paragraph again (#1407,
 * #1410). Random pages: html-editor.test.ts
 */
import { expect, test } from 'bun:test'
import { saveHtml } from '../src/core/htmlcheck'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { docxBodyHtml, pictureData } from '../src/react/file/text'

async function open(src: string) {
  const client = await DocumentClient.open(new File([src], 'a.html'), { worker: false })
  const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b: any) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const editor = new DocxEditor(client, st, () => {}) as any
  const d = { client, st, editor, base: (await client.call('plain.source')) as string, sel: null as any }
  editor.input.sel = () => d.sel
  editor.input.restore = (s: any) => void (d.sel = s)
  return d
}
type D = Awaited<ReturnType<typeof open>>

const textOf = (p: any): string => p.runs.map((r: any) => r.text ?? '').join('')
/** the page as it shows: a line for each paragraph, with its level and its number or bullet; the cells of a table in it */
const shown = (blocks: any[]): string[] =>
  blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => ['|', ...shown(c.blocks)])) : [`${'  '.repeat(b.ilvl ?? 0)}${b.marker?.text ?? '-'} ${textOf(b)}`]))

/** a place in the paragraph that begins so, one in the paragraph after it, one in a cell, all from one to another */
const place = (pa: string, o = 0) => ({ a: { pa, o }, f: { pa, o } })
const index = (d: D, s: string) => d.st.blocks.findIndex((b: any) => b.t === 'p' && textOf(b).startsWith(s))
const at = (d: D, s: string, o = 0) => place(String(index(d, s)), o)
const next = (d: D, s: string) => place(String(index(d, s) + 1))
const span = (d: D, s: string, t: string) => ({ a: at(d, s).a, f: at(d, t, t.length).f })

type Edit = (d: D) => void
/** the button of the outline (`n` steps in, or out) over the paragraphs `s` to `t` */
const tab = (s: string, n = 1, t = s): Edit => (d) => { d.sel = span(d, s, t); d.editor.indent(n) }
const list = (kind: 'bullet' | 'number' | null, s: string, t = s): Edit => (d) => { d.sel = span(d, s, t); d.editor.setList(kind) }
const type = (where: (d: D) => any, text: string): Edit => (d) => opInsert(d.editor, (d.sel = where(d)), text)
const enter = (s: string): Edit => (d) => opEnter(d.editor, (d.sel = at(d, s, s.length)))
const table = (op: string, pa: string): Edit => (d) => { d.sel = place(pa, 1); d.editor.tableOp(op) }

async function edited(src: string, edits: Edit[]) {
  const d = await open(src)
  for (const e of edits) {
    e(d)
    // (what is pasted is asked for first, and gets its look with the answer)
    for (let i = 0, still = 0; i < 2000 && still < 5; i++, still = d.editor.busy ? 0 : still + 1) await new Promise((r) => setTimeout(r, 1))
  }
  const images = await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
  const { text, lost } = await saveHtml(d.base, d.st.blocks, (t) => docxBodyHtml([t], images, 'file'), images, (t) => d.client.call('text.reread', t, 'a.html') as Promise<any>)
  const again = shown((await d.client.call('text.reread', text, 'a.html')) as any[])
  const page = shown(d.st.blocks)
  d.client.destroy()
  return { text, lost, page, again }
}

/** without the line breaks and the indentation beside tags */
const tight = (s: string) => s.replace(/>\s+/g, '>').replace(/\s+</g, '<').trim()

const N = '<ol>\n<li>a</li>\n<li>b</li>\n<li>c</li>\n<li>d</li>\n</ol>\n'
const P = '<p>one</p>\n<p>two</p>\n<p>three</p>\n'
const F = `<ul>
  <li>Prepare
    <ul class="in">
      <li>Book</li>
      <li>Print
        <ol>
          <li>In color</li>
          <li>Black</li>
        </ol>
      </li>
    </ul>
  </li>
  <li>Send</li>
</ul>
`

/** the page, the edits, the file (given over several lines: to the letter) */
const CASES: [string, string, Edit[], string][] = [
  ['an item set in', N, [tab('b')],
    `<ol>
<li>a
<ol>
<li>b</li>
</ol>
</li>
<li>c</li>
<li>d</li>
</ol>
`],
  ['two items set in at once', N, [tab('b', 1, 'c')],
    '<ol><li>a<ol><li>b</li><li>c</li></ol></li><li>d</li></ol>'],
  ['one after the other', N, [tab('b'), tab('c')],
    '<ol><li>a<ol><li>b</li><li>c</li></ol></li><li>d</li></ol>'],
  ['set in twice: a list right in a list, no empty item', N, [tab('b'), tab('b')],
    '<ol><li>a<ol><ol><li>b</li></ol></ol></li><li>c</li><li>d</li></ol>'],
  ['the first item of all', N, [tab('a')],
    '<ol><ol><li>a</li></ol><li value="2">b</li><li>c</li><li>d</li></ol>'],
  ['an item goes into the list that is there', F, [tab('Send')],
    '<ul><li>Prepare<ul class="in"><li>Book</li><li>Print<ol><li>In color</li><li>Black</li></ol></li><li>Send</li></ul></li></ul>'],
  ['two levels down, of another kind than the list there', F, [tab('Send', 2)],
    `<ul>
  <li>Prepare
    <ul class="in">
      <li>Book</li>
      <li>Print
        <ol>
          <li>In color</li>
          <li>Black</li>
        </ol>
        <ul>
          <li>Send</li>
        </ul>
      </li>
    </ul>
  </li>
</ul>
`],
  ['an item set out takes those after it along', F, [tab('Book', -1)],
    '<ul><li>Prepare</li><li>Book<ul class="in"><li>Print<ol><li>In color</li><li>Black</li></ol></li></ul></li><li>Send</li></ul>'],
  ['an item with a list set out', F, [tab('Print', -1)],
    '<ul><li>Prepare<ul class="in"><li>Book</li></ul></li><li>Print<ol><ol><li>In color</li><li>Black</li></ol></ol></li><li>Send</li></ul>'],
  ['a numbered item set out', F, [tab('In color', -1)],
    '<ul><li>Prepare<ul class="in"><li>Book</li><li>Print</li></ul><ol><li>In color<ol><li>Black</li></ol></li></ol></li><li>Send</li></ul>'],
  ['the last one set out', F, [tab('Black', -1)],
    '<ul><li>Prepare<ul class="in"><li>Book</li><li>Print<ol><li>In color</li></ol></li></ul><ol start="2"><li>Black</li></ol></li><li>Send</li></ul>'],
  ['Enter in an item that has a list', F, [enter('Print')],
    '<ul><li>Prepare<ul class="in"><li>Book</li><li>Print</li><li><br><ol><li>In color</li><li>Black</li></ol></li></ul></li><li>Send</li></ul>'],
  ['a new item, set in', F, [enter('Book'), type((d) => next(d, 'Book'), 'new'), tab('new')],
    '<ul><li>Prepare<ul class="in"><li>Book<ul><li>new</li></ul></li><li>Print<ol><li>In color</li><li>Black</li></ol></li></ul></li><li>Send</li></ul>'],
  ['a new item, set out twice', F, [enter('Black'), type((d) => next(d, 'Black'), 'new'), tab('new', -1), tab('new', -1)],
    '<ul><li>Prepare<ul class="in"><li>Book</li><li>Print<ol><li>In color</li><li>Black</li></ol></li></ul></li></ul><ol start="2"><li>new</li></ol><ul><li>Send</li></ul>'],
  ['the item over a list deleted', F, [(d) => opDelete(d.editor, (d.sel = span(d, 'Print', 'Print'))), (d) => opBackspace(d.editor, (d.sel = next(d, 'Book'))), (d) => opBackspace(d.editor, (d.sel = next(d, 'Book')))],
    '<ul><li>Prepare<ul class="in"><li>Book<ol><li>In color</li><li>Black</li></ol></li></ul></li><li>Send</li></ul>'],
  ['all in one line', '<ul><li>a</li><li>b</li><li>c</li></ul>', [tab('b')],
    '<ul><li>a<ul><li>b</li></ul></li><li>c</li></ul>'],
  ['items without end tags', '<ul>\n<li>a\n<li>b\n<li>c\n</ul>\n', [tab('b')],
    '<ul><li>a<ul><li>b</li></ul></li><li>c</ul>'],
  ['a new list with levels', P, [list('number', 'one', 'three'), tab('two', 1, 'three')],
    '<ol><li>one<ol type="a"><li>two</li><li>three</li></ol></li></ol>'],
  ['a new list with three levels', P, [list('number', 'one', 'three'), tab('two', 1, 'three'), tab('three')],
    '<ol><li>one<ol type="a"><li>two<ol type="i"><li>three</li></ol></li></ol></li></ol>'],
  ['letters and Roman numbers', '<ol type="A">\n<li>a</li>\n<li>b\n<ol type="i">\n<li>x</li>\n<li>y</li>\n</ol>\n</li>\n<li>c</li>\n</ol>\n', [enter('x'), tab('c')],
    '<ol type="A"><li>a</li><li>b<ol type="i"><li>x</li><li><br></li><li>y</li></ol><ol><li>c</li></ol></li></ol>'],
  ['an item of a list in a list made a number', F, [list('number', 'Book')],
    `<ul>
  <li>Prepare</li>
</ul>
    <ol>
      <li>Book
    <ul class="in">
      <li>Print
        <ol>
          <li>In color</li>
          <li>Black</li>
        </ol>
      </li>
    </ul>
      </li>
    </ol>
<ul>
  <li>Send</li>
</ul>
`],
  ['an item in a list made a paragraph', F, [list(null, 'In color')],
    '<ul><li>Prepare<ul class="in"><li>Book</li><li>Print<p style="margin-left:36pt">In color</p><ol><li>Black</li></ol></li></ul></li><li>Send</li></ul>'],
  ['behind a table in an item', '<ul>\n<li>a<table><tr><td>\n<ol>\n<li>x</li>\n<li>y</li>\n</ol>\n</td></tr></table></li>\n<li>b</li>\n</ul>\n', [tab('b')],
    '<ul><li>a<table><tr><td><ol><li>x</li><li>y</li></ol></td></tr></table><ul><li>b</li></ul></li></ul>'],
  ['tags in capitals', '<HTML><BODY>\n<UL>\n<LI>a\n<LI>b\n<LI>c\n</UL>\n</BODY></HTML>\n', [tab('b')],
    '<HTML><BODY><UL><LI>a<UL><LI>b</LI></UL></LI><LI>c</UL></BODY></HTML>'],
  ['comments and scripts stay where they are', '<ul>\n<li>a</li>\n<!-- one -->\n<li>b</li>\n<!-- two --><script>x()</script>\n<li>c</li>\n</ul>\n', [tab('b')],
    '<ul><li>a<!-- one --><ul><li>b<!-- two --><script>x()</script></li></ul></li><li>c</li></ul>'],
  ['into another list', '<ul>\n<li>a</li>\n</ul>\n<ul class="k">\n<li>b</li>\n<li>c</li>\n</ul>\n', [tab('b')],
    '<ul><li>a<ul><li>b</li></ul></li></ul><ul class="k"><li>c</li></ul>'],
  ['a list right in a list', '<ul>\n<li>a</li>\n<ul>\n<li>b</li>\n</ul>\n<li>c</li>\n</ul>\n', [tab('c')],
    '<ul><li>a<ul><li>b</li><li>c</li></ul></li></ul>'],
  ['items of paragraphs', '<ul>\n<li><p>a</p><p>more</p></li>\n<li><p>b</p></li>\n</ul>\n', [tab('b')],
    '<ul><li><p>a</p><p>more</p><ul><li><p>b</p></li></ul></li></ul>'],
  // #1403: a list made beside another
  ['a numbered list made right after one that counts for itself', '<ol>\n<li>a</li>\n<li>b</li>\n</ol>\n<p>Next</p>\n<p>end</p>\n', [list('number', 'Next')],
    '<ol><li>a</li><li>b</li></ol><ol><li>Next</li></ol><p>end</p>'],
  ['a numbered list made right before one', '<p>Next</p>\n<ol>\n<li>a</li>\n<li>b</li>\n</ol>\n<p>end</p>\n', [list('number', 'Next')],
    '<ol><li>Next</li></ol><ol><li>a</li><li>b</li></ol><p>end</p>'],
  ['bullets go on in the list beside them', '<ul>\n<li>a</li>\n<li>b</li>\n</ul>\n<p>Next</p>\n<p>end</p>\n', [list('bullet', 'Next')],
    '<ul><li>a</li><li>b</li><li>Next</li></ul><p>end</p>'],
  // a list whose numbers are of another kind than the page gives the item is not gone on with
  ['set in beside letters', '<ol>\n<li>a\n<ol type="a">\n<li>x</li>\n</ol>\n</li>\n<li>b</li>\n</ol>\n', [tab('b')],
    '<ol><li>a<ol type="a"><li>x</li></ol><ol><li>b</li></ol></li></ol>'],
  ['a list of Roman numbers set in', '<ol>\n<li>a</li>\n</ol>\n<ol style="list-style-type:upper-roman">\n<li>x</li>\n<li>y</li>\n</ol>\n', [tab('x', 1, 'y')],
    '<ol><li>a<ol><li>x</li><li>y</li></ol></li></ol>'],
]

test.each(CASES)('levels: %s', async (_, src, edits, file) => {
  const plain = await edited(src, [])
  expect([plain.text, plain.lost]).toEqual([src, []])
  const { text, lost, page, again } = await edited(src, edits)
  expect(file.includes('\n') ? text : tight(text)).toBe(file)
  expect(lost).toEqual([])
  expect(again).toEqual(page)
})

const BODY = '<html><head><title>x</title></head>\n<body style="font-family:Arial, sans-serif;color:#333333;font-size:12pt;background:#eeeeee">\n'
const PAGE = `${BODY}<p>Prices from January.</p>
<table>
<tr><td>Chair</td><td>45.00</td></tr>
<tr><td>Desk</td><td>120.00</td></tr>
</table>
<h2>Head</h2>
<p>end</p>
</body></html>
`
const paste = (pa: string, html: string): Edit => (d) => void d.editor.pasteRich((d.sel = place(pa)), { getData: (t: string) => (t === 'text/html' ? html : 'w'), types: ['text/html', 'text/plain'], files: [], items: [] })
/** what is another in the file than it was */
const LOOKS: [string, Edit[], string, string][] = [
  ['a row', [table('rowBelow', '1.1.1.0'), type(() => place('1.2.0.0'), 'Table')], '120.00</td></tr>\n', '120.00</td></tr>\n<tr><td>Table</td><td></td></tr>\n'],
  ['a column', [table('colRight', '1.1.1.0'), type(() => place('1.1.2.0'), 'new')], '45.00</td></tr>\n<tr><td>Desk</td><td>120.00</td></tr>', '45.00</td><td></td></tr>\n<tr><td>Desk</td><td>120.00</td><td>new</td></tr>'],
  ['a paragraph', [enter('end'), type((d) => next(d, 'end'), 'new')], '<p>end</p>\n', '<p>end</p>\n<p>new</p>\n'],
  ['a heading made a paragraph', [(d) => { d.sel = span(d, 'Head', 'Head'); d.editor.setPara({ style: 'Normal' }) }], '<h2>Head</h2>', '<p>Head</p>'],
  ['a paragraph made a heading', [(d) => { d.sel = span(d, 'end', 'end'); d.editor.setPara({ style: 'Heading2' }) }], '<p>end</p>', '<h2>end</h2>'],
  ['a table pasted', [paste('3', '<table><tr><td>t</td><td>u</td></tr></table>')], '<p>end</p>', '<table>\n<tr><td>t</td><td>u</td></tr>\n</table>\n<p>end</p>'],
]
test.each(LOOKS)('the look of the page is not said again: %s', async (_, edits, was, is) => {
  const { text, lost } = await edited(PAGE, edits)
  expect(PAGE).toContain(was)
  expect(text).toBe(PAGE.replace(was, is))
  expect(lost).toEqual([])
})

test('a cell with a color of its own gives it to what is typed in it and in a row or column put in beside it, on a page with a background too', async () => {
  const cells = ['style="background:#1b6e4f;color:#ffffff"', 'style="background:#ffffff;color:#000000"', 'bgcolor="navy"', 'style="color:#cc0000"', '']
  for (const page of ['background:#f4f4f4', 'background:#121212;color:#eeeeee', 'color:#333333;font-size:20px', ''])
    for (const cell of cells) {
      const row = (a: string, b: string) => `<tr><td ${cell}>${a}</td><td ${cell}>${b}</td></tr>`
      const src = `<body style="${page}">\n<p>one</p>\n<table>\n${row('Desk', '')}\n</table>\n</body>\n`
      const told = [page, cell]
      const file = async (edits: Edit[]) => ((r) => [...told, r.text, r.lost])(await edited(src, edits))
      expect(await file([type(() => place('1.0.1.0'), 'new')])).toEqual([...told, src.replace('></td>', '>new</td>'), []])
      expect(await file([type(() => place('1.0.0.0', 2), 'new')])).toEqual([...told, src.replace('Desk', 'Denewsk'), []])
      const td = cell ? `<td ${cell}>` : '<td>'
      expect(await file([table('rowBelow', '1.0.0.0'), type(() => place('1.1.0.0'), 'new')])).toEqual([...told, src.replace('</tr>\n', `</tr>\n<tr>${td}new</td>${td}</td></tr>\n`), []])
      expect(await file([table('colRight', '1.0.1.0'), type(() => place('1.0.2.0'), 'new')])).toEqual([...told, src.replace('</tr>\n', `${td}new</td></tr>\n`), []])
    }
})

test('what a table gives its text is not said at a paragraph or a cell of it (#1410)', async () => {
  const src = '<p>Prices from January.</p>\n<table style="color:#0066cc;background:#eeeeee">\n<tr><td>Colors of the table</td></tr>\n</table>\n'
  expect((await edited(src, [type((d) => at(d, 'Prices', 19), ' on')])).text).toBe(src.replace('January', 'January on'))
  expect((await edited(src, [type(() => place('1.0.0.0', 6), ' all')])).text).toBe(src.replace('Colors', 'Colors all'))
})

test('text with a background of its own shows it on a page that has one, and is not said to be lost', async () => {
  for (const [page, own] of [['black', 'tomato'], ['#000000', '#ffe4b5'], ['#ffe4b5', 'yellow'], ['navy', 'white']]) {
    const src = `<body style="background:${page}">\n<p>one</p>\n<p><b style="background:${own}">aa </b>bb</p>\n</body>\n`
    const back = (d: D) => d.st.blocks[1].runs.map((r: any) => r.s.hl ?? r.s.shd)
    let was: (string | undefined)[] = []
    const same = await edited(src, [(d) => void (was = back(d))])
    expect([page, same.text, same.lost]).toEqual([page, src, []])
    expect(was[0]).toBe({ tomato: '#ff6347', yellow: '#ffff00', white: '#ffffff' }[own] ?? own)
    expect(await edited(src, [type((d) => at(d, 'aa', 2), 'x')])).toMatchObject({ text: src.replace('aa', 'aax'), lost: [] })
  }
})

test('a list that begins with a deeper one still begins at its own number', async () => {
  const { page } = await edited('<ol start="4"><ol><li>x</li></ol><li>y</li><li>z</li></ol>\n<ol start="7"></ol>\n<ol><li>a</li></ol>\n', [])
  expect(page).toEqual(['  1. x', '4. y', '5. z', '1. a'])
})

test('a list deeper than the document can show stays as deep as it is, beside what is edited', async () => {
  const deep = (i: number): string => `<ul>\n<li>level${i}${i < 12 ? `\n${deep(i + 1)}` : ''}</li>\n</ul>`
  const more = await edited(`<ul>\n<li>one</li>\n</ul>\n${deep(1)}\n`, [enter('one'), type((d) => next(d, 'one'), 'new')])
  expect(more.text).toContain(deep(1))
  expect(more.lost).toEqual([])
  const own = await edited(`${deep(1)}\n`, [enter('level1'), type((d) => next(d, 'level1'), 'new')])
  expect(own.text).toContain(deep(3))
})

test('a list with a class whose items were all set out of it goes, and nothing is said to be lost', async () => {
  const { text, lost } = await edited('<ul>\n<li>a\n<ul class="x">\n<li>b</li>\n</ul>\n</li>\n<li>c</li>\n</ul>\n', [tab('b', -1)])
  expect([text, lost]).toEqual(['<ul>\n<li>a</li>\n<li>b</li>\n<li>c</li>\n</ul>\n', []])
})

for (const parent of ['menu', 'div', '']) {
  test(`Enter between list items in ${parent || 'the document'} without a ul or ol (#1947)`, async () => {
    const items = '<li>Copy</li><li>Paste</li>'
    const src = '<p>Intro</p>' + (parent ? `<${parent}>${items}</${parent}>` : items)
    const { text, lost, page, again } = await edited(src, [enter('Copy'), type((d) => next(d, 'Copy'), 'new')])
    expect(tight(text)).toBe(src.replace('<li>Paste', '<li>new</li><li>Paste'))
    expect(again).toEqual(page)
    expect(lost).toHaveLength(0)
  })
}

test('bulleted list on a heading is written as <ul><li><h2>…</h2></li></ul> and read back (#1946)', async () => {
  const { text, lost, page, again } = await edited('<h2>Prices</h2>\n<p>Text</p>\n', [list('bullet', 'Prices')])
  expect(tight(text)).toBe('<ul><li><h2>Prices</h2></li></ul><p>Text</p>')
  expect(again).toEqual(page)
  expect(lost).toHaveLength(0)
})

test('reading <ul><li><h2>Prices</h2></li></ul> opens as one bulleted heading (#1946)', async () => {
  const { text, lost, page, again } = await edited('<ul><li><h2>Prices</h2></li></ul>\n<p>Text</p>\n', [type((d) => at(d, 'Text', 4), '!')])
  expect(page).toEqual(['• Prices', '- Text!'])
  expect(tight(text)).toBe('<ul><li><h2>Prices</h2></li></ul><p>Text!</p>')
  expect(again).toEqual(page)
  expect(lost).toHaveLength(0)
})
