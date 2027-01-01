/**
 * HTML whose tags are out of place, as old pages, mails and programs write it: it is read as browsers read it (HTML
 * Standard, 13.2.6), so that nothing they show is missing here or stands elsewhere. So is what the source says in
 * another order than it is shown, or not at all: the parts of a table, the marks of a quotation. Each expected reading
 * is what Chromium shows.
 */
import { describe, expect, test } from 'bun:test'
import { htmlToSheets } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { mergeSource } from '../src/core/plainmerge'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { docxBodyHtml } from '../src/react/file/text'
import { bareDocx } from './docx-builder'

const textOf = (p: any): string => p.runs.map((r: any) => r.text ?? '').join('').replace(/[^\S\n]+/g, ' ').trim()
/** a document as one line: the texts of its paragraphs, a table as `[a | b // c | d]` (but the thin empty line that parts two tables) */
const look = (blocks: any[]): string =>
  blocks.flatMap((b) => (b.t === 'p' ? (b.ps.line === 6 && !textOf(b) ? [] : [textOf(b)]) : [`[${b.rows.map((r: any) => r.cells.map((c: any) => look(c.blocks)).join(' | ')).join(' // ')}]`])).join(' ¶ ')

async function open(src: string | Blob, name = 'a.html') {
  const client = await DocumentClient.open(new File([src], name), { worker: false })
  const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b: any) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  return { client, st, blocks: st.blocks as any[] }
}
async function read(src: string, name?: string): Promise<string> {
  const d = await open(src, name)
  d.client.destroy()
  return look(d.blocks)
}

const TABLES: [why: string, src: string, reads: string][] = [
  ['cells in no row', '<table><td>a</td><td>b</td></table>', '[a | b]'],
  ['cells right in a <tbody>, a row after them', '<table><tbody><td>a<td>b<tr><td>c<td>d</table>', '[a | b // c | d]'],
  ['cells behind the end of their row', '<table><tr><td>a</td></tr><td>b</td></tr><tr><td>c</td></tr></table>', '[a // b // c]'],
  ['a form around the rows', '<table><form action="x"><tr><td>a</td></tr><tr><td>b</td></tr></form></table>', '[a // b]'],
  ['a form around the cells', '<table><tr><form><td>a</td><td>b</td></form></tr></table>', '[a | b]'],
  ['a form around the cells of a table in a cell', '<table><tr><td>x<table><tr><form><td>a</td><td>b</td></form></tr></table></td></tr></table>', '[x ¶ a b]'],
  ['a form in a paragraph between the rows', '<table><p>a<form>b</p><tr><td>c</td></tr></table>', 'a ¶ b ¶ [c]'],
  ['the columns of a file of XHTML, which LibreOffice writes', '<table><colgroup/><tr><td>a</td></tr></table>', '[a]'],
  ['the foot behind a row whose end may be left out', '<table><tr><td>a</td><tfoot><tr><td>b</td></tr></tfoot></table>', '[a // b]'],
  ['a caption without its end', '<table><caption>c<tr><td>a</td></tr></table>', 'c ¶ [a]'],
  ['text before, between and behind the rows', '<p>x</p><table>one<tr><td>a</td></tr> two<tr><td>b</td></tr> three</table><p>y</p>', 'x ¶ one two three ¶ [a // b] ¶ y'],
  ['a paragraph between two cells', '<table><tr><td>a</td><p>one</p><td>b</td></tr></table>', 'one ¶ [a | b]'],
  ['text that goes on the line before the table', 'Hello <table><tr><td>a</td></tr><b>Ann</b></table>', 'Hello Ann ¶ [a]'],
  ['a table right in a table', '<table><tr><td>a</td></tr><table><tr><td>b</td></tr></table>', '[a] ¶ [b]'],
  ['text in a table in a cell', '<table><tr><td>x<table>one<tr><td>a</td></tr></table></td><td>b</td></tr></table>', '[xone ¶ a | b]'],
  ['a table behind a paragraph that has no end', '<p>x<table>one<td>a</table>y', 'x ¶ one ¶ [a] ¶ y'],
  ['every end left out that may be', '<table><caption>c</caption><colgroup><col><thead><tr><th>h<tbody><tr><td>a<td>b<tr><td>c<tfoot><tr><td>d</table>', 'c ¶ [h |  // a | b // c |  // d | ]'],
]

const ENDS: [why: string, src: string, reads: string][] = [
  ['</div> in a cell', '<div align="right"><table><tr><td>a</div>b</td><td>c</td></tr></table>d</div>e', '[ab | c] ¶ d ¶ e'],
  ['</center> in a cell', '<center><table><tr><td>a</center></td><td>b</td></tr></table>c</center>d', '[a | b] ¶ c ¶ d'],
  ['</font>, </span> and </b> in a cell', '<font><span><b><table><tr><td>a</font></span></b></td><td>b</td></tr></table>c</b></span></font>', '[a | b] ¶ c'],
  ['</li> in a cell', '<ul><li>a<table><tr><td>b</li></td><td>c</td></tr></table></ul>', 'a ¶ [b | c]'],
  ['</tr> in the caption of a table in a cell', '<table><tr><td><table><caption>c</tr></caption><tr><td>a</table></td><td>b</td></tr></table>', '[c ¶ a | b]'],
  ['</body> and </html> in a cell', '<html><body><table><tr><td>a</body></html></td><td>b</td></tr></table></body></html>', '[a | b]'],
  ['</tbody> of a <tbody> that is not written, and text behind it', '<table><tr><td>a</td></tbody>one<tr><td>b</td></tr></table>', 'one ¶ [a // b]'],
  ['</h2> in an <h1>', '<h1>Title</h2>text', 'Title ¶ text'],
  ['</div> in a cell of no table', '<div><td>a</div>b</td>', 'a ¶ b'],
]

const LINES: [why: string, src: string, reads: string][] = [
  ['</br>', 'a</br>b<br/>c', 'a\nb\nc'],
  ['</p> with no <p>', 'a</p>b', 'a ¶ b'],
  ['</p> behind the end of its paragraph', '<p>a<div>b</div>c</p>d', 'a ¶ b ¶ c ¶ d'],
  ['</p> in an element of the line', '<font color="red">a</p>b</font> c</p></font>d', 'a ¶ b c ¶ d'],
  ['</p> and a line break', 'a</p><br>b<br></p>c', 'a ¶ b ¶ c'],
  ['</p> between the rows of a table', 'a<table></p>b<tr><td>c</td></tr></table>', 'a ¶ b ¶ [c]'],
]

const PARTS: [why: string, src: string, reads: string][] = [
  ['a foot written before the rows', '<table><thead><tr><th>H</th></tr></thead><tfoot><tr><td>F</td></tr></tfoot><tbody><tr><td>a</td></tr></tbody></table>', '[H // a // F]'],
  ['a head behind the rows', '<table><tr><td>a</td></tr><thead><tr><th>H</th></tr></thead></table>', '[H // a]'],
  ['two feet and two heads: the first of each is moved', '<table><tfoot><tr><td>1<tfoot><tr><td>2<thead><tr><td>3<thead><tr><td>4<tbody><tr><td>5</table>', '[3 // 2 // 4 // 5 // 1]'],
  ['a foot before the rows of a table in a cell', '<table><tr><td>x<table><tfoot><tr><td>F<tbody><tr><td>a</table></td></tr></table>', '[x ¶ a ¶ F]'],
  ['a cell that asks for more rows than its part has', '<table><thead><tr><th rowspan=2>H<th>I<tbody><tr><td>a<td>b</table>', '[H | I // a | b]'],
  ['rows in no part, before a head and behind it, are two parts', '<table><tr><td rowspan=3>a<td>b<thead><tr><td>1<td>2</thead><tr><td>c<td>d</table>', '[1 | 2 // a | b // c | d]'],
  ['and so are those before columns and behind them', '<table><tr><td rowspan=3>a<td>b<col><tr><td rowspan=2>c<td>d<tr><td>e</table>', '[a | b // c | d // e]'],
  ['a row that begins with a block, in a table in a cell', '<table><tr><td>x<table><tr><td><p>a</p></td></tr><tr><td></td><td><p>b</p></td></tr></table>y</td></tr></table>', '[x ¶ a ¶ b ¶ y]'],
  ['such rows as programs write them, a tag on a line', '<table><tr><td>x<table>\n <tr>\n  <td>\n   <p>a</p>\n  </td>\n  <td>\n   <p>b</p>\n  </td>\n </tr>\n <tr>\n  <td>\n   <p>c</p>\n  </td>\n </tr>\n</table></td></tr></table>', '[x ¶ a ¶ b ¶ c]'],
]

const CHARACTERS: [why: string, src: string, reads: string][] = [
  ['a name without its ";" before a letter or a digit', '<p>&copy2024 a&nbspb &ltb&gt &notit; &notin; &AMPx &copyright</p>', '©2024 a b <b> ¬it; ∉ &x ©right'],
  ['a number of Windows-1252', '<p>&#147;q&#148; &#150; &#x80;</p>', '“q” – €'],
]

const QUOTES: [why: string, src: string, reads: string][] = [
  ['in a quotation, and one inside it', '<p>He said <q>a <q>b</q> c</q>.</p>', 'He said “a ‘b’ c”.'],
  ['by the language of the text around it', '<div lang="de"><p>Er sagt <q lang="en">a <q>b</q></q></p></div>', 'Er sagt „a ‘b’“'],
  ['as a style sheet says', "<style>q{quotes:'<' '>'} .n{quotes:none}</style><p><q>a</q> <q class=n>b</q></p>", '<a> b'],
  ['as a style sheet says of what is before and after', "<style>q:before{content:'* '}q::after{content:none}</style><p><q>a</q> b</p>", '* a b'],
  ['behind one that shows no end', '<style>.o:after{content:none}</style><p><q class=o>a</q> <q>b</q></p>', '“a ‘b’'],
  ['in a cell', '<table><tr><td><q>a</q><td>b</table>', '[“a” | b]'],
  ['without its end', '<p>a <q>b<p>c', 'a “b” ¶ c'],
  ['around nothing', '<p>a <q></q> b</p>', 'a “” b'],
]

const SOUND: [why: string, src: string, reads: string][] = [
  ['what may be between the rows', '<table>\n<!-- c --><style>b{}</style><script>x</script><input type=hidden name=n><template><tr><td>t</template>\n<col><tr>\n<td>a</td>\n</tr>\n</table>\n', '[a]'],
  ['the ends of cells, rows and parts left out', '<table><caption>c</caption><thead><tr><th>h<tbody><tr><td>a<td>b<tr><td>c<tfoot><tr><td>d</table>', 'c ¶ [h |  // a | b // c |  // d | ]'],
  ['a form in a cell, and one around a table', '<form><table><tr><td><form>a</form></td></tr></table></form>', '[a]'],
  ['</p> where the line is at its end', '<p><ul><li>a</p></li><li>b</li></ul></p><p>c</p></p>d</p>', 'a ¶ b ¶ c ¶ d'],
  ['</p> at the end of a cell', '<table><tr><td>a</p></td><td></p>b</td></tr></table>', '[a | b]'],
  ['the parts of a table in their order, and cells that stay in them', '<table><thead><tr><th rowspan=1>H<tbody><tr><td rowspan=2>a<td>b<tr><td>c<tfoot><tr><td colspan=2>F</table>', '[H |  // a | b // c // F]'],
  ['a caption and a head of a table in a cell', '<table><tr><td>x<table><caption>C</caption><thead><tr><th>H<tbody><tr><td>a</table></td></tr></table>', '[x ¶ C ¶ H ¶ a]'],
  ['names and numbers of characters as they should be', '<p title="&copy2024">&copy; &copy. &euro5 &#8220;a&#8221; AT&T &x;</p>', '© ©. &euro5 “a” AT&T &x;'],
  ['quotations that show no marks', "<style>q{quotes:none} .n{quotes:auto} .n:before,.n:after{content:''}</style><p><q>a</q> <q class=n>b</q></p>", 'a b'],
  ['a quotation around whole paragraphs, which HTML has not', '<div>a <q><p>b</p><p>c</p></q> d</div>', 'a ¶ b ¶ c ¶ d'],
]

describe('tags out of place', () => {
  for (const [name, cases] of Object.entries({ 'a table': TABLES, 'an end tag': ENDS, 'the end of a line': LINES, 'the parts of a table': PARTS, 'a character': CHARACTERS, 'quotation marks': QUOTES, 'no change': SOUND }))
    for (const [why, src, reads] of cases)
      test(`${name}: ${why}`, async () => {
        const d = await open(src)
        expect(look(d.blocks)).toBe(reads)
        expect(!!d.client.info.misnested).toBe(cases !== SOUND && !/of no table/.test(why))
        d.client.destroy()
      })

  test('an end tag in a cell ends nothing around the table: what follows it is still in there', async () => {
    const { blocks, client } = await open('<div align="right"><table><tr><td>a</div></td></tr></table>b</div>c')
    expect(blocks.filter((b) => b.t === 'p').map((b) => [textOf(b), b.ps.align])).toEqual([['b', 'right'], ['c', undefined]])
    client.destroy()
    const list = await open('<ul><li>a<ul>b</li><li>c</ul></ul>')
    expect(list.blocks.map((b) => [textOf(b), b.ilvl])).toContainEqual(['c', 1])
    list.client.destroy()
  })

  const PAGES: [page: string, reads: string][] = [
    ['<table>one<td>a</br>b</div></table>', 'one ¶ [a\nb]'],
    ['<table><tfoot><tr><td>F &copy2024</td></tr></tfoot><tr><td><h3>a</h4>&#147;b&#148; <q>c</q></td></tr></table>', '[a ¶ “b” “c” // F ©2024]'],
  ]
  test('in a mail, a page saved as one file, Markdown and a page a Word document holds', async () => {
    for (const [page, reads] of PAGES) {
      expect(await read(`From: a@b.example\nSubject: s\nContent-Type: text/html\n\n${page}`, 'a.eml')).toContain(reads)
      expect(await read(`From: <Saved by X>\nMIME-Version: 1.0\nContent-Type: multipart/related; boundary="=B"; type="text/html"\n\n--=B\nContent-Type: text/html\nContent-Location: http://a.example/\n\n${page}\n--=B--\n`, 'a.mht')).toBe(reads)
      expect(await read(`# t\n\n${page}\n\nc</br>d\n`, 'a.md')).toBe(`t ¶ ${reads} ¶ c\nd`)
      const chunk = '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="a.html"/>'
      const d = await open(await bareDocx('<w:p><w:r><w:t>x</w:t></w:r></w:p><w:altChunk r:id="rId5"/><w:p/>', { files: { 'word/a.html': `<html><body>${page}</body></html>` }, rels: chunk, types: '<Override PartName="/word/a.html" ContentType="text/html"/>' }), 'a.docx')
      expect(look(d.blocks)).toContain(`x ¶ ${reads}`)
      expect(d.client.info.misnested).toBe(true)
      d.client.destroy()
    }
  })

  test('the rows of a table in a cell are lines with a tab between two cells, however the source is laid out', async () => {
    const lines = async (rows: string) => {
      const d = await open(`<table><tr><td>${`<table>${rows}</table>`}</td></tr></table>`)
      d.client.destroy()
      return d.blocks[0].rows[0].cells[0].blocks.map((b: any) => b.runs.map((r: any) => r.text).join(''))
    }
    const rows = '<tr><td>a</td><td>b</td></tr><tr><td></td><td>c</td></tr>'
    expect(await lines(rows)).toEqual(['a\tb', '\tc'])
    expect(await lines(rows.replace(/<(?=\/?t)/g, '\n  <'))).toEqual(['a \tb', '\tc'])
    expect(await lines('<tr><td>a</td>\n<td>\n<p>b</p></td></tr>')).toEqual(['a', 'b'])
  })

  test('in a page that Excel opens as a workbook', async () => {
    for (const [src, rows] of [
      ['<table><td>a</td><td>1</td></tr><form><tr><td>b</td><td>2</td></tr></form></table>', [['a', '1'], ['b', '2']]],
      ['<table><tfoot><tr><td>F</td><td>2</td></tr></tfoot><tr><td>a</td><td>1</td></tr></table>', [['a', '1'], ['F', '2']]],
      ['<table><thead><tr><th rowspan=2>H</th><th>I</th></tr></thead><tr><td>a</td><td>1</td></tr></table>', [['H', 'I'], ['a', '1']]],
      ['<table><tr><td>&copy2024</td><td><q>b</q></td></tr></table>', [['©2024', '“b”']]],
    ] as const) {
      expect(htmlToSheets(src).map((s) => s.rows) as unknown).toEqual([rows])
      const client = await DocumentClient.open(new File([src], 'a.xls'), { worker: false })
      expect([client.info.kind, client.info.misnested]).toEqual(['xlsx', true])
      client.destroy()
    }
  })

  test('the value of an attribute keeps a name without its ";" before a letter, a digit or "="', async () => {
    const hrefs = async (src: string) => {
      const d = await open(src)
      d.client.destroy()
      return d.blocks.flatMap((b) => b.runs.map((r: any) => r.href)).filter(Boolean)
    }
    const at = (query: string) => `<p><a href="https://a.example/?${query}">x</a></p>`
    expect(await hrefs(at('a=1&copy=2&lt=3'))).toEqual(['https://a.example/?a=1&copy=2&lt=3'])
    expect(await hrefs(at('a=1&copy2=2&lta&not'))).toEqual(['https://a.example/?a=1&copy2=2&lta\u00ac'])
    expect(await hrefs(at('a=1&amp;copy=2&amp=3'))).toEqual(['https://a.example/?a=1&copy=2&amp=3'])
  })

  test('the marks of a quotation are those of the language', async () => {
    const MARKS: [langs: string, reads: string][] = [
      ['en-GB pt-BR es zh-CN vi xx', 'a “b ‘c’”'], ['de-AT de_DE', 'a „b ‚c‘“'], ['FR', 'a «b «c»»'], ['fr-CA', 'a «b ”c“»'], ['fr-ch', 'a «b ‹c›»'],
      ['it pt-PT', 'a «b “c”»'], ['nl', 'a ‘b ‘c’’'], ['pl', 'a „b «c»”'], ['ru', 'a «b „c“»'], ['sv', 'a ”b ’c’”'], ['ja zh-Hant-TW', 'a 「b 『c』」'],
    ]
    for (const [langs, reads] of MARKS) for (const lang of langs.split(' ')) expect([lang, await read(`<p lang=${lang}>a <q>b <q>c</q></q></p>`)]).toEqual([lang, reads])
  })

  test('marks of a style sheet are no text without end', async () => {
    const css = (marks: string) => read(`<style>q{quotes:${marks}}</style><p><q>a</q></p>`)
    expect(await css(`'${'x'.repeat(16)}' ']'`)).toBe(`${'x'.repeat(16)}a]`)
    // (what cannot be a mark says nothing: a long text, a sign of a font of icons, a half of a pair)
    for (const marks of [`'${'x'.repeat(17)}' ']'`, "'\\e900' '\\e901'", "'['", "'[' ']' '('"]) expect([marks, await css(marks)]).toEqual([marks, '“a”'])
  })
})

// ---------------------------------------------------------------- saved

type Act = (e: any, sel: any) => unknown
const type = (text: string): Act => (e, sel) => opInsert(e, sel, text)

/** the page edited at a place of the document (a paragraph, an offset) and saved; it says nothing is lost, and reads as the document */
async function edited(src: string, pa: string, o: number, act: Act): Promise<string> {
  const { client, st } = await open(src)
  const editor = new DocxEditor(client, st, () => {}) as any
  let sel: any = { a: { pa, o }, f: { pa, o } }
  editor.input.sel = () => sel
  editor.input.restore = (s: any) => void (sel = s)
  act(editor, sel)
  for (let i = 0; i < 2000 && editor.busy; i++) await new Promise((r) => setTimeout(r, 1))
  const again = (text: string) => client.call('text.reread', text, 'a.html') as Promise<any>
  const { text, lost } = await saveHtml(src, st.blocks, (t) => docxBodyHtml([t]), new Map(), again)
  expect(lost).toEqual([])
  expect(look(await again(text))).toBe(look(st.blocks))
  client.destroy()
  return text
}

describe('a page with tags out of place, saved', () => {
  test('keeps every byte where nothing is edited', async () => {
    for (const [, src] of [...TABLES, ...ENDS, ...LINES, ...PARTS, ...CHARACTERS, ...QUOTES, ...SOUND]) {
      const d = await open(src)
      const { text, lost } = await saveHtml(src, d.blocks, (t) => docxBodyHtml([t]), new Map(), (t) => d.client.call('text.reread', t, 'a.html') as Promise<any>)
      expect([text, lost]).toEqual([src, []])
      d.client.destroy()
    }
  })

  const PAGE = '<p>x</p>\n<TABLE border=1>one<tr><td>a</div><td>b</tr>\n<!-- c --><b class=k>two</b></i></table>\n<p>y</p>\n'
  test('keeps a table as it is that no edit comes to', async () => {
    expect(await edited(PAGE, '0', 1, type('Z'))).toBe(PAGE.replace('<p>x', '<p>xZ'))
    expect(await edited(PAGE, '3', 1, type('Z'))).toBe(PAGE.replace('<p>y', '<p>yZ'))
    // (cells that overlap: the one over three rows is in the way of the one over two columns)
    const over = '<p>x</p><table><tr><td>a<td rowspan=3>b<tr><td colspan=2>c<td>d<tr><td>e</table>'
    expect(await edited(over, '0', 1, type('Z'))).toBe(over.replace('x<', 'xZ<'))
    expect(await edited(over, '1.0.0.0', 1, type('Z'))).toBe(over.replace('a<', 'aZ<'))
  })

  test('has an edit in the last paragraph once, where neither it nor an element in it has an end', async () => {
    for (const [src, at] of [['<p>a <u>b\n', 3], ['<p>a <q>b\n', 4], ['<p>a <u>b <i>c</i> \n', 3], ['<p>a <u><i>b</i>\n', 3]] as const) {
      const saved = src.replace('b', 'bZ')
      expect([src, await edited(src, '0', at, type('Z'))]).toEqual([src, saved])
      expect(await edited(`<p>x</p>\n${src}`, '1', at, type('Z'))).toBe(`<p>x</p>\n${saved}`)
    }
  })

  test('has the text outside the cells before the table, where an edit comes to either', async () => {
    const ordered = (one: string, a: string) => `<p>x</p>\n${one}<b class=k>two</b><TABLE border=1><tr><td>${a}</div><td>b</tr>\n<!-- c --></i></table>\n<p>y</p>\n`
    expect(await edited(PAGE, '2.0.0.0', 1, type('Z'))).toBe(ordered('one', 'aZ'))
    expect(await edited(PAGE, '1', 3, type('Z'))).toBe(ordered('oneZ', 'a'))
    expect(await edited('<table><p>a<form>b</p><tr><td>c</td></tr></table>', '2.0.0.0', 1, type('Z'))).toBe('<p>a<form>b</p><table><tr><td>cZ</td></tr></table>')
    // (an end tag that ends nothing in the table would end something behind it)
    expect(await edited('<div>\n<table><b>one</div></b><tr><td>a</td></tr></table>\nb</div>c', '1.0.0.0', 1, type('Z'))).toBe('<div>\n<b>one</b><table><tr><td>aZ</td></tr></table>\nb</div>c')
  })

  test('has the end of a table that only another one ended, where something is put behind it', async () => {
    const src = '<table><tr><td>a</td></tr>\n<table><tr><td>b</td></tr></table>'
    expect(await edited(src, '0.0.0.0', 1, type('Z'))).toBe(src.replace('a<', 'aZ<'))
    expect(await edited(src, '1', 0, type('Z'))).toBe('<table><tr><td>a</td></tr>\n</table>\n<p>Z</p><table><tr><td>b</td></tr></table>')
    const d = await open(src)
    const [a, between, b] = d.blocks
    expect(mergeSource(src, [b, between, a], (t) => docxBodyHtml([t]))).toEqual({ text: '<table><tr><td>b</td></tr></table>\n<table><tr><td>a</td></tr>\n</table>', lost: [] })
    d.client.destroy()
  })

  test('has a row for cells that are in none, where their cells or rows change', async () => {
    expect(await edited('<table><td>a</td><td>b</td></table>', '0.0.0.0', 1, type('Z'))).toBe('<table><td>aZ</td><td>b</td></table>')
    expect(await edited('<table><td>a</td></table>', '0.0.0.0', 1, (e) => e.tableOp('rowBelow'))).toBe('<table><td>a</td><tr><td></td></tr></table>')
    const merged = await edited('<table><tr><td>a</td></tr><td>b</td></table>', '0.0.0.0', 0, (e) => {
      e.input.restore({ a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.1.0.0', o: 0 } })
      e.mergeCells()
    })
    expect(merged).toBe('<table><tr><td rowspan="2">a<p>b</p></td></tr><tr></tr></table>')
  })

  test('has what is written in a table in a cell in the cells of that table', async () => {
    const page = (rows: string) => `<table><tr><td>a<table>${rows}</table></td></tr></table>`
    const clear: Act = (e, sel) => opDelete(e, (e.sel = { a: sel.a, f: { pa: sel.a.pa, o: 0 } }))
    expect(await edited(page('<tr><td>b</td></tr><tr><td>c</td></tr>'), '0.0.0.1', 1, clear)).toBe(page('<tr><td><br></td></tr><tr><td>c</td></tr>'))
    expect(await edited(page('<tr><td>b</td><td>c</td></tr>'), '0.0.0.1', 3, clear)).toBe(page('<tr><td></td><td><br></td></tr>'))
    expect(await edited(page('<tr></tr><tr><td>b</td></tr>'), '0.0.0.1', 0, type('Z'))).toBe(page('<tr><td>Z</td></tr><tr><td>b</td></tr>'))
    // (beside a tab it is in the cell before that, or behind it; white space between them is not text, and stays)
    for (const gap of ['', '\n ']) {
      const cells = (...c: string[]) => page(`${gap}<tr>${gap}${c.map((x) => `<td>${x}</td>${gap}`).join('')}</tr>${gap}`)
      const at = (o: number) => edited(cells('', 'b', ''), '0.0.0.1', o, type('Z'))
      expect(await at(0)).toBe(cells('Z', 'b', ''))
      expect(await at(1)).toBe(cells('', 'Zb', ''))
      expect(await at(2)).toBe(cells('', 'bZ', ''))
      expect(await at(3)).toBe(cells('', 'b', 'Z'))
      // (a cell that begins with a block is not on the line)
      expect(await edited(cells('b', '<p>c</p>'), '0.0.0.1', 1, type('Z'))).toBe(cells('bZ', '<p>c</p>'))
    }
    // (the block in a cell is the line its row begins with)
    expect(await edited(page('<tr><td><p>b</p></td></tr>'), '0.0.0.1', 0, type('Z'))).toBe(page('<tr><td><p>Zb</p></td></tr>'))
    expect(await edited(page('<tr><td></td><td><p>b</p></td></tr>'), '0.0.0.1', 0, type('Z'))).toBe(page('<tr><td></td><td><p>Zb</p></td></tr>'))
    expect(await edited(page('<tr><td>b</td></tr><tr><td>c</td></tr>'), '0.0.0.1', 1, (e, sel) => opEnter(e, sel))).toBe(page('<tr><td>b<p><br></p></td></tr><tr><td>c</td></tr>'))
  })

  test('has each row in the part of the table it stands in, in whatever order the parts are written', async () => {
    const page = (foot: string, body: string) => `<table><tfoot>${foot}</tfoot><tbody>${body}</tbody></table>`
    const row = (text: string) => `<tr><td>${text}</td></tr>`
    const src = page(row('F'), row('a'))
    const op = (name: string): Act => (e) => e.tableOp(name)
    const [body, foot] = ['0.0.0.0', '0.1.0.0']
    for (const [at, act, saved] of [
      [body, type('Z'), page(row('F'), row('aZ'))],
      [foot, type('Z'), page(row('FZ'), row('a'))],
      [body, op('rowAbove'), page(row('F'), row('') + row('a'))],
      [body, op('rowBelow'), page(row('F'), row('a') + row(''))],
      [foot, op('rowAbove'), page(row('') + row('F'), row('a'))],
      [foot, op('rowBelow'), page(row('F') + row(''), row('a'))],
      [foot, op('delRow'), page('', row('a'))],
    ] as const)
      expect(await edited(src, at, 1, act)).toBe(saved)
    // (a cell that asks for more rows than there are would reach over the one put below it)
    expect(await edited('<table><tr><td rowspan=3>a</td><td>b</td></tr></table>', '0.0.1.0', 1, op('rowBelow'))).toBe('<table><tr><td>a</td><td>b</td></tr><tr><td></td><td></td></tr></table>')
    const head = (cell: string, more: string) => `<table><thead><tr>${cell}H</th><th>I</th></tr>${more}</thead><tr><td>a</td><td>b</td></tr></table>`
    expect(await edited(head('<th rowspan=2>', ''), '0.0.1.0', 1, op('rowBelow'))).toBe(head('<th>', '<tr><th></th><th></th></tr>'))
    expect(await edited(head('<th rowspan=2>', ''), '0.1.1.0', 1, op('rowBelow'))).toBe(head('<th rowspan=2>', '').replace('</table>', '<tr><td></td><td></td></tr></table>'))
  })

  /** done with the text from the place on, `n` characters */
  const over = (n: number, act: Act): Act => (e, { a }) => {
    e.input.restore({ a, f: { pa: a.pa, o: a.o + n } })
    act(e, e.input.sel())
  }
  const bold: Act = (e) => e.toggle('b')

  test('keeps a quotation whose two marks are there, and has none of them as text', async () => {
    const page = (inside: string, before = 'say ', behind = ' there') => `<p>${before}<q>${inside}</q>${behind}</p>`
    const src = page('hello')
    for (const [at, act, saved] of [
      [4, type('X'), page('hello', 'say X')],
      [5, type('X'), page('Xhello')],
      [10, type('X'), page('helloX')],
      [11, type('X'), page('hello', 'say ', 'X there')],
      [5, over(5, bold), page('<strong>hello</strong>')],
      [4, over(7, bold), '<p>say <strong><q>hello</q></strong> there</p>'],
      [5, over(5, opDelete), page('')],
      [4, opEnter, '<p>say </p>\n<p><q>hello</q> there</p>'],
      [7, type('“x”'), page('he“x”llo')],
    ] as const)
      expect(await edited(src, '0', at, act)).toBe(saved)
    // (one in another, one without its end, one that shows a mark at one end only)
    expect(await edited('<p>a <q>b <q>c</q> d</q> e</p>', '0', 6, type('X'))).toBe('<p>a <q>b <q>Xc</q> d</q> e</p>')
    expect(await edited('<p>a <q>b</p><p>c</p>', '0', 4, type('X'))).toBe('<p>a <q>bX</p><p>c</p>')
    expect(await edited('<p>a <q>b</p><p>c</p>', '0', 5, type('X'))).toBe('<p>a <q>b</q>X</p><p>c</p>')
    const half = '<style>q:after{content:none}</style>'
    expect(await edited(`${half}<p>a <q>b</q> c</p>`, '0', 4, type('X'))).toBe(`${half}<p>a <q>bX</q> c</p>`)
  })

  test('has the marks that are left as text, where one is deleted, or looks otherwise than the other', async () => {
    const src = '<p>say <q>hello</q> there</p>'
    for (const [at, act, saved] of [
      [4, over(1, opDelete), '<p>say hello” there</p>'],
      [10, over(1, opDelete), '<p>say “hello there</p>'],
      [4, over(7, opDelete), '<p>say &nbsp;there</p>'],
      [0, over(7, bold), '<p><strong>say “he</strong>llo” there</p>'],
      [7, opEnter, '<p>say “he</p>\n<p>llo” there</p>'],
    ] as const)
      expect(await edited(src, '0', at, act)).toBe(saved)
    // (a mark of two characters, one of them bold)
    const two = "<style>q{quotes:'« ' ' »'}</style>"
    expect(await edited(`${two}<p>a <q>b</q></p>`, '0', 0, over(3, bold))).toBe(`${two}<p><strong>a «</strong> b »</p>`)
    // (what the tag says more is kept, in an element that makes no marks)
    expect(await edited('<p>say <q cite="u" class=x>hello</q> there</p>', '0', 10, over(1, opDelete))).toBe('<p>say <q cite="u" class=x style="quotes:none">“hello</q> there</p>')
    expect(await edited('<p>say <q style="color:#ff0000">hello</q> there</p>', '0', 4, over(1, opDelete))).toBe('<p>say <q style="color:#ff0000;quotes:none">hello”</q> there</p>')
    // (marks that a style sheet writes itself are there whatever `quotes` says)
    const own = "<style>q:before{content:'['}q:after{content:']'}</style>"
    expect(await edited(`${own}<p>a <q cite="u" class=x>b</q> <q>c</q></p>`, '0', 2, over(1, opDelete))).toBe(`${own}<p>a <span cite="u" class=x>b]</span> <q>c</q></p>`)
  })

  test('has the quotation left that the document has, where one of two is deleted or put beside it', async () => {
    const src = '<p><q>a</q> <q cite=u>b</q></p>'
    expect(await edited(src, '0', 0, over(4, opDelete))).toBe('<p><q cite=u>b</q></p>')
    expect(await edited(src, '0', 0, type('“x” '))).toBe('<p>“x” <q>a</q> <q cite=u>b</q></p>')
    expect(await edited(src, '0', 4, type('“x” '))).toBe('<p><q>a</q> “x” <q cite=u>b</q></p>')
    // (one around whole paragraphs goes with the last of them: with nothing in it, it would show its marks)
    const block = '<p>a</p><q><p>b</p></q><p>c</p>'
    expect(await edited(block, '1', 0, (e, sel) => opBackspace(e, sel))).toBe('<p>ab</p><p>c</p>')
  })

  test('keeps how its characters are written, and writes none that is read as another', async () => {
    expect(await edited('<p>&copy2024</p>', '0', 1, type('Z'))).toBe('<p>&copyZ2024</p>')
    expect(await edited('<p>&#147;a&#148;</p>', '0', 1, type('Z'))).toBe('<p>&#147;Za&#148;</p>')
    expect(await edited('<p>&not b</p>', '0', 1, type('in;'))).toBe('<p>¬in; b</p>')
    expect(await edited('<p>a & copy2 b</p>', '0', 3, over(1, opDelete))).toBe('<p>a &amp;copy2 b</p>')
  })

  test('a line that </br> or </p> ends is joined, parted and typed on', async () => {
    expect(await edited('<div>a</br>b</div>', '0', 3, type('Z'))).toBe('<div>a</br>bZ</div>')
    expect(await edited('<div>a</p>b</div>', '1', 0, type('Z'))).toBe('<div>a</p>Zb</div>')
    expect(await edited('<div>a</p>bc</div>', '1', 1, (e, sel) => opEnter(e, sel))).toContain('a</p>')
  })
})
