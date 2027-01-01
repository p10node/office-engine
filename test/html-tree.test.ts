/**
 * HTML whose tags are out of place, as old pages, mails and programs write it: it is read as browsers read it (HTML
 * Standard, 13.2.6), so that nothing they show is missing here or stands elsewhere. Each expected reading is that of
 * Chromium's own parser.
 */
import { describe, expect, test } from 'bun:test'
import { htmlToSheets } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { mergeSource } from '../src/core/plainmerge'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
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

const SOUND: [why: string, src: string, reads: string][] = [
  ['what may be between the rows', '<table>\n<!-- c --><style>b{}</style><script>x</script><input type=hidden name=n><template><tr><td>t</template>\n<col><tr>\n<td>a</td>\n</tr>\n</table>\n', '[a]'],
  ['the ends of cells, rows and parts left out', '<table><caption>c</caption><thead><tr><th>h<tbody><tr><td>a<td>b<tr><td>c<tfoot><tr><td>d</table>', 'c ¶ [h |  // a | b // c |  // d | ]'],
  ['a form in a cell, and one around a table', '<form><table><tr><td><form>a</form></td></tr></table></form>', '[a]'],
  ['</p> where the line is at its end', '<p><ul><li>a</p></li><li>b</li></ul></p><p>c</p></p>d</p>', 'a ¶ b ¶ c ¶ d'],
  ['</p> at the end of a cell', '<table><tr><td>a</p></td><td></p>b</td></tr></table>', '[a | b]'],
]

describe('tags out of place', () => {
  for (const [name, cases] of Object.entries({ 'a table': TABLES, 'an end tag': ENDS, 'the end of a line': LINES, 'no change': SOUND }))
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

  const PAGE = '<table>one<td>a</br>b</div></table>'
  test('in a mail, a page saved as one file, Markdown and a page a Word document holds', async () => {
    const reads = 'one ¶ [a\nb]'
    expect(await read(`From: a@b.example\nSubject: s\nContent-Type: text/html\n\n${PAGE}`, 'a.eml')).toContain(reads)
    expect(await read(`From: <Saved by X>\nMIME-Version: 1.0\nContent-Type: multipart/related; boundary="=B"; type="text/html"\n\n--=B\nContent-Type: text/html\nContent-Location: http://a.example/\n\n${PAGE}\n--=B--\n`, 'a.mht')).toBe(reads)
    expect(await read(`# t\n\n${PAGE}\n\nc</br>d\n`, 'a.md')).toBe(`t ¶ ${reads} ¶ c\nd`)
    const chunk = '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="a.html"/>'
    const d = await open(await bareDocx('<w:p><w:r><w:t>x</w:t></w:r></w:p><w:altChunk r:id="rId5"/><w:p/>', { files: { 'word/a.html': `<html><body>${PAGE}</body></html>` }, rels: chunk, types: '<Override PartName="/word/a.html" ContentType="text/html"/>' }), 'a.docx')
    expect(look(d.blocks)).toContain(`x ¶ ${reads}`)
    expect(d.client.info.misnested).toBe(true)
    d.client.destroy()
  })

  test('in a page that Excel opens as a workbook', async () => {
    const src = '<table><td>a</td><td>1</td></tr><form><tr><td>b</td><td>2</td></tr></form></table>'
    expect(htmlToSheets(src).map((s) => s.rows)).toEqual([[['a', '1'], ['b', '2']]])
    const client = await DocumentClient.open(new File([src], 'a.xls'), { worker: false })
    expect([client.info.kind, client.info.misnested]).toEqual(['xlsx', true])
    client.destroy()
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
    for (const [, src] of [...TABLES, ...ENDS, ...LINES, ...SOUND]) {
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
    // (the line a row begins with, before the block in its cell)
    expect(await edited(page('<tr><td><p>b</p></td></tr>'), '0.0.0.1', 0, type('Z'))).toBe(page('<tr><td>Z<p>b</p></td></tr>'))
    expect(await edited(page('<tr><td></td><td><p>b</p></td></tr>'), '0.0.0.1', 0, type('Z'))).toBe(page('<tr><td></td><td>Z<p>b</p></td></tr>'))
    expect(await edited(page('<tr><td>b</td></tr><tr><td>c</td></tr>'), '0.0.0.1', 1, (e, sel) => opEnter(e, sel))).toBe(page('<tr><td>b<p><br></p></td></tr><tr><td>c</td></tr>'))
  })

  test('a line that </br> or </p> ends is joined, parted and typed on', async () => {
    expect(await edited('<div>a</br>b</div>', '0', 3, type('Z'))).toBe('<div>a</br>bZ</div>')
    expect(await edited('<div>a</p>b</div>', '1', 0, type('Z'))).toBe('<div>a</p>Zb</div>')
    expect(await edited('<div>a</p>bc</div>', '1', 1, (e, sel) => opEnter(e, sel))).toContain('a</p>')
  })
})
