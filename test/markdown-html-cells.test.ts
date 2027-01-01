/**
 * A table of HTML in a Markdown file with Markdown in its cells (#1665): shown as one table, and saved so that what was
 * not edited keeps its bytes and what was is read back as the same document. `MD_SEEDS=5000` for a longer hunt
 * (`MD_FROM`: the first seed, `MD_KINDS=type,table`: only such edits, `MD_NAMED=1`: tells what was named as lost).
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import { CollabHub } from '../src/collab/hub'
import { MARKDOWN_CELLS_REV, needsRev, OPS_REV } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { saveMarkdownFile } from '../src/core/htmlcheck'
import { unitsOfSource } from '../src/core/markdown/held'
import { markdownParas } from '../src/core/plain'
import { bare } from '../src/core/url'
import { DocumentClient } from '../src/core/worker/client'
import { anchorPlace, headingsIn } from '../src/react/docx/anchors'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { docxBodyHtml, docxToHtml, docxToMarkdown, pictureData } from '../src/react/file/text'
import { load } from './docx-table-harness'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

async function open(md: string) {
  const d = await load(new File([md], 'a.md'))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  return d
}
type D = Awaited<ReturnType<typeof open>>

/** every paragraph that can be edited with its path, in the cells of tables too (not in a table in a cell) */
const all = (d: D): [string, any][] => {
  const out: [string, any][] = []
  const walk = (blocks: any[], at: string) =>
    blocks.forEach((b, i) => {
      if (b.t === 'p') out.push([`${at}${i}`, b])
      else if (b.t === 'tbl' && !at) b.rows.forEach((r: any, y: number) => r.cells.forEach((c: any, x: number) => walk(c.blocks, `${at}${i}.${y}.${x}.`)))
    })
  walk(d.st.blocks, '')
  return out
}
const tx = (p: any) => runsText(p.runs as RRun[])
const sel = (d: D, pa: string, a: number, f = pa, b = a): Sel => {
  const s = { a: { pa, o: a }, f: { pa: f, o: b } }
  d.ed.input.lastSel = s
  return s
}
/** the place `n` characters into the first `word` of the page */
function place(d: D, word: string, n = 0): [string, number] {
  const found = all(d).find(([, p]) => tx(p).includes(word))
  if (!found) throw new Error(`no ${word} in: ${all(d).map(([, p]) => tx(p)).join(' / ')}`)
  return [found[0], tx(found[1]).indexOf(word) + n]
}
/** as the app saves it: the file is opened again, before and after */
async function save(md: string, d: D) {
  await d.settle()
  const reopen = (text: string) => d.client.call('text.reread', text, 'a.md') as Promise<Block[]>
  return saveMarkdownFile(md, d.st.blocks, (t) => docxBodyHtml([t], new Map(), 'file'), await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>), await reopen(md), reopen)
}

// ---------------------------------------------------------------- what the page shows

/** a document in short: a table as its rows of cells, a paragraph as what it is and its text */
const shown = (paras: any[]): any[] =>
  paras.map((p) =>
    p.table
      ? p.table.rows.map((r: any) => r.map((c: any) => shown(c.paras)))
      : `${p.heading ? `h${p.heading} ` : ''}${p.list ? `${p.list}${p.level || ''} ` : ''}${p.quoteIn ? `begins${p.quoteIn} ` : ''}${p.quote ? `quote${p.quote} ` : ''}${p.indent ? `in${p.indent} ` : ''}${p.align ? `${p.align} ` : ''}${p.rule ? 'rule' : ''}${p.code !== undefined ? `code(${p.code}) ` : ''}${p.image ? 'drawing' : ''}${p.runs.map((r: any) => (r.picture ? 'PICTURE' : r.math ? `$${r.math.tex}$` : r.note ? `note${r.note.id}(${shown(r.note.paras)})` : r.text)).join('')}`,
  )

const T3 = '```'

/** `a` in so many tables of one cell */
const inTables = (n: number): unknown[] => (n ? [[[inTables(n - 1)]]] : ['a'])

/** the ways such tables are written, and what each shows */
const FORMS: [name: string, md: string, shown: unknown[]][] = [
  ['code in a cell, and Markdown in another', `<table>\n<tr>\n<td> Status </td> <td> Response </td>\n</tr>\n<tr>\n<td> 200 </td>\n<td>\n\n${T3}json\n{\n  "id": 10,\n\n  "x": "<td>"\n}\n${T3}\n\n</td>\n</tr>\n<tr>\n<td> 400 </td>\n<td>\n\n**Markdown** _here_. (Blank lines needed)\n\n</td>\n</tr>\n</table>\n`, [[[['Status'], ['Response']], [['200'], ['code(json) {\n  "id": 10,\n\n  "x": "<td>"\n}']], [['400'], ['Markdown here. (Blank lines needed)']]]]],
  ['two columns, each with a heading, text and a picture', `<table>\n<tr>\n<td width="50%" valign="top">\n\n### Fast\n\nIt is quick.\n![a](p.png)\n\n</td>\n<td width="50%">\n\n### Small\n<img src="b.png" width="100">\n\n</td>\n</tr>\n</table>\n`, [[[['h3 Fast', 'It is quick. a'], ['h3 Small', 'b.png']]]]],
  ['an end tag behind a blank line and four spaces is code, as on GitHub', `<table>\n  <tr>\n    <td>\n\nFast\n\n    </td>\n  </tr>\n</table>\n`, [[[['Fast', 'code() </td>']]]]],
  ['a header, lists', `<table>\n<thead><tr><th>\n\nA *b*\n\n</th><th align="right">B</th></tr></thead>\n<tbody><tr><td>\n\n- x\n  - y\n\n1. one\n2. two\n\n</td><td>c</td></tr></tbody>\n</table>\n\nafter\n`, [[[['A b'], ['right B']], [['bullet x', 'bullet1 y', 'number one', 'number two'], ['c']]], 'after']],
  ['headings that are items of a list', `<table><tr><td>\n\n- a\n- ## b\n\n  c\n\n1. # d\n\n</td><td>\n\n- [x] ### e\n\n</td></tr></table>\n`, [[[['bullet a', 'h2 bullet b', 'in1 c', 'h1 number d'], ['h3 bullet ☑ e']]]]],
  ['badges in a centered block', `<div align="center">\n<table>\n<tr>\n<td>\n\n[![b](https://a.b/c.svg)](https://a.b) ![d](${PNG})\n\n</td>\n<td align="left">\n\nleft\n\n</td>\n<td>html</td></tr>\n</table>\n</div>\n\nend\n`, [[[['center b PICTURE'], ['left'], ['center html']]], 'end']],
  ['in `<details>`', `<details>\n<summary>More</summary>\n\n<table>\n<tr>\n<td>\n\n> quote\n> > two\n\n---\n\n    code\n\n</td>\n</tr>\n</table>\n\n</details>\n`, ['More', [[['quote1 quote', 'quote2 two', 'rule', 'code() code']]]]],
  ['in an item', `- item\n\n  <table>\n  <tr>\n  <td>\n\n  **in** a list\n\n  - deep\n\n  </td>\n  <td>\n\n  ${T3}\n  a\n    b\n  ${T3}\n\n  </td>\n  </tr>\n  </table>\n\n- next\n`, ['bullet item', [[['in a list', 'bullet deep'], ['code() a\n  b']]], 'bullet next']],
  ['in a quote', `> <table>\n> <tr><td>\n>\n> x **y**\n>\n> > in\n>\n> </td><td>z</td></tr></table>\n\nout\n`, [[[['x y', 'quote1 in'], ['z']]], 'out']],
  ['one in a cell of another', `<table>\n<tr>\n<td>\n\n**a**\n\n<table>\n<tr>\n<td>\n\n*b*\n\n</td>\n<td>\n\nc\n\n</td>\n</tr>\n</table>\n\nd\n\n</td>\n<td>e</td>\n</tr>\n</table>\n`, [[[['a', [[['b'], ['c']]], 'd'], ['e']]]]],
  ['one that never ends', `a\n\n<table>\n<tr>\n<td>\n\n**b**\n\nc\n`, ['a', [[['b', 'c']]]]],
  ['no end tags of cells and rows', `<table>\n<tr>\n<td>\n\n**a**\n\n<td>\n\n**b**\n\n<tr>\n<td>\n\nc\n\n<td>\n\nd\n\n</table>\n\ne\n`, [[[['a'], ['b']], [['c'], ['d']]], 'e']],
  ['footnotes and link definitions, in the cells and outside', `<table>\n<tr>\n<td>\n\n[a][r] and [r] b[^n]\n\n</td>\n<td>\n\n[^n] c[^M]\n\n[in]: http://in.x "T"\n\n</td>\n</tr>\n</table>\n\n[in] here[^m]\n\n[r]: http://e.x "R"\n[^n]: the note\n[^m]: other **note**\n`, [[[['a and r bnote1(the note)'], ['note1(the note) cnote2(other note)']]], 'in herenote2(other note)']],
  ['a diagram, a table of Markdown', `<table>\n<tr>\n<td>\n\n${T3}mermaid\ngraph TD\nA-->B\n${T3}\n\n</td>\n<td>\n\n| a | b |\n|---|--:|\n| 1 | 2 |\n\n</td>\n</tr>\n</table>\n`, [[[['center drawing'], [[[['a'], ['right b']], [['1'], ['right 2']]]]]]]],
  ['blank lines between rows, no Markdown', `<table>\n\n<tr>\n<td>a</td>\n</tr>\n\n<tr>\n<td>b</td>\n</tr>\n\n</table>\n`, [[[['a']], [['b']]]]],
  ['HTML and Markdown in one cell, one that spans rows', `<table><tr><td>Text <b>x</b>\n\nand *md*\n\n<br>\n<sub>low</sub>\n\nmore $a_1$\n\n</td><td rowspan="2">k</td></tr>\n<tr><td>\n\n- [x] done\n- [ ] not\n\n</td></tr></table>\n`, [[[['Text x', 'and md', '\nlow', 'more $a_1$'], ['k']], [['bullet ☑ done', 'bullet ☐ not']]]]],
  ['comments', `<table><tr><td>\n\n<!-- c -->\na\n\n<!-- d -->\n\nb\n</td></tr></table>\n`, [[[['a', 'b']]]]],
  ['what would be front matter in a file of its own', `<table><tr><td>\n\n---\ntitle: x\n---\n\ny\n\n</td></tr></table>\n`, [[[['rule', 'h2 title: x', 'y']]]]],
  ['two, one right behind the other', `<table><tr><td>\n\na\n\n</td></tr></table>\n<table><tr><td>\n\nb\n\n</td></tr></table>\n`, [[[['a']]], [[['b']]]]],
  ['CRLF', `<table>\r\n<tr>\r\n<td>\r\n\r\n**a**\r\nb\r\n\r\n</td>\r\n<td>\r\n\r\n${T3}\r\nx\r\ny\r\n${T3}\r\n\r\n</td></tr>\r\n</table>\r\n`, [[[['a b'], ['code() x\ny']]]]],
  ['a definition between the rows, an empty quote in a cell', `<table>\n<tr><td>\n\n>\n\n</td><td>\n\n[a]\n\n</td></tr>\n\n[a]: http://a.x\n\n<tr><td>b</td></tr>\n</table>\n`, [[[[''], ['a']], [['b']]]]],
  ['Markdown in the caption of one in a quote', `> <table><caption>\n>\n> > *c*\n>\n> </caption><tr><td>a</td></tr></table>\n`, ['quote2 c', [[['a']]]]],
  ['in a centered part of the file, one cell to the left', `<div align="center">\n\n<table><tr><td>\n\n**a**\n\n</td><td align="left">\n\nb\n\n</td></tr></table>\n\n</div>\n`, [[[['center a'], ['left b']]]]],
  ['its end, and that of a cell, at the end of a line of Markdown', `<table><tr><td>\n\n**a** b</td><td>\n\n- c</td></tr></table>\n\n# Next\n`, [[[['a b'], ['bullet c']]], 'h1 Next']],
  ['tags in the middle of a line of Markdown, and Markdown behind them', `<table><tr><td>\n\na</td><td>b *c*\n\n\`</td>\` d\n\n</td></tr></table> *e*\n\nf\n`, [[[['a'], ['b c', '</td> d']]], '*e*', 'f']],
  ['a cell of HTML beside ones of Markdown, rows of other lengths, a title over them', `<table>\n<tr><th>Title</th></tr>\n<tr><td>\n\na\n\n</td><td>b</td><td>\n\nc\n\n</td></tr>\n<tr><td>\n\nd\n\n</td></tr>\n</table>\n\nend\n`, [[[['Title']], [['a'], ['b'], ['c']], [['d']]], 'end']],
  ['a script and a comment with tags of a table in them', `<table><tr><td>\n\na\n\n<div><script>x = "</td></table>"</script></div>\n\nb\n\n<!-- </table> -->\n\n</td><td>c</td></tr></table>\n\nd\n`, [[[['a', 'b'], ['c']]], 'd']],
  ['one of HTML in a cell for the layout', `<table><tr><td>\n\na\n\n<table>\n<tr><td>b</td><td>c</td></tr>\n</table>\n\n</td><td>d</td></tr></table>\n`, [[[['a', [[['b'], ['c']]]], ['d']]]]],
  ['a row of Markdown with the end of the cell behind it', `<table><tr><td>\n\n| a | b |\n|---|---|\n| 1 | 2 |</td><td>c</td></tr></table>\n\nd\n`, [[[[[[['a'], ['b']], [['1'], ['2']]]], ['c']]], 'd']],
  ['the end of a cell in a heading, and in HTML of an item', `<table><tr><td>\n\n## a</td><td>\n\n- b\n\n  <div>c</div></td></tr></table>\n\nd\n`, [[[['h2 a'], ['bullet b', 'in1 c']]], 'd']],
  ['a table in a `<pre>`, where nothing is Markdown', `<table><tr><td>\n\n<pre><table><tr><td>\n\n**a**\n\n</td></tr></table></pre>\n\n</td></tr></table>\n`, [[[['\n\n**a**\n']]]]],
  ['one that begins in a `<pre>`, which ends in its cell', `<pre><table><tr><td>\n\n<table><tr><td>\n\n**a**\n\n</td></tr></table></pre>\n\n*b*\n\n</td></tr></table>\n`, [[[['**a**']]], 'b']],
  ['code that never ends, blank lines behind it', `- <table><tr><td>\n\n  ${T3}\n  a\n\n\nb\n`, ['bullet ', [[['code() a']]], 'b']],
  ['a space that does not break, and columns, between the tags', `<table>\n&nbsp;<colgroup><col width="50%"></colgroup>\n<tr><td>\n\n**a**\n\n</td></tr>\n</table>\n`, [[[['a']]]]],
  ['its end in code behind another', `<table><tr><td>\n\na</td><td>b \`</td>\` c</td></tr></table>\n\nd\n`, [[[['a'], ['b </td> c']]], 'd']],
  // (and what cannot be cut is shown in pieces)
  ['a tag before the marks that close a heading', `<table><tr><td>\n\n## a</td><td>b ##\n\nc\n\n</td></tr></table>\n`, [[[['']]], 'h2 a</td><td>b', 'c']],
  ['a tag on two lines of a quote', `<table><tr><td>\n\n> a</td><td\n> class="x">b</td></tr></table>\n`, [[[['']]], 'quote1 a</td>b</tr></table>']],
  ['a tag in an item that goes on', `<table><tr><td>\n\n- a</td><td>\n\n  b\n\n</td></tr></table>\n`, [[[['']]], 'bullet a</td><td>', 'in1 b']],
  ['what would begin an item behind a tag', `<table><tr><td>\n\na</td><td>- b</td></tr></table>\n`, [[[['']]], 'a</td>- b</tr></table>']],
  ['what would be a heading behind a tag, in one that never ends', `<table><tr><td>\n\na</td><td># b\n`, [[[['']]], 'a</td><td># b']],
  ['an indented table in a cell', '<table>\n  <tr>\n    <td>\n      <table>\n        <tr>\n          <td>\n\nb\n\n</td></tr>\n      </table>\n    </td>\n    <td>d</td>\n  </tr>\n</table>\n', [[[[[[['b']]]], ['d']]]]],
  ['a table in no cell of another', '<table>\n<tr><td>\n\nc\n\n</td></tr>\n<table><tr><td>\n\n**a**\n\n</td></tr></table>\n</table>\n', [[[['']]], 'c', [[['a']]]]],
  ['a row of Markdown with a tag in its last cell', '<table><tr><td>\n\n| a |\n|---|\n| b</td></tr></table>\n', [[[['']]], [[['a']], [['b</td></tr></table>']]]]],
  ['a table in a line of a cell', '<table><tr><td>\n\na <table><tr><td>b</td></tr></table></td><td>c</td></tr></table>\n', [[[['a b'], ['c']]]]],
  ['the end of another kind of cell, and of a row in a caption', '<table><caption>\n\n**a**\n\n</tr>\n\n**b**\n\n</caption><tr><th>\n\nc\n\n</td>\n\nd\n\n</th></tr></table>\n', ['a', 'b', [[['c', 'd']]]]],
  ['a cell to the left, as all are', `<table><tr><td align="left">\n\na\n\n| b |\n|---|\n\n</td></tr></table>\n`, [[[['a', [[['b']]]]]]]],
  ['code with the end of what is around the table in it', `<div align="center">\n\n<table><tr><td>\n\n\`</div>\`\n\n${T3}\n</div>\n${T3}\n\n</td></tr></table>\n\na\n\n</div>\n`, [[[['center </div>', 'code() </div>']]], 'center a']],
  ['an item in the caption of one in an item', `- <table><caption>\n\n  - a\n\n    b\n\n  </caption><tr><td>c</td></tr></table>\n`, ['bullet ', 'bullet a', 'in2 b', [[['c']]]]],
  ['tables in tables', `${'<table><tr><td>\n\n'.repeat(6)}a\n\n${'</td></tr></table>\n\n'.repeat(6)}`, inTables(5)],
  ['items that begin with a quote or with code', `<table><tr><td>\n\n- > a\n  >\n  > b\n- ${T3}js\n  c\n  ${T3}\n\n  d\n\n</td><td>\n\n- e\n\n  3. > > ## f\n\n> - > g\n\n- [ ] > h\n\n</td></tr></table>\n`, [[[['bullet begins1 quote1 in1 a', 'quote1 in1 b', 'bullet in1 code(js) c', 'in1 d'], ['bullet e', 'h2 number1 begins2 quote2 in2 f', 'bullet begins1 quote2 in1 g', 'bullet ☐', 'quote1 in1 h']]]]],
  ['the same in an item that begins with the table, in a quote', `- > <table><tr><td>\n  >\n  > - > a\n  > - b\n  >\n  > </td></tr></table>\n- c\n`, ['bullet ', [[['bullet begins1 quote1 in1 a', 'bullet b']]], 'bullet c']],
  ['a rule as the first line, and one behind it', '---\n\na: 1\n\n<table><tr><td>\n\n**b**\n\n</td></tr></table>\n\n---\n\nc\n', ['rule', 'a: 1', [[['b']]], 'rule', 'c']],
  ['front matter before it', '---\na: 1\n---\n<table><tr><td>\n\n---\n\nb\n\n---\n\n</td></tr></table>\n', [[[['rule', 'b', 'rule']]]]],
  ['addresses, and code with a bar in a table of Markdown', '<table><tr><td>\n\n<http://a.x/b> http://a.x/c\n\n| `a\\|b` | `c\\\\|d` |\n|---|---|\n\n</td></tr></table>\n', [[[['http://a.x/b http://a.x/c', [[['a|b'], ['c\\|d']]]]]]]],
  // (what no table shows in its place stays one piece below the other, as it was)
  ['in pieces in an item that begins with it', '- > <table>\n  >\n  > a\n  >\n  > <tr><td>\n  >\n  > - > b\n  >\n  > </td></tr></table>\n- c\n', ['bullet ', 'quote1 in1 a', 'bullet1 begins1 quote2 in2 b', 'bullet c']],
  ['Markdown in the table and in no cell', `<table>\n\n**not in a cell**\n\n<tr><td>\n\nx\n\n</td></tr></table>\n\nend\n`, ['not in a cell', 'x', 'end']],
  ['one that never ends, with Markdown in no cell, before another', `<table>\n\na\n\n<table><tr><td>\n\nx\n\n</td></tr></table>\n`, ['a', [[['x']]]]],
  ['text in the table and in no cell', `<table>\n<tr><td>\n\na\n\n</td></tr>\nnote\n<tr><td>\n\nb\n\n</td></tr></table>\n`, [[[['']]], 'a', 'note', 'b']],
  ['a hidden cell', `<table><tr><td hidden>\n\na\n\n</td><td>\n\nb\n\n</td></tr></table>\n`, ['a', 'b']],
  ['a footnote defined in a cell ends the table', `<table><tr><td>\n\na[^n]\n\n[^n]: note\n\nb\n\n</td></tr></table>\n`, [[[['anote1(note)']]], 'b']],
  ['a sign that stands for Markdown in the save', `<table><tr><td>\n\na \uE000 b\n\n</td></tr></table>\n`, [[[['']]], 'a \uE000 b']],
  ['a cell that ends in the middle of an item', `<table><tr><td>\n\n- a</td></tr></table>\n  - b\n- c\n`, [[[['']]], 'bullet a</td></tr></table>', 'bullet1 b', 'bullet c']],
  ['a hidden table', `<table hidden><tr><td>\n\nx\n\n</td></tr></table>\n`, ['x']],
  ['a tag of a table in a line, in code, in a comment', `a <table> b\n\n${T3}\n<table>\n${T3}\n\n<!-- <table><tr><td> -->\n\nc\n`, ['a <table> b', 'code() <table>', 'c']],
]
const form = (part: string) => FORMS.find(([n]) => n.startsWith(part))![1]

describe('a table of HTML with Markdown in its cells', () => {
  for (const [name, md, want] of FORMS)
    test(`is one table: ${name}`, async () => {
      expect(shown(markdownParas(md))).toEqual(want)
      for (const text of [md, md.replace(/\r?\n/g, '\r\n'), md.trimEnd()]) {
        const d = await open(text)
        expect(await save(text, d)).toMatchObject({ text, lost: [] })
        d.close()
      }
    })

  // an item or a quote that begins with one, also with one that is no table to a page; `END`: typed on, in the file's last line
  const inItem = (mark: string) => (md: string) => `${mark}${md.trimEnd().replace(/\n(?=.)/g, `\n${' '.repeat(mark.length)}`)}\n`
  const inQuote = (md: string) => `${md.trimEnd().replace(/^/gm, '> ')}\n`
  const AROUND: [string, (md: string) => string][] = [['an item', inItem('- ')], ['a numbered item', inItem('1. ')], ['a quote', inQuote], ['a quote in an item', (md) => inItem('- ')(inQuote(md))]]
  for (const [name, around] of AROUND)
    test(`is saved as it was at the start of ${name}, by itself and when something else is edited`, async () => {
      const others = [`<table>\n<tr style="display:none"><td>\n\na\n\n</td></tr>\n<tr><td>\n\nb\n\n</td></tr></table>\n`, `<table>\n<td>\n\na\n\n</td>\n</table>\n`, `<table>\n\n<tr><td>\n\na \uE000\n\n</td></tr></table>\n`, ...['select><option', 'template'].map((e) => `<table>\n\n<tr><td><${e}>\n\na\n\n</${e.split('<').at(-1)}></td></tr></table>\n`)]
      for (const md of [...FORMS.map(([, md]) => md).filter((md) => md.startsWith('<table')), ...others]) {
        const text = `${around(md.replace(/\r/g, ''))}\n<!-- -->\n\nEND\n`
        const d = await open(text)
        expect(await save(text, d)).toMatchObject({ text, lost: [] })
        const [last, p] = all(d).at(-1)!
        opInsert(d.ed, sel(d, last, tx(p).length), 'z')
        const { text: now, lost } = await save(text, d)
        expect([text, changes(text, now), lost]).toEqual([text, ['-END', '+ENDz'], []])
        d.close()
      }
    }, 60_000)
})

type Edit = (d: D) => unknown
const at = (d: D, word: string, n = 0) => {
  const [pa, o] = place(d, word, n)
  return sel(d, pa, o)
}
const type = (word: string, n: number, text: string): Edit => (d) => opInsert(d.ed, at(d, word, n), text)
const enter = (word: string, n: number, text: string): Edit => (d) => {
  const s = at(d, word, n)
  opEnter(d.ed, s)
  opInsert(d.ed, sel(d, s.a.pa.replace(/\d+$/, (k) => String(+k + 1)), 0), text)
}
const tableOp = (word: string, kind: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol' | 'delTable'): Edit => (d) => {
  at(d, word)
  d.ed.tableOp(kind)
}
const over = (d: D, a: string, b: string) => {
  const [[x, i], [y, j]] = [place(d, a), place(d, b)]
  return sel(d, x, i, y, j)
}
const merge = (a: string, b: string): Edit => (d) => {
  over(d, a, b)
  d.ed.mergeCells()
}

/** the lines `now` has in the place of others of `was`: `-` one that is gone, `+` a new one */
function changes(was: string, now: string): string[] {
  const [a, b] = [was.split('\n'), now.split('\n')]
  let i = 0
  while (i < a.length && i < b.length && a[i] === b[i]) i++
  let k = 0
  while (k < a.length - i && k < b.length - i && a[a.length - 1 - k] === b[b.length - 1 - k]) k++
  return [...a.slice(i, a.length - k).map((l) => `-${l}`), ...b.slice(i, b.length - k).map((l) => `+${l}`)]
}

const [CODE, COLUMNS, LISTS, BADGES, ITEM, QUOTE, NESTED, OPEN, NOTES, MIXED] = ['code in', 'two columns', 'a header', 'badges', 'in an item', 'in a quote', 'one in a cell', 'one that never', 'footnotes', 'HTML and'].map(form)

const PICTURE = '<table><tr><td>\n\na\n\n<img src="a.png" alt="w">\n\n</td></tr></table>\n'
const JSON_CODE = ['', `${T3}json`, '{', '  "id": 10,', '', '  "x": "<td>"', '}', T3, '']

describe('saved after an edit', () => {
  const EDITS: [name: string, md: string, edit: Edit, lines: string[]][] = [
    ['text in Markdown', CODE, type('here', 4, '!'), ['-**Markdown** _here_. (Blank lines needed)', '+**Markdown** _here!_. (Blank lines needed)']],
    ['text in code', CODE, type('"id"', 0, 'X'), ['-  "id": 10,', '+  X"id": 10,']],
    ['text in HTML', CODE, type('200', 3, '!'), ['-<td> 200 </td>', '+<td> 200! </td>']],
    ['text that looks like a tag', CODE, type('here', 4, '</td>'), ['-**Markdown** _here_. (Blank lines needed)', '+**Markdown** _here\\</td\\>_. (Blank lines needed)']],
    ['a new paragraph', BADGES, enter('left', 4, 'new'), ['+new', '+']],
    ['a new item', LISTS, enter('two', 3, 'three'), ['+3. three']],
    ['a new row takes the look of the one it stands by', CODE, tableOp('200', 'rowBelow'), ['+<tr><td></td><td>', '+', `+${T3}json`, `+${T3}`, '+', '+</td></tr>']],
    ['a row deleted', CODE, tableOp('Markdown', 'delRow'), ['-<tr>', '-<td> 400 </td>', '-<td>', '-', '-**Markdown** _here_. (Blank lines needed)', '-', '-</td>', '-</tr>']],
    ['a column', COLUMNS, tableOp('Fast', 'colRight'), ['+<td width="50%"></td>']],
    ['a column deleted', COLUMNS, tableOp('Fast', 'delCol'), ['-<td width="50%" valign="top">', '-', '-### Fast', '-', '-It is quick.', '-![a](p.png)', '-', '-</td>']],
    ['the table deleted', `x\n\n${COLUMNS}\ny\n`, tableOp('Fast', 'delTable'), COLUMNS.split('\n').map((l) => `-${l}`)],
    ['two cells merged, one of HTML', CODE, merge('400', 'Markdown'), ['-<td> 400 </td>', '-<td>', '+<td colspan="2"> 400 ']],
    ['two cells of Markdown merged', CODE, merge('id', 'Markdown'), ['-<td>', ...JSON_CODE.map((l) => `-${l}`), '-</td>', '-</tr>', '-<tr>', '-<td> 400 </td>', '-<td>', '-', '-**Markdown** _here_. (Blank lines needed)', '-', '-</td>', '+<td rowspan="2">', ...JSON_CODE.map((l) => `+${l}`), '+**Markdown** _here_. (Blank lines needed)', '+', '+</td>', '+</tr>', '+<tr>', '+<td> 400 </td>']],
    ['in a centered block', BADGES, type('left', 4, 'x'), ['-left', '+leftx']],
    ['in an item', ITEM, type('deep', 4, 'x'), ['-  - deep', '+  - deepx']],
    ['a new item in one', ITEM, enter('deep', 4, 'x'), ['+  - x']],
    ['in a quote', QUOTE, type('x', 1, 'z'), ['-> x **y**', '+> xz **y**']],
    ['in a quote of the cell', QUOTE, type('in', 2, 'z'), ['-> > in', '+> > inz']],
    ['beside a table in a cell', NESTED, type('d', 1, 'z'), ['-d', '+dz']],
    ['in a table that never ends', OPEN, type('c', 1, 'z'), ['-c', '+cz']],
    ['beside a footnote and a reference', NOTES, type('and ', 4, 'x '), ['-[a][r] and [r] b[^n]', '+[a][r] and x [r] b[^n]']],
    ['outside, where a definition of a cell is used', NOTES, type('here', 0, 'x '), ['-[in] here[^m]', '+[in] x here[^m]']],
    ['HTML beside Markdown', MIXED, type('Text', 4, 'z'), ['-<table><tr><td>Text <b>x</b>', '+<table><tr><td>Textz <b>x</b>']],
    ['Markdown beside HTML', MIXED, type('and ', 4, 'z'), ['-and *md*', '+and z*md*']],
    ['HTML between Markdown', MIXED, type('low', 3, 'z'), ['-<sub>low</sub>', '+<sub>lowz</sub>']],
    ['a task', MIXED, type('done', 4, 'z'), ['-- [x] done', '+- [x] donez']],
    ['text with no blank line before the end of its cell', form('comments'), type('b', 1, 'z'), ['-b', '+bz']],
    ['CRLF', form('CRLF'), type('a', 1, 'z'), ['-**a**\r', '+**az**\r']],
    ['a line of code in CRLF', form('CRLF'), type('y', 1, 'z'), ['-y\r', '+yz\r']],
    ['a row between blank lines', form('blank lines'), type('b', 1, 'z'), ['-<td>b</td>', '+<td>bz</td>']],
    ['beside a picture', COLUMNS, type('quick', 5, 'er'), ['-It is quick.', '+It is quicker.']],
    ['beside a picture in a line of HTML', PICTURE, type('\uFFFC', 1, 'z'), ['-<img src="a.png" alt="w">', '+<img src="a.png" alt="w">z']],
    ['two cells with pictures merged', '<table><tr><td>\n\n![a](a.png) a\n\n</td><td>\n\n![b](b.png) b\n\n</td></tr></table>\n', merge('a', 'b'), ['-<table><tr><td>', '-', '-![a](a.png) a', '-', '-</td><td>', '+<table><tr><td colspan="2">', '+', '+![a](a.png) a']],
    ['behind what would be front matter', form('what would be'), type('y', 1, 'z'), ['-y', '+yz']],
    ['with spaces in the blank lines', ITEM.replace(/\n\n/g, '\n  \n'), type('deep', 4, 'x'), ['-  - deep', '+  - deepx']],
    ['in a centered part of the file', form('in a centered part'), type('b', 1, 'z'), ['-b', '+bz']],
    ['a row in one that never ends: its tags are not indented behind a blank line', '<table>\n    <tr>\n    <td>\n\nb\n', tableOp('b', 'rowBelow'), ['+<tr><td></td></tr>', '+']],
    ['beside a picture with an address only the file may name', '<table><tr><td>\n\nx ![a](file:///a.png)\n\n</td></tr></table>\n', type('x', 1, 'z'), ['-x ![a](file:///a.png)', '+xz ![a](file:///a.png)']],
    ['text that reads as a definition of what another cell says', '<table><tr><td>\n\na\n\n</td><td>\n\n[x] b\n\n</td></tr></table>\n', type('a', 0, '[x]: '), ['-a', '+\\[x\\]: a']],
    ['in the caption of one in a quote', form('Markdown in the caption'), type('c', 1, 'z'), ['-> > *c*', '+> > *cz*']],
    ['the end of a cell at the end of a line of Markdown', form('its end'), type('b', 1, 'z'), ['-**a** b</td><td>', '+**a** bz</td><td>']],
    ['Markdown between tags on its line', form('tags in the middle'), type('b', 1, 'z'), ['-a</td><td>b *c*', '+a</td><td>bz *c*']],
    ['a row of Markdown with a tag behind it', form('a row of'), type('c', 1, 'z'), ['-| 1 | 2 |</td><td>c</td></tr></table>', '+| 1 | 2 |</td><td>cz</td></tr></table>']],
    ['beside a `<pre>` with an indented tag', '<table><tr><td>\n\na\n\n</td><td>\n\n<pre>b\n\n    <b>c</b></pre>\n\n</td></tr></table>\n', type('a', 1, 'z'), ['-a', '+az']],
    ['the table deleted, with a tag in its code', '<table><tr><td>\n\n`<div>`\n\n</td></tr></table>\n\na\n', tableOp('<div>', 'delTable'), ['-<table><tr><td>', '-', '-`<div>`', '-', '-</td></tr></table>', '-']],
    ['a footnote at both its marks', NOTES, type(' c', 2, 'z'), ['-[^n] c[^M]', '+[^n] cz[^M]']],
    ['bold in a line between tags', '<table><tr><td>\n\n---\n<kbd>\na b\n</kbd>\n\n---\n\n</td></tr></table>\n', (d) => (over(d, 'a', ' b'), d.ed.toggle('b')), ['-a b', '+<strong>a</strong> b']],
    ['a cell with too few beside it', form('a cell of HTML'), type('c', 1, 'z'), ['-c', '+cz']],
    ['code in a centered part of the file', '<div align="center">\n\n<table><tr><td>\n\n```\na\n```\n\n</td></tr></table>\n\n</div>\n', type('a', 1, 'z'), ['-a', '+az']],
    ['a new row under centered Markdown', '<table><tr><td align="center">\n\n- a\n\n</td></tr></table>\n', (d) => { at(d, 'a'); d.ed.tableOp('rowBelow'); opInsert(d.ed, sel(d, '0.1.0.0', 0), 'b') }, ['+</td></tr><tr><td align="center">', '+', '+- b', '+']],
    ['beside code that never ends', '- <table><tr><td>a</td><td>\n\n  ```\n  b\n\nc\n', type('a', 1, 'z'), ['-- <table><tr><td>a</td><td>', '+- <table><tr><td>az</td><td>']],
    ['two cells merged, one with a footnote', '<table><tr><td>\n\na[^n]\n\n</td><td>\n\nb\n\n</td></tr></table>\n\n[^n]: x\n', merge('a', 'b'), ['-<table><tr><td>', '-', '-a[^n]', '-', '-</td><td>', '+<table><tr><td colspan="2">', '+', '+a[^n]']],
    ['code to the left in a centered part of the file', '<div align="center">\n\n<table><tr><td align="left">\n\n```\na\n```\n\n</td></tr></table>\n\n</div>\n', type('a', 1, 'z'), ['-a', '+az']],
    ['a new column beside a tag in a line of Markdown', '<table><tr>\n<td>a\n\nb<td> c\n</tr></table>\n', tableOp('b', 'colRight'), ['-b<td> c', '+b', '+', '+<td></td>', '+<td>', '+', '+ c']],
    ['a row deleted before the definition of a link, in one that never ends', '<table>\n<tr><td>\n\na\n\n</td></tr>\n<tr><td>\n\nb\n\n</td>\n</tr>\n\n[r]: http://e.x\n', tableOp('b', 'delRow'), ['-<tr><td>', '-', '-b', '-', '-</td>', '-</tr>']],
    ['beside an indented table in a cell', form('an indented table'), type('d', 1, 'z'), ['-    <td>d</td>', '+    <td>dz</td>']],
    ['a cell emptied', '<table><tr><td>\n\n**a**\n\n</td><td>b</td></tr></table>\n', (d) => opDelete(d.ed, sel(d, '0.0.0.0', 0, '0.0.0.0', 1)), ['-**a**']],
    ['code merged into a cell aligned otherwise', `<table><tr><td>\n\na\n\n</td><td align="center">\n\n${T3}\nb\n${T3}\n\n</td></tr></table>\n`, merge('a', 'b'), ['-<table><tr><td>', '-', '-a', '-', '-</td><td align="center">', '+<table><tr><td colspan="2">', '+', '+a']],
    ['a heading right above a line of HTML made text', '<table><tr><td>\n\n# a\n<kbd>\nb\n</kbd>\n\n</td></tr></table>\n', (d) => (at(d, 'a'), d.ed.applyCanon('normal')), ['-# a', '+a', '+']],
    ['one of two tables', form('two, one'), type('a', 1, 'z'), ['-a', '+az']],
    ['an item that begins with a quote', form('items that begin'), type('a', 1, 'z'), ['-- > a', '+- > az']],
    ['one that begins with code', form('items that begin'), type('c', 1, 'z'), ['-  c', '+  cz']],
    ['a quote that an item of an item begins with', form('items that begin'), type('f', 1, 'z'), ['-  3. > > ## f', '+  3. > > ## fz']],
    ['one more such item', form('the same in an item'), enter('a', 1, 'd'), ['+  > - > d']],
    ['numbers in place of bullets', form('the same in an item'), (d) => (at(d, 'a'), d.ed.toggleList('number')), ['-  > - > a', '+  > 1. > a']],
    ['code made an item of a cell to the right', `<table><tr><td align="right">\n\n${T3}\na\n${T3}\n\n</td></tr></table>\n`, (d) => (at(d, 'a'), d.ed.toggleList('number')), [`-${T3}`, '-a', `-${T3}`, `+1. ${T3}`, '+   a', `+   ${T3}`]],
    ['an empty line in code of an item, in a table an item begins with', `- <table><tr><td>\n\n  - ${T3}\n    a\n    ${T3}\n\n  </td></tr></table>\n- b\n`, type('a', 1, '\n\nc'), ['+    ', '+    c']],
    ['text in the item that begins with a table, and in the table', '- <table><tr><td>\n\n  a\n\n  </td></tr></table>\n- b\n', (d) => (opInsert(d.ed, at(d, 'a', 1), 'z'), opInsert(d.ed, sel(d, '0', 0), 'x')), ['-- <table><tr><td>', '-', '-  a', '+- x', '+  <table><tr><td>', '+', '+  az']],
    ['a new row under an item in a cell with a color', '<table><tr><td style="color: red">\n\n- a\n\n</td></tr></table>\n', tableOp('a', 'rowBelow'), ['+</td></tr><tr><td style="color: red">', '+', '+-', '+']],
    ['the text between the tags of one in pieces that an item begins with', '- <table>\n\n  a\n\n  <tr><td>\n\n  - > b\n\n  </td></tr></table>\n- c\n', (d) => opDelete(d.ed, sel(d, '1', 0, '1', 1)), ['-- <table>', '-', '-  a', '-', '+-']],
    ['behind a rule that is the first line', form('a rule as the first'), type('b', 1, 'z'), ['-**b**', '+**bz**']],
    ['the text above a rule, which is the first line then', '<table><tr><td>\n\n---\n\na\n\n</td></tr></table>\n\n---\n\na: 1\n\n<table><tr><td>\n\nb\n\n</td></tr></table>\n\n---\n', tableOp('a', 'delTable'), ['-<table><tr><td>', '-', '----', '-', '-a', '-', '-</td></tr></table>', '-', '----', '+***']],
    ['the same in a cell, where nothing is front matter', '<table><tr><td>\n\nb\n\n---\na: 1\n---\n\n</td></tr></table>\n', (d) => opDelete(d.ed, sel(d, '0.0.0.0', 0, '0.0.0.0', 1)), ['-b', '-']],
    ['text joined to an address', '<table><tr><td>\n\na http://a.x/b\n\n</td></tr></table>\n', type('http', 12, 'z'), ['-a http://a.x/b', '+a <http://a.x/b>z']],
    ['beside an address and code with a bar', form('addresses'), type('http', 12, ' z'), ['-<http://a.x/b> http://a.x/c', '+<http://a.x/b> z http://a.x/c']],
    ['beside a table in the cell with nothing but a table of Markdown in it', '<table><tr><td>\n\na\n\n<table><tr><td>\n\n| b |\n|---|\n\n</td></tr></table>\n\n</td></tr></table>\n', type('a', 1, 'z'), ['-a', '+az']],
  ]
  for (const [name, md, edit, lines] of EDITS)
    test(name, async () => {
      const d = await open(md)
      await edit(d)
      const { text, lost } = await save(md, d)
      expect([changes(md, text), lost]).toEqual([lines, []])
      const again = await open(text)
      expect(says(again.st.blocks)).toEqual(says(d.st.blocks))
      again.close()
      d.close()
    })

  test('what cannot be kept is named', async () => {
    const cases: [string, Edit, string[]][] = [
      // the definition of a link outside goes with the row
      [NOTES, tableOp(' c', 'delCol'), ['content']],
      // the same, where the link is in a cell of another table
      ['<table><tr><td>\n\na\n\n[in]: http://in.x\n\n</td><td>b</td></tr></table>\n\n<table><tr><td>\n\n[in] c\n\n</td></tr></table>\n', tableOp('a', 'delCol'), ['content', 'format']],
      // twice the same is said once
      ['<table><tr><td>\n\na\n\n[in]: http://in.x\n\n</td><td>\n\n[in] c\n\n</td><td>\n\n[in] c\n\n</td></tr></table>\n', (d) => opInsert(d.ed, (tableOp('a', 'delCol')(d), at(d, 'c', 1)), 'x'), ['content']],
      // two numbered lists in one cell are one that goes on
      ['<table><tr><td>\n\n1. a\n\n</td><td>\n\n1. b\n\n</td></tr></table>\n', merge('a', 'b'), ['html']],
      // text in the middle stands at the left in the cell it is merged into
      ['<table><tr><td>\n\na\n\n</td><td align="center">\n\nb\n\n</td></tr></table>\n', merge('a', 'b'), ['format']],
      ['<table><tr><td>\n\na\n\n</td><td align="center">\n\n| b |\n|---|\n\n</td></tr></table>\n', (d) => (sel(d, '0.0.0.0', 0, '0.0.1.1', 0), d.ed.mergeCells()), ['format']],
      // the same of two cells is said once
      ['<table><tr><td>\n\na\n\n</td><td>\n\na\n\n</td></tr></table>\n', (d) => { for (const pa of ['0.0.0.0', '0.0.1.0']) d.ed.setPara({ align: 'right' } as any, {} as any, sel(d, pa, 0)) }, ['format']],
      // the size of a paragraph that is not the first in its cell
      ['<table><tr><td>\n\na\n\nb\n\n</td></tr></table>\n', (d) => (sel(d, '0.0.0.1', 0, '0.0.0.1', 1), d.ed.setSize(20)), ['format']],
      // a new item above the second paragraph of a quote begins with it in the file
      ['<table><tr><td>\n\n- > a\n  >\n  > b\n\n</td></tr></table>\n', (d) => opEnter(d.ed, at(d, 'a', 1)), ['format']],
      // a comment goes with its cell
      ['<table><tr><td>\n\na\n\n<!-- c -->\n\n</td><td>b</td></tr></table>\n', tableOp('a', 'delCol'), ['html']],
    ]
    for (const [md, edit, what] of cases) {
      const d = await open(md)
      await edit(d)
      expect([md, (await save(md, d)).lost.map((l) => l.what)]).toEqual([md, what] as never)
      d.close()
    }
  })

  test('a copy of the table is a table of Markdown, and what a line of a cell cannot hold is named', async () => {
    const md = `<table><tr><td>\n\n${T3}\na\n${T3}\n\n</td><td>b</td></tr></table>\n\nEnd\n`
    const d = await open(md)
    const c = data()
    const [end] = place(d, 'End')
    d.ed.copy(sel(d, '0.0.0.0', 0, end, 0), c, false)
    await d.settle()
    d.ed.pasteRich(sel(d, end, 3), c)
    await Bun.sleep(1)
    const { text, lost } = await save(md, d)
    expect([text.slice(text.indexOf('End')), lost.map((l) => l.what)]).toEqual(['End\n\n| `a` | b |\n| --- | --- |\n', ['format']])
    d.close()
  })

  for (const [what, cell] of [['a rule', 'a\n\n---'], ['an item', '- a'], ['a heading', '# a']]) test(`${what} in a cell of the copy is named too`, async () => {
    const md = `<table><tr><td>\n\n${cell}\n\n</td><td>b</td></tr></table>\n\nEnd\n`
    const d = await open(md)
    const c = data()
    const [end] = place(d, 'End')
    d.ed.copy(sel(d, '0.0.0.0', 0, end, 0), c, false)
    await d.settle()
    d.ed.pasteRich(sel(d, end, 3), c)
    await Bun.sleep(1)
    expect((await save(md, d)).lost.map((l) => l.what)).toContain('format')
    d.close()
  })

  test('a footnote stays while a mark of it is left in a cell, and goes with the last', async () => {
    const md = 'a[^n]\n\n<table><tr><td>\n\nb[^n]\n\n</td><td>c</td></tr></table>\n\n[^n]: the note\n'
    const d = await open(md)
    const [pa] = place(d, 'a')
    opDelete(d.ed, sel(d, pa, 1, pa, 2))
    expect(await save(md, d)).toMatchObject({ text: md.replace('a[^n]', 'a'), lost: [] })
    const [pb] = place(d, 'b')
    opDelete(d.ed, sel(d, pb, 1, pb, 2))
    expect((await save(md, d)).text).toBe('a\n\n<table><tr><td>\n\nb\n\n</td><td>c</td></tr></table>\n')
    d.close()
  })

  test('Markdown cut from a cell is written as what it is put into: HTML, or Markdown', async () => {
    const md = '<table><tr><td>\n\n**a** b\n\n- c\n\n</td><td>d</td></tr></table>\n\ne\n'
    for (const [to, want] of [['d', '<table><tr><td>\n\nb\n\n- c\n\n</td><td><strong>a</strong>d</td></tr></table>\n\ne\n'], ['e', '<table><tr><td>\n\nb\n\n- c\n\n</td><td>d</td></tr></table>\n\n**a**e\n']] as const) {
      const d = await open(md)
      const c = data()
      const [pa] = place(d, 'a')
      d.ed.copy(sel(d, pa, 0, pa, 1), c, true)
      await d.settle()
      d.ed.pasteRich(at(d, to), c)
      await Bun.sleep(1)
      const { text, lost } = await save(md, d)
      expect([to, text, lost]).toEqual([to, want, []] as never)
      d.close()
    }
  })
})

describe('elsewhere', () => {
  test('one in a footnote is a table, where nothing is the mark of a footnote', async () => {
    const md = 'a[^n]\n\n[^n]: x\n\n    <table><tr><td>\n\n    b [^n]\n\n        c\n\n    </td></tr></table>\n'
    const [{ runs }] = markdownParas(md)
    expect(shown(runs.find((r) => r.note)!.note!.paras)).toEqual(['x', [[['b [^n]', 'code() c']]]])
    const d = await open(md)
    expect(await save(md, d)).toMatchObject({ text: md, lost: [] })
    d.close()
  })

  test('a link, and the outline, find a heading in a cell', async () => {
    const d = await open(`[to](#small) [again](#fast-1)\n\n# Fast\n\n${COLUMNS}`)
    expect(headingsIn(d.st.blocks).map(({ pa, p }) => [pa, tx(p)])).toEqual([['1', 'Fast'], ['2.0.0.0', 'Fast'], ['2.0.1.0', 'Small']])
    expect(['small', 'fast', 'fast-1', 'none'].map((n) => anchorPlace(d.st.blocks, n))).toEqual(['2.0.1.0', '1', '2.0.0.0', undefined])
    d.close()
  })

  test('the downloads have the table', async () => {
    const d = await open(CODE)
    const html = docxToHtml(d.st.blocks)
    expect([html.match(/<table/g)?.length, html.match(/<td/g)?.length]).toEqual([1, 6])
    expect(html).toContain('<td><strong>Markdown</strong> <em>here</em>. (Blank lines needed)</td>')
    // the Word file, opened again
    const word = await d.reopen()
    expect(says(word.st.blocks).map((x) => x.replace('code ', ''))).toEqual(says(d.st.blocks).map((x) => x.replace('code ', '')))
    word.close()
    d.close()
  })

  test('the Markdown download keeps the lines of a cell, and the bars in its code', async () => {
    const d = await open('<table><tr><td>\n\n- > a\n\nb<br>c\n\n</td><td>\n\n`d\\|e`\n\n| `f\\\\|g` |\n|---|\n\n</td></tr></table>\n')
    const md = docxToMarkdown(d.st.blocks)
    expect(md).toBe('| • a<br>b<br>c | `d\\\\|e`<br>**`f\\\\|g`** |\n| --- | --- |\n')
    d.close()
  })

  test('an item that begins with a quote, and that with a tag or a comment, keeps its first line', async () => {
    for (const md of ['- > <div align="center">\n  >\n  > a\n  >\n  > </div>\n\nend\n', 'b\n- > <div>\n  >\n  > a\n\nend\n', '- > <div>\n  >\n  > - > a\n  >\n  > </div>\n- b\n', 'b\n<!-- c -->\n3. > a\n', '1. > > <!-- c -->\n   > >\n   > > a\n2. b\n\nend\n']) {
      const d = await open(md)
      expect(await save(md, d)).toMatchObject({ text: md, lost: [] })
      opInsert(d.ed, at(d, 'a', 1), 'z')
      const { text, lost } = await save(md, d)
      expect([text, lost]).toEqual([md.replace('> a', '> az'), []])
      d.close()
    }
  })

  test('a file with such a table says that it is another document than before, and no other does', async () => {
    const cases: [string, boolean][] = [
      [CODE, true],
      [form('blank lines'), true],
      [ITEM, true],
      ['<table>\n<tr><td>a</td></tr>\n</table>\n\nb\n', false],
      [form('Markdown in the table'), false],
      ['| a |\n|---|\n| b |\n', false],
    ]
    for (const [md, anew] of cases) {
      const doc = await DocumentClient.open(new File([md], 'a.md'), { worker: false })
      expect([md, !!doc.info?.readCells, needsRev(doc.info) >= MARKDOWN_CELLS_REV]).toEqual([md, anew, anew])
      doc.destroy()
    }
  })

  test('a room: edits in cells come together, and a copy that joins from a snapshot holds the same document', async () => {
    const hub = new CollabHub()
    const file = () => new File([`${COLUMNS}\n${CODE}`], 'a.md')
    const join = async (name: string, base = 0) => {
      const client = await DocumentClient.open(file(), { worker: false })
      const host = await docxHost(client)
      const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name }, base })
      for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await Bun.sleep(5)
      expect([name, collab.status, collab.session.error]).toEqual([name, 'live', undefined] as never)
      return { client, host, collab }
    }
    type Copy = Awaited<ReturnType<typeof join>>
    const settled = async (copies: Copy[]) => {
      for (let i = 0; i < 300; i++) {
        await Bun.sleep(10)
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => !c.collab.pending) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const digest = async (c: Copy) => {
      await docxWritten(c.host)
      return c.client.direct('collab.digest')
    }
    const a = await join('Ann')
    const b = await join('Bob')
    const put = (c: Copy, pa: string, text: string) => opInsert(c.host.editor, { a: { pa, o: 0 }, f: { pa, o: 0 } }, text)
    put(a, '0.0.0.1', 'Ann ')
    put(b, '0.0.1.0', 'Bob ')
    await settled([a, b])
    opEnter(b.host.editor, { a: { pa: '0.0.0.1', o: 4 }, f: { pa: '0.0.0.1', o: 4 } })
    put(a, '2.1.1.0', '// ')
    await settled([a, b])
    expect(await digest(a)).toBe(await digest(b))
    const server = await DocumentClient.open(file(), { worker: false })
    const snap = await compact(server, { batches: hub.rooms.get('r')!.log, fresh: () => DocumentClient.open(file(), { worker: false }) })
    server.destroy()
    expect(snap.rev).toBe(OPS_REV)
    expect(hub.snapshot('r', snap)).toBe(true)
    const c = await join('Cy', snap.seq)
    put(a, '0.0.1.0', 'x')
    await settled([a, b, c])
    expect(says(c.host.st.blocks)).toEqual(says(a.host.st.blocks))
    expect([await digest(b), await digest(c)]).toEqual([await digest(a), await digest(a)])
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('a cell read again by itself adds no link definition to the file', () => {
    const { refs } = unitsOfSource('[x]\n').source
    unitsOfSource('[x]: y\n', { refs, marked: new Map(), notes: [], al: '', deep: 0 })
    expect(refs.defs.size).toBe(0)
  })

  test('a hostile file costs what its size does', () => {
    const cell = '<table><tr><td>\n\nx\n\n'
    const cases: [string, string, number][] = [
      ['one in another', cell.repeat(3000) + '</td></tr></table>\n\n'.repeat(3000), 1],
      ['never ended, with nothing in a cell', '<table>\n\nx\n\n'.repeat(3000), 3000],
      ['ended, with nothing in a cell', '<table>\n\nx\n\n</table>\n\n'.repeat(3000), 3000],
      ['a text in no cell, behind them all', `${'<table>\n\n'.repeat(20_000)}x\n`, 1],
      ['many', (cell + '</td></tr></table>\n\n').repeat(3000), 3000],
      ['ended in no cell, behind them all', `${'<table><tr><td>\n\nx\n\n</td></tr>\n\n<tr><td>\n\n'.repeat(3000)}</td></tr>\n\nx`, 1],
      ['cells', `<table><tr>${'<td>\n\nx\n\n'.repeat(3000)}`, 1],
    ]
    for (const [name, md, n] of cases) {
      const from = performance.now()
      expect([name, markdownParas(md).length]).toEqual([name, n])
      expect(performance.now() - from).toBeLessThan(5000)
    }
  }, 60_000)
})

// ---------------------------------------------------------------- random files and edits

let seed = 1
const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const pick = <T>(a: readonly T[]) => a[rnd(a.length)]
let made = 0
const w = () => `w${(made++).toString(36)}`
const ws = () => Array.from({ length: 1 + rnd(3) }, w).join(' ')
const words = () => pick([ws, ws, ws, () => `**${w()}** ${w()}`, () => `${w()} *${ws()}*`, () => `\`${w()}\` ${w()}`, () => `[${w()}](http://e.com/${w()} "T")`, () => `[${w()}][r] ${w()}`, () => `${w()}<br>${w()}`, () => `<kbd>${w()}</kbd> ${w()}`, () => `${w()}[^n] ${w()}`, () => `![${w()}](p.png) ${w()}`, () => `![${w()}](${PNG})`, () => `$${w()}$ ${w()}`])()
const block = (): string =>
  pick([
    words, words, words,
    () => `${ws()}\n${ws()}`,
    () => `${'#'.repeat(1 + rnd(6))} ${words()}`,
    () => `- ${words()}\n- ${words()}`,
    () => `1. ${words()}\n   - ${w()}\n2. ${w()}`,
    () => `- [ ] ${w()}\n- [x] ${w()}`,
    () => `- ${w()}\n- ## ${words()}\n\n  ${w()}\n- # ${w()}`,
    () => `1. ### ${words()}\n2. ${w()}`,
    () => `- > ${words()}\n- ${w()}`,
    () => `3. > ${words()}\n   >\n   > ${w()}\n4. ${w()}`,
    () => `- \`\`\`js\n  ${ws()}\n  \`\`\`\n- ${words()}`,
    () => `- ${w()}\n  - > ${words()}`,
    () => `> - > ${w()}\n> - ${w()}`,
    () => `\`\`\`js\n${ws()}\n\n  <td>${w()}</td>\n\`\`\``,
    () => `    ${ws()}`,
    () => `> ${words()}`,
    () => '---',
    () => `<!-- ${w()} -->`,
    () => `<p>${words()}</p>`,
    () => `<img src="a.png" alt="${w()}">`,
    () => `| ${w()} | ${w()} |\n|---|--:|\n| ${words()} | ${w()} |`,
  ])()
/** the tables made are this deep in others */
let depth = 0
/** one in a cell: not in one of those again */
const inner = (make: () => string): string => {
  if (depth) return w()
  depth++
  const out = make()
  depth--
  return out
}
/** what is in a cell: Markdown between blank lines (or none before its end tag), text of HTML, or both */
const inCell = () => {
  const md = () => `\n\n${Array.from({ length: 1 + rnd(3) }, block).join('\n\n')}\n\n`
  return pick([md, md, md, md, () => ws(), () => `${md().trimEnd()}`, () => `\n${md().trim()}\n`, () => `\n\n${ws()}\n\n${inner(table)}\n\n`, () => `\n${pick(['', '  ', '      '])}${inner(table)}\n`, () => `<b>${w()}</b> ${w()}`, () => `${ws()}${md()}`, () => `<p>${ws()}</p>${md()}`, () => '', () => `${md()}<p>${ws()}</p>\n`])()
}
/** a table of the file is shown in pieces */
let fell = false
const table = () => {
  const cols = 1 + rnd(3)
  const ends = rnd(8) > 0
  const pad = ends ? pick(['', '', '    ']) : ''
  const rows = Array.from({ length: 1 + rnd(3) }, (_, y) => {
    const tag = !y && !rnd(3) ? 'th' : 'td'
    return `${pad}<tr>\n${Array.from({ length: rnd(6) ? cols : 1 + rnd(cols) }, () => `${pad}<${tag}${pick(['', '', ' align="center"', ' width="50%"'])}>${inCell()}${ends ? `</${tag}>` : ''}`).join('\n')}${ends ? `\n${pad}</tr>` : ''}`
  })
  const gap = pick(['\n', '\n', '\n', '\n\n'])
  // (a row indented behind a blank line is code)
  if (pad && gap === '\n\n' && rows.length > 1) fell = true
  // (and so is one right behind a row of `|`)
  const text = rows.join(gap)
  return `<table>\n${pad ? text.replace(/\|(<\/t[dh]>)/g, '|\n$1') : text}\n</table>`
}
/** one that is no table to a page, or not all of one; its Markdown is as in no table: a row of `|` has nothing behind it */
const fallen = () => (fell = true) && pick([() => table().replace('<table>', '<table hidden>'), () => table().replace(/<td>/, '<td hidden>'), () => table().replace('<tr>', `${ws()}\n<tr>`), () => table().replace('<table>', `<table>\n\n${words()}\n`), () => table().replace(/<\/?tr>\n/g, '')])().replace(/\|(<\/t[dh]>)/g, '|\n$1')
const indented = (mark: string, text: string) => `${mark}${text.replace(/\n(?=[^\n])/g, `\n${' '.repeat(mark.length)}`)}`
const piece = () =>
  pick([
    table, table, table,
    () => `<div align="center">\n${table()}\n</div>`,
    () => `<details>\n<summary>${w()}</summary>\n\n${table()}\n\n</details>`,
    () => `- ${w()}\n\n  ${table().replace(/\n/g, '\n  ')}\n\n- ${w()}`,
    () => `> ${table().replace(/\n/g, '\n> ')}`,
    words, words,
    () => `- ${words()}\n- ${w()}`,
    () => `## ${ws()}`,
    fallen,
    () => indented(pick(['- ', '1. ']), pick([table, fallen])()),
  ])()
function file(): string {
  fell = false
  // (a rule as the first line begins no front matter but where what follows is that)
  let md = `${rnd(8) ? '' : pick(['---\n\n', `---\n\n${w()}: 1\n\n---\n\n`, `---\n${w()}: 1\n---\n\n`])}${Array.from({ length: 1 + rnd(3) }, piece).join('\n\n')}\n`
  if (md.includes('][r]')) md += '\n[r]: http://e.com/r "R"\n'
  if (md.includes('[^n]')) md += '\n[^n]: note\n'
  if (!rnd(6)) md = md.replace(/\n\n/g, () => `\n${pick(['', ' ', '\t'])}\n`)
  if (!rnd(6)) md = md.replace(/\n/g, '\r\n')
  return md
}

const data = () => {
  const h = new Map<string, string>()
  return { setData: (k: string, v: string) => void h.set(k, v), getData: (k: string) => h.get(k) ?? '', clearData: () => h.clear(), get types() { return [...h.keys()] }, files: [], items: [] } as unknown as DataTransfer
}

type Log = string[]
async function edit(d: D, log: Log, kinds: readonly string[]) {
  const paras = all(d)
  if (!paras.length) return
  const [pa, p] = pick(paras)
  const text = tx(p)
  const o = rnd(3) === 0 ? 0 : rnd(3) === 0 ? text.length : rnd(text.length + 1)
  const kind = pick(kinds)
  const note = (s: string) => void log.push(`${kind} ${s}`)
  if (kind === 'type') {
    const t = pick(['x', ' more', '*', '`', '# ', '- ', '1. ', '|', '<b>', '</td>', '</table>', '---', '> ', '    ', '[x]: y', '\\'])
    note(`${pa}@${o} ${JSON.stringify(t)}`)
    opInsert(d.ed, sel(d, pa, o), t)
  } else if (kind === 'enter') {
    note(`${pa}@${o}`)
    opEnter(d.ed, sel(d, pa, o))
    if (rnd(3)) opInsert(d.ed, d.ed.input.lastSel!, w())
  } else if (kind === 'back') {
    note(`${pa}@${o}`)
    opBackspace(d.ed, sel(d, pa, rnd(2) ? 0 : o))
  } else if (kind === 'forward') {
    note(`${pa}@${o}`)
    opDeleteForward(d.ed, sel(d, pa, rnd(2) ? text.length : o))
  } else if (kind === 'delete' || kind === 'cut') {
    const j = Math.min(paras.length - 1, paras.findIndex((x) => x[0] === pa) + rnd(3))
    const [pb, q] = paras[j]
    const b = pb === pa ? o + rnd(text.length - o + 1) : rnd(tx(q).length + 1)
    const s = sel(d, pa, o, pb, b)
    if (kind === 'delete') {
      note(`${pa}@${o}..${pb}@${b}`)
      opDelete(d.ed, s)
    } else {
      const c = data()
      if (!d.ed.copy(s, c, true)) return
      await d.settle()
      const [to, t] = pick(all(d))
      const at = rnd(tx(t).length + 1)
      note(`${pa}@${o}..${pb}@${b} to ${to}@${at}`)
      d.ed.pasteRich(sel(d, to, at), c)
      await Bun.sleep(1)
    }
  } else if (kind === 'mark') {
    note(`${pa}@${o}`)
    sel(d, pa, o, pa, text.length)
    d.ed.toggle(pick(['b', 'i', 'strike']))
  } else if (kind === 'list') {
    note(pa)
    d.ed.setPara({ list: pick(['bullet', 'number', 'none']) } as any, {} as any, sel(d, pa, 0))
  } else if (kind === 'heading') {
    // (a rule made a heading is a heading with no text, outside of tables too)
    if (p.ps.bBottom) return
    note(pa)
    sel(d, pa, 0)
    d.ed.applyCanon(pick(['h1', 'h3', 'normal']))
  } else if (kind === 'table') {
    if (!pa.includes('.')) return
    const op = pick(['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'delTable', 'rowBelow', 'delRow', 'merge'] as const)
    note(`${op} ${pa}`)
    if (op === 'merge') {
      const at = pa.split('.')
      const to = paras.find(([x]) => x === [...at.slice(0, -2), Number(at.at(-2)) + 1, 0].join('.'))
      if (!to) return
      sel(d, pa, 0, to[0], 0)
      d.ed.mergeCells()
    } else {
      sel(d, pa, 0)
      d.ed.tableOp(op)
    }
  }
  await d.settle()
}

/** what the page shows: every paragraph in the cell it stands in, a character at a time with the look a file holds */
const says = (blocks: any[]): string[] => {
  const out: string[] = []
  const walk = (list: any[], at: string) => {
    // (a cell with nothing but a rule: a table of Markdown has none, and one put in beside a rule has its line in each cell)
    const blank = at && list.every((b) => b.t === 'p' && !b.runs.some((r: any) => r.t !== 'text' || r.text.trim()))
    list.forEach((b, i) => {
      if (b.t === 'tbl') {
        b.rows.forEach((r: any, y: number) => r.cells.forEach((c: any, x: number) => walk(c.blocks, `${at}${y}.${x}: `)))
        out.push(`${at}table`)
        return
      }
      const chars = (b.runs as any[])
        .map((r) => (r.t === 'text' ? [...r.text].map((c: string) => (/\s/.test(c) ? ' ' : `${c}${+!!r.s.i}${+!!r.s.strike}${r.href && !bare(r.text, r.href) ? r.href : ''}`)).join('') : '\uFFFC'))
        .join('')
        .replace(/ *(\uFFFC) */g, '$1')
        .replace(/ +/g, ' ')
        .trim()
      if (chars) out.push(`${at}${b.code !== undefined ? 'code ' : ''}${b.lst ?? ''}${b.lst ? (b.ilvl ?? 0) : ''}${b.ps.outline !== undefined ? `h${b.ps.outline} ` : ''}${chars}`)
      // (text typed on a rule is written as the paragraph and then the rule, and as the paragraph where a rule follows; two rules are as one here)
      if (b.ps.bBottom && !blank && !(chars && list[i + 1]?.ps?.bBottom) && out.at(-1) !== `${at}rule`) out.push(`${at}rule`)
    })
  }
  walk(blocks, '')
  return out
}

/** all the look of the page there is, but the numbers of its paragraphs, and what is not seen in the file */
const exact = (blocks: any[], text: string): string => {
  const walk = (list: any[]): unknown =>
    list.map((b) =>
      b.t === 'tbl'
        ? b.rows.map((r: any) => r.cells.map((c: any) => [c.colSpan, c.rowSpan, walk(c.blocks)]))
        : [b.ps, b.lst, b.ilvl, b.code, b.runs.flatMap((r: any) => (r.t === 'text' ? [...r.text].map((c: string) => [c, r.s, r.href]) : [r.t]))],
    )
  return `${JSON.stringify(walk(blocks))}${text.replace(/\\</g, '').match(/<(?!br|\/?(?:p|t[rdh])\b)[!a-z][^>]*>/g)?.length} ${text.split('<!--').length}`
}

const ALL = ['type', 'type', 'type', 'enter', 'enter', 'back', 'back', 'forward', 'delete', 'cut', 'mark', 'list', 'heading', 'table', 'table', 'table'] as const

/** what is wrong with seed `s`; undefined: nothing. `loss`: told how often something was named as lost */
async function run(s: number, kinds: readonly string[], loss?: (what: string) => void): Promise<string | undefined> {
  seed = s * 7919 + 13
  made = 0
  rnd(10)
  const md = file()
  const log: Log = []
  const told = (what: string, out: string) => `seed ${s}, ${what}: ${JSON.stringify(md)} ${log.join(' ; ')} -> ${JSON.stringify(out)}`
  const d = await open(md)
  try {
    const clean = await save(md, d)
    if (clean.text !== md || clean.lost.length) return told(`unedited ${JSON.stringify(clean.lost)}`, clean.text)
    // a letter put into a word: nothing but its line is another one
    const words = all(d).filter(([, p]) => /w[a-z0-9]/.test(tx(p)))
    if (words.length) {
      const [pa, p] = pick(words)
      opInsert(d.ed, sel(d, pa, tx(p).search(/w[a-z0-9]/) + 1), 'Z')
      log.push(`word ${pa}`)
      const one = await save(md, d)
      const lines = changes(md, one.text)
      if (one.lost.length || lines.length !== 2) return told(`a letter typed ${JSON.stringify([lines, one.lost])}`, one.text)
      d.ed.undo()
      await d.settle()
    }
    for (let i = 1 + rnd(3); i > 0; i--) await edit(d, log, kinds)
    const { text, lost } = await save(md, d)
    const again = await open(text)
    const [is, was] = [says(again.st.blocks), says(d.st.blocks)]
    const second = await save(text, again)
    again.close()
    if (second.text !== text) return told('the saved file saved, other bytes', second.text)
    // (an item left empty before a table does not hold it, in any file, nor is an element with nothing in it said)
    const empty = /^[ >]*(?:[-*+]|\d+[.)])[ \t]*(?:<kbd>)?$/m.test(text)
    if (lost.length && !fell && !empty && exact(again.st.blocks, text) === exact(d.st.blocks, md)) return told(`nothing is lost, and named is ${JSON.stringify(lost)}`, text)
    if (lost.length) loss?.(`${s} ${log.join(' ; ')} ${JSON.stringify(lost)}`)
    // (a picture put into a code block is its Markdown there, outside of tables too)
    else if (was.some((x) => /: code .*\uFFFC/.test(x) || /^code .*\uFFFC/.test(x))) return undefined
    else if (JSON.stringify(is) !== JSON.stringify(was)) return told(`a loss not named: ${was.filter((x) => !is.includes(x)).slice(0, 3)} / ${is.filter((x) => !was.includes(x)).slice(0, 3)}`, text)
    for (let i = 0; i < 30; i++) {
      d.ed.undo()
      await d.settle()
    }
    const undone = await save(md, d)
    if (undone.text !== md) return told('undone, other bytes', undone.text)
    return undefined
  } catch (e) {
    return told('threw', String((e as Error).stack).slice(0, 900))
  } finally {
    d.close()
  }
}

test('random files with such tables, edited, saved and opened again: the same document', async () => {
  const bad: string[] = []
  const named: string[] = []
  const [from, seeds] = [Number(process.env.MD_FROM ?? 1), Number(process.env.MD_SEEDS ?? 100)]
  for (let s = from; s < from + seeds; s++) {
    const found = await run(s, process.env.MD_KINDS?.split(',') ?? ALL, (x) => named.push(x))
    if (found) bad.push(found)
    if (found && process.env.MD_SEEDS) console.log(found)
  }
  if (process.env.MD_SEEDS) console.log(`${bad.length} seeds failed, ${named.length} with something named as lost\n${process.env.MD_NAMED ? named.join('\n') : ''}`)
  expect(bad.slice(0, Number(process.env.MD_SHOW ?? 3))).toEqual([])
}, 1_200_000)
