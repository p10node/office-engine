/** Blocks inside blocks, captions and pictures of a page pasted into a document (#746) */
import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { fileParas, htmlToParas, parseHtml, type PastedPara, type Pictures } from '../src/core/html'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { saveMarkdown } from '../src/core/markdown/save'
import { bareDocx, para, table } from './docx-builder'
import { caret } from './docx-table-harness'

const line = (p: PastedPara): string => (p.table ? `[${p.table.map((r) => r.map((c) => c.paras.map(line).join('/')).join('|')).join(';')}]` : p.runs.map((r) => (r.t === 'text' ? (r.href ? `${r.text}<${r.href}>` : r.text) : `{${r.t}}`)).join(''))
const pasted = (html: string, pictures: Pictures = { named: false, left: 0 }) => htmlToParas(html, false, { tables: true, paste: true, pictures }).map(line)

describe('the paragraphs of a paste', () => {
  for (const [html, want] of [
    ['<div><div>One</div><div><div>Two</div></div><div>Three</div></div>', ['One', 'Two', 'Three']],
    ['<p>One</p><blockquote><p>Two</p></blockquote><p>Three</p>', ['One', 'Two', 'Three']],
    ['<section><h3>Head</h3><div><p>One</p></div></section><section><p>Two</p></section>', ['Head', 'One', 'Two']],
    ['above<hr>below', ['above', 'below']],
    ['Alice<address>Main Street 1</address>', ['Alice', 'Main Street 1']],
    ['top<main>main part</main>', ['top', 'main part']],
    ['<table><caption>Table 1: Sales</caption><tr><td>a</td><td>b</td></tr></table>', ['Table 1: Sales', '[a|b]']],
    ['<p>Picture:</p><p><img src="https://img.example/a.png" alt="Chart"></p>', ['Picture:', 'Chart<https://img.example/a.png>']],
    // (white space of the source, a box of nothing, text beside a block, a table in boxes)
    ['<div>\n  <div>\n    <p>One</p>\n  </div>\n  <div></div>\n  text\n  <p>Two</p>\n</div>', ['One', 'text', 'Two']],
    ['<div>a</div><div><div><table><tr><td><div><div>b</div></div></td></tr></table></div></div><div>c</div>', ['a', '[b]', 'c']],
    // an empty line stays one
    ['<div>a</div><div><br></div><div>b</div>', ['a', '', 'b']],
    ['<p>a</p><p></p><p>b</p>', ['a', '', 'b']],
    ['<figure><img src="https://i.example/a.png" alt="A"><figcaption>Under it</figcaption></figure>', ['A<https://i.example/a.png>', 'Under it']],
    ['<details><summary>More</summary>text</details><fieldset><legend>Who</legend>me</fieldset>', ['More', 'text', 'Who', 'me']],
    ['x<search>a</search>y<menu>b</menu><hgroup><h1>c</h1></hgroup>z<dialog open>d</dialog>e', ['x', 'a', 'y', 'b', 'c', 'z', 'd', 'e']],
    ['<dl><dt>T</dt><dd><p>one</p><p>two</p></dd></dl>', ['T', 'one', 'two']],
  ] as [string, string[]][])
    test(html.replace(/\s+/g, ' '), () => expect(pasted(html)).toEqual(want))

  test('a heading, a list item and a Word list paragraph keep their kind through the boxes', () => {
    const kind = (html: string) => htmlToParas(html, false, { tables: true, paste: true }).map((p) => [line(p), p.heading ?? p.list ?? ''])
    expect(kind('<div><h2><div>Head</div></h2><div><ul><li><div><section>a</section></div><p>b</p></li><li><blockquote>c</blockquote></li></ul></div></div>')).toEqual([['Head', 2], ['a', 'bullet'], ['b', ''], ['c', 'bullet']])
    expect(kind('<div class=WordSection1><p style="mso-list:l0 level1 lfo1"><span style="mso-list:Ignore">1.</span>x</p><p style="mso-list:l0 level1 lfo1"><span style="mso-list:Ignore">2.</span>y</p></div>')).toEqual([['x', 'number'], ['y', 'number']])
  })
})

describe('pictures that are only an address', () => {
  test('their text, as a link to them; in a link, that of the link; an emoji is the emoji', () => {
    expect(pasted('<a href="https://p.example/"><img src="https://i.example/l.png" alt="Logo"></a> <img src="file:///C:/a.png" alt="A cat"> <img src="https://i.example/1f600.png" alt="😀">')).toEqual(['Logo<https://p.example/> A cat 😀'])
    expect(pasted('<img src="javascript:alert(1)" alt="x"><img src="//i.example/a.png" alt="y">')).toEqual(['xy<//i.example/a.png>'])
  })

  test('counted when they show something and have no text; decoration, dots and what stands for other readers are not', () => {
    const left = (html: string) => {
      const p = { named: false, left: 0 }
      return [pasted(html, p), p.left]
    }
    expect(left('<p>a</p><p><img src="https://i.example/a.png"></p><img src="https://i.example/b.png" alt="" width="640" height="480">')).toEqual([['a'], 2])
    expect(left('<p>a<img src="https://i.example/a.png" alt="" width="16" height="16"><img src="https://i.example/b.gif" width="1" height="1" alt="count"><img src="https://i.example/c.svg" aria-hidden="true" alt="x^2"><img src="https://i.example/d.png" alt="d" hidden></p>')).toEqual([['a'], 0])
  })
})

describe('in the editor', () => {
  const open = async (file: Blob, name = 'a.docx') => {
    const client = await DocumentClient.open(file, { worker: false, name })
    const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...(b as Block[])))
    await client.call('docx.start')
    const ed = new DocxEditor(client, st, () => {})
    ed.input.sel = () => ed.input.lastSel
    ed.input.readSel = () => null
    const left: number[] = []
    ed.onPicturesLeft = (n) => left.push(n)
    const paste = async (pa: string, html: string, o = 0) => {
      const taken = ed.pasteRich(caret(pa, o), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
      do await new Promise((r) => setTimeout(r, 2))
      while (ed.busy)
      return taken
    }
    const text = (blocks: Block[] = st.blocks): string[] => blocks.map((b) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? (r.href ? `${r.text}<${r.href}>` : r.text) : r.t === 'img' ? `{${r.alt ?? ''} ${r.away ?? ''}}` : '?')).join('') : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => text(c.blocks).join('/')).join('|')).join(';')}]` : b.t))
    return { client, st, ed, paste, left, text }
  }
  const PAGE = '<div><h3>Head</h3><div><table><caption>Sales</caption><tr><td>a</td><td>b</td></tr></table></div><p><img src="https://i.example/a.png" alt="Chart"></p><p><img src="https://i.example/b.png"></p></div>'

  test('one step of Undo; saved and opened again as shown; the pictures left out are told', async () => {
    const d = await open(await bareDocx(para('one') + para('two')))
    await d.paste('0', PAGE, 3)
    expect(d.text()).toEqual(['oneHead', 'Sales', '[a|b]', 'Chart<https://i.example/a.png>', 'two'])
    expect(d.left).toEqual([1])
    const again = await open((await d.client.call('save')) as Blob)
    expect(again.text()).toEqual(d.text())
    while (d.ed.canUndo) d.ed.undo()
    expect(d.text()).toEqual(['one', 'two'])
    d.client.destroy()
    again.client.destroy()
  })

  test('cells with a caption still go into cells; the caption has no cell', async () => {
    const d = await open(await bareDocx(table([['1', '2'], ['3', '4']]) + para('end')))
    await d.paste('0.1.0.0', '<table><caption>Sales</caption><tr><td>a</td><td>b</td></tr></table>')
    expect(d.text()).toEqual(['[1|2;a|b]', 'end'])
    d.client.destroy()
  })

  test('nothing but a picture without a text: not taken, and told', async () => {
    const d = await open(await bareDocx(para('one')))
    expect(await d.paste('0', '<img src="https://i.example/b.png">')).toBe(false)
    expect(d.left).toEqual([1])
    d.client.destroy()
  })

  test('a Markdown file names the pictures by their address', async () => {
    const src = 'one\n\ntwo\n'
    const d = await open(new File([src], 'a.md'), 'a.md')
    await d.paste('0', '<div><p>x</p><p><img src="https://i.example/a.png" alt="Chart"></p><p><img src="https://i.example/b.png"></p></div>', 3)
    expect(d.left).toEqual([])
    const { text } = saveMarkdown(src, d.st.blocks, new Map())
    expect(text).toContain('![Chart](https://i.example/a.png)')
    expect(text).toContain('![](https://i.example/b.png)')
    d.client.destroy()
  })
})

test('files and mails are read as before', () => {
  const html = '<div><div>One</div></div><blockquote><p>Two</p></blockquote>'
  expect(htmlToParas(html, false, { tables: true, layout: true }).map(line)).toEqual(['', 'One', '', 'Two'].slice(1))
  expect(fileParas(parseHtml(html), { from: new Map() }).map(line)).toEqual(['One', 'Two'])
})
