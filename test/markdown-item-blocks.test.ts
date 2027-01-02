/** A list item of a Markdown file that begins with a block of code or a quote: its bullet stands beside that block (#1770). */
import { describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { key, unitsOfDoc, unitsOfSource } from '../src/core/markdown/held'
import { saveMarkdown } from '../src/core/markdown/save'
import { markdownParas } from '../src/core/plain'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { docxToHtml, docxToMarkdown, docxToText } from '../src/react/file/text'

async function open(md: string) {
  const client = await DocumentClient.open(new File([md], 'a.md'), { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const settled = async () => {
    for (let i = 0; i < 3; i++) await new Promise((r) => setTimeout(r, 5))
    await client.call('dirty')
  }
  return { client, st, ed, settled }
}
type Doc = Awaited<ReturnType<typeof open>>
type Edit = (d: Doc, sel: Sel) => unknown

/** the edits, each with the caret at the end of the paragraph with that text; what is saved reads as the page shows it */
async function edited(md: string, ...edits: [string, Edit][]) {
  const d = await open(md)
  for (const [text, edit] of edits) {
    const i = d.st.blocks.findIndex((b) => b.t === 'p' && runsText(b.runs as RRun[]) === text)
    const caret = { pa: String(i), o: text.length }
    const sel: Sel = { a: caret, f: caret }
    d.ed.input.sel = () => sel
    d.ed.input.lastSel = sel
    await edit(d, sel)
    await d.settled()
  }
  const out = saveMarkdown(md, d.st.blocks, new Map())
  expect(unitsOfSource(out.text).units.map((u) => key(u))).toEqual(unitsOfDoc(d.st.blocks).map((u) => key(u)))
  d.client.destroy()
  return out
}
const type = (t: string): Edit => (d, sel) => opInsert(d.ed, sel, t)
const enter: Edit = (d, sel) => opEnter(d.ed, sel)
const bullets: Edit = (d) => d.ed.toggleList('bullet')
const numbers: Edit = (d) => d.ed.toggleList('number')
const deeper: Edit = (d, sel) => d.ed.indent(1, sel)
const h2: Edit = (d) => d.ed.applyCanon('h2')
const backspace: Edit = (d, sel) => {
  const start = { pa: sel.a.pa, o: 0 }
  opBackspace(d.ed, { a: start, f: start })
}

const QUOTE = '- a\n- > quote\n- b\n'
const CODE = '- a\n- ```js\n  code()\n  ```\n- b\n'
const TWO = '- > quote\n  >\n  > more\n- b\n'

test('it is one paragraph, with the bullet or the number', async () => {
  const looks = (md: string) => markdownParas(md).map((p) => [p.list ?? '', p.quote ?? 0, p.code ?? '-', p.heading ?? 0, p.runs.map((r) => r.text).join('')])
  expect(looks(QUOTE)).toEqual([['bullet', 0, '-', 0, 'a'], ['bullet', 1, '-', 0, 'quote'], ['bullet', 0, '-', 0, 'b']])
  expect(looks(CODE)[1]).toEqual(['bullet', 0, 'js', 0, 'code()'])
  expect(looks('3. > quote\n4. b\n')).toEqual([['number', 1, '-', 0, 'quote'], ['number', 0, '-', 0, 'b']])
  expect(markdownParas('3. > quote\n')[0].start).toBe(3)
  expect(looks(TWO)).toEqual([['bullet', 1, '-', 0, 'quote'], ['', 1, '-', 0, 'more'], ['bullet', 0, '-', 0, 'b']])
  // the block on the line below the marker, a heading or code in the quote, an item of a quote
  expect(looks('-\n  > quote\n')).toEqual([['bullet', 1, '-', 0, 'quote']])
  expect(looks('- > ## quote\n')).toEqual([['bullet', 1, '-', 2, 'quote']])
  expect(looks('- > ```\n  > code\n  > ```\n')).toEqual([['bullet', 1, '', 0, 'code']])
  expect(looks('> - > quote\n')).toEqual([['bullet', 2, '-', 0, 'quote']])
  // an item in the item, and a task box, have a line of their own
  expect(looks('- - a\n').length).toBe(2)
  expect(looks('- > - a\n').length).toBe(2)
  expect(looks('- [ ] > a\n').length).toBe(2)
  const d = await open('1. > quote\n2. ```\n   code\n   ```\n')
  expect(d.st.blocks.map((b) => (b as Paragraph).marker?.text)).toEqual(['1.', '2.'])
  d.client.destroy()
})

describe('edited, the item is written on the line of its block', () => {
  const rows: [string, string, [string, Edit][], string][] = [
    ['text typed in the quote', QUOTE, [['quote', type('!')]], '- a\n- > quote!\n- b\n'],
    ['text typed in the code', CODE, [['code()', type('!')]], '- a\n- ```js\n  code()!\n  ```\n- b\n'],
    ['another item', QUOTE, [['b', type('!')]], '- a\n- > quote\n- b!\n'],
    ['Enter and a word: one more such item', QUOTE, [['quote', enter], ['', type('new')]], '- a\n- > quote\n- > new\n- b\n'],
    ['numbers in place of bullets', QUOTE, [['quote', numbers]], '- a\n1. > quote\n- b\n'],
    ['the same, of code', CODE, [['code()', numbers]], '- a\n1. ```js\n   code()\n   ```\n- b\n'],
    ['numbers, with a second paragraph and an item that holds only a list behind it', '- ```\n  code()\n  ```\n\n  more\n- 5. b\n', [['code()', numbers]], '1. ```\n   code()\n   ```\n\n   more\n\n- 5. b\n'],
    // (a number other than 1 right under a text would be of that text)
    ['a bullet for the number above a quote', '- x\n\n  5. a\n  6. b\n  7. > c\n', [['b', bullets]], '- x\n\n  5. a\n- b\n\n  6. > c\n'],
    ['the same above code', '- x\n\n  5. a\n  6. b\n  7. ```\n     c\n     ```\n\n  behind\n', [['b', bullets]], '- x\n\n  5. a\n- b\n\n  6. ```\n     c\n     ```\n\n  behind\n'],
    ['the same in a quote', '> - x\n>\n>   5. a\n>   6. b\n>   7. > c\n', [['b', bullets]], '> - x\n>\n>   5. a\n> - b\n>\n>   6. > c\n'],
    ['a level deeper', QUOTE, [['quote', deeper]], '- a\n  - > quote\n- b\n'],
    ['the same, of code', CODE, [['code()', deeper]], '- a\n  - ```js\n    code()\n    ```\n- b\n'],
    ['a heading', TWO, [['quote', h2]], '- > ## quote\n  >\n  > more\n- b\n'],
    ['code made a heading', CODE, [['code()', h2]], '- a\n- ## code()\n- b\n'],
    ['the bullet taken off with Backspace', QUOTE, [['quote', backspace]], '- a\n\n  > quote\n\n- b\n'],
    ['the bullet taken off, and put on again', CODE, [['code()', bullets], ['code()', bullets]], CODE],
    ['a bullet put on a block of code', 'a\n\n```js\ncode()\n```\n', [['code()', bullets]], 'a\n\n- ```js\n  code()\n  ```\n'],
    ['a second paragraph of the quote made a heading', TWO, [['more', h2]], '- > quote\n  >\n  > ## more\n- b\n'],
    ['one more paragraph in the quote', TWO, [['more', enter], ['', type('new')]], '- > quote\n  >\n  > more\n  >\n  > new\n\n- b\n'],
    ['an item in an item stays on its line', '- a\n- [ ] * > b\n- [ ] 5. > c\n- d\n', [['d', type('!')]], '- a\n- [ ] * > b\n- [ ] 5. > c\n- d!\n'],
    ['a list in a quote stays one, the quote around it', '> - one\n> - two\n', [['one', enter], ['', type('new')]], '> - one\n> - new\n> - two\n'],
    ['a bullet put on a quote is in the quote', '> one\n', [['one', bullets]], '> - one\n'],
  ]
  for (const [name, md, edits, text] of rows)
    test(name, async () => {
      expect(await edited(md, ...edits)).toEqual({ text, lost: [] })
    })
})

test('the downloads have the bullet with the block', async () => {
  const { st, client } = await open('1. a\n2. ```js\n   one()\n\n   two()\n   ```\n3. b\n\n- > quote\n')
  expect(docxToMarkdown(st.blocks)).toBe('1. a\n2. ```js\n   one()\n\n   two()\n   ```\n3. b\n- quote\n')
  const html = docxToHtml(st.blocks)
  expect(html).toContain('<ol>\n<li>a</li>\n<li><pre><code class="language-js">one()\n\ntwo()</code></pre></li>\n<li>b</li></ol>')
  expect(docxToText(st.blocks)).toContain('2.\tone()\n\ntwo()\n3.\tb\n')
  client.destroy()
})
