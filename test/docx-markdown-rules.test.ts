/** The horizontal lines of a Word document in its Markdown download (#1669). */
import { afterEach, expect, test } from 'bun:test'
import { markdownParas } from '../src/core/plain'
import { docxToMarkdown } from '../src/react/file/text'
import { bareDocx, item, listParts, para } from './docx-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

const side = (s: string, sz = 6) => `<w:${s} w:val="single" w:sz="${sz}" w:space="1" w:color="auto"/>`
/** an empty paragraph with these borders */
const lined = (...sides: string[]) => para('', `<w:pBdr>${sides.map((s) => side(s)).join('')}</w:pBdr>`)
const under = (text: string) => para(text, `<w:pBdr>${side('bottom')}</w:pBdr>`)
/** Word's *Borders › Horizontal Line* */
const HR = '<w:p><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" fillcolor="#a0a0a0" stroked="f"/></w:pict></w:r></w:p>'
const down = async (...body: string[]) => {
  const d = await open(await bareDocx(body.join(''), listParts('<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>')), {}, 'a.docx')
  return docxToMarkdown(d.st.blocks)
}

test('the border of an empty paragraph and a horizontal line are rules (#1669)', async () => {
  const md = await down(para('one'), lined('bottom'), para('two'), HR, para('three'), lined('top'), para('four'))
  expect(md).toBe('one\n\n---\n\ntwo\n\n---\n\nthree\n\n---\n\nfour\n')
  // read again: three rules between the four texts, none of them a heading
  expect(markdownParas(md).map((p) => (p.rule ? '---' : `${p.heading ?? ''}${p.runs.map((r) => r.text).join('')}`))).toEqual(['one', '---', 'two', '---', 'three', '---', 'four'])
})

test('beside a list, a table, and at the ends of the document', async () => {
  expect(await down(item('a'), HR, item('b'))).toBe('- a\n\n---\n\n- b\n')
  // (`---` as the first line would begin front matter)
  const md = await down(HR, para('Text'), lined('bottom'))
  expect(md).toBe('***\n\nText\n\n---\n')
  expect(markdownParas(md).map((p) => !!p.rule)).toEqual([true, false, true])
})

test('one line around several paragraphs is one rule, a box and a text with a line are none', async () => {
  expect(await down(para('one'), lined('bottom'), lined('bottom'), para('two'))).toBe('one\n\n---\n\ntwo\n')
  // (the line stands under the text: it is a border of that)
  expect(await down(lined('bottom'), under('Name'), para('two'))).toBe('Name\n\ntwo\n')
  expect(await down(para('one'), lined('top', 'left', 'bottom', 'right'), para('two'))).toBe('one\n\ntwo\n')
  expect(await down(para('one'), para(''), para('two'))).toBe('one\n\ntwo\n')
  // (deleted as a tracked change)
  expect(await down(para('one'), HR.replace('<w:r>', '<w:del w:id="9" w:author="a"><w:r>').replace('</w:r></w:p>', '</w:r></w:del></w:p>'), para('two'))).toBe('one\n\ntwo\n')
})
