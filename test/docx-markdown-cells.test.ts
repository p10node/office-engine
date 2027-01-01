/** The paragraphs and line breaks of a table cell in the Markdown download of a Word document (#1762). */
import { afterEach, expect, test } from 'bun:test'
import { markdownParas } from '../src/core/plain'
import { docxToMarkdown } from '../src/react/file/text'
import { bareDocx, item, listParts, para } from './docx-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

const cell = (...blocks: string[]) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${blocks.join('')}</w:tc>`
const table = (...rows: string[][]) => `<w:tbl><w:tblPr/><w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="4000"/>').join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join('')}</w:tr>`).join('')}</w:tbl>`
const r = (text: string, pr = '') => `<w:r>${pr && `<w:rPr>${pr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const BR = '<w:r><w:br/></w:r>'
const HEAD = [cell(para('Day')), cell(para('Open'))]
const down = async (...body: string[]) => {
  const d = await open(await bareDocx(body.join(''), listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')), {}, 'a.docx')
  return docxToMarkdown(d.st.blocks)
}
/** the second cell of the second row, as it is in the file */
const held = async (...blocks: string[]) => {
  const md = await down(table(HEAD, [cell(para('Monday')), cell(...blocks)]))
  const lines = md.trimEnd().split('\n')
  expect(lines.length).toBe(3)
  return /^\| Monday \| (.*) \|$/.exec(lines[2])![1]
}

test('each paragraph and each line of a cell has a line of its own (#1762)', async () => {
  expect(await held(para('8:00 to 12:00'), para('13:00 to 17:00'))).toBe('8:00 to 12:00<br>13:00 to 17:00')
  expect(await held(p(r('8:00 to 12:00'), BR, r('13:00 to 17:00')), para('Not on holidays'))).toBe('8:00 to 12:00<br>13:00 to 17:00<br>Not on holidays')
  // (an empty paragraph is left out, as below a table; an empty line of a paragraph stays)
  expect(await held(p(), para('one'), p(), p(r('two'), BR, BR, r('three '), BR), p())).toBe('one<br>two<br><br>three')
  expect(await held(item('first'), item('second'))).toBe('1. first<br>2. second')
  expect(await held(p())).toBe(' ')
})

test('looks, code, bars and signs beside the break', async () => {
  expect(await held(p(r('Bold.', '<w:b/>'), r('', '')), p(r('(slanted)', '<w:i/>')), p(r('a | b', '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>')))).toBe('**Bold.**<br>*(slanted)*<br>`a \\| b`')
  expect(await held(p(r('bold', '<w:b/>'), `<w:r><w:rPr><w:b/></w:rPr><w:br/></w:r>`, r('on', '<w:b/>')))).toBe('**bold**<br>**on**')
  // (a text that is `<br>` is not a break)
  expect(await held(para('a <br> b'), para('$5'), para('$6'))).toBe('a \\<br\\> b<br>$5<br>$6')
})

test('a table in a cell is one line of it', async () => {
  const inner = table([cell(para('a'), para('b')), cell(p(r('c'), BR, r('d')))], [cell(p()), cell(para('e'))])
  expect(await held(para('above'), inner, para('below'))).toBe('above<br>a b c d e<br>below')
})

test('the file opens with the lines the document has', async () => {
  const md = await down(table([cell(para('Day'), para('of the week')), cell(para('Open'))], [cell(para('Monday')), cell(p(r('8:00', '<w:b/>'), r(' to 12:00')), para('see https://example.com/a'), para('13:00'))]))
  const [t] = markdownParas(md).filter((q) => q.table)
  const words = (c: { paras: { runs: { text?: string }[] }[] }) => c.paras.map((q) => q.runs.map((x) => x.text ?? '').join('')).join('¶')
  expect(t.table!.rows.map((row) => row.map((c) => words(c as never)))).toEqual([['Day\nof the week', 'Open'], ['Monday', '8:00 to 12:00\nsee https://example.com/a\n13:00']])
})
