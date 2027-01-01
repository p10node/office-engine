/** A document that begins with a table opens at its top, with the caret in the first cell, however long the table is */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('a document that begins with a table of three pages opens at its top, and typing goes to the first cell', async () => {
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>${Array.from({ length: 150 }, (_, i) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${para(`row ${i}`)}</w:tc></w:tr>`).join('')}</w:tbl>`
  const b64 = Buffer.from(await (await bareDocx(table + para('end'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true })
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-editing'))
  await v.page.keyboard.type('Z')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('Z'))
  const [text, top] = await v.page.evaluate(() => [document.querySelector('.de-page .de-p')!.textContent, document.querySelector('.de-scroll')!.scrollTop])
  expect([text, top]).toEqual(['Zrow 0', 0])
  expect(v.errors).toEqual([])
})
