/** `1. ` and `- ` typed at the start of a paragraph begin a list on the page (#346) */
import { expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (params = {}) => {
  const b64 = Buffer.from(await ((await bareDocx(para('') + para('last'))) as Blob).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
  await v.page.locator('[data-pa="0"]').click()
  return v
}
/** the paragraphs of the saved file: `[1.]` or `•` before the text of an item */
const saved = async (v: Viewer) =>
  (await docxParas((await v.save()).bytes)).map((p: Paragraph) => (p.marker ? (p.marker.num && p.marker.num.fmt !== 'bullet' ? `[${p.marker.text.trim()}] ` : '• ') : '') + runsOf(p).map((r) => r.text).join(''))

test('typed with the keys: the caret stays in the item, Enter goes on, Enter in an empty one ends the list', async () => {
  const v = await open()
  await v.page.keyboard.type('1. one')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('two')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('text 1. and - more')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('- three')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('1. four')
  expect(await saved(v)).toEqual(['[1.] one', '[2.] two', 'text 1. and - more', '• three', '[1.] four', 'last'])
  expect(v.errors).toEqual([])
})

test('one Undo right after it gives the text back; typing goes on as text', async () => {
  const v = await open()
  await v.page.keyboard.type('* ')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.type('a footnote')
  expect(await saved(v)).toEqual(['* a footnote', 'last'])
  expect(v.errors).toEqual([])
})

test('with an input method, whose next word is composed at once', async () => {
  const v = await open()
  const cdp = await v.ctx.newCDPSession(v.page)
  await v.page.keyboard.type('-')
  await v.page.keyboard.press('Space')
  for (const text of ['l', 'la']) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
  await cdp.send('Input.insertText', { text: 'là' })
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('x')
  expect(await saved(v)).toEqual(['• là', '• x', 'last'])
  expect(v.errors).toEqual([])
})

test('the option: links alone leave it as text', async () => {
  const v = await open({ autoFormat: 'links' })
  await v.page.keyboard.type('1. one')
  expect(await saved(v)).toEqual(['1. one', 'last'])
  expect(v.errors).toEqual([])
})
