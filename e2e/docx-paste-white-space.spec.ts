/** Tabs and spaces that count in pasted HTML are in the document (#638) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const serve = async (body: string) =>
  viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')}`, name: 'case.docx', editable: true, onSave: true })
const saved = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map(paraText)
const caret = async (v: Viewer, pa: number) => {
  await v.page.locator(`.de-page-inner [data-pa="${pa}"]`).click()
  await v.page.waitForTimeout(120)
}
const paste = async (v: Viewer, pa: number, html: string) => {
  await caret(v, pa)
  await v.page.evaluate((x) => {
    const dt = new DataTransfer()
    dt.setData('text/html', x)
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  }, html)
  await v.page.waitForTimeout(250)
}

test('code from an editor, a line from Google Docs, a line from Word', async () => {
  const v = await serve(para('Above') + para('').repeat(3))
  await paste(v, 3, '<p>Name:<span style="mso-tab-count:1">      </span>Alice</p>')
  await paste(v, 2, '<p><span style="white-space-collapse:preserve">Name:&#9;Alice&#9;Signed</span></p>')
  await paste(v, 1, '<div style="font-family:Consolas;white-space:pre"><div>def add(a):</div><div>    return a</div></div>')
  expect(await saved(v)).toEqual(['Above', 'def add(a):', '    return a', 'Name:\tAlice\tSigned', 'Name:\tAlice'])
  expect(v.errors).toEqual([])
})

test('a line with tabs copied and pasted with the keys', async () => {
  const v = await serve('<w:p><w:r><w:t>Name:</w:t><w:tab/><w:t>Alice</w:t><w:tab/><w:t>Signed</w:t></w:r></w:p>' + para(''))
  await v.page.locator('.de-page-inner [data-pa="0"]').click()
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('Shift+End')
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('ControlOrMeta+c')
  await caret(v, 1)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(300)
  expect(await saved(v)).toEqual(['Name:\tAlice\tSigned', 'Name:\tAlice\tSigned'])
  expect(v.errors).toEqual([])
})

test('white space of the source at a line break and between two pieces of text (#1597)', async () => {
  const v = await serve(para('Above') + para('').repeat(2))
  await paste(v, 1, '<p>12 Oak Street<br>\nSpringfield</p>\n<p><b>Name: </b> value</p>')
  expect((await saved(v)).slice(0, 3)).toEqual(['Above', '12 Oak Street\nSpringfield', 'Name: value'])
  expect(v.errors).toEqual([])
})

test('two spaces between a plain and a bold word stay two when they are copied and pasted (#1597)', async () => {
  const v = await serve('<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> value</w:t></w:r></w:p>' + para(''))
  await caret(v, 0)
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('Shift+End')
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('ControlOrMeta+c')
  await caret(v, 1)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(300)
  expect(await saved(v)).toEqual(['Name:  value', 'Name:  value'])
  expect(v.errors).toEqual([])
})
