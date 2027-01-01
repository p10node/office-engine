/** Table rows with "Page break before" begin a page, on the screen, as PDF and in the printed web page (#1734) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PB = '<w:pageBreakBefore/>'
const cell = (t: string, pPr = '') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t, pPr)}</w:tc>`
const row = (t: string, pPr = '', trPr = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cell(t, pPr)}${cell(`${t} b`)}</w:tr>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join('')}</w:tbl>`
const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1300, height: 5200 } })
}
/** the page each of `texts` is shown on, once `last` is on page `n` */
const pagesOf = (v: Viewer, texts: string[]) =>
  v.page.evaluate((texts) => texts.map((t) => Number([...document.querySelectorAll('.de-pages [data-pa]')].find((e) => e.textContent === t)?.closest<HTMLElement>('.de-page')?.dataset.page)), texts)
const settled = async (v: Viewer, texts: string[], want: number[]) => {
  await v.page.waitForFunction(({ t, n }) => [...document.querySelectorAll('.de-pages [data-pa]')].find((e) => e.textContent === t)?.closest<HTMLElement>('.de-page')?.dataset.page === String(n), { t: texts.at(-1)!, n: want.at(-1)! })
  expect(await pagesOf(v, texts)).toEqual(want)
}
const sheets = (pdf: Buffer) => pdf.toString('latin1').match(/\/Type\s*\/Page\b(?!s)/g)?.length ?? 0

test('the row begins a page, and keeps to it while the table is edited (#1734)', async () => {
  const v = await open(tbl(row('one'), row('two', PB), row('three')) + para('below'))
  const words = ['one', 'two', 'two b', 'three', 'below']
  await settled(v, words, [1, 2, 2, 2, 2])
  // (a new line above its text: that one begins the page now, the text goes with it)
  await v.selectText('two', 'start')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages td')].find((e) => e.textContent!.includes('two'))!.querySelectorAll('.de-p').length === 2)
  await settled(v, words, [1, 2, 2, 2, 2])
  // the row is deleted: the rest is on the first page again; undone, on the second
  await v.pick('Table', 'Delete row')
  await settled(v, ['one', 'three', 'below'], [1, 1, 1])
  await v.page.keyboard.press('ControlOrMeta+z')
  await settled(v, words, [1, 2, 2, 2, 2])
  expect(v.errors).toEqual([])
})

test('the web page of the document, printed, has the same sheets (#1734)', async () => {
  const v = await open(para('top') + tbl(row('H', '', '<w:tblHeader/>'), row('one'), row('two', PB), row('three'), row('four', PB)) + para('mid') + tbl(row('five', PB)) + para('below'))
  await settled(v, ['one', 'two', 'three', 'four', 'five', 'below'], [1, 2, 2, 3, 4, 4])
  const { text } = await v.downloadAs('Web page')
  const page = await v.ctx.newPage()
  await page.setContent(text, { waitUntil: 'load' })
  expect(sheets(await page.pdf({ preferCSSPageSize: true }))).toBe(4)
  expect(v.errors).toEqual([])
})
