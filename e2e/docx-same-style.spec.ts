/** "Don't add space between paragraphs of the same style" at the edges of table cells, on the page (#1625) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const style = (id: string, before: number, after: number, more = '', is = '') => `<w:style w:type="paragraph" ${is}w:styleId="${id}"><w:name w:val="${id}"/><w:pPr><w:spacing w:before="${before * 20}" w:after="${after * 20}" w:line="240" w:lineRule="exact"/>${more}</w:pPr></w:style>`
const OUT = '<w:contextualSpacing/>'
const STYLES = style('N', 5, 9, OUT, 'w:default="1" ') + style('A', 6, 10, OUT) + style('B', 8, 4, OUT) + style('C', 7, 3) + style('Heading1', 20, 30).replace('"Heading1"/>', '"heading 1"/>')
const p = (text: string, pPr = '') => `<w:p><w:pPr>${text[0] === 'N' ? '' : `<w:pStyle w:val="${text[0]}"/>`}${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
const tc = (body: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${body}</w:tc>`
const tr = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.join('')}</w:tbl>`

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, { styles: STYLES })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1200, height: 900 } })
}
/** the top of the line of each text, pt from the top of the first paragraph's page text */
const tops = (v: Viewer, sel = '.de-page .de-p') =>
  v.page.evaluate((sel) => {
    const page = document.querySelector<HTMLElement>('.de-page-inner')!
    const k = (page.getBoundingClientRect().width / page.offsetWidth) * (96 / 72)
    const all = [...document.querySelectorAll<HTMLElement>(sel)].filter((e) => e.textContent!.trim())
    const from = page.getBoundingClientRect().top + 72 * k
    return Object.fromEntries(all.map((e) => [e.textContent!.trim(), Math.round((e.getBoundingClientRect().top + parseFloat(getComputedStyle(e).paddingTop) * (k * 0.75) - from) / k)]))
  }, sel)

const ISSUE = tbl(tr(tc(p('A1') + p('A2')), tc(p('A3') + p('A4')), tc(p('A5'))), tr(tc(p('A6')), tc(p('B1')), tc(p('A7')))) + p('A8')

test('the cells beside it count, and a row ends with a mark in the default style (#1625)', async () => {
  let v = await serve(ISSUE)
  expect(await tops(v)).toEqual({ A1: 6, A2: 18, A3: 0, A4: 12, A5: 0, A6: 36, B1: 38, A7: 36, A8: 64 })
  // (the paragraph before the table, the end of a row, a table in a cell)
  v = await serve(p('A1') + tbl(tr(tc(p('A2')), tc(p('N1'))), tr(tc(p('N2')), tc(p('A3') + tbl(tr(tc(p('A4')))) + p('N3')))) + p('N4'))
  expect(await tops(v)).toEqual({ A1: 6, A2: 18, N1: 23, N2: 40, A3: 46, A4: 58, N3: 80, N4: 92 })
  expect(v.errors).toEqual([])
})

test('the web page it is downloaded as has the same spaces (#1625)', async () => {
  const v = await serve(p('A1') + tbl(tr(tc(p('A2')), tc(p('A3')))))
  const { text } = await v.downloadAs('Web page')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const pads = await page.evaluate(() => Object.fromEntries([...document.querySelectorAll<HTMLElement>('.de-p')].map((e) => [e.textContent!.trim(), [getComputedStyle(e).paddingTop, getComputedStyle(e).paddingBottom].map((x) => Math.round(parseFloat(x) * 0.75))])))
  expect(pads).toEqual({ A1: [6, 0], A2: [0, 0], A3: [0, 10] })
})

test('another style for the paragraph before the table, or for one in a cell: what is beside it moves, and the pages with it (#1625)', async () => {
  const v = await serve(p('A1') + tbl(tr(tc(p('A2')), tc(p('A3')), tc(p('A4')))) + p('N1'), { editable: true })
  expect(await tops(v)).toEqual({ A1: 6, A2: 18, A3: 18, A4: 18, N1: 40 })
  const heading = async (text: string) => {
    await v.selectText(text, 'end')
    await v.page.keyboard.press('ControlOrMeta+Alt+1')
    await v.page.waitForTimeout(500)
  }
  await heading('A1')
  // (A1 is a heading with 20 pt above and 30 below it; A2 has its 6 pt above it again)
  const first = await tops(v)
  expect(first.A2 - first.A3).toBe(6)
  expect(first.A3 - first.A1).toBeGreaterThan(40)
  expect(first.N1 - first.A4).toBe(22)
  await heading('A3')
  const second = await tops(v)
  // (A2 is before another style now: 10 pt below it, as has A4 above it its own 6)
  expect(second.A4 - second.A2).toBe(0)
  for (let i = 0; i < 2; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(500)
  expect(await tops(v)).toEqual({ A1: 6, A2: 18, A3: 18, A4: 18, N1: 40 })
  expect(v.errors).toEqual([])
})
