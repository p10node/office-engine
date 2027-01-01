/** A paragraph copied from a web page comes as one paragraph, in a font (#772); what the page shows is what comes */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import type { Block } from '../src/core/docx/types'
import { docxBlocks, docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

test('three clicks on a web page, copied and pasted with the keys', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('Alpha') + para('') + para('Beta'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const web = await v.page.context().newPage()
  await web.setContent('<body style="font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Helvetica, Arial, sans-serif"><p>A plain sentence.</p><p>Another one.</p></body>')
  await web.bringToFront()
  await web.locator('p').first().click({ clickCount: 3 })
  await web.keyboard.press('ControlOrMeta+c')
  await v.page.bringToFront()
  await v.page.locator('.de-page-inner [data-pa="1"]').click()
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(400)
  await web.close()
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.map(paraText)).toEqual(['Alpha', 'A plain sentence.', 'Beta'])
  expect((paras[1].runs[0] as { s: { font?: string } }).s.font).toStartWith('"Segoe UI"')
  expect(v.errors).toEqual([])
})

test('a quotation has its marks, a table its foot below its rows, and one in a cell no empty lines, as on the page they are copied from', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('Alpha') + para('') + para('Beta'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const web = await v.page.context().newPage()
  await web.setContent('<p lang="de">Er sagt <q>ja, <q>gern</q></q>.</p><p>He says <q>yes</q></p><table><thead><tr><th rowspan=2>K</th><th>L</th></tr></thead><tfoot><tr><td>F</td><td>G</td></tr></tfoot><tbody><tr><td>a</td><td>b<table>\n <tr>\n  <td>\n   <p>c</p>\n  </td>\n </tr>\n <tr>\n  <td>d</td>\n  <td>e</td>\n </tr>\n</table></td></tr></tbody></table><p>End</p>')
  await web.bringToFront()
  await web.keyboard.press('ControlOrMeta+a')
  await web.keyboard.press('ControlOrMeta+c')
  await v.page.bringToFront()
  await v.page.locator('.de-page-inner [data-pa="1"]').click()
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.locator('.de-page-inner', { hasText: 'End' }).first().waitFor()
  await web.close()
  const blocks = await docxBlocks((await v.save()).bytes)
  const texts = (list: Block[]): string => list.map((b) => (b.t === 'p' ? paraText(b) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => texts(c.blocks)).join(' | ')).join(' // ')}]` : '')).join(' ¶ ')
  expect(texts(blocks)).toBe('Alpha ¶ Er sagt „ja, ‚gern‘“. ¶ He says “yes” ¶ [K | L // a | b ¶ c ¶ d\te // F | G] ¶ End ¶ Beta')
  expect(v.errors).toEqual([])
})
