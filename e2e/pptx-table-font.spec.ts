/** The font a table style gives its cells: on the slide, for text typed there, in the toolbar, and not in the file saved (#1788) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const ID = '{11111111-1111-4111-8111-111111111111}'
const cell = (p: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${p}</a:p></a:txBody><a:tcPr/></a:tc>`
const run = (text: string, more = '') => `<a:r><a:rPr lang="en-US" sz="1800">${more}</a:rPr><a:t>${text}</a:t></a:r>`

test('the font of a table style is on the slide, in the toolbar and in what is typed, and stays that of the style', async () => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const table =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="381000" y="381000"/><a:ext cx="5715000" cy="762000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
    `<a:tbl><a:tblPr><a:tableStyleId>${ID}</a:tableStyleId></a:tblPr><a:tblGrid>${'<a:gridCol w="1905000"/>'.repeat(3)}</a:tblGrid><a:tr h="762000">${cell(run('one'))}${cell('')}${cell(run('own', '<a:latin typeface="Georgia"/>'))}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  z['ppt/slides/slide1.xml'] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${table}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  z['ppt/tableStyles.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${ID}"><a:tblStyle styleId="${ID}" styleName="One"><a:wholeTbl><a:tcTxStyle><a:font><a:latin typeface="Courier New"/><a:ea typeface=""/><a:cs typeface=""/></a:font></a:tcTxStyle><a:tcStyle><a:tcBdr/></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>`,
  )
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/font.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/font.pptx', (r) => r.fulfill({ body: file })) })
  const cells = v.page.locator('.de-slide-frame[data-slide="1"] [data-top="30"] td')
  await cells.first().waitFor()
  /** the first family of the text `t` in cell `i` */
  const family = (i: number, t: string) =>
    cells.nth(i).evaluate((td, t) => {
      const w = document.createTreeWalker(td, NodeFilter.SHOW_TEXT)
      while (w.nextNode()) if (w.currentNode.textContent!.includes(t)) return getComputedStyle(w.currentNode.parentElement!).fontFamily.split(',')[0].replace(/"/g, '')
      return null
    }, t)
  expect([await family(0, 'one'), await family(2, 'own')]).toEqual(['Courier New', 'Georgia'])

  for (const [i, text] of [[0, 'one'], [1, '']] as const) {
    await cells.nth(i).click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+End')
    await v.page.keyboard.type(' two')
    await v.page.waitForFunction((want) => document.querySelector('.de-txt-edit')?.textContent?.trim() === want, `${text} two`.trim())
    expect(await family(i, 'two')).toBe('Courier New')
    await v.page.getByRole('button', { name: /^Font:? Courier New$/ }).waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
    // (the slide shows what was typed a moment after the text is closed)
    await cells.nth(i).filter({ hasText: 'two' }).waitFor()
  }
  expect([await family(0, 'two'), await family(1, 'two')]).toEqual(['Courier New', 'Courier New'])
  const saved = strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
  expect(saved).toContain('two')
  expect(saved.match(/<a:latin [^>]*>/g)).toEqual(['<a:latin typeface="Georgia"/>'])
  expect(v.errors).toEqual([])
})
