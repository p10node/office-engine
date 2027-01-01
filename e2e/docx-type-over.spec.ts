/** Typing, composing and pasting over a paragraph chosen with a triple click, in documents and slides (#661) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { Block } from '../src/core/docx/types'
import { bareDocx, para, table, type DocxParts } from '../test/docx-builder'
import { docxBlocks, openFile, paraText, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
const FOUR = ['First paragraph here', 'Second paragraph here', 'Third paragraph here', 'Fourth paragraph here'].map((t) => para(t)).join('')
const serve = async (body: string, parts: DocxParts = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 800 } })
}
const shown = (v: Viewer) => v.page.locator('.de-page-inner [data-pa]').allInnerTexts().then((all) => all.map((t) => t.replace(/[\u200b\n]/g, '')))
const until = async (v: Viewer, want: string[]) => {
  for (let i = 0; i < 40 && JSON.stringify(await shown(v)) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
  expect(await shown(v)).toEqual(want)
}
/** a triple click on the paragraph of `text`, once the editor has followed it */
const triple = async (v: Viewer, text: string) => {
  await v.page.locator('.de-page-inner [data-pa]', { hasText: text }).first().click({ clickCount: 3, position: { x: 12, y: 8 } })
  await v.page.waitForFunction((t) => getSelection()!.toString().trim() === t, text)
  await v.page.waitForTimeout(100)
}
const paste = async (v: Viewer, data: Record<string, string>, root = '.de-pages') => {
  await v.page.evaluate(
    ([d, sel]) => {
      const dt = new DataTransfer()
      for (const [type, x] of Object.entries(d as Record<string, string>)) dt.setData(type, x)
      document.querySelector(sel as string)!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
    },
    [data, root] as const,
  )
}
const compose = async (v: Viewer, text: string) => {
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
  await v.page.waitForTimeout(80)
  await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
  await v.page.waitForTimeout(80)
  await cdp.send('Input.insertText', { text })
}
const said = (bs: Block[]): string => bs.map((b) => (b.t === 'p' ? `${b.sid && b.sid !== 'Normal' ? `${b.sid}:` : ''}${paraText(b)}` : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => said(c.blocks)).join(' ')).join(';')}]` : b.t)).join('|')
const saved = async (v: Viewer) => said(await docxBlocks((await v.save()).bytes))

test('typed, pasted and composed over a paragraph: the next one stays, one Undo gives the old text back', async () => {
  const v = await serve(FOUR)
  const [a, b, c, d] = await shown(v)
  await triple(v, b)
  await v.page.keyboard.type('New')
  await until(v, [a, 'New', c, d])
  expect(await saved(v)).toBe([a, 'New', c, d].join('|'))
  await v.page.keyboard.press('ControlOrMeta+z')
  await until(v, [a, b, c, d])

  for (const data of [{ 'text/plain': 'Pasted' }, { 'text/html': '<p>Pasted</p>' }] as Record<string, string>[]) {
    await triple(v, b)
    await paste(v, data)
    await until(v, [a, 'Pasted', c, d])
    await v.page.keyboard.press('ControlOrMeta+z')
    await until(v, [a, b, c, d])
  }
  await triple(v, b)
  await compose(v, 'đ')
  await until(v, [a, 'đ', c, d])

  // from the start of the line, and up from the start of the one after it
  await v.selectText(a, 'start')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.keyboard.type('Down')
  await until(v, ['Down', 'đ', c, d])
  await v.selectText(d, 'start')
  await v.page.keyboard.press('Shift+ArrowUp')
  await v.page.keyboard.type('Up')
  await until(v, ['Down', 'đ', 'Up', d])

  // Delete takes the paragraph whole
  await triple(v, 'Up')
  await v.page.keyboard.press('Delete')
  await until(v, ['Down', 'đ', d])
  expect(v.errors).toEqual([])
})

test('a heading: the text below it is not made part of it', async () => {
  const v = await serve(para('Title', '<w:pStyle w:val="Heading1"/>') + para('Body text'), { styles })
  await triple(v, 'Title')
  await v.page.keyboard.type('New title')
  await until(v, ['New title', 'Body text'])
  expect(await saved(v)).toBe('Heading1:New title|Body text')
  await triple(v, 'New title')
  await paste(v, { 'text/html': '<table><tr><td>cell</td></tr></table><p>after</p>' })
  await v.page.locator('.de-page td').waitFor()
  await v.page.waitForTimeout(150)
  expect((await saved(v)).split('|').at(-1)).toBe('Body text')
  expect(v.errors).toEqual([])
})

test('the paragraph above a table: the text goes there, in a cell too', async () => {
  const v = await serve(para('Alpha one') + para('Bravo two') + table([['cell a', 'cell b']]) + para('End'))
  await triple(v, 'Bravo two')
  await v.page.keyboard.type('New')
  await until(v, ['Alpha one', 'New', 'cell a', 'cell b', 'End'])
  await triple(v, 'New')
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  await triple(v, 'cell a')
  await v.page.keyboard.type('c')
  await until(v, ['Alpha one', 'New', 'c', 'cell b', 'End'])
  const blocks = await docxBlocks((await v.save()).bytes)
  expect(said(blocks)).toBe('Alpha one|New|[c cell b]|End')
  expect(blocks.map((b) => b.t === 'p' && b.ps.align === 'center')).toEqual([false, true, false, false])
  expect(v.errors).toEqual([])
})

test('a text box on a slide', async () => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const p = (t: string) => `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${t}</a:t></a:r></a:p>`
  const box =
    '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${p('First paragraph')}${p('Second paragraph')}${p('Third paragraph')}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + box + xml.slice(xml.indexOf('</p:spTree>')))
  const v = await viewer({ src: 'gen/over.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/over.pptx', (r) => r.fulfill({ body: Buffer.from(zipSync(z)) })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  const over = async (k: number, act: () => Promise<unknown>, want: string) => {
    const line = v.page.locator(`.de-txt-edit [data-pa="${k}"]`)
    await line.click({ clickCount: 3, position: { x: 12, y: 8 } })
    await v.page.waitForFunction((t) => getSelection()!.toString().trim() === t, (await line.innerText()).trim())
    await v.page.waitForTimeout(100)
    await act()
    await v.page.waitForFunction((t) => [...document.querySelectorAll('.de-txt-edit [data-pa]')].map((e) => (e as HTMLElement).innerText.trim()).join('|') === t, want)
  }
  await over(0, () => v.page.keyboard.type('New'), 'New|Second paragraph|Third paragraph')
  await over(1, () => paste(v, { 'text/plain': 'one\ntwo\n' }, '.de-txt-edit'), 'New|one|two|Third paragraph')
  await over(2, () => compose(v, 'đ'), 'New|one|đ|Third paragraph')
  const { engine } = await openFile((await v.save()).bytes)
  const m = (await engine.call('pptx.slide', [0])) as { els: { t: string; text?: { paras: { runs: { text?: string }[] }[] } }[] }
  expect(m.els.find((e) => e.t === 'shape' && e.text?.paras.length)!.text!.paras.map((q) => q.runs.map((r) => r.text).join(''))).toEqual(['New', 'one', 'đ', 'Third paragraph'])
  expect(v.errors).toEqual([])
})

test('typed over a heading and the start of the line below it: that is no heading, and the text looks as the heading did (#1593)', async () => {
  // (capitals: of the styles in the menu their names are not drawn so, it is said apart)
  const v = await serve(para('Title', '<w:pStyle w:val="Heading1"/>') + para('Body text'), { styles: styles.replace('<w:b/>', '<w:b/><w:caps/>') })
  await v.selectText('Title', 'start')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.keyboard.press('Shift+ArrowRight')
  await v.page.keyboard.type('X')
  await until(v, ['Xody text'])
  const { bytes } = await v.save()
  expect(said(await docxBlocks(bytes))).toBe('Xody text')
  expect(strFromU8(unzipSync(bytes)['word/document.xml'])).toMatch(/<w:p><w:r><w:rPr><w:b\/><w:bCs\/><w:caps\/><w:sz w:val="32"\/><w:szCs w:val="32"\/><\/w:rPr><w:t[^>]*>X</)
  expect(v.errors).toEqual([])
})
