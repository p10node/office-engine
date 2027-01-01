/** The slide of a picture and its caption as PowerPoint saves it empty: all three placeholders are there to edit (#1645) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const SLIDE = 'ppt/slides/slide1.xml', RELS = 'ppt/slides/_rels/slide1.xml.rels'
const holder = (id: number, ph: string, body = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="P${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr/>${body}</p:sp>`
const file = (() => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${holder(2, 'type="title"')}${holder(3, 'type="pic" idx="1"', '')}${holder(4, 'type="body" sz="half" idx="2"')}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  z[RELS] = strToU8(strFromU8(z[RELS]).replace(/slideLayout\d+\.xml/, 'slideLayout9.xml'))
  return zipSync(z)
})()
const open = (editable: boolean) =>
  viewer({ src: 'gen/caption.pptx', name: 'caption.pptx', editable, onSave: true }, { setup: async (v) => void (await v.page.route('**/gen/caption.pptx', (r) => r.fulfill({ body: Buffer.from(file) }))) })
/** what is seen of the empty boxes of a slide: the prompt and the frame */
const prompts = (v: Awaited<ReturnType<typeof open>>, slide = '.de-slide-frame[data-slide="1"]') =>
  v.page.locator(`${slide} .de-el > .de-txt`).evaluateAll((els) => els.map((e) => `${getComputedStyle(e, '::after').content.replaceAll('"', '')}|${getComputedStyle(e).outlineStyle}`))

test('while editing it is seen, selected, moved, deleted and brought back; opened and only looked at, the file stays', async () => {
  const v = await open(true)
  const box = v.page.locator('.de-slide-frame[data-slide="1"] [data-sid="3"]')
  await box.waitFor()
  expect(await prompts(v)).toEqual(['Click to add title|dashed', 'Click to add text|dashed', 'Click to add text|dashed'])
  const at = (await box.boundingBox())!
  expect(Math.min(at.width, at.height)).toBeGreaterThan(100)
  // into it and out again
  await v.page.mouse.click(at.x + at.width / 2, at.y + at.height / 2)
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.locator('.de-shape-sel').waitFor()
  expect(strFromU8(unzipSync((await v.save()).bytes)[SLIDE])).toBe(strFromU8(unzipSync(file)[SLIDE]))
  await v.page.keyboard.press('ArrowRight')
  await v.page.waitForFunction((x) => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid="3"]')!.getBoundingClientRect().x > x + 1, at.x)
  await v.page.keyboard.press('Delete')
  await box.waitFor({ state: 'detached' })
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await box.waitFor()
  expect((await prompts(v)).length).toBe(3)
  expect(v.errors).toEqual([])
})

test('nothing of it is seen in the viewer and in a slide show', async () => {
  const v = await open(false)
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid="3"]').waitFor({ state: 'attached' })
  expect(await prompts(v)).toEqual(['none|none', 'none|none', 'none|none'])
  const e = await open(true)
  await e.page.locator('.de-slide-frame[data-slide="1"] [data-sid="3"]').waitFor()
  await e.page.keyboard.press('F5')
  await e.page.locator('.de-present .de-slide').waitFor()
  expect(await prompts(e, '.de-present')).toEqual(['none|none', 'none|none', 'none|none'])
  expect([...v.errors, ...e.errors]).toEqual([])
})
