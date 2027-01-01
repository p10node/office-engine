/** Lists of a web page pasted into a slide: their numbers, marks and alignment, on screen, in the file and with others (#1786) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, unzipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 24_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

/** as Chrome writes a selection of a page: the look of each element in its style (the clipboard itself is one for all that runs) */
const PAGE = `<meta charset='utf-8'><ol start="3" style="color: rgb(0, 0, 0); text-align: start;"><li>three</li></ol><ol style="text-align: start; list-style-type: lower-alpha;"><li>letter</li></ol><ol style="text-align: start; list-style-type: upper-roman;"><li>roman</li></ol><ol class="x" reversed="" style="list-style-type: lower-roman; text-align: start;"><li>five</li><li>six<ul><li>in</li></ul></li></ol><ul class="o" style="list-style: square; text-align: start;"><li>box</li></ul><p style="text-align: right;">to the right</p>`
const WANT = ['3. three', 'a. letter', 'I. roman', 'ii. five', 'i. six', '○ in', '■ box', ' to the right']

const paste = (v: Viewer, html: string) =>
  v.page.evaluate((html) => {
    const dataTransfer = new DataTransfer()
    dataTransfer.setData('text/html', html)
    dataTransfer.setData('text/plain', 'x')
    document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer, bubbles: true, cancelable: true }))
  }, html)
const first = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first()
async function edit(v: Viewer) {
  await first(v).click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
}
const edited = (v: Viewer) => v.page.locator('.de-txt-edit [data-pa]').evaluateAll((els) => els.map((e) => `${(e as HTMLElement).dataset.bul ?? ''} ${e.textContent}`))
/** the slide itself: what is read in it, spaces left out */
const shown = (v: Viewer) => first(v).evaluate((e) => (e.textContent ?? '').replace(/\s/g, ''))

test('lists of a page keep their numbers, letters and marks; one undo takes them back', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await edit(v)
  const was = await edited(v)
  await paste(v, PAGE)
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('to the right'))
  expect(await edited(v)).toEqual(WANT)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction(() => !document.querySelector('.de-txt-edit')?.textContent?.includes('to the right'))
  expect(await edited(v)).toEqual(was)
  await v.page.keyboard.press('ControlOrMeta+Shift+z')
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('to the right'))
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.waitForFunction(() => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid]')?.textContent?.includes('to the right'))
  expect(await shown(v)).toBe(WANT.join('').replace(/\s/g, ''))
  const xml = strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
  const said = [...xml.matchAll(/<a:buAutoNum [^>]*>|<a:buChar [^>]*>/g)].map((m) => m[0])
  expect(said).toEqual(['<a:buAutoNum type="arabicPeriod" startAt="3"/>', '<a:buAutoNum type="alphaLcPeriod"/>', '<a:buAutoNum type="romanUcPeriod"/>', '<a:buAutoNum type="romanLcPeriod" startAt="2"/>', '<a:buAutoNum type="romanLcPeriod"/>', '<a:buChar char="○"/>', '<a:buChar char="■"/>'])
  expect(xml.match(/<a:pPr[^>]*algn="r"/g)).toHaveLength(1)
  expect(v.errors).toEqual([])
})

test('in a room the others see the same numbers and marks', async () => {
  const id = `l${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.pptx`), headers: { 'X-File-Name': 'sample.pptx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.pptx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    await v.page.locator('.de-thumb').nth(2).waitFor()
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  await edit(ann)
  await paste(ann, PAGE)
  for (const v of [bob, ann]) {
    if (v === ann) await v.page.keyboard.press('Escape')
    await v.page.waitForFunction(() => document.querySelector('.de-slide-frame[data-slide="1"] .de-slide [data-sid]')?.textContent?.includes('to the right'))
    expect(await shown(v)).toBe(WANT.join('').replace(/\s/g, ''))
  }
  expect([...ann.errors, ...bob.errors]).toEqual([])
})
