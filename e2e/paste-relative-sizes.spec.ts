/** A line of a web page with sizes in `em`, copied by the browser itself and pasted into a slide and into a document (#1785) */
import { expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const LINE = '<p style="font-size:18pt">x<span style="font-size:0.6em;vertical-align:super">2</span> H<span style="font-size:0.6em;vertical-align:sub">2</span>O <span style="font-size:1.5em">big</span></p>'

/** what the browser puts on the clipboard of `html` (one clipboard for all that runs: until it is this one's) */
async function copied(v: Viewer, html: string): Promise<string> {
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.page.evaluate((html) => {
    const box = document.body.appendChild(document.createElement('div'))
    box.id = 'from'
    box.style.cssText = 'position:fixed;top:0;left:0;z-index:99999;background:#fff;user-select:text'
    box.innerHTML = html
  }, html)
  for (let i = 0; i < 20; i++) {
    await v.page.evaluate(() => getSelection()!.selectAllChildren(document.querySelector('#from p')!))
    await v.page.keyboard.press('ControlOrMeta+c')
    const got = await v.page.evaluate(async () => {
      const [item] = await navigator.clipboard.read()
      return item.types.includes('text/html') ? (await item.getType('text/html')).text() : ''
    })
    if (!got.includes('0.6em')) continue
    await v.page.evaluate(() => document.getElementById('from')!.remove())
    return got
  }
  throw new Error('the line was not copied')
}
const paste = (v: Viewer, html: string) =>
  v.page.evaluate((html) => {
    const dataTransfer = new DataTransfer()
    dataTransfer.setData('text/html', html)
    dataTransfer.setData('text/plain', 'x2 H2O big')
    document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer, bubbles: true, cancelable: true }))
  }, html)

test('into a slide', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  const html = await copied(v, LINE)
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
  await paste(v, html)
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('big'))
  await v.page.keyboard.press('Escape')
  const xml = strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))['ppt/slides/slide1.xml'])
  const runs = [...xml.matchAll(/<a:rPr\b([^>]*?)\/?>(?:(?!<a:rPr\b|<a:t>).)*<a:t>([^<]*)<\/a:t>/gs)].map((m) => [m[2], Number(/\bsz="(\d+)"/.exec(m[1])?.[1]) / 100, Number(/\bbaseline="(-?\d+)"/.exec(m[1])?.[1] ?? 0)])
  expect(runs.slice(0, 6)).toEqual([['x', 18, 0], ['2', 18, 30000], [' H', 18, 0], ['2', 18, -25000], ['O ', 18, 0], ['big', 27, 0]])
  expect(v.errors).toEqual([])
})

test('into a document', async () => {
  const b64 = Buffer.from(await (await bareDocx(para(''))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.ready('docx')
  const html = await copied(v, LINE)
  await v.page.locator('.de-page-body .de-p').first().click()
  await paste(v, html)
  await v.page.waitForFunction(() => document.querySelector('.de-page-body')?.textContent?.includes('big'))
  // (raised text is drawn at 65 % of its size)
  const sizes = await v.page.locator('.de-page-body .de-p').first().locator('span').evaluateAll((els) => els.filter((e) => !e.children.length && e.textContent!.replace(/\u200b/g, '')).map((e) => [e.textContent, Math.round(parseFloat(getComputedStyle(e).fontSize) * 7.5) / 10]))
  expect(sizes).toEqual([['x', 18], ['2', 11.7], [' H', 18], ['2', 11.7], ['O ', 18], ['big', 27]])
  expect(v.errors).toEqual([])
})
