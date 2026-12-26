import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

// Ctrl/⌘+F opens the viewer's Find bar wherever the keyboard is in the viewer: the browser's own find sees only the
// pages that are drawn.

useBrowser()

const bar = (v: Viewer) => v.page.locator('.de-find')
const field = (v: Viewer) => v.page.locator('.de-find input[aria-label="Find"]')
const inField = (v: Viewer) => field(v).evaluate((el) => el === document.activeElement)

async function opens(v: Viewer) {
  await v.page.keyboard.press('Control+f')
  await bar(v).waitFor({ timeout: 5000 })
  expect(await inField(v)).toBe(true)
}
async function closes(v: Viewer) {
  await v.page.keyboard.press('Escape')
  await bar(v).waitFor({ state: 'detached', timeout: 5000 })
}

describe('DOCX: Ctrl+F', () => {
  for (const editable of [false, true]) {
    test(`opens the Find bar again after Escape, and from the title and the zoom buttons (${editable ? 'editing' : 'reading'})`, async () => {
      const v = await viewer({ src: 'samples/sample.docx', editable })
      await v.page.locator('.de-scroll').focus()
      await opens(v)
      await closes(v)
      await opens(v)
      await closes(v)
      await v.page.locator('.de-title').click()
      await opens(v)
      await closes(v)
      await v.btn('Zoom in').click()
      await opens(v)
      expect(v.errors).toEqual([])
    })
  }

  test('typing goes on at the caret once the bar is closed', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await v.selectText('Quarterly Report', 'end')
    await opens(v)
    await closes(v)
    await v.page.keyboard.type('XY')
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Quarterly ReportXY'), null, { timeout: 5000 })
    expect(v.errors).toEqual([])
  })

  test('with the bar open it goes back to the field and selects the query', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await v.selectText('Quarterly Report', 'end')
    await opens(v)
    await v.page.keyboard.type('Report')
    await v.selectText('Quarterly Report', 'end')
    expect(await inField(v)).toBe(false)
    await opens(v)
    await v.page.keyboard.type('Quarterly')
    expect(await field(v).inputValue()).toBe('Quarterly')
    expect(v.errors).toEqual([])
  })

  test('DocxView without DocViewer opens it too', async () => {
    const v = await viewer({ file: 'samples/sample.docx' }, { page: 'view.html' })
    await v.page.locator('.de-page-inner').first().waitFor()
    await v.page.locator('.de-scroll').focus()
    await opens(v)
    await closes(v)
    await opens(v)
    expect(v.errors).toEqual([])
  })

  test('the page around the viewer keeps the key', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.evaluate(() => {
      const el = document.createElement('div')
      el.id = 'outside'
      el.textContent = 'outside'
      el.style.cssText = 'position:fixed;left:0;top:0;z-index:9999;background:#fff'
      document.body.append(el)
      ;(window as unknown as { __taken: boolean[] }).__taken = []
      window.addEventListener('keydown', (e) => e.key === 'f' && (window as unknown as { __taken: boolean[] }).__taken.push(e.defaultPrevented))
    })
    await v.page.locator('#outside').click()
    await v.page.keyboard.press('Control+f')
    await v.page.waitForTimeout(200)
    expect(await bar(v).count()).toBe(0)
    expect(await v.page.evaluate(() => (window as unknown as { __taken: boolean[] }).__taken)).toEqual([false])
  })
})
