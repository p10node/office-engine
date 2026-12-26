import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

// On a phone's screen, or a short one, the Find bar and the dialogs stay on it (#290, #449).

useBrowser()

/** the viewer in editing mode, its toolbar laid out */
async function editing(kind: 'docx' | 'xlsx', width: number, height: number, texts?: 'de') {
  const v = await viewer({ src: `samples/sample.${kind}`, editable: true, onSave: true, ...(texts ? { texts } : {}) }, { viewport: { width, height } })
  // (the button's text is German where the texts are)
  const mode = v.page.locator('.de-bar button.de-mode', { hasText: texts ? 'Bearbeiten' : 'Edit' })
  if (await mode.count()) await mode.click()
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForTimeout(400)
  return v
}

/** a toolbar button by its label, under "More" where the toolbar is too narrow for it */
async function tool(v: Viewer, label: string, more = 'More tools') {
  const b = v.page.locator(`button[aria-label^="${label}"]`).first()
  if (!(await b.isVisible())) await v.page.locator(`button[aria-label="${more}"]`).click()
  return b
}

/** the bar and whatever in it is not wholly on the screen */
const offScreen = (v: Viewer) =>
  v.page.locator('.de-find').evaluate((bar) =>
    [bar, ...bar.querySelectorAll('input, button, label, .de-find-count:not(:empty)')].flatMap((el) => {
      const r = el.getBoundingClientRect()
      return r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight ? [] : [`${el.getAttribute('aria-label') ?? (el.textContent || el.className)}: ${Math.round(r.left)}…${Math.round(r.right)}`]
    }),
  )

describe('the Find bar on a narrow screen', () => {
  for (const [kind, width] of [['xlsx', 360], ['docx', 390]] as const) {
    for (const texts of [undefined, 'de'] as const) {
      test(`${kind} at ${width}px, ${texts ?? 'en'}: chosen under More it closes the menu, and all of it is on the screen, with Replace too`, async () => {
        const v = await editing(kind, width, 740, texts)
        const [more, find, replace] = texts ? ['Weitere Werkzeuge', 'Suchen und Ersetzen', 'Ersetzen'] : ['More tools', 'Find & replace', 'Replace']
        const button = await tool(v, find, more)
        expect(await v.page.locator('.de-ebar-more').count()).toBe(1)
        await button.click()
        await v.page.locator('.de-find').waitFor()
        await v.page.locator('.de-ebar-more').waitFor({ state: 'detached', timeout: 5000 })
        expect(await offScreen(v)).toEqual([])
        await v.page.locator(`.de-find button[aria-label="${replace}"]`).click()
        await v.page.locator('.de-find input').nth(kind === 'xlsx' ? 4 : 1).waitFor()
        expect(await offScreen(v)).toEqual([])
        // asked for again while the keyboard is in the bar: the menu does not stay over it
        await (await tool(v, find, more)).click()
        await v.page.locator('.de-ebar-more').waitFor({ state: 'detached', timeout: 5000 })
        expect(v.errors).toEqual([])
      })
    }
  }
})

describe('dialogs on a short screen', () => {
  for (const [width, height] of [[844, 390], [390, 440]]) {
    for (const name of ['Document details', 'Page setup', 'Header & footer']) {
      test(`${name} at ${width} × ${height}: the box and its buttons are on the screen, the content scrolls to its end`, async () => {
        const v = await editing('docx', width, height)
        if (name === 'Document details') await v.menu(name)
        else await (await tool(v, name)).click()
        const dlg = v.page.getByRole('dialog')
        await dlg.waitFor()
        const inside = async (selector: string) => {
          for (const el of await dlg.locator(selector).all()) {
            const b = (await el.boundingBox())!
            expect(b.x).toBeGreaterThanOrEqual(0)
            expect(b.y).toBeGreaterThanOrEqual(0)
            expect(b.x + b.width).toBeLessThanOrEqual(width)
            expect(b.y + b.height).toBeLessThanOrEqual(height)
          }
        }
        await inside('.de-dialog-title, .de-dialog-btns button')
        const body = dlg.locator('.de-dialog-body')
        const box = (await body.boundingBox())!
        await v.page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
        await v.page.mouse.wheel(0, 3000)
        await v.page.waitForTimeout(300)
        // how far its last row ends below what is seen of the content
        expect(await body.evaluate((el) => el.lastElementChild!.getBoundingClientRect().bottom - el.getBoundingClientRect().bottom)).toBeLessThanOrEqual(1)
        expect(await body.evaluate((el) => el.scrollWidth - el.clientWidth)).toBeLessThanOrEqual(0)
        await inside('.de-dialog-title, .de-dialog-btns button')
        expect(v.errors).toEqual([])
      })
    }
  }
})
