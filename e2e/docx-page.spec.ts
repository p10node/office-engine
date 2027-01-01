import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { DocxMeta } from '../src/core/docx/types'
import { bareDocx, mode, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const SHOTS = process.env.E2E_SHOTS

async function metaOf(bytes: Uint8Array): Promise<DocxMeta> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new Blob([bytes as BlobPart]), {})
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:meta').at(-1)!.data
}

const open = async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForFunction(() => window.__events.some((e) => e.type === 'load'))
  return v
}

const pageBox = async (v: Viewer) => (await v.page.locator('.de-page').first().boundingBox())!

describe('docx page setup', () => {
  test('A4 landscape, narrow margins, two columns: laid out, saved, undone', async () => {
    const v = await open()
    const before = await pageBox(v)
    expect(before.height).toBeGreaterThan(before.width)
    await v.btn('Page setup').click()
    const dlg = v.page.locator('form[aria-label="Page setup"]')
    await dlg.waitFor()
    await dlg.locator('select[aria-label="Paper size"]').selectOption('a4')
    await dlg.getByText('Landscape').click()
    await dlg.locator('select[aria-label="Margin preset"]').selectOption({ label: 'Narrow' })
    await dlg.locator('input[name="de-ps-cols"]').nth(1).check()
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForTimeout(600)

    const after = await pageBox(v)
    expect(after.width / after.height).toBeCloseTo(841.9 / 595.3, 1)
    expect(await v.page.locator('.de-page').first().locator('.de-page-cols > .de-page-col').count()).toBe(2)
    if (SHOTS) await v.page.screenshot({ path: `${SHOTS}/page-setup-2cols.png` })

    const m = await metaOf((await v.save()).bytes)
    expect(m.page.w).toBeCloseTo(841.9, 0)
    expect(m.page.h).toBeCloseTo(595.3, 0)
    expect(m.page.mt).toBeCloseTo(36, 0)
    expect(m.page.ml).toBeCloseTo(36, 0)
    expect(m.page.cols).toBe(2)

    // one undo puts the whole setup back
    await v.btn('Undo').click()
    await v.page.waitForTimeout(600)
    const back = await pageBox(v)
    expect(back.height).toBeGreaterThan(back.width)
    expect(await v.page.locator('.de-page-cols').count()).toBe(0)
    const m2 = await metaOf((await v.save()).bytes)
    expect(m2.page.w).toBeCloseTo(612, 0)
    expect(m2.page.cols).toBeUndefined()
    expect(v.errors).toEqual([])
  })

  test('margins that leave no room are refused in the dialog', async () => {
    const v = await open()
    await v.btn('Page setup').click()
    const dlg = v.page.locator('form[aria-label="Page setup"]')
    await dlg.locator('input[aria-label="Left margin (cm)"]').fill('12')
    await dlg.locator('input[aria-label="Right margin (cm)"]').fill('12')
    expect(await dlg.getByRole('button', { name: 'Apply' }).isDisabled()).toBe(true)
    await v.page.keyboard.press('Escape')
    expect(await dlg.count()).toBe(0)
  })

  test('margins typed in the locale of the viewer (de-DE: 2,5 cm); one that is not a number is refused, never a prefix (#17)', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, locale: 'de-DE' })
    await v.page.locator('.de-ebar').waitFor()
    const before = (await metaOf((await v.save()).bytes)).page
    await v.btn('Page setup').click()
    const dlg = v.page.locator('form[aria-label="Page setup"]')
    const left = dlg.locator('input[aria-label="Left margin (cm)"]')
    expect(await left.inputValue()).toBe(String(+(before.ml / (72 / 2.54)).toFixed(2)).replace('.', ','))
    const apply = dlg.getByRole('button', { name: 'Apply' })
    for (const bad of ['2.5', '2,5cm', '']) {
      await left.fill(bad)
      expect([bad, await apply.isDisabled()]).toEqual([bad, true])
    }
    await left.fill('2,5')
    expect(await apply.isDisabled()).toBe(false)
    await apply.click()
    await v.page.waitForTimeout(600)
    const after = (await metaOf((await v.save()).bytes)).page
    expect(after.ml).toBeCloseTo(2.5 * (72 / 2.54), 1)
    expect(after.mr).toBeCloseTo(before.mr, 1)
    expect(v.errors).toEqual([])
  })
})

/** A4 sheets with inch margins: portrait, and on its side */
const paper = (w: number, h: number) => `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`
const TALL = paper(11906, 16838)
const WIDE = paper(16838, 11906)
const sectionEnd = (s: string) => `<w:p><w:pPr><w:sectPr>${s}</w:sectPr></w:pPr></w:p>`

async function openBuilt(body: string, sectPr: string) {
  const v = await viewer({ editable: true }, { wait: false })
  const b64 = Buffer.from(await (await bareDocx(body, { sectPr, settings: mode(15) })).arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'sections.docx' }), b64)
  await v.page.waitForFunction(() => /Page \d+ of \d+ ·/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''))
  return v
}

describe('docx sections of different paper', () => {
  test('a table inserted is as wide as the column the caret is in, a picture in it as wide as its cell', async () => {
    for (const [first, second, width] of [['Bravo', 'Alpha', 602], ['Alpha', 'Bravo', 931]] as const) {
      const v = await openBuilt(`${para('Alpha one')}${sectionEnd(TALL)}${para('Bravo two')}`, WIDE)
      // (a click that only moves the caret renders nothing)
      for (const text of [first, second]) {
        await v.page.locator('.de-scroll').evaluate((el, down) => (el.scrollTop = down ? el.scrollHeight : 0), text === 'Bravo')
        await v.page.locator('.de-pages .de-p', { hasText: text }).click()
        await v.page.keyboard.press('End')
      }
      await v.btn('Insert table').click()
      await v.page.locator('.de-gridpick button').nth(8 + 1).click()
      await v.page.locator('.de-pages table').waitFor()
      const chooser = v.page.waitForEvent('filechooser')
      await v.btn('Insert image').click()
      await (await chooser).setFiles({ name: 'wide.svg', mimeType: 'image/svg+xml', buffer: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="4000" height="200"><rect width="4000" height="200"/></svg>') })
      await v.page.locator('.de-pages img').waitFor()
      const widths = await v.page.locator('.de-pages table, .de-pages img').evaluateAll((els) => els.map((el) => (el as HTMLElement).offsetWidth))
      // (the caret is in the first of the table's two cells, whose margins are 14.4 px together)
      expect(widths.length).toBe(2)
      expect(Math.abs(widths[0] - width)).toBeLessThanOrEqual(2)
      expect(Math.abs(widths[1] - (width / 2 - 14.4))).toBeLessThanOrEqual(2)
      expect(v.errors).toEqual([])
      await v.page.context().close()
    }
  })

  test('page setup in the middle of a long document: the paragraph read stays where it was', async () => {
    const text = (tag: string) => Array.from({ length: 500 }, (_, i) => para(`${tag}${i} ${'lorem ipsum dolor sit amet '.repeat(8)}`)).join('')
    const v = await openBuilt(`${text('A')}${sectionEnd(TALL)}${text('B')}${sectionEnd(WIDE)}${text('C')}`, TALL)
    const loaded = () => v.page.waitForFunction(() => /Page \d+ of \d+ ·/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''))
    await v.page.locator('.de-scroll').evaluate((el) => (el.scrollTop = el.scrollHeight / 2))
    const top = () =>
      v.page.evaluate(() => {
        const box = document.querySelector('.de-scroll')!.getBoundingClientRect()
        const el = [...document.querySelectorAll('.de-pages [data-pa]:not([data-from])')].find((e) => e.getBoundingClientRect().bottom > box.top + 1)
        return el ? { text: el.textContent!.split(' ')[0], dy: el.getBoundingClientRect().top - box.top } : null
      })
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages .de-p')].some((p) => /^B\d/.test(p.textContent ?? '')))
    const before = (await top())!
    await v.btn('Page setup').click()
    const dlg = v.page.locator('form[aria-label="Page setup"]')
    await dlg.locator('input[aria-label^="Left margin"]').fill('7')
    const pages = () => v.status().then((s) => Number(/of (\d+)/.exec(s)![1]))
    const was = await pages()
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForFunction((n) => Number(/of (\d+)/.exec(document.querySelector('.de-bar .de-status')?.textContent ?? '')?.[1]) > n, was)
    await loaded()
    // (the same paragraph, at the same height of the box)
    const after = await v.page.evaluate((t) => {
      const box = document.querySelector('.de-scroll')!.getBoundingClientRect()
      const el = [...document.querySelectorAll('.de-pages [data-pa]:not([data-from])')].find((e) => e.textContent!.startsWith(`${t} `))
      return el ? el.getBoundingClientRect().top - box.top : null
    }, before.text)
    expect(after).not.toBeNull()
    expect(Math.abs(after! - before.dy)).toBeLessThanOrEqual(8)
    expect(v.errors).toEqual([])
  })
})
