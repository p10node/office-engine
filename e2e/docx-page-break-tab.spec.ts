/** A page break that ends its paragraph (#671) and several alignment tabs in one run (#759), as the view shows them */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

async function open(body: string, editable: boolean, settings?: string) {
  const v = await viewer({ editable, onSave: true }, { wait: false })
  // (small pages: five 20 pt lines: four of these and the break fill one)
  const sectPr = '<w:pgSz w:w="12240" w:h="5000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
  const b64 = Buffer.from(await (await bareDocx(body, { sectPr, ...(settings ? { settings } : {}) })).arrayBuffer()).toString('base64')
  await v.page.evaluate(([b]) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b as string), (c) => c.charCodeAt(0))]), name: 'breaks.docx' }), [b64] as const)
  await v.ready('docx')
  if (editable) await v.page.locator('.de-ebar').first().waitFor()
  await v.page.waitForTimeout(300)
  return v
}

/** the page `text` is on, and how far down it that stands (px) */
const at = (v: Viewer, text: string) =>
  v.page.evaluate((needle) => {
    for (const [page, el] of [...document.querySelectorAll<HTMLElement>('.de-page')].entries()) {
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      for (let t = walker.nextNode(); t; t = walker.nextNode()) {
        const i = (t.textContent ?? '').indexOf(needle)
        if (i < 0) continue
        const r = document.createRange()
        r.setStart(t, i)
        r.setEnd(t, i + needle.length)
        const box = r.getBoundingClientRect()
        return { page, top: box.top - el.getBoundingClientRect().top, left: box.left - el.getBoundingClientRect().left, right: box.right - el.getBoundingClientRect().left }
      }
    }
    return null
  }, text)

const br = '<w:r><w:br w:type="page"/></w:r>'
const exact = '<w:spacing w:line="400" w:lineRule="exact"/>'
const block = (n: string) => Array.from({ length: 4 }, (_, i) => para(`${n}${i}`, exact)).join('')

describe('a page break that ends its paragraph (#671)', () => {
  for (const editable of [false, true])
    test(`the next page starts at its top, and a full page adds no empty one (${editable ? 'editing' : 'reading'})`, async () => {
      const v = await open([block('a'), block('b'), block('c')].join(`<w:p><w:pPr>${exact}</w:pPr>${br}</w:p>`), editable)
      const [a, b, c] = [await at(v, 'a0'), await at(v, 'b0'), await at(v, 'c0')]
      expect([a!.page, b!.page, c!.page]).toEqual([0, 1, 2])
      expect(Math.abs(b!.top - a!.top)).toBeLessThan(1)
      expect(await v.page.locator('.de-page').count()).toBe(3)
      await v.page.close()
    })

  test('the mark has its line where the file asks for it', async () => {
    const v = await open(`${para('one')}<w:p>${br}</w:p>${para('two')}`, false, '<w:compat><w:splitPgBreakAndParaMark/></w:compat>')
    const [one, two] = [await at(v, 'one'), await at(v, 'two')]
    expect(two!.top - one!.top).toBeGreaterThan(10)
    await v.page.close()
  })
})

test('each alignment tab of a run that has several goes to its own place (#759)', async () => {
  const run = '<w:r><w:t>Left</w:t><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/><w:t>Middle</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="dot"/><w:t>Right</w:t></w:r>'
  const v = await open(`<w:p>${run}</w:p>`, false)
  const [left, middle, right] = [await at(v, 'Left'), await at(v, 'Middle'), await at(v, 'Right')]
  const page = await v.page.locator('.de-page').first().evaluate((el) => (el as HTMLElement).getBoundingClientRect().width)
  expect(Math.abs((middle!.left + middle!.right) / 2 - page / 2)).toBeLessThan(2)
  // (as far from the right edge as the first word is from the left one: the two margins)
  expect(Math.abs(page - right!.right - left!.left)).toBeLessThan(2)
  await v.page.close()
})

test('in a table cell a page break at the end of a paragraph adds no line, as in the PDF: only the body has page breaks (#671, #1735)', async () => {
  const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>one</w:t></w:r>${br}</w:p>${para('two')}</w:tc></w:tr></w:tbl>`
  const v = await open(cell, false)
  const [one, two] = [await at(v, 'one'), await at(v, 'two')]
  const line = await v.page.locator('.de-page .de-p').first().evaluate((el) => (el as HTMLElement).offsetHeight)
  expect(two!.top - one!.top).toBeLessThan(1.5 * line)
  await v.page.close()
})

test('after an edit beside it, the mark still takes no line, as in the PDF of the saved file (#671)', async () => {
  const v = await open(`${para('one')}<w:p>${br}</w:p>${para('two')}`, true)
  const top = (await at(v, 'one'))!.top
  expect(Math.abs((await at(v, 'two'))!.top - top)).toBeLessThan(1)
  await v.page.locator('.de-page .de-p', { hasText: 'one' }).click()
  await v.page.keyboard.press('End')
  await v.page.keyboard.press('Delete')
  await v.page.waitForTimeout(500)
  const two = (await at(v, 'two'))!
  expect(two.page).toBe(1)
  expect(Math.abs(two.top - top)).toBeLessThan(1)
  expect(v.errors).toEqual([])
  await v.page.close()
})
