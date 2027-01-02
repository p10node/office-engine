/**
 * "Keep lines together" on a paragraph longer than a page (#1732), on the pages of the view: where it begins, with a
 * heading, and when text is typed into it or the setting is turned on. (The rule itself: test/docx-keep-lines-long.)
 */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const line = (n: number, name: string) => Array.from({ length: n }, (_, i) => `<w:t>${name}${i + 1}</w:t>`).join('<w:br/>')
/** a paragraph of `n` lines, "A1" to "An" */
const lines = (name: string, n: number, pPr = '') => `<w:p><w:pPr>${pPr}<w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/></w:pPr><w:r>${line(n, name)}</w:r></w:p>`
const KEEP = '<w:keepLines/>'
/** pages of ten lines */
const SECT = '<w:pgSz w:w="6000" w:h="5000"/><w:pgMar w:top="1000" w:right="600" w:bottom="1000" w:left="600" w:header="0" w:footer="0" w:gutter="0"/>'

async function open(body: string) {
  const bytes = Buffer.from(await (await bareDocx(body, { sectPr: SECT })).arrayBuffer())
  const v = await viewer({ src: 'gen/keep.docx', editable: true, onSave: true }, { viewport: { width: 1200, height: 2000 }, setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: bytes, contentType: 'application/octet-stream' })) })
  await v.page.locator('.de-pages .de-page-body [data-pa]').first().waitFor()
  return v
}

/** the first line of each page and the pages there are */
const tops = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page')].map((page) => {
      const body = page.querySelector('.de-page-body')!
      const box = body.getBoundingClientRect()
      const walk = document.createTreeWalker(body, NodeFilter.SHOW_TEXT)
      const range = document.createRange()
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        for (const m of n.nodeValue!.matchAll(/\w+/g)) {
          range.setStart(n, m.index)
          range.setEnd(n, m.index + m[0].length)
          const r = range.getBoundingClientRect()
          // (a part of a paragraph has all its text, moved up: only what is on the page counts)
          if (r.height && r.top >= box.top - 2 && r.bottom <= box.bottom + 4) return m[0]
        }
      }
      return ''
    }),
  )
const see = async (v: Viewer, pages: string[]) => {
  for (let i = 0; i < 60 && JSON.stringify(await tops(v)) !== JSON.stringify(pages); i++) await v.page.waitForTimeout(100)
  expect(await tops(v)).toEqual(pages)
}

test('it begins at the top of the next page, and ends on the page after it', async () => {
  const v = await open(lines('A', 4) + lines('B', 24, KEEP) + lines('C', 2))
  await see(v, ['A1', 'B1', 'B11', 'B21'])
  expect(v.errors).toEqual([])
  await v.page.close()
})

test('a heading that keeps with it goes along', async () => {
  const v = await open(lines('A', 4) + lines('H', 1, '<w:keepNext/>') + lines('B', 24, KEEP) + lines('C', 2))
  await see(v, ['A1', 'H1', 'B10', 'B20'])
  await v.page.close()
})

test('it goes back when the text above it goes, and moves on again with undo', async () => {
  const v = await open(lines('A', 1) + lines('B', 24, KEEP) + lines('C', 2))
  await see(v, ['A1', 'B1', 'B11', 'B21'])
  await v.selectText('A1', 'end')
  for (const key of ['Backspace', 'Backspace', 'Delete']) await v.page.keyboard.press(key)
  await see(v, ['B1', 'B11', 'B21'])
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Control+z')
  await see(v, ['A1', 'B1', 'B11', 'B21'])
  expect(v.errors).toEqual([])
  await v.page.close()
})

test('lines typed into it until it is longer than a page', async () => {
  const v = await open(lines('A', 4) + lines('B', 9, KEEP) + lines('C', 2))
  await see(v, ['A1', 'B1', 'C1'])
  await v.selectText('B9', 'end')
  for (let i = 1; i < 5; i++) {
    await v.page.keyboard.press('Shift+Enter')
    await v.page.keyboard.type(`N${i}`)
  }
  await see(v, ['A1', 'B1', 'N2'])
  await v.page.close()
})
