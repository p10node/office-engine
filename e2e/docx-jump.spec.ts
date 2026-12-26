import { expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { useBrowser, viewer, type Viewer } from './harness'

// Find and the outline scroll to their target, then select it once the scroll has come to rest, some frames later.
// What the reader does in the document meanwhile comes first: the late selection is dropped, and the next key typed
// goes where the reader put the caret, instead of replacing the word found.

useBrowser()

const TARGET = 'alpha TARGETWORD omega'

/** `cpu`: the page that many times slower, from before the document is read */
async function open(fillers = 300, cpu = 0): Promise<Viewer> {
  const blob = await parasToDocx([
    { runs: [{ text: 'Start here' }] },
    { runs: [{ text: TARGET }] },
    { runs: [{ text: 'NEIGHBOR line' }] },
    ...Array.from({ length: fillers }, (_, i) => ({ runs: [{ text: `Filler ${i + 1}` }] })),
    { heading: 1, runs: [{ text: 'Far heading' }] },
    { runs: [{ text: 'After the heading' }] },
  ])
  const v = await viewer({ editable: true })
  if (cpu) await (await v.ctx.newCDPSession(v.page)).send('Emulation.setCPUThrottlingRate', { rate: cpu })
  await v.page.evaluate((bytes) => window.__setProps({ src: new Uint8Array(bytes), name: 'jump.docx' }), [...new Uint8Array(await blob.arrayBuffer())])
  await v.ready('docx')
  return v
}

/** every animation frame `ms` late (a busy machine), or on time again with 0; a frame cancelled is cancelled however late */
async function slowFrames(v: Viewer, ms: number) {
  await v.page.evaluate((ms) => {
    const w = window as unknown as { __frames?: { raf: typeof requestAnimationFrame; caf: typeof cancelAnimationFrame } }
    w.__frames ??= { raf: window.requestAnimationFrame.bind(window), caf: window.cancelAnimationFrame.bind(window) }
    const { raf, caf } = w.__frames
    if (!ms) {
      window.requestAnimationFrame = raf
      window.cancelAnimationFrame = caf
      return
    }
    const late = new Map<number, { frame: number; timer?: ReturnType<typeof setTimeout> }>()
    let next = 1e9
    window.requestAnimationFrame = (cb) => {
      const id = next++
      const entry: { frame: number; timer?: ReturnType<typeof setTimeout> } = {
        frame: raf(() => {
          entry.timer = setTimeout(() => {
            late.delete(id)
            cb(performance.now())
          }, ms)
        }),
      }
      late.set(id, entry)
      return id
    }
    window.cancelAnimationFrame = (id) => {
      const entry = late.get(id)
      if (!entry) return caf(id)
      caf(entry.frame)
      clearTimeout(entry.timer)
      late.delete(id)
    }
  }, ms)
}

/** the document's selection (not a field's): its text, when it is in the pages */
const docSelection = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()
    return s?.anchorNode && document.querySelector('.de-pages')?.contains(s.anchorNode) ? s.toString() : null
  })

async function find(v: Viewer, q: string) {
  await v.btn('Find & replace').click()
  const input = v.page.locator('.de-find input[aria-label="Find"]')
  await input.fill(q)
  await v.page.locator('.de-find-count', { hasText: '1' }).waitFor()
  return input
}

for (const how of ['clicked', 'put by the host'] as const) {
  test(`a caret ${how} in the text while Find is on its way stays where it is put`, async () => {
    const v = await open()
    await find(v, 'TARGETWORD')
    await slowFrames(v, 1000)
    await v.page.keyboard.press('Enter')
    if (how === 'clicked') {
      const at = await v.page.evaluate(() => {
        const root = document.querySelector('.de-pages')!
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          const i = n.textContent!.indexOf('NEIGHBOR')
          if (i < 0) continue
          const r = document.createRange()
          r.setStart(n, i + 'NEIGHBOR'.length)
          r.collapse(true)
          const box = r.getBoundingClientRect()
          return { x: box.left, y: box.top + box.height / 2 }
        }
        return null
      })
      expect(at).not.toBeNull()
      await v.page.mouse.click(at!.x, at!.y)
    } else await v.selectText('NEIGHBOR', 'end')
    // Find's late selection would come within this, and the keys typed next would replace the word
    await v.page.waitForTimeout(3500)
    await slowFrames(v, 0)
    await v.page.keyboard.type('XY')
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('XY'))
    const text = await v.pagesText()
    expect(text).toContain(TARGET)
    expect(text).toContain('NEIGHBORXY line')
    expect(v.errors).toEqual([])
  })
}

test('with nothing done meanwhile, Find still selects what it found, however late the frames', async () => {
  const v = await open()
  const input = await find(v, 'TARGETWORD')
  await slowFrames(v, 300)
  await v.page.keyboard.press('Enter')
  await v.page.waitForTimeout(3500)
  await slowFrames(v, 0)
  // the keyboard stays in the Find field; a command of the toolbar goes to the word found
  expect(await input.evaluate((el) => el === document.activeElement)).toBe(true)
  await v.btn('Bold (').click()
  await v.page.waitForFunction(() => {
    const root = document.querySelector('.de-pages')!
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.textContent === 'TARGETWORD') return Number(getComputedStyle(n.parentElement!).fontWeight) >= 600
    return false
  }, null, { timeout: 10_000 })
  expect(v.errors).toEqual([])
})

test('Enter in the Find bar goes from match to match and leaves the text as it is', async () => {
  const v = await open()
  const before = await v.pagesText()
  const input = await find(v, 'or')
  const count = v.page.locator('.de-find-count')
  // TARGETWORD, NEIGHBOR
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 2')
  const step = async (key: string, at: string) => {
    await v.page.keyboard.press(key)
    await v.page.waitForTimeout(500)
    expect(await count.textContent()).toBe(at)
    expect(await input.evaluate((el) => el === document.activeElement)).toBe(true)
  }
  await step('Enter', '2 / 2')
  await step('Enter', '1 / 2')
  await step('Shift+Enter', '2 / 2')
  await step('Enter', '1 / 2')
  expect(await v.pagesText()).toBe(before)
  // a letter after the "Next" button goes into the field too
  await v.btn('Next').click()
  await v.page.waitForTimeout(500)
  await v.page.keyboard.type('z')
  expect(await input.inputValue()).toBe('orz')
  expect(await v.pagesText()).toBe(before)
  expect(v.errors).toEqual([])
})

test('a query typed on while Find is on its way: the match of the query before is not selected', async () => {
  const v = await open()
  const input = await find(v, 'TARGET')
  await slowFrames(v, 1000)
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('End')
  await v.page.keyboard.type('WORD')
  await v.page.waitForTimeout(3500)
  await slowFrames(v, 0)
  expect(await docSelection(v)).toBeNull()
  expect(await input.inputValue()).toBe('TARGETWORD')
  expect(v.errors).toEqual([])
})

test('a field gone to while the outline is on its way keeps the keys typed', async () => {
  const v = await open()
  const input = await find(v, 'NEIGHBOR')
  await v.btn('Document outline').click()
  await slowFrames(v, 1000)
  await v.page.locator('.de-outline-item', { hasText: 'Far heading' }).click({ force: true })
  await input.click({ force: true })
  await v.page.waitForTimeout(3500)
  await slowFrames(v, 0)
  await v.page.keyboard.type('abc')
  expect(await input.inputValue()).toBe('NEIGHBORabc')
  expect(await v.pagesText()).not.toContain('abcFar heading')
  expect(v.errors).toEqual([])
})

test('a heading not laid out yet when it is clicked in the outline (a long document, a slow machine) is gone to once it is', async () => {
  // the pages are cut as the blocks are measured, a batch per render: slowed from the start, the far heading is not on a
  // page yet when it is clicked, and the click was lost
  const v = await open(600, 6)
  await v.selectText('Start here', 'start')
  await v.btn('Document outline').click()
  await v.page.locator('.de-outline-item', { hasText: 'Far heading' }).click()
  await v.page.waitForFunction(() => getSelection()?.anchorNode?.parentElement?.closest('[data-pa]')?.textContent === 'Far heading', null, { timeout: 60_000 })
  await v.page.keyboard.type('Z')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('ZFar heading'))
  expect(v.errors).toEqual([])
})

test('the outline puts the caret at the heading it scrolled to, from a caret pages above', async () => {
  const v = await open()
  await v.selectText('Start here', 'start')
  await v.btn('Document outline').click()
  await v.page.locator('.de-outline-item', { hasText: 'Far heading' }).click()
  await v.page.waitForFunction(() => getSelection()?.anchorNode?.parentElement?.closest('[data-pa]')?.textContent === 'Far heading', null, { timeout: 10_000 })
  await v.page.keyboard.type('Z')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('ZFar heading'))
  expect(v.errors).toEqual([])
})
