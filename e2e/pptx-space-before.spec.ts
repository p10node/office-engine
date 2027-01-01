/** The first line of a box is at its top whatever space its paragraph has before it, shown and while it is edited (#1353) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const box = (id: number, x: number, h: number, before: number, texts: string[], fit = '', body = '', after = 0) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(40)}"/><a:ext cx="${emu(300)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"${body}>${fit}</a:bodyPr><a:lstStyle/>${texts.map((t) => `<a:p><a:pPr><a:spcBef><a:spcPts val="${before * 100}"/></a:spcBef><a:spcAft><a:spcPts val="${after * 100}"/></a:spcAft></a:pPr>${t && `<a:r><a:rPr lang="en-US" sz="1500"/><a:t>${t}</a:t></a:r>`}<a:endParaRPr lang="en-US" sz="1500"/></a:p>`).join('')}</p:txBody></p:sp>`
const open = (shapes: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/space.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/space.pptx', (r) => r.fulfill({ body: file })) })
}
/** how far below the top of shape `id` the letters of each of its paragraphs begin, px of the slide */
const tops = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const box = el.getBoundingClientRect()
    return [...el.querySelectorAll('.de-txt > div')].map((p) => {
      const range = document.createRange()
      range.selectNodeContents(p)
      return Math.round((([...range.getClientRects()].find((r) => r.width) ?? p.getBoundingClientRect()).top - box.top) * (el.offsetHeight / box.height))
    })
  }, id)
const near = (got: number[], want: number[]) => {
  expect(got.length).toBe(want.length)
  got.forEach((x, i) => expect(Math.abs(x - want[i]), `${got} for ${want}`).toBeLessThan(2))
}

test('two boxes, 0 and 30 pt before each paragraph: the first lines are at one height, shown, edited and saved', async () => {
  const v = await open(box(10, 40, 200, 0, ['one', 'two']) + box(11, 400, 200, 30, ['one', 'two']))
  const [a, b] = await tops(v, 10)
  near(await tops(v, 11), [a, b + 40])
  // the same while it is edited; a line put in above it is the first one, and the one that was has its space
  await v.page.locator('.de-slide-frame [data-top="11"]').getByText('one').click()
  await v.page.locator('.de-txt-edit').waitFor()
  near(await tops(v, 11), [a, b + 40])
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('ArrowUp')
  await v.page.keyboard.type('new')
  near(await tops(v, 11), [a, b + 40, 2 * b - a + 80])
  // and taken out again
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Delete')
  near(await tops(v, 11), [a, b + 40])
  await v.page.keyboard.press('Escape')
  // (the file keeps what it says of the space)
  const { engine } = await openFile((await v.save()).bytes)
  const slide = (await engine.call('pptx.slide', [0])) as { els: { top?: number; text?: { paras: { spcBef: number }[] } }[] }
  expect(slide.els.find((e) => e.top === 11)!.text!.paras.map((p) => p.spcBef)).toEqual([40, 40])
  expect(v.errors).toEqual([])
})

test('typed in: a box that grows with its text gets its height without that space, and one that shrinks it does not shrink for it', async () => {
  const v = await open(box(10, 40, 24, 30, ['one'], '<a:spAutoFit/>') + box(11, 400, 50, 30, ['one'], '<a:normAutofit/>'))
  for (const id of [10, 11]) {
    await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' more')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  }
  const { engine } = await openFile((await v.save()).bytes)
  const els = ((await engine.call('pptx.slide', [0])) as { els: { top?: number; box: { h: number }; text?: { fontScale?: number; paras: { runs: { text: string; sz: number }[] }[] } }[] }).els
  const [grows, shrinks] = [10, 11].map((id) => els.find((e) => e.top === id)!)
  expect(Math.abs(grows.box.h - 24)).toBeLessThan(2)
  expect(shrinks.text!.paras[0].runs[0]).toMatchObject({ text: 'one more', sz: 15 })
  expect(v.errors).toEqual([])
})

/** where the letters of each word of shape `id` begin, from its top left corner, px of the slide */
const words = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const box = el.getBoundingClientRect()
    const k = el.offsetHeight / box.height
    const out: Record<string, { x: number; y: number }> = {}
    const walk = document.createTreeWalker(el.querySelector('.de-txt')!, NodeFilter.SHOW_TEXT)
    for (let n = walk.nextNode(); n; n = walk.nextNode()) {
      const range = document.createRange()
      range.selectNodeContents(n)
      const r = range.getBoundingClientRect()
      out[n.textContent!] = { x: Math.round((r.left - box.left) * k), y: Math.round((r.top - box.top) * k) }
    }
    return out
  }, id)

test('vertical text: every line begins at one height, the space is between the lines', async () => {
  const kinds = ['vert', 'eaVert', 'vert270']
  const v = await open(kinds.map((k, i) => box(10 + i, 40 + i * 320, 200, 30, ['one', 'two', 'six'], '', ` vert="${k}"`) + box(20 + i, 40 + i * 320, 200, 0, ['one', 'two', 'six'], '', ` vert="${k}"`)).join(''))
  const check = async (i: number) => {
    const [spaced, plain] = [await words(v, 10 + i), await words(v, 20 + i)]
    // (as without the space: the same height for all, the first line in the same place, 40 px more from line to line)
    const step = kinds[i] === 'vert270' ? 40 : -40
    ;['one', 'two', 'six'].forEach((w, n) => {
      expect(Math.abs(spaced[w].y - plain[w].y), `${kinds[i]} ${w}`).toBeLessThan(2)
      expect(Math.abs(spaced[w].x - plain[w].x - n * step), `${kinds[i]} ${w}`).toBeLessThan(2)
    })
  }
  for (const i of [0, 1, 2]) await check(i)
  expect(v.errors).toEqual([])
})

test('columns: each begins at the top, shown and edited', async () => {
  const v = await open(box(10, 40, 100, 15, ['a1', 'a2', 'a3', 'a4', 'a5'], '', ' numCol="2"'))
  for (const edit of [false, true]) {
    if (edit) {
      await v.page.locator('.de-slide-frame [data-top="10"]').getByText('a1').click()
      await v.page.locator('.de-txt-edit, .de-txt [contenteditable]').first().waitFor()
    }
    const at = await words(v, 10)
    const second = Object.keys(at).find((w) => at[w].x > at.a1.x + 50)!
    expect(second).toBe('a4')
    expect(Math.abs(at[second].y - at.a1.y)).toBeLessThan(2)
    expect(Math.abs(at.a2.y - at.a1.y - 44)).toBeLessThan(2)
  }
  expect(v.errors).toEqual([])
})

test('the space after a paragraph and the one before the next add up, at an empty paragraph too', async () => {
  const v = await open(box(10, 40, 300, 15, ['one', '', 'two'], '', '', 30) + box(11, 400, 300, 0, ['one', '', 'two']) + box(12, 760, 300, 15, ['one', '', 'two'], '', ' anchorCtr="1"', 30))
  const [spaced, plain, centred] = [await words(v, 10), await words(v, 11), await words(v, 12)]
  expect(Math.abs(spaced.two.y - spaced.one.y - (plain.two.y - plain.one.y) - 120)).toBeLessThan(2)
  expect(Math.abs(centred.two.y - centred.one.y - (spaced.two.y - spaced.one.y))).toBeLessThan(2)
})

test('a list in vertical text: the indent and the bullet are along its lines, also right to left, shown and edited', async () => {
  const list = (id: number, x: number, vert: string, rtl: boolean) =>
    box(id, x, 200, 15, ['one', 'two'], '', vert && ` vert="${vert}"`).replaceAll('<a:pPr>', `<a:pPr marL="${emu(20)}" indent="${emu(-20)}" algn="${rtl ? 'r' : 'l'}" rtl="${rtl ? 1 : 0}">`).replaceAll('</a:spcAft>', '</a:spcAft><a:buChar char="•"/>')
  const kinds = ['', 'vert', 'vert270', 'eaVert']
  for (const rtl of [false, true]) {
    const v = await open(kinds.map((k, i) => list(10 + i, 10 + i * 310, k, rtl)).join(''))
    /** how far the letters of the two lines are from the side the text begins at, and from line to line */
    const measure = (i: number) =>
      v.page.evaluate(({ id, kind, rtl }) => {
        const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
        const box = el.getBoundingClientRect()
        const k = el.offsetHeight / box.height
        const at = ['one', 'two'].map((t) => {
          const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
          let n = walk.nextNode()
          while (n && n.textContent !== t) n = walk.nextNode()
          const range = document.createRange()
          range.selectNodeContents(n!)
          return range.getBoundingClientRect()
        })
        const near = { top: (r: DOMRect) => r.top - box.top, bottom: (r: DOMRect) => box.bottom - r.bottom, left: (r: DOMRect) => r.left - box.left, right: (r: DOMRect) => box.right - r.right }
        const start = !kind ? (rtl ? 'right' : 'left') : (kind === 'vert270') === rtl ? 'top' : 'bottom'
        const step = kind ? Math.abs(at[1].left - at[0].left) : at[1].top - at[0].top
        return [...at.map(near[start]), step].map((x) => Math.round(x * k))
      }, { id: 10 + i, kind: kinds[i], rtl })
    for (const edit of [false, true])
      for (const i of kinds.keys()) {
        if (edit) {
          await v.page.locator(`.de-slide-frame [data-top="${10 + i}"]`).getByText('one', { exact: true }).click()
          await v.page.locator(`.de-slide-frame [data-top="${10 + i}"] .de-txt-edit`).waitFor()
        }
        // (a line of 24 px and 15 pt before the second)
        near(await measure(i), [20, 20, 44])
      }
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})

test('the space after the last paragraph is left out, and both ends count where the box says so (#1648, #1782)', async () => {
  const b = (id: number, x: number, more: string, space: number) => box(id, x, 200, space, ['one', 'two'], '', ` anchor="b"${more}`, space)
  const v = await open(b(10, 20, '', 0) + b(11, 330, '', 30) + b(12, 640, ' spcFirstLastPara="1"', 30))
  const [plain, spaced, counted] = [await tops(v, 10), await tops(v, 11), await tops(v, 12)]
  near(spaced, [plain[0] - 80, plain[1]])
  near(counted, [plain[0] - 120, plain[1] - 40])
  // the same while it is edited; the paragraph that was the last one has its space again when one comes after it
  const line = plain[1] - plain[0]
  for (const [id, end] of [[11, 0], [12, 40]] as const) {
    await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('two').click()
    await v.page.locator('.de-txt-edit').waitFor()
    near(await tops(v, id), id === 11 ? spaced : counted)
    await v.page.keyboard.press('End')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('new')
    near(await tops(v, id), [plain[1] - 2 * line - 160 - end, plain[1] - line - 80 - end, plain[1] - end])
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  }
  const xml = strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))['ppt/slides/slide1.xml'])
  expect(xml.match(/spcFirstLastPara="1"/g)).toHaveLength(1)
  expect(xml.match(/<a:spcAft><a:spcPts val="3000"\/>/g)).toHaveLength(6)
  expect(v.errors).toEqual([])
})

test('columns: space after a paragraph takes no room at the end of a column', async () => {
  // (three lines of 24 px and two spaces of 20 are higher than the box: the columns are as high as they have to be)
  const v = await open(box(10, 40, 100, 0, ['a1', 'a2', 'a3', 'a4', 'a5'], '', ' numCol="2"', 15) + box(11, 400, 100, 0, ['a1', 'a2', 'a3', 'a4', 'a5'], '', ' numCol="2" anchor="b"', 15))
  for (const edit of [false, true]) {
    if (edit) {
      await v.page.locator('.de-slide-frame [data-top="10"]').getByText('a1').click()
      await v.page.locator('.de-txt-edit, .de-txt [contenteditable]').first().waitFor()
    }
    for (const id of [10, 11]) {
      const at = await words(v, id)
      expect(Object.keys(at).filter((w) => at[w].x > at.a1.x + 50)).toEqual(['a4', 'a5'])
      expect(Math.abs(at.a4.y - at.a1.y)).toBeLessThan(2)
      expect(Math.abs(at.a3.y - at.a1.y - 88)).toBeLessThan(2)
    }
  }
  expect(v.errors).toEqual([])
})

test('a list pasted into such boxes: it keeps its numbers, and the space of its ends is left out or counts as the box says (#1782, #1786)', async () => {
  const b = (id: number, x: number, more: string) => box(id, x, 260, 15, ['one', 'two', 'three'], '', ` anchor="b"${more}`, 15)
  const v = await open(b(10, 20, '') + b(11, 330, ' spcFirstLastPara="1"'))
  const lines = async (id: number) => ['one', 'two', 'three'].map(((at) => (w: string) => at[w].y)(await words(v, id)))
  const was = [await lines(10), await lines(11)]
  near(was[1], was[0].map((y) => y - 20))
  for (const [k, id] of [10, 11].entries()) {
    await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.evaluate(() => {
      const dataTransfer = new DataTransfer()
      dataTransfer.setData('text/html', '<ol start="3" type="a"><li>one</li><li>two</li><li>three</li></ol>')
      dataTransfer.setData('text/plain', 'x')
      document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer, bubbles: true, cancelable: true }))
    })
    await v.page.locator('.de-txt-edit [data-bul="e."]').waitFor()
    expect(await v.page.locator('.de-txt-edit [data-pa]').evaluateAll((els) => els.map((e) => (e as HTMLElement).dataset.bul))).toEqual(['c.', 'd.', 'e.'])
    near(await lines(id), was[k])
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
    near(await lines(id), was[k])
  }
  expect(v.errors).toEqual([])
})
