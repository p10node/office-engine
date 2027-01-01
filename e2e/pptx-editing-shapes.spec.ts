/**
 * Shapes changed while they are only selected: a turned one flipped, a comment on one that moves, and the box of a text
 * that grows to it (`spAutoFit`) when the text gets another look or another width (#1642, #1646, #1647)
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { DocComment } from '../src/core/comments'
import { heightFor } from '../src/core/pptx/textframe'
import type { Box, SlideModel } from '../src/core/pptx/types'
import { testFont } from '../test/font-builder'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const LONG = 'Our plan for the next quarter is to open two stores, hire four people and cut the time to deliver an order by half.'
interface Spec {
  body?: string
  fit?: string
  xfrm?: string
  geom?: string
  text?: string
}
const sp = (id: number, [x, y, w, h]: number[], { body = '', fit = '<a:spAutoFit/>', xfrm = '', geom = 'rect', text = LONG }: Spec = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${xfrm}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></p:spPr>` +
  `<p:txBody><a:bodyPr${body}>${fit}</a:bodyPr><a:lstStyle/><a:p>${text ? `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></p:txBody></p:sp>`

/** `font`: Georgia is a font of the host then, with very wide letters, which comes when this is settled */
const open = async (shapes: string, font?: Promise<unknown>) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.replace(/(<p:grpSpPr[^>]*\/>|<\/p:grpSpPr>)[\s\S]*<\/p:spTree>/, (_, pr) => `${pr}${shapes}</p:spTree>`))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/shapes.pptx', editable: true, onSave: true, me: 'Ann', ...(font ? { fonts: JSON.stringify([{ family: 'Georgia', src: '/gen/late.ttf' }]) } : {}) }, {
    setup: async (v) => {
      await v.page.route('**/gen/shapes.pptx', (r) => r.fulfill({ body: file }))
      await v.page.route('**/gen/late.ttf', async (r) => {
        await font
        await r.fulfill({ body: Buffer.from(testFont({ family: 'Georgia' })), contentType: 'font/ttf' })
      })
    },
  })
  await shape(v, 2).waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
/** the box of shape `id` on the slide, in px of the slide */
const box = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)!
    // (`text`: what the lines take, with the insets above and below; the first line has no room above it for its spacing)
    const px = (v: string) => parseFloat(v) || 0
    const text = [...el.querySelectorAll<HTMLElement>('.de-txt > div')].reduce((n, p) => n + p.offsetHeight + px(getComputedStyle(p).marginTop) + px(getComputedStyle(p).marginBottom), 0) + 9.6
    return { x: el.offsetLeft, y: el.offsetTop, w: el.offsetWidth, h: el.offsetHeight, text }
  }, id)
/** clicks the edge of a shape: it is selected, its text not edited */
const select = async (v: Viewer, id: number, middle = false) => {
  const b = (await shape(v, id).first().boundingBox())!
  await v.page.mouse.click(b.x + b.width / 2, b.y + (middle ? b.height / 2 : 1))
  if (await v.page.locator('.de-txt-edit').count()) await v.page.keyboard.press('Escape')
  await v.page.locator('.de-shape-sel').first().waitFor()
}
const css = (id: number) => `.de-slide-frame[data-slide="1"] [data-top="${id}"]`
/** shape `id` once its text is in letters `px` high and its box as high as the lines */
const fitted = async (v: Viewer, id: number, px: number, lines = 2) => {
  await v.page.waitForFunction(([css, px]) => [...document.querySelectorAll<HTMLElement>(`${css} .de-txt span`)].some((s) => Math.abs(parseFloat(getComputedStyle(s).fontSize) - px) < 0.1), [css(id), px] as const)
  const now = await box(v, id)
  expect(Math.abs(now.h - now.text)).toBeLessThan(3)
  expect(now.h).toBeGreaterThan(lines * px * 1.15)
  return now
}
/** waits until shape `id` is `h` high */
const high = (v: Viewer, id: number, h: number) => v.page.waitForFunction(([css, h]) => document.querySelector<HTMLElement>(css)!.offsetHeight === h, [css(id), h] as const)
const size = async (v: Viewer, pt: number) => {
  const field = v.page.locator('.de-ebar input[aria-label="Font size"]')
  await field.fill(String(pt))
  await field.press('Enter')
}
const saved = async (v: Viewer) => {
  const { engine } = await openFile((await v.save()).bytes)
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  return { box: (id: number): Box => model.els.find((e) => e.top === id)!.box, comments: (await engine.call('comments.list', [])) as DocComment[] }
}

/** the font and size (px) of the first letters of shape `id` */
const look = (v: Viewer, id: number) => v.page.evaluate((css) => ((c) => [/Georgia/.test(c.fontFamily) ? 'Georgia' : 'other', Math.round(parseFloat(c.fontSize) * 10) / 10])(getComputedStyle(document.querySelector(`${css} .de-txt span`)!)), css(id))
/** the ids of the shapes on the slide */
const ids = (v: Viewer) => v.page.evaluate(() => [...new Set([...document.querySelectorAll<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top]')].map((e) => Number(e.dataset.top)))])
const CMD = process.platform === 'darwin' ? 'Meta' : 'Control'
/** presses button `label` and key `key` in one go: nothing the first asks for is answered when the second comes */
const atOnce = (v: Viewer, label: string, key: string, how: { shiftKey?: boolean; cmd?: boolean } = {}) =>
  v.btn(label).evaluate(
    (b: HTMLElement, [key, shiftKey, metaKey, ctrlKey]) => {
      const at = document.activeElement!
      b.click()
      at.dispatchEvent(new KeyboardEvent('keydown', { key, code: key.length === 1 ? `Key${key.toUpperCase()}` : key, shiftKey, metaKey, ctrlKey, bubbles: true, cancelable: true }))
    },
    [key, !!how.shiftKey, !!how.cmd && CMD === 'Meta', !!how.cmd && CMD === 'Control'] as const,
  )
/** a group (4) with a box in it (5) that is higher than its text */
const HIGH = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(80)}" y="${emu(320)}"/><a:ext cx="${emu(400)}" cy="${emu(100)}"/><a:chOff x="${emu(80)}" y="${emu(320)}"/><a:chExt cx="${emu(400)}" cy="${emu(100)}"/></a:xfrm></p:grpSpPr>${sp(5, [80, 320, 400, 100], { text: 'One line' })}</p:grpSp>`
const undo = async (v: Viewer) => {
  await v.btn('Undo').click()
  await v.page.waitForTimeout(250)
}

test('a selected text box is as high as its text when that gets another size or line spacing; one step of Undo', async () => {
  const v = await open(sp(2, [80, 80, 800, 68]) + sp(3, [80, 420, 800, 68], { fit: '<a:noAutofit/>' }) + sp(4, [80, 520, 800, 68], { fit: '<a:normAutofit/>' }))
  await select(v, 2)
  await size(v, 36)
  const now = await fitted(v, 2, 48, 3)
  expect([now.x, now.y, now.w]).toEqual([80, 80, 800])
  await v.page.keyboard.press('ControlOrMeta+z')
  await high(v, 2, 68)
  expect(await v.btn('Undo').isDisabled()).toBe(true)
  await v.page.keyboard.press('ControlOrMeta+Shift+z')
  await high(v, 2, now.h)
  await size(v, 18)
  const small = await fitted(v, 2, 24)
  expect(small.h).toBeLessThan(70)
  await v.pick('Line spacing', 'Double')
  await v.page.waitForFunction(([css, h]) => document.querySelector<HTMLElement>(css as string)!.offsetHeight > (h as number) * 1.7, [css(2), small.h])
  const spaced = await fitted(v, 2, 24, 4)
  expect(Math.abs((await saved(v)).box(2).h - spaced.h)).toBeLessThan(1)
  // those that do not grow keep their size
  for (const id of [3, 4]) {
    await select(v, id)
    await size(v, 30)
    await v.page.waitForFunction((css) => [...document.querySelectorAll<HTMLElement>(`${css} .de-txt span`)].some((s) => parseFloat(getComputedStyle(s).fontSize) > 30), css(id))
    expect((await box(v, id)).h).toBe(68)
  }
  expect(v.errors).toEqual([])
})

test('from the side the text is anchored to, and in an ellipse; a line under it moves nothing, and F4 does it again', async () => {
  // (a box the file has higher than its text)
  const v = await open(sp(2, [80, 60, 800, 90]) + sp(3, [80, 380, 800, 68], { body: ' anchor="b"' }) + sp(4, [80, 480, 600, 170], { geom: 'ellipse' }))
  await select(v, 2)
  await v.btn('Underline').click()
  await v.page.waitForFunction((css) => [...document.querySelectorAll(`${css} .de-txt span`)].some((s) => getComputedStyle(s).textDecorationLine === 'underline'), css(2))
  expect((await box(v, 2)).h).toBe(90)
  await size(v, 36)
  await fitted(v, 2, 48, 3)
  await select(v, 3)
  await v.page.keyboard.press('F4')
  const up = await fitted(v, 3, 48, 3)
  expect(Math.abs(up.y + up.h - 448)).toBeLessThan(2)
  await select(v, 4)
  await size(v, 24)
  await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetHeight > 200, css(4))
  // (as high as an ellipse is whose rectangle for the text holds these lines, wrapped in that)
  const round = await box(v, 4)
  expect(Math.abs(round.h - heightFor({ t: 'shape', geom: 'ellipse', adj: {}, box: { x: 0, y: 0, w: 600, h: 170 } } as never, 600, round.text)!)).toBeLessThan(3)
  expect(v.errors).toEqual([])
})

test('a shape whose room for the text gets narrower as it gets higher is as high as the lines take in that', async () => {
  const v = await open(sp(2, [80, 80, 660, 60], { geom: 'octagon' }))
  await select(v, 2)
  await size(v, 40)
  await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetHeight > 200, css(2))
  const now = await box(v, 2)
  expect(Math.abs(now.h - heightFor({ t: 'shape', geom: 'octagon', adj: {}, box: { x: 0, y: 0, w: 660, h: 60 } } as never, 660, now.text)!)).toBeLessThan(3)
  expect(v.errors).toEqual([])
})

test('a box made narrower by a handle is as high as its text in the new width; one Undo takes both back', async () => {
  const v = await open(sp(2, [80, 80, 800, 68]))
  await select(v, 2)
  const at = (await v.page.locator('.de-h-e').boundingBox())!
  const k = (await shape(v, 2).boundingBox())!.width / 800
  await v.page.mouse.move(at.x + at.width / 2, at.y + at.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(at.x + at.width / 2 - 400 * k, at.y + at.height / 2, { steps: 4 })
  await v.page.mouse.up()
  await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetHeight > 90, css(2))
  const now = await fitted(v, 2, 24, 3)
  expect(Math.abs(now.w - 400)).toBeLessThan(3)
  await v.page.keyboard.press('ControlOrMeta+z')
  await high(v, 2, 68)
  expect((await box(v, 2)).w).toBe(800)
  expect(v.errors).toEqual([])
})

test('a turned arrow points the other way when it is flipped, as in a mirror', async () => {
  const v = await open(sp(2, [300, 200, 200, 80], { geom: 'rightArrow', xfrm: ' rot="5400000"', text: '', fit: '' }) + sp(3, [600, 200, 200, 80], { geom: 'rightArrow', xfrm: ' rot="1800000"', text: '', fit: '' }))
  await select(v, 2, true)
  await v.pick('Rotate', 'Flip horizontally')
  await v.page.waitForFunction(() => /270|-90/.test(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="2"]')!.style.transform))
  await select(v, 3, true)
  await v.pick('Rotate', 'Flip vertically')
  await v.page.waitForFunction(() => /330|-30/.test(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="3"]')!.style.transform))
  const re = await saved(v)
  expect([re.box(2), re.box(3)]).toMatchObject([{ x: 300, y: 200, rot: 270, flipH: true }, { x: 600, y: 200, rot: 330, flipV: true }])
  expect(v.errors).toEqual([])
})

test('a comment made on a shape goes with it, and Undo brings it back', async () => {
  const v = await open(sp(2, [80, 120, 300, 60], { text: 'Sales' }) + sp(3, [80, 300, 300, 60], { text: 'Hiring' }))
  await select(v, 2)
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('Too low')
  await v.page.locator('.de-cm-draft textarea').press('ControlOrMeta+Enter')
  const pin = v.page.locator('.de-cm-pin')
  await pin.waitFor()
  const off = async () => {
    const [p, s] = [(await pin.boundingBox())!, (await shape(v, 2).boundingBox())!]
    return [Math.round(p.x - s.x), Math.round(p.y - s.y)]
  }
  const was = await off()
  const s = (await shape(v, 2).boundingBox())!
  // (its edge, beside the handle in the middle of that)
  await v.page.mouse.move(s.x + s.width / 4, s.y + 1)
  await v.page.mouse.down()
  await v.page.mouse.move(s.x + s.width / 4 + 60, s.y + 120, { steps: 5 })
  await v.page.mouse.up()
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="2"]')!.offsetTop > 200)
  await v.page.waitForTimeout(300)
  expect(await off()).toEqual(was)
  const re = await saved(v)
  const at = re.comments[0].at as { x: number; y: number; on: { shape: number } }
  expect(at.on.shape).toBe(2)
  expect([Math.round(at.x - re.box(2).x), Math.round(at.y - re.box(2).y)]).toEqual([300, 28])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect(await off()).toEqual(was)
  expect(v.errors).toEqual([])
})

describe('what is done right after the text got another look comes after that', () => {
  test('copied, resized or deleted in the same moment; each is a step of its own', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]) + sp(3, [80, 420, 800, 68], { fit: '<a:noAutofit/>' }))
    const BIG = 26.7
    await select(v, 2)
    await atOnce(v, 'Increase font size', 'd', { cmd: true })
    await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]').length > 2)
    await v.page.waitForTimeout(250)
    const copy = (await ids(v)).find((id) => id !== 2 && id !== 3)!
    const now = await box(v, 2)
    expect(now.h).toBeGreaterThan(70)
    expect([await look(v, 2), await look(v, copy), (await box(v, copy)).h]).toEqual([['other', BIG], ['other', BIG], now.h])
    await undo(v)
    expect([await ids(v), await look(v, 2), (await box(v, 2)).h]).toEqual([[2, 3], ['other', BIG], now.h])
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h, await v.btn('Undo').isDisabled()]).toEqual([['other', 24], 68, true])

    await select(v, 2)
    await atOnce(v, 'Increase font size', 'ArrowRight', { shiftKey: true })
    await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetWidth > 800, css(2))
    await v.page.waitForTimeout(250)
    expect([await look(v, 2), (await box(v, 2)).h]).toEqual([['other', BIG], now.h])
    await undo(v)
    expect([(await box(v, 2)).w, (await box(v, 2)).h]).toEqual([800, now.h])
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h]).toEqual([['other', 24], 68])

    await select(v, 2)
    await atOnce(v, 'Increase font size', 'Delete')
    await v.page.waitForFunction((css) => !document.querySelector(css), css(2))
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h]).toEqual([['other', BIG], now.h])
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h, await v.btn('Undo').isDisabled()]).toEqual([['other', 24], 68, true])
    expect(v.errors).toEqual([])
  })

  test('typed into in the same moment: what is typed looks so too, and the box is as high as it all', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]))
    await select(v, 2)
    await atOnce(v, 'Increase font size', 'Enter')
    // (the box shows it before anything is typed; all of the text is selected)
    await v.page.waitForFunction((css) => /26\.6/.test(getComputedStyle(document.querySelector(`${css} .de-txt-edit span`)!).fontSize), css(2))
    await v.page.keyboard.type('Two stores')
    await v.page.keyboard.type(' open')
    expect(await v.page.locator(css(2)).textContent()).toContain('Two stores open')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(600)
    const now = await box(v, 2)
    expect(Math.abs(now.h - now.text)).toBeLessThan(2)
    expect(now.h).toBeGreaterThan(40)
    expect(await look(v, 2)).toEqual(['other', 26.7])
    await undo(v)
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h, await v.btn('Undo').isDisabled()]).toEqual([['other', 24], 68, true])
    expect(v.errors).toEqual([])
  })

  test('typed and left while formats are still on their way: the box is as high as the text in its last size', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]))
    await select(v, 2)
    await v.btn('Increase font size').evaluate((b: HTMLElement) => {
      const at = document.activeElement!
      for (let i = 0; i < 40; i++) b.click()
      at.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', bubbles: true, cancelable: true }))
    })
    await v.page.keyboard.type('Two')
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction((css) => parseFloat(getComputedStyle(document.querySelector(`${css} .de-txt span`)!).fontSize) > 300, css(2))
    await v.page.waitForTimeout(600)
    const now = await box(v, 2)
    expect(Math.abs(now.h - now.text)).toBeLessThan(2)
    expect(await v.page.locator(css(2)).textContent()).toContain('Two')
    expect(v.errors).toEqual([])
  })

  test('copied by the keyboard while formats are still on their way: the copy has the last size', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]))
    await select(v, 2)
    await v.btn('Increase font size').evaluate((b: HTMLElement) => {
      for (let i = 0; i < 40; i++) b.click()
    })
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]').length > 1)
    await v.page.waitForTimeout(300)
    const copy = (await ids(v)).find((id) => id !== 2)!
    expect((await look(v, 2))[1]).toBeGreaterThan(300)
    expect([await look(v, copy), (await box(v, copy)).h]).toEqual([await look(v, 2), (await box(v, 2)).h])
    expect(v.errors).toEqual([])
  })

  /** 40 sizes larger in one go: they are on their way for a while */
  const many = (v: Viewer) =>
    v.btn('Increase font size').evaluate((b: HTMLElement) => {
      for (let i = 0; i < 40; i++) b.click()
    })
  const grown = (v: Viewer, id: number) => v.page.waitForFunction((css) => parseFloat(getComputedStyle(document.querySelector(`${css} .de-txt span`)!).fontSize) > 300, css(id))

  test('arrow keys move the shape that was selected then, each from where the one before left it', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]) + sp(3, [80, 600, 800, 68]))
    await select(v, 2)
    await v.page.keyboard.press('ArrowRight')
    await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetLeft > 80, css(2))
    const step = (await box(v, 2)).x - 80
    await v.btn('Increase font size').evaluate((b: HTMLElement) => {
      const at = document.activeElement!
      for (let i = 0; i < 40; i++) b.click()
      for (let i = 0; i < 5; i++) at.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', code: 'ArrowRight', bubbles: true, cancelable: true }))
    })
    const other = (await shape(v, 3).boundingBox())!
    await v.page.mouse.click(other.x + other.width / 2, other.y + other.height - 1)
    await grown(v, 2)
    await v.page.waitForTimeout(400)
    expect([Math.abs((await box(v, 2)).x - 80 - 6 * step) < 3, (await box(v, 3)).x]).toEqual([true, 80])
    // (the one clicked meanwhile is the one selected)
    if (await v.page.locator('.de-txt-edit').count()) await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Delete')
    await v.page.waitForFunction((css) => !document.querySelector(css), css(3))
    expect(v.errors).toEqual([])
  })

  test('a paste comes after them, and is the first thing Undo takes back', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]))
    await select(v, 2)
    await v.page.waitForTimeout(200)
    await v.page.keyboard.press('ControlOrMeta+c')
    await many(v)
    await v.page.keyboard.press('ControlOrMeta+v')
    await grown(v, 2)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]').length > 1)
    await v.page.waitForTimeout(400)
    const { h } = await box(v, 2)
    await undo(v)
    expect([await ids(v), (await box(v, 2)).h, (await look(v, 2))[1] as number > 300]).toEqual([[2], h, true])
    expect(v.errors).toEqual([])
  })

  test('a cut in the same moment takes nothing, and one a moment later the shape as it is then', async () => {
    // (one that grows to its text, and one that does not)
    for (const fit of ['<a:spAutoFit/>', '<a:noAutofit/>']) {
      const v = await open(sp(2, [80, 80, 800, 68], { fit }) + sp(3, [80, 500, 800, 68]))
      await select(v, 2)
      await v.page.waitForTimeout(300)
      const got = await v.btn('Increase font size').evaluate((b: HTMLElement) => {
        const [at, clipboardData] = [document.activeElement!, new DataTransfer()]
        b.click()
        at.dispatchEvent(new ClipboardEvent('cut', { clipboardData, bubbles: true, cancelable: true }))
        return clipboardData.types.length
      })
      await v.page.waitForTimeout(500)
      expect([got, await ids(v), (await look(v, 2))[1]]).toEqual([0, [2, 3], 26.7])
      await v.page.keyboard.press('ControlOrMeta+x')
      await v.page.waitForFunction((css) => !document.querySelector(css), css(2))
      await v.page.keyboard.press('ControlOrMeta+v')
      await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]').length > 1)
      expect((await look(v, (await ids(v)).find((id) => id !== 3)!))[1]).toBe(26.7)
      expect(v.errors).toEqual([])
      await v.page.context().close()
    }
  })

  test('a box dragged while its text gets another size keeps the height of that', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]))
    await select(v, 2)
    const s = (await shape(v, 2).boundingBox())!
    await v.page.mouse.move(s.x + s.width / 4, s.y + 1)
    await v.page.mouse.down()
    await v.page.mouse.move(s.x + s.width / 4, s.y + 40, { steps: 4 })
    await v.btn('Increase font size').evaluate((b: HTMLElement) => {
      for (let i = 0; i < 8; i++) b.click()
    })
    await v.page.waitForTimeout(400)
    await v.page.mouse.move(s.x + s.width / 4, s.y + 80, { steps: 3 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(500)
    const now = await box(v, 2)
    expect(now.y).toBeGreaterThan(100)
    expect(Math.abs(now.h - now.text)).toBeLessThan(2)
    expect(v.errors).toEqual([])
  })

  /** a slide with a box whose text is set in a font that is still on its way: shown in it already; `come` lets it arrive */
  const late = async (others = '') => {
    let come = () => {}
    const v = await open(sp(2, [80, 80, 800, 68]) + others, new Promise<void>((r) => (come = r)))
    await select(v, 2)
    await v.pick('Font', 'Georgia')
    await v.page.waitForFunction((css) => /Georgia/.test(getComputedStyle(document.querySelector(`${css} .de-txt span`)!).fontFamily), css(2))
    expect(await v.page.evaluate(() => document.fonts.status)).toBe('loading')
    return { v, come }
  }
  /** shape `id` with the font there: its box holds the lines, which are twice as many */
  const there = async (v: Viewer, id: number) => {
    await v.page.waitForFunction((css) => document.fonts.status === 'loaded' && document.querySelector<HTMLElement>(css)!.offsetHeight > 120, css(id))
    const b = await box(v, id)
    expect(Math.abs(b.h - b.text)).toBeLessThan(3)
    return b
  }

  test('a font on its way holds nothing up, and the box gets its height when the font is there, in the same step', async () => {
    const { v, come } = await late()
    come()
    const { h } = await there(v, 2)
    await v.page.waitForTimeout(200)
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h, await v.btn('Undo').isDisabled()]).toEqual([['other', 24], 68, true])
    await v.btn('Redo').click()
    await high(v, 2, h)
    expect(Math.abs((await saved(v)).box(2).h - h)).toBeLessThan(1)
    expect(v.errors).toEqual([])
  })

  /** a slide with a box whose text the file has in a font that is still on its way */
  const waiting = async (h: number) => {
    let come = () => {}
    const v = await open(sp(2, [80, 80, 800, h]).replace('sz="1800"/>', 'sz="1800"><a:latin typeface="Georgia"/></a:rPr>'), new Promise<void>((r) => (come = r)))
    await select(v, 2)
    return { v, come }
  }

  test('typed in such a font, or made narrower: the box gets its height when the font is there', async () => {
    for (const how of ['type', 'narrow', 'type on']) {
      const { v, come } = await waiting(68)
      if (how === 'narrow') await v.page.keyboard.press('Shift+ArrowLeft')
      else {
        // (all of the text is selected then: the arrow alone goes to its end, on every system)
        await v.page.keyboard.press('Enter')
        await v.page.keyboard.press('ArrowRight')
        await v.page.keyboard.type(' and more')
      }
      await v.page.waitForTimeout(900)
      come()
      await v.page.waitForFunction(() => document.fonts.status === 'loaded')
      await v.page.waitForTimeout(500)
      if (how === 'type on') {
        await v.page.keyboard.type(' x')
        await v.page.waitForTimeout(900)
      }
      const now = await box(v, 2)
      expect(now.h).toBeGreaterThan(120)
      expect(Math.abs(now.h - now.text)).toBeLessThan(3)
      expect(v.errors).toEqual([])
      await v.page.context().close()
    }
  })

  test('typing undone in a box that got its height meanwhile leaves it that', async () => {
    const { v, come } = await late()
    await v.page.keyboard.press('Enter')
    come()
    const { h } = await there(v, 2)
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.type(' x')
    await v.page.waitForTimeout(900)
    for (let i = 0; i < 4 && / x$/.test((await v.page.locator(css(2)).textContent())!.trimEnd()); i++) await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(900)
    expect(await v.page.locator(css(2)).textContent()).not.toMatch(/ x$/)
    expect((await box(v, 2)).h).toBe(h)
    expect(v.errors).toEqual([])
  })

  test('a text entered between its new look and the height for that keeps the height when typing is undone', async () => {
    const v = await open(sp(2, [80, 80, 800, 68]))
    // (the height is sent a while after it was measured)
    await v.page.evaluate(() => {
      const post = Worker.prototype.postMessage
      Worker.prototype.postMessage = function (this: Worker, m: unknown, ...rest: never[]) {
        if (/"op":"fit"/.test(JSON.stringify(m))) setTimeout(() => post.call(this, m, ...rest), 700)
        else post.call(this, m, ...rest)
      }
    })
    await select(v, 2)
    await size(v, 40)
    await v.page.waitForFunction((css) => parseFloat(getComputedStyle(document.querySelector(`${css} .de-txt span`)!).fontSize) > 50, css(2))
    await select(v, 2)
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-txt-edit').waitFor()
    expect((await box(v, 2)).h).toBe(68)
    await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetHeight > 100, css(2))
    const { h } = await box(v, 2)
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.type('x')
    await v.page.waitForTimeout(700)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(900)
    expect(await v.page.locator(css(2)).textContent()).not.toMatch(/x$/)
    expect((await box(v, 2)).h).toBe(h)
    expect(v.errors).toEqual([])
  })

  test('formats undone after the font came: the box is as it was, and Redo stays', async () => {
    const { v, come } = await waiting(67)
    for (const b of ['Increase font size', 'Decrease font size']) {
      await v.btn(b).click()
      await v.page.waitForTimeout(300)
    }
    come()
    await there(v, 2)
    await undo(v)
    await undo(v)
    await v.page.waitForTimeout(300)
    expect([(await box(v, 2)).h, await v.btn('Undo').isDisabled(), await v.btn('Redo').isDisabled()]).toEqual([67, true, false])
    expect(v.errors).toEqual([])
  })

  test('a copy, a move and a deletion before the font is there', async () => {
    const { v, come } = await late()
    await v.page.keyboard.press(`${CMD}+d`)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]').length > 1)
    const copy = (await ids(v)).find((id) => id !== 2)!
    expect((await look(v, copy))[0]).toBe('Georgia')
    // (the copy is selected)
    await v.page.keyboard.press('ArrowDown')
    come()
    expect((await there(v, 2)).h).toBe((await there(v, copy)).h)
    await v.page.waitForTimeout(200)
    // the move, the copy and the font: three steps
    await undo(v)
    await undo(v)
    expect([await ids(v), (await look(v, 2))[0]]).toEqual([[2], 'Georgia'])
    await undo(v)
    expect([await look(v, 2), (await box(v, 2)).h, await v.btn('Undo').isDisabled()]).toEqual([['other', 24], 68, true])
    expect(v.errors).toEqual([])
    await v.page.context().close()

    const two = await late()
    await two.v.page.keyboard.press('Delete')
    await two.v.page.waitForFunction((css) => !document.querySelector(css), css(2))
    two.come()
    await two.v.page.waitForFunction(() => document.fonts.status === 'loaded')
    await two.v.page.waitForTimeout(300)
    await undo(two.v)
    // (the shape is back as it was deleted, and gets its height now)
    await there(two.v, 2)
    await undo(two.v)
    expect([await look(two.v, 2), (await box(two.v, 2)).h, await two.v.btn('Undo').isDisabled()]).toEqual([['other', 24], 68, true])
    expect(two.v.errors).toEqual([])
  })

  test('a group made wider before the font is there: the box in it keeps the height it was given', async () => {
    // (in that font too, with which it takes another line)
    const { v, come } = await late(HIGH.replace('One line', 'One line and more').replace('sz="1800"/>', 'sz="1800"><a:latin typeface="Georgia"/></a:rPr>'))
    await select(v, 4)
    const { w } = await box(v, 4)
    await v.page.keyboard.press('Shift+ArrowRight')
    await v.page.waitForFunction(([css, w]) => document.querySelector<HTMLElement>(css as string)!.offsetWidth > (w as number), [css(4), w] as const)
    come()
    await there(v, 2)
    await v.page.waitForTimeout(300)
    expect((await box(v, 4)).h).toBe(100)
    expect(v.errors).toEqual([])
  })

  test('typing into the box, and its slide moved down, before the font is there', async () => {
    const { v, come } = await late()
    await v.page.keyboard.type('Hi')
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction((css) => /Hi/.test(document.querySelector(css)!.textContent!), css(2))
    expect((await look(v, 2))[0]).toBe('Georgia')
    await undo(v)
    expect((await look(v, 2))[0]).toBe('Georgia')
    await v.pick('Slide', 'Move slide down')
    const on2 = css(2).replace('"1"', '"2"')
    await v.page.waitForFunction((css) => /Our plan/.test(document.querySelector(css)?.textContent ?? ''), on2)
    come()
    await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetHeight > 120, on2)
    expect(v.errors).toEqual([])
  })
})

test('a height set by hand stays when the box is moved; a group, and a box as wide as its lines, are resized as asked', async () => {
  const v = await open(sp(2, [80, 80, 400, 200]) + sp(3, [600, 80, 200, 90], { body: ' wrap="none"', text: 'One line' }) + HIGH)
  await select(v, 2)
  await v.page.keyboard.press('ArrowRight')
  await v.page.waitForFunction((css) => document.querySelector<HTMLElement>(css)!.offsetLeft > 80, css(2))
  expect((await box(v, 2)).h).toBe(200)
  for (const id of [3, 4]) {
    await select(v, id)
    const was = await v.page.evaluate((css) => document.querySelector<HTMLElement>(css)!.offsetWidth, css(id))
    await v.page.keyboard.press('Shift+ArrowRight')
    await v.page.waitForFunction(([css, w]) => document.querySelector<HTMLElement>(css as string)!.offsetWidth > (w as number), [css(id), was] as const)
  }
  const re = await saved(v)
  expect([re.box(3).h, re.box(4).h].map(Math.round)).toEqual([90, 100])
  expect(re.box(3).w).toBeGreaterThan(200)
  expect(v.errors).toEqual([])
})

test('with several shapes selected a comment is made on the last one', async () => {
  const v = await open(sp(2, [80, 120, 300, 60], { text: 'Sales' }) + sp(3, [80, 300, 300, 60], { text: 'Hiring' }))
  await select(v, 2)
  const b = (await shape(v, 3).boundingBox())!
  await v.page.keyboard.down('Shift')
  await v.page.mouse.click(b.x + b.width / 2, b.y + 1)
  await v.page.keyboard.up('Shift')
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('This one')
  await v.page.locator('.de-cm-draft textarea').press('ControlOrMeta+Enter')
  await v.page.locator('.de-cm-pin').waitFor()
  const at = (await saved(v)).comments[0].at as { x: number; y: number; on: { shape: number } }
  expect([at.on.shape, Math.round(at.x), Math.round(at.y)]).toEqual([3, 380, 328])
  expect(v.errors).toEqual([])
})

test('the comment of a shape that is cut and pasted, or of a group that is ungrouped, stays where it is', async () => {
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(80)}" y="${emu(320)}"/><a:ext cx="${emu(300)}" cy="${emu(80)}"/><a:chOff x="${emu(80)}" y="${emu(320)}"/><a:chExt cx="${emu(300)}" cy="${emu(80)}"/></a:xfrm></p:grpSpPr>${sp(5, [80, 320, 140, 80], { text: 'One' })}${sp(6, [240, 320, 140, 80], { text: 'Two' })}</p:grpSp>`
  const v = await open(sp(2, [80, 120, 300, 60], { text: 'Sales' }) + group)
  const pins = async () => (await v.page.locator('.de-cm-pin').all()).reduce(async (all, p) => [...(await all), ((b) => [Math.round(b.x), Math.round(b.y)])((await p.boundingBox())!)], Promise.resolve([] as number[][]))
  for (const id of [2, 4]) {
    await select(v, id)
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
    await v.page.locator('.de-cm-draft textarea').fill(`On ${id}`)
    await v.page.locator('.de-cm-draft textarea').press('ControlOrMeta+Enter')
    await v.page.locator('.de-cm-draft').waitFor({ state: 'detached' })
  }
  await v.page.waitForFunction(() => document.querySelectorAll('.de-cm-pin').length === 2)
  const was = await pins()
  await v.page.keyboard.press('Escape')
  await select(v, 2)
  await v.page.keyboard.press('ControlOrMeta+x')
  await v.page.waitForFunction((css) => !document.querySelector(css), css(2))
  await v.page.waitForTimeout(250)
  expect(await pins()).toEqual(was)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => /Sales/.test(document.querySelector('.de-slide-frame[data-slide="1"]')!.textContent!))
  await v.page.waitForTimeout(250)
  expect(await pins()).toEqual(was)
  await select(v, 4)
  await v.page.keyboard.press('ControlOrMeta+Shift+g')
  await v.page.waitForFunction((css) => !document.querySelector(css), css(4))
  await v.page.waitForTimeout(250)
  expect(await pins()).toEqual(was)
  // (and in the file: on the slide, at the top right corner of where the shape and the group were)
  const places = (await saved(v)).comments.map((c) => c.at as { x: number; y: number; on?: unknown }).sort((a, b) => a.y - b.y)
  expect(places.map((p) => [Math.round(p.x), Math.round(p.y), p.on])).toEqual([[380, 148, undefined], [380, 348, undefined]])
  expect(v.errors).toEqual([])
})
