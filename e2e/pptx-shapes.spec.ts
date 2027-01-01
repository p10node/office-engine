/** Several shapes of a slide at once, and the keys and drags that work on them (#383, #376) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const xfrm = (x: number, y: number, w: number, h: number, attrs = '') => `<a:xfrm${attrs}><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm>`
const box = (id: number, x: number, y: number, w = 150, h = 100, attrs = '', t = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, w, h, attrs)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="8899AA"/></a:solidFill></p:spPr>` +
  `${t ? `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></p:txBody>` : ''}</p:sp>`

/** the sample with `tree` for the shapes of its first slide */
function deck(tree: string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}

const THREE = box(2, 100, 100) + box(3, 300, 100) + box(4, 600, 300)

async function open(tree = THREE) {
  const file = deck(tree)
  const v = await viewer({ src: 'gen/shapes.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/shapes.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').first().waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
const frames = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] .de-shape-sel')

/** where the point (`x`, `y`) of slide 1, in the px of the slide, is on the screen */
const at = (v: Viewer, x: number, y: number) =>
  v.page.locator('.de-slide-frame[data-slide="1"] .de-slide-inner').evaluate(
    (el, [x, y]) => {
      const r = el.getBoundingClientRect()
      const k = r.width / (el as HTMLElement).offsetWidth
      return [r.left + x * k, r.top + y * k]
    },
    [x, y],
  )
async function click(v: Viewer, x: number, y: number, key?: string) {
  const [sx, sy] = await at(v, x, y)
  if (key) await v.page.keyboard.down(key)
  await v.page.mouse.click(sx, sy)
  if (key) await v.page.keyboard.up(key)
}
async function drag(v: Viewer, from: [number, number], to: [number, number], key?: string) {
  const a = await at(v, ...from)
  const b = await at(v, ...to)
  if (key) await v.page.keyboard.down(key)
  await v.page.mouse.move(a[0], a[1])
  await v.page.mouse.down()
  await v.page.mouse.move(b[0], b[1], { steps: 5 })
  await v.page.mouse.up()
  if (key) await v.page.keyboard.up(key)
}

interface Saved {
  t: string
  top?: number
  fill?: { c?: string }
  box: { x: number; y: number; w: number; h: number; rot?: number; flipH?: boolean; flipV?: boolean }
}
/** the shapes of slide 1 of the file saved now, once all commands given are written */
async function saved(v: Viewer) {
  await v.page.waitForTimeout(300)
  const n = (await v.events('save')).length
  await v.page.keyboard.press('ControlOrMeta+s')
  const b64 = (await v.waitEvent('save', n + 1)).b64 as string
  const { engine } = await openFile(Buffer.from(b64, 'base64'))
  return ((await engine.call('pptx.slide', [0])) as { els: Saved[] }).els
}
const whole = (els: Saved[]) => els.map((x) => [x.top, Math.round(x.box.x), Math.round(x.box.y), Math.round(x.box.w), Math.round(x.box.h)])
/** to a quarter of a px: the fine step of the arrows */
const places = (els: Saved[]) => els.map((x) => [x.top, Math.round(x.box.x * 4) / 4, Math.round(x.box.y * 4) / 4, Math.round(x.box.w), Math.round(x.box.h)])

test('Shift+click adds and takes away; what is selected moves, is filled and is deleted together, in one step each', async () => {
  const v = await open()
  await click(v, 170, 150)
  await click(v, 370, 150, 'Shift')
  await frames(v).nth(1).waitFor()
  expect(await frames(v).count()).toBe(2)
  // (several have no handles: no resize of theirs would be sound)
  expect(await v.page.locator('.de-handle').count()).toBe(0)
  await drag(v, [170, 150], [190, 190])
  expect(whole(await saved(v))).toEqual([[2, 120, 140, 150, 100], [3, 320, 140, 150, 100], [4, 600, 300, 150, 100]])
  await v.page.keyboard.press('ControlOrMeta+z')
  expect(whole(await saved(v))).toEqual([[2, 100, 100, 150, 100], [3, 300, 100, 150, 100], [4, 600, 300, 150, 100]])


  await click(v, 170, 150)
  await click(v, 370, 150, 'ControlOrMeta')
  await click(v, 370, 150, 'ControlOrMeta')
  await frames(v).nth(1).waitFor({ state: 'detached' })
  expect(await frames(v).count()).toBe(1)
  await click(v, 670, 350, 'Shift')
  await v.page.keyboard.press('Delete')
  expect((await saved(v)).map((x) => x.top)).toEqual([3])
  await v.page.keyboard.press('ControlOrMeta+z')
  expect((await saved(v)).map((x) => x.top)).toEqual([2, 3, 4])
  expect(v.errors).toEqual([])
})

test('a rectangle dragged from an empty place takes what lies wholly in it; Ctrl/⌘+A takes all', async () => {
  const v = await open()
  await drag(v, [60, 60], [480, 230])
  expect(await frames(v).count()).toBe(2)
  // (half in it is not in it)
  await drag(v, [60, 60], [400, 230])
  expect(await frames(v).count()).toBe(1)
  // with Shift it adds
  await drag(v, [560, 260], [800, 440], 'Shift')
  expect(await frames(v).count()).toBe(2)
  await click(v, 900, 60)
  expect(await frames(v).count()).toBe(0)
  await v.page.keyboard.press('ControlOrMeta+a')
  expect(await frames(v).count()).toBe(3)
  await v.page.keyboard.press('Delete')
  expect(await saved(v)).toEqual([])
  expect(v.errors).toEqual([])
})

test('Tab goes from shape to shape, Escape lets go, and the Tab after that leaves the slides', async () => {
  const v = await open()
  const selectedAt = async () => {
    await v.page.waitForTimeout(100)
    const f = (await frames(v).first().boundingBox())!
    const all = await Promise.all([2, 3, 4].map((id) => shape(v, id).boundingBox()))
    return [2, 3, 4][all.findIndex((b) => Math.abs(b!.x - f.x) < 3 && Math.abs(b!.y - f.y) < 3)]
  }
  await v.page.locator('.de-scroll').focus()
  for (const id of [2, 3, 4]) {
    await v.page.keyboard.press('Tab')
    expect(await selectedAt()).toBe(id)
  }
  await v.page.keyboard.press('Shift+Tab')
  expect(await selectedAt()).toBe(3)
  await v.page.keyboard.press('Escape')
  expect(await frames(v).count()).toBe(0)
  await v.page.keyboard.press('Tab')
  expect(await frames(v).count()).toBe(0)
  expect(await v.page.evaluate(() => document.activeElement?.closest('.de-scroll'))).toBeNull()
  expect(v.errors).toEqual([])
})

test('arrows move, Shift resizes, Ctrl/⌘ moves finely; brackets change the order', async () => {
  const v = await open()
  await click(v, 170, 150)
  const press = async (k: string) => {
    await v.page.keyboard.press(k)
    await v.page.waitForTimeout(150)
  }
  await press('ArrowRight')
  await press('ControlOrMeta+ArrowDown')
  await press('Shift+ArrowRight')
  await press('Shift+ArrowUp')
  expect(places(await saved(v))[0]).toEqual([2, 101, 100.25, 160, 110])
  await press('ControlOrMeta+]')
  expect((await saved(v)).map((x) => x.top)).toEqual([3, 2, 4])
  await press('ControlOrMeta+Shift+]')
  expect((await saved(v)).map((x) => x.top)).toEqual([3, 4, 2])
  await press('ControlOrMeta+Shift+[')
  expect((await saved(v)).map((x) => x.top)).toEqual([2, 3, 4])
  // two together keep their order, and one step forward takes neither past the other
  await click(v, 370, 150, 'Shift')
  await press('ControlOrMeta+]')
  expect((await saved(v)).map((x) => x.top)).toEqual([4, 2, 3])
  await press('ControlOrMeta+]')
  expect((await saved(v)).map((x) => x.top)).toEqual([4, 2, 3])
  expect(v.errors).toEqual([])
})

test('Shift keeps a drag level or upright; Ctrl (Option on a Mac) leaves a copy', async () => {
  const v = await open()
  await drag(v, [170, 150], [260, 165], 'Shift')
  let els = await saved(v)
  expect(els[0].box.y).toBe(100)
  expect(els[0].box.x).toBeGreaterThan(185)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('Escape')
  await click(v, 170, 150)
  await click(v, 370, 150, 'Shift')
  await drag(v, [170, 150], [170, 350], process.platform === 'darwin' ? 'Alt' : 'Control')
  els = await saved(v)
  expect(els.length).toBe(5)
  expect(places(els.filter((x) => x.box.y === 100)).map((p) => p[1])).toEqual([100, 300])
  expect(els.filter((x) => Math.abs(x.box.y - 300) < 2 && x.box.x < 500).map((x) => Math.round(x.box.x))).toEqual([100, 300])
  // the copies are what is selected now
  expect(await frames(v).count()).toBe(2)
  expect(v.errors).toEqual([])
})

/** the handle `h` of the one selected shape, dragged by (`dx`, `dy`) px of the slide */
async function pull(v: Viewer, h: string, dx: number, dy: number, key?: string) {
  const b = (await v.page.locator(`.de-h-${h}`).boundingBox())!
  const [x, y] = [b.x + b.width / 2, b.y + b.height / 2]
  const [zero, one] = [await at(v, 0, 0), await at(v, 100, 0)]
  const k = (one[0] - zero[0]) / 100
  if (key) await v.page.keyboard.down(key)
  await v.page.mouse.move(x, y)
  await v.page.mouse.down()
  await v.page.mouse.move(x + dx * k, y + dy * k, { steps: 5 })
  await v.page.mouse.up()
  if (key) await v.page.keyboard.up(key)
}

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
/** a deck whose first slide has a square picture, id 7, and a box turned a quarter, id 8 */
async function openTurned() {
  const z = unzipSync(new Uint8Array(deck(`<p:pic><p:nvPicPr><p:cNvPr id="7" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(100, 100, 200, 200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` + box(8, 600, 150, 100, 200, ' rot="5400000"'))))
  z['ppt/media/dot.png'] = new Uint8Array(PNG)
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/dot.png"/></Relationships>'))
  const types = strFromU8(z['[Content_Types].xml'])
  if (!types.includes('Extension="png"')) z['[Content_Types].xml'] = strToU8(types.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/turned.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/turned.pptx', (r) => r.fulfill({ body: file })) })
  await shape(v, 7).waitFor()
  return v
}

test('a picture’s corner keeps its proportions unless Shift is held; past the other side it flips', async () => {
  const v = await openTurned()
  await click(v, 200, 200)
  await pull(v, 'se', 200, 0)
  let p = (await saved(v))[0].box
  expect(Math.abs(p.w - 400)).toBeLessThan(3)
  expect(Math.abs(p.h - p.w)).toBeLessThan(0.01)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  await pull(v, 'se', 200, 0, 'Shift')
  p = (await saved(v))[0].box
  expect(Math.abs(p.w - 400)).toBeLessThan(3)
  expect(Math.abs(p.h - 200)).toBeLessThan(3)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  await pull(v, 'e', -300, 0)
  p = (await saved(v))[0].box
  expect(p.flipH).toBe(true)
  expect(Math.abs(p.x - 0)).toBeLessThan(3)
  expect(Math.abs(p.w - 100)).toBeLessThan(3)
  expect(v.errors).toEqual([])
})

test('a turned shape resizes along its own axes, and the rotate handle turns it, with Shift in 15° steps', async () => {
  const v = await openTurned()
  await click(v, 650, 250)
  // (its bottom is at its left, turned a quarter)
  await pull(v, 's', -60, 0)
  let b = (await saved(v))[1].box
  expect(Math.abs(b.h - 260)).toBeLessThan(3)
  expect(b.w).toBe(100)
  // (its top, now at the right, is where it was)
  expect(Math.abs(b.x + b.w / 2 + b.h / 2 - 750)).toBeLessThan(1)
  // the handle is at the right of it now; taken down and round, it turns the shape on
  const c = await at(v, b.x + b.w / 2, b.y + b.h / 2)
  const h = (await v.page.locator('.de-h-rot').boundingBox())!
  const r = h.x + h.width / 2 - c[0]
  const turnTo = async (deg: number, key?: string) => {
    const from = (await v.page.locator('.de-h-rot').boundingBox())!
    if (key) await v.page.keyboard.down(key)
    await v.page.mouse.move(from.x + from.width / 2, from.y + from.height / 2)
    await v.page.mouse.down()
    // (the angle of the handle from the top, clockwise, is what the shape is turned by)
    await v.page.mouse.move(c[0] + r * Math.sin((deg * Math.PI) / 180), c[1] - r * Math.cos((deg * Math.PI) / 180), { steps: 6 })
    await v.page.mouse.up()
    if (key) await v.page.keyboard.up(key)
    await v.page.waitForTimeout(300)
  }
  await turnTo(130)
  expect(Math.abs((await saved(v))[1].box.rot! - 130)).toBeLessThanOrEqual(1)
  await turnTo(52, 'Shift')
  expect((await saved(v))[1].box.rot).toBe(45)
  await v.page.keyboard.press('ControlOrMeta+z')
  expect(Math.abs((await saved(v))[1].box.rot! - 130)).toBeLessThanOrEqual(1)
  expect(v.errors).toEqual([])
})

test('a finger drags a handle', async () => {
  const file = deck(box(2, 100, 100, 200, 200))
  const v = await viewer({ src: 'gen/touch.pptx', editable: true, onSave: true }, { touch: true, setup: (v) => v.page.route('**/gen/touch.pptx', (r) => r.fulfill({ body: file })) })
  await shape(v, 2).waitFor()
  const [x, y] = await at(v, 200, 200)
  await v.page.touchscreen.tap(x, y)
  const h = (await v.page.locator('.de-h-se').boundingBox())!
  const cdp = await v.ctx.newCDPSession(v.page)
  const touch = (type: string, dx = 0, dy = 0) => cdp.send('Input.dispatchTouchEvent', { type: type as 'touchStart', touchPoints: type === 'touchEnd' ? [] : [{ x: h.x + h.width / 2 + dx, y: h.y + h.height / 2 + dy }] })
  await touch('touchStart')
  for (let i = 1; i <= 5; i++) await touch('touchMove', i * 20, i * 12)
  await touch('touchEnd')
  const b = (await saved(v))[0].box
  expect(b.w).toBeGreaterThan(250)
  expect(b.h).toBeGreaterThan(230)
  expect(v.errors).toEqual([])
})

test('Ctrl/⌘+G groups what is selected, the group moves as one, and Ungroup in its menu gives the shapes back', async () => {
  const v = await open()
  await click(v, 170, 150)
  await click(v, 370, 150, 'Shift')
  await v.page.keyboard.press('ControlOrMeta+g')
  await frames(v).nth(1).waitFor({ state: 'detached' })
  // (the group is the selection)
  expect(await frames(v).count()).toBe(1)
  await v.page.keyboard.press('ArrowDown')
  let els = await saved(v)
  expect(new Set(els.slice(0, 2).map((x) => x.top)).size).toBe(1)
  expect(els[0].top).not.toBe(2)
  expect(els.map((x) => Math.round(x.box.y))).toEqual([101, 101, 300])

  const [x, y] = await at(v, 170, 160)
  await v.page.mouse.click(x, y, { button: 'right' })
  await v.page.getByRole('menuitem', { name: 'Ungroup' }).click()
  await frames(v).nth(1).waitFor()
  els = await saved(v)
  expect(whole(els)).toEqual([[2, 100, 101, 150, 100], [3, 300, 101, 150, 100], [4, 600, 300, 150, 100]])
  await v.page.keyboard.press('ControlOrMeta+Shift+g')
  expect(v.errors).toEqual([])
})

test('Align lines several shapes up with one another and one with the slide; Distribute spaces three', async () => {
  const v = await open(box(2, 100, 100) + box(3, 300, 180) + box(4, 700, 300))
  const pick = async (title: string, name: string) => {
    await v.page.locator(`button[title="${title}"]`).first().click()
    await v.page.getByRole('option', { name }).click()
  }
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').waitFor()
  await click(v, 170, 150)
  await click(v, 370, 200, 'Shift')
  await click(v, 770, 350, 'Shift')
  await pick('Align', 'Distribute horizontally')
  expect(whole(await saved(v)).map((x) => x[1])).toEqual([100, 400, 700])
  await pick('Align', 'Top')
  expect(whole(await saved(v)).map((x) => [x[1], x[2]])).toEqual([[100, 100], [400, 100], [700, 100]])
  await v.page.keyboard.press('Escape')
  await click(v, 470, 150)
  await pick('Align on slide', 'Left')
  expect(whole(await saved(v)).map((x) => x[1])).toEqual([100, 0, 700])
  expect(v.errors).toEqual([])
})

test('Distribute with a long shape over small ones: the outermost by their centers stay (#1742)', async () => {
  const v = await open(box(2, 60, 60, 800) + box(3, 100, 300) + box(4, 300, 300) + box(5, 700, 300))
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="3"]').waitFor()
  await click(v, 170, 350)
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.locator('button[title="Align"]').first().click()
  await v.page.getByRole('option', { name: 'Distribute horizontally' }).click()
  // (800 and 3 times 150 in the 750 from 100 to 850: each overlaps the next by 500 / 3)
  expect(whole(await saved(v)).map((x) => x[1])).toEqual([67, 100, 83, 700])
  await v.page.keyboard.press('ControlOrMeta+z')
  expect(whole(await saved(v)).map((x) => x[1])).toEqual([60, 100, 300, 700])
  expect(v.errors).toEqual([])
})

const onSlide = async (v: Viewer, n: number) => {
  await v.page.locator('.de-thumb').nth(n - 1).click()
  await v.page.waitForFunction((n) => document.querySelector('.de-thumb[aria-current="true"] .de-thumb-n')?.textContent === String(n), n)
  await v.page.waitForTimeout(200)
}
/** the shapes of slide `i` of the file saved now */
async function savedSlide(v: Viewer, i: number) {
  await v.page.waitForTimeout(300)
  const n = (await v.events('save')).length
  await v.page.keyboard.press('ControlOrMeta+s')
  const { engine } = await openFile(Buffer.from((await v.waitEvent('save', n + 1)).b64 as string, 'base64'))
  const count = ((await engine.call('pptx.titles', [])) as unknown[]).length
  return { count, els: ((await engine.call('pptx.slide', [i])) as { els: Saved[] }).els, titles: (await engine.call('pptx.titles', [])) as string[] }
}

test('shapes are copied, cut and pasted: beside themselves on their slide, in the same place on another, the text too', async () => {
  const v = await open(box(2, 100, 100, 150, 100, '', 'hello') + box(3, 300, 100))
  await click(v, 105, 105)
  await click(v, 370, 150, 'Shift')
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.page.keyboard.press('ControlOrMeta+v')
  await frames(v).nth(1).waitFor()
  await v.page.waitForTimeout(300)
  let els = (await savedSlide(v, 0)).els
  expect(whole(els).slice(2).map((x) => x.slice(1, 3))).toEqual([[116, 116], [316, 116]])
  const before = (await savedSlide(v, 1)).els.length
  await onSlide(v, 2)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(500)
  els = (await savedSlide(v, 1)).els
  expect(whole(els).slice(before).map((x) => x.slice(1, 3))).toEqual([[100, 100], [300, 100]])

  // cut takes them off, and paste puts them where they were
  await onSlide(v, 1)
  await click(v, 370, 150)
  // (the shapes selected are read for the clipboard)
  await v.page.waitForTimeout(500)
  await v.page.keyboard.press('ControlOrMeta+x')
  await v.page.waitForTimeout(300)
  expect((await savedSlide(v, 0)).els).toHaveLength(3)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(300)
  // (the one on top there was the copy pasted beside the second shape)
  expect(whole((await savedSlide(v, 0)).els).at(-1)!.slice(1, 3)).toEqual([316, 116])
  expect(v.errors).toEqual([])
})

test('shapes copied in one deck are pasted into another one', async () => {
  const from = await open(box(2, 100, 100, 150, 100, '', 'carried') + box(3, 300, 100))
  await click(from, 105, 105)
  await from.page.waitForTimeout(500)
  // what the clipboard is given, as another page gets it
  const data = await from.page.locator('.de-scroll').evaluate((el) => {
    const data = new DataTransfer()
    el.dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true }))
    return data.types.map((t) => [t, data.getData(t)])
  })
  expect(data.find(([t]) => t === 'text/plain')![1]).toBe('carried')
  const into = await open(box(9, 700, 450, 50, 50))
  await into.page.locator('.de-scroll').focus()
  await into.page.locator('.de-scroll').evaluate((el, data) => {
    const got = new DataTransfer()
    for (const [t, v] of data) got.setData(t, v)
    el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: got, bubbles: true, cancelable: true }))
  }, data)
  await frames(into).first().waitFor()
  expect(whole(await saved(into))).toEqual([[9, 700, 450, 50, 50], [expect.any(Number), 100, 100, 150, 100]])
  expect(into.errors).toEqual([])
})

test('the slide list takes the keyboard: arrows, Enter, duplicate, Delete, copy and cut, and a drag', async () => {
  const v = await open(box(2, 100, 100, 150, 100, '', 'first'))
  const titles = async () => (await savedSlide(v, 0)).titles
  const was = await titles()
  const current = (n: number) => v.page.waitForFunction((n) => document.querySelector('.de-thumb[aria-current="true"] .de-thumb-n')?.textContent === String(n), n)
  /** waits for the status to say that there are `n` slides */
  const count = (n: number) => v.page.waitForFunction((n) => document.querySelector('.de-status')?.textContent?.endsWith(`of ${n}`), n)
  await onSlide(v, 1)
  const list = v.page.getByRole('listbox', { name: 'Slides' })
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-thumbs'))
  expect(await list.count()).toBe(1)
  await v.page.keyboard.press('End')
  await current(was.length)
  await v.page.keyboard.press('Home')
  await current(1)
  await v.page.keyboard.press('ArrowDown')
  await current(2)
  expect(await v.page.getByRole('option', { name: 'Slide 2' }).getAttribute('aria-selected')).toBe('true')

  await v.page.keyboard.press('Enter')
  await count(was.length + 1)
  await current(3)
  await v.page.keyboard.press('Delete')
  await count(was.length)
  expect(await titles()).toEqual(was)

  // cut slide 2 and paste it after slide 3
  await onSlide(v, 2)
  await v.page.keyboard.press('ControlOrMeta+x')
  await onSlide(v, 3)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(500)
  expect(await titles()).toEqual([was[0], was[2], was[1], ...was.slice(3)])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(400)
  // copy slide 1 and paste it after slide 3
  await onSlide(v, 1)
  await v.page.keyboard.press('ControlOrMeta+c')
  await onSlide(v, 3)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(500)
  expect(await titles()).toEqual([was[0], was[1], was[2], was[0], ...was.slice(3)])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(400)

  // drag slide 3 to the front
  const box3 = (await v.page.locator('.de-thumb').nth(2).boundingBox())!
  const box1 = (await v.page.locator('.de-thumb').nth(0).boundingBox())!
  await v.page.mouse.move(box3.x + 60, box3.y + 20)
  await v.page.mouse.down()
  await v.page.mouse.move(box1.x + 60, box1.y + 5, { steps: 8 })
  await v.page.locator('.de-thumb-drop').waitFor()
  await v.page.mouse.up()
  await v.page.waitForTimeout(500)
  expect(await titles()).toEqual([was[2], was[0], was[1], ...was.slice(3)])
  expect(await v.page.locator('.de-thumb-drop').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a new slide after a title slide has a title and content; a layout is picked by name for a new slide or the one in view', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').first().waitFor({ state: 'attached' })
  const layoutOf = async (i: number) => {
    await v.page.waitForTimeout(300)
    const n = (await v.events('save')).length
    await v.page.keyboard.press('ControlOrMeta+s')
    const { engine } = await openFile(Buffer.from((await v.waitEvent('save', n + 1)).b64 as string, 'base64'))
    const l = (await engine.call('pptx.layouts', [i])) as { layouts: { path: string; type: string }[]; current?: string }
    return l.layouts.find((x) => x.path === l.current)!.type
  }
  const count = (n: number) => v.page.waitForFunction((n) => document.querySelector('.de-status')?.textContent?.endsWith(`of ${n}`), n)
  const slides = Number((await v.page.locator('.de-status').first().textContent())!.split(' ').pop())
  await onSlide(v, 1)
  await v.page.keyboard.press('Enter')
  await count(slides + 1)
  expect(await layoutOf(1)).toBe('obj')

  const pick = async (title: string, at: number) => {
    await v.page.locator(`button[title="${title}"]`).click()
    await v.page.locator('.de-dd-opt').nth(at).click()
  }
  await v.page.locator(`button[title="New slide with layout"]`).click()
  const names = await v.page.locator('.de-dd-opt').allTextContents()
  expect(names.length).toBeGreaterThan(2)
  await v.page.locator('.de-dd-opt').nth(0).click()
  await count(slides + 2)
  expect(await layoutOf(2)).toBe('title')

  // the layout of the slide in view; its name is shown as chosen, and Undo takes it back in one step
  await pick('Layout of the slide', 1)
  await v.page.waitForTimeout(500)
  expect(await layoutOf(2)).toBe('obj')
  await v.page.locator(`button[title="Layout of the slide"]`).click()
  expect(await v.page.locator('.de-dd-opt[aria-selected="true"]').textContent()).toContain(names[1])
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(500)
  expect(await layoutOf(2)).toBe('title')
  expect(v.errors).toEqual([])
})

test('a line put in is level, and stays so when it is moved and made longer (#1744)', async () => {
  const v = await open(box(2, 40, 40, 60, 60))
  await v.pick('Insert', 'Line')
  await frames(v).waitFor()
  const line = async () => (await saved(v)).at(-1)!.box
  const was = await line()
  expect(was.h).toBe(0)
  await v.page.keyboard.press('ArrowDown')
  const moved = await line()
  expect([moved.h, moved.w]).toEqual([0, was.w])
  expect(moved.y).toBeGreaterThan(was.y)
  await v.page.keyboard.press('Shift+ArrowRight')
  const longer = await line()
  expect([longer.h, longer.w > was.w]).toEqual([0, true])
  // its end pulled straight, and with Shift held not quite straight
  const pull = async (dx: number, dy: number, key = '') => {
    const h = (await frames(v).locator('.de-h-se').boundingBox())!, x = h.x + h.width / 2, y = h.y + h.height / 2
    if (key) await v.page.keyboard.down(key)
    await v.page.mouse.move(x, y)
    await v.page.mouse.down()
    await v.page.mouse.move(x + dx, y + dy, { steps: 5 })
    await v.page.mouse.up()
    if (key) await v.page.keyboard.up(key)
    return line()
  }
  const pulled = await pull(40, 0)
  expect([pulled.h, pulled.w > longer.w]).toEqual([0, true])
  const held = await pull(40, 6, 'Shift')
  expect([held.h, held.w > pulled.w]).toEqual([0, true])
  // (its end can still be taken down)
  const end = (await frames(v).locator('.de-h-se').boundingBox())!
  await v.page.mouse.move(end.x + end.width / 2, end.y + end.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(end.x + 40, end.y + 50, { steps: 5 })
  await v.page.mouse.up()
  expect((await line()).h).toBeGreaterThan(20)
  expect(v.errors).toEqual([])
})
