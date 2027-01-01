/** In a room, what a command or a slide show is on stays that while others change the slide list (#843) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const PORT = 21_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

/** holds back what the page sends to the room, by `window.delay` ms */
function slowSend() {
  const send = WebSocket.prototype.send
  WebSocket.prototype.send = function (data) {
    const ms = (window as { delay?: number }).delay
    if (ms) setTimeout(() => send.call(this, data), ms)
    else send.call(this, data)
  }
}

/** Ann and Bob in a room with the sample presentation, or `file` */
async function pair(file: Uint8Array = readFileSync(`${SAMPLES}/sample.pptx`)) {
  const id = `p${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file as Uint8Array<ArrayBuffer>, headers: { 'X-File-Name': 'sample.pptx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.pptx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true }, { setup: (v) => v.page.addInitScript(slowSend) })
    await v.page.locator('.de-thumb').nth(2).waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}

test('a slide show stays with its slide when an earlier one is deleted, and goes on when its own is', async () => {
  const [ann, bob] = await pair()
  const shown = () => ann.page.locator('.de-present .de-slide').textContent()
  const thumb = (i: number) => ann.page.locator('.de-thumb').nth(i).locator('.de-slide').textContent()
  await ann.page.locator('.de-thumb').nth(3).click()
  await ann.page.locator('.de-thumb').nth(2).click()
  const texts: string[] = []
  for (const i of [0, 1, 2, 3, 4]) texts.push((await thumb(i))!)
  await ann.page.keyboard.press('Shift+F5')
  const showing = (t: string) => ann.page.waitForFunction((t) => document.querySelector('.de-present .de-slide')?.textContent === t, t)
  await showing(texts[2])
  const remove = async (n: number, left: number) => {
    await bob.page.locator('.de-thumb').nth(n).click({ button: 'right' })
    await bob.page.getByRole('menuitem', { name: 'Delete slide' }).click()
    await ann.page.waitForFunction((k) => document.querySelectorAll('.de-slide-frame').length > 0 && document.querySelector('.de-status')?.textContent?.endsWith(`of ${k}`), left)
  }
  await remove(0, 4)
  await ann.page.waitForFunction(() => document.querySelector('.de-present-n')?.textContent === '2 / 4')
  expect(await shown()).toBe(texts[2])
  await ann.page.keyboard.press('ArrowRight')
  await showing(texts[3])
  // the slide on screen is deleted: the one that takes its place
  await remove(2, 3)
  await showing(texts[4])
  expect(ann.errors).toEqual([])
})

test('a menu opened on a slide is closed when the slide list changes under it, and a picture goes on the slide it was picked for', async () => {
  const [ann, bob] = await pair()
  const remove = async (n: number) => {
    await bob.page.locator('.de-thumb').nth(n).click({ button: 'right' })
    await bob.page.getByRole('menuitem', { name: 'Delete slide' }).click()
  }
  await ann.page.locator('.de-thumb').nth(2).click({ button: 'right' })
  await ann.page.getByRole('menuitem', { name: 'Delete slide' }).waitFor()
  await remove(0)
  await ann.page.getByRole('menuitem', { name: 'Delete slide' }).waitFor({ state: 'detached' })
  // Ann picks a picture for the third slide of four, Bob deletes the first meanwhile
  await ann.page.locator('.de-thumb').nth(2).click({ button: 'right' })
  const chooser = ann.page.waitForEvent('filechooser')
  await ann.page.getByRole('menuitem', { name: 'Insert image…' }).click()
  const picker = await chooser
  const title = await ann.page.locator('.de-thumb').nth(2).locator('.de-slide').textContent()
  await remove(0)
  await ann.page.waitForFunction(() => document.querySelector('.de-status')?.textContent?.endsWith('of 3'))
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
  await picker.setFiles({ name: 'dot.png', mimeType: 'image/png', buffer: png })
  const on = ann.page.locator('.de-slide-frame', { has: ann.page.locator('.de-shape-sel') })
  await on.waitFor()
  expect(await on.getAttribute('data-slide')).toBe('2')
  expect(await on.locator('.de-slide').textContent()).toBe(title)
  expect(ann.errors).toEqual([])
})

test('an open text box shows what another types in it, and typing on keeps it (#690)', async () => {
  const [ann, bob] = await pair()
  const title = (v: typeof ann) => v.page.locator('.de-slide-frame[data-slide="1"] [data-sid] .de-txt').first()
  const says = (v: typeof ann, t: string) => v.page.waitForFunction((t) => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid] .de-txt')?.textContent === t, t)
  const enter = async (v: typeof ann) => {
    await title(v).click()
    await v.page.locator('.de-txt-edit').waitFor()
  }
  const was = (await title(ann).textContent())!
  const [start, end] = process.platform === 'darwin' ? ['Meta+ArrowLeft', 'Meta+ArrowRight'] : ['Home', 'End']
  await enter(ann)
  await ann.page.keyboard.press(end)
  await enter(bob)
  await bob.page.keyboard.press(start)
  await bob.page.keyboard.type('BOB ')
  await says(ann, `BOB ${was}`)
  await ann.page.keyboard.type(' ALICE')
  for (const v of [ann, bob]) await says(v, `BOB ${was} ALICE`)
  expect(ann.errors).toEqual([])
  expect(bob.errors).toEqual([])
})

test('a slide added while another is typing: what is typed reaches both, and both go on (#690)', async () => {
  const [ann, bob] = await pair()
  const title = (v: typeof ann, slide: number) => v.page.locator(`.de-slide-frame[data-slide="${slide}"] [data-sid] .de-txt`).first()
  const was = (await title(ann, 1).textContent())!
  await title(ann, 1).click()
  await ann.page.locator('.de-txt-edit').waitFor()
  await ann.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  await bob.page.locator('.de-thumb').nth(2).click({ button: 'right' })
  const item = bob.page.getByRole('menuitem', { name: 'New slide' })
  await item.waitFor()
  // Ann types without a pause while Bob's change arrives: something is always still to be written
  const typing = ann.page.keyboard.type(' abcdefghijklmnop', { delay: 100 })
  await ann.page.waitForTimeout(600)
  await item.click()
  await typing
  for (const v of [ann, bob]) {
    await v.page.waitForFunction(() => document.querySelector('.de-status')?.textContent?.endsWith('of 6'))
    // (Bob's view went to the new slide: back to the one typed on)
    await v.page.locator('.de-thumb').nth(0).click()
    await v.page.waitForFunction((t) => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid] .de-txt')?.textContent === t, `${was} abcdefghijklmnop`)
  }
  expect(ann.errors).toEqual([])
  expect(bob.errors).toEqual([])
})

test('a slide deleted and a shape of another moved before the room answered: each slide is shown once, under its number (#690)', async () => {
  const [ann, bob] = await pair()
  const p = ann.page
  const shown = async (v: typeof ann) => {
    const out: string[] = []
    for (let i = 0; i < (await v.page.locator('.de-thumb').count()); i++) {
      const thumb = v.page.locator('.de-thumb').nth(i)
      await thumb.scrollIntoViewIfNeeded()
      await thumb.locator('.de-slide').waitFor()
      out.push((await thumb.locator('.de-slide').textContent())!)
    }
    return out
  }
  const before = await shown(ann)
  await p.locator('.de-thumb').nth(2).click()
  const left = () => bob.page.locator('.de-slide-frame[data-slide="2"] [data-top]').first().evaluate((el) => (el as HTMLElement).style.left)
  await bob.page.locator('.de-thumb').nth(2).click()
  const at = await bob.page.locator('.de-slide-frame[data-slide="3"] [data-top]').first().evaluate((el) => (el as HTMLElement).style.left)
  await p.evaluate(() => ((window as { delay?: number }).delay = 1500))
  await p.locator('.de-thumb').nth(0).click({ button: 'right' })
  await p.getByRole('menuitem', { name: 'Delete slide' }).click()
  await p.locator('.de-thumb').nth(2).click()
  await p.locator('.de-slide-frame[data-slide="3"] [data-top]').first().click()
  await p.keyboard.press('Escape')
  await p.keyboard.press('ArrowRight')
  // until the room has both
  await p.waitForFunction(() => document.querySelector('.de-status')?.textContent?.endsWith('of 4'))
  await bob.page.waitForFunction(() => document.querySelector('.de-status')?.textContent?.endsWith('of 4'))
  await p.evaluate(() => ((window as { delay?: number }).delay = 0))
  for (let i = 0; i < 100 && (await left()) === at; i++) await p.waitForTimeout(100)
  expect(await left()).not.toBe(at)
  expect(await shown(ann)).toEqual(before.slice(1))
  expect(await shown(bob)).toEqual(before.slice(1))
  expect(ann.errors).toEqual([])
})

/** the sample with its title as a plain text box, where the title is */
function boxed(): Uint8Array {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const at = 'ppt/slides/slide1.xml'
  const xml = strFromU8(z[at])
  const box = xml.replace('<p:ph type="ctrTitle"/>', '').replace('<p:spPr/>', '<p:spPr><a:xfrm><a:off x="685800" y="2130425"/><a:ext cx="7772400" cy="1470025"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>')
  expect(box).not.toBe(xml)
  z[at] = strToU8(box)
  return zipSync(z)
}

// (a title leaves its empty placeholder: nothing of what is typed in the one deleted may come into it)
for (const [what, file, stays] of [
  ['a text box', boxed, 0],
  ['a title', undefined, 1],
] as const)
  test(`${what} one is typing in is deleted by another: the slide stays on screen, without it and without what is typed, and Undo brings back both`, async () => {
    const [ann, bob] = await pair(file?.())
    const slide = (v: typeof ann) => v.page.locator('.de-slide-frame[data-slide="1"] .de-slide')
    const shapes = (v: typeof ann) => v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').count()
    const [was, title] = [await shapes(ann), slide(ann).locator('[data-sid] .de-txt').first()]
    const text = (await title.textContent())!
    const [sid, rest] = [await slide(ann).locator('[data-sid]').first().getAttribute('data-sid'), (await slide(ann).textContent())!.replace(text, '')]
    await title.click()
    await ann.page.locator('.de-txt-edit').waitFor()
    // Bob selects the box, not its text
    const at = (await slide(bob).locator('[data-sid]').first().boundingBox())!
    await bob.page.mouse.click(at.x + 20, at.y + at.height / 2)
    await bob.page.keyboard.press('Escape')
    await bob.page.locator('.de-shape-sel').waitFor()
    // Ann types without a pause while the deletion arrives: something is always still to be written
    const typing = ann.page.keyboard.type(' ABCDEFGHIJKLMNOP', { delay: 100 })
    await ann.page.waitForTimeout(700)
    await bob.page.keyboard.press('Delete')
    await typing
    for (const v of [ann, bob]) await v.page.waitForFunction((sid) => !!document.querySelector('.de-slide-frame[data-slide="1"] .de-slide') && !document.querySelector(`.de-slide-frame[data-slide="1"] [data-sid="${sid}"]`), sid)
    await ann.page.waitForTimeout(500)
    for (const v of [ann, bob]) {
      expect(await slide(v).textContent()).toBe(rest)
      expect(await shapes(v)).toBe(was - 1 + stays)
      expect(await slide(v).locator('[data-placeholder]').count()).toBe(stays)
    }
    // the deletion undone: it is there again, and only it, with what was typed until it went (#1938)
    await bob.page.keyboard.press('ControlOrMeta+z')
    for (const v of [ann, bob]) await v.page.waitForFunction((sid) => document.querySelector(`.de-slide-frame[data-slide="1"] [data-sid="${sid}"]`)?.textContent?.includes(' ABC'), sid)
    await ann.page.waitForTimeout(500)
    expect([await shapes(ann), await shapes(bob)]).toEqual([was, was])
    const [hers, his] = await Promise.all([ann, bob].map(async (v) => (await slide(v).locator(`[data-sid="${sid}"]`).first().textContent())!))
    expect(hers).toBe(his)
    expect(hers.replace(/ ABC[D-P]*/, '')).toBe(text)
    expect(ann.errors).toEqual([])
  })
