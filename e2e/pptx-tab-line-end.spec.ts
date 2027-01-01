/** On a slide a tab whose stop is past the end of its line begins the next line, with the text after it (#1792) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
/** (stops every 100 px; the box is 330 px wide, without insets) */
const para = (text: string, at = '') =>
  `<a:p><a:pPr defTabSz="${e(100)}"${at}/>${text.split('|').map((t) => (t === 'BR' ? '<a:br/>' : `<a:r><a:rPr lang="en-US" sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>${t.replace(/\t/g, '&#9;')}</a:t></a:r>`)).join('')}</a:p>`
const box = (id: number, y: number, paras: string, body = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="${e(y)}"/><a:ext cx="${e(330)}" cy="${e(100)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"${body}/><a:lstStyle/>${paras}</p:txBody></p:sp>`

async function open(shapes: string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/tabs.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/tabs.pptx', (r) => r.fulfill({ body: file })) })
  await text(v, 10).waitFor()
  await v.page.waitForTimeout(300)
  return v
}
const text = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"] .de-txt`)
/** the words of each paragraph of a box, each with `x,line` (from the side it begins at; a place within 1.5 px of a multiple of 50 is that), and how many lines it is high */
const words = (v: Viewer, id: number) =>
  text(v, id).evaluate((box) => {
    const all = box.getBoundingClientRect()
    const scale = all.width / 330
    return [...box.querySelectorAll('[data-tabs]')].map((p) => {
      const top = p.getBoundingClientRect().top
      const high = parseFloat(getComputedStyle(p).fontSize) * 1.2 * scale
      const rtl = getComputedStyle(p).direction === 'rtl'
      const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const out: string[] = []
      for (let n = walk.nextNode(); n; n = walk.nextNode())
        for (const m of n.nodeValue!.matchAll(/[^\s\u200b]+/g)) {
          const r = document.createRange()
          r.setStart(n, m.index)
          r.setEnd(n, m.index + m[0].length)
          const b = r.getClientRects()[0]
          const x = (rtl ? all.right - b.right : b.left - all.left) / scale
          const stop = Math.round(x / 50) * 50
          out.push(`${m[0]} ${Math.abs(x - stop) < 1.5 ? stop : Math.round(x)},${Math.round((b.top - top) / high)}`)
        }
      return `${out.join(' ')} (${Math.round(p.getBoundingClientRect().height / high)})`
    })
  })

test('the word before the tab stays on its line, the tab goes to the first stop of the next; with no text after it, it makes no line', async () => {
  const v = await open(
    box(10, 0, para('ab\tcd\tef\tgh') + para('ab\tcd\tef\tgh\tij') + para('ab\tcd\tef\tgh\t') + para('ab\tcd|\tef\tgh|\t|ij')) +
      box(11, 150, para('ab\tcd\tef\tgh\t\tij') + para('ab\tcd\tef\tgh\t|BR|ij') + para('\tab\tcd\tef\tgh', ` marL="${e(50)}" indent="${e(-50)}"`)) +
      box(12, 300, para('mmmmm\tab\tcd\tef\tgh'), ' wrap="none"') +
      box(13, 450, para('ab\tcd\tef\tgh\tij', ' algn="r"')) +
      box(14, 560, para('some more text here and there\tab\tcd\tef'), ' wrap="none"'),
  )
  const want = {
    10: ['ab 0,0 cd 100,0 ef 200,0 gh 300,0 (1)', 'ab 0,0 cd 100,0 ef 200,0 gh 300,0 ij 100,1 (2)', 'ab 0,0 cd 100,0 ef 200,0 gh 300,0 (1)', 'ab 0,0 cd 100,0 ef 200,0 gh 300,0 ij 100,1 (2)'],
    11: ['ab 0,0 cd 100,0 ef 200,0 gh 300,0 ij 200,1 (2)', 'ab 0,0 cd 100,0 ef 200,0 gh 300,0 ij 0,1 (2)', 'ab 50,0 cd 100,0 ef 200,0 gh 300,0 (1)'],
    12: ['mmmmm 0,0 ab 100,0 cd 200,0 ef 300,0 gh 400,0 (1)'],
    14: [expect.stringMatching(/ ab 300,0 cd 400,0 ef 500,0 \(1\)$/)],
  }
  for (const [id, lines] of Object.entries(want)) expect(await words(v, Number(id)), id).toEqual(lines)
  // (a line at the right: its last word ends at the edge)
  expect((await words(v, 13))[0]).toMatch(/ gh 31\d,0 ij 32\d,1 \(2\)$/)
  expect(v.errors).toEqual([])
})

test('right to left the stops count from the right', async () => {
  const v = await open(box(10, 0, para('אב\tגד\tהו', ' algn="r" rtl="1"') + para('אב\tגד\tהו\tזח\tטי', ' algn="r" rtl="1"') + para('אב\tגד\tהו\tזח\t', ' algn="r" rtl="1"')))
  expect(await words(v, 10)).toEqual(['אב 0,0 גד 100,0 הו 200,0 (1)', 'אב 0,0 גד 100,0 הו 200,0 זח 300,0 טי 100,1 (2)', 'אב 0,0 גד 100,0 הו 200,0 זח 300,0 (1)'])
  expect(v.errors).toEqual([])
})

test('in a text centered as a block the tabs go by the width of its box, not by that of the text', async () => {
  const block = ' anchorCtr="1"'
  const v = await open(
    box(10, 0, para('ab\tcd\tef\tgh\tij'), block) +
      box(11, 110, para('ab\tcd') + para('ab\tcd\tef'), block) +
      box(12, 220, para('ab\tcd\tef'), `${block} wrap="none"`) +
      box(13, 330, para('אב\tגד\tהו', ' algn="r" rtl="1"'), block) +
      box(14, 440, para('other'), block),
  )
  /** the places by how far they are from the first word of the box, and the middle of the text from that of the box */
  const from = async (id: number) => {
    const all = (await words(v, id)).map((p) => [...p.matchAll(/(\S+) (-?[\d.]+),(\d+)/g)].map((m) => ({ word: m[1], x: Number(m[2]), line: m[3] })))
    return all.map((p) => p.map((w) => `${w.word} ${Math.round((w.x - all[0][0].x) / 5) * 5},${w.line}`).join(' '))
  }
  expect(await from(10)).toEqual(['ab 0,0 cd 100,0 ef 200,0 gh 300,0 ij 100,1'])
  expect(await from(11)).toEqual(['ab 0,0 cd 100,0', 'ab 0,0 cd 100,0 ef 200,0'])
  expect(await from(12)).toEqual(['ab 0,0 cd 100,0 ef 200,0'])
  expect(await from(13)).toEqual(['אב 0,0 גד 100,0 הו 200,0'])
  // (and the block is in the middle still: as far from one side as from the other)
  const sides = await text(v, 11).evaluate((e) => {
    const [a, b] = [e.getBoundingClientRect(), e.firstElementChild!.getBoundingClientRect()]
    return [b.left - a.left, a.right - b.right]
  })
  expect(sides[0]).toBeGreaterThan(20)
  expect(Math.abs(sides[0] - sides[1])).toBeLessThan(1)
  // typed in the box: the same places
  await text(v, 14).getByText('other').click()
  await v.page.keyboard.press('ControlOrMeta+End')
  await v.page.keyboard.type('\tcd\tef\tgh\tij')
  await v.page.waitForTimeout(200)
  expect(await from(14)).toEqual(['other 0,0 cd 100,0 ef 200,0 gh 300,0 ij 100,1'])
  await v.page.keyboard.press('Escape')
  await v.page.waitForTimeout(200)
  expect(await from(14)).toEqual(['other 0,0 cd 100,0 ef 200,0 gh 300,0 ij 100,1'])
  expect(v.errors).toEqual([])
})

test('a tab in larger type leaves the line before it as high as it is, and no line end when it is deleted', async () => {
  const run = (text: string, sz: number) => `<a:r><a:rPr lang="en-US" sz="${sz}"><a:latin typeface="Arial"/></a:rPr><a:t>${text.replace(/\t/g, '&#9;')}</a:t></a:r>`
  const of = (...runs: string[]) => `<a:p><a:pPr defTabSz="${e(100)}"/>${runs.join('')}</a:p>`
  const small = run('ab\tcd\tef\tgh', 800)
  const v = await open(box(10, 0, of(small, run('\tbit', 2400))) + box(11, 150, of(small)))
  /** how far down the word is in its box, its line's top and the height of the box's paragraph (px of the slide) */
  const at = (id: number, word: string) =>
    text(v, id).evaluate((box, word) => {
      const all = box.getBoundingClientRect()
      const scale = all.width / 330
      const walk = document.createTreeWalker(box, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        const i = n.nodeValue!.indexOf(word)
        if (i < 0) continue
        const r = document.createRange()
        r.setStart(n, i)
        r.setEnd(n, i + word.length)
        const b = r.getBoundingClientRect()
        return [Math.round((b.left - all.left) / scale), Math.round((b.top - all.top) / scale), Math.round(box.querySelector('[data-tabs]')!.getBoundingClientRect().height / scale)]
      }
    }, word)
  const [, top, high] = (await at(11, 'gh'))!
  const same = async () => {
    expect((await at(10, 'gh'))!.slice(0, 2)).toEqual([300, top])
    const [x, y, both] = (await at(10, 'bit'))!
    expect(Math.abs(x - 100)).toBeLessThan(2)
    expect(y).toBeGreaterThan(high - 4)
    expect(both).toBeLessThan(high + 42)
  }
  await same()
  await text(v, 10).getByText('bit').click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.waitForTimeout(150)
  await same()
  // (before the tab, which goes: what is left is on one line)
  await v.page.keyboard.press('ControlOrMeta+Home')
  for (let i = 0; i < 11; i++) await v.page.keyboard.press('ArrowRight')
  for (let i = 0; i < 2; i++) await v.page.keyboard.press('Delete')
  await v.page.waitForTimeout(150)
  expect(await v.page.locator('.de-txt-edit [data-ends]').count()).toBe(0)
  expect(await text(v, 10).evaluate((b) => b.textContent!.replace(/\u200b/g, ''))).toBe('ab\tcd\tef\tghit')
  expect((await at(10, 'it'))![2]).toBeLessThan(42)
  expect(v.errors).toEqual([])
})

test('while it is typed: the tab goes to the next line when text comes after it, and back when that is taken away', async () => {
  const v = await open(box(10, 0, para('ab\tcd\tef\tgh')) + box(11, 150, para('other')))
  await text(v, 10).click({ position: { x: 4, y: 6 } })
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+End')
  const one = 'ab 0,0 cd 100,0 ef 200,0 gh 300,0'
  const two = one.replace('gh', 'ghk')
  const shows = async (want: string) => {
    await v.page.waitForTimeout(150)
    expect(await words(v, 10)).toEqual([want])
  }
  await v.page.keyboard.press('Tab')
  await shows(`${one} (1)`)
  await v.page.keyboard.type('ij')
  await shows(`${one} ij 100,1 (2)`)
  // the caret goes by characters: before the tab it is behind "gh", where typed text goes on
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.type('k')
  await shows(`${two} ij 100,1 (2)`)
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('l')
  await shows(`${two} lij 100,1 (2)`)
  for (let i = 0; i < 2; i++) await v.page.keyboard.press('Delete')
  await v.page.keyboard.press('Backspace')
  await shows(`${two} (1)`)
  await v.page.keyboard.type('m')
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await shows(`${two} m 100,1 (2)`)
  const saved = strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
  expect([...saved.matchAll(/<a:t[^>]*>([^<]*)/g)].map((m) => m[1]).join('').replace(/&#9;/g, '\t')).toBe('ab\tcd\tef\tghk\tmother')
  expect(v.errors).toEqual([])
})
