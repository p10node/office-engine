/** Distributed text of a slide (`algn="dist"`): every line fills the width of its box, letter by letter (#1748) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { buildFont } from '../test/font-tables'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const E = 9525
const S = '.de-slide-frame[data-slide="1"]'
const box = (id: number, y: number, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${20 * E}" y="${y * E}"/><a:ext cx="${400 * E}" cy="${100 * E}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0"/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const para = (algn: string, text: string, more = '', mark = '') => `<a:p><a:pPr algn="${algn}"${more}>${mark}</a:pPr><a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`

async function deck(boxes: string, params = {}, more?: (page: Viewer['page']) => Promise<void>): Promise<Viewer> {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const part = 'ppt/slides/slide1.xml'
  const xml = strFromU8(z[part])
  z[part] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + boxes + xml.slice(xml.indexOf('</p:spTree>')))
  const body = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/dist.pptx', name: 'dist.pptx', ...params }, { setup: async (v) => (await more?.(v.page), v.page.route('**/gen/dist.pptx', (r) => r.fulfill({ body }))) })
  await v.page.locator(`${S} .de-txt`).first().waitFor()
  if (!more) await v.page.evaluate(() => document.fonts.ready)
  return v
}

/** of each line of each paragraph: where its first letter begins and its last one ends, in px of the slide from the left of the box, and the gaps between its letters */
const lines = (v: Viewer) =>
  v.page.locator(`${S} .de-txt > div`).evaluateAll((paras) =>
    paras.map((p) => {
      const box = p.parentElement!.getBoundingClientRect()
      const k = box.width / 400
      const rows: { l: number; r: number; gaps: number[]; y: number }[] = []
      const range = document.createRange()
      const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        if (n.parentElement!.closest('.de-bul')) continue
        for (let i = 0; i < n.textContent!.length; i++) {
          if (!n.textContent![i].trim() || n.textContent![i] === '\u200b') continue
          range.setStart(n, i), range.setEnd(n, i + 1)
          const b = range.getBoundingClientRect()
          if (!b.width) continue
          const [l, r] = [(b.left - box.left) / k, (b.right - box.left) / k]
          const row = rows.at(-1)
          if (row && Math.abs(row.y - b.top) < b.height / 2) row.gaps.push(l - row.r), (row.r = r)
          else rows.push({ l, r, gaps: [], y: b.top })
        }
      }
      return rows.map((row) => [Math.round(row.l), Math.round(row.r)])
    }),
  )

test('each line fills the width, beside a mark too; justified text stays', async () => {
  const mark = ' marL="285750" indent="-285750"'
  const v = await deck(
    box(2, 10, para('dist', 'Annual report') + para('dist', 'North and south regions of the company, first half of the year')) +
      box(3, 130, para('dist', 'Annual report', mark, '<a:buChar char="•"/>') + para('dist', 'Report', mark, '<a:buAutoNum type="arabicPeriod"/>')) +
      box(4, 250, para('just', 'Annual report') + para('thaiDist', 'Annual report')),
  )
  const [one, two, dot, num, just, thai] = await lines(v)
  expect([one, two, dot, num]).toEqual([[[0, 400]], [[0, 400], [0, 400]], [[30, 400]], [[30, 400]]])
  expect(just[0][1]).toBeLessThan(200)
  expect(thai).toEqual(just)
  // (a number is not spread over its place)
  expect(await v.page.locator(`${S} .de-bul`).last().evaluate((b) => { const r = document.createRange(); r.selectNodeContents(b); return r.getBoundingClientRect().width / b.getBoundingClientRect().width })).toBeLessThan(0.8)
  // (the letter stands where the text begins: a browser puts a gap behind a mark in the line, inside the letter's own place)
  const at = (await v.page.locator(`${S} .de-bul`).first().boundingBox())!
  const k = (await v.page.locator(`${S} .de-txt`).first().boundingBox())!.width / 400
  const shot = await decodePng(new Uint8Array(await v.page.screenshot({ clip: { x: at.x + 28 * k, y: at.y, width: 22 * k, height: at.height } })))
  const inked = Array.from({ length: shot.w }, (_, x) => Array.from({ length: shot.h }, (_, y) => shot.color[(y * shot.w + x) * shot.channels] < 128).some(Boolean))
  expect(inked.indexOf(true) / inked.length).toBeLessThan(0.4)
  expect(v.errors).toEqual([])
})

test('the mark stands on the line, and takes no room but its own', async () => {
  const run = (text: string, sz: number, more = '') => `<a:r><a:rPr lang="en-US" sz="${sz}"${more}><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r>`
  const list = (algn: string, more: string, mark: string, runs: string) => `<a:p><a:pPr algn="${algn}"${more}>${mark}</a:pPr>${runs}</a:p>`
  const hang = ' marL="285750" indent="-285750"'
  const number = '<a:buAutoNum type="arabicPeriod"/>'
  const large = '<a:buSzPct val="200000"/><a:buChar char="–"/>'
  const cases = (algn: string) => [
    // (larger text further on, raised text first, a mark larger than its text: with a hanging indent and without one)
    list(algn, hang, number, run('A ', 1200) + run('large word', 3200)),
    list(algn, hang, number, run('Raised', 1800, ' baseline="30000"') + run(' and not', 1800)),
    list(algn, hang, large, run('North and south regions of the company, first half of the year', 1800)),
    list(algn, ' marL="457200"', large, run('North and south regions of the company, first half of the year', 1800)),
    // (a number that looks as its text does, bold and struck, in an indent to the right; a mark much larger than its lines are high)
    list(algn, ' marL="285750" indent="285750"', number, run('Struck ', 1800, ' b="1" spc="600" strike="sngStrike"') + run('and the rest of it, first half of the year', 1800)),
    list(algn, '', '<a:lnSpc><a:spcPct val="80000"/></a:lnSpc><a:buSzPts val="3600"/><a:buAutoNum type="romanUcPeriod" startAt="8"/>', run('Annual report of the company, first half of the year', 1200)),
  ]
  const boxes = (from: number, algn: string) => cases(algn).map((c, i) => box(from + i, 10 + i * 110, c).replace(`<a:off x="${20 * E}"`, `<a:off x="${(algn === 'l' ? 440 : 20) * E}"`)).join('')
  const v = await deck(boxes(2, 'dist') + boxes(12, 'l'), { editable: true })
  const all = await v.page.locator(`${S} .de-txt > div`).evaluateAll((paras) =>
    paras.map((p) => {
      const from = p.parentElement!.getBoundingClientRect()
      const k = from.width / 400
      const rects = (el: Node) => { const r = document.createRange(); r.selectNodeContents(el); return Array.from(r.getClientRects(), (b) => [(b.left - from.left) / k, (b.top - from.top) / k]) }
      const bul = p.querySelector('.de-bul')!
      const mark = document.createTreeWalker(bul, NodeFilter.SHOW_TEXT).nextNode()!
      const text = [...p.querySelectorAll('[data-r]')].flatMap(rects)
      return [...rects(mark), ...text, [p.getBoundingClientRect().height / k, 0]]
    }),
  )
  for (let i = 0; i < 6; i++) {
    const [dist, left] = [all[i], all[6 + i]]
    expect(dist.length).toBe(left.length)
    dist.forEach(([x, y], j) => {
      expect(Math.abs(y - left[j][1]), `${i}.${j} down`).toBeLessThan(1.5)
      // (what stands behind other text of its line is spread)
      if (j < 2 || y - dist[j - 1][1] > 20) expect(Math.abs(x - left[j][0]), `${i}.${j} across`).toBeLessThan(1.5)
    })
  }
  // while it is edited nothing moves, nor the mark (looked at beside the handle in the middle of the frame)
  const frame = v.page.locator(`${S} [data-top="2"]`)
  const clip = (await frame.boundingBox())!
  const ink = async () => {
    const shot = await decodePng(new Uint8Array(await v.page.screenshot({ clip: { ...clip, x: clip.x + 6, y: clip.y + 4, width: 22, height: clip.height - 8 } })))
    const rows = Array.from({ length: shot.h }, (_, y) => Array.from({ length: shot.w }, (_, x) => shot.color[(y * shot.w + x) * shot.channels] < 128).some(Boolean))
    return [rows.indexOf(true), rows.lastIndexOf(true)]
  }
  const was = await ink()
  await frame.getByText('large word').click()
  await v.page.locator('.de-txt-edit').waitFor()
  const now = await ink()
  expect(was[0]).toBeGreaterThan(0)
  was.forEach((y, i) => expect(Math.abs(y - now[i]), `${was} ${now}`).toBeLessThan(2))
  await v.page.keyboard.press('Home')
  await v.page.keyboard.type('x')
  await frame.getByText('xA').waitFor()
  expect(v.errors).toEqual([])
})

test('the room of a mark is that of its font, also when this comes late', async () => {
  const font = buildFont({ family: 'Late Test', advances: [500, 2500], chars: [[0x31, 1]] })
  const mark = '<a:buFont typeface="Late Test"/><a:buChar char="1"/>'
  let send = () => {}
  const asked = new Promise<void>((ok) => (send = ok))
  const v = await deck(box(2, 10, para('dist', 'Report', '', mark)) + box(3, 130, para('l', 'Report', '', mark)), {}, async (page) => {
    await page.route('**/gen/late.ttf', async (r) => (await asked, r.fulfill({ body: Buffer.from(font), contentType: 'font/ttf' })))
    await page.addInitScript(() => document.addEventListener('DOMContentLoaded', () => (document.head.appendChild(document.createElement('style')).textContent = '@font-face { font-family: "Late Test"; src: url(gen/late.ttf); }')))
  })
  const starts = async () => (await lines(v)).map((p) => p[0][0])
  const before = await starts()
  send()
  await v.page.waitForFunction(() => [...document.fonts].some((f) => f.family.includes('Late Test') && f.status === 'loaded'))
  await v.page.waitForTimeout(300)
  const [dist, left] = await starts()
  // (as wide as two and a half letters are high)
  expect(left - before[1]).toBeGreaterThan(30)
  expect(Math.abs(dist - left)).toBeLessThan(2)
  expect(v.errors).toEqual([])
})
