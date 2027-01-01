/**
 * The marks of lists on a slide: the lines keep their distance however large a mark is (#1659), a mark stands at the start
 * of its indent however the text is aligned (#1787), and a number looks as its text (#1783); the same while it is edited.
 * The mouse is on the text a mark reaches over. A mark stands on the line of its first word, however long that is
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const RED = '<a:buClr><a:srgbClr val="FF0000"/></a:buClr>'
const DOT = '<a:buFont typeface="Arial"/><a:buChar char="•"/>'
const NUM = '<a:buAutoNum type="arabicPeriod"/>'
const size = (pct: number) => `<a:buSzPct val="${pct * 1000}"/>`
/** a box, 300 px wide, with a list whose marks are red and hang 60 px */
const box = (id: number, x: number, y: number, mark: string, { a = '', line = '', r = '', w = 300, h = 160, body = '', texts = ['one', 'two', 'three'] } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="t" ${body}/><a:lstStyle/>` +
  texts.map((t) => `<a:p><a:pPr marL="${emu(60)}" indent="${emu(-60)}" ${a}>${line}${RED}${mark}</a:pPr><a:r><a:rPr lang="en-US" sz="1800"${r}><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('') +
  '</p:txBody></p:sp>'
const open = (shapes: string, editable = true) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:cSld')) + '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/marks.pptx', editable }, { setup: (v) => v.page.route('**/gen/marks.pptx', (r) => r.fulfill({ body: file })) })
}

/** of shape `id`, px of the slide from its corner: where each paragraph's text begins and ends, its top, and the red of its mark beside it */
async function look(v: Viewer, id: number) {
  const got = await v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const b = el.getBoundingClientRect()
    const k = b.width / el.offsetWidth
    const lines = [...el.querySelectorAll('.de-txt > div')].map((p) => {
      const r = document.createRange()
      r.selectNodeContents([...p.children].find((c) => !c.matches('.de-bul'))!)
      const q = r.getBoundingClientRect()
      return { left: (q.left - b.left) / k, right: (q.right - b.left) / k, top: (q.top - b.top) / k, height: q.height / k, rtl: getComputedStyle(p).direction === 'rtl' }
    })
    return { x: b.left, y: b.top, w: b.width, h: b.height, k, lines }
  }, id)
  const up = 40
  const shot = await decodePng(new Uint8Array(await v.page.screenshot({ clip: { x: got.x, y: got.y - up, width: got.w, height: got.h + up } })))
  const s = shot.w / got.w
  const marks = got.lines.map((l) => {
    let [from, to] = [Infinity, -Infinity]
    const row = (y: number) => Math.round((y * got.k + up) * s)
    // (up to the text and not over it: where the browser smooths letters by the thirds of a pixel, as on Linux in a line
    // being edited, the left edge of a black letter is red)
    const [skip, on] = (l.rtl ? [l.left - 3, l.right + 1] : [l.left - 1, l.right + 3]).map((x) => x * got.k * s)
    for (let y = row(l.top); y < row(l.top + l.height); y++)
      for (let x = 0; x < shot.w; x++) {
        if (x > skip && x < on) continue
        const i = (y * shot.w + x) * shot.channels
        if (shot.color[i] > 150 && shot.color[i + 1] < 90 && shot.color[i + 2] < 90) (from = Math.min(from, x)), (to = Math.max(to, x + 1))
      }
    return { from: from / s / got.k, to: to / s / got.k }
  })
  return { tops: got.lines.map((l) => l.top), lines: got.lines, marks }
}
const near = (got: number[], want: number[], by = 1.5) => {
  expect(got.length).toBe(want.length)
  got.forEach((x, i) => expect(Math.abs(x - want[i]), `${got.map((n) => n.toFixed(1))} for ${want.map((n) => n.toFixed(1))}`).toBeLessThan(by))
}
/** the shape looks the same while its text is edited */
async function edited(v: Viewer, id: number, also?: () => Promise<void>) {
  const before = await look(v, id)
  await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one').click()
  await v.page.locator('.de-txt-edit').waitFor()
  const now = await look(v, id)
  near(now.tops, before.tops, 0.6)
  near(now.lines.map((l) => l.left), before.lines.map((l) => l.left), 0.6)
  near(now.marks.flatMap((m) => [m.from, m.to]), before.marks.flatMap((m) => [m.from, m.to]))
  await also?.()
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
}

test('marks of 100, 200 and 400 percent, in lines of a percentage and of points: the lines are where those without marks are', async () => {
  const points = '<a:lnSpc><a:spcPts val="2400"/></a:lnSpc>'
  const v = await open([box(10, 20, 60, '<a:buNone/>'), box(11, 340, 60, size(100) + DOT), box(12, 660, 60, size(200) + DOT), box(13, 20, 300, size(400) + DOT), box(14, 340, 300, '<a:buNone/>', { line: points }), box(15, 660, 300, size(400) + NUM, { line: points })].join(''))
  const plain = (await look(v, 10)).tops
  for (const id of [11, 12, 13]) near((await look(v, id)).tops, plain, 0.6)
  near((await look(v, 15)).tops, (await look(v, 14)).tops, 0.6)
  await edited(v, 13)
  expect(v.errors).toEqual([])
})

test('a mark keeps the whole indent before a centered, right-aligned or right-to-left text', async () => {
  const v = await open([box(10, 20, 60, DOT), box(11, 340, 60, DOT, { a: 'algn="ctr"' }), box(12, 660, 60, NUM, { a: 'algn="r"' }), box(13, 20, 300, DOT, { a: 'algn="l" rtl="1"' }), box(14, 340, 300, DOT, { a: 'algn="r" rtl="1"' })].join(''))
  const gaps = async (id: number) => {
    const { lines, marks } = await look(v, id)
    return lines.map((l, i) => (id > 12 ? marks[i].to - l.right : l.left - marks[i].from))
  }
  const [left] = await gaps(10)
  expect(left).toBeGreaterThan(50)
  // (the edge of a small dot is not sharp, and a "1" begins further in than it)
  near(await gaps(11), [left, left, left], 3)
  near(await gaps(13), [left, left, left], 3)
  near(await gaps(14), [left, left, left], 3)
  near(await gaps(12), [left, left, left], 3)
  for (const id of [11, 12, 13]) await edited(v, id)
  expect(v.errors).toEqual([])
})

test('the number of a bold, slanted, struck-through item is drawn so, also as soon as the text is made bold', async () => {
  const v = await open(box(10, 20, 60, NUM, { r: ' b="1" i="1" strike="sngStrike" spc="300"' }) + box(11, 340, 60, NUM))
  const style = (marks: string, before?: string) => v.page.evaluate(([marks, before]) => [...document.querySelectorAll(marks!)].map((e) => getComputedStyle(e, before)).map((s) => [s.fontWeight, s.fontStyle, s.letterSpacing].join(' ')), [marks, before])
  const spaced = Array(3).fill('700 italic 4px')
  expect(await style('.de-slide-frame [data-top="10"] .de-bul')).toEqual(spaced)
  expect(await style('.de-slide-frame [data-top="11"] .de-bul')).toEqual(Array(3).fill('400 normal normal'))
  // the line goes through the number and the gap behind it, up to the text
  const { marks } = await look(v, 10)
  near(marks.flatMap((m) => [m.from, m.to]), [0, 60, 0, 60, 0, 60])
  await edited(v, 10, async () => expect(await style('.de-txt-edit [data-bul]', '::before')).toEqual(spaced))
  await v.page.locator('.de-slide-frame [data-top="11"]').getByText('one').click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-txt-edit [data-bul]')].every((p) => getComputedStyle(p, '::before').fontWeight === '700'))
  expect(v.errors).toEqual([])
})

test('the mark of an item struck through by two lines has two, while it is edited too', async () => {
  const v = await open(box(10, 20, 60, NUM, { r: ' strike="dblStrike"' }) + box(11, 340, 60, NUM, { r: ' strike="sngStrike"' }))
  /** the second line of each mark, drawn as a shadow: how far below the first it is, and how thick that one is */
  const second = (marks: string, before?: string) =>
    v.page.evaluate(
      ([marks, before]) =>
        [...document.querySelectorAll(marks!)].map((e) => {
          const s = getComputedStyle(e, before)
          const by = / 0px ([\d.]+)px 0px 0px$/.exec(s.boxShadow)
          return by && Number(by[1]) > parseFloat(s.borderBlockEndWidth) && parseFloat(s.borderBlockEndWidth) >= 1
        }),
      [marks, before],
    )
  expect(await second('.de-slide-frame [data-top="10"] .de-bul')).toEqual([true, true, true])
  expect(await second('.de-slide-frame [data-top="11"] .de-bul')).toEqual([null, null, null])
  for (const [id, want] of [[10, true], [11, null]] as const) {
    await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one').click()
    await v.page.locator('.de-txt-edit').waitFor()
    expect(await second('.de-txt-edit [data-bul]', '::before')).toEqual([want, want, want])
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  }
  expect(v.errors).toEqual([])
})

/** on the page: where the mark of each item of shape `id` begins, where its text begins and ends, and its middle and 3/4 of its height */
const places = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    return [...el.querySelectorAll('.de-txt > div')].map((p) => {
      const r = document.createRange()
      r.selectNodeContents(p.lastElementChild!)
      const q = r.getBoundingClientRect()
      return { mark: p.querySelector('.de-bul')!.getBoundingClientRect().left, left: q.left, right: q.right, middle: q.top + q.height / 2, low: q.top + q.height * 0.75 }
    })
  }, id)

test('a click on a text puts the caret there, not in the item below whose large mark reaches over it', async () => {
  // (high enough for the handle in the middle of its side to be below the marks)
  const v = await open([110, 160, 300].map((n, i) => box(10 + i, 20 + 320 * i, 60, size(n) + DOT, { h: 300 })).join(''))
  // the item and how many characters into it
  const caret = () =>
    v.page.evaluate(() => {
      const s = getSelection()!
      const p = (s.focusNode instanceof Element ? s.focusNode : s.focusNode?.parentElement)?.closest('[data-pa]')
      if (!p) return ''
      const r = document.createRange()
      r.setStart(p, 0)
      r.setEnd(s.focusNode!, s.focusOffset)
      return `${p.getAttribute('data-pa')}:${r.toString().length}`
    })
  for (const id of [10, 11, 12]) {
    const at = await places(v, id)
    await v.page.mouse.click(at[0].left + 1, at[0].low)
    await v.page.locator('.de-txt-edit').waitFor()
    for (const [i, p] of at.entries())
      // (the start of the text, beside it, and its mark)
      for (const x of [p.left + 1, p.left - 5, p.mark + 4]) {
        await v.page.mouse.click(p.right + 60, at[(i + 1) % 3].low)
        await v.page.waitForTimeout(50)
        await v.page.mouse.click(x, p.low)
        await v.page.waitForTimeout(50)
        expect([id, i, x - p.left, await caret()]).toEqual([id, i, x - p.left, `${i}:0`])
      }
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  }
  expect(v.errors).toEqual([])
})

test('a slide that is only read: a drag over a line selects its text, from the text on and from the mark', async () => {
  const v = await open([100, 110, 300].map((n, i) => box(10 + i, 20 + 320 * i, 60, size(n) + (i ? DOT : NUM))).join(''), false)
  for (const id of [10, 11, 12]) {
    const [p] = await places(v, id)
    for (const x of [p.left + 1, p.left - 5, p.mark + 4]) {
      await v.page.mouse.click(p.right + 60, p.low + 300)
      await v.page.mouse.move(x, p.middle)
      await v.page.mouse.down()
      await v.page.mouse.move(p.right - 1, p.middle, { steps: 5 })
      await v.page.mouse.up()
      expect([id, x - p.left, await v.page.evaluate(() => getSelection()!.toString())]).toEqual([id, x - p.left, 'one'])
    }
  }
  expect(v.errors).toEqual([])
})

test('lines that do not wrap stay one, and no mark is broken', async () => {
  const texts = ['Extraordinary words', 'a b c d e f g h i']
  const v = await open(box(11, 340, 60, DOT, { w: 140, texts, body: 'wrap="none"' }) + box(12, 660, 60, DOT, { w: 140, texts, body: 'wrap="none" numCol="2"' }) + box(13, 20, 300, '<a:buAutoNum type="ea1ChsPeriod" startAt="23"/>', { w: 70, texts: ['a'] }))
  const lines = (id: number) =>
    v.page.evaluate((id) => {
      const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
      const box = el.getBoundingClientRect()
      const k = box.width / el.offsetWidth
      return [...el.querySelectorAll<HTMLElement>('.de-txt > div:not([data-cols]), [data-cols] > div')].map((p) => Math.round(p.offsetHeight / 28.8) + (Math.round((p.getBoundingClientRect().left - box.left) / k) ? ' moved' : ''))
    }, id)
  expect(await lines(11)).toEqual(['1', '1'])
  expect(await lines(12)).toEqual(['1', '1'])
  // (nor is a mark ever broken, however narrow its box)
  expect(await v.page.locator('.de-slide-frame [data-top="13"] .de-bul').evaluate((e) => {
    const r = document.createRange()
    r.selectNodeContents(e)
    return r.getClientRects().length
  })).toBe(1)
  expect(v.errors).toEqual([])
})

test('a first word longer than the line begins beside its mark, while it is edited too', async () => {
  const long = 'Donaudampfschifffahrtsgesellschaft'
  const texts = ['one', long, 'https://example.com/a/rather/long/address', `two ${long}`]
  const v = await open([DOT, NUM].map((mark, i) => box(10 + i, 20 + 320 * i, 60, mark, { w: 240, h: 300, texts })).join('') + box(12, 660, 60, DOT, { w: 240, h: 300, texts, a: 'algn="ctr"' }))
  /** how many lines each item takes, and how far below its top its first letters are */
  const lines = (id: number) =>
    v.page.evaluate((id) => {
      const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
      const k = el.getBoundingClientRect().width / el.offsetWidth
      return [...el.querySelectorAll<HTMLElement>('.de-txt > div')].map((p) => {
        const r = document.createRange()
        const text = document.createTreeWalker(p, NodeFilter.SHOW_TEXT, (n) => (n.parentElement!.closest('.de-bul') ? 2 : 1)).nextNode()!
        r.setStart(text, 0)
        r.setEnd(text, 1)
        return [Math.round(p.offsetHeight / 28.8), Math.round((r.getBoundingClientRect().top - p.getBoundingClientRect().top) / k / 28.8)]
      })
    }, id)
  for (const id of [10, 11, 12]) {
    const [one, word, address, two] = await lines(id)
    expect([one, word[1], address[1], two[1]]).toEqual([[1, 0], 0, 0, 0])
    expect(Math.min(word[0], address[0])).toBeGreaterThan(1)
    // (as in PowerPoint: behind "two" the long word begins a line of its own)
    expect(two[0]).toBe(word[0] + 1)
  }
  for (const id of [10, 11]) {
    const want = await lines(id)
    const more = [want[0], want[1], ...want.slice(1)]
    await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one', { exact: true }).click()
    await v.page.locator('.de-txt-edit').waitFor()
    expect([id, await lines(id)]).toEqual([id, want])
    // typed at the end of the first item, behind Enter: an item of its own, without text at first
    await v.page.keyboard.press('End')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type(long)
    await v.page.waitForFunction((t) => document.querySelectorAll('.de-txt-edit [data-bul]')[1]?.textContent === t, long)
    expect([id, await lines(id)]).toEqual([id, more])
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction((id) => document.querySelectorAll(`.de-slide-frame [data-top="${id}"] .de-bul`).length === 5, id)
    expect([id, await lines(id)]).toEqual([id, more])
  }
  expect(v.errors).toEqual([])
})
