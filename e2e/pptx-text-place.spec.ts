/** Where the ink of a text is on the slide: line spacing (#1747), stacked letters (#1657), text of a turned shape that stays upright (#1658) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
interface Opt {
  xfrm?: string
  geom?: string
  body?: string
  /** percent */
  line?: number
  sz?: number
  algn?: string
  fit?: string
}
/** a box without insets; its text is black, and nothing else is drawn */
const box = (id: number, [x, y, w, h]: number[], text: string, o: Opt = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm ${o.xfrm ?? ''}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${o.geom ?? 'rect'}"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" ${o.body ?? ''}>${o.fit ?? ''}</a:bodyPr><a:lstStyle/>${text.split('|').map((t) => `<a:p><a:pPr algn="${o.algn ?? 'l'}"><a:lnSpc><a:spcPct val="${(o.line ?? 100) * 1000}"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="${(o.sz ?? 44) * 100}" b="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`
const open = (shapes: string, editable = false) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/place.pptx', ...(editable ? { editable: true, onSave: true } : {}) }, { setup: (v) => v.page.route('**/gen/place.pptx', (r) => r.fulfill({ body: file })) })
}

/** the ink of the first slide: `runs(axis, area)` gives the bands of it along x or y in an area, px of the slide */
async function ink(v: Viewer) {
  const frame = v.page.locator('.de-slide-frame').first()
  await v.page.evaluate(() => document.fonts.ready)
  const px = await decodePng(new Uint8Array(await frame.screenshot()))
  const inner = frame.locator('.de-slide-inner')
  const [slide, f] = [(await inner.boundingBox())!, (await frame.boundingBox())!]
  const k = slide.width / (await inner.evaluate((e) => (e as HTMLElement).offsetWidth))
  const dark = (x: number, y: number) => {
    const i = (Math.round(y) * px.w + Math.round(x)) * px.channels
    return px.color[i] < 128
  }
  return (axis: 'x' | 'y', [x, y, w, h]: number[]) => {
    const [x0, y0] = [x * k + slide.x - f.x, y * k + slide.y - f.y]
    const [along, across] = axis === 'y' ? [h * k, w * k] : [w * k, h * k]
    const out: [number, number][] = []
    let from = -1
    for (let a = 0; a <= along; a++) {
      let any = false
      for (let b = 0; b < across && !any && a < along; b++) any = axis === 'y' ? dark(x0 + b, y0 + a) : dark(x0 + a, y0 + b)
      if (any && from < 0) from = a
      if (!any && from >= 0) out.push([from / k, a / k]), (from = -1)
    }
    return out
  }
}
const near = (got: number, want: number, what: string, by = 2) => expect(Math.abs(got - want), `${what}: ${got} for ${want}`).toBeLessThan(by)

test('the letters are as far from the edge of their box as in PowerPoint, with every line spacing', async () => {
  // (text of 44 pt in a box of 170 px: from its top to the feet of the letters)
  const top: [number, number][] = [[70, 37], [90, 49], [150, 79], [200, 106]]
  const at = (i: number, row: number) => [40 + i * 280, 60 + row * 260, 240, 200]
  const v = await open(top.map(([line], i) => box(10 + i, [...at(i, 0).slice(0, 3), 170], 'BUDEL', { line }) + box(20 + i, [...at(i, 1).slice(0, 3), 170], 'BUDEL', { line, body: 'anchor="b"' })).join(''))
  const of = await ink(v)
  top.forEach(([line, want], i) => {
    // (to 3.5 px: the picture has whole px, the screen puts each line on one, and at 200 % that is another on Linux than on a Mac)
    near(of('y', at(i, 0)).at(-1)![1], want, `${line} % at the top`, 3.5)
    near(of('y', at(i, 1)).at(-1)![1], 156, `${line} % at the bottom`, 3.5)
  })
  expect(v.errors).toEqual([])
})

test('stacked letters stand upright, one below the other; turned ones lie', async () => {
  const kinds = ['wordArtVert', 'wordArtVertRtl', 'vert', 'vert270']
  const at = (i: number) => [40 + i * 250, 60, 200, 400]
  const v = await open(kinds.map((k, i) => box(10 + i, at(i), 'LLL', { body: `vert="${k}"`, sz: 30 })).join(''))
  const of = await ink(v)
  const size = 40
  kinds.forEach((k, i) => {
    const [letters, [line]] = [of('y', at(i)), of('x', at(i))]
    expect(letters.length, k).toBe(3)
    const step = (letters[2][0] - letters[0][0]) / 2
    const high = letters[0][1] - letters[0][0]
    if (k.startsWith('word')) {
      near(step, size * 1.3, `${k}: from letter to letter`, 1)
      near(high, size * 0.716, `${k}: the height of a capital`)
      // (an L is less wide than high; the line starts at the side of its direction)
      expect(line[1] - line[0]).toBeLessThan(high)
      expect(line[0] < 48).toBe(k === 'wordArtVert')
    } else {
      near(step, size * 0.556, `${k}: from letter to letter`, 1)
      near(line[1] - line[0], size * 0.716, `${k}: the height of a capital`)
    }
  })
  expect(v.errors).toEqual([])
})

test('the text of a shape that says so is upright at every angle, in the middle of the shape', async () => {
  const turns = [0, 90, 180, 270]
  const at = (i: number, row: number) => [40 + i * 230, 100 + row * 260, 200, 200]
  const shapes = (row: number, upright: string) => turns.map((t, i) => box(10 + row * 10 + i, [at(i, row)[0], at(i, row)[1] + 50, 200, 100], 'LLL', { xfrm: `rot="${t * 60000}"`, body: `anchor="ctr" ${upright}`, algn: 'ctr', sz: 30 })).join('')
  const v = await open(shapes(0, 'upright="1"') + shapes(1, ''))
  const of = await ink(v)
  const still = [of('x', at(0, 0)), of('y', at(0, 0))]
  expect(still.map((r) => r.length)).toEqual([3, 1])
  turns.forEach((t, i) => {
    const got = [of('x', at(i, 0)), of('y', at(i, 0))]
    expect(got.map((r) => r.length), `${t}°`).toEqual([3, 1])
    near(got[0][0][0], still[0][0][0], `${t}°, from the left`)
    near(got[1][0][0], still[1][0][0], `${t}°, from the top`)
    // (without it the text turns with the shape)
    expect([of('x', at(i, 1)).length, of('y', at(i, 1)).length]).toEqual(t % 180 ? [1, 3] : [3, 1])
  })
  expect(v.errors).toEqual([])
})

describe('edited', () => {
  /** the rectangles of the letters of shape `id` on the page */
  const letters = (v: Viewer, id: number) =>
    v.page.evaluate((id) => {
      const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"] .de-txt`)!
      const out: { c: string; x: number; y: number; w: number; h: number }[] = []
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode())
        for (let i = 0; i < n.textContent!.length; i++) {
          const range = document.createRange()
          range.setStart(n, i)
          range.setEnd(n, i + 1)
          const r = range.getBoundingClientRect()
          out.push({ c: n.textContent![i], x: r.x, y: r.y, w: r.width, h: r.height })
        }
      return out
    }, id)

  for (const [name, o] of [
    ['stacked', { body: 'vert="wordArtVert"', sz: 30 }],
    ['upright in a shape on its side', { xfrm: 'rot="5400000"', body: 'upright="1" anchor="ctr"', sz: 30, algn: 'ctr' }],
    ['with lines at 80 %', { line: 80 }],
  ] as [string, Opt][])
    test(`${name}: the text stays where it is, a click puts the caret between two letters, an input method writes there`, async () => {
      const v = await open(box(10, [300, 100, 200, 300], 'ABCD', o), true)
      const shown = await letters(v, 10)
      expect(shown.map((l) => l.c).join('')).toBe('ABCD')
      const c = shown[2]
      // (just inside the side of C that is next to B)
      const down = shown[1].y < c.y - 5
      await v.page.mouse.click(c.x + (down ? c.w / 2 : 3), c.y + (down ? 3 : c.h / 2))
      await v.page.locator('.de-txt-edit').waitFor()
      const now = await letters(v, 10)
      now.forEach((l, i) => {
        near(l.x, shown[i].x, `${l.c} across`, 1)
        near(l.y, shown[i].y, `${l.c} down`, 1)
      })
      await v.page.keyboard.type('x')
      const cdp = await v.page.context().newCDPSession(v.page)
      await cdp.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 })
      await cdp.send('Input.insertText', { text: '日' })
      await v.page.keyboard.press('Escape')
      await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
      await v.page.locator('.de-slide-frame [data-top="10"]').getByText('ABx日CD').waitFor()
      const { engine } = await openFile((await v.save()).bytes)
      const slide = (await engine.call('pptx.slide', [0])) as { els: { top?: number; text?: { vert?: string; upright?: boolean; paras: { runs: { text: string }[] }[] } }[] }
      const text = slide.els.find((e) => e.top === 10)!.text!
      expect(text.paras.map((p) => p.runs.map((r) => r.text).join(''))).toEqual(['ABx日CD'])
      expect([text.vert, text.upright]).toEqual([o.body?.includes('vert=') ? 'wordArtVert' : undefined, o.body?.includes('upright') ? true : undefined])
      expect(v.errors).toEqual([])
    })

  test('a text at 80 % that is typed longer than its box is shrunk by what it takes, and stays in it', async () => {
    const v = await open(box(10, [300, 100, 400, 130], 'one|two', { line: 80, sz: 40, fit: '<a:normAutofit/>' }), true)
    await v.page.locator('.de-slide-frame [data-top="10"]').getByText('two').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('End')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('sea')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
    const { engine } = await openFile((await v.save()).bytes)
    const slide = (await engine.call('pptx.slide', [0])) as { els: { top?: number; text?: { fontScale?: number; lnReduce?: number } }[] }
    const text = slide.els.find((e) => e.top === 10)!.text!
    expect((text.fontScale ?? 1) * (1 - (text.lnReduce ?? 0))).toBeLessThan(0.95)
    // (nothing selected: the frame of a selected shape is ink too)
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(200)
    const at = (await ink(v))('y', [300, 60, 400, 260])
    expect(at.length).toBe(3)
    expect(at[2][1]).toBeLessThan(40 + 130)
    expect(v.errors).toEqual([])
  })
})
