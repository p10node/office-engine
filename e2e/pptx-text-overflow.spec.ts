/** The lines a shape has no room for are left out where it says so (`vertOverflow`), on a slide and on a sheet (#1749) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const E = 9525
const S = '.de-slide-frame[data-slide="1"]'
interface Box { x: number; y: number; w: number; h: number; over: string; body?: string; paras: string; rot?: number; fill?: string }
const box = (b: Box, id: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="${(b.rot ?? 0) * 60000}"><a:off x="${b.x * E}" y="${b.y * E}"/><a:ext cx="${b.w * E}" cy="${b.h * E}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${b.fill ?? ''}</p:spPr>` +
  `<p:txBody><a:bodyPr wrap="square" vertOverflow="${b.over}" ${b.body ?? ''}/><a:lstStyle/>${b.paras}</p:txBody></p:sp>`
const run = (text: string, sz = 1400, pr = '') => `<a:r><a:rPr lang="en-US" sz="${sz}"${pr}><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r>`
const para = (inner: string, pPr = '') => `<a:p>${pPr}${inner}</a:p>`
const LONG = 'Text that is longer than its box and goes on for several more lines than there is room for in it, down to the end'

async function deck(boxes: Box[], params = {}): Promise<Viewer> {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const part = 'ppt/slides/slide1.xml'
  const xml = strFromU8(z[part])
  z[part] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + `<p:grpSpPr/>${boxes.map((b, i) => box(b, i + 2)).join('')}` + xml.slice(xml.indexOf('</p:spTree>')))
  const body = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/over.pptx', name: 'over.pptx', ...params }, { setup: (v) => v.page.route('**/gen/over.pptx', (r) => r.fulfill({ body })).then(() => {}) })
  await v.page.locator(`${S} .de-txt`).first().waitFor()
  await settled(v)
  return v
}

/** the fonts are there, and the texts measured with them */
const settled = (v: Viewer) => v.page.evaluate(() => document.fonts.ready.then(() => new Promise<void>((r) => setTimeout(r, 200))))

/** the lines seen of each text box, a … that is drawn as one, and what is in the page of it */
const seen = (v: Viewer, sel = `${S} .de-el > .de-txt`) =>
  v.page.locator(sel).evaluateAll((els) =>
    els.map((el) => {
      const turned: [HTMLElement, string][] = []
      for (let e: HTMLElement | null = el as HTMLElement; e; e = e.parentElement) if (e.style.transform.includes('rotate')) (turned.push([e, e.style.transform]), (e.style.transform = 'none'))
      const rows: { y: number; text: string }[] = []
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT)
      const range = document.createRange()
      const put = (r: DOMRect, text: string) => {
        if (!r.height) return
        const y = r.bottom - 0.185 * r.height
        const row = rows.at(-1)
        if (row && Math.abs(row.y - y) < r.height * 0.3) row.text += text
        else rows.push({ y, text })
      }
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        if (n.nodeType === 1) {
          if ((n as Element).className === 'de-dots') put((n as Element).getBoundingClientRect(), '…')
          continue
        }
        for (let i = 0; i < n.textContent!.length; i++) (range.setStart(n, i), range.setEnd(n, i + 1), put(range.getBoundingClientRect(), n.textContent![i]))
      }
      for (const [e, t] of turned) e.style.transform = t
      return { lines: rows.map((r) => r.text.replace(/\u200b/g, '').trimEnd()), all: el.textContent! }
    }),
  )
/** three of a box side by side: `overflow`, `clip`, `ellipsis` */
const three = (b: Omit<Box, 'over' | 'x'>): Box[] => ['overflow', 'clip', 'ellipsis'].map((over, i) => ({ ...b, over, x: 10 + i * 310 }))

test('clip and ellipsis on a slide; all of the text while it is edited', async () => {
  const v = await deck(three({ y: 20, w: 300, h: 120, paras: para(run(LONG, 2200)) }), { editable: true, onSave: true })
  const whole = ['Text that is longer', 'than its box and goes', 'on for several more', 'lines than there is', 'room for in it, down', 'to the end']
  const now = async () => (await seen(v)).map((x) => x.lines)
  expect(await now()).toEqual([whole, whole.slice(0, 3), [...whole.slice(0, 2), 'on for several…']])
  // (what is not shown is in the page: a copy of the text takes it)
  expect((await seen(v)).map((x) => x.all)).toEqual([LONG, LONG, LONG])
  await v.page.locator(`${S} [data-sid="4"]`).first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  expect((await seen(v))[2].lines).toEqual(whole)
  for (let i = 0; i < 6; i++) await v.page.keyboard.press('ArrowUp')
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
  await v.page.keyboard.type('And ')
  await v.page.keyboard.press('Escape')
  // (the text as it was is shown for a moment, until the edit is written)
  await v.page.waitForFunction((s) => !document.querySelector('.de-txt-edit') && document.querySelector(s)!.textContent!.startsWith('And '), `${S} [data-sid="4"] .de-txt`)
  const typed = (await now())[2]
  expect(typed).toHaveLength(3)
  expect(typed.join(' ')).toMatch(/^And Text that is longer than its box .*\w…$/)
  const xml = strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))['ppt/slides/slide1.xml'])
  expect(xml.match(/vertOverflow="\w+"/g)).toEqual(['vertOverflow="overflow"', 'vertOverflow="clip"', 'vertOverflow="ellipsis"'])
  expect(xml).toContain('down to the end')
  expect(v.errors).toEqual([])
})

test('tabs stay at their stops, and a slanted shadow has the lines of its text', async () => {
  const tabs = [...'abcdefghijklmn'].join('\t')
  const one = '<a:pPr><a:tabLst><a:tab pos="914400" algn="l"/></a:tabLst></a:pPr>'
  const stopped = [...three({ y: 260, w: 150, h: 62, paras: para(run('one\ttwo\tthree\tfour\tfive\tsix'), one) }), ...three({ y: 400, w: 150, h: 62, body: 'numCol="2" spcCol="91440"', paras: para(run(tabs)) }), ...three({ y: 480, w: 150, h: 34, body: 'numCol="2" spcCol="91440"', paras: para(run('one two three four five six seven eight nine ten')) })]
  const shadow = `<a:noFill/><a:effectLst><a:outerShdw dist="0" sy="60000" kx="800000" algn="bl"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>`
  const v = await deck([...three({ y: 10, w: 220, h: 60, paras: para(run(tabs)) }), ...three({ y: 120, w: 220, h: 60, paras: para(run(LONG)), fill: shadow }), ...stopped])
  const [whole, clip, dots] = (await seen(v)).map((x) => x.lines)
  expect(whole.slice(0, 2)).toEqual(['a\tb\tc\td', 'e\tf\tg\th'])
  expect(clip).toEqual(whole.slice(0, 2))
  expect(dots).toEqual([whole[0], 'e\tf\tg\th…'])
  const stops = await v.page.locator(`${S} .de-el > .de-txt`).evaluateAll((els) =>
    els.slice(0, 3).map((el) => Array.from(el.querySelectorAll('.de-tabchar'), (t) => t.getBoundingClientRect()).filter((r) => r.height).slice(0, 4).map((r) => Math.round(r.right - el.getBoundingClientRect().left))),
  )
  expect(stops[1]).toEqual(stops[0])
  expect(stops[2]).toEqual(stops[0])
  // (a stop of its own; and in columns nothing stands beside the box)
  const [all, cut, end] = (await seen(v)).slice(6, 9).map((x) => x.lines)
  expect(all.length).toBeGreaterThan(2)
  expect(cut).toEqual(all.slice(0, 2))
  expect(end).toHaveLength(2)
  const beside = await v.page.locator(`${S} .de-el > .de-txt`).evaluateAll((els) =>
    els.slice(9, 15).map((el) => Math.max(...Array.from(el.querySelectorAll('[data-r]'), (r) => [...r.getClientRects()].map((c) => c.right)).flat()) - el.getBoundingClientRect().right),
  )
  expect(Math.max(...beside)).toBeLessThan(1)
  // (columns of one line each: the second one stands as high as the first)
  expect((await seen(v)).slice(13, 15).map((x) => x.lines)).toEqual([['one two'], ['one two…']])
  const text = (await seen(v)).slice(3, 6).map((x) => x.lines.length)
  expect(text[0]).toBeGreaterThan(2)
  expect(text.slice(1)).toEqual([2, 2])
  expect(await v.page.locator(`${S} .de-cast .de-txt`).evaluateAll((els) => els.map((e) => Array.from(e.querySelectorAll<HTMLElement>('[data-c] > span, .de-dots')).map((x) => (x.className ? '…' : x.style.display)).join()))).toEqual(['', 'none', '…,none'])
  expect(v.errors).toEqual([])
})

test('a slide of many such boxes is measured with one range: each that is made slows down every change of the page after it', async () => {
  const boxes = three({ y: 5, w: 120, h: 40, paras: para(run(LONG).repeat(3)) })
  const v = await deck(Array.from({ length: 20 }, (_, i) => boxes.map((b) => ({ ...b, y: 5 + i * 30 }))).flat())
  const count = () => v.page.evaluate(() => (window as unknown as { __ranges: number }).__ranges)
  await v.page.evaluate(() => {
    const make = Document.prototype.createRange
    const w = window as unknown as { __ranges: number }
    w.__ranges = 0
    Document.prototype.createRange = function () {
      w.__ranges++
      return make.call(this)
    }
    // (all of them are measured again)
    document.fonts.dispatchEvent(new Event('loadingdone'))
  })
  await settled(v)
  expect(await count()).toBeLessThan(5)
  expect((await seen(v))[1].lines).toHaveLength(1)
  expect(v.errors).toEqual([])
})

test('a click on a text with lines left out edits it at the letter clicked, wherever all of it stands then', async () => {
  for (const anchor of ['t', 'ctr', 'b']) {
    const v = await deck([{ x: 10, y: 200, w: 300, h: 120, over: 'clip', body: `anchor="${anchor}"`, paras: para(run(LONG, 2200)) }], { editable: true, onSave: true })
    // (in the last line that is shown: "on for several more")
    const at = await v.page.locator(`${S} [data-sid="2"] .de-txt [data-r]`).first().evaluate((el) => {
      const text = el.querySelector('span')?.previousSibling ?? el.firstChild!
      const range = document.createRange()
      const i = text.textContent!.indexOf('several') + 3
      range.setStart(text, i)
      range.setEnd(text, i + 1)
      const r = range.getBoundingClientRect()
      return { x: r.left + 1, y: r.top + r.height / 2 }
    })
    await v.page.mouse.click(at.x, at.y)
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type('#')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('#'))
    expect(await v.page.locator('.de-txt-edit').innerText(), anchor).toContain('sev#eral')
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})

test('lines further apart, stacked and turned text, columns and text from right to left are cut where a PDF cuts them', async () => {
  const space = '<a:pPr><a:lnSpc><a:spcPct val="200000"/></a:lnSpc></a:pPr>'
  const ten = para(run('aaaa bbbb cccc dddd eeee ffff gggg hhhh iiii jjjj'))
  const v = await deck([
    // (the second line ends 9 px below: more than a quarter of its text, though not of all that it is higher)
    ...three({ y: 10, w: 120, h: 83, paras: para(run('aaaa bbbb cccc dddd eeee ffff'), space) }),
    ...three({ y: 110, w: 70, h: 100, body: 'vert="wordArtVert"', paras: para(run('ab cd ef gh ij')) }),
    ...three({ y: 220, w: 62, h: 100, body: 'vert="vert270"', paras: ten }),
    // (a paragraph begins on the last line of the first column: left to itself a browser puts no line there alone)
    ...three({ y: 330, w: 220, h: 78, body: 'numCol="2" spcCol="91440"', paras: para(run('aaaa bbbb cccc dddd')) + ten }),
    ...three({ y: 420, w: 120, h: 56, paras: para(run('aaaa bbbb cccc dddd eeee ffff'), '<a:pPr algn="l" rtl="1"/>') }),
  ])
  const shown = await v.page.locator(`${S} .de-el > .de-txt`).evaluateAll((els) =>
    els.map((el) => {
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT)
      let text = ''
      for (let n = walk.nextNode(); n; n = walk.nextNode()) text += n.nodeType === 3 ? (n.parentElement!.getClientRects().length ? n.textContent : '') : (n as Element).className === 'de-dots' ? '…' : ''
      return text.trim()
    }),
  )
  const cut = Array.from({ length: shown.length / 3 }, (_, i) => shown.slice(i * 3 + 1, i * 3 + 3))
  expect(cut).toEqual([
    ['aaaa bbbb', 'aaaa…'],
    ['ab cd', 'ab cd…'],
    ['aaaa bbbb cccc dddd', 'aaaa bbbb cccc…'],
    ['aaaa bbbb cccc ddddaaaa bbbb cccc dddd eeee ffff gggg hhhh', 'aaaa bbbb cccc ddddaaaa bbbb cccc dddd eeee ffff gggg…'],
    ['aaaa bbbb cccc dddd', 'aaaa bbbb cccc…'],
  ])
  expect(v.errors).toEqual([])
})

test('at random: the lines of the whole text, as many as have room', async () => {
  let seed = Number(process.env.OE_SEED ?? 11)
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const word = () => 'abcdefghijkl'.slice(rnd(6), 7 + rnd(6))
  const sizes = [1200, 1400, 1800]
  for (let round = 0; round < Number(process.env.OE_ROUNDS ?? 3); round++) {
    const made = Array.from({ length: 8 }, (_, i) => {
      const sz = sizes[rnd(3)]
      const pPr = `<a:pPr algn="${['l', 'ctr', 'r', 'just'][rnd(4)]}"/>`
      const paras = Array.from({ length: 1 + rnd(3) }, () => para(Array.from({ length: 1 + rnd(3) }, () => run(Array.from({ length: 1 + rnd(6) }, word).join(' ') + ' ', sz, rnd(2) ? ' b="1"' : '')).join(''), pPr)).join('')
      const h = 30 + rnd(70)
      return { sz, h, boxes: three({ y: 5 + i * 66, w: 120 + rnd(180), h, rot: rnd(3) ? 0 : rnd(360), body: `anchor="${['t', 'ctr', 'b'][rnd(3)]}"`, paras }) }
    })
    const v = await deck(made.flatMap((m) => m.boxes))
    const all = await seen(v)
    made.forEach(({ sz, h }, i) => {
      const [whole, clip, dots] = all.slice(i * 3, i * 3 + 3).map((x) => x.lines)
      const line = ((sz / 100) * 1.2 * 96) / 72
      const lines = (h - 9.6) / line + 0.25
      // (a browser puts a line up to a pixel from its place: too near to say)
      if (Math.abs(lines - Math.round(lines)) * line < 1.5) return
      const n = Math.max(1, Math.floor(lines))
      expect(clip).toEqual(whole.slice(0, n))
      if (whole.length <= n) return void expect(dots).toEqual(whole)
      expect(dots).toHaveLength(n)
      expect(dots.slice(0, -1)).toEqual(whole.slice(0, n - 1))
      expect(dots[n - 1].endsWith('…')).toBe(true)
      const said = dots[n - 1].slice(0, -1)
      expect(whole[n - 1].startsWith(said)).toBe(true)
      if (whole[n - 1].includes(' ')) expect(['', ' ']).toContain(whole[n - 1].charAt(said.length))
    })
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})

test('a text box on a sheet, which Excel writes with clip', async () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const xml = (s: string) => strToU8(`<?xml version="1.0" encoding="UTF-8"?>${s}`)
  const rels = (type: string, target: string) => xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/${type}" Target="${target}"/></Relationships>`)
  const at = (tag: string, c: number, r: number) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
  const text = (id: number, col: number, over: string) =>
    `<xdr:twoCellAnchor>${at('from', col, 1)}${at('to', col + 3, 4)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="T${id}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    `<xdr:txBody><a:bodyPr wrap="square" vertOverflow="${over}"/><a:lstStyle/>${para(run(LONG, 1100))}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`
  const type = (part: string, kind: string) => `<Override PartName="/xl/${part}" ContentType="application/vnd.openxmlformats-officedocument.${kind}+xml"/>`
  const body = Buffer.from(
    zipSync({
      '[Content_Types].xml': xml(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${type('workbook.xml', 'spreadsheetml.sheet.main')}${type('worksheets/sheet1.xml', 'spreadsheetml.worksheet')}${type('drawings/drawing1.xml', 'drawing')}</Types>`),
      '_rels/.rels': rels('officeDocument', 'xl/workbook.xml'),
      'xl/workbook.xml': xml(`<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      'xl/_rels/workbook.xml.rels': rels('worksheet', 'worksheets/sheet1.xml'),
      'xl/worksheets/sheet1.xml': xml(`<worksheet xmlns="${M}" xmlns:r="${R}"><sheetData/><drawing r:id="rId1"/></worksheet>`),
      'xl/worksheets/_rels/sheet1.xml.rels': rels('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/drawing1.xml': xml(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${['overflow', 'clip', 'ellipsis'].map((o, i) => text(i + 2, i * 4, o)).join('')}</xdr:wsDr>`),
    }),
  )
  const v = await viewer({ src: 'gen/over.xlsx' }, { setup: (v) => v.page.route('**/gen/over.xlsx', (r) => r.fulfill({ body })).then(() => {}) })
  await v.ready('xlsx')
  await v.page.locator('.de-xl-shapes .de-txt').nth(2).waitFor()
  await settled(v)
  const [whole, clip, dots] = (await seen(v, '.de-xl-shapes .de-txt')).map((x) => x.lines)
  expect(whole.length).toBeGreaterThan(3)
  expect(clip).toEqual(whole.slice(0, 3))
  expect(dots).toHaveLength(3)
  expect(dots[2]).toMatch(/\w…$/)
  expect(v.errors).toEqual([])
})
