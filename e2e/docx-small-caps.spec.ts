/** Small caps and All caps on screen: every character where the PDF has it, and typed in as before (#1733) */
import { expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { capitals } from '../src/core/docx/capitals'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from '../test/docx-builder'
import { buildFont } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser({ args: ['--font-render-hinting=none'] })

const CHARS = [...Array.from({ length: 95 }, (_, i) => 0x20 + i), ...[...'\u00a0ßŉǰéÉ'].map((c) => c.charCodeAt(0))]
const FONT = buildFont({ family: 'Caps Test', advances: [500, ...CHARS.map((c) => (c === 32 || c === 0xa0 ? 250 : 380 + ((c * 67) % 290)))], chars: CHARS.map((c, i) => [c, i + 1]), hhea: [930, -240, 90], win: [930, 240], typo: [930, -240, 90] })
const WORDS = 'the of a Water average, Treaty voyage office groß file 12 final. Define report answer Latter yellow tone NATO area'.split(' ')
const words = (n: number, from = 0) => Array.from({ length: n }, (_, i) => WORDS[(from * 7 + i * 5) % WORDS.length]).join(' ')
const SMALL = '<w:smallCaps/>'
const r = (t: string, rPr = SMALL) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`
const plain = p(r('The next paragraph', ''))

const BODIES: Record<string, string> = {
  'small caps over several lines': p(r(words(60))) + plain,
  'all caps over several lines': p(r(words(60), '<w:caps/>')) + plain,
  'of other sizes and looks': p(r(words(20), `${SMALL}<w:sz w:val="22"/>`)) + p(r(words(20), `${SMALL}<w:b/><w:i/><w:sz w:val="28"/>`)) + p(r(words(9), `${SMALL}<w:spacing w:val="30"/><w:u w:val="single"/>`)) + plain,
  'justified and centered': p(r(words(40)), '<w:jc w:val="both"/>') + p(r(words(30)), '<w:jc w:val="center"/>') + plain,
  'lines of an exact height': p(r(words(40)), '<w:spacing w:line="300" w:lineRule="exact"/>') + plain,
  'lines of at least a height': p(r(words(40)), '<w:spacing w:line="260" w:lineRule="atLeast"/>') + plain,
  'one word a line, without a capital': p(r('small')) + p(r('some words')) + p(r('ß')) + plain,
  'cut by the page end': p(r(words(900))) + plain,
  'runs, tabs, raised text': p(r('One two') + r(' ') + r('three') + '<w:r><w:tab/></w:r>' + r('after a tab') + r('2nd up', `${SMALL}<w:vertAlign w:val="superscript"/>`) + r(' normal text ', '') + r('ŉ and ǰ')) + plain,
}

const file = (body: string) => bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Caps Test" w:hAnsi="Caps Test" w:cs="Caps Test"/><w:sz w:val="24"/>', sectPr: '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>' })
const open = async (blob: Blob, opts: Record<string, unknown> = {}) => {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/caps.docx', name: 'caps.docx', editable: true, onSave: true, fonts: JSON.stringify([{ family: 'Caps Test', src: 'gen/caps.ttf' }]), ...opts } as never, {
    viewport: { width: 1100, height: 1400 },
    setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })),
  })
  await v.page.locator('.de-page [data-pa]').first().waitFor()
  await v.page.waitForTimeout(400)
  return v
}

interface Char {
  ch: string
  x: number
}
/** the characters of the PDF's page in the order of the text, and where the last line stands */
async function printed(blob: Blob): Promise<{ chars: Char[]; last: number }> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const [page] = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Caps Test', src: FONT }]), part: async () => null })
  type Text = Extract<DrawItem, { t: 'text' }>
  const texts = page.items.filter((i): i is Text => i.t === 'text')
  const chars = texts.flatMap((t) => {
    let x = t.x
    return t.clusters!.map((c, i) => {
      const at = x
      x += t.advances![i]
      return { ch: t.text[c], x: at }
    })
  })
  return { chars: chars.filter((c) => c.ch.trim()), last: texts.at(-1)!.y - texts[0].y }
}
/** the same on screen (characters as they are typed) */
const shown = (v: Viewer): Promise<{ chars: Char[]; tops: number[] }> =>
  v.page.evaluate(() => {
    const page = document.querySelector('.de-pages .de-page-inner') as HTMLElement
    const from = page.getBoundingClientRect()
    const z = from.width / page.offsetWidth || 1
    const chars: { ch: string; x: number }[] = []
    const range = document.createRange()
    const walk = document.createTreeWalker(page.querySelector('.de-page-body')!, NodeFilter.SHOW_TEXT)
    for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null)
      for (let i = 0; i < n.length; i++) {
        if (!/[^\s\u200b]/.test(n.data[i])) continue
        range.setStart(n, i)
        range.setEnd(n, i + 1)
        chars.push({ ch: n.data[i], x: (range.getClientRects()[0].left - from.left) / z })
      }
    return { chars, tops: [...page.querySelectorAll('.de-page-body [data-pa]')].map((e) => (e.getBoundingClientRect().top - from.top) / z) }
  })

for (const [name, body] of Object.entries(BODIES))
  test(name, async () => {
    const blob = await file(body)
    const [pdf, v] = [await printed(blob), await open(blob)]
    const screen = await shown(v)
    expect(screen.chars.map((c) => capitals(c.ch)).join('')).toBe(pdf.chars.map((c) => capitals(c.ch)).join(''))
    expect(screen.chars.map((c, i) => [i, c.ch, c.x - pdf.chars[i].x]).filter(([, , d]) => Math.abs(d as number) > 1)).toEqual([])
    // (as high as in the PDF: from the first line to the paragraph after them)
    const first = name === 'lines of an exact height' ? 20 : 0
    if (name !== 'cut by the page end') expect(Math.abs(screen.tops.at(-1)! - screen.tops[0] - pdf.last) < 2.5 + first).toBe(true)
    expect(v.errors).toEqual([])
    await v.page.close()
  }, 60_000)

test('the caret stops once at each character, and what is typed there comes in at it', async () => {
  const v = await open(await file(p(r('Ab, groß Cd e')) + plain))
  const at = () => v.page.evaluate(() => { const s = getSelection()!; const q = document.createRange(); q.selectNodeContents(document.querySelector('.de-page-body [data-pa="0"]')!); q.setEnd(s.focusNode!, s.focusOffset); return q.toString().replace(/\u200b/g, '').length })
  await v.selectText('A', 'start')
  const stops = [await at()]
  for (let i = 0; i < 13; i++) (await v.page.keyboard.press('ArrowRight'), stops.push(await at()))
  expect(stops).toEqual(Array.from({ length: 14 }, (_, i) => i))
  for (let i = 0; i < 5; i++) await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.type('ß xY')
  const text = () => v.page.evaluate(() => document.querySelector('.de-page-body [data-pa="0"]')!.textContent!.replace(/\u200b/g, ''))
  expect(await text()).toBe('Ab, großß xY Cd e')
  for (let i = 0; i < 6; i++) await v.page.keyboard.press('Backspace')
  expect(await text()).toBe('Ab, gr Cd e')
  await v.page.keyboard.press('Control+z')
  await v.page.keyboard.press('Control+z')
  expect(await text()).toBe('Ab, groß Cd e')
  await v.page.keyboard.press('Control+Shift+End')
  expect(v.errors).toEqual([])
  await v.page.close()
}, 60_000)

test('ß is drawn as one letter, in the web page of the document too', async () => {
  const v = await open(await file(p(r('groß', '<w:caps/>')) + p(r('groß')) + p(r('grob', '<w:caps/>'))))
  const look = (page: Viewer['page']) => page.evaluate(() => {
    const out: [string, number][] = []
    const walk = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT)
    for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
      const css = getComputedStyle(n.parentElement!)
      if (n.data === 'ß') out.push([css.textTransform, +(parseFloat(css.fontSize)).toFixed(1)])
    }
    return out
  })
  expect(await look(v.page)).toEqual([['none', 16], ['none', 12.7]])
  const { text } = await v.downloadAs('Web page')
  const page = await v.ctx.newPage()
  await page.setContent(text)
  expect(await look(page)).toEqual([['none', 16], ['none', 12.7]])
  expect(v.errors).toEqual([])
  await v.page.close()
}, 60_000)

test('what is copied is the text as typed', async () => {
  const v = await open(await file(p(r('Water groß, ab')) + plain))
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.selectText('W', 'start')
  await v.page.keyboard.press('Shift+End')
  await v.page.keyboard.press('Control+c')
  expect(await v.page.evaluate(() => navigator.clipboard.readText())).toBe('Water groß, ab')
  await v.page.close()
}, 60_000)

test('the line through small capitals is at one height, also through deleted text', async () => {
  const del = `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr>${SMALL}</w:rPr><w:delText>Deleted Words</w:delText></w:r></w:del>`
  const v = await open(await file(p(r('Once Struck ', `${SMALL}<w:strike/>`) + r('plain', '<w:strike/>')) + p(r('Twice Struck', `${SMALL}<w:dstrike/><w:u w:val="single"/>`)) + p(del) + p(r('not struck')) + plain))
  const shot = (await v.page.screenshot()).toString('base64')
  /** for each of the first paragraphs: the rows (px) that are drawn on from end to end */
  const rows = await v.page.evaluate(async (b64) => {
    const img = new Image()
    img.src = `data:image/png;base64,${b64}`
    await img.decode()
    const c = Object.assign(document.createElement('canvas'), { width: img.width, height: img.height }).getContext('2d')!
    c.drawImage(img, 0, 0)
    return [...document.querySelectorAll('.de-page-body [data-pa]')].slice(0, 4).map((el) => {
      const range = document.createRange()
      range.selectNodeContents(el)
      const box = range.getBoundingClientRect()
      const at = { x: Math.ceil(box.left) + 1, y: Math.floor(box.top), w: Math.floor(box.width) - 3, h: Math.ceil(box.height) }
      const d = c.getImageData(at.x, at.y, at.w, at.h).data
      let n = 0
      for (let y = 0; y < at.h; y++) {
        let all = true
        for (let x = 0; x < at.w && all; x++) all = d[(y * at.w + x) * 4 + 1] < 200
        if (all) n++
      }
      return n
    })
  }, shot)
  // (in steps there would be no such row; struck twice and underlined: more of them)
  expect(rows[0]).toBeGreaterThan(0)
  expect(rows[1]).toBeGreaterThan(rows[0])
  expect(rows[2]).toBeGreaterThan(0)
  expect(rows[3]).toBe(0)
  expect(v.errors).toEqual([])
})

test('emphasis marks are in one row over (or under) letters of both sizes, as far from them as in the PDF', async () => {
  const marked = (kind: string, line = '', text = 'Water of NATO') => p(r(text, `${SMALL}<w:em w:val="${kind}"/><w:sz w:val="40"/>`), line || '<w:spacing w:before="400" w:after="400"/>')
  const EXACT = '<w:spacing w:before="400" w:after="400" w:line="800" w:lineRule="exact"/>'
  const blob = await file(marked('dot') + marked('underDot') + marked('dot', EXACT) + marked('underDot', EXACT) + marked('dot', '', 'only small') + marked('dot', '', 'ONLY LARGE') + plain)
  const v = await open(blob)
  const shot = (await v.page.screenshot()).toString('base64')
  const rows = await v.page.evaluate(async (b64) => {
    const img = new Image()
    img.src = `data:image/png;base64,${b64}`
    await img.decode()
    const c = Object.assign(document.createElement('canvas'), { width: img.width, height: img.height }).getContext('2d')!
    c.drawImage(img, 0, 0)
    return [...document.querySelectorAll('.de-page-body [data-pa]')].slice(0, 6).map((el, i) => {
      const under = i === 1 || i === 3
      const range = document.createRange()
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      const rects: DOMRect[] = []
      for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null)
        for (let k = 0; k < n.length; k++) if (/\w/.test(n.data[k])) (range.setStart(n, k), range.setEnd(n, k + 1), rects.push(range.getBoundingClientRect()))
      // (the run itself is as high as its capitals)
      const edge = el.querySelector('[data-o]')!.getBoundingClientRect()[under ? 'bottom' : 'top']
      const top = Math.round(under ? edge : edge - 20)
      // how far from the letters the middle of the mark at each of them is, px
      const at = rects.map((b) => {
        const d = c.getImageData(Math.round((b.left + b.right) / 2) - 3, top, 7, 20).data
        const ys = Array.from({ length: 20 }, (_, y) => y).filter((y) => Array.from({ length: 7 }, (_, x) => d[(y * 7 + x) * 4]).some((q) => q < 140))
        return ys.length ? Math.abs(top + (ys[0] + ys.at(-1)! + 1) / 2 - edge) : NaN
      })
      return { at, h: el.getBoundingClientRect().height }
    })
  }, shot)
  // (the page is a little larger than 100%)
  const size = (40 / 2) * (4 / 3) * (await v.page.evaluate(() => { const e = document.querySelector('.de-pages .de-page-inner') as HTMLElement; return e.getBoundingClientRect().width / e.offsetWidth }))
  for (const [i, { at }] of rows.entries()) {
    expect(Math.max(...at) - Math.min(...at)).toBeLessThanOrEqual(1)
    expect(Math.abs(at[0] - (i === 1 || i === 3 ? 0.3 : 0.22) * size)).toBeLessThan(0.12 * size)
  }
  // the marks have their room over letters that are all small too
  expect(Math.abs(rows[4].h - rows[5].h)).toBeLessThan(0.5)
  expect(v.errors).toEqual([])
  await v.page.close()
}, 60_000)
