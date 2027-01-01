/** A box around text (w:bdr) takes room on all four sides: every character on screen where the PDF has it (#1737) */
import { expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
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

const CHARS = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const FONT = buildFont({ family: 'Box Test', advances: [500, ...CHARS.map((c) => (c === 32 ? 250 : 380 + ((c * 67) % 290)))], chars: CHARS.map((c, i) => [c, i + 1]), hhea: [930, -240, 0], win: [930, 240], typo: [930, -240, 0] })
const WORDS = 'the of a Water average, Treaty voyage office group file 12 final. Define report answer Latter yellow tone NATO area'.split(' ')
const words = (n: number, from = 0) => Array.from({ length: n }, (_, i) => WORDS[(from * 7 + i * 5) % WORDS.length]).join(' ')
/** a box: thickness in eighths of a point, distance in points */
const bdr = (sz: number, space = 0, color = 'FF0000') => `<w:bdr w:val="single" w:sz="${sz}" w:space="${space}" w:color="${color}"/>`
const r = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const TAB = '<w:r><w:tab/></w:r>'
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`
const plain = p(r('The next paragraph'))
const B = bdr(12, 4)

const BODIES: Record<string, string> = {
  'the boxes of the issue': [[4, 0], [8, 0], [12, 1], [12, 4], [24, 0], [48, 0]].map(([sz, space], i) => p(r(`${words(9, i)} `) + r('Boxed words', bdr(sz, space)) + r(` ${words(20, i + 3)}`))).join('') + plain,
  'a box over several lines': p(r('Before it ') + r(words(40), B) + r(' after it')) + plain,
  'a box at the start, at the end, alone': p(r('Boxed', B) + r(` ${words(4)}`)) + p(r(`${words(4)} `) + r('Boxed', B)) + p(r('Boxed', B)) + plain,
  'two boxes beside each other, and one around neighbours': p(r('a ') + r('one', B) + r('two', bdr(24, 0, '0000FF')) + r(' and ') + r('three ', B) + r('four', `<w:b/>${B}`) + r(' end')) + plain,
  'raised and lowered text': ['12', '4', '-12'].map((v) => p(r(words(5)) + r(' Boxed words ', `<w:position w:val="${v}"/>${B}`) + r(words(20, 2)))).join('') + plain,
  'one box over hidden text': p(r('a ') + r('one ', B) + r('hidden', `${B}<w:vanish/>`) + r('two', B) + r(' end')) + p(r('a ') + r('one ', B) + r('hidden', '<w:vanish/>') + r('two', B) + r(' end')) + plain,
  'a number at the decimal stop of a cell': `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(r('12.5', B), '<w:tabs><w:tab w:val="decimal" w:pos="1200"/></w:tabs>')}</w:tc></w:tr></w:tbl>${plain}`,
  'justified, centered, at the right': p(r(words(12)) + r(' Boxed words ', B) + r(words(20, 2)), '<w:jc w:val="both"/>') + p(r('Some ') + r('boxed', B) + r(' text'), '<w:jc w:val="center"/>') + p(r('Some ') + r('boxed', B), '<w:jc w:val="right"/>') + plain,
  'behind tabs of each kind': p(r('a') + TAB + r('left', B) + TAB + r('mid', B) + TAB + r('right', B) + TAB + r('12.50', B) + r(' x'), '<w:tabs><w:tab w:val="left" w:pos="1000"/><w:tab w:val="center" w:pos="3000"/><w:tab w:val="right" w:pos="5000"/><w:tab w:val="decimal" w:pos="7000"/></w:tabs>') + plain,
  'a tab in a box': p(r('a ') + `<w:r><w:rPr>${B}</w:rPr><w:t>in</w:t><w:tab/><w:t>it</w:t></w:r>` + r(' after')) + plain,
  'lines of an exact height': p(r(words(12)) + r(' Boxed words ', B) + r(words(20, 2)), '<w:spacing w:line="300" w:lineRule="exact"/>') + plain,
  'lines of at least a height': p(r(words(12)) + r(' Boxed words ', B) + r(words(20, 2)), '<w:spacing w:line="260" w:lineRule="atLeast"/>') + plain,
  'one and a half lines': [r(words(9)), r(words(3)) + r(' Boxed words ', B) + r(words(9, 2)), r(words(9, 4))].map((t) => p(t, '<w:spacing w:line="360" w:lineRule="auto"/>')).join(''),
  'a long word in a box that is cut': p(r('x ') + r('abcdefghij'.repeat(14), B) + r(' y')) + plain,
}

const file = (body: string) => bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Box Test" w:hAnsi="Box Test" w:cs="Box Test"/><w:sz w:val="24"/>', sectPr: '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>' })
const open = async (blob: Blob, opts: Record<string, unknown> = {}) => {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/box.docx', name: 'box.docx', editable: true, onSave: true, fonts: JSON.stringify([{ family: 'Box Test', src: 'gen/box.ttf' }]), ...opts } as never, {
    // (the page at about 100%: a line of 1.5 pt is two whole pixels there)
    viewport: { width: 844, height: 1400 },
    setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })),
  })
  await v.page.locator('.de-page [data-pa]').first().waitFor()
  await v.page.waitForTimeout(400)
  return v
}

interface Char {
  ch: string
  x: number
  /** how far its line is below the first */
  y: number
}
/** the characters of the PDF's page in the order of the text */
async function printed(blob: Blob): Promise<Char[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const [page] = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Box Test', src: FONT }]), part: async () => null })
  const texts = page.items.filter((i): i is Extract<DrawItem, { t: 'text' }> => i.t === 'text')
  return texts.flatMap((t) => {
    let x = t.x
    return t.clusters!.map((c, i) => {
      const at = x
      x += t.advances![i]
      return { ch: t.text[c], x: at, y: t.y - texts[0].y }
    })
  }).filter((c) => c.ch.trim())
}
/** the same on screen */
const shown = (v: Viewer): Promise<Char[]> =>
  v.page.evaluate(() => {
    const page = document.querySelector('.de-pages .de-page-inner') as HTMLElement
    const from = page.getBoundingClientRect()
    const z = from.width / page.offsetWidth || 1
    const chars: { ch: string; x: number; y: number }[] = []
    const range = document.createRange()
    const walk = document.createTreeWalker(page.querySelector('.de-page-body')!, NodeFilter.SHOW_TEXT)
    for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null)
      for (let i = 0; i < n.length; i++) {
        if (!/[^\s\u200b]/.test(n.data[i])) continue
        range.setStart(n, i)
        range.setEnd(n, i + 1)
        const box = range.getClientRects()[0]
        chars.push({ ch: n.data[i], x: (box.left - from.left) / z, y: box.bottom / z })
      }
    return chars.map((c) => ({ ...c, y: c.y - chars[0].y }))
  })

for (const [name, body] of Object.entries(BODIES))
  test(name, async () => {
    // (where a line is higher than its text, the browser puts half of what the box adds to that above it, the PDF all below)
    const low = name === 'one and a half lines' ? 4 : 2.5
    const blob = await file(body)
    const [pdf, v] = [await printed(blob), await open(blob)]
    const screen = await shown(v)
    expect(screen.map((c) => c.ch).join('')).toBe(pdf.map((c) => c.ch).join(''))
    expect(screen.map((c, i) => [i, c.ch, +(c.x - pdf[i].x).toFixed(2), +(c.y - pdf[i].y).toFixed(2)]).filter(([, , x, y]) => Math.abs(x as number) > 1.2 || Math.abs(y as number) > low)).toEqual([])
    expect(v.errors).toEqual([])
    await v.page.close()
  }, 60_000)

test('the caret goes into the box and out of it, and what is typed in it widens it', async () => {
  const v = await open(await file(p(r('ab ') + r('cd', B) + r(' ef')) + plain))
  const box = () => v.page.evaluate(() => { const b = document.querySelector('.de-page-body [data-bdr]')!.getBoundingClientRect(); return { w: b.width, x: b.left } })
  const at = () => v.page.evaluate(() => { const s = getSelection()!; const q = document.createRange(); q.selectNodeContents(document.querySelector('.de-page-body [data-pa="0"]')!); q.setEnd(s.focusNode!, s.focusOffset); return q.toString().replace(/\u200b/g, '').length })
  await v.selectText('ab ', 'start')
  const stops = [await at()]
  for (let i = 0; i < 8; i++) (await v.page.keyboard.press('ArrowRight'), stops.push(await at()))
  expect(stops).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8])
  const before = await box()
  await v.selectText('cd', 'end')
  await v.page.keyboard.type('xyz')
  await v.page.waitForFunction(() => document.querySelector('.de-page-body [data-bdr]')!.textContent!.includes('cdxyz'))
  const after = await box()
  expect(after.w).toBeGreaterThan(before.w + 15)
  expect(after.x).toBeCloseTo(before.x, 1)
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Control+z')
  expect((await box()).w).toBeCloseTo(before.w, 1)
  expect(v.errors).toEqual([])
  await v.page.close()
}, 60_000)

test('the web page of a document has the same room', async () => {
  const v = await open(await file(p(r('one ') + r('box', B) + r(' two')) + plain))
  const { text } = await v.downloadAs('Web page')
  const page = await v.ctx.newPage()
  await page.setContent(text)
  const gap = await page.evaluate(() => {
    const el = document.querySelector('[data-bdr]')!
    const range = document.createRange()
    range.selectNodeContents(el)
    const [a, b] = [el.getBoundingClientRect(), range.getBoundingClientRect()]
    return [b.left - a.left, a.right - b.right].map((x) => +x.toFixed(1))
  })
  expect(gap).toEqual([7.3, 7.3])
  await v.page.close()
}, 60_000)
