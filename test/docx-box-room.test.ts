/** A box around text (w:bdr) takes room in the PDF: its line and distance on all four sides of the text (#1737) */
import { expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { buildFont } from './font-tables'

const CHARS = Array.from({ length: 95 }, (_, i) => 0x20 + i)
// (every character is 6 pt wide, a space too; a line is 15 pt high, 11 above its base line)
const FONT = buildFont({ family: 'Box Test', advances: [500, ...CHARS.map(() => 500)], chars: CHARS.map((c, i) => [c, i + 1]), hhea: [917, -333, 0], win: [917, 333], typo: [917, -333, 0] })
const bdr = (sz: number, space = 0, color = 'FF0000') => `<w:bdr w:val="single" w:sz="${sz}" w:space="${space}" w:color="${color}"/>`
/** 1.5 pt, 4 pt away */
const B = bdr(12, 4)
const r = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`

/** the text drawn, and the outer edges of the boxes, in pt from the margins' corner; the text area is 300 pt wide */
async function page(body: string) {
  const blob = await bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Box Test" w:hAnsi="Box Test" w:cs="Box Test" w:eastAsia="Box Test"/><w:sz w:val="24"/>', sectPr: '<w:pgSz w:w="7440" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>' })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const [{ items }] = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Box Test', src: FONT }]), part: async () => null })
  const pt = (n: number) => +(n * 0.75 - 36).toFixed(1)
  const texts = items.filter((i): i is Extract<DrawItem, { t: 'text' }> => i.t === 'text').map((t) => ({ text: t.text, x: pt(t.x), end: pt(t.x + t.advances!.reduce((a, b) => a + b, 0)), y: pt(t.y) }))
  // (four lines a box: top and bottom are drawn from outer edge to outer edge)
  const lines = (items.filter((i) => i.t === 'path') as Extract<DrawItem, { t: 'path' }>[]).slice(1).map((it) => {
    const xs = it.d.flatMap((c) => ('x' in c ? [c.x] : []))
    const ys = it.d.flatMap((c) => ('y' in c ? [c.y] : []))
    return { l: Math.min(...xs), r: Math.max(...xs), t: Math.min(...ys), b: Math.max(...ys) }
  })
  const boxes = Array.from({ length: lines.length / 4 }, (_, k) => lines.slice(k * 4, k * 4 + 4)).map((q) => ({ l: pt(Math.min(...q.map((x) => x.l))), r: pt(Math.max(...q.map((x) => x.r))) }))
  const at = (t: string) => texts.find((x) => x.text.includes(t))!
  return { texts, boxes, at }
}

test('the words beside a box stand where it ends, for lines and distances of each size', async () => {
  for (const [sz, space] of [[4, 0], [8, 0], [12, 1], [12, 4], [24, 0], [48, 0]]) {
    const room = sz / 8 + space
    const { boxes, at } = await page(p(r('one ') + r('box', bdr(sz, space)) + r(' two')))
    expect([sz, at('box').x, at('two').x]).toEqual([sz, 24 + room, 42 + 2 * room])
    expect(boxes).toEqual([{ l: 24, r: 42 + 2 * room }])
  }
})

test('the line is higher by the box, above and below its text, and no other line is', async () => {
  const { at } = await page(p(r('aa')) + p(r('bb ') + r('box', B) + r(' cc')) + p(r('dd')) + p(r('ee')))
  expect([at('aa').y, at('box').y, at('dd').y, at('ee').y]).toEqual([11, 11 + 15 + 5.5, 11 + 30 + 11, 11 + 45 + 11])
  // (lines of an exact height stay)
  const exact = await page(p(r('aa') + '<w:r><w:br/></w:r>' + r('box', B) + '<w:r><w:br/></w:r>' + r('bb'), '<w:spacing w:line="400" w:lineRule="exact"/>'))
  expect(exact.at('box').y - exact.at('aa').y).toBe(20)
  expect(exact.at('bb').y - exact.at('box').y).toBe(20)
  // (at least a height: where that is enough for the box, it is the height)
  const least = await page(p(r('aa') + '<w:r><w:br/></w:r>' + r('box', B) + '<w:r><w:br/></w:r>' + r('bb'), '<w:spacing w:line="600" w:lineRule="atLeast"/>'))
  expect(least.at('bb').y - least.at('aa').y).toBe(60)
})

test('a box is raised or lowered with its text: the line is higher by what of it stands out', async () => {
  const gaps = async (pos: number) => {
    const { at } = await page(p(r('before')) + p(r('mid ') + r('box', `<w:position w:val="${pos}"/>${B}`)) + p(r('after')))
    return [+(at('mid').y - at('before').y).toFixed(1), +(at('after').y - at('mid').y).toFixed(1)]
  }
  expect(await gaps(0)).toEqual([20.5, 20.5])
  expect(await gaps(12)).toEqual([26.5, 15])
  expect(await gaps(4)).toEqual([22.5, 18.5])
  expect(await gaps(-12)).toEqual([15, 26.5])
})

test('a box over two lines is closed on each, its end past the text where it goes on', async () => {
  // 300 pt: 49 characters behind the start of the box, then a space; its end stands in the margin, as in the browser
  const { texts, boxes } = await page(p(r('abcd '.repeat(12).trim(), B) + r(' end')))
  expect(boxes.length).toBe(2)
  expect(boxes[0].l).toBe(0)
  expect(boxes[0].r).toBe(5.5 + 50 * 6 + 5.5)
  expect(texts.filter((t) => t.x === 5.5).length).toBe(2)
  expect(boxes[1].l).toBe(0)
})

test('one box around neighbours that have the same; two boxes stand beside each other', async () => {
  const one = await page(p(r('a') + r('bc', B) + r('de', `<w:b/>${B}`) + r('f')))
  expect(one.boxes).toEqual([{ l: 6, r: 6 + 24 + 11 }])
  expect([one.at('de').x, one.at('f').x]).toEqual([6 + 5.5 + 12, 41])
  const two = await page(p(r('a') + r('bc', B) + r('de', bdr(24, 0, '0000FF')) + r('f')))
  expect(two.boxes).toEqual([{ l: 6, r: 29 }, { l: 29, r: 47 }])
  expect(two.at('f').x).toBe(47)
})

test('a word goes to the next line when its box does not fit', async () => {
  // 46 characters before it: 24 pt are left, for 4 characters without a box
  const text = 'abcde '.repeat(7) + 'abc '
  expect(new Set((await page(p(r(text) + r('wxyz')))).texts.map((t) => t.y)).size).toBe(1)
  const { at } = await page(p(r(text) + r('wxyz', B)))
  expect(at('wxyz').x).toBe(5.5)
  expect(at('wxyz').y).toBeGreaterThan(at('abcde').y)
})

test('at a right, a centred and a decimal tab the box counts', async () => {
  const tab = (val: string) => `<w:tabs><w:tab w:val="${val}" w:pos="4000"/></w:tabs>`
  const T = '<w:r><w:tab/></w:r>'
  expect((await page(p(r('a') + T + r('box', B), tab('right')))).boxes[0].r).toBe(200)
  expect((await page(p(r('a') + T + r('box', B) + r('cd'), tab('right')))).at('cd').end).toBe(200)
  expect((await page(p(r('a') + T + r('box', B), tab('center')))).boxes[0]).toEqual({ l: 200 - 14.5, r: 200 + 14.5 })
  expect((await page(p(r('a') + T + r('12.5', B), tab('decimal')))).at('12.5').x).toBe(200 - 12)
})

test('a boxed number in a cell has its point at the decimal stop, without a tab too', async () => {
  const cell = (rPr: string) => `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(r('12.5', rPr), '<w:tabs><w:tab w:val="decimal" w:pos="1200"/></w:tabs>')}</w:tc></w:tr></w:tbl>${p('')}`
  const x = async (rPr: string) => (await page(cell(rPr))).at('12.5').x
  expect(await x('')).toBe(60 - 12)
  expect(await x(B)).toBe(60 - 12)
})

test('at the right margin and in the middle, the box is part of the line', async () => {
  const jc = (v: string) => `<w:jc w:val="${v}"/>`
  expect((await page(p(r('ab ') + r('box', B), jc('right')))).boxes).toEqual([{ l: 271, r: 300 }])
  expect((await page(p(r('box', B), jc('center')))).boxes).toEqual([{ l: 135.5, r: 164.5 }])
})
