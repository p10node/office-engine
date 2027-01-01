/** Turned text in rows that say their height (#1622) */
import { expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from './docx-builder'
import { testFont } from './font-builder'

// (every character 16 px wide, every line 16 px high; a cell is 100 px wide)
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const MAR = '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>'
const cell = (text: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/>${pr}</w:tcPr>${text.split('|').map((t) => para(t)).join('')}</w:tc>`
const row = (cells: string[], pr = '') => `<w:tr>${pr && `<w:trPr>${pr}</w:trPr>`}${cells.join('')}</w:tr>`
const tbl = (rows: string[], pr = '') => `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/>${pr}${MAR}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(2)}</w:tblGrid>${rows.join('')}</w:tbl>`
const UP = '<w:textDirection w:val="btLr"/>', DOWN = '<w:textDirection w:val="tbRl"/>', START = '<w:vMerge w:val="restart"/>', ON = '<w:vMerge/>'
const high = (px: number, rule = 'atLeast') => `<w:trHeight w:val="${px * 15}"${rule && ` w:hRule="${rule}"`}/>`

const times = (m: Matrix, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]
/** the lines of text on the first page, px from the top left corner of its text */
async function draw(body: string): Promise<{ s: string; x: number; y: number }[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR }))))
  const [p] = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  const out: { s: string; x: number; y: number }[] = []
  const walk = (items: DrawItem[], m: Matrix) => {
    for (const i of items) {
      if (i.t === 'group') {
        const g = i.transform ?? [1, 0, 0, 1, 0, 0]
        walk(i.items, [m[0] * g[0] + m[2] * g[1], m[1] * g[0] + m[3] * g[1], m[0] * g[2] + m[2] * g[3], m[1] * g[2] + m[3] * g[3], ...times(m, g[4], g[5])])
      } else if (i.t === 'text') {
        const [x, y] = times(m, i.x, i.y)
        out.push({ s: i.text.trim(), x: Math.round(x - 96), y: Math.round(y - 96) })
      }
    }
  }
  walk(p.items, [1, 0, 0, 1, 0, 0])
  return out
}
/** how high a table is: where the text below it stands, less where it stands without the table */
const PLAIN = draw(para('Z')).then((d) => d[0].y)
const height = async (rows: string[], pr = '') => {
  const d = await draw(tbl(rows, pr) + para('Z'))
  return { h: d.find((t) => t.s === 'Z')!.y - (await PLAIN), lines: d.filter((t) => t.s !== 'Z') }
}

test('turned text is wrapped at the height of a row of at least that height', async () => {
  const { h, lines } = await height([row([cell('AB CD EF', UP), cell('GH IJ', DOWN)], high(40))])
  expect(h).toBe(40)
  expect(lines.map((t) => [t.s, t.y])).toEqual([['AB', 40], ['CD', 40], ['EF', 40], ['GH', 0], ['IJ', 0]])
  // (a height without a word of what it is, is one at least)
  expect((await height([row([cell('AB CD EF', UP), cell('x')], high(40, ''))])).h).toBe(40)
})

test('or at that of its other cells, where they are higher', async () => {
  const { h, lines } = await height([row([cell('AB CD EF GH', UP), cell('1|2|3|4|5')], high(40))])
  expect(h).toBe(80)
  expect(lines.filter((t) => /[A-H]/.test(t.s)).map((t) => t.s)).toEqual(['AB CD', 'EF GH'])
})

test('where the cell has not the room for its lines, the row grows until it has', async () => {
  // (six lines of 16 px stand in 100 px; eight words)
  const { h, lines } = await height([row([cell('AB CD EF GH IJ KL MN OP', UP), cell('x')], high(40))])
  expect(lines.filter((t) => /[A-P]/.test(t.s)).length).toBeLessThanOrEqual(6)
  expect(h).toBeGreaterThanOrEqual(72)
  expect(h).toBeLessThan(73)
  expect(lines.every((t) => t.x >= 0 && t.x <= 200)).toBe(true)
})

test('a row that gives no height, and one of exact height, are as they were', async () => {
  expect((await height([row([cell('ABCD EFGH', UP), cell('x')])])).h).toBe(136)
  const { h, lines } = await height([row([cell('AB CD EF GH IJ KL MN OP', UP), cell('x')], high(40, 'exact'))])
  expect([h, lines.length]).toEqual([40, 9])
  expect((await height([row([cell('ABCD EFGH', UP), cell('x')], high(200))])).h).toBe(200)
})

test('a merged cell has the height of all its rows, when each gives one', async () => {
  const two = (a: string, b: string) => [row([cell('AB CD EF GH', UP + START), cell('1')], a), row([cell('', ON), cell('2')], b)]
  const both = await height(two(high(40), high(40)))
  expect(both.h).toBe(80)
  expect(both.lines.filter((t) => /[A-H]/.test(t.s)).map((t) => t.s)).toEqual(['AB CD', 'EF GH'])
  expect((await height(two(high(40, 'exact'), high(40, 'exact')))).lines.filter((t) => /[A-H]/.test(t.s)).map((t) => t.s)).toEqual(['AB CD', 'EF GH'])
  // (one of them gives none: as long as it needs)
  expect((await height(two(high(40), ''))).lines.some((t) => t.s === 'AB CD EF GH')).toBe(true)
})

test('what the cells of one row need counts for a merged cell too', async () => {
  const words = (n: number) => Array.from({ length: n }, (_, i) => `W${i % 10}`).join(' ')
  const rows = (merged: string, last: string) => height([row([cell(merged, UP + START), cell('1')], high(40)), row([cell('', ON), cell(last, last.length > 2 ? UP : '')], high(40))])
  const [both, merged, last] = [await rows(words(14), words(8)), await rows(words(14), '2'), await rows('1', words(8))]
  expect(merged.h).toBeGreaterThan(80)
  expect(last.h).toBeGreaterThan(80)
  expect(both.h).toBe(Math.max(merged.h, last.h))
})

test('with room between the cells', async () => {
  const { h, lines } = await height([row([cell('AB CD EF', UP), cell('x')], high(40))], '<w:tblCellSpacing w:w="75" w:type="dxa"/>')
  expect(lines.filter((t) => /[A-F]/.test(t.s)).length).toBe(3)
  expect(h).toBe((await height([row([cell('x'), cell('x')], high(40))], '<w:tblCellSpacing w:w="75" w:type="dxa"/>')).h)
})
