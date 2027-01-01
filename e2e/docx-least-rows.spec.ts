/** Rows "at least" so high are on the screen as high as in the PDF: the lines and the margins of the cells on top (#1631) */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, mode } from '../test/docx-builder'
import { testFont } from '../test/font-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

// (every line of text 12 pt high in both)
const pPrDefault = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
const lines = (n: number, of: string) => Array.from({ length: n }, (_, i) => p(`${of}${i}`)).join('')
const border = (side: string, sz: number) => `<w:${side} w:val="${sz ? 'single' : 'nil'}" w:sz="${sz}" w:space="0" w:color="000000"/>`
const mar = (tag: string, top: number, bottom: number) => `<w:${tag}><w:top w:w="${top * 20}" w:type="dxa"/><w:bottom w:w="${bottom * 20}" w:type="dxa"/></w:${tag}>`
const least = (pt: number, rule = 'atLeast') => `<w:trHeight w:val="${pt * 20}" w:hRule="${rule}"/>`
const cell = (c: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr>${c.startsWith('<') ? c : p(c)}</w:tc>`
const row = (cells: string[], trPr: string) => `<w:tr><w:trPr>${trPr}</w:trPr>${cells.join('')}</w:tr>`
const tbl = (sz: number, rows: string[], tblPr = '') =>
  `<w:tbl><w:tblPr>${tblPr}<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => border(s, sz)).join('')}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`
const three = (k: string, sz: number, tblPr = '', trPr = least(30), own = '') => tbl(sz, [0, 1, 2].map((i) => row([cell(`${k}${i}`, i === 1 ? own : ''), cell('x')], trPr)), tblPr) + p(`${k}9`)

const file = (body: string) => bareDocx(body, { pPrDefault, settings: mode(15) })
const open = async (blob: Blob) => viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'case.docx', zoom: 1 }, { viewport: { width: 1200, height: 3400 } })
type Places = Record<string, [page: number, y: number]>
/** where each text with a number stands: its page, and how far down it from where the first of all does (pt) */
const fromFirst = (all: [string, number, number][]): Places => {
  const out: Places = {}
  for (const [t, page, y] of all) {
    if (!/^[a-z]+\d+$/i.test(t) || out[t]) continue
    out[t] = [page, y - all.find(([x]) => /\d$/.test(x))![2]]
  }
  return out
}
async function printed(blob: Blob): Promise<Places> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test', src: testFont({ family: 'Test', advance: 500, space: 250 }) }]), part: async () => null })
  const all: [string, number, number][] = []
  const walk = (items: DrawItem[], i: number) => items.forEach((it) => (it.t === 'group' ? walk(it.items, i) : it.t === 'text' && all.push([it.text.trim(), i, it.y * 0.75])))
  pages.forEach((page, i) => walk(page.items, i))
  return fromFirst(all)
}
const shown = async (v: Awaited<ReturnType<typeof viewer>>): Promise<Places> =>
  fromFirst(await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].flatMap((page, i) => {
      const box = page.getBoundingClientRect()
      return [...page.querySelectorAll('.de-page-body .de-p')].map((e) => [e.textContent!.replace(/\u200b/g, ''), i, (e.getBoundingClientRect().bottom - box.top) * (612 / box.width)] as [string, number, number])
    }),
  ))

test('lines of any thickness, margins, merged cells, exact and automatic rows: each where the PDF has it', async () => {
  const merged = (k: string, n: number) => tbl(24, [row([cell(lines(n, `${k}m`), '<w:vMerge w:val="restart"/>'), cell(`${k}0`)], least(30)), row([cell('', '<w:vMerge/>'), cell(`${k}1`)], least(30)), row([cell('x'), cell(`${k}2`)], least(30))]) + p(`${k}9`)
  const body = [
    p('start0'), three('none', 0), three('thin', 4), three('three', 24), three('six', 48), three('pads', 24, mar('tblCellMar', 5, 4)), '<w:p><w:r><w:br w:type="page"/></w:r></w:p>', three('own', 0, '', least(30), mar('tcMar', 5, 8)),
    merged('low', 2), three('auto', 24, '', ''),
    three('heavy', 0, '', least(30), `<w:tcBorders>${border('top', 48)}</w:tcBorders>`),
    // (an exact height has the lines in it)
    tbl(24, [0, 1, 2].map((i) => row([cell(`exact${i}`), cell('x')], least(30, 'exact')))), p('end'),
  ].join('')
  const blob = await file(body)
  const pdf = await printed(blob)
  const v = await open(blob)
  const at = await shown(v)
  expect(Object.keys(pdf).filter((k) => !at[k] || at[k][0] !== pdf[k][0] || Math.abs(at[k][1] - pdf[k][1]) > 1.2).map((k) => [k, at[k], pdf[k]])).toEqual([])
  // (36 pt a row with a line of 6: measured in Word)
  expect(at.six2[1] - at.six0[1]).toBeCloseTo(72, 0)
  expect(at.pads1[1] - at.pads0[1]).toBeCloseTo(42, 0)
  expect(v.errors).toEqual([])
  await v.ctx.close()
})

test('cells that stand apart have their own lines on top', async () => {
  const v = await open(await file(p('start0') + three('gap', 24, '<w:tblCellSpacing w:w="60" w:type="dxa"/>')))
  const at = await shown(v)
  // (30, the room of 6 and two lines of 3: measured in Word)
  expect(at.gap1[1] - at.gap0[1]).toBeCloseTo(42, 0)
  expect(at.gap2[1] - at.gap1[1]).toBeCloseTo(42, 0)
  await v.ctx.close()
})

test('turned text is as long as the height its row says, with the lines and margins outside', async () => {
  const words = (k: string) => Array.from({ length: 6 }, (_, i) => `${k}${i}`).join(' ')
  const turned = row([cell(words('w'), '<w:textDirection w:val="btLr"/>'), cell('a1')], least(60))
  const blob = await file(p('start0') + tbl(48, [turned, row([cell('b0'), cell('b1')], least(30))], mar('tblCellMar', 10, 10)) + p('end0'))
  const pdf = await printed(blob)
  const v = await open(blob)
  const at = await shown(v)
  for (const t of [at, pdf]) expect(t.b1[1] - t.a1[1]).toBeCloseTo(86, 0)
  const long = await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-turn')].map((e) => e.getBoundingClientRect().height * (612 / document.querySelector('.de-page')!.getBoundingClientRect().width)))
  expect(long.map(Math.round)).toEqual([60])
  await v.ctx.close()
})

test('over pages, with a repeated header row, and in a row that a page cuts', async () => {
  const head = row([cell('Head0'), cell('x')], `<w:tblHeader/>${least(30)}`)
  // (the rows of the first page fill it but for 6 pt)
  const many = p('start0') + tbl(24, [head, ...Array.from({ length: 30 }, (_, i) => row([cell(`r${i}`), cell('x')], least(30)))]) + p('end0')
  // 600 pt asked for, two lines of text, below 20 lines
  const cut = lines(20, 'up') + tbl(0, [row([cell(lines(2, 'tall')), cell('x')], least(600)), row([cell('next0'), cell('x')], least(30))], mar('tblCellMar', 10, 10)) + p('last0')
  for (const body of [many, cut]) {
    const blob = await file(body)
    const pdf = await printed(blob)
    const v = await open(blob)
    const at = await shown(v)
    expect(new Set(Object.values(pdf).map(([page]) => page)).size).toBe(2)
    expect(Object.keys(pdf).filter((k) => !at[k] || at[k][0] !== pdf[k][0] || Math.abs(at[k][1] - pdf[k][1]) > 1.2).map((k) => [k, at[k], pdf[k]])).toEqual([])
    await v.ctx.close()
  }
})
