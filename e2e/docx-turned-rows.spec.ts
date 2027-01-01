/** Turned text in rows that say their height, in the document view: as in the PDF (#1622) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const UP = '<w:textDirection w:val="btLr"/>', DOWN = '<w:textDirection w:val="tbRl"/>'
const cell = (text: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${para(text)}</w:tc>`
const row = (cells: string, pt = 0) => `<w:tr>${pt ? `<w:trPr><w:trHeight w:val="${pt * 20}" w:hRule="atLeast"/></w:trPr>` : ''}${cells}</w:tr>`
const LINES = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="4" w:color="FF0000"/>`).join('')}</w:tblBorders>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr>${LINES}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.join('')}</w:tbl>`
const LONG = 'Turned text that is rather long for the row'
const open = async (body: string, editable = true) => {
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')}`, name: 'case.docx', editable })
  await v.page.locator('.de-page .de-turn').first().waitFor()
  return v
}
/** the rows' heights and, for each turned cell, how many lines its text takes and how far that goes past the cell (pt) */
const look = (v: Viewer) =>
  v.page.evaluate(() => {
    const page = document.querySelector<HTMLElement>('.de-page')!, k = 612 / page.getBoundingClientRect().width
    return {
      rows: [...page.querySelectorAll('tr')].map((r) => r.getBoundingClientRect().height * k),
      cells: [...page.querySelectorAll('.de-turn')].map((t) => {
        const box = t.closest('td')!.getBoundingClientRect(), lefts: number[] = []
        const nodes = document.createTreeWalker(t, NodeFilter.SHOW_TEXT)
        while (nodes.nextNode()) {
          const r = document.createRange()
          r.selectNodeContents(nodes.currentNode)
          lefts.push(...[...r.getClientRects()].map((x) => Math.round(x.left / 4)))
        }
        const ps = [...t.children].map((p) => p.getBoundingClientRect())
        return { lines: new Set(lefts).size, past: Math.max(...ps.map((x) => Math.max(box.left - x.left, x.right - box.right, box.top - x.top, x.bottom - box.bottom))) * k }
      }),
    }
  })

test('turned text is wrapped at the height of a row of at least that height, or at that of the other cells (#1622)', async () => {
  const v = await open(tbl(row(cell(LONG, UP) + cell(LONG, DOWN) + cell('plain'), 80), row(cell(LONG, UP) + cell(LONG, DOWN) + cell(Array(40).fill('word').join(' ')), 20), row(cell(LONG, UP) + cell('x') + cell('y'))) + para('after'))
  const now = await look(v)
  expect(Math.abs(now.rows[0] - 80)).toBeLessThan(2)
  expect(now.cells.slice(0, 2).map((c) => c.lines)).toEqual([3, 3])
  expect(now.rows[1]).toBeGreaterThan(90)
  expect(now.rows[1]).toBeLessThan(190)
  // (a row that gives no height: one line, as it was)
  expect(now.rows[2]).toBeGreaterThan(150)
  expect(now.cells[4].lines).toBe(1)
  for (const c of now.cells) expect(c.past).toBeLessThan(1)
  expect(v.errors).toEqual([])
})

test('the row grows while text is typed that its cell has not the room for, and goes back with Undo (#1622)', async () => {
  const v = await open(tbl(row(cell('Short', UP) + cell('x') + cell('y'), 40)) + para('after'))
  expect(Math.abs((await look(v)).rows[0] - 40)).toBeLessThan(2)
  await v.selectText('Short', 'end')
  await v.page.keyboard.type(' and then many more words, so that the lines do not all stand in the cell beside one another at this height')
  await v.page.waitForFunction(() => document.querySelector('.de-page .de-turn')?.textContent?.endsWith('this height'))
  await v.page.waitForTimeout(300)
  const now = await look(v)
  expect(now.rows[0]).toBeGreaterThan(55)
  expect(now.rows[0]).toBeLessThan(200)
  expect(now.cells[0].past).toBeLessThan(1)
  for (let i = 0; i < 40 && (await v.page.locator('.de-page .de-turn').textContent())!.trim() !== 'Short'; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect(Math.abs((await look(v)).rows[0] - 40)).toBeLessThan(2)
  expect(v.errors).toEqual([])
})

test('a table in a cell with turned text of its own: the cells of both have their lines (#1622)', async () => {
  const small = (text: string, pr = '') => cell(text, pr).replace('2000', '900')
  const inner = `<w:tbl><w:tblPr>${LINES}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${row(small(LONG, UP) + small('n'), 30)}</w:tbl>`
  const holds = `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}<w:p/></w:tc>`
  const long = cell(`${LONG} ${LONG} ${LONG}`, DOWN)
  const v = await open(tbl(row(holds + long + cell('x'), 20)) + para('between') + tbl(row(long + cell('x') + holds, 20)) + para('between') + tbl(row(holds + cell('x') + cell('y')), row(long + cell('x') + cell('y'), 40)) + para('after'))
  const { rows, cells } = await look(v)
  expect(cells.length).toBe(6)
  for (const c of cells) expect(c.past).toBeLessThan(1.5)
  // (the same whether the table in it stands before or after the turned text)
  expect(Math.abs(rows[0] - rows[2])).toBeLessThan(1)
  // (merged down to a row of exact height: that does not grow, as in the PDF)
  const exact = (x: string) => x.replace('atLeast', 'exact'), long3 = (pr: string) => cell(`${LONG} ${LONG} ${LONG}`, UP + pr)
  const u = await open(tbl(row(long3('<w:vMerge w:val="restart"/>') + cell('x') + cell('y'), 40), exact(row(cell('', '<w:vMerge/>') + cell('x') + cell('y'), 40))) + para('after'))
  for (const h of (await look(u)).rows) expect(Math.abs(h - 40)).toBeLessThan(1)
  // (and in a turned cell: nothing runs off the page)
  const w = await open(tbl(row(holds.replace('</w:tcPr>', `${UP}</w:tcPr>`) + cell('x') + cell('y'), 60)) + para('after'))
  expect(await w.page.evaluate(() => Math.max(...[...document.querySelectorAll('.de-page .de-turn')].map((x) => x.getBoundingClientRect().right)) - document.querySelector('.de-page')!.getBoundingClientRect().right)).toBeLessThan(0)
  expect([...v.errors, ...u.errors, ...w.errors]).toEqual([])
})
