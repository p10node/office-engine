/** A workbook whose Normal style has a fill: the whole sheet has it, but for the cells that say otherwise (#1598) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const solid = (rgb: string) => `<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/></patternFill></fill>`
const styles = (normal: number) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  `<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${solid('DDEBF7')}${solid('FFFF00')}</fills><borders count="1"><border/></borders>` +
  `<cellXfs count="3">${[normal, 3, 0].map((f) => `<xf numFmtId="0" fontId="0" fillId="${f}" borderId="0"/>`).join('')}</cellXfs></styleSheet>`

const BLUE = 'rgb(221, 235, 247)'
const YELLOW = 'rgb(255, 255, 0)'

test('empty places show the fill of the Normal style, far down too; a cell without a fill and one with its own do not', async () => {
  const open = async (normal: number) => {
    const file = await book({ sheets: [{ name: 'S', head: '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>', rows: rows([[{ s: 0, v: 'a' }, { s: 1, v: 'b' }, { s: 2, v: 'c' }], [null, null, null, 'd']]) }], styles: styles(normal) })
    return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'normal.xlsx', editable: true })
  }
  const v = await open(2)
  /** the color a place shows: that of the cell painted there ('' for none) */
  const color = (col: string, row: string) =>
    v.page.evaluate(([col, row]) => {
      const head = (kind: string, s: string) => [...document.querySelectorAll(kind)].find((h) => h.textContent === s)?.getBoundingClientRect()
      const [c, r] = [head('.de-head-c', col), head('.de-head-r', row)]
      if (!c || !r) return 'not shown'
      const [x, y] = [c.left + c.width / 2, r.top + r.height / 2]
      const cell = [...document.querySelectorAll('.de-cell, .de-cell-fill')].map((el) => ({ el, b: el.getBoundingClientRect() })).filter(({ b }) => x > b.left && x < b.right && y > b.top && y < b.bottom).pop()
      const bg = cell ? getComputedStyle(cell.el).backgroundColor : ''
      return bg === 'rgba(0, 0, 0, 0)' ? '' : bg
    }, [col, row])
  const until = async (col: string, row: string, want: string) => {
    let got = ''
    for (let i = 0; i < 60 && (got = await color(col, row)) !== want; i++) await v.page.waitForTimeout(50)
    expect(`${col}${row} ${got}`).toBe(`${col}${row} ${want}`)
  }
  await v.page.locator('.de-ebar').waitFor()
  await until('A', '1', BLUE)
  await until('B', '1', YELLOW)
  await until('C', '1', '')
  for (const [c, r] of [['D', '1'], ['A', '2'], ['D', '2'], ['F', '9']]) await until(c, r, BLUE)
  // (all the empty places of a pane in a few elements: one for each made the scrolling slow)
  expect(await v.page.locator('.de-cell').count()).toBeLessThan(12)
  expect(await v.page.locator('.de-cell-fill').count()).toBeLessThan(12)
  // a cell typed into keeps it, one whose fill is taken off has none
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type('B4')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('typed')
  await v.page.keyboard.press('Enter')
  await v.page.getByText('typed', { exact: true }).first().waitFor()
  await until('B', '4', BLUE)
  // far below the last row of the file
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type('C5000')
  await v.page.keyboard.press('Enter')
  await until('C', '5000', BLUE)
  await until('A', '1', BLUE)
  expect(v.errors).toEqual([])
})
