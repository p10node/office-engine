/** The right edge of a merged cell on the screen: that of its last cell, and the box of a cell merged here stays whole */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const SIDES = ['left', 'right', 'top', 'bottom']
const line = (...sides: string[]) => `<border>${SIDES.map((s) => (sides.includes(s) ? `<${s} style="medium"><color rgb="FFC00000"/></${s}>` : `<${s}/>`)).join('')}</border>`
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  `<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="3"><border/>${line('left', 'right')}${line(...SIDES)}</borders>` +
  `<cellXfs count="4">${[[0, 0], [1, 0], [2, 0], [0, 1]].map(([b, f]) => `<xf numFmtId="0" fontId="${f}" fillId="0" borderId="${b}"/>`).join('')}</cellXfs></styleSheet>`

test('no line at the right of a merged cell whose last cell has none; a boxed cell merged with the ones beside it stays a box', async () => {
  const file = await book({ sheets: [{ name: 'S', rows: rows([[], [null, { s: 1, v: 'Quarterly report' }, { s: 3 }, { s: 3 }, { s: 3 }], [], [null, { s: 2, v: 'box' }, { s: 3 }, { s: 3 }], [], [null, { s: 2, v: 'alone' }]]), tail: '<mergeCells count="2"><mergeCell ref="B2:E2"/><mergeCell ref="B6:D6"/></mergeCells>' }], styles: STYLES })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'merged.xlsx', editable: true })
  /** which sides of the cells `from` to `to` of a row have a red line */
  const around = (from: string, to: string, row: string) =>
    v.page.evaluate(([from, to, row]) => {
      const head = (kind: string, s: string) => [...document.querySelectorAll(kind)].find((h) => h.textContent === s)!.getBoundingClientRect()
      const [a, b, r] = [head('.de-head-c', from), head('.de-head-c', to), head('.de-head-r', row)]
      const lines = [...document.querySelectorAll('.de-bd')].map((el) => ({ b: el.getBoundingClientRect(), css: getComputedStyle(el) }))
      const y = r.top + r.height / 2
      const red = (px: number, py: number) => lines.some(({ b, css }) => px >= b.left - 2 && px <= b.right + 2 && py >= b.top - 2 && py <= b.bottom + 2 && [css.borderTopColor, css.borderLeftColor].includes('rgb(192, 0, 0)'))
      return [['left', a.left, y], ['right', b.right, y], ['top', b.left + 5, r.top], ['bottom', b.left + 5, r.bottom]].filter(([, px, py]) => red(px as number, py as number)).map(([s]) => s).join(' ')
    }, [from, to, row])
  const until = async (want: string, row = '4') => {
    let got = ''
    for (let i = 0; i < 60 && (got = await around('B', 'D', row)) !== want; i++) await v.page.waitForTimeout(50)
    expect(got).toBe(want)
  }
  await v.page.locator('.de-ebar').waitFor()
  await until('left')
  expect(await around('B', 'E', '2')).toBe('left')
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type('B4:D4')
  await v.page.keyboard.press('Enter')
  await v.btn('Merge cells').click()
  await v.page.getByText('Merge all', { exact: true }).click()
  await until('left right top bottom')
  await v.page.keyboard.press('ControlOrMeta+z')
  await until('left')
  await v.page.keyboard.press('ControlOrMeta+y')
  await until('left right top bottom')
  // a box whose other cells are not in the file, made bold: they are there now, and have its lines
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type('B6')
  await v.page.keyboard.press('Enter')
  await until('left right top bottom', '6')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].some((el) => el.textContent === 'alone' && getComputedStyle(el).fontWeight === '700'))
  await until('left right top bottom', '6')
  expect(v.errors).toEqual([])
})
