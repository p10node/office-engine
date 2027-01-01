/** The lines of a conditional format beside cells that have borders of their own: all of them show on the screen */
import { expect, test } from 'bun:test'
import { book, rows, type CellSpec } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const SIDES = ['left', 'right', 'top', 'bottom']
const box = (rgb: string, sides = SIDES) => `<border>${SIDES.map((s) => (sides.includes(s) ? `<${s} style="thin"><color rgb="FF${rgb}"/></${s}>` : `<${s}/>`)).join('')}</border>`
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  `<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="2"><border/>${box('BFBFBF')}</borders>` +
  `<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/></cellXfs>` +
  `<dxfs count="2"><dxf>${box('FF0000', ['left', 'right'])}</dxf><dxf>${box('FF0000')}</dxf></dxfs></styleSheet>`

test('a red column and a red box in a sheet of gray lines are red on both sides, also when a value makes them', async () => {
  const cells: (CellSpec | null)[][] = [[5, 6, 7, 8, 9], ...Array.from({ length: 4 }, () => Array.from({ length: 5 }, () => ({ s: 1 }) as CellSpec))]
  cells[4][1] = { s: 1, v: 'x' }
  const rule = (ref: string, dxf: number, f: string) => `<conditionalFormatting sqref="${ref}"><cfRule type="expression" dxfId="${dxf}" priority="${dxf + 1}"><formula>${f}</formula></cfRule></conditionalFormatting>`
  const file = await book({ sheets: [{ name: 'S', rows: rows(cells), tail: rule('A2:E3', 0, 'A$1=7') + rule('A5:E5', 1, 'A5="x"') }], styles: STYLES })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'rules.xlsx', editable: true })
  /** the color on each side of a cell: left, right, top, bottom */
  const around = (at: string) =>
    v.page.evaluate(([col, row]) => {
      const head = (kind: string, s: string) => [...document.querySelectorAll(kind)].find((h) => h.textContent === s)!.getBoundingClientRect()
      const [c, r] = [head('.de-head-c', col), head('.de-head-r', row)]
      const lines = [...document.querySelectorAll('.de-bd')].map((el) => ({ b: el.getBoundingClientRect(), css: getComputedStyle(el) }))
      const [x, y] = [c.left + c.width / 2, r.top + r.height / 2]
      return [[c.left, y], [c.right, y], [x, r.top], [x, r.bottom]].map(([px, py]) => {
        const on = lines.filter(({ b }) => px >= b.left - 2 && px <= b.right + 2 && py >= b.top - 2 && py <= b.bottom + 2)
        return on.map((l) => ([l.css.borderTopColor, l.css.borderLeftColor, l.css.backgroundColor].includes('rgb(255, 0, 0)') ? 'red' : 'gray')).join('+') || '-'
      }).join(' ')
    }, [at[0], at.slice(1)])
  const until = async (at: string, want: string) => {
    let got = ''
    for (let i = 0; i < 60 && (got = await around(at)) !== want; i++) await v.page.waitForTimeout(50)
    expect(`${at} ${got}`).toBe(`${at} ${want}`)
  }
  await v.page.locator('.de-ebar').waitFor()
  await until('C2', 'red red gray gray')
  await until('C3', 'red red gray gray')
  await until('B5', 'red red red red')
  await until('D5', 'gray gray gray gray')
  // the box goes with the value it is for, and comes with one
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type('D5')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('x')
  await v.page.keyboard.press('Enter')
  await until('D5', 'red red red red')
  await v.page.keyboard.press('ControlOrMeta+z')
  await until('D5', 'gray gray gray gray')
  await until('B5', 'red red red red')
  expect(v.errors).toEqual([])
})
