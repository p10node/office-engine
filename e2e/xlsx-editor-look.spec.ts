/** the text of a cell keeps its font, its colors and its place while it is edited (#1929) */
import { expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="3"><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font><font><b/><i/><sz val="20"/><color rgb="FFFF0000"/><name val="Georgia"/></font><font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/></patternFill></fill></fills>
<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="4"><xf/><xf fontId="1" applyFont="1"/><xf fontId="2" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="right"/></xf><xf fontId="2" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf></cellXfs>
<dxfs count="1"><dxf><font><b/><color rgb="FFFFFFFF"/></font><fill><patternFill><bgColor rgb="FFC00000"/></patternFill></fill></dxf></dxfs></styleSheet>`
const open = async () => {
  const rows = `<row r="1"><c r="A1" t="inlineStr"><is><t>word</t></is></c></row><row r="2"><c r="B2" s="1" t="inlineStr"><is><t>Big</t></is></c></row>
<row r="4" ht="60" customHeight="1"><c r="B4" s="2" t="str"><f>A1</f><v>right</v></c><c r="D4" s="3" t="str"><f>A1</f><v>middle</v></c></row><row r="5"><c r="B5"><v>99</v></c></row>`
  const tail = '<conditionalFormatting sqref="B5"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>50</formula></cfRule></conditionalFormatting>'
  const blob = await book({ sheets: [{ name: 'S', head: '<cols><col min="2" max="4" width="16" customWidth="1"/></cols>', rows, tail }], styles: STYLES })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
}
/** how the text of an element is set */
const look = (v: Viewer, selector: string, text?: string) =>
  (text === undefined ? v.page.locator(selector) : v.page.locator(selector).filter({ hasText: new RegExp(`^${text}$`) })).first().evaluate((el) => {
    const { fontFamily, fontSize, fontWeight, fontStyle, color } = getComputedStyle(el)
    return { fontFamily, fontSize, fontWeight, fontStyle, color }
  })
const edit = async (v: Viewer, ref: string) => {
  await v.clickCell(ref)
  await v.page.keyboard.press('F2')
  await v.page.locator('textarea.de-cell-edit').waitFor()
}

test('in the font, the size, the bold and the color of the cell, seen whole as it grows', async () => {
  const v = await open()
  const cell = await look(v, '.de-cell', 'Big')
  expect(cell).toMatchObject({ fontWeight: '700', fontStyle: 'italic', color: 'rgb(255, 0, 0)' })
  const bar = await look(v, '.de-fx-input')
  await edit(v, 'B2')
  expect(await look(v, 'textarea.de-cell-edit')).toEqual(cell)
  await v.page.keyboard.type('ger than it was, and than its cell')
  await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value.endsWith('cell'))
  // (what it is measured in has the same font: nothing of it is out of sight)
  expect(await look(v, '.de-cell-ruler')).toEqual(cell)
  expect(await v.page.locator('textarea.de-cell-edit').evaluate((el) => [el.scrollWidth - el.clientWidth, el.scrollHeight - el.clientHeight].map((x) => x > 1))).toEqual([false, false])
  // (the formula bar keeps its own)
  expect(await look(v, '.de-fx-input')).toEqual(bar)
  await v.page.keyboard.press('Enter')
  await v.waitShown('B2', 'Bigger than it was, and than its cell')
  expect(v.errors).toEqual([])
})

test('a formula on a dark fill: white text and colored references on that fill, where the cell has its text', async () => {
  const v = await open()
  /** the right edge, the middle and the foot of a text */
  const at = (selector: string, text: string) =>
    v.page.locator(selector).filter({ hasText: text }).first().evaluate((el) => {
      const range = document.createRange()
      range.selectNodeContents(el)
      const b = range.getBoundingClientRect()
      return { right: b.right, middle: (b.left + b.right) / 2, foot: b.bottom }
    })
  const places = [await at('.de-cell', 'right'), await at('.de-cell', 'middle')]
  for (const [i, ref] of ['B4', 'D4'].entries()) {
    await edit(v, ref)
    const colors = await v.page.evaluate(() => {
      const [field, layer] = [document.querySelector('textarea.de-cell-edit')!, document.querySelector('.de-cell-hl')!]
      const of = (el: Element) => getComputedStyle(el)
      return { letters: of(field).color, caret: of(field).caretColor, over: of(field).backgroundColor, fill: of(layer).backgroundColor, reference: of(layer.querySelector('span')!).color !== of(layer).color }
    })
    expect(colors).toEqual({ letters: 'rgba(0, 0, 0, 0)', caret: 'rgb(255, 255, 255)', over: 'rgba(0, 0, 0, 0)', fill: 'rgb(31, 56, 100)', reference: true })
    expect(await look(v, '.de-cell-hl')).toMatchObject({ fontSize: '18.6667px', fontWeight: '700', color: 'rgb(255, 255, 255)' })
    const [was, is] = [places[i], await at('.de-cell-hl', '=A1')]
    expect(Math.abs(is.foot - was.foot)).toBeLessThan(3)
    expect(i ? Math.abs(is.middle - was.middle) : Math.abs(is.right - was.right)).toBeLessThan(3)
    await v.page.keyboard.press('Escape')
  }
  expect(v.errors).toEqual([])
})

test('a cell that a rule colors is edited in those colors', async () => {
  const v = await open()
  await edit(v, 'B5')
  expect(await look(v, 'textarea.de-cell-edit')).toMatchObject({ fontWeight: '700', color: 'rgb(255, 255, 255)' })
  expect(await v.page.locator('textarea.de-cell-edit').evaluate((el) => getComputedStyle(el).backgroundColor)).toBe('rgb(192, 0, 0)')
  expect(v.errors).toEqual([])
})
