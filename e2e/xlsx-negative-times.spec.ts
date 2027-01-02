/** a negative time is shown with its sign, in a workbook that counts its days from 1904 (#1291) and in any other, and is typed so (#1227) */
import { expect, test } from 'bun:test'
import { book, rows, type CellSpec } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="20" applyNumberFormat="1"/></cellXfs></styleSheet>'
const open = async (date1904: string) => {
  const t = (v: number): CellSpec => ({ s: 1, v })
  const blob = await book({ styles: STYLES, pr: `date1904="${date1904}"`, sheets: [{ name: 'S', rows: rows([[t(0.25), t(0.28125), { s: 1, f: 'A1-B1', v: -0.03125 }]]) }] })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
}

test('hours worked minus hours planned, in both date systems', async () => {
  const v = await open('1')
  await v.waitShown('C1', '-0:45')
  await v.typeCell('B1', '7:00')
  await v.waitShown('C1', '-1:00')
  expect(v.errors).toEqual([])
  const old = await open('0')
  await old.waitShown('B1', '6:45')
  await old.waitShown('C1', '-0:45')
  await old.typeCell('A3', '-1:30')
  await old.typeCell('A4', '0:30')
  await old.typeCell('A5', '=SUM(A3:A4)*24')
  await old.waitShown('A3', '-1:30')
  await old.waitShown('A5', '-1')
  expect(old.errors).toEqual([])
})

for (const date1904 of ['1', '0']) test(`edited it starts as that time, counted from ${date1904 === '1' ? 1904 : 1900}`, async () => {
  const v = await open(date1904)
  await v.typeCell('A1', '-0.03125')
  await v.waitShown('A1', '-0:45')
  const edit = async (...keys: string[]) => {
    await v.clickCell('A1')
    await v.page.keyboard.press('F2')
    // (the value is asked of the worker)
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === '-0:45')
    for (const k of [...keys, 'Enter']) await v.page.keyboard.press(k)
  }
  await edit()
  await v.page.waitForSelector('textarea.de-cell-edit', { state: 'detached' })
  expect(await v.shown('A1')).toBe('-0:45')
  await edit('Backspace', '3')
  await v.waitShown('A1', '-0:43')
  expect(v.errors).toEqual([])
})
