/** Cut cells pasted over cells a formula reads: the formula follows its own and lets go of the others (#1585) */
import { expect, test } from 'bun:test'
import { book, rows, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const grid = [1, 2, 3, 4, 5, 6].map((n) => [null, n, null, n === 1 ? { f: 'SUM(B1:B6)', v: 21 } : n === 2 ? { f: 'B6', v: 6 } : null])
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(grid) }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'b.xlsx', editable: true, onSave: true })
}
const move = async (v: Viewer, from: string, to: string, put: string) => {
  await v.selectRange(from, to)
  await v.page.keyboard.press('ControlOrMeta+x')
  await v.page.locator('.de-taken').first().waitFor()
  await v.clickCell(put)
  await v.page.keyboard.press('ControlOrMeta+v')
}
const saved = async (v: Viewer) => [...(await (await unzip(new Blob([(await v.save()).bytes as Uint8Array<ArrayBuffer>]))).text('xl/worksheets/sheet1.xml')).matchAll(/<f>([^<]*)</g)].map((m) => m[1])

test('most of a range pasted over the rest of it: the sum is of the cells where they are now', async () => {
  const v = await open()
  await v.waitShown('D1', '21')
  await move(v, 'B1', 'B5', 'B4')
  await v.waitShown('D1', '15')
  await v.waitShown('D2', '#REF!')
  await v.waitShown('B8', '5')
  expect([await v.formula('D1'), await v.formula('D2')]).toEqual(['=SUM(B4:B8)', '=#REF!'])
  expect(await saved(v)).toEqual(['SUM(B4:B8)', '#REF!'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('D1', '21')
  await v.waitShown('D2', '6')
  expect([await v.formula('D1'), await v.formula('D2')]).toEqual(['=SUM(B1:B6)', '=B6'])
  await v.page.keyboard.press('ControlOrMeta+y')
  await v.waitShown('D1', '15')
  expect(v.errors).toEqual([])
})

test('other cells pasted over the end of a range: the sum is of what is left', async () => {
  const v = await open()
  await v.typeCell('A1', '100')
  await v.typeCell('A2', '200')
  await move(v, 'A1', 'A2', 'B5')
  await v.waitShown('D1', '10')
  await v.waitShown('D2', '#REF!')
  await v.waitShown('B6', '200')
  expect(await saved(v)).toEqual(['SUM(B1:B4)', '#REF!'])
  expect(v.errors).toEqual([])
})
