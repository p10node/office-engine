/** Undo and redo show what they change: the sheet and the cells in a workbook; in a document, one place at a time. */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const url = async (blob: Blob, type: string) => `data:application/vnd.openxmlformats-officedocument.${type};base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`

describe('a workbook', () => {
  const open = async () => {
    const grid = Array.from({ length: 80 }, (_, i) => [`r${i + 1}`])
    const blob = await book({ sheets: [{ name: 'One', rows: rows(grid) }, { name: 'Two', rows: rows([['two']]) }] })
    const v = await viewer({ src: await url(blob, 'spreadsheetml.sheet'), name: 'two.xlsx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.waitShown('A1', 'r1')
    return v
  }
  const tab = (v: Viewer, name: string) => v.page.locator('.de-tab[role=tab]', { hasText: name })
  const at = async (v: Viewer, sheet: string, ref: string) => {
    await v.page.waitForFunction(([s, r]) => document.querySelector('.de-tab[role=tab][aria-selected=true]')?.textContent?.trim() === s && document.querySelector('.de-fx-ref')?.textContent?.trim() === r, [sheet, ref] as const)
  }
  const undo = (v: Viewer) => v.page.keyboard.press('ControlOrMeta+z')
  const redo = (v: Viewer) => v.page.keyboard.press('ControlOrMeta+Shift+z')

  test('undo and redo go to the sheet and the cell they change', async () => {
    const v = await open()
    await v.typeCell('B1', 'first')
    await v.typeCell('B20', 'second')
    await tab(v, 'Two').click()
    await v.waitShown('A1', 'two')
    await v.clickCell('A1')
    await undo(v)
    await at(v, 'One', 'B20')
    expect(await v.shown('B20')).toBe('')
    expect(await v.shown('B1')).toBe('first')
    // the keys are still the grid's: the next one goes on
    await undo(v)
    await at(v, 'One', 'B1')
    expect(await v.shown('B1')).toBe('')
    await redo(v)
    await at(v, 'One', 'B1')
    expect(await v.shown('B1')).toBe('first')
    // the sheet shown again later keeps the cell selected then
    await v.clickCell('C5')
    await tab(v, 'Two').click()
    await v.waitShown('A1', 'two')
    await tab(v, 'One').click()
    await v.waitShown('A1', 'r1')
    await at(v, 'One', 'C5')
    expect(v.errors).toEqual([])
  })

  test('a cell out of view of a sheet not shown is scrolled to', async () => {
    const v = await open()
    await v.page.keyboard.press('Control+End')
    await at(v, 'One', 'A80')
    await v.page.keyboard.type('changed')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press('Control+Home')
    await tab(v, 'Two').click()
    await v.waitShown('A1', 'two')
    await undo(v)
    await at(v, 'One', 'A80')
    await v.waitShown('A80', 'r80')
    expect(v.errors).toEqual([])
  })

  test('a cell out of view is scrolled to', async () => {
    const v = await open()
    await v.page.keyboard.press('Control+End')
    await at(v, 'One', 'A80')
    await v.page.keyboard.type('changed')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press('Control+Home')
    await at(v, 'One', 'A1')
    await v.waitShown('A1', 'r1')
    await undo(v)
    await at(v, 'One', 'A80')
    await v.waitShown('A80', 'r80')
    expect(v.errors).toEqual([])
  })

  test('undos sent one after the other end on the sheet of the last one', async () => {
    const v = await open()
    await v.typeCell('B2', 'first')
    await tab(v, 'Two').click()
    await v.waitShown('A1', 'two')
    await v.typeCell('A3', 'second')
    await tab(v, 'One').click()
    await v.waitShown('A1', 'r1')
    await v.clickCell('C5')
    await undo(v)
    await undo(v)
    await at(v, 'One', 'B2')
    expect(await v.shown('B2')).toBe('')
    await tab(v, 'Two').click()
    await v.waitShown('A1', 'two')
    expect(await v.shown('A3')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('a format of a whole column taken back selects the column as its header does', async () => {
    const v = await open()
    await v.page.locator('.de-head-c').filter({ hasText: /^B$/ }).first().click()
    const ref = () => v.page.locator('.de-fx-ref').innerText()
    const picked = await ref()
    await v.page.keyboard.press('ControlOrMeta+b')
    await v.page.waitForTimeout(150)
    await v.clickCell('C9')
    await undo(v)
    await at(v, 'One', picked.trim())
    expect(v.errors).toEqual([])
  })

  test('a format taken back selects its range; an inserted row leaves the selection', async () => {
    const v = await open()
    await v.selectRange('A2', 'B4')
    await v.page.keyboard.press('ControlOrMeta+b')
    await v.page.waitForTimeout(150)
    await v.clickCell('C9')
    await undo(v)
    await at(v, 'One', 'A2:B4')
    await v.clickCell('A6')
    await v.page.locator('.de-head-r').filter({ hasText: /^3$/ }).first().click({ button: 'right' })
    await v.page.locator('.de-ctx [role=menuitem]', { hasText: 'Insert 1 row above' }).click()
    await v.waitShown('A4', 'r3')
    await v.clickCell('B9')
    await undo(v)
    await v.waitShown('A4', 'r4')
    await at(v, 'One', 'B9')
    expect(v.errors).toEqual([])
  })
})

test('a document: text typed after a click elsewhere in the paragraph is undone on its own', async () => {
  const v = await viewer({ src: await url(await bareDocx(para('Alpha bravo charlie')), 'wordprocessingml.document'), name: 'a.docx', editable: true })
  const p = v.page.locator('.de-page-inner p, .de-page-inner [data-pa]').filter({ hasText: 'Alpha' }).first()
  const text = () => p.innerText().then((t) => t.trim())
  await p.click()
  await v.page.keyboard.press('Home')
  for (let i = 0; i < 5; i++) await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('111')
  await v.page.keyboard.press('End')
  await v.page.keyboard.type('222')
  expect(await text()).toBe('Alpha111 bravo charlie222')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(150)
  expect(await text()).toBe('Alpha111 bravo charlie')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(150)
  expect(await text()).toBe('Alpha bravo charlie')
  expect(v.errors).toEqual([])
})
