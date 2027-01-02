import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const GRID = [
  ['Item', 'Color', 'Size', null, 'S'],
  ['Shirt', null, null, null, 'M'],
  ['Hat', null, null, null, 'L'],
  ['Sock', null, null, null, null],
]

/** colors typed in the rule, with a message of the file's own; sizes held by cells */
const RULES =
  `<dataValidations count="2">` +
  `<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Color" error="Pick Red, Green or Blue." sqref="B2:B4"><formula1>"Red,Green,Blue"</formula1></dataValidation>` +
  `<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="C2:C4"><formula1>$E$1:$E$3</formula1></dataValidation>` +
  `</dataValidations>`

async function open(opts: { tail?: string; editable?: boolean; texts?: string } = {}) {
  const blob = await book({ sheets: [{ name: 'Data', rows: rows(GRID), tail: opts.tail ?? RULES }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({
    src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`,
    name: 'stock.xlsx',
    editable: opts.editable ?? true,
    onSave: true,
    ...(opts.texts ? { texts: opts.texts } : {}),
  })
}

const button = (v: Viewer) => v.page.locator('.de-list-btn')
const card = (v: Viewer) => v.page.locator('.de-listcard')
const items = (v: Viewer) => card(v).locator('.de-listcard-item').allInnerTexts()
const dialog = (v: Viewer) => v.page.locator('.de-dialog')
/** the cell is selected and what the worker says of it is in: its button shows, or not */
const select = async (v: Viewer, ref: string) => {
  await v.clickCell(ref)
  await v.page.waitForFunction((r) => (document.querySelector('.de-fx') as HTMLElement | null)?.dataset.shown === r, ref, { timeout: 10_000 })
}

describe('xlsx: data validation', () => {
  test('a cell that takes a value of a list has a button: its values open under it, the one picked goes into the cell', async () => {
    const v = await open()
    await select(v, 'A2')
    expect(await button(v).count()).toBe(0)
    await select(v, 'B2')
    await button(v).waitFor()
    expect(await button(v).getAttribute('aria-expanded')).toBe('false')
    await button(v).click()
    await card(v).locator('.de-listcard-item').first().waitFor()
    expect(await items(v)).toEqual(['Red', 'Green', 'Blue'])
    await card(v).getByText('Green').click()
    await card(v).waitFor({ state: 'detached' })
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].some((x) => x.textContent === 'Green'))
    expect(await v.shown('B2')).toBe('Green')
    // the values of cells: as they show, the empty one left out
    await select(v, 'C3')
    await button(v).click()
    await card(v).locator('.de-listcard-item').first().waitFor()
    expect(await items(v)).toEqual(['S', 'M', 'L'])
    // a click on the sheet puts the list away
    await v.clickCell('A4')
    await card(v).waitFor({ state: 'detached' })
    // one step of Undo takes the value back
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => ![...document.querySelectorAll('.de-cell')].some((x) => x.textContent === 'Green'))
    expect(v.errors.filter((e) => !e.includes('[office-engine]'))).toEqual([])
  })

  test('by the keyboard: Alt+Down opens the list, the arrows walk it, Enter takes the value; a value outside the list is refused with the message of the file', async () => {
    const v = await open()
    await select(v, 'B3')
    await v.page.keyboard.press('Alt+ArrowDown')
    await card(v).locator('.de-listcard-item').first().waitFor()
    // a modifier pressed alone (the start of Shift+… or Alt+…) leaves the list open
    await v.page.keyboard.press('Shift')
    await v.page.keyboard.press('Alt')
    expect(await card(v).count()).toBe(1)
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ArrowDown')
    expect(await card(v).locator('.de-listcard-item.on').innerText()).toBe('Green')
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    expect(await v.shown('B3')).toBe('')
    await v.page.keyboard.press('Alt+ArrowDown')
    await card(v).locator('.de-listcard-item').first().waitFor()
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('Enter')
    await card(v).waitFor({ state: 'detached' })
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].some((x) => x.textContent === 'Blue'))
    // opened again, the keys start on the value the cell holds
    await v.page.keyboard.press('Alt+ArrowDown')
    await card(v).locator('.de-listcard-item.on').waitFor()
    expect(await card(v).locator('.de-listcard-item.on').innerText()).toBe('Blue')
    await v.page.keyboard.press('Escape')
    // typed: a value of the list is taken, another is refused and the cell stays as it was
    await v.typeCell('B4', 'Red')
    expect(await v.shown('B4')).toBe('Red')
    await v.typeCell('B4', 'Purple')
    expect(await v.toast()).toBe('Color: Pick Red, Green or Blue.')
    // what was typed is back in its cell, to be put right; Escape lets it go
    await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === 'Purple')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Blue')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B4', 'Blue')
    await v.typeCell('B4', 'Purple')
    await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === 'Purple')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(100)
    expect(await v.shown('B4')).toBe('Blue')
    await v.typeCell('C4', 'xl')
    expect(await v.toast()).toBe('This cell takes a value of its list only.')
    // a click elsewhere is not called back a second time
    await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === 'xl')
    await select(v, 'A1')
    await v.page.waitForTimeout(150)
    expect(await v.page.locator('.de-fx-ref').innerText()).toBe('A1')
    expect(await v.shown('C4')).toBe('')
  })

  test('a formula over a limit of Excel is not entered: it is said why, and it is back in its cell', async () => {
    const v = await open({ tail: '' })
    const long = `=LEN({"${'y'.repeat(256)}"})`
    await v.typeCell('C4', long)
    expect(await v.toast()).toBe('A text inside a formula can be 255 characters long at most, Excel’s limit.')
    await v.page.waitForFunction((s) => (document.activeElement as HTMLTextAreaElement | null)?.value === s, long)
    // one that is not in an array is taken, and written in two parts
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.insertText(`=LEN("${'y'.repeat(256)}")`)
    await v.page.keyboard.press('Enter')
    await v.waitShown('C4', '256')
    expect(await v.formula('C4')).toBe(`=LEN("${'y'.repeat(255)}"&"y")`)
  })

  test('the Data validation dialog gives the selected cells a list, edits it and takes it away; the file is saved with it', async () => {
    const v = await open({ tail: '' })
    await v.selectRange('B2', 'B4')
    const p = await v.cellPoint('B3')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').getByText('Data validation…').click()
    await dialog(v).waitFor()
    expect(await dialog(v).locator('.de-dialog-label').innerText()).toBe('List of values for B2:B4')
    // nothing to remove yet, nothing to apply without a value
    expect(await dialog(v).getByText('Remove validation').count()).toBe(0)
    await dialog(v).locator('textarea').fill('Small\nLarge, Huge')
    await dialog(v).locator('.de-btn-primary').click()
    await dialog(v).waitFor({ state: 'detached' })
    await button(v).waitFor()
    await button(v).click()
    await card(v).locator('.de-listcard-item').first().waitFor()
    expect(await items(v)).toEqual(['Small', 'Large', 'Huge'])
    await v.page.keyboard.press('Escape')
    await v.typeCell('B2', 'Tiny')
    expect(await v.toast()).toBe('This cell takes a value of its list only.')
    const saved = await v.save()
    const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(saved.bytes)])))
    expect(await zip.text('xl/worksheets/sheet1.xml')).toContain(
      '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B4"><formula1>"Small,Large,Huge"</formula1></dataValidation></dataValidations>',
    )
    // the toolbar opens it on the list the cell has: made a list of cells that lets other values in
    await select(v, 'B3')
    await v.btn('Data validation').click()
    await dialog(v).waitFor()
    expect(await dialog(v).locator('textarea').inputValue()).toBe('Small\nLarge\nHuge')
    await dialog(v).getByText('Values held by cells').click()
    await dialog(v).locator('input:not([type])').fill('$E$1:$E$3')
    await dialog(v).getByText('Reject other values').click()
    await dialog(v).locator('.de-btn-primary').click()
    await dialog(v).waitFor({ state: 'detached' })
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('Alt+ArrowDown')
    await card(v).locator('.de-listcard-item').first().waitFor()
    expect(await items(v)).toEqual(['S', 'M', 'L'])
    await v.page.keyboard.press('Escape')
    await v.typeCell('B3', 'Tiny')
    expect(await v.shown('B3')).toBe('Tiny')
    // taken away: no button
    await select(v, 'B4')
    await button(v).waitFor()
    await v.btn('Data validation').click()
    await dialog(v).getByText('Remove validation').click()
    await dialog(v).waitFor({ state: 'detached' })
    await button(v).waitFor({ state: 'detached' })
    // B3 still has its list: the validation was taken from the cell selected only
    await select(v, 'B3')
    await button(v).waitFor()
    expect(v.errors.filter((e) => !e.includes('[office-engine]'))).toEqual([])
  })

  test('a source that names no cells is refused: the dialog stays and says so, and is applied once it is put right', async () => {
    const v = await open({ tail: '' })
    await select(v, 'B2')
    await v.btn('Data validation').click()
    await dialog(v).waitFor()
    await dialog(v).getByText('Values held by cells').click()
    await dialog(v).locator('input:not([type])').fill('Small Large')
    await dialog(v).locator('.de-btn-primary').click()
    expect(await dialog(v).getByRole('alert').innerText()).toContain('range')
    await dialog(v).locator('input:not([type])').fill('$E$1:$E$3')
    await dialog(v).locator('.de-btn-primary').click()
    await dialog(v).waitFor({ state: 'detached' })
    await button(v).waitFor()
    await button(v).click()
    await card(v).locator('.de-listcard-item').first().waitFor()
    expect(await items(v)).toEqual(['S', 'M', 'L'])
    expect(v.errors.filter((e) => !e.includes('[office-engine]'))).toEqual([])
  })

  test('a view that cannot edit has no list button', async () => {
    const v = await open({ editable: false })
    await select(v, 'B2')
    expect(await button(v).count()).toBe(0)
    await v.page.keyboard.press('Alt+ArrowDown')
    await v.page.waitForTimeout(200)
    expect(await card(v).count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('in German', async () => {
    const v = await open({ texts: 'de' })
    await select(v, 'B2')
    await button(v).waitFor()
    expect(await button(v).getAttribute('aria-label')).toBe('Aus der Liste wählen')
    await v.btn('Datenüberprüfung').click()
    await dialog(v).waitFor()
    expect(await dialog(v).locator('.de-dialog-title').innerText()).toBe('Datenüberprüfung')
    expect(await dialog(v).locator('.de-dialog-label').innerText()).toBe('Werteliste für B2')
    expect(await dialog(v).locator('textarea').inputValue()).toBe('Red\nGreen\nBlue')
    expect(await dialog(v).getByText('Andere Werte ablehnen').count()).toBe(1)
    expect(await dialog(v).getByText('Überprüfung entfernen').count()).toBe(1)
    await v.page.keyboard.press('Escape')
    await dialog(v).waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
    // a refusal: in the language of the view, but for a message of the file
    await v.typeCell('C4', 'xl')
    expect(await v.toast()).toBe('Diese Zelle nimmt nur einen Wert aus ihrer Liste an.')
    await v.typeCell('B4', 'Purple')
    await v.page.getByText('Color: Pick Red, Green or Blue.').waitFor()
  })
})
