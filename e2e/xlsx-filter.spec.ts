import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const GRID = [
  ['Fruit', 'Color', 'Qty'],
  ['Apple', 'Red', 3],
  ['Banana', 'Yellow', 12],
  ['Cherry', 'Red', 40],
  ['Lemon', 'Yellow', 5],
  ['Lime', 'Green', 7],
  ['Plum', null, 2],
]

/** a table of fruit; `tail`: what follows its rows in the file (a filter) */
async function open(opts: { tail?: string; editable?: boolean; texts?: string; hidden?: number[] } = {}) {
  let xml = rows(GRID)
  for (const r of opts.hidden ?? []) xml = xml.replace(`<row r="${r}">`, `<row r="${r}" hidden="1">`)
  const blob = await book({ sheets: [{ name: 'Data', rows: xml, tail: opts.tail }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({
    src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`,
    name: 'fruit.xlsx',
    editable: opts.editable ?? true,
    onSave: true,
    ...(opts.texts ? { texts: opts.texts } : {}),
  })
}

const card = (v: Viewer) => v.page.locator('.de-filtercard')
const button = (v: Viewer, col: number) => v.page.locator(`.de-filter-btn[data-filter-col="${col}"]`)
/** the rows that show (by their headers), of the first eight */
const rowsShown = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-head-r')].map((x) => Number(x.textContent)).filter((n) => n <= 8).sort((a, b) => a - b))
/** the values the open list offers, with their checks */
const items = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll<HTMLLabelElement>('.de-filtercard-item')].map((x) => [x.innerText.trim(), x.querySelector('input')!.checked] as [string, boolean]))
const check = (v: Viewer, text: string) => v.page.locator('.de-filtercard-item', { hasText: text }).locator('input')

describe('xlsx: filter', () => {
  test('the Filter button puts a filter on the table; a column list hides the rows of the values unchecked; Undo shows them', async () => {
    const v = await open()
    await v.clickCell('B3')
    expect(await v.page.locator('.de-filter-btn').count()).toBe(0)
    await v.btn('Filter').click()
    await button(v, 0).waitFor()
    expect(await v.page.locator('.de-filter-btn').count()).toBe(3)
    expect(await v.btn('Filter').getAttribute('aria-pressed')).toBe('true')
    await button(v, 1).click()
    await card(v).locator('.de-filtercard-item').first().waitFor()
    expect(await items(v)).toEqual([['(Select all)', true], ['Green', true], ['Red', true], ['Yellow', true], ['(Blanks)', true]])
    // the search has the keyboard
    expect(await v.page.evaluate(() => document.activeElement?.className)).toBe('de-filtercard-search')
    await check(v, '(Select all)').click()
    // nothing checked: nothing to filter by
    expect(await card(v).locator('.de-btn-primary').isDisabled()).toBe(true)
    await check(v, 'Red').click()
    await check(v, '(Blanks)').click()
    await card(v).locator('.de-btn-primary').click()
    await card(v).waitFor({ state: 'detached' })
    await v.page.waitForFunction(() => document.querySelector('.de-filter-btn.on'))
    expect(await rowsShown(v)).toEqual([1, 2, 4, 7, 8])
    expect(await button(v, 1).getAttribute('class')).toContain('on')
    expect(await button(v, 0).getAttribute('class')).not.toContain('on')
    // the list of another column: the values of the rows that show
    await button(v, 0).click()
    await card(v).locator('.de-filtercard-item').first().waitFor()
    expect((await items(v)).map((x) => x[0])).toEqual(['(Select all)', 'Apple', 'Cherry', 'Plum'])
    // Escape puts it away, and the keyboard is the grid's again
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    expect(await rowsShown(v)).toEqual([1, 2, 4, 7, 8])
    // one step of Undo: the rows and the mark together
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-filter-btn.on'))
    expect(await rowsShown(v)).toEqual([1, 2, 3, 4, 5, 6, 7, 8])
    expect(await v.page.locator('.de-filter-btn').count()).toBe(3)
    expect(v.errors).toEqual([])
  })

  test('by the keyboard: Alt+Down opens the list of the header cell, the search narrows it, Enter filters; the file is saved with the filter', async () => {
    const v = await open()
    await v.clickCell('A1')
    await v.page.keyboard.press('ControlOrMeta+Shift+l')
    await button(v, 1).waitFor()
    await v.clickCell('B1')
    await v.page.keyboard.press('Alt+ArrowDown')
    await card(v).locator('.de-filtercard-item').first().waitFor()
    await v.page.keyboard.type('ye')
    expect(await items(v)).toEqual([['(Select all)', true], ['Yellow', true]])
    await v.page.keyboard.press('Enter')
    await card(v).waitFor({ state: 'detached' })
    await v.page.waitForFunction(() => document.querySelector('.de-filter-btn.on'))
    expect(await rowsShown(v)).toEqual([1, 3, 5, 8])
    // what is typed next goes to the cell: the keyboard is back with the grid
    await v.page.keyboard.type('Colour')
    await v.page.keyboard.press('Enter')
    expect(await v.shown('B1')).toBe('Colour')
    const saved = await v.save()
    const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(saved.bytes)])))
    const xml = await zip.text('xl/worksheets/sheet1.xml')
    expect(xml).toContain('<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="Yellow"/></filters></filterColumn></autoFilter>')
    expect([...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))).toEqual([2, 4, 6, 7])
    // the context menu takes the filter off: every row shows
    await v.clickCell('A3')
    const p = await v.cellPoint('A3')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').getByText('Remove filter').click()
    await v.page.waitForFunction(() => !document.querySelector('.de-filter-btn'))
    expect(await rowsShown(v)).toEqual([1, 2, 3, 4, 5, 6, 7, 8])
    expect(v.errors).toEqual([])
  })

  const FILE = `<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="Red"/></filters></filterColumn></autoFilter>`

  test('a view that cannot edit shows the filter of the file, and which column is filtered, without a list to set it', async () => {
    const v = await open({ tail: FILE, editable: false, hidden: [3, 5, 6, 7] })
    await button(v, 1).waitFor()
    expect(await rowsShown(v)).toEqual([1, 2, 4, 8])
    expect(await button(v, 1).getAttribute('class')).toContain('on')
    expect(await button(v, 1).getAttribute('aria-label')).toBe('Column B is filtered')
    expect(await button(v, 1).isDisabled()).toBe(true)
    await button(v, 1).click({ force: true })
    await v.page.waitForTimeout(200)
    expect(await card(v).count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('rows deleted from a filtered selection are those it shows', async () => {
    const v = await open({ tail: FILE, hidden: [3, 5, 6, 7] })
    await button(v, 1).waitFor()
    await v.selectRange('A2', 'A4')
    const p = await v.cellPoint('A2')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').getByText(/^Delete row/).click()
    await v.page.waitForTimeout(400)
    const saved = await v.save()
    const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(saved.bytes)])))
    const xml = await zip.text('xl/worksheets/sheet1.xml')
    expect([...xml.matchAll(/<c r="A\d+"[^>]*><is><t[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual(['Fruit', 'Banana', 'Lemon', 'Lime', 'Plum'])
    expect(v.errors).toEqual([])
  })

  test('in German', async () => {
    const v = await open({ tail: FILE, texts: 'de', hidden: [3, 5, 6, 7] })
    await button(v, 1).waitFor()
    expect(await button(v, 1).getAttribute('aria-label')).toBe('Spalte B ist gefiltert')
    await button(v, 1).click()
    await card(v).locator('.de-filtercard-item').first().waitFor()
    expect(await items(v)).toEqual([['(Alles auswählen)', false], ['Green', false], ['Red', true], ['Yellow', false], ['(Leere)', false]])
    expect(await card(v).locator('.de-filtercard-search').getAttribute('placeholder')).toBe('Werte suchen')
    expect(v.errors).toEqual([])
  })
})
