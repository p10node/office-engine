import { describe, expect, test } from 'bun:test'
import { book, rows, unzip } from '../test/xlsx-builder'
import { fromB64, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const saved = async (v: Viewer, sheet = 0) => xlsxSheet((await v.save()).bytes, sheet)

/** the rendered cell element under a reference: box + inline style */
async function cellBox(v: Viewer, ref: string) {
  const p = await v.cellPoint(ref)
  return v.page.evaluate(({ x, y }) => {
    const cell = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.de-cell')).find(Boolean)
    if (!cell) return null
    const r = cell.getBoundingClientRect()
    return { x: r.x, y: r.y, w: r.width, h: r.height, text: cell.innerText, style: cell.getAttribute('style') ?? '', weight: getComputedStyle(cell).fontWeight }
  }, p)
}

/** topmost element at the boundary between two cells (a gridline unless something covers it) */
async function topAt(v: Viewer, a: string, b: string) {
  const p = await v.cellPoint(a)
  const q = await v.cellPoint(b)
  const x = p.x === q.x ? p.x : (p.x + q.x) / 2
  const y = p.y === q.y ? p.y : (p.y + q.y) / 2
  return v.page.evaluate(
    ({ x, y }) => {
      // the gridline sits 1px before the boundary: probe a 3px band
      const hits = [-1, 0, 1].flatMap((d) => document.elementsFromPoint(x + d * 0, y + d)[0]?.className ?? '')
      const hitsX = [-1, 0, 1].flatMap((d) => document.elementsFromPoint(x + d, y)[0]?.className ?? '')
      return [...hits, ...hitsX].join(' ')
    },
    { x, y },
  )
}

describe('xlsx editing', () => {
  test('values, formulas and recalculation', async () => {
    const v = await open()
    await v.typeCell('J10', '5')
    await v.typeCell('J11', '7')
    await v.typeCell('J12', '=SUM(J10:J11)')
    expect(await v.shown('J12')).toBe('12')
    expect(await v.formula('J12')).toBe('=SUM(J10:J11)')
    await v.typeCell('J10', '10')
    expect(await v.shown('J12')).toBe('17')
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    const s = await saved(v)
    expect(s.cell('J12')).toBe('17')
    expect(v.errors).toEqual([])
  })

  type Held = { hold: boolean; held: (() => void)[] }
  /** the sample, with the worker's answers about a cell held back on demand (`hold`, until `release`) */
  async function openHeld() {
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    await v.page.waitForFunction(() => !!window.__setProps)
    await v.page.evaluate(() =>
      window.__setProps({
        src: 'samples/sample.xlsx',
        onLoad: (client) => {
          const w = window as unknown as { __cell: Held }
          w.__cell = { hold: false, held: [] }
          const call = client.call.bind(client)
          client.call = async (method, ...args) => {
            const result = await call(method, ...args)
            if (method === 'xlsx.cell' && w.__cell.hold) await new Promise<void>((ok) => w.__cell.held.push(ok))
            return result
          }
        },
      }),
    )
    await v.page.locator('.de-ebar').waitFor()
    const hold = () => v.page.evaluate(() => { (window as unknown as { __cell: Held }).__cell.hold = true })
    const release = () =>
      v.page.evaluate(() => {
        const c = (window as unknown as { __cell: Held }).__cell
        c.hold = false
        for (const ok of c.held.splice(0)) ok()
      })
    return { v, hold, release }
  }

  test('F2, then keys typed before the worker has said what the cell holds: they go after its value, not in its place', async () => {
    const { v, hold, release } = await openHeld()
    await v.typeCell('J10', 'keep')
    // what the cell holds is asked of the worker as it is selected, and again by F2: both answers are held
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('abc')
    const editor = v.page.locator('textarea.de-cell-edit')
    expect(await editor.count()).toBe(0)
    expect(await v.shown('J10')).toBe('keep')
    await release()
    await v.page.waitForFunction(() => (document.querySelector('textarea.de-cell-edit') as HTMLTextAreaElement | null)?.value === 'keepabc', null, { timeout: 10_000 })
    await v.page.keyboard.type('d')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J10', 'keepabcd')
    expect(v.errors).toEqual([])
  })

  test('F2, then another cell, Escape or F2 again before the worker has answered: the keys go where the reader is, the edit asked for is let go', async () => {
    const { v, hold, release } = await openHeld()
    const editorIs = (text: string) =>
      v.page.waitForFunction((t) => (document.querySelector('textarea.de-cell-edit') as HTMLTextAreaElement | null)?.value === t, text, { timeout: 10_000 })
    await v.typeCell('J10', 'keep')
    // F2, then down a cell and a key: the key starts an edit there, at once
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.type('x')
    await editorIs('x')
    // the answer about the cell left behind opens nothing there and leaves this edit alone
    await release()
    await v.page.waitForTimeout(300)
    await editorIs('x')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J11', 'x')
    expect(await v.shown('J10')).toBe('keep')
    // F2, then Escape: no editor once the answer is there (the formula bar on another cell first: F2 has to ask)
    await v.formula('J11')
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.press('Escape')
    await release()
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
    // F2 twice with a key between: the key is kept for the edit the second one opens
    await v.formula('J11')
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('b')
    await release()
    await editorIs('keepab')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J10', 'keepab')
    // F2, then another sheet: the answer opens no edit for the sheet left behind, and a key there starts one of its own
    await v.formula('J11')
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.locator('.de-tab[role=tab]', { hasText: 'Data' }).click()
    await v.page.locator('.de-tab[role=tab][aria-selected=true]', { hasText: 'Data' }).waitFor()
    await release()
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
    await v.page.keyboard.type('q')
    await editorIs('q')
    await v.page.keyboard.press('Escape')
    expect(v.errors).toEqual([])
  })

  test('Escape discards the edit: a new value, a changed value, and a formula', async () => {
    const v = await open()
    await v.typeCell('J10', 'keep')
    // typing into an empty cell, then Escape: stays empty
    await v.clickCell('J11')
    await v.page.keyboard.type('dropped')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(150)
    expect(await v.shown('J11')).toBe('')
    // editing an existing value (F2), then Escape: the old value stays
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type(' changed')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(150)
    expect(await v.shown('J10')).toBe('keep')
    // a formula with autocomplete open: the first Escape closes the list, the second discards
    await v.clickCell('J12')
    await v.page.keyboard.type('=SU')
    await v.page.locator('.de-fassist-at').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(150)
    expect(await v.shown('J12')).toBe('')
    // the keyboard is in the grid: in its hidden input field
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid'))).toBe(true)
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    const s = await saved(v)
    expect(s.cell('J10')).toBe('keep')
    expect(s.cell('J11')).toBe('')
    expect(s.cell('J12')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('"=" offers the functions used most: the keys stay the cell\'s until Alt+Down, Escape closes the list, a click enters a function, the ones entered last come first', async () => {
    const v = await open()
    const editor = v.page.locator('textarea.de-cell-edit')
    const names = () => v.page.locator('.de-fassist .de-fsug-name').allInnerTexts()
    const on = () => v.page.locator('.de-fsug[aria-selected=true] .de-fsug-name').allInnerTexts()
    const fxRef = () => v.page.locator('.de-fx-ref').innerText()
    await v.typeCell('J10', '5')
    await v.typeCell('J11', '7')
    // "=": the common functions, none of them under the keys
    await v.clickCell('J12')
    await v.page.keyboard.type('=')
    await v.page.locator('.de-fassist').waitFor()
    expect(await names()).toEqual(['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF'])
    expect(await on()).toEqual([])
    // the arrows point at cells as they do without the list, which goes once something is there
    await v.page.keyboard.press('ArrowUp')
    expect(await editor.inputValue()).toBe('=J11')
    expect(await v.page.locator('.de-fassist').count()).toBe(0)
    // back to "=": the list again. Escape closes it, for the rest of the edit (a name typed is completed as ever); the next one discards
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
    expect(await editor.inputValue()).toBe('=')
    expect(await names()).toHaveLength(8)
    await v.page.keyboard.press('Escape')
    expect(await editor.inputValue()).toBe('=')
    expect(await v.page.locator('.de-fassist').count()).toBe(0)
    await v.page.keyboard.type('mi')
    expect((await names())[0]).toBe('MID')
    for (let i = 0; i < 2; i++) await v.page.keyboard.press('Backspace')
    expect(await v.page.locator('.de-fassist').count()).toBe(0)
    await v.page.keyboard.press('Escape')
    expect(await editor.count()).toBe(0)
    expect(await v.shown('J12')).toBe('')
    // Enter enters what is typed, not a function, and goes down
    await v.page.keyboard.type('=')
    await v.page.locator('.de-fassist').waitFor()
    await v.page.keyboard.press('Enter')
    await v.waitShown('J12', '=')
    expect(await fxRef()).toBe('J13')
    // Alt+Down goes into the list: the arrows move in it, Enter enters the function
    await v.clickCell('J12')
    await v.page.keyboard.type('=')
    await v.page.keyboard.press('Alt+ArrowDown')
    expect(await on()).toEqual(['SUM'])
    await v.page.keyboard.press('ArrowUp')
    expect(await on()).toEqual(['SUMIF'])
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ArrowDown')
    expect(await on()).toEqual(['AVERAGE'])
    await v.page.keyboard.press('Enter')
    expect(await editor.inputValue()).toBe('=AVERAGE(')
    await v.page.keyboard.type('J10:J11')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J12', '6')
    // the function entered last is offered first; a click on one enters it
    await v.page.keyboard.type('=')
    await v.page.locator('.de-fassist').waitFor()
    expect(await names()).toEqual(['AVERAGE', 'SUM', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF'])
    await v.page.locator('.de-fsug', { has: v.page.locator('.de-fsug-name', { hasText: /^MAX$/ }) }).click()
    expect(await editor.inputValue()).toBe('=MAX(')
    await v.page.keyboard.type('J10:J11')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J13', '7')
    // a click on a function of a name being typed, too
    await v.page.keyboard.type('=cou')
    await v.page.locator('.de-fsug', { has: v.page.locator('.de-fsug-name', { hasText: /^COUNTA$/ }) }).click()
    expect(await editor.inputValue()).toBe('=COUNTA(')
    await v.page.keyboard.type('J10:J13')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J14', '4')
    // in the formula bar as in the cell; the list is kept for the next session
    await v.clickCell('J15')
    const bar = v.page.locator('.de-fx-input')
    await bar.click()
    await v.page.keyboard.type('=')
    await v.page.locator('.de-fassist').waitFor()
    expect(await names()).toEqual(['COUNTA', 'MAX', 'AVERAGE', 'SUM', 'COUNT', 'MIN', 'IF', 'VLOOKUP'])
    await v.page.locator('.de-fsug', { has: v.page.locator('.de-fsug-name', { hasText: /^MIN$/ }) }).click()
    expect(await bar.inputValue()).toBe('=MIN(')
    await v.page.keyboard.press('Escape')
    expect(await v.page.evaluate(() => localStorage.getItem('office-engine:recent-functions'))).toBe('["COUNTA","MAX","AVERAGE"]')
    const s = await saved(v)
    expect(s.cell('J12')).toBe('6')
    expect(s.cell('J13')).toBe('7')
    expect(s.cell('J14')).toBe('4')
    expect(v.errors).toEqual([])
  })

  test('Shift+Enter and Alt+Enter break the line, in the cell and in the formula bar: the cell wraps and its row grows', async () => {
    const v = await open()
    const rowH = async (n: number) => (await v.page.locator('.de-head-r').filter({ hasText: new RegExp(`^${n}$`) }).first().boundingBox())!.height
    const h0 = await rowH(10)
    const fxRef = () => v.page.locator('.de-fx-ref').innerText()
    // in the cell
    await v.clickCell('J10')
    await v.page.keyboard.type('one')
    await v.page.keyboard.press('Shift+Enter')
    await v.page.keyboard.type('two')
    await v.page.keyboard.press('Alt+Enter')
    await v.page.keyboard.type('three')
    expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('one\ntwo\nthree')
    // Enter alone still commits and moves down
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    expect(await fxRef()).toBe('J11')
    expect(await v.shown('J10')).toBe('one\ntwo\nthree')
    expect((await cellBox(v, 'J10'))!.style).toContain('pre-wrap')
    expect(await rowH(10)).toBe(h0 * 3)
    // in the formula bar: one line shows at a time, the caret's
    await v.clickCell('J12')
    const bar = v.page.locator('.de-fx-input')
    await bar.click()
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Shift+Enter')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Alt+Enter')
    await v.page.keyboard.type('c')
    expect(await bar.inputValue()).toBe('a\nb\nc')
    // the bar snaps to a whole line in its scroll handler, a frame after the browser scrolled the caret into view
    const lines = (el: HTMLElement) => el.scrollTop / parseFloat(getComputedStyle(el).lineHeight)
    await v.page.waitForFunction((el) => el.scrollTop / parseFloat(getComputedStyle(el).lineHeight) === 2, await bar.elementHandle(), { timeout: 2000 }).catch(() => {})
    expect(await bar.evaluate(lines)).toBe(2)
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    expect(await v.shown('J12')).toBe('a\nb\nc')
    expect(await rowH(12)).toBe(h0 * 3)
    // the bar of a cell with several lines keeps them, from the first
    expect(await v.formula('J10')).toBe('one\ntwo\nthree')
    expect(await bar.evaluate((el) => el.scrollTop)).toBe(0)
    // on the grid Shift+Enter still moves up
    await v.clickCell('L5')
    await v.page.keyboard.press('Shift+Enter')
    expect(await fxRef()).toBe('L4')
    const s = await saved(v)
    expect(s.cell('J10')).toBe('one\ntwo\nthree')
    expect(s.cell('J12')).toBe('a\nb\nc')
    // one undo per cell: the text, the wrap and the row height
    await v.clickCell('N20')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('')
    expect(await rowH(10)).toBe(h0)
    expect(await rowH(12)).toBe(h0)
    expect(v.errors).toEqual([])
  })

  test('merge all: one cell, no inner gridlines, other values cleared', async () => {
    const v = await open()
    await v.typeCell('J10', 'merged')
    await v.typeCell('K11', 'lost')
    const a = (await cellBox(v, 'J10'))!
    await v.selectRange('J10', 'K12')
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(300)
    await v.clickCell('N20')

    // the merged cell spans 2 columns × 3 rows and covers the gridlines inside
    const m = (await cellBox(v, 'K11'))!
    expect(m.text).toBe('merged')
    expect(Math.round(m.x)).toBe(Math.round(a.x))
    expect(m.w).toBeGreaterThan(a.w * 1.8)
    expect(m.h).toBeGreaterThan(a.h * 2.5)
    expect(m.style).toContain('linear-gradient')
    expect(await topAt(v, 'J11', 'K11')).not.toContain('de-gl-v')
    expect(await topAt(v, 'K10', 'K11')).not.toContain('de-gl-h')
    // outside the merge gridlines stay
    expect(await topAt(v, 'L11', 'M11')).toContain('de-gl-v')

    const s = await saved(v)
    expect(s.merges).toContainEqual({ r0: 9, c0: 9, r1: 11, c1: 10 })
    expect(s.cell('J10')).toBe('merged')
    expect(s.cell('K11')).toBe('')

    // clicking the merged cell selects it whole: Unmerge is offered
    await v.clickCell('J10')
    await v.pick('Merge cells', 'Unmerge')
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'J10'))!.w).toBeLessThan(a.w * 1.2)
    expect((await saved(v)).merges).not.toContainEqual({ r0: 9, c0: 9, r1: 11, c1: 10 })
  })

  test('merge horizontally and vertically', async () => {
    const v = await open()
    await v.selectRange('J10', 'K11')
    await v.pick('Merge cells', 'Merge horizontally')
    await v.selectRange('M10', 'N11')
    await v.pick('Merge cells', 'Merge vertically')
    await v.page.waitForTimeout(300)
    const s = await saved(v)
    expect(s.merges).toEqual(
      expect.arrayContaining([
        { r0: 9, c0: 9, r1: 9, c1: 10 },
        { r0: 10, c0: 9, r1: 10, c1: 10 },
        { r0: 9, c0: 12, r1: 10, c1: 12 },
        { r0: 9, c0: 13, r1: 10, c1: 13 },
      ]),
    )
  })

  test('bold, fill, currency format, borders', async () => {
    const v = await open()
    await v.typeCell('J10', '12.5')
    await v.clickCell('J10')
    await v.page.keyboard.press('ControlOrMeta+b')
    await v.btn('Format as currency').click()
    await v.btn('Fill color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#ffff00"]').click()
    await v.page.waitForTimeout(300)
    await v.clickCell('N20')
    const c = (await cellBox(v, 'J10'))!
    expect(c.text).toBe('$12.50')
    expect(Number(c.weight)).toBeGreaterThanOrEqual(700)
    expect(c.style).toMatch(/background: (rgb\(255, 255, 0\)|#ffff00)/)

    await v.selectRange('J12', 'K13')
    await v.btn('Borders').click()
    await v.page.locator('button[aria-label="All borders"]').click()
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'K13'))?.style ?? '').toMatch(/border/)
    expect((await saved(v)).cell('J10')).toBe('$12.50')
  })

  test('insert / delete rows and columns, hide / unhide', async () => {
    const v = await open()
    await v.typeCell('J10', 'here')
    await v.clickCell('J10')
    await v.pick('Insert, delete or hide rows & columns', 'Insert row above')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J11')).toBe('here')
    await v.clickCell('J11')
    await v.pick('Insert, delete or hide rows & columns', 'Insert column left')
    await v.page.waitForTimeout(300)
    expect(await v.shown('K11')).toBe('here')
    await v.clickCell('K11')
    await v.pick('Insert, delete or hide rows & columns', 'Delete column(s)')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J11')).toBe('')

    await v.clickCell('C5')
    await v.pick('Insert, delete or hide rows & columns', 'Hide column(s)')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-head-c').filter({ hasText: /^C$/ }).count()).toBe(0)
    await v.selectRange('B5', 'D5')
    await v.pick('Insert, delete or hide rows & columns', 'Unhide columns')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-head-c').filter({ hasText: /^C$/ }).count()).toBe(1)
  })

  test('sheets: add, rename, switch', async () => {
    const v = await open()
    await v.page.locator('.de-tab-add').click()
    await v.page.waitForTimeout(400)
    const tab = v.page.locator('.de-tab[role=tab][aria-selected=true]')
    expect(await tab.innerText()).toMatch(/^Sheet\d+$/)
    await tab.dblclick()
    await v.page.locator('.de-tab-input').fill('Budget')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-tab[role=tab]').allInnerTexts()).toEqual(['Sales', 'Budget', 'Notes', 'Data'])
    await v.typeCell('A1', 'new sheet')
    const s = await saved(v, 1)
    expect(s.names).toEqual(['Sales', 'Budget', 'Notes', 'Data'])
    expect(s.cell('A1')).toBe('new sheet')
  })

  test('freeze panes and gridlines', async () => {
    const v = await open()
    await v.pick('View: freeze, gridlines', 'Unfreeze')
    await v.pick('View: freeze, gridlines', 'Hide gridlines')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-gl-h').count()).toBe(0)
    let s = await saved(v)
    expect(s.frozen ?? { rows: 0, cols: 0 }).toEqual({ rows: 0, cols: 0 })
    expect(s.gridLines).toBe(false)
    await v.clickCell('C4')
    await v.pick('View: freeze, gridlines', 'Freeze up to current cell')
    await v.page.waitForTimeout(300)
    s = await saved(v)
    expect(s.frozen).toEqual({ rows: 3, cols: 2 })
  })

  test('sort a range', async () => {
    const v = await open()
    await v.typeCell('J10', '3')
    await v.typeCell('J11', '1')
    await v.typeCell('J12', '2')
    await v.selectRange('J10', 'J12')
    await v.pick('Sort range', 'Sort range A → Z')
    await v.page.waitForTimeout(300)
    expect([await v.shown('J10'), await v.shown('J11'), await v.shown('J12')]).toEqual(['1', '2', '3'])
  })

  test('functions menu (AutoSum)', async () => {
    const v = await open()
    await v.typeCell('J10', '4')
    await v.typeCell('J11', '6')
    await v.clickCell('J12')
    await v.pick('Functions', 'SUM')
    await v.page.waitForTimeout(300)
    expect(await v.formula('J12')).toBe('=SUM(J10:J11)')
    expect(await v.shown('J12')).toBe('10')
  })

  test('find & replace', async () => {
    const v = await open()
    await v.clickCell('A3')
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.locator('.de-find input[aria-label="Find"]').fill('North')
    await v.page.waitForTimeout(400)
    expect(await v.page.locator('.de-find-count').innerText()).toMatch(/^1 \/ \d+$/)
    await v.btn('Replace').click()
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill('Nord')
    await v.page.locator('.de-find button', { hasText: 'All' }).click()
    await v.page.waitForTimeout(400)
    expect(await v.shown('A3')).toBe('Nord')
  })

  test('undo / redo', async () => {
    const v = await open()
    await v.typeCell('J10', 'first')
    await v.typeCell('J10', 'second')
    await v.btn('Undo').click()
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('first')
    await v.btn('Redo').click()
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('second')
    // keyboard
    await v.typeCell('J10', 'third')
    await v.clickCell('N20')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('second')
    await v.page.keyboard.press('ControlOrMeta+y')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('third')
  })
})

describe('xlsx select all', () => {
  test('selects the whole sheet', async () => {
    const v = await open()
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:H62')
    expect(await v.page.locator('.de-head-on').count()).toBeGreaterThan(8)
    expect(await v.page.evaluate(() => getSelection()!.toString())).not.toContain('sample.xlsx')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx keyboard focus', () => {
  test('the grid has the focus on load; Ctrl/⌘+A from the toolbar selects the sheet, in a cell being edited its text', async () => {
    const v = await open()
    // the keyboard is in the grid: in its hidden input field
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid'))).toBe(true)
    await v.barButton('View').focus()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:H62')
    await v.clickCell('B2')
    await v.page.keyboard.type('abc')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('x')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(150)
    expect(await v.shown('B2')).toBe('x')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx whole selections and the clipboard (QA 18/11/2026)', () => {
  const rowText = async (s: Awaited<ReturnType<typeof saved>>, sheet: number, r: number) => ((await s.engine.call('xlsx.block', [sheet, r, r + 1])) as any).rows[0]?.cells.map((c: any) => c[1]).join('|') ?? ''

  test('C10: Delete with the whole sheet selected clears every row, the ones not shown too', async () => {
    const v = await open()
    await v.page.locator('.de-tab[role=tab]', { hasText: 'Data' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-tab[role=tab][aria-selected=true]')?.textContent === 'Data')
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('Delete')
    await v.page.waitForTimeout(400)
    const s = await saved(v, 2)
    expect(await rowText(s, 2, 1)).toBe('')
    expect(await rowText(s, 2, 2500)).toBe('')
    expect(await rowText(s, 2, 5000)).toBe('')
    // one step back, all of it
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    const u = await saved(v, 2)
    expect(await rowText(u, 2, 5000)).not.toBe('')
    expect(v.errors).toEqual([])
  })

  test('N1-004 / N1-005: copied cells are pasted as they are (formula, exact value); cut ones are moved, references with them', async () => {
    const v = await open()
    await v.typeCell('J10', '3.14159')
    await v.typeCell('J11', '=J10*2')
    await v.typeCell('M20', '=J10+1')
    await v.selectRange('J10', 'J11')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.clickCell('L10')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
    expect(await v.formula('L11')).toBe('=L10*2')
    expect(await v.shown('L11')).toBe('6.28318')
    // cut J10:J11 to J14: M20 reads the cell where it is now
    await v.selectRange('J10', 'J11')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('')
    await v.clickCell('J14')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
    expect(await v.formula('J15')).toBe('=J14*2')
    expect(await v.formula('M20')).toBe('=J14+1')
    expect(await v.shown('M20')).toBe('4.14159')
    expect(v.errors).toEqual([])
  })
})

// ---------------------------------------------------------------- QA 19/11/2026: input, keys, clipboard, sheets, layout

const fxRef = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const atRef = (v: Viewer, ref: string) => v.page.waitForFunction((r) => document.querySelector('.de-fx-ref')?.textContent === r, ref, { timeout: 5000 })
/** the shown text of a cell, once it is `text` (the worker answers after the key) */
async function shownIs(v: Viewer, ref: string, text: string | RegExp) {
  let got = ''
  for (let i = 0; i < 50; i++) {
    got = await v.shown(ref)
    if (typeof text === 'string' ? got === text : text.test(got)) return
    await v.page.waitForTimeout(100)
  }
  expect(got).toEqual(typeof text === 'string' ? text : expect.stringMatching(text))
}
/** a paste event with only the given clipboard formats */
const pasteEvent = (v: Viewer, data: Record<string, string>) =>
  v.page.evaluate((d) => {
    const dt = new DataTransfer()
    for (const [k, x] of Object.entries(d)) dt.setData(k, x)
    ;(document.activeElement ?? document.body).dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
  }, data)
const headSize = async (v: Viewer, kind: 'c' | 'r', label: string) => {
  const b = (await v.page.locator(`.de-head-${kind}`).filter({ hasText: new RegExp(`^${label}$`) }).first().boundingBox())!
  return kind === 'c' ? b.width : b.height
}

describe('xlsx input and keys (QA 19/11/2026)', () => {
  test('N1-010: Ctrl/Cmd+S in a cell being edited commits it, saves, and keeps the browser dialog closed', async () => {
    const v = await open()
    await v.page.evaluate(() => {
      const w = window as unknown as { __s: boolean[] }
      w.__s = []
      window.addEventListener('keydown', (e) => (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && w.__s.push(e.defaultPrevented))
    })
    await v.clickCell('J10')
    await v.page.keyboard.type('typed then saved')
    const n = (await v.events('save')).length
    await v.page.keyboard.press('ControlOrMeta+s')
    const e = await v.waitEvent('save', n + 1)
    expect((await xlsxSheet(fromB64(e.b64 as string))).cell('J10')).toBe('typed then saved')
    // from the formula bar too
    await v.clickCell('J11')
    await v.page.locator('.de-fx-input').click()
    await v.page.keyboard.type('from the bar')
    await v.page.keyboard.press('ControlOrMeta+s')
    const f = await v.waitEvent('save', n + 2)
    expect((await xlsxSheet(fromB64(f.b64 as string))).cell('J11')).toBe('from the bar')
    expect(await v.page.evaluate(() => (window as unknown as { __s: boolean[] }).__s)).toEqual([true, true])
    expect(v.errors).toEqual([])
  })

  test('N1-011: text that does not come from a key (insertText, an emoji, an IME composition) starts the edit of the selected cell', async () => {
    const v = await open()
    const ed = () => v.page.locator('textarea.de-cell-edit')
    await v.clickCell('J10')
    await v.page.keyboard.insertText('Đúng')
    expect(await ed().inputValue()).toBe('Đúng')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J10', 'Đúng')
    await v.clickCell('J11')
    await v.page.keyboard.insertText('👍 ok')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J11', '👍 ok')
    // Telex: the first d is composed with the second one into đ, in the editor that the composition opened
    const cdp = await v.ctx.newCDPSession(v.page)
    await v.clickCell('J12')
    await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === 'd')
    await cdp.send('Input.imeSetComposition', { text: 'đ', selectionStart: 1, selectionEnd: 1 })
    await cdp.send('Input.insertText', { text: 'đ' })
    await v.page.keyboard.type('ung')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J12', 'đung')
    // a letter key still types its letter, and the cell keeps no stray text when nothing is typed
    await v.clickCell('J13')
    await v.page.keyboard.type('abc')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J13', 'abc')
    expect(v.errors).toEqual([])
  })

  test('N1-014: Tab, Tab, Enter returns to the column the row was started in; an arrow key forgets it', async () => {
    const v = await open()
    await v.clickCell('K14')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('c')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'K15')
    await shownIs(v, 'M14', 'c')
    // the same on the grid, without typing
    await v.clickCell('L20')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'L21')
    // an arrow in between: Enter goes down from where it is
    await v.clickCell('K30')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'M31')
    // Shift+Tab then Enter: back to where the Shift+Tab began
    await v.clickCell('M40')
    await v.page.keyboard.press('Shift+Tab')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'M41')
  })

  test('N1-014: Home, End, Ctrl+Home and Ctrl+End', async () => {
    const v = await open()
    await v.clickCell('K20')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('c')
    await v.page.keyboard.press('Enter')
    await v.clickCell('L25')
    await v.page.keyboard.press('Home')
    await atRef(v, 'A25')
    await v.clickCell('K20')
    await v.page.keyboard.press('End')
    await atRef(v, 'M20')
    await v.page.keyboard.press('ControlOrMeta+Home')
    await atRef(v, 'A1')
    // the last cell of the used range: the last row of the data, the last column
    await v.page.keyboard.press('ControlOrMeta+End')
    await atRef(v, 'M62')
    // Shift extends
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.page.keyboard.press('Shift+ControlOrMeta+End')
    await atRef(v, 'A1:M62')
    expect(v.errors).toEqual([])
  })

  test('N1-014: Ctrl+Arrow stops at the edge of the block of filled cells, like Excel', async () => {
    const v = await open()
    for (const r of [3, 4, 5]) await v.typeCell(`K${r}`, 'x')
    for (const r of [7, 8]) await v.typeCell(`K${r}`, 'y')
    await v.typeCell('M3', 'z')
    await v.clickCell('K3')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K5')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K7')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K8')
    // past the last one: the end of the data
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K62')
    await v.page.keyboard.press('ControlOrMeta+ArrowUp')
    await atRef(v, 'K8')
    await v.page.keyboard.press('ControlOrMeta+ArrowUp')
    await atRef(v, 'K7')
    // along a row: from K3 over the empty L3 to the next filled cell
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.clickCell('K3')
    await v.page.keyboard.press('ControlOrMeta+ArrowRight')
    await atRef(v, 'M3')
    await v.page.keyboard.press('ControlOrMeta+ArrowLeft')
    await atRef(v, 'K3')
    // a run of three: the end of the run, then the start of it
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.clickCell('K20')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('c')
    await v.page.keyboard.press('Enter')
    await v.clickCell('K20')
    await v.page.keyboard.press('ControlOrMeta+ArrowRight')
    await atRef(v, 'M20')
    await v.page.keyboard.press('ControlOrMeta+ArrowLeft')
    await atRef(v, 'K20')
    // Shift extends from the block edge
    await v.clickCell('K3')
    await v.page.keyboard.press('Shift+ControlOrMeta+ArrowDown')
    await atRef(v, 'K3:K5')
    expect(v.errors).toEqual([])
  })

  test('N1-025: Shift+Space, Ctrl+Space, Alt+=, Ctrl+; and Ctrl+Enter', async () => {
    const v = await open()
    await v.clickCell('K10')
    await v.page.keyboard.press('Shift+Space')
    await v.page.waitForFunction(() => /^A10:[A-Z]+10$/.test(document.querySelector('.de-fx-ref')!.textContent!))
    await v.clickCell('K10')
    await v.page.keyboard.press('Control+Space')
    await v.page.waitForFunction(() => /^K1:K\d+$/.test(document.querySelector('.de-fx-ref')!.textContent!))
    // AutoSum over the numbers above
    for (const [r, n] of [[24, '1'], [25, '2'], [26, '3']] as const) await v.typeCell(`K${r}`, n)
    await v.clickCell('K27')
    await v.page.keyboard.press('Alt+Equal')
    await shownIs(v, 'K27', '6')
    expect(await v.formula('K27')).toBe('=SUM(K24:K26)')
    // today, as a date
    await v.clickCell('L28')
    await v.page.keyboard.press('ControlOrMeta+;')
    const today = await v.page.evaluate(() => {
      const d = new Date()
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    })
    await shownIs(v, 'L28', today)
    // Ctrl+Enter: the entry goes into every cell of the selection
    await v.selectRange('K10', 'K12')
    await v.page.keyboard.type('7')
    await v.page.keyboard.press('ControlOrMeta+Enter')
    await shownIs(v, 'K12', '7')
    await shownIs(v, 'K11', '7')
    await shownIs(v, 'K10', '7')
    expect(await fxRef(v)).toBe('K10:K12')
    // a formula keeps its relative references
    await v.selectRange('M10', 'M12')
    await v.page.keyboard.type('=A1')
    await v.page.keyboard.press('ControlOrMeta+Enter')
    await v.page.waitForTimeout(300)
    expect(await v.formula('M12')).toBe('=A3')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx paste (QA 19/11/2026, N1-016)', () => {
  test('one copied value fills the selection; formulas keep their relative references', async () => {
    const v = await open()
    await v.typeCell('K10', '5')
    await v.typeCell('L10', '=A1')
    await v.clickCell('K10')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.selectRange('K12', 'K15')
    await v.page.keyboard.press('ControlOrMeta+v')
    for (const r of [12, 13, 14, 15]) await shownIs(v, `K${r}`, '5')
    await v.clickCell('L10')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.selectRange('L12', 'L14')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
    expect(await v.formula('L12')).toBe('=A3')
    expect(await v.formula('L14')).toBe('=A5')
    // plain text from another program
    await v.selectRange('M20', 'N21')
    await pasteEvent(v, { 'text/plain': 'hi' })
    for (const ref of ['M20', 'N20', 'M21', 'N21']) await shownIs(v, ref, 'hi')
    // one undo step
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'N21', '')
    expect(v.errors).toEqual([])
  })

  test('a paste that would drop data over merged cells is refused with a message', async () => {
    const v = await open()
    await v.selectRange('K30', 'L31')
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(300)
    await v.clickCell('K30')
    await pasteEvent(v, { 'text/plain': 'p\tq\nr\ts' })
    expect(await v.toast()).toMatch(/merged/i)
    expect(await v.shown('K30')).toBe('')
    // one value into the merged cell is fine
    await pasteEvent(v, { 'text/plain': 'one' })
    await shownIs(v, 'K30', 'one')
    expect(v.errors).toEqual([])
  })

  test('a clipboard with only text/html pastes its table', async () => {
    const v = await open()
    await v.clickCell('K22')
    await pasteEvent(v, { 'text/html': '<meta charset="utf-8"><table><tbody><tr><td>a</td><td><b>b</b></td></tr><tr><td>c</td><td>d&amp;e</td></tr></tbody></table>' })
    await shownIs(v, 'K22', 'a')
    await shownIs(v, 'L22', 'b')
    await shownIs(v, 'K23', 'c')
    await shownIs(v, 'L23', 'd&e')
    expect(v.errors).toEqual([])
  })

  test('a pasted table with cells over several rows and columns: every value in its column', async () => {
    const v = await open()
    await v.clickCell('K26')
    await pasteEvent(v, { 'text/html': '<table><tr><td rowspan="2">a</td><td>b</td><td>c</td></tr><tr><td colspan="2">d</td></tr><tr><td>e</td><td>f</td><td>g</td></tr></table>' })
    // (d stood under a, and nothing under b)
    for (const [ref, text] of [['K26', 'a'], ['L26', 'b'], ['M26', 'c'], ['K27', ''], ['L27', 'd'], ['M27', ''], ['K28', 'e'], ['L28', 'f'], ['M28', 'g']]) await shownIs(v, ref, text)
    expect(v.errors).toEqual([])
  })

  test('today in a workbook that counts its days from 1904 is today', async () => {
    const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }], pr: 'date1904="1"' })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'mac.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+;')
    const today = await v.page.evaluate(() => {
      const d = new Date()
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    })
    // (it was the day four years and a day on)
    await v.waitShown('B2', today)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx sheets and merging (QA 19/11/2026, N1-018, N1-019)', () => {
  const rename = async (v: Viewer, tab: string, to: string) => {
    await v.page.locator('.de-tab[role=tab]', { hasText: new RegExp(`^${tab.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`) }).dblclick()
    await v.page.locator('.de-tab-input').fill(to)
    await v.page.keyboard.press('Enter')
  }
  const tabs = (v: Viewer) => v.page.locator('.de-tab[role=tab]').allInnerTexts()
  /** the name of tab `i`, once it is `want` (the message about a name comes before the worker has renamed the sheet) */
  const tabName = async (v: Viewer, i: number, want: string) => {
    for (let k = 0; k < 60 && (await tabs(v))[i] !== want; k++) await v.page.waitForTimeout(50)
    return (await tabs(v))[i]
  }

  test('N1-018: a refused sheet name says why; a name that was cut or changed says so', async () => {
    const v = await open()
    await rename(v, 'Notes', 'sales')
    expect(await v.toast()).toMatch(/already/i)
    expect(await tabs(v)).toEqual(['Sales', 'Notes', 'Data'])
    await rename(v, 'Notes', '   ')
    expect(await v.toast()).toMatch(/empty/i)
    expect(await tabs(v)).toEqual(['Sales', 'Notes', 'Data'])
    await rename(v, 'Notes', 'x'.repeat(40))
    expect(await v.toast()).toMatch(/31 characters/)
    expect(await tabName(v, 1, 'x'.repeat(31))).toBe('x'.repeat(31))
    await rename(v, 'x'.repeat(31), 'a/b?c')
    expect(await v.toast()).toMatch(/cannot contain/i)
    expect(await tabName(v, 1, 'a_b_c')).toBe('a_b_c')
    // a plain rename says nothing
    await v.page.waitForTimeout(100)
    await rename(v, 'a_b_c', 'Budget')
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-tab[role=tab]')].some((t) => t.textContent === 'Budget'))
    expect(v.errors).toEqual([])
  })

  test('sheet rename validation uses the German strings table', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, texts: 'de' })
    await rename(v, 'Notes', 'sales')
    expect(await v.toast()).toContain('„sales“ ist bereits vorhanden')
    await rename(v, 'Notes', '   ')
    expect(await v.toast()).toContain('darf nicht leer sein')
    await rename(v, 'Notes', 'x'.repeat(40))
    expect(await v.toast()).toContain('höchstens 31 Zeichen')
    expect(await tabName(v, 1, 'x'.repeat(31))).toBe('x'.repeat(31))
    await rename(v, 'x'.repeat(31), 'a/b?c')
    expect(await v.toast()).toContain('durch _ ersetzt')
    expect(await tabName(v, 1, 'a_b_c')).toBe('a_b_c')
    expect(v.errors).toEqual([])
  })

  test('N1-018: merging cells that hold data says what was dropped, and Undo brings it back', async () => {
    const v = await open()
    await v.typeCell('K24', 'a')
    await v.typeCell('L24', 'b')
    await v.selectRange('K24', 'L24')
    await v.pick('Merge cells', 'Merge all')
    expect(await v.toast()).toMatch(/only the upper-left/i)
    await shownIs(v, 'K24', 'a')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    expect((await saved(v)).cell('L24')).toBe('b')
    // nothing dropped, nothing said
    await v.selectRange('K28', 'L28')
    const n = await v.page.locator('.de-toast').count()
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(400)
    expect(await v.page.locator('.de-toast').count()).toBeLessThanOrEqual(n)
    expect(v.errors).toEqual([])
  })

  test('N1-019: "Duplicate sheet" copies the sheet: cells, formats, widths, merges', async () => {
    const v = await open()
    await v.typeCell('K10', 'dup me')
    await v.typeCell('K11', '=K10&"!"')
    await v.selectRange('M10', 'N11')
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(300)
    await v.page.locator('.de-tab[role=tab]', { hasText: /^Sales$/ }).click({ button: 'right' })
    await v.page.locator('.de-menu-item, [role=menuitem]', { hasText: 'Duplicate sheet' }).first().click()
    await v.page.waitForFunction(() => document.querySelector('.de-tab[role=tab][aria-selected=true]')?.textContent === 'Sales (2)')
    expect(await tabs(v)).toEqual(['Sales', 'Sales (2)', 'Notes', 'Data'])
    await shownIs(v, 'K10', 'dup me')
    await shownIs(v, 'K11', 'dup me!')
    const s = await saved(v, 1)
    expect(s.cell('K10')).toBe('dup me')
    expect(s.merges).toContainEqual({ r0: 9, c0: 12, r1: 10, c1: 13 })
    // the original is as it was
    const o = await saved(v, 0)
    expect(o.cell('K10')).toBe('dup me')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx fill handle and F4 (QA 19/11/2026, N1-019)', () => {
  test('dragging the corner of the selection fills down and right', async () => {
    const v = await open()
    await v.typeCell('K10', '5')
    await v.typeCell('L10', '=A1')
    await v.selectRange('K10', 'L10')
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const to = await v.cellPoint('K13')
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 6 })
    await v.page.mouse.up()
    for (const r of [11, 12, 13]) await shownIs(v, `K${r}`, '5')
    // the selection grows with the fill
    expect(await fxRef(v)).toBe('K10:L13')
    expect(await v.formula('L13')).toBe('=A4')
    // right, from one cell
    await v.typeCell('K20', 'r')
    await v.clickCell('K20')
    const g = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const right = await v.cellPoint('M20')
    await v.page.mouse.move(g.x + g.width / 2, g.y + g.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(right.x, right.y, { steps: 6 })
    await v.page.mouse.up()
    await shownIs(v, 'M20', 'r')
    // one undo step for a drag
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'M20', '')
    expect(v.errors).toEqual([])
  })

  test('the fill options tag goes with Undo, and its menu opens under it also from the keyboard', async () => {
    const v = await open()
    const tag = v.page.locator('.de-fill-tag')
    const drag = async (from: string, to: string) => {
      await v.clickCell(from)
      const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
      const end = await v.cellPoint(to)
      await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
      await v.page.mouse.down()
      await v.page.mouse.move(end.x, end.y, { steps: 6 })
      await v.page.mouse.up()
    }
    await v.typeCell('K10', '5')
    await drag('K10', 'K13')
    await shownIs(v, 'K13', '5')
    await tag.waitFor()
    // Undo takes the fill back and the tag with it: it could only write the fill over the cells again
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'K13', '')
    await tag.waitFor({ state: 'detached' })
    // the tag's menu from the keyboard: under the tag, not at the corner of the page
    await drag('K10', 'K13')
    await tag.waitFor()
    await tag.focus()
    await v.page.keyboard.press('Enter')
    const menu = v.page.locator('.de-ctx[role="menu"]')
    await menu.waitFor()
    const t = (await tag.boundingBox())!
    const m = (await menu.boundingBox())!
    expect(Math.abs(m.x - t.x)).toBeLessThan(40)
    expect(m.y).toBeGreaterThanOrEqual(t.y)
    expect(m.y).toBeLessThan(t.y + t.height + 40)
    // its own refill keeps the tag
    await menu.getByText('Fill series').click()
    await shownIs(v, 'K13', '8')
    await tag.waitFor()
    expect(v.errors).toEqual([])
  })

  /** drags the handle of the selection to `to`, then opens the fill options tag's menu */
  const dragFill = async (v: Viewer, to: string) => {
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const end = await v.cellPoint(to)
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(end.x, end.y, { steps: 6 })
    await v.page.mouse.up()
  }
  const openTag = async (v: Viewer) => {
    const tag = v.page.locator('.de-fill-tag')
    await tag.waitFor()
    await tag.focus()
    await v.page.keyboard.press('Enter')
    const menu = v.page.locator('.de-ctx[role="menu"]')
    await menu.waitFor()
    return menu
  }
  /** the menu items that show a check mark */
  const checked = (menu: ReturnType<Viewer['page']['locator']>) => menu.getByRole('menuitem').filter({ has: menu.page().locator('.de-ctx-icon svg') }).allInnerTexts()

  test('a drag of 1, 2 continues the series, and the tag shows Fill series as chosen', async () => {
    const v = await open()
    await v.typeCell('K10', '1')
    await v.typeCell('K11', '2')
    await v.selectRange('K10', 'K11')
    await dragFill(v, 'K14')
    for (const [r, x] of [[12, '3'], [13, '4'], [14, '5']] as const) await shownIs(v, `K${r}`, x)
    const menu = await openTag(v)
    expect(await checked(menu)).toEqual(['Fill series'])
    expect(v.errors).toEqual([])
  })

  test('a drag of one number copies it, and the tag shows Copy cells as chosen', async () => {
    const v = await open()
    await v.typeCell('K10', '7')
    await v.clickCell('K10')
    await dragFill(v, 'K13')
    for (const r of [11, 12, 13]) await shownIs(v, `K${r}`, '7')
    const menu = await openTag(v)
    expect(await checked(menu)).toEqual(['Copy cells'])
    expect(v.errors).toEqual([])
  })

  test('the other mode picked from the tag is one undo step: one Ctrl+Z gives back the cells before the drag', async () => {
    const v = await open()
    await v.typeCell('M10', '1')
    await v.typeCell('M11', '2')
    await v.selectRange('M10', 'M11')
    await dragFill(v, 'M13')
    await shownIs(v, 'M13', '4')
    const menu = await openTag(v)
    await menu.getByText('Copy cells').click()
    // the block 1, 2 is repeated
    await shownIs(v, 'M12', '1')
    await shownIs(v, 'M13', '2')
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'M12', '')
    await shownIs(v, 'M13', '')
    expect(await v.shown('M10')).toBe('1')
    expect(await v.shown('M11')).toBe('2')
    await v.page.locator('.de-fill-tag').waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
  })

  test('F4 cycles $ on the reference at the caret of a formula', async () => {
    const v = await open()
    await v.clickCell('K10')
    await v.page.keyboard.type('=SUM(A1:B2)+C3')
    const ed = v.page.locator('textarea.de-cell-edit')
    // at the end: C3
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+$C$3')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+C$3')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+$C3')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+C3')
    // inside a range: both ends
    await v.page.keyboard.press('F2')
    await v.page.keyboard.press('Home')
    for (let i = 0; i < 8; i++) await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM($A$1:$B$2)+C3')
    await v.page.keyboard.press('Escape')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx layout (QA 19/11/2026, N1-021, N1-023)', () => {
  test('N1-023: Wrap text grows the row to show the text', async () => {
    const v = await open()
    await v.typeCell('K7', 'a long text that does not fit in one line of a narrow column at all, really it does not')
    const h0 = await headSize(v, 'r', '7')
    await v.clickCell('K7')
    await v.btn('Wrap text').click()
    await v.page.waitForFunction(([h]) => [...document.querySelectorAll('.de-head-r')].find((e) => e.textContent === '7')!.getBoundingClientRect().height > (h as number) * 3, [h0])
    // the text is all there: the cell is as tall as the row
    const box = (await cellBox(v, 'K7'))!
    expect(box.h).toBeGreaterThan(h0 * 3)
    expect(v.errors).toEqual([])
  })

  const WRAP =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf><alignment wrapText="1"/></xf></cellXfs></styleSheet>'
  /** a workbook with column A 20 characters wide and rows that say no height */
  async function wrapped(data: string) {
    const blob = await book({ sheets: [{ name: 'W', rows: data, head: '<cols><col min="1" max="1" width="20" customWidth="1"/></cols>' }], styles: WRAP })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'wrapped.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-cell').first().waitFor()
    return v
  }
  const text = (r: number, v: string, s = 1, attrs = '') => `<row r="${r}"${attrs}><c r="A${r}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c></row>`

  test('a row without a height is as high as its wrapped text when the file opens (#178)', async () => {
    const long = 'Taxi from the airport to the customer office and back again'
    const v = await wrapped(text(2, long) + text(3, 'Line one\nLine two\nLine three') + text(4, 'No wrap\nwith a break', 0) + text(5, long, 1, ' ht="15"') + text(6, 'x'.repeat(60)))
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 20)
    const look = (start: string) =>
      v.page.evaluate((t) => {
        const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent!.startsWith(t))!
        const c = cell.getBoundingClientRect()
        const s = cell.querySelector('span')!.getBoundingClientRect()
        return { h: c.height, textH: s.height, above: c.top - s.top, below: s.bottom - c.bottom, wider: s.width - c.width, text: cell.textContent }
      }, start)
    for (const t of ['Taxi', 'Line one', 'No wrap', 'xxx']) {
      const x = await look(t)
      if (t === 'Taxi' && x.h === 20) continue // (the second such cell has a height of its own)
      expect(x.above).toBeLessThanOrEqual(0.5)
      expect(x.below).toBeLessThanOrEqual(0.5)
      expect(x.wider).toBeLessThanOrEqual(0.5)
    }
    const height = async (r: number) => (await v.page.locator(`[data-row="${r - 1}"]`).boundingBox())!.height
    expect(await height(2)).toBeGreaterThanOrEqual(70)
    expect(await height(3)).toBeGreaterThanOrEqual(53)
    expect(await height(4)).toBe(20)
    expect((await look('No wrap')).text).toBe('No wrapwith a break')
    expect((await look('No wrap')).textH).toBeLessThan(20)
    // a height the file says stays
    expect(await height(5)).toBe(20)
    // a word with no space breaks in its cell, as on paper
    expect(await height(6)).toBeGreaterThanOrEqual(53)
    // nothing is written: the file still leaves the heights to who opens it
    await v.typeCell('C1', '1')
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<row r="2"(?![^>]* ht=)[^>]*>/)
    // a text taken out: the row is low again
    await v.clickCell('A3')
    await v.page.keyboard.press('Delete')
    await v.page.waitForFunction(() => document.querySelector('[data-row="2"]')!.getBoundingClientRect().height === 20)
    expect(v.errors).toEqual([])
  })

  test('rows fitted above the view do not move it, and a cell gone to far away stays in view (#178)', async () => {
    const long = 'Taxi from the airport to the customer office and back again'
    const v = await wrapped(Array.from({ length: 300 }, (_, i) => text(i + 1, `${i + 1} ${long}`)).join(''))
    const grid = v.page.locator('.de-grid')
    const settle = () => v.page.waitForTimeout(300)
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height > 20)
    await grid.evaluate((e) => (e.scrollTop = 8_000))
    await settle()
    /** where the row headers are, by row */
    const places = () => v.page.evaluate(() => Object.fromEntries([...document.querySelectorAll<HTMLElement>('.de-head-r')].map((e) => [e.dataset.row!, e.getBoundingClientRect().top])))
    const b = (await grid.boundingBox())!
    await v.page.mouse.move(b.x + 200, b.y + 200)
    for (let i = 0; i < 12; i++) {
      const before = await places()
      await v.page.mouse.wheel(0, -300)
      await settle()
      const after = await places()
      const both = Object.keys(before).filter((r) => r in after)
      // the rows still in view have moved down by what was scrolled, no more
      expect(both.length).toBeGreaterThan(3)
      for (const r of both) expect(Math.abs(after[r] - before[r] - 300)).toBeLessThan(2)
    }
    // Ctrl+End: the last cell is in view once its neighbours are read and fitted
    await v.page.mouse.click(b.x + 200, b.y + 200)
    await v.page.keyboard.press('ControlOrMeta+End')
    await settle()
    await settle()
    const seen = await v.page.evaluate(() => {
      const g = document.querySelector('.de-grid')!.getBoundingClientRect()
      const s = document.querySelector('.de-sel')?.getBoundingClientRect()
      return s && { top: s.top - g.top, bottom: g.bottom - s.bottom }
    })
    expect(seen).toBeDefined()
    expect(seen!.top).toBeGreaterThanOrEqual(0)
    expect(seen!.bottom).toBeGreaterThanOrEqual(-1)
    expect(v.errors).toEqual([])
  })

  const ALL =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="24"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf><alignment wrapText="1"/></xf><xf fontId="1"/><xf><alignment textRotation="90"/></xf></cellXfs></styleSheet>'
  /** a workbook of these rows, given to an editable viewer as bytes (a large one does not fit in an address) */
  async function sheetOf(data: string, extra: { head?: string; tail?: string } = {}) {
    const blob = await book({ sheets: [{ name: 'W', rows: data, ...extra }], styles: ALL })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    await v.page.waitForFunction(() => !!window.__setProps)
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'w.xlsx' }), b64)
    await v.page.locator('.de-cell').first().waitFor()
    return v
  }
  const at = (ref: string, v: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`
  const line = (r: number, cells: string, attrs = '') => `<row r="${r}"${attrs}>${cells}</row>`
  const rowHeight = async (v: Viewer, r: number) => (await v.page.locator(`[data-row="${r - 1}"]`).boundingBox())!.height
  const savedRow = async (v: Viewer, r: number) => (await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')).match(new RegExp(`<row r="${r}"[^>]*>`))![0]

  test('a row is measured once: a key press that brings no new row measures nothing (#178)', async () => {
    const col = (c: number) => (c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))) + String.fromCharCode(65 + (c % 26))
    const v = await sheetOf(Array.from({ length: 80 }, (_, r) => line(r + 1, Array.from({ length: 400 }, (_, c) => at(`${col(c)}${r + 1}`, `item ${r}-${c} ok`, 1)).join(''))).join(''))
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height > 20)
    await v.clickCell('A1')
    await v.page.waitForTimeout(1000)
    // every element the view puts in the page to measure text, and those inside it
    await v.page.evaluate(() => {
      const w = window as unknown as { __measured: number }
      w.__measured = 0
      const append = document.body.appendChild.bind(document.body)
      document.body.appendChild = <T extends Node>(n: T) => {
        const el = n as unknown as HTMLElement
        if (el.style?.visibility === 'hidden') w.__measured += Math.max(1, el.childElementCount)
        return append(n) as T
      }
    })
    for (const key of ['ArrowDown', 'ArrowDown', 'ArrowRight', 'ArrowDown', 'ArrowLeft', 'ArrowUp']) {
      await v.page.keyboard.press(key)
      await v.page.waitForTimeout(150)
    }
    expect(await v.page.evaluate(() => (window as unknown as { __measured: number }).__measured)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('Wrap text and a double click on the edge of a row count merged cells as before the view fitted rows (#178)', async () => {
    const long = 'a long text in a merged cell that does not fit in one line of its two columns, so it wraps'
    const v = await sheetOf(line(2, at('A2', long)) + line(3, at('A3', 'A title', 2)), { tail: '<mergeCells count="2"><mergeCell ref="A2:B2"/><mergeCell ref="A3:C3"/></mergeCells>' })
    const title = await rowHeight(v, 3)
    expect(title).toBeGreaterThan(40)
    await v.clickCell('A2')
    await v.btn('Wrap text').click()
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 60)
    const grip = (await v.page.locator('.de-grip-r[data-grip-row="2"]').boundingBox())!
    await v.page.mouse.dblclick(grip.x + 5, grip.y + grip.height / 2)
    await v.page.waitForTimeout(500)
    // the title's row is as high as its font, as a double click made it before
    expect(await rowHeight(v, 3)).toBe(42)
    expect(await savedRow(v, 2)).toContain('ht="146.25" customHeight="1"')
    expect(await savedRow(v, 3)).toContain('ht="31.5"')
    expect(v.errors).toEqual([])
  })

  test('PageDown and PageUp go a view of rows as high as they are, and pass none over (#178)', async () => {
    const v = await sheetOf(Array.from({ length: 300 }, (_, i) => line(i + 1, at(`A${i + 1}`, Array.from({ length: 1 + ((i * 7) % 6) }, (_, k) => `line ${k}`).join('\n'), 1))).join(''))
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 20)
    await v.clickCell('A1')
    /** the rows that show whole */
    const whole = () =>
      v.page.evaluate(() => {
        const g = document.querySelector('.de-grid')!.getBoundingClientRect()
        return [...document.querySelectorAll<HTMLElement>('.de-head-r')].filter((e) => e.getBoundingClientRect().top >= g.top + 21 && e.getBoundingClientRect().bottom <= g.bottom).map((e) => Number(e.dataset.row)).sort((a, b) => a - b)
      })
    for (const key of ['PageDown', 'PageDown', 'PageDown', 'PageDown', 'PageUp', 'PageUp', 'PageUp']) {
      const before = await whole()
      await v.page.keyboard.press(key)
      await v.page.waitForTimeout(300)
      const after = await whole()
      // the next row not yet seen whole is at most the first of those in view now
      if (key === 'PageDown') expect(after[0]).toBeLessThanOrEqual(before[before.length - 1] + 1)
      else expect(after[after.length - 1]).toBeGreaterThanOrEqual(before[0] - 1)
    }
    expect(v.errors).toEqual([])
  })

  test('a turned heading merged across columns grows its row (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', 'x')) + line(6, at('A6', 'A heading turned up', 3)) + line(7, at('A7', 'x')), { tail: '<mergeCells count="1"><mergeCell ref="A6:B6"/></mergeCells>' })
    await v.page.waitForFunction(() => document.querySelector('[data-row="5"]')!.getBoundingClientRect().height > 100)
    expect(v.errors).toEqual([])
  })

  test('a sheet whose default row height was set by hand is not fitted to wrapped text (#178)', async () => {
    const data = line(1, at('A1', 'one\ntwo\nthree', 1)) + line(2, at('A2', 'turned up', 3))
    const v = await sheetOf(data, { head: '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>' })
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 40)
    expect(await rowHeight(v, 1)).toBe(20)
    expect(v.errors).toEqual([])
  })

  test('the underline of an address in an unwrapped cell ends where the address does, at its line break (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', 'http://x.com/a\nmore')))
    const cell = v.page.locator('.de-cell').first()
    expect(await cell.textContent()).toBe('http://x.com/amore')
    expect(await cell.locator('span span').allTextContents()).toEqual(['http://x.com/a'])
  })

  test('rows deleted so that the row the view holds is past the end: the sheet scrolls to its ends again (#178)', async () => {
    const v = await sheetOf(Array.from({ length: 1200 }, (_, i) => line(i + 1, at(`A${i + 1}`, `${i + 1} one\ntwo\nthree\nfour`, 1))).join(''))
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 20)
    /** the first row (from 1) that starts in view */
    const first = () =>
      v.page.evaluate(() => {
        const top = document.querySelector('.de-grid')!.getBoundingClientRect().top + 21
        return Math.min(...[...document.querySelectorAll<HTMLElement>('.de-head-r')].filter((e) => e.getBoundingClientRect().top >= top).map((e) => Number(e.dataset.row) + 1))
      })
    // the rows from 2 to one far down are selected
    await v.clickCell('A2')
    await v.page.locator('.de-grid').evaluate((e) => (e.scrollTop = e.scrollHeight * 0.66))
    await v.page.waitForTimeout(800)
    await v.page.keyboard.down('Shift')
    const far = (await v.page.locator('.de-grid').boundingBox())!
    await v.page.mouse.click(far.x + 80, far.y + 300)
    await v.page.keyboard.up('Shift')
    const g = (await v.page.locator('.de-grid').boundingBox())!
    await v.page.mouse.move(g.x + 300, g.y + 300)
    const wheel = async (dy: number) => {
      await v.page.mouse.wheel(0, dy)
      await v.page.waitForTimeout(250)
    }
    for (let i = 0; i < 4; i++) await wheel(40_000)
    expect(await first()).toBeGreaterThan(1180)
    await v.pick('Insert, delete or hide rows & columns', /Delete row/)
    await v.page.waitForTimeout(800)
    await v.page.mouse.move(g.x + 300, g.y + 300)
    for (let i = 0; i < 40 && (await first()) > 1; i++) await wheel(-1500)
    expect(await first()).toBe(1)
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.page.waitForTimeout(300)
    let was = 1
    for (let i = 0; i < 14; i++) {
      await wheel(600)
      const now = await first()
      expect(now).toBeGreaterThan(was)
      was = now
    }
    expect(was).toBeGreaterThan(100)
    expect(v.errors).toEqual([])
  })

  test('a press on the edge of a row or a column that does not move writes nothing (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', 'one\ntwo\nthree', 1)) + line(2, at('A2', 'x')))
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height > 20)
    for (const grip of ['.de-grip-r[data-grip-row="0"]', '.de-grip-r[data-grip-row="1"]', '.de-grip-c[data-grip-col="0"]']) {
      const b = (await v.page.locator(grip).boundingBox())!
      await v.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2)
      await v.page.waitForTimeout(300)
    }
    // something to save
    await v.typeCell('B2', '1')
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    expect(xml).not.toMatch(/<row [^>]*ht=/)
    expect(xml).not.toContain('<col ')
    expect(v.errors).toEqual([])
  })

  test('a double click on the edge of a row fits a word wider than its cell as the grid breaks it (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', `ABC-${'1234567890'.repeat(6)}`, 1), ' ht="60" customHeight="1"') + line(2, at('A2', 'x')))
    const b = (await v.page.locator('.de-grip-r[data-grip-row="0"]').boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height !== 60)
    await v.page.waitForTimeout(500)
    const cut = await v.page.evaluate(() => {
      const cell = document.querySelector<HTMLElement>('.de-cell')!
      return cell.getBoundingClientRect().top - cell.querySelector('span')!.getBoundingClientRect().top
    })
    expect(cut).toBeLessThanOrEqual(0.5)
    expect(v.errors).toEqual([])
  })

  test('N1-023: double click on the edge of a column fits it to its text', async () => {
    const v = await open()
    await v.typeCell('K5', 'fit this column to the text in it')
    const w0 = await headSize(v, 'c', 'K')
    const b = (await v.page.locator('.de-grip-c[data-grip-col="10"]').boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.waitForFunction(([w]) => [...document.querySelectorAll('.de-head-c')].find((e) => e.textContent === 'K')!.getBoundingClientRect().width > (w as number) * 2, [w0])
    const w1 = await headSize(v, 'c', 'K')
    // the text fits (a little air at the edge), and the width was written
    const s = (await cellBox(v, 'K5'))!
    expect(s.w).toBe(w1)
    expect(await v.page.evaluate(() => { const c = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((e) => e.textContent === 'fit this column to the text in it')!; return c.scrollWidth <= c.clientWidth + 1 })).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('N1-023: a column widens when a currency typed into it would show ####', async () => {
    const v = await open()
    await v.typeCell('K20', '1234567.891')
    const w0 = await headSize(v, 'c', 'K')
    await v.clickCell('K20')
    await v.btn('Format as currency').click()
    await shownIs(v, 'K20', '$1,234,567.89')
    const w1 = await headSize(v, 'c', 'K')
    expect(w1).toBeGreaterThan(w0)
    // a longer amount typed later into the column: it grows again (the width is still the one given here, not the user's)
    await v.typeCell('K21', '$123,456,789,012.25')
    await shownIs(v, 'K21', '$123,456,789,012.25')
    const w2 = await headSize(v, 'c', 'K')
    expect(w2).toBeGreaterThan(w1)
    // a width the user set is kept: what does not fit shows ####, as in Excel
    const head = (await v.page.locator('.de-head-c').filter({ hasText: /^L$/ }).first().boundingBox())!
    await v.page.mouse.move(head.x - 1, head.y + head.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(head.x - 61, head.y + head.height / 2, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(200)
    const set = await headSize(v, 'c', 'K')
    expect(set).toBeLessThan(w2 - 30)
    await v.typeCell('K22', '$999,123,456,789,012.25')
    await v.page.waitForTimeout(300)
    expect(await headSize(v, 'c', 'K')).toBe(set)
    expect(v.errors).toEqual([])
  })

  test('N1-012: a number in a column of the default width is shown in what fits, in the font the browser has: never wider than its cell', async () => {
    const v = await open()
    const typed = ['1234567', '0.123456789', '123456789012', '-1234567.891', '0.000012345678']
    for (const [i, t] of typed.entries()) await v.typeCell(`K${20 + i}`, t)
    await v.clickCell('J10')
    for (const [i, t] of typed.entries()) {
      const p = await v.cellPoint(`K${20 + i}`)
      const box = await v.page.evaluate(({ x, y }) => {
        const cell = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.de-cell')).find(Boolean)!
        const span = cell.querySelector('span')!
        return { text: span.textContent ?? '', left: span.getBoundingClientRect().left, cellLeft: cell.getBoundingClientRect().left }
      }, p)
      // (a number is drawn from the right edge: one too wide loses its first digits)
      expect(box.left).toBeGreaterThanOrEqual(box.cellLeft)
      expect(box.text).not.toMatch(/^#/)
      // (how many digits fit is the font's business: the first one at least)
      expect(Number(box.text)).toBeCloseTo(Number(t), -Math.floor(Math.log10(Math.abs(Number(t)))))
    }
    expect(v.errors).toEqual([])
  })

  test('N1-023: a number format typed by hand ("Custom format…")', async () => {
    const v = await open()
    await v.typeCell('J10', '1234567')
    await v.typeCell('J11', '2024-01-15')
    const custom = async (ref: string, code: string) => {
      await v.clickCell(ref)
      await v.pick('Number format', 'Custom format…')
      const input = v.page.locator('.de-tb-pop .de-prompt input')
      await input.fill(code)
      await input.press('Enter')
      await v.page.waitForTimeout(300)
    }
    await custom('J10', '#,##0 "đ"')
    expect(await v.shown('J10')).toBe('1,234,567 đ')
    await custom('J11', 'ddd dd/mm')
    expect(await v.shown('J11')).toBe('Mon 15/01')
    // the grid has the keys again, and the format of the cell is offered as "Custom"
    await v.clickCell('J10')
    expect(await v.page.locator('button[aria-label^="Number format"]').first().getAttribute('aria-label')).toBe('Number format: Custom')
    const s = await saved(v)
    expect(s.cell('J10')).toBe('1,234,567 đ')
    expect(s.cell('J11')).toBe('Mon 15/01')
    expect(v.errors).toEqual([])
  })

  test('P2-037: text tilted from the bar is shown whole: its row grows, and it goes out over the cells to the right', async () => {
    const v = await open()
    await v.typeCell('J10', 'Rotate this text 45')
    await v.clickCell('J10')
    const before = (await cellBox(v, 'J10'))!.h
    await v.pick('Text rotation', 'Tilt up')
    await v.page.waitForTimeout(500)
    await v.clickCell('L12')
    const p = await v.cellPoint('J10')
    const box = await v.page.evaluate(({ x, y }) => {
      const cell = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.de-cell')).find(Boolean)!
      const c = cell.getBoundingClientRect()
      const t = cell.querySelector('span')!.getBoundingClientRect()
      return { top: c.top, bottom: c.bottom, left: c.left, h: c.height, tTop: t.top, tBottom: t.bottom, tLeft: t.left }
    }, p)
    expect(box.h).toBeGreaterThan(before + 30)
    // the turned text is inside the rows of its cell, and starts in it
    expect(box.tTop).toBeGreaterThanOrEqual(box.top - 1)
    expect(box.tBottom).toBeLessThanOrEqual(box.bottom + 1)
    expect(box.tLeft).toBeGreaterThanOrEqual(box.left - 1)
    expect(v.errors).toEqual([])
  })

  test('N1-021: at 390 px wide every button of the top bar can be reached', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', onSave: true }, { viewport: { width: 390, height: 844 } })
    const r = await v.page.evaluate(() => {
      const bar = document.querySelector<HTMLElement>('.de-bar')!
      const edge = Math.max(...[...bar.querySelectorAll<HTMLElement>('button')].map((b) => b.getBoundingClientRect().right))
      const scrolls = ['auto', 'scroll'].includes(getComputedStyle(bar).overflowX)
      return { edge, over: bar.scrollWidth > bar.clientWidth + 1, scrolls, comments: !!bar.querySelector('.de-cm-toggle') }
    })
    expect(r.comments).toBe(true)
    // every button is on the screen, or the bar scrolls to it
    expect(r.edge <= 391 || (r.over && r.scrolls)).toBe(true)
    expect(await v.page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(390)
  })
})

describe('xlsx rendering (QA 19/11/2026, P2-037)', () => {
  // a shared string with parts in fonts of their own
  const RICH = {
    parts: {
      'xl/sharedStrings.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">' +
        '<si><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>Bold</t></r><r><t xml:space="preserve"> then plain</t></r></si></sst>',
    },
    rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
    types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
  }

  test('pattern fills are mixed colors, diagonal borders are drawn, shrink to fit scales the text', async () => {
    const styles =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border></borders>' +
      '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="1" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment shrinkToFit="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment textRotation="45"/></xf></cellXfs></styleSheet>'
    const blob = await book({ sheets: [{ name: 'Look', rows: rows([[{ s: 1, v: 'pat' }, { s: 2, v: 'dia' }, { s: 3, v: 'shrink this long text into its cell' }, 'plain long text that is not shrunk at all'], [{ s: 4, v: 'Rotate 45 degrees' }]]) + '<row r="3"><c r="A3" t="s"><v>0</v></c></row>' }], styles, ...RICH })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'look.xlsx' })
    const look = (text: string) =>
      v.page.evaluate((t) => {
        const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === t)!
        const span = cell.querySelector('span') as HTMLElement
        const cs = getComputedStyle(cell)
        return { bg: cs.backgroundColor, image: cs.backgroundImage, transform: span.style.transform, textW: span.getBoundingClientRect().width, cellW: cell.getBoundingClientRect().width }
      }, text)
    expect((await look('pat')).bg).toBe('rgb(255, 223, 223)')
    const d = await look('dia')
    expect(d.image).toContain('linear-gradient')
    expect(d.image).toContain('rgb(255, 0, 0)')
    const sh = await look('shrink this long text into its cell')
    expect(sh.transform).toContain('scale(')
    expect(sh.textW).toBeLessThanOrEqual(sh.cellW)
    expect((await look('plain long text that is not shrunk at all')).transform).toBe('')
    // tilted text in a row that says no height: the row is as tall as the text needs, in the view
    const tilt = await v.page.evaluate(() => {
      const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === 'Rotate 45 degrees')!
      const c = cell.getBoundingClientRect()
      const t = cell.querySelector('span')!.getBoundingClientRect()
      return { h: c.height, top: c.top, bottom: c.bottom, tTop: t.top, tBottom: t.bottom }
    })
    expect(tilt.h).toBeGreaterThan(60)
    expect(tilt.tTop).toBeGreaterThanOrEqual(tilt.top - 1)
    expect(tilt.tBottom).toBeLessThanOrEqual(tilt.bottom + 1)
    // rich text: each part in its font
    const rich = await v.page.evaluate(() => {
      const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === 'Bold then plain')!
      return [...cell.querySelectorAll<HTMLElement>('span > span')].map((x) => ({ t: x.textContent, w: getComputedStyle(x).fontWeight, color: getComputedStyle(x).color }))
    })
    expect(rich.map((x) => x.t)).toEqual(['Bold', ' then plain'])
    expect(Number(rich[0].w)).toBeGreaterThanOrEqual(700)
    expect(rich[0].color).toBe('rgb(255, 0, 0)')
    expect(Number(rich[1].w)).toBeLessThan(700)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx whole columns and rows (QA 19/11/2026, P2-042)', () => {
  const yellow = /background: (rgb\(255, 255, 0\)|#ffff00)/
  const fill = async (v: Viewer) => {
    await v.btn('Fill color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#ffff00"]').click()
    await v.page.waitForTimeout(400)
  }

  test('a fill given to a column or a row selected by its header is the format of the column / row: shown in its empty cells, kept by what is typed there, saved without a cell per place', async () => {
    const v = await open()
    await v.page.locator('.de-head-c[data-col="12"]').click()
    await fill(v)
    await v.clickCell('J10')
    expect((await cellBox(v, 'M20'))?.style ?? '').toMatch(yellow)
    expect((await cellBox(v, 'L20'))?.style ?? '').not.toMatch(yellow)
    await v.typeCell('M15', 'typed')
    expect((await cellBox(v, 'M15'))?.style ?? '').toMatch(yellow)

    await v.page.locator('.de-head-r[data-row="21"]').click()
    await fill(v)
    await v.clickCell('J10')
    expect((await cellBox(v, 'K22'))?.style ?? '').toMatch(yellow)
    expect((await cellBox(v, 'K23'))?.style ?? '').not.toMatch(yellow)

    const z = await unzip(new Blob([(await v.save()).bytes]))
    const xml = await z.text(z.paths.find((p) => /worksheets\/sheet1\.xml$/.test(p))!)
    expect(xml).toMatch(/<col [^>]*min="13"[^>]*style="\d+"/)
    expect(xml).toMatch(/<row r="22"[^>]* s="\d+"[^>]*customFormat="1"|<row r="22"[^>]*customFormat="1"[^>]* s="\d+"/)
    // the column holds what was typed and where the row crosses it, not a cell per row
    expect((xml.match(/<c r="M\d+"/g) ?? []).length).toBeLessThan(10)

    // Undo takes the formats back, one at a time (Save left the focus in the grid)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'K22'))?.style ?? '').not.toMatch(yellow)
    expect((await cellBox(v, 'M20'))?.style ?? '').toMatch(yellow)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'M20'))?.style ?? '').not.toMatch(yellow)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx dynamic arrays', () => {
  test('a formula that gives several values fills the cells under it; a cell in the way makes it #SPILL!; saved', async () => {
    const v = await open()
    await v.typeCell('J10', '=SEQUENCE(3)')
    await shownIs(v, 'J10', '1')
    await shownIs(v, 'J11', '2')
    await shownIs(v, 'J12', '3')
    await v.typeCell('K10', '=SUM(J10#)')
    await shownIs(v, 'K10', '6')
    expect(await v.formula('K10')).toBe('=SUM(J10#)')
    // typed over a value it filled: nothing is filled until Undo gives the cell back
    await v.typeCell('J11', 'x')
    await shownIs(v, 'J10', '#SPILL!')
    await shownIs(v, 'J12', '')
    await v.clickCell('N20')
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'J10', '1')
    await shownIs(v, 'J11', '2')
    await shownIs(v, 'K10', '6')
    // a formula of single values with names of its own
    await v.typeCell('L10', '=LET(x,J10,y,J11,x+y)')
    await shownIs(v, 'L10', '3')
    const s = await saved(v)
    expect(s.cell('J12')).toBe('3')
    expect(s.cell('K10')).toBe('6')
    expect(v.errors).toEqual([])
  })

  test('#35: pasted into several cells, or filled as a block, every copy fills the cells under it; saved', async () => {
    const v = await open()
    await v.typeCell('J10', '=SEQUENCE(3)')
    await shownIs(v, 'J12', '3')
    // one copied cell into two: the second copy is a dynamic array formula too
    await v.clickCell('J10')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.selectRange('L10', 'M10')
    await v.page.keyboard.press('ControlOrMeta+v')
    for (const col of ['L', 'M']) for (const [r, x] of [[10, '1'], [11, '2'], [12, '3']] as const) await shownIs(v, `${col}${r}`, x)
    expect(await v.formula('M10')).toBe('=SEQUENCE(3)')
    // the fill handle repeats a block of two cells the same way
    await v.typeCell('P10', '=SEQUENCE(2)')
    await v.typeCell('Q10', '=SEQUENCE(2)*10')
    await v.selectRange('P10', 'Q10')
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const to = await v.cellPoint('T10')
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 6 })
    await v.page.mouse.up()
    for (const [ref, x] of [['R10', '1'], ['R11', '2'], ['S10', '10'], ['S11', '20'], ['T10', '1'], ['T11', '2']] as const) await shownIs(v, ref, x)
    const { bytes } = await v.save()
    const s = await xlsxSheet(bytes)
    for (const [ref, x] of [['M11', '2'], ['M12', '3'], ['T11', '2']] as const) expect(s.cell(ref)).toBe(x)
    const z = await unzip(new Blob([bytes]))
    const xml = await z.text(z.paths.find((p) => /worksheets\/sheet1\.xml$/.test(p))!)
    for (const ref of ['L10', 'M10', 'R10', 'S10', 'T10']) expect(xml).toMatch(new RegExp(`<c r="${ref}"[^>]* cm="\\d+"`))
    expect(v.errors).toEqual([])
  })
})

describe('xlsx numbers typed in a locale (#17)', () => {
  const openIn = async (locale?: string, browser?: string) => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true, ...(locale ? { locale } : {}) }, { locale: browser })
    await v.page.locator('.de-ebar').waitFor()
    return v
  }
  /** type and value of saved cells (column A to Z) */
  const kinds = async (v: Viewer, refs: string[]) => {
    const s = await saved(v)
    const out: [string, string, string][] = []
    for (const ref of refs) {
      const [, col, row] = /^([A-Z])(\d+)$/.exec(ref)!
      const d: any = await s.engine.call('xlsx.cell', [0, Number(row) - 1, col.charCodeAt(0) - 65])
      out.push([ref, d?.type, d?.value])
    }
    return out
  }
  const sizeBox = (v: Viewer) => v.page.locator('input[aria-label="Font size"]').first()
  const typeSize = async (v: Viewer, text: string) => {
    await sizeBox(v).click()
    await sizeBox(v).fill(text)
    await sizeBox(v).press('Enter')
    await v.page.waitForTimeout(300)
  }
  const stylesXml = async (v: Viewer) => (await unzip(new Blob([(await v.save()).bytes]))).text('xl/styles.xml')
  /** the box shows a size typed once the worker has set it: until then the size the cell had (a fixed wait read that) */
  const sizeShows = async (v: Viewer, text: string) => {
    await v.page
      .waitForFunction((t) => (document.querySelector('input[aria-label="Font size"]') as HTMLInputElement | null)?.value === t, text, { timeout: 10_000 })
      // (not in time: the comparison below says what is there)
      .catch(() => {})
    expect(await sizeBox(v).inputValue()).toBe(text)
  }

  test('de-DE: 1,5 and 1.234,5 are numbers, 1.5 is text; the formula bar shows 1,5 and an edit of it stays 1.5', async () => {
    const v = await openIn('de-DE')
    await v.typeCell('J10', '1,5')
    await v.typeCell('J11', '1.234,5')
    await v.typeCell('J12', '1.5')
    await v.typeCell('J13', '=J10*2')
    expect(await v.shown('J13')).toBe('3')
    expect(await v.formula('J10')).toBe('1,5')
    expect(await v.formula('J13')).toBe('=J10*2')
    // edited again: what is shown is what is read
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('0')
    // (the edit opens once the worker has said what the cell holds: an Enter before that goes to the grid)
    await v.page.waitForFunction(() => (document.querySelector('textarea.de-cell-edit') as HTMLTextAreaElement | null)?.value === '1,50', null, { timeout: 10_000 })
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    expect(await v.formula('J10')).toBe('1,5')
    expect(await v.shown('J13')).toBe('3')
    expect(await kinds(v, ['J10', 'J11', 'J12', 'J13'])).toEqual([
      ['J10', 'number', '1.5'],
      ['J11', 'number', '1234.5'],
      ['J12', 'string', '1.5'],
      ['J13', 'number', '3'],
    ])
    expect(v.errors).toEqual([])
  })

  test('without a locale (in a German browser): 1,5 stays text, 1.5 is a number, as before', async () => {
    const v = await openIn(undefined, 'de-DE')
    await v.typeCell('J10', '1,5')
    await v.typeCell('J11', '1.5')
    await v.typeCell('J12', '1,234')
    expect(await v.formula('J11')).toBe('1.5')
    expect(await kinds(v, ['J10', 'J11', 'J12'])).toEqual([
      ['J10', 'string', '1,5'],
      ['J11', 'number', '1.5'],
      ['J12', 'number', '1234'],
    ])
    expect(v.errors).toEqual([])
  })

  test('the font size box: 12,5 in de-DE; 12,5 and 12.5 without a locale; what is not a size keeps the size it had', async () => {
    const de = await openIn('de-DE')
    await de.clickCell('J10')
    const was = await sizeBox(de).inputValue()
    await typeSize(de, '12.5')
    expect(await sizeBox(de).inputValue()).toBe(was)
    await typeSize(de, '12,5')
    await sizeShows(de, '12,5')
    expect(await stylesXml(de)).toContain('<sz val="12.5"/>')
    expect(de.errors).toEqual([])

    const none = await openIn()
    await none.clickCell('J10')
    expect(await sizeBox(none).inputValue()).toBe(was)
    for (const bad of ['12pt', '1.2.5', '1,2,5', '1,234', '']) {
      await typeSize(none, bad)
      expect([bad, await sizeBox(none).inputValue()]).toEqual([bad, was])
    }
    expect(await stylesXml(none)).not.toContain('<sz val="12.5"/>')
    // without a locale the size box alone reads a decimal comma (#17): a size has no grouping
    await typeSize(none, '12,5')
    await sizeShows(none, '12.5')
    expect(await stylesXml(none)).toContain('<sz val="12.5"/>')
    await typeSize(none, '14.5')
    await sizeShows(none, '14.5')
    expect(await stylesXml(none)).toContain('<sz val="14.5"/>')
    expect(none.errors).toEqual([])
  })
})
