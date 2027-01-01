/** A click on a chart, a picture or a shape: the keys after it do not empty or write over the cells hidden there (#1252) */
import { afterAll, expect, test } from 'bun:test'
import { overBook } from '../test/xlsx-over-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (file: Blob, params = {}) => {
  const v = await viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'x.xlsx', editable: true, onSave: true, ...params },
    { viewport: { width: 1300, height: 700 } },
  )
  return v
}
const drawn = async (v: Viewer) => {
  await v.page.locator('.de-xl-chart').waitFor()
  await v.page.waitForFunction(() => [...document.querySelectorAll<HTMLImageElement>('.de-grid img')].length >= 3 && [...document.querySelectorAll<HTMLImageElement>('.de-grid img')].every((i) => i.complete))
}
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const at = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
/** a number typed in a cell that nothing covers, once the total has it: all that was sent before is done */
const settled = async (v: Viewer, ref: string, total: string) => {
  await v.typeCell(ref, '1')
  await v.waitShown('A1', total)
}

/** an address typed in the Name box, and the keyboard back in the grid: what is pressed before is the field's */
const goTo = async (v: Viewer, ref: string) => {
  await v.page.locator('.de-fx-ref input').click()
  await v.page.keyboard.type(ref)
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-cell-sink'))
}

test('a chart, a picture, an oval, a text box: Delete, typing, F2, Backspace, cut, paste and the keys that fill do nothing, and it is said', async () => {
  const v = await open(await overBook())
  await drawn(v)
  await v.clickCell('B5')
  for (const ref of ['D5', 'H3', 'K3', 'D13', 'L12']) {
    await v.clickCell(ref)
    // (the cell that was selected stays it: it can be seen)
    expect([ref, await at(v)]).toEqual([ref, 'B5'])
    await keys(v, 'Delete')
    expect(await v.toast()).toContain('lies over the cells')
    await v.page.keyboard.type('7')
    await keys(v, 'F2', 'Backspace', 'ControlOrMeta+d', 'ControlOrMeta+r', 'Control+Semicolon', 'Alt+Equal', 'ControlOrMeta+x')
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
    const p = await v.cellPoint(ref)
    await v.page.mouse.dblclick(p.x, p.y)
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
  }
  // drawn over the chart: no block of cells
  const [a, b] = [await v.cellPoint('C3'), await v.cellPoint('E7')]
  await v.page.mouse.move(a.x, a.y)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x, b.y, { steps: 4 })
  await v.page.mouse.up()
  await keys(v, 'Delete')
  expect(await at(v)).toBe('B5')
  await settled(v, 'P19', '280')
  expect(v.errors).toEqual([])
})

test('the keys are the cells’ again once one is chosen: a click, an arrow, the Name box, Escape', async () => {
  const v = await open(await overBook())
  await drawn(v)
  await v.clickCell('P1')
  await v.clickCell('D5')
  await keys(v, 'ArrowDown', 'Delete')
  await v.waitShown('A1', '279')
  expect(await at(v)).toBe('P2')
  await v.clickCell('D5')
  await keys(v, 'Escape', 'ArrowDown')
  await v.clickCell('D5')
  await keys(v, 'Escape', 'Delete')
  await v.waitShown('A1', '278')
  await v.clickCell('D5')
  await v.typeCell('P4', '11')
  await v.waitShown('A1', '288')
  // a hidden cell can be gone to by name, and then it is meant
  await v.clickCell('D5')
  await goTo(v, 'D5')
  await keys(v, 'Delete')
  await v.waitShown('A1', '287')
  // so is the one that is selected already
  await v.clickCell('P5')
  await v.clickCell('D13')
  await goTo(v, 'P5')
  await keys(v, 'Delete')
  await v.waitShown('A1', '286')
  // the formula bar is of the cell that is selected
  await v.clickCell('P6')
  await v.clickCell('D5')
  await v.page.locator('.de-fx-input').click()
  await v.page.keyboard.type('0')
  await keys(v, 'Enter')
  await v.waitShown('A1', '295')
  expect(v.errors).toEqual([])
})

test('a cell that can be seen is clicked as before: in an outline, beside an oval, through what is clear of a picture', async () => {
  const v = await open(await overBook())
  await drawn(v)
  let total = 280
  for (const ref of ['H12', 'C11', 'N3', 'H17', 'G5']) {
    await v.clickCell(ref)
    expect(await at(v)).toBe(ref)
    await keys(v, 'Delete')
    await v.waitShown('A1', String(--total))
  }
  // a formula being typed takes the cell under the chart, as before
  await v.clickCell('B10')
  await v.page.keyboard.type('=')
  await v.clickCell('D5')
  expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('=D5')
  await keys(v, 'Escape')
  expect(v.errors).toEqual([])
})

test('a picture with a fill of its own hides the cells under its clear half too', async () => {
  const v = await open(await overBook({ ground: '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' }))
  await drawn(v)
  await v.clickCell('B5')
  for (const ref of ['K3', 'N3']) {
    await v.clickCell(ref)
    expect([ref, await at(v)]).toEqual([ref, 'B5'])
    await keys(v, 'Delete')
    expect(await v.toast()).toContain('lies over the cells')
  }
  await settled(v, 'P19', '280')
  expect(v.errors).toEqual([])
})

test('a right click on a chart chooses the cell under it: cut and pasted, typed in, also after a click on the chart', async () => {
  const v = await open(await overBook())
  await v.page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
  await drawn(v)
  const menu = async (ref: string) => {
    const p = await v.cellPoint(ref)
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').waitFor()
    expect(await at(v)).toBe(ref)
  }
  await v.clickCell('B5')
  await menu('D5')
  await keys(v, 'Escape')
  await v.page.keyboard.type('41')
  await keys(v, 'Enter')
  await v.waitShown('A1', '320')
  await v.clickCell('D6')
  await menu('D5')
  await v.page.locator('.de-ctx').getByText('Cut', { exact: true }).click()
  await v.clickCell('B7')
  await keys(v, 'ControlOrMeta+v')
  await v.waitShown('B7', '41')
  await v.waitShown('A1', '279')
  // the menu of the cell that is selected already
  await v.clickCell('D6')
  await menu('B7')
  await keys(v, 'Escape', 'Delete')
  await v.waitShown('B7', '')
  expect(v.errors).toEqual([])
})

test('a link in a text box over the cells opens; a picture with a link is a picture', async () => {
  const v = await open(await overBook({ link: 'https://example.com/figures' }))
  await drawn(v)
  await v.page.context().route('**/*example.com/**', (r) => r.fulfill({ body: 'here' }))
  await v.clickCell('B5')
  const [opened] = await Promise.all([v.page.context().waitForEvent('page'), v.page.locator('.de-xl-shapes a').click()])
  expect(opened.url()).toBe('https://example.com/figures')
  await opened.close()
  await v.clickCell('H3')
  await keys(v, 'Delete')
  expect(await v.toast()).toContain('lies over the cells')
  await settled(v, 'P19', '280')
  expect(v.errors).toEqual([])
})

test('a press on the chart while an Undo is under way chooses no cell either, and what is typed or pressed after it is refused', async () => {
  const v = await open(await overBook())
  await drawn(v)
  await v.typeCell('P4', '7')
  await v.waitShown('A1', '286')
  await v.clickCell('B5')
  const p = await v.cellPoint('D5')
  // (all in one turn of the page: the Undo is not done before the press)
  await v.page.evaluate(({ x, y }) => {
    const key = (key: string, code: string, metaKey = false, ctrlKey = false) => document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key, code, metaKey, ctrlKey, bubbles: true, cancelable: true }))
    const mac = /Mac/.test(navigator.platform)
    key('z', 'KeyZ', mac, !mac)
    const t = document.elementFromPoint(x, y)!
    for (const type of ['mousedown', 'mouseup']) t.dispatchEvent(new MouseEvent(type, { clientX: x, clientY: y, button: 0, buttons: type === 'mousedown' ? 1 : 0, bubbles: true, cancelable: true }))
    key('Delete', 'Delete')
  }, p)
  await v.waitShown('A1', '280')
  await settled(v, 'P19', '280')
  expect(await at(v)).not.toBe('D5')
  expect(v.errors).toEqual([])
})

let server: ReturnType<typeof Bun.spawn> | undefined
afterAll(() => server?.kill())

test('in a room: another takes the chart away while it is pressed, and the keys are the cell’s again', async () => {
  const PORT = 21_000 + Math.floor(Math.random() * 1000)
  const http = `http://localhost:${PORT}`
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 200 && !(await fetch(http).then((r) => r.ok, () => false)); i++) await Bun.sleep(50)
  await fetch(`${http}/rooms/over/file`, { method: 'PUT', body: await overBook(), headers: { 'X-File-Name': 'x.xlsx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${http}/rooms/over/file?base=0`, name: 'x.xlsx', collab: `ws://localhost:${PORT}/collab`, room: 'over', user, base: 0, editable: true }, { viewport: { width: 1300, height: 700 } })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    return v
  }
  const [ann, ben] = [await join('Ann'), await join('Ben')]
  await drawn(ben)
  await ben.clickCell('P19')
  await ben.clickCell('D5')
  await keys(ben, 'Delete')
  expect(await ben.toast()).toContain('lies over the cells')
  // (the chart goes with the rows it lies on)
  await ann.selectRange('B2', 'B9')
  await ann.pick('Insert, delete or hide rows & columns', 'Delete row(s)')
  await ben.waitShown('A1', '168')
  await ben.page.waitForFunction(() => !document.querySelector('.de-xl-chart'))
  expect(await at(ben)).toBe('P11')
  await keys(ben, 'Delete')
  await ben.waitShown('A1', '167')
  expect([...ann.errors, ...ben.errors]).toEqual([])
})

test('the grid has the keyboard after the Name box only with the cell gone to: a Delete at once empties that one', async () => {
  const v = await open(await overBook())
  await drawn(v)
  await v.typeCell('P4', '7')
  await v.waitShown('A1', '286')
  await v.clickCell('P4')
  await v.clickCell('D5')
  // (as soon as the keyboard is in the grid: no key of a test is as quick)
  await v.page.evaluate(() => {
    const once = (e: FocusEvent) => {
      const el = e.target as HTMLElement
      if (!el.classList.contains('de-cell-sink')) return
      document.removeEventListener('focusin', once)
      queueMicrotask(() => el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', code: 'Delete', bubbles: true, cancelable: true })))
    }
    document.addEventListener('focusin', once)
  })
  await goTo(v, 'D5')
  // (279: P4 emptied)
  await v.waitShown('A1', '285')
  await v.waitShown('P4', '7')
  expect(v.errors).toEqual([])
})
