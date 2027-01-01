/** #1221, #1253: what is being typed in a room follows what others move, and goes nowhere it was not meant for */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import type { WebSocketRoute } from 'playwright-core'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const PORT = 22_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null

beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

const grid = Array.from({ length: 6 }, (_, r) => ['a', 'b', 'c'].map((c) => c + (r + 1)))

async function room() {
  const id = 'typing-' + Math.random().toString(36).slice(2, 8)
  const file = await book({ sheets: [{ name: 'Sheet1', rows: rows(grid) }] })
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'typing.xlsx' } })
  return id
}

/** a viewer in room `id` whose hub is `lag` ms away (each way); `hush` drops what is sent without a word, `cut` closes the socket */
async function join(id: string, user: string, lag = 0) {
  const link = { lag, down: false, quiet: false, open: [] as WebSocketRoute[] }
  const v = await viewer(
    { src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'typing.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true },
    {
      setup: (v) =>
        v.page.routeWebSocket(/\/collab/, (ws) => {
          if (link.down) return void ws.close()
          link.open.push(ws)
          const to = ws.connectToServer()
          const delayed = (send: (m: string | Buffer) => void) => {
            let chain = Promise.resolve()
            return (m: string | Buffer) => {
              const at = Date.now() + link.lag
              chain = chain.then(async () => {
                await Bun.sleep(Math.max(0, at - Date.now()))
                if (!link.down && !link.quiet) send(m)
              })
            }
          }
          ws.onMessage(delayed((m) => to.send(m)))
          to.onMessage(delayed((m) => ws.send(m)))
        }),
    },
  )
  await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
  const cut = async () => {
    link.down = true
    for (const ws of link.open) await ws.close().catch(() => {})
  }
  return { v, link, cut, heal: () => void ((link.down = false), (link.quiet = false)) }
}

const menu = async (v: Viewer, cell: string, item: string | RegExp) => {
  await v.page.waitForTimeout(600)
  const p = await v.cellPoint(cell)
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.getByRole('menuitem', { name: item }).click()
}
const editor = (v: Viewer) => v.page.locator('textarea.de-cell-edit')
const caret = (v: Viewer) => editor(v).evaluate((el: HTMLTextAreaElement) => el.value.slice(0, el.selectionStart) + '|' + el.value.slice(el.selectionStart))
const until = async (what: () => Promise<unknown>, want: unknown) => {
  let got: unknown
  for (let i = 0; i < 150; i++) {
    got = await what()
    if (JSON.stringify(got) === JSON.stringify(want)) return
    await Bun.sleep(100)
  }
  expect(got).toEqual(want)
}
const saved = async (v: Viewer, ...refs: string[]) => {
  const s = await xlsxSheet((await v.save()).bytes)
  return refs.map((r) => s.cell(r))
}
const note = (v: Viewer, text: string) => v.page.locator('.de-toast', { hasText: text }).first().waitFor({ timeout: 15_000 })

describe('what is typed follows what others move (#1221)', () => {
  test('a formula not finished, its caret, and Ctrl+Z in the box', async () => {
    const id = await room()
    const a = (await join(id, 'Ann')).v
    const b = (await join(id, 'Bob')).v
    await a.clickCell('E3')
    await a.page.keyboard.type('=SUM(C2:C4')
    // (F2: the arrows move in the text, not on the sheet)
    await a.page.keyboard.press('F2')
    for (let i = 0; i < 2; i++) await a.page.keyboard.press('Shift+ArrowLeft')
    await a.page.keyboard.press('ArrowLeft')
    await a.page.keyboard.press('ArrowRight')
    const before = await caret(a)
    await menu(b, 'A1', 'Insert 1 row above')
    await until(() => editor(a).inputValue(), '=SUM(C3:C5')
    expect(before).toBe('=SUM(C2:C|4')
    expect(await caret(a)).toBe('=SUM(C3:C|5')
    // (the field's own Undo does not bring the old addresses back)
    await a.page.keyboard.press('ControlOrMeta+z')
    await a.page.waitForTimeout(300)
    expect(await editor(a).inputValue()).not.toContain('C2:C4')
    await editor(a).fill('=SUM(C3:C5')
    await a.page.keyboard.press('Enter')
    for (const v of [a, b]) await until(() => v.formula('E4'), '=SUM(C3:C5)')
    expect(a.errors).toEqual([])
  })

  test('a reference being picked, and what is typed in the Name box, a link and a validation range', async () => {
    const id = await room()
    const a = (await join(id, 'Ann')).v
    const b = (await join(id, 'Bob')).v
    await a.clickCell('E1')
    await a.page.keyboard.type('=1+')
    await a.clickCell('B3')
    await until(() => editor(a).inputValue(), '=1+B3')
    await menu(b, 'A2', 'Insert 1 row above')
    await until(() => editor(a).inputValue(), '=1+B4')
    // (the picking goes on where the cell now is)
    await a.page.keyboard.press('ArrowDown')
    await until(() => editor(a).inputValue(), '=1+B5')
    await a.page.keyboard.press('Escape')

    const name = a.page.locator('.de-fx-ref input')
    await name.click()
    await name.fill('C5')
    await menu(b, 'A1', 'Insert 1 row above')
    await until(() => name.inputValue(), 'C6')
    await a.page.keyboard.press('Escape')

    await a.clickCell('A1')
    await a.page.keyboard.press('ControlOrMeta+k')
    const link = a.page.locator('.de-dialog input').first()
    await link.fill('#Sheet1!B4')
    await menu(b, 'A1', 'Insert 1 row above')
    await until(() => link.inputValue(), '#Sheet1!B5')
    await a.page.keyboard.press('Escape')

    await a.clickCell('D1')
    await a.btn('Data validation').click()
    await a.page.getByRole('radio', { name: 'Values held by cells' }).check()
    const range = a.page.getByRole('textbox', { name: 'Values held by cells' })
    await range.fill('=$A$4:$A$6')
    await menu(b, 'A1', 'Insert 1 row above')
    await until(() => range.inputValue(), '=$A$5:$A$7')
    await a.page.keyboard.press('Escape')
    expect(a.errors).toEqual([])
  })
})

describe('a formula typed without "=" follows too', () => {
  test('"+C2" reads the cell it read when a row is inserted above', async () => {
    const id = await room()
    const a = (await join(id, 'Ann')).v
    const b = (await join(id, 'Bob')).v
    await a.clickCell('E3')
    await a.page.keyboard.type('+C2&"x"')
    await menu(b, 'A1', 'Insert 1 row above')
    await until(() => editor(a).inputValue(), '+C3&"x"')
    await a.page.keyboard.press('Enter')
    for (const v of [a, b]) await until(() => v.formula('E4'), '=+C3&"x"')
  })
})

describe('what waits for the hub says so (#1253)', () => {
  test('offline, rows are not inserted, and Undo of rows is not taken back: both said', async () => {
    const id = await room()
    const { v, cut } = await join(id, 'Ann')
    await menu(v, 'A1', 'Insert 1 row above')
    await v.waitShown('A2', 'a1')
    await cut()
    await v.page.locator('.de-collab-offline').waitFor()
    await menu(v, 'A1', 'Insert 1 row above')
    await note(v, 'only while connected')
    await v.clickCell('A3')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(500)
    await v.clickCell('A3')
    await v.page.keyboard.type('typed')
    await v.page.keyboard.press('Enter')
    await v.waitShown('A3', 'typed')
    expect(await saved(v, 'A1', 'A2', 'A3', 'A4')).toEqual(['', 'a1', 'typed', 'a3'])
  })

  test('typed at once behind an inserted row goes to the cell the row left there', async () => {
    const id = await room()
    const { v } = await join(id, 'Ann', 400)
    await menu(v, 'A2', 'Insert 1 row above')
    await v.page.keyboard.type('new')
    await v.page.keyboard.press('Enter')
    await v.waitShown('A2', 'new')
    expect(await saved(v, 'A1', 'A2', 'A3')).toEqual(['a1', 'new', 'a2'])
  })

  test('the connection lost before anybody noticed: what was typed behind the row is said, and entered nowhere', async () => {
    const id = await room()
    const { v, link, cut, heal } = await join(id, 'Ann')
    await v.clickCell('A2')
    link.quiet = true
    await menu(v, 'A2', 'Insert 1 row above')
    await v.page.keyboard.type('lost')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(500)
    await cut()
    await note(v, 'was not entered')
    heal()
    await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
    await v.waitShown('A3', 'a2')
    expect(await saved(v, 'A1', 'A2', 'A3', 'A4')).toEqual(['a1', '', 'a2', 'a3'])
  })
})

describe('what is typed before the cell is known, as others move the cell (#1487)', () => {
  type Held = { hold: boolean; held: (() => void)[] }
  /** a viewer whose worker's answers about a cell are held back on demand (`hold`, until `release`) */
  async function heldIn(id: string) {
    const v = await viewer({ name: 'typing.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true, onSave: true }, { wait: false })
    await v.page.waitForFunction(() => !!window.__setProps)
    await v.page.evaluate(
      (src) =>
        window.__setProps({
          src,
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
      `${HTTP}/rooms/${id}/file?seq=0`,
    )
    await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
    const hold = () => v.page.evaluate(() => void ((window as unknown as { __cell: Held }).__cell.hold = true))
    const release = () =>
      v.page.evaluate(() => {
        const c = (window as unknown as { __cell: Held }).__cell
        c.hold = false
        for (const ok of c.held.splice(0)) ok()
      })
    return { v, hold, release }
  }
  const column = (v: Viewer) => Promise.all(['B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'B7'].map((r) => v.shown(r)))

  for (const [what, left, item, during, after] of [
    ['a row inserted above, the reader still in the cell', false, 'Insert 1 row above', ['b1', '', 'b2', 'b3', 'b4', 'b5', 'b6'], ['b1', '', 'b2', 'b3', 'b4XX', 'b5', 'b6']],
    ['a row inserted above, the cell left with Enter', true, 'Insert 1 row above', ['b1', '', 'b2', 'b3', 'b4', 'b5', 'b6'], ['b1', '', 'b2', 'b3', 'b4XX', 'b5', 'b6']],
    ['its own row deleted, the cell left with Enter', true, /^Delete row/, ['b1', 'b2', 'b3', 'b5', 'b6', '', ''], ['b1', 'b2', 'b3', 'b5', 'b6', '', '']],
  ] as const)
    test(what, async () => {
      const id = await room()
      const { v: a, hold, release } = await heldIn(id)
      const b = (await join(id, 'Bob')).v
      await a.clickCell('C1')
      await hold()
      const at = await a.cellPoint('B4')
      await a.page.mouse.dblclick(at.x, at.y)
      await a.page.keyboard.type('XX')
      if (left) await a.page.keyboard.press('Enter')
      await menu(b, item instanceof RegExp ? 'A4' : 'A2', item)
      await until(() => column(a), during)
      await release()
      if (!left) {
        await until(() => editor(a).inputValue(), 'b4XX')
        await a.page.keyboard.press('Enter')
      }
      for (const v of [a, b]) await until(() => column(v), after)
      expect(a.errors).toEqual([])
    })
})

test('the format somebody else gives the cell shows in what is typed, which stays whole (#1929)', async () => {
  const id = await room()
  const a = (await join(id, 'Ann')).v
  const b = (await join(id, 'Bob')).v
  await a.clickCell('E3')
  await a.page.keyboard.type('longer than its cell')
  const size = b.page.locator('input[aria-label="Font size"]').first()
  await b.clickCell('E3')
  await size.fill('24')
  await size.press('Enter')
  await until(() => editor(a).evaluate((el) => [getComputedStyle(el).fontSize, el.scrollWidth <= el.clientWidth, el.scrollHeight <= el.clientHeight + 1]), ['32px', true, true])
  expect(await editor(a).inputValue()).toBe('longer than its cell')
  await a.page.keyboard.press('Enter')
  for (const v of [a, b]) await v.waitShown('E3', 'longer than its cell')
  expect(a.errors).toEqual([])
})
