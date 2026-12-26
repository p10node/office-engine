/** QA round 3, collaboration in the browser: text being typed in a slide while a collaborator changes the slide list */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { book } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 19_000 + Math.floor(Math.random() * 1000)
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

async function room(sample: string) {
  const id = 'qa3-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/${sample}`), headers: { 'X-File-Name': sample } })
  return id
}
const join = (id: string, user: string, name = 'shared.pptx') =>
  viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
const count = (v: Viewer, n: number) => v.page.waitForFunction((k) => new RegExp(`of ${k}$`).test(document.querySelector('.de-bar .de-status')?.textContent ?? ''), n, { timeout: 20_000 })
const slideText = (v: Viewer, n: number) => v.page.evaluate((k) => document.querySelector(`.de-slide-frame[data-slide="${k}"]`)?.textContent ?? '', n)

describe('QA 3: a presentation shared in a room', () => {
  test('a slide added by a collaborator does not end the text being typed: it goes on in its slide, at its new place', async () => {
    const id = await room('sample.pptx')
    const a = await join(id, 'Ann')
    const b = await join(id, 'Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    // Ann types in the third slide
    await a.page.locator('.de-thumb').nth(2).click()
    const third = a.page.locator('.de-slide-frame[data-slide="3"]')
    await third.waitFor()
    await third.locator('[data-sid]').first().click()
    await a.page.locator('.de-txt-edit').waitFor()
    await a.page.keyboard.press('ControlOrMeta+a')
    await a.page.keyboard.type('Ann one')
    await b.page.waitForFunction(() => document.body.innerText.includes('Ann one'), null, { timeout: 20_000 })
    // Bob adds a slide after the first: Ann's slide is the fourth now
    await b.pick('Slide', 'New slide')
    await count(b, 6)
    await count(a, 6)
    await a.page.locator('.de-slide-frame[data-slide="4"] .de-txt-edit').waitFor({ timeout: 20_000 })
    // she types on, without a click
    await a.page.waitForTimeout(300)
    await a.page.keyboard.type(' two')
    await a.page.waitForFunction(() => (document.querySelector('.de-slide-frame[data-slide="4"]')?.textContent ?? '').includes('Ann one two'), null, { timeout: 20_000 })
    await a.page.keyboard.press('Escape')
    // Bob sees her text in the fourth slide; nothing of it went to another slide
    await b.page.locator('.de-thumb').nth(3).click()
    await b.page.waitForFunction(() => (document.querySelector('.de-slide-frame[data-slide="4"]')?.textContent ?? '').includes('Ann one two'), null, { timeout: 20_000 })
    expect(await slideText(b, 3)).not.toContain('two')
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })
})

describe('QA 3: a spreadsheet shared in a room', () => {
  test('a row inserted above by a collaborator: the cell being typed in and the selection go down with their row', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann', 'shared.xlsx')
    const b = await join(id, 'Bob', 'shared.xlsx')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await a.typeCell('J12', 'mark')
    await b.page.waitForFunction(() => document.body.innerText.includes('mark'), null, { timeout: 20_000 })
    // Ann starts typing under her mark, and has not pressed Enter yet
    await a.clickCell('J13')
    await a.page.keyboard.type('typed by Ann')
    // Bob inserts two rows above
    await b.clickCell('A3')
    await b.pick('Insert, delete or hide rows & columns', 'Insert row above')
    await b.clickCell('A3')
    await b.pick('Insert, delete or hide rows & columns', 'Insert row above')
    await a.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].filter((c) => (c as HTMLElement).innerText === 'mark').length === 1, null, { timeout: 20_000 })
    await a.page.waitForTimeout(500)
    expect(await a.shown('J14')).toBe('mark')
    await a.page.keyboard.press('Enter')
    await a.page.waitForTimeout(400)
    // her text is under her mark, two rows down; the place she began typing at holds nothing of it
    expect(await a.shown('J15')).toBe('typed by Ann')
    expect(await a.shown('J13')).toBe('')
    await b.page.waitForFunction(() => document.body.innerText.includes('typed by Ann'), null, { timeout: 20_000 })
    expect(await b.shown('J15')).toBe('typed by Ann')
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })
})

describe('QA 3: the sheet list changed by a collaborator (#429)', () => {
  const tabs = (v: Viewer) => v.page.locator('.de-tab[role=tab]').allInnerTexts()
  const current = (v: Viewer) => v.page.locator('.de-tab[role=tab][aria-selected=true]').innerText()
  const tab = (v: Viewer, name: string) => v.page.locator('.de-tab[role=tab]', { hasText: new RegExp(`^${name.replace(/[()]/g, '\\$&')}$`) })
  const menu = async (v: Viewer, name: string, item: string) => {
    await tab(v, name).click({ button: 'right' })
    await v.page.locator('.de-ctx [role=menuitem]', { hasText: item }).click()
  }
  const confirmDelete = (v: Viewer) => v.page.locator('[role=alertdialog] button', { hasText: 'Delete' }).click()
  const listed = (v: Viewer, names: string[]) =>
    v.page.waitForFunction((want) => [...document.querySelectorAll('.de-tab[role=tab]')].map((t) => (t as HTMLElement).innerText.trim()).join() === want, names.join(), { timeout: 20_000 })
  const TYPED = 'typed by Bob'

  /** Ann and Bob in one workbook (Sales, Notes, Data); Bob is typing in Notes!B5 and has not pressed Enter */
  async function typing() {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann', 'shared.xlsx')
    const b = await join(id, 'Bob', 'shared.xlsx')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await tab(b, 'Notes').click()
    await b.page.waitForTimeout(400)
    await b.clickCell('B5')
    await b.page.keyboard.type(TYPED)
    return { a, b }
  }

  /** the sheets of `v` whose B5 holds what Bob typed */
  async function holding(v: Viewer) {
    const out: string[] = []
    for (const name of await tabs(v)) {
      await tab(v, name).click()
      await v.page.waitForTimeout(500)
      if ((await v.shown('B5')) === TYPED) out.push(name)
    }
    return out
  }

  const CASES: [string, (a: Viewer) => Promise<unknown>, string[]][] = [
    ['adds a sheet', (a) => a.page.locator('.de-tab-add').click(), ['Sales', 'Sheet4', 'Notes', 'Data']],
    ['duplicates the first sheet', (a) => menu(a, 'Sales', 'Duplicate'), ['Sales', 'Sales (2)', 'Notes', 'Data']],
    ['moves the first sheet to the right', (a) => menu(a, 'Sales', 'Move right'), ['Notes', 'Sales', 'Data']],
    ['deletes the first sheet', async (a) => (await menu(a, 'Sales', 'Delete sheet'), await confirmDelete(a)), ['Notes', 'Data']],
  ]
  for (const [what, act, names] of CASES) {
    test(`Ann ${what}: Bob stays on his sheet, and what he is typing goes into it`, async () => {
      const { a, b } = await typing()
      await act(a)
      await listed(b, names)
      expect(await current(b)).toBe('Notes')
      await b.page.keyboard.press('Enter')
      await a.page.waitForTimeout(800)
      expect(await current(b)).toBe('Notes')
      expect(await b.shown('B5')).toBe(TYPED)
      expect(await holding(b)).toEqual(['Notes'])
      expect(await holding(a)).toEqual(['Notes'])
      expect(a.errors).toEqual([])
      expect(b.errors).toEqual([])
    })
  }

  test('Ann moves the sheet Bob is on: its selection and scroll position go with it', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann', 'shared.xlsx')
    const b = await join(id, 'Bob', 'shared.xlsx')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const at = () => b.page.evaluate(() => ({ ref: document.querySelector('.de-fx-ref')!.textContent, top: document.querySelector('.de-grid')!.scrollTop }))
    await b.clickCell('C3')
    await b.page.locator('.de-grid').evaluate((el) => (el.scrollTop = 100))
    await b.page.waitForTimeout(200)
    await menu(a, 'Sales', 'Move right')
    await listed(b, ['Notes', 'Sales', 'Data'])
    await b.page.waitForTimeout(500)
    expect(await current(b)).toBe('Sales')
    expect(await at()).toEqual({ ref: 'C3', top: 100 })
    await tab(b, 'Notes').click()
    await b.page.waitForTimeout(400)
    expect(await at()).toEqual({ ref: 'A1', top: 0 })
    expect(b.errors).toEqual([])
  })

  test('Ann deletes the sheet Bob is typing in: his text goes into no other sheet, and he is told', async () => {
    const { a, b } = await typing()
    await menu(a, 'Notes', 'Delete sheet')
    await confirmDelete(a)
    await listed(b, ['Sales', 'Data'])
    await b.page.getByText(`was deleted by someone else. Not entered: ${TYPED}`).waitFor({ timeout: 5000 })
    expect(await current(b)).toBe('Sales')
    await b.page.keyboard.press('Enter')
    await a.page.waitForTimeout(800)
    expect(await holding(b)).toEqual([])
    expect(await holding(a)).toEqual([])
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })

  test('the question about deleting a sheet stays about that sheet when a collaborator moves it', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann', 'shared.xlsx')
    const b = await join(id, 'Bob', 'shared.xlsx')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await menu(a, 'Sales', 'Delete sheet')
    await menu(b, 'Sales', 'Move right')
    await listed(a, ['Notes', 'Sales', 'Data'])
    await confirmDelete(a)
    await listed(b, ['Notes', 'Data'])
    await listed(a, ['Notes', 'Data'])
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })

  test('undo after a sheet was added leaves the reader on the sheet the edit was made in', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann', 'shared.xlsx')
    await a.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await a.page.locator('.de-tab-add').click()
    await listed(a, ['Sales', 'Sheet4', 'Notes', 'Data'])
    await tab(a, 'Notes').click()
    await a.page.waitForTimeout(400)
    await a.typeCell('B5', 'to undo')
    for (let i = 0; i < 2; i++) await a.page.keyboard.press('ControlOrMeta+z')
    await a.page.waitForTimeout(800)
    // (adding the sheet is no step of the history: it stays)
    expect(await tabs(a)).toEqual(['Sales', 'Sheet4', 'Notes', 'Data'])
    expect(await current(a)).toBe('Notes')
    expect(await a.shown('B5')).toBe('')
    expect(a.errors).toEqual([])
  })

  /** two in a room with a sheet of wrapped rows, Ann scrolled down it; `setup`: run on her page before it loads */
  async function wrappedRoom(setup?: (v: Viewer) => Promise<unknown>) {
    const styles =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf><alignment wrapText="1"/></xf></cellXfs></styleSheet>'
    const data = Array.from({ length: 200 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="1" t="inlineStr"><is><t>n${i + 1} a text long enough to take several lines of its column</t></is></c></row>`).join('')
    const id = 'qa3-' + Math.random().toString(36).slice(2, 8)
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await (await book({ sheets: [{ name: 'W', rows: data }], styles })).arrayBuffer(), headers: { 'X-File-Name': 'wrapped.xlsx' } })
    const a = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'wrapped.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true }, { setup })
    const b = await join(id, 'Bob', 'wrapped.xlsx')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const g = (await a.page.locator('.de-grid').boundingBox())!
    await a.page.mouse.move(g.x + 300, g.y + 300)
    for (let i = 0; i < 15; i++) {
      await a.page.mouse.wheel(0, 300)
      await a.page.waitForTimeout(80)
    }
    await a.page.waitForTimeout(800)
    /** the first cell that starts in view, and where */
    const top = () =>
      a.page.evaluate(() => {
        const g = document.querySelector('.de-grid')!.getBoundingClientRect()
        const cells = [...document.querySelectorAll<HTMLElement>('.de-cell')].map((e) => ({ t: e.textContent!.split(' ')[0], y: Math.round(e.getBoundingClientRect().top - g.top) }))
        return cells.filter((c) => c.y > 30).sort((x, y) => x.y - y.y)[0]
      })
    return { a, b, top }
  }
  /** Bob inserts a row above all that Ann sees */
  const insert = async (b: Viewer) => {
    await b.clickCell('A3')
    await b.pick('Insert, delete or hide rows & columns', 'Insert row above')
  }

  test('rows fitted to wrapped text: a row a collaborator inserts above the view does not move what is read (#178)', async () => {
    const { a, b, top } = await wrappedRoom()
    const before = await top()
    await insert(b)
    await a.page.waitForTimeout(1500)
    expect(await top()).toEqual(before)
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })

  test('a second row inserted before the rows of the first are read does not move it either (#178)', async () => {
    type Held = { __hold?: boolean; __held: (() => void)[] }
    const { a, b, top } = await wrappedRoom((v) =>
      v.page.addInitScript(() => {
        // Ann's requests for rows are kept back on demand
        const w = window as unknown as Held
        w.__held = []
        const post = Worker.prototype.postMessage
        Worker.prototype.postMessage = function (this: Worker, message: { method?: string }, ...rest: unknown[]) {
          const send = () => (post as (...x: unknown[]) => void).call(this, message, ...rest)
          if (w.__hold && message?.method === 'xlsx.block') w.__held.push(send)
          else send()
        } as typeof post
      }),
    )
    const before = await top()
    await a.page.evaluate(() => ((window as unknown as Held).__hold = true))
    await insert(b)
    await a.page.waitForTimeout(1000)
    await insert(b)
    await a.page.waitForTimeout(1000)
    expect(await a.page.evaluate(() => (window as unknown as Held).__held.length)).toBeGreaterThan(0)
    await a.page.evaluate(() => {
      const w = window as unknown as Held
      w.__hold = false
      for (const send of w.__held.splice(0)) send()
    })
    await a.page.waitForTimeout(1500)
    expect(await top()).toEqual(before)
    expect(a.errors).toEqual([])
  })
})
