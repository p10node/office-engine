/** A README with HTML in it: shown as GitHub shows it, and what is not edited is saved as it was (#173) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { fromB64, PNG, useBrowser, viewer, type Viewer } from './harness'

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

const badge = (label: string, color: string) =>
  `data:image/svg+xml;base64,${Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="20"><rect width="96" height="20" rx="3" fill="${color}"/><text x="48" y="14" font-size="12" fill="#fff" text-anchor="middle">${label}</text></svg>`).toString('base64')}`

const README = `<div align="center">

<img src="data:image/png;base64,${Buffer.from(PNG).toString('base64')}" width="64" height="64" alt="logo">

# Paperkite

[![build](${badge('build passing', '#2da44e')})](https://example.com/build) [![license](${badge('license MIT', '#0969da')})](https://example.com/license)

A small tool that folds *paper* kites.

</div>

## Sizes

| Kite | Wings<br>(cm) | Keys |
|------|:---:|------|
| red | 30<br/>40 | <kbd>Ctrl</kbd>+<kbd>K</kbd> folds |
| blue | 50 | <b>stout</b> and <u>lined</u> |

<!-- a note for the authors -->

<details>
<summary>How to fly</summary>

Run with the wind.<br>Then let go.

</details>

<hr>

<table>
  <tr><th>Part</th><th>Count</th></tr>
  <tr><td>spar</td><td>2</td></tr>
</table>

The end <!-- not shown --> of it.
`

const open = async () => {
  const v = await viewer({ src: `data:text/markdown;base64,${Buffer.from(README).toString('base64')}`, name: 'README.md', editable: true, onSave: true })
  await v.page.setViewportSize({ width: 1280, height: 1600 })
  await v.page.locator('.de-page-inner', { hasText: 'Paperkite' }).first().waitFor()
  return v
}
const saved = async (v: Viewer) => new TextDecoder().decode((await v.save()).bytes)
const undoAll = async (v: Viewer) => {
  for (let i = 0; i < 40 && (await v.btn('Undo').isEnabled()); i++) await v.btn('Undo').click()
  await v.page.waitForTimeout(200)
}
const shot = async (v: Viewer, name: string) => {
  if (process.env.SHOTS) await v.page.screenshot({ path: `${process.env.SHOTS}/markdown-html-${name}.png` })
}

test('shown: the head centered, no tag or comment in the text; saved as it was', async () => {
  const v = await open()
  await shot(v, 'shown')
  const text = await v.pagesText()
  for (const s of ['<', 'a note for', 'not shown']) expect(text).not.toContain(s)
  // how far the middle of a line of text is from the middle of the page's text
  const off = (needle: string) =>
    v.page.evaluate((t) => {
      const page = document.querySelector('.de-page-inner')!
      const walk = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode())
        if (n.textContent!.includes(t)) {
          let block = n.parentElement!
          while (getComputedStyle(block).display.startsWith('inline')) block = block.parentElement!
          const r = document.createRange()
          r.selectNodeContents(block)
          const a = r.getBoundingClientRect()
          const b = block.getBoundingClientRect()
          return Math.abs((a.left + a.right) / 2 - (b.left + b.right) / 2)
        }
      return NaN
    }, needle)
  expect(await off('Paperkite')).toBeLessThan(3)
  expect(await off('A small tool')).toBeLessThan(3)
  expect(await off('Sizes')).toBeGreaterThan(50)
  expect(await saved(v)).toBe(README)
  expect(v.errors).toEqual([])
})

test('a cell with <br>: typed beside it, Backspace over it, all undone', async () => {
  const v = await open()
  await v.selectText('30', 'end')
  await v.page.keyboard.type('1')
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toBe(README.replace('30<br/>40', '301<br/>40'))
  await v.selectText('40', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toBe(README.replace('30<br/>40', '30140'))
  await undoAll(v)
  expect(await saved(v)).toBe(README)
  expect(v.errors).toEqual([])
})

test('Bold off and on again on <b>, underline off on <u>, all undone', async () => {
  const v = await open()
  await v.selectText('stout')
  await v.btn('Bold').click()
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toBe(README.replace('<b>stout</b>', 'stout'))
  await v.btn('Bold').click()
  await v.page.waitForTimeout(200)
  // bold put back by hand is written as Markdown writes it, or with the tags the file had
  expect([README, README.replace('<b>stout</b>', '**stout**')]).toContain(await saved(v))
  await v.selectText('lined')
  await v.btn('Underline').click()
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toContain(' and lined |')
  await undoAll(v)
  expect(await saved(v)).toBe(README)
  expect(v.errors).toEqual([])
})

test('typed in <details> and in the HTML table: only those words change', async () => {
  const v = await open()
  await v.selectText('Then let go', 'end')
  await v.page.keyboard.type(' gently')
  await v.selectText('spar', 'end')
  await v.page.keyboard.type('s')
  await v.page.waitForTimeout(200)
  await shot(v, 'edited')
  expect(await saved(v)).toBe(README.replace('let go', 'let go gently').replace('<td>spar</td>', '<td>spars</td>'))
  expect(v.errors).toEqual([])
})

const COLUMNS = `# Kites

<table>
<tr>
<td width="50%" valign="top">

### Red

Folds in **one** minute.

- light
- small

</td>
<td width="50%" valign="top">

### Blue

\`\`\`js
fold(2)
\`\`\`

</td>
</tr>
</table>

The end.
`

test('a table with Markdown in its cells: the cells side by side, edited, found in the outline; only those lines change', async () => {
  const v = await viewer({ src: `data:text/markdown;base64,${Buffer.from(COLUMNS).toString('base64')}`, name: 'README.md', editable: true, onSave: true })
  await v.page.locator('.de-page-inner', { hasText: 'Kites' }).first().waitFor()
  await shot(v, 'columns')
  const box = async (text: string) => (await v.page.locator('.de-page-inner td [data-pa]', { hasText: text }).first().boundingBox())!
  const [red, blue, code] = [await box('Red'), await box('Blue'), await box('fold(2)')]
  expect(Math.abs(red.y - blue.y)).toBeLessThan(2)
  expect(blue.x).toBeGreaterThan(red.x + red.width)
  expect(code.y).toBeGreaterThan(blue.y)
  expect(await saved(v)).toBe(COLUMNS)

  await v.btn('Document outline').click()
  const items = v.page.locator('.de-outline-item')
  await v.selectText('one', 'end')
  await v.page.keyboard.type('and a half')
  await v.selectText('small', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('quiet')
  await v.selectText('fold', 'end')
  await v.page.keyboard.press('End')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('fly()')
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toBe(COLUMNS.replace('**one**', '**oneand a half**').replace('- small', '- small\n- quiet').replace('fold(2)', 'fold(2)\nfly()'))

  expect(await items.allTextContents()).toEqual(['Kites', 'Red', 'Blue'])
  await items.nth(2).click()
  await v.page.waitForFunction(() => getSelection()?.anchorNode?.parentElement?.closest('[data-pa]')?.textContent === 'Blue')
  expect(await v.page.locator('.de-outline-item.on').allTextContents()).toEqual(['Blue'])
  await v.page.keyboard.type('Dark ')
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toContain('\n### Dark Blue\n')
  await undoAll(v)
  expect(await saved(v)).toBe(COLUMNS)
  expect(v.errors).toEqual([])
})

test('the outline goes to a heading far down a long table, which is pages away', async () => {
  const row = (n: number) => `<tr>\n<td>\n\n## Kite ${n}\n\n</td>\n<td>\n\n- light\n- **small**\n\n</td>\n</tr>\n`
  const md = `[to 90](#kite-90)\n\n<table>\n${Array.from({ length: 120 }, (_, k) => row(k + 1)).join('')}</table>\n`
  const v = await viewer({ src: `data:text/markdown;base64,${Buffer.from(md).toString('base64')}`, name: 'README.md', editable: true, onSave: true })
  await v.page.locator('.de-page-inner', { hasText: 'Kite 1' }).first().waitFor()
  await v.btn('Document outline').click()
  const there = (name: string) =>
    v.page.waitForFunction((name) => {
      const p = getSelection()?.anchorNode?.parentElement?.closest('[data-pa]')
      const [at, box] = [p?.getBoundingClientRect(), document.querySelector('.de-scroll')?.getBoundingClientRect()]
      return p?.textContent === name && at && box && at.top >= box.top && at.bottom <= box.bottom
    }, name)
  for (const n of [110, 3, 64]) {
    await v.page.locator('.de-outline-item', { hasText: new RegExp(`^Kite ${n}$`) }).click()
    await there(`Kite ${n}`)
    await v.page.locator('.de-outline-item.on', { hasText: new RegExp(`^Kite ${n}$`) }).waitFor()
  }
  await v.page.keyboard.type('Old ')
  await v.page.waitForTimeout(200)
  expect(await saved(v)).toBe(md.replace('## Kite 64\n', '## Old Kite 64\n'))
  expect(v.errors).toEqual([])

  // and a link does, in a file that is only read
  const r = await viewer({ src: `data:text/markdown;base64,${Buffer.from(md).toString('base64')}`, name: 'README.md' })
  await r.page.locator('a[data-anchor="kite-90"]').click()
  await r.page.waitForFunction(() => [...document.querySelectorAll('[data-pa]')].some((p) => p.textContent === 'Kite 90' && p.getBoundingClientRect().top > 0 && p.getBoundingClientRect().bottom < innerHeight))
  expect(r.errors).toEqual([])
})

test('two editors of one room: a cell of the HTML table and a paragraph with a comment', async () => {
  const id = 'e2e-mdhtml' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: README, headers: { 'X-File-Name': 'a.md' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'a.md', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true, controller: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 10_000 })
    return v
  }
  const a = await join('Ann')
  const b = await join('Bob')
  for (const v of [a, b]) await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('of it'))
  await a.selectText('spar', 'end')
  await a.page.keyboard.type('s')
  // (a caret set while a peer's edit is still on its way can end at the start of the document, in any Markdown file)
  await b.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('spars'))
  await b.page.waitForTimeout(500)
  await b.selectText('f it.', 'end')
  await b.page.keyboard.type(' All.')
  for (const v of [a, b]) await v.page.waitForFunction(() => /spars[\s\S]*of it\. All/.test(document.querySelector('.de-pages')?.textContent ?? ''))
  await a.page.waitForTimeout(300)
  const text = (v: Viewer) => v.pagesText()
  expect(await text(a)).toBe(await text(b))
  const save = async (v: Viewer) => {
    await v.page.evaluate(() => window.__ctl.save())
    return new TextDecoder().decode(fromB64((await v.waitEvent('save')).b64 as string))
  }
  const want = README.replace('<td>spar</td>', '<td>spars</td>').replace('of it.', 'of it. All.')
  expect([await save(a), await save(b)]).toEqual([want, want])
  expect([...a.errors, ...b.errors]).toEqual([])
}, 60_000)
