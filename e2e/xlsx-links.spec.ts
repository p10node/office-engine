import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** a workbook with an address typed in a cell, links of the file (to a page, to a place) and a plain cell */
async function open(editable = true) {
  const blob = await book({
    sheets: [
      {
        name: 'Links',
        rows: rows([['https://site.test/page'], ['Search'], ['To C5'], ['plain'], ['mail ann@mail.test or see www.site.test/x.']]),
        tail: `<hyperlinks><hyperlink ref="A2" r:id="rId1" tooltip="Find it"/><hyperlink ref="A3" location="'Other Sheet'!C5"/></hyperlinks>`,
      },
      { name: 'Other Sheet', rows: rows([[1]]) },
    ],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://search.test/?q=1" TargetMode="External"/></Relationships>`,
    },
  })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'links.xlsx', editable },
    {
      setup: async (v) => {
        await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
        // (no page of the tests is on the network)
        await v.ctx.route(/\.test\//, (r) => r.fulfill({ body: 'ok', contentType: 'text/plain' }))
      },
    },
  )
  return v
}

const card = (v: Viewer) => v.page.locator('.de-linkcard')

/** selects a cell: the card of the one selected, over the cells under it, is put away first (Escape) */
async function select(v: Viewer, ref: string) {
  if (await card(v).count()) {
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
  }
  await v.clickCell(ref)
}

/** the card of the selected cell, once its links are in */
async function cardOf(v: Viewer, ref: string) {
  await select(v, ref)
  await card(v).waitFor({ timeout: 5000 })
  return card(v)
}

describe('xlsx: links of cells', () => {
  test('an address typed in a cell is a link: underlined, in the color of links, only where it is', async () => {
    const v = await open()
    const look = await v.page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>('.de-xlink')].map((x) => ({ t: x.textContent, deco: getComputedStyle(x).textDecorationLine, color: getComputedStyle(x).color })),
    )
    expect(look).toEqual([
      { t: 'https://site.test/page', deco: 'underline', color: 'rgb(17, 85, 204)' },
      { t: 'ann@mail.test', deco: 'underline', color: 'rgb(17, 85, 204)' },
      { t: 'www.site.test/x', deco: 'underline', color: 'rgb(17, 85, 204)' },
    ])
    // the rest of the text is as it was
    expect(await v.shown('A5')).toBe('mail ann@mail.test or see www.site.test/x.')
    expect(v.errors).toEqual([])
  })

  test('selecting a cell with a link shows a card under it; it opens the page in a new tab, the selection stays', async () => {
    const v = await open()
    const c = await cardOf(v, 'A1')
    const cell = await v.cellPoint('A1')
    const box = (await c.boundingBox())!
    expect(box.y).toBeGreaterThan(cell.y)
    const a = c.locator('a')
    expect(await a.getAttribute('href')).toBe('https://site.test/page')
    expect(await a.getAttribute('target')).toBe('_blank')
    expect(await a.getAttribute('rel')).toContain('noopener')
    const [tab] = await Promise.all([v.ctx.waitForEvent('page'), a.click()])
    await tab.waitForLoadState()
    expect(tab.url()).toBe('https://site.test/page')
    await tab.close()
    expect(await v.page.locator('.de-fx-ref').textContent()).toBe('A1')
    // it is over the cells under the one selected: a click there is not one on them
    await v.clickCell('A3')
    expect(await v.page.locator('.de-fx-ref').textContent()).toBe('A1')
    // the keyboard moves the selection, and the card with it: none on a cell without a link
    await v.page.keyboard.press('ArrowDown')
    await v.page.waitForFunction(() => document.querySelector('.de-linkcard a')?.getAttribute('href') === 'https://search.test/?q=1')
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ArrowDown')
    await card(v).waitFor({ state: 'detached' })
    // Escape puts it away, until another cell is selected
    await cardOf(v, 'A1')
    await v.page.keyboard.press('Escape')
    await card(v).waitFor({ state: 'detached' })
    await v.clickCell('A2')
    await card(v).waitFor()
    expect(await v.page.locator('.de-fx-ref').textContent()).toBe('A2')
    expect(v.errors).toEqual([])
  })

  test('a link of the file: its hint, copied; one to a place in the workbook goes there', async () => {
    const v = await open()
    const c = await cardOf(v, 'A2')
    expect(await c.locator('a').getAttribute('href')).toBe('https://search.test/?q=1')
    expect(await c.locator('.de-linkcard-hint').textContent()).toBe('Find it')
    // (the file's link is not the cell's text: it is not edited with it)
    expect(await c.locator('button[title="Edit link"]').count()).toBe(0)
    await c.locator('button[title="Copy link"]').click()
    await v.page.getByText('Link copied').waitFor()
    expect(await v.page.evaluate(() => navigator.clipboard.readText())).toBe('https://search.test/?q=1')
    const to = await cardOf(v, 'A3')
    await to.locator('.de-linkcard-goto').click()
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'C5')
    expect(await v.page.locator('[role=tab][aria-selected=true]').textContent()).toBe('Other Sheet')
    expect(v.errors).toEqual([])
  })

  test('the link of a text is edited with the cell; a view that cannot edit shows the card without it', async () => {
    const v = await open()
    const c = await cardOf(v, 'A1')
    await c.locator('button[title="Edit link"]').click()
    await v.page.locator('textarea.de-cell-edit').waitFor()
    expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('https://site.test/page')
    expect(await card(v).count()).toBe(0)
    await v.page.keyboard.press('Escape')
    const ro = await open(false)
    const rc = await cardOf(ro, 'A1')
    expect(await rc.locator('button[title="Edit link"]').count()).toBe(0)
    expect(await rc.locator('button[title="Copy link"]').count()).toBe(1)
    expect(ro.errors).toEqual([])
  })

  test('the card follows an address as the browser takes it: a space before it does not open it in this tab, an entity makes no scheme', async () => {
    const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="${REL}/hyperlink" Target="${target}" TargetMode="External"/>`
    const blob = await book({
      sheets: [{ name: 'Links', rows: rows([['spaced'], ['entity'], ['tab']]), tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId2"/><hyperlink ref="A3" r:id="rId3"/></hyperlinks>' }],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels':
          `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          rel('rId1', '  https://site.test/away') + rel('rId2', 'mailto&amp;colon;/../../../logout?all=1') + rel('rId3', 'https:&amp;tab;//../../logout') + '</Relationships>',
      },
    })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'links.xlsx' })
    const anchors = async (ref: string) =>
      (await cardOf(v, ref)).locator('a').evaluateAll((list) => list.map((a) => [a.getAttribute('href'), a.getAttribute('target')]))
    // the address without the spaces, so that it is known for a web address and opens in a tab of its own
    expect(await anchors('A1')).toEqual([['https://site.test/away', '_blank']])
    // (to a browser these two are paths of the page the viewer is on)
    expect(await anchors('A2')).toEqual([])
    expect(await anchors('A3')).toEqual([])
    expect(await (await cardOf(v, 'A2')).innerText()).toContain('logout')
    expect(v.errors).toEqual([])
  })
})
