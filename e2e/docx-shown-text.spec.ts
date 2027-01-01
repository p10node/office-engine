/** Text of a Word document that is only shown (a table in a cell, a table of contents), selected while the text around it is edited */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const cell = (content: string, width: number) => table([['@']], { widths: [width] }).replace(para('@'), content)
const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const contents = `<w:p>${mark('begin')}<w:r><w:instrText> TOC </w:instrText></w:r>${mark('separate')}<w:r><w:t>entry one</w:t></w:r></w:p><w:p><w:r><w:t>page two</w:t></w:r>${mark('end')}</w:p>`
const BODY = para('first line') + cell(para('above') + cell(para('inside words') + para('second'), 3000) + para('below'), 6000) + contents + para('last line')

async function open() {
  const bytes = Buffer.from(await (await bareDocx(BODY)).arrayBuffer())
  const src = `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${bytes.toString('base64')}`
  const v = await viewer({ src, name: 'case.docx', editable: true, onSave: true, user: 'Me' }, { viewport: { width: 1300, height: 900 } })
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.edit()
  return { v, bytes }
}
const line = (v: Viewer, text: string) => v.page.locator('.de-page-body .de-p', { hasText: text }).last()
/** selects the first word of a line */
const word = async (v: Viewer, text: string) => {
  await line(v, text).dblclick({ position: { x: 12, y: 8 } })
  await v.page.waitForTimeout(60)
}
/** each paragraph: its pieces of text, `*` before one that is bold, `_` before one that looks like a link */
const look = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page-body .de-p')].map((p) =>
      [...p.querySelectorAll<HTMLElement>('[data-o]')]
        .map((s) => ({ text: s.textContent!.replace(/\u200b/g, ''), cs: getComputedStyle(s) }))
        .filter(({ text }) => text)
        .map(({ text, cs }) => `${Number(cs.fontWeight) > 400 ? '*' : ''}${cs.textDecorationLine.includes('underline') ? '_' : ''}${text}`)
        .join('|'),
    ),
  )
const WAS = ['first line', 'above', 'inside words', 'second', 'below', 'entry one', 'page two', 'last line']
const selected = (v: Viewer) => v.page.evaluate(() => getSelection()!.toString())
const clipboard = (v: Viewer) => v.page.evaluate(() => navigator.clipboard.readText())
const compose = async (v: Viewer, text: string) => {
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: text.slice(0, 2), selectionStart: 2, selectionEnd: 2 })
  await cdp.send('Input.insertText', { text })
  await cdp.detach()
}

test('it is copied, and no key goes by what was selected in the text before', async () => {
  const { v, bytes } = await open()
  const keys = ['x', 'v', 'b', 'k', 'Enter', 'Shift+8', 'Alt+1', 'Alt+m'].map((k) => `ControlOrMeta+${k}`)
  const cases: [string, () => Promise<unknown>][] = [
    ...[...keys, 'q', 'Backspace', 'Delete', 'Enter', 'Tab', 'Alt+Shift+ArrowDown'].map((k): [string, () => Promise<unknown>] => [k, () => v.page.keyboard.press(k)]),
    ['an arrow, and a letter', async () => (await v.page.keyboard.press('ArrowRight'), await v.page.keyboard.type('q'))],
    ['an input method', () => compose(v, 'việt')],
  ]
  for (const [name, act] of cases) {
    await word(v, 'first')
    await word(v, 'inside')
    await v.page.evaluate(() => navigator.clipboard.writeText('pasted'))
    await act()
    await v.page.waitForTimeout(100)
    expect([name, await look(v), await clipboard(v)]).toEqual([name, WAS, 'pasted'])
    // no link is asked for, and no comment begun
    expect([name, await v.page.locator('[role=dialog], .de-cm-draft').count()]).toEqual([name, 0])
  }
  for (const text of ['entry', 'inside']) {
    await word(v, 'first')
    await word(v, text)
    await v.page.keyboard.press('ControlOrMeta+c')
    expect(await clipboard(v)).toBe(text)
    for (const key of ['ControlOrMeta+x', 'Delete', 'q']) await v.page.keyboard.press(key)
    await v.page.waitForTimeout(100)
    expect([await look(v), await clipboard(v)]).toEqual([WAS, text])
  }
  // more of it is selected with Shift
  await v.page.keyboard.press('Shift+ArrowRight')
  await v.page.keyboard.press('Shift+ArrowRight')
  expect(await selected(v)).toBe('inside w')
  await v.page.keyboard.press('ControlOrMeta+c')
  expect(await clipboard(v)).toBe('inside w')
  expect(await docxBlocks((await v.save()).bytes)).toEqual(await docxBlocks(new Uint8Array(bytes)))
  expect(v.errors).toEqual([])
})

test('Shift+click selects more of it, not a place in the text', async () => {
  const { v } = await open()
  await word(v, 'first')
  await word(v, 'inside')
  const more = async (text: string, x: number) => {
    await line(v, text).click({ modifiers: ['Shift'], position: { x, y: 8 } })
    await v.page.waitForTimeout(100)
    return (await selected(v)).replace(/\s+/g, ' ')
  }
  // in the same line, in the next one, and less again
  expect(await more('inside', 60)).toMatch(/^inside w/)
  const two = await more('second', 20)
  expect(two).toMatch(/^inside words s/)
  await v.page.keyboard.press('ControlOrMeta+c')
  expect((await clipboard(v)).replace(/\s+/g, ' ')).toBe(two)
  for (const key of ['ControlOrMeta+x', 'Delete', 'q']) await v.page.keyboard.press(key)
  await v.page.waitForTimeout(100)
  expect(await look(v)).toEqual(WAS)
  // on the text around it there is a caret again
  expect(await more('last line', 30)).toBe('')
  await v.page.keyboard.press('End')
  await v.page.keyboard.type('!')
  await v.page.waitForTimeout(100)
  expect(await look(v)).toEqual([...WAS.slice(0, -1), 'last line!'])
  expect(v.errors).toEqual([])
})

test('the menu offers to copy it, and the format painter waits for text that is edited', async () => {
  const { v } = await open()
  const offered = async () => {
    await line(v, 'inside').click({ button: 'right', position: { x: 12, y: 8 } })
    return v.page.locator('[role=menu] [role=menuitem]').evaluateAll((items) => items.filter((e) => !(e as HTMLButtonElement).disabled).map((e) => (e as HTMLElement).innerText.split('\n')[0].trim()))
  }
  await word(v, 'first')
  expect(await offered()).toEqual(['Select all'])
  await v.page.keyboard.press('Escape')
  await word(v, 'first')
  await word(v, 'inside')
  expect(await offered()).toEqual(['Copy', 'Select all'])
  await v.page.getByRole('menuitem', { name: /^Copy/ }).click()
  expect(await clipboard(v)).toBe('inside')
  await word(v, 'first')
  await v.page.keyboard.press('ControlOrMeta+b')
  await word(v, 'inside')
  // the last command again
  await v.page.keyboard.press('F4')
  await v.page.waitForTimeout(100)
  const bold = ['*first| line', ...WAS.slice(1)]
  expect(await look(v)).toEqual(bold)
  await word(v, 'first')
  await v.btn('Paint format').click()
  await word(v, 'inside')
  await v.page.waitForTimeout(100)
  expect(await look(v)).toEqual(bold)
  await word(v, 'last')
  await v.page.waitForTimeout(100)
  expect(await look(v)).toEqual([...bold.slice(0, -1), '*last| line'])
  expect(v.errors).toEqual([])
})

test('the menu opened with the Menu key copies it too, and it stays selected when the keyboard comes back', async () => {
  const { v } = await open()
  const { keyboard } = v.page
  for (const text of ['inside', 'entry']) {
    await word(v, 'first')
    await word(v, text)
    await v.page.evaluate(() => navigator.clipboard.writeText('pasted'))
    await keyboard.press('ContextMenu')
    // (Copy is the first item that is offered)
    await v.page.locator('[role=menu]').waitFor()
    await keyboard.press('Enter')
    await v.page.waitForTimeout(100)
    expect([await clipboard(v), await selected(v)]).toEqual([text, text])
    await keyboard.press('ContextMenu')
    await v.page.locator('[role=menu]').waitFor()
    await keyboard.press('Escape')
    await v.page.waitForTimeout(100)
    expect(await selected(v)).toBe(text)
  }
  // (to the toolbar and back)
  await keyboard.press('Shift+F6')
  await keyboard.press('F6')
  await v.page.waitForTimeout(100)
  expect(await selected(v)).toBe('entry')
  for (const key of ['ControlOrMeta+x', 'Delete', 'q']) await keyboard.press(key)
  await v.page.waitForTimeout(100)
  expect(await look(v)).toEqual(WAS)
  expect(v.errors).toEqual([])
})

test('a click in it ends a selection that goes over it, Select all too', async () => {
  const { v } = await open()
  const over = async () => {
    const [a, z] = [(await line(v, 'first').boundingBox())!, (await line(v, 'last').boundingBox())!]
    await v.page.mouse.move(a.x + 1, a.y + 8)
    await v.page.mouse.down()
    await v.page.mouse.move(z.x + 30, z.y + 8, { steps: 6 })
    await v.page.mouse.up()
  }
  for (const select of [over, () => v.page.keyboard.press('ControlOrMeta+a')]) {
    await line(v, 'below').click()
    await select()
    await v.page.waitForTimeout(100)
    expect(await selected(v)).toContain('inside words')
    await line(v, 'inside').click({ position: { x: 12, y: 8 } })
    await v.page.waitForTimeout(100)
    for (const key of ['ControlOrMeta+x', 'Delete', 'q']) await v.page.keyboard.press(key)
    await v.page.waitForTimeout(100)
    expect([await selected(v), await look(v)]).toEqual(['', WAS])
  }
  expect(v.errors).toEqual([])
})

test('a click in the text, Undo and Find bring the caret back there', async () => {
  const { v } = await open()
  const type = async (s: string) => {
    await v.page.keyboard.type(s)
    await v.page.waitForTimeout(100)
  }
  await word(v, 'inside')
  await line(v, 'last line').click()
  await v.page.keyboard.press('End')
  await type('!')
  expect((await look(v)).at(-1)).toBe('last line!')
  await word(v, 'inside')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(150)
  await type('?')
  expect((await look(v)).at(-1)).toBe('last line?')
  // Find has nothing it could replace there: the text has no selection after it either
  await word(v, 'inside')
  const { keyboard } = v.page
  const found = async (text: string, by: string, all: string) => {
    await keyboard.press('ControlOrMeta+f')
    await v.page.getByLabel('Find', { exact: true }).fill(text)
    if (!(await v.page.getByLabel('Replace with').count())) await v.btn('Replace').click()
    await v.page.getByLabel('Replace with').fill(by)
    await v.page.locator('.de-find').getByText(all, { exact: true }).click()
    await v.page.waitForTimeout(200)
  }
  await found('inside', 'outside', 'All')
  await keyboard.press('Escape')
  await type('q')
  expect(await look(v)).toEqual([...WAS.slice(0, -1), 'last line?'])
  // elsewhere it replaces what it found
  await word(v, 'inside')
  await found('below', 'under', 'Replace')
  expect(await look(v)).toEqual([...WAS.slice(0, 4), 'under', ...WAS.slice(5, -1), 'last line?'])
  expect(v.errors).toEqual([])
})

test('what is selected in the text stays so while a field of the toolbar or a dialog has the keyboard', async () => {
  const { v } = await open()
  await word(v, 'inside')
  await word(v, 'first')
  const size = v.page.locator('input[aria-label^="Font size"]').first()
  await size.fill('30')
  await size.press('Enter')
  await v.page.waitForTimeout(150)
  expect(await line(v, 'first').locator('[data-o]').first().evaluate((e) => [e.textContent, getComputedStyle(e).fontSize])).toEqual(['first', '40px'])
  await word(v, 'last')
  await v.page.keyboard.press('ControlOrMeta+k')
  await v.page.locator('[role=dialog] input').first().fill('https://x.example')
  await v.page.keyboard.press('Enter')
  await v.page.waitForTimeout(200)
  expect(await look(v)).toEqual(['first| line', ...WAS.slice(1, -1), '_last| line'])
  expect(v.errors).toEqual([])
})

test('Enter in the Find bar goes on from a match that is only shown, and leaves the text alone', async () => {
  const { v, bytes } = await open()
  const { keyboard } = v.page
  const at = () => v.page.evaluate(() => [document.querySelector('.de-find-count')?.textContent, document.activeElement?.getAttribute('aria-label')])
  await word(v, 'last')
  await keyboard.press('ControlOrMeta+f')
  // in "first line", in "inside words", in "last line"
  await keyboard.type('in')
  for (const key of ['Enter', 'Shift+Enter'])
    for (const n of key === 'Enter' ? [1, 2, 3, 1, 2] : [1, 3, 2, 1]) {
      await keyboard.press(key)
      await v.page.waitForTimeout(80)
      expect([key, ...(await at()), await look(v)]).toEqual([key, `${n} / 3`, 'Find', WAS])
    }
  expect(await docxBlocks((await v.save()).bytes)).toEqual(await docxBlocks(new Uint8Array(bytes)))
  expect(v.errors).toEqual([])
})

test('Replace, pressed by the keyboard, keeps it when the next match is only shown', async () => {
  const { v } = await open()
  const { keyboard } = v.page
  await keyboard.press('ControlOrMeta+f')
  await keyboard.type('in')
  await v.btn('Replace').click()
  await v.page.getByLabel('Replace with').fill('IN')
  await keyboard.press('Tab')
  const focused = () => v.page.evaluate(() => document.activeElement?.textContent)
  expect(await focused()).toBe('Replace')
  const [first, last] = ['first lINe', 'last lINe']
  for (const [n, text] of [[2, [first, ...WAS.slice(1)]], [3, [first, ...WAS.slice(1)]], [1, [first, ...WAS.slice(1, -1), last]]] as const) {
    await keyboard.press('Enter')
    await v.page.waitForTimeout(150)
    expect([n, await focused(), await look(v)]).toEqual([n, 'Replace', [...text]])
  }
  expect(v.errors).toEqual([])
})
