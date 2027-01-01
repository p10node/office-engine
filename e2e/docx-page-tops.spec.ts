/**
 * What stands at the top of a page while it is edited: the space above a paragraph (#1543), the empty paragraph that ends
 * a section (#1541), the mark behind a column break (#1731), a break in a table cell (#1735). After each edit the pages
 * are those of the saved file opened again.
 */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { testTime, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const sect = (kind: string, more = '') => `<w:type w:val="${kind}"/><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>${more}`
const ends = (kind: string, more = '') => `<w:p><w:pPr><w:sectPr>${sect(kind, more)}</w:sectPr></w:pPr></w:p>`
const settings = '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
const S = '<w:spacing w:before="480"/>'
const r = (x: string) => `<w:r>${x}</w:r>`
const fill = (n: number, c = 'f') => Array.from({ length: n }, (_, i) => para(`${c}${i}`)).join('')

const show = async (bytes: Uint8Array | ArrayBuffer) => {
  const v = await viewer({ onSave: true, editable: true }, { wait: false, viewport: { width: 1000, height: 1400 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 1 }), Buffer.from(bytes as Uint8Array).toString('base64'))
  await v.ready('docx')
  await v.page.locator('.de-page .de-p').first().waitFor()
  await v.page.waitForTimeout(300)
  return v
}
/** each page as its paragraphs with text: how far below the top of the page's text (pt), the text */
const pages = async (v: Viewer) =>
  (
    await v.page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>('.de-page')].map((page) => {
        const p = page.getBoundingClientRect()
        const k = 300 / p.width
        return [...page.querySelectorAll<HTMLElement>('.de-p')].flatMap((e) => {
          const text = e.innerText.replace(/[\n\u200b]/g, '')
          const range = document.createRange()
          range.selectNodeContents(e)
          return text ? [`${Math.round((range.getBoundingClientRect().top - p.top) * k - 36)}:${text}`] : []
        })
      }),
    )
  ).map((x) => x.join(' '))
/** the same without the filling, after checking that the saved file opened again has the same pages */
const settled = async (v: Viewer) => {
  await v.page.waitForTimeout(400)
  const now = await pages(v)
  const again = await show(new Uint8Array((await v.save()).bytes))
  const then = await pages(again)
  await again.ctx.close()
  const near = (a: string, b: string) => a.split(' ').every((x, i) => x.split(':')[1] === b.split(' ')[i]?.split(':')[1] && Math.abs(parseInt(x) - parseInt(b.split(' ')[i])) <= 1)
  expect({ now, near: now.length === then.length && now.every((x, i) => near(x, then[i])), then }).toMatchObject({ near: true })
  return now.map((x) => x.split(' ').filter((w) => !/^\d+:f/.test(w)).join(' '))
}
const xml = async (v: Viewer) => new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')
const press = async (v: Viewer, ...keys: string[]) => {
  for (const k of keys) await v.page.keyboard.press(k)
}

test('the first paragraph of a page has no space above it, while text before and in it changes (#1543)', async () => {
  const v = await show(await (await bareDocx(fill(17) + para('top', S) + para('next', S), { sectPr: sect('nextPage'), settings })).arrayBuffer())
  const at = await settled(v)
  expect(at[1]).toMatch(/^0:top \d+:next$/)
  const [, , next] = at[1].match(/(\d+):top (\d+):next/)!
  // a line more before it: it stays the first
  await v.selectText('top', 'start')
  await press(v, 'Enter')
  // (the empty paragraph is the first now, with no space above; the text has it)
  const split = await settled(v)
  expect(parseInt(split[1])).toBeGreaterThan(20)
  await press(v, 'Backspace')
  expect(await settled(v)).toEqual(at)
  await press(v, 'ControlOrMeta+z', 'ControlOrMeta+z')
  expect(await settled(v)).toEqual(at)
  // text taken away before it: it goes back in the page, with its space
  await v.selectText('f13', 'start')
  await press(v, 'Shift+ArrowDown', 'Shift+ArrowDown', 'Shift+ArrowDown', 'Delete')
  const back = await settled(v)
  expect(back[0]).toMatch(/top/)
  await press(v, 'ControlOrMeta+z')
  expect(await settled(v)).toEqual(at)
  await v.selectText('top', 'end')
  await v.page.keyboard.type('per')
  expect((await settled(v))[1]).toBe(`0:topper ${next}:next`)
  expect(v.errors).toEqual([])
}, testTime(90_000))

test('the caret goes into the empty paragraph that ends a section, and text typed there has a line (#1541)', async () => {
  for (const kind of ['nextPage', 'continuous']) {
    const v = await show(await (await bareDocx(para('one') + ends(kind) + para('two'), { sectPr: sect(kind), settings })).arrayBuffer())
    const was = await settled(v)
    expect(was).toEqual(kind === 'nextPage' ? ['0:one', '0:two'] : [expect.stringMatching(/^0:one 1[2-6]:two$/)])
    await v.selectText('one', 'end')
    await press(v, 'ArrowRight')
    await v.page.keyboard.type('new')
    const typed = await settled(v)
    expect(typed.join('|')).toMatch(kind === 'nextPage' ? /^0:one 1[2-6]:new\|0:two$/ : /^0:one 1[2-6]:new 2[4-9]:two$/)
    expect(await xml(v)).toMatch(/<w:sectPr>(?:(?!<\/w:p>).)*<\/w:pPr><w:r>(?:(?!<\/w:p>).)*new/)
    await press(v, 'Backspace', 'Backspace', 'Backspace')
    expect(await settled(v)).toEqual(was)
    await press(v, 'ControlOrMeta+z')
    await press(v, 'ControlOrMeta+Shift+z')
    expect(await settled(v)).toEqual(was)
    // Enter there: the paragraph before the one with the break is an empty line as any other
    await press(v, 'Enter')
    const line = await settled(v)
    expect(line.length).toBe(was.length)
    if (kind === 'continuous') expect(line[0]).toMatch(/^0:one 2[4-9]:two$/)
    await press(v, 'ControlOrMeta+z')
    expect(await settled(v)).toEqual(was)
    // a click below the last line of the page writes after the text, and takes nothing away
    const page = (await v.page.locator('.de-page').first().boundingBox())!
    await v.page.mouse.click(page.x + page.width / 2, page.y + page.height * 0.6)
    await v.page.keyboard.type('Z')
    const all = (await settled(v)).join(' ')
    for (const w of ['one', 'two', 'Z']) expect(all).toContain(w)
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
}, testTime(90_000))

test('a page break put in the empty paragraph that ends a continuous section begins a page (#1541)', async () => {
  const v = await show(await (await bareDocx(para('one') + ends('continuous') + para('two'), { sectPr: sect('continuous'), settings })).arrayBuffer())
  const was = await settled(v)
  expect(was).toEqual([expect.stringMatching(/^0:one 1[2-6]:two$/)])
  await v.selectText('one', 'end')
  await press(v, 'ArrowRight', 'ControlOrMeta+Enter')
  expect(await settled(v)).toEqual(['0:one', '0:two'])
  await v.page.keyboard.type('new')
  expect(await settled(v)).toEqual(['0:one', expect.stringMatching(/^0:new 1[2-6]:two$/)])
  await press(v, 'ControlOrMeta+z', 'ControlOrMeta+z')
  expect(await settled(v)).toEqual(was)
  expect(v.errors).toEqual([])
}, testTime(60_000))

test('the mark behind a column break has a line of the next column, and can be written in (#1731)', async () => {
  const v = await show(await (await bareDocx(para('one') + `<w:p>${r('<w:br w:type="column"/>')}</w:p>` + para('two'), { sectPr: sect('nextPage', '<w:cols w:num="2" w:space="400"/>'), settings })).arrayBuffer())
  expect((await settled(v))[0]).toMatch(/^0:one 1[2-6]:two$/)
  await v.selectText('two', 'start')
  await press(v, 'ArrowLeft')
  await v.page.keyboard.type('new')
  expect((await settled(v))[0]).toMatch(/^0:one 0:new 1[2-6]:two$/)
  await press(v, 'ControlOrMeta+z')
  expect((await settled(v))[0]).toMatch(/^0:one 1[2-6]:two$/)
  expect(v.errors).toEqual([])
}, testTime(60_000))

test('a page break in a table cell does nothing: one line, written in on both sides of it (#1735)', async () => {
  const body = table([['here', 'beside']]).replace(para('here'), `<w:p>${r('<w:t>one</w:t>')}${r('<w:br w:type="page"/>')}${r('<w:t>two</w:t>')}</w:p><w:p>${r('<w:br w:type="page"/>')}</w:p>`) + para('after')
  const v = await show(await (await bareDocx(body, { sectPr: sect('nextPage'), settings })).arrayBuffer())
  const heights = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page td .de-p, .de-page [role=cell] .de-p')].map((e) => Math.round(e.getBoundingClientRect().height)))
  // (the paragraph that holds nothing but a break is as high as a line)
  const [a, b] = await heights()
  expect(Math.abs(a - b)).toBeLessThanOrEqual(1)
  expect((await settled(v))[0]).toContain(':onetwo')
  await v.selectText('one', 'end')
  await v.page.keyboard.type('A')
  await press(v, 'ArrowRight')
  await v.page.keyboard.type('B')
  expect((await settled(v))[0]).toContain(':oneABtwo')
  expect((await xml(v)).replace(/<w:br w:type="page"\/>/g, '|').replace(/<[^>]*>/g, '')).toContain('oneA|Btwo|beside')
  await press(v, 'Backspace', 'Backspace')
  expect((await xml(v)).replace(/<w:br w:type="page"\/>/g, '|').replace(/<[^>]*>/g, '')).toContain('oneAtwo|beside')
  await press(v, 'ControlOrMeta+z')
  expect((await xml(v)).match(/<w:br w:type="page"\/>/g)).toHaveLength(2)
  expect(v.errors).toEqual([])
}, testTime(60_000))
