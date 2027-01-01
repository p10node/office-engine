/** The lines around a page, its text in the middle, line numbers and the empty sheet before a section, in the view (#329) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const src = async (body: string, sectPr: string, settings?: string) => `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body, { sectPr, settings })).arrayBuffer()).toString('base64')}`
const SIZE = '<w:pgSz w:w="7200" w:h="7200"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const line = (s: string) => `<w:${s} w:val="single" w:sz="16" w:space="10" w:color="FF0000"/>`

test('a page with lines around it, its text in the middle and its lines numbered, also while it is typed in (#329)', async () => {
  const sectPr = `${SIZE}<w:pgBorders w:offsetFrom="text">${['top', 'left', 'bottom', 'right'].map(line).join('')}</w:pgBorders><w:lnNumType w:countBy="1"/><w:vAlign w:val="center"/>`
  const v = await viewer({ src: await src(para('one') + para('two'), sectPr), name: 'case.docx', editable: true })
  await v.page.locator('.de-page .de-line-nos span').nth(1).waitFor()
  /** the shares of the page's height and width: whatever its zoom is */
  const read = () => v.page.evaluate(() => {
    const p = document.querySelector('.de-page')!.getBoundingClientRect()
    const at = (e: Element) => {
      const r = e.getBoundingClientRect()
      return { x: (r.left - p.left) / p.width, r: (r.right - p.left) / p.width, t: (r.top - p.top) / p.height, b: (r.bottom - p.top) / p.height }
    }
    return { box: at(document.querySelector('.de-page-lines')!), lines: [...document.querySelectorAll('.de-page .de-p')].map(at), nos: [...document.querySelectorAll<HTMLElement>('.de-line-nos span')].map((e) => ({ n: e.dataset.n, ...at(e) })) }
  })
  const near = (a: number, b: number) => expect(Math.abs(a - b)).toBeLessThan(0.006)
  const check = (g: Awaited<ReturnType<typeof read>>, n: number) => {
    // (the margins are a fifth of the page; the lines are 10 pt of 360 outside them)
    near(g.box.x, 0.2 - 11 / 360)
    near(g.box.b, 0.8 + 11 / 360)
    expect(g.lines.length).toBe(n)
    near((g.lines[0].t + g.lines[n - 1].b) / 2, 0.5)
    expect(g.nos.map((x) => x.n)).toEqual(Array.from({ length: n }, (_, i) => String(i + 1)))
    g.nos.forEach((x, i) => {
      near((x.t + x.b) / 2, (g.lines[i].t + g.lines[i].b) / 2)
      expect(x.r).toBeLessThan(0.2)
    })
  }
  check(await read(), 2)
  await v.selectText('two', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('three')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-line-nos span').length === 3 && document.querySelectorAll('.de-page .de-p').length === 3)
  check(await read(), 3)
  // (the numbers are no text of the document)
  expect(await v.page.locator('.de-pages').innerText()).not.toMatch(/\d/)
  expect(v.errors).toEqual([])
})

test('the empty sheet before a section on an odd page is printed, not shown (#329)', async () => {
  const v = await viewer({ src: await src(para('one') + `<w:p><w:pPr><w:sectPr>${SIZE}</w:sectPr></w:pPr></w:p>` + para('two'), `<w:type w:val="oddPage"/>${SIZE}`), name: 'case.docx' })
  await v.page.locator('.de-page').nth(1).waitFor()
  await v.page.evaluate(() => {
    const w = window as unknown as { printed?: string[] }
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const of = (n as HTMLIFrameElement).contentWindow!
          of.print = () => (w.printed = [...of.document.querySelectorAll<HTMLElement>('.de-print-page')].map((p) => (p.textContent ?? '').replace(/\u200B|\s/g, '')))
          of.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => !!(window as unknown as { printed?: string[] }).printed)
  expect(await v.page.evaluate(() => (window as unknown as { printed?: string[] }).printed)).toEqual(['one', '', 'two'])
  expect(await v.page.locator('.de-page').count()).toBe(2)
})

test('the empty sheet before page numbers that start again is printed, not shown (#1629)', async () => {
  const v = await viewer({ src: await src(para('one') + `<w:p><w:pPr><w:sectPr>${SIZE}</w:sectPr></w:pPr></w:p>` + para('two'), `${SIZE}<w:pgNumType w:start="1"/>`, '<w:evenAndOddHeaders/>'), name: 'case.docx' })
  await v.page.locator('.de-page').nth(1).waitFor()
  await v.page.evaluate(() => {
    const w = window as unknown as { printed?: string[] }
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const of = (n as HTMLIFrameElement).contentWindow!
          of.print = () => (w.printed = [...of.document.querySelectorAll<HTMLElement>('.de-print-page')].map((p) => (p.textContent ?? '').replace(/\u200B|\s/g, '')))
          of.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => !!(window as unknown as { printed?: string[] }).printed)
  expect(await v.page.evaluate(() => (window as unknown as { printed?: string[] }).printed)).toEqual(['one', '', 'two'])
  expect(await v.page.locator('.de-page').count()).toBe(2)
})
