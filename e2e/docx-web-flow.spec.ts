/** The web page of a Word document is one continuous page with the document's look, which reflows (#405). */
import { describe, expect, test } from 'bun:test'
import { rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from 'playwright-core'
import { bareDocx, item, listParts, para, table, wordPart, type DocxParts } from '../test/docx-builder'
import { floatBox, floatChart, floatGroup, floatParts, floatPicture, floatShape, type Anchor } from '../test/floats-fixtures'
import { EMU_CM, pic } from '../test/shapes-fixtures'
import { testTime, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'
const TOP_BOTTOM = '<wp:wrapTopAndBottom/>'
const size = (w: number, h: number, more: Partial<Anchor> = {}): Anchor => ({ w, h, ...more })
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`
const WORDS = 'the of a water average treaty voyage office file final define report answer latter yellow tone area early later count'.split(' ')
const sentence = (n: number, from = 0) => Array.from({ length: n }, (_, i) => WORDS[(from + i * 7) % WORDS.length]).join(' ')
/** an inline picture `w` × `h` cm */
const picture = (w: number, h: number) => {
  const [cx, cy] = [Math.round(w * EMU_CM), Math.round(h * EMU_CM)]
  return `<w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="7" name="P" descr="inline picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">${pic(cx, cy)}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
}
/** a text box in the line, `w` × `h` cm */
const inlineBox = (w: number, h: number, text: string) => floatBox(size(w, h), [text]).replace(/<wp:anchor[^>]*>.*?(?=<wp:extent)/, '<wp:inline>').replace('<wp:wrapNone/>', '').replace('</wp:anchor>', '</wp:inline>')
const PAPER = (w = 12240, h = 15840, more = '') => `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${more}`
const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

async function docx(body: string, parts: DocxParts = {}, sectPr = PAPER()): Promise<Blob> {
  const floats = await floatParts()
  return bareDocx(body, { ...parts, sectPr, files: { ...floats.files, ...parts.files }, rels: `${floats.rels}${parts.rels ?? ''}`, types: `${floats.types}${parts.types ?? ''}` })
}

/** the web page of `body`, downloaded, and a function that opens it as a file at a width */
async function webPage(blob: Blob) {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'a.docx' }, { setup: (v) => v.page.route('**/a.docx', (r) => r.fulfill({ body: bytes })) })
  const { text } = await v.downloadAs('Web page')
  return { v, text, at: (width: number) => open(v, text, width) }
}

async function open(v: Viewer, html: string, width: number): Promise<Page> {
  const file = join(tmpdir(), `oe-web-flow-${process.pid}-${width}.html`)
  writeFileSync(file, html)
  const page = await v.ctx.newPage()
  await page.setViewportSize({ width, height: 800 })
  await page.goto(`file://${file}`)
  await page.evaluate(() => document.fonts.ready)
  rmSync(file)
  return page
}

/** how far the page scrolls sideways, and what stands past the window that is in no box that scrolls by itself */
const sideways = (page: Page) =>
  page.evaluate(() => {
    const wide = document.documentElement.clientWidth
    const out: string[] = []
    // (what a scroll box, or a scaled drawing, holds is measured by its box)
    const held = (el: Element) => el.closest('.de-flow-scroll, .de-math, .de-flow-fit, .de-flow-back, .de-ddgm, math, svg')
    const see = (r: DOMRect, what: () => string) => {
      if (r.width && r.height && (r.right > wide + 1 || r.left < -1)) out.push(`${Math.round(r.left)}..${Math.round(r.right)} ${what()}`)
    }
    for (const el of document.querySelectorAll<HTMLElement>('.de-flow *')) if (!held(el.parentElement!) && getComputedStyle(el).display !== 'inline') see(el.getBoundingClientRect(), () => `${el.tagName}.${el.className} ${el.textContent!.slice(0, 40)} ${el.getAttribute('style')}`)
    // the text, word by word: the spaces a line ends with hang past it
    const walker = document.createTreeWalker(document.querySelector('.de-flow')!, NodeFilter.SHOW_TEXT)
    const range = document.createRange()
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (held(n.parentElement!) || n.parentElement!.closest('.de-tabchar')) continue
      for (const m of n.textContent!.matchAll(/[^\s\u200b]+/g)) {
        range.setStart(n, m.index)
        range.setEnd(n, m.index + m[0].length)
        for (const r of range.getClientRects()) see(r, () => `${m[0]} in ${n.parentElement!.closest('.de-p')?.getAttribute('style')}`)
      }
    }
    return { over: document.documentElement.scrollWidth - wide, out: out.slice(0, 5) }
  })
const FITS = { over: 0, out: [] as string[] }

/** the box of the first element that matches, of those holding `text` */
const box = (page: Page, selector: string, text = '') =>
  page.locator(selector, { hasText: text || undefined }).first().evaluate((el) => {
    const r = el.getBoundingClientRect()
    return { left: r.left, right: r.right, top: r.top + scrollY, bottom: r.bottom + scrollY, width: r.width, height: r.height }
  })
/** the lines of the paragraph holding `text`: their boxes */
const linesOf = (page: Page, text: string) =>
  page.locator('.de-p', { hasText: text }).first().evaluate((el) => {
    const range = document.createRange()
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
    const rects: DOMRect[] = []
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (n.parentElement!.closest('.de-flow-float')) continue
      // (word by word: the spaces a line ends with hang past it)
      for (const m of n.textContent!.matchAll(/[^\s\u200b]+/g)) {
        range.setStart(n, m.index)
        range.setEnd(n, m.index + m[0].length)
        rects.push(...range.getClientRects())
      }
    }
    return rects.filter((r) => r.width > 1).map((r) => ({ left: r.left, right: r.right, top: r.top + scrollY, bottom: r.bottom + scrollY }))
  })
/** how many columns the paragraph holding `text` stands in */
const fragments = (page: Page, text: string) => page.locator('.de-p', { hasText: text }).first().evaluate((el) => el.getClientRects().length)
const overlap = (a: { left: number; right: number; top: number; bottom: number }, b: { left: number; right: number; top: number; bottom: number }) => a.left < b.right - 1 && b.left < a.right - 1 && a.top < b.bottom - 1 && b.top < a.bottom - 1

const level = (fmt: string, text: string, left: number) => `<w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>`
const rich = async () => {
  const list = listParts(level('decimal', '%1.', 720), level('lowerLetter', '%2)', 1440))
  const note = `<w:footnote w:id="1">${para('the footnote text')}</w:footnote>`
  const header = p(`${run('HEADLEFT')}<w:r><w:tab/></w:r>${run('HEADMID')}<w:r><w:tab/></w:r>${run('HEADRIGHT')}`, '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs>')
  const footer = p(`${run('Page ')}<w:fldSimple w:instr="PAGE">${run('9')}</w:fldSimple>${run(' of ')}<w:fldSimple w:instr="NUMPAGES">${run('9')}</w:fldSimple>`)
  const toc = (text: string, page: string, leader = 'dot') => p(`${run(text)}<w:r><w:tab/></w:r>${run(page)}`, `<w:tabs><w:tab w:val="right" w:leader="${leader}" w:pos="9360"/></w:tabs>`)
  const styles = '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:sz w:val="56"/><w:b/></w:rPr></w:style>'
  const rows = [['HEADNAME', 'HEADVALUE'], ...Array.from({ length: 60 }, (_, i) => [`row ${i}`, `value ${i}`])]
  const wide = [Array.from({ length: 9 }, (_, i) => `Unbreakablecolumn${i}`), Array.from({ length: 9 }, (_, i) => `cell ${i}`)]
  const body =
    p(run('A title of the document'), '<w:pStyle w:val="H1"/>') +
    toc('Contents first', '11') + toc('Contents second entry that is long enough to need more than one line on a narrow screen', '12') +
    p(run('JUSTIFIED ' + sentence(60)), '<w:jc w:val="both"/>') +
    p(run('DEEPINDENT ' + sentence(30)), '<w:ind w:left="5040" w:right="720"/>') +
    p(run('HANGING ' + sentence(30)), '<w:ind w:left="720" w:hanging="720"/>') +
    p(run('BOXED ' + sentence(20)), '<w:pBdr><w:top w:val="single" w:sz="12" w:color="FF0000"/><w:bottom w:val="single" w:sz="12" w:color="FF0000"/><w:left w:val="single" w:sz="12" w:color="FF0000"/><w:right w:val="single" w:sz="12" w:color="FF0000"/></w:pBdr><w:shd w:val="clear" w:fill="FFEECC"/><w:ind w:left="1440" w:right="1440"/>') +
    item('LISTONE') + item('LISTSUB', 1) + item('LISTTWO') + item('LISTTHREE', 0, '<w:pageBreakBefore/>') +
    p(floatPicture(size(5, 4, { wrap: SQUARE })) + run('BESIDELEFT ' + sentence(90))) +
    p(floatPicture(size(5, 4, { wrap: SQUARE, hAlign: 'right' })) + run('BESIDERIGHT ' + sentence(90, 3))) +
    p(run('BETWEEN ' + sentence(10)) + floatPicture(size(6, 3, { wrap: TOP_BOTTOM, hAlign: 'center' }))) +
    p(floatPicture(size(3, 2, { x: 12, y: 0.5 })) + run('OVERTEXT ' + sentence(40))) +
    p(floatShape(size(3, 2, { behind: true, x: 1 })) + run('BEHINDTEXT ' + sentence(40))) +
    p(floatBox(size(5, 2, { wrap: SQUARE }), ['FLOATBOX words in a floating box'], true) + run('AROUNDBOX ' + sentence(60))) +
    p(run('INLINEPICTURE ') + picture(16, 8)) +
    p(run('T', '<w:sz w:val="76"/>'), '<w:framePr w:dropCap="drop" w:lines="3"/><w:spacing w:line="759" w:lineRule="exact"/>') +
    p(run('DROPPED ' + sentence(60))) +
    table(rows, { header: 1, trPr: () => '<w:cantSplit/>' }) +
    para('BETWEENTABLES') +
    table(wide, { widths: Array(9).fill(1040) }) +
    p(run('A'.repeat(120))) +
    p(run('See') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
    p(floatGroup(size(16, 3, { wrap: TOP_BOTTOM })) + run('GROUPED')) +
    p(floatChart(size(15, 6, { wrap: TOP_BOTTOM })) + run('CHARTED')) +
    p(inlineBox(16, 2, 'INLINEBOX words of a box in the line, long enough to wrap where the page is narrow')) +
    table([['PICTURECELL', 'x'], ['y', 'z']]).replace('<w:t xml:space="preserve">x</w:t></w:r>', `<w:t xml:space="preserve">x</w:t></w:r>${picture(7, 5)}`) +
    p(run('RTLTEXT שלום עולם'), '<w:bidi/><w:ind w:left="3000"/>') +
    `<w:p><w:pPr><w:sectPr>${PAPER()}<w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdT"/></w:sectPr></w:pPr></w:p>` +
    p(run('COLUMNS ' + sentence(150))) +
    `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${PAPER()}<w:cols w:num="2" w:space="720" w:sep="1"/></w:sectPr></w:pPr></w:p>` +
    p(run('LANDSCAPE ' + sentence(120))) +
    `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run('LASTPAGE')}</w:p>`
  return docx(
    body,
    {
      styles,
      files: { ...list.files, 'word/footnotes.xml': wordPart('footnotes', note), 'word/header1.xml': wordPart('hdr', header), 'word/footer1.xml': wordPart('ftr', footer) },
      rels: `${list.rels}<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdT" Type="${R}/footer" Target="footer1.xml"/>`,
      types: list.types,
    },
    `<w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdT"/>${PAPER(15840, 12240)}`,
  )
}

/** that each of `words` is in the text of the page once, in this order */
async function inOrder(page: Page, words: string[]) {
  const all = await page.evaluate(() => document.querySelector('.de-flow')!.textContent!)
  const at = words.map((w) => [w, all.split(w).length - 1, all.indexOf(w)] as const)
  expect(at.filter(([, n]) => n !== 1).map(([w, n]) => `${w} ×${n}`)).toEqual([])
  expect(at.map(([w]) => w)).toEqual([...at].sort((a, b) => a[2] - b[2]).map(([w]) => w))
}

const WORDS_IN_ORDER = ['HEADLEFT', 'HEADRIGHT', 'A title of the document', 'Contents first', 'Contents second', 'JUSTIFIED', 'DEEPINDENT', 'HANGING', 'BOXED', 'LISTONE', 'LISTSUB', 'LISTTWO', 'LISTTHREE', 'BESIDELEFT', 'BESIDERIGHT', 'BETWEEN ', 'OVERTEXT', 'BEHINDTEXT', 'FLOATBOX', 'AROUNDBOX', 'INLINEPICTURE', 'DROPPED', 'HEADNAME', 'row 59', 'BETWEENTABLES', 'Unbreakablecolumn8', 'GROUPED', 'CHARTED', 'INLINEBOX', 'PICTURECELL', 'RTLTEXT', 'COLUMNS', 'LANDSCAPE', 'LASTPAGE', 'the footnote text']

describe('a web page that reflows', () => {
  test(
    'on a wide screen: the width of the paper\'s text, in the middle, one of each thing, floats at their sides',
    async () => {
      const { v, at } = await webPage(await rich())
      const page = await at(1280)
      expect(await sideways(page)).toEqual(FITS)
      expect(await page.locator('.de-page, .de-print-page, .de-wrap').count()).toBe(0)
      await inOrder(page, WORDS_IN_ORDER)
      // the first section is US Letter upright (6.5 in of text = 624 px), the last one turned (9 in = 864 px)
      const first = await box(page, '.de-p', 'JUSTIFIED')
      expect(Math.round(first.width)).toBe(624)
      expect(Math.abs(first.left - (1280 - first.right))).toBeLessThanOrEqual(2)
      expect(Math.round((await box(page, '.de-p', 'LANDSCAPE')).width)).toBe(864)
      // one header above, one footer below, with what the fields show on the first page
      expect(await page.locator('.de-flow-header').count()).toBe(1)
      expect(await page.locator('.de-flow-footer').textContent()).toMatch(/^Page 1 of \d+/)
      expect((await box(page, '.de-flow-footer')).top).toBeGreaterThan((await box(page, '.de-p', 'LASTPAGE')).bottom - 1)
      // tabs: the middle one in the middle, the right one and the page numbers at the right edge
      const column = await box(page, '.de-p', 'JUSTIFIED')
      const mid = await box(page, '.de-flow-header span[data-o]', 'HEADMID')
      expect(Math.abs((mid.left + mid.right) / 2 - (column.left + column.right) / 2)).toBeLessThanOrEqual(2)
      expect(Math.abs((await box(page, '.de-flow-header span[data-o]', 'HEADRIGHT')).right - column.right)).toBeLessThanOrEqual(2)
      expect(Math.abs((await box(page, '.de-p span[data-o]', '11')).right - column.right)).toBeLessThanOrEqual(2)
      // one list over the page break, its items numbered on, the sublist inside
      expect(await page.locator('ol > li').count()).toBe(4)
      expect(await page.locator('.de-flow > div > ol, .de-flow-section > ol').count()).toBe(1)
      // the header row once, repeated on paper
      expect(await page.locator('thead [role=columnheader]').allTextContents()).toEqual(['HEADNAME', 'HEADVALUE'])
      expect(await page.getByText('HEADNAME').count()).toBe(1)
      // floats at their sides, the text going round them
      const pics = page.locator('.de-flow-side img')
      const left = await pics.nth(0).evaluate((e) => e.getBoundingClientRect().toJSON())
      const right = await pics.nth(1).evaluate((e) => e.getBoundingClientRect().toJSON())
      expect(Math.abs(left.left - column.left)).toBeLessThanOrEqual(2)
      expect(Math.abs(right.right - column.right)).toBeLessThanOrEqual(2)
      for (const [word, img] of [['BESIDELEFT', 0], ['BESIDERIGHT', 1]] as const) {
        const r = await pics.nth(img).evaluate((e) => { const x = e.getBoundingClientRect(); return { left: x.left, right: x.right, top: x.top + scrollY, bottom: x.bottom + scrollY } })
        const lines = await linesOf(page, word)
        expect(lines.filter((l) => overlap(l, r))).toEqual([])
        expect(lines.some((l) => l.top < r.bottom && l.bottom > r.top)).toBe(true)
      }
      // over the text stands where it is; the drop cap is one
      expect(await page.locator('.de-flow-over').evaluate((e) => getComputedStyle(e).position)).toBe('absolute')
      expect(await page.locator('[data-cap]').evaluate((e) => getComputedStyle(e).float)).toBe('left')
      // two columns, side by side
      expect(await fragments(page, 'COLUMNS')).toBe(2)
      expect(v.errors).toEqual([])
      await page.screenshot({ path: join(process.env.SHOTS ?? tmpdir(), 'wide.png'), fullPage: true })
    },
    testTime(90_000),
  )

  test(
    'on a phone nothing scrolls sideways but a table in its box; pictures shrink, floats take lines of their own, columns are one',
    async () => {
      const { v, at } = await webPage(await rich())
      for (const width of [480, 360, 320]) {
        const page = await at(width)
        expect(await sideways(page)).toEqual(FITS)
        await inOrder(page, WORDS_IN_ORDER)
        const column = await box(page, '.de-p', 'JUSTIFIED')
        expect(column.width).toBeGreaterThanOrEqual(width - 30)
        // drawings shrink as pictures do, a text box wraps its text, a picture in a cell keeps a size
        for (const drawn of ['img[alt="float"]', '.de-flow-box']) for (const b of await page.locator(drawn).all()) expect((await b.boundingBox())!.width).toBeLessThanOrEqual(column.width + 0.5)
        const group = await page.locator('.de-flow-fit.de-ddgm, .de-flow-block .de-flow-fit').first().evaluate((e) => [e.getBoundingClientRect().width, e.querySelector('.de-dgm')!.getBoundingClientRect().width])
        expect(group[1]).toBeLessThanOrEqual(group[0] + 1)
        expect(group[1]).toBeGreaterThan(group[0] * 0.9)
        expect((await box(page, 'td img')).width).toBeGreaterThan(40)
        expect((await box(page, '.de-flow-box .de-p', 'INLINEBOX')).height).toBeGreaterThan(20)
        // indents leave room for the text
        for (const word of ['DEEPINDENT', 'BOXED']) expect(Math.min(...(await linesOf(page, word)).map((l) => l.left))).toBeLessThan(width / 2)
        expect((await box(page, '.de-p', 'DEEPINDENT')).height).toBeLessThan(600)
        // pictures with their proportions (16 × 8 cm, 5 × 4 cm)
        const inline = await box(page, 'img[alt="inline picture"]')
        expect(inline.width).toBeLessThanOrEqual(column.width + 0.5)
        expect(inline.width / inline.height).toBeCloseTo(2, 1)
        const pics = await page.locator('.de-flow-side img').evaluateAll((els) => els.map((e) => { const r = e.getBoundingClientRect(); return { ratio: r.width / r.height, left: r.left, right: r.right, top: r.top + scrollY, bottom: r.bottom + scrollY } }))
        for (const [word, r] of [['BESIDELEFT', pics[0]], ['BESIDERIGHT', pics[1]]] as const) {
          expect(r.ratio).toBeCloseTo(1.25, 1)
          const beside = (await linesOf(page, word)).filter((l) => l.top < r.bottom - 1 && l.bottom > r.top + 1)
          // where the window leaves 12 em (of 11 pt) beside it text stands there, and none where it does not
          expect(beside.length > 0).toBe(column.width - (r.right - r.left) >= 176)
        }
        expect(await page.locator('.de-flow-over').evaluate((e) => getComputedStyle(e).position)).toBe('static')
        // the number of a contents line is at the right edge still
        expect(Math.abs((await box(page, '.de-p span[data-o]', '11')).right - column.right)).toBeLessThanOrEqual(2)
        // one column
        expect(await fragments(page, 'COLUMNS')).toBe(1)
        // the wide table scrolls in its box
        const scroll = await page.locator('.de-flow-scroll', { hasText: 'Unbreakablecolumn0' }).evaluate((e) => [e.scrollWidth, e.clientWidth])
        expect(scroll[0]).toBeGreaterThan(scroll[1])
        if (width === 360) await page.screenshot({ path: join(process.env.SHOTS ?? tmpdir(), 'phone.png'), fullPage: true })
        await page.close()
      }
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )

  test(
    'a header: its logo placed by the page stands on a line of its own, a picture behind the whole page is left out',
    async () => {
      const logo = floatPicture(size(3, 2, { hRel: 'page', x: 15, vRel: 'page', y: 1 }))
      const paper = floatPicture(size(21, 27, { hRel: 'page', vRel: 'page', behind: true }))
      const rtl = p(run('שלום '.repeat(40) + 'END'), '<w:bidi/><w:ind w:left="1440" w:hanging="720"/>') + table([['ימין', 'שמאל']]).replace('<w:tblPr>', '<w:tblPr><w:bidiVisual/>') + p(floatPicture(size(4, 3, { wrap: SQUARE })) + run(sentence(60)), '<w:bidi/>')
      const { v, at } = await webPage(
        await docx(
          p(run('BODY')) + rtl,
          { files: { 'word/header1.xml': wordPart('hdr', p(logo + paper + run('LETTERHEAD'))), 'word/_rels/header1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${(await floatParts()).rels}</Relationships>` }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>` },
          `<w:headerReference w:type="default" r:id="rIdH"/>${PAPER()}`,
        ),
      )
      for (const width of [1280, 360]) {
        const page = await at(width)
        expect(await sideways(page)).toEqual(FITS)
        expect(await page.locator('.de-flow-header img').count()).toBe(1)
        expect((await box(page, '.de-flow-header img')).bottom).toBeLessThanOrEqual((await box(page, '.de-p', 'BODY')).top)
        await page.screenshot({ path: join(process.env.SHOTS ?? tmpdir(), `header-rtl-${width}.png`), fullPage: true })
        await page.close()
      }
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )

  test(
    'printed: the paper of the document, a break where it has one, header rows again',
    async () => {
      const { v, text, at } = await webPage(await rich())
      expect(text).toMatch(/@page de-paper-0 \{ size: 612pt 792pt;margin:72pt 72pt 72pt 72pt; \}/)
      const page = await at(1280)
      await page.emulateMedia({ media: 'print' })
      expect(await page.locator('.de-p', { hasText: 'LASTPAGE' }).evaluate((e) => getComputedStyle(e).breakBefore)).toBe('page')
      expect(await page.locator('tr', { hasText: 'row 1' }).first().evaluate((e) => getComputedStyle(e).breakInside)).toBe('avoid')
      expect(await page.locator('.de-flow-section').first().evaluate((e) => getComputedStyle(e).paddingLeft)).toBe('0px')
      const pdf = await page.pdf({ preferCSSPageSize: true })
      expect(pdf.toString('latin1')).toContain('/MediaBox [0 0 612 792]')
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )
})

/** that the first letter of `word` and every float are inside what shows them: the window, and a box that scrolls */
const cutOff = (page: Page, words: string[]) =>
  page.evaluate((words) => {
    const out: string[] = []
    const see = (r: DOMRect, el: Element, what: string) => {
      const box = el.closest('.de-flow-scroll')?.getBoundingClientRect()
      // (a px or two of a border or a side bearing is no loss)
      if (r.left < Math.max(0, box?.left ?? 0) - 1 || (box && r.bottom > box.bottom + 2)) out.push(`${what} ${Math.round(r.left - (box?.left ?? 0))} ${box ? Math.round(r.bottom - box.bottom) : ''}`)
    }
    const walker = document.createTreeWalker(document.querySelector('.de-flow')!, NodeFilter.SHOW_TEXT)
    const range = document.createRange()
    for (let n = walker.nextNode(); n; n = walker.nextNode())
      for (const word of words) {
        const i = n.textContent!.indexOf(word)
        if (i < 0) continue
        range.setStart(n, i)
        range.setEnd(n, i + 1)
        see(range.getBoundingClientRect(), n.parentElement!, word)
      }
    for (const el of document.querySelectorAll('td .de-flow-float')) see(el.getBoundingClientRect(), el, 'float')
    return out
  }, words)

describe('nothing off the page or cut away', () => {
  const widths = [1280, 900, 700, 480, 430, 360, 320]
  const each = async (at: (width: number) => Promise<Page>, words: string[]) => {
    for (const width of widths) {
      const page = await at(width)
      expect([width, await sideways(page), await cutOff(page, words)]).toEqual([width, FITS, []])
      await page.close()
    }
  }

  test(
    'a float away from the side of its column, and a paragraph of tabs beside floats',
    async () => {
      const tabbed = p(`${run('TABBED ' + sentence(12))}<w:r><w:tab/></w:r>`, '<w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs>')
      const { v, at } = await webPage(
        await docx(p(floatPicture(size(5, 3, { wrap: SQUARE, x: 5 })) + run('OFFSET ' + sentence(40))) + p(floatPicture(size(8, 8, { wrap: SQUARE })) + floatPicture(size(8, 8, { wrap: SQUARE, hAlign: 'right' })) + run('one')) + tabbed),
      )
      await each(at, ['OFFSET'])
      for (const width of widths) {
        const page = await at(width)
        expect((await box(page, '.de-p', 'TABBED')).width).toBeGreaterThanOrEqual(Math.min(width - 30, 150))
        await page.close()
      }
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )

  test(
    'a tab that begins the next line of the paper goes on behind its text where the lines are shorter (#1619)',
    async () => {
      const size = (sz: number, s: string) => `<w:r><w:rPr><w:sz w:val="${sz}"/></w:rPr>${s}</w:r>`
      const { v, at } = await webPage(await docx(p(size(16, `<w:t>${'words of a text '.repeat(9).slice(0, 143)}</w:t>`) + size(22, '<w:tab/>') + size(16, '<w:t>next</w:t>'), '<w:tabs><w:tab w:val="left" w:pos="1000"/></w:tabs><w:ind w:right="120"/>')))
      expect(await v.page.locator('.de-page .de-tabchar[data-turn]').count()).toBe(1)
      const page = await at(600)
      const [text, next] = await page.evaluate(() => [...document.querySelectorAll('.de-flow .de-p [data-o]')].filter((e) => e.textContent!.trim()).map((e) => [...e.getClientRects()].filter((r) => r.width > 1).at(-1)!.bottom))
      expect(Math.abs(next - text)).toBeLessThan(3)
      await page.close()
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )

  test(
    'negative indents, of paragraphs and tables, with margins that differ',
    async () => {
      const out = (words: string) => table([[words, 'b']]).replace('<w:tblPr>', '<w:tblPr><w:tblInd w:w="-1200" w:type="dxa"/>')
      const body =
        out('FIRSTCELL') +
        p(run('OUTHANG ' + sentence(20)), '<w:ind w:left="-1000" w:hanging="400"/>') +
        p(run('OUTEND ' + sentence(30)), '<w:ind w:right="-2000"/>') +
        p(run('שלום '.repeat(30)), '<w:bidi/><w:ind w:right="-2000"/>')
      const { v, at } = await webPage(await docx(body, {}, PAPER().replace('w:right="1440"', 'w:right="360"').replace('w:left="1440"', 'w:left="2880"')))
      await each(at, ['FIRSTCELL', 'OUTHANG'])
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )

  test(
    'in a table cell: a picture over or behind the text is shown whole, and indents go no further than the cell',
    async () => {
      const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
      const row = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(p(floatPicture(size(4, 5)) + run('OVERCELL')))}${cell(p(floatShape(size(3, 3, { behind: true, y: 1 })) + run('BEHINDCELL')))}${cell(p(run('CELLHANG words of it'), '<w:ind w:left="200" w:hanging="1440"/>'))}</w:tr></w:tbl>`
      const { v, at } = await webPage(await docx(row + p(run('after'))))
      await each(at, ['CELLHANG'])
      expect(v.errors).toEqual([])
    },
    testTime(90_000),
  )

  test(
    'margins the file gives no number for leave the rest of the @page rule valid',
    async () => {
      const { text } = await webPage(await docx(p(run('x')), {}, PAPER().replace('w:right="1440"', 'w:right="1e999"').replace('w:bottom="1440"', 'w:bottom="abc"')))
      expect(text.match(/@page[^}]*\}/g)!.join('')).not.toMatch(/NaN|Infinity/)
    },
    testTime(90_000),
  )
})

/** a generator of numbers below `n` with a fixed seed */
const seeded = (seed: number) => (n: number) => (seed = (seed * 48271) % 2147483647) % n

describe('random documents', () => {
  for (const seed of [7, 4111, 90001]) {
    test(
      `of paragraphs, lists, tables, floats, sections and columns (seed ${seed}): nothing sideways at 360 px, all text once, in order`,
      async () => {
        const random = seeded(seed)
        const words: string[] = []
        const word = () => {
          const w = `q${String(words.length).padStart(4, '0')}q`
          words.push(w)
          return w
        }
        const pPr = () =>
          [
            () => '',
            () => `<w:jc w:val="${['center', 'right', 'both'][random(3)]}"/>`,
            () => `<w:ind w:left="${random(7) * 1000}" w:right="${random(4) * 900}" w:firstLine="${random(3) * 700}"/>`,
            () => `<w:ind w:left="${random(5) * 1400}" w:hanging="${360 + random(3) * 700}"/>`,
            () => `<w:ind w:left="-${random(4) * 500}" w:right="-${random(4) * 500}"/>`,
            () => '<w:bidi/><w:ind w:left="2000" w:firstLine="500"/>',
            () => `<w:tabs><w:tab w:val="${['left', 'right', 'center', 'decimal'][random(4)]}" w:pos="${1000 + random(9) * 1000}"/></w:tabs>`,
          ][random(7)]()
        const text = () => Array.from({ length: 1 + random(4) }, () => `${run(`${word()} ${sentence(random(12), random(20))} `, random(3) ? '' : `<w:sz w:val="${16 + random(80)}"/>`)}${random(4) ? '' : '<w:r><w:tab/></w:r>'}`).join('')
        const float = (): string => {
          const a = size(1 + random(15), 1 + random(5), { x: random(16), y: random(3), hRel: ['column', 'page', 'margin'][random(3)], wrap: [SQUARE, TOP_BOTTOM, '<wp:wrapNone/>'][random(3)], behind: !random(5) })
          if (random(3) === 0) return floatShape(a)
          if (random(5) === 0) return floatChart(a)
          if (random(5) === 0) return floatGroup(a)
          return floatPicture(a)
        }
        const block = (): string => {
          switch (random(9)) {
            case 0:
              return item(word(), random(2))
            case 1: {
              const cols = 1 + random(7)
              const made = table(Array.from({ length: 1 + random(4) }, () => Array.from({ length: cols }, word)), { header: random(2), widths: Array(cols).fill(Math.floor(9360 / cols)) })
              // (one that floats, one from the right, one with a picture in a cell)
              const kind = random(4)
              const shaped = kind === 0 ? made.replace('<w:tblPr>', `<w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpX="${random(5) * 1200}" w:tblpY="1"/>`) : kind === 1 ? made.replace('<w:tblPr>', '<w:tblPr><w:bidiVisual/>') : kind === 2 ? made.replace('</w:r></w:p></w:tc>', `</w:r>${picture(1 + random(9), 2)}</w:p></w:tc>`) : made
              return shaped + p(run(word()))
            }
            case 2:
              return p(float() + text(), pPr())
            case 3:
              return p(text() + picture(1 + random(18), 1 + random(6)), pPr())
            case 4:
              if (random(4) === 0) return p(`<w:r><w:br w:type="column"/></w:r>${text()}`)
              return random(2) ? `<w:p><w:pPr><w:sectPr>${random(2) ? '<w:type w:val="continuous"/>' : ''}${random(3) ? PAPER() : PAPER(15840, 12240)}${random(2) ? `<w:cols w:num="${2 + random(2)}" w:space="500"/>` : ''}</w:sectPr></w:pPr>${run(word())}</w:p>` : BREAK
            default:
              return p(text(), pPr())
          }
        }
        const list = listParts(level('decimal', '%1.', 720), level('bullet', '-', 2880))
        const body = Array.from({ length: 60 }, block).join('')
        const { v, at } = await webPage(await docx(body, list))
        for (const width of [360, 1100]) {
          const page = await at(width)
          expect(await sideways(page)).toEqual(FITS)
          await inOrder(page, words)
          await page.close()
        }
        expect(v.errors).toEqual([])
      },
      testTime(90_000),
    )
  }
})
