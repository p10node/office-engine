/** The text of footnotes and endnotes on the pages (#158): at the foot of the page of the mark, as the PDF has it */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart, type DocxParts } from '../test/docx-builder'
import { testFont } from '../test/font-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** lines of an exact height, so that the browser and the PDF layout set as many of them on a page */
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>'
const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const p = (s: string, more = '', pPr = '') => `<w:p><w:pPr>${pPr}${EXACT}</w:pPr>${t(s)}${more}</w:p>`
const mark = (id: number, kind = 'footnote') => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`
const note = (id: number, body: string[], kind = 'footnote') =>
  `<w:${kind} w:id="${id}">${body.map((s, i) => `<w:p><w:pPr>${EXACT}</w:pPr>${i ? '' : `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>${t(' ')}`}${t(s)}</w:p>`).join('')}</w:${kind}>`
const lines = (from: number, to: number, pPr = '') => Array.from({ length: to - from + 1 }, (_, i) => p(`Line ${from + i}`, '', pPr)).join('')

function parts(foot: string[][], end: string[][] = [], more: DocxParts = {}): DocxParts {
  return {
    ...more,
    files: {
      'word/footnotes.xml': wordPart('footnotes', foot.map((b, i) => note(i + 1, b)).join('')),
      'word/endnotes.xml': wordPart('endnotes', end.map((b, i) => note(i + 1, b, 'endnote')).join('')),
    },
    rels: `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rEn" Type="${R}/endnotes" Target="endnotes.xml"/>`,
  }
}

async function open(body: string, of: DocxParts, params: Record<string, boolean> = {}) {
  const blob = await bareDocx(body, of)
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'notes.docx', ...params }, { viewport: { width: 1200, height: 900 } })
  await settle(v)
  return v
}
const settle = (v: Viewer) => v.page.waitForTimeout(700)

interface Seen {
  body: string[]
  notes: string[]
}

/** each page's lines of text and of notes, the pages scrolled through (only those near the view are drawn) */
async function pages(v: Viewer): Promise<Seen[]> {
  const seen = new Map<number, Seen>()
  for (let top = 0; ; top += 700) {
    const more = await v.page.evaluate(async (y) => {
      const sc = document.querySelector('.de-scroll')!
      sc.scrollTop = y
      await new Promise((r) => setTimeout(r, 120))
      return y < sc.scrollHeight - sc.clientHeight
    }, top)
    const now = await v.page.evaluate(() => {
      const text = (e: Element) => e.textContent!.replace(/[\u200b\ufeff]/g, '')
      return [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((page) => ({
        n: Number(page.dataset.page),
        body: [...page.querySelectorAll('.de-page-body .de-p')].map(text).filter(Boolean),
        notes: [...page.querySelectorAll('.de-page-notes .de-p')].map(text).filter(Boolean),
      }))
    })
    for (const x of now) seen.set(x.n, { body: x.body, notes: x.notes })
    if (!more) break
  }
  await v.page.evaluate(() => void (document.querySelector('.de-scroll')!.scrollTop = 0))
  await v.page.waitForTimeout(200)
  return [...seen].sort((a, b) => a[0] - b[0]).map((x) => x[1])
}

/** the same file as the library lays it out: each page's text, as one string without spaces */
async function pdf(body: string, of: DocxParts) {
  const blob = await bareDocx(body, of)
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const EM = testFont({ family: 'Test Em', advance: 500, space: 250 })
  const laid = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  const texts = (items: DrawItem[]): string[] => items.flatMap((i) => (i.t === 'text' ? [i.text] : i.t === 'group' ? texts(i.items) : []))
  return laid.map((page) => texts(page.items).join('').replace(/\s/g, ''))
}
/** what the screen's pages hold, in the same shape */
const flat = (s: Seen[]) => s.map((x) => [...x.body, ...x.notes].join('').replace(/\s/g, ''))

test('one note stands at the foot of its page, named and linked with its mark', async () => {
  const body = p('There is a typo in the footnote too.', mark(1)) + p('Second')
  const v = await open(body, parts([['A note at the foot.']]))
  expect(await pages(v)).toEqual([{ body: ['There is a typo in the footnote too.1', 'Second'], notes: ['1 A note at the foot.'] }])
  const at = await v.page.evaluate(() => {
    const page = document.querySelector('.de-page-inner')!.getBoundingClientRect()
    const foot = document.querySelector('.de-page-notes')!.getBoundingClientRect()
    const link = document.querySelector('.de-page-body a[data-note-to="1"]')!
    const noteEl = document.getElementById(link.getAttribute('aria-details')!)!
    return { below: page.bottom - foot.bottom, name: noteEl.getAttribute('aria-label'), role: noteEl.getAttribute('role'), ref: [link.getAttribute('role'), link.getAttribute('aria-label')], back: noteEl.querySelector('[data-footnote] button, button')!.getAttribute('aria-label') }
  })
  // (at the bottom margin: an inch)
  expect(Math.round(at.below)).toBeGreaterThanOrEqual(90)
  expect(at).toMatchObject({ name: 'Footnote 1', role: 'doc-footnote', ref: ['link', 'Footnote 1'], back: 'Back to mark 1' })
  // outside what is edited: Select all and a copy of it leave it out
  await v.page.evaluate(() => getSelection()!.selectAllChildren(document.querySelector('.de-pages')!))
  expect(await v.page.evaluate(() => getSelection()!.toString())).not.toContain('at the foot')
  expect(v.errors).toEqual([])
})

test('ten notes and more, in text smaller than the document’s: each is one line, with its number, and the document is shown', async () => {
  const sz = (pt: number) => `<w:sz w:val="${pt * 2}"/>`
  const small = (n: number, pt: number) =>
    wordPart('footnotes', Array.from({ length: n }, (_, i) => `<w:footnote w:id="${i + 1}"><w:p><w:r><w:rPr>${sz(pt)}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:rPr>${sz(pt)}</w:rPr><w:t xml:space="preserve"> note</w:t></w:r></w:p></w:footnote>`).join(''))
  for (const [doc, pt] of [[12, 9], [10, 8], [14, 10]]) {
    const of = { ...parts([]), rPrDefault: sz(doc) }
    const v = await open(Array.from({ length: 12 }, (_, i) => `<w:p>${t(`Called ${i + 1} `)}${mark(i + 1)}</w:p>`).join(''), { ...of, files: { 'word/footnotes.xml': small(12, pt) }, rels: `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    expect((await pages(v)).flatMap((x) => x.notes)).toEqual(Array.from({ length: 12 }, (_, i) => `${i + 1} note`))
    // (the raised number is no line of its own: a page could end between it and the note)
    const lines = await v.page.evaluate(async (file) => {
      const { paraLines } = (await import(file)) as { paraLines(el: HTMLElement): { ys: number[] } }
      return [...document.querySelectorAll<HTMLElement>('.de-page-notes .de-p')].map((el) => paraLines(el).ys.length - 1)
    }, `/@fs${import.meta.dir}/../src/react/docx/measure.ts`)
    expect(lines).toEqual(Array.from({ length: 12 }, () => 1))
    expect(v.errors).toEqual([])
  }
}, 90_000)

test('lines closer than their text is high are lines of their own; a raised number and the note after it, from either side, are one', async () => {
  const run = (text: string, pt: number, more = '') => `<w:r><w:rPr>${more}<w:sz w:val="${pt * 2}"/></w:rPr>${text}</w:r>`
  const w = (s: string) => `<w:t xml:space="preserve">${s}</w:t>`
  const up = '<w:vertAlign w:val="superscript"/>'
  const lead = 'a first line with a good many words in it '
  const two = [[11, 18, 'w:line="240" w:lineRule="exact"'], [10, 24, 'w:line="280" w:lineRule="exact"'], [11, 28, 'w:line="240" w:lineRule="atLeast"'], [8, 24, 'w:line="168" w:lineRule="auto"']] as const
  const v = await open(
    two.map(([a, b, spacing]) => `<w:p><w:pPr><w:spacing ${spacing}/></w:pPr>${run(w(lead), a)}${run('<w:br/>', a)}${run(w('Big'), b)}</w:p>`).join('') +
      `<w:p>${run(w('1'), 9, up)}${run(w(' note'), 9)}</w:p><w:p>${run(w('1'), 9, up)}${run('<w:tab/>', 9)}${run(w('note'), 9)}</w:p><w:p><w:pPr><w:bidi/></w:pPr>${run(w('1'), 9, up + '<w:rtl/>')}${run(w(' הערה'), 9, '<w:rtl/>')}</w:p>`,
    { ...parts([]), rPrDefault: '<w:sz w:val="24"/>' },
  )
  const lines = await v.page.evaluate(async (file) => {
    const { paraLines } = (await import(file)) as { paraLines(el: HTMLElement): { ys: number[] } }
    return [...document.querySelectorAll<HTMLElement>('.de-page-inner .de-p')].map((el) => paraLines(el).ys.length - 1)
  }, `/@fs${import.meta.dir}/../src/react/docx/measure.ts`)
  expect(lines).toEqual([2, 2, 2, 2, 1, 1, 1])
})

test('a document with no note asks for none', async () => {
  const v = await open(p('Plain'), {})
  expect(await v.page.locator('.de-page-notes, .de-endnote').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a note on the last line a page has: the line goes on with it, on the pages the PDF has', async () => {
  for (const before of [29, 30, 31, 32]) {
    const body = lines(1, before) + p('Called', mark(1)) + lines(40, 45)
    const of = parts([['Note one', 'and its second line', 'and third']])
    const v = await open(body, of)
    const screen = await pages(v)
    expect(flat(screen)).toEqual(await pdf(body, of))
    expect(screen.find((x) => x.notes.length)!.body).toContain('Called1')
    expect(v.errors).toEqual([])
  }
}, 90_000)

test('a note longer than a page starts under its line and goes on at the foot of the next pages', async () => {
  const body = p('Called', mark(1)) + lines(1, 5)
  const of = parts([Array.from({ length: 80 }, (_, i) => `Row ${i + 1}`)])
  const v = await open(body, of)
  const screen = await pages(v)
  expect(screen.length).toBeGreaterThan(2)
  expect(screen.flatMap((x) => x.notes)).toEqual(Array.from({ length: 80 }, (_, i) => `${i ? '' : '1 '}Row ${i + 1}`))
  expect(flat(screen)).toEqual(await pdf(body, of))
  expect(v.errors).toEqual([])
})

test('notes of table cells, of a table cut over pages: each on the page of its row', async () => {
  const cell = (s: string, more = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(s, more)}</w:tc>`
  const body = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${Array.from({ length: 50 }, (_, i) => `<w:tr>${cell(`Row ${i + 1}`, i % 9 === 4 ? mark((i - 4) / 9 + 1) : '')}</w:tr>`).join('')}</w:tbl>`
  const of = parts(Array.from({ length: 6 }, (_, i) => [`Of row ${i * 9 + 5}`]))
  const v = await open(body, of)
  const screen = await pages(v)
  for (const page of screen) for (const n of page.notes) expect(page.body.some((b) => b.startsWith(`Row ${n.split('row ')[1]}`))).toBe(true)
  expect(screen.flatMap((x) => x.notes).length).toBe(6)
  expect(flat(screen)).toEqual(await pdf(body, of))
  expect(v.errors).toEqual([])
})

test('one row higher than a page, several marks in it and in one line: cut where lines and notes fit', async () => {
  const cell = Array.from({ length: 60 }, (_, i) => p(`P${i + 1}`, i % 10 === 9 ? mark((i - 9) / 10 * 2 + 1) + mark((i - 9) / 10 * 2 + 2) : '')).join('')
  const body = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cell}</w:tc></w:tr></w:tbl>`
  const of = parts(Array.from({ length: 12 }, (_, i) => [`Note ${i + 1}`, 'more', 'more']))
  const v = await open(body, of)
  const screen = await pages(v)
  expect(screen.flatMap((x) => x.notes).filter((n) => n !== 'more').length).toBe(12)
  expect(flat(screen)).toEqual(await pdf(body, of))
  expect(v.errors).toEqual([])
})

test('what is cut above a note longer than a page goes on behind it, once, and a note there has the number of its own page', async () => {
  const sectPr = '<w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
  const of = parts([Array.from({ length: 70 }, (_, i) => `Note ${i + 1}`), ['Short']], [], { sectPr })
  const at = (i: number) => (i === 2 ? mark(1) : i === 38 ? mark(2) : '')
  const row = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${Array.from({ length: 40 }, (_, i) => p(`P${i + 1}`, at(i + 1))).join('')}</w:tc></w:tr></w:tbl>`
  const para = `<w:p><w:pPr>${EXACT}</w:pPr>${Array.from({ length: 40 }, (_, i) => `${i ? '<w:r><w:br/></w:r>' : ''}${t(`P${i + 1}`)}${at(i + 1)}`).join('')}</w:p>`
  for (const body of [row + p('After'), para + p('After')]) {
    const v = await open(body, of)
    const screen = await pages(v)
    expect(flat(screen)).toEqual(await pdf(body, of))
    // (pages with nothing but the rest of the note, and the other note on the page of its mark)
    expect(screen.filter((x) => !x.body.length).length).toBeGreaterThan(0)
    expect(screen.at(-1)!.notes).toContain('1 Short')
    expect(v.errors).toEqual([])
  }
}, 60_000)

test('a paragraph kept with the next, a mark in a text box, a hidden paragraph', async () => {
  const box = `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:200pt;height:40pt"><v:textbox><w:txbxContent>${p('Boxed', mark(2))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const hidden = `<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>gone</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="3"/></w:r></w:p>`
  const body = lines(1, 30) + p('Kept', mark(1), '<w:keepNext/>') + p('With it', '', '') + hidden + `<w:p>${box}</w:p>`
  const v = await open(body, parts([['First'], ['Second'], ['Third, hidden']]))
  const screen = await pages(v)
  const kept = screen.find((x) => x.body.includes('Kept1'))!
  expect(kept.body).toContain('With it')
  expect(kept.notes).toContain('1 First')
  const all = screen.flatMap((x) => x.notes)
  expect(all.length).toBe(2)
  expect(screen.find((x) => x.notes.some((n) => n.includes('Second')))!.body.join()).toContain('Boxed')
  expect(v.errors).toEqual([])
})

test('numbered again on each page, and by the section', async () => {
  const body = p('a', mark(1)) + p('b', mark(2)) + lines(1, 40) + p('c', mark(3))
  const sectPr = '<w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
  const v = await open(body, parts([['one'], ['two'], ['three']], [], { sectPr }))
  expect((await pages(v)).map((x) => x.notes)).toEqual([['1 one', '2 two'], ['1 three']])
  const roman = await open(body, parts([['one'], ['two'], ['three']], [], { sectPr: sectPr.replace('<w:numRestart w:val="eachPage"/>', '<w:numFmt w:val="upperRoman"/>') }))
  expect((await pages(roman)).flatMap((x) => x.notes)).toEqual(['I one', 'II two', 'III three'])
  expect(roman.errors).toEqual([])
})

test('endnotes stand behind the text, over as many pages as they take', async () => {
  const body = p('Text', mark(1, 'endnote')) + lines(1, 20) + p('Last', mark(2, 'endnote'))
  const of = parts([], [Array.from({ length: 20 }, (_, i) => `E${i + 1}`), ['Second endnote']])
  const v = await open(body, of)
  const count = await v.page.locator('.de-page').count()
  await v.page.evaluate(() => void (document.querySelector('.de-scroll')!.scrollTop = 1e6))
  await v.page.waitForTimeout(400)
  const at = await v.page.evaluate(() => [...document.querySelectorAll('.de-endnote')].map((e) => [e.getAttribute('aria-label'), e.textContent!.slice(-14)]))
  expect(at.map((x) => x[0])).toContain('Endnote ii')
  expect(at.at(-1)![1]).toContain('Second endnote')
  expect((await pdf(body, of)).length).toBe(await v.page.evaluate(() => Number([...document.querySelectorAll<HTMLElement>('.de-page')].at(-1)!.dataset.page)))
  expect(count).toBeGreaterThan(0)
  expect(v.errors).toEqual([])
})

test('typing above a mark moves it and its note to the next page, and they stay; cut, paste and Undo are followed', async () => {
  const body = lines(1, 27) + p('Called', mark(1)) + p('After')
  const v = await open(body, parts([['Note one', 'two', 'three']]), { editable: true, onSave: true })
  await v.edit()
  const at = async () => (await pages(v)).map((x) => [x.body.includes('Called1'), x.notes.length])
  const before = await at()
  expect(before[0]).toEqual([true, 3])
  await v.selectText('Line 1', 'start')
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Enter')
  await settle(v)
  expect(await at()).toEqual([[false, 0], [true, 3]])
  // (at rest: nothing moves while nothing is typed)
  const boxes = () => v.page.evaluate(async () => {
    const seen = new Set<string>()
    for (let i = 0; i < 20; i++) {
      await new Promise((r) => requestAnimationFrame(r))
      seen.add([...document.querySelectorAll('.de-page, .de-page-notes')].map((e) => JSON.stringify(e.getBoundingClientRect())).join())
    }
    return seen.size
  })
  expect(await boxes()).toBe(1)
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
  await settle(v)
  expect(await at()).toEqual(before)
  // the mark selected, cut and pasted two paragraphs on
  await v.selectText('Called', 'start')
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('Shift+End')
  await v.page.keyboard.press('ControlOrMeta+x')
  await settle(v)
  expect((await pages(v)).flatMap((x) => x.notes)).toEqual([])
  await v.selectText('After', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await settle(v)
  expect((await pages(v)).flatMap((x) => x.notes)).toEqual(['1 Note one', 'two', 'three'])
  // (a second paste of a cut has no mark, as before: one note)
  await v.page.keyboard.press('ControlOrMeta+v')
  await settle(v)
  expect((await pages(v)).flatMap((x) => x.notes).filter((n) => n.includes('Note one'))).toEqual(['1 Note one'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await settle(v)
  expect((await pages(v)).flatMap((x) => x.notes)).toEqual([])
  expect(v.errors).toEqual([])
}, 90_000)

test('the arrow keys and Select all pass the notes by; a click on a mark goes to the note and back', async () => {
  const body = lines(1, 10) + p('Called', mark(1)) + lines(11, 45)
  const v = await open(body, parts([['The note']]), { editable: true, onSave: true })
  await v.edit()
  await settle(v)
  await v.selectText('Line 27', 'end')
  const caret = () => v.page.evaluate(() => getSelection()!.anchorNode!.parentElement!.closest('.de-p')!.textContent)
  for (let i = 0; i < 5; i++) {
    await v.page.keyboard.press('ArrowDown')
    await v.page.waitForTimeout(200) // (the page it goes to is drawn on the way)
  }
  // (down over the foot of the page and its note)
  expect(await caret()).toBe('Line 32')
  for (let i = 0; i < 5; i++) {
    await v.page.keyboard.press('ArrowUp')
    await v.page.waitForTimeout(200) // (the page it goes to is drawn on the way)
  }
  expect(await caret()).toBe('Line 27')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+c')
  expect(await v.page.evaluate(() => getSelection()!.toString())).not.toContain('The note')
  expect(v.errors).toEqual([])

  const r = await open(p('Called', mark(1)) + lines(1, 60) + p('x'), parts([['The note']]))
  await r.page.locator('a[data-note-to="1"]').click()
  await r.page.waitForTimeout(500)
  expect(await r.page.evaluate(() => document.activeElement?.getAttribute('aria-label'))).toBe('Footnote 1')
  await r.page.locator('[data-footnote="1"] button').press('Enter')
  await r.page.waitForTimeout(500)
  expect(await r.page.evaluate(() => document.activeElement?.getAttribute('data-note-to'))).toBe('1')
  await r.page.locator('a[data-note-to="1"]').press('Enter')
  await r.page.waitForTimeout(500)
  expect(await r.page.evaluate(() => document.activeElement?.getAttribute('data-footnote'))).toBe('1')
  expect(r.errors).toEqual([])
}, 90_000)

test('printed, each note once at its page; the web page lists them at its end', async () => {
  const body = p('Called', mark(1)) + lines(1, 40) + p('End', mark(1, 'endnote'))
  const v = await open(body, parts([['The footnote']], [['The endnote']]))
  await v.page.evaluate(() => {
    new MutationObserver((list) => {
      for (const m of list)
        for (const n of m.addedNodes)
          if (n instanceof HTMLIFrameElement) {
            const w = n.contentWindow as Window & typeof globalThis
            w.print = () => {
              const pages = [...w.document.querySelectorAll('.de-print-page')].map((x) => x.textContent!)
              const all = w.document.body.textContent!
              ;(window as any).__printed = { foot: all.split('The footnote').length - 1, end: all.split('The endnote').length - 1, first: pages[0].includes('The footnote'), last: pages.at(-1)!.includes('The endnote'), links: w.document.querySelectorAll('a[href="#note-foot-1"], a[href="#noteref-foot-1"]').length }
              w.dispatchEvent(new w.Event('afterprint'))
            }
            w.document.execCommand = () => false
          }
    }).observe(document.body, { childList: true, subtree: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
  expect(await v.page.evaluate(() => (window as any).__printed)).toEqual({ foot: 1, end: 1, first: true, last: true, links: 2 })
  const html = (await v.downloadAs('Web page')).text
  expect(html.split('The footnote').length - 1).toBe(1)
  expect(html).toContain('class="de-print-notes')
  expect(html).not.toContain('class="de-page-notes')
  expect(v.errors).toEqual([])
}, 90_000)

test('an RTF file with a footnote shows it at the foot too', async () => {
  const rtf = '{\\rtf1\\ansi Text{\\super\\chftn{\\footnote\\pard {\\super\\chftn} From RTF.}}\\par}'
  const v = await viewer({ src: `data:application/rtf;base64,${Buffer.from(rtf).toString('base64')}`, name: 'n.rtf' })
  await settle(v)
  expect((await pages(v))[0].notes.join()).toContain('From RTF.')
  expect(v.errors).toEqual([])
})

test('text set to the bottom of its page, or under a tall footer, keeps clear of the notes', async () => {
  const sectPr = '<w:footerReference w:type="default" r:id="rFt"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/><w:vAlign w:val="bottom"/>'
  const of = parts([['The note']], [], { sectPr })
  of.files!['word/footer1.xml'] = wordPart('ftr', Array.from({ length: 6 }, (_, i) => p(`Foot line ${i}`)).join(''))
  of.rels += `<Relationship Id="rFt" Type="${R}/footer" Target="footer1.xml"/>`
  const v = await open(p('Called', mark(1)) + lines(1, 5), of)
  const [body, notes, footer] = await v.page.evaluate(() =>
    ['.de-page-body', '.de-page-notes', '.de-page .de-hf:last-child'].map((s) => {
      const r = [...document.querySelectorAll(s)].at(-1)!.getBoundingClientRect()
      return { top: r.top, bottom: r.bottom }
    }),
  )
  expect(body!.bottom).toBeLessThanOrEqual(notes!.top + 1)
  expect(notes!.bottom).toBeLessThanOrEqual(footer!.top + 1)
  expect(v.errors).toEqual([])
})

/** what a page shows under each column, and the paper it takes */
const columns = async (v: Viewer) => {
  await v.page.locator('.de-page-notes').first().waitFor()
  return v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((page) => {
      const box = page.getBoundingClientRect()
      const zoom = box.width / 816
      const lines = [...page.querySelectorAll('.de-page-body .de-p')].map((e) => e.getBoundingClientRect())
      return {
        height: Math.round(box.height / zoom),
        feet: [...page.querySelectorAll('.de-page-notes')].map((foot) => {
          const r = foot.getBoundingClientRect()
          const column = r.left - box.left < box.width / 2 ? 0 : 1
          // (no line of its column reaches into it)
          const over = lines.filter((l) => l.left - box.left < box.width / 2 === !column && l.bottom > r.top + 1 && l.top < r.bottom - 1).length
          return { column, notes: foot.querySelectorAll('.de-p').length, over }
        }),
      }
    }),
  )
}

/** the sheets printed: how high each is, and how many are taller than their paper */
const printed = async (v: Viewer) => {
  await v.page.evaluate(() => {
    new MutationObserver((list) => {
      for (const m of list)
        for (const n of m.addedNodes)
          if (n instanceof HTMLIFrameElement) {
            const w = n.contentWindow as Window & typeof globalThis
            w.print = () => {
              ;(window as any).__sheets = [...w.document.querySelectorAll<HTMLElement>('.de-print-page')].map((x) => `${x.style.height}${x.classList.contains('de-print-tall') ? ' tall' : ''}`)
              w.dispatchEvent(new w.Event('afterprint'))
            }
            w.document.execCommand = () => false
          }
    }).observe(document.body, { childList: true, subtree: true })
  })
  await v.menu('Print')
  await v.page.waitForFunction(() => (window as any).__sheets, null, { timeout: 30_000 })
  return v.page.evaluate(() => (window as any).__sheets as string[])
}

const TWO = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/><w:cols w:num="2" w:space="720"/>'

for (const [name, before, note, feet] of [
  ['a mark in the first column', 4, 5, [[0, 5]]],
  ['a mark in the second column', 40, 5, [[1, 5]]],
  ['a note going on under the second column and on the next page', 2, 70, undefined],
] as const)
  test(`two columns: ${name}; the page is as high as its paper, on screen and in print`, async () => {
    const body = lines(1, before) + p('Called', mark(1)) + lines(before + 2, 70)
    const of = parts([Array.from({ length: note }, (_, i) => `Note line ${i}`)], [], { sectPr: TWO })
    const v = await open(body, of)
    // (high enough for both pages to be drawn)
    await v.page.setViewportSize({ width: 1200, height: 2600 })
    await settle(v)
    const seen = await columns(v)
    expect(seen.map((x) => x.height)).toEqual(seen.map(() => 1056))
    expect(seen.flatMap((x) => x.feet.map((f) => f.over))).toEqual(seen.flatMap((x) => x.feet.map(() => 0)))
    if (feet) expect(seen[0]!.feet.map((f) => [f.column, f.notes])).toEqual(feet.map((f) => [...f]))
    else {
      expect(seen[0]!.feet.map((f) => f.column)).toEqual([0, 1])
      expect(seen[1]!.feet.map((f) => f.column)).toEqual([0])
      expect(seen.flatMap((x) => x.feet).reduce((n, f) => n + f.notes, 0)).toBe(70)
    }
    const library = await pdf(body, of)
    const sheets = await printed(v)
    expect(sheets).toEqual(library.map(() => '792pt'))
    expect(v.errors).toEqual([])
  }, 90_000)

/** columns that are not equal, `widths` in twips, on a low page */
const unequal = (widths: number[]) =>
  `<w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/><w:cols w:num="${widths.length}" w:equalWidth="0">${widths.map((w) => `<w:col w:w="${w}" w:space="360"/>`).join('')}</w:cols>`

for (const widths of [[3000, 4000, 2400], [2880, 6000], [6000, 2880]])
  test(`a note going on over columns that are not equal (${widths.join('/')}): as many pages as the PDF has`, async () => {
    // (one paragraph of 150 lines; broken by the file, not by the width of a font)
    const body = p('Called', mark(1) + `<w:r>${'<w:br/><w:t>words</w:t>'.repeat(150)}</w:r>`)
    const of = parts([Array.from({ length: 30 }, (_, i) => `Note line ${i}`)], [], { sectPr: unequal(widths) })
    const v = await open(body, of)
    await v.page.waitForTimeout(3000)
    const count = async () => Number((await v.page.evaluate(() => document.body.innerText.match(/Page \d+ of ([\d,]+)/)![1]!)).replace(/,/g, ''))
    const library = (await pdf(body, of)).length
    expect(await count()).toBe(library)
    expect(v.errors).toEqual([])
  }, 90_000)
