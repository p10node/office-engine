/** A table row that does not fit a page is cut between lines of its cells, on screen and in print as in the PDF (#766) */
import { expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { Paragraph, Table } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart } from '../test/docx-builder'
import { testFont } from '../test/font-builder'
import { docxBlocks, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

// every line 12 pt (16 px): the text area of a letter page holds 54 of them
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
const p = (t: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t>${t}</w:t></w:r></w:p>`
/** one paragraph of `n` lines */
const lines = (n: number, of = 'l') => `<w:p>${Array.from({ length: n }, (_, i) => `<w:r><w:t>${of}${i + 1}</w:t>${i < n - 1 ? '<w:br/>' : ''}</w:r>`).join('')}</w:p>`
const paras = (n: number, of = 'p') => Array.from({ length: n }, (_, i) => p(`${of}${i + 1}`)).join('')
const cell = (c: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${c}</w:tc>`
const row = (cells: string[], trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.map((c) => (c.startsWith('<w:tc>') ? c : cell(c))).join('')}</w:tr>`
// (no borders: on screen they take height and in the PDF none, which moves a line that just fits)
const tbl = (cols: number, ...rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`

const docx = async (body: string, parts = {}) => Buffer.from(await (await bareDocx(body, { pPrDefault: EXACT, ...parts })).arrayBuffer())
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const PICTURE = { files: { 'word/media/p.png': PNG }, rels: `<Relationship Id="rIdPic" Type="${R}/image" Target="media/p.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' }
const SHEET = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
const serve = async (body: string, parts = {}) => {
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${(await docx(body, parts)).toString('base64')}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 3600 } })
  await v.page.waitForTimeout(400)
  return v
}

/** the match Enter in Find has gone to: marked, while the keyboard stays in the field */
const FOUND = () => {
  const r = [...((CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? [])][0]
  const box = r?.getBoundingClientRect()
  return {
    text: r?.toString(),
    line: r?.startContainer.textContent,
    page: r?.startContainer.parentElement!.closest<HTMLElement>('.de-page')?.dataset.page,
    inView: !!box && box.top > 0 && box.bottom < innerHeight,
    inFind: !!document.activeElement?.closest('.de-find'),
  }
}

/** the words (lines) of each page, sorted */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((page) =>
      [...page.querySelectorAll<HTMLElement>('.de-page-body [data-o], .de-page-body .de-head-copy .de-p')].filter((s) => !s.parentElement!.closest('.de-head-copy .de-p') && !s.closest('tr[hidden]')).flatMap((s) => s.innerText.split(/\s+/)).map((w) => w.replace(/\u200b/g, '')).filter(Boolean).sort(),
    ),
  )
const pdf = async (body: string, parts = {}) => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(await docx(body, parts))]))))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const font = testFont({ family: 'Test Em', advance: 300, space: 200 })
  const pages = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: font }]), part: async () => null })
  return pages.map((page) => {
    const out: string[] = []
    const walk = (items: DrawItem[]) => items.forEach((it) => (it.t === 'group' ? walk(it.items) : it.t === 'text' ? out.push(...it.text.split(/\s+/).filter(Boolean)) : undefined))
    walk(page.items)
    return out.sort()
  })
}
/** the pages of the view are those of the PDF; returns the view */
async function asPdf(body: string, parts = {}) {
  const v = await serve(body, parts)
  const want = await pdf(body, parts)
  expect(await shown(v)).toEqual(want)
  // nothing goes past the foot of the text
  const past = await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].flatMap((page) => {
      const b = page.getBoundingClientRect()
      const zoom = b.width / 816
      return [...page.querySelectorAll('.de-page-body .de-p, .de-page-body table')].map((e) => Math.round((e.getBoundingClientRect().bottom - b.top) / zoom)).filter((y) => y > 1056 - 96 + 2)
    }),
  )
  expect(past).toEqual([])
  expect(v.errors).toEqual([])
  return v
}

test('the rows of the issue are cut where the PDF cuts them', async () => {
  const a = await asPdf(paras(30) + tbl(2, row([p('Item'), lines(30)])) + p('After'))
  expect((await shown(a)).length).toBe(2)
  const b = await asPdf(p('Before') + tbl(1, row([lines(120)])) + p('After'))
  expect((await shown(b)).length).toBe(3)
})

test('cells of different heights, many paragraphs and one long one, header rows and a row that may not be cut', async () => {
  await asPdf(paras(40) + tbl(3, row([lines(30, 'a'), paras(9, 'b'), p('c')])) + p('After'))
  await asPdf(paras(44) + tbl(2, row([p('H1'), p('H2')], '<w:tblHeader/>'), row([paras(30, 'a'), lines(40, 'b')]), row([p('z'), p('y')])) + p('After'))
  // cantSplit: the row moves whole; higher than a page it is cut all the same, at the top of one
  await asPdf(paras(40) + tbl(1, row([lines(30)], '<w:cantSplit/>')) + p('After'))
  await asPdf(paras(10) + tbl(1, row([lines(80)], '<w:cantSplit/>')) + p('After'))
  // in a cell a single line may stand alone on a page, as in the PDF
  await asPdf(paras(52) + tbl(1, row([lines(3)])) + p('After'))
  await asPdf(paras(51) + tbl(1, row([lines(3)])) + p('After'))
})

test('a cell goes on at the top of its part: the caret, typing, a selection over the cut, Find, deleting the row', async () => {
  const v = await serve(paras(40) + tbl(2, row([p('Item'), lines(30)]), row([p('next'), p('row')])) + p('After'))
  await v.edit()
  const parts = v.page.locator('.de-page-inner [data-pa="40.0.1.0"]')
  expect(await parts.count()).toBe(2)
  // the last line of the first page, the first of the second
  const last = (await parts.nth(0).innerText()).trim().split('\n').pop()!
  const first = (await parts.nth(1).innerText()).trim().split('\n')[0]
  expect(Number(first.slice(1))).toBe(Number(last.slice(1)) + 1)
  // ↓ from the last line goes into the part on the next page
  await v.selectText(last, 'start')
  await v.page.keyboard.press('ArrowDown')
  await v.page.waitForTimeout(100)
  await v.page.keyboard.type('Q')
  await v.page.waitForTimeout(150)
  expect((await parts.nth(1).innerText()).trim().split('\n')[0]).toContain('Q')
  // a selection from one part into the other, typed over: the lines between are gone, the rest moves up
  await v.page.evaluate(
    ([a, b]) => {
      const root = document.querySelector<HTMLElement>('.de-pages')!
      root.focus()
      const find = (t: string) => {
        const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
        for (let n = w.nextNode(); n; n = w.nextNode()) if (n.textContent!.includes(t)) return [n, n.textContent!.indexOf(t)] as const
        throw new Error(t)
      }
      const [x, i] = find(a!)
      const [y, j] = find(b!)
      getSelection()!.setBaseAndExtent(x, i, y, j)
    },
    [last, 'l27'],
  )
  await v.page.waitForTimeout(150)
  await v.page.keyboard.type('Z')
  await v.page.waitForTimeout(200)
  const text = await v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner [data-pa="40.0.1.0"]')].map((e) => e.textContent).join(''))
  expect(text).toContain('Zl27')
  expect(text).not.toContain(last)
  // the two cells of the cut row, selected together
  await v.page.locator('.de-page-inner [data-pa="40.0.0.0"]').click()
  await v.page.locator('.de-page-inner [data-pa="40.0.1.0"]').first().click({ modifiers: ['Shift'] })
  await v.page.waitForTimeout(150)
  expect(await v.page.locator('.de-page-inner td.de-cell-sel').count()).toBeGreaterThanOrEqual(3)
  // Find goes to a word of the second part
  await v.page.locator('.de-page-inner [data-pa="40.0.0.0"]').click()
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.locator('.de-find input').first().fill('l30')
  await v.page.keyboard.press('Enter')
  await v.page.waitForTimeout(300)
  expect(await v.page.evaluate(FOUND)).toMatchObject({ text: 'l30', inFind: true })
  await v.page.keyboard.press('Escape')
  const saved = (await docxBlocks((await v.save()).bytes)).find((b) => b.t === 'tbl')!
  const got = saved.t === 'tbl' ? saved.rows[0].cells[1].blocks.map((b) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')).join('|') : ''
  expect(got).toContain('Zl27\nl28')
  // the row goes: both its parts
  await v.page.locator('.de-page-inner [data-pa="40.0.0.0"]').click({ button: 'right' })
  await v.page.locator('.de-ctx button, .de-menu button', { hasText: /Delete row/ }).first().click()
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-page-inner [data-pa^="40.0."]').allInnerTexts()).toEqual(['next', 'row'])
  expect(v.errors).toEqual([])
})

test('Enter at the cut and Backspace after it, and a row that grows and shrinks as it is typed in', async () => {
  const v = await serve(paras(48) + tbl(1, row([paras(5, 'c')])) + p('After'))
  await v.edit()
  const at = (t: string) => v.page.evaluate((t) => Number([...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === t)?.closest<HTMLElement>('.de-page')?.dataset.page), t)
  expect([await at('c4'), await at('c5')]).toEqual([1, 1])
  await v.selectText('c5', 'end')
  for (const t of ['c6', 'c7']) {
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type(t)
  }
  await v.page.waitForTimeout(300)
  expect([await at('c4'), await at('c7')]).toEqual([1, 2])
  await v.selectText('c4', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  await v.page.keyboard.type('+')
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-page-inner [data-pa]', { hasText: 'c3+c4' }).count()).toBe(1)
  expect(v.errors).toEqual([])
})

test('a merged cell over a cut row, a nested table, a middle-aligned cell', async () => {
  const merged = tbl(2, row([cell(p('M'), '<w:vMerge w:val="restart"/>'), p('r1')]), row([cell('<w:p/>', '<w:vMerge/>'), lines(30)])) + p('After')
  const v = await serve(paras(40) + merged)
  const got = await shown(v)
  expect(got.length).toBe(2)
  expect(got[1]).toContain('l30')
  expect(got.flat().filter((w) => w === 'l1' || w === 'M').sort()).toEqual(['M', 'l1'])
  const inner = tbl(1, ...Array.from({ length: 20 }, (_, i) => row([p(`n${i + 1}`)])))
  const n = await serve(paras(44) + tbl(2, row([inner + p('end'), cell(p('mid'), '<w:vAlign w:val="center"/>')])) + p('After'))
  const pages = await shown(n)
  expect(pages.length).toBe(2)
  expect(pages.flat().filter((w) => /^n\d+$/.test(w)).length).toBe(20)
  expect(pages[1]).toContain('n20')
  // the cell whose content is all on the first page is in the middle of its part there
  expect(pages[0]).toContain('mid')
  expect([...v.errors, ...n.errors]).toEqual([])
})

test('rows with a height, rows of exact height, text columns, several cuts of one row', async () => {
  // 40 lines asked for, one line of text, after 30: over two pages
  await asPdf(paras(30) + tbl(2, row([p('tall'), p('x')], '<w:trHeight w:val="9600"/>'), row([p('a'), p('b')])) + p('After'))
  // an exact height is not cut: the row moves whole
  await asPdf(paras(40) + tbl(1, row([lines(20)], '<w:trHeight w:val="4800" w:hRule="exact"/>')) + p('After'))
  const two = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/></w:sectPr></w:pPr></w:p>'
  const v = await asPdf(paras(40) + tbl(1, row([lines(150)])) + two)
  expect((await shown(v)).length).toBe(2)
})

test('a picture in a cell that does not fit what is left goes on with the part that follows', async () => {
  const picture = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="2743200"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${R}" r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="914400" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const v = await serve(paras(40) + tbl(2, row([lines(5) + picture + p('below'), lines(30, 'm')])) + p('After'), PICTURE)
  const got = await shown(v)
  expect(got[0]).toContain('l5')
  expect(got[0]).toContain('m14')
  expect(got[0]).not.toContain('below')
  expect(got[1]).toContain('below')
  expect(v.errors).toEqual([])
})

for (const [what, inside] of [['', lines(120)], [', a table in a cell too', `${tbl(1, row([lines(120)]))}${p('end')}`]]) test(`the printed pages are the pages shown, none taller than the paper${what}`, async () => {
  const v = await serve(p('Before') + tbl(1, row([inside])) + p('After'))
  const want = await shown(v)
  await v.page.evaluate(() => {
    ;(window as any).__printed = null
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            const d = w.document
            ;(window as any).__printed = { tall: d.querySelectorAll('.de-print-tall').length, pages: [...d.querySelectorAll('.de-print-page')].map((page) => [...page.querySelectorAll('.de-page-body [data-o], .de-page-body .de-p')].map((e) => e.textContent ?? '').join(' ')) }
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
  await v.page.keyboard.press('ControlOrMeta+p')
  await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
  const out = await v.page.evaluate(() => (window as any).__printed)
  expect(out.tall).toBe(0)
  expect(out.pages.length).toBe(want.length)
  for (let i = 0; i < want.length; i++) for (const w of want[i]) expect(out.pages[i]).toContain(w)
})

test('a right-to-left table is cut as any other, its cells in right-to-left paragraphs too', async () => {
  const rtl = `<w:p><w:pPr><w:bidi/></w:pPr>${Array.from({ length: 30 }, (_, i) => `<w:r><w:rPr><w:rtl/></w:rPr><w:t>b${i + 1}</w:t>${i < 29 ? '<w:br/>' : ''}</w:r>`).join('')}</w:p>`
  const v = await asPdf(paras(40) + tbl(2, row([lines(30, 'a'), rtl])).replace('<w:tblPr>', '<w:tblPr><w:bidiVisual/>') + p('After'))
  expect((await shown(v)).length).toBe(2)
})

test('header rows higher than half a page are not repeated, on screen as in the PDF', async () => {
  for (const n of [20, 40, 52]) await asPdf(tbl(1, row([lines(n, 'h')], '<w:tblHeader/>'), row([lines(100)])) + p('After'))
})

/** the line the caret (the moving end of the selection) is in, its column, and the page */
const spot = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const n = s.focusNode!
    const el = n.nodeType === 1 ? (n as Element) : n.parentElement!
    const t = n.textContent!
    const a = t.lastIndexOf('\n', s.focusOffset - 1) + 1
    const b = t.indexOf('\n', a)
    return `${t.slice(a, b < 0 ? undefined : b)}:${s.focusOffset - a}@${el.closest<HTMLElement>('.de-page')!.dataset.page}`
  })
/** the caret put in the line `word` at column `col` */
const put = async (v: Viewer, word: string, col: number) => {
  await v.page.evaluate(([word, col]) => {
    const root = document.querySelector<HTMLElement>('.de-pages')!
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let x = w.nextNode(); x; x = w.nextNode())
    {
      const m = new RegExp(`(^|\n)${word}(\n|$)`).exec(x.textContent!)
      if (!m) continue
      root.focus()
      getSelection()!.collapse(x, m.index + m[1].length + (col as number))
      return
    }
    throw new Error(`no line ${word}`)
  }, [word, col] as const)
  await v.page.waitForTimeout(80)
}
const press = async (v: Viewer, key: string) => {
  await v.page.keyboard.press(key)
  await v.page.waitForTimeout(80)
  return spot(v)
}

test('the arrows go by the text over a cut row, not from one cell into another', async () => {
  const v = await serve(paras(40, 'q') + tbl(2, row([lines(20, 'a'), lines(30, 'b')]), row([p('next'), p('row')])) + p('After'))
  await v.edit()
  for (const c of ['a', 'b']) {
    for (const col of [0, 2, 3]) {
      for (const shift of ['', 'Shift+']) {
        await put(v, `${c}14`, col)
        expect(await press(v, `${shift}ArrowDown`)).toBe(`${c}15:${col}@2`)
        expect(await press(v, `${shift}ArrowDown`)).toBe(`${c}16:${col}@2`)
        expect(await press(v, `${shift}ArrowUp`)).toBe(`${c}15:${col}@2`)
        expect(await press(v, `${shift}ArrowUp`)).toBe(`${c}14:${col}@1`)
        await put(v, `${c}15`, col)
        expect(await press(v, `${shift}ArrowUp`)).toBe(`${c}14:${col}@1`)
      }
    }
    for (const shift of ['', 'Shift+']) {
      await put(v, `${c}14`, 3)
      expect(await press(v, `${shift}ArrowRight`)).toBe(`${c}15:0@2`)
      expect(await press(v, `${shift}ArrowLeft`)).toBe(`${c}14:3@1`)
    }
  }
  // the selection stays in its cell: what Delete takes is B's
  await put(v, 'b14', 0)
  await press(v, 'Shift+ArrowDown')
  await v.page.keyboard.press('Delete')
  await v.page.waitForTimeout(400)
  const table = (await docxBlocks((await v.save()).bytes)).find((b) => b.t === 'tbl') as Table
  const [a, b] = table.rows[0].cells.map((c) => paraText(c.blocks[0] as Paragraph))
  expect(a).toContain('a14\na15\n')
  expect(b).toContain('b13\nb15\n')
  expect(v.errors).toEqual([])
})

test('the arrows at a cut between paragraphs of a cell, and past a cell that ends before the cut', async () => {
  // A: 16 paragraphs, B: 30; the cut is after the 14th line
  const v = await serve(paras(40, 'q') + tbl(2, row([paras(16, 'a'), paras(30, 'b')]), row([p('next'), p('row')])) + p('After'))
  await v.edit()
  for (const [from, col, key, want] of [
    ['a14', 1, 'ArrowDown', 'a15:1@2'],
    ['a15', 1, 'ArrowUp', 'a14:1@1'],
    ['b14', 1, 'ArrowDown', 'b15:1@2'],
    ['b15', 1, 'ArrowUp', 'b14:1@1'],
    ['a14', 3, 'ArrowRight', 'a15:0@2'],
    ['a15', 0, 'ArrowLeft', 'a14:3@1'],
    ['b14', 3, 'ArrowRight', 'b15:0@2'],
    ['b15', 0, 'ArrowLeft', 'b14:3@1'],
    // the end of one cell and the start of the next
    ['a16', 3, 'ArrowRight', 'b1:0@1'],
    ['b1', 0, 'ArrowLeft', 'a16:3@2'],
    // below a cell, the cell of the next row
    ['a16', 1, 'ArrowDown', 'next:1@2'],
    ['next', 1, 'ArrowUp', 'a16:1@2'],
    ['b30', 1, 'ArrowDown', 'row:1@2'],
    ['row', 1, 'ArrowUp', 'b30:1@2'],
    ['b30', 3, 'ArrowRight', 'next:0@2'],
  ] as const) {
    await put(v, from, col)
    expect([from, key, await press(v, key)]).toEqual([from, key, want])
  }
  // A ends before the cut: below it is the next row, above that row is A's end
  const w = await serve(paras(40, 'q') + tbl(2, row([paras(3, 'a'), paras(30, 'b')]), row([p('next'), p('row')])) + p('After'))
  await w.edit()
  for (const [from, key, want] of [['a3', 'ArrowDown', 'next:1@2'], ['next', 'ArrowUp', 'a3:1@1']] as const) {
    await put(w, from, 1)
    expect([from, key, await press(w, key)]).toEqual([from, key, want])
  }
  expect(v.errors).toEqual([])
})

/** how far past the foot of its page's text the page's content goes, for each page that does */
const overflows = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].flatMap((page) => {
      const b = page.getBoundingClientRect()
      const zoom = b.width / 816
      return [...page.querySelectorAll('.de-page-body .de-p, .de-page-body table')].map((e) => Math.round((e.getBoundingClientRect().bottom - b.top) / zoom)).filter((y) => y > 1056 - 96 + 2)
    }),
  )

test('a nested table is not cut where one of its merged cells is', async () => {
  const merged = (i: number, n: number) => (i === 0 ? `<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${paras(n, 'm')}</w:tc>` : i < n ? '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>' : cell(p(`n${i}`)))
  for (const [n, rows] of [[30, 30], [10, 40]]) {
    const v = await serve(paras(30) + tbl(1, row([tbl(2, ...Array.from({ length: rows }, (_, i) => row([merged(i, n), p(`r${i + 1}`)]))) + p('z')])) + p('After'))
    expect(await overflows(v)).toEqual([])
    expect((await shown(v)).flat().filter((w) => /^[mr]\d+$/.test(w)).length).toBe(n + rows)
    expect(v.errors).toEqual([])
  }
})

/** a table for the cell of another one (half as wide) */
const inner = (cols: number, ...rows: string[]) => tbl(cols, ...rows).replaceAll('w:w="4000"', 'w:w="1700"')

test('the rows of a table in a cell are cut as the PDF cuts them: a long text, several cells, a row that may not be cut, a merged cell, a table in that one (#1937)', async () => {
  const end = p('end')
  const v = await asPdf(p('Before') + tbl(2, row([inner(1, row([lines(120)])) + end, p('x')]), row([p('a'), p('b')])) + p('After'))
  expect((await shown(v)).map((page) => page.filter((w) => /^l/.test(w)).length)).toEqual([53, 54, 13])
  const several = await asPdf(paras(40) + tbl(1, row([p('top') + inner(2, row([lines(5, 'a'), p('b')]), row([lines(12, 'c'), paras(9, 'd')]), row([lines(4, 'e'), p('f')])) + end])) + p('After'))
  expect((await shown(several)).map((page) => [page.filter((w) => /^c\d/.test(w)).length, page.filter((w) => /^d\d/.test(w)).length])).toEqual([[8, 8], [4, 1]])
  const whole = await asPdf(paras(48) + tbl(1, row([inner(1, row([lines(3)]), row([lines(8, 'm')], '<w:cantSplit/>')) + end])) + p('After'))
  expect((await shown(whole)).map((page) => [page.includes('l3'), page.includes('m1')])).toEqual([[true, false], [false, true]])
  await asPdf(paras(40) + tbl(1, row([inner(2, row([cell(p('M'), '<w:vMerge w:val="restart"/>'), p('r')]), row([cell('<w:p/>', '<w:vMerge/>'), lines(30)])) + end])) + p('After'))
  const deep = await asPdf(paras(30) + tbl(1, row([inner(2, row([p('a'), inner(1, row([lines(20)]), row([lines(70, 'm')])) + end])) + p('z')])) + p('After'))
  expect((await shown(deep)).map((page) => page.filter((w) => /^m/.test(w)).length)).toEqual([4, 54, 12])
})

test('beside a table in a cell that is cut: typing above it moves the cut, Undo moves it back, Find goes to the part, and the file keeps it (#1937)', async () => {
  const v = await serve(paras(40) + tbl(2, row([p('above') + inner(1, row([lines(30)])) + p('below'), p('side')])) + p('After'))
  const parts = async () => (await shown(v)).map((page) => page.filter((w) => /^l\d/.test(w)).length)
  await v.edit()
  expect(await parts()).toEqual([13, 17])
  await put(v, 'above', 5)
  // (it is not edited itself: the arrows go past it)
  expect([await press(v, 'ArrowDown'), await press(v, 'ArrowUp')]).toEqual(['below:5@2', 'above:5@1'])
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('more')
  await v.page.waitForTimeout(300)
  expect([await parts(), await spot(v), await overflows(v)]).toEqual([[10, 20], 'more:4@1', []])
  for (let i = 0; i < 4; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect([await parts(), await spot(v)]).toEqual([[13, 17], 'above:5@1'])
  await v.page.keyboard.press('ControlOrMeta+f')
  for (const [word, page] of [['l7', '1'], ['l27', '2']]) {
    await v.page.locator('.de-find input').first().fill(word)
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(300)
    expect(await v.page.evaluate(FOUND)).toMatchObject({ text: word, page, inView: true })
  }
  await v.page.keyboard.press('Escape')
  await put(v, 'below', 5)
  await v.page.keyboard.type('!')
  const table = (await docxBlocks((await v.save()).bytes)).find((b) => b.t === 'tbl') as Table
  const [above, kept, below] = table.rows[0].cells[0].blocks
  expect([paraText(above as Paragraph), paraText((kept as Table).rows[0].cells[0].blocks[0] as Paragraph).split('\n').length, paraText(below as Paragraph)]).toEqual(['above', 30, 'below!'])
  expect(v.errors).toEqual([])
})

test('the pages come to rest where a text turns out not to be one to cut, in rows that are measured again together', async () => {
  // (the lines of a text that ends with two empty ones are not told apart)
  const texts = [lines(24, 'a').replace('</w:p>', '<w:r><w:br/><w:br/></w:r></w:p>'), lines(22, 'b'), lines(10, 'c'), lines(40, 'd')]
  // the rows of a table in a cell; and rows that a merged cell joins
  const joined = (x: string, i: number) => row([cell(i ? '<w:p/>' : p('M'), i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>'), x])
  for (const body of [tbl(1, row([inner(1, ...texts.map((x) => row([x]))) + p('end')])), tbl(2, ...texts.map(joined))]) {
    const v = await serve(paras(44) + body + p('z'))
    expect((await shown(v)).flat().filter((w) => /^[a-d]\d/.test(w)).length).toBe(96)
    expect(await overflows(v)).toEqual([])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('a selection from one part of a cell to the other does not show the cells between as selected', async () => {
  const v = await serve(paras(40, 'q') + tbl(2, row([lines(20, 'a'), lines(30, 'b')]), row([p('next'), p('row')])) + p('After'))
  await v.edit()
  const marked = async (from: string, to: string) => {
    await put(v, from, 0)
    for (let k = 0; k < 8 && !(await spot(v)).startsWith(`${to}:`); k++) await press(v, 'Shift+ArrowDown')
    await v.page.waitForTimeout(150)
    return v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-pages td.de-unmarked')].map((td) => `${td.dataset.ci}:${getComputedStyle(td.querySelector('.de-p') ?? td, '::selection').backgroundColor}`))
  }
  // B's part on page 1 to its part on page 2: A's parts (the second is between them in the DOM) are not marked
  expect(await marked('b13', 'b16')).toEqual(['0:rgba(0, 0, 0, 0)', '0:rgba(0, 0, 0, 0)'])
  await put(v, 'b13', 0)
  await v.page.waitForTimeout(150)
  expect(await v.page.locator('.de-pages td.de-unmarked').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('tracked changes, comments and links in cells that are cut', async () => {
  const by = 'w:id="9" w:author="Eve" w:date="2026-01-01T00:00:00Z"'
  const t = (s: string) => `<w:r><w:t>${s}</w:t></w:r>`
  const br = '<w:r><w:br/></w:r>'
  const mark = (i: number) =>
    i === 13 ? `<w:commentRangeStart w:id="1"/>${t(`c${i}`)}` : i === 16 ? `${t(`c${i}`)}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`
    : i === 14 ? `<w:ins ${by}>${t(`i${i}`)}</w:ins>` : i === 15 ? `<w:del ${by}><w:r><w:delText>d${i}</w:delText></w:r></w:del>` : i === 17 ? `<w:hyperlink r:id="rL">${t(`l${i}`)}</w:hyperlink>` : t(`x${i}`)
  const long = `<w:p>${Array.from({ length: 30 }, (_, i) => mark(i + 1)).join(br)}</w:p>`
  const comments = `<?xml version="1.0"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="1" w:author="Eve"><w:p>${t('note')}</w:p></w:comment></w:comments>`
  const v = await serve(paras(40) + tbl(1, row([long])) + p('After'), {
    files: { 'word/comments.xml': new TextEncoder().encode(comments) },
    rels: `<Relationship Id="rC" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rL" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`,
    types: '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
  })
  const words = (await shown(v)).map((page) => page.filter((w) => /^[xcidl]\d+$/.test(w)).length)
  expect(words[0] + words[1]).toBe(30)
  expect(await overflows(v)).toEqual([])
  const inner = v.page.locator('.de-page-inner')
  // one of each on the page it falls on, and the comment on both sides of the cut
  expect([await inner.locator('[data-tc="ins"]').count(), await inner.locator('[data-tc="del"]').count()]).toEqual([1, 1])
  expect(await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-cm]')].map((e) => Number(e.closest<HTMLElement>('.de-page')!.dataset.page)))).toEqual(expect.arrayContaining([1, 2]))
  await v.edit()
  await put(v, 'x18', 3)
  await v.page.keyboard.type('!')
  await v.page.waitForTimeout(300)
  expect(await spot(v)).toBe('x18!:4@2')
  const table = (await docxBlocks((await v.save()).bytes)).find((b) => b.t === 'tbl') as Table
  const runs = (table.rows[0].cells[0].blocks[0] as Paragraph).runs
  expect(runs.some((r) => r.t === 'text' && r.href === 'https://example.com/' && r.text === 'l17')).toBe(true)
  expect(runs.filter((r) => r.t === 'text' && r.tc).length).toBe(2)
  expect(v.errors).toEqual([])
})

for (const nested of [false, true]) test(`what a page knows goes by the part of a cut row a paragraph is in${nested ? ', in a table in a cell too' : ''}: headings in the header and footer, footnotes restarting on each page`, async () => {
  const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const styleref = (more: string, result: string) => `<w:p>${chr('begin')}<w:r><w:instrText xml:space="preserve"> STYLEREF "heading 1" ${more}</w:instrText></w:r>${chr('separate')}<w:r><w:t>${result}</w:t></w:r>${chr('end')}</w:p>`
  const head = (t: string) => p(t, '<w:pStyle w:val="Heading1"/>')
  const noted = (t: string, id: number) => `<w:p><w:r><w:t>${t}</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r></w:p>`
  // a page holds less than the 40 lines of the one row: `second` and its note are on the next
  const inCell = noted('first', 1) + paras(30) + head('Beta') + noted('second', 2) + paras(3, 'q')
  const v = await serve(head('Alpha') + tbl(1, row([nested ? tbl(1, row([p('top')]), row([inCell])) + p('end') : inCell])) + p('After'), {
    styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>',
    files: { 'word/header1.xml': wordPart('hdr', styleref('', 'x')), 'word/footer1.xml': wordPart('ftr', styleref('\\l ', 'x')) },
    rels: `<Relationship Id="rH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rF" Type="${R}/footer" Target="footer1.xml"/>`,
    sectPr: '<w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/><w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr><w:pgSz w:w="12240" w:h="8640"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="360" w:footer="360" w:gutter="0"/>',
  })
  await v.page.waitForTimeout(500)
  expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page')].map((page) => [...page.querySelectorAll('.de-hf')].map((e) => e.textContent).join(' / ')))).toEqual(['Alpha / Alpha', 'Beta / Beta'])
  expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((e) => e.textContent!).filter((t) => /^(first|second)/.test(t)))).toEqual(['first1', 'second1'])
  expect(v.errors).toEqual([])
})

test('the first Enter in Find goes to a match in the second part of a cut row; a hidden paragraph there has none', async () => {
  const off = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>needle unseen</w:t></w:r></w:p>'
  const v = await serve(p('Start') + tbl(1, row([paras(70) + off + p('needle here') + paras(3, 'q')])), {})
  await v.page.setViewportSize({ width: 1400, height: 900 })
  await v.selectText('Start', 'end')
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.locator('.de-find input').first().fill('needle')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 1')
  await v.page.locator('.de-find input').first().press('Enter')
  await v.page.waitForTimeout(300)
  expect(await v.page.evaluate(FOUND)).toEqual({ text: 'needle', line: 'needle here', page: '2', inView: true, inFind: true })
  expect(v.errors).toEqual([])
})

const drawing = (rot = '') => `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="1828800"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${R}" r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${rot}><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const AUTO = '<w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>'
/** paragraphs with no character in them that the caret can be beside */
const WITHOUT_TEXT: [string, string][] = [
  ['a picture', `<w:p>${AUTO}${drawing()}</w:p>`],
  ['a picture in a line of an exact height', `<w:p>${drawing()}</w:p>`],
  ['a turned picture', `<w:p>${AUTO}${drawing(' rot="5400000"')}</w:p>`],
  ['a formula', `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>y</m:t></m:r></m:oMath></w:p>`],
  ['a field drawn as one object', '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'],
  ['a content control', '<w:p><w:sdt xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:sdtPr><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>\u2610</w:t></w:r></w:sdtContent></w:sdt></w:p>'],
  ['a text box', `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:40pt"><v:textbox><w:txbxContent>${p('boxed')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`],
  ['nothing', '<w:p/>'],
]

/** the paragraph of the body's table the caret is in, as `cell.paragraph` */
const inPara = (v: Viewer) =>
  v.page.evaluate(() => {
    const n = getSelection()!.focusNode!
    return (n.nodeType === 1 ? (n as Element) : n.parentElement!).closest<HTMLElement>('[data-pa]')?.dataset.pa!.split('.').slice(2).join('.')
  })
/** the caret after the first character of the line that reads `word` */
const caretIn = (v: Viewer, word: string) =>
  v.page.evaluate((word) => {
    const root = document.querySelector<HTMLElement>('.de-pages')!
    const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let t = walk.nextNode(); t; t = walk.nextNode()) {
      const m = new RegExp(`\\b${word}\\b`).exec(t.textContent!)
      if (!m) continue
      root.focus()
      getSelection()!.collapse(t, m.index + 1)
      return
    }
    throw new Error(`no ${word}`)
  }, word)
/** the paragraphs the caret goes through, from `word`, by the keys */
const through = async (v: Viewer, word: string, keys: string[]) => {
  await caretIn(v, word)
  await v.page.waitForTimeout(100)
  const seen: (string | undefined)[] = []
  for (const key of keys) {
    await v.page.keyboard.press(key)
    await v.page.waitForTimeout(80)
    seen.push(await inPara(v))
  }
  return seen
}

for (const [what, x] of WITHOUT_TEXT)
  test(`arrows stay in the cell of a cut row past a paragraph that holds ${what}`, async () => {
    // A goes on to page 2 with the paragraph in question first there; B has it as the last one of page 1
    const tall = what.includes('picture')
    const [an, bn] = tall ? [3, 6] : [8, 7]
    const body = paras(46, 'q') + tbl(2, row([lines(an, 'a') + x + lines(12, 'c'), lines(bn, 'b') + x + paras(20, 'd')])) + p('z')
    const v = await serve(body, PICTURE)
    await v.edit()
    await v.page.waitForTimeout(500)
    const where = await v.page.evaluate(() => [...document.querySelectorAll('.de-page')].map((page) => [...page.querySelectorAll<HTMLElement>('td [data-pa]')].map((e) => e.dataset.pa!.split('.').slice(2).join('.'))))
    expect(where[0].filter((pa) => pa.startsWith('0.'))).toContain('0.0')
    expect(where[1]).toContain('0.2')
    expect(await through(v, `a${an}`, ['ArrowDown', 'ArrowDown'])).toEqual(['0.1', '0.2'])
    expect(await through(v, 'c1', ['ArrowUp', 'ArrowUp'])).toEqual(['0.1', '0.0'])
    expect(await through(v, `b${bn}`, ['ArrowDown', 'ArrowDown'])).toEqual(['1.1', '1.2'])
    expect(await through(v, 'd1', ['ArrowUp', 'ArrowUp'])).toEqual(['1.1', '1.0'])
    expect(await through(v, `a${an}`, ['Shift+ArrowDown', 'Shift+ArrowDown'])).toEqual(['0.1', '0.2'])
    expect(v.errors).toEqual([])
  })

test('a plain arrow with a selection goes from the end it points to, inside its cell of a cut row', async () => {
  const body = paras(40, 'q') + tbl(2, row([lines(30, 'a'), lines(30, 'b')])) + p('z')
  const v = await serve(body)
  await v.edit()
  await v.page.waitForTimeout(400)
  /** the last line of what page 1 shows of cell A */
  const last = 'a14'
  /** whether nothing is selected, the line the caret is in, and the paragraph */
  const focus = async () => [
    await v.page.evaluate(() => {
      const s = getSelection()!
      const p = s.focusNode!.parentElement!.closest<HTMLElement>('[data-pa]')!
      const r = document.createRange()
      r.setStart(p, 0)
      r.setEnd(s.focusNode!, s.focusOffset)
      const at = r.toString().length
      const line = [...p.textContent!.matchAll(/a\d+/g)].find((m) => at >= m.index && at <= m.index + m[0].length)?.[0]
      return [s.isCollapsed, line] as const
    }),
    await inPara(v),
  ]
  await caretIn(v, last)
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('Shift+ArrowRight')
  await v.page.keyboard.press('ArrowDown')
  await v.page.waitForTimeout(100)
  expect(await focus()).toEqual([[true, 'a15'], '0.0'])
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('Shift+ArrowRight')
  await v.page.keyboard.press('ArrowUp')
  await v.page.waitForTimeout(100)
  expect(await focus()).toEqual([[true, 'a14'], '0.0'])
  expect(v.errors).toEqual([])
})

const exactRow = (t: string, trPr = '') => row([p(t), p(`${t}b`)], `<w:trHeight w:val="400" w:hRule="exact"/>${trPr}`)

test('a cut row in a table with exact and hidden rows; the arrows go from it into the exact row below', async () => {
  const body = paras(30) + tbl(2, exactRow('top'), row([p('gone'), p('goneb')], '<w:hidden/>'), row([lines(40, 'a'), lines(40, 'c')]), row([p('unseen'), p('unseenb')], '<w:hidden/>'), exactRow('under')) + p('After')
  const v = await asPdf(body)
  expect((await shown(v)).map((page) => [page.includes('a1'), page.includes('a40')])).toEqual([[true, false], [false, true]])
  await v.edit()
  await v.page.waitForTimeout(400)
  await caretIn(v, 'a40')
  await v.page.keyboard.press('ArrowDown')
  await v.page.waitForTimeout(100)
  expect(await v.page.evaluate(() => getSelection()!.focusNode!.parentElement!.closest('[data-pa]')!.textContent)).toBe('under')
  expect(v.errors).toEqual([])
})

test('a row with turned text is not cut', async () => {
  const turned = cell(p('Turned'), '<w:textDirection w:val="btLr"/>')
  const v = await asPdf(paras(40) + tbl(2, row([lines(30, 'a'), turned])) + p('After'))
  expect((await shown(v)).map((page) => [page.includes('a1'), page.includes('a30')])).toEqual([[false, false], [true, true]])
})

test('a cut row in equal columns, after a column break, under a framed paragraph', async () => {
  const two = { sectPr: `${SHEET}<w:cols w:num="2" w:space="720"/>` }
  const narrow = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`
  const long = narrow(row([lines(80, 'a'), lines(80, 'c')])) + p('After')
  const columns = await asPdf(paras(30) + long, two)
  expect((await shown(columns))[0]).toContain('a1')
  await columns.ctx.close()
  await (await asPdf(paras(10) + '<w:p><w:r><w:br w:type="column"/></w:r></w:p>' + long, two)).ctx.close()
  const side = 'w:val="single" w:sz="24" w:space="4"'
  const framed = p('framed', `<w:pBdr><w:top ${side}/><w:left ${side}/><w:bottom ${side}/><w:right ${side}/></w:pBdr>`)
  await asPdf(paras(30) + framed + tbl(2, row([lines(60, 'a'), lines(60, 'c')])) + p('After'))
})

test('columns of unequal widths: the row is not cut, and every line is there once', async () => {
  const v = await serve(paras(30) + tbl(1, row([lines(30, 'a')])) + p('After'), { sectPr: `${SHEET}<w:cols w:num="2" w:equalWidth="0"><w:col w:w="5000" w:space="720"/><w:col w:w="3640"/></w:cols>` })
  await v.page.waitForTimeout(600)
  const all = (await shown(v)).flat()
  expect(all.filter((w) => /^a\d+$/.test(w)).length).toBe(30)
  expect(await v.page.evaluate(() => document.querySelectorAll('.de-page-body tr[data-tr="30.0"]').length)).toBe(1)
  expect(v.errors).toEqual([])
})

test('line numbers beside the lines that follow a cut row', async () => {
  const v = await serve(paras(30) + tbl(1, row([lines(40, 'a')])) + paras(3, 'after'), { sectPr: `${SHEET}<w:lnNumType w:countBy="1" w:restart="newPage"/>` })
  await v.page.waitForTimeout(600)
  const off = await v.page.evaluate(() => {
    const page = document.querySelectorAll('.de-page')[1]
    const tops = [...page.querySelectorAll('.de-page-body > .de-p')].map((e) => e.getBoundingClientRect().top)
    const numbers = [...page.querySelectorAll('.de-line-nos > span')].map((e) => e.getBoundingClientRect().top)
    return [tops.length, numbers.length, ...tops.map((y, i) => Math.abs(y - numbers[i]) < 4)]
  })
  expect(off).toEqual([3, 3, true, true, true])
  expect(v.errors).toEqual([])
})

test('a table whose cells stand apart is cut as in the PDF, and no row ends below the text area', async () => {
  const apart = (rows: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblCellSpacing w:w="60" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`
  const bodies = [
    paras(40) + apart(row([lines(30, 'a'), lines(20, 'b')]) + row([lines(70, 'c'), p('d1') + lines(40, 'e')]) + row([p('f'), p('g')])) + p('z'),
    paras(30) + apart(Array.from({ length: 12 }, (_, i) => row([lines(4, `r${i + 1}x`), lines(2, `r${i + 1}y`)])).join('')) + p('z'),
    paras(20) + apart(row([p('h1'), p('h2')], '<w:tblHeader/>') + row([lines(100, 'a'), lines(3, 'b')]) + row([p('f'), p('g')])) + p('z'),
    paras(30) + tbl(2, row([apart(row([lines(8, 'a'), p('b')]) + row([lines(70, 'c'), lines(5, 'd')]) + row([lines(4, 'e'), p('f')])) + p('end'), p('g')])) + p('z'),
  ]
  for (const body of bodies) {
    const v = await serve(body)
    expect(await shown(v)).toEqual(await pdf(body))
    const low = await v.page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].flatMap((page) => {
        const b = page.getBoundingClientRect()
        const zoom = b.width / 816
        // (rows and lines: under the last row of a part is the table's own empty spacing, which takes no room)
        return [...page.querySelectorAll('.de-page-body .de-p, .de-page-body tr')].map((e) => Math.round((e.getBoundingClientRect().bottom - b.top) / zoom)).filter((y) => y > 1056 - 96 + 1)
      }),
    )
    expect(low).toEqual([])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})
