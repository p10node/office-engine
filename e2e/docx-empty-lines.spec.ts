/** Empty lines within a paragraph (Shift+Enter several times) where a page ends: on screen as in the PDF */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Paragraph } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart, type DocxParts } from '../test/docx-builder'
import { testFont } from '../test/font-builder'
import { docxBlocks, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

// every line 12 pt (16 px): the text area of a letter page holds 54 of them
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
const LETTER = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const BR = '<w:br/>'
/** a run; `/` in it is a line break */
const r = (s: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${s.split(/(?=\/)|(?<=\/)/).map((x) => (x === '/' ? BR : `<w:t xml:space="preserve">${x}</w:t>`)).join('')}</w:r>`
/** the result of a field: one object, kept whole over its lines */
const field = (s: string) => `<w:fldSimple w:instr=" REF x ">${r(s)}</w:fldSimple>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const many = (n: number, f: (i: number) => string) => Array.from({ length: n }, (_, i) => f(i)).join('')
/** `n` lines of text with a break after each but the last */
const lines = (n: number, of: string) => r(many(n, (i) => `${of}${i + 1}${i < n - 1 ? '/' : ''}`))
const filler = (n: number) => many(n, (i) => p(r(`p${i + 1}`)))
const cell = (x: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${x}</w:tc>`
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
const tbl = (cols: number, ...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`
const note = (x: string): DocxParts => ({
  files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${x}</w:footnote>`) },
  rels: `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/>`,
})
const MARK = '<w:r><w:footnoteReference w:id="1"/></w:r>'

const docx = async (body: string, parts: DocxParts = {}) => Buffer.from(await (await bareDocx(body, { pPrDefault: EXACT, ...parts })).arrayBuffer())
async function open(body: string, parts: DocxParts = {}, setup?: (v: Viewer) => Promise<unknown>) {
  const src = `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${(await docx(body, parts)).toString('base64')}`
  const v = await viewer({ src, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1100, height: 3600 }, setup })
  await v.page.waitForTimeout(400)
  return v
}

/** the lines of each page, its notes after its text; an empty one is `-` */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((page) =>
      [...page.querySelectorAll<HTMLElement>('.de-page-body .de-p, .de-page-notes .de-p')].flatMap((e) => {
        const text = e.innerText.replace(/[\u200b\ufeff]/g, '')
        // (the break at the end of a part ends its last line)
        return (e.dataset.to ? text.replace(/\n$/, '') : text).split('\n').map((x) => x.trim() || '-')
      }),
    ),
  )
/** the text of each page of the PDF */
async function pdf(body: string, parts: DocxParts = {}) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(await docx(body, parts))]))))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const pages = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 300, space: 200 }) }]), part: async () => null })
  const texts = (items: DrawItem[]): string[] => items.flatMap((it) => (it.t === 'group' ? texts(it.items) : it.t === 'text' ? [it.text.trim()] : []))
  return pages.map((page) => texts(page.items).join(''))
}
/** the text of each page on screen */
const text = (pages: string[][]) => pages.map((lines) => lines.filter((x) => x !== '-').join(''))
/** the height of each page beside that of its paper: 1, unless what cannot be cut is longer */
const heights = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((page) => {
      const b = page.getBoundingClientRect()
      return Math.round((b.height / b.width / (11 / 8.5)) * 100) / 100
    }),
  )

test('each line of a paragraph starts where it is seen to: empty ones, and text kept whole that goes over several', async () => {
  const sym = '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>'
  const del = '<w:del w:id="1" w:author="a"><w:r><w:br/></w:r></w:del>'
  const link = `<w:hyperlink w:anchor="x">${r('li//nk')}</w:hyperlink>`
  const cases: [string, string][] = [
    // at the start, in the middle, at the end, and nothing but breaks
    [r('//one'), '/|/|one'],
    [r('one//two'), 'one/|/|two'],
    [r('one///two//three'), 'one/|/|/|two/|/|three'],
    [r('one//'), 'one/|/|'],
    [r('one////'), 'one/|/|/|/|'],
    [r('///'), '/|/|/|'],
    // in runs cut at the breaks
    [r('one') + r('/') + r('/') + r('two'), 'one/|/|two'],
    [r('one/') + r('/two') + r('//') + r('/three'), 'one/|/|two/|/|/|three'],
    [r('one', '<w:b/>') + r('/', '<w:sz w:val="12"/>') + r('/', '<w:vertAlign w:val="superscript"/>') + r('two', '<w:i/>'), 'one/|/|two'],
    // beside what is not text
    [r('//') + field('1') + r('//') + field('2') + r('//'), '/|/|o/|/|o/|/|'],
    [r('one//') + sym + r('//two'), 'one/|/|o/|/|two'],
    [`${r('one//')}<w:r><w:tab/></w:r>${r('two')}<w:r><w:tab/></w:r>${r('//')}`, 'one/|/|>two>/|/|'],
    [r('one/') + del + r('/two') + del + r('/'), 'one/|/|/|two/|/|'],
    [link + r('//two'), 'li/|/|nk/|/|two'],
    [r('one/') + r('hidden', '<w:vanish/>') + r('/two'), 'one/|o/|two'],
    // the result of a field is one object: nothing starts at the lines within it
    [r('one/') + field('a/b/c') + r(' two//three'), 'one/|o two/|/|three'],
    [r('one/') + field('a//') + r('/two'), 'one/|o|/|two'],
    // from right to left
    [`<w:pPr><w:bidi/></w:pPr>${r('אב//גד//', '<w:rtl/>')}`, 'אב/|/|גד/|/|'],
  ]
  const v = await open(cases.map(([x]) => p(x)).join(''), { sectPr: '<w:pgSz w:w="12240" w:h="31000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400"/>' })
  const got = await v.page.evaluate(async (file) => {
    const { paraLines, lineStarts } = (await import(file)) as { paraLines(el: HTMLElement): { ys: number[] }; lineStarts(el: HTMLElement, ys: number[]): number[] | undefined }
    return [...document.querySelectorAll<HTMLElement>('.de-page-body .de-p')].map((el) => {
      const { ys } = paraLines(el)
      const at = lineStarts(el, ys)
      if (at?.length !== ys.length - 1) return 'none'
      // (an object is `o`, a tab `>`, a break `/`; what is not drawn is `.`)
      const chars: string[] = []
      for (const sp of el.querySelectorAll<HTMLElement>('[data-o]:not([data-empty])')) [...(sp.hasAttribute('data-obj') ? 'o' : sp.textContent!)].forEach((c, i) => (chars[Number(sp.dataset.o) + i] = c === '\n' ? '/' : c === '\t' ? '>' : c))
      const text = Array.from(chars, (c) => c ?? '.').join('')
      return at.map((o, i) => text.slice(o, at[i + 1])).join('|')
    })
  }, `/@fs${import.meta.dir}/../src/react/docx/measure.ts`)
  expect(got).toEqual(cases.map((c) => c[1]))
  expect(v.errors).toEqual([])
})

test('a page end after an empty line leaves no letter of the line below it, in the text, a cell and a note', async () => {
  const para = p(r('one/two//four/five/six'))
  // (the empty line is the 54th, the last one of the page)
  for (const body of [filler(51) + para, filler(51) + tbl(1, row(cell(para)))]) {
    const v = await open(body)
    const pages = await shown(v)
    expect(text(pages)).toEqual(await pdf(body))
    expect([pages[0].slice(-3), pages[1]]).toEqual([['one', 'two', '-'], ['four', 'five', 'six']])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
  // notes longer than the page has room for, with an empty line after each line; one begins a line further down
  for (const lead of ['', '/']) {
    const body = p(r('called'), MARK) + filler(4)
    const parts = note(p(r(lead + many(60, (i) => `n${i + 1}//`))))
    const v = await open(body, parts)
    expect(text(await shown(v))).toEqual(await pdf(body, parts))
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('a paragraph longer than a page that ends with empty lines goes over as many pages as it takes', async () => {
  for (const end of ['', '/', '//', '///']) {
    const body = p(lines(120, 'l') + r(end || ' ')) + p(r('after'))
    const v = await open(body)
    expect(text(await shown(v))).toEqual(await pdf(body))
    expect(await heights(v)).toEqual([1, 1, 1])
    await v.ctx.close()
  }
})

test('so does one with a run in it that is kept whole over several lines: the page ends before or after that', async () => {
  // (the page would end within it)
  const kept = field(`/${many(6, (i) => `k${i + 1}${i < 5 ? '/' : ''}`)}`)
  const v = await open(p(lines(50, 'l'), kept, r('/'), lines(60, 'm')), { sectPr: `${LETTER}<w:lnNumType w:countBy="1" w:restart="continuous"/>` })
  const pages = await shown(v)
  expect(await heights(v)).toEqual([1, 1, 1])
  // (each of its lines has its number all the same)
  expect(await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-line-nos span')].map((e) => Number(e.dataset.n)))).toEqual(Array.from({ length: 116 }, (_, i) => i + 1))
  expect(pages[0].at(-1)).toBe('l49')
  expect(pages[1].slice(0, 9)).toEqual(['l50', 'k1', 'k2', 'k3', 'k4', 'k5', 'k6', 'm1', 'm2'])
  expect(pages.flat().filter((w) => /^m\d/.test(w)).length).toBe(60)
  expect(v.errors).toEqual([])
})

/** rows of a table, the first column of which is one merged cell */
const joined = (x: string, i: number) => row(cell(i ? '<w:p/>' : p(r('M')), i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>'), cell(p(x)))

test('a document with empty lines at the end of a text in a table is shown, also where its rows are read again together', async () => {
  const texts = [lines(24, 'a') + r('//'), lines(22, 'b'), lines(10, 'c'), lines(40, 'd')]
  // (without the width of a column the table is measured whole)
  for (const body of [tbl(2, ...texts.map(joined)), tbl(1, ...texts.map((x) => row(cell(p(x))))).replace('<w:gridCol w:w="4000"/>', '<w:gridCol/>')]) {
    const v = await open(filler(44) + body + p(r('after')))
    expect((await shown(v)).flat().filter((w) => /^[a-d]\d/.test(w)).length).toBe(96)
    expect(await heights(v)).toEqual([1, 1, 1])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('the pages come to rest where the lines of a text cannot be told apart, in rows that are read again together', async () => {
  // (a browser that does not say where the letters of the first text are)
  const silent = (v: Viewer) =>
    v.page.addInitScript(() => {
      const told = Range.prototype.getBoundingClientRect
      Range.prototype.getBoundingClientRect = function () {
        return /^a\d/.test(this.startContainer.textContent ?? '') ? new DOMRect() : told.call(this)
      }
    })
  const v = await open(filler(44) + tbl(2, ...[lines(24, 'a'), lines(22, 'b'), lines(10, 'c'), lines(40, 'd')].map(joined)) + p(r('after')), {}, silent)
  const pages = await shown(v)
  // (it goes whole to the next page)
  expect(pages.map((page) => page.filter((w) => /^a\d/.test(w)).length)).toEqual([0, 24, 0])
  expect(pages.flat().filter((w) => /^[b-d]\d/.test(w)).length).toBe(72)
  expect(v.errors).toEqual([])
})

test('typing in an empty line at the foot of a page, and on over its end', async () => {
  const v = await open(filler(51) + p(r('one/two//four/five/six')) + p(r('after')))
  await v.edit()
  const ends = async () => (await shown(v)).map((x) => x.slice(-4))
  expect(await ends()).toEqual([['p51', 'one', 'two', '-'], ['four', 'five', 'six', 'after']])
  // from the end of line two down into the empty line, the last of the page
  await v.selectText('two', 'end')
  await v.page.keyboard.press('ArrowDown')
  await v.page.keyboard.type('three')
  await v.page.waitForTimeout(200)
  expect(await ends()).toEqual([['p51', 'one', 'two', 'three'], ['four', 'five', 'six', 'after']])
  // a line more: it goes over the end
  await v.page.keyboard.press('Shift+Enter')
  await v.page.keyboard.type('z')
  await v.page.waitForTimeout(200)
  expect([(await ends())[0], (await shown(v))[1]]).toEqual([['p51', 'one', 'two', 'three'], ['z', 'four', 'five', 'six', 'after']])
  // and back
  for (let i = 0; i < 2; i++) await v.page.keyboard.press('Backspace')
  await v.page.keyboard.type('!')
  await v.page.waitForTimeout(200)
  expect(await ends()).toEqual([['p51', 'one', 'two', 'three!'], ['four', 'five', 'six', 'after']])
  expect(paraText((await docxBlocks((await v.save()).bytes))[51] as Paragraph)).toBe('one\ntwo\nthree!\nfour\nfive\nsix')
  expect(v.errors).toEqual([])
})
