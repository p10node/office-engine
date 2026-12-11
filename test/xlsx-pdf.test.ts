/**
 * Sheets as pages (#47): the page setup read as Excel reads it, the cells split into pages by it, each page drawn as
 * the grid shows its cells, and written as a PDF whose text can be extracted.
 */
import { describe, expect, test } from 'bun:test'
import type { DrawItem, Page } from '../src/core/draw/types'
import { MAX_COL, MAX_ROWS } from '../src/core/xlsx/limits'
import { hfFor, nameAreas, pageSetup, pageSize, parseHeaderFooter, printNames } from '../src/core/xlsx/pagesetup'
import { SheetDrawer, workbookPages } from '../src/core/xlsx/draw'
import { FontBook } from '../src/core/font/book'
import { Engine } from '../src/core/worker/engine'
import { parseXml } from '../src/core/xml'
import { testFont } from './font-builder'
import { printBook, reportSheet, row, S, type PrintSheet } from './xlsx-print-builder'

/** every printable character 1 em wide, the space half of one: widths are counted, not measured */
const EM = testFont({ family: 'Calibri', advance: 1000, space: 500 })
const fonts = () => new FontBook([{ family: 'Calibri', src: EM }])
const DATE = new Date(Date.UTC(2026, 11, 8, 12, 0))

async function open(sheets: PrintSheet[], names?: string, view?: string) {
  const warnings: string[] = []
  const engine = new Engine((event, data) => {
    if (event === 'warning') warnings.push((data as { text: string }).text)
  })
  const info = await engine.open(await printBook({ sheets, names, view }), { name: 'book.xlsx' })
  await engine.call('fonts.set', [[{ family: 'Calibri', src: EM }]])
  const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
  return { engine, info, wb, warnings }
}

const opts = (warnings: string[] = []) => ({ fonts: fonts(), part: async () => null, date: DATE, file: 'book.xlsx', onWarning: (w: string) => warnings.push(w) })

/** the drawing commands of a page, groups opened, each with the matrix that places it */
function flat(items: DrawItem[], m: [number, number, number, number, number, number] = [1, 0, 0, 1, 0, 0]): { it: DrawItem; m: number[] }[] {
  const out: { it: DrawItem; m: number[] }[] = []
  for (const it of items) {
    if (it.t === 'group') {
      const t = it.transform ?? [1, 0, 0, 1, 0, 0]
      const n: [number, number, number, number, number, number] = [m[0] * t[0] + m[2] * t[1], m[1] * t[0] + m[3] * t[1], m[0] * t[2] + m[2] * t[3], m[1] * t[2] + m[3] * t[3], m[0] * t[4] + m[2] * t[5] + m[4], m[1] * t[4] + m[3] * t[5] + m[5]]
      out.push(...flat(it.items, n))
    } else out.push({ it, m })
  }
  return out
}

/** the texts of a page with where each starts on it */
function texts(page: Page): { text: string; x: number; y: number; size: number }[] {
  return flat(page.items)
    .filter((e) => e.it.t === 'text')
    .map(({ it, m }) => {
      const t = it as Extract<DrawItem, { t: 'text' }>
      return { text: t.text, x: m[0] * t.x + m[2] * t.y + m[4], y: m[1] * t.x + m[3] * t.y + m[5], size: t.size * Math.hypot(m[0], m[1]) }
    })
}

const textOf = (page: Page) => texts(page).map((t) => t.text).join('')

describe('page setup', () => {
  test('paper, orientation, margins, scale and fit as the sheet says, Excel\'s defaults otherwise', () => {
    const none = pageSetup(undefined)
    expect(pageSize(none)).toEqual({ w: 816, h: 1056 })
    expect(none.margins).toEqual({ left: 0.7 * 96, right: 0.7 * 96, top: 0.75 * 96, bottom: 0.75 * 96, header: 0.3 * 96, footer: 0.3 * 96 })
    expect(none).toMatchObject({ scale: 100, order: 'down', gridLines: false, headings: false, scaleHf: true, alignHf: true })
    const a4 = pageSetup({ setup: { paperSize: '9', orientation: 'landscape', scale: '55', pageOrder: 'overThenDown', useFirstPageNumber: '1', firstPageNumber: '7' }, options: { gridLines: '1', headings: 'true', horizontalCentered: '1' }, margins: { left: '1', right: '0.5', top: '2', bottom: '0', header: '0.1', footer: '0.2' } })
    const size = pageSize(a4)
    expect(Math.round(size.w)).toBe(1123)
    expect(Math.round(size.h)).toBe(794)
    expect(a4).toMatchObject({ scale: 55, order: 'over', firstPage: 7, gridLines: true, headings: true, hCenter: true, vCenter: false })
    expect(a4.margins.left).toBe(96)
    // a custom size, a scale past Excel's bounds, fit to pages (0: as many as it takes)
    const custom = pageSetup({ setup: { paperWidth: '100mm', paperHeight: '5in', scale: '1000', fitToWidth: '2', fitToHeight: '0' }, pr: { fitToPage: '1' } })
    expect(Math.round(pageSize(custom).w)).toBe(378)
    expect(pageSize(custom).h).toBe(480)
    expect(custom.scale).toBe(400)
    expect(custom.fit).toEqual({ w: 2, h: 0 })
    // fit's numbers without fitToPage are not a fit
    expect(pageSetup({ setup: { fitToWidth: '1' } }).fit).toBeUndefined()
  })

  test('manual breaks follow the rows inserted and deleted since the sheet was read', () => {
    const s = pageSetup({ rowBreaks: [10, 20, 30], colBreaks: [3] }, [
      { axis: 'row', at: 5, delta: 2 },
      { axis: 'row', at: 20, delta: -3 },
      { axis: 'col', at: 0, delta: 1 },
    ])
    // 10 → 12; 20 → 22, then 22 is among the deleted 20-22: the page starts at 20; 30 → 32 → 29
    expect(s.rowBreaks).toEqual([12, 20, 29])
    expect(s.colBreaks).toEqual([4])
  })

  test('print areas and titles from the workbook\'s names, local to the sheet by its place among all the sheets', () => {
    expect(nameAreas("'My sheet'!$A$1:$C$9,'My sheet'!$E$2")).toEqual([
      { r0: 0, c0: 0, r1: 8, c1: 2 },
      { r0: 1, c0: 4, r1: 1, c1: 4 },
    ])
    expect(nameAreas("'It''s, here'!$B:$C")).toEqual([{ r0: 0, c0: 1, r1: MAX_ROWS - 1, c1: 2 }])
    const wb = parseXml(
      '<workbook><sheets><sheet name="Chart"/><sheet name="Data"/></sheets><definedNames>' +
        '<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$1:$D$20</definedName>' +
        '<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$A:$A,Data!$1:$2</definedName>' +
        '<definedName name="_xlnm.Print_Area" localSheetId="0">Chart!$A$1:$B$2</definedName>' +
        '</definedNames></workbook>',
    )
    expect(printNames(wb, 'data')).toEqual({ areas: [{ r0: 0, c0: 0, r1: 19, c1: 3 }], titleRows: [0, 1], titleCols: [0, 0] })
    expect(printNames(wb, 'Other')).toEqual({})
    expect(nameAreas('#REF!')).toEqual([])
    expect(nameAreas('Data!$A$1:$XFE$2')).toEqual([])
    void MAX_COL
  })

  test('a header or footer: its parts, fields and fonts', () => {
    const p = parseHeaderFooter('&L&"Arial,Bold Italic"&14Left &&&CPage &P+1 of &N&R&D &T&K00FF00 &A&F')
    expect(p.left).toEqual([{ text: 'Left &', font: 'Arial', bold: true, italic: true, size: 14 }])
    expect(p.center.map((r) => r.field ?? r.text)).toEqual(['Page ', 'page', ' of ', 'pages'])
    expect(p.center[1].add).toBe(1)
    expect(p.right.map((r) => r.field ?? r.text)).toEqual(['date', ' ', 'time', ' ', 'sheet', 'file'])
    expect(p.right[3].color).toBe('#00ff00')
    // text without a part's code is the centre's; &B toggles; a picture is left out
    const q = parseHeaderFooter('a&Bb&Bc&G')
    expect(q.center).toEqual([{ text: 'a' }, { text: 'b', bold: true }, { text: 'c', bold: false }])
    const s = pageSetup({ hf: { a: { differentFirst: '1', differentOddEven: '1' }, oddHeader: 'odd', evenHeader: 'even', firstHeader: 'first' } })
    expect([hfFor(s, 0, 1).header, hfFor(s, 1, 2).header, hfFor(s, 2, 3).header]).toEqual(['first', 'even', 'odd'])
  })
})

describe('pages of a sheet', () => {
  /** n rows of one number each, 20 px high: 45 fit Letter's 10.5 in between its margins (Excel's Normal) */
  const numbers = (n: number, extra: Partial<PrintSheet> = {}): PrintSheet => ({ name: 'N', rows: Array.from({ length: n }, (_, i) => row(i + 1, [i + 1])).join(''), ...extra })

  test('rows split into pages by the paper\'s height; empty sheets print nothing', async () => {
    const { wb } = await open([numbers(100), { name: 'Empty', rows: '' }])
    const d = await SheetDrawer.open(wb, 0, opts())
    // (11 - 1.5) in = 912 px: 45 rows of 20 px
    expect(d.plan.pages.map((p) => [p.body.r0, p.body.r1])).toEqual([
      [0, 44],
      [45, 89],
      [90, 99],
    ])
    expect((await SheetDrawer.open(wb, 1, opts())).plan.pages).toEqual([])
  })

  test('the used range starts at its first cell; text running past the last column takes the columns it runs over', async () => {
    const { wb } = await open([{ name: 'S', rows: row(3, [null, null, 'a text much wider than its column']) + row(5, [null, 1]) }])
    const d = await SheetDrawer.open(wb, 0, opts())
    // 27 letters of 14.67 px and 6 spaces of half that, and the padding: 446 px from C, 64 px a column: to column I
    expect(d.plan.pages[0].area).toEqual({ r0: 2, c0: 1, r1: 4, c1: 8 })
  })

  test('manual breaks, repeated rows and columns, page order', async () => {
    const wide = (n: number) => Array.from({ length: n }, (_, i) => row(i + 1, Array.from({ length: 30 }, (_, c) => c + i))).join('')
    const tail = '<pageSetup pageOrder="overThenDown"/><rowBreaks count="1" manualBreakCount="1"><brk id="10" max="16383" man="1"/><brk id="12" max="16383"/></rowBreaks><colBreaks count="1"><brk id="3" max="1048575" man="1"/></colBreaks>'
    const { wb } = await open([{ name: 'W', rows: wide(60), tail }], '<definedName name="_xlnm.Print_Titles" localSheetId="0">W!$A:$A,W!$1:$1</definedName>')
    const d = await SheetDrawer.open(wb, 0, opts())
    const pages = d.plan.pages
    // over, then down: the first band of rows across the columns first
    expect(pages[0].body).toEqual({ r0: 0, r1: 9, c0: 0, c1: 2 })
    expect(pages[1].body.c0).toBe(3)
    expect(pages[1].body.r0).toBe(0)
    // 64 px columns in 7.1 in (681.6 px): 9 beside the repeated column A
    expect(pages[1].body.c1).toBe(11)
    expect(pages[1].titleCols).toEqual([0, 0])
    expect(pages[0].titleCols).toBeUndefined()
    const second = pages.find((p) => p.body.r0 === 10 && p.body.c0 === 0)!
    // the repeated row takes a row's room: 44 rows below it (the break of a break Excel placed is not kept)
    expect(second.titleRows).toEqual([0, 0])
    expect(second.body.r1).toBe(53)
  })

  test('fit to one page wide: the largest whole percent at which the columns fit; manual breaks are not kept', async () => {
    const rows = Array.from({ length: 5 }, (_, i) => row(i + 1, Array.from({ length: 30 }, (_, c) => c))).join('')
    const { wb } = await open([{ name: 'F', rows, head: '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>', tail: '<pageSetup fitToWidth="1" fitToHeight="0"/><rowBreaks><brk id="2" man="1"/></rowBreaks>' }])
    const d = await SheetDrawer.open(wb, 0, opts())
    // 30 columns of 64 px in 681.6 px: 35 %
    expect(d.plan.scale).toBe(0.35)
    expect(d.plan.pages.length).toBe(1)
    const page = await d.page(0, { number: 1, total: 1, nth: 0 })
    expect(texts(page).find((t) => t.text === '29')!.size).toBeCloseTo(14.67 * 0.35, 1)
  })

  test('pages are laid out no further than the room left for them', async () => {
    const { wb } = await open([numbers(1000)])
    const d = await SheetDrawer.open(wb, 0, opts(), 5)
    expect(d.plan.pages.length).toBe(5)
    expect(d.plan.cut).toBe(true)
    expect((await SheetDrawer.open(wb, 0, opts())).plan.cut).toBeUndefined()
    // many print areas: split no further than the pages left
    const areas = Array.from({ length: 50 }, () => 'N!$A$1:$A$1000').join(',')
    const many = await open([numbers(1000)], `<definedName name="_xlnm.Print_Area" localSheetId="0">${areas}</definedName>`)
    const m = await SheetDrawer.open(many.wb, 0, opts(), 5)
    expect(m.plan.pages.length).toBe(5)
    expect(m.plan.cut).toBe(true)
    expect(nameAreas(Array.from({ length: 2000 }, () => '$A$1').join(',')).length).toBe(1000)
  })

  test('repeated columns outside the print area keep their text; hidden text runs over nothing', async () => {
    const { wb } = await open([{ name: 'T', rows: row(1, ['title', 'b', 'c']) + row(2, ['x'.repeat(80)], ' hidden="1"') }], '<definedName name="_xlnm.Print_Area" localSheetId="0">T!$B$1:$C$1</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">T!$A:$A</definedName>')
    const d = await SheetDrawer.open(wb, 0, opts())
    expect(d.plan.pages.length).toBe(1)
    expect(textOf(await d.page(0, { number: 1, total: 1, nth: 0 }))).toBe('titlebc')
    const { wb: wb2 } = await open([{ name: 'H', rows: row(1, ['a']) + row(2, ['x'.repeat(200)], ' hidden="1"') }])
    expect((await SheetDrawer.open(wb2, 0, opts())).plan.pages[0].area.c1).toBe(0)
  })

  test('a print area of whole columns prints as far as the cells go; hidden rows and columns are left out', async () => {
    const rows = Array.from({ length: 8 }, (_, i) => row(i + 1, ['a', 'b', 'c', 'd'], i === 2 ? ' hidden="1"' : '')).join('')
    const { wb } = await open([{ name: 'P', rows, head: '<cols><col min="2" max="2" width="9" hidden="1"/></cols>' }], '<definedName name="_xlnm.Print_Area" localSheetId="0">P!$B:$C</definedName>')
    const d = await SheetDrawer.open(wb, 0, opts())
    expect(d.plan.pages[0].area).toEqual({ r0: 0, c0: 1, r1: 7, c1: 2 })
    const page = await d.page(0, { number: 1, total: 1, nth: 0 })
    const t = texts(page)
    expect(t.map((x) => x.text).join('')).toBe('c'.repeat(7))
  })
})

describe('cells drawn as the grid draws them', () => {
  const page0 = async (sheet: PrintSheet, names?: string) => {
    const { wb } = await open([sheet], names)
    const warnings: string[] = []
    const { pages } = await workbookPages(wb, [0], opts(warnings))
    return { page: pages[0], warnings }
  }

  test('text left, numbers right, centred text in the middle; its baseline above the cell\'s bottom', async () => {
    const { page } = await page0({ name: 'A', rows: row(1, ['ab', 12, { s: S.center, v: 'c' }]) })
    const t = texts(page)
    const left = 0.7 * 96
    const top = 0.75 * 96
    const ab = t.find((x) => x.text === 'ab')!
    const n = t.find((x) => x.text === '12')!
    const c = t.find((x) => x.text === 'c')!
    expect(ab.x).toBeCloseTo(left + 3, 1)
    // 2 × 14.67 px wide, its right edge 3 px inside B's
    expect(n.x).toBeCloseTo(left + 128 - 3 - 2 * 14.667, 1)
    expect(c.x).toBeCloseTo(left + 128 + 32 - 14.667 / 2, 1)
    // the line (1.2 em) sits on the cell's bottom, 1 px of padding under it
    expect(ab.y).toBeGreaterThan(top + 20 - 1 - 14.67 * 1.2)
    expect(ab.y).toBeLessThan(top + 20)
  })

  test('a number too wide shows fewer decimals, then ###; text runs over empty cells and stops at a filled one', async () => {
    const { page } = await page0({ name: 'A', rows: row(1, [1.23456789, { s: S.money, v: 123456.5 }]) + row(2, ['runs over', null, 'x']) + row(3, ['stops here', 'y']) })
    const t = texts(page)
    // 58 px of room, a character 14.67 px wide: three characters
    expect(t.map((x) => x.text)).toContain('1.2')
    expect(t.map((x) => x.text)).toContain('###')
    const groups = flat(page.items)
    // the clip of a text: its cell, or the cells it runs over
    const clipOf = (text: string) => {
      const find = (items: DrawItem[], clip?: number[]): number[] | undefined => {
        for (const it of items) {
          if (it.t === 'group') {
            const c = it.clip ? [it.clip[0], it.clip[2]].map((s) => (s.k === 'Z' ? 0 : s.x)) : clip
            const r = find(it.items, c)
            if (r) return r
          } else if (it.t === 'text' && it.text === text) return clip
        }
        return undefined
      }
      return find(page.items)
    }
    void groups
    expect(clipOf('runs over')).toEqual([0, 128])
    expect(clipOf('stops here')).toEqual([0, 64])
  })

  test('fills, borders, merged cells; gridlines and headings when the sheet asks for them', async () => {
    const sheet = reportSheet(3)
    const plain = await page0(sheet)
    const paths = flat(plain.page.items).filter((e) => e.it.t === 'path')
    const colors = (list: typeof paths, kind: 'fill' | 'stroke') =>
      new Set(list.map((e) => (e.it as Extract<DrawItem, { t: 'path' }>)[kind === 'fill' ? 'fill' : 'stroke']).map((p) => (p && 'paint' in p ? p.paint : p)).filter((p): p is Extract<NonNullable<typeof p>, { t: 'color' }> => p?.t === 'color').map((p) => `${p.color.r},${p.color.g},${p.color.b}`))
    expect(colors(paths, 'fill')).toContain('68,114,196')
    expect(colors(paths, 'fill')).toContain('217,225,242')
    expect(colors(paths, 'stroke')).toContain('192,0,0')
    expect(colors(paths, 'stroke')).not.toContain('166,166,166')
    // the title over A1:D1, centred in it
    const title = texts(plain.page).find((t) => t.text === 'Quarterly report')!
    const left = 0.7 * 96
    const merged = 126 + 3 * 84
    expect(title.x + (16 * 16) / 3 / 2 * 'Quarterly report'.length / 1 / 1).toBeGreaterThan(left)
    expect(Math.abs(title.x - (left + (merged - 'Quarterly report'.length * (16 * 4) / 3 + 2.67) / 2))).toBeLessThan(4)
    sheet.tail += '<printOptions gridLines="1" headings="1"/>'
    const grid = await page0(sheet)
    const gpaths = flat(grid.page.items).filter((e) => e.it.t === 'path')
    expect(colors(gpaths, 'stroke')).toContain('166,166,166')
    const words = texts(grid.page).map((t) => t.text)
    for (const w of ['A', 'B', 'E', '1', '3', '10']) expect(words).toContain(w)
  })

  test('wrapped, shrunk, turned and stacked text', async () => {
    const { page } = await page0({ name: 'A', rows: row(1, [{ s: S.wrap, v: 'aa bb cc dd' }, { s: S.shrink, v: 'abcdefghij' }, { s: S.up, v: 'up' }, { s: S.stack, v: 'xyz' }], ' ht="90" customHeight="1"') })
    const t = texts(page)
    // 58 px of room: a word a line ("aa bb" is 66 px)
    expect(t.filter((x) => /^(aa|bb|cc|dd)/.test(x.text)).map((x) => x.text.trim())).toEqual(['aa', 'bb', 'cc', 'dd'])
    // ten letters in 58 px
    expect(t.find((x) => x.text === 'abcdefghij')!.size).toBeCloseTo(58 / 10, 1)
    const up = flat(page.items).find((e) => e.it.t === 'text' && e.it.text === 'up')!
    // turned a quarter counter-clockwise: x' = y, y' = -x
    expect(up.m[0]).toBeCloseTo(0)
    expect(up.m[1]).toBeCloseTo(-1)
    expect(t.filter((x) => 'xyz'.includes(x.text)).map((x) => x.text)).toEqual(['x', 'y', 'z'])
  })

  test('header and footer: page numbers through the sheets, the date, the sheet\'s and file\'s names', async () => {
    const hf = '<headerFooter differentFirst="1"><oddHeader>&amp;L&amp;A&amp;R&amp;F</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N, &amp;D</oddFooter><firstFooter>&amp;Cfirst</firstFooter></headerFooter>'
    const rows = Array.from({ length: 50 }, (_, i) => row(i + 1, [i])).join('')
    const { wb } = await open([
      { name: 'One', rows, tail: hf },
      { name: 'Two', rows: row(1, ['x']), tail: '<pageSetup useFirstPageNumber="1" firstPageNumber="10"/>' + hf },
    ])
    const { pages, count } = await workbookPages(wb, [0, 1], opts())
    expect(count).toBe(3)
    expect(textOf(pages[0])).toContain('first')
    expect(textOf(pages[1])).toContain('Page 2 of 3, 12/8/2026')
    expect(textOf(pages[1])).toContain('One')
    expect(textOf(pages[1])).toContain('book.xlsx')
    // a sheet's own first page number starts it again; its first page has the first footer
    expect(textOf(pages[2])).toContain('first')
    expect(pages.map((p) => p.title)).toEqual(['One', undefined, 'Two'])
    // only some pages drawn, numbered as among all
    const some = await workbookPages(wb, [0, 1], opts(), (i) => i === 1)
    expect(some.pages.length).toBe(1)
    expect(textOf(some.pages[0])).toContain('Page 2 of 3')
  })

  test('a chart and a picture over the cells, split where the page ends', async () => {
    const sheet = reportSheet(4)
    sheet.chart = { from: [6, 0], to: [10, 12] }
    sheet.picture = { from: [6, 13], to: [8, 16] }
    const { wb } = await open([sheet])
    const warnings: string[] = []
    const engine = { part: async (name: string) => (wb.pkg.has(name) ? new Uint8Array(await (await wb.pkg.blob(name)).arrayBuffer()) : null) }
    const { pages } = await workbookPages(wb, [0], { ...opts(warnings), part: engine.part })
    const all = flat(pages.flatMap((p) => p.items))
    expect(all.filter((e) => e.it.t === 'image').length).toBe(1)
    // the chart's title and labels
    const words = pages.flatMap((p) => texts(p).map((t) => t.text))
    expect(words).toContain('Units')
    expect(words).toContain('North')
    // (the chart's labels are set in Helvetica, which the test's fonts do not have)
    expect(warnings.filter((w) => !w.includes('Helvetica'))).toEqual([])
  })
})

describe('PDF of a workbook', () => {
  /** a PDF's pages, text, outline and fonts, as pdf.js reads them */
  async function readPdf(blob: Blob) {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const bytes = new Uint8Array(await blob.arrayBuffer())
    const doc = await pdfjs.getDocument({ data: bytes.slice(), useSystemFonts: false, isEvalSupported: false }).promise
    const pages: string[] = []
    for (let i = 1; i <= doc.numPages; i++) {
      const tc = await (await doc.getPage(i)).getTextContent()
      pages.push(tc.items.map((x) => ('str' in x ? x.str : '')).join(' '))
    }
    const outline = ((await doc.getOutline()) ?? []).map((o) => o.title)
    await doc.destroy()
    return { pages, outline, raw: new TextDecoder('latin1').decode(bytes) }
  }

  test('the sheets shown, their text extractable in the fonts embedded, an outline of the sheets', async () => {
    const { engine } = await open([reportSheet(10), { name: 'Hidden', rows: row(1, ['secret']), state: 'hidden' }, { name: 'Last', rows: row(1, ['the end']) }])
    const pdf = (await engine.call('pdf', [{ title: 'Book' }])) as Blob
    expect(pdf.type).toBe('application/pdf')
    const { pages, outline, raw } = await readPdf(pdf)
    // the report's note runs on to a second page across (the test's font is wide)
    expect(pages.length).toBe(3)
    expect(pages[0]).toContain('Quarterly report')
    expect(pages[0]).toContain('Revenue')
    expect(pages[0]).toContain('1.50')
    expect(pages.join(' ')).not.toContain('secret')
    expect(outline).toEqual(['Report', 'Last'])
    expect(raw).toContain('/FontFile2')
    expect(raw).toContain('/ToUnicode')
    // hidden sheets when asked; one sheet; the active one; some pages
    expect((await readPdf((await engine.call('pdf', [{ hidden: true }])) as Blob)).pages.join(' ')).toContain('secret')
    expect((await readPdf((await engine.call('pdf', [{ sheets: [2] }])) as Blob)).pages).toEqual([expect.stringContaining('the end')])
    expect((await readPdf((await engine.call('pdf', [{ sheets: 'active' }])) as Blob)).outline).toEqual(['Report'])
    expect((await readPdf((await engine.call('pdf', [{ pages: [2] }])) as Blob)).pages).toEqual([expect.stringContaining('the end')])
    expect(engine.call('pdf', [{ sheets: [1] }])).rejects.toThrow(/hidden/)
    expect(engine.call('pdf', [{ sheets: [7] }])).rejects.toThrow(/No sheet #7/)
    expect(engine.call('pdf', [{ pages: [9] }])).rejects.toThrow(/No page 10/)
    for (const pages of [[-1], [0.5], []]) expect(engine.call('pdf', [{ pages }])).rejects.toThrow(/No page/)
  })

  test('the SVG backend draws the same page', async () => {
    const { engine } = await open([reportSheet(3)])
    const svg = (await engine.call('xlsx.svg', [0, 0])) as string
    expect(svg).toStartWith('<svg')
    expect(svg).toContain('>Quarterly report</text>')
    expect(svg).toContain('fill="rgb(68,114,196)"')
    expect(engine.call('xlsx.svg', [0, 3])).rejects.toThrow(/No page #3/)
  })

  test('a workbook with nothing to print gives one empty page, and says so', async () => {
    const { engine, warnings } = await open([{ name: 'Empty', rows: '' }])
    const { pages } = await readPdf((await engine.call('pdf', [{}])) as Blob)
    expect(pages).toEqual([''])
    expect(warnings.join()).toContain('nothing to print')
  })
})
