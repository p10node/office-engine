/**
 * Sheets as pages (#47): the page setup read as Excel reads it, the cells split into pages by it, each page drawn as
 * the grid shows its cells, and written as a PDF whose text can be extracted.
 */
import { describe, expect, test } from 'bun:test'
import type { PortablePages } from '../src/core/draw/portable'
import type { SvgPages } from '../src/core/worker/protocol'
import type { DrawItem, Page } from '../src/core/draw/types'
import { MAX_COL, MAX_ROWS } from '../src/core/xlsx/limits'
import { hfFor, nameAreas, pageSetup, pageSize, parseHeaderFooter, printNames } from '../src/core/xlsx/pagesetup'
import { MergeIndex, SheetDrawer, workbookPages } from '../src/core/xlsx/draw'
import { cellAsks, oneLineAt } from '../src/core/xlsx/rowfit'
import { book } from './xlsx-builder'
import { colName } from '../src/core/xlsx/workbook'
import { FontBook } from '../src/core/font/book'
import { Engine } from '../src/core/worker/engine'
import { parseXml } from '../src/core/xml'
import { testFont } from './font-builder'
import { buildFont } from './font-tables'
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

  test('print areas and titles from the workbook\'s names, local to the sheet by its place among all the sheets', async () => {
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
    expect(await printNames(wb, 'data')).toEqual({ areas: [{ r0: 0, c0: 0, r1: 19, c1: 3 }], titleRows: [0, 1], titleCols: [0, 0] })
    expect(await printNames(wb, 'Other')).toEqual({})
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

// (Excel works out the name as it prints: an area that grows with its list is `OFFSET(…,COUNTA(…),…)`, or a name for that)
describe('a print area or titles that are a formula', () => {
  // column A is filled to row 8, the others to row 12
  const LIST = Array.from({ length: 12 }, (_, i) => row(i + 1, [i < 8 ? `a${i + 1}` : null, `b${i + 1}`, `c${i + 1}`])).join('')
  const SHEETS = [{ name: 'Plan, 1', rows: LIST }, { name: 'Set', rows: row(1, [3]) + row(2, ['x']) }]
  const P = "'Plan, 1'!"
  const GROWS = `OFFSET(${P}$A$1,0,0,COUNTA(${P}$A:$A),2)`
  const name = (n: string, of: string, local?: number) => `<definedName name="${n}"${local === undefined ? '' : ` localSheetId="${local}"`}>${of.replace(/"/g, '&quot;')}</definedName>`
  const ref = ({ r0, c0, r1, c1 }: { r0: number; c0: number; r1: number; c1: number }) => `${colName(c0)}${r0 + 1}:${colName(c1)}${r1 + 1}`
  type Wb = Awaited<ReturnType<typeof open>>['wb']
  const printed = async (wb: Wb) => (await SheetDrawer.open(wb, 0, opts())).plan.pages.map((p) => ref(p.area))
  const area = async (of: string, more = '') => printed((await open(SHEETS, name('_xlnm.Print_Area', of, 0) + more)).wb)

  test('is the cells it gives now', async () => {
    expect(await area(GROWS)).toEqual(['A1:B8'])
    expect(await area(`${P}$A$1:INDEX(${P}$C:$C,COUNTA(${P}$A:$A))`)).toEqual(['A1:C8'])
    expect(await area(`INDIRECT("${P}A1:B"&amp;COUNTA(${P}$A:$A))`)).toEqual(['A1:B8'])
    expect(await area(`OFFSET(${P}$B:$B,0,0,,2)`)).toEqual(['B1:C12'])
    expect(await area(`${P}$A$1:${P}$B$4`)).toEqual(['A1:B4'])
    expect(await printed((await open([{ name: 'My plan', rows: LIST }], name('_xlnm.Print_Area', 'My plan!$A$1:$B$4,My plan!$C$5', 0))).wb)).toEqual(['A1:B4', 'C5:C5'])
    // (by a sheet that is not read yet)
    expect(await area(`OFFSET(${P}$A$1,0,0,Set!$A$1,2)`)).toEqual(['A1:B3'])
    expect(await area(`OFFSET(${P}$A$1,0,0,INDIRECT("Set!A1"),2)`)).toEqual(['A1:B3'])
  })

  test('a name, of the sheet before one of the workbook, and several areas', async () => {
    expect(await area('Printed', name('Printed', GROWS))).toEqual(['A1:B8'])
    expect(await area('PA', name('PA', `${P}$A$1:$B$2`) + name('PA', `${P}$C$1:$C$5`, 0))).toEqual(['C1:C5'])
    expect(await area(`${P}$C$1:$C$2,${GROWS},Printed`, name('Printed', `${P}$B$3,${P}$B$5`))).toEqual(['C1:C2', 'A1:B8', 'B3:B3', 'B5:B5'])
    expect(await area(`(${P}$A$1:$A$2,${P}$C$1:$C$2)`)).toEqual(['A1:A2', 'C1:C2'])
  })

  test('the sheet is printed whole where it gives no cells of it', async () => {
    for (const of of [`OFFSET(${P}$A$1,0,0,COUNTA(${P}$Z:$Z),2)`, 'Nothing', 'SUM(1,2)', `OFFSET(Set!$A$1,0,0,2,2)`, `OFFSET(${P}#REF!,0,0,2,2)`]) expect([of, await area(of)]).toEqual([of, ['A1:C12']])
  })

  test('follows the cells typed and the rows inserted', async () => {
    const { engine, wb } = await open(SHEETS, name('_xlnm.Print_Area', GROWS, 0))
    await engine.call('xlsx.load', [0])
    await engine.call('xlsx.set', [0, [{ r: 8, c: 0, input: 'a9' }]])
    expect(await printed(wb)).toEqual(['A1:B9'])
    await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    expect(await printed(wb)).toEqual(['A3:B11'])
  })

  test('the rows and columns repeated on each page', async () => {
    const { wb } = await open(SHEETS, name('_xlnm.Print_Area', `${P}$B$5:$C$6`, 0) + name('_xlnm.Print_Titles', `Side,OFFSET(${P}$1:$1,0,0,2)`, 0) + name('Side', `${P}$A:$A`))
    const d = await SheetDrawer.open(wb, 0, opts())
    expect(texts(await d.page(0, { number: 1, total: 1, nth: 0 })).map((t) => t.text).sort()).toEqual([1, 2, 5, 6].flatMap((r) => [`a${r}`, `b${r}`, `c${r}`]).sort())
  })
})

/** the clip of a text of a page, from and to: its cell, or the cells it runs over */
function clipSpan(page: Page, text: string): number[] | undefined {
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
    // room for 59 / 7 characters of the workbook's font, drawn narrower as this font's are 14.67 px wide; four of them in 60 px
    expect(t.map((x) => x.text)).toContain('1.234568')
    expect(t.map((x) => x.text)).toContain('####')
    expect(clipSpan(page, 'runs over')).toEqual([0, 128])
    expect(clipSpan(page, 'stops here')).toEqual([0, 64])
  })

  // (the rules the grid uses too: `textrun.ts`)
  test('a cell that holds a value or a formula stops the text also when it shows nothing: no columns are printed past it', async () => {
    const styles =
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode=";;;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="164"/></cellXfs></styleSheet>'
    const long = `<c r="A1" t="inlineStr"><is><t>${'long text '.repeat(20)}</t></is></c>`
    for (const beside of ['<c r="B1" t="str"><f>""</f><v></v></c>', '<c r="B1" s="1"><v>42</v></c>']) {
      const engine = new Engine(() => {})
      await engine.open(new Uint8Array(await (await book({ sheets: [{ name: 'A', rows: `<row r="1">${long}${beside}</row>` }], styles })).arrayBuffer()), { name: 'book.xlsx' })
      await engine.call('fonts.set', [[{ family: 'Calibri', src: EM }]])
      const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
      const { pages } = await workbookPages(wb, [0], opts())
      expect((await wb.block(0, 0, 1)).rows[0].cells[1]).toMatchObject({ 1: '', 6: 1 })
      expect(pages.map((p) => texts(p).length)).toEqual([1])
      expect(clipSpan(pages[0], 'long text '.repeat(20))).toEqual([0, 64])
    }
  })

  test('"center across selection" centres a text over its cell and the empty ones set the same way, past the last value too (#177)', async () => {
    const title = '<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>a title longer than a cell</t></is></c><c r="B1" s="1"/><c r="C1" s="1"/><c r="D1" s="1"/></row>'
    const styles =
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
      '<cellXfs count="2"><xf/><xf><alignment horizontal="centerContinuous"/></xf></cellXfs></styleSheet>'
    const engine = new Engine(() => {})
    await engine.open(new Uint8Array(await (await book({ sheets: [{ name: 'A', rows: title + row(3, ['x']), tail: '<printOptions gridLines="1"/>' }], styles })).arrayBuffer()), { name: 'book.xlsx' })
    await engine.call('fonts.set', [[{ family: 'Calibri', src: EM }]])
    const { pages } = await workbookPages((engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx, [0], opts())
    // over A1:D1, 256 px, printed though nothing is in B to D
    expect(clipSpan(pages[0], 'a title longer than a cell')).toEqual([0, 256])
    const t = texts(pages[0]).find((x) => x.text.startsWith('a title'))!
    const x = texts(pages[0]).find((y) => y.text === 'x')!
    // 26 characters, the 5 spaces half as wide
    expect(t.x - (x.x - 3)).toBeCloseTo((256 - 23.5 * 14.667) / 2, 0)
  })

  test('a formula that gives an empty text stops the text beside it (#176), an empty text that is no formula\'s does not, however it is stored', async () => {
    const sst = {
      parts: { 'xl/sharedStrings.xml': '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t></t></si></sst>' },
      rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
      types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    }
    const text = '<c r="A1" t="inlineStr"><is><t>runs beside</t></is></c>'
    const open1 = async (beside: string) => {
      const engine = new Engine(() => {})
      await engine.open(new Uint8Array(await (await book({ sheets: [{ name: 'A', rows: `<row r="1">${text}${beside}</row>` }], ...sst })).arrayBuffer()), { name: 'book.xlsx' })
      await engine.call('fonts.set', [[{ family: 'Calibri', src: EM }]])
      const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
      const { pages } = await workbookPages(wb, [0], opts())
      return { cell: (await wb.block(0, 0, 1)).rows[0].cells[1], clip: clipSpan(pages[0], 'runs beside') }
    }
    const formula = await open1('<c r="B1" t="str"><f>""</f><v></v></c>')
    expect(formula.cell).toEqual([1, '', 0, 0, undefined, undefined, 1])
    expect(formula.clip).toEqual([0, 64])
    for (const empty of ['<c r="B1" t="s"><v>0</v></c>', '<c r="B1" t="inlineStr"><is><t></t></is></c>', '<c r="B1" t="str"><v></v></c>']) {
      const x = await open1(empty)
      expect(x.cell[1]).toBe('')
      expect(x.cell[6]).toBeUndefined()
      expect(x.clip![1]).toBeGreaterThan(64)
    }
  })

  test('a long row of texts centred across the selection is laid out in time that grows with it, not with its square', async () => {
    const styles =
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
      '<cellXfs count="2"><xf/><xf><alignment horizontal="centerContinuous"/></xf></cellXfs></styleSheet>'
    /** the best of three times a row of `n` cells takes to be read and split into pages */
    const time = async (n: number) => {
      const cells = Array.from({ length: n }, (_, c) => `<c r="${colName(c)}1" s="1" t="inlineStr"><is><t>t</t></is></c>`).join('')
      const engine = new Engine(() => {})
      await engine.open(new Uint8Array(await (await book({ sheets: [{ name: 'A', rows: `<row r="1">${cells}</row>` }], styles })).arrayBuffer()), { name: 'book.xlsx' })
      const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
      await SheetDrawer.open(wb, 0, opts())
      let best = Infinity
      for (let i = 0; i < 3; i++) {
        const from = performance.now()
        await SheetDrawer.open(wb, 0, opts())
        best = Math.min(best, performance.now() - from)
      }
      return best
    }
    // 8 times the cells: some 8 times the time when it grows with them, over 60 with their square
    await time(1000)
    const small = await time(1000)
    expect((await time(8000)) / small).toBeLessThan(24)
  }, 60_000)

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
    expect(title.x).toBeGreaterThan(left + 3)
    expect(Math.abs(title.x - (left + (merged - 'Quarterly report'.length * (16 * 4) / 3 + 2.67) / 2))).toBeLessThan(4)
    sheet.tail += '<printOptions gridLines="1" headings="1"/>'
    const grid = await page0(sheet)
    const gpaths = flat(grid.page.items).filter((e) => e.it.t === 'path')
    expect(colors(gpaths, 'stroke')).toContain('166,166,166')
    const words = texts(grid.page).map((t) => t.text)
    for (const w of ['A', 'B', 'E', '1', '3', '10']) expect(words).toContain(w)
  })

  test('a row without a height is as high as its wrapped text; a row with a height and a merged cell are left as they are', async () => {
    const long = 'Taxi from the airport to the customer office and back again'
    const rows =
      row(1, ['top']) +
      row(2, [{ s: S.wrap, v: long }]) +
      row(3, [{ s: S.wrap, v: 'One\nTwo\nThree' }]) +
      row(4, ['No wrap\nwith a break']) +
      // grown for its 16 pt font when read, and then for its two lines
      row(5, [{ s: S.bigWrap, v: 'Big\nfont' }]) +
      row(6, [{ s: S.wrap, v: 'stored height keeps it' }], ' ht="15"') +
      row(7, [{ s: S.wrap, v: 'merged cells ask for nothing' }]) +
      row(8, ['end'])
    const { wb } = await open([{ name: 'W', rows, head: '<cols><col min="1" max="1" width="20" customWidth="1"/></cols>', tail: '<mergeCells count="1"><mergeCell ref="A7:B7"/></mergeCells>' }])
    const { pages } = await workbookPages(wb, [0], opts())
    // the clip of each cell's text: its box, top and height
    const boxes: { text: string; top: number; h: number; base: number }[] = []
    const walk = (items: DrawItem[], m: number[] = [0, 0], clip?: { top: number; h: number }) => {
      for (const it of items) {
        if (it.t === 'group') {
          const t = [m[0] + (it.transform?.[4] ?? 0), m[1] + (it.transform?.[5] ?? 0)]
          const c = it.clip as { x: number; y: number }[] | undefined
          walk(it.items, t, c ? { top: m[1] + c[0].y, h: c[2].y - c[0].y } : clip)
        } else if (it.t === 'text' && clip) boxes.push({ text: it.text, ...clip, base: m[1] + it.y })
      }
    }
    walk(pages[0].items)
    const box = (part: string) => boxes.find((b) => b.text.includes(part))!
    // every line of a wrapped cell is inside its row
    const fitted = new Set(['top', 'Taxi', 'One', 'No wrap', 'Big'].map((t) => box(t).top))
    for (const b of boxes.filter((b) => fitted.has(b.top))) {
      expect(b.base).toBeLessThan(b.top + b.h)
      expect(b.base - 12).toBeGreaterThanOrEqual(b.top)
    }
    // lines of 1.2 of the font and 1 px
    expect(box('Taxi').h).toBeGreaterThanOrEqual(4 * 17.6 + 1)
    expect(box('One').h).toBe(Math.ceil(3 * 17.6) + 1)
    expect(box('No wrap').h).toBe(20)
    expect(boxes.filter((b) => b.text.includes('wrap')).map((b) => b.text).join('')).toContain('No wrapwith a break')
    expect(box('Big').h).toBe(Math.ceil(2 * 1.2 * (16 * 4) / 3) + 1)
    expect(box('stored').h).toBe(20)
    expect(box('merged').h).toBe(20)
  })

  test('a row is as high as its largest font, one set since the file was read too; a height set by hand stays (#650)', async () => {
    const { engine, wb } = await open([{ name: 'W', rows: row(1, ['one']) + row(2, ['two', 'x']) + row(3, ['three'], ' ht="15" customHeight="1"') + row(4, ['four']) + row(5, ['end']) }])
    const heights = async () => {
      const { pages } = await workbookPages(wb, [0], opts())
      const at = ['one', 'two', 'four', 'end'].map((t) => texts(pages[0]).find((x) => x.text === t)!.y)
      return at.slice(1).map((y, i) => Math.round(y - at[i]))
    }
    const size = (r: number, c: number, pt: number) => engine.call('xlsx.format', [0, { r0: r, c0: c, r1: r, c1: c }, { sz: pt }])
    // (a text stands at the foot of its row: from one to the next is the height of the row below, of both between two and four)
    expect(await heights()).toEqual([20, 40, 20])
    await size(1, 1, 36)
    await size(2, 0, 36)
    // 36 pt: 48 px, 1.3 of it and 3
    expect(await heights()).toEqual([65, 40, 20])
    await size(1, 1, 11)
    expect(await heights()).toEqual([20, 40, 20])
    // one the file had: its cell deleted, the row is as any other
    const file = await open([{ name: 'L', rows: row(1, [null, 'one']) + row(2, [{ s: S.bigWrap, v: 'B' }]) + row(3, [null, 'end']) }])
    const between = async () => {
      const t = texts((await workbookPages(file.wb, [0], opts())).pages[0])
      return Math.round(t.find((x) => x.text === 'end')!.y - t.find((x) => x.text === 'one')!.y)
    }
    expect(await between()).toBe(20 + Math.round(((16 * 4) / 3) * 1.3 + 3))
    await file.engine.call('xlsx.sheetOp', [0, { op: 'deleteCols', at: 0, n: 1 }])
    expect(await between()).toBe(40)
  })

  /** where the text `below` starts under the top margin, px */
  const startOf = async (sheet: PrintSheet, below: string) => {
    const { wb } = await open([sheet])
    const { pages } = await workbookPages(wb, [0], opts())
    return texts(pages[0]).find((t) => t.text === below)!.y - 0.75 * 96
  }

  test('a turned heading merged across columns grows its row, one merged over rows does not', async () => {
    const rows = row(1, [{ s: S.up, v: 'abcdefghij' }]) + row(2, ['x'])
    // ten letters of 14.667 px turned a quarter, and 3 of padding
    expect(await startOf({ name: 'T', rows, tail: '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>' }, 'x')).toBeGreaterThan(150)
    // over two rows: the first stays 20 px, and x (in B2) starts under it
    expect(await startOf({ name: 'T', rows: row(1, [{ s: S.up, v: 'abcdefghij' }]) + row(2, [null, 'x']), tail: '<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>' }, 'x')).toBeLessThan(45)
  })

  test('a sheet whose default row height was set by hand: its rows are not fitted to wrapped text, as they are to turned text', async () => {
    const wrapped = row(1, [{ s: S.wrap, v: 'a\nb\nc' }]) + row(2, ['x'])
    const head = (custom: string) => `<sheetFormatPr defaultRowHeight="15"${custom}/>`
    const free = await startOf({ name: 'F', rows: wrapped, head: head('') }, 'x')
    const set = await startOf({ name: 'F', rows: wrapped, head: head(' customHeight="1"') }, 'x')
    expect(Math.round(free - set)).toBe(54 - 20)
    const turned = row(1, [{ s: S.up, v: 'abcdefghij' }]) + row(2, ['x'])
    expect(await startOf({ name: 'F', rows: turned, head: head(' customHeight="1"') }, 'x')).toBeGreaterThan(150)
  })

  test('the rule: which cells ask their row for height, and where a character stands in a text on one line', () => {
    const merge = (r1: number, c1: number) => ({ r0: 0, c0: 0, r1, c1 })
    expect([cellAsks('wrapped', undefined, false), cellAsks('wrapped', merge(0, 1), false), cellAsks('wrapped', undefined, true)]).toEqual([true, false, false])
    expect([cellAsks('turned', undefined, true), cellAsks('turned', merge(0, 1), false), cellAsks('turned', merge(1, 0), false)]).toEqual([true, true, false])
    expect([oneLineAt('ab\r\ncd', 1), oneLineAt('ab\r\ncd', 4), oneLineAt('a\nb\nc', 4)]).toEqual([1, 2, 2])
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
  /** the lines of a page with a stroke, in page coordinates: [x0, y0, x1, y1, width, 'r,g,b'] */
  function edges(page: Page): [number, number, number, number, number, string][] {
    return flat(page.items)
      .filter((e) => e.it.t === 'path' && e.it.stroke?.paint.t === 'color')
      .map(({ it, m }) => {
        const p = it as Extract<DrawItem, { t: 'path' }>
        const pts = p.d.flatMap((s) => (s.k === 'Z' || s.k === 'C' ? [] : [[m[0] * s.x + m[2] * s.y + m[4], m[1] * s.x + m[3] * s.y + m[5]]]))
        const paint = p.stroke!.paint
        const c = paint.t === 'color' ? paint.color : { r: 0, g: 0, b: 0 }
        return [pts[0][0], pts[0][1], pts[1][0], pts[1][1], p.stroke!.width, `${c.r},${c.g},${c.b}`] as [number, number, number, number, number, string]
      })
  }
  const LEFT = 0.7 * 96
  const TOP = 0.75 * 96
  const vertical = (page: Page, x: number) => edges(page).filter(([x0, , x1]) => x0 === x1 && Math.abs(x0 - x) < 0.01)
  const horizontal = (page: Page, y: number) => edges(page).filter(([, y0, , y1]) => y0 === y1 && Math.abs(y0 - y) < 0.01)

  test('the border of an edge two cells share: the heavier one, one line when they weigh the same', async () => {
    // (the grid does not choose: each cell has its borders inside its own box, side by side, so Excel's rule is used)
    // side by side: the shared edge is 64 px from the sheet's left
    const across = async (a: number, b: number) => vertical((await page0({ name: 'B', rows: row(1, [{ s: a }, { s: b }]) })).page, LEFT + 64)
    // one above the other: 20 px from its top
    const down = async (a: number, b: number) => horizontal((await page0({ name: 'B', rows: row(1, [{ s: a }]) + row(2, [{ s: b }]) })).page, TOP + 20)
    for (const lines of [across, down]) {
      // thin against thick: the thick one, whichever cell has it
      for (const [a, b] of [[S.boxed, S.thick], [S.thick, S.boxed]]) {
        const one = await lines(a, b)
        expect(one.length).toBe(1)
        expect([one[0][4], one[0][5]]).toEqual([3, '192,0,0'])
      }
      // equal: drawn once
      const equal = await lines(S.boxed, S.boxed)
      expect(equal.map((l) => [l[4], l[5]])).toEqual([[1, '0,0,0']])
      expect((await lines(S.thick, S.thick)).length).toBe(1)
    }
    // the same weight and style in other colors: the right (lower) cell's
    const tie = await page0({ name: 'B', rows: row(1, [{ s: S.boxed }, { s: S.thinRed }]) + row(2, [{ s: S.thinRed }, { s: S.boxed }]) })
    expect(vertical(tie.page, LEFT + 64).map((l) => l[5])).toEqual(['192,0,0', '0,0,0'])
    // (column A: the lower cell is red; column B: the lower cell is black)
    expect(horizontal(tie.page, TOP + 20).map((l) => l[5])).toEqual(['192,0,0', '0,0,0'])
    // double over a thick one of the same weight (a double line is two lines of 1 px)
    const mixed = await page0({ name: 'D', rows: row(1, [{ s: S.double }]) + row(2, [{ s: S.thick }]) })
    expect(edges(mixed.page).filter(([, y0, , y1]) => y0 === y1 && Math.abs(y0 - (TOP + 20)) < 1.5).map((l) => [l[1], l[5]])).toEqual([[TOP + 19, '0,0,0'], [TOP + 21, '0,0,0']])
  })

  test('at the edge of a page a cell draws the border it has: the cell across the break is on another page', async () => {
    const lines = (page: Page) => edges(page).filter(([, y0, , y1]) => y0 === y1)
    const ys = (page: Page) => [...new Set(lines(page).map((l) => Math.round(l[1])))]
    // 80 rows of cells boxed all around: each page has a line above its first row, and one under each of its rows
    const boxed = await open([{ name: 'P', rows: Array.from({ length: 80 }, (_, i) => row(i + 1, [{ s: S.boxed, v: i }, { s: S.boxed }])).join('') }])
    const { pages } = await workbookPages(boxed.wb, [0], opts())
    expect(pages.length).toBe(2)
    const rows = pages.map((p) => texts(p).filter((t) => /^\d+$/.test(t.text)).length)
    expect(rows[0] + rows[1]).toBe(80)
    expect(pages.map((p) => ys(p).length)).toEqual([rows[0] + 1, rows[1] + 1])
    // a thick border under the last row of a page and a thin one over the first row of the next: each on its page
    const cut = await open([{ name: 'B', rows: [1, 2, 3, 4, 5].map((r) => row(r, [{ s: r === 3 ? S.thick : r === 4 ? S.boxed : 0, v: r }])).join(''), tail: '<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>' }])
    const two = (await workbookPages(cut.wb, [0], opts())).pages
    expect(two.length).toBe(2)
    expect(horizontal(two[0], TOP + 60).map((l) => [l[4], l[5]])).toEqual([[3, '192,0,0']])
    expect(horizontal(two[1], TOP).map((l) => [l[4], l[5]])).toEqual([[1, '0,0,0']])
  })

  test('the border of a merged cell against its neighbour: the same rule', async () => {
    // A1:B2 merged, boxed (thin); C1 has thick borders, C2 none: its right edge is thick beside C1 and thin beside C2
    const rows = row(1, [{ s: S.boxed, v: 'm' }, { s: S.boxed }, { s: S.thick }]) + row(2, [{ s: S.boxed }, { s: S.boxed }])
    const { page } = await page0({ name: 'M', rows, tail: '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>' })
    const right = vertical(page, LEFT + 128).sort((p, q) => p[1] - q[1])
    // (a solid line sticks out by half its width at each end, to join the corners)
    expect(right.map((l) => [Math.round((l[1] + l[3]) / 2), l[4], l[5]])).toEqual([
      [TOP + 10, 3, '192,0,0'],
      [TOP + 30, 1, '0,0,0'],
    ])
  })

  /** the x ranges a text's clip covers, as the rectangles of the clip path: [from, to] */
  function clipOf(items: DrawItem[], text: string): [number, number][] | undefined {
    const has = (xs: DrawItem[]): boolean => xs.some((x) => (x.t === 'text' ? x.text === text : x.t === 'group' && has(x.items)))
    let found: [number, number][] | undefined
    const walk = (xs: DrawItem[]) => {
      for (const x of xs) {
        if (x.t !== 'group' || !has(x.items)) continue
        if (x.clip) {
          const rects: [number, number][] = []
          let xsOf: number[] = []
          for (const s of x.clip) {
            if (s.k === 'M') xsOf = [s.x]
            else if (s.k === 'L') xsOf.push(s.x)
            else if (s.k === 'Z') rects.push([Math.min(...xsOf), Math.max(...xsOf)])
          }
          found = rects
        }
        walk(x.items)
      }
    }
    walk(items)
    return found
  }

  test('tilted text runs over the cells beside it, as the grid draws it: not past one with a fill, and not when it wraps', async () => {
    const long = 'a tilted text much wider than its cell'
    const alone = await page0({ name: 'T', rows: row(1, [{ s: S.tilt, v: long }]) })
    // the whole text, its clip far wider than the cell (64 px)
    expect(texts(alone.page).map((t) => t.text)).toContain(long)
    expect(clipOf(alone.page.items, long)).toEqual([[0, 4064]])
    // a cell with a fill two columns on is drawn after it in the grid: it covers the text where they meet
    const covered = await page0({ name: 'T', rows: row(1, [{ s: S.tilt, v: long }, null, { s: S.band }]) })
    expect(texts(covered.page).map((t) => t.text)).toContain(long)
    expect(clipOf(covered.page.items, long)).toEqual([[0, 128], [192, 4064]])
    // wrapped text is clipped to its cell, as is text a number's side (right) puts at the end
    const wrapped = await page0({ name: 'T', rows: row(1, [{ s: S.tiltWrap, v: long }]) })
    expect(clipOf(wrapped.page.items, long)).toEqual([[0, 64]])
    // a turned quarter keeps its clip
    const up = await page0({ name: 'T', rows: row(1, [{ s: S.up, v: 'up up up up' }]) })
    expect(clipOf(up.page.items, 'up up up up')).toEqual([[0, 64]])
  })

  test('&D and &T are written in the time zone asked for, the process\'s own without one', async () => {
    const hf = '<headerFooter><oddHeader>&amp;L&amp;D &amp;T</oddHeader></headerFooter>'
    const { wb, engine } = await open([{ name: 'Z', rows: row(1, ['x']), tail: hf }])
    // 23:30 UTC on 8 December: the next morning in Tokyo, the afternoon in Los Angeles
    const date = new Date(Date.UTC(2026, 11, 8, 23, 30))
    const header = async (timeZone?: string) => textOf((await workbookPages(wb, [0], { ...opts(), date, ...(timeZone ? { timeZone } : {}) })).pages[0]).replace(/\s/g, '')
    expect(await header('Asia/Tokyo')).toContain('12/9/20268:30AM')
    expect(await header('America/Los_Angeles')).toContain('12/8/20263:30PM')
    expect(await header('UTC')).toContain('12/8/202611:30PM')
    // (a name with spaces around it, in another case: the zone it names)
    expect(await header(' asia/tokyo ')).toContain('12/9/20268:30AM')
    // the default is the machine's own, as before
    const own = `${date.toLocaleDateString('en-US')} ${date.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' })}`.replace(/\s/g, '')
    expect(await header()).toContain(own)
    // a zone nobody knows is the request's mistake, told before a page is drawn
    await expect(workbookPages(wb, [0], { ...opts(), timeZone: 'Mars/Olympus' })).rejects.toThrow(/Unknown time zone/)
    await expect(engine.call('pdf', [{ timeZone: 'Mars/Olympus' }])).rejects.toThrow(/Unknown time zone/)
    expect(((await engine.call('pdf', [{ timeZone: 'Asia/Tokyo' }])) as Blob).type).toBe('application/pdf')
  })
})

describe('cell links, black and white, errors (#338)', () => {
  type Link = Extract<DrawItem, { t: 'link' }>
  /** the links of a page, each with its box on the page */
  const links = (page: Page) =>
    flat(page.items)
      .filter((e) => e.it.t === 'link')
      .map(({ it, m }) => {
        const l = it as Link
        return { url: l.url, ...(l.dest ? { dest: l.dest } : {}), box: [m[0] * l.x + m[4], m[3] * l.y + m[5], m[0] * l.w, m[3] * l.h].map(Math.round) }
      })
  const column = (n: number) => Array.from({ length: n }, (_, i) => row(i + 1, [i + 1])).join('')

  test('a cell with a link is a link: an address, or the page that holds its cell', async () => {
    const one: PrintSheet = {
      name: 'One',
      rows:
        row(1, ['web']) + row(2, ['mail']) + row(3, ['a file beside it']) + row(4, ['script']) + row(5, ['go']) + row(6, ['merged']) +
        row(7, [{ f: 'HYPERLINK("https://formula.example/","f")', v: 'f' }]) + row(8, ['to a hidden sheet']) + row(9, ['to a cell not printed']),
      tail:
        '<mergeCells count="1"><mergeCell ref="A6:B6"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rL1"/><hyperlink ref="A2" r:id="rL2"/><hyperlink ref="A3" r:id="rL3"/><hyperlink ref="A4" r:id="rL4"/>' +
        '<hyperlink ref="A5" location="Two!A100"/><hyperlink ref="A6" r:id="rL1"/><hyperlink ref="A8" location="Gone!A1"/><hyperlink ref="A9" location="Two!Z1"/></hyperlinks>',
      links: ['https://example.com/a?b=1', 'mailto:someone@example.com', 'other.xlsx', 'javascript:alert(1)'],
    }
    const { wb, engine } = await open([one, { name: 'Two', rows: column(100) }, { name: 'Gone', rows: row(1, ['x']), state: 'hidden' }])
    const { pages } = await workbookPages(wb, [0, 1], opts())
    expect(pages.length).toBe(4)
    // the cells are 64 px wide and 20 px high, from (67, 72)
    const at = (r: number, w = 64) => [67, 72 + 20 * r, w, 20]
    expect(links(pages[0]).sort((a, b) => a.box[1] - b.box[1])).toEqual([
      { url: 'https://example.com/a?b=1', box: at(0) },
      { url: 'mailto:someone@example.com', box: at(1) },
      // A100 is the tenth row of Two's third page: the fourth written
      { url: '', dest: { page: 3, y: 72 + 9 * 20 }, box: at(4) },
      { url: 'https://example.com/a?b=1', box: at(5, 128) },
      { url: 'https://formula.example/', box: at(6) },
      // Z1 is in no page of Two (its cells are in column A): the top of Two's first page
      { url: '', dest: { page: 1, y: 72 }, box: at(8) },
    ])
    // without the target's page among those written, no link to it
    const alone = await workbookPages(wb, [0, 1], opts(), (i) => i === 0)
    expect(links(alone.pages[0]).filter((l) => l.dest)).toEqual([])
    const some = await workbookPages(wb, [0, 1], opts(), (i) => i === 0 || i === 3)
    expect(links(some.pages[0]).find((l) => l.dest)!.dest!.page).toBe(1)
    const pdf = new TextDecoder('latin1').decode(new Uint8Array(await ((await engine.call('pdf', [{}])) as Blob).arrayBuffer()))
    expect(pdf.match(/\/Subtype\/Link/g)?.length).toBe(6)
  })

  /** the colours a page is painted in, but for the white of the paper */
  const colours = (page: Page) => {
    const out = new Set<string>()
    for (const { it } of flat(page.items)) {
      const paints = it.t === 'text' ? [it.fill] : it.t === 'path' ? [it.fill?.t === 'color' ? it.fill.color : undefined, it.stroke?.paint.t === 'color' ? it.stroke.paint.color : undefined] : []
      for (const c of paints) if (c) out.add(`${c.r},${c.g},${c.b}`)
    }
    out.delete('255,255,255')
    return [...out]
  }

  test('black and white: no fills, text, borders and gridlines black', async () => {
    const sheet = reportSheet(3)
    sheet.tail += '<printOptions gridLines="1" headings="1"/><pageSetup blackAndWhite="1"/><headerFooter><oddHeader>&amp;KFF0000head</oddHeader></headerFooter>'
    const { wb } = await open([sheet])
    const [page] = (await workbookPages(wb, [0], opts())).pages
    expect(colours(page)).toEqual(['0,0,0'])
    // (the fills are gone, not turned black: the only filled path is the paper)
    expect(flat(page.items).filter((e) => e.it.t === 'path' && e.it.fill).length).toBe(1)
  })

  test('cell errors as the page setup says: "--", nothing, #N/A or as they are', async () => {
    const rows = '<row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c><c r="B1" t="inlineStr"><is><t>#REF!</t></is></c><c r="C1" t="b"><v>1</v></c></row>'
    const shown = async (errors: string) => {
      const { wb } = await open([{ name: 'E', rows, tail: errors ? `<pageSetup errors="${errors}"/>` : '' }])
      return texts((await workbookPages(wb, [0], opts())).pages[0]).map((t) => t.text)
    }
    expect(await shown('')).toEqual(['#DIV/0!', '#REF!', 'TRUE'])
    expect(await shown('displayed')).toEqual(['#DIV/0!', '#REF!', 'TRUE'])
    expect(await shown('dash')).toEqual(['--', '#REF!', 'TRUE'])
    expect(await shown('NA')).toEqual(['#N/A', '#REF!', 'TRUE'])
    expect(await shown('blank')).toEqual(['#REF!', 'TRUE'])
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
    await expect(engine.call('pdf', [{ sheets: [1] }])).rejects.toThrow(/hidden/)
    await expect(engine.call('pdf', [{ sheets: [7] }])).rejects.toThrow(/No sheet #7/)
    await expect(engine.call('pdf', [{ pages: [9] }])).rejects.toThrow(/No page 10/)
    for (const pages of [[-1], [0.5], []]) await expect(engine.call('pdf', [{ pages }])).rejects.toThrow(/No page/)
    // options of another shape are said so, as a list of sheets is
    await expect(engine.call('pdf', [{ sheets: 'foo' as unknown as 'all' }])).rejects.toThrow(/`sheets` is a list/)
    await expect(engine.call('pdf', [{ pages: 3 as unknown as number[] }])).rejects.toThrow(/`pages` is a list/)
  })

  test('the pages for a backend of the host\'s own, as a deck\'s and a document\'s; that backend writes the workbook\'s PDF', async () => {
    const { engine } = await open([{ name: 'One', rows: row(1, ['a', 'b']) }, { name: 'Two', rows: row(1, ['c']) }])
    const portable = (await engine.call('pages', [{ sheets: [1] }])) as PortablePages
    expect(portable.pages.length).toBe(1)
    expect(portable.fonts.map((f) => f.family)).toEqual(['Calibri'])
    let seen = 0
    engine.pdfBackend = (p, info) => {
      seen = p.length
      return new TextEncoder().encode(`%PDF-host ${info.title}`)
    }
    const blob = (await engine.call('pdf', [{ title: 'Book' }])) as Blob
    expect(seen).toBe(2)
    expect(blob.type).toBe('application/pdf')
    expect(await blob.text()).toBe('%PDF-host Book')
  })

  test('the SVG backend draws the same page', async () => {
    const { engine } = await open([reportSheet(3)])
    const svg = (await engine.call('xlsx.svg', [0, 0])) as string
    expect(svg).toStartWith('<svg')
    expect(svg).toContain('>Quarterly report</text>')
    expect(svg).toContain('fill="rgb(68,114,196)"')
    await expect(engine.call('xlsx.svg', [0, 3])).rejects.toThrow(/No page #3/)
  })

  test('a workbook with nothing to print gives one empty page, and says so', async () => {
    const { engine, warnings } = await open([{ name: 'Empty', rows: '' }])
    const { pages } = await readPdf((await engine.call('pdf', [{}])) as Blob)
    expect(pages).toEqual([''])
    expect(warnings.join()).toContain('nothing to print')
  })
})

describe('pages a browser paints (`pages.svg`)', () => {
  const ask = async (engine: Engine, o: Record<string, unknown> = {}) => (await engine.call('pages.svg', [o])) as SvgPages & { pdf?: Blob }
  const words = (p: { svg: string }) => [...p.svg.matchAll(/<(?:text x|tspan x)="[^"]*"[^>]*>([^<]+)</g)].flatMap((m) => m[1].split(' '))
  const viet = 'Tiếng Việt: ấ ờ đ'

  /** a canvas that counts 7 px a character, where the engine looks for one */
  async function withCanvas<T>(run: () => Promise<T>): Promise<T> {
    const g = globalThis as { OffscreenCanvas?: unknown }
    const was = g.OffscreenCanvas
    g.OffscreenCanvas = class {
      getContext = () => ({ font: '', measureText: (t: string) => ({ width: [...t].length * 7, fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 3 }) })
    }
    try {
      return await run()
    } finally {
      g.OffscreenCanvas = was
    }
  }

  test('a PDF file when font files serve all the text; else the pages, with the files they are set in under names of their own', async () => {
    const { engine } = await open([{ name: 'One', rows: row(1, ['Total', 'due']) }])
    const { pdf } = await ask(engine, { pdf: true })
    expect((await pdf!.text()).slice(0, 4)).toBe('%PDF')
    const out = await ask(engine)
    expect(out.pdf).toBeUndefined()
    expect(out.platform).toEqual([])
    expect(out.fonts).toEqual([{ family: 'de-pf0', bytes: EM, weight: 400, italic: false }])
    expect(out.pages.map((p) => [p.w, p.h])).toEqual([[816, 1056]])
    expect(out.pages[0].svg).toContain(`font-family="'de-pf0', sans-serif"`)
    expect(words(out.pages[0])).toEqual(['Total', 'due'])
  })

  test('text no file serves is measured and drawn by the platform, as it is, and there is no PDF file', async () => {
    await withCanvas(async () => {
      const { engine, warnings } = await open([{ name: 'One', rows: row(1, [viet]) }])
      const out = await ask(engine, { pdf: true })
      expect(out.pdf).toBeUndefined()
      expect(out.platform).toEqual(['Calibri'])
      // ("T…ng" and the rest: what the file serves stays in it, the other characters in the platform's font)
      expect(words(out.pages[0]).join('')).toBe(viet.replace(/ /g, ''))
      expect(out.pages[0].svg).toContain('font-family="&quot;Calibri&quot;, Carlito, sans-serif"')
      expect(out.pages[0].svg).not.toContain('?')
      expect(warnings).toEqual([])
    })
  })

  test('without a canvas such text is in Helvetica, and there is no PDF file either', async () => {
    const { engine } = await open([{ name: 'One', rows: row(1, ['đồng']) }])
    const out = await ask(engine, { pdf: true })
    expect(out.pdf).toBeUndefined()
    expect(out.pages[0].svg).toContain('Helvetica')
  })

  test('no PDF file of a font that may not be embedded, nor of text that a shaper is needed for', async () => {
    for (const [bytes, text] of [
      [buildFont({ family: 'Calibri', fsType: 0x0002, advances: [500, 600], chars: [[0x41, 1]] }), 'AAA'],
      [buildFont({ family: 'Calibri', advances: [500, 600], chars: [[0x5d0, 1]] }), 'אאא'],
    ] as const) {
      const { engine } = await open([{ name: 'One', rows: row(1, [text]) }])
      await engine.call('fonts.set', [[{ family: 'Calibri', src: bytes }]])
      const out = await ask(engine, { pdf: true })
      expect(out.pdf).toBeUndefined()
      expect(out.fonts.length).toBe(1)
    }
  })

  test('pages no PDF file can come of are not drawn past the 1,000 that are answered', async () => {
    const breaks = Array.from({ length: 2000 }, (_, i) => `<brk id="${i + 1}" man="1"/>`).join('')
    const rows = Array.from({ length: 2001 }, (_, i) => row(i + 1, ['đ'])).join('')
    const { engine } = await open([{ name: 'Long', rows, tail: `<rowBreaks count="2000" manualBreakCount="2000">${breaks}</rowBreaks>` }])
    const draw = SheetDrawer.prototype.page
    let drawn = 0
    SheetDrawer.prototype.page = function (i, num) {
      drawn++
      return draw.call(this, i, num)
    }
    try {
      await withCanvas(async () => {
        const out = await ask(engine, { pdf: true })
        expect([out.pages.length, out.total, drawn]).toEqual([1000, 2001, 1000])
      })
    } finally {
      SheetDrawer.prototype.page = draw
    }
  }, 30_000)

  test('right-to-left text: the PDF file is written where a shaper sets it, and the pages a browser paints say which text is', async () => {
    const { engine } = await open([{ name: 'One', rows: row(1, ['שלום עולם', 'Total']) }])
    const chars = [...new Set('שלום עולםTotal')].map((c): [number, number] => [c.codePointAt(0)!, 1]).sort((a, b) => a[0] - b[0])
    await engine.call('fonts.set', [[{ family: 'Calibri', src: buildFont({ family: 'Calibri', advances: [500, 600], chars }) }]])
    // (no shaper: the browser draws it, each word an element of its own, the first word at the right)
    const out = await ask(engine, { pdf: true })
    expect(out.pdf).toBeUndefined()
    const rtl = [...out.pages[0].svg.matchAll(/<text x="([\d.]+)"[^>]*direction="rtl" text-anchor="end">([^<]*)<\/text>/g)].map((m) => [m[2], Number(m[1])] as const)
    expect(rtl.map((w) => w[0]).sort()).toEqual(['עולם', 'שלום'])
    const at = Object.fromEntries(rtl)
    expect(at['שלום']).toBeGreaterThan(at['עולם'])
    engine.shaper = { shape: (_, text) => [...text].map((_, i) => ({ glyph: 1, cluster: i, advance: 600, dx: 0, dy: 0 })) }
    await engine.call('fonts.set', [[{ family: 'Calibri', src: buildFont({ family: 'Calibri', advances: [500, 600], chars }) }]])
    expect((await ask(engine, { pdf: true })).pdf).toBeDefined()
  })

  test("numbers and dates are written with the reader's signs, a General number giving up decimals by them too", async () => {
    const styles = `<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><cellXfs count="3"><xf/><xf numFmtId="4"/><xf numFmtId="14"/></cellXfs></styleSheet>`
    const rows = '<row r="1"><c r="A1" s="1"><v>1234567.5</v></c><c r="B1" s="2"><v>45292</v></c><c r="C1"><v>3.14159265358979</v></c></row>'
    const engine = new Engine(() => {})
    await engine.open(await book({ sheets: [{ name: 'A', rows, head: '<cols><col min="1" max="2" width="20" customWidth="1"/></cols>' }], styles }), { name: 'book.xlsx' })
    const shown = { decimal: ',', group: '.', date: 'dd.mm.yyyy' }
    expect(words((await ask(engine, { shown })).pages[0])).toEqual(['1.234.567,50', '01.01.2024', expect.stringMatching(/^3,14\d*$/)])
    expect(words((await ask(engine)).pages[0])).toEqual(['1,234,567.50', '1/1/2024', expect.stringMatching(/^3\.14\d*$/)])
  })

  test("a CSV file's columns are as wide on paper as on screen: a long number is whole", async () => {
    await withCanvas(async () => {
      const engine = new Engine(() => {})
      await engine.open(new TextEncoder().encode('id,code\n123456789,1234567890123456\n87654321,x\n'), { name: 'list.csv' })
      expect(words((await ask(engine)).pages[0])).toEqual(['id', 'code', '123456789', '1234567890123456', '87654321', 'x'])
    })
  })

  test('pages given up before their turn are not drawn; what is asked afterwards is', async () => {
    const { engine } = await open([{ name: 'One', rows: row(1, ['a']) }, { name: 'Two', rows: row(1, ['b']) }])
    // (both behind a write, as after typing)
    void engine.call('xlsx.set', [0, [{ r: 4, c: 0, v: 'x' }]])
    const given = engine.call('pages.svg', [{}])
    given.catch(() => {})
    void engine.call('pages.cancel', [])
    await expect(given).rejects.toThrow('given up')
    expect((await ask(engine)).pages).toHaveLength(2)
  })

  test('there is a place to give pages up before each sheet is laid out', async () => {
    const { wb } = await open([{ name: 'One', rows: row(1, ['a']) }, { name: 'Two', rows: row(1, ['b']) }])
    let asked = 0
    const stop = async () => {
      if (++asked) throw new Error('given up')
    }
    await expect(workbookPages(wb, [1], { ...opts(), between: stop })).rejects.toThrow('given up')
    expect(wb.sheetsData.has(1)).toBe(false)
  })

  test('the pages show the workbook as edited; `pdf` and `pages` are as before', async () => {
    const { engine } = await open([{ name: 'One', rows: row(1, ['before']) }])
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: 'after' }]])
    expect(words((await ask(engine)).pages[0])).toEqual(['after'])
    expect(((await engine.call('pages', [{}])) as PortablePages).pages[0].items.length).toBeGreaterThan(0)
  })

  test('more pages than a browser can hold are cut, and it says so', async () => {
    const breaks = Array.from({ length: 2000 }, (_, i) => `<brk id="${i + 1}" man="1"/>`).join('')
    const rows = Array.from({ length: 2001 }, (_, i) => row(i + 1, ['x'])).join('')
    const { engine, warnings } = await open([{ name: 'Long', rows, tail: `<rowBreaks count="2000" manualBreakCount="2000">${breaks}</rowBreaks>` }])
    const cut = await ask(engine)
    expect([cut.pages.length, cut.total]).toEqual([1000, 2001])
    // (the viewer tells it, each time: a warning of the engine is told once a document)
    expect(warnings).toEqual([])
    // (a PDF file the engine writes itself is not held by a browser as elements: all its pages)
    const { pdf } = await ask(engine, { pdf: true })
    expect(await pdf!.text()).toContain('/Count 2001')
  }, 30_000)
})

/** the items of a page, groups counted and the items in them */
const itemCount = (items: DrawItem[]): number => items.reduce((n, it) => n + 1 + (it.t === 'group' ? itemCount(it.items) : 0), 0)

/** the lines of a page with a stroke of this color (r, g, b) as [x0, y0, x1, y1] in the matrix of the sheet's group */
function strokes(page: Page, rgb: string): number[][] {
  return flat(page.items)
    .filter((e) => e.it.t === 'path' && e.it.stroke?.paint.t === 'color' && `${e.it.stroke.paint.color.r},${e.it.stroke.paint.color.g},${e.it.stroke.paint.color.b}` === rgb)
    .map(({ it }) => (it as Extract<DrawItem, { t: 'path' }>).d.flatMap((s) => (s.k === 'Z' || s.k === 'C' ? [] : [s.x, s.y])))
}

describe('limits: what a crafted file cannot make the engine hold or spend', () => {
  /** n rows of one number each, 20 px high: 45 fit a page */
  const numbers = (n: number, extra: Partial<PrintSheet> = {}): PrintSheet => ({ name: 'N', rows: Array.from({ length: n }, (_, i) => row(i + 1, [i + 1])).join(''), ...extra })

  test('pages are drawn up to a budget of drawing items; the pages after are left out with a warning, the sheets after them too', async () => {
    const { wb } = await open([numbers(500), numbers(100, { name: 'Second' })])
    const warnings: string[] = []
    // (a page of 45 numbers is 138 items: a budget of 300 is crossed by the third page, which is kept)
    const cut = await workbookPages(wb, [0, 1], { ...opts(warnings), maxItems: 300 })
    expect(cut.pages.length).toBe(3)
    expect(cut.count).toBe(3)
    expect(warnings).toEqual(['Only the first 3 pages are written: drawing more would take too much memory'])
    expect(cut.pages.reduce((n, p) => n + itemCount(p.items), 0)).toBe(3 * 138)
    // a budget of one item still writes a page
    expect((await workbookPages(wb, [0], { ...opts(), maxItems: 1 })).pages.length).toBe(1)
    // an ordinary workbook is far from the default budget: all its pages, no warning
    const ok: string[] = []
    const all = await workbookPages(wb, [0, 1], opts(ok))
    expect(all.pages.length).toBe(all.count)
    expect(all.count).toBe(12 + 3)
    expect(ok).toEqual([])
    // pages not asked for are not drawn, so they take none of the budget: the one asked for after the others is there
    const some = await workbookPages(wb, [0], { ...opts(ok), maxItems: 300 }, (i) => i === 11)
    expect(some.pages.length).toBe(1)
    expect(ok).toEqual([])
  })

  test('gridlines are drawn as runs: a line along a column is one piece unless a merged cell or text running over it breaks it', async () => {
    const rows = Array.from({ length: 8 }, (_, i) => row(i + 1, [1, 2, 3, 4, 5, 6])).join('')
    const sheet: PrintSheet = { name: 'G', rows, tail: '<mergeCells count="1"><mergeCell ref="B2:C3"/></mergeCells><printOptions gridLines="1"/>' }
    const { wb } = await open([sheet])
    const { pages } = await workbookPages(wb, [0], opts())
    const lines = strokes(pages[0], '166,166,166')
    // 7 lines down and 9 across, the one between B and C cut in two by the merged cell, and the one under its first row too
    expect(lines.length).toBe(7 + 9 + 2)
    const length = lines.reduce((n, [x0, y0, x1, y1]) => n + Math.hypot(x1 - x0, y1 - y0), 0)
    // 7 lines of 8 rows of 20 px less the 2 rows of the merged cell, 9 of 6 columns of 64 px less its 2 columns
    expect(length).toBe(7 * 160 - 40 + 9 * 384 - 128)
  })

  test('repeated rows and columns take at most half of a page: the rest are dropped with a warning, the cells still flow', async () => {
    const names = '<definedName name="_xlnm.Print_Titles" localSheetId="0">N!$A:$ZZ,N!$1:$2000</definedName>'
    const rows = Array.from({ length: 3000 }, (_, i) => row(i + 1, Array.from({ length: 20 }, (_, c) => c + i))).join('')
    const { wb } = await open([{ name: 'N', rows }], names)
    const warnings: string[] = []
    const d = await SheetDrawer.open(wb, 0, opts(warnings))
    // 456 px of 912 hold 22 rows of 20 px; 340.8 of 681.6 hold 5 columns of 64 px
    expect(warnings).toEqual([expect.stringContaining('rows 1-2000'), expect.stringContaining('columns A-ZZ')])
    expect(warnings[0]).toContain('only 1-22 are repeated')
    expect(warnings[1]).toContain('only A-E are repeated')
    const later = d.plan.pages.filter((p) => p.body.r0 > 21 && p.body.c0 > 4)
    expect(later[0].titleRows).toEqual([0, 21])
    expect(later[0].titleCols).toEqual([0, 4])
    // the body gets what is left: 23 rows (not one a page, as when the titles took the whole page)
    expect(later[0].body.r1 - later[0].body.r0 + 1).toBe(23)
    expect(d.plan.pages.length).toBeLessThan(1000)
    const page = await d.page(d.plan.pages.indexOf(later[0]), { number: 1, total: 1, nth: 1 })
    expect(itemCount(page.items)).toBeLessThan(3000)
  })

  test('the used range of a long sheet with many merged cells is found in a sweep, not by asking every merge about every row', async () => {
    const N = 40_000
    // a short text in A of every row, a merged cell beside it in every row
    const rows = Array.from({ length: N }, (_, i) => row(i + 1, ['a'])).join('')
    const merges = Array.from({ length: N }, (_, i) => `<mergeCell ref="K${i + 1}:L${i + 1}"/>`).join('')
    const { wb } = await open([{ name: 'M', rows, tail: `<mergeCells count="${N}">${merges}</mergeCells>` }])
    const t0 = performance.now()
    const d = await SheetDrawer.open(wb, 0, opts(), 1)
    const ms = performance.now() - t0
    // the merged cells reach L
    expect(d.plan.pages[0].area).toEqual({ r0: 0, c0: 0, r1: N - 1, c1: 11 })
    // (every row asked every merge before: 40,000 × 40,000 comparisons, 14 s where this was measured; now under half
    // a second)
    expect(ms).toBeLessThan(5000)
  })

  test('the used range: text over a merged cell runs over nothing, text beside it takes the columns it runs over', async () => {
    const text = 'a text much wider than its column'
    const merged = (skip: number) => Array.from({ length: 200 }, (_, i) => (i + 1 === skip ? '' : `<mergeCell ref="B${i + 1}:C${i + 1}"/>`)).join('')
    const sheet = (skip: number): PrintSheet => ({ name: 'M', rows: Array.from({ length: 200 }, (_, i) => row(i + 1, [null, text])).join(''), tail: `<mergeCells count="199">${merged(skip)}</mergeCells>` })
    // every text is in a merged cell B:C: the range ends at C
    const all = await open([sheet(0)])
    expect((await SheetDrawer.open(all.wb, 0, opts())).plan.pages[0].area).toEqual({ r0: 0, c0: 1, r1: 199, c1: 2 })
    // one is not: its text runs on to H (33 letters, 484 px from B)
    const gap = await open([sheet(100)])
    expect((await SheetDrawer.open(gap.wb, 0, opts())).plan.pages[0].area).toEqual({ r0: 0, c0: 1, r1: 199, c1: 7 })
  })

  test('a row without a height grows to show its turned text, as the grid does; a row with a height is left as it is', async () => {
    const rows = row(1, [{ s: S.up, v: 'abcdefghij' }]) + row(2, ['x']) + row(3, [{ s: S.up, v: 'abcdefghij' }], ' ht="15" customHeight="1"') + row(4, ['y']) + row(5, [{ s: S.stack, v: 'abc' }]) + row(6, ['z'])
    const { wb } = await open([{ name: 'R', rows }])
    const { pages } = await workbookPages(wb, [0], opts())
    const top = 0.75 * 96
    const at = (text: string) => texts(pages[0]).find((t) => t.text === text)!.y - top
    // ten letters of 14.667 px turned a quarter: 147 px and 3 of padding; row 2 is the default 20 px under it
    expect(at('x')).toBeGreaterThan(150)
    expect(at('x')).toBeLessThan(170)
    // row 3 keeps its 20 px (15 pt)
    expect(at('y') - at('x')).toBeGreaterThan(30)
    expect(at('y') - at('x')).toBeLessThan(60)
    // stacked: a letter a line, 3 lines of 17.6 px and 3: 56 px
    expect(at('z') - at('y')).toBeGreaterThan(70)
    // the turned text is whole in its cell: its clip is the grown row's, or the 20 px the sheet says
    const clips = (text: string) => {
      const out: number[] = []
      const walk = (items: DrawItem[], c?: number) => {
        for (const it of items) {
          if (it.t === 'group') walk(it.items, it.clip && it.clip.length > 2 ? (it.clip[2] as { y: number }).y - (it.clip[0] as { y: number }).y : c)
          else if (it.t === 'text' && it.text === text && c !== undefined) out.push(c)
        }
      }
      walk(pages[0].items)
      return out
    }
    const [grown, kept] = clips('abcdefghij')
    expect(grown).toBeGreaterThanOrEqual(147)
    expect(kept).toBe(20)
  })

  test('<col> elements: the last one over a column gives its width and style, and thousands of them cost no more than the columns', async () => {
    const many = Array.from({ length: 50_000 }, () => '<col min="1" max="16384" width="5" customWidth="1"/>').join('')
    const head = (last: string) => `<cols><col min="4" max="4" width="9" style="${S.band}" customWidth="1"/>${many}<col min="1" max="16384" width="10" customWidth="1"/><col min="2" max="3" width="15" customWidth="1"/>${last}</cols>`
    const rows = row(1, ['a', 'b', 'c', null, 'e'])
    const { wb } = await open([{ name: 'C', rows, head: head('') }])
    const t0 = performance.now()
    const { pages } = await workbookPages(wb, [0], opts())
    const ms = performance.now() - t0
    // (each <col> looped over its 16,384 columns before: 39 s where this was measured; now a column is set once, 0.3 s)
    expect(ms).toBeLessThan(5000)
    const left = 0.7 * 96
    const x = Object.fromEntries(texts(pages[0]).map((t) => [t.text, t.x - left]))
    // A: 10 characters of 7 px, B and C: 15, D: 10 again (the later element has no style: D is not filled)
    expect([x.a, x.b, x.c, x.e].map((v) => Math.round(v))).toEqual([3, 73, 178, 353])
    const fills = flat(pages[0].items).filter((e) => e.it.t === 'path' && e.it.fill?.t === 'color' && e.it.fill.color.r === 217 && e.it.fill.color.g === 225)
    expect(fills.length).toBe(0)
    // the style of the element that comes last is the column's: D is filled
    const styled = await open([{ name: 'C', rows, head: head(`<col min="4" max="4" width="10" style="${S.band}" customWidth="1"/>`) }])
    const again = await workbookPages(styled.wb, [0], opts())
    expect(flat(again.pages[0].items).filter((e) => e.it.t === 'path' && e.it.fill?.t === 'color' && e.it.fill.color.r === 217 && e.it.fill.color.g === 225).length).toBe(1)
  })

  test('a header or footer is cut to a few thousand characters with a warning, and laid out once for pages that differ only in their numbers', async () => {
    const long = 'x'.repeat(200_000)
    const hf = `<headerFooter><oddHeader>&amp;L${long}&amp;CReport</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>`
    const rows = Array.from({ length: 100 }, (_, i) => row(i + 1, [i])).join('')
    const { wb } = await open([{ name: 'H', rows, tail: hf }])
    const warnings: string[] = []
    const t0 = performance.now()
    const { pages } = await workbookPages(wb, [0], opts(warnings))
    const ms = performance.now() - t0
    expect(pages.length).toBe(3)
    expect(warnings).toEqual(['A header or footer longer than 2000 characters is cut'])
    // (200 KB laid out on each page took some 50 ms a page; the cut text, once, a few)
    expect(ms).toBeLessThan(3000)
    const xs = (page: Page) => texts(page).filter((t) => /^x+$/.test(t.text)).reduce((n, t) => n + t.text.length, 0)
    expect(xs(pages[0])).toBe(2000)
    expect(textOf(pages[0])).toContain('Report')
    // the header (no field in it) is the same drawing on every page; the footer, with the number of its page, is not
    const header = (p: Page) => (p.items[2] as Extract<DrawItem, { t: 'group' }>).items
    const footer = (p: Page) => (p.items[p.items.length - 1] as Extract<DrawItem, { t: 'group' }>).items
    expect(header(pages[1])).toBe(header(pages[0]))
    expect(footer(pages[1])).not.toBe(footer(pages[0]))
    expect(textOf(pages[1])).toContain('Page 2 of 3')
    expect(textOf(pages[2])).toContain('Page 3 of 3')
  })

  test('a workbook of chart sheets alone says it has no worksheets, not that they are hidden', async () => {
    const { engine } = await open([{ name: 'Chart', rows: '', kind: 'chartsheet' }])
    await expect(engine.call('pdf', [{}])).rejects.toThrow(/no worksheets to print/)
  })

  test('after a cut by the item budget, &N is the number of pages written, not the number planned; without a cut no header is drawn twice', async () => {
    const hf = '<headerFooter><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>'
    const { wb } = await open([numbers(500, { tail: hf })])
    const proto = SheetDrawer.prototype as unknown as { headerFooter: (...a: unknown[]) => Promise<DrawItem[]> }
    const original = proto.headerFooter
    let calls = 0
    proto.headerFooter = function (this: unknown, ...a: unknown[]) {
      calls++
      return original.apply(this, a)
    }
    try {
      // 12 pages planned, 3 written (a page is 138 items: 300 is crossed by the third)
      const cut = await workbookPages(wb, [0], { ...opts(), maxItems: 300 })
      expect(cut.pages.length).toBe(3)
      cut.pages.forEach((p, i) => {
        expect(textOf(p)).toContain(`Page ${i + 1} of 3`)
        expect(textOf(p)).not.toContain('of 12')
        // (the footer is there once: the one drawn again took the place of the first)
        expect(textOf(p).match(/Page/g)?.length).toBe(1)
      })
      // the three drawn with the number planned, and again with the number written
      expect(calls).toBe(3 + 3)
      // no cut: each page's header and footer is drawn once, with the number of pages
      calls = 0
      const all = await workbookPages(wb, [0], opts())
      expect(all.pages.length).toBe(12)
      expect(textOf(all.pages[11])).toContain('Page 12 of 12')
      expect(calls).toBe(12)
    } finally {
      proto.headerFooter = original
    }
  })

  test('one page holds at most its own number of items: the cells past it are left out, with one warning', async () => {
    // 30 rows of 10 cells with a fill, borders and text: all on one page
    const rows = Array.from({ length: 30 }, (_, i) => row(i + 1, Array.from({ length: 10 }, (_, c) => ({ s: S.header, v: `r${i}c${c}` })))).join('')
    const { wb } = await open([{ name: 'D', rows }])
    const ok: string[] = []
    const whole = await workbookPages(wb, [0], opts(ok))
    expect(whole.pages.length).toBe(1)
    // an ordinary page is far below the limit: all 300 cells, no warning
    expect(ok).toEqual([])
    expect(texts(whole.pages[0]).filter((t) => /^r\d+c\d+$/.test(t.text)).length).toBe(300)
    expect(itemCount(whole.pages[0].items)).toBeGreaterThan(1500)
    // a room of 400 items: the cells after them are not drawn (the cell that crosses it is kept whole)
    const warnings: string[] = []
    const cut = await workbookPages(wb, [0], { ...opts(warnings), maxPageItems: 400 })
    const kept = itemCount(cut.pages[0].items)
    expect(kept).toBeGreaterThan(300)
    expect(kept).toBeLessThan(450)
    const words = texts(cut.pages[0]).map((t) => t.text)
    expect(words).toContain('r0c0')
    expect(words).not.toContain('r29c9')
    expect(warnings).toEqual([expect.stringContaining('holds more than 400 drawing items')])
    // the room is the page's, not each block's: repeated rows and columns take from it too
    const names = '<definedName name="_xlnm.Print_Titles" localSheetId="0">D!$A:$A,D!$1:$1</definedName>'
    const { wb: wb2 } = await open([{ name: 'D', rows }], names)
    const titled = await workbookPages(wb2, [0], { ...opts(), maxPageItems: 400 })
    expect(itemCount(titled.pages[0].items)).toBeLessThan(450)
  })

  test('the merged cells over a page\'s rows are found in an index, not by asking every merge on every page', async () => {
    // 5,000 rows of 4 merged cells each: 112 pages, 20,000 merges. Every page asked every merge (twice, with the cells
    // it reads): 14.2 million reads of a merge's fields before, 1.1 million now (the sort that builds the index)
    const N = 5000
    const rows = Array.from({ length: N }, (_, i) => row(i + 1, ['a'])).join('')
    const merges = Array.from({ length: N }, (_, i) => ['B', 'E', 'H', 'K'].map((c) => `<mergeCell ref="${c}${i + 1}:${String.fromCharCode(c.charCodeAt(0) + 1)}${i + 1}"/>`).join('')).join('')
    const { wb } = await open([{ name: 'M', rows, tail: `<mergeCells count="${4 * N}">${merges}</mergeCells>` }])
    await wb.loadSheet(0, () => {})
    await wb.settled()
    const data = (wb as unknown as { sheetsData: Map<number, { merges: { r0: number; r1: number; c0: number; c1: number }[] }> }).sheetsData.get(0)!
    let reads = 0
    data.merges = data.merges.map((m) => {
      const o = {} as typeof m
      for (const k of ['r0', 'r1', 'c0', 'c1'] as const) Object.defineProperty(o, k, { get: () => (reads++, m[k]), enumerable: true })
      return o
    })
    const d = await SheetDrawer.open(wb, 0, opts())
    reads = 0
    for (let i = 0; i < d.plan.pages.length; i++) await d.page(i, { number: i + 1, total: d.plan.pages.length, nth: i })
    expect(d.plan.pages.length).toBeGreaterThan(100)
    expect(reads).toBeLessThan(3_000_000)
  })

  test('the merge index gives the merges over some rows, as a scan of all of them would, in the order the sheet lists them', () => {
    let seed = 7
    const rand = (n: number) => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n)
    const merges = Array.from({ length: 300 }, () => {
      const r0 = rand(200)
      const c0 = rand(20)
      return { r0, c0, r1: r0 + rand(12), c1: c0 + rand(5) }
    })
    const index = new MergeIndex(merges)
    for (let k = 0; k < 200; k++) {
      const a = rand(210)
      const b = a + rand(30)
      expect(index.over(a, b)).toEqual(merges.filter((m) => m.r1 >= a && m.r0 <= b))
    }
    expect(new MergeIndex([]).over(0, 10)).toEqual([])
  })
})

describe('a number format that fills the width of its cell (#182)', () => {
  const page = async (code: string, v: number, style: number = S.money) => {
    const { wb } = await open([{ name: 'A', rows: `<row r="1"><c r="A1" s="${style}"><v>${v}</v></c></row>`, head: '<cols><col min="1" max="1" width="20" customWidth="1"/></cols>' }])
    const { xfs } = (wb as unknown as { styles: { xfs: { numFmt: string }[] } }).styles
    xfs[style] = { ...xfs[style], numFmt: code }
    return texts((await workbookPages(wb, [0], opts())).pages[0])
  }
  const LEFT = 0.7 * 96 + 3
  test('the currency sign at the left edge of the cell, the number at the right', async () => {
    const accounting = await page('"$"* #,##0.00', 1234.5)
    expect(accounting.map((t) => t.text)).toEqual(['$', '1,234.50'])
    expect(accounting[0].x).toBeCloseTo(LEFT, 1)
    const plain = await page('#,##0.00', 1234.5)
    expect(accounting[1].x).toBeCloseTo(plain[0].x, 1)
    // (whatever the cell's alignment, as in Excel)
    expect((await page('"$"* #,##0.00', 1234.5, S.center)).map((t) => t.x)).toEqual(accounting.map((t) => t.x))
  })
  test('another character is repeated between them, whole', async () => {
    const [stars, n] = await page('**0', 7)
    expect(stars.text).toMatch(/^\*+$/)
    expect(LEFT + stars.text.length * stars.size).toBeLessThanOrEqual(n.x + 0.1)
    expect(LEFT + (stars.text.length + 1) * stars.size).toBeGreaterThan(n.x)
    const only = await page('**', 7)
    expect(only.map((t) => t.text)).toEqual([expect.stringMatching(/^\*{5,}$/)])
  })
})
