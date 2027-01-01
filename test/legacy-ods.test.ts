import { describe, expect, test } from 'bun:test'
import { OdfStyles, parseOdfXml } from '../src/core/legacy/odf/common'
import { excelFormat } from '../src/core/legacy/odf/ods-format'
import { excelFormula } from '../src/core/legacy/odf/ods-formula'
import { convertFlatOdf, convertOdfZip } from '../src/core/legacy'
import { Engine } from '../src/core/worker/engine'
import type { BlockOut, CellDetail, SheetProgress } from '../src/core/xlsx/types'
import type { DocComment } from '../src/core/comments'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'

const fixture = async (name: string) => new Uint8Array(await Bun.file(`${import.meta.dir}/fixtures/legacy/${name}`).arrayBuffer())

/** opens a file in the engine; `sheet(i)` loads a sheet and reads its first rows */
async function openBook(bytes: Uint8Array, name = 'book.ods') {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(new Blob([bytes as Uint8Array<ArrayBuffer>]), { name })
  const sheet = async (index: number, rows = 100) => {
    await engine.call('xlsx.load', [index])
    const done = () => events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === index && e.data.done)
    for (let i = 0; i < 1000 && !done(); i++) await new Promise((r) => setTimeout(r, 5))
    const all = events.filter((e) => e.event === 'xlsx:progress' && e.data.sheet === index).map((e) => e.data as SheetProgress)
    const progress: SheetProgress = { ...Object.assign({}, ...all), rowSizes: all.flatMap((p) => p.rowSizes) }
    const block = (await engine.call('xlsx.block', [index, 0, rows])) as BlockOut
    const cell = (r: number, c: number) => block.rows.find((x) => x.r === r)?.cells.find((x) => x[0] === c)
    const text = (r: number, c: number) => cell(r, c)?.[1] ?? ''
    const style = (r: number, c: number) => info.xlsx!.styles[cell(r, c)?.[2] ?? 0]
    const detail = async (r: number, c: number) => (await engine.call('xlsx.cell', [index, r, c])) as CellDetail | undefined
    const row = (r: number, n: number) => Array.from({ length: n }, (_, c) => text(r, c))
    return { progress, block, cell, text, style, detail, row }
  }
  return { engine, info, sheet }
}

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" ' +
  'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
  'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"'

/** an .ods package around spreadsheet content (`auto`: automatic styles of content.xml, `styles`: office:styles) */
async function ods(body: string, opts: { auto?: string; styles?: string; settings?: string; extra?: [string, string][] } = {}): Promise<Uint8Array> {
  const files = new Map<string, string>([
    ['mimetype', 'application/vnd.oasis.opendocument.spreadsheet'],
    [
      'content.xml',
      `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3"><office:automatic-styles>${opts.auto ?? ''}</office:automatic-styles>` +
        `<office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`,
    ],
    ['styles.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}><office:styles>${opts.styles ?? ''}</office:styles></office:document-styles>`],
    ...(opts.extra ?? []),
  ])
  if (opts.settings) files.set('settings.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-settings ${NS}><office:settings>${opts.settings}</office:settings></office:document-settings>`)
  return new Uint8Array(await (await writeZip(files)).arrayBuffer())
}

/** a flat .fods around spreadsheet content */
const fods = (body: string) =>
  new TextEncoder().encode(`<office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document>`)

/** the parts of the XLSX an .ods or a .fods converts to */
async function converted(bytes: Uint8Array) {
  const conv = bytes[0] === 0x3c ? await convertFlatOdf(bytes) : await convertOdfZip(await ZipArchive.open(new BlobSource(new Blob([bytes as Uint8Array<ArrayBuffer>]))))
  const zip = await ZipArchive.open(new BlobSource(conv!.file))
  return (path: string) => zip.text(path)
}

/** a comment's cell: [row, column] */
const cellOf = (c: DocComment) => (c.at && 'r' in c.at ? [c.at.r, c.at.c] : undefined)

const cellXml = (attrs: string, text?: string) => `<table:table-cell ${attrs}>${text !== undefined ? `<text:p>${text}</text:p>` : ''}</table:table-cell>`

describe('ods → xlsx: the sample', () => {
  test('sheets, values with their formats, formulas, merges, frozen panes, look', async () => {
    const { info, sheet, engine } = await openBook(await fixture('sample.ods'))
    expect(info.kind).toBe('xlsx')
    expect(info.converted).toBe('ods')
    expect(info.xlsx!.sheets.map((s) => [s.name, s.hidden])).toEqual([
      ['Sales', false],
      ['Notes', false],
      ['Data', false],
      ['Lookup', true],
    ])
    const s = await sheet(0)
    expect(s.text(0, 0)).toBe('Sales by region — FY2026')
    expect(s.progress.merges).toContainEqual({ r0: 0, c0: 0, r1: 0, c1: 5 })
    expect(s.progress.frozen).toEqual({ rows: 2, cols: 1 })
    expect(s.row(1, 6)).toEqual(['Region', 'Date', 'Units', 'Price', 'Revenue', 'Margin'])
    // dates, integers, currency, a formula with its cached value, percentages: numbers shown with their formats
    const r2 = s.row(2, 7)
    expect(r2[1]).toBe('2026-01-15')
    expect(r2[3]).toMatch(/^\$\d+\.\d\d$/)
    expect(Number(r2[4].replace(/,/g, ''))).toBeCloseTo(Number(r2[2]) * Number(r2[3].slice(1)), 2)
    expect(r2[5]).toMatch(/^\d+\.\d%$/)
    expect(s.cell(2, 1)![3]).toBe(1)
    expect((await s.detail(2, 4))!.formula).toBe('=C3*D3')
    // a formula on another (hidden) sheet
    expect((await s.detail(2, 6))!.formula).toBe('=VLOOKUP(A3,Lookup!$A$1:$B$5,2,0)')
    expect(s.text(62, 0)).toBe('Total')
    expect((await s.detail(62, 4))!.formula).toBe('=SUM(E3:E62)')
    // negative numbers in red parentheses, booleans, long dates, durations
    expect(s.text(3, 7)).toBe('(42.50)')
    expect(s.cell(3, 7)![4]).toBe('#ff0000')
    expect(s.text(5, 7)).toBe('TRUE')
    expect(s.text(6, 7)).toBe('Sunday, December 31, 2023 6:00 PM')
    expect(s.text(7, 7)).toBe('36:30:00')
    // header look: bold white text on blue, a bottom line; the title larger
    expect(s.style(1, 0)).toMatchObject({ fontWeight: 700, color: '#ffffff', background: '#4472c4', textAlign: 'center' })
    expect(String(s.style(1, 0).borderBottom)).toContain('#8ea9db')
    expect(s.style(0, 0)).toMatchObject({ fontWeight: 700, fontSize: '16pt', color: '#1f3864' })
    expect(s.style(2, 0).background).toBe('#d9e1f2')
    expect(s.style(3, 0).background).toBeUndefined()
    // column widths (3.5cm), the default font
    expect(s.progress.colInfo!.find((c) => c.min === 0)!.w).toBe(132)
    expect(info.xlsx!.baseFont).toMatchObject({ fontSize: '10pt' })
    // the comment on the Revenue header
    const comments = (await engine.call('comments.list', [])) as DocComment[]
    expect(comments.map((c) => [c.author.name, c.text, cellOf(c)])).toEqual([['Sample Author', 'Units × Price, computed by the spreadsheet.', [1, 4]]])

    const notes = await sheet(1)
    expect(notes.text(0, 0)).toContain('\nA second paragraph in the same cell.')
    expect(notes.style(0, 0)).toMatchObject({ whiteSpace: 'pre-wrap', alignItems: 'flex-start' })
    expect(notes.style(0, 1)).toMatchObject({ fontStyle: 'italic', textDecoration: 'underline' })
    expect(notes.text(1, 0)).toBe('See the project website')
    expect(notes.style(2, 0).paddingLeft).toBeDefined()
    expect(notes.style(5, 0)).toMatchObject({ textDecoration: 'line-through', color: '#c00000', fontSize: '12pt' })
    expect(notes.style(5, 1).textRotate).toBe(90)
    expect(notes.progress.gridLines).toBe(false)

    const data = await sheet(2, 500)
    expect(data.progress.rows).toBe(401)
    expect(data.row(400, 2)).toEqual(['400', 'Item 400'])
  })

  test('workbook parts: defined names, hyperlinks, autofilter, tab color, page setup, header and footer', async () => {
    const part = await converted(await fixture('sample.ods'))
    const wb = await part('xl/workbook.xml')
    expect(wb).toContain('<definedName name="Revenue">Sales!$E$3:$E$62</definedName>')
    expect(wb).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="2" hidden="1">Data!$A$1:$D$401</definedName>')
    const notes = await part('xl/worksheets/sheet2.xml')
    expect(notes).toContain('<tabColor rgb="FFC00000"/>')
    expect(notes).toContain('<hyperlink ref="A2" r:id="rId1"/>')
    expect(await part('xl/worksheets/_rels/sheet2.xml.rels')).toContain('Target="https://example.com/" TargetMode="External"')
    expect(await part('xl/worksheets/sheet3.xml')).toContain('<autoFilter ref="A1:D401"/>')
    const sales = await part('xl/worksheets/sheet1.xml')
    expect(sales).toContain('<pageSetup paperSize="9" orientation="landscape"/>')
    expect(sales).toContain('<oddHeader>&amp;C&amp;A</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter>')
    expect(sales).toContain('<legacyDrawing r:id=')
    expect(await part('[Content_Types].xml')).toContain('<Override PartName="/xl/comments1.xml"')
  })

  test('saving writes an Excel workbook', async () => {
    const { engine } = await openBook(await fixture('sample.ods'))
    const xlsx = (await engine.call('save', [])) as Blob
    const again = await openBook(new Uint8Array(await xlsx.arrayBuffer()), 'book.xlsx')
    expect(again.info.converted).toBeUndefined()
    expect(again.info.xlsx!.sheets.map((s) => s.name)).toEqual(['Sales', 'Notes', 'Data', 'Lookup'])
    const s = await again.sheet(0)
    expect(s.text(1, 4)).toBe('Revenue')
    expect((await s.detail(62, 4))!.formula).toBe('=SUM(E3:E62)')
  })

  test('flat XML (.fods)', async () => {
    const bytes = await fixture('sample.fods')
    const conv = await convertFlatOdf(bytes)
    expect(conv.format).toBe('ods')
    const { info, sheet } = await openBook(bytes, 'sample.fods')
    expect(info.converted).toBe('ods')
    expect(info.xlsx!.sheets.map((s) => s.name)).toEqual(['Sales', 'Notes', 'Lookup'])
    const s = await sheet(0)
    expect(s.row(1, 3)).toEqual(['Region', 'Date', 'Units'])
    expect(s.text(14, 0)).toBe('Total')
    expect(s.progress.frozen).toEqual({ rows: 2, cols: 1 })
    expect(s.style(1, 0)).toMatchObject({ fontWeight: 700, background: '#4472c4' })
  })
})

describe('ods → xlsx: tables', () => {
  test("LibreOffice's huge trailing repeats are not expanded; repeated content is", async () => {
    const body =
      '<table:table table:name="Big"><table:table-column table:number-columns-repeated="16384"/>' +
      // a row with a value repeated over 4 columns, then empty cells to the last column
      `<table:table-row table:number-rows-repeated="3">${cellXml('office:value-type="float" office:value="7" table:number-columns-repeated="4"', '7')}<table:table-cell table:number-columns-repeated="16380"/></table:table-row>` +
      // a formatted row: its fill runs to the last column
      `<table:table-row><table:table-cell table:style-name="fill" table:number-columns-repeated="16384"/></table:table-row>` +
      '<table:table-row table:number-rows-repeated="1048000"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>' +
      '<table:table-row table:style-name="tall" table:number-rows-repeated="572"><table:table-cell table:style-name="fill" table:number-columns-repeated="16384"/></table:table-row>' +
      '</table:table>'
    const auto =
      '<style:style style:name="fill" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffcc00"/></style:style>' +
      '<style:style style:name="tall" style:family="table-row"><style:table-row-properties style:row-height="1cm"/></style:style>'
    const t0 = performance.now()
    const bytes = await ods(body, { auto })
    const { sheet } = await openBook(bytes)
    const s = await sheet(0)
    expect(performance.now() - t0).toBeLessThan(5000)
    expect(s.progress.rows).toBe(4)
    expect(s.progress.cols).toBe(4)
    expect(s.row(2, 5)).toEqual(['7', '7', '7', '7', ''])
    // the formatted row: cells up to the used width, the rest as the row's format
    expect(s.block.rows.find((r) => r.r === 3)!.cells.length).toBe(4)
    expect(s.style(3, 0).background).toBe('#ffcc00')
    const xml = await (await converted(bytes))('xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<row r="4" s="\d+" customFormat="1">/)
    expect(xml.length).toBeLessThan(5000)
  })

  test('rows and columns: heights, widths, hidden, groups, default cell styles, merges', async () => {
    const auto =
      '<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>' +
      '<style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="2in"/></style:style>' +
      '<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="0.5in" style:use-optimal-row-height="false"/></style:style>' +
      '<number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>' +
      '<style:style style:name="money" style:family="table-cell" style:data-style-name="N2"/>'
    const body =
      '<table:table table:name="S"><table:table-column table:style-name="co1"/>' +
      '<table:table-column-group><table:table-column table:style-name="co2" table:visibility="collapse" table:default-cell-style-name="money" table:number-columns-repeated="2"/></table:table-column-group>' +
      `<table:table-row table:style-name="ro1">${cellXml('office:value-type="string" table:number-columns-spanned="2" table:number-rows-spanned="2"', 'Merged')}<table:covered-table-cell/>${cellXml('office:value-type="float" office:value="1234.5"', '1,234.50')}</table:table-row>` +
      `<table:table-row-group><table:table-row table:visibility="collapse"><table:covered-table-cell table:number-columns-repeated="2"/>${cellXml('office:value-type="float" office:value="2"', '2.00')}</table:table-row></table:table-row-group>` +
      '</table:table>'
    const { sheet } = await openBook(await ods(body, { auto }))
    const s = await sheet(0)
    expect(s.progress.merges).toEqual([{ r0: 0, c0: 0, r1: 1, c1: 1 }])
    expect(s.text(0, 0)).toBe('Merged')
    // the column's default cell style formats the value
    expect(s.text(0, 2)).toBe('1,234.50')
    expect(s.progress.colInfo!.find((c) => c.min === 0)!.w).toBe(96)
    expect(s.progress.colInfo!.find((c) => c.min === 1)!.w).toBe(0)
    expect(s.progress.rowSizes).toContainEqual([0, 48])
    expect(s.progress.rowSizes).toContainEqual([1, 0])
    const xml = await (await converted(await ods(body, { auto })))('xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<row r="2" hidden="1" outlineLevel="1">/)
    expect(xml).toMatch(/<col min="2" max="3" width="[\d.]+"[^>]* style="\d+" hidden="1" outlineLevel="1"\/>/)
  })

  test('values: dates with the null date, times, booleans, percentages, errors, paragraphs', async () => {
    const row = (...cells: string[]) => `<table:table-row>${cells.join('')}</table:table-row>`
    const body =
      '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>' +
      '<table:table table:name="V">' +
      row(cellXml('office:value-type="date" office:date-value="2024-03-01"', '03/01/24'), cellXml('office:value-type="date" office:date-value="2024-03-01T13:30:00"', 'x')) +
      row(cellXml('office:value-type="time" office:time-value="PT36H15M00S"', '36:15:00'), cellXml('office:value-type="boolean" office:boolean-value="true"', 'TRUE')) +
      row(cellXml('office:value-type="percentage" office:value="0.25"', '25%'), cellXml('table:formula="of:=1/0" office:value-type="float" office:value="0" calcext:value-type="error"', '#DIV/0!')) +
      row(`<table:table-cell office:value-type="string"><text:p>one<text:s text:c="2"/>two</text:p><text:p>three</text:p></table:table-cell>`, cellXml('table:formula="of:=&quot;a&quot;&amp;&quot;b&quot;" office:value-type="string" office:string-value="ab"', 'ab')) +
      row(cellXml('office:value-type="currency" office:currency="EUR" office:value="12.5"', '12.50 €')) +
      // (a run of spaces of a count that is none: one space, as in the other kinds of files; it threw)
      row(`<table:table-cell office:value-type="string"><text:p>a<text:s text:c="-1"/>b<text:s text:c="9999999999"/></text:p><text:p>c</text:p></table:table-cell>`) +
      '</table:table>'
    const { info, sheet } = await openBook(await ods(body))
    expect(info.xlsx!.date1904).toBe(true)
    const s = await sheet(0)
    expect(s.row(0, 2)).toEqual(['2024-03-01', '2024-03-01 13:30:00'])
    expect(s.row(1, 2)).toEqual(['36:15:00', 'TRUE'])
    expect(s.row(2, 2)).toEqual(['25.00%', '#DIV/0!'])
    expect(s.row(3, 2)).toEqual(['one  two\nthree', 'ab'])
    expect((await s.detail(3, 1))!.formula).toBe('="a"&"b"')
    expect(s.text(4, 0)).toBe('€12.50')
    expect(s.text(5, 0)).toBe('a b' + ' '.repeat(1000) + '\nc')

    // the usual null date: Excel's serials (and its 29 February 1900)
    const old = await openBook(await ods(`<table:table table:name="D">${row(cellXml('office:value-type="date" office:date-value="1900-01-01"', ''), cellXml('office:value-type="date" office:date-value="2026-01-15"', ''))}</table:table>`))
    expect(old.info.xlsx!.date1904).toBe(false)
    const d = await old.sheet(0)
    expect((await d.detail(0, 0))!.value).toBe('1')
    expect((await d.detail(0, 1))!.value).toBe('46037')
  })

  test('dates before the first one Excel has are kept as the text they show', async () => {
    const row = (...cells: string[]) => `<table:table-row>${cells.join('')}</table:table-row>`
    const date = (iso: string, shown: string, more = '') => cellXml(`table:style-name="ce1" ${more} office:value-type="date" office:date-value="${iso}"`, shown)
    const auto =
      '<number:date-style style:name="N1"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year number:style="long"/></number:date-style>' +
      '<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>'
    const cells =
      row(date('1850-03-01', '01.03.1850'), date('1899-12-31', '31.12.1899'), date('1850-03-01', '')) +
      row(date('1850-03-01', '01.03.1850', 'table:formula="of:=DATE(1850;3;1)"')) +
      row(date('1900-01-01', '01.01.1900'), date('1900-02-28', '28.02.1900'), date('1900-03-01', '01.03.1900'))
    const book = await openBook(await ods(`<table:table table:name="D">${cells}</table:table>`, { auto }))
    const s = await book.sheet(0)
    expect(s.row(0, 3)).toEqual(['01.03.1850', '31.12.1899', '1850-03-01'])
    expect((await s.detail(0, 0))!.value).toBe('01.03.1850')
    expect((await s.detail(1, 0))!.formula).toBe('=DATE(1850,3,1)')
    // from the first of January 1900 on they are dates
    expect(s.row(2, 3)).toEqual(['01.01.1900', '28.02.1900', '01.03.1900'])
    expect(await Promise.all([0, 1, 2].map(async (c) => (await s.detail(2, c))!.value))).toEqual(['1', '59', '61'])

    // the null date is serial 0, and with a time it is a time of day: both stay numbers
    const zero =
      row(date('1899-12-30', '30.12.1899'), date('1899-12-30T12:00:00', '30.12.1899'), date('1899-12-30', '30.12.1899', 'table:formula="of:=[.Z99]"')) +
      row(date('1899-12-29T18:00:00', '29.12.1899'), date('1899-12-31T12:00:00', '31.12.1899'))
    const z = await (await openBook(await ods(`<table:table table:name="D">${zero}</table:table>`, { auto }))).sheet(0)
    expect(await Promise.all([0, 1, 2].map(async (c) => (await z.detail(0, c))!.value))).toEqual(['0', '0.5', '0'])
    expect((await z.detail(0, 2))!.formula).toBe('=Z99')
    // the days on both sides of it are text
    expect(await Promise.all([0, 1].map(async (c) => (await z.detail(1, c))!.value))).toEqual(['29.12.1899', '31.12.1899'])

    // in the 1904 system the first date is its null date, serial 0
    const mac = await openBook(
      await ods(
        '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>' +
          `<table:table table:name="D">${row(date('1903-12-31', '31.12.1903'), date('1904-01-01', '01.01.1904'))}</table:table>`,
        { auto },
      ),
    )
    const m = await mac.sheet(0)
    expect(m.row(0, 2)).toEqual(['31.12.1903', '01.01.1904'])
    expect((await m.detail(0, 1))!.value).toBe('0')
  })

  test('cell styles: fonts, fills, borders, alignment, rotation, inheritance', async () => {
    const styles =
      '<style:default-style style:family="table-cell"><style:text-properties style:font-name="Arial" fo:font-size="11pt"/></style:default-style>' +
      '<style:style style:name="Default" style:family="table-cell"/>' +
      '<style:style style:name="Heading" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:font-weight="bold" fo:font-size="14pt"/></style:style>'
    const auto =
      '<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Heading"><style:table-cell-properties fo:background-color="#e2efda" fo:border="0.06pt solid #000000" fo:border-left="2.5pt dashed #ff0000" style:vertical-align="middle" fo:wrap-option="wrap" style:text-align-source="fix"/><style:paragraph-properties fo:text-align="end"/><style:text-properties fo:color="#2f5597" fo:font-style="italic" style:text-underline-style="solid" style:text-underline-type="double"/></style:style>' +
      '<style:style style:name="ce2" style:family="table-cell"><style:table-cell-properties style:rotation-angle="45" style:diagonal-tl-br="0.75pt solid #00ff00"/><style:text-properties style:text-line-through-style="solid" style:text-position="super 58%"/></style:style>'
    const body = `<table:table table:name="S"><table:table-row>${cellXml('table:style-name="ce1" office:value-type="string"', 'Styled')}${cellXml('table:style-name="ce2" office:value-type="string"', 'Turned')}${cellXml('office:value-type="string"', 'Plain')}</table:table-row></table:table>`
    const bytes = await ods(body, { auto, styles })
    const { info, sheet } = await openBook(bytes)
    const s = await sheet(0)
    expect(info.xlsx!.baseFont).toMatchObject({ fontSize: '11pt' })
    expect(s.style(0, 0)).toMatchObject({ fontWeight: 700, fontSize: '14pt', fontStyle: 'italic', color: '#2f5597', background: '#e2efda', textAlign: 'right', alignItems: 'center', whiteSpace: 'pre-wrap' })
    expect(s.style(0, 0).borderLeft).toBe('2px dashed #ff0000')
    expect(s.style(0, 0).borderTop).toBe('1px solid #000000')
    expect(s.style(0, 1)).toMatchObject({ textRotate: 45, textDecoration: 'line-through' })
    expect(s.style(0, 2)).toEqual({})
    const xml = await (await converted(bytes))('xl/styles.xml')
    expect(xml).toContain('<u val="double"/>')
    expect(xml).toContain('<vertAlign val="superscript"/>')
    expect(xml).toContain('<border diagonalDown="1">')
  })

  // (`_x0041_` in a workbook is an A)
  test('a text that looks like an escaped character in a workbook is shown as it is: in a cell, a formula, its result and a name', async () => {
    const body =
      `<table:table table:name="S"><table:table-row>${cellXml('office:value-type="string"', 'id_x0041_b')}` +
      cellXml('table:formula="of:=&quot;_x0041_&quot;&amp;&quot;!&quot;" office:value-type="string" office:string-value="_x0041_!"', '_x0041_!') +
      `${cellXml('table:formula="of:=LEN(Code)" office:value-type="float" office:value="7"', '7')}</table:table-row></table:table>` +
      '<table:named-expressions><table:named-expression table:name="Code" table:expression="of:=&quot;_x0041_&quot;"/></table:named-expressions>'
    const { engine, sheet } = await openBook(await ods(body))
    const s = await sheet(0)
    expect(s.row(0, 3)).toEqual(['id_x0041_b', '_x0041_!', '7'])
    expect((await s.detail(0, 1))!.formula).toBe('="_x0041_"&"!"')
    await engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '=Code' }, { r: 1, c: 1, input: '=B1' }]])
    expect((await sheet(0)).row(1, 2)).toEqual(['_x0041_', '_x0041_!'])
  })

  test('sheet names Excel does not take are renamed, and the formulas and names follow', async () => {
    const long = 'Q1: Sales/Costs [draft] with a name longer than Excel allows'
    const body =
      `<table:table table:name="${long}"><table:table-row>${cellXml('office:value-type="float" office:value="5"', '5')}</table:table-row></table:table>` +
      `<table:table table:name="Sum"><table:table-row>${cellXml(`table:formula="of:=['${long}'.A1]*2" office:value-type="float" office:value="10"`, '10')}</table:table-row>` +
      `<table:named-expressions><table:named-range table:name="Local" table:base-cell-address="$Sum.$A$1" table:cell-range-address="$Sum.$A$1"/></table:named-expressions></table:table>` +
      `<table:named-expressions><table:named-range table:name="First" table:base-cell-address="$'${long}'.$A$1" table:cell-range-address="$'${long}'.$A$1"/><table:named-expression table:name="Twice" table:expression="of:=[$Sum.$A$1]*2"/></table:named-expressions>`
    const bytes = await ods(body)
    const { info, sheet } = await openBook(bytes)
    const name = info.xlsx!.sheets[0].name
    expect(name).toBe('Q1_ Sales_Costs _draft_ with a')
    const s = await sheet(1)
    expect((await s.detail(0, 0))!.formula).toBe(`='${name}'!A1*2`)
    const wb = await (await converted(bytes))('xl/workbook.xml')
    expect(wb).toContain(`<definedName name="First">'${name}'!$A$1</definedName>`)
    expect(wb).toContain('<definedName name="Twice">Sum!$A$1*2</definedName>')
    expect(wb).toContain('<definedName name="Local" localSheetId="1">Sum!$A$1</definedName>')
  })

  test('a name with relative parts says how far from the cell that uses it, not from its base cell (#612)', async () => {
    const range = (name: string, base: string, addr: string) => `<table:named-range table:name="${name}"${base && ` table:base-cell-address="${base}"`} table:cell-range-address="${addr}"/>`
    const line = (a: number, f: string) => `<table:table-row>${cellXml(`office:value-type="float" office:value="${a}"`, String(a))}${cellXml(`table:formula="of:=${f}" office:value-type="float" office:value="0"`, '0')}</table:table-row>`
    const bytes = await ods(
      `<table:table table:name="S">${line(5, 'Own')}${line(6, 'Own')}${line(7, 'Above+1')}` +
        `<table:named-expressions>${range('Local', "$'It''s'.$C$4", '$S.B$4:.B4')}</table:named-expressions></table:table>` +
        `<table:table table:name="It's"><table:table-row>${cellXml('table:formula="of:=Own" office:value-type="float" office:value="0"', '0')}</table:table-row></table:table>` +
        `<table:named-expressions>${range('Own', '$S.$D$2', '$S.$A2')}` +
        // (the base cell may be on another sheet than the cells)
        `<table:named-expression table:name="Above" table:base-cell-address="$'It''s'.$B$2" table:expression="of:=[$S.$A1]"/>` +
        `${range('Two', '$S.$B$3', '$S.$A2:$S.$A4')}${range('Left', '$S.$B$3', '$S.A3')}${range('Total', '$S.$A$5', '$S.A$1:.A4')}${range('Cols', '$S.$C$3', '$S.B:.B')}${range('Fixed', '$S.$D$2', '$S.$A$1:.$A$3')}${range('NoBase', '', '$S.$A2')}` +
        '</table:named-expressions>',
    )
    const wb = await (await converted(bytes))('xl/workbook.xml')
    const names = Object.fromEntries([...wb.matchAll(/<definedName name="(\w+)"[^>]*>([^<]*)/g)].map((m) => [m[1], m[2]]))
    expect(names).toEqual({
      Own: 'S!$A1', Above: 'S!$A1048576', Two: 'S!$A1048576:$A2', Left: 'S!XFD1', Total: 'S!A$1:A1048576', Cols: 'S!XFD:XFD', Fixed: 'S!$A$1:$A$3', NoBase: 'S!$A2', Local: 'S!XFD$4:XFD1',
    })
    // computed again: each formula reads its own row, and the sheet the name says
    const { engine, sheet } = await openBook(bytes)
    await sheet(1)
    await sheet(0)
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: '50' }, { r: 1, c: 0, input: '60' }]])
    expect((await sheet(0)).row(0, 2)).toEqual(['50', '50'])
    expect((await sheet(0)).row(1, 2)).toEqual(['60', '60'])
    expect((await sheet(0)).row(2, 2)).toEqual(['7', '61'])
    expect((await sheet(1)).text(0, 0)).toBe('50')
    // saved and opened again
    const again = await openBook(new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer()), 'book.xlsx')
    await again.sheet(0)
    await again.engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '8' }]])
    expect([(await again.sheet(0)).text(1, 1), (await again.sheet(0)).text(2, 1)]).toEqual(['8', '9'])
  })

  test('settings: frozen rows, active sheet, gridlines, zoom; hidden and right-to-left sheets', async () => {
    const auto =
      '<style:style style:name="ta1" style:family="table"><style:table-properties table:display="true"/></style:style>' +
      '<style:style style:name="taHidden" style:family="table"><style:table-properties table:display="false"/></style:style>' +
      '<style:style style:name="taRtl" style:family="table"><style:table-properties table:display="true" style:writing-mode="rl-tb"/></style:style>'
    const one = (name: string, style: string) => `<table:table table:name="${name}" table:style-name="${style}"><table:table-row>${cellXml('office:value-type="string"', name)}</table:table-row></table:table>`
    const item = (n: string, v: string | number, t = 'int') => `<config:config-item config:name="${n}" config:type="${t}">${v}</config:config-item>`
    const settings =
      '<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>' +
      '<config:config-item-map-named config:name="Tables">' +
      `<config:config-item-map-entry config:name="Two">${item('VerticalSplitMode', 2, 'short')}${item('VerticalSplitPosition', 3)}${item('PositionBottom', 10)}${item('ZoomValue', 150)}${item('ShowGrid', 'false', 'boolean')}</config:config-item-map-entry>` +
      '</config:config-item-map-named>' +
      `${item('ActiveTable', 'Two', 'string')}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>`
    const bytes = await ods(one('One', 'ta1') + one('Two', 'taRtl') + one('Three', 'taHidden'), { auto, settings })
    const { info, sheet } = await openBook(bytes)
    expect(info.xlsx!.sheets.map((s) => s.hidden)).toEqual([false, false, true])
    const s = await sheet(1)
    expect(s.progress.frozen).toEqual({ rows: 3, cols: 0 })
    expect(s.progress.gridLines).toBe(false)
    const part = await converted(bytes)
    expect(await part('xl/workbook.xml')).toContain('<workbookView activeTab="1"/>')
    const two = await part('xl/worksheets/sheet2.xml')
    expect(two).toContain('<sheetView workbookViewId="0" tabSelected="1" showGridLines="0" rightToLeft="1" zoomScale="150">')
    expect(two).toContain('<pane ySplit="3" topLeftCell="A11" activePane="bottomLeft" state="frozen"/>')
  })

  test('settings: zeros and headings that are not shown', async () => {
    const item = (name: string, v: boolean) => `<config:config-item config:name="${name}" config:type="boolean">${v}</config:config-item>`
    const view = async (on: boolean) => {
      const settings = `<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${item('ShowZeroValues', on)}${item('ShowGrid', true)}${item('HasColumnRowHeaders', on)}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>`
      const part = await converted(await ods(`<table:table table:name="Plan">${rowXml(cellXml(num(0), '0'))}</table:table>`, { settings }))
      return /<sheetView [^>]*>/.exec(await part('xl/worksheets/sheet1.xml'))![0]
    }
    expect(await view(false)).toBe('<sheetView workbookViewId="0" tabSelected="1" showRowColHeaders="0" showZeros="0">')
    expect(await view(true)).toBe('<sheetView workbookViewId="0" tabSelected="1">')
  })

  test('hyperlinks into the workbook and comments shown on the sheet', async () => {
    const link = '<table:table-cell office:value-type="string"><text:p><text:a xlink:href="#Two.B2" xlink:type="simple">Go</text:a></text:p></table:table-cell>'
    const note = '<office:annotation office:display="true"><dc:creator>Ann</dc:creator><text:p>First line</text:p><text:p>Second line</text:p></office:annotation>'
    const body =
      `<table:table table:name="One"><table:table-row>${link}<table:table-cell office:value-type="float" office:value="3">${note}<text:p>3</text:p></table:table-cell></table:table-row></table:table>` +
      `<table:table table:name="Two"><table:table-row>${cellXml('office:value-type="string"', 'x')}</table:table-row></table:table>`
    const bytes = await ods(body)
    const { engine } = await openBook(bytes)
    const comments = (await engine.call('comments.list', [])) as DocComment[]
    expect(comments.map((c) => [c.author.name, c.text, cellOf(c)])).toEqual([['Ann', 'First line\nSecond line', [0, 1]]])
    const part = await converted(bytes)
    expect(await part('xl/worksheets/sheet1.xml')).toContain('<hyperlink ref="A1" location="Two!B2" display="Two.B2"/>')
    expect(await part('xl/drawings/vmlDrawing1.vml')).toContain('visibility:visible')
  })

  test('a link to a file beside the spreadsheet is one to a file beside the workbook', async () => {
    const hrefs = ['../report.pdf', '../docs/plan%20a.odt', '../../other/my file.ods', '../', 'https://example.org/../a']
    const body = `<table:table table:name="S">${hrefs.map((x) => `<table:table-row>${cellXml('office:value-type="string"', `<text:a xlink:type="simple" xlink:href="${x}">x</text:a>`)}</table:table-row>`).join('')}</table:table>`
    const targets = async (bytes: Uint8Array) => [...(await (await converted(bytes))('xl/worksheets/_rels/sheet1.xml.rels')).matchAll(/ Target="([^"]*)"/g)].map((m) => m[1])
    // an address in a package counts from inside it, one in a flat file from the folder
    expect(await targets(await ods(body))).toEqual(['report.pdf', 'docs/plan%20a.odt', '../other/my%20file.ods', './', 'https://example.org/../a'])
    expect(await targets(fods(body))).toEqual(['../report.pdf', '../docs/plan%20a.odt', '../../other/my%20file.ods', '../', 'https://example.org/../a'])
  })

  test('password-protected packages are refused with a clear error', async () => {
    const manifest =
      '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>' +
      '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"><manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="x"/></manifest:file-entry></manifest:manifest>'
    const files = new Map<string, string>([
      ['mimetype', 'application/vnd.oasis.opendocument.spreadsheet'],
      ['content.xml', '\u0013§garbled<<'],
      ['META-INF/manifest.xml', manifest],
    ])
    const bytes = new Uint8Array(await (await writeZip(files)).arrayBuffer())
    const engine = new Engine(() => {})
    await expect(engine.open(new Blob([bytes]), { name: 'locked.ods' })).rejects.toThrow('Password-protected OpenDocument files are not supported')
  })
})

describe('ods → xlsx: formulas and number formats', () => {
  test('OpenFormula to Excel syntax', () => {
    const cases: [string, string | undefined][] = [
      ['of:=SUM([.A1:.B3])', 'SUM(A1:B3)'],
      ['of:=[$Sheet2.A1]+[.$B$2]', 'Sheet2!A1+$B$2'],
      ["of:=SUM(['My Sheet'.A1:.C3])", "SUM('My Sheet'!A1:C3)"],
      ["of:=[$'O''Neil'.A1]", "'O''Neil'!A1"],
      ['of:=SUM([Sheet1.A1:Sheet3.B2])', 'SUM(Sheet1:Sheet3!A1:B2)'],
      ['of:=IF([.A1]>0;"yes";"no")', 'IF(A1>0,"yes","no")'],
      ['of:={1;2|3;4}', '{1,2;3,4}'],
      ['of:=SUM([.A1:.A3]~[.C1:.C3])', 'SUM(A1:A3,C1:C3)'],
      ['of:=SUM([.A1:.C3]![.B2:.D4])', 'SUM(A1:C3 B2:D4)'],
      ['of:=SUM([.A:.A]) + SUM([.1:.2])', 'SUM(A:A)+SUM(1:2)'],
      ['of:=COM.MICROSOFT.TEXTJOIN(",";1;[.A1:.A3])', '_xlfn.TEXTJOIN(",",1,A1:A3)'],
      ['of:=COM.MICROSOFT.FILTER([.A1:.A9];[.B1:.B9]>0)', '_xlfn._xlws.FILTER(A1:A9,B1:B9>0)'],
      ['of:=IFNA(VLOOKUP([.A1];[.B1:.C9];2;0);"")', '_xlfn.IFNA(VLOOKUP(A1,B1:C9,2,0),"")'],
      ['of:=CEILING([.A1];2)', '_xlfn.CEILING.MATH(A1,2)'],
      ['of:=LEGACY.NORMSDIST(1)', 'NORMSDIST(1)'],
      ['of:=([.A2]=[.C2])AND([.B2]=[.D2])', 'AND((A2=C2),(B2=D2))'],
      ['of:="say ""hi"" ; [.A1]"', '"say ""hi"" ; [.A1]"'],
      ['of:=[#REF!]+1', '#REF!+1'],
      // (a file this one keeps nothing of: the cell keeps its value)
      ["of:=['file:///x.ods'#$Sheet1.A1]+1", undefined],
      ['oooc:=SUM([.A1:.B2])', 'SUM(A1:B2)'],
      ['msoxl:=SUM(A1:B2)', 'SUM(A1:B2)'],
      ['of:=TRUE()', 'TRUE()'],
      // a row number alone is the whole row there, #REF! in Excel (#1406)
      ['of:=INDEX([.A1:.C3];2)', 'INDEX(A1:C3,2,0)'],
      ["of:=SUM(INDEX([$'My; Sheet'.$A$1:.$C$3];MATCH([.E1];[.A1:.A3];0)))", "SUM(INDEX('My; Sheet'!$A$1:$C$3,MATCH(E1,A1:A3,0),0))"],
      ['of:=INDEX([.A:.C];2)+index([.2:.9];1)', 'INDEX(A:C,2,0)+INDEX(2:9,1,0)'],
      ['of:=INDEX([.A1:.C3];([.E1]=1)AND([.E2]=2))', 'INDEX(A1:C3,AND((E1=1),(E2=2)),0)'],
      ['of:=INDEX(([.A1:.C3]);2)+INDEX((([$S.A1:.C3]));2)', 'INDEX((A1:C3),2,0)+INDEX(((S!A1:C3)),2,0)'],
      ["of:=INDEX((['a, (b)'.A1:.C3]~[.A1:.A3]);2)&INDEX(([.A1:.A3]~[.A1:.C3]);2)", "INDEX(('a, (b)'!A1:C3,A1:A3),2,0)&INDEX((A1:A3,A1:C3),2)"],
      ['of:=INDEX(([.A1:.C3]~[.A1:.A3])*([.A1:.A3]~[.A1]);2)', 'INDEX((A1:C3,A1:A3)*(A1:A3,A1),2)'],
      ['of:=INDEX(OFFSET([.A1];0;0;2;2);2)', 'INDEX(OFFSET(A1,0,0,2,2),2)'],
      ['of:=INDEX([.A1:.C3];2;1)', 'INDEX(A1:C3,2,1)'],
      ['of:=INDEX([.A1:.C3];2;)', 'INDEX(A1:C3,2,)'],
      ['of:=INDEX([.A1:.A3];2)&INDEX([.A1:.C1];2)&INDEX([.A1];1)', 'INDEX(A1:A3,2)&INDEX(A1:C1,2)&INDEX(A1,1)'],
      ['of:=INDEX([.A:.A];2)&INDEX([.2:.2];1)&INDEX(Prices;2)', 'INDEX(A:A,2)&INDEX(2:2,1)&INDEX(Prices,2)'],
      ['of:=INDEX({1;2|3;4};2)', 'INDEX({1,2;3,4},2)'],
      ['of:=MATCH([.A1:.C3];2)', 'MATCH(A1:C3,2)'],
      ['of:Err:502', undefined],
      ['of:=SUM(1;2', undefined],
    ]
    for (const [odf, xl] of cases) expect([odf, excelFormula(odf)]).toEqual([odf, xl])
    expect(excelFormula("of:=['Old name'.A1]", (s) => (s === 'Old name' ? 'New' : s))).toBe('New!A1')
  })

  test('INDEX with a row number alone keeps the whole row, here and in the file saved (#1406)', async () => {
    const c = (v: number, more = '') => `<table:table-cell ${more} office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`
    const matrix = 'table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="1"'
    const book = await openBook(
      await ods(
        `<table:table table:name="S"><table:table-row>${c(1)}${c(2)}${c(7, 'table:formula="of:=SUM(INDEX([.A1:.B2];2))"')}</table:table-row>` +
          `<table:table-row>${c(3)}${c(4)}${c(3, `table:formula="of:=INDEX([.A1:.B2];2)" ${matrix}`)}${c(4)}</table:table-row></table:table>`,
      ),
    )
    expect((await book.sheet(0)).row(0, 4)).toEqual(['1', '2', '7', ''])
    await book.engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '30' }]])
    const after = await book.sheet(0)
    expect([after.text(0, 2), after.text(1, 2), after.text(1, 3)]).toEqual(['34', '30', '4'])
    const saved = await ZipArchive.open(new BlobSource((await book.engine.call('save', [])) as Blob))
    expect(await saved.text('xl/worksheets/sheet1.xml')).toContain('SUM(INDEX(A1:B2,2,0))')
  })

  test('INDEX with a row number alone of a named range (#1406)', async () => {
    const range = (name: string, addr: string) => `<table:named-range table:name="${name}" table:base-cell-address="$S.$A$1" table:cell-range-address="${addr}"/>`
    const c = (x: string) => `<table:table-cell table:formula="of:=${x}" office:value-type="float" office:value="0"/>`
    const part = await converted(
      await ods(
        `<table:table table:name="S"><table:table-row>${['SUM(INDEX(Prices;2))', 'SUM(INDEX(prices;2;1))', 'INDEX(Line;2)', 'INDEX(Both;2)', 'INDEX(Unknown;2)', 'INDEX((Prices);2)', 'INDEX((Line~Prices);2)', 'INDEX(Areas;2)'].map(c).join('')}</table:table-row>` +
          `<table:named-expressions>${range('Both', '$S.$A$1:.$C$1')}</table:named-expressions></table:table>` +
          `<table:named-expressions>${range('Prices', '$S.$A$1:.$B$2')}${range('Line', '$S.$A$1:.$C$1')}${range('Both', '$S.$A$1:.$B$2')}${range('Areas', '$S.$A$1:.$B$2 $S.$D$1:.$D$2')}` +
          `<table:named-expression table:name="Second" table:base-cell-address="$S.$A$1" table:expression="INDEX(Prices;2)"/></table:named-expressions>`,
      ),
    )
    expect([...(await part('xl/worksheets/sheet1.xml'))!.matchAll(/<f>([^<]*)/g)].map((m) => m[1])).toEqual(['SUM(INDEX(Prices,2,0))', 'SUM(INDEX(prices,2,1))', 'INDEX(Line,2)', 'INDEX(Both,2)', 'INDEX(Unknown,2)', 'INDEX((Prices),2,0)', 'INDEX((Line,Prices),2)', 'INDEX(Areas,2,0)'])
    expect(await part('xl/workbook.xml')).toContain('>INDEX(Prices,2,0)</definedName>')
  })

  test('data styles to Excel number formats', () => {
    const content = parseOdfXml(
      `<office:document-content ${NS}><office:automatic-styles>` +
        '<number:number-style style:name="int"><number:number number:decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>' +
        '<number:number-style style:name="dec"><number:number number:decimal-places="3" number:min-decimal-places="1" number:min-integer-digits="1"/></number:number-style>' +
        '<number:number-style style:name="gen"><number:number number:min-integer-digits="1"/></number:number-style>' +
        '<number:number-style style:name="k"><number:number number:decimal-places="1" number:min-integer-digits="1" number:display-factor="1000"/><number:text>K</number:text></number:number-style>' +
        '<number:number-style style:name="sci"><number:scientific-number number:decimal-places="2" number:min-integer-digits="1" number:min-exponent-digits="2"/></number:number-style>' +
        '<number:number-style style:name="frac"><number:fraction number:min-integer-digits="0" number:min-numerator-digits="1" number:min-denominator-digits="2"/></number:number-style>' +
        '<number:number-style style:name="phone"><number:number number:decimal-places="0" number:min-integer-digits="7"><number:embedded-text number:position="4">-</number:embedded-text></number:number></number:number-style>' +
        '<number:number-style style:name="negP0"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>' +
        '<number:number-style style:name="neg"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><style:map style:condition="value()&gt;=0" style:apply-style-name="negP0"/></number:number-style>' +
        '<number:percentage-style style:name="pct"><number:number number:decimal-places="2" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>' +
        '<number:currency-style style:name="eurP0"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><number:text> </number:text><number:currency-symbol>€</number:currency-symbol></number:currency-style>' +
        '<number:currency-style style:name="eur"><number:text>-</number:text><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><number:text> </number:text><number:currency-symbol>€</number:currency-symbol><style:map style:condition="value()&gt;=0" style:apply-style-name="eurP0"/></number:currency-style>' +
        '<number:date-style style:name="date"><number:day-of-week number:style="long"/><number:text>, </number:text><number:day/><number:text>. </number:text><number:month number:textual="true" number:style="long"/><number:text> </number:text><number:year number:style="long"/></number:date-style>' +
        '<number:date-style style:name="dt"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year/><number:text> </number:text><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/><number:text> </number:text><number:am-pm/></number:date-style>' +
        '<number:time-style style:name="dur" number:truncate-on-overflow="false"><number:hours/><number:text>:</number:text><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long" number:decimal-places="2"/></number:time-style>' +
        '<number:boolean-style style:name="bool"><number:boolean/></number:boolean-style>' +
        '<number:text-style style:name="txt"><number:text>Code </number:text><number:text-content/></number:text-style>' +
        '<number:number-style style:name="three"><number:number number:decimal-places="0" number:min-integer-digits="1"/><style:map style:condition="value()&gt;0" style:apply-style-name="int"/><style:map style:condition="value()&lt;0" style:apply-style-name="neg"/></number:number-style>' +
        '</office:automatic-styles></office:document-content>',
    )
    const st = new OdfStyles(undefined, content)
    const f = (name: string) => excelFormat(st, name)
    expect(f('int')).toBe('#,##0')
    expect(f('dec')).toBe('0.0##')
    expect(f('gen')).toBeUndefined()
    expect(f('k')).toBe('0.0,"K"')
    expect(f('sci')).toBe('0.00E+00')
    expect(f('frac')).toBe('# ?/??')
    expect(f('phone')).toBe('000-0000')
    expect(f('neg')).toBe('#,##0.00;[Red]-#,##0.00')
    expect(f('pct')).toBe('0.00%')
    expect(f('eur')).toBe('#,##0.00 [$€];-#,##0.00 [$€]')
    expect(f('date')).toBe('dddd, d". "mmmm yyyy')
    expect(f('dt')).toBe('dd"."mm"."yy hh:mm AM/PM')
    expect(f('dur')).toBe('[h]:mm:ss.00')
    expect(f('bool')).toBe('"TRUE";"TRUE";"FALSE"')
    expect(f('txt')).toBe('"Code "@')
    expect(f('three')).toBe('#,##0;[Red]-#,##0.00;0')
  })
})

describe('names that Excel does not take (.ods)', () => {
  const num = (v: number, formula = '') => cellXml(`${formula && `table:formula="of:=${formula}"`} office:value-type="float" office:value="${v}"`, String(v))
  const line = (...cells: string[]) => `<table:table-row>${cells.join('')}</table:table-row>`
  const link = (to: string) => `<table:table-cell office:value-type="string"><text:p><text:a xlink:href="${to}" xlink:type="simple">${to}</text:a></text:p></table:table-cell>`
  const range = (name: string, addr: string) => `<table:named-range table:name="${name}" table:base-cell-address="$Order.$A$1" table:cell-range-address="${addr}"/>`
  const expression = (name: string, e: string) => `<table:named-expression table:name="${name}" table:base-cell-address="$Order.$A$1" table:expression="of:=${e}"/>`
  const names = (...list: string[]) => `<table:named-expressions>${list.join('')}</table:named-expressions>`
  const table = (name: string, attrs: string, ...inner: string[]) => `<table:table table:name="${name}" ${attrs}>${inner.join('')}</table:table>`
  const definedNames = (wb: string) => Object.fromEntries([...wb.matchAll(/<definedName name="([^"]*)"(?: localSheetId="(\d+)")?[^>]*>([^<]*)/g)].map((m) => [m[2] ? `${m[1]} of ${m[2]}` : m[1], m[3]]))
  const formulas = (xml: string) => [...xml.matchAll(/<f>([^<]*)/g)].map((m) => m[1])

  // (the columns of LibreOffice ended at AMJ: `TAX2024` was no cell there)
  test('one that is a cell there is called otherwise, and so it is in each formula, name and link', async () => {
    const bytes = await ods(
      table('Order', '', line(num(100), num(0.2)), line(num(20, '[.A1]*TAX2024')), line(num(20, '[.A1]*tax2024')), line(num(41, 'Twice+1')), line(num(20, 'SUM(INDEX(ROW2;2))')), line(link('#TAX2024'))) +
        names(range('TAX2024', '$Order.$B$1'), expression('Twice', '[$Order.$A$1]*TAX2024*2'), range('ROW2', '$Order.$A$1:.$B$2')),
    )
    const { engine, sheet } = await openBook(bytes)
    await sheet(0)
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: '200' }]])
    const after = await sheet(0)
    expect([1, 2, 3, 4].map((r) => after.text(r, 0))).toEqual(['40', '40', '81', '40'])
    const saved = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
    expect(definedNames((await saved.text('xl/workbook.xml'))!)).toEqual({ _TAX2024: 'Order!$B$1', Twice: 'Order!$A$1*_TAX2024*2', _ROW2: 'Order!$A$1:$B$2' })
    const xml = (await saved.text('xl/worksheets/sheet1.xml'))!
    expect(formulas(xml)).toEqual(['A1*_TAX2024', 'A1*_TAX2024', 'Twice+1', 'SUM(INDEX(_ROW2,2,0))'])
    expect(xml).toContain('location="_TAX2024"')
  })

  // ([MS-XLSB] 2.5.166: no address of a cell, and nothing that begins with a row or a column by its number. The one past
  // the last row is a name to Excel, and a row of a large text file here)
  test('only those are, and no two become the same', async () => {
    const list = ['XFD1', 'XFE1', 'YTD2024', 'T0', 'Q20241231', 'C2H6', 'r1', 'Rate', '_TAX1', 'TAX1', '_TAX1_2', 'Net_', 'Net?', 'Größe', 'µ']
    const part = await converted(await ods(table('Order', '', ...list.map((n) => line(num(1, `${n}*2`)))) + names(...list.map((n, i) => range(n, `$Order.$B$${i + 1}`)))))
    const called = ['_XFD1', 'XFE1', 'YTD2024', 'T0', '_Q20241231', '_C2H6', '_r1', 'Rate', '_TAX1', '_TAX1_3', '_TAX1_2', 'Net_', 'Net__2', 'Größe', 'µ']
    expect(definedNames(await part('xl/workbook.xml'))).toEqual(Object.fromEntries(called.map((n, i) => [n, `Order!$B$${i + 1}`])))
    expect(formulas(await part('xl/worksheets/sheet1.xml'))).toEqual(called.map((n) => `${n}*2`))
  })

  test('a name of one sheet, used on another', async () => {
    const bytes = await ods(
      table('Order', '', line(num(6, 'Two.rate*2'), num(10, "'It''s'.VAT19*2"), num(10, "$'It''s'.$$VAT19*2"), num(14, 'rate*2')), line(num(8, "['It''s'.A1]+Two.rate"), link('#Two.rate'))) +
        table('Two', '', line(num(3)), names(range('rate', '$Two.$A$1'))) +
        table("It's", '', line(num(5, 'VAT19'), num(5)), names(range('VAT19', "$'It''s'.$B$1"))) +
        names(expression('rate', '7')),
    )
    const { engine, sheet } = await openBook(bytes)
    await sheet(1)
    await sheet(2)
    await sheet(0)
    await engine.call('xlsx.set', [1, [{ r: 0, c: 0, input: '30' }]])
    await engine.call('xlsx.set', [2, [{ r: 0, c: 1, input: '50' }]])
    const after = await sheet(0)
    expect([after.row(0, 4), after.text(1, 0)]).toEqual([['60', '100', '100', '14'], '80'])
    const part = await converted(bytes)
    const xml = await part('xl/worksheets/sheet1.xml')
    expect(formulas(xml)).toEqual(['Two!rate*2', "'It''s'!_VAT19*2", "'It''s'!_VAT19*2", 'rate*2', "'It''s'!A1+Two!rate"])
    expect(xml).toContain('location="Two!rate"')
    expect(definedNames(await part('xl/workbook.xml'))).toEqual({ rate: '7', 'rate of 1': 'Two!$A$1', '_VAT19 of 2': "'It''s'!$B$1" })
  })

  // (LibreOffice keeps Excel's own names of an .xlsx beside what it made of them: two of one name are a damaged file)
  test("the print area is the table's, whatever name there is for it besides", async () => {
    const part = await converted(await ods(table('Order', 'table:print-ranges="$Order.$A$1:$Order.$B$3"', line(num(1)), names(range('_xlnm.Print_Area', '$Order.$A$1:.$C$9'), range('rate', '$Order.$A$1')))))
    expect((await part('xl/workbook.xml')).match(/<definedName [^/]*/g)).toEqual(['<definedName name="_xlnm.Print_Area" localSheetId="0">Order!$A$1:$B$3<', '<definedName name="rate" localSheetId="0">Order!$A$1<'])
  })
})

describe('how formulas are computed (.ods)', () => {
  const line = (formula: string, v: number, style = '') => `<table:table-row>${cellXml(`${style && `table:style-name="${style}"`} ${formula && `table:formula="of:=${formula}"`} office:value-type="float" office:value="${v}"`, String(v))}</table:table-row>`
  const book = (settings: string, ...lines: string[]) => ods(`${settings}<table:table table:name="S">${lines.join('')}</table:table>`, { auto: '<number:number-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/></number:number-style><style:style style:name="whole" style:family="table-cell" style:data-style-name="N1"/>' })
  const calcPr = async (bytes: Uint8Array) => /<calcPr[^>]*>/.exec(await (await converted(bytes))('xl/workbook.xml'))?.[0]
  const afterwards = async (bytes: Uint8Array) => {
    const { engine, sheet } = await openBook(bytes)
    await sheet(0)
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: '200' }]])
    const after = await sheet(0)
    return [1, 2].map((r) => Math.round(Number(after.text(r, 0)) * 100) / 100)
  }

  test('in rounds, where they are in a circle and the file says so', async () => {
    const rounds = (attrs: string) => `<table:calculation-settings table:case-sensitive="false"><table:null-date table:date-value="1904-01-01"/><table:iteration ${attrs}/></table:calculation-settings>`
    // the interest is 10% of what is left once it is paid
    const interest = (attrs: string) => book(rounds(attrs), line('', 100), line('[.A3]*0.1', 9), line('[.A1]-[.A2]', 91))
    expect(await afterwards(await interest('table:status="enable"'))).toEqual([18.18, 181.82])
    expect(await calcPr(await interest('table:status="enable"'))).toBe('<calcPr iterate="1" iterateCount="100" iterateDelta="0.001"/>')
    expect(await calcPr(await interest('table:status="enable" table:steps="7" table:maximum-difference="0.05"'))).toBe('<calcPr iterate="1" iterateCount="7" iterateDelta="0.05"/>')
    expect(await calcPr(await interest('table:status="enable" table:steps="1000000" table:maximum-difference="-1"'))).toBe('<calcPr iterate="1" iterateCount="32767" iterateDelta="0.001"/>')
    expect(await calcPr(await interest('table:steps="7"'))).toBeUndefined()
  })

  test('with what the cells show, where the file says so', async () => {
    const third = (attrs: string) => book(`<table:calculation-settings ${attrs}/>`, line('', 100), line('[.A1]/3', 33, 'whole'), line('[.A2]+[.A2]', 66, 'whole'))
    expect(await afterwards(await third('table:precision-as-shown="true"'))).toEqual([67, 134])
    expect(await calcPr(await third('table:precision-as-shown="true"'))).toBe('<calcPr fullPrecision="0"/>')
    expect(await afterwards(await third('table:precision-as-shown="false"'))).toEqual([67, 133])
    expect(await calcPr(await third(''))).toBeUndefined()
  })
})

describe('protected sheets (.ods)', () => {
  const auto =
    '<style:style style:name="open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>' +
    '<style:style style:name="hid" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected formula-hidden"/></style:style>'
  const sheet = (attrs: string, more = '') =>
    `<table:table table:name="S" ${attrs}>${more}<table:table-column table:default-cell-style-name="Default"/><table:table-column table:default-cell-style-name="open"/>` +
    `<table:table-row>${cellXml('office:value-type="float" office:value="1"', '1')}${cellXml('office:value-type="float" office:value="2"', '2')}</table:table-row>` +
    `<table:table-row>${cellXml('table:style-name="open" office:value-type="float" office:value="3"', '3')}${cellXml('table:style-name="hid" office:value-type="float" office:value="4"', '4')}</table:table-row></table:table>`
  const protection = (xml: string) => /<sheetProtection\b[^>]*>/.exec(xml)?.[0]

  test('a protected table is a protected sheet, with its cells that are not', async () => {
    const bytes = await ods(sheet('table:protected="true" table:protection-key="abc="'), { auto })
    const part = await converted(bytes)
    const xml = await part('xl/worksheets/sheet1.xml')
    expect(protection(xml)).toBe('<sheetProtection sheet="1" objects="1" scenarios="1"/>')
    expect(xml.indexOf('<sheetProtection')).toBeGreaterThan(xml.indexOf('</sheetData>'))
    const styles = await part('xl/styles.xml')
    expect(styles).toContain('<protection locked="0"/>')
    expect(styles).toContain('<protection hidden="1"/>')
    const book = await openBook(bytes)
    await book.sheet(0)
    const set = (r: number, c: number) => book.engine.call('xlsx.set', [0, [{ r, c, input: '9' }]])
    await expect(set(0, 0)).rejects.toThrow('protected')
    await expect(set(1, 1)).rejects.toThrow('protected')
    // the cell and the column that say they are not
    await set(1, 0)
    await set(0, 1)
    await set(5, 1)
    const saved = await (await ZipArchive.open(new BlobSource((await book.engine.call('save', [])) as Blob))).text('xl/worksheets/sheet1.xml')
    expect(protection(saved)).toBe('<sheetProtection sheet="1" objects="1" scenarios="1"/>')
  })

  test('what may be selected, inserted and deleted', async () => {
    const more = '<loext:table-protection loext:select-protected-cells="false" loext:select-unprotected-cells="true" loext:insert-rows="true"/>'
    const x = async (attrs: string, inner = '') => protection(await (await converted(await ods(sheet(attrs, inner), { auto })))('xl/worksheets/sheet1.xml'))
    const loext = 'table:protected="true" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"'
    expect(await x(loext, more)).toBe('<sheetProtection sheet="1" objects="1" scenarios="1" selectLockedCells="1" insertRows="0"/>')
    expect(await x('table:protected="true" table:select-unprotected-cells="false"')).toBe('<sheetProtection sheet="1" objects="1" scenarios="1" selectUnlockedCells="1"/>')
    expect(await x('table:protected="false"')).toBeUndefined()
  })
})

describe('number styles (.ods)', () => {
  const style = (kind: string, name: string, inner: string, more = '') => `<number:${kind} style:name="${name}" ${more}>${inner}</number:${kind}>`
  const cellStyle = (name: string, data: string) => `<style:style style:name="${name}" style:family="table-cell" style:data-style-name="${data}"/>`
  /** cells of one row each, `[data style, value type, value]`; their texts as the workbook shows them, saved and opened again */
  async function shown(styles: string, cells: [string, string, string, string?][]) {
    const auto = [...new Set(cells.map((c) => c[0]))].map((d) => cellStyle(`ce-${d}`, d)).join('')
    const rows = cells.map(([data, type, value, more]) => `<table:table-row>${cellXml(`table:style-name="ce-${data}" office:value-type="${type}" office:${type === 'date' ? 'date-value' : 'value'}="${value}" ${more ?? ''}`, '?')}</table:table-row>`).join('')
    const bytes = await ods(`<table:table table:name="S">${rows}</table:table>`, { auto, styles })
    const book = await openBook(bytes)
    const first = await book.sheet(0)
    const texts = cells.map((_, i) => first.text(i, 0))
    const again = await openBook(new Uint8Array(await ((await book.engine.call('save', [])) as Blob).arrayBuffer()), 'book.xlsx')
    const second = await again.sheet(0)
    expect(cells.map((_, i) => second.text(i, 0))).toEqual(texts)
    return texts
  }
  const number = (attrs: string) => `<number:number number:min-integer-digits="1" ${attrs}/>`

  test('decimals that show as needed leave no lone point', async () => {
    const opt = 'number:decimal-places="3" number:min-decimal-places="0"'
    const styles =
      style('number-style', 'plain', number(opt)) +
      style('number-style', 'grouped', number(`${opt} number:grouping="true"`)) +
      style('percentage-style', 'pct', `${number('number:decimal-places="2" number:min-decimal-places="0"')}<number:text>%</number:text>`)
    expect(
      await shown(styles, [
        ['plain', 'float', '5'], ['plain', 'float', '1.5'], ['plain', 'float', '1.23456'], ['plain', 'float', '2.0000001'],
        ['grouped', 'float', '1500'], ['grouped', 'float', '1500.25'], ['grouped', 'float', '-2000'],
        ['pct', 'percentage', '0.25'], ['pct', 'percentage', '0.12345'],
        ['plain', 'float', '99999999999'], ['plain', 'float', '4006381333931'],
      ]),
    // General where a plain number is whole; else the code of the style, whose point stands before no decimals
    // (as for a number General would write as a power of ten: an article number is to be read)
    ).toEqual(['5', '1.5', '1.235', '2.', '1,500.', '1,500.25', '-2,000.', '25.%', '12.35%', '99999999999', '4006381333931.'])
  })

  test('a date in another language, a quarter, a week', async () => {
    const day = '<number:day/><number:text>. </number:text><number:month number:style="long" number:textual="true"/><number:text> </number:text><number:year number:style="long"/>'
    const q = '<number:quarter/><number:text> </number:text><number:year number:style="long"/>'
    const styles =
      style('date-style', 'de', day, 'number:language="de" number:country="DE"') +
      style('date-style', 'fr', day, 'number:language="fr" number:country="FR"') +
      style('date-style', 'en', day, 'number:language="en" number:country="US"') +
      style('date-style', 'q', q) +
      style('date-style', 'qq', '<number:quarter number:style="long"/>') +
      style('date-style', 'w', '<number:week-of-year/>')
    expect(
      await shown(styles, [
        ['de', 'date', '2026-01-15'], ['fr', 'date', '2026-03-02'], ['en', 'date', '2026-01-15'],
        ['q', 'date', '2026-05-01'], ['q', 'date', '2025-12-31'], ['qq', 'date', '2026-05-01'],
        ['w', 'date', '2026-01-15'], ['w', 'date', '2027-01-01'],
      ]),
    ).toEqual(['15. Januar 2026', '2. mars 2026', '15. January 2026', 'Q2 2026', 'Q4 2025', '2nd quarter', '3', '53'])
  })

  /** a book of one column of cells `[data style, value type, value, more]`; `typed` types into its first and reads it */
  async function typing(styles: string, cells: [string, string, string, string?][], settings = '') {
    const auto = [...new Set(cells.map((c) => c[0]))].map((d) => cellStyle(`ce-${d}`, d)).join('')
    const rows = cells.map(([data, type, value, more]) => `<table:table-row>${cellXml(`table:style-name="ce-${data}" office:value-type="${type}" office:${type === 'date' ? 'date-value' : 'value'}="${value}" ${more ?? ''}`, '?')}</table:table-row>`).join('')
    const book = await openBook(await ods(`${settings}<table:table table:name="S">${rows}</table:table>`, { auto, styles }))
    await book.sheet(0)
    const text = async (row: number) => (await book.sheet(0, 200)).text(row, 0)
    const typed = async (row: number, input: string, read = row) => {
      await book.engine.call('xlsx.set', [0, [{ r: row, c: 0, input }]])
      return text(read)
    }
    return { text, typed }
  }

  test('a number typed later is not shown as another one', async () => {
    const opt = 'number:decimal-places="2" number:min-decimal-places="0"'
    const styles =
      style('number-style', 'plain', number(opt)) +
      style('number-style', 'grouped', number(`${opt} number:grouping="true"`)) +
      style('number-style', 'unit', `${number(opt)}<number:text> kg</number:text>`)
    const book = await typing(styles, [['plain', 'float', '5'], ['grouped', 'float', '1234'], ['unit', 'float', '3'], ['plain', 'float', '2.999']])
    expect(await book.text(3)).toBe('3.')
    expect(await book.typed(0, '9876.5')).toBe('9876.5')
    expect(await book.typed(0, '0.333')).toBe('0.333')
    expect(await book.typed(1, '9876.54')).toBe('9,876.54')
    expect(await book.typed(2, '0.333')).toBe('0.33 kg')
    // a formula whose cell is grouped, and what it reads changes
    const formula = await typing(styles, [['grouped', 'float', '3', 'table:formula="of:=[.A2]"'], ['plain', 'float', '3']])
    expect(await formula.typed(1, '0.333', 0)).toBe('0.33')
  })

  test('a quarter and a week are written for the dates they are true for', async () => {
    const year = '<number:text> </number:text><number:year number:style="long"/>'
    const styles =
      style('date-style', 'q', `<number:quarter/>${year}`) +
      style('date-style', 'w', `<number:text>W</number:text><number:week-of-year/>${year}`) +
      style('date-style', 'us', `<number:week-of-year/>${year}`, 'number:language="en" number:country="US"')
    for (const settings of ['', '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>']) {
      const book = await typing(styles, [['q', 'date', '2026-01-15'], ['w', 'date', '2026-01-15'], ['us', 'date', '2026-12-31']], settings)
      expect([await book.text(0), await book.text(1), await book.text(2)]).toEqual(['Q1 2026', 'W3 2026', '53 2026'])
      expect(await book.typed(0, '2026-03-31')).toBe('Q1 2026')
      expect(await book.typed(0, '2026-01-01')).toBe('Q1 2026')
      expect(await book.typed(0, '2026-04-01')).toBe('2026-04-01')
      expect(await book.typed(0, '2025-12-31')).toBe('2025-12-31')
      expect(await book.typed(1, '2026-01-18')).toBe('W3 2026')
      expect(await book.typed(1, '2026-01-19')).toBe('2026-01-19')
      expect(await book.typed(1, '2026-01-11')).toBe('2026-01-11')
      // (the last week of a year in the US ends with the year)
      expect(await book.typed(2, '2026-12-27')).toBe('53 2026')
      expect(await book.typed(2, '2027-01-01')).toBe('2027-01-01')
    }
    // a formula's too: the text holds while its date does
    const formula = await typing(styles, [['q', 'date', '2026-05-01', 'table:formula="of:=[.A2]"'], ['q', 'date', '2026-05-01']])
    expect(await formula.text(0)).toBe('Q2 2026')
    expect(await formula.typed(1, '2026-06-30', 0)).toBe('Q2 2026')
    expect(await formula.typed(1, '2026-08-20', 0)).toBe('2026-08-20')
  })

  test('past a hundred quarters and weeks, dates show whole', async () => {
    const styles = style('date-style', 'q', '<number:quarter/><number:text> </number:text><number:year number:style="long"/>')
    const cells = Array.from({ length: 101 }, (_, i): [string, string, string] => ['q', 'date', `${1950 + Math.floor(i / 4)}-${String((i % 4) * 3 + 1).padStart(2, '0')}-01`])
    const book = await typing(styles, cells)
    expect([await book.text(99), await book.text(100)]).toEqual(['Q4 1974', '1975-01-01'])
  })

  test("the sign of the document's own currency", async () => {
    const symbol = '<number:currency-symbol/>'
    const num = '<number:number number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/>'
    const styles =
      style('currency-style', 'P0', symbol + num, 'style:volatile="true"') +
      style('currency-style', 'N', `<style:text-properties fo:color="#ff0000"/><number:text>-</number:text>${symbol}${num}<style:map style:condition="value()&gt;=0" style:apply-style-name="P0"/>`) +
      style('currency-style', 'whole', `${symbol}<number:number number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/>`) +
      style('currency-style', 'gb', symbol + num, 'number:language="en" number:country="GB"')
    const usd = 'office:currency="USD"'
    expect(
      await shown(styles, [
        ['N', 'currency', '-1234.5', usd], ['N', 'currency', '1234.5', usd], ['whole', 'currency', '-1234.5', usd],
        ['N', 'currency', '2', 'office:currency="EUR"'], ['gb', 'currency', '3'],
      ]),
    ).toEqual(['-$1,234.50', '$1,234.50', '-$1,235', '€2.00', '£3.00'])
  })
})

const num = (v: number | string) => `office:value-type="float" office:value="${v}"`
const rowXml = (...cells: string[]) => `<table:table-row>${cells.join('')}</table:table-row>`
/** opened as the page does; `set` types into a cell (A1 is 0, 0), `saved` is the sheet's XML as it is saved */
async function edited(bytes: Uint8Array, name?: string) {
  const book = await openBook(bytes, name)
  await book.sheet(0)
  const set = (r: number, c: number, input: string) => book.engine.call('xlsx.set', [0, [{ r, c, input }]])
  const saved = async (path = 'xl/worksheets/sheet1.xml') => (await ZipArchive.open(new BlobSource((await book.engine.call('save', [])) as Blob))).text(path)
  return { ...book, set, saved }
}

describe('what stands under merged cells (.ods)', () => {
  // (Merge Cells of LibreOffice with "Keep the contents of the hidden cells", the choice it offers first)
  const spans = (cols: number, rows: number) => `table:number-columns-spanned="${cols}" table:number-rows-spanned="${rows}"`
  const under = (attrs: string, text?: string, more = '') => `<table:covered-table-cell ${attrs}>${more}${text === undefined ? '' : `<text:p>${text}</text:p>`}</table:covered-table-cell>`
  const text = 'office:value-type="string"'

  test('is counted by formulas, saved, and back when the cells are taken apart', async () => {
    const note = '<office:annotation><dc:creator>Ann</dc:creator><text:p>paid</text:p></office:annotation>'
    const book = await edited(
      await ods(
        `<table:table table:name="Costs">${rowXml(cellXml(text, 'May'), cellXml(`${num(10)} ${spans(1, 4)}`, '10'))}${rowXml(cellXml(text, 'June'), under(num(20), '20', note))}` +
          `${rowXml(cellXml(text, 'July'), under(`table:formula="of:=[.B2]*2" ${num(40)}`, '40'))}${rowXml(cellXml(text, 'August'), under(text, 'none'))}` +
          `${rowXml(cellXml(text, 'Other'), cellXml(num(5), '5'))}${rowXml(cellXml(text, 'Sum'), cellXml(`table:formula="of:=SUM([.B1:.B5])" ${num(75)}`, '75'))}</table:table>`,
      ),
    )
    const shown = async () => (await book.sheet(0)).block.rows.map((r) => r.cells.find((c) => c[0] === 1)?.[1] ?? '')
    expect((await book.sheet(0)).progress.merges).toEqual([{ r0: 0, c0: 1, r1: 3, c1: 1 }])
    await book.set(4, 1, '6')
    expect((await book.sheet(0)).text(5, 1)).toBe('76')
    expect(await book.saved()).toMatch(/<c r="B2"[^>]*><v>20<\/v><\/c>.*<c r="B3"[^>]*><f>B2\*2<\/f><v>40<\/v><\/c>.*<c r="B4"[^>]* t="s">/)
    await book.engine.call('xlsx.sheetOp', [0, { op: 'unmerge', range: { r0: 0, c0: 1, r1: 3, c1: 1 } }])
    expect(await shown()).toEqual(['10', '20', '40', 'none', '6', '76'])
    expect(((await book.engine.call('comments.list', [])) as DocComment[]).map((c) => [c.text, cellOf(c)])).toEqual([['paid', [1, 1]]])
  })

  test('has its own format, and the lines of the merged cell along its edges', async () => {
    const auto =
      '<number:date-style style:name="D"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style>' +
      '<style:style style:name="box" style:family="table-cell"><style:table-cell-properties fo:border="0.06pt solid #ff0000"/></style:style>' +
      '<style:style style:name="day" style:family="table-cell" style:data-style-name="D"/>'
    const day = 'table:style-name="day" office:value-type="date" office:date-value="2026-05-09"'
    const sheet = (a: string, b: string, c: string) => `<table:table table:name="S">${rowXml(cellXml(`table:style-name="box" ${num(1)} ${spans(2, 2)}`, '1'), a)}${rowXml(b, c)}</table:table>`
    const held = await converted(await ods(sheet(under(day, '2026-05-09'), under(num(2), '2'), under(day, '2026-05-09')), { auto }))
    const styles = await held('xl/styles.xml')
    const xfs = [...styles.slice(styles.indexOf('<cellXfs')).matchAll(/<xf numFmtId="(\d+)"[^>]*borderId="(\d+)"/g)]
    const borders = [...styles.matchAll(/<border>.*?<\/border>/g)].map((m) => ['left', 'right', 'top', 'bottom'].filter((s) => m[0].includes(`<${s} style`)).join(' '))
    const xml = await held('xl/worksheets/sheet1.xml')
    const look = (ref: string) => {
      const [, format, border] = xfs[Number(new RegExp(`<c r="${ref}"(?: s="(\\d+)")?`).exec(xml)![1] ?? 0)]
      return [Number(format) >= 164, borders[Number(border)]]
    }
    expect([look('B1'), look('A2'), look('B2')]).toEqual([[true, 'right'], [false, 'bottom'], [true, 'right bottom']])
    // (the same as cells that hold nothing have)
    const empty = await converted(await ods(sheet(...([1, 2, 3].map(() => under('table:style-name="day"')) as [string, string, string])), { auto }))
    expect((await empty('xl/styles.xml')).match(/<borders.*<\/borders>/)![0]).toBe(styles.match(/<borders.*<\/borders>/)![0])
  })

  test('makes no merged cell of its own, and repeats as other cells do', async () => {
    const part = await converted(await ods(`<table:table table:name="S">${rowXml(cellXml(`${num(1)} ${spans(4, 1)}`, '1'), under(`${num(7)} ${spans(2, 1)}`, '7'), under(`${num(8)} table:number-columns-repeated="2"`, '8'))}</table:table>`))
    const xml = await part('xl/worksheets/sheet1.xml')
    expect(xml).toContain('<mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>')
    expect(xml).toContain('<c r="B1"><v>7</v></c><c r="C1"><v>8</v></c><c r="D1"><v>8</v></c>')
  })
})

describe('formulas that read another file (.ods)', () => {
  const FILE = '&apos;file:///home/me/prices.ods&apos;#'
  const text = (s: string) => cellXml('office:value-type="string"', s)
  const number = (v: number) => cellXml(num(v), String(v))
  const formula = (f: string, attrs: string, shown: string) => cellXml(`table:formula="of:=${f.replaceAll('FILE', FILE).replace(/"/g, '&quot;')}" ${attrs}`, shown)
  /** the cells a file keeps of a sheet of another one, as LibreOffice writes them: a table of their own behind the sheets */
  const kept = (sheet: string, rows: string, source = '<table:table-source xlink:type="simple" xlink:href="../prices.ods" table:mode="copy-results-only"/>') =>
    `<table:table table:name="${FILE}${sheet}" table:print="false" table:style-name="ta_extref">${source}<table:table-column table:number-columns-repeated="3"/>${rows}</table:table>`
  const auto = '<style:style style:name="ta_extref" style:family="table"><style:table-properties table:display="false"/></style:style>'
  // (a cell of it is its value, whatever made that)
  const prices = kept('Prices', rowXml(text('Bolt'), number(12.5)) + rowXml(text('Nut'), formula('[FILE$Prices.B1]-9.5', num(3), '3'))) + kept('Old &amp; new', rowXml(text('May')))
  const order = (...rows: string[]) => `<table:table table:name="Order">${rows.join('')}</table:table>`

  test('are computed from the cells the file keeps of it, which are no sheet of the workbook', async () => {
    const book = await edited(
      await ods(
        order(
          rowXml(text('Bolt'), number(4), formula('[.B1]*[FILE$Prices.B1]', num(50), '50')),
          rowXml(text('Nut'), number(2), formula('VLOOKUP([.A2];[FILE$Prices.$A$1:.$B$2];2;0)*[.B2]*TAX', num(18), '18')),
          // (the last of them has nothing in the other file)
          rowXml(text('As of'), formula('[FILE$&apos;Old &amp; new&apos;.A1]', 'office:value-type="string" office:string-value="May"', 'May'), formula('[.B1]+[FILE$Prices.C9]', num(4), '4')),
        ) +
          prices +
          '<table:named-expressions><table:named-expression table:name="TAX" table:base-cell-address="$Order.$A$1" table:expression="[FILE$Prices.$B$2]"/></table:named-expressions>'.replace('FILE', FILE),
        { auto },
      ),
    )
    const shown = async (b = book) => {
      const s = await b.sheet(0)
      return [0, 1, 2].map((r) => `${s.text(r, 1)} ${s.text(r, 2)}`)
    }
    expect(book.info.xlsx!.sheets.map((s) => s.name)).toEqual(['Order'])
    expect(await shown()).toEqual(['4 50', '2 18', 'May 4'])
    expect((await (await book.sheet(0)).detail(0, 2))!.formula).toBe('=B1*[1]Prices!B1')
    await book.set(0, 1, '5')
    await book.set(1, 0, 'Bolt')
    expect(await shown()).toEqual(['5 62.5', '2 75', 'May 5'])

    expect(await book.saved('xl/workbook.xml')).toMatch(/<\/sheets><externalReferences><externalReference r:id="rId4"\/><\/externalReferences><definedNames><definedName name="TAX">\[1\]Prices!\$B\$2</)
    expect(await book.saved('xl/_rels/workbook.xml.rels')).toContain('<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>')
    expect(await book.saved('xl/externalLinks/_rels/externalLink1.xml.rels')).toContain('Target="prices.ods" TargetMode="External"')
    expect(await book.saved('xl/externalLinks/externalLink1.xml')).toEndWith(
      '<sheetNames><sheetName val="Prices"/><sheetName val="Old &amp; new"/></sheetNames><sheetDataSet>' +
        '<sheetData sheetId="0"><row r="1"><cell r="A1" t="str"><v>Bolt</v></cell><cell r="B1"><v>12.5</v></cell></row><row r="2"><cell r="A2" t="str"><v>Nut</v></cell><cell r="B2"><v>3</v></cell></row><row r="9"><cell r="C9"/></row></sheetData>' +
        '<sheetData sheetId="1"><row r="1"><cell r="A1" t="str"><v>May</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>',
    )
    expect(await book.saved('[Content_Types].xml')).toContain('<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>')
    // saved and opened again, it goes on
    const again = await edited(new Uint8Array(await ((await book.engine.call('save', [])) as Blob).arrayBuffer()), 'book.xlsx')
    await again.set(0, 1, '2')
    expect(await shown(again)).toEqual(['2 25', '2 75', 'May 2'])
  })

  test('hold their value alone where the file keeps nothing of it, or Excel computes them only while that file is open', async () => {
    const rows = [
      formula('[.B1]*[FILE$Sizes.B1]', num(7), '7'),
      formula('SUM([FILE$Prices.B1:$Sizes.B2])', num(8), '8'),
      formula('COUNTIF([FILE$Prices.A1:.A2];"Nut")+[.B1]', num(5), '5'),
      formula('IF([.B1]>0;SUMIFS([FILE$Prices.B1:.B2];[FILE$Prices.A1:.A2];"Nut");0)', num(3), '3'),
      formula('SUM(OFFSET([FILE$Prices.B1];0;0;2;1))', num(15.5), '15.5'),
      // (beside it, one whose COUNTIF is of cells here)
      formula('COUNTIF([.B1:.B2];">0")*[FILE$Prices.B2]', num(6), '6'),
    ]
    const book = await edited(await ods(order(...rows.map((f, r) => rowXml(text('x'), number(4 + r), f))) + prices, { auto }))
    const xml = await book.saved()
    expect(rows.map((_, r) => new RegExp(`<c r="C${r + 1}"[^>]*>(.*?)</c>`).exec(xml)![1])).toEqual(['<v>7</v>', '<v>8</v>', '<v>5</v>', '<v>3</v>', '<v>15.5</v>', '<f>COUNTIF(B1:B2,"&gt;0")*[1]Prices!B2</f><v>6</v>'])
    await book.set(0, 1, '0')
    expect((await book.sheet(0)).block.rows.map((r) => r.cells.find((c) => c[0] === 2)![1])).toEqual(['7', '8', '5', '3', '15.5', '3'])
    // without that one nothing links to the other file
    const none = await converted(await ods(order(...rows.slice(0, 5).map((f) => rowXml(text('x'), number(4), f))) + prices, { auto }))
    expect(await none('xl/workbook.xml')).not.toContain('externalReferences')
    expect(await none('[Content_Types].xml')).not.toContain('externalLink')
  })

  test('name the file where it is: beside a flat one, or at its own address', async () => {
    const source = (href: string) => `<table:table-source xlink:type="simple" xlink:href="${href}"/>`
    // (an apostrophe is doubled in a formula, and not in the name of a table)
    const target = async (source: string, flat = false, name = 'prices.ods') => {
      const read = formula('[FILE$Prices.A1]', num(1), '1').replace('prices.ods', name.replace('&apos;', '&apos;&apos;'))
      const body = order(rowXml(read)) + kept('Prices', rowXml(number(1)), source).replace('prices.ods&apos;', `${name}&apos;`)
      const part = await converted(flat ? fods(body) : await ods(body))
      return / Target="([^"]*)"/.exec(await part('xl/externalLinks/_rels/externalLink1.xml.rels'))![1]
    }
    expect(await target(source('../../my prices.ods'))).toBe('../my%20prices.ods')
    expect(await target(source('../prices.ods'), true)).toBe('../prices.ods')
    expect(await target(source('http://example.org/a.ods'))).toBe('http://example.org/a.ods')
    expect(await target('', false, 'Ann&apos;s.ods')).toBe("file:///home/me/Ann's.ods")
  })
})

describe('rows and columns repeated on each page (.ods)', () => {
  const cols = (n = 1) => `<table:table-column table:number-columns-repeated="${n}"/>`
  const head = (kind: 'columns' | 'rows', x: string) => `<table:table-header-${kind}>${x}</table:table-header-${kind}>`
  const line = rowXml(cellXml('office:value-type="string"', 'x'))
  const titles = async (body: string) => {
    const part = await converted(await ods(`<table:table table:name="My plan">${body}</table:table>`))
    return /<definedName name="_xlnm.Print_Titles" localSheetId="0">(.*?)<\/definedName>/.exec(await part('xl/workbook.xml'))?.[1]
  }

  test('are the print titles of the sheet', async () => {
    expect(await titles(cols() + head('columns', cols(2)) + cols(5) + line + head('rows', line + line) + line)).toBe("'My plan'!$B:$C,'My plan'!$2:$3")
    expect(await titles(head('columns', cols()) + cols(5) + line)).toBe("'My plan'!$A:$A")
    expect(await titles(cols(6) + head('rows', line) + line)).toBe("'My plan'!$1:$1")
    expect(await titles(cols(6) + line)).toBeUndefined()
  })

  test('go from the first to the last of them where an outline group breaks them', async () => {
    const group = (kind: 'column' | 'row', x: string) => `<table:table-${kind}-group>${x}</table:table-${kind}-group>`
    const columns = head('columns', cols()) + group('column', head('columns', cols(2)) + cols()) + cols(3)
    const rows = head('rows', line) + group('row', head('rows', line) + line) + line
    expect(await titles(columns + rows)).toBe("'My plan'!$A:$C,'My plan'!$1:$2")
  })
})

describe('rows hidden below the table (.ods)', () => {
  const rows = (n: number, attrs = '') => `<table:table-row table:number-rows-repeated="${n}"${attrs}><table:table-cell table:number-columns-repeated="16384"/></table:table-row>`
  const hidden = ' table:visibility="collapse"'
  const text = rowXml(cellXml('office:value-type="string"', 'x'))
  /** the rows of `list` that are shown, when the file is opened and when what was saved of it is */
  const shown = async (table: string, ...list: number[]) => {
    const first = await edited(await ods(`<table:table table:name="S">${table}</table:table>`))
    await first.set(0, 1, '1')
    const again = await edited(new Uint8Array(await ((await first.engine.call('save', [])) as Blob).arrayBuffer()), 'book.xlsx')
    return [first, again].map((b) => list.filter((r) => !(b.engine as any).xlsx.sheetsData.get(0).rowHidden(r - 1)))
  }

  test('to the end of the sheet stay hidden, and the empty ones among the others shown', async () => {
    const all = [1, 2, 3, 4, 5]
    expect(await shown(text + rows(2) + text + rows(1) + rows(1_048_570, hidden) + rows(1, hidden), ...all, 6, 1000, 50_000, 1_048_576)).toEqual([all, all])
    const far = [1, 2, 20_001]
    expect(await shown(text + rows(20_000) + rows(1_028_575, hidden), ...far, 20_002, 1_048_576)).toEqual([far, far])
    const part = await converted(await ods(`<table:table table:name="S">${text + rows(1) + rows(1_048_574, hidden)}</table:table>`))
    expect(await part('xl/worksheets/sheet1.xml')).toMatch(/<sheetFormatPr [^>]* zeroHeight="1"\/>.*<\/c><\/row><row r="2"><\/row><\/sheetData>/)
  })

  test('to a row before its end stay hidden too, and what comes after them is shown', async () => {
    expect(await shown(text + rows(2999, hidden), 1, 2, 3000, 3001, 1_048_576)).toEqual([[1, 3001, 1_048_576], [1, 3001, 1_048_576]])
    // (rows taken out above a hidden end: as many at the end are shown)
    expect(await shown(text + rows(1_048_275, hidden), 1, 2, 1_048_276, 1_048_277, 1_048_576)).toEqual([[1, 1_048_277, 1_048_576], [1, 1_048_277, 1_048_576]])
  })
})
