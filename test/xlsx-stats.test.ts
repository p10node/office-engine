import { expect, test } from 'bun:test'
import { book, openBook } from './xlsx-builder'
import { elapsedFormat, formatValue } from '../src/core/xlsx/numfmt'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { loadDelimited, type LoadReport } from '../src/core/xlsx/import'
import type { ByteSource } from '../src/core/source'
import { resolveStrings } from '../src/react/strings'
import { figureText } from '../src/react/xlsx/figure'
import { MAX_ROWS, SheetData, XlsxWorkbook } from '../src/core/xlsx/workbook'

async function stats(rows: string, range: { r0: number; c0: number; r1: number; c1: number }, tail = '') {
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const pkg = new OpcPackage(zip)
  pkg.setPart('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData>${tail}</worksheet>`)
  const wb = await XlsxWorkbook.open(pkg, 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  return wb.stats(0, range)
}

test('the selected range counts filled cells and sums its numbers, not its booleans or text', async () => {
  const out = await stats(
    '<row r="1"><c r="A1"><v>1.5</v></c><c r="B1"><v>2</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="inlineStr"><is><t>note</t></is></c></row>' +
    '<row r="2"><c r="A2"><v>4</v></c><c r="B2"><f>SUM(A1:A2)</f><v>5.5</v></c></row>',
    { r0: 0, c0: 0, r1: 1, c1: 3 },
  )
  expect(out.count).toBe(6)
  expect(out.numericCount).toBe(4)
  expect(out.sum).toBeCloseTo(13)
})

test('a range outside the sheet holds no figures', async () => {
  const out = await stats('<row r="1"><c r="A1"><v>7</v></c></row>', { r0: 5, c0: 5, r1: 8, c1: 8 })
  expect(out).toEqual({ count: 0, numericCount: 0, sum: 0 })
})

test('the rows a filter hides are not counted, those hidden by hand outside it are', async () => {
  const row = (r: number, hidden = false) => `<row r="${r}"${hidden ? ' hidden="1"' : ''}><c r="A${r}"><v>${r}</v></c></row>`
  const rows = row(1) + row(2) + row(3, true) + row(4, true) + row(5) + row(6) + row(7, true)
  const all = { r0: 0, c0: 0, r1: 6, c1: 0 }
  // the filter covers A1:A5 (A1 is its header): rows 3 and 4 are filtered out, row 7 was hidden by hand
  const filtered = await stats(rows, all, '<autoFilter ref="A1:A5"/>')
  expect(filtered).toEqual({ count: 5, numericCount: 5, sum: 1 + 2 + 5 + 6 + 7 })
  // without a filter nothing is left out
  expect(await stats(rows, all)).toEqual({ count: 7, numericCount: 7, sum: 28 })
})

/** a one-column text of `n` ones, read by pages (a small budget keeps only the first ones in memory) */
async function paged(n: number) {
  const bytes = new TextEncoder().encode('1\n'.repeat(n))
  const source: ByteSource = {
    size: bytes.length,
    read: async (offset, length) => bytes.subarray(offset, offset + length),
    // (a few KB at a time: the budget is checked between chunks)
    stream: (offset, length) => {
      let pos = offset
      const end = Math.min(offset + length, bytes.length)
      return new ReadableStream<Uint8Array>({
        pull(ctrl) {
          if (pos >= end) return ctrl.close()
          ctrl.enqueue(bytes.slice(pos, Math.min(pos + 4096, end)))
          pos += 4096
        },
      })
    },
  }
  const d = new SheetData()
  const report: LoadReport = { chunk: async () => {}, reset: () => {} }
  await loadDelimited(d, { source, sep: ',', budget: 1000, pageRows: 1024 }, report)
  expect(d.pages).toBeDefined()
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const wb = await XlsxWorkbook.open(new OpcPackage(zip), 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  wb.sheetsData.set(0, d)
  return wb
}

test('a whole-column selection of a sheet with more rows than a workbook holds counts them all', async () => {
  const wb = await paged(MAX_ROWS + 500)
  const out = await wb.stats(0, { r0: 0, c0: 0, r1: MAX_ROWS + 499, c1: 0 })
  expect(out).toEqual({ count: MAX_ROWS + 500, numericCount: MAX_ROWS + 500, sum: MAX_ROWS + 500 })
}, 60_000)

test('a range of a paged sheet too long to read at once says its figures are partial', async () => {
  const wb = await paged(5000)
  const whole = await wb.stats(0, { r0: 0, c0: 0, r1: 4999, c1: 0 })
  expect(whole).toEqual({ count: 5000, numericCount: 5000, sum: 5000 })
  // (the limit is a parameter for this: the real one is millions of rows)
  const cut = await wb.stats(0, { r0: 0, c0: 0, r1: 4999, c1: 0 }, 2000)
  expect(cut).toEqual({ count: 2000, numericCount: 2000, sum: 2000, partial: true })
  // a range inside the limit is whole
  expect(await wb.stats(0, { r0: 10, c0: 0, r1: 19, c1: 0 }, 2000)).toEqual({ count: 10, numericCount: 10, sum: 10 })
})

/** xf 1: 0%; 2: "$"#,##0.00; 3: h:mm; 4: #,##0.00; 5: a date; 6: hides what it holds */
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<numFmts count="2"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/><numFmt numFmtId="165" formatCode=";;;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  `<cellXfs count="7">${[0, 9, 164, 20, 4, 14, 165].map((id) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0"/>`).join('')}</cellXfs></styleSheet>`

/** the figures of the column A of these cells: value (a number, or an error) and format */
async function figures(cells: [number | string, number][], at?: number) {
  const xml = cells.map(([v, s], i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${s}"${typeof v === 'string' ? ' t="e"' : ''}><v>${v}</v></c></row>`).join('')
  const { engine } = await openBook(await book({ sheets: [{ name: 'S', rows: xml }], styles: STYLES }))
  return (engine.call as (n: string, a: unknown[]) => Promise<any>)('xlsx.stats', [0, { r0: 0, c0: 0, r1: cells.length - 1, c1: 0 }, at === undefined ? undefined : { r: at, c: 0 }])
}

test('the sum and the average are shown in the format of the cells (#716)', async () => {
  expect(await figures([[0.1, 1], [0.2, 1], [0.3, 1]])).toMatchObject({ sumText: '60%', averageText: '20%' })
  expect(await figures([[1000, 2], [2000.25, 2], [3000.25, 2]])).toMatchObject({ sumText: '$6,000.50', averageText: '$2,000.17' })
  expect(await figures([[1.5 / 24, 3], [2.25 / 24, 3], [0.75 / 24, 3]])).toMatchObject({ sumText: '4:30', averageText: '1:30' })
  // past a day the hours go on counting, the average of times of a day stays a time
  expect(await figures([[0.75, 3], [0.75, 3]])).toMatchObject({ sumText: '36:00', averageText: '18:00' })
})

test('the active cell says the format, when it holds a number; General leaves the figures to the view', async () => {
  const cells: [number, number][] = [[1, 0], [2, 1], [3, 2]]
  expect((await figures(cells)).sumText).toBeUndefined()
  expect((await figures(cells, 2)).sumText).toBe('$6.00')
  expect((await figures(cells, 1)).sumText).toBe('600%')
  expect((await figures([[5, 6], [6, 6]])).sumText).toBeUndefined()
})

test('a sum has no noise of binary fractions', async () => {
  const many = Array.from({ length: 1000 }, (): [number, number] => [33333.33, 4])
  const out = await figures(many)
  expect(out.sum).toBe(33333330)
  expect(out.sumText).toBe('33,333,330.00')
})

test('cells with an error are counted, and the figures of the others are not given a format', async () => {
  const out = await figures([[5, 2], ['#DIV/0!', 0], [7, 2]])
  expect(out).toEqual({ count: 3, numericCount: 2, sum: 12, errors: 1 })
})

test('a sum of times counts on in the unit the format writes, read as the format is read (#716)', () => {
  const at = (fmt: string, v: number) => [elapsedFormat(fmt, v), formatValue(v, elapsedFormat(fmt, v)).text]
  // letters of a colour, a quoted word and an escaped one are no codes
  expect(at('[Red]h:mm', 1.3)).toEqual(['[Red][h]:mm', '31:12'])
  expect(at('"hours "h:mm', 1.3)).toEqual(['"hours "[h]:mm', 'hours 31:12'])
  expect(at('h "h" mm', 1.3)).toEqual(['[h] "h" mm', '31 h 12'])
  expect(at('\\h h:mm', 1.3)).toEqual(['\\h [h]:mm', 'h 31:12'])
  expect(at('hh:mm:ss', 1.3)).toEqual(['[hh]:mm:ss', '31:12:00'])
  expect(at('h:mm;@', 1.3)).toEqual(['[h]:mm;@', '31:12'])
  expect(at('[h]:mm', 1.3)).toEqual(['[h]:mm', '31:12'])
  expect(at('mm:ss', 1.5 / 24)).toEqual(['[mm]:ss', '90:00'])
  expect(at('ss.0', 100 / 86400)).toEqual(['[ss].0', '100.0'])
  // under the unit above, as it is
  expect(at('h:mm', 0.5)[0]).toBe('h:mm')
  expect(at('mm:ss', 1 / 48)[0]).toBe('mm:ss')
  // a time of the clock, a date and a month stay
  for (const fmt of ['[$-409]h:mm AM/PM', 'h:mm A/P', 'd/m/yyyy h:mm', 'mmm', '0.00', '"d" 0']) expect(at(fmt, 40000.5)[0]).toBe(fmt)
})

test('a whole column of a text longer than a workbook, held in memory, counts every row, and a fill goes on there (#738)', async () => {
  const wb = await paged(5000)
  const d = new SheetData()
  const n = MAX_ROWS + 500
  for (let r = 0; r < n; r++) d.rows[r] = [0, 0, 1, 0]
  for (let r = n - 3; r < n; r++) d.rows[r] = [0, 0, 1, 0, 1, 0, 1, 0]
  d.maxRow = n - 1
  d.maxCol = 1
  d.done = true
  wb.sheetsData.set(0, d)
  const whole = { count: n, numericCount: n, sum: n }
  // (as the view names it, down to the last row, and as a whole column of a host's call, down to Excel's)
  expect(await wb.stats(0, { r0: 0, c0: 0, r1: n - 1, c1: 0 })).toEqual(whole)
  expect(await wb.stats(0, { r0: 0, c0: 0, r1: MAX_ROWS - 1, c1: 0 })).toEqual(whole)
  // a double click on the fill handle goes to the end of the column beside
  expect(await wb.fillTarget(0, { r0: n - 3, c0: 1, r1: n - 3, c1: 1 })).toBe(n - 1)
})

test('a sum is that of the numbers as written: small ones are kept, and numbers that balance are 0', async () => {
  const sum = async (...xs: number[]) => (await figures(xs.map((x) => [x, 0]))).sum
  expect(await sum(1e-7, 2e-7)).toBe(3e-7)
  expect(await sum(0.1, 0.2)).toBe(0.3)
  expect(await sum(0.1, 0.2, -0.3, 0)).toBe(0)
  expect(await sum(1e9, 1e-7, -1e9)).toBe(1e-7)
  expect(await sum(1e16, 1, -1e16)).toBe(1)
  // (computed ones, whose last digits are open: thirds, and 1.1-1)
  expect(await sum(1 / 3, 1 / 3, 1 / 3, -1, 0)).toBe(0)
  expect(await sum(1.1 - 1, -0.1, 0)).toBe(0)
  // (differences of large amounts: 0.77 but for what those leave open; a difference that was typed counts)
  expect(await sum(1234567890.12 - 1234567889.35, -0.77)).toBe(0)
  expect(await sum(10.1 - 10, -0.1)).toBe(0)
  expect(await sum(106375.13 - 100000, 30020.08, -6375.13, -30020.08)).toBe(0)
  // (what lies further from cents than that, or is all there is, stays)
  expect(await sum(0.1234567890123456, -0.123)).toBeCloseTo(0.0004567890123456, 16)
  expect(await sum(5.684341886080802e-14)).toBe(5.684341886080802e-14)
  expect(await sum(1.0000000000001, -1)).toBeCloseTo(1e-13, 15)
  expect(await sum(0.123456789012345, -0.12345)).toBeCloseTo(6.789012345e-6, 16)
  expect(await sum(1e-20, 2e-20)).toBeCloseTo(3e-20, 30)
  expect(await sum(5e-324)).toBe(5e-324)
  expect(await sum(1.7e308, 1.7e308)).toBe(1.7e308)
  // amounts in cents, up and down again in another order
  const amounts = Array.from({ length: 1000 }, (_, i) => Math.round(((i * 7919) % 100_003) * 1.37e5) / 100)
  expect(await sum(...amounts, ...[...amounts].reverse().map((x) => -x), 0.01)).toBe(0.01)
})

test('a format that would show zero of a figure that is not gets the decimals to show it', async () => {
  expect(await figures([[0.001, 2], [0.003, 2]])).toMatchObject({ sumText: '$0.004', averageText: '$0.002' })
  expect(await figures([[0.00123456, 1]])).toMatchObject({ sumText: '0.123%' })
  expect(await figures([[-0.00049, 4]])).toMatchObject({ sumText: '-0.00049' })
  // (as it was where there is something to see, and where it is 0)
  expect(await figures([[0.1, 2], [0.005, 2]])).toMatchObject({ sumText: '$0.11', averageText: '$0.05' })
  expect(await figures([[0.1, 2], [0.2, 2], [-0.3, 2], [0, 2]])).toMatchObject({ sumText: '$0.00', averageText: '$0.00' })
  // what differences of amounts leave in their last digits is no amount
  for (const left of [4.35 * 100 - 435, 1234567890.12 - 1234567889.35 - 0.77]) expect(await figures([[left, 2], [0, 2]])).toMatchObject({ averageText: '$0.00' })
  expect(await figures([[1e-8, 2]])).toMatchObject({ sumText: '$0.00000001' })
  // too small for that: left to the view
  expect((await figures([[1e-15, 2]])).sumText).toBeUndefined()
})

test('a figure of cells in General has the digits that count, and no others', () => {
  const s = resolveStrings('en-US')
  const shown = (v: number, strings = s) => figureText(strings, v)
  expect([1e-7 + 2e-7, 0.1 + 0.2, 0.983278426211, 1 / 3, 5 / 3].map((v) => shown(v))).toEqual(['0.0000003', '0.3', '0.9832784262', '0.3333333333', '1.666666667'])
  // six decimals at least, as before
  expect([12345678.987654321, 1234.5, 1e6].map((v) => shown(v))).toEqual(['12,345,678.987654', '1,234.5', '1,000,000'])
  expect([1.23456789012e-7, -3.3e-20, 5e-324].map((v) => shown(v))).toEqual(['1.23456789E-07', '-3.3E-20', '5E-324'])
  // whole numbers to the last digit as far as a double has it; past that no zeros in the place of digits
  expect([1234567890123456, 9007199254740991, 1e16, 12345678901234567890, 1e300].map((v) => shown(v))).toEqual(['1,234,567,890,123,456', '9,007,199,254,740,991', '10,000,000,000,000,000', '1.23456789012346E+19', '1E+300'])
  expect([0, -0].map((v) => shown(v))).toEqual(['0', '0'])
  expect([1.23456e-7, 1234.5].map((v) => shown(v, resolveStrings('de')))).toEqual(['1,23456E-07', '1.234,5'])
})
