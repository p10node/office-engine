import { expect, test } from 'bun:test'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { XlsxWorkbook } from '../src/core/xlsx/workbook'

async function stats(rows: string, range: { r0: number; c0: number; r1: number; c1: number }) {
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const pkg = new OpcPackage(zip)
  pkg.setPart('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`)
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
