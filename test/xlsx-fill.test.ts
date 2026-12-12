import { expect, test } from 'bun:test'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { XlsxWorkbook } from '../src/core/xlsx/workbook'
import type { Range } from '../src/core/xlsx/types'

async function workbook(rows: string) {
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const pkg = new OpcPackage(zip)
  pkg.setPart('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`)
  const wb = await XlsxWorkbook.open(pkg, 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  return wb
}

const cell = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`

test('double-click fill follows the data beside the selection down to its last row', async () => {
  const wb = await workbook(
    '<row r="1">' + cell('A1', 1) + cell('B1', 5) + '</row>' +
    '<row r="2">' + cell('A2', 2) + '</row>' +
    '<row r="3">' + cell('A3', 3) + '</row>' +
    '<row r="4">' + cell('A4', 4) + '</row>' +
    '<row r="5">' + cell('A5', 5) + '</row>',
  )
  expect(await wb.fillTarget(0, { r0: 0, c0: 1, r1: 0, c1: 1 })).toBe(4)
})

test('double-click fill stops at the first gap in the neighbouring column', async () => {
  const wb = await workbook(
    '<row r="1">' + cell('A1', 1) + cell('B1', 9) + '</row>' +
    '<row r="2">' + cell('A2', 2) + '</row>' +
    '<row r="4">' + cell('A4', 4) + '</row>',
  )
  expect(await wb.fillTarget(0, { r0: 0, c0: 1, r1: 0, c1: 1 })).toBe(1)
})

test('a selection in the first column follows the data on its right', async () => {
  const wb = await workbook(
    '<row r="1">' + cell('A1', 3) + cell('B1', 1) + '</row>' +
    '<row r="2">' + cell('B2', 2) + '</row>' +
    '<row r="3">' + cell('B3', 3) + '</row>',
  )
  expect(await wb.fillTarget(0, { r0: 0, c0: 0, r1: 0, c1: 0 })).toBe(2)
})

test('the column on the left wins over the one on the right', async () => {
  const wb = await workbook(
    '<row r="1">' + cell('A1', 1) + cell('B1', 9) + cell('C1', 1) + '</row>' +
    '<row r="2">' + cell('A2', 2) + cell('C2', 2) + '</row>' +
    '<row r="3">' + cell('C3', 3) + '</row>',
  )
  expect(await wb.fillTarget(0, { r0: 0, c0: 1, r1: 0, c1: 1 })).toBe(1)
})

test('nothing beside the selection means nothing to fill', async () => {
  const wb = await workbook('<row r="1">' + cell('B1', 1) + '</row>')
  expect(await wb.fillTarget(0, { r0: 0, c0: 1, r1: 0, c1: 1 })).toBeNull()
})

test('a selection on the last row has no target', async () => {
  const wb = await workbook('<row r="1">' + cell('A1', 1) + cell('B1', 2) + '</row>')
  expect(await wb.fillTarget(0, { r0: 0, c0: 1, r1: 0, c1: 1 })).toBeNull()
})

test('a formula in the neighbouring column counts as data', async () => {
  const wb = await workbook(
    '<row r="1">' + '<c r="A1"><f>1+1</f><v>2</v></c>' + cell('B1', 7) + '</row>' +
    '<row r="2">' + '<c r="A2"><f>2+2</f><v></v></c>' + '</row>',
  )
  const range: Range = { r0: 0, c0: 1, r1: 0, c1: 1 }
  expect(await wb.fillTarget(0, range)).toBe(1)
})
