import { expect, test } from 'bun:test'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { XlsxWorkbook } from '../src/core/xlsx/workbook'
import { XlsxEditor, getEntry } from '../src/core/xlsx/editor'
import type { Range } from '../src/core/xlsx/types'

async function setup(rows: string) {
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const pkg = new OpcPackage(zip)
  pkg.setPart('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`)
  const wb = await XlsxWorkbook.open(pkg, 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  const ed = new XlsxEditor(wb)
  const d = wb.sheetsData.get(0)!
  const value = (r: number, c = 0) => getEntry(d, r, c)?.[1]
  return { ed, value, workbook: wb }
}

const src = (r0: number, r1: number, c = 0): Range => ({ r0, c0: c, r1, c1: c })
const range = (r0: number, r1: number, c = 0): Range => ({ r0, c0: c, r1, c1: c })

test('a single number advances by one in a series fill', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 3), dir: 'down', mode: 'series', src: src(0, 0) })
  expect([value(0), value(1), value(2), value(3)]).toEqual([1, 2, 3, 4])
})

test('two numbers continue their difference', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>2</v></c></row><row r="2"><c r="A2"><v>5</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 5), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4), value(5)]).toEqual([8, 11, 14, 17])
})

test('a descending sequence keeps its negative step', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>10</v></c></row><row r="2"><c r="A2"><v>8</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 4), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4)]).toEqual([6, 4, 2])
})

test('a repeated number has no step and just copies in a series fill', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>7</v></c></row><row r="2"><c r="A2"><v>7</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 4), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4)]).toEqual([7, 7, 7])
})

test('text has no series and repeats the source block', async () => {
  const { ed, value } = await setup(
    '<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>b</t></is></c></row>',
  )
  await ed.sheetOp(0, { op: 'fill', range: range(0, 5), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4), value(5)]).toEqual(['a', 'b', 'a', 'b'])
})

test('a date advances a day at a time', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1" t="d"><v>2024-01-15</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 3), dir: 'down', mode: 'series', src: src(0, 0) })
  expect([value(0), value(1), value(2), value(3)]).toEqual(['2024-01-15', '2024-01-16', '2024-01-17', '2024-01-18'])
})

test('a formula keeps relative references in a series fill', async () => {
  const { ed, workbook } = await setup(
    '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1</f><v>3</v></c></row>' +
    '<row r="2"><c r="A2"><v>4</v></c></row>',
  )
  await ed.sheetOp(0, { op: 'fill', range: range(0, 4, 1), dir: 'down', mode: 'series', src: src(0, 0, 1) })
  const formula = (r: number) => workbook.sheetsData.get(0)!.formulas.get(r * 16384 + 1)
  expect(formula(1)).toBe('A2')
  expect(formula(2)).toBe('A3')
  expect(formula(3)).toBe('A4')
})

test('a rightward series advances across columns', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>3</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 4 }, dir: 'right', mode: 'series', src: { r0: 0, c0: 0, r1: 0, c1: 1 } })
  expect([value(0, 2), value(0, 3), value(0, 4)]).toEqual([5, 7, 9])
})

test('copy mode still repeats the source value', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 3), dir: 'down' })
  expect([value(1), value(2), value(3)]).toEqual([1, 1, 1])
})
