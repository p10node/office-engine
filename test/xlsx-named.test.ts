/** #420: what the view is told for the Name box, the input message of a cell and the cells a formula spills over */
import { describe, expect, test } from 'bun:test'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const NAMES =
  `<definedName name="Rate">Data!$B$1</definedName><definedName name="Area">Data!$A$1:$B$3</definedName><definedName name="Aaa">'It''s, 2'!$C$4</definedName>` +
  `<definedName name="Multi">'It''s, 2'!$B$2,Data!$B$2</definedName><definedName name="Col">Data!$C:$C</definedName><definedName name="Line">Data!$5:$6</definedName>` +
  `<definedName name="Moved">OFFSET(Data!$A$1,1,1)</definedName><definedName name="Five">5</definedName><definedName name="Secret" hidden="1">Data!$A$9</definedName>` +
  `<definedName name="Own" localSheetId="1">'It''s, 2'!$A$1</definedName><definedName name="Lost">#REF!$A$1</definedName>`
const open = async (tail = '') =>
  openBook(await book({ sheets: [{ name: 'Data', rows: rows([[1, 2], [3, 4], [5, 6]]), tail }, { name: "It's, 2", rows: rows([[1]]) }], names: NAMES }))
const call = (o: Opened, m: string, ...a: unknown[]) => o.engine.call(m as never, a as never) as Promise<any>
const place = async (o: Opened, text: string, sheet = 0, from = 'A1') => {
  const p = await call(o, 'xlsx.placeOf', sheet, text, at(from))
  return p && [p.sheet, p.r0, p.c0, p.r1, p.c1].join(' ')
}
const name = (o: Opened, a: string, b = a, sheet = 0) => call(o, 'xlsx.nameOf', sheet, { r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })

describe('#420 the Name box', () => {
  test('an address, a range, whole columns and rows, another sheet, a name', async () => {
    const o = await open()
    expect(await place(o, 'b7')).toBe('0 6 1 6 1')
    expect(await place(o, ' $C$3:A1 ')).toBe('0 0 0 2 2')
    expect(await place(o, 'A:B')).toBe('0 0 0 1048575 1')
    expect(await place(o, '2:3')).toBe('0 1 0 2 16383')
    expect(await place(o, "'It''s, 2'!B3")).toBe('1 2 1 2 1')
    expect(await place(o, 'rate')).toBe('0 0 1 0 1')
    expect(await place(o, 'Area')).toBe('0 0 0 2 1')
    expect(await place(o, 'Moved')).toBe('0 1 1 1 1')
    // (of several areas, the first)
    expect(await place(o, 'Multi')).toBe('1 1 1 1 1')
    expect(await place(o, 'B2,A1')).toBe('0 1 1 1 1')
    expect(await call(o, 'xlsx.placeOf', 0, 'OFFSET(A1,0,0,COUNTA(A1:A9),2),D5', at('A1'))).toEqual({ sheet: 0, r0: 0, c0: 0, r1: 2, c1: 1, more: [{ r0: 4, c0: 3, r1: 4, c1: 3 }] })
    // a name of one sheet is known there
    expect(await place(o, 'Own', 1)).toBe('1 0 0 0 0')
    for (const none of ['', '  ', 'Nope', 'Five', '5', 'A0', 'A1048577', 'XFE1', 'Gone!A1', 'Lost', 'SUM(A1:A2)', '"x"', 'B7 B8', '((', '=']) expect([none, await place(o, none)]).toEqual([none, undefined])
  })

  test('the name of exactly the cells selected', async () => {
    const o = await open()
    expect(await name(o, 'B1')).toBe('Rate')
    expect(await name(o, 'A1', 'B3')).toBe('Area')
    expect(await name(o, 'A1', 'B2')).toBeUndefined()
    expect(await name(o, 'C4', 'C4', 1)).toBe('Aaa')
    expect(await name(o, 'C4')).toBeUndefined()
    expect(await name(o, 'A1', 'A1', 1)).toBe('Own')
    expect(await name(o, 'A9')).toBeUndefined()
    expect(await call(o, 'xlsx.nameOf', 0, { r0: 0, c0: 2, r1: 1048575, c1: 2 })).toBe('Col')
    expect(await call(o, 'xlsx.nameOf', 0, { r0: 4, c0: 0, r1: 5, c1: 16383 })).toBe('Line')
    // it goes with its cells, and with the name of their sheet
    await call(o, 'xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 })
    expect(await name(o, 'B3')).toBe('Rate')
    expect(await name(o, 'B1')).toBeUndefined()
    await call(o, 'xlsx.undo')
    expect(await name(o, 'B1')).toBe('Rate')
    await call(o, 'xlsx.bookOp', { op: 'rename', index: 0, name: 'New one' })
    expect(await name(o, 'B1')).toBe('Rate')
    expect(await place(o, 'Rate', 1)).toBe('0 0 1 0 1')
  })
})

test('#420 the input message of a cell, where the rule shows one', async () => {
  const o = await open(
    '<dataValidations count="4"><dataValidation type="whole" showInputMessage="1" promptTitle="Qty" prompt="Enter 1-10_x000a_or nothing" sqref="A1:A2"><formula1>1</formula1><formula2>10</formula2></dataValidation>' +
      '<dataValidation type="list" showInputMessage="1" prompt="One of two" sqref="B1"><formula1>"a,b"</formula1></dataValidation>' +
      '<dataValidation showInputMessage="1" promptTitle="Any" sqref="C1"/><dataValidation prompt="off" sqref="D1"/></dataValidations>',
  )
  const prompt = async (ref: string) => (await call(o, 'xlsx.cell', 0, at(ref).r, at(ref).c))?.validation?.prompt
  expect(await prompt('A2')).toEqual({ title: 'Qty', text: 'Enter 1-10\nor nothing' })
  expect(await prompt('B1')).toEqual({ text: 'One of two' })
  expect(await prompt('C1')).toEqual({ title: 'Any' })
  expect(await prompt('D1')).toBeUndefined()
  expect(await prompt('A3')).toBeUndefined()
})

test('#420 a cell filled by a formula says which, and what it fills', async () => {
  const o = await open()
  const filled = async (ref: string) => (await call(o, 'xlsx.cell', 0, at(ref).r, at(ref).c))?.filled
  await call(o, 'xlsx.set', 0, [{ r: 0, c: 2, input: '=SORT(A1:B3,1,-1)' }])
  const all = { formula: '=SORT(A1:B3,1,-1)', r: 0, c: 2, range: { r0: 0, c0: 2, r1: 2, c1: 3 }, spills: true }
  expect(await filled('C1')).toEqual(all)
  expect(await filled('D3')).toEqual(all)
  expect(await filled('C4')).toBeUndefined()
  expect(await filled('A1')).toBeUndefined()
  // something typed in its way: it fills nothing
  await call(o, 'xlsx.set', 0, [{ r: 2, c: 3, input: 'x' }])
  for (const ref of ['C1', 'C2', 'D3']) expect(await filled(ref)).toBeUndefined()
  await call(o, 'xlsx.undo')
  expect(await filled('C2')).toEqual(all)
  // a formula of one value fills its own cell
  await call(o, 'xlsx.set', 0, [{ r: 5, c: 5, input: '=SUM(A1:A3)' }])
  expect(await filled('F6')).toBeUndefined()
})

test('#420 a formula that is hidden in a protected sheet is not told by the cells it fills, nor by a hidden cell', async () => {
  const styles =
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf/><xf applyProtection="1"><protection hidden="1"/></xf></cellXfs></styleSheet>'
  const told = async (own: number, other: number, tail = '<sheetProtection sheet="1"/>') => {
    const c = (r: number, s: number, f = '') => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="E${r}" s="${s}">${f}<v>${r * 2}</v></c></row>`
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: c(1, own, '<f t="array" ref="E1:E3">A1:A3*2</f>') + c(2, other) + c(3, other), tail }] }))
    return (await call(o, 'xlsx.cell', 0, 1, 4))?.filled?.formula
  }
  expect(await told(1, 1)).toBeUndefined()
  expect(await told(1, 0)).toBeUndefined()
  expect(await told(0, 1)).toBeUndefined()
  expect(await told(0, 0)).toBe('=A1:A3*2')
  expect(await told(1, 1, '')).toBe('=A1:A3*2')
})
