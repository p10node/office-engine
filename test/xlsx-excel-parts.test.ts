/** Parts of a saved workbook that agree with each other and with what Excel takes (#1204 #1208–#1212 #1243 #1247 #1283 #1518 #1520) */
import { describe, expect, test } from 'bun:test'
import { BUILTIN_FORMATS, formatValue, quotedFormat } from '../src/core/xlsx/numfmt'
import { FIELD_FORMATS } from '../src/core/convert'
import { givesValue } from '../src/core/xlsx/cellxtra'
import { badFormat, problems } from './xlsx-valid'
import { at, book, openBook, rows, unzip, type BookSpec, type CellSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const SHEET = 'xl/worksheets/sheet1.xml'

const rels = (list: [string, string, string][]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${REL}/${type}`}" Target="${target}"/>`).join('')}</Relationships>`
const override = (path: string, type: string) => `<Override PartName="/${path}" ContentType="${type}"/>`

/** opens a workbook that the check takes as it is */
async function open(spec: BookSpec): Promise<Opened> {
  const src = await book(spec)
  expect(await problems(src)).toEqual([])
  return openBook(src)
}
/** saves, and the check finds nothing wrong in what was saved */
async function saved(o: Opened) {
  const out = await o.save()
  expect(await problems(out.blob)).toEqual([])
  return out
}
const call = (o: Opened, method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) as Promise<any>
const op = (o: Opened, x: unknown, sheet = 0) => call(o, 'xlsx.sheetOp', sheet, x)
const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })

describe('number formats with bare letters (#1204)', () => {
  test('letters that are no code are written in quotes, and show as before', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[40, 1234]]) }] })
    await call(o, 'xlsx.format', 0, range('A1'), { numFmt: '0 kg' })
    await call(o, 'xlsx.format', 0, range('B1'), { numFmt: '#,##0 VND' })
    // (a D read as the day made a date of it)
    expect([await o.shown(0, 0, 0), await o.shown(0, 0, 1)]).toEqual(['40 kg', '1,234 VND'])
    const styles = await (await saved(o)).text('xl/styles.xml')
    expect(styles).toContain('formatCode="0 &quot;kg&quot;"')
    expect(styles).toContain('formatCode="#,##0 &quot;VND&quot;"')
  })

  test('which letters are quoted', () => {
    const cases: [string, string][] = [
      ['#,##0 đ', '#,##0 "đ"'],
      ['0.00 m²', '0.00 "m"²'],
      ['0 h', '0 "h"'],
      ['[Red]0 USD;(0 USD)', '[Red]0 "USD";(0 "USD")'],
      ['yyyy-mm-ddThh:mm', 'yyyy-mm-dd"T"hh:mm'],
      ['yyyy年m月d日', 'yyyy"年"m"月"d"日"'],
      ['0 đồng', '0 "đồng"'],
      ['General kg', 'General "kg"'],
      ['General m', 'General "m"'],
      ['@ h', '@ "h"'],
    ]
    for (const [code, want] of cases) expect(quotedFormat(code)).toBe(want)
    for (const code of [...Object.values(BUILTIN_FORMATS).filter((c) => !/[年月时]/.test(c.replace(/"[^"]*"/g, ''))), ...FIELD_FORMATS, 'mm:ss.0', 'h:mm AM/PM', '[h]:mm:ss.00', 'aaaa', 'e', '[$-411]ggge"年"m"月"', '0.00E+00', '"kg" 0', '0\\ \\k', '_(* #,##0_)', '[$€-407] #,##0']) {
      expect(quotedFormat(code)).toBe(code)
      expect(badFormat(code)).toBe(false)
    }
    for (const [code] of cases) {
      expect(badFormat(code)).toBe(true)
      expect(badFormat(quotedFormat(code))).toBe(false)
    }
    // the letters show the same quoted
    for (const code of ['0 kg', '#,##0 đ']) expect(formatValue(12.5, quotedFormat(code)).text).toBe(formatValue(12.5, code).text)
  })
})

describe('a sparkline whose cells are gone (#1208)', () => {
  const line = (f: string, cell: string) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${cell}</xm:sqref></x14:sparkline>`
  const make = (group = '', attrs = '') =>
    open({
      sheets: [
        { name: 'Report', rows: rows([['a', 'b']]), tail: `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup${attrs}>${group}<x14:sparklines>${line('Data!A1:C1', 'B1')}${line('Data!A2:C2', 'B2')}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>` },
        { name: 'Data', rows: rows([[1, 2, 3], [4, 5, 6], [7, 8, 9]]) },
      ],
    })

  test('its rows deleted: no formula, as Excel writes it; Undo gives it back', async () => {
    const o = await make()
    await o.load(1)
    await op(o, { op: 'deleteRows', at: 0, n: 1 }, 1)
    expect(await (await saved(o)).text(SHEET)).toContain('<x14:sparkline><xm:sqref>B1</xm:sqref></x14:sparkline>')
    expect((await call(o, 'xlsx.sparklines', 0)).list.map((s: any) => [s.r, s.values])).toEqual([[1, [4, 5, 6]]])
    await call(o, 'xlsx.undo')
    expect(await (await saved(o)).text(SHEET)).toContain('<xm:f>Data!A1:C1</xm:f>')
  })

  test('its columns deleted, and the dates of a date axis', async () => {
    const o = await make('<xm:f>Data!A3:C3</xm:f>', ' dateAxis="1"')
    await o.load(1)
    await op(o, { op: 'deleteRows', at: 2, n: 1 }, 1)
    const xml = await (await saved(o)).text(SHEET)
    expect(xml).not.toContain('dateAxis')
    expect(xml).toContain('<xm:f>Data!A1:C1</xm:f>')
    await op(o, { op: 'deleteCols', at: 0, n: 3 }, 1)
    expect(await (await saved(o)).text(SHEET)).not.toContain('<xm:f>')
  })

  test('the sheet of the dates deleted', async () => {
    const o = await make('<xm:f>Data!A3:C3</xm:f>', ' dateAxis="1"')
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 1 })
    await saved(o)
  })
})

/** a sheet with two notes, written as Excel writes them, or with the drawing openpyxl writes */
function notes(drawing: string, part?: string) {
  const note = (ref: string, n: number) => `<comment ref="${ref}" authorId="0" xr:uid="{00000000-0006-0000-0000-00000000000${n}}"><text><t>note ${n}</t></text></comment>`
  part ??= `<comments xmlns="${NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><authors><author>Ann</author></authors><commentList>${note('A3', 1)}${note('D5', 2)}</commentList></comments>`
  return open({
    sheets: [{ name: 'S', rows: rows([[1], [2], [3, 4, 5], [6], [7, 8, 9, 10]]), tail: '<legacyDrawing r:id="v"/>' }],
    types: override('xl/comments1.xml', `${CT}.comments+xml`) + '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['v', 'vmlDrawing', '../drawings/vmlDrawing1.vml'], ['c', 'comments', '../comments1.xml']]),
      'xl/comments1.xml': part,
      'xl/drawings/vmlDrawing1.vml': drawing,
    },
  })
}
const V = 'urn:schemas-microsoft-com:vml'
const O = 'urn:schemas-microsoft-com:office:office'
const EX = 'urn:schemas-microsoft-com:office:excel'
const excelShape = (n: number, r: number, c: number) => `<v:shape id="_x0000_s102${n}" type="#_x0000_t202" style="position:absolute;visibility:hidden"><x:ClientData ObjectType="Note"><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`
const EXCEL_VML = `<xml xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${EX}">${excelShape(5, 2, 0)}${excelShape(6, 4, 3)}</xml>`
/** openpyxl: a bare root, and prefixes of its own declared on each element */
const openpyxlShape = (n: number, r: number, c: number) =>
  `<ns0:shape xmlns:ns0="${V}" xmlns:ns1="${O}" xmlns:ns2="${EX}" id="_x0000_s102${n}" type="#_x0000_t202" style="position:absolute; width:108pt; visibility:hidden" fillcolor="#ffffe1" ns1:insetmode="auto"><ns0:fill color2="#ffffe1" /><ns0:textbox style="mso-direction-alt:auto"><div style="text-align:left" /></ns0:textbox><ns2:ClientData ObjectType="Note"><ns2:MoveWithCells /><ns2:Row>${r}</ns2:Row><ns2:Column>${c}</ns2:Column></ns2:ClientData></ns0:shape>`
const OPENPYXL_VML = `<xml><ns0:shapelayout xmlns:ns0="${O}" xmlns:ns1="${V}" ns1:ext="edit"><ns0:idmap ns1:ext="edit" data="1" /></ns0:shapelayout><ns0:shapetype xmlns:ns0="${V}" xmlns:ns1="${O}" id="_x0000_t202" coordsize="21600,21600" ns1:spt="202" path="m,l,21600r21600,l21600,xe"><ns0:stroke joinstyle="miter" /></ns0:shapetype>${openpyxlShape(5, 2, 0)}${openpyxlShape(6, 4, 3)}</xml>`

const comment = (o: Opened, cell: string, text: string) => {
  const id = '{00000000-0000-4000-8000-000000000001}'
  return call(o, 'xlsx.comment', id, { id, author: { name: 'Bo' }, time: '2026-01-01T00:00:00Z', text, at: { sheet: SHEET, ...at(cell) } })
}

describe('comments beside notes (#1209)', () => {
  test.each([
    ['a comment added', (o: Opened) => comment(o, 'B7', 'new')],
    ['a row inserted', (o: Opened) => op(o, { op: 'insertRows', at: 0, n: 1 })],
    ['a column inserted', (o: Opened) => op(o, { op: 'insertCols', at: 0, n: 1 })],
  ])('%s: the notes keep the namespaces they are written in', async (_, edit) => {
    const o = await notes(EXCEL_VML)
    await edit(o)
    const xml = await (await saved(o)).text('xl/comments1.xml')
    expect(xml).toContain('xr:uid=')
    expect(xml).toContain('xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"')
    expect(xml).toContain('mc:Ignorable="xr"')
  })

  test('a part written with a prefix for its own names', async () => {
    const note = (ref: string) => `<x:comment ref="${ref}" authorId="0"><x:text><x:t>${ref}</x:t></x:text></x:comment>`
    const o = await notes(EXCEL_VML, `<x:comments xmlns:x="${NS}"><x:authors><x:author>Ann</x:author></x:authors><x:commentList>${note('A3')}${note('D5')}</x:commentList></x:comments>`)
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect(await (await saved(o)).text('xl/comments1.xml')).toContain('<x:comment ref="A4"')
  })
})

describe('the drawing of notes openpyxl writes (#1210)', () => {
  test.each([
    ['a row deleted', (o: Opened) => op(o, { op: 'deleteRows', at: 1, n: 1 }), 2],
    ['a comment added', (o: Opened) => comment(o, 'B2', 'new'), 3],
    ['a row inserted', (o: Opened) => op(o, { op: 'insertRows', at: 0, n: 1 }), 2],
  ])('%s: the shapes are named as Excel names them, and there is one a note', async (_, edit, count) => {
    const o = await notes(OPENPYXL_VML)
    await edit(o)
    const out = await saved(o)
    const vml = await out.text('xl/drawings/vmlDrawing1.vml')
    expect(vml.match(/<v:shape /g)?.length).toBe(count)
    expect(vml.match(/ObjectType="Note"/g)?.length).toBe(count)
    expect(vml).not.toMatch(/ns\d:/)
    expect(vml.match(/<v:shapetype /g)?.length).toBe(1)
    // (and it reads again)
    const again = await openBook(out.blob)
    expect((await call(again, 'comments.list')).length).toBe(count)
  })
})

describe('a shared formula whose first cell is written again (#1211)', () => {
  const make = () =>
    open({
      sheets: [{ name: 'S', rows: rows(Array.from({ length: 6 }, (_, i) => [6 - i, 2, i === 0 ? { f: 'A1*B1', v: 12, shared: { si: 0, ref: 'C1:C6' } } : { f: '', v: (6 - i) * 2, shared: { si: 0 } }])) }],
    })

  test.each([
    ['sorted in part', (o: Opened) => op(o, { op: 'sort', range: range('A1', 'C3'), col: 0 })],
    ['sorted and undone', async (o: Opened) => (await op(o, { op: 'sort', range: range('A1', 'C3'), col: 0 }), call(o, 'xlsx.undo'))],
  ])('%s: the cells below keep their formulas', async (_, edit) => {
    const o = await make()
    await edit(o)
    const xml = await (await saved(o)).text(SHEET)
    expect(xml).toContain('<f>A4*B4</f>')
    expect(xml).toContain('<f>A6*B6</f>')
  })
})

describe('the totals row of a table (#1212)', () => {
  const table = `<table xmlns="${NS}" id="1" name="Pay" displayName="Pay" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Who" totalsRowLabel="Total"/><tableColumn id="2" name="Hours" totalsRowFunction="sum"/><tableColumn id="3" name="Pay" totalsRowFunction="custom"><totalsRowFormula>SUM(Pay[Pay])*2</totalsRowFormula></tableColumn></tableColumns></table>`
  const make = () =>
    open({
      sheets: [
        {
          name: 'S',
          rows: rows([['Who', 'Hours', 'Pay'], ['Ann', 1, 10], ['Bo', 2, 20], ['Total', { f: 'SUBTOTAL(109,Pay[Hours])', v: 3 }, { f: 'SUM(Pay[Pay])*2', v: 60 }]]),
          tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>',
        },
      ],
      types: override('xl/tables/table1.xml', `${CT}.table+xml`),
      parts: { 'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]), 'xl/tables/table1.xml': table },
    })
  const part = async (o: Opened) => (await saved(o)).text('xl/tables/table1.xml')

  test('untouched, the part is as the file had it', async () => {
    const o = await make()
    await o.set(0, 'B2', '5')
    expect(await part(o)).toBe(table)
  })

  test.each(['Unit Price', 'a-b', 'A.B', 'x#1', "d's", 'a,b'])('the column renamed to %s: its sum is still one', async (name) => {
    const o = await make()
    await o.set(0, 'B1', name)
    expect(await part(o)).toContain('totalsRowFunction="sum"')
  })

  test.each([
    ['a label typed', 'A4', 'Sum', 'name="Who" totalsRowLabel="Sum"'],
    ['another function', 'B4', '=SUBTOTAL(104,Pay[Hours])', 'name="Hours" totalsRowFunction="max"'],
    ['a formula of one’s own', 'B4', '=1+1', 'name="Hours" totalsRowFunction="custom"><totalsRowFormula>1+1</totalsRowFormula>'],
    ['another formula of one’s own', 'C4', '=SUM(Pay[Pay])', '<totalsRowFormula>SUM(Pay[Pay])</totalsRowFormula>'],
    ['text in place of a function', 'B4', 'all', 'name="Hours" totalsRowLabel="all"'],
    ['a number in place of a label', 'A4', '7', 'name="Who" totalsRowFunction="custom"><totalsRowFormula>7</totalsRowFormula>'],
    ['a number in place of a formula', 'C4', '7', 'name="Pay" totalsRowFunction="custom"><totalsRowFormula>7</totalsRowFormula>'],
    ['nothing in place of a function', 'B4', '', 'name="Hours"/>'],
    ['a formula in place of a label', 'A4', '=SUBTOTAL(103,Pay[Who])', 'name="Who" totalsRowFunction="count"'],
  ])('%s', async (_, cell, input, want) => {
    const o = await make()
    await o.set(0, cell, input)
    expect(await part(o)).toContain(want)
    await call(o, 'xlsx.undo')
    expect(await part(o)).toBe(table)
  })

  test('Replace all, and a paste over the row', async () => {
    const o = await make()
    await call(o, 'xlsx.replace', 0, 'Total', 'Sum')
    expect(await part(o)).toContain('totalsRowLabel="Sum"')
    await op(o, { op: 'paste', range: range('A4', 'B4'), from: { r0: 9, c0: 0 }, cells: [[[2, 'End', 0], [0, 5, 0]]] })
    const xml = await part(o)
    expect(xml).toContain('totalsRowLabel="End"')
    expect(xml).not.toContain('totalsRowFunction="sum"')
  })

  test('a copy of the sheet says the same of its own table', async () => {
    const o = await make()
    await o.set(0, 'A4', 'Sum')
    await call(o, 'xlsx.bookOp', { op: 'duplicate', index: 0 })
    const out = await saved(o)
    const copy = out.paths.find((p) => /tables\/table\d+\.xml$/.test(p) && p !== 'xl/tables/table1.xml')!
    expect(await out.text(copy)).toContain('totalsRowLabel="Sum"')
  })
})

describe('a total in a column of a table that had none (#1518)', () => {
  /** two rows of data and a totals row, `last` its cells; the table says nothing of the totals of Hours and Pay but `hours` */
  const spec = (last: (CellSpec | null)[] = ['Total'], hours = ''): BookSpec => ({
    sheets: [{ name: 'S', rows: rows([['Who', 'Hours', 'Pay'], ['Ann', 1, 10], ['Bob', 2, 20], last]), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
    types: override('xl/tables/table1.xml', `${CT}.table+xml`),
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]),
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Pay" displayName="Pay" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Who" totalsRowLabel="Total"/><tableColumn id="2" name="Hours"${hours}/><tableColumn id="3" name="Pay"/></tableColumns></table>`,
    },
  })
  const make = () => open(spec())
  /** what the saved file says of the column Hours, and the cell of its total */
  const total = async (o: Opened, ref = 'B4', path = SHEET, table = 'xl/tables/table1.xml') => {
    const out = await saved(o)
    const column = /<tableColumn id="2"[^>]*?(?:\/>|>.*?<\/tableColumn>)/.exec(await out.text(table))![0]
    return [column.replace(/<tableColumn id="2" name="[^"]*" ?|<\/tableColumn>/g, ''), new RegExp(`<c r="${ref}"([^>]*?(?:/>|>.*?</c>))`).exec(await out.text(path))?.[1].replace(/ s="\d+"/, '')]
  }
  const custom = (f: string) => `totalsRowFunction="custom"><totalsRowFormula>${f}</totalsRowFormula>`

  test.each([
    ['a number', '32', custom('32'), '><f ca="0">32</f><v>32</v></c>'],
    ['a number below zero', '-1.5', custom('-1.5'), '><f ca="0">-1.5</f><v>-1.5</v></c>'],
    ['a very large number', '1E+25', custom('1e+25'), '><f ca="0">1e+25</f><v>1e+25</v></c>'],
    ['a number above those a formula may say', '1E+308', custom('6.25e+306*16'), '><f ca="0">6.25e+306*16</f><v>1e+308</v></c>'],
    ['one below them', '-3E-310', custom('-3.4587645138205304e-292/1152921504606847000'), '><f ca="0">-3.4587645138205304e-292/1152921504606847000</f><v>-3e-310</v></c>'],
    ['a formula that has several values', '=B2:C2', custom('B2:C2'), ' cm="1" t="e"><f t="array" ref="B4">B2:C2</f><v>#VALUE!</v></c>'],
    ['a percentage', '10%', custom('0.1'), '><f ca="0">0.1</f><v>0.1</v></c>'],
    ['a date', '2027-01-02', custom('46389'), '><f ca="0">46389</f><v>46389</v></c>'],
    ['TRUE', 'TRUE', custom('TRUE'), ' t="b"><f ca="0">TRUE</f><v>1</v></c>'],
    ['an error', '#N/A', custom('#N/A'), ' t="e"><f ca="0">#N/A</f><v>#N/A</v></c>'],
    ['a formula that is a number', '=32', custom('32'), '><f>32</f><v>32</v></c>'],
    ['a formula', '=1+1', custom('1+1'), '><f>1+1</f><v>2</v></c>'],
    ['a sum of the cells above', '=SUM(B2:B3)', custom('SUM(B2:B3)'), '><f>SUM(B2:B3)</f><v>3</v></c>'],
    ['the total of the column', '=SUBTOTAL(109,[Hours])', 'totalsRowFunction="sum"/>', '><f>SUBTOTAL(109,Pay[Hours])</f><v>3</v></c>'],
    ['its average', '=SUBTOTAL(101,Pay[Hours])', 'totalsRowFunction="average"/>', '><f>SUBTOTAL(101,Pay[Hours])</f><v>1.5</v></c>'],
    ['the total of another column', '=SUBTOTAL(109,[Pay])', custom('SUBTOTAL(109,Pay[Pay])'), '><f>SUBTOTAL(109,Pay[Pay])</f><v>30</v></c>'],
    ['an array formula', '=SUM(B2:B3*C2:C3)', custom('SUM(B2:B3*C2:C3)'), ' cm="1"><f t="array" ref="B4">SUM(B2:B3*C2:C3)</f><v>50</v></c>'],
    ['a text', 'none', 'totalsRowLabel="none"/>', ' t="inlineStr"><is><t xml:space="preserve">none</t></is></c>'],
  ])('%s', async (_, input, column, cell) => {
    const o = await make()
    const before = await total(o)
    await o.set(0, 'B4', input)
    const shown = await o.shown(0, 3, 1)
    expect(await total(o)).toEqual([column, cell])
    // the file opened again shows the same, a value is a value there and a formula one, and saved again it says the same
    const again = await openBook((await o.save()).blob)
    expect(await again.shown(0, 3, 1)).toBe(shown)
    expect(!!(await again.formula(0, 3, 1))).toBe(input[0] === '=')
    await again.set(0, 'F1', 'x')
    expect(await total(again)).toEqual([column, cell])
    await call(o, 'xlsx.undo')
    expect(await total(o)).toEqual(before)
    await call(o, 'xlsx.redo')
    expect(await total(o)).toEqual([column, cell])
  })

  // (each of them was opened in Excel; with `sum` it refuses those that are formulas of their own here)
  test.each([
    ['SUBTOTAL(109, Pay[Hours])', 'custom'],
    ['SUBTOTAL( 109,Pay[Hours])', 'custom'],
    ['SUBTOTAL(109,Pay[Hours] )', 'custom'],
    [' SUBTOTAL(109,Pay[Hours])', 'custom'],
    ['SUBTOTAL(109,pay[Hours])', 'custom'],
    ['subtotal(109,pay[hours])', 'custom'],
    ['subtotal(109,Pay[Hours])', 'sum'],
    ['SUBTOTAL(109,Pay[hours])', 'sum'],
    ['SUBTOTAL(109,Pay[[Hours]])', 'sum'],
    ['SUBTOTAL(109,Pay[ Hours ])', 'sum'],
    ['SUM(Pay[Hours ])', 'custom'],
    ['SUM(Pay[[ #Data ],[Hours]])', 'custom'],
  ])('the spelling %p', async (input, fn) => {
    const o = await make()
    // (blanks in the brackets are of no name)
    const as = input.replace(/\[ *(#?\w+) *\]/, '[$1]')
    await o.set(0, 'B4', '=' + input)
    expect(await total(o)).toEqual([fn === 'custom' ? custom(as) : `totalsRowFunction="${fn}"/>`, `><f>${as}</f><v>3</v></c>`])
  })

  // (as Excel writes a name with such a sign at its edge: only an ordinary blank there gets it a second pair of brackets)
  test.each([
    ['nb\u00a0', 'nb\u00a0'],
    ['em\u2003', 'em\u2003'],
    ['[x, net', "'[x, net"],
    ['[x, net', "'[x, net "],
  ])('the column %p in single brackets keeps its name', async (column, written) => {
    const src = spec()
    src.sheets[0].rows = rows([['Who', column, 'Pay'], ['Ann', 1, 10], ['Bob', 2, 20], ['Total']])
    src.parts!['xl/tables/table1.xml'] = String(src.parts!['xl/tables/table1.xml']).replace('name="Hours"', `name="${column}"`)
    const o = await open(src)
    await o.set(0, 'E9', `=SUM(Pay[${written}])`)
    expect(await o.shown(0, 8, 4)).toBe('3')
    await op(o, { op: 'insertRows', at: 6, n: 1 })
    expect(/<c r="E10".*?<\/c>/.exec(await (await saved(o)).text(SHEET))![0]).toBe(`<c r="E10"><f>SUM(Pay[${written.trimEnd() === written ? written : written.replace(/ $/, '')}])</f><v>3</v></c>`)
  })

  test('a value the file has under a label is mended; a formula made an array formula of the same text', async () => {
    const o = await openBook(await book(spec(['Total', 5], ' totalsRowLabel="Sum"')))
    await o.set(0, 'D9', 'x')
    expect(await total(o)).toEqual([custom('5'), '><f ca="0">5</f><v>5</v></c>'])
    const f = 'SUM($B$2:$B$3*2)'
    const src = spec(['Total', { f, v: 6 }], ` totalsRowFunction="custom"><totalsRowFormula>${f}</totalsRowFormula></tableColumn`)
    src.parts!['xl/tables/table1.xml'] = String(src.parts!['xl/tables/table1.xml']).replace('</tableColumn/>', '</tableColumn>')
    const own = await open(src)
    await op(own, { op: 'paste', range: range('B4'), from: { sheet: 'S', r0: 3, c0: 1 }, cells: [[[0, 6, 0, f, null, { array: true }]]] })
    expect((await total(own))[0]).toBe(custom(f).replace('<totalsRowFormula>', '<totalsRowFormula array="1">'))
  })

  test('a copy of the sheet says the formula of its own table', async () => {
    const o = await make()
    await o.set(0, 'B4', '=SUM(Pay[Hours])*2')
    await call(o, 'xlsx.bookOp', { op: 'duplicate', index: 0 })
    const out = await saved(o)
    const [table] = out.paths.filter((p) => /tables\/table[^1]/.test(p))
    const name = / displayName="([^"]*)"/.exec(await out.text(table))![1]
    expect(name).not.toBe('Pay')
    expect((await total(o, 'B4', 'xl/worksheets/sheet2.xml', table))[0]).toBe(custom(`SUM(${name}[Hours])*2`))
    // (a formula of the whole table too)
    const whole = await make()
    await whole.set(0, 'B4', '=FOO(Pay)')
    await call(whole, 'xlsx.bookOp', { op: 'duplicate', index: 0 })
    const [column, cell] = await total(whole, 'B4', 'xl/worksheets/sheet2.xml', table)
    expect(column).toBe(custom(`FOO(${name}[])`))
    expect(cell).toContain(`>FOO(${name}[])</f>`)
  })

  test('which formulas with the default said are values', () => {
    const is: [string, string, string][] = [['32', '', '32'], ['32', 'n', '32'], ['TRUE', 'b', '1'], ['FALSE', 'b', '0'], ['46389', 'd', '2027-01-02'], ['#N/A', 'e', '#N/A']]
    const not: [string, string, string][] = [['32', '', '33'], ['16*2', '', '32'], ['TRUE', 'b', '0'], ['A1', 'b', '1'], ['A1', 'd', '2027-01-02'], ['46389', 'd', ''], ['A1', 'e', '#N/A'], ['"a"', 'str', 'a']]
    for (const [f, t, v] of is) expect([f, t, v, givesValue(f, t, v)]).toEqual([f, t, v, true])
    for (const [f, t, v] of not) expect([f, t, v, givesValue(f, t, v)]).toEqual([f, t, v, false])
  })

  test('the workbook goes on holding the number', async () => {
    const o = await make()
    await o.set(0, 'B4', '32')
    await o.save()
    expect(await o.formula(0, 3, 1)).toBeUndefined()
  })

  test('filled down, filled as a series, pasted, replaced', async () => {
    const o = await make()
    await op(o, { op: 'fill', range: range('B3', 'B4'), dir: 'down' })
    expect((await total(o))[0]).toBe(custom('2'))
    await op(o, { op: 'fill', range: range('B2', 'B4'), dir: 'down', mode: 'series', src: range('B2', 'B3') })
    expect((await total(o))[0]).toBe(custom('3'))
    await op(o, { op: 'paste', range: range('B4'), from: { sheet: 'S', r0: 1, c0: 2 }, cells: [[[0, 10, 0]]], moved: true })
    expect((await total(o))[0]).toBe(custom('10'))
    await o.set(0, 'B4', 'ten')
    await call(o, 'xlsx.replace', 0, 'ten', '45')
    expect((await total(o))[0]).toBe(custom('45'))
    await op(o, { op: 'clear', range: range('B4') })
    expect((await total(o))[0]).toBe('/>')
  })

  test('rows and columns put in and taken out, the column renamed, the rows sorted', async () => {
    const o = await make()
    await o.set(0, 'B4', '32')
    await o.set(0, 'C4', '=SUBTOTAL(109,[Pay])')
    await o.set(0, 'C1', 'Sum')
    await op(o, { op: 'insertRows', at: 2, n: 2 })
    expect(await total(o, 'B6')).toEqual([custom('32'), '><f ca="0">32</f><v>32</v></c>'])
    await op(o, { op: 'sort', range: range('A2', 'C5'), col: 1, desc: true })
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect(await total(o, 'C5')).toEqual([custom('32'), '><f ca="0">32</f><v>32</v></c>'])
    expect(await (await saved(o)).text('xl/tables/table1.xml')).toContain('name="Sum" totalsRowFunction="sum"/>')
  })

  test('copies of the sheet, one of them of a copy, that nothing was done to', async () => {
    const o = await make()
    await o.set(0, 'B4', '32')
    await call(o, 'xlsx.bookOp', { op: 'duplicate', index: 0 })
    await call(o, 'xlsx.bookOp', { op: 'duplicate', index: 1 })
    const out = await saved(o)
    const sheets = out.paths.filter((p) => /worksheets\/sheet\d+\.xml$/.test(p))
    expect(sheets.length).toBe(3)
    for (const p of sheets) expect(await out.text(p)).toContain('<c r="B4"><f ca="0">32</f><v>32</v></c>')
    await call(o, 'xlsx.load', 1)
    expect(await o.formula(1, 3, 1)).toBeUndefined()
    expect(await o.shown(1, 3, 1)).toBe('32')
  })

  test('a file saved with a total nothing is said of is mended when its sheet is written', async () => {
    const src = await book(spec(['Total', 32, { f: 'SUM(C2:C3)', v: 30 }]))
    expect((await problems(src)).length).toBe(2)
    const o = await openBook(src)
    await o.set(0, 'B2', '5')
    expect(await total(o)).toEqual([custom('32'), '><f ca="0">32</f><v>32</v></c>'])
  })

  test('a value under a function that has a name stays as the file has it', async () => {
    const o = await open(spec(['Total', 3], ' totalsRowFunction="sum"'))
    await o.set(0, 'D9', 'x')
    expect(await total(o)).toEqual(['totalsRowFunction="sum"/>', '><v>3</v></c>'])
  })

  test('the totals row deleted: the columns say nothing of it any more; Undo gives it back', async () => {
    const o = await make()
    await o.set(0, 'B4', '32')
    await op(o, { op: 'deleteRows', at: 3, n: 1 })
    const table = await (await saved(o)).text('xl/tables/table1.xml')
    expect(table).toContain('ref="A1:C3"')
    expect(table).not.toContain('totals')
    await call(o, 'xlsx.undo')
    expect(await total(o)).toEqual([custom('32'), '><f ca="0">32</f><v>32</v></c>'])
  })

  test('a formula another program says the default of is a formula, and one typed over a value too', async () => {
    const f = '<f ca="0">SUM(B2:B3)</f>'
    const src = spec(['Total', 32])
    src.sheets[0].rows = src.sheets[0].rows!.replace('<c r="B2"><v>1</v></c>', `<c r="B2">${f.replace('B2:B3', 'C2:C3')}<v>30</v></c>`).replace('<v>32</v>', '<f ca="0">32</f><v>32</v>')
    const o = await openBook(await book(src))
    expect([await o.formula(0, 1, 1), await o.formula(0, 3, 1)]).toEqual(['=SUM(C2:C3)', undefined])
    await o.set(0, 'B4', '=32')
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    const again = await openBook((await o.save()).blob)
    expect([await again.formula(0, 2, 1), await again.formula(0, 4, 1)]).toEqual(['=SUM(C3:C4)', '=32'])
    // (typed over such a formula too)
    await o.set(0, 'B3', '=30')
    expect(await (await openBook((await o.save()).blob)).formula(0, 2, 1)).toBe('=30')
  })
})

describe('slicers and timelines of a sheet that is deleted (#1243)', () => {
  const pivot = `<pivotTableDefinition xmlns="${NS}" name="PivotTable1" cacheId="1"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`
  const cache = (tag: string, name: string) => `<${tag} xmlns="${NS}" name="${name}" sourceName="Region"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables></${tag}>`
  const frame = (name: string) => `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="${name}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
  /** the slicer and the timeline on sheet `on` (1: a dashboard; 2: with the pivot table) */
  const make = (on: 1 | 2) =>
    open({
      sheets: [1, 2].map((n) => ({
        name: n === 1 ? 'Dash' : 'Report',
        rows: rows([['x']]),
        tail:
          n === on
            ? `<drawing r:id="d"/><extLst><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${X14}"><x14:slicerList><x14:slicer r:id="s"/></x14:slicerList></ext><ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="${X15}"><x15:timelineRefs><x15:timelineRef r:id="l"/></x15:timelineRefs></ext></extLst>`
            : '',
      })),
      names: '<definedName name="Slicer_Region">#N/A</definedName><definedName name="NativeTimeline_Date">#N/A</definedName>',
      rels: `<Relationship Id="sc" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"/><Relationship Id="tc" Type="http://schemas.microsoft.com/office/2011/relationships/timelineCache" Target="timelineCaches/timelineCache1.xml"/>`,
      types:
        override('xl/pivotTables/pivotTable1.xml', `${CT}.pivotTable+xml`) +
        override('xl/slicerCaches/slicerCache1.xml', 'application/vnd.ms-excel.slicerCache+xml') +
        override('xl/timelineCaches/timelineCache1.xml', 'application/vnd.ms-excel.timelineCache+xml') +
        override('xl/slicers/slicer1.xml', 'application/vnd.ms-excel.slicer+xml') +
        override('xl/timelines/timeline1.xml', 'application/vnd.ms-excel.timeline+xml') +
        override('xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'),
      parts: {
        'xl/workbook.xml': `<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets><sheet name="Dash" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="NativeTimeline_Date">#N/A</definedName><definedName name="Slicer_Region">#N/A</definedName></definedNames><extLst><ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="${X14}"><x14:slicerCaches><x14:slicerCache r:id="sc"/></x14:slicerCaches></ext><ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${X15}"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="tc"/></x15:timelineCacheRefs></ext></extLst></workbook>`,
        'xl/pivotTables/pivotTable1.xml': pivot,
        'xl/worksheets/_rels/sheet2.xml.rels': rels([['p', 'pivotTable', '../pivotTables/pivotTable1.xml'], ...(on === 2 ? viewRels() : [])]),
        ...(on === 1 ? { 'xl/worksheets/_rels/sheet1.xml.rels': rels(viewRels()) } : {}),
        'xl/slicerCaches/slicerCache1.xml': cache('slicerCacheDefinition', 'Slicer_Region'),
        'xl/timelineCaches/timelineCache1.xml': cache('timelineCacheDefinition', 'NativeTimeline_Date'),
        'xl/slicers/slicer1.xml': `<slicers xmlns="${X14}"><slicer name="Region" cache="Slicer_Region" rowHeight="241300"/></slicers>`,
        'xl/timelines/timeline1.xml': `<timelines xmlns="${X15}"><timeline name="Date" cache="NativeTimeline_Date"/></timelines>`,
        'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${frame('Region')}${frame('Date')}</xdr:wsDr>`,
      },
    })
  const viewRels = (): [string, string, string][] => [
    ['s', 'http://schemas.microsoft.com/office/2007/relationships/slicer', '../slicers/slicer1.xml'],
    ['l', 'http://schemas.microsoft.com/office/2011/relationships/timeline', '../timelines/timeline1.xml'],
    ['d', 'drawing', '../drawings/drawing1.xml'],
  ]

  test.each([1, 2] as const)('nothing of them is left, with the slicer on sheet %d', async (on) => {
    const o = await make(on)
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 1 })
    const out = await saved(o)
    expect(out.paths.filter((p) => /slicer|timeline/i.test(p))).toEqual([])
    const wb = await out.text('xl/workbook.xml')
    expect(wb).not.toMatch(/slicerCache|timelineCache|Slicer_Region|NativeTimeline|extLst/)
    if (on === 1) {
      expect(await out.text(SHEET)).not.toMatch(/slicerList|timelineRefs|extLst/)
      expect(await out.text('xl/drawings/drawing1.xml')).not.toContain('twoCellAnchor')
    }
  })

  test('another sheet deleted leaves them', async () => {
    const o = await make(2)
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 0 })
    const out = await saved(o)
    expect(out.paths.filter((p) => /slicerCache|timelineCache/.test(p)).length).toBe(2)
  })
})

describe('the fields of a query table (#1247 #1520)', () => {
  /**
   * A table a query called `query` fills, the name of its cells `name`, and an empty sheet; `two`: another such table
   * there. `cells`: what the name says; `beside`: a cell beside the table
   */
  const spec = (query = 'Q', name = 'Q', two = false, cells = '$A$1:$C$3', beside: CellSpec | null = null): BookSpec => {
    const on = two ? [1, 2] : [1]
    const of = (path: string, n: number, text: string) => [path.replace('#', String(n)), text] as const
    return {
      names: on.map((n) => `<definedName name="${name}" localSheetId="${n - 1}" hidden="1">${'ST'[n - 1]}!${cells}</definedName>`).join(''),
      sheets: ['S', 'T'].map((sheet, i) => (i < on.length ? { name: sheet, rows: rows([['A', 'B', 'C', null, ...(beside ? [beside] : [])], [1, 2, 3], [4, 5, 6]]), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' } : { name: sheet, rows: '' })),
      types: on.map((n) => override(`xl/tables/table${n}.xml`, `${CT}.table+xml`) + override(`xl/queryTables/queryTable${n}.xml`, `${CT}.queryTable+xml`)).join(''),
      parts: Object.fromEntries(
        on.flatMap((n) => [
          of('xl/worksheets/_rels/sheet#.xml.rels', n, rels([['t', 'table', `../tables/table${n}.xml`]])),
          of('xl/tables/table#.xml', n, `<table xmlns="${NS}" id="${n}" name="${'QR'[n - 1]}" displayName="${'QR'[n - 1]}" ref="A1:C3" tableType="queryTable" totalsRowShown="0"><autoFilter ref="A1:C3"/><tableColumns count="3">${['A', 'B', 'C'].map((c, i) => `<tableColumn id="${i + 1}" uniqueName="${i + 1}" name="${c}" queryTableFieldId="${i + 1}"/>`).join('')}</tableColumns></table>`),
          of('xl/tables/_rels/table#.xml.rels', n, rels([['q', 'queryTable', `../queryTables/queryTable${n}.xml`]])),
          of('xl/queryTables/queryTable#.xml', n, `<queryTable xmlns="${NS}" name="${query}" connectionId="1"><queryTableRefresh nextId="4"><queryTableFields count="3">${['A', 'B', 'C'].map((c, i) => `<queryTableField id="${i + 1}" name="${c}" tableColumnId="${i + 1}"/>`).join('')}</queryTableFields></queryTableRefresh></queryTable>`),
        ]),
      ),
    }
  }
  const make = (...as: Parameters<typeof spec>) => open(spec(...as))
  const fields = async (o: Opened) => [...(await (await saved(o)).text('xl/queryTables/queryTable1.xml')).matchAll(/<queryTableField [^>]*?\/>/g)].map((m) => m[0].replace(/<queryTableField |\/>| name="\w"/g, ''))

  test('a column inserted, deleted, and both undone', async () => {
    const o = await make()
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect(await fields(o)).toEqual(['id="1" tableColumnId="1"', 'id="4" dataBound="0" tableColumnId="4"', 'id="2" tableColumnId="2"', 'id="3" tableColumnId="3"'])
    await call(o, 'xlsx.undo')
    expect((await fields(o)).length).toBe(3)
    await op(o, { op: 'deleteCols', at: 2, n: 1 })
    expect(await fields(o)).toEqual(['id="1" tableColumnId="1"', 'id="2" tableColumnId="2"'])
    // (the number of a column that went is given to the next one made)
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect((await fields(o)).length).toBe(3)
  })

  test('a column of the query that is deleted is in its list of deleted ones, as Excel writes it', async () => {
    const refresh = async (o: Opened) => /<queryTableRefresh.*<\/queryTableRefresh>/.exec(await (await saved(o)).text('xl/queryTables/queryTable1.xml'))![0]
    const deleted = async (o: Opened) => /<queryTableDeletedFields.*<\/queryTableDeletedFields>/.exec(await refresh(o))?.[0]
    const list = (...names: string[]) => `<queryTableDeletedFields count="${names.length}">${names.map((n) => `<deletedField name="${n}"/>`).join('')}</queryTableDeletedFields>`
    const o = await make()
    await op(o, { op: 'deleteCols', at: 1, n: 1 })
    expect(await refresh(o)).toBe(`<queryTableRefresh nextId="4"><queryTableFields count="2"><queryTableField id="1" name="A" tableColumnId="1"/><queryTableField id="3" name="C" tableColumnId="3"/></queryTableFields>${list('B')}</queryTableRefresh>`)
    await call(o, 'xlsx.undo')
    expect(await deleted(o)).toBeUndefined()
    await call(o, 'xlsx.redo')
    expect(await deleted(o)).toBe(list('B'))
    // one inserted beside the data is no column of the query
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    await op(o, { op: 'deleteCols', at: 1, n: 1 })
    expect(await deleted(o)).toBe(list('B'))
    // one more in the file that was saved, its header typed over: the query knows it by its first name
    const again = await openBook((await o.save()).blob)
    await call(again, 'xlsx.set', 0, [{ r: 0, c: 1, input: 'Costs' }])
    await op(again, { op: 'deleteCols', at: 1, n: 1 })
    expect(await deleted(again)).toBe(list('B', 'C'))
  })

  test('the list of deleted columns stands before the order of the rows, and has each name once', async () => {
    const src = spec()
    const path = 'xl/queryTables/queryTable1.xml'
    src.parts![path] = String(src.parts![path]).replace('</queryTableFields>', '</queryTableFields><sortState ref="A2:C3"/>')
    const o = await open(src)
    await op(o, { op: 'deleteCols', at: 0, n: 2 })
    expect(await (await saved(o)).text(path)).toContain('</queryTableFields><queryTableDeletedFields count="2"><deletedField name="A"/><deletedField name="B"/></queryTableDeletedFields><sortState ref="A2:C3"/>')
    src.parts![path] = String(src.parts![path]).replace('<sortState', '<queryTableDeletedFields count="1"><deletedField name="B"/></queryTableDeletedFields><sortState')
    const had = await open(src)
    await op(had, { op: 'deleteCols', at: 0, n: 2 })
    expect(await (await saved(had)).text(path)).toContain('<queryTableDeletedFields count="2"><deletedField name="B"/><deletedField name="A"/></queryTableDeletedFields><sortState')
  })

  test('a column beside the data that has a name is not in the list, and a part with a prefix keeps it', async () => {
    const path = 'xl/queryTables/queryTable1.xml'
    const src = spec('Q', 'Q', false, '$A$1:$B$3')
    src.parts![path] = String(src.parts![path]).replace('name="C"', 'name="C" dataBound="0"').replace('nextId="4"', 'nextId="4" unboundColumnsRight="1"')
    const o = await open(src)
    await op(o, { op: 'deleteCols', at: 2, n: 1 })
    expect(await (await saved(o)).text(path)).not.toContain('eleted')
    const prefixed = spec()
    prefixed.parts![path] = String(prefixed.parts![path]).replace(/<(\/?)(query)/g, '<$1x:$2').replace('xmlns=', 'xmlns:x=')
    const x = await open(prefixed)
    await op(x, { op: 'deleteCols', at: 1, n: 1 })
    expect(await (await saved(x)).text(path)).toContain('</x:queryTableFields><x:queryTableDeletedFields count="1"><x:deletedField name="B"/></x:queryTableDeletedFields></x:queryTableRefresh>')
  })

  /** the columns of the table (number, name of its own, header), the columns beside the data, and the cells with data */
  const columns = async (o: Opened) => {
    const out = await saved(o)
    const own = [...(await out.text('xl/tables/table1.xml')).matchAll(/<tableColumn [^>]*>/g)].map((m) => ['id', 'uniqueName', 'name'].map((a) => new RegExp(` ${a}="([^"]*)"`).exec(m[0])?.[1] ?? '-').join())
    const query = out.has('xl/queryTables/queryTable1.xml') ? await out.text('xl/queryTables/queryTable1.xml') : ''
    const name = /<definedName name="Q"[^>]*>([^<]*)</.exec(await out.text('xl/workbook.xml'))?.[1]
    return [own.join(' '), [...query.matchAll(/unboundColumns(?:Left|Right)="\d+"/g)].join(), name]
  }

  test('a column inserted has a name of its own: its number', async () => {
    const o = await make()
    await op(o, { op: 'insertCols', at: 1, n: 2 })
    expect(await columns(o)).toEqual(['1,1,A 4,4,Column4 5,5,Column5 2,2,B 3,3,C', '', 'S!$A$1:$E$3'])
    // again in the file that was saved
    const again = await openBook((await o.save()).blob)
    await op(again, { op: 'insertCols', at: 1, n: 1 })
    expect((await columns(again))[0]).toBe('1,1,A 6,6,Column6 4,4,Column4 5,5,Column5 2,2,B 3,3,C')
    // one deleted, and one inserted that gets its number
    await op(again, { op: 'deleteCols', at: 1, n: 1 })
    await op(again, { op: 'insertCols', at: 4, n: 1 })
    expect((await columns(again))[0]).toBe('1,1,A 4,4,Column4 5,5,Column5 2,2,B 6,6,Column6 3,3,C')
  })

  test('columns left at an edge of the table are counted, and are not of the cells with data', async () => {
    const o = await make()
    await op(o, { op: 'insertCols', at: 2, n: 1 })
    await op(o, { op: 'deleteCols', at: 3, n: 1 })
    expect(await columns(o)).toEqual(['1,1,A 2,2,B 4,4,Column4', 'unboundColumnsRight="1"', 'S!$A$1:$B$3'])
    const again = await openBook((await o.save()).blob)
    await op(again, { op: 'insertCols', at: 2, n: 1 })
    expect((await columns(again)).slice(1)).toEqual(['unboundColumnsRight="2"', 'S!$A$1:$B$3'])
    await op(again, { op: 'deleteCols', at: 2, n: 2 })
    expect((await columns(again)).slice(1)).toEqual(['', 'S!$A$1:$B$3'])
    await op(again, { op: 'insertCols', at: 1, n: 1 })
    await op(again, { op: 'deleteCols', at: 0, n: 1 })
    expect((await columns(again)).slice(1)).toEqual(['unboundColumnsLeft="1"', 'S!$B$1:$B$3'])
  })

  test('with every column of the query deleted it is a table like others', async () => {
    const o = await make()
    const files = async () => {
      const out = await saved(o)
      return Promise.all(out.paths.filter((p) => /table|Content_Types/i.test(p)).map(async (p) => [p, await out.text(p)]))
    }
    const before = await files()
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    await op(o, { op: 'deleteCols', at: 2, n: 2 })
    await op(o, { op: 'deleteCols', at: 0, n: 1 })
    expect((await columns(o))[0]).toBe('4,-,Column4')
    const out = await saved(o)
    expect(await out.text('xl/tables/table1.xml')).not.toMatch(/tableType|queryTableFieldId/)
    expect(out.paths.filter((p) => p.includes('queryTable'))).toEqual([])
    for (let i = 0; i < 3; i++) await call(o, 'xlsx.undo')
    expect(await files()).toEqual(before)
  })

  test('the name of the cells is found where the query’s begins with a digit or has a space', async () => {
    for (const [query, name] of [['2024 sales', '_2024_sales'], ['My query', 'My_query']]) {
      const o = await make(query, name)
      await op(o, { op: 'insertCols', at: 2, n: 1 })
      await op(o, { op: 'deleteCols', at: 3, n: 1 })
      expect(await (await saved(o)).text('xl/workbook.xml')).toContain(`name="${name}" localSheetId="0" hidden="1">S!$A$1:$B$3<`)
    }
  })

  test('cut to another sheet the name goes there; where one is called so the table that comes gets another', async () => {
    const names = async (o: Opened) => {
      const out = await saved(o)
      const said = await Promise.all(out.paths.filter((p) => /queryTable\d+\.xml$/.test(p)).map(async (p) => / name="([^"]*)"/.exec(await out.text(p))![1]))
      return [...(await out.text('xl/workbook.xml')).matchAll(/<definedName name="([^"]*)" localSheetId="(\d)"[^>]*>([^<]*)</g)].map((m) => m.slice(1).join(' ')).concat(said)
    }
    const cut = async (o: Opened, from: number, to: number, area: ReturnType<typeof range>, ref: string) => {
      await call(o, 'xlsx.load', 1)
      const clip: any = await call(o, 'xlsx.copy', from, area, true)
      const { r, c } = at(ref)
      await call(o, 'xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: c, r1: r + 2, c1: c + 2 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: area.r0, c0: area.c0 }, moved: true, clears: true })
    }
    const o = await make()
    const before = await names(o)
    await cut(o, 0, 1, range('A1', 'C3'), 'E2')
    expect(await names(o)).toEqual(['Q 1 T!$E$2:$G$4', 'Q'])
    await call(o, 'xlsx.undo')
    expect(await names(o)).toEqual(before)
    const two = await make('Q', 'Q', true)
    const was = await names(two)
    expect(was).toEqual(['Q 0 S!$A$1:$C$3', 'Q 1 T!$A$1:$C$3', 'Q', 'Q'])
    await cut(two, 0, 1, range('A1', 'C3'), 'E1')
    expect((await names(two)).sort()).toEqual(['ExternalData_1', 'ExternalData_1 1 T!$E$1:$G$3', 'Q', 'Q 1 T!$A$1:$C$3'])
    await call(two, 'xlsx.undo')
    expect(await names(two)).toEqual(was)
  })

  test('a file an older version saved is brought up to date as it is opened, and its values computed; one that needs nothing is as it was', async () => {
    const parts = async (blob: Blob) => {
      const out = await unzip(blob)
      return Promise.all(out.paths.map(async (p) => [p, await out.text(p)]))
    }
    const good = await book(spec())
    expect(await parts((await (await openBook(good)).save()).blob)).toEqual(await parts(good))
    // (the name without the last row, and what a formula made of it)
    const old = await openBook(await book(spec('Q', 'Q', false, '$A$1:$C$2', { f: 'SUM(S!Q)', v: 6 })))
    for (let i = 0; i < 100 && (await old.shown(0, 0, 4)) !== '21'; i++) await new Promise((r) => setTimeout(r, 5))
    expect(await old.shown(0, 0, 4)).toBe('21')
    expect((await columns(old))[2]).toBe('S!$A$1:$C$3')
  })

  test('a file with a table whose query has no name in it gets one as it is opened, and one with two of one name another', async () => {
    for (const [query, name] of [['My query', 'My_query'], ['2024', '_2024'], ['Q1', '_Q1']]) {
      const src = spec(query)
      src.names = ''
      const o = await openBook(await book(src))
      expect(await (await saved(o)).text('xl/workbook.xml')).toContain(`<definedNames><definedName name="${name}" localSheetId="0" hidden="1">S!$A$1:$C$3</definedName></definedNames>`)
    }
    const none = spec('')
    none.names = ''
    expect(await (await unzip(await call(await openBook(await book(none)), 'save'))).text('xl/workbook.xml')).not.toContain('definedName')
    // (the name another table has is not taken from it)
    const two = spec('Q', 'Q', true)
    two.names = two.names!.replace(/(?<=<\/definedName>).*/, '')
    const both = await openBook(await book(two))
    expect(await (await saved(both)).text('xl/workbook.xml')).toContain('>S!$A$1:$C$3</definedName><definedName name="Q" localSheetId="1" hidden="1">T!$A$1:$C$3</definedName>')
    // (as an Undo of a version before left them)
    const src = spec()
    src.names = '<definedName name="Q" localSheetId="0" hidden="1">T!$B$1:$D$3</definedName>' + src.names
    const o = await openBook(await book(src))
    const xml = await (await saved(o)).text('xl/workbook.xml')
    expect(xml).toContain('<definedName name="ExternalData_1" localSheetId="0" hidden="1">S!$A$1:$C$3</definedName>')
  })

  test('a name of its own that is taken; a column said to have no data in words; a query that does not read', async () => {
    const src = spec('Q', 'Q', true)
    const table = String(src.parts!['xl/tables/table1.xml'])
    src.parts!['xl/tables/table1.xml'] = table.replace('uniqueName="1"', 'uniqueName="4"')
    const query = String(src.parts!['xl/queryTables/queryTable1.xml'])
    src.parts!['xl/queryTables/queryTable1.xml'] = query.replace('<queryTableRefresh nextId="4">', '<queryTableRefresh nextId="4" unboundColumnsRight="1">').replace('name="C"', 'dataBound="false"')
    src.names = src.names!.replace('S!$A$1:$C$3', 'S!$A$1:$B$3')
    const o = await openBook(await book(src))
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect(await columns(o)).toEqual(['1,4,A 4,5,Column4 2,2,B 3,3,C', 'unboundColumnsRight="1"', 'S!$A$1:$C$3'])
    // (the other table is brought up to date all the same)
    src.parts!['xl/queryTables/queryTable1.xml'] = '<a>'.repeat(5000)
    src.names = ''
    const broken = await openBook(await book(src))
    expect(await (await unzip(await call(broken, 'save'))).text('xl/workbook.xml')).toContain('<definedName name="Q" localSheetId="1" hidden="1">T!$A$1:$C$3</definedName>')
  })

  test('a table whose columns do not say which fields they are stays the query’s', async () => {
    const src = spec()
    src.parts!['xl/tables/table1.xml'] = String(src.parts!['xl/tables/table1.xml']).replace(/ queryTableFieldId="\d"/g, '')
    const o = await openBook(await book(src))
    await op(o, { op: 'deleteCols', at: 2, n: 1 })
    const out = await unzip(await call(o, 'save'))
    expect(await out.text('xl/tables/table1.xml')).toContain('tableType="queryTable"')
    expect(out.has('xl/queryTables/queryTable1.xml')).toBe(true)
  })

  test('a table filled from XML; one of the sheet’s own cells gets no such names', async () => {
    const make = (type: string, column: (n: string) => string) =>
      open({
        sheets: [{ name: 'S', rows: rows([['A', 'B'], [1, 2]]), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
        types: override('xl/tables/table1.xml', `${CT}.table+xml`),
        parts: {
          'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]),
          'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Q" displayName="Q" ref="A1:B2"${type} totalsRowShown="0"><autoFilter ref="A1:B2"/><tableColumns count="2">${['A', 'B'].map((n, i) => `<tableColumn id="${i + 1}"${column(n)}</tableColumn>`).join('')}</tableColumns></table>`,
        },
      })
    const xml = await make(' tableType="xml"', (n) => ` uniqueName="${n}" name="${n}"><xmlColumnPr mapId="1" xpath="/R/${n}" xmlDataType="string"/>`)
    await op(xml, { op: 'insertCols', at: 1, n: 1 })
    expect((await columns(xml))[0]).toBe('1,A,A 3,3,Column3 2,B,B')
    await op(xml, { op: 'deleteCols', at: 2, n: 1 })
    await op(xml, { op: 'deleteCols', at: 0, n: 1 })
    expect((await columns(xml))[0]).toBe('3,-,Column3')
    expect(await (await saved(xml)).text('xl/tables/table1.xml')).not.toContain('tableType')
    const own = await make('', (n) => ` name="${n}">`)
    await op(own, { op: 'insertCols', at: 1, n: 1 })
    expect((await columns(own))[0]).toBe('1,-,A 3,-,Column3 2,-,B')
  })
})

describe('the source of a list (#1283)', () => {
  const make = () => open({ sheets: [{ name: 'S', rows: rows([['Pen'], ['Book']]) }, { name: 'Other', rows: '' }], names: '<definedName name="Stock">S!$A$1:$A$2</definedName><definedName name="Mine" localSheetId="1">S!$A$1</definedName>' })
  const give = (o: Opened, source: string) => op(o, { op: 'validate', range: range('C1'), rule: { source } })

  test('words that name no cells are refused', async () => {
    const o = await make()
    for (const source of ['Pen Book', 'Pen', 'Mine', 'Nowhere!A1:A2', 'Stock Pen', '1,2', '"a"&"b"', 'SUM(A1:A2)', '5']) await expect(give(o, source)).rejects.toThrow('range')
    await saved(o)
  })

  test('ranges, names and what gives a range are taken', async () => {
    const o = await make()
    for (const source of ['$A$1:$A$2', '=Other!$A$1:$A$9', 'stock', 'S!Stock', 'OFFSET($A$1,0,0,2,1)', 'INDIRECT("A1:A2")', '$A:$A', 'DROP($A$1:$A$2,1)', 'TAKE($A$1:$A$2,1)', 'Stock $A$1:$A$2', '$A$1:INDEX($A:$A,2)']) await give(o, source)
    await saved(o)
  })
})
