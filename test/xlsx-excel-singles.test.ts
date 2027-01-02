/** formulas whose results in Excel were measured (issues #1569 to #1707): each table says the formula and what Excel gives */
import { describe, expect, test } from 'bun:test'
import { evaluateDynamic, FormulaError, parseFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { numToText } from '../src/core/xlsx/formula/values'
import { book, openBook, rows } from './xlsx-builder'

const cells: Record<string, Value[][]> = {
  scores: [[9], [2], [7], [4], [5], [6], [3], [8], [1]],
  goods: [['Pen', 1, 10], ['Ruler', 2, 20], ['Lamp', 3, 30], [null, null, null]],
  dates: [[46037, 46068, 9, 4]],
}
const gives = (sheet: string, f: string): string => {
  const at = cells[sheet]
  const P: CellProvider = { value: (_s, r, c) => at[r]?.[c] ?? null, bounds: () => ({ rows: at.length, cols: at[0].length }), hasSheet: () => true }
  const show = (v: Value) => (v instanceof FormulaError ? v.code : typeof v === 'boolean' ? String(v).toUpperCase() : v === null ? '' : String(v))
  return evaluateDynamic(parseFormula(f), { provider: P, sheet: 'S', r: 40, c: 20 }).map((row) => row.map(show).join(' ')).join(', ')
}
/** `[formula, result]…`: numbers to nine digits */
const all = (sheet: string, table: [string, string | number][]) => {
  for (const [f, want] of table) {
    const got = gives(sheet, f)
    if (typeof want === 'number') expect([f, Math.abs(Number(got) - want) <= 1e-9 * Math.abs(want) ? want : got]).toEqual([f, want])
    else expect([f, got]).toEqual([f, want])
  }
}

test('AVERAGEA and its like leave TRUE, FALSE and text of an array out, AVERAGEA has text for 0 (#1569)', () => {
  const some = 'IF(A1:A9>4,A1:A9)'
  all('scores', [
    [`AVERAGEA(${some})`, 7], [`MINA(${some})`, 5], [`MAXA(${some})`, 9], [`STDEVA(${some})`, 1.5811388300841898], [`VARPA(${some})`, 2], [`VARA(${some})`, 2.5], [`STDEVPA(${some})`, Math.SQRT2],
    ['AVERAGEA({1,2,TRUE})', 1.5], ['MINA({5,"a"})', 5], ['MAXA({-5,"a"})', -5], ['AVERAGEA({1,2,"a"})', 1], [`AVERAGE(${some})`, 7], ['AVERAGEA(A1:A9)', 5],
    // given alone they count, as before
    ['AVERAGEA(1,TRUE,FALSE)', 2 / 3], ['MINA(5,TRUE)', 1],
  ])
})

test('a number that becomes text has its digits up to 1E+20, and small ones too (#1573)', () => {
  all('goods', [
    ['1234567890123456&""', '1234567890123456'], ['"Order "&4000123412341230', 'Order 4000123412341230'], ['1E+15&""', '1000000000000000'], ['1E+16&"x"', '10000000000000000x'],
    ['1E+19&""', '10000000000000000000'], ['1E+20&""', '1E+20'], ['-1234567890123450000&""', '-1234567890123450000'], ['0.0000000001&""', '0.0000000001'], ['123456789012345&""', '123456789012345'],
    ['LEN(1/3)', '17'], ['LEFT(1234567890123456,3)', '123'],
  ])
  // rows of the table Apache POI keeps of what Excel writes
  for (const [n, want] of [
    [1e20, '1E+20'], [123456789012345678, '123456789012346000'], [1.234e-7, '0.0000001234'], [-0.0000001, '-0.0000001'], [1.1e-15, '0.0000000000000011'], [1.23456789e-15, '1.23456789E-15'], [1e-100, '1E-100'], [1.2345678901234567e200, '1.2345678901235E+200'], [0.1 + 0.2, '0.3'],
  ] as const) expect([n, numToText(n)]).toEqual([n, want])
})

test('where one value is asked for, one of several gives the first of its cells (#1579, #1705)', () => {
  all('goods', [
    ['XLOOKUP({2;3},B1:B3,A1:C3)', 'Ruler, Lamp'], ['XLOOKUP(B2:B3,B1:B3,A1:B3)', 'Ruler, Lamp'], ['XLOOKUP(2,B1:B3,A1:C3)', 'Ruler 2 20'], ['INDEX(A1:B3,{1;3},0)', 'Pen, Lamp'], ['INDEX(A1:B3,2,0)', 'Ruler 2'],
  ])
})

test('arrays over several sheets are taken one after the other (#1587)', async () => {
  const month = (n: number) => rows([['Item', 'Boxes'], ['Pen', 1 * n], ['Ink', 2 * n]])
  const o = await openBook(await book({ sheets: [{ name: 'All', rows: '' }, ...[10, 1, 100].map((n, i) => ({ name: ['Jan', 'Feb', 'Mar'][i], rows: month(n) }))] }))
  const shown = async (f: string, h: number, w: number) => {
    await o.set(0, 'A1', f)
    const out: string[] = []
    for (let r = 0; r < h; r++) out.push((await Promise.all(Array.from({ length: w }, (_, c) => o.shown(0, r, c)))).join(' '))
    await o.set(0, 'A1', '')
    return out
  }
  expect(await shown('=VSTACK(Jan:Mar!A2:B3)', 7, 2)).toEqual(['Pen 10', 'Ink 20', 'Pen 1', 'Ink 2', 'Pen 100', 'Ink 200', ' '])
  expect(await shown('=HSTACK(Jan:Mar!B2:B3,"x")', 2, 4)).toEqual(['10 1 100 x', '20 2 200 #N/A'])
  expect(await shown('=TOCOL(Jan:Mar!B2:B3)', 6, 1)).toEqual(['10', '20', '1', '2', '100', '200'])
  expect(await shown('=TOROW(Jan:Feb!A2:B3,,TRUE)', 1, 8)).toEqual(['Pen Ink 10 20 Pen Ink 1 2'])
  expect(await shown('=SUM(VSTACK(Jan:Mar!B2:B3))', 1, 1)).toEqual(['333'])
  // (areas in parentheses are no such range)
  expect(await shown('=SUM(VSTACK((Jan!B2,Jan!B3)))', 1, 1)).toEqual(['#VALUE!'])
  // it follows a cell of a sheet in between
  await o.set(0, 'A1', '=SUM(VSTACK(Jan:Mar!B2:B3))')
  await o.set(2, 'B2', '5')
  expect(await o.shown(0, 0, 0)).toBe('337')
})

test('functions of the Analysis ToolPak work through a range of several cells and through an array, and take no TRUE (#1677)', () => {
  all('dates', [
    ...['MROUND(TRUE,2)', 'GCD(TRUE,4)', 'LCM(TRUE,4)', 'EDATE(A1,TRUE)', 'EDATE(A1,A1:B1=1)'].map((f): [string, string] => [f, f.includes(':') ? '#VALUE! #VALUE!' : '#VALUE!']),
    ['EDATE(A1:B1,1)', '46068 46096'], ['EOMONTH(A1:B1,0)', '46053 46081'], ['WEEKNUM(A1:B1)', '3 8'], ['QUOTIENT(C1:D1,2)', '4 2'], ['DEC2BIN(C1:D1)', '1001 100'], ['ISEVEN(C1:D1)', 'FALSE TRUE'], ['CONVERT(C1:D1,"m","km")', '0.009 0.004'],
    ['DATE(2026,1E300,1)', '#NUM!'], ['DATE(2026,1,-1E300)', '#NUM!'], ['SUMPRODUCT(EDATE(A1:B1,1))', 46068 + 46096], ['NETWORKDAYS(A1:B1,B1)', '22 0'], ['WORKDAY(A1:B1,1)', '46038 46069'], ['NETWORKDAYS.INTL(A1:B1,B1,1)', '22 0'], ['WORKDAY.INTL(A1:B1,1,{1;7})', '46038 46069, 46040 46069'], ['FVSCHEDULE(C1:D1,{1;1})', '36 16'], ['SERIESSUM(C1:D1,1,1,{1,1})', '90 20'],
    ['WEEKNUM(+A1:B1)', '3 8'], ['EDATE(A1,1)', 46068], ['EDATE(+A1:B1,1)', '46068 46096'], ['GCD(C1:D1)', 1], ['GCD(8,C1:D1)', 1], ['LCM(C1:D1)', 36], ['ISEVEN({1,2})', 'FALSE TRUE'], ['NETWORKDAYS(A1,B1,C1:D1)', 22], ['XNPV(0.1,C1:D1,A1:B1)', 12.96775135112028],
  ])
})

test('complex numbers with spaces round the sign, and at the limits (#1679)', () => {
  all('goods', [
    ['IMABS("3 + 4i")', 5], ['IMSUM("3 + 4i","1")', '4+4i'], ['IMREAL("3 + 4i")', 3], ['IMAGINARY("5 - 2i")', -2], ['IMSECH("1000")', '0'], ['IMCSCH("1000")', '0'], ['IMABS("3+4i")', 5], ['IMREAL("")', '#NUM!'], ['IMPRODUCT(A4,"5-3i")', '0'], ['IMREAL("3 4i")', '#NUM!'],
  ])
})

test('functions that count, at their limits and at the ends of what they take (#1682)', () => {
  all('goods', [
    ['COMBIN(1029,514)', 1.4298206864989042e308], ['COMBIN(1030,515)', '#NUM!'], ['COMBIN(52,5)', 2598960], ['PERMUT(0,0)', 1], ['LCM(A4,24)', 24], ['LCM(A4:A4,24,9)', 72], ['LCM(0,24)', '0'], ['GCD(A4,24)', 24],
    ['DECIMAL("0x1F",16)', 31], ['DECIMAL("1Fh",16)', 31], ['DECIMAL("1F",16)', 31], ['DECIMAL("0x1F",36)', 1527 + 33 * 36 ** 2 - 1476], ['BETA.INV(1,2,3)', '1'], ['BETA.INV(0,2,3)', '0'], ['BETA.INV(1.1,2,3)', '#NUM!'], ['NEGBINOM.DIST(2,3,0,FALSE)', '0'],
  ])
})

test('an odd root of a negative number (#1684)', () => {
  all('goods', [
    ['(-8)^(1/3)', -2], ['(-27)^(1/3)', -3], ['POWER(-8,1/3)', -2], ['(-32)^(1/5)', -2], ['8^(1/3)', 2], ['(-8)^(1/2)', '#NUM!'], ['(-8)^0.3', '#NUM!'], ['(-8)^(-1/3)', -0.5], ['(-2)^3', -8], ['(-2)^0.5', '#NUM!'],
  ])
})

describe('looking up', () => {
  test('across kinds of values, a long text, wildcards in a search by halves (#1699)', () => {
    all('goods', [
      ['XLOOKUP("a",{5;8;"b"},{10;20;30},"none",-1)', 20], ['XMATCH(5,{"x";"y";TRUE},1)', '1'], ['XLOOKUP("P*",A1:A3,C1:C3,"none",2,2)', '#VALUE!'], ['XMATCH("P*",A1:A3,2,-2)', '#VALUE!'], ['XLOOKUP("P*",A1:A3,C1:C3,"none",2)', 10],
      ['MATCH(REPT("a",256),A1:A3,0)', '#N/A'], ['MATCH(REPT("a",255),A1:A3,0)', '#N/A'], ['VLOOKUP(REPT("a",256),A1:C3,2,FALSE)', '#N/A'], ['MATCH(REPT("a",300),{"b","x"}&REPT("a",299),0)', '#N/A'],
      ['MATCH(REPT("a",300),REPT({"a","b","a"},{299,300,300}),0)', '3'],
    ])
  })

  test('INDIRECT in the other style, INDEX of an area that is not there (#1705)', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 'Pen', 10], [2, 'Ruler', 20], [3, 'Lamp', 30]]) }] }))
    for (const [f, want] of [
      ['SUM(INDIRECT("C3",FALSE))', '60'], ['ROWS(INDIRECT("C3",FALSE))', '1048576'], ['COLUMNS(INDIRECT("R3",FALSE))', '16384'], ['SUM(INDIRECT("R1C3:R2C3",FALSE))', '30'], ['INDIRECT(" B2")', '#REF!'], ['INDIRECT("B2")', 'Ruler'],
      ['INDEX(B1:C3,1,1,2)', '#REF!'], ['INDEX(B1:C3,1,1,1)', 'Pen'],
    ] as const) {
      await o.set(0, 'H9', '=' + f)
      expect([f, await o.shown(0, 8, 7)]).toEqual([f, want])
    }
  })

  test('LOOKUP reads on past a result range that is too short, and follows the cell it reads there (#1707)', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 10], [2, 20], [3, 30], [4, 40]]) }] }))
    await o.set(0, 'D1', '=LOOKUP(3,A1:A4,B1:B2)')
    expect(await o.shown(0, 0, 3)).toBe('30')
    await o.set(0, 'B3', '31')
    expect(await o.shown(0, 0, 3)).toBe('31')
    await o.set(0, 'B3', '=A4*2')
    expect(await o.shown(0, 0, 3)).toBe('8')
    await o.set(0, 'A4', '5')
    expect(await o.shown(0, 0, 3)).toBe('10')
  })

  test('LOOKUP of a list written in the formula follows the cell it reads past its results; many in each other are no work (#1707)', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 10], [2, 20], [3, 30], [4, 40]]) }] }))
    await o.set(0, 'D1', '=LOOKUP(3,{1;2;3},B1:B2)')
    let nested = 'B1:B2'
    for (let i = 0; i < 40; i++) nested = `LOOKUP(3,A1:A4,${nested})`
    await o.set(0, 'D2', `=${nested}`)
    expect(await o.shown(0, 0, 3)).toBe('30')
    await o.set(0, 'B3', '31')
    expect(await o.shown(0, 0, 3)).toBe('31')
  })
})

test('SUMIF and AVERAGEIF with a short range of sums follow the cells they add up past it', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 10], [2, 20], [3, 30], [4, 40]]) }], names: '<definedName name="Sums">S!$B$1:$B$2</definedName>' }))
  await o.set(0, 'D1', '=SUMIF(A1:A4,">2",B1:B2)')
  await o.set(0, 'D2', '=AVERAGEIF(A1:A4,">2",B1)*2')
  await o.set(0, 'D3', '=1+SUMIF(A1:A4,">2",Sums)')
  await o.set(0, 'D4', '=SUMIF(A1:A4,">2",B1:B4)')
  const shown = () => Promise.all([0, 1, 2, 3].map((r) => o.shown(0, r, 3)))
  expect(await shown()).toEqual(['70', '70', '71', '70'])
  await o.set(0, 'B3', '31')
  expect(await shown()).toEqual(['71', '71', '72', '71'])
})

test('capital and small letters are as many as there were (#1706)', () => {
  all('goods', [
    ['UPPER("Hauptstraße")', 'HAUPTSTRAßE'], ['LEN(UPPER("Hauptstraße"))', '11'], ['UPPER("ﬁn")', 'ﬁN'], ['LEN(LOWER("İ"))', '1'], ['PROPER("hauptstraße ßa")', 'Hauptstraße ßa'], ['UPPER("éàж𐐨")', 'ÉÀЖ𐐀'], ['LOWER("ÉÀЖ")', 'éàж'],
  ])
})

test('texts and first cells (#1707)', () => {
  all('goods', [
    ['SUBSTITUTE("aaaa","aa","b",2)', 'aba'], ['SUBSTITUTE("aaaa","aa","b")', 'bb'], ['SUBSTITUTE("abab","ab","x",2)', 'abx'], ['SUBSTITUTE("aaaa","aa","b",{3,1,4,2})', 'aab baa aaaa aba'], ['SEARCH("","")', '#VALUE!'], ['SEARCH("","a")', '1'], ['LEN(REPT("a",32767)&"b")', '32768'],
    ['BAHTTEXT(1000001)', 'หนึ่งล้านเอ็ดบาทถ้วน'], ['BAHTTEXT(1)', 'หนึ่งบาทถ้วน'], ['BAHTTEXT(11)', 'สิบเอ็ดบาทถ้วน'], ['T(A1:A3)', 'Pen'], ['DECIMAL(1/0,"a")', '#DIV/0!'], ['N(B1:B3)', '1'], ['N(A1:A3)', '0'],
  ])
})
