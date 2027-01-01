/** The math, text, date, lookup, information, aggregate and Google Sheets functions added for the function coverage. */
import { describe, expect, test } from 'bun:test'
import { colIndex, evaluate, evaluateArray, evaluateDynamic, evaluateFormula, evaluateRange, FormulaError, parseFormula, type CellProvider, type ErrorCode, type PivotInfo, type Value } from '../src/core/xlsx/formula'
import { getDate1904, getDayFirst, isoToSerial, setDate1904, setDayFirst } from '../src/core/xlsx/formula/dates'

type Sheets = Record<string, Record<string, Value>>

const addr = (a: string) => {
  const m = /^([A-Z]+)(\d+)$/.exec(a)!
  return { r: Number(m[2]) - 1, c: colIndex(m[1]) }
}

function makeProvider(sheets: Sheets, extra: Partial<CellProvider> = {}): CellProvider {
  const cells = new Map<string, Value>()
  const ext = new Map<string, { rows: number; cols: number }>()
  const key = (s: string, r: number, c: number) => `${s.toLowerCase()}!${r},${c}`
  for (const [name, data] of Object.entries(sheets)) {
    let rows = 0
    let cols = 0
    for (const [a, v] of Object.entries(data)) {
      const { r, c } = addr(a)
      cells.set(key(name, r, c), v)
      rows = Math.max(rows, r + 1)
      cols = Math.max(cols, c + 1)
    }
    ext.set(name.toLowerCase(), { rows, cols })
  }
  const provider: CellProvider = {
    value(sheet, r, c) {
      const s = sheet ?? 'Sheet1'
      const v = cells.get(key(s, r, c)) ?? null
      if (typeof v === 'string' && v.startsWith('=')) return evaluateFormula(v.slice(1), { provider, sheet: s, r, c })
      return v
    },
    bounds: (sheet) => ext.get((sheet ?? 'Sheet1').toLowerCase()) ?? { rows: 0, cols: 0 },
    hasSheet: (name) => ext.has(name.toLowerCase()),
    sheetNames: () => Object.keys(sheets),
    now: () => new Date(2024, 0, 15, 13, 30, 0),
    ...extra,
  }
  return provider
}

const E = (code: ErrorCode) => new FormulaError(code)
const DATA: Sheets = {
  Sheet1: {
    A1: 'Name', B1: 'Dept', C1: 'Salary',
    A2: 'Ann', B2: 'Ops', C2: 120,
    A3: 'Bob', B3: 'Dev', C3: 200,
    A4: 'Cid', B4: 'Ops', C4: 80,
    A5: 'Dee', B5: 'Dev', C5: 150,
    E1: 3, E2: 1, E3: E('#DIV/0!'), E4: 2,
  },
  Sheet2: { A1: 10 },
  Sheet3: { A1: 20 },
}
const P = makeProvider(DATA)
const ev = (f: string, r = 9, c = 9, p: CellProvider = P) => evaluateFormula(f, { provider: p, sheet: 'Sheet1', r, c })
const arr = (f: string, p: CellProvider = P) => evaluateDynamic(parseFormula(f), { provider: p, sheet: 'Sheet1', r: 9, c: 9 })
const near = (f: string, x: number, digits = 6) => expect(ev(f) as number).toBeCloseTo(x, digits)

describe('math', () => {
  test('trigonometry', () => {
    near('SIN(PI()/2)', 1)
    near('COS(0)', 1)
    near('TAN(PI()/4)', 1)
    near('ASIN(1)', Math.PI / 2)
    expect(ev('ACOS(2)')).toEqual(E('#NUM!'))
    near('ATAN2(1,1)', Math.PI / 4)
    expect(ev('ATAN2(0,0)')).toEqual(E('#DIV/0!'))
    near('ACOT(2)', 0.463647609)
    expect(ev('COT(0)')).toEqual(E('#DIV/0!'))
    near('SINH(1)', 1.175201194)
    near('ACOSH(1)', 0)
    expect(ev('ATANH(1)')).toEqual(E('#NUM!'))
    near('ACOTH(6)', 0.168236118)
    near('SEC(45)', 1.90359, 4)
    near('CSC(15)', 1.53778, 4)
    near('COTH(2)', 1.03731, 4)
    near('CSCH(1.5)', 0.46964, 4)
    near('DEGREES(PI())', 180)
    near('RADIANS(270)', 4.712389)
    near('SQRTPI(1)', 1.772454)
    expect(ev('SQRTPI(-1)')).toEqual(E('#NUM!'))
    expect(ev('SIN(1E9)')).toEqual(E('#NUM!'))
  })

  test('rounding and counting', () => {
    expect(ev('MROUND(10,3)')).toBe(9)
    expect(ev('MROUND(-10,-3)')).toBe(-9)
    near('MROUND(1.3,0.2)', 1.4)
    expect(ev('MROUND(5,-2)')).toEqual(E('#NUM!'))
    expect(ev('QUOTIENT(5,2)')).toBe(2)
    expect(ev('QUOTIENT(-10,3)')).toBe(-3)
    expect(ev('QUOTIENT(1,0)')).toEqual(E('#DIV/0!'))
    expect(ev('CEILING.PRECISE(4.3)')).toBe(5)
    expect(ev('CEILING.PRECISE(-4.3)')).toBe(-4)
    expect(ev('CEILING.PRECISE(4.3,2)')).toBe(6)
    expect(ev('CEILING.PRECISE(-4.3,-2)')).toBe(-4)
    expect(ev('ISO.CEILING(4.3)')).toBe(5)
    expect(ev('FLOOR.PRECISE(-3.2,-1)')).toBe(-4)
    expect(ev('FLOOR.PRECISE(3.2)')).toBe(3)
    expect(ev('COMBIN(8,2)')).toBe(28)
    expect(ev('COMBINA(4,3)')).toBe(20)
    expect(ev('COMBINA(10,3)')).toBe(220)
    expect(ev('FACTDOUBLE(6)')).toBe(48)
    expect(ev('FACTDOUBLE(7)')).toBe(105)
    expect(ev('MULTINOMIAL(2,3,4)')).toBe(1260)
  })

  test('numerals and bases', () => {
    expect(ev('ROMAN(499,0)')).toBe('CDXCIX')
    expect(ev('ROMAN(499,1)')).toBe('LDVLIV')
    expect(ev('ROMAN(499,2)')).toBe('XDIX')
    expect(ev('ROMAN(499,3)')).toBe('VDIV')
    expect(ev('ROMAN(499,4)')).toBe('ID')
    expect(ev('ROMAN(2024)')).toBe('MMXXIV')
    expect(ev('ROMAN(4000)')).toEqual(E('#VALUE!'))
    expect(ev('ARABIC("LVII")')).toBe(57)
    expect(ev('ARABIC("mcmxii")')).toBe(1912)
    expect(ev('ARABIC("-IV")')).toBe(-4)
    expect(ev('ARABIC("AB")')).toEqual(E('#VALUE!'))
    expect(ev('BASE(7,2)')).toBe('111')
    expect(ev('BASE(100,16)')).toBe('64')
    expect(ev('BASE(15,2,10)')).toBe('0000001111')
    expect(ev('DECIMAL("FF",16)')).toBe(255)
    expect(ev('DECIMAL(111,2)')).toBe(7)
    expect(ev('DECIMAL("zap",36)')).toBe(45745)
    expect(ev('DECIMAL("12",2)')).toEqual(E('#NUM!'))
  })

  test('sums', () => {
    expect(ev('SUMSQ(3,4)')).toBe(25)
    expect(ev('SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})')).toBe(-55)
    expect(ev('SUMX2PY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})')).toBe(521)
    expect(ev('SUMXMY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})')).toBe(79)
    expect(ev('SUMXMY2({1,2},{1,2,3})')).toEqual(E('#N/A'))
    // numbers in both that never meet are a sum of nothing; no number at all in one of them is none
    expect(ev('SUMXMY2({"a",1},{1,"b"})')).toBe(0)
    expect(ev('SUMXMY2({"a","b"},{1,2})')).toEqual(E('#DIV/0!'))
    expect(ev('SUMX2PY2({1,2},{"a","b"})')).toEqual(E('#DIV/0!'))
    expect(ev('SUMX2MY2({1,#DIV/0!},{#N/A,1})')).toEqual(E('#DIV/0!'))
    near('SERIESSUM(PI()/4,0,2,{1,-0.5,0.041666667,-0.001388889})', 0.707103, 5)
    near('PERCENTOF(C2:C3,C2:C5)', 320 / 550)
    expect(ev('COUNTUNIQUE(1,1,2,"a","b","a")')).toBe(4)
  })

  test('SUBTOTAL and AGGREGATE', () => {
    expect(ev('SUBTOTAL(9,C2:C5)')).toBe(550)
    expect(ev('SUBTOTAL(109,C2:C5)')).toBe(550)
    expect(ev('SUBTOTAL(1,C2:C5)')).toBe(137.5)
    expect(ev('SUBTOTAL(3,A1:A5)')).toBe(5)
    expect(ev('SUBTOTAL(2,A1:C5)')).toBe(4)
    expect(ev('SUBTOTAL(4,C2:C5)')).toBe(200)
    expect(ev('SUBTOTAL(12,C2:C5)')).toEqual(E('#VALUE!'))
    expect(ev('SUBTOTAL(9,E1:E4)')).toEqual(E('#DIV/0!'))
    expect(ev('AGGREGATE(9,6,E1:E4)')).toBe(6)
    expect(ev('AGGREGATE(4,6,E1:E4)')).toBe(3)
    expect(ev('AGGREGATE(14,6,E1:E4,2)')).toBe(2)
    expect(ev('AGGREGATE(15,6,E1:E4,1)')).toBe(1)
    expect(ev('AGGREGATE(12,6,E1:E4)')).toBe(2)
    expect(ev('AGGREGATE(9,4,E1:E4)')).toEqual(E('#DIV/0!'))
    // a count leaves the errors out, as COUNT does (E1:E4 holds 3, 1, #DIV/0! and 2)
    expect(ev('SUBTOTAL(2,E1:E4)')).toBe(3)
    expect(ev('SUBTOTAL(102,E1:E4)')).toBe(3)
    expect(ev('AGGREGATE(2,4,E1:E4)')).toBe(3)
    expect(ev('SUBTOTAL(3,E1:E4)')).toBe(4)
    near('AGGREGATE(16,6,E1:E4,0.5)', 2)
    // hidden rows are left out by 101-111 and by the options that say so
    const hidden = makeProvider(DATA, { rowHidden: (_s, r, filtered) => r === 2 && !filtered })
    expect(ev('SUBTOTAL(9,C2:C5)', 9, 9, hidden)).toBe(550)
    expect(ev('SUBTOTAL(109,C2:C5)', 9, 9, hidden)).toBe(350)
    expect(ev('AGGREGATE(9,5,C2:C5)', 9, 9, hidden)).toBe(350)
    // the rows a filter hides are left out by both
    const filtered = makeProvider(DATA, { rowHidden: (_s, r) => r === 2 })
    expect(ev('SUBTOTAL(9,C2:C5)', 9, 9, filtered)).toBe(350)
    // a subtotal does not count the subtotals among its cells
    const nested = makeProvider(DATA, { isSubtotal: (_s, r, c) => r === 3 && c === 2 })
    expect(ev('SUBTOTAL(9,C2:C5)', 9, 9, nested)).toBe(470)
  })
})

describe('text', () => {
  test('characters and numbers as text', () => {
    expect(ev('UNICHAR(66)')).toBe('B')
    expect(ev('UNICHAR(128512)')).toBe('😀')
    expect(ev('UNICHAR(0)')).toEqual(E('#VALUE!'))
    expect(ev('UNICODE("B")')).toBe(66)
    expect(ev('UNICODE("😀")')).toBe(128512)
    expect(ev('CLEAN(CHAR(9)&"x"&CHAR(10))')).toBe('x')
    expect(ev('FIXED(1234.567,1)')).toBe('1,234.6')
    expect(ev('FIXED(1234.567,-1)')).toBe('1,230')
    expect(ev('FIXED(-1234.567,-1,TRUE)')).toBe('-1230')
    expect(ev('FIXED(44.332)')).toBe('44.33')
    expect(ev('DOLLAR(1234.567,2)')).toBe('$1,234.57')
    expect(ev('DOLLAR(-1234.567,-2)')).toBe('($1,200)')
    expect(ev('DOLLAR(-0.123,4)')).toBe('($0.1230)')
    expect(ev('DOLLAR(99.888)')).toBe('$99.89')
    near('NUMBERVALUE("2.500,27",",",".")', 2500.27)
    near('NUMBERVALUE("1.234,5",",")', 1234.5)
    expect(ev('NUMBERVALUE("1.234.567",",")')).toBe(1234567)
    expect(ev('NUMBERVALUE("$5")')).toBe(5)
    expect(ev('NUMBERVALUE("(5)")')).toBe(-5)
    expect(ev('NUMBERVALUE("($5)")')).toBe(-5)
    expect(ev('NUMBERVALUE("-$5")')).toBe(-5)
    expect(ev('NUMBERVALUE("(-5)")')).toEqual(E('#VALUE!'))
    expect(ev('NUMBERVALUE("1,5",",",",")')).toEqual(E('#VALUE!'))
    near('NUMBERVALUE("3.5%")', 0.035)
    expect(ev('NUMBERVALUE("")')).toBe(0)
    expect(ev('NUMBERVALUE("1,2,3.4.5")')).toEqual(E('#VALUE!'))
    expect(ev('VALUETOTEXT("a",1)')).toBe('"a"')
    expect(ev('VALUETOTEXT(12)')).toBe('12')
    expect(ev('ARRAYTOTEXT({1,2;"a",TRUE},1)')).toBe('{1,2;"a",TRUE}')
    expect(ev('ARRAYTOTEXT({1,2;"a",TRUE})')).toBe('1, 2, a, TRUE')
    expect(ev('ENCODEURL("a b&c/é")')).toBe('a%20b%26c%2F%C3%A9')
    expect(ev('LENB("abc")')).toBe(3)
    expect(ev('LEFTB("abcdef",2)')).toBe('ab')
    expect(ev('ASC("ＡＢＣ１")')).toBe('ABC1')
    expect(ev('DBCS("ABC")')).toBe('ＡＢＣ')
    expect(ev('JIS("ｶﾞ")')).toBe('ガ')
    expect(ev('ASC("ガ")')).toBe('ｶﾞ')
  })

  test('BAHTTEXT', () => {
    expect(ev('BAHTTEXT(1234)')).toBe('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน')
    expect(ev('BAHTTEXT(21.5)')).toBe('ยี่สิบเอ็ดบาทห้าสิบสตางค์')
    expect(ev('BAHTTEXT(0)')).toBe('ศูนย์บาทถ้วน')
    expect(ev('BAHTTEXT(11)')).toBe('สิบเอ็ดบาทถ้วน')
    expect(ev('BAHTTEXT(-0.25)')).toBe('ลบยี่สิบห้าสตางค์')
  })

  test('regular expressions', () => {
    expect(ev('REGEXTEST("abc123","\\d+")')).toBe(true)
    expect(ev('REGEXTEST("abc","\\d+")')).toBe(false)
    expect(ev('REGEXTEST("ABC","abc")')).toBe(false)
    expect(ev('REGEXTEST("ABC","abc",1)')).toBe(true)
    expect(ev('REGEXMATCH("abc123","[a-c]+\\d")')).toBe(true)
    expect(ev('REGEXEXTRACT("abc123def45","\\d+")')).toBe('123')
    expect(ev('REGEXEXTRACT("abc","\\d+")')).toEqual(E('#N/A'))
    // every match, along a row (#1402)
    expect(arr('REGEXEXTRACT("abc123def45","\\d+",1)')).toEqual([['123', '45']])
    expect(arr('REGEXEXTRACT("abc123","\\d+",1)')).toEqual([['123']])
    expect(arr('REGEXEXTRACT("a1b2c3","([a-z])(\\d)",1)')).toEqual([['a1', 'b2', 'c3']])
    expect(arr('REGEXEXTRACT("Ab aB","ab",1,1)')).toEqual([['Ab', 'aB']])
    expect(arr('TRANSPOSE(REGEXEXTRACT("a1b2","\\d",1))')).toEqual([['1'], ['2']])
    expect(ev('COLUMNS(REGEXEXTRACT("a1b2c3","\\d",1))')).toBe(3)
    expect(arr('REGEXEXTRACT("abc","\\d+",1)')).toEqual([[E('#N/A')]])
    expect(arr('REGEXEXTRACT("2024-01-15","(\\d+)-(\\d+)-(\\d+)",2)')).toEqual([['2024', '01', '15']])
    expect(ev('REGEXREPLACE("a1b22","\\d+","#")')).toBe('a#b#')
    expect(ev('REGEXREPLACE("a1b22","\\d+","#",2)')).toBe('a1b#')
    expect(ev('REGEXREPLACE("a1b22","\\d+","#",-2)')).toBe('a#b22')
    expect(ev('REGEXREPLACE("john smith","(\\w+) (\\w+)","$2 $1")')).toBe('smith john')
    expect(ev('REGEXTEST("a","(")')).toEqual(E('#VALUE!'))
  })

  test('the options a pattern begins with (#1404)', () => {
    const lines = '"one"&CHAR(10)&"Two"&CHAR(10)&"three"'
    expect(ev('REGEXMATCH("Main Street","(?i)main")')).toBe(true)
    expect(ev('REGEXMATCH("Main Street","main")')).toBe(false)
    expect(ev('REGEXTEST("Main Street","(?i)main")')).toBe(true)
    expect(ev('REGEXEXTRACT("Main Street","(?i)[a-n]+")')).toBe('Main')
    expect(ev('REGEXREPLACE("Main street, main STREET","(?i)street","St.")')).toBe('Main St., main St.')
    expect(ev('REGEXREPLACE("Main street, main STREET","(?i)street","St.",2)')).toBe('Main street, main St.')
    // letters outside ASCII, a pattern read without the Unicode classes, and one that is options only
    expect(ev('REGEXMATCH("STRAẞE ÉTÉ","(?i)été")')).toBe(true)
    expect(ev('REGEXMATCH("MAIN-1","(?i)main\\-1")')).toBe(true)
    expect(ev('REGEXEXTRACT("abc","(?i)")')).toBe('')
    // every part of an alternation
    expect(ev('REGEXEXTRACT("x BIRD","(?i)cat|bird")')).toBe('BIRD')
    // `.` over a line break; `^` and `$` at every line
    expect(ev(`REGEXTEST(${lines},"one.Two")`)).toBe(false)
    expect(ev(`REGEXTEST(${lines},"(?s)one.Two")`)).toBe(true)
    expect(ev(`REGEXTEST(${lines},"^Two$")`)).toBe(false)
    expect(ev(`REGEXTEST(${lines},"(?m)^Two$")`)).toBe(true)
    expect(ev(`REGEXREPLACE(${lines},"(?m)^t","T",2)`)).toBe('one\nTwo\nthree')
    expect(ev(`REGEXREPLACE(${lines},"(?mi)^t","T",2)`)).toBe('one\nTwo\nThree')
    // several together, one after another, and off: the pattern has the last word over the argument
    expect(ev(`REGEXTEST(${lines},"(?is)ONE.two")`)).toBe(true)
    expect(ev(`REGEXTEST(${lines},"(?i)(?m)^two$")`)).toBe(true)
    expect(ev('REGEXTEST("ABC","(?-i)abc",1)')).toBe(false)
    expect(ev('REGEXTEST("ABC","(?i)(?-i)abc")')).toBe(false)
    expect(ev('REGEXTEST("ABC","(?s-i)abc",1)')).toBe(false)
    expect(ev('REGEXTEST("ABC","(?i)abc",0)')).toBe(true)
    // white space left out, options that say nothing, options further on, and what only looks like them
    for (const [p, is] of [['(?x) a # b', true], ['(?ix)A', true], ['(?)a', true], ['(?-)a', true], ['a(?i)B', true], ['A(?i)b', false], [' (?i)a', false], ['(?z)a', E('#VALUE!')]] as const) expect([p, ev(`REGEXTEST("ab","${p}")`)]).toEqual([p, is])
    expect(ev('REGEXTEST("(?i)a","\\(\\?i\\)a")')).toBe(true)
    expect(ev('REGEXTEST("ac","(?:i)?ac")')).toBe(true)
  })

  test('TEXTBEFORE, TEXTAFTER, TEXTSPLIT, SPLIT, JOIN', () => {
    const t = '"Red riding hood\'s, red hood"'
    expect(ev(`TEXTBEFORE(${t},"hood")`)).toBe('Red riding ')
    expect(ev(`TEXTBEFORE(${t},"hood",2)`)).toBe("Red riding hood's, red ")
    expect(ev(`TEXTBEFORE(${t},"hood",-1)`)).toBe("Red riding hood's, red ")
    expect(ev(`TEXTAFTER(${t},"hood")`)).toBe("'s, red hood")
    expect(ev(`TEXTAFTER(${t},"hood",-1)`)).toBe('')
    expect(ev(`TEXTAFTER(${t},"basket")`)).toEqual(E('#N/A'))
    expect(ev(`TEXTAFTER(${t},"basket",,,,"none")`)).toBe('none')
    expect(ev(`TEXTBEFORE(${t},"RED",1,1)`)).toBe('')
    expect(ev(`TEXTBEFORE(${t},"RED")`)).toEqual(E('#N/A'))
    expect(ev(`TEXTBEFORE(${t},"x",1,0,1)`)).toBe("Red riding hood's, red hood")
    expect(ev(`TEXTAFTER(${t},{"zzz",", "})`)).toBe('red hood')
    expect(ev(`TEXTAFTER(${t},"hood",0)`)).toEqual(E('#VALUE!'))
    expect(arr('TEXTSPLIT("Dakota Lennon Sanchez"," ")')).toEqual([['Dakota', 'Lennon', 'Sanchez']])
    expect(arr('TEXTSPLIT("1,2;3,4",",",";")')).toEqual([
      ['1', '2'],
      ['3', '4'],
    ])
    expect(arr('TEXTSPLIT("a,,b;c",",",";",TRUE)')).toEqual([
      ['a', 'b'],
      ['c', E('#N/A')],
    ])
    expect(arr('TEXTSPLIT("a-b_c",{"-","_"})')).toEqual([['a', 'b', 'c']])
    expect(arr('SPLIT("1,2,,x",",")')).toEqual([[1, 2, 'x']])
    expect(arr('SPLIT("a, b",", ",FALSE)')).toEqual([['a', 'b']])
    expect(ev('JOIN("-",{1,2,3},"a")')).toBe('1-2-3-a')
  })
})

describe('dates', () => {
  test('text to dates, weeks, fractions of a year', () => {
    expect(ev('DATEVALUE("8/22/2011")')).toBe(40777)
    expect(ev('DATEVALUE("22-AUG-2011")')).toBe(40777)
    expect(ev('DATEVALUE("2011/02/23 10:30")')).toBe(40597)
    expect(ev('DATEVALUE("nope")')).toEqual(E('#VALUE!'))
    // without a year: of this one (the provider's clock says 2024)
    expect(ev('DATEVALUE("5-JUL")')).toBe(45478)
    expect(ev('DATEVALUE("7/5")')).toBe(45478)
    near('TIMEVALUE("2:24 AM")', 0.1)
    near('TIMEVALUE("22-Aug-2011 6:35 AM")', 0.2743055556)
    expect(ev('DAYS360(DATE(2011,1,30),DATE(2011,2,1))')).toBe(1)
    expect(ev('DAYS360(DATE(2011,1,1),DATE(2011,12,31))')).toBe(360)
    expect(ev('DAYS360(DATE(2011,1,1),DATE(2011,2,1))')).toBe(30)
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))', 0.58055556)
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)', 0.57650273)
    near('YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3)', 0.57808219)
    expect(ev('YEARFRAC(1,2,9)')).toEqual(E('#NUM!'))
    expect(ev('ISOWEEKNUM(DATE(2012,3,9))')).toBe(10)
    expect(ev('ISOWEEKNUM(DATE(2021,1,1))')).toBe(53)
    expect(ev('WEEKNUM(DATE(2012,3,9))')).toBe(10)
    expect(ev('WEEKNUM(DATE(2012,3,9),2)')).toBe(11)
    expect(ev('WEEKNUM(DATE(2021,1,1),21)')).toBe(53)
    expect(ev('WEEKNUM(DATE(2012,3,9),5)')).toEqual(E('#NUM!'))
    near('EPOCHTODATE(1655906568)', 25569 + 1655906568 / 86400)
    near('EPOCHTODATE(1655906568000,2)', 25569 + 1655906568 / 86400)
  })

  test('working days', () => {
    expect(ev('WORKDAY(DATE(2008,10,1),151)')).toBe(39933)
    expect(ev('WORKDAY(DATE(2008,10,1),151,{39778,39786,39834})')).toBe(39938)
    expect(ev('WORKDAY(DATE(2024,1,15),-1)')).toBe(45303)
    expect(ev('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))')).toBe(22)
    expect(ev('NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))')).toBe(-21)
    expect(ev('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{"2006/1/2","2006/1/16"})')).toBe(22)
    expect(ev('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001",{"2006/1/2","2006/1/16"})')).toBe(20)
    expect(ev('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{38719,38733})')).toBe(22)
    expect(ev('NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,31),{"2006/1/2","nope"})')).toEqual(E('#VALUE!'))
    expect(ev('NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,31),"2006/1/2")')).toBe(21)
    expect(ev('NETWORKDAYS.INTL(1,10,"1111111")')).toBe(0)
    expect(ev('NETWORKDAYS.INTL(10,1,"1111111",{2,3})')).toBe(0)
    expect(ev('WORKDAY.INTL(1,10,"1111111")')).toEqual(E('#VALUE!'))
    expect(ev('TEXT(5,"")')).toBe('')
    expect(ev('TEXT("5","")')).toBe('')
    expect(ev('TEXT("abc","")')).toBe('abc')
    expect(ev('WORKDAY.INTL(DATE(2012,1,1),30,0)')).toEqual(E('#NUM!'))
    expect(ev('WORKDAY.INTL(DATE(2012,1,1),90,11)')).toBe(41013)
    expect(ev('WORKDAY.INTL(DATE(2012,1,1),30,17)')).toBe(40944)
    expect(ev('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),,"2006/1/2")')).toBe(21)
    expect(ev('WORKDAY.INTL(DATE(2008,10,1),151,,{39778,39786,39834})')).toBe(39938)
  })
})

describe('lookup and information', () => {
  test('ADDRESS, XMATCH, AREAS, TYPE, ISREF, SHEET, SHEETS, CELL', () => {
    expect(ev('ADDRESS(2,3)')).toBe('$C$2')
    expect(ev('ADDRESS(2,3,2)')).toBe('C$2')
    expect(ev('ADDRESS(2,3,2,FALSE)')).toBe('R2C[3]')
    expect(ev('ADDRESS(2,3,1,FALSE,"[Book1]Sheet1")')).toBe("'[Book1]Sheet1'!R2C3")
    expect(ev('ADDRESS(2,3,1,FALSE,"EXCEL SHEET")')).toBe("'EXCEL SHEET'!R2C3")
    expect(ev('ADDRESS(0,3)')).toEqual(E('#VALUE!'))
    expect(ev('XMATCH("Cid",A1:A5)')).toBe(4)
    expect(ev('XMATCH("c*",A1:A5,2)')).toBe(4)
    expect(ev('XMATCH(130,C2:C5,-1)')).toBe(1)
    expect(ev('XMATCH(130,C2:C5,1)')).toBe(4)
    expect(ev('XMATCH("Ops",B1:B5,0,-1)')).toBe(4)
    expect(ev('XMATCH("zzz",A1:A5)')).toEqual(E('#N/A'))
    expect(ev('AREAS((A1:B2,C3))')).toBe(2)
    expect(ev('AREAS(A1:B2)')).toBe(1)
    expect(ev('TYPE(1)')).toBe(1)
    expect(ev('TYPE("a")')).toBe(2)
    expect(ev('TYPE(TRUE)')).toBe(4)
    expect(ev('TYPE(NA())')).toBe(16)
    expect(ev('TYPE({1,2})')).toBe(64)
    expect(ev('TYPE(A1:B2)')).toBe(64)
    expect(ev('ISREF(A1)')).toBe(true)
    expect(ev('ISREF("A1")')).toBe(false)
    expect(ev('SHEET()')).toBe(1)
    expect(ev('SHEET(Sheet3!A1)')).toBe(3)
    expect(ev('SHEET("Sheet2")')).toBe(2)
    expect(ev('SHEET("Nope")')).toEqual(E('#N/A'))
    expect(ev('SHEETS()')).toBe(3)
    expect(ev('SHEETS(Sheet1:Sheet3!A1)')).toBe(3)
    expect(ev('CELL("address",C5)')).toBe('$C$5')
    expect(ev('CELL("address",Sheet2!C5)')).toBe('Sheet2!$C$5')
    expect(ev('CELL("row",A20)')).toBe(20)
    expect(ev('CELL("col",C1)')).toBe(3)
    expect(ev('CELL("contents",C2)')).toBe(120)
    expect(ev('CELL("type",A1)')).toBe('l')
    expect(ev('CELL("type",C2)')).toBe('v')
    expect(ev('CELL("type",Z99)')).toBe('b')
    expect(ev('CELL("nope",A1)')).toEqual(E('#VALUE!'))
    const fmt = makeProvider(DATA, { cellInfo: () => ({ format: '#,##0.00;[Red](#,##0.00)' }) })
    expect(ev('CELL("format",C2)', 9, 9, fmt)).toBe(',2-')
    expect(ev('CELL("format",C2)')).toBe('G')
  })

  test('formulas of cells, 3-D references, names, tables', () => {
    const p = makeProvider(DATA, {
      formula: (_s, r, c) => (r === 0 && c === 4 ? '_xlfn.XLOOKUP(1,A:A,B:B)' : undefined),
      name: (name) => (name.toLowerCase() === 'pay' ? parseFormula('Sheet1!$C$2:$C$5') : name.toLowerCase() === 'double' ? parseFormula('LAMBDA(x,x*2)') : undefined),
      table: (name, _s, r, c) =>
        name === undefined ? (r >= 0 && r <= 4 && c <= 2 ? TABLE : undefined) : name.toLowerCase() === 'staff' ? TABLE : undefined,
    })
    expect(ev('ISFORMULA(E1)', 9, 9, p)).toBe(true)
    expect(ev('ISFORMULA(E2)', 9, 9, p)).toBe(false)
    expect(ev('FORMULATEXT(E1)', 9, 9, p)).toBe('=XLOOKUP(1,A:A,B:B)')
    expect(ev('FORMULATEXT(E2)', 9, 9, p)).toEqual(E('#N/A'))
    expect(ev('SUM(Sheet2:Sheet3!A1)', 9, 9, p)).toBe(30)
    expect(ev("SUM('Sheet1:Sheet3'!A1)", 9, 9, p)).toBe(30)
    expect(ev('SUM(Sheet2:Nope!A1)', 9, 9, p)).toEqual(E('#REF!'))
    expect(ev('SUM(Pay)', 9, 9, p)).toBe(550)
    expect(ev('MAX(pay)*2', 9, 9, p)).toBe(400)
    expect(ev('Double(21)', 9, 9, p)).toBe(42)
    expect(ev('Unknown+1', 9, 9, p)).toEqual(E('#NAME?'))
    expect(ev('SUM(Staff[Salary])', 9, 9, p)).toBe(550)
    expect(ev('ROWS(Staff[#All])', 9, 9, p)).toBe(5)
    expect(ev('Staff[[#Headers],[Dept]]', 9, 9, p)).toBe('Dept')
    expect(ev('COUNTA(Staff[[Name]:[Dept]])', 9, 9, p)).toBe(8)
    expect(ev('Staff[@Salary]*2', 2, 9, p)).toBe(400)
    expect(ev('[@Salary]*2', 3, 2, p)).toBe(160)
    expect(ev('Staff[@Salary]', 9, 9, p)).toEqual(E('#VALUE!'))
    expect(ev('SUM(Staff[Nope])', 9, 9, p)).toEqual(E('#REF!'))
    expect(ev('COUNTA(Staff)', 9, 9, p)).toBe(12)
    expect(ev('Staff[[#Totals],[Salary]]', 9, 9, p)).toEqual(E('#REF!'))
  })

  test('a space between two references is the cells both have', () => {
    const p = makeProvider(DATA, { name: (name) => ({ ops: parseFormula('Sheet1!$A$2:$C$2'), pay: parseFormula('Sheet1!$C$1:$C$5') })[name.toLowerCase()] })
    expect(ev('SUM(A1:C3 C2:C9)')).toBe(320)
    expect(ev('A2:C2 C1:C5')).toBe(120)
    expect(ev('SUM(A2:C4 B3:C9 C1:C3)')).toBe(200)
    expect(ev('A1:A3 C1:C3')).toEqual(E('#NULL!'))
    expect(ev('ROWS(A1:C5 (B2:B9))')).toBe(4)
    expect(ev('AREAS(B2:D4 B2)')).toBe(1)
    expect(ev('Ops Pay', 9, 9, p)).toBe(120)
    expect(ev('SUM( A1:C3 , C4 )')).toBe(400)
    expect(ev('A1:A3 Sheet2!A1:A3')).toEqual(E('#VALUE!'))
    expect(() => parseFormula('1 2')).toThrow()
    expect(() => parseFormula('A1 2')).toThrow()
  })

  test('GETPIVOTDATA', () => {
    // a pivot table at G1: rows by Dept, columns by Year, the sum of Salary
    const cells: Sheets = {
      Sheet1: {
        G1: 'Sum of Salary', H1: 'Year',
        G2: 'Dept', H2: 2023, I2: 2024, J2: 'Grand Total',
        G3: 'Dev', H3: 100, I3: 250, J3: 350,
        G4: 'Ops', H4: 60, I4: 140, J4: 200,
        G5: 'Grand Total', H5: 160, I5: 390, J5: 550,
      },
    }
    const pivot: PivotInfo = {
      sheet: 'Sheet1', r0: 0, c0: 6, r1: 4, c1: 9, firstDataRow: 2, firstDataCol: 1,
      rowFields: ['Dept'], colFields: ['Year'], rowCols: [0], dataFields: [{ name: 'Sum of Salary', field: 'Salary' }],
      rows: [{ type: 'data', data: 0, items: ['Dev'] }, { type: 'data', data: 0, items: ['Ops'] }, { type: 'grand', data: 0, items: [] }],
      cols: [{ type: 'data', data: 0, items: [2023] }, { type: 'data', data: 0, items: [2024] }, { type: 'grand', data: 0, items: [] }],
    }
    const p = makeProvider(cells, { pivot: (_s, r, c) => (r <= 4 && c >= 6 && c <= 9 ? pivot : undefined) })
    expect(ev('GETPIVOTDATA("Salary",G1)', 9, 0, p)).toBe(550)
    expect(ev('GETPIVOTDATA("Sum of Salary",G1,"Dept","Ops")', 9, 0, p)).toBe(200)
    expect(ev('GETPIVOTDATA("Salary",G1,"dept","dev","Year",2024)', 9, 0, p)).toBe(250)
    expect(ev('GETPIVOTDATA("Salary",G1,"Year",2023)', 9, 0, p)).toBe(160)
    expect(ev('GETPIVOTDATA("Salary",G1,"Dept","HR")', 9, 0, p)).toEqual(E('#REF!'))
    expect(ev('GETPIVOTDATA("Bonus",G1)', 9, 0, p)).toEqual(E('#REF!'))
    expect(ev('GETPIVOTDATA("Salary",A1)', 9, 0, p)).toEqual(E('#REF!'))
  })

  test('ISURL, ISEMAIL and ISDATE of common addresses and dates (#1687)', () => {
    // the report, and the schemes Google's help page of ISURL names
    const urls = ['http://localhost', 'mailto:a@b.co', 'https://a.b/c?d=e#f', 'http://localhost:3000/x', 'https://a-b', 'http://127.0.0.1:8080', 'ftp://files/x.zip', 'gopher://a.org', 'telnet://a.org:23', 'news:comp.lang', 'aim:goim', 'MAILTO:a@b.co?subject=Hi']
    for (const u of [...urls, 'www.google.com', 'google.com', 'www.abc.xyz', 'a.co:80?x#y']) expect([u, ev(`ISURL("${u}")`)]).toEqual([u, true])
    for (const u of ['localhost', 'a.b', 'a.b/c', 'http://', 'http:// a.b', 'http://a b', 'http://-a', 'http://a..b', 'http://a.b:x', 'http:/a.b', 'file:///c', 'javascript:1', 'mailto:', 'mailto:a', 'a@b.co', '1.5', '']) expect([u, ev(`ISURL("${u}")`)]).toEqual([u, false])
    for (const m of ['a.b@c.com', 'a@b.co', 'ann+x@mail.example.org', "o'neil@c.com"]) expect([m, ev(`ISEMAIL("${m}")`)]).toEqual([m, true])
    for (const m of ['a..b@c.com', '..@c.com', 'a@b..com', 'a@b@c.com', 'a b@c.com']) expect([m, ev(`ISEMAIL("${m}")`)]).toEqual([m, false])
    for (const d of ['Jan 5', 'July 20', '5-Jan', 'July 20 1969']) expect([d, ev(`ISDATE("${d}")`)]).toEqual([d, true])
    for (const d of ['July', 'Feb 30', '5']) expect([d, ev(`ISDATE("${d}")`)]).toEqual([d, false])
    // a long text is told at once
    const t = performance.now()
    for (const x of ['REPT("a",32000)', '"http://"&REPT("a-",16000)', '"http://"&REPT("a.",16000)&"!"', 'REPT("-",32000)', 'REPT("a",32000)&"@"&REPT("b-",300)', 'REPT("a.",15000)&"@"']) ev(`ISURL(${x})&ISEMAIL(${x})`)
    expect(performance.now() - t).toBeLessThan(1500)
  })
  test('ISDATE, ISEMAIL, ISURL, FILTERXML', () => {
    expect(ev('ISDATE("7/20/1969")')).toBe(true)
    expect(ev('ISDATE("hello")')).toBe(false)
    expect(ev('ISDATE(100)')).toBe(false)
    expect(ev('ISEMAIL("ann@example.com")')).toBe(true)
    expect(ev('ISEMAIL("ann@example")')).toBe(false)
    expect(ev('ISURL("https://example.com/x?y=1")')).toBe(true)
    expect(ev('ISURL("example.com")')).toBe(true)
    expect(ev('ISURL("not a url")')).toBe(false)
    const xml = '"<a><b>1</b><b>two</b><c x=\'5\'><d>9</d></c></a>"'
    expect(arr(`FILTERXML(${xml},"//b")`)).toEqual([[1], ['two']])
    expect(arr(`FILTERXML(${xml},"/a/b[2]")`)).toEqual([['two']])
    expect(arr(`FILTERXML(${xml},"//c/@x")`)).toEqual([[5]])
    expect(arr(`FILTERXML(${xml},"/a/c[@x='5']/d")`)).toEqual([[9]])
    expect(arr(`FILTERXML(${xml},"//b[.='two']")`)).toEqual([['two']])
    expect(ev(`FILTERXML(${xml},"//zzz")`)).toEqual(E('#VALUE!'))
  })
})

const TABLE = { name: 'Staff', sheet: 'Sheet1', r0: 0, c0: 0, r1: 4, c1: 2, headers: 1, totals: 0, columns: ['Name', 'Dept', 'Salary'] }

describe('EUROCONVERT', () => {
  test('the examples of its help page', () => {
    expect(ev('EUROCONVERT(1.2,"DEM","EUR")')).toBe(0.61)
    expect(ev('EUROCONVERT(1,"FRF","EUR",TRUE,3)')).toBe(0.152)
    expect(ev('EUROCONVERT(1,"FRF","EUR",FALSE,3)')).toBe(0.15)
    near('EUROCONVERT(1,"FRF","DEM",TRUE,3)', 0.29728616, 8)
    expect(ev('EUROCONVERT(100,"EUR","ITL")')).toBe(193627)
    expect(ev('EUROCONVERT(5,"DEM","dem")')).toBe(5)
    expect(ev('EUROCONVERT(1,"USD","EUR")')).toEqual(E('#VALUE!'))
    expect(ev('EUROCONVERT(1,"FRF","DEM",TRUE,2)')).toEqual(E('#VALUE!'))
  })
})

describe('Google Sheets functions', () => {
  test('the operators as functions, the converters', () => {
    expect(ev('ADD(2,3)')).toBe(5)
    expect(ev('MINUS(2,3)')).toBe(-1)
    expect(ev('MULTIPLY(2,3)')).toBe(6)
    expect(ev('DIVIDE(1,4)')).toBe(0.25)
    expect(ev('DIVIDE(1,0)')).toEqual(E('#DIV/0!'))
    expect(ev('POW(2,10)')).toBe(1024)
    expect(ev('EQ("a","A")')).toBe(true)
    expect(ev('NE(1,2)')).toBe(true)
    expect(ev('GT(2,1)')).toBe(true)
    expect(ev('GTE(2,2)')).toBe(true)
    expect(ev('LT(2,1)')).toBe(false)
    expect(ev('LTE(2,2)')).toBe(true)
    expect(ev('UMINUS(4)')).toBe(-4)
    expect(ev('UPLUS(4)')).toBe(4)
    expect(ev('UNARY_PERCENT(50)')).toBe(0.5)
    expect(ev('ISBETWEEN(5,1,5)')).toBe(true)
    expect(ev('ISBETWEEN(5,1,5,TRUE,FALSE)')).toBe(false)
    expect(ev('ISBETWEEN(0,1,5)')).toBe(false)
    expect(ev('TO_TEXT(1.5)')).toBe('1.5')
    expect(ev('TO_PURE_NUMBER(0.5)')).toBe(0.5)
    expect(ev('TO_DATE(45000)')).toBe(45000)
  })

  test('QUERY', () => {
    expect(arr('QUERY(A1:C5,"select A, C where C > 100 order by C desc")')).toEqual([
      ['Name', 'Salary'],
      ['Bob', 200],
      ['Dee', 150],
      ['Ann', 120],
    ])
    expect(arr('QUERY(A1:C5,"select B, sum(C) group by B")')).toEqual([
      ['Dept', 'sum Salary'],
      ['Dev', 350],
      ['Ops', 200],
    ])
    expect(arr('QUERY(A1:C5,"select count(A), avg(C), max(C) label count(A) \'n\'")')).toEqual([
      ['n', 'avg Salary', 'max Salary'],
      [4, 137.5, 200],
    ])
    expect(arr('QUERY(A1:C5,"select Col1 where Col2 = \'Ops\' and not Col3 < 100",1)')).toEqual([['Name'], ['Ann']])
    expect(arr('QUERY(A2:C5,"select A where B starts with \'D\' limit 1 offset 1",0)')).toEqual([['Dee']])
    expect(arr('QUERY(A1:C5,"select A, C*2 where A like \'_o%\' or A contains \'nn\'")')).toEqual([
      ['Name', 'product(Salary2())'],
      ['Ann', 240],
      ['Bob', 400],
    ])
    expect(arr('QUERY(A1:C5,"select *")').length).toBe(5)
    // `matches` is the whole text, with the options the pattern begins with (#1404)
    const lines = makeProvider({ Sheet1: { A1: 'Main Street', A2: 'one\nTwo', A3: 'main', A4: `${'a'.repeat(40)}!` } })
    const where = (p: string) => arr(`QUERY(A1:A4,"select A where A matches '${p}'",0)`, lines)
    expect(where('main')).toEqual([['main']])
    expect(where('main.*')).toEqual([['main']])
    expect(where('(?i)main.*')).toEqual([['Main Street'], ['main']])
    expect(where('(?i)MAIN|x')).toEqual([['main']])
    expect(where('(?s)one.*')).toEqual([['one\nTwo']])
    expect(where('(?m)one$\\n^Two')).toEqual([['one\nTwo']])
    expect(where('(?m)^Two$')).toEqual([[E('#N/A')]])
    expect(where('(a+)+')).toEqual([[E('#N/A')]])
    expect(where('(a+)+\\1')).toEqual([[E('#VALUE!')]])
    expect(where('(')).toEqual([[E('#VALUE!')]])
    expect(ev('QUERY(A1:C5,"select Z")')).toEqual(E('#VALUE!'))
    expect(ev('QUERY(A1:C5,"select A pivot B")')).toEqual(E('#VALUE!'))
    expect(ev('QUERY(A1:C5,"select A, sum(C)")')).toEqual(E('#VALUE!'))
  })

  test('QUERY: a column is of the kind most of its cells are, the others count as empty (#1358)', () => {
    const cells = (...rows: Value[][]) => makeProvider({ Sheet1: Object.fromEntries(rows.flatMap((row, i) => row.map((v, j) => ['ABC'[j] + (i + 1), v]))) })
    const pay = cells(['Name', 'Team', 'Pay'], ['Ann', 'KT', 1000], ['Bob', 'NS', 900], ['Cid', 'KT', 'n/a'], ['Dee', 'NS', 850])
    const q = (text: string, p: CellProvider, range = 'A1:C5', headers = 1) => arr(`QUERY(${range},"${text}",${headers})`, p)
    expect(q('select B, sum(C) where B is not null group by B', pay)).toEqual([['Team', 'sum Pay'], ['KT', 1000], ['NS', 1750]])
    expect(q('select count(C), avg(C), min(C), max(C)', pay)[1]).toEqual([3, 2750 / 3, 850, 1000])
    expect(q('select A where C is null', pay)).toEqual([['Name'], ['Cid']])
    expect(q("select A where C contains 'n'", pay)).toEqual([['Name']])
    // a row of headers that is not said to be one is a text in a column of numbers
    expect(q('select sum(C)', pay, 'A1:C5', 0)).toEqual([['sum'], [2750]])
    // most of it text: the numbers are the ones left out, and there is nothing to add up
    const codes = cells(['x', 'a'], ['y', 'b'], ['z', 7], ['w', true])
    expect(q('select A where B is null', codes, 'A1:B4', 0)).toEqual([['z'], ['w']])
    expect(q('select count(B), max(B)', codes, 'A1:B4', 0)[1]).toEqual([2, 'b'])
    expect(q('select sum(B)', codes, 'A1:B4', 0)).toEqual([[E('#VALUE!')]])
    // TRUE and FALSE are a kind of their own
    const done = cells(['x', true], ['y', false], ['z', 1])
    expect(q('select A where B is null', done, 'A1:B3', 0)).toEqual([['z']])
    // empty texts do not make a column of numbers one of texts, however many; as many texts as numbers: numbers
    const blanks = cells(['x', ''], ['y', ''], ['z', 5])
    expect(q('select sum(B), count(B)', blanks, 'A1:B3', 0)[1]).toEqual([5, 1])
    expect(q('select sum(B)', cells(['x', 'n/a'], ['y', 5]), 'A1:B2', 0)[1]).toEqual([5])
    // an error is of no kind and stays one, and the values of the range are not changed
    expect(q('select sum(B)', cells(['x', E('#DIV/0!')], ['y', 5]), 'A1:B2', 0)).toEqual([[E('#VALUE!')]])
    expect(ev('C4', 9, 9, pay)).toBe('n/a')
  })

  test('FLATTEN, ARRAY_CONSTRAIN, SORTN, ARRAYFORMULA', () => {
    expect(arr('FLATTEN({1,2;3,4},5)')).toEqual([[1], [2], [3], [4], [5]])
    expect(arr('ARRAY_CONSTRAIN({1,2,3;4,5,6;7,8,9},2,2)')).toEqual([
      [1, 2],
      [4, 5],
    ])
    expect(arr('SORTN({3;1;2;1},2)')).toEqual([[1], [1]])
    expect(arr('SORTN({3;1;2;1},2,2)')).toEqual([[1], [2]])
    expect(arr('SORTN({3;1;2;1},1,1)')).toEqual([[1], [1]])
    expect(arr('SORTN(A2:C5,2,0,3,FALSE)')).toEqual([
      ['Bob', 'Dev', 200],
      ['Dee', 'Dev', 150],
    ])
    expect(arr('ARRAYFORMULA(C2:C5*2)')).toEqual([[240], [400], [160], [300]])
  })
})

describe('FORECAST.ETS', () => {
  const series: Record<string, Value> = {}
  // a line with a pattern of four steps on it
  const season = [3, -1, -4, 2]
  for (let i = 0; i < 24; i++) {
    series[`A${i + 1}`] = i + 1
    series[`B${i + 1}`] = 10 + 2 * i + season[i % 4]
    series[`C${i + 1}`] = 5 + 3 * i
  }
  const p = makeProvider({ Sheet1: series })
  const f = (text: string) => evaluateFormula(text, { provider: p, sheet: 'Sheet1', r: 0, c: 9 })

  test('a line is carried on; a season is found and followed', () => {
    expect(f('FORECAST.ETS(25,C1:C24,A1:A24)') as number).toBeCloseTo(77, 4)
    expect(f('FORECAST.ETS(26,C1:C24,A1:A24)') as number).toBeCloseTo(80, 4)
    expect(f('FORECAST.ETS.SEASONALITY(B1:B24,A1:A24)')).toBe(4)
    expect(f('FORECAST.ETS.SEASONALITY(C1:C24,A1:A24)')).toBe(0)
    expect(f('FORECAST.ETS(25,B1:B24,A1:A24)') as number).toBeCloseTo(10 + 48 + 3, 2)
    expect(f('FORECAST.ETS(26,B1:B24,A1:A24,4)') as number).toBeCloseTo(10 + 50 - 1, 2)
    expect(f('FORECAST.ETS.STAT(B1:B24,A1:A24,8)')).toBe(1)
    expect(f('FORECAST.ETS.STAT(B1:B24,A1:A24,7)') as number).toBeLessThan(0.5)
    expect(f('FORECAST.ETS.CONFINT(25,B1:B24,A1:A24)') as number).toBeGreaterThanOrEqual(0)
    expect(f('FORECAST.ETS(20,B1:B24,A1:A24)')).toEqual(E('#NUM!'))
    expect(f('FORECAST.ETS(25,B1:B24,A1:A20)')).toEqual(E('#N/A'))
    expect(f('FORECAST.ETS.CONFINT(25,B1:B24,A1:A24,1.5)')).toEqual(E('#NUM!'))
  })

  test('the confidence interval grows with every step, each one counted', () => {
    // values that no line and no season meets
    const noisy: Record<string, Value> = {}
    for (let i = 0; i < 24; i++) {
      noisy[`A${i + 1}`] = i + 1
      noisy[`B${i + 1}`] = 100 + 3 * i + ((i * 7919) % 13) * 4
    }
    const p = makeProvider({ Sheet1: noisy })
    const g = (text: string) => evaluateFormula(text, { provider: p, sheet: 'Sheet1', r: 0, c: 9 }) as number
    for (const m of [0, 4]) {
      const [alpha, beta, gamma] = [1, 2, 3].map((k) => g(`FORECAST.ETS.STAT(B1:B24,A1:A24,${k},${m})`))
      const one = g(`FORECAST.ETS.CONFINT(25,B1:B24,A1:A24,0.95,${m})`)
      expect(one).toBeGreaterThan(0)
      let v = 1
      for (let h = 2; h <= 400; h++) {
        const j = h - 1
        const c = alpha * (1 + j * beta) + (m > 1 && j % m === 0 ? gamma * (1 - alpha) : 0)
        v += c * c
        if (h > 12 && h % 97) continue
        expect(g(`FORECAST.ETS.CONFINT(${24 + h},B1:B24,A1:A24,0.95,${m})`) / one).toBeCloseTo(Math.sqrt(v), 8)
      }
    }
  })
})

// (`5/12/2026` is a day in either order; a text that is one with the day first only says how its formula is written)
describe('the order of day and month in the texts of a formula', () => {
  const p = makeProvider({
    Sheet1: {
      // 15 January, 5 December, 20 December and 12 May 2026
      A2: 46037, A3: 46361, A4: 46376, A5: 46154, B2: 100, B3: 1000, B4: 2000, B5: 50,
      F1: '05/12/2026', F2: '25/12/2026', F3: '12/25/2026', F4: '=DATEVALUE("05/12/2026")',
    },
  })
  const f = (text: string, provider = p) => evaluateFormula(text, { provider, sheet: 'Sheet1', r: 9, c: 9 })
  const day = (text: string) => f(`TEXT(${text},"yyyy-mm-dd hh:mm")`)

  test('a date that is one with the day first only is read so, and those beside it in the formula with it', () => {
    expect(f('SUMIFS(B2:B5,A2:A5,">=01/12/2026",A2:A5,"<=31/12/2026")')).toBe(3000)
    expect(f('COUNTIFS(A2:A5,">= 01-12-26",A2:A5,"< 31-12-2026 23:59")')).toBe(2)
    expect(f('SUMIF(A2:A5,"20/12/2026",B2:B5)')).toBe(2000)
    expect(f('SUMIF(A2:A5,"<>20/12/2026",B2:B5)')).toBe(1150)
    expect(f('SUM(SUMIF(A2:A5,{"05/12/2026","20/12/2026"},B2:B5))')).toBe(3000)
    expect(f('MONTH("25/12/2026")')).toBe(12)
    expect(f('"25/12/2026"-"05/12/2026"')).toBe(20)
    expect(f('LAMBDA(d,MONTH(d))("25/12/2026")')).toBe(12)
    expect(day('DATEVALUE("25-12-2026")')).toBe('2026-12-25 00:00')
    expect(day('"25/12/2026 2:30 PM"+0')).toBe('2026-12-25 14:30')
    // (the texts of cells it reads too; a formula it reads keeps its own order)
    expect(day('IF(TRUE,F1+0,"25/12/2026")')).toBe('2026-12-05 00:00')
    expect(day('IF(TRUE,F4,"25/12/2026")')).toBe('2026-05-12 00:00')
    expect(day('IF("25/12/2026"+0,F4,0)+F1-F4')).toBe('2026-12-05 00:00')
  })

  test('any other formula reads the month first, as Excel does where it is written so', () => {
    expect(day('DATEVALUE("8/22/2011")')).toBe('2011-08-22 00:00')
    expect(day('DATEVALUE("05/12/2026")')).toBe('2026-05-12 00:00')
    expect(f('SUMIFS(B2:B5,A2:A5,">=05/12/2026",A2:A5,"<=12/31/2026")')).toBe(3050)
    // one of each: the formula tries both orders itself
    expect(day('IFERROR(DATEVALUE("31/12/2026"),DATEVALUE("12/31/2026"))')).toBe('2026-12-31 00:00')
    // (nothing says how these are meant: another day of no year, a year of two digits, no day at all, a text of a cell)
    for (const x of ['DATEVALUE("25/12")', 'DATEVALUE("25/12/26")', 'DATEVALUE("31/02/2026")', 'DATEVALUE("25/13/2026")', 'DATEVALUE("25/12/2026 25:61")', 'DATEVALUE("25.12.2026")', 'DATEVALUE(F2)']) expect([x, f(x)]).toEqual([x, E('#VALUE!')])
    expect(day('F3+0')).toBe('2026-12-25 00:00')
    // a lookup compares, it reads no date in a text
    expect(f('MATCH("20/12/2026",A2:A5,0)')).toEqual(E('#N/A'))
  })

  test('the same where the workbook counts its days from 1904', () => {
    const mac = makeProvider({ Sheet1: {} }, { date1904: true })
    expect(f('DATEVALUE("25/12/2026")', mac)).toBe(46381 - 1462)
    expect(f('"25/12/2026"-"05/12/2026"', mac)).toBe(20)
    // (31 December 1899 is no day there: the same parsed formula is read by each workbook's own)
    const both = parseFormula('IF("31/12/1899"="",0,DATEVALUE("05/12/2026"))')
    for (const [provider, want] of [[mac, 46154 - 1462], [p, 46361], [mac, 46154 - 1462]] as const) expect(evaluate(both, { provider, sheet: 'Sheet1', r: 9, c: 9 })).toBe(want)
  })

  test('wherever in the formula the date stands', () => {
    expect(f('--"25/12/2026"')).toBe(46381)
    expect(f('DATEVALUE("25/12/2026 ")')).toBe(46381)
    expect(f('LAMBDA(d,d+DATEVALUE("25/12/2026"))(0)')).toBe(46381)
    // (one of each: the month first, whichever is read)
    expect(f('DAY("12/25/2026")+IFERROR(DAY("25/12/2026"),0)')).toBe(25)
    const range = (text: string) => evaluateRange(parseFormula(text), { provider: p, sheet: 'Sheet1', r: 9, c: 9 })?.r0
    expect(range('INDIRECT("A"&MONTH("25/12/2026"))')).toBe(11)
  })

  test('a defined name and a LAMBDA read their own dates, whatever those of the formula that uses them', () => {
    const DEFS: Record<string, string> = {
      Cutoff: 'DATEVALUE("12/25/2026")', Start: 'DATEVALUE("05/12/2026")', Last: 'SUMIFS(Sheet1!$B$2:$B$5,Sheet1!$A$2:$A$5,">=10/01/2026",Sheet1!$A$2:$A$5,"<=12/31/2026")',
      December: 'SUMIFS(Sheet1!$B$2:$B$5,Sheet1!$A$2:$A$5,">=01/12/2026",Sheet1!$A$2:$A$5,"<=31/12/2026")', Both: 'Cutoff+DAY("25/12/2026")',
      ToFr: 'LAMBDA(x,TEXT(DATEVALUE("12/25/2026")+x,"yyyy-mm-dd"))', Uk: 'LAMBDA(x,DATEVALUE("25/12/2026")+x)', Apply: 'LAMBDA(g,g(0)+0*DATEVALUE("12/25/2026"))', Read: 'LAMBDA(g,g("05/12/2026")+0*DATEVALUE("25/12/2026"))',
      
      ToMonth: 'LAMBDA(d,MONTH(DATEVALUE(d)))', Alias: 'ToMonth', ToDate: 'LAMBDA(d,DATEVALUE(d))', CountFrom: 'LAMBDA(r,COUNTIF(r,From))', Us: 'ToDate("05/12/2026")', Due: 'DATEVALUE(Sheet1!$F$1)', DueUs: 'DATEVALUE(Sheet1!$F$3)', Next: 'Due+1', Later: 'Due+0*DATEVALUE("25/12/2026")',
      From: '">=01/12/2026"', Until: '"<=31/12/2026"', UsUntil: '"<=12/31/2026"', Same: 'Until', Here: 'Until', Loop: 'Loop',
      // (what is no other day in the other order says none: a default, a year begun, a text that is no date)
      Else: 'LAMBDA(d,IFERROR(DATEVALUE(d),DATEVALUE("1/1/2000")))', Empty: 'LAMBDA(d,IF(d="",DATEVALUE("01/01/1900"),DATEVALUE(d)))', Batch: 'LAMBDA(d,IF(d="01/02/2026 batch",0,DATEVALUE(d)))',
      Short: 'LAMBDA(d,DATEVALUE(d)+0*DATEVALUE("5/12/26"))', Two: '{">=20/12/2026",">=31/12/2026"}', Long: 'Long1', ...Object.fromEntries(Array.from({ length: 30 }, (_, i) => [`Long${i + 1}`, i < 29 ? `Long${i + 2}` : '"<=31/12/2026"'])),
      Hidden: 'LAMBDA(Until,DATEVALUE(Until))',
    }
    const defs = Object.fromEntries(Object.entries(DEFS).map(([k, x]) => [k.toLowerCase(), parseFormula(x)]))
    const named = { ...p, name: (n: string, sheet?: string) => (sheet === 'Other' && n === 'From' ? defs.until : n === 'Here' && sheet !== 'Sheet1' ? undefined : defs[n.toLowerCase()]) }
    const DAY = '"31/12/2026"'
    for (const [text, want] of [
      ['Cutoff', 46381], [`IF(F2<>${DAY},Cutoff,0)`, 46381], ['Start', 46154], [`IF(F2<>${DAY},Start,0)`, 46154], [`LET(d,Start,IF(F2<>${DAY},d,0))`, 46154], ['Last', 3000], [`IF(F2<>${DAY},Last,0)`, 3000],
      // (and what is read after the name, by the formula again)
      [`Cutoff*0+DATEVALUE(${DAY})`, 46387], ['December', 3000], ['IF(F2<>"12/31/2026",December,0)', 3000], ['Both', 46406],
      ['ToFr(0)', '2026-12-25'], ['ToFr(0)&" "&DAY("31/12/2026")', '2026-12-25 31'], [`IF(${DAY}="",0,ToFr(0))`, '2026-12-25'], ['Uk(1)', 46382], ['Uk(1)+0*DAY("12/25/2026")', 46382],
      [`SUM(MAP({0,1},Uk))+0*DAY("12/25/2026")`, 92763],
      // a LAMBDA written in the formula and called in a name, and a function of the engine, which reads as where it is called
      ['Apply(LAMBDA(x,x+DATEVALUE("25/12/2026")))', 46381], ['Read(LAMBDA(x,DATEVALUE(x)))', 46361], ['Read(LAMBDA(x,DATEVALUE(x)+0*DAY("5/12/2026")))', 46154], ['Read(DATEVALUE)', 46361],
      // a LAMBDA without a date of its own reads what it is given as the formula that calls it
      ...['"25/12/2026"', '"12/25/2026"'].flatMap((d) => ['ToMonth', 'Alias', 'LAMBDA(g,g)(ToMonth)'].map((n) => [`${n}(${d})`, 12] as const)),
      ...['MAP({"25/12/2026","20/11/2026"},ToMonth)', 'MAP({"25/12/2026","20/11/2026"},Alias)', 'BYROW({"25/12/2026";"20/11/2026"},ToMonth)', 'MAP({"12/25/2026","11/20/2026"},ToMonth)'].map((x) => [`SUM(${x})`, 23] as const),
      ['ToDate(F1)', 46154], [`IF(F2<>${DAY},ToDate(F1),0)`, 46361], [`IF(F2<>${DAY},DATEVALUE(F1),0)`, 46361], ['Read(ToDate)', 46361], [`IF(F2<>${DAY},Us,0)`, 46154],
      // a name that computes has one value in every formula, also of a text in a cell
      ...['Due', 'DueUs', 'Next'].flatMap((n, i) => [n, `IF(F2<>${DAY},${n},0)`, `IF(F2<>"12/31/2026",${n},0)`].map((x) => [x, [46154, 46381, 46155][i]] as const)), ['Later', 46154],
      ...['Else', 'Empty', 'Batch'].map((n) => [`${n}("25/12/2026")`, 46381] as const), ['IFERROR(Short("25/12/2026"),0)', 0], ['Short("05/12/2026")+0*DAY("25/12/2026")', 46154],
      // what LET and LAMBDA name is theirs, whatever the workbook calls so
      ['LET(Until,"05/12/2026",DATEVALUE(Until))', 46154], ['LET(x,1,Until,"05/12/2026",y,DATEVALUE(Until),y)', 46154], ['LAMBDA(Until,DATEVALUE(Until))("05/12/2026")', 46154], ['LAMBDA(x,[Until],DATEVALUE(Until)+x)(0,"05/12/2026")', 46154],
      ['Hidden("05/12/2026")', 46154], ['Hidden("05/12/2026")+0*DAY("25/12/2026")', 46361], ['LET(Until,DATEVALUE("05/12/2026")&Until,LEFT(Until,5))', '46361'], ['LET(Until,1,Until)+COUNTIF(A2:A5,From)+0*LEN(Until)', 3],
      // (but written with its sheet it is the one of the workbook)
      ['LET(Until,"05/12/2026",DATEVALUE(Until)+0*LEN(Sheet1!Until))', 46361], ['LET(Until,"05/12/2026",DATEVALUE(Until)+0*LEN(Until))', 46154],
      // a name that is only a text is one of the formula's own
      ['SUM(COUNTIFS(A2:A5,">=01/12/2026",A2:A5,Two))', 1], ['COUNTIFS(A2:A5,">=01/12/2026",A2:A5,Long)', 2], ['COUNTIFS(A2:A5,">=01/12/2026",A2:A5,Other!From)', 2], ['COUNTIFS(A2:A5,">=01/12/2026",A2:A5,Here)', 2],
      ['SUMIFS(B2:B5,A2:A5,From,A2:A5,"<=31/12/2026")', 3000], ['SUMIFS(B2:B5,A2:A5,">=01/12/2026",A2:A5,Same)', 3000], [`IF(F2<>${DAY},SUMIFS(B2:B5,A2:A5,UsUntil),0)`, 3150], ['COUNTIF(A2:A5,From)', 4], ['CountFrom(A2:A5)+0*DAY("25/12/2026")', 4],
    ] as const) expect([text, f(text, named as typeof p)]).toEqual([text, want])
    expect(f('Loop+DATEVALUE("05/12/2026")', named as typeof p)).toEqual(E('#NUM!'))
    expect(getDayFirst()).toBe(false)
  })

  test('a date of a cell in the file (ISO) is not read by the order of a formula, nor does it change that', () => {
    setDayFirst(true)
    try {
      expect(isoToSerial('05/12/2026', false)).toBe(46154)
      expect(getDayFirst()).toBe(true)
    } finally {
      setDayFirst(false)
    }
  })

  test('a formula that runs out of stack leaves nothing set', () => {
    const mac = makeProvider({ Sheet1: {} }, { date1904: true })
    const asts = Array.from({ length: 200 }, () => parseFormula('"25/12/2026"' + '&1'.repeat(4000)))
    let up = 0
    let left = 0
    const go = (): void => {
      try {
        go()
      } catch (e) {
        if (!(e instanceof RangeError)) throw e
      }
      const ast = up++ % 40 ? undefined : asts.pop()
      if (!ast) return
      try {
        evaluate(ast, { provider: mac, sheet: 'Sheet1', r: 9, c: 9 })
      } catch {
        // (not even the call has room)
      }
      if (!getDate1904() && !getDayFirst()) return
      left++
      setDate1904(false)
      setDayFirst(false)
    }
    go()
    expect([asts.length, left]).toEqual([0, 0])
  })
})

describe('range functions and errors', () => {
  test('an error argument of a range function is the result, not a one-cell range', () => {
    expect(ev('COUNTIF(#REF!,"x")')).toEqual(E('#REF!'))
    expect(ev('COUNTIFS(#REF!,"x")')).toEqual(E('#REF!'))
    expect(ev('SUMIF(#REF!,"x",C2:C5)')).toEqual(E('#REF!'))
    expect(ev('SUMIFS(#REF!,#REF!,">150")')).toEqual(E('#REF!'))
    expect(ev('AVERAGEIF(#REF!,"x",C2:C5)')).toEqual(E('#REF!'))
    expect(ev('IFERROR(COUNTIF(#REF!,"x"),"gone")')).toBe('gone')
    expect(ev('MATCH("x",#REF!,0)')).toEqual(E('#REF!'))
    expect(ev('XMATCH("x",#REF!)')).toEqual(E('#REF!'))
    expect(ev('XLOOKUP("x",#REF!,C2:C5,"none")')).toEqual(E('#REF!'))
    expect(ev('IFNA(MATCH("x",#REF!,0),"not in the list")')).toEqual(E('#REF!'))
    // An error inside a real range still just does not match.
    expect(ev('COUNTIF(E1:E4,"x")')).toBe(0)
  })

  test('a function of a deleted cell gives the error of the reference, not one of its own', () => {
    const of = ['ROW(#REF!)', 'COLUMN(#REF!)', 'ROWS(#REF!)', 'COLUMNS(#REF!)', 'COUNTBLANK(#REF!)', 'CELL("row",#REF!)', 'CELL("contents",#REF!)', 'ISFORMULA(#REF!)', 'FORMULATEXT(#REF!)', 'SHEETS(#REF!)', 'AREAS(#REF!)', 'PHONETIC(#REF!)', 'GETPIVOTDATA("Salary",#REF!)', 'FILTER(#REF!,C2:C5)', 'FILTER(C2:C5,#REF!)', 'SORTBY(#REF!,C2:C5)', 'SORTBY(C2:C5,#REF!)', 'DROP(#REF!,1)', 'GROUPBY(#REF!,C2:C5,SUM)', 'PIVOTBY(C2:C5,#REF!,C2:C5,SUM)', 'SUMXMY2(#REF!,C2:C5)', 'CHISQ.TEST(C2:C5,#REF!)', 'QUERY(#REF!,"select A")']
    for (const f of of) expect([f, ev(f)]).toEqual([f, E('#REF!')])
    // (what is no reference, and no error, is still a wrong value)
    expect(ev('ROW(1)')).toEqual(E('#VALUE!'))
    expect(ev('COUNTBLANK("")')).toEqual(E('#VALUE!'))
    expect(ev('CELL("row",1)')).toEqual(E('#VALUE!'))
  })
})

describe('array results', () => {
  test('evaluateArray repeats and pads as an array formula does', () => {
    expect(evaluateArray(parseFormula('SEQUENCE(2)'), { provider: P, sheet: 'Sheet1', r: 9, c: 9 }, 3, 1)).toEqual([[1], [2], [E('#N/A')]])
  })
})
