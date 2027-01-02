/** number formats as Excel shows them, in cells and in TEXT(): #1581, #1613, #1695, #1696, #1701, #1702, #1703 */
import { describe, expect, test } from 'bun:test'
import { formatText as textOf } from '../src/core/xlsx/formula/format'
import type { Value } from '../src/core/xlsx/formula/types'
import { formatGeneral, formatText, formatValue, isDateFormat, readAsShown } from '../src/core/xlsx/numfmt'
import { book, openBook } from './xlsx-builder'

/** 7 March 2026 */
const DAY = 46088
const f = (v: number, code: string, date1904 = false) => formatValue(v, code, date1904).text
const TEXT = (v: Value, code: string): string => {
  try {
    return textOf(v, code)
  } catch (e) {
    return (e as { code: string }).code
  }
}
/** a cell and TEXT() show the same of each number */
const both = (cases: [number, string, string][]) => {
  for (const [v, code, want] of cases) expect([code, v, f(v, code), TEXT(v, code)]).toEqual([code, v, want, want])
}

describe('points (#1581)', () => {
  test('one at the end, and each after the first at its place', () => {
    both([
      [1, '0.', '1.'], [0, '#.', '.'], [1234.5, '#,##0.', '1,235.'], [1234.5, '#,##0.00', '1,234.50'],
      [20260105, '0000.00.00', '20260105.00.00'], [123456789, '000.000.000', '123456789.000.000'], [1234.567, '0.0.0', '1234.5.7'],
      [-0.5, '0.##.##', '-0.5.'], [0.125, '0.0%.0', '12.5%.0'], [1234, '0.E+00', '1.E+03'], [1234, '0.0.0E+0', '1.2.3E+3'],
    ])
  })
  test('words between the decimals stand between them', () => both([[1.25, '0.0" "0', '1.2 5'], [1.5, '0.0"a"0"b"', '1.5a0b']]))
  test('with the decimal sign of the reader', () => {
    expect(formatValue(1234.567, '#,##0.0.0', false, false, { decimal: ',', group: '.' }).text).toBe('1.234,5,7')
  })
})

describe('small numbers in General (#1613)', () => {
  test('decimals while all the digits fit, an exponent else', () => {
    for (const [v, want] of [
      [0.00001, '0.00001'], [0.0000123, '0.0000123'], [-0.0000015, '-0.0000015'], [0.00005, '0.00005'], [0.0000001, '0.0000001'], [0.000099, '0.000099'], [0.00000000025, '2.5E-10'],
      [1e-9, '0.000000001'], [1e-10, '1E-10'], [0.00001234567, '1.23457E-05'], [0.000123456789, '0.000123457'], [-0.000006211546860868111, '-6.21155E-06'],
    ] as const) expect([v, formatGeneral(v), f(v, 'General')]).toEqual([v, want, want])
  })
  test('in a narrower column too', () => {
    expect([9, 8, 7, 5, 4].map((n) => formatGeneral(0.0000123, n))).toEqual(['0.0000123', '1.23E-05', '1.2E-05', '1E-05', '####'])
    expect(formatGeneral(0.0000123, 11, ',')).toBe('0,0000123')
  })
})

describe('days and months in the language of the format (#1695)', () => {
  const long = (code: string) => f(DAY, `[$-${code}]dddd d mmmm yyyy`)
  test('by its code', () => {
    expect(Object.fromEntries(['410', '416', '413', '415', '41D', '419', '41E', '40C', '407', '809'].map((c) => [c, long(c)]))).toEqual({
      '410': 'sabato 7 marzo 2026', '416': 'sábado 7 março 2026', '413': 'zaterdag 7 maart 2026', '415': 'sobota 7 marzec 2026', '41D': 'lördag 7 mars 2026',
      '419': 'суббота 7 март 2026', '41E': 'วันเสาร์ 7 มีนาคม 2026', '40C': 'samedi 7 mars 2026', '407': 'Samstag 7 März 2026', '809': 'Saturday 7 March 2026',
    })
    expect(['41F', '406', '405', '408', '422', '414', '814', '41A', '81A', 'C1A', '40D', '401'].map(long)).toEqual([
      'Cumartesi 7 Mart 2026', 'lørdag 7 marts 2026', 'sobota 7 březen 2026', 'Σάββατο 7 Μάρτιος 2026', 'субота 7 березень 2026', 'lørdag 7 mars 2026', 'laurdag 7 mars 2026',
      'subota 7 ožujak 2026', 'subota 7 mart 2026', 'субота 7 март 2026', 'יום שבת 7 מרץ 2026', 'السبت 7 مارس 2026',
    ])
  })
  test('by its tag', () => {
    expect(['it-IT', 'it', 'pt-BR', 'sr-Latn-RS', 'sr-Cyrl-RS', 'nb-NO', 'de-DE', 'en-US', 'x-sysdate', 'qq-QQ'].map(long)).toEqual([
      'sabato 7 marzo 2026', 'sabato 7 marzo 2026', 'sábado 7 março 2026', 'subota 7 mart 2026', 'субота 7 март 2026', 'lørdag 7 mars 2026', 'Samstag 7 März 2026',
      'Saturday 7 March 2026', 'Saturday 7 March 2026', 'Saturday 7 March 2026',
    ])
    expect([f(DAY, '[$-zh-TW]aaa'), f(DAY, '[$-zh-CN]aaa'), f(DAY, '[$-ja-JP-x-gannen]ggge"年"m"月"')]).toEqual(['週六', '周六', '令和8年3月'])
    // a currency with no language is none
    expect(f(5, '[$€-x-euro2] 0')).toBe('€ 5')
  })
  test('the short names, and the first letter of a month', () => {
    expect(['416', '41D', '406', '414', '402', '427'].map((c) => f(DAY, `[$-${c}]ddd d mmm`))).toEqual(['sáb 7 mar', 'lör 7 mar', 'lø 7 mar', 'lør 7 mar', 'сб 7 мар', 'št 7 kov.'])
    expect(f(DAY, '[$-410]mmmmm')).toBe('m')
  })
  test('twelve months and seven days of each language, none twice', () => {
    for (const code of ['410', '416', '413', '415', '41D', '419', '41E', '41F', '406', '405', '408', '422', '414', '40B', '40E', '418', '41B', '424', '41A', '402', '403', '421', '425', '426', '427', '40D', '401', '439']) {
      const months = Array.from({ length: 12 }, (_, m) => f(46037 + Math.round(m * 30.4), `[$-${code}]mmmm`))
      const days = Array.from({ length: 7 }, (_, d) => f(DAY + d, `[$-${code}]dddd`))
      expect([code, new Set(months).size, new Set(days).size, /\d/.test(months.join('') + days.join(''))]).toEqual([code, 12, 7, false])
    }
  })
  test('a date replaced in its text is read back', () => {
    expect(readAsShown('7 aprile 2026', DAY, '[$-410]d mmmm yyyy')).toBe(DAY + 31)
    expect(readAsShown('7 Απρίλιος 2026', DAY, '[$-408]d mmmm yyyy')).toBe(DAY + 31)
  })
  test('they are the same in every browser: none is asked for its own', () => {
    const own = Intl.DateTimeFormat
    // (as Chromium answers for Kazakh, and for Greek beside a day)
    Intl.DateTimeFormat = class {
      static supportedLocalesOf = (l: string) => [l]
      format = () => 'M03'
    } as never
    try {
      expect(['43F', '443', '42C', '44E', '45C', '436'].map((c) => f(DAY, `[$-${c}]mmmm`))).toEqual(['Наурыз', 'Mart', 'mart', 'मार्च', 'March', 'Maart'])
    } finally {
      Intl.DateTimeFormat = own
    }
  })
})

describe('years, calendars and digits (#1701)', () => {
  test('`e` is the year, `b` the Buddhist one, `b1` and `b2` name the calendar', () => {
    both([
      [DAY, '[$-404]e/m/d', '2026/3/7'], [DAY, 'ee', '2026'], [DAY, 'e', '2026'], [DAY, 'bbbb', '2569'], [DAY, 'bb', '69'], [DAY, 'b1yyyy', '2026'], [46000, 'e/mm/dd', '2025/12/09'], [DAY, 'e-mm-dd', '2026-03-07'],
      [DAY, '[$-411]ggge', '令和8'], [DAY, 'B2d/m/yyyy', '18/9/1447'], [DAY, '[$-401]B2d mmmm yyyy', '18 رمضان 1447'], [DAY, 'b2mmm yy', 'Ramadan 47'],
    ])
    expect([isDateFormat('e'), isDateFormat('[$-404]e'), isDateFormat('bbbb'), isDateFormat('0 e')]).toEqual([true, true, true, false])
  })
  test('that of Umm al-Qura is another than the reckoned one', () => {
    // (15 March 2023: Ramadan began on the 23rd)
    expect([f(45000, '[$-1170000]B2dd/mm/yyyy;@'), f(45000, '[$-1060000]B2dd/mm/yyyy;@'), f(45000, '[$-1010000]dd/mm/yyyy;@')]).toEqual(['23/08/1444', '22/08/1444', '15/03/2023'])
  })
  test('the digits and the calendar of the code', () => {
    both([
      [DAY, '[$-D07041E]d/m/yyyy', '๗/๓/๒๕๖๙'], [DAY, '[$-107041E]d mmmm yyyy', '7 มีนาคม 2569'], [1234, '[$-2000401]0', '١٢٣٤'], [-1234.5, '[$-2000000]#,##0.00', '-١,٢٣٤.٥٠'],
      [1234, '[$-4000439]0', '१२३४'], [0.5, '[$-3000429]0%', '۵۰%'], [1234.5, '[$-D000000]General', '๑๒๓๔.๕'], [0.5, '[$-D000000]?/?', '๑/๒'],
    ])
    // (words of the format keep theirs)
    expect(f(12, '[$-D000000]"No. 7: "0')).toBe('No. 7: ๑๒')
  })
  test('letters of a word are no codes', () => {
    expect([f(5, '0 lb'), f(5, '0 e'), f(5, 'Free'), f(5, 'General e'), formatText('x', '@ be')]).toEqual(['5 lb', '5 e', 'Free', '5 e', 'x be'])
  })
})

describe('the format TEXT() is given (#1696)', () => {
  test('is refused where it says nothing', () => {
    for (const code of ['General 0', '[Foo]0', '0;0;0;0', 'yyyy 0', 'h:mm 0', '[h] 0']) expect([code, TEXT(5, code)]).toEqual([code, '#VALUE!'])
  })
  test('a unit after the digits is that unit, in quotes or not', () => {
    both([
      [5, '0 pcs', '5 pcs'], [5, '0 cm', '5 cm'], [5, '0.0 units', '5.0 units'], [1234.5, '#,##0 kg', '1,235 kg'], [5, '#,##0 USD', '5 USD'], [-5, '0;0 kg', '5 kg'], [5, '0 e', '5 e'], [5, '0 km/h', '5 km/h'], [5, '0 m2', '5 m2'],
      [12.5, '0.0%  Done', '1250.0%  Done'],
    ])
  })
  test('and taken where the letters are no codes, are in quotes or stand for something', () => {
    both([
      [5, '0 "pcs"', '5 pcs'], [5, '0 \\k\\g', '5 kg'], [2.5, '0.0x', '2.5x'], [1234, '0,K', '1K'], [5, 'General" kg"', '5 kg'], [5, '[Red]0', '5'], [5, '[Color 3]0', '5'], [5, '[>3]"big";0', 'big'], [1234, '0.0E+00', '1.2E+03'],
      [5, '[$USD] 0', 'USD 5'], [0.51, 'h:mm:ss.00', '12:14:24.00'], [0.51, '[mm]:ss.0', '734:24.0'], [5, '0_g', '5 '], [5, '[$-409]0;0;0;@', '5'], [123, '[DBNum1]General', '一百二十三'],
    ])
    expect([TEXT('ab', '0;0;0;"["@"]"'), TEXT('ab', '0.00')]).toEqual(['[ab]', 'ab'])
  })
  test('a cell of a file with such a format is shown all the same', () => {
    expect([f(5, '0 kg'), f(5, '[Foo]0')]).toEqual(['5 kg', '5'])
  })
})

describe('texts, TRUE and the minus (#1702)', () => {
  test('TRUE and FALSE are texts to a format', async () => {
    expect([TEXT(true, ';;;'), TEXT(true, '0;0;0;"["@"]"'), TEXT(false, '0.00'), TEXT(true, 'General')]).toEqual(['', '[TRUE]', 'FALSE', 'TRUE'])
    const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="0;0;0;&quot;[&quot;@&quot;]&quot;"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>'
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" s="1" t="b"><v>1</v></c><c r="B1" t="b"><v>0</v></c></row>' }] }))
    expect([await o.shown(0, 0, 0), await o.shown(0, 0, 1)]).toEqual(['[TRUE]', 'FALSE'])
  })
  test('a minus before the words of a section that is not for negative numbers', () => {
    both([
      [-5, '"low"', '-low'], [5, '"low"', 'low'], [-5, '\\x', '-x'], [-5, '"up";"down"', 'down'], [-5, '[=1]"one";[=2]"two";"many"', '-many'], [2, '[=1]"one";[=2]"two";"many"', 'two'], [-5, '[<0]"minus";0', 'minus'],
      [0, '0;-0;"none"', 'none'], [-5, ';;;', ''],
    ])
  })
  test('a section for text shows a number as General does', () => {
    both([[5, '@" pcs"', '5'], [-1.5, '"<"@">"', '-1.5'], [5, '@', '5'], [5, '@@', '5']])
    expect([TEXT('ab', '@" pcs"'), formatText('ab', '@" pcs"')]).toEqual(['ab pcs', 'ab pcs'])
  })
})

describe('minutes, and what is fewer than none (#1703)', () => {
  test('`mm` beside the hours or the seconds, AM/PM or not', () => {
    both([
      [0.51, 'ss mm', '24 14'], [0.51, 'hh AM/PM mm', '12 PM 14'], [0.51, 'hh:mm:ss', '12:14:24'], [0.51, 'ss.0 mm', '24.0 14'], [0.51, '[s] mm', '44064 14'],
      [DAY + 0.51, 'd mm:ss', '7 14:24'], [DAY + 0.51, 'm/d h:mm', '3/7 12:14'], [DAY + 0.51, 'h:mm d/m', '12:14 7/3'], [DAY + 0.51, 'mm AM/PM', '03 PM'], [DAY + 0.51, 'yyyy-mm-dd hh', '2026-03-07 12'],
    ])
  })
  test('hours, minutes or seconds counted alone may be negative', () => {
    both([[-0.5, '[h]', '-12'], [-0.5, '[m]', '-720'], [-0.5, '[ss]', '-43200'], [-0.55, '[h]" h"', '-13 h'], [-0.5, '[h];([h])', '(12)']])
    expect([f(-0.5, '[h]:mm'), TEXT(-0.5, '[h]:mm'), f(-0.5, 'h'), f(-0.5, '[h]:mm', true)]).toEqual(['-12:00', '-12:00', '-12', '-12:00'])
  })
  test('a zero with an exponent fills its places', () => both([[0, '##0.0E+0', '000.0E+0'], [0, '0.00E+00', '0.00E+00'], [0, '#.0E+0', '.0E+0'], [1234, '##0.0E+0', '1.2E+3']]))
})
