/** numbers of the clipboard: read back from what is shown, and written with the signs they have there (#1223, #1226, #1232) */
import { describe, expect, test } from 'bun:test'
import { formatValue, numberShown, type ShownSigns } from '../src/core/xlsx/numfmt'
import { serialFrom1900, serialFrom1904 } from '../src/core/xlsx/typed-date'
import { copyHtml, SHORT_DATE, writtenIn } from '../src/react/xlsx/html'

const COMMA: ShownSigns = { decimal: ',', group: '.' }
const SPACE: ShownSigns = { decimal: ',', group: '\u00a0' }
const POINT: ShownSigns = { decimal: '.', group: ',' }
const day = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d) / 86400000 + 25569

describe('the number a cell shows', () => {
  test('of a number format, in the signs of the reader', () => {
    for (const [v, fmt] of [
      [150000, '#,##0'], [1250000, '#,##0'], [-1250000.5, '#,##0.00'], [0, '#,##0'], [0.5, 'General'], [-3, 'General'], [12345678901, 'General'], [0.125, '0.0%'], [-0.05, '0%'],
      [1234.5, '#,##0.00 "₫"'], [-1234.5, '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'], [0, '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'], [1234, '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'], [1.5e10, '0.0E+00'], [12000, '0,"k"'], [3000000, '0.0,,"M"'], [7, '"Room 101: "0'], [5, '00000'],
    ] as const)
      for (const signs of [POINT, COMMA, SPACE]) expect([v, fmt, signs.decimal, numberShown(formatValue(v, fmt, false, false, signs).text, fmt, signs)]).toEqual([v, fmt, signs.decimal, v])
  })
  test('what is left out of it is not made up', () => {
    expect(numberShown('150', '#,##0')).toBe(150)
    for (const [text, fmt] of [['5', '0;0'], ['9-Dec', 'd-mmm'], ['Dec-25', 'mmm-yy'], ['abc', 'General'], ['', '0'], ['1.500', '#,##0'], ['12', 'General" x"'], ['1,234', 'General'], ['12345678901234567890', 'General']]) expect([text, fmt, numberShown(text, fmt)]).toEqual([text, fmt, undefined])
  })
  test('of a date, where it is all there', () => {
    const v = day(2026, 2, 12)
    for (const fmt of ['dd/mm/yyyy', 'm/d/yyyy', 'yyyy-mm-dd', 'd-mmm-yy', 'dddd, mmmm d, yyyy', 'd "tháng" m "năm" yyyy']) expect([fmt, numberShown(formatValue(v, fmt).text, fmt)]).toEqual([fmt, v])
    expect(numberShown('12/02/2026', 'dd/mm/yyyy')).toBe(v)
    expect(numberShown('12/02/2026', 'mm/dd/yyyy')).toBe(day(2026, 12, 2))
    expect(numberShown('1/1/2000', 'm/d/yyyy')).toBe(36526)
    expect(numberShown('12/02/2026', 'dd/mm/yyyy', POINT, true)).toBe(v - 1462)
    expect(numberShown('5-Mar-85', 'd-mmm-yy')).toBe(day(1985, 3, 5))
    expect(numberShown('5-Mar-29', 'd-mmm-yy')).toBe(day(2029, 3, 5))
    expect(numberShown('12/02/2026 6:30', 'dd/mm/yyyy h:mm')).toBeCloseTo(v + 6.5 / 24, 9)
    expect(numberShown('6:30 PM', 'h:mm AM/PM')).toBeCloseTo(18.5 / 24, 9)
    expect(numberShown('31/02/2026', 'dd/mm/yyyy')).toBeUndefined()
  })
  test('any number comes back as one that is shown the same', () => {
    let seed = 7
    const next = () => (seed = (seed * 48271) % 2147483647) / 2147483647
    const formats = ['General', '0', '0.00', '#,##0', '#,##0.000', '0%', '0.00%', '#,##0.00;[Red]-#,##0.00', '#,##0_);(#,##0)', '0.00E+00', '#,##0 "đ"', '0,', 'yyyy-mm-dd', 'dd/mm/yyyy hh:mm:ss']
    for (let i = 0; i < 4000; i++) {
      const fmt = formats[Math.floor(next() * formats.length)]
      const date = /y/.test(fmt)
      const v = date ? Math.floor(next() * 60000 + 100) + Math.floor(next() * 86400) / 86400 : Number(((next() - (fmt === '0,' ? 0 : 0.3)) * 10 ** Math.floor(next() * 9)).toPrecision(9))
      const signs = [POINT, COMMA, SPACE][i % 3]
      const text = formatValue(v, fmt, false, false, signs).text
      const got = numberShown(text, fmt, signs)
      // (nothing below 0 is shown as `-0` or `(0)` and is no other number)
      if (got === undefined) expect([v, fmt, text]).toEqual([v, fmt, expect.not.stringMatching(/[1-9]/)])
      else expect([v, fmt, text, formatValue(got, fmt, false, false, signs).text]).toEqual([v, fmt, text, text])
    }
  })
})

describe('the clipboard of a copy', () => {
  test('stands between the two marks, says its signs, and the numbers themselves', () => {
    const html = copyHtml('x', '150.000\tWort\tTRUE\n12.02.2026\t\t', (r, c) => (r ? (c ? undefined : { numFmt: SHORT_DATE, value: day(2026, 2, 12) }) : [{ numFmt: '#,##0', value: 150000 }, { text: true }, { value: true }][c]), COMMA)!
    expect(html).toMatch(/^<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8"><style>table\{mso-displayed-decimal-separator:"\\,";mso-displayed-thousand-separator:"\\\."\}<\/style><\/head><body><!--StartFragment--><table .*<\/table><!--EndFragment--><\/body><\/html>$/)
    expect(html).toContain(' x:num="150000" sdval="150000" sdnum="1033;0;#,##0" style="white-space:pre-wrap;mso-number-format:&quot;\\#\\,\\#\\#0&quot;">150.000</td>')
    expect(html).toContain(' x:str style="white-space:pre-wrap">Wort</td>')
    expect(html).toContain(' x:bool="TRUE" ')
    expect(html).toContain(` x:num="${day(2026, 2, 12)}" sdval="46065" sdnum="1033;0;YYYY-MM-DD" style="white-space:pre-wrap;mso-number-format:&quot;Short Date&quot;">12.02.2026</td>`)
    expect(copyHtml('x', '1', undefined, SPACE)).toContain('mso-displayed-thousand-separator:&quot;\\00A0&quot;')
  })
})

describe('a cell of a program that says its signs', () => {
  test('is the number it is there', () => {
    for (const [text, code, v] of [
      ['150.000', '#,##0', 150000], ['1.250.000', '#,##0', 1250000], ['890.001', '#,##0', 890001], ['-1.250,50 €', '#,##0.00 "€"', -1250.5], ['(1.250)', '#,##0_);(#,##0)', -1250], ['12,5%', '0.0%', 0.125],
      ['0,5', undefined, 0.5], ['1234,56', undefined, 1234.56], ['1,5E+20', undefined, 1.5e20], ['12', undefined, 12],
      ['12/02/2026', 'dd/mm/yyyy', day(2026, 2, 12)], ['12.02.2026', 'dd/mm/yyyy', day(2026, 2, 12)], ['5', '0;0', 5], ['(0)', '#,##0_);(#,##0)', 0],
    ] as const)
      expect([text, code, writtenIn(text, code, COMMA)]).toEqual([text, code, v])
  })
  test('and text where it is text there', () => {
    for (const text of ['150.000', '12.02.2026', '1/2', '=A1', '50%', '(5)', '1.5', 'Lamp']) expect([text, writtenIn(text, undefined, COMMA)]).toEqual([text, text])
  })
  test('what is left open is read as if typed', () => {
    for (const [text, code] of [['TRUE', undefined], ['#N/A', undefined], ['', undefined], ['9-Dez', 'd-mmm'], ['Wort', '#,##0']]) expect([text, writtenIn(text!, code, COMMA)]).toEqual([text, undefined])
  })
})

describe('what a cell shows does not say its value', () => {
  test('words or digits that a format writes for every number', () => {
    for (const [text, fmt] of [['ok', '"ok"'], ['low', '[<1]"low";"high"'], ['-', '"-"'], ['Q1', '"Q1"'], ['Q1', '[<5]"Q1";0'], ['low 1', '[<1]"low 1";"high 2"']]) expect([fmt, numberShown(text, fmt)]).toEqual([fmt, undefined])
    expect(numberShown('-', '0;-0;"-"')).toBe(0)
    for (const [text, fmt, v] of [['Q1 7', '"Q1" 0', 7], ['1.5E+03', '0.0E+00', 1500], ['150 k', '#,##0, "k"', 150000], ['12.5%', '0.0%', 0.125], ['0', '0', 0], ['999999999999999', '0', 999999999999999]] as const) expect([fmt, numberShown(text, fmt)]).toEqual([fmt, v])
  })
  test('a date that cannot be read is not the number its digits make, nor a point that groups nothing', () => {
    for (const [text, fmt] of [['01.02.', 'dd\\.mm\\.'], ['02.2026', 'mm\\.yyyy'], ['1.2', 'd\\.m'], ['1.25', '#,##0.00'], ['1.2.3', '0']]) expect([text, fmt, typeof writtenIn(text, fmt, COMMA)]).not.toEqual([text, fmt, 'number'])
    expect(writtenIn('1,50,000', '#,##0', POINT)).toBe(150000)
  })
  test('a time and a duration of a 1904 book are not moved by four years', () => {
    expect(serialFrom1900(0.5, 'h:mm', true)).toBe(0.5)
    expect(serialFrom1900(1.5, '[h]:mm', true)).toBe(1.5)
    expect(serialFrom1900(44592, 'm/d/yyyy', true)).toBe(46054)
    expect(serialFrom1900(44592.5, 'h:mm', true)).toBe(46054.5)
    expect(serialFrom1900(0.25, '[Red]m/d/yyyy h:mm', true)).toBe(1462.25)
    expect(serialFrom1900(0.25, '[Red]h:mm', true)).toBe(0.25)
    // and back; a day before 1904 is none there
    for (const [v, fmt] of [[0.5, 'h:mm'], [1.5, '[h]:mm'], [2000.25, '[h]:mm'], [44592, 'm/d/yyyy'], [44592.5, 'h:mm'], [0.25, '[Red]m/d/yyyy h:mm'], [7, '0.00'], [7, undefined]] as const) expect(serialFrom1904(serialFrom1900(v, fmt, true), fmt)).toBe(v)
    expect(serialFrom1904(244, 'yyyy-mm-dd')).toBeUndefined()
  })
})
