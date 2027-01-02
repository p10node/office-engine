import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError } from '../src/core/xlsx/formula'
import { elapsedFormat, formatValue } from '../src/core/xlsx/numfmt'
import { dateEditText, readDateTime } from '../src/core/xlsx/typed-date'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const f = (v: number, fmt: string, date1904 = true) => formatValue(v, fmt, date1904).text
const text = (formula: string, date1904: boolean) => evaluateFormula(formula, { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true, date1904 }, r: 0, c: 0 })

// https://github.com/p10node/office-engine/issues/1291
describe('negative times and dates', () => {
  test('counted from 1904: the time without its sign, and a minus before it (values of Excel)', () => {
    const excel: [string, number, string][] = [
      ['h:mm', -0.03125, '-0:45'], ['h:mm', -0.5, '-12:00'], ['[h]:mm', -0.5, '-12:00'], ['[h]:mm:ss', -1.5, '-36:00:00'], ['[mm]:ss', -0.5, '-720:00'],
      ['hh:mm:ss', -0.25, '-06:00:00'], ['h:mm AM/PM', -0.25, '-6:00 AM'], ['ss.000', -1.5, '-00.000'], ['dd/mm/yyyy', -2, '-03/01/1904'],
      ['yyyy-mm-dd hh:mm:ss', -1.75, '-1904-01-02 18:00:00'], ['yyyy-mm-dd hh:mm:ss', -0.999999999, '-1904-01-02 00:00:00'], ['dddd yyyy-mm-dd', -2, '-Sunday 1904-01-03'], ['"x"yyyy-mm-dd', -2, '-x1904-01-03'],
      // the section for negative numbers writes the sign itself
      ['yyyy-mm-dd;yyyy-mm-dd', -2, '1904-01-03'], ['yyyy-mm-dd;"neg "yyyy-mm-dd', -2, 'neg 1904-01-03'],
      ['yyyy-mm-dd', -2957003, '-9999-12-31'], ['yyyy-mm-dd', -2957004, '########'],
    ]
    for (const [fmt, v, want] of excel) expect([fmt, v, f(v, fmt)]).toEqual([fmt, v, want])
    expect(formatValue(-0.5, 'h:mm;[Red]-h:mm', true)).toEqual({ text: '-12:00', color: '#ff0000' })
    // times that are not negative, as they were
    expect([f(0, 'h:mm'), f(0.03125, 'h:mm'), f(1.5, '[h]:mm'), f(1, 'dd/mm/yyyy')]).toEqual(['0:00', '0:45', '36:00', '02/01/1904'])
  })
  test('counted from 1900 a time alone may be negative, a date or an hour of a day not', () => {
    for (const [fmt, want] of [['h:mm', '-12:00'], ['[h]:mm', '-12:00'], ['h:mm:ss', '-12:00:00'], ['h:mm;@', '-12:00'], ['h:mm AM/PM', '########'], ['dd/mm/yyyy', '########'], ['dd/mm/yyyy h:mm', '########']]) expect([fmt, f(-0.5, fmt, false)]).toEqual([fmt, want])
    expect([f(-1.5, '[h]:mm', false), f(-0.0625, 'h:mm', false)]).toEqual(['-36:00', '-1:30'])
    // (a day less some noise of the sum is a day)
    expect([f(-0.9999999999, 'h:mm', false), f(-0.9999, 'h:mm', false)]).toEqual(['########', '-23:59'])
    // a day or more only where the hours are counted on, and as far back as dates go the other way
    expect([f(-1, 'h:mm', false), f(-1.5, 'h:mm', false), f(-1.5, '[mm]:ss', false), f(-2958465, '[h]', false), f(-2958466, '[h]', false)]).toEqual(['########', '########', '-2160:00', '-71003160', '########'])
  })
  test('`h:mm;@`, as Excel writes its time formats: the last section is for text, not for negative times', () => {
    expect([f(-0.5, 'h:mm;@'), f(-0.5, 'h:mm;-h:mm;@'), f(0, 'h:mm;-h:mm;@'), f(0.5, 'h:mm;@')]).toEqual(['-12:00', '-12:00', '0:00', '12:00'])
  })
  test('TEXT()', () => {
    expect(text('TEXT(-0.5,"h:mm")', true)).toBe('-12:00')
    expect(text('TEXT(-0.5,"h:mm")', false)).toBe('-12:00')
    expect(text('TEXT(-0.5,"dd/mm/yyyy")', false)).toEqual(new FormulaError('#VALUE!'))
    // (no sign before what shows as zero, as for numbers)
    expect([text('TEXT(-0.000001,"h:mm")', true), f(-0.000001, 'h:mm')]).toEqual(['-0:00', '-0:00'])
  })
  test('a negative sum counts its hours on, in the section for negative times', () => {
    const at = (fmt: string, v: number) => [elapsedFormat(fmt, v), f(v, elapsedFormat(fmt, v))]
    expect(at('h:mm', -1.5)).toEqual(['[h]:mm', '-36:00'])
    expect(at('h:mm;[Red]-h:mm', -1.5)).toEqual(['h:mm;[Red]-[h]:mm', '-36:00'])
    expect(at('h:mm;@', -1.5)).toEqual(['[h]:mm;@', '-36:00'])
    expect(at('h:mm;;@', -1.5)).toEqual(['h:mm;;@', ''])
    expect(at('h:mm', -0.5)[0]).toBe('h:mm')
  })
  test('typed, they are times: counted, edited and saved as such (#1227)', async () => {
    const sum = async (o: Opened, r: number) => {
      const got = (await o.engine.call('xlsx.stats', [0, { r0: r, c0: 1, r1: r, c1: 1 }])) as { numericCount: number; sum: number }
      return [got.numericCount, got.sum]
    }
    for (const date1904 of ['0', '1']) {
      const o = await openBook(await book({ pr: `date1904="${date1904}"`, sheets: [{ name: 'S', rows: rows([[1]]) }] }))
      for (const [i, [input, shown, value]] of ([['-1:30', '-1:30', -0.0625], ['-0:45', '-0:45', -0.03125], ['-8:00', '-8:00', -1 / 3], ['-30:15', '-30:15:00', -1.2604166666666667], ['-1:30:15', '-1:30:15', -0.06267361111111111]] as const).entries()) {
        await o.set(0, `B${i + 1}`, input)
        expect([date1904, input, await o.shown(0, i, 1)]).toEqual([date1904, input, shown])
        const [n, total] = await sum(o, i)
        expect([n, Math.round(total * 1e12)]).toEqual([1, Math.round(value * 1e12)])
      }
      await o.set(0, 'C1', '=SUM(B1:B2)*24')
      expect(await o.shown(0, 0, 2)).toBe('-2.25')
      expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('<v>-0.0625</v>')
    }
    // in a cell whose format would hide it: in one of its own
    const styled = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    for (const [fmt, input, shown] of [['h:mm AM/PM', '-1:30', '-1:30'], ['dd/mm/yyyy', '-1:30', '-1:30'], ['dd/mm/yyyy h:mm', '-1:30:15', '-1:30:15'], ['h:mm', '-30:15', '-30:15:00'], ['h:mm:ss', '-1:30', '-1:30:00'], ['h:mm AM/PM', '1:30', '1:30 AM'], ['dd/mm/yyyy', '26:00', '26:00:00']]) {
      await styled.set(0, 'D1', '')
      await styled.engine.call('xlsx.format', [0, { r0: 0, c0: 3, r1: 0, c1: 3 }, { numFmt: fmt }])
      await styled.set(0, 'D1', input)
      expect([fmt, input, await styled.shown(0, 0, 3)]).toEqual([fmt, input, shown])
    }
    // what such a cell is edited as reads as the same time
    for (const locale of [undefined, 'en-US', 'vi-VN', 'de-DE'])
      for (const fmt of ['h:mm', '[h]:mm', 'h:mm:ss', '[h]:mm:ss', '[mm]:ss', 'h:mm AM/PM'])
        for (const value of [-0.0625, -1 / 3, -1.2604166666666667, -0.06267361111111111, -7]) {
          const ctx = { date1904: false, locale, year: 2027 }
          const text = dateEditText(value, fmt, f(value, fmt, false), ctx) ?? f(value, fmt, false)
          // (to the second, as times are)
          expect([locale, fmt, value, Math.round((readDateTime(text, ctx)?.serial ?? NaN) * 86400)]).toEqual([locale, fmt, value, Math.round(value * 86400)])
        }
    // (these are no times)
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    for (const input of ['+7:00', '- 1:30', '-1:30:61']) {
      await o.set(0, 'B1', input)
      expect([input, await sum(o, 0)]).toEqual([input, [0, 0]])
    }
  })
  test('in a time sheet: cells, a difference typed, the figures of the selection, CSV and Find', async () => {
    const styles =
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="20" applyNumberFormat="1"/></cellXfs></styleSheet>'
    const t = (v: number): CellSpec => ({ s: 1, v })
    const day = (worked: number, planned: number, r: number): CellSpec[] => [t(worked), t(planned), { s: 1, f: `A${r}-B${r}`, v: worked - planned }]
    const open = async (date1904: string) => openBook(await book({ styles, pr: `date1904="${date1904}"`, sheets: [{ name: 'S', rows: rows([day(0.25, 0.28125, 1), day(0.5, 0.25, 2), day(0.25, 1.75, 3)]) }] }))
    const o = await open('1')
    expect(await Promise.all([0, 1, 2].map((r) => o.shown(0, r, 2)))).toEqual(['-0:45', '6:00', '-12:00'])
    expect(await o.engine.call('xlsx.stats', [0, { r0: 0, c0: 2, r1: 2, c1: 2 }])).toMatchObject({ sumText: '-30:45', averageText: '-10:15' })
    expect(await ((await o.engine.call('xlsx.text', [0, 'csv'])) as Blob).text()).toContain('6:00,6:45,-0:45')
    expect(await o.engine.call('xlsx.find', [0, '-0:45', {}])).toEqual([{ r: 0, c: 2, text: '-0:45' }])
    await o.set(0, 'B1', '0.3125')
    expect(await o.shown(0, 0, 2)).toBe('-1:30')
    const old = await open('0')
    // (-36 hours are no -12:00)
    expect(await Promise.all([0, 1, 2].map((r) => old.shown(0, r, 2)))).toEqual(['-0:45', '6:00', '########'])
  })
})
