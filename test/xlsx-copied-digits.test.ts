/** A number that is copied leaves the sheet whole, with its format beside it, whatever its cell shows of it. */
import { describe, expect, test } from 'bun:test'
import { formatValue } from '../src/core/xlsx/numfmt'
import type { CellOut } from '../src/core/xlsx/types'
import { copyHtml, libreFormat, sameText, SHORT_DATE } from '../src/react/xlsx/html'
import { book, openBook, rows } from './xlsx-builder'

const unescape = (s: string) => s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')
const attr = (html: string, name: string) => [...html.matchAll(new RegExp(` ${name}="([^"]*)"`, 'g'))].map((m) => unescape(m[1]))

describe('the cells the grid is given', () => {
  const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="170" formatCode="d-mmm"/><numFmt numFmtId="171" formatCode=";;;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf/><xf numFmtId="2" applyNumberFormat="1"/><xf numFmtId="10" applyNumberFormat="1"/><xf numFmtId="170" applyNumberFormat="1"/><xf numFmtId="171" applyNumberFormat="1"/></cellXfs></styleSheet>'
  const cells = [{ s: 1, v: 1 / 3 }, 0.983278426211, { s: 2, v: 0.123456 }, { s: 3, v: 46065.25 }, { s: 4, v: 0 }, { s: 4, v: 1.5 }, 42, { s: 1, v: 0.25 }, 12345678901234568, 'word']
  const block = async (signs?: object) => {
    const b = await openBook(await book({ styles, sheets: [{ name: 'S', rows: rows(cells.map((x) => [x]) as never) }] }))
    const { rows: out } = (await b.engine.call('xlsx.block', [0, 0, 20, false, signs] as never)) as unknown as { rows: { cells: CellOut[] }[] }
    return out.map((r) => r.cells[0])
  }
  test('say the number their text is not', async () => {
    expect((await block()).map((c) => [c[1], c[8]])).toEqual([['0.33', 1 / 3], ['0.983278426', 0.983278426211], ['12.35%', 0.123456], ['12-Feb', 46065.25], ['', 0], ['', 1.5], ['42', undefined], ['0.25', undefined], ['1.23457E+16', 12345678901234568], ['word', undefined]])
  })
  test('whatever signs it is written with', async () => {
    expect((await block({ decimal: ',', group: '.' })).map((c) => c[8] ?? c[1])).toEqual([1 / 3, 0.983278426211, 0.123456, 46065.25, 0, 1.5, '42', 0.25, 12345678901234568, 'word'])
  })
})

describe('the clipboard', () => {
  const values: [number, string | undefined][] = [[1 / 3, '0.00'], [0.983278426211, undefined], [0.123456789012345, '0.0%'], [1234.5678, '#,##0.00 "đ"'], [46065.25, 'dd/mm/yyyy'], [1234567890.1234567, 'General'], [12345678901234568, 'General'], [1e21, 'General'], [1e-7, 'General'], [0.1 + 0.2, 'General'], [-1 / 7, '0'], [5e-324, '0.00E+00'], [-0, '0']]
  const text = values.map(([v, f]) => formatValue(v, f).text)
  test('has every number whole, in the marks of each program, and the text as it is shown', () => {
    const html = copyHtml('x', text.join('\n'), (r) => ({ value: values[r][0], numFmt: values[r][1] }))!
    const whole = values.map(([v]) => v || 0)
    expect(attr(html, 'x:num').map(Number)).toEqual(whole)
    expect(attr(html, 'sdval').map(Number)).toEqual(whole)
    expect([...html.matchAll(/<td[^>]*>([^<]*)<\/td>/g)].map((m) => m[1])).toEqual(text)
    // (LibreOffice takes what stands there over its own marks, and gets the format wrong)
    expect(html).not.toContain('data-sheets')
  })
  test('has one cell as words, with a table in the comment that Excel alone reads', () => {
    values.forEach(([v, numFmt], i) => {
      const html = copyHtml('x', text[i], () => ({ value: v, numFmt }))!
      const [, table, words] = /<!--StartFragment--><!--\[if excel\]>(<table><tr><td.*<\/td><\/tr><\/table>)<!\[endif\]--><!\[if !excel\]>(<span .*<\/span>)<!\[endif\]><!--EndFragment-->/.exec(html)!
      expect(attr(table, 'x:num').map(Number)).toEqual([v || 0])
      expect(words).toContain(`>${text[i]}</span>`)
      const [said] = attr(words, 'data-sheets-value')
      expect(JSON.parse(said)).toEqual({ 1: 3, 3: v || 0 })
      // (LibreOffice reads a number with a point as 0 where its language has a comma)
      expect(said).not.toContain('.')
    })
  })
  test('keeps any double', () => {
    const bits = new DataView(new ArrayBuffer(8))
    for (let i = 0, seed = 5; i < 20000; i++) {
      for (const at of [0, 4]) bits.setUint32(at, (seed = (seed * 1664525 + 1013904223) % 4294967296))
      const v = bits.getFloat64(0)
      if (!Number.isFinite(v)) continue
      const html = copyHtml('x', '1', () => ({ value: v }))!
      if (JSON.parse(attr(html, 'data-sheets-value')[0])['3'] !== v || Number(attr(html, 'x:num')[0]) !== v) throw new Error(`${v}`)
    }
  })
  test('says of a text that looks like a number that it is text, and of truth values what they are', () => {
    const html = copyHtml('x', '007\nTRUE\nword\nTRUE', (r) => (r < 3 ? { text: true } : { value: true }))!
    expect([...html.matchAll(/<td([^>]*?) style/g)].map((m) => m[1])).toEqual([' x:str sdnum="1033;0;@"', ' x:str sdnum="1033;0;@"', ' x:str', ' x:bool="TRUE" sdval="1" sdnum="1033;1033;BOOLEAN"'])
    const one = copyHtml('x', 'a --> "7"', () => ({ text: true }))!
    expect(one).toContain('<td x:str style="white-space:pre-wrap">a -&#45;&gt; "7"</td>')
    expect(JSON.parse(attr(one, 'data-sheets-value')[0])).toEqual({ 1: 2, 2: 'a --> "7"' })
  })
  test('has a number without a format say so', () => {
    expect(copyHtml('x', '0.983278426\n5', () => ({ value: 1 }))).toContain('mso-number-format:General')
  })
  test('tells LibreOffice a format it has', () => {
    for (const [code, want] of [
      [undefined, ''], ['General', ''], ['@', '@'], ['0', '0'], ['0.00', '0.00'], ['0.0', '0.00'], ['0.000', ''], ['#,##0', '#,##0'], ['#,##0.00 "€"', '#,##0.00'], ['#,##0_);[Red](#,##0)', '#,##0'], ['[$$-409]#,##0.0', '#,##0.00'],
      ['0%', '0%'], ['0.0%', '0.00%'], ['0.0E+0', '0.00E+00'], ['# ?/?', '# ?/?'], ['# ?/8', ''], ['0.0,,"M"', ''], ['"n/a"', ''],
      [SHORT_DATE, 'YYYY-MM-DD'], ['dd/mm/yyyy', 'YYYY-MM-DD'], ['mm/dd/yyyy', 'MM/DD/YYYY'], ['mmm', 'YYYY-MM-DD'], ['d "h" mmm', 'YYYY-MM-DD'], ['d/m/yy h:mm', 'YYYY-MM-DD HH:MM:SS'], ['h:mm', 'HH:MM'], ['h:mm:ss', 'HH:MM:SS'], ['h:mm AM/PM', 'HH:MM AM/PM'], ['[h]:mm', '[HH]:MM:SS'], ['[$-409]h:mm:ss AM/PM', 'HH:MM:SS AM/PM'],
    ] as const)
      expect([code, libreFormat(code)]).toEqual([code, want])
  })
  test('is known by its text where a paste brings the text alone', () => {
    expect(sameText({ text: '0.33\n1' }, '0.33\r\n1\r\n')).toBe(true)
    expect(sameText({ text: '0.33' }, '0.34')).toBe(false)
    expect(sameText({ text: null }, '')).toBe(false)
  })
})

describe('a table that is pasted', () => {
  test('gives its numbers whole, and no format where it says there is none', async () => {
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    const table = [[{ text: '0.983278426', v: 0.983278426211, numFmt: 'General' }, { text: '0.33', v: 1 / 3, numFmt: '0.00' }, { text: '1E+21', v: 1e21, numFmt: 'General' }, { text: '0.3333333333', v: 1 / 3 }]]
    await b.engine.call('xlsx.pasteTable', [0, { r: 1, c: 0 }, table, {}])
    const read = async () => ((await b.engine.call('xlsx.copy', [0, { r0: 1, c0: 0, r1: 1, c1: 3 }])) as unknown as { cells: unknown[][][] }).cells[0].map((x) => [x[1], b.info.xlsx!.formats[x[2] as number] ?? 'new'])
    const first = await read()
    expect(first.map((x) => x[0])).toEqual([0.983278426211, 1 / 3, 1e21, 1 / 3])
    expect([first[0][1], first[2][1], first[3][1]]).toEqual(['General', 'General', 'General'])
    await b.engine.call('xlsx.undo', [] as never)
    await b.engine.call('xlsx.redo', [] as never)
    expect(await read()).toEqual(first)
  })
  test('takes the value of a cell copied here whatever its text reads as, that of another program by its text', async () => {
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    const cells = [['1.2M', 1234567.891], ['1,235', 1234567.891], ['Yes', 1], [' 2/7', 0.3], ['$5.68', 5.678]] as const
    const line = (sure?: true) => cells.map(([text, v]) => ({ text, v, sure }))
    await b.engine.call('xlsx.pasteTable', [0, { r: 1, c: 0 }, [line(true), line()], {}])
    const got = (await b.engine.call('xlsx.copy', [0, { r0: 1, c0: 0, r1: 2, c1: 4 }])) as unknown as { cells: unknown[][][] }
    expect(got.cells[0].map((x) => x[1])).toEqual(cells.map(([, v]) => v))
    expect([0, 1, 2, 4].map((i) => got.cells[1][i][1])).toEqual(['1.2M', 1235, 'Yes', 5.678])
  })
})
