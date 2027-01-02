/** the lookups find a number that a calculation left a last binary digit beside: 0.1+0.2 among 0.1, 0.2, 0.3 */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { ERR } from '../src/core/xlsx/formula/types'
import { toSerial } from '../src/core/iwork/format'
import { writeZip } from '../src/core/zipwrite'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const NA = ERR.NA
/** A: 0, 0.1, 0.2… each the one above and 0.1; B: the same numbers typed; C: from 1 down, each the one above less 0.1; D: typed */
const A = [0]
const C = [1]
for (let i = 1; i <= 10; i++) {
  A.push(A[i - 1] + 0.1)
  C.push(C[i - 1] - 0.1)
}
const B = A.map((_, i) => i / 10)
const D = B.map((_, i) => B[10 - i])
const provider: CellProvider = {
  value: (_s, r, c) => ([A, B, C, D][c]?.[r] ?? (c === 2 ? [0.3, 0.1 + 0.2][r - 17] : undefined) ?? null) as Value,
  bounds: () => ({ rows: 19, cols: 4 }),
}
const calc = (f: string) => evaluateFormula(f, { provider, r: 20, c: 20 })

// (Google Sheets and LibreOffice find them as well; to Excel's lookups, unlike its `=`, 0.1+0.2 is not 0.3)
const CASES: [string, Value][] = [
  ['MATCH(0.3,A1:A11,0)', 4],
  ['MATCH(0.5,A1:A11,0)', 6],
  ['MATCH(0.8,A1:A11,0)', 9],
  ['MATCH(0.1+0.2,{0.1;0.3;0.5},0)', 2],
  ['MATCH(0.35,A1:A11,0)', NA],
  ['MATCH(0.3,A1:A11,1)', 4],
  ['MATCH(A9,B1:B11,1)', 9],
  ['MATCH(C3,D1:D11,-1)', 3],
  ['MATCH(A4,D1:D11,-1)', 8],
  ['VLOOKUP(0.3,A1:B11,2)', 0.3],
  ['VLOOKUP(0.1+0.2,B1:B11,1,FALSE)', 0.3],
  ['HLOOKUP(0.1+0.2,B4:C5,1,FALSE)', 0.3],
  ['LOOKUP(0.3,A1:A11,B1:B11)', 0.3],
  ['XLOOKUP(0.3,A1:A11,B1:B11,"none")', 0.3],
  ['XLOOKUP(C3,B1:B11,B1:B11,"none",1)', 0.8],
  ['XMATCH(0.3,A1:A11,-1)', 4],
  ['XMATCH(0.3,A1:A11,-1,2)', 4],
  ['XMATCH(0.8,A1:A11,1)', 9],
  ['XMATCH(0.3,A1:A11,0,-1)', 4],
  ['XMATCH(1,A1:A11,1)', 11],
  // text reads 7.2% as typing does, a formula works it out
  ['VALUE("7.2%")', 0.072],
  ['"-8.2%"+0', -0.082],
  // (and keeps every digit written)
  ['VALUE("12.345678901234567%")', 0.12345678901234567],
  ['VALUE("1,234.5E-3 %")', 0.012345],
  ['VALUE("$7.%")', 0.07],
  ['VALUE("2026-05-04 0:21")', 46146 + 21 / 1440],
  ['7.2%', 7.2 / 100],
  // rounded to a multiple, with nothing behind it
  ['MROUND(0.31,0.1)', 0.3],
  ['FLOOR(0.72,0.1)', 0.7],
  ['CEILING(0.28,0.1)', 0.3],
  ['FLOOR.MATH(0.72,0.1)', 0.7],
]

describe('lookups among numbers that were computed', () => {
  test('find the number as it is shown', () => {
    expect(CASES.map(([f]) => [f, calc(f)])).toEqual(CASES)
  })

  test('among numbers of 16 digits the very one comes first', async () => {
    const cards = [1111222233334444, 1111222233334443, 5]
    const long: CellProvider = { value: (_s, r, c) => (c ? null : (cards[r] ?? null)), bounds: () => ({ rows: 3, cols: 1 }) }
    const of = (f: string) => evaluateFormula(f, { provider: long, r: 9, c: 9 })
    // (also of one written in the formula)
    expect([of('MATCH(A2,A1:A3,0)'), of('XMATCH(A2,A1:A1)'), of('MATCH(1111222233334443,A1:A3,0)'), of('COUNTIF(A1:A3,A2)'), of('A1=A2')]).toEqual([2, 1, 2, 2, true])
    // (the same of a long list that many formulas search)
    const n = 60
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: n }, (_, i) => [4000111122220000 + i, { f: `MATCH(A${i + 1},$A$1:$A$${n},0)+0*$D$1` }])) }] }))
    await o.load(0)
    await o.set(0, 'D1', '1')
    for (let i = 0; i < n; i++) expect(await o.shown(0, i, 1)).toBe(String(i + 1))
  })

  test('`=`, COUNTIF, SUMIF and SWITCH take 0.1+0.2 for 0.3 as well', () => {
    const list: [string, Value][] = [['0.1+0.2=0.3', true], ['COUNTIF(A1:A11,0.3)', 1], ['SUMIF(A1:A11,0.3,B1:B11)', 0.3], ['COUNTIFS(A1:A11,0.8)', 1], ['SWITCH(0.1+0.2,0.3,"yes","no")', 'yes']]
    expect(list.map(([f]) => [f, calc(f)])).toEqual(list)
  })

  test('a long list that many formulas search gives the same', async () => {
    const n = 60
    const grid: CellSpec[][] = Array.from({ length: n }, (_, i) => [i ? { f: `A${i}+0.1` } : 0, i / 10, { f: `MATCH(B${i + 1},$A$1:$A$${n},0)` }, { f: `MATCH(B${i + 1},$A$1:$A$${n},1)` }, { f: `XMATCH(B${i + 1},$A$1:$A$${n},1)` }, { f: `XMATCH(B${i + 1},$A$1:$A$${n},-1)` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    await o.load(0)
    await o.set(0, 'A1', '0')
    for (let i = 0; i < n; i++) expect([i, await o.shown(0, i, 2), await o.shown(0, i, 3), await o.shown(0, i, 4), await o.shown(0, i, 5)]).toEqual([i, ...Array(4).fill(String(i + 1))])
  })

  test('a long list from the top down that many formulas search gives the same', async () => {
    const n = 60
    const grid: CellSpec[][] = Array.from({ length: n }, (_, i) => [i ? { f: `A${i}-0.1` } : 5.9, (n - 1 - i) / 10, { f: `MATCH(B${i + 1},$A$1:$A$${n},-1)` }, { f: `MATCH(A${i + 1},$B$1:$B$${n},-1)` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    await o.load(0)
    await o.set(0, 'A1', '5.9')
    const steps = [5.9]
    for (let i = 1; i < n; i++) steps.push(steps[i - 1] - 0.1)
    const typed = steps.map((_, i) => (n - 1 - i) / 10)
    // (after many steps the sum is off by more than the last digits, and another number to `=` too)
    const same = (a: number, b: number) => a.toPrecision(15) === b.toPrecision(15)
    const down = (x: number, list: number[]) => String((list.findIndex((v) => same(v, x)) + 1 || list.filter((v) => v > x).length) || '#N/A')
    for (let i = 0; i < n; i++) expect([i, await o.shown(0, i, 2), await o.shown(0, i, 3)]).toEqual([i, down(typed[i], steps), down(steps[i], typed)])
    expect(steps.filter((x, i) => same(x, typed[i])).length).toBeGreaterThan(10)
  })
})

describe('what is typed is the number a lookup finds', () => {
  const sheet = async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[0.055, 'a'], [0.072, 'b'], [0.082, 'c'], [46146 + 21 / 1440, 'd']]) }] }))
    await o.load(0)
    return o
  }

  /** the number in a cell of the saved file, to its last digit */
  const held = async (o: Awaited<ReturnType<typeof openBook>>, ref: string) => new RegExp(`<c r="${ref}"[^>]*><v>([^<]*)</v>`).exec(await (await o.save()).text('xl/worksheets/sheet1.xml'))?.[1]

  test('a rate in percent', async () => {
    const o = await sheet()
    await o.set(0, 'E1', '=VLOOKUP(D1,A1:B3,2,FALSE)')
    await o.set(0, 'F1', '=VLOOKUP(D1,A1:B3,2)')
    for (const [typed, want] of [['5.5%', 'a'], ['7.2%', 'b'], ['8.2%', 'c'], ['7.2 %', 'b'], ['7.2', 'b']]) {
      // (the cell shows percentages after the first one: 7.2 is 7.2% there)
      await o.set(0, 'D1', typed)
      expect([typed, await o.shown(0, 0, 4), await o.shown(0, 0, 5)]).toEqual([typed, want, want])
      expect(await held(o, 'D1')).toBe({ a: '0.055', b: '0.072', c: '0.082' }[want])
    }
    await o.set(0, 'D2', '(7.2%)')
    await o.set(0, 'E2', '=MATCH(-D2,A1:A3,0)')
    expect(await o.shown(0, 1, 4)).toBe('2')
    await o.set(0, 'D2', '(8.2)')
    expect([await held(o, 'D2'), await o.shown(0, 1, 4)]).toEqual(['-0.082', '3'])
  })

  test('a percentage of more than 15 digits keeps them', async () => {
    const o = await sheet()
    const list: [string, number][] = [['12.345678901234567%', 0.12345678901234567], ['98.3278426211%', 0.983278426211], ['33.33333333333333', 0.3333333333333333]]
    for (const [typed, want] of list) {
      await o.set(0, 'D1', typed)
      expect([typed, Number(await held(o, 'D1'))]).toEqual([typed, want])
    }
  })

  test('a day with its time', async () => {
    const o = await sheet()
    await o.set(0, 'D1', '2026-05-04 0:21')
    expect(await held(o, 'D1')).toBe(await held(o, 'A4'))
    await o.set(0, 'E1', '=MATCH(D1,A4:A4,0)')
    expect(await o.shown(0, 0, 4)).toBe('1')
  })

  test('a time rounded to the quarter of an hour', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: 40 }, (_, i) => [(32 + i) / 96])) }] }))
    await o.load(0)
    for (const f of ['MROUND(A1+1/720,1/96)', 'FLOOR(A1+1/720,1/96)', 'CEILING(A1-1/720,1/96)']) {
      await o.set(0, 'C1', `=MATCH(${f},A1:A40,0)`)
      expect([f, await o.shown(0, 0, 2)]).toEqual([f, '1'])
    }
  })

  /** the times from 0:00 on, ten minutes apart */
  const clock = (n: number) => Array.from({ length: n }, (_, i) => `${String(Math.floor(i / 6)).padStart(2, '0')}:${i % 6}0`)
  /** types `texts` into column F and gives the row where each is found in `list` */
  const found = async (o: Awaited<ReturnType<typeof openBook>>, texts: string[], list: string) => {
    await o.engine.call('xlsx.set', [0, texts.flatMap((input, r) => [{ r, c: 5, input }, { r, c: 6, input: `=MATCH(F${r + 1},${list},0)` }])])
    return Promise.all(texts.map(async (t, r) => [t, await o.shown(0, r, 6)]))
  }
  const each = (texts: string[]) => texts.map((t, i) => [t, String(i + 1)])
  const fill = (o: Awaited<ReturnType<typeof openBook>>, c: number, from: number, to: number) =>
    o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: c, r1: to - 1, c1: c }, src: { r0: 0, c0: c, r1: from - 1, c1: c }, dir: 'down', mode: 'series' }])

  test('dates and times of an .ods file', async () => {
    const times = clock(140)
    const ns = ['office', 'table', 'text'].map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`).join(' ')
    const cells = times.map((t) => `<table:table-row><table:table-cell office:value-type="date" office:date-value="2026-05-04T${t}:00"/><table:table-cell office:value-type="time" office:time-value="PT${t.replace(':', 'H')}M00S"/></table:table-row>`).join('')
    const file = await writeZip(new Map([
      ['mimetype', 'application/vnd.oasis.opendocument.spreadsheet'],
      ['content.xml', `<office:document-content ${ns} office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S">${cells}</table:table></office:spreadsheet></office:body></office:document-content>`],
    ]))
    const o = await openBook(new File([file], 'times.ods'))
    await o.load(0)
    const stamps = times.map((t) => `2026-05-04 ${t}`)
    expect(await found(o, stamps, 'A$1:A$140')).toEqual(each(stamps))
    expect(await found(o, times, 'B$1:B$140')).toEqual(each(times))
  })

  test('days with a time that a series made', async () => {
    const o = await sheet()
    const days = Array.from({ length: 28 }, (_, i) => `2026-06-${String(i + 1).padStart(2, '0')} 8:05`)
    const months = Array.from({ length: 12 }, (_, i) => `2026-${String(i + 1).padStart(2, '0')}-15 8:05`)
    for (const [c, list] of [clock(140).map((t) => `2026-05-04 ${t}`), days, months].entries()) {
      await o.engine.call('xlsx.set', [0, [0, 1].map((r) => ({ r, c, input: list[r] }))])
      await fill(o, c, 2, list.length)
      expect(await found(o, list, `${'ABC'[c]}$1:${'ABC'[c]}$${list.length}`)).toEqual(each(list))
    }
  })

  test('the same with empty cells between, and one between two seconds stays there', async () => {
    const o = await sheet()
    await o.engine.call('xlsx.set', [0, [{ r: 0, c: 3, input: '2026-05-04 0:10' }, { r: 2, c: 3, input: '2026-05-04 0:20' }]])
    await fill(o, 3, 4, 40)
    const list = clock(21).slice(1).map((t) => `2026-05-04 ${t}`)
    expect(await found(o, list, 'D$1:D$40')).toEqual(list.map((t, i) => [t, String(2 * i + 1)]))
    await o.engine.call('xlsx.set', [0, ['0:00:00', '0:00:01', '0:00:01'].map((t, r) => ({ r, c: 4, input: `2026-05-04 ${t}` }))])
    await fill(o, 4, 3, 4)
    expect(Number(await held(o, 'E4'))).toBe(Number((46146 + 5 / 3 / 86400).toPrecision(15)))
  })

  test('the dates of a .numbers file', () => {
    const start = (Date.UTC(2026, 4, 4) - Date.UTC(2001, 0, 1)) / 1000
    const all = Array.from({ length: 1440 }, (_, i) => i)
    expect(all.filter((i) => toSerial(start + i * 60) !== 46146 + i / 1440)).toEqual([])
  })
})
