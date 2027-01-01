/**
 * A hyphen and an apostrophe count for nothing in the order of texts, as in Excel: "Apostrophes (') and hyphens (-) are
 * ignored, with one exception: If two text strings are the same except for a hyphen, the text with the hyphen is sorted
 * last" (Microsoft: Sort data in a range or table in Excel), where a formula compares or looks up too (KB 212144).
 */
import { expect, test } from 'bun:test'
import { criterionTest } from '../src/core/xlsx/criteria'
import { compareText } from '../src/core/xlsx/formula/values'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

/** as Excel has them, A to Z */
const NAMES = [
  'Alan', 'Albert', 'Al-Khaddab', 'Alma', 'Coon', 'Coop', 'Co-op', 'Dalton', "D'Angelo", 'Davis', 'Oakley', 'Obama', "O'Brien", 'Olsen', 'Smith', 'Smithers', 'Smith-Jones', 'Smithson', 'Xavier', 'Xerox', 'X-ray',
]
/** the same texts, out of order */
const mixed = (list: string[]) => list.map((_, i) => list[(i * 8 + 3) % list.length])
const open = async (grid: (CellSpec | null)[][], tail = '') => openBook(await book({ sheets: [{ name: 'S', rows: rows(grid), tail }] }))
const column = (o: Opened, c: number, n: number, from = 0) => Promise.all(Array.from({ length: n }, (_, i) => o.shown(0, from + i, c)))
/** what formulas give */
const results = async (list: string[], formulas: string[]) => {
  const o = await open(list.map((n, i) => [n, i + 1]))
  for (const [i, f] of formulas.entries()) await o.set(0, `D${i + 1}`, `=${f}`)
  return column(o, 3, formulas.length)
}

test('a sort, in both directions: the rows stay whole', async () => {
  const list = mixed(NAMES)
  const o = await open([['Name', 'Row of'], ...list.map((n) => [n, `(${n})`])])
  const sort = (desc: boolean) => o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 1, c0: 0, r1: NAMES.length, c1: 1 }, col: 0, desc }])
  await sort(false)
  expect(await column(o, 0, NAMES.length, 1)).toEqual(NAMES)
  expect(await column(o, 1, NAMES.length, 1)).toEqual(NAMES.map((n) => `(${n})`))
  await sort(true)
  expect(await column(o, 0, NAMES.length, 1)).toEqual([...NAMES].reverse())
  await o.engine.call('xlsx.undo', [])
  await o.engine.call('xlsx.undo', [])
  expect(await column(o, 0, NAMES.length, 1)).toEqual(list)
})

test('texts that are the same without the signs: the one that has one where first the other has none is last', () => {
  for (const list of [
    // as `SORT` of Excel has them
    ['_4', '_4-', '_-4', '_-4-', '_44', '_-44', '_45', '_-45'],
    // the words of Microsoft's page on the word sort of Windows
    ['billet', 'bills', "bill's", 'cannot', 'cant', "can't", 'con', 'coop', 'co-op'],
    // letter case is none of it; of the two signs the hyphen is last
    ['été', 'ÉT-É', 'étés', 'x', "X'", 'x-', "x'y", 'X-Y'],
  ]) expect(list.slice().reverse().sort(compareText)).toEqual(list)
  // (in full width they are the same signs)
  expect([compareText('Co-op', 'co\uff0dOP'), compareText("o'x", 'O\uff07X')]).toEqual([0, 0])
})

test('formulas that compare', async () => {
  const cases: [string, string][] = [
    ['"10"<"-9"', 'TRUE'], ['"ab"<"-z"', 'TRUE'], ['"99"="-99"', 'FALSE'], ['"99"<"-99"', 'TRUE'],
    ['"co-op">"coop"', 'TRUE'], ['"co-op">"copy"', 'FALSE'], [`"o'brien"<"oakley"`, 'FALSE'],
    // (any other sign is before the digits and the letters)
    ['"a_z"<"ab"', 'TRUE'], ['"a.z"<"ab"', 'TRUE'],
    ['CONCAT(SORT({"b-a";"ab";"a-c";"aa"}))', 'aaaba-cb-a'],
    ['CONCAT(SORTBY({1;2;3},{"x-b";"xc";"xa"}))', '312'],
    ['COUNTIF(A1:A21,">Coop")', '15'], ['COUNTIF(A1:A21,"<=Co-op")', '7'],
    ['XMATCH("al-p",A1:A21,1)', '5'], ['XMATCH("al-p",A1:A21,-1)', '4'],
  ]
  expect(await results(NAMES, cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))
})

test.each([1, 2])('lookups that are not exact, in a list as Excel sorts it (%d times as long)', async (times) => {
  // (a range of 32 cells or more is searched by what was made of it once)
  const list = [...NAMES, ...(times > 1 ? NAMES.map((n) => `Z${n}`) : [])]
  const n = list.length
  const right = list.map((_, i) => String(i + 1))
  for (const f of ['VLOOKUP("?",$A$1:$B$#,2)', 'MATCH("?",$A$1:$A$#)', 'LOOKUP("?",$A$1:$A$#,$B$1:$B$#)', 'XMATCH("?",$A$1:$A$#,0,2)', 'XMATCH("?",$A$1:$A$#,1)']) {
    expect(await results(list, list.map((name) => f.replace('?', name).replaceAll('#', String(n))))).toEqual(right)
  }
  for (const f of ['MATCH("?",$A$1:$A$#,-1)', 'XMATCH("?",$A$1:$A$#,0,-2)']) {
    expect(await results([...list].reverse(), list.map((name) => f.replace('?', name).replaceAll('#', String(n))))).toEqual([...right].reverse())
  }
})

test('what is equal is as it was: a text with a sign is another text', async () => {
  const cases: [string, string][] = [['MATCH("co-op",A1:A21,0)', '7'], ['MATCH("coop",A1:A21,0)', '6'], ['MATCH("obrien",A1:A21,0)', '#N/A'], ['COUNTIF(A1:A21,"coop")', '1'], ['ROWS(UNIQUE(A1:A21))', '21']]
  expect(await results(NAMES, cases.map(([f]) => f))).toEqual(cases.map(([, v]) => v))
})

test('the list of a filter, and a condition of one', async () => {
  const o = await open([['Name'], ...mixed(NAMES).map((n) => [n])], `<autoFilter ref="A1:A${NAMES.length + 1}"/>`)
  expect(await o.engine.call('xlsx.filterValues', [0, 0])).toEqual({ values: NAMES, shown: null })
  const after = criterionTest({ custom: [{ op: 'greaterThan', val: 'Coop' }], and: false }, false)
  expect(NAMES.filter((n) => after(n, NaN))).toEqual(NAMES.slice(6))
})

test('one order, whatever the texts are and however they stood', () => {
  const PARTS = ['a', 'B', 'b', '-', "'", ' ', '_', '1', '20', 'é', 'e\u0301', 'ß', 'ss', 'đ', '\uff0d', '\u00ad', '\u2013', '中']
  let seed = 7
  const random = (n: number) => (seed = (seed * 1103515245 + 12345) % 2147483648) % n
  const list = Array.from({ length: 3000 }, () => Array.from({ length: random(6) }, () => PARTS[random(PARTS.length)]).join(''))
  const sorted = list.slice().sort(compareText)
  const again = list.slice().reverse().sort(compareText)
  expect(sorted.every((t, i) => compareText(t, again[i]) === 0)).toBe(true)
  // (none after another that it is before: what the searches by halves go by)
  for (let i = 0; i < 20000; i++) {
    const [x, y] = [random(sorted.length), random(sorted.length)].sort((p, q) => p - q)
    expect(compareText(sorted[x], sorted[y])).toBeLessThanOrEqual(0)
  }
})

test('beside a character that counts for nothing either, a soft hyphen or a mark of direction, no text goes round in a circle', () => {
  for (const nothing of ['\u00ad', '\u200e', '\u200b']) {
    expect(compareText(`O${nothing}'Brien`, `O'${nothing}Brien`)).toBe(0)
    // (every text of up to four of these)
    let all = ['']
    for (let n = 0; n < 4; n++) all = [...new Set(all.flatMap((t) => [t, ...['o', '-', "'", nothing].map((c) => t + c)]))]
    all.sort(compareText)
    expect(all.flatMap((x, i) => all.slice(i + 1).filter((y) => compareText(x, y) > 0 || compareText(y, x) < 0))).toEqual([])
  }
})
