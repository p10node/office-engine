/**
 * What the rules that count and average cells make of errors, patterns and the forms of a letter (#1730): Duplicate and
 * Unique Values, above / below average, top 10. What is expected here was measured in Excel.
 */
import { describe, expect, spyOn, test } from 'bun:test'
import { Texts } from '../src/core/xlsx/cond-count'
import type { BlockOut } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="2"><xf/><xf fontId="0" applyFont="1"/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
const NA: CellSpec = { f: 'NA()', v: '#N/A' }
const DIV: CellSpec = { f: '1/0', v: '#DIV/0!' }
const NONE: CellSpec = { f: '""', v: '' }

async function open(values: (CellSpec | null)[], rule: string, sqref = `A1:A${values.length}`): Promise<Opened> {
  const xml = rows(values.map((v) => [v])).replace(/ t="str">(<f>[^<]*<\/f><v>#)/g, ' t="e">$1')
  return openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: xml, tail: `<conditionalFormatting sqref="${sqref}"><cfRule priority="1" dxfId="0" ${rule}/></conditionalFormatting>` }] }))
}
/** the rows (from 1) whose cell in column A the rule colours */
async function hit(o: Opened, n = 20): Promise<number[]> {
  const b = (await o.engine.call('xlsx.block', [0, 0, n, true])) as BlockOut
  return b.rows.filter((r) => (r.cf ?? []).some(([c0, , look]) => c0 === 0 && look.css?.background)).map((r) => r.r + 1)
}
const TWICE = 'type="duplicateValues"'
const ONCE = 'type="uniqueValues"'
/** the rows of A1:A8 that are there more than once, and those that are there once */
const counted = async (values: (CellSpec | null)[]) => [await hit(await open(values, TWICE, 'A1:A8')), await hit(await open(values, ONCE, 'A1:A8'))]

type Case = [values: (CellSpec | null)[], twice: number[], once: number[]]
const all = async (cases: Case[]) => {
  for (const [values, ...want] of cases) expect([values, ...(await counted(values))]).toEqual([values, ...want])
}

describe('Duplicate and Unique Values', () => {
  test('the column of the issue', () => all([[[NA, NA, 'a*', 'abc', 'Straße', 'STRASSE', 'x', 'y'], [1, 2, 3, 5, 6], [4, 7, 8]]]))

  test('an error is a value, each kind its own', async () => {
    await all([
      [[NA, DIV, NA, null, 5], [1, 3], [2, 5]],
      [[NA], [], [1]],
      // (the name of an error is a text)
      [[NA, '#N/A'], [], [1, 2]],
    ])
    const o = await open([DIV, 4], TWICE)
    expect(await hit(o)).toEqual([])
    await o.set(0, 'A2', '=1/0')
    expect(await hit(o)).toEqual([1, 2])
  })

  test('a text with a wildcard counts the texts it fits, itself among them', () =>
    all([
      [['a*', 'a*c', 'abc', 'zz'], [1, 2], [3, 4]],
      [['a?', 'ab', 'cd'], [1], [2, 3]],
      [['a?', 'abc'], [], [1, 2]],
      [['*b', 'ab', 'b'], [1], [2, 3]],
      [['a*b*c', 'aXbYc'], [1], [2]],
      [['*', 'abc'], [1], [2]],
      [['**', 'q', 'r'], [1], [2, 3]],
      [['a*', 'A*'], [1, 2], []],
      [['a*', 'a\nb'], [1], [2]],
      // a text of digits is a text for it, a number, TRUE or an error is none
      [['1*', '1', '12'], [1], [2, 3]],
      [['*', 1, true, NA], [], [1, 2, 3, 4]],
    ]))

  test('`~` is a sign of a pattern, in a text that is one', () =>
    all([
      [['a~*', 'a*'], [2], [1]],
      // (it does not even fit itself: neither)
      [['a~*', 'a~*'], [], []],
      [['a~*', 'abc'], [], [2]],
      [['~*', '*'], [2], [1]],
      // before another character it is none, and says nothing
      [['*~', 'x~'], [1], [2]],
      [['*~', 'x'], [1], [2]],
      [['~*~', '*~'], [2], []],
      [['~~*', '~x'], [1], [2]],
      [['a~b', 'ab'], [], [1, 2]],
    ]))

  test('`<` and `=` are no signs of a comparison; a pattern of more than 255 characters fits nothing', () =>
    all([
      [['<5', 1, 2], [], [1, 2, 3]],
      [['=a', 'a'], [], [1, 2]],
      [['a'.repeat(254) + '*', 'a'.repeat(300)], [1], [2]],
      [['a'.repeat(255) + '*', 'a'.repeat(300)], [], [2]],
    ]))

  test('texts that differ in the form of a letter only are the same, those with another accent are not', async () => {
    for (const [a, b] of [['ß', 'SS'], ['ẞ', 'ss'], ['ﬁ', 'fi'], ['Ａ', 'a'], ['x²', 'x2'], ['ア', 'あ'], ['ｱ', 'ア'], ['e\u0301', 'É'], ['ς', 'Σ'], ['Ⅳ', 'iv'], ['a\u00adb', 'ab'], ['a\u200bb', 'ab'], ['a\u00a0b', 'a b'], ['Đường', 'đƯỜNG']]) await all([[[a, b], [1, 2], []]])
    for (const [a, b] of [['é', 'e'], ['ö', 'oe'], ['æ', 'ae'], ['ı', 'i'], ['İ', 'i'], ['đ', 'd'], ['þ', 'th'], ['a\tb', 'a b'], ['①', '1'], ['é', 'è']]) await all([[[a, b], [], [1, 2]]])
  })

  test('a pattern takes them character by character', () =>
    all([
      [['a?c', 'aßc'], [1], [2]],
      [['a??c', 'aßc'], [], [1, 2]],
      [['ß*', 'ssx'], [], [1, 2]],
      [['Ａ*', 'abc'], [1], [2]],
      [['é*', 'e\u0301a'], [], [1, 2]],
    ]))

  test('characters that are not seen count at the end of a text only, one as good as another', async () => {
    const ends = ['\u200b', '\u00ad', '\u200d', '\u200f', '\u2060', '\ufeff', '\ufe0f', '\u202a']
    for (const x of ends) {
      await all([
        [[`abc${x}`, 'abc'], [], [1, 2]],
        [[`abc${x}`, 'ABC\u200b'], [1, 2], []],
        [[`abc${x}`, 'abc\u200b\u200b'], [], [1, 2]],
        [[`${x}a${x}bc`, 'abc'], [1, 2], []],
      ])
    }
    // the fillers of Hangul are letters wherever they stand, U+3164 and U+FFA0 the same one
    for (const x of ['\u115f', '\u3164', '\uffa0']) await all([[[`a${x}b`, 'ab'], [], [1, 2]], [[`ab${x}`, 'ab'], [], [1, 2]], [[`ab${x}`, 'ab\u200b'], [], [1, 2]]])
  })

  test('a wide `＊`, `？` or `～` is no wildcard: a pattern takes it for the character itself', () =>
    all([
      [['＊?', 'ab'], [], [1, 2]],
      [['＊?', '＊x'], [1], [2]],
      [['＊?', '*x'], [1], [2]],
      [['?＊', 'x*'], [1], [2]],
      [['？*', 'b'], [], [1, 2]],
      [['～*', '~x'], [1], [2]],
      [['～*', 'ab'], [], [1, 2]],
    ]))

  test('a no-break space beside a number makes it a text', () => all([[[1, '1\u00a0'], [], [1, 2]], [[1, '1\ufeff'], [], [1, 2]], [[1, ' 1 '], [1, 2], []]]))

  test('an empty text is one more of the empty cells of the range, which are not coloured themselves', async () => {
    await all([
      [[NONE, 1, 2, 3, 4, 5, 6], [1], [2, 3, 4, 5, 6, 7]],
      [[NONE, 1, 2, 3, 4, 5, 6, 7], [], [1, 2, 3, 4, 5, 6, 7, 8]],
      [[0, NONE], [2], [1]],
      [['?*', NONE, 'a'], [1, 2], [3]],
    ])
    // cells that have a format and no value, which are not asked about at all
    const warn = spyOn(console, 'warn')
    await all([[[{ s: 1 }, { s: 1 }, 5], [], [3]]])
    expect(warn).not.toHaveBeenCalled()
    warn.mockRestore()
  })
})

test('a cell in two of the ranges of a rule counts twice', async () => {
  const at = (rule: string) => open([1, 2, 5, 10], rule, 'A1:A4 A4')
  expect(await hit(await at(TWICE))).toEqual([4])
  expect(await hit(await at(ONCE))).toEqual([1, 2, 3])
  expect(await hit(await at('type="top10" rank="2"'))).toEqual([4])
  // (the average is 5.6)
  expect(await hit(await at('type="aboveAverage"'))).toEqual([4])
})

describe('above and below average', () => {
  const above = 'type="aboveAverage"'
  const below = 'type="aboveAverage" aboveAverage="0"'
  const values = [1, 1, 1, 1, 9]

  test('an error in the range: the average is that of the numbers, a deviation there is none', async () => {
    expect(await hit(await open([...values, NA], above))).toEqual([5])
    expect(await hit(await open(values, `${above} stdDev="1"`))).toEqual([5])
    const o = await open([...values, NA], `${above} stdDev="1"`)
    expect(await hit(o)).toEqual([])
    await o.set(0, 'A6', '1')
    expect(await hit(o)).toEqual([5])
  })

  test('a value just so many deviations away is far enough; equal values are neither above nor below', async () => {
    // the average is 5, the deviation 1
    expect(await hit(await open([4, 6], `${above} stdDev="1"`))).toEqual([2])
    expect(await hit(await open([4, 6], `${below} stdDev="1"`))).toEqual([1])
    expect(await hit(await open([5, 5, 5], `${above} stdDev="1"`))).toEqual([1, 2, 3])
    const same = Array(6).fill(0.7)
    expect(await hit(await open(same, above))).toEqual([])
    expect(await hit(await open(same, below))).toEqual([])
    expect(await hit(await open(same, `${above} equalAverage="1"`))).toEqual([1, 2, 3, 4, 5, 6])
  })
})

describe('many patterns in a long column', () => {
  const list = async (values: string[], rule = TWICE) => hit(await open(values, rule), values.length)
  const each = (n: number, text: (i: number) => string) => Array.from({ length: n }, (_, i) => text(i))

  test('one is counted once, not again for every cell', async () => {
    const n = 30_000
    const t = performance.now()
    const got = await list(each(n, (i) => (i === 5 ? 'item 2999?' : `item ${i % (n - 5)}`)))
    // (5 texts twice, and the pattern, which fits ten)
    expect(got).toEqual([1, 2, 3, 4, 5, 6, ...[4, 3, 2, 1, 0].map((i) => n - i)])
    expect(performance.now() - t).toBeLessThan(3000)
  })

  test('a question in every row, and a size: only what begins or ends as they do is tried', async () => {
    const n = 20_000
    const t = performance.now()
    // (row 8 fits those of 19907, 19917 …)
    expect(await list(each(n, (i) => (i === 7 ? 'What is the price of item 199?7?' : `What is the price of item ${i}?`)))).toEqual([8])
    // (`17*88 mm` fits `170*88 mm`)
    expect(await list(each(n, (i) => `${i}*88 mm`))).toEqual(each(1999, () => '').map((_, i) => i + 2))
    // (and what tells these apart is their end)
    expect(await list(each(n, (i) => (i === 9 ? 'Size X of item 19990' : `Size ? of item ${i}`)))).toEqual([19991])
    expect(performance.now() - t).toBeLessThan(6000)
  })

  test('past a number of texts tried a pattern counts as a text like others, whichever cell is asked first', async () => {
    // all of them begin and end alike: each of n patterns would have to try n texts
    const t = performance.now()
    const texts = (n: number) => each(n, (i) => (i === 1 ? '* 7? *' : i === 2 ? '* 9 *' : `* ${i} *`))
    // 9,000,000 in all: `* 7? *` fits `* 70 *`
    const few = texts(3000)
    expect(await list(few)).toEqual([2, 3, 10])
    // 16,000,000, and 2,500 for each: `* 70 *` is behind them, so only the text that is there twice is
    const many = texts(4000)
    expect(await list(many)).toEqual([3, 10])
    const o = await open(many, TWICE)
    const late = (await o.engine.call('xlsx.block', [0, 3900, 4000, true])) as BlockOut
    expect(late.rows.filter((r) => r.cf?.length)).toEqual([])
    expect(await hit(o, 4000)).toEqual([3, 10])
    expect((await list(many, ONCE)).length).toBe(3998)
    expect(performance.now() - t).toBeLessThan(6000)
  })
})

test('a long text that stands in every row is held once', () => {
  // (a file of 16 KB can say so: once for each row it was hundreds of megabytes)
  const long = 'Ab'.repeat(16_000)
  const texts = new Texts(['*x', '*b', ...new Array<string>(100_000).fill(long)])
  const held = JSON.stringify(texts).length
  expect([texts.fit('*x'), texts.fit('*b'), texts.fit('a*')]).toEqual([1, 2, 2])
  expect(held).toBeLessThan(4 * long.length)
})
