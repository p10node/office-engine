/**
 * What formulas over one range share of it in a recalculation (#457): every value is the one that reading the cells
 * one by one gives, whatever changed, and a column of lookups costs no square of its length.
 */
import { describe, expect, test } from 'bun:test'
import { evaluateDynamic, evaluateFormula, FormulaError, parseFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { work } from '../src/core/xlsx/formula/kept'
import { T_BOOL, T_EMPTY, T_ERR, T_SST } from '../src/core/xlsx/workbook'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

type Opened = Awaited<ReturnType<typeof openBook>>
const model = (o: Opened) => (o.engine as any).xlsx.sheetsData.get(0)

/** the value of a cell as the formulas see it */
function value(o: Opened, r: number, c: number): Value {
  const row = model(o).rows[r]
  for (let k = 0; row && k < row.length; k += 4) {
    if (row[k] !== c) continue
    const [t, v] = [row[k + 1], row[k + 2]]
    return t === T_EMPTY ? null : t === T_SST ? (o.engine as any).xlsx.sst[v] : t === T_BOOL ? !!v : t === T_ERR ? new FormulaError(v) : v
  }
  return null
}

/**
 * Every formula of the first sheet holds what it gives when computed on its own from the cells as they are, with a
 * provider that keeps nothing: the values of a sheet without circular references.
 */
function expectAsRead(o: Opened) {
  const d = model(o)
  const provider: CellProvider = { value: (_s, r, c) => value(o, r, c), bounds: () => ({ rows: d.maxRow + 1, cols: d.maxCol + 1 }) }
  const wrong: string[] = []
  for (const [key, f] of d.formulas as Map<number, string>) {
    const [r, c] = [Math.floor(key / 16384), key % 16384]
    if (d.dynamic.has(key)) continue
    const want = evaluateFormula(f, { provider, r, c })
    const got = value(o, r, c)
    const same = want instanceof FormulaError ? got instanceof FormulaError && got.code === want.code : Object.is(got, want === null ? 0 : want)
    if (!same) wrong.push(`${f} (row ${r + 1}): ${String(got)} for ${String(want)}`)
  }
  expect(wrong).toEqual([])
}

/** values alike in one way or another */
const KEYS: CellSpec[] = [1, 2, 3, 10, 0.3, 0.1 + 0.2, 1.000000000000001, 1.111222233334444, 1.111222233334443, 1.11122223333444, 1111222233334444, 1111222233334440, '1111222233334444', '1', '1.0', 'a', 'A', 'ab', 'a*', 'é', 'É', 'đ', 'a b', '', true, false, 45000, -1, 0]
const TYPED = ['1', '2', '3', '10', '0.3', "'1", 'a', 'A', 'a*', 'é', 'đ', '', 'TRUE', 'FALSE', '#N/A', '=""', '45000']

const FORMULAS = (i: number) => [
  `MATCH(D${i},$A$1:$A$60,0)`,
  `VLOOKUP(D${i},$A$1:$B$60,2,FALSE)`,
  `XLOOKUP(D${i},$A$1:$A$60,$B$1:$B$60,"no",0,-1)`,
  `XMATCH(D${i},A:A,0,-1)`,
  `MATCH(D${i},$A$1:$A$60,1)`,
  `MATCH(D${i},$A$1:$A$60,-1)`,
  `XLOOKUP(D${i},$A$1:$A$60,$B$1:$B$60,"no",1)`,
  `XMATCH(D${i},$A$1:$A$60,-1,-1)`,
  `LOOKUP(D${i},$A$1:$B$60)`,
  `COUNTIF($A$1:$A$60,D${i})`,
  `SUMIF($A$1:$A$60,D${i},$B$1:$B$60)`,
  `SUMIFS($B$1:$B$60,$A$1:$A$60,D${i},$B$1:$B$60,">2")`,
  `COUNTIFS($A$1:$A$60,"="&D${i})`,
  `AVERAGEIF($E$1:$E$60,E${i},$B$1:$B$60)`,
  `RANK(B${i},$B$1:$B$60)`,
  `RANK.AVG(B${i},$B$1:$B$60,1)`,
  `LARGE($B$1:$B$60,${(i % 9) + 1})`,
  `PERCENTRANK($B$1:$B$60,B${i})`,
  `MEDIAN($B$1:$B$60)`,
  `B${i}/SUM($B$1:$B$60)`,
  `SUM($B$1:B${i})`,
  `AVERAGE($A$1:A${i})`,
  `MAX($B$1:B${i})`,
  `COUNTA($A$1:A${i})`,
  `COUNTIF($A$1:A${i},A${i})`,
]

/** seeded: numbers from 0 to 1 */
const random = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

async function mixed(seed: number) {
  const rnd = random(seed)
  const pick = <T>(a: T[]) => a[Math.floor(rnd() * a.length)]
  const all = FORMULAS(1).length
  const fam = [0, 1, 2, 3].map(() => Math.floor(rnd() * all))
  const grid: (CellSpec | null)[][] = Array.from({ length: 60 }, (_, i) => [
    pick(KEYS),
    Math.floor(rnd() * 20),
    null,
    pick(KEYS),
    pick(['x', 'y', 'z']),
    ...fam.map((k) => ({ f: FORMULAS(i + 1)[k] })),
  ])
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }], pr: '' }))
  // (compute everything, as the first edit of each input does)
  await o.engine.call('xlsx.set', [0, Array.from({ length: 60 }, (_, r) => ({ r, c: 3, input: pick(TYPED) }))])
  await o.engine.call('xlsx.set', [0, Array.from({ length: 60 }, (_, r) => ({ r, c: 1, input: String(Math.floor(rnd() * 20)) }))])
  await o.engine.call('xlsx.set', [0, Array.from({ length: 60 }, (_, r) => ({ r, c: 0, input: pick(TYPED) }))])
  return { o, rnd, pick }
}

describe('lookups and conditions over a range many formulas read', () => {
  test('every value is the one reading the cells gives, after edits, undo and rows moved', async () => {
    for (let seed = 1; seed <= 12; seed++) {
      const { o, rnd, pick } = await mixed(seed)
      expectAsRead(o)
      for (let n = 0; n < 6; n++) {
        await o.engine.call('xlsx.set', [0, [{ r: Math.floor(rnd() * 60), c: pick([0, 1, 3]), input: pick(TYPED) }]])
        expectAsRead(o)
      }
      await o.engine.call('xlsx.undo', [])
      expectAsRead(o)
      await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 59, c1: 4 }, col: 0 }])
      expectAsRead(o)
    }
  })

  test('texts read as dates are kept apart for the formulas that read the day first and the month first', async () => {
    // 40 texts, three times 5 December and five times 12 May 2026
    const cells = [...Array.from({ length: 40 }, () => '05/12/2026'), 46361, 46361, 46361, 46154, 46154, 46154, 46154, 46154]
    const first = ['COUNTIF($A$1:$A$48,46361)', 'SUMIF($A$1:$A$48,"05/12/2026",$B$1:$B$48)', 'COUNTIF($A$1:$A48,46361)']
    const grid: CellSpec[][] = cells.map((v, i) => [v, 1, ...first.flatMap((f) => (i % 2 ? [f, `${f}+0*MONTH("25/12/2026")`] : [`${f}+0*MONTH("25/12/2026")`, f]).map((x) => ({ f: x })))])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }], pr: '' }))
    await o.engine.call('xlsx.set', [0, [{ r: 0, c: 1, input: '2' }, { r: 0, c: 0, input: "'5/12/2026" }]])
    expectAsRead(o)
    expect([2, 3, 4, 5].map((c) => value(o, 47, c))).toEqual([3, 43, 46, 44])
  })

  test('a lookup of each of an array gives what it gives without what is shared', async () => {
    const formulas = [
      'LOOKUP(D1:D60,$A$1:$B$60)', 'LOOKUP(D1:D60,$A$1:$A$60,$B$1:$B$60)', 'MATCH(D1:D60,$A$1:$A$60,0)', 'MATCH(D1:D60,$A$1:$A$60,-1)',
      'INDEX($A$1:$B$60,MATCH(D1:D60,$A$1:$A$60,0),{1,2})', 'INDEX($B$1:$B$60,B1:B60+1)',
    ]
    for (let seed = 1; seed <= 6; seed++) {
      const { o, rnd, pick } = await mixed(seed)
      const d = model(o)
      const provider: CellProvider = { value: (_s, r, c) => value(o, r, c), bounds: () => ({ rows: d.maxRow + 1, cols: d.maxCol + 1 }) }
      // (each in its own columns, to the right of all there is)
      for (const [i, f] of formulas.entries()) await o.engine.call('xlsx.set', [0, [{ r: 0, c: 12 + i * 3, input: `=${f}` }]])
      for (let n = 0; n < 4; n++) {
        await o.engine.call('xlsx.set', [0, [{ r: Math.floor(rnd() * 60), c: pick([0, 1, 3]), input: pick(TYPED) }]])
        for (const [i, f] of formulas.entries()) {
          const want = evaluateDynamic(parseFormula(f), { provider, r: 0, c: 12 + i * 3 })
          const got = want.map((row, r) => row.map((_, c) => value(o, r, 12 + i * 3 + c)))
          const said = (v: Value) => (v instanceof FormulaError ? v.code : (v ?? 0))
          expect([f, got.map((row) => row.map(said))]).toEqual([f, want.map((row) => row.map(said))])
        }
      }
    }
  })

  test('a looked-up column that is computed in the same recalculation, above and below what looks it up', async () => {
    const grid: CellSpec[][] = Array.from({ length: 40 }, (_, i) => [
      { f: `MATCH(${i + 1}*2,$B$1:$B$40,0)` },
      { f: `D$1*${40 - i}` },
      { f: `SUMIF($B$1:$B$40,D$1*${i + 1},$B$1:$B$40)+COUNTIF($E$1:$E$40,D$1)` },
    ])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    for (const [ref, input] of [['D1', '2'], ['D1', '1'], ['D1', '2'], ['E7', '2']]) {
      await o.set(0, ref, input)
      expectAsRead(o)
    }
    expect(await o.shown(0, 0, 0)).toBe('40')
  })

  test('a range a spill fills, and a table wider than the blocks kept for sums', async () => {
    const wide = Array.from({ length: 40 }, (_, i) => [i + 1, ...Array.from({ length: 30 }, (_, c) => (i + 1) * 100 + c)])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(wide) }] }))
    await o.engine.call('xlsx.set', [0, Array.from({ length: 40 }, (_, r) => ({ r, c: 32, input: `=VLOOKUP(${40 - r},$A$1:$AE$40,31,FALSE)` }))])
    await o.engine.call('xlsx.set', [0, Array.from({ length: 40 }, (_, r) => ({ r, c: 33, input: `=MATCH(${r + 1},$AJ$1:$AJ$40,0)` }))])
    for (const input of ['40', '10', '0', '25']) {
      await o.set(0, 'AI1', input)
      await o.set(0, 'AJ1', '=SEQUENCE(AI1)')
      expect(await o.shown(0, 0, 32)).toBe('4029')
      expect(await o.shown(0, 24, 33)).toBe(Number(input) >= 25 ? '25' : '#N/A')
    }
    await o.set(0, 'AE1', '7')
    expect(await o.shown(0, 39, 32)).toBe('7')
  })

  test('a number that is not finite is above every other, as when the range is read for each formula', async () => {
    const cell = (i: number) => `<c r="A${i + 1}"><v>${i ? i + 4 : '1e999'}</v></c>`
    const found = (i: number) =>
      i < 3 ? `<c r="C${i + 1}"><f>MATCH(1,$A$1:$A$40,1)+0*$D$1</f></c><c r="E${i + 1}"><f>MATCH(10,$A$1:$A$40,1)+0*$D$1</f></c>` : ''
    const xml = Array.from({ length: 40 }, (_, i) => `<row r="${i + 1}">${cell(i)}${found(i)}</row>`).join('')
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: xml }] }))
    await o.set(0, 'D1', '1')
    for (const r of [0, 1, 2]) expect([await o.shown(0, r, 2), await o.shown(0, r, 4)]).toEqual(['#N/A', '7'])
  })

  test('the list of a cell whose source is a formula follows what the formula reads', async () => {
    const data = Array.from({ length: 40 }, (_, i) => [i + 1, i < 3 ? 1 : 0])
    const tail =
      '<dataValidations count="1"><dataValidation type="list" sqref="D1:D9"><formula1>OFFSET($A$1,0,0,COUNTIF($B$1:$B$40,1),1)</formula1></dataValidation></dataValidations>'
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(data), tail }] }))
    const items = async () => ((await o.engine.call('xlsx.listValues', [0, 0, 3])) as { values: string[] }).values
    expect(await items()).toEqual(['1', '2', '3'])
    await o.set(0, 'B4', '1')
    expect(await items()).toEqual(['1', '2', '3', '4'])
    await o.engine.call('xlsx.undo', [])
    expect(await items()).toEqual(['1', '2', '3'])
  })

  test('running ranges of many lengths, asked in no order, over one column and over several', async () => {
    const rnd = random(7)
    const pick = <T>(a: T[]) => a[Math.floor(rnd() * a.length)]
    const of = ['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA']
    // (long enough for totals to be marked several times over, one column wide and five)
    const grid: CellSpec[][] = Array.from({ length: 300 }, (_, i) => [
      pick<CellSpec>([1.5, -2, 0.1, 1e15, 3, 'a', true]),
      Math.floor(rnd() * 100) / 7,
      0.3,
      -i,
      pick<CellSpec>(['', 2]),
      { f: `${of[i % 6]}($A$1:A${1 + ((i * 131) % 300)})` },
      { f: `${of[(i + 1) % 6]}($A$1:E${1 + ((i * 89) % 300)})` },
      { f: `COUNTIF($A$1:A${1 + ((i * 71) % 300)},">"&D${i + 1})` },
    ])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    for (const [ref, input] of [['B2', '5'], ['A150', 'x'], ['A150', '7']]) {
      await o.set(0, ref, input)
      expectAsRead(o)
    }
  })

  test('a list read before two sheets change places is read anew', async () => {
    const column = (n: number) => rows(Array.from({ length: 40 }, (_, i) => [i < n ? 1 : 0]))
    const source = 'OFFSET($A$1,0,0,COUNTIF(One!$A$1:$A$40,1)*10+COUNTIF(Two!$A$1:$A$40,1),1)'
    const tail = `<dataValidations count="1"><dataValidation type="list" sqref="D1:D9"><formula1>${source}</formula1></dataValidation></dataValidations>`
    const data = rows(Array.from({ length: 40 }, (_, i) => [i + 1]))
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: data, tail }, { name: 'One', rows: column(1) }, { name: 'Two', rows: column(3) }] }))
    const items = async () => ((await o.engine.call('xlsx.listValues', [0, 0, 3])) as { values: string[] }).values.length
    // (the second reading is the one kept)
    expect([await items(), await items()]).toEqual([13, 13])
    await o.engine.call('xlsx.bookOp', [{ op: 'move', from: 2, to: 1 }])
    expect(await items()).toBe(13)
  })

  test('a lookup column in its own range and running totals over errors give the same after every edit', async () => {
    // circular: column C sums itself, so its cells show 0, whatever was computed before
    const grid: CellSpec[][] = Array.from({ length: 40 }, (_, i) => [i + 1, { f: `MATCH(A${i + 1},$A$1:$B$40,0)` }, { f: `SUM($C$1:C${i + 1})` }, { f: `SUM($A$1:A${i + 1})` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    await o.set(0, 'A1', '5')
    expect(await o.shown(0, 39, 2)).toBe('0')
    expect(await o.shown(0, 39, 3)).toBe('824')
    await o.set(0, 'A38', '#DIV/0!')
    expect([await o.shown(0, 36, 3), await o.shown(0, 37, 3), await o.shown(0, 39, 3)]).toEqual(['707', '#DIV/0!', '#DIV/0!'])
    await o.engine.call('xlsx.undo', [])
    expect(await o.shown(0, 39, 3)).toBe('824')
  })
})

describe('the work of a column of formulas over one range', () => {
  // counted, not timed: reading or walking the range for each formula is `n * n` of it, a few times over is linear
  const n = 600

  /** what `run` costs */
  async function counted(run: () => Promise<unknown>) {
    for (const k of Object.keys(work) as (keyof typeof work)[]) work[k] = 0
    await run()
    return { ...work }
  }

  async function open(grid: (CellSpec | null)[][], extra: { tail?: string; styles?: string } = {}) {
    const { styles, ...sheet } = extra
    const o = await openBook(await book({ ...(styles ? { styles } : {}), sheets: [{ name: 'S', rows: rows(grid), ...sheet }] }))
    await o.set(0, 'Z1', '1')
    return o
  }

  const set = (o: Opened, r: number, c: number, input: string) => o.engine.call('xlsx.set', [0, [{ r, c, input }]])

  const cases: [string, (i: number) => string, number][] = [
    ['MATCH', (i) => `MATCH(D${i},$A$1:$A$${n},0)`, 0],
    ['VLOOKUP', (i) => `VLOOKUP(D${i},$A$1:$B$${n},2,FALSE)`, 0],
    ['XLOOKUP, approximate', (i) => `XLOOKUP(D${i},$A$1:$A$${n},$B$1:$B$${n},"",1)`, 0],
    ['MATCH, sorted data', (i) => `MATCH(D${i},$A$1:$A$${n},1)`, 0],
    ['COUNTIF', (i) => `COUNTIF($A$1:$A$${n},D${i})`, 0],
    ['SUMIF of few keys', (i) => `SUMIF($B$1:$B$${n},MOD(D${i},7),$A$1:$A$${n})`, 0],
    ['RANK', (i) => `RANK(B${i},$B$1:$B$${n})`, 1],
    ['a share of a total', (i) => `B${i}/SUM($B$1:$B$${n})`, 1],
    ['a running total', (i) => `SUM($B$1:B${i})`, 1],
    ['a running count', (i) => `COUNTIF($B$1:B${i},B${i})`, 1],
  ]

  test.each(cases)('%s reads and searches the range once for all', async (_name, f, col) => {
    const o = await open(Array.from({ length: n }, (_, i) => [i + 1, (i * 7919) % 1009, { f: f(i + 1) }, n - i]))
    const w = await counted(() => set(o, 0, col, '5'))
    expect(w.read).toBeLessThan(8 * n)
    expect(w.walked).toBeLessThan(40 * n)
    // (but the first few, which read the cells themselves)
    expect(w.served).toBeGreaterThan(n - 50)
  })

  /** `lengths` sums from every row, of `h` cells and one more each, over a column computed as they ask for it */
  const sums = (rowsIn: number, h: number, lengths: number) =>
    Array.from({ length: rowsIn }, (_, i) => [{ f: `$Z$1+${i + 1}` }, ...Array.from({ length: lengths }, (_, m) => ({ f: `SUM(A${i + 1}:A${i + h + m})+0*$Z$1` })), ...Array(12 - lengths).fill(null)])

  test('ranges of a few lengths from every row are read one by one and nothing is held for them', async () => {
    const o = await open(sums(n, 40, 3))
    const w = await counted(() => set(o, 0, 25, '2'))
    expect(w.runs).toBe(0)
  })

  test('a value stored looks at the running ranges near it, not at all of them', async () => {
    const many = 1500
    const o = await open(sums(many, 40, 9))
    const w = await counted(() => set(o, 0, 25, '2'))
    expect(w.runs).toBeGreaterThan(many - 100)
    expect(w.met).toBeLessThan(200 * many)
  })

  test('what running ranges hold is bounded, and what is past the bound is read cell by cell', async () => {
    const o = await open(sums(n, 40, 9))
    ;(o.engine as any).xlsx.calc.limit = 20_000
    const w = await counted(() => set(o, 0, 25, '2'))
    // short runs have a quarter of the bound: their cells, their marks and what each run costs are all charged to it
    expect(w.runs).toBeGreaterThan(5)
    expect(w.charged).toBeLessThanOrEqual(5_000)
    expect(w.listed + w.marks + w.runs * 128).toBeLessThanOrEqual(5_000)
    expectAsRead(o)
  })

  const STYLES =
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'

  test.each([
    ['COUNTIF', `COUNTIF($A$1:$A$${n},A1)&gt;1`],
    ['MATCH', `ISNUMBER(MATCH(A1,$B$1:$B$${n},0))`],
    ['SUMIF', `SUMIF($B$1:$B$${n},B1,$A$1:$A$${n})&gt;0`],
  ])('a conditional format rule with %s judged over every row reads the range once for all', async (_name, f) => {
    const data = Array.from({ length: n }, (_, i) => [i + 1, (i * 7919) % 1009])
    const tail = `<conditionalFormatting sqref="A1:A${n}"><cfRule type="expression" dxfId="0" priority="1"><formula>${f}</formula></cfRule></conditionalFormatting>`
    const o = await open(data, { tail, styles: STYLES })
    const w = await counted(() => o.engine.call('xlsx.block', [0, 0, n, true]))
    expect(w.served).toBeGreaterThan(n - 50)
    expect(w.read).toBeLessThan(8 * n)
    expect(w.walked).toBeLessThan(20 * n)
  })

  test('values typed into cells whose list is a formula over the whole column read it once for all', async () => {
    const data = Array.from({ length: n }, (_, i) => [i + 1, (i * 7919) % 1009])
    const tail = `<dataValidations count="1"><dataValidation type="list" sqref="D1:D${n}"><formula1>OFFSET($A$1,0,0,COUNTIF($B$1:$B$${n},1)+3,1)</formula1></dataValidation></dataValidations>`
    const o = await open(data, { tail })
    const cells = Array.from({ length: n / 4 }, (_, r) => ({ r, c: 3, input: '2' }))
    const w = await counted(() => o.engine.call('xlsx.set', [0, cells]))
    expect(await o.shown(0, n / 4 - 1, 3)).toBe('2')
    expect(w.read).toBeLessThan(8 * n)
  })
})
