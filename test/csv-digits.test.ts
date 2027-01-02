/** A number with many digits is read from a text file as the number it is, and written to one with its digits (#655 #658). */
import { describe, expect, test } from 'bun:test'
import { fieldValue } from '../src/core/convert'
import { Engine } from '../src/core/worker/engine'
import { book, rows as xmlRows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const enc = (s: string) => new TextEncoder().encode(s)

async function open(src: Blob | Uint8Array, name?: string) {
  const engine = new Engine(() => {})
  const info = await engine.open(src, name ? { name } : {})
  return { engine, info }
}

/** the shown text of the cells of a sheet, by rows */
async function shown(engine: Engine, sheet = 0, rows = 50): Promise<string[][]> {
  await engine.call('xlsx.load', [sheet])
  await sleep(30)
  const block: any = await engine.call('xlsx.block', [sheet, 0, rows])
  return block.rows.map((row: any) => row.cells.map((c: any) => c[1]))
}

/** reads the sheet to its end */
async function loaded(engine: Engine, sheet = 0) {
  await engine.call('xlsx.load', [sheet])
  for (let i = 0; i < 500 && !(engine as any).xlsx.sheetsData.get(sheet)?.done; i++) await sleep(10)
}

/** the values of a sheet as the model holds them: [type, value] by cell */
async function values(engine: Engine, sheet = 0): Promise<string[]> {
  await loaded(engine, sheet)
  const wb = (engine as any).xlsx
  const out: string[] = []
  wb.sheetsData.get(sheet).rows.forEach((row: unknown[] | undefined, r: number) => {
    for (let k = 0; row && k < row.length; k += 4) out.push(`${r}:${row[k]}:${row[k + 1]}:${JSON.stringify(row[k + 2])}`)
  })
  return out
}

const exported = async (engine: Engine, sep = ',', sheet = 0) => (await ((await engine.call('xlsx.text', [sheet, sep])) as Blob).text()).replace(/^\uFEFF/, '')

describe('a number with many digits (#655)', () => {
  test('decimals and exponents that a double holds are numbers', () => {
    for (const [field, value] of [
      ['43.46666666666667', 43.46666666666667],
      ['0.33333333333333331', 1 / 3],
      ['0.3333333333333333', 1 / 3],
      ['0.0000000000000125', 1.25e-14],
      ['123456789012345.00', 123456789012345],
      ['-1.2345678901234567E+19', -12345678901234567000],
    ] as const)
      expect([field, fieldValue(field)]).toEqual([field, value])
  })

  test('codes, and numbers of more digits than a double keeps, stay text', () => {
    for (const field of ['4111111111111111', '9007199254740993', '+1234567890123456', '1234567890123456.78', '0.1234567890123456789', '4111111111111111.00', '007', '00.5', '100000000000000000000.5']) expect([field, fieldValue(field)]).toEqual([field, null])
  })

  test('the same with a decimal comma', () => {
    expect(fieldValue('1,5E-05', true)).toBe(1.5e-5)
    expect(fieldValue('1,2E+06', true)).toBe(1.2e6)
    expect(fieldValue('43,46666666666667', true)).toBe(43.46666666666667)
    expect(fieldValue('1234567890123456,78', true)).toBeNull()
    expect(fieldValue('1,5E-05')).toBeNull()
  })

  test('SUM of such a column counts every cell', async () => {
    const { engine } = await open(enc('name,rate\na,43.46666666666667\nb,12.5\nc,0.333333333333333\n'), 'rates.csv')
    await loaded(engine)
    await engine.call('xlsx.set', [0, [{ r: 0, c: 3, input: '=SUM(B2:B4)' }]])
    expect(Number((await shown(engine))[0].at(-1))).toBeCloseTo(56.3, 8)
  })
})

/** a seeded random stream in [0, 1) */
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

describe('the export reads back (#658)', () => {
  test('a number in a Text cell, and very small or large ones, keep their digits', async () => {
    const { engine } = await open(enc('name,account\nA,179099012345\nB,1234567.891234\nC,123456789012345\nD,1.23456789012e-10\nE,6.02214076e23\n'), 'accounts.csv')
    await loaded(engine)
    await engine.call('xlsx.format', [0, { r0: 1, c0: 1, r1: 3, c1: 1 }, { numFmt: '@' }])
    expect((await exported(engine)).split('\r\n').slice(1, 6)).toEqual(['A,179099012345', 'B,1234567.891234', 'C,123456789012345', 'D,1.23456789012E-10', 'E,6.02214076E+23'])
  })

  test('a number has all its digits, without the noise of a sum: one a formula gives, and one a text file wrote with 16 or 17', async () => {
    const { engine } = await open(enc('43.46666666666667,0.33333333333333331,9007199254740993.5,1234567890123456\n'), 'a.csv')
    await loaded(engine)
    await engine.call('xlsx.set', [0, [{ r: 1, c: 0, input: '=0.1+0.2' }, { r: 1, c: 1, input: '=1/3' }]])
    expect(await exported(engine)).toBe('43.46666666666667,0.3333333333333333,9007199254740993.5,1234567890123456\r\n0.3,0.3333333333333333,,\r\n')
  })

  test('every number of a text file is written as it was, however many there are, also sorted and moved', async () => {
    const random = lcg(3)
    const lines = Array.from({ length: 5000 }, (_, i) => `${random() + i},${random() * 1000}`)
    const { engine } = await open(enc(lines.join('\n') + '\n'), 'a.csv')
    await loaded(engine)
    expect((await exported(engine)).split('\r\n').slice(0, -1)).toEqual(lines)
    await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
    await engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 1, c0: 0, r1: 5000, c1: 1 }, col: 1, asc: true } as never])
    expect((await exported(engine)).split('\r\n').slice(1, -1).sort()).toEqual([...lines].sort())
  })

  test('random numbers, codes and texts: exported and read again, the same values, whole numbers of up to 15 digits as numbers', async () => {
    const random = lcg(7)
    const int = (n: number) => Math.floor(random() * n)
    const bits = new DataView(new ArrayBuffer(8))
    const anyDouble = () => {
      for (;;) {
        bits.setUint32(0, int(2 ** 32))
        bits.setUint32(4, int(2 ** 32))
        const x = bits.getFloat64(0)
        // (subnormals keep fewer digits than are written for them)
        if (Number.isFinite(x) && (x === 0 || Math.abs(x) > 1e-300)) return x || 0
      }
    }
    const number = () => [anyDouble(), (int(2e6) - 1e6) / 100, int(1e9) * 10 ** int(14), random() * 10 ** (int(40) - 20), int(100) / 3][int(5)]
    const text = () => Array.from({ length: 1 + int(12) }, () => ['a', ' ', '"', ',', ';', '\n', 'é', 'x', '\t', '.', '\u001d'][int(11)]).join('')
    const code = () => ['007', '00' + int(1e6), '4111111111111111', `${int(100)}-${int(100)}`, 'A' + int(1000)][int(5)]
    const grid = Array.from({ length: 800 }, () => [number(), number(), code(), 'T' + text(), int(2) === 0])
    const source = await book({ sheets: [{ name: 'S', rows: xmlRows(grid) }] })
    const first = await open(source, 'in.xlsx')
    // (one whose 15 digits end in three zeros is taken for the short number beside it)
    const written = (x: number) => (Number.isInteger(x) || !/000e/.test(x.toExponential(14)) ? x : Number(x.toPrecision(15)))
    // (a whole number of 16 digits or more is written out, and is a code when it is read)
    const want = (await values(first.engine)).map((v) =>
      v.replace(/^(\d+:\d+:)0:(.*)$/, (_, at, x) => {
        const s = String(written(Number(x)))
        return /^-?\d{16,}$/.test(s) ? `${at}2:"${s}"` : `${at}0:${s}`
      }),
    )
    for (const [sep, name] of [[',', 'out.csv'], ['\t', 'out.tsv']] as const) {
      const again = await open(enc(await exported(first.engine, sep)), name)
      expect(await values(again.engine)).toEqual(want)
    }
    // the exported numbers with a decimal comma
    const semi = (await exported(first.engine, '\t')).split('\r\n').slice(0, grid.length).map((l) => l.split('\t').slice(0, 2).map((x) => x.replace('.', ',')))
    const comma = await open(enc('a;b\n' + semi.map((r) => r.join(';')).join('\n') + '\n'), 'comma.csv')
    expect((await values(comma.engine)).slice(2).map((v) => Number(JSON.parse(v.split(':')[3])))).toEqual(grid.flatMap((r) => [written(r[0] as number), written(r[1] as number)]))
  })
})

describe('the digits of an exported number', () => {
  const columns = async (cells: unknown[]) => {
    const { engine } = await open(await book({ sheets: [{ name: 'S', rows: xmlRows(cells.map((x) => [x] as never[])) }] }), 'a.xlsx')
    await loaded(engine)
    return async (sep = '\t') => (await exported(engine, sep)).split('\r\n').slice(0, cells.length)
  }
  test('a number that was typed, or came with the file, is the same number when it is read again', async () => {
    const all = [1234567890.123456, 1234567890.1234567, 0.12345678901234567, 43.46666666666667, 1e-320, 5e-324, 1.7976931348623157e308, -0.1, 2.5e-7, 12345678901230.12, 100000000000000.02]
    const text = await (await columns(all))()
    expect(text.map(Number)).toEqual(all)
    expect(text[0]).toBe('1234567890.123456')
  })
  test('one a formula gives too, and its noise is left out', async () => {
    const all = ['1/3', '2/3', '1E15/7', 'PI()', '0.1+0.2', '1.1*1.1', '12345678901.23+0.1', '4.35*100', '100000000000000.02*1', '0.7+0.1']
    const text = await (await columns(all.map((f) => ({ f }))))()
    expect(text).toEqual(['0.3333333333333333', '0.6666666666666666', '142857142857142.84', '3.141592653589793', '0.3', '1.21', '12345678901.33', '435', '100000000000000', '0.8'])
  })
  test('one a formula gives whose 15 digits end in a zero by chance is the same number too', async () => {
    const text = await (await columns(['1/27', '2/7/1000', '1/270'].map((f) => ({ f }))))()
    expect(text.map(Number)).toEqual([1 / 27, 2 / 7 / 1000, 1 / 270])
    const all = Array.from({ length: 2000 }, (_, i) => 1 / (i + 3))
    const read = (await (await columns(all.map((_, i) => ({ f: `1/${i + 3}` }))))()).map(Number)
    // (one in ten of them ends so; of those within two roundings of the short number no one can tell)
    expect(read.filter((x, i) => x !== all[i]).length).toBeLessThan(100)
    expect(read.every((x, i) => Math.abs(x - all[i]) <= 2 * Number.EPSILON * all[i])).toBe(true)
  })
  test('sums of large amounts have no noise', async () => {
    const random = lcg(11)
    const pairs = Array.from({ length: 400 }, () => [Math.floor(random() * 1e14), Math.floor(random() * 1e14)])
    const text = await (await columns(pairs.map(([a, b]) => ({ f: `${a / 100}+${b / 100}` }))))()
    expect(text).toEqual(pairs.map(([a, b]) => String((a + b) / 100)))
    expect(await (await columns([{ f: '110000000000.01+12345.67*3' }, { f: '200000000000+12345678901.23-200000000000' }, { f: '8100.006*12.34567' }]))()).toEqual(['110000037037.02', '12345678901.23', '100000.00107402'])
  })
  test('the noise of a sum is left out where its value was pasted, and where a formula fills other cells', async () => {
    expect(await (await columns([0.30000000000000004, 0.7999999999999999, 1.2100000000000002]))()).toEqual(['0.3', '0.8', '1.21'])
    const { engine } = await open(await book({ sheets: [{ name: 'S', rows: xmlRows([[12345678901.28, { f: 'A1+0.1', v: 12345678901.380001, shared: { si: 0, ref: 'B1:B2' } }], [12345678901.28, { v: 12345678901.380001, f: '', shared: { si: 0 } }]]) }] }), 'a.xlsx')
    await loaded(engine)
    const both = ['12345678901.28,12345678901.38', '12345678901.28,12345678901.38']
    expect((await exported(engine)).split('\r\n').slice(0, 2)).toEqual(both)
    await engine.call('xlsx.set', [0, [{ r: 0, c: 2, input: '=A1:A2+0.1' }]])
    expect((await exported(engine)).split('\r\n').slice(0, 2)).toEqual(both.map((x) => `${x},12345678901.38`))
  })
  test('with a decimal comma the digits are the same', async () => {
    expect(await (await columns([1234567890.123456, { f: '1/3' }]))(';')).toEqual(['1234567890,123456', '0,3333333333333333'])
  })
})
