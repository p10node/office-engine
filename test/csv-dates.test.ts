/** a column of dates of a text file holds dates, written as the file has them (#1249) */
import { describe, expect, test } from 'bun:test'
import { CSV_REV, DATES_REV, startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { needsRev, OPS_REV } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { parseCsv, rowsToXlsx } from '../src/core/convert'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { BufferSource } from '../src/core/source'
import { startOf } from '../src/core/xlsx/import'
import { dateOrderOf } from '../src/core/xlsx/typed-date'
import { book, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const enc = (s: string) => new TextEncoder().encode(s)

const DAY = 86400000
/** the serial number of a day, and of a time on it: the day and the part of it, as Excel adds them up */
const serial = (y: number, m: number, d: number, h = 0, mi = 0, s = 0) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / DAY + (h * 3600 + mi * 60 + s) / 86400

type Order = 'dmy' | 'mdy'

async function opened(src: string | Blob, params: Record<string, unknown> = {}, name = 't.csv') {
  const e = new Engine(() => {})
  const info = await e.open(typeof src === 'string' ? enc(src) : src, { name, ...params })
  await loaded(e, 0)
  return Object.assign(e, { info })
}
async function loaded(e: Engine, sheet: number) {
  await e.call('xlsx.load', [sheet])
  const wb = (e as any).xlsx
  for (let i = 0; i < 300 && !wb.sheetsData.get(sheet)?.done; i++) await sleep(10)
}
/** what the cells hold: a number of a date column is its serial, a text its text */
function values(e: Engine, sheet: number): unknown[][] {
  const d = (e as any).xlsx.sheetsData.get(sheet)
  return d.rows.map((row: unknown[]) => row.filter((_, i) => i % 4 === 2))
}
async function shown(e: Engine, sheet = 0, r0 = 0, r1 = 40): Promise<string[][]> {
  const block: any = await e.call('xlsx.block', [sheet, r0, r1])
  return block.rows.map((r: any) => r.cells.map((c: any) => c[1]))
}
const saved = async (e: Engine, sheet = 0, kind = 'csv') => (await (await ((await e.call('xlsx.text', [sheet, kind])) as Blob).text())).replace(/^﻿/, '')

/** the file opened, imported into a workbook, converted as a whole, and as a room's import sends it: each as cells */
async function every(src: string, dateOrder?: Order) {
  const open = await opened(src, { dateOrder })
  const imported = new Engine(() => {})
  await imported.open(await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] }), { name: 'b.xlsx' })
  await imported.call('xlsx.import', [0, new Blob([src]), { name: 'imp', dateOrder }])
  await loaded(imported, 1)
  const sep = src.split('\n')[0].includes(';') ? ';' : ','
  const converted = new Engine(() => {})
  await converted.open(await rowsToXlsx(parseCsv(src, sep), 'S', sep === ';', { order: dateOrder }), { name: 'c.xlsx' })
  await loaded(converted, 0)
  const sent: any = await imported.call('collab.xlsx.fields', [new Blob([src]), { name: 'f', dateOrder }])
  const fields: unknown[][] = []
  for (const part of sent.parts) {
    for (const x of part) (fields[x.r] ??= []).push(x.read[0] === 'n' ? x.read[1] : x.input)
  }
  const all = [
    { values: values(open, 0), shown: await shown(open) },
    { values: values(imported, 1), shown: await shown(imported, 1) },
    { values: values(converted, 0), shown: await shown(converted, 0) },
  ]
  for (const other of all.slice(1)) expect(other).toEqual(all[0])
  expect(fields).toEqual(all[0].values)
  return { ...all[0], open }
}

/** the second column of a file under a heading, its values and how they show */
async function column(fields: string[], opts: { order?: Order; sep?: string; rest?: string[][] } = {}) {
  const sep = opts.sep ?? ','
  const src = [['n', 'when', ...(opts.rest ? ['more'] : [])], ...fields.map((f, i) => [`r${i}`, f, ...(opts.rest ? [opts.rest[i]?.[0] ?? ''] : [])])].map((r) => r.join(sep)).join('\n') + '\n'
  const got = await every(src, opts.order)
  // (the file as it was)
  expect(await saved(got.open)).toBe(src)
  expect(got.shown.slice(1).map((r) => r[1])).toEqual(fields.filter((f) => f !== ''))
  return got.values.slice(1).map((r) => r[1])
}

describe('the form of a column', () => {
  const day = serial(2026, 1, 15)
  const time = serial(2026, 1, 15, 9, 5)
  const timeS = serial(2026, 1, 15, 9, 5, 7)

  test('year first, with each sign and padding, with and without a time', async () => {
    for (const s of ['-', '/', '.']) {
      for (const [f, v] of [[`2026${s}01${s}15`, day], [`2026${s}1${s}15`, day], [`2026${s}01${s}15 09:05`, time], [`2026${s}1${s}15 9:05:07`, timeS]] as const) {
        expect([f, await column([f, f])]).toEqual([f, [v, v]])
      }
    }
  })

  test('the year last, in the order a value above 12 says', async () => {
    for (const s of ['-', '/']) {
      for (const [f, v] of [[`15${s}01${s}2026`, day], [`15${s}1${s}2026`, day], [`01${s}15${s}2026`, day], [`1${s}15${s}2026`, day], [`15${s}01${s}2026 09:05`, time], [`1${s}15${s}2026 9:05:07`, timeS]] as const) {
        expect([f, await column([f, f])]).toEqual([f, [v, v]])
        // (whatever the reader's)
        for (const order of ['dmy', 'mdy'] as const) expect([f, order, await column([f, f], { order })]).toEqual([f, order, [v, v]])
      }
    }
    expect(await column(['15.01.2026', '05.12.2026'], { order: 'mdy' })).toEqual([day, serial(2026, 12, 5)])
  })

  test('two digits of a year, where the column itself says the order', async () => {
    expect(await column(['15/01/26', '1/2/30'])).toEqual([day, serial(1930, 2, 1)])
    expect(await column(['1/15/26', '12/5/29'])).toEqual([day, serial(2029, 12, 5)])
    expect(await column(['15.01.26', '05.02.26'])).toEqual([day, serial(2026, 2, 5)])
    for (const order of [undefined, 'dmy', 'mdy'] as const) expect(await column(['05/12/26', '01/02/26'], { order })).toEqual(['05/12/26', '01/02/26'])
    // (not by another column of the file either)
    expect(await column(['05/12/26', '01/02/26'], { rest: [['15/01/2026'], ['16/01/2026']] })).toEqual(['05/12/26', '01/02/26'])
  })

  test('mixed zeros: each value shows and saves what it had', async () => {
    expect(await column(['5/12/2026', '15/01/2026', '05/1/2026', '5/02/2026'])).toEqual([serial(2026, 12, 5), day, serial(2026, 1, 5), serial(2026, 2, 5)])
  })

  test('words for none, empty fields, and a single row', async () => {
    // (`-` itself is downloaded as `'-`, as every text that begins with one is)
    expect((await every('n,when\n1,15/01/2026\n2,-\n3,16/01/2026\n')).values.slice(1).map((r) => r[1])).toEqual([day, '-', day + 1])
    expect(await column(['15/01/2026', 'n/a', 'N/A', '#N/A', 'NULL', 'null', '16/01/2026'])).toEqual([day, 'n/a', 'N/A', '#N/A', 'NULL', 'null', day + 1])
    expect(await column(['15/01/2026'])).toEqual([day])
    // (one date among several rows of data is no column of dates)
    expect(await column(['15/01/2026', 'n/a', 'NULL'])).toEqual(['15/01/2026', 'n/a', 'NULL'])
  })

  test('a heading that is a date of the form, a file without a heading, titles above the heading', async () => {
    expect((await every('15/01/2026,1\n16/01/2026,2\n')).values).toEqual([[day, 1], [day + 1, 2]])
    expect((await every('Orders of the year\n\nwhen,n\n15/01/2026,1\n16/01/2026,2\n')).values.filter(Boolean)).toEqual([['Orders of the year'], ['when', 'n'], [day, 1], [day + 1, 2]])
  })

  test('the values of the sample decide; a later field that is none stays text', async () => {
    const src = 'n,when\n' + Array.from({ length: 6000 }, (_, i) => `${i},15/01/2026\n`).join('') + 'x,31/02/2026\ny,TBD\nz,2026-01-15\nw,15/01/2026 10:00\nv,15-01-2026\nu," 15/01/2026"\nt,5/1/2026\n'
    const e = await opened(src)
    expect(values(e, 0).slice(-7).map((r) => r[1])).toEqual(['31/02/2026', 'TBD', '2026-01-15', '15/01/2026 10:00', '15-01-2026', ' 15/01/2026', serial(2026, 1, 5)])
    expect(await saved(e)).toBe(src)
  })

  test('days the calendar does not have, and those before March 1900', async () => {
    for (const fields of [['31/02/2026', '15/01/2026'], ['29/02/2025', '15/01/2026'], ['29/02/1900', '15/01/2026'], ['28/02/1900', '15/01/2026'], ['15/01/1899', '15/01/2026'], ['13/13/2026', '15/01/2026']]) {
      expect(await column(fields)).toEqual(fields)
    }
    expect(await column(['29/02/2028', '01/03/1900', '31/12/9999'])).toEqual([serial(2028, 2, 29), 61, serial(9999, 12, 31)])
  })
})

describe('which comes first, the day or the month', () => {
  const amb = ['05/12/2026', '01/02/2026']
  const dmy = [serial(2026, 12, 5), serial(2026, 2, 1)]
  const mdy = [serial(2026, 5, 12), serial(2026, 1, 2)]

  test('nothing says it: the reader, else it stays text', async () => {
    expect(await column(amb)).toEqual(amb)
    expect(await column(amb, { order: 'dmy' })).toEqual(dmy)
    expect(await column(amb, { order: 'mdy' })).toEqual(mdy)
  })

  test('both kinds in one column: text', async () => {
    for (const order of [undefined, 'dmy', 'mdy'] as const) expect(await column(['15/01/2026', '01/15/2026'], { order })).toEqual(['15/01/2026', '01/15/2026'])
  })

  test('another column says it, before the signs and the reader', async () => {
    expect(await column(amb, { order: 'dmy', rest: [['01/15/2026'], ['01/16/2026']] })).toEqual(mdy)
    expect(await column(amb, { sep: ';', rest: [['01/15/2026'], ['01/16/2026']] })).toEqual(mdy)
    // (two that contradict each other say nothing)
    const src = 'a,b,c\n05/12/2026,15/01/2026,01/15/2026\n01/02/2026,16/01/2026,01/16/2026\n'
    expect((await every(src)).values[1]).toEqual(['05/12/2026', serial(2026, 1, 15), serial(2026, 1, 15)])
    expect((await every(src, 'mdy')).values[1]).toEqual([mdy[0], serial(2026, 1, 15), serial(2026, 1, 15)])
  })

  test('points, and a semicolon file with a decimal comma, are of countries that write the day first', async () => {
    expect(await column(['05.12.2026', '01.02.2026'], { order: 'mdy' })).toEqual(dmy)
    expect(await column(amb, { sep: ';', order: 'mdy' })).toEqual(dmy)
    // (a semicolon file whose numbers have the point says nothing)
    expect(await column(amb, { sep: ';', rest: [['1.5'], ['2.25']] })).toEqual(amb)
    expect(await column(amb, { sep: ';', order: 'mdy', rest: [['1.5'], ['2.25']] })).toEqual(mdy)
  })
})

test('what is no date stays text', async () => {
  const texts = [
    '+84912345678', '0912345678', '090-123-4567', '1.2.3', '10.0.19041.1', '2.15.24', '1.2.24', '192.168.100.101', '10-20-30', '28-11-26', '1/2', '3/4', '12/2026', '2026-12', '05/12',
    '12-05-2026-A', 'A12-05-2026', '1-2', '3-1', '12:30', '24/12', '2026-13-01', '2026-02-30', '123/45/2026', '2026/1234', '1/2/3', '20261205', '05 12 2026', '5 Dec 2026', 'Dec 5 2026',
    '05.12.2026.', '2026-12-05T10:00', '2026-12-05 10:00Z', '2026-12-05 25:00', '2026-12-05 10:60', '2026-12-05 10', '05/12/2026 10:00 PM', '05-12/2026', '2026年12月5日', '05/12/202', '005/012/2026', '1-2-2026-3',
  ]
  for (const t of texts) {
    // (two of a kind, so that only the form keeps them text)
    for (const order of ['dmy', 'mdy'] as const) {
      const e = await opened(`h,v\na,${t}\nb,${t}\n`, { dateOrder: order })
      const got = values(e, 0).slice(1).map((r) => r[1])
      expect([t, got.every((v) => typeof v === 'string' || t === '20261205')]).toEqual([t, true])
      expect([t, await saved(e)]).toEqual([t, `h,v\na,${t}\nb,${t}\n`])
    }
  }
}, 60_000)

test('the file of the issue: MONTH, a sort, Find, SUMIFS and COUNTIF with a text', async () => {
  const src = 'order,date,sum\nA1,28/11/2026,1\nA2,05/12/2026,2\nA3,11/06/2026,4\nA4,15/01/2026,8\nA5,02/12/2026,16\nA6,30/10/2025,32\n'
  const e = await opened(src)
  await e.call('xlsx.set', [0, ['=MONTH(B6)', '=ISNUMBER(B2)', '=SUMIFS(C:C,B:B,"05/12/2026")', '=COUNTIF(B:B,">=01/12/2026")'].map((input, r) => ({ r, c: 4, input })), { locale: 'en-GB' }])
  expect((await shown(e)).slice(0, 4).map((r) => r.at(-1))).toEqual(['12', 'TRUE', '2', '2'])
  const found = await (e as any).xlsx.find(0, '28/11', {})
  expect(found.matches.map((m: any) => [m.r, m.c])).toEqual([[1, 1]])
  await e.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 1, c0: 0, r1: 6, c1: 2 }, col: 1 }])
  expect((await shown(e)).slice(1).map((r) => r[1])).toEqual(['30/10/2025', '15/01/2026', '11/06/2026', '28/11/2026', '02/12/2026', '05/12/2026'])
})

test('a date typed into the column is written in its form, and an edit leaves the other bytes', async () => {
  for (const [src, typed, locale, out] of [
    ['a,b\n1,28/11/2026\n2,05/12/2026\n', '1/2/2027', 'en-GB', 'a,b\n1,28/11/2026\n2,01/02/2027\n'],
    ['a,b\n1,11/28/2026\n2,12/05/2026\n', '1/2/2027', 'en-US', 'a,b\n1,11/28/2026\n2,01/02/2027\n'],
    ['a,b\n1,2026-11-28\n2,2026-12-05\n', '2 Jan 2027', 'en-GB', 'a,b\n1,2026-11-28\n2,2027-01-02\n'],
    ['a;b\n1;28.11.2026\n2;5.12.2026\n', '2.1.2027', 'de-DE', 'a;b\n1;28.11.2026\n2;2.01.2027\n'],
    ['a,b\n1,11/28/26\n2,12/5/26\n', '1/2/2027', 'en-US', 'a,b\n1,11/28/26\n2,01/2/27\n'],
  ] as const) {
    const e = await opened(src)
    expect(await saved(e)).toBe(src)
    await e.call('xlsx.set', [0, [{ r: 2, c: 1, input: typed }], { locale }])
    expect([src, await saved(e)]).toEqual([src, out])
  }
})

test('quoted dates stay quoted, among numbers and texts that are not', async () => {
  for (const src of ['a,b,c\nx,"28/11/2026",5\ny,"05/12/2026",6\n', '"a","b","c"\n"x","28/11/2026","5"\n"y","05/12/2026","6"\n', '"a","b","c"\n"x",28/11/2026,5\n"y",05/12/2026,6\n']) {
    const e = await opened(src)
    expect(typeof values(e, 0)[1][1]).toBe('number')
    expect(await saved(e)).toBe(src)
  }
})

test('saved as a workbook, the cells are dates with formats of their own, not the short date of the computer', async () => {
  const e = await opened('d,t\n28/11/2026,2026-01-02 9:05\n05/12/2026,2026-01-03 10:05\n')
  const file = (await e.call('save', [])) as Blob
  const again = new Engine(() => {})
  await again.open(new Uint8Array(await file.arrayBuffer()), { name: 'x.xlsx' })
  await loaded(again, 0)
  expect(await shown(again)).toEqual(await shown(e))
  const styles = (again as any).xlsx.styles.xfs
  expect(styles.some((x: any) => x.local)).toBe(false)
  expect(styles.map((x: any) => x.numFmt)).toContain('dd\\/mm\\/yyyy')
})

test('a replacement reads a date in the column’s own order', async () => {
  const e = await opened('a,b\n1,11/28/2026\n2,12/05/2026\n')
  await e.call('xlsx.replace', [0, '12/05/2026', '01/02/2027', {}])
  expect(values(e, 0)[2][1]).toBe(serial(2027, 1, 2))
  await e.call('xlsx.replace', [0, '2026', '2027', {}])
  expect(values(e, 0)[1][1]).toBe(serial(2027, 11, 28))
  expect(await saved(e)).toBe('a,b\n1,11/28/2027\n2,01/02/2027\n')
})

test('imported into a workbook that counts from 1904', async () => {
  const e = new Engine(() => {})
  await e.open(await book({ pr: 'date1904="1"', sheets: [{ name: 'S', rows: rows([['a']]) }] }), { name: 'b.xlsx' })
  await e.call('xlsx.import', [0, new Blob(['a,b\n1,28/11/2026\n2,05/12/2026\n']), { name: 'imp' }])
  await loaded(e, 1)
  expect((await shown(e, 1)).map((r) => r[1])).toEqual(['b', '28/11/2026', '05/12/2026'])
  expect(values(e, 1)[1][1]).toBe(serial(2026, 11, 28) - 1462)
})

test('pages of a big file read their rows later, and have the same dates', async () => {
  const two = (n: number) => String(n).padStart(2, '0')
  const src = 'n,when,made\n' + Array.from({ length: 80_000 }, (_, i) => `${i},${two((i % 28) + 1)}/${two((i % 12) + 1)}/2026,2026-01-02 ${two(i % 24)}:05\n`).join('')
  const whole = await opened(src)
  const paged = await opened(src, { residentCells: 600, pageRows: 256 })
  expect((paged as any).xlsx.sheetsData.get(0).pages).toBeDefined()
  for (const r of [79_000, 40_000, 1]) expect(await shown(paged, 0, r, r + 3)).toEqual(await shown(whole, 0, r, r + 3))
  expect(await saved(paged)).toBe(src)
}, 30_000)

test('random files of columns of all kinds: the same bytes, and the dates a slow reader finds', async () => {
  let seed = 1249
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const two = (x: number, pad: boolean) => (pad ? String(x).padStart(2, '0') : String(x))
  type Kind = { make: () => string; dates?: 'ymd' | 'dmy' | 'mdy'; time?: boolean }
  const date = (order: 'ymd' | 'dmy' | 'mdy', s: string, pad: boolean, time: boolean): Kind => ({
    dates: order,
    time,
    make: () => {
      const [y, m, d] = [1990 + rnd(60), 1 + rnd(12), 1 + rnd(28)]
      const [M, D] = [two(m, pad), two(d, pad)]
      return (order === 'ymd' ? [y, M, D] : order === 'dmy' ? [D, M, y] : [M, D, y]).join(s) + (time ? ` ${two(rnd(24), pad)}:${two(rnd(60), true)}` : '')
    },
  })
  const plain: Kind[] = [
    { make: () => String(rnd(100000)) },
    { make: () => `w${rnd(100)}` },
    { make: () => `1.${rnd(9)}.${rnd(9)}` },
    { make: () => `${rnd(9)}-${rnd(9)}` },
    { make: () => `${1 + rnd(9)}/${1 + rnd(9)}` },
  ]
  for (let file = 0; file < 150; file++) {
    const reader = [undefined, 'dmy', 'mdy'][rnd(3)] as Order | undefined
    const kinds = Array.from({ length: 1 + rnd(5) }, () => (rnd(2) ? plain[rnd(plain.length)] : date((['ymd', 'dmy', 'mdy'] as const)[rnd(3)], ['-', '/', '.'][rnd(3)], !rnd(3), !rnd(3))))
    // (a `.` date with the month first is no form at all)
    const n = 2 + rnd(8)
    // (a last row of nothing is not written again)
    const table = Array.from({ length: n }, (_, r) => kinds.map((k) => (rnd(8) || r === n - 1 ? k.make() : '')))
    const src = [kinds.map((_, c) => `h${c}`), ...table].map((r) => r.join(',')).join('\n') + '\n'
    const e = await opened(src, { dateOrder: reader })
    expect([src, await saved(e)]).toEqual([src, src])

    // the slow reader
    const cols = kinds.map((_, c) => table.map((r) => r[c]).filter((v) => v !== ''))
    const parts = (v: string) => /^(\d+)([-/.])(\d+)\2(\d+)(?: (\d+):(\d+))?$/.exec(v)
    const isColumn = (c: number) => kinds[c].dates && (cols[c].length > 1 || (n === 1 && cols[c].length === 1))
    const says = (c: number) => {
      if (kinds[c].dates === 'ymd') return undefined
      const found = cols[c].map((v) => parts(v)!)
      return found.some((m) => +m[1] > 12) ? 'dmy' : found.some((m) => +m[3] > 12) ? 'mdy' : undefined
    }
    const point = (c: number) => parts(cols[c][0])![2] === '.'
    const others = new Set(kinds.flatMap((_, c) => (isColumn(c) && says(c) && !(point(c) && says(c) === 'mdy') ? [says(c)!] : [])))
    const got = values(e, 0)
    for (let c = 0; c < kinds.length; c++) {
      let order: string | undefined
      if (isColumn(c)) order = kinds[c].dates === 'ymd' ? 'ymd' : (says(c) ?? (point(c) ? 'dmy' : others.size === 1 ? [...others][0] : reader))
      if (order === 'mdy' && point(c)) order = undefined
      for (let r = 0; r < n; r++) {
        const v = table[r][c]
        if (v === '' || !kinds[c].dates) continue
        const cell = (e as any).xlsx.sheetsData.get(0).rows[r + 1]
        const at = cell.findIndex((x: unknown, i: number) => i % 4 === 0 && x === c)
        const m = parts(v)!
        const [a, b, x] = [+m[1], +m[3], +m[4]]
        const want = !order ? v : serial(order === 'ymd' ? a : x, order === 'dmy' ? b : order === 'mdy' ? a : b, order === 'dmy' ? a : order === 'mdy' ? b : x, +(m[5] ?? 0), +(m[6] ?? 0))
        const value = cell[at + 2]
        if (typeof want === 'number') expect([src, reader, r, c, Math.abs((value as number) - want) < 1e-8]).toEqual([src, reader, r, c, true])
        else expect([src, reader, r, c, value]).toEqual([src, reader, r, c, v])
      }
    }
    expect(got.length).toBe(n + 1)
  }
}, 120_000)

describe('rooms', () => {
  const src = 'n,when\n1,05/12/2026\n2,01/02/2026\n'

  test('copies opened with what the host gives read alike, and an edit of one is the other’s', async () => {
    for (const dateOrder of [undefined, 'dmy', 'mdy'] as const) {
      const hub = new CollabHub()
      const open = async (name: string) => {
        const client = await DocumentClient.open(new Blob([src]), { worker: false, name: 't.csv', dateOrder })
        await client.call('xlsx.load', 0)
        await sleep(30)
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 2), room: 't', user: { name } }) }
      }
      const [a, b] = [await open('Ann'), await open('Bo')]
      await sleep(100)
      await a.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '3/4/2026' }], { locale: 'en-GB' })
      for (let i = 0; i < 100 && a.collab.pending; i++) await sleep(10)
      await sleep(200)
      const of = async (x: typeof a) => (await x.client.call('xlsx.block', 0, 0, 3)).rows.map((r) => r.cells.map((c) => c[1]))
      expect(await of(b)).toEqual(await of(a))
      expect([a.collab.status, b.collab.status]).toEqual(['live', 'live'])
      for (const x of [a, b]) x.collab.close(), x.client.destroy()
    }
  })

  test('a copy read in the reader’s own order does not join a room', async () => {
    const client = await DocumentClient.open(new Blob([src]), { worker: false, name: 't.csv', dateOrder: 'dmy' })
    client.readerDateOrder = true
    expect(client.info.dateColumns).toBe('order')
    expect(() => startCollab(client, { transport: new MemoryTransport(new CollabHub(), () => 1), room: 't', user: { name: 'A' } })).toThrow(/reopen/)
    client.destroy()
  })

  test('a room made before dates were read does not go on with such a file', async () => {
    const of = async (text: string, dateOrder?: Order) => {
      const e = new Engine(() => {})
      return e.open(enc(text), { name: 't.csv', dateOrder })
    }
    expect(needsRev(await of(src))).toBe(0)
    expect(needsRev(await of(src, 'dmy'))).toBe(DATES_REV)
    expect(needsRev(await of('a\n2026-01-02\n2026-01-03\n'))).toBe(DATES_REV)
    expect(needsRev(await of('sep=;\na;b\n'))).toBe(CSV_REV)
    expect(DATES_REV).toBeLessThanOrEqual(OPS_REV)
    // a client that needs it is refused by a room whose history is older
    const hub = new CollabHub()
    const said: any[] = []
    const join = (hello: Record<string, unknown>) => {
      const link = hub.connect((m) => said.push(m))
      link.receive({ t: 'hello', room: 'old', user: { name: 'x' }, have: 0, site: undefined, key: undefined, ...hello } as never)
      return link
    }
    const first = join({ rev: 127, init: true })
    first.receive({ t: 'ops', id: 'a', base: 0, ops: [{ t: 'x' }] } as never)
    await sleep(20)
    join({ rev: OPS_REV, needs: DATES_REV, init: true })
    await sleep(20)
    expect(said.at(-1).t).toBe('error')
  })
})

describe('the order that the start of the file does not say', () => {
  const day = (i: number, order: Order) => {
    const [d, m] = [String(1 + Math.floor(i / 200)).padStart(2, '0'), '03']
    return order === 'dmy' ? `${d}/${m}/2026` : `${m}/${d}/2026`
  }
  // (sorted by day, 200 rows a day: the first 64 KB are of its first days)
  const log = (order: Order, days = 28) => `n,when,what\n${Array.from({ length: days * 200 }, (_, i) => `${i},${day(i, order)},"some text, of a length"\n`).join('')}`
  test('is that of its dates further down, whatever the reader has', async () => {
    for (const order of ['dmy', 'mdy'] as const) {
      const src = log(order)
      expect(src.slice(0, 1 << 16)).not.toMatch(/\b1[3-9]\/03|03\/1[3-9]/)
      for (const reader of [undefined, 'dmy', 'mdy'] as const) {
        const got = await every(src, reader)
        expect(got.open.info.dateColumns).toBe('file')
        for (const i of [0, 2399, 5599]) expect(got.values[i + 1][1]).toBe(serial(2026, 3, 1 + Math.floor(i / 200)))
      }
    }
  })
  test('in UTF-16 too, and read by pages', async () => {
    const src = log('dmy')
    const bytes = new Uint8Array(Buffer.from(`\ufeff${src}`, 'utf16le'))
    const e = new Engine(() => {})
    await e.open(bytes, { name: 'a.csv', dateOrder: 'mdy', residentCells: 3000, pageRows: 256 })
    await loaded(e, 0)
    expect((await shown(e, 0, 400, 402)).map((r) => r[1])).toEqual(['02/03/2026', '03/03/2026'])
    await e.call('xlsx.set', [0, [{ r: 0, c: 4, input: '=MONTH(B402)' }], {}])
    expect((await shown(e, 0, 0, 1))[0].at(-1)).toBe('3')
  })
  test('the first date that says it decides, and a list of few days is the reader’s', async () => {
    const mixed = await opened(log('dmy') + '1,03/28/2026,x\n', { dateOrder: 'mdy' })
    expect([values(mixed, 0)[1][1], values(mixed, 0).at(-1)![1]]).toEqual([serial(2026, 3, 1), '03/28/2026'])
    expect((await opened(log('dmy', 11))).info.dateColumns).toBeUndefined()
    expect((await opened(log('dmy', 11), { dateOrder: 'dmy' })).info.dateColumns).toBe('order')
  })
  test('wherever the one row stands that says it: for every reader, and in pieces of any size', async () => {
    // (37 bytes a row: right behind the start, over its end, far down, and the last one)
    for (const [n, at] of [[2900, 1830], [2900, 1772], [60_000, 31_000], [60_000, 59_999]] as const)
      for (const quote of ['', '"']) {
        const src = 'n,when,pad\n' + Array.from({ length: n }, (_, i) => `r${String(i).padStart(6, '0')},${i === at ? '25' : '05'}/12/2026,${quote}xxxxxxxxxxxxxxx${quote ? '\n,x"' : 'xxx'}\n`).join('')
        const got = [await opened(src, { dateOrder: 'mdy' }), await opened(await rowsToXlsx(parseCsv(src, ','), 'S', false, { order: 'mdy' }), {}, 'c.xlsx')]
        expect(got.map((e) => values(e, 0)[1][1])).toEqual([serial(2026, 12, 5), serial(2026, 12, 5)])
      }
  }, 60_000)
  test('the file is read no further than to that row, and once', async () => {
    const src = log('dmy', 28)
    const bytes = new TextEncoder().encode(src + `1,01/03/2026,${'x'.repeat(5_000_000)}\n`)
    let read = 0
    let begun = 0
    const source = {
      size: bytes.length,
      read: async (at: number, n: number) => bytes.subarray(at, at + n),
      stream: (at: number, n: number) => {
        begun++
        return new ReadableStream<Uint8Array>({ pull: (c) => (at >= n ? c.close() : ((read += 999), c.enqueue(bytes.slice(at, (at += 999))))) }, { highWaterMark: 0 })
      },
    }
    const { dates } = await startOf({ source })
    expect([dates!.cols[1]!.dayFirst, begun, read < 1 << 19]).toEqual([true, 1, true])
    await startOf({ source })
    expect(begun).toBe(1)
  })
  test('a quote that is never closed ends the search in good time', async () => {
    const src = log('dmy', 11) + '1,"05/03/2026,x\n' + '1,28/03/2026,x\n'.repeat(1_400_000)
    const t = performance.now()
    const { dates } = await startOf({ source: new BufferSource(new TextEncoder().encode(src)), dateOrder: 'mdy' })
    expect(dates!.cols[1]!.dayFirst).toBe(false)
    expect(performance.now() - t).toBeLessThan(5000)
  })
  test('a locale that writes the year first says nothing', () => {
    expect(['en-US', 'en-GB', 'vi-VN', 'de-DE', 'ja-JP', 'sv-SE', undefined].map(dateOrderOf)).toEqual(['mdy', 'dmy', 'dmy', 'dmy', undefined, undefined, undefined])
  })
  test('versions between points do not say it of another column', async () => {
    for (const os of [['10.15.24', '11.16.24'], ['2.15.2024', '2.16.2024'], ['22.04.15', '22.10.15']]) {
      const src = `os,when\n${os[0]},05/12/2026\n${os[1]},01/02/2026\n`
      expect((await every(src, 'mdy')).values[1][1]).toBe(serial(2026, 5, 12))
      expect((await every(src, 'dmy')).values[1][1]).toBe(serial(2026, 12, 5))
      expect((await every(src)).values[1][1]).toBe('05/12/2026')
    }
  })
})

describe('typed into a column of dates', () => {
  const src = 'a,d\n1,28/11/2026\n2,05/12/2026\n'
  test('what is no date of its form shows as typed, and is downloaded so', async () => {
    for (const [typed, out] of [
      ['1/2/2027 10:30', '01/02/2027 10:30'], ['1/2/2027 10:30:15', '01/02/2027 10:30:15'], ['1/2/2027', '01/02/2027'], ['10:30', '10:30'], ['-5', '-5'], ['3.5', '3.5'], ['50%', '50%'], ['2026', '2026'],
      ['none', 'none'], ['=1+2', '3'], ['=B2-B2+7', '7'], ['=B2+7', '05/12/2026'],
    ] as const) {
      const e = await opened(src)
      await e.call('xlsx.set', [0, [{ r: 2, c: 1, input: typed }], { locale: 'en-GB' }])
      const cell = (await shown(e))[2][1]
      if (!typed.startsWith('=')) expect([typed, cell]).toEqual([typed, out])
      expect([typed, (await saved(e)).split('\n')[2]]).toEqual([typed, `2,${out}`])
      await e.call('xlsx.undo', [])
      expect(await saved(e)).toBe(src)
    }
  })
  test('over what was typed before it', async () => {
    for (const [first, second, out] of [
      ['10:30', '06/12/2026', '06/12/2026'], ['10:30', '100', '100'], ['50%', '06/12/2026', '06/12/2026'], ['-5', '06/12/2026', '06/12/2026'], ['none', '06/12/2026', '06/12/2026'], ['10:30', '6/12/2026 11:45', '6/12/2026 11:45'], ['10:30', '11:45', '11:45'],
    ] as const) {
      const e = await opened(src)
      for (const input of [first, second]) await e.call('xlsx.set', [0, [{ r: 2, c: 1, input }], { locale: 'en-GB' }])
      expect([first, second, (await saved(e)).split('\n')[2].replace(/^2,0?/, '')]).toEqual([first, second, out.replace(/^0/, '')])
    }
  })
  test('by Replace, for the whole of a date', async () => {
    for (const to of ['10:30', '50%', '-5', '100', 'none', '07/12/2026', '07/12/2026 10:00']) {
      const e = await opened(src)
      await e.call('xlsx.replace', [0, '05/12/2026', to, {}])
      expect((await saved(e)).split('\n')[2]).toBe(`2,${to}`)
    }
  })
  test('in a room, on every copy', async () => {
    const hub = new CollabHub()
    const join = async () => {
      const client = await DocumentClient.open(new Blob([src]), { name: 't.csv', worker: false } as any)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name: 'A' } }) }
    }
    const all = [await join(), await join()]
    for (const x of all) await x.client.call('xlsx.load', 0)
    const settled = async () => {
      for (let i = 0; i < 200; i++) {
        await sleep(5)
        if (all.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && new Set(all.map((x) => x.collab.session.rev)).size === 1) return
      }
    }
    await settled()
    await all[0].client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '10:30' }, { r: 2, c: 1, input: '50%' }], { locale: 'en-GB' })
    await settled()
    for (const x of all) expect(((await x.client.call('xlsx.block', 0, 0, 3)) as any).rows.map((r: any) => r.cells[1][1])).toEqual(['d', '10:30', '50%'])
    for (const x of all) x.collab.close()
  })
})
