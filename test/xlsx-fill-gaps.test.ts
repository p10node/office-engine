/** a fill over cells of several kinds, or with empty ones among them: those of a kind go on together (#1275) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

// style 1: a date, 2: a time, 3: hours counted on, 4: a date with a time
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="4"><numFmt numFmtId="170" formatCode="d mmm yyyy"/><numFmt numFmtId="171" formatCode="h:mm"/><numFmt numFmtId="172" formatCode="[h]:mm"/><numFmt numFmtId="173" formatCode="d mmm yyyy h:mm"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="5"><xf/><xf numFmtId="170" applyNumberFormat="1"/><xf numFmtId="171" applyNumberFormat="1"/><xf numFmtId="172" applyNumberFormat="1"/><xf numFmtId="173" applyNumberFormat="1"/></cellXfs></styleSheet>'
const EPOCH = Date.UTC(1899, 11, 30)
const day = (y: number, m: number, d: number): CellSpec => ({ s: 1, v: (Date.UTC(y, m - 1, d) - EPOCH) / 86400000 })
type Cells = (CellSpec | null)[]
type Fill = Extract<SheetOp, { op: 'fill' }>
const down = (len: number, n: number, more: Partial<Fill> = {}): SheetOp => ({ op: 'fill', range: { r0: 0, c0: 0, r1: n - 1, c1: 0 }, dir: 'down', mode: 'auto', src: { r0: 0, c0: 0, r1: len - 1, c1: 0 }, ...more })
const file = (cells: Cells) => book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(cells.map((c) => [c])) }] })

/** what the cells after `cells` show once the column is filled down to `n` cells: `-` for an empty one */
async function goesOn(cells: Cells, n: number, more: Partial<Fill> = {}) {
  const o = await openBook(await file(cells))
  await o.engine.call('xlsx.sheetOp', [0, down(cells.length, n, more)])
  const out: string[] = []
  for (let r = cells.length; r < n; r++) out.push((await o.shown(0, r, 0)) || '-')
  return out.join()
}

describe('with empty cells between them', () => {
  test('numbers, dates, months and quarters go on, the empty rows stay (the file of the report)', async () => {
    expect(await goesOn([1, null, 2, null], 8)).toBe('3,-,4,-')
    expect(await goesOn([day(2026, 1, 5), null, day(2026, 1, 6), null], 8)).toBe('7 Jan 2026,-,8 Jan 2026,-')
    expect(await goesOn(['Jan', null, 'Feb', null], 8)).toBe('Mar,-,Apr,-')
    expect(await goesOn(['Q1', null, 'Q2', null], 8)).toBe('Q3,-,Q4,-')
  })

  test('two empty cells after each, one before them, and an uneven block', async () => {
    expect(await goesOn([1, null, null, 2, null, null], 12)).toBe('3,-,-,4,-,-')
    expect(await goesOn([null, 10, null, 8], 8)).toBe('-,6,-,4')
    // (the last empty cell is not of the block: the numbers keep their places in it)
    expect(await goesOn([1, null, 2], 9)).toBe('3,-,4,5,-,6')
  })

  test('at the step they have, back too, and over the end of a list', async () => {
    expect(await goesOn(['Mon', null, 'Tue', null], 8)).toBe('Wed,-,Thu,-')
    expect(await goesOn(['Mon', null, 'Wed', null], 8)).toBe('Fri,-,Sun,-')
    expect(await goesOn(['NOVEMBER', null, 'DECEMBER', null], 8)).toBe('JANUARY,-,FEBRUARY,-')
    expect(await goesOn(['April', null, 'May', null], 8)).toBe('June,-,July,-')
    expect(await goesOn(['Q4 2026', null, 'Q1 2027', null], 8)).toBe('Q2 2027,-,Q3 2027,-')
    expect(await goesOn(['1st', null, '2nd', null], 8)).toBe('3rd,-,4th,-')
    expect(await goesOn(['1st Floor', '1st Room', '2nd Floor', '2nd Room'], 8)).toBe('3rd Floor,3rd Room,4th Floor,4th Room')
    expect(await goesOn([day(2026, 1, 31), null, day(2026, 2, 28), null], 8)).toBe('31 Mar 2026,-,30 Apr 2026,-')
    expect(await goesOn([{ s: 2, v: 0.375 }, null, { s: 2, v: 0.4375 }, null], 8)).toBe('12:00,-,13:30,-')
    expect(await goesOn([1, null, 2, null, 10, null], 12)).toBe('13.33333333,-,17.83333333,-,22.33333333,-')
  })

  test('one value and an empty cell go on by one, as Excel does (the number alone is copied)', async () => {
    expect(await goesOn([1, null], 6)).toBe('2,-,3,-')
    expect(await goesOn([1], 3)).toBe('1,1')
    expect(await goesOn(['Jan', null, null], 6)).toBe('Feb,-,-')
    expect(await goesOn([day(2026, 1, 31), null], 6)).toBe('1 Feb 2026,-,2 Feb 2026,-')
    expect(await goesOn([{ s: 2, v: 0.375 }, null], 6)).toBe('10:00,-,11:00,-')
    expect(await goesOn([{ s: 3, v: 40 / 24 }, null], 6)).toBe('41:00,-,42:00,-')
  })

  test('to the right, and a Series fill, do the same', async () => {
    expect(await goesOn([1, null, 2, null], 8, { mode: 'series' })).toBe('3,-,4,-')
    const o = await openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([[1, null, 2, null]]) }] }))
    await o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 7 }, dir: 'right', mode: 'auto', src: { r0: 0, c0: 0, r1: 0, c1: 3 } }])
    expect(await Promise.all([4, 5, 6, 7].map((c) => o.shown(0, 0, c)))).toEqual(['3', '', '4', ''])
  })
})

test('a time over midnight is a time, with and without gaps; so is a duration, and a date with a time a date', async () => {
  const t = (v: number, s = 2): CellSpec => ({ s, v })
  expect(await goesOn([t(23 / 24), t(1)], 5)).toBe('1:00,2:00,3:00')
  expect(await goesOn([t(22 / 24), t(23 / 24), t(1), t(25 / 24)], 7)).toBe('2:00,3:00,4:00')
  expect(await goesOn([t(23 / 24), null, t(1), null], 8)).toBe('1:00,-,2:00,-')
  expect(await goesOn([t(23 / 24, 3), t(1, 3)], 4)).toBe('25:00,26:00')
  expect(await goesOn([t(23 / 24, 3), null, t(1, 3), null], 8)).toBe('25:00,-,26:00,-')
  expect(await goesOn([t(46023.5, 4), null, t(46024.5, 4), null], 8)).toBe('3 Jan 2026 12:00,-,4 Jan 2026 12:00,-')
})

test('one merged cell is copied, two of them go on', async () => {
  const merged = async (cells: Cells, n: number, ...refs: string[]) => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(cells.map((c) => [c])), tail: `<mergeCells count="${refs.length}">${refs.map((x) => `<mergeCell ref="${x}"/>`).join('')}</mergeCells>` }] }))
    await o.engine.call('xlsx.sheetOp', [0, down(cells.length, n)])
    return (await Promise.all(Array.from({ length: n - cells.length }, (_, i) => o.shown(0, cells.length + i, 0)))).map((x) => x || '-').join()
  }
  expect(await merged([1, null], 6, 'A1:A2')).toBe('1,-,1,-')
  expect(await merged(['Jan', null], 4, 'A1:A2')).toBe('Jan,-')
  expect(await merged([1, null, 2, null], 8, 'A1:A2', 'A3:A4')).toBe('3,-,4,-')
})

describe('among cells of another kind', () => {
  test('two or more of a kind go on, the others are repeated', async () => {
    expect(await goesOn([1, 'x', 2, 'x'], 8)).toBe('3,x,4,x')
    expect(await goesOn(['Mon', 1, 'Tue', 2], 8)).toBe('Wed,3,Thu,4')
    expect(await goesOn([day(2026, 1, 5), 100, day(2026, 1, 12), 90, null], 10)).toBe('19 Jan 2026,80,26 Jan 2026,70,-')
    expect(await goesOn([{ s: 2, v: 0.375 }, 1, { s: 2, v: 0.4375 }, 2, 'x'], 10)).toBe('12:00,3,13:30,4,x')
    expect(await goesOn([{ s: 3, v: 23 / 24 }, null, { s: 3, v: 25 / 24 }, null], 8)).toBe('27:00,-,29:00,-')
    expect(await goesOn(['Task 1', 5, 'Task 2', 7], 8)).toBe('Task 3,9,Task 4,11')
    expect(await goesOn([1, true, 2, true], 8)).toBe('3,TRUE,4,TRUE')
  })

  test('one by itself is repeated, and so are values at no even step', async () => {
    expect(await goesOn([5, 'x'], 6)).toBe('5,x,5,x')
    expect(await goesOn(['Mon', 'x'], 6)).toBe('Mon,x,Mon,x')
    expect(await goesOn(['Jan', null, 'Feb', null, 'Apr', null], 12)).toBe('Jan,-,Feb,-,Apr,-')
    expect(await goesOn([3, 15, null, 4, 20, null], 12)).toBe('3,15,-,4,20,-')
    expect(await goesOn(['Price', 100, 'Tax', 20, 'Total', 120], 12)).toBe('Price,100,Tax,20,Total,120')
    expect(await goesOn([7, null, 7, null], 8)).toBe('7,-,7,-')
    // (numbered questions, not quarters)
    expect(await goesOn(['Q1', null, 'Q2', null, 'Q5', null], 12)).toBe('Q7,-,Q9,-,Q11,-')
  })

  test('a formula is no number of the series: its references go on, as the numbers do', async () => {
    const o = await openBook(await file([1, { f: 'A1*2', v: 2 }, 3, { f: 'A3*2', v: 6 }]))
    await o.engine.call('xlsx.sheetOp', [0, down(4, 8)])
    expect(await Promise.all([4, 5, 6, 7].map((r) => o.shown(0, r, 0)))).toEqual(['5', '10', '7', '14'])
  })
})

test('a made-up block goes on as each of its kinds does by itself', async () => {
  let seed = 1275
  const rnd = () => { seed = (seed + 0x6d2b79f5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296 }
  const int = (a: number, b: number) => a + Math.floor(rnd() * (b - a + 1))
  const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']
  const mod = (n: number, by: number) => ((n % by) + by) % by
  const seen = new Set<string>()
  for (let round = 0; round < Number(process.env.OE_ROUNDS ?? 60); round++) {
    const kinds = {
      n: { a: int(-20, 50), d: int(1, 9) * (rnd() < 0.5 ? 1 : -1), cell: (x: number): CellSpec => x },
      d: { a: int(40000, 46000), d: int(1, 20), cell: (x: number): CellSpec => ({ s: 1, v: x }) },
      w: { a: int(0, 6), d: int(1, 6), cell: (x: number): CellSpec => DAYS[mod(x, 7)] },
      t: { a: int(1, 30), d: int(1, 5), cell: (x: number): CellSpec => `Lot ${x}` },
    }
    type K = keyof typeof kinds
    const used = (Object.keys(kinds) as K[]).filter(() => rnd() < 0.5)
    // two or three of each kind used, among empty cells and a word
    const at: (K | null | 'x')[] = [...used.flatMap((k) => Array<K>(int(2, 3)).fill(k)), ...Array<null>(int(1, 4)).fill(null), ...(rnd() < 0.4 ? ['x' as const] : [])]
    for (let i = at.length - 1; i > 0; i--) { const j = int(0, i); [at[i], at[j]] = [at[j], at[i]] }
    const count: Record<string, number> = {}
    const cell = (k: (typeof at)[number]): CellSpec | null => {
      if (k === null || k === 'x') return k
      const x = (count[k] = (count[k] ?? -1) + 1)
      return kinds[k].cell(kinds[k].a + kinds[k].d * x)
    }
    // (two dates a month apart to the day go on by months: a kind of their own, tested above)
    const all = [...at, ...at, ...at].map(cell)
    const want = await openBook(await file(all))
    const o = await openBook(await file(all.slice(0, at.length)))
    await o.engine.call('xlsx.sheetOp', [0, down(at.length, all.length)])
    const shown = (b: typeof o) => Promise.all(all.map((_, r) => b.shown(0, r, 0)))
    const spec = JSON.stringify(all.slice(0, at.length))
    seen.add(spec)
    expect({ spec, shown: await shown(o) }).toEqual({ spec, shown: await shown(want) })
  }
  expect(seen.size).toBeGreaterThan(Number(process.env.OE_ROUNDS ?? 60) * 0.8)
}, 600_000)

test('in a room both copies have the same cells, and Undo takes the fill back', async () => {
  const blob = await file(['Jan', null, 'Feb', null])
  const hub = new CollabHub()
  const open = async (name: string) => {
    const client = await DocumentClient.open(blob, { worker: false })
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const both = [await open('Ann'), await open('Bo')]
  const texts = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if (both.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && both[0].collab.session.rev === both[1].collab.session.rev) break
    }
    const [a, b] = await Promise.all(both.map(async (x) => (await x.client.call('xlsx.block', 0, 0, 10)).rows.map((r) => r.cells[0]?.[1]).filter(Boolean).join()))
    expect(b).toBe(a)
    return a
  }
  await texts()
  await both[0].client.call('xlsx.sheetOp', 0, down(4, 8))
  expect(await texts()).toBe('Jan,Feb,Mar,Apr')
  await both[0].client.call('xlsx.undo')
  expect(await texts()).toBe('Jan,Feb')
  for (const x of both) {
    x.collab.close()
    x.client.destroy()
  }
})
