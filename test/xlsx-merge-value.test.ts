/** cells merged whose first one is empty: the first value among them goes into the merged cell (#1313) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxEditResult } from '../src/core/xlsx/types'
import { at, book, openBook, rows, unzip, type BookSpec, type CellSpec, type Opened } from './xlsx-builder'

const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
type Mode = 'all' | 'across' | 'down'
type Grid = (CellSpec | null)[][]
const merge = (ref: string, mode: Mode = 'all'): SheetOp => ({ op: 'merge', range: range(ref), mode })
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
/** 1: a date; 2: bold; 3: lines all around; 4: bold on yellow, with a line below */
const styles = `<styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border><border><left/><right/><top/><bottom style="thick"/><diagonal/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" applyNumberFormat="1" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" applyFont="1" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1"/><xf numFmtId="0" fontId="1" applyFont="1" fillId="2" applyFill="1" borderId="2" applyBorder="1"/></cellXfs></styleSheet>`
const open = async (grid: Grid, more: Partial<BookSpec['sheets'][0]> = {}) => openBook(await book({ styles, sheets: [{ name: 'S', rows: rows(grid), ...more }] }))
const op = (o: Opened, x: SheetOp) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<XlsxEditResult>
const shown = (o: Opened, ...refs: string[]) => Promise.all(refs.map((x) => o.shown(0, at(x).r, at(x).c)))
const reopened = async (o: Opened) => openBook((await o.save()).blob)
const part = async (o: Opened, name: string) => (await o.save()).text(name)

describe('the first value of cells merged goes into the merged cell', () => {
  test('a title in the second cell stays; nothing is said to be gone; one step of Undo', async () => {
    const o = await open([[null, { s: 2, v: 'Sales in May' }], ['Item', 'Pieces', 'Amount']])
    const res = await op(o, merge('A1:C1'))
    expect(res.dropped).toBeUndefined()
    expect(await shown(o, 'A1', 'B1', 'C1', 'A2')).toEqual(['Sales in May', '', '', 'Item'])
    expect(await part(o, 'xl/worksheets/sheet1.xml')).toMatch(/<c r="A1" s="2"/)
    expect(await shown(await reopened(o), 'A1', 'B1')).toEqual(['Sales in May', ''])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'A1', 'B1')).toEqual(['', 'Sales in May'])
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, 'A1', 'B1')).toEqual(['Sales in May', ''])
  })

  test('each row, each column: its own first value', async () => {
    const o = await open([[null, 'a', 'b'], ['c', 'd'], [null, null, 5], [null, null, null]])
    expect((await op(o, merge('A1:C4', 'across'))).dropped).toBe(2)
    expect(await shown(o, 'A1', 'B1', 'C1', 'A2', 'B2', 'A3', 'C3', 'A4')).toEqual(['a', '', '', 'c', '', '5', '', ''])
    await o.engine.call('xlsx.undo', [])
    expect((await op(o, merge('A1:C4', 'down'))).dropped).toBe(2)
    expect(await shown(o, 'A1', 'B1', 'C1', 'A2', 'B2', 'C3')).toEqual(['c', 'a', 'b', '', '', ''])
  })

  test('row by row, a zero and FALSE are values; the others go and are counted', async () => {
    const o = await open([[null, null, 0], ['x', false]])
    expect((await op(o, merge('A1:C2'))).dropped).toBe(2)
    expect(await shown(o, 'A1', 'C1', 'A2', 'B2')).toEqual(['0', '', '', ''])
    const p = await open([[null, false], ['x']])
    expect((await op(p, merge('A1:B2'))).dropped).toBe(1)
    expect(await shown(p, 'A1', 'B1', 'A2')).toEqual(['FALSE', '', ''])
  })

  test('a first cell with a value keeps it, also one whose formula shows nothing', async () => {
    const o = await open([['x', 'y'], [{ f: '""', v: '' }, 'y']])
    await op(o, merge('A1:B1'))
    await op(o, merge('A2:B2'))
    expect(await shown(o, 'A1', 'B1', 'A2', 'B2')).toEqual(['x', '', '', ''])
    expect(await o.formula(0, 1, 0)).toBe('=""')
  })

  test('a formula that shows nothing does not stay under the merged cell, and gives way to a value that is seen', async () => {
    const none = { f: 'IF(D9="","",D9)', v: '' }
    // (covered: gone, and not said to be, as nobody saw it)
    const o = await open([['x', none], [null, none, 'seen'], [null, none, none]])
    expect((await op(o, merge('A1:B1'))).dropped).toBeUndefined()
    expect((await op(o, merge('A2:C2'))).dropped).toBeUndefined()
    // (nothing is seen: the first formula goes along)
    expect((await op(o, merge('A3:C3'))).dropped).toBeUndefined()
    const formulas = () => Promise.all([[0, 0], [0, 1], [1, 0], [1, 1], [1, 2], [2, 0], [2, 1], [2, 2]].map(async ([r, c]) => (await o.formula(0, r, c)) ?? '-'))
    expect(await formulas()).toEqual(['-', '-', '-', '-', '-', '=IF(D9="","",D9)', '-', '-'])
    await o.set(0, 'D9', '7')
    expect(await shown(o, 'A1', 'B1', 'A2', 'B2', 'A3', 'B3', 'C3')).toEqual(['x', '', 'seen', '', '7', '', ''])
    for (let i = 0; i < 4; i++) await o.engine.call('xlsx.undo', [])
    expect((await formulas()).filter((f) => f !== '-').length).toBe(4)
  })

  test('a formula goes as it is, and what reads the merged cell is computed', async () => {
    const o = await open([[null, { f: 'C3*2', v: 8 }], [{ f: 'A1+1', v: 1 }], [null, null, 4]])
    const res = await op(o, merge('A1:B1'))
    expect([await o.formula(0, 0, 0), await o.formula(0, 0, 1)]).toEqual(['=C3*2', undefined])
    expect(await shown(o, 'A1', 'A2')).toEqual(['8', '9'])
    expect(res.recalc).toContain(0)
    await o.set(0, 'C3', '5')
    expect(await shown(o, 'A1', 'A2')).toEqual(['10', '11'])
  })

  test('a date stays a date, and the lines around the cells stay where they are', async () => {
    const o = await open([[{ s: 3 }, { s: 1, v: 46000 }, { s: 3 }]])
    const day = await o.shown(0, 0, 1)
    const res = await op(o, merge('A1:C1'))
    expect(day).toMatch(/\d+\/\d+/)
    expect(await shown(o, 'A1')).toEqual([day])
    // (told to the view: the formats the workbook did not have. One is the date's in the lines of A1; the other is that of
    // B1, a cell along the bottom edge that had no line: it gets the one of A1 there, or the box would have a gap)
    expect(res.styles?.length).toBe(2)
    const [xml, sheet] = await Promise.all([part(o, 'xl/styles.xml'), part(o, 'xl/worksheets/sheet1.xml')])
    const xfs = [...xml.slice(xml.indexOf('<cellXfs')).matchAll(/<xf [^>]*>/g)].map((m) => m[0])
    const borders = xml.slice(xml.indexOf('<borders'), xml.indexOf('</borders>')).split('<border>').slice(1)
    const of = (ref: string) => {
      const xf = xfs[Number(sheet.match(new RegExp(`r="${ref}" s="(\\d+)"`))![1])]
      return { date: /numFmtId="14"/.test(xf), sides: [...borders[Number(xf.match(/borderId="(\d+)"/)![1])].matchAll(/<(\w+) style="thin"/g)].map((m) => m[1]) }
    }
    expect(of('A1')).toEqual({ date: true, sides: ['left', 'right', 'top', 'bottom'] })
    expect(of('B1')).toEqual({ date: true, sides: ['bottom'] })
    // (C1 has its lines already: its format is the one it had)
    expect(sheet).toContain('r="C1" s="3"')
  })

  test('a link and the parts of a rich text go with the text', async () => {
    const rich = '<is><r><rPr><b/></rPr><t>Sales</t></r><r><t> in May</t></r></is>'
    const o = await open([], { rows: `<row r="1"><c r="B1" t="inlineStr">${rich}</c></row><row r="2"><c r="B2" t="inlineStr"><is><t>site</t></is></c></row>`, tail: `<hyperlinks><hyperlink ref="B2" location="S!A9" display="site"/></hyperlinks>` })
    const links = async () => [...(await part(o, 'xl/worksheets/sheet1.xml')).matchAll(/<hyperlink [^>]*ref="([^"]+)"/g)].map((m) => m[1])
    await op(o, merge('A1:B2', 'across'))
    expect(await part(o, 'xl/worksheets/sheet1.xml')).toMatch(/<c r="A1"[^>]*><is><r><rPr><b\/><\/rPr><t>Sales<\/t><\/r>/)
    expect(await links()).toEqual(['A2'])
    await o.engine.call('xlsx.undo', [])
    expect(await links()).toEqual(['B2'])
  })

  test('what a merged cell covers already is not seen, and does not come out', async () => {
    const o = await open([[null, 'covered', 'seen']], { tail: '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>' })
    // (nor is it said to be gone)
    expect((await op(o, merge('A1:C1'))).dropped).toBeUndefined()
    expect(await shown(o, 'A1', 'B1', 'C1')).toEqual(['seen', '', ''])
  })

  test('nor where it is the first cell of a row or a column merged by itself: what is seen beside it stays', async () => {
    const across = await open([['tall', 'r1'], ['covered', 'seen'], [null, 'x']], { tail: '<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>' })
    expect((await op(across, merge('A1:B3', 'across'))).dropped).toBe(1)
    expect(await shown(across, 'A1', 'A2', 'B2', 'A3')).toEqual(['tall', 'seen', '', 'x'])
    await across.engine.call('xlsx.undo', [])
    expect(await shown(across, 'A1', 'B1', 'A2', 'B2')).toEqual(['tall', 'r1', 'covered', 'seen'])
    const down = await open([['wide', { f: '1+1', v: 2 }], ['c1', 'seen']], { tail: '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>' })
    expect((await op(down, merge('A1:B2', 'down'))).dropped).toBe(1)
    expect([await shown(down, 'A1', 'B1', 'B2'), await down.formula(0, 0, 1)]).toEqual([['wide', 'seen', ''], undefined])
    await down.engine.call('xlsx.undo', [])
    expect([await shown(down, 'A1', 'B1', 'B2'), await down.formula(0, 0, 1)]).toEqual([['wide', '2', 'seen'], '=1+1'])
  })

  test('a value in a row the filter hides is still not merged away', async () => {
    const o = await open([], { tail: '<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="x"/></filters></filterColumn></autoFilter>', rows: rows([['h', 'k'], ['x'], ['y', 1], ['x']]).replace('<row r="3"', '<row r="3" hidden="1"') })
    await expect(op(o, merge('B2:B4'))).rejects.toThrow('that merging would drop')
    expect(await shown(o, 'B2', 'B3')).toEqual(['', '1'])
  })
})

const mulberry = (seed: number) => () => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

/** 60 of them; OE_ROUNDS=2000 for more */
test('made-up sheets: what is shown is what a plain count of the cells gives; Undo, Redo and the saved file too', async () => {
  const N = Number(process.env.OE_ROUNDS ?? 60)
  const seen = new Set<string>()
  let moved = 0
  for (let seed = 1; seed <= N; seed++) {
    const rnd = mulberry(seed)
    const int = (n: number) => Math.floor(rnd() * n)
    const [H, W] = [5, 5]
    const grid: Grid = Array.from({ length: H }, (_, r) => Array.from({ length: W }, (_, c) => [null, null, null, { s: 3 }, { s: 2, v: `t${r}${c}` }, r * 10 + c, { f: 'Z1&"f"', v: 'f' }, { s: 1, v: 46000 + r }, 'x y', { f: '""', v: '' }][int(10)]))
    const o = await open(grid)
    const all = Array.from({ length: H * W }, (_, i) => [Math.floor(i / W), i % W] as const)
    const see = (x: Opened) => Promise.all(all.map(([r, c]) => x.shown(0, r, c)))
    const before = await see(o)
    const [r0, c0] = [int(H - 1), int(W - 1)]
    const R: Range = { r0, c0, r1: Math.min(H - 1, r0 + int(3)), c1: Math.min(W - 1, c0 + int(3)) }
    const mode = (['all', 'across', 'down'] as const)[int(3)]
    seen.add(JSON.stringify([grid, R, mode]))
    const want = [...before]
    let dropped = 0
    for (let k = 0; k < H * W; k++) {
      const [r, c] = all[k]
      if (r < R.r0 || r > R.r1 || c < R.c0 || c > R.c1 || !before[k]) continue
      const first = (mode === 'across' ? r : R.r0) * W + (mode === 'down' ? c : R.c0)
      if (k === first) continue
      want[k] = ''
      // (a first cell whose formula shows nothing keeps it)
      if (want[first] || (await o.formula(0, Math.floor(first / W), first % W))) dropped++
      else {
        want[first] = before[k]
        moved++
      }
    }
    const res = await op(o, { op: 'merge', range: R, mode })
    expect([seed, await see(o), res.dropped ?? 0]).toEqual([seed, want, dropped])
    // (no formula is left under a merged cell)
    for (const [r, c] of all) if (r >= R.r0 && r <= R.r1 && c >= R.c0 && c <= R.c1 && (mode === 'across' || r > R.r0) && (mode === 'down' || c > R.c0)) expect([seed, r, c, await o.formula(0, r, c)]).toEqual([seed, r, c, undefined])
    expect([seed, await see(await reopened(o))]).toEqual([seed, want])
    await o.engine.call('xlsx.undo', [])
    expect([seed, await see(o)]).toEqual([seed, before])
    await o.engine.call('xlsx.redo', [])
    expect([seed, await see(o)]).toEqual([seed, want])
  }
  expect(seen.size).toBe(N)
  expect(moved).toBeGreaterThan(N / 5)
}, 120_000)

describe('in a room', () => {
  const start = async (grid: Grid) => {
    const file = await book({ styles, sheets: [{ name: 'S', rows: rows(grid) }, { name: 'T', rows: rows([[1]]) }] })
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      await client.call('xlsx.load', 1)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 2), room: 'r', user: { name } }) }
    }
    const all = [await join('Ann'), await join('Bo')]
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        if (all.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && all[0].collab.session.rev === all[1].collab.session.rev) break
      }
      expect(all.map((x) => x.collab.status)).toEqual(['live', 'live'])
      expect(await all[1].client.call('collab.digest')).toBe((await all[0].client.call('collab.digest'))!)
    }
    await settle()
    const cells = async (...refs: string[]) => {
      const { rows } = await all[1].client.call('xlsx.block', 0, 0, 40)
      return refs.map((x) => rows.find((r) => r.r === at(x).r)?.cells.find((c) => c[0] === at(x).c)?.[1] ?? '')
    }
    return { a: all[0].client, b: all[1].client, settle, cells, end: () => all.forEach((x) => (x.collab.close(), x.client.destroy())) }
  }

  test('merged on one side while the other types into the empty first cell, or changes the value: both end alike', async () => {
    // (what is typed under the merged cell, once it is one, stays in its own cell)
    for (const [cell, input, want] of [['A1', 'Bo', ['Bo,']], ['B1', '', [',', 'May,']], ['B1', 'June', ['June,', 'May,June']]] as const)
      for (const first of ['a', 'b'] as const) {
        const { a, b, settle, cells, end } = await start([[null, 'May']])
        const [m, t] = [() => a.call('xlsx.sheetOp', 0, merge('A1:C1')), () => b.call('xlsx.set', 0, [{ ...at(cell), input }])]
        await Promise.all(first === 'a' ? [m(), t()] : [t(), m()])
        await settle()
        expect(want as readonly string[]).toContain((await cells('A1', 'B1')).join())
        await a.call('xlsx.undo')
        await settle()
        await a.call('xlsx.redo')
        await settle()
        end()
      }
  })

  test('a format each side makes at the same moment, on sheets apart: the copies stay alike', async () => {
    for (const first of ['a', 'b'] as const) {
      const { a, b, settle, cells, end } = await start([[{ s: 3 }, { s: 1, v: 46000 }]])
      const [m, f] = [() => a.call('xlsx.sheetOp', 0, merge('A1:B1')), () => b.call('xlsx.format', 1, range('A1'), { b: true, color: '#ff0000' })]
      await Promise.all(first === 'a' ? [m(), f()] : [f(), m()])
      await settle()
      expect((await cells('A1'))[0]).toMatch(/\d+\/\d+/)
      // (the formats are numbered as they come: every copy saves the same file)
      const [x, y] = await Promise.all([a, b].map(async (c) => (await unzip((await c.call('save')) as Blob)).text('xl/styles.xml')))
      expect(x).toBe(y)
      await a.call('xlsx.undo')
      await settle()
      expect((await cells('A1', 'B1')).map((x) => !!x)).toEqual([false, true])
      end()
    }
  })
})

test('a value a formula spilled is not moved into the first cell as a constant', async () => {
  const o = await open([[null, null]])
  await o.set(0, 'B1', '=SEQUENCE(3)')
  await op(o, merge('A2:B2'))
  expect(await shown(o, 'A2')).toEqual([''])
  expect(await o.formula(0, 1, 0)).toBeUndefined()
})

test('in a room: a merge over a spilled value, taken back and made again, ends the same on both sides', async () => {
  const file = await book({ styles, sheets: [{ name: 'S', rows: '' }] })
  const hub = new CollabHub()
  const join = async (name: string, delay: number) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => delay), room: 'r', user: { name }, digestDelay: 1e6 })
    while (collab.status !== 'live') await new Promise((r) => setTimeout(r, 2))
    return { client, collab }
  }
  const [a, b] = [await join('Ann', 40), await join('Bo', 1)]
  const wait = (ms: number) => new Promise((r) => setTimeout(r, ms))
  await a.client.call('xlsx.set', 0, [{ ...at('B1'), input: '=SEQUENCE(3)' }])
  await wait(400)
  await b.client.call('xlsx.set', 0, [{ ...at('F9'), input: 'Bo' }])
  await wait(5)
  await a.client.call('xlsx.sheetOp', 0, merge('A2:B2'))
  await wait(800)
  expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
  for (const x of [a, b]) (x.collab.close(), x.client.destroy())
})
