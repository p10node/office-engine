import { describe, expect, test } from 'bun:test'
import { getLocalHistory, subscribeLocalHistory } from '../src/collab/hosts'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const file = (n: string) => Bun.file(S(n)) as unknown as Blob
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function open(hub: CollabHub, name: string, latency: () => number) {
  const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
  await client.call('xlsx.load', 0)
  await sleep(50)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'x', user: { name } })
  return { client, collab }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** shown text + style css of the first rows / cols of every sheet */
async function dump(client: DocumentClient) {
  const meta = client.info.xlsx!
  const out: unknown[] = []
  for (const s of meta.sheets) {
    await client.call('xlsx.load', s.index)
    await sleep(20)
    const b = await client.call('xlsx.block', s.index, 0, 40)
    out.push(s.name, b.rows.map((r) => [r.r, r.cells.map((c) => [c[0], c[1], c[2]])]))
  }
  // the shared style table must be identical (style indexes are exchanged by paint-format ops)
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  out.push(new TextDecoder().decode(await zip.bytes('xl/styles.xml')))
  return JSON.stringify(out)
}

describe('collab xlsx', () => {
  test('local history reports the session stack across rename, new edits and undo/redo', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    await settle([a.collab])
    let notifications = 0
    const off = subscribeLocalHistory(a.client, () => notifications++)
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'before rename' }])
    await settle([a.collab])
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 0 })
    await a.client.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'Renamed' })
    await settle([a.collab])
    // Sheet-list operations invalidate the worker's shared undo records as well as its local history.
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 0 })
    expect(await a.client.call('xlsx.undo')).toBeNull()
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'after rename' }])
    await settle([a.collab])
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 0 })
    await a.client.call('xlsx.undo')
    expect(getLocalHistory(a.client)).toEqual({ undo: 0, redo: 1 })
    expect((await a.client.call('xlsx.cell', 0, 11, 9))?.value).toBe('before rename')
    await a.client.call('xlsx.redo')
    expect(getLocalHistory(a.client)).toEqual({ undo: 1, redo: 0 })
    expect((await a.client.call('xlsx.cell', 0, 11, 9))?.value).toBe('after rename')
    expect(notifications).toBeGreaterThan(4)
    off(); a.collab.close(); a.client.destroy()
    expect(getLocalHistory(a.client)).toBeUndefined()
  })

  for (const start of [7, 11, 23, 42, 99]) test(`concurrent cell edits, formatting, structure and undo converge (seed ${start})`, async () => {
    let seed = start
    const rand = () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => Math.floor(rand() * 6))
    const b = await open(hub, 'Bob', () => Math.floor(rand() * 6))
    await settle([a.collab, b.collab])

    const ops: Promise<unknown>[] = []
    const run = (p: Promise<unknown>) => ops.push(p.catch((e) => console.error(e)))
    for (let i = 0; i < 70; i++) {
      const who = rand() < 0.5 ? a : b
      const x = rand()
      const r = Math.floor(rand() * 12)
      const c = Math.floor(rand() * 5)
      if (x < 0.45) run(who.client.call('xlsx.set', 0, [{ r, c, input: rand() < 0.3 ? `=A${r + 2}*2` : `v${i}` }]))
      else if (x < 0.65) run(who.client.call('xlsx.format', 0, { r0: r, c0: c, r1: r + 1, c1: c + 1 }, rand() < 0.5 ? { b: rand() < 0.5 } : { fill: rand() < 0.5 ? '#ffee00' : '#00ccff' }))
      else if (x < 0.72) run(who.client.call('xlsx.sheetOp', 0, { op: rand() < 0.6 ? 'insertRows' : 'deleteRows', at: r, n: 1 }))
      else if (x < 0.8) run(who.client.call('xlsx.undo'))
      else if (x < 0.85) run(who.client.call('xlsx.redo'))
      else if (x < 0.92) run(who.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: c, c1: c, px: 40 + i }))
      else run(who.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: r, c0: c, r1: r + 2, c1: c }, dir: 'down' }))
      if (rand() < 0.4) await sleep(Math.floor(rand() * 5))
    }
    await Promise.all(ops)
    await settle([a.collab, b.collab])
    const da = await dump(a.client)
    const db = await dump(b.client)
    expect(da.match(/"v\d+"/g)?.length ?? 0).toBeGreaterThan(5)
    expect(da).toBe(db)

    // a late joiner replays the log to the same workbook
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(await dump(c.client)).toBe(da)

    // sheet list operations go through the hub order
    await Promise.all([a.client.call('xlsx.bookOp', { op: 'add', name: 'Extra' }), b.client.call('xlsx.bookOp', { op: 'rename', index: 1, name: 'Renamed' })])
    await settle([a.collab, b.collab, c.collab])
    const names = (x: DocumentClient) => x.info.xlsx!.sheets.map((s) => s.name).join(',')
    expect(names(a.client)).toBe(names(b.client))
    expect(names(c.client)).toBe(names(a.client))
    expect(names(a.client)).toContain('Renamed')
    expect(names(a.client)).toContain('Extra')
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  test('N1-019: a duplicated sheet is the same copy for every participant, also for one that joins later', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 1)
    const b = await open(hub, 'Bob', () => 3)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 30, c: 0, input: 'copied' }])
    await b.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    await settle([a.collab, b.collab])
    const names = (x: DocumentClient) => x.info.xlsx!.sheets.map((s) => s.name).join(',')
    expect(names(a.client)).toBe(names(b.client))
    expect(names(a.client).split(',').slice(0, 2)).toEqual(['Sales', 'Sales (2)'])
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(names(c.client)).toBe(names(a.client))
    for (const x of [a, b, c]) {
      await x.client.call('xlsx.load', 1)
      await sleep(30)
      const blk = await x.client.call('xlsx.block', 1, 30, 31)
      expect(blk.rows[0]?.cells[0]?.[1]).toBe('copied')
    }
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  for (const lag of [[0, 6], [6, 0], [3, 3]]) test(`text with line breaks (wrap style, grown row) against concurrent formatting and row heights converges (latency ${lag})`, async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => lag[0])
    const b = await open(hub, 'Bob', () => lag[1])
    await settle([a.collab, b.collab])
    /** cells, style table and the row heights saved for the first sheet */
    const state = async (client: DocumentClient) => {
      const zip = await ZipArchive.open(await openSource(await client.call('save')))
      const xml = new TextDecoder().decode(await zip.bytes(client.info.xlsx!.sheets[0].path))
      const rows = [...xml.matchAll(/<row [^>]*>/g)].map((m) => `${/ r="(\d+)"/.exec(m[0])?.[1]}:${/ ht="([^"]+)"/.exec(m[0])?.[1] ?? ''}`)
      return (await dump(client)) + rows.join(' ')
    }
    await Promise.all([
      a.client.call('xlsx.set', 0, [{ r: 20, c: 6, input: 'one\ntwo\nthree' }]),
      b.client.call('xlsx.format', 0, { r0: 22, c0: 6, r1: 22, c1: 6 }, { i: true }),
      b.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 20, r1: 20, px: 24 }),
      b.client.call('xlsx.set', 0, [{ r: 22, c: 7, input: 'x\ny' }]),
    ])
    await settle([a.collab, b.collab])
    const sa = await state(a.client)
    expect(sa).toContain(JSON.stringify('one\ntwo\nthree'))
    expect(sa).toBe(await state(b.client))
    await Promise.all([a.client.call('xlsx.undo'), b.client.call('xlsx.set', 0, [{ r: 20, c: 7, input: 'p\nq' }])])
    await settle([a.collab, b.collab])
    expect(await state(a.client)).toBe(await state(b.client))
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(await state(c.client)).toBe(await state(a.client))
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  // A rebase rolls a local formatting op back, and the styles it derived with it. The index it freed is then given to
  // another style: what was derived *from* that index before must not be reused for it.
  test('a style index freed by a rebase and derived again formats like one never freed', async () => {
    const fmt = (id: string, r: number, c: number, patch: object) => ({ t: 'fmt', id, sheet: '', range: { r0: r, c0: c, r1: r, c1: c }, patch })
    const run = async (rebased: boolean) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(20)
      const sheet = client.info.xlsx!.sheets[0].path
      const apply = async (op: ReturnType<typeof fmt>) => (await client.direct('collab.xlsx.apply', { ...op, sheet } as never)).rec as number
      // D5 (currency) turns blue
      await apply(fmt('0', 4, 3, { fill: '#00ccff' }))
      if (rebased) {
        // D3 (currency): yellow derives a new style, blue on top of it is the style D5 already has
        const yellow = await apply(fmt('p1', 2, 3, { fill: '#ffee00' }))
        const blue = await apply(fmt('p2', 2, 3, { fill: '#00ccff' }))
        await client.direct('collab.xlsx.revert', blue)
        await client.direct('collab.xlsx.revert', yellow)
      }
      // F3 (percent): bold takes the freed index, blue is derived from it
      await apply(fmt('1', 2, 5, { b: true }))
      await apply(fmt('2', 2, 5, { fill: '#00ccff' }))
      const out = await dump(client)
      client.destroy()
      return out
    }
    const plain = await run(false)
    // F3 is still a percentage
    expect(JSON.parse(plain)[1][2][1][5][1]).toBe('8.4%')
    const got = await run(true)
    expect(JSON.parse(got)[1][2][1][5][1]).toBe('8.4%')
    expect(got).toBe(plain)
  })

  test('QA 3: a cell typed while a collaborator sorts its rows goes with its row, a formula typed reading its row', async () => {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'sorted', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    const [J, K, L] = [30, 31, 32]
    const R = 60
    // number, name: 3 c / 1 a / 2 b / 4 d, away from the sample's own cells
    const rows: [number, string][] = [[3, 'c'], [1, 'a'], [2, 'b'], [4, 'd']]
    await a.client.call('xlsx.set', 0, rows.flatMap(([n, t], i) => [{ r: R + i, c: J, input: String(n) }, { r: R + i, c: K, input: t }]))
    await settle([a.collab, b.collab])
    const shown = async (x: typeof a) => {
      const blk = await x.client.call('xlsx.block', 0, R, R + 4)
      return blk.rows.filter((r) => r.r >= R && r.r < R + 4).map((r) => [J, K, L].map((c) => String(r.cells.find((cell) => cell[0] === c)?.[1] ?? '')).join(' ').trim())
    }
    expect(await shown(b)).toEqual(['3 c', '1 a', '2 b', '4 d'])
    // offline, Bob writes next to "3 c" (its first row): a name, and a formula of its number
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: R, c: K, input: 'C!' }, { r: R, c: L, input: `=AE${R + 1}*10` }])
    // Ann's sort is sequenced first: "3 c" is the third row now
    const res = await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: R, c0: J, r1: R + 3, c1: L }, col: J })
    expect(res.sorted).toEqual([1, 2, 0, 3])
    await settle([a.collab])
    expect(await shown(a)).toEqual(['1 a', '2 b', '3 c', '4 d'])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect(await shown(a)).toEqual(['1 a', '2 b', '3 C! 30', '4 d'])
    expect(await shown(b)).toEqual(['1 a', '2 b', '3 C! 30', '4 d'])
    // the other order: Bob's sort (descending), offline; Ann's edit of a row is sequenced first and moves with it
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: R, c0: J, r1: R + 3, c1: L }, col: J, desc: true })
    await a.client.call('xlsx.set', 0, [{ r: R, c: K, input: 'A!' }])
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect(await shown(a)).toEqual(['4 d', '3 C! 30', '2 b', '1 A!'])
    expect(await shown(b)).toEqual(['4 d', '3 C! 30', '2 b', '1 A!'])
    for (const x of [a, b]) x.collab.close()
    for (const x of [a, b]) x.client.destroy()
  })

  test('a filter set by one collaborator hides the same rows for all, also with a cell typed at the same moment', async () => {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'filtered', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    const [J, K] = [30, 31]
    const R = 60
    // a header and four rows, away from the sample's own cells
    const rows = [['n', 'kind'], ['1', 'a'], ['2', 'b'], ['3', 'a'], ['4', 'b']]
    await a.client.call('xlsx.set', 0, rows.flatMap(([n, t], i) => [{ r: R + i, c: J, input: n }, { r: R + i, c: K, input: t }]))
    await settle([a.collab, b.collab])
    /** the sheet's filter as the file says it, and the rows of the table that are hidden */
    const state = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      const xml = new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path))
      const hidden = [...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]) - 1 - R).filter((r) => r >= 0 && r < 10)
      return { filter: /<autoFilter\b[^>]*?(?:\/>|>[\s\S]*?<\/autoFilter>)/.exec(xml)?.[0] ?? '', hidden }
    }
    const range = { r0: R, c0: J, r1: R + 4, c1: K }
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range })
    const res = await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['a'] })
    expect(res.filtered).toEqual([[2, 2], [4, 4]])
    await settle([a.collab, b.collab])
    const first = await state(a)
    expect(first.hidden).toEqual([2, 4])
    expect(first.filter).toContain('<filterColumn colId="1"><filters><filter val="a"/></filters></filterColumn>')
    expect(await state(b)).toEqual(first)
    // Bob's undo is his own: nothing of Ann's is taken back; Ann's takes the criterion and the rows back, for both
    expect(await b.client.call('xlsx.undo')).toBeNull()
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([])
    expect(await state(b)).toEqual(await state(a))
    // offline, Bob makes row 2 an "a"; Ann's filter, sequenced first, hid it as a "b": it stays hidden, for both
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: R + 2, c: K, input: 'a' }])
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['a'] })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([2, 4])
    expect(await state(b)).toEqual(await state(a))
    // the other order: Bob's filter, offline, of the rows as he sees them; Ann's cell is sequenced first
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: null })
    await settle([a.collab, b.collab])
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: ['1', '2'] })
    await a.client.call('xlsx.set', 0, [{ r: R + 3, c: J, input: '1' }])
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([3, 4])
    expect(await state(b)).toEqual(await state(a))
    // both filter at the same moment, another column each: the rows both criteria let through are shown
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
    await settle([a.collab, b.collab])
    const now = async (x: typeof a) => (await x.client.call('xlsx.block', 0, R + 1, R + 5)).rows.map((r) => [J, K].map((c) => r.cells.find((x) => x[0] === c)?.[1]).join(''))
    expect(await now(a)).toEqual(['1a', '2a', '1a', '4b'])
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: ['1', '4'] })
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['a'] })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).hidden).toEqual([2, 4])
    expect(await state(b)).toEqual(await state(a))
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: null })
    await settle([a.collab, b.collab])
    // one sorts while the other filters, in either order: the rows shown are those of the criterion
    for (const [x, y] of [[a, b], [b, a]]) {
      await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
      await settle([a.collab, b.collab])
      b.transport.drop()
      await x.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { ...range, r0: R + 1 }, col: J, desc: x === a })
      await y.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: ['1'] })
      await settle([a.collab])
      b.transport.connect()
      await settle([a.collab, b.collab])
      const cells = await now(a)
      expect((await state(a)).hidden).toEqual([1, 2, 3, 4].filter((i) => !cells[i - 1].startsWith('1')))
      expect(await state(b)).toEqual(await state(a))
      expect(await now(b)).toEqual(cells)
    }
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
    await a.client.call('xlsx.set', 0, ['1a', '2a', '1a', '4b'].flatMap((t, i) => [{ r: R + 1 + i, c: J, input: t[0] }, { r: R + 1 + i, c: K, input: t[1] }]))
    await settle([a.collab, b.collab])
    // rows inserted above while a filter is set offline: the filter moves, the rows are filtered where they are
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: J, shown: null })
    await settle([a.collab, b.collab])
    b.transport.drop()
    await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: K, shown: ['b'] })
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: R, n: 1 })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const moved = await state(a)
    // (counted from where the table was: its header is one row down, and so are its three "a" rows)
    expect(moved.hidden).toEqual([2, 3, 4])
    expect(moved.filter).toContain(`ref="AE${R + 2}:AF${R + 6}"`)
    expect(await state(b)).toEqual(moved)
    for (const x of [a, b]) x.collab.close()
    for (const x of [a, b]) x.client.destroy()
  })
})
