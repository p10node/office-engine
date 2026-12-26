import { describe, expect, test } from 'bun:test'
import { getLocalHistory, subscribeLocalHistory } from '../src/collab/hosts'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { transformX, type XOp } from '../src/collab/xlsx-ops'
import type { Range, SheetOp } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { book, rows, type CellSpec } from './xlsx-builder'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const file = (n: string) => Bun.file(S(n)) as unknown as Blob
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
/** a seeded random stream in [0, 1) */
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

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
  test('undo and redo say when their range is the whole sheet, not the cells that changed', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bo', () => 0)
    await settle([a.collab, b.collab])
    const both = async () => {
      const undone = await a.client.call('xlsx.undo')
      await settle([a.collab, b.collab])
      const redone = await a.client.call('xlsx.redo')
      await settle([a.collab, b.collab])
      return [undone?.sheetwide, redone?.sheetwide]
    }
    const ops: SheetOp[] = [
      { op: 'colWidth', c0: 0, c1: 0, px: 200 },
      { op: 'freeze', rows: 1, cols: 0 },
      { op: 'hideRows', a: 5, b: 6, hidden: true },
      { op: 'filter', range: { r0: 0, c0: 0, r1: 5, c1: 2 } },
    ]
    for (const op of ops) {
      await a.client.call('xlsx.sheetOp', 0, op)
      await settle([a.collab, b.collab])
      expect([op.op, ...(await both())]).toEqual([op.op, true, true])
    }
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'a cell' }])
    await settle([a.collab, b.collab])
    expect(await both()).toEqual([undefined, undefined])
  })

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
    // the edits come from their own stream, so a seed always gives the same script; the latencies, drawn whenever a
    // message happens to be sent, have theirs
    const rand = lcg(start)
    const delay = lcg(start + 1000)
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => Math.floor(delay() * 6))
    const b = await open(hub, 'Bob', () => Math.floor(delay() * 6))
    await settle([a.collab, b.collab])
    const before = await dump(a.client)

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
    // the edits took effect (how many values survive depends on how the concurrent deletes, undos and fills interleave)
    expect(da).not.toBe(before)
    expect(da).toMatch(/"v\d+"/)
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

  test('a list given to cells by one collaborator is the list for all; what it refuses is refused where it is typed, and follows rows', async () => {
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'lists', user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    // away from the sample's own cells
    const [J, R] = [30, 60]
    const rule = async (x: typeof a, r: number) => (await x.client.call('xlsx.cell', 0, r, J))?.validation
    const shown = async (x: typeof a, r: number) => String((await x.client.call('xlsx.block', 0, r, r + 1)).rows[0]?.cells.find((c) => c[0] === J)?.[1] ?? '')
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R, c0: J, r1: R + 3, c1: J }, rule: { values: ['low', 'high'] } })
    await settle([a.collab, b.collab])
    expect(await rule(b, R + 3)).toEqual({ type: 'list', dropdown: true, values: ['low', 'high'], strict: true })
    expect((await b.client.call('xlsx.listValues', 0, R, J)).values).toEqual(['low', 'high'])
    // Bob types a value the list does not take: refused here, nothing shared, nothing of his to undo
    const before = getLocalHistory(b.client)
    expect(await b.client.call('xlsx.set', 0, [{ r: R, c: J, input: 'middle' }], { validate: true }).then(() => null, (e: Error) => e.message)).toBe('This cell takes a value of its list only.')
    expect(getLocalHistory(b.client)).toEqual(before)
    await b.client.call('xlsx.set', 0, [{ r: R, c: J, input: 'high' }], { validate: true })
    await settle([a.collab, b.collab])
    expect(await shown(a, R)).toBe('high')
    expect(await shown(b, R)).toBe('high')
    // what Bob undid can be redone after a value was refused, and after a list taken away where there is none
    await b.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    const undone = getLocalHistory(b.client)
    expect(undone?.redo).toBe(1)
    await b.client.call('xlsx.set', 0, [{ r: R, c: J, input: 'middle' }], { validate: true }).catch(() => null)
    expect(getLocalHistory(b.client)).toEqual(undone)
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 40, c0: J, r1: R + 40, c1: J }, rule: null })
    await settle([a.collab, b.collab])
    expect(getLocalHistory(b.client)).toEqual(undone)
    await b.client.call('xlsx.redo')
    await settle([a.collab, b.collab])
    expect(await shown(a, R)).toBe('high')
    // offline, Ann lists other values for the same cells; Bob's rows, sequenced first, push them down: so is her list
    a.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R, c0: J, r1: R + 3, c1: J }, rule: { values: ['a', 'b', 'c'], strict: false } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: R, n: 2 })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      expect(await rule(x, R)).toBeUndefined()
      expect(await rule(x, R + 2)).toEqual({ type: 'list', dropdown: true, values: ['a', 'b', 'c'], strict: false })
      expect(await rule(x, R + 5)).toEqual({ type: 'list', dropdown: true, values: ['a', 'b', 'c'], strict: false })
      expect(await rule(x, R + 6)).toBeUndefined()
    }
    // each takes back what they did: the other's list, and a column made wider before it, are not undone with it
    await a.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: J, c1: J, px: 150 })
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 10, c0: J, r1: R + 11, c1: J }, rule: { values: ['Ann'] } })
    await settle([a.collab, b.collab])
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 20, c0: J, r1: R + 21, c1: J }, rule: { values: ['Bob'] } })
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      expect(await rule(x, R + 10)).toBeUndefined()
      expect((await rule(x, R + 20))?.values).toEqual(['Bob'])
    }
    // the cells a list names, while columns moved before them elsewhere: the cells meant
    a.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: R + 30, c0: J, r1: R + 30, c1: J }, rule: { source: '$A$2:$A$4' } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 0, n: 1 })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect((await x.client.call('xlsx.cell', 0, R + 30, J + 1))?.validation?.source).toBe('$B$2:$B$4')
    await a.client.call('xlsx.sheetOp', 0, { op: 'deleteCols', at: 0, n: 1 })
    await settle([a.collab, b.collab])
    // the same file for both
    const rules = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      return /<dataValidations\b[\s\S]*?<\/dataValidations>/.exec(new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path)))?.[0] ?? ''
    }
    expect(await rules(a)).toContain(`sqref="AE${R + 3}:AE${R + 6}"><formula1>"a,b,c"</formula1>`)
    expect(await rules(b)).toBe(await rules(a))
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

  /**
   * Two collaborators on a sheet whose "kind" reads a cell of another sheet in its first row; 40,002 rows under the
   * header, "a" and "b" in turn: the 20,001 runs of "b" rows are more than a filter operation says, the rows more
   * than a sort says the order of.
   */
  const MANY = 40_002
  const many = async (room: string) => {
    const grid: (CellSpec | null)[][] = [['kind', 'n'], [{ f: 'Lists!A1', v: 'a' }, 0]]
    for (let i = 1; i < MANY; i++) grid.push([i % 2 ? 'b' : 'a', i])
    const blob = await book({ sheets: [{ name: 'Data', rows: rows(grid) }, { name: 'Lists', rows: rows([['a']]) }] })
    const hub = new CollabHub()
    const mk = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await client.call('xlsx.load', 1)
      await sleep(50)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room, user: { name } }) }
    }
    const a = await mk('Ann')
    const b = await mk('Bob')
    await settle([a.collab, b.collab])
    /** the rows of the file (1-based) that are hidden: how many, the first ones; what the first rows show */
    const state = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      const xml = new TextDecoder().decode(await zip.bytes(x.client.info.xlsx!.sheets[0].path))
      const hidden = [...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
      const top = (await x.client.call('xlsx.block', 0, 1, 6)).rows.map((r) => r.cells.map((c) => c[1]).join(' '))
      return { hidden: hidden.length, first: hidden.slice(0, 3), top }
    }
    const close = () => {
      for (const x of [a, b]) x.collab.close()
      for (const x of [a, b]) x.client.destroy()
    }
    return { a, b, state, close }
  }

  test('a filter that hides more runs of rows than it says hides the same rows for all, also with a cell typed at the same moment, on its sheet or another', async () => {
    const { a, b, state, close } = await many('filter-many')
    const filter = async () => {
      await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: MANY, c1: 1 } })
      const res = await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
      // (the rows are not said: every replica works them out)
      expect(res.filtered).toBeUndefined()
    }
    // Bob, offline, makes the cell "kind" reads on the other sheet a "b"; Ann's filter, sequenced first, is of the rows as they were
    b.transport.drop()
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'b' }])
    await filter()
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const first = await state(a)
    expect(first.hidden).toBe(MANY / 2)
    expect(first.first).toEqual([3, 5, 7])
    expect(await state(b)).toEqual(first)
    // the other order: Bob's cell (an "a" again) is sequenced first, Ann's filter was made without it
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: null })
    await settle([a.collab, b.collab])
    a.transport.drop()
    await filter()
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'a' }])
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).first).toEqual([3, 5, 7])
    expect(await state(b)).toEqual(await state(a))
    // a cell of the filtered column itself, typed offline while the filter is made
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: null })
    await settle([a.collab, b.collab])
    b.transport.drop()
    await b.client.call('xlsx.set', 0, [{ r: 3, c: 0, input: 'a' }])
    await filter()
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect((await state(a)).first).toEqual([3, 5, 7])
    expect(await state(b)).toEqual(await state(a))
    close()
  }, 120_000)

  test('a sort of more rows than it says the order of gives the same rows for all, also with a cell of another sheet typed at the same moment', async () => {
    const { a, b, state, close } = await many('sort-many')
    // Bob, offline, makes the cell "kind" reads a "b"; Ann sorts by "kind", A → Z: her first row stays first
    b.transport.drop()
    await b.client.call('xlsx.set', 1, [{ r: 0, c: 0, input: 'b' }])
    const res = await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: MANY, c1: 1 }, col: 0 })
    expect(res.sorted).toBeUndefined()
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const top = (await state(a)).top
    expect(top.map((t) => t.split(' ')[1])).toEqual(['0', '2', '4', '6', '8'])
    expect((await state(b)).top).toEqual(top)
    close()
  }, 120_000)
})

describe('collab xlsx: a fill and rows added or taken above it', () => {
  const COL = 20
  const col = async (c: DocumentClient, from: number, to: number) => {
    const out: string[] = []
    for (let r = from; r <= to; r++) out.push(String((await c.call('xlsx.cell', 0, r, COL))?.value ?? ''))
    return out.join(',')
  }

  for (const mode of ['series', 'auto', 'copy'] as const) {
    for (const other of ['deleteRows', 'insertRows'] as const) {
      test(`a ${mode} fill while the other editor ${other} above it fills the same cells for all`, async () => {
        const hub = new CollabHub()
        // Ann's messages arrive late: Bob's rows are ordered first, and her fill is moved by them
        const a = await open(hub, 'Ann', () => 40)
        const b = await open(hub, 'Bob', () => 0)
        await settle([a.collab, b.collab])
        await a.client.call('xlsx.set', 0, [{ r: 30, c: COL, input: '10' }, { r: 31, c: COL, input: '20' }])
        await settle([a.collab, b.collab])
        expect(await col(b.client, 30, 31)).toBe('10,20')

        const src = { r0: 30, c0: COL, r1: 31, c1: COL }
        const range = { r0: 30, c0: COL, r1: 36, c1: COL }
        const fill = a.client.call('xlsx.sheetOp', 0, mode !== 'copy' ? { op: 'fill', range, dir: 'down', mode, src } : { op: 'fill', range: { ...range, r0: 31 }, dir: 'down' })
        const rows = b.client.call('xlsx.sheetOp', 0, { op: other, at: 2, n: 5 })
        // (a failed replay is logged by the session, not thrown: the cells say whether the fill arrived)
        await Promise.all([fill, rows])
        await settle([a.collab, b.collab])
        const d = other === 'deleteRows' ? -5 : 5
        const ann = await col(a.client, 30 + d - 6, 36 + d + 2)
        expect(await col(b.client, 30 + d - 6, 36 + d + 2)).toBe(ann)
        // the cells that held 10 and 20 moved with the rows; the fill goes on below them
        expect(ann).toBe(mode !== 'copy' ? ',,,,,,10,20,30,40,50,60,70,,' : ',,,,,,10,20,20,20,20,20,20,,')
        for (const x of [a, b]) {
          x.collab.close()
          x.client.destroy()
        }
      }, 30_000)
    }
  }

  const sheetOp = (op: SheetOp): XOp => ({ t: 'sheet', id: 'x', sheet: 's', op })
  const rowsOp = (op: 'insertRows' | 'deleteRows', at: number, n: number): XOp => ({ t: 'sheet', id: 'p', sheet: 's', op: { op, at, n } })
  const series = (range: Range, src: Range, mode: 'series' | 'auto' = 'series'): SheetOp => ({ op: 'fill', range, dir: 'down', mode, src })
  const R = (r0: number, r1: number): Range => ({ r0, c0: 0, r1, c1: 0 })
  const after = (op: SheetOp, prior: XOp) => (transformX(sheetOp(op), prior) as { op: SheetOp } | null)?.op ?? null

  test('the source of a series fill moves with the rows, as its range does', () => {
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('insertRows', 2, 5))).toEqual(series(R(15, 21), R(15, 16)))
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('deleteRows', 2, 5))).toEqual(series(R(5, 11), R(5, 6)))
    // rows inserted between the source and the end: the range grows, the source stays where it is
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('insertRows', 13, 3))).toEqual(series(R(10, 19), R(10, 11)))
    // a fill without a source (a copy) and one without the mode are moved as before
    expect(after({ op: 'fill', range: R(10, 16), dir: 'down' }, rowsOp('insertRows', 2, 5))).toEqual({ op: 'fill', range: R(15, 21), dir: 'down' })
  })

  test('an automatic fill is moved, and loses its source, as a series fill does', () => {
    const auto = (range: Range, src: Range) => series(range, src, 'auto')
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('insertRows', 2, 5))).toEqual(auto(R(15, 21), R(15, 16)))
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('deleteRows', 2, 5))).toEqual(auto(R(5, 11), R(5, 6)))
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('insertRows', 13, 3))).toEqual(auto(R(10, 19), R(10, 11)))
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('deleteRows', 8, 5))).toBeNull()
    expect(after(auto(R(10, 16), R(10, 11)), rowsOp('deleteRows', 5, 20))).toBeNull()
    expect(after(auto(R(10, 16), R(10, 12)), rowsOp('deleteRows', 11, 2))).toEqual(auto(R(10, 14), R(10, 10)))
  })

  test('the other mode picked from the tag is one undo step for the editor, and the other editor keeps its own edits', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 30, c: COL, input: '1' }, { r: 31, c: COL, input: '2' }])
    await settle([a.collab, b.collab])
    const range = { r0: 30, c0: COL, r1: 34, c1: COL }
    // the drag (two numbers: continued), then "Copy cells" from the tag: the fill is undone, a plain fill made
    await a.client.call('xlsx.sheetOp', 0, { op: 'fill', range, dir: 'down', mode: 'auto', src: { r0: 30, c0: COL, r1: 31, c1: COL } })
    await settle([a.collab, b.collab])
    expect(await col(b.client, 30, 34)).toBe('1,2,3,4,5')
    // Bob types elsewhere meanwhile
    await b.client.call('xlsx.set', 0, [{ r: 40, c: COL, input: 'bob' }])
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { ...range, r0: 31 }, dir: 'down' })
    await settle([a.collab, b.collab])
    expect(await col(a.client, 30, 34)).toBe('1,2,2,2,2')
    expect(getLocalHistory(a.client)).toEqual({ undo: 2, redo: 0 })
    // one Undo: the cells are as they were before the drag, Bob's cell stays, and both replicas agree
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect(await col(a.client, 30, 34)).toBe('1,2,,,')
    expect(await col(b.client, 30, 34)).toBe('1,2,,,')
    expect(await col(a.client, 40, 40)).toBe('bob')
    expect(await col(b.client, 40, 40)).toBe('bob')
    expect(await dump(a.client)).toBe(await dump(b.client))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  test('a series fill loses its source: the rows taken, or its range: dropped', () => {
    // every source row deleted, the rest of the range is not: nothing is left to continue
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('deleteRows', 8, 5))).toBeNull()
    // the range gone with it
    expect(after(series(R(10, 16), R(10, 11)), rowsOp('deleteRows', 5, 20))).toBeNull()
    // a source cut short keeps what is left of it
    expect(after(series(R(10, 16), R(10, 12)), rowsOp('deleteRows', 11, 2))).toEqual(series(R(10, 14), R(10, 10)))
  })
})

describe('collab xlsx: a new session on the same workbook', () => {
  test('a session started again (another user name, another address) goes on from the last one: nothing is applied twice', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 1)
    const b = await open(hub, 'Bob', () => 1)
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: '1' }])
    await b.client.call('xlsx.set', 0, [{ r: 11, c: 10, input: '=J12+1' }])
    // a row put in by Bob: applied again over the workbook that has it, every row below moved down twice
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 1 })
    await settle([a.collab, b.collab])
    // what a host does when the name of its user changes: the session closed, a new one started on the same client
    a.collab.close()
    const again = startCollab(a.client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name: 'Ann B.' } })
    await settle([again, b.collab])
    await a.client.call('xlsx.set', 0, [{ r: 13, c: 9, input: 'after' }])
    await settle([again, b.collab])
    expect(again.status).toBe('live')
    expect(await dump(a.client)).toBe(await dump(b.client))
    expect((await a.client.call('xlsx.cell', 0, 12, 9))?.value).toBe('1')
    expect((await b.client.call('xlsx.cell', 0, 13, 9))?.value).toBe('after')
    again.close()
    b.collab.close()
  })

  test('a session for another shared document on a workbook that holds the changes of one is refused', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    await settle([a.collab])
    await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'in x' }])
    await settle([a.collab])
    a.collab.close()
    const other = startCollab(a.client, { transport: new MemoryTransport(hub, () => 0), room: 'y', user: { name: 'Ann' } })
    await other.session.idle()
    await sleep(20)
    expect(other.status).toBe('error')
    expect(other.session.error).toContain('reopen it')
    // no edit goes through it
    expect(await a.client.call('xlsx.set', 0, [{ r: 11, c: 9, input: 'no' }]).then(() => 'went', (e: Error) => e.message)).toContain('reopen it')
    other.close()
  })
})
