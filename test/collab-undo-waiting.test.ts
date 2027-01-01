/**
 * Undo and Redo pressed while the room does not have the step yet (no connection, a slow one): what others did meanwhile
 * stays as they left it, as when the keys are pressed once that was heard.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import { getLocalHistory } from '../src/collab/hosts'
import type { ClientMsg, Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { UnsentHead, UnsentItem } from '../src/collab/unsent'
import type { SlideEl } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { Disk, Page } from './unsent-disk'
import { at, book, rows, unzip } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Format = 'xlsx' | 'pptx'
type Ops = Extract<ClientMsg, { t: 'ops' }>

class Line extends MemoryTransport {
  sent: Ops[] = []
  onSend?: (m: Ops) => void
  /** what each of the next batches waits for on its way */
  gates: Promise<void>[] = []
  override send(m: ClientMsg) {
    if (m.t !== 'ops') return super.send(m)
    this.sent.push(decode(encode(m)) as Ops)
    this.onSend?.(m)
    const gate = this.gates.shift()
    if (gate) void gate.then(() => super.send(m))
    else super.send(m)
  }
}

interface Copy {
  format: Format
  client: DocumentClient
  collab: Collab
  line: Line
  /** the steps left as they were, which their author was told */
  left: string[]
}

interface Room {
  hub: CollabHub
  file: Blob
  a: Copy
  b: Copy
  /** how long what Bob and the hub say to each other takes */
  lag: { ms: number }
}

const DECK = Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob
const BOOK = () => book({ sheets: [{ name: 'Data', rows: rows([['a', 'b', 'c'], [1, 2, 3], [4, 5, 6], [7, 8, 9]]) }] })

async function join(format: Format, hub: CollabHub, name: string, file: Blob, o: { lag?: () => number; base?: number; page?: Page } = {}): Promise<Copy> {
  const client = await DocumentClient.open(file, { worker: false })
  if (format === 'xlsx') await client.call('xlsx.load', 0)
  const line = new Line(hub, o.lag ?? 0)
  const left: string[] = []
  client.on('collab:left', (kind) => left.push(kind))
  const collab = startCollab(client, { transport: line, room: 'r', user: { name }, base: o.base, keepUnsent: o.page ?? false })
  await until(() => collab.status === 'live')
  return { format, client, collab, line, left }
}

async function until(check: () => boolean) {
  for (let i = 0; i < 1000; i++) {
    if (check()) return
    await sleep(2)
  }
  throw new Error('timed out')
}

async function settle(...cs: Copy[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    for (const c of cs) if (c.collab.status === 'error') throw new Error(c.collab.session.error)
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function room(format: Format): Promise<Room> {
  const hub = new CollabHub()
  const file = format === 'pptx' ? DECK : await BOOK()
  const lag = { ms: 0 }
  const r = { hub, file, lag, a: await join(format, hub, 'Ann', file), b: await join(format, hub, 'Bob', file, { lag: () => lag.ms }) }
  await settle(r.a, r.b)
  return r
}

/** Bob does `bob` before he hears of what Ann does: without a connection, or with a slow one */
async function apart({ a, b, lag }: Room, wait: 'offline' | 'slow', ann: () => Promise<unknown>, bob: () => Promise<unknown>) {
  if (wait === 'offline') b.line.drop()
  else lag.ms = 40
  await ann()
  await settle(a)
  await bob()
  if (wait === 'offline') b.line.connect()
  await settle(a, b)
}

const digest = (c: Copy) => c.client.direct('collab.digest')

/** the copies are one document, and so are one that joins now and one that joins from a snapshot */
async function same({ hub, file, a, b }: Room) {
  await settle(a, b)
  const { format } = a
  const late = await join(format, hub, 'Cat', file)
  const server = await DocumentClient.open(file, { worker: false })
  const rooms = (hub as unknown as { rooms: Map<string, { log: never[] }> }).rooms
  const snap = decode(encode(await compact(server, { batches: rooms.get('r')!.log }))) as Snapshot
  const saved = await server.call('save')
  hub.snapshot('r', snap)
  const later = await join(format, hub, 'Dan', saved, { base: snap.seq })
  await settle(a, b, late, later)
  const all = await Promise.all([a, b, late, later].map(digest))
  expect(all).toEqual(all.map(() => all[0]))
  for (const c of [late, later]) c.collab.close()
}

const WAITS = ['offline', 'slow'] as const

describe('presentations', () => {
  const shapes = (c: Copy, slide: number, ops: unknown[]) => c.client.call('pptx.shapes', slide, ops as never)
  const text = (c: Copy, slide: number, sid: number, t: string, cell?: [number, number]) => c.client.call('pptx.setText', slide, sid, [{ runs: [{ text: t }] }], cell)
  const undo = (c: Copy) => c.client.call('pptx.undo', false)
  const redo = (c: Copy) => c.client.call('pptx.undo', true)

  type El<T extends SlideEl['t']> = Extract<SlideEl, { t: T }>

  /** a text box of the first slide, and a table with the slide it is on */
  async function find(c: Copy) {
    const box = (await c.client.call('pptx.slide', 0)).els.find((e): e is El<'shape'> => e.t === 'shape' && !!e.text && e.top !== undefined)!
    for (let i = 0; ; i++) {
      const table = (await c.client.call('pptx.slide', i)).els.find((e): e is El<'table'> => e.t === 'table' && e.top !== undefined)
      if (table) return { box, table, on: i }
    }
  }
  const xml = async (c: Copy, ...slides: number[]) => {
    const z = await unzip(await c.client.call('save'))
    return Promise.all(slides.map((i) => z.text(`ppt/slides/slide${i + 1}.xml`)))
  }

  for (const wait of WAITS)
    test(`what was deleted is back as the others left it (${wait})`, async () => {
      const r = await room('pptx')
      const { a, b } = r
      const { box, table, on } = await find(a)
      let anns: string[] = []
      await apart(
        r,
        wait,
        async () => {
          await text(a, 0, box.sid!, 'by Ann')
          await shapes(a, 0, [{ op: 'xfrm', top: box.top, box: { ...box.box, x: box.box.x + 30 } }])
          await shapes(a, 0, [{ op: 'fill', top: box.top, color: '#ff0000' }])
          await text(a, on, table.sid!, 'her cell', [0, 0])
          anns = await xml(a, 0, on)
        },
        async () => {
          await shapes(b, 0, [{ op: 'delete', top: box.top }])
          await shapes(b, on, [{ op: 'delete', top: table.top }])
          await undo(b)
          await undo(b)
        },
      )
      expect(anns[0]).toContain('by Ann')
      expect(anns[1]).toContain('her cell')
      expect(await xml(a, 0, on)).toEqual(anns)
      expect(await xml(b, 0, on)).toEqual(anns)
      await same(r)
    })

  test('with Redo and another Undo after it, each of several steps', async () => {
    const r = await room('pptx')
    const { a, b } = r
    const { box } = await find(a)
    let anns: string[] = []
    await apart(
      r,
      'offline',
      async () => {
        await text(a, 0, box.sid!, 'by Ann')
        await settle(a)
        await shapes(a, 0, [{ op: 'line', top: box.top, color: '#00ff00' }])
        anns = await xml(a, 0)
      },
      async () => {
        await shapes(b, 0, [{ op: 'format', top: box.top, set: { b: true } }])
        await text(b, 0, box.sid!, 'by Bob')
        await shapes(b, 0, [{ op: 'delete', top: box.top }])
        for (const key of [undo, undo, redo, redo, undo, undo, undo, redo, undo]) await key(b)
      },
    )
    expect(await xml(a, 0)).toEqual(anns)
    expect(await b.client.call('pptx.history')).toEqual({ undo: 0, redo: 3 })
    // (made again now, they are on top of hers)
    await redo(b)
    await redo(b)
    await settle(a, b)
    const now = (await a.client.call('pptx.slide', 0)).els.find((e): e is El<'shape'> => e.t === 'shape' && e.sid === box.sid)!
    expect(now.text!.paras.flatMap((p) => p.runs.map((x) => ('text' in x ? x.text : ''))).join('')).toBe('by Bob')
    await same(r)
  })
})

describe('spreadsheets', () => {
  const range = (ref: string): Range => {
    const [a, b = a] = ref.split(':').map(at)
    return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
  }
  const op = (c: Copy, o: SheetOp) => c.client.call('xlsx.sheetOp', 0, o)
  const set = (c: Copy, ref: string, input: string) => c.client.call('xlsx.set', 0, [{ ...at(ref), input }])
  const undo = (c: Copy) => c.client.call('xlsx.undo')
  const redo = (c: Copy) => c.client.call('xlsx.redo')
  const cut = async (c: Copy, from: string, to: string) => {
    const clip = (await c.client.call('xlsx.copy', 0, range(from), true)) as XlsxClip
    const [g, d] = [range(from), range(to)]
    return op(c, { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true })
  }
  /** the cells that show something, by address, and the merged ones */
  async function cells(c: Copy) {
    const out: Record<string, string> = {}
    for (const row of (await c.client.call('xlsx.block', 0, 0, 20)).rows) for (const [col, shown] of row.cells) if (shown) out[String.fromCharCode(65 + col) + (row.r + 1)] = shown
    for (const [, ref] of (await (await unzip(await c.client.call('save'))).text('xl/worksheets/sheet1.xml')).matchAll(/<mergeCell ref="([^"]*)"/g)) out[ref] = 'merged'
    return out
  }

  const STEPS: Record<string, (c: Copy) => Promise<unknown>> = {
    'cells cleared': (c) => op(c, { op: 'clear', range: range('A1:C4') }),
    'a cell typed over': (c) => set(c, 'B2', 'Bob'),
    'cells filled': (c) => op(c, { op: 'fill', range: range('A1:C4'), dir: 'down' }),
    'cells sorted': (c) => op(c, { op: 'sort', range: range('A1:C4'), col: 0, desc: true }),
    'a word replaced': (c) => c.client.call('xlsx.replace', 0, '2', 'two'),
    'cells merged': (c) => op(c, { op: 'merge', range: range('A2:C3'), mode: 'all' }),
    'cells cut and pasted': (c) => cut(c, 'B2:C3', 'E5'),
    'cells pasted over hers': (c) => cut(c, 'A4:B4', 'B2'),
  }

  for (const wait of WAITS)
    test(`what was done and taken back leaves the cells of the others alone (${wait})`, async () => {
      for (const [name, step] of Object.entries(STEPS)) {
        const r = await room('xlsx')
        const { a, b } = r
        let anns = {}
        await apart(
          r,
          wait,
          async () => {
            await set(a, 'B2', 'Ann')
            await settle(a)
            await set(a, 'C3', 'hers')
            anns = await cells(a)
          },
          async () => {
            await step(b)
            await undo(b)
          },
        )
        expect([name, await cells(a), await cells(b), b.left]).toEqual([name, anns, anns, []])
        await same(r)
      }
    })

  test('and so it does where another took theirs back as well: what was nothing for a while is something again', async () => {
    for (const [name, step] of Object.entries(STEPS)) {
      const r = await room('xlsx')
      const { a, b } = r
      const before = await cells(a)
      await apart(
        r,
        'offline',
        async () => {
          await op(a, { op: 'clear', range: range('A1:C4') })
          await settle(a)
          await undo(a)
        },
        async () => {
          await step(b)
          await undo(b)
        },
      )
      expect([name, await cells(a), await cells(b), b.left]).toEqual([name, before, before, []])
      await same(r)
    }
  })

  test('with rows put in and deleted by the others, and Redo', async () => {
    const r = await room('xlsx')
    const { a, b } = r
    await apart(
      r,
      'offline',
      async () => {
        await op(a, { op: 'insertRows', at: 1, n: 1 })
        await op(a, { op: 'deleteRows', at: 4, n: 1 })
        await set(a, 'B4', 'Ann')
      },
      async () => {
        await op(b, { op: 'fill', range: range('A1:C3'), dir: 'down' })
        await op(b, { op: 'clear', range: range('B1:B4') })
        for (const key of [undo, undo, redo, undo]) await key(b)
      },
    )
    expect(await cells(a)).toEqual({ A1: 'a', B1: 'b', C1: 'c', A3: '1', B3: '2', C3: '3', A4: '4', B4: 'Ann', C4: '6' })
    await redo(b)
    await settle(a, b)
    expect(await cells(a)).toMatchObject({ B3: 'b', B4: 'b' })
    await undo(b)
    await same(r)
    expect(await cells(a)).toMatchObject({ B3: '2', B4: 'Ann' })
  })

  test('cells cut that others sorted meanwhile go back as long as the room does not have the cut, and no more after that', async () => {
    for (const waiting of [true, false]) {
      const r = await room('xlsx')
      const { a, b } = r
      let anns = {}
      await apart(
        r,
        'offline',
        async () => {
          await set(a, 'E6', 'Ann')
          await op(a, { op: 'sort', range: range('A1:C4'), col: 0, desc: true })
          anns = await cells(a)
        },
        async () => {
          await cut(b, 'B2:C3', 'E5')
          if (waiting) await undo(b)
        },
      )
      if (!waiting) {
        anns = await cells(a)
        await undo(b)
      }
      await same(r)
      // (left as it is then, and its author is told)
      expect([await cells(a), b.left]).toEqual([anns, waiting ? [] : ['undo']])
    }
  })

  test('of cells cut, an Undo on its way right behind the cut is left, and its author told, when another has changed them by then', async () => {
    const ACTS: Record<string, (c: Copy) => Promise<unknown>> = {
      'typed where they were': (c) => set(c, 'B2', 'Ann'),
      'sorted where they were': (c) => op(c, { op: 'sort', range: range('A1:C4'), col: 0, desc: true }),
      'deleted a row they were in': (c) => op(c, { op: 'deleteRows', at: 1, n: 1 }),
      'sorted where they are': (c) => op(c, { op: 'sort', range: range('E5:F6'), col: 4, desc: true }),
      'cut them on': (c) => cut(c, 'E5:F6', 'H1'),
    }
    for (const [name, act] of Object.entries(ACTS)) {
      const r = await room('xlsx')
      const { a, b } = r
      const [pressed, changed] = [Promise.withResolvers<void>(), Promise.withResolvers<void>()]
      b.line.gates = [pressed.promise, changed.promise]
      const { rev } = a.collab.session
      await cut(b, 'B2:C3', 'E5')
      await undo(b)
      pressed.resolve()
      await until(() => a.collab.session.rev > rev)
      await act(a)
      await settle(a)
      const anns = await cells(a)
      changed.resolve()
      await settle(a, b)
      expect([name, await cells(a), await cells(b), b.left]).toEqual([name, anns, anns, ['undo']])
      await same(r)
    }
  })

  test('whole rows, and hidden ones, are taken back also where that names cells past the last column', async () => {
    const sheet = async (c: Copy) => (await unzip(await c.client.call('save'))).text('xl/worksheets/sheet1.xml')
    for (const [name, lines] of Object.entries({ 'a column put in': 'insertCols', 'a column deleted': 'deleteCols' } as const)) {
      const r = await room('xlsx')
      const { a, b } = r
      let hers = ''
      await apart(
        r,
        'offline',
        async () => {
          await op(a, { op: lines, at: 1, n: 1 })
          hers = await sheet(a)
        },
        async () => {
          await b.client.call('xlsx.format', 0, { ...range('A2:A3'), c1: 16383 }, { b: true })
          await op(b, { op: 'hideRows', a: 1, b: 2, hidden: true })
          await undo(b)
          await undo(b)
        },
      )
      expect([name, await sheet(a), await sheet(b), b.left]).toEqual([name, hers, hers, []])
      await same(r)
    }
    // (and with nothing waiting, where the sheet is used up to there)
    const r = await room('xlsx')
    const { a, b } = r
    await set(a, 'XFA1', 'far')
    await settle(a, b)
    const was = await sheet(a)
    await op(b, { op: 'hideRows', a: 1, b: 2, hidden: true })
    await settle(a, b)
    expect(await sheet(a)).not.toBe(was)
    await undo(b)
    await settle(a, b)
    expect([await sheet(a), await sheet(b)]).toEqual([was, was])
  })

  test('a session started again on the document asks the same of what waits, and has its own history', async () => {
    const r = await room('xlsx')
    const { a, b, hub } = r
    await cut(b, 'B2:C3', 'E5')
    await settle(a, b)
    b.line.drop()
    await undo(b)
    await set(a, 'B2', 'Ann')
    await settle(a)
    const anns = await cells(a)
    b.collab.close()
    b.line = new Line(hub)
    b.collab = startCollab(b.client, { transport: b.line, room: 'r', user: { name: 'Bob' }, keepUnsent: false })
    await until(() => b.collab.status === 'live')
    await same(r)
    expect([await cells(a), b.left, getLocalHistory(b.client)]).toEqual([anns, ['undo'], { undo: 0, redo: 0 }])
  })

  test('one on its way stays as it was sent', async () => {
    const r = await room('xlsx')
    const { a, b, lag } = r
    b.line.drop()
    await op(b, { op: 'clear', range: range('A1:C4') })
    await undo(b)
    lag.ms = 20
    b.line.connect()
    await until(() => b.line.sent.length > 0)
    b.line.drop()
    await set(a, 'B2', 'Ann')
    await settle(a)
    b.line.connect()
    await settle(a, b)
    const [first, second] = b.line.sent
    expect(second.id).toBe(first.id)
    expect(second.ops).toEqual(first.ops)
    await same(r)
  })

  /** a device that takes its time to write */
  class Slow extends Page {
    onWrite?: () => void
    override async write(head: UnsentHead, change?: { clear?: boolean; put?: [number, UnsentItem][] }, remove?: string) {
      this.onWrite?.()
      await sleep(15)
      return super.write(head, change, remove)
    }
  }

  test('a line that breaks again before the batch is out: what others do until it is back stays as well', async () => {
    const r = await room('xlsx')
    const { a, hub, file } = r
    const page = new Slow(new Disk())
    const b = await join('xlsx', hub, 'Bo', file, { page })
    b.line.drop()
    await op(b, { op: 'clear', range: range('A1:C4') })
    await undo(b)
    await until(() => b.collab.kept)
    await set(a, 'B2', 'Ann')
    await settle(a)
    // (the batch is made up, and the device is told of it first)
    const held = b.collab.session as unknown as { inflight: unknown }
    page.onWrite = () => {
      if (!held.inflight) return
      page.onWrite = undefined
      b.line.drop()
    }
    b.line.connect()
    await until(() => !page.onWrite)
    expect(b.line.sent).toEqual([])
    await set(a, 'C3', 'hers')
    await settle(a)
    const anns = await cells(a)
    b.line.connect()
    await settle(a, b)
    expect([await cells(a), await cells(b)]).toEqual([anns, anns])
    expect(b.line.sent.length).toBe(1)
    b.collab.close()
    await same(r)
  })

  test('what goes out is what the device holds of it: a page after this one may take it up', async () => {
    const disk = new Disk()
    const r = await room('xlsx')
    const { a, hub, file } = r
    const b = await join('xlsx', hub, 'Bo', file, { page: new Slow(disk) })
    const held: unknown[] = []
    b.line.onSend = () => held.push(...[...disk.rows.values()].flatMap((x) => [...x.values()].map((it) => it.op)))
    b.line.drop()
    await op(b, { op: 'clear', range: range('A1:C4') })
    await undo(b)
    await until(() => b.collab.kept)
    await set(a, 'B2', 'Ann')
    await settle(a)
    b.line.connect()
    await settle(a, b)
    expect(held.length).toBe(2)
    expect(held).toEqual(b.line.sent.flatMap((m) => m.ops as unknown[]))
    expect((await cells(a)).B2).toBe('Ann')
    b.collab.close()
    await same(r)
  })
})
