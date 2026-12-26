import { describe, expect, test } from 'bun:test'
import { CollabHub, type HubOptions } from '../src/collab/hub'
import { CollabSession, type Adapter } from '../src/collab/session'
import { MemoryBlobStore, RoomStore } from '../src/collab/store'
import { MemoryTransport } from '../src/collab/transport'
import { OPS_REV, type Batch, type HubMsg } from '../src/collab/protocol'

/** a document that is a list of words: every op appends one (order is all there is to merge) */
class Words implements Adapter<string> {
  words: string[] = []
  /** what `digest` says (null: no fingerprint at all) */
  print: (() => string) | null = () => this.words.join(' ')
  transform(op: string) {
    return op
  }
  apply(op: string) {
    this.words.push(op)
    return { undo: op }
  }
  revert() {
    this.words.pop()
  }
  conflicts() {
    return true
  }
  digest() {
    return this.print?.()
  }
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** the hub of the moment: a restarted server is another hub, the clients' transports stay */
function swappable(first: CollabHub) {
  const at = { hub: first }
  const proxy = { connect: (...a: Parameters<CollabHub['connect']>) => at.hub.connect(...a) } as unknown as CollabHub
  return { at, proxy }
}

function client(hub: CollabHub, name: string, opts: { latency?: number; digestDelay?: number } = {}) {
  const adapter = new Words()
  const transport = new MemoryTransport(hub, opts.latency ?? 0)
  const session = new CollabSession<string>(transport, adapter, { room: 'r', user: { name }, digestDelay: opts.digestDelay ?? 60_000 })
  return { adapter, transport, session }
}

async function until(cond: () => boolean, what: string, tick?: () => unknown) {
  for (let i = 0; i < 300; i++) {
    if (cond()) return
    await tick?.()
    await sleep(5)
  }
  throw new Error(`timed out: ${what}`)
}

/** `word` as a batch of its own: submitted, then acknowledged (`tick` stores what waits, when storage waits) */
async function put(c: ReturnType<typeof client>, word: string, tick?: () => unknown) {
  await c.session.submit(word)
  await until(() => c.session.pending === 0, `${word} acknowledged`, tick)
}

describe('ops that are no objects', () => {
  /** a word that comes after another is marked; `told`: what `landed` was told, where there is one */
  class Marked extends Words {
    told: unknown[] = []
    landed?: Adapter<string>['landed']
    constructor(landed: boolean) {
      super()
      if (landed) this.landed = (...x) => void this.told.push(x)
    }
    override transform(op: string, prior = '') {
      return op < prior ? op : `${op}'`
    }
  }
  for (const landed of [false, true])
    test(`words at the same moment, each made another by the other${landed ? ', and what each did told' : ''}`, async () => {
      const hub = new CollabHub()
      const [a, b] = ['Ann', 'Bob'].map((name) => {
        const adapter = new Marked(landed)
        return { adapter, session: new CollabSession<string>(new MemoryTransport(hub, 1), adapter, { room: 'r', user: { name }, digestDelay: 60_000 }) }
      })
      await until(() => a.session.status === 'live' && b.session.status === 'live', 'live')
      await Promise.all([a.session.submit('x'), b.session.submit('a')])
      await until(() => a.session.pending + b.session.pending === 0 && a.adapter.words.length + b.adapter.words.length === 4, 'acknowledged')
      expect([a.session.status, b.session.status]).toEqual(['live', 'live'])
      expect(b.adapter.words).toEqual(a.adapter.words)
      expect([a, b].map((c) => c.adapter.told.length)).toEqual(landed ? [1, 1] : [0, 0])
    })
})

describe('a batch reaches the clients once it is stored', () => {
  test('not before: its author keeps it pending, the others do not see it', async () => {
    const waits: (() => void)[] = []
    const hub = new CollabHub({ onBatch: () => new Promise<void>((r) => waits.push(r)) })
    const a = client(hub, 'Ann')
    const b = client(hub, 'Bob')
    await until(() => a.session.status === 'live' && b.session.status === 'live', 'live')
    await a.session.submit('one')
    await until(() => waits.length === 1, 'sequenced')
    await sleep(20)
    expect(a.session.pending).toBe(1)
    expect(b.adapter.words).toEqual([])
    expect(hub.rooms.get('r')!.published).toBe(0)
    waits[0]()
    await until(() => a.session.pending === 0 && b.adapter.words.length === 1, 'sent')
    expect(b.adapter.words).toEqual(['one'])
    expect(a.session.rev).toBe(1)
    a.session.close()
    b.session.close()
  })

  test('in sequence order, whatever order the storage finishes in', async () => {
    const waits: (() => void)[] = []
    const hub = new CollabHub({ onBatch: () => new Promise<void>((r) => waits.push(r)) })
    const a = client(hub, 'Ann')
    const b = client(hub, 'Bob')
    const c = client(hub, 'Cid')
    await until(() => [a, b, c].every((x) => x.session.status === 'live'), 'live')
    await a.session.submit('a')
    await until(() => waits.length === 1, 'a sequenced')
    await b.session.submit('b')
    await until(() => waits.length === 2, 'b sequenced')
    waits[1]()
    await sleep(20)
    expect(c.adapter.words).toEqual([])
    waits[0]()
    await until(() => c.adapter.words.length === 2, 'both sent')
    expect(c.adapter.words).toEqual(['a', 'b'])
    for (const x of [a, b, c]) x.session.close()
  })

  test('storage that cannot take it resets the room', async () => {
    const hub = new CollabHub({ onBatch: () => Promise.reject(new Error('disk full')) })
    const a = client(hub, 'Ann')
    await until(() => a.session.status === 'live', 'live')
    await a.session.submit('one')
    await until(() => a.session.status === 'error', 'error')
    expect(a.session.error).toContain('disk full')
    // the change it could not store is still in this copy, and the message says how to keep it
    expect(a.adapter.words).toEqual(['one'])
    expect(a.session.pending).toBe(1)
    expect(a.session.error).toContain('One change of yours is not in the shared copy: save this copy first')
    a.session.close()
  })

  test('a hub that stops before storing loses nothing a client had: the author sends it again', async () => {
    // (the failure of the audit: a3 and a4 acknowledged, lost with the hub, and Ann went on with a history the
    // restarted room no longer had — the batches numbered in their place were skipped as applied)
    const blobs = new MemoryBlobStore()
    const start = () => {
      const store = new RoomStore(blobs, { flushMs: 100_000 })
      return { store, hub: new CollabHub({ onBatch: (r, b) => store.append(r, b), loadLog: (r) => store.load(r) }) }
    }
    let srv = start()
    await srv.store.create('r', new Uint8Array([1]), { name: 'f', type: 'x' })
    const { at, proxy } = swappable(srv.hub)
    const a = client(proxy, 'Ann')
    const b = client(proxy, 'Bob')
    const flush = () => srv.store.flush()
    await until(() => a.session.status === 'live' && b.session.status === 'live', 'live')
    await put(a, 'a1', flush)
    await put(a, 'a2', flush)
    await until(() => b.adapter.words.length === 2, 'a1 a2 at Bob')
    b.transport.drop()
    await a.session.submit('a3')
    await a.session.submit('a4')
    await sleep(20)
    expect(a.session.pending).toBe(2)
    // the crash: a3 and a4 were never stored
    a.transport.drop()
    srv = start()
    at.hub = srv.hub
    b.transport.connect()
    await until(() => b.session.status === 'live', 'Bob back')
    await put(b, 'b1', flush)
    await put(b, 'b2', flush)
    a.transport.connect()
    await until(() => a.session.pending === 0 && a.session.rev === b.session.rev, 'converged', flush)
    expect(a.session.status).toBe('live')
    expect(a.adapter.words).toEqual(b.adapter.words)
    expect([...a.adapter.words].sort()).toEqual(['a1', 'a2', 'a3', 'a4', 'b1', 'b2'])
    a.session.close()
    b.session.close()
  })
})

describe('a client reconnects to the history it had, or is told it cannot', () => {
  test('a hub that lost batches and numbered others in their place resets the client', async () => {
    // a hub whose storage does not make it wait (onBatch returns nothing) can still lose what it acknowledged: the
    // client that had it must not go on as if the room were its history
    const stored: Batch[] = []
    const make = () => new CollabHub({ onBatch: (_r, b) => void stored.push(b), loadLog: () => stored.slice(0, 2) })
    const { at, proxy } = swappable(make())
    const a = client(proxy, 'Ann')
    const b = client(proxy, 'Bob')
    await until(() => a.session.status === 'live' && b.session.status === 'live', 'live')
    for (const w of ['a1', 'a2']) await put(a, w)
    await until(() => b.adapter.words.length === 2, 'a1 a2')
    b.transport.drop()
    for (const w of ['a3', 'a4']) await put(a, w)
    expect(a.session.rev).toBe(4)
    a.transport.drop()
    stored.length = 2
    at.hub = make()
    b.transport.connect()
    await until(() => b.session.status === 'live', 'Bob back')
    for (const w of ['b1', 'b2']) await put(b, w)
    expect(b.session.rev).toBe(4)
    a.transport.connect()
    await until(() => a.session.status === 'error', 'Ann told')
    expect(a.session.error).toContain('reset')
    a.session.close()
    b.session.close()
  })

  test('the history it had: it goes on', async () => {
    const hub = new CollabHub()
    const a = client(hub, 'Ann')
    const b = client(hub, 'Bob')
    await until(() => a.session.status === 'live' && b.session.status === 'live', 'live')
    await a.session.submit('a1')
    await until(() => b.adapter.words.length === 1, 'a1')
    b.transport.drop()
    await a.session.submit('a2')
    b.transport.connect()
    await until(() => b.adapter.words.length === 2 && b.session.status === 'live', 'Bob caught up')
    expect(b.adapter.words).toEqual(['a1', 'a2'])
    a.session.close()
    b.session.close()
  })
})

describe('sites', () => {
  test('a site is given back with its key only', async () => {
    const hub = new CollabHub()
    const a = client(hub, 'Ann')
    await until(() => a.session.status === 'live', 'live')
    const site = a.session.site
    a.transport.drop()
    a.transport.connect()
    await until(() => a.session.status === 'live', 'back')
    expect(a.session.site).toBe(site)

    // someone who names that site without its key gets another one
    const msgs: HubMsg[] = []
    const conn = hub.connect((m) => msgs.push(m))
    a.transport.drop()
    conn.receive({ t: 'hello', room: 'r', user: { name: 'Eve' }, have: 0, site, key: 'not-the-key', rev: OPS_REV })
    await until(() => msgs.length > 0, 'welcome')
    const w = msgs[0] as Extract<HubMsg, { t: 'welcome' }>
    expect(w.t).toBe('welcome')
    expect(w.site).not.toBe(site)
    conn.close()
    a.session.close()
  })
})

describe('batches the room could not merge for everyone are refused', () => {
  test('based below what a client joining from the latest snapshot holds', async () => {
    const hub = new CollabHub()
    const a = client(hub, 'Ann')
    await until(() => a.session.status === 'live', 'live')
    for (let i = 1; i <= 6; i++) await put(a, `w${i}`)
    expect(a.session.rev).toBe(6)
    // a snapshot at 6 whose context holds 5 and 6 only: a batch based at 3 is one its joiners could not merge
    expect(hub.snapshot('r', { seq: 6, ctx: a.session.context(2) })).toBe(true)
    const msgs: HubMsg[] = []
    const conn = hub.connect((m) => msgs.push(m))
    conn.receive({ t: 'hello', room: 'r', user: { name: 'Old' }, have: 3, rev: OPS_REV })
    await until(() => msgs.some((m) => m.t === 'welcome'), 'welcome')
    conn.receive({ t: 'ops', id: 'late', base: 3, ops: ['x'] })
    await until(() => msgs.some((m) => m.t === 'error'), 'refused')
    expect(msgs.find((m) => m.t === 'error')).toMatchObject({ message: expect.stringContaining('too old') })
    expect(hub.rooms.get('r')!.seq).toBe(6)
    // based at 4, it is merged
    conn.receive({ t: 'ops', id: 'ok', base: 4, ops: ['y'] })
    await until(() => hub.rooms.get('r')!.seq === 7, 'merged')
    conn.close()
    a.session.close()
  })
})

describe('copies that went their own way are found', () => {
  const setup = async (n: number, opts: HubOptions = {}) => {
    const hub = new CollabHub(opts)
    const cs = Array.from({ length: n }, (_, i) => client(hub, `u${i}`, { digestDelay: 10 }))
    await until(() => cs.every((c) => c.session.status === 'live'), 'live')
    await cs[0].session.submit('w')
    await until(() => cs.every((c) => c.session.rev === 1 && c.session.pending === 0), 'w everywhere')
    return cs
  }

  test('the same copies: nothing happens', async () => {
    const cs = await setup(3)
    await sleep(80)
    expect(cs.map((c) => c.session.status)).toEqual(['live', 'live', 'live'])
    for (const c of cs) c.session.close()
  })

  test('one copy unlike the others: that client stops, the others go on', async () => {
    const hub = new CollabHub()
    const cs = Array.from({ length: 3 }, (_, i) => client(hub, `u${i}`, { digestDelay: 10 }))
    cs[2].adapter.print = () => 'something else'
    await until(() => cs.every((c) => c.session.status === 'live'), 'live')
    const told: number[] = []
    cs[2].session.on('diverged', (seq) => told.push(seq))
    await cs[0].session.submit('w')
    await until(() => cs[2].session.status === 'error', 'the odd one stops')
    expect(told).toEqual([1])
    expect(cs[2].session.error).toContain('out of step')
    await sleep(50)
    expect([cs[0].session.status, cs[1].session.status]).toEqual(['live', 'live'])
    for (const c of cs) c.session.close()
  })

  test('two copies that differ: both stop (neither is known to be the room’s)', async () => {
    const hub = new CollabHub()
    const cs = Array.from({ length: 2 }, (_, i) => client(hub, `u${i}`, { digestDelay: 10 }))
    cs[1].adapter.print = () => 'something else'
    await until(() => cs.every((c) => c.session.status === 'live'), 'live')
    await cs[0].session.submit('w')
    await until(() => cs.every((c) => c.session.status === 'error'), 'both stop')
    for (const c of cs) c.session.close()
  })

  /** raw connections to the hub, to say exactly when each copy reports what */
  const raw = async (hub: CollabHub, n: number) => {
    const cs = Array.from({ length: n }, (_, i) => {
      const got: HubMsg[] = []
      const conn = hub.connect((m) => got.push(m))
      conn.receive({ t: 'hello', room: 'r', user: { name: `u${i}` } })
      return { conn, got, told: () => got.filter((m) => m.t === 'diverged').map((m) => (m as { seq: number }).seq) }
    })
    await until(() => cs.every((c) => c.got.some((m) => m.t === 'welcome')), 'welcomed')
    cs[0].conn.receive({ t: 'ops', id: 'x.1.a', base: 0, ops: ['w'] })
    await until(() => hub.rooms.get('r')?.published === 1, 'sequenced')
    return cs
  }

  test('a first pair of reports that differ decides nothing while a third copy has not reported; its report does', async () => {
    const cs = await raw(new CollabHub(), 3)
    cs[0].conn.receive({ t: 'digest', seq: 1, d: 'good' })
    cs[1].conn.receive({ t: 'digest', seq: 1, d: 'bad' })
    await sleep(10)
    expect(cs.map((c) => c.told())).toEqual([[], [], []])
    cs[2].conn.receive({ t: 'digest', seq: 1, d: 'good' })
    await sleep(10)
    expect(cs.map((c) => c.told())).toEqual([[], [1], []])
    // told once, whatever else is reported at that seq; a late copy that differs is told too
    cs[1].conn.receive({ t: 'digest', seq: 1, d: 'bad' })
    await sleep(10)
    expect(cs[1].told()).toEqual([1])
  })

  test('two copies that differ, with an arbiter: only the one unlike the room’s log is told', async () => {
    const asked: [string, number][] = []
    const cs = await raw(new CollabHub({ arbiter: async (room, seq) => (asked.push([room, seq]), 'good') }), 2)
    cs[0].conn.receive({ t: 'digest', seq: 1, d: 'bad' })
    cs[1].conn.receive({ t: 'digest', seq: 1, d: 'good' })
    await until(() => cs[0].told().length > 0, 'told')
    await sleep(10)
    expect(asked).toEqual([['r', 1]])
    expect(cs.map((c) => c.told())).toEqual([[1], []])
  })

  test('an arbiter that fails (or knows nothing): both are told, as without one', async () => {
    const cs = await raw(new CollabHub({ arbiter: () => Promise.reject(new Error('no file')) }), 2)
    const err = console.error
    console.error = () => {}
    try {
      cs[0].conn.receive({ t: 'digest', seq: 1, d: 'a' })
      cs[1].conn.receive({ t: 'digest', seq: 1, d: 'b' })
      await until(() => cs.every((c) => c.told().length > 0), 'both told')
    } finally {
      console.error = err
    }
    expect(cs.map((c) => c.told())).toEqual([[1], [1]])
  })

  test('a hub that does not compare fingerprints (one from before them) is sent none, and the session goes on', async () => {
    const hub = new CollabHub()
    const sent: string[] = []
    // the hub as an older version is: no `digest` in its welcome, and a `digest` message refused as malformed
    const older = {
      connect(send: (m: HubMsg) => void) {
        const conn = hub.connect((m) => {
          if (m.t !== 'welcome') return send(m)
          const { digest: _, ...rest } = m
          send(rest)
        })
        return {
          receive: (m: Parameters<typeof conn.receive>[0]) => {
            sent.push(m.t)
            if (m.t === 'digest') return send({ t: 'error', message: 'Malformed message' })
            conn.receive(m)
          },
          close: () => conn.close(),
        }
      },
    } as unknown as CollabHub
    const a = client(older, 'Ann', { digestDelay: 5 })
    await until(() => a.session.status === 'live', 'live')
    await put(a, 'w')
    await sleep(40)
    expect(sent).not.toContain('digest')
    expect(a.session.status).toBe('live')
    a.session.close()
  })

  test('no fingerprint is reported while a change of its own is pending', async () => {
    const waits: (() => void)[] = []
    const hub = new CollabHub({ onBatch: () => new Promise<void>((r) => waits.push(r)) })
    const seen: string[] = []
    const a = client(hub, 'Ann', { digestDelay: 5 })
    a.adapter.print = () => {
      seen.push(a.adapter.words.join(' '))
      return 'x'
    }
    await until(() => a.session.status === 'live', 'live')
    seen.length = 0
    await a.session.submit('mine')
    await sleep(40)
    expect(seen).toEqual([])
    waits[0]()
    await until(() => seen.length === 1, 'reported once stored and sent')
    expect(seen).toEqual(['mine'])
    a.session.close()
  })
})

describe('RoomStore', () => {
  test('append resolves once the batch is written, and not before', async () => {
    const store = new RoomStore(new MemoryBlobStore(), { flushMs: 100_000 })
    await store.create('r', new Uint8Array([1]), { name: 'f', type: 'x' })
    let done = false
    const p = store.append('r', { seq: 1, site: 1, base: 0, id: 'a', ops: [] }).then(() => (done = true))
    await sleep(10)
    expect(done).toBe(false)
    await store.flush('r')
    await p
    expect(done).toBe(true)
    expect((await store.batches('r', 0)).map((b) => b.id)).toEqual(['a'])
  })

  test('a write that fails is tried again, and the batch waits meanwhile', async () => {
    const blobs = new MemoryBlobStore()
    let fail = 1
    const flaky = { ...blobs, get: blobs.get.bind(blobs), list: blobs.list.bind(blobs), delete: blobs.delete.bind(blobs), put: async (k: string, d: Uint8Array) => (k.includes('/ops/') && fail-- > 0 ? Promise.reject(new Error('down')) : blobs.put(k, d)) }
    const store = new RoomStore(flaky, { flushMs: 0, onError: () => {} })
    await store.create('r', new Uint8Array([1]), { name: 'f', type: 'x' })
    await store.append('r', { seq: 1, site: 1, base: 0, id: 'a', ops: [] })
    expect((await store.batches('r', 0)).map((b) => b.id)).toEqual(['a'])
  })

  test('a room with no file: the batch is refused, not dropped as if stored', async () => {
    const errors: string[] = []
    const store = new RoomStore(new MemoryBlobStore(), { flushMs: 0, onError: (e) => errors.push(e.message) })
    await expect(store.append('nowhere', { seq: 1, site: 1, base: 0, id: 'a', ops: [] })).rejects.toThrow('no file')
    expect(errors.length).toBe(1)
  })

  test('a caller that does not wait for append is not left with an unhandled rejection', async () => {
    const unhandled: unknown[] = []
    const on = (e: unknown) => unhandled.push(e)
    process.on('unhandledRejection', on)
    try {
      const store = new RoomStore(new MemoryBlobStore(), { flushMs: 0, onError: () => {} })
      store.append('nowhere', { seq: 1, site: 1, base: 0, id: 'a', ops: [] })
      await store.flush('nowhere')
      await sleep(20)
    } finally {
      process.off('unhandledRejection', on)
    }
    expect(unhandled).toEqual([])
  })

  test('a snapshot past the head (a save that stopped before the head moved) is not a version', async () => {
    const blobs = new MemoryBlobStore()
    const store = new RoomStore(blobs)
    const head = await store.create('r', new Uint8Array([1]), { name: 'f', type: 'x' })
    await blobs.put(`r/${head.epoch}/snap/000000000009.json`, new TextEncoder().encode(JSON.stringify({ seq: 9, size: 1, time: 0 })))
    expect((await store.versions('r')).map((v) => v.seq)).toEqual([0])
  })

  test('old snapshots that cannot be deleted do not undo the save of a new one', async () => {
    const blobs = new MemoryBlobStore()
    const errors: string[] = []
    const store = new RoomStore({ ...blobs, get: blobs.get.bind(blobs), put: blobs.put.bind(blobs), list: blobs.list.bind(blobs), delete: () => Promise.reject(new Error('denied')) }, { keep: 1, onError: (e) => errors.push(e.message) })
    const head = await store.create('r', new Uint8Array([1]), { name: 'f', type: 'x' })
    const next = await store.save('r', head, { seq: 3, ctx: [] }, new Uint8Array([2]))
    expect(next?.seq).toBe(3)
    expect((await store.head('r'))?.seq).toBe(3)
    expect(errors).toContain('denied')
  })
})
