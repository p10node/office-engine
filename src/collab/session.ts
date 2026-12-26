/**
 * Client side of the collaboration protocol (format-agnostic).
 *
 * Model: the hub totally orders batches of operations. Every client applies
 * the log in that order, each batch first transformed (deterministically)
 * against the concurrent batches sequenced before it — so all clients reach
 * the same state. Local operations are applied optimistically; when a remote
 * batch arrives while local ones are still unconfirmed, the client rebases:
 * reverts its pending ops, applies the remote batch, then replays the pending
 * ops transformed against it. Convergence therefore only needs `transform` and
 * `apply` to be deterministic (not the classic OT TP1/TP2 properties).
 *
 * Operations an adapter flags as `pessimistic` (structural ones that are hard
 * to rebase, like deleting a sheet) are not applied locally until the hub has
 * sequenced them.
 */
import { cssColor } from '../core/color'
import { OPS_REV, PEER_COLORS, type Batch, type Entry, type HubMsg, type PeerInfo, type UserInfo } from './protocol'
import type { Transport } from './transport'

export interface ApplyResult {
  /** whatever `revert` needs to undo the op exactly (local ops only) */
  undo?: unknown
  /** returned to the caller of `submit` */
  result?: unknown
}

export type ApplyKind = 'local' | 'replay' | 'remote'

/** an op as it was, and the one it was moved past then */
export type Before<Op> = [op: Op, by: Op]

export interface Adapter<Op> {
  /** resolves when the document can take operations (e.g. fully loaded) */
  ready?(): Promise<void>
  /**
   * `op` adjusted to apply after `prior`, a concurrent op of another site that was sequenced first.
   * Must be deterministic; return `op` itself when unaffected, null to drop it. `seen`: it is the other way round, `op`
   * was sequenced before `prior` and is adjusted for the ops made after `prior` (where the last one wins, that is `prior`).
   */
  transform(op: Op, prior: Op, seen?: boolean): Op | null
  /**
   * Whether an op another client sent is of a shape this adapter knows (default: any is). One that is not is left out of
   * its batch before anything is done with it, by every client alike.
   */
  takes?(op: Op): boolean
  /**
   * Async work before ops get applied (fetching resources, waiting for IME composition to end…),
   * so that `revert` / `apply` during a rebase can run without yielding to user input.
   */
  prepare?(ops: Op[]): Promise<void> | void
  /** applies `op` to the local document */
  apply(op: Op, kind: ApplyKind): Promise<ApplyResult> | ApplyResult
  /** exactly undoes a pending local op (given its `undo` token) */
  revert(undo: unknown): Promise<void> | void
  /**
   * These local ops (their `undo` tokens) were sequenced by the hub: they are in the room's history and are never
   * reverted. What the adapter keeps only to revert them exactly may go (what an op marked to be saved becomes the
   * document's for good).
   */
  sequenced?(undo: unknown[]): Promise<void> | void
  /** op must be sequenced by the hub before it is applied */
  pessimistic?(op: Op): boolean
  /** whether remote ops interact with pending local ones (default: true → rebase) */
  conflicts?(pending: Op[], remote: Op[]): boolean
  /**
   * `ops`, a batch of another client as it is about to be applied, were sent (`sent`) without having seen `prior`, the
   * ops of others sequenced before them (`ops` are transformed against them already; an op this left nothing of is in
   * neither)
   */
  merged?(ops: Op[], prior: Op[], sent: Op[]): void
  /**
   * Ops of another client are in the document: `ops` as they changed it with the pending local ops in it (null: nothing
   * was left to do), `were` as each was before it was moved past the local ops that changed it (the last ones), with each of those, `sent` as it came,
   * `alike` as `Adapter.alike` tells of the local ops it was made without. Not those that failed.
   */
  landed?(ops: (Op | null)[], were: Before<Op>[][], sent: Op[], alike: (Op[] | null)[]): void
  /** of each of `ops`, made one after the other: those of `prior`, made meanwhile (of the same document), that replaced some of the same (null: that cannot be told) */
  alike?(ops: Op[], prior: Op[]): (Op[] | null)[]
  /** after a remote batch / rebase was applied (views refresh here) */
  settled?(): void
  /**
   * A fingerprint of the document (a short string), the same on every replica that holds the same document: called
   * only when no local op is pending, so it is that of the room's document after batch `rev`. The hub compares the
   * clients' fingerprints of one `rev`, and a client whose copy differs from the others' stops (`diverged`) instead
   * of going on with a document that is no longer the room's. It must leave out what may differ between replicas
   * without being a difference of the document (view state, ids allocated per replica…): a fingerprint that does not
   * would stop clients whose documents are the same. Without it, nothing is compared.
   */
  digest?(): Promise<string | undefined> | string | undefined
}

export type CollabStatus = 'connecting' | 'syncing' | 'live' | 'offline' | 'error'

export interface Item<Op> {
  op: Op | null
  applied: boolean
  undo?: unknown
  /** pending `submit` of a pessimistic op */
  done?: (v: unknown) => void
  /** … and what ends it when the session stops before the op was sequenced */
  fail?: (e: Error) => void
}

export interface SessionEvents {
  status: CollabStatus
  peers: PeerInfo[]
  /** remote changes were applied */
  change: void
  error: Error
  /** this copy of the document is not the one the other clients hold after batch `seq` (the session stops) */
  diverged: number
}

export interface SessionOptions {
  room: string
  user: UserInfo
  /** canonical batches kept to transform late batches (default 5000) */
  logWindow?: number
  /** sequence number the opened file already contains: a snapshot (default 0, the original upload) */
  base?: number
  /**
   * What the session that had this document before handed over (see `handoff`): the batches it applied and its
   * changes not yet sequenced. The session goes on from there: started from `base`, it had the room's whole history
   * applied again to a document that held it already.
   */
  resume?: Promise<SessionState<unknown>> | SessionState<unknown>
  /** quiet time (ms) after a change before the document's fingerprint is reported (see `Adapter.digest`; default 1500) */
  digestDelay?: number
}

/** what a session hands to the one that takes over its document */
export interface SessionState<Op = unknown> {
  room: string
  base: number
  rev: number
  site: number
  /** the key the hub gave with `site` */
  key?: string
  joined: boolean
  counter: number
  log: Entry<Op>[]
  inflight: { id: string; base: number; items: Item<Op>[] } | null
  buffer: Item<Op>[]
  /** the session had stopped: the document is no longer the room's */
  error?: string
}

const notNull = <T>(x: T | null): x is T => x !== null

/**
 * A peer as the hub relays it. Its name and color are what another client chose: the color is used as a CSS
 * background by every view that shows the peer, so anything that is not a color (a url() would be requested by the
 * browsers of everyone in the room) is replaced by one of the palette.
 */
function checkedPeer(p: PeerInfo): PeerInfo {
  const site = Number.isFinite(p.site) ? p.site : 0
  return { ...p, name: typeof p.name === 'string' ? p.name.slice(0, 200) : '', color: cssColor(p.color) ?? PEER_COLORS[Math.abs(Math.trunc(site)) % PEER_COLORS.length] }
}

export class CollabSession<Op = unknown> {
  site = 0
  /** last applied sequence number */
  rev = 0
  status: CollabStatus = 'connecting'
  error?: string
  readonly peers = new Map<number, PeerInfo>()
  private log: Entry<Op>[] = []
  private inflight: { id: string; base: number; items: Item<Op>[] } | null = null
  private buffer: Item<Op>[] = []
  private queue: Promise<void>
  private joined = false
  private online = false
  private counter = 0
  private listeners = new Map<keyof SessionEvents, Set<(d: never) => void>>()
  private presence: unknown
  private presenceTimer?: ReturnType<typeof setTimeout>
  private presenceAt = 0
  private closed = false
  /** what the hub gave with `site`: the site is ours again when we reconnect */
  private key?: string
  private digestTimer?: ReturnType<typeof setTimeout>
  /** the hub compares fingerprints (`welcome.digest`): one that does not is sent none */
  private hubDigests = false
  /** the last `rev` whose fingerprint was reported */
  private digested = -1

  constructor(
    private transport: Transport,
    private adapter: Adapter<Op>,
    private opts: SessionOptions,
  ) {
    this.rev = opts.base ?? 0
    this.queue = Promise.resolve(adapter.ready?.()).catch((e) => this.fail((e as Error).message))
    const resume = opts.resume
    if (resume) this.queue = this.queue.then(() => resume).then((st) => (this.adopt(st as SessionState<Op>) ? transport.connect() : undefined))
    transport.onMessage = (m) => this.enqueue(() => this.onMessage(m))
    transport.onStatus = (s) => {
      if (s === 'open') {
        this.online = true
        transport.send(
          this.joined
            ? { t: 'hello', room: opts.room, user: opts.user, have: this.rev, last: this.last(), site: this.site, key: this.key, rev: OPS_REV }
            : { t: 'hello', room: opts.room, user: opts.user, base: opts.base || undefined, init: true, rev: OPS_REV },
        )
      } else if (s === 'closed') {
        this.online = false
        this.peers.clear()
        this.emit('peers', [])
        if (this.status !== 'error') this.setStatus(this.joined ? 'offline' : 'connecting')
      }
    }
    if (!resume) transport.connect()
  }

  /** takes over from the session before (see `SessionOptions.resume`); false when this one cannot go on */
  private adopt(st: SessionState<Op>): boolean {
    if (this.closed || this.status === 'error') return false
    const pending = !!st.inflight || st.buffer.length > 0
    if (!st.joined && !pending && !st.error) return true
    if (st.error) {
      this.fail(st.error)
      return false
    }
    if (st.room !== this.opts.room || st.base !== (this.opts.base ?? 0)) {
      this.fail('The document holds the changes of another shared document: reopen it to join this one')
      return false
    }
    this.rev = st.rev
    this.site = st.site
    this.key = st.key
    this.joined = st.joined
    this.counter = st.counter
    this.log = st.log
    this.inflight = st.inflight
    this.buffer = st.buffer
    return true
  }

  /**
   * What the next session on this document needs to go on from here: the batches applied, and the local changes not
   * yet sequenced (their callers were answered by `close`). Taken once what was queued was processed.
   */
  handoff(): SessionState<Op> {
    const copy = (it: Item<Op>): Item<Op> => ({ op: it.op, applied: it.applied, undo: it.undo, ...(it.done ? { done: () => {} } : {}) })
    return {
      room: this.opts.room,
      base: this.opts.base ?? 0,
      rev: this.rev,
      site: this.site,
      key: this.key,
      joined: this.joined,
      counter: this.counter,
      log: [...this.log],
      inflight: this.inflight && { ...this.inflight, items: this.inflight.items.map(copy) },
      buffer: this.buffer.map(copy),
      ...(this.status === 'error' ? { error: this.error ?? 'Collaboration stopped' } : {}),
    }
  }

  // ---------------------------------------------------------------- public API

  /** local ops not yet confirmed by the hub */
  get pending(): number {
    return (this.inflight?.items.length ?? 0) + this.buffer.length
  }

  /** a unique id for ops created by this client */
  nextId(): string {
    return `${this.site}.${++this.counter}.${Math.random().toString(36).slice(2, 6)}`
  }

  /** applies a local op (through the adapter) and shares it; resolves with the adapter's result */
  submit(op: Op): Promise<unknown> {
    return new Promise((resolve, reject) =>
      this.enqueue(async () => {
        if (this.status === 'error') return reject(new Error(this.error ?? 'Collaboration stopped'))
        if (this.closed) return reject(new Error('Collaboration closed'))
        if (this.adapter.pessimistic?.(op)) {
          this.buffer.push({ op, applied: false, done: resolve, fail: reject })
        } else {
          let res: ApplyResult
          try {
            res = await this.adapter.apply(op, 'local')
          } catch (e) {
            return reject(e)
          }
          this.buffer.push({ op, applied: true, undo: res.undo })
          resolve(res.result)
        }
        this.flush()
      }),
    )
  }

  /** registers a local op the caller already applied (synchronously); `undo` reverts it */
  push(op: Op, undo: unknown) {
    this.buffer.push({ op, applied: true, undo })
    this.enqueue(async () => this.flush())
  }

  setPresence(data: unknown) {
    this.presence = data
    if (this.presenceTimer) return
    const wait = Math.max(0, 80 - (Date.now() - this.presenceAt))
    this.presenceTimer = setTimeout(() => {
      this.presenceTimer = undefined
      this.presenceAt = Date.now()
      if (this.online && this.joined) this.transport.send({ t: 'presence', data: this.presence })
    }, wait)
  }

  on<K extends keyof SessionEvents>(event: K, fn: (d: SessionEvents[K]) => void): () => void {
    let set = this.listeners.get(event)
    if (!set) this.listeners.set(event, (set = new Set()))
    set.add(fn as (d: never) => void)
    return () => set!.delete(fn as (d: never) => void)
  }

  /** the last `limit` batches as applied here (the context of a snapshot taken at `rev`) */
  context(limit = this.opts.logWindow ?? 5000): Entry<Op>[] {
    return limit > 0 ? this.log.slice(-limit) : []
  }

  /** resolves once everything queued so far was processed */
  idle(): Promise<void> {
    return this.queue
  }

  close() {
    this.closed = true
    clearTimeout(this.presenceTimer)
    clearTimeout(this.digestTimer)
    this.transport.close()
    this.abandon('Collaboration closed')
    this.listeners.clear()
  }

  // ---------------------------------------------------------------- internals

  /** the id of the batch at `rev`, when known (from the log, or the context of the snapshot joined from) */
  private last(): string | undefined {
    const e = this.log[this.log.length - 1]
    return e && e.seq === this.rev ? e.id : undefined
  }

  /** after the document changed: its fingerprint is reported once things are quiet (see `Adapter.digest`) */
  private scheduleDigest() {
    if (!this.adapter.digest || !this.hubDigests || this.closed) return
    clearTimeout(this.digestTimer)
    this.digestTimer = setTimeout(() => this.enqueue(() => this.reportDigest()), this.opts.digestDelay ?? 1500)
  }

  private async reportDigest() {
    if (this.closed || this.status !== 'live' || !this.online || this.pending > 0 || this.rev === this.digested) return
    const rev = this.rev
    let d: string | undefined
    try {
      d = await this.adapter.digest!()
    } catch (e) {
      console.error('[office-engine collab] digest failed', e)
      return
    }
    // (a local op registered meanwhile, `push`, is in the document: the fingerprint is not the room's)
    if (!d || this.closed || this.rev !== rev || this.pending > 0) return
    this.digested = rev
    this.transport.send({ t: 'digest', seq: rev, d })
  }

  private emit<K extends keyof SessionEvents>(event: K, data: SessionEvents[K]) {
    for (const fn of this.listeners.get(event) ?? []) (fn as (d: SessionEvents[K]) => void)(data)
  }

  /** (read through a call: the status changes while the batches of a welcome are applied) */
  private statusNow(): CollabStatus {
    return this.status
  }

  private setStatus(s: CollabStatus) {
    if (this.status === s) return
    this.status = s
    this.emit('status', s)
  }

  /**
   * Stops the session. The document is left as it is: the local changes not in the room (`pending`) are still in it,
   * and the message says so, since reopening (what it asks) starts from the room's copy without them: saving this one
   * first keeps them (`save` is not a shared edit, it still works).
   */
  private fail(message: string) {
    const n = this.pending
    this.error = n ? `${message}. ${n === 1 ? 'One change' : `${n} changes`} of yours ${n === 1 ? 'is' : 'are'} not in the shared copy: save this copy first to keep ${n === 1 ? 'it' : 'them'}` : message
    this.setStatus('error')
    this.abandon(message)
    this.emit('error', new Error(this.error))
  }

  /**
   * The ops that wait for the hub before they are applied will not be: their callers are told (a row insert, a slide
   * added, a style made: the call that asked for it waited for an answer that never came).
   */
  private abandon(message: string) {
    for (const it of [...(this.inflight?.items ?? []), ...this.buffer]) {
      const fail = it.fail
      if (!fail) continue
      // (still an op that waits for the hub: it is applied when sequenced, with no one to answer)
      it.done = () => {}
      it.fail = undefined
      fail(new Error(message))
    }
  }

  private enqueue(fn: () => Promise<void> | void) {
    this.queue = this.queue.then(fn).catch((e) => {
      console.error('[office-engine collab]', e)
      this.emit('error', e as Error)
    })
  }

  private async onMessage(m: HubMsg) {
    if (this.closed || this.status === 'error') return
    switch (m.t) {
      case 'welcome': {
        if (m.reset) return this.fail('The shared document history was reset; reopen the document')
        const first = !this.joined
        this.site = m.site
        this.key = m.key
        this.hubDigests = m.digest === true
        this.joined = true
        if (first) {
          this.log = (m.ctx ?? []) as Entry<Op>[]
          this.setStatus('syncing')
          if (Array.isArray(m.init) && !(await this.init(m.init as Op[], m.origin))) return
        }
        this.peers.clear()
        for (const p of m.peers) this.peers.set(p.site, checkedPeer(p))
        this.emit('peers', [...this.peers.values()])
        for (const b of m.log) {
          await this.onBatch(b)
          // a batch that cannot be merged stopped the session: it does not go live again with the rest unread (the
          // document stayed editable, and what was typed forked from the room's)
          if (this.statusNow() === 'error') return
        }
        if (this.inflight) {
          // not sequenced before the connection dropped: its ops were rebased onto everything up to
          // `rev` meanwhile, so that is their base now (the hub ignores it if the first send arrived)
          this.inflight.base = this.rev
          this.transport.send({ t: 'ops', id: this.inflight.id, base: this.rev, ops: this.inflight.items.map((i) => i.op).filter(notNull) })
        }
        this.flush()
        if (this.presence !== undefined) this.transport.send({ t: 'presence', data: this.presence })
        this.setStatus('live')
        this.scheduleDigest()
        return
      }
      case 'batch':
        return this.onBatch(m.b)
      case 'presence': {
        const p = this.peers.get(m.site)
        if (p) {
          this.peers.set(m.site, { ...p, presence: m.data })
          this.emit('peers', [...this.peers.values()])
        }
        return
      }
      case 'join':
        this.peers.set(m.peer.site, checkedPeer(m.peer))
        this.emit('peers', [...this.peers.values()])
        return
      case 'leave':
        this.peers.delete(m.site)
        this.emit('peers', [...this.peers.values()])
        return
      case 'error':
        return this.fail(m.message)
      case 'diverged':
        // edits made on it would be applied differently by the others: it stops here, to be opened again
        this.emit('diverged', m.seq)
        return this.fail('This copy of the shared document went out of step with the others; reopen the document')
    }
  }

  /**
   * Brings the file opened to the snapshot joined from (see `Snapshot.init`): the room's base file, which it must be.
   * Another (the snapshot's own document, opened by a host that took the wrong file) would have the operations applied
   * a second time: the session stops instead. False when it stopped.
   */
  private async init(ops: Op[], origin: string | undefined): Promise<boolean> {
    if (origin !== undefined) {
      let d: string | undefined
      try {
        d = await this.adapter.digest?.()
      } catch (e) {
        console.error('[office-engine collab] digest failed', e)
      }
      // (none: this copy cannot tell, and the fingerprints it reports later do)
      if (d !== undefined && d !== origin) {
        this.fail("The file opened is not the one this shared document starts from: open the room's base file")
        return false
      }
    }
    await this.remote(ops)
    this.adapter.settled?.()
    this.emit('change', undefined)
    return this.statusNow() !== 'error'
  }

  private async onBatch(b: Batch) {
    if (b.seq <= this.rev) return
    if (b.seq !== this.rev + 1) return this.fail(`Missed operations (${this.rev + 1}…${b.seq - 1})`)
    if (this.inflight && b.id === this.inflight.id) await this.ack(b)
    else {
      const c = this.canonical(b)
      if (c === null) return
      const { ops } = c
      await this.remote(ops, c.were, c.sent, c.alike)
      this.log.push({ seq: b.seq, site: b.site, ops, id: b.id })
    }
    this.rev = b.seq
    const max = this.opts.logWindow ?? 5000
    if (this.log.length > max) this.log.splice(0, this.log.length - max)
    this.flush()
    this.adapter.settled?.()
    this.emit('change', undefined)
    this.scheduleDigest()
  }

  /** batch ops transformed against the concurrent batches sequenced before it; `were`, `alike`: see `Adapter.landed` */
  private canonical(b: Batch): { ops: Op[]; were: Before<Op>[][]; sent: Op[]; alike: (Op[] | null)[] } | null {
    // (a batch of a hub that does not check what it relays: no list of ops is no ops)
    const all = Array.isArray(b.ops) ? (b.ops as Op[]) : []
    const sent = all.filter((op) => {
      const taken = this.adapter.takes?.(op) ?? true
      if (!taken) this.dropped(new Error('Collaboration: operation refused'), op)
      return taken
    })
    let ops = sent.map((o) => o as Op | null)
    if (b.base < b.seq - 1 && (this.log[0]?.seq ?? Infinity) > b.base + 1 && this.rev > b.base) {
      this.fail('Operation is too old to merge; reopen the document')
      return null
    }
    const prior: Op[] = []
    const were = sent.map((): Before<Op>[] => [])
    const gone: number[] = []
    for (const e of this.log) {
      if (e.seq <= b.base || e.site === b.site) continue
      const ours = e.site === this.site && !!this.adapter.landed
      const next = this.over(ops, e.ops, ours ? were : undefined)
      if (ours) next.forEach((o, i) => o === null && ops[i] !== null && gone.push(i))
      ops = next
      prior.push(...e.ops)
    }
    const alike = this.alike(sent, prior)
    this.landed(gone.map(() => null), gone.map((i) => were[i]), gone.map((i) => sent[i]), gone.map((i) => alike[i]))
    const left = <T>(list: T[]) => list.filter((_, i) => ops[i] !== null)
    const out = left(ops) as Op[]
    if (prior.length) this.adapter.merged?.(out, prior, left(sent))
    return { ops: out, were: left(were), sent: left(sent), alike: left(alike) }
  }

  /**
   * The ops of one batch (each made after the ones before it) adjusted to apply after `prior`, sequenced first. A
   * prior op goes through the ops of the batch one by one, as the later ones see it: two keys typed one after the
   * other, and another site's key typed between the two places, gave the second key after it. The sender (`remote`)
   * and every other client (`canonical`) compute the same: the room agrees.
   * `opsWere`, `priorWere`: get each op of the one or the other as it was before each that changed it; `priorNow`: gets each
   * prior op as it is after `ops`.
   */
  private over(ops: (Op | null)[], prior: Op[], opsWere?: Before<Op>[][], priorWere?: Before<Op>[][], priorNow?: (Op | null)[]): (Op | null)[] {
    let out = ops
    const keep = (were: Before<Op>[], op: Op, by: Op) => {
      if (were.push([op, by]) > 200) were.shift()
    }
    prior.forEach((r, k) => {
      let seen: Op | null = r
      out = out.map((o, i) => {
        if (o === null || seen === null) return o
        const next = this.adapter.transform(o, seen)
        const after = this.adapter.transform(seen, o, true)
        if (opsWere && next !== o) keep(opsWere[i], o, seen)
        if (priorWere && after !== seen) keep(priorWere[k], seen, o)
        seen = after
        return next
      })
      priorNow?.push(seen)
    })
    return out
  }

  /** see `Adapter.alike` */
  private alike(ops: Op[], prior: Op[]): (Op[] | null)[] {
    try {
      if (prior.length && this.adapter.alike) return this.adapter.alike(ops, prior)
    } catch (e) {
      console.error('[office-engine collab] remote op not followed', e)
      return ops.map(() => null)
    }
    return ops.map(() => [])
  }

  /** see `Adapter.landed` */
  private landed(ops: (Op | null)[], were: Before<Op>[][], sent: Op[], alike: (Op[] | null)[]) {
    if (!ops.length) return
    try {
      this.adapter.landed?.(ops, were, sent, alike)
    } catch (e) {
      console.error('[office-engine collab] remote op not followed', e)
    }
  }

  private async revertAll(items: Item<Op>[]) {
    for (let i = items.length - 1; i >= 0; i--) {
      const it = items[i]
      if (!it.applied) continue
      try {
        await this.adapter.revert(it.undo)
      } catch (e) {
        console.error('[office-engine collab] revert failed', e)
      }
      it.applied = false
      it.undo = undefined
    }
  }

  /** `answers`: where the answer to the caller of a pessimistic op goes, for `ack` to give it at the right time */
  private async replay(it: Item<Op>, kind: ApplyKind, answers?: (() => void)[]) {
    if (!it.op) return
    try {
      const res = await this.adapter.apply(it.op, kind)
      it.undo = res.undo
      it.applied = true
      if (it.done) {
        const done = it.done
        it.done = undefined
        if (answers) answers.push(() => done(res.result))
        else done(res.result)
      }
    } catch (e) {
      // keep the op in the batch: other clients run it too and fail the same way
      console.error('[office-engine collab] replay failed', e)
    }
  }

  /**
   * The adapter's async work before `ops` are applied. A failure doesn't stop the session (a batch that can't be
   * processed would block the room for good: everyone replays it): `apply` then fails for the op concerned and only
   * that op is lost.
   */
  private async prepare(ops: Op[]) {
    try {
      await this.adapter.prepare?.(ops)
    } catch (e) {
      console.error('[office-engine collab] prepare failed', e)
    }
  }

  private async remote(ops: Op[], were: Before<Op>[][] = ops.map(() => []), sent = ops, before: (Op[] | null)[] = ops.map(() => [])) {
    await this.prepare(ops)
    const pending = [...(this.inflight?.items ?? []), ...this.buffer]
    // each op as it changes the document with the pending ones in it, and as it was before it was moved past them
    const now: (Op | null)[] = []
    const was = were.map((list) => [...list])
    const alike = this.alike(ops, pending.flatMap((it) => it.op ?? [])).map((x, i) => x && (before[i]?.concat(x) ?? null))
    const next = this.over(
      pending.map((it) => it.op),
      ops,
      undefined,
      this.adapter.landed && was,
      now,
    )
    const applied = pending.filter((it) => it.applied && it.op).map((it) => it.op as Op)
    const rebase = next.some((o, i) => o !== pending[i].op) || (applied.length > 0 && (this.adapter.conflicts?.(applied, ops) ?? true))
    if (rebase) await this.revertAll(pending)
    const done: boolean[] = []
    for (const op of ops) done.push(await this.applyRemote(op))
    pending.forEach((it, i) => (it.op = next[i]))
    const took = <T>(list: T[]) => list.filter((_, i) => done[i])
    this.landed(took(now), took(was), took(sent), took(alike))
    if (!rebase) return
    for (const it of pending) {
      if (!it.op || (this.adapter.pessimistic?.(it.op) && !it.applied && it.done)) continue
      await this.replay(it, 'replay')
    }
  }

  /** whether it changed anything here */
  private async applyRemote(op: Op): Promise<boolean> {
    try {
      return (await this.adapter.apply(op, 'remote'))?.undo !== null
    } catch (e) {
      this.dropped(e, op)
      return false
    }
  }

  private dropped(e: unknown, op: unknown) {
    console.error('[office-engine collab] remote op failed', e, op)
    this.emit('error', e as Error)
  }

  /** our in-flight batch was sequenced */
  private async ack(b: Batch) {
    const items = this.inflight!.items
    this.inflight = null
    const hole = items.findIndex((it) => it.op && !it.applied)
    const answers: (() => void)[] = []
    if (hole >= 0) {
      // the ops of the batch that were waiting for the hub: the local ops made since were made on a document without
      // them, and are moved past them before they are replayed and sent (a row typed in while a row insert above it
      // waited went to the row below it: the one the insert had pushed down to where it was typed)
      const waited = items.slice(hole).filter((it) => it.op && !it.applied).map((it) => it.op as Op)
      await this.prepare(waited)
      // pessimistic ops run now, in order: later local ops are replayed after them (those made while `prepare` waited too)
      const tail = [...items.slice(hole), ...this.buffer]
      await this.revertAll(tail)
      for (const it of tail) {
        const unsent = !items.includes(it)
        if (unsent) for (const w of waited) if (it.op) it.op = this.adapter.transform(it.op, w)
        const waiting = unsent && it.op && this.adapter.pessimistic?.(it.op) && it.done
        if (!waiting) await this.replay(it, it.done ? 'local' : 'replay', answers)
      }
    }
    const done = items.filter((it) => it.undo !== undefined && it.undo !== null).map((it) => it.undo)
    if (done.length) {
      try {
        await this.adapter.sequenced?.(done)
      } catch (e) {
        console.error('[office-engine collab] sequenced failed', e)
      }
    }
    // their callers go on only now, with the local ops made meanwhile back in place: what a caller does next (apply
    // the style the op added…) is ordered after those ops, so it must not be built on the document without them
    for (const answer of answers) answer()
    for (const it of items) if (it.done) it.done(null)
    this.log.push({ seq: b.seq, site: b.site, ops: items.map((i) => i.op).filter(notNull), id: b.id })
  }

  private flush() {
    if (this.inflight || !this.buffer.length || !this.online || !this.joined || this.status === 'error') return
    // a batch ends with its first op that waits for the hub: the ops after it are made on a document without it, and
    // are moved past it (`ack`) before they are sent — sent in its batch, they went to the room as made, wrong
    const cut = this.buffer.findIndex((it) => it.op !== null && !it.applied && this.adapter.pessimistic?.(it.op) === true)
    const items = cut >= 0 ? this.buffer.slice(0, cut + 1) : this.buffer
    this.buffer = cut >= 0 ? this.buffer.slice(cut + 1) : []
    const id = `${this.site}-${Date.now().toString(36)}-${++this.counter}`
    this.inflight = { id, base: this.rev, items }
    this.transport.send({ t: 'ops', id, base: this.rev, ops: items.map((i) => i.op).filter(notNull) })
  }
}
