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
import { encode } from './codec'
import { OPS_REV, PART, PARTS_LOST, PEER_COLORS, REFUSED_OPS, SMALLEST_PART, TOO_LARGE, pieceId, pieceOf, type Batch, type Entry, type HubMsg, type PeerInfo, type UserInfo } from './protocol'
import type { Transport } from './transport'
import { arrived, Keeper, moveUp, placesOf, patient, refusal, unsentText, userKey, UNSENT_TRIES, type UnsentHead, type UnsentReason, type UnsentState, type UnsentStore } from './unsent'

export interface ApplyResult {
  /** whatever `revert` needs to undo the op exactly (local ops only) */
  undo?: unknown
  /** returned to the caller of `submit` */
  result?: unknown
  /** a local op that follows from this one (of a kind that is not pessimistic): applied and shared right after it */
  next?: unknown
  /**
   * Of an op of ours that waited for the hub: local ops made with it, right behind it, and what reverts each. They are
   * sent before those made while it waited.
   */
  behind?: { op: unknown; undo: unknown }[]
  /** … and those took back all it did: the document is as it was before it */
  unmoved?: boolean
}

export type ApplyKind = 'local' | 'replay' | 'remote'

const FOREIGN = 'This shared document holds changes made while its file was opened as another kind of document, which cannot be shown now: save it with the version of the editor that made them, and share the saved file'

export interface Adapter<Op> {
  /**
   * whether `op` is an operation of this kind of document at all (not whether what it names is still there): see
   * `foreignHistory`. `revert` and `comment`, which the kinds share, are not asked about.
   */
  knows?(op: Op): boolean
  /** resolves when the document can take operations (e.g. fully loaded) */
  ready?(): Promise<void>
  /**
   * `op` adjusted to apply after `prior`, a concurrent op of another site that was sequenced first.
   * Must be deterministic; return `op` itself when unaffected, null to drop it. `seen`: it is the other way round, `op`
   * was sequenced before `prior` and is adjusted for the ops made after `prior` (where the last one wins, that is `prior`).
   */
  transform(op: Op, prior: Op, seen?: boolean): Op | null
  /**
   * `apply` writes on the op it is given what it did besides what was sent (the columns of tables it renamed), and
   * `transform` reads it off `prior`: the pending ops are moved past remote ones as they were applied (`conflicts` says
   * which of them that may matter to).
   */
  readonly amends?: boolean
  /** ops of another client as they were sent, now merged here: also those of which nothing was left to do */
  arrived?(sent: Op[]): void
  /** what is sent in place of a local op that is not sequenced yet when nothing of it is left to do; null: nothing */
  nothing?(op: Op): Op | null
  /**
   * Async work before ops get applied (fetching resources, waiting for IME composition to end…),
   * so that `revert` / `apply` during a rebase can run without yielding to user input. `later`: our own, applied
   * already, that come after them all the same.
   */
  prepare?(ops: Op[], later: Op[]): Promise<void> | void
  /**
   * Whether `ops`, ours that waited for the hub and are `prepare`d, are to do something else by now, which is to be
   * prepared too. Asked right before what came after them is taken back: nothing is waited for from there on.
   */
  unready?(ops: Op[]): boolean
  /** what came after an op of ours is taken back and made again, `op` waits for the hub still and has its place here */
  stillWaits?(op: Op): void
  /** ops are about to be applied one after the other: until what it returns is called */
  hold?(): (() => void) | undefined
  /**
   * What is applied from now on comes from an editor of revision `rev` (`Batch.rev`): a room's history may hold an
   * operation that meant something else then.
   */
  madeAt?(rev: number): void
  /** applies `op` to the local document */
  apply(op: Op, kind: ApplyKind): Promise<ApplyResult> | ApplyResult
  /**
   * What would take back `ops`, one action just applied, as it would be sent (undefined: that is not asked of these). An
   * action whose undo the hub would not take is not made: it could not be taken back.
   */
  undoOf?(ops: Op[]): Promise<Op[] | undefined>
  /** exactly undoes a pending local op (given its `undo` token) */
  revert(undo: unknown): Promise<void> | void
  /**
   * `op`, a local one that nobody has yet, is about to be taken back and made again after what others did: as it is to be
   * made then, for one that says what this copy held when it was made (what an Undo puts back) and has to say what it
   * holds by then. Not asked of one that was sent: the others apply that as it is.
   */
  anew?(op: Op): Op
  /**
   * These local ops (their `undo` tokens) were sequenced by the hub: they are in the room's history and are never
   * reverted. What the adapter keeps only to revert them exactly may go (what an op marked to be saved becomes the
   * document's for good).
   */
  sequenced?(undo: unknown[]): Promise<void> | void
  /** op must be sequenced by the hub before it is applied */
  pessimistic?(op: Op): boolean
  /**
   * Refuses (throws) a pessimistic op before it is shared: it is applied only once the hub has ordered it, when the
   * others have it too, so it cannot be refused then.
   */
  vet?(op: Op): Promise<void>
  /**
   * A pessimistic op about to be sent, as it is by now; null: it came to nothing, its caller is answered with null.
   * Throws when it is refused by now (see `vet`): it is not sent, and its caller is told. `behind`: connected again,
   * and what was missed while away is not all applied yet; undefined: it is to be asked about again once it is.
   */
  due?(op: Op, behind: boolean): Promise<Op | null | undefined> | Op | null | undefined
  /** whether remote ops interact with pending local ones (default: true → rebase) */
  conflicts?(pending: Op[], remote: Op[]): boolean | Promise<boolean>
  /**
   * `ops`, a batch of another client as it is about to be applied, were sent (`sent`) without having seen `prior`, the
   * ops of others sequenced before them (`ops` are transformed against them already; an op this left nothing of is in
   * neither)
   */
  merged?(ops: Op[], prior: Op[], sent: Op[]): void
  /**
   * `ops`, about to be applied, as they are to the document as it stands here, with what is not sequenced yet in it:
   * where a caret goes by them. (After `prepare`, before anything is applied or taken back.)
   */
  follow?(ops: Op[]): void
  /** after a remote batch / rebase was applied (views refresh here). `more`: another batch waits to be applied */
  settled?(more?: boolean): void
  /**
   * After each task of the session that may have applied or taken back operations, whatever came of it, and after each
   * batch of a catch-up. A rebase is done in one go: an adapter that tells its views of each operation holds that back
   * until here, so that nobody hears of the document with what was typed in this copy taken off and not yet put back.
   */
  taskDone?(): void
  /**
   * A fingerprint of the document (a short string), the same on every replica that holds the same document: called
   * only when no local op is pending, so it is that of the room's document after batch `rev`. The hub compares the
   * clients' fingerprints of one `rev`, and a client whose copy differs from the others' stops (`diverged`) instead
   * of going on with a document that is no longer the room's. It must leave out what may differ between replicas
   * without being a difference of the document (view state, ids allocated per replica…): a fingerprint that does not
   * would stop clients whose documents are the same. Without it, nothing is compared.
   */
  digest?(): Promise<string | undefined> | string | undefined
  /**
   * An op its caller finishes once it is answered (a style made, then applied): put back after a reload it would be a
   * half of what was done, so it is not kept on the device, and nothing says it is.
   */
  transient?(op: Op): boolean
}

export type CollabStatus = 'connecting' | 'syncing' | 'live' | 'offline' | 'error'

/** whether `ops`, one action, can be done as things are (see `CollabSession.submitAll`); `before`: what was made here before them that the room does not have yet */
export type Check<Op> = (ops: Op[], before: Op[]) => Promise<boolean>

export interface Item<Op> {
  op: Op | null
  applied: boolean
  undo?: unknown
  /** pending `submit` of a pessimistic op */
  done?: (v: unknown) => void
  /** … and what ends it when the session stops before the op was sequenced */
  fail?: (e: Error) => void
  /** taken up from the record of a page before (see unsent.ts): nobody here waits for its answer */
  taken?: true
  /**
   * The id of the batch that starts with this op, once the record on the device names it (see `record`): sent under
   * that id by this page or the next, the hub takes it once.
   */
  batch?: string
  /** the batch it was first named in, and which of its ops it is: they stay, however that batch is cut (see `pieceOf`) */
  root?: string
  place?: number
  /** goes in one batch with the op after it: the two are one action, there for everybody or for nobody (see `together`) */
  tied?: true
  /** of the first op of an action: asked again each time that is made again (see `submitAll`) */
  check?: Check<Op>
}

/** changes of a page before that could not be put back into the document (see `CollabSession.unsent`) */
export interface Unsent {
  id: string
  /** when the first of them was made (ms since epoch) */
  time: number
  changes: number
  reason: UnsentReason
  /** the text they hold, for a person to copy */
  text: string
  /** some of them may be in the document already: the room's history no longer says which batches arrived */
  maybe?: boolean
}

export interface SessionEvents {
  status: CollabStatus
  peers: PeerInfo[]
  /** remote changes were applied */
  change: void
  /** how many local ops wait to be confirmed by the hub (`pending`), as that changes */
  pending: number
  error: Error
  /** this copy of the document is not the one the other clients hold after batch `seq` (the session stops) */
  diverged: number
  /** whether all that is pending is kept on the device (`kept`), as that changes */
  kept: boolean
  /** whether what is pending does not get through (`stuck`), as that changes */
  stuck: boolean
  /** the list of `unsent()` may have changed */
  unsent: void
}

export interface SessionOptions {
  room: string
  user: UserInfo
  /** canonical batches kept to transform late batches (default 5000) */
  logWindow?: number
  /** sequence number the opened file already contains: a snapshot (default 0, the original upload) */
  base?: number
  /** the lowest revision of stored operations that apply to the document opened (see `MARKDOWN_REV`; 0: any) */
  needs?: number
  /**
   * What the session that had this document before handed over (see `handoff`): the batches it applied and its
   * changes not yet sequenced. The session goes on from there: started from `base`, it had the room's whole history
   * applied again to a document that held it already.
   */
  resume?: Promise<SessionState<unknown>> | SessionState<unknown>
  /** quiet time (ms) after a change before the document's fingerprint is reported (see `Adapter.digest`; default 1500) */
  digestDelay?: number
  /** where changes the room does not have yet are kept, and the kind of the document (see unsent.ts) */
  unsent?: { store: UnsentStore; kind: string }
}

/** the batch in flight, and the sites it was sent under: another's under its id is not it */
interface Batched<Op> {
  id: string
  base: number
  items: Item<Op>[]
  sites?: number[]
}

/** what a session hands to the one that takes over its document */
export interface SessionState<Op = unknown> {
  room: string
  /** whose changes these are */
  user: UserInfo
  base: number
  rev: number
  site: number
  /** the key the hub gave with `site` */
  key?: string
  /** what the hub takes in parts, until the next one says: there may be edits before that, on a connection that is down */
  most?: number
  joined: boolean
  counter: number
  log: Entry<Op>[]
  inflight: Batched<Op> | null
  buffer: Item<Op>[]
  /** the session had stopped: the document is no longer the room's */
  error?: string
  /** the document was changed since, with no session to send it */
  changed?: boolean
  /** what it was compared with to say so: the document as the session left it, and whether anything was called or typed since */
  was?: string
  touched?: boolean
  /** the record of its pending changes, and what goes with it */
  kept?: Kept
}

/** what a session knows of the records on the device, its own and those it is to take up */
interface Kept {
  keeper: Keeper
  /** records of dead pages found at the first join, not taken up yet, and the lowest batch they come after */
  found: string[]
  floor: number
  /** the fingerprint of the file at batch 0 */
  file?: string
  /** when the first pending change was made */
  since?: number
  /** how often the pending changes stopped a session without the server having refused them for what they are */
  denied: number
  /** records left as they are while only comments may be made (see `setWritable`) */
  passed: Set<string>
  refused?: UnsentReason
}

const notNull = <T>(x: T | null): x is T => x !== null

/**
 * Whether the second is the person the first was: by the ids when both have one, else by the names. One who was nobody
 * yet (no id, and no name or the `Guest` of `<office-viewer>`) and now has an id has signed in.
 */
const samePerson = (a: UserInfo, b: UserInfo) => (a.id && b.id ? a.id === b.id : a.name === b.name || (!a.id && !!b.id && (!a.name || a.name === 'Guest')))

/** whether all `op` says is said by `mine` too, which may say more (what applying it wrote on it: `Adapter.amends`) */
function saidBy(op: unknown, mine: unknown): boolean {
  if (op === mine) return true
  if (!op || !mine || typeof op !== 'object' || typeof mine !== 'object') return false
  if (op instanceof Uint8Array) return mine instanceof Uint8Array && op.length === mine.length && op.every((x, i) => x === mine[i])
  if (Array.isArray(op)) return Array.isArray(mine) && op.length === mine.length && op.every((x, i) => saidBy(x, mine[i]))
  return Object.entries(op).every(([k, v]) => v === undefined || saidBy(v, (mine as Record<string, unknown>)[k]))
}

/**
 * Of a batch a page before sent, what comes after the operations `mine` that its record had: what was typed there
 * after the record was last written. By what they are, not by their number: one of them may have come to nothing, on
 * that page before it sent or here since.
 */
function beyond<Op>(batch: Op[], mine: Op[]): Op[] {
  let at = 0
  let found = false
  for (const op of mine) {
    const i = batch.findIndex((o, j) => j >= at && saidBy(o, op))
    if (i < 0) continue
    at = i + 1
    found = true
  }
  return batch.slice(found ? at : mine.length)
}

/**
 * A batch is cut where its operations pass this size: a server takes messages up to a limit (Bun's WebSocket, which
 * `scripts/collab-server.ts` uses, 16 MB) and says nothing of it beforehand. `record` names the batches at this size,
 * `flush` cuts at twice it at the latest (a named batch is never cut inside). One operation that is larger is not cut:
 * a hub that takes messages in parts is sent it so (see `send`).
 */
const BATCH_BYTES = 4 * 1024 * 1024
/** how often the connection may close on a batch before it is taken not to get through (see `closedOn`) */
const DROPS = 5

const sizes = new WeakMap<object, number>()
/** about how many characters a value takes on the wire (bytes go as base64) */
function wireSize(x: unknown): number {
  if (typeof x === 'string') return x.length + 2
  if (!x || typeof x !== 'object') return 8
  let n = sizes.get(x)
  if (n !== undefined) return n
  if (x instanceof Uint8Array || x instanceof ArrayBuffer) n = Math.ceil(x.byteLength / 3) * 4 + 12
  else if (Array.isArray(x)) n = x.reduce((a: number, v) => a + wireSize(v) + 1, 2)
  else n = Object.entries(x).reduce((a, [k, v]) => a + k.length + 4 + wireSize(v), 2)
  sizes.set(x, n!)
  return n!
}

/** the same of an op, on which applying it may have written since it was measured */
function sizeNow(op: unknown): number {
  if (op && typeof op === 'object') sizes.delete(op)
  return wireSize(op)
}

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
  private inflight: Batched<Op> | null = null
  private buffer: Item<Op>[] = []
  /** local ops submitted and not yet made, in order */
  private asked = new Set<() => Promise<void>>()
  /** told of one more, and of the end of the `prepare` that is waiting */
  private wake?: () => void
  private queue: Promise<void>
  private joined = false
  private online = false
  /** how many times the connection opened: a message belongs to the one it came by */
  private link = 0
  /** connected, and the batches missed while away are not all applied yet */
  private behind = false
  private counter = 0
  private listeners = new Map<keyof SessionEvents, Set<(d: never) => void>>()
  private presence: unknown
  private presenceTimer?: ReturnType<typeof setTimeout>
  private presenceAt = 0
  private closed = false
  /** see `followedBy` */
  private next?: CollabSession<Op>
  /** what the hub gave with `site`: the site is ours again when we reconnect */
  private key?: string
  private digestTimer?: ReturnType<typeof setTimeout>
  /** the hub compares fingerprints (`welcome.digest`): one that does not is sent none */
  private hubDigests = false
  /** the characters of a message the hub takes in parts (`welcome.parts`; 0: it takes each as one) */
  private most = 0
  /** the last `rev` whose fingerprint was reported */
  private digested = -1
  /** the `pending` last told to the listeners */
  private told = 0
  /** batches that arrived and are not applied yet */
  private coming = 0
  /** tasks queued and not done */
  private tasks = 1
  private keeping?: Kept
  private toldKept = false
  private writable: boolean | 'comments' = true
  /** the records of this user are to be looked for again at the next welcome: the session before was not looking */
  private relook = false
  /** what the session before handed over and this one did not go on from (it holds changes of another person, or this one was closed at once): passed on as it is */
  private held?: SessionState<Op>
  /** the `link` the batch in flight was last sent by */
  private sentBy = 0
  /** how often the connection closed on the batch in flight and it was not acknowledged since (see `closedOn`) */
  private drops = 0
  private toldStuck = false
  /** a `takeUp` is queued */
  private taking = false
  /** an op of ours was said anew (see `renew`) since the last batch was sent */
  private renewed = false
  /** `link` of the last welcome: an error before one is about joining, not about what is pending */
  private welcomed = 0

  constructor(
    private transport: Transport,
    private adapter: Adapter<Op>,
    private opts: SessionOptions,
  ) {
    this.rev = opts.base ?? 0
    if (opts.unsent) this.keeping = { keeper: this.watched(new Keeper(opts.unsent.store)), found: [], floor: Infinity, denied: 0, passed: new Set() }
    this.queue = Promise.resolve(adapter.ready?.()).catch((e) => this.fail((e as Error).message))
    const resume = opts.resume
    if (resume) this.queue = this.queue.then(() => resume).then(async (st) => ((await this.adopt(st as SessionState<Op>)) ? transport.connect() : undefined))
    void this.queue.finally(() => this.tasks--).catch(() => {})
    transport.onMessage = (m) => {
      const link = this.link
      if (m.t === 'batch') this.coming++
      this.enqueue(() => this.onMessage(m, link))
    }
    transport.onStatus = (s, why) => {
      if (s === 'open') {
        this.online = true
        this.behind = true
        this.link++
        transport.send(
          this.joined
            ? { t: 'hello', room: opts.room, user: opts.user, have: this.rev, last: this.last(), site: this.site, key: this.key, rev: OPS_REV, ...this.needs() }
            : { t: 'hello', room: opts.room, user: opts.user, base: opts.base || undefined, init: true, rev: OPS_REV, ...this.needs() },
        )
      } else if (s === 'closed') {
        // (asked once what arrived before is processed: the acknowledgement may be among it)
        const batch = this.inflight
        const link = this.link
        // (of a connection that was open: each try to reach a server that is down ends in 'closed' too)
        if (batch && !this.closed && this.online && this.sentBy === link) {
          // (counted at once, for how long the transport waits now; an acknowledgement still in the queue takes it back)
          this.dropped(this.drops + 1)
          this.enqueue(() => this.closedOn(batch, why === 'too-big'))
        }
        this.online = false
        this.peers.clear()
        this.emit('peers', [])
        if (this.status !== 'error') this.setStatus(this.joined ? 'offline' : 'connecting')
      }
    }
    if (!resume) transport.connect()
  }

  private needs(): { needs?: number } {
    return this.opts.needs ? { needs: this.opts.needs } : {}
  }

  /**
   * Another's batch came under `id`. An id that says which part of a batch it is can be guessed from the part before:
   * what was made here and would go under it, or was sent under it (the hub has let that pass by), goes under a new one.
   */
  private renamed(id: string) {
    const { root } = pieceOf(id)
    const mine = (it: Item<Op> | undefined) => !!it && !it.taken && it.root === root
    if (this.inflight && mine(this.inflight.items[0]) && (id === this.inflight.id || id === root)) {
      this.buffer.unshift(...this.inflight.items)
      this.inflight = null
    }
    for (const it of this.buffer) if (mine(it)) it.batch = it.root = it.place = undefined
  }

  /** takes over from the session before (see `SessionOptions.resume`); false when this one cannot go on */
  private async adopt(st: SessionState<Op>): Promise<boolean> {
    if (this.closed) {
      // (closed before it began: the next one goes on from where this one was to. What was typed here is not in that, and may
      // be in what the document is compared with: that says nothing then)
      this.held = this.buffer.length ? { ...st, touched: true, was: undefined } : st
      return false
    }
    if (this.status === 'error') return false
    const pending = !!st.inflight || st.buffer.length > 0
    if (!st.joined && !pending && !st.error && !st.changed) return true
    if (st.error) {
      this.fail(st.error)
      return false
    }
    if (st.room !== this.opts.room || st.base !== (this.opts.base ?? 0)) {
      this.fail('The document holds the changes of another shared document: reopen it to join this one')
      return false
    }
    if (st.changed) {
      // (taken back, the next one can go on)
      this.held = st
      this.fail('The document was changed while it was not connected to the shared copy: save this copy first to keep that, and reopen the document to join')
      return false
    }
    // (what one person typed is not sent, nor stored, as another's: it stays theirs, in their record)
    const other = !samePerson(st.user, this.opts.user)
    if (other && pending) {
      this.held = st
      const n = (st.inflight?.items.length ?? 0) + st.buffer.length
      const what = `The document holds ${n === 1 ? 'a change' : `${n} changes`} of another user that ${n === 1 ? 'is' : 'are'} not in the shared copy`
      const them = n === 1 ? 'it' : 'them'
      this.fail(
        (await st.kept?.keeper.holds())
          ? `${what}: ${them === 'it' ? 'it is' : 'they are'} kept on this device and ${them === 'it' ? 'goes' : 'go'} into it when that user opens it here again. Reopen the document to go on`
          : `${what}: save this copy first to keep ${them}, and reopen the document`,
      )
      return false
    }
    this.relook = st.joined && (other || !st.kept || userKey(st.user) !== userKey(this.opts.user))
    this.rev = st.rev
    this.site = st.site
    this.key = st.key
    this.most = st.most ?? 0
    this.joined = st.joined
    this.counter = st.counter
    this.log = st.log
    this.inflight = st.inflight
    // (what was typed since this session began comes after it)
    this.buffer = [...st.buffer, ...this.buffer]
    if (st.kept && !this.keeping) await st.kept.keeper.drop()
    // (another person's: nothing of what was found, or is to be taken up, for them)
    else if (st.kept && other) this.keeping!.file = st.kept.file
    else if (st.kept) {
      this.keeping = { ...st.kept, keeper: this.watched(st.kept.keeper) }
      // (what was found was found under the other name: those of the one signed in are looked for)
      if (userKey(st.user) !== userKey(this.opts.user)) Object.assign(this.keeping, { found: [], floor: Infinity, passed: new Set() })
      if (!(await this.keeping.keeper.resume(pending))) {
        this.keeping = undefined
        this.fail('The changes not in the shared copy were taken over by another page of this browser; reopen the document')
        return false
      }
      // (the store does not say whether another page took them meanwhile: they may come from there)
      if (this.keeping.keeper.failed) for (const it of [...(this.inflight?.items ?? []), ...this.buffer]) it.taken = true
    }
    return true
  }

  /**
   * What the next session on this document needs to go on from here: the batches applied, and the local changes not
   * yet sequenced (their callers were answered by `close`). Taken once what was queued was processed.
   */
  handoff(): SessionState<Op> {
    if (this.held) return this.held
    const copy = (it: Item<Op>): Item<Op> => ({ op: it.op, applied: it.applied, undo: it.undo, ...(it.done ? { done: () => {} } : {}), ...(it.taken ? { taken: true } : {}), ...(it.tied ? { tied: true } : {}), ...(it.check ? { check: it.check } : {}), batch: it.batch, root: it.root, place: it.place })
    return {
      room: this.opts.room,
      user: this.opts.user,
      base: this.opts.base ?? 0,
      rev: this.rev,
      site: this.site,
      key: this.key,
      most: this.most,
      joined: this.joined,
      counter: this.counter,
      log: [...this.log],
      inflight: this.inflight && { ...this.inflight, items: this.inflight.items.map(copy) },
      buffer: this.buffer.map(copy),
      ...(this.status === 'error' ? { error: this.error ?? 'Collaboration stopped' } : {}),
      ...(this.keeping ? { kept: this.keeping } : {}),
    }
  }

  // ---------------------------------------------------------------- public API

  /** local ops not yet confirmed by the hub */
  get pending(): number {
    return (this.inflight?.items.length ?? 0) + this.buffer.length
  }

  /** how many of our changes are applied only once the hub has ordered them: what asked for one waits for the network */
  get ordering(): number {
    return [...(this.inflight?.items ?? []), ...this.buffer].filter((it) => !!it.done && this.waits(it)).length
  }

  /** a unique id for ops created by this client */
  nextId(): string {
    return `${this.site}.${++this.counter}.${Math.random().toString(36).slice(2, 6)}`
  }

  /** applies a local op (through the adapter) and shares it; resolves with the adapter's result */
  submit(op: Op): Promise<unknown> {
    return new Promise((resolve, reject) => {
      // one that waits for the hub, with nothing to ask first, is in the buffer at once: it goes out in the batch of
      // what the same command changed just before
      if (!this.adapter.vet && this.adapter.pessimistic?.(op) && !this.asked.size && !this.closed && this.status !== 'error' && this.fits([op])) {
        this.buffer.push({ op, applied: false, done: resolve, fail: reject })
        this.keeping?.keeper.touch()
        this.tell()
        this.enqueue(async () => this.flush())
        return
      }
      this.ask([op], (all) => resolve(all![0]), reject)
    })
  }

  /**
   * Takes back an op that waits for the hub and was not sent: nobody has it, and nothing made here since was made on a
   * document with it. Its caller is answered with null. False: it is on its way, or was made.
   */
  withdraw(which: (op: Op) => boolean): boolean {
    const at = this.buffer.findIndex((it) => this.waits(it) && which(it.op as Op))
    if (at < 0) {
      // (what the record on the device is to hold of it may be another now: see `Adapter.transient`)
      if (this.keeping) this.enqueue(async () => this.keeping?.keeper.touch())
      return false
    }
    const [it] = this.buffer.splice(at, 1)
    this.keeping?.keeper.touch()
    this.tell()
    it.done?.(null)
    // (what was made after it no longer waits for it)
    this.enqueue(async () => this.flush())
    return true
  }

  /**
   * Takes back the ops `which` tells, at once: all of them are at the end of what waits to be sent, so nobody has them
   * and nothing was made after them. False: they are not, or there are none, and nothing is done.
   */
  takeBack(which: (op: Op) => boolean): boolean {
    if (this.closed) return false
    let from = this.buffer.length
    while (from > 0 && this.buffer[from - 1].applied && this.buffer[from - 1].op !== null && which(this.buffer[from - 1].op as Op)) from--
    if (from === this.buffer.length) return false
    // (a part of them is on its way, or has something behind it: not the half of an edit)
    if ([...(this.inflight?.items ?? []), ...this.buffer.slice(0, from)].some((it) => it.op !== null && which(it.op))) return false
    // (what reverts an edit is done as it is called: see `revertAll`)
    for (const it of this.buffer.splice(from).reverse()) void this.adapter.revert(it.undo)
    this.keeping?.keeper.touch()
    this.tell()
    return true
  }

  /**
   * The same of the ops of one action, made one after the other: they go to the room in one batch, or none of them is
   * made. What is sent is measured as it is sent: all of them applied, since applying one writes on it what the others
   * need (formats as content, what an undo took back), and before any of them leaves this copy. (One that waits for the
   * hub is alone. With a hub that takes no parts they may go in more than one batch: see `together`.)
   *
   * `check` is asked when their turn comes, with nothing applied between its answer and them: false, none is made (null).
   * `again`: also each time they are made again after what others did, with nobody having them yet, as they are by then.
   */
  submitAll(ops: Op[]): Promise<unknown[]>
  submitAll(ops: Op[], check: Check<Op> | undefined, again?: boolean): Promise<unknown[] | null>
  submitAll(ops: Op[], check?: Check<Op>, again = false): Promise<unknown[] | null> {
    return new Promise((resolve, reject) => this.ask(ops, resolve, reject, check, again))
  }

  private ask(ops: Op[], resolve: (r: unknown[] | null) => void, reject: (e: Error) => void, check?: Check<Op>, again = false) {
    // made once: by its own task, or before that by a `prepare` that waits for it (see there)
    const make = async () => {
      if (!this.asked.delete(make)) return
      if (this.status === 'error') return reject(new Error(this.error ?? 'Collaboration stopped'))
      if (this.closed) return reject(new Error('Collaboration closed'))
      // (shared, it would never arrive, nor anything after it)
      const refuse = () => {
        const e = new Error(TOO_LARGE)
        reject(e)
        this.emit('error', e)
      }
      // (known already of most, and nothing is touched)
      if (!this.fits(ops)) return refuse()
      if (check) {
        try {
          if (!(await check(ops, this.mine().map((it) => it.op).filter(notNull)))) return resolve(null)
        } catch (e) {
          return reject(e as Error)
        }
      }
      if (this.adapter.pessimistic?.(ops[0])) {
        try {
          await this.adapter.vet?.(ops[0])
        } catch (e) {
          return reject(e as Error)
        }
        this.buffer.push({ op: ops[0], applied: false, done: (r) => resolve([r]), fail: reject })
        this.keeping?.keeper.touch()
        this.tell()
      } else {
        const made: Item<Op>[] = []
        const results: unknown[] = []
        const takeBack = async () => {
          if (!made.length) return
          await this.revertAll(made)
          this.adapter.settled?.()
        }
        try {
          for (const op of ops) {
            const res = await this.adapter.apply(op, 'local')
            made.push({ op, applied: true, undo: res.undo })
            results.push(res.result)
            // (what follows from it is applied before anything else asked of the session, and before its caller goes on)
            if (!res.next) continue
            try {
              const next = res.next as Op
              const more = await this.adapter.apply(next, 'local')
              made.push({ op: next, applied: true, undo: more.undo })
            } catch (e) {
              this.emit('error', e as Error)
            }
          }
          // (made later, its ids are some characters longer)
          const undo = this.most ? await this.adapter.undoOf?.(ops) : undefined
          if (!this.fits(made.map((it) => it.op as Op)) || (undo && !this.fits(undo, 100))) {
            await takeBack()
            return refuse()
          }
        } catch (e) {
          await takeBack()
          return reject(e as Error)
        }
        for (const it of made.slice(0, -1)) it.tied = true
        if (again) made[0].check = check
        this.buffer.push(...made)
        // (not written yet, and whoever asked goes on now)
        this.keeping?.keeper.touch()
        resolve(results)
      }
    }
    this.asked.add(make)
    this.wake?.()
    this.enqueue(async () => {
      await make()
      await this.flush()
    })
  }

  /** registers a local op the caller already applied (synchronously); `undo` reverts it */
  push(op: Op, undo: unknown) {
    this.buffer.push({ op, applied: true, undo })
    this.keeping?.keeper.touch()
    this.tell()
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

  /** something queued is not done yet (see `idle`) */
  get working(): boolean {
    return this.tasks > 0
  }

  close() {
    this.closed = true
    clearTimeout(this.presenceTimer)
    clearTimeout(this.digestTimer)
    this.transport.close()
    this.abandon('Collaboration closed')
    this.listeners.clear()
    // (the record is let go once what was queued is in it: before `handoff`, which waits for the same)
    void this.queue.then(() => {
      // (one asked right before came in after the others were told)
      this.abandon('Collaboration closed')
      if (this.keeping && this.joined) void this.keeping.keeper.keep(this.record())
      this.keeping?.keeper.close()
    })
  }

  /**
   * Whether the hub takes a batch of `ops` as they are now, with `spare` characters left, in parts if need be (one that
   * takes none does not say what it takes)
   */
  fits(ops: Op[], spare = 0): boolean {
    // (`wireSize` is off by the characters JSON escapes, up to six for one)
    return !this.most || ops.reduce((a, op) => a + sizeNow(op), spare) <= this.most / 8 || encode(ops).length <= this.most - spare
  }

  /** the hub takes a large change in parts */
  get parts(): boolean {
    return this.most > 0
  }

  /** changes made here do not get through: the connection closed on them again and again. They are still tried, seldom */
  get stuck(): boolean {
    return this.most > 0 && this.drops >= DROPS
  }

  private dropped(n: number) {
    if (n === this.drops) return
    this.drops = n
    this.transport.tries?.(n)
  }

  private tellStuck() {
    if (this.stuck !== this.toldStuck) this.emit('stuck', (this.toldStuck = this.stuck))
  }

  // ---------------------------------------------------------------- changes kept on the device (see unsent.ts)

  /** whether all that is pending would be there after a reload */
  get kept(): boolean {
    const k = this.keeping?.keeper
    return !!k && !k.failed && (!this.pending || (k.current && !this.holdsTransient()))
  }

  private holdsTransient(): boolean {
    if (!this.adapter.transient) return false
    return [...(this.inflight?.items ?? []), ...this.buffer].some((it) => it.op !== null && this.adapter.transient!(it.op))
  }

  /**
   * A viewer that is not editable takes nothing up; editable again, it does. `'comments'`: comments can be made here,
   * and records that hold nothing else are taken up.
   */
  setWritable(writable: boolean | 'comments') {
    this.writable = writable
    this.keeping?.passed.clear()
    if (writable) this.enqueue(() => {})
  }

  /** changes of earlier pages of this user in this room that could not be put back into the document */
  async unsent(): Promise<Unsent[]> {
    const store = this.opts.unsent?.store
    if (!store) return []
    const out: Unsent[] = []
    try {
      for (const h of await patient(store.list(this.opts.room, userKey(this.opts.user)))) {
        if (!h.refused || h.id === this.keeping?.keeper.id) continue
        // (one a live page holds is still on its screen)
        const release = await patient(store.lock(h.id))
        if (!release) continue
        try {
          const r = await patient(store.read(h.id))
          if (!r) continue
          const there = arrived(r.head, this.log)
          if (there.n === r.items.length) await patient(store.remove(h.id))
          else out.push({ id: h.id, time: h.time, changes: h.count - there.n, reason: h.refused, text: unsentText(r.items.slice(there.n)), ...(r.head.maybe ? { maybe: true } : {}) })
        } finally {
          release()
        }
      }
    } catch (e) {
      console.warn('[office-engine collab] unsent changes cannot be read', e)
    }
    return out.sort((a, b) => a.time - b.time)
  }

  /**
   * Has changes listed by `unsent()` tried again (for those too large to reach the server: after a better connection,
   * or a larger limit there). This session takes them up if it can, or else the next one; they stay listed until then.
   */
  async retry(id: string): Promise<void> {
    const store = this.opts.unsent?.store
    if (!store || !(await this.own(id))) return
    const release = await patient(store.lock(id))
    if (!release) return
    let rev: number
    try {
      const r = await patient(store.read(id))
      if (!r?.head.refused) return
      await patient(store.write({ ...r.head, again: true, tries: 0, drops: 0, denied: 0 }))
      rev = r.head.rev
    } finally {
      release()
    }
    const k = this.keeping
    if (!k || this.closed || this.status === 'error') return
    k.passed.delete(id)
    if (!k.found.includes(id)) k.found.push(id)
    k.floor = Math.min(k.floor, rev)
    this.enqueue(() => {})
  }

  /** removes changes listed by `unsent()`, for good */
  async discard(id: string): Promise<void> {
    const store = this.opts.unsent?.store
    if (!store || !(await this.own(id))) return
    const release = await patient(store.lock(id))
    if (!release) return
    try {
      await patient(store.remove(id))
    } finally {
      release()
    }
    this.emit('unsent', undefined)
  }

  /** the head of record `id`, if it is of this room and this user */
  private async own(id: string): Promise<UnsentHead | undefined> {
    const store = this.opts.unsent?.store
    return store && (await patient(store.list(this.opts.room, userKey(this.opts.user)))).find((h) => h.id === id)
  }

  private watched(keeper: Keeper): Keeper {
    keeper.onChange = () => this.tellKept()
    return keeper
  }

  private tellKept() {
    if (this.kept !== this.toldKept) this.emit('kept', (this.toldKept = this.kept))
  }

  private waits(it: Item<Op>): boolean {
    return it.op !== null && !it.applied && !!this.adapter.pessimistic?.(it.op)
  }

  private batchId(): string {
    return `${this.site}-${Date.now().toString(36)}-${++this.counter}-${Math.random().toString(36).slice(2, 6)}`
  }

  /**
   * The id of the batch of `items`, `next` the op after them. Where they were one batch with that one (the hub takes no
   * parts now, or they grew), it says which part of it they are: the record on the device may still name the whole, and
   * the next page takes out of it what arrived, no more and no less.
   */
  private named(items: Item<Op>[], next: Item<Op> | undefined): string {
    const first = items[0]
    first.batch ??= first.root === undefined ? this.batchId() : pieceId({ root: first.root, from: first.place!, to: Infinity })
    const { root, from } = pieceOf(first.batch)
    items.forEach((it, i) => it.root === undefined && Object.assign(it, { root, place: i ? items[i - 1].place! + 1 : 0 }))
    if (next?.root === root) first.batch = pieceId({ root, from, to: next.place! })
    return first.batch
  }

  /**
   * Whether the op after `buffer[i]` must start a batch of its own: nothing new goes into a batch taken up from a
   * record, which the hub may have as the page before sent it.
   */
  private pastTaken(i: number): boolean {
    const next = this.buffer[i + 1]
    return !!next && !!this.buffer[i].taken && !next.taken
  }

  /**
   * What the record is to hold now; undefined: nothing is pending. It names the batches the operations go out in: the
   * one in flight, and those the others will be cut into (`flush` keeps to them). So a record that was not written again
   * before the page died, its operations sent meanwhile, has them sent under the same ids, and the hub takes each once.
   */
  private record(): UnsentState | undefined {
    const k = this.keeping!
    const items: UnsentState['items'] = []
    const batches: UnsentState['head']['batches'] = []
    const add = (id: string, list: Item<Op>[]) => {
      const at: number[] = []
      for (const it of list) {
        if (it.op === null || this.adapter.transient?.(it.op)) continue
        items.push({ op: it.op, ...(it.applied ? {} : { wait: true as const }) })
        at.push(it.place!)
      }
      const { from } = pieceOf(id)
      if (at.length) batches.push({ id, n: at.length, ...(at.some((p, i) => p !== from + i) ? { at } : {}) })
    }
    if (this.inflight) add(this.inflight.id, this.inflight.items)
    for (let from = 0, i = 1, bytes = 0; i <= this.buffer.length; i++) {
      bytes += wireSize(this.buffer[i - 1].op)
      if (i < this.buffer.length && (this.together(this.buffer[i - 1], this.buffer[i]) || (!this.buffer[i].batch && !this.waits(this.buffer[i - 1]) && !this.pastTaken(i - 1) && bytes + wireSize(this.buffer[i].op) <= this.atMost(BATCH_BYTES)))) continue
      const list = this.buffer.slice(from, i)
      add(this.named(list, this.buffer[i]), list)
      from = i
      bytes = 0
    }
    if (!items.length) {
      k.since = k.refused = undefined
      k.denied = 0
      this.dropped(0)
      return undefined
    }
    k.since ??= Date.now()
    return {
      head: {
        room: this.opts.room,
        user: userKey(this.opts.user),
        ops: OPS_REV,
        kind: this.opts.unsent!.kind,
        rev: this.rev,
        last: this.last(),
        ...(this.rev === 0 ? { file: k.file } : {}),
        time: k.since,
        batches,
        tries: 0,
        ...(k.denied ? { denied: k.denied } : {}),
        ...(this.drops ? { drops: this.drops } : {}),
        ...(k.refused ? { refused: k.refused } : {}),
      },
      items,
    }
  }

  /** writes the record as things are now (called where they are consistent: between two tasks of the queue) */
  private persist() {
    // (closed: the record is the next session's, see `close`)
    if (!this.keeping || !this.joined || this.closed) return
    void this.keeping.keeper.keep(this.record())
    this.tellKept()
  }

  /**
   * Sends the batch in flight, at once: nothing waits for the device (see `record` for what keeps it from being sent
   * twice after a reload), but for a part of a batch (see `flush`).
   */
  private send() {
    // (the line was lost while it waited: the next welcome has it sent. A transport that keeps what it is given until it
    // is open again would have it there before the hello)
    if (this.closed || !this.online) return
    const batch = this.inflight!
    const { id, base } = batch
    const ops = batch.items.map((i) => i.op).filter(notNull)
    // (each time the connection closed on it, in smaller parts: what is between may take less in a message than the hub)
    const part = Math.max(PART / 2 ** this.drops, SMALLEST_PART)
    const whole = !this.most || ops.reduce((a: number, op) => a + sizeNow(op), 0) <= part
    // (the welcome to come has it sent: once is enough, what this hub takes is known only then, and so is the site a part
    // of a batch goes under)
    if (this.behind && (!whole || pieceOf(id).root !== id)) return
    this.sentBy = this.link
    batch.sites = [...(batch.sites ?? []).filter((s) => s !== this.site), this.site]
    if (whole) return this.transport.send({ t: 'ops', id, base, ops })
    const text = encode(ops)
    // (an edit the caller had applied already, or one that grew as it was moved past others': `submitAll` refuses the rest)
    if (text.length > this.most) return this.fail('A change is too large to reach the server', 'large')
    const of = Math.ceil(text.length / part)
    for (let at = 0; at < of; at++) this.transport.send({ t: 'ops', id, base, ops: { at, of, s: text.slice(at * part, (at + 1) * part) } })
  }

  /** the batch in flight once more: its ops were rebased onto everything up to `rev` meanwhile, so that is their base now */
  private sendAgain() {
    if (!this.inflight) return
    this.inflight.base = this.rev
    this.send()
  }

  private weight(batch: { items: Item<Op>[] }): number {
    return batch.items.reduce((a, it) => a + wireSize(it.op), 0)
  }

  /**
   * The open connection closed with `batch` sent by it and not acknowledged. A hub that takes parts is sent it again, for
   * as long as it takes: it is the link that breaks, or something on the way that takes less than the hub does. After
   * some closes in a row the person is told (`stuck`: a document that says it is live, with nothing of theirs arriving,
   * would have them go on for hours), and the tries go on with long waits between them (`Transport.tries`).
   *
   * With a hub from before parts it closed because the message was too large (the server says so, and the client hears
   * it: it may still be sending when the connection goes), or again and again on a large batch: sent once more it would
   * close it once more, for ever, with everything behind it waiting. The session stops, and what is pending is set aside
   * for the person to copy, or to try again (`retry`): the count is a guess, which a poor link may give as well. Where
   * nothing is kept a wrong guess costs more, and it is made only of a batch that can be past the 16 MB of `BATCH_BYTES`,
   * at three bytes for a character.
   */
  private closedOn(batch: { items: Item<Op>[] }, tooBig: boolean) {
    if (this.inflight !== batch || this.status === 'error') return
    if (this.most) return this.tellStuck()
    if (!tooBig && (this.drops < DROPS || this.weight(batch) <= (this.keeping ? BATCH_BYTES / 4 : BATCH_BYTES))) return
    this.fail('A change is too large to reach the server', 'large')
  }

  /**
   * The records of dead pages there are to take up: looked for at the first join, and again (`again`) by a session
   * that takes over from one that was not looking for this user's.
   */
  private async look(seq: number, origin: string | undefined, again = false) {
    const k = this.keeping
    if (!k) return
    let heads: UnsentHead[] = []
    try {
      heads = await patient(k.keeper.store.list(this.opts.room, userKey(this.opts.user)))
    } catch (e) {
      console.warn('[office-engine collab] unsent changes cannot be read', e)
      k.keeper.failed = true
    }
    // (those set aside too: one may be asked to be tried again, when the document is no longer the file)
    const floor = Math.min(k.floor, ...heads.map((h) => h.rev))
    heads = heads.filter((h) => (!h.refused || h.again) && h.id !== k.keeper.id && !k.found.includes(h.id)).sort((a, b) => a.time - b.time)
    // (only where batch 0 is in question: a room with nothing in it, or a record from before there was)
    if (k.file === undefined && (seq === 0 || floor === 0)) {
      try {
        k.file = origin ?? (this.rev === 0 && !this.pending ? await this.adapter.digest?.() : undefined)
      } catch (e) {
        console.error('[office-engine collab] digest failed', e)
      }
    }
    // (the document is not the file any more, and what the file was is not known: such a record is for a page that opens it)
    if (again && k.file === undefined && this.rev > 0) heads = heads.filter((h) => h.rev > 0)
    k.found.push(...heads.map((h) => h.id))
    k.floor = Math.min(k.floor, ...heads.map((h) => h.rev))
  }

  /** the next record to take up */
  private nextFound(): string | undefined {
    const k = this.keeping
    return this.writable ? k?.found.find((id) => !k.passed.has(id)) : undefined
  }

  /** puts back the changes of one record of a dead page, when there is nothing of our own pending */
  private async takeUp(): Promise<boolean> {
    const k = this.keeping
    for (let id; k && (id = this.nextFound()) !== undefined && this.joined && !this.pending && !this.closed && this.status !== 'error'; ) {
      const store = k.keeper.store
      const gone = () => void (k.found = k.found.filter((x) => x !== id))
      let release: (() => unknown) | undefined
      try {
        release = await patient(store.lock(id))
        const record = release && (await patient(store.read(id!)))
        // (a live page's, or taken by another meanwhile)
        if (!record || (record.head.refused && !record.head.again)) {
          gone()
          continue
        }
        if (this.writable === 'comments' && !record.items.every((it) => (it.op as { t?: unknown } | null)?.t === 'comment')) {
          k.passed.add(id)
          continue
        }
        // (asked for again: judged as if it had not been set aside; in the store it stays so until it is taken up)
        const { refused, maybe: _, again: __, ...head } = record.head
        let why = refusal(head, { ops: OPS_REV, kind: this.opts.unsent!.kind, rev: this.rev, last: this.last(), file: k.file, log: this.log })
        let moved: ReturnType<typeof moveUp<Op>>
        if (!why) {
          try {
            moved = moveUp(
              record,
              this.log,
              (ops, prior) => this.over(ops, prior, true),
              (op, prior) => this.adapter.transform(op, prior),
              (op) => this.adapter.nothing?.(op) ?? null,
            )
            why = moved ? undefined : 'old'
          } catch (e) {
            console.error('[office-engine collab] unsent changes cannot be merged', e)
            why = 'failed'
          }
        }
        if (moved) {
          const items: Item<Op>[] = moved.items.map((it) => ({ op: it.op, applied: false, taken: true, ...(it.wait ? { done: () => {}, fail: (e: Error) => this.emit('error', e) } : {}) }))
          // (an operation the others' left nothing of keeps its place: it is where a batch starts, and counts in it)
          // and it is sent as the batch it was, whole
          for (let at = 0, b = 0; b < moved.batches.length; at += moved.batches[b++].n) {
            const { root } = pieceOf(moved.batches[b].id)
            const places = placesOf(moved.batches[b])
            if (items[at]) items[at].batch = moved.batches[b].id
            items.slice(at, at + places.length).forEach((it, i) => Object.assign(it, { root, place: places[i] }, i < places.length - 1 && { tied: true }))
          }
          const live = items.some((it) => it.op !== null) ? items : []
          // (counted before it is tried: what takes the page down with it is set aside in the end)
          await patient(store.write({ ...record.head, tries: head.tries + 1 }))
          await this.prepare(live.flatMap((it) => (it.done || it.op === null ? [] : [it.op])))
          // (something was typed while that waited: after it)
          if (this.pending || this.closed) {
            await patient(store.write(record.head))
            break
          }
          try {
            for (const it of live) {
              if (it.done || it.op === null) continue
              const res = await this.adapter.apply(it.op, 'replay')
              it.undo = res.undo
              it.applied = true
            }
          } catch (e) {
            console.error('[office-engine collab] unsent changes cannot be applied', e)
            why = 'failed'
            await this.revertAll(live)
            this.adapter.settled?.()
          }
          if (!why) {
            this.buffer.unshift(...live)
            k.since = head.time
            k.denied = head.denied ?? 0
            // (with a hub that takes parts they are counted anew, see `closedOn`)
            this.dropped(this.most ? 0 : head.drops ?? 0)
            gone()
            const state = this.record()
            if (state && !(await k.keeper.take(state, id!))) {
              // (it stays where it was, for a time the store works: what is not sent from here is not sent twice)
              this.buffer = this.buffer.filter((it) => !live.includes(it))
              await this.revertAll(live)
              k.found = []
            } else if (!state) await patient(store.remove(id!))
            this.adapter.settled?.()
            this.emit('change', undefined)
            if (refused) this.emit('unsent', undefined)
            return this.pending > 0
          }
        }
        // (those of its batches that are in the room arrived: they are not among what was not sent)
        const there = arrived(head, this.log)
        const reaches = head.rev >= this.rev || (this.log[0]?.seq ?? Infinity) <= head.rev + 1
        if (there.n === head.count) await patient(store.remove(id))
        else await patient(store.write({ ...head, first: head.first + there.n, count: head.count - there.n, batches: there.rest, refused: why!, ...(reaches ? {} : { maybe: true }) }))
        gone()
        this.emit('unsent', undefined)
      } catch (e) {
        console.warn('[office-engine collab] unsent changes cannot be taken up', e)
        gone()
      } finally {
        release?.()
      }
    }
    if (k && !k.found.length) k.floor = Infinity
    return false
  }

  /** the records left are taken up one by one, each once the one before it is in the room */
  private takeNext() {
    if (this.taking || this.nextFound() === undefined || this.pending || this.status !== 'live' || !this.online || this.behind || this.closed) return
    this.taking = true
    this.enqueue(async () => {
      try {
        if (await this.takeUp()) await this.flush()
      } finally {
        this.taking = false
      }
    })
  }

  // ---------------------------------------------------------------- internals

  /** the id of the batch at `rev`, when known (from the log, or the context of the snapshot joined from) */
  private last(): string | undefined {
    const e = this.log[this.log.length - 1]
    return e && e.seq === this.rev ? e.id : undefined
  }

  /**
   * An operation of the room could not be applied here, and no fingerprint was reported since. It may be one that comes
   * to nothing in every copy, which is no fault; or this copy is not the room's document any more. The fingerprint
   * tells: it is reported at the next moment there is one, not once things are quiet, with what happened (`failed`).
   */
  private failed = false
  /** it was so once: said again where the connection broke, since a report on its way then may not have come through */
  private failedOnce = false
  /** no such report before this time: a large document takes a while to go through, and is not held up by it again and again */
  private failedNext = 0

  /** after the document changed: its fingerprint is reported once things are quiet (see `Adapter.digest`) */
  private scheduleDigest() {
    if (!this.adapter.digest || !this.hubDigests || this.closed) return
    clearTimeout(this.digestTimer)
    const quiet = this.opts.digestDelay ?? 1500
    this.digestTimer = setTimeout(() => this.enqueue(() => this.reportDigest()), this.failed ? Math.min(quiet, Math.max(0, this.failedNext - Date.now())) : quiet)
  }

  private async reportDigest() {
    if (this.closed || this.status !== 'live' || !this.online || this.pending > 0 || this.rev === this.digested) return
    const { rev, failed } = this
    const from = Date.now()
    let d: string | undefined
    try {
      d = await this.adapter.digest!()
    } catch (e) {
      console.error('[office-engine collab] digest failed', e)
      return
    }
    if (failed) this.failedNext = Date.now() + 10 * (Date.now() - from)
    // (a local op registered meanwhile, `push`, is in the document: the fingerprint is not the room's)
    if (!d || this.closed || this.rev !== rev || this.pending > 0) return
    this.digested = rev
    this.failed = false
    this.transport.send({ t: 'digest', seq: rev, d, ...(failed ? { failed } : {}) })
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
   * The session stops for a reason that may pass (a connection that may not edit now): the pending changes are kept for
   * the next page, but not for ever, or a viewer that may never edit would stop each time it is opened.
   */
  private stoppedWith() {
    const k = this.keeping
    if (k && this.pending && ++k.denied >= UNSENT_TRIES) k.refused = 'failed'
  }

  /**
   * Stops the session. The document is left as it is: the local changes not in the room (`pending`) are still in it,
   * and the message says so, since reopening (what it asks) starts from the room's copy without them: saving this one
   * first keeps them (`save` is not a shared edit, it still works).
   */
  private fail(message: string, unsent: UnsentReason | null = null) {
    const n = this.pending
    // (a record that stopped a session must not stop the next one: set aside, and said then)
    if (n && unsent && this.keeping) this.keeping.refused = unsent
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
    this.tasks++
    this.queue = this.queue
      .then(fn)
      .catch((e) => {
        console.error('[office-engine collab]', e)
        this.emit('error', e as Error)
      })
      // (whatever adds or settles a local op is queued)
      .then(() => {
        this.taskDone()
        this.persist()
        this.tell()
        this.takeNext()
      })
      .finally(() => this.tasks--)
  }

  private taskDone() {
    try {
      this.adapter.taskDone?.()
    } catch (e) {
      console.error('[office-engine collab]', e)
    }
  }

  private tell() {
    const n = this.pending
    if (n !== this.told) this.emit('pending', (this.told = n))
  }

  private async onMessage(m: HubMsg, link: number) {
    if (this.closed || this.status === 'error') return
    switch (m.t) {
      case 'welcome': {
        this.welcomed = link
        if (m.reset) return this.fail('The shared document history was reset; reopen the document', 'reset')
        const first = !this.joined
        // (before anything is applied: a copy that went on would show the file without those changes, and say nothing)
        if (first && this.adapter.knows && this.foreignHistory(m)) return this.fail(FOREIGN)
        this.site = m.site
        this.key = m.key
        this.hubDigests = m.digest === true
        this.most = typeof m.parts === 'number' ? m.parts : 0
        this.joined = true
        if (first) {
          this.log = (m.ctx ?? []) as Entry<Op>[]
          this.setStatus('syncing')
          if (Array.isArray(m.init) && !(await this.init(m.init as Op[], m.origin))) return
          await this.look(m.seq, m.origin)
        } else if (this.relook) await this.look(m.seq, m.origin, true)
        this.relook = false
        if (this.failedOnce) [this.failed, this.digested] = [true, -1]
        this.peers.clear()
        for (const p of m.peers) this.peers.set(p.site, checkedPeer(p))
        this.emit('peers', [...this.peers.values()])
        for (const b of m.log) {
          await this.onBatch(b, b !== m.log[m.log.length - 1])
          // (each is a rebase of its own. Told once at the end, a view would take a slide that came meanwhile under the
          // part name of a deleted one for that one, and a long catch-up would show nothing until it is through)
          this.taskDone()
          // a batch that cannot be merged stopped the session: it does not go live again with the rest unread (the
          // document stayed editable, and what was typed forked from the room's)
          if (this.statusNow() === 'error') return
        }
        // (the connection may have broken and opened again meanwhile: what was missed then is in the welcome to come)
        if (link === this.link) this.behind = false
        // (all that was sequenced is here: the changes of a page before are moved past it, then sent as ours)
        await this.takeUp()
        if (this.inflight) {
          // not sequenced before the connection dropped (the hub ignores it if the first send arrived)
          this.sendAgain()
        }
        await this.flush()
        // (what was to be sent was more than this hub takes)
        if (this.statusNow() === 'error') return
        if (this.presence !== undefined) this.transport.send({ t: 'presence', data: this.presence })
        // (what is sent now may be what the connection closes on: said to be live once that is through, see `ack`)
        // (nor is it, where the connection closed again while the welcome was gone through)
        if (!this.online || link !== this.link) this.setStatus('offline')
        else if (!this.most || this.drops < 2) this.setStatus('live')
        this.scheduleDigest()
        return
      }
      case 'batch':
        return this.onBatch(m.b, --this.coming > 0)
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
        // (before the welcome it is about joining, not about what is pending)
        if (this.welcomed !== link) return this.fail(m.message)
        // (let go while this end was asleep, say: nothing is wrong with what is pending)
        if (m.message === PARTS_LOST) return this.sendAgain()
        // only what is refused for what it is is set aside: sent again, it would be refused again
        if (REFUSED_OPS.includes(m.message)) return this.fail(m.message, 'failed')
        this.stoppedWith()
        return this.fail(m.message)
      case 'diverged':
        // edits made on it would be applied differently by the others: it stops here, to be opened again
        this.emit('diverged', m.seq)
        this.stoppedWith()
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

  private async onBatch(b: Batch, more: boolean) {
    if (b.seq <= this.rev) return
    if (b.seq !== this.rev + 1) return this.fail(`Missed operations (${this.rev + 1}…${b.seq - 1})`)
    this.adapter.madeAt?.(b.rev ?? 0)
    // (a batch a page before had sent, sequenced only now: ours by its id, taken up, and not sent from here yet or cut)
    const waiting = [...(this.inflight?.items ?? []), ...this.buffer]
    if (b.id !== undefined && b.id !== this.inflight?.id && waiting[0]?.taken) {
      const sent = pieceOf(b.id)
      const past = waiting.findIndex((it) => it.root !== sent.root || it.place! < sent.from || it.place! >= sent.to)
      const n = past < 0 ? waiting.length : past
      if (n > 0 && n >= waiting.length - this.buffer.length) {
        this.inflight = { id: b.id, base: this.rev, items: waiting.slice(0, n) }
        this.buffer = waiting.slice(n)
      }
    }
    // (an id that nobody could guess is ours, whatever the site: it may have been sent before that was known)
    const ours = this.inflight?.items[0]?.taken || pieceOf(b.id ?? '').root === b.id || this.inflight?.sites?.includes(b.site)
    if (this.inflight && b.id === this.inflight.id && ours) {
      // that page may have put more into it than its record heard of: applied as anyone's
      let more: Op[] = []
      const head = this.inflight.items[0]
      if (b.site !== this.site && head?.taken) {
        const ops = this.canonical(b)
        if (ops === null) return
        more = beyond(
          ops,
          // (what stands for an op that came to nothing is not what the batch has of it: see `Adapter.nothing`)
          this.inflight.items.flatMap((it) => (it.op === null || (it.op as { t?: unknown }).t === 'none' ? [] : [it.op])),
        )
      }
      await this.ack(b, more)
    } else {
      const ops = this.canonical(b)
      if (ops === null) return
      await this.remote(ops)
      this.adapter.arrived?.(Array.isArray(b.ops) ? (b.ops as Op[]) : [])
      this.log.push({ seq: b.seq, site: b.site, ops, id: b.id })
      if (b.id !== undefined) this.renamed(b.id)
    }
    this.rev = b.seq
    const max = this.opts.logWindow ?? 5000
    // (what came after a record still to be taken up stays until it is)
    const floor = this.keeping?.floor ?? Infinity
    let over = this.log.length - max
    while (over > 0 && this.log[over - 1].seq > floor) over--
    if (over > 0) this.log.splice(0, over)
    await this.flush()
    this.adapter.settled?.(more)
    this.emit('change', undefined)
    this.scheduleDigest()
  }

  /**
   * Whether what a room holds was made with its file opened as another kind of document (a later release may open a
   * file as something else): all of what earlier revisions made, or all there is, is of another kind. One op that is
   * not of this kind among others that are locks nobody out: it is left to fail alone, as any op that cannot apply.
   */
  private foreignHistory(m: Extract<HubMsg, { t: 'welcome' }>): boolean {
    // a snapshot taken with the document open as this kind (what its context holds was applied to it) proves the kind:
    // what comes after it holds only what is new, and one unknown operation there would be all there is
    if (m.from > 0 && Array.isArray(m.ctx) && m.ctx.some((e) => Array.isArray(e.ops) && e.ops.some((o) => this.adapter.knows!(o as Op)))) return false
    // (what brings an upload to a snapshot was made of the history before it: of no newer a revision than that)
    const held: [op: unknown, older: boolean][] = (Array.isArray(m.init) ? (m.init as unknown[]) : []).map((o) => [o, true])
    for (const b of Array.isArray(m.log) ? m.log : []) for (const o of Array.isArray(b.ops) ? b.ops : []) held.push([o, (b.rev ?? 0) < OPS_REV])
    const told = held.filter(([o]) => {
      const t = (o as { t?: unknown } | null)?.t
      return typeof t === 'string' && t !== 'revert' && t !== 'comment'
    })
    const noneKnown = (list: typeof told) => !!list.length && !list.some(([o]) => this.adapter.knows!(o as Op))
    return noneKnown(told) || noneKnown(told.filter(([, older]) => older))
  }

  /** batch ops transformed against the concurrent batches sequenced before it */
  private canonical(b: Batch): Op[] | null {
    // (a batch of a hub that does not check what it relays: no list of ops is no ops)
    const sent = Array.isArray(b.ops) ? (b.ops as Op[]) : []
    let ops = sent.map((o) => o as Op | null)
    if (b.base < b.seq - 1 && (this.log[0]?.seq ?? Infinity) > b.base + 1 && this.rev > b.base) {
      this.fail('Operation is too old to merge; reopen the document')
      return null
    }
    const prior: Op[] = []
    for (const e of this.log) {
      if (e.seq <= b.base || e.site === b.site) continue
      ops = this.over(ops, e.ops)
      prior.push(...e.ops)
    }
    const out = ops.filter(notNull)
    if (prior.length) this.adapter.merged?.(out, prior, sent.filter((_, i) => ops[i] !== null))
    return out
  }

  /**
   * The ops of one batch (each made after the ones before it) adjusted to apply after `prior`, sequenced first. A
   * prior op goes through the ops of the batch one by one, as the later ones see it: two keys typed one after the
   * other, and another site's key typed between the two places, gave the second key after it. The sender (`remote`)
   * and every other client (`canonical`) compute the same: the room agrees.
   *
   * `waiting`: `ops` are our own not yet sequenced, of more than one batch. One that waits for the hub is not in the
   * document the ops after it were made on: `prior` goes on to them as it came to it, and `ack` moves them past it. (It
   * is the last of its batch: no other client meets the case.)
   *
   * `past`: takes what is left of each of `prior` once it went through all of `ops`
   */
  private over(ops: (Op | null)[], prior: Op[], waiting = false, past?: Op[]): (Op | null)[] {
    let out = ops
    for (const r of prior) {
      let seen: Op | null = r
      out = out.map((o) => {
        if (o === null || seen === null) return o
        const next = this.adapter.transform(o, seen)
        if (!waiting || !this.adapter.pessimistic?.(o)) seen = this.adapter.transform(seen, o, true)
        return next
      })
      if (seen !== null) past?.push(seen)
    }
    return out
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
  private async replay(it: Item<Op>, kind: ApplyKind, answers?: (() => void)[]): Promise<ApplyResult | undefined> {
    if (!it.op) return undefined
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
      return res
    } catch (e) {
      // keep the op in the batch: other clients run it too and fail the same way (or do not: see `failed`)
      console.error('[office-engine collab] replay failed', e)
      this.failed = this.failedOnce = true
      return undefined
    }
  }

  /**
   * The adapter's async work before `ops` are applied. A failure doesn't stop the session (a batch that can't be
   * processed would block the room for good: everyone replays it): `apply` then fails for the op concerned and only
   * that op is lost.
   */
  private async prepare(ops: Op[], later: Item<Op>[] = []) {
    try {
      const work = this.adapter.prepare?.(ops, later.filter((it) => it.applied && it.op).map((it) => it.op as Op))
      if (!work) return
      let over = false
      const done = work.finally(() => {
        over = true
        this.wake?.()
      })
      // (it may fail while something asked is still being made: that is told below, not as a rejection nobody handled)
      done.catch(() => {})
      // What it waits for may be asked of this session (text being typed, written before slides are renumbered), and
      // the task for that is queued behind the one waiting here: it would never come. It is made now, in the order asked,
      // on the document as it still is, and sent after this task as if it had been made just before.
      while (!over) {
        const make = this.asked.values().next().value
        if (make) await make()
        else await new Promise<void>((r) => (this.wake = r))
      }
      this.wake = undefined
      await done
    } catch (e) {
      console.error('[office-engine collab] prepare failed', e)
    }
  }

  private async remote(ops: Op[]) {
    await this.prepare(ops, this.mine())
    const done = this.adapter.hold?.()
    try {
      await this.merge(ops)
    } finally {
      done?.()
    }
  }

  /** the local changes that are not in the room, in order, with those made in the sessions after this one */
  private mine(): Item<Op>[] {
    return [...(this.inflight?.items ?? []), ...this.buffer, ...this.later()]
  }

  /** what was typed in the sessions begun since this one was closed */
  private later(): Item<Op>[] {
    return this.next ? [...this.next.buffer, ...this.next.later()] : []
  }

  /**
   * `next` goes on from here once this session is through (see `SessionOptions.resume`). What is typed in it before that
   * is made on the document as it is then: what this one still applies moves it, as if it had been typed here.
   */
  followedBy(next: CollabSession<Op>) {
    this.next = next
  }

  /**
   * What our own ops say of this copy is to be said anew, as they are about to be made again (see `Adapter.anew`): of those
   * nobody has yet, those after `sent`. One a page before may have sent stays as it is, and so does the rest of an action
   * begun in `sent`. Whether there is one.
   */
  private renew(sent: Item<Op>[] = []): boolean {
    let some = false
    let begun = !!sent.at(-1)?.tied
    for (const it of [...this.buffer, ...this.later()]) {
      if (it.op !== null && !it.taken && !begun) {
        const op = this.adapter.anew?.(it.op) ?? it.op
        if (op !== it.op) some = this.renewed = true
        it.op = op
      }
      begun &&= !!it.tied
    }
    return some
  }

  /** the action that starts with `items[at]`, where one does that nobody has yet, is about to be made again: left out as a whole when it cannot be done by now */
  private async recheck(items: Item<Op>[], at: number) {
    const { check, taken } = items[at]
    if (!check || taken || this.inflight?.items.includes(items[at])) return
    const all = items.slice(at, items.findIndex((it, i) => i >= at && !it.tied) + 1)
    const ops = all.map((it) => it.op).filter(notNull)
    try {
      if (ops.length === all.length && (await check(ops, items.slice(0, at).map((it) => it.op).filter(notNull)))) return
    } catch (e) {
      console.error('[office-engine collab] replay failed', e)
    }
    for (const it of all) it.op = null
  }

  private async merge(ops: Op[]) {
    const pending = this.mine()
    if (!pending.length) {
      if (this.adapter.amends) {
        for (const op of ops) {
          this.adapter.follow?.([])
          if (await this.applyRemote(op)) this.adapter.follow?.([op])
        }
        return
      }
      this.adapter.follow?.(ops)
      for (const op of ops) await this.applyRemote(op)
      return
    }
    const renewed = this.renew(this.inflight?.items)
    const here: Op[] = []
    const next = this.over(
      pending.map((it) => it.op),
      ops,
      true,
      here,
    )
    const applied = pending.filter((it) => it.applied && it.op).map((it) => it.op as Op)
    const made = pending.map((it) => it.op)
    if (!this.adapter.amends) this.adapter.follow?.(here)
    const met = next.some((o, i) => o !== pending[i].op) || (applied.length > 0 && (this.adapter.conflicts?.(applied, ops) ?? true))
    // (waited for only where the document has to be asked: nothing else runs in between where it has not)
    const rebase = (typeof met === 'boolean' ? met : await met) || renewed || (!!this.adapter.amends && ops.some((o) => this.adapter.pessimistic?.(o)))
    if (this.adapter.amends) this.adapter.follow?.(rebase ? [] : here)
    if (rebase) await this.revertAll(pending)
    for (const op of ops) await this.applyRemote(op)
    pending.forEach((it, i) => (it.op = next[i] ?? (it.op && (this.adapter.nothing?.(it.op) ?? null))))
    if (!rebase) return
    // (once more, past what they turned out to do)
    if (this.adapter.amends) {
      const amended: Op[] = []
      this.over(made, ops, true, amended).forEach((op, i) => (pending[i].op = op ?? (made[i] && (this.adapter.nothing?.(made[i]!) ?? null))))
      this.adapter.follow?.(amended)
    }
    for (const [i, it] of pending.entries()) {
      await this.recheck(pending, i)
      if (!it.op || (this.adapter.pessimistic?.(it.op) && !it.applied && it.done)) continue
      await this.replay(it, 'replay')
    }
  }

  private async applyRemote(op: Op): Promise<boolean> {
    try {
      await this.adapter.apply(op, 'remote')
      return true
    } catch (e) {
      console.error('[office-engine collab] remote op failed', e, op)
      this.failed = this.failedOnce = true
      this.emit('error', e as Error)
      return false
    }
  }

  /** our in-flight batch was sequenced */
  private async ack(b: Batch, more: Op[] = []) {
    const items = this.inflight!.items
    this.inflight = null
    if (this.keeping) this.keeping.denied = 0
    this.dropped(0)
    this.tellStuck()
    if (this.status === 'offline' && this.online && !this.behind) this.setStatus('live')
    const hole = items.findIndex((it) => it.op && !it.applied)
    const answers: (() => void)[] = []
    if (hole >= 0) {
      // the ops of the batch that were waiting for the hub: the local ops made since were made on a document without
      // them, and are moved past them before they are replayed and sent (a row typed in while a row insert above it
      // waited went to the row below it: the one the insert had pushed down to where it was typed)
      const waited = items.slice(hole).filter((it) => it.op && !it.applied).map((it) => it.op as Op)
      await this.prepare(waited, [...items.slice(hole), ...this.buffer, ...this.later()])
      // (what they are to do changed while that was asked: asked for that too, before anything is taken back)
      while (this.adapter.unready?.(waited)) await this.prepare(waited, [...items.slice(hole), ...this.buffer, ...this.later()])
      // pessimistic ops run now, in order: later local ops are replayed after them (those made while `prepare` waited too)
      const rest = [...this.buffer, ...this.later()]
      this.renew(items)
      if (this.adapter.amends) this.adapter.follow?.([])
      await this.revertAll([...items.slice(hole), ...rest])
      const past: Op[] = []
      const behind: Item<Op>[] = []
      for (const it of items.slice(hole)) {
        const { op } = it
        const res = await this.replay(it, it.done && !it.taken ? 'local' : 'replay', answers)
        // (one taken back by what goes behind it: the ops made meanwhile are where they were)
        if (op && waited.includes(op) && !res?.unmoved) past.push(op, ...(res?.behind ?? []).map((x) => x.op as Op))
        for (const x of res?.behind ?? []) behind.push({ op: x.op as Op, applied: true, undo: x.undo })
      }
      this.buffer.unshift(...behind)
      // (all at once, when the waiting ops are applied: what `transform` reads off them is there then, and it goes on from
      // each op to the next, which was made after it)
      const amended: Op[] = []
      this.over(rest.map((it) => it.op), past, true, amended).forEach((op, i) => (rest[i].op = op))
      if (this.adapter.amends) this.adapter.follow?.(amended)
      for (const [i, it] of rest.entries()) {
        await this.recheck(rest, i)
        // (one taken up has no caller to show what it did: applied as a replay, which the view is told of)
        if (it.op && this.adapter.pessimistic?.(it.op) && it.done) this.adapter.stillWaits?.(it.op)
        else await this.replay(it, it.done && !it.taken ? 'local' : 'replay', answers)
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
    this.log.push({ seq: b.seq, site: b.site, ops: [...items.map((i) => i.op).filter(notNull), ...more], id: b.id })
    if (more.length) {
      await this.remote(more)
      this.adapter.arrived?.(more)
    }
  }

  /** how many ops of the buffer the next batch takes */
  private cut(): number {
    let bytes = 0
    const at = this.buffer.findIndex((it, i) => {
      const next = this.buffer[i + 1]
      bytes += wireSize(it.op)
      // (nor does it go past where the record on the device says another batch starts)
      return !this.together(it, next) && (this.waits(it) || this.pastTaken(i) || !!next?.batch || (!!next && bytes + wireSize(next.op) > this.atMost(2 * BATCH_BYTES)))
    })
    return at >= 0 ? at + 1 : this.buffer.length
  }

  /**
   * Whether the op after `it` must be in its batch. A hub that takes no parts gets a batch as one message, and what is
   * between may take 16 MB in one: two halves that are too large together and not each go one by one there, cut where any
   * batch is. Should the second be refused then, the others have the first alone (cells cut, and pasted nowhere): the
   * session stops and says so, and this copy holds both. (Named as two batches for such a hub, they stay two: the record
   * on the device may still say so, and the next page would send the second again.)
   */
  private together(it: Item<Op>, next: Item<Op> | undefined): boolean {
    return !!it.tied && this.most > 0 && !next?.batch
  }

  /** a batch of several edits is no larger than `bytes`, nor than what the hub takes for sure (see `fits`) */
  private atMost(bytes: number): number {
    return this.most ? Math.min(bytes, this.most / 8) : bytes
  }

  private get sendable(): boolean {
    return !this.inflight && !!this.buffer.length && this.online && this.joined && !this.closed && this.status !== 'error' && !this.awaits()
  }

  /**
   * Whether what is to be sent has to wait for the batches missed while away: what of it says what this copy held (an
   * Undo) is said anew with each of them (see `renew`), and no more once it is on its way.
   */
  private awaits(): boolean {
    return this.behind && this.buffer.some((it) => it.op !== null && !it.taken && !!this.adapter.anew && this.adapter.anew(it.op) !== it.op)
  }

  /** (called in the queue: nothing is applied while it waits for `due`) */
  private async flush() {
    const waits = (it: Item<Op>) => this.waits(it)
    if (this.adapter.due)
      for (let it: Item<Op> | undefined; this.sendable && (it = this.buffer.find(waits)); ) {
        try {
          const op = await this.adapter.due(it.op as Op, this.behind)
          // (the connection may have gone meanwhile: it is asked again when it is back)
          if (op === undefined || (op && !this.sendable)) return
          it.op = op
          if (op) break
          it.done?.(null)
        } catch (e) {
          it.op = null
          it.fail?.(e as Error)
        }
        it.done = it.fail = undefined
      }
    if (!this.sendable) return
    // a batch ends with its first op that waits for the hub: the ops after it are made on a document without it, and
    // are moved past it (`ack`) before they are sent — sent in its batch, they went to the room as made, wrong
    // (nor does it go past where the record on the device says another batch starts)
    const items = this.buffer.splice(0, this.cut())
    const id = this.named(items, this.buffer[0])
    this.inflight = { id, base: this.rev, items }
    // (a part of a batch goes once the record names it so, or the store does not answer: an editor from before parts of
    // batches would take the whole it finds there for not sent. So does one with what was said anew: a page that takes
    // the batch up from a record that says it as it was would go on with that, when the room has it as sent)
    const link = this.link
    if (this.keeping && (this.renewed || pieceOf(id).root !== id)) await this.keeping.keeper.keep(this.record())
    // (the line was lost while that was written: nobody has the batch, and it waits like the rest for what is missed from
    // here on, to say its Undo anew with that)
    if (this.renewed && (!this.online || link !== this.link)) {
      this.buffer.unshift(...items)
      this.inflight = null
      return
    }
    this.renewed = false
    this.send()
  }
}
