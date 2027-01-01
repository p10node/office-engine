/**
 * Real-time collaboration for office-engine documents.
 *
 *   const collab = startCollab(client, { transport: 'wss://host/collab', room: 'doc-42', user: { name: 'Ann' } })
 *   collab.on('status', console.log)
 *   collab.close()
 *
 * Every participant must open the same base file; the hub keeps the operation log on top of it.
 * DocViewer does all of this through its `collab` prop.
 */
import type { DocumentClient } from '../core/worker/client'
import type { Methods, PdfExport } from '../core/worker/protocol'
import { DocxCollab, type DocxPresence } from './docx'
import { setPeers, type PeerView } from './hosts'
import { needsRev, type PeerInfo, type UserInfo } from './protocol'
import { CollabSession, type Adapter, type CollabStatus, type SessionEvents, type SessionState, type Unsent } from './session'
import { WebSocketTransport, type Transport } from './transport'
import { XlsxCollab } from './xlsx'
import { PptxCollab } from './pptx'
import { indexedUnsent, type UnsentStore } from './unsent'

export interface CollabOptions {
  /** hub connection: a WebSocket URL or any Transport */
  transport: Transport | string
  /** shared document id */
  room: string
  user: UserInfo
  /**
   * Sequence number of the snapshot `src` was opened from (see `compact`); default 0, the original
   * upload. The hub then only sends the batches after it.
   */
  base?: number
  /**
   * Quiet time (ms) after a change before this copy's fingerprint goes to the hub, which compares those of the copies
   * at the same point and stops one that went out of step (`diverged`); default 1500.
   */
  digestDelay?: number
  /**
   * Keeps changes the room does not have yet on this device (IndexedDB), and puts them into the room the next time the
   * same user opens it: typed while the connection was down, they survive a reload. Default true; false keeps and reads
   * nothing. Or a store of your own.
   */
  keepUnsent?: boolean | UnsentStore
}

export interface Collab {
  readonly session: CollabSession<unknown>
  readonly status: CollabStatus
  /** collaborators currently connected (without the local user) */
  readonly peers: PeerInfo[]
  /** local operations not yet confirmed by the hub */
  readonly pending: number
  /** whether all of them are kept on this device (see `keepUnsent`) */
  readonly kept: boolean
  /** changes kept earlier that could not be put back into the document */
  unsent(): Promise<Unsent[]>
  /** has changes that were too large to reach the server tried again (see `CollabSession.retry`) */
  retryUnsent(id: string): Promise<void>
  /** removes one of them, for good */
  discardUnsent(id: string): Promise<void>
  on<K extends keyof SessionEvents>(event: K, fn: (d: SessionEvents[K]) => void): () => void
  /** screen rectangles of a collaborator's DOCX selection (for custom overlays) */
  rects(root: HTMLElement, peer: PeerView): { caret: DOMRect | null; sel: DOMRect[] } | null
  close(): void
}

interface AnyAdapter extends Adapter<unknown> {
  /** whether `method` changes the document (and becomes a shared operation) */
  captures(method: keyof Methods): boolean
  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined
  submit?: (op: never) => Promise<unknown>
  submitAll?: (ops: never[], check?: () => Promise<boolean>) => Promise<unknown[] | null>
  push?: (op: never, undo: never) => void
  nextId?: () => string
  onPresence?: (p: never) => void
  setSite?(site: number): void
  dispose?(): void
  /** `digest` as it is at this moment, with what else a document has to have in common with the room's to go on in it */
  mark?(): Promise<string | undefined>
  /** a view has writes on their way to the document */
  writing?(): boolean
  /** after `dispose`: calls `fn` when a view changes the document without a call `captures` tells of; returns how to stop that */
  watch?(fn: () => void): () => void
}

/**
 * What the last session of a document left to the next one. A host that changes the user, the color or the address
 * of the hub starts a new session on the same document: it goes on from where the last one was, instead of having
 * the room's history applied again over the changes the document already holds.
 */
const handed = new WeakMap<DocumentClient, { take(typed: () => boolean): Promise<SessionState>; left: Left; session: CollabSession<unknown> }>()

/** what is known of the document as a session left it */
interface Left {
  /** its fingerprint is asked for: what is done from here on is not in it */
  asked: boolean
  /** something was done before that: what it was is not known */
  early: boolean
  /** something was typed in the session that began since */
  typed?: () => boolean
  /** of the session before, as long as that is not asked for */
  before?: Left
}

/** calls that put something in the file nothing refers to yet: the change is the edit that follows */
const ALONE = new Set<keyof Methods>(['docx.image', 'docx.link'])

/** calls a session answers, which change nothing by themselves */
const READS = new Set<keyof Methods>(['pptx.history', 'pptx.stamp', 'pptx.entered'])

/**
 * Whether a call reads all of the document, and so as the changes asked for before it leave it: the engine makes both in
 * the order asked. In a room those changes wait in the session, and it takes some back for a moment (see
 * `CollabSession.whole`). One that names a place (`xlsx.copy`, the pages of one sheet) does not wait: what others insert
 * meanwhile would put something else there.
 */
function readsAll(method: keyof Methods, args: unknown[]): boolean {
  if (method === 'save') return true
  if (method !== 'pages.svg') return false
  const { sheets, slides, pages } = (args[0] ?? {}) as PdfExport
  return !Array.isArray(sheets) && !slides && !pages
}

/** how long the writes of an editor are waited for (ms) */
const WRITES_MS = 3000

/**
 * What the session gave, for the next one; it says whether the document was changed after `close`: such a change is in
 * no operation, and a session that goes on with it would have another document than the room.
 *
 * The document itself is compared, as it was at `close` and as it is when the next session starts, by what the room
 * compares too (`Adapter.digest`): a call that changed nothing is no change, nor is one taken back since, and an edit is
 * seen whichever way it was made. The engine takes the fingerprint between two writes, in the order asked, so asking for
 * it at once is enough. Where that cannot be (what the session was still doing, or the editor was still writing) it is
 * waited for. Not to be told all the same, what was seen being called or edited counts as a change.
 *
 * No call waits here for the session: it may be waiting for the view (`Adapter.prepare`: the text of a slide written
 * before the slides are renumbered, a composition in a document), and the view for the call. And a call names a slide or
 * a cell by where it is now, not by where it will be once the session is through.
 */
function leave(client: DocumentClient, adapter: AnyAdapter, session: CollabSession<unknown>, before?: Left) {
  const state = session.idle().then(() => session.handoff())
  const now = () => (adapter.mark ? adapter.mark() : client.direct('collab.digest')).then((d) => d ?? undefined, () => undefined)
  const free = async () => {
    for (let i = 0; adapter.writing?.() && i < WRITES_MS / 10; i++) await new Promise((r) => setTimeout(r, 10))
    return !adapter.writing?.()
  }
  /** the document as it was left, once that is asked for */
  let was: Promise<string | undefined> | undefined
  let seen = false
  const left: Left = { asked: false, early: false, before }
  // (closed and started again before the first of them was through: that one is still to be asked for too)
  const touch = () => {
    seen = true
    for (let x: Left | undefined = left; x; x = x.before) x.early ||= !x.asked
  }
  let sameTurn = true
  void Promise.resolve().then(() => (sameTurn = false))
  const look = (known: boolean) => {
    was = known && !left.early && !left.typed?.() ? now() : Promise.resolve(undefined)
    left.asked = true
    left.before = undefined
  }
  let looked = Promise.resolve()
  if (session.working) looked = state.catch(() => {}).then(free).then(look)
  else if (adapter.writing?.()) looked = free().then(look)
  else look(true)

  const off = adapter.watch?.(touch)
  const watch: DocumentClient['interceptor'] = (method) => {
    if (adapter.captures(method) && !ALONE.has(method) && !READS.has(method)) touch()
    return undefined
  }
  client.interceptor = watch
  const take = (typed: () => boolean) => {
    left.typed = typed
    off?.()
    if (client.interceptor === watch) client.interceptor = undefined
    const same = sameTurn && !seen
    // (asked before anything typed from here on, which the new session sends)
    const is = was && !same && !adapter.writing?.() ? now() : undefined
    return state.then(async (st) => {
      const touched = seen || st.touched
      await looked
      // (one that did not go on passes on what it was given, known or not)
      const next = { ...st, was: 'was' in st ? st.was : await was, touched, changed: false }
      if (same && !st.touched) return next
      const at = is ? await is : (await free()) && !typed() ? await now() : undefined
      return { ...next, changed: next.was === undefined || at === undefined ? !!touched : next.was !== at }
    })
  }
  handed.set(client, { take, left, session })
}

export function startCollab(client: DocumentClient, opts: CollabOptions): Collab {
  // (what such a file is edited as is not the document the others of the room, or its server, have of it)
  if (client.info?.ext === 'odt') throw new Error('An OpenDocument file opened to be saved in its own format (nativeOdf) cannot be edited in a room: open it without that option')
  // (the others of a room read the file with what the host gives all of them)
  if (client.readerDateOrder && client.info?.dateColumns === 'order') throw new Error('The dates of this file were read in the order of day and month of the viewer, which others in a shared document may not have: save a copy of what was edited and reopen the document')
  const transport = typeof opts.transport === 'string' ? new WebSocketTransport(opts.transport) : opts.transport
  const docx = client.kind === 'docx' ? new DocxCollab(client) : undefined
  const adapter = (docx ?? (client.kind === 'xlsx' ? new XlsxCollab(client) : new PptxCollab(client))) as unknown as AnyAdapter
  const prior = handed.get(client)
  const resume = prior?.take(() => session.pending > 0)
  handed.delete(client)
  const keep = opts.keepUnsent ?? true
  const store = keep === true ? indexedUnsent() : keep || undefined
  const session: CollabSession<unknown> = new CollabSession<unknown>(transport, adapter, { room: opts.room, user: opts.user, base: opts.base, needs: needsRev(client.info), resume, digestDelay: opts.digestDelay, unsent: store && { store, kind: client.kind } })
  prior?.session.followedBy(session)
  adapter.submit = (op) => session.submit(op)
  adapter.submitAll = (ops, check) => session.submitAll(ops, check)
  adapter.push = (op, undo) => session.push(op, undo)
  adapter.nextId = () => session.nextId()
  adapter.onPresence = (p) => session.setPresence(p)
  const live = () => session.status === 'live'
  if (docx) docx.withdraw = (which) => session.withdraw(which as (op: unknown) => boolean)
  if (docx) docx.takeBack = (which) => session.takeBack(which as (op: unknown) => boolean)
  if (adapter instanceof XlsxCollab) adapter.live = live
  if (adapter instanceof PptxCollab) adapter.parts = () => session.parts
  client.link = { live, watch: (fn) => session.on('status', () => fn(live())), idle: () => session.idle(), ordering: () => session.ordering, pending: (fn) => session.on('pending', fn) }
  client.interceptor = (method, args) => {
    if (readsAll(method, args)) return session.whole(() => client.direct(method, ...(args as Parameters<Methods[typeof method]>)))
    if (!adapter.captures(method)) return undefined
    // editing before the shared history was replayed would fork the document
    if (session.status === 'connecting' || session.status === 'syncing' || session.status === 'error') {
      return Promise.reject(new Error(session.status === 'error' ? session.error ?? 'Collaboration stopped' : 'Document is still syncing'))
    }
    return adapter.intercept(method, args)
  }
  const offs = [
    session.on('peers', (peers) => {
      setPeers(client, peers)
      // (connected again, perhaps with another site, and not said to be live until what is pending got through)
      if (session.status === 'offline') adapter.setSite?.(session.site)
    }),
    session.on('status', (s) => {
      if (s === 'live' || s === 'offline') adapter.setSite?.(session.site)
    }),
  ]
  let closed = false
  return {
    session,
    get status() {
      return session.status
    },
    get peers() {
      return [...session.peers.values()]
    },
    get pending() {
      return session.pending
    },
    get kept() {
      return session.kept
    },
    unsent: () => session.unsent(),
    retryUnsent: (id) => session.retry(id),
    discardUnsent: (id) => session.discard(id),
    on: (event, fn) => session.on(event, fn),
    rects: (root, peer) => {
      const p = peer.presence as DocxPresence | undefined
      return docx && p?.k === 'docx' ? docx.rects(root, p) : null
    },
    close() {
      // (closed already: what is done to the document since is watched, or another session has it)
      if (closed) return
      closed = true
      offs.forEach((f) => f())
      session.close()
      adapter.dispose?.()
      leave(client, adapter, session, prior?.left)
      setPeers(client, [])
    },
  }
}

export { CollabHub, type HubOptions, type HubConnection, type RoomLog, type RoomState } from './hub'
export { compact, downloadCopy, type CompactOptions } from './compact'
export { RoomStore, MemoryBlobStore, olderBatches, type BlobStore, type RoomHead, type RoomStoreOptions, type Version } from './store'
export { CollabSession, type Adapter, type CollabStatus, type Unsent } from './session'
export { indexedUnsent, type UnsentHead, type UnsentItem, type UnsentReason, type UnsentRecord, type UnsentStore } from './unsent'
export { MemoryTransport, WebSocketTransport, type ClosedWhy, type Transport, type TransportStatus } from './transport'
export type { Batch, ClientMsg, Entry, HubMsg, PeerInfo, Snapshot, UserInfo } from './protocol'
export { CSV_REV, DATES_REV, DIAGRAM_REV, DRAWN_REV, HTML_REV, MARKDOWN_CELLS_REV, MARKDOWN_HTML_REV, MARKDOWN_ITEM_REV, MARKDOWN_REV, MARKDOWN_RULE_REV, OPS_REV } from './protocol'
export { encode, decode } from './codec'
