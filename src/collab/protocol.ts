/**
 * Wire protocol between collaboration clients and a hub (sequencer).
 *
 * The hub is format-agnostic: it assigns a global sequence number to every
 * batch of operations, stores the log and relays presence. All transformation
 * and conflict handling happens in the clients, deterministically, so every
 * client that applies the log ends up with the same document.
 */

/**
 * The revision of the operations a client speaks: raised when operations change so that a client from before cannot
 * apply them, or would hold another document after them. A room's copies all speak one revision, the highest that
 * joined it (see `CollabHub`): a client of a lower one is refused, and told to load the newer editor.
 *
 * - 1: XLSX and PPTX operations carry their content (a slide's text as paragraphs, what an undo takes back), comments
 *   are kept as the file gives them back
 * - 2: a workbook and a presentation keep their comment threads whole (a thread deleted takes its replies with it; a
 *   reply to a thread that is not there, a thread on a sheet or a slide that is not there, is not kept); a copy of a
 *   slide points at the pictures it shows, no other
 */
export const OPS_REV = 2

export interface UserInfo {
  /** stable user id (optional, for the host app) */
  id?: string
  name: string
  /** CSS color; the hub assigns one when missing */
  color?: string
}

export interface PeerInfo extends UserInfo {
  /** per-room connection id, assigned by the hub */
  site: number
  color: string
  presence?: unknown
}

/** A batch of operations as stored in the hub log. */
export interface Batch<Op = unknown> {
  seq: number
  site: number
  /** last seq the author had applied when creating the batch */
  base: number
  /** client generated id (dedupes resends after reconnects) */
  id: string
  ops: Op[]
  /** when the hub sequenced it (ms since epoch) */
  time?: number
  /** author: user id, else name */
  user?: string
  /** the revision of the client that made it (`OPS_REV`; none: a client from before revisions) */
  rev?: number
}

/** A batch the way every client applies it: its ops transformed against the concurrent batches sequenced before it. */
export interface Entry<Op = unknown> {
  seq: number
  site: number
  ops: Op[]
  /**
   * the batch's id: what a client that joined from a snapshot tells the hub it last applied (`hello.last`). Absent in
   * the contexts of snapshots stored before it was kept.
   */
  id?: string
}

/**
 * The document materialized at `seq` (see `compact`): a file containing every batch up to `seq`,
 * plus the canonical batches right before it (`ctx`) that clients joining from that file need to
 * merge batches still based on older states.
 */
export interface Snapshot<Op = unknown> {
  seq: number
  ctx: Entry<Op>[]
  /**
   * The operations that bring the room's base file to this snapshot's document: a snapshot that has them is joined by
   * opening that file (the upload, seq 0), not the snapshot's own, and applying them first. A DOCX room's: its
   * operations name paragraphs and runs as the uploaded file has them, which a file saved from a snapshot does not
   * keep (see `docxInit`). `[]` is a snapshot of that kind too, at which nothing changed.
   */
  init?: Op[]
  /** with `init`: the fingerprint (`Adapter.digest`) of the file they apply to, as a copy holds it once opened */
  origin?: string
  /** the highest revision among the batches it holds (`Batch.rev`; none: 0): a client of a lower one cannot join the room */
  rev?: number
}

export type ClientMsg =
  /**
   * Joins a room. `base`: on the first join, the snapshot the client joins from (default 0, the original upload), whose
   * file it opened (the upload, for a snapshot that has `init`). On a reconnect: `have`, the last batch it applied,
   * and `last`, that batch's id (the hub checks it holds that batch at `have`: a hub that lost batches and numbered
   * others in their place would otherwise be taken for the same history); `site` and `key`, the site it had and the
   * key the hub gave with it, to have that site again. `init`: the client can join from a snapshot that has `init`
   * (see `Snapshot.init`); one that does not say is refused such a snapshot. `rev`: the revision of the operations it
   * speaks (`OPS_REV`; a client from before revisions says none, and is of revision 0).
   */
  | { t: 'hello'; room: string; user: UserInfo; have?: number; last?: string; site?: number; key?: string; base?: number; init?: boolean; rev?: number }
  | { t: 'ops'; id: string; base: number; ops: unknown[] }
  | { t: 'presence'; data: unknown }
  /**
   * A fingerprint of the document as the client holds it after batch `seq`, with no change of its own pending (see
   * `Adapter.digest`): the hub compares those of the same `seq` and tells a client whose copy differs (`diverged`).
   */
  | { t: 'digest'; seq: number; d: string }

const count = (v: unknown): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0
const optCount = (v: unknown): v is number | undefined => v === undefined || count(v)
const optText = (v: unknown): v is string | undefined => v === undefined || (typeof v === 'string' && v.length > 0 && v.length <= 200)

/**
 * A message as a client may send it, or null: what arrives on a connection is whatever its sender wrote. A hub reads
 * every message through this, so that one that is not of the protocol neither throws in the server nor reaches a room
 * (a batch whose `ops` is not a list would stop every client of the room that applies it).
 */
export function checkClientMsg(raw: unknown): ClientMsg | null {
  if (!raw || typeof raw !== 'object') return null
  const m = raw as Record<string, unknown>
  if (m.t === 'hello') {
    const u = m.user as Record<string, unknown> | null | undefined
    if (typeof m.room !== 'string' || !m.room || m.room.length > 1024 || !u || typeof u !== 'object') return null
    if (!optCount(m.have) || !optCount(m.site) || !optCount(m.base) || !optText(m.last) || !optText(m.key)) return null
    if (m.init !== undefined && typeof m.init !== 'boolean') return null
    if (!optCount(m.rev)) return null
    const user: UserInfo = { name: typeof u.name === 'string' ? u.name.slice(0, 200) : '' }
    if (typeof u.id === 'string') user.id = u.id.slice(0, 200)
    if (typeof u.color === 'string') user.color = u.color.slice(0, 64)
    return {
      t: 'hello', room: m.room, user,
      ...(m.have !== undefined ? { have: m.have } : {}),
      ...(m.last !== undefined ? { last: m.last } : {}),
      ...(m.site !== undefined ? { site: m.site } : {}),
      ...(m.key !== undefined ? { key: m.key } : {}),
      ...(m.base !== undefined ? { base: m.base } : {}),
      ...(m.init ? { init: true } : {}),
      ...(m.rev ? { rev: m.rev } : {}),
    }
  }
  if (m.t === 'digest') return count(m.seq) && typeof m.d === 'string' && m.d && m.d.length <= 200 ? { t: 'digest', seq: m.seq, d: m.d } : null
  if (m.t === 'ops') return typeof m.id === 'string' && m.id && m.id.length <= 200 && count(m.base) && Array.isArray(m.ops) ? { t: 'ops', id: m.id, base: m.base, ops: m.ops } : null
  if (m.t === 'presence') return { t: 'presence', data: m.data }
  return null
}

export type HubMsg =
  /**
   * `log` holds every batch with seq > `from`; `ctx` the joined snapshot's context, `init` and `origin` what brings the
   * base file to it (first join from a snapshot; see `Snapshot`); `reset` when the hub can't continue from the client's state (history lost or dropped, or another
   * history than the client's); `key`, what gives the client its `site` again when it reconnects; `digest`, the hub
   * compares fingerprints: a client sends its `digest` only then (a hub from before them refuses the message as
   * malformed, which stops the client)
   */
  | { t: 'welcome'; site: number; key?: string; digest?: boolean; seq: number; from: number; log: Batch[]; peers: PeerInfo[]; reset?: boolean; ctx?: Entry[]; init?: unknown[]; origin?: string }
  | { t: 'batch'; b: Batch }
  /** the client's copy of the document after `seq` is not the one the others hold (their `digest`s differ) */
  | { t: 'diverged'; seq: number }
  | { t: 'presence'; site: number; data: unknown }
  | { t: 'join'; peer: PeerInfo }
  | { t: 'leave'; site: number }
  | { t: 'error'; message: string }

export const PEER_COLORS = ['#1a73e8', '#e8710a', '#188038', '#d93025', '#9334e6', '#c5221f', '#007b83', '#b06000', '#3f51b5', '#e52592']
