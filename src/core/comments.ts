/**
 * Comments, the same way for every format: threads of plain-text comments kept by the worker and written into the
 * file the way Word, Excel and PowerPoint store them (DOCX `comments.xml`, XLSX threaded comments, PPTX modern
 * comments). A thread is a root comment and its replies (`parent`).
 *
 * Where a thread points: DOCX — the text marked with its id (`cm` on runs, it moves with the text); XLSX — a cell;
 * PPTX — a point on a slide, or beside the corner of one of its shapes, with which it moves.
 */

import { hash128 } from './hash'

/** someone who writes or is mentioned in comments; `id`: the host app's user id, when known */
export interface CommentUser {
  name: string
  id?: string
  initials?: string
}

export type CommentMention = CommentUser

/**
 * XLSX: a cell of the sheet stored at part `sheet`; PPTX: a point (slide px, 96 per inch) on the slide stored at part
 * `slide`. `on`: the shape (its id) the thread goes with, and how far from the top left corner of that it points: `x`
 * and `y` are then where that is now, and setting them alone moves nothing
 */
export type CommentAnchor = { sheet: string; r: number; c: number } | { slide: string; x: number; y: number; on?: ShapePoint }

export interface ShapePoint {
  shape: number
  x: number
  y: number
}

export interface DocComment {
  /**
   * durable id: the same after saving and reopening (DOCX durableId, XLSX / PPTX GUID). A workbook comment set under an
   * id that is no GUID is kept under the GUID made from it (and still answers to the id it was given, `CommentStore.key`)
   */
  id: string
  /** id of the thread's root comment, for replies */
  parent?: string
  author: CommentUser
  /**
   * ISO 8601. One without a zone (`2026-12-24T09:15:00`) is what the clock of its author said, in a zone nobody knows:
   * a DOCX file can say no more (see `momentOf`). `new Date(time)` reads it as local time, as Word does
   */
  time: string
  /** DOCX: how many minutes the clock of its author was ahead of UTC when it was made (the file has that clock's time too) */
  zone?: number
  /** plain text, lines separated by '\n'; mentions are written in it as "@Name" */
  text: string
  /** people mentioned in `text` */
  mentions?: CommentMention[]
  /** the thread is resolved (root comments) */
  done?: boolean
  /** where the thread points (XLSX / PPTX root comments) */
  at?: CommentAnchor
}

/** A thread as views list it: the root, its replies in time order */
export interface CommentThread {
  root: DocComment
  replies: DocComment[]
}

const cmp = (a: string | number, b: string | number) => (a < b ? -1 : a > b ? 1 : 0)

/**
 * The threads of a comment list (replies whose root is gone are left out): roots in list order, or, given `rank` (the
 * place of a comment in the file it was read from, none for a new one), those read in the file's order and the new
 * ones after them by time; replies by time. Ties go to the file's order, then to the id: the order is the comments'
 * own, never the order in which they were added (two replicas that took the same comments in another order list
 * them alike, and so does a comment deleted and brought back).
 *
 * Times that name no zone cannot be told apart from those that do without one: a view (no `rank`) reads them as local
 * time, as it shows them; where `rank` is given, which has to be the same in every zone, replies of both kinds go by
 * their place in the file, the new ones after them.
 */
export function threadsOf(list: Iterable<DocComment>, rank?: (id: string) => number): CommentThread[] {
  const out: CommentThread[] = []
  const byId = new Map<string, CommentThread>()
  const replies: DocComment[] = []
  for (const c of list) {
    if (c.parent) replies.push(c)
    else {
      const t = { root: c, replies: [] }
      byId.set(c.id, t)
      out.push(t)
    }
  }
  const at = rank ?? (() => Infinity)
  for (const r of replies) byId.get(r.parent!)?.replies.push(r)
  const local = (c: DocComment) => {
    const t = Date.parse(c.time)
    return Number.isNaN(t) ? -Infinity : t
  }
  for (const t of out) {
    const mixed = !!rank && t.replies.some((c) => hasZone(c.time)) && t.replies.some((c) => !hasZone(c.time))
    const place = (a: DocComment, b: DocComment) => cmp(at(a.id), at(b.id))
    const time = (a: DocComment, b: DocComment) => (rank ? cmp(a.time, b.time) : cmp(local(a), local(b)))
    t.replies.sort((a, b) => (mixed ? place(a, b) || time(a, b) : time(a, b) || place(a, b)) || cmp(a.id, b.id))
  }
  if (rank) out.sort((a, b) => cmp(at(a.root.id), at(b.root.id)) || cmp(a.root.time, b.root.time) || cmp(a.root.id, b.root.id))
  return out
}

/**
 * The people `text` mentions ("@Name"), among `people` (formats that keep no mention of their own — DOCX, PPTX — list
 * the people mentioned with the authors, and get the mentions back this way when the file is read again)
 */
export function mentionsIn(text: string, people: CommentUser[]): CommentUser[] | undefined {
  if (!text.includes('@')) return undefined
  const out: CommentUser[] = []
  let rest = text
  for (const u of [...people].sort((a, b) => b.name.length - a.name.length)) {
    if (!u.name || !rest.includes('@' + u.name) || out.some((m) => (m.id ?? m.name) === (u.id ?? u.name))) continue
    out.push(u.id ? { name: u.name, id: u.id } : { name: u.name })
    // a longer name taken first keeps its shorter prefixes from matching it again
    rest = rest.split('@' + u.name).join('\u0000')
  }
  return out.length ? out : undefined
}

/** initials for an avatar: "Ann Lee" → "AL" */
export function initialsOf(name: string): string {
  const words = name.trim().split(/[\s._@-]+/).filter(Boolean)
  if (!words.length) return '?'
  const first = [...words[0]][0] ?? ''
  const last = words.length > 1 ? ([...words[words.length - 1]][0] ?? '') : ''
  return (first + last).toUpperCase()
}

const hex = (n: number) => {
  const a = new Uint8Array(n)
  crypto.getRandomValues(a)
  return [...a].map((b) => b.toString(16).padStart(2, '0')).join('').toUpperCase()
}

/** a GUID the way Office writes them: {8-4-4-4-12}, upper case */
export function newGuid(): string {
  const h = hex(16)
  // version 4, variant 10xx
  const v = h.slice(0, 12) + '4' + h.slice(13, 16) + ((parseInt(h[16], 16) & 3) | 8).toString(16).toUpperCase() + h.slice(17)
  return `{${v.slice(0, 8)}-${v.slice(8, 12)}-${v.slice(12, 16)}-${v.slice(16, 20)}-${v.slice(20, 32)}}`
}

/**
 * A GUID made from `seed`, in Office's form: the same seed gives the same GUID on every replica and at every save. For
 * what a writer must name and the document does not (a new person, a mention): a random one would make two replicas
 * that hold the same comments write two different files, and the same replica a new file at each save.
 */
export function guidFrom(seed: string): string {
  const h = hash128(seed)
    .map((x) => x.toString(16).padStart(8, '0'))
    .join('')
    .toUpperCase()
  const v = h.slice(0, 12) + '4' + h.slice(13, 16) + ((parseInt(h[16], 16) & 3) | 8).toString(16).toUpperCase() + h.slice(17)
  return `{${v.slice(0, 8)}-${v.slice(8, 12)}-${v.slice(12, 16)}-${v.slice(16, 20)}-${v.slice(20, 32)}}`
}

/** a DOCX paraId made from `seed` (8 hex digits, nonzero, below 0x80000000 as Word requires): see `guidFrom` */
export function paraIdFrom(seed: string): string {
  return ((hash128(seed)[0] % 0x7ffffffe) + 1).toString(16).toUpperCase().padStart(8, '0')
}

/** a DOCX durable id: 8 hex digits, below 0x7FFFFFFF as Word requires */
export function newDurableId(): string {
  const a = new Uint32Array(1)
  crypto.getRandomValues(a)
  return ((a[0] % 0x7ffffffe) + 1).toString(16).toUpperCase().padStart(8, '0')
}

/** a new comment id for a document of `kind` */
export function newCommentId(kind: 'docx' | 'xlsx' | 'pptx'): string {
  return kind === 'docx' ? newDurableId() : newGuid()
}

/** `c` with only well-formed fields (it may come from a collaborator); null when it is not a comment */
export function checkedComment(c: unknown): DocComment | null {
  if (!c || typeof c !== 'object') return null
  const x = c as Record<string, unknown>
  const str = (v: unknown, max: number) => (typeof v === 'string' && v.length <= max ? v : undefined)
  const user = (v: unknown): CommentUser | undefined => {
    if (!v || typeof v !== 'object') return undefined
    const u = v as Record<string, unknown>
    const name = str(u.name, 200)
    if (name === undefined) return undefined
    const out: CommentUser = { name }
    const id = str(u.id, 200)
    if (id) out.id = id
    const ini = str(u.initials, 10)
    if (ini) out.initials = ini
    return out
  }
  const id = str(x.id, 100)
  const author = user(x.author)
  const time = str(x.time, 40)
  const text = str(x.text, 100_000)
  if (!id || !/^[\w{}-]+$/.test(id) || !author || time === undefined || text === undefined) return null
  const out: DocComment = { id, author, time, text }
  if (Number.isInteger(x.zone) && Math.abs(x.zone as number) <= 15 * 60) out.zone = x.zone as number
  const parent = str(x.parent, 100)
  if (parent) out.parent = parent
  if (Array.isArray(x.mentions)) {
    const ms = x.mentions.map(user).filter((m): m is CommentUser => !!m)
    if (ms.length) out.mentions = ms.slice(0, 100)
  }
  if (x.done === true) out.done = true
  const at = x.at as Record<string, unknown> | undefined
  if (at && typeof at === 'object') {
    const n = (v: unknown) => typeof v === 'number' && Number.isFinite(v)
    if (typeof at.sheet === 'string' && n(at.r) && n(at.c)) out.at = { sheet: at.sheet, r: Math.max(0, Math.floor(at.r as number)), c: Math.max(0, Math.floor(at.c as number)) }
    else if (typeof at.slide === 'string' && n(at.x) && n(at.y)) {
      out.at = { slide: at.slide, x: at.x as number, y: at.y as number }
      const on = at.on as Record<string, unknown> | null | undefined
      if (on && typeof on === 'object' && Number.isInteger(on.shape) && (on.shape as number) > 0 && [on.x, on.y].every((v) => n(v) && Math.abs(v as number) < 1e5)) out.at.on = { shape: on.shape as number, x: on.x as number, y: on.y as number }
    }
  }
  return out
}

/**
 * `s` as an XML file gives it back: without the characters XML 1.0 has no place for (they are left out when it is
 * written, see `escText`), a half of a surrogate pair that stands alone as U+FFFD (what encoding it to UTF-8 makes of
 * it). What a store keeps of a comment is written this way, so that the file says what the store holds.
 */
export function fileText(s: string): string {
  let out = ''
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c < 0x20 ? c !== 0x09 && c !== 0x0a && c !== 0x0d : c === 0xfffe || c === 0xffff) continue
    if (c >= 0xd800 && c <= 0xdbff) {
      const d = s.charCodeAt(i + 1)
      if (d >= 0xdc00 && d <= 0xdfff) {
        out += s[i] + s[i + 1]
        i++
      } else out += '\ufffd'
    } else out += c >= 0xdc00 && c <= 0xdfff ? '\ufffd' : s[i]
  }
  return out
}

/**
 * `c`, set by one who did not touch its text (Resolve, an undo of one): with the text and the mentions of the comment
 * there is `now`, which may have others by then. Null where there is none: it was deleted meanwhile, and stays so.
 * (It has no text of its own to come back with, and the one it was made with may be the file's from before a decision.)
 */
export function keptText(c: DocComment, now: DocComment | null | undefined): DocComment | null {
  if (!now) return null
  const { mentions: _, ...rest } = c
  return { ...rest, text: now.text, ...(now.mentions ? { mentions: now.mentions } : {}) }
}

/** ISO time without milliseconds (what Office writes) */
export const isoOf = (t: number) => new Date(t).toISOString().replace(/\.\d{3}Z$/, 'Z')
export const nowIso = () => isoOf(Date.now())

/**
 * The comments of a document as the worker keeps them. Formats keep what they need to write a comment back as it was
 * read (`orig`) and mark what changed.
 */
export class CommentStore<Orig = unknown> {
  readonly map = new Map<string, DocComment>()
  /** what each comment was read from (formats write untouched comments back from it) */
  readonly orig = new Map<string, Orig>()
  /** comments that changed since the document was opened */
  readonly touched = new Set<string>()
  /** set once anything changed */
  dirty = false
  /** every change (the engine tells the views) */
  onChange?: (id: string, c: DocComment | null) => void

  list(): DocComment[] {
    return [...this.map.values()]
  }

  get(id: string): DocComment | undefined {
    return this.map.get(id)
  }

  /** `c` as a view is told it: with what is not kept but follows from the document as it is now */
  said(c: DocComment): DocComment {
    return c
  }

  /** sets (null: deletes) comment `id`; returns what it was */
  set(id: string, c: DocComment | null): DocComment | null {
    const prev = this.map.get(id) ?? null
    if (c) this.map.set(id, c)
    else this.map.delete(id)
    this.touched.add(id)
    this.dirty = true
    this.onChange?.(id, c)
    return prev
  }

  /** the id comment `id` is kept under: the one the file gives it back with (a format that writes another makes it here) */
  key(id: string): string {
    return id
  }

  /**
   * `c` as the file gives it back once saved and read again (a time to the second, a place on the grid the file
   * counts in, the author as the file can name one…): what the store keeps. A copy that opens a saved file then holds
   * what a copy that was there holds, and their fingerprints agree.
   */
  protected canon(c: DocComment): DocComment {
    return c
  }

  /**
   * Sets (null: deletes) comment `id` as someone asks for it (an editor, a collaborator): kept as the file would give
   * it back (`key`, `canon`), within what the format allows (`place`). Returns what it was.
   */
  put(id: string, c: DocComment | null, kept?: boolean): DocComment | null {
    const k = this.key(id)
    const was = this.map.get(k) ?? null
    if (this.whole) {
      if (!c && !was) return null
      if (c?.parent) {
        const under = this.threaded(c, (i) => this.map.get(i))
        if (!under) return was
        c = under
      }
    }
    if (kept && c) {
      c = keptText(c, this.map.get(k))
      if (!c) return null
    }
    const next = c ? this.place(this.canon({ ...c, id: k })) : null
    // (what the format has no place for: nothing changes)
    if (next === undefined) return was
    const prev = this.set(k, next)
    if (this.whole && !c && !was!.parent) for (const r of [...this.map.values()]) if (r.parent === k) this.set(r.id, null)
    return prev
  }

  /**
   * Whether a thread is kept whole: deleted, its replies go with it, and a reply to a thread that is not there is not
   * kept. So is it for a format whose copies do not all open the same file (see `ranked`): a file has no place for a
   * reply without its thread, so the copies that were there would hold what one that joined since, from the document
   * as it was saved then, does not, and would show it the day the thread is set again.
   */
  protected whole = false

  /**
   * Reply `c` under its thread, among the comments `at` knows: one that answers a comment which became a reply itself
   * (two threads started on one cell) goes to the thread that one answers. Null: there is no thread for it.
   */
  threaded(c: DocComment, at: (id: string) => DocComment | null | undefined): DocComment | null {
    const id = this.key(c.parent!)
    const parent = at(id)
    if (!parent || id === this.key(c.id)) return null
    if (!parent.parent) return c
    const root = at(parent.parent)
    // (nor for the thread itself, set as a reply to one of its own)
    return root && !root.parent && parent.parent !== this.key(c.id) ? { ...c, parent: parent.parent } : null
  }

  /** `c` where the format has a place for it (itself; another comment made of it; undefined: nowhere) */
  protected place(c: DocComment): DocComment | undefined {
    return c
  }

  /** whether `c` is the comment as read (not changed since) */
  pristine(id: string): boolean {
    return !this.touched.has(id) && this.orig.has(id)
  }

  /** the place of each comment read in the file's order (`orig` is filled once, as the file is read) */
  private ranks?: Map<string, number>

  /**
   * Whether the comments read from the file come first, in its order (`threads`). A format whose copies do not all
   * open the same file (XLSX, PPTX: a copy that joins a room opens a snapshot of it, where the comments made since the
   * upload are comments of the file) says no: what is "of the file" differs between them, and the order is that of
   * the comments themselves, by time then id.
   */
  protected ranked = true

  /**
   * The thread roots, and the replies of each root that is there, in one order whatever the order of the edits that
   * made them (see `threadsOf`): what a format writes from it is the same on every replica.
   */
  threads(): CommentThread[] {
    if (!this.ranked) return threadsOf(this.map.values(), () => 0)
    if (this.ranks?.size !== this.orig.size) this.ranks = new Map([...this.orig.keys()].map((k, i) => [k, i]))
    const ranks = this.ranks
    return threadsOf(this.map.values(), (id) => ranks.get(id) ?? Infinity)
  }
}

/** whether `v` is an `xsd:dateTime`: what a part may hold as the time of a comment */
export function isDateTime(v: string): boolean {
  const m = /^(\d{4})-(\d\d)-(\d\d)T\d\d:\d\d:\d\d(\.\d+)?(Z|[+-]\d\d:\d\d)?$/.exec(v)
  // (`Date.parse` takes a day its month does not have, as one of the month after; the calendar repeats every 400 years)
  return !!m && !Number.isNaN(Date.parse(v)) && Number(m[3]) <= new Date(Date.UTC(2000 + (Number(m[1]) % 400), Number(m[2]), 0)).getUTCDate()
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/**
 * `v` as an `xsd:dateTime`: completed where it says a date and less than one has to (no seconds, no time of day), ''
 * where it says none. Besides that form, the one of mail and HTTP headers (`Sat, 07 Nov 2026 09:05:00 GMT`), with its
 * zone: every copy of a room reads the same time.
 */
export function asDateTime(v: string): string {
  if (isDateTime(v)) return v
  const zone = (z: string | undefined) => (!z ? '' : /^(z|gmt|utc)$/i.test(z) ? 'Z' : `${z.slice(0, 3)}:${z.slice(3).replace(':', '') || '00'}`)
  const iso = /^\s*(\d{4}-\d\d-\d\d)(?:[T ](\d\d:\d\d)(:\d\d(?:\.\d+)?)?)?\s*(Z|[+-]\d\d(?::?\d\d)?)?\s*$/i.exec(v)
  const mail = iso ? null : /^\s*(?:[a-z]{3},\s*)?(\d{1,2}) ([a-z]{3}) (\d{4}) (\d\d:\d\d)(:\d\d)? (GMT|UTC|Z|[+-]\d\d:?\d\d)\s*$/i.exec(v)
  let out = ''
  if (iso) out = `${iso[1]}T${iso[2] ?? '00:00'}${iso[3] ?? ':00'}${zone(iso[4])}`
  else if (mail) {
    const month = String(MONTHS.indexOf(mail[2].toLowerCase()) + 1).padStart(2, '0')
    out = `${mail[3]}-${month}-${mail[1].padStart(2, '0')}T${mail[4]}${mail[5] ?? ':00'}${zone(mail[6])}`
  }
  return isDateTime(out) ? out : ''
}

/** whether an ISO time says its zone */
export const hasZone = (iso: string) => /(?:Z|[+-]\d\d:\d\d)$/.test(iso)

/** the time of day `zone` minutes ahead of UTC at the moment `t`, as Word writes it: with a `Z` that is not meant */
export const wallTime = (t: number, zone: number) => isoOf(Math.floor(t / 1000) * 1000 + zone * 60_000)

/**
 * The time of a comment or a tracked change of a DOCX file, from its `w:date` and the attribute beside it that is in
 * UTC (`w16cex:dateUtc`, `w16du:dateUtc`; older files have none). Word writes the time of its user's clock in `w:date`
 * and puts a `Z` after it, which it does not mean ([MS-OI29500] 2.1.313): without the other attribute all that is known
 * is what that clock said, and the time is given without a zone. '' for none.
 */
export function momentOf(date: string | undefined, utc: string | undefined): string {
  const u = asDateTime(utc ?? '')
  const t = u ? (hasZone(u) ? u : `${u}Z`) : asDateTime(date ?? '').replace(/Z$/, '')
  return hasZone(t) && !t.endsWith('Z') ? isoOf(Date.parse(t)) : t
}

/** a time as people read it: in their zone; one that names none as it stands; undefined for what is no time */
export function timeText(iso: string, locale: string | undefined): string | undefined {
  const zoned = hasZone(iso)
  // (not by way of local time, which may skip that hour)
  const d = new Date(zoned ? iso : `${iso}Z`)
  return Number.isNaN(d.getTime()) ? undefined : d.toLocaleString(locale, zoned ? undefined : { timeZone: 'UTC' })
}
