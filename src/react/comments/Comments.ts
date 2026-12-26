/**
 * Comments in the viewer: the threads the worker keeps, the panel state (open, active thread, a new thread being
 * written) and the actions. Views publish where comments go (`CommentHost`): the selection (DOCX), the active cell
 * (XLSX), the selected shape (PPTX), and where each thread is.
 */
import { createContext, useContext, useSyncExternalStore } from 'react'
import { initialsOf, nowIso, newCommentId, threadsOf, type CommentAnchor, type CommentThread, type CommentUser, type DocComment } from '../../core/comments'
import type { DocKind } from '../../core/opc'
import type { DocumentClient } from '../../core/worker/client'
import { en, type Strings } from '../strings/en'

export interface CommentOptions {
  /** who writes the comments made here (default: the collaboration user, else "Me") */
  user?: CommentUser
  /** who can be @mentioned: a list, or a function of what was typed after "@" */
  mentions?: CommentUser[] | ((query: string) => CommentUser[] | Promise<CommentUser[]>)
  /** whether comments can be added, answered and resolved here (default: while editing) */
  canComment?: boolean
  /** each comment change made here (not those of collaborators): notify the people mentioned, log activity… */
  onEvent?: (e: CommentEvent) => void
  /** open the comments panel when the document opens */
  open?: boolean
  /** a thread (or a comment of it) to show when the document opens: the panel opens on it and the document scrolls to it */
  focus?: string
}

export type CommentAction = 'add' | 'reply' | 'edit' | 'delete' | 'resolve' | 'reopen'

export interface CommentEvent {
  type: CommentAction
  /** the comment added / changed / deleted (the thread's root for resolve / reopen) */
  comment: DocComment
  /** the root of its thread */
  thread: DocComment
  /** people mentioned by this change: all of a new comment's, the ones an edit added */
  mentioned: CommentUser[]
  /** the people who wrote the thread's other comments (once each, not the one who made this change) */
  participants: CommentUser[]
  /** what the thread points at: the commented text (DOCX), "Sheet1!B3" (XLSX), "Slide 3" (PPTX) */
  quote: string
}

/** where a thread being written would go */
export interface PendingComment {
  quote: string
  /** XLSX / PPTX: the thread's anchor */
  at?: CommentAnchor
  /** view-specific: the range to mark (DOCX), which sheet it is (XLSX) */
  range?: unknown
  /** the place already has a thread (XLSX cell): commenting answers it */
  existing?: string
}

/** what was typed into a comment box and not posted: kept here, so that it outlives the box */
export interface Unsent {
  text: string
  mentions: CommentUser[]
  /** not 0: the box is to take the keyboard (a new number each time it is asked to) */
  focus: number
}

/** a new thread being written */
export interface NewDraft extends PendingComment, Unsent {
  /** tells its box from that of another draft */
  key: number
  /** its place is no longer certain: it cannot be posted until the writer gives it one again (`start`) */
  unplaced?: boolean
  /** what the view recognises its place by, taken with the place (DOCX: its paragraphs as they read then) */
  kept?: unknown
  /** put away: parked, the panel closed, or no box offered for it (comments cannot be written) */
  away?: boolean
}

export interface PlacedThread extends CommentThread {
  quote: string
}

/** what a view tells the comments panel */
export interface CommentHost {
  kind: DocKind
  /** where a new thread would go now; null when there is nothing to comment on */
  pending(): PendingComment | null
  /** puts a new thread in place (DOCX marks its text); false when it can't */
  attach?(id: string, p: PendingComment): boolean | Promise<boolean>
  /** what to recognise a draft's place by once it is put away, asked as the place is taken (DOCX: its paragraphs) */
  keep?(p: PendingComment): unknown
  /** where the places of the threads being written are after a change of the document; null for one that is gone */
  locate?(drafts: NewDraft[]): (PendingComment | null)[]
  /** the threads that have a place in the document, in document order */
  placed(threads: CommentThread[]): PlacedThread[]
  /** shows thread `id`'s place */
  reveal(id: string): void
  /** what to do to comment, when `pending()` finds nothing */
  hint: () => string
}

export interface CommentsState {
  rev: number
  open: boolean
  /** thread shown as the current one (its place highlighted) */
  active: string | null
  /** the new thread being written, in the box that is open */
  draft: NewDraft | null
  /** new threads typed and left for another one: kept until opened again, posted or cancelled */
  parked: NewDraft[]
  showResolved: boolean
  /** message about the last action that failed, or why a thread can't be started */
  notice: string | null
}

export class CommentsCtl {
  readonly list = new Map<string, DocComment>()
  state: CommentsState = { rev: 0, open: false, active: null, draft: null, parked: [], showResolved: false, notice: null }
  host: CommentHost | null = null
  opts: CommentOptions = {}
  me: CommentUser = { name: 'Me' }
  /** texts of the notices */
  private texts: Strings = en
  get t(): Strings { return this.texts }
  set t(value: Strings) {
    if (value === this.texts) return
    this.texts = value
    // Quotes may contain translated locations; keep the host (and its navigation sequence) intact.
    this.placedCache = null
  }
  private mayComment = false
  get canComment() { return this.mayComment }
  set canComment(value: boolean) {
    if (value === this.mayComment) return
    this.mayComment = value
    this.tend()
  }
  /** told after each comment this user wrote, edited, resolved or deleted: the file is unsaved */
  onWrite: (() => void) | null = null
  loaded = false
  private subs = new Set<() => void>()
  private offs: (() => void)[] = []
  private touchTimer?: ReturnType<typeof setTimeout>
  private placedCache: { rev: number; host: CommentHost | null; out: PlacedThread[] } | null = null

  /** unsent replies (`reply:<thread>`) and changes to posted comments (`edit:<comment>`) */
  private unsent = new Map<string, Unsent>()
  /** numbers the drafts and the requests for the keyboard */
  private seq = 0

  constructor(readonly client: DocumentClient) {}

  /**
   * Starts listening to the document's comments (and reads them, the first time). Done by an effect, undone by
   * `dispose` and done again: React runs an effect twice in development, and a controller that listened from its
   * constructor and was disposed by the first cleanup heard of no comment of a collaborator afterwards.
   */
  attach() {
    if (this.offs.length) return
    const client = this.client
    this.offs.push(
      client.on('comment', ({ id, c }) => {
        if (c) this.list.set(id, c)
        else this.list.delete(id)
        if (!c && this.state.active === id) this.set({ active: null })
        else this.set({})
      }),
    )
    client
      .call('comments.list')
      .then((all) => {
        for (const c of all) if (!this.list.has(c.id)) this.list.set(c.id, c)
        this.loaded = true
        this.set({})
      })
      .catch((e: Error) => console.warn('[office-engine] comments not loaded:', e.message))
  }

  /** stops listening (the views that subscribed unsubscribe themselves) */
  dispose() {
    this.offs.forEach((f) => f())
    this.offs = []
    clearTimeout(this.touchTimer)
    this.touchTimer = undefined
  }

  // ---------------------------------------------------------------- store

  subscribe = (fn: () => void) => {
    this.subs.add(fn)
    return () => {
      this.subs.delete(fn)
    }
  }

  snapshot = () => this.state

  private set(p: Partial<CommentsState>) {
    this.state = { ...this.state, ...p, rev: this.state.rev + 1 }
    this.tend()
    for (const fn of this.subs) fn()
  }

  /** the document changed: places and quotes are looked up again (soon, not on every keystroke) */
  touch() {
    if (this.touchTimer) return
    this.touchTimer = setTimeout(() => {
      this.touchTimer = undefined
      this.set({})
    }, 250)
  }

  setHost(h: CommentHost | null) {
    this.host = h
    this.set({})
  }

  // ---------------------------------------------------------------- reading

  /** the threads with a place in the document, in document order (resolved ones too) */
  threads(): PlacedThread[] {
    const c = this.placedCache
    if (c && c.rev === this.state.rev && c.host === this.host) return c.out
    const out = this.host ? this.host.placed(threadsOf(this.list.values())) : []
    this.placedCache = { rev: this.state.rev, host: this.host, out }
    return out
  }

  /** threads shown in the document (not resolved) */
  visible(): PlacedThread[] {
    return this.threads().filter((t) => !t.root.done)
  }

  isMine(c: DocComment): boolean {
    return this.me.id ? c.author.id === this.me.id : !c.author.id && c.author.name === this.me.name
  }

  // ---------------------------------------------------------------- panel

  toggle(open = !this.state.open) {
    // what was typed stays for when the panel is opened again; an empty box does not
    this.set(open ? { open } : { open, draft: written(this.state.draft), notice: null })
  }

  /** makes thread `id` the current one; `reveal`: scroll the document to it */
  select(id: string | null, reveal = true) {
    if (id && !this.state.open) this.set({ open: true, active: id, notice: null })
    else if (id !== this.state.active) this.set({ active: id, notice: null })
    if (id && reveal) this.host?.reveal(id)
  }

  /** starts a new thread on the selection (or at `at`); false (with a notice) when there is nothing to comment on */
  start(at?: PendingComment): boolean {
    if (!this.canComment || !this.host) return false
    const place = at ?? this.host.pending()
    if (!place) {
      this.set({ open: true, draft: written(this.state.draft), notice: this.host.hint() })
      return false
    }
    if (place.existing) {
      // what is typed next is the answer: the thread's reply box takes the keyboard (not the cell)
      this.replyBox(place.existing).focus = ++this.seq
      this.select(place.existing)
      this.set(this.list.get(place.existing)?.done ? { showResolved: true } : {})
      return true
    }
    // a draft already on this place is taken up again, so that a place never has two
    const kept = this.drafts().find((d) => !d.unplaced && samePlace(d, place))
    // an unplaced draft in the open box is given this place, with what is typed in it
    const moved = this.state.draft?.unplaced ? this.state.draft : null
    const draft = kept ?? moved
    const next: NewDraft = draft ? Object.assign(draft, place, { unplaced: false }) : { ...place, key: ++this.seq, text: '', mentions: [], focus: 0 }
    next.kept = this.host.keep?.(next)
    this.open(next)
    return true
  }

  /** opens a draft that was left for another one */
  resume(key: number) {
    const d = this.state.parked.find((x) => x.key === key)
    if (d) this.open(d)
  }

  /**
   * The document changed: the drafts' places are asked again. One that is gone at this moment stays so: what comes
   * later under the same name (a new slide in the deleted one's part, the same words typed again) is not taken for it.
   * The views call this with every change.
   */
  changed() {
    if (this.ask(this.drafts())) this.set({})
  }

  /** asks the view where the places of `drafts` are; true when a card has something else to show */
  private ask(drafts: NewDraft[]): boolean {
    const asked = drafts.filter((d) => !d.unplaced)
    if (!asked.length || !this.host?.locate) return false
    let told = false
    this.host.locate(asked).forEach((now, i) => {
      const d = asked[i]
      if (!now) d.unplaced = told = true
      else {
        told ||= now.quote !== d.quote
        Object.assign(d, now)
      }
    })
    return told
  }

  /** notes which drafts are put away; one that has just been is checked there and then */
  private tend() {
    this.ask(
      this.drafts().filter((d) => {
        const was = d.away
        d.away = !this.state.open || !this.canComment || this.state.parked.includes(d)
        return d.away && !was
      }),
    )
  }

  private drafts(): NewDraft[] {
    return this.state.draft ? [this.state.draft, ...this.state.parked] : this.state.parked
  }

  /** makes `draft` the open one; another that has text is parked, never dropped */
  private open(draft: NewDraft) {
    draft.focus = ++this.seq
    const parked = this.drafts().filter((d) => d !== draft && written(d))
    this.set({ open: true, draft, parked, active: null, notice: null })
  }

  cancelDraft() {
    if (this.state.draft) this.set({ draft: null })
  }

  // ---------------------------------------------------------------- unsent replies and edits

  private box(key: string, make: () => Unsent): Unsent {
    let u = this.unsent.get(key)
    if (!u) this.unsent.set(key, (u = make()))
    return u
  }

  /** what is being typed as an answer to thread `root` */
  replyBox(root: string): Unsent {
    return this.box(`reply:${root}`, () => ({ text: '', mentions: [], focus: 0 }))
  }

  /** the change being made to comment `id`, if one is */
  editBox(id: string): Unsent | undefined {
    return this.unsent.get(`edit:${id}`)
  }

  startEdit(c: DocComment) {
    this.box(`edit:${c.id}`, () => ({ text: c.text, mentions: c.mentions ?? [], focus: 0 })).focus = ++this.seq
    this.set({})
  }

  cancelEdit(id: string) {
    if (this.unsent.delete(`edit:${id}`)) this.set({})
  }

  /** whether thread `t` holds unsent text anywhere: a reply, or a change to one of its comments */
  holdsUnsent(t: CommentThread): boolean {
    if (this.unsent.get(`reply:${t.root.id}`)?.text.trim()) return true
    return [t.root, ...t.replies].some((c) => this.edited(c))
  }

  private edited(c: DocComment): boolean {
    const u = this.editBox(c.id)
    return !!u && u.text !== c.text
  }

  /** whether thread `t` holds unsent text that its card, when it is not the current one, does not show */
  hasUnsent(t: CommentThread): boolean {
    if (this.unsent.get(`reply:${t.root.id}`)?.text.trim()) return true
    // (of more than two replies such a card shows the last one only)
    const hidden = t.replies.length > 2 ? t.replies.slice(0, -1) : []
    return hidden.some((r) => this.edited(r))
  }

  dismiss() {
    if (this.state.notice) this.set({ notice: null })
  }

  setShowResolved(on: boolean) {
    this.set({ showResolved: on })
  }

  // ---------------------------------------------------------------- actions

  private author(): CommentUser {
    const u = this.me
    return { name: u.name, ...(u.id ? { id: u.id } : {}), initials: u.initials ?? initialsOf(u.name) }
  }

  private async write(id: string, c: DocComment | null): Promise<boolean> {
    try {
      await this.client.call('comments.set', id, c)
      this.onWrite?.()
      return true
    } catch (e) {
      this.set({ notice: this.t.comments.saveFailed((e as Error).message) })
      return false
    }
  }

  private quoteOf(rootId: string): string {
    return this.threads().find((t) => t.root.id === rootId)?.quote ?? ''
  }

  /** authors of the comments of thread `root` other than `except` and this user, once each */
  private participants(root: string, except: string): CommentUser[] {
    const out = new Map<string, CommentUser>()
    for (const c of this.list.values()) {
      if (c.id === except || (c.id !== root && c.parent !== root) || this.isMine(c)) continue
      const k = c.author.id ?? c.author.name
      if (!out.has(k)) out.set(k, c.author)
    }
    return [...out.values()]
  }

  private emit(type: CommentAction, comment: DocComment, mentioned: CommentUser[] = []) {
    const thread = comment.parent ? (this.list.get(comment.parent) ?? comment) : comment
    try {
      this.opts.onEvent?.({ type, comment, thread, mentioned, participants: this.participants(thread.id, comment.id), quote: this.quoteOf(thread.id) })
    } catch (e) {
      console.error('[office-engine] comment event handler failed', e)
    }
  }

  /** posts the thread being written */
  async post(text: string, mentions: CommentUser[]): Promise<boolean> {
    const draft = this.state.draft
    const host = this.host
    if (!this.canComment || !draft || !host || !text.trim()) return false
    if (draft.unplaced) {
      this.set({ notice: this.t.comments.unplaced })
      return false
    }
    const id = newCommentId(host.kind)
    const c: DocComment = { id, author: this.author(), time: nowIso(), text: text.trim(), ...(mentions.length ? { mentions } : {}), ...(draft.at ? { at: draft.at } : {}) }
    if (!(await this.write(id, c))) return false
    // (the document may have changed while the comment was being written)
    if (draft.unplaced || (host.attach && !(await host.attach(id, draft)))) {
      await this.write(id, null)
      draft.unplaced = true
      // the draft stays, to be placed again (its box says how)
      this.set({ notice: this.t.comments.textGone })
      return false
    }
    // another thread may have been started meanwhile: it stays
    const parked = this.state.parked.filter((d) => d !== draft)
    this.set(this.state.draft === draft ? { draft: null, parked, active: id } : { parked })
    this.emit('add', c, mentions)
    return true
  }

  async reply(rootId: string, text: string, mentions: CommentUser[]): Promise<boolean> {
    const root = this.list.get(rootId)
    if (!this.canComment || !root || !text.trim()) return false
    const id = newCommentId(this.host?.kind ?? 'docx')
    const c: DocComment = { id, parent: rootId, author: this.author(), time: nowIso(), text: text.trim(), ...(mentions.length ? { mentions } : {}) }
    // answering a resolved thread opens it again, as in Word
    if (root.done && !(await this.write(rootId, { ...root, done: undefined }))) return false
    if (!(await this.write(id, c))) return false
    this.unsent.delete(`reply:${rootId}`)
    this.set({})
    this.emit('reply', c, mentions)
    return true
  }

  async edit(id: string, text: string, mentions: CommentUser[]): Promise<boolean> {
    const c = this.list.get(id)
    if (!this.canComment || !c || !text.trim()) return false
    const next: DocComment = { ...c, text: text.trim() }
    if (mentions.length) next.mentions = mentions
    else delete next.mentions
    if (!(await this.write(id, next))) return false
    this.cancelEdit(id)
    const had = new Set((c.mentions ?? []).map((m) => m.id ?? m.name))
    this.emit('edit', next, mentions.filter((m) => !had.has(m.id ?? m.name)))
    return true
  }

  /** deletes a comment; deleting a thread's root deletes the thread */
  async remove(id: string): Promise<boolean> {
    const c = this.list.get(id)
    if (!c) return false
    // the event needs the thread as it was
    const quote = this.quoteOf(c.parent ?? id)
    if (!(await this.write(id, null))) return false
    try {
      this.opts.onEvent?.({ type: 'delete', comment: c, thread: c.parent ? (this.list.get(c.parent) ?? c) : c, mentioned: [], participants: this.participants(c.parent ?? id, id), quote })
    } catch (e) {
      console.error('[office-engine] comment event handler failed', e)
    }
    return true
  }

  async resolve(id: string, done: boolean): Promise<boolean> {
    const c = this.list.get(id)
    if (!c || c.parent || !!c.done === done) return false
    const next: DocComment = { ...c }
    if (done) next.done = true
    else delete next.done
    if (!(await this.write(id, next))) return false
    if (done && this.state.active === id && !this.state.showResolved) this.set({ active: null })
    this.emit(done ? 'resolve' : 'reopen', next)
    return true
  }

  /** people matching what was typed after "@" */
  async people(query: string): Promise<CommentUser[]> {
    const m = this.opts.mentions
    if (!m) return []
    const q = query.trim().toLowerCase()
    const all = typeof m === 'function' ? await m(query) : m.filter((u) => !q || u.name.toLowerCase().includes(q) || (u.id ?? '').toLowerCase().includes(q))
    return all.slice(0, 8)
  }
}

/** `d` if something is typed in it, else null */
const written = (d: NewDraft | null) => (d?.text.trim() ? d : null)

/** whether two places are the same: the same words (DOCX), the same cell or point of a slide */
function samePlace(a: PendingComment, b: PendingComment): boolean {
  const key = (p: PendingComment) => {
    // (XLSX: the sheet's id; DOCX: the range's two ends)
    const r = p.range as { a?: unknown; f?: unknown } | string | undefined
    return JSON.stringify([p.at, typeof r === 'object' ? [r.a, r.f] : r])
  }
  return key(a) === key(b)
}

export const CommentsContext = createContext<CommentsCtl | null>(null)

export const useCommentsCtl = () => useContext(CommentsContext)

const NONE: CommentsState = { rev: 0, open: false, active: null, draft: null, parked: [], showResolved: false, notice: null }
const noop = () => () => {}

/** the comments state, re-rendering on every change */
export function useCommentsState(ctl: CommentsCtl | null): CommentsState {
  return useSyncExternalStore(ctl?.subscribe ?? noop, ctl ? ctl.snapshot : () => NONE, ctl ? ctl.snapshot : () => NONE)
}

/** CSS that highlights the threads' places: `[data-cm~="id"]` inside `scope` */
export function markCss(scope: string, ids: string[], active: string | null): string {
  const sel = (id: string) => `${scope} [data-cm~="${id.replace(/["\\]/g, '')}"]`
  let css = ''
  if (ids.length) css += `${ids.map(sel).join(',')}{background-image:linear-gradient(var(--de-cm-bg),var(--de-cm-bg))!important;cursor:pointer}`
  if (active && ids.includes(active)) css += `${sel(active)}{background-image:linear-gradient(var(--de-cm-on),var(--de-cm-on))!important;box-shadow:0 2px 0 var(--de-cm-line)}`
  return css
}
