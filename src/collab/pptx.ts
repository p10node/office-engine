/**
 * PPTX collaboration (main thread). Text and shape edits are applied optimistically (last writer
 * wins per shape); slide list changes wait for the hub's order. Undo / redo restore the slide
 * touched by the local user's own operation.
 */
import type { PresentationMeta, ShapeOp, SlideOp } from '../core/pptx/types'
import type { DocumentClient } from '../core/worker/client'
import type { CallsOf, Methods } from '../core/worker/protocol'
import { getHost, onLocal } from './hosts'
import { conflictsP, newShapeId, transformP, type POp, type PSlideOp } from './pptx-ops'
import type { PptxCollabResult } from './pptx-worker'
import type { Adapter, ApplyResult } from './session'
import { applyComment, revertComment, type CommentOp } from './comments'
import { TOO_LARGE } from './protocol'

/** the bytes a paste may bring in a room whose hub takes no parts: as base64 they are under the 16 MB a message may have on the collab server */
const MAX_SHARED_PASTE = 11 * 1024 * 1024

/** key of a text target: slide path + shape id, plus row,col for a table cell */
const textKey = (slide: string, sid: number, cell?: [number, number]) => (cell ? `${slide}\n${sid}\n${cell[0]},${cell[1]}` : `${slide}\n${sid}`)

/** what each call of this format is to a room, `op`: the session takes it. A method without an entry does not compile (see `DOCX_CALLS`) */
const CALLS: Record<CallsOf<'pptx'>, 'read' | 'op'> = {
  'pptx.slide': 'read',
  'pptx.titles': 'read',
  'pptx.copy': 'read',
  'pptx.layouts': 'read',
  'pptx.setText': 'op',
  'pptx.shapes': 'op',
  'pptx.slides': 'op',
  'pptx.image': 'op',
  'pptx.undo': 'op',
  'pptx.history': 'op',
  'pptx.entered': 'op',
  'pptx.stamp': 'op',
  'pptx.forget': 'op',
  'pptx.svg': 'read',
}
const CAPTURED = new Set<keyof Methods>([...(Object.keys(CALLS) as CallsOf<'pptx'>[]).filter((m) => CALLS[m] === 'op')])

export interface PptxPresence {
  k: 'pptx'
  /** slide part path */
  slide: string
  /** selected element id */
  top?: number
}

/** what PptxView publishes about the local selection */
export interface PptxLocalSel {
  slide: number
  top?: number
}

/** PptxView registers this so remote slide-list changes can close its text editing first */
export interface PptxHost {
  endEditing(): void
  /** writes the text being typed (with the slide indexes as they are now); the text stays in editing */
  flushText?(): Promise<void>
}

export class PptxCollab implements Adapter<POp> {
  submit?: (op: POp) => Promise<unknown>
  submitAll?: (ops: POp[], check?: () => Promise<boolean>) => Promise<unknown[] | null>
  /** whether the hub takes a large operation in parts: it is measured by the session then */
  parts?: () => boolean
  /** whether whoever is here may (still) edit */
  editable?: () => boolean
  nextId?: () => string
  onPresence?: (p: PptxPresence) => void
  private undoStack: string[] = []
  private redoStack: string[] = []
  /** what was written of the text being edited, since it was entered or a step set apart: the ids, and which text */
  private since: string[] = []
  private text = ''
  /** when others last wrote a text (slide + shape), or took something back on a slide: by a counter of their writes */
  private others = new Map<string, number>()
  private clock = 0
  /** what the views are still to be told (`note`, `taskDone`): slides by their part, as their numbers can change */
  private news?: { meta?: PptxCollabResult; slides: Map<string, PptxCollabResult> }
  /**
   * The slide list as it is now, where `client.info.pptx` does not say it yet. That one is what the views and their
   * commands number slides by, so it changes when they are told: a number given in between still names its slide.
   */
  private list?: PresentationMeta
  /**
   * The steps of typing that was all undone again (see `pptx.forget`), by id: Undo passes them over. `kept`: someone
   * else wrote that text meanwhile, so that what was typed over is only brought back by them.
   */
  private undone = new Map<string, { text: string; stamp: number; kept?: boolean }>()
  /** counts what was done here: a step left out goes on to the one before it only when nothing was done meanwhile */
  private done = 0
  /**
   * What was typed here in a shape that is gone by another's deletion, as it was asked for, by the id of the operation:
   * it did nothing in any copy (see `typeAgain`). `back`: the shape is on its slide again
   */
  private lost = new Map<string, { op: Extract<POp, { t: 'text' }>; back?: boolean }>()
  /** this client's image relationships (slide path + id: an id names a relationship of one slide) → image key and part */
  private ridKey = new Map<string, { key: string; media?: string }>()
  private offLocal: () => void

  constructor(private client: DocumentClient) {
    this.offLocal = onLocal(client, (d) => {
      const s = d as PptxLocalSel
      const slide = this.path(s.slide)
      if (slide) this.onPresence?.({ k: 'pptx', slide, top: s.top })
    })
  }

  dispose() {
    this.offLocal()
  }

  private get meta() {
    return this.client.info.pptx as PresentationMeta
  }

  private get slides() {
    return (this.list ?? this.meta).slides
  }

  private show() {
    if (this.list) Object.assign(this.meta, this.list)
    this.list = undefined
  }

  /** the part of the slide the views call number `i` */
  private path(i: number): string {
    return this.meta.slides[i]?.path ?? ''
  }

  private id() {
    return this.nextId!()
  }

  captures(method: keyof Methods): boolean {
    return method === 'comments.set' || CAPTURED.has(method)
  }

  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined {
    if (!this.submit) return undefined
    const a = args as never[]
    switch (method) {
      case 'comments.set':
        return this.submit({ t: 'comment', id: this.id(), cid: a[0], c: a[1] as CommentOp['c'] })
      case 'pptx.setText': {
        if (a[4]) this.since = []
        const id = this.id()
        this.since.push(id)
        this.text = textKey(this.path(a[0]), a[1], a[3])
        return this.local({ t: 'text', id, slide: this.path(a[0]), sid: a[1], paras: a[2], cell: a[3], ...(a[5] ? { size: a[5] } : {}), ...(a[6] ? { base: a[6] } : {}), ...(a[7] ? { back: true as const } : {}) }).then((r) => (r as PptxCollabResult).model)
      }
      case 'pptx.shapes': {
        // a new shape's id is chosen here, once: later edits of it (same burst, before the hub's order is known) name it
        const slide = this.path(a[0])
        // a paste is one operation with all it brings, and one message for a hub that takes no parts: too large for a server, it would end the session
        if (!this.parts?.() && (a[1] as ShapeOp[]).some((o) => o.op === 'paste' && o.clip.parts.reduce((n, p) => n + p.data.length, o.clip.shapes.join('').length) > MAX_SHARED_PASTE)) {
          return Promise.reject(Object.assign(new Error('A paste this large cannot be shared'), { name: 'TooLargeToShare' }))
        }
        const ops = (a[1] as ShapeOp[]).map((o) => {
          const k = o.op === 'insert' && o.rid ? this.ridKey.get(`${slide}\n${o.rid}`) : undefined
          const x = o.op === 'insert' && k ? { ...o, rid: undefined, key: k.key, ...(k.media ? { media: k.media } : {}) } : o
          return x.op === 'insert' || x.op === 'duplicate' || x.op === 'group' || x.op === 'paste' || x.op === 'layout' || x.op === 'delete' ? { ...x, id: newShapeId() } : x
        })
        return this.local({ t: 'shapes', id: this.id(), slide, ops }).then((r) => (r as PptxCollabResult).model)
      }
      case 'pptx.image': {
        const key = `${this.id()}`
        const bytes = new Uint8Array((a[1] as ArrayBuffer).slice(0))
        const slide = this.path(a[0])
        const svg = a[3] ? new Uint8Array((a[3] as ArrayBuffer).slice(0)) : undefined
        return this.submit({ t: 'image', id: key, key, slide, bytes, ext: a[2], ...(svg ? { svg } : {}) }).then((r) => {
          const { rid, media } = r as PptxCollabResult
          if (rid) this.ridKey.set(`${slide}\n${rid}`, { key, media })
          return rid
        })
      }
      case 'pptx.slides':
        // (something new done: what was undone before it is not made again)
        this.done++
        this.redoStack = []
        return this.submit({ t: 'slides', id: this.id(), op: this.pslide(a[0]) }).then((r) => {
          // (its caller goes on knowing the new list)
          this.show()
          return (r as PptxCollabResult | null)?.meta ?? this.meta
        })
      case 'pptx.undo':
        return this.history(a[0] ? this.redoStack : this.undoStack, a[0] ? this.undoStack : this.redoStack, a[0] ? 'next' : 'prev')
      // (in a room the edits to take back are this participant's own, kept here)
      case 'pptx.history':
        return Promise.resolve({ undo: this.undoStack.filter((id) => !this.passed(id)).length, redo: this.redoStack.length })
      case 'pptx.stamp':
        return Promise.resolve(this.clock)
      // the steps behind the text's own; none while another wrote that text, as its own are then not to be passed over
      case 'pptx.entered':
        return Promise.resolve(this.wroteSince(this.text, a[0] ?? 0) ? 0 : this.undoStack.filter((id) => !this.since.includes(id) && !this.passed(id)).length)
      // (the others hold the text as it was entered again: only this participant's steps are passed over, those of
      // this entry, and none when another wrote the text since: what was typed over of theirs is brought back by these)
      case 'pptx.forget': {
        const stamp: number = a[0] ?? 0
        // (one record for all of them: they are passed over together, or none is)
        const entry = { text: this.text, stamp, kept: this.wroteSince(this.text, stamp) }
        for (const id of this.since) this.undone.set(id, entry)
        this.since = []
        return Promise.resolve(null)
      }
    }
    return undefined
  }

  private pslide(o: SlideOp): PSlideOp {
    switch (o.op) {
      case 'add':
        return { op: 'add', after: o.after >= 0 ? this.path(o.after) || null : null, layout: o.layout }
      case 'duplicate':
        return { op: 'duplicate', path: this.path(o.index), ...(o.after === undefined ? {} : { after: o.after >= 0 ? this.path(o.after) || null : null }) }
      case 'delete':
        return { op: 'delete', path: this.path(o.index) }
      case 'move':
        return { op: 'move', path: this.path(o.from), to: o.to }
      case 'hide':
        return { op: 'hide', path: this.path(o.index), hidden: o.hidden }
    }
  }

  private passed(id: string): boolean {
    const u = this.undone.get(id)
    return !!u && !u.kept
  }

  /** whether another wrote the text `text` (slide path, newline, shape id, optional cell) after `stamp`, or took back on its slide */
  private wroteSince(text: string, stamp: number): boolean {
    const parts = text.split('\n')
    const keys = parts.length > 2 ? [text, `${parts[0]}\n${parts[1]}`, parts[0]] : [text, parts[0]]
    return keys.some((k) => (this.others.get(k) ?? 0) > stamp)
  }

  private local(op: POp): Promise<unknown> {
    this.done++
    this.undoStack.push(op.id)
    const redo = this.redoStack
    const cleared: string[] = (this.redoStack = [])
    return this.submit!(op).then((r) => {
      // (only now: one that is refused takes the place of none)
      if (this.undoStack.length > 200) this.undoStack.shift()
      return r
    }, (e: Error) => {
      // (not made: nothing to undo, and what could be redone still can)
      if (e.message === TOO_LARGE) {
        this.undoStack = this.undoStack.filter((id) => id !== op.id)
        this.since = this.since.filter((id) => id !== op.id)
        if (this.redoStack === cleared && !cleared.length) this.redoStack = redo
      }
      throw e
    })
  }

  private async history(from: string[], to: string[], which: 'prev' | 'next'): Promise<unknown> {
    let target = from.pop()
    while (target && from === this.undoStack && this.passed(target)) target = from.pop()
    if (!target) return null
    to.push(target)
    const op: POp = { t: 'revert', id: this.id(), target, which, follows: true }
    const done = this.done
    const pass = () => {
      this.undoStack = this.undoStack.filter((id) => id !== target)
      this.redoStack = this.redoStack.filter((id) => id !== target)
    }
    const r = (await this.submit!(op).catch((e: Error) => {
      // (too large to share, and it stays so: passed by, so that the next undo is of what was done before it)
      if (e.message === TOO_LARGE) pass()
      throw e
    })) as PptxCollabResult
    // (nothing of it is here to take back: the step is left, and the one before it taken)
    if (op.rec === null) {
      pass()
      if (this.done !== done) return null
      return which === 'prev' ? this.history(this.undoStack, this.redoStack, which) : this.history(this.redoStack, this.undoStack, which)
    }
    return r.model && r.slide !== undefined ? { index: r.slide, model: r.model } : null
  }

  // ---------------------------------------------------------------- adapter

  transform(op: POp, prior: POp): POp | null {
    return transformP(op, prior)
  }

  conflicts(pending: POp[], remote: POp[]): boolean {
    return conflictsP(pending, remote)
  }

  pessimistic(op: POp): boolean {
    return op.t === 'slides'
  }

  knows(op: POp): boolean {
    // (a document has operations of the same two names, which say no slide)
    if (op.t === 'text' || op.t === 'image') return 'slide' in op
    return op.t === 'shapes' || op.t === 'slides'
  }

  prepare(ops: POp[]) {
    // slide indexes are about to move: the text being typed is written with the current ones first, also what waits
    // behind an edit on its way. The text stays in editing: the view moves it with its slide (`collab:pptx`).
    if (!ops.some((o) => o.t === 'slides')) return
    const host = getHost<PptxHost>(this.client, 'pptx')
    if (host?.flushText) return host.flushText()
    host?.endEditing()
  }

  async apply(op: POp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    // (a revert that follows structural changes always says what it takes back: one from the room without it is no
    // editor's, and each copy's own record would not be every copy's)
    if (kind !== 'local' && op.t === 'revert' && op.follows && op.rec === undefined) op.rec = null
    if (op.t === 'comment') {
      // a thread on a slide that is gone (a slide's deletion takes its comments): not brought back, the same on every
      // replica whichever of the two it applied first (a reply to a thread that is gone: see `CommentStore.whole`)
      const c = op.c
      if (c?.at && 'slide' in c.at && !this.slides.some((s) => s.path === (c.at as { slide: string }).slide)) return {}
      return applyComment(this.client, op)
    }
    const { res, rec, carried } = await this.client.direct('collab.pptx.apply', op)
    // (one shared as an edit that did nothing, `[]`, was kept when it was made)
    if (kind !== 'remote' && op.t === 'text' && op.xml?.length !== 0) {
      if (rec !== null) this.lost.delete(op.id)
      else if (this.slides.some((s) => s.path === op.slide)) this.lost.set(op.id, { op: { ...op } })
    }
    // What goes to the room is what the operation did here, as content: the paragraphs a text edit wrote (its
    // references mean something in this copy only), what an operation taken back had changed (the others may hold no
    // record of it)
    // An edit that did nothing here (its shape is gone, this copy holds no record of the operation to take back) says
    // so, and does nothing anywhere: applied by the others from what they hold, it would be applied by some of them.
    if (kind === 'local' && op.t === 'text' && !op.xml) {
      op.xml = carried?.xml ?? []
      if (carried?.lines) op.lines = carried.lines
      if (carried?.was) op.was = carried.was
      delete op.paras
      delete op.base
    }
    if (kind === 'local' && op.t === 'revert' && op.rec === undefined) op.rec = carried?.rec ?? null
    if (kind === 'remote') {
      if (op.t === 'text' && op.xml?.length) this.others.set(textKey(op.slide, op.sid, op.cell), ++this.clock)
      if (op.t === 'revert' && op.rec) {
        const rec = op.rec
        if (rec.cells?.length && !rec.shapes.length && !rec.order && !rec.bg && !rec.layout) {
          const tick = ++this.clock
          for (const [key, r, c] of rec.cells) this.others.set(textKey(rec.path, Number(key.split('~')[0]), [r, c]), tick)
        } else this.others.set(rec.path, ++this.clock)
      }
    }
    // (applied again on top of another's: that one was made without knowing of it, so it came while this was on its way)
    const undone = kind === 'replay' ? this.undone.get(op.id) : undefined
    if (undone && this.wroteSince(undone.text, undone.stamp)) undone.kept = true
    if (op.t === 'slides') {
      // (only what was done to a slide that is deleted goes: the rest is still to be taken back)
      if (res.gone) {
        const gone = new Set(res.gone)
        this.undoStack = this.undoStack.filter((id) => !gone.has(id))
        this.redoStack = this.redoStack.filter((id) => !gone.has(id))
      }
      if (res.meta) {
        this.list = res.meta
        // (a slide added later may get the name of one deleted, and shapes with the same ids)
        for (const [id, { op: x }] of this.lost) if (!this.slides.some((s) => s.path === x.slide)) this.lost.delete(id)
        // (what was noted was read before the list changed: its slide number field may say another number now, or its
        // slide be gone. What is put on again after this is noted again)
        this.news?.slides.clear()
      }
    }
    // (a change of the slide list made here too: a box opened while it waited for the room is moved with its slide)
    if (kind !== 'local' || res.meta) this.note(res)
    return { result: res, undo: rec }
  }

  /** the presentation's fingerprint, for the divergence check (see `Adapter.digest`) */
  async digest(): Promise<string | undefined> {
    return (await this.client.direct('collab.digest')) ?? undefined
  }

  async revert(undo: unknown) {
    const cm = revertComment(this.client, undo)
    if (cm) return cm
    if (typeof undo !== 'number') return
    this.note(await this.client.direct('collab.pptx.revert', undo))
  }

  private note(res: PptxCollabResult) {
    const news: NonNullable<typeof this.news> = (this.news ??= { slides: new Map() })
    const path = res.slide === undefined ? undefined : this.slides[res.slide]?.path
    if (res.meta) news.meta = res
    else if (path && res.model) {
      const { els } = res.model
      news.slides.set(path, res)
      for (const x of this.lost.values()) if (x.op.slide === path) x.back = els.some((e) => 'sid' in e && e.sid === x.op.sid)
    }
  }

  /**
   * What was typed in a shape while another deleted it comes back with the shape, as a comment thread on it does: the
   * edits that came to nothing are made again, and the room puts what they changed into the text as it is by now. Not
   * one that was undone meanwhile (it is no step any more).
   */
  private typeAgain(): boolean {
    const back = this.undoStack.flatMap((id) => {
      const x = this.lost.get(id)
      return x?.back ? [x] : []
    })
    if (!back.length || !this.editable?.()) return false
    for (const x of back) x.back = false
    // (asked when it is their turn: a slide may be gone by then, and a new one have its name. The others are asked for anew)
    const still = async () => back.every((x) => this.lost.get(x.op.id) === x)
    void this.submitAll!(back.map((x) => x.op), still).then(
      (all) => (all ? all.forEach((r) => this.note(r as PptxCollabResult)) : back.forEach((x) => (x.back = true))),
      () => {},
    )
    return true
  }

  /** the views are told once, of what a task of the session came to: see `Adapter.taskDone` */
  taskDone() {
    // (they hear of the shape with what was typed in it, when that is done: the next task)
    if (this.typeAgain()) return
    this.show()
    const news = this.news
    if (!news) return
    this.news = undefined
    const slides = [...news.slides].flatMap(([path, res]) => {
      const slide = this.meta.slides.findIndex((s) => s.path === path)
      return slide < 0 ? [] : [{ ...res, slide }]
    })
    const all = [...(news.meta ? [news.meta] : []), ...slides]
    for (const res of all.length ? all : [{}]) this.client.notify('collab:pptx', res)
  }
}
