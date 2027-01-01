/**
 * The footnotes and endnotes of the pages (#158): read from the document, measured once each as the pages are, and drawn
 * where `paginate` put them. They are not part of what is edited: no paragraph of theirs has an address.
 */
import { useId, useRef, useState, type CSSProperties, type ReactNode } from 'react'
import { goneBlock } from '../../core/docx/hidden'
import { numberedNotes, type NoteNumbers } from '../../core/docx/note-numbers'
import { separatorH, unitsBody } from '../../core/docx/notes-room'
import { beside } from '../../core/docx/spacing'
import { listPlaces } from '../../core/docx/structure'
import { noteKey, type Block, type DocxMeta } from '../../core/docx/types'
import { docxFonts, docxPageFonts } from '../../core/fonts'
import type { DocumentClient } from '../../core/worker/client'
import type { DocFonts } from '../common/fonts'
import { useForceUpdate, useIsoLayoutEffect } from '../common/hooks'
import { lineStarts, paraLines, PROBE_CSS, scaleIn, tableLines, unscaled } from './measure'
import { sectionOf, type Lines, type PageFootnotes, type PageNote, type ViewSection } from './paginate'
import { BlockView, ctxIn, frameOf, onGrid, placeOf, spaceAround, type RenderCtx } from './render'
import { layoutTabs } from './tabs'
import type { Notes } from './walk'

type Kind = 'foot' | 'end'

/** a reference to a note in the body, with the mark it shows as the document has it */
interface Cited {
  key: string
  label: string
}

/** a note as measured: where each of its lines and rows begins, from its top (px) */
export interface NoteBox {
  ys: number[]
  units: { b: number; line: number }[]
  heights: number[]
  lines: (Lines | undefined)[]
  body: ReturnType<typeof unitsBody>
}

interface Measured {
  blocks: Block[]
  label: string
  width: number
  grid: LineGrid
  fonts: number
  box: NoteBox
}

/** the line grid of the section that calls a note: its lines are on that one */
type LineGrid = { grid?: number; chars?: number } | undefined
const sameGrid = (a: LineGrid, b: LineGrid) => a?.grid === b?.grid && a?.chars === b?.chars

/** the references to notes in a block, in the order of the text (kept by block: one that changes is another object) */
function citedIn(b: Block, known: WeakMap<Block, Cited[]>, depth = 0): Cited[] {
  let out = known.get(b)
  if (out) return out
  out = []
  if (!goneBlock(b) && depth < 12) {
    if (b.t === 'p') {
      for (const r of b.runs) {
        if (r.t === 'box') for (const x of r.blocks) out.push(...citedIn(x, known, depth + 1))
        else if (r.t === 'ref' && r.note && !r.s.vanish) out.push({ key: noteKey(r.note), label: r.own ?? r.text })
      }
    } else if (b.t === 'tbl') for (const row of b.rows) if (!row.hidden) for (const c of row.cells) for (const x of c.blocks) out.push(...citedIn(x, known, depth + 1))
  }
  known.set(b, out)
  return out
}

const split = (key: string) => [key.slice(0, key.indexOf(':')) as Kind, key.slice(key.indexOf(':') + 1)] as const

const sameMap = <V,>(a: Map<string, V>, b: Map<string, V>) => a.size === b.size && [...a].every(([k, v]) => b.get(k) === v)
const sameNumbers = (a: NoteNumbers | undefined, b: NoteNumbers | undefined) => (a && b ? sameMap(a.labels, b.labels) && a.paged.size === b.paged.size : a === b)

/** the key of a note as the elements have it (`data-note`) */
export const domKey = (key: string) => key.replace(':', '-')

function readBox(el: Element, blocks: Block[], k: number): NoteBox {
  const ys: number[] = []
  const units: NoteBox['units'] = []
  const heights: number[] = []
  const lines: (Lines | undefined)[] = []
  let y = 0
  blocks.forEach((b, i) => {
    const wrap = el.children[i]
    const c = wrap.firstElementChild as HTMLElement | null
    const top = wrap.getBoundingClientRect().top
    const h = unscaled(wrap.getBoundingClientRect().height, k)
    let l: Lines | undefined
    if (c && b.t === 'p' && !c.classList.contains('de-gone')) {
      l = paraLines(c, k)
      if (l.ys.length > 2) {
        const at = lineStarts(c, l.ys, 0, k)
        // lines that cannot be told apart: the paragraph is not cut
        l = at ? { ys: l.ys, at } : { ys: [l.ys[0], l.ys[l.ys.length - 1]] }
      }
    } else if (c && b.t === 'tbl') l = tableLines(c, b, 0, b.rows.length, k)
    const off = c ? unscaled(c.getBoundingClientRect().top - top, k) : 0
    for (let j = 0; h > 0 && j < (l ? l.ys.length - 1 : 1); j++) {
      ys.push(j ? y + off + l!.ys[j] : y)
      units.push({ b: i, line: j })
    }
    heights.push(h)
    lines.push(l)
    y += h
  })
  ys.push(y)
  return { ys, units, heights, lines, body: unitsBody(ys) }
}

export interface PageNotesInput {
  client: DocumentClient
  blocks: Block[]
  version: number
  meta: DocxMeta | null
  secs: ViewSection[]
  /** every block has come */
  done: boolean
  /** every block of the body is measured */
  laidOut: boolean
  fonts: DocFonts
  /** what decides how all text is measured */
  fontKey: string
  /** the numbers of the pages last laid out */
  numbers: { current: NoteNumbers | undefined }
  /** raised when the text of notes changed in the file: all are read again */
  textAt: number
}

export interface NoteMeasure {
  /** what its measure is kept by: the note, and the width where a column has another than its section's first */
  id: string
  key: string
  blocks: Block[]
  label: string
  width: number
  grid: LineGrid
}

export interface NotesState {
  /** for `paginate`; undefined: the document calls no note */
  footnotes?: PageFootnotes
  /** the blocks of the endnotes, which follow the body, and the note of each */
  ends: Block[]
  endOf: Map<Block, string>
  /** another one: the pages are to be cut again */
  version: number
  /** something is still to be read or measured */
  pending: boolean
  queue: NoteMeasure[]
  fontsReady: boolean
  measured: (boxes: NoteBox[], took: number) => void
  /** widths were asked for that are not measured: to be rendered again */
  unmeasured: () => void
  /** a note as it is drawn, with the numbers `nums` of the pages; `width`: that of the column, where it was asked for */
  view(key: string, nums: NoteNumbers | undefined, width?: number): { blocks: Block[]; box: NoteBox; label: string; shift: number; width: number; grid: LineGrid } | undefined
}

export function usePageNotes({ client, blocks, version, meta, secs, done, laidOut, fonts, fontKey, numbers, textAt }: PageNotesInput): NotesState {
  const s = useRef({
    client,
    fontKey,
    known: new WeakMap<Block, Cited[]>(),
    at: -1,
    length: -1,
    /** each note called, with the first block that calls it */
    cited: new Map<string, Cited & { bi: number }>(),
    notes: undefined as Notes | undefined,
    asked: '',
    asking: false,
    textAt,
    /** what was read may be old */
    stale: false,
    boxes: new Map<string, Measured>(),
    labeled: new WeakMap<Block[], Map<string, Block[]>>(),
    batch: 30,
    /** other widths the columns have asked for, by `key|width` */
    wanted: new Map<string, { key: string; width: number }>(),
    /** a width asked for since the last render */
    asks: false,
    /** what the last look at all notes found, and what it was found for */
    last: undefined as { of: unknown[]; queue: NoteMeasure[]; waiting: boolean; missing: string; ends: Block[]; endOf: Map<Block, string> } | undefined,
    numbers: undefined as NoteNumbers | undefined,
    numbered: 0,
  }).current
  const [, rerender] = useForceUpdate()
  const [boxVersion, setBoxVersion] = useState(0)
  if (s.client !== client) Object.assign(s, { client, notes: undefined, asked: '', asking: false, boxes: new Map(), wanted: new Map(), last: undefined })
  if (s.textAt !== textAt) (s.textAt = textAt), (s.stale = true)
  if (s.fontKey !== fontKey) (s.fontKey = fontKey), s.boxes.clear()
  if (s.at !== version || s.length !== blocks.length) {
    s.at = version
    s.length = blocks.length
    const cited: typeof s.cited = new Map()
    blocks.forEach((b, bi) => {
      for (const c of citedIn(b, s.known)) if (!cited.has(c.key)) cited.set(c.key, { ...c, bi })
    })
    // (the same notes called the same way, as after a letter typed: the map that was, and what is known for it)
    const was = [...s.cited.values()]
    let i = 0
    let same = cited.size === was.length
    for (const c of cited.values()) if (same) same = c.key === was[i]!.key && c.label === was[i]!.label && c.bi === was[i++]!.bi
    if (!same) s.cited = cited
  }
  // (the numbers of the pages are worked out anew with each edit, and mostly come out as they were)
  if (s.numbers !== numbers.current) {
    if (!sameNumbers(s.numbers, numbers.current)) s.numbered++
    s.numbers = numbers.current
  }

  // ---- reading: only where the text calls a note, again when it calls one that was not there ----
  const has = (key: string) => {
    const [kind, id] = split(key)
    return s.notes?.[kind].get(id)
  }
  // all notes are gone through only when something of what is found changes: 2000 of them cost every key press else
  const of = [s.cited, s.notes, boxVersion, fonts.gen, secs, s.numbered, s.wanted.size, laidOut]
  const kept = s.last && s.last.of.every((x, i) => x === of[i]) ? s.last : undefined
  let missing = kept?.missing
  if (missing === undefined) {
    const list: string[] = []
    for (const key of s.cited.keys()) if (!has(key)) list.push(key)
    missing = list.join()
  }
  const ask = missing ? `${done}|${missing}` : ''
  // (while the document is still coming, once: what it brings is asked for when it is all there)
  // (and what was read, when the file has another text for it: one asked before that may still be on its way)
  const toAsk = !s.asking && ((!!ask && ask !== s.asked && (!s.notes || done)) || (s.stale && !!s.notes))
  useIsoLayoutEffect(() => {
    if (!toAsk) return
    s.asked = ask
    s.asking = true
    s.stale = false
    void client
      .call('docx.notes', true)
      .then(
        (read) => {
          if (s.client !== client) return
          const had = s.notes
          // (a note that reads as before is the object it was: it is not measured again)
          if (had)
            for (const kind of ['foot', 'end'] as const)
              for (const [id, now] of read[kind]) {
                const was = had[kind].get(id)
                if (was && JSON.stringify(was) === JSON.stringify(now)) read[kind].set(id, was)
              }
          s.notes = read as Notes
        },
        // (the pages show without them)
        (e: Error) => console.warn('[office-engine] notes not read:', e.message),
      )
      .finally(() => {
        s.asking = false
        rerender()
      })
  })

  // ---- measuring: a note once for each width, with the mark it shows ----
  const labeled = (key: string, label: string): Block[] | undefined => {
    const own = has(key)
    if (!own) return undefined
    let by = s.labeled.get(own)
    if (!by) s.labeled.set(own, (by = new Map()))
    let out = by.get(label)
    if (!out) {
      const [kind, id] = split(key)
      const n: NoteNumbers = { labels: new Map([[key, label]]), marked: numbers.current?.marked ?? new Map(), paged: new Map() }
      by.set(label, (out = numberedNotes(new Map([[id, own]]), kind, n).get(id)!))
    }
    return out
  }
  /** the mark a note is measured with: not one that depends on the page it lands on, which would depend on this */
  const measureLabel = (c: Cited) => (numbers.current?.paged.has(c.key) ? c.label : (numbers.current?.labels.get(c.key) ?? c.label))
  let { queue, waiting } = kept ?? { queue: [] as NoteMeasure[], waiting: false }
  /** puts note `c` to be measured in `wide` (none: as its section's first column is), unless it is; false: no more go in this round */
  const measure = (c: Cited & { bi: number }, id: string, wide?: number) => {
    const sec = secs[c.key.startsWith('end:') ? secs.length - 1 : sectionOf(secs, c.bi)]
    const width = wide ?? sec.width
    const label = measureLabel(c)
    const own = labeled(c.key, label)
    if (!own) return true
    const m = s.boxes.get(id)
    if (m && m.blocks === own && m.width === width && sameGrid(m.grid, sec.sx) && m.fonts === fonts.gen) return true
    if (queue.length >= s.batch) return false
    queue.push({ id, key: c.key, blocks: own, label, width, grid: sec.sx })
    return true
  }
  if (!kept) {
    for (const c of s.cited.values()) if ((waiting = !measure(c, c.key))) break
    for (const [id, w] of s.wanted) {
      const c = s.cited.get(w.key)
      if (c && !waiting) waiting = !measure(c, id, w.width)
    }
  }
  const fontsReady = !queue.length || !meta || fonts.ready(docxFonts(queue.flatMap((q) => q.blocks), docxPageFonts(meta)))

  const measured = (boxes: NoteBox[], took: number) => {
    queue.forEach((q, i) => s.boxes.set(q.id, { blocks: q.blocks, label: q.label, width: q.width, grid: q.grid, fonts: fonts.gen, box: boxes[i] }))
    s.batch = took < 16 ? Math.min(s.batch * 2, 500) : took > 60 ? Math.max(10, s.batch >> 1) : s.batch
    setBoxVersion((v) => v + 1)
  }

  const ends: Block[] = kept?.ends ?? []
  const endOf = kept?.endOf ?? new Map<Block, string>()
  for (const c of kept ? [] : s.cited.values()) {
    if (!laidOut || c.key.startsWith('foot:')) continue
    const m = s.boxes.get(c.key)
    // (in their order: one not measured yet holds back those after it)
    if (!m) break
    for (const b of m.blocks) {
      ends.push(b)
      endOf.set(b, c.key)
    }
  }

  s.last = { of, queue, waiting, missing, ends, endOf }

  // (from the first mark on: the notes are measured by what draws the pages with them)
  const footnotes: PageFootnotes | undefined =
    s.cited.size
      ? {
          sep: separatorH(meta?.sz ?? 10),
          body: (key, width) => {
            if (!s.cited.has(key) || !key.startsWith('foot:')) return undefined
            const m = s.boxes.get(key)
            if (!m || width === undefined || width === m.width) return m?.box.body
            const other = s.boxes.get(`${key}|${width}`)
            if (other) return { h: other.box.body.h, take: (from, room, how) => ({ ...other.box.body.take(from, room, how), w: width }) }
            // (until it is measured in the column's width, as it is in the other)
            if (!s.wanted.has(`${key}|${width}`)) s.wanted.set(`${key}|${width}`, { key, width }), (s.asks = true)
            return m.box.body
          },
          ...(ends.length ? { ends: blocks.length } : {}),
        }
      : undefined

  return {
    unmeasured: () => {
      if (s.asks) (s.asks = false), rerender()
    },
    footnotes,
    ends,
    endOf,
    version: boxVersion,
    pending: toAsk || s.asking || s.stale && !!s.notes || queue.length > 0 || waiting,
    queue,
    fontsReady,
    measured,
    view: (key, nums, width) => {
      const m = s.boxes.get(width === undefined ? key : `${key}|${width}`)
      const c = s.cited.get(key)
      if (!m || !c) return undefined
      const label = nums?.labels.get(key) ?? c.label
      const own = labeled(key, label)
      if (!own) return undefined
      // (its text changed and is not measured yet: what was measured is shown until it is, its lines are of that)
      if (labeled(key, m.label) !== m.blocks) return { blocks: m.blocks, box: m.box, label: m.label, shift: 0, width: m.width, grid: m.grid }
      // (the offsets of its lines were read with the mark it was measured with)
      return { blocks: own, box: m.box, label, shift: label.length - m.label.length, width: m.width, grid: m.grid }
    },
  }
}

/** the endnotes' blocks have what was measured of them, where `paginate` and the pages look for it */
export function setEndSizes(state: NotesState, heights: WeakMap<Block, number>, lines: WeakMap<Block, Lines>, nums: NoteNumbers | undefined) {
  let key: string | undefined
  let i = 0
  for (const b of state.ends) {
    const now = state.endOf.get(b)!
    i = now === key ? i + 1 : 0
    key = now
    const box = state.view(now, nums)?.box
    if (!box) continue
    heights.set(b, box.heights[i])
    const l = box.lines[i]
    if (l) lines.set(b, l)
    else lines.delete(b)
  }
}

/** measures the notes asked for, out of sight */
export function MeasureNotes({ state, ctx, docStyle, lang, cssZoom, scroller, beforeMove }: { state: NotesState; ctx: RenderCtx; docStyle: CSSProperties; lang?: string; cssZoom: () => number; scroller: { current: HTMLElement | null }; beforeMove: () => void }) {
  const ref = useRef<HTMLDivElement>(null)
  const first = useRef(true)
  const [, rerender] = useForceUpdate()
  const { queue, fontsReady } = state
  const start = performance.now()
  useIsoLayoutEffect(() => {
    const el = ref.current
    if (!el || !queue.length || !fontsReady) return
    const zoomed = cssZoom()
    if (zoomed !== 1 || el.style.zoom) el.style.zoom = String(1 / zoomed)
    const probe = el.lastElementChild
    const k = scaleIn(probe)
    // (hidden or scaled to nothing: they wait, as the blocks of the body do)
    if (!k) {
      if (!scroller.current?.clientWidth) return
      const raf = requestAnimationFrame(() => rerender())
      return () => cancelAnimationFrame(raf)
    }
    layoutTabs(el)
    const boxes = queue.map((q, i) => readBox(el.children[i], q.blocks, k))
    const took = performance.now() - start
    const save = () => {
      first.current = false
      beforeMove()
      state.measured(boxes, took)
    }
    // (a few, or the first there are: before anything is painted)
    if (queue.length <= 10 || first.current) return void save()
    const id = setTimeout(save, 0)
    return () => clearTimeout(id)
  })
  if (!queue.length || !fontsReady) return null
  return (
    <div ref={ref} className="de-measure de-doc" style={docStyle} lang={lang}>
      {queue.map((q) => (
        <div key={q.id} style={{ width: `${q.width}pt` }}>
          {q.blocks.map((b, i) => (
            <div key={i} style={{ display: 'flow-root' }}>
              <BlockView block={b} ctx={ctxIn(onGrid(ctx, q.grid), q.width)} {...spaceAround(b, beside(q.blocks, i, -1), beside(q.blocks, i, 1), ctx.addSpace)} frame={frameOf(q.blocks, i)} />
            </div>
          ))}
        </div>
      ))}
      <div style={PROBE_CSS} />
    </div>
  )
}

/** what a page needs to draw its notes */
export interface PageNotesView {
  state: NotesState
  numbers: NoteNumbers | undefined
  /** before the ids of the notes, which marks point at (empty: on paper) */
  ids: string
}

export function useNoteIds(): string {
  return `de${useId().replace(/\W/g, '')}-`
}

/** the blocks of the part [from, to) of a measured note */
function piece(v: NonNullable<ReturnType<NotesState['view']>>, from: number, to: number, ctx: RenderCtx): ReactNode[] {
  const a = v.box.units[from]
  const z = v.box.units[to - 1]
  const out: ReactNode[] = []
  if (!a || !z) return out
  const places = listPlaces(v.blocks)
  for (let i = a.b; i <= z.b; i++) {
    const b = v.blocks[i]
    const l = v.box.lines[i]
    const n = l ? l.ys.length - 1 : 1
    const lo = i === a.b ? a.line : 0
    const hi = i === z.b ? z.line + 1 : n
    const offset = (line: number) => (b.t !== 'p' ? line : l!.at![line]! + (i ? 0 : v.shift))
    out.push(
      <div key={i} style={{ display: 'flow-root' }}>
        <BlockView
          block={b}
          ctx={ctx}
          {...spaceAround(b, beside(v.blocks, i, -1), beside(v.blocks, i, 1), ctx.addSpace)}
          frame={frameOf(v.blocks, i)}
          place={placeOf(places, b)}
          from={lo ? offset(lo) : undefined}
          to={hi < n ? offset(hi) : undefined}
          height={b.t === 'p' && hi < n ? l!.ys[hi] - (lo ? l!.ys[lo] : 0) : undefined}
        />
      </div>,
    )
  }
  return out
}

/** the footnotes at the foot of a page, below their separator */
export function PageFoot({ notes, view, ctx, style }: { notes: PageNote[]; view: PageNotesView; ctx: RenderCtx; style: CSSProperties }) {
  const t = ctx.t!
  return (
    <div className="de-page-notes" contentEditable={false} style={style}>
      <div className="de-note-sep" aria-hidden style={{ height: view.state.footnotes?.sep }} />
      {notes.map(({ key, from, to, w }) => {
        const v = view.state.view(key, view.numbers, w)
        if (!v) return null
        const dom = domKey(key)
        return (
          <div
            key={`${key}:${from}`}
            className="de-page-note"
            role="doc-footnote"
            aria-label={t.docx.footnote(v.label)}
            id={from ? undefined : `${view.ids}note-${dom}`}
            {...{ [key.startsWith('foot:') ? 'data-footnote' : 'data-endnote']: key.slice(key.indexOf(':') + 1) }}
            tabIndex={-1}
            style={{ width: `${v.width}pt`, height: v.box.ys[to] - v.box.ys[from] }}
          >
            {piece(v, from, to, { ...onGrid(ctx, v.grid), noteBack: dom })}
          </div>
        )
      })}
    </div>
  )
}
