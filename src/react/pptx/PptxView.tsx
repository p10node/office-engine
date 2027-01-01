import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import { flushSync } from 'react-dom'
import type { TextSize } from '../../core/pptx/fit'
import type { Box, PresentationMeta, ShapeKind, ShapeOp, SlideModel, SlideOp } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { claimFocus, useForceUpdate, useIsoLayoutEffect, useLatest, useScroll, useScrollNow, useSize } from '../common/hooks'
import { useDropPictures, useFileOps, useViewer, useSelectAll } from '../common/Slots'
import { slidesToText } from '../file/text'
import { Status } from '../common/Status'
import { PeersAt } from '../PeersAt'
import { ZoomControl, type Zoom } from '../common/ZoomControl'
import { useViewCommands, useControllerObserved } from '../controller'
import { officePicture, refusedFormat } from '../edit/picture'
import { PromptDialog, Toast, type PromptSpec } from '../common/Dialog'
import { applyPptx, pptxFormat } from '../edit/format'
import type { Sel } from '../edit/rich'
import { getSel, opInsert } from '../edit/input'
import { differ, growing, textKey, textSizes, type Growing } from './measure'
import { plen } from '../edit/rich'
import { copyText, shownPoint } from './viewCopy'
import { readShapes, writeShapes } from './clipboard-shapes'
import type { LayoutInfo, ShapeClip } from '../../core/pptx/types'
import { formatOf, PptxEditor, shapeText, type PptxNow, type TextCommands, type TextOp } from './PptxEditor'
import { PptxToolbar, type Rotate, type SlideCmd } from './PptxToolbar'
import type { Arrange } from './shapes'
import { ContextMenu, type MenuItem } from '../common/ContextMenu'
import { linkedSlide, Presenter } from './Presenter'
import { Icon, pickFiles } from '../edit/Toolbar'
import { SlideView, type SlideEditing, caretBeside } from './Slide'
import { drawnRows, settleRows } from './table-rows'
import { takes, textsIn } from '../../core/pptx/targets'
import { aligned, alongBox, bounds, boxOf, canGroup, distributed, flipBox, groupsIn, orderOps, resizeBox, shapesIn, targetsOf, topsOf, turnBox, type AlignTo, type Handle } from './shapes'
import { publishLocal, registerHost } from '../../collab/hosts'
import { initialsOf, type CommentThread } from '../../core/comments'
import { useCommentsCtl, useCommentsState, type CommentsCtl, type PendingComment, type PlacedThread } from '../comments/Comments'
import { commentKeys } from '../comments/CommentsPanel'
import { formatCount, formatNumber, langOf, useStrings } from '../strings'
import { cmd, isApple, keyOf, repeatKey, shortcut } from '../common/keys'
import { textCommand } from '../edit/text-keys'
import { docOf, sizeObserver, winOf } from '../common/dom'
import { nobodyFocused } from '../common/focus'

interface SlideCache {
  models: Map<number, SlideModel>
  pending: Map<number, Promise<SlideModel>>
  listeners: Map<number, Set<(m: SlideModel) => void>>
  /** told of every replaced slide, whichever its index */
  edits: Set<(index: number, m: SlideModel) => void>
}

const caches = new WeakMap<DocumentClient, SlideCache>()

function cacheFor(client: DocumentClient): SlideCache {
  let c = caches.get(client)
  if (!c) caches.set(client, (c = { models: new Map(), pending: new Map(), listeners: new Map(), edits: new Set() }))
  return c
}

/** replaces a cached slide (after an edit, here or a collaborator's) and notifies mounted views */
function putSlide(client: DocumentClient, index: number, m: SlideModel) {
  const c = cacheFor(client)
  c.models.set(index, m)
  for (const fn of c.listeners.get(index) ?? []) fn(m)
  for (const fn of c.edits) fn(index, m)
}

/** forget every cached slide (after slides were added / removed / reordered) */
function resetSlides(client: DocumentClient) {
  const c = cacheFor(client)
  c.models.clear()
  c.pending.clear()
}

export function useSlide(client: DocumentClient, index: number): SlideModel | { error: string } | undefined {
  const cache = cacheFor(client)
  const [model, setModel] = useState<SlideModel | { error: string } | undefined>(() => cache.models.get(index))
  useEffect(() => {
    let set = cache.listeners.get(index)
    if (!set) cache.listeners.set(index, (set = new Set()))
    const fn = (m: SlideModel) => setModel(m)
    set.add(fn)
    return () => {
      set!.delete(fn)
    }
  }, [cache, index])
  useEffect(() => {
    const hit = cache.models.get(index)
    if (hit) return setModel(hit)
    let live = true
    let p = cache.pending.get(index)
    if (!p) {
      p = client.call('pptx.slide', index)
      cache.pending.set(index, p)
      p.then((m) => {
        cache.models.set(index, m)
        cache.pending.delete(index)
        if (cache.models.size > 120) cache.models.delete(cache.models.keys().next().value as number)
      }, () => cache.pending.delete(index))
    }
    p.then(
      (m) => live && setModel(m),
      (e) => live && setModel({ error: (e as Error).message }),
    )
    return () => {
      live = false
    }
  }, [client, cache, index])
  return model
}

export function SlideSlot(props: { client: DocumentClient; index: number; meta: PresentationMeta; scale: number; live: boolean; editing?: SlideEditing; overlay?: ReactNode }) {
  const { client, index, meta, scale, live, editing, overlay } = props
  const model = useSlide(client, index)
  if (!model) return <div className="de-slide" style={{ width: meta.w * scale, height: meta.h * scale, background: 'var(--de-page, #fff)' }} />
  if ('error' in model) {
    return (
      <div className="de-slide de-ph" style={{ width: meta.w * scale, height: meta.h * scale, display: 'flex' }}>
        {model.error}
      </div>
    )
  }
  return <SlideView model={model} client={client} scale={scale} live={live} editing={editing} overlay={overlay} />
}

const sum = (all: readonly number[]) => all.reduce((a, b) => a + b, 0)

type DragMode = 'move' | 'rotate' | Handle
const HANDLES: Handle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
const CURSORS = ['ns-resize', 'nesw-resize', 'ew-resize', 'nwse-resize']

/** the frame of a selected shape; handles where `onHandle` is given (one shape alone: several have no common resize) */
function Selection({ box: said, scale, table, turns, onHandle }: { box: Box; scale: number; /** the element of a table, whose frame goes round its rows as they are drawn */ table?: () => HTMLTableElement | undefined; /** it can be turned: it has the rotate handle */ turns?: boolean; onHandle?: (m: DragMode, e: React.PointerEvent) => void }) {
  const [drawn, setDrawn] = useState<number>()
  useIsoLayoutEffect(() => {
    const el = table?.()
    const read = () => {
      const rows = el && drawnRows(el)
      setDrawn(rows?.length ? sum(rows) : undefined)
    }
    read()
    if (!el) return
    const sized = sizeObserver(el, read)
    sized.observe(el)
    return () => sized.disconnect()
  })
  const box = drawn === undefined ? said : { ...said, h: drawn }
  const hs = 9 / scale
  const pos: Record<Handle, [number, number]> = { nw: [0, 0], n: [0.5, 0], ne: [1, 0], e: [1, 0.5], se: [1, 1], s: [0.5, 1], sw: [0, 1], w: [0, 0.5] }
  const press = (m: DragMode) => (e: React.PointerEvent) => {
    if (e.button !== 0) return
    e.stopPropagation()
    e.preventDefault()
    onHandle!(m, e)
  }
  return (
    <div className="de-shape-sel" style={{ left: box.x, top: box.y, width: box.w, height: box.h, borderWidth: 1.5 / scale, transform: box.rot ? `rotate(${box.rot}deg)` : undefined }}>
      {onHandle && turns && (
        <>
          <div className="de-stem" style={{ left: box.w / 2, top: -22 / scale, height: 22 / scale, borderLeftWidth: 1 / scale }} />
          <div className="de-handle de-h-rot" style={{ width: hs + 2 / scale, height: hs + 2 / scale, left: box.w / 2 - hs / 2 - 1 / scale, top: -22 / scale - hs / 2, borderWidth: 1 / scale }} onPointerDown={press('rotate')} />
        </>
      )}
      {onHandle && HANDLES.map((m) => (
        <div
          key={m}
          className={`de-handle de-h-${m}`}
          // (the cursor points the way the side goes on the screen, the shape turned)
          style={{ width: hs, height: hs, left: pos[m][0] * box.w - hs / 2, top: pos[m][1] * box.h - hs / 2, borderWidth: 1 / scale, cursor: CURSORS[Math.round((['n', 'ne', 'e', 'se', 's', 'sw', 'w', 'nw'].indexOf(m) * 45 + (box.rot ?? 0)) / 45) % 4] }}
          onPointerDown={press(m)}
        />
      ))}
    </div>
  )
}

/** the platform's command key with a click (on a Mac Ctrl+click opens the menu) */
const commandClick = (e: React.MouseEvent) => (isApple() ? e.metaKey : e.ctrlKey || e.metaKey)

/** held while a drag is let go, it leaves a copy: Option on a Mac, Ctrl elsewhere */
const copyDrag = (e: MouseEvent) => (isApple() ? e.altKey : e.ctrlKey)

/** how far an arrow key moves a shape, and resizes it, px: with Ctrl (⌘) the fine step */
const MOVE_STEP = 1
const FINE_STEP = 0.25
const SIZE_STEP = 10

/** the selected shapes of one slide; the one picked last is last */
interface Picked {
  slide: number
  tops: number[]
}

/** a move or resize under the pointer: `boxes` of the shapes `tops` as they were, `cur` as they would be written */
interface Drag {
  slide: number
  tops: number[]
  mode: DragMode
  sx: number
  sy: number
  px: number
  py: number
  boxes: Box[]
  cur: Box[]
  moved: boolean
  /** of a turn: the middle of the shape on the screen */
  at?: [number, number]
  /** the pointer went down on the text of a shape, or of a table cell */
  sid?: number
  cell?: [number, number]
  /** of the shape the pointer went down on: it was selected, and the key that adds or takes away was held */
  top?: number
  was?: boolean
  add?: boolean
}

/** a rectangle being dragged from an empty place of a slide, in its px; `base`: what was selected, when it adds */
interface Band {
  slide: number
  x0: number
  y0: number
  x1: number
  y1: number
  base: number[]
}

/** clipboard and drag type of a slide of the list */
const SLIDE = 'application/x-office-engine-slide'
/** how far in from the sides of a shape, on the screen, a click is on its frame: it selects, and does not edit */
const FRAME = 5

/** whether the point (`x`, `y`) of the slide is on the frame of the box `b`, `m` wide */
function onFrame(b: Box, x: number, y: number, m: number): boolean {
  const [u, v] = alongBox(b.rot, x - b.x - b.w / 2, y - b.y - b.h / 2)
  // (of a small shape the middle stays its text's)
  const inW = b.w / 2 - Math.min(m, b.w / 4)
  const inH = b.h / 2 - Math.min(m, b.h / 4)
  return (Math.abs(u) >= inW || Math.abs(v) >= inH) && Math.abs(u) <= b.w / 2 + m && Math.abs(v) <= b.h / 2 + m
}

const rectOf = (b: Band): Box => ({ x: Math.min(b.x0, b.x1), y: Math.min(b.y0, b.y1), w: Math.abs(b.x1 - b.x0), h: Math.abs(b.y1 - b.y0) })

/** Ctrl+M: a new slide. (⌘M minimizes the window on a Mac: there it is on Ctrl+M too, as in PowerPoint) */
const newSlideKey = (e: KeyboardEvent | React.KeyboardEvent) => (isApple() ? e.metaKey || e.ctrlKey : cmd(e)) && !e.altKey && !e.shiftKey && keyOf(e) === 'm'

export interface PptxViewProps {
  client: DocumentClient
  onStatus?: (s: string) => void
  initialZoom?: Zoom
  thumbnails?: boolean
}

const PAD = 24
const GAP = 24
const THUMB_W = 188

/** where the slide in view stood: its top, from the top of a view of height `viewH`, for slides `pitch` apart */
interface Kept {
  pitch: number
  viewH: number
  slide: number
  top: number
  /** it was picked: it may stand anywhere in the view, not only where the slide in view is read */
  pinned: boolean
}

/** a slide's name as far as it goes into the status line (cut between code points, never inside one) */
const shortName = (name: string | undefined) => {
  if (!name || name.length <= 40) return name
  const seen = Array.from(name)
  return seen.length > 40 ? `${seen.slice(0, 39).join('')}…` : name
}

/** the scroll position that keeps the slide in view where it is, now that the slides are `pitch` apart */
function keptScroll(was: Kept, pitch: number, slideH: number, viewH: number): number {
  // (of a slide that begins above the view, the part scrolled past stays the same part)
  const top = was.top < 0 ? (was.top * pitch) / was.pitch : was.top
  // in the view, and where it goes on being the slide in view when the reader scrolls on from there
  const [lo, hi] = was.pinned ? [1 - slideH, viewH - 1] : [Math.min(0, viewH / 3 - pitch + 1), Math.max(0, Math.min(viewH / 3, was.slide ? pitch : viewH) - 1)]
  return PAD + was.slide * pitch - Math.max(lo, Math.min(top, hi))
}

/** a shape on its way to the slide `path`, and the field that has what is typed for it until it is there */
interface Coming {
  id: number
  path: string
  box: Box
  field?: HTMLTextAreaElement | null
  /** an input method is composing in the field. Its own: a field taken away mid-word says no end of it */
  composing?: boolean
}

export function PptxView({ client, onStatus, initialZoom = 'fit', thumbnails = true }: PptxViewProps) {
  const viewer = useViewer()
  const str = useStrings()
  const meta = client.info.pptx as PresentationMeta
  const editor = useMemo(() => new PptxEditor(client), [client])
  useFileOps({
    flush: () => editor.flush(),
    printable: async () => {
      const m = client.info.pptx as PresentationMeta
      // hidden flags are known once a slide is parsed: filter on the models
      const all = await Promise.all(m.slides.map((s) => client.call('pptx.slide', s.index)))
      const shown = all.filter((s) => !s.hidden)
      const slides = shown.length ? shown : all
      return {
        size: `${m.w}px ${m.h}px`,
        margin: '0',
        node: slides.map((model) => (
          <div key={model.index} className="de-print-page" style={{ width: m.w, height: m.h }}>
            <SlideView model={{ ...model, hidden: false }} client={client} scale={1} />
          </div>
        )),
      }
    },
    text: async () => {
      const m = client.info.pptx as PresentationMeta
      return slidesToText(await Promise.all(m.slides.map((s) => client.call('pptx.slide', s.index))))
    },
    stats: () => {
      const m = client.info.pptx as PresentationMeta
      return [
        [str.pptx.slides, formatCount(str, m.count)],
        [str.pptx.slideSize, str.format.inches(formatNumber(str, +(m.w / 96).toFixed(2)), formatNumber(str, +(m.h / 96).toFixed(2)))],
      ]
    },
  })
  const [rootRef, rootSize] = useSize<HTMLDivElement>()
  const [scrollRef, size] = useSize<HTMLDivElement>()
  const [scrolled, readScroll] = useScrollNow(scrollRef)
  const thumbRef = useRef<HTMLDivElement>(null)
  const thumbScroll = useScroll(thumbRef)
  const [zoom, setZoom] = useState<Zoom>(initialZoom)
  const showThumbs = thumbnails && !viewer.headless && rootSize.w >= 720 && meta.count > 1
  const [, bump] = useForceUpdate()
  const caretAt = useRef<{ x: number; y: number } | null>(null)
  const textRoot = useRef<HTMLDivElement | null>(null)
  /** the element of the text open that has just left the page, until what is drawn in its place is there */
  const leftRoot = useRef<{ el: HTMLDivElement; at: string; sel: typeof editor.input.modelSel; focused: boolean } | null>(null)
  const slidesRef = useRef<HTMLDivElement>(null)
  const [selection, setSelected] = useState<Picked | null>(null)
  const [drag, setDrag] = useState<Drag | null>(null)
  const [band, setBand] = useState<Band | null>(null)
  /** Escape let the selection go: the next Tab leaves the slides, as any Tab does */
  const escaped = useRef(false)
  const [slidesVer, setSlidesVer] = useState(0)
  const [presenting, setPresenting] = useState<number | null>(null)
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null)
  const [toast, setToast] = useState<string | null>(null)
  /** the address of a link of the text is asked for */
  const [linkAsk, setLinkAsk] = useState<PromptSpec | null>(null)
  /** shape edits that can be undone */
  // what Undo / Redo can take back and bring back outside a text: shape, text and slide list edits (the worker's count)
  const [hist, setHist] = useState({ undo: 0, redo: 0 })
  const syncHist = useCallback(() => {
    client
      .call('pptx.history')
      .then((h) => !client.closed && setHist((was) => (was.undo === h.undo && was.redo === h.redo ? was : h)))
      .catch(() => undefined)
  }, [client])

  const fitW = size.w ? (size.w - PAD * 2) / meta.w : 1
  const fitH = size.h ? (size.h - PAD * 2) / meta.h : 1
  const fit = Math.max(0.1, Math.min(fitW, Math.max(fitH, fitW * 0.6), 2))
  const scale = zoom === 'fit' ? fit : zoom
  const slideH = meta.h * scale
  const slideW = meta.w * scale
  const pitch = slideH + GAP
  const totalH = PAD * 2 + meta.count * pitch - GAP
  const totalW = Math.max(size.w, slideW + PAD * 2)
  const left = Math.max(PAD, (totalW - slideW) / 2)
  // The slides or the view have another size (the zoom, the window, a panel beside them): the slide in view stays the one
  // in view, where the same scroll position could be another. Worked out in the render that has the new size, so that
  // nothing is done for the slide that would be there otherwise.
  const kept = useRef<Kept | null>(null)
  const from = kept.current && size.h > 0 && (kept.current.pitch !== pitch || kept.current.viewH !== size.h) && kept.current.slide < meta.count ? kept.current : null
  const rescaled = !!from && from.pitch !== pitch
  const scroll = rescaled ? { x: scrolled.x, y: Math.max(0, Math.min(keptScroll(from, pitch, slideH, size.h), totalH - size.h)) } : scrolled
  const first = Math.max(0, Math.floor((scroll.y - PAD) / pitch) - 1)
  const last = Math.min(meta.count - 1, Math.floor((scroll.y + size.h) / pitch) + 1)
  const topOf = (i: number) => PAD + i * pitch - scroll.y
  const shows = (i: number) => i >= 0 && topOf(i) < size.h && topOf(i) + slideH > 0
  // Two slides can be in view at once. Once the user picks one, follow its part through reorders.
  const [activePath, setActivePath] = useState<string>()
  // the slide gone to, or kept through another size, while the view stands where that put it (near the end of the deck
  // it cannot be scrolled to the top)
  const [stood, setStood] = useState<{ path: string; y: number }>()
  const indexOf = (path: string | undefined) => (path ? meta.slides.findIndex((s) => s.path === path) : -1)
  const active = useMemo(() => indexOf(activePath), [activePath, meta.slides]) // eslint-disable-line react-hooks/exhaustive-deps
  const picked = selection?.slide ?? active
  const pinned = viewer.editable && shows(picked) ? picked : stood && Math.abs(stood.y - scroll.y) < 2 ? indexOf(stood.path) : -1
  // else the one a third down the view, or the first that is there whole: where many fit in the view, the third is past it
  const whole = Math.max(0, Math.ceil((scroll.y - PAD) / pitch))
  const third = Math.floor((scroll.y + size.h / 3 - PAD) / pitch)
  const visible = Math.max(0, Math.min(meta.count - 1, topOf(whole) + slideH <= size.h ? Math.min(third, whole) : third))
  const current = from ? from.slide : shows(pinned) ? pinned : visible
  // (what is done to the selected shape is done where the user looks: scrolled away, it is not selected)
  const selected = selection && shows(selection.slide) ? selection : null
  useLayoutEffect(() => {
    const el = scrollRef.current
    if (from && el) {
      // (only then: a view that grows while it is scrolled, as on a phone, is not held back)
      if (rescaled) el.scrollTop = scroll.y
      setStood({ path: meta.slides[from.slide].path, y: el.scrollTop })
      readScroll()
    }
    if (size.h > 0) kept.current = { pitch, viewH: size.h, slide: current, top: topOf(current), pinned: shows(pinned) }
  })

  // thumbnails
  const tScale = (THUMB_W - 46) / meta.w
  const tH = meta.h * tScale
  const tPitch = tH + 14
  const tFirst = Math.max(0, Math.floor(thumbScroll.y / tPitch) - 1)
  const tLast = Math.min(meta.count - 1, Math.floor((thumbScroll.y + size.h) / tPitch) + 1)

  // keep the active thumbnail in view
  useEffect(() => {
    const el = thumbRef.current
    if (!el) return
    const y = 10 + current * tPitch
    if (y < el.scrollTop || y + tH > el.scrollTop + el.clientHeight) el.scrollTop = y - el.clientHeight / 2 + tH / 2
  }, [current, tPitch, tH])

  // ---- editing ----
  // Undo or Redo pressed in a text that has nothing of its own for it: the text is left and the presentation's history
  // goes on, when there is something in it from before the text. (One press after the other, as they were made)
  const past = useRef<Promise<unknown>>(Promise.resolve())
  const pastText = async (redo: boolean) => {
    if (editor.active) {
      await editor.flush().catch(() => undefined)
      if (editor.active) {
        const wrote = editor.wrote
        const h = await client.call('pptx.history')
        const behind = redo ? h.redo : wrote ? await editor.behind() : h.undo
        // (typed on meanwhile: that is what Undo is for now)
        if (editor.typed || !behind) return
        stopEditing()
      }
    }
    await undoShapes(redo)
  }
  useEffect(() => {
    editor.onChange = bump
    editor.onHeldGone = () => {
      setLinkAsk(null)
      setToast(str.edit.linkGone)
    }
    // (what is typed is written a moment later: until then it counts as being typed, the room has not heard of it)
    editor.onDirty = () => {
      viewer.setTyping(true)
      viewer.setDirty(true)
    }
    editor.onWritten = () => {
      viewer.setTyping(false)
      // (also what was taken out of the history, see `pptx.forget`)
      syncHist()
    }
    editor.onCellMove = (d, caret, row) => moveCell(d, caret, row)
    editor.onPast = (redo) => {
      undoing.current++
      past.current = past.current.then(() => pastText(redo)).catch((e) => console.error('[office-engine]', e)).finally(() => undoing.current--)
    }
    editor.shape = (slide, sid) => cacheFor(client).models.get(slide)?.els.find((e): e is Extract<typeof e, { t: 'shape' }> => e.t === 'shape' && e.sid === sid)
    editor.onCommitted = (slide, m, sid) => {
      putSlide(client, slide, m)
      syncHist()
      const path = meta.slides[slide]?.path
      if (path === undefined || sid === undefined) return
      if (restyled.current.has(`${path} ${sid}`) && !editor.typedIn(path).includes(sid)) {
        restyled.current.delete(`${path} ${sid}`)
        behind(() => fitBoxes(path, (el) => (el.sid === sid ? { w: el.box.w, h: el.box.h } : undefined)))
      }
      const typed = editor.active && slidesRef.current && docOf(slidesRef.current).fonts.status === 'loading' ? growing(m, topsOf(m)).filter((e) => e.sid === editor.sid) : []
      if (typed.length) note(path, [typed[0].top], (el) => (el.sid === typed[0].sid ? textSizes(slidesRef.current!, client, m, typed).sizes[0] : undefined))
    }
    editor.shortcut = (e) => {
      if (cmd(e) && keyOf(e) === 's') {
        void viewer.save()
        return true
      }
      if (cmd(e) && keyOf(e) === 'k' && !e.shiftKey && !e.altKey) {
        askLink()
        return true
      }
      if (newSlideKey(e)) {
        // after the slide of the text, which is written first: Undo takes the slide back, then the text
        const path = meta.slides[editor.slide]?.path
        stopEditing()
        void editor
          .flush()
          .catch(() => undefined)
          .then(() => slideCmd('add', Math.max(0, indexOf(path))))
        return true
      }
      if (e.key === 'Escape') {
        stopEditing()
        return true
      }
      // PowerPoint's keys for the text (Ctrl+R aligned it right there and loaded the page again here)
      const c = textCommand(e)
      if (c === 'left' || c === 'center' || c === 'right' || c === 'justify') editor.setAlign(c)
      else if (c === 'larger' || c === 'smaller') editor.stepSize(c === 'larger' ? 1 : -1)
      else if (c === 'sub' || c === 'sup') editor.toggleBaseline(c)
      else if (c === 'clear') editor.clearFormat()
      else if (c === 'case') editor.changeCase()
      else return false
      return true
    }
  })
  useEffect(() => () => viewer.setTyping(false), [viewer.setTyping])
  useEffect(() => {
    if (!viewer.editable) {
      // (a link asked for is let go of: its dialog does not come back)
      editor.letGo()
      setLinkAsk(null)
      stopEditing()
    }
    return () => editor.end()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, viewer.editable])

  // keyboard first: slide navigation and shortcuts work without a click (a focused host page control keeps the focus)
  useEffect(() => void claimFocus(scrollRef.current), []) // eslint-disable-line react-hooks/exhaustive-deps

  // Ctrl/⌘+A: the text being edited; in the editor all shapes of the slide; else the rendered slides' text (not the
  // viewer around them)
  useSelectAll(() => {
    const root = slidesRef.current
    if (editor.active) return editor.input.selectAll()
    const slide = selRef.current?.slide ?? current
    const all = viewer.editable ? topsOf(modelOf(slide)) : []
    if (!all.length) return void (root && getSel(root)?.selectAllChildren(root))
    if (root) getSel(root)?.removeAllRanges()
    select(slide, all)
    scrollRef.current?.focus({ preventScroll: true })
  })

  const askLink = () => {
    // (the selection now, which goes with what others write from here on: the dialog takes the focus)
    if (!editor.holdLink()) return
    const had = editor.state()?.link
    // (nothing changed: the caret goes back to where it was, once the dialog is gone)
    const back = () => {
      const at = editor.letGo()
      if (at) setTimeout(() => editor.active && editor.input.restore(at))
    }
    const set = (url: string | null) => {
      try {
        if (editor.setLink(url)) return void editor.letGo()
      } catch {
        setToast(str.edit.badLink)
      }
      back()
    }
    setLinkAsk({
      title: had === undefined ? str.edit.link : str.edit.editLink,
      placeholder: str.edit.linkPlaceholder,
      initial: had,
      ok: str.common.apply,
      // (a link given back as it was stays; so does one to a slide, which has no address, left empty)
      onOk: (v) => (v === had ? back() : v.trim() ? set(v) : had ? set(null) : back()),
      onCancel: back,
      extra: had === undefined ? undefined : { label: str.common.remove, run: () => set(null) },
    })
  }
  const stopEditing = () => {
    if (!editor.active) return
    editor.end()
    if (textRoot.current) getSel(textRoot.current)?.removeAllRanges()
    // keep keyboard shortcuts (Del, ⌘D, arrows…) working on the shape that stays selected
    scrollRef.current?.focus({ preventScroll: true })
    bump()
  }

  /** no text is edited any more, and all that was typed is written: before a change of the slides themselves */
  const settleText = async () => {
    stopEditing()
    await editor.flush()
    // (what was typed for a shape on its way may have opened its text)
    stopEditing()
  }

  // ---- collaboration (src/collab) ----
  const stopRef = useRef(stopEditing)
  stopRef.current = stopEditing
  // the slide whose text is edited is no longer drawn (scrolled away, another slide picked in the list): the editing
  // ends, its text written. After the render, not in it: ending it updates the toolbar.
  const editedGone = editor.active && (editor.slide < first || editor.slide > last)
  useEffect(() => {
    if (editedGone) stopRef.current()
  }, [editedGone])
  useEffect(() => registerHost(client, 'pptx', { endEditing: () => stopRef.current(), flushText: () => editor.flush() }), [client, editor])
  // (the comments controller, for what changes the list of slides to tell it)
  const cmRef = useRef<CommentsCtl | null>(null)
  const pitchRef = useRef(pitch)
  pitchRef.current = pitch
  /** the slide looked at, which stays in its place when others add, move or delete one before it */
  const lookedAt = useRef<{ path?: string; index: number }>({ index: 0 })
  lookedAt.current = { path: meta.slides[current]?.path, index: current }
  /** where the view is to be once the new list of slides is drawn (before, it may be too short for it) */
  const stayAt = useRef<number | undefined>(undefined)
  useLayoutEffect(() => {
    const el = scrollRef.current
    if (el && stayAt.current !== undefined) el.scrollTop = stayAt.current
    if (stayAt.current !== undefined) readScroll()
    stayAt.current = undefined
  }, [slidesVer]) // eslint-disable-line react-hooks/exhaustive-deps
  // Others changed the slides. A room tells of it once what was typed here is on again (`Adapter.taskDone`): the box
  // of an open text takes its new text at once.
  useEffect(
    () =>
      client.on('collab:pptx', (r) => {
        if (r.meta) {
          // the text being typed stays with its slide (a collaborator added or moved slides): it is not ended, and the
          // slide keeps its place on the screen. Only when its slide is gone does the editing end.
          const was = editor.slide
          const part = editor.part
          const to = editor.active && part ? meta.slides.findIndex((s) => s.path === part) : -1
          // (and so does the slide looked at, when nothing is typed; is that one gone, the one that takes its place is seen)
          const seen = lookedAt.current
          const now = meta.slides.findIndex((s) => s.path === seen.path)
          const by = to >= 0 ? to - was : now >= 0 ? now - seen.index : 0
          // (the next change may come before this one is drawn)
          if (now >= 0) lookedAt.current = { path: seen.path, index: now }
          // drafts on a slide that is gone are told now, before another slide can take its part's name
          cmRef.current?.changed()
          resetSlides(client)
          setSelected(null)
          // (what was begun on a slide by its number: that number may be another slide's now)
          setCtxMenu(null)
          setDrag(null)
          setBand(null)
          if (editor.active && to < 0) stopRef.current()
          else if (editor.active) {
            editor.moveSlide(to)
            // (asked for at once: nothing of a later change is in the answer)
            void client
              .call('pptx.slide', to)
              .then((m) => editor.part === part && editor.incoming(m))
              .catch((e) => console.error('[office-engine]', e))
          }
          const el = scrollRef.current
          if (el && by) {
            stayAt.current = (stayAt.current ?? el.scrollTop) + by * pitchRef.current
            el.scrollTop = stayAt.current
          }
          setSlidesVer((v) => v + 1)
        } else if (r.slide !== undefined && r.model) {
          putSlide(client, r.slide, r.model)
          if (editor.active && meta.slides[r.slide]?.path === editor.part) editor.incoming(r.model)
        }
        // (a change of the slide list by anyone empties what can be undone in a room)
        syncHist()
      }),
    [client, syncHist],
  )
  // (the one picked last: what others are shown, and where a comment goes)
  const primary = selected?.tops[selected.tops.length - 1]
  // (which slide it is, too: with one deleted, another is at the same number)
  const onPath = meta.slides[selected?.slide ?? current]?.path
  useEffect(() => publishLocal(client, { slide: selected?.slide ?? current, top: primary }), [client, selected?.slide, primary, current, onPath]) // eslint-disable-line react-hooks/exhaustive-deps

  const editing: SlideEditing | undefined =
    editor.active && editor.text()
      ? {
          sid: editor.sid,
          cell: editor.cell,
          text: editor.text()!,
          edit: {
            root: (el) => {
              // the text open is put in another place of the page (its group, whose effects are drawn around it, was
              // taken apart in the room): the caret goes there with it (a composition does not: it ends where it began)
              const was = textRoot.current
              if (!el && was) {
                const left = { el: was, at: `${editor.slide} ${editor.sid} ${editor.cell}`, sel: editor.input.modelSel, focused: focused() === was }
                leftRoot.current = left
                queueMicrotask(() => leftRoot.current === left && (leftRoot.current = null))
              }
              const left = el && leftRoot.current
              textRoot.current = el
              if (el) editor.input.attach(el)
              // (at once: a key pressed before the next drawing would go nowhere)
              if (left && left.el !== el && left.sel && left.at === `${editor.slide} ${editor.sid} ${editor.cell}` && !editor.pendingSel && !caretAt.current) editor.input.restore(left.sel, left.focused || 'preserve')
              // drawn again on its own (its slide read again after the slide list changed): the caret is put back
              if (el && editor.pendingSel) queueMicrotask(bump)
            },
          },
        }
      : undefined

  useIsoLayoutEffect(() => {
    const root = textRoot.current
    if (!editor.active || !root) return
    if (caretAt.current) {
      const { x, y } = caretAt.current
      caretAt.current = null
      root.focus({ preventScroll: true })
      const d = root.ownerDocument as Document & { caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null }
      const pos = d.caretPositionFromPoint?.(x, y)
      const range = pos ? null : d.caretRangeFromPoint?.(x, y)
      const node = pos?.offsetNode ?? range?.startContainer
      const off = pos?.offset ?? range?.startOffset ?? 0
      const s = getSel(root)
      if (node && root.contains(node)) s?.collapse(node, off)
      else {
        s?.selectAllChildren(root)
        s?.collapseToEnd()
      }
      const atom = (node?.nodeType === 1 ? (node as Element) : node?.parentElement)?.closest('[data-obj]')
      if (atom && root.contains(atom)) caretBeside(atom, x)
      editor.input.lastSel = editor.input.readSel()
      return
    }
    const sel = editor.pendingSel
    if (sel) {
      editor.pendingSel = null
      const noRefocus = editor.pendingNoRefocus
      editor.pendingNoRefocus = false
      editor.input.restore(sel, noRefocus ? 'preserve' : true)
    }
  })

  const modelOf = (i: number) => cacheFor(client).models.get(i)

  const beginText = (index: number, sid: number, x: number, y: number, cell?: [number, number]) => {
    const el = modelOf(index)?.els.find((e) => (cell ? e.t === 'table' : e.t === 'shape') && 'sid' in e && e.sid === sid)
    const text = el?.t === 'table' ? (cell ? el.rows[cell[0]]?.cells[cell[1]]?.text : undefined) : el?.t === 'shape' ? el.text : undefined
    if (!el || !text) return
    // (a text with lines left out is drawn whole while it is edited, and stands elsewhere where it is not at the top:
    // the caret goes to the letter that was clicked, not to what comes to be there)
    const at = !cell && text.over && text.anchor !== 't' ? shownPoint(scrollRef.current!.ownerDocument, text, x, y) : undefined
    editor.begin(index, sid, text, cell, el.box)
    caretAt.current = at ? null : { x, y }
    if (at) editor.pendingSel = { a: { pa: String(at.para), o: at.o }, f: { pa: String(at.para), o: at.o } }
    bump()
  }

  /** the text of the one selected shape, or the first cell of the one selected table: what a key on it edits */
  const textOfSelected = (): { slide: number; sid: number; cell?: [number, number] } | null => {
    const sel = targets()
    if (!sel || sel.tops.length !== 1) return null
    const [top] = sel.tops
    const model = modelOf(sel.slide)
    if (model?.groups?.[top]) return null
    const el = model?.els.find((e) => e.top === top && (e.t === 'table' || (e.t === 'shape' && e.text)))
    if (el?.t === 'shape') return el.sid === undefined ? null : { slide: sel.slide, sid: el.sid }
    if (el?.t !== 'table' || el.sid === undefined) return null
    for (const [r, row] of el.rows.entries()) {
      const c = row.cells.findIndex((x) => x.text && !x.hidden)
      if (c >= 0) return { slide: sel.slide, sid: el.sid, cell: [r, c] }
    }
    return null
  }

  /** the text of the selected shape is edited: all of it selected, or `typed` put in at its end */
  const enterText = (typed?: string) => {
    const at = textOfSelected()
    if (!at) return false
    beginText(at.slide, at.sid, 0, 0, at.cell)
    if (!editor.active) return false
    caretAt.current = null
    const k = editor.paras.length - 1
    const end = { pa: String(k), o: plen(editor.paras[k].runs) }
    if (typed === undefined) editor.pendingSel = { a: { pa: '0', o: 0 }, f: end }
    else opInsert(editor, { a: end, f: end }, typed, { label: 'type' })
    bump()
    return true
  }

  // Typing on a selected shape. An input method writes only where an editable element had the focus before the key, so
  // the focus is in a field of the view while a shape with a text is selected: what it gets goes into the shape's text
  const typeRef = useRef<HTMLTextAreaElement>(null)
  const [composing, setComposing] = useState(false)
  const typed = (field: HTMLTextAreaElement) => {
    const text = field.value
    field.value = ''
    setComposing(false)
    if (text && viewer.editable) enterText(text)
  }

  // Shapes put in and not there yet (`arrive`), the last one with the keyboard: its field keeps what is typed
  const [coming, setComing] = useState<Coming[]>([])
  const comingNow = useLatest(coming)

  /** Tab / Shift+Tab in a table cell: the next / previous cell that holds text (no row is added past the last one) */
  const moveCell = (d: 1 | -1, caret: 'start' | 'end', row?: boolean) => {
    const { slide, sid, cell } = editor
    const t = modelOf(slide)?.els.find((e) => e.t === 'table' && e.sid === sid)
    if (!cell || t?.t !== 'table') return
    let to: [number, number] | undefined
    if (row) {
      // (the cell that covers the column of this one, past its own rows)
      const at = d > 0 ? cell[0] + Math.max(1, t.rows[cell[0]].cells[cell[1]].rowSpan) : cell[0] - 1
      for (let r = at; r >= 0 && !to && t.rows[at]; r--) {
        for (let c = cell[1]; c >= 0 && !to; c--) {
          const x = t.rows[r].cells[c]
          if (x && !x.hidden && x.text && r + Math.max(1, x.rowSpan) > at && c + Math.max(1, x.colSpan) > cell[1]) to = [r, c]
        }
      }
    } else {
      const all: [number, number][] = []
      t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.text && !c.hidden && all.push([ri, ci])))
      to = all[all.findIndex((x) => x[0] === cell[0] && x[1] === cell[1]) + d]
    }
    if (!to) return
    beginText(slide, sid, 0, 0, to)
    caretAt.current = null
    const k = caret === 'end' ? editor.paras.length - 1 : 0
    const at = { pa: String(k), o: caret === 'end' ? plen(editor.paras[k].runs) : 0 }
    editor.pendingSel = { a: at, f: at }
  }

  const select = (slide: number, tops: number[]) => {
    const next = tops.length ? { slide, tops } : null
    if (next) escaped.current = false
    selRef.current = next
    setSelected(next)
  }

  const activateSlide = (index: number) => {
    stopEditing()
    select(index, [])
    setActivePath(meta.slides[index]?.path)
  }

  /** where the pointer is on the slide drawn in `frame`, in its px */
  const onSlide = (frame: Element, e: { clientX: number; clientY: number }) => {
    const r = frame.getBoundingClientRect()
    return { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale }
  }

  // where the pointer went down, to the fraction of a px the drag's moves are told in (a mouse event has whole ones),
  // and whether it is still down: after a tap the browser sends its mousedown when the finger has left
  const pressed = useRef({ x: 0, y: 0, down: false })
  const press = (e: React.PointerEvent) => {
    const at = { x: e.clientX, y: e.clientY, down: true as boolean }
    pressed.current = at
    const win = winOf(e.currentTarget)
    const lifted = () => {
      at.down = false
      win.removeEventListener('pointerup', lifted, true)
      win.removeEventListener('pointercancel', lifted, true)
    }
    win.addEventListener('pointerup', lifted, true)
    win.addEventListener('pointercancel', lifted, true)
  }
  const onSlideMouseDown = (index: number, e: React.MouseEvent) => {
    // (Ctrl+click on a Mac is the click that opens the menu)
    if (!viewer.editable || e.button !== 0 || (isApple() && e.ctrlKey)) return
    const t = e.target as HTMLElement
    if (editor.active && textRoot.current?.contains(t)) return
    // (with the command key a link is followed, not edited: see `followLink`)
    if (commandClick(e) && t.closest('[data-act]')) return e.preventDefault()
    const topEl = t.closest('[data-top]') as HTMLElement | null
    const top = topEl ? Number(topEl.dataset.top) : NaN
    const prev = selRef.current?.slide === index ? selRef.current.tops : []
    const add = e.shiftKey || commandClick(e)
    activateSlide(index)
    e.preventDefault()
    scrollRef.current?.focus({ preventScroll: true })
    escaped.current = false
    if (!topEl || Number.isNaN(top)) {
      // an empty place: a rectangle dragged from here takes what lies wholly in it
      const root = slidesRef.current
      if (root) getSel(root)?.removeAllRanges()
      const { x, y } = onSlide(e.currentTarget, e)
      if (add) select(index, prev)
      // (a tap draws no rectangle)
      if (!pressed.current.down) return
      return setBand({ slide: index, x0: x, y0: y, x1: x, y1: y, base: add ? prev : [] })
    }
    const was = prev.includes(top)
    const tops = was ? prev : add ? [...prev, top] : [top]
    select(index, tops)
    const boxes = tops.map((t) => boxAt(index, t)!)
    if (boxes.some((b) => !b)) return
    const point = onSlide(e.currentTarget, e)
    // (text that reaches the sides, or runs out of the shape, is text where it is)
    const frame = !t.closest('.de-txt span') && onFrame(boxAt(index, top)!, point.x, point.y, FRAME / scale)
    const sidEl = frame ? null : (t.closest('[data-sid]') as HTMLElement | null)
    const cellAt = sidEl?.dataset.cell?.split(',').map(Number)
    const next: Drag = { slide: index, tops, top, was, add, mode: 'move', sx: pressed.current.x, sy: pressed.current.y, boxes, cur: boxes, moved: false, sid: sidEl ? Number(sidEl.dataset.sid) : undefined, cell: cellAt?.length === 2 ? [cellAt[0], cellAt[1]] : undefined, px: e.clientX, py: e.clientY }
    // a tap is over by now: it was a click, and nothing is left waiting for a release
    if (!pressed.current.down) return clicked(next)
    setDrag(next)
  }

  /** the pointer went down on a shape and up again without moving it */
  const clicked = (d: Drag) => {
    if (d.add) {
      if (d.was) select(d.slide, d.tops.filter((t) => t !== d.top))
      return
    }
    if (d.tops.length > 1) select(d.slide, [d.top!])
    // a click on text edits it (Esc then selects the whole shape, like PowerPoint)
    if (d.sid !== undefined) beginText(d.slide, d.sid, d.px, d.py, d.cell)
  }

  /** the table `top` of slide `slide` (not one in a group), and its element where it is drawn */
  const tableOf = (slide: number, top: number) => {
    const el = modelOf(slide)?.groups?.[top] ? undefined : modelOf(slide)?.els.find((e) => e.top === top)
    const table = el?.t === 'table' ? slidesRef.current?.querySelector<HTMLTableElement>(`[data-slide="${slide + 1}"] .de-el[data-top="${top}"] > table.de-stbl`) : undefined
    return el?.t === 'table' && table ? { el, table } : undefined
  }

  /** where shape `top` stands: a table as high as its rows are drawn, which is not what the file says where text made them higher */
  const boxAt = (slide: number, top: number): Box | undefined => {
    const box = boxOf(modelOf(slide), top)
    const drawn = box && tableOf(slide, top)
    const rows = drawn && drawnRows(drawn.table)
    return rows?.length ? { ...box!, h: sum(rows) } : box
  }

  /**
   * What table `top`, drawn `was`, is resized to when it is given the size `to`, as PowerPoint does it: its rows as they
   * are drawn are scaled, and then made as high as their text, at the new width, needs. Returns the height each gets, and
   * the box to be written: as much higher or lower than the one the file has.
   */
  const sizedTable = (slide: number, top: number, was: Box, to: Box): { box: Box; rows?: number[] } => {
    const drawn = tableOf(slide, top)
    const total = drawn ? sum(drawn.el.cols) : 0
    const heights = drawn && drawnRows(drawn.table)
    if (!drawn || !heights) return { box: to }
    const { el, table } = drawn
    // (a hair's breadth: what is drawn is no whole number of the units of a file)
    const high = Math.abs(to.h - was.h) > 0.01
    const k = to.h / (sum(heights) || 1)
    const box = high ? { ...to, h: (sum(el.rows.map((r) => r.h)) || el.box.h) * k } : { ...to, h: el.box.h }
    // (moved only: the frame goes on saying what it said)
    if (!high && to.w === was.w) return { box: { ...box, w: el.frameW ?? box.w } }
    // (a copy of the table at the new width: measured and gone at once)
    const copy = table.cloneNode(true) as HTMLTableElement
    Object.assign(copy.style, { visibility: 'hidden', position: 'absolute', left: '0', top: '0', width: `${to.w}px` })
    if (total) copy.querySelectorAll<HTMLElement>(':scope > colgroup > col').forEach((c, i) => (c.style.width = `${(el.cols[i] * to.w) / total}px`))
    copy.querySelectorAll<HTMLElement>('td').forEach((x) => (x.style.height = '0'))
    table.parentElement!.appendChild(copy)
    const rows = settleRows(copy, el.rows.map((r, i) => ({ ...r, h: high ? heights[i] * k : r.h })))
    copy.remove()
    return { box, rows }
  }

  // the slide a link was last followed from: what "last viewed" goes back to
  const linkedFrom = useRef<string>(undefined)
  /**
   * A click on a link of slide `index` does in the view what it does in the show: a plain click where the slides are
   * read, with Ctrl/⌘ where they are edited. (A link on text to an address is the browser's own.)
   */
  const followLink = (index: number, e: React.MouseEvent) => {
    const t = e.target as HTMLElement
    const hit = t.closest<HTMLElement>('[data-act]')
    if (!hit || t.closest('a[href]') || (viewer.editable && !commandClick(e))) return
    // (a drag that selected text is no click on the link)
    if (!viewer.editable && getSel(e.currentTarget)?.isCollapsed === false) return
    const { show, jump, href } = hit.dataset
    if (href) return void window.open(href, '_blank', 'noopener,noreferrer')
    const to = linkedSlide(meta, show, jump === undefined ? -1 : Number(jump), index, indexOf(linkedFrom.current))
    if (to === undefined || to < 0) return
    linkedFrom.current = meta.slides[index]?.path
    go(to)
  }
  /** says where a link to a slide leads, once the pointer is on it */
  const nameLink = (index: number, e: React.MouseEvent) => {
    const hit = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')
    if (!hit || hit.dataset.href) return
    const { show, jump } = hit.dataset
    const to = linkedSlide(meta, show, jump === undefined ? -1 : Number(jump), index, indexOf(linkedFrom.current))
    if (to === undefined || to < 0) hit.removeAttribute('title')
    else hit.title = str.pptx.slideNumber(meta.firstNumber + to, str.locale)
  }

  const runShapes = async (slide: number, ops: ShapeOp[], selectNew = false, kept: number[] = []) => {
    // (a deck without slides has none to write on)
    if (!ops.length || !meta.slides[slide]) return
    editor.lastCommand.edited()
    const done = sendShapes(slide, ops, selectNew, kept)
    // (a command that waited: the next one goes by what this one made)
    turn.current.mine?.push(done)
    return done
  }

  // Commands behind one that goes on once it is answered (`formatShapes`). They are sent in the order they were given:
  // one that is made of the slide as it is (where a shape is, how high) is made when it is its turn.
  const turn = useRef<{ waiting: number; mine?: Promise<unknown>[] }>({ waiting: 0 })
  /** does `run`, a part of a command, after those before it: what is typed or done meanwhile, Undo and a save wait for it */
  const behind = (run: () => Promise<unknown>) => {
    const t = turn.current
    // (of a command whose turn it is)
    if (t.mine) return void t.mine.push(run())
    t.waiting++
    void editor
      .queue(async () => {
        const mine: Promise<unknown>[] = (t.mine = [])
        try {
          mine.push(run())
        } finally {
          t.mine = undefined
        }
        await Promise.all(mine).catch((e) => console.error('[office-engine]', e))
      })
      .finally(() => t.waiting--)
  }
  /** does `command` when it is its turn, to the shapes that are selected now */
  const inTurn = (command: () => unknown) => {
    const t = turn.current
    if (!t.waiting || t.mine) return void command()
    const sel = selRef.current
    behind(async () => {
      const now = selRef.current
      selRef.current = sel
      command()
      // (unless it selected something itself)
      if (selRef.current === sel) selRef.current = now
    })
  }

  /** boxes sized by a text whose font was on its way, or not sized by it: what it took then, to be looked at again */
  const early = useRef<{ part: string; key: string; w: number; h: number; took: TextSize }[]>([])
  const fontsAwaited = useRef(false)
  /** the texts (slide and shape) typed in as they looked before a format that came through meanwhile: measured so, too */
  const restyled = useRef(new Set<string>())
  const note = (part: string, tops: number[], took: (el: Growing) => TextSize | undefined) => {
    for (const el of growing(modelOf(slideAt(part)), tops)) {
      const size = took(el)
      if (size) early.current = [...early.current.slice(-99), { part, key: textKey(el.text), w: el.box.w, h: el.box.h, took: size }]
    }
    if (fontsAwaited.current || !early.current.length) return
    fontsAwaited.current = true
    void docOf(scrollRef.current).fonts.ready.then(() => {
      fontsAwaited.current = false
      lookAgain()
    })
  }
  /** the boxes that are still as they were sized without their font get the size the text takes with it, in the step they are of */
  const lookAgain = () => {
    for (const part of new Set(early.current.map((x) => x.part)))
      behind(() => fitBoxes(part, (el) => early.current.find((x) => x.part === part && x.key === textKey(el.text) && Math.abs(x.w - el.box.w) < 0.5 && Math.abs(x.h - el.box.h) < 0.5)?.took))
  }
  /**
   * Gives the shapes of slide `part` that grow to their text the size it takes, where that is another than it was:
   * `was`, the shape as it was before, or what it took (undefined: it is not looked at). A new color moves no line, and
   * a box the file has a little higher or lower keeps its size then.
   */
  const fitBoxes = async (part: string, was: (el: Growing) => Growing | TextSize | undefined) => {
    const at = slideAt(part)
    const model = modelOf(at)
    const host = slidesRef.current
    if (!model || !host || client.closed) return
    const els = growing(model, topsOf(model)).flatMap((el) => (((w) => (w ? [{ el, was: w }] : []))(was(el))))
    if (!els.length) return
    const before = els.flatMap((x) => ('sid' in x.was ? [x.was] : []))
    const { sizes, coming } = textSizes(host, client, model, [...els.map((x) => x.el), ...before])
    const news = els.flatMap(({ el, was }, i) => {
      const size = sizes[i]
      return size && differ(size, 'sid' in was ? sizes[els.length + before.indexOf(was)] : was) ? [{ el, size }] : []
    })
    if (news.length) {
      const tops = [...new Set(news.map((x) => x.el.top))]
      await sendShapes(at, tops.map((top) => ({ op: 'fit', top, sizes: news.filter((x) => x.el.top === top).map((x) => [x.el.sid, x.size]) })))
      // (only now: the text may have been entered while this was on its way)
      if (news.some(({ el }) => el.sid === editor.sid && part === editor.part)) editor.resized()
    }
    if (coming) note(part, els.map((x) => x.el.top), (now) => sizes[els.findIndex((x) => x.el.sid === now.sid)])
  }
  /** how many changes of shapes are not answered yet */
  const sending = useRef(0)
  const sendShapes = async (slide: number, ops: ShapeOp[], selectNew = false, kept: number[] = []) => {
    const were = new Set(selectNew ? modelOf(slide)?.els.map((x) => x.top) : [])
    sending.current++
    try {
      const m = await client.call('pptx.shapes', slide, ops)
      if (!m) return
      putSlide(client, slide, m)
      viewer.setDirty(true)
      syncHist()
      const part = meta.slides[slide]?.path
      if (ops.some((o) => o.op === 'format')) {
        for (const sid of editor.typedIn(part)) restyled.current.add(`${part} ${sid}`)
        // (entered right after the command: the text shows what that gave it)
        if (editor.active && editor.part === part) editor.incoming(m)
      }
      // (a paste or a duplicate says that not all of it came)
      if (m.pasteLeft) setToast(str.pptx.pasteLeft)
      if (selectNew) {
        // (those that were not there: the number of a new shape may be any)
        setActivePath(meta.slides[slide]?.path)
        select(slide, topsOf(m).filter((t) => !were.has(t) || kept.includes(t)))
      }
      return m
    } catch (err) {
      console.error('[office-engine]', err)
      if ((err as Error).name === 'TooLargeToShare') setToast(str.pptx.pasteTooLargeToShare)
    } finally {
      sending.current--
    }
  }

  /** what the text of shape `top` takes in the box `to`, when it grows to its text and gets another width there */
  const sizeIn = (slide: number, top: number, was: Box, to: Box) => {
    const el = to.w !== was.w && !modelOf(slide)?.groups?.[top] ? growing(modelOf(slide), [top])[0] : undefined
    if (!el?.text.wrap || !slidesRef.current) return undefined
    const { sizes, coming } = textSizes(slidesRef.current, client, modelOf(slide)!, [{ ...el, box: to }])
    return sizes[0] && { size: sizes[0], coming }
  }

  /** the shapes `tops` put into the boxes `to`, in one step; a table resized takes its rows with it */
  const place = async (slide: number, tops: number[], was: Box[], to: Box[]) => {
    const part = meta.slides[slide]?.path
    const texts = tops.map((top, i) => sizeIn(slide, top, was[i], to[i]))
    const ops = tops.map((top, i): ShapeOp => {
      const { box, rows } = sizedTable(slide, top, was[i], to[i])
      return { op: 'xfrm', top, box, ...(rows ? { rows } : {}), ...(texts[i] ? { size: texts[i].size } : {}) }
    })
    if ((await runShapes(slide, ops)) && texts.some((x) => x?.coming)) note(part, tops, (el) => texts[tops.indexOf(el.top)]?.size)
  }

  /** of the shapes `tops`, those that `to` puts somewhere else, in one step */
  const moveTo = (slide: number, tops: number[], was: Box[], to: Box[]) => {
    const moved = tops.map((_, i) => i).filter((i) => Math.abs(to[i].x - was[i].x) > 0.001 || Math.abs(to[i].y - was[i].y) > 0.001)
    void place(slide, moved.map((i) => tops[i]), moved.map((i) => was[i]), moved.map((i) => to[i]))
  }

  useEffect(() => {
    if (!drag) return
    const only = drag.tops.length === 1 ? drag.tops[0] : undefined
    const model = only === undefined ? undefined : modelOf(drag.slide)
    const picture = !model?.groups?.[only!] && model?.els.find((x) => x.top === only)?.t === 'pic'
    const flips = only !== undefined && takes(model, only).turn
    const dragged = (b: Box, e: PointerEvent, dx: number, dy: number): Box => {
      if (drag.mode === 'move') return { ...b, x: b.x + dx, y: b.y + dy }
      if (drag.mode === 'rotate') {
        const [cx, cy] = drag.at!
        const angle = (x: number, y: number) => (Math.atan2(y - cy, x - cx) * 180) / Math.PI
        return turnBox(b, angle(e.clientX, e.clientY) - angle(drag.sx, drag.sy), e.shiftKey ? 15 : 1)
      }
      // a corner keeps the proportions of a picture unless Shift is held, of another shape while it is
      return resizeBox(b, drag.mode, ...alongBox(b.rot, dx, dy), picture && b.w && b.h ? !e.shiftKey : e.shiftKey, flips)
    }
    const move = (e: PointerEvent) => {
      let dx = (e.clientX - drag.sx) / scale
      let dy = (e.clientY - drag.sy) / scale
      const moved = drag.moved || Math.abs(e.clientX - drag.sx) + Math.abs(e.clientY - drag.sy) > 3
      // (with Shift a move stays level or upright)
      if (drag.mode === 'move' && e.shiftKey) {
        if (Math.abs(dx) >= Math.abs(dy)) dy = 0
        else dx = 0
      }
      setDrag({ ...drag, moved, cur: moved ? drag.boxes.map((b) => dragged(b, e, dx, dy)) : drag.boxes })
    }
    const cancel = () => setDrag(null)
    const up = (e: PointerEvent) => {
      const d = drag
      setDrag(null)
      if (d.moved && d.mode === 'move' && copyDrag(e)) {
        const dx = d.cur[0].x - d.boxes[0].x
        const dy = d.cur[0].y - d.boxes[0].y
        inTurn(() => runShapes(d.slide, targetsOf(modelOf(d.slide), d.tops).map((top) => ({ op: 'duplicate', top, dx, dy })), true))
      } else if (d.moved) inTurn(() => {
        // (a box that got its size while it was dragged keeps that: it is moved, or turned, as it is now)
        const now = d.mode === 'move' || d.mode === 'rotate' ? d.tops.map((t, i) => boxAt(d.slide, t) ?? d.boxes[i]) : d.boxes
        void place(d.slide, d.tops, now, now === d.boxes ? d.cur : now.map((b, i) => ({ ...b, x: b.x + d.cur[i].x - d.boxes[i].x, y: b.y + d.cur[i].y - d.boxes[i].y, rot: d.cur[i].rot })))
      })
      else if (d.mode === 'move') clicked(d)
    }
    // Escape puts the shapes back (with Shift too, which keeps the proportions of a resize). In capture and no further:
    // it is not also the key that lets the selection go, ends a text or closes a dialog the viewer is in
    const key = (e: KeyboardEvent) => {
      if (e.key !== 'Escape' || e.ctrlKey || e.metaKey || e.altKey) return
      e.preventDefault()
      e.stopPropagation()
      setDrag(null)
    }
    const win = winOf(scrollRef.current)
    win.addEventListener('pointermove', move)
    win.addEventListener('pointerup', up, { once: true })
    // (a touch the browser takes over to scroll)
    win.addEventListener('pointercancel', cancel)
    win.addEventListener('keydown', key, true)
    return () => {
      win.removeEventListener('pointermove', move)
      win.removeEventListener('pointerup', up)
      win.removeEventListener('pointercancel', cancel)
      win.removeEventListener('keydown', key, true)
    }
  })

  useEffect(() => {
    if (!band) return
    const frame = slidesRef.current?.querySelector(`.de-slide-frame[data-slide="${band.slide + 1}"]`)
    const move = (e: MouseEvent) => {
      if (!frame) return
      const { x, y } = onSlide(frame, e)
      const next = { ...band, x1: x, y1: y }
      setBand(next)
    }
    const up = () => {
      setBand(null)
      const inside = shapesIn(modelOf(band.slide), rectOf(band), (t) => boxAt(band.slide, t))
      select(band.slide, [...band.base.filter((t) => !inside.includes(t)), ...inside])
    }
    const key = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return
      e.preventDefault()
      e.stopPropagation()
      setBand(null)
    }
    const win = winOf(scrollRef.current)
    win.addEventListener('mousemove', move)
    win.addEventListener('mouseup', up, { once: true })
    win.addEventListener('keydown', key, true)
    return () => {
      win.removeEventListener('mousemove', move)
      win.removeEventListener('mouseup', up)
      win.removeEventListener('keydown', key, true)
    }
  })

  // (a picker answers later: the presentation may be read-only by then)
  const editableNow = useLatest(viewer.editable)
  /** `dropped`: a picture given as it is, and where on the slide its middle goes (else one is picked, in the middle) */
  const insert = async (kind: ShapeKind, at?: number, dropped?: { file: File; to?: { x: number; y: number } }) => {
    let slide = at ?? selected?.slide ?? current
    // (a picture is picked and read meanwhile: the slide is told by its part, wherever it is by then)
    const path = meta.slides[slide]?.path
    const w = kind === 'text' ? meta.w * 0.4 : kind === 'line' ? meta.w * 0.25 : meta.w * 0.2
    const h = kind === 'text' ? meta.h * 0.1 : kind === 'line' ? 0 : meta.w * 0.2
    let box: Box = { x: (meta.w - w) / 2, y: (meta.h - h) / 2, w, h }
    let rid: string | undefined
    if (kind === 'image') {
      const f = dropped?.file ?? (await pickFiles('image/*', false))[0]
      if (!f || !editableNow.current) return
      // (one that cannot be put in is said, and the others of a drop go on)
      const picture = await officePicture(f, client.info).then(
        async (p) => {
          if (!editableNow.current || (slide = indexOf(path)) < 0) return null
          return { ...p, rid: await client.call('pptx.image', slide, p.bytes, p.ext, p.svg) }
        },
      ).catch((e) => {
        console.warn('[office-engine] picture not inserted', e)
        const format = refusedFormat(e, f)
        if (format) setToast(str.edit.pictureRefused(format))
        return null
      })
      if (!picture) return
      rid = picture.rid
      const dims = picture.size ?? (await new Promise<{ w: number; h: number }>((res) => {
        const img = new Image()
        const url = URL.createObjectURL(f)
        // (the address holds the picture's bytes until it is let go: once its size is read)
        img.onload = () => (URL.revokeObjectURL(url), res({ w: img.naturalWidth, h: img.naturalHeight }))
        img.onerror = () => (URL.revokeObjectURL(url), res({ w: 400, h: 300 }))
        img.src = url
      }))
      // (its size on paper, as PowerPoint takes it, fitted to the slide)
      const k = Math.min(1, meta.w / dims.w, meta.h / dims.h)
      const [bw, bh] = [dims.w * k, dims.h * k]
      const to = dropped?.to
      // (kept on the slide, whole)
      const x = to ? Math.max(0, Math.min(to.x - bw / 2, meta.w - bw)) : (meta.w - bw) / 2
      const y = to ? Math.max(0, Math.min(to.y - bh / 2, meta.h - bh)) : (meta.h - bh) / 2
      box = { x, y, w: bw, h: bh }
      if ((slide = indexOf(path)) < 0) return
    }
    await arrive(slide, { op: 'insert', kind, box, rid, text: kind === 'text' ? 'Text' : undefined })
  }

  /**
   * Puts in a new shape, behind the text being edited, which ends. When it is there it is selected and takes what was
   * typed since: arrow keys, Delete, ⌘D and typing act on it right away. Where the user went on elsewhere meanwhile
   * (another text or shape, another slide, the list of slides), it only takes what was typed for it.
   */
  const arrive = async (slide: number, op: Extract<ShapeOp, { op: 'insert' }>) => {
    const path = meta.slides[slide]?.path
    if (!path) return
    const was = selRef.current
    const wasOn = was && meta.slides[was.slide]?.path
    // (what an input method is composing in the text is put in first, by the focus that leaves it)
    if (editor.active) flushSync(() => scrollRef.current?.focus({ preventScroll: true }))
    stopEditing()
    const mine: Coming = { id: Math.random(), path, box: op.box }
    // (drawn at once: the next key finds the field)
    flushSync(() => {
      setActivePath(path)
      select(slide, [])
      setComing((all) => [...all, mine])
    })
    mine.field?.focus({ preventScroll: true })
    const view = lookedAt.current.path
    const elsewhere = () => editor.active || !!selRef.current || lookedAt.current.path !== view || !!listRef.current?.contains(focused()) || comingNow.current.at(-1) !== mine
    /** its field has the keyboard, or nobody has (the Save of the bar takes it out, to end a composition) */
    const typedHere = () => focused() === mine.field || nobodyFocused(scrollRef.current)
    /** its field goes, `then` is done with it, and the keyboard it had stays with the slides */
    const leave = (then: () => void) => {
      const had = typedHere()
      flushSync(() => {
        setComing((all) => all.filter((x) => x !== mine))
        then()
      })
      if (had && !editor.active) (typeRef.current ?? scrollRef.current)?.focus({ preventScroll: true })
    }

    /** it is there, as `top` (`sid`: with a text) */
    const take = async (top: number, sid: number | undefined) => {
      let at = indexOf(path)
      // (the slides were changed in the room while a word was composed: this one is not read again yet)
      if (at >= 0 && !modelOf(at)) {
        const m = await client.call('pptx.slide', at)
        if ((at = indexOf(path)) >= 0 && !modelOf(at)) putSlide(client, at, { ...m, index: at })
      }
      const el = modelOf(at)?.els.find((x) => (sid === undefined ? x.top === top : x.t === 'shape' && x.sid === sid))
      const { field } = mine
      const body = el?.t === 'shape' && editableNow.current ? el.text : undefined
      const text = (body && field?.value) || ''
      const here = !elsewhere()
      const typing = here && typedHere()
      // (a place in the field is one in its text: a line is a paragraph)
      const place = (o = 0) => {
        const lines = text.slice(0, o).split('\n')
        return { pa: String(lines.length - 1), o: lines[lines.length - 1].length }
      }
      const caret = { a: place(field?.selectionStart), f: place(field?.selectionEnd) }
      leave(() => {
        if (here && el) select(at, [el.top ?? top])
        // (all of the text of a new text box is selected: what is typed replaces it)
        if (!typing || !(text || (body && op.text)) || !enterText() || !text) return
        opInsert(editor, editor.pendingSel!, text, { label: 'type' })
        editor.pendingSel = caret
      })
      if (typing || !text || !body || sid === undefined) return
      const [first] = body.paras
      const specs = text.split('\n').map((text) => ({ k: first?.k, runs: [{ text, src: first?.runs[0]?.src }] }))
      await client.call('pptx.setText', at, sid, specs).then((m) => m && putSlide(client, at, m), (e) => console.error('[office-engine]', e))
      syncHist()
    }

    await editor.queue(async () => {
      const at = indexOf(path)
      const were = new Set(modelOf(at)?.els.map((x) => x.top))
      const el = (await runShapes(at, [op]))?.els.filter((x) => !were.has(x.top)).at(-1)
      if (el?.top === undefined) {
        const back = was && !elsewhere() && meta.slides[was.slide]?.path === wasOn
        return leave(() => back && select(was.slide, was.tops))
      }
      const { field } = mine
      const [top, sid] = [el.top, el.t === 'shape' ? el.sid : undefined]
      // (what an input method is composing in the field is taken when it ends; nothing waits for that)
      if (field && sid !== undefined && mine.composing && focused() === field) field.addEventListener('compositionend', () => setTimeout(() => void take(top, sid)), { once: true })
      else await take(top, sid)
    })
  }

  /** pictures dropped on the view: on the slide under the point, else on the one in view; each a step off the last */
  const dropPictures = async (files: File[], at: { x: number; y: number }) => {
    const frame = Array.from(slidesRef.current?.querySelectorAll<HTMLElement>('[data-slide]') ?? []).find((el) => {
      const r = el.getBoundingClientRect()
      return at.x >= r.left && at.x <= r.right && at.y >= r.top && at.y <= r.bottom
    })
    const slide = frame ? Number(frame.dataset.slide) - 1 : current
    const r = frame?.getBoundingClientRect()
    stopEditing()
    const path = meta.slides[slide]?.path
    for (const [i, file] of files.entries()) if (indexOf(path) >= 0) await insert('image', indexOf(path), { file, to: r && { x: (at.x - r.left) / scale + i * 16, y: (at.y - r.top) / scale + i * 16 } })
  }
  useDropPictures(viewer.editable ? dropPictures : undefined)
  useEffect(() => {
    if (!viewer.editable) setCtxMenu(null)
  }, [viewer.editable])

  const slideAction = async (op: SlideOp, goTo?: number) => {
    editor.lastCommand.edited()
    // text typed a moment ago is written first: it is the older edit, and is written by the number its slide has now.
    // Refused, it waits to be sent again: until it is written or given up the slides keep their numbers.
    try {
      await settleText()
    } catch (err) {
      console.error('[office-engine] slides not changed: text not written', err)
      return
    }
    select(0, [])
    const next = await client.call('pptx.slides', op)
    Object.assign(meta, next)
    cmRef.current?.changed()
    resetSlides(client)
    viewer.setDirty(true)
    // the slide list changes go through the same undo as shape edits
    syncHist()
    goNext.current = goTo
    setSlidesVer((v) => v + 1)
  }
  // (once the new list is drawn: before, the view cannot be scrolled to a slide added at the end)
  const goNext = useRef<number>(undefined)
  useLayoutEffect(() => {
    const to = goNext.current
    goNext.current = undefined
    if (to !== undefined) go(to)
  }, [slidesVer]) // eslint-disable-line react-hooks/exhaustive-deps

  /** Undos and Redos asked and not answered: until then the history is not known */
  const undoing = useRef(0)
  const undoShapes = async (redo: boolean) => {
    // text typed a moment ago is written first: it is the newest edit
    undoing.current++
    const inText = editor.active
    await editor.flush().catch(() => undefined)
    // (typed for a shape that was on its way: it is there now, its text open, and takes the letters back itself)
    if (!inText && editor.active) {
      undoing.current--
      return redo ? editor.redo() : editor.undo()
    }
    const r = await client.call('pptx.undo', redo).finally(() => undoing.current--)
    syncHist()
    if (!r) return
    if (r.meta) {
      // the slide list changed: every slide is read again
      stopEditing()
      Object.assign(meta, r.meta)
      cmRef.current?.changed()
      resetSlides(client)
      setSlidesVer((v) => v + 1)
    }
    // (the first slide of an empty deck taken back)
    if (!r.model) return void viewer.setDirty(true)
    putSlide(client, r.index, r.model)
    viewer.setDirty(true)
    if (early.current.length && !fontsAwaited.current) lookAgain()
    // the selection stays while its slide and its shapes do: the arrow keys go on moving them
    const was = selRef.current
    const kept = !r.meta && was?.slide === r.index ? targetsOf(r.model, was.tops) : []
    if (kept.length && shows(r.index)) return select(r.index, kept)
    select(r.index, [])
    go(r.index)
    select(r.index, kept)
  }

  const slideCmd = (kind: SlideCmd, i = current) => editor.lastCommand.command(() => commands.current.slide(kind), () => slideDo(kind, i))
  const slideDo = (kind: SlideCmd, i: number) => {
    if (kind === 'add') void slideAction({ op: 'add', after: meta.count ? i : -1 }, meta.count ? i + 1 : 0)
    else if (kind === 'duplicate') void slideAction({ op: 'duplicate', index: i }, i + 1)
    else if (kind === 'delete')
      void slideAction({ op: 'delete', index: i }, Math.max(0, i - 1)).then(() => {
        // (deleted by a menu or a button, the keyboard may be nowhere: with one slide left there is no list to have it)
        const at = focused()
        if (meta.count === 1 && (!at || at === docOf(scrollRef.current).body || rootRef.current?.contains(at))) scrollRef.current?.focus({ preventScroll: true })
      })
    else if (kind === 'up') i > 0 && void slideAction({ op: 'move', from: i, to: i - 1 }, i - 1)
    else if (kind === 'down') i < meta.count - 1 && void slideAction({ op: 'move', from: i, to: i + 1 }, i + 1)
    else if (kind === 'hide') void slideAction({ op: 'hide', index: i, hidden: !modelOf(i)?.hidden }, i)
  }

  // menus act on the shapes that were right-clicked even before React re-renders
  const selRef = useRef(selected)
  selRef.current = selected
  /** what a command goes to: the selected shapes, in drawing order (none: there is nothing for it to do) */
  const targets = (): Picked | null => {
    const sel = selRef.current
    const tops = sel ? targetsOf(modelOf(sel.slide), sel.tops) : []
    return sel && tops.length ? { slide: sel.slide, tops } : null
  }
  /** what the commands can do with the elements `tops` of a slide: with any of them */
  const can = ({ slide, tops }: Picked) => {
    const each = tops.map((t) => takes(modelOf(slide), t))
    return { fill: each.some((c) => c.fill), line: each.some((c) => c.line), turn: each.some((c) => c.turn), texts: each.flatMap((c) => c.texts) }
  }
  /** runs on each of the selected shapes what `op` says of it, in one step */
  const onEach = (op: (top: number, slide: number) => ShapeOp | undefined, selectNew = false) => {
    const sel = targets()
    if (sel) void runShapes(sel.slide, sel.tops.flatMap((t) => op(t, sel.slide) ?? []), selectNew)
  }
  const shapeCmd = {
    background: (color: string | null) => void runShapes(current, [{ op: 'bg', color }]),
    arrange: (to: Arrange) => {
      const sel = targets()
      if (sel) void runShapes(sel.slide, orderOps(modelOf(sel.slide), sel.tops, to))
    },
    duplicate: () => onEach((top) => ({ op: 'duplicate', top }), true),
    remove: () => {
      const sel = targets()
      if (!sel) return
      select(0, [])
      const path = meta.slides[sel.slide]?.path
      // (the empty placeholders that stay are selected, for the next Delete to take them: not when the person has gone on)
      void runShapes(sel.slide, sel.tops.map((top) => ({ op: 'delete', top }))).then((m) => {
        if (m?.left && !selRef.current && !editor.active && lookedAt.current.path === path) select(lookedAt.current.index, m.left)
      })
    },
    fill: (color: string | null) => onEach((top) => ({ op: 'fill', top, color })),
    line: (p: { color?: string | null; w?: number; dash?: string }) => onEach((top) => ({ op: 'line', top, ...p })),
    rotate: (k: Rotate) =>
      onEach((top, slide) => {
        const box = boxOf(modelOf(slide), top)
        if (!box || !takes(modelOf(slide), top).turn) return
        return { op: 'xfrm', top, box: k === 'flipH' || k === 'flipV' ? flipBox(box, k) : { ...box, rot: (box.rot ?? 0) + (k === 'cw' ? 90 : -90) } }
      }),
    align: (k: AlignTo | 'both') => {
      const sel = targets()
      if (!sel) return
      const was = sel.tops.map((t) => boxAt(sel.slide, t)!)
      const slide = { x: 0, y: 0, w: meta.w, h: meta.h }
      // (centered on the slide: several as one, as they stand to each other)
      const all = bounds(was)
      const to = k === 'both' ? was.map((b) => ({ ...b, x: b.x + (meta.w - all.w) / 2 - all.x, y: b.y + (meta.h - all.h) / 2 - all.y })) : aligned(was, k, slide)
      moveTo(sel.slide, sel.tops, was, to)
    },
    distribute: (side: 'x' | 'y') => {
      const sel = targets()
      if (!sel) return
      const was = sel.tops.map((t) => boxAt(sel.slide, t)!)
      moveTo(sel.slide, sel.tops, was, distributed(was, side))
    },
    group: () => {
      const sel = targets()
      if (sel && canGroup(modelOf(sel.slide), sel.tops)) void runShapes(sel.slide, [{ op: 'group', tops: sel.tops }], true)
    },
    ungroup: () => {
      const sel = targets()
      if (!sel) return
      const groups = groupsIn(modelOf(sel.slide), sel.tops)
      if (!groups.length) return
      // (what else was selected stays selected, with what the groups held)
      const kept = sel.tops.filter((t) => !groups.includes(t))
      void runShapes(sel.slide, groups.map((top) => ({ op: 'ungroup', top })), true, kept)
    },
    anchor: (a: 't' | 'ctr' | 'b') => {
      if (editor.active && editor.body) {
        if (a === editor.body.anchor) return
        editor.body = { ...editor.body, anchor: a }
        const [slide, sid, cell] = [editor.slide, editor.sid, editor.cell]
        const part = editor.part
        editor.apart(() => {
          const at = part ? meta.slides.findIndex((s) => s.path === part) : slide
          return at < 0 ? undefined : runShapes(at, [{ op: 'anchor', sid, anchor: a, ...(cell ? { cell } : {}) }])
        })
        bump()
        return
      }
      const sel = targets()
      // (of a group every text box it holds, in one step)
      const sids = sel ? can(sel).texts : []
      if (sel && sids.length) void runShapes(sel.slide, sids.map((sid) => ({ op: 'anchor', sid, anchor: a })))
    },
  }

  // what F4 does again, by the commands as they are when it is pressed, and only where the toolbar offers them
  const offers = (name: keyof typeof shapeCmd) => {
    // (with a text open the toolbar offers no command of the shape but these: Delete there is a letter's)
    if (editor.active) return name === 'anchor' || name === 'background'
    // (nor a fill or a border where no selected element takes one: the button is off)
    const sel = targets()
    return name === 'fill' || name === 'line' ? !!sel && can(sel)[name] : true
  }
  const commands = useRef({ shape: shapeCmd, slide: slideCmd, offers })
  for (const name of Object.keys(shapeCmd) as (keyof typeof shapeCmd)[]) {
    const run = shapeCmd[name] as (...a: unknown[]) => void
    ;(shapeCmd as Record<typeof name, unknown>)[name] = (...a: unknown[]) =>
      inTurn(() =>
        editor.lastCommand.command(
          () => void (commands.current.offers(name) && (commands.current.shape[name] as (...a: unknown[]) => void)(...a)),
          () => run(...a),
        ),
      )
  }
  commands.current = { shape: shapeCmd, slide: slideCmd, offers }
  /**
   * A command of the text, to all the text of the selected shapes. Those that grow to their text get the size it takes
   * then: read back and measured, as a part of the same step. What else is done waits for that (`inTurn`).
   */
  const formatShapes = ({ slide, tops }: Picked, o: Omit<TextOp, 'letters'>) => {
    const ops = tops.flatMap((top) => (textsIn(modelOf(slide), top).length ? [{ op: 'format' as const, top, ...o }] : []))
    if (!growing(modelOf(slide), tops).length) return void runShapes(slide, ops)
    const part = meta.slides[slide].path
    editor.lastCommand.edited()
    behind(async () => {
      const at = slideAt(part)
      const was = growing(modelOf(at), tops)
      if (at >= 0 && (await sendShapes(at, ops))) await fitBoxes(part, (now) => was.find((e) => e.sid === now.sid))
    })
  }
  const onWords = (o: TextOp) =>
    !o.letters &&
    inTurn(() =>
      editor.lastCommand.command((on) => on.words(o), () => {
        const sel = targets()
        if (sel) formatShapes(sel, o)
      }),
    )
  const now = useRef<PptxNow>({ words: () => {} })
  now.current = {
    words: (o) => {
      if (!editor.active) return targets() ? onWords(o) : undefined
      editor.apply(o)
    },
  }
  /** F4, and Ctrl+Y: what was undone is brought back, else the last command is done again */
  const again = () => {
    if (!viewer.editable) return
    if (!(editor.active && editor.typed) && (hist.redo > 0 || undoing.current)) {
      if (editor.active) editor.redo()
      else void undoShapes(true)
    } else editor.lastCommand.repeat({ words: (o) => now.current.words(o) })
  }
  useEffect(() => void (editor.onAgain = again))

  /** the text of the selected shapes, as the toolbar shows and changes it */
  const words = (): { cmds: TextCommands; st: ReturnType<typeof formatOf> } | null => {
    const sel = targets()
    if (!sel || editor.active || !viewer.editable) return null
    const bodies = sel.tops.flatMap((t) => textsIn(modelOf(sel.slide), t))
    if (!bodies.length) return null
    const st = formatOf(bodies)
    return { st, cmds: shapeText(st, onWords) }
  }

  // ---- layouts ----
  const [layouts, setLayouts] = useState<{ layouts: LayoutInfo[]; current?: string }>()
  const currentModel = modelOf(current)
  useEffect(() => {
    if (!viewer.editable) return
    let stale = false
    client.call('pptx.layouts', current).then(
      (l) => !stale && setLayouts(l),
      (err: unknown) => console.error('[office-engine]', err),
    )
    return () => void (stale = true)
  }, [client, current, currentModel, slidesVer, viewer.editable]) // eslint-disable-line react-hooks/exhaustive-deps
  const setLayout = async (layout: string) => {
    const part = meta.slides[current]?.path
    // (text typed a moment ago is written first, into the shapes as they are)
    await settleText().catch(() => undefined)
    const at = slideAt(part!)
    if (at < 0) return
    select(0, [])
    await runShapes(at, [{ op: 'layout', layout }])
  }

  // ---- the clipboard ----
  const viewId = useRef(Math.random().toString(36).slice(2))
  /** what the clipboard would get of the shapes selected, read ahead of the key (a copy event waits for nothing) */
  const clipRead = useRef<{ key: string; model: SlideModel | undefined; clip: Promise<ShapeClip | null>; value?: ShapeClip | null }>(undefined)
  const clipOf = ({ slide, tops }: Picked) => {
    const key = `${meta.slides[slide]?.path} ${tops.join(' ')}`
    const model = modelOf(slide)
    let read = clipRead.current
    // (a change still on its way: read when it is there, and nothing older is taken for it)
    const waits = turn.current.waiting > 0 || sending.current > 0
    if (read?.key === key && read.model === model && !waits) return read
    const next: NonNullable<typeof read> = { key, model, clip: (waits ? editor.flush().then(() => client.call('pptx.copy', slide, tops)) : client.call('pptx.copy', slide, tops)).catch((err: unknown) => (console.error('[office-engine]', err), null)) }
    void next.clip.then((v) => (next.value = v))
    return (clipRead.current = next)
  }
  const selectedModel = selected ? modelOf(selected.slide) : undefined
  useEffect(() => {
    if (!selected || editor.active) return
    // (at once: a Cut takes only what is read; a selection a key moves on within the same moment is not read)
    const timer = setTimeout(() => {
      const sel = targets()
      if (sel) clipOf(sel)
    }, 0)
    return () => clearTimeout(timer)
  }, [selected, selectedModel]) // eslint-disable-line react-hooks/exhaustive-deps

  const slideAt = (part: string) => meta.slides.findIndex((s) => s.path === part)
  const pictureAt = (slide: number) => (top: number) => slidesRef.current?.querySelector<HTMLImageElement>(`[data-slide="${slide + 1}"] .de-el[data-top="${top}"] img[data-oe-frame]`) ?? null
  const copyShapes = (e: React.ClipboardEvent, cut: boolean): boolean => {
    const sel = editor.active || e.defaultPrevented ? null : targets()
    if (!sel) return false
    const part = meta.slides[sel.slide].path
    const read = clipOf(sel)
    if (!cut || !viewer.editable) {
      writeShapes(e.clipboardData, `${viewId.current} ${part}`, read.clip, read.value, modelOf(sel.slide), sel.tops, pictureAt(sel.slide))
      e.preventDefault()
      return true
    }
    // Nothing is taken off the slide that did not get onto the clipboard, and a copy event waits for nothing: before
    // the shapes are read (or when they are too much) the slide and the clipboard stay as they are
    const clip = read.value
    if (!clip) {
      setToast(clip === null ? str.pptx.cutTooBig : str.pptx.cutNotReady)
      return true
    }
    // what a paste could not bring back whole stays, and is said
    const stays = new Set(clip.stays?.map(([, top]) => top))
    const gone = sel.tops.filter((t) => !stays.has(t))
    const left = new Set(clip.stays?.map(([i]) => i))
    const held = gone.length && left.size ? { ...clip, shapes: clip.shapes.filter((_, i) => !left.has(i)), stays: undefined } : clip
    // (what was cut goes back where it was)
    writeShapes(e.clipboardData, '', Promise.resolve(held), held, modelOf(sel.slide), gone.length ? gone : sel.tops, pictureAt(sel.slide))
    e.preventDefault()
    if (stays.size) setToast(str.pptx.cutStayed(sel.tops.length - gone.length))
    if (gone.length) {
      select(sel.slide, [...stays])
      void runShapes(sel.slide, gone.map((top) => ({ op: 'delete', top })))
    }
    return true
  }
  /** how often each copy was pasted on each slide: each one a little further on */
  const pastes = useRef(new Map<string, number>())
  const pasteShapes = (e: React.ClipboardEvent) => {
    if (e.defaultPrevented || editor.active || !viewer.editable) return
    const got = readShapes(e.clipboardData)
    if (!got) {
      // (text pasted while a shape is only selected does nothing: the typing field would take it as typed)
      if (e.target === typeRef.current) e.preventDefault()
      return
    }
    e.preventDefault()
    const slide = selRef.current?.slide ?? current
    const part = meta.slides[slide]?.path
    const count = `${got.token} ${part}`
    const n = (pastes.current.get(count) ?? 0) + (got.at === `${viewId.current} ${part}` ? 1 : 0)
    pastes.current.set(count, (pastes.current.get(count) ?? 0) + 1)
    void got.clip.then(async (clip) => {
      const at = slideAt(part!)
      if (at < 0) return
      // (what was copied before it was read is in the page it was copied in only; what is too much is nowhere)
      if (!clip) return setToast(str.pptx.pasteNothing)
      setActivePath(part)
      inTurn(() => runShapes(slideAt(part!), [{ op: 'paste', clip, dx: 16 * n, dy: 16 * n }], true))
    })
  }
  /** Cut and Copy of a menu: as the keys do, by the events of the slides */
  const clipCommand = (what: 'cut' | 'copy') => {
    scrollRef.current?.focus({ preventScroll: true })
    docOf(scrollRef.current).execCommand(what)
  }

  // ---- the slide list ----
  const listRef = useRef<HTMLDivElement>(null)
  /** the list had the keyboard when React let go of it: asked while its node is still in the page */
  const listHadFocus = useRef(false)
  /** the slide copied or cut in the list; `token` is what the clipboard holds of it */
  const slideClip = useRef<{ token: string; part: string; cut: boolean }>(undefined)
  const dragSlide = useRef<number>(undefined)
  const [dropAt, setDropAt] = useState<number>()
  const pickSlide = (i: number) => {
    stopEditing()
    select(0, [])
    go(i)
  }
  /** slide `from` to stand where the gap `gap` is (0: before the first) */
  const moveSlide = (from: number, gap: number) => {
    const to = gap > from ? gap - 1 : gap
    if (to !== from) void slideAction({ op: 'move', from, to }, to)
  }
  const copySlide = (e: React.ClipboardEvent, cut: boolean) => {
    if (e.defaultPrevented) return
    const part = meta.slides[current]?.path
    if (!part) return
    const token = Math.random().toString(36).slice(2)
    slideClip.current = { token, part, cut: cut && viewer.editable }
    e.clipboardData.setData(SLIDE, token)
    e.clipboardData.setData('text/plain', modelOf(current)?.title ?? '')
    e.preventDefault()
  }
  const pasteSlide = (e: React.ClipboardEvent) => {
    const held = slideClip.current
    if (!viewer.editable || !held || e.clipboardData.getData(SLIDE) !== held.token) return pasteShapes(e)
    e.preventDefault()
    const from = slideAt(held.part)
    if (from < 0) return
    if (held.cut) {
      // (moved once: a paste after that is a copy)
      held.cut = false
      moveSlide(from, current + 1)
    } else void slideAction({ op: 'duplicate', index: from, after: current }, current + 1)
  }
  const onListKey = (e: React.KeyboardEvent) => {
    // (Tab leaves the list as it leaves any control)
    if (e.defaultPrevented || e.key === 'Tab') return
    const plain = !e.altKey && !e.metaKey && !e.ctrlKey
    const to = e.key === 'ArrowUp' ? current - 1 : e.key === 'ArrowDown' ? current + 1 : e.key === 'Home' ? 0 : e.key === 'End' ? meta.count - 1 : undefined
    if (to !== undefined && plain) pickSlide(Math.max(0, Math.min(meta.count - 1, to)))
    else if (viewer.editable && plain && (e.key === 'Delete' || e.key === 'Backspace')) meta.count > 1 && slideCmd('delete')
    else if (viewer.editable && plain && e.key === 'Enter') slideCmd('add')
    else if (viewer.editable && cmd(e) && keyOf(e) === 'd') slideCmd('duplicate')
    else return onKeyDown(e)
    e.preventDefault()
  }

  const shapeMenu = (): MenuItem[] => [
    ...(cm?.canComment ? [{ label: str.edit.comment, icon: 'commentAdd', hint: commentKeys(str), run: () => cm.start() } as MenuItem] : []),
    { label: str.edit.cut, hint: shortcut('mod+x', str), sep: !!cm?.canComment, run: () => clipCommand('cut') },
    { label: str.edit.copy, hint: shortcut('mod+c', str), run: () => clipCommand('copy') },
    { label: str.pptx.duplicate, icon: 'copy', hint: shortcut('mod+d', str), run: shapeCmd.duplicate },
    { label: str.common.delete, icon: 'trash', hint: str.edit.delKey, run: shapeCmd.remove },
    { label: str.pptx.front, icon: 'front', hint: shortcut('mod+shift+]', str), sep: true, run: () => shapeCmd.arrange('front') },
    { label: str.pptx.forward, hint: shortcut('mod+]', str), run: () => shapeCmd.arrange('forward') },
    { label: str.pptx.backward, hint: shortcut('mod+[', str), run: () => shapeCmd.arrange('backward') },
    { label: str.pptx.back, icon: 'back', hint: shortcut('mod+shift+[', str), run: () => shapeCmd.arrange('back') },
    ...(targets() && targets()!.tops.length > 1
      ? ([{ label: str.pptx.group, hint: shortcut('mod+g', str), sep: true, run: shapeCmd.group, disabled: !canGroup(modelOf(targets()!.slide), targets()!.tops) }] as MenuItem[])
      : []),
    ...(targets() && groupsIn(modelOf(targets()!.slide), targets()!.tops).length
      ? ([{ label: str.pptx.ungroup, hint: shortcut('mod+shift+g', str), sep: targets()!.tops.length === 1, run: shapeCmd.ungroup }] as MenuItem[])
      : []),
    ...(targets() && can(targets()!).turn
      ? ([
          { label: str.pptx.cw, icon: 'rotate', sep: true, run: () => shapeCmd.rotate('cw') },
          { label: str.pptx.ccw, icon: 'rotateCcw', run: () => shapeCmd.rotate('ccw') },
          { label: str.pptx.flipH, icon: 'flipH', run: () => shapeCmd.rotate('flipH') },
          { label: str.pptx.flipV, icon: 'flipV', run: () => shapeCmd.rotate('flipV') },
        ] as MenuItem[])
      : []),
    { label: str.pptx.centerOnSlide, icon: 'alignObj', sep: true, run: () => shapeCmd.align('both') },
  ]
  const slideMenu = (i: number, at?: { x: number; y: number }): MenuItem[] => [
    ...(cm?.canComment ? [{ label: str.edit.comment, icon: 'commentAdd', hint: commentKeys(str), run: () => cm.start((at && commentAt(i, at.x, at.y)) || undefined) } as MenuItem] : []),
    { label: str.pptx.newSlide, icon: 'slideAdd', hint: shortcut('ctrl+m', str), run: () => slideCmd('add', i), sep: !!cm?.canComment },
    { label: str.pptx.duplicateSlide, icon: 'copy', run: () => slideCmd('duplicate', i) },
    { label: str.pptx.deleteSlide, icon: 'trash', run: () => slideCmd('delete', i), disabled: meta.count <= 1 },
    { label: modelOf(i)?.hidden ? str.pptx.showSlide : str.pptx.hideSlide, icon: 'hide', run: () => slideCmd('hide', i) },
    { label: str.pptx.moveUp, icon: 'up', sep: true, run: () => slideCmd('up', i), disabled: i === 0 },
    { label: str.pptx.moveDown, icon: 'down', run: () => slideCmd('down', i), disabled: i >= meta.count - 1 },
    { label: str.pptx.insertTextBox, icon: 'textbox', sep: true, run: () => void insert('text', i) },
    { label: str.edit.imageMenu, icon: 'image', run: () => void insert('image', i) },
    { label: str.pptx.presentFrom, icon: 'play', sep: true, run: () => setPresenting(i) },
  ]

  /**
   * Tab / Shift+Tab: the next / previous shape in drawing order, of the slide of the selection or the one in view. Past
   * the last one (the first) it does what Tab does anywhere: the keyboard is not held in the slides.
   */
  const tabShape = (back: boolean): boolean => {
    const slide = selected?.slide ?? current
    const all = topsOf(modelOf(slide))
    if (!all.length || (!selected && escaped.current)) return false
    const at = selected ? all.indexOf(selected.tops[selected.tops.length - 1]) : -1
    const to = at < 0 ? (back ? all.length - 1 : 0) : at + (back ? -1 : 1)
    if (to < 0 || to >= all.length) {
      // (from the slides, not from the typing field, which goes with the selection)
      scrollRef.current?.focus({ preventScroll: true })
      select(0, [])
      return false
    }
    select(slide, [all[to]])
    setActivePath(meta.slides[slide]?.path)
    return true
  }

  /** an arrow on the selected shapes: moved, or with Shift resized; with Ctrl (⌘) by the fine step */
  const arrowShapes = (dx: number, dy: number, size: boolean, fine: boolean) => {
    const sel = targets()
    if (!sel) return
    const was = sel.tops.map((t) => boxAt(sel.slide, t)!)
    const step = fine ? (size ? MOVE_STEP : FINE_STEP) : size ? SIZE_STEP : MOVE_STEP
    void place(
      sel.slide,
      sel.tops,
      was,
      // (Shift+→ wider, Shift+↑ higher)
      was.map((b) => (size ? resizeBox(b, dx ? 'e' : 's', dx * step, -dy * step, false, false) : { ...b, x: b.x + dx * step, y: b.y + dy * step })),
    )
  }

  const onShapeKey = (e: React.KeyboardEvent) => {
    if (editor.active || !viewer.editable) return false
    const mod = e.metaKey || e.ctrlKey
    if (e.key === 'Tab' && !mod && !e.altKey) {
      if (!tabShape(e.shiftKey)) return false
      e.preventDefault()
      return true
    }
    if (!selected) return false
    // (what an input method composes, and the letters typed, are the field's: see `typed`)
    if (e.target === typeRef.current) {
      if (e.nativeEvent.isComposing || e.key === 'Process') return true
      if (e.key.length === 1 && !mod && !e.altKey) return true
    }
    // (in that field Ctrl/⌘+A is no key of the viewer's)
    if (cmd(e) && keyOf(e) === 'a' && e.target === typeRef.current) {
      select(selected.slide, topsOf(modelOf(selected.slide)))
      e.preventDefault()
      return true
    }
    const k = keyOf(e)
    if (cmd(e) && !e.altKey && (k === 'b' || k === 'i' || k === 'u') && words()) {
      words()!.cmds.toggle(k)
      e.preventDefault()
      return true
    }
    if ((e.key === 'F2' || e.key === 'Enter') && !mod && !e.altKey && !e.shiftKey && enterText()) {
      e.preventDefault()
      return true
    }
    const arrow = ({ ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] } as Record<string, [number, number]>)[e.key]
    // (by the place of the key only where it types nothing that means something else: a German keyboard has + there)
    const at = /^[\p{L}\p{N}+=*-]$/u.test(e.key) ? '' : e.code
    const bracket = e.key === ']' || at === 'BracketRight' ? 1 : e.key === '[' || at === 'BracketLeft' ? -1 : 0
    if (cmd(e) && keyOf(e) === 'd') shapeCmd.duplicate()
    else if (cmd(e) && !e.altKey && keyOf(e) === 'g') (e.shiftKey ? shapeCmd.ungroup : shapeCmd.group)()
    else if (mod && !e.altKey && bracket) shapeCmd.arrange(bracket > 0 ? (e.shiftKey ? 'front' : 'forward') : e.shiftKey ? 'back' : 'backward')
    else if (e.key === 'Delete' || e.key === 'Backspace') shapeCmd.remove()
    else if (arrow && !e.altKey) {
      const size = e.shiftKey
      inTurn(() => arrowShapes(arrow[0], arrow[1], size, mod))
    }
    else if (e.key === 'Escape') {
      select(0, [])
      escaped.current = true
    } else return false
    e.preventDefault()
    return true
  }

  const go = (i: number) => {
    if (!meta.count) return
    const index = Math.max(0, Math.min(meta.count - 1, i))
    if (viewer.editable) activateSlide(index)
    const el = scrollRef.current
    if (!el) return
    el.scrollTop = PAD + index * pitch - Math.max(0, (size.h - slideH) / 2)
    setStood({ path: meta.slides[index].path, y: el.scrollTop })
    // (another size set in the same moment keeps this slide, not the one before)
    if (kept.current) kept.current = { ...kept.current, slide: index, top: PAD + index * pitch - el.scrollTop, pinned: true }
  }

  // ---- controller: zoom, slide, the slides as the outline, undo, slideshow ----
  const { ctl, headless } = viewer
  // slide titles for the outline, read only while a host reads the controller: from the slides' XML in one call
  // once the first slides are shown, then from each slide model an edit puts in the cache
  const observed = useControllerObserved(ctl)
  const [titles, setTitles] = useState<string[]>([])
  // titles edited while the scan reads the file: newer than what it reads, so they win over its answer
  const editedDuringScan = useRef(new Map<number, string>())
  useEffect(() => {
    if (!observed) return
    let live = true
    const timer = setTimeout(() => {
      editedDuringScan.current.clear()
      client
        .call('pptx.titles')
        .then((t) => {
          if (!live) return
          const merged = [...t]
          for (const [i, title] of editedDuringScan.current) if (i < merged.length) merged[i] = title
          setTitles(merged)
        })
        .catch(() => {})
    }, 800)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [observed, client, meta.count, slidesVer])
  useEffect(() => {
    if (!observed) return
    const edits = cacheFor(client).edits
    const on = (i: number, m: SlideModel) => {
      editedDuringScan.current.set(i, m.title ?? '')
      setTitles((t) => (t[i] === (m.title ?? '') ? t : Object.assign([...t], { [i]: m.title ?? '' })))
    }
    edits.add(on)
    return () => {
      edits.delete(on)
    }
  }, [observed, client])
  useEffect(() => {
    ctl?.update({ zoom: { value: zoom, effective: scale } })
  }, [ctl, zoom, scale])
  useEffect(() => {
    ctl?.update({
      page: { current: Math.min(current + 1, meta.count), count: meta.count },
      outline: { kind: 'slides', items: Array.from({ length: meta.count }, (_, i) => ({ id: String(i), title: titles[i] || `${str.pptx.slide} ${meta.firstNumber + i}`, level: 0, current: i === current })) },
    })
  }, [ctl, current, meta.count, titles, str])
  // as the toolbar's buttons: while there is an edit to take back / bring back, or text is being edited (which has its own steps)
  useEffect(() => {
    ctl?.update({ canUndo: viewer.editable && (hist.undo > 0 || editor.active), canRedo: viewer.editable && (hist.redo > 0 || editor.active) })
  })
  const publishedSelection = useRef<Sel | null>(null)
  const publishFormat = useViewCommands(ctl, {
    setZoom,
    goto: (id) => go(Number(id)),
    gotoPage: (n) => go(n - 1),
    undo: () => viewer.editable && (editor.active ? editor.undo() : void undoShapes(false)),
    redo: () => viewer.editable && (editor.active ? editor.redo() : void undoShapes(true)),
    present: () => meta.count && setPresenting(current),
    format: (c) => {
      const sel = publishedSelection.current
      if (viewer.editable && editor.active && sel) editor.input.withFormatSelection(sel, () => applyPptx(editor, c))
      else {
        const w = words()
        if (w) applyPptx(w.cmds, c)
      }
    },
  })
  // formatting reaches text being edited, and all the text of selected shapes
  useEffect(() => {
    if (!ctl) return
    if (!viewer.editable) return publishFormat(null)
    const off = editor.subscribeState((s) => {
      const sel = s && editor.input.formatSelection()
      publishedSelection.current = sel
      const current = sel && editor.state(sel)
      publishFormat(current ? pptxFormat(current) : null)
    })
    return () => {
      off()
      publishedSelection.current = null
      publishFormat(null)
    }
  }, [ctl, editor, viewer.editable, publishFormat])

  const shapeWords = words()
  const shapeFormat = shapeWords ? JSON.stringify(shapeWords.st) : ''
  useEffect(() => {
    if (ctl && !editor.active) publishFormat(shapeWords ? pptxFormat(shapeWords.st) : null)
  }, [ctl, shapeFormat, editor.active]) // eslint-disable-line react-hooks/exhaustive-deps

  // the field that typing on a selected shape goes to takes the focus from the slides, and gives it back
  const typable = viewer.editable && !editor.active && !!textOfSelected()
  // (in a shadow root the document's focus is its host: the root says which element of it has it)
  const focused = () => (scrollRef.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? null
  useEffect(() => {
    const next = coming.at(-1)
    const field = typeRef.current ?? (next?.path === meta.slides[current]?.path ? next?.field : undefined)
    if (field && focused() === scrollRef.current) field.focus({ preventScroll: true })
  })
  // the list of slides goes with the second slide (and in a narrow view): the keyboard it had goes to the slides,
  // where Undo and the keys of the slides are read
  useLayoutEffect(() => {
    if (listHadFocus.current && !listRef.current) scrollRef.current?.focus({ preventScroll: true })
    listHadFocus.current = false
  })
  const hadField = useRef(false)
  useLayoutEffect(() => {
    const at = focused()
    if (hadField.current && !typeRef.current && !editor.active && (!at || at === docOf(scrollRef.current).body)) scrollRef.current?.focus({ preventScroll: true })
    hadField.current = !!typeRef.current
  })

  // ---- comments: a thread points at a point of a slide ----
  const cm = useCommentsCtl()
  // (a comment written here is the last thing done, and none that is done again)
  useEffect(() => cm?.onOwnWrite(() => editor.lastCommand.forget()), [cm, editor])
  cmRef.current = cm
  const cmState = useCommentsState(cm)
  const commentAt = (i: number, x: number, y: number): PendingComment | null => {
    const s = meta.slides[i]
    if (!s) return null
    return { quote: (cm?.t ?? str).pptx.slideNumber(meta.firstNumber + i, (cm?.t ?? str).locale), at: { slide: s.path, x: Math.max(0, Math.min(meta.w - 1, x)), y: Math.max(0, Math.min(meta.h - 1, y)) } }
  }
  const cmLive = useRef({ selected, current, go })
  cmLive.current = { selected, current, go }
  useEffect(() => {
    if (!cm) return
    const slideOf = (t: CommentThread) => {
      const a = t.root.at
      const i = a && 'slide' in a ? meta.slides.findIndex((s) => s.path === a.slide) : -1
      return i >= 0 ? { i, a: a as { slide: string; x: number; y: number } } : null
    }
    cm.setHost({
      kind: 'pptx',
      hint: () => cm.t.pptx.commentHint,
      pending: () => {
        const { selected, current } = cmLive.current
        // the selected shape's top right corner, else the slide's top left
        const box = selected ? boxAt(selected.slide, selected.tops[selected.tops.length - 1]) : undefined
        if (!box || !selected) return commentAt(current, 24, 40)
        const out = commentAt(selected.slide, box.x + box.w, box.y + 28)
        // (and it goes with the shape)
        if (out?.at && 'slide' in out.at) out.at.on = { shape: selected.tops[selected.tops.length - 1], x: out.at.x - box.x, y: out.at.y - box.y }
        return out
      },
      placed: (threads) => {
        const out: (PlacedThread & { k: number[] })[] = []
        for (const t of threads) {
          const x = slideOf(t)
          if (x) out.push({ ...t, quote: cm.t.pptx.slideNumber(meta.firstNumber + x.i, cm.t.locale), k: [x.i, x.a.y, x.a.x] })
        }
        return out.sort((a, b) => a.k[0] - b.k[0] || a.k[1] - b.k[1] || a.k[2] - b.k[2])
      },
      locate: (drafts) => drafts.map((p) => {
        const a = p.at
        const i = a && 'slide' in a ? meta.slides.findIndex((s) => s.path === a.slide) : -1
        return i >= 0 ? { quote: cm.t.pptx.slideNumber(meta.firstNumber + i, cm.t.locale), at: a } : null
      }),
      reveal: (id) => {
        const t = cm.threads().find((x) => x.root.id === id)
        const x = t && slideOf(t)
        if (x) cmLive.current.go(x.i)
      },
    })
    return () => cm.setHost(null)
  }, [cm, meta, slidesVer]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => cm?.touch(), [cm, slidesVer, meta.count])
  const pins = useMemo(() => {
    const out = new Map<string, { id: string; x: number; y: number; who: string; n: number }[]>()
    if (!cm) return out
    for (const t of cm.threads()) {
      const a = t.root.at
      if (!a || !('slide' in a) || (t.root.done && t.root.id !== cmState.active)) continue
      let list = out.get(a.slide)
      if (!list) out.set(a.slide, (list = []))
      list.push({ id: t.root.id, x: a.x, y: a.y, who: t.root.author.initials ?? initialsOf(t.root.author.name), n: t.replies.length })
    }
    return out
  }, [cm, cmState])

  // ---- slideshow keys ----
  // when the show ends the editor is on the slide last shown. The view is still the size the full screen gave it at that
  // moment and takes its own back a little later, so the slide is gone to again while the sizes settle
  const shownLast = useRef<{ slide: number; until: number } | null>(null)
  const endShow = (slide: number) => {
    shownLast.current = { slide, until: performance.now() + 1000 }
    setPresenting(null)
    select(0, [])
  }
  useEffect(() => {
    const to = shownLast.current
    if (presenting !== null || !to || performance.now() > to.until) return
    go(to.slide)
  }, [presenting, pitch, size.h]) // eslint-disable-line react-hooks/exhaustive-deps
  // the keyboard comes back to the slides when the show ends (left on the page, the next F5 would be the browser's)
  const wasPresenting = useRef(false)
  useEffect(() => {
    if (presenting === null && wasPresenting.current) scrollRef.current?.focus({ preventScroll: true })
    wasPresenting.current = presenting !== null
  }, [presenting]) // eslint-disable-line react-hooks/exhaustive-deps
  // F5 from the first slide, Shift+F5 from the current one, wherever the focus is in the viewer (its bar, a toolbar
  // button, a text being typed): in capture, so that the browser never reloads the page on it
  const onF5 = useRef<(e: KeyboardEvent) => void>(undefined)
  onF5.current = (e) => {
    // (with Ctrl, Cmd or Alt the key is the browser's: Ctrl+F5 reloads the page)
    if (e.key !== 'F5' || e.ctrlKey || e.metaKey || e.altKey) return
    e.preventDefault()
    // (a dialog of the viewer keeps the keyboard: no show starts over it)
    if (!meta.count || presenting !== null || (e.target as Element | null)?.closest?.('[role=dialog], [role=alertdialog]')) return
    const from = e.shiftKey ? current : 0
    // the text being typed is written first: the show has it
    stopEditing()
    setPresenting(from)
  }
  useEffect(() => {
    const el = rootRef.current?.closest('.de-root') ?? rootRef.current
    if (!el) return
    const on = (e: Event) => onF5.current?.(e as KeyboardEvent)
    el.addEventListener('keydown', on, true)
    return () => el.removeEventListener('keydown', on, true)
  }, [rootRef])

  const onKeyDown = (e: React.KeyboardEvent) => {
    // already handled by the text editor (e.g. Esc that just left text editing)
    if (editor.active || e.defaultPrevented) return
    // the platform's command key and the letter it is pressed with, on any layout
    const command = cmd(e)
    const k = keyOf(e)
    // The field of a shape on its way has its own use for the keys. The view's are Save, a new slide, those that turn
    // the page, and Undo while nothing is typed; those for a shape do nothing (Enter begins a text: no line of it).
    const own = coming.find((x) => x.field === e.target)?.field
    if (own && e.nativeEvent.isComposing) return
    if (own && !(e.key.startsWith('Page') || newSlideKey(e) || (command && (k === 's' || (k === 'z' && !own.value))))) {
      // (Home and End scroll the slides from an empty field, on a Mac from any: they move the caret of its text only)
      if (((e.key === 'Home' || e.key === 'End') && (!own.value || isApple())) || e.key === 'Tab' || (e.key === 'Enter' && !own.value) || textCommand(e) || (command && /^[bdgiku[\]]$/.test(k))) e.preventDefault()
      return
    }
    if (onShapeKey(e)) return
    if (command && k === 's') {
      e.preventDefault()
      void viewer.save()
      return
    }
    if (viewer.editable && command && k === 'z') {
      e.preventDefault()
      void undoShapes(e.shiftKey)
      return
    }
    if (viewer.editable && ((command && k === 'y') || repeatKey(e))) {
      e.preventDefault()
      again()
      return
    }
    if (viewer.editable && newSlideKey(e)) {
      e.preventDefault()
      slideCmd('add')
      return
    }
    if (e.key === 'PageDown' || e.key === 'ArrowRight' || (e.key === ' ' && !e.shiftKey)) go(current + 1)
    else if (e.key === 'PageUp' || e.key === 'ArrowLeft') go(current - 1)
    else if (e.key === 'Home') go(0)
    else if (e.key === 'End') go(meta.count - 1)
    else return
    e.preventDefault()
  }

  const typeField = {
    className: composing ? 'de-shape-type on' : 'de-shape-type',
    'aria-label': str.pptx.typeInShape,
    // (no keyboard of a touch screen for a shape that is only selected: a tap on its text edits it)
    inputMode: 'none',
    rows: 1,
    spellCheck: false,
    onCompositionStart: () => setComposing(true),
  } as const

  const selOverlay = (i: number) => {
    const rect = band && band.slide === i ? rectOf(band) : undefined
    const dragged = drag && drag.slide === i && drag.moved ? drag : undefined
    const tops = dragged?.tops ?? (selected?.slide === i ? selected.tops : [])
    if (!tops.length && !rect) return undefined
    const model = modelOf(i)
    const boxes = dragged?.cur ?? tops.map((t) => boxOf(model, t))
    return (
      <>
        {boxes.map((box, k) =>
          box ? (
            <Selection
              key={tops[k]}
              box={box}
              scale={scale}
              table={dragged ? undefined : () => tableOf(i, tops[k])?.table}
              turns={takes(model, tops[k]).turn}
              onHandle={
                tops.length > 1
                  ? undefined
                  : (mode, e) => {
                      const b = boxAt(i, tops[0])
                      const frame = (e.target as Element).closest('.de-slide-frame')?.getBoundingClientRect()
                      if (b && frame) setDrag({ slide: i, tops: [tops[0]], mode, sx: e.clientX, sy: e.clientY, boxes: [b], cur: [b], moved: false, px: e.clientX, py: e.clientY, at: [frame.left + (b.x + b.w / 2) * scale, frame.top + (b.y + b.h / 2) * scale] })
                    }
              }
            />
          ) : null,
        )}
        {rect && <div className="de-band" style={{ left: rect.x, top: rect.y, width: rect.w, height: rect.h, borderWidth: 1 / scale }} />}
      </>
    )
  }

  const slots = []
  for (let i = first; i <= last; i++) {
    slots.push(
      <div key={`${slidesVer}:${i}`} data-drop={viewer.editable || undefined} className={viewer.editable ? 'de-slide-frame de-slide-editable' : 'de-slide-frame'} style={{ top: PAD + i * pitch, left }} data-slide={i + 1}
        onPointerDown={press}
        onMouseDown={(e) => onSlideMouseDown(i, e)}
        onClick={(e) => followLink(i, e)}
        onMouseOver={(e) => nameLink(i, e)}
        onContextMenu={(e) => {
          if (!viewer.editable) return
          const t = e.target as HTMLElement
          if (editor.active && textRoot.current?.contains(t)) return
          e.preventDefault()
          activateSlide(i)
          const topEl = t.closest('[data-top]') as HTMLElement | null
          if (topEl) {
            // (on one of the selected shapes, the menu is for all of them)
            const top = Number(topEl.dataset.top)
            const was = selected?.slide === i ? selected.tops : []
            select(i, was.includes(top) ? was : [top])
            setCtxMenu({ x: e.clientX, y: e.clientY, items: shapeMenu() })
          } else {
            const r = e.currentTarget.getBoundingClientRect()
            setCtxMenu({ x: e.clientX, y: e.clientY, items: slideMenu(i, { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale }) })
          }
        }}
      >
        {(pins.get(meta.slides[i]?.path ?? '') ?? []).map((p) => (
          <button
            key={p.id}
            type="button"
            lang={langOf(str)}
            className={'de-cm-pin' + (cmState.active === p.id ? ' on' : '')}
            style={{ left: p.x * scale, top: p.y * scale }}
            title={str.edit.comment}
            aria-label={str.edit.showComment}
            data-thread={p.id}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation()
              cm?.select(p.id, false)
            }}
          >
            {p.who}
          </button>
        ))}
        <SlideSlot
          client={client}
          index={i}
          meta={meta}
          scale={scale}
          live
          editing={editor.slide === i ? editing : undefined}
          overlay={viewer.editable && (selected?.slide === i || band?.slide === i) ? selOverlay(i) : undefined}
        />
      </div>,
    )
  }
  const thumbs = []
  if (showThumbs) {
    for (let i = tFirst; i <= tLast; i++) {
      thumbs.push(
        <div
          key={`${slidesVer}:${i}`}
          className="de-thumb"
          style={{ top: 10 + i * tPitch }}
          title={meta.slides[i]?.name}
          aria-current={i === current}
          role="option"
          id={`${viewId.current}-${i}`}
          aria-label={str.pptx.slideItem(meta.firstNumber + i)}
          aria-selected={i === current}
          aria-posinset={i + 1}
          aria-setsize={meta.count}
          draggable={viewer.editable}
          onDragStart={(e) => {
            dragSlide.current = i
            e.dataTransfer.setData(SLIDE, 'drag')
            e.dataTransfer.effectAllowed = 'move'
          }}
          onClick={() => {
            pickSlide(i)
            // the list takes the keyboard: its keys and the viewer's shortcuts work on from here
            listRef.current?.focus({ preventScroll: true })
          }}
          onContextMenu={(e) => {
            if (!viewer.editable) return
            e.preventDefault()
            go(i)
            setCtxMenu({ x: e.clientX, y: e.clientY, items: slideMenu(i) })
          }}
        >
          <span className="de-thumb-n">{meta.firstNumber + i}</span>
          <PeersAt client={client} prop="slide" part={meta.slides[i]?.path} />
          <SlideSlot client={client} index={i} meta={meta} scale={tScale} live />
        </div>,
      )
    }
  }

  return (
    <div ref={rootRef} style={{ display: 'flex', flex: 1, minWidth: 0, minHeight: 0 }}>
      {showThumbs && (
        <div
          ref={(el) => {
            if (!el && listRef.current?.contains(focused())) listHadFocus.current = true
            thumbRef.current = el
            listRef.current = el
          }}
          className="de-thumbs"
          role="listbox"
          tabIndex={0}
          aria-label={str.pptx.slideList}
          aria-activedescendant={current >= tFirst && current <= tLast ? `${viewId.current}-${current}` : undefined}
          onKeyDown={onListKey}
          onCopy={(e) => copySlide(e, false)}
          onCut={(e) => copySlide(e, true)}
          onPaste={pasteSlide}
          // (a slide dragged: a mark shows the gap it goes into)
          onDragOver={(e) => {
            if (dragSlide.current === undefined || !e.dataTransfer.types.includes(SLIDE)) return
            e.preventDefault()
            e.stopPropagation()
            const y = e.clientY - e.currentTarget.getBoundingClientRect().top + e.currentTarget.scrollTop - 10
            setDropAt(Math.max(0, Math.min(meta.count, Math.round(y / tPitch))))
          }}
          onDragLeave={(e) => !e.currentTarget.contains(e.relatedTarget as Node | null) && setDropAt(undefined)}
          onDrop={(e) => {
            const from = dragSlide.current
            if (from === undefined || !e.dataTransfer.types.includes(SLIDE)) return
            e.preventDefault()
            e.stopPropagation()
            if (dropAt !== undefined) moveSlide(from, dropAt)
            dragSlide.current = undefined
            setDropAt(undefined)
          }}
          onDragEnd={() => {
            dragSlide.current = undefined
            setDropAt(undefined)
          }}
        >
          <div role="presentation" style={{ height: 20 + meta.count * tPitch, position: 'relative' }}>
            {thumbs}
            {dropAt !== undefined && <div className="de-thumb-drop" style={{ top: 10 + dropAt * tPitch - 8 }} />}
          </div>
        </div>
      )}
      <div style={{ position: 'relative', flex: 1, minWidth: 0, display: 'flex' }}>
        <div
          ref={scrollRef}
          className="de-scroll"
          tabIndex={0}
          onKeyDown={onKeyDown}
          // (the box being edited has put its own on the clipboard already)
          onCopy={(e) => !copyShapes(e, false) && !e.defaultPrevented && copyText(e.currentTarget, e.clipboardData, viewer.canDownload) && e.preventDefault()}
          onCut={(e) => void copyShapes(e, true)}
          onPaste={pasteShapes}
          style={{ outline: 'none' }}
          onMouseDown={(e) => e.target === e.currentTarget && stopEditing()}
        >
          <div ref={slidesRef} style={{ position: 'relative', height: totalH, width: totalW }} onMouseDown={(e) => e.target === e.currentTarget && stopEditing()}>
            {slots}
            {!meta.count && (
              // a template often has no slide at all: an empty frame, and where it can be written the way to the first
              <div className="de-noslides" lang={langOf(str)} style={{ top: PAD, left, width: slideW, height: slideH }}>
                <span>{str.pptx.noSlides}</span>
                {viewer.editable && (
                  <button
                    type="button"
                    onClick={() => {
                      // (the button goes with the empty frame: the keyboard is with the slides, as after any new slide)
                      scrollRef.current?.focus({ preventScroll: true })
                      slideCmd('add')
                    }}
                  >
                    <Icon name="plus" size={14} />
                    {str.pptx.newSlide}
                  </button>
                )}
              </div>
            )}
            {coming.map((c) => (
              <textarea
                key={c.id}
                ref={(el) => void (c.field = el)}
                {...typeField}
                style={{ left: left + c.box.x * scale, top: PAD + indexOf(c.path) * pitch + (c.box.y + c.box.h) * scale, width: Math.max(120, c.box.w * scale) }}
                onCompositionStart={() => ((c.composing = true), setComposing(true))}
                onCompositionEnd={() => ((c.composing = false), setComposing(false))}
              />
            ))}
            {typable && selected && (
              <textarea
                ref={typeRef}
                {...typeField}
                style={(() => {
                  const b = boxAt(selected.slide, selected.tops[selected.tops.length - 1])
                  return b && { left: left + b.x * scale, top: PAD + selected.slide * pitch + (b.y + b.h) * scale, width: Math.max(120, b.w * scale) }
                })()}
                onCompositionEnd={(e) => typed(e.currentTarget)}
                onInput={(e) => !(e.nativeEvent as InputEvent).isComposing && typed(e.currentTarget)}
              />
            )}
          </div>
        </div>
        {!headless && <ZoomControl zoom={zoom} effective={scale} onChange={setZoom} />}
        {!viewer.editable && !headless && meta.count > 0 && (
          <button type="button" lang={langOf(str)} className="de-mode de-present-btn" title={str.pptx.presentTitle.replace('⇧F5', shortcut('shift+f5', str))} onClick={() => setPresenting(current)}>
            <Icon name="present" size={14} />
            {str.pptx.present}
          </button>
        )}
        <Status text={meta.count ? [str.pptx.status(meta.firstNumber + current, meta.firstNumber + meta.count - 1, str.locale), shortName(meta.slides[current]?.name)].filter(Boolean).join(' · ') : str.pptx.noSlides} onStatus={onStatus} />
        {viewer.editable && (
          <PptxToolbar
            editor={editor}
            shape={
              selected && !editor.active
                ? (() => {
                    const { fill, line, turn, texts } = can(selected)
                    const first = modelOf(selected.slide)?.els.find((e) => e.t === 'shape' && e.sid === texts[0])
                    const [model, tops] = [modelOf(selected.slide), targets()?.tops ?? []]
                    return { canFill: fill, canLine: line, canText: texts.length > 0, anchor: first?.t === 'shape' ? first.text?.anchor : undefined, canTurn: turn, several: tops.length, canGroup: canGroup(model, tops), canUngroup: groupsIn(model, tops).length > 0 }
                  })()
                : null
            }
            words={shapeWords}
            textAnchor={editor.body?.anchor}
            canUndo={hist.undo > 0}
            canRedo={hist.redo > 0}
            onUndo={(redo) => void undoShapes(redo)}
            onInsert={(k) => void insert(k)}
            onFill={shapeCmd.fill}
            onLine={shapeCmd.line}
            onArrange={shapeCmd.arrange}
            onRotate={shapeCmd.rotate}
            onAlign={shapeCmd.align}
            onDistribute={shapeCmd.distribute}
            onGroup={shapeCmd.group}
            layouts={layouts}
            onNewSlide={(layout) => void slideAction({ op: 'add', after: meta.count ? current : -1, layout }, meta.count ? current + 1 : 0)}
            onLayout={(layout) => void setLayout(layout)}
            onUngroup={shapeCmd.ungroup}
            onAnchor={shapeCmd.anchor}
            onDuplicate={shapeCmd.duplicate}
            onDelete={shapeCmd.remove}
            onBackground={shapeCmd.background}
            onSlide={(k) => slideCmd(k)}
            onLink={askLink}
            onPresent={(fromStart) => meta.count && setPresenting(fromStart ? 0 : current)}
          />
        )}
        {viewer.editable && ctxMenu && <ContextMenu x={ctxMenu.x} y={ctxMenu.y} items={ctxMenu.items} onClose={() => setCtxMenu(null)} />}
        {linkAsk && editor.active && <PromptDialog spec={linkAsk} onClose={() => setLinkAsk(null)} />}
        {toast && <Toast text={toast} onDone={() => setToast(null)} />}
        {presenting !== null && <Presenter client={client} meta={meta} start={presenting} onClose={endShow} />}
      </div>
    </div>
  )
}
