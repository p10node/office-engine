import { createContext, Fragment, memo, useContext, useEffect, useId, useMemo, useReducer, useRef, useState, type CSSProperties, type MouseEvent as ReactMouseEvent, type ReactNode } from 'react'
import { cssColor, LUMA } from '../../core/color'
import { isCompound, lineArea, lineStyle, outlineInks, pathData, plainOutline, type LineStyle } from '../../core/pptx/lines'
import type { Bullet, GroupFx, Effects, Box, ClickAction, Fill, Gradient, Shadow, SlideEl, SlideModel, Stroke, SlideTabStop, TCell, TextBody, Tiling, TPara, TRun } from '../../core/pptx/types'
import { ALIGN, tileSize, uprightArea } from '../../core/pptx/picfill'
import { apartIn, boundsOf, castEls, groupRuns } from '../../core/pptx/group-fx'
import { shadowMatrix, slanted, solidTable } from '../../core/pptx/shadow'
import { flowOf, spacedAbove, STACKED_GAP, uprightBox } from '../../core/pptx/direction'
import { firstIndent, frameOfText, largest, lineShift, markPlace, NO_SHIFT, paraSpace, type Margins } from '../../core/pptx/textframe'
import { isBefore, textEnd, type TextEnd } from './overflow'
import { underlineOf } from '../../core/pptx/underline'
import { parseColor, parsePath, rotate, transformPath } from '../../core/draw/path'
import type { Matrix } from '../../core/draw/types'
import { isSymbolFont, symbolShown, symbolTyped } from '../../core/symbol'
import { openHref } from '../../core/url'
import type { DocumentClient } from '../../core/worker/client'
import type { Framing } from '../common/copied-pictures'
import { chartUrl } from '../common/chart'
import { useIsoLayoutEffect, useMediaUrl } from '../common/hooks'
import { mathEl } from '../common/math'
import { layoutParas, tabPieces, tabsAttr } from '../docx/tabs'
import { langOf, useStrings } from '../strings'
import { LINE_GEOMS, lineEnds, pictureOutline, shapeParts } from '../../core/pptx/geometry'
import { loosened, spansOf, type GridLine } from '../../core/pptx/table-edges'
import { gradientDef } from '../../core/draw/gradient'
import { edgeImage, evenly, gradientCss, gradientPaint, shapeGradient } from '../../core/pptx/gradient'
import { fitDiagram, pathFill, patternMix, pictureSteps } from '../../core/pptx/paint'
import { patternSvg } from '../../core/pattern'
import { usePaintedUrl } from './painted'
import { mergedTexts, settleRows } from './table-rows'
import { getSel } from '../edit/input'
import { photoTurn } from '../edit/picture'
import { sizeObserver, winOf } from '../common/dom'

/**
 * A click on a field or an equation (one thing, not editable) puts the caret beside it, on the side clicked: inside it
 * nothing typed would reach the text.
 */
export function caretBeside(atom: Element, x: number) {
  const s = getSel(atom)
  // (a drag across it is left as it is)
  if (!s?.isCollapsed) return
  const box = atom.getBoundingClientRect()
  const at = Array.prototype.indexOf.call(atom.parentNode!.childNodes, atom)
  s.collapse(atom.parentNode, x > box.left + box.width / 2 ? at + 1 : at)
}

function boxStyle(b: Box): CSSProperties {
  const t: string[] = []
  if (b.rot) t.push(`rotate(${b.rot}deg)`)
  return { left: b.x, top: b.y, width: b.w, height: b.h, transform: t.length ? t.join(' ') : undefined }
}

/**
 * A stretched picture where `stretched` puts it, over a box of `size` px. A CSS position in percent puts that point of
 * the picture on the same point of the box: it says nothing for a picture as wide as the box, and very little for one
 * nearly so, so the place is given as a length where the size is known. `grows`: the box may get larger than `size` (a
 * table cell), and lengths are used only where no percentage will do.
 */
function placed(at: [number, number, number, number] | undefined, size: [number, number] | undefined, grows?: boolean): CSSProperties {
  if (!at) return { backgroundSize: '100% 100%', backgroundRepeat: 'no-repeat' }
  const side = (from: number, part: number, box: number | undefined) => {
    const none = Math.abs(1 - part) < 1e-3
    if (box !== undefined && (!grows || none)) return { size: `${+(part * box).toFixed(3)}px`, at: `${+(from * box).toFixed(3)}px` }
    return { size: `${part * 100}%`, at: none ? '0%' : `${(from / (1 - part)) * 100}%` }
  }
  const across = side(at[0], at[2], size?.[0])
  const down = side(at[1], at[3], size?.[1])
  return { backgroundSize: `${across.size} ${down.size}`, backgroundPosition: `${across.at} ${down.at}`, backgroundRepeat: 'no-repeat' }
}

/** the size of the slide shown: what a fill of its background spans */
const SlideSize = createContext<[number, number]>([0, 0])

/** what is drawn is a copy for the shadow or the glow of a group to be made of: nothing of it is found, followed or copied */
const Copied = createContext(false)

/** no pointer, caret or reader goes into the element */
const inert = (el: HTMLElement | null) => el?.setAttribute('inert', '')

/** tiles of the size `tileSize` says, from the corner `algn` names moved by the offset (mirrored tiles are not) */
function tiled(t: Tiling | undefined, size: [number, number] | null | undefined): CSSProperties {
  const [ax, ay] = ALIGN[t?.algn ?? 'tl'] ?? [0, 0]
  return {
    backgroundSize: size ? `${size[0]}px ${size[1]}px` : 'auto',
    backgroundPosition: `calc(${ax * 100}% + ${t?.tx ?? 0}px) calc(${ay * 100}% + ${t?.ty ?? 0}px)`,
    backgroundRepeat: 'repeat',
  }
}

/**
 * A fill as CSS. `background` loads what a url() in it names, so a color of the model (read from the file, or sent by a
 * peer), those of a gradient too, is only used when it is exactly that: see `cssColor`.
 */
function fillCss(fill: Fill | undefined, url: string | null | undefined, tile?: [number, number] | null, size?: [number, number], grows?: boolean): CSSProperties | undefined {
  if (!fill) return undefined
  switch (fill.t) {
    case 'solid': {
      const c = cssColor(fill.c)
      if (!c) return undefined
      if (!fill.patt) return { background: c }
      const bg = cssColor(fill.patt.bg)
      if (!bg) return { background: c }
      return {
        // (the two colors mixed, under the tiles: what shows where a host's content policy lets no data: picture in)
        ...(opaque(c) && opaque(bg) ? { backgroundColor: patternMix(c, bg, fill.patt.prst) } : {}),
        backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(patternSvg(fill.patt.prst, c, bg))}")`,
        backgroundSize: '8px 8px',
        backgroundRepeat: 'repeat',
      }
    }
    case 'grad': {
      const css = gradientCss(fill.grad, size)
      if (!css) return undefined
      return css.startsWith('url(') ? { backgroundImage: css, backgroundSize: '100% 100%', backgroundRepeat: 'no-repeat' } : { background: css }
    }
    case 'img':
      return url && url !== 'unsupported' ? { backgroundImage: `url("${url}")`, ...(fill.tile ? tiled(fill.tiling, tile) : placed(fill.at, size, grows)) } : undefined
    default:
      return undefined
  }
}

/**
 * The address of the picture a fill shows, its effects (transparency, recoloring) worked into its pixels: what is drawn
 * over it is not to take them. `painting`: that is still being done, and nothing of the picture is shown meanwhile.
 */
function useFillUrl(client: DocumentClient, fill: Fill | undefined, enabled: boolean) {
  const file = useMediaUrl(client, fill?.t === 'img' ? fill.target : undefined, enabled)
  const url = usePaintedUrl(file, fill?.t === 'img' ? fill.fx : undefined, true)
  return { url, painting: (!!file && !url) || undefined, tile: useTileSize(client, fill, enabled) }
}

/** the size of a tile of a tiled fill, read from the picture's own bytes (its resolution says how large it is) */
function useTileSize(client: DocumentClient, fill: Fill | undefined, enabled: boolean): [number, number] | null {
  const tiled = enabled && fill?.t === 'img' && fill.tile ? fill : undefined
  const key = tiled ? `${tiled.target}\n${tiled.tiling?.sx}\n${tiled.tiling?.sy}` : ''
  const [done, setDone] = useState<{ key: string; size: [number, number] | null }>()
  useEffect(() => {
    if (!tiled) return
    let live = true
    void (client.call('part', tiled.target) as Promise<Blob>)
      .then(async (blob) => live && setDone({ key, size: tileSize(new Uint8Array(await blob.arrayBuffer()), tiled.tiling) }))
      .catch(() => {})
    return () => {
      live = false
    }
  }, [client, key])
  return done && done.key === key ? done.size : null
}

/** an underline that CSS cannot put on the same element as a line through: the line through goes inside */
const struckApart = (r: TRun) => !!(r.strike && r.u && (r.dstrike || r.uColor || (r.uStyle && underlineOf(r.uStyle).style !== 'solid')))

/**
 * Text whose outline is a gradient, which no CSS says: a filter draws it (`EdgeInk`), from the letters painted red in it
 * and their outline green. (Not in the text being edited: the caret and the selection would go through it too.)
 */
const edged = (r: TRun) => !!r.line?.grad && !!r.text && !r.math && !(r.u && r.uColor) && !(r.hollow && (r.u || r.strike))

function runStyle(r: TRun, edge?: boolean): CSSProperties {
  const s: CSSProperties = { fontSize: `${r.baseline ? r.sz * 0.65 : r.sz}pt` }
  if (r.b) s.fontWeight = 700
  if (r.i) s.fontStyle = 'italic'
  const deco = [r.u ? 'underline' : '', r.strike && !struckApart(r) ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) s.textDecoration = deco
  if (r.u && r.uStyle) {
    const { style, heavy } = underlineOf(r.uStyle)
    if (style !== 'solid') s.textDecorationStyle = style
    if (heavy) s.textDecorationThickness = '0.12em'
  }
  if (r.dstrike && !r.u) s.textDecorationStyle = 'double'
  if (r.spc) s.letterSpacing = `${r.spc}pt`
  if (r.smallCaps) s.fontVariantCaps = 'small-caps'
  if (r.color) s.color = cssColor(r.color)
  // (a symbol font's sign is drawn in the color of its text, not as the colored picture of an emoji font)
  if (r.sym) s.fontVariantEmoji = 'text'
  // (a symbol font after the text's own, for the pictures that have no Unicode character; in the editor and in a
  // picture of the slide alike)
  if (r.font || r.sym) s.fontFamily = [r.font ?? (r.sym && 'Calibri'), r.sym && `"${r.sym}"`].filter(Boolean).join(', ')
  if (r.baseline) s.verticalAlign = r.baseline > 0 ? 'super' : 'sub'
  if (r.caps) s.textTransform = 'uppercase'
  const hl = cssColor(r.hl)
  if (r.u && r.uColor) s.textDecorationColor = cssColor(r.uColor)
  // (drawn with the letters, as part of their fill)
  if (edge && deco) s.textDecorationColor = '#f00'
  // (the outline over the fill, as PowerPoint draws it)
  const line = r.line && cssColor(r.line.c)
  if (line) s.WebkitTextStroke = `${+r.line!.w}px ${line}`
  // (the color stays the text's, for the underline and the caret: the fill of the characters alone goes)
  const grad = r.grad && !edge ? gradientCss(r.grad, undefined, true) : undefined
  if (grad || r.hollow) s.WebkitTextFillColor = 'transparent'
  if (grad) {
    // the gradient shows through the letters, each line's part of the run with the whole of it (as in a PDF)
    s.backgroundImage = hl ? `${grad}, linear-gradient(${hl}, ${hl})` : grad
    s.backgroundSize = '100% 100%'
    s.backgroundClip = s.WebkitBackgroundClip = hl ? 'text, border-box' : 'text'
    s.boxDecorationBreak = s.WebkitBoxDecorationBreak = 'clone'
  } else if (hl) s.background = hl
  return s
}

/** what a slide show reads off the element clicked; an address only as `openHref` lets it through */
function actionData({ href, jump, show }: ClickAction) {
  const url = openHref(href)
  if (show === undefined && jump === undefined && !url) return undefined
  return { 'data-act': '', 'data-show': show, 'data-jump': show === undefined ? jump : undefined, 'data-href': url }
}

export interface TextEdit {
  /** contentEditable root callback */
  root: (el: HTMLDivElement | null) => void
}

/** what a run draws: its equation typeset (`alone` in its paragraph: on a line of its own), else its text; `dots`: after it */
function runContent(r: TRun, tabbed: boolean, alone: boolean, edge?: string, dots?: ReactNode): ReactNode {
  if (r.math && dots) return <>{runContent(r, tabbed, alone)}{dots}</>
  if (r.math) return mathEl(alone && r.math.a?.displaystyle ? { ...r.math, a: { ...r.math.a, display: 'block' } } : r.math)
  const text = r.sym ? symbolShown(r.symText ? symbolTyped(r.text, r.sym) : r.text, r.sym) : r.text
  const out = dots ? <>{tabbed ? tabPieces(text) : text}{dots}</> : tabbed ? tabPieces(text) : text
  const drawn = struckApart(r) ? <span style={{ textDecoration: r.dstrike ? 'line-through double' : 'line-through' }}>{out}</span> : out
  return edge ? <EdgeInk run={r} id={edge}>{drawn}</EdgeInk> : drawn
}

/** the letters of `run` filled as it says and outlined by its gradient; `id`: of this drawing of it alone */
function EdgeInk({ run: r, id, children }: { run: TRun; id: string; children: ReactNode }) {
  // (how wide the run is only the page knows: near enough for the way of a gradient that is not level or upright)
  const size: [number, number] = [Math.max(1, r.text.length * r.sz * 0.67), r.sz * 1.6]
  const line = edgeImage(r.line!.grad!, size)
  const fill = r.hollow ? undefined : r.grad && edgeImage(r.grad, size)
  const color = parseColor(r.color) ?? { r: 0, g: 0, b: 0, a: 1 }
  const image = (g: NonNullable<ReturnType<typeof edgeImage>>, over: string, name: string) => (
    <>
      {/* (its first color, where no data: picture is let in) */}
      <feFlood floodColor={cssColor(g.color)} floodOpacity={g.opaque ? undefined : 0} result={`${name}0`} />
      <feImage href={g.url} x="-0.5" y="-0.5" width="2" height="2" preserveAspectRatio="none" result={`${name}1`} />
      <feMerge result={`${name}2`}>
        <feMergeNode in={`${name}0`} />
        <feMergeNode in={`${name}1`} />
      </feMerge>
      <feComposite in={`${name}2`} in2={over} operator="in" result={name} />
    </>
  )
  return (
    <span style={{ filter: `url(#${id})`, WebkitTextFillColor: '#f00', WebkitTextStroke: `${+r.line!.w}px #0f0`, color: '#f00', background: 'none' }}>
      <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
        <filter id={id} x="-0.5" y="-0.5" width="2" height="2" primitiveUnits="objectBoundingBox" colorInterpolationFilters="sRGB">
          {/* (on black: how much of each is in a pixel is then its red and its green) */}
          <feFlood floodColor="#000" result="black" />
          <feMerge result="ink">
            <feMergeNode in="black" />
            <feMergeNode in="SourceGraphic" />
          </feMerge>
          <feColorMatrix in="ink" type="matrix" values="0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0 0 0" result="edge" />
          {!r.hollow && <feColorMatrix in="ink" type="matrix" values={fill ? '0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0 0 0 0' : `0 0 0 0 ${color.r / 255} 0 0 0 0 ${color.g / 255} 0 0 0 0 ${color.b / 255} ${color.a} 0 0 0 0`} result="fill" />}
          {fill && image(fill, 'fill', 'inside')}
          {line && image(line, 'edge', 'line')}
          <feMerge>
            {!r.hollow && <feMergeNode in={fill ? 'inside' : 'fill'} />}
            {line && <feMergeNode in="line" />}
          </feMerge>
        </filter>
      </svg>
      {children}
    </span>
  )
}

/** tabs of one text laid out to their stops: of more, the rest are left to the browser (each costs a layout) */
const MAX_LAID_TABS = 1000

/** the paragraphs of `text` whose tabs are laid out: those that have one, up to `MAX_LAID_TABS` tabs together */
function tabbedParas(text: TextBody): Set<TPara> {
  const out = new Set<TPara>()
  // (vertical text keeps the browser's tabs: the layout goes across)
  if (text.vert) return out
  let left = MAX_LAID_TABS
  for (const p of text.paras) {
    let n = 0
    for (const r of p.runs) for (let i = r.text.indexOf('\t'); i >= 0 && n <= left; i = r.text.indexOf('\t', i + 1)) n++
    if (!n || n > left) continue
    left -= n
    out.add(p)
  }
  return out
}

/** lays out the tabs of `paras`, all read before any is written (one text after another would lay the page out once for each) */
function layUpright(paras: Iterable<HTMLElement>) {
  // (measured upright: the boxes of turned text are not those of its lines)
  const turned = new Map<HTMLElement, string>()
  for (const p of paras) for (let e = p.parentElement; e; e = e.parentElement) if (e.style.transform.includes('rotate')) turned.set(e, e.style.transform)
  for (const e of turned.keys()) e.style.transform = 'none'
  layoutParas(paras)
  for (const [e, t] of turned) e.style.transform = t
}

/**
 * A browser gives a block of columns of limited height more columns than asked for when the text is longer: beside the
 * box. Such a block is made as much higher as its text needs to fit in its own columns (as `columns` of the PDF does).
 */
function fitColumns(block: HTMLElement) {
  block.style.height = ''
  block.style.maxHeight = '100%'
  if (block.scrollWidth <= block.clientWidth + 1) return
  const room = block.clientHeight
  block.style.maxHeight = 'none'
  const width = (h: number) => ((block.style.height = `${h}px`), block.scrollWidth)
  // (with room to spare: what still runs over is a word wider than its column, which no height cures)
  const least = width(1e6)
  let lo = room
  let hi = Math.max(1, room) * 2
  while (hi < 1e6 && width(hi) > least + 1) (lo = hi), (hi *= 2)
  while (hi - lo > 1) {
    const mid = Math.ceil((lo + hi) / 2)
    if (mid >= hi) break
    if (width(mid) > least + 1) lo = mid
    else hi = mid
  }
  block.style.height = `${hi}px`
}

/**
 * Places the tabs of a slide's paragraphs at their stops: all of them when the slide is drawn, gets a size (a hidden one
 * has nothing to measure by) or a font has loaded; while a text is edited, those of that text alone, so that a key costs
 * nothing for the others.
 */
function useTabStops(model: SlideModel, edited: TextBody | undefined) {
  const root = useRef<HTMLDivElement>(null)
  useIsoLayoutEffect(() => {
    const el = root.current
    if (!el) return
    let laid = false
    const lay = () => {
      const paras = el.querySelectorAll<HTMLElement>('[data-tabs]')
      const cols = el.querySelectorAll<HTMLElement>('[data-cols]')
      laid = !(paras.length || cols.length) || el.getBoundingClientRect().width > 0
      if (laid && paras.length) layUpright(paras)
      if (laid) cols.forEach(fitColumns)
    }
    lay()
    const sized = sizeObserver(el, () => laid || lay())
    sized.observe(el)
    const fonts = el.ownerDocument.fonts
    fonts?.addEventListener('loadingdone', lay)
    return () => {
      sized.disconnect()
      fonts?.removeEventListener('loadingdone', lay)
    }
  }, [model])
  // the box being edited, and the one just left, which is drawn anew as well
  const was = useRef<Element | null>(null)
  useIsoLayoutEffect(() => {
    const el = root.current
    if (!el) return
    const now = edited ? el.querySelector('.de-txt-edit') : null
    const boxes = new Set([was.current, now])
    was.current = now
    const paras = Array.from(boxes).flatMap((b) => (b && el.contains(b) ? Array.from(b.querySelectorAll<HTMLElement>('[data-tabs]')) : []))
    const cols = Array.from(boxes).flatMap((b) => (b && el.contains(b) ? Array.from(b.querySelectorAll<HTMLElement>('[data-cols]')) : []))
    if (!(el.getBoundingClientRect().width > 0)) return
    if (paras.length) layUpright(paras)
    cols.forEach(fitColumns)
  }, [edited])
  return root
}

/** a picture bullet, as large as `draw/text.ts` sets it in a PDF; its `•` where the browser cannot show the picture */
function BulletPicture({ client, live, target, text }: { client: DocumentClient; live: boolean; target: string; text: string }) {
  const url = useMediaUrl(client, target, live)
  if (url === 'unsupported') return text
  return url ? <img src={url} data-oe-mark="" alt={text} style={{ display: 'inline-block', verticalAlign: 'baseline', height: '0.7em', maxWidth: '2.1em', objectFit: 'contain' }} /> : null
}

/** how thick the line through a list's mark is */
const EDGE = 'calc(0.07em + 0.5px)'

/** the look of a list's mark: `room` wide at least */
const bulletStyle = (b: Bullet, room: number): CSSProperties => ({
  minInlineSize: room || undefined,
  fontSize: `${b.sz}pt`,
  color: cssColor(b.color),
  fontFamily: b.font,
  ...(b.b ? { fontWeight: 700 } : {}),
  ...(b.i ? { fontStyle: 'italic' } : {}),
  ...(b.spc ? { letterSpacing: `${b.spc}pt` } : {}),
  // (the box of a mark has no height, see `.de-bul`: its edge is where a line through the text goes, and reaches the text.
  // As thick as that line, whose thickness a browser rounds and an edge's it cuts.
  // The second of two lines is a pixel below the first, as in the text)
  ...(b.strike && !b.img ? { borderBlockEnd: `${EDGE} solid`, ...(b.dstrike ? { boxShadow: `0 calc(${EDGE} + 1px)` } : {}) } : {}),
  ...(isSymbolFont(b.font?.replace(/^"([^"]*)".*$/, '$1')) ? { fontVariantEmoji: 'text' as const } : {}),
})

let pen: CanvasRenderingContext2D | null | undefined

/** px: how far text of a font and a size (points) reaches above and below its line, and how wide it is */
function measured(text: string, sz: number, font?: string, look: Pick<Bullet, 'b' | 'i' | 'spc'> = {}) {
  const px = (sz * 4) / 3
  pen ??= typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d')
  if (pen) pen.font = `${look.i ? 'italic ' : ''}${look.b ? '700 ' : ''}${px}px ${font ?? 'sans-serif'}`
  const m = pen?.measureText(text)
  return { up: m?.fontBoundingBoxAscent ?? 0.905 * px, down: m?.fontBoundingBoxDescent ?? 0.212 * px, w: (m?.width ?? 0.55 * px * text.length) + ((look.spc ?? 0) * 4 * [...text].length) / 3 }
}

/** the mark of a distributed paragraph, see `apart`; px */
interface Apart {
  /** the room before the text of the first line */
  room: number
  /** from the top of the first text with letters, run `k`, to where the mark's line is */
  top: number
  k: number
  /** how far above the baseline the middle of the mark's font is */
  mid: number
}

/** draws anew when a font has come, `on` where something is measured in it */
function useLateFonts(on: boolean) {
  const [, again] = useReducer((n: number) => n + 1, 0)
  useEffect(() => {
    if (!on) return
    document.fonts?.addEventListener('loadingdone', again)
    return () => document.fonts?.removeEventListener('loadingdone', again)
  }, [on])
}

/**
 * The mark of a distributed paragraph (`dist`): a browser counts one that stands in the line as a letter of it, and puts a
 * gap behind it. So the line has an empty place, and the mark is laid over that. The place is on the line's baseline, not
 * as high as a large mark is: no line is higher for it.
 */
function apart(p: TPara, b: Bullet, least: number, vert: boolean): Apart {
  const em = (b.sz * 4) / 3
  const mark = measured(b.text, b.sz, b.font, b)
  // (behind its room, or behind a mark that is wider: see `markPlace`)
  const room = Math.max(least, b.img ? 0.7 * em : mark.w)
  const k = p.runs.findIndex((r) => r.text || r.br || r.fld)
  const r = p.runs[k]
  // (vertical text has its baseline in the middle, text turned to the left has that of a line)
  const mid = vert ? 0 : (mark.up - mark.down) / 2
  if (!r) return { room, top: 0, k, mid }
  const text = measured('', r.baseline ? r.sz * 0.65 : r.sz, runStyle(r).fontFamily)
  // (raised and lowered text: by these parts of the paragraph's size, as browsers do it)
  const small = Math.min(...p.runs.filter((x) => (x.br || x.text || x.fld) && !x.baseline).map((x) => x.sz))
  const shift = r.baseline ? (((Number.isFinite(small) ? small : p.endSz) * 4) / 3) * (r.baseline > 0 ? 1 / 3 : -1 / 5) : 0
  const top = vert ? (text.up + text.down) / 2 - (b.img ? 0.35 * em : 0) : text.up - (b.img ? 0.7 * em : mid)
  return { room, top: top + shift, k, mid }
}

/**
 * A paragraph of the text being edited. Its bullet or number is drawn by CSS (`::before`), and is no part of the page:
 * an element before the text takes the caret (Home, a click on it, ← at the start), and what is typed there reaches
 * nothing; a copy takes its character along.
 */
function EditPara({ bullet, apart, room = 0, client, live = false, style, ...rest }: { bullet?: Bullet; apart?: Apart; room?: number; client?: DocumentClient; live?: boolean; style: CSSProperties; children: ReactNode; 'data-pa'?: string; 'data-tabs'?: string }) {
  const picture = bullet?.img
  const url = useMediaUrl(client!, client ? picture : undefined, live)
  const shown = picture && url && url !== 'unsupported' ? url : undefined
  const vars: Record<string, string | number | undefined> = {}
  if (bullet) {
    const look = bulletStyle(bullet, room)
    Object.assign(vars, { '--bul-w': room ? `${room}px` : undefined, '--bul-b': look.fontWeight, '--bul-i': look.fontStyle, '--bul-spc': look.letterSpacing, '--bul-line': look.borderBlockEnd, '--bul-line2': look.boxShadow, '--bul-size': look.fontSize, '--bul-color': look.color, '--bul-font': look.fontFamily, '--bul-emoji': look.fontVariantEmoji, '--bul-img': shown && `url("${shown}")` })
    if (apart) Object.assign(vars, { '--bul-room': `${apart.room}px`, '--bul-top': `${apart.top}px`, '--bul-text': JSON.stringify(bullet.text) })
  }
  // (what a picture mark is said to be, as the picture of a slide that is not edited says it)
  if (bullet && shown) vars['--bul-alt'] = JSON.stringify(bullet.text)
  return <div {...rest} style={{ ...style, ...vars } as CSSProperties} data-bul={bullet ? (shown ? '' : bullet.text) : undefined} data-bul-img={shown ? '' : undefined} data-bul-apart={apart ? '' : undefined} />
}

/** the text of each box of a slide that is shown, not edited: what a copy of it is read from (see viewCopy.ts) */
export const shownText = new WeakMap<Element, TextBody>()

const tabStopsAttr = (tabs: SlideTabStop[] | undefined) => tabsAttr(tabs?.map((t) => ({ pos: t.pos * 0.75, a: t.a })))

/**
 * Where a text that leaves out the lines its shape has no room for (`over`) ends: measured with all of it drawn, before it
 * is shown, and again when its text rectangle has another size or a font has loaded. `body`: the block of its
 * paragraphs, `apart`: in the text box, not the box itself.
 */
function useTextEnd(text: TextBody, over: TextBody['over'], apart: boolean, frame: Margins | undefined) {
  const body = useRef<HTMLDivElement | null>(null)
  const [round, again] = useState(0)
  const [found, setFound] = useState<{ text: TextBody; at: string; end?: TextEnd }>()
  const at = `${over} ${round} ${frame}`
  const laid = useRef<unknown>(null)
  const known = !!over && found?.text === text && found.at === at
  useIsoLayoutEffect(() => {
    const el = body.current
    if (!over || !el) return
    // (the tabs of what is drawn now, to measure it by, and those of what is left of it, which is drawn anew)
    const tabs = known && laid.current === found ? [] : el.querySelectorAll<HTMLElement>('[data-tabs]')
    if (tabs.length && el.getBoundingClientRect().width > 0) layUpright(tabs)
    if (known) laid.current = found
    if (known && !(tabs.length && found.end)) return
    const end = textEnd(el, apart ? el.parentElement! : el, text)
    // (a tab may be wider in what is left, in columns above all: that is looked at once more, and only ever gets shorter)
    if (known ? end && isBefore(end, found.end!) : end !== null) setFound({ text, at, end: end ?? undefined })
  })
  useIsoLayoutEffect(() => {
    const el = body.current?.closest<HTMLElement>('.de-txt')
    if (!over || !el) return
    let size = `${el.offsetWidth} ${el.offsetHeight}`
    const anew = () => again((n) => n + 1)
    const sized = sizeObserver(el, () => {
      const now = `${el.offsetWidth} ${el.offsetHeight}`
      if (now !== size) (size = now), anew()
    })
    sized.observe(el)
    // (once for fonts that come one after another: every such text of a slide is measured again)
    let soon: ReturnType<typeof setTimeout> | undefined
    const loaded = () => {
      clearTimeout(soon)
      soon = setTimeout(anew, 60)
    }
    const fonts = el.ownerDocument.fonts
    fonts?.addEventListener('loadingdone', loaded)
    return () => {
      clearTimeout(soon)
      sized.disconnect()
      fonts?.removeEventListener('loadingdone', loaded)
    }
  }, [over])
  return { body, end: known ? found.end : undefined }
}

/** (drawn again only when its text is: a key typed in one box of a slide leaves the others as they are) */
export const TextView = memo(function TextView({ text, cell, edit, bare, upended, box: shape, client, live = true, frame, cast }: { /** a copy for a shadow to be made of: nothing of it is found, followed or copied */ cast?: boolean; text: TextBody; /** it is a table cell's: one that makes its row higher (`grows`), or one that fills the rows as they come to be (`fills`: merged, or vertical) */ cell?: 'grows' | 'fills'; edit?: TextEdit; /** nothing is drawn around the text */ bare?: boolean; /** its shape is flipped vertically: PowerPoint turns the text round */ upended?: boolean; /** the box of its shape, where the text does not turn with that (`upright`) */ box?: Box; /** reads the pictures of picture bullets, once `live` */ client?: DocumentClient; live?: boolean; /** the margins of its shape's text rectangle */ frame?: Margins }) {
  const str = useStrings()
  const id = useId().replace(/:/g, '')
  const prompt = text.ph && { title: str.pptx.placeholderTitle, subtitle: str.pptx.placeholderSubtitle, text: str.pptx.placeholder }[text.ph]
  const tabbed = tabbedParas(text)
  useLateFonts(text.paras.some((p) => p.bullet && p.algn === 'dist'))
  const flow = flowOf(text.vert)
  const upright = text.upright && shape ? uprightBox(shape, frame) : undefined
  const [l, t, r, b] = text.ins.map((v, i) => v + (upright ? 0 : (frame?.[i] ?? 0)))
  const stacked = flow?.letters === 'upright'
  const look = stacked ? (r: TRun, edge?: boolean): CSSProperties => ({ ...runStyle(r, edge), letterSpacing: `calc(${r.spc ?? 0}pt + ${STACKED_GAP}em)` }) : runStyle
  const style: CSSProperties = {
    // (from the lines of the grid, not from inside the borders: these take no room of a cell in PowerPoint)
    ...(cell === 'grows' ? { position: 'relative', inset: 'auto', margin: 'var(--de-over)', minHeight: 'calc(100% + var(--de-lines))' } : cell ? { inset: 'var(--de-over)' } : {}),
    padding: `${t}px ${r}px ${b}px ${l}px`,
    justifyContent: text.anchor === 'ctr' ? 'center' : text.anchor === 'b' ? 'flex-end' : 'flex-start',
  }
  if (flow) Object.assign(style, { writingMode: flow.mode, textOrientation: flow.letters })
  if (upright) Object.assign(style, { inset: 'auto', left: upright.x, top: upright.y, width: upright.w, height: upright.h, boxSizing: 'border-box' })
  // (turned about the box's centre, the editor's caret and selection with it)
  const turn = (text.rot ?? 0) + (upright ? -(shape!.rot ?? 0) : upended ? 180 : 0)
  if (turn % 360) style.transform = `rotate(${turn}deg)`
  // columns filled one after the other, as PowerPoint fills them. CSS columns are no flex box: they are in a block of
  // their own, no taller than the text box, which the box anchors as a whole (as the PDF does)
  const cols = text.cols && text.cols.n > 1 ? text.cols : undefined
  const spaced = spacedAbove(flow)
  // (vertical text with columns is as it was, a block at the top: its columns run the other way, and "no taller than
  // the box" is not what bounds them)
  // (a block centred between the sides, `anchorCtr`, is one of its own too: as wide as its widest line)
  const centred = !!text.anchorCtr && !text.vert
  const anchored = (!!cols && !text.vert) || centred
  if (cols && !anchored) Object.assign(style, { display: 'block', columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto', orphans: 1, widows: 1 })
  const colsStyle: CSSProperties | undefined = anchored
    ? { ...(!text.wrap && !cols ? { display: 'flex', flexDirection: 'column' } : {}), ...(cols ? { columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto', orphans: 1, widows: 1, maxHeight: '100%', flexShrink: 0 } : {}), ...(centred ? { alignSelf: 'center', maxWidth: '100%', minWidth: '1em' } : {}), ...(edit ? { outline: 'none' } : {}) }
    : undefined
  // the lines a shape has no room for are left out where it says so: all of them while the text is edited, and where it
  // grows to its text
  const over = !edit && !cell && !text.empty && text.autofit !== 'shape' && !(cols && !anchored) ? text.over : undefined
  const { body: drawn, end: limit } = useTextEnd(text, over, anchored, frame)
  // (a placeholder says what goes in it; a shape drawn by hand says nothing, and is framed where it could not be seen)
  // (an empty cell is as high as the line that would be typed in it)
  // (its prompt and frame are in the color of what would be typed, to be seen on a dark background too)
  if (text.empty && !edit && !cell) return <div className="de-txt" lang={prompt && langOf(str)} style={text.ph ? { ...style, color: (text.paras[0]?.end ?? text.paras[0]?.plain)?.color } : style} data-placeholder={prompt} data-frame={text.ph || bare ? '' : undefined} />
  const box = text.wrap ? 'de-txt' : 'de-txt de-nowrap'
  const body = (
    <div
      ref={
        edit?.root ??
        ((el) => {
          drawn.current = el
          if (el && !cast) shownText.set(el, text)
        })
      }
      className={anchored ? undefined : box + (edit ? ' de-txt-edit' : '')}
      style={anchored ? colsStyle : style}
      data-placeholder={prompt}
      data-cols={anchored && cols && !over ? '' : undefined}
      contentEditable={edit ? true : undefined}
      suppressContentEditableWarning
      spellCheck={edit ? false : undefined}
    >
      {text.paras.map((p, i) => {
        const { down, lead } = spaced ? lineShift(p, i) : NO_SHIFT
        const bullet = p.runs.some((r) => r.fld || r.br || r.text) ? p.bullet : undefined
        const place = markPlace(p)
        const [above, below] = paraSpace(p, i, text, !!cols)
        const ps: CSSProperties = {
          ...(p.algn === 'dist' ? { textAlign: 'justify', textAlignLast: 'justify', textJustify: 'inter-character' } : { textAlign: p.algn }),
          // (`marL` is from the side the paragraph begins at)
          direction: p.rtl ? 'rtl' : undefined,
          paddingInlineStart: p.marL || undefined,
          paddingInlineEnd: p.marR || undefined,
          textIndent: (bullet ? place.at - p.marL : firstIndent(p)) || undefined,
          // (on the side of the paragraph before, in vertical text too; in columns a margin, which is left out at their top)
          [cols ? 'marginBlockStart' : 'paddingBlockStart']: above || undefined,
          paddingBlockEnd: below || undefined,
          lineHeight: p.lnPx ? `${p.lnPx}px` : p.lnPct ? +(p.lnPct * 1.2).toFixed(3) : 1.2,
          // (a tab without a stop set goes to the next default one: PowerPoint's is an inch)
          tabSize: `${p.tabDef ?? 96}px`,
        }
        if (lead) ps.marginBlockStart = lead + (cols ? above : 0)
        if (down) (ps.position = 'relative'), (ps.insetBlockStart = down)
        // (CSS spaces letters after each, PowerPoint before)
        if (stacked) (ps.position = 'relative'), (ps.insetInlineStart = +(STACKED_GAP * largest(p)).toFixed(2))
        // lines that do not wrap: a paragraph is as wide as its longest (at least the box's width), and a longer one runs
        // over the box on the sides its alignment gives (CSS aligns no line wider than its block)
        if (!text.wrap && !cols) Object.assign(ps, { inlineSize: 'max-content', minInlineSize: '100%', alignSelf: p.algn === 'center' ? 'center' : p.algn === 'right' ? 'flex-end' : 'flex-start' })
        const laid = tabbed.has(p)
        const alone = p.runs.length === 1
        // A size and a font of its own: a line is at least as high as the paragraph's say, which would be those of the
        // page around the slide. Those of the smallest text (not raised or lowered, which is shifted by the size): text
        // of another font than the line's stands on its baseline and makes it higher
        const least = p.runs.reduce<TRun | undefined>((m, x) => ((x.br || x.text || x.fld) && !x.baseline && !(m && m.sz <= x.sz) ? x : m), undefined)
        ps.fontSize = `${least?.sz ?? p.endSz}pt`
        if (least) ps.fontFamily = runStyle(least).fontFamily
        // (what is not shown of it stays in the page: a copy of the text takes it)
        const stop = limit && i === limit.para ? limit : undefined
        if (limit && i > limit.para) ps.display = 'none'
        if (stop?.within && over === 'clip' && p.algn === 'justify') ps.textAlignLast = 'justify'
        const dots = stop && over === 'ellipsis' ? <span className="de-dots" /> : null
        const aside = bullet && p.algn === 'dist' ? apart(p, bullet, place.room, !!text.vert && text.vert !== 'vert270') : undefined
        let o = 0
        const nodes: ReactNode[] = p.runs.map((r, k) => {
          const at = o
          const edge = !edit && !cast && edged(r) ? `te${id}-${i}-${k}` : undefined
          // (a run with nothing in it makes no line higher, whatever its size)
          const none = !r.text && !r.br && !r.fld
          if (none && !edit) return null
          o += r.fld ? 1 : r.br ? 1 : r.text.length
          if (edit) {
            const first = k === aside?.k ? '' : undefined
            if (r.fld)
              return (
                <span key={k} data-o={at} data-bul-at={first} data-obj="" contentEditable={false} style={look(r)} onMouseUp={(e) => caretBeside(e.currentTarget, e.clientX)}>
                  {runContent(r, laid, alone)}
                </span>
              )
            return (
              <span key={k} data-o={at} data-bul-at={first} style={none ? { ...look(r), lineHeight: 0, verticalAlign: 'middle' } : look(r)}>
                {r.br ? '\n' : runContent(r, laid, alone)}
              </span>
            )
          }
          const past = !!stop && k > stop.run
          const at0 = stop && k === stop.run && !r.br ? stop.n : undefined
          const shown = (style: CSSProperties) => ({ ...style, ...(past ? { display: 'none' } : {}) })
          const content = (r: TRun) =>
            at0 === undefined ? (
              runContent(r, laid, alone, edge)
            ) : (
              <>
                {(at0 > 0 || dots) && runContent(at0 > 0 && r.math ? r : { ...r, math: undefined, text: r.text.slice(0, at0) }, laid, alone, edge, dots)}
                {at0 < r.text.length && <span style={{ display: 'none' }}>{runContent(r.math ? r : { ...r, text: r.text.slice(at0) }, false, alone)}</span>}
              </>
            )
          if (cast)
            return r.br ? (
              <br key={k} data-c={k} style={past ? { display: 'none' } : undefined} />
            ) : (
              <span key={k} data-c={k} style={shown(look(r))}>
                {content(r)}
              </span>
            )
          const href = openHref(r.href)
          return r.br ? (
            <br key={k} data-r={k} style={past ? { display: 'none' } : undefined} />
          ) : href ? (
            <a key={k} data-r={k} href={href} target="_blank" rel="noreferrer noopener" style={{ color: 'inherit' }}>
              <span style={shown(look(r, !!edge))}>{content(r)}</span>
            </a>
          ) : (
            // (a target that is not followed stays readable, as the address of a cell's link does)
            <span key={k} data-r={k} style={shown(look(r, !!edge))} title={r.href} {...actionData({ jump: r.jump, show: r.show })}>
              {content(r)}
            </span>
          )
        })
        const empty = o === 0
        // (a paragraph that ends in a line break ends in an empty line, which the browser does not draw by itself; see
        // `endsInBreak` in docx/render.tsx)
        const end = [...p.runs].reverse().find((r) => r.fld || r.br || r.text)
        const broken = !!end && !end.fld && (end.br || end.text.endsWith('\n'))
        const words = (
          <>
            {nodes}
            {/* the caret and a composition in an empty paragraph have its text's color (not its font: that moves the line) */}
            {empty &&
              (edit ? (
                <span data-o={0} data-empty="" style={{ color: cssColor(p.end?.color) }}>
                  {'\u200B'}
                </span>
              ) : (
                '\u200B'
              ))}
            {(empty || (stop && p.runs[stop.run]?.br)) && dots}
            {broken && !stop?.within && (
              <span data-o={edit ? o : undefined} data-empty={edit ? '' : undefined} style={{ fontSize: `${p.endSz}pt` }}>
                {'\u200B'}
              </span>
            )}
          </>
        )
        const mark = bullet && (bullet.img && client ? <BulletPicture client={client} live={live} target={bullet.img} text={bullet.text} /> : bullet.text)
        const Para = edit ? EditPara : 'div'
        // A browser may end a line behind a mark (an inline box), and does before a first word longer than the line: the
        // mark would stand alone. Not where lines do not wrap around both: the text is in a box of its own, in which they
        // do. (While it is edited also of an item without text yet: what is typed stays in the same box)
        const marked = text.wrap && !!(bullet ?? (edit && (p.bullet ?? p.emptyBullet)))
        if (marked) ps.whiteSpace = 'nowrap'
        return (
          <Para key={`${i}:${p.ver ?? 0}`} style={ps} data-pa={edit ? String(i) : undefined} data-tabs={laid ? tabStopsAttr(p.tabs) : undefined} {...(edit ? { bullet, apart: aside, room: place.room, client, live } : {})}>
            {bullet && !edit && (
              <span className="de-bul" style={aside ? { ...bulletStyle(bullet, 0), display: 'inline', position: 'relative', borderBlockEnd: undefined, boxShadow: undefined, verticalAlign: `${-aside.mid}px`, paddingInline: `${aside.room}px 0` } : bulletStyle(bullet, place.room)}>
                {aside ? <span style={{ ...bulletStyle(bullet, aside.room), fontSize: undefined, position: 'absolute', textAlignLast: 'start', insetInlineStart: 0, ...(bullet.img ? { insetBlockStart: -aside.mid, lineHeight: 'normal' } : { insetBlockStart: `calc(50% - ${aside.mid}px)`, lineHeight: 0 }) }}>{mark}</span> : mark}
              </span>
            )}
            {marked ? <span style={{ whiteSpace: 'pre-wrap' }}>{words}</span> : words}
          </Para>
        )
      })}
    </div>
  )
  if (!anchored) return body
  // (the box being edited is the whole text box, as one without columns: its outline, and a click on the part of it
  // the text does not reach, which keeps the text being edited and puts the caret at the end of the text it is nearer)
  const onBlank = (e: ReactMouseEvent<HTMLDivElement>) => {
    const inner = e.currentTarget.firstElementChild as HTMLElement | null
    if (e.target !== e.currentTarget || !inner) return
    e.preventDefault()
    e.stopPropagation()
    const range = inner.ownerDocument.createRange()
    range.selectNodeContents(inner)
    range.collapse(e.clientY < inner.getBoundingClientRect().top)
    const sel = getSel(inner)
    sel?.removeAllRanges()
    sel?.addRange(range)
    inner.focus({ preventScroll: true })
  }
  return (
    <div className={box + (edit ? ' de-txt-edit' : '')} style={style} onMouseDown={edit ? onBlank : undefined}>
      {body}
    </div>
  )
})

/** a stroke as SVG says it */
const strokeProps = (look: LineStyle & { w: number }, color: string | undefined) => ({ stroke: color ?? 'none', strokeWidth: look.w, strokeDasharray: look.dash?.join(' '), strokeLinecap: look.cap, strokeLinejoin: look.join, strokeMiterlimit: look.miter })

/**
 * The line `s` along a path where it is more than the path stroked (see `outlineInks`), in `color` (default its own). A
 * see-through line with ends is drawn solid and made see-through as a whole, so that line and ends are of one color
 * where they overlap. With a gradient `color` is its name, and `whole`, where it is as see-through everywhere, that of
 * it with nothing seen through (see `evenly`).
 */
function LineInks({ d, line: s, place, head, tail, transform, color, whole }: { d: string; line: Stroke; place?: 'in' | 'out'; head?: boolean; tail?: boolean; transform?: string; color?: string; whole?: { a: number; color: string } }) {
  // (worked out from every point of the path: not again while they are as they were)
  const inks = useMemo(() => outlineInks(parsePath(d), s, { place, head, tail }).map(({ d, ...ink }) => ({ ...ink, d: pathData(d) })), [d, s, place, head, tail])
  const c = parseColor(color ?? s.c)
  if (!color && !c) return null
  const ended = (head && s.head) || (tail && s.tail)
  const solid = ended ? (c ? { a: c.a, color: `rgb(${c.r},${c.g},${c.b})` } : whole) : undefined
  const see = solid?.a ?? 1
  const ink = solid?.color ?? color ?? cssColor(s.c)
  return (
    <g transform={transform} opacity={see < 1 ? see : undefined}>
      {inks.map(({ d, line, rule }, i) => (line ? <path key={i} d={d} fill="none" {...strokeProps(line, ink)} /> : <path key={i} d={d} fill={ink} fillRule={rule} />))}
    </g>
  )
}

/**
 * A shadow that is its shape scaled or slanted: `children`, a copy of what casts it, in the shadow's color, transformed
 * about its point and blurred, under the shape. CSS `drop-shadow` only moves what it copies.
 */
function CastShadow({ shadow: sh, box, pad, children }: { shadow: Shadow; box: Box; pad: number; children: ReactNode }) {
  const id = `sh${useId().replace(/:/g, '')}`
  const c = parseColor(sh.c)
  if (!c) return null
  const m = shadowMatrix(sh, box)
  // (room for the filter: the box where the shadow puts it, with what hangs over it and the blur)
  const at = [[-pad, -pad], [box.w + pad, -pad], [-pad, box.h + pad], [box.w + pad, box.h + pad]].map(([x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]])
  const room = 1.5 * sh.blur + 2
  const [x0, y0] = [0, 1].map((i) => Math.min(...at.map((p) => p[i])) - room)
  const [x1, y1] = [0, 1].map((i) => Math.max(...at.map((p) => p[i])) + room)
  return (
    <>
      <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
        <filter id={id} filterUnits="userSpaceOnUse" x={x0} y={y0} width={x1 - x0} height={y1 - y0} colorInterpolationFilters="sRGB">
          <feColorMatrix type="matrix" values={`0 0 0 0 ${c.r / 255} 0 0 0 0 ${c.g / 255} 0 0 0 0 ${c.b / 255} 0 0 0 ${c.a} 0`} />
          <feGaussianBlur stdDeviation={sh.blur / 2} />
        </filter>
      </svg>
      <div className="de-cast" aria-hidden ref={inert} style={{ position: 'absolute', inset: 0, pointerEvents: 'none', userSelect: 'none', filter: `url(#${id})` }}>
        <div style={{ position: 'absolute', inset: 0, transformOrigin: '0 0', transform: `matrix(${m.map((v) => +v.toFixed(4)).join(',')})` }}>{children}</div>
      </div>
    </>
  )
}

/** black, as see-through as `color`: of the copy a shadow is made of */
const castInk = (color: string | undefined) => `rgba(0,0,0,${(color && parseColor(color)?.a) ?? 1})`

/** the same for a gradient: as see-through as its most opaque stop, as a PDF has it */
const gradInk = (g: Gradient) => `rgba(0,0,0,${Math.max(0, ...g.stops.map((s) => parseColor(s.c)?.a ?? 1))})`
/** the same for a fill, and for a line */
const fillInk = (fill: Fill) => (fill.t === 'grad' ? gradInk(fill.grad) : castInk(fill.t === 'solid' ? fill.c : undefined))
const lineInk = (s: Stroke) => (s.grad ? gradInk(s.grad) : castInk(s.c))

/** an outer shadow as CSS: of what the element draws (its transparent pixels cast none), turned with it */
function shadowCss(sh: Shadow | undefined): CSSProperties {
  const c = sh && !slanted(sh) && cssColor(sh.c)
  return c ? { filter: `drop-shadow(${+sh.dx.toFixed(2)}px ${+sh.dy.toFixed(2)}px ${+(sh.blur / 2).toFixed(2)}px ${c})` } : {}
}

/** a color with no transparency (`rgba()`, `#rrggbbaa` and `transparent` are not) */
const opaque = (c: string | undefined) => !!c && (/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(c) || /^rgb\(\s*[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?\s*\)$/i.test(c) || (/^[a-z]+$/i.test(c) && c.toLowerCase() !== 'transparent'))

/**
 * What a shadowed shape casts, drawn with no filter where the shape is a plain box: a rectangle, rounded rectangle or
 * ellipse with an opaque fill (and, if any, an opaque solid line, which the shadow takes in as spread) has its own
 * outline for the shadow's, and `box-shadow` draws that without the layer of its own a filter makes (the page paints
 * every filtered element apart: slow on a slide of hundreds). Other shapes keep `shadowCss`.
 */
function boxShadow(el: Extract<SlideEl, { t: 'shape' }>): CSSProperties | undefined {
  const { shadow: sh, stroke: s, fill, box } = el
  const c = sh && cssColor(sh.c)
  if (!sh || !c || slanted(sh) || el.path || fill?.t !== 'solid' || fill.patt || !opaque(cssColor(fill.c))) return undefined
  if (s && (s.dash || s.grad || !(s.w > 0) || !opaque(cssColor(s.c)))) return undefined
  const ss = Math.min(box.w, box.h)
  const r =
    el.geom === 'rect' || el.geom === 'flowChartProcess'
      ? 0
      : el.geom === 'ellipse'
        ? '50%'
        : el.geom === 'roundRect'
          ? Math.max(0, Math.min(ss * ((el.adj?.adj ?? 16667) / 100000), ss / 2))
          : undefined
  if (r === undefined) return undefined
  const f = (n: number) => +n.toFixed(2)
  // (a filter's blur is a standard deviation, a box-shadow's twice that)
  return { borderRadius: r, boxShadow: `${f(sh.dx)}px ${f(sh.dy)}px ${f(sh.blur)}px ${f(s?.algn ? 0 : (s?.w ?? 0) / 2)}px ${c}` }
}

export interface SlideEditing {
  sid: number
  /** [row, column]: the text is a cell's of table `sid` */
  cell?: [number, number]
  text: TextBody
  edit: TextEdit
}

/** path data quoted into a CSS value: numbers and commands, nothing that could end the quote */
const clipPathOf = (d: string | null) => (d !== null && /^[\sA-Za-z0-9.,+-]*$/.test(d) ? `path(evenodd, "${d}")` : undefined)

const flipCss = (b: Box) => (b.flipH || b.flipV ? `scale(${b.flipH ? -1 : 1}, ${b.flipV ? -1 : 1})` : undefined)
/** the same for a path of the box's own SVG */
const flipPath = (b: Box) => (b.flipH || b.flipV ? `translate(${b.flipH ? b.w : 0} ${b.flipV ? b.h : 0}) scale(${b.flipH ? -1 : 1} ${b.flipV ? -1 : 1})` : undefined)

/** the gradient of the line `s` around a `w` × `h` box under the name `id`, which is of this drawing of it alone */
function LineGradient({ id, line: s, w, h, place }: { id: string; line: Stroke; w: number; h: number; place?: 'in' | 'out' }) {
  // (worked out from numbers and colors read as such: nothing of the file's text is in it)
  const def = useMemo(() => ((p) => p && gradientDef(p, id))(s.grad && gradientPaint(s.grad, lineArea(s, w, h, place))), [s, id, w, h, place])
  return def ? <defs dangerouslySetInnerHTML={{ __html: def }} /> : null
}

/** `Effects` as an SVG filter: of the outline alone, the text over it stays as it is. `alone`: the glow without what glows */
function EffectsFilter({ id, fx, w, h, x = 0, y = 0, alone }: { id: string; alone?: boolean; fx: Effects; w: number; h: number; /** where the box is, from the filtered element's corner */ x?: number; y?: number }) {
  const { glow, soft, inner } = fx
  // (room around the box for what goes out of it: the halo, and a line's half outside)
  const pad = (glow?.r ?? 0) * 2 + 32
  const body = inner ? 'shaded' : soft ? 'soft' : 'SourceGraphic'
  return (
    <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
      <filter id={id} filterUnits="userSpaceOnUse" x={x - pad} y={y - pad} width={w + 2 * pad} height={h + 2 * pad} colorInterpolationFilters="sRGB">
        {!!soft && (
          <>
            <feMorphology in="SourceAlpha" operator="erode" radius={soft / 2} />
            <feGaussianBlur stdDeviation={soft / 4} result="faded" />
            <feComposite in="SourceGraphic" in2="faded" operator="in" result="soft" />
          </>
        )}
        {inner && (
          <>
            {/* what is outside the outline, moved and blurred, seen only inside it */}
            <feFlood floodColor={cssColor(inner.c)} result="color" />
            <feComposite in="color" in2="SourceAlpha" operator="out" />
            {/* (moved the other way: what lies outside the far side comes in from the side the shadow falls on) */}
            <feOffset dx={-inner.dx} dy={-inner.dy} />
            <feGaussianBlur stdDeviation={inner.blur / 2} />
            <feComposite in2="SourceAlpha" operator="in" result="shade" />
            <feMerge result="shaded">
              <feMergeNode in={soft ? 'soft' : 'SourceGraphic'} />
              <feMergeNode in="shade" />
            </feMerge>
          </>
        )}
        {glow && (
          <>
            <feMorphology in="SourceAlpha" operator="dilate" radius={glow.r / 2} />
            <feGaussianBlur stdDeviation={glow.r / 4} result="grown" />
            <feFlood floodColor={cssColor(glow.c)} />
            <feComposite in2="grown" operator="in" result="halo" />
            {!alone && (
              <feMerge>
                <feMergeNode in="halo" />
                <feMergeNode in={body} />
              </feMerge>
            )}
          </>
        )}
      </filter>
    </svg>
  )
}

/** in a box placed and turned as `b`: what puts a thing back where the slide has it */
const fromBox = (b: Box) => `translate(${b.w / 2}px, ${b.h / 2}px) rotate(${-(b.rot ?? 0)}deg) translate(${-b.w / 2 - b.x}px, ${-b.h / 2 - b.y}px)`

/**
 * What the path `d` of a shape at `box` shows of a fill laid over a place of the slide (`area`: all of it, for the
 * slide's background; the rectangle around the shape, for a picture that stays upright): a box put back where that is,
 * seen through the outline. The shape's turn and flips move the outline, not what shows in it.
 */
function Under({ d, box, area: { x, y, w, h }, fill, url, tile }: { d: string; box: Box; area: { x: number; y: number; w: number; h: number }; fill: Fill; url: string | null | undefined; tile: [number, number] | null }) {
  const flip: Matrix = [box.flipH ? -1 : 1, 0, 0, box.flipV ? -1 : 1, box.flipH ? box.w : 0, box.flipV ? box.h : 0]
  return (
    <div className="de-under" style={{ position: 'absolute', inset: 0, clipPath: clipPathOf(box.flipH || box.flipV ? pathData(transformPath(parsePath(d), flip)) : d) }}>
      <div style={{ position: 'absolute', left: 0, top: 0, width: w, height: h, transformOrigin: '0 0', transform: `${fromBox(box)} translate(${x}px, ${y}px)`, background: fill.under ? 'var(--de-page, #fff)' : undefined }}>
        <div style={{ position: 'absolute', inset: 0, ...fillCss(fill, url, tile, [w, h]) }} />
      </div>
    </div>
  )
}

function ShapeView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'shape' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  const id = useId().replace(/:/g, '')
  const copied = useContext(Copied)
  const { box, fill } = el
  const isLine = LINE_GEOMS.has(el.geom)
  const { url, painting, tile } = useFillUrl(client, fill, live)
  // (worked out from guides: not again while the shape is as it was, as when something else on its slide is dragged)
  const parts = useMemo(() => shapeParts(el, box.w, box.h), [el, box.w, box.h])
  const flip = flipPath(box)
  const isRect = !isLine && !el.path && (el.geom === 'rect' || el.geom === 'flowChartProcess')
  // one color is painted by the SVG (which can name a url() too); what is more than a color, by a box of CSS under it
  const plain = !isLine && fill?.t === 'solid' && !fill.patt && !fill.under
  const solid = plain ? cssColor(fill.c) : undefined
  // (and so is a gradient that CSS has not: by its name, one for each way a path of the shape is shaded)
  const inked = useMemo(() => {
    if (isLine || fill?.t !== 'grad' || fill.under || !shapeGradient(fill.grad, box.w, box.h)) return undefined
    return [...new Set(parts.map((p) => p.fill).filter((f) => f !== 'none'))].map((mode) => ((f) => gradientDef(shapeGradient(f.t === 'grad' ? f.grad : fill.grad, box.w, box.h)!, `fg${id}${mode ?? ''}`))(pathFill(fill, mode))).join('')
  }, [fill, parts, box.w, box.h, id])
  // (the slide's background, and a picture that stays upright, are drawn by themselves, over their area of the slide)
  const slide = useContext(SlideSize)
  const area = isLine || !fill ? undefined : fill.under ? { x: 0, y: 0, w: slide[0], h: slide[1] } : uprightArea(fill, box)
  const under = area && fill
  const css = !isLine && !plain && !under && !inked ? fillCss(fill, url, tile, [box.w, box.h]) : undefined
  const s = el.stroke
  const w = Math.max(box.w, 1)
  const h = Math.max(box.h, 1)
  // (with a gradient, what draws it in SVG by its name)
  const grad = s?.grad ? `url(#ln${id})` : undefined
  const even = useMemo(() => (s?.grad && (s.head || s.tail) ? ((e) => e && { a: e.a, color: `url(#lw${id})`, line: { ...s, grad: e.grad } })(evenly(s.grad)) : undefined), [s, id])
  const boxed = !isLine && !el.effects ? boxShadow(el) : undefined
  const lined = parts.filter((p) => p.stroke !== false)
  // A line, and an outlined shape with neither fill nor text, takes the pointer on what is drawn of it only: a click
  // inside is for what lies under it (see `.de-hits`). A placeholder, and a shape that draws no outline, keep their box:
  // nothing else of them could be clicked.
  const hollow = !!s && lined.length > 0 && (isLine || !fill || fill.t === 'none') && (!el.text || (!!el.text.empty && !el.text.ph)) && !(editing && !editing.cell && editing.sid === el.sid)
  // (worked out only for a line that has ends: it reads the paths)
  const ends = el.stroke?.head || el.stroke?.tail ? lineEnds(parts, el) : {}
  // (of the box as it is now: also while its text is typed, and as another person sizes it)
  const frame = useMemo(() => frameOfText(el), [el])
  return (
    <div className="de-el" data-de-painting={painting} style={{ ...boxStyle(box), ...(boxed ? {} : shadowCss(el.shadow)) }} data-sid={el.sid !== undefined && el.text ? el.sid : undefined} data-top={el.top} data-unseen={el.unseen || undefined} {...(el.alt && !el.text ? { role: 'img', 'aria-label': el.alt } : {})}>
      {el.shadow && slanted(el.shadow) && (
        <CastShadow shadow={el.shadow} box={box} pad={(s?.w ?? 0) / 2}>
          {/* (a shape with no fill casts its text's shadow too, as in PowerPoint) */}
          <svg width={w} height={h} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
            {parts.map((p, i) => {
              const filled = !isLine && !!fill && fill.t !== 'none' && p.fill !== 'none'
              const line = p.stroke === false ? undefined : s
              if (!filled && !line) return null
              const head = !!line?.head && p === ends.head
              const tail = !!line?.tail && p === ends.tail
              const plain = line && plainOutline(line, line.algn, head, tail)
              return (
                <Fragment key={i}>
                  <path d={p.d} transform={flip} fill={filled ? fillInk(fill!) : 'none'} fillRule="evenodd" {...(plain ? strokeProps({ w: line.w, ...lineStyle(line) }, lineInk(line)) : { stroke: 'none' })} />
                  {line && !plain && <LineInks d={p.d} line={line} color={lineInk(line)} place={line.algn} head={head} tail={tail} transform={flip} />}
                </Fragment>
              )
            })}
          </svg>
          {(!fill || fill.t === 'none') && el.text && !(editing && !editing.cell && editing.sid === el.sid) && <TextView text={el.text} upended={box.flipV} box={box} client={client} live={live} frame={frame} bare cast />}
        </CastShadow>
      )}
      {boxed && <div className="de-shadow" style={{ position: 'absolute', inset: 0, pointerEvents: 'none', ...boxed }} />}
      {el.effects && <EffectsFilter id={`fx${id}`} fx={el.effects} w={w} h={h} />}
      {((outline) => (el.effects ? <div style={{ position: 'absolute', inset: 0, filter: `url(#fx${id})` }}>{outline}</div> : outline))(
        isRect && !s && !under && (solid || css) ? (
          // (a picture is mirrored with it, as in PowerPoint 2016; a pattern is not)
          <div style={{ position: 'absolute', inset: 0, ...(css ?? { background: solid }), transform: fill?.t === 'grad' || fill?.t === 'img' ? flipCss(box) : undefined }} />
        ) : (
          <>
            {under &&
              parts.map((p, i) => (p.fill === 'none' ? null : <Under key={i} d={p.d} box={box} area={area!} fill={pathFill(under, p.fill)} url={url} tile={tile} />))}
            {css &&
              parts.map((p, i) =>
                p.fill === 'none' ? null : (
                  <div key={i} style={{ position: 'absolute', inset: 0, ...(p.fill ? fillCss(pathFill(fill!, p.fill), url, tile, [box.w, box.h]) : css), clipPath: isRect ? undefined : clipPathOf(p.d), transform: flipCss(box) }} />
                ),
              )}
            {(solid || inked || s) && (
              <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
                {inked && <defs dangerouslySetInnerHTML={{ __html: inked }} />}
                {grad && <LineGradient id={`ln${id}`} line={s!} w={box.w} h={box.h} place={s!.algn} />}
                {even && <LineGradient id={`lw${id}`} line={even.line} w={box.w} h={box.h} place={s!.algn} />}
                {parts.map((p, i) => {
                  const paint = p.fill === 'none' ? undefined : inked ? `url(#fg${id}${p.fill ?? ''})` : solid ? (p.fill ? cssColor((pathFill(fill!, p.fill) as { c?: string }).c) : solid) : undefined
                  const line = p.stroke === false ? undefined : s
                  if (!paint && !line) return null
                  // (a path with a line end: its line is not its outline as it is)
                  const head = !!line?.head && p === ends.head
                  const tail = !!line?.tail && p === ends.tail
                  const plain = line && plainOutline(line, line.algn, head, tail)
                  return (
                    <Fragment key={i}>
                      {(paint || plain) && <path d={p.d} transform={flip} fill={paint ?? 'none'} fillRule="evenodd" {...(plain ? strokeProps({ w: line.w, ...lineStyle(line) }, grad ?? cssColor(line.c)) : { stroke: 'none' })} />}
                      {line && !plain && <LineInks d={p.d} line={line} color={grad} whole={even} place={line.algn} head={head} tail={tail} transform={flip} />}
                    </Fragment>
                  )
                })}
              </svg>
            )}
          </>
        ),
      )}
      {editing && !editing.cell && editing.sid === el.sid ? <TextView text={editing.text} edit={editing.edit} upended={box.flipV} box={box} client={client} live={live} frame={frame} /> : el.text && <TextView text={el.text} cast={copied} upended={box.flipV} box={box} client={client} live={live} frame={frame} bare={(!el.fill || el.fill.t === 'none') && !el.stroke} />}
      {/* (the outline again, unseen: a thin one is 12px on the screen for the pointer, at any zoom) */}
      {hollow && (
        <svg className="de-hits" width={w} height={h} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
          {lined.map((p, i) => <path key={i} d={p.d} transform={flip} fill="none" stroke="transparent" style={{ strokeWidth: `max(${s.w}px, calc(12px / var(--de-scale, 1)))` }} />)}
        </svg>
      )}
    </div>
  )
}

/** a chart drawn from its model at its frame's size; its placeholder box where it cannot be drawn */
function ChartView({ el }: { el: Extract<SlideEl, { t: 'chart' }> }) {
  const str = useStrings()
  const url = chartUrl(el.model, el.box.w, el.box.h)
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), ...(url ? {} : { display: 'flex' }) }} data-top={el.top}>
      {url ? <img src={url} lang={el.alt ? undefined : langOf(str)} alt={el.alt ?? str.xlsx.drawings.chart} style={{ position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }} draggable={false} /> : <div className="de-ph" lang={langOf(str)} style={{ width: '100%', height: '100%' }}>{str.xlsx.drawings.chart}</div>}
    </div>
  )
}

/** `own`: the key a document's picture carries to the clipboard (see docx/own-pictures.ts) */
export function PicView({ el, client, live, own }: { el: Extract<SlideEl, { t: 'pic' }>; client: DocumentClient; live: boolean; own?: string }) {
  const file = useMediaUrl(client, el.target, live)
  // (one color made another is worked into the pixels, the rest of the effects with it; others are a filter)
  const keyed = el.fx?.change ? el.fx : undefined
  const url = usePaintedUrl(file, keyed, false)
  const str = useStrings()
  // (one for this copy of the picture: several viewers, and thumbnails, are on one page)
  const id = `fx${useId().replace(/:/g, '')}`
  const { box } = el
  const copied = useContext(Copied)
  let outline = pictureOutline(el, box.w, box.h)
  // what the frame makes of the bitmap, for a copy of the picture as it is seen (see common/copied-pictures.ts)
  const framing: Framing = { w: box.w, h: box.h, crop: el.crop, rot: box.rot, flipH: box.flipH, flipV: box.flipV, clip: outline?.areas }
  // The line is outside of the picture, as PowerPoint has it. That of a plain box, thin or with pointed corners, is a
  // CSS outline, which costs nothing; a CSS outline has no dashes of its own lengths and no rounded corners.
  // (an effect is of what is drawn inside the outline: a plain box is cut to one too, so that its line is in it)
  const s = el.stroke
  const place = s?.algn ?? 'out'
  const cast = !!el.shadow && slanted(el.shadow)
  if (!outline && ((s && (s.dash || s.grad || s.algn || isCompound(s.cmpd) || (s.w > 2 && s.join !== 'miter'))) || el.effects || cast)) {
    const rect = `M0 0H${box.w}V${box.h}H0Z`
    outline = { areas: [rect], lines: [rect] }
  }
  const style: CSSProperties = { ...boxStyle(box), ...(outline ? {} : { overflow: 'hidden' }), ...shadowCss(el.shadow) }
  const top = el.top
  // a plain rectangle needs only a CSS outline
  const line = s && (s.grad ? `url(#${id}l)` : cssColor(s.c))
  if (s && !outline) style.outline = `${s.w}px solid ${line ?? 'transparent'}`
  let img: CSSProperties = { position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }
  // (a cut picture is flipped with its outline, by the box that cuts it)
  const flip = outline ? undefined : flipCss(box)
  if (el.crop) {
    const [l, t, r, b] = el.crop
    const sw = box.w / Math.max(0.01, 1 - l - r)
    const sh = box.h / Math.max(0.01, 1 - t - b)
    // the cropped part is flipped in the frame: about the frame's centre, not the whole picture's
    img = { position: 'absolute', left: -l * sw, top: -t * sh, width: sw, height: sh, ...(flip ? { transformOrigin: `${l * sw + box.w / 2}px ${t * sh + box.h / 2}px` } : {}) }
  }
  if (flip) img.transform = flip
  const levels = keyed ? undefined : pictureSteps(el.fx)
  if (levels) img.filter = `url(#${id})`
  if (el.fx?.alpha !== undefined) img.opacity = el.fx.alpha
  // (not an <img>: a copy of the slide's pictures would take it too)
  const plain = url && url !== 'unsupported' && <div style={{ ...img, background: `url("${url}") 0 0 / 100% 100% no-repeat` }} />
  const shown = copied ? plain : url && url !== 'unsupported' ? <img src={url} data-oe-own={own} data-oe-frame={JSON.stringify(framing)} alt={el.alt ?? ''} style={img} draggable={false} /> : null
  return (
    <div className="de-el" style={style} data-top={top} data-de-painting={(file && !url) || undefined}>
      {levels && (
        <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
          <filter id={id} colorInterpolationFilters="sRGB">
            {levels.gray && <feColorMatrix type="matrix" values={`${`${LUMA.join(' ')} 0 0 `.repeat(3)}0 0 0 1 0`} />}
            {levels.levels.map((l, i) => (
              <feComponentTransfer key={i}>
                <feFuncR type="linear" slope={l.slope[0]} intercept={l.intercept[0]} />
                <feFuncG type="linear" slope={l.slope[1]} intercept={l.intercept[1]} />
                <feFuncB type="linear" slope={l.slope[2]} intercept={l.intercept[2]} />
              </feComponentTransfer>
            ))}
          </filter>
        </svg>
      )}
      {/* several areas cut to their union, which only an SVG clip path says */}
      {outline && outline.areas.length > 1 && (
        <svg width="0" height="0" aria-hidden style={{ position: 'absolute' }}>
          <clipPath id={`${id}c`} clipPathUnits="userSpaceOnUse">
            {outline.areas.map((d, i) => (
              <path key={i} d={d} clipRule="evenodd" />
            ))}
          </clipPath>
        </svg>
      )}
      {cast && url && url !== 'unsupported' && (
        <CastShadow shadow={el.shadow!} box={box} pad={el.stroke?.w ?? 0}>
          <div style={{ position: 'absolute', inset: 0, overflow: 'hidden', clipPath: outline!.areas.length > 1 ? `url(#${id}c)` : clipPathOf(outline!.areas[0]), transform: flipCss(box) }}>
            {plain}
          </div>
        </CastShadow>
      )}
      {el.effects && <EffectsFilter id={`${id}e`} fx={el.effects} w={box.w} h={box.h} />}
      {((drawn) => (el.effects ? <div style={{ position: 'absolute', inset: 0, filter: `url(#${id}e)` }}>{drawn}</div> : drawn))(
        <>
          {outline ? (
            <div style={{ position: 'absolute', inset: 0, overflow: 'hidden', clipPath: outline.areas.length > 1 ? `url(#${id}c)` : clipPathOf(outline.areas[0]), transform: flipCss(box) }}>{shown}</div>
          ) : (
            shown
          )}
          {outline && line && (
            <svg width={Math.max(box.w, 1)} height={Math.max(box.h, 1)} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
              {s!.grad && <LineGradient id={`${id}l`} line={s!} w={box.w} h={box.h} place={place} />}
              {outline.lines.map((d, i) => <LineInks key={i} d={d} line={s!} color={line} place={place} transform={flipPath(box)} />)}
            </svg>
          )}
        </>,
      )}
      {url === 'unsupported' && (
        <div className="de-ph" lang={langOf(str)} style={{ width: '100%', height: '100%' }}>
          {str.pptx.imageOf(el.target?.split('.').pop()?.toUpperCase() ?? '')}
        </div>
      )}
      {el.video && <div className="de-ph" lang={langOf(str)} style={{ position: 'absolute', right: 8, bottom: 8, padding: '2px 6px', border: 0, background: 'var(--de-tip-bg, rgba(0,0,0,.6))', color: 'var(--de-tip-ink, #fff)' }}>▶ {str.pptx.media}</div>}
    </div>
  )
}

// (a CSS `double` border needs three pixels to show as two lines)
const borderWidth = (s: Stroke | undefined) => (s ? Math.max(s.cmpd ? 3 : 1, s.w) : 0)
/** the width a browser makes of it: whole pixels of the screen, rounded down */
const drawnWidth = (s: Stroke | undefined) => {
  const k = globalThis.devicePixelRatio || 1
  return s ? Math.max(1, Math.floor(borderWidth(s) * k + 1e-6)) / k : 0
}

function strokeCss(s: Stroke | undefined) {
  if (!s) return undefined
  let style = 'solid'
  if (s.cmpd) style = 'double'
  else if (s.dash) {
    // (dots: one dash no longer than the line is wide)
    const pattern = s.dash.split(' ')
    style = pattern.length === 2 && Number(pattern[0]) <= s.w * 1.01 ? 'dotted' : 'dashed'
  }
  return `${borderWidth(s)}px ${style} ${cssColor(s.c) ?? 'transparent'}`
}

/** the lines from corner to corner of a cell, under its text */
function Diagonals({ cell }: { cell: TCell }) {
  const lines = [[cell.tlbr, 0, 100] as const, [cell.bltr, 100, 0] as const].filter(([s]) => s)
  if (!lines.length) return null
  return (
    <svg className="de-diag" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden>
      {lines.map(([s, y1, y2]) => (
        <line key={y1} x1={0} y1={y1} x2={100} y2={y2} vectorEffect="non-scaling-stroke" {...strokeProps({ w: Math.max(1, s!.w), ...lineStyle(s!, Math.max(1, s!.w)) }, cssColor(s!.c))} />
      ))}
    </svg>
  )
}

function CellView({ cell, client, live, h, sid, at, editing, width }: { width: number; cell: TCell; client: DocumentClient; live: boolean; h: number; sid?: number; at: [number, number]; editing?: SlideEditing }) {
  const { url, painting, tile } = useFillUrl(client, cell.fill, live)
  const copied = useContext(Copied)
  const fill = fillCss(cell.fill, url, tile, width === undefined ? undefined : [width, h], true)
  const own = editing && editing.sid === sid && editing.cell?.[0] === at[0] && editing.cell[1] === at[1]
  // half of each border is in the cell, and its text begins on the line of the grid, in the middle of it
  const [top, right, bottom, left] = [cell.bt, cell.br, cell.bb, cell.bl].map((s) => drawnWidth(s) / 2)
  const lines = { '--de-over': `${-top}px ${-right}px ${-bottom}px ${-left}px`, '--de-lines': `${top + bottom}px` }
  const text = own ? editing.text : cell.text
  return (
    <td
      data-de-painting={painting}
      data-sid={sid !== undefined && cell.text ? sid : undefined}
      data-cell={sid !== undefined && cell.text ? `${at[0]},${at[1]}` : undefined}
      colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
      rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
      // (the table says which way its columns go; the text of a cell goes by its paragraphs)
      style={{ ...(fill ?? {}), direction: 'ltr', borderLeft: strokeCss(cell.bl), borderRight: strokeCss(cell.br), borderTop: strokeCss(cell.bt), borderBottom: strokeCss(cell.bb), height: h, ...lines }}
    >
      <Diagonals cell={cell} />
      {text && <TextView text={text} cell={text.vert || cell.rowSpan > 1 ? 'fills' : 'grows'} edit={own ? editing.edit : undefined} cast={copied} client={client} live={live} />}
    </td>
  )
}

/**
 * Lines over a table (see `loosened`), placed by its rows as they are laid out: a row grows with its text, also while
 * that is typed. In parts of the whole, so that the zoom does not matter.
 */
function GridLines({ lines, rows, cols, rtl }: { lines: GridLine[]; rows: { cells: TCell[] }[]; cols: number[]; rtl?: boolean }) {
  const ref = useRef<HTMLDivElement>(null)
  useIsoLayoutEffect(() => {
    const over = ref.current!
    const table = over.previousElementSibling as HTMLTableElement
    const [right, below] = Array.from(over.children).slice(lines.length)
    const place = () => {
      const px = (el: Element, side: 'width' | 'height') => parseFloat(winOf(el).getComputedStyle(el)[side])
      const [w, h] = [px(over, 'width'), px(over, 'height')]
      // (not shown: its rows are seen again when it is)
      if (!(w > 0 && h > 0)) return
      // Whatever turns, flips or slants the table (its own box, the shadow of its group, the page around the viewer): the
      // sizes a style has are those before that, and the middle of an element is the middle of its bounding box after it.
      // So the middles, along the ways from that of the whole to its right side and to its bottom, say where things are.
      const middle = (el: Element) => {
        const r = el.getBoundingClientRect()
        return [r.left + r.width / 2, r.top + r.height / 2]
      }
      const o = middle(over)
      const way = (el: Element) => middle(el).map((v, i) => v - o[i])
      const cross = (a: number[], b: number[]) => a[0] * b[1] - a[1] * b[0]
      const [across, down] = [way(right), way(below)]
      const area = cross(across, down)
      /** the middle of an element, in parts of the whole (seen from its edge, nothing can be told: the middle of it) */
      const at = (el: Element) => (Math.abs(area) > 1e-6 * w * h ? [cross(way(el), down), cross(across, way(el))].map((v) => 0.5 + v / area / 2) : [0.5, 0.5])

      const body = table.tBodies[0]
      const [bx, by] = at(body)
      const wide = cols.reduce((a, b) => a + b, 0)
      // the lines between the columns, from the side the first one is at, and those between the rows
      const xs: number[] = []
      if (wide && rows.every((r) => r.cells.length <= cols.length)) {
        const part = px(body, 'width') / w
        xs.push((rtl ? 1 - bx : bx) - part / 2)
        for (const c of cols) xs.push(xs[xs.length - 1] + (c / wide) * part)
      } else {
        // the file does not say the width of every column: they are where the browser put their cells
        const spans = spansOf(rows.map((r) => r.cells))
        rows.forEach((r, ri) => {
          let td = 0
          r.cells.forEach((c, ci) => {
            const cell = c.hidden ? undefined : table.rows[ri].cells[td++]
            if (!cell) return
            const [mid, half] = [at(cell)[0], cell.offsetWidth / w / 2]
            xs[ci] = (rtl ? 1 - mid : mid) - half
            xs[ci + spans[ri][ci][1]] = xs[ci] + 2 * half
          })
        })
        // (no cell begins or ends there)
        for (let i = 1; i < xs.length; i++) xs[i] ??= xs[i - 1]
      }
      const x = (i: number) => (rtl ? 1 - xs[i] : xs[i])
      const high = Array.from(table.rows, (tr) => px(tr, 'height') / h)
      const ys = [by - high.reduce((a, b) => a + b, 0) / 2]
      for (const part of high) ys.push(ys[ys.length - 1] + part)
      // (a column with no width may come out a hair below 0, which is no width to the browser: the one before would stay)
      const pc = (part: number) => `${Math.max(0, part) * 100}%`
      lines.forEach(({ upright, line, from, to }, i) => {
        const [x0, x1] = upright ? [x(line), x(line)] : [x(rtl ? to : from), x(rtl ? from : to)]
        const [y0, y1] = upright ? [ys[from], ys[to]] : [ys[line], ys[line]]
        Object.assign((over.children[i] as HTMLElement).style, { left: `${x0 * 100}%`, width: pc(x1 - x0), top: `${y0 * 100}%`, height: pc(y1 - y0) })
      })
    }
    place()
    const sized = sizeObserver(table, place)
    for (const row of table.rows) sized.observe(row)
    return () => sized.disconnect()
  }, [lines, rows, cols, rtl])
  return (
    <div ref={ref} aria-hidden className="de-stbl-lines">
      {lines.map(({ upright, stroke }, i) => (
        <div key={i} style={upright ? { borderLeft: strokeCss(stroke), transform: 'translateX(-50%)' } : { borderTop: strokeCss(stroke), transform: 'translateY(-50%)' }} />
      ))}
      <i style={{ left: '100%', top: '50%' }} />
      <i style={{ left: '50%', top: '100%' }} />
    </div>
  )
}

function TableView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'table' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  const { rows, lines } = useMemo(() => loosened(el.rows, el.rtl), [el.rows, el.rtl])
  const ref = useRef<HTMLTableElement>(null)
  // The text of a merged cell is out of the way of the rows, as a browser would share its height among them all: they
  // are given what it needs, and again when any of them, or that text, gets another size (typed in, a font loaded).
  // After every drawing, which may have put another text there
  useIsoLayoutEffect(() => {
    const table = ref.current!
    const merged = mergedTexts(table, rows)
    if (!merged.length) return
    const settle = () => void settleRows(table, rows)
    settle()
    // (in the next frame: a row that gets another size while sizes are told is an error of the page)
    const win = winOf(table)
    let frame = 0
    const sized = sizeObserver(table, () => {
      win.cancelAnimationFrame(frame)
      frame = win.requestAnimationFrame(settle)
    })
    for (const el of [...table.rows, ...merged.flatMap((m) => [...m.text.children])]) sized.observe(el)
    const { fonts } = table.ownerDocument
    fonts?.addEventListener('loadingdone', settle)
    return () => {
      sized.disconnect()
      win.cancelAnimationFrame(frame)
      fonts?.removeEventListener('loadingdone', settle)
    }
  })
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), height: 'auto', ...shadowCss(el.shadow) }} data-top={el.top}>
      {el.shadow && slanted(el.shadow) && (
        <CastShadow shadow={el.shadow} box={el.box} pad={8}>
          {solidTable(el.rows) ? (
            <div style={{ position: 'absolute', inset: 0, background: '#000' }} />
          ) : (
            <Copied.Provider value={true}>
              <div style={{ position: 'absolute', left: 0, top: 0, transformOrigin: '0 0', transform: fromBox(el.box) }}>
                <Els els={castEls([el], 0)} client={client} live={live} />
              </div>
            </Copied.Provider>
          )}
        </CastShadow>
      )}
      <table ref={ref} style={el.shadow && slanted(el.shadow) ? { position: 'relative' /* (over that) */ } : undefined} className="de-stbl" aria-label={el.alt} dir={el.rtl ? 'rtl' : undefined}>
        <colgroup>
          {el.cols.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <tbody>
          {rows.map((r, ri) => (
            // (a row whose cells are all merged with those of another has no cell to say its height)
            <tr key={ri} style={{ height: r.h }}>
              {r.cells.map((c, ci) => (c.hidden ? null : <CellView key={ci} cell={c} client={client} live={live} h={r.h} sid={el.sid} at={[ri, ci]} editing={editing} width={el.cols.slice(ci, ci + Math.max(1, c.colSpan)).reduce((a, b) => a + b, 0)} />))}
            </tr>
          ))}
        </tbody>
      </table>
      {lines.length > 0 && <GridLines lines={lines} rows={rows} cols={el.cols} rtl={el.rtl} />}
    </div>
  )
}

/**
 * A diagram's drawing: one object, at its frame. What it holds is placed in the space it was laid out for, and has no
 * `data-top` of its own, so a click on any of it is a click on the frame.
 */
export function DiagramView({ el, client, live, own }: { el: Extract<SlideEl, { t: 'diagram' }>; client: DocumentClient; live: boolean; own?: { at: number; key: string } }) {
  const at = fitDiagram(el)
  return (
    <div className="de-el de-dgm" style={boxStyle(el.box)} data-top={el.top} {...(el.alt ? { role: 'img', 'aria-label': el.alt } : {})}>
      <div style={{ position: 'absolute', left: 0, top: 0, width: el.w, height: el.h, transformOrigin: '0 0', transform: at.k === 1 ? undefined : `translate(${at.x}px, ${at.y}px) scale(${at.k})` }}>
        <Els els={el.els} client={client} live={live} own={own} />
      </div>
    </div>
  )
}

/**
 * What names each element from one drawing of the slide to the next: the element, not its place, so that the text open
 * in one stays open, and keeps the keyboard, when others are put in, taken out or grouped with it. That is the id of its
 * own where it has one (`sid`); `top` is that of its group once it is in one. One that says none, or an id a second time,
 * is told by how many of the same there were before it.
 */
export function elKeys(els: SlideEl[]): string[] {
  const seen = new Map<string, number>()
  return els.map((el) => {
    const name = 'sid' in el && el.sid !== undefined ? `s${el.sid}` : `t${el.top}`
    const n = seen.get(name) ?? 0
    seen.set(name, n + 1)
    return `${name}:${n}`
  })
}

/** elements one over the other, each with what a click on it does in a slide show */
function Els({ els, client, live, editing, own }: { els: SlideEl[]; client: DocumentClient; live: boolean; editing?: SlideEditing; own?: { at: number; key: string } }) {
  const keys = elKeys(els)
  const View = useContext(Copied) ? CopiedEl : ElView
  const view = (el: SlideEl, i: number) => {
    const key = keys[i]
    const drawn = own && own.at === i && el.t === 'pic' ? <PicView key={key} el={el} client={client} live={live} own={own.key} /> : <View key={key} el={el} client={client} live={live} editing={editing} />
    const data = el.action && actionData(el.action)
    // (a box of no size of its own: the element is placed in the slide as before)
    return data ? (
      <div key={key} style={{ display: 'contents' }} {...data}>
        {drawn}
      </div>
    ) : (
      drawn
    )
  }
  // (those of a group with effects are in one element, which the effects are of)
  const run = (from: number, to: number, depth: number): ReactNode[] =>
    groupRuns(els.slice(from, to), depth).map((r) => {
      const [a, b] = [from + r.from, from + r.to]
      return r.fx ? (
        <GroupView key={r.fx.key} fx={r.fx} els={els.slice(a, b)} depth={depth + 1} client={client} live={live} editing={editing} draw={(i, j) => run(a + i, a + j, depth + 1)} />
      ) : (
        view(els[a], a)
      )
    })
  return run(0, els.length, 0)
}

/** `els` cut before and after each chart, as where each part begins and ends */
function betweenCharts(els: SlideEl[]): [number, number][] {
  const out: [number, number][] = []
  els.forEach((el, i) => (i && el.t !== 'chart' && els[i - 1].t !== 'chart' ? (out[out.length - 1][1] = i + 1) : out.push([i, i + 1])))
  return out
}

/**
 * What a group with effects holds (`draw` draws a part of it), `depth` such groups in. The element has no size of its
 * own: what it holds stands in the slide as before, and takes the pointer as before; its filters are of all that is
 * painted in it. Where it holds something that is no part of its shadow and its glow (see `apartIn`), these are made of a
 * copy without that, under what is drawn.
 */
function GroupView({ fx, els, depth, client, live, editing, draw }: { fx: GroupFx; els: SlideEl[]; depth: number; client: DocumentClient; live: boolean; editing?: SlideEditing; draw: (from: number, to: number) => ReactNode }) {
  const id = `gfx${useId().replace(/:/g, '')}`
  const box = boundsOf(els)
  // (the room of its filters, which cut off what is out of it: text may run far over its box)
  const pad = Math.max(64 + Math.max(box.w, box.h) / 2, ...useContext(SlideSize))
  const { shadow: sh, effects: { glow, soft } = {} } = fx
  const apart = apartIn(els, depth)
  const cast = !!sh && (apart || slanted(sh))
  // (the shadow is worked out in the space of the group, turned as it is; the filter of the page is not turned)
  const at = cast ? boundsOf(els, fx.rot) : box
  const turn = rotate(fx.rot ?? 0, 0, 0)
  const moved = sh && { ...sh, dx: turn[0] * sh.dx + turn[2] * sh.dy, dy: turn[1] * sh.dx + turn[3] * sh.dy }
  // Soft edges take away letters that stand on nothing thick (a box with no fill, an unfilled table, text out of its
  // shape), and would take the caret too: while a text in the group is typed in, it is drawn without them (its elements
  // stay, only their filter goes)
  const typed = editing && els.some((e) => 'sid' in e && e.sid === editing.sid) ? editing : undefined
  const edges = typed ? undefined : soft
  const own = apart ? undefined : glow
  const filter = [(own || edges) && `url(#${id})`, !cast && shadowCss(moved).filter].filter(Boolean).join(' ')
  const effects = (name: string, fx: Effects, alone?: boolean) => <EffectsFilter id={id + name} fx={fx} alone={alone} x={box.x - pad} y={box.y - pad} w={box.w + 2 * pad} h={box.h + 2 * pad} />
  const copy = () => (
    <Copied.Provider value={true}>
      <Els els={castEls(typed && !typed.cell ? els.map((e) => (e.t === 'shape' && e.sid === typed.sid ? { ...e, text: typed.text } : e)) : els, depth)} client={client} live={live} />
    </Copied.Provider>
  )
  return (
    <>
      {cast && (
        <div style={{ position: 'absolute', ...boxStyle(at), pointerEvents: 'none' }}>
          <CastShadow shadow={sh} box={at} pad={pad}>
            {(glow || edges) && effects('s', { glow, soft: edges })}
            <div style={{ position: 'absolute', left: 0, top: 0, transformOrigin: '0 0', transform: fromBox(at), filter: glow || edges ? `url(#${id}s)` : undefined }}>{copy()}</div>
          </CastShadow>
        </div>
      )}
      {apart && glow && (
        <div className="de-cast" aria-hidden ref={inert} style={{ position: 'absolute', left: 0, top: 0, pointerEvents: 'none', userSelect: 'none', filter: `url(#${id}g)` }}>
          {effects('g', { glow }, true)}
          {copy()}
        </div>
      )}
      {(own || edges) && effects('', { glow: own, soft: edges })}
      {/* (a chart keeps its edges) */}
      {(soft ? betweenCharts(els) : [[0, els.length]]).map(([from, to]) => (
        <div key={from} className="de-grpfx" style={{ position: 'absolute', left: 0, top: 0, width: 0, height: 0, filter: (soft && els[from].t === 'chart' ? '' : filter) || undefined }}>
          {draw(from, to)}
        </div>
      ))}
    </>
  )
}

function ElView({ el, client, live, editing }: { el: SlideEl; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  switch (el.t) {
    case 'shape':
      return <ShapeView el={el} client={client} live={live} editing={editing} />
    case 'pic':
      return <PicView el={el} client={client} live={live} />
    case 'table':
      return <TableView el={el} client={client} live={live} editing={editing} />
    case 'chart':
      return <ChartView el={el} />
    case 'diagram':
      return <DiagramView el={el} client={client} live={live} />
    case 'placeholder':
      return (
        <div className="de-el de-ph" style={{ ...boxStyle(el.box), display: 'flex' }} data-top={el.top} title={el.alt}>
          {el.label}
        </div>
      )
  }
}

/** in a copy, which is made again with every key typed in its group: only the elements that changed are drawn again */
const CopiedEl = memo(ElView)

export interface SlideViewProps {
  model: SlideModel
  client: DocumentClient
  scale: number
  /** load media (false for far-away thumbnails) */
  live?: boolean
  editing?: SlideEditing
  /** extra layer drawn in slide coordinates (selection handles) */
  overlay?: ReactNode
}

export const SlideView = memo(function SlideView({ model, client, scale, live = true, editing, overlay }: SlideViewProps) {
  const { url, painting, tile } = useFillUrl(client, model.bg, live)
  const bg = fillCss(model.bg, url, tile, [model.w, model.h])
  const tabs = useTabStops(model, editing?.text)
  const size = useMemo<[number, number]>(() => [model.w, model.h], [model.w, model.h])
  return (
    <div ref={tabs} data-de-painting={painting} className={model.hidden ? 'de-slide de-hidden-slide' : 'de-slide'} style={{ width: model.w * scale, height: model.h * scale, imageOrientation: photoTurn(client.info) }}>
      <div className="de-slide-inner" style={{ width: model.w, height: model.h, transform: `scale(${scale})`, ['--de-scale' as string]: scale, background: 'var(--de-page, #fff)', ...(bg ?? {}) }}>
        <SlideSize.Provider value={size}>
          <Els els={model.els} client={client} live={live} editing={editing} />
        </SlideSize.Provider>
        {overlay}
      </div>
    </div>
  )
})
