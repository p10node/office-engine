import { awayLabel } from '../../core/docx/away'
import type { Cur, RowBreak, RowUnits } from './rowcut'
import { cellDecimal } from '../../core/docx/cell-decimal'
import { drawsNothing, gone, goneBlock, goneParagraph, goneRow } from '../../core/docx/hidden'
import { cloneElement, Fragment, isValidElement, memo, useMemo, useReducer, useRef, useState, type CSSProperties, type PointerEvent as RPointerEvent, type ReactNode } from 'react'
import { autoInk, cssColor, runFill } from '../../core/color'
import { formParts, smallCapParts, smallCapSize } from '../../core/docx/capitals'
import { effectOf, fontFeatures } from '../../core/docx/charlook'
import type { Clear, DiagramModel, Float, Block, Border, Inline, ListMarker, Paragraph, ParaStyle, RunStyle, Table, TableCell, TexMath, TrackMark } from '../../core/docx/types'
import { momentOf, timeText } from '../../core/comments'
import { bordered, joinedAt, borderRoom, framed, type Framed } from '../../core/docx/borders'
import { eaFont, gapsIn, gapWidth, hangul, inWord, isKorean, lineParts, ownFace, type EaMetrics, type LinePart } from '../../core/docx/east-asian'
import { eaChar, overFont, scriptParts, wholeLook } from '../../core/docx/scripts'
import { markOnly } from '../../core/docx/sections'
import { CHANGED_FILL, shownIn, TURNED, wrapsTurned } from '../../core/docx/spec'
import { spacingTrim } from './paginate'
import { beside, cellEdges, edgeStyle, spaceOf, type Edges } from '../../core/docx/spacing'
import { columnWidths, fitIn } from '../../core/docx/table-fit'
import { parseLine, screenLine, type LineSide } from '../../core/docx/border-lines'
import { isHidden, rowHeight, shownCell, shownRows, shareOf, tableFrame, tableReach, tableShift, tableSide } from '../../core/docx/table-look'
import { headerRows, headingLevel, listItem, listPlaces, type ListPlace } from '../../core/docx/structure'
import { pictureKey } from './own-pictures'
import { lineDepth, lineRatio, eaRatio } from './line-height'
import { markAttr, tabPieces, tabsAttr } from './tabs'
import { texToMathml } from '../../core/math/tex'
import { mathEl } from '../common/math'
import { anchorName, openHref } from '../../core/url'
import type { DocumentClient } from '../../core/worker/client'
import { chartUrl } from '../common/chart'
import { useIsoLayoutEffect, useMediaUrl } from '../common/hooks'
import { DiagramView, PicView } from '../pptx/Slide'
import { asHighAsText } from '../../core/docx/rel-size'
import { aroundText, fitToText, framesOf, groupElement, pictureElement, turnedSize } from '../../core/docx/shapes'
import { FloatOnPage } from './float'
import { Fit, FlowFloat, indentCss, outdentCss, pictureCss, type Flow } from './flow'
import { byCell, cutByCell, floatSize, placeInCell, takesNoRoom, wrapsText } from '../../core/docx/layout/place'
import { bandsOf, capOf, clearsIn } from '../../core/docx/wrap'
import { encodeStrips, stripsOf } from './beside'
import { boxHeight, onHeight, sayHeight } from './box-height'
import { WordArtView } from './wordart'
import { dict } from '../../core/dict'
import { en, type Strings } from '../strings/en'
import { gapsOf, gridOf, type Gap, type GridCell } from './tables'
import { drawnKey } from './walk'
import { highlight, languageOf, type Token } from '../../core/syntax'
import { sizeObserver, winOf } from '../common/dom'

export interface RenderCtx {
  client: DocumentClient
  /** 0-based page index, -1 while measuring */
  page: number
  pages: number
  /** what a PAGE / NUMPAGES field shows on this page (absent: the page's place and the count) */
  field?: (kind: 'PAGE' | 'NUMPAGES', instr: string | undefined) => string
  measuring: boolean
  /** measuring: a text box is of another height than what was laid out here has it, which is laid out again before it is read */
  stale?: () => void
  editable: boolean
  /** the spaces of two paragraphs are added up (see `DocxMeta`) */
  addSpace?: boolean
  /** tables stand with the text of their first cell in line with the text around them (see `DocxMeta`) */
  oldTables?: boolean
  /** for paper and the web page: headings are heading elements, bookmarks are ids, links to them are followed */
  web?: boolean
  /** for the web page: the text is not on pages, and reflows (see `flow.tsx`) */
  flow?: Flow
  /** shown again (a header row on a later page): no id and no heading element a second time */
  repeat?: boolean
  /** in a table cell */
  cell?: boolean
  /** in a text box */
  boxed?: boolean
  /** in a cell whose text is turned: what is above a line there is at its side on the page */
  turned?: boolean
  /** in the text box of a heading: a heading element cannot hold another */
  inHeading?: boolean
  /** a header or footer: it is on every page, its headings are none of the document's */
  edge?: boolean
  /**
   * the blocks are on a page (or measured for one), in its body or in its header or footer: floats that take no room
   * are drawn where the file puts them (see `takesNoRoom`). Absent: in the line (notes, text boxes, turned cells)
   */
  float?: 'body' | 'hf'
  /** the notes are shown: a mark leads to its own (read only) */
  notes?: boolean
  /** before the id of the note a mark leads to */
  noteId?: string
  /** drawing a note, by its `data-note`: its own mark leads back to the reference ('' while it is measured) */
  noteBack?: string
  /**
   * in a section whose columns are not equal, where the pages give no strips: what text goes round stays in the line,
   * and a drop cap is a paragraph of its own (not in a table cell, which places its floats itself)
   */
  inLine?: boolean
  /** in a table cell: how wide its text is (px), for the floats placed by the cell */
  cellWidth?: number
  /** outside a cell, on pages: how wide the text is (px), for a table that is a share of it */
  textWidth?: number
  /** editing: a column edge of the top-level table `bi` was dragged */
  colResize?: (bi: number, cols: number[]) => void
  /** UI texts (tooltips); English when absent */
  t?: Strings
  /** the size (pt) and the font of text that says none */
  sz?: number
  font?: string
  /** the language of text that says none */
  lang?: string
  /** the line grid the lines stand on: how far apart it has them, pt (see `onGrid`) */
  grid?: number
  /** how much wider each character is by that grid, pt */
  chars?: number
  /** the lines in table cells are on it too (`DocxMeta.gridCells`) */
  gridCells?: boolean
  /** in a cell whose lines are not on it: the grid of the text boxes in it, which are */
  boxGrid?: number
}

const onGrids = new WeakMap<RenderCtx, Map<string, RenderCtx>>()

/** `ctx` for the text of a section with a line grid (none: as it is). The same one each time: a block is drawn again only for another one. */
export function onGrid(ctx: RenderCtx, { grid, chars }: { grid?: number; chars?: number } = {}): RenderCtx {
  if (!grid) return ctx
  let known = onGrids.get(ctx)
  if (!known) onGrids.set(ctx, (known = new Map()))
  const key = `${grid} ${chars}`
  let c = known.get(key)
  if (!c) known.set(key, (c = { ...ctx, grid, chars }))
  return c
}

/** tooltip of a tracked change */
const tcTitle = (ctx: RenderCtx, tc: TrackMark, date: boolean) => {
  const t = ctx.t ?? en
  const what = tc.k === 'ins' ? t.docx.inserted : t.docx.deleted
  const at = date && timeText(momentOf(tc.date, tc.utc), t.locale)
  return `${tc.author ? t.docx.changeBy(what, tc.author) : what}${at ? ` · ${at}` : ''}`
}

const pt = (v: number | undefined) => (v ? `${+v.toFixed(2)}pt` : undefined)
const PX = 96 / 72

const UNDERLINE_STYLE: Record<string, CSSProperties['textDecorationStyle']> = dict({
  double: 'double', dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dashed', dashedHeavy: 'dashed', dashLong: 'dashed',
  wave: 'wavy', wavyHeavy: 'wavy', wavyDouble: 'wavy',
})

const TRACK_COLORS = ['#c0392b', '#1a73e8', '#188038', '#a142f4', '#e37400', '#00838f', '#d01884', '#5f6368']

const authorSlot = new Map<string, number>()

/** one colour per author of tracked changes, given in the order authors are met (as Word does): the first 8 differ */
export function authorColor(author: string | undefined): string {
  const k = author ?? ''
  let i = authorSlot.get(k)
  if (i === undefined) authorSlot.set(k, (i = authorSlot.size))
  return TRACK_COLORS[i % TRACK_COLORS.length]
}

/**
 * `run`'s style as a tracked change: inserted text underlined, deleted text struck through, in the author's colour,
 * with the lines the text has of its own (struck-through text inserted is still struck through). One style for all
 * the lines: solid, as the change's. (Longhands only, here and in `runCss`: React warns when a run's style changes
 * and has both a shorthand and one of its longhands.) `apart`: `letters` draws the line through deleted text.
 */
function trackCss(tc: TrackMark, run: CSSProperties, apart?: boolean): CSSProperties {
  const color = authorColor(tc.author)
  const own = String(run.textDecorationLine ?? '').split(' ').filter((x) => x && x !== 'none')
  const line = tc.k === 'ins' ? 'underline' : apart ? '' : 'line-through'
  return { ...run, color, textDecorationLine: [...new Set([...own, line])].join(' ').trim() || 'none', textDecorationColor: color, textDecorationStyle: 'solid' }
}

/** the fill of a cell of a row, or column, that was put in or deleted: Word's light blue and pink, over its own */
const tint = (tc: TrackMark | null | undefined) => tc && `linear-gradient(${CHANGED_FILL[tc.k]}, ${CHANGED_FILL[tc.k]})`

/**
 * The color of automatic text over a fill, for the element with the fill: white on a dark one, black on a light one.
 * The text inside inherits it, so the nearest fill behind a run counts (the caret is as the text is).
 */
export const inkOver = (fill: string | undefined): CSSProperties => {
  const ink = autoInk(fill)
  return ink ? { color: ink, caretColor: ink } : {}
}

/** `usual`: the size (pt) of text that says none (Word's own, 10, where the document says none). `ea`: its lines are those of an East Asian font (`lineParts`) */
export function runCss(s: RunStyle | undefined, usual = 10, text?: string, ea?: EaMetrics): CSSProperties {
  const css: CSSProperties = {}
  if (!s) return css
  if (s.b) css.fontWeight = 700
  else if (s.b === false) css.fontWeight = 400
  if (s.i) css.fontStyle = 'italic'
  else if (s.i === false) css.fontStyle = 'normal'
  const u = s.u && s.u !== 'none'
  const deco = [u ? 'underline' : '', (s.strike || s.dstrike) && !struckApart(s) ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) css.textDecorationLine = deco
  else if (s.u === 'none' || s.strike === false) css.textDecorationLine = 'none'
  if (u && UNDERLINE_STYLE[s.u!]) css.textDecorationStyle = UNDERLINE_STYLE[s.u!]
  if (s.dstrike && !struckApart(s)) css.textDecorationStyle = 'double'
  if (u && s.uc) css.textDecorationColor = cssColor(s.uc)
  // colors of the model come from the file, a peer or the clipboard: `background` would load a url() in one
  if (s.color) css.color = cssColor(s.color)
  else Object.assign(css, inkOver(runFill(s)))
  if (s.sz) css.fontSize = `${s.va ? s.sz * 0.65 : s.sz}pt`
  // (the line of a run is as high as its font's lines are: see `.de-p` in the style sheet)
  if (s.font) css.fontFamily = s.font
  if (s.font || ea) Object.assign(css, { '--docx-ratio': ea ? eaRatio(ea) : lineRatio(s.font!, s.b, s.i) })
  if (s.hl || s.shd) css.background = cssColor(s.hl ?? s.shd)
  if (s.va) css.verticalAlign = s.va === 'sup' ? 'super' : 'sub'
  if (s.caps) css.textTransform = 'uppercase'
  if (s.spacing) css.letterSpacing = `${s.spacing}pt`
  // (the text of a document has neither, see `.de-doc`, unless the run asks)
  const set = fontFeatures(s, s.sz ?? usual, text)
  if (set.kerning) css.fontKerning = 'normal'
  if (set.ligatures) css.fontVariantLigatures = 'common-ligatures'
  // (raised letters make their line higher, as in Word; smaller ones are raised from where they stand)
  if (s.pos) css.verticalAlign = s.va ? `calc(${s.va === 'sup' ? 0.51 : -0.31}em + ${s.pos}pt)` : `${s.pos}pt`
  if (s.em) Object.assign(css, emphasis(s.em, inSmallCaps(s)))
  const fx = effectOf(s)
  if (fx) {
    if (fx.ink) css.color = fx.ink
    if (fx.line) Object.assign(css, { WebkitTextStroke: `${fx.line}em currentColor`, WebkitTextFillColor: 'transparent' })
    if (fx.under) css.textShadow = fx.under.map(([x, y, c]) => `${x}em ${y}em ${c}`).join(', ')
  }
  return css
}

/** `small`: of small capitals, where the marks are drawn by elements (see `marked`) and those of the browser only take their room */
const emphasis = (em: NonNullable<RunStyle['em']>, small: boolean): CSSProperties => ({
  textEmphasis: `${em === 'circle' ? 'open circle' : em === 'comma' ? 'filled sesame' : 'filled dot'}${small ? ' transparent' : ''}`,
  // (in turned text the sides have other names, see `.de-turn`)
  textEmphasisPosition: em === 'underDot' ? 'var(--de-under, under)' : 'var(--de-over, over)',
})
/** in small capitals (All caps goes before) */
const inSmallCaps = (s: RunStyle) => !!s.smallCaps && !s.caps
/**
 * The line through the text is drawn by an element of its own: it is not the color of the one under it (CSS has one color
 * for both), or the text has letters of two sizes
 */
const struckApart = (s: RunStyle) => (!!s.strike || !!s.dstrike) && ((!!s.uc && !!s.u && s.u !== 'none') || inSmallCaps(s))

/** a line of a box on screen, in a color CSS takes */
const screenBorder = (b: Border, side: LineSide) => screenLine({ ...b, color: cssColor(b.color) ?? 'currentColor' }, side)
/** a layer of a `background` taken apart: its image, and its position, size and repetition */
const imageOf = (layer: string) => layer.slice(0, layer.indexOf('") ') + 2)
const placeOfLayer = (layer: string): string[] => layer.slice(imageOf(layer).length + 1).split(/ \/ | (?=repeat-|border-box)/)

/**
 * The box around a run (w:bdr). Its lines, with their distance from the text, take room on all four sides, as in Word:
 * the line is higher by them (not one of an exact height). `l`, `r`: the text before or after it has the same box, which
 * goes on around it.
 */
function runBoxCss(b: Border, l: boolean, r: boolean, exact?: boolean): CSSProperties {
  const sides = (['top', 'bottom', ...(l ? [] : ['left']), ...(r ? [] : ['right'])] as LineSide[]).map((side) => screenBorder(b, side))
  const line = sides[0].border
  const layers = sides.flatMap((s) => s.layer ?? [])
  const space = b.space ?? 0
  return {
    // (sides of the line, not of the page: the text of a cell can be turned)
    borderBlock: line,
    paddingBlock: `${space}pt`,
    ...(exact ? {} : { lineHeight: boxLine(b) }),
    ...(layers.length ? { backgroundImage: layers.map(imageOf).join(', '), backgroundPosition: layers.map((x) => placeOfLayer(x)[0]).join(', '), backgroundSize: layers.map((x) => placeOfLayer(x)[1]).join(', '), backgroundRepeat: layers.map((x) => placeOfLayer(x)[2]).join(', '), backgroundOrigin: 'border-box', backgroundClip: 'border-box' } : {}),
    ...(l ? {} : { borderInlineStart: line, paddingInlineStart: `${space}pt` }),
    ...(r ? {} : { borderInlineEnd: line, paddingInlineEnd: `${space}pt` }),
    boxDecorationBreak: 'clone',
    WebkitBoxDecorationBreak: 'clone',
  }
}
/** how much the box around text takes of its line on one side (pt), as `boxRoom` of layout/para.ts */
const boxRoom = (b: Border | undefined) => (b ? b.w + (b.space ?? 0) : 0)
/** the height of a line of `.de-p`, see the style sheet, with a box in it */
const boxLine = (b: Border) => `max(var(--docx-least, 0pt), calc(var(--docx-lh, 1) * (var(--docx-ratio, 1.17) * 1em + ${2 * boxRoom(b)}pt)))`
/** the sides ('l', 'r') on which the run beside run `i` has the same box */
function boxSides(runs: Inline[], i: number): string {
  const own = JSON.stringify(boxOf(runs[i]))
  const same = (step: number) => {
    let k = i + step
    // (a run with nothing in it, or with hidden text, is not between the two)
    while (runs[k] && ((runs[k].t === 'text' && !(runs[k] as { text: string }).text) || drawsNothing(runs[k]))) k += step
    const b = boxOf(runs[k])
    return !!b && JSON.stringify(b) === own
  }
  return `${same(-1) ? 'l' : ''}${same(1) ? 'r' : ''}`
}
const boxOf = (x: Inline | undefined): Border | undefined => (x && (x.t === 'text' || x.t === 'ref' || x.t === 'field') ? x.s.bdr : undefined)
/** the style of a run with its box, `sides` of which its neighbours go on with */
const boxed = (css: CSSProperties, s: RunStyle, sides = '', exact?: boolean): CSSProperties => {
  if (!s.bdr) return css
  const box = runBoxCss(s.bdr, sides.includes('l'), sides.includes('r'), exact)
  if (!box.backgroundImage) return { ...css, ...box }
  // (drawn lines are images over the run's fill)
  const { background, ...rest } = css
  return { ...rest, backgroundColor: background as string | undefined, ...box }
}

/**
 * A letter, a number or a sign, with the marks that belong to it: what has an emphasis mark. Letters a virama (or the
 * Khmer and Myanmar sign like it) joins are one, as they are drawn: apart in two elements they lose their joined form.
 */
const MARKED = /([\p{L}\p{N}\p{S}]\p{M}*(?:(?<=[\u094d\u09cd\u0a4d\u0acd\u0b4d\u0c4d\u0ccd\u0d4d\u0dca\u1039\u17d2\u1a60\u1b44\ua9c0]\u200d?)\p{L}\p{M}*)*)/u
/** the marks of `text-emphasis`, half as large as the text */
const MARK = { dot: '\u2022', underDot: '\u2022', circle: '\u25e6', comma: '\ufe45' } as const

/**
 * Text with a mark at each letter that takes no room of its line: `text-emphasis` makes a line higher, by another font's
 * height than Word does. `room`: what the letter at an offset takes for it (see `markRoom`); `look`: how the text in it is drawn,
 * `small`: as small capitals. (Elements in the line, not boxes: a line is broken where it is without them.)
 */
function marked(node: ReactNode, em: NonNullable<RunStyle['em']>, room?: (at: number) => CSSProperties | undefined, look: (text: string) => ReactNode = (text) => text, small?: boolean): ReactNode {
  let o = 0
  const walk = (node: ReactNode): ReactNode => {
    if (Array.isArray(node)) return node.map((x, i) => <Fragment key={i}>{walk(x as ReactNode)}</Fragment>)
    // (text of another script and text between tabs are elements in it)
    if (isValidElement<{ children?: ReactNode }>(node)) return cloneElement(node, {}, walk(node.props.children))
    if (typeof node !== 'string') return node
    return node.split(MARKED).map((t, i) => {
      const at = o
      o += t.length
      return i % 2 ? <span key={i} className="de-em" data-em={MARK[em]} data-under={em === 'underDot' ? '' : undefined} data-small={small ? '' : undefined} style={room?.(at)}>{look(t)}</span> : t && <Fragment key={i}>{look(t)}</Fragment>
    })
  }
  return walk(node)
}

/**
 * The text of a run (as `inScripts` has it) with what puts the lines after its text wrapping breaks below floats: a page
 * keeps them free (`cleared` in paginate.ts), and an empty line goes below too only if it is not without any width; where
 * the browser carries floats on (`carried`), it goes below those itself (also below one that begins further down, which
 * the PDF does not). `clears`: of the breaks to come
 */
function belowFloats(node: ReactNode, clears: (Clear | null)[], carried: boolean): ReactNode {
  if (Array.isArray(node)) return node.map((x, i) => <Fragment key={i}>{belowFloats(x as ReactNode, clears, carried)}</Fragment>)
  if (isValidElement<{ children?: ReactNode }>(node)) return cloneElement(node, {}, belowFloats(node.props.children, clears, carried))
  if (typeof node !== 'string' || !node.includes('\n')) return node
  return node.split(/(?<=\n)/).map((t, i) => {
    const side = t.endsWith('\n') && clears.shift()
    if (!side) return t
    return <Fragment key={i}>{t}<span data-below="" {...(carried ? { className: 'de-wrap', style: { clear: side === 'all' ? 'both' : side } } : { style: { paddingLeft: 0.1 } })} /></Fragment>
  })
}

/** what stands in a run in capitals as it is typed: see `formParts` */
const AS_IS: CSSProperties = { textTransform: 'none' }

/**
 * Text in capitals (the run's own `text-transform` makes them) or in small capitals, as the PDF sets it: the browser's
 * small capitals are of another size, have wide spaces, and like its capitals make two characters of ß. (The smaller
 * letters add nothing to the height of their line.) `usual`: see `runCss`; `room`: of its emphasis marks, by the
 * offset in the text of the run (`from`: of this part of it)
 */
function inCapitals(node: ReactNode, s: RunStyle, usual: number, room?: ReturnType<typeof markRoom>, from = { o: 0 }): ReactNode {
  if (Array.isArray(node)) return node.map((x, i) => <Fragment key={i}>{inCapitals(x as ReactNode, s, usual, room, from)}</Fragment>)
  if (isValidElement<{ children?: ReactNode }>(node)) return node.props.children === undefined ? node : cloneElement(node, {}, inCapitals(node.props.children, s, usual, room, from))
  if (typeof node !== 'string') return node
  const form = (text: string): ReactNode => {
    const parts = formParts(text)
    return parts.length === 1 && !parts[0].kept ? text : parts.map((x, i) => (x.kept ? <span key={i} style={AS_IS}>{x.text}</span> : x.text))
  }
  if (s.caps) return form(node)
  const sz = s.sz ?? usual
  const css: CSSProperties = { fontSize: `${smallCapSize(sz) / sz}em`, lineHeight: 0, textTransform: 'uppercase' }
  // (Chrome leaves out the line under or through the spaces that end text of another size, as if the line ended there)
  const end = / *$/.exec(node)!.index
  const o = from.o
  from.o += node.length
  /** the text [a, b) with its marks */
  const over = (a: number, b: number, look?: (text: string) => ReactNode) => marked(node.slice(a, b), s.em!, room && ((at) => room(o + a + at)), look, !!look)
  const small = (text: string) => <span style={css}>{form(text)}</span>
  return smallCapParts(node).map((p, i) => {
    if (!p.small) return <Fragment key={i}>{s.em ? over(p.from, p.to) : node.slice(p.from, p.to)}</Fragment>
    const text = Math.min(p.to, Math.max(p.from, end))
    return (
      <Fragment key={i}>
        {text > p.from && (s.em ? over(p.from, text, small) : small(node.slice(p.from, text)))}
        {p.to > text && <span style={{ ...css, textDecorationSkipSpaces: 'none' } as CSSProperties}>{node.slice(text, p.to)}</span>}
      </Fragment>
    )
  })
}

/**
 * `text` with the line through it that `struckApart` asks for, or that it has as deleted text (`gone`). A browser puts a
 * line through each letter at the height of its own size, in steps through small capitals; a line under the text is at
 * one height, so there it is that, moved up.
 */
function struck(s: RunStyle, text: ReactNode, gone?: boolean): ReactNode {
  const small = inSmallCaps(s)
  if (!struckApart(s) && !(small && gone)) return text
  const line: CSSProperties = small ? { textDecorationLine: 'underline', textUnderlineOffset: '-0.35em', textDecorationSkipInk: 'none' } : { textDecorationLine: 'line-through' }
  return <span style={{ ...line, textDecorationStyle: s.dstrike && !gone ? 'double' : 'solid', textDecorationColor: 'currentcolor' }}>{text}</span>
}

/**
 * The room emphasis marks take of a line, by the looks of its text, as in the PDF (`withMarks` of layout/para.ts): none
 * where the line has as much more than its text needs, else a quarter of the text's height on their side. The letter has half
 * of it on each side and is moved by that in the line, and back where it is drawn.
 */
function markRoom(text: string, s: RunStyle, ps: ParaStyle, ctx: RenderCtx, fixed?: Fixed): ((at: number) => CSSProperties | undefined) | undefined {
  // (raised and lowered letters are in the line of the text beside them)
  if (!s.em || s.va || (fixed && !fixed.pitch)) return undefined
  const of = fixed ?? { h: 0, sz: ctx.sz ?? 10, font: ctx.font ?? '' }
  const rooms = (lineParts(text, s, of.font) ?? [{ to: text.length, s, ea: undefined }]).map(({ to, s, ea }) => {
    const high = highOf(of, s, ea)
    const line = fixed ? takes(fixed, s, ea) || fixed.h : ps.lineRule === 'atLeast' ? Math.max(ps.line ?? 0, high) : high * (ps.line ?? 1)
    const more = Math.min(high, line) / 4
    if (more <= line - high - raised(s) + 0.001) return { to }
    const [up, down] = s.em === 'underDot' ? ['-', ''] : ['', '-']
    return { to, css: { lineHeight: `${+(line + more).toFixed(3)}pt`, verticalAlign: `${up}${+(more / 2).toFixed(3)}pt`, insetBlockEnd: `${down}${+(more / 2).toFixed(3)}pt` } }
  })
  return (at) => rooms.find((x) => at < x.to)?.css
}

/** what the East Asian text of a paragraph needs elements for */
interface East {
  /** its Korean words are kept whole, and its Chinese or Japanese is not (see `breaksOf`) */
  words?: boolean
  /** the gaps beside its Latin letters and digits */
  gaps?: ShownGap[]
}
interface ShownGap {
  /** the offset it stands before; `inside`: in a text that is one character of the paragraph, the one of that */
  at: number
  inside?: number
  /** pt (0: there is none, but the browser would end a line there, and Word does not) */
  w: number
  /** a line can end at it */
  ends: boolean
}

/** Text with the Korean words in it kept whole. */
function keptWhole(node: ReactNode): ReactNode {
  if (Array.isArray(node)) return node.map((x, i) => <Fragment key={i}>{keptWhole(x as ReactNode)}</Fragment>)
  if (isValidElement<{ children?: ReactNode }>(node)) return cloneElement(node, {}, keptWhole(node.props.children))
  if (typeof node !== 'string' || !hangul.test(node)) return node
  return node.split(new RegExp(`(${hangul.source}+)`)).map((t, i) => (i % 2 ? <span key={i} style={{ wordBreak: 'keep-all' }}>{t}</span> : t))
}

/**
 * Text with the gaps in it: what follows one is in an element that has it before its text (`.de-autospace`). It is no
 * character of the page: the caret, a search and what is copied have the text alone. `at` of them: from the start of the text.
 */
function gapped(node: ReactNode, gaps: ShownGap[]): ReactNode {
  let o = 0
  const walk = (node: ReactNode): ReactNode => {
    if (Array.isArray(node)) return node.map((x, i) => <Fragment key={i}>{walk(x as ReactNode)}</Fragment>)
    if (isValidElement<{ children?: ReactNode }>(node)) return cloneElement(node, {}, walk(node.props.children))
    if (typeof node !== 'string') return node
    const from = o
    o += node.length
    const here = gaps.filter((g) => g.at >= from && g.at < o)
    if (!here.length) return node
    return [
      node.slice(0, here[0].at - from),
      ...here.map(({ at, w, ends }, i) => (
        <span key={at} className="de-autospace" data-keep={ends ? undefined : ''} style={{ '--docx-autospace': `${w}pt` } as CSSProperties}>
          {node.slice(at - from, (here[i + 1]?.at ?? o) - from)}
        </span>
      )),
    ]
  }
  return walk(node)
}

/**
 * Where lines end in East Asian text (`east-asian.ts`): what of `word-break` says it of a whole paragraph; 'both': it has
 * Korean text, whose words are kept, and Chinese or Japanese, whose are not. Undefined: as the browser has it.
 */
function breaksOf(p: Paragraph, ctx: RenderCtx): 'keep-all' | 'break-all' | 'both' | undefined {
  let [kept, cut, korean] = [false, false, false]
  for (const x of p.runs) {
    if ((x.t !== 'text' && x.t !== 'ref') || !eaChar.test(x.text)) continue
    const ko = isKorean(x.s.lang ?? ctx.lang)
    korean ||= ko
    for (const ch of x.text) if (eaChar.test(ch)) inWord(ch, ko) ? (kept = true) : (cut = true)
  }
  if (p.ps.wordWrap === false) return !korean && (kept || cut) ? 'break-all' : undefined
  return kept ? (cut ? 'both' : 'keep-all') : undefined
}

/** Where a bracket opens right after a Korean word: a browser ends lines there, `word-break` or not. */
function bracketsOf(p: Paragraph, ctx: RenderCtx): ShownGap[] {
  const out: ShownGap[] = []
  let o = 0
  let word = false
  for (const x of p.runs) {
    const text = x.t === 'text' ? x.text : ''
    const ko = x.t === 'text' && isKorean(x.s.lang ?? ctx.lang)
    for (let i = 0; i < text.length; i++) {
      if (word && /[([{\u2018\u201c\u3008\u300a\u300c\u300e\u3010\u3014\u3016\uff08\uff3b\uff5b]/.test(text[i])) out.push({ at: o + i, w: 0, ends: false })
      word = eaChar.test(text[i]) && inWord(text[i], ko)
    }
    if (x.t !== 'text') word = false
    o += x.t === 'text' ? text.length : 1
  }
  return out
}

/** the gaps between East Asian and other text in a paragraph (`gapsIn`) */
function gapsOfText(p: Paragraph, ctx: RenderCtx): East['gaps'] {
  // (none beside an object, a ruby or the mark of a note; what stands apart from the text is not in it)
  const texts = p.runs.map((x) => (x.t === 'text' ? x.text : x.t === 'field' ? '1' : lifted(x, ctx) ? '' : x.t === 'ref' && !x.note && !x.ruby && !x.math ? x.text : undefined))
  const gaps = gapsIn(texts, p.ps)
  if (!gaps) return undefined
  const starts: number[] = []
  p.runs.reduce((o, x, i) => ((starts[i] = o), o + (x.t === 'text' ? x.text.length : 1)), 0)
  return gaps.map(({ part, at, next }) => {
    const { s } = p.runs[part] as Extract<Inline, { t: 'text' }>
    const look = lineParts(texts[part]!, s, ctx.font)?.find((x) => at < x.to)?.s ?? s
    const [before, after] = [texts[part]![at], texts[next[0]]![next[1]]]
    const x = p.runs[eaChar.test(before) ? part : next[0]] as Extract<Inline, { t: 'text' }>
    const ends = p.ps.wordWrap === false || !inWord(eaChar.test(before) ? before : after, isKorean(x.s.lang ?? ctx.lang))
    const inside = p.runs[next[0]].t === 'text' ? 0 : next[1]
    return { at: starts[next[0]] + next[1] - inside, ...(inside ? { inside } : {}), w: gapWidth(look.font ?? ctx.font) * (look.sz ?? ctx.sz ?? 10), ends }
  })
}

/** the text of a run (as `inScripts` has it) as it is drawn, where its look needs elements inside. `usual`: see `runCss`; `room`: of its emphasis marks; `gone`: deleted, as a tracked change */
function letters(s: RunStyle, node: ReactNode, usual = 10, room?: ReturnType<typeof markRoom>, gone?: boolean): ReactNode {
  const own = s.em && !inSmallCaps(s) ? marked(node, s.em, room) : node
  return struck(s, s.caps || s.smallCaps ? inCapitals(own, s, usual, room) : own, gone)
}

/**
 * The text of a run with the characters of other scripts in their fonts and sizes: the style of all of it, what goes in
 * it, and whether its lines are those of an East Asian font (of one that is all in one look). `usual`: the font of text
 * that says none. `show` draws a stretch of it (`alone`: all of it).
 */
function inScripts(text: string, s: RunStyle, usual: string | undefined, show: (text: string, alone?: boolean) => ReactNode = (t) => t, fixed?: Fixed): [RunStyle, ReactNode, EaMetrics?, number?] {
  const parts = lineParts(text, s, usual)
  if (!parts || parts.length === 1) {
    const { s: look, ea } = parts?.[0] ?? { s, ea: undefined }
    return [look, show(text, true), ea, fixed && takes(fixed, look, ea)]
  }
  return [
    s,
    parts.map((p, i) => {
      const joins = fontFeatures(p.s, 0, text.slice(p.from, p.to)).ligatures
      const css: CSSProperties = {
        // (a part of another font has lines as high as that font's, as in the PDF; but not in a line of a height of its own)
        ...(p.s.font !== s.font ? { fontFamily: p.s.font } : {}),
        ...(fixed && takes(fixed, p.s, p.ea) ? { lineHeight: `${takes(fixed, p.s, p.ea)}pt` } : {}),
        ...(!fixed && (p.ea || (p.s.font && p.s.font !== s.font)) ? { '--docx-ratio': p.ea ? eaRatio(p.ea) : lineRatio(p.s.font!, p.s.b, p.s.i), ...(s.bdr ? { lineHeight: boxLine(s.bdr) } : {}) } : {}),
        // (the run's ligatures go by all of its text)
        ...(joins !== fontFeatures(s, 0, text).ligatures ? { fontVariantLigatures: joins ? 'common-ligatures' : 'no-common-ligatures' } : {}),
        ...(p.s.sz !== s.sz ? { fontSize: runCss(p.s).fontSize } : {}),
        ...(!p.s.b !== !s.b ? { fontWeight: p.s.b ? 700 : 400 } : {}),
        ...(!p.s.i !== !s.i ? { fontStyle: p.s.i ? 'italic' : 'normal' } : {}),
      }
      const drawn = show(text.slice(p.from, p.to))
      return <Fragment key={i}>{Object.keys(css).length || fixed?.feet ? <span data-foot={footSaid(fixed, p.s, p.ea)} style={css}>{drawn}</span> : drawn}</Fragment>
    }),
  ]
}

/**
 * The look of the guide text of a ruby in one piece: a text of the style sheet is not cut by its scripts, so it is that
 * of the script most of its letters are of, with the fonts of the others after its own.
 */
function guideLook(text: string, s: RunStyle): RunStyle {
  const parts = scriptParts(text, s) ?? []
  const most = new Map<RunStyle, number>()
  for (const p of parts) most.set(p.s, (most.get(p.s) ?? 0) + p.to - p.from)
  const [first, ...rest] = [...most].sort((a, b) => b[1] - a[1]).map(([look]) => look)
  return first ? { ...first, font: rest.reduce((font, look) => overFont(font, look.font), first.font) } : wholeLook(s)
}

/**
 * The line spacing of a paragraph, for the rule of `.de-p`: what multiplies the height its fonts give a line, or the
 * height a line has at least. An exact height is the line's own.
 */
function lineSpacing(ps: ParaStyle): CSSProperties {
  if (ps.line && ps.lineRule === 'exact') return { lineHeight: `${ps.line}pt` }
  const least = ps.line && ps.lineRule === 'atLeast' ? ps.line : 0
  // (both are said: a paragraph in a text box takes neither from the one around the box)
  return { '--docx-lh': least ? 1 : (ps.line ?? 1), '--docx-least': `${least}pt` } as CSSProperties
}

/**
 * A line box of the browser is at least as high as the paragraph's own font makes one, whatever is in it: text in a
 * smaller size than the document's, or in a font of lower lines, would stand in lines higher than the PDF's. So the
 * paragraph takes the look of the text of its lowest line, and what says no size or font of its own gets the
 * document's back (`.de-p[data-strut]`). Undefined where the document's look is the lowest.
 */
function strutFont(p: Paragraph, ctx: RenderCtx): CSSProperties | undefined {
  if (!ctx.sz) return undefined
  const usual = ctx.font ?? ''
  const high = (sz: number, font: string, b?: boolean, i?: boolean) => sz * (font ? lineRatio(font, b, i) : 1)
  let low = high(ctx.sz, usual)
  let out: CSSProperties | undefined
  for (const x of p.runs) {
    if (lifted(x, ctx)) continue
    // (what else stands in a paragraph has a size of its own, or sets its text by the paragraph's)
    if (x.t !== 'text' && x.t !== 'field' && x.t !== 'ref') return undefined
    if (x.t !== 'field' && !x.text) continue
    // (East Asian text has lines of its own: by the parts of the run)
    const parts = x.t === 'field' ? undefined : lineParts(x.text, x.s, usual)
    for (const { s, ea } of parts?.some((p) => p.ea) ? parts : [{ s: x.s, ea: undefined }]) {
      const sz = s.sz ?? ctx.sz
      const font = s.font ?? usual
      const h = ea ? sz * eaRatio(ea) : high(sz, font, s.b, s.i)
      if (h >= low - 0.01) continue
      low = h
      out = { fontSize: `${sz}pt`, ...(font || ea ? ({ fontFamily: font, '--docx-ratio': ea ? eaRatio(ea) : lineRatio(font, s.b, s.i) } as CSSProperties) : {}) }
    }
  }
  // (a list number that says no size would shrink with it)
  return p.marker && !p.marker.s.sz ? undefined : out
}

/**
 * `spare`: what of it the line spacing adds under the line (pt), which may go past the end of a page; `lone`: as much of
 * one that has text before or after it, where that wraps and it is alone on its line (see `layoutRooms`)
 */
interface ObjectRoom {
  css: CSSProperties
  spare: number
  lone?: number
}

/**
 * The room above and below the pictures, charts, shapes and text boxes in the lines of a paragraph, by their runs. A line
 * that one of them makes higher has what a multiple of the line spacing adds as well: so much of the height of its text,
 * not of the picture's. One with text beside it stands on the baseline, with the room below that the text's letters
 * have; one alone is all of its line. As in Word and the PDF (`lineHeight` of layout/para.ts). (What is on one line is
 * known here up to the line breaks in the text, and where it wraps once it is laid out: `--docx-alone`; the browser has
 * half of what a line has over its text above it, so that a picture beside text has as well.)
 */
function objectRooms(p: Paragraph, ctx: RenderCtx): (ObjectRoom | undefined)[] | undefined {
  const drawn = (x: Inline) => (x.t === 'img' ? !x.hidden && x.away === undefined : x.t === 'box' ? !x.hidden : x.t === 'shape' && !x.rule && !!x.h) && !(x as { fl?: Float }).fl
  if (!p.runs.some(drawn)) return undefined
  const { ps } = p
  const more = ps.line && ps.lineRule !== 'atLeast' ? ps.line - 1 : 0
  const out: (ObjectRoom | undefined)[] = []
  /** the objects of the line, and the most its text says (pt): its height, and what is below the baseline (see `lineDepth`) */
  let line: { objs: number[]; high: number; under: number; letters: number } = { objs: [], high: 0, under: 0, letters: 0 }
  const end = () => {
    const { objs, high, under, letters } = line
    const room = (above: number, below: number) => `${+above.toFixed(3)}pt ${+below.toFixed(3)}pt`
    const bare = objs.length ? more * (p.markSz ?? ctx.sz ?? 11) * lineRatio(p.markFont ?? ctx.font ?? '') : 0
    const lone = Math.max(0, bare)
    const alone = room(Math.min(0, bare), lone)
    const extra = more * high
    const gap = under - letters
    for (const i of objs)
      if (high) out[i] = { css: { marginBlock: room(extra / 2 - gap, extra / 2 + under), verticalAlign: 'bottom', '--docx-alone': alone } as CSSProperties, spare: Math.max(0, extra), lone }
      else if (bare) out[i] = { css: { marginBlock: alone, verticalAlign: 'bottom' }, spare: lone }
    line = { objs: [], high: 0, under: 0, letters: 0 }
  }
  p.runs.forEach((x, i) => {
    if (drawn(x)) return void line.objs.push(i)
    if (x.t !== 'text' && x.t !== 'ref' && x.t !== 'field') return
    ;(x.t === 'field' ? '1' : x.text).split('\n').forEach((text, k) => {
      if (k) end()
      // (spaces and tabs have no height beside a picture)
      if (!/[^ \t]/.test(text)) return
      for (const { s, ea } of lineParts(text, x.s, ctx.font) ?? [{ s: x.s, ea: undefined }]) {
        const sz = s.sz ?? ctx.sz ?? 11
        const [under, letters] = lineDepth(s.font ?? ctx.font ?? '', s.b, s.i)
        // (half of what an East Asian character has more than its font's others is below it)
        const usual = lineRatio(s.font ?? ctx.font ?? '', s.b, s.i)
        const ratio = ea ? eaRatio(ea) : usual
        line.high = Math.max(line.high, sz * ratio)
        line.under = Math.max(line.under, sz * (under + (ratio - usual) / 2))
        line.letters = Math.max(line.letters, sz * (ea ? ea.desc : letters))
      }
    })
  })
  end()
  return out
}

/**
 * Lines that are not as high as their text asks for: `h` pt, in a paragraph of exact line height, and in one on the line
 * grid of its section (see `east-asian.ts`), whose steps are `pitch` pt. `sz`, `font`: of text that says none.
 */
interface Fixed {
  h: number
  pitch?: number
  sz: number
  font: string
  /** each stretch of text of one look says how high it is, and what it leaves empty under it (see `underLines`) */
  feet?: ParaStyle
}

/** of an empty line with the paragraph's mark */
const markHigh = (p: Paragraph, fixed: Fixed) => takes(fixed, { sz: p.markSz, font: p.markFont }, eaFont(p.markFont ?? fixed.font))

function fixedLines({ ps }: Paragraph, ctx: RenderCtx): Fixed | undefined {
  const [sz, font] = [ctx.sz ?? 10, ctx.font ?? '']
  if (ps.lineRule === 'exact' && ps.line) return { h: ps.line, sz, font }
  if (!ctx.grid || ps.snapToGrid === false) return undefined
  const h = ps.lineRule === 'atLeast' ? Math.max(ps.line ?? 0, ctx.grid) : Math.max(ps.line ?? 1, 1) * ctx.grid
  return { h, pitch: ctx.grid, sz, font }
}

/** the steps of the grid something `high` pt high takes, pt; 0: no more than the lines have */
function stepsOf({ h, pitch }: Fixed, high: number): number {
  const steps = pitch ? Math.ceil(high / pitch - 0.001) * pitch : 0
  return steps > h ? steps : 0
}

/** how high text of this look makes a line, with the box around it, pt */
const highOf = (fixed: Fixed, s: RunStyle, ea?: EaMetrics) => (s.sz ?? fixed.sz) * (ea ? eaRatio(ea) : lineRatio(s.font ?? fixed.font, s.b, s.i)) + 2 * boxRoom(s.bdr)

/** how much higher it makes the line by being raised or lowered: what of that the room of its box does not hold already */
const raised = (s: RunStyle) => Math.max(0, Math.abs(s.pos ?? 0) - boxRoom(s.bdr))

/** the steps text of this look takes, pt (its emphasis marks take none, see `markRoom`) */
const takes = (fixed: Fixed, s: RunStyle, ea?: EaMetrics): number => (fixed.pitch ? stepsOf(fixed, highOf(fixed, s, ea) + raised(s)) : 0)

/** how much its line has below the baseline for it (a fifth of the letters' height, where the font is not one for East Asian text) */
const belowOf = (fixed: Fixed, s: RunStyle, ea?: EaMetrics) => (ea ? ea.desc * (s.sz ?? fixed.sz) : (highOf(fixed, s) - 2 * boxRoom(s.bdr)) * 0.2) + boxRoom(s.bdr)

/** the looks of the text in the lines of a paragraph, but for spaces: beside an object they have no height (Word) */
const looksOf = (p: Paragraph, fixed: Fixed) => p.runs.flatMap((r): Pick<LinePart, 's' | 'ea'>[] => (r.t === 'text' && /[^ \t\n]/.test(r.text) ? (lineParts(r.text, r.s, fixed.font) ?? [{ s: r.s }]) : []))

/** how much of the foot of a line whose highest text is `high` pt high is empty, pt */
function footOf({ pitch = 0, h }: Fixed, high: number, { lineRule }: ParaStyle): number {
  // (the room of "at least" is above the text)
  return (Math.max(lineRule === 'atLeast' ? pitch : h, Math.ceil(high / pitch - 0.001) * pitch) - high) / 2
}

/** `data-foot` of text of this look */
const footSaid = (fixed: Fixed | undefined, s: RunStyle, ea?: EaMetrics): string | undefined => {
  if (!fixed?.feet) return undefined
  const high = highOf(fixed, s, ea)
  return `${high} ${footOf(fixed, high, fixed.feet) * PX}`
}

/**
 * How much of the foot of each line of a paragraph on the grid is empty, px (see `Lines.under`). Empty: the text that
 * makes a line high leaves more of it than the other text does, so it goes by what is on each line (see `lineFeet`).
 */
function underLines(p: Paragraph, fixed: Fixed): number | '' | undefined {
  if (!fixed.pitch || p.runs.some((x) => x.t !== 'text')) return undefined
  const texts = p.runs.flatMap((x): Pick<LinePart, 's' | 'ea'>[] => (x.t === 'text' && x.text ? (lineParts(x.text, x.s, fixed.font) ?? [{ s: x.s }]) : []))
  if (texts.some(({ s }) => s.em === 'underDot' || s.pos)) return undefined
  const highs = texts.length ? texts.map(({ s, ea }) => highOf(fixed, s, ea)) : [highOf(fixed, { sz: p.markSz, font: p.markFont }, eaFont(p.markFont ?? fixed.font))]
  const feet = highs.map((high) => footOf(fixed, high, p.ps))
  const under = Math.min(...feet)
  if (under < feet[highs.indexOf(Math.max(...highs))] - 0.01) return ''
  return under > 0 ? under * PX : undefined
}

/** a ruby: its text and, over the letters, its guide text */
function rubyTakes(fixed: Fixed, s: RunStyle, ea: EaMetrics | undefined, guide: RunStyle): number {
  if (!fixed.pitch) return 0
  const over = eaFont(guide.font ?? fixed.font)
  return stepsOf(fixed, highOf(fixed, s, ea) * (ea ? 1.15 / 1.3 : 1) + highOf(fixed, guide, over && ownFace(over)) + raised(s))
}

/**
 * A picture, a shape or a text box in lines on the grid: how high its line is, where that is more than the others are,
 * how much of that is below the letters, and how far the object is moved to stand on them, in the middle of the steps.
 */
function objSteps(p: Paragraph, x: Inline, fixed: Fixed): { h: number; low: number; at: CSSProperties } | undefined {
  if ((x.t !== 'img' && x.t !== 'box' && x.t !== 'shape') || x.hidden || (x.t === 'img' && x.away !== undefined)) return undefined
  const high = x.t === 'img' ? (x.group ? x.h : turnedSize(x.w, x.h, x.look?.rot).h) : ((x.t === 'box' && fitsText(x) && boxHeight(x)) || x.h * PX) / PX
  // (alone it has no room below it for letters)
  const texts = looksOf(p, fixed)
  const below = Math.max(0, ...texts.map(({ s, ea }) => belowOf(fixed, s, ea)))
  const h = stepsOf(fixed, high + below)
  const room = (h - high - below) / 2
  // (at least what the paragraph's own font has there, and text that is more steps high than the others, or the line grows)
  const own = fixed.h / 2 - 0.3 * Math.min(...p.runs.flatMap((r) => (r.t === 'text' && r.s.sz ? [r.s.sz] : [])), fixed.sz)
  const low = Math.max(room + below, own, ...texts.map(({ s, ea }) => takes(fixed, s, ea) / 2 - 0.3 * (s.sz ?? fixed.sz)))
  // (a text box stands at the top of its line, the others at the foot)
  return h ? { h, low, at: x.t === 'box' ? { top: `${room}pt` } : { bottom: `${room + below}pt` } } : undefined
}

/**
 * The marker of a list whose first line is on the grid: it makes room above the text only (`lineHeight` of layout/para.ts).
 * How high the line is for it, where that is more than the others are, and how much of that is below the letters.
 */
function markerSteps(p: Paragraph, fixed: Fixed): { h: number; low: number } | undefined {
  const { text, s } = p.marker!
  if (!fixed.pitch || !text) return undefined
  const up = Math.max(...(lineParts(text, s, fixed.font) ?? [{ s, ea: undefined }]).map(({ s, ea }) => highOf(fixed, s, ea) - belowOf(fixed, s, ea) + (s.pos ?? 0)))
  const texts = looksOf(p, fixed)
  const below = Math.max(...(texts.length ? texts : [{ s: { sz: p.markSz, font: p.markFont }, ea: eaFont(p.markFont ?? fixed.font) }]).map(({ s, ea }) => belowOf(fixed, s, ea)))
  const h = stepsOf(fixed, up + below)
  return h ? { h, low: (h - up - below) / 2 + below } : undefined
}

/**
 * Lines of a height of their own are that high whatever is in them. A line box of the browser holds the paragraph's own
 * font at that height, and the runs' beside it: of another font or size they stand a little higher or lower on the same
 * baseline, and the line grows. So the runs take no height of their own (`FLAT`), each in the middle of its letters, and
 * the paragraph has the font of its text (of several sizes, one in the middle), so that they are inside its line.
 */
function fixedFont(p: Paragraph, fixed: Fixed): CSSProperties {
  const height = { lineHeight: `${fixed.h}pt` }
  const text = p.runs.filter((x): x is Extract<Inline, { t: 'text' | 'field' | 'ref' }> => x.t === 'field' || ((x.t === 'text' || x.t === 'ref') && !!x.text))
  if (!text.length) return height
  // (raised or lowered text is smaller, and in the line of the text beside it)
  const own = (text.some((x) => !x.s.va) ? text.filter((x) => !x.s.va) : text).flatMap((x) => scriptParts(x.t === 'field' ? '1' : x.text, x.s)?.map((part) => part.s) ?? [x.s])
  const sizes = [...new Set(own.map((s) => (s.sz ? `${s.sz}pt` : FLAT.fontSize)))]
  return { ...height, fontSize: sizes.length > 1 ? `calc((min(${sizes}) + max(${sizes})) / 2)` : sizes[0], fontFamily: own[0].font ?? FLAT.fontFamily }
}
/** the look of the runs in such a line, but for what they say themselves: the document's font, not the paragraph's */
const FLAT = { lineHeight: 0, fontSize: 'var(--docx-size, inherit)', fontFamily: 'var(--docx-font, inherit)' } as const
/**
 * A run in such a line, `high` pt high where it is more than the line is. (Raised text is moved in it: what stands higher
 * on a line makes it grow.)
 */
const inFixed = (css: CSSProperties, fixed: Fixed | undefined, s?: RunStyle, high?: number): CSSProperties =>
  fixed ? { ...FLAT, ...css, ...(high ? { lineHeight: `${high}pt` } : {}), ...(s?.pos ? { verticalAlign: s.va && (s.va === 'sup' ? 'super' : 'sub'), position: 'relative', bottom: `${s.pos}pt` } : {}) } : css
/** (the marks are drawn by the elements inside, see `marked`) */
const unmarked = (css: CSSProperties, s: RunStyle): CSSProperties => (s.em ? { ...css, textEmphasis: undefined, textEmphasisPosition: undefined } : css)
/** (what has lines of its own in it: the font only) */
const objFixed = (fixed: Fixed | undefined): CSSProperties => (fixed ? { fontSize: FLAT.fontSize, fontFamily: FLAT.fontFamily } : {})

/** the space above and below a paragraph (pt), numbers of their own: a block is drawn again only when one of them changes */
export interface Space {
  above?: number
  below?: number
  /** of a table: the style of the paragraph before it (see `Edges`) */
  prior?: string
  /** the paragraph takes no line: it only ends its section (see `flatEnd`) */
  flat?: boolean
}

/** The space around `b` between its neighbours, as `spaceOf` says it (`edge`: they are those of a table cell, with this before and after it). */
export function spaceAround(b: Block | undefined, prev: Block | undefined, next: Block | undefined, add: boolean | undefined, edge?: Edges): Space {
  if (b?.t === 'tbl') return { prior: prev ? edgeStyle(prev, -1) : edge?.before }
  if (b?.t !== 'p') return {}
  const { before, after } = spaceOf(b, prev, next, add, !!edge, edge)
  return { above: before, below: after }
}

function paraCss(ps: ParaStyle, { above, below }: Space, flow?: boolean): CSSProperties {
  // 'distribute': justified, and the last line is stretched as well (text-align-last does it where the browser knows it)
  const dist = ps.align === 'distribute'
  // (the indents are those of the start and the end of the line: of a right-to-left paragraph the start is its right.) One
  // below zero takes the paragraph out past the margin: a margin of the element, as there is no padding below zero
  const [left, right] = (ps.bidi ? [ps.indR, ps.indL] : [ps.indL, ps.indR]).map((v) => v ?? 0)
  const css: CSSProperties = {
    paddingTop: pt(above),
    paddingBottom: pt(below),
    paddingLeft: pt(Math.max(0, left)),
    paddingRight: pt(Math.max(0, right)),
    ...(left < 0 ? { marginLeft: pt(left) } : {}),
    ...(right < 0 ? { marginRight: pt(right) } : {}),
    textIndent: pt(ps.indFirst),
    // (one of no alignment of its own begins at its start: the right of a right-to-left one, whatever is around it says)
    textAlign: dist ? 'justify' : ((ps.align ?? (ps.bidi ? 'right' : undefined)) as CSSProperties['textAlign']),
    ...(dist ? { textAlignLast: 'justify' as const } : {}),
    ...lineSpacing(ps),
  }
  if (ps.shd) css.background = cssColor(ps.shd)
  // (a page that reflows: indents only as far as there is room)
  if (flow) {
    const both = left > 0 && right > 0
    const pad = left > 0 ? indentCss(left, both) : '0px'
    if (left > 0) css.paddingLeft = pad
    if (right > 0) css.paddingRight = indentCss(right, both)
    if (left < 0) css.marginLeft = outdentCss(left)
    if (right < 0) css.marginRight = outdentCss(right, '0px', true)
    const first = ps.indFirst ?? 0
    // (a hanging indent goes back over the padding of the start; where that side is outdented, into what is left of its margin)
    const start = ps.bidi ? (css.marginRight ?? css.paddingRight) : (css.marginLeft ?? css.paddingLeft)
    if (first) css.textIndent = first > 0 ? `min(${first}pt, 30%)` : outdentCss(first, String(start ?? '0px'), !!ps.bidi)
  }
  return css
}

/** the space and the indents of a paragraph whose text is turned: by its lines, not by the page (a box of borders is not) */
function byLines(css: CSSProperties, bidi: boolean | undefined): CSSProperties {
  const { paddingTop, paddingBottom, paddingLeft, paddingRight, marginLeft, marginRight, ...rest } = css
  const [start, end] = bidi ? [paddingRight, paddingLeft] : [paddingLeft, paddingRight]
  const [outStart, outEnd] = bidi ? [marginRight, marginLeft] : [marginLeft, marginRight]
  return { ...rest, paddingBlockStart: paddingTop, paddingBlockEnd: paddingBottom, paddingInlineStart: start, paddingInlineEnd: end, marginInlineStart: outStart, marginInlineEnd: outEnd }
}

/**
 * The box of a paragraph's borders and its shading: drawn under the text by its `::before`, whose place and lines these
 * are (`.de-boxed`). It stands inside the space before and after the paragraph and between its indents, the lines out
 * past them by their distance from the text; the text stays where it is without borders. Paragraphs one below the
 * other with the same borders share one (`frame`, see `framed`). `first`, `last`: the parts of one that a page break cuts.
 */
function paraBoxCss(p: Paragraph, frame: Framed, css: CSSProperties, first: boolean, last: boolean, flow?: boolean): CSSProperties {
  const { ps } = p
  const { joinTop, joinBottom, hang } = frame
  const layers: string[] = []
  const line = (x: ParaStyle['bTop'], side: LineSide) => {
    if (!x) return 'none'
    const shown = screenBorder(x, side)
    if (shown.layer) layers.push(shown.layer)
    return shown.border
  }
  const side = (x: ParaStyle['bLeft'], ind: number | undefined, out: number) => {
    const past = out + (x ? x.w + (x.space ?? 0) : 0)
    // (where an indent is narrowed to the room there is, the box is too, see `paraCss`)
    if (flow && ind && ind > 0) return `calc(${indentCss(ind, (ps.indL ?? 0) > 0 && (ps.indR ?? 0) > 0)} - ${+past.toFixed(3)}pt)`
    return `${+(Math.max(0, ind ?? 0) - past).toFixed(3)}pt`
  }
  // (of a right-to-left paragraph the start is its right, see `paraCss`)
  const [indL, indR] = ps.bidi ? [ps.indR, ps.indL] : [ps.indL, ps.indR]
  const room = borderRoom(ps, joinTop, joinBottom)
  const [above, below] = [css.paddingTop ?? '0pt', css.paddingBottom ?? '0pt']
  const [top, right, bottom, left] = [
    first ? line(joinTop ? ps.bBetween : ps.bTop, 'top') : 'none',
    line(ps.bRight, 'right'),
    last && !joinBottom ? line(ps.bBottom, 'bottom') : 'none',
    line(ps.bLeft, 'left'),
  ]
  return {
    paddingTop: room.top ? `calc(${above} + ${room.top}pt)` : css.paddingTop,
    paddingBottom: room.bottom ? `calc(${below} + ${room.bottom}pt)` : css.paddingBottom,
    background: undefined,
    '--docx-box': `${first && !joinTop ? above : '0pt'} ${side(ps.bRight, indR, hang.r)} ${last && !joinBottom ? below : '0pt'} ${side(ps.bLeft, indL, -hang.l)}`,
    // (lines that are drawn are layers over the fill)
    '--docx-box-fill': layers.length ? [...layers, css.background].filter(Boolean).join(', ') : (css.background ?? 'none'),
    '--docx-box-t': top,
    '--docx-box-r': right,
    '--docx-box-b': bottom,
    '--docx-box-l': left,
  } as CSSProperties
}

/** how a block stands in the box of its borders, as a string: a block is drawn again only when it changes ('': no borders) */
export function frameOf(blocks: readonly Block[], i: number): string {
  const f = framed(blocks, i)
  return f ? `${+f.joinTop} ${+f.joinBottom} ${f.hang.l} ${f.hang.r}` : ''
}
/** which neighbours are in one box with block `i`, as `frameOf` has it ('': no borders): what its height depends on */
export const joinsOf = (blocks: readonly Block[], i: number): string => {
  const p = blocks[i]
  return p?.t === 'p' && bordered(p.ps) ? joinedAt(blocks, i).map(Number).join(' ') : ''
}
const readFrame = (s: string): Framed => {
  const [t, b, l, r] = s.split(' ').map(Number)
  return { joinTop: !!t, joinBottom: !!b, hang: { l, r } }
}

function Img({ ctx, target, w, h, alt, own }: { ctx: RenderCtx; target: string; w: number; h: number; alt?: string; own?: string }) {
  const url = useMediaUrl(ctx.client, target, !ctx.measuring)
  const size = { width: `${w}pt`, height: `${h}pt` }
  if (ctx.flow && url === 'unsupported') size.width = `min(${w}pt, 100%)`
  if (ctx.measuring || !url) return <span className="de-img-missing" style={{ ...size, borderStyle: 'none' }} />
  if (url === 'unsupported') {
    return (
      <span className="de-img-missing" style={size} title={target}>
        {target.split('.').pop()?.toUpperCase()} image
      </span>
    )
  }
  const img = <img src={url} data-oe-own={own} alt={alt ?? ''} style={ctx.flow ? pictureCss(w, h) : { ...size, verticalAlign: 'bottom', display: 'inline-block' }} draggable={false} />
  if (ctx.flow) return img
  // (in a table cell a picture wider than the cell is cut at its edge, see `.de-tbl .de-pic`: not over the next cell)
  return ctx.cell ? <span className="de-pic" style={{ width: size.width }}>{img}</span> : img
}

/** the alternative texts of a drawing and of what it holds, as one label */
const labelOf = (...texts: (string | undefined)[]) => [...new Set(texts.filter(Boolean))].join(', ') || undefined

/** of a frame of shapes: in a table cell it is cut at the cell's edge as a picture is (see `.de-tbl .de-cut`) */
const shapeClass = (ctx: RenderCtx) => (ctx.cell ? 'de-ddgm de-cut' : 'de-ddgm')

/** a drawing of a `w:pict` beside its picture, at its own size */
function Beside({ ctx, d }: { ctx: RenderCtx; d: DiagramModel }) {
  if (ctx.flow)
    return (
      <Fit w={d.box.w} h={d.box.h} className="de-ddgm">
        <DiagramView el={d} client={ctx.client} live />
      </Fit>
    )
  return (
    <span className={shapeClass(ctx)} style={{ width: d.box.w, height: d.box.h }}>
      {!ctx.measuring && <DiagramView el={d} client={ctx.client} live />}
    </span>
  )
}

/**
 * A picture: its bitmap, or, where more than that is drawn of it, what a slide draws of such a picture, or the whole
 * group it stands in. The picture itself comes first in the page: it is what a selection is drawn round.
 */
function Picture({ ctx, x }: { ctx: RenderCtx; x: Extract<Inline, { t: 'img' }> }) {
  const group = ctx.measuring ? undefined : groupElement(x)
  const el = ctx.measuring || x.group ? undefined : pictureElement(x)
  const own = pictureKey(ctx.client, x)
  const rot = x.group ? undefined : x.look?.rot
  const room = turnedSize(x.w, x.h, rot)
  const boxed = !!(el || x.group || x.beside || rot)
  // (while measuring, a turned picture is the room it takes)
  const drawn = rot && ctx.measuring ? null : el ? (
    <PicView el={el} client={ctx.client} live own={own} />
  ) : group ? (
    <DiagramView el={group} client={ctx.client} live own={{ at: x.group!.first, key: own }} />
  ) : x.group ? null : (
    // (inside a drawing of a fixed size, which shrinks as a whole in a page that reflows)
    <Img ctx={ctx.flow ? { ...ctx, flow: undefined } : ctx} target={x.target} w={x.w} h={x.h} alt={x.alt} own={own} />
  )
  const named = { role: 'img', 'aria-label': labelOf(x.alt, ...(x.group?.alts ?? [])) ?? '' }
  const shown = x.hidden ? null : !boxed ? (
    <Img ctx={ctx} target={x.target} w={x.w} h={x.h} alt={x.alt} own={own} />
  ) : ctx.flow ? (
    <Fit w={room.w * PX} h={room.h * PX} className="de-pic" attrs={named}>
      {drawn}
    </Fit>
  ) : (
    <span className="de-pic" style={{ width: `${room.w}pt`, height: `${room.h}pt` }} {...named}>
      {drawn}
    </span>
  )
  if (!x.beside) return shown
  return (
    <>
      {x.beside.before && <Beside ctx={ctx} d={x.beside.before} />}
      {shown}
      {x.beside.after && <Beside ctx={ctx} d={x.beside.after} />}
    </>
  )
}

const px = (v: string) => parseFloat(v) || 0

/**
 * Gives turned texts that have not the room for their lines the height they need (as `turned` of the PDF): the shortest
 * lines that all stand in the cell, or that take no more room than lines as long as can be. Those of a table together,
 * out of the table while lengths are tried: it is laid out once for all of them, not for each.
 */
function fitTurned(els: HTMLElement[]) {
  for (const el of els) el.style.height = ''
  const at = els.map((el) => {
    const { width, height } = getComputedStyle(el)
    // (`z`: what the page is zoomed by)
    return { el, room: px(width), lo: px(height), hi: TURNED, z: el.getBoundingClientRect().width / (px(width) || 1) || 1 }
  })
  /** how wide the lines are, one beside the other */
  const wide = ({ el, z }: (typeof at)[number]) => [...el.children].reduce((a, x) => {
    const s = getComputedStyle(x)
    return a + x.getBoundingClientRect().width / z + px(s.marginLeft) + px(s.marginRight)
  }, 0)
  const low = at.filter((x) => x.room && x.lo < x.hi && wide(x) > x.room + 0.5)
  if (!low.length) return
  for (const { el, room, hi } of low) Object.assign(el.style, { position: 'absolute', width: `${room}px`, minHeight: '0', height: `${hi}px` })
  const most = low.map((x) => Math.max(x.room, wide(x)) + 0.5)
  while (low.some((x) => x.hi - x.lo > 0.5)) {
    const mid = low.map((x) => (x.lo + x.hi) / 2)
    low.forEach((x, i) => (x.el.style.height = `${mid[i]}px`))
    const over = low.map((x, i) => wide(x) > most[i])
    low.forEach((x, i) => (x[over[i] ? 'lo' : 'hi'] = mid[i]))
  }
  for (const { el, hi } of low) Object.assign(el.style, { position: '', width: '', minHeight: '', height: `${hi}px` })
}

/** Turned text in rows that say their height: wrapped at the height they come to (see `.de-turn[data-wraps]`), or `fitTurned`, unless the last of these rows is of exact height (`cut`). */
function TurnedText({ turn, va, cut, measuring, children }: { turn: 'lr' | 'rl'; va?: string; cut: boolean; measuring: boolean; children: ReactNode }) {
  const host = useRef<HTMLDivElement>(null)
  useIsoLayoutEffect(() => {
    const el = host.current
    let table = el?.closest('table')
    for (let up = table; up; up = up.parentElement?.closest('table')) table = up
    const all = [...(table?.querySelectorAll<HTMLElement>('.de-turn[data-wraps]') ?? [])]
    // (the first of a table sees to all of them, also to those of tables in its cells)
    if (!el || all[0] !== el) return
    const own = new Map<Element, HTMLElement[]>()
    for (const x of all) own.set(x.closest('table')!, [...(own.get(x.closest('table')!) ?? []), x])
    /** how many tables `x` is in */
    const depth = (x: Element | null | undefined): number => (x ? 1 + depth(x.parentElement?.closest('table')) : 0)
    // (a table in a cell first: the cells beside it are as high as that)
    const tables = [...own].sort(([a], [b]) => depth(b) - depth(a)).map(([, els]) => els)
    const fit = () => tables.forEach((els) => fitTurned(els.filter((x) => x.dataset.wraps !== 'cut')))
    fit()
    if (measuring || typeof ResizeObserver === 'undefined') return
    const seen = all.flatMap((x) => [x, ...x.children])
    const sizes = () => seen.map((x) => { const s = getComputedStyle(x); return `${s.width} ${s.height}` }).join()
    // (a font that comes late, a column made wider. Not while the sizes are told: that would be a loop)
    let was = sizes(), frame = 0
    const again = () => {
      frame = 0
      fit()
      was = sizes()
    }
    const watch = sizeObserver(el, () => {
      if (!frame && sizes() !== was) frame = winOf(el).requestAnimationFrame(again)
    })
    for (const x of seen) watch.observe(x)
    return () => {
      watch.disconnect()
      if (frame) winOf(el).cancelAnimationFrame(frame)
    }
  })
  return <div ref={host} className={`de-turn de-turn-${turn}`} data-va={va} data-wraps={cut ? 'cut' : ''}>{children}</div>
}

/**
 * A text box: its shapes, drawn as a slide's, and each text over its shape. A box that fits its text is drawn at the
 * height the text takes; the others keep their size, and what does not fit is cut.
 */
function TextBoxView({ x, ctx: around, obj, fixed, room }: { x: Extract<Inline, { t: 'box' }>; ctx: RenderCtx; obj: Record<string, unknown>; fixed?: Fixed; room?: CSSProperties }) {
  const host = useRef<HTMLSpanElement>(null)
  const ctx = onGrid(around, { grid: around.grid ?? around.boxGrid, chars: around.chars })
  const frames = framesOf(x)
  const grows = frames.length === 1 && frames[0].grow ? frames[0] : undefined
  /** how high the text is, with its insets */
  const [need, setNeed] = useState(0)
  const live = !!grows && !ctx.flow
  const watched = live && !!x.drawing
  const measuring = ctx.measuring ? ctx : undefined
  // (what it holds is in the box, not in the cell the box stands in: as in the PDF)
  const inner = useMemo(() => (ctx.cell || !ctx.boxed ? { ...ctx, cell: false, boxed: true } : ctx), [ctx])
  useIsoLayoutEffect(() => {
    const el = host.current?.querySelector<HTMLElement>(':scope > .de-tframe')
    if (!el || !live) return
    /** how high the text is; the box is told of (not as on screen, where the page may be zoomed) */
    const read = () => {
      const h = parseFloat(getComputedStyle(el).height) || 0
      const fit = fitToText(x.drawing, grows, h, x.h * PX)
      if (h && x.w) sayHeight(x, fit.height, !!measuring)
      return { h, fit }
    }
    if (measuring) {
      // (what is measured is read before it could be drawn again)
      const { h, fit } = read()
      if (!watched) return
      const [top, below] = aroundText(fit, h)
      el.style.marginTop = `${top}px`
      el.style.marginBottom = `${below}px`
      return
    }
    const see = () => setNeed(read().h)
    see()
    const seen = sizeObserver(el, see)
    seen.observe(el)
    return () => seen.disconnect()
  }, [live, watched, measuring, x])
  const fitted = watched && need ? fitToText(x.drawing, grows, need, x.h * PX) : undefined
  const drawing = fitted ? fitted.drawing : x.drawing
  if (ctx.flow) return <FlowBox x={x} ctx={ctx} obj={obj} fixed={fixed} room={room} />
  let at = 0
  return (
    <span {...obj} ref={host} className="de-tbox" {...(labelOf(x.alt, ...(x.alts ?? [])) ? { role: 'group', 'aria-label': labelOf(x.alt, ...(x.alts ?? [])) } : {})} style={{ ...objFixed(fixed), ...room, width: x.w ? `${x.w}pt` : undefined, ...(asHighAsText(x) ? {} : grows || !x.h ? { minHeight: `${x.h}pt` } : { height: `${x.h}pt` }) }}>
      {drawing && !ctx.measuring && (
        <span className="de-ddgm de-draw" style={{ width: drawing.w, height: drawing.h }}>
          <DiagramView el={drawing} client={ctx.client} live />
        </span>
      )}
      {frames.map((own, k) => {
        // (its lines are those of the box as the file has it, as in the PDF)
        const width = x.w ? Math.max(0, own.box.w - own.margins[0] - own.margins[2]) : undefined
        const f = fitted?.frame ?? own
        const l = f.margins[0]
        const [t, b] = fitted ? aroundText(fitted, need) : [f.margins[1], f.margins[3]]
        const [il, it, ir, ib] = f.ins
        // (the shape's text rectangle; turned with the shape, and upside down with one mirrored top to bottom)
        const area = { width, height: Math.max(0, own.box.h - own.margins[1] - own.margins[3]) }
        const turn = (f.box.rot ?? 0) + (f.box.flipV ? 180 : 0)
        const style: CSSProperties = {
          ...(f.grow
            ? { position: 'relative', margin: `${t}px 0 ${b}px ${l}px`, width, ...(f.least ? { minHeight: area.height } : {}) }
            : { position: 'absolute', left: f.box.x + l, top: f.box.y + t, ...area, overflow: 'hidden' }),
          padding: `${it}px ${ir}px ${ib}px ${il}px`,
          justifyContent: f.anchor === 'ctr' ? 'safe center' : f.anchor === 'b' ? 'safe flex-end' : undefined,
          ...(f.vert ? { writingMode: f.vert === 'vert270' ? 'sideways-lr' : 'vertical-rl' } : {}),
          ...(turn % 360 ? { transform: `rotate(${turn}deg)`, transformOrigin: `${f.box.w / 2 - l}px ${f.box.h / 2 - t}px` } : {}),
          ...(f.color ? { color: cssColor(f.color), caretColor: cssColor(f.color) } : inkOver(f.fill)),
        }
        const from = at
        at += f.n
        return (
          <span key={k} className="de-tframe" style={style}>
            {x.blocks.slice(from, at).map((b, i, all) => (
              <BlockView key={from + i} block={b} ctx={b.t === 'tbl' && width !== undefined ? ctxIn(inner, (f.vert ? area.height - it - ib : width - il - ir) / PX) : inner} {...spaceAround(b, beside(all, i, -1), beside(all, i, 1), ctx.addSpace)} frame={frameOf(all, i)} />
            ))}
          </span>
        )
      })}
    </span>
  )
}

/**
 * A text box in a page that reflows. One with one upright text is as wide as there is room, its text wraps in it and
 * it is as high as that takes, its drawing stretched behind. Any other keeps its layout, made smaller as a whole.
 */
function FlowBox({ x, ctx, obj, fixed, room }: { x: Extract<Inline, { t: 'box' }>; ctx: RenderCtx; obj: Record<string, unknown>; fixed?: Fixed; room?: CSSProperties }) {
  const frames = framesOf(x)
  const f = frames[0]
  const one = frames.length === 1 && !f.vert && !f.box.rot && !f.box.flipV && !!x.w
  const named = labelOf(x.alt, ...(x.alts ?? []))
  const attrs = { ...obj, ...(named ? { role: 'group', 'aria-label': named } : {}) }
  const blocks = (from: number, n: number, width: number) => {
    const inner: RenderCtx = { ...ctx, textWidth: undefined, cellWidth: width, flow: { ...ctx.flow!, width } }
    return x.blocks.slice(from, from + n).map((b, i, all) => <BlockView key={from + i} block={b} ctx={inner} {...spaceAround(b, beside(all, i, -1), beside(all, i, 1), ctx.addSpace)} frame={frameOf(all, i)} />)
  }
  const drawing = x.drawing && (
    <span className="de-ddgm de-draw" style={{ width: x.drawing.w, height: x.drawing.h, ...(one ? { transform: `scale(tan(atan2(100cqw, ${x.drawing.w}px)), tan(atan2(100cqh, ${x.drawing.h}px)))`, transformOrigin: '0 0' } : {}) }}>
      <DiagramView el={x.drawing} client={ctx.client} live />
    </span>
  )
  const frameCss = (k: number): CSSProperties => {
    const g = frames[k]
    const [l, t, r, b] = g.margins
    const [il, it, ir, ib] = g.ins
    const turn = (g.box.rot ?? 0) + (g.box.flipV ? 180 : 0)
    return {
      padding: `${it}px ${ir}px ${ib}px ${il}px`,
      justifyContent: g.anchor === 'ctr' ? 'safe center' : g.anchor === 'b' ? 'safe flex-end' : undefined,
      ...(g.vert ? { writingMode: g.vert === 'vert270' ? 'sideways-lr' : 'vertical-rl' } : {}),
      ...(turn % 360 ? { transform: `rotate(${turn}deg)`, transformOrigin: `${g.box.w / 2 - l}px ${g.box.h / 2 - t}px` } : {}),
      ...(g.color ? { color: cssColor(g.color) } : inkOver(g.fill)),
      ...(one ? { position: 'relative', margin: `${t}px ${r}px ${b}px ${l}px`, ...(g.grow && !g.least ? {} : { minHeight: Math.max(0, g.box.h - t - b) }) } : { position: 'absolute', left: g.box.x + l, top: g.box.y + t, width: Math.max(0, g.box.w - l - r), height: Math.max(0, g.box.h - t - b) }),
    }
  }
  if (one)
    return (
      <span {...attrs} className="de-tbox de-flow-box" style={{ ...objFixed(fixed), ...room, width: '100%', maxWidth: `${x.w}pt` }}>
        {drawing && <span className="de-flow-back">{drawing}</span>}
        <span className="de-tframe" style={frameCss(0)}>
          {blocks(0, f.n, Math.max(1, f.box.w - f.margins[0] - f.margins[2] - f.ins[0] - f.ins[2]))}
        </span>
      </span>
    )
  let at = 0
  return (
    <Fit w={(x.w || 0) * PX || f.box.w} h={(x.h || 0) * PX || f.box.h} className="de-tbox" attrs={attrs} style={{ ...objFixed(fixed), ...room }}>
      {drawing}
      {frames.map((g, k) => {
        const from = at
        at += g.n
        return (
          <span key={k} className="de-tframe" style={frameCss(k)}>
            {blocks(from, g.n, Math.max(1, g.box.w - g.margins[0] - g.margins[2]))}
          </span>
        )
      })}
    </Fit>
  )
}

/** what a shape draws: its shapes with the WordArt of their group over them, or its own WordArt */
function ShapeView({ x, ctx }: { x: Extract<Inline, { t: 'shape' }>; ctx: RenderCtx }) {
  if (!x.diagram) return x.wm ? <WordArtView wm={x.wm} w={x.w} h={x.h} /> : null
  return (
    <>
      <DiagramView el={x.diagram} client={ctx.client} live />
      {x.arts?.map(({ wm, box }, i) => (
        <span key={i} style={{ position: 'absolute', left: box.x, top: box.y, width: box.w, height: box.h }}>
          <WordArtView wm={wm} w={(box.w * 3) / 4} h={(box.h * 3) / 4} />
        </span>
      ))}
    </>
  )
}

/** whether this object is drawn out of the line here (see `takesNoRoom`) */
const lifted = (x: Inline, ctx: RenderCtx): x is Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float } =>
  !!ctx.float && takesNoRoom(x) && !(ctx.inLine && !ctx.cell && x.fl.wrap !== 'none')

/** the context of what a float holds: in its own box, not in a cell that would cut it, and nothing of it floats again */
const held = new WeakMap<RenderCtx, RenderCtx>()
function heldIn(ctx: RenderCtx): RenderCtx {
  let c = held.get(ctx)
  if (!c) held.set(ctx, (c = { ...ctx, float: undefined, cell: false }))
  return c
}

/**
 * The character of an object that takes no room (see `takesNoRoom`), with what is drawn of it at its place on the page.
 * While measuring, and in
 * a part of its paragraph after the first (`mark`), it is nothing but the character.
 */
function Floating({ x, ctx, o, obj, mark }: { x: Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float }; ctx: RenderCtx; o: number; obj: Record<string, unknown>; mark?: boolean }) {
  // (the size the PDF draws it in)
  const { w, h, lean } = floatSize(x, ctx.cellWidth)
  const cut = ctx.cellWidth !== undefined && cutByCell(x) && w < x.w * PX
  // (a text box that text goes round is measured: what it grows to is what the lines beside it keep clear)
  if (ctx.measuring && !mark && x.t === 'box' && wrapsText(x))
    return (
      <span {...obj} className="de-float de-float-mark">
        <span data-grown={o} style={{ position: 'absolute', visibility: 'hidden', width: w, ...(asHighAsText(x) ? {} : { minHeight: h }) }}>
          <InlineView x={x} ctx={heldIn(ctx)} o={o} bare />
        </span>
      </span>
    )
  if (ctx.measuring || mark) return <span {...obj} className="de-float de-float-mark" />
  const style: CSSProperties = { fontSize: pt(ctx.sz), fontFamily: ctx.font }
  return (
    <FloatOnPage fl={x.fl} w={w} h={h} lean={lean} grows={asHighAsText(x) ? 'text' : x.t === 'box' ? 'least' : undefined} edge={ctx.float === 'hf'} obj={obj} label={x.t === 'shape' ? x.alt : undefined} className={x.t === 'img' ? (x.beside ? 'de-float-row' : 'de-float-pic') : undefined} style={style}>
      {cut ? (
        // (cut where the cell's text ends, a little past it for the lines of its outline)
        <span style={{ display: 'block', width: '100%', height: '100%', clipPath: 'inset(-6px)' }}>
          <InlineView x={x} ctx={heldIn(ctx)} o={o} bare />
        </span>
      ) : (
        <InlineView x={x} ctx={heldIn(ctx)} o={o} bare />
      )}
    </FloatOnPage>
  )
}

/** an object with text around it, or over or behind the text, in a page that reflows (see `FlowFloat`) */
function FlowObject({ x, ctx, o, obj }: { x: Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float }; ctx: RenderCtx; o: number; obj: Record<string, unknown> }) {
  const flow = ctx.flow!
  const { w, h } = floatSize(x, ctx.cellWidth)
  return (
    <FlowFloat fl={x.fl} w={w} h={h} f={{ ...flow, width: ctx.cellWidth ?? flow.width, cell: ctx.cell }} attrs={{ ...obj, ...(x.t === 'shape' && x.alt ? { role: 'img', 'aria-label': x.alt } : {}) }} className={x.t === 'img' && x.beside ? 'de-flow-row' : undefined} sz={ctx.sz}>
      <InlineView x={x} ctx={heldIn(ctx)} o={o} bare />
    </FlowFloat>
  )
}

/**
 * A TeX formula, drawn by the browser from its MathML (selectable, read by screen readers, printed); the TeX rides
 * along as an annotation. A formula that cannot be drawn shows its source, its reason as the tooltip.
 */
function MathView({ math, sz, attrs, style, fixed }: { math: TexMath; sz?: number; fixed?: Fixed; attrs: { title?: string }; style: CSSProperties }) {
  const display = math.delim === '$$'
  const { node, error } = useMemo(() => texToMathml(math.tex, display), [math.tex, display])
  return (
    <span {...attrs} className="de-math" data-display={display ? '' : undefined} data-error={error ? '' : undefined} title={error ?? attrs.title} style={{ color: style.color, fontWeight: style.fontWeight, background: style.background, ...objFixed(fixed), ...(sz ? { fontSize: `${sz}pt` } : {}) }}>
      {mathEl(node)}
    </span>
  )
}

/** a code block longer than this is shown without colors */
const CODE_COLORED = 50_000

interface CodeTokens {
  toks: Token[]
  /** where each token starts in the paragraph's text */
  starts: number[]
}

/**
 * the colors of a code paragraph's text, worked out once per paragraph and text (an edit makes a new paragraph; its
 * unchanged lines come from the tokenizer's cache)
 */
const codeCache = new WeakMap<Paragraph, { key: string; r: CodeTokens | null }>()

function codeTokens(p: Paragraph): CodeTokens | null {
  // objects count as one character, as they do for the caret
  const text = p.runs.map((x) => (x.t === 'text' ? x.text : '\uFFFC')).join('')
  const key = `${p.code}\u0000${text}`
  const hit = codeCache.get(p)
  if (hit?.key === key) return hit.r
  let r: CodeTokens | null = null
  if (languageOf(p.code) && text.length <= CODE_COLORED) {
    const toks = highlight(p.code, text, CODE_COLORED)
    const starts: number[] = []
    let at = 0
    for (const t of toks) {
      starts.push(at)
      at += t[1].length
    }
    r = { toks, starts }
  }
  codeCache.set(p, { key, r })
  return r
}

/** the colored pieces of the text [a, b) of a code paragraph: only drawn, the run stays as it is */
function codePieces(c: CodeTokens, a: number, b: number): ReactNode[] {
  const { toks, starts } = c
  let lo = 0
  let hi = toks.length - 1
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1
    if (starts[mid] <= a) lo = mid
    else hi = mid - 1
  }
  const out: ReactNode[] = []
  for (let k = lo; k < toks.length && starts[k] < b; k++) {
    const [cls, t] = toks[k]
    const s = Math.max(a, starts[k])
    const e = Math.min(b, starts[k] + t.length)
    if (e <= s) continue
    const piece = t.slice(s - starts[k], e - starts[k])
    out.push(cls ? <span key={k} className={`de-tk-${cls}`}>{piece}</span> : piece)
  }
  return out
}

/** the text of the run has a line under or through it (its own, or a tracked change's): a browser draws none under a tab */
const lined = (x: Inline) => (x.t === 'text' || x.t === 'ref') && (!!x.tc || (!!x.s.u && x.s.u !== 'none') || !!x.s.strike || !!x.s.dstrike)

/**
 * The tabs of the paragraph are laid out (see tabs.ts), each an element of its own: it holds a tab to a place of the
 * page, or tabs the browser would not put or draw as Word does. It sets tab stops; it is indented (the default tab
 * stops count from the text margin, the browser's from where the text starts, and a hanging indent is a stop); or a
 * tab has a line under or through it. (The tabs of a code block stay the browser's, as in an editor of code: its
 * colored text is not cut at its tabs.)
 */
function tabsLaidOut(p: Paragraph): boolean {
  let tab = false
  let line = false
  for (const x of p.runs) {
    if (x.t === 'ref' && x.ptab) return true
    if ((x.t !== 'text' && x.t !== 'ref') || !x.text.includes('\t')) continue
    tab = true
    line ||= lined(x)
  }
  if (!tab) return false
  return !!p.ps.tabs?.length || (p.code === undefined && (line || !!p.ps.indL || (p.ps.indFirst ?? 0) < 0))
}

/**
 * The text of a run as the elements it is drawn in: each tab one, and the text between them up to each line break, where
 * text can stand at a stop past the edge of the paragraph (it is moved there, see tabs.ts); else one.
 */
function tabbedParts(text: string, p: Paragraph, tabs: boolean): string[] {
  if (!tabs || text.length < 2 || !/[\t\n]/.test(text) || !(p.ps.tabs?.some((t) => t.a !== 'left' && t.a !== 'clear') || p.runs.some((x) => x.t === 'ref' && x.ptab))) return [text]
  return text.match(/\t|[^\t\n]*\n|[^\t\n]+/g)!
}

/** whether a line break stands before character `at` of a paragraph */
function breakBefore(p: Paragraph, at: number): boolean {
  let o = 0
  for (const x of p.runs) {
    const n = x.t === 'text' ? x.text.length : 1
    if (at <= o + n) return x.t === 'text' && x.text[at - o - 1] === '\n'
    o += n
  }
  return false
}

/** a note's mark while reading, where the view shows the notes: a link to its text (which the view follows itself) */
const noteLink = (ctx: RenderCtx, note: readonly string[] | undefined, named: object | undefined, child: ReactNode): ReactNode =>
  ctx.notes && note && !ctx.editable && !ctx.measuring ? (
    <a data-note-to={note[1]} role="link" tabIndex={0} {...named}>
      {child}
    </a>
  ) : (
    child
  )

/**
 * What a link of the file is around: a link in view mode. A place in the document has no `href` (the view goes there
 * itself, see `data-anchor`); a target that is not followed stays readable, as the address of a cell's link does.
 */
function linked(ctx: RenderCtx, target: string | undefined, child: ReactNode): ReactNode {
  if (!target || ctx.measuring || ctx.editable) return child
  const href = openHref(target)
  if (href)
    return (
      <a href={href} target="_blank" rel="noreferrer noopener">
        {child}
      </a>
    )
  const anchor = anchorName(target)
  return anchor ? (
    <a href={ctx.web ? `#${anchor}` : undefined} data-anchor={anchor} role="link" tabIndex={0}>
      {child}
    </a>
  ) : (
    <span title={target}>{child}</span>
  )
}

function InlineView({ x, ctx, o, ps = {}, pieces, tabs, box, fixed, room, spare, lone, east, bare, later }: { x: Inline; ctx: RenderCtx; o: number; /** its paragraph's */ ps?: ParaStyle; east?: East; /** of an object in a line (see `objectRooms`) */ room?: CSSProperties; spare?: number; lone?: number; pieces?: ReactNode[]; tabs?: boolean; box?: string; /** the lines have a height of their own (see `Fixed`) */ fixed?: Fixed; /** what is drawn of an object, not its place in the text (see `Floating`) */ bare?: boolean; /** in a part of its paragraph after the first */ later?: boolean }): ReactNode {
  // an object inside a tracked change: outlined in the author's colour (dimmed when deleted)
  const objTc = x.t !== 'text' ? x.tc : undefined
  const obj = bare ? {} : {
    'data-o': o,
    'data-obj': '',
    'data-spare': spare || undefined,
    'data-lone': lone,
    // (a picture, a text box or a drawn shape, not an object that reads as text: see `onDrawn` in edit/input.ts)
    'data-drawn': x.t === 'img' || x.t === 'box' || x.t === 'shape' ? '' : undefined,
    contentEditable: ctx.editable ? false : undefined,
    ...(x.t !== 'text' && x.cm ? { 'data-cm': x.cm.join(' ') } : {}),
    ...(objTc ? { 'data-tc': objTc.k, title: tcTitle(ctx, objTc, false) } : {}),
  } as const
  // (what a run says of its spacing is added to the grid's)
  const wide = (css: CSSProperties, s: RunStyle) => (ctx.chars && s.spacing ? { ...css, letterSpacing: `${s.spacing + ctx.chars}pt` } : css)
  const eastern = (node: ReactNode, s: RunStyle): ReactNode => {
    const n = x.t === 'text' ? x.text.length : 1
    const gaps = east?.gaps?.filter((g) => g.at >= o && g.at < o + n).map((g) => ({ ...g, at: g.at - o + (g.inside ?? 0) }))
    const drawn = gaps?.length ? gapped(node, gaps) : node
    return !east?.words ? drawn : isKorean(s.lang ?? ctx.lang) ? <span style={{ wordBreak: 'keep-all' }}>{drawn}</span> : keptWhole(drawn)
  }
  if (!bare && lifted(x, ctx)) return <Floating x={x} ctx={ctx} o={o} obj={obj} mark={later} />
  if (!bare && ctx.flow && takesNoRoom(x)) return <FlowObject x={x} ctx={ctx} o={o} obj={obj} />
  switch (x.t) {
    case 'text': {
      const tc = x.tc
      const [s, text, ea, high] = inScripts(x.text, x.s, ctx.font, tabs ? (t) => tabPieces(t) : undefined, fixed)
      const span = (
        <span
          data-o={o}
          data-bdr={s.bdr ? '' : undefined}
          data-foot={high === undefined ? undefined : footSaid(fixed, s, ea)}
          lang={x.s.lang}
          style={boxed(inFixed(unmarked(wide(tc ? trackCss(tc, runCss(s, ctx.sz, x.text, ea), inSmallCaps(s)) : runCss(s, ctx.sz, x.text, ea), s), s), fixed, s, high), s, box, !!fixed)}
          data-cm={x.cm?.join(' ')}
          data-tc={tc?.k}
          title={tc ? tcTitle(ctx, tc, true) : undefined}
        >
          {letters(s, eastern(pieces ?? text, s), ctx.sz, markRoom(x.text, x.s, ps, ctx, fixed), tc?.k === 'del')}
        </span>
      )
      // a note's own mark leads back to where the note is called
      if (x.nm && ctx.noteBack !== undefined) {
        if (ctx.web) return <a href={`#noteref-${ctx.noteBack}`}>{span}</a>
        return (
          <button type="button" className="de-note-back" aria-label={(ctx.t ?? en).docx.backToMark(x.text)}>
            {span}
          </button>
        )
      }
      return linked(ctx, x.href, span)
    }
    case 'field': {
      const s = wholeLook(x.s)
      const v = ctx.field ? ctx.field(x.kind, x.instr) : x.kind === 'PAGE' ? (ctx.page >= 0 ? ctx.page + 1 : 1) : ctx.pages || 1
      return (
        <span {...obj} data-bdr={s.bdr ? '' : undefined} style={boxed(inFixed(unmarked(runCss(s, ctx.sz, String(v)), s), fixed, s, fixed && takes(fixed, s, eaFont(s.font ?? ctx.font))), s, box, !!fixed)}>
          {letters(s, eastern(String(v), s), ctx.sz, markRoom(String(v), s, ps, ctx, fixed))}
        </span>
      )
    }
    case 'ref': {
      if (x.math) return <MathView attrs={obj} math={x.math} style={runCss(x.s, ctx.sz)} sz={x.s.sz} fixed={fixed} />
      // (tabs of its own are counted over all of its text; text beside a tab is in an element, which can be moved to a stop past the edge)
      const [s, text, ea, high] = (x.ptab || x.tabs) && tabs ? [wholeLook(x.s), tabPieces(x.text, x.ptab, x.tabs, true)] : inScripts(x.text, x.s, ctx.font, tabs ? (t, alone) => (alone || t.includes('\t') ? tabPieces(t, undefined, undefined, true) : <span>{t}</span>) : undefined, fixed)
      const guide = x.ruby && guideLook(x.ruby.text, x.ruby.s)
      const line = fixed && guide ? rubyTakes(fixed, s, ea, guide) : high
      // what the mark of a note says of it to a screen reader, on the link to it while reading
      const named =
        x.note && x.text && ctx.noteId !== undefined && !ctx.repeat
          ? { 'aria-label': (ctx.t ?? en).docx[x.note[0] === 'foot' ? 'footnote' : 'endnote'](x.text), 'aria-details': `${ctx.noteId}note-${x.note.join('-')}` }
          : undefined
      return noteLink(
        ctx,
        x.note,
        named,
        // (the reference of a note with a mark of its own shows nothing: the caret does not stop at it, a tracked change has no box around it)
        <span {...obj} data-bdr={s.bdr ? '' : undefined} lang={x.s.lang} data-note={x.note && !ctx.repeat ? x.note.join('-') : undefined} {...(named && !ctx.notes ? { role: 'doc-noteref', ...named } : {})} {...(x.note && !x.text ? { contentEditable: undefined } : {})} style={boxed(inFixed(x.note && !x.text ? { ...runCss(s, ctx.sz), outline: 'none' } : x.ruby && !fixed ? wide(runCss(s, ctx.sz, x.text, ea), s) : unmarked(wide(runCss(s, ctx.sz, x.text, ea), s), s), fixed, s, line), s, box, !!fixed)}>
          {x.ruby && guide ? (
            <span className={fixed ? 'de-flat' : x.s.pos || x.s.va ? 'de-apart' : undefined}>
              <ruby style={{ whiteSpace: 'nowrap' }}>
                {letters(inSmallCaps(s) ? s : { ...s, em: undefined }, text, ctx.sz)}
                {/* (drawn by the style sheet: it is not copied, and the End key does not stop at it) */}
                <rt style={{ ...runCss({ ...guide, smallCaps: undefined }, ctx.sz, x.ruby.text), ...(x.ruby.s.smallCaps ? { fontVariant: 'small-caps' } : {}) }} data-guide={x.ruby.text} />
              </ruby>
            </span>
          ) : (
            letters(s, x.clears ? belowFloats(eastern(text, s), [...x.clears], !!(ctx.flow || ctx.cell)) : x.note || x.math ? text : eastern(text, s), ctx.sz, markRoom(x.text, x.s, ps, ctx, fixed))
          )}
        </span>,
      )
    }
    case 'img': {
      // (hidden: the run is there, and nothing of it is shown)
      if (x.hidden && !x.beside) return <span {...obj} />
      const img =
        x.away !== undefined ? (
          // (not in the document: a box with its alt text, the same wherever the page is drawn; nothing is fetched)
          <span className="de-away" role="img" aria-label={awayLabel({ alt: x.alt, away: x.away })} title={x.away.length > 200 ? `${x.away.slice(0, 200)}…` : x.away}>
            {awayLabel({ alt: x.alt, away: x.away })}
          </span>
        ) : (
          <Picture ctx={ctx} x={x} />
        )
      return (
        // (the picture has it, not the text it is in)
        <span {...obj} data-room={room ? '' : undefined} style={fixed ? FLAT : room && ({ ...room, marginBlock: undefined, verticalAlign: undefined, '--docx-room': room.marginBlock } as CSSProperties)}>
          {linked(ctx, x.href, img)}
        </span>
      )
    }
    case 'box':
      return x.hidden ? <span {...obj} /> : <TextBoxView x={x} ctx={ctx} obj={obj} fixed={fixed} room={room} />
    case 'shape': {
      if (x.rule) return <span {...obj} className="de-rule" style={{ width: `${x.rule.share * 100}%`, height: `${x.h}pt`, background: cssColor(x.rule.color) }} />
      // a chart drawn at its size (pt), else (and while measuring) its label in a box of that size
      const url = x.chart && !ctx.measuring ? chartUrl(x.chart, (x.w * 96) / 72, (x.h * 96) / 72) : ''
      if (url) return <img {...obj} src={url} alt={x.alt ?? x.label} style={{ ...(ctx.flow ? pictureCss(x.w, x.h) : { width: `${x.w}pt`, height: `${x.h}pt`, verticalAlign: 'bottom', display: 'inline-block' }), ...room }} draggable={false} />
      if (ctx.flow && (x.diagram || (x.wm && x.w && x.h)))
        return (
          <Fit w={x.w * PX} h={x.h * PX} className="de-ddgm" attrs={{ ...obj, ...(x.alt ? { role: 'img', 'aria-label': x.alt } : {}) }} style={room}>
            <ShapeView x={x} ctx={ctx} />
          </Fit>
        )
      // a diagram's shapes, as a slide shows them (while measuring, the room they take)
      if (x.diagram || (x.wm && x.w && x.h))
        return (
          <span {...obj} className={x.label ? 'de-ddgm' : shapeClass(ctx)} style={{ ...room, width: `${x.w}pt`, height: `${x.h}pt` }} {...(x.alt ? { role: 'img', 'aria-label': x.alt } : {})}>
            {!ctx.measuring && <ShapeView x={x} ctx={ctx} />}
          </span>
        )
      return x.label ? (
        <span {...obj} className="de-ph" style={{ ...room, width: ctx.flow ? `min(${x.w}pt, 100%)` : `${x.w}pt`, height: `${x.h}pt` }}>
          {x.label}
        </span>
      ) : (
        <span {...obj} style={fixed ? FLAT : undefined} />
      )
    }
  }
}

/** the bookmarks of the paragraphs in the blocks, at any depth */
function namesIn(blocks: Block[], into = new Set<string>()): Set<string> {
  for (const b of blocks) {
    if (b.t === 'p') {
      for (const name of b.bm ?? []) into.add(name)
      for (const x of b.runs) if (x.t === 'box') namesIn(x.blocks, into)
    } else if (b.t === 'tbl') for (const row of b.rows) for (const c of row.cells) namesIn(c.blocks, into)
  }
  return into
}

/** of the look of a run, what is drawn behind and through its text: a box in it does not take that over */
function inkCss(s: RunStyle | undefined): CSSProperties {
  const { background, textDecorationLine, textDecorationStyle } = runCss(s)
  return { background, textDecorationLine, textDecorationStyle }
}

/** what makes a line on the grid `h` pt high, `low` of it below the baseline */
const Steps = ({ h, low }: { h: number; low: number }) => <span className="de-steps" style={{ height: `${h}pt`, verticalAlign: `${-low}pt` }} />

/**
 * A list item's number or bullet, up to where its text starts: the hanging indent, when the number fits in it. A wider
 * one goes on to the next tab stop, and one centred takes half its width there: see `layoutMarkers`. The room it takes is
 * a box; what is around the box says whether a line may end after it.
 */
function MarkerView({ m, ps, editable, fixed, steps, usual }: { m: ListMarker; ps: ParaStyle; editable: boolean; fixed?: Fixed; /** see `markerSteps` */ steps?: { h: number; low: number }; usual?: number }) {
  const hang = m.tab && ps.indFirst && ps.indFirst < 0 ? -ps.indFirst : 0
  // (the space of w:suff is after the number, not part of what is aligned)
  const space = m.jc && !m.tab && m.text.endsWith(' ') ? ' ' : ''
  const [look, own, ea] = inScripts(space ? m.text.slice(0, -1) : m.text, m.s, undefined, undefined, fixed)
  const text = m.s.caps || m.s.smallCaps ? struck(m.s, inCapitals(own, m.s, usual ?? 10)) : own
  return (
    <span className="de-marker" contentEditable={editable ? false : undefined}>
      <span
        className="de-marker-box"
        data-mark={m.tab ? markAttr(ps, hang) : m.jc === 'center' ? '' : undefined}
        style={{ ...objFixed(fixed), ...runCss(look, usual, m.text, ea), minWidth: hang ? `${hang}pt` : undefined, ...(fixed ? { lineHeight: 'inherit', marginBlock: `${-fixed.h / 2}pt` } : {}) }}
      >
        {m.jc ? (
          // (a box of no width: what is drawn behind and through the number is not that of the marker, but its own)
          <span className="de-marker-num" data-jc={m.jc}>
            <span style={inkCss(m.s)}>{text}</span>
          </span>
        ) : (
          text
        )}
        {space}
      </span>
      {steps && <Steps {...steps} />}
    </span>
  )
}

/**
 * A paragraph whose last character is a line break ends in an empty line. The browser draws none, and takes the end of
 * the paragraph and the start of the next one for one place: an input method then writes over both (#603).
 */
function endsInBreak(p: Paragraph): boolean {
  for (let i = p.runs.length - 1; i >= 0; i--) {
    const x = p.runs[i]
    if (x.t === 'text' ? x.text : x.t !== 'shape' || x.label || x.chart || x.diagram || x.wm) return (x.t === 'text' || x.t === 'ref') && x.text.endsWith('\n')
  }
  return false
}

/**
 * The room a paragraph's own floats take of its lines in a table cell, which places them (`byCell`), as `stack` of the
 * PDF has it; the lines of the paragraphs after it go round them as the browser carries a float on in a cell.
 */
function cellStrips(p: Paragraph, ctx: RenderCtx, space: Space): string | undefined {
  const w = ctx.cellWidth
  if (!w || ctx.float !== 'body') return undefined
  const top = (space.above ?? 0) * PX
  const floats = p.runs.flatMap((x) => {
    if (!wrapsText(x) || !byCell(x.fl)) return []
    const size = floatSize(x, w)
    const h = (x.t === 'box' && fitsText(x) && boxHeight(x)) || size.h
    return [{ ...placeInCell(x.fl, size.w, h, 0, w, top, size.lean), w: size.w, h, fl: x.fl }]
  })
  if (!floats.length) return undefined
  const past = p.ps.bidi ? 0 : Math.max(0, -(p.ps.indR ?? 0)) * PX
  // (how high its lines are, by its first text)
  const text = p.runs.find((x) => x.t === 'text')
  const look = text?.t === 'text' ? text.s : undefined
  const lh = (look?.sz ?? p.markSz ?? ctx.sz ?? 11) * PX * lineRatio(look?.font ?? ctx.font ?? '') * (p.ps.lineRule === 'auto' || !p.ps.lineRule ? (p.ps.line ?? 1) : 1)
  const bands = bandsOf(floats, 0, w + past, top, lh, w).map((b) => ({ ...b, y: b.y + top }))
  // (they are for whole lines. A cell ends where the last float does, and so does what is taken of the paragraphs after
  // it, if that line is not there: enough of it is left for the line to go beside)
  const last = bands.at(-1)
  const low = Math.max(...floats.map((f) => f.y + f.h + f.fl.dist[2] * PX))
  if (last) last.h -= Math.min(Math.max(0, last.y + last.h - low), Math.max(0, lh - 1))
  return encodeStrips(w, bands) || undefined
}

/** whether a text box takes its height from its text, or is made higher by it */
const fitsText = (x: Extract<Inline, { t: 'box' }>): boolean => {
  const frames = framesOf(x)
  return frames.length === 1 && !!frames[0].grow
}
/** the text boxes of a cell's paragraph that its lines go round, whose height the browser says */
const boxesBeside = (p: Paragraph, ctx: RenderCtx) =>
  ctx.cellWidth && ctx.float === 'body' ? p.runs.filter((x): x is Extract<Inline, { t: 'box' }> & { fl: Float } => x.t === 'box' && wrapsText(x) && byCell(x.fl) && fitsText(x)) : []

/**
 * A paragraph of a cell with such boxes: laid out with their heights as far as they are known, and again before anything
 * is painted or measured where one of them turns out to be of another.
 */
function ParaByBoxes({ boxes, ...props }: ParaProps & { boxes: ReturnType<typeof boxesBeside> }) {
  const { p, ctx, space } = props
  const [, again] = useReducer((n: number) => n + 1, 0)
  const strips = cellStrips(p, ctx, space)
  // (the boxes are in it: what they say as they are laid out is said by now)
  useIsoLayoutEffect(() => {
    const check = () => {
      if (cellStrips(p, ctx, space) === strips) return
      again()
      ctx.stale?.()
    }
    check()
    const off = boxes.map((x) => onHeight(x, check))
    return () => off.forEach((stop) => stop())
  })
  return <ParaView {...props} strips={strips} />
}

interface ParaProps {
  p: Paragraph
  ctx: RenderCtx
  pa?: string
  space: Space
  frame: string
  from?: number
  to?: number
  height?: number
  gone?: boolean
  place?: string
  strips?: string
}

/**
 * A paragraph, or the characters [from, to) of one split across pages: lines as the whole paragraph has them there.
 * A part after the first has no first-line indent, no space or border above; one before the last no space or border
 * below, its height the measured one (`height`, px), and its last line justified when the paragraph is.
 */
function ParaView({ p, ctx, pa, space, frame, from = 0, to, height, gone = goneParagraph(p), place, strips }: ParaProps) {
  // (a paragraph that holds nothing but what takes no room has the line of an empty one)
  const floats = p.runs.filter((x) => lifted(x, ctx))
  const onlyFloats = p.runs.length > 0 && p.runs.every((x) => drawsNothing(x) || lifted(x, ctx))
  const visible = p.runs.length > 0 && !onlyFloats
  let style: CSSProperties = { ...paraCss(p.ps, space, !!ctx.flow), ...inkOver(p.ps.shd) }
  if (!visible) {
    style.fontSize = pt(p.markSz)
    if (p.markFont) Object.assign(style, { fontFamily: p.markFont, '--docx-ratio': lineRatio(p.markFont) })
  }
  // (a shape behind the text is behind the shading too: that one is not kept inside the paragraph)
  // (nor is a float kept inside it: it goes over and under what its own place says)
  const none = markOnly(p) || space.flat
  // (and beside a floating table or a drop cap the box is under that)
  const held = floats.length || p.runs.some((x) => 'fl' in x && x.fl?.behind)
  const near = strips !== undefined && ctx.float === 'body' && !ctx.cell
  const boxed = frame && !none ? (near || (p.ps.shd && held) ? 'under' : p.ps.shd ? 'shd' : '') : undefined
  if (boxed !== undefined) Object.assign(style, paraBoxCss(p, readFrame(frame), style, from === 0, to === undefined, !!ctx.flow))
  // the mark left behind a page break, or a paragraph that only ends its section, takes no line of its page, as in the PDF
  // (the caret still goes there)
  if (none) Object.assign(style, { height: 0, minHeight: 0, marginTop: 0, marginBottom: 0, paddingTop: 0, paddingBottom: 0 })
  const first = from === 0
  const last = to === undefined
  if (!first) style.paddingTop = style.textIndent = undefined
  if (!last) {
    style.paddingBottom = undefined
    style.boxSizing = 'border-box'
    style.height = height
  }
  if (ctx.chars) style.letterSpacing = `${ctx.chars}pt`
  const lines = fixedLines(p, ctx)
  const on = visible || lines?.pitch ? lines : undefined
  const foot = on && ctx.measuring ? underLines(p, on) : undefined
  const fixed = foot === '' ? { ...on!, feet: p.ps } : on
  const low = visible && !fixed ? strutFont(p, ctx) : undefined
  const rooms = visible && !fixed ? objectRooms(p, ctx) : undefined
  // (most text has no such character: asked once)
  const eastern = p.runs.some((x) => (x.t === 'text' || x.t === 'ref') && eaChar.test(x.text))
  const breaks = eastern ? breaksOf(p, ctx) : undefined
  if (breaks && breaks !== 'both') style.wordBreak = breaks
  // (what a page starts with has no gap before it)
  const gaps = eastern ? [...(gapsOfText(p, ctx) ?? []), ...(breaks === 'keep-all' || breaks === 'both' ? bracketsOf(p, ctx) : [])].filter((g) => g.at > from).sort((a, b) => a.at - b.at) : []
  const east = gaps.length || breaks === 'both' ? { gaps, words: breaks === 'both' } : undefined
  if (fixed) Object.assign(style, visible ? fixedFont(p, fixed) : { lineHeight: `${markHigh(p, fixed) || fixed.h}pt` })
  else if (low) Object.assign(style, low)
  // a drop cap: on the pages it takes no height, and the next paragraph is given its room beside (see `paginate`);
  // one in the margin takes none anywhere; elsewhere it floats
  const cap = ctx.inLine && !ctx.cell ? undefined : capOf(p)
  if (cap) {
    // (on paper and in the web page too: those are the pages as on screen, with the next paragraph's strips)
    const paged = ctx.float === 'body' && !ctx.cell
    // (a page that reflows has no margin a letter is sure to have room in)
    const aside = !!cap.margin && !ctx.flow
    Object.assign(style, { width: 'max-content', textAlign: 'left' })
    if (!paged && !aside) Object.assign(style, { float: 'left', marginRight: pt(cap.space) })
    // (on the pages it is measured as high as it is: `paginate` needs that)
    else if (!(paged && ctx.measuring)) Object.assign(style, { height: 0, minHeight: 0, marginBottom: 0, position: 'relative', zIndex: 1 })
    if (aside && !ctx.measuring) style.translate = `calc(-100% - ${cap.space}pt) 0`
  }
  // (where a page that reflows is printed: see `flow-doc.tsx`)
  if (ctx.flow) {
    if (p.ps.keepNext) style.breakAfter = 'avoid'
    if (p.ps.keepLines) style.breakInside = 'avoid'
  }
  // the room floats take of its lines: what the pages give it, or in a cell what its own floats take
  const beside = gone ? undefined : (strips ?? (from ? undefined : cellStrips(p, ctx, space)))
  // (a tab that hangs past the end of a line, see `.de-flow-tabbed`: not where the paragraph draws out of its box itself,
  // as with borders or a first line further out than the others)
  const tabbed = !!ctx.flow && boxed === undefined && -(p.ps.indFirst ?? 0) <= ((p.ps.bidi ? p.ps.indR : p.ps.indL) ?? 0) && p.runs.some((x) => x.t === 'text' && x.text.includes('\t'))
  const round = beside ? stripsOf(beside, p.ps, first ? ((space.above ?? 0) + (boxed !== undefined ? borderRoom(p.ps, readFrame(frame).joinTop, readFrame(frame).joinBottom).top : 0)) * PX : 0, first, !!(ctx.flow || ctx.cell) && clearsIn(p).length > 0) : undefined
  if (round?.textIndent) style.textIndent = round.textIndent
  // (its lines are broken beside its own strips alone, as where they are measured: Chrome breaks one too early where the
  // strips of the paragraph before it are in the same block. There it is not as high as its strips, which are cut to it)
  if (round?.floats.length && !ctx.measuring && !ctx.cell) style.display = 'flow-root'
  if (ctx.turned && boxed === undefined && !cap) style = byLines(style, p.ps.bidi)
  // (nor does the caret go into one that is hidden whole)
  const editable = ctx.editable && pa !== undefined && !gone
  // a paragraph mark that is a tracked change is shown: a pilcrow in the author's colour, after the last part
  const end = last ? p.end : undefined
  if (end) (style as Record<string, unknown>)['--docx-end'] = authorColor(end.author)
  // a code block: its text colored by its language (not while measuring: colors do not change the layout)
  const code = p.code !== undefined && !ctx.measuring ? codeTokens(p) : null
  const tabs = tabsLaidOut(p)
  // (the lines of a number at the decimal tab stop of its cell: each in elements of its own, see `layoutDecimals`)
  const dec = ctx.cell ? cellDecimal(p) : undefined
  // (a paragraph split across pages is one heading, or one item, at its first part)
  const outlined = ctx.web && first && !ctx.repeat
  const heading = first && !ctx.repeat && !ctx.edge && !ctx.measuring && !ctx.inHeading && p.runs.some((x) => x.t !== 'text' || !!x.text.trim()) ? headingLevel(p) : undefined
  // (a web page has heading elements, up to h6)
  const level = ctx.web && heading && heading <= 6 ? heading : 0
  const item = first && !heading && !ctx.repeat && place ? place.split(' ').map(Number) : undefined
  // (the web page has list elements made around its items, see `listElements`; a screen reader on the screen is told
  // by roles, as no element can be added where text is edited)
  const role = !ctx.web && item ? 'listitem' : heading && !level ? 'heading' : undefined
  // (the bookmarks of its text boxes are listed with its own: each is on the paragraph of the box)
  const inBoxes = outlined && p.bm ? namesIn(p.runs.flatMap((x) => (x.t === 'box' ? x.blocks : []))) : undefined
  const inner = heading ? { ...ctx, inHeading: true } : ctx
  const Tag = (level ? `h${level}` : 'div') as 'div'
  let o = 0
  const runs: ReactNode[] = []
  // (in a page that reflows, a floating picture or shape goes first: it stands by the top of its paragraph, and has no
  // text whose place in the order counts)
  const ahead: ReactNode[] = []
  p.runs.forEach((x, i) => {
    const n = x.t === 'text' ? x.text.length : 1
    if (ctx.flow && x.t !== 'box' && takesNoRoom(x)) {
      ahead.push(<InlineView key={i} x={x} ctx={inner} o={o} ps={p.ps} />)
      o += n
      return
    }
    const a = Math.max(from, o)
    const b = Math.min(to ?? Infinity, o + n)
    if (b > a || (n === 0 && first && last)) {
      // (a tracked change keeps its author's color)
      const pieces = code && x.t === 'text' && !x.tc ? codePieces(code, a, b) : undefined
      const shown = x.t === 'text' && (a > o || b < o + n) ? { ...x, text: x.text.slice(a - o, b - o) } : x
      const parts = shown.t === 'text' && !pieces ? tabbedParts(shown.text, p, tabs || dec !== undefined) : []
      const box = boxOf(x) && boxSides(p.runs, i)
      if (parts.length < 2) {
        const view = <InlineView key={i} x={shown} ctx={inner} o={a} ps={p.ps} pieces={pieces} tabs={tabs} box={box} fixed={fixed} room={rooms?.[i]?.css} spare={rooms?.[i]?.spare} lone={rooms?.[i]?.lone} east={east} later={!first} />
        const steps = fixed?.pitch && !lifted(x, ctx) ? objSteps(p, x, fixed) : undefined
        runs.push(steps ? <span key={i} className="de-on-grid" style={steps.at}>{view}<Steps {...steps} /></span> : view)
      }
      else {
        // (one link around them, not one each)
        const href = shown.t === 'text' ? shown.href : undefined
        let at = a
        const views = parts.map((text, k) => {
          // (one box around them)
          const sides = box === undefined ? undefined : `${k || box.includes('l') ? 'l' : ''}${k < parts.length - 1 || box.includes('r') ? 'r' : ''}`
          const view = <InlineView key={k ? `${i}:${k}` : i} x={{ ...shown, text, href: undefined } as Inline} ctx={inner} o={at} ps={p.ps} tabs box={sides} fixed={fixed} east={east} />
          at += text.length
          return view
        })
        if (href) runs.push(<Fragment key={i}>{linked(inner, href, views)}</Fragment>)
        else runs.push(...views)
      }
    }
    // (the floats of a paragraph a page cuts are on the page it starts on, wherever their characters are)
    else if (first && !last && o >= (to ?? 0) && ctx.float && !ctx.measuring && lifted(x, ctx))
      runs.push(<span key={i} className="de-float-of" data-float={o} data-drawn="" contentEditable={ctx.editable ? false : undefined}><Floating x={x} ctx={inner} o={o} obj={{}} /></span>)
    o += n
  })
  return (
    <Tag
      dir={p.ps.bidi ? 'rtl' : undefined}
      role={role}
      aria-level={role ? (item?.[0] ?? heading) : undefined}
      aria-posinset={role && item ? item[1] : undefined}
      aria-setsize={role && item ? item[2] : undefined}
      data-li={ctx.web && item ? `${item[0]} ${listItem(p)?.bullet ? 'ul' : 'ol'}` : undefined}
      className={`${ctx.flow && (p.pb || p.br?.col) ? (p.pb ? 'de-flow-page ' : 'de-flow-column ') : ''}${p.code !== undefined ? 'de-p de-code' : 'de-p'}${!last && p.ps.align === 'justify' ? ' de-just' : ''}${boxed !== undefined ? ' de-boxed' : ''}${gone ? ' de-gone' : ''}${tabbed ? ' de-flow-tabbed' : ''}`}
      data-boxed={boxed || undefined}
      data-strut={low ? '' : undefined}
      data-foot={foot}
      data-least={p.ps.line && p.ps.lineRule === 'atLeast' ? '' : undefined}
      style={style}
      data-pa={pa}
      data-at={pa === undefined && !ctx.measuring ? drawnKey(p) : undefined}
      data-from={first ? undefined : from}
      data-cap={cap ? '' : undefined}
      data-to={to}
      data-above={floats.length ? space.above : undefined}
      data-end={end?.k}
      title={end ? tcTitle(ctx, end, false) : undefined}
      data-tabs={tabs ? tabsAttr(p.ps.tabs) : undefined}
      data-dec={dec === undefined ? undefined : `${dec}${first || breakBefore(p, from) ? '' : '<'}${last || breakBefore(p, to) ? '' : '>'}`}
      data-code={p.code}
      spellCheck={p.code !== undefined ? false : undefined}
      contentEditable={ctx.editable && !editable ? false : undefined}
    >
      {round?.floats}
      {ahead}
      {first && p.marker && !space.flat && (
        <MarkerView m={p.marker} ps={p.ps} editable={ctx.editable} fixed={fixed} steps={fixed && markerSteps(p, fixed)} usual={ctx.sz} />
      )}
      {outlined && p.bm?.map((name) => (inBoxes?.has(name) ? null : <a key={name} id={name} />))}
      {runs}
      {!p.runs.length &&
        (editable ? (
          <span data-o={0} data-empty="">
            {'\u200B'}
          </span>
        ) : (
          '\u200B'
        ))}
      {last && (onlyFloats || endsInBreak(p) || (!!ahead.length && !runs.length)) && (
        <span data-o={o} data-empty="" style={{ ...(fixed ? { ...FLAT, ...(markHigh(p, fixed) ? { lineHeight: `${markHigh(p, fixed)}pt` } : {}) } : {}), fontSize: pt(p.markSz) ?? (fixed ? FLAT.fontSize : undefined), fontFamily: p.markFont ?? (fixed ? FLAT.fontFamily : undefined) }}>
          {'\u200B'}
        </span>
      )}
    </Tag>
  )
}

const grids = new WeakMap<Table, ReturnType<typeof gridOf>>()
const gridCached = (t: Table) => {
  let g = grids.get(t)
  if (!g) grids.set(t, (g = gridOf(t)))
  return g
}
const gridRows = new WeakMap<Table, GridCell[][]>()
/** the cells of each row with their grid column */
const gridRowsOf = (t: Table) => {
  let r = gridRows.get(t)
  if (!r) {
    const rows: GridCell[][] = t.rows.map(() => [])
    for (const c of gridCached(t).cells) rows[c.ri].push(c)
    gridRows.set(t, (r = rows))
  }
  return r
}

const gapRows = new WeakMap<Table, Gap[][]>()
const gapsCached = (t: Table) => {
  let g = gapRows.get(t)
  if (!g) gapRows.set(t, (g = gapsOf(t)))
  return g
}

/** the width of a line of a cell, pt */
const lineW = (css: string | undefined) => (css && css !== 'none' ? parseFloat(css) || 0 : 0)

/** the lines across a cell, over its fill: each a thin band of a gradient from corner to corner */
function crossed(c: TableCell): string | undefined {
  const band = (line: string | undefined, to: string) => {
    const m = /^([\d.]+)pt\s+\w+\s+(\S+)/.exec(line ?? '')
    if (!m) return []
    // (at least a pixel wide with soft edges: thinner, it is drawn as a row of dashes)
    const half = `max(${Number(m[1]) / 2}pt, 0.5px)`
    return [`linear-gradient(to ${to}, transparent calc(50% - ${half} - 0.5px), ${m[2]} calc(50% - ${half} + 0.5px), ${m[2]} calc(50% + ${half} - 0.5px), transparent calc(50% + ${half} + 0.5px)) no-repeat`]
  }
  // (a gradient's lines of one color lie across its direction)
  const bands = [...band(c.cross?.down, 'top right'), ...band(c.cross?.up, 'bottom right')]
  return bands.length ? bands.join(', ') : undefined
}

const sized = new WeakMap<RenderCtx, Map<number, RenderCtx>>()
/** `ctx` where the text is `width` pt wide (the same one each time: what is drawn with it is not drawn again) */
export function ctxIn(ctx: RenderCtx, width: number): RenderCtx {
  let all = sized.get(ctx)
  if (!all) sized.set(ctx, (all = new Map()))
  let own = all.get(width)
  if (!own) all.set(width, (own = { ...ctx, textWidth: width * PX }))
  return own
}

/** how far `t` reaches past the text around it, where its document has that (in a page that reflows a table stays within the text) */
const reachOf = (t: Table, ctx: RenderCtx) => (ctx.oldTables && !ctx.cell && !ctx.flow ? tableReach(t) : undefined)
/** how wide the text is where `ctx` draws (px), where that is known */
const widthIn = (ctx: RenderCtx) => ctx.textWidth ?? ctx.cellWidth ?? ctx.flow?.width
/** the widths a table goes by instead of its grid, where it stands (not known how wide that is: its grid) */
const fitHere = (t: Table, ctx: RenderCtx) => {
  const width = widthIn(ctx)
  return width === undefined && t.fit?.grid ? undefined : fitIn(t, (width ?? 0) / PX, reachOf(t, ctx))
}

/**
 * A table, or the rows [from, to) of one split across pages. A part after the first starts with copies of the header
 * rows (`head`): display only, not editable, not addressed. A merged cell cut by the page end is cut too: its content
 * stays on the page it starts on, an empty cell of the same look goes on below.
 */
function TableView({ t, ctx, pa, from = 0, to, head = 0, fromRow, toRow, units, floated, prior }: { t: Table; ctx: RenderCtx; prior?: string; pa?: string; from?: number; to?: number; head?: number; floated?: boolean } & RowParts) {
  // (all of it was taken out by accepting or rejecting changes: see `Editor.settle`)
  if (!t.rows.length) return null
  const fit = fitHere(t, ctx)
  const reach = reachOf(t, ctx)
  const total = fit ? 1 : t.cols.reduce((a, b) => a + b, 0)
  const gap = t.look?.gap ?? 0
  // (shares hold no room between the cells: in points, where it is known how wide the text is)
  const sizes = gap && fit && !ctx.flow && (fit.pt || widthIn(ctx)) ? columnWidths({ cols: t.cols, fit }, (widthIn(ctx) ?? 0) / PX, reach) : undefined
  /** a width of the columns in CSS: those of `fit` are shares of the table's */
  const css = (w: number) => (fit && !sizes ? `${+(w * 100).toFixed(3)}%` : `${w}pt`)
  const shown = sizes ?? fit?.cols ?? t.cols
  /** cells that stand apart: the columns of the grid hold the room around them, half of it on each side but at the table's edge */
  // (in a page that reflows the columns are shares of the table, which is as wide as there is room)
  const colW = (w: number, i: number) => {
    const own = (fit && !sizes) || !gap ? w : Math.max(0, w - gap - (i ? 0 : gap / 2) - (i < shown.length - 1 ? 0 : gap / 2))
    return ctx.flow && !fit && total ? `${+((own / total) * 100).toFixed(3)}%` : css(own)
  }
  const frame = tableFrame(t)
  const share = fit?.pct && `${+(fit.pct * 100).toFixed(3)}%`
  const style: CSSProperties = {
    ...(gap ? { borderCollapse: 'separate', borderSpacing: `${gap}pt`, borderTop: frame?.t, borderRight: frame?.r, borderBottom: frame?.b, borderLeft: frame?.l } : {}),
     width: fit?.pt ? `${fit.pt}pt` : share ? (reach ? `calc(${share} + ${+(fit!.pct! * shareOf(0, reach)).toFixed(2)}pt)` : share) : total ? `${total}pt` : '100%' }
  const side = tableSide(t)
  const first = reach && t.rows[0].cells[0]
  const start = t.bidi ? 'r' : 'l'
  // (half of its line is outside too. CSS has the line all inside of the table's edge; from the right the table is put by
  // a width that has no lines in it, and the lines of cells that stand apart are all inside in Word too)
  const line = first ? lineW(shownCell(t, first).borders[start]) : 0
  const shift = tableShift(t, reach, ctx.boxed)
  // (one of such cells that begins at the text has its lines inside of it)
  // (at the right of a text box all of the line is inside)
  const lined = gap ? line + lineW(frame?.[start]) : ctx.boxed && t.align === 'right' && side === 'right' ? line : line / 2
  const outside = !first ? 0 : side === 'right' ? shift - lined : gap && !shift ? 0 : shift + lined
  const begins = +((t.align ? 0 : (t.indL ?? 0)) - outside).toFixed(2)
  // (one as wide as its margins and the text goes out on both sides: `auto` would leave its left edge at that of the text)
  if (side === 'center' && reach) style.marginLeft = `calc((100% - ${style.width}) / 2)`
  else if (side === 'center') style.margin = '0 auto'
  // (a right-to-left table wider than the text goes out at the left, as one from the left does at the right)
  else if (side === 'right' && (t.bidi || reach)) style.marginLeft = `calc(100% - ${style.width} - ${begins}pt)`
  else if (side === 'right') style.marginLeft = 'auto'
  else if (begins) style.marginLeft = `${begins}pt`
  if (ctx.flow) {
    const indent = side !== 'center' && side !== 'right' && t.indL && !t.align ? t.indL : 0
    // (one to the left of the text is moved there with its box, see `FlowTable`: the box would cut it)
    if (indent < 0) delete style.marginLeft
    else if (indent) style.marginLeft = indentCss(indent, false)
    // (a right-to-left one stands at its side by itself)
    else if (t.bidi && side === 'right') style.marginLeft = 'auto'
    const wide = String(style.width)
    style.width = `min(${wide}, ${indent > 0 ? `calc(100% - ${style.marginLeft})` : '100%'})`
  }
  // (a floating one is put where it stands by what holds it)
  if (floated) style.margin = 0
  const end = Math.min(to ?? t.rows.length, t.rows.length)
  const cut = from > 0 || end < t.rows.length || !!fromRow || !!toRow
  // (not where rows are measured: they are read as they are drawn)
  if (gap && cut && !ctx.measuring) {
    const trim = spacingTrim((gap * 4) / 3, from, end, t.rows.length, from > 0 && head > 0, fromRow, toRow)
    if (trim.top) style.marginTop = -trim.top
    if (trim.bottom) style.marginBottom = -trim.bottom
  }
  /**
   * What a cell of a row cut by a page shows here: its blocks from the break the row goes on from (`start`) down to the
   * one it ends at here (`end`), the paragraph cut as one of the body is
   */
  /** how wide the text of a cell is (px), where a float or a table in the cell asks: as its columns say */
  const textWidthOf = (c: TableCell) => {
    if (!c.blocks.some((b) => (b.t === 'p' ? b.runs.some(wrapsText) : b.t === 'tbl' && (b.fit?.grid || b.fit?.wide)))) return undefined
    const g = gridCached(t).cells.find((x) => x.cell === c)?.g
    return g === undefined ? undefined : (columnWidths({ cols: t.cols, fit: widthIn(ctx) === undefined && !fit?.pt ? undefined : fit }, (widthIn(ctx) ?? 0) / PX, reach).slice(g, g + c.colSpan).reduce((a, b) => a + b, 0) - c.pad[1] - c.pad[3]) * PX
  }
  const cellBlocks = (c: TableCell, ri: number, ci: number, start: Cur | undefined, stop: Cur | undefined, copy: boolean) => {
    const blocks = shownIn(t.rows, ri, c)
    const textWidth = textWidthOf(c)
    const found = units?.[ri]?.cells[ci]
    const places = listPlaces(blocks)
    const edge = cellEdges(t, ri, ci, prior)
    const out: ReactNode[] = []
    for (let i = start?.b ?? 0; i < blocks.length && (!stop || i < stop.b || (i === stop.b && stop.l > (start?.b === i ? start.l : 0))); i++) {
      const b = blocks[i]
      const lines = found?.blocks[i]
      const a = start?.b === i ? start.l : 0
      const z = stop?.b === i ? stop.l : 0
      let part: { from?: number; to?: number; height?: number } = {}
      if (b.t === 'tbl') part = { from: a || undefined, to: z || undefined }
      else if (lines && (a || z)) {
        const first = a ? lines.at?.[a] : 0
        const last = z ? lines.at?.[z] : undefined
        const height = z ? lines.ys[z] - (a ? lines.ys[a] : lines.top) : undefined
        // (where its lines start is being read, before this is painted: the place is kept)
        if (first === undefined || (z && last === undefined)) {
          out.push(<div key={`${i}:wait:${a}:${z}`} style={{ height: height ?? lines.bottom - lines.ys[a] }} />)
          continue
        }
        part = { from: first || undefined, to: last, height }
      }
      out.push(
        <BlockView
          key={b.t === 'p' ? `${i}:${b.ver ?? 0}:${part.from ?? ''}:${part.to ?? ''}` : `${i}:${part.from ?? ''}:${part.to ?? ''}`}
          block={b}
          // (what the copy shows is no second heading, list item or bookmark)
          // (turned text: its floats stay in the line)
          ctx={{ ...ctx, cell: true, cellWidth: textWidth, textWidth: undefined, ...(ctx.gridCells ? {} : { grid: undefined, boxGrid: ctx.grid ?? ctx.boxGrid }), ...(copy ? { repeat: true } : {}), ...(c.turn ? { float: undefined, turned: true } : {}) }}
          pa={!copy && pa !== undefined && b.t === 'p' && b.pid !== undefined && !b.ro ? `${pa}.${ri}.${ci}.${i}` : undefined}
          {...spaceAround(b, beside(blocks, i, -1), beside(blocks, i, 1), ctx.addSpace, edge)}
          frame={frameOf(blocks, i)}
          gone={gone(blocks, i)}
          place={placeOf(places, b)}
          nested
          {...part}
        />,
      )
    }
    return out
  }
  // (a continued merged cell is keyed by its grid column: two of them in one row may come from the same cell index of different rows)
  const heads = headerRows(t.rows)
  const cellView = (c: TableCell, ri: number, ci: number, rowSpan: number, copy: boolean, rest = false, gcol = ci) => {
    const under = t.rows.slice(ri, ri + rowSpan)
    // (a hidden row is not one the cell goes over)
    if (rowSpan > 1) rowSpan = Math.max(1, shownRows(t, ri, ri + rowSpan))
    /** the height a row of exact height leaves the content: what is over it is cut */
    // (a page that reflows cuts no text: a row is at least as high as the file says)
    const exact = !ctx.flow && under.length && under.every((r) => r.exact && r.h) ? under.reduce((a, r) => a + r.h!, 0) + gap * (under.length - 1) - c.pad[0] - c.pad[2] - (lineW(c.borders.t) + lineW(c.borders.b)) / (gap ? 1 : 2) : undefined
    const start = !copy && !rest && ri === from ? fromRow?.cur[ci] : undefined
    const stop = !copy && !rest && ri === end - 1 ? toRow?.cur[ci] : undefined
    const shown = rest ? [] : cellBlocks(c, ri, ci, start, stop, copy)
    // (what goes on stands at the top of its part, and so does what is cut off here)
    const goesOn = !!start && (start.b > 0 || start.l > 0)
    const lines = [tint(c.tc ?? t.rows[ri].tc), crossed(c)].filter(Boolean).join(', ')
    const look = shownCell(t, c)
    const drawn: { side: LineSide; w: number; layer: string }[] = []
    const lineOf = (css: string | undefined, side: LineSide) => {
      const b = parseLine(css)
      if (!b) return css
      const shown = screenBorder(b, side)
      if (shown.layer) drawn.push({ side, w: b.w, layer: shown.layer })
      return shown.border
    }
    const borders = { borderTop: lineOf(look.borders.t, 'top'), borderRight: lineOf(look.borders.r, 'right'), borderBottom: lineOf(look.borders.b, 'bottom'), borderLeft: lineOf(look.borders.l, 'left') }
    const half = (side: LineSide) => `${-(drawn.find((d) => d.side === side)?.w ?? 0) / 2}pt`
    return (
    <td
      data-tc={c.tc?.k}
      title={c.tc ? tcTitle(ctx, c.tc, true) : undefined}
      role={ri < heads && !rest ? 'columnheader' : undefined}
      key={rest ? `m${gcol}` : ci}
      data-ci={rest ? undefined : ci}
      colSpan={c.colSpan > 1 ? c.colSpan : undefined}
      rowSpan={rowSpan > 1 ? rowSpan : undefined}
      contentEditable={(rest || (goesOn && !shown.length)) && ctx.editable ? false : undefined}
      // (lines CSS cannot draw in a table: see `td[data-lines]`)
      data-lines={drawn.length ? '' : undefined}
      style={{
        ...(drawn.length ? ({ '--docx-lines': drawn.map((d) => d.layer).join(', '), '--docx-lines-at': `${half('top')} ${half('right')} ${half('bottom')} ${half('left')}` } as CSSProperties) : {}),
        // (the columns go from the right by `dir` of the table; what is in a cell says its own direction)
        direction: t.bidi ? 'ltr' : undefined,
        ...borders,
        background: lines ? [lines, cssColor(c.shd)].filter(Boolean).join(' ') : cssColor(c.shd),
        ...inkOver(c.shd),
        verticalAlign: goesOn || (stop && stop.b < c.blocks.length) ? 'top' : c.vAlign,
        // (what the height of turned text, all of the cell's, is a share of)
        height: c.turn && exact === undefined ? 1 : undefined,
        padding: `${goesOn ? 0 : look.pad[0]}pt ${look.pad[1]}pt ${look.pad[2]}pt ${look.pad[3]}pt`,
      }}
    >
      {/* (in a table that is turned itself the height of a row is no height on the page: as in a row without one) */}
      {!rest && c.turn && exact === undefined && !ctx.flow && !ctx.turned && wrapsTurned(under.filter((r) => !isHidden(r))) ? (
        <TurnedText turn={c.turn} va={c.vAlign} cut={!!under.filter((r) => !isHidden(r)).at(-1)?.exact} measuring={ctx.measuring}>{shown}</TurnedText>
      ) : !rest && (c.turn || exact !== undefined) ? (
        <div className={c.turn ? `de-turn de-turn-${c.turn}` : 'de-cut'} data-va={c.turn && c.vAlign} style={exact === undefined ? undefined : { [c.turn ? 'height' : 'maxHeight']: `${Math.max(0, exact)}pt` }}>
          {shown}
        </div>
      ) : (
        shown
      )}
    </td>
    )
  }
  const gaps = gapsCached(t)
  /** the columns a row leaves out before its first cell: a place without borders */
  const gapView = ([g, n]: Gap) => <td key={`before${g}`} className="de-gap" colSpan={n > 1 ? n : undefined} contentEditable={ctx.editable ? false : undefined} />
  /** row `ri`, its merged cells cut at row `limit` */
  const rowView = (ri: number, limit: number, copy: boolean) => {
    if (ctx.web && goneRow(t, ri)) return null
    const row = t.rows[ri]
    let cells: ReactNode[]
    if (!cut) {
      cells = row.cells.map((c, ci) => cellView(c, ri, ci, c.rowSpan, false))
      cells.unshift(...gaps[ri].map(gapView))
    }
    else {
      const at: { g: number; node: ReactNode }[] = []
      for (const gc of gridRowsOf(t)[ri]) at.push({ g: gc.g, node: cellView(gc.cell, ri, gc.ci, Math.min(gc.cell.rowSpan, limit - ri), copy) })
      // merged cells from the page before go on here, empty
      if (!copy && ri === from)
        for (const gc of gridCached(t).cells) if (gc.ri < from && gc.ri + gc.cell.rowSpan > from) at.push({ g: gc.g, node: cellView(gc.cell, ri, gc.ci, Math.min(gc.ri + gc.cell.rowSpan, limit) - ri, false, true, gc.g) })
      for (const x of gaps[ri]) at.push({ g: x[0], node: gapView(x) })
      cells = at.sort((a, b) => a.g - b.g).map((x) => x.node)
    }
    // (a part of a row that a page cuts is as high as the part is)
    const part = copy ? undefined : ri === end - 1 && toRow ? toRow.h : ri === from && fromRow ? fromRow.rest : undefined
    return (
      // (a header row shown again above a part is read there too: that part is a table of its own, which would have no
      // header without it, and the page the rows stand on may not be drawn)
      <tr key={copy ? `h${ri}` : ri} data-tr={!copy && pa !== undefined ? `${pa}.${ri}` : undefined} data-tc={row.tc?.k} title={row.tc ? tcTitle(ctx, row.tc, true) : undefined} className={[copy && 'de-head-copy', goneRow(t, ri) && 'de-gone'].filter(Boolean).join(' ') || undefined} contentEditable={copy && ctx.editable ? false : undefined} hidden={isHidden(row) || undefined} style={{ height: part !== undefined ? `${part}px` : row.h ? `${+(rowHeight(t, ri) * 0.75).toFixed(3)}pt` : undefined, ...(ctx.flow && row.cantSplit ? { breakInside: 'avoid' } : {}) }}>
        {cells}
      </tr>
    )
  }
  const resize = ctx.colResize && pa !== undefined && !pa.includes('.') && total > 0 ? ctx.colResize : undefined
  const drag = (i: number) => (e: RPointerEvent<HTMLDivElement>) => {
    const tbl = (e.currentTarget.parentElement as HTMLElement).querySelector('table')
    if (!tbl || !resize) return
    e.preventDefault()
    e.stopPropagation()
    // (the widths of `fit`, in points of the page: its width there is not that on the screen, which is zoomed)
    const wide = fit ? parseFloat(getComputedStyle(tbl).width) * 0.75 : total
    const from = fit ? columnWidths({ cols: t.cols, fit }, wide / (fit.pct ?? 1)) : t.cols
    const ptPerPx = wide / tbl.getBoundingClientRect().width
    const x0 = e.clientX
    const handle = e.currentTarget
    handle.setPointerCapture(e.pointerId)
    const widths = (dx: number) => {
      const cols = [...from]
      // (a column of a right-to-left table is made wider by dragging its edge to the left)
      const d = dx * ptPerPx * (t.bidi ? -1 : 1)
      if (i < cols.length - 1) {
        const room = Math.max(-(cols[i] - 12), Math.min(d, cols[i + 1] - 12))
        cols[i] += room
        cols[i + 1] -= room
      } else cols[i] = Math.max(12, cols[i] + d)
      return cols
    }
    const move = (ev: PointerEvent) => {
      const cols = widths(ev.clientX - x0)
      tbl.querySelectorAll('col').forEach((c, k) => ((c as HTMLElement).style.width = gap && (!fit || sizes) ? colW(cols[k], k) : `${cols[k]}pt`))
      tbl.style.width = `${cols.reduce((a, b) => a + b, 0)}pt`
    }
    const up = (ev: PointerEvent) => {
      handle.removeEventListener('pointermove', move)
      handle.removeEventListener('pointerup', up)
      if (Math.abs(ev.clientX - x0) > 1) resize(Number(pa), widths(ev.clientX - x0))
    }
    handle.addEventListener('pointermove', move)
    handle.addEventListener('pointerup', up)
  }
  let edge = 0
  const handles = resize
    ? shown.map((w, i) => {
        edge += w
        return <div key={i} className="de-col-resize" contentEditable={false} style={{ [t.bidi ? 'right' : 'left']: `calc(${css(edge)} - 3px)` }} onPointerDown={drag(i)} />
      })
    : null
  // (not where a cell of them goes on into the rows below: it would end with the group)
  const onTop = ctx.flow && heads < t.rows.length && t.rows.slice(0, heads).every((r, ri) => r.cells.every((c) => ri + c.rowSpan <= heads)) ? heads : 0
  const table = (
    // (with handles it is in a box as wide as it: a share of the text is that box's)
    <table className="de-tbl" aria-label={t.alt} dir={t.bidi ? 'rtl' : undefined} style={handles && fit?.pct ? { ...style, width: '100%' } : style}>
      {total > 0 && (
        <colgroup>
          {shown.map((w, i) => (
            <col key={i} style={{ width: colW(w, i) }} />
          ))}
        </colgroup>
      )}
      {/* (printed from the web page, the header rows are on every sheet the table goes over) */}
      {onTop > 0 && <thead>{Array.from({ length: onTop }, (_, ri) => rowView(ri, end, false))}</thead>}
      <tbody>
        {from > 0 && Array.from({ length: Math.min(head, from) }, (_, ri) => rowView(ri, head, true))}
        {Array.from({ length: end - from - onTop }, (_, k) => rowView(from + onTop + k, end, false))}
      </tbody>
    </table>
  )
  if (!handles) return table
  const off = style.marginLeft && style.marginLeft !== 'auto' ? style.marginLeft : undefined
  return (
    <div className="de-tbl-wrap" style={{ marginLeft: off, width: style.width, direction: t.bidi ? 'rtl' : undefined, marginRight: side === 'center' ? 'auto' : undefined, ...(side !== 'left' && !off ? { marginLeft: 'auto' } : {}), ...(floated ? { margin: 0 } : {}) }}>
      {table}
      {handles}
    </div>
  )
}

/** a table part that begins or ends inside a row: the breaks, and where the rows can be cut */
interface RowParts {
  fromRow?: RowBreak
  toRow?: RowBreak
  units?: (RowUnits | undefined)[]
}

/** a table in a page that reflows: in a box that scrolls where it cannot be narrower; a floating one as a float */
function FlowTable({ t, ctx, prior }: { t: Table; ctx: RenderCtx; prior?: string }) {
  const flow = ctx.flow!
  const table = <TableView t={t} ctx={ctx} prior={prior} floated={!!t.fl} />
  const out = !t.align && (t.indL ?? 0) < 0 ? t.indL! : 0
  if (!t.fl)
    return (
      <div className="de-flow-scroll" style={out ? { marginLeft: outdentCss(out), maxWidth: 'none' } : undefined}>
        {table}
      </div>
    )
  const width = (ctx.cellWidth ?? flow.width) * (fitHere(t, ctx)?.pct ?? 0) || t.cols.reduce((a, b) => a + b, 0) * PX
  return (
    <FlowFloat fl={t.fl} w={width} h={0} f={{ ...flow, width: ctx.cellWidth ?? flow.width, cell: ctx.cell }} sz={ctx.sz}>
      <span className="de-flow-scroll">{table}</span>
    </FlowFloat>
  )
}

export interface BlockViewProps extends RowParts {
  block: Block
  ctx: RenderCtx
  /** editable address (top-level: block index; table: block index used as prefix) */
  pa?: string
  above?: number
  below?: number
  prior?: string
  /** see `Space` */
  flat?: boolean
  /** how it stands in the box of its borders (see `frameOf`) */
  frame?: string
  nested?: boolean
  /**
   * A part of a block split across pages: the characters [from, to) of a paragraph, the rows [from, to) of a table;
   * to undefined: to its end
   */
  from?: number
  to?: number
  /** a table part after the first: its header rows shown again above it */
  head?: number
  /** a paragraph part before the last: its height (px) */
  height?: number
  /** it takes no place (`gone`); by itself, whether it is a paragraph hidden whole */
  gone?: boolean
  /** a list item: its level, position and set size (`placeOf`): a string, so that an unchanged one is not drawn again */
  place?: string
  /** a paragraph beside floats of its page: the room they take (`beside.tsx`) */
  strips?: string
  /** a floating table of its page: where it stands from the place of its block, `x,y` px */
  stand?: string
  /** a table that begins lower, below a floating table or a drop cap (px) */
  down?: number
}

export const placeOf = (places: Map<ListMarker, ListPlace> | undefined, b: Block): string | undefined => {
  const at = b.t === 'p' && b.marker ? places?.get(b.marker) : undefined
  return at && `${at.level} ${at.pos} ${at.size}`
}

/** whether something in the cells of a table takes no room there (see `takesNoRoom`) */
const holdsFloats = (t: Table): boolean =>
  t.rows.some((r) => r.cells.some((c) => c.blocks.some((b) => (b.t === 'tbl' ? holdsFloats(b) : b.t === 'p' && b.runs.some(takesNoRoom)))))

export const BlockView = memo(function BlockView({ block, ctx, pa, above, below, prior, flat, frame = '', nested, from, to, head, height, gone, place, strips, stand, down, fromRow, toRow, units }: BlockViewProps) {
  // (a web page has nothing of what is hidden whole, but the places links go to)
  if (ctx.web && (gone ?? goneBlock(block))) return <>{[...namesIn([block])].map((name) => <a key={name} id={name} />)}</>
  switch (block.t) {
    case 'p': {
      const props = { p: block, ctx, pa, space: { above, below, flat }, frame, from, to, height, gone, place, strips }
      const boxes = from || (gone ?? goneParagraph(block)) ? [] : boxesBeside(block, ctx)
      return boxes.length ? <ParaByBoxes {...props} boxes={boxes} /> : <ParaView {...props} />
    }
    case 'tbl': {
      if (ctx.flow) return <FlowTable t={block} ctx={ctx} prior={prior} />
      // a floating one takes no height, and stands where its page puts it
      const at = stand?.split(',').map(Number)
      // (over the text beside it; not one that holds floats, which are over and under those of the page: see `levelOf`)
      const style: CSSProperties = at ? { overflow: 'visible', position: 'relative', zIndex: holdsFloats(block) ? undefined : 1, height: 0, left: at[0], top: at[1] } : { overflow: 'visible', paddingTop: down }
      return (
        <div className={goneBlock(block) ? 'de-gone' : at ? 'de-float-tbl' : undefined} style={style} contentEditable={ctx.editable && (nested || pa === undefined) ? false : undefined}>
          <TableView t={block} ctx={ctx} prior={prior} pa={nested ? undefined : pa} from={from} to={to} head={head} fromRow={fromRow} toRow={toRow} units={units} floated={!!at} />
        </div>
      )
    }
    default:
      return <div />
  }
})
