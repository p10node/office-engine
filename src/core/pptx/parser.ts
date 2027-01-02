import { COLOR_TAGS, colorOf, drawingColor, fraction, hexToRgb, officeHex, rgbToHex, type ColorCtx } from '../color'
import { NO_PLACE } from './holders'
import { linkedFrame } from './linked'
import { throughGroup } from './group'
import { frameCrop, stretched } from './picfill'
import type { DocComment } from '../comments'
import { readPptxComments, PptxComments, writePptxComments } from './comments'
import { cssFont } from '../fonts'
import { dateFieldText } from './date'
import { flowOf } from './direction'
import { fitToText, shrinkText, type TextSize } from './fit'
import { isAutoType, isMark, listCounter } from './numbering'
import { keepParas, rawItems, readItems } from './paras'
import { adjValues, geomDef, geomPaths, type GeomDef, type GeomPath } from './geometry'
import { patternMix } from './paint'
import { ommlText } from '../math/linear'
import { ommlMathml } from '../math/omml-mathml'
import { isSymbolFont, symbolShown, symbolTyped } from '../symbol'
import { isCompound } from './lines'
import { hash128, hexOf } from '../hash'
import { diagramBudget, DiagramParts, DRAWN_NS, drawnSize, labelColor, type DiagramColors, type DiagramDrawing } from './diagram'
import { boundsOf, diagramIn, unshadow } from './group-fx'
import { spansOf, tableEdges, type StylePart } from './table-edges'
import { DELETED_PART, deletedIds, dropDeadLinks, dropDeleted, dropThumbnail, idleLinks, lostRels, readDeleted, readPlaces, relIdsIn, relPrefixes, takeFallbacks, writeDeleted, type Deleted } from './prune'
import { OpcPackage, relOfType, relsOfType, type Rels } from '../opc'
import { parseTheme, type Theme } from '../theme'
import { emuToPx } from '../units'
import { attrValue, decodeXml, embedOf, kid, kids, num, path, textOf, type XEl, SLIDE_UNDERSTOOD } from '../xml'
import { chartTheme } from '../xlsx/chart-theme'
import { parseColor } from '../draw/path'
import { chartKeys, MAX_READ_POINTS, pointBudget, readSavedChart, showable, type ChartModel, type PointBudget } from '../xlsx/chart'
import type { Effects, ClickAction, ShowJump, Box, EndSize, Fill, Gradient, PParaSpec, PicFx, PresentationMeta, PRunSet, Shadow, SlideEl, RunLook, GroupFx, SlideModel, Stroke, SlideTabStop, TCell, TextBody, Tiling, TPara, TRun } from './types'
import {
  clone, el, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, takenBranch, walkOoxml,
  type RChild, type RNode,
} from '../raw'
import { markLook } from './textframe'
import { movedTo, paragraphText, paragraphsOf, retime, type Line } from './timing'
import { dict, own } from '../dict'
import { safeHref } from '../url'
import { REL_NS } from '../ooxml'

export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'

interface GenPara {
  k?: number
  runs: ([number, number] | undefined)[]
}

const RPR_KIDS = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']
const FILLS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'])
const ALGN_OUT: Record<string, string> = dict({ left: 'l', center: 'ctr', right: 'r', justify: 'just', dist: 'dist' })

export function findShape(nodes: RChild[], sid: number): RNode | undefined {
  let found: RNode | undefined
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (found) return true
      if (local(c.q) !== 'sp') return
      const nv = kidOf(c, 'nvSpPr')
      const id = getAttr(kidOf(nv, 'cNvPr') ?? c, 'id')
      if (id !== undefined && Number(id) === sid) found = c
      return true
    })
  }
  return found
}

/** `findShape` of every id at once: of two shapes with one id the first */
function shapesById(nodes: RChild[]): Map<number, RNode> {
  const out = new Map<number, RNode>()
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (local(c.q) !== 'sp') return
      const id = getAttr(kidOf(kidOf(c, 'nvSpPr'), 'cNvPr') ?? c, 'id')
      if (id !== undefined && !out.has(Number(id))) out.set(Number(id), c)
      return true
    })
  }
  return out
}

/** the `a:tc` at [row, col] of the table in graphic frame `sid` */
export function findCell(nodes: RChild[], sid: number, cell: [number, number]): RNode | undefined {
  let frame: RNode | undefined
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (frame) return true
      if (local(c.q) !== 'graphicFrame') return
      const id = getAttr(kidOf(kidOf(c, 'nvGraphicFramePr'), 'cNvPr') ?? c, 'id')
      if (id !== undefined && Number(id) === sid) frame = c
      return true
    })
  }
  let tbl: RNode | undefined
  if (frame) walkOoxml(frame, (c) => {
    if (tbl) return true
    if (local(c.q) === 'tbl') tbl = c
    return !!tbl
  })
  return tbl ? kidsOf(kidsOf(tbl, 'tr')[cell[0]], 'tc')[cell[1]] : undefined
}

/** key of a text target (a shape, or a table cell of a graphic frame) */
const tkey = (path: string, sid: number, cell?: [number, number]) => `${path}#${sid}${cell ? `:${cell[0]}.${cell[1]}` : ''}`

/** the items of a paragraph (see `rawItems`): what a run reference counts */
const runsOf = (para: RNode | undefined) => (para ? rawItems(para) : [])

/** an item with properties of its own for a text edit to build on; a field and an equation are written back whole */
const isRun = (c: RNode) => ['r', 'br'].includes(local(c.q))

/** an element as its XML (none: the empty string): two that say the same are the same string */
const sigOf = (n: RNode | undefined) => (n ? serialize(n) : '')

/** what tells a run from another for a text edit to build on: its properties (a field or an equation: all of it) */
const runSig = (c: RNode) => (isRun(c) ? `R${sigOf(kidOf(c, 'rPr'))}` : `F${serialize(c)}`)

/** the run properties of a run that has none of its own, in a paragraph that ends with `end` (prefix `A`) */
const endRPr = (end: RNode | undefined, A: string): RNode => (end ? { ...clone(end), q: A + 'rPr' } : el(A + 'rPr', { lang: 'en-US', dirty: '0' }))

/** a paragraph given as XML (by a collaborator): one `a:p` holding properties, runs, line breaks, fields and equations, and nothing else */
function paraNode(xml: string): RNode {
  const nodes = parseRaw(xml).filter((n) => isNode(n) || n.trim())
  const n = nodes[0]
  if (nodes.length !== 1 || !isNode(n) || local(n.q) !== 'p') throw new Error('Not a paragraph')
  for (const c of n.c) if (!isNode(c) ? c.trim() : !inParagraph(c)) throw new Error('Not a paragraph')
  return n
}

/** what `paraNode` takes in a paragraph: what the reader reads in one */
function inParagraph(c: RNode): boolean {
  const l = local(c.q)
  if (['pPr', 'r', 'br', 'fld', 'endParaRPr'].includes(l)) return true
  // an equation: `a14:m` holding Office Math
  if (l === 'm') return c.c.every((x) => !isNode(x) || ['oMath', 'oMathPara'].includes(local(x.q)))
  if (l !== 'AlternateContent') return false
  const held = takenBranch(c, SLIDE_UNDERSTOOD)?.c.filter(isNode)
  return !!held && held.every((x) => (local(x.q) === 'm' ? inParagraph(x) : !['p', 'pPr', 'endParaRPr'].includes(local(x.q))))
}

/** what of `a:rPr` is not formatting: the language and proofing marks, a link, the font of a symbol's character, the direction */
const NOT_LOOKS = new Set(['lang', 'altLang', 'noProof', 'dirty', 'err', 'smtClean', 'smtId', 'bmk'])
const NOT_LOOK_KIDS = new Set(['hlinkClick', 'hlinkMouseOver', 'sym', 'rtl'])

export function applyPRunSet(rPr: RNode, set: PRunSet, A: string) {
  if (set.clear) {
    for (const [, name] of [...rPr.a.matchAll(/([\w.:-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)]) if (!NOT_LOOKS.has(name) && !name.startsWith('xmlns')) setAttr(rPr, name, undefined)
    const symbol = kidOf(rPr, 'latin')
    const keep = symbol && isSymbolFont(getAttr(symbol, 'typeface')) ? symbol : undefined
    rPr.c = rPr.c.filter((c) => !isNode(c) || c === keep || NOT_LOOK_KIDS.has(local(c.q)))
    rPr.self = rPr.c.length === 0
  }
  if (set.link !== undefined) {
    removeKids(rPr, (l) => l === 'hlinkClick' || l === 'hlinkMouseOver')
    rPr.self = rPr.c.length === 0
  }
  // (the address goes with the paragraph, and each copy that writes it gives it the relationship: see `linkRels`)
  if (set.link) setOrdered(rPr, el(A + 'hlinkClick', { 'xmlns:r': REL_NS, 'r:id': '', [LINK_TO]: set.link }), 'hlinkClick', RPR_KIDS)
  if (set.sz !== undefined) setAttr(rPr, 'sz', String(Math.round(set.sz * 100)))
  if (set.b !== undefined) setAttr(rPr, 'b', set.b ? '1' : '0')
  if (set.i !== undefined) setAttr(rPr, 'i', set.i ? '1' : '0')
  if (set.u !== undefined) setAttr(rPr, 'u', set.u ? 'sng' : 'none')
  if (set.strike !== undefined) setAttr(rPr, 'strike', set.strike ? 'sngStrike' : 'noStrike')
  if ('color' in set) {
    removeKids(rPr, (l) => FILLS.has(l))
    const color = officeHex(set.color)
    if (color) setOrdered(rPr, el(A + 'solidFill', {}, [el(A + 'srgbClr', { val: color })]), 'solidFill', RPR_KIDS)
  }
  if (set.font) setOrdered(rPr, el(A + 'latin', { typeface: set.font }), 'latin', RPR_KIDS)
  const hl = officeHex(set.hl)
  if ('hl' in set) setOrdered(rPr, hl ? el(A + 'highlight', {}, [el(A + 'srgbClr', { val: hl })]) : undefined, 'highlight', RPR_KIDS)
  if ('baseline' in set) setAttr(rPr, 'baseline', set.baseline ? String(Math.round(set.baseline * 1000)) : undefined)
}

/** where a link that has no relationship yet goes (`PRunSet.link`): in paragraphs on their way to a slide only */
const LINK_TO = 'oeLink'

const PPR_KIDS = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst']
const BULLETS = new Set(['buNone', 'buAutoNum', 'buChar', 'buBlip'])

/** how far a level is from the next (EMU), and the largest margin the schema takes */
const LEVEL_STEP = 457200
const MAX_MARL = 51206400

/** paragraph-level changes made in the editor */
export function applyPPr(ppr: RNode, spec: PParaSpec, A: string) {
  if (spec.algn) setAttr(ppr, 'algn', ALGN_OUT[spec.algn])
  const was = Number(getAttr(ppr, 'lvl') ?? 0)
  if (spec.lvl !== undefined && spec.lvl !== was) {
    setAttr(ppr, 'lvl', spec.lvl ? String(spec.lvl) : undefined)
    // margins of the paragraph's own move with the level (the hanging indent stays): without them, the level's apply
    const marL = getAttr(ppr, 'marL')
    if (marL !== undefined) setAttr(ppr, 'marL', String(Math.min(MAX_MARL, Math.max(0, Number(marL) + (spec.lvl - was) * LEVEL_STEP))))
  }
  if (spec.bullet) {
    const lvl = Number(getAttr(ppr, 'lvl') ?? 0)
    removeKids(ppr, (l) => BULLETS.has(l))
    if (spec.bullet === 'none') {
      setOrdered(ppr, el(A + 'buNone'), 'buNone', PPR_KIDS)
      // no hanging indent, the inherited one neither: all lines start at the level's place
      setAttr(ppr, 'marL', String(lvl * LEVEL_STEP))
      setAttr(ppr, 'indent', '0')
    } else {
      const { type = 'arabicPeriod', startAt = 1 } = spec.auto ?? {}
      const node =
        spec.bullet === 'bullet'
          ? el(A + 'buChar', { char: isMark(spec.mark) ? spec.mark : '•' })
          : el(A + 'buAutoNum', { type: isAutoType(type) ? type : 'arabicPeriod', ...(Number.isInteger(startAt) && startAt > 1 && startAt <= 32767 ? { startAt: String(startAt) } : {}) })
      // the list's own font, for numbers the theme's: the font of the symbol before (on the paragraph, or inherited)
      // would draw the numbers as symbols
      removeKids(ppr, (l) => l === 'buFontTx')
      setOrdered(ppr, el(A + 'buFont', { typeface: spec.bullet === 'bullet' ? 'Arial' : '+mj-lt' }), 'buFont', PPR_KIDS)
      setOrdered(ppr, node, spec.bullet === 'bullet' ? 'buChar' : 'buAutoNum', PPR_KIDS)
      // (no margin of its own, or the one a list switched off leaves)
      const marL = getAttr(ppr, 'marL')
      if (!marL || (getAttr(ppr, 'indent') === '0' && Number(marL) === lvl * LEVEL_STEP)) {
        setAttr(ppr, 'marL', String(342900 + lvl * LEVEL_STEP))
        setAttr(ppr, 'indent', '-342900')
      }
    }
  }
  if (spec.lnPct) setOrdered(ppr, el(A + 'lnSpc', {}, [el(A + 'spcPct', { val: String(Math.round(spec.lnPct * 100000)) })]), 'lnSpc', PPR_KIDS)
  ppr.self = ppr.c.length === 0
}

/** the order the schema has the parts of a `p:sp` in */
export const SP_ORDER = ['nvSpPr', 'spPr', 'style', 'txBody', 'extLst']

/** a text of one empty paragraph: that of what the file gives none */
const NO_TEXT: XEl = { n: 'txBody', a: {}, c: [{ n: 'p', a: {}, c: [], t: '' }], t: '' }

/** the languages with capitals of their own */
const CASE_LANG = /^(tr|az|lt|el|nl)(-|$)/i

interface RunProps {
  lang?: string
  sz?: number
  b?: boolean
  i?: boolean
  /** the value of `u` */
  u?: string
  strike?: boolean
  /** `strike` is two lines */
  dstrike?: boolean
  color?: string
  line?: TRun['line']
  hollow?: true
  grad?: Gradient
  /** the underline's color as `a:uFill` says it, and as `a:uLn` does */
  uFill?: string
  uLn?: string
  font?: string
  /** the typeface `latin` names, and the one `sym` does: either may be a symbol font */
  face?: string
  sym?: string
  baseline?: number
  cap?: string
  spc?: number
  hl?: string
}

interface LvlProps {
  algn?: TPara['algn']
  rtl?: boolean
  marL?: number
  marR?: number
  indent?: number
  lnPct?: number
  lnPts?: number
  bef?: { pct?: number; pts?: number }
  aft?: { pct?: number; pts?: number }
  bu?: { kind: 'none' | 'char' | 'auto' | 'blip'; char?: string; autoType?: string; startAt?: number; blip?: XEl }
  buClr?: string
  buFont?: string
  /** a bullet's size: a part of the text's, or its own in pt (neither: the text's) */
  buSz?: { pct?: number; pts?: number }
  tabs?: SlideTabStop[]
  tabDef?: number
  r: RunProps
}

type Levels = LvlProps[]

/** the pictures of a part's bullets (`buBlip`), looked for once in a part */
const blipsOf = new WeakMap<XEl, Set<XEl>>()
function bulletBlips(root: XEl): Set<XEl> {
  let found = blipsOf.get(root)
  if (found) return found
  blipsOf.set(root, (found = new Set()))
  const open = [root]
  for (let e = open.pop(); e; e = open.pop()) {
    for (const c of e.c) {
      if (e.n === 'buBlip' && c.n === 'blip') found.add(c)
      open.push(c)
    }
  }
  return found
}

interface Part {
  path: string
  root: XEl
  rels: Rels
  /** the pictures of the part's legacy drawing (VML) by shape id: what an embedded object shows */
  vml?: Map<string, string>
  spTree?: XEl
  byIdx: Map<string, XEl>
  byType: Map<string, XEl>
  /** a diagram's saved drawing and its colors: its shapes may say where their text stands, and of what color it is */
  diagram?: { drawing: DiagramDrawing; colors: DiagramColors | undefined }
}

interface Master extends Part {
  theme: Theme
  themeRels: Rels
  clrMap: Record<string, string>
  title?: XEl
  body?: XEl
  other?: XEl
}

interface Layout extends Part {
  master: Master
  clrMap: Record<string, string>
}

const ALGN: Record<string, TPara['algn']> = dict({ l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'dist', thaiDist: 'justify', justLow: 'justify' })
const DASH: Record<string, string> = dict({
  dash: '4 3', sysDash: '3 1', dot: '1 3', sysDot: '1 1', lgDash: '8 3', dashDot: '4 3 1 3', lgDashDot: '8 3 1 3',
  lgDashDotDot: '8 3 1 3 1 3', sysDashDot: '3 1 1 1', sysDashDotDot: '3 1 1 1 1 1',
})

const TAB_ALGN: Record<string, SlideTabStop['a']> = dict({ l: 'left', ctr: 'center', r: 'right', dec: 'decimal' })
/** the schema allows a paragraph 32 tab stops */
const MAX_TABS = 32
/** the largest length the schema allows, EMU */
const MAX_COORD = 51206400
/** the widest line the schema takes */
const MAX_LINE = 20116800
/** what an outline of text of no width is drawn at (0.25 pt): PowerPoint draws it as a hairline */
const HAIRLINE = 3175
const clamp = (v: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, v))

function nvPr(el: XEl): XEl | undefined {
  const nv = el.c[0]
  return nv ? kid(nv, 'nvPr') : undefined
}

function phOf(el: XEl): { type: string; idx?: string } | undefined {
  const ph = kid(nvPr(el), 'ph')
  if (!ph) return undefined
  return { type: ph.a.type ?? 'body', idx: ph.a.idx }
}

// A slide title as plain text: symbol-font characters (Wingdings arrows, check marks) have no glyph
// outside their font, so the usual ones become their Unicode look-alikes and the rest are dropped.
const plainTitle = (paras: string[]) => symbolShown(paras.join(' '), 'Wingdings').replace(/\uF0B7/g, '•').replace(/[\uF000-\uF0FF]/g, '').replace(/\s+/g, ' ').trim()

/** the text a run or field (`a:r`, `a:fld`) shows at `now`: an automatic date, else the text in the file */
const shownText = (c: XEl, now: Date) => (c.n === 'fld' ? dateFieldText(c.a.type, kid(c, 'rPr')?.a.lang, now) : undefined) ?? textOf(kid(c, 't'))

/** the look of text with these properties, as that of a run is told */
function runLook(rp: RunProps, fontScale: number): RunLook {
  return { sz: (rp.sz ?? 18) * fontScale, ...looks(rp), color: rp.color }
}

/** what of a run's properties its model holds */
function looks(rp: RunProps): Pick<TRun, 'lang' | 'b' | 'i' | 'u' | 'uStyle' | 'strike' | 'dstrike' | 'font' | 'baseline' | 'caps' | 'smallCaps' | 'spc' | 'sym' | 'symText' | 'hl' | 'line' | 'hollow' | 'grad' | 'uColor'> {
  const u = rp.u !== undefined && rp.u !== 'none'
  const sym = isSymbolFont(rp.sym) ? rp.sym : isSymbolFont(rp.face) ? rp.face : undefined
  return {
    b: rp.b, i: rp.i, u: rp.u === undefined ? undefined : u, strike: rp.strike, font: rp.font, baseline: rp.baseline, caps: rp.cap === undefined ? undefined : rp.cap === 'all', hl: rp.hl,
    ...(u && rp.u !== 'sng' ? { uStyle: rp.u } : {}),
    ...(rp.dstrike ? { dstrike: true as const } : {}),
    ...(rp.cap === 'small' ? { smallCaps: true } : {}),
    ...(rp.spc ? { spc: rp.spc } : {}),
    ...(sym ? { sym } : {}),
    ...(CASE_LANG.test(rp.lang ?? '') ? { lang: rp.lang } : {}),
    ...(rp.line ? { line: rp.line } : {}),
    ...(rp.hollow ? { hollow: true as const } : {}),
    ...(rp.grad ? { grad: rp.grad } : {}),
    ...(u && (rp.uFill ?? rp.uLn) ? { uColor: rp.uFill ?? rp.uLn } : {}),
    // (the run's own font: not `a:sym` over another font, whose ordinary characters are that font's)
    ...(sym && rp.face === sym ? { symText: true as const } : {}),
  }
}

/** the characters an item of a paragraph shows: a run's or field's text, a line break, an equation in linear form */
function itemText(c: XEl, now: Date, br = '\n'): string {
  if (c.n === 'r' || c.n === 'fld') return shownText(c, now)
  if (c.n === 'br') return br
  const math = (x: XEl): string =>
    x.n === 'm' ? x.c.filter((m) => m.n === 'oMath' || m.n === 'oMathPara').map(ommlText).join('') : x.n === 'r' || x.n === 'fld' ? textOf(kid(x, 't')) : ''
  const text = (c.n === 'm' ? math(c) : c.c.map(math).join('')).replace(/\s*[\r\n]\s*/g, ' ')
  // (one with nothing to read shows a box: what is there is seen, so that it is seen to be deleted)
  return text.trim() ? text : '\u25A1'
}

/** the color a slide's background shows through a chart, where it is not white: a gradient's is the mean of its stops */
function colorUnder(bg: Fill | undefined): string | undefined {
  const colors = bg?.t === 'solid' ? [bg.c] : bg?.t === 'grad' ? bg.grad.stops.map((s) => s.c) : []
  const seen = colors.map((c) => parseColor(c)).filter((c): c is NonNullable<typeof c> => !!c)
  if (!seen.length) return undefined
  const mean = (of: 'r' | 'g' | 'b') => Math.round(seen.reduce((a, c) => a + c[of] * c.a + 255 * (1 - c.a), 0) / seen.length)
  const hex = `#${(['r', 'g', 'b'] as const).map((k) => mean(k).toString(16).padStart(2, '0')).join('')}`
  return hex === '#ffffff' ? undefined : hex
}

/** the text of the title placeholder in a slide's shape tree (groups included), or '' */
function titleOf(tree: XEl | undefined, now: Date): string {
  for (const c of tree?.c ?? []) {
    const t = c.n === 'grpSp' ? titleOf(c, now) : c.n === 'sp' && ['title', 'ctrTitle'].includes(phOf(c)?.type ?? '') ? plainTitle(kids(kid(c, 'txBody'), 'p').map((p) => readItems(p).map((c) => itemText(c, now, ' ')).join(''))) : ''
    if (t) return t
  }
  return ''
}

const masterType = (t: string) => (t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' ? 'body' : t)

function indexPlaceholders(spTree: XEl | undefined) {
  const byIdx = new Map<string, XEl>()
  const byType = new Map<string, XEl>()
  const visit = (tree: XEl | undefined) => {
    for (const c of tree?.c ?? []) {
      if (c.n === 'grpSp') visit(c)
      const ph = phOf(c)
      if (!ph) continue
      if (ph.idx !== undefined && !byIdx.has(ph.idx)) byIdx.set(ph.idx, c)
      if (!byType.has(ph.type)) byType.set(ph.type, c)
    }
  }
  visit(spTree)
  return { byIdx, byType }
}

/** what a part was (null: absent) before and after an edit: the text of an XML part, the bytes of any other (a picture, an embedded workbook) */
export interface PartPatch {
  path: string
  before: string | Uint8Array | null
  after: string | Uint8Array | null
  /** the content type of a part that went when the step was taken back or made again (see `applyParts`) */
  type?: string
}

/**
 * One undoable edit. A shape edit is the slide XML before / after (`path`); a slide list edit (add, delete, move, hide…)
 * is the patches of every part it touched, the comments it removed, and the slide to show after undo / redo.
 */
export interface UndoEntry {
  path: string
  before: string
  after: string
  parts?: PartPatch[]
  gone?: DocComment[]
  focus?: [number, number]
  /** a slide delete: its note (see `prune.ts`) */
  slideNote?: string
  /** a text edit: the text it is of (slide, shape, cell), so that typing going on in it stays one step */
  text?: string
  /** a text edit: what tells the runs of the slide's edited texts from those of the file, before and after it */
  gen?: [before: GenSnap, after: GenSnap]
  /** a text edit: which entry of its text made it (see `forgetText`) */
  of?: number
}

/**
 * Where the paragraphs of a text went in an edit, as its references (`PParaSpec.k`) tell it, which only the copy that
 * made it can read: `was` marks the text they were said of, `to` is the new number of each old one (-1: gone). Lines
 * that say the same are told apart by this alone.
 */
export interface ParaMoves { was: string; to: number[] }

const markOfLines = (lines: string[]) => hexOf(hash128(JSON.stringify(lines)), 16)

/** what `lines` says, when it was said of the text `said`; else what the words say */
function movesOf(lines: ParaMoves | undefined, said: string[], now: string[]): number[] {
  const sound = lines && Array.isArray(lines.to) && lines.to.length === said.length && lines.was === markOfLines(said)
  // (in order, each a paragraph there is: what another sends is not taken as it is)
  let last = -1
  if (sound && lines.to.every((x) => x === -1 || (Number.isInteger(x) && x > last && x < now.length && (last = x) >= 0))) return lines.to
  return movedTo(said.map((text) => ({ text })), now.map((text) => ({ text })))
}

/** the run maps of the edited texts of one slide (see `genMaps`) */
export type GenSnap = [key: string, map: GenPara[]][]

/** a name that only counts the slide ("Slide 3", "page1", "Page-2"): it says nothing its place does not */
const COUNTED_NAME = /^(slide|page)[ _-]?\d+$/i

/**
 * What the list of slides says of a slide part: whether it is hidden from the show (`show="0"` on its root), and the
 * name it gives itself (`p:cSld name`: a page's name in a drawing)
 */
export async function slideHead(pkg: OpcPackage, path: string): Promise<{ hidden: boolean; name?: string }> {
  // both open the part: its first bytes are read, not the whole slide (every slide is asked when a deck opens)
  const reader = (await pkg.stream(path)).getReader()
  const chunks: Uint8Array[] = []
  let n = 0
  try {
    while (n < 4096) {
      const { done, value } = await reader.read()
      if (done) break
      chunks.push(value)
      n += value.length
    }
  } finally {
    void reader.cancel().catch(() => {})
  }
  const head = new Uint8Array(n)
  let at = 0
  for (const c of chunks) {
    head.set(c, at)
    at += c.length
  }
  const xml = decodeXml(head.subarray(0, 4096))
  const hidden = /<[\w:]*sld\b[^>]*\sshow="(?:0|false)"/.test(xml)
  const said = /<(?:\w+:)?cSld\b[^>]*?\sname=(?:"([^"]*)"|'([^']*)')/.exec(xml)
  const name = attrValue(said?.[1] ?? said?.[2] ?? '').trim()
  return name && !COUNTED_NAME.test(name) ? { hidden, name } : { hidden }
}

export class PptxPresentation {
  private masters = new Map<string, Promise<Master>>()
  /** the comments (read in `open`) */
  comments = new PptxComments()
  private layouts = new Map<string, Promise<Layout>>()
  /** charts by part (and by what was written under its name), read once however many slides show them */
  private charts = new Map<string, Promise<ChartModel | null>>()
  /** the points the presentation's charts may still read together: one read past them keeps its placeholder */
  private chartPoints = pointBudget()
  private chartKey = chartKeys()
  /** the points of the charts each slide shows: the slides together have a budget of them (a chart on a master is on every slide) */
  private shownPoints = new Map<number, PointBudget>()
  private tableStyles?: { as: string; read: Promise<Map<string, XEl>> }
  readonly meta: PresentationMeta

  private constructor(
    readonly pkg: OpcPackage,
    readonly mainPath: string,
    private defaultTextStyle: XEl | undefined,
    meta: PresentationMeta,
  ) {
    this.meta = meta
  }

  static async open(pkg: OpcPackage, mainPath: string): Promise<PptxPresentation> {
    const root = await pkg.xml(mainPath)
    if (!root) throw new Error('Missing presentation part')
    const rels = await pkg.rels(mainPath)
    const sz = kid(root, 'sldSz')
    const nsz = kid(root, 'notesSz')
    const slides: PresentationMeta['slides'] = []
    for (const s of kids(kid(root, 'sldIdLst'), 'sldId')) {
      const rel = rels.get(s.a['r:id'])
      if (rel && pkg.has(rel.target)) slides.push({ index: slides.length, path: rel.target, hidden: false })
    }
    // hidden slides say so on their own root: a show leaves them out, the list dims them. A named one says it there too
    await Promise.all(slides.map(async (s) => void Object.assign(s, await slideHead(pkg, s.path))))
    const meta: PresentationMeta = {
      w: emuToPx(num(sz?.a.cx, 9144000)),
      h: emuToPx(num(sz?.a.cy, 6858000)),
      ...(num(nsz?.a.cx) && num(nsz?.a.cy) ? { notesW: emuToPx(num(nsz!.a.cx)), notesH: emuToPx(num(nsz!.a.cy)) } : {}),
      count: slides.length,
      firstNumber: num(root.a.firstSlideNum, 1)!,
      slides,
    }
    const pres = new PptxPresentation(pkg, mainPath, kid(root, 'defaultTextStyle'), meta)
    // (the deck opens without it; `downloadCopy`, which must not miss a deletion, reads it and fails)
    pres.deleted = await readDeleted(pkg).catch((e: Error) => {
      console.warn('[office-engine] the note of deletions not read:', e.message)
      return new Map()
    })
    pres.comments = await readPptxComments(pkg, rels, slides, meta, (slide) => pres.corners(slide)).catch((e: Error) => {
      console.warn('[office-engine] comments not read:', e.message)
      return new PptxComments()
    })
    pres.comments.gone = await readPlaces(pkg)
    return pres
  }

  private async part(p: string): Promise<Part> {
    const root = await this.pkg.slideXml(p)
    if (!root) throw new Error(`Missing part ${p}`)
    const spTree = path(root, 'cSld', 'spTree')
    const rels = await this.pkg.rels(p)
    return { path: p, root, rels, vml: await this.vmlPictures(rels), spTree, ...indexPlaceholders(spTree) }
  }

  /**
   * An embedded object (a worksheet, a chart of Microsoft Graph, a slide) names the shape of the part's legacy
   * drawing that shows it (`spid`); PowerPoint 2007 files have its picture nowhere else, and newer ones keep the
   * picture of their own in an mc:Fallback, which is what is read (see `SLIDE_UNDERSTOOD`). The shapes' pictures, by shape id.
   */
  private async vmlPictures(rels: Rels): Promise<Map<string, string> | undefined> {
    let out: Map<string, string> | undefined
    for (const rel of relsOfType(rels, 'vmlDrawing')) {
      if (rel.external || !this.pkg.has(rel.target)) continue
      const [vml, vrels] = await Promise.all([this.pkg.xml(rel.target), this.pkg.rels(rel.target)])
      const walk = (el: XEl | undefined) => {
        if (!el) return
        const img = el.n === 'shape' ? kid(el, 'imagedata') : undefined
        // (o:relid, read without its prefix; r:id in what other writers make)
        const target = img ? vrels.get(img.a.relid ?? img.a['r:id'] ?? '') : undefined
        // a named shape keeps the id objects point at in o:spid
        if (target && !target.external) for (const id of [el.a.spid, el.a.id]) if (id) (out ??= new Map()).set(id, target.target)
        for (const c of el.c) walk(c)
      }
      walk(vml)
    }
    return out
  }

  private master(p: string): Promise<Master> {
    let m = this.masters.get(p)
    if (!m) {
      m = (async () => {
        const part = await this.part(p)
        const themeRel = relOfType(part.rels, 'theme')
        const theme = parseTheme(themeRel ? await this.pkg.xml(themeRel.target) : undefined)
        const themeRels = themeRel ? await this.pkg.rels(themeRel.target) : new Map()
        const clrMap = { ...(kid(part.root, 'clrMap')?.a ?? {}) }
        const tx = kid(part.root, 'txStyles')
        return { ...part, theme, themeRels, clrMap, title: kid(tx, 'titleStyle'), body: kid(tx, 'bodyStyle'), other: kid(tx, 'otherStyle') }
      })()
      this.masters.set(p, m)
    }
    return m
  }

  private layout(p: string): Promise<Layout> {
    let l = this.layouts.get(p)
    if (!l) {
      l = (async () => {
        const part = await this.part(p)
        const mRel = relOfType(part.rels, 'slideMaster')
        if (!mRel) throw new Error(`Layout ${p} has no master`)
        const master = await this.master(mRel.target)
        return { ...part, master, clrMap: clrMapOf(part.root, master.clrMap) }
      })()
      this.layouts.set(p, l)
    }
    return l
  }

  private async getTableStyles(): Promise<Map<string, XEl>> {
    const rel = relOfType(await this.pkg.rels(this.mainPath), 'tableStyles')
    // (a paste may give the deck a style, or the part itself)
    const as = rel ? `${rel.target}#${this.pkg.writesOf(rel.target)}` : ''
    if (this.tableStyles?.as !== as) {
      this.tableStyles = {
        as,
        read: (async () => {
          const map = new Map<string, XEl>()
          const root = rel ? await this.pkg.xml(rel.target) : undefined
          for (const s of kids(root, 'tblStyle')) map.set(s.a.styleId, s)
          return map
        })(),
      }
    }
    return this.tableStyles.read
  }

  /**
   * Whether the shape or picture `top` of slide `index` takes the color of its line from the file, its own or what it
   * inherits. Asked of the file, hidden or not, not of what is painted: it decides what an operation writes, which
   * every copy of a room must decide alike.
   */
  async lineColored(index: number, top: number): Promise<boolean> {
    const info = this.meta.slides[index]
    return !!info && (await this.renderer(index, await this.part(info.path), new Date())).lineColored(top)
  }

  private async renderer(index: number, slide: Part, now: Date): Promise<SlideRenderer> {
    const lRel = relOfType(slide.rels, 'slideLayout')
    const layout = lRel ? await this.layout(lRel.target) : undefined
    const master = layout?.master
    const theme = master?.theme ?? parseTheme(undefined)
    const clrMap = clrMapOf(slide.root, layout?.clrMap ?? master?.clrMap ?? {})
    return new SlideRenderer(this, slide, layout, master, theme, clrMap, index, await this.getTableStyles(), now)
  }

  /** of the groups `groups` of slide `path`, those written inside `mc:AlternateContent`, which are not taken apart */
  private async wrappedIn(path: string, groups: Record<number, Box>): Promise<{ wrapped?: number[] }> {
    const xml = await this.pkg.text(path)
    if (!xml.includes('AlternateContent')) return {}
    const nodes = parseRaw(xml)
    const tree = kidOf(kidOf(rootEl(nodes), 'cSld'), 'spTree')
    const out: number[] = []
    for (const c of tree?.c ?? []) {
      if (!isNode(c) || local(c.q) !== 'AlternateContent') continue
      walkOoxml(c, (n) => {
        const id = local(n.q) === 'cNvPr' ? Number(getAttr(n, 'id')) : NaN
        if (groups[id] && !out.includes(id)) out.push(id)
        return false
      })
    }
    return out.length ? { wrapped: out } : {}
  }

  /** a slide as it is shown at `now` (what its automatic dates say) */
  async slide(index: number, now = new Date()): Promise<SlideModel> {
    const info = this.meta.slides[index]
    if (!info) throw new Error(`No slide #${index}`)
    const slide = await this.part(info.path)
    const r = await this.renderer(index, slide, now)
    const { layout, master, theme } = r
    const els: SlideEl[] = []
    const showSlideMaster = slide.root.a.showMasterSp !== '0'
    if (master && showSlideMaster && layout?.root.a.showMasterSp !== '0') r.walk(master, master.spTree, identity, els, true)
    if (layout && showSlideMaster) r.walk(layout, layout.spTree, identity, els, true)
    r.walk(slide, slide.spTree, identity, els, false)
    // charts take the place of their frames' placeholders where their parts can be read, and while the slides' charts
    // together are within their budget of points
    const models: (ChartModel | null)[] = []
    for (const c of r.charts) models.push(await this.chart(c.target, theme, r.clrMap))
    // (nothing is awaited from here to the slide's share being set: slides read at the same time must not take the same
    // points; the share it had is given back first, the slide being read again)
    this.shownPoints.delete(index)
    const bg = r.background()
    const under = colorUnder(bg)
    const others = { left: 0, spare: 0 }
    for (const n of this.shownPoints.values()) {
      others.left += n.left
      others.spare += n.spare
    }
    const room = { left: MAX_READ_POINTS - others.left, spare: MAX_READ_POINTS - others.spare }
    await this.drawDiagrams(r, els)
    r.charts.forEach((c, k) => {
      const i = els.indexOf(c.el)
      const model = models[k]
      const shown = i >= 0 && model ? showable(room, model) : undefined
      // (a chart's labels are colored by what shows through it: a copy per background, with a picture of its own)
      if (shown) els[i] = { t: 'chart', box: c.el.box, model: under ? { ...shown, under, key: `${shown.key} ${under}` } : shown, ...(c.el.top !== undefined ? { top: c.el.top } : {}), ...(c.el.action ? { action: c.el.action } : {}), ...(c.el.alt ? { alt: c.el.alt } : {}), ...(c.el.grpFx ? { grpFx: c.el.grpFx } : {}) }
    })
    this.shownPoints.set(index, { left: MAX_READ_POINTS - others.left - room.left, spare: MAX_READ_POINTS - others.spare - room.spare })
    return {
      index,
      number: this.meta.firstNumber + index,
      w: this.meta.w,
      h: this.meta.h,
      bg,
      els,
      ...(Object.keys(r.groups).length ? { groups: r.groups, ...(await this.wrappedIn(info.path, r.groups)) } : {}),
      ...(r.frames.length ? { frames: r.frames } : {}),
      hidden: slide.root.a.show === '0' || slide.root.a.show === 'false',
      // (a hidden title is not drawn, and still names its slide: authors hide one for the outline's sake)
      title: r.title ?? (titleOf(slide.spTree, now) || undefined),
      notes: await this.notesOf(slide.rels, now),
    }
  }

  /**
   * Diagrams take the place of their frames' placeholders where their saved drawings can be read, while those of the
   * slide are within their budget (many frames may show one large drawing).
   */
  private async drawDiagrams(r: SlideRenderer, els: SlideEl[]): Promise<void> {
    if (!r.diagrams.length) return
    const parts = new DiagramParts(this.pkg)
    const sized = new Map<Part, Promise<Map<number, RNode>>>()
    const budget = diagramBudget(5000, 16 << 20)
    for (const d of r.diagrams) {
      const i = els.indexOf(d.el)
      if (i < 0) continue
      const shown = await parts.place(budget, d.part.rels, d.data, d.colors)
      if (!shown) continue
      const found = shown.drawing
      let frames = sized.get(d.part)
      if (!frames) sized.set(d.part, (frames = this.sizedFrames(d.part.path)))
      const frame = d.id !== undefined ? (await frames).get(d.id) : undefined
      const at = frame && drawnSize(frame, found)
      const inner = r.diagram(found, shown.colors)
      if (!inner.length) continue
      const { box, top, action, alt, grpFx } = d.el
      els[i] = { t: 'diagram', box, w: at ? emuToPx(at.cx) : d.w, h: at ? emuToPx(at.cy) : d.h, els: diagramIn(grpFx, inner), ...(top !== undefined ? { top } : {}), ...(action ? { action } : {}), ...(alt ? { alt } : {}), ...(grpFx ? { grpFx } : {}) }
    }
  }

  /** the graphic frames of a part by their ids, when any of them notes what size its diagram was drawn for */
  private async sizedFrames(part: string): Promise<Map<number, RNode>> {
    const out = new Map<number, RNode>()
    const xml = await this.pkg.text(part)
    if (!xml.includes(DRAWN_NS)) return out
    for (const n of parseRaw(xml)) {
      if (!isNode(n)) continue
      walkOoxml(n, (c) => {
        if (local(c.q) !== 'graphicFrame') return
        const id = getAttr(kidOf(kidOf(c, 'nvGraphicFramePr'), 'cNvPr') ?? c, 'id')
        if (id !== undefined && !out.has(Number(id))) out.set(Number(id), c)
        return true
      })
    }
    return out
  }

  /** a chart in the colors of the slide that shows it: read once per color map */
  private chart(target: string, theme: Theme, clrMap: Record<string, string>): Promise<ChartModel | null> {
    const as = `${target}#${this.pkg.writesOf(target)} ${Object.entries(clrMap).sort().join(' ')}`
    let c = this.charts.get(as)
    if (!c) {
      c = (async () => {
        const model = this.pkg.has(target)
          ? await readSavedChart(await this.pkg.chartXml(target), { theme: await chartTheme(this.pkg, target, theme), clrMap, clear: true, slides: true, left: !(await this.pkg.ofOffice2007()), budget: this.chartPoints })
          : null
        return model && { ...model, key: this.chartKey(as) }
      })().catch((e: Error) => {
        console.warn('[office-engine] chart not read:', e.message)
        return null
      })
      this.charts.set(as, c)
    }
    return c
  }

  /** every slide's title placeholder text ('' where there is none): its XML only, nothing laid out */
  async titles(now = new Date()): Promise<string[]> {
    const out: string[] = []
    for (const s of this.meta.slides) out.push(titleOf((await this.part(s.path)).spTree, now))
    return out
  }

  /** speaker notes: the text of the body placeholder of the slide's notes slide (paragraphs on lines) */
  private async notesOf(slideRels: Rels, now: Date): Promise<string | undefined> {
    const rel = relOfType(slideRels, 'notesSlide')
    const root = rel ? await this.pkg.slideXml(rel.target) : undefined
    for (const sp of kids(path(root, 'cSld', 'spTree'), 'sp')) {
      if (path(sp, 'nvSpPr', 'nvPr', 'ph')?.a.type !== 'body') continue
      const lines = kids(kid(sp, 'txBody'), 'p').map((p) => readItems(p).map((c) => itemText(c, now)).join(''))
      const text = lines.join('\n')
      return text.trim() ? text : undefined
    }
    return undefined
  }
  get defaults() {
    return this.defaultTextStyle
  }

  // ---------------------------------------------------------------- editing

  private genMaps = new Map<string, GenPara[]>()
  /** of the pictures put in that have an SVG version: the raster's media part → the SVG's (see `addImagePart`) */
  svgOf = new Map<string, string>()
  /** what was deleted from the slides: what a save drops with the shapes (see `prune.ts`) */
  deleted: Deleted = new Map()
  /** the saves are files a collaboration joins from (see `compact`): they keep what was deleted */
  keepDeleted = false
  /** structural edits (shapes, slides) */
  touched = false
  /** edits of a slide (its XML before / after: shapes, text) and of the slide list, for undo */
  undoStack: UndoEntry[] = []
  redoStack: UndoEntry[] = []
  /** how many times a text began steps of its own (see `setText`: `step`); the steps it made then say which time */
  private textRun = 0
  private originals = new Map<string, string>()
  private lateShapes = new Map<string, string>()
  /** the paragraphs a kept template (`lateShapes`) had before any were added to it (see `intern`) */
  private tplBase = new Map<string, number>()

  /**
   * Takes the slide XML that text edits use as template (their run references point into it).
   * Done lazily on the first text edit; collaboration takes it up front. The templates are this copy's own: what an
   * edit shares is the paragraphs it gives (`textXml`), which every copy writes whatever its templates are.
   */
  async keepOriginal(path: string) {
    if (!this.originals.has(path)) this.originals.set(path, await this.pkg.text(path))
  }

  /**
   * Forgets what was kept of the texts of slides that are gone (their templates, their run maps): a slide added later
   * may take the part name of one that was deleted, and its texts are not those.
   */
  pruneText() {
    const there = new Set(this.meta.slides.map((s) => s.path))
    for (const p of [...this.originals.keys()]) if (!there.has(p)) this.originals.delete(p)
    for (const m of [this.lateShapes, this.tplBase, this.genMaps] as Map<string, unknown>[]) {
      for (const k of [...m.keys()]) if (!there.has(k.slice(0, k.lastIndexOf('#')))) m.delete(k)
    }
  }

  private places = new Map<string, { xml: string; layout?: string; of: Promise<Map<number, Box>> }>()
  /**
   * Where the shapes of slide `slide` stand, by their ids (none where the slide or its layout cannot be read). Kept until
   * the slide is another, or has another layout: the comments ask after every change.
   */
  async corners(slide: string): Promise<Map<number, Box>> {
    if (!this.pkg.has(slide)) return new Map()
    const xml = await this.pkg.text(slide)
    const layout = relOfType(await this.pkg.rels(slide), 'slideLayout')?.target
    const had = this.places.get(slide)
    if (had?.xml === xml && had.layout === layout) return had.of
    const read = async () => {
      const part = await this.part(slide)
      const r = await this.renderer(this.meta.slides.findIndex((s) => s.path === slide), part, new Date()).catch(() => undefined)
      // (a layout that cannot be read: the places the slide itself says)
      return r?.corners() ?? cornersOf(part.spTree, (el, xf) => ((raw) => raw && xf(raw))(readXfrm(path(el, 'spPr', 'xfrm'))))
    }
    const of = read().catch(() => new Map<number, Box>())
    this.places.set(slide, { xml, layout, of })
    return of
  }

  /** the ids no new shape of slide `path` gets: those of deleted shapes, and of the shapes its comments go with */
  takenIds(path: string): number[] {
    return [...deletedIds(this.deleted.get(path)), ...this.comments.tiedTo(path)]
  }

  /** see `SlideRenderer.placeOf` */
  async placeOf(index: number, id: number): Promise<Box | undefined> {
    const info = this.meta.slides[index]
    return info && (await this.renderer(index, await this.part(info.path), new Date())).placeOf(id)
  }

  /** see `SlideRenderer.heldAt` */
  async heldAt(index: number, id: number): Promise<Box | undefined> {
    const info = this.meta.slides[index]
    return info && (await this.renderer(index, await this.part(info.path), new Date())).heldAt(id)
  }

  /**
   * What `shape` of slide `path` (parsed: `nodes`) holds was changed: an `mc:Fallback` around it would go on showing it
   * as it was, to a reader that takes that one. It goes, and a save drops what only it used.
   */
  async dropFallback(path: string, nodes: RChild[], shape: RNode): Promise<void> {
    const gone = takeFallbacks(rootEl(nodes)!, shape)
    if (!gone.length) return
    const prefixes = relPrefixes(serialize(nodes))
    const rels = await this.pkg.rels(path)
    for (const n of gone) {
      for (const id of relIdsIn(n, prefixes)) {
        const r = rels.get(id)
        if (r) this.note(path, `@${id} ${r.target}`)
      }
    }
  }

  /** notes something of slide `path` that a save drops when nothing on the slide names it (see `prune.ts`) */
  note(path: string, key: string) {
    let noted = this.deleted.get(path)
    if (!noted) this.deleted.set(path, (noted = new Set()))
    noted.add(key)
  }

  genMap(path: string, sid: number, cell?: [number, number]): GenPara[] | undefined {
    return this.genMaps.get(tkey(path, sid, cell))
  }

  /** the run maps of a slide's edited texts, as they are now */
  genSnap(path: string): GenSnap {
    return [...this.genMaps].filter(([k]) => k.startsWith(path + '#'))
  }

  /** puts back the run maps of a slide (undo / redo of a text edit: they go with the slide's XML) */
  genRestore(path: string, snap: GenSnap) {
    for (const k of [...this.genMaps.keys()]) if (k.startsWith(path + '#')) this.genMaps.delete(k)
    for (const [k, v] of snap) this.genMaps.set(k, v)
  }

  get dirty() {
    return this.genMaps.size > 0 || this.touched || this.comments.dirty
  }

  /**
   * The template of text `key` (a shape, or a table cell): what the run references of an edit point into. The shape
   * as the slide had it when its first edit came (`originals`), or a copy kept by key: a shape added after that is its
   * own template, and so is a template that was given paragraphs of its own (see `intern`).
   */
  private template(p: string, sid: number, cell?: [number, number]): RNode | undefined {
    const late = this.lateShapes.get(tkey(p, sid, cell))
    if (late) return parseRaw(late)[0] as RNode
    // (a copy: what is taken for a template may be written to)
    const held = this.syncing?.path === p ? this.syncing : undefined
    const nodes = held ? held.nodes : parseRaw(this.originals.get(p)!)
    let found: RNode | undefined
    if (held) {
      // (each asked for once among many: looked up, not searched for)
      const key = tkey(p, sid, cell)
      if (!held.found.has(key)) held.found.set(key, cell ? findCell(nodes, sid, cell) : (held.shapes ??= shapesById(nodes)).get(sid))
      found = held.found.get(key)
      return found && clone(found)
    }
    return cell ? findCell(nodes, sid, cell) : findShape(nodes, sid)
  }

  /** the slide as it was opened, read once while the texts of many of its shapes are gone through */
  private syncing?: { path: string; nodes: RChild[]; found: Map<string, RNode | undefined>; shapes?: Map<number, RNode> }

  /**
   * The paragraphs `paras` say, built from the template `orig` of text `key`: the properties of a paragraph are those
   * of the template paragraph `k` (left out: the last one the template had first), those of a run are those of the
   * template run `src`, with what the edit sets on top. A paragraph that says what one of the text's (`shape`) says is
   * that one, as it is (see `keepParas`). `map`: the reference each paragraph and run was built from. `lines`: where
   * the paragraphs of the text went, when the references say more of it than the words do (see `ParaMoves`).
   */
  private buildParas(key: string, orig: RNode, shape: RNode, paras: PParaSpec[]): { nodes: RNode[]; map: GenPara[]; lines?: ParaMoves } {
    const origBody = kidOf(orig, 'txBody')
    const origParas = kidsOf(origBody, 'p')
    const A = prefixOf((kidOf(origBody, 'bodyPr') ?? origParas[0])?.q ?? 'a:x') || 'a:'
    const last = origParas[(this.tplBase.get(key) ?? origParas.length) - 1]
    const origRuns = origParas.map(runsOf)
    const map: GenPara[] = []
    const nodes: RNode[] = paras.map((spec) => {
      const tpl = spec.k !== undefined ? origParas[spec.k] : last
      const node = el(A + 'p')
      const tplPPr = kidOf(tpl, 'pPr')
      const wants = spec.algn || spec.lvl !== undefined || spec.bullet || spec.lnPct
      const ppr = tplPPr ? clone(tplPPr) : wants ? el(A + 'pPr') : undefined
      if (ppr && wants) applyPPr(ppr, spec, A)
      if (ppr) node.c.push(ppr)
      const end = kidOf(tpl, 'endParaRPr')
      const gp: GenPara = { k: spec.k, runs: [] }
      // (a run that has no properties of its own gets none; text with no run to build on, those of the paragraph's end)
      const baseRPr = (src?: [number, number]) => {
        const r = src ? origRuns[src[0]]?.[src[1]] : undefined
        const own = r ? kidOf(r, 'rPr') : endRPr(end, A)
        return own ? clone(own) : undefined
      }
      // (a run without properties gets none when what is set leaves nothing to say, as clearing does)
      const withSet = (own: RNode | undefined, set: PRunSet) => {
        const rPr = own ?? el(A + 'rPr')
        applyPRunSet(rPr, set, A)
        return own || rPr.c.length || rPr.a.trim() ? rPr : undefined
      }
      for (const run of spec.runs) {
        if (run.fld && run.src) {
          const f = origRuns[run.src[0]]?.[run.src[1]]
          if (f) {
            const field = clone(f)
            // (an equation is written back as it was)
            if (run.set && local(field.q) === 'fld') {
              const own = kidOf(field, 'rPr')
              const rPr = withSet(own, run.set)
              if (rPr && !own) field.c.unshift(rPr)
              field.self = false
            }
            node.c.push(field)
            gp.runs.push(run.src)
          }
          continue
        }
        const pieces = run.text.split('\n')
        pieces.forEach((piece, i) => {
          let rPr = baseRPr(run.src)
          if (run.set) rPr = withSet(rPr, run.set)
          if (i > 0) {
            node.c.push(el(A + 'br', {}, rPr ? [clone(rPr)] : []))
            gp.runs.push(run.src)
          }
          if (piece) {
            node.c.push(el(A + 'r', {}, [...(rPr ? [rPr] : []), el(A + 't', {}, [escText(piece)])]))
            gp.runs.push(run.src)
          }
        })
      }
      // (a paragraph that had none gets none; a new text, the usual one. One left without text keeps the look of what it had)
      if (spec.end && !gp.runs.length) {
        const rPr = baseRPr(spec.end.src) ?? el(A + 'rPr', { lang: 'en-US', dirty: '0' })
        if (spec.end.set) applyPRunSet(rPr, spec.end.set, A)
        removeKids(rPr, (l) => l === 'hlinkClick' || l === 'hlinkMouseOver')
        rPr.self = rPr.c.length === 0
        node.c.push({ ...rPr, q: A + 'endParaRPr' })
      } else if (end) node.c.push(clone(end))
      else if (!tpl) node.c.push(el(A + 'endParaRPr', { lang: 'en-US', dirty: '0' }))
      node.self = false
      map.push(gp)
      return node
    })
    const at = (i: number) => (paras[i].k !== undefined ? origParas[paras[i].k!] : undefined)
    const kept = keepParas(kidsOf(kidOf(shape, 'txBody'), 'p'), nodes, at)
    return { nodes: kept, map, lines: this.paraMoves(key, shape, paras, kept) }
  }

  /** see `ParaMoves`; undefined when the words alone say the same */
  private paraMoves(key: string, shape: RNode, paras: PParaSpec[], nodes: RNode[]): ParaMoves | undefined {
    const said = paragraphsOf(shape)
    const now = nodes.map(paragraphText)
    const gm = this.genMaps.get(key)
    const was: Line[] = said.map((text, i) => ({ text, k: gm ? gm[i]?.k : i }))
    const to = movedTo(was, now.map((text, i) => ({ text, k: paras[i].k })))
    const words = movedTo(said.map((text) => ({ text })), now.map((text) => ({ text })))
    return to.some((x, i) => x !== words[i]) ? { was: markOfLines(said), to } : undefined
  }

  /**
   * The run map of text `key` as its paragraphs are now (`shape`: the shape or cell in the slide): for each
   * paragraph the template paragraph that has its properties, for each run the template run that has its
   * properties. An edit made from the model (`k`, `src`) then builds on the text as it is: a word made bold stays
   * bold when the text is typed in again. What the template does not hold (a run that was given a format, a
   * paragraph a collaborator wrote) is added to it, in paragraphs after its own: a template only grows, so a reference
   * taken from an older model keeps its meaning. `hint`: the references the paragraphs were built from, kept where
   * they still say what the text has. Returns whether the map is the one a text has without any (each run its own).
   */
  private intern(p: string, sid: number, cell: [number, number] | undefined, shape: RNode, hint?: GenPara[]): boolean {
    const key = tkey(p, sid, cell)
    const tpl = this.template(p, sid, cell)
    const cur = kidsOf(kidOf(shape, 'txBody'), 'p')
    if (!tpl) {
      // (a shape the slide did not have when its template was taken: it is its own, as it is now)
      this.lateShapes.set(key, serialize([shape]))
      this.tplBase.set(key, cur.length)
      this.genMaps.delete(key)
      return true
    }
    let body = kidOf(tpl, 'txBody')
    const tplParas = kidsOf(body, 'p')
    const A = prefixOf((kidOf(body, 'bodyPr') ?? tplParas[0] ?? cur[0])?.q ?? 'a:x') || 'a:'
    const tplRuns = tplParas.map(runsOf)
    const paraSig = (n: RNode) => `${sigOf(kidOf(n, 'pPr'))}\u0000${sigOf(kidOf(n, 'endParaRPr'))}`
    const byPara = new Map<string, number>()
    tplParas.forEach((n, i) => byPara.has(paraSig(n)) || byPara.set(paraSig(n), i))
    const byRun = new Map<string, [number, number]>()
    tplRuns.forEach((rs, i) => rs.forEach((c, j) => byRun.has(runSig(c)) || byRun.set(runSig(c), [i, j])))
    const holds = (src: [number, number] | undefined, sig: string) => !!src && !!tplRuns[src[0]]?.[src[1]] && runSig(tplRuns[src[0]][src[1]]) === sig
    const added: RNode[] = []
    const map: GenPara[] = cur.map((para, pi) => {
      const ps = paraSig(para)
      const hk = hint?.[pi]?.k
      let k = hk !== undefined && tplParas[hk] && paraSig(tplParas[hk]) === ps ? hk : tplParas[pi] && paraSig(tplParas[pi]) === ps ? pi : byPara.get(ps)
      // what this paragraph has that the template lacks: one paragraph more in the template, with its properties
      let more: RNode | undefined
      const grow = () => {
        if (!more) {
          const pPr = kidOf(para, 'pPr')
          const end = kidOf(para, 'endParaRPr')
          more = { q: para.q, a: para.a, self: false, c: [...(pPr ? [clone(pPr)] : []), ...(end ? [clone(end)] : [])] }
          added.push(more)
        }
        return tplParas.length + added.indexOf(more)
      }
      if (k === undefined) {
        k = grow()
        byPara.set(ps, k)
      }
      const fromEnd = sigOf(endRPr(kidOf(para, 'endParaRPr'), A))
      const runs = runsOf(para).map((c, j): [number, number] | undefined => {
        const sig = runSig(c)
        const h = hint?.[pi]?.runs[j]
        if (holds(h, sig)) return h
        const rPr = isRun(c) ? kidOf(c, 'rPr') : undefined
        // a run that says nothing of its own: the one in its place when that one says nothing either, else none
        if (isRun(c) && !rPr) return tplRuns[pi]?.[j] && !kidOf(tplRuns[pi][j], 'rPr') && isRun(tplRuns[pi][j]) ? [pi, j] : undefined
        if (holds([pi, j], sig)) return [pi, j]
        // a run that says what the end of its paragraph does: no run to build on
        if (rPr && sigOf(rPr) === fromEnd) return undefined
        const known = byRun.get(sig)
        if (known) return known
        const at = grow()
        const kept = clone(c)
        const end = more!.c.length && local((more!.c[more!.c.length - 1] as RNode).q) === 'endParaRPr' ? more!.c.length - 1 : more!.c.length
        more!.c.splice(end, 0, kept)
        const src: [number, number] = [at, runsOf(more!).indexOf(kept)]
        byRun.set(sig, src)
        return src
      })
      return { k, runs }
    })
    if (added.length) {
      if (!this.tplBase.has(key)) this.tplBase.set(key, tplParas.length)
      if (!body) {
        const now = kidOf(shape, 'txBody')!
        body = { q: now.q, a: now.a, self: false, c: [] }
        if (cell) tpl.c.unshift(body)
        else tpl.c.push(body)
        tpl.self = false
      }
      body.c.push(...added)
      body.self = false
      this.lateShapes.set(key, serialize([tpl]))
    }
    this.genMaps.set(key, map)
    return !added.length && map.every((g, pi) => g.k === pi && g.runs.every((r, j) => r?.[0] === pi && r[1] === j))
  }

  /**
   * Writes `nodes` as the paragraphs of the text of shape `sid` (its table cell `cell`) on slide `index`. `map`: the
   * references they were built from (see `intern`). `size`: what the text takes, for a shape that grows to it.
   */
  private async writeParas(index: number, sid: number, cell: [number, number] | undefined, make: (key: string, orig: RNode, shape: RNode) => { nodes: RNode[]; map?: GenPara[]; lines?: ParaMoves; merged?: true }, step: boolean, size?: TextSize): Promise<SlideModel> {
    const info = this.meta.slides[index]
    if (!info) throw new Error(`No slide #${index}`)
    const p = info.path
    await this.keepOriginal(p)
    const before = await this.pkg.text(p)
    const genBefore = this.genSnap(p)
    const curNodes = parseRaw(before)
    // a table cell (`a:tc`) holds its text like a shape (`p:sp`) does: an `txBody` of `a:p`
    const shape = cell ? findCell(curNodes, sid, cell) : findShape(curNodes, sid)
    // a shape added after the slide's original was taken is its own template
    const key = tkey(p, sid, cell)
    if (shape && !this.template(p, sid, cell)) {
      this.lateShapes.set(key, serialize([shape]))
      this.tplBase.set(key, kidsOf(kidOf(shape, 'txBody'), 'p').length)
    }
    const origShape = this.template(p, sid, cell)
    if (!shape || !origShape) throw new Error(cell ? `Cell ${cell} of table ${sid} not found` : `Shape ${sid} not found`)
    dropDeadLinks(origShape, await this.pkg.rels(p))
    const { nodes, map, lines, merged } = make(key, origShape, shape)
    await this.linkRels(p, nodes)
    // (given as XML by a copy that made them before a slide they link to went)
    const rels = await this.pkg.rels(p)
    for (const n of nodes) dropDeadLinks(n, rels)
    let txBody = kidOf(shape, 'txBody')
    if (!txBody) {
      const P = prefixOf(shape.q)
      const origBody = kidOf(origShape, 'txBody')
      const A = prefixOf((kidOf(origBody, 'bodyPr') ?? kidsOf(origBody, 'p')[0] ?? nodes[0])?.q ?? 'a:x') || 'a:'
      txBody = el((cell ? A : P) + 'txBody', {}, [el(A + 'bodyPr'), el(A + 'lstStyle')])
      // in a cell the text body comes before the cell properties
      if (cell) shape.c.unshift(txBody)
      else setOrdered(shape, txBody, 'txBody', SP_ORDER)
      shape.self = false
    }
    const had = serialize(kidsOf(txBody, 'p'))
    const said = cell ? [] : paragraphsOf(shape)
    const keep = txBody.c.filter((c) => !(isNode(c) && local(c.q) === 'p'))
    txBody.c = [...keep, ...nodes]
    txBody.self = false
    // (the animations name paragraphs by their numbers)
    if (!cell) {
      const now = paragraphsOf(shape)
      retime(curNodes, sid, movesOf(lines, said, now), now.length)
    }
    const read = size && !cell && !merged ? await this.slide(index) : undefined
    const sized = !!read && (fitToText(curNodes, shape, read, sid, size!) || shrinkText(shape, read, sid, size!))
    if (sized || serialize(nodes) !== had) await this.dropFallback(p, curNodes, shape)
    const text = serialize(curNodes)
    this.pkg.setPart(p, text)
    this.intern(p, sid, cell, shape, map)
    if (step) this.textRun++
    if (text !== before) {
      const top = this.undoStack[this.undoStack.length - 1]
      if (!step && top?.text === key && top.after === before && top.gen) {
        top.after = text
        top.gen[1] = this.genSnap(p)
      } else {
        this.undoStack.push({ path: p, before, after: text, text: key, gen: [genBefore, this.genSnap(p)], of: this.textRun })
        if (this.undoStack.length > 200) this.undoStack.shift()
      }
      this.redoStack = []
    }
    const model = await this.slide(index)
    return merged ? { ...model, merged } : model
  }

  /**
   * Gives the links put in paragraphs (`LINK_TO`) their relationships. An id is made from the address, so that every
   * copy of a room writes the same. An address that would run something is left out.
   */
  private async linkRels(path: string, paras: RNode[]) {
    const found: [rPr: RNode, link: RNode, to: string][] = []
    const look = (n: RNode) => {
      for (const c of n.c) {
        if (!isNode(c)) continue
        const to = local(c.q) === 'hlinkClick' ? getAttr(c, LINK_TO) : undefined
        if (to !== undefined) found.push([n, c, to])
        else look(c)
      }
    }
    paras.forEach(look)
    if (!found.length) return
    const ids = await this.pkg.addRels(path, `${REL_NS}/hyperlink`, found.filter((f) => safeHref(f[2])).map((f) => f[2]), true, true)
    for (const [rPr, link, to] of found) {
      const id = ids.get(to)
      if (id === undefined) rPr.c.splice(rPr.c.indexOf(link), 1)
      else (setAttr(link, LINK_TO, undefined), setAttr(link, 'r:id', id))
      rPr.self = rPr.c.length === 0
    }
  }

  /** how many steps there are to take back besides those of the text entered last */
  get enteredAt(): number {
    return this.undoStack.filter((e) => e.of !== this.textRun).length
  }

  /**
   * The text entered last is as it was entered again (all that was typed is undone): the steps it made are no edit to
   * take back, so they go, and its slide is as before them. Null when there are none, or other edits came after.
   */
  async forgetText(): Promise<{ index: number; model: SlideModel } | null> {
    const from = this.undoStack.findIndex((e) => e.of === this.textRun)
    const tail = from < 0 ? [] : this.undoStack.slice(from)
    const first = tail[0]
    if (!first?.text || !first.gen || tail.some((e) => e.of !== this.textRun || e.text !== first.text)) return null
    this.undoStack.length -= tail.length
    this.pkg.setPart(first.path, first.before)
    this.genRestore(first.path, first.gen[0])
    const index = this.meta.slides.findIndex((s) => s.path === first.path)
    return index < 0 ? null : { index, model: await this.slide(index) }
  }

  /**
   * Rewrites the paragraphs of shape `sid` on slide `index` and returns the re-rendered slide.
   * `step`: the edit begins a step of its own for undo (the text was just entered). Without it, typing that goes on in
   * the text the last edit was of is one step with it. `size`: what the text takes as laid out, for a shape that grows
   * to its text (`autofit: 'shape'`): it gets that size in the same step.
   */
  async setText(index: number, sid: number, paras: PParaSpec[], cell?: [number, number], step = false, size?: TextSize): Promise<SlideModel> {
    return this.writeParas(index, sid, cell, (key, orig, shape) => this.buildParas(key, orig, shape, paras), step, size)
  }

  /**
   * The paragraphs an edit of a text (`setText`) writes, as XML: what a collaboration shares of it. The references of
   * `paras` (`k`, `src`) mean something in this copy only (its templates are its own); the paragraphs they give are
   * what every copy writes (`setTextXml`).
   */
  async textXml(index: number, sid: number, paras: PParaSpec[], cell?: [number, number]): Promise<{ xml: string[]; map: GenPara[]; lines?: ParaMoves }> {
    const info = this.meta.slides[index]
    if (!info) throw new Error(`No slide #${index}`)
    const p = info.path
    await this.keepOriginal(p)
    const key = tkey(p, sid, cell)
    let orig = this.template(p, sid, cell)
    const nodes = parseRaw(await this.pkg.text(p))
    const shape = cell ? findCell(nodes, sid, cell) : findShape(nodes, sid)
    if (!shape) throw new Error(cell ? `Cell ${cell} of table ${sid} not found` : `Shape ${sid} not found`)
    if (!orig) {
      this.lateShapes.set(key, serialize([shape]))
      this.tplBase.set(key, kidsOf(kidOf(shape, 'txBody'), 'p').length)
      orig = this.template(p, sid, cell)!
    }
    dropDeadLinks(orig, await this.pkg.rels(p))
    const made = this.buildParas(key, orig, shape, paras)
    return { xml: made.nodes.map((n) => serialize(n)), map: made.map, ...(made.lines && !cell ? { lines: made.lines } : {}) }
  }

  /**
   * Writes paragraphs given as XML (see `textXml`) as the text of shape `sid`: nothing of this copy's templates goes
   * into them, so every copy that holds the shape writes the same. `map`: the references they were built from here,
   * when they were (the copy that made the edit). `lines`: where the paragraphs went, as that copy saw it.
   */
  async setTextXml(index: number, sid: number, xml: string[], cell?: [number, number], map?: GenPara[], step = false, size?: TextSize, lines?: ParaMoves, combine?: (cur: RNode[], nodes: RNode[]) => { paras: RNode[]; to: number[] } | undefined): Promise<SlideModel> {
    const nodes = xml.map(paraNode)
    return this.writeParas(index, sid, cell, (_key, _orig, shape) => {
      const both = combine?.(kidsOf(kidOf(shape, 'txBody'), 'p'), nodes)
      // (what was measured, and where the lines went as its author saw them, was of its text alone)
      return both ? { nodes: both.paras, merged: true as const, lines: { was: markOfLines(paragraphsOf(shape)), to: both.to } } : { nodes, map, lines }
    }, step, size)
  }

  /**
   * The run maps of the texts of slide `path` made again from its XML as it is (see `intern`): its shapes were put
   * back to what they were (an operation taken back), or written by someone else, and what the maps said of their
   * runs is no longer what the runs are. `tops`: only the texts in the top-level elements with these ids.
   */
  async syncText(path: string, tops?: ReadonlySet<number>) {
    await this.keepOriginal(path)
    const nodes = parseRaw(await this.pkg.text(path))
    const original = this.originals.get(path)
    this.syncing = original === undefined ? undefined : { path, nodes: parseRaw(original), found: new Map() }
    // (of two shapes with one id the first is the one a text edit finds: its text is the text of that id)
    const seen = new Set<string>()
    const sync = (sid: number, cell: [number, number] | undefined, shape: RNode) => {
      const key = tkey(path, sid, cell)
      if (seen.has(key)) return
      seen.add(key)
      // (a text nothing was ever said of, in a shape that has no template: it is read as it is)
      if (!this.genMaps.has(key) && !this.template(path, sid, cell)) return
      if (this.intern(path, sid, cell, shape)) this.genMaps.delete(key)
    }
    const idOfEl = (c: RNode) => {
      for (const k of c.c) {
        if (!isNode(k) || !/^nv\w+Pr$/.test(local(k.q))) continue
        const id = getAttr(kidOf(k, 'cNvPr') ?? c, 'id')
        return id !== undefined ? Number(id) : undefined
      }
      return undefined
    }
    const visit = (n: RNode) => {
      walkOoxml(n, (c) => {
        const l = local(c.q)
        if (l === 'sp') {
          const id = idOfEl(c)
          if (id !== undefined && kidOf(c, 'txBody')) sync(id, undefined, c)
          return true
        }
        if (l === 'graphicFrame') {
          const id = idOfEl(c)
          let tbl: RNode | undefined
          walkOoxml(c, (t) => {
            if (tbl) return true
            if (local(t.q) === 'tbl') tbl = t
            return !!tbl
          })
          if (id !== undefined && tbl) kidsOf(tbl, 'tr').forEach((tr, r) => kidsOf(tr, 'tc').forEach((tc, col) => kidOf(tc, 'txBody') && sync(id, [r, col], tc)))
          return true
        }
      })
    }
    for (const n of nodes) {
      if (!isNode(n)) continue
      if (!tops) {
        visit(n)
        continue
      }
      // the top-level elements of the shape tree named by `tops`
      walkOoxml(n, (c) => {
        if (local(c.q) !== 'spTree') return
        for (const top of kidsOf(c)) {
          const id = idOfEl(top)
          if (id !== undefined && tops.has(id)) visit({ q: 'x', a: '', self: false, c: [top] })
        }
        return true
      })
    }
    this.syncing = undefined
  }

  async save(): Promise<Blob> {
    // What a save adds (the comment parts, the slides' links to them) and drops (what deleted shapes leave) is done in
    // a copy of the package: the presentation goes on as it was, and what it saves later is what a copy that never
    // saved does.
    const pkg = this.pkg.fork()
    if (this.keepDeleted) writeDeleted(pkg, this.deleted, this.comments.gone)
    else {
      for (const { path } of this.meta.slides) {
        if (!this.pkg.has(path)) continue
        const idle = [...(await idleLinks(this.pkg, path)), ...(await lostRels(this.pkg, path))]
        if (idle.length) await pkg.removeRels(path, idle)
      }
      if (await dropDeleted(pkg, this.meta.slides.map((s) => s.path), this.deleted)) await dropThumbnail(pkg)
      if (pkg.has(DELETED_PART)) pkg.setPart(DELETED_PART, null)
    }
    if (this.comments.dirty || (!this.keepDeleted && this.comments.gone.length)) await writePptxComments(pkg, this.mainPath, this.comments, this.meta.slides, this.keepDeleted)
    return pkg.save(PPTX_MIME)
  }
}

function clrMapOf(root: XEl, inherited: Record<string, string>): Record<string, string> {
  const ovr = path(root, 'clrMapOvr', 'overrideClrMapping')
  return ovr ? { ...ovr.a } : inherited
}

type Xform = (b: Box) => Box

/** the boxes on the slide of all shapes and groups of `tree`, by their ids; `placeOf`: that of what is no frame and no group */
function cornersOf(tree: XEl | undefined, placeOf: (el: XEl, xf: Xform) => Box | undefined): Map<number, Box> {
  const out = new Map<number, Box>()
  const visit = (tree: XEl | undefined, xf: Xform) => {
    for (const c of tree?.c ?? []) {
      const id = Number(kid(c.c[0], 'cNvPr')?.a.id)
      const own = c.n === 'graphicFrame' ? kid(c, 'xfrm') : c.n === 'grpSp' ? path(c, 'grpSpPr', 'xfrm') : undefined
      const raw = readXfrm(own)
      const box = raw ? xf(raw) : /^(sp|pic|cxnSp)$/.test(c.n) ? placeOf(c, xf) : undefined
      if (box && !Number.isNaN(id) && !out.has(id)) out.set(id, box)
      if (c.n === 'grpSp') visit(c, insideOf(own, xf) ?? xf)
    }
  }
  visit(tree, identity)
  return out
}

/** `xf` for what stands in a group whose transform is `x` (none: it says no frame) */
function insideOf(x: XEl | undefined, xf: Xform): Xform | undefined {
  const [ext, chOff, chExt] = [kid(x, 'ext'), kid(x, 'chOff'), kid(x, 'chExt')]
  if (!kid(x, 'off') || !ext) return undefined
  const sx = chExt && num(chExt.a.cx) ? num(ext.a.cx, 0)! / num(chExt.a.cx, 1)! : 1
  const sy = chExt && num(chExt.a.cy) ? num(ext.a.cy, 0)! / num(chExt.a.cy, 1)! : 1
  const frame = readXfrm(x)!
  const ch = { x: emuToPx(num(chOff?.a.x, 0)), y: emuToPx(num(chOff?.a.y, 0)), sx, sy }
  return (b) => xf(throughGroup(b, frame, ch))
}
const identity: Xform = (b) => b

/** a fill that does not turn with its shape */
const isStill = (fill: XEl) => fill.a.rotWithShape === '0' || fill.a.rotWithShape === 'false'

/** the fill of the group an element is in, for an element with this box */
type GroupFill = (box?: Box) => Fill

function readXfrm(x: XEl | undefined): Box | undefined {
  if (!x) return undefined
  const off = kid(x, 'off')
  const ext = kid(x, 'ext')
  if (!off && !ext) return undefined
  const b: Box = {
    x: emuToPx(num(off?.a.x, 0)),
    y: emuToPx(num(off?.a.y, 0)),
    w: emuToPx(num(ext?.a.cx, 0)),
    h: emuToPx(num(ext?.a.cy, 0)),
  }
  const rot = num(x.a.rot)
  if (rot) b.rot = rot / 60000
  if (x.a.flipH === '1' || x.a.flipH === 'true') b.flipH = true
  if (x.a.flipV === '1' || x.a.flipV === 'true') b.flipV = true
  return b
}

const SHOW_JUMPS = new Map<string, ShowJump>([
  ['nextslide', 'next'],
  ['previousslide', 'previous'],
  ['firstslide', 'first'],
  ['lastslide', 'last'],
  ['lastslideviewed', 'lastviewed'],
  ['endshow', 'end'],
])

/** what tells a run's properties from another's: the editor joins only runs that have the same (`rp`) */
/** the first DrawingML run properties below `e` (those of the math's own runs say nothing of size or font) */
function drawingRPr(e: XEl): XEl | undefined {
  if (e.n === 'rPr' && (e.a.sz || e.a.lang)) return e
  for (const c of e.c) {
    const found = drawingRPr(c)
    if (found) return found
  }
  return undefined
}

function sigOfProps(rPr: XEl | undefined): { rp?: string } {
  return rPr && (rPr.c.length || Object.keys(rPr.a).length) ? { rp: hexOf(hash128(JSON.stringify([rPr.a, rPr.c])), 16) } : {}
}

/** of the elements of a line, those of which one takes the place of another: its fill, its dash, its joins */
const lineKind = (n: string) => (FILLS.has(n) ? 'fill' : /Dash$/.test(n) ? 'dash' : /^(round|bevel|miter)$/.test(n) ? 'join' : n)

const isJoin = (x: XEl) => x.n === 'round' || x.n === 'bevel' || x.n === 'miter'

/** an `ST_PositivePercentage`, in hundred-thousandths or with a `%`, as a fraction */
const share = (v: string | undefined, not: number) => {
  const n = v === undefined ? NaN : parseFloat(v) / (v.endsWith('%') ? 100 : 100000)
  return Number.isFinite(n) && n >= 0 ? n : not
}

/** as many dashes and gaps as a custom dash is read for */
const MAX_DASHES = 64
/** as many colors as a gradient is read for */
const MAX_STOPS = 400

/**
 * The dashes a line `ln` of width `w` says (`a:prstDash`, or `a:custDash` with lengths as shares of the width), as
 * px: undefined where it says none, '' for a solid line
 */
function dashOf(ln: XEl | undefined, w: number): string | undefined {
  const custom = kid(ln, 'custDash')
  const preset = kid(ln, 'prstDash')?.a.val
  const lengths = custom
    ? kids(custom, 'ds').slice(0, MAX_DASHES).flatMap((d) => [share(d.a.d, 0), share(d.a.sp, 0)])
    : preset !== undefined
      ? (DASH[preset]?.split(' ').map(Number) ?? [])
      : undefined
  return lengths?.map((n) => +(Math.min(n, 1000) * w).toFixed(2)).join(' ')
}

/** a shape's line: what each of its chain says of it, the shape's own over what it inherits */
function lineOf(chain: XEl[]): XEl | undefined {
  let out: XEl | undefined
  for (const sp of chain) {
    const ln = path(sp, 'spPr', 'ln')
    if (!ln) continue
    out = out ? { ...ln, a: { ...out.a, ...ln.a }, c: [...ln.c, ...out.c.filter((x) => !ln.c.some((y) => lineKind(y.n) === lineKind(x.n)))] } : ln
  }
  return out
}

/** the color `t` of the way from `a` to `b` */
function between([a, b, t]: [XEl, XEl, number], cc: ColorCtx): string | undefined {
  const from = drawingColor(a, cc)
  const to = t ? drawingColor(b, cc) : undefined
  if (!from || !to || from.length !== 7 || to.length !== 7) return from
  const x = hexToRgb(from)
  return rgbToHex(hexToRgb(to).map((c, i) => x[i] + (c - x[i]) * t) as [number, number, number])
}

/** what the reading of shapes asks of the presentation they are in: a document's drawings have none */
type Deck = Pick<PptxPresentation, 'meta' | 'genMap' | 'defaults'>

/** a diagram's drawing as elements of a document: with its theme's colors and fonts */
export function diagramElements(drawing: DiagramDrawing, theme: Theme, colors?: DiagramColors): SlideEl[] {
  return documentRenderer(new Map(), theme).diagram(drawing, colors)
}

/** a renderer of what a document draws: with the document's theme, and the relationships of the part it is in */
function documentRenderer(rels: Rels, theme: Theme, defaults?: XEl): SlideRenderer {
  const deck: Deck = { meta: { w: 0, h: 0, count: 0, firstNumber: 1, slides: [] }, genMap: () => undefined, defaults }
  const clrMap = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }
  const none: Part = { path: '', root: { n: 'x', a: {}, c: [], t: '' }, rels, spTree: undefined, byIdx: new Map(), byType: new Map() }
  return new SlideRenderer(deck, none, undefined, undefined, theme, clrMap, 0, new Map(), new Date())
}

/**
 * Reads the shapes, connectors, groups and pictures on a sheet (`xdr:sp`, `cxnSp`, `grpSp`, `pic`) as the elements a slide
 * has, each in the space its own `a:off` and `a:ext` are of. The charts in its groups are placeholders in `charts`, which
 * fills as they are met: the caller reads them.
 */
export function sheetElements(rels: Rels, theme: Theme) {
  const r = documentRenderer(rels, theme, SHEET_TEXT)
  r.sheet = true
  return {
    charts: r.charts,
    read(node: XEl): SlideEl[] {
      const out: SlideEl[] = []
      r.read({ n: 'x', a: {}, c: [node], t: '' }, identity, out)
      return out
    },
  }
}

/** the text a shape of a Word document holds (`wps:txbx`), with the shape and what its `wps:bodyPr` says */
export interface HeldText {
  content: XEl
  shape: SlideEl & { t: 'shape' }
  body: XEl | undefined
  /** the color the shape's style gives its text */
  color?: string
}

/**
 * A drawing of a Word document (`wps:wsp`, `pic:pic`, `wpg:wgp` or `wpc:wpc`) as the elements a slide has: both formats
 * are read by one reader and drawn by one rule. `place` puts the drawing's own frame where the document has it.
 */
export function wordElements(node: XEl, rels: Rels, theme: Theme, place: (b: Box) => Box) {
  const r = documentRenderer(rels, theme)
  const els: SlideEl[] = []
  r.read({ n: 'x', a: {}, c: [node], t: '' }, place, els)
  // the charts and diagrams in a group or a canvas: their frames hold a placeholder until the caller has read them
  return { els, texts: r.held, charts: r.charts, diagrams: r.diagrams }
}

/** what a `bodyPr` says of where text stands: the insets (px), the anchor and the direction */
export function bodyPlace(a: Record<string, string>): { ins: [number, number, number, number]; anchor: 't' | 'ctr' | 'b'; vert?: string } {
  return {
    ins: [emuToPx(num(a.lIns, 91440)), emuToPx(num(a.tIns, 45720)), emuToPx(num(a.rIns, 91440)), emuToPx(num(a.bIns, 45720))],
    anchor: a.anchor === 'ctr' ? 'ctr' : a.anchor === 'b' ? 'b' : 't',
    ...(a.vert && a.vert !== 'horz' ? { vert: a.vert } : {}),
  }
}

/** groups with effects one inside another that are drawn */
const MAX_EFFECT_GROUPS = 8

class SlideRenderer {
  /** the text of the slide's title placeholder, once walked */
  title: string | undefined
  /** chart frames walked: their placeholders and their chart parts, read after the walk */
  readonly charts: { el: SlideEl & { t: 'placeholder' }; target: string }[] = []
  /** SmartArt frames, as `charts`: their data parts, the part each is on, and its own size (px) */
  readonly diagrams: { el: SlideEl & { t: 'placeholder' }; data: string; colors?: string; part: Part; id?: number; w: number; h: number }[] = []
  /** the frames of the slide's own groups, by id (see `SlideModel.groups`) */
  readonly groups: Record<number, Box> = {}
  /** the ids of the slide's own graphic frames */
  readonly frames: number[] = []
  /** the texts of a Word document's shapes, met in the walk (see `wordElements`) */
  readonly held: HeldText[] = []
  /** what is read is on a sheet (see `sheetElements`): drawn at sizes other than read at, so a custom outline keeps what it is worked out from */
  sheet = false
  constructor(
    private pres: Deck,
    private slide: Part,
    readonly layout: Layout | undefined,
    readonly master: Master | undefined,
    readonly theme: Theme,
    readonly clrMap: Record<string, string>,
    private index: number,
    private tableStyles: Map<string, XEl>,
    /** the date automatic date fields show */
    private now: Date,
  ) {}

  /** what `tree`, of the part this renderer was made for, shows */
  read(tree: XEl, xf: Xform, out: SlideEl[]): void {
    // (a sheet's shapes are read as of a part that is not the slide's own: none is selected or typed in as a slide's is)
    this.walk(this.sheet ? { ...this.slide } : this.slide, tree, xf, out, false)
  }

  private cc(phClr?: string): ColorCtx {
    return { theme: this.theme, clrMap: this.clrMap, phClr }
  }

  private font(typeface: string | undefined): string | undefined {
    if (!typeface) return undefined
    if (typeface.startsWith('+mj')) return cssFont(this.theme.major)
    if (typeface.startsWith('+mn')) return cssFont(this.theme.minor)
    return cssFont(typeface)
  }

  // ---- fills & lines --------------------------------------------------------

  /** `grp`: what `a:grpFill` stands for; `box`: the shape's, as it is turned and flipped */
  fill(parent: XEl | undefined, rels: Rels, phClr?: string, grp?: GroupFill, box?: Box): Fill | undefined {
    if (!parent) return undefined
    for (const c of parent.c) {
      switch (c.n) {
        case 'noFill':
          return { t: 'none' }
        case 'grpFill':
          return grp?.(box) ?? { t: 'none' }
        case 'solidFill': {
          const col = colorOf(c, this.cc(phClr))
          return col ? { t: 'solid', c: col } : undefined
        }
        case 'gradFill': {
          const grad = this.gradient(c, phClr, box)
          if (!grad) return undefined
          return grad.stops.length === 1 ? { t: 'solid', c: grad.stops[0].c } : { t: 'grad', grad }
        }
        case 'blipFill': {
          const id = embedOf(kid(c, 'blip'))
          const rel = id ? rels.get(id) : undefined
          if (!rel || rel.external) return undefined
          const fx = this.effects(kid(c, 'blip'), phClr)
          const picture = { t: 'img' as const, target: rel.target, ...(fx ? { fx } : {}), ...(isStill(c) ? { still: true } : {}) }
          const tile = kid(c, 'tile')
          if (!tile) {
            const at = stretched(kid(c, 'srcRect')?.a, kid(kid(c, 'stretch'), 'fillRect')?.a)
            return { ...picture, tile: false, ...(at ? { at } : {}) }
          }
          const flip = tile.a.flip === 'x' || tile.a.flip === 'y' || tile.a.flip === 'xy' ? tile.a.flip : undefined
          const tiling: Tiling = { tx: emuToPx(num(tile.a.tx, 0)), ty: emuToPx(num(tile.a.ty, 0)), sx: num(tile.a.sx, 100000)! / 100000, sy: num(tile.a.sy, 100000)! / 100000, ...(flip ? { flip } : {}), ...(tile.a.algn ? { algn: tile.a.algn } : {}) }
          return { ...picture, tile: true, tiling }
        }
        case 'pattFill': {
          const col = colorOf(kid(c, 'fgClr'), this.cc(phClr))
          // (a pattern with no background color of its own has a white one, as PowerPoint draws it)
          const bg = colorOf(kid(c, 'bgClr'), this.cc(phClr)) ?? '#ffffff'
          return col ? { t: 'solid', c: col, patt: { prst: c.a.prst || 'pct5', bg } } : undefined
        }
      }
    }
    return undefined
  }

  /** a gradient as the file has it, in the space of the shape at `box`: one that does not turn with it is turned back */
  private gradient(c: XEl, phClr?: string, box?: Box): Gradient | undefined {
    const stops = kids(kid(c, 'gsLst'), 'gs')
      .flatMap((g) => ((col) => (col ? [{ at: clamp(share(g.a.pos, 0), 0, 1), c: col }] : []))(colorOf(g, this.cc(phClr))))
      .sort((a, b) => a.at - b.at)
      .slice(0, MAX_STOPS)
    if (!stops.length) return undefined
    const still = isStill(c) ? box : undefined
    const round = kid(c, 'path')
    if (round) {
      /** the insets of a rectangle, which may reach outside the box; a side the file does not say is the box's */
      const insets = (rect: XEl | undefined): [number, number, number, number] => {
        let [l, t, r, b] = (['l', 't', 'r', 'b'] as const).map((k) => clamp(num(rect?.a[k], 0)! / 100000, -10, 10))
        for (let k = Math.round((still?.rot ?? 0) / 90) & 3; k > 0; k--) [l, t, r, b] = [t, r, b, l]
        if (still?.flipH) [l, r] = [r, l]
        if (still?.flipV) [t, b] = [b, t]
        return [l, t, r, b]
      }
      const kind = round.a.path === 'rect' || round.a.path === 'shape' ? round.a.path : 'circle'
      const tile = insets(kid(c, 'tileRect'))
      return { stops, path: { kind, to: insets(kid(round, 'fillToRect')), ...(tile.some(Boolean) ? { tile } : {}) } }
    }
    let ang = num(kid(c, 'lin')?.a.ang, 0)! / 60000
    ang -= still?.rot ?? 0
    if (still?.flipH) ang = 180 - ang
    if (still?.flipV) ang = -ang
    return { stops, ang: +(((ang % 360) + 360) % 360).toFixed(4) }
  }

  /** the fill of the theme's lists that a style names */
  private themeStyle(ref: XEl | undefined): XEl | undefined {
    const idx = num(ref?.a.idx, 0)!
    return idx >= 1001 ? this.theme.bgFillStyles[idx - 1001] : this.theme.fillStyles[idx - 1]
  }

  /**
   * The properties of the last shape of `chain`, a gradient in them whole: its colors, its direction and whether it turns
   * with the shape are each those of the next gradient under it (of the shapes it inherits from, then the theme's `style`)
   * where it does not say them, whatever other fill is between, as PowerPoint, Word and Excel have it
   */
  private wholeFill(chain: XEl[], style: XEl | undefined): XEl | undefined {
    const fillOf = (e: XEl) => kid(e, 'spPr')?.c.find((c) => FILLS.has(c.n))
    const last = chain[chain.length - 1]
    const spPr = kid(last, 'spPr')
    const own = fillOf(last)
    if (own?.n !== 'gradFill') return spPr
    const grad = [...chain.slice(0, -1).reverse().map(fillOf), style].reduce<XEl>((g, under) => {
      if (under?.n !== 'gradFill') return g
      const lin = kid(g, 'lin')
      const way = under.c.find((c) => c.n === 'lin' || c.n === 'path')
      const stops = kid(kid(g, 'gsLst'), 'gs') ? kid(g, 'gsLst') : kid(under, 'gsLst')
      const to = kid(g, 'path') ?? (lin && way?.n === 'lin' ? { ...lin, a: { ...way.a, ...lin.a } } : (lin ?? way))
      // (the rectangle of a round one's outer circle comes with its way)
      const tile = kid(g, 'tileRect') ?? (kid(g, 'path') || lin ? undefined : kid(under, 'tileRect'))
      return { ...g, a: { ...under.a, ...g.a }, c: [stops, to, tile].filter((c) => !!c) }
    }, own)
    return { ...spPr!, c: spPr!.c.map((c) => (c === own ? grad : c)) }
  }

  /** a fill of the theme's lists: the ids it names are the theme part's own */
  private themeFill(ref: XEl | undefined, box?: Box): Fill | undefined {
    if (!ref || !num(ref.a.idx, 0)) return undefined
    const phClr = colorOf(ref, this.cc())
    const style = this.themeStyle(ref)
    if (!style) return phClr ? { t: 'solid', c: phClr } : undefined
    return this.fill({ n: 'x', a: {}, c: [style], t: '' }, this.master?.themeRels ?? new Map(), phClr, undefined, box) ?? (phClr ? { t: 'solid', c: phClr } : undefined)
  }

  /**
   * The effects of a shape or a picture: its own list (the last of the placeholder chain that has one; an empty one means
   * none), else the theme's effect style its style names
   */
  private effectList(chain: XEl[], effectRef: XEl | undefined): { list?: XEl; phClr?: string } {
    let list: XEl | undefined
    for (let i = chain.length - 1; i >= 0 && !list; i--) list = path(chain[i], 'spPr', 'effectLst')
    let phClr: string | undefined
    if (!list && effectRef) {
      const idx = num(effectRef.a.idx, 0)!
      const style = idx > 0 ? this.theme.effectStyles?.[idx - 1] : undefined
      list = kid(style, 'effectLst')
      phClr = colorOf(effectRef, this.cc())
    }
    return { list, phClr }
  }

  /** glow, soft edges and inner shadow (a reflection is not drawn). The lengths are the file's: each up to 200 px */
  private outlineEffects(chain: XEl[], effectRef: XEl | undefined, box: Box): Effects | undefined {
    const { list, phClr } = this.effectList(chain, effectRef)
    if (!list) return undefined
    const length = (v: string | undefined) => emuToPx(clamp(num(v, 0)!, 0, 1905000))
    const out: Effects = {}
    const glow = kid(list, 'glow')
    const gc = glow && colorOf(glow, this.cc(phClr))
    const r = length(glow?.a.rad)
    if (gc && r > 0) out.glow = { c: gc, r }
    // (no wider than what is left of the outline: edges that meet in the middle leave a faint blot, not nothing)
    const soft = Math.min(length(kid(list, 'softEdge')?.a.rad), Math.min(box.w, box.h) / 2)
    if (soft > 0) out.soft = soft
    const inner = kid(list, 'innerShdw')
    const ic = inner && colorOf(inner, this.cc(phClr))
    if (ic) {
      const dist = length(inner!.a.dist)
      const dir = ((num(inner!.a.dir, 0)! / 60000) * Math.PI) / 180
      // (drawn before the turn; it has no `rotWithShape`: it is mirrored and turned with its shape always)
      out.inner = { c: ic, blur: length(inner!.a.blurRad), dx: +((box.flipH ? -1 : 1) * dist * Math.cos(dir)).toFixed(3), dy: +((box.flipV ? -1 : 1) * dist * Math.sin(dir)).toFixed(3) }
    }
    return Object.keys(out).length ? out : undefined
  }

  /**
   * The outer shadow a list of effects says for a shape, a picture, a group or a table at `box`. One of the presets of
   * PowerPoint 97 (`prstShdw`) is a plain one with the color, the distance and the direction it says: what most of them
   * are; those that are double or slanted too are drawn so.
   */
  private shadow({ list, phClr }: { list?: XEl; phClr?: string }, box: Pick<Box, 'rot' | 'flipH' | 'flipV'> = {}): Shadow | undefined {
    const sh = kid(list, 'outerShdw') ?? kid(list, 'prstShdw')
    if (!sh) return undefined
    const c = colorOf(sh, this.cc(phClr))
    if (!c) return undefined
    const dist = emuToPx(num(sh.a.dist, 0))
    // Drawn in the shape's own space, before its turn. A shadow that turns with the shape is mirrored with it too, all of
    // it: where it falls, its slant and the point it is scaled about. One that does not is turned back by the turn.
    const rot = box.rot ?? 0
    const turns = sh.a.rotWithShape === undefined || sh.a.rotWithShape === '1' || sh.a.rotWithShape === 'true'
    const [mx, my] = [turns && box.flipH ? -1 : 1, turns && box.flipV ? -1 : 1]
    const dir = ((num(sh.a.dir, 0)! / 60000 - (turns ? 0 : rot)) * Math.PI) / 180
    const sx = num(sh.a.sx, 100000)! / 100000
    const sy = num(sh.a.sy, 100000)! / 100000
    // (a slant of a quarter turn would be a line without end)
    const [kx, ky] = [sh.a.kx, sh.a.ky].map((v) => clamp(num(v, 0)! / 60000, -89, 89) * mx * my)
    const other: Record<string, string> = { ...(mx < 0 ? { l: 'r', r: 'l' } : {}), ...(my < 0 ? { t: 'b', b: 't' } : {}) }
    const said = sh.a.algn || 'b'
    const algn = said === 'ctr' ? said : said.replace(/[lrtb]/g, (side) => other[side] ?? side)
    return {
      c,
      blur: Math.max(0, emuToPx(num(sh.a.blurRad, 0))),
      dx: +(mx * dist * Math.cos(dir)).toFixed(3),
      dy: +(my * dist * Math.sin(dir)).toFixed(3),
      ...(sx !== 1 ? { sx } : {}),
      ...(sy !== 1 ? { sy } : {}),
      ...(kx ? { kx } : {}),
      ...(ky ? { ky } : {}),
      ...(!turns && rot && (sx !== 1 || sy !== 1 || kx || ky) ? { still: true as const } : {}),
      ...(algn !== 'b' ? { algn } : {}),
    }
  }

  /** the slide a link goes to: one named by its relationship, or the first, last, next or previous */
  private jumpOf(action: string | undefined, rel: { target: string; external?: boolean } | undefined): number | undefined {
    const slides = this.pres.meta.slides
    // (a slide of the package named by its relationship, also without PowerPoint's action, as converters write it)
    if (action?.startsWith('ppaction://hlinksldjump') || (rel && !rel.external && !action)) {
      if (!rel || rel.external) return undefined
      const i = slides.findIndex((s) => s.path === rel.target)
      return i >= 0 ? i : undefined
    }
    const show = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/.exec(action ?? '')?.[1]
    if (!show || !slides.length) return undefined
    if (show === 'firstslide') return 0
    if (show === 'lastslide') return slides.length - 1
    if (show === 'nextslide') return this.index + 1 < slides.length ? this.index + 1 : undefined
    if (show === 'previousslide') return this.index > 0 ? this.index - 1 : undefined
    return undefined
  }

  /** what an `a:hlinkClick`, of a run or of a shape, does; undefined: nothing a show does (a sound, a macro, a file) */
  private actionOf(click: XEl | undefined, rels: Rels): ClickAction | undefined {
    if (!click) return undefined
    const id = click.a['r:id']
    const rel = id ? rels.get(id) : undefined
    // an address outside the package; a slide of this one is a jump, not an address
    const href = rel?.external ? rel.target : undefined
    const jump = this.jumpOf(click.a.action, rel)
    const name = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/.exec(click.a.action ?? '')?.[1]
    const show = name ? SHOW_JUMPS.get(name) : undefined
    if (href === undefined && jump === undefined && !show) return undefined
    return { ...(href !== undefined ? { href } : {}), ...(jump !== undefined ? { jump } : {}), ...(show ? { show } : {}) }
  }

  /** a fill as the one color a line can have: a pattern's colors mixed, a gradient's first stop */
  private lineColor(fill: Fill | undefined): string | undefined {
    if (fill?.t === 'solid') return fill.patt ? patternMix(fill.c, fill.patt.bg, fill.patt.prst) : fill.c
    return fill?.t === 'grad' ? fill.grad.stops[0].c : undefined
  }

  /** `box`: the shape's, for a gradient that does not turn with it */
  private stroke(ln: XEl | undefined, lnRef: XEl | undefined, grp?: GroupFill, box?: Box): Stroke | undefined {
    const refIdx = num(lnRef?.a.idx, 0)!
    const refLn = refIdx ? this.theme.lineStyles[refIdx - 1] : undefined
    const refColor = lnRef ? colorOf(lnRef, this.cc()) : undefined
    if (ln && kid(ln, 'noFill')) return undefined
    let paint = this.fill(ln, new Map(), refColor, grp, box)
    let color = this.lineColor(paint)
    // the group's fill as the line's: with none there, no line (not the style's)
    if (!color && kid(ln, 'grpFill')) return undefined
    if (!color && refIdx) {
      paint = this.fill(refLn, new Map(), refColor, undefined, box)
      color = (paint?.t !== 'grad' && refColor) || this.lineColor(paint)
    }
    if (!color) return undefined
    const wEmu = num(ln?.a.w) ?? num(refLn?.a.w) ?? 9525
    const s: Stroke = { c: color, ...(paint?.t === 'grad' ? { grad: paint.grad } : {}), w: Math.max(0.5, emuToPx(wEmu)) }
    const cmpd = ln?.a.cmpd ?? refLn?.a.cmpd
    if (isCompound(cmpd)) s.cmpd = cmpd
    if ((ln?.a.algn ?? refLn?.a.algn) === 'in') s.algn = 'in'
    const dash = dashOf(ln, s.w) ?? dashOf(refLn, s.w)
    if (dash) s.dash = dash
    const cap = ln?.a.cap ?? refLn?.a.cap
    if (cap === 'rnd' || cap === 'sq') s.cap = cap === 'rnd' ? 'round' : 'square'
    const join = ln?.c.find(isJoin) ?? refLn?.c.find(isJoin)
    if (join?.n === 'bevel') s.join = 'bevel'
    else if (join?.n === 'miter') {
      s.join = 'miter'
      // (800 % is what PowerPoint writes; under 1 no corner is pointed)
      s.miter = clamp(share(join.a.lim, 8), 1, 100)
    }
    const headEnd = kid(ln, 'headEnd') ?? kid(refLn, 'headEnd')
    const tailEnd = kid(ln, 'tailEnd') ?? kid(refLn, 'tailEnd')
    const size = (v: string | undefined): EndSize | undefined => (v === 'sm' || v === 'lg' ? v : undefined)
    const head = headEnd?.a.type
    const tail = tailEnd?.a.type
    if (head && head !== 'none') {
      s.head = head
      if (size(headEnd!.a.w)) s.headW = size(headEnd!.a.w)
      if (size(headEnd!.a.len)) s.headLen = size(headEnd!.a.len)
    }
    if (tail && tail !== 'none') {
      s.tail = tail
      if (size(tailEnd!.a.w)) s.tailW = size(tailEnd!.a.w)
      if (size(tailEnd!.a.len)) s.tailLen = size(tailEnd!.a.len)
    }
    return s
  }

  lineColored(top: number): boolean {
    const el = this.shapeOf(top)
    if (!el) return false
    const { chain } = this.inheritChain(el, this.slide)
    const ln = lineOf(chain)
    // (a solid or gradient color; a pattern's or the group's is not counted, as operations have not counted it)
    if (!ln || kid(ln, 'noFill') || !this.boxOf(chain, ['spPr', 'xfrm'], identity)) return false
    const cc = this.cc(colorOf(path(el, 'style', 'lnRef'), this.cc()))
    return !!(colorOf(kid(ln, 'solidFill'), cc) ?? colorOf(path(ln, 'gradFill', 'gsLst', 'gs'), cc))
  }

  /** where the element `id` of the slide stands, what it takes from its layout and master included */
  placeOf(id: number): Box | undefined {
    const el = this.shapeOf(id)
    return el && this.boxOf(this.inheritChain(el, this.slide).chain, ['spPr', 'xfrm'], identity)
  }

  /** where the layout or master has the placeholder `id` of the slide, wherever it stands itself */
  heldAt(id: number): Box | undefined {
    const el = this.shapeOf(id)
    return el && this.boxOf(this.inheritChain(el, this.slide).chain.filter((x) => x !== el), ['spPr', 'xfrm'], identity)
  }

  /** `cornersOf` the slide: of a placeholder where its layout puts it */
  corners(): Map<number, Box> {
    return cornersOf(this.slide.spTree, (el, xf) => this.boxOf(this.inheritChain(el, this.slide).chain, ['spPr', 'xfrm'], xf))
  }

  /** the shape of the slide with the id `id`, one of a group too */
  private shapeOf(id: number): XEl | undefined {
    const find = (tree: XEl | undefined): XEl | undefined => {
      for (const c of tree?.c ?? []) {
        if (Number(kid(c.c[0], 'cNvPr')?.a.id) === id) return c
        const held = c.n === 'grpSp' ? find(c) : undefined
        if (held) return held
      }
      return undefined
    }
    return find(this.slide.spTree)
  }

  background(): Fill | undefined {
    for (const part of [this.slide, this.layout, this.master]) {
      if (!part) continue
      const bg = path(part.root, 'cSld', 'bg')
      if (!bg) continue
      const bgPr = kid(bg, 'bgPr')
      if (bgPr) {
        const f = this.fill(bgPr, part.rels)
        if (f) return f
      }
      const ref = kid(bg, 'bgRef')
      if (ref) return this.themeFill(ref)
    }
    return { t: 'solid', c: own(this.theme.colors, this.clrMap.bg1 ?? 'lt1') ?? '#ffffff' }
  }

  // ---- text styles -----------------------------------------------------------

  private readRun(rPr: XEl | undefined, out: RunProps = {}): RunProps {
    if (!rPr) return out
    const a = rPr.a
    if (a.sz) out.sz = Number(a.sz) / 100
    if (a.b !== undefined) out.b = a.b === '1' || a.b === 'true'
    if (a.i !== undefined) out.i = a.i === '1' || a.i === 'true'
    if (a.u !== undefined) out.u = a.u
    if (a.strike !== undefined) {
      out.strike = a.strike !== 'noStrike'
      out.dstrike = a.strike === 'dblStrike'
    }
    if (a.baseline !== undefined) out.baseline = Number(a.baseline) / 1000
    if (a.cap !== undefined) out.cap = a.cap
    if (a.lang !== undefined) out.lang = a.lang
    // (hundredths of a point, within what the schema allows)
    const spc = num(a.spc)
    if (spc !== undefined) out.spc = clamp(spc, -400000, 400000) / 100
    const sym = kid(rPr, 'sym')?.a.typeface
    if (sym !== undefined) out.sym = sym
    /** the color of a line or of characters, and their gradient, whose first color it then is */
    const inks = (e: XEl | undefined): { c?: string; grad?: Gradient } => {
      const c = colorOf(kid(e, 'solidFill'), this.cc())
      const grad = c === undefined ? kid(e, 'gradFill') : undefined
      const over = grad && this.gradient(grad)
      return over ? { c: over.stops[0].c, ...(over.stops.length > 1 ? { grad: over } : {}) } : { c }
    }
    // the fill of the characters: one said here takes the place of the whole of an inherited one
    const fill = kid(rPr, 'solidFill')
    const grad = kid(rPr, 'gradFill')
    if (fill) {
      const c = colorOf(fill, this.cc())
      if (c) (out.color = c), (out.grad = out.hollow = undefined)
    } else if (grad) {
      const { c, grad: over } = inks(rPr)
      if (c) (out.color = c), (out.grad = over), (out.hollow = undefined)
    } else if (kid(rPr, 'noFill')) (out.hollow = true), (out.grad = undefined)
    const ln = kid(rPr, 'ln')
    if (ln) {
      const own = inks(ln)
      const { c, grad } = own.c ? own : { c: out.line?.c, grad: out.line?.grad }
      const w = num(ln.a.w) !== undefined ? emuToPx(clamp(num(ln.a.w)!, HAIRLINE, MAX_LINE)) : (out.line?.w ?? emuToPx(9525))
      out.line = kid(ln, 'noFill') || !c ? undefined : { w, c, ...(grad ? { grad } : {}) }
    }
    if (kid(rPr, 'uFillTx')) out.uFill = undefined
    const uFill = inks(kid(rPr, 'uFill')).c
    if (uFill) out.uFill = uFill
    if (kid(rPr, 'uLnTx')) out.uLn = undefined
    const uLn = inks(kid(rPr, 'uLn')).c
    if (uLn) out.uLn = uLn
    const hl = colorOf(kid(rPr, 'highlight'), this.cc())
    if (hl) out.hl = hl
    const latin = kid(rPr, 'latin')?.a.typeface ?? kid(rPr, 'ea')?.a.typeface
    const f = this.font(latin)
    if (f) (out.font = f), (out.face = latin)
    return out
  }

  private readLvl(pPr: XEl | undefined, base: LvlProps): LvlProps {
    const out: LvlProps = { ...base, r: { ...base.r } }
    if (!pPr) return out
    const a = pPr.a
    if (a.algn) out.algn = ALGN[a.algn] ?? 'left'
    if (a.rtl !== undefined) out.rtl = a.rtl === '1' || a.rtl === 'true'
    if (a.marL !== undefined) out.marL = emuToPx(Number(a.marL))
    if (a.marR !== undefined) out.marR = emuToPx(Number(a.marR))
    if (a.indent !== undefined) out.indent = emuToPx(Number(a.indent))
    const every = num(a.defTabSz)
    if (every !== undefined) out.tabDef = emuToPx(clamp(every, 0, MAX_COORD))
    for (const c of pPr.c) {
      switch (c.n) {
        case 'lnSpc': {
          const pct = num(kid(c, 'spcPct')?.a.val)
          const pts = num(kid(c, 'spcPts')?.a.val)
          if (pct !== undefined) (out.lnPct = pct / 100000), (out.lnPts = undefined)
          else if (pts !== undefined) (out.lnPts = pts / 100), (out.lnPct = undefined)
          break
        }
        case 'spcBef':
        case 'spcAft': {
          const pct = num(kid(c, 'spcPct')?.a.val)
          const pts = num(kid(c, 'spcPts')?.a.val)
          const v = pct !== undefined ? { pct: pct / 100000 } : { pts: (pts ?? 0) / 100 }
          if (c.n === 'spcBef') out.bef = v
          else out.aft = v
          break
        }
        case 'buNone':
          out.bu = { kind: 'none' }
          break
        case 'buChar':
          out.bu = { kind: 'char', char: c.a.char ?? '•' }
          break
        case 'buBlip':
          out.bu = { kind: 'blip', blip: kid(c, 'blip') }
          break
        case 'buAutoNum':
          out.bu = { kind: 'auto', autoType: c.a.type ?? 'arabicPeriod', startAt: num(c.a.startAt, 1) }
          break
        case 'buClrTx':
          out.buClr = undefined
          break
        case 'buClr':
          out.buClr = colorOf(c, this.cc())
          break
        case 'buFontTx':
          out.buFont = undefined
          break
        case 'buFont':
          out.buFont = c.a.typeface
          break
        case 'buSzTx':
          out.buSz = {}
          break
        case 'buSzPct':
          out.buSz = { pct: clamp(num(c.a.val, 100000)!, 25000, 400000) / 100000 }
          break
        case 'buSzPts':
          out.buSz = { pts: clamp(num(c.a.val, 1800)!, 100, 400000) / 100 }
          break
        // (the stops of the nearest that lists any: they are not added to those it inherits)
        case 'tabLst':
          out.tabs = kids(c, 'tab')
            .slice(0, MAX_TABS)
            .map((t): SlideTabStop => ({ pos: emuToPx(clamp(num(t.a.pos, 0)!, -MAX_COORD, MAX_COORD)), a: TAB_ALGN[t.a.algn] ?? 'left' }))
            .sort((x, y) => x.pos - y.pos)
          break
        case 'defRPr':
          this.readRun(c, out.r)
          break
      }
    }
    return out
  }

  /**
   * The part a picture bullet shows: its relationship is of the part that says `buBlip`, which the levels of text are
   * gathered from (the slide or its diagram, the layout, the master). A linked picture is not fetched.
   */
  private bulletPicture(blip: XEl | undefined, part: Part | undefined): string | undefined {
    if (!blip) return undefined
    const owner = [part ?? this.slide, this.layout, this.master].find((p) => p && bulletBlips(p.root).has(blip))
    const rel = owner?.rels.get(embedOf(blip) ?? '')
    return rel && !rel.external ? rel.target : undefined
  }

  private levels(sources: (XEl | RunProps | undefined)[]): Levels {
    const out: Levels = []
    for (let l = 1; l <= 9; l++) {
      let cur: LvlProps = { r: {} }
      for (const src of sources) {
        if (!src) continue
        if (!('c' in src)) {
          cur = { ...cur, r: { ...cur.r, ...src } }
          continue
        }
        cur = this.readLvl(kid(src, 'defPPr'), cur)
        cur = this.readLvl(kid(src, `lvl${l}pPr`), cur)
      }
      out.push(cur)
    }
    return out
  }

  private textBody(
    txBody: XEl | undefined, chain: XEl[], ph: { type: string } | undefined,
    /** what a shape's style or a table's says of its text: over what is inherited, under what the text says itself */
    look?: RunProps, part?: Part, sid?: number, cell?: [number, number],
  ): TextBody | undefined {
    if (!txBody) return undefined
    const paras = kids(txBody, 'p')
    const empty = !paras.some((p) => readItems(p).some((c) => c.n !== 'br'))
    // (an empty cell is as high as a line of its size, in a table that is not edited too)
    if (empty && sid === undefined && !cell) return undefined
    const gm = sid !== undefined ? this.pres.genMap(this.slide.path, sid, cell) : undefined
    const m = this.master
    let base: XEl | undefined
    if (ph) {
      const t = masterType(ph.type)
      base = t === 'title' ? m?.title : t === 'body' ? m?.body : m?.other
    }
    // (a table's text takes nothing from the presentation's defaults: what the master does not say is PowerPoint's own)
    const sources: (XEl | RunProps | undefined)[] = ph ? [base] : cell ? [CELL_TEXT, m?.other] : [m?.other, this.pres.defaults]
    sources.push(look)
    for (const sp of chain) sources.push(path(sp, 'txBody', 'lstStyle'))
    const lv = this.levels(sources)

    // body properties: inherit along the chain
    const bodyAttrs: Record<string, string> = {}
    let autofit: XEl | undefined
    let fitKind: TextBody['autofit']
    for (const sp of chain) {
      const bp = path(sp, 'txBody', 'bodyPr')
      if (!bp) continue
      Object.assign(bodyAttrs, bp.a)
      const na = kid(bp, 'normAutofit')
      if (na) autofit = na
      // the last of the chain that says how text fits decides
      if (na) fitKind = 'norm'
      else if (kid(bp, 'spAutoFit')) fitKind = 'shape'
      else if (kid(bp, 'noAutofit')) fitKind = undefined
    }
    const fontScale = autofit ? num(autofit.a.fontScale, 100000)! / 100000 : 1
    const lnReduce = autofit ? num(autofit.a.lnSpcReduction, 0)! / 100000 : 0
    const { ins, anchor, ...place } = bodyPlace(bodyAttrs)
    const vert = flowOf(place.vert) && place.vert
    const count = listCounter()
    const rels = part?.rels ?? this.slide.rels
    const out: TPara[] = paras.map((p, pi) => {
      const pPr = kid(p, 'pPr')
      const lvl = Math.min(8, num(pPr?.a.lvl, 0)!)
      const L = this.readLvl(pPr, lv[lvl])
      const runs: TRun[] = []
      let j = 0
      // the look the bullet follows: that of the first text, or of a line break before it, not of a run without any
      // characters. (A link's is the text's, not the color and the line it has as a link)
      let lead: RunProps | undefined
      for (const c of readItems(p)) {
        const src: [number, number] | undefined = gm ? gm[pi]?.runs[j++] : [pi, j++]
        if (c.n === 'r' || c.n === 'fld') {
          const rp = this.readRun(kid(c, 'rPr'), { ...L.r })
          const text = c.n === 'fld' && c.a.type === 'slidenum' ? String(this.pres.meta.firstNumber + this.index) : shownText(c, this.now)
          const click = path(c, 'rPr', 'hlinkClick')
          const { href, jump, show } = this.actionOf(click, rels) ?? {}
          // (a link, to an address or a slide, looks like one)
          const link = !!(click?.a['r:id'] && rels.get(click.a['r:id'])) || jump !== undefined || !!show
          // (a link may say to keep the text's color: `hlinkClr val="tx"`, in any of its extensions)
          const asText = kids(kid(click, 'extLst'), 'ext').some((e) => kid(e, 'hlinkClr')?.a.val === 'tx')
          if (text || c.n === 'fld') lead ??= { ...rp }
          // (a link's own look is what its run says: an inherited gradient or lack of fill does not take its color)
          if (link && !asText && !this.readRun(kid(c, 'rPr')).color) rp.grad = rp.hollow = undefined
          runs.push({
            text,
            sz: (rp.sz ?? 18) * fontScale,
            ...looks(rp),
            // (a link, to an address or a slide, is underlined in the theme's link color unless its run says otherwise; a
            // jump to the next or previous slide has no relationship)
            u: (rp.u !== undefined && rp.u !== 'none') || link,
            // (a link's color is over what is inherited, a style's included: only the run's own color is over it)
            color: link && !asText ? (this.readRun(kid(c, 'rPr')).color ?? this.theme.colors.hlink) : rp.color,
            href, src, ...sigOfProps(kid(c, 'rPr')),
            ...(jump !== undefined ? { jump } : {}),
            ...(show ? { show } : {}),
            ...(c.n === 'fld' ? { fld: true } : {}),
          })
        } else if (c.n === 'br') {
          const rp = this.readRun(kid(c, 'rPr'), { ...L.r })
          lead ??= rp
          runs.push({ text: '', br: true, sz: (rp.sz ?? 18) * fontScale, src, ...sigOfProps(kid(c, 'rPr')) })
        } else {
          // an equation is one thing in the text, as a field is: it looks as the first run of its math says
          const rp = this.readRun(drawingRPr(c), { ...L.r })
          lead ??= rp
          const math = ommlMathml(c)
          runs.push({ text: itemText(c, this.now), sz: (rp.sz ?? 18) * fontScale, ...looks(rp), color: rp.color, src, fld: true, ...(math ? { math } : {}) })
        }
      }
      const endR = this.readRun(kid(p, 'endParaRPr'), { ...L.r })
      const firstSz = runs[0]?.sz ?? (endR.sz ?? 18) * fontScale
      const hasText = runs.some((r) => r.text)
      const auto = L.bu?.kind === 'auto' ? { type: L.bu.autoType ?? 'arabicPeriod', startAt: L.bu.startAt ?? 1 } : undefined
      const numbered = count({ lvl, auto, plain: !L.bu || L.bu.kind === 'none', text: hasText })
      let marker: TPara['bullet']
      if (L.bu && L.bu.kind !== 'none') {
        // (with no text yet: as the text typed there will look)
        const first = lead ?? endR
        // (a size in points is not made smaller with the text that shrinks to fit)
        const size = L.buSz?.pts !== undefined ? { sz: L.buSz.pts, pts: true as const } : { sz: (first.sz ?? 18) * (L.buSz?.pct ?? 1) * fontScale }
        const look = { ...size, color: L.buClr ?? first.color, ...markLook(first, numbered !== undefined) }
        const char = L.bu.char ?? '•'
        const img = L.bu.kind === 'blip' ? this.bulletPicture(L.bu.blip, part) : undefined
        // (a number is in the text's font, whatever `buFont` says)
        marker = numbered !== undefined ? { text: numbered, ...look, font: first.font } : img ? { text: char, ...look, img } : { text: isSymbolFont(L.buFont) ? symbolShown(symbolTyped(char, L.buFont!), L.buFont!) : char, ...look, font: L.buFont ? this.font(L.buFont) : first.font }
      }
      const spc = (v: LvlProps['bef']) => (!v ? 0 : v.pts !== undefined ? (v.pts * 4) / 3 : (v.pct ?? 0) * firstSz * 1.2 * (4 / 3))
      return {
        // (`l` and `r` are sides; a right-to-left paragraph that says none is at the right)
        algn: L.algn ?? (L.rtl ? 'right' : 'left'),
        ...(sid !== undefined && pPr?.a.algn ? { algnOwn: true as const } : {}),
        ...(L.rtl ? { rtl: true } : {}),
        marL: L.marL ?? 0,
        ...(L.marR ? { marR: L.marR } : {}),
        indent: L.indent ?? 0,
        lnPct: L.lnPct !== undefined ? L.lnPct * (1 - lnReduce) : lnReduce ? 1 - lnReduce : undefined,
        lnPx: L.lnPts !== undefined ? (L.lnPts * 4) / 3 : undefined,
        spcBef: spc(L.bef),
        spcAft: spc(L.aft),
        ...(L.bef?.pct ? { befPct: true as const } : {}),
        ...(L.aft?.pct ? { aftPct: true as const } : {}),
        // (a paragraph with no text shows none; the editor shows it as soon as text is typed)
        ...(hasText ? { bullet: marker } : { bullet: undefined, ...(marker ? { emptyBullet: marker } : {}) }),
        ...(auto ? { auto } : {}),
        lvl: lvl || undefined,
        buKind: L.bu?.kind === 'char' || L.bu?.kind === 'blip' ? 'bullet' : L.bu?.kind === 'auto' ? 'number' : undefined,
        runs,
        endSz: (endR.sz ?? 18) * fontScale,
        ...(sid !== undefined ? { plain: runLook(L.r, fontScale), end: runLook(endR, fontScale) } : {}),
        ...(L.tabs?.length ? { tabs: L.tabs } : {}),
        ...(L.tabDef !== undefined && L.tabDef !== 96 ? { tabDef: L.tabDef } : {}),
        k: gm ? gm[pi]?.k : pi,
      }
    })
    const numCol = Math.min(16, Math.max(1, Math.floor(num(bodyAttrs.numCol, 1)!)))
    const rot = (num(bodyAttrs.rot, 0)! / 60000) % 360
    return {
      anchor, ins, wrap: bodyAttrs.wrap !== 'none', vert, paras: out, empty: empty || undefined,
      ...(empty && ph ? { ph: ph.type === 'title' || ph.type === 'ctrTitle' ? 'title' as const : ph.type === 'subTitle' ? 'subtitle' as const : 'text' as const } : {}),
      ...(bodyAttrs.anchorCtr === '1' || bodyAttrs.anchorCtr === 'true' ? { anchorCtr: true } : {}),
      // (a cell's text does not say it)
      ...(!cell && /^(1|true)$/.test(bodyAttrs.spcFirstLastPara ?? '') ? { edgeSpace: true } : {}),
      ...(rot ? { rot } : {}),
      ...(bodyAttrs.upright === '1' || bodyAttrs.upright === 'true' ? { upright: true } : {}),
      ...(numCol > 1 ? { cols: { n: numCol, spc: Math.max(0, emuToPx(num(bodyAttrs.spcCol, 0))) } } : {}),
      ...(fitKind ? { autofit: fitKind } : {}),
      ...(bodyAttrs.vertOverflow === 'clip' || bodyAttrs.vertOverflow === 'ellipsis' ? { over: bodyAttrs.vertOverflow } : {}),
      ...(fontScale !== 1 ? { fontScale } : {}),
      ...(lnReduce ? { lnReduce } : {}),
    }
  }

  // ---- shape tree ----------------------------------------------------------------

  private inheritChain(el: XEl, part: Part): { chain: XEl[]; ph?: { type: string; idx?: string } } {
    const ph = phOf(el)
    if (!ph) return { chain: [el] }
    const chain: XEl[] = []
    const t = masterType(ph.type)
    if (part === this.slide) {
      // (one the layout has no place for takes its look from the master alone)
      const lph = this.layout && ph.idx !== NO_PLACE ? (ph.idx !== undefined ? this.layout.byIdx.get(ph.idx) : undefined) ?? this.layout.byType.get(ph.type) : undefined
      const lt = lph ? phOf(lph)?.type ?? t : t
      const mph = this.master?.byType.get(masterType(lt)) ?? this.master?.byType.get(t)
      if (mph) chain.push(mph)
      if (lph) chain.push(lph)
    } else if (part === this.layout) {
      const mph = this.master?.byType.get(t)
      if (mph) chain.push(mph)
    }
    chain.push(el)
    return { chain, ph }
  }

  walk(part: Part, tree: XEl | undefined, xf: Xform, out: SlideEl[], skipPh: boolean, top?: number, inAction = false, grp?: GroupFill): void {
    if (!tree) return
    for (const c of tree.c) {
      if (skipPh && (c.n === 'sp' || c.n === 'pic') && phOf(c)) continue
      // a hidden object (of a group: with all it holds) is in no view and no export; the file keeps it
      // (a Word document's shape and group say it on a child of their own)
      const hidden = (kid(c, 'cNvPr') ?? kid(c.c[0], 'cNvPr'))?.a.hidden
      if (hidden === '1' || hidden === 'true') continue
      const idAttr = kid(c.c[0], 'cNvPr')?.a.id
      const myTop = top ?? (part === this.slide && idAttr ? Number(idAttr) : undefined)
      const start = out.length
      let action: ClickAction | undefined
      try {
        action = this.actionOf(kid(kid(c.c[0], 'cNvPr'), 'hlinkClick'), part.rels)
        switch (c.n) {
          case 'sp':
          case 'cxnSp':
          case 'wsp':
            this.shape(c, part, xf, out, inAction || !!action, grp)
            break
          case 'pic':
            this.pic(c, part, xf, out, grp)
            break
          case 'grpSp':
          case 'wgp':
          case 'wpc':
            this.group(c, part, xf, out, skipPh, myTop, inAction || !!action, grp)
            break
          case 'graphicFrame':
            if (part === this.slide && top === undefined && myTop !== undefined) this.frames.push(myTop)
            this.frame(c, part, xf, out)
            if (myTop !== undefined && top !== undefined) for (const e of out.slice(start)) e.framed = true
            break
        }
      } catch {
        // a single malformed shape must not break the slide
      }
      if (myTop !== undefined) for (let k = start; k < out.length; k++) out[k].top = myTop
      this.describe(c, out, start)
      // (of a group: what it holds does it too, unless it has its own, set in the walk inside)
      if (action) for (let k = start; k < out.length; k++) out[k].action ??= action
    }
  }

  /**
   * The alternative text of `el`, on what it drew from `start`: of a group, on the first element that has none of its
   * own (a group is no element here); of a shape, only where it is filled with a picture, which is what it then is.
   */
  private describe(el: XEl, out: SlideEl[], start: number) {
    const descr = (kid(el, 'cNvPr') ?? kid(el.c[0], 'cNvPr'))?.a.descr
    if (!descr) return
    const group = el.n === 'grpSp' || el.n === 'wgp' || el.n === 'wpc'
    const at = out.slice(start).find((e) => !e.alt && (group || e.t !== 'shape' || e.fill?.t === 'img'))
    if (at) at.alt = descr
  }

  private boxOf(chain: XEl[], xfrmPath: string[], xf: Xform): Box | undefined {
    for (let i = chain.length - 1; i >= 0; i--) {
      const b = readXfrm(path(chain[i], ...xfrmPath))
      if (b) return xf(b)
    }
    return undefined
  }

  /** the outline of a shape or picture: the last of its chain that says one */
  private geometry(chain: XEl[], box: Box): { geom: string; adj?: Record<string, number>; path?: string; paths?: GeomPath[]; def?: GeomDef } {
    for (let i = chain.length - 1; i >= 0; i--) {
      const pg = path(chain[i], 'spPr', 'prstGeom')
      if (pg) {
        return { geom: pg.a.prst ?? 'rect', adj: adjValues(kid(pg, 'avLst')) }
      }
      const cg = path(chain[i], 'spPr', 'custGeom')
      if (cg) {
        const def = geomDef(cg)
        const paths = customPaths(def, box)
        const plain = paths?.length === 1 && !paths[0].fill && paths[0].stroke === undefined
        return { geom: 'custom', def, ...(paths ? { path: paths.map((p) => p.d).join(' '), ...(plain ? {} : { paths }) } : {}) }
      }
    }
    return { geom: 'rect' }
  }

  private shape(el: XEl, part: Part, xf: Xform, out: SlideEl[], clicked: boolean, grp?: GroupFill) {
    const { chain, ph } = this.inheritChain(el, part)
    const box = this.boxOf(chain, ['spPr', 'xfrm'], xf)
    if (!box) return
    const style = kid(el, 'style')
    let fill: Fill | undefined
    // *Slide background fill*: the background of the slide shown, also on a shape of its layout or master
    if (el.a.useBgFill === '1' || el.a.useBgFill === 'true') {
      const bg = this.background()
      if (bg) fill = { ...bg, under: true }
    }
    // inherited placeholder fills resolve media against the current part (image fills on layouts are rare)
    const fillRef = kid(chain.reduce<XEl | undefined>((s, e) => kid(e, 'style') ?? s, undefined), 'fillRef')
    for (let i = chain.length - 1; i >= 0 && !fill; i--) fill = this.fill(this.wholeFill(chain.slice(0, i + 1), this.themeStyle(fillRef)), part.rels, colorOf(fillRef, this.cc()), grp, box)
    if (!fill && style) fill = this.themeFill(kid(style, 'fillRef'), box)
    const ln = lineOf(chain)
    const stroke = this.stroke(ln, kid(style, 'lnRef'), grp, box)
    let { geom, adj, path: pathD, paths, def } = this.geometry(chain, box)
    if (el.n === 'cxnSp' && geom === 'rect') geom = 'line'
    const idAttr = path(el, 'nvSpPr', 'cNvPr')?.a.id
    // (a shape of an mc:Fallback stands in for what is not read here: its text is not typed in)
    const sid = part === this.slide && el.n === 'sp' && idAttr && !el.a['#fb'] ? Number(idAttr) : undefined
    const fontRef = kid(style, 'fontRef')
    const face = fontRef?.a.idx === 'major' ? this.theme.major : fontRef?.a.idx === 'minor' ? this.theme.minor : undefined
    // a diagram's colors part says the color of its text over what the quick style's reference does
    const tinted = part.diagram && labelColor(part.diagram.drawing, part.diagram.colors, el.a.modelId)
    const color = tinted ? between(tinted, this.cc()) : colorOf(fontRef, this.cc())
    const look: RunProps | undefined = fontRef || tinted ? { ...some('color', color), ...some('font', this.font(face)) } : undefined
    // (PowerPoint writes an empty placeholder for a picture, a chart, a table or a film without a text: it is as empty as one with)
    const body = kid(el, 'txBody') ?? (ph && sid !== undefined ? NO_TEXT : undefined)
    const text = el.n === 'sp' ? this.textBody(body, chain, ph, look, part, sid) : undefined
    // the slide's own title placeholder names the slide (outline, slide list)
    if (text && part === this.slide && this.title === undefined && (ph?.type === 'title' || ph?.type === 'ctrTitle')) {
      const t = plainTitle(text.paras.map((p) => p.runs.map((r) => r.br ? ' ' : r.text).join('')))
      if (t) this.title = t
    }
    // (a shape that draws nothing is kept where a click on it, or on its group, does something: the hot spot of a menu)
    // (the text of a Word document's shape is its document's, not this model's: it is laid over the shape)
    const held = el.n === 'wsp' ? path(el, 'txbx', 'txbxContent') : undefined
    const unseen = (!fill || fill.t === 'none') && !stroke && !text
    if (unseen && !clicked && !held) return
    const shadow = this.shadow(this.effectList(chain, kid(style, 'effectRef')), box)
    const effects = this.outlineEffects(chain, kid(style, 'effectRef'), box)
    // a shape of a diagram's drawing says where its text stands (`txXfrm`, turned as it is): a box of its own for it
    const at = part.diagram && text ? readXfrm(kid(el, 'txXfrm')) : undefined
    // (the angle of `txXfrm` is from the shape's own: a shape a quarter turn round has its text upright by one back)
    const turn = at && ((at.rot ?? 0) + (readXfrm(path(el, 'spPr', 'xfrm'))?.rot ?? 0)) % 360
    const title = part === this.slide && (ph?.type === 'title' || ph?.type === 'ctrTitle')
    const shape: SlideEl = { t: 'shape', box, geom, adj, ...(title ? { isTitle: true as const } : {}), ...(def && this.sheet ? { frame: def } : (text || held) && def?.rect ? { frame: { av: def.av, gd: def.gd, rect: def.rect, cxn: [], paths: [] } } : {}), fill, stroke, text: at ? undefined : text, path: pathD, ...(paths ? { paths } : {}), sid, ...(shadow ? { shadow } : {}), ...(effects ? { effects } : {}), ...(unseen ? { unseen } : {}) }
    out.push(shape)
    if (held) this.held.push({ content: held, shape, body: kid(el, 'bodyPr'), ...(color ? { color } : {}) })
    if (at) out.push({ t: 'shape', box: xf({ ...at, rot: turn || undefined }), geom: 'rect', text })
  }

  private pic(el: XEl, part: Part, xf: Xform, out: SlideEl[], grp?: GroupFill) {
    const { chain } = this.inheritChain(el, part)
    const box = this.boxOf(chain, ['spPr', 'xfrm'], xf)
    if (!box) return
    const bf = kid(el, 'blipFill')
    const id = embedOf(kid(bf, 'blip'))
    const rel = id ? part.rels.get(id) : undefined
    const link = !rel ? part.rels.get(kid(bf, 'blip')?.a['r:link'] ?? '') : undefined
    if (link?.external) return void out.push(linkedFrame(box, link.target, path(el, 'nvPicPr', 'cNvPr')?.a.descr))
    const crop = frameCrop(kid(bf, 'srcRect')?.a, kid(kid(bf, 'stretch'), 'fillRect')?.a)
    const video = !!kid(nvPr(el), 'videoFile') || !!kid(nvPr(el), 'audioFile')
    const fx = this.effects(kid(bf, 'blip'))
    const { geom, adj, path: pathD, paths } = this.geometry(chain, box)
    out.push({
      t: 'pic',
      box,
      target: rel && !rel.external ? rel.target : undefined,
      crop,
      stroke: this.stroke(lineOf(chain), path(el, 'style', 'lnRef'), grp, box),
      geom,
      ...(adj ? { adj } : {}),
      ...(pathD ? { path: pathD } : {}),
      ...(paths ? { paths } : {}),
      ...(fx ? { fx } : {}),
      video,
      ...((sh) => (sh ? { shadow: sh } : {}))(this.shadow(this.effectList(chain, path(el, 'style', 'effectRef')), box)),
      ...((effects) => (effects ? { effects } : {}))(this.outlineEffects(chain, path(el, 'style', 'effectRef'), box)),
    })
  }

  /** the effects of a picture's `a:blip`: transparency and recoloring */
  private effects(blip: XEl | undefined, phClr?: string): PicFx | undefined {
    const fx: PicFx = {}
    const part = (v: string | undefined, def: number, min = 0) => Math.max(min, Math.min(1, fraction(v) ?? def))
    for (const c of blip?.c ?? []) {
      if (c.n === 'alphaModFix') {
        const alpha = part(c.a.amt, 1)
        if (alpha < 1) fx.alpha = alpha
      } else if (c.n === 'grayscl') fx.gray = true
      else if (c.n === 'biLevel') fx.biLevel = part(c.a.thresh, 0.5)
      else if (c.n === 'lum') {
        const bright = part(c.a.bright, 0, -1)
        const contrast = part(c.a.contrast, 0, -1)
        if (bright || contrast) fx.lum = { bright, contrast }
      } else if (c.n === 'duotone') {
        const [a, b] = c.c.filter((x) => COLOR_TAGS.has(x.n)).map((x) => drawingColor(x, this.cc(phClr)))
        if (a && b) fx.duotone = [a, b]
      } else if (c.n === 'clrChange') {
        const [from, to] = ['clrFrom', 'clrTo'].map((n) => colorOf(kid(c, n), this.cc()))
        if (from && to) fx.change = { from, to }
      }
    }
    return Object.keys(fx).length ? fx : undefined
  }

  /** how many groups with effects were read: what tells one from the next */
  private effectGroups = 0

  private group(el: XEl, part: Part, xf: Xform, out: SlideEl[], skipPh: boolean, top: number | undefined, inAction: boolean, outer?: GroupFill) {
    // what `a:grpFill` means inside: the group's own fill, which may itself be that of the group around it
    const fills = kid(el, 'grpSpPr')
    const grp: GroupFill = (box) => this.fill(fills, part.rels, undefined, outer, box) ?? { t: 'none' }
    const x = path(el, 'grpSpPr', 'xfrm')
    const start = out.length
    const local = insideOf(x, xf)
    if (!local) {
      this.walk(part, el, xf, out, skipPh, top, inAction, grp)
      return this.groupEffects(el, part, undefined, out, start)
    }
    const frame = readXfrm(x)!
    // a group of the slide itself (not one inside another): the frame the editor moves and sizes
    const id = Number(kid(el.c[0], 'cNvPr')?.a.id)
    if (part === this.slide && top !== undefined && id === top) this.groups[top] = xf(frame)
    this.walk(part, el, local, out, skipPh, top, inAction, grp)
    this.groupEffects(el, part, xf(frame), out, start)
  }

  /** the group's own effects, on all it drew from `start`; `box`: where the group stands */
  private groupEffects(el: XEl, part: Part, box: Box | undefined, out: SlideEl[], start: number) {
    const list = path(el, 'grpSpPr', 'effectLst')
    if (!list || out.length === start) return
    // (read as a shape's own list is)
    const chain = [styleEl('grpSp', [styleEl('spPr', [list])])]
    const shadow = this.shadow(this.effectList(chain, undefined), box)
    const { glow, soft } = this.outlineEffects(chain, undefined, box ?? boundsOf(out.slice(start))) ?? {}
    const effects: Effects | undefined = glow || soft ? { ...(glow ? { glow } : {}), ...(soft ? { soft } : {}) } : undefined
    if (!shadow && !effects) return
    if (soft) for (let k = start; k < out.length; k++) unshadow(out[k])
    const fx: GroupFx = { key: `${part.path}#${this.effectGroups++}`, ...(shadow ? { shadow, ...(box?.rot ? { rot: box.rot } : {}) } : {}), ...(effects ? { effects } : {}) }
    // (each level is a filter of all inside it: a file may nest hundreds)
    for (let k = start; k < out.length; k++) if ((out[k].grpFx?.length ?? 0) < MAX_EFFECT_GROUPS) out[k].grpFx = [fx, ...(out[k].grpFx ?? [])]
  }

  private frame(el: XEl, part: Part, xf: Xform, out: SlideEl[]) {
    const raw = readXfrm(kid(el, 'xfrm'))
    if (!raw) return
    const box = xf(raw)
    const gd = path(el, 'graphic', 'graphicData')
    if (!gd) return
    const tbl = kid(gd, 'tbl')
    if (tbl) {
      const id = path(el, 'nvGraphicFramePr', 'cNvPr')?.a.id
      return void out.push(this.table(tbl, box, part, part === this.slide && id ? Number(id) : undefined))
    }
    const ole = kid(gd, 'oleObj')
    const olePic = kid(ole, 'pic')
    if (olePic) {
      const id = embedOf(path(olePic, 'blipFill', 'blip'))
      const rel = id ? part.rels.get(id) : undefined
      return void out.push({ t: 'pic', box, target: rel?.target })
    }
    // no picture of its own: the one its shape of the legacy drawing shows
    const shown = ole?.a.spid ? part.vml?.get(ole.a.spid) : undefined
    if (shown) return void out.push({ t: 'pic', box, target: shown })
    const uri = gd.a.uri ?? ''
    const label = uri.includes('chart') ? 'Chart' : uri.includes('diagram') ? 'SmartArt' : uri.includes('ole') ? 'Embedded object' : 'Object'
    const ph: SlideEl & { t: 'placeholder' } = { t: 'placeholder', box, label }
    out.push(ph)
    const chart = uri.includes('chart') ? part.rels.get(kid(gd, 'chart')?.a['r:id'] ?? '') : undefined
    if (chart && !chart.external) this.charts.push({ el: ph, target: chart.target })
    const data = uri.includes('diagram') ? part.rels.get(kid(gd, 'relIds')?.a['r:dm'] ?? '') : undefined
    const colors = data && part.rels.get(kid(gd, 'relIds')?.a['r:cs'] ?? '')
    const id = path(el, 'nvGraphicFramePr', 'cNvPr')?.a.id
    if (data && !data.external) this.diagrams.push({ el: ph, data: data.target, ...(colors && !colors.external ? { colors: colors.target } : {}), part, ...(id ? { id: Number(id) } : {}), w: raw.w, h: raw.h })
  }

  /** the shapes of a diagram's saved drawing, where the drawing has them: none of them is edited */
  diagram(drawing: DiagramDrawing, colors?: DiagramColors): SlideEl[] {
    const out: SlideEl[] = []
    const part: Part = { path: drawing.path, root: drawing.tree, rels: drawing.rels, spTree: drawing.tree, byIdx: new Map(), byType: new Map(), diagram: { drawing, colors } }
    this.walk(part, drawing.tree, identity, out, false)
    return out
  }

  private table(tbl: XEl, frame: Box, part: Part, sid?: number): SlideEl {
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => emuToPx(num(g.a.w, 0)))
    // (PowerPoint lays a table out from its columns, whatever its frame says)
    const w = cols.reduce((a, b) => a + b, 0) || frame.w
    const tblPr = kid(tbl, 'tblPr')
    const flag = (k: string) => tblPr?.a[k] === '1' || tblPr?.a[k] === 'true'
    const styleId = kid(tblPr, 'tableStyleId')?.t.trim()
    // (a style the file names and does not define is one of PowerPoint's own: the two with no style are known by id,
    // any other is drawn as the default one; a table that names none has the grid)
    const ts = styleId ? (this.tableStyles.get(styleId) ?? plainTableStyle(styleId) ?? DEFAULT_TABLE_STYLE) : plainTableStyle(NO_STYLE_TABLE_GRID)
    const trs = kids(tbl, 'tr')
    const nRows = trs.length
    const nCols = cols.length
    const tableFill = this.fill(tblPr, part.rels)
    const shadow = this.shadow({ list: kid(tblPr, 'effectLst') }, frame)
    // a right-to-left table is the mirror image: its first column at the right, each cell's left there too
    const rtl = flag('rtl')

    const merged = (v: string | undefined) => v === '1' || v === 'true'
    const tcs = trs.map((tr) => kids(tr, 'tc').map((tc) => ({ tc, colSpan: num(tc.a.gridSpan, 1)!, rowSpan: num(tc.a.rowSpan, 1)!, hidden: merged(tc.a.hMerge) || merged(tc.a.vMerge) })))
    const spans = spansOf(tcs)

    // the parts of the style that are on, by name: one the style does not have leaves its row or column to the bands
    const styled = new Map<string, StylePart & { el: XEl }>()
    // (the rank is the part's place in the order Office gives them, whatever else a cell is in: an edge is settled
    // between two cells by it)
    TABLE_PARTS.forEach(([n, ...flags], rank) => {
      const el = flags.every(flag) ? kid(ts, n) : undefined
      if (el) styled.set(n, { el, name: n, rank, sides: new Map((kid(kid(el, 'tcStyle'), 'tcBdr')?.c ?? []).map((s) => [s.n, this.stroke(kid(s, 'ln'), kid(s, 'lnRef'))])) })
    })
    /** the parts a cell belongs to: a merged one to the last row or column when it reaches it */
    const partsOf = (ri: number, ci: number) => {
      const [rows, cols] = spans[ri][ci]
      // (a row or column the style has no part for has no corner cells either, though the style may have some)
      const [first, last] = [ri === 0 && styled.has('firstRow'), ri + rows === nRows && styled.has('lastRow')]
      const [start, end] = [ci === 0 && styled.has('firstCol'), ci + cols === nCols && styled.has('lastCol')]
      const [bodyRi, bodyCi] = [ri - (styled.has('firstRow') ? 1 : 0), ci - (styled.has('firstCol') ? 1 : 0)]
      const names = [
        'wholeTbl', bodyRi >= 0 && `band${(bodyRi % 2) + 1}H`, bodyCi >= 0 && `band${(bodyCi % 2) + 1}V`, end && 'lastCol', start && 'firstCol', last && 'lastRow', first && 'firstRow',
        // the corner cells, over the row and the column they are in
        last && end && 'seCell', last && start && 'swCell', first && end && 'neCell', first && start && 'nwCell',
      ]
      return names.flatMap((n) => (n && styled.get(n)) || [])
    }
    const parts = tcs.map((row, ri) => row.map((_, ci) => partsOf(ri, ci)))

    // the lines of all cells at once: an edge has one, whichever of its two cells names it
    const edges = tableEdges(
      tcs.map((row, ri) =>
        row.map(({ tc }, ci) => {
          const own: Record<string, Stroke | undefined> = {}
          for (const [tag, side] of [['lnL', 'left'], ['lnR', 'right'], ['lnT', 'top'], ['lnB', 'bottom']]) {
            const el = kid(kid(tc, 'tcPr'), tag)
            // (one that says no paint, a width alone, leaves it to the table style)
            if (el?.c.some((c) => c.n.endsWith('Fill'))) own[side] = this.stroke(el, undefined)
          }
          return { parts: parts[ri][ci], own }
        }),
      ),
      spans,
    )

    const rows = trs.map((tr, ri) => {
      const cells: TCell[] = tcs[ri].map(({ tc, colSpan, rowSpan, hidden }, ci) => {
        const tcPr = kid(tc, 'tcPr')
        let fill: Fill | undefined
        // what the table style says of the cell's text
        const look: RunProps = {}
        const bord: Record<string, Stroke | undefined> = dict({})
        for (const { el: sp } of parts[ri][ci]) {
          const tcStyle = kid(sp, 'tcStyle')
          const f = this.fill(kid(tcStyle, 'fill'), part.rels) ?? this.themeFill(kid(tcStyle, 'fillRef'))
          if (f) fill = f
          for (const d of ['tl2br', 'tr2bl']) {
            const line = kid(kid(tcStyle, 'tcBdr'), d)
            if (line) bord[d] = this.stroke(kid(line, 'ln'), kid(line, 'lnRef'))
          }
          const tx = kid(sp, 'tcTxStyle')
          if (tx) {
            if (tx.a.b === 'on' || tx.a.b === 'off') look.b = tx.a.b === 'on'
            if (tx.a.i === 'on' || tx.a.i === 'off') look.i = tx.a.i === 'on'
            const ref = kid(tx, 'fontRef')
            const c = colorOf(tx, this.cc()) ?? colorOf(ref, this.cc())
            if (c) look.color = c
            // a font of the theme, or one by its name
            const face = ref ? (ref.a.idx === 'major' ? '+mj-lt' : ref.a.idx === 'minor' ? '+mn-lt' : undefined) : kid(kid(tx, 'font'), 'latin')?.a.typeface
            const f = this.font(face)
            if (f) (look.font = f), (look.face = face)
          }
        }
        const own = this.fill(tcPr, part.rels)
        if (own) fill = own
        const textEl = kid(tc, 'txBody')
        // an empty cell has a body too: it is edited in the slide's own table, and makes its row as high as a line
        let text = this.textBody(textEl, textEl ? [tc] : [], undefined, look, part, sid, [ri, ci])
        if (!text && !hidden) text = this.textBody(NO_TEXT, [tc], undefined, look, part, sid, [ri, ci])
        if (text) {
          const [l, r] = [emuToPx(num(tcPr?.a.marL, 91440)), emuToPx(num(tcPr?.a.marR, 91440))]
          text.ins = [rtl ? r : l, emuToPx(num(tcPr?.a.marT, 45720)), rtl ? l : r, emuToPx(num(tcPr?.a.marB, 45720))]
          text.anchor = tcPr?.a.anchor === 'ctr' ? 'ctr' : tcPr?.a.anchor === 'b' ? 'b' : 't'
          // (the cell alone says it: what its text body says is not asked)
          text.vert = flowOf(tcPr?.a.vert) && tcPr!.a.vert
          delete text.upright
        } else text = undefined
        const diagonal = (tag: string, side: string) => (kid(tcPr, tag) ? this.stroke(kid(tcPr, tag), undefined) : bord[side])
        // (of a right-to-left table the cells are mirrored, their lines too)
        const [falls, rises] = rtl ? (['bltr', 'tlbr'] as const) : (['tlbr', 'bltr'] as const)
        const down = diagonal('lnTlToBr', 'tl2br')
        const up = diagonal('lnBlToTr', 'tr2bl')
        const { left: start, right: end, top, bottom, pieces } = edges[ri][ci]
        const sides = { left: rtl ? 'br' : 'bl', right: rtl ? 'bl' : 'br', top: 'bt', bottom: 'bb' } as const
        return {
          text,
          fill: fill ?? tableFill,
          ...(down ? { [falls]: down } : {}),
          ...(up ? { [rises]: up } : {}),
          bl: rtl ? end : start,
          br: rtl ? start : end,
          bt: top,
          bb: bottom,
          ...(pieces.length && !hidden ? { pieces: pieces.map((p) => ({ ...p, side: sides[p.side] })) } : {}),
          colSpan,
          rowSpan,
          hidden,
        }
      })
      return { h: emuToPx(num(tr.a.h, 0)), cells }
    })
    return { t: 'table', box: { ...frame, w }, ...(w !== frame.w ? { frameW: frame.w } : {}), cols, rows, sid, ...(rtl ? { rtl } : {}), ...(shadow ? { shadow } : {}) }
  }
}

/** `v` under `key`, or nothing at all: what is not said does not hide what is inherited */
const some = <K extends string>(key: K, v: string | undefined) => (v ? ({ [key]: v } as Record<K, string>) : {})

/** the parts of a table style, each over those before it, with what switches them on */
const TABLE_PARTS = [
  ['wholeTbl'], ['band1H', 'bandRow'], ['band2H', 'bandRow'], ['band1V', 'bandCol'], ['band2V', 'bandCol'], ['lastCol', 'lastCol'], ['firstCol', 'firstCol'], ['lastRow', 'lastRow'], ['firstRow', 'firstRow'],
  ['seCell', 'lastRow', 'lastCol'], ['swCell', 'lastRow', 'firstCol'], ['neCell', 'firstRow', 'lastCol'], ['nwCell', 'firstRow', 'firstCol'],
]

const NO_STYLE_NO_GRID = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
const NO_STYLE_TABLE_GRID = '{5940675A-B579-460E-94D1-54222C63F5DA}'

/** an element of a table style as `tableStyles.xml` writes it */
const styleEl = (n: string, c: XEl[] = [], a: Record<string, string> = {}): XEl => ({ n, a, c, t: '' })
const themeColor = (val: string, tint?: string) => styleEl('schemeClr', tint ? [styleEl('tint', [], { val: tint })] : [], { val })
const styleLine = (val: string, w: string) => styleEl('ln', [styleEl('solidFill', [themeColor(val)])], { w })

/** text that nothing is said of: in the theme's minor font and its dark color */
const plainText = (sz: string) => styleEl('defaultTextStyle', [styleEl('defPPr', [styleEl('defRPr', [styleEl('solidFill', [themeColor('tx1')]), styleEl('latin', [], { typeface: '+mn-lt' })], { sz })])])
/** how Excel sets the text of a shape that says nothing of it: 11 pt */
const SHEET_TEXT = plainText('1100')
/** how PowerPoint sets the text of a table that neither its style nor the master says anything of: 18 pt */
const CELL_TEXT = plainText('1800')

/** PowerPoint's "No Style, No Grid" and "No Style, Table Grid", as a `tableStyles.xml` would define them */
function plainTableStyle(id: string): XEl | undefined {
  if (id === NO_STYLE_NO_GRID) return styleEl('tblStyle')
  if (id !== NO_STYLE_TABLE_GRID) return undefined
  const sides = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((s) => styleEl(s, [styleLine('tx1', '12700')]))
  return styleEl('tblStyle', [styleEl('wholeTbl', [styleEl('tcStyle', [styleEl('tcBdr', sides)])])])
}

/** PowerPoint's default, "Medium Style 2 – Accent 1", for a style the file does not define */
const DEFAULT_TABLE_STYLE: XEl = (() => {
  const fill = (tint?: string) => styleEl('fill', [styleEl('solidFill', [themeColor('accent1', tint)])])
  const part = (name: string, text: XEl | undefined, cells: XEl[]) => styleEl(name, [...(text ? [text] : []), styleEl('tcStyle', cells)])
  const strong = styleEl('tcTxStyle', [themeColor('lt1')], { b: 'on' })
  const sides = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((s) => styleEl(s, [styleLine('lt1', '12700')]))
  const under = (side: string) => styleEl('tcBdr', [styleEl(side, [styleLine('lt1', '38100')])])
  return styleEl('tblStyle', [
    part('wholeTbl', styleEl('tcTxStyle', [themeColor('dk1')]), [styleEl('tcBdr', sides), fill('20000')]),
    part('band1H', undefined, [fill('40000')]),
    part('band1V', undefined, [fill('40000')]),
    part('lastCol', strong, [fill()]),
    part('firstCol', strong, [fill()]),
    part('lastRow', strong, [under('top'), fill()]),
    part('firstRow', strong, [under('bottom'), fill()]),
  ])
})()

/** custGeom: one SVG path (box-local px) for each `a:path`, with its own size, fill and outline. */
function customPaths(def: GeomDef, box: Box): GeomPath[] | undefined {
  const out = geomPaths(def, box.w, box.h)
  return out.length ? out : undefined
}
