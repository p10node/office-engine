/**
 * The shapes and pictures of a document read as the elements a slide has (`pptx/parser.ts`), so that one reader and one
 * drawing rule serve both formats. What a document adds: the text of its text boxes, which is the document's own blocks,
 * laid over a shape where the shape says.
 */
import type { Rels } from '../opc'
import { diagramIn } from '../pptx/group-fx'
import { stopsOf } from '../pptx/gradient'
import { patternMix } from '../pptx/paint'
import { bodyPlace, wordElements, type HeldText } from '../pptx/parser'
import { frameOfText } from '../pptx/textframe'
import type { Box, Fill, SlideEl } from '../pptx/types'
import type { Theme } from '../theme'
import { kid, kids, num, path, type XEl } from '../xml'
import type { ChartModel } from '../xlsx/chart'
import type { DiagramModel, TextFrame } from './types'

/** a drawing holds no more shapes than this, and no groups deeper: a hostile file is left undrawn */
const MAX_SHAPES = 2000
const MAX_GROUPS = 16
/** and all the drawings of a part together no more than this many, their first ones not counted */
export const PART_SHAPES = 20_000

const SHAPES = new Set(['wsp', 'pic', 'wgp', 'grpSp', 'wpc', 'graphicFrame'])

/** how many shapes `node` holds besides itself; undefined where it is more than is read */
function shapesIn(node: XEl): number | undefined {
  let n = 0
  const walk = (e: XEl, depth: number): boolean => {
    if (depth > MAX_GROUPS) return true
    for (const c of e.c) if (SHAPES.has(c.n) && (++n > MAX_SHAPES || walk(c, depth + 1))) return true
    return false
  }
  return walk(node, 0) ? undefined : n
}

/** what a drawing may ask for: the shapes its part may still hold, and the charts and diagrams it reads */
export interface DrawingHost {
  left: { shapes: number }
  chart?: (target: string) => ChartModel | undefined
  diagram?: (data: string, colors: string) => SlideEl[] | undefined
}

export interface ReadDrawing {
  drawing: DiagramModel
  /** of each `txbxContent` of a shape, where its text stands (without `n`, the number of its blocks) */
  texts: Map<XEl, Omit<TextFrame, 'n'>>
}

/** the one color text over `fill` stands on */
function behind(fill: Fill | undefined): string | undefined {
  if (fill?.t === 'solid') return fill.patt ? patternMix(fill.c, fill.patt.bg, fill.patt.prst) : fill.c
  if (fill?.t !== 'grad') return undefined
  const c = stopsOf(fill.grad)[0]?.color
  return c && c.a >= 0.5 ? '#' + [c.r, c.g, c.b].map((v) => Math.round(v).toString(16).padStart(2, '0')).join('') : undefined
}

/** a shape that is not in a group has the drawing's size: its own `a:xfrm` says its turn and its mirroring */
function framed(node: XEl): XEl {
  const spPr = kid(node, 'spPr')
  const own = kid(spPr, 'xfrm')
  if (!spPr || kid(own, 'off') || kid(own, 'ext')) return node
  // (without an offset or a size the reader takes it for no frame at all)
  const xfrm: XEl = { n: 'xfrm', a: own?.a ?? {}, c: [{ n: 'off', a: {}, c: [], t: '' }], t: '' }
  return { ...node, c: node.c.map((c) => (c === spPr ? { ...spPr, c: [xfrm, ...spPr.c.filter((x) => x !== own)] } : c)) }
}

/**
 * The drawing `node` (`wps:wsp`, `pic:pic`, `wpg:wgp` or `wpc:wpc`) of `w` × `h` pt, read; undefined where it cannot be
 */
export function readDrawing(node: XEl, rels: Rels, theme: Theme, w: number, h: number, host: DrawingHost): ReadDrawing | undefined {
  const more = shapesIn(node)
  // (a lone shape or picture costs what reading its XML did: only the ones a group adds are counted)
  if (more === undefined || (more > 1 && more > host.left.shapes)) return undefined
  if (more > 1) host.left.shapes -= more
  const size = { w: (w * 4) / 3, h: (h * 4) / 3 }
  let place: (b: Box) => Box = (b) => ({ ...b, x: 0, y: 0, ...size })
  if (node.n === 'wpc') place = (b) => b
  else if (node.n === 'wgp') {
    // the group's own frame, in the file's numbers, made the drawing's
    const x = path(node, 'grpSpPr', 'xfrm')
    const at = (e: string, a: string) => num(kid(x, e)?.a[a], 0)! / 9525
    const gx = at('off', 'x')
    const gy = at('off', 'y')
    const kx = at('ext', 'cx') ? size.w / at('ext', 'cx') : 1
    const ky = at('ext', 'cy') ? size.h / at('ext', 'cy') : 1
    place = (b) => ({ ...b, x: (b.x - gx) * kx, y: (b.y - gy) * ky, w: b.w * kx, h: b.h * ky })
  }
  const { els, texts, charts, diagrams } = wordElements(node.n === 'wsp' || node.n === 'pic' ? framed(node) : node, rels, theme, place)
  for (const { el, target } of charts) {
    const chart = host.chart?.(target)
    if (chart) els[els.indexOf(el)] = { t: 'chart', box: el.box, model: chart, ...(el.alt ? { alt: el.alt } : {}), ...(el.grpFx ? { grpFx: el.grpFx } : {}) }
  }
  for (const { el, data, colors, w: dw, h: dh } of diagrams) {
    const shapes = host.diagram?.(data, colors ?? '')
    if (shapes) els[els.indexOf(el)] = { t: 'diagram', box: el.box, w: dw, h: dh, els: diagramIn(el.grpFx, shapes), ...(el.alt ? { alt: el.alt } : {}), ...(el.grpFx ? { grpFx: el.grpFx } : {}) }
  }
  const drawing: DiagramModel = { t: 'diagram', box: { x: 0, y: 0, ...size }, ...size, els }
  const only = node.n === 'wsp'
  return { drawing, texts: new Map(texts.map((t) => [t.content, textFrame(t, els.indexOf(t.shape), only)])) }
}

function textFrame({ shape, body, color }: HeldText, el: number, alone: boolean): Omit<TextFrame, 'n'> {
  const { ins, anchor, vert } = bodyPlace(body?.a ?? {})
  const fill = behind(shape.fill)
  // only `a:spAutoFit` gives a box the height of its text: with `a:noAutofit`, and with nothing said, what does not fit
  // is cut. (A box in a group, and one whose text runs down, keep their size.)
  const grow = alone && !vert && !!kid(body, 'spAutoFit')
  // (a box of another program, which its own height is the least of: see `FIT_LEAST`)
  const least = grow && kids(kid(body, 'extLst'), 'ext').some((e) => kid(e, 'least'))
  return { el, box: shape.box, margins: frameOfText(shape) ?? [0, 0, 0, 0], ins, anchor, ...(vert ? { vert } : {}), ...(grow ? { grow } : {}), ...(least ? { least } : {}), ...(fill ? { fill } : {}), ...(color ? { color } : {}) }
}

