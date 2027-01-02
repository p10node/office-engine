/**
 * PPTX structural editing: shape geometry/fill/order, inserts, and slide list operations.
 * Works on the raw slide XML so everything not touched is preserved.
 */
import { hash128Bytes, hexOf } from '../hash'
import { officeHex } from '../color'
import { svgBlipExt } from '../ooxml'
import { cropFor, matchHolders, NO_PLACE, sameFrame, type Crop, type Frame, type Holds, type Placeholder } from './holders'
import { pictureInfo } from '../picture'
import { dirOf, isSharedList, patchList, relOfType, relativeTarget, relsPathFor, relsOfType, resolvePath } from '../opc'
import {
  clone, el, getAttr, relIdAttrs, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, walkOoxml,
  escAttr, escText, takenBranch, type RChild, type RNode,
} from '../raw'
import { SLIDE_UNDERSTOOD } from '../xml'
import { EMU_PER_PX } from '../units'
import { applyPPr, applyPRunSet, findCell, slideHead, SP_ORDER, type PartPatch, type PptxPresentation, findShape, type UndoEntry } from './parser'
import { fitToText, type TextSize } from './fit'
import { onSide, throughGroup } from './group'
import { rawItems } from './paras'
import { addTableStyles, dropMissingShows, showsUsed, stylesUsed, tableStylesOf } from './named'
import { idsIn, letGo, rejoin, renumber, type IdMap } from './joins'
import { addAnimations, aims, animationsOf, retarget, saidOf, timingOf, triggers } from './timing'
import { clipRels, clipWriter, readableClip, relink, wellFormed } from './clip'
import { stepSize } from '../sizes'
import { isCommentRel, unlinkedSlide } from './comments'
import { keepDrawnSize } from './diagram'
import { dropDeleted, noteDeleted, notedOfCopy, noteSlideDeleted, relIdsIn, relPrefixes, restoreSlideNote } from './prune'
import type { Box, ClipRel, LayoutInfo, PresentationMeta, PRunSet, ShapeClip, ShapeOp, SlideModel, SlideOp, TextBody } from './types'
import { dict } from '../dict'
import { attrValue } from '../xml'

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const SLIDE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
const LAYOUT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const SLIDE_CT = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
const IMG_TYPES: Record<string, string> = dict({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' })
const SPPR_ORDER = ['xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']
const FILLS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'])

const emu = (px: number) => String(Math.round(px * EMU_PER_PX))

export function spTreeOf(nodes: RChild[]): RNode {
  const root = rootEl(nodes)!
  const tree = kidOf(kidOf(root, 'cSld'), 'spTree')
  if (!tree) throw new Error('Slide has no shape tree')
  return tree
}

/**
 * The elements a child of a shape tree is: itself, or those of the branches of an `mc:AlternateContent` (the form the
 * box of an equation has), the choice's first: they are one shape, said for readers that know more and less.
 */
function branches(n: RNode): RNode[] {
  if (local(n.q) !== 'AlternateContent') return [n]
  return n.c.filter(isNode).flatMap((b) => b.c.filter(isNode).flatMap(branches))
}

export function idOf(n: RNode): number | undefined {
  if (local(n.q) === 'AlternateContent') {
    // (the first branch's that has one: what the view calls it too, see TreeBuilder)
    for (const b of branches(n)) {
      const id = idOf(b)
      if (id !== undefined) return id
    }
    return undefined
  }
  const nv = kidsOf(n).find((c) => /^nv.*Pr$/.test(local(c.q)))
  const id = nv ? getAttr(kidOf(nv, 'cNvPr') ?? nv, 'id') : undefined
  return id !== undefined ? Number(id) : undefined
}

function maxId(nodes: RChild[]): number {
  let max = 1
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (local(c.q) === 'cNvPr') max = Math.max(max, Number(getAttr(c, 'id') ?? 0))
    })
  }
  return max
}

/** the ids (`cNvPr@id`) a slide uses, with those in `taken` */
function usedIds(nodes: RChild[], taken: number[]): Set<number> {
  const used = new Set<number>(taken)
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (local(c.q) === 'cNvPr') used.add(Number(getAttr(c, 'id') ?? 0))
    })
  }
  return used
}

/**
 * The largest shape id: `cNvPr@id` is an xsd:unsignedInt, but tools that read it as a signed 32-bit integer stop here.
 * An inserted or duplicated shape gets the id its creator chose (`newShapeId`, `collab/pptx-ops`), not one counted up
 * from the slide's largest: that was allocated per replica, so two people inserting at once both got 4, and the next
 * edit of one of them ("move my new shape", sent with that 4) moved the other's shape after the merge.
 */
export const MAX_SHAPE_ID = 0x7fffffff

const validShapeId = (id: unknown): id is number => typeof id === 'number' && Number.isInteger(id) && id >= 1 && id <= MAX_SHAPE_ID

/** a shape id derived from `id` and a position (the ids of what a duplicated group holds), the same on every replica */
function derivedId(id: number, k: number): number {
  let h = (id ^ Math.imul(k + 1, 0x9e3779b9)) >>> 0
  h = Math.imul(h ^ (h >>> 16), 0x85ebca6b) >>> 0
  h = Math.imul(h ^ (h >>> 13), 0xc2b2ae35) >>> 0
  return ((h ^ (h >>> 16)) & MAX_SHAPE_ID) || 1
}

/**
 * `n` ids for the shapes a slide gets. `want` (the id the operation carries) is used when it is valid and free; the
 * rest of a duplicated group get ids derived from it. Without one (an operation from before ids travelled with it),
 * or when it is taken (an id chosen at random twice, or an old operation), the ids count up from the largest on the
 * slide: the same on every replica that has the same slide, which is what a rebase makes of them.
 * `taken`: the ids of deleted shapes, which the slide's animations and connectors may still name (see `prune.ts`): a new
 * shape under one would get what was the deleted one's.
 */
function allocIds(nodes: RChild[], want: unknown, n: number, taken: number[]): number[] {
  const used = usedIds(nodes, taken)
  const out: number[] = []
  if (validShapeId(want) && !used.has(want)) {
    used.add(want)
    out.push(want)
    for (let k = 1; k < n; k++) {
      let id = derivedId(want, k)
      while (used.has(id)) id = (id % MAX_SHAPE_ID) + 1
      used.add(id)
      out.push(id)
    }
    return out
  }
  let id = taken.reduce((a, b) => Math.max(a, b), maxId(nodes))
  while (out.length < n) out.push(++id)
  return out
}

/** a shape operation as shared in a room: one that adds shapes carries the id its creator chose (`newShapeId`) */
export type ShapeOpId = ShapeOp & { id?: number }

/**
 * The prefix the slide gives DrawingML (`a:` in most): the one its root declares for that namespace. Not the prefix of
 * the first element that looks like DrawingML: on a slide whose shapes are all gone that is `p:ext` (an extension of
 * the slide), a shape inserted then was written with `p:xfrm`, and two copies that inserted it with other shapes on
 * the slide (one before a collaborator deleted them, one after) wrote two different shapes.
 */
function aPrefix(nodes: RChild[]): string {
  const root = rootEl(nodes)
  // (also as a Strict Open XML file names the namespace)
  const declared = root && /\sxmlns:([\w.-]+)=["'](?:http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/main|http:\/\/purl\.oclc\.org\/ooxml\/drawingml\/main)["']/.exec(root.a)
  if (declared) return declared[1] + ':'
  // (declared further down: the first element of DrawingML tells it, which is not one of the slide's own namespace)
  const own = root ? prefixOf(root.q) : ''
  let a = ''
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (!a && /:(off|ext|t|p|bodyPr)$/.test(c.q) && prefixOf(c.q) !== own) a = prefixOf(c.q)
      return !!a
    })
  }
  return a || 'a:'
}

function setXfrm(node: RNode, box: Box, A: string, P: string) {
  const l = local(node.q)
  let host: RNode
  // (a graphic frame and ink have their place as a child of their own)
  if (l === 'graphicFrame' || l === 'contentPart') host = node
  else {
    const prName = l === 'grpSp' ? 'grpSpPr' : 'spPr'
    let pr = kidOf(node, prName)
    if (!pr) {
      pr = el(P + prName)
      node.c.splice(1, 0, pr)
    }
    host = pr
  }
  let x = kidOf(host, 'xfrm')
  if (!x) {
    x = el((l === 'graphicFrame' ? P : A) + 'xfrm')
    if (l === 'graphicFrame') host.c.splice(1, 0, x)
    else setOrdered(host, x, 'xfrm', SPPR_ORDER)
  }
  const put = (name: string, attrs: Record<string, string>) => {
    let n = kidOf(x!, name)
    if (!n) {
      n = el(A + name)
      x!.c.splice(name === 'off' ? 0 : name === 'ext' ? 1 : x!.c.length, 0, n)
    }
    for (const [k, v] of Object.entries(attrs)) setAttr(n, k, v)
  }
  put('off', { x: emu(box.x), y: emu(box.y) })
  // (no side is made shorter than a pixel, but one that is stays as it is: a level line has no height, an upright one no width)
  const ext = kidOf(x, 'ext')
  const side = (v: number, attr: string) => {
    const was = ext ? Number(getAttr(ext, attr)) / EMU_PER_PX : 1
    return emu(Math.max(was >= 0 && was < 1 ? was : 1, v))
  }
  put('ext', { cx: side(box.w, 'cx'), cy: side(box.h, 'cy') })
  // a table, a chart or a diagram is not turned or flipped
  if (l !== 'graphicFrame') {
    // (whole 60000ths of a degree, under a full turn)
    const rot = Math.round((((box.rot ?? 0) % 360) + 360) * 60000) % 21600000
    setAttr(x, 'rot', rot ? String(rot) : undefined)
    if (box.flipH !== undefined) setAttr(x, 'flipH', box.flipH ? '1' : undefined)
    if (box.flipV !== undefined) setAttr(x, 'flipV', box.flipV ? '1' : undefined)
  }
  x.self = false
  host.self = false
}

/** `b`, in EMU, in px */
const pxBox = (b: Box): Box => ({ ...b, x: b.x / EMU_PER_PX, y: b.y / EMU_PER_PX, w: b.w / EMU_PER_PX, h: b.h / EMU_PER_PX })

const samePlace = (a: Box, b: Box) => (['x', 'y', 'w', 'h'] as const).every((k) => Math.abs(a[k] - b[k]) < 0.5)

/** where `shape` itself says it stands, in EMU (a placeholder may say nothing) */
function emuBox(shape: RNode): Box | undefined {
  const l = local(shape.q)
  const x = kidOf(l === 'graphicFrame' ? shape : kidOf(shape, l === 'grpSp' ? 'grpSpPr' : 'spPr'), 'xfrm')
  const off = kidOf(x, 'off')
  const ext = kidOf(x, 'ext')
  if (!x || !off || !ext) return undefined
  const n = (node: RNode, name: string) => Number(getAttr(node, name)) || 0
  const b: Box = { x: n(off, 'x'), y: n(off, 'y'), w: n(ext, 'cx'), h: n(ext, 'cy') }
  const rot = n(x, 'rot') / 60000
  if (rot) b.rot = rot
  if (/^(1|true)$/.test(getAttr(x, 'flipH') ?? '')) b.flipH = true
  if (/^(1|true)$/.test(getAttr(x, 'flipV') ?? '')) b.flipV = true
  return b
}

/**
 * Where a shape that may go into a group stands: a shape, picture, connector, group or chart. PowerPoint groups no
 * table and no placeholder.
 */
function groupable(node: RNode): Box | undefined {
  const shape = branches(node)[0]
  if (!shape || !/^(sp|cxnSp|pic|grpSp|graphicFrame)$/.test(local(shape.q))) return undefined
  if (kidOf(kidOf(shape, 'graphic'), 'graphicData') && kidOf(kidOf(kidOf(shape, 'graphic'), 'graphicData'), 'tbl')) return undefined
  const nv = shape.c.find((c): c is RNode => isNode(c) && /^nv.*Pr$/.test(local(c.q)))
  return kidOf(kidOf(nv, 'nvPr'), 'ph') ? undefined : emuBox(shape)
}

/** the rectangle a group takes for its children: a child turned nearer to a quarter turn than not counts as turned by one */
function groupFrame(boxes: Box[]) {
  const sides = boxes.map((b) => {
    const [w, h] = onSide(b.rot) ? [b.h, b.w] : [b.w, b.h]
    return { l: b.x + (b.w - w) / 2, t: b.y + (b.h - h) / 2, r: b.x + (b.w + w) / 2, b: b.y + (b.h + h) / 2 }
  })
  const x = Math.round(Math.min(...sides.map((s) => s.l)))
  const y = Math.round(Math.min(...sides.map((s) => s.t)))
  return { x, y, w: Math.round(Math.max(...sides.map((s) => s.r))) - x, h: Math.round(Math.max(...sides.map((s) => s.b))) - y }
}

/** makes one group of those of `tops` that may be in one (two at least), where the frontmost of them was */
function groupShapes(nodes: RChild[], tree: RNode, tops: unknown, want: unknown, taken: number[], A: string, P: string) {
  const picked = new Set(Array.isArray(tops) ? (tops as unknown[]) : [])
  const members: { node: RNode; box: Box }[] = []
  for (const c of tree.c) {
    const box = isNode(c) && picked.has(idOf(c)) ? groupable(c) : undefined
    if (box) members.push({ node: c as RNode, box })
  }
  if (members.length < 2) return
  const [id] = allocIds(nodes, want, 1, taken)
  const f = groupFrame(members.map((m) => m.box))
  const at = `x="${f.x}" y="${f.y}"`
  const size = `cx="${f.w}" cy="${f.h}"`
  const group = parseRaw(
    `<${P}grpSp><${P}nvGrpSpPr><${P}cNvPr id="${id}" name="Group ${id - 1}"/><${P}cNvGrpSpPr/><${P}nvPr/></${P}nvGrpSpPr>` +
      `<${P}grpSpPr><${A}xfrm><${A}off ${at}/><${A}ext ${size}/><${A}chOff ${at}/><${A}chExt ${size}/></${A}xfrm></${P}grpSpPr></${P}grpSp>`,
  )[0] as RNode
  group.c.push(...members.map((m) => m.node))
  const front = tree.c.indexOf(members[members.length - 1].node)
  tree.c[front] = group
  const gone = new Set<unknown>(members.map((m) => m.node))
  tree.c = tree.c.filter((c) => !gone.has(c))
}

const GROUP_FILLS = /^(noFill|solidFill|gradFill|blipFill|pattFill)$/

/** `a:grpFill` below `n` says the fill of the group around it: what that is, once the group is no more */
function takeGroupFill(n: RNode, fill: RNode) {
  // (a group inside with a fill of its own: the `grpFill` below it means that one)
  if (local(n.q) === 'grpSp' && kidOf(n, 'grpSpPr')?.c.some((c) => isNode(c) && GROUP_FILLS.test(local(c.q)))) return
  n.c = n.c.map((c) => {
    if (!isNode(c)) return c
    if (local(c.q) === 'grpFill') return clone(fill)
    takeGroupFill(c, fill)
    return c
  })
}

/** takes a group of the slide apart: its shapes stay where they are seen. Returns the group's id, or nothing when it is none */
function ungroupShapes(tree: RNode, i: number, A: string, P: string): number | undefined {
  const group = tree.c[i] as RNode
  if (local(group.q) !== 'grpSp') return
  const pr = kidOf(group, 'grpSpPr')
  const x = kidOf(pr, 'xfrm')
  const frame = emuBox(group)
  const chOff = kidOf(x, 'chOff')
  const chExt = kidOf(x, 'chExt')
  const num = (node: RNode | undefined, name: string) => Number(node && getAttr(node, name)) || 0
  const ch = {
    x: num(chOff, 'x'),
    y: num(chOff, 'y'),
    sx: frame && num(chExt, 'cx') ? frame.w / num(chExt, 'cx') : 1,
    sy: frame && num(chExt, 'cy') ? frame.h / num(chExt, 'cy') : 1,
  }
  const fill = pr?.c.find((c): c is RNode => isNode(c) && GROUP_FILLS.test(local(c.q))) ?? el(A + 'noFill')
  const kids = group.c.filter((c): c is RNode => isNode(c) && !/^(nvGrpSpPr|grpSpPr|extLst)$/.test(local(c.q)))
  for (const kid of kids) {
    takeGroupFill(kid, fill)
    // (every branch of a wrapped shape)
    for (const shape of branches(kid)) {
      const b = frame && emuBox(shape)
      if (!b) continue
      const to = throughGroup(b, frame, ch)
      const px = { x: to.x / EMU_PER_PX, y: to.y / EMU_PER_PX, w: to.w / EMU_PER_PX, h: to.h / EMU_PER_PX, rot: to.rot ?? 0, flipH: !!to.flipH, flipV: !!to.flipV }
      setXfrm(shape, px, A, P)
    }
  }
  tree.c.splice(i, 1, ...kids)
  return idOf(group)
}

// ---------------------------------------------------------------- copy and paste

/** the namespaces declared around the shapes of a slide, by prefix */
function declared(nodes: RChild[]): Record<string, string> {
  const root = rootEl(nodes)!
  const cSld = kidOf(root, 'cSld')
  const out: Record<string, string> = {}
  for (const n of [root, cSld, kidOf(cSld, 'spTree')]) {
    for (const m of (n?.a ?? '').matchAll(/\sxmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) out[m[1]] = m[2] ?? m[3]
  }
  return out
}

/** the first place said below `node` (`a:off`), moved by `dx`, `dy` px; false when it says none */
function shift(node: RNode, dx: number, dy: number): boolean {
  let off: RNode | undefined
  walkOoxml(node, (c) => {
    if (!off && local(c.q) === 'off') off = c
    return !!off
  })
  if (!off) return false
  setAttr(off, 'x', String(Number(getAttr(off, 'x') ?? 0) + Math.round(dx * EMU_PER_PX)))
  setAttr(off, 'y', String(Number(getAttr(off, 'y') ?? 0) + Math.round(dy * EMU_PER_PX)))
  return true
}

/** the shapes `tops` of a slide as they go on the clipboard; null when what they bring with them is too much for one */
export async function copyShapes(pres: PptxPresentation, index: number, tops: number[]): Promise<ShapeClip | null> {
  const path = pres.meta.slides[index]?.path
  if (!path) return null
  const nodes = parseRaw(await pres.pkg.text(path))
  const A = aPrefix(nodes)
  const tree = spTreeOf(nodes)
  const P = prefixOf(tree.q)
  const want = new Set(tops)
  const shapes = tree.c.filter((c): c is RNode => isNode(c) && !/^(nvGrpSpPr|grpSpPr|extLst)$/.test(local(c.q)) && want.has(idOf(c)!))
  const prefixes = relPrefixes(serialize(nodes))
  const ids = new Set<string>()
  for (const node of shapes) {
    // a placeholder that takes its place from the layout: the copy says it, as another slide may have no such one
    for (const b of branches(node)) {
      if (/^(sp|pic)$/.test(local(b.q)) && !emuBox(b)) {
        const box = await pres.placeOf(index, idOf(node)!)
        if (box) setXfrm(b, box, A, P)
      }
    }
    relIdsIn(node, prefixes, ids)
  }
  // the animations of the shapes go with them, and the sounds those play
  const theirs = new Set<number>()
  for (const s of shapes) idsIn(s, theirs)
  const timing = timingOf(nodes)
  // (what a click on a shape that stays starts among theirs goes too: a paste beside that shape keeps it)
  const stay = triggers(timing)
  for (const id of theirs) stay.delete(id)
  const moving = animationsOf(timing, theirs, stay)
  const clicked = marksOf(nodes, moving.timing ? triggers(moving.timing) : new Set(), theirs)
  if (moving.timing) relIdsIn(moving.timing, prefixes, ids)
  const said = saidOf(timing, theirs)
  // a diagram's drawing is named by its data, not by the slide's shapes
  const rels = await pres.pkg.rels(path)
  for (const id of [...ids]) {
    const r = rels.get(id)
    if (!r || !r.type.endsWith('/diagramData') || !pres.pkg.has(r.target)) continue
    const drawing = /\brelId\s*=\s*["']([^"']+)["']/.exec(await pres.pkg.text(r.target))?.[1]
    if (drawing && rels.get(drawing)?.type.endsWith('/diagramDrawing')) ids.add(drawing)
  }
  const brought = await clipRels(pres, path, ids)
  if (!brought) return null
  const { short, ...held } = brought
  // the shapes a paste could not bring back whole, which a cut leaves where they are: asked as a paste asks
  const stays: [number, number][] = []
  for (const [i, node] of shapes.entries()) {
    const { whole } = await relink(clone(node), prefixes, async (rid) => (short.has(rid) || !Object.hasOwn(held.rels, rid) ? undefined : rid))
    if (!whole) stays.push([i, idOf(node)!])
  }
  const styles = await tableStylesOf(pres, stylesUsed(shapes))
  const shows = await showsUsed(pres, shapes)
  const named = { ...(styles.length ? { styles } : {}), ...(shows ? { shows } : {}) }
  const animated = {
    ...(moving.timing ? { timing: serialize([moving.timing]) } : {}),
    ...(moving.left ? { effectsLeft: moving.left } : {}),
    ...(Object.keys(clicked).length ? { triggers: clicked } : {}),
    ...(said ? { said: markOf(said) } : {}),
  }
  return { v: 1, shapes: shapes.map((n) => serialize([n])), ns: declared(nodes), ...held, ...named, ...animated, ...(stays.length ? { stays } : {}) }
}

const markOf = (text: string) => hexOf(hash128Bytes(new TextEncoder().encode(text)), 32)

/** by id, a mark of each shape of `ids` (but those of `but`) as the slide has it */
function marksOf(nodes: RChild[], ids: ReadonlySet<number>, but: ReadonlySet<number>): Record<string, string> {
  const out: Record<string, string> = {}
  const walk = (n: RNode) => {
    const id = SHAPE_ELEMENT.test(local(n.q)) ? idOf(n) : undefined
    if (id !== undefined && ids.has(id) && !but.has(id)) out[id] ??= markOf(serialize([n]))
    for (const c of n.c) if (isNode(c)) walk(c)
  }
  for (const n of nodes) if (isNode(n)) walk(n)
  return out
}

/** declares on `node`, written as `xml`, what its prefixes meant where it was copied; false when one means nothing here */
function declareAs(node: RNode, xml: string, ns: Record<string, string>, there: Record<string, string>): boolean {
  const own = new Set([...xml.matchAll(/\sxmlns:([\w.-]+)\s*=/g)].map((m) => m[1]))
  const used = new Set([...xml.matchAll(/<\/?([\w.-]+):|\s([\w.-]+):[\w.-]+\s*=|\sRequires\s*=\s*["']([\w.-]+)/g)].map((m) => m[1] ?? m[2] ?? m[3]))
  let readable = true
  for (const prefix of used) {
    if (prefix === 'xmlns' || prefix === 'xml') continue
    const uri = Object.hasOwn(ns, prefix) ? ns[prefix] : undefined
    if (uri && uri !== there[prefix] && !new RegExp(`\\sxmlns:${prefix.replace(/\./g, '\\.')}\\s*=`).test(node.a)) setAttr(node, `xmlns:${prefix}`, uri)
    else if (!uri && !there[prefix] && !own.has(prefix)) readable = false
  }
  return readable
}

/** notes the new shapes that got animations: a save drops those when the shape is not there (an undo of another's took it) */
function noteAnimated(pres: PptxPresentation, path: string, timing: RNode, now: IdMap) {
  const there = new Set(now.values())
  walkOoxml(timing, (n) => {
    const spid = Number(getAttr(n, 'spid'))
    if (there.has(spid)) pres.note(path, `#${spid}`)
    return false
  })
}

const SHAPE_ELEMENT = /^(sp|cxnSp|pic|grpSp|graphicFrame|AlternateContent)$/

/** puts `shapes` over all the slide has (its extension list stays the last) */
function onTop(tree: RNode, shapes: RChild[]) {
  const ext = tree.c.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
  tree.c.splice(ext < 0 ? tree.c.length : ext, 0, ...shapes)
  tree.self = false
}

/** puts the shapes of `clip` on the slide, on top: with parts of their own, ids of their own, and nothing they may not bring */
async function pasteShapes(pres: PptxPresentation, path: string, nodes: RChild[], tree: RNode, op: ShapeOp & { op: 'paste' }, want: unknown, taken: number[], made?: string[]): Promise<boolean> {
  const clip: unknown = op.clip
  if (!readableClip(clip)) return false
  let whole = true
  // the relationships the slide had: one of them is not this paste's to take back
  const had = new Set((await pres.pkg.rels(path)).keys())
  const root = rootEl(nodes)!
  const there = declared(nodes)
  const write = clipWriter(pres, clip, `${path}\n${typeof want === 'number' ? want : Math.random()}`, () => (whole = false))
  const added = new Map<string, Promise<{ id: string; target: string } | undefined>>()
  const bring = (rid: string): Promise<{ id: string; target: string } | undefined> => {
    let p = added.get(rid)
    if (p) return p
    const rel: ClipRel | undefined = Object.hasOwn(clip.rels, rid) ? clip.rels[rid] : undefined
    p = !rel
      ? Promise.resolve(undefined)
      : write(path, rel).then(async (now) => {
          if (!now) return now
          if (!had.has(now.id)) made?.push(now.id)
          if (!('part' in rel)) return now
          if (!rel.type.endsWith('/diagramDrawing')) pres.note(path, `@${now.id} ${now.target}`)
          if (rel.type.endsWith('/diagramData')) {
            // the drawing is named in the data, by the id the slide has for it
            const data = await pres.pkg.text(now.target)
            const drawing = /\brelId\s*=\s*["']([^"']+)["']/.exec(data)?.[1]
            const to = drawing && clip.rels[drawing]?.type.endsWith('/diagramDrawing') ? await bring(drawing) : undefined
            if (drawing) pres.pkg.setPart(now.target, data.replace(/(\brelId\s*=\s*["'])[^"']+/, `$1${to?.id ?? ''}`))
          }
          return now
        })
    added.set(rid, p)
    return p
  }

  const shapes: RNode[] = []
  for (const xml of clip.shapes) {
    if (!wellFormed(xml)) continue
    const node = parseRaw(xml).find(isNode)
    if (!node || !SHAPE_ELEMENT.test(local(node.q)) || !branches(node).length || !branches(node).every((b) => /^(sp|cxnSp|pic|grpSp|graphicFrame|contentPart)$/.test(local(b.q)))) continue
    // every prefix it is written in means there what it meant where it was copied
    if (!declareAs(node, xml, clip.ns, there)) continue

    const prefixes = relPrefixes(`<x${root.a}>${serialize([node])}</x>`)
    const linked = await relink(node, prefixes, async (rid) => (await bring(rid))?.id)
    if (!linked.whole) whole = false
    if (!linked.keep) continue
    if (!(await dropMissingShows(pres, node, clip.shows))) whole = false
    shapes.push(node)
  }
  if (!shapes.length) return !clip.shapes.length
  if (shapes.length < clip.shapes.length) whole = false
  if (!(await pasteTableStyles(pres, clip, stylesUsed(shapes), there))) whole = false

  // ids of their own, those of what groups hold too; a connector stays joined to what came with it
  const now = renumber(shapes, (n) => allocIds(nodes, want, n, taken))
  rejoin(shapes, now)
  if (!(await pasteAnimations(pres, path, nodes, clip, now, taken, bring, there))) whole = false
  const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? Math.max(-1e5, Math.min(1e5, v)) : 0)
  for (const s of shapes) for (const b of branches(s)) shift(b, num(op.dx), num(op.dy))
  // (one that holds something takes the place of an empty one of its kind, as it does in PowerPoint: that of the
  // placeholder it was cut from)
  const filled = shapes.flatMap((s) => (branches(s).every(emptyShape) ? [] : [branches(s)[0] && phElement(branches(s)[0])])).filter((ph) => !!ph)
  if (filled.length) {
    const key = (ph: RNode) => `${getAttr(ph, 'type')} ${getAttr(ph, 'idx')}`
    const kinds = new Set(filled.map(key))
    for (const c of [...tree.c]) {
      const ph = isNode(c) && local(c.q) === 'sp' && emptyShape(c) ? phElement(c) : undefined
      if (!ph || !kinds.delete(key(ph))) continue
      pres.note(path, `#${idOf(c as RNode)}`)
      tree.c.splice(tree.c.indexOf(c), 1)
    }
  }
  onTop(tree, shapes)
  return whole
}

/** gives the deck the styles of the pasted tables it lacks; false when one cannot be brought as it was */
async function pasteTableStyles(pres: PptxPresentation, clip: ShapeClip, used: Set<string>, there: Record<string, string>): Promise<boolean> {
  let whole = true
  const styles: RNode[] = []
  for (const xml of clip.styles ?? []) {
    const node = wellFormed(xml) ? parseRaw(xml).find(isNode) : undefined
    if (!node || local(node.q) !== 'tblStyle' || !used.has(getAttr(node, 'styleId') ?? '') || !declareAs(node, xml, clip.ns, there)) continue
    // (a picture a style fills cells with stays behind)
    if (!(await relink(node, relPrefixes(xml), async () => undefined)).whole) whole = false
    styles.push(node)
  }
  await addTableStyles(pres, styles)
  return whole
}

/**
 * Gives the pasted shapes (`now`: their ids, by those they had) their animations. A cut pasted back where it was finds
 * them as they were, in their place in the order, and they are of the pasted shapes; else those the copy brought come
 * after the slide's. False when some of them do not come.
 */
async function pasteAnimations(
  pres: PptxPresentation,
  path: string,
  nodes: RChild[],
  clip: ShapeClip,
  now: IdMap,
  taken: number[],
  bring: (rid: string) => Promise<{ id: string } | undefined>,
  there: Record<string, string>,
): Promise<boolean> {
  const was = new Set(now.keys())
  const held = timingOf(nodes)
  if (held && clip.said) {
    // (the shapes are gone from this slide, and it says of them all that the copy was made with)
    const present = new Set<number>()
    for (const n of nodes) if (isNode(n)) idsIn(n, present)
    const gone = new Set(taken.filter((id) => !present.has(id)))
    const named = aims(held)
    if ([...was].every((id) => gone.has(id) || !named.has(id)) && markOf(saidOf(held, was)) === clip.said) {
      retarget(held, now)
      noteAnimated(pres, path, held, now)
      return true
    }
  }
  let all = !clip.effectsLeft
  if (!clip.timing) return all
  const xml = clip.timing
  const node = wellFormed(xml) ? parseRaw(xml).find(isNode) : undefined
  if (!node || local(node.q) !== 'timing' || !declareAs(node, xml, clip.ns, there)) return false
  // (the shapes to click that are here as they were where the copy was made: what they start still does)
  const clicked = clip.triggers ?? {}
  const marks = marksOf(nodes, new Set(Object.keys(clicked).map(Number)), was)
  const here = new Set(Object.keys(marks).filter((id) => marks[id] === clicked[id]).map(Number))
  const carried = animationsOf(node, was, here)
  if (carried.left) all = false
  const timing = carried.timing
  if (!timing) return all
  // a sound that cannot be brought goes from its effect, which stays
  const prefixes = relPrefixes(`<x${rootEl(nodes)!.a}>${serialize([timing])}</x>`)
  const to = new Map<string, string>()
  for (const rid of relIdsIn(timing, prefixes)) {
    const got = await bring(rid)
    if (got) to.set(rid, got.id)
  }
  const sounds = (n: RNode) => {
    n.c = n.c.filter((c) => !(isNode(c) && local(c.q) === 'subTnLst' && [...relIdsIn(c, prefixes)].some((id) => !to.has(id))) || ((all = false), false))
    for (const c of n.c) if (isNode(c)) sounds(c)
  }
  sounds(timing)
  const linked = await relink(timing, prefixes, async (rid) => to.get(rid))
  if (!linked.whole) all = false
  retarget(timing, now)
  addAnimations(nodes, timing)
  const made = timingOf(nodes)!
  // (the namespaces declared for what came, on the slide's own element)
  for (const m of timing.a.matchAll(/\s(xmlns:[\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (getAttr(made, m[1]) === undefined) setAttr(made, m[1], m[2] ?? m[3])
  noteAnimated(pres, path, made, now)
  return all
}

/** gives each of `items` its part of `total`, in proportion to what its `attr` says now: they add up to it exactly */
function share(items: RNode[], attr: string, total: number) {
  const was = items.map((n) => Math.max(0, Number(getAttr(n, attr)) || 0))
  const sum = was.reduce((a, b) => a + b, 0)
  let seen = 0
  let at = 0
  items.forEach((n, i) => {
    seen += sum ? was[i] : 1
    const to = Math.round((seen * total) / (sum || items.length))
    setAttr(n, attr, String(to - at))
    at = to
  })
}

/**
 * The columns and rows of the table in `frame`, which is given the size of `box`, are scaled with it: a program lays a
 * table out from them, not from the frame. No row gets lower than its text (`floors`, px); returns the frame the table
 * then has. A move (the size it has) changes nothing.
 */
function sizeTable(frame: RNode, box: Box, floors: unknown): Box {
  const tbl = findEl(frame, 'tbl')
  const ext = kidOf(kidOf(frame, 'xfrm'), 'ext')
  if (!tbl || !ext) return box
  const cx = Number(emu(Math.max(1, box.w)))
  const cy = Number(emu(Math.max(1, box.h)))
  const wide = cx !== Number(getAttr(ext, 'cx'))
  const high = cy !== Number(getAttr(ext, 'cy'))
  if (!wide && !high) return box
  if (wide) share(kidsOf(kidOf(tbl, 'tblGrid'), 'gridCol'), 'w', cx)
  const rows = kidsOf(tbl, 'tr')
  if (!rows.length) return box
  if (high) share(rows, 'h', cy)
  let total = 0
  rows.forEach((row, i) => {
    let h = Number(getAttr(row, 'h')) || 0
    // (a number from the room is taken only as one)
    const floor = Array.isArray(floors) ? floors[i] : undefined
    if (typeof floor === 'number' && floor > 0 && floor < 1e6 && Number(emu(floor)) > h) setAttr(row, 'h', String((h = Number(emu(floor)))))
    total += h
  })
  return { ...box, h: total / EMU_PER_PX }
}

function fillXml(A: string, color: string | null) {
  const hex = officeHex(color)
  return hex ? el(A + 'solidFill', {}, [el(A + 'srgbClr', { val: hex })]) : el(A + 'noFill')
}

/** `lang`: the language of its text */
function shapeXml(kind: string, id: number, box: Box, A: string, P: string, lang: string, text?: string, rid?: string, svg?: string): string {
  const off = `<${A}off x="${emu(box.x)}" y="${emu(box.y)}"/><${A}ext cx="${emu(box.w)}" cy="${emu(box.h)}"/>`
  if (kind === 'image') {
    return (
      `<${P}pic><${P}nvPicPr><${P}cNvPr id="${id}" name="Picture ${id}"/><${P}cNvPicPr><${A}picLocks noChangeAspect="1"/></${P}cNvPicPr><${P}nvPr/></${P}nvPicPr>` +
      `<${P}blipFill><${A}blip r:embed="${escAttr(rid ?? '')}"${svg ? `>${svgBlipExt(svg)}</${A}blip>` : '/>'}<${A}stretch><${A}fillRect/></${A}stretch></${P}blipFill>` +
      `<${P}spPr><${A}xfrm>${off}</${A}xfrm><${A}prstGeom prst="rect"><${A}avLst/></${A}prstGeom></${P}spPr></${P}pic>`
    )
  }
  const para = (t: string) => `<${A}p><${A}r><${A}rPr lang="${lang}" dirty="0"/><${A}t>${escText(t)}</${A}t></${A}r></${A}p>`
  if (kind === 'text') {
    return (
      `<${P}sp><${P}nvSpPr><${P}cNvPr id="${id}" name="TextBox ${id}"/><${P}cNvSpPr txBox="1"/><${P}nvPr/></${P}nvSpPr>` +
      `<${P}spPr><${A}xfrm>${off}</${A}xfrm><${A}prstGeom prst="rect"><${A}avLst/></${A}prstGeom><${A}noFill/></${P}spPr>` +
      `<${P}txBody><${A}bodyPr wrap="square" rtlCol="0"><${A}spAutoFit/></${A}bodyPr><${A}lstStyle/>${para(text ?? 'Text')}</${P}txBody></${P}sp>`
    )
  }
  if (kind === 'line') {
    return (
      `<${P}cxnSp><${P}nvCxnSpPr><${P}cNvPr id="${id}" name="Connector ${id}"/><${P}cNvCxnSpPr/><${P}nvPr/></${P}nvCxnSpPr>` +
      `<${P}spPr><${A}xfrm>${off}</${A}xfrm><${A}prstGeom prst="line"><${A}avLst/></${A}prstGeom><${A}ln w="19050"><${A}solidFill><${A}schemeClr val="tx1"/></${A}solidFill></${A}ln></${P}spPr></${P}cxnSp>`
    )
  }
  return (
    `<${P}sp><${P}nvSpPr><${P}cNvPr id="${id}" name="Shape ${id}"/><${P}cNvSpPr/><${P}nvPr/></${P}nvSpPr>` +
    // the kind is written into the slide as it is asked for (by a peer too): as an attribute value, nothing more
    `<${P}spPr><${A}xfrm>${off}</${A}xfrm><${A}prstGeom prst="${escAttr(String(kind))}"><${A}avLst/></${A}prstGeom></${P}spPr>` +
    `<${P}style><${A}lnRef idx="2"><${A}schemeClr val="accent1"><${A}shade val="50000"/></${A}schemeClr></${A}lnRef><${A}fillRef idx="1"><${A}schemeClr val="accent1"/></${A}fillRef>` +
    `<${A}effectRef idx="0"><${A}schemeClr val="accent1"/></${A}effectRef><${A}fontRef idx="minor"><${A}schemeClr val="lt1"/></${A}fontRef></${P}style>` +
    `<${P}txBody><${A}bodyPr rtlCol="0" anchor="ctr"/><${A}lstStyle/><${A}p><${A}pPr algn="ctr"/>${text ? `<${A}r><${A}rPr lang="${lang}" dirty="0"/><${A}t>${escText(text)}</${A}t></${A}r>` : ''}<${A}endParaRPr lang="${lang}" dirty="0"/></${A}p></${P}txBody></${P}sp>`
  )
}

/** solid slide background (or back to the layout's when null) */
function setBackground(nodes: RChild[], A: string, P: string, color: string | null) {
  const cSld = kidOf(rootEl(nodes), 'cSld')
  if (!cSld) return
  cSld.c = cSld.c.filter((c) => !(isNode(c) && local(c.q) === 'bg'))
  // hex digits only: the color is written into the slide's XML as it is
  const hex = officeHex(color)
  if (!hex) return
  const bg = parseRaw(`<${P}bg><${P}bgPr><${A}solidFill><${A}srgbClr val="${hex}"/></${A}solidFill><${A}effectLst/></${P}bgPr></${P}bg>`)[0] as RNode
  cSld.c.unshift(bg)
  cSld.self = false
}

/**
 * Makes `after` of slide `path`, which was `before`, a part of the last step made on it: that one leads to it now, and
 * the next one that can be made again starts from it. Returns whether there is such a step.
 */
function amend(pres: PptxPresentation, path: string, before: string, after: string): boolean {
  const last = (steps: UndoEntry[]) => [...steps].reverse().find((e) => (e.parts ?? [e]).some((p) => p.path === path))
  const [made, next] = [last(pres.undoStack), last(pres.redoStack)].map((e) => (e?.parts ?? (e ? [e] : [])).find((p) => p.path === path))
  if (!made) return false
  made.after = after
  if (next?.before === before) next.before = after
  return true
}

/**
 * `texts`: the ids of the top-level shapes whose text `fn` writes (filled by it): what this copy says of their runs is
 * made again. `joins`: no step of its own (see `amend`), and what was undone can still be made again
 */
async function editSlide(pres: PptxPresentation, index: number, fn: (nodes: RChild[], tree: RNode, A: string, P: string) => void | Promise<void>, texts = new Set<number>(), joins = false): Promise<SlideModel> {
  const info = pres.meta.slides[index]
  if (!info) throw new Error(`No slide #${index}`)
  const before = await pres.pkg.text(info.path)
  const nodes = parseRaw(before)
  const tree = spTreeOf(nodes)
  await fn(nodes, tree, aPrefix(nodes), prefixOf(tree.q))
  const after = serialize(nodes)
  // (its step was undone: made one of its own, it would take away what can be made again)
  const joined = joins && after !== before && amend(pres, info.path, before, after)
  if (joins && !joined && pres.redoStack.length) return pres.slide(index)
  pres.pkg.setPart(info.path, after)
  pres.touched = true
  // (the run maps go with the slide's XML: an undo puts both back)
  const gen = pres.genSnap(info.path)
  if (texts.size) await pres.syncText(info.path, texts)
  if (after !== before && !joined) {
    pres.undoStack.push({ path: info.path, before, after, ...(texts.size ? { gen: [gen, pres.genSnap(info.path)] } : {}) })
    if (pres.undoStack.length > 200) pres.undoStack.shift()
    pres.redoStack = []
  }
  return pres.slide(index)
}

/** undoes / redoes the last edit (a shape edit, or a change of the slide list); returns the slide shown and its model */
export async function undoShapes(pres: PptxPresentation, redo = false): Promise<{ index: number; model?: SlideModel; meta?: PresentationMeta } | null> {
  const e = (redo ? pres.redoStack : pres.undoStack).pop()
  if (!e) return null
  ;(redo ? pres.undoStack : pres.redoStack).push(e)
  pres.touched = true
  if (e.parts) {
    await applyParts(pres, e.parts, redo)
    if (e.slideNote) restoreSlideNote(pres.deleted, e.slideNote, redo)
    // the comments of a deleted slide come back with it (and go again on redo)
    for (const c of e.gone ?? []) pres.comments.set(c.id, redo ? null : c)
    const meta = await refreshMeta(pres)
    pres.pruneText()
    const index = Math.max(0, Math.min(meta.count - 1, e.focus?.[redo ? 1 : 0] ?? 0))
    // (no slide at all: the first one of an empty deck was taken back)
    return { index, model: meta.count ? await pres.slide(index) : undefined, meta: { ...meta, slides: meta.slides.map((x) => ({ ...x })) } }
  }
  pres.pkg.setPart(e.path, redo ? e.after : e.before)
  if (e.gen) pres.genRestore(e.path, e.gen[redo ? 1 : 0])
  const index = pres.meta.slides.findIndex((s) => s.path === e.path)
  if (index < 0) return null
  return { index, model: await pres.slide(index) }
}

/**
 * Takes a step that holds whole parts back, or makes it again. Relationships and content types are lists other edits
 * write too (a picture put in, a link typed, a chart pasted): only what the step changed in them is taken back or
 * made (`patchList`). A part that goes is kept as it is at that moment for the way back, and with it what only it
 * held up, which edits since may have given it (`parts` grows by those).
 */
async function applyParts(pres: PptxPresentation, parts: PartPatch[], redo: boolean) {
  const pkg = pres.pkg
  const [from, to] = redo ? (['before', 'after'] as const) : (['after', 'before'] as const)
  const lists = parts.filter((p) => isSharedList(p.path))
  const gone = parts.filter((p) => !isSharedList(p.path) && p[to] === null && pkg.has(p.path))
  // what the parts that go lead to now: parts that nothing else may lead to any more, then
  const below: string[] = []
  const lead = async (path: string) => {
    for (const r of (await pkg.rels(path)).values()) if (!r.external) below.push(r.target)
  }
  for (const p of gone) await lead(p.path)
  for (const p of parts) if (!isSharedList(p.path) && p[to] !== null) pkg.setPart(p.path, p[to])
  const goes = new Set(gone.map((p) => p.path))
  const types = '[Content_Types].xml'
  for (const p of lists) {
    if (p.path === types) continue
    if (p[to] === null && goes.has(p.path.replace(/_rels\/([^/]*)\.rels$/, '$1'))) {
      if (pkg.has(p.path)) p[from] = await pkg.text(p.path)
      pkg.setPart(p.path, null)
    } else pkg.setPart(p.path, patchList(pkg.has(p.path) ? await pkg.text(p.path) : null, p[from] as string | null, p[to] as string | null))
  }
  /** takes `p` out, noting what it is now; a picture that something still shows stays */
  const remove = async (p: PartPatch) => {
    if (/^ppt\/media\//.test(p.path) && (await pkg.referenced(p.path))) return false
    p[from] = await snap(pres, p.path)
    p.type = await pkg.contentType(p.path)
    pkg.setPart(p.path, null)
    const rels = relsPathFor(p.path)
    if (pkg.has(rels) && !parts.some((x) => x.path === rels)) {
      parts.push({ path: rels, [from]: await pkg.text(rels), [to]: null } as unknown as PartPatch)
      pkg.setPart(rels, null)
    }
    return true
  }
  for (const p of gone) await remove(p)
  const extra: PartPatch[] = []
  while (below.length) {
    const path = below.pop()!
    if (!pkg.has(path) || (await pkg.referenced(path))) continue
    await lead(path)
    const p = { path, before: null, after: null }
    parts.push(p)
    if (await remove(p)) extra.push(p)
  }
  const list = lists.find((p) => p.path === types)
  if (list) pkg.setPart(types, patchList(await pkg.text(types), list[from] as string, list[to] as string))
  for (const p of extra) if (p.type && !/^ppt\/media\//.test(p.path)) await pkg.setContentType(p.path, null)
  for (const p of parts) {
    if (isSharedList(p.path) || p[to] === null) continue
    const ext = /\.([^./]+)$/.exec(p.path)?.[1]
    if (!p.type || (await pkg.contentType(p.path)) === p.type) continue
    // (a picture's type is that of its extension, as it was put in)
    if (ext && /^ppt\/media\//.test(p.path)) await pkg.ensureDefaultType(ext, p.type)
    else await pkg.setContentType(p.path, p.type)
  }
  // a type the step added for an extension, which a part put in since needs too
  if (list) {
    for (const [, ext, type] of String(list[from]).matchAll(/<Default\s+Extension="([^"]+)"\s+ContentType="([^"]+)"/g)) {
      if (pkg.paths().some((x) => x.toLowerCase().endsWith('.' + ext.toLowerCase()))) await pkg.ensureDefaultType(ext, type)
    }
  }
}

export async function addSlideImage(pres: PptxPresentation, index: number, bytes: Uint8Array, ext: string, svg?: Uint8Array): Promise<string> {
  return slideImageRel(pres, pres.meta.slides[index].path, await addImagePart(pres, bytes, ext, svg))
}

/**
 * Stores an image as a media part of its own; returns its path. `svg`: the picture is an SVG and `bytes` its raster;
 * a shape inserted with the raster gets the SVG beside it (see `svgBlipExt`).
 */
export async function addImagePart(pres: PptxPresentation, bytes: Uint8Array, ext: string, svg?: Uint8Array): Promise<string> {
  const beside = svg && (await addImagePart(pres, svg, 'svg'))
  ext = ext.toLowerCase().replace('jpeg', 'jpg')
  if (!IMG_TYPES[ext]) throw new Error(`Unsupported image type .${ext}`)
  // (the raster of an SVG is named for that SVG too, see `addImage` of docx/writer)
  const path = pres.pkg.contentName('ppt/media', svg ? `image-${hexOf(hash128Bytes(svg), 16)}` : 'image', bytes, ext)
  pres.pkg.setPart(path, bytes)
  await pres.pkg.ensureDefaultType(ext, IMG_TYPES[ext])
  if (beside) pres.svgOf.set(path, beside)
  return path
}

/**
 * The id of the slide's image relationship to the media part `media`: the one it has, or a new one. A relationship id
 * names a relationship of one part: the same picture used on two slides has an id on each, not necessarily the same.
 */
export async function slideImageRel(pres: PptxPresentation, slide: string, media: string): Promise<string> {
  for (const r of (await pres.pkg.rels(slide)).values()) if (!r.external && r.type === IMAGE_REL && r.target === media) return r.id
  const id = await pres.pkg.addRel(slide, IMAGE_REL, media)
  // noted as a deleted shape's: a save drops it when nothing on the slide names it (the insert was undone)
  pres.note(slide, `@${id} ${media}`)
  return id
}

/**
 * A copy of what `shape` of slide `path` (parsed: `nodes`) has of its own: the parts it names that belong to one shape
 * (a chart with its workbook and style, a diagram, an embedded object) are copied, and the copy names those. What was
 * copied is noted, so that a save drops it when the shape is not there (the copy was deleted, or undone); `made` gets
 * the ids of the new relationships.
 */
async function ownParts(pres: PptxPresentation, path: string, nodes: RChild[], shape: RNode, made?: string[]) {
  const prefixes = relPrefixes(serialize(nodes))
  const rels = await pres.pkg.rels(path)
  const parts = new Map<string, string>()
  const renamed = new Map<string, string>()
  const copy = async (id: string): Promise<string | undefined> => {
    const r = rels.get(id)
    if (!r || r.external || !isOwned(r.type) || !pres.pkg.has(r.target)) return
    const to = await pres.pkg.clonePart(r.target, isOwned, parts)
    const now = await pres.pkg.addRel(path, r.type, to)
    renamed.set(id, now)
    // (a diagram's drawing is named by its data, not by the slide: a save drops it with the data, see `prune.ts`)
    if (!r.type.endsWith('/diagramDrawing')) pres.note(path, `@${now} ${to}`)
    made?.push(now)
    return to
  }
  for (const id of relIdsIn(shape, prefixes)) {
    const to = await copy(id)
    if (!to || !rels.get(id)!.type.endsWith('/diagramData')) continue
    // a diagram's drawing is named by its data, by the id the slide has for it
    const data = await pres.pkg.text(to)
    const drawing = /\brelId\s*=\s*["']([^"']+)["']/.exec(data)?.[1]
    if (drawing && rels.get(drawing)?.type.endsWith('/diagramDrawing') && (await copy(drawing))) {
      pres.pkg.setPart(to, data.replace(/(\brelId\s*=\s*["'])[^"']+/, `$1${renamed.get(drawing)}`))
    }
  }
  const rename = (n: RNode) => {
    for (const m of n.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
      const now = prefixes.has(m[1]) ? renamed.get(m[3] ?? m[4] ?? '') : undefined
      if (now) setAttr(n, `${m[1]}:${m[2]}`, now)
    }
    for (const c of n.c) if (isNode(c)) rename(c)
  }
  if (renamed.size) rename(shape)
}

/** whether the line of shape `node` takes a colour from somewhere else than itself: its style, or what it inherits */
async function lined(pres: PptxPresentation, index: number, node: RNode, top: number): Promise<boolean> {
  if (Number(getAttr(kidOf(kidOf(node, 'style'), 'lnRef') ?? node, 'idx') ?? 0)) return true
  return pres.lineColored(index, top)
}

/**
 * The shapes a fill or an outline of `node` is given to: itself, or every shape a group holds. A graphic frame (a table,
 * a chart, a diagram) has none. Of a wrapped shape what the choice says, and, where another branch is the one shown (the
 * Fallback of what is not implemented here, which the model is of: see `targets.ts`), what that one holds as well.
 */
function lookShapes(node: RNode): RNode[] {
  if (local(node.q) === 'AlternateContent') {
    const drawn = takenBranch(node, SLIDE_UNDERSTOOD)?.c.filter(isNode) ?? []
    return [...new Set([...branches(node).slice(0, 1), ...drawn].flatMap(lookShapes))]
  }
  const l = local(node.q)
  if (l === 'sp' || l === 'cxnSp' || l === 'pic') return [node]
  return l === 'grpSp' ? kidsOf(node).flatMap(lookShapes) : []
}

/** gives `shape` the fill or the outline of `op` */
async function setLook(pres: PptxPresentation, index: number, nodes: RChild[], shape: RNode, op: ShapeOp & { op: 'fill' | 'line' }, A: string, P: string) {
  const was = serialize([shape])
  let pr = kidOf(shape, 'spPr')
  if (!pr) {
    pr = el(P + 'spPr')
    shape.c.splice(1, 0, pr)
  }
  if (op.op === 'fill') {
    removeKids(pr, (k) => FILLS.has(k))
    // (a fill of its own takes the place of the slide background's, which PowerPoint would else still show)
    setAttr(shape, 'useBgFill', undefined)
    setOrdered(pr, fillXml(A, op.color), op.color ? 'solidFill' : 'noFill', SPPR_ORDER)
  } else {
    const ln = clone(kidOf(pr, 'ln') ?? el(A + 'ln'))
    if ('color' in op) {
      removeKids(ln, (k) => FILLS.has(k))
      ln.c.unshift(fillXml(A, op.color ?? null))
    } else {
      // a weight or a dash is for a line that is seen: "no line" goes, and a shape that has no outline from anywhere
      // (itself, its style, what it inherits) gets one in the text color
      removeKids(ln, (k) => k === 'noFill')
      if (!ln.c.some((c) => isNode(c) && FILLS.has(local(c.q))) && !(await lined(pres, index, shape, idOf(shape) ?? op.top))) {
        ln.c.unshift(el(A + 'solidFill', {}, [el(A + 'schemeClr', { val: 'tx1' })]))
      }
    }
    if (op.dash !== undefined) {
      removeKids(ln, (k) => k === 'prstDash' || k === 'custDash')
      const at = ln.c.findIndex((c) => isNode(c) && !FILLS.has(local(c.q)))
      ln.c.splice(at < 0 ? ln.c.length : at, 0, el(A + 'prstDash', { val: op.dash }))
    }
    ln.self = !ln.c.length
    if (op.w !== undefined) setAttr(ln, 'w', String(Math.round(op.w * 12700)))
    setOrdered(pr, ln, 'ln', SPPR_ORDER)
  }
  pr.self = false
  if (serialize([shape]) !== was) await pres.dropFallback(pres.meta.slides[index].path, nodes, shape)
}

/** the run settings of a `format` operation: it may come from the room, and only what is a setting is taken */
function runSet(x: PRunSet | undefined): PRunSet | undefined {
  if (!x || typeof x !== 'object') return undefined
  const out: PRunSet = {}
  if (x.clear) return { clear: true }
  for (const k of ['b', 'i', 'u', 'strike'] as const) if (typeof x[k] === 'boolean') out[k] = x[k]
  if (typeof x.sz === 'number' && x.sz >= 1 && x.sz <= 4000) out.sz = x.sz
  for (const k of ['color', 'hl'] as const) if (x[k] === null || typeof x[k] === 'string') out[k] = x[k]
  if (typeof x.font === 'string') out.font = x.font
  if (x.baseline === null || (typeof x.baseline === 'number' && Math.abs(x.baseline) <= 400)) out.baseline = x.baseline
  return out
}

/** the text bodies of a slide as read, by shape id, and by cell of a table */
function textsOf(model: SlideModel): Map<string, TextBody> {
  const out = new Map<string, TextBody>()
  for (const e of model.els) {
    if (e.t === 'shape' && e.sid !== undefined && e.text) out.set(String(e.sid), e.text)
    if (e.t === 'table' && e.sid !== undefined) e.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.text && out.set(`${e.sid} ${ri} ${ci}`, c.text)))
  }
  return out
}

/** the text of the shape `sp`; an empty placeholder PowerPoint wrote without one gets an empty one, to hold what is set on it */
function textOf(sp: RNode, A: string): RNode | undefined {
  const had = kidOf(sp, 'txBody')
  if (had || !kidOf(kidOf(kidOf(sp, 'nvSpPr'), 'nvPr'), 'ph')) return had
  const body = el(prefixOf(sp.q) + 'txBody', {}, [el(A + 'bodyPr'), el(A + 'lstStyle'), el(A + 'p')])
  setOrdered(sp, body, 'txBody', SP_ORDER)
  return body
}

/**
 * Formats every text in `shape` (see the `format` operation). `read`: the slide as read before it, which says how large
 * a run without a size of its own is, and which paragraphs are in a list.
 */
function formatTexts(shape: RNode, op: ShapeOp & { op: 'format' }, read: Map<string, TextBody>, A: string) {
  const set = runSet(op.set)
  const step = op.step === 1 || op.step === -1 ? op.step : undefined
  const { algn, bullet, lnPct, lvlBy } = op.para ?? {}
  const format = (body: RNode, text: TextBody | undefined) => {
    kidsOf(body, 'p').forEach((p, pi) => {
      const seen = text?.paras[pi]
      /** the run properties of `of` (a run, a break, a field), made where there are none */
      const rPrOf = (of: RNode) => {
        let rPr = kidOf(of, 'rPr')
        if (!rPr) {
          rPr = el(A + 'rPr')
          of.c.unshift(rPr)
          of.self = false
        }
        return rPr
      }
      const apply = (rPr: RNode, drawn: number | undefined) => {
        const own = Number(getAttr(rPr, 'sz')) / 100
        const was = drawn ? Math.round((drawn / (text?.fontScale ?? 1)) * 100) / 100 : own || 18
        const now = step ? { ...set, sz: stepSize(was, step) } : set
        if (now) applyPRunSet(rPr, now, A)
        rPr.self = !rPr.c.length
      }
      if (set || step) {
        rawItems(p).forEach((r, k) => {
          // (an equation is left as it is)
          if (/^(r|br|fld)$/.test(local(r.q))) apply(rPrOf(r), seen?.runs[k]?.sz)
        })
        let end = kidOf(p, 'endParaRPr')
        if (!end) {
          end = el(A + 'endParaRPr')
          p.c.push(end)
        }
        apply(end, seen?.endSz)
        p.self = false
      }
      const by = lvlBy === 1 || lvlBy === -1 ? lvlBy : 0
      // (a list switched off where there is none would move the paragraph's margin)
      const list = bullet === 'none' && !seen?.buKind ? undefined : bullet
      if (!algn && !list && !lnPct && !by) return
      let pPr = kidOf(p, 'pPr')
      if (!pPr) {
        pPr = el(A + 'pPr')
        p.c.unshift(pPr)
        p.self = false
      }
      const lvl = by ? Math.max(0, Math.min(8, (Number(getAttr(pPr, 'lvl')) || 0) + by)) : undefined
      applyPPr(pPr, { runs: [], algn: ['left', 'center', 'right', 'justify', 'dist'].includes(algn!) ? algn : undefined, bullet: list, lnPct: typeof lnPct === 'number' && lnPct > 0 && lnPct < 100 ? lnPct : undefined, lvl }, A)
    })
  }
  const visit = (n: RNode, sid: number | undefined) => {
    const l = local(n.q)
    if (l === 'sp') {
      const body = textOf(n, A)
      if (body) format(body, read.get(String(idOf(n))))
      return
    }
    if (l === 'tbl') {
      kidsOf(n, 'tr').forEach((tr, r) =>
        kidsOf(tr, 'tc').forEach((tc, c) => {
          const body = kidOf(tc, 'txBody')
          if (body) format(body, read.get(`${sid} ${r} ${c}`))
        }),
      )
      return
    }
    const own = l === 'graphicFrame' ? idOf(n) : sid
    for (const c of n.c) if (isNode(c) && local(c.q) !== 'Fallback') visit(c, own)
  }
  visit(shape, undefined)
}

/** sets the vertical alignment of table cell `tc`, which is in its properties (after its text, before any extension) */
function anchorCell(tc: RNode, anchor: 't' | 'ctr' | 'b', A: string) {
  let pr = kidOf(tc, 'tcPr')
  // (nothing said is the top)
  if ((getAttr(pr ?? tc, 'anchor') ?? 't') === anchor) return
  if (!pr) {
    pr = el(A + 'tcPr')
    const ext = tc.c.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
    tc.c.splice(ext < 0 ? tc.c.length : ext, 0, pr)
    tc.self = false
  }
  setAttr(pr, 'anchor', anchor)
}

/** `made`: gets the ids of the relationships the operations made */
export async function shapeOps(pres: PptxPresentation, index: number, ops: ShapeOpId[], made?: string[]): Promise<SlideModel> {
  // (a change of layout is an operation of its own)
  const layout = ops.find((o) => o.op === 'layout')
  if (layout) return changeLayout(pres, index, layout.layout, layout.id)
  // (the slide as it is before: what a `format` goes by, and what is sized to its text)
  const was = ops.some((o) => o.op === 'format' || o.op === 'fit' || (o.op === 'xfrm' && o.size)) ? await pres.slide(index) : undefined
  const read = was && textsOf(was)
  const written = new Set<number>()
  let partly = false
  // the copies the duplications of this call made, all copied together, and the new ids of what they were made of
  const copies: RNode[] = []
  const copied: IdMap = new Map()
  // the empty placeholders that stay where a filled one was deleted
  const left: number[] = []
  // the shapes moved or resized, and those of them that stand otherwise than they did
  const moved = new Set<RNode>()
  const changed = new Set<RNode>()
  // the shapes to be sized to their text, once all is done to them, with the box each was given
  const fits: { node: RNode; sid: number; size: TextSize; box?: Box }[] = []
  const model = await editSlide(pres, index, async (nodes, tree, A, P) => {
    const path = pres.meta.slides[index].path
    const rels = await pres.pkg.rels(path)
    let prefixes: Set<string> | undefined
    let places: (Placeholder & { name?: string })[] | undefined
    const taken = () => pres.takenIds(path)
    const find = (top: number) => {
      // (an operation that names no shape names nothing: not the group's header, which has no id of its own either)
      const i = typeof top === 'number' ? tree.c.findIndex((c) => isNode(c) && idOf(c) === top) : -1
      return i >= 0 ? { node: tree.c[i] as RNode, i } : undefined
    }
    for (const op of ops) {
      if (op.op === 'insert') {
        const [id] = allocIds(nodes, op.id, 1, taken())
        const media = op.rid ? (await pres.pkg.rels(path)).get(op.rid)?.target : undefined
        const svg = media ? pres.svgOf.get(media) : undefined
        const xml = shapeXml(op.kind, id, op.box, A, P, await textLang(pres, relOfType(rels, 'slideLayout')?.target), op.text, op.rid, svg ? await slideImageRel(pres, path, svg) : undefined)
        onTop(tree, [parseRaw(xml)[0]])
        continue
      }
      if (op.op === 'group') {
        groupShapes(nodes, tree, op.tops, op.id, taken(), A, P)
        continue
      }
      if (op.op === 'paste') {
        if (!(await pasteShapes(pres, path, nodes, tree, op, op.id, taken(), made))) partly = true
        continue
      }
      if (op.op === 'bg') {
        setBackground(nodes, A, P, op.color)
        continue
      }
      if (op.op === 'anchor' && op.cell) {
        const tc = findCell(nodes, op.sid, op.cell)
        if (tc) anchorCell(tc, op.anchor, A)
        continue
      }
      if (op.op === 'anchor') {
        let body: RNode | undefined
        walkOoxml(tree, (c) => {
          if (body) return true
          if (local(c.q) === 'sp' && Number(getAttr(kidOf(kidOf(c, 'nvSpPr'), 'cNvPr') ?? c, 'id')) === op.sid) body = kidOf(textOf(c, A), 'bodyPr')
        })
        if (body && getAttr(body, 'anchor') !== op.anchor) {
          setAttr(body, 'anchor', op.anchor)
          await pres.dropFallback(path, nodes, body)
        }
        continue
      }
      // (done above, alone)
      if (op.op === 'layout') continue
      const hit = find(op.top)
      if (!hit) continue
      const { node, i } = hit
      switch (op.op) {
        case 'xfrm': {
          moved.add(node)
          const stood = JSON.stringify(branches(node).map(emuBox))
          // every branch of a wrapped shape moves (what is no shape of a kind that has a place is left)
          for (const b of branches(node)) {
            if (b !== node && !/^(sp|cxnSp|pic|grpSp|graphicFrame|contentPart)$/.test(local(b.q))) continue
            let box = op.box
            if (local(b.q) === 'graphicFrame') {
              box = sizeTable(b, box, op.rows)
              await keepDrawnSize(pres.pkg, path, b, emu(Math.max(1, box.w)), emu(Math.max(1, box.h)))
            }
            setXfrm(b, box, A, P)
          }
          if (JSON.stringify(branches(node).map(emuBox)) !== stood) changed.add(node)
          if (op.size) fits.push({ node, sid: op.top, size: op.size, box: op.box })
          break
        }
        case 'delete': {
          const ph = holderFor(tree, node)
          const empty = ph && placeIn((places ??= await layoutHolders(pres, relOfType(rels, 'slideLayout')?.target)), holderOf(ph))
          let noted = pres.deleted.get(path)
          if (!noted) pres.deleted.set(path, (noted = new Set()))
          noteDeleted(node, (prefixes ??= relPrefixes(serialize(nodes))), rels, noted)
          tree.c.splice(i, 1)
          if (!empty) break
          const [id] = allocIds(nodes, op.id, 1, taken())
          tree.c.splice(i, 0, emptied(node, ph, empty.name, id, A, P, await textLang(pres, relOfType(rels, 'slideLayout')?.target)))
          left.push(id)
          break
        }
        case 'order': {
          const shapes = () => tree.c.map((c, k) => (isNode(c) && !/^(nvGrpSpPr|grpSpPr|extLst)$/.test(local(c.q)) ? k : -1)).filter((k) => k >= 0)
          const before = shapes()
          const pos = before.indexOf(i)
          tree.c.splice(i, 1)
          const rest = shapes()
          if (op.to === 'front') tree.c.splice(rest.length ? rest[rest.length - 1] + 1 : tree.c.length, 0, node)
          else if (op.to === 'back') tree.c.splice(rest.length ? rest[0] : tree.c.length, 0, node)
          else {
            // one step: swap with the neighbour shape
            const to = op.to === 'forward' ? Math.min(rest.length, pos + 1) : Math.max(0, pos - 1)
            tree.c.splice(to < rest.length ? rest[to] : rest.length ? rest[rest.length - 1] + 1 : tree.c.length, 0, node)
          }
          break
        }
        case 'duplicate': {
          const copy = clone(node)
          // the copy and what it holds (a group's shapes) get new ids: the copy's is the one the operation carries
          for (const [was, now] of renumber([copy], (n) => allocIds(nodes, op.id, n, taken()))) copied.set(was, now)
          copies.push(copy)
          const dx = op.dx ?? 16
          const dy = op.dy ?? 16
          for (const b of branches(copy)) {
            if (shift(b, dx, dy)) continue
            // a placeholder that takes its place from the layout: the copy says its own, beside that one
            const box = /^(sp|pic)$/.test(local(b.q)) ? await pres.placeOf(index, op.top) : undefined
            if (box) setXfrm(b, { ...box, x: box.x + dx, y: box.y + dy }, A, P)
          }
          await ownParts(pres, path, nodes, copy, made)
          // (over all shapes, as in PowerPoint: what covers the one copied would cover its copy. The copies of several
          // stand to each other as those do, in whose order they are made)
          onTop(tree, [copy])
          break
        }
        case 'fill':
        case 'line':
          // (a wrapped group or shape: the choice is written, and a fallback that is not the one shown goes)
          for (const shape of lookShapes(node)) await setLook(pres, index, nodes, shape, op, A, P)
          break
        case 'ungroup': {
          const id = ungroupShapes(tree, i, A, P)
          if (id === undefined) break
          // (its animations go when the file is saved, as those of a deleted shape)
          let noted = pres.deleted.get(path)
          if (!noted) pres.deleted.set(path, (noted = new Set()))
          noted.add(`#${id}`)
          break
        }
        case 'format': {
          const shape = branches(node)[0]
          if (!shape) break
          const was = serialize([shape])
          formatTexts(shape, op, read!, A)
          if (serialize([shape]) === was) break
          // (a fallback stands around a wrapped shape only: the slide is not gone through for the others)
          if (shape !== node) await pres.dropFallback(path, nodes, shape)
          written.add(op.top)
          break
        }
        case 'fit':
          // (what comes from the room may be anything)
          for (const x of Array.isArray(op.sizes) ? op.sizes : []) if (Array.isArray(x) && x[1]) fits.push({ node, sid: x[0], size: x[1] })
          break
      }
    }
    for (const { node, sid, size, box } of fits) {
      const drawn = box ? { ...was!, els: was!.els.map((e) => (e.t === 'shape' && e.sid === sid ? { ...e, box } : e)) } : was!
      for (const b of branches(node)) {
        const shape = local(b.q) === 'sp' && idOf(b) === sid ? b : findShape([b], sid)
        if (shape) fitToText(nodes, shape, drawn, sid, size)
      }
    }
    rejoin(copies, copied)
    // and their animations, all copied together
    const there = new Set<number>()
    idsIn(tree, there)
    const moving = animationsOf(timingOf(nodes), new Set(copied.keys()), there)
    if (moving.lost) partly = true
    if (moving.timing) {
      retarget(moving.timing, copied)
      addAnimations(nodes, moving.timing)
      noteAnimated(pres, path, timingOf(nodes)!, copied)
    }
    letGo([...moved], (s) => changed.has(s))
  }, written, ops.every((o) => o.op === 'fit'))
  // (said to who pasted: what they copied is not all there; and to who deleted: what the next Delete takes)
  return partly || left.length ? { ...model, ...(partly ? { pasteLeft: true } : {}), ...(left.length ? { left } : {}) } : model
}

// ---------------------------------------------------------------- slides

async function presNodes(pres: PptxPresentation) {
  const nodes = parseRaw(await pres.pkg.text(pres.mainPath))
  const root = rootEl(nodes)!
  const P = prefixOf(root.q)
  let lst = kidOf(root, 'sldIdLst')
  if (!lst) {
    lst = el(P + 'sldIdLst')
    // (after the lists of the masters, the last of them there is)
    let at = 0
    root.c.forEach((c, i) => isNode(c) && /^(sldMaster|notesMaster|handoutMaster)IdLst$/.test(local(c.q)) && (at = i + 1))
    root.c.splice(at, 0, lst)
  }
  return { nodes, root, P, lst }
}

/** Re-reads the slide list from presentation.xml into `pres.meta`. */
async function refreshMeta(pres: PptxPresentation): Promise<PresentationMeta> {
  const rels = await pres.pkg.rels(pres.mainPath)
  const { lst } = await presNodes(pres)
  const slides: PresentationMeta['slides'] = []
  for (const s of kidsOf(lst, 'sldId')) {
    const rel = rels.get(getAttr(s, 'r:id') ?? getAttr(s, 'id', true) ?? '')
    if (rel && pres.pkg.has(rel.target)) slides.push({ index: slides.length, path: rel.target, hidden: false })
  }
  for (const s of slides) Object.assign(s, await slideHead(pres.pkg, s.path))
  pres.meta.slides = slides
  pres.meta.count = slides.length
  return pres.meta
}

/** what each layout is called: asked at every change of the slide in view, and no edit changes a layout */
const layoutNames = new WeakMap<PptxPresentation, Map<string, Promise<LayoutInfo>>>()

function layoutInfo(pres: PptxPresentation, path: string): Promise<LayoutInfo> {
  let known = layoutNames.get(pres)
  if (!known) layoutNames.set(pres, (known = new Map()))
  let info = known.get(path)
  if (!info) {
    info = pres.pkg.text(path).then((xml) => {
      const root = rootEl(parseRaw(xml))
      const name = attrValue(getAttr(kidOf(root, 'cSld') ?? root!, 'name') ?? '')
      const type = (root && getAttr(root, 'type')) || 'cust'
      return { path, name: name || type, type }
    })
    known.set(path, info)
  }
  return info
}

/** the layouts of the master of the layout of slide `refSlide` (without one, of the deck's master), and that layout */
export async function layoutsOf(pres: PptxPresentation, refSlide: string | undefined): Promise<{ layouts: LayoutInfo[]; current?: string }> {
  const current = refSlide ? relOfType(await pres.pkg.rels(refSlide), 'slideLayout')?.target : undefined
  let masterPath = current ? relOfType(await pres.pkg.rels(current), 'slideMaster')?.target : undefined
  if (!masterPath) masterPath = relOfType(await pres.pkg.rels(pres.mainPath), 'slideMaster')?.target
  if (!masterPath) return { layouts: [], current }
  const paths = relsOfType(await pres.pkg.rels(masterPath), 'slideLayout').map((r) => r.target).filter((p) => pres.pkg.has(p))
  // (in the order the master lists them, which is PowerPoint's)
  const master = await pres.pkg.text(masterPath)
  const rels = await pres.pkg.rels(masterPath)
  const listed = [...master.matchAll(/<[\w.-]*:?sldLayoutId\b[^>]*?\s[\w.-]+:id="([^"]+)"/g)].flatMap((m) => rels.get(m[1])?.target ?? [])
  const at = (p: string) => (listed.includes(p) ? listed.indexOf(p) : listed.length)
  paths.sort((x, y) => at(x) - at(y))
  const layouts = await Promise.all(paths.map((path) => layoutInfo(pres, path)))
  return { layouts, current }
}

const LAYOUT_TYPES: Record<string, string[]> = { title: ['title'], content: ['obj', 'txAndObj', 'tx'], blank: ['blank'] }

/** the layout of a new slide after `refSlide`; `want`: a kind or a layout's part, nothing for what PowerPoint takes */
async function pickLayout(pres: PptxPresentation, refSlide: string | undefined, want: string | undefined): Promise<string | undefined> {
  const { layouts, current } = await layoutsOf(pres, refSlide)
  if (want && layouts.some((l) => l.path === want)) return want
  // that of the slide before; a title slide is followed by a slide with a title and content
  if (!want || !Object.hasOwn(LAYOUT_TYPES, want)) {
    const before = layouts.find((l) => l.path === current)
    if (before && before.type !== 'title') return current
    // (the first slide of a deck is a title slide)
    want = refSlide ? 'content' : 'title'
  }
  return layouts.find((l) => LAYOUT_TYPES[want!].includes(l.type))?.path ?? current ?? layouts[0]?.path
}

const phElement = (shape: RNode): RNode | undefined => {
  const nv = shape.c.find((c): c is RNode => isNode(c) && /^nv.*Pr$/.test(local(c.q)))
  return kidOf(kidOf(nv, 'nvPr'), 'ph')
}
const holderOf = (ph: RNode): Placeholder => ({ type: getAttr(ph, 'type'), idx: getAttr(ph, 'idx') })
/** those a new slide does not get, and a change of layout does not add */
const FOOTERS = ['dt', 'ftr', 'sldNum']

/** the placeholders a layout has, with their names */
async function layoutHolders(pres: PptxPresentation, layoutPath: string | undefined): Promise<(Placeholder & { name?: string; box?: Box })[]> {
  if (!layoutPath || !pres.pkg.has(layoutPath)) return []
  const nodes = parseRaw(await pres.pkg.text(layoutPath))
  const tree = kidOf(kidOf(rootEl(nodes), 'cSld'), 'spTree')
  return kidsOf(tree, 'sp').flatMap((sp) => {
    const ph = phElement(sp)
    const nv = kidOf(kidOf(sp, 'nvSpPr'), 'cNvPr')
    return ph ? [{ ...holderOf(ph), name: nv && getAttr(nv, 'name'), box: emuBox(sp) }] : []
  })
}

/**
 * The language new text gets on a slide with the layout `layoutPath`: that of the layout's own text, else of its master's.
 * (Not that of the slides: every copy of a shared document has the same layouts at any moment, but not the same text.)
 */
async function textLang(pres: PptxPresentation, layoutPath: string | undefined): Promise<string> {
  const master = layoutPath && relOfType(await pres.pkg.rels(layoutPath), 'slideMaster')?.target
  for (const path of [layoutPath, master]) {
    if (!path || !pres.pkg.has(path)) continue
    const lang = /<(?:[\w.-]+:)?(?:rPr|endParaRPr)\s(?:[^>]*\s)?lang="([\w-]+)"/.exec(await pres.pkg.text(path))?.[1]
    if (lang) return lang
  }
  return 'en-US'
}

/** an empty placeholder of a slide for the layout's `ph`; `name` as the layout writes it, `lang`: the language of its text */
const emptyHolder = (ph: Placeholder & { name?: string }, id: number, A: string, P: string, lang: string) =>
  `<${P}sp><${P}nvSpPr><${P}cNvPr id="${id}" name="${escAttr(ph.name ?? `Placeholder ${id}`)}"/><${P}cNvSpPr><${A}spLocks noGrp="1"/></${P}cNvSpPr>` +
  `<${P}nvPr><${P}ph${ph.type ? ` type="${escAttr(ph.type)}"` : ''}${ph.idx ? ` idx="${escAttr(ph.idx)}"` : ''}/></${P}nvPr></${P}nvSpPr>` +
  `<${P}spPr/><${P}txBody><${A}bodyPr/><${A}lstStyle/><${A}p><${A}endParaRPr lang="${lang}" dirty="0"/></${A}p></${P}txBody></${P}sp>`

/** the place of a layout that a placeholder of its slide is in, as the slide is drawn (`inheritChain`, parser.ts) */
function placeIn<F extends Placeholder>(places: F[], ph: Placeholder): F | undefined {
  if (ph.idx === NO_PLACE) return undefined
  const kind = (p: Placeholder) => (p.type === 'ctrTitle' ? 'title' : p.type ?? 'obj')
  return (ph.idx === undefined ? undefined : places.find((p) => p.idx === ph.idx)) ?? places.find((p) => kind(p) === kind(ph))
}

/**
 * The `p:ph` of `shape` when an empty placeholder is to stay where it is deleted, as in PowerPoint: the shape holds
 * something, and no other shape of the slide has that place (a copy of it does). A footer, date or number just goes.
 */
function holderFor(tree: RNode, shape: RNode): RNode | undefined {
  const all = branches(shape)
  const ph = all[0] && phElement(all[0])
  if (!ph || all.every(emptyShape)) return undefined
  const of = holderOf(ph)
  if ([...FOOTERS, 'hdr'].includes(of.type ?? '')) return undefined
  const same = (c: RNode | undefined) => {
    const other = c && phElement(c)
    return !!other && getAttr(other, 'type') === of.type && getAttr(other, 'idx') === of.idx
  }
  return tree.c.some((c) => isNode(c) && c !== shape && same(branches(c)[0])) ? undefined : ph
}

/**
 * A copy of `part` to stand outside of `top`, which it is in: it says itself what its prefixes mean that `top`, or what
 * is between the two, declares (a shape pasted from another deck does: `declareAs`)
 */
function apart(top: RNode, part: RNode): RNode {
  const way = (n: RNode): RNode[] | undefined => {
    if (n === part) return []
    for (const c of n.c) {
      const below = isNode(c) ? way(c) : undefined
      if (below) return [n, ...below]
    }
    return undefined
  }
  const out = clone(part)
  const ns: Record<string, string> = Object.assign({}, ...(way(top) ?? []).map((n) => declared([n])))
  declareAs(out, serialize([out]), ns, {})
  return out
}

/**
 * The empty placeholder that stays of `shape`: of a text with its place, look and settings (of one written in two
 * versions, as with an equation, its place); of a picture, table or chart the layout's, which that was put into
 */
function emptied(top: RNode, ph: RNode, name: string | undefined, id: number, A: string, P: string, lang: string): RNode {
  const [shape] = branches(top)
  const own = kidOf(kidOf(shape, 'nvSpPr'), 'cNvPr')
  const out = parseRaw(emptyHolder({ name: (own && getAttr(own, 'name')) ?? name }, id, A, P, lang))[0] as RNode
  const nv = kidOf(kidOf(out, 'nvSpPr'), 'nvPr')!
  nv.c = [apart(top, ph)]
  if (local(shape.q) !== 'sp') return out
  // (written in two versions: the look may be one that only readers of its version know)
  if (shape !== top) {
    const at = emuBox(shape)
    if (at) setXfrm(out, { ...at, x: at.x / EMU_PER_PX, y: at.y / EMU_PER_PX, w: at.w / EMU_PER_PX, h: at.h / EMU_PER_PX }, A, P)
    return out
  }
  const put = (into: RNode, was: RNode | undefined) => {
    const at = was ? into.c.findIndex((c) => isNode(c) && local(c.q) === local(was.q)) : -1
    if (at >= 0) into.c[at] = was!
  }
  const pr = kidOf(shape, 'spPr')
  // (a picture that fills it is what it held; behind a text it is a part of the look, which goes too: with it the
  // placeholder would not be an empty one)
  if (pr && !(pictureFill(shape) && holdsOf(shape, holderOf(ph)) === 'picture')) {
    const look = apart(top, pr)
    removeKids(look, 'blipFill')
    put(out, look)
  }
  const style = kidOf(shape, 'style')
  if (style) out.c.splice(2, 0, apart(top, style))
  const [body, was] = [kidOf(out, 'txBody')!, kidOf(shape, 'txBody')]
  const bodyPr = kidOf(was, 'bodyPr')
  if (bodyPr) {
    const next = apart(top, bodyPr)
    // (what the text was shrunk by to fit)
    const fit = kidOf(next, 'normAutofit')
    if (fit) for (const k of ['fontScale', 'lnSpcReduction']) setAttr(fit, k, undefined)
    put(body, next)
  }
  const styles = kidOf(was, 'lstStyle')
  if (styles) put(body, apart(top, styles))
  return out
}

async function newSlideXml(pres: PptxPresentation, layoutPath: string | undefined): Promise<string> {
  let shapes = ''
  if (layoutPath) {
    let id = 2
    const lang = await textLang(pres, layoutPath)
    for (const ph of await layoutHolders(pres, layoutPath)) if (!FOOTERS.includes(ph.type ?? '')) shapes += emptyHolder(ph, id++, 'a:', 'p:', lang)
  }
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld><p:spTree>` +
    `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    `${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
  )
}

/** whether an empty placeholder is all `shape` is: a shape with no text and no picture of its own */
function emptyShape(shape: RNode): boolean {
  if (local(shape.q) !== 'sp') return false
  let held = !!kidOf(kidOf(shape, 'spPr'), 'blipFill')
  walkOoxml(shape, (c) => {
    const l = local(c.q)
    if (l === 'fld' || l === 'oMath' || (l === 't' && c.c.some((x) => typeof x === 'string' && x.length))) held = true
    return held
  })
  return !held
}

/** the `a:blipFill` of a shape that shows a picture */
const pictureFill = (shape: RNode) => (local(shape.q) === 'pic' ? kidOf(shape, 'blipFill') : kidOf(kidOf(shape, 'spPr'), 'blipFill'))

/** (a picture as the fill of a shape with text, or of a title, is its look: such a shape holds text) */
const holdsOf = (shape: RNode, ph: Placeholder): Holds => {
  const filled = () => !!pictureFill(shape) && ph.type !== 'title' && ph.type !== 'ctrTitle' && !kidsOf(kidOf(shape, 'txBody'), 'p').some((p) => rawItems(p).length)
  return local(shape.q) === 'pic' || ph.type === 'pic' || filled() ? 'picture' : local(shape.q) === 'graphicFrame' ? 'object' : 'text'
}

/**
 * Crops the picture of `shape`, in the frame `from` until now, for the frame `to` (see `cropFor`). Its own width over
 * height is read from its file, else told by the frame it was in.
 */
async function cropPicture(pres: PptxPresentation, path: string, shape: RNode, from: Box, to: Box, A: string): Promise<void> {
  const fill = pictureFill(shape)
  if (!fill || kidOf(fill, 'tile') || !(from.w > 0 && from.h > 0 && to.w > 0 && to.h > 0)) return
  if (Math.abs(from.w / from.h - to.w / to.h) < 1e-3) return
  let rect = kidOf(fill, 'srcRect')
  const crop = ['l', 't', 'r', 'b'].map((k) => (Number(rect && getAttr(rect, k)) || 0) / 100000) as Crop
  const blip = kidOf(fill, 'blip')
  const part = blip && (await pres.pkg.rels(path)).get(getAttr(blip, 'r:embed') ?? '')?.target
  const file = part && pres.pkg.has(part) ? pictureInfo(new Uint8Array(await (await pres.pkg.blob(part)).arrayBuffer())) : null
  const picture = file?.w && file.h ? file.w / file.h : (from.w / (1 - crop[0] - crop[2])) / (from.h / (1 - crop[1] - crop[3]))
  const next = cropFor(crop, picture, to.w / to.h)
  if (!rect) {
    rect = el(A + 'srcRect')
    const at = fill.c.findIndex((c) => isNode(c) && local(c.q) === 'blip')
    fill.c.splice(at + 1, 0, rect)
    fill.self = false
  }
  ;['l', 't', 'r', 'b'].forEach((k, i) => setAttr(rect!, k, Math.round(next[i] * 100000) ? String(Math.round(next[i] * 100000)) : undefined))
}

/** whether a picture in the frame `was` is the whole of a place `to`, and cropped for it */
const fillsPlace = (was: Box | undefined, to: Placeholder) => to.type === 'pic' && !was?.rot

/**
 * The frame of what had a frame of its own (`was`), in the placeholder `place` of a new layout, which is at `to`: a chart,
 * and an upright picture in a picture place, are the whole of it, a table is as wide and keeps its height, and anything else is
 * as large as fits, in the middle.
 */
function frameIn(shape: RNode, was: Box, to: Frame, place: Placeholder): Box {
  // (a turned picture would stand over a place it fills)
  const fill = fillsPlace(was, place) || kidsOf(kidOf(shape, 'graphic')).some((d) => kidOf(d, 'chart'))
  const box = { ...was, x: to.x, y: to.y, w: to.w, h: to.h }
  if (fill) return box
  if (findEl(shape, 'tbl')) return { ...box, h: was.h }
  if (!(was.w > 0 && was.h > 0)) return box
  // (what a turned one takes up)
  const a = ((was.rot ?? 0) * Math.PI) / 180
  const [sin, cos] = [Math.abs(Math.sin(a)), Math.abs(Math.cos(a))]
  const k = Math.min(to.w / (was.w * cos + was.h * sin), to.h / (was.w * sin + was.h * cos))
  const [w, h] = [was.w * k, was.h * k]
  return { ...box, x: to.x + (to.w - w) / 2, y: to.y + (to.h - h) / 2, w, h }
}

/**
 * Gives slide `index` the layout `layout`, as PowerPoint's *Layout* does: its placeholders take the types and numbers of
 * the layout's that match them (`matchHolders`), and with them their places: a text where it says none of its own, a
 * picture, a table or a chart always, unless the layout has the place where it was (`frameIn`; with no frame of its own a
 * picture is cropped for the new one); one with no match keeps its place and what it holds, with a number no place has (`NO_PLACE`),
 * an empty one goes; the layout's others are added, empty.
 */
async function changeLayout(pres: PptxPresentation, index: number, layout: string, want?: unknown): Promise<SlideModel> {
  const info = pres.meta.slides[index]
  if (!info) throw new Error(`No slide #${index}`)
  const path = info.path
  const { layouts, current } = await layoutsOf(pres, path)
  if (!current || current === layout || !layouts.some((l) => l.path === layout)) return pres.slide(index)
  const rp = relsPathFor(path)
  const before = await pres.pkg.text(path)
  const relsBefore = await pres.pkg.text(rp)
  const nodes = parseRaw(before)
  const tree = spTreeOf(nodes)
  const A = aPrefix(nodes)
  const P = prefixOf(tree.q)

  const slide = tree.c.flatMap((top) => {
    if (!isNode(top)) return []
    const all = branches(top)
    const ph = all[0] && phElement(all[0])
    if (!ph) return []
    const [holds, box] = [holdsOf(all[0], holderOf(ph)), emuBox(all[0])]
    const sits = box && holds !== 'text' ? (to: Placeholder, at: Frame) => sameFrame(box, frameIn(all[0], box, at, to)) : undefined
    return [{ top, all, ph: holderOf(ph), holds, empty: all.every(emptyShape), box, sits, to: undefined as Placeholder | undefined, from: undefined as Box | undefined, held: undefined as Box | undefined }]
  })
  const places = await layoutHolders(pres, layout)
  matchHolders(slide, places, await layoutHolders(pres, current)).forEach((to, i) => (slide[i].to = to))
  const free = places.filter((f) => !slide.some((s) => s.to === f))
  // (the frames of the pictures and objects, and of their places, before the layout is another)
  for (const s of slide) {
    if (!s.to || s.holds === 'text') continue
    const own = s.all.map(emuBox).find((b) => b)
    s.from = own ? pxBox(own) : await pres.placeOf(index, idOf(s.top)!)
    // (one that is in no place of its layout was in none before either, whatever the master has)
    if (own && s.ph.idx !== NO_PLACE) s.held = await pres.heldAt(index, idOf(s.top)!)
  }

  let prefixes: Set<string> | undefined
  const rels = await pres.pkg.rels(path)
  for (const s of slide) {
    if (s.to) {
      for (const b of s.all) {
        const ph = phElement(b)
        if (!ph) continue
        setAttr(ph, 'type', s.to.type)
        setAttr(ph, 'idx', s.to.idx)
      }
    } else if (s.empty) {
      let noted = pres.deleted.get(path)
      if (!noted) pres.deleted.set(path, (noted = new Set()))
      noteDeleted(s.top, (prefixes ??= relPrefixes(before)), rels, noted)
      tree.c.splice(tree.c.indexOf(s.top), 1)
    } else {
      // it has no layout to take its place from any more: it says the place it had
      for (const b of s.all) {
        if (!/^(sp|pic)$/.test(local(b.q)) || emuBox(b)) continue
        const box = await pres.placeOf(index, idOf(s.top)!)
        if (box) setXfrm(b, box, A, P)
      }
      // (and takes nothing from a place of the new one that happens to have its number)
      if (s.ph.type !== 'title' && s.ph.type !== 'ctrTitle') for (const b of s.all) if (phElement(b)) setAttr(phElement(b)!, 'idx', NO_PLACE)
    }
  }
  const add = free.filter((f) => !FOOTERS.includes(f.type ?? ''))
  if (add.length) {
    const ids = allocIds(nodes, want, add.length, pres.takenIds(path))
    const lang = await textLang(pres, layout)
    const shapes = add.map((f, i) => parseRaw(emptyHolder(f, ids[i], A, P, lang))[0])
    const ext = tree.c.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
    tree.c.splice(ext < 0 ? tree.c.length : ext, 0, ...shapes)
    tree.self = false
  }

  const gen = serialize(nodes)
  pres.pkg.setPart(path, gen)
  await setLayoutRel(pres, path, layout)
  pres.touched = true
  // the frames of the new layout are known now: what takes one is fitted to it
  let after = gen
  const moved = slide.filter((s) => s.from)
  if (moved.length) {
    for (const s of moved) {
      const to = await pres.heldAt(index, idOf(s.top)!)
      // (what was moved by hand stays there, where the layouts have the same place; nothing goes into a place without a size)
      if (!to || !(to.w > 0 && to.h > 0) || (s.held && samePlace(s.held, to))) continue
      for (const b of s.all) {
        const own = emuBox(b)
        const next = own && frameIn(b, pxBox(own), to, s.to!)
        if (next) setXfrm(b, sizeTable(b, next, undefined), A, P)
        if (!next || fillsPlace(own, s.to!)) await cropPicture(pres, path, b, s.from!, to, A)
      }
    }
    after = serialize(nodes)
    pres.pkg.setPart(path, after)
  }
  await pres.syncText(path)
  // (the slide's relationships change with it: taken back as a change of the slide list is, both parts)
  pres.undoStack.push({
    path: '',
    before: '',
    after: '',
    parts: [{ path, before, after }, { path: rp, before: relsBefore, after: await pres.pkg.text(rp) }],
    focus: [index, index],
  })
  if (pres.undoStack.length > 200) pres.undoStack.shift()
  pres.redoStack = []
  return pres.slide(index)
}

/** points the slide at `layout` */
export async function setLayoutRel(pres: PptxPresentation, slide: string, layout: string) {
  const rp = relsPathFor(slide)
  const nodes = parseRaw(await pres.pkg.text(rp))
  for (const r of kidsOf(rootEl(nodes), 'Relationship')) if (/\/slideLayout$/.test(getAttr(r, 'Type') ?? '')) setAttr(r, 'Target', relativeTarget(dirOf(slide), layout))
  pres.pkg.setPart(rp, serialize(nodes))
}

/** the first element of that local name under `n`, however deep */
function findEl(n: RNode, name: string): RNode | undefined {
  for (const c of kidsOf(n)) {
    if (local(c.q) === name) return c
    const deep = findEl(c, name)
    if (deep) return deep
  }
  return undefined
}

/**
 * The sections of the presentation, after its list of slides changed: a slide that is gone leaves its section, a new
 * or moved one (`placed`, its id) joins the section of the slide before it (of the one after it, when it is the
 * first). Without this a deleted slide stayed in its section, a new one was in none, and a moved one in a section it
 * no longer stood in: PowerPoint asks to repair such a file.
 */
function syncSections(root: RNode, lst: RNode, placed?: string): void {
  const sectionLst = findEl(root, 'sectionLst')
  const sections = sectionLst ? kidsOf(sectionLst, 'section') : []
  if (!sections.length) return
  const order = kidsOf(lst, 'sldId').map((x) => getAttr(x, 'id') ?? '')
  const was = new Map<string, RNode>()
  for (const sec of sections) for (const e of kidsOf(kidOf(sec, 'sldIdLst'), 'sldId')) {
    const id = getAttr(e, 'id')
    if (id && id !== placed && !was.has(id)) was.set(id, sec)
  }
  const of: RNode[] = []
  for (const [k, id] of order.entries()) {
    // (the first slide, new: the section of the first slide that has one)
    of[k] = was.get(id) ?? of[k - 1] ?? order.slice(k + 1).map((x) => was.get(x)).find((x) => x) ?? sections[0]
  }
  for (const sec of sections) {
    const P = prefixOf(sec.q)
    const ids = order.filter((_, k) => of[k] === sec)
    const list = el(P + 'sldIdLst', {}, ids.map((id) => el(P + 'sldId', { id })))
    const old = kidOf(sec, 'sldIdLst')
    if (old) sec.c[sec.c.indexOf(old)] = list
    else sec.c.unshift(list)
    sec.self = false
  }
}

/** an id for a new slide: they go from 256 up to below 2147483648 (`ST_SlideId`); a file may already hold the highest */
function freeSlideId(ids: number[]): number {
  const next = ids.reduce((a, b) => Math.max(a, b), 255) + 1
  if (next < 0x80000000) return next
  const used = new Set(ids)
  let id = 256
  while (used.has(id)) id++
  return id
}

async function insertSlidePart(pres: PptxPresentation, after: number, xml: string, rels: string): Promise<string> {
  const path = pres.pkg.freeName('ppt/slides', 'slide', 'xml')
  pres.pkg.setPart(path, xml)
  pres.pkg.setPart(relsPathFor(path), rels)
  await pres.pkg.setContentType(path, SLIDE_CT)
  const rid = await pres.pkg.addRel(pres.mainPath, SLIDE_REL, path)
  const { nodes, root, P, lst } = await presNodes(pres)
  const id = freeSlideId(kidsOf(lst, 'sldId').map((s) => Number(getAttr(s, 'id') ?? 0)))
  const entry = el(P + 'sldId', { id: String(id), ...relIdAttrs(root, 'id', rid) })
  const items = kidsOf(lst, 'sldId')
  const at = after < 0 ? 0 : lst.c.indexOf(items[Math.min(after, items.length - 1)]) + 1
  lst.c.splice(at, 0, entry)
  lst.self = false
  syncSections(root, lst, String(id))
  pres.pkg.setPart(pres.mainPath, serialize(nodes))
  return path
}

/** the relationship types of what belongs to one slide (or to one chart): a copy of the slide copies them (pictures, layouts, other slides stay shared) */
const OWNED_REL = new Set([
  'chart', 'chartEx', 'chartUserShapes', 'chartStyle', 'chartColorStyle', 'themeOverride', 'package', 'oleObject', 'vmlDrawing', 'tags',
  'diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors', 'diagramDrawing',
])
const isOwned = (type: string) => OWNED_REL.has(type.slice(type.lastIndexOf('/') + 1))

/**
 * Lets go of relationships that are gone, in any part that had them: an element naming one by its id would name a part
 * that is not there. This is where everything that names a slide by a relationship is taken out when the slide goes
 * (Undo puts the parts back as they were):
 * - a link (`a:hlinkClick r:id="rId7" action="ppaction://hlinksldjump"`, on a run, a shape, a picture, an action
 *   button; `hlinkHover`, `hlinkMouseOver`) is removed, the text or the shape stays;
 * - an entry of a list of slides is removed: of the presentation (`p:sldId`), of a custom show and of the outline view
 *   in `viewProps.xml` (`p:sld`, which the schema does not take without its id);
 * - anything else holding the id loses the attribute.
 * Sections and zooms name slides by their number in the list instead (`syncSections`, `zoomsGone`), and the text
 * templates kept of other slides are cleaned when they are used (`dropDeadLinks`). (Not checked against PowerPoint,
 * which is not at hand; it is what a file with no such link or entry looks like.)
 */
async function unlinkIds(pres: PptxPresentation, part: string, ids: string[], slideIds?: Set<string>): Promise<string[]> {
  if (!/\.xml$/i.test(part) || !pres.pkg.has(part)) return []
  const xml = await pres.pkg.text(part)
  // (the prefix of the relationships' namespace is whatever the file declares: `r` in most)
  const prefixes = relPrefixes(xml)
  const gone = new Set(ids)
  const nodes = parseRaw(xml)
  let changed = false
  // a slide zoom to a slide that is gone goes, and with it what only it used (its thumbnail)
  const loose: string[] = []
  if (slideIds) {
    const zooms = zoomsGone(rootEl(nodes)!, slideIds)
    if (zooms.length) {
      const used = new Set<string>()
      for (const z of zooms) relIdsIn(z, prefixes, used)
      removeNodes(rootEl(nodes)!, new Set(zooms))
      const still = relIdsIn(rootEl(nodes)!, prefixes)
      const orphan = [...used].filter((id) => !gone.has(id) && !still.has(id))
      const rels = await pres.pkg.rels(part)
      for (const id of orphan) {
        const r = rels.get(id)
        if (r && !r.external) loose.push(r.target)
      }
      await pres.pkg.removeRels(part, orphan)
      changed = true
    }
  }
  const visit = (n: RNode) => {
    n.c = n.c.filter((c) => {
      if (!isNode(c)) return true
      for (const m of c.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
        if (!prefixes.has(m[1]) || !gone.has(m[3] ?? m[4] ?? '')) continue
        changed = true
        if (/^(hlink\w+|sldId|sld)$/.test(local(c.q))) return false
        setAttr(c, `${m[1]}:${m[2]}`, undefined)
      }
      visit(c)
      return true
    })
  }
  const root = rootEl(nodes)!
  visit(root)
  if (changed) pres.pkg.setPart(part, serialize(nodes))
  return loose
}

function removeNodes(n: RNode, gone: Set<RNode>) {
  n.c = n.c.filter((c) => !(isNode(c) && gone.has(c)))
  for (const c of n.c) if (isNode(c)) removeNodes(c, gone)
}

const findIn = (n: RNode, f: (x: RNode) => boolean): RNode | undefined => {
  for (const c of n.c) {
    if (!isNode(c)) continue
    if (f(c)) return c
    const hit = findIn(c, f)
    if (hit) return hit
  }
  return undefined
}

/**
 * The slide zooms of a slide whose slide is gone (`slideIds`: the ids of the slides there are): PowerPoint writes one as an
 * `mc:AlternateContent`, the zoom (`sldZmObj sldId`) in its Choice and a picture that jumps to the slide in its Fallback.
 * A zoom shows and opens that slide alone: with the slide gone it is nothing to keep, and left it would name a slide
 * there is not. (A section or summary zoom names sections, which stay when their slides go: those keep showing; only
 * the jump of their fallback picture goes, as any link to the slide.)
 */
function zoomsGone(root: RNode, slideIds: Set<string>): RNode[] {
  const out: RNode[] = []
  const walk = (n: RNode) => {
    for (const c of n.c) {
      if (!isNode(c)) continue
      if (local(c.q) === 'AlternateContent') {
        const z = findIn(c, (x) => local(x.q) === 'sldZmObj')
        if (z && !slideIds.has(getAttr(z, 'sldId') ?? '')) {
          out.push(c)
          continue
        }
      }
      walk(c)
    }
  }
  walk(root)
  return out
}

/** the parts the slide zooms of `part` show (their thumbnails): what deleting a slide they lead to may take along */
async function zoomParts(pres: PptxPresentation, part: string): Promise<string[]> {
  if (!/\.xml$/i.test(part) || !pres.pkg.has(part)) return []
  const xml = await pres.pkg.text(part)
  if (!xml.includes('sldZmObj')) return []
  const root = rootEl(parseRaw(xml))!
  const ids = new Set<string>()
  for (const z of zoomsGone(root, new Set())) relIdsIn(z, relPrefixes(xml), ids)
  const rels = await pres.pkg.rels(part)
  return [...ids].flatMap((id) => {
    const r = rels.get(id)
    return r && !r.external ? [r.target] : []
  })
}

/** the text of an XML part, the bytes of any other (a picture, an embedded workbook), null when it is not there */
async function snap(pres: PptxPresentation, path: string): Promise<string | Uint8Array | null> {
  if (!pres.pkg.has(path)) return null
  if (/\.(xml|rels|vml)$/i.test(path)) return pres.pkg.text(path)
  return new Uint8Array(await (await pres.pkg.blob(path)).arrayBuffer())
}
const sameSnap = (a: string | Uint8Array | null, b: string | Uint8Array | null) =>
  a === b || (a instanceof Uint8Array && b instanceof Uint8Array && a.length === b.length && a.every((x, i) => x === b[i]))

/** what deleting a slide removes by itself: the slide, its notes and its comments (the parts it alone held up go with them) */
async function slideRoots(pres: PptxPresentation, slide: string): Promise<string[]> {
  const rels = await pres.pkg.rels(slide)
  const notes = relOfType(rels, 'notesSlide')?.target
  const comments = [...rels.values()].filter((r) => !r.external && isCommentRel(r.type)).map((r) => r.target)
  return [slide, notes, ...comments].filter(Boolean) as string[]
}

/**
 * A slide list edit, undoable: what it touched (the presentation, its relationships and content types, the slide's
 * part and the parts that go with it) is kept as before / after, with the comments it removed.
 */
export async function slideOp(pres: PptxPresentation, op: SlideOp): Promise<PresentationMeta> {
  const src = pres.meta.slides[op.op === 'add' ? -1 : op.op === 'move' ? op.from : op.index]
  const watch = [pres.mainPath, relsPathFor(pres.mainPath), '[Content_Types].xml']
  if (src) {
    watch.push(src.path, relsPathFor(src.path))
    if (op.op === 'delete') {
      // everything the deletion takes with it or rewrites: the notes, the comments, the charts and pictures only this slide used, the slides linking to it
      const plan = await pres.pkg.planRemoval(await slideRoots(pres, src.path))
      for (const p of plan.dropped) watch.push(p, relsPathFor(p))
      for (const r of plan.referrers) {
        watch.push(r.part, relsPathFor(r.part))
        // (a slide zoom to it goes, and the thumbnail it alone showed)
        for (const t of await zoomParts(pres, r.part)) watch.push(t, relsPathFor(t))
      }
    }
  }
  const known = new Set(pres.pkg.paths())
  const before = new Map<string, string | Uint8Array | null>()
  for (const w of new Set(watch)) before.set(w, await snap(pres, w))
  const commentsBefore = pres.comments.list()
  const meta = await applySlideOp(pres, op)
  pres.pruneText()
  // parts the operation created had no text before
  for (const w of pres.pkg.paths()) if (!known.has(w) && !before.has(w)) before.set(w, null)
  const parts: PartPatch[] = []
  for (const [path, was] of before) {
    const now = await snap(pres, path)
    if (!sameSnap(now, was)) parts.push({ path, before: was, after: now })
  }
  if (parts.length) {
    const kept = new Set(pres.comments.list().map((c) => c.id))
    const gone = commentsBefore.filter((c) => !kept.has(c.id))
    // the slide to show after undo / redo
    const focus: [number, number] =
      op.op === 'add' ? [Math.max(0, op.after), Math.max(0, op.after + 1)]
      : op.op === 'duplicate' ? [op.index, (op.after ?? op.index) + 1]
      : op.op === 'delete' ? [op.index, Math.max(0, op.index - 1)]
      : op.op === 'move' ? [op.from, op.to]
      : [op.index, op.index]
    const slideNote = op.op === 'delete' ? noteSlideDeleted(pres.deleted) : undefined
    pres.undoStack.push({ path: '', before: '', after: '', parts, gone: gone.length ? gone : undefined, focus, slideNote })
    if (pres.undoStack.length > 200) pres.undoStack.shift()
    pres.redoStack = []
  }
  return meta
}

async function applySlideOp(pres: PptxPresentation, op: SlideOp): Promise<PresentationMeta> {
  const slides = pres.meta.slides
  pres.touched = true
  switch (op.op) {
    case 'add': {
      const ref = slides[Math.max(0, Math.min(op.after, slides.length - 1))]?.path
      const layout = await pickLayout(pres, ref, op.layout)
      const xml = await newSlideXml(pres, layout)
      const rels = layout
        ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${LAYOUT_REL}" Target="../slideLayouts/${layout.split('/').pop()}"/></Relationships>`
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      await insertSlidePart(pres, op.after, xml, rels)
      break
    }
    case 'duplicate': {
      const src = slides[op.index]
      if (!src) break
      // comments stay with the original slide
      const xml = unlinkedSlide(await pres.pkg.text(src.path))
      const rp = relsPathFor(src.path)
      let rels = pres.pkg.has(rp) ? await pres.pkg.text(rp) : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      // comments stay; the speaker notes are copied with the slide
      const rn = parseRaw(rels)
      const rroot = rootEl(rn)!
      rroot.c = rroot.c.filter((c) => !(isNode(c) && isCommentRel(getAttr(c, 'Type') ?? '')))
      // what only one slide can hold is copied with it: two slides pointing at one chart edit one chart, and PowerPoint repairs the file
      // (pictures, layouts and the slides a link jumps to stay shared)
      const made = new Map<string, string>()
      for (const c of rroot.c) {
        const type = (isNode(c) && getAttr(c, 'Type')) || ''
        if (!isNode(c) || getAttr(c, 'TargetMode') === 'External' || !(isOwned(type) || /\/notesSlide$/.test(type))) continue
        const target = resolvePath(dirOf(src.path), getAttr(c, 'Target') ?? '')
        if (pres.pkg.has(target)) setAttr(c, 'Target', relativeTarget(dirOf(src.path), await pres.pkg.clonePart(target, isOwned, made)))
      }
      rels = serialize(rn)
      const copy = await insertSlidePart(pres, op.after ?? op.index, xml, rels)
      // the copy's notes name the copy as their slide
      const notes = relOfType(await pres.pkg.rels(copy), 'notesSlide')?.target
      if (notes && pres.pkg.has(relsPathFor(notes))) {
        const back = parseRaw(await pres.pkg.text(relsPathFor(notes)))
        for (const r of kidsOf(rootEl(back), 'Relationship')) {
          if (/\/slide$/.test(getAttr(r, 'Type') ?? '')) setAttr(r, 'Target', relativeTarget(dirOf(notes), copy))
        }
        pres.pkg.setPart(relsPathFor(notes), serialize(back))
      }
      // The copy takes nothing of what was deleted from the original: no undo can bring a shape back into it.
      const noted = pres.deleted.get(src.path)
      if (noted) await dropDeleted(pres.pkg, [copy], new Map([[copy, notedOfCopy(noted, await pres.pkg.rels(src.path), await pres.pkg.rels(copy))]]))
      break
    }
    case 'delete': {
      const s = slides[op.index]
      if (!s || slides.length <= 1) break
      const { nodes, root, lst } = await presNodes(pres)
      const rels = await pres.pkg.rels(pres.mainPath)
      const entry = kidsOf(lst, 'sldId').find((x) => rels.get(getAttr(x, 'r:id') ?? '')?.target === s.path)
      if (entry) lst.c.splice(lst.c.indexOf(entry), 1)
      syncSections(root, lst)
      pres.pkg.setPart(pres.mainPath, serialize(nodes))
      // its comments go with it
      const roots = await slideRoots(pres, s.path)
      for (const t of pres.comments.threads()) {
        const a = t.root.at
        if (!a || !('slide' in a) || a.slide !== s.path) continue
        for (const r of t.replies) pres.comments.set(r.id, null)
        pres.comments.set(t.root.id, null)
      }
      // the slide and what only it held up (its notes and comments, the chart and its workbook, pictures no other slide shows) go, with
      // every relationship that led to it: from the presentation, and from the slides that link to it
      const plan = await pres.pkg.removeParts(roots)
      const slideIds = new Set(kidsOf(lst, 'sldId').map((x) => getAttr(x, 'id') ?? ''))
      const loose = new Set<string>()
      for (const r of plan.referrers) for (const t of await unlinkIds(pres, r.part, r.ids, slideIds)) loose.add(t)
      // what the zooms that went alone showed (a thumbnail another slide's zoom shows stays)
      for (const t of loose) if (pres.pkg.has(t) && !(await pres.pkg.referenced(t))) await pres.pkg.removeParts([t])
      break
    }
    case 'move': {
      const { nodes, root, lst } = await presNodes(pres)
      const items = kidsOf(lst, 'sldId')
      const item = items[op.from]
      if (!item || op.to < 0 || op.to >= items.length) break
      lst.c.splice(lst.c.indexOf(item), 1)
      const rest = kidsOf(lst, 'sldId')
      const at = op.to >= rest.length ? lst.c.length : lst.c.indexOf(rest[op.to])
      lst.c.splice(at, 0, item)
      syncSections(root, lst, getAttr(item, 'id'))
      pres.pkg.setPart(pres.mainPath, serialize(nodes))
      break
    }
    case 'hide': {
      const s = slides[op.index]
      if (!s) break
      const nodes = parseRaw(await pres.pkg.text(s.path))
      setAttr(rootEl(nodes)!, 'show', op.hidden ? '0' : undefined)
      pres.pkg.setPart(s.path, serialize(nodes))
      break
    }
  }
  return refreshMeta(pres)
}
