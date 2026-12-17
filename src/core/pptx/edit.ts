/**
 * PPTX structural editing: shape geometry/fill/order, inserts, and slide list operations.
 * Works on the raw slide XML so everything not touched is preserved.
 */
import { officeHex } from '../color'
import { dirOf, relOfType, relativeTarget, relsPathFor, relsOfType, resolvePath } from '../opc'
import {
  clone, el, getAttr, relIdAttrs, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, walkOoxml,
  escAttr, escText, type RChild, type RNode,
} from '../raw'
import { EMU_PER_PX } from '../units'
import { slideHidden, type PartPatch, type PptxPresentation } from './parser'
import { isCommentRel, unlinkedSlide } from './comments'
import type { Box, PresentationMeta, ShapeOp, SlideModel, SlideOp } from './types'
import { dict } from '../dict'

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

export function idOf(n: RNode): number | undefined {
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

/** the ids (`cNvPr@id`) a slide uses */
function usedIds(nodes: RChild[]): Set<number> {
  const used = new Set<number>()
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
 */
function allocIds(nodes: RChild[], want: unknown, n: number): number[] {
  const used = usedIds(nodes)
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
  let id = maxId(nodes)
  while (out.length < n) out.push(++id)
  return out
}

/** a shape operation as shared in a room: an insert or a duplicate carries the id its creator chose (`newShapeId`) */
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
  if (l === 'graphicFrame') host = node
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
  put('ext', { cx: emu(Math.max(1, box.w)), cy: emu(Math.max(1, box.h)) })
  setAttr(x, 'rot', box.rot ? String(Math.round((((box.rot % 360) + 360) % 360) * 60000)) : undefined)
  if (box.flipH !== undefined) setAttr(x, 'flipH', box.flipH ? '1' : undefined)
  if (box.flipV !== undefined) setAttr(x, 'flipV', box.flipV ? '1' : undefined)
  x.self = false
  host.self = false
}

function fillXml(A: string, color: string | null) {
  const hex = officeHex(color)
  return hex ? el(A + 'solidFill', {}, [el(A + 'srgbClr', { val: hex })]) : el(A + 'noFill')
}

function shapeXml(kind: string, id: number, box: Box, A: string, P: string, text?: string, rid?: string): string {
  const off = `<${A}off x="${emu(box.x)}" y="${emu(box.y)}"/><${A}ext cx="${emu(box.w)}" cy="${emu(box.h)}"/>`
  if (kind === 'image') {
    return (
      `<${P}pic><${P}nvPicPr><${P}cNvPr id="${id}" name="Picture ${id}"/><${P}cNvPicPr><${A}picLocks noChangeAspect="1"/></${P}cNvPicPr><${P}nvPr/></${P}nvPicPr>` +
      `<${P}blipFill><${A}blip r:embed="${escAttr(rid ?? '')}"/><${A}stretch><${A}fillRect/></${A}stretch></${P}blipFill>` +
      `<${P}spPr><${A}xfrm>${off}</${A}xfrm><${A}prstGeom prst="rect"><${A}avLst/></${A}prstGeom></${P}spPr></${P}pic>`
    )
  }
  const para = (t: string) => `<${A}p><${A}r><${A}rPr lang="en-US" dirty="0"/><${A}t>${escText(t)}</${A}t></${A}r></${A}p>`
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
    `<${P}txBody><${A}bodyPr rtlCol="0" anchor="ctr"/><${A}lstStyle/><${A}p><${A}pPr algn="ctr"/>${text ? `<${A}r><${A}rPr lang="en-US" dirty="0"/><${A}t>${escText(text)}</${A}t></${A}r>` : ''}<${A}endParaRPr lang="en-US" dirty="0"/></${A}p></${P}txBody></${P}sp>`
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

async function editSlide(pres: PptxPresentation, index: number, fn: (nodes: RChild[], tree: RNode, A: string, P: string) => void | Promise<void>): Promise<SlideModel> {
  const info = pres.meta.slides[index]
  if (!info) throw new Error(`No slide #${index}`)
  const before = await pres.pkg.text(info.path)
  const nodes = parseRaw(before)
  const tree = spTreeOf(nodes)
  await fn(nodes, tree, aPrefix(nodes), prefixOf(tree.q))
  const after = serialize(nodes)
  pres.pkg.setPart(info.path, after)
  pres.touched = true
  if (after !== before) {
    pres.undoStack.push({ path: info.path, before, after })
    if (pres.undoStack.length > 200) pres.undoStack.shift()
    pres.redoStack = []
  }
  return pres.slide(index)
}

/** undoes / redoes the last edit (a shape edit, or a change of the slide list); returns the slide shown and its model */
export async function undoShapes(pres: PptxPresentation, redo = false): Promise<{ index: number; model: SlideModel; meta?: PresentationMeta } | null> {
  const e = (redo ? pres.redoStack : pres.undoStack).pop()
  if (!e) return null
  ;(redo ? pres.undoStack : pres.redoStack).push(e)
  pres.touched = true
  if (e.parts) {
    for (const x of e.parts) pres.pkg.setPart(x.path, redo ? x.after : x.before)
    // the comments of a deleted slide come back with it (and go again on redo)
    for (const c of e.gone ?? []) pres.comments.set(c.id, redo ? null : c)
    const meta = await refreshMeta(pres)
    pres.pruneText()
    const index = Math.max(0, Math.min(meta.count - 1, e.focus?.[redo ? 1 : 0] ?? 0))
    return { index, model: await pres.slide(index), meta: { ...meta, slides: meta.slides.map((x) => ({ ...x })) } }
  }
  pres.pkg.setPart(e.path, redo ? e.after : e.before)
  if (e.gen) pres.genRestore(e.path, e.gen[redo ? 1 : 0])
  const index = pres.meta.slides.findIndex((s) => s.path === e.path)
  if (index < 0) return null
  return { index, model: await pres.slide(index) }
}

export async function addSlideImage(pres: PptxPresentation, index: number, bytes: Uint8Array, ext: string): Promise<string> {
  return slideImageRel(pres, pres.meta.slides[index].path, await addImagePart(pres, bytes, ext))
}

/** stores an image as a media part of its own; returns its path */
export async function addImagePart(pres: PptxPresentation, bytes: Uint8Array, ext: string): Promise<string> {
  ext = ext.toLowerCase().replace('jpeg', 'jpg')
  if (!IMG_TYPES[ext]) throw new Error(`Unsupported image type .${ext}`)
  const path = pres.pkg.putContent('ppt/media', 'image', bytes, ext)
  await pres.pkg.ensureDefaultType(ext, IMG_TYPES[ext])
  return path
}

/**
 * The id of the slide's image relationship to the media part `media`: the one it has, or a new one. A relationship id
 * names a relationship of one part: the same picture used on two slides has an id on each, not necessarily the same.
 */
export async function slideImageRel(pres: PptxPresentation, slide: string, media: string): Promise<string> {
  for (const r of (await pres.pkg.rels(slide)).values()) if (!r.external && r.type === IMAGE_REL && r.target === media) return r.id
  return pres.pkg.addRel(slide, IMAGE_REL, media)
}

export function shapeOps(pres: PptxPresentation, index: number, ops: ShapeOpId[]): Promise<SlideModel> {
  return editSlide(pres, index, (nodes, tree, A, P) => {
    const find = (top: number) => {
      const i = tree.c.findIndex((c) => isNode(c) && idOf(c) === top)
      return i >= 0 ? { node: tree.c[i] as RNode, i } : undefined
    }
    for (const op of ops) {
      if (op.op === 'insert') {
        const [id] = allocIds(nodes, op.id, 1)
        const xml = shapeXml(op.kind, id, op.box, A, P, op.text, op.rid)
        tree.c.push(parseRaw(xml)[0])
        continue
      }
      if (op.op === 'bg') {
        setBackground(nodes, A, P, op.color)
        continue
      }
      if (op.op === 'anchor') {
        let body: RNode | undefined
        walkOoxml(tree, (c) => {
          if (body) return true
          if (local(c.q) === 'sp' && Number(getAttr(kidOf(kidOf(c, 'nvSpPr'), 'cNvPr') ?? c, 'id')) === op.sid) body = kidOf(kidOf(c, 'txBody'), 'bodyPr')
        })
        if (body) setAttr(body, 'anchor', op.anchor)
        continue
      }
      const hit = find(op.top)
      if (!hit) continue
      const { node, i } = hit
      switch (op.op) {
        case 'xfrm':
          setXfrm(node, op.box, A, P)
          break
        case 'delete':
          tree.c.splice(i, 1)
          break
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
          const pr: RNode[] = []
          walkOoxml(copy, (c) => {
            if (local(c.q) === 'cNvPr') pr.push(c)
          })
          const ids = allocIds(nodes, op.id, pr.length)
          pr.forEach((c, k) => setAttr(c, 'id', String(ids[k])))
          const off = (() => {
            let o: RNode | undefined
            walkOoxml(copy, (c) => {
              if (!o && local(c.q) === 'off') o = c
              return !!o
            })
            return o
          })()
          if (off) {
            setAttr(off, 'x', String(Number(getAttr(off, 'x') ?? 0) + Math.round((op.dx ?? 16) * EMU_PER_PX)))
            setAttr(off, 'y', String(Number(getAttr(off, 'y') ?? 0) + Math.round((op.dy ?? 16) * EMU_PER_PX)))
          }
          tree.c.splice(i + 1, 0, copy)
          break
        }
        case 'fill':
        case 'line': {
          const l = local(node.q)
          if (l !== 'sp' && l !== 'cxnSp' && l !== 'pic') break
          let pr = kidOf(node, 'spPr')
          if (!pr) {
            pr = el(P + 'spPr')
            node.c.splice(1, 0, pr)
          }
          if (op.op === 'fill') {
            removeKids(pr, (k) => FILLS.has(k))
            setOrdered(pr, fillXml(A, op.color), op.color ? 'solidFill' : 'noFill', SPPR_ORDER)
          } else {
            const ln = clone(kidOf(pr, 'ln') ?? el(A + 'ln'))
            if ('color' in op) {
              removeKids(ln, (k) => FILLS.has(k))
              ln.c.unshift(fillXml(A, op.color ?? null))
            } else if (!ln.c.some((c) => isNode(c) && FILLS.has(local(c.q)))) {
              // weight / dash on a shape whose outline comes from its style: make it visible
              ln.c.unshift(el(A + 'solidFill', {}, [el(A + 'schemeClr', { val: 'tx1' })]))
            }
            if (op.dash !== undefined) {
              removeKids(ln, (k) => k === 'prstDash' || k === 'custDash')
              const at = ln.c.findIndex((c) => isNode(c) && !FILLS.has(local(c.q)))
              ln.c.splice(at < 0 ? ln.c.length : at, 0, el(A + 'prstDash', { val: op.dash }))
            }
            ln.self = false
            if (op.w !== undefined) setAttr(ln, 'w', String(Math.round(op.w * 12700)))
            setOrdered(pr, ln, 'ln', SPPR_ORDER)
          }
          pr.self = false
          break
        }
      }
    }
  })
}

// ---------------------------------------------------------------- slides

async function presNodes(pres: PptxPresentation) {
  const nodes = parseRaw(await pres.pkg.text(pres.mainPath))
  const root = rootEl(nodes)!
  const P = prefixOf(root.q)
  let lst = kidOf(root, 'sldIdLst')
  if (!lst) {
    lst = el(P + 'sldIdLst')
    const at = root.c.findIndex((c) => isNode(c) && local(c.q) === 'sldMasterIdLst')
    root.c.splice(at + 1, 0, lst)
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
  for (const s of slides) s.hidden = await slideHidden(pres.pkg, s.path)
  pres.meta.slides = slides
  pres.meta.count = slides.length
  return pres.meta
}

async function pickLayout(pres: PptxPresentation, refSlide: string | undefined, want: string): Promise<string | undefined> {
  const ref = refSlide ? relOfType(await pres.pkg.rels(refSlide), 'slideLayout')?.target : undefined
  let masterPath = ref ? relOfType(await pres.pkg.rels(ref), 'slideMaster')?.target : undefined
  if (!masterPath) masterPath = relOfType(await pres.pkg.rels(pres.mainPath), 'slideMaster')?.target
  if (!masterPath) return ref
  const layouts = relsOfType(await pres.pkg.rels(masterPath), 'slideLayout').map((r) => r.target)
  const types = await Promise.all(layouts.map(async (l) => /<[\w:]*sldLayout\b[^>]*\stype="([^"]+)"/.exec((await pres.pkg.text(l)).slice(0, 800))?.[1]))
  const want2 = want === 'title' ? ['title'] : want === 'blank' ? ['blank'] : ['obj', 'txAndObj', 'tx']
  const i = types.findIndex((t) => t && want2.includes(t))
  return i >= 0 ? layouts[i] : ref ?? layouts[0]
}

async function newSlideXml(pres: PptxPresentation, layoutPath: string | undefined): Promise<string> {
  let shapes = ''
  if (layoutPath) {
    const nodes = parseRaw(await pres.pkg.text(layoutPath))
    const tree = kidOf(kidOf(rootEl(nodes), 'cSld'), 'spTree')
    let id = 2
    for (const sp of kidsOf(tree, 'sp')) {
      const ph = kidOf(kidOf(kidOf(sp, 'nvSpPr'), 'nvPr'), 'ph')
      if (!ph) continue
      const type = getAttr(ph, 'type')
      if (type && ['dt', 'ftr', 'sldNum'].includes(type)) continue
      const name = getAttr(kidOf(kidOf(sp, 'nvSpPr'), 'cNvPr') ?? sp, 'name') ?? `Placeholder ${id}`
      const phXml = `<p:ph${type ? ` type="${escAttr(type)}"` : ''}${getAttr(ph, 'idx') ? ` idx="${escAttr(getAttr(ph, 'idx')!)}"` : ''}/>`
      shapes +=
        `<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="${escAttr(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>` +
        `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`
    }
  }
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld><p:spTree>` +
    `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    `${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
  )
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

async function insertSlidePart(pres: PptxPresentation, after: number, xml: string, rels: string): Promise<void> {
  const path = pres.pkg.freeName('ppt/slides', 'slide', 'xml')
  pres.pkg.setPart(path, xml)
  pres.pkg.setPart(relsPathFor(path), rels)
  await pres.pkg.setContentType(path, SLIDE_CT)
  const rid = await pres.pkg.addRel(pres.mainPath, SLIDE_REL, path)
  const { nodes, root, P, lst } = await presNodes(pres)
  const ids = kidsOf(lst, 'sldId').map((s) => Number(getAttr(s, 'id') ?? 0))
  const id = Math.max(255, ...ids) + 1
  const entry = el(P + 'sldId', { id: String(id), ...relIdAttrs(root, 'id', rid) })
  const items = kidsOf(lst, 'sldId')
  const at = after < 0 ? 0 : lst.c.indexOf(items[Math.min(after, items.length - 1)]) + 1
  lst.c.splice(at, 0, entry)
  lst.self = false
  syncSections(root, lst, String(id))
  pres.pkg.setPart(pres.mainPath, serialize(nodes))
}

/** the relationship types of what belongs to one slide (or to one chart): a copy of the slide copies them (pictures, layouts, other slides stay shared) */
const OWNED_REL = new Set([
  'chart', 'chartUserShapes', 'chartStyle', 'chartColorStyle', 'themeOverride', 'package', 'oleObject', 'vmlDrawing', 'tags',
  'diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors', 'diagramDrawing',
])
const isOwned = (type: string) => OWNED_REL.has(type.slice(type.lastIndexOf('/') + 1))

/**
 * Lets go of relationships that are gone: an element naming one by its id would name a part that is not there. A link
 * (`a:hlinkClick r:id="rId7" action="ppaction://hlinksldjump"`, on a run or on a shape) to a deleted slide is removed,
 * the text or the shape stays: a jump with no slide to go to is not a link PowerPoint opens, and the id of the removed
 * relationship would have it ask to repair the file. (Not checked against PowerPoint, which is not at hand; it is what a
 * file with no such link looks like.) Anything else holding the id loses the attribute.
 */
async function unlinkIds(pres: PptxPresentation, part: string, ids: string[], slideIds?: Set<string>): Promise<string[]> {
  if (!/\.xml$/i.test(part) || !pres.pkg.has(part)) return []
  const xml = await pres.pkg.text(part)
  // (the prefix of the relationships' namespace is whatever the file declares: `r` in most)
  const prefixes = relPrefixes(xml)
  if (!prefixes.size) return []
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
        if (/^(hlink\w+|sldId)$/.test(local(c.q))) return false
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

/** the prefixes `xml` declares for the relationships' namespace */
const relPrefixes = (xml: string) =>
  new Set([...xml.matchAll(/xmlns:([\w.-]+)\s*=\s*["']http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships["']/g)].map((m) => m[1]))

/** the relationship ids `n` and what is below it name (attributes in the relationships' namespace) */
function relIdsIn(n: RNode, prefixes: Set<string>, out = new Set<string>()): Set<string> {
  for (const m of n.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (prefixes.has(m[1])) out.add(m[3] ?? m[4] ?? '')
  for (const c of n.c) if (isNode(c)) relIdsIn(c, prefixes, out)
  return out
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
      : op.op === 'duplicate' ? [op.index, op.index + 1]
      : op.op === 'delete' ? [op.index, Math.max(0, op.index - 1)]
      : op.op === 'move' ? [op.from, op.to]
      : [op.index, op.index]
    pres.undoStack.push({ path: '', before: '', after: '', parts, gone: gone.length ? gone : undefined, focus })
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
      const layout = await pickLayout(pres, ref, op.layout ?? 'content')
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
      // notes belong to the original slide only
      const rn = parseRaw(rels)
      const rroot = rootEl(rn)!
      rroot.c = rroot.c.filter((c) => !(isNode(c) && (/notesSlide$/.test(getAttr(c, 'Type') ?? '') || isCommentRel(getAttr(c, 'Type') ?? ''))))
      // A picture the slide points at and does not show is not the copy's. In a room the bytes of a picture come
      // before its shape (an operation each), and the copy that sends them has the relationship while the others do
      // not yet: a slide copied meanwhile is copied from what it shows, the same everywhere.
      const shown = (id: string) => xml.includes(`"${id}"`) || xml.includes(`'${id}'`)
      rroot.c = rroot.c.filter((c) => !(isNode(c) && getAttr(c, 'Type') === IMAGE_REL && getAttr(c, 'TargetMode') !== 'External' && !shown(getAttr(c, 'Id') ?? '')))
      // what only one slide can hold is copied with it: two slides pointing at one chart edit one chart, and PowerPoint repairs the file
      // (pictures, layouts and the slides a link jumps to stay shared)
      const made = new Map<string, string>()
      for (const c of rroot.c) {
        if (!isNode(c) || getAttr(c, 'TargetMode') === 'External' || !isOwned(getAttr(c, 'Type') ?? '')) continue
        const target = resolvePath(dirOf(src.path), getAttr(c, 'Target') ?? '')
        if (pres.pkg.has(target)) setAttr(c, 'Target', relativeTarget(dirOf(src.path), await pres.pkg.clonePart(target, isOwned, made)))
      }
      rels = serialize(rn)
      await insertSlidePart(pres, op.index, xml, rels)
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
      // a custom show names its slides by their relationship, which goes with the slide
      for (const show of kidsOf(kidOf(root, 'custShowLst'), 'custShow')) {
        const list = kidOf(show, 'sldLst')
        if (list) list.c = list.c.filter((c) => !(isNode(c) && rels.get(getAttr(c, 'r:id') ?? '')?.target === s.path))
      }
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
