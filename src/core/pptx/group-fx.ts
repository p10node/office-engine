/**
 * The effects of a group (`grpSpPr/effectLst`) fall on what it shows as one picture: its elements stand one after
 * another in the slide's list, each saying which groups with effects hold it, and screen and PDF draw them together.
 * As in PowerPoint, the shadows of what is in the group, and charts, are no part of its shadow and its glow.
 */
import type { Box, GroupFx, SlideEl } from './types'

/** `els` as runs: those of one group at `depth` together, the others alone */
export function groupRuns(els: SlideEl[], depth: number): { fx?: GroupFx; from: number; to: number }[] {
  const out: { fx?: GroupFx; from: number; to: number }[] = []
  for (let from = 0, to = 1; from < els.length; from = to, to = from + 1) {
    const fx = els[from].grpFx?.[depth]
    while (fx && els[to]?.grpFx?.[depth]?.key === fx.key) to++
    out.push({ fx, from, to })
  }
  return out
}

/** the box around what `els` show, turned ones as they stand; itself turned by `rot` */
export function boundsOf(els: SlideEl[], rot = 0): Box {
  const own = (rot * Math.PI) / 180
  const [ox, oy] = [Math.cos(own), Math.sin(own)]
  let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity]
  for (const e of els) {
    if (e.t === 'shape' && e.unseen) continue
    const { x, y, w, h } = e.box
    const r = (((e.box.rot ?? 0) - rot) * Math.PI) / 180
    const [cos, sin] = [Math.abs(Math.cos(r)), Math.abs(Math.sin(r))]
    const [hw, hh] = [(w * cos + h * sin) / 2, (w * sin + h * cos) / 2]
    // (the middle, along the sides of the turned box)
    const [mx, my] = [x + w / 2, y + h / 2]
    const [cx, cy] = [mx * ox + my * oy, my * ox - mx * oy]
    x0 = Math.min(x0, cx - hw)
    y0 = Math.min(y0, cy - hh)
    x1 = Math.max(x1, cx + hw)
    y1 = Math.max(y1, cy + hh)
  }
  if (x1 < x0) return { x: 0, y: 0, w: 0, h: 0 }
  const [w, h] = [x1 - x0, y1 - y0]
  if (!rot) return { x: x0, y: y0, w, h }
  const [mx, my] = [(x0 + x1) / 2, (y0 + y1) / 2]
  return { x: mx * ox - my * oy - w / 2, y: mx * oy + my * ox - h / 2, w, h, rot }
}

/** takes from `el` the shadows PowerPoint does not draw in a group with soft edges: its own, and those of groups in that one */
export function unshadow<T extends SlideEl>(el: T): T {
  if ('shadow' in el) delete el.shadow
  if (el.grpFx) el.grpFx = unshaded(el.grpFx)
  return el
}

const unshaded = (fx: GroupFx[]): GroupFx[] => fx.flatMap(({ shadow: _, ...g }) => (g.effects ? [g] : []))

/** the shapes `els` of SmartArt, which may be drawn in several places, as the groups with effects around this one have them */
export const diagramIn = (grpFx: GroupFx[] | undefined, els: SlideEl[]): SlideEl[] => (grpFx?.some((g) => g.effects?.soft) ? els.map((e) => unshadow({ ...e })) : els)

/** whether something in `els`, `depth` groups with effects in, is not to be in the shadow and the glow of the group around them */
export function apartIn(els: SlideEl[], depth: number): boolean {
  return els.some((e) => e.t === 'chart' || ('shadow' in e && e.shadow) || (e.t === 'diagram' && apartIn(e.els, 0)) || e.grpFx?.slice(depth).some((g) => g.shadow))
}

/** `els`, `depth` groups with effects in, as the shadow and the glow of the group around them are made of them. They name no element of the slide. The same for the same, so that a key typed draws again only what it changed */
export function castEls(els: SlideEl[], depth: number): SlideEl[] {
  return els.flatMap((e) => {
    if (e.t === 'chart') return []
    const made = casts.get(e) ?? []
    casts.set(e, made)
    if (made[depth]) return [made[depth]]
    const el: SlideEl = { ...e, top: undefined, action: undefined, alt: undefined, grpFx: unshaded(e.grpFx?.slice(depth) ?? []) }
    if ('sid' in el) el.sid = undefined
    if ('shadow' in el) el.shadow = undefined
    if (el.t === 'diagram') el.els = castEls(el.els, 0)
    return [(made[depth] = el)]
  })
}

/** what `castEls` made of an element, by depth */
const casts = new WeakMap<SlideEl, SlideEl[]>()
