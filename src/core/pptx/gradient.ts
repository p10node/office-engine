/**
 * What is made of a gradient of a drawing (`Gradient`): the paint of a box for a page (a shading of a PDF) and for the
 * lines on the screen, and the CSS of a fill or of text. One geometry for all of them, as PowerPoint draws it.
 */
import { cssColor } from '../color'
import { cssRgb, gradientDef, mixed, ringsSvg, type GradientPaint } from '../draw/gradient'
import { parseColor } from '../draw/path'
import type { Stop } from '../draw/types'
import { rectGradientSvg } from './paint'
import type { Gradient } from './types'

type Area = { x: number; y: number; w: number; h: number }

/** the color stops as colors, in order; those that are no color are left out */
export const stopsOf = (g: Gradient): Stop[] => g.stops.flatMap(({ at, c }) => ((color) => (color && Number.isFinite(at) ? [{ at, color }] : []))(parseColor(c)))

/**
 * A gradient that is as see-through everywhere: how much (`a`), and itself with nothing seen through it. What is drawn of
 * more than one piece with it is drawn so, and made see-through as a whole. Undefined for any other.
 */
export function evenly(g: Gradient | undefined): { a: number; grad: Gradient } | undefined {
  const stops = g ? stopsOf(g) : []
  const a = stops[0]?.color.a ?? 1
  if (a >= 1 || stops.some((s) => s.color.a !== a)) return undefined
  return { a, grad: { ...g!, stops: stops.map(({ at, color }) => ({ at, c: cssRgb(color) })) } }
}

/** a gradient along the four sides of its box: no circles */
export const isRect = (g: Gradient): boolean => g.path?.kind === 'rect'

/** where the first color sits, and the circle where the last is reached, in parts of the box: its middle, and its box */
function circleOf(path: NonNullable<Gradient['path']>) {
  const [l, t, r, b] = path.to
  const [tl, tt, tr, tb] = path.tile ?? [0, 0, 0, 0]
  return { fx: (l + 1 - r) / 2, fy: (t + 1 - b) / 2, cx: (tl + 1 - tr) / 2, cy: (tt + 1 - tb) / 2, w: Math.abs(1 - tl - tr), h: Math.abs(1 - tt - tb) }
}

/**
 * The gradient over `box`. A straight one is as long as the box is across in its direction. A round one goes from the
 * middle of the rectangle `path.to` to the circle through the corners of the box (of the rectangle `path.tile`, where
 * there is one), whatever `kind` it is; the sides of a `rect` are for the painters of fills (see `rectGradient`).
 */
export function gradientPaint(g: Gradient, box: Area): GradientPaint | null {
  const stops = stopsOf(g)
  if (!stops.length) return null
  if (!g.path) {
    const a = ((g.ang ?? 0) * Math.PI) / 180
    const [dx, dy] = [Math.cos(a), Math.sin(a)]
    const half = (Math.abs(box.w * dx) + Math.abs(box.h * dy)) / 2
    const [x, y] = [box.x + box.w / 2, box.y + box.h / 2]
    return { t: 'linear', x0: x - dx * half, y0: y - dy * half, x1: x + dx * half, y1: y + dy * half, stops }
  }
  const at = circleOf(g.path)
  const [cx, cy] = [box.x + at.cx * box.w, box.y + at.cy * box.h]
  const r = Math.hypot(at.w * box.w, at.h * box.h) / 2
  let [fx, fy] = [box.x + at.fx * box.w, box.y + at.fy * box.h]
  const far = Math.hypot(fx - cx, fy - cy)
  // From a point outside the circle PowerPoint paints each place with the first of the circles that reaches it, SVG and
  // PDF with the last: the same circles from the other end. (Not where the circle leaves some of the box out: nothing
  // would be painted there.)
  const holds = [box.x, box.x + box.w].every((x) => [box.y, box.y + box.h].every((y) => Math.hypot(x - cx, y - cy) <= r * 1.0001))
  if (far > r * 1.001 && holds) return { t: 'radial', fx: cx, fy: cy, fr: r, cx: fx, cy: fy, r: 0, stops: stops.map((s) => ({ at: 1 - s.at, color: s.color })).reverse() }
  // (a point on the circle, as that of a corner is, just inside it: which side it is on is not left to rounding)
  if (far > r * 0.9995) [fx, fy] = [cx + ((fx - cx) / far) * r * 0.9995, cy + ((fy - cy) / far) * r * 0.9995]
  return { t: 'radial', cx, cy, r, fx, fy, stops }
}

const pc = (v: number) => `${+(v * 100).toFixed(3)}%`

/** steps between two stops that differ in color and opacity both: CSS mixes the two together, Office each by itself */
const STEPS = 8

function cssStops(g: Gradient): string {
  const stops = g.stops.flatMap(({ at, c }) => ((color, css) => (color && css && Number.isFinite(at) ? [{ at, css, color }] : []))(parseColor(c), cssColor(c)))
  const steps = stops.length <= 50 ? STEPS : 1
  const out: string[] = []
  stops.forEach(({ at, css, color: b }, i) => {
    const a = i ? stops[i - 1].color : b
    const from = i ? stops[i - 1].at : at
    if (a.a !== b.a && at > from && (a.r !== b.r || a.g !== b.g || a.b !== b.b))
      for (let k = 1; k < steps; k++) {
        const m = mixed(a, b, k / steps)
        out.push(`rgba(${Math.round(m.r)},${Math.round(m.g)},${Math.round(m.b)},${+m.a.toFixed(4)}) ${pc(from + ((at - from) * k) / steps)}`)
      }
    out.push(`${css} ${pc(at)}`)
  })
  return out.join(', ')
}

/** circles about one point, out to the farthest corner of the box: what CSS has */
function concentric(path: NonNullable<Gradient['path']>): boolean {
  const { fx, fy, cx, cy, w, h } = circleOf(path)
  const same = (a: number, b: number) => Math.abs(a - b) < 1e-6
  return same(fx, cx) && same(fy, cy) && same(w / 2, Math.max(Math.abs(fx), Math.abs(1 - fx))) && same(h / 2, Math.max(Math.abs(fy), Math.abs(1 - fy)))
}

/**
 * The paint of a shape of `w` × `h` px that is drawn by an SVG gradient in the page, as CSS has none like it; else null.
 * (A picture of `gradientCss` would do too, but each is a document of its own to a browser: slow on a slide of many.)
 */
export function shapeGradient(g: Gradient, w: number, h: number): GradientPaint | null {
  if (!g.path || isRect(g) || concentric(g.path)) return null
  const p = gradientPaint(g, { x: 0, y: 0, w, h })
  return p?.t === 'radial' && !p.fr ? p : null
}

const svgUrl = (body: string) => `url("data:image/svg+xml,${encodeURIComponent(body)}")`

/** the round gradient as an SVG picture as large as the box it is put over: of numbers and colors read as such, no more */
function roundSvg(p: Extract<GradientPaint, { t: 'radial' }>, w: number, h: number): string {
  // (in percent: across of the width, down of the height, a radius of the diagonal over the root of 2)
  const [x, y, r] = [100 / w, 100 / h, (100 * Math.SQRT2) / Math.hypot(w, h)]
  const q = { ...p, cx: p.cx * x, cy: p.cy * y, r: p.r * r, fx: p.fx * x, fy: p.fy * y, ...(p.fr ? { fr: p.fr * r } : {}) }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%">${q.fr ? ringsSvg(q, 'g', '%') : `<defs>${gradientDef(q, 'g', '%')}</defs><rect width="100%" height="100%" fill="url(#g)"/>`}</svg>`
}

/** the CSS already made of a gradient: a slide is drawn again at every key typed in it */
const made = new WeakMap<Gradient, { key: string; css: string }>()

/**
 * The box taken where the size is not known. The circles painted one over the other (`fr`) are right in a box of any form,
 * a gradient of SVG only where the point it begins at is in its circle: a box in which it is outside, where there is one.
 */
function unsized(g: Gradient): [w: number, h: number] {
  const boxes: [number, number][] = [[200, 50], [100, 100], [50, 200]]
  return (g.path && boxes.find(([w, h]) => ((p) => p?.t === 'radial' && p.fr)(gradientPaint(g, { x: 0, y: 0, w, h })))) || boxes[0]
}

/**
 * The gradient as an image of CSS that covers its box (`background-size: 100% 100%`), of `size` px where that is known:
 * '' where it has no color. A round one that no gradient of CSS says, and one along the sides of its box, is an SVG
 * picture; under it is the nearest of CSS, for a page whose content policy lets no `data:` picture in (not under colors
 * it would show through). `round`: of text, which has no sides.
 */
export function gradientCss(g: Gradient, size?: [w: number, h: number], round = false): string {
  const [w, h] = size && size[0] > 0 && size[1] > 0 ? size : unsized(g)
  const key = g.path ? `${w} ${h} ${round}` : ''
  const had = made.get(g)
  if (had?.key === key) return had.css
  const css = toCss(g, w, h, !round && isRect(g))
  made.set(g, { key, css })
  return css
}

function toCss(g: Gradient, w: number, h: number, sides: boolean): string {
  const list = cssStops(g)
  if (!list) return ''
  if (!g.path) return `linear-gradient(${+((((((g.ang ?? 0) + 90) % 360) + 360) % 360).toFixed(4))}deg, ${list})`
  const { fx, fy } = circleOf(g.path)
  const near = `radial-gradient(circle${fx === 0.5 && fy === 0.5 ? '' : ` at ${pc(fx)} ${pc(fy)}`}, ${list})`
  if (!sides && concentric(g.path)) return near
  const stops = stopsOf(g)
  const paint = gradientPaint(g, { x: 0, y: 0, w, h })
  const picture = svgUrl(sides ? rectGradientSvg(stops, g.path.to) : roundSvg(paint as Extract<GradientPaint, { t: 'radial' }>, w, h))
  return stops.every((s) => s.color.a >= 1) ? `${picture}, ${near}` : picture
}

/**
 * The gradient of text of about `size` px as a picture for a filter: over a box twice as wide and as high as the text,
 * around it, so that what hangs over its sides is painted too. `color`: its first
 */
export function edgeImage(g: Gradient, [w, h]: [w: number, h: number]): { url: string; color: string; opaque: boolean } | undefined {
  const p = gradientPaint(g, { x: w / 2, y: h / 2, w, h })
  if (!p) return undefined
  const all = `width="${2 * w}" height="${2 * h}"`
  const body = p.t === 'radial' && p.fr ? `<rect ${all} fill="${cssRgb(p.stops[0].color)}" fill-opacity="${p.stops[0].color.a}"/>${ringsSvg(p, 'g')}` : `<defs>${gradientDef(p, 'g')}</defs><rect ${all} fill="url(#g)"/>`
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" ${all} viewBox="0 0 ${2 * w} ${2 * h}" preserveAspectRatio="none">${body}</svg>`
  return { url: `data:image/svg+xml,${encodeURIComponent(svg)}`, color: g.stops[0].c, opaque: p.stops.every((s) => s.color.a >= 1) }
}
