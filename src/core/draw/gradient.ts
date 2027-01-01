/**
 * A gradient as SVG says it: for the pages written as SVG pictures, for the lines of a slide on the screen, and for a
 * picture that stretches over any box (`unit`: '%'). One writer for the three, so that they show the same.
 */
import type { Paint, Rgba, Stop } from './types'

export type GradientPaint = Exclude<Paint, { t: 'color' }>

export const cssRgb = (c: Rgba) => `rgb(${c.r},${c.g},${c.b})`

/** the color `t` (0-1) of the way from `a` to `b`: its channels and its opacity each by themselves, as Office, SVG and PDF mix */
export const mixed = (a: Rgba, b: Rgba, t: number): Rgba => ({ r: a.r + (b.r - a.r) * t, g: a.g + (b.g - a.g) * t, b: a.b + (b.b - a.b) * t, a: a.a + (b.a - a.a) * t })

/** the color of `stops` at `at` */
function colorAt(stops: Stop[], at: number): Rgba {
  const next = stops.findIndex((s) => s.at >= at)
  if (next < 0) return stops[stops.length - 1].color
  if (!next || stops[next].at === at) return stops[next].color
  const [a, b] = [stops[next - 1], stops[next]]
  return mixed(a.color, b.color, (at - a.at) / (b.at - a.at))
}

const n = (v: number) => String(Math.round(v * 10000) / 10000)
const whole = (c: Rgba): Rgba => ({ r: Math.round(c.r), g: Math.round(c.g), b: Math.round(c.b), a: c.a })

const ROOM = 1.02

/**
 * A gradient that begins with the outer circle (`fr`; see `Paint`) as circles painted one over the other, the outer one
 * first: SVG has no such gradient that all browsers draw. As many as its colors have steps, up to 160. (The outer one a
 * little larger: the corners of a box it goes through are whole.)
 */
function rings(p: Extract<GradientPaint, { t: 'radial' }>, u: string, ink: (c: Rgba) => string): string {
  const { stops } = p
  let steps = 0
  for (let i = 1; i < stops.length; i++) steps += Math.max(...(['r', 'g', 'b'] as const).map((k) => Math.abs(stops[i].color[k] - stops[i - 1].color[k])), 255 * Math.abs(stops[i].color.a - stops[i - 1].color.a))
  const count = Math.max(8, Math.min(160, Math.round(steps)))
  let out = ''
  for (let i = 0; i < count; i++) {
    const t = i / count
    const way = (a: number, b: number) => n(a + (b - a) * t) + u
    out += `<circle cx="${way(p.fx, p.cx)}" cy="${way(p.fy, p.cy)}" r="${i ? way(p.fr!, p.r) : n(p.fr! * ROOM) + u}" fill="${ink(whole(colorAt(stops, (i + 0.5) / count)))}"/>`
  }
  return out
}

/** what an SVG picture is filled with where `p` is painted as `rings`: them, as see-through as they are */
export function ringsSvg(p: Extract<GradientPaint, { t: 'radial' }>, id: string, u = ''): string {
  const painted = rings(p, u, cssRgb)
  if (p.stops.every((s) => s.color.a >= 1)) return painted
  // (circles over one another would add up: their opacity is a mask of its own)
  const gray = (c: Rgba) => cssRgb({ r: Math.round(255 * c.a), g: Math.round(255 * c.a), b: Math.round(255 * c.a), a: 1 })
  // (a mask of light as sRGB has it, not linear light: gray 128 is half)
  return `<mask id="${id}m" maskUnits="userSpaceOnUse" x="-100000" y="-100000" width="200000" height="200000" style="color-interpolation:sRGB">${rings(p, u, gray)}</mask><g mask="url(#${id}m)">${painted}</g>`
}

/** the element that defines `p` under the name `id`, for `fill="url(#id)"`; the numbers of `p` are written with the unit `u` */
export function gradientDef(p: GradientPaint, id: string, u = ''): string {
  const at = (v: number) => n(v) + u
  const stops = p.stops.map(({ at, color: c }) => `<stop offset="${n(at)}" stop-color="${cssRgb(c)}"${c.a < 1 ? ` stop-opacity="${n(c.a)}"` : ''}/>`).join('')
  if (p.t === 'linear') return `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${at(p.x0)}" y1="${at(p.y0)}" x2="${at(p.x1)}" y2="${at(p.y1)}">${stops}</linearGradient>`
  if (p.fr) {
    // (one tile that holds the whole outer circle, which is all that the gradient paints)
    const r = p.fr * ROOM
    const [x, y, side] = [p.fx - r, p.fy - r, 2 * r].map(at)
    return `<pattern id="${id}" patternUnits="userSpaceOnUse" x="${x}" y="${y}" width="${side}" height="${side}"><g transform="translate(${n(r - p.fx)} ${n(r - p.fy)})">${ringsSvg(p, id)}</g></pattern>`
  }
  return `<radialGradient id="${id}" gradientUnits="userSpaceOnUse" cx="${at(p.cx)}" cy="${at(p.cy)}" r="${at(p.r)}" fx="${at(p.fx)}" fy="${at(p.fy)}">${stops}</radialGradient>`
}
