/**
 * What the two painters of a slide (`Slide.tsx` for the screen, `draw.ts` for pages) make of a paint the parser has
 * resolved: a path's lighter or darker fill, and a picture's recoloring.
 */
import { hexToRgb, LUMA, rgbToHex } from '../color'
import { parseColor } from '../draw/path'
import { gradientDef } from '../draw/gradient'
import type { Rgba, Stop } from '../draw/types'
import { patternCover } from '../pattern'
import type { PathFill } from './geometry'
import type { Fill, Gradient, PicFx } from './types'

/** a `lighten` or `darken` path: the color it is mixed with, and how much of it */
const SHADES: Record<Exclude<PathFill, 'none'>, [to: number, k: number]> = {
  lighten: [255, 0.4],
  lightenLess: [255, 0.2],
  darken: [0, 0.4],
  darkenLess: [0, 0.2],
}

/** a color of the model (`#rrggbb` or `rgba()`), its channels changed by `f`; any other text is left as it is */
function recolored(color: string, f: (rgb: [number, number, number]) => number[]): string {
  if (/^#[0-9a-f]{6}$/i.test(color)) return rgbToHex(f(hexToRgb(color)) as [number, number, number])
  const m = /^rgba\((\d+),(\d+),(\d+),([\d.]+)\)$/.exec(color)
  if (!m) return color
  const [r, g, b] = f([Number(m[1]), Number(m[2]), Number(m[3])]).map(Math.round)
  return `rgba(${r},${g},${b},${m[4]})`
}

/** the two colors of a pattern mixed as much as each covers: where a pattern cannot be drawn */
export function patternMix(fg: string, bg: string, prst: string): string {
  const k = patternCover(prst)
  if (!/^#[0-9a-f]{6}$/i.test(fg)) return fg
  const over = hexToRgb(fg)
  return recolored(bg, (c) => c.map((v, i) => v + (over[i] - v) * k))
}

/** the gradients already made lighter or darker: a slide is drawn again at every key typed in it */
const shades = new WeakMap<Gradient, Map<string, Gradient>>()

function shaded(grad: Gradient, mode: string, shade: (c: string) => string): Gradient {
  let of = shades.get(grad)
  if (!of) shades.set(grad, (of = new Map()))
  let out = of.get(mode)
  if (!out) of.set(mode, (out = { ...grad, stops: grad.stops.map((s) => ({ ...s, c: shade(s.c) })) }))
  return out
}

/** the fill of one path of a shape: the shape's, made lighter or darker as the path says (a picture stays as it is) */
export function pathFill(fill: Fill, mode: PathFill | undefined): Fill {
  if (!mode || mode === 'none' || !Object.hasOwn(SHADES, mode)) return fill
  const [to, k] = SHADES[mode]
  const shade = (c: string) => recolored(c, (rgb) => rgb.map((v) => v + (to - v) * k))
  if (fill.t === 'solid') return { ...fill, c: shade(fill.c), ...(fill.patt ? { patt: { prst: fill.patt.prst, bg: shade(fill.patt.bg) } } : {}) }
  if (fill.t === 'grad') return { ...fill, grad: shaded(fill.grad, mode, shade) }
  return fill
}

/** the color stops of a gradient of CSS (that of a cell or of a data bar), each with its place */
export function gradStops(css: string): Stop[] {
  const stops: { at: number; color: Rgba }[] = []
  const re = /(#[0-9a-f]{3,8}|rgba?\([^)]*\))\s*(-?[\d.]+)?%?/gi
  const body = css.replace(/^[a-z-]+\(\s*(?:-?[\d.]+deg|circle[^,]*)\s*,/i, '')
  for (let m = re.exec(body); m; m = re.exec(body)) {
    const color = parseColor(m[1])
    if (color) stops.push({ at: m[2] !== undefined ? Number(m[2]) / 100 : NaN, color })
  }
  // stops without a place are spread between their neighbours, as CSS spreads them
  stops.forEach((s, i) => {
    if (Number.isNaN(s.at)) s.at = stops.length === 1 ? 0 : i / (stops.length - 1)
  })
  return stops
}

/** one part of a gradient along the sides of a box: the outline it fills, and the straight gradient that fills it */
export interface SidePart {
  points: [number, number][]
  line: [x0: number, y0: number, x1: number, y1: number]
  stops: Stop[]
}

/**
 * A rectangular gradient of a `w` × `h` box (`a:path path="rect"`), from the rectangle `rect` (`Gradient`) out to the
 * four sides: across the whole box from left to right first, then over it the parts towards the top and the bottom
 * (each drawn over what has its color along their edge: no seam shows between them)
 */
export function rectGradient(stops: Stop[], rect: [number, number, number, number], w: number, h: number): SidePart[] {
  const side = (from: number, to: number): [number, number] => {
    const a = Math.min(1, Math.max(0, from))
    const b = Math.min(1, Math.max(0, 1 - to))
    // (sides that cross: the middle between them)
    return a <= b ? [a, b] : [(a + b) / 2, (a + b) / 2]
  }
  const [x0, x1] = side(rect[0], rect[2])
  const [y0, y1] = side(rect[1], rect[3])
  const across: Stop[] = [
    ...(x0 > 0 ? stops.map((s) => ({ at: x0 * (1 - s.at), color: s.color })).reverse() : []),
    ...(x1 < 1 ? stops.map((s) => ({ at: x1 + (1 - x1) * s.at, color: s.color })) : []),
  ]
  // (the rectangle is the whole box: its first color alone)
  if (!across.length) across.push(stops[0], stops[0])
  const out: SidePart[] = [{ points: [[0, 0], [w, 0], [w, h], [0, h]], line: [0, 0, w, 0], stops: across }]
  if (y0 > 0) out.push({ points: [[0, 0], [w, 0], [x1 * w, y0 * h], [x0 * w, y0 * h]], line: [0, y0 * h, 0, 0], stops })
  if (y1 < 1) out.push({ points: [[0, h], [x0 * w, y1 * h], [x1 * w, y1 * h], [w, h]], line: [0, y1 * h, 0, h], stops })
  return out
}

/** the parts as an SVG picture that stretches over any box, of numbers and colors read as such and nothing else */
export function rectGradientSvg(stops: Stop[], rect: [number, number, number, number]): string {
  const n = (v: number) => +v.toFixed(4)
  const parts = rectGradient(stops, rect, 100, 100).map(({ points, line: [x0, y0, x1, y1], stops }, i) => {
    return `${gradientDef({ t: 'linear', x0, y0, x1, y1, stops }, `g${i}`)}<path d="M${points.map((p) => p.map(n).join(' ')).join('L')}Z" fill="url(#g${i})"/>`
  })
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none">${parts.join('')}</svg>`
}

/** channel by channel `v * slope + intercept`, clamped to 0-1 */
export interface Levels {
  slope: [number, number, number]
  intercept: [number, number, number]
}

/** a picture's recoloring as both painters carry it out, in this order */
export interface PictureSteps {
  /** the pixels of one color (red, green, blue) made another, with its alpha (0-1) */
  change?: { from: number[]; to: number[]; alpha: number }
  gray: boolean
  levels: Levels[]
}

/**
 * The steps of a picture's recoloring (`paintPixels`): one color made another, to gray (`gray`), then each of `levels`
 * in turn (black and white, the two tones, brightness and contrast). Undefined where its colors are as they are.
 */
export function pictureSteps(fx: PicFx | undefined): PictureSteps | undefined {
  if (!fx) return undefined
  const from = fx.change && parseColor(fx.change.from)
  const to = fx.change && parseColor(fx.change.to)
  const change = from && to ? { from: [from.r, from.g, from.b], to: [to.r, to.g, to.b], alpha: to.a } : undefined
  if (!(change || fx.gray || fx.duotone || fx.biLevel !== undefined || fx.lum)) return undefined
  const all = (slope: number, intercept: number): Levels => ({ slope: [slope, slope, slope], intercept: [intercept, intercept, intercept] })
  const levels: Levels[] = []
  if (fx.biLevel !== undefined) levels.push(all(1000, 1 - 1000 * fx.biLevel))
  if (fx.duotone) {
    const [a, b] = fx.duotone.map((c) => hexToRgb(rgbaHex(c)).map((v) => v / 255))
    levels.push({ slope: [b[0] - a[0], b[1] - a[1], b[2] - a[2]], intercept: [a[0], a[1], a[2]] })
  }
  if (fx.lum) {
    // Half of the brightness is added, then the contrast is stretched or pressed about the middle gray, then the other
    // half is added; what goes past black or white is cut off. (Not documented: measured in PowerPoint, some 250 pairs
    // of the two from -100 to 100 %, each less than one step of 255 off on average.)
    const { bright, contrast } = fx.lum
    const k = contrast < 0 ? 1 + contrast : Math.min(1000, 1 / Math.max(0.001, 1 - contrast))
    levels.push(all(k, 0.5 * (1 - k) + (bright / 2) * (1 + k)))
  }
  return { ...(change ? { change } : {}), gray: !!(fx.gray || fx.duotone || fx.biLevel !== undefined), levels }
}

/** carries `steps` out on pixels of red, green, blue and alpha, their alpha then made `alpha` times as much */
export function paintPixels(px: Uint8Array | Uint8ClampedArray, steps: PictureSteps | undefined, alpha = 1) {
  const change = steps?.change
  const rgb = [0, 0, 0]
  for (let at = 0; at + 3 < px.length; at += 4) {
    let a = px[at + 3]
    let r = px[at]
    let g = px[at + 1]
    let b = px[at + 2]
    if (change && r === change.from[0] && g === change.from[1] && b === change.from[2]) {
      ;[r, g, b] = change.to
      a = Math.round(a * change.alpha)
    }
    rgb[0] = r / 255
    rgb[1] = g / 255
    rgb[2] = b / 255
    if (steps?.gray) rgb.fill(LUMA[0] * rgb[0] + LUMA[1] * rgb[1] + LUMA[2] * rgb[2])
    for (const l of steps?.levels ?? []) for (let k = 0; k < 3; k++) rgb[k] = Math.max(0, Math.min(1, rgb[k] * l.slope[k] + l.intercept[k]))
    for (let k = 0; k < 3; k++) px[at + k] = Math.round(rgb[k] * 255)
    px[at + 3] = Math.round(a * alpha)
  }
}

const rgbaHex = (c: string) => {
  const m = /^rgba\((\d+),(\d+),(\d+),/.exec(c)
  return m ? rgbToHex([Number(m[1]), Number(m[2]), Number(m[3])]) : c
}

/**
 * Where a diagram's drawing stands in its frame: at its own size where the frame has the size it was laid out for, else
 * scaled to fit, its proportions kept (text is not stretched), and centred.
 */
export function fitDiagram(el: { box: { w: number; h: number }; w: number; h: number }): { x: number; y: number; k: number } {
  const k = el.w > 0 && el.h > 0 ? Math.min(el.box.w / el.w, el.box.h / el.h) : 1
  // (a frame read back from whole EMU is the size it was)
  if (Math.abs(k - 1) < 1e-6) return { x: 0, y: 0, k: 1 }
  return { x: (el.box.w - el.w * k) / 2, y: (el.box.h - el.h * k) / 2, k }
}
