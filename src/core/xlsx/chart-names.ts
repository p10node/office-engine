/**
 * The names of categories, in every chart that has them: below or beside the axis of a flat chart (chart-svg.ts) and of a
 * 3D one (chart-3d.ts), and around a radar. Below an axis they are flat where they fit, wrapped at their spaces where that
 * makes them fit, and tilted by 45° where neither does, as Office does; only where they meet even so is one left out.
 */
import { lineHeight, textWidth, wrap, type Svg } from '../diagram/svg'
import { ellipsis } from './chart-axes'
import { highest } from './chart-svg'

/** how names look */
export interface NameLook {
  size: number
  color?: string
  bold?: boolean
  font?: string
}

/** how the names below an axis stand: tilted by `angle` degrees, or flat (0), then each in the lines of `wrapped` */
export interface NameRow {
  angle: number
  wrapped: string[][] | null
}

interface Room {
  w: number
  h: number
}

/** (no label has room for more characters than this, and a crafted one may have millions) */
const some = (name: string) => (name.length > 1000 ? name.slice(0, 1000) : name)

/** the width of the widest name on one line */
export const widestName = (names: string[], t: NameLook) => (names.length ? highest(names.map((c) => textWidth(some(c), t.size, t.bold))) : 0)

/** names below an axis of a chart of `area`, each with `room` px of its own; `rot`: the angle the file gives them */
export function nameRow(names: string[], t: NameLook, room: number, area: Room, rot?: number): NameRow {
  if (rot !== undefined) return { angle: rot, wrapped: null }
  if (widestName(names, t) + 2 <= room) return { angle: 0, wrapped: null }
  const lines = names.map((c) => wrap([c], Math.max(8, room - 2), t.size, t.bold))
  const widest = highest(lines.flatMap((l) => l.map((x) => textWidth(x, t.size, t.bold))))
  if (widest + 2 <= room && highest(lines.map((l) => l.length)) * lineHeight(t.size) <= area.h * 0.4) return { angle: 0, wrapped: lines }
  return { angle: -45, wrapped: null }
}

const radians = (angle: number) => (Math.abs(angle) * Math.PI) / 180

/** a turned name too long for two fifths of the height, or to reach past the plot's side, ends in an ellipsis: its longest */
export function turnedMax(angle: number, t: NameLook, area: Room): number {
  const rad = radians(angle)
  return Math.max(20, Math.min((area.h * 0.4 - lineHeight(t.size) * Math.cos(rad)) / Math.max(0.01, Math.sin(rad)), (area.w * 0.45) / Math.max(0.01, Math.cos(rad))))
}

/** the height such a row takes, `widest` the width of its widest name */
export function rowHeight(row: NameRow, widest: number, t: NameLook, area: Room): number {
  const lh = lineHeight(t.size)
  if (row.angle) return Math.min(area.h * 0.4, Math.min(widest, turnedMax(row.angle, t, area)) * Math.sin(radians(row.angle)) + lh * Math.cos(radians(row.angle))) + 4
  return (row.wrapped ? highest(row.wrapped.map((l) => l.length)) * lh : lh) + 4
}

/** how far apart the names of such a row stand at least (wrapped ones were made to fit: all of them are shown) */
export const nameSpace = (row: NameRow, widest: number, t: NameLook) => (row.angle ? lineHeight(t.size) / Math.max(0.2, Math.sin(radians(row.angle))) : row.wrapped ? 0 : widest + 2)

/** every how many bands of `band` px a name of `space` px has room; `skip`: what the file says */
export const everyBand = (space: number, band: number, skip?: number) => skip ?? (Math.max(1, Math.ceil(space / Math.max(1e-6, band))) || 1)

/**
 * Draws a name turned about its end next to the axis at (`x`, `axisY`), below it or above (`up`): one turned back
 * (counterclockwise) ends there, one turned forward starts there.
 */
export function turnedName(svg: Svg, name: string, x: number, axisY: number, angle: number, t: NameLook, area: Room, up = false) {
  const y = axisY + (up ? -1 : 1) * (4 + (lineHeight(t.size) / 2) * Math.cos(radians(angle)))
  const text = ellipsis(name, turnedMax(angle, t, area), t.size, t.bold)
  svg.raw(`<g transform="rotate(${Math.round(angle * 100) / 100} ${Math.round(x)} ${Math.round(y)})">`).text(x, y, text, { ...t, anchor: angle < 0 !== up ? 'end' : 'start' }).raw('</g>')
}

/** a name beside an axis, `max` px wide at most: in lines where they fit its `band`, else cut */
export function nameBeside(name: string, t: NameLook, max: number, band: number): string[] {
  const text = some(name)
  const lines = textWidth(text, t.size, t.bold) <= max + 0.5 ? [name] : wrap([text], max, t.size, t.bold)
  const fits = lines.length * lineHeight(t.size) <= band && lines.every((l) => textWidth(l, t.size, t.bold) <= max + 0.5)
  return fits ? lines : [ellipsis(name, max, t.size, t.bold)]
}

/** a name that stands free, in lines of `max` px at most (a word wider than that is cut) */
export const nameLinesIn = (name: string, t: NameLook, max: number): string[] => (textWidth(some(name), t.size, t.bold) <= max ? [name] : wrap([some(name)], max, t.size, t.bold).map((l) => ellipsis(l, max, t.size, t.bold)))
