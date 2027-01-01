/**
 * The outlines of DrawingML shapes, box-local px: one evaluator for a custom geometry (`a:custGeom`) and for the
 * preset shapes, whose definitions are the standard's own (./presets.ts).
 */
import { parsePath } from '../draw/path'
import type { Seg } from '../draw/types'
import type { XEl } from '../xml'
import { PRESETS } from './presets'

export type Adj = Record<string, number> | undefined

/** how one path of a shape is painted: not filled, or in the shape's fill made lighter or darker */
export type PathFill = 'none' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess'

/** one path of a shape's outline, box-local px: its fill (the shape's unless said) and whether it is outlined */
export interface GeomPath {
  d: string
  fill?: PathFill
  stroke?: false
}

// ---------------------------------------------------------------- definitions

/** a number, or the name of a guide */
type Val = number | string
type Guide = [name: string, op: string, ...args: Val[]]
interface PathDef {
  /** the path's own coordinate space; without it, the shape's EMU */
  w?: number
  h?: number
  fill?: PathFill
  stroke?: false
  /** `M x y`, `L x y`, `Q x1 y1 x y`, `C x1 y1 x2 y2 x y`, `A wR hR stAng swAng`, `Z` */
  cmds: Val[]
}
/** a geometry as ECMA-376 writes it (`CT_CustomGeometry2D`, but for its handles) */
export interface GeomDef {
  av: Guide[]
  gd: Guide[]
  /** the text rectangle: left, top, right, bottom */
  rect?: Val[]
  /** connection sites: the angle a connector leaves at, and where */
  cxn: [ang: Val, x: Val, y: Val][]
  paths: PathDef[]
}

const val = (s: string): Val => (s !== '' && Number.isFinite(Number(s)) ? Number(s) : s)
const PATH_FILLS = new Set(['none', 'lighten', 'lightenLess', 'darken', 'darkenLess'])
const COMMANDS: Record<string, string> = { moveTo: 'M', lnTo: 'L', quadBezTo: 'Q', cubicBezTo: 'C', arcTo: 'A', close: 'Z' }
const POINTS: Record<string, number> = { M: 1, L: 1, Q: 2, C: 3 }

const kid = (el: XEl | undefined, name: string) => el?.c.find((c) => c.n === name)

/** the adjust values a shape's own `a:avLst` (under `a:prstGeom`) says */
export function adjValues(avLst: XEl | undefined): Record<string, number> | undefined {
  let adj: Record<string, number> | undefined
  for (const g of avLst?.c ?? []) {
    const m = g.n === 'gd' ? /val\s+(-?\d+)/.exec(g.a.fmla ?? '') : null
    if (m) (adj ??= {})[g.a.name] = Number(m[1])
  }
  return adj
}

/** the definition an `a:custGeom` (or one shape of the standard's table) writes */
export function geomDef(el: XEl): GeomDef {
  const guides = (list: string): Guide[] =>
    (kid(el, list)?.c ?? [])
      .filter((g) => g.n === 'gd')
      .map((g) => {
        const [op = 'val', ...args] = (g.a.fmla ?? '').trim().split(/\s+/)
        return [g.a.name ?? '', op, ...args.map(val)]
      })
  const rect = kid(el, 'rect')
  const paths = (kid(el, 'pathLst')?.c ?? [])
    .filter((p) => p.n === 'path')
    .map((p): PathDef => {
      const cmds: Val[] = []
      for (const c of p.c) {
        if (!Object.hasOwn(COMMANDS, c.n)) continue
        const cmd = COMMANDS[c.n]
        cmds.push(cmd)
        if (cmd === 'A') cmds.push(val(c.a.wR ?? '0'), val(c.a.hR ?? '0'), val(c.a.stAng ?? '0'), val(c.a.swAng ?? '0'))
        else {
          const pts = c.c.filter((pt) => pt.n === 'pt')
          for (let i = 0; i < (POINTS[cmd] ?? 0); i++) cmds.push(val(pts[i]?.a.x ?? '0'), val(pts[i]?.a.y ?? '0'))
        }
      }
      const w = Number(p.a.w)
      const h = Number(p.a.h)
      return {
        ...(w > 0 ? { w } : {}),
        ...(h > 0 ? { h } : {}),
        ...(PATH_FILLS.has(p.a.fill) ? { fill: p.a.fill as PathFill } : {}),
        ...(p.a.stroke === '0' || p.a.stroke === 'false' ? { stroke: false as const } : {}),
        cmds,
      }
    })
  return {
    av: guides('avLst'),
    gd: guides('gdLst'),
    ...(rect ? { rect: [rect.a.l, rect.a.t, rect.a.r, rect.a.b].map((s) => val(s ?? '0')) } : {}),
    cxn: (kid(el, 'cxnLst')?.c ?? [])
      .filter((c) => c.n === 'cxn')
      .map((c) => [val(c.a.ang ?? '0'), val(kid(c, 'pos')?.a.x ?? '0'), val(kid(c, 'pos')?.a.y ?? '0')]),
    paths,
  }
}

/** a definition in the compact text of ./presets.ts: `av|gd|rect|cxn|path|path…` */
export function packDef(def: GeomDef): string {
  const guides = (list: Guide[]) => list.map((g) => g.join(' ')).join(';')
  const paths = def.paths.map((p) => `${p.w ?? ''} ${p.h ?? ''} ${p.fill ?? ''} ${p.stroke === false ? 0 : ''}:${p.cmds.join(' ')}`)
  return [guides(def.av), guides(def.gd), def.rect?.join(' ') ?? '', def.cxn.map((c) => c.join(' ')).join(';'), ...paths].join('|')
}

export function unpackDef(text: string): GeomDef {
  const [av, gd, rect, cxn, ...paths] = text.split('|')
  const guides = (s: string): Guide[] =>
    s
      ? s.split(';').map((g) => {
          const [name, op, ...args] = g.split(' ')
          return [name, op, ...args.map(val)]
        })
      : []
  return {
    av: guides(av),
    gd: guides(gd),
    ...(rect ? { rect: rect.split(' ').map(val) } : {}),
    cxn: cxn ? cxn.split(';').map((c) => c.split(' ').map(val) as GeomDef['cxn'][number]) : [],
    paths: paths.map((p) => {
      const at = p.indexOf(':')
      const [w, h, fill, stroke] = p.slice(0, at).split(' ')
      return {
        ...(w ? { w: Number(w) } : {}),
        ...(h ? { h: Number(h) } : {}),
        ...(fill ? { fill: fill as PathFill } : {}),
        ...(stroke ? { stroke: false as const } : {}),
        cmds: p
          .slice(at + 1)
          .split(' ')
          .map(val),
      }
    }),
  }
}

// ---------------------------------------------------------------- what the standard's table lacks or gets wrong

/**
 * `upArrow` is a shape of the standard (ST_ShapeType) that its table has no definition of: this one is our own, the
 * table's `downArrow` upside down.
 */
const UP_ARROW = [
  'adj1 val 50000;adj2 val 50000',
  'maxAdj2 */ 100000 h ss;a1 pin 0 adj1 100000;a2 pin 0 adj2 maxAdj2;dy1 */ ss a2 100000;y1 +- t dy1 0;' +
    'dx1 */ w a1 200000;x1 +- hc 0 dx1;x2 +- hc dx1 0;dy2 */ x1 dy1 wd2;y2 +- y1 0 dy2',
  'x1 y2 x2 b',
  '3cd4 hc t;cd2 l y1;cd4 hc b;0 r y1',
  '   :M l y1 L hc t L r y1 L x2 y1 L x2 b L x1 b L x1 y1 Z',
].join('|')

/**
 * Shapes whose lines the table paints before the box that then hides them; the standard's picture of each (§20.1.10.55,
 * "normative image") shows the lines: what is filled is painted first.
 */
const LINES_LAST = new Set(['chartPlus', 'chartStar', 'chartX'])

/** the presets' definitions, each read when first drawn */
const defs = new Map<string, GeomDef>()
function presetDef(name: string): GeomDef | undefined {
  let def = defs.get(name)
  if (def) return def
  const text = Object.hasOwn(PRESETS, name) ? PRESETS[name] : name === 'upArrow' ? UP_ARROW : undefined
  if (text === undefined) return undefined
  def = unpackDef(text)
  // (the table has the top and the right of this text rectangle in each other's place: Office's stands in the ellipse)
  if (name === 'pie') def.rect = ['il', 'it', 'ir', 'ib']
  if (LINES_LAST.has(name)) def.paths.sort((a, b) => Number(a.fill === 'none') - Number(b.fill === 'none'))
  defs.set(name, def)
  return def
}

// ---------------------------------------------------------------- evaluation

const EMU_PER_PX = 9525
/** 60000ths of a degree in radians */
const RAD = Math.PI / 10_800_000
const TURN = 21_600_000
/** no adjust value of a file, and no point of a path, is farther than this */
const MAX_ADJ = 2 ** 31
const MAX_PX = 1e7

/** the guides every shape has (ECMA-376 Part 1, 20.1.9): from its size, and the angles */
const BUILTIN = new Map<string, (w: number, h: number) => number>([
  ['w', (w) => w],
  ['h', (_, h) => h],
  ['l', () => 0],
  ['t', () => 0],
  ['r', (w) => w],
  ['b', (_, h) => h],
  ['hc', (w) => w / 2],
  ['vc', (_, h) => h / 2],
  ['ss', (w, h) => Math.min(w, h)],
  ['ls', (w, h) => Math.max(w, h)],
])
for (const n of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) {
  BUILTIN.set(`wd${n}`, (w) => w / n)
  BUILTIN.set(`hd${n}`, (_, h) => h / n)
  BUILTIN.set(`ssd${n}`, (w, h) => Math.min(w, h) / n)
}
for (const [m, n] of [[1, 2], [1, 4], [1, 8], [3, 4], [3, 8], [5, 8], [7, 8]]) BUILTIN.set(`${m > 1 ? m : ''}cd${n}`, () => (TURN * m) / n)

/** the formulas of a guide (ECMA-376 Part 1, 20.1.9.11): all seventeen */
const OPS = new Map<string, (x: number, y: number, z: number) => number>([
  ['val', (x) => x],
  ['*/', (x, y, z) => (x * y) / z],
  ['+-', (x, y, z) => x + y - z],
  ['+/', (x, y, z) => (x + y) / z],
  ['?:', (x, y, z) => (x > 0 ? y : z)],
  ['abs', Math.abs],
  ['sqrt', Math.sqrt],
  ['max', (x, y) => Math.max(x, y)],
  ['min', (x, y) => Math.min(x, y)],
  ['pin', (x, y, z) => (y < x ? x : y > z ? z : y)],
  ['mod', (x, y, z) => Math.hypot(x, y, z)],
  ['at2', (x, y) => Math.atan2(y, x) / RAD],
  ['sin', (x, y) => x * Math.sin(y * RAD)],
  ['cos', (x, y) => x * Math.cos(y * RAD)],
  ['tan', (x, y) => x * Math.tan(y * RAD)],
  ['cat2', (x, y, z) => x * Math.cos(Math.atan2(z, y))],
  ['sat2', (x, y, z) => x * Math.sin(Math.atan2(z, y))],
])

/** a geometry's guides worked out for a shape of w × h px: what a name or a number stands for */
function guideValues(def: GeomDef, w: number, h: number, adj: Adj): (v: Val | undefined) => number {
  const W = w * EMU_PER_PX
  const H = h * EMU_PER_PX
  const env = new Map<string, number>()
  const value = (v: Val | undefined): number => (typeof v === 'number' ? v : v === undefined ? 0 : (env.get(v) ?? BUILTIN.get(v)?.(W, H) ?? 0))
  // (a division by zero, a root of less than nothing: 0, so that no path holds what is not a number)
  const set = ([name, op, x, y, z]: Guide) => {
    const r = OPS.get(op)?.(value(x), value(y), value(z)) ?? 0
    env.set(name, Number.isFinite(r) ? r : 0)
  }
  for (const g of def.av) {
    const own = adj && Object.hasOwn(adj, g[0]) ? adj[g[0]] : undefined
    if (own !== undefined && !Number.isNaN(own)) env.set(g[0], Math.max(-MAX_ADJ, Math.min(MAX_ADJ, own)))
    else set(g)
  }
  for (const g of def.gd) set(g)
  return value
}

const f = (n: number, decimals = 2) => (Number.isFinite(n) ? +Math.max(-MAX_PX, Math.min(MAX_PX, n)).toFixed(decimals) : 0)
/**
 * The decimals of an arc's radii and of the points it runs between: path data gives an arc by its ends, and near half a
 * turn a rounding of them moves its center by the root of it (two decimals: by pixels)
 */
const ARC = 6

/**
 * The ellipse's own parameter (radians) of the point seen from its centre at the angle `a`: DrawingML's angles are in
 * the shape's proportions. Grows with `a`, turns and all.
 */
export function ellipseParam(rx: number, ry: number, a: number): number {
  if (!rx || !ry) return a
  const d = Math.atan2(Math.abs(rx) * Math.sin(a), Math.abs(ry) * Math.cos(a)) - a
  return a + d - 2 * Math.PI * Math.round(d / (2 * Math.PI))
}

/** the paths of a geometry for a shape of w × h px, `adj` over its adjust values; a path of no command is left out */
export function geomPaths(def: GeomDef, w: number, h: number, adj?: Adj): GeomPath[] {
  const value = guideValues(def, w, h, adj)
  const out: GeomPath[] = []
  for (const p of def.paths) {
    const sx = w / (p.w || w * EMU_PER_PX || 1)
    const sy = h / (p.h || h * EMU_PER_PX || 1)
    const { cmds } = p
    let d = ''
    // the pen and the start of its subpath, in the path's own space
    let cx = 0
    let cy = 0
    let x0 = 0
    let y0 = 0
    for (let i = 0; i < cmds.length; ) {
      const cmd = cmds[i++] as string
      // (path data starts with a move)
      if (!d && cmd !== 'M') d = 'M0 0 '
      if (cmd === 'Z') {
        d += 'Z '
        cx = x0
        cy = y0
      } else if (cmd === 'A') {
        const wr = Math.abs(value(cmds[i]))
        const hr = Math.abs(value(cmds[i + 1]))
        const st = (value(cmds[i + 2]) % TURN) * RAD
        const sw = Math.max(-TURN, Math.min(TURN, value(cmds[i + 3]))) * RAD
        i += 4
        const t0 = ellipseParam(wr, hr, st)
        const dt = ellipseParam(wr, hr, st + sw) - t0
        const mx = cx - wr * Math.cos(t0)
        const my = cy - hr * Math.sin(t0)
        // (all but a whole turn is two halves: an SVG arc whose ends meet draws nothing)
        const n = Math.abs(dt) > 2 * Math.PI - 0.02 ? 2 : 1
        for (let k = 1; k <= n; k++) {
          cx = mx + wr * Math.cos(t0 + (dt * k) / n)
          cy = my + hr * Math.sin(t0 + (dt * k) / n)
          d += `A${f(wr * sx, ARC)} ${f(hr * sy, ARC)} 0 ${Math.abs(dt / n) > Math.PI + 1e-6 ? 1 : 0} ${dt > 0 ? 1 : 0} ${f(cx * sx, ARC)} ${f(cy * sy, ARC)} `
        }
      } else {
        d += cmd
        const count = POINTS[cmd] ?? 0
        for (let k = 0; k < count; k++) {
          cx = value(cmds[i++])
          cy = value(cmds[i++])
          // (where an arc starts)
          const decimals = k === count - 1 && cmds[i] === 'A' ? ARC : 2
          d += `${k ? ' ' : ''}${f(cx * sx, decimals)} ${f(cy * sy, decimals)}`
        }
        d += ' '
        if (cmd === 'M') {
          x0 = cx
          y0 = cy
        }
      }
    }
    if (d) out.push({ d: d.slice(0, -1), ...(p.fill ? { fill: p.fill } : {}), ...(p.stroke === false ? { stroke: false } : {}) })
  }
  return out
}

// ---------------------------------------------------------------- shapes

/** connectors: never filled, whatever their definition's paths say */
export const LINE_GEOMS = new Set([
  'line', 'lineInv', 'straightConnector1', 'bentConnector2', 'bentConnector3', 'bentConnector4', 'bentConnector5',
  'curvedConnector2', 'curvedConnector3', 'curvedConnector4', 'curvedConnector5',
])

export const presetNames = (): string[] => [...new Set([...Object.keys(PRESETS), 'upArrow'])]

/**
 * How far in from the box's left, top, right and bottom a shape's text rectangle is (px), for a preset's name or a
 * definition of its own. Undefined where it is the whole box, or the definition gives no rectangle with room in it.
 */
export function textMargins(geom: string | GeomDef, w: number, h: number, adj?: Adj): [number, number, number, number] | undefined {
  const def = typeof geom === 'string' ? presetDef(geom) : geom
  if (!def?.rect) return undefined
  const value = guideValues(def, w, h, adj)
  const [l, t, r, b] = def.rect.map((v) => value(v) / EMU_PER_PX)
  // (numbers of the file: what is not a number, or has no width or height, is the whole box; what lies outside it, its edge)
  if (!(r > l && b > t)) return undefined
  const out = [l, t, w - r, h - b].map((v) => f(Math.max(0, v))) as [number, number, number, number]
  return out[0] + out[2] < w && out[1] + out[3] < h && out.some((v) => v > 0.05) ? out : undefined
}

/**
 * A preset's text rectangle (the whole box where the standard says none) and its connection sites, box-local px,
 * each site with the angle (degrees clockwise) a connector leaves it at; null for a name the standard does not have.
 */
export function presetFrame(geom: string, w: number, h: number, adj?: Adj) {
  const def = presetDef(geom)
  if (!def) return null
  const value = guideValues(def, w, h, adj)
  const px = (v: Val) => f(value(v) / EMU_PER_PX)
  const [l, t, r, b] = def.rect?.map(px) ?? [0, 0, w, h]
  return { text: { x: l, y: t, w: f(r - l), h: f(b - t) }, sites: def.cxn.map(([ang, x, y]) => ({ x: px(x), y: px(y), ang: f(value(ang) / 60000) })) }
}

/**
 * A speech bubble whose tail ends in its body is its body alone, as PowerPoint draws it: the standard's formulas would
 * cut the tail into it as a notch. The tip is `adj1`, `adj2` from the middle, in hundred-thousandths of the sides.
 */
function calloutBody(geom: string, adj: Adj, w: number, h: number): { geom: string; adj?: Record<string, number> } | undefined {
  if (!/^wedge(Rect|RoundRect|Ellipse)Callout$/.test(geom)) return undefined
  const x = (adj?.adj1 ?? -20833) / 100000
  const y = (adj?.adj2 ?? 62500) / 100000
  if (geom === 'wedgeEllipseCallout') return Math.hypot(x, y) <= 0.5 ? { geom: 'ellipse' } : undefined
  if (Math.abs(x) > 0.5 || Math.abs(y) > 0.5) return undefined
  if (geom === 'wedgeRectCallout') return { geom: 'rect' }
  const corner = adj?.adj3 ?? 16667
  // (and not in what a rounded corner leaves out)
  const r = (Math.min(w, h) * corner) / 100000
  const past = (at: number, side: number) => Math.max(0, Math.abs(at) * side - (side / 2 - r))
  return Math.hypot(past(x, w), past(y, h)) <= r ? { geom: 'roundRect', adj: { adj: corner } } : undefined
}

/**
 * What a shape is painted from, in the order it is painted: a custom geometry's own paths, or the preset's (a custom
 * geometry that has no path: its box). A name the standard does not have (a typo, a later standard's shape) has its box
 * as an outline and no fill: what lies under it stays in sight, and its line and text are where they belong.
 */
export function shapeParts({ geom = 'rect', adj, path, paths }: { geom?: string; adj?: Adj; path?: string; paths?: GeomPath[] }, w: number, h: number): GeomPath[] {
  if (paths) return paths
  if (path !== undefined) return [{ d: path }]
  const body = calloutBody(geom, adj, w, h)
  if (body) return shapeParts(body, w, h)
  const def = presetDef(geom)
  // (`custom` is the parser's name for a custom geometry)
  if (!def) return [{ d: `M0 0 L${f(w)} 0 L${f(w)} ${f(h)} L0 ${f(h)} Z`, ...(geom === 'custom' ? {} : { fill: 'none' }) }]
  const parts = geomPaths(def, w, h, adj)
  return LINE_GEOMS.has(geom) ? parts.map((p) => ({ ...p, fill: 'none' })) : parts
}

const same = (a: Seg, b: Seg) => a.k !== 'Z' && b.k !== 'Z' && Math.abs(a.x - b.x) < 0.05 && Math.abs(a.y - b.y) < 0.05

/**
 * Path data as its subpaths, each from a move of its own (what follows a `Z` starts where the closed one did), without
 * lines of no length (a callout's elbow put on its end), which have no direction for a line's end to point in.
 */
export function subpaths(d: Seg[]): { segs: Seg[]; closed: boolean }[] {
  const out: { segs: Seg[]; closed: boolean }[] = []
  let start = { x: 0, y: 0 }
  let open: (typeof out)[number] | undefined
  for (const s of d) {
    if (s.k === 'M') {
      start = s
      out.push((open = { segs: [s], closed: false }))
    } else if (s.k === 'Z') {
      if (open) {
        open.segs.push(s)
        open.closed = true
        open = undefined
      }
    } else {
      if (!open) out.push((open = { segs: [{ k: 'M', x: start.x, y: start.y }], closed: false }))
      if (s.k === 'L' && same(s, open.segs[open.segs.length - 1])) continue
      open.segs.push(s)
    }
  }
  // (a move to where nothing is drawn is no subpath)
  return out.filter((s) => s.segs.length > 1)
}

/** whether a path has an end to put a line's head on (its first subpath is open) and its tail on (its last is) */
export function openEnds(d: Seg[]): { head: boolean; tail: boolean } {
  const subs = subpaths(d)
  return { head: subs.length > 0 && !subs[0].closed, tail: subs.length > 0 && !subs[subs.length - 1].closed }
}

/** whether every subpath is a line with two ends of its own: open, and neither end a point the path is at twice */
function looseLines(subs: ReturnType<typeof subpaths>): boolean {
  const points = subs.flatMap((s) => s.segs)
  const once = (at: Seg) => points.filter((p) => same(p, at)).length === 1
  return subs.every((s) => !s.closed && once(s.segs[0]) && once(s.segs[s.segs.length - 1]))
}

/**
 * The paths that carry a shape's line head and tail.
 * A custom geometry: the first outlined path if its first subpath is open, the last one if its last subpath is.
 * A preset (but a connector, which always has its ends): the line it draws last, if that is one: a callout's leader,
 * an arc, a brace, a pair of brackets. A preset whose last outline is closed, comes back to itself (a cylinder, a
 * folded corner, a curved arrow) or is strokes of detail on another outline (a cloud) has no line ends.
 */
export function lineEnds(parts: GeomPath[], { geom = 'rect', path, paths }: { geom?: string; path?: string; paths?: GeomPath[] }): { head?: GeomPath; tail?: GeomPath } {
  const lined = parts.filter((p) => p.stroke !== false)
  if (!lined.length) return {}
  const first = lined[0]
  const last = lined[lined.length - 1]
  if (path !== undefined || paths || LINE_GEOMS.has(geom)) return { head: openEnds(parsePath(first.d)).head ? first : undefined, tail: openEnds(parsePath(last.d)).tail ? last : undefined }
  const subs = subpaths(parsePath(last.d))
  return (subs.length === 1 || lined.length === 1) && looseLines(subs) ? { head: last, tail: last } : {}
}

/** more areas than this are cut as one outline: a PDF draws the picture once for each */
const MAX_CUT_AREAS = 64

/** whether a picture with no clear pixels hides its own fill: it is not faint, no color of it is made clear, and no crop leaves a part of the frame empty */
export const hidesFill = (el: { fx?: { alpha?: number; change?: unknown }; crop?: number[] }): boolean => el.fx?.alpha === undefined && !el.fx?.change && !el.crop?.some((v) => v < 0)

/**
 * The outline a picture is cut to, box-local px before its flips; null for its plain rectangle. It is cut to the union
 * of `areas`, each filled by itself (even-odd), as the paths of a shape are painted; `lines` is what its outline runs
 * along.
 */
export function pictureOutline(el: { geom?: string; adj?: Adj; path?: string; paths?: GeomPath[] }, w: number, h: number): { areas: string[]; lines: string[] } | null {
  const g = el.geom ?? 'rect'
  if (g === 'rect' || LINE_GEOMS.has(g)) return null
  const parts = shapeParts(el, w, h)
  // (the paths that enclose nothing to fill cut nothing: a picture is not cut away whole by them)
  let areas = parts.filter((p) => p.fill !== 'none').map((p) => p.d)
  if (!areas.length) return null
  if (areas.length > MAX_CUT_AREAS) areas = [areas.join(' ')]
  return { areas, lines: parts.filter((p) => p.stroke !== false).map((p) => p.d) }
}
