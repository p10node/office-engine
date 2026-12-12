/** SVG paths for common DrawingML preset geometries (box-local px). Unknown presets fall back to a rectangle. */
type Adj = Record<string, number> | undefined

const f = (n: number) => +n.toFixed(2)
const poly = (pts: [number, number][]) => 'M' + pts.map(([x, y]) => `${f(x)} ${f(y)}`).join(' L') + ' Z'
const a = (adj: Adj, name: string, def: number) => (adj?.[name] ?? def) / 100000

function ellipse(w: number, h: number) {
  const rx = w / 2
  const ry = h / 2
  return `M0 ${f(ry)} A${f(rx)} ${f(ry)} 0 1 0 ${f(w)} ${f(ry)} A${f(rx)} ${f(ry)} 0 1 0 0 ${f(ry)} Z`
}

function roundRect(w: number, h: number, r: number) {
  r = Math.min(r, w / 2, h / 2)
  return `M${f(r)} 0 H${f(w - r)} A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} V${f(h - r)} A${f(r)} ${f(r)} 0 0 1 ${f(w - r)} ${f(h)} H${f(r)} A${f(r)} ${f(r)} 0 0 1 0 ${f(h - r)} V${f(r)} A${f(r)} ${f(r)} 0 0 1 ${f(r)} 0 Z`
}

function regular(w: number, h: number, n: number, rot = -Math.PI / 2) {
  const pts: [number, number][] = []
  for (let i = 0; i < n; i++) {
    const t = rot + (i * 2 * Math.PI) / n
    pts.push([w / 2 + (w / 2) * Math.cos(t), h / 2 + (h / 2) * Math.sin(t)])
  }
  return poly(pts)
}

function star(w: number, h: number, n: number, inner: number) {
  const pts: [number, number][] = []
  for (let i = 0; i < n * 2; i++) {
    const t = -Math.PI / 2 + (i * Math.PI) / n
    const r = i % 2 ? inner : 1
    pts.push([w / 2 + (w / 2) * r * Math.cos(t), h / 2 + (h / 2) * r * Math.sin(t)])
  }
  return poly(pts)
}

/**
 * The point at `deg` on the ellipse of radii rx, ry about (cx, cy), the angle as DrawingML gives it: as seen from the
 * centre (not the ellipse's own parameter), clockwise from the right
 */
function onEllipse(cx: number, cy: number, rx: number, ry: number, deg: number): [number, number] {
  const th = (deg * Math.PI) / 180
  const t = Math.atan2(rx * Math.sin(th), ry * Math.cos(th))
  return [cx + rx * Math.cos(t), cy + ry * Math.sin(t)]
}

/** an angle of the file (60000ths of a degree) as degrees 0-360 */
const ang = (adj: Adj, name: string, def: number) => ((((adj?.[name] ?? def) / 60000) % 360) + 360) % 360

/**
 * An arc of the ellipse inscribed in w × h (less `inset` all round) from `st` clockwise to `en` (degrees): its start as
 * a move (`move`) or a line, and the arc (the other way round with `back`)
 */
function arcPath(w: number, h: number, st: number, en: number, move: boolean, inset = 0, back = false): string {
  const rx = Math.max(0, w / 2 - inset)
  const ry = Math.max(0, h / 2 - inset)
  let sweep = en - st
  if (sweep <= 0) sweep += 360
  const [x0, y0] = onEllipse(w / 2, h / 2, rx, ry, back ? en : st)
  const [x1, y1] = onEllipse(w / 2, h / 2, rx, ry, back ? st : en)
  const head = `${move ? 'M' : 'L'}${f(x0)} ${f(y0)}`
  // (a whole turn is two halves: an SVG arc whose ends meet draws nothing)
  if (sweep >= 359.99) {
    const [xm, ym] = onEllipse(w / 2, h / 2, rx, ry, (back ? en : st) + (back ? -180 : 180))
    return `${head} A${f(rx)} ${f(ry)} 0 0 ${back ? 0 : 1} ${f(xm)} ${f(ym)} A${f(rx)} ${f(ry)} 0 0 ${back ? 0 : 1} ${f(x1)} ${f(y1)}`
  }
  return `${head} A${f(rx)} ${f(ry)} 0 ${sweep > 180 ? 1 : 0} ${back ? 0 : 1} ${f(x1)} ${f(y1)}`
}

/** a brace `{` in a box w × h: curls `r` high, its point at `mid` down (mirrored for `}`) */
function brace(w: number, h: number, r: number, mid: number, right: boolean): string {
  const X = (x: number) => f(right ? w - x : x)
  const sw = (cw: boolean) => ((cw ? 1 : 0) ^ (right ? 1 : 0))
  const rx = f(w / 2)
  const ry = f(r)
  return `M${X(w)} ${f(h)} A${rx} ${ry} 0 0 ${sw(true)} ${X(w / 2)} ${f(h - r)} V${f(mid + r)} A${rx} ${ry} 0 0 ${sw(false)} ${X(0)} ${f(mid)} A${rx} ${ry} 0 0 ${sw(false)} ${X(w / 2)} ${f(mid - r)} V${f(r)} A${rx} ${ry} 0 0 ${sw(true)} ${X(w)} 0`
}

/** a bracket `[` with round corners `r` high (mirrored for `]`) */
function bracket(w: number, h: number, r: number, right: boolean): string {
  const X = (x: number) => f(right ? w - x : x)
  const sw = right ? 0 : 1
  return `M${X(w)} ${f(h)} A${f(w)} ${f(r)} 0 0 ${sw} ${X(0)} ${f(h - r)} V${f(r)} A${f(w)} ${f(r)} 0 0 ${sw} ${X(w)} 0`
}

/**
 * The area an open preset fills, where it is not the outline closed by a straight line (as its own fill path is for
 * brackets and braces): an arc fills its pie, a pair of brackets the rounded box between them; null otherwise
 */
export function geomFillPath(geom: string, w: number, h: number, adj: Adj): string | null {
  if (geom === 'arc') return `M${f(w / 2)} ${f(h / 2)} ` + arcPath(w, h, ang(adj, 'adj1', 16200000), ang(adj, 'adj2', 0), false) + ' Z'
  if (geom === 'bracketPair') return roundRect(w, h, Math.min(w / 2, h / 2, Math.min(w, h) * a(adj, 'adj', 16667)))
  return null
}

export const LINE_GEOMS = new Set(['line', 'straightConnector1', 'bentConnector2', 'bentConnector3', 'bentConnector4', 'curvedConnector3', 'curvedConnector2', 'curvedConnector4'])

export function geomPath(geom: string, w: number, h: number, adj: Adj): string {
  const ss = Math.min(w, h)
  switch (geom) {
    case 'ellipse':
    case 'flowChartConnector':
    case 'cloud':
      return ellipse(w, h)
    case 'roundRect':
    case 'flowChartAlternateProcess':
      return roundRect(w, h, ss * a(adj, 'adj', 16667))
    case 'flowChartTerminator':
      return roundRect(w, h, h / 2)
    case 'triangle': {
      const x = w * a(adj, 'adj', 50000)
      return poly([[x, 0], [w, h], [0, h]])
    }
    case 'rtTriangle':
      return poly([[0, 0], [w, h], [0, h]])
    case 'diamond':
    case 'flowChartDecision':
      return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]])
    case 'parallelogram':
    case 'flowChartInputOutput': {
      const o = ss * a(adj, 'adj', 25000)
      return poly([[o, 0], [w, 0], [w - o, h], [0, h]])
    }
    case 'trapezoid': {
      const o = ss * a(adj, 'adj', 25000)
      return poly([[o, 0], [w - o, 0], [w, h], [0, h]])
    }
    case 'pentagon':
      return regular(w, h, 5)
    case 'hexagon': {
      const o = ss * a(adj, 'adj', 25000)
      return poly([[o, 0], [w - o, 0], [w, h / 2], [w - o, h], [o, h], [0, h / 2]])
    }
    case 'heptagon':
      return regular(w, h, 7)
    case 'octagon': {
      const o = ss * a(adj, 'adj', 29289)
      return poly([[o, 0], [w - o, 0], [w, o], [w, h - o], [w - o, h], [o, h], [0, h - o], [0, o]])
    }
    case 'decagon':
      return regular(w, h, 10)
    case 'dodecagon':
      return regular(w, h, 12)
    // the inner radius, from the shape's `adj` (a 50000th of the outer one), the defaults of the presets
    case 'star4':
    case 'star5':
    case 'star6':
    case 'star7':
    case 'star8':
    case 'star10':
    case 'star12':
    case 'star16':
    case 'star24':
    case 'star32': {
      const n = Number(geom.slice(4))
      const def = ({ 4: 12500, 5: 19098, 6: 28868, 7: 34601, 8: 38250, 10: 42533 } as Record<number, number>)[n] ?? 37500
      return star(w, h, n, Math.min(1, 2 * a(adj, 'adj', def)))
    }
    case 'homePlate': {
      const o = ss * a(adj, 'adj', 50000)
      return poly([[0, 0], [w - o, 0], [w, h / 2], [w - o, h], [0, h]])
    }
    case 'chevron': {
      const o = ss * a(adj, 'adj', 50000)
      return poly([[0, 0], [w - o, 0], [w, h / 2], [w - o, h], [0, h], [o, h / 2]])
    }
    case 'rightArrow':
    case 'leftArrow': {
      const t = h * a(adj, 'adj1', 50000)
      const hl = ss * a(adj, 'adj2', 50000)
      const y0 = (h - t) / 2
      const pts: [number, number][] = [[0, y0], [w - hl, y0], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y0 + t], [0, y0 + t]]
      return poly(geom === 'leftArrow' ? pts.map(([x, y]) => [w - x, y]) : pts)
    }
    case 'upArrow':
    case 'downArrow': {
      const t = w * a(adj, 'adj1', 50000)
      const hl = ss * a(adj, 'adj2', 50000)
      const x0 = (w - t) / 2
      const pts: [number, number][] = [[x0, h], [x0, hl], [0, hl], [w / 2, 0], [w, hl], [x0 + t, hl], [x0 + t, h]]
      return poly(geom === 'downArrow' ? pts.map(([x, y]) => [x, h - y]) : pts)
    }
    case 'leftRightArrow': {
      const t = h * a(adj, 'adj1', 50000)
      const hl = ss * a(adj, 'adj2', 50000)
      const y0 = (h - t) / 2
      return poly([[0, h / 2], [hl, 0], [hl, y0], [w - hl, y0], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y0 + t], [hl, y0 + t], [hl, h]])
    }
    case 'plus':
    case 'mathPlus': {
      const o = ss * a(adj, 'adj', 25000)
      return poly([[o, 0], [w - o, 0], [w - o, o], [w, o], [w, h - o], [w - o, h - o], [w - o, h], [o, h], [o, h - o], [0, h - o], [0, o], [o, o]])
    }
    case 'snip1Rect': {
      const o = ss * a(adj, 'adj', 16667)
      return poly([[0, 0], [w - o, 0], [w, o], [w, h], [0, h]])
    }
    case 'snip2SameRect': {
      const o = ss * a(adj, 'adj1', 16667)
      return poly([[o, 0], [w - o, 0], [w, o], [w, h], [0, h], [0, o]])
    }
    case 'round1Rect': {
      // the top right corner only
      const r = Math.min(ss / 2, ss * a(adj, 'adj', 16667))
      return `M0 0 H${f(w - r)} A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} V${f(h)} H0 Z`
    }
    case 'round2SameRect': {
      // the two top corners (adj1), the two bottom ones (adj2, none by default)
      const r = Math.min(ss / 2, ss * a(adj, 'adj1', 16667))
      const q = Math.min(ss / 2, ss * a(adj, 'adj2', 0))
      return (
        `M${f(r)} 0 H${f(w - r)} A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} V${f(h - q)}` +
        (q ? ` A${f(q)} ${f(q)} 0 0 1 ${f(w - q)} ${f(h)} H${f(q)} A${f(q)} ${f(q)} 0 0 1 0 ${f(h - q)}` : ` H0`) +
        ` V${f(r)} A${f(r)} ${f(r)} 0 0 1 ${f(r)} 0 Z`
      )
    }
    case 'can':
    case 'flowChartMagneticDisk': {
      const ry = ss * a(adj, 'adj', 25000) / 2
      return `M0 ${f(ry)} A${f(w / 2)} ${f(ry)} 0 0 1 ${f(w)} ${f(ry)} V${f(h - ry)} A${f(w / 2)} ${f(ry)} 0 0 1 0 ${f(h - ry)} Z M0 ${f(ry)} A${f(w / 2)} ${f(ry)} 0 0 0 ${f(w)} ${f(ry)}`
    }
    case 'donut': {
      const t = ss * a(adj, 'adj', 25000)
      return ellipse(w, h) + ` M${f(t)} ${f(h / 2)} A${f(w / 2 - t)} ${f(h / 2 - t)} 0 1 1 ${f(w - t)} ${f(h / 2)} A${f(w / 2 - t)} ${f(h / 2 - t)} 0 1 1 ${f(t)} ${f(h / 2)} Z`
    }
    case 'heart':
      return `M${f(w / 2)} ${f(h * 0.25)} C${f(w / 2)} 0 0 0 0 ${f(h * 0.3)} C0 ${f(h * 0.6)} ${f(w / 2)} ${f(h * 0.8)} ${f(w / 2)} ${f(h)} C${f(w / 2)} ${f(h * 0.8)} ${f(w)} ${f(h * 0.6)} ${f(w)} ${f(h * 0.3)} C${f(w)} 0 ${f(w / 2)} 0 ${f(w / 2)} ${f(h * 0.25)} Z`
    case 'wedgeRectCallout':
    case 'wedgeRoundRectCallout': {
      const tx = w / 2 + w * a(adj, 'adj1', -20833)
      const ty = h / 2 + h * a(adj, 'adj2', 62500)
      return poly([[0, 0], [w, 0], [w, h], [w * 0.58, h], [tx, ty], [w * 0.42, h], [0, h]])
    }
    case 'arc':
      // (open: its line ends are drawn)
      return arcPath(w, h, ang(adj, 'adj1', 16200000), ang(adj, 'adj2', 0), true)
    case 'pie':
      return `M${f(w / 2)} ${f(h / 2)} ` + arcPath(w, h, ang(adj, 'adj1', 0), ang(adj, 'adj2', 16200000), false) + ' Z'
    case 'chord':
      return arcPath(w, h, ang(adj, 'adj1', 2700000), ang(adj, 'adj2', 16200000), true) + ' Z'
    case 'blockArc': {
      const st = ang(adj, 'adj1', 10800000)
      const en = ang(adj, 'adj2', 0)
      const t = ss * Math.min(0.5, a(adj, 'adj3', 25000))
      return arcPath(w, h, st, en, true) + ' ' + arcPath(w, h, st, en, false, t, true) + ' Z'
    }
    case 'frame': {
      const t = ss * Math.min(0.5, a(adj, 'adj1', 12500))
      return `M0 0 H${f(w)} V${f(h)} H0 Z M${f(t)} ${f(t)} V${f(h - t)} H${f(w - t)} V${f(t)} Z`
    }
    case 'leftBracket':
    case 'rightBracket':
      return bracket(w, h, Math.min(h / 2, ss * a(adj, 'adj', 8333)), geom === 'rightBracket')
    case 'bracketPair': {
      const r = Math.min(w / 2, h / 2, ss * a(adj, 'adj', 16667))
      return `M${f(r)} ${f(h)} A${f(r)} ${f(r)} 0 0 1 0 ${f(h - r)} V${f(r)} A${f(r)} ${f(r)} 0 0 1 ${f(r)} 0 M${f(w - r)} 0 A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} V${f(h - r)} A${f(r)} ${f(r)} 0 0 1 ${f(w - r)} ${f(h)}`
    }
    case 'leftBrace':
    case 'rightBrace': {
      const mid = h * Math.min(1, Math.max(0, a(adj, 'adj2', 50000)))
      const r = Math.min(ss * a(adj, 'adj1', 8333), mid / 2, (h - mid) / 2)
      return brace(w, h, r, mid, geom === 'rightBrace')
    }
    case 'line':
    case 'straightConnector1':
      return `M0 0 L${f(w)} ${f(h)}`
    case 'bentConnector2':
      return `M0 0 H${f(w)} V${f(h)}`
    case 'bentConnector3': {
      const x = w * a(adj, 'adj1', 50000)
      return `M0 0 H${f(x)} V${f(h)} H${f(w)}`
    }
    case 'bentConnector4':
      return `M0 0 H${f(w / 2)} V${f(h)} H${f(w)}`
    case 'curvedConnector2':
    case 'curvedConnector3':
    case 'curvedConnector4':
      return `M0 0 C${f(w / 2)} 0 ${f(w / 2)} ${f(h)} ${f(w)} ${f(h)}`
    default:
      return `M0 0 H${f(w)} V${f(h)} H0 Z`
  }
}
