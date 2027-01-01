/** The paths of a DrawingML custom geometry, put together from the commands of other formats. */

/** one a:path of a custom geometry */
export interface SubPath {
  d: string
  fill: boolean
  stroke: boolean
  /** shading of the fill: darken, darkenLess, lighten, lightenLess */
  shade?: string
}

/**
 * The nearest whole number. Browsers differ in the last digit of a sine: a value that is a half but for that digit is
 * taken for the half first, or the same file would be another document in each of them.
 */
export const whole = (v: number) => Math.round(Math.round(v * 1024) / 1024)

/** a coordinate as Office reads it: whole, in 32 bits */
export const coord = (v: number) => Math.max(-0x7fffffff, Math.min(0x7fffffff, whole(v)))

/**
 * What the outlines of one file may take together, in characters (those of the largest drawings there are take a
 * twentieth of it). A shape whose outline goes past it is drawn as a rectangle, and so are those after it.
 */
export interface Room {
  left: number
}
export const outlineRoom = (): Room => ({ left: 20_000_000 })

/** DrawingML path commands from source coordinates mapped into the space of the path */
export class PathBuilder {
  paths: SubPath[] = []
  private cur: SubPath = { d: '', fill: true, stroke: true }
  /** current point and subpath start, in source coordinates */
  x = 0
  y = 0
  private sx = 0
  private sy = 0
  private closed = false
  /** a subpath not closed (drawn as a line, not filled) */
  unclosed = false
  private started = false

  constructor(
    private map: (x: number, y: number) => [number, number],
    private room = outlineRoom(),
  ) {}

  private add(xml: string) {
    this.room.left -= xml.length
    if (this.room.left < 0) throw new RangeError('no room for more outlines')
    this.cur.d += xml
  }

  private pt(x: number, y: number): string {
    const [X, Y] = this.map(x, y)
    if (!Number.isFinite(X) || !Number.isFinite(Y)) throw new Error('bad point')
    return `<a:pt x="${coord(X)}" y="${coord(Y)}"/>`
  }

  moveTo(x: number, y: number) {
    if (this.started && !this.closed) this.unclosed = true
    this.add(`<a:moveTo>${this.pt(x, y)}</a:moveTo>`)
    this.x = this.sx = x
    this.y = this.sy = y
    this.started = true
    this.closed = false
  }

  lineTo(x: number, y: number) {
    if (!this.started) return this.moveTo(x, y)
    this.add(`<a:lnTo>${this.pt(x, y)}</a:lnTo>`)
    this.x = x
    this.y = y
  }

  cubic(x1: number, y1: number, x2: number, y2: number, x: number, y: number) {
    if (!this.started) this.moveTo(this.x, this.y)
    this.add(`<a:cubicBezTo>${this.pt(x1, y1)}${this.pt(x2, y2)}${this.pt(x, y)}</a:cubicBezTo>`)
    this.x = x
    this.y = y
  }

  quad(x1: number, y1: number, x: number, y: number) {
    if (!this.started) this.moveTo(this.x, this.y)
    this.add(`<a:quadBezTo>${this.pt(x1, y1)}${this.pt(x, y)}</a:quadBezTo>`)
    this.x = x
    this.y = y
  }

  close() {
    if (!this.started) return
    this.add('<a:close/>')
    this.x = this.sx
    this.y = this.sy
    this.closed = true
  }

  /** an elliptical arc as cubic Béziers: center, radii, start parameter and sweep (radians, y down) */
  arc(cx: number, cy: number, rx: number, ry: number, t0: number, dt: number, move: boolean) {
    const at = (t: number): [number, number] => [cx + rx * Math.cos(t), cy + ry * Math.sin(t)]
    const [x0, y0] = at(t0)
    if (move) this.moveTo(x0, y0)
    else this.lineTo(x0, y0)
    if (!rx || !ry || !dt) return
    const n = Math.min(16, Math.max(1, Math.ceil(Math.abs(dt) / (Math.PI / 2) - 1e-9)))
    const d = dt / n
    const k = (4 / 3) * Math.tan(d / 4)
    for (let i = 0; i < n; i++) {
      const a = t0 + i * d
      const b = a + d
      const [ax, ay] = at(a)
      const [bx, by] = at(b)
      this.cubic(ax - k * rx * Math.sin(a), ay + k * ry * Math.cos(a), bx + k * rx * Math.sin(b), by - k * ry * Math.cos(b), bx, by)
    }
  }

  /**
   * the arc of the ellipse in the box `x1`, `y1`, `x2`, `y2` between the rays to two points, clockwise or
   * counterclockwise on the page: a whole turn when they are the same one; `move`: without a line to its start
   */
  arcBetween(x1: number, y1: number, x2: number, y2: number, x3: number, y3: number, x4: number, y4: number, clockwise: boolean, move: boolean) {
    const cx = (x1 + x2) / 2
    const cy = (y1 + y2) / 2
    const rx = Math.abs(x2 - x1) / 2
    const ry = Math.abs(y2 - y1) / 2
    // (Office writes every arc twice into an OpenDocument path, once each way, and the one that is not meant without a size)
    if (!rx && !ry) return
    if (!rx || !ry) return this.lineTo(x4, y4)
    const ts = Math.atan2((y3 - cy) / ry, (x3 - cx) / rx)
    const te = Math.atan2((y4 - cy) / ry, (x4 - cx) / rx)
    let dt = te - ts
    if (clockwise) {
      if (dt <= 0) dt += 2 * Math.PI
    } else if (dt >= 0) dt -= 2 * Math.PI
    this.arc(cx, cy, rx, ry, ts, dt, move)
  }

  /** a quarter of an ellipse from the current point, which it leaves along x or along y */
  quadrant(x: number, y: number, alongX: boolean) {
    const x0 = this.x
    const y0 = this.y
    const k = 0.5522847498
    if (alongX) this.cubic(x0 + k * (x - x0), y0, x, y + k * (y0 - y), x, y)
    else this.cubic(x0, y0 + k * (y - y0), x + k * (x0 - x), y, x, y)
  }

  /** ends the current path: what follows is painted over it */
  end() {
    // (each path is an element of its own)
    if (this.cur.d) {
      this.room.left -= 80
      this.paths.push(this.cur)
    }
    if (this.started && !this.closed) this.unclosed = true
    this.cur = { d: '', fill: true, stroke: true }
    this.started = false
    this.closed = false
  }

  noFill() {
    this.cur.fill = false
  }

  noStroke() {
    this.cur.stroke = false
  }

  shade(mode: string) {
    this.cur.shade = mode
  }
}

/**
 * The paths in an order that shows what Office does, which fills all paths of a shape before it draws their lines:
 * those without a line first, those without a fill last.
 */
export const fillsFirst = (paths: SubPath[]): SubPath[] => {
  const rank = (p: SubPath) => (p.stroke ? (p.fill ? 1 : 2) : 0)
  return [...paths].sort((a, b) => rank(a) - rank(b))
}

/** the a:path elements of paths in a space `w` × `h` */
export const pathsXml = (paths: SubPath[], w: number, h: number) =>
  paths.map((p) => `<a:path w="${w}" h="${h}"${p.fill ? (p.shade ? ` fill="${p.shade}"` : '') : ' fill="none"'}${p.stroke ? '' : ' stroke="0"'}>${p.d}</a:path>`).join('')
