/**
 * A Word document as pages of drawing commands, without a browser (#48): the PDF of a document. Its text is set in the
 * host's font files (`FontBook`), its lines and pages broken by the library itself (`para.ts`, `flow.ts`), so page
 * numbers do not depend on the browser that shows it.
 */
import type { FontBook } from '../../font/book'
import { imageLoader } from '../../draw/image'
import { parseColor, parsePath, rectPath } from '../../draw/path'
import { geomPath, LINE_GEOMS } from '../../pptx/geometry'
import { svgItems } from '../../draw/svg-in'
import { textLine } from '../../draw/text'
import { checkTimeZone, inTimeZone } from '../../draw/zone'
import type { DrawItem, ImageData, Page, Rgba } from '../../draw/types'
import { renderChart } from '../../xlsx/chart-svg'
import type { DocxDocument } from '../parser'
import type { Block, DocxMeta, Inline } from '../types'
import { stack, type Sink } from './blocks'
import type { Env, FieldValues } from './env'
import { flow, type FlowInput } from './flow'
import { PX } from './para'

export type { FlowInput } from './flow'
export { pickPages } from './flow'

export interface DocxDrawOptions {
  /** the host's font files */
  fonts: FontBook
  /** a part's bytes (pictures), by its name in the package */
  part: (name: string) => Promise<Uint8Array | null>
  onWarning?: (text: string) => void
  /** the date DATE and TIME fields show (default now) */
  now?: Date
  /** the IANA time zone those fields are written in (default the process's own) */
  timeZone?: string
  /** what the pages may hold, in units of drawing (default 25M, about 1.5 GB); a test lowers it */
  limit?: number
}

/** the colors of tracked changes' authors, as the view gives them (in the order authors are met) */
const TRACK_COLORS = ['#c0392b', '#1a73e8', '#188038', '#a142f4', '#e37400', '#00838f', '#d01884', '#5f6368']

/** Reads an opened document for the layout: its blocks, page setup, headers / footers and notes. */
export async function readDocx(doc: DocxDocument): Promise<FlowInput> {
  const blocks: Block[] = []
  let meta: DocxMeta | undefined
  await doc.stream({ onBlocks: (b) => b.forEach((x) => blocks.push(x)), onMeta: (m) => (meta = m), initialHoldMs: 0 })
  // (a body that leaves a field open is one with fields the file never ends: it is read once more by the rule for
  // those, in which a field counts only when it ends in its own paragraph, so that nothing after one is hidden. A
  // sound file is read once, and its fields are fields wherever they end)
  if (doc.cutFields && !doc.fieldsCut) {
    const again = await doc.again()
    again.fieldsCut = true
    return readDocx(again)
  }
  // (a field the file never ends: its text goes as written)
  doc.unfield(blocks)
  const notes = { foot: await doc.notes('foot'), end: await doc.notes('end') }
  return { blocks, meta: meta!, hf: (id) => doc.headerFooter(id), notes }
}

/** Lays a document out as pages. */
export async function docxPages(input: FlowInput, opts: DocxDrawOptions): Promise<Page[]> {
  const warned = new Set<string>()
  const warn = (text: string) => {
    if (warned.has(text)) return
    warned.add(text)
    opts.onWarning?.(text)
  }
  const authors = new Map<string, number>()
  const image = imageLoader(opts.part, warn)
  const env: Env = {
    fonts: opts.fonts,
    font: input.meta.font ?? '"Times New Roman", serif',
    size: input.meta.sz ?? 10,
    missing: (font) => warn(`No font file serves the text set in ${font}: it is set in Helvetica`),
    warn,
    authorColor: (author) => {
      const k = author ?? ''
      let i = authors.get(k)
      if (i === undefined) authors.set(k, (i = authors.size))
      return TRACK_COLORS[i % TRACK_COLORS.length]
    },
    object: (x, f) => drawObject(env, x, image, f),
  }
  // (a date read in a time zone: the fields format it by its parts, which are those of the zone)
  const zone = opts.timeZone !== undefined ? checkTimeZone(opts.timeZone) : undefined
  const now = zone ? inTimeZone(opts.now ?? new Date(), zone) : opts.now
  return flow(env, input, { ...(now ? { now } : {}), ...(opts.limit ? { limit: opts.limit } : {}) })
}

type Obj = { w: number; h: number; draw(x: number, y: number, out: DrawItem[]): void }

/** the room a text box keeps inside its edges: Word's default insets, left / right and top / bottom (px) */
const INSET_X = 7.2 * PX
const INSET_Y = 3.6 * PX

/** a picture, chart, text box or WordArt as something drawn at a place */
async function drawObject(env: Env, x: Extract<Inline, { t: 'img' | 'box' | 'shape' }>, image: (target: string) => Promise<ImageData | null>, f: FieldValues): Promise<Obj | null> {
  const w = Math.max(0, x.w * PX)
  const h = Math.max(0, x.h * PX)
  if (x.t === 'img') {
    if (!w || !h) return null
    const img = await image(x.target)
    if (!img) return { w, h, draw: () => {} }
    if (img.type === 'image/svg+xml') {
      try {
        const items = await svgItems(new TextDecoder().decode(img.bytes), env.fonts, { width: w, height: h, onMissing: (f) => env.missing(f) })
        return { w, h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
      } catch (e) {
        env.warn(`An SVG picture could not be drawn: ${(e as Error).message}`)
        return { w, h, draw: () => {} }
      }
    }
    if (img.type !== 'image/png' && img.type !== 'image/jpeg' && img.type !== 'image/gif') {
      env.warn(`A picture of a format that is not drawn (${img.type.replace('image/', '').toUpperCase()}) is left out`)
      return { w, h, draw: () => {} }
    }
    const crop = x.crop
    return {
      w,
      h,
      draw: (x0, y0, out) => {
        if (!crop) return void out.push({ t: 'image', image: img, x: x0, y: y0, w, h })
        // the part shown stretched over the box: the whole picture larger, clipped to the box
        const [l, t, r, b] = crop
        const fw = w / Math.max(0.01, 1 - l - r)
        const fh = h / Math.max(0.01, 1 - t - b)
        out.push({ t: 'group', clip: rectPath(x0, y0, w, h), items: [{ t: 'image', image: img, x: x0 - l * fw, y: y0 - t * fh, w: fw, h: fh }] })
      },
    }
  }
  if (x.t === 'box') {
    const content = await stack(env, x.blocks, Math.max(1, w - 2 * INSET_X), f)
    const bh = Math.max(h, content.h + 2 * INSET_Y)
    const fill = x.fill ? parseColor(x.fill) : null
    const border = /^([\d.]+)px\s+\w+\s+(#[0-9a-fA-F]{6})/.exec(x.border ?? '')
    return {
      w,
      h: bh,
      draw: (x0, y0, out) => {
        if (fill) out.push({ t: 'path', d: rectPath(x0, y0, w, bh), fill: { t: 'color', color: fill } })
        const sink: Sink = { items: out, back: out, anchor: () => {}, heading: () => {}, float: () => {} }
        content.draw(x0 + INSET_X, y0 + INSET_Y, sink)
        if (border) out.push({ t: 'path', d: rectPath(x0, y0, w, bh), stroke: { paint: { t: 'color', color: parseColor(border[2])! }, width: Number(border[1]) } })
      },
    }
  }
  if (x.chart && w && h) {
    try {
      const items = await svgItems(renderChart(x.chart, Math.max(1, Math.round(w)), Math.max(1, Math.round(h))), env.fonts, { width: w, height: h, onMissing: (f) => env.missing(f) })
      return { w, h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
    } catch (e) {
      env.warn(`A chart could not be drawn: ${(e as Error).message}`)
      return { w, h, draw: () => {} }
    }
  }
  if (x.wm && w && h) return wordArt(env, x.wm, w, h)
  if (x.geo && (w || h)) {
    const g = x.geo
    const d = parsePath(geomPath(g.prst, w, h, undefined))
    const fill = !LINE_GEOMS.has(g.prst) && g.fill ? parseColor(g.fill) : null
    const line = g.line ? parseColor(g.line) : null
    if (!fill && !line) return { w, h, draw: () => {} }
    const sx = g.flipH ? -1 : 1
    const sy = g.flipV ? -1 : 1
    return {
      w,
      h,
      draw: (x0, y0, out) =>
        void out.push({
          t: 'group',
          transform: [sx, 0, 0, sy, x0 + (g.flipH ? w : 0), y0 + (g.flipV ? h : 0)],
          items: [{ t: 'path', d, ...(fill ? { fill: { t: 'color', color: fill } } : {}), ...(line ? { stroke: { paint: { t: 'color', color: line }, width: Math.max(0.5, (g.lw ?? 0.75) * PX) } } : {}) }],
        }),
    }
  }
  if (x.label && w && h) {
    env.warn(`${x.label === 'Diagram' ? 'A diagram (SmartArt)' : `A ${x.label.toLowerCase()}`} is not drawn in a PDF: its place is left empty`)
    return { w, h, draw: () => {} }
  }
  return null
}

/** WordArt text (a watermark) stretched across its shape, turned and faded as it says */
async function wordArt(env: Env, wm: NonNullable<Extract<Inline, { t: 'shape' }>['wm']>, w: number, h: number): Promise<Obj> {
  const fill: Rgba = parseColor(wm.color ?? '#c0c0c0') ?? { r: 192, g: 192, b: 192, a: 1 }
  const size = 100
  const line = await textLine(env.fonts, wm.text, { font: wm.font ?? env.font, size, color: fill }, { onMissing: (f) => env.missing(f) })
  const k = line.width > 0 ? Math.min(w / line.width, h / (size * 1.1)) : 1
  return {
    w,
    h,
    draw: (x0, y0, out) => {
      const cx = x0 + w / 2
      const cy = y0 + h / 2
      const a = ((wm.rot ?? 0) * Math.PI) / 180
      const cos = Math.cos(a) * k
      const sin = Math.sin(a) * k
      // the text's middle at the shape's middle, its baseline a third of the size below
      const tx = -line.width / 2
      const ty = size * 0.35
      out.push({
        t: 'group',
        transform: [cos, sin, -sin, cos, cx + cos * tx - sin * ty, cy + sin * tx + cos * ty],
        ...(wm.opacity !== undefined && wm.opacity < 1 ? { opacity: wm.opacity } : {}),
        items: line.items,
      })
    },
  }
}
