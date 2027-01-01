/**
 * A Word document as pages of drawing commands, without a browser (#48): the PDF of a document. Its text is set in the
 * host's font files (`FontBook`), its lines and pages broken by the library itself (`para.ts`, `flow.ts`), so page
 * numbers do not depend on the browser that shows it.
 */
import { fitBlocks, fitBody } from '../rel-size'
import { sectionsOf } from '../sections'
import type { FontBook } from '../../font/book'
import { imageLoader } from '../../draw/image'
import { IDENTITY, multiply, parseColor, rectPath, rotate, translate } from '../../draw/path'
import { elementItems, slideShare } from '../../pptx/draw'
import { svgItems } from '../../draw/svg-in'
import { textLine } from '../../draw/text'
import { checkTimeZone, inTimeZone } from '../../draw/zone'
import type { DrawItem, ImageData, Matrix, Page, Rgba } from '../../draw/types'
import { renderChart } from '../../xlsx/chart-svg'
import type { DocxDocument } from '../parser'
import { fitToText, framesOf, groupElement, pictureElement, turnedSize } from '../shapes'
import type { Block, DiagramModel, DocxMeta, Inline, TextFrame } from '../types'
import { stack, type Sink } from './blocks'
import { inBox, onGrid, over, type Env, type FieldValues } from './env'
import { ART_COLOR, artLines } from '../wordart'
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
  /** name on every drawing command what it is content of (`DrawItem.tag`), for a tagged PDF */
  tagged?: boolean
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
  // (sizes said as a share of the page are made of the page of their section)
  const sections = sectionsOf(blocks, meta!)
  fitBody(blocks, sections)
  const hf = async (id: string) => {
    const part = await doc.headerFooter(id)
    const sec = sections.find((s) => Object.values(s.hf).includes(id))
    return part && sec ? fitBlocks(part, sec.page) : part
  }
  return { blocks, meta: meta!, hf, notes }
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
  /** the characters no font has, said in one warning */
  const lost = new Set<string>()
  const image = imageLoader((name) => opts.part(name), warn)
  const env: Env = {
    fonts: opts.fonts,
    font: input.meta.font ?? '"Times New Roman", serif',
    size: input.meta.sz ?? 10,
    decimal: input.meta.decimal,
    addSpace: input.meta.addSpace,
    breakShort: input.meta.breakShort,
    ulTrail: input.meta.ulTrail,
    modern: input.meta.modern,
    oldTables: input.meta.oldTables,
    strict: input.meta.strict,
    lang: input.meta.lang,
    behind: input.meta.back,
    tall: Math.min(...[input.meta.page, ...input.blocks.flatMap((b) => (b.t === 'sect' ? [b.page] : []))].map((s) => (s.h - s.mt - s.mb) * PX)),
    missing: (font, chars) => {
      if (!chars) return warn(`No font file serves the text set in ${font}: it is set in Helvetica`)
      for (const c of chars) lost.add(c)
    },
    warn,
    authorColor: (author) => {
      const k = author ?? ''
      let i = authors.get(k)
      if (i === undefined) authors.set(k, (i = authors.size))
      return TRACK_COLORS[i % TRACK_COLORS.length]
    },
    object: async (x, f, behind, room, grid) => {
      const obj = await drawObject(onGrid(over(env, behind), grid?.boxes ?? grid), x, image, diagram, f, room)
      return obj && x.tc?.k === 'del' ? struckThrough(obj, parseColor(env.authorColor(x.tc.author))) : obj
    },
  }
  // a diagram is drawn as a slide draws it
  const share = slideShare()
  const diagram = (el: DiagramModel) => elementItems(el, { fonts: opts.fonts, part: opts.part, onWarning: warn, share })
  // (a date read in a time zone: the fields format it by its parts, which are those of the zone)
  const zone = opts.timeZone !== undefined ? checkTimeZone(opts.timeZone) : undefined
  const now = zone ? inTimeZone(opts.now ?? new Date(), zone) : opts.now
  const pages = await flow(env, input, { ...(now ? { now } : {}), ...(opts.limit ? { limit: opts.limit } : {}), ...(opts.tagged ? { tagged: true } : {}) })
  if (lost.size) warn(`No font file has the characters ${[...lost].slice(0, 20).join(' ')}${lost.size > 20 ? ` and ${lost.size - 20} more` : ''}: a question mark stands for each`)
  return pages
}

type Obj = { w: number; h: number; lean?: [number, number]; draw(x: number, y: number, out: DrawItem[]): void }

/** an object that a tracked change deletes: a line across it in the author's color, as through deleted text */
function struckThrough(obj: Obj, color: Rgba | null): Obj {
  if (!color) return obj
  return {
    ...obj,
    draw: (x, y, out) => {
      obj.draw(x, y, out)
      out.push({ t: 'path', d: [{ k: 'M', x, y: y + obj.h }, { k: 'L', x: x + obj.w, y }], stroke: { paint: { t: 'color', color }, width: 1.5 } })
    },
  }
}

/** a picture, chart, text box or WordArt as something drawn at a place */
async function drawObject(env: Env, x: Extract<Inline, { t: 'img' | 'box' | 'shape' }>, image: (target: string) => Promise<ImageData | null>, diagram: (el: DiagramModel) => Promise<DrawItem[]>, f: FieldValues, room = 0): Promise<Obj | null> {
  if (x.t === 'shape' && x.rule) {
    const line = room * x.rule.share
    const color = parseColor(x.rule.color)
    return { w: line, h: x.h * PX, draw: (x0, y0, out) => void (color && out.push({ t: 'path', d: rectPath(x0, y0, line, x.h * PX), fill: { t: 'color', color } })) }
  }
  if (x.hidden && !(x.t === 'img' && x.beside)) return null
  // (a text box whose width the file does not give takes the line's)
  let w = Math.max(0, x.w * PX) || (x.t === 'box' ? room : 0)
  let h = Math.max(0, x.h * PX)
  if (x.t === 'img' && x.beside) {
    // (the other shapes of its `w:pict`, beside it)
    const own = x.hidden ? null : await drawObject(env, { ...x, beside: undefined }, image, diagram, f, room)
    const side = async (d: DiagramModel | undefined): Promise<Obj | null> => {
      if (!d) return null
      const items = await diagram(d)
      return { w: d.box.w, h: d.box.h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
    }
    const all = [await side(x.beside.before), own, await side(x.beside.after)].filter((o): o is Obj => !!o)
    const tall = Math.max(0, ...all.map((o) => o.h))
    return {
      w: all.reduce((n, o) => n + o.w, 0),
      h: tall,
      draw: (x0, y0, out) => {
        let at = x0
        for (const o of all) (o.draw(at, y0 + tall - o.h, out), (at += o.w))
      },
    }
  }
  if (x.t === 'img') {
    if (!w || !h) return null
    // (a turned picture takes the room of its turned frame, its centre where the unturned one had it)
    const rot = x.group ? undefined : x.look?.rot
    const turn = turnedSize(w, h, rot)
    const lean: [number, number] | undefined = rot ? [(turn.w - w) / 2, (turn.h - h) / 2] : undefined
    ;({ w, h } = turn)
    const whole = groupElement(x)
    if (whole) {
      const items = await diagram(whole)
      return { w, h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
    }
    const img = await image(x.target)
    if (!img) return { w, h, draw: () => {} }
    if (img.type === 'image/svg+xml' && !rot) {
      try {
        const items = await svgItems(new TextDecoder().decode(img.bytes), env.fonts, { width: w, height: h, onMissing: (f) => env.missing(f) })
        return { w, h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
      } catch (e) {
        env.warn(`An SVG picture could not be drawn: ${(e as Error).message}`)
        return { w, h, draw: () => {} }
      }
    }
    if (img.type !== 'image/png' && img.type !== 'image/jpeg' && img.type !== 'image/gif' && img.type !== 'image/svg+xml') {
      env.warn(`A picture of a format that is not drawn (${img.type.replace('image/', '').toUpperCase()}) is left out`)
      return { w, h, draw: () => {} }
    }
    // (what more than the bitmap is drawn is drawn as a slide draws it)
    const pic = pictureElement(x)
    if (pic) {
      const items = await diagram({ t: 'diagram', box: { x: 0, y: 0, w, h }, w, h, els: [pic] })
      return { w, h, ...(lean ? { lean } : {}), draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
    }
    return {
      w,
      h,
      draw: (x0, y0, out) => void out.push({ t: 'image', image: img, x: x0, y: y0, w, h }),
    }
  }
  if (x.t === 'box') return textBox(env, x, w, h, diagram, f)
  if (x.chart && w && h) {
    try {
      const items = await svgItems(renderChart(x.chart, Math.max(1, Math.round(w)), Math.max(1, Math.round(h))), env.fonts, { width: w, height: h, onMissing: (f) => env.missing(f) })
      return { w, h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
    } catch (e) {
      env.warn(`A chart could not be drawn: ${(e as Error).message}`)
      return { w, h, draw: () => {} }
    }
  }
  // (a line has no height, or no width)
  if (x.diagram && (w || h)) {
    const items = [...(await diagram(x.diagram))]
    for (const { wm, box } of x.arts ?? []) (await wordArt(env, wm, box.w, box.h)).draw(box.x, box.y, items)
    return { w, h, draw: (x0, y0, out) => void out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items }) }
  }
  if (x.wm && w && h) return wordArt(env, x.wm, w, h)
  // a shape that draws nothing keeps its room
  if (!x.label && (w || h)) return { w, h, draw: () => {} }
  if (x.label && w && h) {
    env.warn(`${x.label === 'Diagram' ? 'A diagram (SmartArt)' : `A ${x.label.toLowerCase()}`} is not drawn in a PDF: its place is left empty`)
    return { w, h, draw: () => {} }
  }
  return null
}

/**
 * A text box: its shapes, and each text over its shape, within the shape's text rectangle and the text's insets, turned
 * as the shape and its text are, and cut where the box keeps its size and the text does not fit
 */
async function textBox(env: Env, x: Extract<Inline, { t: 'box' }>, w: number, h: number, diagram: (el: DiagramModel) => Promise<DrawItem[]>, f: FieldValues): Promise<Obj> {
  let drawing = x.drawing
  let height = h
  let at = 0
  const texts: { frame: TextFrame; content: Awaited<ReturnType<typeof stack>> }[] = []
  for (let frame of framesOf(x.w ? x : { ...x, w: w * 0.75 })) {
    const blocks = x.blocks.slice(at, (at += frame.n))
    if (!frame.box.w) frame = { ...frame, box: { ...frame.box, w } }
    const [l, t, r, b] = frame.margins
    const [il, it, ir, ib] = frame.ins
    const across = frame.vert ? frame.box.h - t - b - it - ib : frame.box.w - l - r - il - ir
    const content = await stack(over(inBox(env), frame.fill, frame.color), blocks, Math.max(1, across), f)
    if (frame.grow) ({ drawing, frame, height } = fitToText(drawing, frame, content.h + it + ib, height))
    texts.push({ frame, content })
  }
  const shapes = drawing ? await diagram(drawing) : []
  return {
    w,
    h: height,
    draw: (x0, y0, out) => {
      const items: DrawItem[] = [...shapes]
      for (const { frame, content } of texts) {
        const [l, t, r, b] = frame.margins
        const [il, it, ir, ib] = frame.ins
        // the shape's text rectangle, and the text's own inside its insets
        const area = { x: frame.box.x + l, y: frame.box.y + t, w: frame.box.w - l - r, h: frame.box.h - t - b }
        const inner = { w: area.w - il - ir, h: area.h - it - ib }
        // text that runs down is laid out in a box as wide as this one is high, then turned
        const down = frame.vert ? inner.w : inner.h
        const free = Math.max(0, down - content.h)
        const inked: DrawItem[] = []
        const sink: Sink = { items: inked, back: inked, anchor: () => {}, heading: () => {}, float: () => {} }
        content.draw(0, frame.anchor === 'ctr' ? free / 2 : frame.anchor === 'b' ? free : 0, sink)
        const turned: Matrix = !frame.vert ? IDENTITY : frame.vert === 'vert270' ? [0, -1, 1, 0, 0, inner.h] : [0, 1, -1, 0, inner.w, 0]
        let text: DrawItem = { t: 'group', transform: multiply(turned, translate(area.x + il, area.y + it)), items: inked }
        // (what does not fit is cut at the shape's text rectangle: a line may show in the bottom inset)
        if (!frame.grow && content.h > down + 0.5) text = { t: 'group', clip: rectPath(area.x, area.y, area.w, area.h), items: [text] }
        const turn = (frame.box.rot ?? 0) + (frame.box.flipV ? 180 : 0)
        items.push(turn % 360 ? { t: 'group', transform: rotate(turn, frame.box.x + frame.box.w / 2, frame.box.y + frame.box.h / 2), items: [text] } : text)
      }
      out.push({ t: 'group', transform: [1, 0, 0, 1, x0, y0], items })
    },
  }
}

/** WordArt text (a watermark) stretched to its shape, as wide and as high, turned and faded as it says */
async function wordArt(env: Env, wm: NonNullable<Extract<Inline, { t: 'shape' }>['wm']>, w: number, h: number): Promise<Obj> {
  const fill: Rgba = parseColor(wm.color ?? ART_COLOR) ?? { r: 192, g: 192, b: 192, a: 1 }
  const lines: { at: Matrix; items: DrawItem[] }[] = []
  for (const { text, size, base } of artLines(wm.text, h)) {
    const line = await textLine(env.fonts, text, { font: wm.font ?? env.font, size: 100, color: fill, bold: wm.b, italic: wm.i }, { onMissing: (f) => env.missing(f) })
    if (line.width > 0) lines.push({ at: [w / line.width, 0, 0, size / 100, -w / 2, base], items: line.items })
  }
  return {
    w,
    h,
    draw: (x0, y0, out) => {
      const turned = multiply(rotate(wm.rot ?? 0, 0, 0), translate(x0 + w / 2, y0 + h / 2))
      for (const { at, items } of lines) out.push({ t: 'group', transform: multiply(at, turned), ...(wm.opacity !== undefined && wm.opacity < 1 ? { opacity: wm.opacity } : {}), items })
    },
  }
}
