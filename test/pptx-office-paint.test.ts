/** Gradients, outlines, picture fills and shadows of a slide as PowerPoint draws them: the model, the screen, the PDF. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { bounds, multiply } from '../src/core/draw/path'
import type { DrawItem, Matrix, Paint } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { writePdf } from '../src/core/pdf/writer'
import { slidePage } from '../src/core/pptx/draw'
import { gradientCss, gradientPaint } from '../src/core/pptx/gradient'
import type { Gradient, SlideEl, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { said } from './_gradient'
import { testFont } from './font-builder'
import { png } from './iwork-builder'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const SLIDE = 'ppt/slides/slide1.xml'

const emu = (px: number) => Math.round(px * 9525)
const rgb = (hex: string, alpha = 100) => `<a:srgbClr val="${hex}">${alpha < 100 ? `<a:alpha val="${alpha * 1000}"/>` : ''}</a:srgbClr>`
const solid = (hex: string, alpha = 100) => `<a:solidFill>${rgb(hex, alpha)}</a:solidFill>`
const [YELLOW, RED] = [rgb('FFFF00'), rgb('C00000')]
const lin = (deg: number) => `<a:lin ang="${deg * 60000}" scaled="0"/>`
const round = (to = '', tile = '', kind = 'circle') => `<a:path path="${kind}"><a:fillToRect ${to}/></a:path>${tile && `<a:tileRect ${tile}/>`}`
const grad = (way: string, a = YELLOW, b = RED, attrs = '') => `<a:gradFill${attrs}><a:gsLst><a:gs pos="0">${a}</a:gs><a:gs pos="100000">${b}</a:gs></a:gsLst>${way}</a:gradFill>`
interface More { geom?: string; av?: string; xf?: string; at?: [number, number, number, number]; after?: string }
const frame = ({ geom = 'rect', av = '', xf = '', at: [x, y, w, h] = [0, 0, 100, 100] }: More) =>
  `<a:xfrm${xf}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst>${av}</a:avLst></a:prstGeom>`
const sp = (id: number, spPr: string, more: More = {}) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${frame(more)}${spPr}</p:spPr>${more.after ?? ''}</p:sp>`
const text = (rPr: string, attrs = '') => `<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3600"${attrs}>${rPr}<a:latin typeface="Test Em"/></a:rPr><a:t>AB</a:t></a:r></a:p></p:txBody>`

/** the sample deck, its first slide holding only `shapes` */
function deck(shapes: string, parts: Record<string, (xml: string) => string> = {}, files: Record<string, Uint8Array> = {}): Uint8Array {
  const z = { ...SAMPLE }
  z[SLIDE] = strToU8(strFromU8(z[SLIDE]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${shapes}</p:spTree>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/></Relationships>'))
  z['ppt/media/p.png'] = png(8, 4, [220, 40, 40], [30, 90, 220]) as Uint8Array<ArrayBuffer>
  for (const [p, edit] of Object.entries(parts)) z[p] = strToU8(edit(strFromU8(z[p])))
  return zipSync({ ...z, ...files })
}

async function open(src: Uint8Array) {
  const engine = new Engine(() => {})
  await engine.open(new Blob([src as BlobPart]), { name: 'deck.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const xml = async () => {
    const out = (await engine.call('save', [])) as { blob?: Blob } | Blob
    return strFromU8(unzipSync(new Uint8Array(await (out instanceof Blob ? out : out.blob!).arrayBuffer()))[SLIDE])
  }
  const page = () => {
    const z = unzipSync(src)
    return slidePage(model, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (n) => z[n] ?? null })
  }
  return { engine, model, xml, page }
}

const own = <T extends SlideEl['t'] = 'shape'>(m: SlideModel, top: number, t = 'shape' as T) => m.els.find((e) => e.top === top && e.t === t) as Extract<SlideEl, { t: T }>
type PathItem = Extract<DrawItem, { t: 'path' }>
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? [i, ...flat(i.items)] : [i]))
const paths = (items: DrawItem[]) => flat(items).filter((i): i is PathItem => i.t === 'path')
const pdfText = async (page: Awaited<ReturnType<typeof slidePage>>) => {
  const bytes = await writePdf([page])
  const s = new TextDecoder('latin1').decode(bytes)
  let out = s.replace(/stream\r?\n.*?endstream/gs, '')
  for (const m of s.matchAll(/stream\r?\n/g)) {
    try {
      const at = m.index! + m[0].length
      out += '\n' + (await new Response(new Blob([bytes.slice(at, s.indexOf('\nendstream', at))]).stream().pipeThrough(new DecompressionStream('deflate'))).text())
    } catch {
      // (not a packed one)
    }
  }
  return out
}

// ------------------------------------------------------------------ gradients

describe('a gradient', () => {
  const two = '#ffff00 0%, #c00000 100%'
  const box = { x: 0, y: 0, w: 200, h: 100 }
  const G = (path: Gradient['path'], stops = [{ at: 0, c: '#ffff00' }, { at: 1, c: '#c00000' }]): Gradient => ({ stops, path })
  /** the color a page paints at a point: the last circle over it from the first to the last, the outermost where none is */
  const shown = (p: Exclude<Paint, { t: 'color' }>, x: number, y: number): number => {
    if (p.t !== 'radial') throw new Error('not round')
    const r0 = p.fr ?? 0
    const [dx, dy, dr, qx, qy] = [p.cx - p.fx, p.cy - p.fy, p.r - r0, x - p.fx, y - p.fy]
    const [a, b, c] = [dx * dx + dy * dy - dr * dr, qx * dx + qy * dy + r0 * dr, qx * qx + qy * qy - r0 * r0]
    const root = Math.sqrt(Math.max(0, b * b - a * c))
    const t = [(b + root) / a, (b - root) / a].sort((m, n) => n - m).find((t) => r0 + t * dr >= 0)!
    const at = Math.min(1, Math.max(0, t))
    // (as a part of the way from yellow to red: the green, which is 255 and 0)
    const g = p.stops.map((s) => [s.at, s.color.g] as const)
    return 1 - (g[0][1] + (g[1][1] - g[0][1]) * at) / 255
  }

  test('keeps its stops, its way and its rectangles as the file has them', async () => {
    const many = `<a:gradFill><a:gsLst><a:gs pos="100000">${RED}</a:gs><a:gs pos="12500">${YELLOW}</a:gs><a:gs pos="0">${rgb('00FF00', 40)}</a:gs></a:gsLst>${lin(30)}</a:gradFill>`
    const { model } = await open(deck(sp(10, many) + sp(11, grad(round('r="100000" b="100000"', 'l="-100000" t="-100000"'))) + sp(12, grad(round('l="50000" t="-80000" r="50000" b="180000"', '', 'shape'))) + sp(13, grad(round('', 'r="20000"'), YELLOW, RED, ' rotWithShape="0"'), { xf: ' rot="5400000"' })))
    expect(own(model, 10).fill).toEqual({ t: 'grad', grad: { stops: [{ at: 0, c: 'rgba(0,255,0,0.4)' }, { at: 0.125, c: '#ffff00' }, { at: 1, c: '#c00000' }], ang: 30 } })
    expect([11, 12, 13].map((id) => said(own(model, id).fill))).toEqual([
      `radial-gradient(circle at 0% 0%, ${two}) tile -1 -1 0 0`,
      `radial-gradient(circle at 50% -80%, ${two})`,
      // (turned a quarter: the right of the slide is where the shape has its top)
      `radial-gradient(circle, ${two}) tile 0 0.2 0 0`,
    ])
  })

  test('of the style under a gradient that says no way of its own brings its outer rectangle too', async () => {
    const theme = (x: string) => x.replace(/(<a:fillStyleLst>)<a:solidFill>.*?<\/a:solidFill>/s, `$1${grad(round('r="100000" b="100000"', 'l="-100000" t="-100000"'))}`)
    const style = '<p:style><a:lnRef idx="0"/><a:fillRef idx="1"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style>'
    const { model } = await open(deck(sp(10, grad('', rgb('000000'), rgb('FFFFFF')), { after: style }) + sp(11, grad(round(), rgb('000000'), rgb('FFFFFF')), { after: style }) + sp(12, grad(lin(0)), { after: style }), { 'ppt/theme/theme1.xml': theme }))
    expect([10, 11, 12].map((id) => said(own(model, id).fill))).toEqual(['radial-gradient(circle at 0% 0%, #000000 0%, #ffffff 100%) tile -1 -1 0 0', 'radial-gradient(circle, #000000 0%, #ffffff 100%)', `linear-gradient(90deg, ${two})`])
  })

  test('around a corner or a point outside ends at the circle through the corners of the box (#1654)', () => {
    // (as PowerPoint has it: the two corners beside the first color have the last one too)
    const corner = gradientPaint(G({ kind: 'circle', to: [0, 0, 1, 1] }), box)!
    expect(shown(corner, 200, 0)).toBeCloseTo(1, 2)
    expect(shown(corner, 0, 100)).toBeCloseTo(1, 2)
    expect(shown(corner, 100, 50)).toBeCloseTo(0.5, 2)
    // the point above the box, as in the theme of Office 2007: from .35 at the middle of the top to 1 at the lower corners
    const above = gradientPaint(G({ kind: 'circle', to: [0.5, -0.8, 0.5, 1.8] }), { x: 0, y: 0, w: 100, h: 100 })!
    expect(above).toMatchObject({ t: 'radial', fr: Math.hypot(50, 50) })
    expect(shown(above, 0, 100)).toBeCloseTo(1, 2)
    expect(shown(above, 50, 0)).toBeCloseTo(80 / (130 + Math.hypot(50, 50)), 2)
    expect(shown(above, 50, 100)).toBeGreaterThan(shown(above, 50, 0))
    // the box wide enough for the point to be inside its circle: no longer from the outside in
    expect(gradientPaint(G({ kind: 'circle', to: [0.5, -0.8, 0.5, 1.8] }), { x: 0, y: 0, w: 400, h: 100 })).not.toHaveProperty('fr')
    // circles about the middle, and those of the presets of PowerPoint about a corner, are as they were
    expect(gradientPaint(G({ kind: 'circle', to: [0.5, 0.5, 0.5, 0.5] }), box)).toMatchObject({ cx: 100, cy: 50, fx: 100, fy: 50, r: Math.hypot(100, 50) })
    expect(gradientPaint(G({ kind: 'circle', to: [0, 0, 1, 1], tile: [-1, -1, 0, 0] }), box)).toMatchObject({ cx: 0, cy: 0, fx: 0, fy: 0, r: Math.hypot(200, 100) })
    // an outer circle that leaves some of the box out, the point outside of it: nothing is left unpainted
    expect(gradientPaint(G({ kind: 'circle', to: [0.9, 0.9, 0.1, 0.1], tile: [0, 0, 0.8, 0.8] }), box)).not.toHaveProperty('fr')
  })

  test('is a gradient of CSS where there is such a one, else a picture; the same text for the same gradient', () => {
    const stops = [{ at: 0, c: '#ffff00' }, { at: 1, c: '#c00000' }]
    expect(gradientCss({ stops, ang: 90 })).toBe(`linear-gradient(180deg, ${two})`)
    expect(gradientCss(G({ kind: 'circle', to: [0.5, 0.5, 0.5, 0.5] }), [80, 20])).toBe(`radial-gradient(circle, ${two})`)
    expect(gradientCss(G({ kind: 'circle', to: [0, 0, 1, 1], tile: [-1, -1, 0, 0] }), [80, 20])).toBe(`radial-gradient(circle at 0% 0%, ${two})`)
    const corner = G({ kind: 'circle', to: [0, 0, 1, 1] })
    const css = gradientCss(corner, [80, 20])
    expect(css).toStartWith('url("data:image/svg+xml,')
    // (a page that lets no such picture in has the nearest CSS under it)
    expect(css).toEndWith(`, radial-gradient(circle at 0% 0%, ${two})`)
    expect(gradientCss(corner, [80, 20])).toBe(css)
    // Around a point far above a box of a size not known (letters are): whether that is outside its circle goes by how
    // wide the box is, and a gradient of SVG from there would be of the last color all over. Circles are right in any.
    const above = G({ kind: 'circle', to: [0.5, -0.8, 0.5, 1.8] })
    expect(gradientCss(above, undefined, true)).toContain(encodeURIComponent('<circle '))
    expect(gradientCss(corner, undefined, true)).not.toContain(encodeURIComponent('<circle '))
    // nothing but numbers and colors goes in: what is no color is left out
    const bad = { stops: [{ at: 0, c: '#fff"/><script>' }, { at: '1 url(x)' as never, c: '#000000' }, { at: 1, c: 'url(x)' }], ang: 0 }
    expect(gradientCss(bad)).toBe('')
    expect(gradientCss({ ...bad, stops, ang: '0deg, url(x)' as never })).not.toContain('url')
  })

  test('to a color that is clear mixes color and opacity each by itself (#1660)', () => {
    const css = gradientCss({ stops: [{ at: 0, c: '#ff0000' }, { at: 1, c: 'rgba(0,0,255,0)' }], ang: 0 })
    // what a browser makes of it (it mixes the colors by how opaque they are) at places between the stops
    const stops = [...css.matchAll(/(#[0-9a-f]{6}|rgba?\([^)]*\)) ([\d.]+)%/g)].map((m) => {
      const c = m[1].startsWith('#') ? [255, 0, 0, 1] : m[1].match(/[\d.]+/g)!.map(Number)
      return { at: Number(m[2]) / 100, c }
    })
    for (const t of [0.05, 0.3, 0.5, 0.8, 0.95]) {
      const i = stops.findIndex((s) => s.at >= t)
      const [a, b] = [stops[i - 1], stops[i]]
      const k = (t - a.at) / (b.at - a.at)
      const alpha = a.c[3] + (b.c[3] - a.c[3]) * k
      const red = (a.c[0] * a.c[3] * (1 - k) + b.c[0] * b.c[3] * k) / alpha
      expect([t, Math.abs(red * alpha - 255 * (1 - t) * (1 - t)) < 1.5, Math.abs(alpha - (1 - t)) < 0.001]).toEqual([t, true, true])
    }
    // the same color at both ends, or the same opacity: no more stops than the file's
    expect(gradientCss({ stops: [{ at: 0, c: '#ff0000' }, { at: 1, c: 'rgba(255,0,0,0)' }], ang: 0 }).split('%').length).toBe(3)
    expect(gradientCss({ stops: [{ at: 0, c: 'rgba(255,0,0,0.5)' }, { at: 1, c: 'rgba(0,0,255,0.5)' }], ang: 0 }).split('%').length).toBe(3)
  })

  test('of an outline, a line, a picture\'s line and the outline of text is kept whole (#1653)', async () => {
    const blue = '#ff0000 0%, #0000ff 100%'
    const across = grad(lin(0), rgb('FF0000'), rgb('0000FF'))
    const ln = (more = '') => `<a:ln w="${emu(10)}">${across}${more}</a:ln>`
    const pic = `<p:pic><p:nvPicPr><p:cNvPr id="12" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${frame({})}${ln()}</p:spPr></p:pic>`
    const theme = (x: string) => x.replace(/<a:lnStyleLst>\s*<a:ln[^>]*>.*?<\/a:ln>/s, `<a:lnStyleLst><a:ln w="38100">${grad(lin(90), '<a:schemeClr val="phClr"/>', rgb('FFFFFF'))}</a:ln>`)
    const style = `<p:style><a:lnRef idx="1">${rgb('00B050')}</a:lnRef><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style>`
    const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="15" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${across}</p:grpSpPr>${sp(16, '<a:noFill/><a:ln w="12700"><a:grpFill/></a:ln>')}</p:grpSp>`
    const d = await open(
      deck(sp(10, `<a:noFill/>${ln()}`) + sp(11, ln('<a:tailEnd type="triangle"/>'), { geom: 'line', at: [0, 0, 200, 0] }) + pic + sp(13, '', { after: text(`<a:ln w="${emu(4)}">${across}</a:ln><a:noFill/>`) }) + sp(14, '', { after: style }) + group, { 'ppt/theme/theme1.xml': theme }),
    )
    for (const id of [10, 11]) expect(own(d.model, id).stroke).toMatchObject({ c: '#ff0000', w: 10 })
    expect(said(own(d.model, 10).stroke!.grad)).toBe(`linear-gradient(90deg, ${blue})`)
    expect(said(own(d.model, 12, 'pic').stroke!.grad)).toBe(`linear-gradient(90deg, ${blue})`)
    const run = own(d.model, 13).text!.paras[0].runs[0]
    expect([run.hollow, run.line!.c, said(run.line!.grad)]).toEqual([true, '#ff0000', `linear-gradient(90deg, ${blue})`])
    // the theme's line of a style, in the color the style names, and a group's fill as the line of what is in it
    expect(said(own(d.model, 14).stroke!.grad)).toBe('linear-gradient(180deg, #00b050 0%, #ffffff 100%)')
    expect(said(d.model.els.find((e): e is Extract<SlideEl, { t: 'shape' }> => e.t === 'shape' && e.top === 15)!.stroke!.grad)).toBe(`linear-gradient(90deg, ${blue})`)

    // on a page each spans what is drawn: the box with the line on it (around a picture all of it), the run's text
    const page = await d.page()
    const ways = paths(page.items).flatMap((p) => (p.stroke?.paint.t === 'linear' ? [[p.stroke.paint.x0, p.stroke.paint.x1].map((v) => +v.toFixed(2))] : []))
    expect(ways.slice(0, 3)).toEqual([[-5, 105], [-5, 205], [-10, 110]])
    const letters = flat(page.items).find((i): i is Extract<DrawItem, { t: 'text' }> => i.t === 'text')!
    expect(letters.outline!.paint).toMatchObject({ t: 'linear', x0: 0, x1: 96 })
    // the head of the line is painted with it too
    expect(paths(page.items).filter((p) => p.fill?.t === 'linear')).toHaveLength(1)
    const pdf = await pdfText(page)
    expect(pdf.match(/\/Pattern CS \/P\d+ SCN/g)!.length).toBeGreaterThanOrEqual(5)
    expect(pdf).toContain('1 Tr')
  })

  test('as see-through as the file says in the PDF, of text too', async () => {
    const clear = grad(lin(0), rgb('FF0000'), rgb('0000FF', 0))
    const masks = async (shape: string) => ((await pdfText(await (await open(deck(shape))).page())).match(/\/SMask/g) ?? []).length
    expect(await masks(sp(10, clear))).toBe(1)
    expect(await masks(sp(10, `<a:noFill/><a:ln w="38100">${clear}</a:ln>`))).toBe(1)
    expect(await masks(sp(10, '', { after: text(clear) }))).toBe(1)
    expect(await masks(sp(10, '', { after: text(grad(lin(0))) }))).toBe(0)
  })

  test('from outside its circle is a shading from the outer circle in the PDF, circles one over the other in an SVG', async () => {
    const d = await open(deck(sp(10, grad(round('l="50000" t="-80000" r="50000" b="180000"')))))
    expect(await pdfText(await d.page())).toMatch(/\/ShadingType 3.*?\/Coords\[50 50 70\.71\d* 50 -80 0\]/)
    const svg = (await d.engine.call('pptx.svg', [0])) as string
    expect(svg).toContain('<pattern id=')
    expect((svg.match(/<circle /g) ?? []).length).toBeGreaterThan(100)
  })

  test('stays in the file when something else is changed, and goes when a color is set', async () => {
    const fill = grad(round('r="100000" b="100000"', 'l="-100000" t="-100000"'))
    const ln = `<a:ln w="38100">${grad(lin(45), YELLOW, rgb('0000FF', 0))}</a:ln>`
    const letters = text(`<a:ln w="12700">${grad(lin(0))}</a:ln>${grad(lin(90))}`)
    const d = await open(deck(sp(10, fill + ln, { after: letters }) + sp(11, solid('00FF00'))))
    await d.engine.call('pptx.shapes', [0, [{ op: 'fill', top: 11, color: '#123456' }]])
    let saved = await d.xml()
    expect(saved).toContain('123456')
    for (const part of [fill, ln, letters]) expect(saved).toContain(part)
    const next = (await d.engine.call('pptx.shapes', [0, [{ op: 'line', top: 10, color: '#ff00ff' }, { op: 'fill', top: 10, color: '#00ffff' }]])) as SlideModel
    expect(own(next, 10).stroke).toEqual({ c: '#ff00ff', w: 4 })
    expect(own(next, 10).fill).toEqual({ t: 'solid', c: '#00ffff' })
    saved = await d.xml()
    expect(saved).not.toContain(fill)
    expect(saved).toContain(letters)
  })
})

/** the pictures of a page: where on the slide each has its corners (left top, right top, left bottom), and its clip */
function pictures(items: DrawItem[], m: Matrix = [1, 0, 0, 1, 0, 0], clip?: number[]): { at: number[][]; clip?: number[] }[] {
  const on = (x: number, y: number) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]].map((v) => +v.toFixed(2) + 0)
  return items.flatMap((i) => {
    if (i.t === 'image') return [{ at: [on(i.x, i.y), on(i.x + i.w, i.y), on(i.x, i.y + i.h)], clip }]
    if (i.t !== 'group') return []
    return pictures(i.items, i.transform ? multiply(i.transform, m) : m, i.clip ? bounds(i.clip)!.map((v) => +v.toFixed(2) + 0) : clip)
  })
}

describe('a picture as a fill', () => {
  const fill = (attrs = '', more = '<a:stretch><a:fillRect/></a:stretch>') => `<a:blipFill${attrs}><a:blip r:embed="rIdP"/><a:srcRect/>${more}</a:blipFill>`
  const still = ' rotWithShape="0"'

  test('that does not turn with its shape is upright, over the rectangle around the shape (#1759)', async () => {
    const at: More['at'] = [100, 100, 200, 100]
    const placed = async (more: More, way = fill(still)) => pictures((await (await open(deck(sp(10, way, { at, ...more })))).page()).items)[0].at
    const [c, s] = [Math.cos(Math.PI / 6), Math.sin(Math.PI / 6)]
    const [w, h] = [200 * c + 100 * s, 200 * s + 100 * c]
    const around = [[200 - w / 2, 150 - h / 2], [200 + w / 2, 150 - h / 2], [200 - w / 2, 150 + h / 2]].map((p) => p.map((v) => +v.toFixed(2)))
    for (const geom of ['rect', 'ellipse']) {
      expect(await placed({ geom, xf: ' rot="1800000"' })).toEqual(around)
      expect(await placed({ geom, xf: ' rot="1800000" flipH="1"' })).toEqual(around)
      expect(await placed({ geom, xf: ' rot="5400000"' })).toEqual([[150, 50], [250, 50], [150, 250]])
      expect(await placed({ geom, xf: ' flipH="1" flipV="1"' })).toEqual([[100, 100], [300, 100], [100, 200]])
    }
    // one that turns: as before
    expect(await placed({ xf: ' rot="5400000"' }, fill(' rotWithShape="1"'))).toEqual([[250, 50], [250, 250], [150, 50]])
    expect(await placed({ xf: ' flipH="1"' }, fill())).toEqual([[300, 100], [100, 100], [300, 200]])
    // the insets are of that rectangle
    expect(await placed({ xf: ' rot="5400000"' }, fill(still, '<a:stretch><a:fillRect l="50000" b="50000"/></a:stretch>'))).toEqual([[200, 50], [250, 50], [200, 150]])
  })

  test('that stays upright is cut to the turned outline, and stays in the file', async () => {
    const way = fill(still)
    const d = await open(deck(sp(10, way, { at: [100, 100, 200, 100], xf: ' rot="5400000"', geom: 'triangle' }) + sp(11, solid('00FF00'))))
    const [pic] = pictures((await d.page()).items)
    expect(pic.clip).toEqual([150, 50, 250, 250])
    await d.engine.call('pptx.shapes', [0, [{ op: 'fill', top: 11, color: '#123456' }]])
    expect(await d.xml()).toContain(way)
    // turned back in the editor it still says so
    const next = (await d.engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 10, box: { x: 100, y: 100, w: 200, h: 100, rot: 0 } }]])) as SlideModel
    expect(own(next, 10)).toMatchObject({ box: { x: 100, y: 100, w: 200, h: 100 }, fill: { t: 'img', still: true } })
  })
})

describe('a shadow', () => {
  const effects = (list: string) => `<a:effectLst>${list}</a:effectLst>`
  const preset = (n: number, more = '') => effects(`<a:prstShdw prst="shdw${n}" dist="${emu(20)}" dir="2700000"${more}>${rgb('808080', 50)}</a:prstShdw>`)
  const cast = effects(`<a:outerShdw blurRad="${emu(8)}" dist="${emu(20)}" dir="2700000" algn="tl" rotWithShape="0">${rgb('000000', 60)}</a:outerShdw>`)
  const cell = (fill = solid('FFFF00')) => `<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>AB</a:t></a:r></a:p></a:txBody><a:tcPr>${fill}</a:tcPr></a:tc>`
  const table = (id: number, list: string, fill?: string, [x, y] = [100, 100]) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr>${list}</a:tblPr><a:tblGrid><a:gridCol w="${emu(100)}"/><a:gridCol w="${emu(100)}"/></a:tblGrid>${`<a:tr h="${emu(50)}">${cell(fill)}${cell(fill)}</a:tr>`.repeat(2)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const moved = +(20 / Math.SQRT2).toFixed(3)
  /** what is drawn as faint as `cast` is */
  const shadowsOf = (page: Awaited<ReturnType<typeof slidePage>>) => flat(page.items).filter((i): i is Extract<DrawItem, { t: 'group' }> => i.t === 'group' && i.opacity === 0.6)

  test('of a preset is a plain one with the color, distance and direction of the file (#1750)', async () => {
    const own10 = solid('00B0F0')
    const both = effects(`<a:outerShdw dist="${emu(4)}" dir="0">${rgb('FF0000')}</a:outerShdw><a:prstShdw prst="shdw1" dist="${emu(20)}">${rgb('808080')}</a:prstShdw>`)
    const d = await open(deck([1, 3, 13, 18].map((n) => sp(n + 100, own10 + preset(n))).join('') + sp(10, own10 + both) + sp(11, own10 + preset(2), { xf: ' flipH="1"' }) + sp(12, own10 + effects(''))))
    for (const n of [1, 3, 13, 18]) expect(own(d.model, n + 100).shadow).toEqual({ c: 'rgba(128,128,128,0.5)', blur: 0, dx: moved, dy: moved })
    expect(own(d.model, 10).shadow).toMatchObject({ dx: 4, dy: 0 })
    // (mirrored with its shape: it says nothing else)
    expect(own(d.model, 11).shadow).toMatchObject({ dx: -moved, dy: moved })
    expect(own(d.model, 12).shadow).toBeUndefined()
    const shadows = flat((await d.page()).items).filter((i) => i.t === 'group' && i.opacity === 0.5)
    expect(shadows).toHaveLength(5)
    await d.engine.call('pptx.shapes', [0, [{ op: 'fill', top: 101, color: '#123456' }]])
    expect((await d.xml()).split(preset(1))).toHaveLength(2)
  })

  test('of a table is read from its properties and drawn under it (#1756)', async () => {
    const d = await open(deck(table(10, cast) + table(11, '') + table(12, effects(`<a:prstShdw prst="shdw2" dist="${emu(20)}">${rgb('808080')}</a:prstShdw>`))))
    expect(own(d.model, 10, 'table').shadow).toEqual({ c: 'rgba(0,0,0,0.6)', blur: 8, dx: moved, dy: moved, algn: 'tl' })
    expect(own(d.model, 11, 'table').shadow).toBeUndefined()
    expect(own(d.model, 12, 'table').shadow).toMatchObject({ dx: 20, dy: 0 })
    const [shadow] = shadowsOf(await d.page())
    expect(shadow).toMatchObject({ t: 'group', opacity: 0.6, transform: [1, 0, 0, 1, moved, moved] })
    // cells with nothing to see through them cast one box, not four and all their lines
    expect(paths(shadow.items).at(0)!.d.length).toBe(5)
    expect(paths(shadow.items).filter((p) => p.fill && p.stroke === undefined)).toHaveLength(1)
    // typed in: the shadow is still in the file
    await d.engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 11, box: { x: 400, y: 300, w: 200, h: 100 } }]])
    expect(await d.xml()).toContain(`<a:tblPr>${cast}</a:tblPr>`)
  })

  test('of a table without a fill is that of its lines and letters', async () => {
    const [shadow] = shadowsOf(await (await open(deck(table(10, cast, '<a:noFill/>')))).page())
    const cast1 = flat(shadow.items)
    expect(cast1.filter((i) => i.t === 'text')).toHaveLength(4)
    expect(cast1.some((i) => i.t === 'path' && i.fill)).toBe(false)
    expect(cast1.some((i) => i.t === 'path' && i.stroke)).toBe(true)
  })

  test('of a large table is not many times as much to draw as the table', async () => {
    const rows = Array.from({ length: 60 }, () => ({ h: 20, cells: Array.from({ length: 30 }, () => ({ colSpan: 1, rowSpan: 1, hidden: false, fill: { t: 'solid' as const, c: 'rgba(0,0,255,0.5)' }, bb: { c: '#000000', w: 1 }, br: { c: '#000000', w: 1 } })) }))
    const el = { t: 'table', box: { x: 0, y: 0, w: 900, h: 1200 }, cols: Array(30).fill(30), rows } as Extract<SlideEl, { t: 'table' }>
    const count = async (e: SlideEl) => flat((await slidePage({ index: 0, w: 960, h: 540, els: [e] }, { fonts: new FontBook([]), part: async () => null })).items).length
    const plain = await count(el)
    expect(await count({ ...el, shadow: { c: '#000000', blur: 20, dx: 5, dy: 5 } })).toBeLessThan(4.2 * plain)
  })
})
