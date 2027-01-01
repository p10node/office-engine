/** Where the outline of a shape, of a picture and the ends of a line lie, as PowerPoint draws them: one answer for the screen and the PDF. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import { parsePath } from '../src/core/draw/path'
import type { DrawItem, Seg } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import { shapeParts } from '../src/core/pptx/geometry'
import { lineEnd, movedOutline, outlineInks, pathData } from '../src/core/pptx/lines'
import type { Box, SlideEl, SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

type Pt = { x: number; y: number }
const box: Box = { x: 0, y: 0, w: 200, h: 100 }
const RED = { c: '#c00000', w: 20 }
/** the corners of a path of straight sides */
const points = (d: Seg[]) => d.flatMap((s) => (s.k === 'Z' ? [] : [{ x: s.x, y: s.y }]))
const corners = (d: Seg[] | undefined) => points(d ?? []).map((p) => [+p.x.toFixed(2), +p.y.toFixed(2)])
const shape = (geom: string, w = 200, h = 100, adj?: Record<string, number>) => shapeParts({ geom, adj }, w, h).filter((p) => p.stroke !== false).map((p) => parsePath(p.d))

/** the closed sides of a path, its curves in many small ones */
function sides(d: Seg[]): [Pt, Pt][] {
  const parts: Seg[][] = []
  for (const s of d) {
    if (s.k === 'M') parts.push([])
    parts.at(-1)!.push(s)
  }
  return parts.flatMap((sub) => {
    const pts: Pt[] = []
    for (const s of sub) {
      const a = pts[pts.length - 1]
      if (s.k === 'M' || s.k === 'L') pts.push({ x: s.x, y: s.y })
      else if (s.k === 'C') {
        for (let i = 1; i <= 200; i++) {
          const [t, u] = [i / 200, 1 - i / 200]
          pts.push({ x: u * u * u * a.x + 3 * u * u * t * s.x1 + 3 * u * t * t * s.x2 + t * t * t * s.x, y: u * u * u * a.y + 3 * u * u * t * s.y1 + 3 * u * t * t * s.y2 + t * t * t * s.y })
        }
      }
    }
    return pts.map((p, i): [Pt, Pt] => [p, pts[(i + 1) % pts.length]])
  })
}
const far = (all: [Pt, Pt][], p: Pt) =>
  Math.min(...all.map(([a, b]) => {
    const [dx, dy] = [b.x - a.x, b.y - a.y]
    const t = Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / (dx * dx + dy * dy || 1)))
    return Math.hypot(p.x - a.x - t * dx, p.y - a.y - t * dy)
  }))
const within = (all: [Pt, Pt][], p: Pt) => all.filter(([a, b]) => a.y > p.y !== b.y > p.y && p.x < a.x + ((p.y - a.y) / (b.y - a.y)) * (b.x - a.x)).length % 2 === 1

const render = (el: SlideEl, live = false) =>
  renderToStaticMarkup(<SlideView model={{ index: 0, w: 960, h: 540, els: [el] }} client={{} as DocumentClient} scale={1} live={live} />)
const page = (el: SlideEl) => slidePage({ index: 0, w: 960, h: 540, els: [el] }, { fonts: new FontBook([]), part: async () => null })
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? [i, ...flat(i.items)] : [i]))
/** the strokes of what a page draws and of what the screen does: path and width */
const drawn = async (el: SlideEl) => flat((await page(el)).items).flatMap((i) => (i.t === 'path' && i.stroke ? [[pathData(i.d), i.stroke.width]] : []))
const shown = (el: SlideEl) => [...render(el).matchAll(/<path [^>]*>/g)].flatMap(([p]) => (/ stroke="(?!none|transparent)/.test(p) ? [[/ d="([^"]*)"/.exec(p)![1], +/stroke-width="([^"]*)"/.exec(p)![1]]] : []))

describe('an outline moved into its shape or out of it', () => {
  test('is as far from every side, its corners kept', () => {
    const rect = parsePath('M0 0H200V100H0Z')
    expect(corners(movedOutline(rect, 10, 'in').d)).toEqual([[10, 10], [190, 10], [190, 90], [10, 90]])
    expect(corners(movedOutline(rect, 10, 'out').d)).toEqual([[-10, -10], [210, -10], [210, 110], [-10, 110]])
    // (the way it runs does not matter)
    expect(corners(movedOutline(parsePath('M0 0V100H200V0Z'), 10, 'in').d)).toEqual([[10, 10], [10, 90], [190, 90], [190, 10]])
    for (const [geom, off] of [['ellipse', 10], ['roundRect', 10], ['roundRect', 25], ['star5', 4], ['rightArrow', 8], ['heart', 6], ['cloud', 3], ['plus', 9], ['teardrop', 8]] as const) {
      for (const d of shape(geom).slice(0, 1)) {
        const edge = sides(d)
        for (const place of ['in', 'out'] as const) {
          const now = points(movedOutline(d, off, place).d)
          expect([geom, place, now.length > 3]).toEqual([geom, place, true])
          const least = Math.min(...now.map((p) => far(edge, p)))
          expect([geom, place, least > off - 0.12, least]).toEqual([geom, place, true, least])
          expect([geom, place, now.filter((p) => within(edge, p) !== (place === 'in')).length]).toEqual([geom, place, 0])
        }
      }
    }
  })

  test('of a shape with a hole goes into the shape at both edges, of an open path stays, of a sharp corner is cut', () => {
    const ring = parsePath('M0 0H100V100H0Z M20 20H80V80H20Z')
    expect(corners(movedOutline(ring, 5, 'in').d)).toEqual([[5, 5], [95, 5], [95, 95], [5, 95], [15, 15], [85, 15], [85, 85], [15, 85]])
    expect(corners(movedOutline(ring, 5, 'out').d)).toEqual([[-5, -5], [105, -5], [105, 105], [-5, 105], [25, 25], [75, 25], [75, 75], [25, 75]])
    // the hole is full of what grows into it
    expect(corners(movedOutline(ring, 31, 'out').d)).toHaveLength(4)
    const open = parsePath('M0 0L100 0L100 50')
    expect(movedOutline(open, 5, 'in').d).toEqual(open)
    // (a box with no height is a line)
    const thin = parsePath('M0 0H100V0H0Z')
    expect(points(movedOutline(thin, 5, 'in').d).every((p) => p.y === 0)).toBe(true)
    expect(movedOutline(thin, 5, 'in').full).toEqual([])
    const needle = points(movedOutline(parsePath('M0 0L200 1L0 2Z'), 5, 'out').d)
    expect(Math.max(...needle.map((p) => p.x))).toBeLessThan(260)
  })

  test('of a line wider than the shape has room for covers the shape', () => {
    const inks = (path: string, w: number) => outlineInks(parsePath(path), { ...RED, w }, { place: 'in' }).map((i) => [pathData(i.d), i.line?.w ?? i.rule])
    const narrow = 'M0 0 L30 0 L30 100 L0 100 Z'
    expect(inks(narrow, 40)).toEqual([[narrow, 'evenodd']])
    expect(inks(narrow, 20)).toEqual([['M10 10 L20 10 L20 90 L10 90 Z', 20]])
    // of two parts only the narrow one, with the hole in it
    const hole = 'M10 40 L20 40 L20 60 L10 60 Z'
    expect(inks(`${narrow} ${hole} M100 0 L200 0 L200 100 L100 100 Z`, 40)).toEqual([[`${narrow} ${hole}`, 'evenodd'], ['M120 20 L180 20 L180 80 L120 80 Z', 40]])
  })

  test('takes a time in proportion to its points', () => {
    const wave = (n: number): Seg[] => [
      ...Array.from({ length: n }, (_, i): Seg => ({ k: i ? 'L' : 'M', x: 500 * Math.cos((i / n) * 2 * Math.PI) * (1 + 0.05 * Math.sin(i)), y: 500 * Math.sin((i / n) * 2 * Math.PI) * (1 + 0.05 * Math.sin(i)) })),
      { k: 'Z' },
    ]
    const ms = (n: number) => {
      const d = wave(n)
      return Math.min(...Array.from({ length: 5 }, () => {
        const t = performance.now()
        movedOutline(d, 3, 'in')
        return performance.now() - t
      }))
    }
    ms(20_000)
    expect(ms(160_000) / Math.max(0.5, ms(20_000))).toBeLessThan(30)
  })
})

describe('an outline that lies inside (#1755)', () => {
  const inside = { t: 'shape', box, fill: { t: 'solid', c: '#ffff00' }, stroke: { ...RED, algn: 'in' } } as SlideEl

  test('is drawn half its width in, on the screen and in a PDF alike; the fill keeps the whole box', async () => {
    const at = 'M10 10 L190 10 L190 90 L10 90 Z'
    expect(shown(inside)).toEqual([[at, 20]])
    expect(await drawn(inside)).toEqual([[at, 20]])
    expect(render(inside)).toContain('fill="#ffff00"')
    // one on the edge is the one path it was
    const plain = render({ ...inside, stroke: RED } as SlideEl)
    expect(plain.match(/<path /g)).toHaveLength(1)
    expect(plain).toMatch(/fill="#ffff00"[^>]*stroke="#c00000" stroke-width="20"/)
  })

  test('of more than one line is inside as a whole', async () => {
    const dbl = { ...inside, stroke: { ...RED, w: 30, algn: 'in', cmpd: 'dbl' } } as SlideEl
    const lines = await drawn(dbl)
    expect(lines).toEqual([['M5 5 L195 5 L195 95 L5 95 Z', 10], ['M25 25 L175 25 L175 75 L25 75 Z', 10]])
    expect(shown(dbl)).toEqual(lines)
  })

  test('is read from the shape and from the line of its style, and stays in the file', async () => {
    const sp = (id: number, ln: string, style = '') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln}</p:spPr>${style}</p:sp>`
    const fill = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
    const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
    const slide = 'ppt/slides/slide1.xml'
    const styled = '<p:style><a:lnRef idx="1"><a:srgbClr val="00B050"/></a:lnRef><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></p:style>'
    z[slide] = strToU8(strFromU8(z[slide]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${sp(10, `<a:ln w="190500" algn="in">${fill}</a:ln>`)}${sp(11, '', styled)}${sp(12, `<a:ln w="190500" algn="ctr">${fill}</a:ln>`)}</p:spTree>`))
    const theme = 'ppt/theme/theme1.xml'
    z[theme] = strToU8(strFromU8(z[theme]).replace(/<a:lnStyleLst>\s*<a:ln[^>]*>/s, '<a:lnStyleLst><a:ln w="38100" algn="in">'))
    const engine = new Engine(() => {})
    await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'deck.pptx' })
    const lineOf = (m: SlideModel, top: number) => (m.els.find((e) => e.top === top) as Extract<SlideEl, { t: 'shape' }>).stroke
    const model = (await engine.call('pptx.slide', [0])) as SlideModel
    expect([10, 11, 12].map((t) => lineOf(model, t)?.algn)).toEqual(['in', 'in', undefined])
    // another weight and color: it is still inside
    const next = (await engine.call('pptx.shapes', [0, [{ op: 'line', top: 10, color: '#00ff00', w: 6 }]])) as SlideModel
    expect(lineOf(next, 10)).toEqual({ c: '#00ff00', w: 8, algn: 'in' })
    const out = (await engine.call('save', [])) as { blob?: Blob } | Blob
    const xml = strFromU8(unzipSync(new Uint8Array(await (out instanceof Blob ? out : out.blob!).arrayBuffer()))[slide])
    expect(xml).toMatch(/<a:ln w="76200" algn="in">/)
  })
})

describe('the outline of a picture (#1746)', () => {
  const pic = (more: object = {}): SlideEl => ({ t: 'pic', box, src: 'ppt/media/a.png', stroke: RED, ...more }) as SlideEl

  test('is outside of it, whatever it is cut to, and round at the corners of a rectangle', async () => {
    // (a px of it on the picture: nothing of the slide is seen between the two)
    const at = 'M-9.5 -9.5 L209.5 -9.5 L209.5 109.5 L-9.5 109.5 Z'
    expect(await drawn(pic())).toEqual([[at, 21]])
    expect(shown(pic())).toEqual([[at, 21]])
    // (of a thin one a quarter of its width)
    expect((await drawn(pic({ stroke: { ...RED, w: 1 } })))[0][1]).toBe(1.25)
    expect(render(pic())).toContain('stroke-linejoin="round"')
    for (const geom of ['ellipse', 'roundRect', 'star5']) {
      const lines = await drawn(pic({ geom }))
      expect(shown(pic({ geom }))).toEqual(lines)
      const edge = sides(shape(geom)[0])
      const now = points(parsePath(lines[0][0] as string))
      expect([geom, now.some((p) => within(edge, p)), Math.min(...now.map((p) => far(edge, p))) > 9.35]).toEqual([geom, false, true])
    }
  })

  test('is inside where the file says so, and a CSS outline where that shows the same', async () => {
    const at = 'M10 10 L190 10 L190 90 L10 90 Z'
    expect(await drawn(pic({ stroke: { ...RED, algn: 'in' } }))).toEqual([[at, 20]])
    expect(shown(pic({ stroke: { ...RED, algn: 'in' } }))).toEqual([[at, 20]])
    const sharp = render(pic({ stroke: { ...RED, join: 'miter', miter: 8 } }))
    expect(sharp).toContain('outline:20px solid #c00000')
    expect(sharp).not.toContain('<path')
  })

  test('of more than one line is around it on both', async () => {
    const dbl = pic({ stroke: { ...RED, w: 30, cmpd: 'dbl' } })
    const lines = await drawn(dbl)
    expect(lines.map(([, w]) => +(+w).toFixed(3))).toEqual([10.333, 10.333])
    // (the outer edge of the outer one, the inner edge of the inner one)
    const [outer, inner] = lines.map(([d, w]) => [-corners(parsePath(d as string))[0][0], +w / 2])
    expect(outer[0] + outer[1]).toBeCloseTo(30, 1)
    expect(inner[0] - inner[1]).toBeCloseTo(-1, 1)
    expect(shown(dbl)).toEqual(lines)
  })
})

describe('an open arrow at the end of a line (#1745)', () => {
  /** [from edge to edge across, from the tip to the back] of an arrow at (0, 0) that points right */
  const size = (w: number, width?: 'sm' | 'lg', len?: 'sm' | 'lg') => {
    const { d, inset } = lineEnd('arrow', 0, 0, 1, 0, w, width, len)!
    const [a, tip, b] = points(d)
    // where the two strokes' outer edges meet: half the line over the sine of half the angle between them
    const point = tip.x + (w / 2) * (Math.hypot(a.x - tip.x, a.y - tip.y) / Math.abs(a.y))
    return { point: +point.toFixed(6), across: Math.abs(a.y - b.y) + w, long: w / 2 - a.x + point, meets: inset + tip.x }
  }

  test('is 3.5, 4.5 or 6 lines wide with its point at the end of the line, not past it', () => {
    for (const [w, k] of [['sm', 3.5], [undefined, 4.5], ['lg', 6]] as const) {
      const s = size(10, w, w)
      expect(s.point).toBe(0)
      expect(s.across).toBeCloseTo(k * 10, 6)
      expect(s.meets).toBeCloseTo(0, 6)
    }
    expect(size(10, 'lg', 'sm').across).toBeCloseTo(60, 6)
    expect(size(10, 'sm', 'lg').long).toBeGreaterThan(size(10, 'lg', 'sm').long)
    // a thin line's is as large as that of one of 2 pt
    expect(size(1).across).toBeCloseTo((8 / 3) * 3.5 + 1, 6)
    expect(size(1).point).toBe(0)
  })

  test('is two strokes as wide as the line, round at the back, pointed at the tip, on the screen and in a PDF', async () => {
    const line: SlideEl = { t: 'shape', geom: 'line', box: { x: 0, y: 0, w: 300, h: 0 }, stroke: { c: '#00000080', w: 10, tail: 'arrow' } }
    const heads = (await drawn(line)).slice(1)
    expect(heads).toHaveLength(1)
    expect(shown(line)).toEqual(await drawn(line))
    const item = flat((await page(line)).items).filter((i) => i.t === 'path').at(-1)!
    expect(item).toMatchObject({ stroke: { width: 10, cap: 'round', join: 'miter', miter: 10 } })
    const html = render(line)
    expect(html).toContain('stroke-linecap="round" stroke-linejoin="miter" stroke-miterlimit="10"')
    // see-through as a whole
    expect(html).toMatch(/<g opacity="0\.50\d*"/)
  })

  test('is of one color with its line where they overlap: a gradient as see-through everywhere, the copy a shadow is made of', async () => {
    const ends = (stroke: object, more: object = {}) => ({ t: 'shape', geom: 'line', box: { x: 0, y: 0, w: 300, h: 0 }, stroke: { w: 10, head: 'oval', tail: 'arrow', ...stroke }, ...more }) as SlideEl
    const grad = (a: number, b: number) => ({ c: `rgba(255,0,0,${a})`, grad: { ang: 0, stops: [{ at: 0, c: `rgba(255,0,0,${a})` }, { at: 1, c: `rgba(0,0,255,${b})` }] } })
    /** how many paths of the page are drawn see-through each by itself */
    const apart = async (el: SlideEl) => flat((await page(el)).items).filter((i) => i.t === 'path' && [i.fill, i.stroke?.paint].some((p) => p && p.t !== 'color' && p.stops.some((s) => s.color.a < 1))).length
    const even = ends(grad(0.5, 0.5))
    expect(await apart(even)).toBe(0)
    expect(flat((await page(even)).items).some((i) => i.t === 'group' && i.opacity === 0.5)).toBe(true)
    const html = render(even)
    const name = /<g opacity="0\.5"><path[^>]* stroke="url\(#([^)]*)\)"/.exec(html)![1]
    expect(new RegExp(`<linearGradient id="${name}".*?</linearGradient>`).exec(html)![0]).not.toContain('stop-opacity')
    // (one that fades is drawn as it is)
    expect(await apart(ends(grad(1, 0)))).toBe(3)
    expect(render(ends(grad(1, 0)))).not.toContain('<g opacity')
    const cast = render(ends({ c: 'rgba(255,0,0,0.5)' }, { shadow: { c: '#000000', blur: 0, dx: 9, dy: 9, sx: 1.1 } }))
    expect(cast.match(/<g opacity="0\.5"/g)).toHaveLength(2)
    expect(cast).not.toMatch(/(?:stroke|fill)="rgba\(0,0,0,0\.5\)"/)
  })
})
