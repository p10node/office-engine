import { describe, expect, test } from 'bun:test'
import { deflateRawSync } from 'node:zlib'
import { convertRtf } from '../src/core/legacy'
import { Cfb } from '../src/core/legacy/cfb'
import { geomXml } from '../src/core/legacy/art/geometry'
import { inflate } from '../src/core/legacy/art/metro'
import { coord, outlineRoom, PathBuilder, type Room, whole } from '../src/core/legacy/art/path'
import { P, Props } from '../src/core/legacy/art/props'
import { docToDocx } from '../src/core/legacy/doc'
import { pptToPptx } from '../src/core/legacy/ppt'
import { parsePath } from '../src/core/draw/path'
import { geomDef, geomPaths } from '../src/core/pptx/geometry'
import { BlobSource } from '../src/core/source'
import { parseXml } from '../src/core/xml'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { DocBuilder } from './doc-builder'
import { defaultMaster, fixed, group, msoArray, PptBuilder, shape, u16, u32 } from './ppt-builder'

/*
 * What a shape of a .ppt or .doc file draws itself with (#1548). Shapes newer than the format (hearts, stars, gears) are
 * written as types 99, 100 and 4095 with their outline as vertices and segments.
 */

type Pt = [number, number]
const HEART: Pt[] = [[500, 1000], [0, 300], [500, 200], [1000, 300]]
const small = (points: Pt[]) => msoArray(points.map(([x, y]) => [...u16(x & 0xffff), ...u16(y & 0xffff)]), 4)
/** a coordinate `{ g: n }` is the value of guide n */
const wide = (points: (number | { g: number })[][]) => msoArray(points.map((p) => p.flatMap((v) => u32((typeof v === 'number' ? v : 0x80000000 + v.g) >>> 0))), 8)
const segments = (...s: number[]) => msoArray(s.map((v) => u16(v)), 2)
const [MOVE, CLOSE, END, NO_FILL, NO_LINE] = [0x4000, 0x6001, 0x8000, 0xaa00, 0xab00]
const lines = (n: number) => n
const curves = (n: number) => 0x2000 | n
/** an escape segment that takes n vertices */
const escape = (kind: number, n: number) => 0xa000 | (kind << 8) | n
const guide = (formula: number, ...args: (number | { p: number })[]) => {
  const flags = args.reduce<number>((f, a, i) => (typeof a === 'number' ? f : f | (0x2000 << i)), formula)
  return [...u16(flags), ...[0, 1, 2].flatMap((i) => u16(((a) => (typeof a === 'object' ? a.p : (a ?? 0)) & 0xffff)(args[i])))]
}

const props = (values: Record<number, number | Uint8Array>) =>
  new Props(new Map(Object.entries(values).map(([id, v]) => [Number(id), typeof v === 'number' ? { value: v >>> 0 } : { value: v.length, complex: v }])))
const geom = (spt: number, values: Record<number, number | Uint8Array>, room?: Room) => geomXml(spt, props({ [P.geoRight]: 1000, [P.geoBottom]: 1000, ...values }), 1000, 1000, true, room)
const paths = (xml: string) => xml.match(/<a:path [^>]*>/g) ?? []
/** the commands of an outline, each with its numbers */
const commands = (xml: string) => [...xml.matchAll(/<a:(moveTo|lnTo|cubicBezTo|quadBezTo|close)\b(.*?)(?=<a:[mlcq]|<\/a:path>)/g)].map((m) => [m[1], ...[...m[2].matchAll(/ [xy]="(-?\d+)"/g)].map((n) => Number(n[1]))])
const at = (tag: string, ...p: Pt[]) => `<a:${tag}>${p.map(([x, y]) => `<a:pt x="${x}" y="${y}"/>`).join('')}</a:${tag}>`
/** the points where the parts of an outline end */
const through = (xml: string): Pt[] =>
  geomPaths(geomDef(parseXml(xml.replace(/^<a:(\w+)/, '<a:$1 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'))), 1000, 1000).flatMap((p) => parsePath(p.d).flatMap((c): Pt[] => ('x' in c ? [[c.x, c.y]] : [])))

describe('a shape with a path of its own', () => {
  test.each([0, 99, 100, 203, 4095])('type %i is drawn as that path', (spt) => {
    const xml = geom(spt, { [P.pVertices]: small(HEART), [P.pSegmentInfo]: segments(MOVE, lines(3), CLOSE, END) })
    expect(xml).toContain(`<a:path w="1000" h="1000">${at('moveTo', HEART[0])}${HEART.slice(1).map((p) => at('lnTo', p)).join('')}<a:close/></a:path>`)
  })

  test('a type the format has stays that type', () => {
    for (const [spt, name] of [[1, 'rect'], [12, 'star5'], [74, 'heart'], [202, 'rect']] as const) expect(geom(spt, { [P.pVertices]: small(HEART) })).toContain(`prst="${name}"`)
  })

  test('without vertices 99 and 100 are the circular arrow, a type there is not is a rectangle', () => {
    for (const spt of [99, 100]) expect(through(geom(spt, {})).length).toBeGreaterThan(5)
    expect(geom(100, {})).toBe(geom(99, {}))
    expect(geom(203, {})).toContain('prst="rect"')
    // vertices that say nothing are not an arrow either
    expect(geom(100, { [P.pVertices]: new Uint8Array(6) })).toContain('prst="rect"')
  })

  test('in a .ppt: turned, flipped, in a group and with a text', async () => {
    const complex: [number, Uint8Array][] = [[P.pVertices, small(HEART)], [P.pSegmentInfo, segments(MOVE, lines(3), CLOSE, END)]]
    const size: [number, number][] = [[P.geoRight, 1000], [P.geoBottom, 1000]]
    const b = new PptBuilder()
    b.master(defaultMaster())
    b.slide({
      shapes: [
        shape({ spt: 100, at: [576, 576, 1152, 1152], flags: 0x40, props: [[0x4, fixed(30)], ...size], complex, text: { type: 4, paras: [{ runs: [{ text: 'In the heart' }] }] } }),
        group([2304, 576, 1152, 1152], [0, 0, 100, 100], [shape({ spt: 4095, at: [0, 0, 50, 100], child: true, props: size, complex })]),
      ],
    })
    const zip = await ZipArchive.open(new BlobSource(await pptToPptx(Cfb.open(b.build()))))
    const xml = await zip.text('ppt/slides/slide1.xml')
    expect(xml.match(/<a:custGeom>/g)).toHaveLength(2)
    expect(xml.split(at('moveTo', HEART[0]) + at('lnTo', HEART[1]))).toHaveLength(3)
    expect(xml).toContain('<a:xfrm rot="19800000" flipH="1">')
    expect(xml).toContain('In the heart')
  })

  test('in a .doc', async () => {
    const d = new DocBuilder()
    const complex: [number, number[]][] = [[P.pVertices, [...small(HEART)]], [P.pSegmentInfo, [...segments(MOVE, lines(3), CLOSE, END)]]]
    d.p([d.shape({ spt: 100, rect: [0, 0, 2880, 1440], props: [[P.geoRight, 1000], [P.geoBottom, 1000]], complex }), { text: 'x' }])
    const zip = await ZipArchive.open(new BlobSource(await docToDocx(Cfb.open(d.build()))))
    expect(await zip.text('word/document.xml')).toContain(at('moveTo', HEART[0]) + at('lnTo', HEART[1]))
  })
})

describe('the segments of a path', () => {
  const draw = (vertices: Pt[], ...s: number[]) => geom(100, { [P.pVertices]: wide(vertices), [P.pSegmentInfo]: segments(...s) })
  /** the points of an outline, all on the ellipse in the box, and those it starts and ends at */
  const arc = (xml: string, [l, t, r, b]: number[]) => {
    const pts = through(xml)
    for (const [x, y] of pts) expect(Math.abs(Math.hypot((x - (l + r) / 2) / ((r - l) / 2), (y - (t + b) / 2) / ((b - t) / 2)) - 1)).toBeLessThan(0.02)
    const round = ([x, y]: Pt) => [Math.round(x), Math.round(y)]
    return { from: round(pts[0]), to: round(pts[pts.length - 1]), above: pts.some(([, y]) => y < (t + b) / 2 - 1), below: pts.some(([, y]) => y > (t + b) / 2 + 1) }
  }

  test('lines, curves and quadratic curves', () => {
    const xml = draw([[0, 0], [10, 0], [20, 0], [30, 5], [40, 5], [50, 5], [60, 9], [70, 9]], MOVE, lines(2), curves(1), escape(9, 2), END)
    expect(xml).toContain(at('moveTo', [0, 0]) + at('lnTo', [10, 0]) + at('lnTo', [20, 0]) + at('cubicBezTo', [30, 5], [40, 5], [50, 5]) + at('quadBezTo', [60, 9], [70, 9]))
  })

  test('arcs by their angles, counterclockwise', () => {
    const angles: Pt[] = [[500, 500], [500, 250], [0, 180 * 65536]]
    expect(arc(draw(angles, escape(2, 3), END), [0, 250, 1000, 750])).toEqual({ from: [1000, 500], to: [0, 500], above: true, below: false })
    // from the current point: with a line to where it starts
    expect(draw([[0, 0], ...angles], MOVE, escape(1, 3), END)).toContain(at('moveTo', [0, 0]) + at('lnTo', [1000, 500]) + '<a:cubicBezTo>')
  })

  test('arcs between two points, each way; the same point twice is a whole ellipse', () => {
    const between: Pt[] = [[0, 0], [1000, 1000], [1000, 500], [0, 500]]
    const box = [0, 0, 1000, 1000]
    expect(arc(draw(between, escape(4, 4), END), box)).toEqual({ from: [1000, 500], to: [0, 500], above: true, below: false })
    expect(arc(draw(between, escape(6, 4), END), box)).toEqual({ from: [1000, 500], to: [0, 500], above: false, below: true })
    expect(arc(draw([[0, 0], [1000, 1000], [1000, 500], [1000, 500]], escape(4, 4), END), box)).toEqual({ from: [1000, 500], to: [1000, 500], above: true, below: true })
  })

  test('quarters of ellipses leave along x and y in turn', () => {
    expect(arc(draw([[500, 0], [1000, 500], [500, 1000]], MOVE, escape(7, 2), END), [0, 0, 1000, 1000])).toEqual({ from: [500, 0], to: [500, 1000], above: true, below: true })
    expect(arc(draw([[0, 500], [500, 0]], MOVE, escape(8, 1), END), [0, 0, 1000, 1000])).toEqual({ from: [0, 500], to: [500, 0], above: true, below: false })
  })

  test('each path has its own fill and line; the lines are drawn over the fills, as Office does', () => {
    const square: Pt[] = [[0, 0], [9, 0], [9, 9]]
    const one = [MOVE, lines(2), CLOSE]
    const xml = draw([...square, ...square, ...square], NO_FILL, ...one, END, ...one, END, NO_LINE, ...one, END)
    expect(paths(xml)).toEqual(['<a:path w="1000" h="1000" stroke="0">', '<a:path w="1000" h="1000">', '<a:path w="1000" h="1000" fill="none">'])
    // a second outline in the same path is a hole of it
    expect(paths(draw([...square, ...square], ...one, ...one, END))).toHaveLength(1)
    // what a path is painted with may stand after its last point
    expect(paths(draw(square, MOVE, lines(2), NO_FILL, CLOSE, END))).toEqual(['<a:path w="1000" h="1000" fill="none">'])
  })

  test('a path without a start of its own starts at the first point', () => {
    expect(commands(draw([[100, 200], [1, 1], [2, 2]], curves(1), END))[0]).toEqual(['moveTo', 100, 200])
  })

  test('arcs of more than a turn, with radii below 0, and as paths of their own', () => {
    // two turns and a quarter: one turn and what is over
    const turns = draw([[500, 500], [500, 500], [0, 810 * 65536]], escape(2, 3), END)
    expect(through(turns).at(-1)).toEqual([500, 0])
    expect(commands(turns).filter(([name]) => name === 'cubicBezTo').length).toBeLessThanOrEqual(8)
    expect(commands(draw([[500, 500], [-500, 250], [0, 90 * 65536]], escape(2, 3), END))[0]).toEqual(['moveTo', 1000, 500])
    // no line from the point before
    for (const xml of [draw([[0, 0], [500, 500], [500, 250], [0, 90 * 65536]], MOVE, escape(2, 3), END), draw([[0, 0], [0, 0], [1000, 1000], [1000, 500], [500, 1000]], MOVE, escape(6, 4), END)])
      expect(commands(xml).map(([name]) => name)).toEqual(['moveTo', 'moveTo', 'cubicBezTo'])
  })

  test('the quarter after one that left along x leaves along y', () => {
    const [, first, second] = commands(draw([[500, 0], [1000, 500], [500, 1000]], MOVE, escape(7, 2), END))
    expect(first.slice(1, 3)).toEqual([776, 0])
    expect(second.slice(1, 3)).toEqual([1000, 776])
  })

  test('a segment that says how a point is edited takes its points and draws nothing', () => {
    expect(commands(draw([[0, 0], [7, 7], [8, 8], [9, 9]], MOVE, escape(0x0c, 2), lines(1), END))).toEqual([['moveTo', 0, 0], ['lnTo', 9, 9]])
  })
})

describe('guides and the text of a path', () => {
  const [ADJUST, RIGHT, G] = [P.adjustValue as number, P.geoRight as number, 0x400]
  /** x of the first point, which is the value of the first guide */
  const value = (...g: number[][]) => Number(/<a:pt x="(-?\d+)"/.exec(geom(100, { [P.pVertices]: wide([[{ g: 0 }, 0], [5, 5]]), [P.pSegmentInfo]: segments(MOVE, lines(1), END), [P.pGuides]: msoArray(g, 8), [ADJUST]: 300 }))![1])

  test('a point can be worked out from the adjust values, the size and other guides', () => {
    expect(value(guide(0, { p: RIGHT }, 0, { p: ADJUST }))).toBe(700)
    expect(value(guide(1, { p: G + 1 }, 2, 3), guide(2, { p: ADJUST }, 600))).toBe(300)
    // (divided by 0: the first number as it is)
    expect(value(guide(1, { p: ADJUST }, 5, 0))).toBe(300)
    expect(value(guide(6, { p: ADJUST }, 11, 22))).toBe(11)
    expect(value(guide(7, 300, 400, 0))).toBe(500)
    expect(value(guide(10, 1000, { p: G + 1 }), guide(14, 0, 60, 0))).toBe(500)
  })

  test('guides made of each other, or that are not there, are 0', () => {
    expect(value(guide(0, { p: G + 1 }, 7, 0), guide(0, { p: G }, 0, 0))).toBe(7)
    expect(value(guide(0, { p: G }, 0, 0))).toBe(0)
    expect(value(guide(0, { p: G + 99 }, 4, 0))).toBe(4)
  })

  test('every formula', () => {
    // (adjust value 1 is 300, 2 is -300)
    const of = (f: number, ...args: (number | { p: number })[]) => {
      const xml = geom(100, { [P.pVertices]: wide([[{ g: 0 }, 0], [5, 5]]), [P.pSegmentInfo]: segments(MOVE, lines(1), END), [P.pGuides]: msoArray([guide(f, ...args)], 8), [ADJUST]: 300, [ADJUST + 1]: -300 })
      return Number(/<a:pt x="(-?\d+)"/.exec(xml)![1])
    }
    const minus = { p: ADJUST + 1 }
    expect(of(3, minus)).toBe(300)
    expect([of(4, 7, 9), of(5, 7, 9)]).toEqual([7, 9])
    expect(of(8, 100, 100) / 65536).toBeCloseTo(45, 3)
    expect([of(11, 1000, 300, 400), of(12, 1000, 300, 400)]).toEqual([600, 800])
    expect([of(13, 900), of(13, minus)]).toEqual([30, 0])
    expect(of(14, 5, 3, 2)).toBe(65541)
    expect(of(15, 600, 1000, 500)).toBe(400)
    // angles are degrees, 16.16
    const turned = (f: number, degrees: number) => {
      const xml = geom(100, { [P.pVertices]: wide([[{ g: 0 }, 0], [5, 5]]), [P.pSegmentInfo]: segments(MOVE, lines(1), END), [P.pGuides]: msoArray([guide(f, 1000, { p: ADJUST })], 8), [ADJUST]: degrees * 65536 })
      return Number(/<a:pt x="(-?\d+)"/.exec(xml)![1])
    }
    expect([turned(9, 30), turned(10, 60), turned(16, 45)]).toEqual([500, 500, 1000])
  })

  test('a guide holds 32 bits; the size where the file says none; a property that is none', () => {
    // 65535 × 65535 is more than it holds, a 30000th of what is left is not
    expect(value(guide(1, { p: G + 1 }, 1, 30000), guide(1, 65535, 65535, 1))).toBe(71583)
    const first = (more: Record<number, number>, p: number) => {
      const xml = geomXml(100, props({ ...more, [P.pVertices]: wide([[{ g: 0 }, 0], [5, 5]]), [P.pSegmentInfo]: segments(MOVE, lines(1), END), [P.pGuides]: msoArray([guide(0, { p }, 4)], 8) }), 1000, 1000, true)
      return Number(/<a:pt x="(-?\d+)"/.exec(xml)![1])
    }
    expect(first({}, RIGHT)).toBe(21604)
    expect(first({ 0x0500: 99 }, 0x0500)).toBe(4)
  })

  test('the text stands where the shape says', () => {
    const path = { [P.pVertices]: small(HEART), [P.pSegmentInfo]: segments(MOVE, lines(3), CLOSE, END) }
    const xml = geom(100, { ...path, [P.pInscribe]: msoArray([[...u32(100), ...u32(200), ...u32(900), ...u32(0x80000000)]], 16), [P.pGuides]: msoArray([guide(0, 700, 0, 0)], 8) })
    expect([...xml.matchAll(/ (\d+) 21600"/g)].map((m) => Number(m[1]))).toEqual([2160, 4320, 19440, 15120])
    expect(geom(0, path)).toContain('<a:rect l="l" t="t" r="r" b="b"/>')
    // where it does not, that of a type of the format: the square of the circle; a rectangle that says nothing is the whole frame
    const area = '<a:gd name="il" fmla="*/ w 3163 21600"/>'
    expect(geom(99, path)).toContain(area)
    expect(geom(100, path)).toContain(area)
    expect(geom(100, { ...path, [P.pInscribe]: new Uint8Array(6) })).toContain('<a:rect l="l" t="t" r="r" b="b"/>')
  })
})

describe('the preset a newer shape names beside its outline', () => {
  const path = { [P.pVertices]: small(HEART), [P.pSegmentInfo]: segments(MOVE, lines(3), CLOSE, END) }
  const xmlOf = (geometry: string) => `<?xml version="1.0"?><p:sp><p:nvSpPr/><p:spPr><a:xfrm/>${geometry}</p:spPr></p:sp>`
  const zipped = async (geometry: string, name = 'drs/shapexml.xml') => new Uint8Array(await (await writeZip(new Map([['[Content_Types].xml', '<Types/>'], [name, xmlOf(geometry)]]))).arrayBuffer())
  const preset = (name: string, adj = '') => `<a:prstGeom prst="${name}"><a:avLst>${adj}</a:avLst></a:prstGeom>`
  /** left, top, right and bottom of the text in 21600ths of the frame `w` × `h` */
  const area = (blob: Uint8Array, w = 1000, h = 1000) => {
    const xml = geomXml(100, props({ [P.geoRight]: 1000, [P.geoBottom]: 1000, ...path, [P.metroBlob]: blob }), w, h, true)
    expect(xml).toContain(at('moveTo', HEART[0]) + at('lnTo', HEART[1]))
    return [...xml.matchAll(/ (\d+) 21600"/g)].map((m) => Number(m[1]))
  }
  // what the format says of its own type 100, and where nothing else is said
  const CIRCLE = [3163, 3163, 18437, 18437]

  test('tags that do not end take no time', async () => {
    // (each beginning was tried with each `prst` and each length: over a second for one shape)
    const blob = await zipped('<a:prstGeom '.repeat(400) + 'prst="a" '.repeat(2000))
    const start = performance.now()
    for (let i = 0; i < 20; i++) expect(area(blob)).toEqual(CIRCLE)
    expect(performance.now() - start).toBeLessThan(5000)
  })

  test('says where its text stands, as Office takes it', async () => {
    // (a heart: a sixth in, a quarter down; to two thirds of its height)
    for (const name of ['drs/shapexml.xml', 'drs/e2oDoc.xml']) expect(area(await zipped(preset('heart'), name))).toEqual([3600, 5400, 18000, 14400])
    // a pie, whose rectangle the standard gives with two of its sides in each other's place
    expect(area(await zipped(preset('pie')))).toEqual(CIRCLE)
    // with its adjust value, by the proportions of the shape
    const frame = async (w: number, h: number) => area(await zipped(preset('frame', '<a:gd name="adj1" fmla="val 25000"/>')), w, h)
    expect(await frame(1000, 1000)).toEqual([5400, 5400, 16200, 16200])
    expect(await frame(2000, 1000)).toEqual([2700, 5400, 18900, 16200])
    // (each format has units of its own)
    for (const unit of [0.007, 1e5]) expect(await frame(2000 * unit, 1000 * unit)).toEqual([2700, 5400, 18900, 16200])
    expect(area(await zipped(preset('heart')), 7, 7)).toEqual([3600, 5400, 18000, 14400])
  })

  test('one that is not known or cannot be read says nothing', async () => {
    const heart = await zipped(preset('heart'))
    for (const blob of [await zipped(preset('blob')), await zipped('<a:custGeom/>'), await zipped(preset('heart'), 'drs/other.xml'), heart.slice(0, 60), new Uint8Array(40), new Uint8Array(3)]) expect(area(blob)).toEqual(CIRCLE)
    for (let i = 0; i < heart.length; i++) expect(() => area(heart.map((v, k) => (k === i ? v ^ 0xff : v)))).not.toThrow()
  })

  test('its file is unpacked as zlib does, as far as it is needed', () => {
    let seed = 3
    const rnd = (n: number) => ((seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) >>> 8) % n
    for (let i = 0; i < 200; i++) {
      const letters = 1 + rnd(200)
      const data = Uint8Array.from({ length: rnd(9000) }, () => rnd(letters))
      const packed = new Uint8Array(deflateRawSync(data, { level: i % 10, strategy: i % 5 }))
      expect(inflate(packed, 9000)).toEqual(data)
      expect(inflate(packed, 100)).toEqual(data.slice(0, 100))
      expect(inflate(packed.subarray(0, rnd(packed.length)), 9000).length).toBeLessThanOrEqual(data.length)
    }
    expect(inflate(Uint8Array.of(7, 1, 2), 10)).toHaveLength(0)
  })
})

describe('the numbers of an outline', () => {
  /** the next number a computer has after `v`, `n` of them on */
  const next = (v: number, n: number) => {
    const bits = new DataView(new ArrayBuffer(8))
    bits.setFloat64(0, v)
    bits.setBigInt64(0, bits.getBigInt64(0) + BigInt(n))
    return bits.getFloat64(0)
  }

  test('a sine that ends in another digit gives the same document', () => {
    // (the last digits of a sine are not the same in every browser: half a unit is rounded one way in all of them)
    for (const v of [141605.5, 0.5, 2.5, 1e6 + 0.5, -141605.5, -0.5])
      for (const f of [whole, coord]) expect(new Set([-3, -1, 0, 1, 3].map((n) => f(next(v, n)))).size).toBe(1)
    expect([141605.5, 141605.49, 141605.51, -2.4, 7].map(whole)).toEqual([141606, 141605, 141606, -2, 7])
    const outline = (n: number) => {
      const b = new PathBuilder((x, y) => [next(x, n), next(y, -n)])
      b.moveTo(141605.5, 10.5)
      b.arc(100.5, 100.5, 50, 20, 0, 1, false)
      b.end()
      return b.paths[0].d
    }
    for (const n of [-2, -1, 1, 2]) expect(outline(n)).toBe(outline(0))
  })

  test('are those a reader takes, whatever the space they are measured in', () => {
    expect([3e9, -3e9].map(coord)).toEqual([0x7fffffff, -0x7fffffff])
    // a space of -2,000,000,000 to 2,000,000,000
    const xml = geom(100, { [P.pVertices]: wide([[-2e9, -2e9], [2e9, 0], [0, 2e9]]), [P.pSegmentInfo]: segments(MOVE, lines(2), CLOSE, END), [P.geoLeft]: -2e9, [P.geoTop]: -2e9, [P.geoRight]: 2e9, [P.geoBottom]: 2e9 })
    for (const m of xml.matchAll(/ (?:x|y|w|h)="(-?\d+)"/g)) expect(Math.abs(Number(m[1]))).toBeLessThanOrEqual(0x7fffffff)
    expect(paths(xml)).toHaveLength(1)
  })
})

describe('the parts of a path', () => {
  const drawn = (draw: (b: PathBuilder) => void) => {
    const b = new PathBuilder((x, y) => [x, y])
    draw(b)
    b.end()
    return { d: b.paths[0].d, unclosed: b.unclosed }
  }

  test('what follows a closed one starts where that one did', () => {
    const { d } = drawn((b) => (b.moveTo(1, 2), b.lineTo(5, 5), b.close(), b.quadrant(10, 20, true)))
    expect(d).toContain('<a:cubicBezTo><a:pt x="6" y="2"/>')
  })

  test('an arc without a size is nothing, one that is flat a line', () => {
    expect(drawn((b) => (b.moveTo(1, 2), b.arcBetween(5, 5, 5, 5, 0, 0, 9, 9, true, false))).d).toBe(at('moveTo', [1, 2]))
    expect(drawn((b) => (b.moveTo(0, 0), b.arcBetween(0, 5, 9, 5, 0, 5, 9, 5, true, false))).d).toBe(at('moveTo', [0, 0]) + at('lnTo', [9, 5]))
  })

  test('a curve starts at the current point; one that does not end where it started is open', () => {
    const from = (draw: (b: PathBuilder) => void) => drawn((b) => ((b.x = 3), draw(b)))
    expect(from((b) => b.cubic(1, 1, 2, 2, 4, 4)).d).toStartWith(at('moveTo', [3, 0]))
    expect(from((b) => b.quad(1, 1, 2, 2))).toEqual({ d: at('moveTo', [3, 0]) + at('quadBezTo', [1, 1], [2, 2]), unclosed: true })
    expect(drawn((b) => (b.moveTo(0, 0), b.lineTo(9, 9), b.close())).unclosed).toBe(false)
  })
})

describe('what a file can say of a path', () => {
  test('a very large drawing: shapes past what a document can hold are rectangles', () => {
    const shape = { [P.pVertices]: small(HEART), [P.pSegmentInfo]: segments(MOVE, lines(3), CLOSE, END) }
    const one = outlineRoom()
    const all = one.left
    geom(100, shape, one)
    const takes = all - one.left
    expect(takes).toBeGreaterThan(100)
    // room for two of them
    const room = { left: 2 * takes + 10 }
    const drawing = [1, 2, 3, 4].map(() => geom(100, shape, room))
    expect(drawing.map((xml) => xml.includes('<a:custGeom>'))).toEqual([true, true, false, false])
    expect(drawing[2]).toContain('prst="rect"')
    // (a type the format has takes nothing of it)
    expect(geom(12, {}, room)).toContain('prst="star5"')
  })

  test('so in a .ppt, a .doc and an .rtf', async () => {
    const points = Array.from({ length: 60000 }, (_, i): Pt => [(i * 7) % 1000, (i * 13) % 1000])
    const size: [number, number][] = [[P.geoRight, 1000], [P.geoBottom, 1000]]
    const complex: [number, Uint8Array][] = [[P.pVertices, small(points)]]
    const kinds = (xml: string) => [...xml.matchAll(/<a:(custGeom>|prstGeom prst="rect")/g)].map((m) => m[1])
    // (2.4 million characters each)
    const expected = [...Array(8).fill('custGeom>'), ...Array(2).fill('prstGeom prst="rect"')]
    const partOf = async (file: Blob, part: string) => (await ZipArchive.open(new BlobSource(file))).text(part)

    const b = new PptBuilder()
    b.master(defaultMaster())
    for (let i = 0; i < 2; i++) b.slide({ shapes: Array.from({ length: 5 }, () => shape({ spt: 100, at: [0, 0, 576, 576], props: size, complex })) })
    const ppt = await pptToPptx(Cfb.open(b.build()))
    expect([...kinds(await partOf(ppt, 'ppt/slides/slide1.xml')), ...kinds(await partOf(ppt, 'ppt/slides/slide2.xml'))]).toEqual(expected)

    const d = new DocBuilder()
    const bytes = [...complex[0][1]]
    d.p([...Array.from({ length: 10 }, () => d.shape({ spt: 100, rect: [0, 0, 1440, 1440], props: size, complex: [[P.pVertices, bytes]] })), { text: 'x' }])
    expect(kinds(await partOf(await docToDocx(Cfb.open(d.build())), 'word/document.xml'))).toEqual(expected)

    const sp = (name: string, value: string | number) => `{\\sp{\\sn ${name}}{\\sv ${value}}}`
    const one = `{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright1440\\shpbottom1440${sp('shapeType', 100)}${sp('geoRight', 1000)}${sp('geoBottom', 1000)}${sp('pVerticies', `4;${points.length};${points.map((p) => `(${p})`).join(';')}`)}}}`
    const rtf = await convertRtf(new TextEncoder().encode(`{\\rtf1 x${one.repeat(10)}\\par}`))
    expect(kinds(await partOf(rtf.file, 'word/document.xml'))).toEqual(expected)
  }, 30000)

  test('sizes of nothing, and vertices that end too soon', () => {
    expect(geom(100, { [P.pVertices]: small(HEART), [P.geoRight]: 0 })).toContain('prst="rect"')
    // (a flat one has a size of nothing across it)
    expect(geom(0, { [P.pVertices]: small([[0, 0], [1000, 0]]), [P.geoBottom]: 0 })).toContain('<a:custGeom>')
    expect(geom(100, { [P.pVertices]: small(HEART.slice(0, 2)), [P.pSegmentInfo]: segments(MOVE, curves(500), escape(4, 255), lines(900), END) })).toContain(at('moveTo', HEART[0]))
  })

  test('anything at all: numbers a reader takes, in bounded time and size', () => {
    let seed = 7
    const rnd = () => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0)
    const words = (n: number, size: number) => msoArray(Array.from({ length: n }, () => Array.from({ length: size }, () => (rnd() >>> 16) & 0xff)), size)
    for (let i = 0; i < 500; i++) {
      const xml = geom([0, 99, 100, 4095][i % 4], { [P.pVertices]: words(60, i % 2 ? 4 : 8), [P.pSegmentInfo]: words(30, 2), [P.pGuides]: words(128, 8), [P.pInscribe]: words(1, 16), [P.geoRight]: rnd(), [P.geoBottom]: i % 3 ? rnd() : 0 })
      expect(xml).not.toMatch(/NaN|Infinity|undefined|="[^"]*(\.|e\+)/)
      expect(() => through(xml)).not.toThrow()
    }
    const many = words(0xffff, 4)
    for (let kind = 0; kind < 32; kind++) expect(geom(100, { [P.pVertices]: many, [P.pSegmentInfo]: msoArray(Array(0xffff).fill(u16(escape(kind, 255))), 2) }).length).toBeLessThan(3e7)
  }, 30000)
})
