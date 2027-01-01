/** Gradients, outlines and picture fills of a slide, pixel by pixel against what PowerPoint makes of the same. */
import { describe, expect, test } from 'bun:test'
import { readFileSync, writeFileSync } from 'node:fs'
import type { Locator } from 'playwright-core'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { Engine } from '../src/core/worker/engine'
import { testFont } from '../test/font-builder'
import { png } from '../test/iwork-builder'
import { rgba } from '../test/xlsx-over-builder'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const rgb = (hex: string, alpha = 100) => `<a:srgbClr val="${hex}">${alpha < 100 ? `<a:alpha val="${alpha * 1000}"/>` : ''}</a:srgbClr>`
const solid = (hex: string) => `<a:solidFill>${rgb(hex)}</a:solidFill>`
const grad = (a: string, b: string, way: string, attrs = '') => `<a:gradFill${attrs}><a:gsLst><a:gs pos="0">${a}</a:gs><a:gs pos="100000">${b}</a:gs></a:gsLst>${way}</a:gradFill>`
const lin = (deg: number) => `<a:lin ang="${deg * 60000}" scaled="0"/>`
const round = (to: string, tile = '') => `<a:path path="circle"><a:fillToRect ${to}/></a:path>${tile && `<a:tileRect ${tile}/>`}`
const sp = (id: number, [x, y, w, h]: number[], spPr: string, { geom = 'rect', xf = '', text = '', av = '' } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${xf}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst>${av}</a:avLst></a:prstGeom>${spPr}</p:spPr>${text}</p:sp>`

async function open(shapes: string, change?: (z: Record<string, Uint8Array<ArrayBuffer>>) => void) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const s = 'ppt/slides/slide1.xml'
  z[s] = strToU8(strFromU8(z[s]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${shapes}</p:spTree>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/></Relationships>'))
  z['ppt/media/p.png'] = png(64, 44, [220, 40, 40], [30, 90, 220]) as Uint8Array<ArrayBuffer>
  change?.(z)
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/office.pptx' }, { setup: (v) => v.page.route('**/gen/office.pptx', (r) => r.fulfill({ body: file })) })
  const frame = v.page.locator('.de-slide-frame').first()
  await frame.locator('[data-top="10"]').first().waitFor()
  await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame [data-de-painting]'))
  await v.page.waitForTimeout(400)
  /** what each way of showing the slide shows: the screen, its thumbnail, the PDF (drawn by pdf.js) and the SVG picture */
  const all = async (shot?: string): Promise<[string, (x: number, y: number) => number[]][]> => {
    const e = new Engine(() => {})
    await e.open(new Blob([file as BlobPart]), { name: 'office.pptx' })
    await e.call('fonts.set', [[{ family: 'Arial', src: testFont({ family: 'Arial', advance: 720, space: 250 }) }]])
    const pdf = [...new Uint8Array(await ((await e.call('pdf', [{}])) as Blob).arrayBuffer())]
    const svg = (await e.call('pptx.svg', [0])) as string
    const drawn = await v.page.evaluate(
      async ([bytes, svg]) => {
        const canvas = () => Object.assign(document.createElement('canvas'), { width: 1280, height: 720 })
        const lib = await window.__pdfjs()
        const page = await (await lib.getDocument({ data: new Uint8Array(bytes as number[]), isEvalSupported: false }).promise).getPage(1)
        const a = canvas()
        await page.render({ canvas: a, viewport: page.getViewport({ scale: 1280 / page.getViewport({ scale: 1 }).width }) } as never).promise
        const img = new Image()
        img.src = `data:image/svg+xml,${encodeURIComponent(svg as string)}`
        await img.decode()
        const b = canvas()
        b.getContext('2d')!.drawImage(img, 0, 0, 1280, 720)
        return [a, b].map((c) => c.toDataURL().split(',')[1])
      },
      [pdf, svg] as const,
    )
    const out: [string, (x: number, y: number) => number[]][] = [['screen', await colors(frame, shot)], ['thumbnail', await colors(v.page.locator('.de-thumb').first())]]
    for (const [i, name] of ['pdf', 'svg'].entries()) {
      const bytes = Buffer.from(drawn[i], 'base64')
      if (shot) writeFileSync(shot.replace('.png', `-${name}.png`), bytes)
      const px = await decodePng(new Uint8Array(bytes))
      out.push([name, (x, y) => [0, 1, 2].map((k) => px.color[(Math.floor(y) * px.w + Math.floor(x)) * px.channels + k])])
    }
    return out
  }
  return { v, frame, all }
}

/** the color of a place of a slide drawn in `frame` (px of the slide), from a screenshot of it */
async function colors(frame: Locator, file?: string) {
  const shot = await frame.screenshot()
  if (file) writeFileSync(file, shot)
  const px = await decodePng(new Uint8Array(shot))
  const inner = frame.locator('.de-slide-inner')
  const slide = (await inner.boundingBox())!
  const f = (await frame.boundingBox())!
  const k = slide.width / (await inner.evaluate((e) => (e as HTMLElement).offsetWidth))
  return (x: number, y: number) => {
    const i = (Math.floor(y * k + slide.y - f.y) * px.w + Math.floor(x * k + slide.x - f.x)) * px.channels
    return [px.color[i], px.color[i + 1], px.color[i + 2]]
  }
}

const off = (a: number[], b: number[]) => Math.max(...a.map((v, i) => Math.abs(v - b[i])))
const between = (a: number[], b: number[], t: number) => a.map((v, i) => v + (b[i] - v) * t)

/** ids of the page that are there more than once */
const twice = (v: Awaited<ReturnType<typeof viewer>>) =>
  v.page.evaluate(() => {
    const ids = [...document.querySelectorAll('.de-slide-frame [id], .de-thumb [id]')].map((e) => e.id)
    return ids.filter((id, i) => ids.indexOf(id) !== i)
  })

describe('gradients', () => {
  const [Y, R] = [[255, 255, 0], [192, 0, 0]]
  const [yellow, red] = [rgb('FFFF00'), rgb('C00000')]

  test('from a corner or a point outside the shape, the last color is at the circle through the corners (#1654)', async () => {
    const box = [40, 40, 200, 200]
    const at = (i: number) => [40 + 240 * i, 40, 200, 200]
    const { v, all } = await open(
      sp(10, at(0), grad(yellow, red, round('r="100000" b="100000"'))) +
        sp(11, at(1), grad(yellow, red, round('l="100000" t="100000"'))) +
        // (the preset of PowerPoint, its outer circle that of a rectangle twice as large)
        sp(12, at(2), grad(yellow, red, round('r="100000" b="100000"', 'l="-100000" t="-100000"'))) +
        // (the background of the Office theme of 2007)
        sp(13, at(3), grad(yellow, red, round('l="50000" t="-80000" r="50000" b="180000"'))) +
        sp(14, [40, 280, 400, 100], grad(yellow, red, round('l="50000" t="50000" r="50000" b="50000"'))) +
        // the same in an ellipse, and with colors that let the slide through
        sp(15, [480, 280, 200, 200], grad(rgb('FFFF00', 50), rgb('C00000', 50), round('l="50000" t="-80000" r="50000" b="180000"')), { geom: 'ellipse' }),
    )
    for (const [k, see] of await all(process.env.GRAD_SHOT)) {
      const near = (x: number, y: number, want: number[], most = k === 'thumbnail' ? 14 : 5) => expect([k, x, y, off(see(x, y), want) <= most, see(x, y), want]).toEqual([k, x, y, true, see(x, y), want])
      /** how far along the colors a point of a square of 200 px is: the first circle from `f` (radius 0) to the box's that reaches it */
      const t = (px: number, py: number, fx: number, fy: number) => {
        const [dx, dy, qx, qy, r2] = [100 - fx, 100 - fy, px - fx, py - fy, 20000]
        const [a, b, c] = [dx * dx + dy * dy - r2, qx * dx + qy * dy, qx * qx + qy * qy]
        if (Math.abs(a) < 1e-6) return c / (2 * b)
        const roots = [(b - Math.sqrt(b * b - a * c)) / a, (b + Math.sqrt(b * b - a * c)) / a].filter((v) => v >= 0)
        return Math.min(...roots)
      }
      for (const [px, py] of [[100, 100], [180, 20], [20, 180], [180, 180], [100, 30], [30, 60]]) {
        near(box[0] + px, box[1] + py, between(Y, R, t(px, py, 0, 0)))
        near(280 + px, 40 + py, between(Y, R, t(200 - px, 200 - py, 0, 0)))
        near(760 + px, 40 + py, between(Y, R, t(px, py, 100, -160)))
        // (concentric: from the bottom right corner to the top left one)
        near(520 + px, 40 + py, between(Y, R, Math.hypot(px, py) / Math.hypot(200, 200)))
      }
      near(240, 330, Y)
      near(430, 330, between(Y, R, 190 / Math.hypot(200, 50)))
      near(580, 380, between(between(Y, R, t(100, 100, 100, -160)), [255, 255, 255], 0.5))
    }
    expect(await twice(v)).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('to another color that is clear, the color changes along the way (#1660)', async () => {
    const { v, all } = await open(sp(10, [40, 40, 400, 100], grad(rgb('FF0000'), rgb('0000FF', 0), lin(0))) + sp(11, [40, 200, 400, 100], `<a:noFill/><a:ln w="254000">${grad(rgb('FF0000'), rgb('0000FF', 0), lin(0))}</a:ln>`))
    // half way half of the purple between them, on white
    const want = (t: number) => between([255, 255, 255], between([255, 0, 0], [0, 0, 255], t), 1 - t)
    for (const [k, see] of await all(process.env.CLEAR_SHOT)) {
      const most = k === 'thumbnail' ? 14 : 4
      for (const t of [0.1, 0.25, 0.5, 0.75, 0.9]) {
        expect([k, t, off(see(40 + 400 * t, 90), want(t)) <= most, see(40 + 400 * t, 90)]).toEqual([k, t, true, see(40 + 400 * t, 90)])
        // the line's spans the shape with the line on it
        expect([k, t, off(see(40 + 400 * t, 200), want((400 * t + 13.33) / 426.67)) <= most, see(40 + 400 * t, 200)]).toEqual([k, t, true, see(40 + 400 * t, 200)])
      }
    }
    expect(v.errors).toEqual([])
  })

  test('a line, an outline and the outline of text have all of their colors (#1653)', async () => {
    const ln = (w: number, fill: string, more = '') => `<a:ln w="${emu(w)}">${fill}${more}</a:ln>`
    const across = grad(rgb('FF0000'), rgb('0000FF'), lin(0))
    const text = `<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="9600" b="1"><a:ln w="50800">${across}</a:ln><a:noFill/><a:latin typeface="Arial"/></a:rPr><a:t>HHHH</a:t></a:r></a:p></p:txBody>`
    const { v, all } = await open(
      sp(10, [40, 40, 300, 100], `<a:noFill/>${ln(20, across)}`) +
        sp(11, [400, 90, 300, 0], ln(20, across), { geom: 'line' }) +
        sp(12, [760, 40, 300, 100], `<a:noFill/>${ln(20, across)}`, { xf: ' flipH="1"' }) +
        sp(13, [400, 160, 300, 0], ln(6, across, '<a:tailEnd type="triangle"/>'), { geom: 'line' }) +
        sp(14, [40, 200, 400, 160], '<a:noFill/>', { text }) +
        sp(15, [500, 220, 200, 100], `${solid('FFFFFF')}${ln(20, grad(yellow, red, round('l="50000" t="-80000" r="50000" b="180000"')))}`),
    )
    const drawn = await all(process.env.LINE_SHOT)
    for (const [k, see] of drawn) {
      const near = (x: number, y: number, t: number) => expect([k, x, y, off(see(x, y), between([255, 0, 0], [0, 0, 255], t)) <= (k === 'thumbnail' ? 16 : 6), see(x, y)]).toEqual([k, x, y, true, see(x, y)])
      for (const x of [20, 150, 280]) {
        near(40 + x, 40, (x + 10) / 320)
        near(760 + x, 140, (310 - x) / 320)
        near(400 + x, 90, (x + 10) / 320)
      }
      near(40, 90, 10 / 320)
      near(340, 90, 310 / 320)
      // the head has the line's
      if (k !== 'thumbnail') near(690, 160, 293 / 306)
      // around a point above it: lightest in the middle of its top, darkest at the lower corners
      const green = [see(600, 220), see(600, 320), see(500, 320)].map((c) => c[1])
      expect([k, green[0] > green[1] + 60 && green[1] > green[2] + 40, green]).toEqual([k, true, green])
    }
    // the letters are hollow, their edges from red to blue
    for (const [k, see] of drawn) {
      if (k === 'thumbnail') continue
      const ink: number[][] = []
      for (let x = 40; x < 440; x++) for (let y = 215; y < 340; y += 3) if (see(x, y)[1] < 12) ink.push([x, ...see(x, y)])
      const [x0, x1] = [Math.min(...ink.map((p) => p[0])), Math.max(...ink.map((p) => p[0]))]
      expect([k, ink.length > 1000 && ink.length < 9000, ink.length]).toEqual([k, true, ink.length])
      const far = ink.filter(([x, r, , b]) => Math.abs(b / (r + b) - (x - x0) / (x1 - x0)) > 0.06)
      expect([k, far.length / ink.length < 0.02, far.slice(0, 3)]).toEqual([k, true, far.slice(0, 3)])
    }
    expect(await twice(v)).toEqual([])
    expect(v.errors).toEqual([])
  })
})

describe('outlines', () => {
  const [RED, YELLOW, WHITE] = [[192, 0, 0], [255, 255, 0], [255, 255, 255]]
  const ln = (w: number, attrs = '', more = '') => `<a:ln w="${emu(w)}"${attrs}>${solid('C00000')}${more}</a:ln>`
  const pic = (id: number, [x, y, w, h]: number[], geom: string, more: string) =>
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="P${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdY"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${more}</p:spPr></p:pic>`
  const yellowPicture = (z: Record<string, Uint8Array<ArrayBuffer>>) => {
    const rels = 'ppt/slides/_rels/slide1.xml.rels'
    z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdY" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/y.png"/></Relationships>'))
    z['ppt/media/y.png'] = png(8, 8, YELLOW as [number, number, number], YELLOW as [number, number, number]) as Uint8Array<ArrayBuffer>
  }

  test('an inner one lies in the shape (#1755), that of a picture around it (#1746)', async () => {
    const { v, all } = await open(
      sp(10, [60, 60, 200, 140], `${solid('FFFF00')}${ln(30, ' algn="in"')}`) +
        sp(11, [340, 60, 200, 140], `${solid('FFFF00')}${ln(30, ' algn="in"')}`, { geom: 'ellipse' }) +
        sp(12, [620, 60, 200, 140], `${solid('FFFF00')}${ln(30)}`) +
        pic(13, [60, 300, 200, 140], 'rect', ln(30)) +
        pic(14, [340, 300, 200, 140], 'ellipse', ln(30)) +
        pic(15, [620, 300, 200, 140], 'roundRect', ln(30)),
      yellowPicture,
    )
    for (const [k, see] of await all(process.env.EDGE_SHOT)) {
      // (a thumbnail is a fifth as large: nothing is asked so near to an edge there)
      const by = k === 'thumbnail' ? 8 : 2
      const is = (x: number, y: number, want: number[]) => expect([k, x, y, off(see(x, y), want) <= 40, see(x, y)]).toEqual([k, x, y, true, see(x, y)])
      const edge = (x: number, y: number, dx: number, dy: number, a: number[], b: number[]) => {
        is(x - dx * by, y - dy * by, a)
        is(x + dx * by, y + dy * by, b)
      }
      // from outside over the edge, and from the line to the fill
      for (const left of [60, 340]) {
        edge(left, 130, 1, 0, WHITE, RED)
        edge(left + 30, 130, 1, 0, RED, YELLOW)
        edge(left + 100, 60, 0, 1, WHITE, RED)
        edge(left + 100, 90, 0, 1, RED, YELLOW)
      }
      edge(605, 130, 1, 0, WHITE, RED)
      edge(635, 130, 1, 0, RED, YELLOW)
      for (const left of [60, 340, 620]) {
        edge(left - 30, 370, 1, 0, WHITE, RED)
        edge(left, 370, 1, 0, RED, YELLOW)
        edge(left + 100, 270, 0, 1, WHITE, RED)
        edge(left + 100, 300, 0, 1, RED, YELLOW)
      }
      if (k === 'thumbnail') continue
      // the corners: of an inner line round outside (the fill is seen in them) and pointed inside, of a picture's too
      is(61, 61, YELLOW)
      is(68, 68, RED)
      is(88, 88, RED)
      is(92, 92, YELLOW)
      is(32, 272, WHITE)
      is(38, 278, RED)
      is(58, 298, RED)
      is(62, 302, YELLOW)
    }
    expect(v.errors).toEqual([])
  })

  test('an open arrow has its point at the end of the line and strokes as wide as it (#1745)', async () => {
    const arrow = (id: number, y: number, size: string) => sp(id, [100, y, 400, 0], ln(20, '', `<a:tailEnd type="arrow" w="${size}" len="${size}"/>`), { geom: 'line' })
    const { v, all } = await open(sp(10, [700, 400, 10, 10], solid('00B050')) + arrow(11, 80, 'sm') + arrow(12, 220, 'med') + arrow(13, 400, 'lg'))
    for (const [k, see] of await all(process.env.ARROW_SHOT)) {
      if (k === 'thumbnail') continue
      const inked = (x: number, y: number) => see(x, y)[1] < 128
      for (const [y, size] of [[80, 3.5], [220, 4.5], [400, 6]]) {
        const xs = Array.from({ length: 100 }, (_, i) => 440 + i).filter((x) => inked(x, y))
        expect([k, size, Math.abs(xs.at(-1)! - 499) <= 1, xs.at(-1)]).toEqual([k, size, true, xs.at(-1)])
        const ys: number[] = []
        for (let dy = -80; dy < 80; dy++) for (let x = 360; x < 500; x += 2) if (inked(x, y + dy)) ys.push(dy)
        const wide = Math.max(...ys) - Math.min(...ys) + 1
        expect([k, size, Math.abs(wide - size * 20) <= 2, wide]).toEqual([k, size, true, wide])
      }
    }
    expect(v.errors).toEqual([])
  })
})

test('a picture that does not turn with its shape is upright in it, over the rectangle around it (#1759)', async () => {
  const fill = (attrs: string) => `<a:blipFill${attrs}><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
  const still = fill(' rotWithShape="0"')
  const turned = [
    { x: 60, y: 80, rot: 0, geom: 'rect', flip: ' flipH="1"', line: '' },
    { x: 340, y: 80, rot: 30, geom: 'rect', flip: '', line: '' },
    { x: 620, y: 80, rot: 30, geom: 'ellipse', flip: ' flipH="1"', line: '' },
    { x: 900, y: 80, rot: 90, geom: 'roundRect', flip: '', line: '' },
    { x: 60, y: 340, rot: 45, geom: 'rect', flip: ' flipV="1"', line: `<a:ln w="12700">${solid('000000')}</a:ln>` },
    { x: 340, y: 340, rot: 200, geom: 'rect', flip: '', line: '' },
  ]
  const { v, all } = await open(
    turned.map((t, i) => sp(10 + i, [t.x, t.y, 200, 120], still + t.line, { geom: t.geom, xf: ` rot="${t.rot * 60000}"${t.flip}` })).join('') + sp(20, [620, 340, 200, 120], fill(' rotWithShape="1"'), { xf: ' rot="5400000"' }),
  )
  for (const [k, see] of await all(process.env.STILL_SHOT)) {
    const most = k === 'thumbnail' ? 16 : 8
    const is = (x: number, y: number, want: number[]) => expect([k, x, y, off(see(x, y), want) <= most, see(x, y)]).toEqual([k, x, y, true, see(x, y)])
    for (const t of turned) {
      const a = (t.rot * Math.PI) / 180
      const w = Math.abs(200 * Math.cos(a)) + Math.abs(120 * Math.sin(a))
      const [cx, cy] = [t.x + 100, t.y + 60]
      // the colors go from left to right over the rectangle around the turned shape, and nothing is outside of the shape
      for (const [u, z] of [[0, 0], [-80, 0], [80, 0], [0, 48], [0, -48], [-60, 30], [60, -30]]) {
        const x = cx + u * Math.cos(a) - z * Math.sin(a)
        is(x, cy + u * Math.sin(a) + z * Math.cos(a), between([220, 40, 40], [30, 90, 220], (x - cx + w / 2) / w))
      }
      for (const z of [-68, 68]) is(cx - z * Math.sin(a), cy + z * Math.cos(a), [255, 255, 255])
    }
    // one that turns has them along its own side
    is(720, 320, between([220, 40, 40], [30, 90, 220], 20 / 200))
    is(720, 480, between([220, 40, 40], [30, 90, 220], 180 / 200))
  }
  expect(v.errors).toEqual([])
})

test('the tiles of a picture that states no resolution are laid at 72 dpi (#1661)', async () => {
  // (from red to blue in each tile: it starts anew where a tile does)
  const tile = (more = '') => `<a:blipFill><a:blip r:embed="rIdP"/><a:srcRect/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>${more}`
  const { v, all } = await open(sp(10, [40, 40, 400, 200], tile()) + sp(11, [500, 40, 400, 200], tile(), { geom: 'ellipse' }))
  const wide = (64 * 96) / 72
  for (const [k, see] of await all(process.env.TILE_SHOT)) {
    if (k === 'thumbnail') continue
    for (const [i, x0] of [[0, 40], [1, 40], [2, 40], [3, 40], [1, 500], [2, 500]]) {
      for (const [t, want] of [[0.08, 'red'], [0.92, 'blue']] as const) {
        const [r, , b] = see(x0 + (i + t) * wide, 140)
        expect([k, x0, i, t, r > b ? 'red' : 'blue']).toEqual([k, x0, i, t, want])
      }
    }
  }
  expect(v.errors).toEqual([])
})

test('the fill of a picture is seen through its clear half; where the picture cannot be shown, the box that says so is', async () => {
  const pic = (id: number, x: number, rid: string, look: string, { geom = 'rect', xf = '', y = 100 } = {}) =>
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="P${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm${xf}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${look}</p:spPr></p:pic>`
  const { v, all } = await open(
    pic(10, 40, 'rIdHalf', solid('00B050')) + pic(11, 300, 'rIdHalf', solid('FFFF00'), { geom: 'ellipse' }) + pic(12, 560, 'rIdHalf', solid('00B0F0'), { xf: ' rot="5400000"' }) + pic(13, 820, 'rIdWmf', solid('FFFF00')) + pic(14, 40.4, 'rIdRed', solid('00B050'), { y: 400.4 }),
    (z) => {
      const edit = (path: string, from: string | RegExp, to: string) => (z[path] = strToU8(strFromU8(z[path]).replace(from, to)))
      const rel = (id: string, file: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${file}"/>`
      edit('ppt/slides/_rels/slide1.xml.rels', '</Relationships>', `${rel('rIdHalf', 'half.png')}${rel('rIdWmf', 'eq.wmf')}${rel('rIdRed', 'red.png')}</Relationships>`)
      edit('[Content_Types].xml', /<Types[^>]*>/, '$&<Default Extension="wmf" ContentType="image/x-wmf"/>')
      // (red on its left half)
      Object.assign(z, { 'ppt/media/half.png': rgba(20, 10, (x) => [192, 0, 0, x < 10 ? 255 : 0]), 'ppt/media/eq.wmf': Uint8Array.of(0xd7, 0xcd, 0xc6, 0x9a), 'ppt/media/red.png': png(20, 10, [192, 0, 0], [192, 0, 0]) })
    },
  )
  for (const [k, see] of await all(process.env.PICTURE_SHOT)) {
    const is = (x: number, y: number, want: number[]) => expect([k, x, y, off(see(x, y), want) <= (k === 'thumbnail' ? 16 : 5), see(x, y)]).toEqual([k, x, y, true, see(x, y)])
    const [RED, WHITE] = [[192, 0, 0], [255, 255, 255]]
    is(80, 150, RED)
    is(200, 150, [0, 176, 80])
    is(340, 150, RED)
    is(460, 150, [255, 255, 0])
    is(495, 105, WHITE)
    // (turned about its middle: the clear half is the lower one)
    is(660, 80, RED)
    is(660, 220, [0, 176, 240])
    is(580, 150, WHITE)
    // (no line of it along the edges of a picture that hides it: from the white of the slide to the red of the picture, nothing has less red)
    const across = [...Array(40).keys()].flatMap((i) => [see(30 + i / 2, 450), see(230 + i / 2, 450), see(140, 390 + i / 2), see(140, 490 + i / 2)])
    expect([k, Math.min(...across.map(([r]) => r))]).toEqual([k, expect.closeTo(192, -1)])
  }
  const label = v.page.locator('.de-slide-frame [data-top="13"] .de-ph').first()
  expect(await label.innerText()).toContain('WMF')
  expect(await label.evaluate((e) => ((b) => e.contains(document.elementFromPoint(b.x + b.width / 2, b.y + b.height / 2)))(e.getBoundingClientRect()))).toBe(true)
  expect(v.errors).toEqual([])
})

describe('shadows', () => {
  const effects = (list: string) => `<a:effectLst>${list}</a:effectLst>`
  const outer = (attrs: string) => effects(`<a:outerShdw${attrs}>${rgb('000000', 60)}</a:outerShdw>`)
  const cell = `<a:tc><a:txBody><a:bodyPr/><a:p><a:endParaRPr lang="en-US" sz="1000"/></a:p></a:txBody><a:tcPr>${solid('FFFF00')}</a:tcPr></a:tc>`
  const table = (id: number, [x, y]: number[], list: string, clear = false) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(240)}" cy="${emu(120)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr>${list}</a:tblPr><a:tblGrid><a:gridCol w="${emu(120)}"/><a:gridCol w="${emu(120)}"/></a:tblGrid>${`<a:tr h="${emu(60)}">${cell}${cell}</a:tr>`.repeat(2).replaceAll(solid('FFFF00'), clear ? '<a:noFill/>' : '$&')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

  test('of a table (#1756), and of a preset (#1750), lie beside what casts them', async () => {
    const preset = (n: number) => effects(`<a:prstShdw prst="shdw${n}" dist="${emu(28.28)}" dir="2700000">${rgb('808080', 50)}</a:prstShdw>`)
    const { v, all } = await open(
      table(10, [60, 60], outer(` blurRad="${emu(4)}" dist="${emu(28.28)}" dir="2700000" algn="tl" rotWithShape="0"`)) +
        table(11, [400, 60], '') +
        // as large and half as large again, from its top left corner
        table(12, [740, 60], outer(' dist="0" dir="0" sx="150000" sy="150000" algn="tl" rotWithShape="0"')) +
        // (with no fill: its lines)
        table(15, [740, 360], outer(' dist="0" dir="0" sx="150000" sy="150000" algn="tl" rotWithShape="0"'), true) +
        sp(13, [60, 360, 160, 120], solid('00B0F0') + preset(1)) +
        sp(14, [400, 360, 160, 120], solid('00B0F0') + preset(6), { geom: 'ellipse' }),
    )
    for (const [k, see] of await all(process.env.SHADOW_SHOT)) {
      const is = (x: number, y: number, want: number[]) => expect([k, x, y, off(see(x, y), want) <= (k === 'thumbnail' ? 24 : 8), see(x, y)]).toEqual([k, x, y, true, see(x, y)])
      const [WHITE, YELLOW, GRAY, PALE, BLUE] = [[255, 255, 255], [255, 255, 0], [102, 102, 102], [192, 192, 192], [0, 176, 240]]
      is(90, 90, YELLOW)
      is(270, 90, YELLOW)
      is(311, 120, GRAY)
      is(180, 191, GRAY)
      is(311, 70, WHITE)
      is(68, 191, WHITE)
      is(335, 120, WHITE)
      // no other table has one
      is(651, 120, WHITE)
      is(960, 160, YELLOW)
      is(1040, 160, GRAY)
      is(860, 220, GRAY)
      is(1115, 160, WHITE)
      is(100, 400, BLUE)
      is(230, 440, PALE)
      is(140, 490, PALE)
      is(230, 370, WHITE)
      is(480, 420, BLUE)
      is(566, 440, PALE)
      is(410, 490, WHITE)
      is(1040, 480, WHITE)
      if (k !== 'thumbnail') expect([k, Math.min(...[-2, -1, 0, 1, 2].map((d) => see(1100 + d, 480)[0])) < 200]).toEqual([k, true])
    }
    expect(await twice(v)).toEqual([])
    expect(v.errors).toEqual([])
  })
})
