/** The directions of text (#1657) and text that does not turn with its shape (#1658): one reading of the file for the screen and the PDF */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import { IDENTITY, multiply } from '../src/core/draw/path'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { uprightBox } from '../src/core/pptx/direction'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => Math.round(px * 9525)
const paras = (texts: string[], ppr = '') => texts.map((t) => `<a:p><a:pPr ${ppr}/><a:r><a:rPr lang="en-US" sz="2700"><a:latin typeface="Arial"/></a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('')
interface Opt {
  w?: number
  h?: number
  geom?: string
  /** attributes of the frame, of the body */
  xfrm?: string
  body?: string
  fit?: string
  ppr?: string
}
/** a shape at (100, 100), 200 × 400, text of 36 px, insets 10, 20, 30, 40 */
const shape = (texts: string[], o: Opt = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="10" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm ${o.xfrm ?? ''}><a:off x="${e(100)}" y="${e(100)}"/><a:ext cx="${e(o.w ?? 200)}" cy="${e(o.h ?? 400)}"/></a:xfrm><a:prstGeom prst="${o.geom ?? 'rect'}"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="${e(10)}" tIns="${e(20)}" rIns="${e(30)}" bIns="${e(40)}" ${o.body ?? ''}>${o.fit ?? ''}</a:bodyPr><a:lstStyle/>${paras(texts, o.ppr)}</p:txBody></p:sp>`
const table = (texts: string[], vert: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e(100)}" y="${e(100)}"/><a:ext cx="${e(200)}" cy="${e(400)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(200)}"/></a:tblGrid><a:tr h="${e(400)}"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paras(texts)}</a:txBody><a:tcPr vert="${vert}" marL="${e(10)}" marT="${e(20)}" marR="${e(30)}" marB="${e(40)}"/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function open(xml: string) {
  const z = { ...SAMPLE }
  const s = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + xml + s.slice(s.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  return { engine, model: (await engine.call('pptx.slide', [0])) as SlideModel }
}
const slide = async (xml: string) => (await open(xml)).model

interface Set {
  text: string
  /** where its pen starts on the slide, and the angle it is drawn at */
  x: number
  y: number
  turn: number
}
/** the texts of the page as they stand on it */
async function pdf(xml: string): Promise<Set[]> {
  const page = await slidePage(await slide(xml), { fonts: new FontBook([]), part: async () => null, onWarning: () => undefined })
  const out: Set[] = []
  const walk = (items: DrawItem[], m: Matrix) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
      else if (it.t === 'text') out.push({ text: it.text, x: m[0] * it.x + m[2] * it.y + m[4], y: m[1] * it.x + m[3] * it.y + m[5], turn: Math.round((Math.atan2(m[1], m[0]) * 180) / Math.PI) })
    }
  }
  walk(page.items, IDENTITY)
  return out
}
/** the CSS of the text box */
async function css(xml: string): Promise<Record<string, string | undefined>> {
  const html = renderToStaticMarkup(<SlideView model={await slide(xml)} client={{} as DocumentClient} scale={1} live={false} />)
  const style = /<div class="de-txt[^"]*" style="([^"]*)"/.exec(html)![1]
  return Object.fromEntries(style.split(';').map((d) => d.split(/:(.*)/) as [string, string]))
}

describe('directions of text (#1657)', () => {
  // each with what the screen is told, and in the PDF: the angle of Latin letters and of ideographs, and which side the lines start at
  const kinds = [
    ['vert', 'vertical-rl', 'sideways', 90, 90, 'right'],
    ['vert270', 'sideways-lr', 'sideways', -90, -90, 'left'],
    ['eaVert', 'vertical-rl', 'mixed', 90, 0, 'right'],
    ['mongolianVert', 'vertical-lr', 'mixed', 90, 0, 'left'],
    ['wordArtVert', 'vertical-lr', 'upright', 0, 0, 'left'],
    ['wordArtVertRtl', 'vertical-rl', 'upright', 0, 0, 'right'],
  ] as const

  for (const [vert, mode, letters, latin, cjk, side] of kinds)
    test(`${vert}: the screen and the PDF`, async () => {
      for (const put of [(t: string[]) => shape(t, { body: `vert="${vert}"` }), (t: string[]) => table(t, vert)]) {
        expect(await css(put(['ab']))).toMatchObject({ 'writing-mode': mode, 'text-orientation': letters, padding: '20px 30px 40px 10px' })
        const at = await pdf(put(['ab', '売上']))
        const [a, u] = [at.find((t) => t.text.startsWith('a'))!, at.find((t) => t.text.startsWith('売'))!]
        expect([a.turn, u.turn]).toEqual([latin, cjk])
        // (lines of 43.2 px: the first at the side the direction starts at, inside that side's inset)
        if (side === 'right') expect(a.x > u.x && a.x < 270 && a.x > 270 - 43.2).toBe(true)
        else expect(a.x < u.x && a.x > 110 && a.x < 110 + 43.2).toBe(true)
        // along the line: from the top inset down, and with 270° from the bottom one up
        if (vert === 'vert270') expect(a.y).toBeCloseTo(460, 1)
        else if (latin) expect(a.y).toBeCloseTo(120, 1)
      }
    })

  test('stacked letters stand below one another as in PowerPoint, 1.3 of their size apart, in the middle of their line', async () => {
    const at = await pdf(shape(['Sil'], { body: 'vert="wordArtVert"' }))
    expect(at.map((t) => t.text)).toEqual(['S', 'i', 'l'])
    expect(at.map((t) => t.y - at[0].y)).toEqual([0, expect.closeTo(36 * 1.3, 1), expect.closeTo(2 * 36 * 1.3, 1)])
    // (the baseline of the first: its font's ascent under the inset, and what is left above it)
    expect(at[0].y).toBeCloseTo(120 + 36 * (0.905 + 0.183), 1)
    // (Helvetica's widths: S 667, i and l 222)
    const middles = [at[0].x + 0.667 * 18, at[1].x + 0.222 * 18, at[2].x + 0.222 * 18]
    for (const m of middles) expect(m).toBeCloseTo(110 + 21.6, 1)
    // the screen: the same gap between them
    const html = renderToStaticMarkup(<SlideView model={await slide(shape(['Sil'], { body: 'vert="wordArtVert"' }))} client={{} as DocumentClient} scale={1} live={false} />)
    expect(html).toContain('letter-spacing:calc(0pt + 0.183em)')
    expect(html).toMatch(/inset-inline-start:6\.59px/)
  })

  test('a gradient goes over all of the stacked letters of a run', async () => {
    const xml = shape(['Sil'], { body: 'vert="wordArtVert"' }).replace('<a:latin', '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:latin')
    const page = await slidePage(await slide(xml), { fonts: new FontBook([]), part: async () => null, onWarning: () => undefined })
    const ends: number[][] = []
    const walk = (items: DrawItem[], m: Matrix) => {
      for (const it of items) {
        if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
        else if (it.t === 'text' && it.paint?.t === 'linear') ends.push([it.paint.y0, it.paint.y1].map((y) => Math.round((m[3] * y + m[5]) * 10) / 10))
      }
    }
    walk(page.items, IDENTITY)
    // from above the first (the inset) to under the last, one for the three of them
    expect(ends).toHaveLength(3)
    for (const [from, to] of ends) expect([from, to]).toEqual([expect.closeTo(120, 1), expect.closeTo(120 + 3 * 36 * 1.3, 0)])
  })

  test('anchored at the middle and the other side, and in columns', async () => {
    const x = async (anchor: string, vert: string) => (await pdf(shape(['ab'], { body: `vert="${vert}" anchor="${anchor}"` })))[0].x
    for (const vert of ['wordArtVert', 'mongolianVert', 'vert', 'vert270']) {
      const [t, ctr, b] = [await x('t', vert), await x('ctr', vert), await x('b', vert)]
      expect(ctr).toBeCloseTo((t + b) / 2, 1)
      expect(b > t).toBe(vert !== 'vert')
    }
    // two columns of the height left, one below the other; in each the lines from the left
    const at = await pdf(shape(['a', 'b', 'c', 'd', 'e'], { body: 'vert="mongolianVert" numCol="2"', w: 180 }))
    const of = (t: string) => at.find((x) => x.text === t)!
    expect(of('a').x).toBeLessThan(of('b').x)
    expect(of('d').y).toBeGreaterThan(of('a').y + 100)
    expect(of('d').x).toBeCloseTo(of('a').x, 1)
    expect(of('e').x).toBeGreaterThan(of('d').x)
  })

  test('East Asian text: brackets and dashes lie, a full stop is at the upper right of its place', async () => {
    const at = await pdf(shape(['「。ー'], { body: 'vert="eaVert"' }))
    expect(at.map((t) => t.turn)).toEqual([90, 0, 90])
    const word = await pdf(shape(['売'], { body: 'vert="eaVert"' }))
    expect(at[1].x).toBeGreaterThan(word[0].x)
  })

  test('a direction nobody knows is none', async () => {
    const m = await slide(shape(['abc'], { body: 'vert="sideways"' }))
    expect((m.els[0] as Extract<SlideEl, { t: 'shape' }>).text!.vert).toBeUndefined()
    expect((await css(shape(['abc'], { body: 'vert="sideways"' })))['writing-mode']).toBeUndefined()
    expect((await pdf(shape(['abc'], { body: 'vert="sideways"' })))[0].turn).toBe(0)
  })
})

describe('text that does not turn with its shape (#1658)', () => {
  const deg = (n: number) => `rot="${n * 60000}"`
  test('it is upright in the PDF at every angle, about the middle of the shape', async () => {
    for (const rot of [0, 30, 45, 90, 180, 270, 300]) {
      const o = { xfrm: deg(rot), body: 'anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0"', ppr: 'algn="ctr"' }
      const flat = (o: Opt) => shape(['ab'], o).replace(/lIns="\d+" tIns="\d+" rIns="\d+" bIns="\d+" /, '')
      const [on] = await pdf(flat({ ...o, body: `${o.body} upright="1"` }))
      const [still] = await pdf(flat({ ...o, xfrm: '' }))
      expect(on.turn).toBe(0)
      expect([on.x, on.y]).toEqual([expect.closeTo(still.x, 1), expect.closeTo(still.y, 1)])
      expect((await pdf(flat(o)))[0].turn).toBe(rot > 180 ? rot - 360 : rot)
    }
  })

  test('the screen turns it back by the shape\'s angle; a flipped shape does not turn it; its own angle stays', async () => {
    expect(await css(shape(['ab'], { xfrm: deg(30), body: 'upright="1"' }))).toMatchObject({ transform: 'rotate(-30deg)', left: '0', top: '0', width: '200px', height: '400px' })
    expect((await css(shape(['ab'], { xfrm: `${deg(180)} flipV="1"`, body: 'upright="true"' }))).transform).toBe('rotate(-180deg)')
    expect((await css(shape(['ab'], { xfrm: 'flipV="1"', body: 'upright="1"' }))).transform).toBeUndefined()
    expect((await css(shape(['ab'], { xfrm: deg(90), body: `upright="1" ${deg(10)}` }))).transform).toBe('rotate(-80deg)')
    expect((await css(shape(['ab'], { xfrm: deg(90), body: 'upright="0"' }))).transform).toBeUndefined()
    expect((await pdf(shape(['ab'], { xfrm: 'flipV="1"', body: 'upright="1"' })))[0].turn).toBe(0)
  })

  test('its box: as wide as the shape is high where that lies on its side, about the text rectangle that goes round with the shape', () => {
    const box = { w: 200, h: 100 }
    expect(uprightBox(box, undefined)).toEqual({ x: 0, y: 0, w: 200, h: 100 })
    for (const rot of [45, 90, 134, 225, 270, -90]) expect(uprightBox({ ...box, rot }, undefined)).toEqual({ x: 50, y: -50, w: 100, h: 200 })
    for (const rot of [44, 135, 180, 224, 315]) expect(uprightBox({ ...box, rot }, undefined)).toEqual({ x: 0, y: 0, w: 200, h: 100 })
    // a rectangle that ends 40 px before the right side; flipped, 40 px after the left one
    expect(uprightBox({ ...box, rot: 180 }, [0, 0, 40, 0])).toEqual({ x: 0, y: 0, w: 160, h: 100 })
    expect(uprightBox({ ...box, flipV: true }, [0, 0, 40, 0])).toEqual({ x: 40, y: 0, w: 160, h: 100 })
  })

  test('an arrow turned to the left: the text is in the part its text rectangle has on the slide', async () => {
    const o = { geom: 'homePlate', w: 400, h: 100, body: 'anchor="ctr" upright="1"', ppr: 'algn="l"' }
    const [right] = await pdf(shape(['ab'], o))
    const [left] = await pdf(shape(['ab'], { ...o, xfrm: deg(180) }))
    expect([right.turn, left.turn]).toEqual([0, 0])
    // (the point takes 25 px of the text's 400: it is at the left now)
    expect(left.x - right.x).toBeCloseTo(25, 0)
  })

  test('a shape that grows to such a text: on its head the other side stays, on its side it keeps its size', async () => {
    const grow = async (rot: number) => {
      const { engine } = await open(shape(['ab'], { h: 100, xfrm: deg(rot), body: 'upright="1"', fit: '<a:spAutoFit/>' }))
      const m = (await engine.call('pptx.setText', [0, 10, [{ k: 0, runs: [{ text: 'abc' }] }], undefined, true, { h: 160 }])) as SlideModel
      return m.els.find((x) => x.top === 10)!.box
    }
    expect(await grow(0)).toMatchObject({ y: 100, h: 160 })
    // (the text's top is the slide's top at 180° too: that side stays, the box grows down)
    expect(await grow(180)).toMatchObject({ y: 100, h: 160 })
    expect(await grow(90)).toMatchObject({ y: 100, h: 100 })
  })
})
