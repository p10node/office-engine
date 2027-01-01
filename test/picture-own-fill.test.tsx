/** The fill a picture has itself (Format Picture > Fill): under it in its outline, seen where the picture is clear and where its crop leaves the frame empty */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import { multiply, transformPath } from '../src/core/draw/path'
import type { DrawItem, Matrix, Seg } from '../src/core/draw/types'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Inline, Paragraph } from '../src/core/docx/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { slidePage } from '../src/core/pptx/draw'
import { png } from '../src/core/pptx/shadow'
import type { ShapeOp, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { sheetPicture } from '../src/core/xlsx/drawing-el'
import { ZipArchive } from '../src/core/zip'
import { SlideView } from '../src/react/pptx/Slide'
import { bareDocx, para } from './docx-builder'
import { png as rgb } from './iwork-builder'
import { overBook } from './xlsx-over-builder'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`
/** a logo that is clear on its right half, and a picture with no clear part */
const LOGO = await png(2, 1, Uint8Array.of(0, 0, 0, 0, 255, 0, 0, 0, 0))
const PHOTO = await png(2, 1, Uint8Array.of(0, 0, 0, 0, 255, 0, 0, 0, 255))

const solid = (rgb: string, alpha = 100) => `<a:solidFill><a:srgbClr val="${rgb}"><a:alpha val="${alpha * 1000}"/></a:srgbClr></a:solidFill>`
const frame = (x: number, w: number, h: number, attrs = '') => `<a:xfrm${attrs}><a:off x="${x * 9525}" y="0"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm>`
const pic = (id: number, look: string, { rid = 'rIdLogo', geom = 'rect', attrs = '', ph = '', src = '', x = 0 } = {}) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="p${id}"/><p:cNvPicPr/><p:nvPr>${ph}</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/>${src}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${frame(x, 200, 100, attrs)}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${look}</p:spPr></p:pic>`

/** the sample's first slide with `els` in place of its own; `layout`: shapes of its layout, `rels`: relationships of that */
async function open(els: string, { layout = '', rels = '' } = {}) {
  const z = { ...SAMPLE }
  const edit = (path: string, f: (s: string) => string) => (z[path] = strToU8(f(strFromU8(z[path]))))
  const at = `ppt/slideLayouts/${/slideLayouts\/([^"]+)/.exec(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']))![1]}`
  const held = (shapes: string) => (s: string) => s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + s.slice(s.indexOf('</p:spTree>'))
  edit('ppt/slides/slide1.xml', held(els))
  edit('ppt/slides/_rels/slide1.xml.rels', (s) => s.replace('</Relationships>', `${rel('rIdLogo', 'image', '../media/logo.png')}${rel('rIdPhoto', 'image', '../media/photo.png')}${rel('rIdSolid', 'image', '../media/solid.png')}</Relationships>`))
  if (layout) edit(at, held(layout))
  if (rels) edit(`${at.replace('slideLayouts/', 'slideLayouts/_rels/')}.rels`, (s) => s.replace('</Relationships>', `${rels}</Relationships>`))
  edit('[Content_Types].xml', (s) => (/Extension="png"/.test(s) ? s : s.replace(/<Types[^>]*>/, '$&<Default Extension="png" ContentType="image/png"/>')))
  Object.assign(z, { 'ppt/media/logo.png': LOGO, 'ppt/media/photo.png': PHOTO, 'ppt/media/tile.png': PHOTO, 'ppt/media/solid.png': rgb(2, 1) })
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  return { engine, model, part: async (name: string) => z[name] ?? null }
}
const fills = (m: SlideModel) => m.els.map((e) => (e.t === 'pic' ? (e.fill ?? null) : e.t))

/** what is painted, from the bottom up: a fill by its color, `picture`, and the box it is in, px of the page */
function painted(items: DrawItem[]): [string, number[]][] {
  const out: [string, number[]][] = []
  const add = (what: string, d: Seg[], m: Matrix) => {
    const at = transformPath(d, m).flatMap((s) => (s.k === 'Z' ? [] : [[s.x, s.y]]))
    const [xs, ys] = [0, 1].map((i) => at.map((p) => p[i]))
    out.push([what, [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)].map((v) => Math.round(v) || 0)])
  }
  const walk = (all: DrawItem[], m: Matrix) => {
    for (const it of all) {
      if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
      else if (it.t === 'path' && it.fill) add(it.fill.t === 'color' ? [it.fill.color.r, it.fill.color.g, it.fill.color.b, ...(it.fill.color.a < 1 ? [it.fill.color.a] : [])].join() : it.fill.t, it.d, m)
      else if (it.t === 'image') add('picture', [[0, 0], [1, 0], [1, 1], [0, 1]].map(([u, v], i): Seg => ({ k: i ? 'L' : 'M', x: it.x + u * it.w, y: it.y + v * it.h })), m)
    }
  }
  walk(items, [1, 0, 0, 1, 0, 0])
  return out
}
/** the page a PDF has of a slide, without the page's own white */
const page = async (d: Awaited<ReturnType<typeof open>>) => (await slidePage({ ...d.model, bg: undefined }, { fonts: new FontBook([]), part: d.part })).items
const pdf = async (d: Awaited<ReturnType<typeof open>>) => painted(await page(d)).slice(1)
/** the elements of the slide as the page has them */
const shown = (m: SlideModel) => renderToStaticMarkup(<SlideView model={m} client={{} as DocumentClient} scale={1} live={false} />).split(/(?=<div class="de-el"[^>]*data-top="\d+")/).slice(1)

test('a picture has the fill its file says, and the one it is given: a color, a gradient, a pattern, that of its group', async () => {
  const grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
  const patt = '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="00FF00"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>'
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${frame(0, 200, 100).replace('</a:xfrm>', '<a:chOff x="0" y="0"/><a:chExt cx="1905000" cy="952500"/></a:xfrm>')}${solid('FFFF00')}</p:grpSpPr>${pic(21, '<a:grpFill/>')}</p:grpSp>`
  const d = await open(pic(10, solid('FFFFFF')) + pic(11, grad) + pic(12, patt) + group + pic(13, '<a:noFill/>') + pic(14, ''))
  expect(fills(d.model)).toEqual([
    { t: 'solid', c: '#ffffff' },
    { t: 'grad', grad: { ang: 0, stops: [{ at: 0, c: '#ff0000' }, { at: 1, c: '#0000ff' }] } },
    { t: 'solid', c: '#00ff00', patt: { prst: 'pct50', bg: '#ffffff' } },
    { t: 'solid', c: '#ffff00' },
    null,
    null,
  ])
  // (the toolbar's Fill, which pictures have too)
  const filled = (await d.engine.call('pptx.shapes', [0, [{ op: 'fill', top: 14, color: '#336699' } as ShapeOp]])) as SlideModel
  expect(fills(filled).at(-1)).toEqual({ t: 'solid', c: '#336699' })
  await d.engine.call('pptx.undo', [false])
  expect(fills((await d.engine.call('pptx.slide', [0])) as SlideModel)).toEqual(fills(d.model))
})

test('it is drawn under the picture, in the outline the picture is cut to, turned and flipped with it, on the page and in the PDF', async () => {
  const d = await open(pic(10, solid('FF0000')) + pic(11, solid('00FF00'), { geom: 'ellipse', x: 300 }) + pic(12, solid('0000FF'), { attrs: ' rot="5400000" flipH="1"', x: 600 }))
  const [plain, oval, turned] = [[0, 0, 200, 100], [300, 0, 500, 100], [650, -50, 750, 150]]
  expect(await pdf(d)).toEqual([['255,0,0', plain], ['picture', plain], ['0,255,0', oval], ['picture', oval], ['0,0,255', turned], ['picture', turned]])
  const els = shown(d.model)
  expect(els[0]).toContain('background:#ff0000')
  // (the ellipse, and over it the box that cuts the picture to the same one)
  expect(els[1]).toMatch(/fill="#00ff00".*clip-path:path\(evenodd/)
})

test('it shows where a crop leaves the frame empty, and through a faded picture', async () => {
  const faded = pic(11, solid('00FF00'), { rid: 'rIdPhoto', x: 300 }).replace('<a:blip r:embed="rIdPhoto"/>', '<a:blip r:embed="rIdPhoto"><a:alphaModFix amt="40000"/></a:blip>')
  const d = await open(pic(10, solid('FF0000'), { rid: 'rIdPhoto', src: '<a:srcRect l="-50000" r="-50000"/>' }) + faded)
  expect(await pdf(d)).toEqual([['255,0,0', [0, 0, 200, 100]], ['picture', [50, 0, 150, 100]], ['0,255,0', [300, 0, 500, 100]], ['picture', [300, 0, 500, 100]]])
  // (the picture alone is faint)
  const faint: string[] = []
  const walk = (items: DrawItem[]) => items.forEach((i) => i.t === 'group' && (i.opacity !== undefined && faint.push(...painted([i]).map(([what]) => what)), walk(i.items)))
  walk(await page(d))
  expect(faint).toEqual(['picture'])
})

test('it is not drawn under a picture that hides all of it: a line of it would show along the edges', async () => {
  const d = await open(pic(10, solid('FF0000'), { rid: 'rIdSolid' }) + pic(11, solid('00FF00'), { rid: 'rIdSolid', x: 300, src: '<a:srcRect l="-50000" r="-50000"/>' }) + pic(12, solid('0000FF'), { rid: 'rIdSolid', x: 600 }).replace('<a:blip r:embed="rIdSolid"/>', '<a:blip r:embed="rIdSolid"><a:alphaModFix amt="40000"/></a:blip>'))
  expect((await pdf(d)).map(([what]) => what)).toEqual(['picture', '0,255,0', 'picture', '0,0,255', 'picture'])
})

test('the shadow is that of the filled frame; where the fill lets some through, the picture casts its own too', async () => {
  const shadow = '<a:effectLst><a:outerShdw dist="95250" dir="0"><a:srgbClr val="123456"/></a:outerShdw></a:effectLst>'
  const d = await open(pic(10, solid('FFFFFF') + shadow) + pic(11, solid('FFFFFF', 50) + shadow, { x: 300 }) + pic(12, shadow, { x: 600 }))
  // (what is moved by the shadow's 10 px)
  expect((await pdf(d)).filter(([, [x]]) => x % 100 === 10)).toEqual([['18,52,86', [10, 0, 210, 100]], ['18,52,86,0.5', [310, 0, 510, 100]], ['picture', [310, 0, 510, 100]], ['picture', [610, 0, 810, 100]]])
  // on the page the shadow is a filter of all that is drawn in the element: of the fill too
  expect(shown(d.model)[0]).toMatch(/^<div class="de-el"[^>]*filter:drop-shadow[^>]*>.*background:#ffffff/)
})

test('a picture in a placeholder has the fill of that; a picture it is filled with is the one its own part names', async () => {
  const holder = (idx: number, look: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${idx}" name="h"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="pic" idx="${idx}"/></p:nvPr></p:nvSpPr><p:spPr>${frame(0, 200, 100)}${look}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`
  const ph = (idx: number) => `<p:ph type="pic" idx="${idx}"/>`
  const empty = `<p:sp><p:nvSpPr><p:cNvPr id="13" name="s"/><p:cNvSpPr/><p:nvPr>${ph(42)}</p:nvPr></p:nvSpPr><p:spPr/></p:sp>`
  const d = await open(pic(10, '', { ph: ph(41) }) + pic(11, '', { ph: ph(42) }) + pic(12, '<a:noFill/>', { ph: ph(41) }) + empty, {
    layout: holder(41, solid('EEEEEE')) + holder(42, '<a:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'),
    // (the slide calls another picture by the same name)
    rels: rel('rIdLogo', 'image', '../media/tile.png'),
  })
  const tile = { t: 'img', target: 'ppt/media/tile.png', tile: false }
  expect(fills(d.model).slice(0, 3)).toEqual([{ t: 'solid', c: '#eeeeee' }, tile, null] as never)
  expect(d.model.els[3]).toMatchObject({ t: 'shape', fill: tile })
})

test('the picture of an embedded object has its fill, its outline and its crop', async () => {
  const look = `${solid('FFFF00')}<a:ln w="9525">${solid('FF0000')}</a:ln>`
  const d = await open(
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="o"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="952500" y="0"/><a:ext cx="1905000" cy="952500"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Equation" r:id="rIdO" progId="Equation.3"><p:embed/>${pic(0, look, { src: '<a:srcRect l="50000"/>' })}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`,
  )
  // (where its frame is, whatever its picture says)
  expect(d.model.els).toMatchObject([{ t: 'pic', box: { x: 100, y: 0, w: 200, h: 100 }, target: 'ppt/media/logo.png', fill: { t: 'solid', c: '#ffff00' }, stroke: { c: '#ff0000', w: 1 }, crop: [0.5, 0, 0, 0] }])
  expect(d.model.frames).toEqual([30])
  expect((await pdf(d)).map(([what]) => what)).toEqual(['255,255,0', 'picture'])
})

test('pictures of documents and sheets have it too', async () => {
  const YELLOW = { t: 'solid' as const, c: '#ffff00' }
  const inline = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr>${frame(0, 200, 100)}<a:prstGeom prst="rect"/>${solid('FFFF00')}</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const blob = await bareDocx(inline + para('after'), { files: { 'word/media/p.png': LOGO }, rels: rel('rIdP', 'image', 'media/p.png'), types: '<Default Extension="png" ContentType="image/png"/>' })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const run = (input.blocks[0] as Paragraph).runs!.find((r) => r.t === 'img') as Extract<Inline, { t: 'img' }>
  expect(run.look).toEqual({ fill: YELLOW })
  const [first] = await docxPages(input, { fonts: new FontBook([]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
  const [under, over] = painted(first.items).filter(([what]) => what === 'picture' || what === '255,255,0')
  expect([under[0], over[0]]).toEqual(['255,255,0', 'picture'])
  expect(under[1]).toEqual(over[1])

  const engine = new Engine(() => undefined)
  await engine.open(await overBook({ ground: solid('FFFF00') }), { name: 'a.xlsx' })
  const drawn = ((await engine.call('xlsx.drawings', [0])) as SheetDrawing[]).filter((d) => d.kind === 'picture')
  expect(drawn.map((d) => d.look)).toEqual([undefined, { fill: YELLOW }])
  expect(sheetPicture(drawn[1], 40, 20)).toMatchObject({ t: 'pic', fill: YELLOW })
})
