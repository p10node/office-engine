/** A turned or mirrored picture of a document is drawn so, and takes the room of its turned frame (#212). */
import { expect, test } from 'bun:test'
import { multiply } from '../src/core/draw/path'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { pictureElement, turnedSize } from '../src/core/docx/shapes'
import type { Inline, Paragraph } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { png } from '../src/core/pptx/shadow'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from './docx-builder'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const EMU = 12700
/** an inline picture of 200 × 100 pt */
const picture = (xfrm: string) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr><a:xfrm ${xfrm}><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
const vml = (style: string) =>
  `<w:p><w:r><w:pict><v:shape style="width:200pt;height:100pt;${style}"><v:imagedata r:id="rIdP"/></v:shape></w:pict></w:r></w:p>`

async function read(body: string, settings?: string) {
  const image = await png(4, 2, new Uint8Array(4 * 2 * 4).fill(200))
  const blob = await bareDocx(body + para('after'), { ...(settings ? { settings } : {}), files: { 'word/media/p.png': image }, rels: `<Relationship Id="rIdP" Type="${R}/image" Target="media/p.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  const run = (input.blocks[0] as Paragraph).runs?.find((r) => r.t === 'img') as Extract<Inline, { t: 'img' }>
  /** where the PDF draws the picture (its corners' box, px) and the line under it */
  const drawn = async () => {
    const pages = await docxPages(input, { fonts: new FontBook([]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
    let box: number[] = []
    let foot = 0
    let text = 0
    let turned: Matrix | undefined
    const walk = (items: DrawItem[], m: Matrix) => {
      for (const it of items) {
        if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
        else if (it.t === 'text') text = it.y
        else if (it.t === 'image') {
          const at = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([u, v]) => [it.x + u * it.w, it.y + v * it.h])
          const on = at.map(([x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]])
          const xs = on.map((p) => p[0])
          const ys = on.map((p) => p[1])
          box = [Math.min(...xs), Math.min(...ys), Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys)].map(Math.round)
          foot = Math.max(...ys)
          turned = m
        }
      }
    }
    for (const page of pages) walk(page.items, [1, 0, 0, 1, 0, 0])
    return { box, foot, text, m: turned! }
  }
  return { run, drawn }
}

const [W, H] = [Math.round((200 * 4) / 3), Math.round((100 * 4) / 3)]

test('a quarter turn: the picture on its side, the line as high as it is now', async () => {
  const plain = await (await read(picture(''))).drawn()
  const d = await read(picture('rot="5400000"'))
  expect(d.run.look).toEqual({ rot: 90 })
  expect(d.run).toMatchObject({ w: 200, h: 100 })
  const got = await d.drawn()
  expect(got.box.slice(2)).toEqual([H, W])
  // (where the flat one begins, not over the text above or under it)
  expect(got.box.slice(0, 2)).toEqual(plain.box.slice(0, 2))
  expect(got.text - plain.text).toBeCloseTo((100 * 4) / 3, 1)
})

test('mirrored, and turned by any angle', async () => {
  const mirrored = await read(picture('flipH="1"'))
  expect((await mirrored.drawn()).m[0]).toBeLessThan(0)
  const slant = await read(picture('rot="2700000"'))
  const side = Math.round(((200 + 100) * Math.SQRT1_2 * 4) / 3)
  expect((await slant.drawn()).box.slice(2)).toEqual([side, side])
  expect(turnedSize(200, 100, 180)).toEqual({ w: 200, h: 100 })
  expect(pictureElement({ t: 'img', target: 'p', w: 75, h: 150, look: { rot: 90 } })!.box).toMatchObject({ x: 50, y: -50, w: 100, h: 200, rot: 90 })
})

test('VML: the rotation and the flip of the shape’s style', async () => {
  const d = await read(vml('rotation:90;flip:x'))
  expect(d.run.look).toEqual({ flipH: true, rot: 90 })
  expect((await d.drawn()).box.slice(2)).toEqual([H, W])
  expect((await read(vml('rotation:5898240fd'))).run.look).toEqual({ rot: 90 })
  expect((await read(vml(''))).run.look).toBeUndefined()
})

test('in a line of an exact height, a turned picture stands as one of its turned size does: the line keeps its height', async () => {
  const exact = (xml: string) => xml.replace('<w:p>', '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr>')
  const plain = await (await read(exact(picture('')))).drawn()
  const turned = await (await read(exact(picture('rot="5400000"')))).drawn()
  expect(turned.text).toBe(plain.text)
  expect(turned.box.slice(2)).toEqual([H, W])
  // (its foot where the flat one has its foot: not of `box`, whose top and height are rounded each by itself)
  expect(turned.foot).toBeCloseTo(plain.foot, 2)
})

test('floating, with facing pages: placed inside or outside by its turned frame, by an offset it keeps its centre', async () => {
  const float = (rot: string, across: string) =>
    picture(rot)
      .replace('<wp:inline>', `<wp:anchor behindDoc="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:positionH relativeFrom="margin">${across}</wp:positionH><wp:positionV relativeFrom="margin"><wp:posOffset>${300 * EMU}</wp:posOffset></wp:positionV>`)
      .replace('</wp:inline>', '</wp:anchor>')
      .replace('<wp:docPr', '<wp:wrapNone/><wp:docPr')
  const secondPage = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
  const at = async (rot: string, across: string) => {
    const d = await read(secondPage + float(rot, across), '<w:mirrorMargins/>')
    return (await d.drawn()).box
  }
  const [flat, turned] = [await at('', '<wp:align>inside</wp:align>'), await at('rot="5400000"', '<wp:align>inside</wp:align>')]
  // (the inside of the second page is on its right: both end there)
  expect(turned[0] + turned[2]).toBe(flat[0] + flat[2])
  expect(turned.slice(2)).toEqual([H, W])
  const offset = `<wp:posOffset>${100 * EMU}</wp:posOffset>`
  const [a, b] = [await at('', offset), await at('rot="5400000"', offset)]
  expect([b[0] + b[2] / 2, b[1] + b[3] / 2].map(Math.round)).toEqual([a[0] + a[2] / 2, a[1] + a[3] / 2].map(Math.round))
})
