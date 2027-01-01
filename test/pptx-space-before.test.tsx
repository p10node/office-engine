/** The space before the first paragraph of a text box or a table cell and after the last one is left out, on the slide and in the PDF (#1353, #1648), unless the box says it counts (#1782) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => Math.round(px * 9525)
/** paragraphs of 15 pt (lines of 24 px), each with its space before (points, or a share of its line) */
const paras = (...ps: [text: string, before: number | string, after?: number][]) =>
  ps.map(([text, before, after]) => `<a:p><a:pPr><a:spcBef>${typeof before === 'string' ? `<a:spcPct val="${before}"/>` : `<a:spcPts val="${before * 100}"/>`}</a:spcBef>${after ? `<a:spcAft><a:spcPts val="${after * 100}"/></a:spcAft>` : ''}</a:pPr>${text && `<a:r><a:rPr lang="en-US" sz="1500"/><a:t>${text}</a:t></a:r>`}<a:endParaRPr lang="en-US" sz="1500"/></a:p>`).join('')
const shape = (id: number, body: string, text: string, fit = '', h = 200) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(200)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"${body}>${fit}</a:bodyPr><a:lstStyle/>${text}</p:txBody></p:sp>`
const table = (text: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${e(200)}" cy="${e(100)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(200)}"/></a:tblGrid><a:tr h="${e(100)}"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${text}</a:txBody><a:tcPr marT="0" marB="0"/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

/** a slide with this alone on it: the space above each paragraph on the screen, and where its first letter is in the PDF */
async function open(xml: string) {
  const z = { ...SAMPLE }
  const s = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + xml + s.slice(s.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const html = renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} />)
  const screen = [...html.matchAll(/<div style="([^"]*line-height[^"]*)"/g)].map((m) => parseFloat(/(?:margin|padding)-block-start:([\d.]+)px/.exec(m[1])?.[1] ?? '0'))
  const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const pdf: Record<string, number> = {}
  // (the lowest point of the shape; the background of the slide is 720 high)
  let high = 0
  const walk = (items: DrawItem[], dy = 0) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, dy + (it.transform?.[5] ?? 0))
      else if (it.t === 'text') pdf[it.text] = Math.round((dy + it.y) * 10) / 10
      else if (it.t === 'path') high = Math.max(high, ...it.d.map((p) => ('y' in p && p.y < 720 ? p.y : 0)))
    }
  }
  walk(page.items)
  return { screen, pdf, high }
}

for (const [name, put] of [['a text box', (t: string) => shape(10, '', t)], ['a table cell', table]] as const)
  test(`${name}: the first line is at the top, the space between paragraphs stays`, async () => {
    const plain = await open(put(paras(['one', 0], ['two', 0])))
    const spaced = await open(put(paras(['one', 30], ['two', 30])))
    expect(spaced.screen).toEqual([0, 40])
    expect(spaced.pdf.one).toBe(plain.pdf.one)
    expect(spaced.pdf.two - plain.pdf.two).toBeCloseTo(40)
    // (a share of the line height is a space, too)
    const share = await open(put(paras(['one', '100000'], ['two', '100000'])))
    expect(share.screen).toEqual([0, 24])
    expect([share.pdf.one, share.pdf.two]).toEqual([plain.pdf.one, plain.pdf.two + 24])
  })

test('the first paragraph is the first one also when it is empty', async () => {
  const x = await open(shape(10, '', paras(['', 30], ['two', 30])))
  const plain = await open(shape(10, '', paras(['', 0], ['two', 0])))
  expect(x.screen).toEqual([0, 40])
  expect(x.pdf.two - plain.pdf.two).toBeCloseTo(40)
})

test('text at the middle or the bottom of a box goes by its height without that space', async () => {
  const plain = async (anchor: string) => (await open(shape(10, ` anchor="${anchor}"`, paras(['one', 0])))).pdf.one
  for (const anchor of ['ctr', 'b']) expect((await open(shape(10, ` anchor="${anchor}"`, paras(['one', 30])))).pdf.one).toBe(await plain(anchor))
})

test('columns: the first one begins at the top', async () => {
  const x = await open(shape(10, ' numCol="2"', paras(['one', 30], ['two', 30])))
  const plain = await open(shape(10, ' numCol="2"', paras(['one', 0], ['two', 0])))
  expect(x.pdf.one).toBe(plain.pdf.one)
  expect(x.pdf.two - plain.pdf.two).toBeCloseTo(40)
})

test('a shape as high as its text in the PDF, and text that shrinks to fit, are reckoned without it', async () => {
  expect((await open(shape(10, '', paras(['one', 30], ['two', 0]), '<a:spAutoFit/>', 20))).high).toBeCloseTo(48)
  // (two lines of 24 px fit in 50 px: they are not made smaller)
  const fits = await open(shape(10, '', paras(['one', 30], ['two', 0]), '<a:normAutofit/>', 50))
  const plain = await open(shape(10, '', paras(['one', 0], ['two', 0]), '<a:normAutofit/>', 50))
  expect(fits.pdf).toEqual(plain.pdf)
})

const ALL = ' spcFirstLastPara="1"'

test('the space after the last paragraph is left out: at the bottom, in the middle, in a box as high as its text', async () => {
  for (const anchor of ['ctr', 'b']) {
    const at = async (after: number) => (await open(shape(10, ` anchor="${anchor}"`, paras(['one', 0, 0], ['two', 0, after])))).pdf
    expect(await at(30)).toEqual(await at(0))
  }
  // (between two it stays, before an empty last one too)
  const x = await open(shape(10, '', paras(['one', 0, 30], ['two', 0, 30], ['', 0, 30])))
  const plain = await open(shape(10, '', paras(['one', 0], ['two', 0], ['', 0])))
  expect(x.pdf.two - plain.pdf.two).toBeCloseTo(40)
  expect((await open(shape(10, '', paras(['one', 0, 30], ['', 0, 30]), '<a:spAutoFit/>', 20))).high).toBeCloseTo(88)
  // (one line of 24 px has room in 30 px: it is not made smaller)
  expect((await open(shape(10, '', paras(['one', 0, 30]), '<a:normAutofit/>', 30))).pdf).toEqual((await open(shape(10, '', paras(['one', 0]), '<a:normAutofit/>', 30))).pdf)
})

test('spcFirstLastPara: both spaces count, whoever says it; not in a cell', async () => {
  const text = paras(['one', 30, 15], ['two', 30, 15])
  const [on, off, plain] = [await open(shape(10, ALL, text)), await open(shape(10, ' spcFirstLastPara="0"', text)), await open(shape(10, '', text))]
  expect(on.screen).toEqual([40, 40])
  expect(off).toEqual(plain)
  expect(on.pdf.one - off.pdf.one).toBeCloseTo(40)
  expect(on.pdf.two - off.pdf.two).toBeCloseTo(40)
  // at the bottom: the space after it is below, in the middle: half of both
  const at = async (body: string) => (await open(shape(10, body, text))).pdf.two
  expect((await at(` anchor="b"${ALL}`)) - (await at(' anchor="b"'))).toBeCloseTo(-20)
  expect((await at(` anchor="ctr"${ALL}`)) - (await at(' anchor="ctr"'))).toBeCloseTo(10)
  expect((await open(shape(10, ALL, text, '<a:spAutoFit/>', 20))).high).toBeCloseTo(40 + 24 + 20 + 40 + 24 + 20)
  // columns: above the first one alone
  const [cols, no] = [await open(shape(10, ` numCol="2"${ALL}`, text, '', 100)), await open(shape(10, ' numCol="2"', text, '', 100))]
  expect(cols.pdf.one - no.pdf.one).toBeCloseTo(40)
  expect(await open(table(text).replace('<a:bodyPr/>', `<a:bodyPr${ALL}/>`))).toEqual(await open(table(text)))
})
