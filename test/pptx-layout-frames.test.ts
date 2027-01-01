/** The frame of a picture, a table or a chart in a placeholder, when the slide gets another layout (#1643) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { LayoutInfo, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'

const sample = readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

const xfrm = (n: string, [x, y, w, h]: number[], turn = '') => `<${n}${turn}><a:off x="${x * 9525}" y="${y * 9525}"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></${n}>`
const pic = (at?: number[], o: { ph?: string; turn?: string; crop?: string; id?: number } = {}) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${o.id ?? 50}" name="P"/><p:cNvPicPr/><p:nvPr><p:ph ${o.ph ?? 'idx="1"'}/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId99"/>${o.crop ?? ''}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${at ? xfrm('a:xfrm', at, o.turn) : ''}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
const frame = (at: number[], uri: string, held: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="50" name="F"/><p:cNvGraphicFramePr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvGraphicFramePr>${xfrm('p:xfrm', at)}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/${uri}">${held}</a:graphicData></a:graphic></p:graphicFrame>`
const table = (at: number[]) => frame(at, 'table', `<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="6000000"/><a:gridCol w="3000000"/></a:tblGrid>${'<a:tr h="400000"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>'.repeat(2)}</a:tbl>`)
const chart = (at: number[]) => frame(at, 'chart', '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId98"/>')

/** the slide of the sample, with the layout *Title and Content* and `shapes`; `same`: *Two Content* has its first place where that has it, `size`: its first place is that large, EMU */
async function open(shapes: string, same = false, size?: string) {
  const z = unzipSync(new Uint8Array(sample))
  const f = 'ppt/slides/slide1.xml'
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  const s = strFromU8(z[f])
  z[f] = strToU8(`${s.slice(0, s.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${shapes}${s.slice(s.indexOf('</p:spTree>'))}`)
  z[rels] = strToU8(strFromU8(z[rels]).replace(/slideLayout\d+\.xml/, 'slideLayout2.xml').replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/one.png"/></Relationships>'))
  const two = 'ppt/slideLayouts/slideLayout4.xml'
  if (same) z[two] = strToU8(strFromU8(z[two]).replace(/<a:xfrm>\s*<a:off x="457200".*?<\/a:xfrm>/s, ''))
  if (size) z[two] = strToU8(strFromU8(z[two]).replace(/(<a:off x="457200"[^>]*>\s*)<a:ext [^>]*>/, `$1<a:ext ${size}/>`))
  z['ppt/media/one.png'] = new Uint8Array(Buffer.from(PNG, 'base64'))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z)]), { name: 'a.pptx' })
  const { layouts } = (await engine.call('pptx.layouts', [0])) as { layouts: LayoutInfo[] }
  const box = (m: SlideModel, id = 50) => {
    const b = m.els.find((e) => e.top === id)!.box
    return [b.x, b.y, b.w, b.h].map((v) => Math.round(v * 10) / 10)
  }
  return {
    engine,
    box,
    model: async () => (await engine.call('pptx.slide', [0])) as SlideModel,
    layout: async (type: string) => (await engine.call('pptx.shapes', [0, [{ op: 'layout', layout: layouts.find((l) => l.type === type)!.path }]])) as SlideModel,
    xml: async () => strFromU8(unzipSync(new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer()))[f]),
  }
}

/** the places of the layouts of the sample, px */
const LEFT = [48, 168, 424, 475.17]
const RIGHT = [488, 168, 424, 475.17]
const WHOLE = [48, 168, 864, 475.17]
const middle = ([x, y, w, h]: number[], pw: number, ph: number) => [x + (w - pw) / 2, y + (h - ph) / 2, pw, ph].map((v) => Math.round(v * 10) / 10)
const near = (a: number[], b: number[]) => a.forEach((v, i) => expect(Math.abs(v - b[i])).toBeLessThan(0.2))

describe('a picture in a placeholder (#1643)', () => {
  test('is fitted into the place of the new layout, its proportions kept, and back; one Undo', async () => {
    const d = await open(pic([270, 200, 740, 416.25]))
    const was = await d.xml()
    near(d.box(await d.layout('twoObj')), middle(LEFT, 424, 238.5))
    // (and here it is as high as the place)
    near(d.box(await d.layout('obj')), middle(WHOLE, 844.74, 475.17))
    await d.engine.call('pptx.undo', [false])
    await d.engine.call('pptx.undo', [false])
    expect(await d.xml()).toBe(was)
    near(d.box(await d.model()), [270, 200, 740, 416.3])
  })

  test('what it has beside the frame stays: its crop, its turn; a turned one fits as it stands', async () => {
    const d = await open(pic([300, 200, 400, 200], { crop: '<a:srcRect l="10000" t="5000"/>', turn: ' rot="5400000" flipH="1"' }))
    const m = await d.layout('twoObj')
    near(d.box(m), middle(LEFT, 475.17, 237.58))
    const xml = await d.xml()
    expect(xml).toContain('<a:srcRect l="10000" t="5000"/>')
    expect(xml).toMatch(/<a:xfrm rot="5400000" flipH="1">/)
  })

  test('a picture place is filled, and the picture cropped for it', async () => {
    const d = await open(pic([270, 200, 400, 400]))
    const [, , w, h] = d.box(await d.layout('picTx'))
    near([w, h], [576, 432])
    const [, t, b] = /<a:srcRect t="(\d+)" b="(\d+)"\/>/.exec(await d.xml())!
    expect(1 - (Number(t) + Number(b)) / 1e5).toBeCloseTo(h / w, 2)
    // (a turned one is not: it would stand over the place)
    const t90 = await open(pic([270, 200, 400, 300], { turn: ' rot="5400000"' }))
    near(t90.box(await t90.layout('picTx')), middle([188.17, 64.33, 576, 432], 432, 324))
    expect(await t90.xml()).not.toContain('srcRect')
  })

  test('moved by hand it stays, where the new layout has the same place, or none', async () => {
    const at = [30, 40, 300, 200]
    const d = await open(pic(at))
    near(d.box(await d.layout('titleOnly')), at)
    const s = await open(pic(at), true)
    near(s.box(await s.layout('twoObj')), at)
    const e = await open(pic(at) + '<p:sp><p:nvSpPr><p:cNvPr id="60" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>' + xfrm('a:xfrm', [10, 10, 200, 50]) + '</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Mine</a:t></a:r></a:p></p:txBody></p:sp>')
    // (a text's own place stays as it did)
    near(e.box(await e.layout('twoObj'), 60), [10, 10, 200, 50])
  })

  test('two pictures take both places', async () => {
    const d = await open(pic([10, 10, 300, 300]) + pic([400, 10, 100, 100], { ph: 'idx="7"', id: 51 }))
    const m = await d.layout('twoObj')
    near(d.box(m), middle(LEFT, 424, 424))
    near(d.box(m, 51), middle(RIGHT, 424, 424))
  })

  test('through layouts without a place for it and back: each thing is in its column, whatever its order on the slide', async () => {
    const held = { picture: pic(middle(RIGHT, 424, 238.5), { ph: 'sz="half" idx="2"' }), table: table([...RIGHT.slice(0, 3), 84]).replace('idx="1"', 'sz="half" idx="2"'), chart: chart(RIGHT).replace('idx="1"', 'sz="half" idx="2"') }
    for (const [name, right] of Object.entries(held)) {
      const d = await open(right + pic(middle(LEFT, 400, 400), { ph: 'sz="half" idx="1"', id: 51 }))
      await d.layout('twoObj')
      const at = async () => [/name="(?:P|F)".*?<a:off x="(\d+)"/.exec(await d.xml())![1], /id="51".*?<a:off x="(\d+)"/.exec(await d.xml())![1]].map((x) => Number(x) / 9525)
      const was = await at()
      for (const by of [['titleOnly'], ['blank', 'secHead']]) {
        for (const type of by) await d.layout(type)
        await d.layout('twoObj')
        expect(await at(), `${name} by ${by}`).toEqual(was)
      }
    }
  })

  test('out of a layout without a place for it, it takes the place of the next one as it does without that between', async () => {
    const from = async (...by: string[]) => {
      const d = await open(pic([10, 10, 300, 300]) + pic([400, 10, 100, 100], { ph: 'idx="7"', id: 51 }))
      let m = await d.layout('twoObj')
      await d.engine.call('pptx.shapes', [0, [{ op: 'delete', top: 50 }]])
      for (const type of by) m = await d.layout(type)
      return d.box(m, 51)
    }
    near(await from('titleOnly', 'obj'), middle(WHOLE, 475.17, 475.17))
  })
})

test('a table gets the width of the place, its columns shared as before, and keeps its height; a chart fills it (#1643)', async () => {
  const d = await open(table([100, 300, 945, 84]))
  near(d.box(await d.layout('twoObj')), [LEFT[0], LEFT[1], LEFT[2], 84])
  const cols = [...(await d.xml()).matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => Number(m[1]))
  expect(cols[0] + cols[1]).toBe(4038600)
  expect(cols[0] / cols[1]).toBeCloseTo(2, 3)
  expect([...(await d.xml()).matchAll(/<a:tr h="(\d+)"/g)].map((m) => m[1])).toEqual(['400000', '400000'])

  const c = await open(chart([200, 250, 600, 300]))
  await c.layout('twoObj')
  expect(/<p:xfrm><a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(await c.xml())!.slice(1)).toEqual(['457200', '1600200', '4038600', '4525963'])
})

test('a place without a size takes nothing: picture, table and chart stay where they are (#1643)', async () => {
  for (const size of ['cx="0" cy="0"', 'cx="4038600" cy="0"', 'cx="0" cy="4525963"'])
    for (const [i, held] of [pic, table, chart].entries()) {
      const at = [200, 250, 400, 84]
      const d = await open(held(at), false, size)
      const was = await d.xml()
      await d.layout('twoObj')
      const frame = (xml: string) => [/<(?:a|p):xfrm><a:off [^>]*><a:ext [^>]*>/.exec(xml)![0], /<a:gridCol w="\d+"/.exec(xml)?.[0]]
      expect(frame(await d.xml()), `${size} ${i}`).toEqual(frame(was))
    }
})
