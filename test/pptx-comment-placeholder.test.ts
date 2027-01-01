/** A comment on a placeholder that takes its place from the layout or the master is shown at that place (#1351) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { DocComment } from '../src/core/comments'
import type { SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml'
const PART = 'ppt/comments/modernComment_1_1.xml'
const px = (v: number) => v * 9525
const xfrm = (x: number, y: number) => `<a:xfrm><a:off x="${px(x)}" y="${px(y)}"/><a:ext cx="${px(200)}" cy="${px(100)}"/></a:xfrm>`
/** a shape: a placeholder (`ph`) or none, with a place of its own (`at`) or without */
const sp = (id: number, ph = '', at?: [number, number]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr>${ph && `<p:ph ${ph}/>`}</p:nvPr></p:nvSpPr><p:spPr>${at ? xfrm(...at) : ''}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>S${id}</a:t></a:r></a:p></p:txBody></p:sp>`
const tree = (xml: string, shapes: string) => xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>'))
const id = (n: number) => `{CCCCCCCC-0000-4000-8000-00000000000${n}}`

/** a deck whose first slide has `shapes`, and a comment 10 right and 20 down of the corner of each shape in `on` */
function deck({ shapes, on, layout, master, mk = 'spMk' }: { shapes: string; on: number[]; layout?: string; master?: string; mk?: string }) {
  const z = { ...SAMPLE }
  const put = (p: string, f: (x: string) => string) => (z[p] = strToU8(f(strFromU8(z[p]))))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  const lay = `ppt/${/Target="\.\.\/(slideLayouts\/[^"]+)"/.exec(strFromU8(z[rels]))![1]}`
  const mas = `ppt/${/Target="\.\.\/(slideMasters\/[^"]+)"/.exec(strFromU8(z[lay.replace('slideLayouts/', 'slideLayouts/_rels/') + '.rels']))![1]}`
  put(SLIDE, (x) => tree(x, shapes))
  if (layout !== undefined) put(lay, (x) => tree(x, layout))
  if (master !== undefined) put(mas, (x) => tree(x, master))
  put(rels, (x) => x.replace('</Relationships>', '<Relationship Id="rIdCm" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_1_1.xml"/></Relationships>'))
  put('[Content_Types].xml', (x) => x.replace('</Types>', `<Override PartName="/${PART}" ContentType="application/vnd.ms-powerpoint.comments+xml"/><Override PartName="/ppt/authors.xml" ContentType="application/vnd.ms-powerpoint.authors+xml"/></Types>`))
  put('ppt/_rels/presentation.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rIdAuthors" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/></Relationships>'))
  const ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"'
  z['ppt/authors.xml'] = strToU8(`<p188:authorLst ${ns}><p188:author id="{AAAAAAAA-0000-4000-8000-000000000001}" name="Ann" initials="A" userId="Ann" providerId="None"/></p188:authorLst>`)
  z[PART] = strToU8(
    `<p188:cmLst ${ns}>${on
      .map(
        (s) =>
          `<p188:cm id="${id(s)}" authorId="{AAAAAAAA-0000-4000-8000-000000000001}" created="2026-01-02T03:04:05.000"><ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="1" sldId="256"/><ac:${mk} id="${s}" creationId="{DDDDDDDD-0000-4000-8000-000000000001}"/></ac:deMkLst><p188:pos x="${px(10)}" y="${px(20)}"/><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>On ${s}</a:t></a:r></a:p></p188:txBody></p188:cm>`,
      )
      .join('')}</p188:cmLst>`,
  )
  return new Blob([zipSync(z) as Uint8Array<ArrayBuffer>])
}
async function open(b: Blob) {
  const engine = new Engine(() => undefined)
  await engine.open(b, { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  /** where the comment on shape `s` is, and where that shape is drawn */
  const at = async (s: number) => {
    const c = ((await engine.call('comments.list', [])) as DocComment[]).find((c) => c.id === id(s))!.at as { x: number; y: number }
    return [c.x, c.y].map((v) => Math.round(v * 10) / 10)
  }
  const drawn = (s: number) => {
    const b = model.els.find((e) => 'sid' in e && e.sid === s)!.box
    return [b.x + 10, b.y + 20].map((v) => Math.round(v * 10) / 10)
  }
  return { engine, model, at, drawn, part: async () => strFromU8(unzipSync(new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer()))[PART]) }
}
const BOX = sp(9, '', [700, 400])
const LAYOUT = sp(2, 'type="title"', [40, 30]) + sp(3, 'idx="1"', [50, 200])

describe('a comment on a placeholder', () => {
  test('is at the place its layout gives it, not at that of the shape after it', async () => {
    const d = await open(deck({ shapes: sp(2, 'type="title"') + sp(3, 'idx="1"') + BOX, on: [2, 3, 9], layout: LAYOUT }))
    expect([await d.at(2), await d.at(3), await d.at(9)]).toEqual([[50, 50], [60, 220], [710, 420]])
    for (const s of [2, 3, 9]) expect(await d.at(s)).toEqual(d.drawn(s))
  })

  test('is at the place of the master where the layout has none, and at its own where it was moved', async () => {
    const d = await open(deck({ shapes: sp(2, 'type="title"') + sp(3, 'idx="1"', [300, 310]) + BOX, on: [2, 3], layout: sp(2, 'type="title"') + sp(3, 'idx="1"', [50, 200]), master: sp(2, 'type="title"', [70, 80]) }))
    expect([await d.at(2), await d.at(3)]).toEqual([[80, 100], [310, 330]])
    for (const s of [2, 3]) expect(await d.at(s)).toEqual(d.drawn(s))
  })

  test('that says no place anywhere, or is not on the slide: counted from the corner of the slide', async () => {
    const d = await open(deck({ shapes: sp(2, 'type="title"') + BOX, on: [2, 7], layout: sp(2, 'type="title"'), master: sp(2, 'type="title"') }))
    expect([await d.at(2), await d.at(7)]).toEqual([[10, 20], [10, 20]])
  })

  test('a deck whose layout cannot be read still has its comments', async () => {
    const z = unzipSync(new Uint8Array(await deck({ shapes: sp(2, 'type="title"') + BOX, on: [2, 9] }).arrayBuffer()))
    for (const p of Object.keys(z)) if (p.startsWith('ppt/slideLayouts/_rels/')) delete z[p]
    const engine = new Engine(() => undefined)
    await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
    expect(((await engine.call('comments.list', [])) as DocComment[]).map((c) => c.at)).toMatchObject([{ x: 10, y: 20 }, { x: 710, y: 420 }])
  })

  test('is written as the file has it while its shape stays, whatever the shape after it does', async () => {
    const file = deck({ shapes: sp(2, 'type="title"') + BOX, on: [2], layout: LAYOUT })
    const d = await open(file)
    const box = d.model.els.find((e) => 'sid' in e && e.sid === 9)!
    await d.engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 9, box: { ...box.box, x: 20, y: 500 } }]])
    expect(await d.part()).toBe(strFromU8(unzipSync(new Uint8Array(await file.arrayBuffer()))[PART]))
  })

  test('goes with the placeholder when that is moved, or gets another layout, also in the saved file', async () => {
    for (const change of ['move', 'layout']) {
      const d = await open(deck({ shapes: sp(2, 'type="title"') + BOX, on: [2], layout: LAYOUT }))
      const title = d.model.els.find((e) => 'sid' in e && e.sid === 2)!
      if (change === 'move') await d.engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 2, box: { ...title.box, x: 400, y: 300 } }]])
      let to = [410, 320]
      if (change === 'layout') {
        const { layouts, current } = (await d.engine.call('pptx.layouts', [0])) as { layouts: { path: string }[]; current?: string }
        await d.engine.call('pptx.shapes', [0, [{ op: 'layout', layout: layouts.find((l) => l.path !== current)!.path }]])
        // (the title stands elsewhere now)
        const now = ((await d.engine.call('pptx.slide', [0])) as SlideModel).els.find((e) => 'sid' in e && e.sid === 2)!
        expect([now.box.x, now.box.y]).not.toEqual([title.box.x, title.box.y])
        to = [now.box.x + 10, now.box.y + 20].map((v) => Math.round(v * 10) / 10)
      }
      expect(await d.at(2)).toEqual(to)
      const again = await open((await d.engine.call('save', [])) as Blob)
      expect(await again.at(2)).toEqual(to)
    }
  })
})
