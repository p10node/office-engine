/** Shape operations on several shapes and on all the text of one (#382, #383): what they write, undone, and in a room */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { ShapeOp, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

const EMU = 9525
const xfrm = (x: number, y: number, w: number, h: number, a = 'a:xfrm') => `<${a}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></${a}>`
const run = (t: string, attrs = '') => `<a:r><a:rPr lang="en-US"${attrs}/><a:t>${t}</a:t></a:r>`
const body = (paras: string, tag = 'p:txBody') => `<${tag}><a:bodyPr/><a:lstStyle/>${paras}</${tag}>`
const sp = (id: number, paras = `<a:p>${run(`S${id}`)}</a:p>`, x = id * 40, y = 10, extra = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, 100, 50)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${extra}</p:spPr>${body(paras)}</p:sp>`
const group = (id: number, kids: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="4000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="4000000"/></a:xfrm></p:grpSpPr>${kids}</p:grpSp>`
const table = (id: number) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(100, 200, 200, 40, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${200 * EMU}"/></a:tblGrid><a:tr h="${40 * EMU}"><a:tc>${body(`<a:p>${run('cell')}</a:p>`, 'a:txBody')}<a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

/** the sample with `tree` for the shapes of its first slide */
const deck = (tree: string) => {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  return new Blob([zipSync(z) as BlobPart])
}
const partOfSave = async (blob: Blob, path = 'ppt/slides/slide1.xml') => (await ZipArchive.open(new BlobSource(blob))).text(path)

async function open(tree: string) {
  const engine = new Engine(() => {})
  await engine.open(deck(tree), { name: 'a.pptx' })
  return {
    engine,
    model: async () => (await engine.call('pptx.slide', [0])) as SlideModel,
    run: async (...ops: ShapeOp[]) => (await engine.call('pptx.shapes', [0, ops])) as SlideModel,
    saved: async () => partOfSave((await engine.call('save', [])) as Blob),
    history: async () => (await engine.call('pptx.history', [])) as { undo: number; redo: number },
    undo: (redo = false) => engine.call('pptx.undo', [redo]),
  }
}

/** two people in a room on the deck of `tree` */
async function room(tree: string) {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(deck(tree), { worker: false, name: 'a.pptx' })
    const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } })
    return { client, collab }
  }
  const a = await join('Ann')
  const b = await join('Bob')
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a, b].map((c) => c.collab.session.idle()))
      if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  await settle()
  const saved = async () => {
    const [x, y] = await Promise.all([a, b].map(async (c) => partOfSave(await c.client.call('save'))))
    expect(y).toBe(x)
    return x
  }
  return { a, b, settle, saved }
}

const TREE = sp(2, `<a:p>${run('small', ' sz="1000"')}${run('big', ' sz="4000" b="1"')}</a:p><a:p><a:endParaRPr lang="en-US"/></a:p>`) + group(10, sp(3) + group(11, sp(4))) + table(5)

describe('format (#382)', () => {
  test('goes to every run and paragraph mark of the shape, a group’s shapes and a table’s cells, in one step', async () => {
    const d = await open(TREE)
    await d.run({ op: 'format', top: 2, set: { b: true, color: '#ff0000' } }, { op: 'format', top: 10, set: { i: true } }, { op: 'format', top: 5, set: { sz: 30 } })
    const xml = await d.saved()
    expect(xml).toContain('<a:rPr lang="en-US" sz="1000" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>small</a:t>')
    expect(xml).toContain('<a:endParaRPr lang="en-US" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:endParaRPr>')
    for (const t of ['S3', 'S4']) expect(xml).toContain(`<a:rPr lang="en-US" i="1"/><a:t>${t}</a:t>`)
    expect(xml).toContain('<a:rPr lang="en-US" sz="3000"/><a:t>cell</a:t>')
    // (the mark is last in its paragraph)
    expect(xml).toContain('<a:endParaRPr sz="3000"/></a:p></a:txBody>')
    expect((await d.history()).undo).toBe(1)
    await d.undo()
    expect(await d.saved()).not.toContain('FF0000')
  })

  test('a step takes each run from its own size, an inherited one too', async () => {
    const d = await open(TREE)
    await d.run({ op: 'format', top: 2, step: 1 }, { op: 'format', top: 10, step: -1 })
    const xml = await d.saved()
    expect(xml).toContain('sz="1050"/><a:t>small')
    expect(xml).toContain('sz="4400" b="1"/><a:t>big')
    // (18 pt, said by nothing on the run)
    expect(xml).toContain('sz="1600"/><a:t>S3')
  })

  test('paragraph settings go to every paragraph; a list switched off where there is none leaves margins alone', async () => {
    const d = await open(TREE)
    await d.run({ op: 'format', top: 2, para: { bullet: 'none' } })
    expect(await d.saved()).not.toContain('marL')
    await d.run({ op: 'format', top: 2, para: { algn: 'right', lvlBy: 1 } })
    expect((await d.saved()).match(/<a:pPr algn="r" lvl="1"\/>/g)).toHaveLength(2)
  })

  test('what a room sends that is no setting is not written', async () => {
    const d = await open(sp(2))
    await d.run({ op: 'format', top: 2, set: { sz: NaN, b: 'yes', baseline: 1e9, i: true } as never, para: { algn: '"><x' as never, lnPct: -3 } })
    const xml = await d.saved()
    expect(xml).not.toContain('NaN')
    expect(xml).not.toContain('<x')
    // (the one setting that is one goes in; the others leave no trace)
    expect(xml).toContain('<a:rPr lang="en-US" i="1"/><a:t>S2</a:t>')
  })

  test('in a room both copies write the same, also against text typed at the same time, and Undo takes it back', async () => {
    const r = await room(TREE)
    await Promise.all([
      r.a.client.call('pptx.shapes', 0, [{ op: 'format', top: 2, set: { b: true } }, { op: 'format', top: 5, step: 1 }]),
      r.b.client.call('pptx.shapes', 0, [{ op: 'format', top: 10, set: { i: true } }]),
    ])
    await r.settle()
    let xml = await r.saved()
    expect(xml).toContain('sz="1000" b="1"/><a:t>small')
    expect(xml).toContain('i="1"/><a:t>S4')
    expect(xml).toContain('sz="2000"/><a:t>cell')
    await r.a.client.call('pptx.undo', false)
    await r.settle()
    xml = await r.saved()
    expect(xml).toContain('sz="1000"/><a:t>small')
    expect(xml).toContain('i="1"/><a:t>S4')
  })
})

// ---------------------------------------------------------------- groups

const el = (id: number, x: number, y: number, w: number, h: number, attrs = '', fill = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${attrs}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>${body(`<a:p>${run(`S${id}`)}</a:p>`)}</p:sp>`
const holder = `<p:sp><p:nvSpPr><p:cNvPr id="8" name="P"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(0, 300, 100, 40)}</p:spPr></p:sp>`

const sidOf = (e: SlideModel['els'][number]) => (e as { sid?: number }).sid
/** where everything is drawn: by element, rounded to hundredths */
const places = (m: SlideModel) =>
  m.els.map((e) => {
    const n = (v = 0) => Math.round(v * 100) / 100
    return [sidOf(e), n(e.box.x), n(e.box.y), n(e.box.w), n(e.box.h), n(e.box.rot), !!e.box.flipH, !!e.box.flipV].join(' ')
  })

describe('group and ungroup (#383)', () => {
  const FLAT = el(2, 10, 20, 100, 50) + el(7, 500, 300, 10, 10) + el(3, 200, 100, 60, 120, ' rot="5400000"') + table(5) + holder

  test('the shapes go into a group where the frontmost was, and are drawn where they were; no table or placeholder goes in', async () => {
    const d = await open(FLAT)
    const before = await d.model()
    const after = await d.run({ op: 'group', tops: [2, 3, 5, 8, 99] })
    expect(places(after).sort()).toEqual(places(before).sort())
    const top = after.els.find((e) => sidOf(e) === 2)!.top!
    expect(after.els.filter((e) => e.top === top).map((e) => sidOf(e))).toEqual([2, 3])
    // (the turned one counts as turned: 120 wide and 60 high about its middle)
    expect(after.groups![top]).toMatchObject({ x: 10, y: 20, w: 280, h: 170 })
    const xml = await d.saved()
    const at = `x="${10 * EMU}" y="${20 * EMU}"`
    const size = `cx="${280 * EMU}" cy="${170 * EMU}"`
    expect(xml).toContain(`<p:grpSpPr><a:xfrm><a:off ${at}/><a:ext ${size}/><a:chOff ${at}/><a:chExt ${size}/></a:xfrm></p:grpSpPr><p:sp>`)
    // (7 was behind 3, the group takes 3's place)
    expect(xml.indexOf('name="S7"')).toBeLessThan(xml.indexOf('<p:grpSp>'))
    expect((await d.history()).undo).toBe(1)
    await d.undo()
    expect(await d.saved()).not.toContain('<p:grpSp>')
    // (one shape is no group)
    await d.run({ op: 'group', tops: [2, 8] })
    expect(await d.saved()).not.toContain('<p:grpSp>')
  })

  const inner = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="21" name="In"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${100 * EMU}" y="${100 * EMU}"/><a:ext cx="${80 * EMU}" cy="${40 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${40 * EMU}" cy="${40 * EMU}"/></a:xfrm><a:grpFill/></p:grpSpPr>${el(22, 5, 5, 20, 20, '', '<a:grpFill/>')}</p:grpSp>`
  // turned by 30°, mirrored, twice as wide as its children's space and half again as high
  const WRAPPED = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="1800000" flipH="1"><a:off x="${50 * EMU}" y="${60 * EMU}"/><a:ext cx="${400 * EMU}" cy="${300 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * EMU}" cy="${200 * EMU}"/></a:xfrm><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:grpSpPr>${el(23, 10, 10, 50, 30, ' rot="5400000"', '<a:grpFill/>')}${inner}</p:grpSp>`
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:childTnLst><p:set><p:cBhvr><p:cTn id="4" dur="1"/><p:tgtEl><p:spTgt spid="20"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`

  test('a turned, mirrored and scaled group taken apart leaves everything where it is seen, its fill and no animation of it', async () => {
    const z = unzipSync(new Uint8Array(await deck(WRAPPED).arrayBuffer()))
    z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace(/<p:transition[\s\S]*<\/p:sld>|<p:timing[\s\S]*<\/p:sld>|<\/p:sld>/, `${timing}</p:sld>`))
    const engine = new Engine(() => {})
    await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
    const before = (await engine.call('pptx.slide', [0])) as SlideModel
    const after = (await engine.call('pptx.shapes', [0, [{ op: 'ungroup', top: 20 }]])) as SlideModel
    expect(places(after)).toEqual(places(before))
    expect(after.els.map((e) => e.top)).toEqual([23, 21])
    const xml = await partOfSave((await engine.call('save', [])) as Blob)
    expect(xml).not.toContain('name="G"')
    expect(xml).not.toContain('spid="20"')
    // (what said "the group's fill" says it itself; the inner group's `grpFill` meant it too)
    // (in the first child, in the inner group and in its child)
    expect(xml.match(/00FF00/g)).toHaveLength(3)
    expect(xml).not.toContain('grpFill')
    await engine.call('pptx.undo', [false])
    expect(await partOfSave((await engine.call('save', [])) as Blob)).toContain('spid="20"')
  })

  test('a turned shape in a group stretched one way has the size PowerPoint gives it, before and after Ungroup (#1649)', async () => {
    // (twice as wide and half as high as its children's space; PowerPoint: the scales as they are, exchanged from 45° to 135°)
    const stretched = (deg: number, inner = el(23, 100, 200, 60, 200, ` rot="${deg * 60000}"`)) =>
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${50 * EMU}" y="${60 * EMU}"/><a:ext cx="${400 * EMU}" cy="${200 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${200 * EMU}" cy="${400 * EMU}"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`
    const asIs = [120, 100]
    const exchanged = [30, 400]
    for (const [deg, size] of [[0, asIs], [30, asIs], [44.9, asIs], [45, exchanged], [60, exchanged], [90, exchanged], [134.9, exchanged], [135, asIs], [210, asIs], [240, exchanged], [315, asIs], [-60, exchanged]] as [number, number[]][]) {
      const d = await open(stretched(deg))
      const before = (await d.model()).els[0].box
      expect([deg, ...[before.w, before.h].map((v) => Math.round(v * 100) / 100)]).toEqual([deg, ...size])
      // (its middle goes where the group puts it, whatever its turn: (130, 300) of the group's space)
      expect(before.x + before.w / 2).toBeCloseTo(310, 6)
      expect(before.y + before.h / 2).toBeCloseTo(210, 6)
      const after = await d.run({ op: 'ungroup', top: 20 })
      expect([after.els[0].box.w, after.els[0].box.h].map((v) => Math.round(v * 100) / 100)).toEqual(size)
      expect(await d.saved()).toContain(`<a:ext cx="${size[0] * EMU}" cy="${size[1] * EMU}"/>`)
    }
    // one group in another: each scales what it holds by the turn that has there (30° in the inner, 60° once that turned it)
    const inner = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="21" name="In"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="1800000"><a:off x="0" y="0"/><a:ext cx="${100 * EMU}" cy="${100 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${100 * EMU}" cy="${200 * EMU}"/></a:xfrm></p:grpSpPr>${el(23, 10, 10, 40, 40, ' rot="1800000"')}</p:grpSp>`
    const { box } = (await (await open(stretched(0, inner))).model()).els[0]
    expect([box.w, box.h, box.rot].map((v) => Math.round(v! * 100) / 100)).toEqual([20, 40, 60])
  })

  test('in a room a group made while another moves one of its shapes ends alike in both copies, and Undo takes it apart', async () => {
    const r = await room(FLAT)
    await Promise.all([
      r.a.client.call('pptx.shapes', 0, [{ op: 'group', tops: [2, 3] }]),
      r.b.client.call('pptx.shapes', 0, [{ op: 'fill', top: 2, color: '#123456' }]),
    ])
    await r.settle()
    let xml = await r.saved()
    expect(xml).toContain('<p:grpSp>')
    await r.a.client.call('pptx.undo', false)
    await r.settle()
    xml = await r.saved()
    expect(xml).not.toContain('<p:grpSp>')
    for (const n of [2, 3]) expect(xml.split(`name="S${n}"`)).toHaveLength(2)
  })
})

describe('undo of a group in a room, after another changed what it holds', () => {
  const count = (xml: string, n: number) => xml.split(`name="S${n}"`).length - 1

  test('a group whose shape was changed, or that was deleted, stays as the other left it: no shape twice, none back', async () => {
    const r = await room(el(2, 10, 10, 50, 50) + el(3, 100, 10, 50, 50))
    await r.a.client.call('pptx.shapes', 0, [{ op: 'group', tops: [2, 3] }])
    await r.settle()
    const top = ((await r.b.client.call('pptx.slide', 0)) as SlideModel).els[0].top!
    await r.b.client.call('pptx.shapes', 0, [{ op: 'fill', top, color: '#123456' }])
    await r.settle()
    await r.a.client.call('pptx.undo', false)
    await r.settle()
    const xml = await r.saved()
    expect([count(xml, 2), count(xml, 3)]).toEqual([1, 1])
    expect(xml).toContain('<p:grpSp>')
  })

  test('a group taken apart is not made again around a shape another changed meanwhile', async () => {
    const r = await room(group(10, el(2, 10, 10, 50, 50) + el(3, 100, 10, 50, 50)))
    await r.a.client.call('pptx.shapes', 0, [{ op: 'ungroup', top: 10 }])
    await r.settle()
    await r.b.client.call('pptx.shapes', 0, [{ op: 'fill', top: 2, color: '#123456' }])
    await r.settle()
    await r.a.client.call('pptx.undo', false)
    await r.settle()
    const xml = await r.saved()
    expect([count(xml, 2), count(xml, 3)]).toEqual([1, 1])
    expect(xml).toContain('123456')
  })
})
