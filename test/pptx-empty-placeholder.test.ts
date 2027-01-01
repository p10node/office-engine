/** An empty placeholder PowerPoint wrote without a text (for a picture, a chart, a table …) is there while editing (#1645) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { PParaSpec, ShapeOp, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { assertPresentationValid } from './pptx-valid'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml'
/** layouts of the sample */
const CONTENT = 2, PICTURE = 9

const BODY = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>'
const sp = (id: number, ph: string, rest = '', spPr = '') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr>${ph && `<p:ph ${ph}/>`}</p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>${rest}</p:sp>`
const at = (y: number) => `<a:xfrm><a:off x="952500" y="${y * 9525}"/><a:ext cx="1905000" cy="476250"/></a:xfrm>`
/** the slide of the issue as PowerPoint saves it */
const TREE = sp(2, 'type="title"', BODY) + sp(3, 'type="pic" idx="1"') + sp(4, 'type="body" sz="half" idx="2"', BODY)

function deck(tree: string, layout = PICTURE) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${tree}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace(/slideLayout\d+\.xml/, `slideLayout${layout}.xml`))
  return new Blob([zipSync(z) as BlobPart])
}
/** the shapes of a slide by their ids: the text, `…` and its kind for an empty placeholder, `-` for a shape without one */
const seen = (m: SlideModel) =>
  m.els.flatMap((e) => (e.t === 'shape' && e.sid !== undefined ? [`${e.sid} ${e.text ? (e.text.empty ? `…${e.text.ph ?? ''}` : e.text.paras.map((q) => q.runs.map((r) => r.text).join('')).join('|')) : '-'}`] : []))

async function open(tree: string, layout?: number) {
  const file = deck(tree, layout)
  const engine = new Engine(() => {})
  await engine.open(file, { name: 'a.pptx' })
  const xml = async () => {
    const blob = (await engine.call('save', [])) as Blob
    await assertPresentationValid(blob, file)
    return strFromU8(unzipSync(new Uint8Array(await blob.arrayBuffer()))[SLIDE])
  }
  return {
    engine,
    was: strFromU8(unzipSync(new Uint8Array(await file.arrayBuffer()))[SLIDE]),
    model: async () => (await engine.call('pptx.slide', [0])) as SlideModel,
    type: (sid: number, text: string, more: Partial<PParaSpec> = {}) => engine.call('pptx.setText', [0, sid, [{ k: 0, runs: [{ text }], ...more } as PParaSpec]]) as Promise<SlideModel>,
    run: (...ops: ShapeOp[]) => engine.call('pptx.shapes', [0, ops]) as Promise<SlideModel>,
    undo: (redo = false) => engine.call('pptx.undo', [redo]),
    xml,
  }
}

describe('an empty placeholder without a text', () => {
  test('is on the slide, where the layout has it, as one with an empty text is; the file is not changed by it', async () => {
    const d = await open(TREE)
    const m = await d.model()
    expect(seen(m)).toEqual(['2 …title', '3 …text', '4 …text'])
    const other = await (await open(TREE.replace('<p:spPr></p:spPr></p:sp>', `<p:spPr></p:spPr>${BODY}</p:sp>`))).model()
    const pic = (x: SlideModel) => x.els.find((e) => e.t === 'shape' && e.sid === 3)!
    expect(pic(m)).toEqual(pic(other))
    expect(await d.xml()).toBe(d.was)
  })

  test('for a picture, a chart, a table, a diagram, a film, clip art, a content: all of them; a shape drawn by hand has none', async () => {
    const kinds = ['pic', 'chart', 'tbl', 'dgm', 'media', 'clipArt', 'obj', 'body', 'title', 'subTitle']
    const d = await open(kinds.map((k, i) => sp(i + 2, `type="${k}" idx="${i + 20}"`, '', at(i * 50))).join('') + sp(30, '', '', `${at(600)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="AABBCC"/></a:solidFill>`) + sp(31, '', '', at(650)))
    expect(seen(await d.model())).toEqual([...kinds.map((k, i) => `${i + 2} …${k === 'title' ? 'title' : k === 'subTitle' ? 'subtitle' : 'text'}`), '30 -'])
    expect(await d.xml()).toBe(d.was)
  })

  test('typed in, it has a text at its place in the file; Undo gives the slide back', async () => {
    const d = await open(sp(3, 'idx="1"', '<p:extLst><p:ext uri="{00000000-0000-0000-0000-000000000001}"/></p:extLst>'), CONTENT)
    expect(seen(await d.type(3, 'Hello'))).toEqual(['3 Hello'])
    expect(await d.xml()).toMatch(/<\/p:spPr><p:txBody><a:bodyPr\/><a:lstStyle\/><a:p><a:r>(?:<a:rPr[^>]*>)?<a:t>Hello<\/a:t><\/a:r>(?:<a:endParaRPr[^>]*>)?<\/a:p><\/p:txBody><p:extLst>/)
    expect(seen(await d.type(3, 'Hello again'))).toEqual(['3 Hello again'])
    await d.undo()
    expect(await d.xml()).toBe(d.was)
    expect(seen(await d.model())).toEqual(['3 …text'])
    await d.undo(true)
    expect(seen(await d.model())).toEqual(['3 Hello again'])
  })

  test('moved, copied and deleted as any other', async () => {
    const d = await open(TREE)
    const moved = await d.run({ op: 'xfrm', top: 3, box: { x: 10, y: 20, w: 300, h: 200 } })
    expect(moved.els.find((e) => e.t === 'shape' && e.sid === 3)!.box).toMatchObject({ x: 10, y: 20, w: 300, h: 200 })
    expect(seen(await d.run({ op: 'delete', top: 3 }))).toEqual(['2 …title', '4 …text'])
    await d.undo()
    await d.undo()
    expect(await d.xml()).toBe(d.was)
  })

  test('takes the format of the toolbar, as one with an empty text does: what is typed then has it', async () => {
    const twin = TREE.replace('<p:spPr></p:spPr></p:sp>', `<p:spPr></p:spPr>${BODY}</p:sp>`)
    const ops: [ShapeOp, unknown[]][] = [
      [{ op: 'anchor', sid: 3, anchor: 'b' }, ['b', undefined, 'left', 32, [['Hi', undefined, 32]]]],
      [{ op: 'format', top: 3, set: { b: true } }, ['t', undefined, 'left', 32, [['Hi', true, 32]]]],
      [{ op: 'format', top: 3, step: 1 }, ['t', undefined, 'left', 36, [['Hi', undefined, 36]]]],
      [{ op: 'format', top: 3, para: { algn: 'center' } }, ['t', undefined, 'center', 32, [['Hi', undefined, 32]]]],
    ]
    for (const [op, want] of ops) {
      const look = async (tree: string) => {
        const d = await open(tree)
        await d.run(op)
        const of = async () => {
          const e = (await d.model()).els.find((x) => x.t === 'shape' && x.sid === 3)!
          const t = e.t === 'shape' ? e.text! : undefined
          return [t?.anchor, t?.empty, t?.paras[0].algn, t?.paras[0].endSz, t?.paras[0].runs.map((r) => [r.text, r.b, r.sz])]
        }
        const empty = await of()
        await d.type(3, 'Hi')
        const typed = await of()
        await d.xml()
        await d.undo()
        await d.undo()
        expect(await d.xml()).toBe(d.was)
        return [empty, typed]
      }
      const mine = await look(TREE)
      expect(mine).toEqual(await look(twin))
      expect(mine[1] as unknown[]).toEqual(want)
    }
  })

  test('is in no PDF', async () => {
    const pdf = async (tree: string) => ((await (await open(tree)).engine.call('pdf', [{ title: 'x', date: new Date(0) }] as never)) as Blob).size
    expect(await pdf(TREE)).toBe(await pdf(TREE.replace(/<p:sp>(?:(?!<\/p:sp>).)*type="pic".*?<\/p:sp>/, '')))
  })
})

test('in a room both type into it at once: the copies are the same and valid', async () => {
  const file = deck(TREE)
  const hub = new CollabHub()
  const all: { client: DocumentClient; collab: Collab }[] = []
  for (const name of ['Ann', 'Bob']) {
    const client = await DocumentClient.open(file, { worker: false })
    all.push({ client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) })
  }
  const settle = async () => {
    for (let i = 0; i < 1500; i++) {
      await new Promise((r) => setTimeout(r, 2))
      await Promise.all(all.map((c) => c.collab.session.idle()))
      if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  await settle()
  const both = async () => {
    await settle()
    const [a, b] = await Promise.all(all.map((x) => x.client.direct('collab.digest')))
    expect(a).toEqual(b)
    const [m, n] = await Promise.all(all.map(async (x) => seen((await x.client.call('pptx.slide', 0)) as SlideModel)))
    expect(m).toEqual(n)
    await assertPresentationValid((await all[0].client.call('save')) as Blob, file)
    return m
  }
  expect(await both()).toEqual(['2 …title', '3 …text', '4 …text'])
  const type = (i: number, text: string) => all[i].client.call('pptx.setText', 0, 3, [{ k: 0, runs: [{ text }] }] as PParaSpec[])
  await type(0, 'Ann')
  expect((await both())[1]).toBe('3 Ann')
  await all[0].client.call('pptx.undo', false)
  expect((await both())[1]).toBe('3 …text')
  await Promise.all([type(0, 'one'), type(1, 'two')])
  expect((await both())[1]).toMatch(/^3 (?:one|two)/)
  for (const x of all) x.collab.close(), x.client.destroy()
})
