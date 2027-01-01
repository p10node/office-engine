/**
 * SmartArt drawn from the drawing saved with it (`dsp:drawing`), in slides and in documents; the diagram's parts
 * stay as they are.
 */
import { describe, expect, spyOn, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { registerHost } from '../src/collab/hosts'
import { MemoryTransport } from '../src/collab/transport'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { frameOfText } from '../src/core/pptx/textframe'
import type { Block, Inline } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { OpcPackage } from '../src/core/opc'
import { slidePage } from '../src/core/pptx/draw'
import { DiagramParts } from '../src/core/pptx/diagram'
import { fitDiagram } from '../src/core/pptx/paint'
import type { ShapeOp, SlideEl, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import { plen, type RRun } from '../src/react/edit/rich'
import { slidesToText } from '../src/react/file/text'
import { testFont } from './font-builder'
import { assertPackageClosed, unzipBlob } from './package-closed'
import { bareDocx } from './docx-builder'
import { buildDeck, frame, type Deck } from './pptx-delete-deck'
import { colors, data, deck, DGM, dgmFrame, docx, DRAWING, drawing, inline, node, PNG, rel, relIds, xfrm, type One } from './smartart-builder'

async function open(file: Deck | Blob) {
  const blob = file instanceof Blob ? file : await buildDeck(file)
  const engine = new Engine(() => {})
  await engine.open(blob, {})
  const slide = (i = 0) => engine.call('pptx.slide', [i]) as Promise<SlideModel>
  const save = async () => (await engine.call('save', [])) as Blob
  const parts = async (b?: Blob) => Object.fromEntries(Object.entries(await unzipBlob(b ?? (await save()))).map(([k, v]) => [k, new TextDecoder().decode(v)]))
  return { engine, blob, slide, save, parts, ops: (...ops: ShapeOp[]) => engine.call('pptx.shapes', [0, ops]) as Promise<SlideModel> }
}
type Diagram = Extract<SlideEl, { t: 'diagram' }>
const diagrams = (m: SlideModel) => m.els.filter((e): e is Diagram => e.t === 'diagram')
const shapesOf = (d: Diagram) => d.els.filter((e): e is Extract<SlideEl, { t: 'shape' }> => e.t === 'shape')
const textsOf = (d: Diagram) => shapesOf(d).flatMap((s) => (s.text ? [s.text.paras[0].runs[0].text] : []))
const placeholders = (m: SlideModel) => m.els.flatMap((e) => (e.t === 'placeholder' ? [e.label] : []))
const EMU = 9525

describe('pptx: SmartArt from its saved drawing', () => {
  test('one object at its frame: its shapes with the theme, the text in the text frame', async () => {
    const d = await open(deck([{ drawing: drawing(node('Plan', 0) + node('Build', 476250, { rot: 5400000, tx: xfrm(476250, 95250, 190500, 381000, 'dsp:txXfrm', ' rot="16200000"') })) }]))
    const m = await d.slide()
    expect(placeholders(m)).toEqual([])
    const [dgm] = diagrams(m)
    expect(dgm.top).toBe(3)
    expect(dgm.box).toEqual({ x: 96, y: 96, w: 1000000 / EMU, h: 400000 / EMU })
    expect([dgm.w, dgm.h]).toEqual([dgm.box.w, dgm.box.h])
    expect(m.frames).toContain(3)
    const [plan, planText, build, buildText] = shapesOf(dgm)
    // placed from the frame's corner; the theme's accent; no element is one to select or edit
    expect(plan).toMatchObject({ geom: 'roundRect', box: { x: 0, y: 10, w: 40, h: 20 }, fill: { t: 'solid' } })
    expect(plan.text).toBeUndefined()
    expect((plan.fill as { c: string }).c).toMatch(/^#[0-9a-f]{6}$/)
    expect(planText).toMatchObject({ box: { x: 1, y: 11, w: 38, h: 18 } })
    expect(planText.fill).toBeUndefined()
    expect(planText.text!.paras[0].runs[0]).toMatchObject({ text: 'Plan', sz: 12, color: '#ffffff' })
    expect(build.box.rot).toBe(90)
    // (`txXfrm` is turned from the shape: a quarter back from a quarter round is upright)
    expect(buildText.box.rot).toBeUndefined()
    expect(buildText.box).toMatchObject({ w: 20, h: 40 })
    for (const s of shapesOf(dgm)) {
      expect(s.sid).toBeUndefined()
      expect(s.top).toBeUndefined()
    }
  })

  test('each diagram has the drawing its data names, not the first there is; a picture is the drawing\'s own', async () => {
    const pic =
      `<dsp:sp modelId="p"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>${xfrm(0, 0, 95250, 95250)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
      '<a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dsp:spPr></dsp:sp>'
    const two = deck([{ drawing: drawing(node('first', 0)) }, { drawing: drawing(node('second', 0) + pic), rels: [['rId1', 'image', '../media/node.png']] }])
    // (the slide lists the drawings the other way round)
    two.rels.reverse()
    two.parts['ppt/media/node.png'] = PNG
    const [a, b] = diagrams(await (await open(two)).slide())
    expect(textsOf(a)).toEqual(['first'])
    expect(textsOf(b)).toEqual(['second'])
    expect(shapesOf(b).at(-1)!.fill).toEqual({ t: 'img', target: 'ppt/media/node.png', tile: false })
  })

  test('text in a frame of its own has no margins of the shape\'s text rectangle: it stands in it already', async () => {
    const shapes = drawing(node('Framed', 0) + node('Bare', 476250, { tx: '' }))
    const slide = shapesOf(diagrams(await (await open(deck([{ drawing: shapes }]))).slide())[0])
    const inDocument = objects((await readDoc(await docx(inline('rDm'), shapes))).input.blocks)[0].diagram!.els as typeof slide
    for (const els of [slide, inDocument]) {
      const [framed, bare] = els.filter((s) => s.text)
      expect(frameOfText(framed)).toBeUndefined()
      // (a shape without such a frame keeps its text inside its rounded corners)
      expect(frameOfText(bare)!.map(Math.round)).toEqual([1, 1, 1, 1])
    }
  })

  test('the angle of a text frame is from its shape\'s own', async () => {
    const turned = (name: string, shape: number, text: number) => node(name, 0, { rot: shape * 60000, tx: xfrm(0, 0, 190500, 95250, 'dsp:txXfrm', ` rot="${text * 60000}"`) })
    const d = await open(deck([{ drawing: drawing(turned('a', 180, 180) + turned('b', 270, 90) + turned('c', 0, 270) + turned('d', 345, 345) + turned('e', 90, 0)) }]))
    const boxes = shapesOf(diagrams(await d.slide())[0]).filter((s) => s.text)
    expect(boxes.map((s) => s.box.rot ?? 0)).toEqual([0, 0, 270, 330, 90])
  })

  test('the colors part says the color of the text, over the quick style\'s reference', async () => {
    const texts = ['outline', 'own', 'unlisted', 'unnamed']
    const own = node('own', 95250).replace('sz="1200"/>', 'sz="1200"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:rPr>')
    const d = await open(deck([{
      drawing: drawing(node('outline', 0) + own + node('unlisted', 190500) + node('unnamed', 285750)),
      data: data('rDr1', [['outline', 'node1'], ['own', 'node1'], ['unlisted', 'sibTrans']]),
      colors: colors({ node1: ['repeat', '000000'] }),
    }]))
    const [dgm] = diagrams(await d.slide())
    expect(textsOf(dgm)).toEqual(texts)
    expect(shapesOf(dgm).flatMap((s) => (s.text ? [s.text.paras[0].runs[0].color] : []))).toEqual(['#000000', '#00ff00', '#ffffff', '#ffffff'])
  })

  test('a list of several colors: repeated, gone through and back, or spread over the label\'s shapes', async () => {
    const through = async (meth: string) => {
      const names = ['a', 'b', 'c', 'd', 'e']
      const d = await open(deck([{
        drawing: drawing(names.map((t, i) => node(t, i * 95250)).join('')),
        data: data('rDr1', names.map((t, i) => [t, 'node1', i, 5])),
        colors: colors({ node1: [meth, '000000', '808080', 'ffffff'] }),
      }]))
      return shapesOf(diagrams(await d.slide())[0]).flatMap((s) => (s.text ? [s.text.paras[0].runs[0].color] : []))
    }
    const [k, g, w] = ['#000000', '#808080', '#ffffff']
    expect(await through('repeat')).toEqual([k, g, w, k, g])
    expect(await through('cycle')).toEqual([k, g, w, g, k])
    expect(await through('span')).toEqual([k, '#404040', g, '#c0c0c0', w])
    // (which is what a list says that names no way)
    expect(await through('')).toEqual(await through('span'))
  })

  const many = (n: number) => drawing(Array.from({ length: n }, (_, i) => node(`s${i}`, i)).join(''))
  const nested = (depth: number) => drawing('<dsp:grpSp><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>'.repeat(depth) + node('deep', 0) + '</dsp:grpSp>'.repeat(depth))
  const cases: [string, One][] = [
    ['data that names no drawing (PowerPoint 2007)', { data: data() }],
    ['a relationship that is not there', { data: data('rNone') }],
    ['a relationship that is no drawing', { data: data('rDm1') }],
    ['a drawing outside the package', { rel: ['rDr1', DRAWING, 'https://example.com/drawing.xml', true] }],
    ['a target above the package', { rel: ['rDr1', DRAWING, '../../../../etc/drawing.xml'] }],
    ['a part that is not there', { drawing: null }],
    ['a part that is not XML', { drawing: 'not a drawing' }],
    ['a part nested past the reader\'s limit', { drawing: nested(5000) }],
    ['damaged data', { data: '<dgm:dataModel' }],
    ['a drawing of no shape', { drawing: drawing('') }],
    ['too many shapes', { drawing: many(2001) }],
    ['shapes too deep in groups', { drawing: nested(40) }],
    ['a part too large', { drawing: drawing(node('x', 0)) + `<!--${'x'.repeat(4 << 20)}-->` }],
  ]
  for (const [name, one] of cases) {
    test(`keeps the placeholder: ${name}`, async () => {
      const m = await (await open(deck([one]))).slide()
      expect(diagrams(m)).toEqual([])
      expect(placeholders(m)).toEqual(['SmartArt'])
      expect(m.els.some((e) => e.t === 'shape' && e.top === 2)).toBe(true)
    })
  }

  test('a diagram in its own drawing is not followed', async () => {
    const self = frame(9, DGM, relIds('rDm1')).replaceAll('p:', 'dsp:')
    const m = await (await open(deck([{ drawing: drawing(node('once', 0) + self), rels: [['rDm1', 'diagramData', 'data1.xml'], ['rDr1', DRAWING, 'drawing1.xml']] }]))).slide()
    expect(textsOf(diagrams(m)[0])).toEqual(['once'])
    expect(diagrams(m)[0].els.every((e) => e.t === 'shape')).toBe(true)
  })

  test('many frames on one large drawing stop at the slide\'s budget', async () => {
    const d = deck([{ drawing: many(1000) }])
    for (let id = 10; id < 30; id++) d.els.push([id, dgmFrame(id, 'rDm1')])
    const m = await (await open(d)).slide()
    expect(diagrams(m).length).toBe(5)
    expect(placeholders(m).length).toBe(16)
  })

  test('its parts come out of a save unchanged: after another edit, a move, delete and undo, duplicates', async () => {
    const d = await open(deck([{}, {}]))
    const was = await d.parts(d.blob)
    const dgm = Object.keys(was).filter((p) => p.startsWith('ppt/diagrams/'))
    const unchanged = async () => {
      const blob = await d.save()
      await assertPackageClosed(blob, d.blob)
      const now = await d.parts(blob)
      for (const p of dgm) expect(now[p]).toBe(was[p])
      return now
    }
    await d.ops({ op: 'fill', top: 2, color: '#ff0000' })
    await unchanged()
    const box = diagrams(await d.slide())[0].box
    const moved = await d.ops({ op: 'xfrm', top: 3, box: { ...box, x: box.x + 30 } })
    expect(diagrams(moved)[0].box.x).toBeCloseTo(box.x + 30, 3)
    expect((await unchanged())['ppt/slides/slide1.xml']).not.toContain('drawnAt')
    await d.ops({ op: 'delete', top: 3 })
    await d.engine.call('pptx.undo', [])
    expect(diagrams(await d.slide()).length).toBe(2)
    await unchanged()
    const copied = await d.ops({ op: 'duplicate', top: 3 })
    expect(diagrams(copied).map(textsOf)).toEqual([['n1'], ['n2'], ['n1']])
    await unchanged()
    await d.engine.call('pptx.slides', [{ op: 'duplicate', index: 0 }])
    expect(diagrams(await d.slide(1)).map(textsOf)).toEqual([['n1'], ['n2'], ['n1']])
    await unchanged()
    // and the saved file draws them again
    const again = await open(await d.save())
    expect(diagrams(await again.slide(1)).map(textsOf)).toEqual([['n1'], ['n2'], ['n1']])
  })

  test('resized, the drawing is fitted into the frame, and the saved file says the same', async () => {
    const d = await open(deck([{}]))
    const first = diagrams(await d.slide())[0]
    expect(fitDiagram(first)).toEqual({ x: 0, y: 0, k: 1 })
    const half = { ...first.box, w: first.box.w / 2, h: first.box.h }
    const resized = diagrams(await d.ops({ op: 'xfrm', top: 3, box: half }))[0]
    // drawn for the size it had, fitted with its proportions, centred
    expect([resized.w, resized.h]).toEqual([first.w, first.h])
    expect(fitDiagram(resized).k).toBeCloseTo(0.5, 3)
    expect(fitDiagram(resized).y).toBeCloseTo(first.box.h / 4, 2)
    // a second resize keeps the size the drawing was made for
    const twice = diagrams(await d.ops({ op: 'xfrm', top: 3, box: { ...half, w: first.box.w * 2, h: first.box.h * 2 } }))[0]
    expect([twice.w, twice.h]).toEqual([first.w, first.h])
    expect(fitDiagram(twice).k).toBeCloseTo(2, 3)
    const saved = await d.save()
    const xml = (await d.parts(saved))['ppt/slides/slide1.xml']
    expect(xml.match(/drawnAt/g)!.length).toBe(1)
    expect(xml).toMatch(/<p:nvPr><p:extLst><p:ext uri="\{[0-9A-F-]+\}"><oe:drawnAt xmlns:oe="[^"]+" cx="1000000" cy="400000" drawing="[0-9a-f]{16}"\/><\/p:ext><\/p:extLst><\/p:nvPr>/)
    expect(diagrams(await (await open(saved)).slide())[0]).toEqual(twice)
    // another drawing (laid out anew by PowerPoint) is drawn at the frame's own size
    const other = await unzipBlob(saved)
    other['ppt/diagrams/drawing1.xml'] = new TextEncoder().encode(drawing(node('anew', 0)))
    const { writeZip } = await import('../src/core/zipwrite')
    const anew = diagrams(await (await open(await writeZip(new Map(Object.entries(other))))).slide())[0]
    expect([anew.w, anew.h]).toEqual([anew.box.w, anew.box.h])
    // and undo takes the note back
    await d.engine.call('pptx.undo', [])
    await d.engine.call('pptx.undo', [])
    expect((await d.parts())['ppt/slides/slide1.xml']).not.toContain('drawnAt')
  })

  test('its text is in the text of the slide, and it is drawn in a PDF', async () => {
    const d = await open(deck([{ drawing: drawing(node('Al', 0)) }]))
    const m = await d.slide()
    expect(slidesToText([m])).toContain('Al')
    const warnings: string[] = []
    const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
    const page = await slidePage(m, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null, defaultFont: 'Test Em', onWarning: (w) => warnings.push(w) })
    expect(warnings.filter((w) => w.includes('SmartArt'))).toEqual([])
    expect(JSON.stringify(page.items)).toContain('"text":"Al"')
  })
})

// ---------------------------------------------------------------- rooms

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
type Copy = { client: DocumentClient; collab: Collab }
async function join(hub: CollabHub, src: Blob, name: string, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
  return { client, collab }
}
async function settle(cs: Copy[]) {
  for (let i = 0; i < 400; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

describe('pptx: a diagram in a room', () => {
  test('resized, the copies, the snapshot and the compacted history draw and save the same', async () => {
    const upload = await buildDeck(deck([{}]))
    const hub = new CollabHub()
    const a = await join(hub, upload, 'Ann')
    const b = await join(hub, upload, 'Bo')
    const box = diagrams((await a.client.call('pptx.slide', 0)) as SlideModel)[0].box
    await a.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: 3, box: { ...box, w: box.w / 2 } }])
    await b.client.call('pptx.shapes', 0, [{ op: 'duplicate', top: 3 }])
    await settle([a, b])
    const server = await DocumentClient.open(upload, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const file = (await server.call('save')) as Blob
    hub.snapshot('r', snap)
    const j = await join(hub, file, 'Joe', snap.seq)
    const copies = [a, b, j]
    await settle(copies)
    expect(new Set(await Promise.all(copies.map((c) => c.client.direct('collab.digest')))).size).toBe(1)
    const models = await Promise.all(copies.map(async (c) => diagrams((await c.client.call('pptx.slide', 0)) as SlideModel)))
    expect(models[0].length).toBe(2)
    for (const m of models.slice(1)) expect(m).toEqual(models[0])
    const saved = await Promise.all(copies.map(async (c) => unzipBlob((await c.client.call('save')) as Blob)))
    for (const f of saved.slice(1)) expect(f).toEqual(saved[0])
    for (const c of copies) c.collab.close()
  })
})

// ---------------------------------------------------------------- what is read

/** how often each diagram part is read while `run` goes, by its kind */
async function readsOf(run: () => Promise<unknown>) {
  const reads = spyOn(ZipArchive.prototype, 'stream')
  try {
    await run()
    const out: Record<string, number> = {}
    for (const [path] of reads.mock.calls) {
      const kind = /diagrams\/([a-z]+)/.exec(path)?.[1]
      if (kind) out[kind] = (out[kind] ?? 0) + 1
    }
    return out
  } finally {
    reads.mockRestore()
  }
}
const listed = colors({ node1: ['repeat', '000000'] })
const padded = (xml: string) => `${xml}<!--${'x'.repeat(1 << 20)}-->`
const thousand = drawing(Array.from({ length: 1000 }, (_, i) => node(`s${i}`, i)).join(''))

describe('what is read of the diagrams\' parts', () => {
  test('a point given a style of its own keeps the reference of the drawing', async () => {
    const styled = (xml: string, id: string) => xml.replace(new RegExp(`(<dgm:pt modelId="\\{${id}\\}".*?)</dgm:pt>`), '$1<dgm:style><a:fontRef idx="minor"/></dgm:style></dgm:pt>')
    const d = await open(deck([{ drawing: drawing(node('a', 0) + node('b', 95250)), data: styled(data('rDr1', [['a', 'node1'], ['b', 'node1']]), 'b'), colors: listed }]))
    expect(shapesOf(diagrams(await d.slide())[0]).flatMap((s) => (s.text ? [s.text.paras[0].runs[0].color] : []))).toEqual(['#000000', '#ffffff'])
  })

  test('each once on a slide, however many frames name it', async () => {
    const one = deck([{ colors: listed }])
    for (let id = 10; id < 60; id++) one.els.push([id, dgmFrame(id, 'rDm1', 'rCs1')])
    const d = await open(one)
    let m!: SlideModel
    expect(await readsOf(async () => (m = await d.slide()))).toEqual({ data: 1, drawing: 1, colors: 1 })
    expect(diagrams(m).length).toBe(51)
  })

  test('nothing for a place the slide\'s budget refuses', async () => {
    const d = await open(deck(Array.from({ length: 12 }, () => ({ drawing: thousand, colors: listed }))))
    let m!: SlideModel
    expect(await readsOf(async () => (m = await d.slide()))).toEqual({ data: 5, drawing: 5, colors: 5 })
    expect(placeholders(m).length).toBe(7)
  })

  test('many large parts, up to what a slide may read in all', async () => {
    const d = await open(deck(Array.from({ length: 40 }, () => ({ colors: padded(listed) }))))
    let m!: SlideModel
    const reads = await readsOf(async () => (m = await d.slide()))
    expect(reads.colors).toBe(31)
    // (those past it are drawn without their colors)
    expect(diagrams(m).length).toBe(40)
  })

  test('in a document, what its places show: not every part a relationship names', async () => {
    const files: Record<string, string> = {}
    let rels = ''
    const part = (id: string, kind: string, type: string, i: number, xml: string) => {
      files[`word/diagrams/${kind}${i}.xml`] = xml
      rels += rel(id, type, `diagrams/${kind}${i}.xml`)
    }
    for (let i = 0; i < 30; i++) {
      part(`m${i}`, 'data', 'diagramData', i, data(`r${i}`))
      part(`r${i}`, 'drawing', DRAWING, i, thousand)
      part(`c${i}`, 'colors', 'diagramColors', i, listed)
      // (and one no frame names)
      part(`u${i}`, 'colors', 'diagramColors', 100 + i, listed)
    }
    const body = Array.from({ length: 30 }, (_, i) => inline(`m${i}`, 1000000, 400000, `c${i}`)).join('')
    const file = await bareDocx(body + body, { rels, files })
    let blocks: Block[] = []
    // (20,000 shapes are 20 places of these)
    expect(await readsOf(async () => (blocks = (await readDoc(file)).input.blocks))).toEqual({ data: 20, drawing: 20, colors: 20 })
    expect(objects(blocks).filter((s) => s.diagram).length).toBe(20)
  })
})

// ---------------------------------------------------------------- entries that say less than they hold

/** `file`, its ZIP directory saying that `part` unpacks to `size` bytes */
async function saying(file: Blob, part: string, size: number): Promise<Blob> {
  const bytes = new Uint8Array(await file.arrayBuffer())
  const dv = new DataView(bytes.buffer)
  let found = 0
  for (let i = 0; i + 46 < bytes.length; i++) {
    if (dv.getUint32(i, true) !== 0x02014b50) continue
    if (new TextDecoder().decode(bytes.subarray(i + 46, i + 46 + dv.getUint16(i + 28, true))) !== part) continue
    dv.setUint32(i + 24, size, true)
    found++
  }
  expect(found).toBe(1)
  return new Blob([bytes])
}

describe('a diagram part whose ZIP entry says it is small', () => {
  const over = (xml: string, mb: number) => `${xml}<!--${'x'.repeat(mb << 20)}-->`
  const named = data('rDr1', [['Al', 'node1']])
  const listed = colors({ node1: ['repeat', '000000'] })
  const cases: [string, One, boolean][] = [
    ['drawing', { drawing: over(drawing(node('Al', 0)), 5), data: named, colors: listed }, false],
    ['data', { drawing: drawing(node('Al', 0)), data: over(named, 9), colors: listed }, false],
    ['colors', { drawing: drawing(node('Al', 0)), data: named, colors: over(listed, 5) }, true],
  ]
  for (const [kind, one, drawn] of cases) {
    test(`is held to the limit of what it holds: ${kind}`, async () => {
      const file = await saying(await buildDeck(deck([one])), `ppt/diagrams/${kind}1.xml`, 1000)
      const [dgm] = diagrams(await (await open(file)).slide())
      expect(!!dgm).toBe(drawn)
      // (drawn without its colors)
      if (dgm) expect(shapesOf(dgm).find((s) => s.text)!.text!.paras[0].runs[0].color).toBe('#ffffff')
    })
  }

  test('is charged for what it holds by the budget of its places', async () => {
    const file = await docx(inline('rDm').repeat(100), over(drawing(node('Wd', 0)), 1))
    const { input } = await readDoc(await saying(file, 'word/diagrams/drawing1.xml', 1000))
    expect(objects(input.blocks).filter((s) => s.diagram).length).toBe(31)
  })

  test('is charged for what was unpacked before it failed', async () => {
    let read = 0
    // (3 MB, then an error)
    const damaged = () => {
      let sent = false
      read++
      return new ReadableStream<Uint8Array>({ pull: (c) => (sent ? c.error(new Error('damaged')) : ((sent = true), c.enqueue(new Uint8Array(3 << 20)))) })
    }
    const pkg = { has: () => true, changed: () => undefined, zip: { get: () => ({ size: 1000 }), stream: async () => damaged() } }
    const parts = new DiagramParts(pkg as unknown as OpcPackage)
    const warn = spyOn(console, 'warn').mockImplementation(() => {})
    for (let i = 0; i < 100; i++) expect(await parts.drawing(new Map(), `data${i}.xml`)).toBeUndefined()
    expect(warn.mock.calls.length).toBe(read)
    warn.mockRestore()
    expect(read).toBeLessThan(15)
  })
})

// ---------------------------------------------------------------- documents

async function readDoc(blob: Blob) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return { pkg, input: await readDocx(doc) }
}
type Shape = Extract<Inline, { t: 'shape' }>
const objects = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'p' ? b.runs.filter((r): r is Shape => r.t === 'shape') : []))

describe('docx: SmartArt from its saved drawing', () => {
  test('has the drawing\'s shapes, and the PDF draws them', async () => {
    const { pkg, input } = await readDoc(await docx(inline('rDm') + inline('rDm')))
    const all = objects(input.blocks)
    expect(all.length).toBe(2)
    for (const x of all) {
      expect(x.label).toBe('Diagram')
      expect(x.diagram!.box).toEqual({ x: 0, y: 0, w: x.diagram!.w, h: x.diagram!.h })
      expect(x.diagram!.w).toBeCloseTo(1000000 / EMU, 6)
      expect(textsOf(x.diagram!)).toEqual(['Wd'])
    }
    const warnings: string[] = []
    const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
    const pages = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (n) => (pkg.has(n) ? new Uint8Array(await (await pkg.blob(n)).arrayBuffer()) : null), onWarning: (w) => warnings.push(w) })
    expect(warnings.filter((w) => w.includes('SmartArt'))).toEqual([])
    const drawn: DrawItem[] = pages[0].items
    expect(JSON.stringify(drawn).match(/"text":"Wd"/g)!.length).toBe(2)
  })

  test('in the colors of the frame\'s colors part', async () => {
    const file = await docx(`<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1000000" cy="400000"/><wp:docPr id="1" name="d"/><a:graphic><a:graphicData uri="${DGM}">${relIds('rDm', 'rCs')}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`, drawing(node('Wd', 0)), false, {
      data: data('rDr', [['Wd', 'node1']]),
      colors: colors({ node1: ['repeat', '000000'] }),
    })
    const [shape] = objects((await readDoc(file)).input.blocks)
    const text = shape.diagram!.els.find((e) => e.t === 'shape' && e.text) as Extract<SlideEl, { t: 'shape' }>
    expect(text.text!.paras[0].runs[0].color).toBe('#000000')
  })

  test('many places on one large drawing stop at a budget of its size, in the body and in a header', async () => {
    const large = drawing(node('Wd', 0)) + `<!--${'x'.repeat(1 << 20)}-->`
    const { input } = await readDoc(await docx(inline('rDm').repeat(100), large))
    const shapes = objects(input.blocks)
    expect(shapes.length).toBe(100)
    // (32 MB of drawings; the places after them keep their label)
    expect(shapes.filter((s) => s.diagram).length).toBe(31)
    expect(shapes.every((s) => s.label === 'Diagram')).toBe(true)
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await docx('<w:p/>', large, 100))))
    const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
    for (let i = 0; i < 2; i++) expect(objects((await doc.headerFooter('rH'))!).filter((s) => s.diagram).length).toBe(31)
  })

  test('in a header, by the header\'s own relationships', async () => {
    const { input } = await readDoc(await docx('<w:p/>', undefined, true))
    const blocks = await input.hf('rH')
    expect(textsOf(objects(blocks!)[0].diagram!)).toEqual(['Wd'])
  })

  test('without its drawing keeps its label', async () => {
    const { input } = await readDoc(await docx(inline('rDm'), null))
    expect(objects(input.blocks)[0]).toMatchObject({ label: 'Diagram' })
    expect(objects(input.blocks)[0].diagram).toBeUndefined()
  })

  test('its parts and its place come out of a save unchanged, after typing beside it', async () => {
    const file = await docx('<w:p><w:r><w:t>before</w:t></w:r></w:p>' + inline('rDm'))
    const engine = new Engine(() => {})
    await engine.open(file, { name: 'd.docx' })
    await engine.call('docx.start', [])
    const saved = await unzipBlob((await engine.call('save', [])) as Blob)
    const was = await unzipBlob(file)
    for (const p of Object.keys(was).filter((p) => p.startsWith('word/diagrams/'))) expect(saved[p]).toEqual(was[p])
  })
})

// ---------------------------------------------------------------- documents, edited

// (a picture's size is read by the browser's Image, which the tests do not have)
if (!('Image' in globalThis)) {
  ;(globalThis as Record<string, unknown>).Image = class {
    naturalWidth = 1
    naturalHeight = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
}

async function editorOn(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const editor = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor, st })
  return { client, st, editor }
}

describe('docx: a diagram after edits that add relationships', () => {
  const body = '<w:p><w:r><w:t>plain words</w:t></w:r></w:p>' + inline('rDm').replace('<w:p><w:r>', '<w:p><w:r><w:t>ab</w:t></w:r><w:r>') + '<w:p/>'
  const paraWith = (st: DocState, text: string) => st.blocks.findIndex((b) => b.t === 'p' && b.runs.some((r) => r.t === 'text' && r.text.includes(text)))
  const at = (bi: number, o: number, n = 0) => ({ a: { pa: String(bi), o }, f: { pa: String(bi), o: o + n } })
  /** a link, the document's first list and a picture, then edits of the paragraph that holds the diagram */
  async function edits({ editor, st }: Awaited<ReturnType<typeof editorOn>>) {
    const plain = paraWith(st, 'plain')
    await editor.setLink('example.com/a', at(plain, 0, 5))
    editor.input.lastSel = at(plain, 0)
    editor.toggleList('bullet')
    await sleep(50)
    await editor.insertImages([new File([Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10)], 'p.png', { type: 'image/png' })], at(plain, plen((st.blocks[plain] as { runs: RRun[] }).runs)))
    await sleep(50)
    const holds = paraWith(st, 'ab')
    opInsert(editor, at(holds, 1), 'X')
    editor.input.lastSel = at(holds, 1)
    editor.toggleList('bullet')
    await sleep(100)
  }
  const drawnIn = (st: DocState) => objects(st.blocks).map((s) => !!s.diagram)

  test('stays drawn for one editor', async () => {
    const a = await editorOn(await docx(body))
    await edits(a)
    expect(a.st.blocks.some((b) => b.t === 'p' && b.lst === 'bullet')).toBe(true)
    expect(drawnIn(a.st)).toEqual([true])
  })

  test('stays drawn in a room: for a peer, for one who joins later, and from a snapshot', async () => {
    const hub = new CollabHub()
    const file = await docx(body)
    const inRoom = async (src: Blob, name: string, base = 0) => {
      const e = await editorOn(src)
      const collab = startCollab(e.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base })
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
      return { ...e, collab }
    }
    const a = await inRoom(file, 'Ann')
    const b = await inRoom(file, 'Bob')
    await settle([a, b])
    await edits(a)
    await settle([a, b])
    const late = await inRoom(file, 'Joe')
    await settle([a, b, late])
    // (and the peer edits it)
    opInsert(b.editor, at(paraWith(b.st, 'b'), 0), 'Y')
    await settle([a, b, late])
    const server = await DocumentClient.open(file, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    hub.snapshot('r', snap)
    const after = await inRoom(file, 'Kim', snap.seq)
    await settle([a, b, late, after])
    for (const c of [a, b, late, after]) expect(drawnIn(c.st)).toEqual([true])
    for (const c of [a, b, late, after]) c.collab.close()
  })
})
