/**
 * Presentations PowerPoint would offer to repair (#1215 #1216 #1217 #1218 #1220), and comments written again (#1219):
 * what an Undo gives back, what stays of a deleted slide, what the converters write, what a comment keeps.
 */
import { describe, expect, spyOn, test } from 'bun:test'
import type { DocComment } from '../src/core/comments'
import { geomXml } from '../src/core/legacy/art/geometry'
import { Props } from '../src/core/legacy/art/props'
import { convertFlatOdf } from '../src/core/legacy'
import { OpcPackage } from '../src/core/opc'
import type { PresentationMeta, ShapeOp, SlideModel, SlideOp } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeZip, type PartData } from '../src/core/zipwrite'
import { unzipBlob } from './package-closed'
import { buildDeck, fullDeck, relsXml, slideXml, sp } from './pptx-delete-deck'
import { assertPresentationValid, presentationProblems } from './pptx-valid'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PML = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const PNG = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 10, 73, 68, 65, 84, 120, 156, 99, 0, 1, 0, 0, 5, 0, 1, 13, 10, 45, 180, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130])
type Clip = Extract<ShapeOp, { op: 'paste' }>['clip']
const sampleFile = `${import.meta.dir}/../playground/public/samples/sample.pptx`

/** the sample deck with parts written over or added; `patch`: texts of parts made from what they are */
async function deck(parts: Record<string, string>, patch: Record<string, (xml: string) => string> = {}): Promise<Blob> {
  const base = await ZipArchive.open(new BlobSource(Bun.file(sampleFile) as unknown as Blob))
  const out = new Map<string, PartData>()
  for (const e of base.list()) if (!e.name.endsWith('/')) out.set(e.name, await base.bytes(e.name))
  for (const [path, f] of Object.entries(patch)) out.set(path, f(await base.text(path)))
  for (const [path, xml] of Object.entries(parts)) out.set(path, xml)
  return writeZip(out)
}

async function open(file?: Blob) {
  file ??= new Blob([await Bun.file(sampleFile).arrayBuffer()])
  const engine = new Engine(() => {})
  const info = await engine.open(file, { name: 'a.pptx' })
  const meta = info.pptx!
  const d = {
    engine,
    file,
    meta,
    model: async (i: number) => (await engine.call('pptx.slide', [i])) as SlideModel,
    slides: async (op: SlideOp) => Object.assign(meta, (await engine.call('pptx.slides', [op])) as PresentationMeta),
    shapes: (i: number, ...ops: ShapeOp[]) => engine.call('pptx.shapes', [i, ops]) as Promise<SlideModel>,
    /** a picture as the view puts it in: its relationship first, then the shape */
    picture: async (i: number, nth = 0) => {
      const rid = (await engine.call('pptx.image', [i, (nth ? new Uint8Array([...PNG, nth]) : PNG.slice()).buffer, 'png'])) as string
      return d.shapes(i, { op: 'insert', kind: 'image', box: { x: 10, y: 10, w: 40, h: 40 }, rid })
    },
    undo: async (redo = false) => {
      const r = (await engine.call('pptx.undo', [redo])) as { meta?: PresentationMeta } | null
      if (r?.meta) Object.assign(meta, r.meta)
      return r
    },
    save: async () => (await engine.call('save', [])) as Blob,
    texts: async () => Object.fromEntries(Object.entries(await unzipBlob(await d.save())).map(([k, v]) => [k, new TextDecoder().decode(v)])),
  }
  return d
}

describe('#1215: Undo and Redo of steps of the list of slides', () => {
  const steps: [string, SlideOp][] = [
    ['a new slide', { op: 'add', after: 0 }],
    ['a duplicated slide', { op: 'duplicate', index: 0 }],
  ]
  for (const [what, op] of steps) {
    test(`${what} and the picture put on it come back whole`, async () => {
      const d = await open()
      await d.slides(op)
      await d.picture(1)
      const had = await d.texts()
      await d.undo()
      await d.undo()
      await assertPresentationValid(await d.save(), d.file)
      expect(Object.keys(await d.texts()).filter((p) => p.startsWith('ppt/media/image-'))).toEqual([])
      await d.undo(true)
      await d.undo(true)
      await assertPresentationValid(await d.save(), d.file)
      const now = await d.texts()
      expect(Object.keys(now).sort()).toEqual(Object.keys(had).sort())
      expect(now['[Content_Types].xml']).toContain('Extension="png"')
      expect((await d.model(1)).els.some((e) => e.t === 'pic')).toBe(true)
    })
  }

  test('a picture put on a slide after another layout was chosen stays with it', async () => {
    const d = await open()
    await d.slides({ op: 'add', after: 0, layout: 'title' })
    const { layouts, current } = (await d.engine.call('pptx.layouts', [1])) as { layouts: { path: string }[]; current: string }
    await d.shapes(1, { op: 'layout', layout: layouts.find((l) => l.path !== current)!.path })
    await d.picture(1)
    await d.undo()
    await d.undo()
    await d.undo(true)
    await d.undo(true)
    await assertPresentationValid(await d.save(), d.file)
  })

  test('a chart pasted on a duplicated slide is still there', async () => {
    const from = await open(await buildDeck(fullDeck()))
    const clip = (await from.engine.call('pptx.copy', [0, [5]])) as Clip
    const d = await open()
    await d.slides({ op: 'duplicate', index: 0 })
    await d.shapes(1, { op: 'paste', clip })
    const charts = async () => (await d.model(1)).els.filter((e) => e.t === 'chart' || e.t === 'placeholder').length
    expect(await charts()).toBe(1)
    await d.undo()
    await d.undo()
    await d.undo(true)
    await d.undo(true)
    await assertPresentationValid(await d.save(), d.file)
    expect(await charts()).toBe(1)
  })

  test('a PNG put in after another slide was deleted keeps its content type', async () => {
    const d = await open(await deck({}, { '[Content_Types].xml': (x) => x.replace(/<Default Extension="png"[^>]*\/>/, '') }))
    const was = (await d.texts())['[Content_Types].xml']
    expect(was).not.toContain('Extension="png"')
    await d.slides({ op: 'delete', index: 1 })
    await d.picture(0)
    await d.undo()
    await d.undo()
    await d.undo(true)
    await d.undo(true)
    await assertPresentationValid(await d.save(), d.file)
  })

  test('the relationships of the deck are not read again for each picture of a slide that goes', async () => {
    const reads: number[] = []
    for (const pictures of [2, 22]) {
      const d = await open()
      for (let i = 1; i <= pictures; i++) await d.picture(1, i)
      await d.slides({ op: 'delete', index: 1 })
      await d.undo()
      const text = spyOn(OpcPackage.prototype, 'text')
      try {
        await d.undo(true)
        reads.push(text.mock.calls.filter(([path]) => path.endsWith('.rels')).length)
      } finally {
        text.mockRestore()
      }
    }
    expect(reads[0]).toBeGreaterThan(0)
    expect(reads[1]).toBeLessThan(reads[0] + 10)
  })

  test('with nothing else written since, Undo gives back the parts byte for byte', async () => {
    const d = await open()
    const was = await d.texts()
    await d.slides({ op: 'duplicate', index: 0 })
    await d.slides({ op: 'delete', index: 2 })
    await d.undo()
    await d.undo()
    expect(await d.texts()).toEqual(was)
  })
})

/**
 * The sample deck, slide 1 with a link to slide 2 on a run, on a shape and on the text of a second box; a custom show
 * and the outline view name the slides
 */
async function linkDeck() {
  const jump = '<a:hlinkClick r:id="rIdJ" action="ppaction://hlinksldjump"/>'
  const button = `<p:sp><p:nvSpPr><p:cNvPr id="4" name="b">${jump}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="actionButtonForwardNext"><a:avLst/></a:prstGeom></p:spPr></p:sp>`
  return deck(
    {
      'ppt/slides/slide1.xml': slideXml(sp(2, 'See the details slide', jump) + sp(3, 'Questions') + button),
      'ppt/slides/_rels/slide1.xml.rels': relsXml([
        ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
        ['rIdJ', 'slide', 'slide2.xml'],
      ]),
      'ppt/viewProps.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${PML}"><p:outlineViewPr><p:cViewPr><p:scale><a:sx n="33" d="100"/><a:sy n="33" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr><p:sldLst><p:sld r:id="rId1" collapse="1"/><p:sld r:id="rId2" collapse="1"/></p:sldLst></p:outlineViewPr></p:viewPr>`,
    },
    {
      'ppt/presentation.xml': (x) => x.replace(/<p:sldSz[^>]*\/>(\s*<p:notesSz[^>]*\/>)?/, (m) => `${m}<p:custShowLst><p:custShow name="Short" id="0"><p:sldLst><p:sld r:id="${slideRid(x, 1)}"/></p:sldLst></p:custShow></p:custShowLst>`),
    },
  )
}
const slideRid = (presentation: string, i: number) => [...presentation.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)][i][1]

/** `linkDeck`, with the outline view's entries naming the slides by relationships of its own */
async function outlineDeck() {
  const file = await linkDeck()
  const zip = await ZipArchive.open(new BlobSource(file))
  const out = new Map<string, PartData>()
  for (const e of zip.list()) out.set(e.name, await zip.bytes(e.name))
  out.set('ppt/_rels/viewProps.xml.rels', relsXml([['rId1', 'slide', 'slides/slide1.xml'], ['rId2', 'slide', 'slides/slide2.xml']]))
  return writeZip(out)
}

describe('#1216, #1220: a deleted slide is named nowhere', () => {
  const typeInto = async (d: Awaited<ReturnType<typeof open>>, sid: number) => {
    const model = await d.model(0)
    const e = model.els.find((x) => x.t === 'shape' && x.sid === sid) as Extract<SlideModel['els'][number], { t: 'shape' }>
    const paras = e.text!.paras.map((p, k) => ({ k, runs: p.runs.map((r, j) => ({ src: r.src, text: r.text + (j === 0 && k === 0 ? 'x' : '') })) }))
    await d.engine.call('pptx.setText', [0, sid, paras, undefined, true])
  }

  for (const [what, first] of [['the text with the link', 2], ['another text', 3]] as const) {
    test(`a link taken off stays off when ${what} is edited again`, async () => {
      const d = await open(await outlineDeck())
      await typeInto(d, first)
      await d.slides({ op: 'delete', index: 1 })
      await typeInto(d, 2)
      await assertPresentationValid(await d.save(), d.file)
      expect((await d.texts())['ppt/slides/slide1.xml']).not.toContain('hlinkClick')
    })
  }

  test('nor from the text templates of a copy that typed before, after a later edit of the paragraphs', async () => {
    const d = await open(await outlineDeck())
    await typeInto(d, 2)
    const xml = ((await d.engine.call('pptx.slide', [0])) as SlideModel) && (await d.texts())['ppt/slides/slide1.xml']
    const para = /<a:p>[\s\S]*?<\/a:p>/.exec(xml)![0]
    await d.slides({ op: 'delete', index: 1 })
    // (as a collaborator's edit made before the deletion brings it)
    const pres = (d.engine as unknown as { pptx: { setTextXml(i: number, sid: number, xml: string[]): Promise<unknown> } }).pptx
    await pres.setTextXml(0, 2, [para])
    await assertPresentationValid(await d.save(), d.file)
  })

  test('the outline view, a custom show and the links of shapes go with the slide, and Undo brings them back', async () => {
    const d = await open(await outlineDeck())
    const was = await d.texts()
    await d.slides({ op: 'delete', index: 1 })
    await assertPresentationValid(await d.save(), d.file)
    const now = await d.texts()
    expect(now['ppt/viewProps.xml']).toContain('<p:sld r:id="rId1" collapse="1"/></p:sldLst>')
    expect(now['ppt/presentation.xml']).not.toMatch(/<p:sld r:id/)
    expect(now['ppt/slides/slide1.xml']).not.toContain('hlink')
    await d.undo()
    expect(await d.texts()).toEqual(was)
    await assertPresentationValid(await d.save(), d.file)
    await d.undo(true)
    expect(await d.texts()).toEqual(now)
  })

  test('a link pasted to a copy of a slide that Undo takes away again is not saved, and comes back with Redo', async () => {
    const d = await open(await outlineDeck())
    const clip = (await d.engine.call('pptx.copy', [0, [2]])) as Clip
    await d.slides({ op: 'duplicate', index: 1 })
    // the link of the pasted box leads to the copy (which reads as the slide copied does)
    ;(clip.rels.rIdJ as { slide: string }).slide = d.meta.slides[2].path
    await d.shapes(0, { op: 'paste', clip })
    expect((await d.texts())['ppt/slides/_rels/slide1.xml.rels']).toContain(d.meta.slides[2].path.slice(11))
    await d.undo()
    await d.undo()
    await assertPresentationValid(await d.save(), d.file)
    await d.undo(true)
    await d.undo(true)
    await assertPresentationValid(await d.save(), d.file)
  })
})

describe('#1217, #1218: what the converters write of a shape', () => {
  test('every shape type of the binary formats has a preset with all of its adjust values or none', async () => {
    const bad: string[] = []
    for (let spt = 0; spt <= 202; spt++) {
      for (const stored of [[], [0], [1], [0, 1]]) {
        const props = new Props(new Map(stored.map((i) => [0x0147 + i, { value: 5400 }])))
        const xml = `<p:sp xmlns:p="${PML}" xmlns:a="${A}"><p:spPr>${geomXml(spt, props, 200, 100, true)}</p:spPr></p:sp>`
        const z = { '[Content_Types].xml': new Uint8Array(), 'ppt/presentation.xml': new TextEncoder().encode('<p/>'), 'ppt/x.xml': new TextEncoder().encode(xml) }
        bad.push(...presentationProblems(z).filter((p) => /preset|adjust|given/.test(p)).map((p) => `${spt} [${stored}]: ${p}`))
      }
    }
    expect(bad).toEqual([])
  })

  const fodp = (body: string) =>
    `<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.presentation"><office:body><office:presentation><draw:page>${body}</draw:page></office:presentation></office:body></office:document>`
  const at = 'svg:x1="1cm" svg:y1="1cm" svg:x2="5cm" svg:y2="4cm"'

  test('a long path of a connector is not looked through again and again', async () => {
    const connector = (d: string) =>
      new TextEncoder().encode(
        `<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.presentation"><office:body><office:presentation><draw:page><draw:connector svg:x1="1cm" svg:y1="1cm" svg:x2="5cm" svg:y2="4cm" svg:d="${d}"/></draw:page></office:presentation></office:body></office:document>`,
      )
    const began = performance.now()
    await convertFlatOdf(connector(`M1 1${' '.repeat(64_000)}c`))
    // (9 s where the pattern of a straight piece was tried on it)
    expect(performance.now() - began).toBeLessThan(2500)
  })

  test('a connector of OpenDocument with a route of its own is no connector with a path; a straight one stays a line', async () => {
    const body =
      `<draw:connector ${at} draw:type="standard" svg:d="M1000 1000h2000v3000h2000"/>` +
      `<draw:connector ${at} draw:type="curve" svg:d="M1000 1000c2000 0 2000 3000 4000 3000"/>` +
      `<draw:connector ${at} draw:type="line" svg:d="M1000 1000 5000 4000"/>` +
      `<draw:custom-shape svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><draw:enhanced-geometry draw:type="ooxml-nothingOfThisName"/></draw:custom-shape>`
    const out = await convertFlatOdf(new TextEncoder().encode(fodp(body)))
    const saved = out.file
    const slide = new TextDecoder().decode((await unzipBlob(saved))['ppt/slides/slide1.xml'])
    expect([...slide.matchAll(/<p:(sp|cxnSp)>/g)].map((m) => m[1])).toEqual(['sp', 'sp', 'cxnSp', 'sp'])
    expect(slide).not.toContain('nothingOfThisName')
    await assertPresentationValid(saved)
  })
})

// ---------------------------------------------------------------- comments

const P188 = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main'
const ANN = '{AAAAAAAA-0000-4000-8000-000000000001}'
const BOB = '{AAAAAAAA-0000-4000-8000-000000000002}'
const EVE = '{AAAAAAAA-0000-4000-8000-000000000003}'
const C1 = '{CCCCCCCC-0000-4000-8000-000000000001}'
const C2 = '{CCCCCCCC-0000-4000-8000-000000000002}'
const RE = '{CCCCCCCC-0000-4000-8000-000000000003}'
const REACTIONS = `<p188:extLst><p:ext uri="{reactions}"><p223:reactions xmlns:p223="http://schemas.microsoft.com/office/powerpoint/2022/03/main"><p223:rxn type="👍"><p223:instance time="2026-01-01T00:00:00.000" authorId="${EVE}"/></p223:rxn></p223:reactions></p:ext></p188:extLst>`
const body = (runs: string) => `<p188:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p188:txBody>`
const run = (t: string, attrs = 'lang="de-DE"') => `<a:r><a:rPr ${attrs}/><a:t>${t}</a:t></a:r>`
const SLD = '<pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="1" sldId="256"/></pc:sldMkLst>'
const SHAPE = '<ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="1" sldId="256"/><ac:spMk id="2" creationId="{DDDDDDDD-0000-4000-8000-000000000001}"/></ac:deMkLst>'
const FIRST = `<p188:cm id="${C1}" authorId="${ANN}" created="2026-01-02T03:04:05.000" assignedTo="${BOB}" dueDate="2026-02-01T00:00:00.000" complete="50000" title="To do">${SHAPE}<p188:pos x="10" y="20"/><p188:replyLst><p188:reply id="${RE}" authorId="${BOB}" created="2026-01-02T03:05:00.000">${body(run('Reply one'))}${REACTIONS}</p188:reply></p188:replyLst>${body(run('This is ') + run('VERY IMPORTANT', 'lang="de-DE" b="1"'))}${REACTIONS}</p188:cm>`
const SECOND = `<p188:cm id="${C2}" authorId="${BOB}" created="2026-01-03T00:00:00.000">${SLD}<p188:pos x="100000" y="100000"/>${body(run('Change this text'))}</p188:cm>`

function commentDeck() {
  return deck(
    {
      'ppt/slides/slide1.xml': slideXml(sp(2, 'Text') + sp(3, 'More')),
      'ppt/slides/_rels/slide1.xml.rels': relsXml([
        ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
        ['rIdCm', 'http://schemas.microsoft.com/office/2018/10/relationships/comments', '../comments/modernComment_100_1.xml'],
      ]),
      'ppt/comments/modernComment_100_1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p188:cmLst xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${PML}" xmlns:p188="${P188}">${FIRST}${SECOND}</p188:cmLst>`,
      'ppt/authors.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p188:authorLst xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${PML}" xmlns:p188="${P188}">${[ANN, BOB, EVE].map((id, i) => `<p188:author id="${id}" name="${['Ann', 'Bob', 'Eve'][i]}" initials="${'ABE'[i]}" userId="${['Ann', 'Bob', 'Eve'][i]}" providerId="None"/>`).join('')}</p188:authorLst>`,
    },
    {
      '[Content_Types].xml': (x) =>
        x.replace('</Types>', '<Override PartName="/ppt/comments/modernComment_100_1.xml" ContentType="application/vnd.ms-powerpoint.comments+xml"/><Override PartName="/ppt/authors.xml" ContentType="application/vnd.ms-powerpoint.authors+xml"/></Types>'),
      'ppt/_rels/presentation.xml.rels': (x) => x.replace('</Relationships>', '<Relationship Id="rIdAuthors" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/></Relationships>'),
    },
  )
}

describe('#1219: a comment that was not changed is written as the file has it', () => {
  const written = async (d: Awaited<ReturnType<typeof open>>) => (await d.texts())['ppt/comments/modernComment_100_1.xml']
  const list = (d: Awaited<ReturnType<typeof open>>) => d.engine.call('comments.list', []) as Promise<DocComment[]>
  const set = (d: Awaited<ReturnType<typeof open>>, c: DocComment) => d.engine.call('comments.set', [c.id, c])
  const reply = { id: '{CCCCCCCC-0000-4000-8000-000000000009}', parent: C2, author: { name: 'Ann' }, time: '2026-03-01T00:00:00Z', text: 'Done, thanks' }

  test('a reply adds itself and changes nothing else', async () => {
    const d = await open(await commentDeck())
    await set(d, reply)
    const xml = await written(d)
    expect(xml).toContain(FIRST)
    expect(xml).toContain(SECOND.slice(0, SECOND.indexOf('<p188:txBody')))
    expect(xml).toContain('Done, thanks')
    expect((await d.texts())['ppt/authors.xml']).toContain('name="Eve"')
    await assertPresentationValid(await d.save(), d.file)
  })

  test('resolving a thread, and editing one text, change what they say only', async () => {
    const d = await open(await commentDeck())
    const [first, , second] = await list(d)
    expect(first.id).toBe(C1)
    await set(d, { ...first, done: true })
    await set(d, { ...second, text: 'Changed' })
    const xml = await written(d)
    expect(xml).toContain(FIRST.replace('title="To do">', 'title="To do" status="resolved">'))
    expect(xml).toContain(`${SLD}<p188:pos x="100000" y="100000"/><p188:txBody>`)
    expect(xml).toContain('>Changed<')
    await assertPresentationValid(await d.save(), d.file)
    // and back again
    await set(d, { ...first, done: false })
    expect(await written(d)).toContain(FIRST)
  })

  test('a moved shape takes its comment along, which stays as the file has it; twice saved is once saved', async () => {
    const d = await open(await commentDeck())
    await d.shapes(0, { op: 'xfrm', top: 2, box: { x: 300, y: 300, w: 90, h: 60 } })
    const xml = await written(d)
    expect(xml).toContain(FIRST)
    expect(await written(d)).toBe(xml)
    const re = await open(await d.save())
    await set(re, reply)
    expect(await written(re)).toContain(/<p188:cm id="\{CCCCCCCC-0000-4000-8000-000000000001\}"[\s\S]*?<\/p188:cm>/.exec(xml)![0])
  })
})

// ---------------------------------------------------------------- random edits

/** random steps of a presentation, with Undo and Redo among them: what is saved is always one PowerPoint opens */
describe('random edits with Undo and Redo', () => {
  const rounds = Number(process.env.PPTX_ROUNDS ?? 30)
  test(`${rounds} rounds`, async () => {
    for (let seed = 1; seed <= rounds; seed++) {
      let x = seed * 2654435761
      const rnd = (n: number) => ((x = (Math.imul(x, 1103515245) + 12345) >>> 0) >>> 8) % n
      const d = await open(await (seed % 3 === 0 ? buildDeck(fullDeck()) : seed % 3 === 1 ? outlineDeck() : commentDeck()))
      const log: string[] = []
      try {
        for (let step = 0; step < 24; step++) {
          const n = d.meta.slides.length
          const i = rnd(n)
          const tops = [...new Set((await d.model(i)).els.flatMap((e) => e.top ?? []))]
          const top = tops.length ? tops[rnd(tops.length)] : undefined
          const what = rnd(16)
          log.push(`${what} slide ${i} top ${top}`)
          if (what === 0) await d.slides({ op: 'add', after: i })
          else if (what === 1) await d.slides({ op: 'duplicate', index: i })
          else if (what === 2 && n > 1) await d.slides({ op: 'delete', index: i })
          else if (what === 3) await d.slides({ op: 'move', from: i, to: rnd(n) })
          else if (what === 4) await d.picture(i)
          else if (what === 5 && top !== undefined) await d.shapes(i, rnd(2) ? { op: 'delete', top } : { op: 'duplicate', top })
          else if (what === 6 && top !== undefined) {
            const clip = (await d.engine.call('pptx.copy', [i, [top]])) as Clip
            await d.shapes(rnd(n), { op: 'paste', clip })
          } else if (what === 7) {
            const { layouts } = (await d.engine.call('pptx.layouts', [i])) as { layouts: { path: string }[] }
            await d.shapes(i, { op: 'layout', layout: layouts[rnd(layouts.length)].path })
          } else if (what === 8) {
            const e = (await d.model(i)).els.find((e) => e.t === 'shape' && e.sid !== undefined && e.text?.paras.some((p) => p.runs.length))
            if (e?.t === 'shape') {
              const paras = e.text!.paras.map((p, k) => ({ k, runs: p.runs.map((r) => ({ src: r.src, text: r.text, ...(rnd(2) ? { set: { link: `https://example.com/${rnd(5)}` } } : {}) })) }))
              await d.engine.call('pptx.setText', [i, e.sid, paras, undefined, true])
            }
          } else if (what === 9) {
            const all = (await d.engine.call('comments.list', [])) as DocComment[]
            const c = all[rnd(all.length || 1)]
            if (c && rnd(3) === 0) await d.engine.call('comments.set', [c.id, null])
            else if (c && !c.parent) await d.engine.call('comments.set', [c.id, rnd(2) ? { ...c, done: !c.done } : { ...c, text: `t${step}` }])
            else {
              const id = `{EEEEEEEE-0000-4000-8000-${String(seed * 100 + step).padStart(12, '0')}}`
              await d.engine.call('comments.set', [id, { id, author: { name: 'Ann' }, time: '2026-03-01T00:00:00Z', text: 'new', at: { slide: d.meta.slides[i].path, x: 5, y: 5 } }])
            }
          } else if (what === 10) await d.slides({ op: 'hide', index: i, hidden: !!rnd(2) })
          else if (what === 11 && tops.length > 1) await d.shapes(i, { op: 'group', tops: tops.slice(0, 2) })
          else if (what === 12 && top !== undefined) await d.shapes(i, { op: 'ungroup', top })
          else {
            await d.undo(what === 15)
            log.push(what === 15 ? 'redo' : 'undo')
          }
          if (step % 6 === 5) await assertPresentationValid(await d.save(), d.file)
        }
        // everything back, and everything again
        while (await d.undo());
        await assertPresentationValid(await d.save(), d.file)
        while (await d.undo(true));
        await assertPresentationValid(await d.save(), d.file)
      } catch (e) {
        throw new Error(`seed ${seed}: ${log.join('; ')}\n${(e as Error).message}`)
      }
    }
  }, 600000)
})
