/**
 * A picture of a document that was given another size, another picture or another alternative text here keeps them,
 * whatever is done to its paragraph next. Every edit writes the picture from the run the file has, so what the worker
 * reads back from a write (after most commands, and on every other copy of a room) has to say that it was given others.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline } from '../src/core/docx/types'
import { saveHtml } from '../src/core/htmlcheck'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, rlen, type RRun, type Sel } from '../src/react/edit/rich'
import { fileTable, pictureData } from '../src/react/file/text'
import { bareDocx, para, type DocxParts } from './docx-builder'
import { closeAll, room, settle as settled, type Copy as Side } from './docx-copies'
import { load } from './docx-table-harness'
import { problems } from './docx-valid'

const png = (s: string) => Uint8Array.from(atob(`iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk${s}AAAABJRU5ErkJggg==`), (c) => c.charCodeAt(0))
const [OLD, NEW] = [png('+M9QDwADhgGAWjR9aw'), png('YPj/HwADAgH/p+PcWg')]
const file = () => new File([NEW], 'new.png', { type: 'image/png' })
const PARTS: DocxParts = {
  files: { 'word/media/old.png': OLD },
  rels: '<Relationship Id="rIdOld" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/old.png"/>',
  types: '<Default Extension="png" ContentType="image/png"/>',
}
const E = 12700
const frame = (w: number, h: number) => `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * E}" cy="${h * E}"/></a:xfrm>`
const pic = (w: number, h: number, crop = '') =>
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdOld"/>${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${frame(w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`
const graphic = (inner: string, uri = 'http://schemas.openxmlformats.org/drawingml/2006/picture') => `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic>`
const inline = (attrs = '', inner = '', graph = graphic(pic(20, 10))) => `<w:drawing><wp:inline><wp:extent cx="${20 * E}" cy="${10 * E}"/><wp:docPr id="1" name="d"${attrs}${inner ? `>${inner}</wp:docPr>` : '/>'}${graph}</wp:inline></w:drawing>`
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const shape = `<wps:wsp xmlns:wps="${WPS}"><wps:cNvPr id="7" name="o"/><wps:cNvSpPr/><wps:spPr>${frame(10, 10)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>`
const DECORATIVE = (on: 0 | 1) => `<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="${on}"/></a:ext></a:extLst>`
const words = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const line = (x: string) => `<w:p>${words('Ab ')}<w:r>${x}</w:r>${words(' cd')}</w:p>`
const body = (x: string) => para('before') + line(x) + para('behind')
const KINDS: Record<string, { body: string; whole?: true }> = {
  'in the line': { body: body(inline(' descr="old words"')) },
  'floating, cut, a share of the page wide': {
    body: body(
      `<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>127000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${20 * E}" cy="${10 * E}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="d" title="old title"/>${graphic(pic(20, 10, '<a:srcRect l="10000" r="20000"/>'))}<wp14:sizeRelH xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" relativeFrom="margin"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH></wp:anchor></w:drawing>`,
    ),
  },
  VML: { body: body('<w:pict><v:shape id="_x0000_i1025" style="width:20pt;height:10pt" alt="old words"><v:imagedata r:id="rIdOld" cropleft="0.25"/></v:shape></w:pict>') },
  // (a group is given a size and words, no other picture)
  'the first of a group': {
    whole: true,
    body: body(inline('', '', graphic(`<wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${20 * E}" cy="${10 * E}"/><a:chOff x="0" y="0"/><a:chExt cx="${20 * E}" cy="${10 * E}"/></a:xfrm></wpg:grpSpPr>${pic(10, 10)}${shape}</wpg:wgp>`, WPG))),
  },
  'in a cell': {
    body: `${para('before')}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${line(inline())}</w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para('two')}</w:tc></w:tr></w:tbl>${para('behind')}`,
  },
}

type Img = Extract<Inline, { t: 'img' }>
/** the pictures of a document and where they stand */
function pictures(blocks: Block[], pre = ''): { pa: string; o: number; x: Img; end: number }[] {
  return blocks.flatMap((b, i) => {
    if (b.t === 'tbl') return b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => pictures(c.blocks, `${pre}${i}.${ri}.${ci}.`)))
    if (b.t !== 'p') return []
    let o = 0
    return (b.runs as Inline[]).flatMap((x) => {
      const at = o
      o += rlen(x as RRun)
      return x.t === 'img' ? [{ pa: pre + i, o: at, x, end: plen(b.runs as RRun[]) }] : []
    })
  })
}
/** what is seen of each: its size, which picture it is, its words, what is cut off */
const seen = (blocks: Block[]) => pictures(blocks).map(({ x }) => ({ size: [x.w, x.h], is: x.target.includes('old.png') ? 'old' : 'new', alt: x.alt, crop: x.crop }))
/** the objects of a document.xml that hold a picture, without their numbers (a picture put in again has another) */
const objects = (xml: string) => [...xml.matchAll(/<w:(drawing|pict)>[^]*?<\/w:\1>/g)].map(([x]) => x.replace(/(<wp:docPr id=")\d+/, '$1'))
const mainXml = async (saved: unknown) => (await ZipArchive.open(new BlobSource(saved as Blob))).text('word/document.xml')

const caret = (pa: string, o: number, to = o): Sel => ({ a: { pa, o }, f: { pa, o: to } })
/** selects in an editor without a page, and says what */
function select(ed: DocxEditor, sel: Sel): Sel {
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return (ed.input.lastSel = sel)
}
const over = (ed: DocxEditor, blocks: Block[]) => {
  const q = pictures(blocks)[0]
  return select(ed, caret(q.pa, q.o, q.o + 1))
}
const all = (ed: DocxEditor, blocks: Block[]) => {
  const q = pictures(blocks)[0]
  return select(ed, caret(q.pa, 0, q.end))
}
const clipboard = () => {
  const has = new Map<string, string>()
  return { files: [], setData: (k: string, v: string) => void has.set(k, v), getData: (k: string) => has.get(k) ?? '', get types() { return [...has.keys()] } } as unknown as DataTransfer // prettier-ignore
}

interface Doc {
  ed: DocxEditor
  blocks: Block[]
  settle: () => Promise<void>
}
/** what is done to the paragraph, one after the other */
const COMMANDS: [string, (d: Doc) => unknown][] = [
  ['to the middle', ({ ed, blocks }) => (over(ed, blocks), ed.setPara({ align: 'center' }))],
  ['to the right', ({ ed, blocks }) => (over(ed, blocks), ed.setPara({ align: 'right' }))],
  ['a letter', ({ ed, blocks }) => opInsert(ed, select(ed, caret(pictures(blocks)[0].pa, 0)), 'Z')],
  ['a list', ({ ed, blocks }) => (over(ed, blocks), ed.setList('number'))],
  ['none', ({ ed, blocks }) => (over(ed, blocks), ed.setList(null))],
  ['a heading', ({ ed, blocks }) => (over(ed, blocks), ed.applyCanon('h1'))],
  ['a link', ({ ed, blocks }) => ed.setLink('https://new.example/', all(ed, blocks))],
  ['none any more', ({ ed, blocks }) => ed.setLink(null, all(ed, blocks))],
  ['capitals', ({ ed, blocks }) => (all(ed, blocks), ed.setCase('upper'))],
  ['Enter before it', ({ ed, blocks }) => opEnter(ed, select(ed, caret(pictures(blocks)[0].pa, pictures(blocks)[0].o)))],
  ['one paragraph again', ({ ed, blocks }) => opBackspace(ed, select(ed, caret(pictures(blocks)[0].pa, 0)))],
  [
    'deleted as a change, and that rejected',
    async ({ ed, blocks, settle }) => {
      ed.setTracking(true)
      opDelete(ed, over(ed, blocks))
      await settle()
      ed.setTracking(false)
      all(ed, blocks)
      ed.review(false)
    },
  ],
  ['undone', ({ ed }) => ed.undo()],
  ['done again', ({ ed }) => ed.redo()],
  [
    'cut and put in the first paragraph',
    async ({ ed, blocks, settle }) => {
      const held = clipboard()
      ed.copy(over(ed, blocks), held, true)
      await settle()
      await ed.pasteRich(select(ed, caret('0', 3)), held)
    },
  ],
  ['a space before', ({ ed, blocks }) => (over(ed, blocks), ed.setPara({ before: 12 }))],
  ['a letter more', ({ ed, blocks }) => opInsert(ed, select(ed, caret(pictures(blocks)[0].pa, 0)), 'Y')],
]

describe('the size, the picture and the words a picture was given stay', () => {
  for (const [kind, k] of Object.entries(KINDS))
    test(kind, async () => {
      const d = await load(await bareDocx(k.body, PARTS))
      const was = objects(await d.xml())
      over(d.ed, d.blocks)
      d.ed.setImageSize(40, 30)
      await d.settle()
      if (!k.whole) await d.ed.replaceImage(file())
      await d.settle()
      d.ed.setAltText('new words')
      const given = k.whole ? { size: [40, 30], is: 'old', alt: 'new words', crop: undefined } : { size: [40, 40], is: 'new', alt: 'new words', crop: undefined }
      const has = objects(await d.xml())
      expect(seen(d.blocks)).toEqual([given])
      expect(has).not.toEqual(was)
      const row: typeof COMMANDS = [['a row more', ({ ed, blocks }) => (over(ed, blocks), ed.tableOp('rowBelow'))], ['another look of its cell', ({ ed, blocks }) => (over(ed, blocks), ed.setCellShade('#ffff00'))]]
      for (const [what, run] of kind === 'in a cell' ? [...row, ...COMMANDS] : COMMANDS) {
        await run(d)
        await d.settle()
        const xml = await d.xml()
        expect([what, seen(d.blocks), objects(xml), problems(xml)]).toEqual([what, [given], has, []])
      }
      const again = await d.reopen()
      expect(seen(again.blocks)).toEqual([given])
      again.close()
      while (d.ed.canUndo) {
        d.ed.undo()
        await d.settle()
      }
      expect(objects(await d.xml())).toEqual(was)
      d.close()
    })

  test('each of them alone: nothing else of it is another one', async () => {
    for (const [what, change, now] of [
      ['its size', (ed) => ed.setImageSize(40, 30), { size: [40, 30] }],
      ['its words', (ed) => ed.setAltText('new words'), { alt: 'new words' }],
      ['no words', (ed) => ed.setAltText(''), { alt: undefined }],
      // (a picture is as wide as the one before it, and not cut)
      ['its picture', (ed) => ed.replaceImage(file()), { is: 'new', size: [20, 20], crop: undefined }],
    ] as [string, (ed: DocxEditor) => unknown, object][]) {
      const d = await load(await bareDocx(body(inline(' descr="old words"', '', graphic(pic(20, 10, '<a:srcRect l="10000" r="20000"/>')))), PARTS))
      const want = { ...seen(d.blocks)[0], ...now }
      over(d.ed, d.blocks)
      await change(d.ed)
      await d.settle()
      const has = objects(await d.xml())
      for (const align of ['center', 'right', 'left'] as const) {
        over(d.ed, d.blocks)
        d.ed.setPara({ align })
        await d.settle()
      }
      const again = await d.reopen()
      expect([what, seen(d.blocks), objects(await d.xml()), seen(again.blocks)]).toEqual([what, [want], has, [want]])
      again.close()
      d.close()
    }
  })

  test('the words taken off one with a title, and given to one marked as decorative, are so in the saved file', async () => {
    for (const [what, x, alt, out] of [
      ['a title', inline(' descr="old words" title="old title"'), '', '<wp:docPr id="" name="d"/>'],
      ['a title alone', inline(' title="old title"'), '', '<wp:docPr id="" name="d"/>'],
      ['the title stays with other words', inline(' title="old title"'), 'new words', '<wp:docPr id="" name="d" title="old title" descr="new words"/>'],
      ['decorative', inline('', DECORATIVE(1)), 'new words', `<wp:docPr id="" name="d" descr="new words">${DECORATIVE(0)}</wp:docPr>`],
      ['decorative still', inline(' descr="left there"', DECORATIVE(1)), '', `<wp:docPr id="" name="d">${DECORATIVE(1)}</wp:docPr>`],
    ] as const) {
      const d = await load(await bareDocx(body(x), PARTS))
      over(d.ed, d.blocks)
      d.ed.setAltText(alt)
      const again = await d.reopen()
      const has = objects(await d.xml())[0]
      expect([what, seen(d.blocks)[0].alt, seen(again.blocks)[0].alt, /<wp:docPr [^]*?(?:\/>|<\/wp:docPr>)(?=<a:graphic>)/.exec(has)![0]]).toEqual([what, alt || undefined, alt || undefined, out])
      again.close()
      d.close()
    }
  })

  test('words of two lines are two lines in the saved file, also of a picture put in here', async () => {
    const two = 'one\ttab "quoted"\ntwo'
    for (const put of [false, true]) {
      const d = await load(await bareDocx(put ? para('before') : body(inline()), PARTS))
      if (put) await d.ed.insertImages([file()], caret('0', 3))
      await d.settle()
      over(d.ed, d.blocks)
      d.ed.setAltText(two)
      const again = await d.reopen()
      expect([put, seen(d.blocks)[0].alt, seen(again.blocks)[0].alt]).toEqual([put, two, two])
      again.close()
      d.close()
    }
  })

  test('an HTML file: the element of a picture that was replaced keeps what else it says', async () => {
    const url = (b: Uint8Array) => `data:image/png;base64,${Buffer.from(b).toString('base64')}`
    const src = `<p>Ab <img class="logo" data-k="7" src="${url(OLD)}" alt="old words" width="40" height="40"> cd</p>\n<p>behind</p>\n`
    const d = await load(new File([src], 'a.html'), 'a.html')
    over(d.ed, d.blocks)
    await d.ed.replaceImage(file())
    await d.settle()
    over(d.ed, d.blocks)
    d.ed.setPara({ align: 'center' })
    await d.settle()
    const images = await pictureData(d.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
    const reread = async (text: string) => {
      const x = await load(new File([text], 'a.html'), 'a.html')
      x.close()
      return x.blocks
    }
    expect(await saveHtml(src, d.blocks, fileTable(images), images, reread)).toMatchObject({ text: src.replace('<p>', '<p style="text-align:center">').replace(url(OLD), url(NEW)), lost: [] })
    d.close()
  })
})

describe('in a room', () => {
  afterEach(closeAll)
  interface Copy extends Doc {
    client: DocumentClient
    collab: Collab
    xml: () => Promise<string>
  }
  async function join(hub: CollabHub, src: Blob, name: string, base = 0): Promise<Copy> {
    const client = await DocumentClient.open(src, { worker: false })
    const host = await docxHost(client)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name }, base })
    const xml = async () => mainXml(await client.call('save'))
    return { client, collab, ed: host.editor, blocks: host.st.blocks, settle: () => docxWritten(host), xml }
  }
  async function together(copies: Copy[]) {
    for (let i = 0, still = 0; i < 2000 && still < 5; i++) {
      await new Promise((r) => setTimeout(r, 1))
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      still = copies.every((c) => !c.ed.busy && !c.collab.pending && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1 ? still + 1 : 0
    }
  }

  for (const kind of ['in the line', 'VML'])
    test(`another person's edit of the paragraph, and one who joins later: ${kind}`, async () => {
      const src = await bareDocx(KINDS[kind].body, PARTS)
      const hub = new CollabHub()
      const [ann, bob] = [await join(hub, src, 'Ann'), await join(hub, src, 'Bob')]
      await together([ann, bob])
      over(bob.ed, bob.blocks)
      bob.ed.setImageSize(40, 30)
      await bob.ed.replaceImage(file())
      bob.ed.setAltText('new words')
      await together([ann, bob])
      const given = { size: [40, 40], is: 'new', alt: 'new words', crop: undefined }
      const has = objects(await bob.xml())
      const both = async (what: string) => {
        await together([ann, bob])
        const marks = await Promise.all([ann, bob].map((c) => c.client.direct('collab.digest')))
        for (const c of [ann, bob]) expect([what, c.collab.status, seen(c.blocks), objects(await c.xml())]).toEqual([what, 'live', [given], has])
        expect([what, marks[0]]).toEqual([what, marks[1]])
      }
      await both('given by Bob')
      for (const [who, c] of [['Ann', ann], ['Bob', bob]] as const) {
        opInsert(c.ed, select(c.ed, caret(pictures(c.blocks)[0].pa, 0)), who[0])
        await both(`a letter of ${who}`)
        over(c.ed, c.blocks)
        c.ed.setPara({ align: who === 'Ann' ? 'center' : 'right' })
        await both(`aligned by ${who}`)
      }
      // (a server makes the snapshot, from the operations)
      const server = await DocumentClient.open(src, { worker: false })
      const snap = await compact(server, { batches: hub.rooms.get('d')!.log })
      server.destroy()
      expect(hub.snapshot('d', snap)).toBe(true)
      const cy = await join(hub, src, 'Cy', snap.seq)
      await together([ann, bob, cy])
      opInsert(cy.ed, select(cy.ed, caret(pictures(cy.blocks)[0].pa, 0)), 'C')
      await together([ann, bob, cy])
      expect([cy.collab.status, seen(cy.blocks), objects(await cy.xml())]).toEqual(['live', [given], has])
      await both('a letter of Cy')
      for (const c of [ann, bob, cy]) (c.collab.close(), c.client.destroy())
    })

  test('two at the same moment: what is one thing of it is as the later one has it, the rest as each gave it', async () => {
    type Act = (ed: DocxEditor) => unknown
    const size = (w: number, h: number): Act => (ed) => ed.setImageSize(w, h)
    const say = (alt: string): Act => (ed) => ed.setAltText(alt)
    const other: Act = (ed) => ed.replaceImage(file())
    const undo: Act = (ed) => ed.undo()
    const was = { size: [20, 10], is: 'old', alt: 'old words', crop: undefined }
    for (const [what, before, ann, bob, now] of [
      // (a size that is taken back has the mark of it no more, which the other one's new size does not say: it had it)
      ['a size taken back, and another', size(40, 30), undo, size(60, 50), { size: [60, 50] }],
      ['a size, and the one before taken back', size(40, 30), size(60, 50), undo, {}],
      ['words taken back, and others', say('first words'), undo, say('other words'), { alt: 'other words' }],
      ['words taken back, and none', say('first words'), undo, say(''), { alt: undefined }],
      ['a picture taken back, and a size', other, undo, size(60, 50), { size: [60, 50] }],
      // (20 wide as the one before it, and as high as wide)
      ['a size, and another picture', undefined, size(60, 30), other, { is: 'new', size: [20, 20] }],
      ['another picture, and a size', undefined, other, size(60, 30), { is: 'new', size: [60, 30] }],
      ['a size, and words', undefined, size(60, 30), say('other words'), { size: [60, 30], alt: 'other words' }],
      ['another picture, and words', undefined, other, say('other words'), { is: 'new', size: [20, 20], alt: 'other words' }],
    ] as [string, Act | undefined, Act, Act, object][]) {
      const { copies, atOnce } = await room(await bareDocx(KINDS['in the line'].body, PARTS), ['Ann', 'Bob'])
      const act = (c: Side, x: Act) => (over(c.ed, c.st.blocks), x(c.ed))
      // who takes back what was given before is the one who gave it
      if (before) await act(copies[ann === undo ? 0 : 1], before)
      await settled(...copies)
      await atOnce([copies[0], () => void act(copies[0], ann)], [copies[1], () => void act(copies[1], bob)])
      const files = await Promise.all(copies.map(async (c) => load(await c.client.call('save'))))
      const want = [{ ...was, ...now }]
      expect([what, ...copies.map((c) => seen(c.st.blocks)), ...files.map((f) => seen(f.blocks))]).toEqual([what, want, want, want, want])
      for (const x of files) x.close()
    }
  })
})
