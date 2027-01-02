import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, EditResult, Inline, Paragraph } from '../src/core/docx/types'
import type { DocComment } from '../src/core/comments'
import { threadsOf } from '../src/core/comments'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import type { DocumentClient } from '../src/core/worker/client'
import { CommentsCtl, type PendingComment } from '../src/react/comments/Comments'
import { wordDocx } from './comments-builder'

async function openDocx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(src, {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const list = (await engine.call('comments.list', [])) as DocComment[]
  return { engine, blocks, events, list }
}

const paras = (blocks: Block[]) => blocks.filter((b): b is Paragraph => b.t === 'p')
const textOf = (p: Paragraph) => p.runs.map((r) => (r.t === 'text' ? r.text : '￼')).join('')
/** the text a thread's marks cover, paragraph by paragraph */
const covered = (blocks: Block[], id: string) =>
  paras(blocks)
    .map((p) => p.runs.filter((r): r is Extract<Inline, { t: 'text' }> => r.t === 'text' && !!r.cm?.includes(id)).map((r) => r.text).join(''))
    .filter(Boolean)

async function partText(blob: Blob, path: string) {
  const zip = await ZipArchive.open(new BlobSource(blob))
  return zip.has(path) ? zip.text(path) : undefined
}

describe('docx comments', () => {
  test('threads, replies, resolved state and ranges are read', async () => {
    const { blocks, list } = await openDocx(await wordDocx())
    expect(list.map((c) => c.id).sort()).toEqual(['1A2B3C01', '1A2B3C02', '1A2B3C03', '1A2B3C04'])
    const th = threadsOf(list)
    expect(th.map((t) => t.root.id)).toEqual(['1A2B3C01', '1A2B3C03', '1A2B3C04'])
    expect(th[0].replies.map((r) => r.text)).toEqual(['Yes'])
    expect(th[0].root).toMatchObject({ text: 'Is this right?', author: { name: 'Ann', initials: 'A' }, time: '2026-11-01T10:00:00' })
    expect(th[2].root.done).toBe(true)
    // the reply marks nothing of its own: the thread's range is the root's
    expect(covered(blocks, '1A2B3C01')).toEqual(['brave new'])
    expect(covered(blocks, '1A2B3C02')).toEqual([])
    expect(covered(blocks, '1A2B3C04')).toEqual(['world', 'Second'])
    // no range: the character before the reference
    expect(covered(blocks, '1A2B3C03')).toEqual(['d'])
  })

  test('saving without changes keeps the file as it was', async () => {
    const src = await wordDocx()
    const { engine } = await openDocx(src)
    const out = (await engine.call('save', [])) as Blob
    expect(await partText(out, 'word/document.xml')).toBe(await partText(src, 'word/document.xml'))
    expect(await partText(out, 'word/comments.xml')).toBe(await partText(src, 'word/comments.xml'))
  })

  test('a reply, a resolved thread and a deleted one survive saving and reopening', async () => {
    const { engine, list } = await openDocx(await wordDocx())
    const root = list.find((c) => c.id === '1A2B3C01')!
    await engine.call('comments.set', ['ABCDEF01', { id: 'ABCDEF01', parent: root.id, author: { name: 'Dee', id: 'u-dee' }, time: '2026-11-07T09:00:00Z', text: 'Agreed\nsecond line' }])
    await engine.call('comments.set', [root.id, { ...root, done: true }])
    await engine.call('comments.set', ['1A2B3C03', null])
    const out = (await engine.call('save', [])) as Blob
    const doc = (await partText(out, 'word/document.xml'))!
    // the point comment's marks are gone, the thread's range now holds the new reply too
    expect(doc).not.toContain('w:id="2"')
    expect(doc.match(/commentRangeStart/g)?.length).toBe(4)
    const re = await openDocx(out)
    const th = threadsOf(re.list)
    expect(th.map((t) => t.root.id)).toEqual(['1A2B3C01', '1A2B3C04'])
    expect(th[0].root.done).toBe(true)
    expect(th[0].replies.map((r) => [r.id, r.text, r.author.name, r.author.id])).toEqual([
      ['1A2B3C02', 'Yes', 'Bob', undefined],
      ['ABCDEF01', 'Agreed\nsecond line', 'Dee', 'u-dee'],
    ])
    expect(covered(re.blocks, '1A2B3C01')).toEqual(['brave new'])
    expect(covered(re.blocks, '1A2B3C04')).toEqual(['world', 'Second'])
    // untouched comments keep their own XML
    expect(await partText(out, 'word/comments.xml')).toContain('<w:pStyle w:val="CommentText"/></w:pPr><w:r><w:annotationRef/></w:r><w:r><w:t>Yes</w:t>')
  })

  test('marked text stays marked through edits; a new comment on new text is written', async () => {
    const { engine, blocks } = await openDocx(await wordDocx())
    const [p1, p2] = paras(blocks)
    // type inside the first thread's range, put a new comment on "Third"…
    const runs = p1.runs.flatMap((r): Inline[] => (r.t === 'text' && r.text === 'brave new' ? [{ ...r, text: 'brave shiny new' }] : [r]))
    await engine.call('docx.edit', [{ anchor: p1.pid, list: [paraSpec([{ ...p1, runs, edited: true }])] }])
    const p3 = paras(blocks)[2]
    await engine.call('comments.set', ['0000BEEF', { id: '0000BEEF', author: { name: 'Eve' }, time: '2026-11-07T09:00:00Z', text: 'New' }])
    await engine.call('docx.edit', [{ anchor: p3.pid, list: [paraSpec([{ ...p3, runs: p3.runs.map((r) => ({ ...r, cm: ['0000BEEF'] })), edited: true }])] }])
    const out = (await engine.call('save', [])) as Blob
    const re = await openDocx(out)
    expect(covered(re.blocks, '1A2B3C01')).toEqual(['brave shiny new'])
    // the second paragraph was not touched: the range still ends there
    expect(covered(re.blocks, '1A2B3C04')).toEqual(['world', 'Second'])
    expect(covered(re.blocks, '0000BEEF')).toEqual(['Third'])
    expect(threadsOf(re.list).find((t) => t.root.id === '0000BEEF')?.root.text).toBe('New')
    expect(textOf(paras(re.blocks)[1])).toBe('Second line')
    void p2
  })

  test('a thread whose text is deleted leaves the file', async () => {
    const { engine, blocks } = await openDocx(await wordDocx())
    const p1 = paras(blocks)[0]
    const runs = p1.runs.filter((r) => !(r.t === 'text' && r.cm?.includes('1A2B3C01')))
    await engine.call('docx.edit', [{ anchor: p1.pid, list: [paraSpec([{ ...p1, runs, edited: true }])] }])
    const out = (await engine.call('save', [])) as Blob
    const re = await openDocx(out)
    expect(threadsOf(re.list).map((t) => t.root.id)).toEqual(['1A2B3C03', '1A2B3C04'])
    expect(await partText(out, 'word/comments.xml')).not.toContain('Is this right?')
  })

  test('a reference in a run with text (other writers, converted .doc): the text stays when the file is saved after an edit', async () => {
    const body = () =>
      `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>marked</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> kept before</w:t><w:commentReference w:id="0"/><w:t xml:space="preserve"> kept after</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>point</w:t><w:commentReference w:id="2"/><w:tab/><w:t>tail</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Other</w:t></w:r></w:p>`
    const { engine, blocks } = await openDocx(await wordDocx({ extended: false, body }))
    expect(paras(blocks).map(textOf)).toEqual(['marked kept before kept after', 'point\ttail', 'Other'])
    const last = paras(blocks)[2]
    await engine.call('docx.edit', [{ anchor: last.pid, list: [paraSpec([{ ...last, runs: [{ t: 'text', text: 'Other edited', s: {} }], edited: true }])] }])
    const out = (await engine.call('save', [])) as Blob
    const doc = (await partText(out, 'word/document.xml'))!
    // the text of the reference runs is still there, once, with its formatting; each thread has one reference (its
    // marks as the file has them: the run keeps its reference)
    expect(doc).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> kept before</w:t><w:commentReference w:id="0"/><w:t xml:space="preserve"> kept after</w:t></w:r>')
    expect(doc).toContain('<w:r><w:t>point</w:t><w:commentReference w:id="2"/><w:tab/><w:t>tail</w:t></w:r>')
    expect(doc.match(/commentReference/g)?.length).toBe(2)
    const re = await openDocx(out)
    expect(paras(re.blocks).map(textOf)).toEqual(['marked kept before kept after', 'point\ttail', 'Other edited'])
    expect(re.list.map((c) => c.text)).toEqual(expect.arrayContaining(['Is this right?', 'Point']))
    expect(covered(re.blocks, '10000000')).toEqual(['marked'])
    // a reply: the thread's marks are written again, the reference out of the run, its text left there once
    await engine.call('comments.set', ['0000FEED', { id: '0000FEED', parent: '10000000', author: { name: 'Fay' }, time: '2026-11-07T09:00:00Z', text: 'Reply' }])
    const again = (await partText((await engine.call('save', [])) as Blob, 'word/document.xml'))!
    expect(again).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> kept before</w:t><w:t xml:space="preserve"> kept after</w:t></w:r>')
    expect(again.match(/kept before/g)?.length).toBe(1)
    expect(again.match(/<w:commentReference w:id="0"\/>/g)?.length).toBe(1)
  })

  test('a comment without a range at the start of a paragraph takes the next character, and survives an edit of the paragraph', async () => {
    const body = (ref: (id: number) => string) => `<w:p>${ref(2)}<w:r><w:t>Test text</w:t></w:r></w:p><w:p><w:r><w:t>Other</w:t></w:r></w:p>`
    const { engine, blocks } = await openDocx(await wordDocx({ extended: false, body }))
    const p0 = paras(blocks)[0]
    expect(covered(blocks, '10000002')).toEqual(['T'])
    await engine.call('docx.edit', [{ anchor: p0.pid, list: [paraSpec([{ ...p0, runs: [...p0.runs, { t: 'text', text: ' more', s: {} }], edited: true }])] }])
    const out = (await engine.call('save', [])) as Blob
    const re = await openDocx(out)
    expect(paras(re.blocks).map(textOf)).toEqual(['Test text more', 'Other'])
    expect(re.list.map((c) => c.text)).toContain('Point')
    expect(covered(re.blocks, '10000002')).toEqual(['T'])
  })

  test('documents without thread parts get them; saving twice keeps the new ids', async () => {
    const { engine, list } = await openDocx(await wordDocx({ extended: false }))
    // no durable ids in the file: derived from w:id, the same on every read
    expect(list.map((c) => c.id).sort()).toEqual(['10000000', '10000001', '10000002', '10000003'])
    await engine.call('comments.set', ['77777777', { id: '77777777', parent: '10000000', author: { name: 'Fay' }, time: '2026-11-07T09:00:00Z', text: 'Reply' }])
    await engine.call('save', [])
    const out = (await engine.call('save', [])) as Blob
    const re = await openDocx(out)
    const th = threadsOf(re.list)
    expect(th.find((t) => t.root.id === '10000000')?.replies.map((r) => r.id)).toEqual(['77777777'])
    expect((await partText(out, 'word/document.xml'))!.match(/commentReference/g)?.length).toBe(5)
  })
})

describe('docx comments: a save is the document, not the edits that made it', () => {
  /** the thread spanning two paragraphs ("world" ending the first, "Second" starting the second) */
  const SPAN = '1A2B3C04'
  const without = (p: Paragraph, id: string): Paragraph => ({ ...p, runs: p.runs.filter((r) => !(r.t === 'text' && r.cm?.includes(id))), edited: true })
  const edit = (engine: Engine, p: Paragraph, want = false) => engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([p])], want }]) as Promise<EditResult>

  test('a paragraph sent again as it was read keeps the comments on its text, and edited then, the range it is part of', async () => {
    const { engine, blocks } = await openDocx(await wordDocx())
    const p2 = paras(blocks)[1]
    // (as a paragraph is sent along with an edit next to it, when its conversion is wanted)
    const res = await edit(engine, p2, true)
    const back = paras(res.blocks[p2.pid!])
    expect(covered(back, SPAN)).toEqual(['Second'])
    // the editor's model is what came back: edited, the paragraph still marks its part of the range
    await edit(engine, { ...back[0], runs: [...back[0].runs, { t: 'text', text: '!', s: {} }], edited: true })
    const re = await openDocx((await engine.call('save', [])) as Blob)
    expect(covered(re.blocks, SPAN)).toEqual(['world', 'Second'])
  })

  test('a range whose text leaves the paragraph it starts in starts where its text does now; the paragraphs after it were not sent', async () => {
    const { engine, blocks } = await openDocx(await wordDocx())
    await edit(engine, without(paras(blocks)[0], SPAN))
    const out = (await engine.call('save', [])) as Blob
    const re = await openDocx(out)
    expect(covered(re.blocks, SPAN)).toEqual(['Second'])
    expect(re.list.find((c) => c.id === SPAN)?.text).toBe('Spans two')
    const doc = (await partText(out, 'word/document.xml'))!
    expect(doc.match(/commentRangeStart w:id="3"/g)?.length).toBe(1)
    expect(doc.match(/commentRangeEnd w:id="3"/g)?.length).toBe(1)
  })

  test('a range whose text leaves the paragraph it ends in ends where its text does now', async () => {
    const { engine, blocks } = await openDocx(await wordDocx())
    await edit(engine, without(paras(blocks)[1], SPAN))
    const out = (await engine.call('save', [])) as Blob
    const re = await openDocx(out)
    expect(covered(re.blocks, SPAN)).toEqual(['world'])
    expect(paras(re.blocks).map(textOf).slice(0, 2)).toEqual(['Hello brave new world', ' line'])
    const doc = (await partText(out, 'word/document.xml'))!
    expect(doc.match(/commentRangeEnd w:id="3"/g)?.length).toBe(1)
  })

  test('a thread spanning paragraphs whose text is all deleted leaves the file, its marks in a paragraph never sent too', async () => {
    // the range ends at the start of the third paragraph, which holds none of its text
    const body = (ref: (id: number) => string) =>
      `<w:p><w:r><w:t xml:space="preserve">Keep </w:t></w:r><w:commentRangeStart w:id="3"/><w:r><w:t>gone</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>also gone</w:t></w:r></w:p>` +
      `<w:p><w:commentRangeEnd w:id="3"/>${ref(3)}<w:r><w:t>Tail</w:t></w:r></w:p>`
    const { engine, blocks } = await openDocx(await wordDocx({ body }))
    const [p1, p2] = paras(blocks)
    expect(covered(blocks, SPAN)).toEqual(['gone', 'also gone'])
    await edit(engine, without(p1, SPAN))
    await edit(engine, without(p2, SPAN))
    const out = (await engine.call('save', [])) as Blob
    const doc = (await partText(out, 'word/document.xml'))!
    expect(doc).not.toMatch(/w:id="3"/)
    expect(await partText(out, 'word/comments.xml')).not.toContain('Spans two')
    expect(paras((await openDocx(out)).blocks).map(textOf)).toEqual(['Keep ', '', 'Tail'])
  })

  test('text a thread covers keeps it through a conversion, next to text written alike that it does not cover', async () => {
    const { engine, blocks } = await openDocx(await wordDocx())
    const p3 = paras(blocks)[2]
    const plain = { t: 'text' as const, s: {} }
    // the thread covers "One", not " two", and "three" again (as the editor can hold it): " two" and "three" are written alike
    const runs: Inline[] = [
      { ...plain, text: 'One', cm: [SPAN] },
      { ...plain, text: ' bold', d: { b: true } },
      { ...plain, text: ' two ' },
      { ...plain, text: 'three', cm: [SPAN] },
    ]
    const res = await edit(engine, { ...p3, runs, edited: true }, true)
    expect(covered(paras(res.blocks[p3.pid!]), SPAN)).toEqual(['Onethree'])
  })

  test('new comments are numbered by where they stand when the file is saved, not by when it was saved before', async () => {
    const src = await wordDocx()
    const run = async (saveBetween: boolean) => {
      const { engine, blocks } = await openDocx(src)
      const [p1, , p3] = paras(blocks)
      const comment = async (p: Paragraph, id: string) => {
        await engine.call('comments.set', [id, { id, author: { name: 'Eve' }, time: '2026-11-07T09:00:00Z', text: 'On ' + id }])
        await edit(engine, { ...p, runs: p.runs.map((r) => (r.t === 'text' && r.text === (p === p1 ? 'Hello ' : 'Third') ? { ...r, cm: [...(r.cm ?? []), id] } : r)), edited: true })
      }
      // one on the last paragraph, then (a save between, or not) one on the first
      await comment(p3, '0000BEEF')
      if (saveBetween) await engine.call('save', [])
      await comment(p1, '0000CAFE')
      const out = (await engine.call('save', [])) as Blob
      return Promise.all([partText(out, 'word/document.xml'), partText(out, 'word/comments.xml')])
    }
    const [direct, saved] = await Promise.all([run(false), run(true)])
    expect(saved).toEqual(direct)
    // the first in the document has the first new number
    expect(direct[0]).toMatch(/<w:commentRangeStart w:id="4"\/><w:r><w:t xml:space="preserve">Hello /)
  })

  test('a paragraph whose text is deleted then put back is written the same, by an undo here or by a collaborator’s undo (an edit)', async () => {
    const src = await wordDocx()
    const save = async (back: (p: Paragraph) => Paragraph) => {
      const { engine, blocks } = await openDocx(src)
      const [p1, , p3] = paras(blocks)
      // (another paragraph changes for good: the body is written again)
      await edit(engine, { ...p3, runs: [{ t: 'text', text: 'Third!', s: {} }], edited: true })
      await edit(engine, without(p1, SPAN))
      await edit(engine, back(p1))
      return (await engine.call('save', [])) as Blob
    }
    // an undo here: the paragraph as it was read; one that arrives from a collaborator: the same content, edited
    const [here, there] = await Promise.all([save((p) => p), save((p) => ({ ...p, edited: true }))])
    const [a, b] = await Promise.all([partText(here, 'word/document.xml'), partText(there, 'word/document.xml')])
    expect(b).toBe(a!)
    // the first paragraph is the file's (its runs as they were; Word's marks put back as saving writes them)
    expect(a).toContain('<w:r><w:t xml:space="preserve">Hello </w:t></w:r>')
    expect(a).toContain('<w:r><w:t>world</w:t></w:r>')
    const re = await openDocx(there)
    expect(covered(re.blocks, SPAN)).toEqual(['world', 'Second'])
  })
})

// ---------------------------------------------------------------- xlsx

import { rowsToXlsx } from '../src/core/convert'

async function openXlsx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(src, {})
  const load = async (sheet: number) => {
    await engine.call('xlsx.load', [sheet])
    while (!events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === sheet && e.data.done)) await new Promise((r) => setTimeout(r, 5))
  }
  await load(0)
  const list = (await engine.call('comments.list', [])) as DocComment[]
  return { engine, info: info as any, list, events, load }
}

/** a workbook with a note on B2 (legacy comment only, as Excel writes notes) */
async function withNote(): Promise<Blob> {
  const base = await rowsToXlsx([['a', 'b'], ['c', 'd'], ['e', 'f']], 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const files = new Map<string, string | Uint8Array>()
  const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels'
  files.set(sheetRels, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>`)
  files.set('xl/comments1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Zed</author></authors><commentList><comment ref="B2" authorId="0" shapeId="0"><text><r><rPr><b/></rPr><t>Zed:</t></r><r><t xml:space="preserve">\nCheck me</t></r></text></comment></commentList></comments>`)
  files.set('xl/drawings/vmlDrawing1.vml', `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1025" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>`)
  const sheet = (await zip.text('xl/worksheets/sheet1.xml')).replace('</worksheet>', '<legacyDrawing r:id="rId2"/></worksheet>').replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
  files.set('xl/worksheets/sheet1.xml', sheet)
  const ct = (await zip.text('[Content_Types].xml')).replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>')
  files.set('[Content_Types].xml', ct)
  return rebuildZip(zip, files as Map<string, string>, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
}

describe('xlsx comments', () => {
  test('a new thread with a reply and a mention survives saving and reopening', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const sheet = info.xlsx.sheets[0].path
    await engine.call('comments.set', ['{11111111-1111-4111-8111-111111111111}', { id: '{11111111-1111-4111-8111-111111111111}', author: { name: 'Ann', id: 'u1' }, time: '2026-11-07T09:00:00Z', text: 'Too few @Bob', mentions: [{ name: 'Bob', id: 'u2' }], at: { sheet, r: 1, c: 1 } }])
    await engine.call('comments.set', ['{22222222-2222-4222-8222-222222222222}', { id: '{22222222-2222-4222-8222-222222222222}', parent: '{11111111-1111-4111-8111-111111111111}', author: { name: 'Bob', id: 'u2' }, time: '2026-11-07T09:05:00Z', text: 'Ordered more' }])
    const out = (await engine.call('save', [])) as Blob
    const sheetXml = (await partText(out, 'xl/worksheets/sheet1.xml'))!
    expect(sheetXml).toMatch(/<legacyDrawing r:id="R[0-9a-f]{16}"\/><\/worksheet>/)
    expect(await partText(out, 'xl/comments1.xml')).toContain('[Threaded comment]')
    expect(await partText(out, 'xl/drawings/vmlDrawing1.vml')).toContain('<x:Row>1</x:Row><x:Column>1</x:Column>')
    const re = await openXlsx(out)
    const th = threadsOf(re.list)
    expect(th.length).toBe(1)
    expect(th[0].root).toMatchObject({ text: 'Too few @Bob', author: { name: 'Ann', id: 'u1' }, at: { sheet, r: 1, c: 1 }, time: '2026-11-07T09:00:00Z', mentions: [{ name: 'Bob', id: 'u2' }] })
    expect(th[0].replies.map((r) => r.text)).toEqual(['Ordered more'])
    // saving a cell edit after it keeps the link to the comments' drawing
    await re.engine.call('comments.set', [th[0].root.id, { ...th[0].root, done: true }])
    await re.engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: 'Item' }]])
    const again = (await re.engine.call('save', [])) as Blob
    expect(await partText(again, 'xl/worksheets/sheet1.xml')).toMatch(/<legacyDrawing r:id="R[0-9a-f]{16}"\/>/)
    expect((await openXlsx(again)).list.find((c) => !c.parent)?.done).toBe(true)
  })

  test('notes are read as threads; one left alone stays a note', async () => {
    const src = await withNote()
    const { engine, list, info } = await openXlsx(src)
    expect(list.length).toBe(1)
    expect(list[0]).toMatchObject({ author: { name: 'Zed' }, text: 'Check me', at: { sheet: info.xlsx.sheets[0].path, r: 1, c: 1 } })
    // a new comment elsewhere: the note is written back as it was
    await engine.call('comments.set', ['{33333333-3333-4333-8333-333333333333}', { id: '{33333333-3333-4333-8333-333333333333}', author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z', text: 'New', at: { sheet: info.xlsx.sheets[0].path, r: 0, c: 0 } }])
    const out = (await engine.call('save', [])) as Blob
    const legacy = (await partText(out, 'xl/comments1.xml'))!
    expect(legacy).toContain('<t>Zed:</t>')
    expect(legacy.match(/<comment /g)?.length).toBe(2)
    const re = await openXlsx(out)
    expect(re.list.map((c) => c.text).sort()).toEqual(['Check me', 'New'])
    // the note keeps its id: answering it makes it a thread with that id
    const note = re.list.find((c) => c.text === 'Check me')!
    expect(note.id).toBe(list[0].id)
    await re.engine.call('comments.set', ['{44444444-4444-4444-8444-444444444444}', { id: '{44444444-4444-4444-8444-444444444444}', parent: note.id, author: { name: 'Ann' }, time: '2026-11-07T10:00:00Z', text: 'Done' }])
    const th = threadsOf((await openXlsx((await re.engine.call('save', [])) as Blob)).list)
    expect(th.find((t) => t.root.id === note.id)?.replies.map((r) => r.text)).toEqual(['Done'])
  })

  test('comments move with inserted / deleted rows, go with their row, come back on undo', async () => {
    const { engine, list, events } = await openXlsx(await withNote())
    const id = list[0].id
    await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    let cur = ((await engine.call('comments.list', [])) as DocComment[])[0]
    expect(cur.at).toMatchObject({ r: 3, c: 1 })
    expect(events.filter((e) => e.event === 'comment').at(-1)?.data.id).toBe(id)
    await engine.call('xlsx.sheetOp', [0, { op: 'deleteCols', at: 1, n: 1 }])
    expect(((await engine.call('comments.list', [])) as DocComment[]).length).toBe(0)
    await engine.call('xlsx.undo', [])
    cur = ((await engine.call('comments.list', [])) as DocComment[])[0]
    expect(cur).toMatchObject({ id, at: { r: 3, c: 1 } })
    await engine.call('xlsx.undo', [])
    expect(((await engine.call('comments.list', [])) as DocComment[])[0].at).toMatchObject({ r: 1, c: 1 })
  })

  test('the last comment of a sheet takes its parts along', async () => {
    const { engine, list } = await openXlsx(await withNote())
    await engine.call('comments.set', [list[0].id, null])
    const out = (await engine.call('save', [])) as Blob
    expect(await partText(out, 'xl/comments1.xml')).toBeUndefined()
    expect(await partText(out, 'xl/worksheets/sheet1.xml')).not.toContain('legacyDrawing')
    expect((await openXlsx(out)).list).toEqual([])
  })
})

// ---------------------------------------------------------------- pptx

import { blankPptx } from '../src/core/convert'

async function openPptx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = (await engine.open(src, {})) as any
  const list = (await engine.call('comments.list', [])) as DocComment[]
  return { engine, info, list }
}

describe('pptx comments', () => {
  test('modern comments: a thread with a reply, resolved, survives saving; a copy of the slide has none', async () => {
    const { engine, info } = await openPptx(await blankPptx())
    const slide = info.pptx.slides[0].path
    const root = { id: '{55555555-5555-4555-8555-555555555555}', author: { name: 'Ann', id: 'u1' }, time: '2026-11-07T09:00:00Z', text: 'Bigger title?\nMaybe', at: { slide, x: 120, y: 80 } }
    await engine.call('comments.set', [root.id, root])
    await engine.call('comments.set', ['{66666666-6666-4666-8666-666666666666}', { id: '{66666666-6666-4666-8666-666666666666}', parent: root.id, author: { name: 'Bob' }, time: '2026-11-07T09:01:00Z', text: 'Sure' }])
    await engine.call('comments.set', [root.id, { ...root, done: true }])
    await engine.call('pptx.slides', [{ op: 'duplicate', index: 0 }])
    const out = (await engine.call('save', [])) as Blob
    const slideXml = (await partText(out, slide))!
    expect(slideXml).toContain('uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"')
    expect(slideXml).toMatch(/<p188:commentRel xmlns:p188="[^"]+" r:id="R[0-9a-f]{16}"\/>/)
    const re = await openPptx(out)
    expect(re.info.pptx.slides.length).toBe(2)
    const th = threadsOf(re.list)
    expect(th.length).toBe(1)
    expect(th[0].root).toMatchObject({ id: root.id, text: 'Bigger title?\nMaybe', done: true, author: { name: 'Ann', id: 'u1' }, at: { slide, x: 120, y: 80 }, time: '2026-11-07T09:00:00Z' })
    expect(th[0].replies.map((r) => [r.text, r.author.name])).toEqual([['Sure', 'Bob']])
    expect(await partText(out, 'ppt/authors.xml')).toContain('name="Bob"')
    // the copy: no comment part of its own, no link to the original's
    expect(await partText(out, re.info.pptx.slides[1].path)).not.toContain('6950BFC3')
  })

  test('deleting a slide deletes its comments; the last comment takes the link along', async () => {
    const { engine, info } = await openPptx(await blankPptx())
    await engine.call('pptx.slides', [{ op: 'add', after: 0 }])
    const meta = (await engine.call('pptx.slides', [{ op: 'add', after: 1 }])) as any
    const [s0, s1] = meta.slides.map((s: { path: string }) => s.path)
    const c = (id: string, slide: string) => ({ id, author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z', text: id, at: { slide, x: 10, y: 10 } })
    await engine.call('comments.set', ['{77777777-7777-4777-8777-777777777777}', c('{77777777-7777-4777-8777-777777777777}', s0)])
    await engine.call('comments.set', ['{88888888-8888-4888-8888-888888888888}', c('{88888888-8888-4888-8888-888888888888}', s1)])
    const first = (await engine.call('save', [])) as Blob
    const re = await openPptx(first)
    expect(re.list.length).toBe(2)
    await re.engine.call('pptx.slides', [{ op: 'delete', index: 1 }])
    await re.engine.call('comments.set', ['{77777777-7777-4777-8777-777777777777}', null])
    const out = (await re.engine.call('save', [])) as Blob
    const again = await openPptx(out)
    expect(again.list).toEqual([])
    expect(await partText(out, s0)).not.toContain('6950BFC3')
    void info
  })
})

describe('mentions', () => {
  test('docx and pptx keep who was mentioned through saving (the people list), xlsx natively', async () => {
    const ann = { name: 'Ann Lee', id: 'u1' }
    const bob = { name: 'Bob', id: 'u2' }
    // docx
    const d = await openDocx(await wordDocx())
    const root = d.list.find((c) => c.id === '1A2B3C01')!
    await d.engine.call('comments.set', ['0000ABCD', { id: '0000ABCD', parent: root.id, author: ann, time: '2026-11-07T09:00:00Z', text: 'cc @Bob and @Bobby', mentions: [bob] }])
    const dr = await openDocx((await d.engine.call('save', [])) as Blob)
    expect(dr.list.find((c) => c.id === '0000ABCD')).toMatchObject({ author: ann, mentions: [bob] })
    // pptx
    const p = await openPptx(await blankPptx())
    const slide = p.info.pptx.slides[0].path
    await p.engine.call('comments.set', ['{99999999-9999-4999-8999-999999999999}', { id: '{99999999-9999-4999-8999-999999999999}', author: ann, time: '2026-11-07T09:00:00Z', text: '@Bob look', mentions: [bob], at: { slide, x: 1, y: 1 } }])
    const pr = await openPptx((await p.engine.call('save', [])) as Blob)
    expect(pr.list[0]).toMatchObject({ author: ann, mentions: [bob] })
  })
})

describe('the comments panel controller', () => {
  test('listening stopped and started again (an effect run twice) hears the comments that come after', async () => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { CommentsCtl } = await import('../src/react/comments/Comments')
    const client = await DocumentClient.open(await wordDocx(), { worker: false })
    const ctl = new CommentsCtl(client)
    // what React does in development: setup, cleanup, setup
    ctl.attach()
    ctl.dispose()
    ctl.attach()
    const seen: number[] = []
    const off = ctl.subscribe(() => seen.push(ctl.snapshot().rev))
    for (let i = 0; i < 100 && !ctl.loaded; i++) await new Promise((r) => setTimeout(r, 5))
    const before = ctl.list.size
    expect(before).toBeGreaterThan(0)
    // a comment written by a collaborator reaches the client as an event
    const c: DocComment = { id: '0BCDEF77', author: { name: 'Eve' }, time: '2026-12-09T09:00:00Z', text: 'late' }
    client.notify('comment', { id: c.id, c })
    expect(ctl.list.get(c.id)?.text).toBe('late')
    expect(seen.length).toBeGreaterThan(0)
    // (a single listener: attached twice, it is not told twice)
    const n = seen.length
    client.notify('comment', { id: c.id, c: null })
    expect(seen.length).toBe(n + 1)
    expect(ctl.list.size).toBe(before)
    off()
    ctl.dispose()
    client.notify('comment', { id: c.id, c })
    expect(ctl.list.has(c.id)).toBe(false)
  })

  test('a thread deleted in a workbook: the event names the people who answered it, though their replies went with it', async () => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { CommentsCtl } = await import('../src/react/comments/Comments')
    const client = await DocumentClient.open(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'), { worker: false })
    const sheet = client.info.xlsx!.sheets[0].path
    const root: DocComment = { id: '{D4D4D4D4-D4D4-4D4D-8D4D-D4D4D4D4D4D4}', author: { name: 'Me' }, time: '2026-11-07T09:00:00Z', text: 'a thread', at: { sheet, r: 1, c: 1 } }
    await client.call('comments.set', root.id, root)
    await client.call('comments.set', '{D5D5D5D5-D5D5-4D5D-8D5D-D5D5D5D5D5D5}', { id: '{D5D5D5D5-D5D5-4D5D-8D5D-D5D5D5D5D5D5}', parent: root.id, author: { name: 'Bob', id: 'u-bob' }, time: '2026-11-07T09:01:00Z', text: 'a reply' })
    const ctl = new CommentsCtl(client)
    const events: { type: string; participants: string[] }[] = []
    ctl.opts = { onEvent: (e) => events.push({ type: e.type, participants: e.participants.map((p) => p.name) }) }
    ctl.attach()
    for (let i = 0; i < 100 && !ctl.loaded; i++) await new Promise((r) => setTimeout(r, 5))
    expect(ctl.list.size).toBe(2)
    expect(await ctl.remove(root.id)).toBe(true)
    expect(events).toEqual([{ type: 'delete', participants: ['Bob'] }])
    expect(ctl.list.size).toBe(0)
    ctl.dispose()
    client.destroy()
  })
})

describe('xlsx comments: a save is the document, not the saves before it', () => {
  test('a note moved by inserted rows keeps its own shape at the second save too, and two saves write one drawing', async () => {
    const { engine } = await openXlsx(await withNote())
    await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    const shape = '<v:shape id="_x0000_s1025" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Row>3</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>'
    const first = (await partText((await engine.call('save', [])) as Blob, 'xl/drawings/vmlDrawing1.vml'))!
    expect(first).toContain(shape)
    const second = (await partText((await engine.call('save', [])) as Blob, 'xl/drawings/vmlDrawing1.vml'))!
    expect(second).toBe(first)
  })

  test('a new thread is drawn with the same shape at every save', async () => {
    const { engine, info } = await openXlsx(await withNote())
    const id = '{55555555-5555-4555-8555-555555555555}'
    await engine.call('comments.set', [id, { id, author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z', text: 'New', at: { sheet: info.xlsx.sheets[0].path, r: 0, c: 0 } }])
    const first = (await partText((await engine.call('save', [])) as Blob, 'xl/drawings/vmlDrawing1.vml'))!
    expect(first).toContain('_x0000_s1026')
    expect((await partText((await engine.call('save', [])) as Blob, 'xl/drawings/vmlDrawing1.vml'))!).toBe(first)
  })
})

describe('pptx comments: a save is the document, not the order of its edits nor chance', () => {
  test('two copies that took the same comments, in another order, write the same comment parts and authors', async () => {
    const blank = await blankPptx()
    const [x, y] = [await openPptx(blank), await openPptx(blank)]
    const slide = x.info.pptx.slides[0].path
    const c = (n: number, name: string, extra: object) => ({ id: `{7777777${n}-7777-4777-8777-77777777777${n}}`, author: { name }, time: '2026-11-07T09:00:00Z', text: `note ${n}`, ...extra })
    const root = c(1, 'Ann', { at: { slide, x: 10, y: 10 } })
    const replies = [c(2, 'Bob', { parent: root.id }), c(3, 'Cy', { parent: root.id })]
    for (const [e, order] of [[x.engine, [0, 1]], [y.engine, [1, 0]]] as const) {
      await e.call('comments.set', [root.id, root])
      for (const i of order) await e.call('comments.set', [replies[i].id, replies[i]])
    }
    const [ox, oy] = [(await x.engine.call('save', [])) as Blob, (await y.engine.call('save', [])) as Blob]
    const zx = await ZipArchive.open(new BlobSource(ox))
    const parts = zx.list().map((e) => e.name).filter((n) => n.startsWith('ppt/comments/') || n === 'ppt/authors.xml')
    expect(parts.length).toBe(2)
    for (const p of parts) expect(await partText(oy, p)).toBe(await partText(ox, p))
    // and the next save of one of them writes them again as they were
    const again = (await x.engine.call('save', [])) as Blob
    for (const p of parts) expect(await partText(again, p)).toBe(await partText(ox, p))
  })
})

describe('comments are kept as the file gives them back (a copy that opens the saved file holds what the others hold)', () => {
  const SAMPLE_PPTX = `${import.meta.dir}/../playground/public/samples/sample.pptx`

  test('xlsx: an id that is no GUID, a time with milliseconds, an id that is the name, initials', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const sheet = info.xlsx.sheets[0].path
    // (with a character XML has no place for, as text pasted from elsewhere may hold one)
    await engine.call('comments.set', ['c-1', { id: 'c-1', author: { name: 'Ann', id: 'Ann', initials: 'A' }, time: '2026-11-07T09:00:07.123Z', text: 'Too few\u0001 @Bob', mentions: [{ name: 'Bob', id: 'u2' }, { name: 'Cy' }], done: true, at: { sheet, r: 1, c: 1 } }])
    await engine.call('comments.set', ['c-2', { id: 'c-2', parent: 'c-1', author: { name: 'Bob', id: 'u2' }, time: '2026-11-07T09:05:00Z', text: 'Ordered', done: true }])
    const list = (await engine.call('comments.list', [])) as DocComment[]
    const [root, reply] = [list.find((c) => !c.parent)!, list.find((c) => c.parent)!]
    expect(root.id).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/)
    expect(root).toEqual({ id: root.id, author: { name: 'Ann' }, time: '2026-11-07T09:00:07Z', text: 'Too few @Bob', mentions: [{ name: 'Bob', id: 'u2' }], done: true, at: { sheet, r: 1, c: 1 } })
    expect(reply).toEqual({ id: reply.id, parent: root.id, author: { name: 'Bob', id: 'u2' }, time: '2026-11-07T09:05:00Z', text: 'Ordered' })
    // the file gives back what the store holds
    const re = await openXlsx((await engine.call('save', [])) as Blob)
    const byId = (l: DocComment[]) => [...l].sort((a, b) => (a.id < b.id ? -1 : 1))
    expect(byId(re.list)).toEqual(byId(list))
    // and the comment answers to the id it was given
    await engine.call('comments.set', ['c-2', null])
    expect(((await engine.call('comments.list', [])) as DocComment[]).map((c) => c.id)).toEqual([root.id])
  })

  test('xlsx: a thread set on a cell that has one answers it', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const at = { sheet: info.xlsx.sheets[0].path, r: 1, c: 1 }
    const id = (n: number) => `{9999999${n}-9999-4999-8999-99999999999${n}}`
    const c = (n: number, extra: object) => ({ id: id(n), author: { name: 'Ann' }, time: `2026-11-07T09:0${n}:00Z`, text: `note ${n}`, ...extra })
    await engine.call('comments.set', [id(1), c(1, { at })])
    await engine.call('comments.set', [id(2), c(2, { at, done: true })])
    const list = (await engine.call('comments.list', [])) as DocComment[]
    expect(list.find((x) => x.id === id(2))).toEqual({ id: id(2), parent: id(1), author: { name: 'Ann' }, time: '2026-11-07T09:02:00Z', text: 'note 2' })
    const re = await openXlsx((await engine.call('save', [])) as Blob)
    const byId = (l: DocComment[]) => [...l].sort((a, b) => (a.id < b.id ? -1 : 1))
    expect(byId(re.list)).toEqual(byId(list))
    // a thread that has replies is not moved onto another: it stays where it is
    await engine.call('comments.set', [id(3), c(3, { at: { ...at, r: 0 } })])
    await engine.call('comments.set', [id(4), c(4, { parent: id(3) })])
    await engine.call('comments.set', [id(3), c(3, { at })])
    expect(((await engine.call('comments.list', [])) as DocComment[]).find((x) => x.id === id(3))?.at).toEqual({ ...at, r: 0 })
  })

  test('xlsx: a note that rows moved keeps its id when the file is read again, and stays a note', async () => {
    const { engine, list } = await openXlsx(await withNote())
    await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    const out = (await engine.call('save', [])) as Blob
    expect(await partText(out, 'xl/comments1.xml')).toContain(`<comment ref="B4" guid="${list[0].id}" authorId="0" shapeId="0">`)
    expect(await partText(out, 'xl/threadedComments/threadedComment1.xml')).toBeUndefined()
    const re = await openXlsx(out)
    expect(re.list).toEqual((await engine.call('comments.list', [])) as DocComment[])
    expect(re.list[0]).toMatchObject({ id: list[0].id, text: 'Check me', at: { r: 3, c: 1 } })
    // back where it was read first, it says no id again: it is the note of that cell
    await re.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 0, n: 2 }])
    expect(await partText((await re.engine.call('save', [])) as Blob, 'xl/comments1.xml')).toContain('<comment ref="B2" authorId="0" shapeId="0">')
  })

  test('xlsx: the persons of a file are those of its comments, in one order', async () => {
    const src = await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock')
    const id = (n: number) => `{8888888${n}-8888-4888-8888-88888888888${n}}`
    const c = (n: number, name: string, r: number, sheet: string) => ({ id: id(n), author: { name }, time: '2026-11-07T09:00:00Z', text: `note ${n}`, at: { sheet, r, c: 0 } })
    // one copy holds both comments from the start; the other opens a file saved with the first, and takes the second
    const a = await openXlsx(src)
    const sheet = a.info.xlsx.sheets[0].path
    await a.engine.call('comments.set', [id(1), c(1, 'Zed', 1, sheet)])
    const b = await openXlsx((await a.engine.call('save', [])) as Blob)
    for (const e of [a.engine, b.engine]) await e.call('comments.set', [id(2), c(2, 'Ann', 0, sheet)])
    const [oa, ob] = [(await a.engine.call('save', [])) as Blob, (await b.engine.call('save', [])) as Blob]
    for (const p of ['xl/persons/person.xml', 'xl/comments1.xml', 'xl/threadedComments/threadedComment1.xml', 'xl/drawings/vmlDrawing1.vml', '[Content_Types].xml', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/_rels/workbook.xml.rels']) {
      expect(await partText(ob, p)).toBe((await partText(oa, p))!)
    }
    // the last comment gone, nothing of them is left: as in a file that never had one
    for (const e of [a.engine, b.engine]) for (const n of [1, 2]) await e.call('comments.set', [id(n), null])
    const [za, zb] = [(await a.engine.call('save', [])) as Blob, (await b.engine.call('save', [])) as Blob]
    for (const p of ['xl/persons/person.xml', 'xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml', 'xl/worksheets/_rels/sheet1.xml.rels']) expect(await partText(zb, p)).toBeUndefined()
    for (const p of ['[Content_Types].xml', 'xl/_rels/workbook.xml.rels']) expect(await partText(zb, p)).toBe((await partText(za, p))!)
  })

  test('xlsx: a comment made, saved, then deleted is not in the next file', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const id = '{88888881-8888-4888-8888-888888888881}'
    await engine.call('comments.set', [id, { id, author: { name: 'Zed' }, time: '2026-11-07T09:00:00Z', text: 'note', at: { sheet: info.xlsx.sheets[0].path, r: 1, c: 0 } }])
    expect((await openXlsx((await engine.call('save', [])) as Blob)).list.length).toBe(1)
    await engine.call('comments.set', [id, null])
    const out = (await engine.call('save', [])) as Blob
    expect((await openXlsx(out)).list).toEqual([])
    expect(await partText(out, 'xl/comments1.xml')).toBeUndefined()
    expect(await partText(out, 'xl/worksheets/sheet1.xml')).not.toContain('legacyDrawing')
  })

  test('xlsx: the comments of a file gone, no later save points the sheet at their drawing again', async () => {
    const a = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const id = '{88888881-8888-4888-8888-888888888882}'
    await a.engine.call('comments.set', [id, { id, author: { name: 'Zed' }, time: '2026-11-07T09:00:00Z', text: 'note', at: { sheet: a.info.xlsx.sheets[0].path, r: 1, c: 0 } }])
    // a file that has the comment, and the link to its drawing in the sheet
    const { engine } = await openXlsx((await a.engine.call('save', [])) as Blob)
    await engine.call('comments.set', [id, null])
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: 'Item' }]])
    for (let n = 0; n < 3; n++) {
      const out = (await engine.call('save', [])) as Blob
      expect(await partText(out, 'xl/worksheets/sheet1.xml')).not.toContain('legacyDrawing')
      expect(await partText(out, 'xl/drawings/vmlDrawing1.vml')).toBeUndefined()
    }
  })

  test('pptx: a place between two EMU, a time with milliseconds, an id that is the name', async () => {
    const { engine, info } = await openPptx(await blankPptx())
    const slide = info.pptx.slides[0].path
    const id = '{66666666-6666-4666-8666-666666666666}'
    await engine.call('comments.set', [id, { id, author: { name: 'Ann', id: 'Ann', initials: 'A' }, time: '2026-11-07T09:00:07.123Z', text: 'He\u0001re', at: { slide, x: 100.5, y: 50.25 } }])
    const list = (await engine.call('comments.list', [])) as DocComment[]
    expect(list).toEqual([{ id, author: { name: 'Ann', initials: 'A' }, time: '2026-11-07T09:00:07Z', text: 'Here', at: { slide, x: 957263 / 9525, y: 478631 / 9525 } }])
    expect((await openPptx((await engine.call('save', [])) as Blob)).list).toEqual(list)
  })

  test('pptx: the people a comment mentions are listed the same by a copy that was given them and one that read them', async () => {
    const first = await openPptx(await blankPptx())
    const slide = first.info.pptx.slides[0].path
    const id = (n: number) => `{6767676${n}-6767-4767-8767-67676767676${n}}`
    await first.engine.call('comments.set', [id(1), { id: id(1), author: { name: 'Zed', id: 'zed@x', initials: 'Z' }, time: '2026-11-07T09:00:00Z', text: 'ask @Ann and @Anna, not @Zed', mentions: [{ name: 'Ann', initials: 'AL' }, { name: 'Anna', id: 'anna@x' }, { name: 'Cy' }], at: { slide, x: 10, y: 10 } }])
    // (the longest name first, a name and an id: what reading the file finds in the text)
    expect(((await first.engine.call('comments.list', [])) as DocComment[])[0].mentions).toEqual([{ name: 'Anna', id: 'anna@x' }, { name: 'Ann' }])
    const second = await openPptx((await first.engine.call('save', [])) as Blob)
    for (const e of [first.engine, second.engine]) await e.call('comments.set', [id(2), { id: id(2), author: { name: 'Bo' }, time: '2026-11-07T09:01:00Z', text: 'and @Zed', mentions: [{ name: 'Zed' }], at: { slide, x: 40, y: 10 } }])
    const [x, y] = [(await first.engine.call('save', [])) as Blob, (await second.engine.call('save', [])) as Blob]
    const authors = (await partText(x, 'ppt/authors.xml'))!
    expect(await partText(y, 'ppt/authors.xml')).toBe(authors)
    // Zed wrote a comment: the mention of that name adds nobody
    expect(authors.match(/name="Zed"/g)?.length).toBe(1)
    expect(authors.match(/<p188:author /g)?.length).toBe(4)
  })

  test('pptx: the author list goes with the last comment', async () => {
    const { engine, info } = await openPptx(await blankPptx())
    const id = '{66666666-6666-4666-8666-666666666667}'
    await engine.call('comments.set', [id, { id, author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z', text: 'Here', at: { slide: info.pptx.slides[0].path, x: 10, y: 10 } }])
    const re = await openPptx((await engine.call('save', [])) as Blob)
    await re.engine.call('comments.set', [id, null])
    const out = (await re.engine.call('save', [])) as Blob
    expect(await partText(out, 'ppt/authors.xml')).toBeUndefined()
    expect(await partText(out, '[Content_Types].xml')).not.toContain('authors')
    expect(await partText(out, 'ppt/_rels/presentation.xml.rels')).not.toContain('authors')
  })

  test('pptx: a thread anchored to a shape goes with it when the shape moves', async () => {
    const mem = new Blob([await Bun.file(SAMPLE_PPTX).arrayBuffer()])
    const first = await openPptx(mem)
    // (a shape that says where it is: a placeholder takes its place from the layout)
    const slide = first.info.pptx.slides[2].path
    const model: any = await first.engine.call('pptx.slide', [2])
    const shape = model.els.find((e: any) => e.text?.paras[0].runs[0]?.text === 'Rounded')
    const id = '{66666666-6666-4666-8666-666666666668}'
    await first.engine.call('comments.set', [id, { id, author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z', text: 'On the title', at: { slide, x: shape.box.x + 10, y: shape.box.y + 20 } }])
    // the same thread as PowerPoint anchors one to a shape: by the shape's id, at a place counted from its corner
    const saved = (await first.engine.call('save', [])) as Blob
    const zip = await ZipArchive.open(new BlobSource(saved))
    const part = zip.list().map((e) => e.name).find((n) => n.startsWith('ppt/comments/'))!
    const anchoredXml = (await zip.text(part)).replace(
      /<pc:sldMkLst[\s\S]*?<\/pc:sldMkLst><p188:pos [^>]*\/>/,
      `<ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"><pc:docMk xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"/><ac:spMk id="${shape.sid}" creationId="{00000000-0000-0000-0000-000000000000}"/></ac:deMkLst><p188:pos x="${10 * 9525}" y="${20 * 9525}"/>`,
    )
    expect(anchoredXml).toContain('ac:spMk')
    const src = await rebuildZip(zip, new Map([[part, anchoredXml]]), 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
    const { engine, list } = await openPptx(src)
    const on = { shape: shape.sid, x: 10, y: 20 }
    expect(list[0].at).toEqual({ slide, x: shape.box.x + 10, y: shape.box.y + 20, on })
    await engine.call('pptx.shapes', [2, [{ op: 'xfrm', top: shape.top, box: { ...shape.box, x: shape.box.x + 100, y: shape.box.y + 60 } }]])
    const now = (await engine.call('comments.list', [])) as DocComment[]
    expect(now).toEqual([{ ...list[0], at: { slide, x: shape.box.x + 110, y: shape.box.y + 80, on } }])
    const re = await openPptx((await engine.call('save', [])) as Blob)
    expect(re.list).toEqual(now)
    // the anchor is written back as it was read
    const still = await openPptx(src)
    await still.engine.call('comments.set', [id, { ...list[0], text: 'On the title!' }])
    expect(await partText((await still.engine.call('save', [])) as Blob, part)).toContain('ac:spMk')
  })
})

describe('unsent text is kept by the controller', () => {
  /** a controller over a client that takes every write; `place` is where the next comment would go */
  function setup() {
    const ctl = new CommentsCtl({ call: async () => null, on: () => () => {} } as unknown as DocumentClient)
    const at = (r: number): PendingComment => ({ quote: `A${r + 1}`, at: { sheet: 's', r, c: 0 } })
    let place: PendingComment | null = at(0)
    ctl.canComment = true
    ctl.setHost({ kind: 'xlsx', hint: () => 'pick a cell', pending: () => place, placed: () => [], reveal: () => {} })
    return { ctl, at, go: (r: number | null) => (place = r === null ? null : at(r)) }
  }

  test('a second new comment parks the first one; an empty one is just replaced', async () => {
    const { ctl, go } = setup()
    ctl.start()
    const empty = ctl.state.draft!.key
    go(1)
    ctl.start()
    expect(ctl.state.parked).toEqual([])
    expect(ctl.state.draft!.key).not.toBe(empty)
    ctl.state.draft!.text = 'first'
    const first = ctl.state.draft!.key
    go(2)
    ctl.start()
    expect(ctl.state.draft).toMatchObject({ quote: 'A3', text: '' })
    expect(ctl.state.parked.map((d) => d.text)).toEqual(['first'])
    // the same place again: the draft that is there, not another one
    go(1)
    ctl.start()
    expect(ctl.state.draft).toMatchObject({ key: first, text: 'first' })
    expect(ctl.state.parked).toEqual([])
    // posting removes it
    expect(await ctl.post('first', [])).toBe(true)
    expect(ctl.state.draft).toBeNull()
    expect(ctl.state.parked).toEqual([])
  })

  test('closing the panel or finding nothing to comment on keeps a typed draft; cancel drops it', () => {
    const { ctl, go } = setup()
    ctl.start()
    ctl.toggle(false)
    expect(ctl.state.draft).toBeNull()
    ctl.start()
    ctl.state.draft!.text = 'typed'
    ctl.toggle(false)
    ctl.toggle(true)
    expect(ctl.state.draft?.text).toBe('typed')
    go(null)
    expect(ctl.start()).toBe(false)
    expect(ctl.state.draft?.text).toBe('typed')
    ctl.cancelDraft()
    expect(ctl.state.draft).toBeNull()
  })

  test('a reply is kept per thread until it is posted', async () => {
    const { ctl } = setup()
    const root: DocComment = { id: 'r', author: { name: 'Ann' }, time: '', text: 'root' }
    ctl.list.set(root.id, root)
    ctl.replyBox('r').text = 'half'
    expect(ctl.hasUnsent({ root, replies: [] })).toBe(true)
    ctl.toggle(false)
    expect(ctl.replyBox('r').text).toBe('half')
    expect(await ctl.reply('r', 'half', [])).toBe(true)
    expect(ctl.replyBox('r').text).toBe('')
    expect(ctl.hasUnsent({ root, replies: [] })).toBe(false)
  })
})

describe('the controller and the places of drafts', () => {
  test('a draft is asked its place when the document changes; one unplaced stays so until it is placed again', async () => {
    const written: DocComment[] = []
    const ctl = new CommentsCtl({ call: async (_: string, __: string, c: DocComment) => void written.push(c), on: () => () => {} } as unknown as DocumentClient)
    const at = (r: number): PendingComment => ({ quote: `A${r + 1}`, at: { sheet: 's', r, c: 0 }, range: 'sheet-1' })
    let now: PendingComment | null = at(0)
    ctl.canComment = true
    ctl.setHost({ kind: 'xlsx', hint: () => '', pending: () => at(0), locate: (drafts) => drafts.map(() => now), placed: () => [], reveal: () => {} })
    ctl.start()
    ctl.state.draft!.text = 'kept'
    // moved, with the panel closed
    ctl.toggle(false)
    now = at(2)
    ctl.changed()
    expect(ctl.state.draft).toMatchObject({ quote: 'A3', at: { r: 2 } })
    // gone, then something there again
    now = null
    ctl.changed()
    now = at(0)
    ctl.changed()
    expect(ctl.state.draft).toMatchObject({ unplaced: true, quote: 'A3' })
    expect(await ctl.post('kept', [])).toBe(false)
    expect(ctl.state.notice).toBe('Select where this comment belongs, then choose Comment again.')
    expect(written).toEqual([])
    // a comment started again gives the unplaced draft that place, with its text
    ctl.start()
    expect(ctl.state.draft).toMatchObject({ quote: 'A1', text: 'kept', unplaced: false })
    expect(ctl.state.parked).toEqual([])
    expect(await ctl.post('kept', [])).toBe(true)
    expect(written).toHaveLength(1)
  })

  test('a draft of another sheet is not taken for one on this cell, and view mode posts nothing', async () => {
    const written: DocComment[] = []
    const ctl = new CommentsCtl({ call: async (_: string, __: string, c: DocComment) => void written.push(c), on: () => () => {} } as unknown as DocumentClient)
    let sheet = 'sheet-1'
    ctl.canComment = true
    ctl.setHost({ kind: 'xlsx', hint: () => '', pending: () => ({ quote: 'B3', at: { sheet: 's', r: 2, c: 1 }, range: sheet }), placed: () => [], reveal: () => {} })
    ctl.start()
    ctl.state.draft!.text = 'first'
    sheet = 'sheet-2'
    ctl.start()
    expect(ctl.state.draft!.text).toBe('')
    ctl.canComment = false
    expect(await ctl.post('text', [])).toBe(false)
    expect(written).toEqual([])
  })
})

describe('a workbook and a presentation keep their threads whole (what a file gives back, no more)', () => {
  const who = { author: { name: 'Ann' }, time: '2026-11-07T09:00:00Z' }
  const ROOT = '{A1A1A1A1-A1A1-4A1A-8A1A-A1A1A1A1A1A1}'
  const REPLY = '{B2B2B2B2-B2B2-4B2B-8B2B-B2B2B2B2B2B2}'
  const OTHER = '{C3C3C3C3-C3C3-4C3C-8C3C-C3C3C3C3C3C3}'

  test('xlsx: a reply to a thread that is not there is not kept', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const sheet = info.xlsx.sheets[0].path
    const list = () => engine.call('comments.list', []) as Promise<DocComment[]>
    expect(await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'to nobody' }])).toBeNull()
    expect(await list()).toEqual([])
    expect(await engine.call('dirty', [])).toBe(false)
    // the thread set afterwards has no reply waiting for it
    await engine.call('comments.set', [ROOT, { id: ROOT, ...who, text: 'a thread', at: { sheet, r: 1, c: 1 } }])
    expect((await list()).map((c) => c.id)).toEqual([ROOT])
    // a reply answers a thread (one to a reply answers that one's thread), not itself
    await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'a reply' }])
    await engine.call('comments.set', [OTHER, { id: OTHER, parent: REPLY, ...who, text: 'to a reply' }])
    await engine.call('comments.set', [ROOT, { id: ROOT, parent: ROOT, ...who, text: 'to itself' }])
    expect((await list()).map((c) => [c.id, c.parent, c.text])).toEqual([[ROOT, undefined, 'a thread'], [REPLY, ROOT, 'a reply'], [OTHER, ROOT, 'to a reply']])
  })

  test('xlsx: a thread deleted takes its replies with it, and says which to who takes the deletion back', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock'))
    const sheet = info.xlsx.sheets[0].path
    const list = async () => ((await engine.call('comments.list', [])) as DocComment[]).sort((a, b) => (a.id < b.id ? -1 : 1))
    await engine.call('comments.set', [ROOT, { id: ROOT, ...who, text: 'a thread', at: { sheet, r: 1, c: 1 } }])
    await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'a reply' }])
    await engine.call('comments.set', [OTHER, { id: OTHER, parent: ROOT, ...who, time: '2026-11-07T09:02:00Z', text: 'another' }])
    const before = await list()
    expect(((await engine.call('comments.set', [ROOT, null])) as DocComment).id).toBe(ROOT)
    expect(await list()).toEqual([])
    // deleted once more: there is none, nothing changes
    expect(await engine.call('comments.set', [ROOT, null])).toBeNull()
    // taken back: the thread, then its replies
    for (const c of [before.find((x) => x.id === ROOT)!, ...before.filter((x) => x.id !== ROOT)]) await engine.call('comments.set', [c.id, c])
    expect(await list()).toEqual(before)
    // what the file holds is what the store holds
    const re = await openXlsx((await engine.call('save', [])) as Blob)
    expect(re.list.sort((a, b) => (a.id < b.id ? -1 : 1))).toEqual(before)
  })

  test('xlsx: a thread that an undo puts back on a cell another thread took since answers it, as the file gives the two back', async () => {
    const { engine, info } = await openXlsx(await rowsToXlsx([['a', 'b'], ['c', 'd'], ['e', 'f']], 'S'))
    const sheet = info.xlsx.sheets[0].path
    const list = async (e: Engine) => ((await e.call('comments.list', [])) as DocComment[]).map((c) => [c.id, c.parent ?? `${(c.at as { r: number }).r}`]).sort()
    await engine.call('comments.set', [ROOT, { id: ROOT, ...who, text: 'a thread', at: { sheet, r: 1, c: 1 } }])
    await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'a reply' }])
    // the row goes with its thread; a later thread is set on the cell that took its place; the row comes back
    await engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 1, n: 1 }])
    expect(await list(engine)).toEqual([])
    await engine.call('comments.set', [OTHER, { id: OTHER, ...who, time: '2026-11-07T10:00:00Z', text: 'later', at: { sheet, r: 1, c: 1 } }])
    await engine.call('xlsx.undo', [])
    // one thread on the cell: the earlier one, which the later one answers with nothing lost
    const now = await list(engine)
    expect(now).toEqual([[ROOT, '1'], [REPLY, ROOT], [OTHER, ROOT]].sort())
    const re = await openXlsx((await engine.call('save', [])) as Blob)
    expect(await list(re.engine)).toEqual(now)
    // the rows deleted again, the later thread has the cell as it had; taken back once more, it answers again
    await engine.call('xlsx.redo', [])
    expect(await list(engine)).toEqual([[OTHER, '1']])
    await engine.call('xlsx.undo', [])
    expect(await list(engine)).toEqual(now)
  })

  test('pptx: a reply to a thread that is not there is not kept; a thread goes with its replies', async () => {
    const { engine, info } = await openPptx(await blankPptx())
    const slide = info.pptx.slides[0].path
    const list = async () => ((await engine.call('comments.list', [])) as DocComment[]).sort((a, b) => (a.id < b.id ? -1 : 1))
    expect(await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'to nobody' }])).toBeNull()
    expect(await list()).toEqual([])
    await engine.call('comments.set', [ROOT, { id: ROOT, ...who, text: 'a thread', at: { slide, x: 10, y: 10 } }])
    await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'a reply' }])
    const before = await list()
    expect(before.map((c) => c.id)).toEqual([ROOT, REPLY])
    await engine.call('comments.set', [ROOT, null])
    expect(await list()).toEqual([])
    for (const c of before) await engine.call('comments.set', [c.id, c])
    expect(await list()).toEqual(before)
  })

  test('a thread set as a reply to one of its own replies stays the thread it is', async () => {
    const [x, p] = [await openXlsx(await rowsToXlsx([['Name', 'Qty'], ['Pen', '3']], 'Stock')), await openPptx(await blankPptx())]
    const places: [Engine, DocComment['at']][] = [[x.engine, { sheet: x.info.xlsx.sheets[0].path, r: 1, c: 1 }], [p.engine, { slide: p.info.pptx.slides[0].path, x: 10, y: 10 }]]
    for (const [engine, at] of places) {
      const list = async () => ((await engine.call('comments.list', [])) as DocComment[]).map((c) => [c.id, c.parent]).sort()
      await engine.call('comments.set', [ROOT, { id: ROOT, ...who, text: 'a thread', at }])
      await engine.call('comments.set', [REPLY, { id: REPLY, parent: ROOT, ...who, text: 'a reply' }])
      const before = await list()
      await engine.call('comments.set', [ROOT, { id: ROOT, parent: REPLY, ...who, text: 'a ring' }])
      expect(await list()).toEqual(before)
    }
  })

  test('docx: a document keeps the comments it is given (every copy of a room opens the same file)', async () => {
    const { engine } = await openDocx(await wordDocx())
    const n = ((await engine.call('comments.list', [])) as DocComment[]).length
    await engine.call('comments.set', ['0000BEE0', { id: '0000BEE0', parent: '0BADBAD0', ...who, text: 'to nobody' }])
    expect(((await engine.call('comments.list', [])) as DocComment[]).length).toBe(n + 1)
  })
})
